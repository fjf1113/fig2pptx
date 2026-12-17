"""HTML/CSS diagram -> SceneGraph IR importer using local headless Edge/Chrome layout extraction.

Zero Playwright/Selenium pip dependency required: runs the system's existing Chromium/Edge
binary with `--headless=new --dump-dom` to execute real CSS Flexbox / Grid / typography layout,
extracts exact bounding boxes, computed styles, line-broken text ranges, `<img>` assets, and
delegates embedded `<svg>` icons/connectors (resolving `currentColor`) directly to `import_svg`.
"""

from __future__ import annotations

import base64
import io
import json
import math
import re
import subprocess
import tempfile
from pathlib import Path
from typing import Any, Literal, Optional

from PIL import Image

from fig2pptx.importers.svg import import_svg
from fig2pptx.ir.schema import (
    CanvasSpec,
    FillStyle,
    SceneEdge,
    SceneGraph,
    SceneNode,
    ShadowStyle,
    SourceMeta,
    StrokeStyle,
    TextBlock,
    TextParagraph,
    TextRun,
)
from fig2pptx.ir.validator import resolve_safe_resource_path
from fig2pptx.layout.fonts import FontResolver, default_font_resolver
from fig2pptx.layout.text_metrics import measure_paragraph_px
from fig2pptx.renderers.browser import (
    OFFLINE_BROWSER_FLAGS,
    find_browser_executable,
    inject_offline_html_guards,
)

_DUMP_RE = re.compile(
    r'<script[^>]*id=["\']__fig2pptx_dom_dump["\'][^>]*>(.*?)</script>',
    flags=re.S | re.I,
)

_DOM_EXTRACTOR_JS = r"""
(function() {
  function parseRgba(str) {
    if (!str || str === 'transparent' || str === 'none') return null;
    const m = str.match(/rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)(?:\s*[,/]\s*([\d.]+))?\s*\)/);
    if (!m) return null;
    const r = Math.round(parseFloat(m[1]));
    const g = Math.round(parseFloat(m[2]));
    const b = Math.round(parseFloat(m[3]));
    const a = m[4] !== undefined ? parseFloat(m[4]) : 1.0;
    if (a <= 0.02) return null;
    const hex = '#' + [r, g, b].map(v => Math.max(0, Math.min(255, v)).toString(16).padStart(2, '0')).join('').toUpperCase();
    return { hex, opacity: Math.max(0, Math.min(1, a)) };
  }

  function extractGradientColor(bgImg) {
    if (!bgImg || bgImg === 'none') return null;
    const matches = [...bgImg.matchAll(/rgba?\(\s*[\d.]+\s*,\s*[\d.]+\s*,\s*[\d.]+(?:\s*[,/]\s*[\d.]+)?\s*\)/g)];
    if (matches.length === 0) return null;
    // Pick first solid stop (or blend first & last)
    const c1 = parseRgba(matches[0][0]);
    if (matches.length === 1 || !c1) return c1;
    const c2 = parseRgba(matches[matches.length - 1][0]);
    if (!c2) return c1;
    const r1 = parseInt(c1.hex.slice(1, 3), 16), g1 = parseInt(c1.hex.slice(3, 5), 16), b1 = parseInt(c1.hex.slice(5, 7), 16);
    const r2 = parseInt(c2.hex.slice(1, 3), 16), g2 = parseInt(c2.hex.slice(3, 5), 16), b2 = parseInt(c2.hex.slice(5, 7), 16);
    const hex = '#' + [Math.round((r1+r2)/2), Math.round((g1+g2)/2), Math.round((b1+b2)/2)]
      .map(v => v.toString(16).padStart(2, '0')).join('').toUpperCase();
    return { hex, opacity: (c1.opacity + c2.opacity) / 2 };
  }

  function isVisible(el, cs) {
    if (!cs) return false;
    if (cs.display === 'none' || cs.visibility === 'hidden' || parseFloat(cs.opacity || '1') <= 0.02) return false;
    return true;
  }

  const boxes = [];
  const texts = [];
  const svgs = [];
  const images = [];
  let order = 0;

  const bodyCs = window.getComputedStyle(document.body);
  const htmlCs = window.getComputedStyle(document.documentElement);
  const pageBg = parseRgba(bodyCs.backgroundColor) || parseRgba(htmlCs.backgroundColor) || { hex: '#FFFFFF', opacity: 1.0 };

  let maxRight = window.innerWidth;
  let maxBottom = window.innerHeight;

  function walk(node, insideSvg) {
    if (!node) return;
    if (node.nodeType === Node.ELEMENT_NODE) {
      const el = node;
      const tag = el.tagName.toLowerCase();
      if (['script', 'style', 'noscript', 'meta', 'link', 'head', 'title'].includes(tag)) return;

      const cs = window.getComputedStyle(el);
      if (!isVisible(el, cs)) return;

      const rect = el.getBoundingClientRect();
      if (rect.width > 1 && rect.height > 1) {
        maxRight = Math.max(maxRight, rect.right);
        maxBottom = Math.max(maxBottom, rect.bottom);
      }

      if (tag === 'svg') {
        if (rect.width >= 2 && rect.height >= 2) {
          const clone = el.cloneNode(true);
          const curColor = parseRgba(cs.color);
          const hexColor = curColor ? curColor.hex : '#111111';
          clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg');
          if (!clone.getAttribute('width')) clone.setAttribute('width', String(rect.width));
          if (!clone.getAttribute('height')) clone.setAttribute('height', String(rect.height));
          let rawSvg = clone.outerHTML.replace(/currentColor/gi, hexColor);
          svgs.push({
            id: el.id || ('svg_' + (++order)),
            z: ++order,
            x: rect.left,
            y: rect.top,
            w: rect.width,
            h: rect.height,
            svgXml: rawSvg
          });
        }
        return;
      }

      if (tag === 'img' && rect.width >= 2 && rect.height >= 2) {
        images.push({
          id: el.id || ('img_' + (++order)),
          z: ++order,
          x: rect.left,
          y: rect.top,
          w: rect.width,
          h: rect.height,
          src: el.currentSrc || el.getAttribute('src') || ''
        });
        return;
      }

      if (tag !== 'html' && tag !== 'body' && rect.width >= 2 && rect.height >= 2) {
        const elOp = parseFloat(cs.opacity || '1');
        const fill = parseRgba(cs.backgroundColor) || extractGradientColor(cs.backgroundImage);

        const btW = parseFloat(cs.borderTopWidth || '0');
        const brW = parseFloat(cs.borderRightWidth || '0');
        const bbW = parseFloat(cs.borderBottomWidth || '0');
        const blW = parseFloat(cs.borderLeftWidth || '0');
        const btC = btW > 0 && cs.borderTopStyle !== 'none' ? parseRgba(cs.borderTopColor) : null;
        const blC = blW > 0 && cs.borderLeftStyle !== 'none' ? parseRgba(cs.borderLeftColor) : null;
        const bbC = bbW > 0 && cs.borderBottomStyle !== 'none' ? parseRgba(cs.borderBottomColor) : null;
        const brC = brW > 0 && cs.borderRightStyle !== 'none' ? parseRgba(cs.borderRightColor) : null;

        const allFourBorders = btW > 0 && brW > 0 && bbW > 0 && blW > 0 && btC;
        const hasShadow = cs.boxShadow && cs.boxShadow !== 'none';
        const rad = parseFloat(cs.borderTopLeftRadius || '0') || 0;

        if (fill || allFourBorders) {
          boxes.push({
            id: el.id || (tag + '_' + (++order)),
            tag: tag,
            z: ++order,
            x: rect.left,
            y: rect.top,
            w: rect.width,
            h: rect.height,
            radius: rad,
            opacity: elOp,
            fill: fill,
            stroke: allFourBorders ? {
              hex: btC.hex,
              opacity: btC.opacity,
              width: (btW + brW + bbW + blW) / 4.0,
              dashed: cs.borderTopStyle === 'dashed' || cs.borderTopStyle === 'dotted'
            } : null,
            hasShadow: Boolean(hasShadow)
          });
        }

        // Single-side accent borders (e.g. border-left callout bar or border-bottom divider)
        if (!allFourBorders) {
          if (blW >= 2 && blC && btW === 0 && brW === 0) {
            boxes.push({
              id: (el.id || tag) + '_accent_l_' + (++order),
              tag: 'accent',
              z: ++order,
              x: rect.left,
              y: rect.top,
              w: blW,
              h: rect.height,
              radius: Math.min(rad, blW / 2),
              opacity: elOp,
              fill: blC,
              stroke: null,
              hasShadow: false
            });
          }
          if (bbW >= 1 && bbC && btW === 0 && blW === 0 && brW === 0) {
            boxes.push({
              id: (el.id || tag) + '_divider_b_' + (++order),
              tag: 'hr',
              z: ++order,
              x: rect.left,
              y: rect.bottom - bbW,
              w: rect.width,
              h: Math.max(1, bbW),
              radius: 0,
              opacity: elOp,
              fill: bbC,
              stroke: null,
              hasShadow: false
            });
          }
        }
      }

      for (const ch of el.childNodes) {
        walk(ch, insideSvg);
      }
    } else if (node.nodeType === Node.TEXT_NODE && !insideSvg) {
      const raw = node.nodeValue || '';
      if (!raw.trim()) return;
      const parent = node.parentElement;
      if (!parent) return;
      const cs = window.getComputedStyle(parent);
      if (!isVisible(parent, cs)) return;

      const range = document.createRange();
      range.selectNodeContents(node);
      const clientRects = Array.from(range.getClientRects()).filter(r => r.width > 0.5 && r.height > 0.5);
      if (clientRects.length === 0) return;

      let minX = Infinity, minY = Infinity, maxX = -Infinity, maxY = -Infinity;
      for (const r of clientRects) {
        minX = Math.min(minX, r.left);
        minY = Math.min(minY, r.top);
        maxX = Math.max(maxX, r.right);
        maxY = Math.max(maxY, r.bottom);
      }

      const fg = parseRgba(cs.color) || { hex: '#111111', opacity: 1.0 };
      const fw = cs.fontWeight || '400';
      const isBold = fw === 'bold' || parseInt(fw, 10) >= 600;
      const isItalic = cs.fontStyle === 'italic';
      const alignRaw = cs.textAlign || 'left';
      let align = 'left';
      if (alignRaw.includes('center')) align = 'center';
      else if (alignRaw.includes('right') || alignRaw === 'end') align = 'right';

      texts.push({
        z: ++order,
        parentTag: parent.tagName.toLowerCase(),
        parentRect: (() => { const pr = parent.getBoundingClientRect(); return [pr.left, pr.top, pr.width, pr.height]; })(),
        text: raw.replace(/\s+/g, ' ').trim(),
        lineCount: clientRects.length,
        x: minX,
        y: minY,
        w: maxX - minX,
        h: maxY - minY,
        fontFamily: cs.fontFamily || 'Microsoft YaHei',
        fontSize: parseFloat(cs.fontSize || '16'),
        lineHeight: parseFloat(cs.lineHeight) || null,
        bold: isBold,
        italic: isItalic,
        color: fg.hex,
        opacity: fg.opacity * parseFloat(cs.opacity || '1'),
        align: align
      });
    }
  }

  walk(document.body, false);

  const payload = {
    canvasWidth: Math.ceil(maxRight),
    canvasHeight: Math.ceil(maxBottom),
    background: pageBg.hex,
    title: document.title || '',
    boxes,
    texts,
    svgs,
    images
  };

  const dumpEl = document.createElement('script');
  dumpEl.id = '__fig2pptx_dom_dump';
  dumpEl.type = 'application/json';
  dumpEl.textContent = JSON.stringify(payload);
  document.body.appendChild(dumpEl);
})();
"""


def _extract_dom_via_browser(
    html_path: Path,
    viewport_width: int = 1600,
    viewport_height: int = 1000,
    timeout_sec: int = 30,
) -> dict[str, Any]:
    browser = find_browser_executable()
    if browser is None:
        raise RuntimeError("No local Edge/Chrome executable found for HTML DOM layout extraction.")

    raw_html = html_path.read_text(encoding="utf-8", errors="replace")
    injected = inject_offline_html_guards(
        raw_html, base_dir=html_path.parent, extra_script_js=_DOM_EXTRACTOR_JS
    )

    with tempfile.TemporaryDirectory(prefix="fig2pptx_html_") as tmp:
        probe_html = Path(tmp) / "probe.html"
        probe_html.write_text(injected, encoding="utf-8")

        cmd = [
            str(browser),
            *OFFLINE_BROWSER_FLAGS,
            "--virtual-time-budget=1500",
            f"--window-size={viewport_width},{viewport_height}",
            "--dump-dom",
            probe_html.as_uri(),
        ]
        res = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout_sec,
        )
        if res.returncode != 0:
            raise RuntimeError(f"Headless browser DOM dump failed (code={res.returncode}): {res.stderr.strip()}")

        m = _DUMP_RE.search(res.stdout)
        if not m:
            raise RuntimeError("Failed to locate __fig2pptx_dom_dump JSON in headless DOM output.")
        return json.loads(m.group(1))


def import_html(
    path: str | Path,
    slide_mode: Literal["16:9", "match"] = "16:9",
    viewport_width: int = 1600,
    viewport_height: int = 1000,
    assets_dir: Optional[str | Path] = None,
    font_resolver: Optional[FontResolver] = None,
    consolidate_icons: bool = True,
) -> SceneGraph:
    """Import an HTML/CSS diagram into SceneGraph IR."""
    html_p = Path(path).resolve()
    dom = _extract_dom_via_browser(html_p, viewport_width=viewport_width, viewport_height=viewport_height)
    resolver = font_resolver or default_font_resolver()

    cw = float(max(320, dom.get("canvasWidth", viewport_width)))
    ch = float(max(200, dom.get("canvasHeight", viewport_height)))
    bg_hex = dom.get("background") or "#FFFFFF"

    nodes: list[SceneNode] = []
    edges: list[SceneEdge] = []

    work_assets = Path(assets_dir).resolve() if assets_dir else html_p.parent / f"{html_p.stem}_assets"

    # 1. Visual CSS Boxes & Dividers
    for idx, b in enumerate(dom.get("boxes", [])):
        x, y, w, h = float(b["x"]), float(b["y"]), float(b["w"]), float(b["h"])
        rad = float(b.get("radius", 0.0) or 0.0)
        b_op = float(b.get("opacity", 1.0))

        fill_info = b.get("fill")
        stroke_info = b.get("stroke")

        # Thin divider bars -> crisp SceneEdge (safely handle border-only <hr> with fill_info=None)
        if b.get("tag") == "hr" or (h <= 3.5 and w >= 24.0 and not stroke_info and fill_info):
            line_src = fill_info or stroke_info
            if line_src is None:
                continue
            line_w = max(1.0, float(stroke_info["width"]) if (not fill_info and stroke_info) else h)
            edges.append(
                SceneEdge(
                    id=f"html_line_{idx}",
                    points=[(x, y + h * 0.5), (x + w, y + h * 0.5)],
                    routing="straight",
                    z=int(b["z"]) * 10,
                    stroke=StrokeStyle(
                        color=line_src["hex"],
                        widthPx=line_w,
                        opacity=max(0.0, min(1.0, line_src["opacity"] * b_op)),
                        dashArray=[6.0, 4.0] if (stroke_info and stroke_info.get("dashed")) else None,
                    ),
                    source=SourceMeta(kind="html", sourceId=b.get("id"), sourceTag=b.get("tag")),
                    editPolicy="native",
                )
            )
            continue

        fill = (
            FillStyle(color=fill_info["hex"], opacity=max(0.0, min(1.0, fill_info["opacity"] * b_op)))
            if fill_info
            else None
        )
        stroke = (
            StrokeStyle(
                color=stroke_info["hex"],
                widthPx=max(1.0, float(stroke_info["width"])),
                opacity=max(0.0, min(1.0, stroke_info["opacity"] * b_op)),
                dashArray=[6.0, 4.0] if stroke_info.get("dashed") else None,
            )
            if stroke_info
            else None
        )
        shadow = ShadowStyle() if b.get("hasShadow") else None

        min_dim = min(w, h)
        if rad >= min_dim * 0.48 and abs(w - h) <= 4.0:
            ntype: Literal["rect", "roundRect", "circle"] = "circle"
            cr = None
        elif rad >= 1.5:
            ntype = "roundRect"
            cr = min(rad, min_dim * 0.5)
        else:
            ntype = "rect"
            cr = None

        # Skip full-bleed root wrapper whose background equals canvas background and has no border
        if w >= cw * 0.96 and h >= ch * 0.96 and stroke is None and fill and fill.color == bg_hex:
            continue

        nodes.append(
            SceneNode(
                id=f"html_box_{idx}_{re.sub(r'[^a-zA-Z0-9_]', '_', str(b.get('id', '')))}",
                type=ntype,
                role="panel" if (w > cw * 0.5 or h > ch * 0.35) else "node",
                bbox=(x, y, w, h),
                z=int(b["z"]) * 10,
                cornerRadiusPx=cr,
                fill=fill,
                stroke=stroke,
                shadow=shadow,
                source=SourceMeta(kind="html", sourceId=b.get("id"), sourceTag=b.get("tag")),
                editPolicy="native",
            )
        )

    # 2. Embedded <svg> elements -> delegate directly to V0.1 SVG importer!
    with tempfile.TemporaryDirectory(prefix="fig2pptx_inlinesvg_") as svg_tmp:
        for s_idx, s in enumerate(dom.get("svgs", [])):
            raw_svg_xml = s["svgXml"]
            sw = float(s["w"])
            sh = float(s["h"])
            # Consolidate small text-free inline <svg> icons when consolidate_icons is enabled
            if consolidate_icons and max(sw, sh) <= 120.0 and "<text" not in raw_svg_xml.lower():
                raw_svg_xml = re.sub(
                    r"(<svg[^>]*>)(.*)(</svg\s*>)",
                    lambda m: f'{m.group(1)}<g id="icon-html-{s_idx}">{m.group(2)}</g>{m.group(3)}',
                    raw_svg_xml,
                    count=1,
                    flags=re.S | re.I,
                )
            svg_file = Path(svg_tmp) / f"inline_{s_idx}.svg"
            svg_file.write_text(raw_svg_xml, encoding="utf-8")
            try:
                sub_scene = import_svg(svg_file, consolidate_icons=consolidate_icons, attach_text_to_shapes=False)
            except Exception:
                continue

            sx = float(s["x"])
            sy = float(s["y"])
            scale_x = sw / max(sub_scene.canvas.width, 1e-6)
            scale_y = sh / max(sub_scene.canvas.height, 1e-6)
            avg_sc = 0.5 * (scale_x + scale_y)
            base_z = int(s["z"]) * 10

            for sub_n in sub_scene.nodes:
                if sub_n.role == "background":
                    continue
                nx, ny, nw, nh = sub_n.bbox
                mapped_box = (sx + nx * scale_x, sy + ny * scale_y, nw * scale_x, nh * scale_y)
                sub_copy = sub_n.model_copy(deep=True)
                sub_copy.id = f"html_svg{s_idx}_{sub_n.id}"
                sub_copy.bbox = mapped_box
                sub_copy.sourceBBox = mapped_box
                sub_copy.z = base_z + sub_n.z
                sub_copy.source.kind = "html"
                if sub_copy.cornerRadiusPx is not None:
                    sub_copy.cornerRadiusPx *= avg_sc
                if sub_copy.stroke:
                    sub_copy.stroke.widthPx *= avg_sc
                if sub_copy.text:
                    sub_copy.text.insetPx = tuple(v * avg_sc for v in sub_copy.text.insetPx)  # type: ignore[assignment]
                    for p_sub in sub_copy.text.paragraphs:
                        if p_sub.lineHeightPx is not None:
                            p_sub.lineHeightPx *= avg_sc
                        p_sub.spaceBeforePx *= avg_sc
                        p_sub.spaceAfterPx *= avg_sc
                        for r_sub in p_sub.runs:
                            r_sub.fontSizePx = max(6.0, r_sub.fontSizePx * avg_sc)
                if sub_copy.vectorPaths:
                    for vp in sub_copy.vectorPaths:
                        for cmd in vp.commands:
                            if cmd[0] in ("M", "L"):
                                cmd[1] = sx + cmd[1] * scale_x
                                cmd[2] = sy + cmd[2] * scale_y
                            elif cmd[0] == "C":
                                cmd[1] = sx + cmd[1] * scale_x
                                cmd[2] = sy + cmd[2] * scale_y
                                cmd[3] = sx + cmd[3] * scale_x
                                cmd[4] = sy + cmd[4] * scale_y
                                cmd[5] = sx + cmd[5] * scale_x
                                cmd[6] = sy + cmd[6] * scale_y
                nodes.append(sub_copy)

            for sub_e in sub_scene.edges:
                e_copy = sub_e.model_copy(deep=True)
                e_copy.id = f"html_svg{s_idx}_{sub_e.id}"
                e_copy.z = base_z + sub_e.z
                e_copy.fromNode = None
                e_copy.toNode = None
                e_copy.stroke.widthPx *= avg_sc
                e_copy.points = [(sx + px * scale_x, sy + py * scale_y) for px, py in sub_e.points]
                if e_copy.cubicSegments:
                    e_copy.cubicSegments = [
                        (
                            sx + c0 * scale_x,
                            sy + c1 * scale_y,
                            sx + c2 * scale_x,
                            sy + c3 * scale_y,
                            sx + c4 * scale_x,
                            sy + c5 * scale_y,
                            sx + c6 * scale_x,
                            sy + c7 * scale_y,
                        )
                        for c0, c1, c2, c3, c4, c5, c6, c7 in e_copy.cubicSegments
                    ]
                e_copy.source.kind = "html"
                edges.append(e_copy)

    # 3. <img> assets (local files strictly bounded to HTML directory, or data: URIs normalized to PNG)
    allowed_img_roots = [html_p.parent.resolve(), work_assets.resolve()]
    for i_idx, im in enumerate(dom.get("images", [])):
        src = str(im.get("src", "")).strip()
        img_file: Optional[Path] = None
        if src.startswith("data:image/"):
            m_b64 = re.match(r"data:image/([a-zA-Z0-9+\-.]+);base64,(.+)", src, flags=re.S)
            if m_b64:
                import hashlib

                raw_bytes = base64.b64decode(m_b64.group(2))
                work_assets.mkdir(parents=True, exist_ok=True)
                digest = hashlib.sha256(raw_bytes).hexdigest()[:10]
                out_f = work_assets / f"html_img_{i_idx}_{digest}.png"
                try:
                    with Image.open(io.BytesIO(raw_bytes)) as pil_im:
                        pil_im.convert("RGBA").save(out_f, format="PNG")
                    img_file = out_f
                except Exception:
                    continue
        elif src.startswith(("http://", "https://")):
            # Offline default: never fetch remote images
            continue
        elif src:
            candidate_raw = src
            if src.startswith("file:///"):
                import urllib.request

                candidate_raw = urllib.request.url2pathname(src[7:])
            resolved, err = resolve_safe_resource_path(
                candidate_raw, base_dir=html_p.parent, allowed_roots=allowed_img_roots
            )
            if err is None and resolved is not None and resolved.exists():
                img_file = resolved

        if img_file and img_file.exists():
            nodes.append(
                SceneNode(
                    id=f"html_img_{i_idx}",
                    type="image",
                    role="image",
                    bbox=(float(im["x"]), float(im["y"]), float(im["w"]), float(im["h"])),
                    z=int(im["z"]) * 10,
                    imagePath=str(img_file),
                    source=SourceMeta(kind="html", sourceId=im.get("id"), sourceTag="img"),
                    editPolicy="raster",
                )
            )

    # 4. Text nodes
    for t_idx, t in enumerate(dom.get("texts", [])):
        content = str(t.get("text", "")).strip()
        if not content:
            continue
        fp = resolver.resolve(t.get("fontFamily"))
        fsize = float(t.get("fontSize", 16.0))
        bold = bool(t.get("bold", False))
        italic = bool(t.get("italic", False))
        color = str(t.get("color", "#111111"))
        op = max(0.0, min(1.0, float(t.get("opacity", 1.0))))
        align: Literal["left", "center", "right"] = t.get("align", "left")
        line_count = int(t.get("lineCount", 1))
        lh = float(t["lineHeight"]) if t.get("lineHeight") else None

        run = TextRun(
            content=content,
            fontEastAsia=fp.east_asia,
            fontLatin=fp.latin,
            fontSizePx=fsize,
            bold=bold,
            italic=italic,
            color=color,
            opacity=op,
        )
        para = TextParagraph(runs=[run], align=align, lineHeightPx=lh)
        meas = measure_paragraph_px(para, resolver=resolver)

        tx, ty, tw, th = float(t["x"]), float(t["y"]), float(t["w"]), float(t["h"])
        wrap = line_count > 1
        if not wrap:
            padded_w = max(tw, meas.width_px) * 1.10 + 12.0
            if align == "center":
                bx = (tx + tw * 0.5) - padded_w * 0.5
            elif align == "right":
                bx = (tx + tw) - padded_w
            else:
                bx = tx - 2.0
            bh = max(th + 4.0, meas.height_px + 2.0)
            by = (ty + th * 0.5) - bh * 0.5
        else:
            # Multi-line wrapped paragraph: use parent container width slightly padded so wrapping matches browser
            pr_x, _, pr_w, _ = t.get("parentRect", [tx, ty, tw, th])
            padded_w = max(tw * 1.06 + 8.0, min(pr_w + 6.0, tw * 1.15 + 14.0))
            bx = tx - 3.0 if align == "left" else ((tx + tw * 0.5) - padded_w * 0.5)
            bh = th + fsize * 0.35
            by = ty - 2.0

        nodes.append(
            SceneNode(
                id=f"html_text_{t_idx}",
                type="text",
                role="label",
                bbox=(bx, by, padded_w, bh),
                z=int(t["z"]) * 10,
                text=TextBlock(
                    paragraphs=[para],
                    verticalAlign="top" if wrap else "middle",
                    wrap=wrap,
                    expectedLines=max(1, line_count),
                    insetPx=(2.0, 1.0, 2.0, 1.0),
                ),
                source=SourceMeta(kind="html", sourceTag=t.get("parentTag", "text")),
                editPolicy="native",
            )
        )

    # Snap any extracted SVG connector arrows to HTML card boxes!
    card_targets = [
        n
        for n in nodes
        if n.type in ("rect", "roundRect", "circle", "ellipse")
        and n.role == "node"
    ]
    for ed in edges:
        if len(ed.points) < 2:
            continue
        for end_name, pt in (("from", ed.points[0]), ("to", ed.points[-1])):
            best_id = None
            best_port: Optional[Literal["top", "right", "bottom", "left"]] = None
            best_d = 22.0
            for c in card_targets:
                cx, cy, cw_b, ch_b = c.bbox
                sides: list[tuple[Literal["top", "right", "bottom", "left"], float, float]] = [
                    ("top", max(cx, min(pt[0], cx + cw_b)), cy),
                    ("bottom", max(cx, min(pt[0], cx + cw_b)), cy + ch_b),
                    ("left", cx, max(cy, min(pt[1], cy + ch_b))),
                    ("right", cx + cw_b, max(cy, min(pt[1], cy + ch_b))),
                ]
                for pname, sx, sy in sides:
                    d = math.hypot(pt[0] - sx, pt[1] - sy)
                    if d < best_d:
                        best_d = d
                        best_id = c.id
                        best_port = pname
            if best_id and best_port:
                if end_name == "from":
                    ed.fromNode, ed.fromPort = best_id, best_port
                else:
                    ed.toNode, ed.toPort = best_id, best_port

    nodes.sort(key=lambda n: n.z)
    edges.sort(key=lambda e: e.z)

    scene = SceneGraph(
        schemaVersion="0.1",
        title=dom.get("title") or html_p.stem,
        canvas=CanvasSpec(
            width=cw,
            height=ch,
            unit="px",
            background=bg_hex,
            slideMode=slide_mode,
        ),
        nodes=nodes,
        edges=edges,
        metadata={
            "sourceFile": str(html_p),
            "importer": "html",
            "viewportWidth": viewport_width,
            "viewportHeight": viewport_height,
        },
    )
    scene._trusted_resource_roots = [html_p.parent.resolve(), work_assets.resolve()]
    return scene

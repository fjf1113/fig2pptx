"""Deterministic SVG -> SceneGraph IR importer.

Handles:
- CSS <style> rules (tag, .class, #id) + inline styles + presentation attribute inheritance
- <defs> markers (arrowheads) and <feDropShadow> filters
- Nested <g> transforms (translate, scale, rotate, matrix)
- Multi-line <text> with <tspan x/y/dx/dy>
- Font-metrics-based exact text bounding boxes (Latin + EastAsia)
- Automatic shape-to-text attachment (with asymmetric inset for icon-shifted labels)
- Consolidation of small multi-path vector icons (<g id="icon-...">) into single native vector shapes
- Connector extraction (straight, elbow/polyline, cubic Bezier curves) and automatic node port snapping
"""

from __future__ import annotations

import math
import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal, Optional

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
    VectorSubPath,
)
from fig2pptx.layout.fonts import FontResolver, default_font_resolver
from fig2pptx.layout.svg_path import (
    Affine2D,
    ellipse_to_commands,
    parse_svg_path,
    parse_transform,
    path_bbox,
    rect_to_commands,
)
from fig2pptx.layout.text_metrics import measure_paragraph_px

_STYLE_RULE_RE = re.compile(r"([^{]+)\{([^}]*)\}")
_URL_ID_RE = re.compile(r"url\(\s*#([^)\s]+)\s*\)")
_NUM_UNIT_RE = re.compile(r"^\s*([+-]?(?:\d+\.?\d*|\.\d+))")

_NAMED_COLORS = {
    "white": "#FFFFFF",
    "black": "#000000",
    "red": "#FF0000",
    "green": "#008000",
    "blue": "#0000FF",
    "gray": "#808080",
    "grey": "#808080",
    "transparent": "none",
}

_INHERITABLE_PROPS = {
    "fill",
    "fill-opacity",
    "stroke",
    "stroke-width",
    "stroke-opacity",
    "stroke-dasharray",
    "stroke-linecap",
    "stroke-linejoin",
    "font-family",
    "font-size",
    "font-weight",
    "font-style",
    "text-anchor",
    "opacity",
    "marker-start",
    "marker-end",
}

_SHAPE_TAGS = {"rect", "circle", "ellipse", "path", "line", "polyline", "polygon"}


def _local_tag(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _parse_float(val: Optional[str], default: float = 0.0) -> float:
    if val is None:
        return default
    m = _NUM_UNIT_RE.match(str(val))
    if not m:
        return default
    return float(m.group(1))


def _normalize_color(val: Optional[str]) -> Optional[str]:
    if not val:
        return None
    s = val.strip()
    low = s.lower()
    if low in ("none", "transparent"):
        return None
    if low in _NAMED_COLORS:
        c = _NAMED_COLORS[low]
        return None if c == "none" else c
    if s.startswith("#"):
        h = s[1:]
        if len(h) == 3:
            return "#" + "".join(ch * 2 for ch in h).upper()
        if len(h) == 6:
            return "#" + h.upper()
    rgb = re.match(r"rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)", low)
    if rgb:
        r, g, b = (max(0, min(255, int(rgb.group(i)))) for i in (1, 2, 3))
        return f"#{r:02X}{g:02X}{b:02X}"
    return None


def _parse_inline_style(style_str: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for part in style_str.split(";"):
        if ":" not in part:
            continue
        k, v = part.split(":", 1)
        k, v = k.strip().lower(), v.strip()
        if k:
            out[k] = v
    return out


def _parse_css_rules(root: ET.Element) -> dict[str, dict[str, str]]:
    rules: dict[str, dict[str, str]] = {}
    for el in root.iter():
        if _local_tag(el.tag) != "style" or not el.text:
            continue
        css_text = re.sub(r"/\*.*?\*/", "", el.text, flags=re.S)
        for match in _STYLE_RULE_RE.finditer(css_text):
            selectors = [s.strip() for s in match.group(1).split(",") if s.strip()]
            props = _parse_inline_style(match.group(2))
            for sel in selectors:
                rules.setdefault(sel, {}).update(props)
    return rules


def _parse_defs(root: ET.Element) -> tuple[dict[str, str], dict[str, ShadowStyle]]:
    """Parse <marker> and <filter> definitions from <defs>."""
    markers: dict[str, str] = {}
    shadows: dict[str, ShadowStyle] = {}

    for el in root.iter():
        tag = _local_tag(el.tag)
        el_id = el.attrib.get("id")
        if not el_id:
            continue
        if tag == "marker":
            # Default triangle arrowhead for markers containing path/polygon
            markers[el_id] = "triangle"
        elif tag == "filter":
            for child in el:
                if _local_tag(child.tag) == "feDropShadow":
                    color = _normalize_color(child.attrib.get("flood-color")) or "#163A63"
                    shadows[el_id] = ShadowStyle(
                        dx=_parse_float(child.attrib.get("dx"), 0.0),
                        dy=_parse_float(child.attrib.get("dy"), 2.0),
                        blur=_parse_float(child.attrib.get("stdDeviation"), 2.0) * 2.0,
                        color=color,
                        opacity=_parse_float(child.attrib.get("flood-opacity"), 0.15),
                    )
                    break
    return markers, shadows


def _extract_url_id(val: Optional[str]) -> Optional[str]:
    if not val:
        return None
    m = _URL_ID_RE.search(val)
    return m.group(1) if m else None


def _parse_dasharray(val: Optional[str]) -> Optional[list[float]]:
    if not val or val.strip().lower() == "none":
        return None
    nums = [float(x) for x in re.findall(r"[+-]?(?:\d+\.?\d*|\.\d+)", val)]
    return nums if nums else None


@dataclass
class _RawText:
    id: str
    group_id: Optional[str]
    z: int
    anchor: Literal["left", "center", "right"]
    anchor_x: float
    baseline_y: float
    paragraphs: list[TextParagraph]
    bbox: tuple[float, float, float, float]
    source_id: Optional[str]
    rotation_deg: float = 0.0


class _SvgParserContext:
    def __init__(
        self,
        root: ET.Element,
        font_resolver: FontResolver,
        consolidate_icons: bool = True,
        attach_text_to_shapes: bool = True,
    ) -> None:
        self.root = root
        self.font_resolver = font_resolver
        self.consolidate_icons = consolidate_icons
        self.attach_text_to_shapes = attach_text_to_shapes

        self.css_rules = _parse_css_rules(root)
        self.markers, self.shadows = _parse_defs(root)

        self.nodes: list[SceneNode] = []
        self.edges: list[SceneEdge] = []
        self.raw_texts: list[_RawText] = []
        self._z_counter = 0
        self._used_ids: set[str] = set()
        self._reserved_source_ids: set[str] = {
            re.sub(r"[^a-zA-Z0-9_\-]", "_", el.attrib["id"]).strip("_")
            for el in root.iter()
            if el.attrib.get("id")
        }

    def next_z(self) -> int:
        self._z_counter += 1
        return self._z_counter

    def unique_id(self, base: str, is_explicit_source_id: bool = False) -> str:
        clean = re.sub(r"[^a-zA-Z0-9_\-]", "_", base).strip("_") or "obj"
        if is_explicit_source_id and clean not in self._used_ids:
            self._used_ids.add(clean)
            return clean
        if not is_explicit_source_id and clean not in self._used_ids and clean not in self._reserved_source_ids:
            self._used_ids.add(clean)
            return clean
        idx = 1
        while True:
            cand = f"{clean}_{idx}"
            if cand not in self._used_ids and (is_explicit_source_id or cand not in self._reserved_source_ids):
                self._used_ids.add(cand)
                return cand
            idx += 1

    def compute_style(self, el: ET.Element, parent_style: dict[str, str]) -> dict[str, str]:
        style = {k: v for k, v in parent_style.items() if k in _INHERITABLE_PROPS}
        tag = _local_tag(el.tag)

        # 1. Tag CSS
        if tag in self.css_rules:
            style.update(self.css_rules[tag])

        # 2. Class CSS
        classes = (el.attrib.get("class") or "").split()
        for cls in classes:
            if f".{cls}" in self.css_rules:
                style.update(self.css_rules[f".{cls}"])

        # 3. ID CSS
        el_id = el.attrib.get("id")
        if el_id and f"#{el_id}" in self.css_rules:
            style.update(self.css_rules[f"#{el_id}"])

        # 4. Presentation attributes (including display & visibility!)
        for attr in (
            "display",
            "visibility",
            "fill",
            "fill-opacity",
            "stroke",
            "stroke-width",
            "stroke-opacity",
            "stroke-dasharray",
            "stroke-linecap",
            "stroke-linejoin",
            "font-family",
            "font-size",
            "font-weight",
            "font-style",
            "text-anchor",
            "opacity",
            "marker-start",
            "marker-end",
            "filter",
        ):
            if attr in el.attrib:
                style[attr] = el.attrib[attr]

        # 5. Inline style overrides all
        if "style" in el.attrib:
            style.update(_parse_inline_style(el.attrib["style"]))

        return style

    def _build_fill(self, style: dict[str, str], default_fill: Optional[str] = "#000000") -> Optional[FillStyle]:
        raw = style.get("fill", default_fill)
        color = _normalize_color(raw)
        if color is None:
            return None
        op = _parse_float(style.get("opacity"), 1.0) * _parse_float(style.get("fill-opacity"), 1.0)
        return FillStyle(color=color, opacity=max(0.0, min(1.0, op)))

    def _build_stroke(self, style: dict[str, str], transform: Affine2D) -> Optional[StrokeStyle]:
        raw = style.get("stroke")
        color = _normalize_color(raw)
        if color is None:
            return None
        w = _parse_float(style.get("stroke-width"), 1.0) * transform.avg_scale
        if w <= 0:
            return None
        op = _parse_float(style.get("opacity"), 1.0) * _parse_float(style.get("stroke-opacity"), 1.0)
        cap_raw = style.get("stroke-linecap", "butt").lower()
        cap: Literal["flat", "round", "square"] = (
            "round" if cap_raw == "round" else ("square" if cap_raw == "square" else "flat")
        )
        join_raw = style.get("stroke-linejoin", "miter").lower()
        join: Literal["miter", "round", "bevel"] = (
            "round" if join_raw == "round" else ("bevel" if join_raw == "bevel" else "miter")
        )
        return StrokeStyle(
            color=color,
            widthPx=w,
            opacity=max(0.0, min(1.0, op)),
            dashArray=_parse_dasharray(style.get("stroke-dasharray")),
            lineCap=cap,
            lineJoin=join,
        )

    def _build_shadow(self, style: dict[str, str]) -> Optional[ShadowStyle]:
        fid = _extract_url_id(style.get("filter"))
        if fid and fid in self.shadows:
            return self.shadows[fid]
        return None

    def _is_icon_group(self, g_el: ET.Element, parent_transform: Affine2D) -> bool:
        if not self.consolidate_icons:
            return False
        gid = (g_el.attrib.get("id") or "").lower()
        children = list(g_el)
        if not children:
            return False
        # Must not contain text or nested groups
        for ch in children:
            ctag = _local_tag(ch.tag)
            if ctag not in _SHAPE_TAGS:
                return False

        # Explicit icon-* naming
        if gid.startswith("icon-") or gid.startswith("icon_"):
            return True

        # Or small multi-path vector cluster (<= 96px) with no text
        if len(children) >= 2 and all(_local_tag(c.tag) in _SHAPE_TAGS for c in children):
            t = parent_transform.compose(parse_transform(g_el.attrib.get("transform")))
            xs, ys = [], []
            for ch in children:
                cmds = self._element_to_commands(ch, t)
                if cmds:
                    bx, by, bw, bh = path_bbox(cmds)
                    xs.extend([bx, bx + bw])
                    ys.extend([by, by + bh])
            if xs and max(max(xs) - min(xs), max(ys) - min(ys)) <= 96.0:
                return True
        return False

    def _element_to_commands(self, el: ET.Element, transform: Affine2D) -> list[list[Any]]:
        tag = _local_tag(el.tag)
        t = transform.compose(parse_transform(el.attrib.get("transform")))
        if tag == "path":
            d = el.attrib.get("d", "")
            cmds, _ = parse_svg_path(d, transform=t)
            return cmds
        if tag == "rect":
            x = _parse_float(el.attrib.get("x"), 0.0)
            y = _parse_float(el.attrib.get("y"), 0.0)
            w = _parse_float(el.attrib.get("width"), 0.0)
            h = _parse_float(el.attrib.get("height"), 0.0)
            rx = _parse_float(el.attrib.get("rx"), _parse_float(el.attrib.get("ry"), 0.0))
            return rect_to_commands(x, y, w, h, rx, transform=t)
        if tag == "circle":
            cx = _parse_float(el.attrib.get("cx"), 0.0)
            cy = _parse_float(el.attrib.get("cy"), 0.0)
            r = _parse_float(el.attrib.get("r"), 0.0)
            return ellipse_to_commands(cx, cy, r, r, transform=t)
        if tag == "ellipse":
            cx = _parse_float(el.attrib.get("cx"), 0.0)
            cy = _parse_float(el.attrib.get("cy"), 0.0)
            rx = _parse_float(el.attrib.get("rx"), 0.0)
            ry = _parse_float(el.attrib.get("ry"), 0.0)
            return ellipse_to_commands(cx, cy, rx, ry, transform=t)
        if tag == "line":
            x1, y1 = _parse_float(el.attrib.get("x1")), _parse_float(el.attrib.get("y1"))
            x2, y2 = _parse_float(el.attrib.get("x2")), _parse_float(el.attrib.get("y2"))
            p1, p2 = t.apply(x1, y1), t.apply(x2, y2)
            return [["M", *p1], ["L", *p2]]
        if tag in ("polyline", "polygon"):
            nums = [float(v) for v in re.findall(r"[+-]?(?:\d+\.?\d*|\.\d+)", el.attrib.get("points", ""))]
            pts = [t.apply(nums[i], nums[i + 1]) for i in range(0, len(nums) - 1, 2)]
            if not pts:
                return []
            cmds = [["M", *pts[0]]] + [["L", *p] for p in pts[1:]]
            if tag == "polygon":
                cmds.append(["Z"])
            return cmds
        return []

    def _emit_icon_group(
        self, g_el: ET.Element, style: dict[str, str], transform: Affine2D, group_id: Optional[str]
    ) -> None:
        # Merge only CONSECUTIVE child subpaths sharing the exact same effective (fill, stroke) so
        # monochrome icons consolidate into 1 vector shape while multi-color / layered icons preserve
        # exact paint order AND explicit fill="none" / stroke="none" overrides.
        runs: list[
            tuple[
                tuple[Optional[str], Optional[float], Optional[str], Optional[float]],
                Optional[FillStyle],
                Optional[StrokeStyle],
                list[VectorSubPath],
                list[list[Any]],
            ]
        ] = []

        for ch in g_el:
            ch_style = self.compute_style(ch, style)
            if ch_style.get("display") == "none" or ch_style.get("visibility") == "hidden":
                continue
            cmds = self._element_to_commands(ch, transform)
            if not cmds:
                continue
            closed = any(c[0] == "Z" for c in cmds)
            # ch_style already inherits parent <g> fill/stroke while respecting explicit fill="none"
            eff_fill = self._build_fill(ch_style, default_fill="none")
            eff_stroke = self._build_stroke(ch_style, transform)
            if eff_fill is None and eff_stroke is None:
                continue

            key = (
                eff_fill.color if eff_fill else None,
                round(eff_fill.opacity, 2) if eff_fill else None,
                eff_stroke.color if eff_stroke else None,
                round(eff_stroke.widthPx, 2) if eff_stroke else None,
            )
            sp = VectorSubPath(commands=cmds, closed=closed, fill=eff_fill, stroke=eff_stroke)
            if runs and runs[-1][0] == key:
                runs[-1][3].append(sp)
                runs[-1][4].extend(cmds)
            else:
                runs.append((key, eff_fill, eff_stroke, [sp], list(cmds)))

        if not runs:
            return

        el_id = g_el.attrib.get("id")
        for b_idx, (_, b_fill, b_stroke, subpaths, all_cmds) in enumerate(runs):
            bx, by, bw, bh = path_bbox(all_cmds)
            bw = max(bw, 1.0)
            bh = max(bh, 1.0)
            base_name = el_id or "icon"
            node_id = self.unique_id(
                base_name if b_idx == 0 else f"{base_name}_layer{b_idx}",
                is_explicit_source_id=bool(el_id and b_idx == 0),
            )
            self.nodes.append(
                SceneNode(
                    id=node_id,
                    type="vector",
                    role="icon",
                    bbox=(bx, by, bw, bh),
                    z=self.next_z(),
                    groupId=group_id,
                    fill=b_fill,
                    stroke=b_stroke,
                    vectorPaths=subpaths,
                    source=SourceMeta(kind="svg", sourceId=el_id, sourceTag="g"),
                    editPolicy="native",
                )
            )

    def _emit_rect(
        self, el: ET.Element, style: dict[str, str], transform: Affine2D, group_id: Optional[str]
    ) -> None:
        x = _parse_float(el.attrib.get("x"), 0.0)
        y = _parse_float(el.attrib.get("y"), 0.0)
        w = _parse_float(el.attrib.get("width"), 0.0)
        h = _parse_float(el.attrib.get("height"), 0.0)
        if w <= 0 or h <= 0:
            return
        rx = _parse_float(el.attrib.get("rx"), _parse_float(el.attrib.get("ry"), 0.0))

        # Decompose affine rotation + scale around center so rotate(45) never collapses bbox!
        sx = math.hypot(transform.a, transform.b)
        sy = math.hypot(transform.c, transform.d)
        rot_deg = math.degrees(math.atan2(transform.b, transform.a)) % 360.0
        tcx, tcy = transform.apply(x + w * 0.5, y + h * 0.5)
        bw, bh = w * sx, h * sy
        bx, by = tcx - bw * 0.5, tcy - bh * 0.5
        rx_scaled = rx * transform.avg_scale

        el_id = el.attrib.get("id")
        role = "background" if el_id == "background" else "node"
        node_id = self.unique_id(
            el_id or (f"{group_id}_rect" if group_id else "rect"),
            is_explicit_source_id=bool(el_id),
        )

        self.nodes.append(
            SceneNode(
                id=node_id,
                type="roundRect" if rx_scaled > 0.5 else "rect",
                role=role,
                bbox=(bx, by, bw, bh),
                z=self.next_z(),
                groupId=group_id,
                cornerRadiusPx=rx_scaled if rx_scaled > 0.5 else None,
                rotationDeg=round(rot_deg, 2) if abs(rot_deg) > 0.05 else 0.0,
                fill=self._build_fill(style, default_fill="#000000"),
                stroke=self._build_stroke(style, transform),
                shadow=self._build_shadow(style),
                source=SourceMeta(kind="svg", sourceId=el_id, sourceTag="rect"),
                editPolicy="native",
            )
        )

    def _emit_ellipse_or_circle(
        self, el: ET.Element, style: dict[str, str], transform: Affine2D, group_id: Optional[str]
    ) -> None:
        tag = _local_tag(el.tag)
        cx = _parse_float(el.attrib.get("cx"), 0.0)
        cy = _parse_float(el.attrib.get("cy"), 0.0)
        if tag == "circle":
            rx = ry = _parse_float(el.attrib.get("r"), 0.0)
        else:
            rx = _parse_float(el.attrib.get("rx"), 0.0)
            ry = _parse_float(el.attrib.get("ry"), 0.0)
        if rx <= 0 or ry <= 0:
            return

        sx = math.hypot(transform.a, transform.b)
        sy = math.hypot(transform.c, transform.d)
        rot_deg = math.degrees(math.atan2(transform.b, transform.a)) % 360.0
        tcx, tcy = transform.apply(cx, cy)
        bw, bh = 2.0 * rx * sx, 2.0 * ry * sy
        bx, by = tcx - bw * 0.5, tcy - bh * 0.5

        el_id = el.attrib.get("id")
        node_id = self.unique_id(
            el_id or (f"{group_id}_{tag}" if group_id else tag),
            is_explicit_source_id=bool(el_id),
        )

        self.nodes.append(
            SceneNode(
                id=node_id,
                type="circle" if tag == "circle" else "ellipse",
                role="badge" if max(bw, bh) <= 40 else "node",
                bbox=(bx, by, bw, bh),
                z=self.next_z(),
                groupId=group_id,
                rotationDeg=round(rot_deg, 2) if abs(rot_deg) > 0.05 else 0.0,
                fill=self._build_fill(style, default_fill="#000000"),
                stroke=self._build_stroke(style, transform),
                shadow=self._build_shadow(style),
                source=SourceMeta(kind="svg", sourceId=el_id, sourceTag=tag),
                editPolicy="native",
            )
        )

    def _emit_path_or_line(
        self, el: ET.Element, style: dict[str, str], transform: Affine2D, group_id: Optional[str]
    ) -> None:
        cmds = self._element_to_commands(el, transform)
        if not cmds:
            return

        fill = self._build_fill(style, default_fill="#000000")
        stroke = self._build_stroke(style, transform)
        start_mid = _extract_url_id(style.get("marker-start"))
        end_mid = _extract_url_id(style.get("marker-end"))
        start_arrow = self.markers.get(start_mid, "none") if start_mid else "none"
        end_arrow = self.markers.get(end_mid, "none") if end_mid else "none"
        closed = any(c[0] == "Z" for c in cmds)

        # Open stroked paths (or anything with arrows) -> split at every M into separate SceneEdges
        if stroke is not None and (fill is None or start_arrow != "none" or end_arrow != "none") and not closed:
            subpath_cmds: list[list[list[Any]]] = []
            cur_sub: list[list[Any]] = []
            for c in cmds:
                if c[0] == "M" and cur_sub:
                    subpath_cmds.append(cur_sub)
                    cur_sub = [c]
                else:
                    cur_sub.append(c)
            if cur_sub:
                subpath_cmds.append(cur_sub)

            el_id = el.attrib.get("id")
            for sub_idx, scmds in enumerate(subpath_cmds):
                has_cubic = any(c[0] == "C" for c in scmds)
                base_eid = el_id or (f"{group_id}_edge" if group_id else "edge")
                edge_id = self.unique_id(
                    base_eid if sub_idx == 0 else f"{base_eid}_sub{sub_idx}",
                    is_explicit_source_id=bool(el_id and sub_idx == 0),
                )
                sub_start_arrow = start_arrow if sub_idx == 0 else "none"
                sub_end_arrow = end_arrow if sub_idx == len(subpath_cmds) - 1 else "none"

                if has_cubic:
                    cubic_segs: list[tuple[float, float, float, float, float, float, float, float]] = []
                    pts: list[tuple[float, float]] = []
                    cur = (0.0, 0.0)
                    for c in scmds:
                        if c[0] == "M":
                            cur = (c[1], c[2])
                            pts.append(cur)
                        elif c[0] == "L":
                            nxt = (c[1], c[2])
                            cubic_segs.append((cur[0], cur[1], cur[0], cur[1], nxt[0], nxt[1], nxt[0], nxt[1]))
                            cur = nxt
                            pts.append(cur)
                        elif c[0] == "C":
                            nxt = (c[5], c[6])
                            cubic_segs.append((cur[0], cur[1], c[1], c[2], c[3], c[4], nxt[0], nxt[1]))
                            cur = nxt
                            pts.append(cur)
                    if not cubic_segs:
                        continue
                    self.edges.append(
                        SceneEdge(
                            id=edge_id,
                            points=pts,
                            cubicSegments=cubic_segs,
                            routing="curved",
                            z=self.next_z(),
                            stroke=stroke,
                            startArrow=sub_start_arrow,  # type: ignore[arg-type]
                            endArrow=sub_end_arrow,  # type: ignore[arg-type]
                            source=SourceMeta(kind="svg", sourceId=el_id, sourceTag=_local_tag(el.tag)),
                            editPolicy="native",
                        )
                    )
                    continue

                pts = [(c[1], c[2]) for c in scmds if c[0] in ("M", "L")]
                dedup: list[tuple[float, float]] = []
                for p in pts:
                    if not dedup or math.hypot(p[0] - dedup[-1][0], p[1] - dedup[-1][1]) > 0.2:
                        dedup.append(p)
                if len(dedup) < 2:
                    continue

                if len(dedup) == 2:
                    routing: Literal["straight", "elbow", "polyline", "curved"] = "straight"
                else:
                    is_ortho = all(
                        abs(dedup[i][0] - dedup[i + 1][0]) < 1.0 or abs(dedup[i][1] - dedup[i + 1][1]) < 1.0
                        for i in range(len(dedup) - 1)
                    )
                    routing = "elbow" if is_ortho else "polyline"

                self.edges.append(
                    SceneEdge(
                        id=edge_id,
                        points=dedup,
                        routing=routing,
                        z=self.next_z(),
                        stroke=stroke,
                        startArrow=sub_start_arrow,  # type: ignore[arg-type]
                        endArrow=sub_end_arrow,  # type: ignore[arg-type]
                        source=SourceMeta(kind="svg", sourceId=el_id, sourceTag=_local_tag(el.tag)),
                        editPolicy="native",
                    )
                )
            return

        # Otherwise emit as native custom vector node
        bx, by, bw, bh = path_bbox(cmds)
        if bw <= 0.1 and bh <= 0.1:
            return
        el_id = el.attrib.get("id")
        node_id = self.unique_id(el_id or "path")
        self.nodes.append(
            SceneNode(
                id=node_id,
                type="vector",
                role="shape",
                bbox=(bx, by, max(bw, 1.0), max(bh, 1.0)),
                z=self.next_z(),
                groupId=group_id,
                fill=fill,
                stroke=stroke,
                vectorPaths=[VectorSubPath(commands=cmds, closed=closed, fill=fill, stroke=stroke)],
                source=SourceMeta(kind="svg", sourceId=el_id, sourceTag=_local_tag(el.tag)),
                editPolicy="native",
            )
        )

    def _emit_text(
        self, el: ET.Element, style: dict[str, str], transform: Affine2D, group_id: Optional[str]
    ) -> None:
        base_x = _parse_float(el.attrib.get("x"), 0.0)
        base_y = _parse_float(el.attrib.get("y"), 0.0)
        font_size_px = _parse_float(style.get("font-size"), 16.0) * transform.avg_scale
        font_pair = self.font_resolver.resolve(style.get("font-family"))
        weight = str(style.get("font-weight", "400")).lower()
        bold = weight in ("bold", "700", "800", "900", "600")
        italic = str(style.get("font-style", "normal")).lower() == "italic"
        color = _normalize_color(style.get("fill")) or "#111111"
        opacity = max(0.0, min(1.0, _parse_float(style.get("opacity"), 1.0)))

        anchor_raw = style.get("text-anchor", "start").lower()
        align: Literal["left", "center", "right"] = (
            "center" if anchor_raw == "middle" else ("right" if anchor_raw == "end" else "left")
        )

        cur_x, cur_y = base_x, base_y
        rot_deg = math.degrees(math.atan2(transform.b, transform.a)) % 360.0
        rot_deg = round(rot_deg, 2) if abs(rot_deg) > 0.05 else 0.0

        def make_run(content: str, r_style: dict[str, str]) -> TextRun:
            r_fp = self.font_resolver.resolve(r_style.get("font-family"))
            r_size = _parse_float(r_style.get("font-size"), font_size_px / max(transform.avg_scale, 1e-6)) * transform.avg_scale
            r_w = str(r_style.get("font-weight", weight)).lower()
            r_bold = r_w in ("bold", "700", "800", "900", "600")
            r_color = _normalize_color(r_style.get("fill")) or color
            return TextRun(
                content=content,
                fontEastAsia=r_fp.east_asia,
                fontLatin=r_fp.latin,
                fontSizePx=r_size,
                bold=r_bold,
                italic=italic,
                color=r_color,
                opacity=opacity,
            )

        # Collect lines as (lx, ly, runs): inline tspans without dy/y stay in same paragraph, and ts.tail is preserved!
        line_groups: list[tuple[float, float, list[TextRun]]] = []
        tspans = [ch for ch in el if _local_tag(ch.tag) == "tspan"]
        if not tspans:
            content = "".join(el.itertext()).strip("\r\n")
            if not content.strip():
                return
            line_groups.append((cur_x, cur_y, [make_run(content, style)]))
        else:
            if el.text and el.text.strip("\r\n"):
                line_groups.append((cur_x, cur_y, [make_run(el.text.strip("\r\n"), style)]))
            for ts in tspans:
                ts_style = self.compute_style(ts, style)
                ts_hidden = (
                    ts_style.get("display") == "none" or ts_style.get("visibility") == "hidden"
                )
                prev_y = cur_y
                has_explicit_break = False
                if not ts_hidden:
                    if "x" in ts.attrib:
                        new_x = _parse_float(ts.attrib["x"], cur_x)
                        if line_groups and abs(new_x - cur_x) < 1e-6 and ("dy" in ts.attrib or "y" in ts.attrib):
                            has_explicit_break = True
                        cur_x = new_x
                    if "dx" in ts.attrib:
                        cur_x += _parse_float(ts.attrib["dx"], 0.0)
                    if "y" in ts.attrib:
                        new_y = _parse_float(ts.attrib["y"], cur_y)
                        if abs(new_y - prev_y) > 1.0:
                            has_explicit_break = True
                        cur_y = new_y
                    if "dy" in ts.attrib:
                        dy_val = _parse_float(ts.attrib["dy"], 0.0)
                        cur_y += dy_val
                        if abs(dy_val) > 1.0:
                            has_explicit_break = True

                    txt = (ts.text or "").strip("\r\n")
                    if txt:
                        run_obj = make_run(txt, ts_style)
                        if not line_groups or has_explicit_break:
                            line_groups.append((cur_x, cur_y, [run_obj]))
                        else:
                            line_groups[-1][2].append(run_obj)

                # Preserve trailing text after </tspan> (belongs to parent <text>, not hidden <tspan>)
                tail_txt = (ts.tail or "").strip("\r\n")
                if tail_txt:
                    tail_run = make_run(tail_txt, style)
                    if not line_groups:
                        line_groups.append((cur_x, cur_y, [tail_run]))
                    else:
                        line_groups[-1][2].append(tail_run)

        if not line_groups:
            return

        # Build paragraphs & measure using fontTools
        paragraphs: list[TextParagraph] = []
        transformed_pts = [transform.apply(lx, ly) for lx, ly, _ in line_groups]

        line_metrics = []
        for idx_l, (_, _, runs) in enumerate(line_groups):
            lh: Optional[float] = None
            if idx_l + 1 < len(transformed_pts):
                step_dist = math.hypot(
                    transformed_pts[idx_l + 1][0] - transformed_pts[idx_l][0],
                    transformed_pts[idx_l + 1][1] - transformed_pts[idx_l][1],
                )
                if step_dist > 1.0:
                    lh = step_dist
            p = TextParagraph(runs=runs, align=align, lineHeightPx=lh)
            paragraphs.append(p)
            line_metrics.append(measure_paragraph_px(p, resolver=self.font_resolver))

        # Backfill last paragraph's lineHeightPx if multi-line
        if len(paragraphs) >= 2 and paragraphs[-1].lineHeightPx is None:
            paragraphs[-1].lineHeightPx = paragraphs[-2].lineHeightPx

        max_w = max(m.width_px for m in line_metrics)
        first_x, first_y = transformed_pts[0]
        first_m = line_metrics[0]
        last_m = line_metrics[-1]

        # Compute unrotated box in local coordinates, then map its CENTER through transform
        # so PowerPoint's center-based rotation aligns with SVG's anchor-based rotation!
        scale_s = max(transform.avg_scale, 1e-6)
        local_first_x, local_first_y, _ = line_groups[0]
        local_last_y = line_groups[-1][1]
        local_top = local_first_y - first_m.ascent_px / scale_s
        local_bottom = local_last_y + last_m.descent_px / scale_s
        height = max((local_bottom - local_top) * scale_s, first_m.height_px)
        local_h = height / scale_s

        # Add generous horizontal breathing room (+10% + 12px) for standalone boxes to prevent wrapping
        padded_w = max_w * 1.10 + 12.0
        local_w = padded_w / scale_s
        if align == "center":
            local_left = local_first_x - local_w / 2.0
        elif align == "right":
            local_left = local_first_x - local_w
        else:
            local_left = local_first_x - 4.0 / scale_s

        local_cx = local_left + local_w / 2.0
        local_cy = local_top + local_h / 2.0
        world_cx, world_cy = transform.apply(local_cx, local_cy)
        box_x = world_cx - padded_w / 2.0
        top_y = world_cy - height / 2.0

        el_id = el.attrib.get("id")
        tid = self.unique_id(
            el_id or (f"{group_id}_text" if group_id else "text"),
            is_explicit_source_id=bool(el_id),
        )
        self.raw_texts.append(
            _RawText(
                id=tid,
                group_id=group_id,
                z=self.next_z(),
                anchor=align,
                anchor_x=first_x,
                baseline_y=first_y,
                paragraphs=paragraphs,
                bbox=(box_x, top_y, padded_w, height),
                source_id=el_id,
                rotation_deg=rot_deg,
            )
        )

    def walk(
        self, el: ET.Element, parent_style: dict[str, str], parent_transform: Affine2D, group_id: Optional[str]
    ) -> None:
        tag = _local_tag(el.tag)
        if tag in ("defs", "title", "desc", "metadata", "style", "marker", "filter"):
            return

        style = self.compute_style(el, parent_style)
        if style.get("display") == "none" or style.get("visibility") == "hidden":
            return

        transform = parent_transform.compose(parse_transform(el.attrib.get("transform")))

        if tag in ("svg", "g"):
            cur_gid = el.attrib.get("id") or group_id
            if tag == "g" and self._is_icon_group(el, parent_transform):
                self._emit_icon_group(el, style, transform, group_id)
                return
            for child in el:
                self.walk(child, style, transform, cur_gid)
            return

        if tag == "rect":
            self._emit_rect(el, style, transform, group_id)
        elif tag in ("circle", "ellipse"):
            self._emit_ellipse_or_circle(el, style, transform, group_id)
        elif tag in ("path", "line", "polyline", "polygon"):
            self._emit_path_or_line(el, style, transform, group_id)
        elif tag == "text":
            self._emit_text(el, style, transform, group_id)

    def attach_texts(self, canvas_w: float, canvas_h: float) -> None:
        """Attach texts cleanly to their enclosing native boxes when alignment is unambiguous;
        otherwise emit crisp standalone native textboxes."""
        if not self.attach_text_to_shapes:
            for rt in self.raw_texts:
                self._emit_standalone_text(rt)
            return

        # Candidate target boxes: rect/roundRect that are not background and not large stage panels
        candidates = [
            n
            for n in self.nodes
            if n.type in ("rect", "roundRect")
            and n.role != "background"
            and n.bbox[2] < canvas_w * 0.65
            and n.bbox[3] < canvas_h * 0.30
        ]

        # Group texts by best enclosing candidate box
        box_to_texts: dict[str, list[_RawText]] = {}
        unassigned: list[_RawText] = []

        for rt in self.raw_texts:
            if abs(rt.rotation_deg) > 0.05:
                unassigned.append(rt)
                continue
            tx = rt.anchor_x
            ty_mid = rt.bbox[1] + rt.bbox[3] * 0.5

            enclosing: list[SceneNode] = []
            for box in candidates:
                bx, by, bw, bh = box.bbox
                if bx - 2.0 <= tx <= bx + bw + 2.0 and by - 4.0 <= ty_mid <= by + bh + 4.0:
                    # Prefer boxes in same group or painted right before text
                    enclosing.append(box)

            if not enclosing:
                unassigned.append(rt)
                continue

            # Pick smallest enclosing box by area
            enclosing.sort(key=lambda b: b.bbox[2] * b.bbox[3])
            best = enclosing[0]
            box_to_texts.setdefault(best.id, []).append(rt)

        node_by_id = {n.id: n for n in self.nodes}
        for box_id, texts in box_to_texts.items():
            box = node_by_id[box_id]
            bx, by, bw, bh = box.bbox

            # Sort texts top-to-bottom
            texts.sort(key=lambda t: t.baseline_y)

            # Check if all texts inside this box share the same horizontal anchor (within 3px)
            # AND don't have a circle badge overlapping them inside the box
            anchors_aligned = all(
                t.anchor == texts[0].anchor and abs(t.anchor_x - texts[0].anchor_x) <= 3.0
                for t in texts
            )

            # Check if any small badge (circle/ellipse) sits inside this box
            has_inner_badge = any(
                n.type in ("circle", "ellipse")
                and n.id != box.id
                and bx <= n.bbox[0] + n.bbox[2] * 0.5 <= bx + bw
                and by <= n.bbox[1] + n.bbox[3] * 0.5 <= by + bh
                for n in self.nodes
            )

            if not anchors_aligned or has_inner_badge:
                unassigned.extend(texts)
                continue

            # Combine paragraphs across vertically stacked <text> elements
            combined_paras: list[TextParagraph] = []
            for idx_t, t in enumerate(texts):
                for idx_p, p in enumerate(t.paragraphs):
                    p_copy = p.model_copy(deep=True)
                    if idx_t > 0 and idx_p == 0:
                        prev_t = texts[idx_t - 1]
                        gap = t.bbox[1] - (prev_t.bbox[1] + prev_t.bbox[3])
                        p_copy.spaceBeforePx = max(0.0, gap)
                    combined_paras.append(p_copy)

            # Compute horizontal insets so centered text lands exactly at anchor_x
            anchor_x = texts[0].anchor_x
            box_cx = bx + bw * 0.5
            dx = anchor_x - box_cx
            base_pad = 3.0
            if texts[0].anchor == "center":
                if dx >= 0:
                    l_ins = base_pad + 2.0 * dx
                    r_ins = base_pad
                else:
                    l_ins = base_pad
                    r_ins = base_pad + 2.0 * (-dx)
                # Ensure remaining usable width fits widest line; if tight, relax padding symmetrically
                max_line_w = max(
                    measure_paragraph_px(p, resolver=self.font_resolver).width_px for p in combined_paras
                )
                usable = bw - l_ins - r_ins
                if usable < max_line_w + 4.0:
                    # Keep text unclipped as standalone textbox instead of squeezing inside narrow box
                    unassigned.extend(texts)
                    continue
            elif texts[0].anchor == "left":
                l_ins = max(2.0, anchor_x - bx)
                r_ins = base_pad
            else:
                l_ins = base_pad
                r_ins = max(2.0, (bx + bw) - anchor_x)

            # Vertical alignment check
            text_top = texts[0].bbox[1]
            text_bottom = texts[-1].bbox[1] + texts[-1].bbox[3]
            text_cy = 0.5 * (text_top + text_bottom)
            box_cy = by + bh * 0.5

            if abs(text_cy - box_cy) <= 6.5:
                v_align: Literal["top", "middle", "bottom"] = "middle"
                t_ins, b_ins = 2.0, 2.0
            else:
                v_align = "top"
                t_ins = max(0.0, text_top - by)
                b_ins = 2.0

            box.text = TextBlock(
                paragraphs=combined_paras,
                verticalAlign=v_align,
                wrap=False,
                insetPx=(l_ins, t_ins, r_ins, b_ins),
                anchorX=anchor_x,
                baselineY=texts[0].baseline_y,
            )

        for rt in unassigned:
            self._emit_standalone_text(rt)

    def _emit_standalone_text(self, rt: _RawText) -> None:
        self.nodes.append(
            SceneNode(
                id=rt.id,
                type="text",
                role="label",
                bbox=rt.bbox,
                z=rt.z,
                groupId=rt.group_id,
                rotationDeg=rt.rotation_deg,
                text=TextBlock(
                    paragraphs=rt.paragraphs,
                    verticalAlign="middle",
                    wrap=False,
                    insetPx=(2.0, 0.0, 2.0, 0.0),
                    anchorX=rt.anchor_x,
                    baselineY=rt.baseline_y,
                ),
                source=SourceMeta(kind="svg", sourceId=rt.source_id, sourceTag="text"),
                editPolicy="native",
            )
        )

    def snap_edges_to_nodes(self, canvas_w: float, canvas_h: float, tolerance_px: float = 20.0) -> None:
        """Detect which nodes each connector connects to and record port bindings."""
        # Candidate target shapes (skip background, huge panels, icons, and standalone text)
        targets = [
            n
            for n in self.nodes
            if n.type in ("rect", "roundRect", "ellipse", "circle")
            and n.role not in ("background", "icon")
            and n.bbox[2] < canvas_w * 0.65
            and n.bbox[3] < canvas_h * 0.40
        ]

        def find_nearest_port(
            px: float, py: float, exclude_id: Optional[str] = None
        ) -> tuple[Optional[str], Optional[Literal["top", "right", "bottom", "left"]], float]:
            best_node: Optional[str] = None
            best_port: Optional[Literal["top", "right", "bottom", "left"]] = None
            best_dist = tolerance_px + 1.0

            for n in targets:
                if n.id == exclude_id:
                    continue
                x, y, w, h = n.bbox
                # Distance to each of the 4 sides (prefer exact side projection)
                sides: list[tuple[Literal["top", "right", "bottom", "left"], float, float]] = [
                    ("top", max(x, min(px, x + w)), y),
                    ("bottom", max(x, min(px, x + w)), y + h),
                    ("left", x, max(y, min(py, y + h))),
                    ("right", x + w, max(y, min(py, y + h))),
                ]
                for pname, sx, sy in sides:
                    d = math.hypot(px - sx, py - sy)
                    if d < best_dist:
                        best_dist = d
                        best_node = n.id
                        best_port = pname

            if best_dist <= tolerance_px:
                return best_node, best_port, best_dist
            return None, None, best_dist

        for edge in self.edges:
            if len(edge.points) < 2:
                continue
            p_start = edge.points[0]
            p_end = edge.points[-1]
            fn, fp, _ = find_nearest_port(p_start[0], p_start[1])
            tn, tp, _ = find_nearest_port(p_end[0], p_end[1], exclude_id=fn)
            edge.fromNode = fn
            edge.fromPort = fp
            edge.toNode = tn
            edge.toPort = tp


def import_svg(
    path: str | Path,
    slide_mode: Literal["16:9", "match"] = "16:9",
    consolidate_icons: bool = True,
    attach_text_to_shapes: bool = True,
    font_resolver: Optional[FontResolver] = None,
) -> SceneGraph:
    """Import an SVG file into a normalized SceneGraph IR."""
    svg_path = Path(path)
    tree = ET.parse(svg_path)
    root = tree.getroot()

    # Canvas geometry from viewBox or width/height
    vb = root.attrib.get("viewBox")
    vb_x, vb_y = 0.0, 0.0
    if vb:
        nums = [float(v) for v in re.findall(r"[+-]?(?:\d+\.?\d*|\.\d+)", vb)]
        if len(nums) == 4:
            vb_x, vb_y, width, height = nums
        else:
            width = _parse_float(root.attrib.get("width"), 1600.0)
            height = _parse_float(root.attrib.get("height"), 1000.0)
    else:
        width = _parse_float(root.attrib.get("width"), 1600.0)
        height = _parse_float(root.attrib.get("height"), 1000.0)

    title_el = next((c for c in root if _local_tag(c.tag) == "title"), None)
    desc_el = next((c for c in root if _local_tag(c.tag) == "desc"), None)

    resolver = font_resolver or default_font_resolver()
    ctx = _SvgParserContext(
        root=root,
        font_resolver=resolver,
        consolidate_icons=consolidate_icons,
        attach_text_to_shapes=attach_text_to_shapes,
    )

    root_transform = Affine2D(1, 0, 0, 1, -vb_x, -vb_y)
    ctx.walk(root, parent_style={}, parent_transform=root_transform, group_id=None)
    ctx.attach_texts(width, height)
    ctx.snap_edges_to_nodes(width, height)

    # Detect background color if an explicit background rect exists
    bg_color = "#FFFFFF"
    for n in ctx.nodes:
        if n.role == "background" and n.fill:
            bg_color = n.fill.color
            break

    # Keep nodes sorted by z-order
    ctx.nodes.sort(key=lambda n: n.z)
    ctx.edges.sort(key=lambda e: e.z)

    return SceneGraph(
        schemaVersion="0.1",
        title=(title_el.text or "").strip() if title_el is not None and title_el.text else svg_path.stem,
        description=(desc_el.text or "").strip() if desc_el is not None and desc_el.text else None,
        canvas=CanvasSpec(
            width=width,
            height=height,
            unit="px",
            background=bg_color,
            slideMode=slide_mode,
        ),
        nodes=ctx.nodes,
        edges=ctx.edges,
        metadata={"sourceFile": str(svg_path), "importer": "svg"},
    )

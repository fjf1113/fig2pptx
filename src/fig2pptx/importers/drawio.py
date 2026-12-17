"""Draw.io (.drawio / .dio / mxGraphModel .xml) -> SceneGraph IR importer.

Supports:
- Plain XML <mxfile><diagram><mxGraphModel> and deflate+base64 compressed <diagram> payloads
- Direct <mxGraphModel> files and <object>/<UserObject> metadata wrappers
- Nested parent/group/swimlane relative coordinate resolution
- Native shape mapping: rect, roundRect, ellipse, circle, diamond (rhombus), cylinder, hexagon, parallelogram, text
- Lossless source/target edge binding, exitX/exitY/entryX/entryY ports, orthogonal auto-routing, and edge labels
"""

from __future__ import annotations

import base64
import html
import math
import re
import urllib.parse
import xml.etree.ElementTree as ET
import zlib
from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal, Optional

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
from fig2pptx.layout.fonts import FontResolver, default_font_resolver
from fig2pptx.layout.text_metrics import measure_paragraph_px

PortSide = Literal["top", "right", "bottom", "left"]

_BR_RE = re.compile(r"<\s*(?:br|BR)\s*/?\s*>|<\s*/\s*(?:div|p|li)\s*>")
_TAG_RE = re.compile(r"<[^>]+>")


def _normalize_hex(val: Optional[str], default: Optional[str] = None) -> Optional[str]:
    if not val:
        return default
    s = val.strip()
    if s.lower() in ("none", "transparent", "default"):
        return None if s.lower() != "default" else default
    if s.startswith("#"):
        h = s[1:]
        if len(h) == 3:
            return "#" + "".join(c * 2 for c in h).upper()
        if len(h) >= 6:
            return "#" + h[:6].upper()
    rgb = re.match(r"rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)", s.lower())
    if rgb:
        r, g, b = (max(0, min(255, int(rgb.group(i)))) for i in (1, 2, 3))
        return f"#{r:02X}{g:02X}{b:02X}"
    return default


def _parse_style(style_str: Optional[str]) -> tuple[set[str], dict[str, str]]:
    flags: set[str] = set()
    kv: dict[str, str] = {}
    if not style_str:
        return flags, kv
    for part in style_str.split(";"):
        part = part.strip()
        if not part:
            continue
        if "=" in part:
            k, v = part.split("=", 1)
            kv[k.strip()] = v.strip()
        else:
            flags.add(part.lower())
    return flags, kv


def _clean_html_label(raw: Optional[str]) -> tuple[list[str], bool, bool]:
    """Convert Draw.io HTML-formatted label into lines + detect bold/italic tags."""
    if not raw:
        return [], False, False
    has_b = bool(re.search(r"<\s*(?:b|strong)\b", raw, flags=re.I))
    has_i = bool(re.search(r"<\s*(?:i|em)\b", raw, flags=re.I))
    s = _BR_RE.sub("\n", raw)
    s = _TAG_RE.sub("", s)
    s = html.unescape(s).replace("\xa0", " ")
    lines = [ln.strip() for ln in s.splitlines()]
    # Trim leading/trailing blank lines while keeping intentional internal breaks
    while lines and not lines[0]:
        lines.pop(0)
    while lines and not lines[-1]:
        lines.pop()
    return lines, has_b, has_i


def _extract_mxgraph_model(root: ET.Element, page_index: int = 0) -> ET.Element:
    tag = root.tag.split("}")[-1]
    if tag == "mxGraphModel":
        return root
    diagrams = [el for el in root.iter() if el.tag.split("}")[-1] == "diagram"]
    if not diagrams:
        raise ValueError("No <mxGraphModel> or <diagram> element found in Draw.io file.")
    if page_index < 0 or page_index >= len(diagrams):
        raise ValueError(
            f"Draw.io page_index {page_index} out of range (file contains {len(diagrams)} page(s), valid: 0..{len(diagrams) - 1})."
        )
    diag = diagrams[page_index]
    for child in diag:
        if child.tag.split("}")[-1] == "mxGraphModel":
            return child
    payload = (diag.text or "").strip()
    if not payload:
        raise ValueError("Empty <diagram> element in Draw.io file.")
    raw = base64.b64decode(payload)
    try:
        inflated = zlib.decompress(raw, -15).decode("utf-8")
    except zlib.error:
        inflated = raw.decode("utf-8")
    xml_str = urllib.parse.unquote(inflated)
    return ET.fromstring(xml_str)


@dataclass
class _RawCell:
    id: str
    parent: Optional[str]
    label: str
    style_str: str
    vertex: bool
    edge: bool
    source: Optional[str]
    target: Optional[str]
    connectable: bool
    visible: bool = True
    x: float = 0.0
    y: float = 0.0
    w: float = 0.0
    h: float = 0.0
    offset_x: float = 0.0
    offset_y: float = 0.0
    relative: bool = False
    waypoints: list[tuple[float, float]] = field(default_factory=list)
    source_pt: Optional[tuple[float, float]] = None
    target_pt: Optional[tuple[float, float]] = None


def _parse_cells(model: ET.Element) -> dict[str, _RawCell]:
    cells: dict[str, _RawCell] = {}
    root_el = next((c for c in model if c.tag.split("}")[-1] == "root"), model)

    for el in root_el:
        etag = el.tag.split("}")[-1]
        if etag in ("object", "UserObject"):
            cid = el.attrib.get("id", "")
            label = el.attrib.get("label", "")
            mx = next((c for c in el if c.tag.split("}")[-1] == "mxCell"), None)
            if mx is None:
                continue
        elif etag == "mxCell":
            mx = el
            cid = mx.attrib.get("id", "")
            label = mx.attrib.get("value", "")
        else:
            continue

        if not cid:
            continue

        geom = next((g for g in mx if g.tag.split("}")[-1] == "mxGeometry"), None)
        x = y = w = h = 0.0
        off_x = off_y = 0.0
        rel = False
        waypoints: list[tuple[float, float]] = []
        src_pt: Optional[tuple[float, float]] = None
        tgt_pt: Optional[tuple[float, float]] = None

        if geom is not None:
            x = float(geom.attrib.get("x", "0") or 0)
            y = float(geom.attrib.get("y", "0") or 0)
            w = float(geom.attrib.get("width", "0") or 0)
            h = float(geom.attrib.get("height", "0") or 0)
            rel = geom.attrib.get("relative", "0") == "1"

            for gch in geom:
                gtag = gch.tag.split("}")[-1]
                if gtag == "mxPoint":
                    role = gch.attrib.get("as", "")
                    px = float(gch.attrib.get("x", "0") or 0)
                    py = float(gch.attrib.get("y", "0") or 0)
                    if role == "sourcePoint":
                        src_pt = (px, py)
                    elif role == "targetPoint":
                        tgt_pt = (px, py)
                    elif role == "offset":
                        off_x, off_y = px, py
                elif gtag == "Array" and gch.attrib.get("as") == "points":
                    for pt in gch:
                        if pt.tag.split("}")[-1] == "mxPoint":
                            waypoints.append(
                                (
                                    float(pt.attrib.get("x", "0") or 0),
                                    float(pt.attrib.get("y", "0") or 0),
                                )
                            )

        cells[cid] = _RawCell(
            id=cid,
            parent=mx.attrib.get("parent"),
            label=label,
            style_str=mx.attrib.get("style", ""),
            vertex=mx.attrib.get("vertex", "0") == "1",
            edge=mx.attrib.get("edge", "0") == "1",
            source=mx.attrib.get("source"),
            target=mx.attrib.get("target"),
            connectable=mx.attrib.get("connectable", "1") != "0",
            visible=mx.attrib.get("visible", "1") != "0",
            x=x,
            y=y,
            w=w,
            h=h,
            offset_x=off_x,
            offset_y=off_y,
            relative=rel,
            waypoints=waypoints,
            source_pt=src_pt,
            target_pt=tgt_pt,
        )
    return cells


def _port_from_frac(fx: float, fy: float) -> PortSide:
    dists: list[tuple[float, PortSide]] = [
        (abs(fy - 0.0) + 0.3 * abs(fx - 0.5), "top"),
        (abs(fy - 1.0) + 0.3 * abs(fx - 0.5), "bottom"),
        (abs(fx - 0.0) + 0.3 * abs(fy - 0.5), "left"),
        (abs(fx - 1.0) + 0.3 * abs(fy - 0.5), "right"),
    ]
    dists.sort(key=lambda t: t[0])
    return dists[0][1]


def _port_coords(bbox: tuple[float, float, float, float], port: PortSide) -> tuple[float, float]:
    x, y, w, h = bbox
    if port == "top":
        return (x + w * 0.5, y)
    if port == "bottom":
        return (x + w * 0.5, y + h)
    if port == "left":
        return (x, y + h * 0.5)
    return (x + w, y + h * 0.5)


def _infer_ports(
    src_box: tuple[float, float, float, float],
    tgt_box: tuple[float, float, float, float],
    kv: dict[str, str],
) -> tuple[PortSide, PortSide]:
    scx, scy = src_box[0] + src_box[2] * 0.5, src_box[1] + src_box[3] * 0.5
    tcx, tcy = tgt_box[0] + tgt_box[2] * 0.5, tgt_box[1] + tgt_box[3] * 0.5
    dx, dy = tcx - scx, tcy - scy

    if "exitX" in kv and "exitY" in kv:
        fp = _port_from_frac(float(kv["exitX"]), float(kv["exitY"]))
    else:
        if abs(dx) >= abs(dy):
            fp = "right" if dx >= 0 else "left"
        else:
            fp = "bottom" if dy >= 0 else "top"

    if "entryX" in kv and "entryY" in kv:
        tp = _port_from_frac(float(kv["entryX"]), float(kv["entryY"]))
    else:
        if abs(dx) >= abs(dy):
            tp = "left" if dx >= 0 else "right"
        else:
            tp = "top" if dy >= 0 else "bottom"

    return fp, tp


def _build_orthogonal_route(
    p1: tuple[float, float], fp: PortSide, p2: tuple[float, float], tp: PortSide
) -> list[tuple[float, float]]:
    """Compute clean orthogonal elbow points between two ports."""
    x1, y1 = p1
    x2, y2 = p2
    if abs(x1 - x2) <= 2.0 or abs(y1 - y2) <= 2.0:
        return [p1, p2]

    if fp in ("left", "right") and tp in ("left", "right"):
        mx = 0.5 * (x1 + x2)
        return [p1, (mx, y1), (mx, y2), p2]
    if fp in ("top", "bottom") and tp in ("top", "bottom"):
        my = 0.5 * (y1 + y2)
        return [p1, (x1, my), (x2, my), p2]
    if fp in ("left", "right") and tp in ("top", "bottom"):
        return [p1, (x2, y1), p2]
    return [p1, (x1, y2), p2]


def _map_drawio_arrow(val: Optional[str], default: str = "triangle") -> Literal["none", "triangle", "stealth", "arrow", "oval"]:
    if not val:
        return default  # type: ignore[return-value]
    low = val.lower()
    if low == "none":
        return "none"
    if low in ("open", "openasync"):
        return "arrow"
    if low in ("oval", "circle"):
        return "oval"
    if low in ("classic", "thin"):
        return "stealth"
    return "triangle"


def import_drawio(
    path: str | Path,
    slide_mode: Literal["16:9", "match"] = "16:9",
    page_index: int = 0,
    font_resolver: Optional[FontResolver] = None,
) -> SceneGraph:
    """Import a Draw.io (.drawio / .xml) diagram into SceneGraph IR."""
    p = Path(path).resolve()
    tree = ET.parse(p)
    model = _extract_mxgraph_model(tree.getroot(), page_index=page_index)
    cells = _parse_cells(model)
    resolver = font_resolver or default_font_resolver()

    def is_visible(cid: Optional[str], visited: Optional[set[str]] = None) -> bool:
        if not cid or cid == "0" or cid not in cells:
            return True
        vis = visited or set()
        if cid in vis:
            return True
        vis.add(cid)
        c = cells[cid]
        if not c.visible:
            return False
        return is_visible(c.parent, vis)

    def abs_bbox(cid: str, visited: Optional[set[str]] = None) -> tuple[float, float, float, float]:
        """Resolve absolute (x, y, w, h) including relative='1' child vertices + offset."""
        c = cells[cid]
        vis = visited or set()
        if cid in vis:
            return (c.x, c.y, c.w, c.h)
        vis.add(cid)
        if not c.parent or c.parent in ("0", "1") or c.parent not in cells:
            return (c.x + c.offset_x, c.y + c.offset_y, c.w, c.h)
        parent_cell = cells[c.parent]
        if parent_cell.edge:
            px, py = abs_offset(parent_cell.parent, vis)
            return (px + c.x + c.offset_x, py + c.y + c.offset_y, c.w, c.h)
        px, py, pw, ph = abs_bbox(c.parent, vis)
        if c.relative:
            return (px + c.x * pw + c.offset_x, py + c.y * ph + c.offset_y, c.w, c.h)
        return (px + c.x + c.offset_x, py + c.y + c.offset_y, c.w, c.h)

    def abs_offset(cid: Optional[str], visited: Optional[set[str]] = None) -> tuple[float, float]:
        if not cid or cid in ("0", "1") or cid not in cells:
            return (0.0, 0.0)
        vis = visited or set()
        if cid in vis:
            return (0.0, 0.0)
        c = cells[cid]
        if c.edge:
            vis.add(cid)
            return abs_offset(c.parent, vis)
        bx, by, _, _ = abs_bbox(cid, vis)
        return (bx, by)

    # Separate edge-attached child labels vs normal vertices vs edges (skip hidden layers/cells!)
    edge_child_labels: dict[str, list[_RawCell]] = {}
    vertices: list[_RawCell] = []
    raw_edges: list[_RawCell] = []

    for c in cells.values():
        if c.id in ("0", "1"):
            continue
        if not is_visible(c.id):
            continue
        if c.edge:
            raw_edges.append(c)
        elif c.vertex:
            if c.parent and c.parent in cells and cells[c.parent].edge:
                edge_child_labels.setdefault(c.parent, []).append(c)
            else:
                vertices.append(c)

    nodes: list[SceneNode] = []
    edges: list[SceneEdge] = []
    vertex_bboxes: dict[str, tuple[float, float, float, float]] = {}
    emitted_vertex_ids = {v.id for v in vertices}

    z_cursor = 10
    for v in vertices:
        ax, ay, raw_w, raw_h = abs_bbox(v.id)
        aw, ah = max(raw_w, 1.0), max(raw_h, 1.0)
        flags, kv = _parse_style(v.style_str)
        shape_kw = kv.get("shape", "").lower()

        is_text_only = (
            "text" in flags
            or shape_kw == "text"
            or (kv.get("fillColor", "").lower() == "none" and kv.get("strokeColor", "").lower() == "none")
        )

        if is_text_only:
            ntype: str = "text"
        elif "ellipse" in flags or shape_kw in ("ellipse", "doubleellipse"):
            ntype = "circle" if abs(aw - ah) <= 2.0 else "ellipse"
        elif "rhombus" in flags or shape_kw == "rhombus":
            ntype = "diamond"
        elif "cylinder" in flags or shape_kw.startswith("cylinder") or shape_kw == "datastore":
            ntype = "cylinder"
        elif "hexagon" in flags or shape_kw == "hexagon":
            ntype = "hexagon"
        elif "parallelogram" in flags or shape_kw.startswith("parallelogram"):
            ntype = "parallelogram"
        elif kv.get("rounded") == "1" or "rounded" in flags:
            ntype = "roundRect"
        else:
            ntype = "rect"

        fill_hex = None if ntype == "text" else _normalize_hex(kv.get("fillColor"), default="#FFFFFF")
        stroke_hex = None if ntype == "text" else _normalize_hex(kv.get("strokeColor"), default="#333333")
        opacity = float(kv.get("opacity", "100") or 100) / 100.0
        fill_op = float(kv.get("fillOpacity", "100") or 100) / 100.0 * opacity
        stroke_op = float(kv.get("strokeOpacity", "100") or 100) / 100.0 * opacity

        fill = FillStyle(color=fill_hex, opacity=max(0.0, min(1.0, fill_op))) if fill_hex else None
        stroke_w = float(kv.get("strokeWidth", "1.5") or 1.5)
        is_dashed = kv.get("dashed") == "1"
        stroke = (
            StrokeStyle(
                color=stroke_hex,
                widthPx=stroke_w,
                opacity=max(0.0, min(1.0, stroke_op)),
                dashArray=[6.0, 4.0] if is_dashed else None,
            )
            if stroke_hex
            else None
        )
        shadow = ShadowStyle() if kv.get("shadow") == "1" else None

        corner_r: Optional[float] = None
        if ntype == "roundRect":
            arc_pct = float(kv.get("arcSize", "15") or 15) / 100.0
            corner_r = round(min(aw, ah) * max(0.04, min(0.5, arc_pct)), 1)

        lines, tag_b, tag_i = _clean_html_label(v.label)
        tb: Optional[TextBlock] = None
        if lines:
            fsize = float(kv.get("fontSize", "14") or 14)
            fstyle_bits = int(float(kv.get("fontStyle", "0") or 0))
            bold = bool(fstyle_bits & 1) or tag_b or ("swimlane" in flags)
            italic = bool(fstyle_bits & 2) or tag_i
            fcolor = _normalize_hex(kv.get("fontColor"), default="#111111") or "#111111"
            fp = resolver.resolve(kv.get("fontFamily"))

            al_raw = kv.get("align", "center").lower()
            align: Literal["left", "center", "right"] = (
                "left" if al_raw == "left" else ("right" if al_raw == "right" else "center")
            )
            val_raw = kv.get("verticalAlign", "top" if "swimlane" in flags else "middle").lower()
            v_align: Literal["top", "middle", "bottom"] = (
                "top" if val_raw == "top" else ("bottom" if val_raw == "bottom" else "middle")
            )

            paras = [
                TextParagraph(
                    runs=[
                        TextRun(
                            content=ln,
                            fontEastAsia=fp.east_asia,
                            fontLatin=fp.latin,
                            fontSizePx=fsize,
                            bold=bold,
                            italic=italic,
                            color=fcolor,
                        )
                    ],
                    align=align,
                )
                for ln in lines
            ]
            t_ins = 6.0 if ("swimlane" in flags or v_align == "top") else 2.0
            tb = TextBlock(
                paragraphs=paras,
                verticalAlign=v_align,
                wrap=kv.get("whiteSpace") == "wrap" and ntype != "text",
                insetPx=(4.0, t_ins, 4.0, 2.0),
            )
            # Ensure standalone text boxes never clip horizontally
            if ntype == "text":
                max_mw = max(measure_paragraph_px(pr, resolver=resolver).width_px for pr in paras)
                if max_mw + 12.0 > aw:
                    cx = ax + aw * 0.5
                    aw = max_mw * 1.08 + 12.0
                    if align == "center":
                        ax = cx - aw * 0.5

        bbox = (ax, ay, aw, ah)
        vertex_bboxes[v.id] = bbox
        role = "panel" if "swimlane" in flags or "group" in flags else ("label" if ntype == "text" else "node")
        nodes.append(
            SceneNode(
                id=f"cell_{v.id}",
                type=ntype,  # type: ignore[arg-type]
                role=role,
                bbox=bbox,
                z=z_cursor,
                parentId=f"cell_{v.parent}" if (v.parent and v.parent in emitted_vertex_ids) else None,
                cornerRadiusPx=corner_r,
                fill=fill,
                stroke=stroke,
                shadow=shadow,
                text=tb,
                source=SourceMeta(kind="drawio", sourceId=v.id, sourceTag="mxCell"),
                editPolicy="native",
            )
        )
        z_cursor += 1

    # Process edges
    for e in raw_edges:
        flags, kv = _parse_style(e.style_str)
        ox, oy = abs_offset(e.parent)

        src_box = vertex_bboxes.get(e.source) if e.source else None
        tgt_box = vertex_bboxes.get(e.target) if e.target else None

        from_node_id = f"cell_{e.source}" if src_box is not None else None
        to_node_id = f"cell_{e.target}" if tgt_box is not None else None
        from_port: Optional[PortSide] = None
        to_port: Optional[PortSide] = None

        if src_box and tgt_box:
            from_port, to_port = _infer_ports(src_box, tgt_box, kv)
            p_start = _port_coords(src_box, from_port)
            p_end = _port_coords(tgt_box, to_port)
        else:
            if src_box:
                from_port = _port_from_frac(float(kv.get("exitX", 0.5)), float(kv.get("exitY", 0.5)))
                p_start = _port_coords(src_box, from_port)
            elif e.source_pt:
                p_start = (ox + e.source_pt[0], oy + e.source_pt[1])
            else:
                continue

            if tgt_box:
                to_port = _port_from_frac(float(kv.get("entryX", 0.5)), float(kv.get("entryY", 0.5)))
                p_end = _port_coords(tgt_box, to_port)
            elif e.target_pt:
                p_end = (ox + e.target_pt[0], oy + e.target_pt[1])
            else:
                continue

        wps = [(ox + wx, oy + wy) for wx, wy in e.waypoints]
        edge_style = kv.get("edgeStyle", "").lower()

        if wps:
            pts = [p_start, *wps, p_end]
            routing: Literal["straight", "elbow", "polyline", "curved"] = "elbow"
        elif "orthogonal" in edge_style or "elbow" in edge_style or "manhattan" in edge_style:
            if from_port and to_port:
                pts = _build_orthogonal_route(p_start, from_port, p_end, to_port)
            else:
                pts = [p_start, p_end]
            routing = "straight" if len(pts) == 2 else "elbow"
        else:
            pts = [p_start, p_end]
            routing = "straight"

        stroke_hex = _normalize_hex(kv.get("strokeColor"), default="#333333") or "#333333"
        stroke_w = float(kv.get("strokeWidth", "1.8") or 1.8)
        is_dashed = kv.get("dashed") == "1"

        start_arrow = _map_drawio_arrow(kv.get("startArrow"), default="none")
        end_arrow = _map_drawio_arrow(kv.get("endArrow"), default="triangle")

        edges.append(
            SceneEdge(
                id=f"edge_{e.id}",
                fromNode=from_node_id,
                toNode=to_node_id,
                fromPort=from_port,
                toPort=to_port,
                points=pts,
                routing=routing,
                z=z_cursor,
                stroke=StrokeStyle(
                    color=stroke_hex,
                    widthPx=stroke_w,
                    dashArray=[6.0, 4.0] if is_dashed else None,
                ),
                startArrow=start_arrow,
                endArrow=end_arrow,
                source=SourceMeta(kind="drawio", sourceId=e.id, sourceTag="mxCell"),
                editPolicy="native",
            )
        )
        z_cursor += 1

        # Emit edge text labels (preserving relative position & normal-vector offset along polyline)
        label_specs: list[tuple[str, str, float, float, float, float]] = []
        if e.label.strip():
            edge_rel_x = e.x if e.relative else 0.0
            edge_rel_y = e.y if e.relative else 0.0
            label_specs.append((e.label, e.style_str, edge_rel_x, edge_rel_y, e.offset_x, e.offset_y))
        for ch_lbl in edge_child_labels.get(e.id, []):
            if ch_lbl.label.strip():
                rel_t = ch_lbl.x if ch_lbl.relative else 0.0
                rel_y = ch_lbl.y if ch_lbl.relative else 0.0
                label_specs.append((ch_lbl.label, ch_lbl.style_str, rel_t, rel_y, ch_lbl.offset_x, ch_lbl.offset_y))

        def point_and_normal_along_polyline(
            polyline: list[tuple[float, float]], frac: float
        ) -> tuple[float, float, float, float]:
            if len(polyline) < 2:
                return (polyline[0][0], polyline[0][1], 0.0, 1.0)
            frac = max(0.0, min(1.0, frac))
            seg_lens = [
                math.hypot(polyline[i + 1][0] - polyline[i][0], polyline[i + 1][1] - polyline[i][1])
                for i in range(len(polyline) - 1)
            ]
            total = sum(seg_lens)
            if total <= 1e-6:
                return (polyline[0][0], polyline[0][1], 0.0, 1.0)
            target_d = frac * total
            acc = 0.0
            for i, sl in enumerate(seg_lens):
                if acc + sl >= target_d or i == len(seg_lens) - 1:
                    x_a, y_a = polyline[i]
                    x_b, y_b = polyline[i + 1]
                    dx, dy = x_b - x_a, y_b - y_a
                    seg_len = max(sl, 1e-6)
                    local_t = (target_d - acc) / seg_len
                    px = x_a + local_t * dx
                    py = y_a + local_t * dy
                    # Unit normal perpendicular to segment direction (for horizontal dx>0: nx=0, ny=1)
                    nx = -dy / seg_len
                    ny = dx / seg_len
                    return (px, py, nx, ny)
                acc += sl
            return (polyline[-1][0], polyline[-1][1], 0.0, 1.0)

        for l_idx, (raw_lbl, l_style, rel_x, rel_y, loff_x, loff_y) in enumerate(label_specs):
            lines, l_b, l_i = _clean_html_label(raw_lbl)
            if not lines:
                continue
            _, lkv = _parse_style(l_style)
            fsize = float(lkv.get("fontSize", kv.get("fontSize", "12")) or 12)
            fcolor = _normalize_hex(lkv.get("fontColor", kv.get("fontColor")), default="#222222") or "#222222"
            bg_lbl = _normalize_hex(lkv.get("labelBackgroundColor", kv.get("labelBackgroundColor")), default="#FFFFFF")
            fp = resolver.resolve(lkv.get("fontFamily", kv.get("fontFamily")))

            # Draw.io relative x in [-1, 1] maps to [0.0, 1.0] along the polyline;
            # relative y offsets perpendicular (normal) to the edge segment.
            frac = max(0.05, min(0.95, 0.5 * (rel_x + 1.0)))
            base_x, base_y, nx, ny = point_and_normal_along_polyline(pts, frac)
            mx_pt = base_x + rel_y * nx + loff_x
            my_pt = base_y + rel_y * ny + loff_y

            paras = [
                TextParagraph(
                    runs=[
                        TextRun(
                            content=ln,
                            fontEastAsia=fp.east_asia,
                            fontLatin=fp.latin,
                            fontSizePx=fsize,
                            bold=l_b,
                            italic=l_i,
                            color=fcolor,
                        )
                    ],
                    align="center",
                )
                for ln in lines
            ]
            mw = max(measure_paragraph_px(pr, resolver=resolver).width_px for pr in paras)
            lw = mw * 1.12 + 12.0
            lh = fsize * 1.35 * len(lines) + 4.0

            nodes.append(
                SceneNode(
                    id=f"edge_{e.id}_label_{l_idx}",
                    type="roundRect" if bg_lbl else "text",
                    role="edge_label",
                    bbox=(mx_pt - lw * 0.5, my_pt - lh * 0.5, lw, lh),
                    z=z_cursor,
                    cornerRadiusPx=4.0 if bg_lbl else None,
                    fill=FillStyle(color=bg_lbl) if bg_lbl else None,
                    stroke=None,
                    text=TextBlock(paragraphs=paras, verticalAlign="middle", wrap=False, insetPx=(3.0, 1.0, 3.0, 1.0)),
                    source=SourceMeta(kind="drawio", sourceId=e.id, sourceTag="edgeLabel"),
                    editPolicy="native",
                )
            )
            z_cursor += 1

    # Normalize coordinates into a clean positive canvas with 40px padding
    all_xs: list[float] = []
    all_ys: list[float] = []
    for n in nodes:
        bx, by, bw, bh = n.bbox
        all_xs.extend([bx, bx + bw])
        all_ys.extend([by, by + bh])
    for ed in edges:
        for px, py in ed.points:
            all_xs.append(px)
            all_ys.append(py)

    pad = 40.0
    if all_xs and all_ys:
        min_x, max_x = min(all_xs), max(all_xs)
        min_y, max_y = min(all_ys), max(all_ys)
        shift_x = pad - min_x
        shift_y = pad - min_y
        canvas_w = max(400.0, (max_x - min_x) + 2.0 * pad)
        canvas_h = max(250.0, (max_y - min_y) + 2.0 * pad)

        for n in nodes:
            bx, by, bw, bh = n.bbox
            shifted = (bx + shift_x, by + shift_y, bw, bh)
            n.bbox = shifted
            n.sourceBBox = shifted
        for ed in edges:
            ed.points = [(px + shift_x, py + shift_y) for px, py in ed.points]
    else:
        canvas_w, canvas_h = 1200.0, 675.0

    bg_attr = _normalize_hex(model.attrib.get("background"), default="#FFFFFF") or "#FFFFFF"

    return SceneGraph(
        schemaVersion="0.1",
        title=p.stem,
        canvas=CanvasSpec(
            width=round(canvas_w, 1),
            height=round(canvas_h, 1),
            unit="px",
            background=bg_attr,
            slideMode=slide_mode,
        ),
        nodes=nodes,
        edges=edges,
        metadata={"sourceFile": str(p), "importer": "drawio", "pageIndex": page_index},
    )

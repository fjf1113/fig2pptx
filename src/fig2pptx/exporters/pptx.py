"""SceneGraph IR -> Native editable PowerPoint (.pptx) exporter."""

from __future__ import annotations

import io
import math
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional, Sequence

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Emu

from fig2pptx.exporters.ooxml_patch import (
    build_custgeom_shape_xml,
    build_straight_connector_xml,
    configure_body_pr,
    get_connection_site_idx,
    set_round_rect_radius,
    set_run_fonts_and_color,
    set_shape_fill,
    set_shape_line,
    set_shape_rotation,
    set_shape_shadow,
)
from fig2pptx.ir.schema import CanvasSpec, SceneEdge, SceneGraph, SceneNode, TextBlock, normalize_hex_color
from fig2pptx.ir.validator import resolve_safe_resource_path

EMU_PER_INCH = 914400.0
EMU_PER_PT = 12700.0
CSS_PX_PER_INCH = 96.0
DEFAULT_SLIDE_W_IN = 13.333333  # 16:9 widescreen (12192000 EMU)
DEFAULT_SLIDE_H_IN = 7.5        # 16:9 widescreen (6858000 EMU)
MIN_SLIDE_IN = 1.0
MAX_SLIDE_IN = 56.0             # PowerPoint OOXML hard limit (56 inches)

_NATIVE_PPTX_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"}


@dataclass
class CanvasTransform:
    slide_w_emu: int
    slide_h_emu: int
    scale_px_to_emu: float
    offset_x_emu: float
    offset_y_emu: float

    def x(self, px: float) -> int:
        return int(round(self.offset_x_emu + px * self.scale_px_to_emu))

    def y(self, py: float) -> int:
        return int(round(self.offset_y_emu + py * self.scale_px_to_emu))

    def length(self, d_px: float) -> int:
        return int(round(d_px * self.scale_px_to_emu))

    def px_to_pt(self, px: float) -> float:
        return (px * self.scale_px_to_emu) / EMU_PER_PT


@dataclass
class ExportStats:
    total_nodes: int = 0
    native_shapes: int = 0
    native_text_objects: int = 0
    native_vectors: int = 0
    raster_images: int = 0
    total_edges: int = 0
    bound_connectors: int = 0       # True p:cxnSp connectors with a:stCxn or a:endCxn in OOXML
    semantic_edges: int = 0         # custGeom polylines/curves with logical fromNode/toNode (unbound in PPT)
    unbound_edges: int = 0
    node_shape_ids: dict[str, int] = field(default_factory=dict)


def _clamp_slide_dimensions(sw_in: float, sh_in: float) -> tuple[float, float]:
    """Clamp slide dimensions cleanly within PowerPoint's [1.0, 56.0] inch limits."""
    if sw_in > MAX_SLIDE_IN or sh_in > MAX_SLIDE_IN:
        ratio = min(MAX_SLIDE_IN / sw_in, MAX_SLIDE_IN / sh_in)
        sw_in *= ratio
        sh_in *= ratio
    if sw_in < MIN_SLIDE_IN or sh_in < MIN_SLIDE_IN:
        ratio = max(MIN_SLIDE_IN / sw_in, MIN_SLIDE_IN / sh_in)
        sw_in = min(MAX_SLIDE_IN, sw_in * ratio)
        sh_in = min(MAX_SLIDE_IN, sh_in * ratio)
    return max(MIN_SLIDE_IN, min(MAX_SLIDE_IN, sw_in)), max(MIN_SLIDE_IN, min(MAX_SLIDE_IN, sh_in))


def compute_canvas_transform(canvas: CanvasSpec, margin_in: float = 0.08) -> CanvasTransform:
    if canvas.slideWidthIn and canvas.slideHeightIn:
        sw_in, sh_in = _clamp_slide_dimensions(canvas.slideWidthIn, canvas.slideHeightIn)
    elif canvas.slideMode == "match":
        sw_in = DEFAULT_SLIDE_W_IN
        sh_in = sw_in * (canvas.height / canvas.width)
        sw_in, sh_in = _clamp_slide_dimensions(sw_in, sh_in)
    else:
        sw_in, sh_in = DEFAULT_SLIDE_W_IN, DEFAULT_SLIDE_H_IN

    slide_w_emu = int(round(sw_in * EMU_PER_INCH))
    slide_h_emu = int(round(sh_in * EMU_PER_INCH))

    margin_emu = int(round(margin_in * EMU_PER_INCH)) if canvas.slideMode != "match" else 0
    avail_w = max(1, slide_w_emu - 2 * margin_emu)
    avail_h = max(1, slide_h_emu - 2 * margin_emu)

    scale = min(avail_w / canvas.width, avail_h / canvas.height)
    content_w = canvas.width * scale
    content_h = canvas.height * scale
    offset_x = (slide_w_emu - content_w) * 0.5
    offset_y = (slide_h_emu - content_h) * 0.5

    return CanvasTransform(
        slide_w_emu=slide_w_emu,
        slide_h_emu=slide_h_emu,
        scale_px_to_emu=scale,
        offset_x_emu=offset_x,
        offset_y_emu=offset_y,
    )


def _populate_text_frame(
    shape_el: etree._Element,
    tb: TextBlock,
    xf: CanvasTransform,
) -> None:
    txBody = shape_el.find(qn("p:txBody"))
    if txBody is None:
        return

    l_ins, t_ins, r_ins, b_ins = tb.insetPx
    configure_body_pr(
        txBody,
        l_ins_emu=xf.length(l_ins),
        t_ins_emu=xf.length(t_ins),
        r_ins_emu=xf.length(r_ins),
        b_ins_emu=xf.length(b_ins),
        vertical_align=tb.verticalAlign,
        wrap=tb.wrap,
    )

    for old_p in list(txBody.findall(qn("a:p"))):
        txBody.remove(old_p)

    # OOXML schema requires at least one <a:p> inside <p:txBody>
    if not tb.paragraphs:
        p_el = etree.SubElement(txBody, qn("a:p"))
        end_rpr = etree.SubElement(p_el, qn("a:endParaRPr"))
        end_rpr.set("lang", "zh-CN")
        return

    algn_map = {"left": "l", "center": "ctr", "right": "r"}

    for para in tb.paragraphs:
        p_el = etree.SubElement(txBody, qn("a:p"))
        pPr = etree.SubElement(p_el, qn("a:pPr"))
        pPr.set("algn", algn_map.get(para.align, "ctr"))
        pPr.set("eaLnBrk", "1")
        pPr.set("latinLnBrk", "0")

        if para.lineHeightPx is not None and para.lineHeightPx > 0:
            lnSpc = etree.SubElement(pPr, qn("a:lnSpc"))
            spcPts = etree.SubElement(lnSpc, qn("a:spcPts"))
            spcPts.set("val", str(max(100, int(round(xf.px_to_pt(para.lineHeightPx) * 100)))))

        if para.spaceBeforePx > 0.1:
            spcBef = etree.SubElement(pPr, qn("a:spcBef"))
            spcPts = etree.SubElement(spcBef, qn("a:spcPts"))
            spcPts.set("val", str(int(round(xf.px_to_pt(para.spaceBeforePx) * 100))))

        if para.spaceAfterPx > 0.1:
            spcAft = etree.SubElement(pPr, qn("a:spcAft"))
            spcPts = etree.SubElement(spcAft, qn("a:spcPts"))
            spcPts.set("val", str(int(round(xf.px_to_pt(para.spaceAfterPx) * 100))))

        for run in para.runs:
            r_el = etree.SubElement(p_el, qn("a:r"))
            rPr = etree.SubElement(r_el, qn("a:rPr"))
            set_run_fonts_and_color(
                rPr,
                font_latin=run.fontLatin,
                font_east_asia=run.fontEastAsia,
                font_size_pt=xf.px_to_pt(run.fontSizePx),
                bold=run.bold,
                italic=run.italic,
                color=run.color,
                opacity=run.opacity,
            )
            t_el = etree.SubElement(r_el, qn("a:t"))
            t_el.text = run.content


def _should_bind_port(
    node: SceneNode, port: str, pt: tuple[float, float], tolerance_px: float = 18.0
) -> bool:
    """Only attach PowerPoint a:stCxn/a:endCxn if the shape supports the port and endpoint sits near center."""
    if get_connection_site_idx(node.type, port) is None:
        return False
    x, y, w, h = node.bbox
    port_centers = {
        "top": (x + w * 0.5, y),
        "bottom": (x + w * 0.5, y + h),
        "left": (x, y + h * 0.5),
        "right": (x + w, y + h * 0.5),
    }
    pc = port_centers.get(port)
    if pc is None:
        return False
    return math.hypot(pt[0] - pc[0], pt[1] - pc[1]) <= tolerance_px


def _load_picture_source(img_path: Path) -> str | io.BytesIO:
    """Return path directly for python-pptx native formats, or convert WebP/exotic formats to PNG stream."""
    if img_path.suffix.lower() in _NATIVE_PPTX_IMAGE_EXTS:
        return str(img_path)
    buf = io.BytesIO()
    with Image.open(img_path) as im:
        im.convert("RGBA").save(buf, format="PNG")
    buf.seek(0)
    return buf


def export_pptx(
    scene: SceneGraph,
    output_path: str | Path,
    margin_in: float = 0.08,
    base_dir: Optional[Path] = None,
    allowed_roots: Optional[Sequence[Path]] = None,
) -> tuple[Path, ExportStats, CanvasTransform]:
    """Export a SceneGraph IR to a native, editable .pptx file."""
    prs = Presentation()
    xf = compute_canvas_transform(scene.canvas, margin_in=margin_in)
    prs.slide_width = Emu(xf.slide_w_emu)
    prs.slide_height = Emu(xf.slide_h_emu)

    blank_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(blank_layout)

    # Set slide background color (strict 6-digit hex)
    bg = slide.background
    bg_fill = bg.fill
    bg_fill.solid()
    bg_hex = normalize_hex_color(scene.canvas.background, fallback="#FFFFFF").lstrip("#")
    bg_fill.fore_color.rgb = RGBColor(
        int(bg_hex[0:2], 16), int(bg_hex[2:4], 16), int(bg_hex[4:6], 16)
    )

    eff_base = base_dir
    if eff_base is None and scene._trusted_resource_roots:
        eff_base = scene._trusted_resource_roots[0]
    elif eff_base is None and scene.metadata.get("sourceFile"):
        try:
            eff_base = Path(str(scene.metadata["sourceFile"])).resolve().parent
        except OSError:
            eff_base = None

    eff_allowed_roots: Optional[list[Path]]
    if allowed_roots is not None:
        eff_allowed_roots = [Path(r).resolve() for r in allowed_roots]
    elif scene._trusted_resource_roots:
        eff_allowed_roots = [Path(r).resolve() for r in scene._trusted_resource_roots]
        if base_dir is not None:
            eff_allowed_roots.append(Path(base_dir).resolve())
    elif eff_base is not None:
        eff_allowed_roots = [Path(eff_base).resolve()]
    else:
        eff_allowed_roots = None

    spTree = slide.shapes._spTree
    stats = ExportStats(total_nodes=len(scene.nodes), total_edges=len(scene.edges))

    node_by_id = {n.id: n for n in scene.nodes}
    resolved_images: dict[str, Path] = {}
    next_id = 100

    def alloc_id() -> int:
        nonlocal next_id
        val = next_id
        next_id += 1
        return val

    # Pre-resolve image resources & pre-allocate shape IDs ONLY for nodes that will actually be emitted
    node_shape_ids: dict[str, int] = {}
    for n in scene.nodes:
        if n.role == "background" and n.type == "rect" and n.text is None and n.stroke is None:
            continue
        if n.type == "image":
            if not n.imagePath:
                continue
            rp, err = resolve_safe_resource_path(n.imagePath, base_dir=eff_base, allowed_roots=eff_allowed_roots)
            if err is not None:
                raise ValueError(f"[SECURITY_PATH_OUT_OF_BOUNDS] Blocked image resource on node '{n.id}': {err}")
            if rp is None or not rp.exists():
                raise FileNotFoundError(f"Missing image resource for node '{n.id}': {rp or n.imagePath}")
            resolved_images[n.id] = rp
        elif n.type == "vector" and not n.vectorPaths:
            continue
        node_shape_ids[n.id] = alloc_id()
    stats.node_shape_ids = node_shape_ids

    # Merge nodes and edges into a single z-ordered paint stream
    items: list[tuple[int, int, str, SceneNode | SceneEdge]] = []
    for idx, n in enumerate(scene.nodes):
        items.append((n.z, idx, "node", n))
    for idx, e in enumerate(scene.edges):
        items.append((e.z, idx + 100000, "edge", e))
    items.sort(key=lambda t: (t[0], t[1]))

    for _, _, kind, obj in items:
        if kind == "node":
            node: SceneNode = obj  # type: ignore[assignment]
            if node.id not in node_shape_ids:
                continue
            sid = node_shape_ids[node.id]
            x, y, w, h = node.bbox

            if node.type in (
                "rect",
                "roundRect",
                "ellipse",
                "circle",
                "diamond",
                "cylinder",
                "hexagon",
                "parallelogram",
            ):
                mso_map = {
                    "rect": MSO_SHAPE.RECTANGLE,
                    "roundRect": MSO_SHAPE.ROUNDED_RECTANGLE,
                    "ellipse": MSO_SHAPE.OVAL,
                    "circle": MSO_SHAPE.OVAL,
                    "diamond": MSO_SHAPE.DIAMOND,
                    "cylinder": MSO_SHAPE.CAN,
                    "hexagon": MSO_SHAPE.HEXAGON,
                    "parallelogram": MSO_SHAPE.PARALLELOGRAM,
                }
                shape = slide.shapes.add_shape(
                    mso_map[node.type],
                    Emu(xf.x(x)),
                    Emu(xf.y(y)),
                    Emu(max(12700, xf.length(w))),
                    Emu(max(12700, xf.length(h))),
                )
                cNvPr = shape._element.find(f"{qn('p:nvSpPr')}/{qn('p:cNvPr')}")
                if cNvPr is not None:
                    cNvPr.set("id", str(sid))
                    cNvPr.set("name", node.id)

                spPr = shape._element.find(qn("p:spPr"))
                if spPr is not None:
                    if node.type == "roundRect" and node.cornerRadiusPx:
                        set_round_rect_radius(spPr, node.cornerRadiusPx, w, h)
                    set_shape_fill(spPr, node.fill)
                    set_shape_line(spPr, node.stroke, xf.scale_px_to_emu)
                    set_shape_shadow(spPr, node.shadow, xf.scale_px_to_emu)
                    set_shape_rotation(spPr, node.rotationDeg)

                if node.text is not None:
                    _populate_text_frame(shape._element, node.text, xf)
                    if node.text.plain_text.strip():
                        stats.native_text_objects += 1
                stats.native_shapes += 1

            elif node.type == "text":
                tb_shape = slide.shapes.add_textbox(
                    Emu(xf.x(x)),
                    Emu(xf.y(y)),
                    Emu(max(12700, xf.length(w))),
                    Emu(max(12700, xf.length(h))),
                )
                cNvPr = tb_shape._element.find(f"{qn('p:nvSpPr')}/{qn('p:cNvPr')}")
                if cNvPr is not None:
                    cNvPr.set("id", str(sid))
                    cNvPr.set("name", node.id)
                spPr = tb_shape._element.find(qn("p:spPr"))
                if spPr is not None:
                    set_shape_rotation(spPr, node.rotationDeg)
                if node.text is not None:
                    _populate_text_frame(tb_shape._element, node.text, xf)
                    if node.text.plain_text.strip():
                        stats.native_text_objects += 1

            elif node.type == "vector" and node.vectorPaths:
                subpaths_emu = []
                for vp in node.vectorPaths:
                    cmds_emu = []
                    for c in vp.commands:
                        op = c[0]
                        if op in ("M", "L"):
                            cmds_emu.append([op, xf.x(c[1]), xf.y(c[2])])
                        elif op == "C":
                            cmds_emu.append(
                                [
                                    "C",
                                    xf.x(c[1]),
                                    xf.y(c[2]),
                                    xf.x(c[3]),
                                    xf.y(c[4]),
                                    xf.x(c[5]),
                                    xf.y(c[6]),
                                ]
                            )
                        elif op == "Z":
                            cmds_emu.append(["Z"])
                    subpaths_emu.append(
                        {
                            "commands": cmds_emu,
                            "filled": vp.fill is not None or node.fill is not None,
                            "stroked": vp.stroke is not None or node.stroke is not None,
                        }
                    )

                sp_el = build_custgeom_shape_xml(
                    shape_id=sid,
                    name=node.id,
                    x_emu=xf.x(x),
                    y_emu=xf.y(y),
                    w_emu=xf.length(w),
                    h_emu=xf.length(h),
                    subpaths_emu=subpaths_emu,
                    fill=node.fill,
                    stroke=node.stroke,
                    scale_px_to_emu=xf.scale_px_to_emu,
                )
                spPr = sp_el.find(qn("p:spPr"))
                if spPr is not None:
                    set_shape_rotation(spPr, node.rotationDeg)
                spTree.append(sp_el)
                stats.native_vectors += 1

            elif node.type == "image" and node.id in resolved_images:
                img_path = resolved_images[node.id]
                pic = slide.shapes.add_picture(
                    _load_picture_source(img_path),
                    Emu(xf.x(x)),
                    Emu(xf.y(y)),
                    Emu(max(12700, xf.length(w))),
                    Emu(max(12700, xf.length(h))),
                )
                cNvPr = pic._element.find(f"{qn('p:nvPicPr')}/{qn('p:cNvPr')}")
                if cNvPr is not None:
                    cNvPr.set("id", str(sid))
                    cNvPr.set("name", node.id)
                stats.raster_images += 1

        else:
            edge: SceneEdge = obj  # type: ignore[assignment]
            eid = alloc_id()

            if edge.routing == "straight" and len(edge.points) == 2:
                p1, p2 = edge.points[0], edge.points[1]
                st_cxn: Optional[tuple[int, int]] = None
                end_cxn: Optional[tuple[int, int]] = None

                if (
                    edge.fromNode
                    and edge.fromPort
                    and edge.fromNode in node_shape_ids
                    and _should_bind_port(node_by_id[edge.fromNode], edge.fromPort, p1)
                ):
                    idx_s = get_connection_site_idx(node_by_id[edge.fromNode].type, edge.fromPort)
                    if idx_s is not None:
                        st_cxn = (node_shape_ids[edge.fromNode], idx_s)
                if (
                    edge.toNode
                    and edge.toPort
                    and edge.toNode in node_shape_ids
                    and _should_bind_port(node_by_id[edge.toNode], edge.toPort, p2)
                ):
                    idx_t = get_connection_site_idx(node_by_id[edge.toNode].type, edge.toPort)
                    if idx_t is not None:
                        end_cxn = (node_shape_ids[edge.toNode], idx_t)

                if st_cxn is not None or end_cxn is not None:
                    stats.bound_connectors += 1
                else:
                    stats.unbound_edges += 1

                cxn_el = build_straight_connector_xml(
                    shape_id=eid,
                    name=edge.id,
                    x1_emu=xf.x(p1[0]),
                    y1_emu=xf.y(p1[1]),
                    x2_emu=xf.x(p2[0]),
                    y2_emu=xf.y(p2[1]),
                    stroke=edge.stroke,
                    scale_px_to_emu=xf.scale_px_to_emu,
                    start_arrow=edge.startArrow,
                    end_arrow=edge.endArrow,
                    arrow_scale=edge.arrowScale,
                    st_cxn=st_cxn,
                    end_cxn=end_cxn,
                )
                spTree.append(cxn_el)
            else:
                # Multi-segment elbow/polyline or curved Bezier -> exact native a:custGeom vector line
                cmds_emu = []
                xs_emu: list[int] = []
                ys_emu: list[int] = []

                if edge.cubicSegments:
                    last_end: Optional[tuple[int, int]] = None
                    for x0, y0, c1x, c1y, c2x, c2y, x1, y1 in edge.cubicSegments:
                        ex0, ey0 = xf.x(x0), xf.y(y0)
                        ec1x, ec1y = xf.x(c1x), xf.y(c1y)
                        ec2x, ec2y = xf.x(c2x), xf.y(c2y)
                        ex1, ey1 = xf.x(x1), xf.y(y1)
                        if last_end is None or abs(ex0 - last_end[0]) > 100 or abs(ey0 - last_end[1]) > 100:
                            cmds_emu.append(["M", ex0, ey0])
                            xs_emu.append(ex0)
                            ys_emu.append(ey0)
                        cmds_emu.append(["C", ec1x, ec1y, ec2x, ec2y, ex1, ey1])
                        xs_emu.extend([ec1x, ec2x, ex1])
                        ys_emu.extend([ec1y, ec2y, ey1])
                        last_end = (ex1, ey1)
                else:
                    for idx_p, (px, py) in enumerate(edge.points):
                        ex, ey = xf.x(px), xf.y(py)
                        cmds_emu.append(["M" if idx_p == 0 else "L", ex, ey])
                        xs_emu.append(ex)
                        ys_emu.append(ey)

                if not xs_emu:
                    continue
                min_x, max_x = min(xs_emu), max(xs_emu)
                min_y, max_y = min(ys_emu), max(ys_emu)

                sp_el = build_custgeom_shape_xml(
                    shape_id=eid,
                    name=edge.id,
                    x_emu=min_x,
                    y_emu=min_y,
                    w_emu=max_x - min_x,
                    h_emu=max_y - min_y,
                    subpaths_emu=[{"commands": cmds_emu, "filled": False, "stroked": True}],
                    fill=None,
                    stroke=edge.stroke,
                    scale_px_to_emu=xf.scale_px_to_emu,
                    start_arrow=edge.startArrow,
                    end_arrow=edge.endArrow,
                    arrow_scale=edge.arrowScale,
                )
                spTree.append(sp_el)
                # Honest disclosure: custGeom polylines/curves are NOT OOXML-bound connectors
                if edge.fromNode or edge.toNode:
                    stats.semantic_edges += 1
                else:
                    stats.unbound_edges += 1

    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return out, stats, xf

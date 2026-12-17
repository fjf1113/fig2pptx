"""Isolated DrawingML / OOXML helpers for native PowerPoint editability.

All raw XML manipulations live in this module so importers and higher-level
pipeline code stay clean and testable.
"""

from __future__ import annotations

from typing import Any, Literal, Optional

from lxml import etree
from pptx.oxml.ns import qn

from fig2pptx.ir.schema import FillStyle, ShadowStyle, StrokeStyle, normalize_hex_color

# Connection site index mapping by PowerPoint preset geometry (OOXML presetShapeDefinitions.xml)
# - rect, roundRect, diamond, cylinder (can), parallelogram: 4 cardinal sites (0=top, 1=left, 2=bottom, 3=right)
# - ellipse / circle: 8 sites around perimeter (0=top, 2=left, 4=bottom, 6=right)
_CARDINAL_4_SHAPES = {"rect", "roundRect", "diamond", "cylinder", "parallelogram"}
_ELLIPSE_8_SHAPES = {"ellipse", "circle"}

PORT_TO_CXN_IDX: dict[str, int] = {
    "top": 0,
    "left": 1,
    "bottom": 2,
    "right": 3,
}

_ELLIPSE_PORT_TO_CXN_IDX: dict[str, int] = {
    "top": 0,
    "left": 2,
    "bottom": 4,
    "right": 6,
}


def get_connection_site_idx(shape_type: str, port: str) -> Optional[int]:
    """Return the exact OOXML connection site index for a shape type and cardinal port, or None if unsupported."""
    if shape_type in _CARDINAL_4_SHAPES:
        return PORT_TO_CXN_IDX.get(port)
    if shape_type in _ELLIPSE_8_SHAPES:
        return _ELLIPSE_PORT_TO_CXN_IDX.get(port)
    return None


def _hex_rgb(color: str) -> str:
    return normalize_hex_color(color, fallback="#000000").lstrip("#")


def set_shape_rotation(spPr: etree._Element, rotation_deg: float) -> None:
    """Apply rotation in degrees to <a:xfrm rot='...'> (60,000 units per degree)."""
    if abs(rotation_deg % 360.0) < 0.05:
        return
    xfrm = spPr.find(qn("a:xfrm"))
    if xfrm is None:
        return
    rot_val = int(round((rotation_deg % 360.0) * 60000.0))
    xfrm.set("rot", str(rot_val))


def _alpha_val(opacity: float) -> str:
    return str(int(round(max(0.0, min(1.0, opacity)) * 100000)))


def _make_srgb_clr(color: str, opacity: float = 1.0) -> etree._Element:
    srgb = etree.Element(qn("a:srgbClr"))
    srgb.set("val", _hex_rgb(color))
    if opacity < 0.999:
        alpha = etree.SubElement(srgb, qn("a:alpha"))
        alpha.set("val", _alpha_val(opacity))
    return srgb


def set_shape_fill(spPr: etree._Element, fill: Optional[FillStyle]) -> None:
    """Set <a:solidFill> or <a:noFill/> on a shape's <p:spPr>."""
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill"):
        old = spPr.find(qn(tag))
        if old is not None:
            spPr.remove(old)

    # Insert right after geom (<a:prstGeom> or <a:custGeom>) or <a:xfrm>
    insert_idx = 0
    for idx, child in enumerate(spPr):
        if child.tag in (qn("a:xfrm"), qn("a:custGeom"), qn("a:prstGeom")):
            insert_idx = idx + 1

    if fill is None:
        spPr.insert(insert_idx, etree.Element(qn("a:noFill")))
    else:
        sf = etree.Element(qn("a:solidFill"))
        sf.append(_make_srgb_clr(fill.color, fill.opacity))
        spPr.insert(insert_idx, sf)


def _select_prst_dash(dash_array: Optional[list[float]], width_px: float) -> Optional[str]:
    if not dash_array:
        return None
    d0 = dash_array[0] / max(width_px, 0.5)
    if d0 <= 1.5:
        return "sysDot"
    if d0 <= 3.5:
        return "dash"
    return "lgDash"


def set_shape_line(
    spPr: etree._Element,
    stroke: Optional[StrokeStyle],
    scale_px_to_emu: float,
    start_arrow: str = "none",
    end_arrow: str = "none",
    arrow_scale: Literal["sm", "med", "lg"] = "med",
) -> None:
    """Configure <a:ln> cleanly (width, color, opacity, dash, cap, join, arrowheads)."""
    old = spPr.find(qn("a:ln"))
    if old is not None:
        spPr.remove(old)

    # Insert before <a:effectLst> if present
    eff = spPr.find(qn("a:effectLst"))
    insert_idx = list(spPr).index(eff) if eff is not None else len(spPr)

    ln = etree.Element(qn("a:ln"))
    if stroke is None:
        etree.SubElement(ln, qn("a:noFill"))
        spPr.insert(insert_idx, ln)
        return

    w_emu = max(6350, int(round(stroke.widthPx * scale_px_to_emu)))
    ln.set("w", str(w_emu))
    if stroke.lineCap == "round":
        ln.set("cap", "rnd")
    elif stroke.lineCap == "square":
        ln.set("cap", "sq")
    else:
        ln.set("cap", "flat")

    sf = etree.SubElement(ln, qn("a:solidFill"))
    sf.append(_make_srgb_clr(stroke.color, stroke.opacity))

    prst_dash = _select_prst_dash(stroke.dashArray, stroke.widthPx)
    if prst_dash:
        pd = etree.SubElement(ln, qn("a:prstDash"))
        pd.set("val", prst_dash)

    if stroke.lineJoin == "round":
        etree.SubElement(ln, qn("a:round"))
    elif stroke.lineJoin == "bevel":
        etree.SubElement(ln, qn("a:bevel"))
    else:
        miter = etree.SubElement(ln, qn("a:miter"))
        miter.set("lim", "800000")

    if start_arrow and start_arrow != "none":
        he = etree.SubElement(ln, qn("a:headEnd"))
        he.set("type", start_arrow)
        he.set("w", arrow_scale)
        he.set("len", arrow_scale)

    if end_arrow and end_arrow != "none":
        te = etree.SubElement(ln, qn("a:tailEnd"))
        te.set("type", end_arrow)
        te.set("w", arrow_scale)
        te.set("len", arrow_scale)

    spPr.insert(insert_idx, ln)


def set_shape_shadow(
    spPr: etree._Element, shadow: Optional[ShadowStyle], scale_px_to_emu: float
) -> None:
    """Attach a native <a:outerShdw> effect, or explicit empty <a:effectLst/> to disable theme shadow."""
    old = spPr.find(qn("a:effectLst"))
    if old is not None:
        spPr.remove(old)

    eff_lst = etree.SubElement(spPr, qn("a:effectLst"))
    if shadow is None:
        # Empty <a:effectLst/> explicitly clears PowerPoint's default theme effectRef drop shadow!
        return

    import math

    shdw = etree.SubElement(eff_lst, qn("a:outerShdw"))
    blur_emu = max(0, int(round(shadow.blur * scale_px_to_emu)))
    dist_emu = max(0, int(round(math.hypot(shadow.dx, shadow.dy) * scale_px_to_emu)))
    angle_deg = math.degrees(math.atan2(shadow.dy, shadow.dx)) % 360.0
    dir_val = int(round(angle_deg * 60000))

    shdw.set("blurRad", str(blur_emu))
    shdw.set("dist", str(dist_emu))
    shdw.set("dir", str(dir_val))
    shdw.set("rotWithShape", "0")
    shdw.append(_make_srgb_clr(shadow.color, shadow.opacity))


def set_round_rect_radius(spPr: etree._Element, corner_radius_px: float, w_px: float, h_px: float) -> None:
    """Set exact roundRect corner adjustment value in <a:prstGeom prst='roundRect'>."""
    prst = spPr.find(qn("a:prstGeom"))
    if prst is None:
        return
    min_dim = max(min(w_px, h_px), 1e-6)
    ratio = max(0.0, min(0.5, corner_radius_px / min_dim))
    adj_val = int(round(ratio * 100000))
    avLst = prst.find(qn("a:avLst"))
    if avLst is None:
        avLst = etree.SubElement(prst, qn("a:avLst"))
    else:
        avLst.clear()
    gd = etree.SubElement(avLst, qn("a:gd"))
    gd.set("name", "adj")
    gd.set("fmla", f"val {adj_val}")


def configure_body_pr(
    txBody: etree._Element,
    l_ins_emu: int,
    t_ins_emu: int,
    r_ins_emu: int,
    b_ins_emu: int,
    vertical_align: Literal["top", "middle", "bottom"],
    wrap: bool,
) -> None:
    """Explicitly lock textbox margins, vertical anchor, wrap mode, and <a:noAutofit/>."""
    bodyPr = txBody.find(qn("a:bodyPr"))
    if bodyPr is None:
        bodyPr = etree.Element(qn("a:bodyPr"))
        txBody.insert(0, bodyPr)

    bodyPr.set("wrap", "square" if wrap else "none")
    bodyPr.set("lIns", str(max(0, l_ins_emu)))
    bodyPr.set("tIns", str(max(0, t_ins_emu)))
    bodyPr.set("rIns", str(max(0, r_ins_emu)))
    bodyPr.set("bIns", str(max(0, b_ins_emu)))
    anchor_map = {"top": "t", "middle": "ctr", "bottom": "b"}
    bodyPr.set("anchor", anchor_map.get(vertical_align, "ctr"))
    bodyPr.set("rtlCol", "0")

    for tag in ("a:noAutofit", "a:normAutofit", "a:spAutoFit"):
        old = bodyPr.find(qn(tag))
        if old is not None:
            bodyPr.remove(old)
    etree.SubElement(bodyPr, qn("a:noAutofit"))


def set_run_fonts_and_color(
    rPr: etree._Element,
    font_latin: str,
    font_east_asia: str,
    font_size_pt: float,
    bold: bool,
    italic: bool,
    color: str,
    opacity: float = 1.0,
) -> None:
    """Explicitly write a:latin, a:ea, a:cs, size, weight, and srgbClr on <a:rPr>."""
    rPr.set("lang", "zh-CN")
    rPr.set("sz", str(max(100, int(round(font_size_pt * 100)))))
    rPr.set("b", "1" if bold else "0")
    rPr.set("i", "1" if italic else "0")
    rPr.set("dirty", "0")

    for tag in ("a:solidFill", "a:latin", "a:ea", "a:cs"):
        old = rPr.find(qn(tag))
        if old is not None:
            rPr.remove(old)

    sf = etree.SubElement(rPr, qn("a:solidFill"))
    sf.append(_make_srgb_clr(color, opacity))

    latin = etree.SubElement(rPr, qn("a:latin"))
    latin.set("typeface", font_latin)
    ea = etree.SubElement(rPr, qn("a:ea"))
    ea.set("typeface", font_east_asia)
    cs = etree.SubElement(rPr, qn("a:cs"))
    cs.set("typeface", font_latin)


def build_custgeom_shape_xml(
    shape_id: int,
    name: str,
    x_emu: int,
    y_emu: int,
    w_emu: int,
    h_emu: int,
    subpaths_emu: list[dict[str, Any]],
    fill: Optional[FillStyle],
    stroke: Optional[StrokeStyle],
    scale_px_to_emu: float,
    start_arrow: str = "none",
    end_arrow: str = "none",
    arrow_scale: Literal["sm", "med", "lg"] = "med",
) -> etree._Element:
    """Build a complete <p:sp> element using <a:custGeom> supporting multiple M/L/C/Z paths."""
    sp = etree.Element(qn("p:sp"))

    nvSpPr = etree.SubElement(sp, qn("p:nvSpPr"))
    cNvPr = etree.SubElement(nvSpPr, qn("p:cNvPr"))
    cNvPr.set("id", str(shape_id))
    cNvPr.set("name", name)
    etree.SubElement(nvSpPr, qn("p:cNvSpPr"))
    etree.SubElement(nvSpPr, qn("p:nvPr"))

    spPr = etree.SubElement(sp, qn("p:spPr"))

    coord_w = max(12700, w_emu)
    coord_h = max(12700, h_emu)

    xfrm = etree.SubElement(spPr, qn("a:xfrm"))
    off = etree.SubElement(xfrm, qn("a:off"))
    off.set("x", str(x_emu))
    off.set("y", str(y_emu))
    ext = etree.SubElement(xfrm, qn("a:ext"))
    ext.set("cx", str(coord_w))
    ext.set("cy", str(coord_h))

    custGeom = etree.SubElement(spPr, qn("a:custGeom"))
    etree.SubElement(custGeom, qn("a:avLst"))
    etree.SubElement(custGeom, qn("a:gdLst"))
    etree.SubElement(custGeom, qn("a:ahLst"))
    etree.SubElement(custGeom, qn("a:cxnLst"))
    rect = etree.SubElement(custGeom, qn("a:rect"))
    rect.set("l", "l")
    rect.set("t", "t")
    rect.set("r", "r")
    rect.set("b", "b")

    pathLst = etree.SubElement(custGeom, qn("a:pathLst"))
    for spath in subpaths_emu:
        p_el = etree.SubElement(pathLst, qn("a:path"))
        p_el.set("w", str(coord_w))
        p_el.set("h", str(coord_h))
        if not spath.get("filled", False):
            p_el.set("fill", "none")
        p_el.set("stroke", "1" if spath.get("stroked", True) else "0")

        for cmd in spath["commands"]:
            op = cmd[0]
            if op == "M":
                mv = etree.SubElement(p_el, qn("a:moveTo"))
                pt = etree.SubElement(mv, qn("a:pt"))
                pt.set("x", str(int(round(cmd[1] - x_emu))))
                pt.set("y", str(int(round(cmd[2] - y_emu))))
            elif op == "L":
                ln = etree.SubElement(p_el, qn("a:lnTo"))
                pt = etree.SubElement(ln, qn("a:pt"))
                pt.set("x", str(int(round(cmd[1] - x_emu))))
                pt.set("y", str(int(round(cmd[2] - y_emu))))
            elif op == "C":
                cb = etree.SubElement(p_el, qn("a:cubicBezTo"))
                for px, py in ((cmd[1], cmd[2]), (cmd[3], cmd[4]), (cmd[5], cmd[6])):
                    pt = etree.SubElement(cb, qn("a:pt"))
                    pt.set("x", str(int(round(px - x_emu))))
                    pt.set("y", str(int(round(py - y_emu))))
            elif op == "Z":
                etree.SubElement(p_el, qn("a:close"))

    set_shape_fill(spPr, fill)
    set_shape_line(
        spPr,
        stroke=stroke,
        scale_px_to_emu=scale_px_to_emu,
        start_arrow=start_arrow,
        end_arrow=end_arrow,
        arrow_scale=arrow_scale,
    )

    return sp


def build_straight_connector_xml(
    shape_id: int,
    name: str,
    x1_emu: int,
    y1_emu: int,
    x2_emu: int,
    y2_emu: int,
    stroke: StrokeStyle,
    scale_px_to_emu: float,
    start_arrow: str = "none",
    end_arrow: str = "none",
    arrow_scale: Literal["sm", "med", "lg"] = "med",
    st_cxn: Optional[tuple[int, int]] = None,
    end_cxn: Optional[tuple[int, int]] = None,
) -> etree._Element:
    """Build a native <p:cxnSp> straightConnector1 with optional a:stCxn / a:endCxn bindings."""
    cxnSp = etree.Element(qn("p:cxnSp"))

    nvCxnSpPr = etree.SubElement(cxnSp, qn("p:nvCxnSpPr"))
    cNvPr = etree.SubElement(nvCxnSpPr, qn("p:cNvPr"))
    cNvPr.set("id", str(shape_id))
    cNvPr.set("name", name)

    cNvCxnSpPr = etree.SubElement(nvCxnSpPr, qn("p:cNvCxnSpPr"))
    if st_cxn is not None:
        el = etree.SubElement(cNvCxnSpPr, qn("a:stCxn"))
        el.set("id", str(st_cxn[0]))
        el.set("idx", str(st_cxn[1]))
    if end_cxn is not None:
        el = etree.SubElement(cNvCxnSpPr, qn("a:endCxn"))
        el.set("id", str(end_cxn[0]))
        el.set("idx", str(end_cxn[1]))

    etree.SubElement(nvCxnSpPr, qn("p:nvPr"))

    spPr = etree.SubElement(cxnSp, qn("p:spPr"))
    xfrm = etree.SubElement(spPr, qn("a:xfrm"))
    if x2_emu < x1_emu:
        xfrm.set("flipH", "1")
    if y2_emu < y1_emu:
        xfrm.set("flipV", "1")

    off = etree.SubElement(xfrm, qn("a:off"))
    off.set("x", str(min(x1_emu, x2_emu)))
    off.set("y", str(min(y1_emu, y2_emu)))
    ext = etree.SubElement(xfrm, qn("a:ext"))
    ext.set("cx", str(abs(x2_emu - x1_emu)))
    ext.set("cy", str(abs(y2_emu - y1_emu)))

    prstGeom = etree.SubElement(spPr, qn("a:prstGeom"))
    prstGeom.set("prst", "straightConnector1")
    etree.SubElement(prstGeom, qn("a:avLst"))

    set_shape_line(
        spPr,
        stroke=stroke,
        scale_px_to_emu=scale_px_to_emu,
        start_arrow=start_arrow,
        end_arrow=end_arrow,
        arrow_scale=arrow_scale,
    )

    return cxnSp

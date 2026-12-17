"""Four-layer conversion quality inspector (Package, Geometry/Text, Visual, Editability)."""

from __future__ import annotations

import json
import math
import zipfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Optional

from lxml import etree
from pptx.oxml.ns import qn

from fig2pptx.exporters.pptx import ExportStats
from fig2pptx.ir.schema import SceneGraph
from fig2pptx.layout.text_metrics import measure_paragraph_px
from fig2pptx.quality.visual_diff import VisualDiffReport
from fig2pptx.renderers.powerpoint import ComRenderResult


@dataclass
class TextWrapIssue:
    node_id: str
    text_preview: str
    expected_lines: int
    actual_lines: int
    source: str  # "powerpoint_com" or "font_metrics"


@dataclass
class QualityReport:
    # Layer 1: Package integrity
    package_valid: bool = True
    package_errors: list[str] = field(default_factory=list)
    unique_shape_ids: bool = True

    # Layer 2: Geometry & typography
    missing_glyph_warnings: list[str] = field(default_factory=list)
    text_wrap_issues: list[TextWrapIssue] = field(default_factory=list)
    out_of_bounds_nodes: list[str] = field(default_factory=list)

    # Layer 3: Visual consistency
    render_backend: str = "none"
    visual_diff: Optional[dict[str, Any]] = None

    # Layer 4: Editability summary
    source_text_count: int = 0
    native_text_count: int = 0
    native_shape_count: int = 0
    native_vector_icon_count: int = 0
    raster_fallback_count: int = 0
    total_edges: int = 0
    bound_connectors: int = 0
    semantic_edges: int = 0
    repair_rounds: int = 0

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    def save(self, path: str | Path) -> Path:
        p = Path(path)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(self.to_dict(), indent=2, ensure_ascii=False), encoding="utf-8")
        return p

    def format_summary(self) -> str:
        lines = [
            "=== fig2pptx 转换质量报告 ===",
            f"包完整性校验       : {'PASS' if self.package_valid else 'FAIL'}",
            f"原生可编辑文本对象 : {self.native_text_count} / {self.source_text_count}",
            f"原生基础形状       : {self.native_shape_count}",
            f"原生矢量图标/图形  : {self.native_vector_icon_count}",
            f"局部透明贴图降级   : {self.raster_fallback_count}",
            f"真实绑定连接器(cxn): {self.bound_connectors} / {self.total_edges}"
            + (f" (另有逻辑折线/曲线 {self.semantic_edges})" if self.semantic_edges else ""),
            f"非预期折行/溢出    : {len(self.text_wrap_issues)}",
            f"缺字警告           : {len(self.missing_glyph_warnings)}",
            f"渲染校验后端       : {self.render_backend}",
            f"自动纠偏轮数       : {self.repair_rounds}",
        ]
        if self.visual_diff:
            lines.append(
                f"前景视觉相似度     : {self.visual_diff['foreground_similarity'] * 100:.1f}% "
                f"(全局像素匹配 {self.visual_diff['pixel_match_rate'] * 100:.1f}%, "
                f"前景MAE {self.visual_diff['foreground_mae']})"
            )
        if self.text_wrap_issues:
            lines.append("折行明细:")
            for wi in self.text_wrap_issues[:8]:
                lines.append(
                    f"  - [{wi.node_id}] 预期 {wi.expected_lines} 行 / 实测 {wi.actual_lines} 行: {wi.text_preview}"
                )
        return "\n".join(lines)


def check_pptx_package_integrity(pptx_path: str | Path) -> tuple[bool, bool, list[str]]:
    """Verify ZIP structure, XML well-formedness, and shape ID uniqueness in slide1.xml."""
    errors: list[str] = []
    unique_ids = True
    try:
        with zipfile.ZipFile(pptx_path, "r") as zf:
            bad = zf.testzip()
            if bad is not None:
                errors.append(f"Corrupted zip member: {bad}")
            if "ppt/slides/slide1.xml" not in zf.namelist():
                errors.append("Missing ppt/slides/slide1.xml")
                return False, False, errors

            slide_xml = etree.fromstring(zf.read("ppt/slides/slide1.xml"))
            seen_ids: set[str] = set()
            for cnv in slide_xml.findall(".//" + qn("p:cNvPr")):
                sid = cnv.get("id")
                if sid in seen_ids:
                    unique_ids = False
                    errors.append(f"Duplicate p:cNvPr id={sid} (name={cnv.get('name')})")
                if sid is not None:
                    seen_ids.add(sid)

            # Check slide rels targets exist
            rels_name = "ppt/slides/_rels/slide1.xml.rels"
            if rels_name in zf.namelist():
                rels_xml = etree.fromstring(zf.read(rels_name))
                names = set(zf.namelist())
                for rel in rels_xml:
                    target = rel.get("Target", "")
                    if target.startswith("../"):
                        resolved = "ppt/" + target[3:]
                        if resolved not in names:
                            errors.append(f"Broken relationship target: {target}")
    except Exception as exc:
        errors.append(f"Package inspection exception: {exc}")
        return False, False, errors

    return len(errors) == 0, unique_ids, errors


def inspect_conversion(
    scene: SceneGraph,
    pptx_path: str | Path,
    stats: ExportStats,
    com_result: Optional[ComRenderResult] = None,
    visual_diff: Optional[VisualDiffReport] = None,
    render_backend: str = "none",
    repair_rounds: int = 0,
) -> QualityReport:
    pkg_ok, unique_ids, pkg_errors = check_pptx_package_integrity(pptx_path)

    missing_glyphs: list[str] = []
    wrap_issues: list[TextWrapIssue] = []
    oob_nodes: list[str] = []

    cw, ch = scene.canvas.width, scene.canvas.height
    source_text_nodes = [n for n in scene.nodes if n.text and n.text.plain_text.strip()]
    node_by_id = {n.id: n for n in scene.nodes}

    # Static fontTools & bounds checks
    for n in scene.nodes:
        if n.role == "background":
            continue
        x, y, w, h = n.bbox
        if x < -12 or y < -12 or x + w > cw + 12 or y + h > ch + 12:
            oob_nodes.append(n.id)

        if n.text and n.text.paragraphs:
            l_ins, _, r_ins, _ = n.text.insetPx
            usable_w = max(1.0, w - l_ins - r_ins)
            est_total_lines = 0
            for p in n.text.paragraphs:
                m = measure_paragraph_px(p)
                if m.missing_chars:
                    missing_glyphs.append(f"{n.id}: missing {''.join(sorted(set(m.missing_chars)))}")
                if n.text.wrap:
                    est_total_lines += max(1, int(math.ceil(m.width_px / max(usable_w * 1.02, 1.0))))
                else:
                    est_total_lines += 1

            # Respect expectedLines and intentional multi-line wrap=True in static fallback too
            if n.text.expectedLines is not None:
                expected_static = n.text.expectedLines
                if est_total_lines > expected_static:
                    wrap_issues.append(
                        TextWrapIssue(
                            node_id=n.id,
                            text_preview=n.text.plain_text[:24],
                            expected_lines=expected_static,
                            actual_lines=est_total_lines,
                            source="font_metrics",
                        )
                    )
            elif not n.text.wrap:
                # Non-wrapping text shouldn't overflow its box wildly
                pass

    # Live PowerPoint COM telemetry check (ground-truth line count!)
    if com_result is not None and com_result.text_telemetry:
        com_wrap_issues: list[TextWrapIssue] = []
        for t in com_result.text_telemetry:
            node = node_by_id.get(t.name)
            if node and node.text:
                if node.text.expectedLines is not None:
                    expected = node.text.expectedLines
                elif node.text.wrap:
                    # Intentional multi-line wrapped block without an explicit line budget
                    continue
                else:
                    expected = len(node.text.paragraphs)
            else:
                expected = t.paragraph_count
            if t.rendered_line_count > expected:
                com_wrap_issues.append(
                    TextWrapIssue(
                        node_id=t.name,
                        text_preview=t.text.replace("\r", " / ")[:32],
                        expected_lines=expected,
                        actual_lines=t.rendered_line_count,
                        source="powerpoint_com",
                    )
                )
        wrap_issues = com_wrap_issues

    return QualityReport(
        package_valid=pkg_ok,
        package_errors=pkg_errors,
        unique_shape_ids=unique_ids,
        missing_glyph_warnings=missing_glyphs,
        text_wrap_issues=wrap_issues,
        out_of_bounds_nodes=oob_nodes,
        render_backend=render_backend,
        visual_diff=asdict(visual_diff) if visual_diff else None,
        source_text_count=len(source_text_nodes),
        native_text_count=stats.native_text_objects,
        native_shape_count=stats.native_shapes,
        native_vector_icon_count=stats.native_vectors,
        raster_fallback_count=stats.raster_images,
        total_edges=stats.total_edges,
        bound_connectors=stats.bound_connectors,
        semantic_edges=stats.semantic_edges,
        repair_rounds=repair_rounds,
    )

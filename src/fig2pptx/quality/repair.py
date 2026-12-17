"""Closed-loop conversion pipeline with rendering, inspection, and targeted IR auto-repair."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Literal, Optional

from fig2pptx.exporters.pptx import CanvasTransform, ExportStats, export_pptx
from fig2pptx.importers import import_diagram
from fig2pptx.ir.schema import SceneGraph
from fig2pptx.quality.inspector import QualityReport, inspect_conversion
from fig2pptx.quality.visual_diff import VisualDiffReport, compare_rendered_images
from fig2pptx.renderers.browser import (
    find_browser_executable,
    render_html_to_png,
    render_svg_to_png,
)
from fig2pptx.renderers.libreoffice import find_libreoffice, render_pptx_via_libreoffice
from fig2pptx.renderers.powerpoint import (
    ComRenderResult,
    is_powerpoint_available,
    render_pptx_via_powerpoint,
)


@dataclass
class PipelineResult:
    pptx_path: Path
    scene_path: Path
    report_path: Path
    rendered_png: Optional[Path]
    reference_png: Optional[Path]
    diff_png: Optional[Path]
    report: QualityReport
    scene: SceneGraph


def _apply_targeted_repairs(scene: SceneGraph, report: QualityReport) -> int:
    """Repair text wrapping/overflow directly on SceneGraph IR without mutating sourceBBox.

    Returns number of nodes repaired.
    """
    if not report.text_wrap_issues:
        return 0

    node_by_id = {n.id: n for n in scene.nodes}
    repaired = 0
    for issue in report.text_wrap_issues:
        node = node_by_id.get(issue.node_id)
        if node is None or node.text is None:
            continue

        if node.type == "text":
            # Expand standalone textbox width symmetrically around anchor
            x, y, w, h = node.bbox
            extra = max(16.0, w * 0.12)
            align = node.text.paragraphs[0].align if node.text.paragraphs else "center"
            if align == "center":
                node.bbox = (x - extra * 0.5, y, w + extra, h)
            elif align == "right":
                node.bbox = (x - extra, y, w + extra, h)
            else:
                node.bbox = (x, y, w + extra, h)
            node.text.wrap = False
            node.notes.append(f"auto-repair: expanded standalone textbox width by {extra:.1f}px")
            repaired += 1
        else:
            # Shape-attached text: disable wrap, relax insets slightly, and gently scale font if needed
            node.text.wrap = False
            l_ins, t_ins, r_ins, b_ins = node.text.insetPx
            node.text.insetPx = (max(1.0, l_ins * 0.8), t_ins, max(1.0, r_ins * 0.8), b_ins)
            for p in node.text.paragraphs:
                for r in p.runs:
                    r.fontSizePx = max(8.0, round(r.fontSizePx * 0.96, 2))
            node.notes.append("auto-repair: disabled wrap, reduced insets, and scaled font 0.96x")
            repaired += 1

    return repaired


def convert_with_verification(
    input_path: str | Path,
    output_pptx: str | Path,
    slide_mode: Literal["16:9", "match"] = "16:9",
    verify: bool = True,
    max_repair_rounds: int = 3,
    consolidate_icons: bool = True,
    attach_text_to_shapes: bool = True,
    bitmap_mode: Literal["hybrid", "overlay"] = "hybrid",
    page_index: int = 0,
    viewport_width: int = 1600,
    viewport_height: int = 1000,
    artifacts_dir: Optional[str | Path] = None,
) -> PipelineResult:
    """Full end-to-end fig2pptx pipeline: import -> export -> render -> visual diff -> auto-repair."""
    inp = Path(input_path).resolve()
    out_pptx = Path(output_pptx).resolve()
    art_dir = Path(artifacts_dir).resolve() if artifacts_dir else out_pptx.parent
    art_dir.mkdir(parents=True, exist_ok=True)
    stem = out_pptx.stem

    scene = import_diagram(
        inp,
        slide_mode=slide_mode,
        consolidate_icons=consolidate_icons,
        attach_text_to_shapes=attach_text_to_shapes,
        bitmap_mode=bitmap_mode,
        page_index=page_index,
        viewport_width=viewport_width,
        viewport_height=viewport_height,
        assets_dir=art_dir / f"{stem}_assets",
    )

    # Ground-truth reference PNG:
    # - For SVG / HTML: render via local headless Edge/Chrome
    # - For raster bitmaps: use the source image directly!
    ref_png: Optional[Path] = None
    ext = inp.suffix.lower()
    if verify and ext == ".svg" and find_browser_executable() is not None:
        try:
            ref_png = render_svg_to_png(
                inp,
                art_dir / f"{stem}_reference.png",
                width=int(round(scene.canvas.width)),
                height=int(round(scene.canvas.height)),
                background=scene.canvas.background,
            )
        except Exception:
            ref_png = None
    elif verify and ext in {".html", ".htm"} and find_browser_executable() is not None:
        try:
            ref_png = render_html_to_png(
                inp,
                art_dir / f"{stem}_reference.png",
                width=int(round(scene.canvas.width)),
                height=int(round(scene.canvas.height)),
            )
        except Exception:
            ref_png = None
    elif verify and ext in {".png", ".jpg", ".jpeg", ".webp", ".bmp"}:
        ref_png = inp

    use_ppt_com = verify and is_powerpoint_available()
    use_lo = verify and (not use_ppt_com) and (find_libreoffice() is not None)

    rendered_png: Optional[Path] = None
    diff_png: Optional[Path] = None
    best_report: Optional[QualityReport] = None
    rounds_run = 0

    for round_idx in range(max_repair_rounds + 1):
        out_path, stats, xf = export_pptx(scene, out_pptx)

        com_res: Optional[ComRenderResult] = None
        vdiff: Optional[VisualDiffReport] = None
        backend = "static_only"

        if use_ppt_com:
            # Export slide PNG at matching 1920-wide aspect ratio
            ren_w = 1920
            ren_h = int(round(ren_w * (xf.slide_h_emu / xf.slide_w_emu)))
            try:
                com_res = render_pptx_via_powerpoint(
                    out_path,
                    art_dir / f"{stem}_rendered.png",
                    width_px=ren_w,
                    height_px=ren_h,
                    collect_telemetry=True,
                )
                rendered_png = com_res.png_path
                backend = f"powerpoint_com ({com_res.powerpoint_version})"
            except Exception as exc:
                backend = f"powerpoint_com_failed ({exc})"
        elif use_lo:
            try:
                rendered_png = render_pptx_via_libreoffice(out_path, art_dir / f"{stem}_rendered.png")
                backend = "libreoffice_headless"
            except Exception as exc:
                backend = f"libreoffice_failed ({exc})"

        if ref_png is not None and rendered_png is not None and rendered_png.exists():
            diff_target = art_dir / f"{stem}_visual_diff.png"
            vdiff = compare_rendered_images(
                ref_png=ref_png,
                rendered_png=rendered_png,
                scene=scene,
                xf=xf,
                diff_output_png=diff_target,
            )
            diff_png = diff_target

        report = inspect_conversion(
            scene=scene,
            pptx_path=out_path,
            stats=stats,
            com_result=com_res,
            visual_diff=vdiff,
            render_backend=backend,
            repair_rounds=round_idx,
        )
        best_report = report
        rounds_run = round_idx

        if not verify or not report.text_wrap_issues or round_idx >= max_repair_rounds:
            break

        repaired = _apply_targeted_repairs(scene, report)
        if repaired == 0:
            break

    assert best_report is not None
    scene_path = scene.save(art_dir / f"{stem}_scene.json")
    report_path = best_report.save(art_dir / f"{stem}_quality_report.json")

    return PipelineResult(
        pptx_path=out_pptx,
        scene_path=scene_path,
        report_path=report_path,
        rendered_png=rendered_png,
        reference_png=ref_png,
        diff_png=diff_png,
        report=best_report,
        scene=scene,
    )

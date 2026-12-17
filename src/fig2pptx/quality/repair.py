"""Closed-loop conversion pipeline with rendering, validation, visual diff, and targeted IR auto-repair."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Literal, Optional

from fig2pptx.exporters.pptx import export_pptx
from fig2pptx.importers import import_diagram
from fig2pptx.ir.schema import SceneGraph
from fig2pptx.ir.validator import validate_scene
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


def _safe_sidecar_path(candidate: Path, protected_input: Path) -> Path:
    """Prevent sidecar artifacts (scene.json / report.json / PNGs) from overwriting the input file."""
    if candidate.resolve() == protected_input.resolve():
        return candidate.with_name(f"{candidate.stem}_exported{candidate.suffix}")
    return candidate


def _apply_targeted_repairs(scene: SceneGraph, report: QualityReport) -> int:
    """Repair text wrapping/overflow directly on SceneGraph IR without mutating sourceBBox."""
    if not report.text_wrap_issues:
        return 0

    node_by_id = {n.id: n for n in scene.nodes}
    repaired = 0
    for issue in report.text_wrap_issues:
        node = node_by_id.get(issue.node_id)
        if node is None or node.text is None:
            continue

        if node.type == "text":
            x, y, w, h = node.bbox
            extra = max(16.0, w * 0.12)
            align = node.text.paragraphs[0].align if node.text.paragraphs else "center"
            if align == "center":
                node.bbox = (x - extra * 0.5, y, w + extra, h)
            elif align == "right":
                node.bbox = (x - extra, y, w + extra, h)
            else:
                node.bbox = (x, y, w + extra, h)
            if not node.text.wrap:
                node.text.wrap = False
            node.notes.append(f"auto-repair: expanded standalone textbox width by {extra:.1f}px")
            repaired += 1
        else:
            if not node.text.wrap:
                node.text.wrap = False
            l_ins, t_ins, r_ins, b_ins = node.text.insetPx
            node.text.insetPx = (max(1.0, l_ins * 0.8), t_ins, max(1.0, r_ins * 0.8), b_ins)
            for p in node.text.paragraphs:
                for r in p.runs:
                    r.fontSizePx = max(8.0, round(r.fontSizePx * 0.96, 2))
            node.notes.append("auto-repair: reduced insets and scaled font 0.96x")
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
    """Full end-to-end fig2pptx pipeline: import -> validate -> export -> render -> diff -> auto-repair."""
    if max_repair_rounds < 0:
        raise ValueError(f"max_repair_rounds must be >= 0, got {max_repair_rounds}")

    inp = Path(input_path).resolve()
    out_pptx = Path(output_pptx).resolve()
    if out_pptx == inp:
        raise ValueError(f"Output PPTX path '{out_pptx}' would overwrite input file '{inp}'.")

    art_dir = Path(artifacts_dir).resolve() if artifacts_dir else out_pptx.parent
    art_dir.mkdir(parents=True, exist_ok=True)
    stem = out_pptx.stem
    assets_dir = art_dir / f"{stem}_assets"

    scene = import_diagram(
        inp,
        slide_mode=slide_mode,
        consolidate_icons=consolidate_icons,
        attach_text_to_shapes=attach_text_to_shapes,
        bitmap_mode=bitmap_mode,
        page_index=page_index,
        viewport_width=viewport_width,
        viewport_height=viewport_height,
        assets_dir=assets_dir,
    )

    # Enforce Scene Graph structural, editability, and resource-boundary validation
    allowed_roots = [inp.parent, assets_dir]
    val = validate_scene(
        scene,
        base_dir=inp.parent,
        allowed_roots=allowed_roots,
        check_files_exist=True,
    )
    if not val.valid:
        err_msgs = "; ".join(f"[{e.code}] {e.message}" for e in val.errors)
        raise ValueError(f"Scene Graph validation failed: {err_msgs}")

    # Ground-truth reference PNG (offline)
    ref_png: Optional[Path] = None
    ext = inp.suffix.lower()
    if verify and ext == ".svg" and find_browser_executable() is not None:
        try:
            ref_target = _safe_sidecar_path(art_dir / f"{stem}_reference.png", inp)
            ref_png = render_svg_to_png(
                inp,
                ref_target,
                width=int(round(scene.canvas.width)),
                height=int(round(scene.canvas.height)),
                background=scene.canvas.background,
            )
        except Exception:
            ref_png = None
    elif verify and ext in {".html", ".htm"} and find_browser_executable() is not None:
        try:
            ref_target = _safe_sidecar_path(art_dir / f"{stem}_reference.png", inp)
            # Render with the exact same viewport dimensions as DOM extraction so vh/flex layouts match,
            # then crop to (0, 0, canvas.width, canvas.height) so pixel coordinates align with SceneGraph.
            canvas_w = max(1, int(round(scene.canvas.width)))
            canvas_h = max(1, int(round(scene.canvas.height)))
            ref_w = max(int(viewport_width), canvas_w)
            ref_h = max(int(viewport_height), canvas_h)
            ref_png = render_html_to_png(
                inp,
                ref_target,
                width=ref_w,
                height=ref_h,
            )
            if ref_png is not None and (ref_w > canvas_w or ref_h > canvas_h):
                from PIL import Image

                with Image.open(ref_png) as im_ref:
                    crop_w = min(im_ref.width, canvas_w)
                    crop_h = min(im_ref.height, canvas_h)
                    im_ref.crop((0, 0, crop_w, crop_h)).save(ref_png)
        except Exception:
            ref_png = None
    elif verify and ext in {".png", ".jpg", ".jpeg", ".webp", ".bmp"}:
        ref_png = inp

    use_ppt_com = verify and is_powerpoint_available()
    has_lo = verify and (find_libreoffice() is not None)

    rendered_png: Optional[Path] = None
    diff_png: Optional[Path] = None
    best_report: Optional[QualityReport] = None

    for round_idx in range(max_repair_rounds + 1):
        out_path, stats, xf = export_pptx(
            scene,
            out_pptx,
            base_dir=inp.parent,
            allowed_roots=allowed_roots,
        )

        # Reset per-round render artifacts so a failed round never reuses stale screenshots
        round_rendered: Optional[Path] = None
        round_diff: Optional[Path] = None
        com_res: Optional[ComRenderResult] = None
        vdiff: Optional[VisualDiffReport] = None
        backend = "static_only"

        render_target = _safe_sidecar_path(art_dir / f"{stem}_rendered.png", inp)

        if use_ppt_com:
            ren_w = 1920
            ren_h = int(round(ren_w * (xf.slide_h_emu / xf.slide_w_emu)))
            try:
                com_res = render_pptx_via_powerpoint(
                    out_path,
                    render_target,
                    width_px=ren_w,
                    height_px=ren_h,
                    collect_telemetry=True,
                )
                round_rendered = com_res.png_path
                backend = f"powerpoint_com ({com_res.powerpoint_version})"
            except Exception as exc:
                backend = f"powerpoint_com_failed ({exc})"
                # Runtime fallback to LibreOffice if installed
                if has_lo:
                    try:
                        round_rendered = render_pptx_via_libreoffice(out_path, render_target)
                        backend = "libreoffice_headless (fallback)"
                    except Exception as lo_exc:
                        backend = f"powerpoint_com_and_libreoffice_failed ({exc}; {lo_exc})"
        elif has_lo:
            try:
                round_rendered = render_pptx_via_libreoffice(out_path, render_target)
                backend = "libreoffice_headless"
            except Exception as exc:
                backend = f"libreoffice_failed ({exc})"

        if ref_png is not None and round_rendered is not None and round_rendered.exists():
            diff_target = _safe_sidecar_path(art_dir / f"{stem}_visual_diff.png", inp)
            vdiff = compare_rendered_images(
                ref_png=ref_png,
                rendered_png=round_rendered,
                scene=scene,
                xf=xf,
                diff_output_png=diff_target,
            )
            round_diff = diff_target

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
        rendered_png = round_rendered
        diff_png = round_diff

        if not verify or not report.text_wrap_issues or round_idx >= max_repair_rounds:
            break

        repaired = _apply_targeted_repairs(scene, report)
        if repaired == 0:
            break

    assert best_report is not None
    scene_target = _safe_sidecar_path(art_dir / f"{stem}_scene.json", inp)
    report_target = _safe_sidecar_path(art_dir / f"{stem}_quality_report.json", inp)
    scene_path = scene.save(scene_target)
    report_path = best_report.save(report_target)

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

"""Closed-loop conversion pipeline with rendering, validation, visual diff, and targeted IR auto-repair."""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import shutil
from typing import Iterable, Literal, Optional

from fig2pptx.exporters.pptx import export_pptx
from fig2pptx.importers import import_diagram
from fig2pptx.ir.schema import SceneGraph
from fig2pptx.ir.validator import resolve_safe_resource_path, validate_scene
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


def _safe_sidecar_path(candidate: Path, protected_paths: Iterable[Path]) -> Path:
    """Prevent sidecar artifacts (scene.json / report.json / PNGs) from overwriting inputs or referenced assets."""
    protected = {p.resolve() for p in protected_paths}
    cur = candidate
    counter = 1
    while cur.resolve() in protected:
        suffix_tag = "_exported" if counter == 1 else f"_exported_{counter}"
        cur = candidate.with_name(f"{candidate.stem}{suffix_tag}{candidate.suffix}")
        counter += 1
    return cur


def _prepare_portable_scene_for_save(
    scene: SceneGraph,
    scene_target: Path,
    base_dir: Path,
    allowed_roots: list[Path],
    assets_dir: Path,
) -> SceneGraph:
    """Return a deep copy of scene whose imagePaths are self-contained and portable relative to scene_target."""
    saved_scene = scene.model_copy(deep=True)
    art_root = scene_target.parent.resolve()
    copied_map: dict[Path, Path] = {}
    for n in saved_scene.nodes:
        if n.type != "image" or not n.imagePath:
            continue
        rp, err = resolve_safe_resource_path(n.imagePath, base_dir=base_dir, allowed_roots=allowed_roots)
        if err is not None or rp is None or not rp.exists():
            continue
        # If image is already inside the artifacts directory, store a clean relative path
        try:
            rel = rp.relative_to(art_root)
            n.imagePath = rel.as_posix()
            continue
        except ValueError:
            pass
        # Otherwise copy into assets_dir so re-converting the saved _scene.json never escapes allowed_roots
        if rp not in copied_map:
            assets_dir.mkdir(parents=True, exist_ok=True)
            dst = assets_dir / rp.name
            idx = 2
            while dst.exists() and dst.resolve() != rp.resolve():
                dst = assets_dir / f"{rp.stem}_{idx}{rp.suffix}"
                idx += 1
            if dst.resolve() != rp.resolve():
                shutil.copy2(rp, dst)
            copied_map[rp] = dst.resolve()
        n.imagePath = copied_map[rp].relative_to(art_root).as_posix()
    saved_scene.metadata["sourceFile"] = str(scene_target.resolve())
    return saved_scene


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
    slide_mode: Optional[Literal["16:9", "match"]] = None,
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

    # Protect both the primary input file AND all referenced input image assets from sidecar overwrite
    protected_paths: set[Path] = {inp}
    for n in scene.nodes:
        if n.type == "image" and n.imagePath:
            rp, err = resolve_safe_resource_path(
                n.imagePath, base_dir=inp.parent, allowed_roots=allowed_roots
            )
            if err is None and rp is not None:
                protected_paths.add(rp)

    # Ground-truth reference PNG (offline)
    ref_png: Optional[Path] = None
    ext = inp.suffix.lower()
    if verify and ext == ".svg" and find_browser_executable() is not None:
        try:
            ref_target = _safe_sidecar_path(art_dir / f"{stem}_reference.png", protected_paths)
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
            # Render ONLY at the exact DOM extraction viewport so vh/media-query/flex layouts never reflow.
            # If the page overflows the viewport, skip mismatched reference diff rather than reflowing.
            canvas_w = max(1, int(round(scene.canvas.width)))
            canvas_h = max(1, int(round(scene.canvas.height)))
            if canvas_w <= int(viewport_width) and canvas_h <= int(viewport_height):
                ref_target = _safe_sidecar_path(art_dir / f"{stem}_reference.png", protected_paths)
                ref_png = render_html_to_png(
                    inp,
                    ref_target,
                    width=int(viewport_width),
                    height=int(viewport_height),
                )
                if ref_png is not None and (int(viewport_width) > canvas_w or int(viewport_height) > canvas_h):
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

        render_target = _safe_sidecar_path(art_dir / f"{stem}_rendered.png", protected_paths)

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
            diff_target = _safe_sidecar_path(art_dir / f"{stem}_visual_diff.png", protected_paths)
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
    scene_target = _safe_sidecar_path(art_dir / f"{stem}_scene.json", protected_paths)
    report_target = _safe_sidecar_path(art_dir / f"{stem}_quality_report.json", protected_paths)
    portable_scene = _prepare_portable_scene_for_save(
        scene,
        scene_target=scene_target,
        base_dir=inp.parent,
        allowed_roots=allowed_roots,
        assets_dir=assets_dir,
    )
    scene_path = portable_scene.save(scene_target)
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

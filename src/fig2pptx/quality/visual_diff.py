"""Region-aware visual diffing between reference SVG render and PowerPoint render."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

import numpy as np
from PIL import Image

from fig2pptx.exporters.pptx import CanvasTransform
from fig2pptx.ir.schema import SceneGraph


@dataclass
class NodeDiffScore:
    node_id: str
    role: str
    mae_0_255: float
    fg_mismatch_ratio: float


@dataclass
class VisualDiffReport:
    global_mae: float
    foreground_mae: float
    foreground_similarity: float  # 0.0 - 1.0 (higher is better)
    pixel_match_rate: float       # fraction of pixels within tolerance
    worst_nodes: list[NodeDiffScore] = field(default_factory=list)
    diff_image_path: Optional[str] = None


def _hex_to_rgb(color: str) -> tuple[int, int, int]:
    h = color.lstrip("#")
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def place_reference_on_slide_canvas(
    ref_png: str | Path,
    slide_w_px: int,
    slide_h_px: int,
    scene: SceneGraph,
    xf: CanvasTransform,
) -> Image.Image:
    """Place the raw canvas reference PNG onto the exact slide coordinate frame used by PPTX."""
    bg_rgb = _hex_to_rgb(scene.canvas.background)
    canvas_im = Image.new("RGB", (slide_w_px, slide_h_px), bg_rgb)

    px_per_emu_x = slide_w_px / xf.slide_w_emu
    px_per_emu_y = slide_h_px / xf.slide_h_emu

    dst_x = int(round(xf.offset_x_emu * px_per_emu_x))
    dst_y = int(round(xf.offset_y_emu * px_per_emu_y))
    dst_w = max(1, int(round(scene.canvas.width * xf.scale_px_to_emu * px_per_emu_x)))
    dst_h = max(1, int(round(scene.canvas.height * xf.scale_px_to_emu * px_per_emu_y)))

    with Image.open(ref_png) as src:
        # Composite transparent RGBA/LA/P PNGs onto the scene background before RGB conversion
        if src.mode in ("RGBA", "LA") or (src.mode == "P" and "transparency" in src.info):
            rgba = src.convert("RGBA")
            bg_layer = Image.new("RGBA", rgba.size, (*bg_rgb, 255))
            composited = Image.alpha_composite(bg_layer, rgba).convert("RGB")
        else:
            composited = src.convert("RGB")
        resized = composited.resize((dst_w, dst_h), Image.Resampling.LANCZOS)
        canvas_im.paste(resized, (dst_x, dst_y))
    return canvas_im


def compare_rendered_images(
    ref_png: str | Path,
    rendered_png: str | Path,
    scene: SceneGraph,
    xf: CanvasTransform,
    diff_output_png: Optional[str | Path] = None,
    pixel_tol: float = 18.0,
) -> VisualDiffReport:
    """Compare reference SVG render against PowerPoint rendered PNG (both slide-aligned)."""
    with Image.open(rendered_png) as ren_src:
        ren_im = ren_src.convert("RGB")
        sw, sh = ren_im.size

    ref_im = place_reference_on_slide_canvas(ref_png, sw, sh, scene, xf)

    ref_arr = np.asarray(ref_im, dtype=np.float32)
    ren_arr = np.asarray(ren_im, dtype=np.float32)

    abs_diff = np.abs(ref_arr - ren_arr)
    pixel_err = np.mean(abs_diff, axis=2)  # H x W in [0, 255]

    global_mae = float(np.mean(pixel_err))
    pixel_match_rate = float(np.mean(pixel_err <= pixel_tol))

    bg = np.array(_hex_to_rgb(scene.canvas.background), dtype=np.float32)
    fg_mask = (np.max(np.abs(ref_arr - bg), axis=2) > 12.0) | (
        np.max(np.abs(ren_arr - bg), axis=2) > 12.0
    )
    if np.any(fg_mask):
        fg_mae = float(np.mean(pixel_err[fg_mask]))
        # Normalized foreground similarity using 1 - MAE/255 blended with match rate
        fg_match = float(np.mean(pixel_err[fg_mask] <= pixel_tol))
        fg_sim = max(0.0, min(1.0, 0.5 * (1.0 - fg_mae / 255.0) + 0.5 * fg_match))
    else:
        fg_mae = global_mae
        fg_sim = 1.0 - global_mae / 255.0

    # Per-node region error audit
    px_per_emu_x = sw / xf.slide_w_emu
    px_per_emu_y = sh / xf.slide_h_emu

    node_scores: list[NodeDiffScore] = []
    for n in scene.nodes:
        if n.role == "background":
            continue
        nx, ny, nw, nh = n.bbox
        x0 = max(0, min(sw - 1, int(round(xf.x(nx) * px_per_emu_x))))
        y0 = max(0, min(sh - 1, int(round(xf.y(ny) * px_per_emu_y))))
        x1 = max(x0 + 1, min(sw, int(round(xf.x(nx + nw) * px_per_emu_x))))
        y1 = max(y0 + 1, min(sh, int(round(xf.y(ny + nh) * px_per_emu_y))))

        region_err = pixel_err[y0:y1, x0:x1]
        if region_err.size == 0:
            continue
        rmae = float(np.mean(region_err))
        rmismatch = float(np.mean(region_err > pixel_tol))
        node_scores.append(
            NodeDiffScore(
                node_id=n.id,
                role=n.role,
                mae_0_255=round(rmae, 2),
                fg_mismatch_ratio=round(rmismatch, 4),
            )
        )

    node_scores.sort(key=lambda s: s.mae_0_255, reverse=True)

    diff_path_str: Optional[str] = None
    if diff_output_png is not None:
        # Build amplified red heatmap overlaid on dimmed rendered image
        amp = np.clip(pixel_err * 3.0, 0, 255).astype(np.uint8)
        heat = np.zeros_like(ren_arr, dtype=np.uint8)
        heat[:, :, 0] = np.clip(ren_arr[:, :, 0] * 0.35 + amp, 0, 255).astype(np.uint8)
        heat[:, :, 1] = np.clip(ren_arr[:, :, 1] * 0.35, 0, 255).astype(np.uint8)
        heat[:, :, 2] = np.clip(ren_arr[:, :, 2] * 0.35, 0, 255).astype(np.uint8)
        heat_im = Image.fromarray(heat, mode="RGB")

        # Save 3-column comparison strip scaled down slightly if huge
        panel_w = min(sw, 960)
        panel_h = int(round(sh * (panel_w / sw)))
        strip = Image.new("RGB", (panel_w * 3, panel_h), (240, 240, 240))
        strip.paste(ref_im.resize((panel_w, panel_h), Image.Resampling.LANCZOS), (0, 0))
        strip.paste(ren_im.resize((panel_w, panel_h), Image.Resampling.LANCZOS), (panel_w, 0))
        strip.paste(heat_im.resize((panel_w, panel_h), Image.Resampling.LANCZOS), (panel_w * 2, 0))

        dp = Path(diff_output_png)
        dp.parent.mkdir(parents=True, exist_ok=True)
        strip.save(dp)
        diff_path_str = str(dp)

    return VisualDiffReport(
        global_mae=round(global_mae, 2),
        foreground_mae=round(fg_mae, 2),
        foreground_similarity=round(fg_sim, 4),
        pixel_match_rate=round(pixel_match_rate, 4),
        worst_nodes=node_scores[:10],
        diff_image_path=diff_path_str,
    )

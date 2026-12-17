"""Hybrid bitmap (PNG/JPG) -> SceneGraph IR importer.

Runs 100% locally and offline using RapidOCR (ONNX) + OpenCV:
1. Local OCR text detection with tight ink color, font size, and bold estimation
2. Surgical ink-only text erasure (exact background fill or TELEA inpainting) -> zero text ghosting
3. Optional (`mode="hybrid"`) native rounded-rectangle card & banner promotion:
   - Detects solid banners & outlined pastel cards
   - Samples exact fill color, border stroke color/width, and corner radius
   - Extracts localized icons inside cards into clean RGBA transparent PNGs
   - Erases promoted cards from the residual background layer cleanly
4. Groups multi-line OCR text and attaches labels to promoted native cards (with asymmetric insets
   for icon-shifted cards) or emits crisp standalone native textboxes
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal, Optional

import numpy as np
from PIL import Image

from fig2pptx.ir.schema import (
    CanvasSpec,
    FillStyle,
    SceneGraph,
    SceneNode,
    SourceMeta,
    StrokeStyle,
    TextBlock,
    TextParagraph,
    TextRun,
)
from fig2pptx.layout.fonts import FontResolver, default_font_resolver
from fig2pptx.layout.text_metrics import measure_paragraph_px, measure_text_px


def _require_bitmap_deps():
    try:
        import cv2  # type: ignore[import-not-found]
        from rapidocr_onnxruntime import RapidOCR  # type: ignore[import-not-found]
    except ImportError as exc:
        raise RuntimeError(
            "Bitmap import requires `rapidocr-onnxruntime` and `opencv-python-headless`. "
            "Install them via: pip install 'fig2pptx[bitmap]'"
        ) from exc
    return cv2, RapidOCR


_RAPID_OCR_INSTANCE = None


def _get_ocr_engine():
    global _RAPID_OCR_INSTANCE
    if _RAPID_OCR_INSTANCE is None:
        _, RapidOCR = _require_bitmap_deps()
        _RAPID_OCR_INSTANCE = RapidOCR()
    return _RAPID_OCR_INSTANCE


def _rgb_to_hex(rgb: np.ndarray | tuple[float, float, float]) -> str:
    r, g, b = (int(max(0, min(255, round(float(c))))) for c in rgb[:3])
    return f"#{r:02X}{g:02X}{b:02X}"


def _color_dist(a: np.ndarray, b: np.ndarray) -> np.ndarray:
    diff = a.astype(np.float32) - b.astype(np.float32)
    return np.sqrt(np.sum(diff * diff, axis=-1))


def _estimate_canvas_bg(rgb: np.ndarray) -> np.ndarray:
    h, w, _ = rgb.shape
    pad = max(4, min(12, h // 40, w // 40))
    border = np.concatenate(
        [
            rgb[:pad, :, :].reshape(-1, 3),
            rgb[h - pad :, :, :].reshape(-1, 3),
            rgb[:, :pad, :].reshape(-1, 3),
            rgb[:, w - pad :, :].reshape(-1, 3),
        ],
        axis=0,
    )
    return np.median(border, axis=0).astype(np.float32)


def _sample_ring_bg(rgb: np.ndarray, x0: int, y0: int, x1: int, y1: int, ring: int = 3) -> tuple[np.ndarray, float]:
    h, w, _ = rgb.shape
    ox0 = max(0, x0 - ring)
    oy0 = max(0, y0 - ring)
    ox1 = min(w, x1 + ring)
    oy1 = min(h, y1 + ring)

    samples: list[np.ndarray] = []
    if oy0 < y0:
        samples.append(rgb[oy0:y0, ox0:ox1].reshape(-1, 3))
    if y1 < oy1:
        samples.append(rgb[y1:oy1, ox0:ox1].reshape(-1, 3))
    if ox0 < x0:
        samples.append(rgb[y0:y1, ox0:x0].reshape(-1, 3))
    if x1 < ox1:
        samples.append(rgb[y0:y1, x1:ox1].reshape(-1, 3))

    if not samples:
        patch = rgb[max(0, y0) : min(h, y1), max(0, x0) : min(w, x1)].reshape(-1, 3)
        if patch.size == 0:
            return np.array([255.0, 255.0, 255.0], dtype=np.float32), 0.0
        return np.median(patch, axis=0).astype(np.float32), float(np.std(patch))

    ring_px = np.concatenate(samples, axis=0).astype(np.float32)
    med = np.median(ring_px, axis=0)
    # Trim outlier border strokes (> 35 RGB units from median) before computing uniform-ness
    d = _color_dist(ring_px, med)
    inliers = ring_px[d <= 35.0]
    if len(inliers) >= max(8, len(ring_px) // 3):
        med = np.median(inliers, axis=0)
        std = float(np.mean(np.std(inliers, axis=0)))
    else:
        std = float(np.mean(np.std(ring_px, axis=0)))
    return med, std


@dataclass
class _OcrDetection:
    idx: int
    text: str
    confidence: float
    box: tuple[int, int, int, int]       # OCR (x0, y0, x1, y1)
    ink_box: tuple[float, float, float, float]  # Tight ink (x, y, w, h)
    fg_rgb: np.ndarray
    bg_rgb: np.ndarray
    bg_std: float
    font_size_px: float
    bold: bool
    ink_mask_local: np.ndarray           # bool mask in OCR box coords


@dataclass
class _DetectedCard:
    id: str
    bbox: tuple[float, float, float, float]  # x, y, w, h
    corner_radius_px: float
    fill_rgb: np.ndarray
    stroke_rgb: Optional[np.ndarray]
    stroke_width_px: float
    outer_bg_rgb: np.ndarray
    is_dashed: bool = False
    icon_bbox: Optional[tuple[int, int, int, int]] = None  # x0, y0, x1, y1
    icon_png_path: Optional[str] = None
    z: int = 10


def _sample_outer_ring_bg(
    rgb: np.ndarray, x0: int, y0: int, x1: int, y1: int, gap: int = 4, thickness: int = 5
) -> tuple[np.ndarray, float]:
    """Sample background strictly outside a box, skipping `gap` pixels of border fringe."""
    h, w, _ = rgb.shape
    samples: list[np.ndarray] = []

    top_y0, top_y1 = max(0, y0 - gap - thickness), max(0, y0 - gap)
    bot_y0, bot_y1 = min(h, y1 + gap), min(h, y1 + gap + thickness)
    lft_x0, lft_x1 = max(0, x0 - gap - thickness), max(0, x0 - gap)
    rgt_x0, rgt_x1 = min(w, x1 + gap), min(w, x1 + gap + thickness)

    sx0, sx1 = max(0, x0), min(w, x1)
    sy0, sy1 = max(0, y0), min(h, y1)

    if top_y1 > top_y0 and sx1 > sx0:
        samples.append(rgb[top_y0:top_y1, sx0:sx1].reshape(-1, 3))
    if bot_y1 > bot_y0 and sx1 > sx0:
        samples.append(rgb[bot_y0:bot_y1, sx0:sx1].reshape(-1, 3))
    if lft_x1 > lft_x0 and sy1 > sy0:
        samples.append(rgb[sy0:sy1, lft_x0:lft_x1].reshape(-1, 3))
    if rgt_x1 > rgt_x0 and sy1 > sy0:
        samples.append(rgb[sy0:sy1, rgt_x0:rgt_x1].reshape(-1, 3))

    if not samples:
        return _sample_ring_bg(rgb, x0, y0, x1, y1, ring=3)

    ring_px = np.concatenate(samples, axis=0).astype(np.float32)
    med = np.median(ring_px, axis=0)
    d = _color_dist(ring_px, med)
    inliers = ring_px[d <= 30.0]
    if len(inliers) >= max(8, len(ring_px) // 3):
        med = np.median(inliers, axis=0)
        std = float(np.mean(np.std(inliers, axis=0)))
    else:
        std = float(np.mean(np.std(ring_px, axis=0)))
    return med, std


def _split_fg_bg_inside_box(patch: np.ndarray) -> tuple[np.ndarray, np.ndarray, np.ndarray, float]:
    """Robustly separate text ink vs local background INSIDE an OCR box.

    Handles both dark-text-on-light-card AND white-text-on-tight-dark-pill
    without being misled by the outer panel color outside the pill.
    Returns (bg_rgb, fg_rgb, ink_mask, bg_std).
    """
    cv2, _ = _require_bitmap_deps()
    ph, pw, _ = patch.shape
    gray = cv2.cvtColor(patch, cv2.COLOR_RGB2GRAY)

    # Check if luminance contrast is strong; otherwise project onto max-variance RGB channel
    luma_spread = float(np.percentile(gray, 95) - np.percentile(gray, 5))
    if luma_spread >= 24.0:
        scalar = gray
    else:
        ch_spreads = [float(np.percentile(patch[:, :, c], 95) - np.percentile(patch[:, :, c], 5)) for c in range(3)]
        scalar = patch[:, :, int(np.argmax(ch_spreads))]

    _, otsu_bin = cv2.threshold(scalar, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)
    hi_mask = otsu_bin > 0
    lo_mask = ~hi_mask

    hi_count = int(np.sum(hi_mask))
    lo_count = int(np.sum(lo_mask))
    if hi_count == 0 or lo_count == 0:
        med = np.median(patch.reshape(-1, 3), axis=0).astype(np.float32)
        return med, med, np.zeros((ph, pw), dtype=bool), 0.0

    # Background is the majority cluster inside a text box (glyphs occupy ~12-42% of area).
    # Break ties using the 1px inner border of the OCR box.
    border_hi = (
        int(np.sum(hi_mask[0, :]))
        + int(np.sum(hi_mask[-1, :]))
        + int(np.sum(hi_mask[:, 0]))
        + int(np.sum(hi_mask[:, -1]))
    )
    border_total = 2 * (pw + ph)
    hi_is_bg = (hi_count >= lo_count) if abs(hi_count - lo_count) > 0.12 * (pw * ph) else (border_hi >= border_total / 2)

    bg_mask = hi_mask if hi_is_bg else lo_mask
    # Erode bg_mask by 1px so anti-aliased glyph halos don't inflate bg_std
    eroded_bg = cv2.erode(bg_mask.astype(np.uint8) * 255, np.ones((3, 3), np.uint8), iterations=1) > 0
    bg_sample_mask = eroded_bg if int(np.sum(eroded_bg)) >= 12 else bg_mask
    bg_px = patch[bg_sample_mask].astype(np.float32)
    bg_rgb = np.median(bg_px, axis=0).astype(np.float32)
    bg_std = float(np.mean(np.std(bg_px, axis=0))) if len(bg_px) > 4 else 0.0

    dist = _color_dist(patch, bg_rgb)
    max_d = float(np.max(dist))
    if max_d < 20.0:
        return bg_rgb, bg_rgb, np.zeros((ph, pw), dtype=bool), bg_std

    thresh = max(24.0, min(62.0, 0.34 * max_d))
    ink_mask = dist >= thresh
    if int(np.sum(ink_mask)) < 4:
        return bg_rgb, bg_rgb, np.zeros((ph, pw), dtype=bool), bg_std

    ink_dists = dist[ink_mask]
    hi_cut = float(np.percentile(ink_dists, 68))
    strong_px = patch[dist >= max(thresh, hi_cut)]
    fg_rgb = np.median(strong_px, axis=0).astype(np.float32) if len(strong_px) else np.array([17.0, 17.0, 17.0])
    return bg_rgb, fg_rgb, ink_mask, bg_std


def _detect_ocr_and_erase_text(
    rgb: np.ndarray,
    min_conf: float,
    font_resolver: FontResolver,
) -> tuple[list[_OcrDetection], np.ndarray]:
    """Run local RapidOCR, measure exact ink/color/font metrics, and surgically erase text."""
    cv2, _ = _require_bitmap_deps()
    ocr = _get_ocr_engine()

    bgr = cv2.cvtColor(rgb, cv2.COLOR_RGB2BGR)
    results, _ = ocr(bgr)
    h, w, _ = rgb.shape

    clean_rgb = rgb.copy()
    inpaint_mask = np.zeros((h, w), dtype=np.uint8)
    detections: list[_OcrDetection] = []

    if not results:
        return detections, clean_rgb

    kernel3 = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3))
    kernel5 = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (5, 5))

    for idx, item in enumerate(results):
        quad, text, conf = item[0], str(item[1]).strip(), float(item[2])
        if not text or conf < min_conf:
            continue

        pts = np.array(quad, dtype=np.float32)
        raw_x0 = int(math.floor(float(np.min(pts[:, 0]))))
        raw_y0 = int(math.floor(float(np.min(pts[:, 1]))))
        raw_x1 = int(math.ceil(float(np.max(pts[:, 0]))))
        raw_y1 = int(math.ceil(float(np.max(pts[:, 1]))))
        ocr_h = max(4, raw_y1 - raw_y0)

        pad_x = max(5, ocr_h // 4)
        pad_y = max(4, ocr_h // 5)
        x0 = max(0, raw_x0 - pad_x)
        y0 = max(0, raw_y0 - pad_y)
        x1 = min(w, raw_x1 + pad_x)
        y1 = min(h, raw_y1 + pad_y)
        if x1 - x0 < 3 or y1 - y0 < 5:
            continue

        patch = rgb[y0:y1, x0:x1]
        bg_rgb, fg_rgb, ink_mask, bg_std = _split_fg_bg_inside_box(patch)
        # Keep only ink components that intersect the inner OCR box (avoids erasing neighboring card borders)
        core = np.zeros_like(ink_mask, dtype=bool)
        cy0, cy1 = max(0, raw_y0 - y0), min(y1 - y0, raw_y1 - y0)
        cx0, cx1 = max(0, raw_x0 - x0), min(x1 - x0, raw_x1 - x0)
        core[cy0:cy1, cx0:cx1] = True
        n_cc, cc_labels = cv2.connectedComponents(ink_mask.astype(np.uint8), connectivity=8)
        if n_cc > 1:
            valid_lbls = np.unique(cc_labels[ink_mask & core])
            ink_mask = np.isin(cc_labels, valid_lbls) & (cc_labels > 0)
        if int(np.sum(ink_mask)) < 4:
            continue

        # Tight ink bounds
        ys, xs = np.where(ink_mask)
        ix0 = float(x0 + int(np.min(xs)))
        iy0 = float(y0 + int(np.min(ys)))
        ix1 = float(x0 + int(np.max(xs)) + 1)
        iy1 = float(y0 + int(np.max(ys)) + 1)
        ink_w = max(2.0, ix1 - ix0)
        ink_h = max(4.0, iy1 - iy0)

        # Infer bold from ink fill density inside tight ink bbox
        tight_mask = ink_mask[int(np.min(ys)) : int(np.max(ys)) + 1, int(np.min(xs)) : int(np.max(xs)) + 1]
        ink_density = float(np.mean(tight_mask))
        bold = ink_density >= 0.24 or ink_h >= 24.0

        # Estimate fontSizePx combining tight vertical ink span + fontTools nominal width
        has_cjk = any(0x4E00 <= ord(ch) <= 0x9FFF for ch in text)
        est_h = min(ink_h / (0.88 if has_cjk else 0.74), ocr_h * 0.90)

        ref_w_100 = measure_text_px(
            text,
            font_size_px=100.0,
            font_east_asia="Microsoft YaHei",
            font_latin="Microsoft YaHei",
            bold=bold,
            resolver=font_resolver,
        ).width_px
        if ref_w_100 > 1.0 and len(text) >= 2:
            est_w = 100.0 * (ink_w / ref_w_100)
            if 0.65 * est_h <= est_w <= 1.18 * est_h:
                font_px = 0.35 * est_h + 0.65 * est_w
            else:
                font_px = min(est_h, est_w * 1.04)
        else:
            font_px = est_h

        font_px = max(9.0, min(72.0, round(font_px, 1)))

        detections.append(
            _OcrDetection(
                idx=idx,
                text=text,
                confidence=conf,
                box=(x0, y0, x1, y1),
                ink_box=(ix0, iy0, ink_w, ink_h),
                fg_rgb=fg_rgb,
                bg_rgb=bg_rgb,
                bg_std=bg_std,
                font_size_px=font_px,
                bold=bold,
                ink_mask_local=ink_mask,
            )
        )

        # Erase text cleanly: use slightly dilated ink mask so anti-aliased fringes vanish
        # without bleeding into adjacent card borders or icons
        dil_k = kernel5 if ink_h >= 22 else kernel3
        dil_local = cv2.dilate(ink_mask.astype(np.uint8) * 255, dil_k, iterations=1) > 0

        if bg_std < 18.0:
            sub = clean_rgb[y0:y1, x0:x1]
            sub[dil_local] = np.clip(np.round(bg_rgb), 0, 255).astype(np.uint8)
        else:
            inpaint_mask[y0:y1, x0:x1] = np.maximum(
                inpaint_mask[y0:y1, x0:x1], dil_local.astype(np.uint8) * 255
            )

    if np.any(inpaint_mask > 0):
        clean_bgr = cv2.cvtColor(clean_rgb, cv2.COLOR_RGB2BGR)
        inpainted = cv2.inpaint(clean_bgr, inpaint_mask, 3, cv2.INPAINT_TELEA)
        clean_rgb = cv2.cvtColor(inpainted, cv2.COLOR_BGR2RGB)

    return detections, clean_rgb


def _iou(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    ax1, ay1, aw, ah = a
    bx1, by1, bw, bh = b
    ax2, ay2 = ax1 + aw, ay1 + ah
    bx2, by2 = bx1 + bw, by1 + bh
    ix1, iy1 = max(ax1, bx1), max(ay1, by1)
    ix2, iy2 = min(ax2, bx2), min(ay2, by2)
    iw, ih = max(0.0, ix2 - ix1), max(0.0, iy2 - iy1)
    inter = iw * ih
    union = aw * ah + bw * bh - inter
    return inter / union if union > 0 else 0.0


def _estimate_corner_radius(mask_or_diff: np.ndarray, w: int, h: int) -> float:
    """Estimate rounded corner radius by stepping diagonally from the 4 corners inward."""
    max_r = min(w, h) // 3
    if max_r < 2:
        return 0.0
    dists: list[float] = []
    corners = [(0, 0, 1, 1), (w - 1, 0, -1, 1), (0, h - 1, 1, -1), (w - 1, h - 1, -1, -1)]
    for sx, sy, dx, dy in corners:
        step = 0
        while step < max_r:
            cx, cy = sx + dx * step, sy + dy * step
            if mask_or_diff[cy, cx]:
                break
            step += 1
        # Diagonal distance from corner to circle arc is r * (sqrt(2) - 1) ≈ 0.4142 * r
        dists.append(step / 0.4142 if step > 0 else 0.0)
    r_est = float(np.median(dists))
    return round(max(0.0, min(r_est, min(w, h) * 0.42)), 1)


def _extract_transparent_icon(
    clean_rgb: np.ndarray,
    icon_box: tuple[int, int, int, int],
    card_fill_rgb: np.ndarray,
    out_png: Path,
) -> Path:
    """Crop an icon inside a card and produce a clean RGBA transparent PNG."""
    x0, y0, x1, y1 = icon_box
    patch = clean_rgb[y0:y1, x0:x1].astype(np.float32)
    dist = _color_dist(patch, card_fill_rgb)

    # Smooth alpha ramp from background fill color
    alpha = np.clip((dist - 12.0) / 30.0, 0.0, 1.0)
    # Decontaminate edge pixels mixed with card_fill_rgb so recoloring card doesn't leave pastel halo
    decontam = patch.copy()
    semi = (alpha > 0.05) & (alpha < 0.95)
    if np.any(semi):
        a3 = alpha[semi][:, None]
        fg_est = (patch[semi] - (1.0 - a3) * card_fill_rgb[None, :]) / np.maximum(a3, 0.15)
        decontam[semi] = np.clip(fg_est, 0.0, 255.0)

    rgba = np.zeros((patch.shape[0], patch.shape[1], 4), dtype=np.uint8)
    rgba[:, :, :3] = np.clip(np.round(decontam), 0, 255).astype(np.uint8)
    rgba[:, :, 3] = np.clip(np.round(alpha * 255.0), 0, 255).astype(np.uint8)

    out_png.parent.mkdir(parents=True, exist_ok=True)
    Image.fromarray(rgba, mode="RGBA").save(out_png)
    return out_png


def _detect_native_cards(
    clean_rgb: np.ndarray,
    canvas_bg: np.ndarray,
    detections: list[_OcrDetection],
    assets_dir: Path,
) -> tuple[list[_DetectedCard], np.ndarray]:
    """Detect rectangular/rounded cards & solid banners on the text-erased canvas,
    extract localized icons as transparent PNGs, and erase promoted cards from residual background."""
    cv2, _ = _require_bitmap_deps()
    h, w, _ = clean_rgb.shape

    candidates: list[tuple[int, int, int, int, float]] = []  # (x, y, bw, bh, score)

    # 1. Edge-based contours (catches outlined pastel cards)
    gray = cv2.cvtColor(clean_rgb, cv2.COLOR_RGB2GRAY)
    # Combine gray edges + per-channel max gradient so pastel borders (yellow/green on white) show strongly
    b_ch, g_ch, r_ch = cv2.split(clean_rgb)
    edges = np.maximum.reduce(
        [
            cv2.Canny(gray, 25, 80),
            cv2.Canny(r_ch, 20, 65),
            cv2.Canny(g_ch, 20, 65),
            cv2.Canny(b_ch, 20, 65),
        ]
    )
    # Close tiny gaps (e.g., 1-2px or dashed borders)
    edges_closed = cv2.morphologyEx(edges, cv2.MORPH_CLOSE, cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5)))
    contours_e, _ = cv2.findContours(edges_closed, cv2.RETR_TREE, cv2.CHAIN_APPROX_SIMPLE)

    # 2. Saturated/dark filled regions (catches solid banners like dark blue/green/gold headers)
    bg_dist = _color_dist(clean_rgb, canvas_bg)
    solid_mask = (bg_dist > 42.0).astype(np.uint8) * 255
    solid_mask = cv2.morphologyEx(solid_mask, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_RECT, (3, 3)))
    contours_s, _ = cv2.findContours(solid_mask, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    for cnt in list(contours_e) + list(contours_s):
        area = cv2.contourArea(cnt)
        if area < 1500:
            continue
        x, y, bw, bh = cv2.boundingRect(cnt)
        if bw < 60 or bh < 26:
            continue
        # Skip huge outer panels/containers (>60% width or >32% height) so arrows & nested layouts stay intact
        if bw > w * 0.58 or bh > h * 0.28:
            continue
        # Skip extreme thin slivers (lines/arrows)
        if bw / max(bh, 1) > 16.0 or bh / max(bw, 1) > 4.0:
            continue

        rect_area = float(bw * bh)
        fill_ratio = area / rect_area
        if fill_ratio < 0.85:
            continue

        peri = cv2.arcLength(cnt, True)
        expected_peri = 2.0 * (bw + bh)
        if abs(peri - expected_peri) / expected_peri > 0.16:
            continue

        candidates.append((x, y, bw, bh, fill_ratio))

    # Deduplicate overlapping contours (keep outer/larger box when IoU > 0.78)
    candidates.sort(key=lambda c: c[2] * c[3], reverse=True)
    kept_boxes: list[tuple[int, int, int, int]] = []
    for x, y, bw, bh, _ in candidates:
        b = (float(x), float(y), float(bw), float(bh))
        if any(_iou(b, (float(kx), float(ky), float(kw), float(kh))) > 0.78 for kx, ky, kw, kh in kept_boxes):
            continue
        kept_boxes.append((x, y, bw, bh))

    # Remove boxes that fully enclose another kept box (keep leaf cards, leave outer container panels on residual)
    leaf_boxes: list[tuple[int, int, int, int]] = []
    for i, (x, y, bw, bh) in enumerate(kept_boxes):
        encloses_other = False
        for j, (ox, oy, obw, obh) in enumerate(kept_boxes):
            if i == j:
                continue
            if ox >= x - 2 and oy >= y - 2 and ox + obw <= x + bw + 2 and oy + obh <= y + bh + 2:
                if obw * obh < 0.75 * bw * bh:
                    encloses_other = True
                    break
        if not encloses_other:
            leaf_boxes.append((x, y, bw, bh))

    cards: list[_DetectedCard] = []
    residual_rgb = clean_rgb.copy()

    for idx, (x, y, bw, bh) in enumerate(leaf_boxes):
        # Require at least one OCR detection centered inside this card (prevents promoting random non-card graphics/cylinders)
        has_text_inside = any(
            x <= (d.ink_box[0] + d.ink_box[2] * 0.5) <= x + bw
            and y <= (d.ink_box[1] + d.ink_box[3] * 0.5) <= y + bh
            for d in detections
        )
        if not has_text_inside:
            continue

        # Sample outer surrounding background skipping immediate border fringe (4..9px out)
        outer_bg, _ = _sample_outer_ring_bg(clean_rgb, x, y, x + bw, y + bh, gap=4, thickness=5)

        # Sample interior fill color (inset 6px)
        ins = min(6, bw // 6, bh // 6)
        interior = clean_rgb[y + ins : y + bh - ins, x + ins : x + bw - ins]
        if interior.size == 0:
            continue
        fill_rgb = np.median(interior.reshape(-1, 3), axis=0).astype(np.float32)

        # Check interior purity vs localized icon
        int_dist = _color_dist(interior, fill_rgb)
        non_fill = int_dist > 26.0
        non_fill_ratio = float(np.mean(non_fill))

        # If > 38% of interior is complex non-uniform graphic, skip promoting this card
        if non_fill_ratio > 0.38:
            continue

        icon_bbox_global: Optional[tuple[int, int, int, int]] = None
        icon_png_str: Optional[str] = None
        if non_fill_ratio > 0.006:
            # Find connected non-fill components inside interior
            n_labels, labels, stats_cc, _ = cv2.connectedComponentsWithStats(
                (non_fill.astype(np.uint8) * 255), connectivity=8
            )
            # Keep meaningful components (area >= 12px)
            good_ys, good_xs = [], []
            for lbl in range(1, n_labels):
                if stats_cc[lbl, cv2.CC_STAT_AREA] >= 10:
                    ys_l, xs_l = np.where(labels == lbl)
                    good_ys.append(ys_l)
                    good_xs.append(xs_l)
            if good_xs:
                all_x = np.concatenate(good_xs)
                all_y = np.concatenate(good_ys)
                ix0_l, ix1_l = int(np.min(all_x)), int(np.max(all_x)) + 1
                iy0_l, iy1_l = int(np.min(all_y)), int(np.max(all_y)) + 1
                icon_w = ix1_l - ix0_l
                icon_h = iy1_l - iy0_l
                # Ensure it's a localized icon (not spanning >62% of BOTH width and height)
                if icon_w > interior.shape[1] * 0.62 and icon_h > interior.shape[0] * 0.62:
                    continue
                # Pad 2px within interior
                gx0 = max(x + ins, x + ins + ix0_l - 2)
                gy0 = max(y + ins, y + ins + iy0_l - 2)
                gx1 = min(x + bw - ins, x + ins + ix1_l + 2)
                gy1 = min(y + bh - ins, y + ins + iy1_l + 2)
                icon_bbox_global = (gx0, gy0, gx1, gy1)
                icon_file = assets_dir / f"card_icon_{idx:02d}.png"
                _extract_transparent_icon(clean_rgb, icon_bbox_global, fill_rgb, icon_file)
                icon_png_str = str(icon_file)

        # Sample border stroke along the 4 straight mid-edge strips and check 1D continuity
        pad_m = max(8, min(bw, bh) // 4)
        strip_specs: list[tuple[np.ndarray, int]] = []  # (patch HxWx3, thickness_axis)
        if bw > 2 * pad_m:
            strip_specs.append((clean_rgb[max(0, y - 1) : min(h, y + 4), x + pad_m : x + bw - pad_m], 0))
            strip_specs.append((clean_rgb[max(0, y + bh - 4) : min(h, y + bh + 1), x + pad_m : x + bw - pad_m], 0))
        if bh > 2 * pad_m:
            strip_specs.append((clean_rgb[y + pad_m : y + bh - pad_m, max(0, x - 1) : min(w, x + 4)], 1))
            strip_specs.append((clean_rgb[y + pad_m : y + bh - pad_m, max(0, x + bw - 4) : min(w, x + bw + 1)], 1))

        stroke_rgb: Optional[np.ndarray] = None
        stroke_w = 0.0
        is_dashed = False
        if strip_specs:
            border_pixels: list[np.ndarray] = []
            continuities: list[float] = []
            transitions_total = 0
            avg_thicknesses: list[float] = []
            for sp, t_axis in strip_specs:
                if sp.size == 0:
                    continue
                d_fill = _color_dist(sp, fill_rgb)
                d_out = _color_dist(sp, outer_bg)
                bm = (d_fill > 22.0) & (d_out > 22.0)
                line_1d = np.any(bm, axis=t_axis)
                if line_1d.size == 0:
                    continue
                continuities.append(float(np.mean(line_1d)))
                transitions_total += int(np.sum(line_1d[1:] != line_1d[:-1]))
                if np.any(bm):
                    border_pixels.append(sp[bm].astype(np.float32))
                    col_counts = np.sum(bm, axis=t_axis)
                    active = col_counts[col_counts > 0]
                    if active.size:
                        avg_thicknesses.append(float(np.mean(active)))

            if border_pixels and continuities:
                med_cont = float(np.median(continuities))
                if med_cont >= 0.30:
                    all_bpx = np.concatenate(border_pixels, axis=0)
                    stroke_rgb = np.median(all_bpx, axis=0).astype(np.float32)
                    est_thick = float(np.median(avg_thicknesses)) if avg_thicknesses else 1.8
                    stroke_w = max(1.2, min(3.2, round(est_thick, 1)))
                    # Truly dashed borders have periodic breaks (0.30..0.78 continuity & >=6 edge transitions)
                    is_dashed = (0.30 <= med_cont <= 0.78) and (transitions_total >= 6)

        # Verify card actually looks distinct from outer background (either filled or stroked)
        if stroke_rgb is None and float(_color_dist(fill_rgb, outer_bg)) < 25.0:
            continue

        # Estimate corner radius
        card_patch = clean_rgb[y : y + bh, x : x + bw]
        card_diff = _color_dist(card_patch, outer_bg) > 18.0
        corner_r = _estimate_corner_radius(card_diff, bw, bh)

        card_id = f"card_{idx:02d}"
        cards.append(
            _DetectedCard(
                id=card_id,
                bbox=(float(x), float(y), float(bw), float(bh)),
                corner_radius_px=corner_r,
                fill_rgb=fill_rgb,
                stroke_rgb=stroke_rgb,
                stroke_width_px=stroke_w,
                outer_bg_rgb=outer_bg,
                is_dashed=is_dashed,
                icon_bbox=icon_bbox_global,
                icon_png_path=icon_png_str,
                z=10 + idx,
            )
        )

        # Erase promoted card footprint cleanly on residual background (2px pad catches outer AA border)
        ex0 = max(0, x - 2)
        ey0 = max(0, y - 2)
        ex1 = min(w, x + bw + 2)
        ey1 = min(h, y + bh + 2)
        residual_rgb[ey0:ey1, ex0:ex1] = np.clip(np.round(outer_bg), 0, 255).astype(np.uint8)

    return cards, residual_rgb


def _group_ocr_lines(dets: list[_OcrDetection]) -> list[list[_OcrDetection]]:
    """Group vertically stacked OCR lines that belong to the same paragraph block."""
    if not dets:
        return []
    ordered = sorted(dets, key=lambda d: (d.ink_box[1], d.ink_box[0]))
    groups: list[list[_OcrDetection]] = []

    for det in ordered:
        dx, dy, dw, dh = det.ink_box
        dcx = dx + dw * 0.5
        placed = False

        for grp in groups:
            last = grp[-1]
            lx, ly, lw, lh = last.ink_box
            lcx = lx + lw * 0.5
            v_gap = dy - (ly + lh)

            same_col = (
                abs(dcx - lcx) <= max(24.0, 0.35 * max(dw, lw))
                or abs(dx - lx) <= 14.0
            )
            close_v = -4.0 <= v_gap <= max(14.0, 0.95 * max(dh, lh))
            similar_color = float(_color_dist(det.fg_rgb, last.fg_rgb)) < 45.0
            similar_size = abs(det.font_size_px - last.font_size_px) <= max(5.0, 0.35 * last.font_size_px)

            if same_col and close_v and similar_color and similar_size:
                grp.append(det)
                placed = True
                break

        if not placed:
            groups.append([det])

    return groups


def _build_text_block(
    lines: list[_OcrDetection],
    align: Literal["left", "center", "right"] = "center",
    v_align: Literal["top", "middle", "bottom"] = "middle",
    insets: tuple[float, float, float, float] = (2.0, 0.0, 2.0, 0.0),
) -> TextBlock:
    paragraphs: list[TextParagraph] = []
    for i, det in enumerate(lines):
        run = TextRun(
            content=det.text,
            fontEastAsia="Microsoft YaHei",
            fontLatin="Microsoft YaHei",
            fontSizePx=det.font_size_px,
            bold=det.bold,
            italic=False,
            color=_rgb_to_hex(det.fg_rgb),
        )
        lh: Optional[float] = None
        if i + 1 < len(lines):
            nxt = lines[i + 1]
            c1 = det.ink_box[1] + det.ink_box[3] * 0.5
            c2 = nxt.ink_box[1] + nxt.ink_box[3] * 0.5
            if c2 - c1 > 4.0:
                lh = round(c2 - c1, 1)
        paragraphs.append(TextParagraph(runs=[run], align=align, lineHeightPx=lh))

    if len(paragraphs) >= 2 and paragraphs[-1].lineHeightPx is None:
        paragraphs[-1].lineHeightPx = paragraphs[-2].lineHeightPx

    anchor_x = float(np.mean([d.ink_box[0] + d.ink_box[2] * 0.5 for d in lines]))
    return TextBlock(
        paragraphs=paragraphs,
        verticalAlign=v_align,
        wrap=False,
        insetPx=insets,
        anchorX=anchor_x,
    )


def import_bitmap(
    path: str | Path,
    slide_mode: Literal["16:9", "match"] = "16:9",
    bitmap_mode: Literal["hybrid", "overlay"] = "hybrid",
    assets_dir: Optional[str | Path] = None,
    min_ocr_conf: float = 0.55,
    font_resolver: Optional[FontResolver] = None,
    attach_text_to_shapes: bool = True,
) -> SceneGraph:
    """Import a PNG/JPG/WebP diagram into a layered hybrid SceneGraph IR."""
    img_path = Path(path).resolve()
    with Image.open(img_path) as im:
        # Composite transparent RGBA/LA/P bitmaps onto opaque white so black text on alpha never vanishes
        if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
            rgba = im.convert("RGBA")
            white_bg = Image.new("RGBA", rgba.size, (255, 255, 255, 255))
            composited = Image.alpha_composite(white_bg, rgba).convert("RGB")
        else:
            composited = im.convert("RGB")
        rgb = np.asarray(composited, dtype=np.uint8)

    h, w, _ = rgb.shape
    canvas_bg = _estimate_canvas_bg(rgb)
    resolver = font_resolver or default_font_resolver()

    work_assets = Path(assets_dir).resolve() if assets_dir else img_path.parent / f"{img_path.stem}_assets"
    work_assets.mkdir(parents=True, exist_ok=True)

    # 1. OCR + Surgical text erasure
    detections, clean_rgb = _detect_ocr_and_erase_text(rgb, min_conf=min_ocr_conf, font_resolver=resolver)

    nodes: list[SceneNode] = []
    cards: list[_DetectedCard] = []

    if bitmap_mode == "hybrid":
        cards, residual_rgb = _detect_native_cards(clean_rgb, canvas_bg, detections, work_assets)
    else:
        residual_rgb = clean_rgb

    # Save residual layer PNG (z=1)
    residual_path = work_assets / f"{img_path.stem}_residual_bg.png"
    Image.fromarray(residual_rgb, mode="RGB").save(residual_path)
    nodes.append(
        SceneNode(
            id="residual_background",
            type="image",
            role="residual_background",
            bbox=(0.0, 0.0, float(w), float(h)),
            z=1,
            imagePath=str(residual_path),
            source=SourceMeta(kind="bitmap", sourceId="residual_bg", confidence=1.0),
            editPolicy="hybrid",
            notes=[f"bitmap_mode={bitmap_mode}; text erased cleanly via local OCR mask"],
        )
    )

    # Assign OCR detections to promoted cards vs free text
    card_dets: dict[str, list[_OcrDetection]] = {c.id: [] for c in cards}
    free_dets: list[_OcrDetection] = []

    for det in detections:
        cx = det.ink_box[0] + det.ink_box[2] * 0.5
        cy = det.ink_box[1] + det.ink_box[3] * 0.5
        matched: Optional[_DetectedCard] = None
        for c in cards:
            bx, by, bw, bh = c.bbox
            if bx <= cx <= bx + bw and by <= cy <= by + bh:
                matched = c
                break
        if matched is not None:
            card_dets[matched.id].append(det)
        else:
            free_dets.append(det)

    # Emit promoted native cards + attached text + extracted transparent icons
    z_cursor = 100
    for c in cards:
        bx, by, bw, bh = c.bbox
        dets = sorted(card_dets[c.id], key=lambda d: (d.ink_box[1], d.ink_box[0]))

        # Check if all detections inside this card form a single vertical stack
        groups = _group_ocr_lines(dets)
        attached_tb: Optional[TextBlock] = None

        if attach_text_to_shapes and len(groups) == 1:
            lines = groups[0]
            # Check horizontal alignment center vs box center (use asymmetric insets if icon shifted!)
            text_cx = float(np.mean([d.ink_box[0] + d.ink_box[2] * 0.5 for d in lines]))
            box_cx = bx + bw * 0.5
            dx = text_cx - box_cx
            base_pad = 3.0
            if dx >= 0:
                l_ins = base_pad + 2.0 * dx
                r_ins = base_pad
            else:
                l_ins = base_pad
                r_ins = base_pad + 2.0 * (-dx)

            # Verify usable width fits measured widest line
            tb_cand = _build_text_block(lines, align="center", v_align="middle", insets=(l_ins, 2.0, r_ins, 2.0))
            max_line_w = max(measure_paragraph_px(p, resolver=resolver).width_px for p in tb_cand.paragraphs)
            if (bw - l_ins - r_ins) >= max_line_w * 0.96:
                text_top = lines[0].ink_box[1]
                text_bot = lines[-1].ink_box[1] + lines[-1].ink_box[3]
                text_cy = 0.5 * (text_top + text_bot)
                box_cy = by + bh * 0.5
                if abs(text_cy - box_cy) <= 7.0:
                    tb_cand.verticalAlign = "middle"
                else:
                    tb_cand.verticalAlign = "top"
                    tb_cand.insetPx = (l_ins, max(1.0, text_top - by - 2.0), r_ins, 2.0)
                attached_tb = tb_cand
            else:
                free_dets.extend(dets)
        else:
            free_dets.extend(dets)

        stroke_style: Optional[StrokeStyle] = None
        if c.stroke_rgb is not None and c.stroke_width_px > 0:
            stroke_style = StrokeStyle(
                color=_rgb_to_hex(c.stroke_rgb),
                widthPx=c.stroke_width_px,
                dashArray=[6.0, 4.0] if c.is_dashed else None,
            )

        nodes.append(
            SceneNode(
                id=c.id,
                type="roundRect" if c.corner_radius_px >= 2.0 else "rect",
                role="card",
                bbox=c.bbox,
                z=z_cursor,
                cornerRadiusPx=c.corner_radius_px if c.corner_radius_px >= 2.0 else None,
                fill=FillStyle(color=_rgb_to_hex(c.fill_rgb)),
                stroke=stroke_style,
                text=attached_tb,
                source=SourceMeta(kind="bitmap", sourceId=c.id, confidence=0.92),
                editPolicy="native",
            )
        )
        z_cursor += 1

        if c.icon_bbox and c.icon_png_path:
            gx0, gy0, gx1, gy1 = c.icon_bbox
            nodes.append(
                SceneNode(
                    id=f"{c.id}_icon",
                    type="image",
                    role="icon",
                    bbox=(float(gx0), float(gy0), float(gx1 - gx0), float(gy1 - gy0)),
                    z=z_cursor,
                    parentId=c.id,
                    imagePath=c.icon_png_path,
                    source=SourceMeta(kind="bitmap", sourceId=f"{c.id}_icon", confidence=0.9),
                    editPolicy="raster",
                    notes=["Extracted transparent PNG icon from promoted card"],
                )
            )
            z_cursor += 1

    # Emit standalone native OCR textboxes for all remaining text groups
    for g_idx, grp in enumerate(_group_ocr_lines(free_dets)):
        tb = _build_text_block(grp, align="center", v_align="middle", insets=(2.0, 0.0, 2.0, 0.0))
        min_x = min(d.ink_box[0] for d in grp)
        max_x = max(d.ink_box[0] + d.ink_box[2] for d in grp)
        min_y = min(d.ink_box[1] for d in grp)
        max_y = max(d.ink_box[1] + d.ink_box[3] for d in grp)

        meas_w = max(measure_paragraph_px(p, resolver=resolver).width_px for p in tb.paragraphs)
        box_w = max(max_x - min_x, meas_w) * 1.12 + 12.0
        cx = 0.5 * (min_x + max_x)
        box_h = max(max_y - min_y + 6.0, grp[0].font_size_px * 1.25)
        cy = 0.5 * (min_y + max_y)

        avg_conf = float(np.mean([d.confidence for d in grp]))
        nodes.append(
            SceneNode(
                id=f"ocr_text_{g_idx:03d}",
                type="text",
                role="label",
                bbox=(cx - box_w * 0.5, cy - box_h * 0.5, box_w, box_h),
                z=z_cursor,
                text=tb,
                source=SourceMeta(kind="bitmap", sourceId=f"ocr_{g_idx:03d}", confidence=round(avg_conf, 3)),
                editPolicy="native",
            )
        )
        z_cursor += 1

    low_conf_count = sum(1 for d in detections if d.confidence < 0.78)
    scene = SceneGraph(
        schemaVersion="0.1",
        title=img_path.stem,
        canvas=CanvasSpec(
            width=float(w),
            height=float(h),
            unit="px",
            background=_rgb_to_hex(canvas_bg),
            slideMode=slide_mode,
        ),
        nodes=nodes,
        edges=[],
        metadata={
            "sourceFile": str(img_path),
            "importer": "bitmap",
            "bitmapMode": bitmap_mode,
            "ocrDetections": len(detections),
            "promotedCards": len(cards),
            "extractedIcons": sum(1 for c in cards if c.icon_png_path),
            "lowConfidenceOcr": low_conf_count,
        },
    )
    scene._trusted_resource_roots = [img_path.parent.resolve(), work_assets.resolve()]
    return scene

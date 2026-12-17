"""TrueType/OpenType glyph advance measurement using fontTools."""

from __future__ import annotations

from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path
from typing import Optional

from fontTools.ttLib import TTFont

from fig2pptx.ir.schema import TextParagraph
from fig2pptx.layout.fonts import FontResolver, default_font_resolver


@dataclass
class FontMetricTable:
    units_per_em: float
    ascent_ratio: float
    descent_ratio: float
    cmap: dict[int, str]
    hmtx: dict[str, tuple[int, int]]


@lru_cache(maxsize=32)
def _load_font_metrics(font_path_str: str) -> Optional[FontMetricTable]:
    p = Path(font_path_str)
    if not p.exists():
        return None
    try:
        tt = TTFont(str(p), fontNumber=0, lazy=True)
        upm = float(tt["head"].unitsPerEm)
        hhea = tt["hhea"]
        ascent_ratio = float(hhea.ascent) / upm
        descent_ratio = float(abs(hhea.descent)) / upm
        cmap = tt.getBestCmap() or {}
        hmtx = dict(tt["hmtx"].metrics)
        tt.close()
        return FontMetricTable(
            units_per_em=upm,
            ascent_ratio=ascent_ratio,
            descent_ratio=descent_ratio,
            cmap=cmap,
            hmtx=hmtx,
        )
    except Exception:
        return None


@dataclass
class TextMetrics:
    width_px: float
    height_px: float
    ascent_px: float
    descent_px: float
    missing_chars: list[str] = field(default_factory=list)


def _is_wide_char(ch: str) -> bool:
    code = ord(ch)
    return (
        0x2E80 <= code <= 0x9FFF
        or 0xF900 <= code <= 0xFAFF
        or 0xFE30 <= code <= 0xFE4F
        or 0xFF00 <= code <= 0xFFEF
        or code in {0x2014, 0x2018, 0x2019, 0x201C, 0x201D, 0x2192, 0x3000}
    )


def measure_text_px(
    text: str,
    font_size_px: float,
    font_east_asia: str = "Microsoft YaHei",
    font_latin: str = "Microsoft YaHei",
    bold: bool = False,
    resolver: Optional[FontResolver] = None,
) -> TextMetrics:
    """Measure exact nominal advance width and vertical metrics of a single line in CSS px."""
    res = resolver or default_font_resolver()

    ea_path = res.find_file_for_family(font_east_asia, bold=bold)
    lat_path = res.find_file_for_family(font_latin, bold=bold) or ea_path
    if ea_path is None:
        ea_path = res.find_file_for_family("Microsoft YaHei", bold=bold)

    ea_table = _load_font_metrics(str(ea_path)) if ea_path else None
    lat_table = _load_font_metrics(str(lat_path)) if lat_path else ea_table

    total_width = 0.0
    missing: list[str] = []

    for ch in text:
        code = ord(ch)
        primary = ea_table if _is_wide_char(ch) else lat_table
        secondary = lat_table if primary is ea_table else ea_table

        adv: Optional[float] = None
        for tbl in (primary, secondary):
            if tbl is None:
                continue
            glyph = tbl.cmap.get(code)
            if glyph is not None and glyph in tbl.hmtx:
                adv = font_size_px * (tbl.hmtx[glyph][0] / tbl.units_per_em)
                break

        if adv is None:
            missing.append(ch)
            # Conservative fallback advance
            adv = font_size_px * (1.02 if _is_wide_char(ch) else 0.58)
        total_width += adv

    ref = ea_table or lat_table
    ascent_ratio = ref.ascent_ratio if ref else 0.88
    descent_ratio = ref.descent_ratio if ref else 0.22
    ascent_px = font_size_px * ascent_ratio
    descent_px = font_size_px * descent_ratio
    height_px = ascent_px + descent_px

    return TextMetrics(
        width_px=total_width,
        height_px=height_px,
        ascent_px=ascent_px,
        descent_px=descent_px,
        missing_chars=missing,
    )


def measure_paragraph_px(
    paragraph: TextParagraph,
    resolver: Optional[FontResolver] = None,
) -> TextMetrics:
    total_w = 0.0
    max_ascent = 0.0
    max_descent = 0.0
    missing: list[str] = []
    for run in paragraph.runs:
        m = measure_text_px(
            run.content,
            font_size_px=run.fontSizePx,
            font_east_asia=run.fontEastAsia,
            font_latin=run.fontLatin,
            bold=run.bold,
            resolver=resolver,
        )
        total_w += m.width_px
        max_ascent = max(max_ascent, m.ascent_px)
        max_descent = max(max_descent, m.descent_px)
        missing.extend(m.missing_chars)
    return TextMetrics(
        width_px=total_w,
        height_px=max_ascent + max_descent,
        ascent_px=max_ascent,
        descent_px=max_descent,
        missing_chars=missing,
    )

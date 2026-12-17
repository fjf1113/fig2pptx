"""Layout, font resolution, text measurement, and SVG geometry math."""

from fig2pptx.layout.fonts import FontPair, FontResolver, default_font_resolver
from fig2pptx.layout.svg_path import Affine2D, parse_svg_path, parse_transform
from fig2pptx.layout.text_metrics import TextMetrics, measure_paragraph_px, measure_text_px

__all__ = [
    "Affine2D",
    "FontPair",
    "FontResolver",
    "TextMetrics",
    "default_font_resolver",
    "measure_paragraph_px",
    "measure_text_px",
    "parse_svg_path",
    "parse_transform",
]

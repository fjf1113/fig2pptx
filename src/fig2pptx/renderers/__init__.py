"""Render backends for reference SVG rendering and PPTX slide visual verification."""

from fig2pptx.renderers.browser import find_browser_executable, render_svg_to_png
from fig2pptx.renderers.libreoffice import find_libreoffice, render_pptx_via_libreoffice
from fig2pptx.renderers.powerpoint import (
    ComRenderResult,
    ShapeTextTelemetry,
    is_powerpoint_available,
    render_pptx_via_powerpoint,
)

__all__ = [
    "ComRenderResult",
    "ShapeTextTelemetry",
    "find_browser_executable",
    "find_libreoffice",
    "is_powerpoint_available",
    "render_pptx_via_libreoffice",
    "render_pptx_via_powerpoint",
    "render_svg_to_png",
]

"""Input importers and unified format-to-strategy router for fig2pptx."""

from __future__ import annotations

from pathlib import Path
from typing import Any

from fig2pptx.importers.bitmap import import_bitmap
from fig2pptx.importers.drawio import import_drawio
from fig2pptx.importers.html import import_html
from fig2pptx.importers.mermaid import import_mermaid
from fig2pptx.importers.scene_json import load_scene_json
from fig2pptx.importers.svg import import_svg
from fig2pptx.ir.schema import SceneGraph

_BITMAP_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".bmp"}
_DRAWIO_EXTS = {".drawio", ".dio"}
_MERMAID_EXTS = {".mmd", ".mermaid"}
_HTML_EXTS = {".html", ".htm"}

FORMAT_STRATEGY_MATRIX: list[dict[str, str]] = [
    {
        "tier": "Tier 1: Strong Structured",
        "formats": ".json (Scene Graph IR), .drawio/.dio/.xml (Draw.io), .mmd/.mermaid (Mermaid)",
        "route": "Direct graph & semantic AST/XML parsing + fontTools sizing",
        "strategy": "100% native shapes (rect/roundRect/diamond/cylinder/hexagon) + native text + bound p:cxnSp connectors",
    },
    {
        "tier": "Tier 2: Vector & Code",
        "formats": ".svg (SVG), .html/.htm (HTML/CSS)",
        "route": "SVG XML/CSS cascade & path math; HTML headless Edge/Chrome live DOM layout + inline SVG delegation",
        "strategy": "100% native editable text + native CSS/SVG shapes + single-shape consolidated vector icons + port-snapped connectors",
    },
    {
        "tier": "Tier 3: Raster Bitmaps",
        "formats": ".png, .jpg, .jpeg, .webp, .bmp (Nano Banana / GPT-Image / screenshots)",
        "route": "Offline RapidOCR (ONNX) + inner 2-cluster ink/bg solver + OpenCV card detection & icon alpha matting",
        "strategy": "Layered Hybrid (`hybrid`: native text + promoted rounded cards + transparent PNG icons + erased residual layer) or Safe Overlay (`overlay`: native text + text-erased canvas)",
    },
]


def _looks_like_drawio_xml(p: Path) -> bool:
    try:
        head = p.read_text(encoding="utf-8", errors="ignore")[:1024]
        return "<mxfile" in head or "<mxGraphModel" in head
    except OSError:
        return False


def _looks_like_fenced_mermaid(p: Path) -> bool:
    try:
        txt = p.read_text(encoding="utf-8", errors="ignore")
        return "```mermaid" in txt.lower()
    except OSError:
        return False


def import_diagram(path: str | Path, **kwargs: Any) -> SceneGraph:
    """Route an input file by extension/content to its dedicated format parser and strategy."""
    p = Path(path)
    ext = p.suffix.lower()

    if ext == ".json":
        json_kwargs = {k: v for k, v in kwargs.items() if k in {"slide_mode", "strict"}}
        return load_scene_json(p, **json_kwargs)

    # For non-JSON formats, omit slide_mode when None so each importer's default ("16:9") applies
    eff_kwargs = {k: v for k, v in kwargs.items() if not (k == "slide_mode" and v is None)}

    if ext in _DRAWIO_EXTS or (ext == ".xml" and _looks_like_drawio_xml(p)):
        dio_kwargs = {
            k: v for k, v in eff_kwargs.items() if k in {"slide_mode", "page_index", "font_resolver"}
        }
        return import_drawio(p, **dio_kwargs)

    if ext in _MERMAID_EXTS or (ext == ".md" and _looks_like_fenced_mermaid(p)):
        mmd_kwargs = {
            k: v for k, v in eff_kwargs.items() if k in {"slide_mode", "font_resolver"}
        }
        return import_mermaid(p, **mmd_kwargs)

    if ext == ".svg":
        svg_kwargs = {
            k: v
            for k, v in eff_kwargs.items()
            if k in {"slide_mode", "consolidate_icons", "attach_text_to_shapes", "font_resolver"}
        }
        return import_svg(p, **svg_kwargs)

    if ext in _HTML_EXTS:
        html_kwargs = {
            k: v
            for k, v in eff_kwargs.items()
            if k in {"slide_mode", "viewport_width", "viewport_height", "consolidate_icons", "assets_dir", "font_resolver"}
        }
        return import_html(p, **html_kwargs)

    if ext in _BITMAP_EXTS:
        bmp_kwargs = {
            k: v
            for k, v in eff_kwargs.items()
            if k in {"slide_mode", "bitmap_mode", "attach_text_to_shapes", "assets_dir", "min_ocr_conf", "font_resolver"}
        }
        return import_bitmap(p, **bmp_kwargs)

    raise ValueError(
        f"Unsupported input format '{ext}'. Supported: .svg, .html/.htm, .drawio/.dio/.xml, .mmd/.mermaid, .json, .png/.jpg/.webp/.bmp."
    )


__all__ = [
    "FORMAT_STRATEGY_MATRIX",
    "import_bitmap",
    "import_diagram",
    "import_drawio",
    "import_html",
    "import_mermaid",
    "import_svg",
    "load_scene_json",
]

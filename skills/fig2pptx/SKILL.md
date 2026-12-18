---
name: fig2pptx
description: Convert AI-generated diagrams across all formats — Scene JSON, Draw.io (.drawio), Mermaid (.mmd), SVG (.svg), HTML/CSS (.html), and PNG/JPG bitmaps (Nano Banana / GPT-Image) — into truly editable, layout-verified native PowerPoint (.pptx) files. Automatically selects the optimal parsing route and editing strategy per input format.
---

# fig2pptx — Universal AI Diagram to Editable PowerPoint

Turn any AI-generated figure into **truly editable native `.pptx` objects** by automatically dispatching the input file to its format-specific parsing route and editability strategy, unified over `Scene Graph IR -> Native PPTX -> Render-Back Verification`.

## Format-to-Strategy Dispatch Matrix

Always choose (or advise the user on) the right route based on the source format:

| Tier | Input Formats | Parsing Route | Editing Strategy & Expected Fidelity |
|---|---|---|---|
| **1. Strong Structured** | `Scene JSON` (`.json`), **Draw.io** (`.drawio`/`.xml`), **Mermaid** (`.mmd`/`.mermaid`) | Direct graph AST / XML parsing + `fontTools` CJK/Latin sizing | **100% native shapes** (`rect`, `roundRect`, `diamond`, `cylinder`, `hexagon`) + **100% native text** + **bound `p:cxnSp` connectors** (arrows follow dragged boxes). Best when generating diagrams from scratch. |
| **2. Vector & Code** | **SVG** (`.svg`), **HTML/CSS** (`.html`/`.htm`) | SVG CSS cascade & path math; HTML headless Edge/Chrome live DOM layout + inline `<svg>` delegation | **100% native editable text** + native CSS/SVG cards + **single-shape consolidated vector icons** + port-snapped connectors. |
| **3. Raster Bitmaps** | **PNG / JPG / WebP** (Nano Banana, GPT-Image, screenshots) | 100% local offline `RapidOCR` + inner 2-cluster ink/bg solver + `OpenCV` card promotion & icon alpha matting | **Layered Hybrid (`--bitmap-mode hybrid`)**: native OCR text + promoted rounded cards + independent transparent PNG icons + erased residual layer; or **Safe Overlay (`--bitmap-mode overlay`)**: native OCR text over text-erased background. |

For detailed per-format flags and caveats, read [references/format-strategies.md](references/format-strategies.md).

## Hard Rules

1. **Never paste a full-page raster screenshot** without native editable text and call it an editable slide.
2. **Never ask the user to manually import SVG into PowerPoint and "Convert to Shape -> Ungroup"**.
3. **Run purely offline by default** — do not upload user diagrams to external vision APIs unless explicitly requested.
4. **Never use generative inpainting to hallucinate scientific micrographs / SEM / experimental plots**.
5. **When asked to draw a brand-new editable PPT diagram from scratch**, prefer **Tier 1 (`Scene JSON`, `Draw.io`, or `Mermaid`)** or **Tier 2 (`SVG` / `HTML`)** over generating a flat PNG first.

## Commands

```bash
# Auto-detect format (.svg, .html, .drawio, .mmd, .json, .png, .jpg) and verify layout
python scripts/run.py convert <input_file> -o <output.pptx> --artifacts-dir <dir>

# Bitmap modes (PNG/JPG only)
python scripts/run.py convert <image.png> -o <output.pptx> --bitmap-mode hybrid
python scripts/run.py convert <image.png> -o <output.pptx> --bitmap-mode overlay

# Multi-page Draw.io or custom HTML viewport
python scripts/run.py convert <diagram.drawio> -o <output.pptx> --page-index 0
python scripts/run.py convert <slide.html> -o <output.pptx> --viewport-width 1600 --viewport-height 900

# Check local environment & view format strategy matrix
python scripts/run.py doctor
python scripts/run.py formats
```

## Standalone Skill Installation Note

When installing this skill standalone (via copy or `npx skills add`), install the matching CLI extras from the repository for full capabilities:
- Core (Scene JSON, Draw.io, Mermaid, SVG, HTML): `pip install -e .` (or `pip install "fig2pptx @ git+https://github.com/<your-username>/fig2pptx.git"`)
- Plus offline PNG/JPG/WebP OCR reconstruction: `pip install -e ".[bitmap]"`
- Plus Windows PowerPoint COM render-back verification: `pip install -e ".[bitmap,windows]"`

For Scene JSON authoring specs and quality gates, see [references/scene-schema.md](references/scene-schema.md) and [references/quality-rules.md](references/quality-rules.md).

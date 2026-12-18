# fig2pptx

English | [简体中文](README_zh.md)

**Universal AI Diagram to Editable, Layout-Verified Native PowerPoint (`.pptx`) — Python CLI & Portable Agent Skill.**

`fig2pptx` converts AI-generated diagrams across all 6 mainstream formats — **Scene JSON, Draw.io (`.drawio`), Mermaid (`.mmd`), SVG (`.svg`), HTML/CSS (`.html`), and PNG/JPG/WebP bitmaps (Nano Banana / GPT-Image)** — into **truly editable native PowerPoint slides**, automatically selecting the best parsing route and editing strategy for each input format.

---

## Why `fig2pptx`?

Most diagram-to-PPTX scripts either paste a flat screenshot onto a slide (zero editability) or drop raw shapes with broken Chinese/English wrapping, unattached arrows, and missing drop-shadow resets. `fig2pptx` enforces five engineering guarantees:

1. **No Fake Full-Slide Screenshots**: Every slide contains real editable native textboxes and shapes (validated before export; full-slide raster-only outputs are blocked).
2. **Locked CJK + Latin Typography**: Every text run explicitly writes OOXML `a:latin` and `a:ea`, explicit textbox insets, and `a:noAutofit`, backed by `fontTools` advance-width measurements to prevent unintended line wrapping.
3. **True Connector Binding**: Aligned straight connectors emit native `p:cxnSp` with `a:stCxn` / `a:endCxn` so arrows stay attached when you drag boxes in PowerPoint; polylines/curves are disclosed honestly as separate `semantic_edges`.
4. **Render-Back Verification & Auto-Repair**: Renders the exported `.pptx` back to PNG via Microsoft PowerPoint COM (Windows) or LibreOffice (cross-platform), checks actual line counts & visual diffs, and runs targeted IR auto-repair when wraps occur.
5. **100% Offline & Privacy-First by Default**: Runs entirely locally with strict headless-browser CSP (`script-src 'none'` / nonce-isolated DOM extraction, DNS disabled) and resource path sandboxing. Never uploads your diagrams to cloud vision APIs.

---

## Format-to-Strategy Dispatch Matrix

| Tier | Input Formats | Parsing Route | Editing Strategy |
| :--- | :--- | :--- | :--- |
| **Tier 1: Strong Structured** | **Scene JSON** (`.json`), **Draw.io** (`.drawio` / `.dio` / `.xml`), **Mermaid** (`.mmd` / `.mermaid`) | Direct graph AST / XML parsing + `fontTools` CJK/Latin glyph sizing | **100% native shapes** (`rect`, `roundRect`, `diamond`, `cylinder`, `hexagon`, `parallelogram`) + **100% native text** + **bound `p:cxnSp` connectors** |
| **Tier 2: Vector & Code** | **SVG** (`.svg`), **HTML/CSS** (`.html` / `.htm`) | SVG CSS cascade & path math; HTML offline headless Edge/Chrome DOM layout + inline `<svg>` delegation | **100% native editable text** + native CSS/SVG cards + **single-shape consolidated vector icons** + port-snapped connectors |
| **Tier 3: Raster Bitmaps** | **PNG / JPG / WebP / BMP** (Nano Banana, GPT-Image, screenshots) | 100% local offline `RapidOCR` (ONNX) + 2-cluster ink/background solver + `OpenCV` card detection & icon alpha matting | **Hybrid (`hybrid`)**: native OCR text + promoted rounded cards + transparent PNG icons + text-erased residual layer; or **Safe Overlay (`overlay`)**: native OCR text over text-erased canvas |

---

## Architecture

```text
  Scene JSON / Draw.io / Mermaid / SVG / HTML / PNG, JPG, WebP Bitmaps
                                │
             Format-Specific Deterministic Importers
                                │
                                ▼
                   Unified Scene Graph IR (JSON)
         (Schema + Editability + Resource Sandbox Validation)
                                │
             Native PPTX Exporter (python-pptx + OOXML)
       (a:latin + a:ea, a:noAutofit, a:custGeom, a:stCxn/a:endCxn)
                                │
                                ▼
          Render-Back Verification (PowerPoint COM / LibreOffice)
               + Region-Aware Visual Diff & Auto-Repair
                                │
          ┌─────────────────────┼─────────────────────┐
          ▼                     ▼                     ▼
    editable.pptx           scene.json         quality_report.json
                                               + visual_diff.png
```

---

## Installation

Requires **Python 3.10+**.

```bash
git clone https://github.com/<your-username>/fig2pptx.git
cd fig2pptx

# Option A: Core (Scene JSON, Draw.io, Mermaid, SVG, HTML)
pip install -e .

# Option B: Full on Windows (adds local RapidOCR + OpenCV + PowerPoint COM verification)
pip install -e ".[bitmap,windows]"

# Option C: Full on macOS / Linux (adds local RapidOCR + OpenCV)
pip install -e ".[bitmap]"
```

Verify your local fonts, PowerPoint COM / LibreOffice, headless browser (Edge/Chrome), and OCR dependencies:

```bash
fig2pptx doctor
fig2pptx formats
```

---

## Quick Start

```bash
# Tier 1: Strong Structured (Scene JSON, Draw.io, Mermaid)
fig2pptx convert examples/llm_rag_agent.json -o output/rag.pptx
fig2pptx convert examples/cloud_microservices.drawio -o output/drawio.pptx
fig2pptx convert examples/crispr_gene_editing.mmd -o output/mermaid.pptx

# Tier 2: Vector & Code (SVG, HTML/CSS)
fig2pptx convert examples/single_cell_multiomics.svg -o output/svg.pptx
fig2pptx convert examples/distributed_llm_stack.html -o output/html.pptx --viewport-width 1440 --viewport-height 810

# Tier 3: Raster Bitmaps (Nano Banana / GPT-Image PNG, JPG, WebP)
fig2pptx convert examples/protein_drug_discovery_banana.jpg -o output/banana_hybrid.pptx --bitmap-mode hybrid
fig2pptx convert examples/protein_drug_discovery_banana.webp -o output/banana_overlay.pptx --bitmap-mode overlay
```

### Common CLI Options

| Flag | Default | Description |
| :--- | :--- | :--- |
| `-o, --output <path>` | `<input_stem>.pptx` | Output `.pptx` file path |
| `--slide-mode {16:9,match}` | Auto (`match` preserved for Scene JSON; `16:9` otherwise) | Fit to widescreen 16:9 or match canvas aspect ratio (clamped to PowerPoint's 56" limit) |
| `--bitmap-mode {hybrid,overlay}` | `hybrid` | Bitmap strategy: `hybrid` promotes native cards + icons + text; `overlay` keeps text-erased canvas + editable text |
| `--page-index <n>` | `0` | 0-based page index for multi-page `.drawio` files |
| `--viewport-width / --viewport-height` | `1600 / 1000` | Headless browser viewport size (px) for `.html` inputs |
| `--no-consolidate-icons` | `false` | Keep individual vector paths separate instead of merging monochrome icon groups |
| `--standalone-text` | `false` | Emit standalone textboxes instead of attaching labels inside card shapes (SVG & bitmaps) |
| `--max-repairs <n>` | `3` | Maximum closed-loop auto-repair rounds (`>= 0`) |
| `--no-verify` | `false` | Skip PowerPoint COM / LibreOffice render-back and visual diff |
| `--artifacts-dir <dir>` | Output directory | Directory for `_scene.json`, `_quality_report.json`, and visual diff PNGs |

---

## Using as an Agent Skill (Claude Code / Codex / Antigravity)

The self-contained Agent Skill lives in [`skills/fig2pptx/`](skills/fig2pptx/SKILL.md) with zero outer relative-path coupling.

1. First install the `fig2pptx` Python package locally (see **Installation** above).
2. Copy `skills/fig2pptx/` into your agent's skills directory (or install from your GitHub repo once pushed):

```bash
# Example after publishing to GitHub
npx skills add <your-username>/fig2pptx
```

Your coding agent can then invoke `skills/fig2pptx/scripts/run.py` automatically whenever you ask it to convert a diagram into an editable PowerPoint slide.

---

## Outputs & Honest Quality Disclosure

Every conversion produces:

- **`<name>.pptx`**: Native editable PowerPoint file.
- **`<name>_scene.json`**: Portable Scene Graph IR (external image references are archived into `<name>_assets/` so the IR can be re-converted from any directory).
- **`<name>_quality_report.json`**: Package integrity, native text/shape/vector counts, `bound_connectors` vs `semantic_edges`, raster fallback counts, wrap diagnostics, and visual diff scores.
- **`<name>_rendered.png` & `<name>_visual_diff.png`**: Rendered slide preview and side-by-side diff strip (when verification is enabled).

### Current Scope & Limitations

- **Best editability**: Scene JSON, Draw.io, Mermaid, clean SVG, and clean HTML/CSS diagrams convert with near-100% native shapes and editable text.
- **Bitmap inputs (PNG/JPG/WebP)**: Complex artistic illustrations, gradients, or dense icons on AI bitmaps cannot be losslessly vectorized from pixels alone; `fig2pptx` cleanly extracts editable OCR text, promotes clean cards, and preserves complex artwork as transparent/residual PNG layers—always transparently reported in `quality_report.json`.
- **HTML inputs**: Requires a local Edge or Chrome binary for offline DOM layout extraction.

---

## Development & Testing

```bash
pip install -e ".[bitmap,dev]"
pytest -v
```

Project layout:

```text
fig2pptx/
├── src/fig2pptx/
│   ├── ir/           # Unified Scene Graph IR schema & security/structure validator
│   ├── importers/    # Scene JSON, Draw.io, Mermaid, SVG, HTML, and Bitmap importers
│   ├── layout/       # fontTools CJK/Latin metrics, font resolver, SVG path/affine math
│   ├── exporters/    # python-pptx + OOXML patcher (cxnSp, custGeom, a:ea/a:latin)
│   ├── renderers/    # Offline Edge/Chrome, PowerPoint COM, LibreOffice headless
│   ├── quality/      # Package/text inspector, visual diff, closed-loop auto-repair
│   └── cli.py        # CLI entrypoint (convert / doctor / formats / schema)
├── skills/fig2pptx/  # Portable Agent Skill (SKILL.md, scripts, references, assets)
├── examples/         # Public CS & Biology examples covering all 6 formats
└── tests/            # Unit, integration, and security regression tests
```

---

## License

This project is licensed under the **MIT License** — see the [LICENSE](LICENSE) file for details.

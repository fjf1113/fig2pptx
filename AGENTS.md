# AGENTS.md — fig2pptx Development Guidelines

## 1. Project Goal & Architecture

- **Project**: `fig2pptx`
- **Core Goal**: Convert AI-generated diagrams across all common formats — **Scene JSON, Draw.io, Mermaid, SVG, HTML/CSS, and PNG/JPG/WebP bitmaps (Nano Banana / GPT-Image)** — into **truly editable, layout-verified native PowerPoint (`.pptx`)** slides.
- **Architecture**:
  - **Format-Specific Importers → Unified Scene Graph IR (JSON Schema) → Native PPTX Exporter (`python-pptx` + OOXML patches) → Render-Back Verification & Auto-Repair**;
  - **Thick CLI + Thin Skill**: All deterministic parsing, `fontTools` glyph sizing, OOXML generation, and render-back QA live in `src/fig2pptx/`; `skills/fig2pptx/` is a self-contained Agent Skill with zero outer relative-path coupling.

## 2. Hard Engineering Rules

1. **No Fake Full-Slide Screenshots**: Never paste a flat full-slide image with zero editable text and call it an editable presentation.
2. **Locked CJK + Latin Typography**: Every text run must write explicit `a:latin` and `a:ea`, explicit textbox margins, and `a:noAutofit`, backed by `fontTools` advance-width measurements to prevent unintended line wrapping.
3. **True Connector Binding**: Whenever source and target node ports are resolved on aligned straight connectors, emit `p:cxnSp` with `a:stCxn` / `a:endCxn` so arrows follow dragged nodes.
4. **Honest Hybrid/Raster Disclosure**: Complex illustrations, icons on bitmaps, or unsupported visual effects degraded to transparent PNG layers must be transparently counted in `quality_report.json`.
5. **Offline & Privacy Default**: Run 100% locally offline by default; never upload user diagrams to external cloud vision APIs without explicit opt-in.
6. **Public Example Hygiene**: Keep private/internal diagrams strictly inside `tests/private_fixtures/` (git-ignored). Public `examples/` and tracked `tests/` must only use generic open-source domains (e.g., Computer Science, Biology).

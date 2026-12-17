# Format-Specific Parsing Routes & Editing Strategies

`fig2pptx` routes each diagram format to a specialized deterministic frontend while sharing the same `Scene Graph IR`, `fontTools` CJK/Latin width engine, DrawingML exporter, and PowerPoint render-back verifier.

## 1. Scene Graph JSON (`.json`) — Lossless Agent-Native Route
- **When to use**: An AI coding agent (Codex, Claude Code, Antigravity) is generating a diagram directly for PowerPoint.
- **Strategy**: Zero parsing loss; explicit node IDs, exact ports, locked CJK/Latin typography.

## 2. Draw.io (`.drawio`, `.dio`, mxGraphModel `.xml`)
- **Supported**: Both uncompressed XML and deflate+base64 compressed `<diagram>` payloads; nested containers/swimlanes; `<object>`/`<UserObject>` labels; `rhombus` -> native Diamond, `cylinder3` -> native Cylinder, `hexagon` -> native Hexagon, `rounded=1` -> native Rounded Rectangle.
- **Connectors**: Uses explicit `source`/`target` IDs and `exitX`/`exitY`/`entryX`/`entryY` ports to emit bound PowerPoint connectors and orthogonal elbow routes.

## 3. Mermaid (`.mmd`, `.mermaid`, or `.md` with ` ```mermaid ` fence)
- **Supported offline**:
  - `flowchart` / `graph` (`LR`, `RL`, `TD`, `TB`, `BT`), including `[rect]`, `(roundRect)`, `([pill])`, `{diamond}`, `[(cylinder)]`, `((circle))`, `{{hexagon}}`, `[/parallelogram/]`, `subgraph`, `classDef`, `style`, edge labels (`-->|Yes|`), dashed/thick arrows, and automatic back-edge U-loop routing.
  - `sequenceDiagram` (`participant`/`actor`, solid/dashed messages, self-calls, `Note over`).
- **Sizing**: Every box is sized via `fontTools` advance metrics (with inscribed-area padding for diamonds/hexagons) so text never wraps unexpectedly in PowerPoint.

## 4. SVG (`.svg`)
- **Route**: Full CSS `<style>` cascade + `<defs>` markers/drop-shadows + nested affine transforms + SVG `A`/`Q`/`C` path math.
- **Icons**: Consolidates `<g id="icon-...">` or small multi-path vector clusters into single-click recolorable native `<a:custGeom>` shapes.

## 5. HTML / CSS (`.html`, `.htm`)
- **Route**: Executes real Flexbox / CSS Grid layout via local headless Edge/Chrome (`--headless=new --dump-dom`, zero Playwright required), reads `getBoundingClientRect()`, `getComputedStyle()`, and `Range.getClientRects()`, and delegates inline `<svg>` elements (resolving `currentColor`) directly to the SVG importer.

## 6. Raster Bitmaps (`.png`, `.jpg`, `.webp`, `.bmp`)
- **Why bitmaps differ**: Flat pixels lose DOM structure, vector strokes, and occluded backgrounds. Forcing 100% vector tracing produces hundreds of uneditable shards.
- **Two honest strategies**:
  - `hybrid` (default): Local `RapidOCR` extracts native text + surgical ink erasure + `OpenCV` promotes clean rounded cards/banners to native shapes + alpha-mattes card icons into standalone transparent PNGs + keeps arrows/panels/watermarks on a cleanly erased residual background layer.
  - `overlay`: Keeps 100% of the text-erased visual artwork intact on one background layer with 100% native editable textboxes overlaid — ideal for complex artistic infographics where users mainly edit text.

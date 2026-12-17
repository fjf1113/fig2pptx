# fig2pptx Editability & Quality Rules

Every conversion must pass four verification layers reported in `*_quality_report.json`:

1. **Package Integrity**: Valid OOXML ZIP, parseable `slide1.xml`, zero duplicate `p:cNvPr` IDs, zero broken relationships.
2. **Typography & Geometry**:
   - Every text run writes explicit `a:latin`, `a:ea`, `a:cs`, and `a:noAutofit`.
   - Zero unintended line wrapping (`rendered_line_count == expected_lines` verified via PowerPoint COM when available).
   - Missing glyph warnings are flagged via `fontTools`.
3. **Visual Consistency**:
   - Foreground-masked similarity and per-node regional MAE compared against headless browser reference PNG.
   - Side-by-side + amplified heatmap saved to `*_visual_diff.png`.
4. **Editability Guarantee**:
   - Full-slide raster substitution is strictly forbidden (`FULL_SLIDE_RASTER_VIOLATION`).
   - Manual acceptance bar: pick 3 diagram nodes in PowerPoint, edit their Chinese/English text, drag them, recolor them, and verify text & attached arrows stay intact.

# Scene Graph IR (`scene.json`) Specification (v0.1)

AI coding agents can emit `scene.json` directly to produce **lossless, natively editable PowerPoint diagrams** without intermediate SVG conversion artifacts.

## Top-Level Structure

```json
{
  "schemaVersion": "0.1",
  "title": "Research Roadmap",
  "canvas": {
    "width": 1600,
    "height": 900,
    "unit": "px",
    "background": "#FFFFFF",
    "slideMode": "16:9"
  },
  "nodes": [],
  "edges": []
}
```

## Node Types

| `type` | PowerPoint Native Mapping | Notes |
|---|---|---|
| `rect` / `roundRect` | `p:sp` (`rect` / `roundRect`) | Set `cornerRadiusPx` for exact corner rounding; attach `text` directly to keep text moving with the box. |
| `ellipse` / `circle` | `p:sp` (`ellipse`) | Ideal for badges, start/end nodes, cylinder caps. |
| `text` | Standalone `p:sp` textbox | Use for titles, section subtitles, and annotations outside boxes. |
| `vector` | `p:sp` (`a:custGeom`) | Consolidate multi-path icons into one single recolorable vector shape. |
| `image` | `p:pic` | Only for genuine raster assets (photos, SEM/micrographs, complex 3D renders). Never full-slide screenshots. |

## Typography Rules

Always specify both `fontEastAsia` and `fontLatin` on every `TextRun` (e.g., `"Microsoft YaHei"` for mixed Chinese/English technical diagrams), and set `wrap: false` for single-line diagram labels.

## Edge Routing & Binding

- Set `fromNode`, `toNode`, `fromPort`, `toPort` (`top` | `right` | `bottom` | `left`).
- Straight 2-point edges aligned with port centers emit native `p:cxnSp` with `a:stCxn` / `a:endCxn` so moving a box drags the arrow automatically.
- Multi-segment elbow lines (`points` with 3+ waypoints) and curved arrows (`cubicSegments`) emit exact native `a:custGeom` strokes with native PowerPoint arrowheads (`startArrow` / `endArrow`: `triangle`, `stealth`, `arrow`, `oval`).

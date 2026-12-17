"""Command-line interface for fig2pptx."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from fig2pptx import __version__
from fig2pptx.importers import FORMAT_STRATEGY_MATRIX
from fig2pptx.ir.schema import SceneGraph
from fig2pptx.layout.fonts import default_font_resolver
from fig2pptx.quality.repair import convert_with_verification
from fig2pptx.renderers.browser import find_browser_executable
from fig2pptx.renderers.libreoffice import find_libreoffice
from fig2pptx.renderers.powerpoint import is_powerpoint_available


def _cmd_convert(args: argparse.Namespace) -> int:
    inp = Path(args.input)
    if not inp.exists():
        print(f"[fig2pptx] Input file not found: {inp}", file=sys.stderr)
        return 1
    if args.max_repairs < 0:
        print(f"[fig2pptx] --max-repairs must be >= 0 (got {args.max_repairs})", file=sys.stderr)
        return 1

    out_pptx = Path(args.output) if args.output else inp.with_suffix(".pptx")
    try:
        result = convert_with_verification(
            input_path=inp,
            output_pptx=out_pptx,
            slide_mode=args.slide_mode,
            verify=not args.no_verify,
            max_repair_rounds=args.max_repairs,
            consolidate_icons=not args.no_consolidate_icons,
            attach_text_to_shapes=not args.standalone_text,
            bitmap_mode=args.bitmap_mode,
            page_index=args.page_index,
            viewport_width=args.viewport_width,
            viewport_height=args.viewport_height,
            artifacts_dir=args.artifacts_dir,
        )
    except (ValueError, FileNotFoundError, RuntimeError) as exc:
        print(f"[fig2pptx] Conversion failed: {exc}", file=sys.stderr)
        return 2

    print(result.report.format_summary())
    print("\n输出文件:")
    print(f"  PPTX        : {result.pptx_path}")
    print(f"  Scene IR    : {result.scene_path}")
    print(f"  Quality JSON: {result.report_path}")
    if result.rendered_png:
        print(f"  Rendered PNG: {result.rendered_png}")
    if result.diff_png:
        print(f"  Visual Diff : {result.diff_png}")

    return 0 if result.report.package_valid else 2


def _cmd_doctor(_args: argparse.Namespace) -> int:
    import importlib.util

    resolver = default_font_resolver()
    yahei = resolver.resolve("Microsoft YaHei")
    browser = find_browser_executable()
    ppt_ok = is_powerpoint_available()
    lo = find_libreoffice()

    info = {
        "fig2pptx_version": __version__,
        "python": sys.version.split()[0],
        "platform": sys.platform,
        "supported_formats": [
            ".json (Scene Graph IR)",
            ".drawio / .dio / .xml (Draw.io mxGraphModel)",
            ".mmd / .mermaid / .md (Mermaid flowchart & sequenceDiagram)",
            ".svg (SVG vector diagrams)",
            ".html / .htm (HTML/CSS layouts via local headless browser)",
            ".png / .jpg / .jpeg / .webp / .bmp (Bitmap hybrid/overlay)",
        ],
        "fonts": {
            "microsoft_yahei_regular": str(yahei.font_file_regular) if yahei.font_file_regular else None,
            "microsoft_yahei_bold": str(yahei.font_file_bold) if yahei.font_file_bold else None,
        },
        "renderers": {
            "powerpoint_com": ppt_ok,
            "libreoffice": str(lo) if lo else None,
            "headless_browser_svg_html": str(browser) if browser else None,
        },
        "bitmap_pipeline": {
            "rapidocr_onnxruntime": bool(importlib.util.find_spec("rapidocr_onnxruntime")),
            "opencv": bool(importlib.util.find_spec("cv2")),
        },
        "offline_mode": True,
    }
    print(json.dumps(info, indent=2, ensure_ascii=False))
    return 0


def _cmd_formats(_args: argparse.Namespace) -> int:
    print(json.dumps(FORMAT_STRATEGY_MATRIX, indent=2, ensure_ascii=False))
    return 0


def _cmd_schema(args: argparse.Namespace) -> int:
    schema = SceneGraph.export_json_schema()
    text = json.dumps(schema, indent=2, ensure_ascii=False)
    if args.output:
        Path(args.output).write_text(text, encoding="utf-8")
        print(f"Wrote JSON Schema to {args.output}")
    else:
        print(text)
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="fig2pptx",
        description="Convert AI-generated diagrams (Scene JSON, Draw.io, Mermaid, SVG, HTML, PNG/JPG) into editable, layout-verified native PPTX.",
    )
    p.add_argument("--version", action="version", version=f"fig2pptx {__version__}")

    sub = p.add_subparsers(dest="command", required=True)

    c = sub.add_parser(
        "convert",
        help="Convert Scene JSON, Draw.io, Mermaid, SVG, HTML, or PNG/JPG into editable PPTX",
    )
    c.add_argument("input", help="Path to input diagram (.svg, .html, .drawio, .mmd, .json, .png/.jpg)")
    c.add_argument("-o", "--output", help="Output .pptx path (default: <input_stem>.pptx)")
    c.add_argument(
        "--slide-mode",
        choices=["16:9", "match"],
        default=None,
        help="Slide aspect ratio: standard 16:9 widescreen (contain) or match canvas aspect ratio (default: preserve Scene JSON setting, or 16:9 for other formats)",
    )
    c.add_argument(
        "--bitmap-mode",
        choices=["hybrid", "overlay"],
        default="hybrid",
        help="For PNG/JPG inputs: 'hybrid' promotes native cards + transparent icons + OCR text; 'overlay' keeps text-erased canvas + OCR text",
    )
    c.add_argument(
        "--page-index",
        type=int,
        default=0,
        help="For multi-page Draw.io (.drawio) files: 0-based page index (default: 0)",
    )
    c.add_argument("--viewport-width", type=int, default=1600, help="Viewport width in px for HTML inputs")
    c.add_argument("--viewport-height", type=int, default=1000, help="Viewport height in px for HTML inputs")
    c.add_argument("--artifacts-dir", help="Directory for scene.json, quality report, and render PNGs")
    c.add_argument("--no-verify", action="store_true", help="Skip rendering and visual diff verification")
    c.add_argument("--max-repairs", type=int, default=3, help="Maximum closed-loop auto-repair rounds (>= 0)")
    c.add_argument(
        "--no-consolidate-icons",
        action="store_true",
        help="Disable small vector icon consolidation (applies to SVG and HTML inline SVGs)",
    )
    c.add_argument(
        "--standalone-text",
        action="store_true",
        help="Emit all texts as standalone textboxes instead of attaching labels to boxes (SVG and Bitmaps)",
    )
    c.set_defaults(func=_cmd_convert)

    d = sub.add_parser("doctor", help="Check local fonts, PowerPoint COM, LibreOffice, OCR, and browser availability")
    d.set_defaults(func=_cmd_doctor)

    f = sub.add_parser("formats", help="Show the 3-tier format -> parsing route -> editing strategy matrix")
    f.set_defaults(func=_cmd_formats)

    s = sub.add_parser("schema", help="Print or export the Scene Graph IR JSON Schema")
    s.add_argument("-o", "--output", help="Optional output file path")
    s.set_defaults(func=_cmd_schema)

    return p


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return int(args.func(args))


if __name__ == "__main__":
    raise SystemExit(main())

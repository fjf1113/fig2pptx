"""Headless Chromium/Edge SVG renderer for ground-truth reference PNGs."""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Optional

from PIL import Image


_CANDIDATE_BROWSERS = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
]


def find_browser_executable() -> Optional[Path]:
    for c in _CANDIDATE_BROWSERS:
        p = Path(c)
        if p.exists():
            return p
    for name in ("msedge", "google-chrome", "chromium", "chromium-browser", "chrome"):
        found = shutil.which(name)
        if found:
            return Path(found)
    return None


def render_svg_to_png(
    svg_path: str | Path,
    output_png: str | Path,
    width: int,
    height: int,
    background: str = "#FFFFFF",
    timeout_sec: int = 30,
) -> Path:
    """Render an SVG file at exact pixel dimensions using local headless Edge/Chrome."""
    browser = find_browser_executable()
    if browser is None:
        raise RuntimeError("No Chromium/Edge executable found for SVG reference rendering.")

    svg_p = Path(svg_path).resolve()
    out_p = Path(output_png).resolve()
    out_p.parent.mkdir(parents=True, exist_ok=True)

    svg_uri = svg_p.as_uri()
    html = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8"/>
<style>
  html, body {{
    margin: 0; padding: 0; width: {width}px; height: {height}px;
    overflow: hidden; background: {background};
  }}
  img {{
    display: block; width: {width}px; height: {height}px;
  }}
</style>
</head>
<body>
  <img src="{svg_uri}" width="{width}" height="{height}"/>
</body>
</html>
"""
    with tempfile.TemporaryDirectory(prefix="fig2pptx_svg_") as tmp:
        html_path = Path(tmp) / "render.html"
        html_path.write_text(html, encoding="utf-8")

        # Add small height buffer for headless viewport chrome then crop cleanly to exact WxH
        cmd = [
            str(browser),
            "--headless=new",
            "--disable-gpu",
            "--hide-scrollbars",
            "--force-device-scale-factor=1",
            "--no-first-run",
            "--no-default-browser-check",
            f"--window-size={width},{height + 160}",
            f"--screenshot={out_p}",
            html_path.as_uri(),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout_sec)
        if res.returncode != 0 or not out_p.exists():
            raise RuntimeError(
                f"Headless browser SVG render failed (code={res.returncode}): {res.stderr.strip()}"
            )

    # Crop exact top-left (width, height)
    with Image.open(out_p) as im:
        if im.size != (width, height):
            cropped = im.crop((0, 0, min(width, im.width), min(height, im.height)))
            cropped.save(out_p)
    return out_p


def render_html_to_png(
    html_path: str | Path,
    output_png: str | Path,
    width: int,
    height: int,
    timeout_sec: int = 30,
) -> Path:
    """Render an HTML file at exact viewport pixel dimensions using local headless Edge/Chrome."""
    browser = find_browser_executable()
    if browser is None:
        raise RuntimeError("No Chromium/Edge executable found for HTML reference rendering.")

    html_p = Path(html_path).resolve()
    out_p = Path(output_png).resolve()
    out_p.parent.mkdir(parents=True, exist_ok=True)

    cmd = [
        str(browser),
        "--headless=new",
        "--disable-gpu",
        "--disable-background-networking",
        "--hide-scrollbars",
        "--force-device-scale-factor=1",
        "--no-first-run",
        "--no-default-browser-check",
        "--virtual-time-budget=1500",
        f"--window-size={width},{height + 160}",
        f"--screenshot={out_p}",
        html_p.as_uri(),
    ]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout_sec)
    if res.returncode != 0 or not out_p.exists():
        raise RuntimeError(
            f"Headless browser HTML render failed (code={res.returncode}): {res.stderr.strip()}"
        )

    with Image.open(out_p) as im:
        if im.size != (width, height):
            cropped = im.crop((0, 0, min(width, im.width), min(height, im.height)))
            cropped.save(out_p)
    return out_p

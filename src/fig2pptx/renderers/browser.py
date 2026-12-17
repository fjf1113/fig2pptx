"""Headless Chromium/Edge offline SVG & HTML renderer for ground-truth reference PNGs."""

from __future__ import annotations

import re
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
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
]

# Strict offline CSP preventing external network fetches, remote images, remote fonts, and remote scripts
OFFLINE_CSP_META = (
    '<meta http-equiv="Content-Security-Policy" '
    "content=\"default-src 'self' 'unsafe-inline' data: blob:; "
    "img-src 'self' data: blob:; style-src 'self' 'unsafe-inline'; "
    "font-src 'self' data: blob:; script-src 'unsafe-inline'; "
    "connect-src 'none'; frame-src 'none';\"/>"
)

# Chromium network-stack offline flag blocking all non-loopback DNS resolution
OFFLINE_BROWSER_FLAGS = [
    "--headless=new",
    "--disable-gpu",
    "--disable-background-networking",
    "--host-resolver-rules=MAP * ~NOTFOUND , EXCLUDE localhost",
    "--hide-scrollbars",
    "--force-device-scale-factor=1",
    "--no-first-run",
    "--no-default-browser-check",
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


def inject_offline_html_guards(raw_html: str, base_dir: Path, extra_body_script: str = "") -> str:
    """Wrap raw HTML with <base href>, strict offline CSP, and strip external <script src=http...>."""
    # Remove external network <script src="http(s)://..."> tags so offline runs never attempt remote JS
    cleaned = re.sub(
        r'<script[^>]+src\s*=\s*["\']\s*(?:https?:)?//[^"\']+["\'][^>]*>\s*</script>',
        "",
        raw_html,
        flags=re.I | re.S,
    )
    base_uri = base_dir.resolve().as_uri().rstrip("/") + "/"
    head_inject = f'<base href="{base_uri}"/>{OFFLINE_CSP_META}'

    if re.search(r"<head[^>]*>", cleaned, flags=re.I):
        out = re.sub(
            r"(<head[^>]*>)", lambda m: m.group(1) + head_inject, cleaned, count=1, flags=re.I
        )
    else:
        out = head_inject + cleaned

    if extra_body_script:
        if re.search(r"</body\s*>", out, flags=re.I):
            out = re.sub(
                r"(</body\s*>)", lambda m: extra_body_script + m.group(1), out, count=1, flags=re.I
            )
        else:
            out = out + extra_body_script
    return out


def render_svg_to_png(
    svg_path: str | Path,
    output_png: str | Path,
    width: int,
    height: int,
    background: str = "#FFFFFF",
    timeout_sec: int = 30,
) -> Path:
    """Render an SVG file offline at exact pixel dimensions using local headless Edge/Chrome."""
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
{OFFLINE_CSP_META}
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

        cmd = [
            str(browser),
            *OFFLINE_BROWSER_FLAGS,
            f"--window-size={width},{height}",
            f"--screenshot={out_p}",
            html_path.as_uri(),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout_sec)
        if res.returncode != 0 or not out_p.exists():
            raise RuntimeError(
                f"Headless browser SVG render failed (code={res.returncode}): {res.stderr.strip()}"
            )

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
    """Render an HTML file offline at exact viewport pixel dimensions matching DOM extraction."""
    browser = find_browser_executable()
    if browser is None:
        raise RuntimeError("No Chromium/Edge executable found for HTML reference rendering.")

    html_p = Path(html_path).resolve()
    out_p = Path(output_png).resolve()
    out_p.parent.mkdir(parents=True, exist_ok=True)

    raw_html = html_p.read_text(encoding="utf-8", errors="replace")
    safe_html = inject_offline_html_guards(raw_html, base_dir=html_p.parent)

    with tempfile.TemporaryDirectory(prefix="fig2pptx_htmlref_") as tmp:
        probe_html = Path(tmp) / "render.html"
        probe_html.write_text(safe_html, encoding="utf-8")

        cmd = [
            str(browser),
            *OFFLINE_BROWSER_FLAGS,
            "--virtual-time-budget=1500",
            f"--window-size={width},{height}",
            f"--screenshot={out_p}",
            probe_html.as_uri(),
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

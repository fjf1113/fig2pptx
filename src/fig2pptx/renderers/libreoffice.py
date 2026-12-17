"""Cross-platform LibreOffice headless renderer fallback."""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path
from typing import Optional


def find_libreoffice() -> Optional[Path]:
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return Path(p)
    for c in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ):
        p = Path(c)
        if p.exists():
            return p
    return None


def render_pptx_via_libreoffice(
    pptx_path: str | Path,
    output_png: str | Path,
    timeout_sec: int = 60,
) -> Path:
    """Render PPTX slide 1 to PNG via LibreOffice headless."""
    soffice = find_libreoffice()
    if soffice is None:
        raise RuntimeError("LibreOffice (soffice) is not installed.")

    pptx_p = Path(pptx_path).resolve()
    out_p = Path(output_png).resolve()
    out_p.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="fig2pptx_lo_") as tmp:
        cmd = [
            str(soffice),
            "--headless",
            "--convert-to",
            "png",
            "--outdir",
            tmp,
            str(pptx_p),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout_sec)
        produced = Path(tmp) / f"{pptx_p.stem}.png"
        if res.returncode != 0 or not produced.exists():
            raise RuntimeError(
                f"LibreOffice render failed (code={res.returncode}): {res.stderr.strip()}"
            )
        shutil.copy2(produced, out_p)
    return out_p

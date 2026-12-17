#!/usr/bin/env python3
"""Self-contained skill entrypoint for fig2pptx.

This script intentionally avoids any relative import from outer repository paths
so the `skills/fig2pptx/` folder remains 100% portable when installed via
`npx skills add`.
"""

from __future__ import annotations

import shutil
import subprocess
import sys


def main() -> int:
    exe = shutil.which("fig2pptx")
    if exe:
        cmd = [exe, *sys.argv[1:]]
        return subprocess.call(cmd)

    # Fallback: try `python -m fig2pptx.cli` in the current Python environment
    try:
        import fig2pptx.cli as cli  # type: ignore[import-not-found]

        return int(cli.main(sys.argv[1:]))
    except ImportError:
        print(
            "[fig2pptx skill] The `fig2pptx` CLI package is not installed in this environment.\n"
            "Install it with:\n"
            "  pipx install 'fig2pptx[bitmap]'           # Core + offline PNG/JPG/WebP OCR\n"
            "  pip install 'fig2pptx[bitmap,windows]'    # Full features + Windows PowerPoint COM\n"
            "or from a local checkout:\n"
            "  pip install -e '<path-to-fig2pptx-repo>[bitmap,windows]'\n",
            file=sys.stderr,
        )
        return 127


if __name__ == "__main__":
    raise SystemExit(main())

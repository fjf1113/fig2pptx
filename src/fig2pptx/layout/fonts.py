"""Font family resolution and local font file lookup for Latin & East Asian text."""

from __future__ import annotations

import os
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Optional


@dataclass(frozen=True)
class FontPair:
    latin: str
    east_asia: str
    font_file_regular: Optional[Path] = None
    font_file_bold: Optional[Path] = None
    fallback_used: bool = False


# Canonical family name -> (regular filenames, bold filenames)
_FONT_FILE_CANDIDATES: dict[str, tuple[list[str], list[str]]] = {
    "microsoft yahei": (["msyh.ttc", "msyh.ttf"], ["msyhbd.ttc", "msyhbd.ttf"]),
    "微软雅黑": (["msyh.ttc", "msyh.ttf"], ["msyhbd.ttc", "msyhbd.ttf"]),
    "dengxian": (["Deng.ttf"], ["Dengb.ttf"]),
    "等线": (["Deng.ttf"], ["Dengb.ttf"]),
    "simhei": (["simhei.ttf"], ["simhei.ttf"]),
    "黑体": (["simhei.ttf"], ["simhei.ttf"]),
    "simsun": (["simsun.ttc", "simsun.ttf"], ["simsun.ttc", "simsun.ttf"]),
    "宋体": (["simsun.ttc", "simsun.ttf"], ["simsun.ttc", "simsun.ttf"]),
    "kaiti": (["simkai.ttf"], ["simkai.ttf"]),
    "楷体": (["simkai.ttf"], ["simkai.ttf"]),
    "arial": (["arial.ttf"], ["arialbd.ttf"]),
    "calibri": (["calibri.ttf"], ["calibrib.ttf"]),
    "segoe ui": (["segoeui.ttf"], ["segoeuib.ttf"]),
    "times new roman": (["times.ttf"], ["timesbd.ttf"]),
    "noto sans cjk sc": (
        ["NotoSansCJKsc-Regular.otf", "NotoSansSC-Regular.ttf", "msyh.ttc"],
        ["NotoSansCJKsc-Bold.otf", "NotoSansSC-Bold.ttf", "msyhbd.ttc"],
    ),
    "pingfang sc": (
        ["PingFang.ttc", "msyh.ttc"],
        ["PingFang.ttc", "msyhbd.ttc"],
    ),
    "source han sans sc": (
        ["SourceHanSansSC-Regular.otf", "msyh.ttc"],
        ["SourceHanSansSC-Bold.otf", "msyhbd.ttc"],
    ),
}

_CANONICAL_NAMES: dict[str, str] = {
    "microsoft yahei": "Microsoft YaHei",
    "微软雅黑": "Microsoft YaHei",
    "dengxian": "DengXian",
    "等线": "DengXian",
    "simhei": "SimHei",
    "黑体": "SimHei",
    "simsun": "SimSun",
    "宋体": "SimSun",
    "kaiti": "KaiTi",
    "楷体": "KaiTi",
    "arial": "Arial",
    "calibri": "Calibri",
    "segoe ui": "Segoe UI",
    "times new roman": "Times New Roman",
    "noto sans cjk sc": "Microsoft YaHei" if sys.platform == "win32" else "Noto Sans CJK SC",
    "pingfang sc": "Microsoft YaHei" if sys.platform == "win32" else "PingFang SC",
    "source han sans sc": "Microsoft YaHei" if sys.platform == "win32" else "Source Han Sans SC",
}

_CJK_FAMILIES = {
    "microsoft yahei",
    "微软雅黑",
    "dengxian",
    "等线",
    "simhei",
    "黑体",
    "simsun",
    "宋体",
    "kaiti",
    "楷体",
    "noto sans cjk sc",
    "pingfang sc",
    "source han sans sc",
}


def _system_font_dirs() -> list[Path]:
    dirs: list[Path] = []
    if sys.platform == "win32":
        windir = os.environ.get("WINDIR", r"C:\Windows")
        dirs.append(Path(windir) / "Fonts")
        local_appdata = os.environ.get("LOCALAPPDATA")
        if local_appdata:
            dirs.append(Path(local_appdata) / "Microsoft" / "Windows" / "Fonts")
    elif sys.platform == "darwin":
        dirs.extend([Path("/System/Library/Fonts"), Path("/Library/Fonts"), Path.home() / "Library/Fonts"])
    else:
        dirs.extend(
            [
                Path("/usr/share/fonts"),
                Path("/usr/local/share/fonts"),
                Path.home() / ".local/share/fonts",
            ]
        )
    return [d for d in dirs if d.exists()]


class FontResolver:
    """Resolve CSS font stacks to concrete PowerPoint Latin/EastAsia families and local font files."""

    def __init__(self) -> None:
        self._font_dirs = _system_font_dirs()
        self._file_index: dict[str, Path] = {}
        self._build_index()
        self._cache: dict[str, FontPair] = {}

    def _build_index(self) -> None:
        for d in self._font_dirs:
            try:
                # Recursively scan subdirectories (essential on Linux: /usr/share/fonts/truetype/...)
                for p in d.rglob("*"):
                    if p.is_file() and p.suffix.lower() in {".ttf", ".ttc", ".otf"}:
                        self._file_index.setdefault(p.name.lower(), p)
            except OSError:
                continue

    def _find_files(self, family_key: str) -> tuple[Optional[Path], Optional[Path]]:
        entry = _FONT_FILE_CANDIDATES.get(family_key)
        if not entry:
            return None, None
        reg_names, bold_names = entry
        reg = next((self._file_index[n.lower()] for n in reg_names if n.lower() in self._file_index), None)
        bold = next((self._file_index[n.lower()] for n in bold_names if n.lower() in self._file_index), None)
        return reg, bold or reg

    def resolve(self, css_font_family: Optional[str]) -> FontPair:
        raw = (css_font_family or "").strip()
        if raw in self._cache:
            return self._cache[raw]

        tokens = [
            t.strip().strip('"').strip("'").strip()
            for t in raw.split(",")
            if t.strip()
        ]

        ea_choice: Optional[str] = None
        latin_choice: Optional[str] = None
        reg_file: Optional[Path] = None
        bold_file: Optional[Path] = None
        fallback_used = False

        for tok in tokens:
            key = tok.lower()
            if key in {"sans-serif", "serif", "monospace", "system-ui"}:
                continue
            canonical = _CANONICAL_NAMES.get(key, tok)
            rf, bf = self._find_files(key)
            if key in _CJK_FAMILIES:
                if ea_choice is None:
                    ea_choice = canonical
                    if rf is not None:
                        reg_file, bold_file = rf, bf
                if latin_choice is None and canonical == "Microsoft YaHei":
                    # Microsoft YaHei handles both Latin and CJK consistently on Windows
                    latin_choice = canonical
            else:
                if latin_choice is None:
                    latin_choice = canonical
                if reg_file is None and rf is not None:
                    reg_file, bold_file = rf, bf

        if ea_choice is None:
            ea_choice = "Microsoft YaHei"
            fallback_used = True
        if latin_choice is None:
            latin_choice = ea_choice

        if reg_file is None:
            rf, bf = self._find_files(ea_choice.lower())
            if rf is not None:
                reg_file, bold_file = rf, bf
            else:
                rf, bf = self._find_files("microsoft yahei")
                reg_file, bold_file = rf, bf
                fallback_used = True

        pair = FontPair(
            latin=latin_choice,
            east_asia=ea_choice,
            font_file_regular=reg_file,
            font_file_bold=bold_file,
            fallback_used=fallback_used,
        )
        self._cache[raw] = pair
        return pair

    def find_file_for_family(self, family: str, bold: bool = False) -> Optional[Path]:
        rf, bf = self._find_files(family.lower().strip())
        return (bf or rf) if bold else rf


_DEFAULT_RESOLVER: Optional[FontResolver] = None


def default_font_resolver() -> FontResolver:
    global _DEFAULT_RESOLVER
    if _DEFAULT_RESOLVER is None:
        _DEFAULT_RESOLVER = FontResolver()
    return _DEFAULT_RESOLVER

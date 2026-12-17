"""Windows PowerPoint COM renderer and live text-layout telemetry collector."""

from __future__ import annotations

import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional


@dataclass
class ShapeTextTelemetry:
    name: str
    shape_id: int
    text: str
    paragraph_count: int
    rendered_line_count: int
    left_pt: float
    top_pt: float
    width_pt: float
    height_pt: float
    bound_width_pt: Optional[float] = None
    bound_height_pt: Optional[float] = None


@dataclass
class ComRenderResult:
    png_path: Path
    width_px: int
    height_px: int
    powerpoint_version: str = ""
    text_telemetry: list[ShapeTextTelemetry] = field(default_factory=list)


def is_powerpoint_available() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import win32com.client  # noqa: F401
        import winreg

        for hive in (winreg.HKEY_CLASSES_ROOT,):
            try:
                with winreg.OpenKey(hive, r"PowerPoint.Application\CLSID"):
                    return True
            except OSError:
                continue
        return False
    except Exception:
        return False


def render_pptx_via_powerpoint(
    pptx_path: str | Path,
    output_png: str | Path,
    slide_index: int = 1,
    width_px: int = 1920,
    height_px: int = 1080,
    collect_telemetry: bool = True,
) -> ComRenderResult:
    """Export a slide to PNG using native Microsoft PowerPoint COM and read live text layout metrics."""
    if sys.platform != "win32":
        raise RuntimeError("PowerPoint COM rendering is only supported on Windows.")

    import pythoncom
    import win32com.client

    pptx_p = Path(pptx_path).resolve()
    out_p = Path(output_png).resolve()
    out_p.parent.mkdir(parents=True, exist_ok=True)

    pythoncom.CoInitialize()
    app = None
    prs = None
    created_app = False
    prev_display_alerts = None
    try:
        try:
            app = win32com.client.GetActiveObject("PowerPoint.Application")
        except Exception:
            app = win32com.client.DispatchEx("PowerPoint.Application")
            created_app = True

        # Save and temporarily suppress alerts; restored in finally when reusing user's instance
        try:
            prev_display_alerts = app.DisplayAlerts
            app.DisplayAlerts = 1  # ppAlertsNone
        except Exception:
            prev_display_alerts = None

        version = str(getattr(app, "Version", ""))
        # Open(FileName, ReadOnly=True, Untitled=False, WithWindow=False)
        prs = app.Presentations.Open(str(pptx_p), True, False, False)
        slide = prs.Slides(slide_index)
        slide.Export(str(out_p), "PNG", int(width_px), int(height_px))

        telemetry: list[ShapeTextTelemetry] = []
        if collect_telemetry:
            for shape in slide.Shapes:
                try:
                    if not shape.HasTextFrame:
                        continue
                    tf2 = shape.TextFrame2
                    if not tf2.HasText:
                        continue
                    tr = tf2.TextRange
                    raw_text = str(tr.Text or "")
                    if not raw_text.strip():
                        continue
                    p_count = int(tr.Paragraphs().Count)
                    l_count = int(tr.Lines().Count)
                    bw = None
                    bh = None
                    try:
                        bw = float(tr.BoundWidth)
                        bh = float(tr.BoundHeight)
                    except Exception:
                        pass
                    telemetry.append(
                        ShapeTextTelemetry(
                            name=str(shape.Name),
                            shape_id=int(shape.Id),
                            text=raw_text,
                            paragraph_count=p_count,
                            rendered_line_count=l_count,
                            left_pt=float(shape.Left),
                            top_pt=float(shape.Top),
                            width_pt=float(shape.Width),
                            height_pt=float(shape.Height),
                            bound_width_pt=bw,
                            bound_height_pt=bh,
                        )
                    )
                except Exception:
                    continue

        return ComRenderResult(
            png_path=out_p,
            width_px=width_px,
            height_px=height_px,
            powerpoint_version=version,
            text_telemetry=telemetry,
        )
    finally:
        if prs is not None:
            try:
                prs.Close()
            except Exception:
                pass
        if created_app and app is not None:
            try:
                app.Quit()
            except Exception:
                pass
        elif app is not None and prev_display_alerts is not None:
            try:
                app.DisplayAlerts = prev_display_alerts
            except Exception:
                pass
        pythoncom.CoUninitialize()

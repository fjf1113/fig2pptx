"""Pydantic models for the fig2pptx Scene Graph IR (v0.1)."""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any, Literal, Optional

from pydantic import BaseModel, Field, PrivateAttr, field_validator, model_validator

_HEX_COLOR_RE = re.compile(r"^#?([0-9A-Fa-f]{3}|[0-9A-Fa-f]{6}|[0-9A-Fa-f]{8})$")


def normalize_hex_color(value: str, fallback: Optional[str] = None) -> str:
    """Normalize #RGB / #RRGGBB / #RRGGBBAA into strict 6-digit #RRGGBB for DrawingML."""
    s = (value or "").strip()
    m = _HEX_COLOR_RE.match(s)
    if not m:
        if fallback is not None:
            return fallback
        raise ValueError(f"Invalid hex color '{value}'; expected #RGB or #RRGGBB")
    h = m.group(1).upper()
    if len(h) == 3:
        h = "".join(ch * 2 for ch in h)
    elif len(h) == 8:
        h = h[:6]
    return f"#{h}"


class FillStyle(BaseModel):
    color: str = Field(..., description="Hex color such as #FFFFFF")
    opacity: float = Field(1.0, ge=0.0, le=1.0)

    @field_validator("color")
    @classmethod
    def _validate_color(cls, v: str) -> str:
        return normalize_hex_color(v)


class StrokeStyle(BaseModel):
    color: str = Field(..., description="Hex color such as #1258A6")
    widthPx: float = Field(1.5, ge=0.0)
    opacity: float = Field(1.0, ge=0.0, le=1.0)
    dashArray: Optional[list[float]] = None
    lineCap: Literal["flat", "round", "square"] = "flat"
    lineJoin: Literal["miter", "round", "bevel"] = "miter"

    @field_validator("color")
    @classmethod
    def _validate_color(cls, v: str) -> str:
        return normalize_hex_color(v)


class ShadowStyle(BaseModel):
    dx: float = 0.0
    dy: float = 2.0
    blur: float = 4.0
    color: str = "#163A63"
    opacity: float = Field(0.15, ge=0.0, le=1.0)

    @field_validator("color")
    @classmethod
    def _validate_color(cls, v: str) -> str:
        return normalize_hex_color(v)


class TextRun(BaseModel):
    content: str
    fontEastAsia: str = "Microsoft YaHei"
    fontLatin: str = "Microsoft YaHei"
    fontSizePx: float = Field(16.0, gt=0.0)
    bold: bool = False
    italic: bool = False
    color: str = "#111111"
    opacity: float = Field(1.0, ge=0.0, le=1.0)

    @field_validator("color")
    @classmethod
    def _validate_color(cls, v: str) -> str:
        return normalize_hex_color(v)


class TextParagraph(BaseModel):
    runs: list[TextRun] = Field(default_factory=list)
    align: Literal["left", "center", "right"] = "center"
    spaceBeforePx: float = 0.0
    spaceAfterPx: float = 0.0
    lineHeightPx: Optional[float] = None

    @property
    def plain_text(self) -> str:
        return "".join(r.content for r in self.runs)


class TextBlock(BaseModel):
    paragraphs: list[TextParagraph] = Field(default_factory=list)
    verticalAlign: Literal["top", "middle", "bottom"] = "middle"
    wrap: bool = False
    expectedLines: Optional[int] = Field(
        default=None,
        ge=1,
        description="Optional expected visual line count (e.g. from browser DOM Range.getClientRects)",
    )
    insetPx: tuple[float, float, float, float] = (4.0, 2.0, 4.0, 2.0)
    anchorX: Optional[float] = None
    baselineY: Optional[float] = None

    @property
    def plain_text(self) -> str:
        return "\n".join(p.plain_text for p in self.paragraphs)


class VectorSubPath(BaseModel):
    """A single DrawingML-ready path expressed in canvas px coordinates.

    Each command is a list:
    - ["M", x, y]
    - ["L", x, y]
    - ["C", cx1, cy1, cx2, cy2, x, y]
    - ["Z"]
    """

    commands: list[list[Any]] = Field(default_factory=list)
    closed: bool = False
    fill: Optional[FillStyle] = None
    stroke: Optional[StrokeStyle] = None


class SourceMeta(BaseModel):
    kind: Literal["scene_json", "svg", "html", "drawio", "mermaid", "bitmap"] = "scene_json"
    sourceId: Optional[str] = None
    sourceTag: Optional[str] = None
    confidence: float = Field(1.0, ge=0.0, le=1.0)


class CanvasSpec(BaseModel):
    width: float = Field(1600.0, gt=0.0)
    height: float = Field(1000.0, gt=0.0)
    unit: Literal["px"] = "px"
    background: str = "#FFFFFF"
    slideMode: Literal["16:9", "match"] = "16:9"
    slideWidthIn: Optional[float] = Field(default=None, ge=1.0, le=56.0)
    slideHeightIn: Optional[float] = Field(default=None, ge=1.0, le=56.0)

    @field_validator("background")
    @classmethod
    def _validate_bg(cls, v: str) -> str:
        return normalize_hex_color(v)


class SceneNode(BaseModel):
    id: str
    type: Literal[
        "rect",
        "roundRect",
        "ellipse",
        "circle",
        "diamond",
        "cylinder",
        "hexagon",
        "parallelogram",
        "text",
        "vector",
        "image",
    ]
    role: str = "node"
    bbox: tuple[float, float, float, float] = Field(
        ..., description="[x, y, width, height] in canvas px"
    )
    sourceBBox: Optional[tuple[float, float, float, float]] = None
    z: int = 0
    groupId: Optional[str] = None
    parentId: Optional[str] = None
    cornerRadiusPx: Optional[float] = None
    rotationDeg: float = 0.0
    fill: Optional[FillStyle] = None
    stroke: Optional[StrokeStyle] = None
    shadow: Optional[ShadowStyle] = None
    text: Optional[TextBlock] = None
    vectorPaths: Optional[list[VectorSubPath]] = None
    imagePath: Optional[str] = None
    source: SourceMeta = Field(default_factory=SourceMeta)
    editPolicy: Literal["native", "hybrid", "raster", "review"] = "native"
    notes: list[str] = Field(default_factory=list)

    @model_validator(mode="after")
    def _preserve_source_bbox(self) -> "SceneNode":
        if self.sourceBBox is None:
            self.sourceBBox = self.bbox
        return self


class SceneEdge(BaseModel):
    id: str
    fromNode: Optional[str] = None
    toNode: Optional[str] = None
    fromPort: Optional[Literal["top", "right", "bottom", "left", "center"]] = None
    toPort: Optional[Literal["top", "right", "bottom", "left", "center"]] = None
    points: list[tuple[float, float]] = Field(default_factory=list)
    cubicSegments: Optional[
        list[tuple[float, float, float, float, float, float, float, float]]
    ] = None
    routing: Literal["straight", "elbow", "polyline", "curved"] = "straight"
    z: int = 0
    stroke: StrokeStyle = Field(default_factory=lambda: StrokeStyle(color="#1258A6", widthPx=2.0))
    startArrow: Literal["none", "triangle", "stealth", "arrow", "oval"] = "none"
    endArrow: Literal["none", "triangle", "stealth", "arrow", "oval"] = "none"
    arrowScale: Literal["sm", "med", "lg"] = "med"
    source: SourceMeta = Field(default_factory=SourceMeta)
    editPolicy: Literal["native", "raster", "review"] = "native"
    notes: list[str] = Field(default_factory=list)


class SceneGraph(BaseModel):
    schemaVersion: str = "0.1"
    title: Optional[str] = None
    description: Optional[str] = None
    canvas: CanvasSpec = Field(default_factory=CanvasSpec)
    nodes: list[SceneNode] = Field(default_factory=list)
    edges: list[SceneEdge] = Field(default_factory=list)
    metadata: dict[str, Any] = Field(default_factory=dict)
    _trusted_resource_roots: list[Path] = PrivateAttr(default_factory=list)

    def to_json(self, indent: int = 2) -> str:
        return self.model_dump_json(indent=indent, exclude_none=True)

    def save(self, path: str | Path) -> Path:
        p = Path(path)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(self.to_json(indent=2), encoding="utf-8")
        return p

    @classmethod
    def load(cls, path: str | Path) -> "SceneGraph":
        p = Path(path).resolve()
        data = json.loads(p.read_text(encoding="utf-8"))
        scene = cls.model_validate(data)
        # Bind trusted resource root & sourceFile to the actual loaded file, never untrusted JSON fields
        scene._trusted_resource_roots = [p.parent]
        scene.metadata["sourceFile"] = str(p)
        return scene

    @classmethod
    def export_json_schema(cls) -> dict[str, Any]:
        return cls.model_json_schema()

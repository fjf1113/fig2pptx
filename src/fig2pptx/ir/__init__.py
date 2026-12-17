"""Scene Graph Intermediate Representation (IR) for fig2pptx."""

from fig2pptx.ir.schema import (
    CanvasSpec,
    FillStyle,
    SceneEdge,
    SceneGraph,
    SceneNode,
    ShadowStyle,
    SourceMeta,
    StrokeStyle,
    TextBlock,
    TextParagraph,
    TextRun,
    VectorSubPath,
)
from fig2pptx.ir.validator import ValidationIssue, ValidationResult, validate_scene

__all__ = [
    "CanvasSpec",
    "FillStyle",
    "SceneEdge",
    "SceneGraph",
    "SceneNode",
    "ShadowStyle",
    "SourceMeta",
    "StrokeStyle",
    "TextBlock",
    "TextParagraph",
    "TextRun",
    "VectorSubPath",
    "ValidationIssue",
    "ValidationResult",
    "validate_scene",
]

"""Structural and semantic validator for SceneGraph IR."""

from __future__ import annotations

from dataclasses import dataclass, field
from typing import Literal

from fig2pptx.ir.schema import SceneGraph


@dataclass
class ValidationIssue:
    severity: Literal["error", "warning"]
    code: str
    message: str
    object_id: str | None = None


@dataclass
class ValidationResult:
    valid: bool
    issues: list[ValidationIssue] = field(default_factory=list)

    @property
    def errors(self) -> list[ValidationIssue]:
        return [i for i in self.issues if i.severity == "error"]

    @property
    def warnings(self) -> list[ValidationIssue]:
        return [i for i in self.issues if i.severity == "warning"]


def validate_scene(scene: SceneGraph) -> ValidationResult:
    issues: list[ValidationIssue] = []

    seen_ids: set[str] = set()
    node_ids: set[str] = set()

    cw = scene.canvas.width
    ch = scene.canvas.height

    for node in scene.nodes:
        if node.id in seen_ids:
            issues.append(
                ValidationIssue("error", "DUPLICATE_ID", f"Duplicate object id '{node.id}'", node.id)
            )
        seen_ids.add(node.id)
        node_ids.add(node.id)

        x, y, w, h = node.bbox
        if w < 0 or h < 0:
            issues.append(
                ValidationIssue(
                    "error",
                    "NEGATIVE_BBOX",
                    f"Node '{node.id}' has negative dimension ({w}, {h})",
                    node.id,
                )
            )

        # Out-of-canvas check (allow small 20px bleed for arrows/shadows)
        margin = 20.0
        if x + w < -margin or y + h < -margin or x > cw + margin or y > ch + margin:
            issues.append(
                ValidationIssue(
                    "warning",
                    "OUT_OF_CANVAS",
                    f"Node '{node.id}' bbox {node.bbox} falls outside canvas ({cw}x{ch})",
                    node.id,
                )
            )

        if node.type == "image" and not node.imagePath:
            issues.append(
                ValidationIssue("error", "MISSING_IMAGE", f"Image node '{node.id}' has no imagePath", node.id)
            )

        if node.type == "vector" and not node.vectorPaths:
            issues.append(
                ValidationIssue("error", "EMPTY_VECTOR", f"Vector node '{node.id}' has no vectorPaths", node.id)
            )

    for node in scene.nodes:
        if node.parentId and node.parentId not in node_ids:
            issues.append(
                ValidationIssue(
                    "error",
                    "BROKEN_PARENT_REF",
                    f"Node '{node.id}' references missing parentId '{node.parentId}'",
                    node.id,
                )
            )

    for edge in scene.edges:
        if edge.id in seen_ids:
            issues.append(
                ValidationIssue("error", "DUPLICATE_ID", f"Duplicate object id '{edge.id}'", edge.id)
            )
        seen_ids.add(edge.id)

        if edge.fromNode and edge.fromNode not in node_ids:
            issues.append(
                ValidationIssue(
                    "error",
                    "BROKEN_EDGE_REF",
                    f"Edge '{edge.id}' references missing fromNode '{edge.fromNode}'",
                    edge.id,
                )
            )
        if edge.toNode and edge.toNode not in node_ids:
            issues.append(
                ValidationIssue(
                    "error",
                    "BROKEN_EDGE_REF",
                    f"Edge '{edge.id}' references missing toNode '{edge.toNode}'",
                    edge.id,
                )
            )
        if len(edge.points) < 2 and not edge.cubicSegments:
            issues.append(
                ValidationIssue(
                    "error",
                    "EMPTY_EDGE_GEOMETRY",
                    f"Edge '{edge.id}' must define at least 2 points or cubicSegments",
                    edge.id,
                )
            )

    # Anti-full-slide-raster check: warn if single raster image covers >90% canvas with no text nodes
    text_node_count = sum(1 for n in scene.nodes if n.text and n.text.plain_text.strip())
    for node in scene.nodes:
        if node.type == "image" and node.bbox[2] * node.bbox[3] > 0.9 * cw * ch and text_node_count == 0:
            issues.append(
                ValidationIssue(
                    "error",
                    "FULL_SLIDE_RASTER_VIOLATION",
                    f"Node '{node.id}' covers >90% of canvas as a flat image with no editable text",
                    node.id,
                )
            )

    has_errors = any(i.severity == "error" for i in issues)
    return ValidationResult(valid=not has_errors, issues=issues)

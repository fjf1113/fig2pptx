"""Structural, semantic, and resource-boundary validator for SceneGraph IR."""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path
from typing import Literal, Optional, Sequence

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


def is_unc_path(raw: str) -> bool:
    s = raw.strip()
    return s.startswith("\\\\") or s.startswith("//")


def resolve_safe_resource_path(
    raw_path: str,
    base_dir: Optional[Path] = None,
    allowed_roots: Optional[Sequence[Path]] = None,
) -> tuple[Optional[Path], Optional[str]]:
    """Resolve an image/resource path safely against base_dir and allowed_roots.

    Returns (resolved_path, error_code_and_msg).
    """
    if not raw_path or not raw_path.strip():
        return None, "Empty resource path"
    if is_unc_path(raw_path):
        return None, f"UNC network path is forbidden in offline mode: '{raw_path}'"

    p = Path(raw_path)
    if not p.is_absolute() and base_dir is not None:
        p = base_dir / p
    try:
        resolved = p.resolve()
    except OSError as exc:
        return None, f"Failed to resolve resource path '{raw_path}': {exc}"

    if allowed_roots:
        roots = [r.resolve() for r in allowed_roots]
        inside = False
        for r in roots:
            try:
                resolved.relative_to(r)
                inside = True
                break
            except ValueError:
                continue
        if not inside:
            return None, (
                f"Resource path '{raw_path}' resolves to '{resolved}', "
                f"outside allowed roots {[str(r) for r in roots]}"
            )
    return resolved, None


def validate_scene(
    scene: SceneGraph,
    base_dir: Optional[Path] = None,
    allowed_roots: Optional[Sequence[Path]] = None,
    check_files_exist: bool = False,
) -> ValidationResult:
    issues: list[ValidationIssue] = []

    seen_ids: set[str] = set()
    node_ids: set[str] = set()

    cw = scene.canvas.width
    ch = scene.canvas.height

    eff_base = base_dir
    if eff_base is None and scene.metadata.get("sourceFile"):
        try:
            eff_base = Path(str(scene.metadata["sourceFile"])).resolve().parent
        except OSError:
            eff_base = None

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

        if node.type == "image":
            if not node.imagePath:
                issues.append(
                    ValidationIssue("error", "MISSING_IMAGE", f"Image node '{node.id}' has no imagePath", node.id)
                )
            else:
                resolved, err = resolve_safe_resource_path(
                    node.imagePath, base_dir=eff_base, allowed_roots=allowed_roots
                )
                if err is not None:
                    issues.append(
                        ValidationIssue("error", "SECURITY_PATH_OUT_OF_BOUNDS", err, node.id)
                    )
                elif check_files_exist and resolved is not None and not resolved.exists():
                    issues.append(
                        ValidationIssue(
                            "error",
                            "MISSING_IMAGE_FILE",
                            f"Image node '{node.id}' file does not exist: '{resolved}'",
                            node.id,
                        )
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

    # Anti-full-slide-raster check: reject flat full-canvas image with zero actually-exported editable text.
    # Note: image/vector nodes do not emit textboxes in exporters/pptx.py, so exclude them from text count.
    text_node_count = sum(
        1
        for n in scene.nodes
        if n.type not in ("image", "vector") and n.text and n.text.plain_text.strip()
    )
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

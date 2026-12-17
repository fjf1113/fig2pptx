"""Scene Graph JSON direct importer (lossless AI-native diagram input)."""

from __future__ import annotations

from pathlib import Path
from typing import Literal, Optional

from fig2pptx.ir.schema import SceneGraph
from fig2pptx.ir.validator import validate_scene


def load_scene_json(
    path: str | Path,
    strict: bool = False,
    slide_mode: Optional[Literal["16:9", "match"]] = None,
) -> SceneGraph:
    p = Path(path).resolve()
    scene = SceneGraph.load(p)
    # Never trust attacker-supplied metadata.sourceFile to override the loaded path boundary
    scene.metadata["sourceFile"] = str(p)
    scene._trusted_resource_roots = [p.parent]
    if slide_mode is not None:
        scene.canvas.slideMode = slide_mode
    result = validate_scene(scene, base_dir=p.parent, allowed_roots=[p.parent])
    sec_errors = [e for e in result.errors if e.code == "SECURITY_PATH_OUT_OF_BOUNDS"]
    if sec_errors:
        msgs = "; ".join(f"[{e.code}] {e.message}" for e in sec_errors)
        raise ValueError(f"Blocked unsafe resource path in Scene Graph JSON ({p}): {msgs}")
    if strict and not result.valid:
        msgs = "; ".join(f"[{e.code}] {e.message}" for e in result.errors)
        raise ValueError(f"Invalid Scene Graph JSON ({p}): {msgs}")
    return scene

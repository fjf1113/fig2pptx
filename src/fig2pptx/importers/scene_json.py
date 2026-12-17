"""Scene Graph JSON direct importer (lossless AI-native diagram input)."""

from __future__ import annotations

from pathlib import Path

from fig2pptx.ir.schema import SceneGraph
from fig2pptx.ir.validator import validate_scene


def load_scene_json(path: str | Path, strict: bool = False) -> SceneGraph:
    scene = SceneGraph.load(path)
    result = validate_scene(scene)
    if strict and not result.valid:
        msgs = "; ".join(f"[{e.code}] {e.message}" for e in result.errors)
        raise ValueError(f"Invalid Scene Graph JSON ({path}): {msgs}")
    return scene

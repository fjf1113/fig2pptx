"""Scene Graph JSON direct importer (lossless AI-native diagram input)."""

from __future__ import annotations

from pathlib import Path
from typing import Literal, Optional

from fig2pptx.ir.schema import SceneGraph
from fig2pptx.ir.validator import validate_scene


def load_scene_json(
    path: str | Path,
    slide_mode: Optional[Literal["16:9", "match"]] = None,
    strict: bool = False,
) -> SceneGraph:
    p = Path(path).resolve()
    scene = SceneGraph.load(p)
    scene.metadata.setdefault("sourceFile", str(p))
    if slide_mode is not None:
        scene.canvas.slideMode = slide_mode
    result = validate_scene(scene, base_dir=p.parent, allowed_roots=[p.parent])
    if strict and not result.valid:
        msgs = "; ".join(f"[{e.code}] {e.message}" for e in result.errors)
        raise ValueError(f"Invalid Scene Graph JSON ({p}): {msgs}")
    return scene

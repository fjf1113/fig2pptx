"""Unit tests for Scene Graph IR schema, validation, and font/path math."""

from pathlib import Path

from fig2pptx.ir.schema import (
    CanvasSpec,
    SceneEdge,
    SceneGraph,
    SceneNode,
)
from fig2pptx.ir.validator import validate_scene
from fig2pptx.layout.svg_path import Affine2D, parse_svg_path, parse_transform, path_bbox
from fig2pptx.layout.text_metrics import measure_text_px


def test_example_scene_json_valid() -> None:
    example = Path(__file__).resolve().parents[1] / "skills" / "fig2pptx" / "assets" / "example-scene.json"
    scene = SceneGraph.load(example)
    res = validate_scene(scene)
    assert res.valid, [i.message for i in res.errors]
    assert len(scene.nodes) == 5
    assert len(scene.edges) == 4


def test_validator_catches_broken_edge_and_full_slide_raster() -> None:
    scene = SceneGraph(
        canvas=CanvasSpec(width=1000, height=600),
        nodes=[
            SceneNode(
                id="bg-img",
                type="image",
                bbox=(0, 0, 1000, 600),
                imagePath="fake.png",
            )
        ],
        edges=[
            SceneEdge(
                id="e1",
                fromNode="missing-a",
                toNode="missing-b",
                points=[(0, 0), (100, 100)],
            )
        ],
    )
    res = validate_scene(scene)
    codes = {i.code for i in res.errors}
    assert not res.valid
    assert "BROKEN_EDGE_REF" in codes
    assert "FULL_SLIDE_RASTER_VIOLATION" in codes


def test_svg_path_arc_and_transform() -> None:
    t = parse_transform("translate(40 386) scale(2)")
    assert isinstance(t, Affine2D)
    cmds, closed = parse_svg_path("M14 2v6a2 2 0 0 0 .245.96L20 20Z", transform=t)
    assert closed
    assert any(c[0] == "C" for c in cmds)
    bx, by, bw, bh = path_bbox(cmds)
    assert bx >= 67.0
    assert by >= 389.0
    assert bw > 5.0 and bh > 10.0


def test_svg_path_inserts_moveto_after_close() -> None:
    cmds, closed = parse_svg_path("m19 8 3 8a5 5 0 0 1-6 0zV7")
    assert closed
    z_idx = next(i for i, c in enumerate(cmds) if c[0] == "Z")
    assert cmds[z_idx + 1][0] == "M"
    assert cmds[z_idx + 2][0] == "L"


def test_cjk_latin_font_metrics() -> None:
    m = measure_text_px("scRNA-seq 单细胞测序 37℃", font_size_px=24.0, bold=True)
    assert m.width_px > 120.0
    assert m.height_px > 20.0
    assert len(m.missing_chars) == 0

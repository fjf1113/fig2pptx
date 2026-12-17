"""Integration tests for V0.2 hybrid bitmap (PNG / JPG / WebP -> editable PPTX) importer."""

import importlib.util
from pathlib import Path

import pytest

from fig2pptx.exporters.pptx import export_pptx
from fig2pptx.importers import import_diagram
from fig2pptx.ir.validator import validate_scene
from fig2pptx.quality.inspector import check_pptx_package_integrity

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"
BANANA_JPG = EXAMPLES / "protein_drug_discovery_banana.jpg"
BANANA_WEBP = EXAMPLES / "protein_drug_discovery_banana.webp"
BIO_RASTER_PNG = EXAMPLES / "single_cell_multiomics_raster.png"

HAS_BITMAP_DEPS = bool(importlib.util.find_spec("cv2")) and bool(
    importlib.util.find_spec("rapidocr_onnxruntime")
)


@pytest.mark.skipif(not HAS_BITMAP_DEPS, reason="rapidocr-onnxruntime / cv2 not installed")
def test_nano_banana_jpg_and_webp_hybrid(tmp_path: Path) -> None:
    for img_file in (BANANA_JPG, BANANA_WEBP):
        scene = import_diagram(img_file, bitmap_mode="hybrid", assets_dir=tmp_path / f"assets_{img_file.suffix[1:]}")
        val = validate_scene(scene)
        assert val.valid, [e.message for e in val.errors]
        assert scene.metadata["ocrDetections"] >= 8

        out_pptx = tmp_path / f"banana_{img_file.suffix[1:]}.pptx"
        saved, stats, _ = export_pptx(scene, out_pptx)
        assert saved.exists()
        pkg_ok, unique_ids, errs = check_pptx_package_integrity(saved)
        assert pkg_ok, errs
        assert unique_ids
        assert stats.native_text_objects >= 6


@pytest.mark.skipif(not HAS_BITMAP_DEPS, reason="rapidocr-onnxruntime / cv2 not installed")
def test_png_hybrid_and_overlay_modes(tmp_path: Path) -> None:
    scene_hyb = import_diagram(BIO_RASTER_PNG, bitmap_mode="hybrid", assets_dir=tmp_path / "hyb_assets")
    assert validate_scene(scene_hyb).valid
    assert scene_hyb.metadata["promotedCards"] >= 6

    scene_ovl = import_diagram(BIO_RASTER_PNG, bitmap_mode="overlay", assets_dir=tmp_path / "ovl_assets")
    assert validate_scene(scene_ovl).valid
    assert scene_ovl.metadata["promotedCards"] == 0

    saved, _, _ = export_pptx(scene_hyb, tmp_path / "bio_png_hyb.pptx")
    assert check_pptx_package_integrity(saved)[0]

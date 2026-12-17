"""Integration tests for SVG importer and PPTX exporter on public Biology SVG example."""

from pathlib import Path

from fig2pptx.exporters.pptx import export_pptx
from fig2pptx.importers.svg import import_svg
from fig2pptx.ir.validator import validate_scene
from fig2pptx.quality.inspector import check_pptx_package_integrity

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"
BIO_SVG = EXAMPLES / "single_cell_multiomics.svg"


def test_import_and_export_biology_svg_with_consolidated_icons(tmp_path: Path) -> None:
    scene = import_svg(BIO_SVG, consolidate_icons=True)
    val = validate_scene(scene)
    assert val.valid, [e.message for e in val.errors]

    all_text = "\n".join(n.text.plain_text for n in scene.nodes if n.text)
    assert "单细胞多组学联合分析" in all_text
    assert "scRNA-seq" in all_text
    assert "Cellxgene" in all_text

    icon_nodes = [n for n in scene.nodes if n.role == "icon" and n.type == "vector"]
    assert len(icon_nodes) == 8
    assert len(scene.edges) >= 9

    out_pptx = tmp_path / "bio_multiomics.pptx"
    saved, stats, _ = export_pptx(scene, out_pptx)
    assert saved.exists()
    pkg_ok, unique_ids, errs = check_pptx_package_integrity(saved)
    assert pkg_ok, errs
    assert unique_ids
    assert stats.native_vectors == 8
    assert stats.bound_connectors >= 7
    assert stats.raster_images == 0

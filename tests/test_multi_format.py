"""Integration tests for V0.3 Draw.io, Mermaid, and HTML importers on CS & Biology examples."""

import base64
import urllib.parse
import zlib
from pathlib import Path

from fig2pptx.exporters.pptx import export_pptx
from fig2pptx.importers import import_diagram
from fig2pptx.ir.validator import validate_scene
from fig2pptx.quality.inspector import check_pptx_package_integrity

EXAMPLES = Path(__file__).resolve().parents[1] / "examples"


def test_drawio_uncompressed_and_compressed(tmp_path: Path) -> None:
    dio_file = EXAMPLES / "cloud_microservices.drawio"
    scene = import_diagram(dio_file)
    val = validate_scene(scene)
    assert val.valid, [e.message for e in val.errors]

    node_types = {n.type for n in scene.nodes}
    assert "diamond" in node_types
    assert "cylinder" in node_types
    assert "roundRect" in node_types
    assert len(scene.edges) == 5

    out_pptx = tmp_path / "drawio_out.pptx"
    saved, stats, _ = export_pptx(scene, out_pptx)
    pkg_ok, unique_ids, errs = check_pptx_package_integrity(saved)
    assert pkg_ok, errs
    assert unique_ids
    assert stats.bound_connectors >= 4

    # Deflate+base64 compressed <diagram> payload (Draw.io desktop default)
    raw_xml = dio_file.read_text(encoding="utf-8")
    inner_start = raw_xml.index("<mxGraphModel")
    inner_end = raw_xml.index("</mxGraphModel>") + len("</mxGraphModel>")
    inner = raw_xml[inner_start:inner_end]
    encoded = urllib.parse.quote(inner)
    comp = zlib.compressobj(zlib.Z_DEFAULT_COMPRESSION, zlib.DEFLATED, -15)
    deflated = comp.compress(encoded.encode("utf-8")) + comp.flush()
    b64 = base64.b64encode(deflated).decode("ascii")

    comp_dio = tmp_path / "compressed.drawio"
    comp_dio.write_text(f'<mxfile><diagram name="P1">{b64}</diagram></mxfile>', encoding="utf-8")
    scene2 = import_diagram(comp_dio)
    assert len(scene2.nodes) == len(scene.nodes)
    assert len(scene2.edges) == len(scene.edges)


def test_mermaid_flowchart_and_sequence(tmp_path: Path) -> None:
    mmd_file = EXAMPLES / "crispr_gene_editing.mmd"
    scene = import_diagram(mmd_file)
    val = validate_scene(scene)
    assert val.valid, [e.message for e in val.errors]

    node_types = {n.type for n in scene.nodes}
    assert "diamond" in node_types
    assert "cylinder" in node_types
    assert any(n.role == "panel" for n in scene.nodes)
    assert len(scene.edges) == 6

    out_pptx = tmp_path / "mmd_flow.pptx"
    saved, stats, _ = export_pptx(scene, out_pptx)
    pkg_ok, unique_ids, errs = check_pptx_package_integrity(saved)
    assert pkg_ok, errs
    assert unique_ids
    assert stats.bound_connectors >= 4

    seq_mmd = tmp_path / "oauth2_seq.mmd"
    seq_mmd.write_text(
        """sequenceDiagram
        participant C as Client App
        participant G as OAuth2 Auth Server
        participant R as Resource API
        C->>G: Authorization Code + PKCE Verifier
        G-->>C: Signed JWT Access Token
        C->>R: Bearer JWT Request
        Note over C,R: Zero-Trust mTLS & Scope Validation
        """,
        encoding="utf-8",
    )
    seq_scene = import_diagram(seq_mmd)
    assert validate_scene(seq_scene).valid
    saved_seq, _, _ = export_pptx(seq_scene, tmp_path / "seq.pptx")
    assert check_pptx_package_integrity(saved_seq)[0]


def test_html_importer_with_inline_svg_icons(tmp_path: Path) -> None:
    html_file = EXAMPLES / "distributed_llm_stack.html"
    scene = import_diagram(html_file, viewport_width=1440, viewport_height=810)
    val = validate_scene(scene)
    assert val.valid, [e.message for e in val.errors]

    all_text = "\n".join(n.text.plain_text for n in scene.nodes if n.text)
    assert "大模型分布式训练与高吞吐推理技术栈" in all_text
    assert "FlashAttention-3" in all_text
    assert any(n.type == "vector" for n in scene.nodes)

    out_pptx = tmp_path / "html_out.pptx"
    saved, stats, _ = export_pptx(scene, out_pptx)
    pkg_ok, unique_ids, errs = check_pptx_package_integrity(saved)
    assert pkg_ok, errs
    assert unique_ids
    assert stats.native_shapes >= 10
    assert stats.native_text_objects >= 15

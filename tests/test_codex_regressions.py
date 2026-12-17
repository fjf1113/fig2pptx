"""Regression tests covering all Codex Round-1 P0/P1/P2 findings."""

from __future__ import annotations

import base64
import io
import zipfile
from pathlib import Path

import pytest
from lxml import etree
from PIL import Image
from pptx.oxml.ns import qn

from fig2pptx.cli import main as cli_main
from fig2pptx.exporters.ooxml_patch import get_connection_site_idx
from fig2pptx.exporters.pptx import compute_canvas_transform, export_pptx
from fig2pptx.importers import import_diagram
from fig2pptx.importers.drawio import import_drawio
from fig2pptx.importers.html import import_html
from fig2pptx.importers.mermaid import import_mermaid
from fig2pptx.importers.svg import import_svg
from fig2pptx.ir.schema import (
    CanvasSpec,
    FillStyle,
    SceneEdge,
    SceneGraph,
    SceneNode,
    TextBlock,
    normalize_hex_color,
)
from fig2pptx.quality.repair import convert_with_verification


def test_p0_path_boundary_blocks_parent_escape_and_unc(tmp_path: Path) -> None:
    secret_img = tmp_path / "secret.png"
    Image.new("RGB", (16, 16), (255, 0, 0)).save(secret_img)

    work = tmp_path / "work"
    work.mkdir()
    scene_file = work / "malicious.json"
    scene = SceneGraph(
        canvas=CanvasSpec(width=400, height=300),
        nodes=[
            SceneNode(id="img1", type="image", bbox=(10, 10, 50, 50), imagePath="../secret.png"),
            SceneNode(
                id="t1",
                type="text",
                bbox=(10, 80, 100, 30),
                text=TextBlock(paragraphs=[]),
            ),
        ],
    )
    scene.save(scene_file)

    with pytest.raises(ValueError, match="SECURITY_PATH_OUT_OF_BOUNDS"):
        convert_with_verification(scene_file, work / "out.pptx", verify=False)

    unc_file = work / "unc.json"
    scene_unc = SceneGraph(
        canvas=CanvasSpec(width=400, height=300),
        nodes=[
            SceneNode(id="img1", type="image", bbox=(10, 10, 50, 50), imagePath=r"\\evil-host\share\x.png"),
        ],
    )
    scene_unc.save(unc_file)
    with pytest.raises(ValueError, match="SECURITY_PATH_OUT_OF_BOUNDS"):
        convert_with_verification(unc_file, work / "out2.pptx", verify=False)


def test_p0_no_overwrite_of_input_file_or_scene_sidecar(tmp_path: Path) -> None:
    src = tmp_path / "report_scene.json"
    orig_scene = SceneGraph(
        canvas=CanvasSpec(width=400, height=200),
        nodes=[SceneNode(id="box1", type="rect", bbox=(20, 20, 100, 60), fill=FillStyle(color="#fff"))],
        metadata={"customKeep": "must-not-be-overwritten"},
    )
    orig_scene.save(src)
    orig_bytes = src.read_bytes()

    # Converting report_scene.json -> report.pptx in same folder must NOT clobber report_scene.json
    res = convert_with_verification(src, tmp_path / "report.pptx", verify=False)
    assert src.read_bytes() == orig_bytes
    assert res.scene_path.resolve() != src.resolve()

    # Direct -o == input must raise ValueError
    with pytest.raises(ValueError, match="overwrite input"):
        convert_with_verification(src, src, verify=False)


def test_p0_hidden_drawio_layer_and_svg_display_none_excluded(tmp_path: Path) -> None:
    dio = tmp_path / "hidden.drawio"
    dio.write_text(
        """<mxfile><diagram name="P1"><mxGraphModel><root>
        <mxCell id="0"/>
        <mxCell id="1" parent="0"/>
        <mxCell id="layer_secret" parent="0" visible="0"/>
        <mxCell id="v_pub" value="Public Node" style="rounded=1;" vertex="1" parent="1">
          <mxGeometry x="20" y="20" width="120" height="50" as="geometry"/>
        </mxCell>
        <mxCell id="v_hidden_layer" value="Secret Layer Note" style="rounded=1;" vertex="1" parent="layer_secret">
          <mxGeometry x="20" y="100" width="120" height="50" as="geometry"/>
        </mxCell>
        <mxCell id="v_hidden_node" value="Secret Direct Node" style="rounded=1;" vertex="1" parent="1" visible="0">
          <mxGeometry x="20" y="180" width="120" height="50" as="geometry"/>
        </mxCell>
        </root></mxGraphModel></diagram></mxfile>""",
        encoding="utf-8",
    )
    scene_d = import_drawio(dio)
    txt_d = "\n".join(n.text.plain_text for n in scene_d.nodes if n.text)
    assert "Public Node" in txt_d
    assert "Secret Layer Note" not in txt_d
    assert "Secret Direct Node" not in txt_d

    svg = tmp_path / "hidden.svg"
    svg.write_text(
        """<svg xmlns="http://www.w3.org/2000/svg" width="400" height="200">
        <rect x="10" y="10" width="100" height="40" fill="#eee"/>
        <text x="60" y="35" text-anchor="middle">Visible</text>
        <text x="60" y="90" display="none">HiddenDisplay</text>
        <text x="60" y="130" visibility="hidden">HiddenVis</text>
        </svg>""",
        encoding="utf-8",
    )
    scene_s = import_svg(svg)
    txt_s = "\n".join(n.text.plain_text for n in scene_s.nodes if n.text)
    assert "Visible" in txt_s
    assert "HiddenDisplay" not in txt_s
    assert "HiddenVis" not in txt_s


def test_p1_hex_normalization_empty_txbody_and_slide_clamp(tmp_path: Path) -> None:
    assert normalize_hex_color("#fff") == "#FFFFFF"
    assert normalize_hex_color("#369") == "#336699"

    # Empty text block must still produce valid <a:p> inside <p:txBody>
    scene = SceneGraph(
        canvas=CanvasSpec(width=1000, height=5000, background="#fff", slideMode="match"),
        nodes=[SceneNode(id="empty_tb", type="text", bbox=(10, 10, 200, 40), text=TextBlock(paragraphs=[]))],
    )
    xf = compute_canvas_transform(scene.canvas)
    assert xf.slide_h_emu <= int(56.0 * 914400) + 1
    out_pptx = tmp_path / "long_empty.pptx"
    saved, _, _ = export_pptx(scene, out_pptx)
    with zipfile.ZipFile(saved) as zf:
        slide_xml = etree.fromstring(zf.read("ppt/slides/slide1.xml"))
    tx_bodies = slide_xml.findall(".//" + qn("p:txBody"))
    assert len(tx_bodies) == 1
    assert len(tx_bodies[0].findall(qn("a:p"))) >= 1


def test_p1_mermaid_dashed_sequence_quoted_ampersand_and_single_line(tmp_path: Path) -> None:
    # Sequence dashed arrow `G-->>C` must NOT swallow `-` into `G-`
    seq = tmp_path / "seq.mmd"
    seq.write_text(
        """sequenceDiagram
        participant C as Client
        participant G as AuthServer
        C->>G: Request
        G-->>C: Signed Token
        """,
        encoding="utf-8",
    )
    s_seq = import_mermaid(seq)
    part_ids = {n.source.sourceId for n in s_seq.nodes if n.source.sourceTag == "participant"}
    assert part_ids == {"C", "G"}
    dashed_msgs = [e for e in s_seq.edges if e.source.sourceTag == "message" and e.stroke.dashArray]
    assert len(dashed_msgs) == 1

    # Flowchart single-line semicolon + quoted `&` + 3-digit style color `#fff`
    flw = tmp_path / "flow.mmd"
    flw.write_text(
        'graph LR; A["Research & Development"] --> B["A --> B"]; style A fill:#fff,stroke:#333,color:#000',
        encoding="utf-8",
    )
    s_flw = import_mermaid(flw)
    node_texts = [n.text.plain_text for n in s_flw.nodes if n.text]
    assert "Research & Development" in node_texts
    assert "A --> B" in node_texts
    assert len(s_flw.nodes) == 2
    assert len(s_flw.edges) == 1
    assert s_flw.nodes[0].fill is not None and s_flw.nodes[0].fill.color == "#FFFFFF"


def test_p1_svg_id_collision_rich_tspan_rotation_and_disjoint_path(tmp_path: Path) -> None:
    svg = tmp_path / "edge_cases.svg"
    svg.write_text(
        """<svg xmlns="http://www.w3.org/2000/svg" width="600" height="400">
        <rect x="10" y="10" width="40" height="40" fill="#eee"/>
        <rect x="60" y="10" width="40" height="40" fill="#eee"/>
        <rect id="rect_1" x="110" y="10" width="40" height="40" fill="#eee"/>
        <rect x="200" y="100" width="80" height="80" fill="#cde" transform="rotate(45 240 140)"/>
        <text x="50" y="250">Prefix <tspan font-weight="700" fill="#E01E1E">Bold</tspan> Suffix</text>
        <path d="M 20 320 L 120 320 M 220 320 L 320 320" fill="none" stroke="#1258A6" stroke-width="2"/>
        </svg>""",
        encoding="utf-8",
    )
    scene = import_svg(svg)
    ids = [n.id for n in scene.nodes]
    assert len(ids) == len(set(ids)), f"Duplicate IDs: {ids}"
    assert "rect_1" in ids

    # Rotated 80x80 rect must NOT collapse to 0 width
    rot_nodes = [n for n in scene.nodes if abs(n.rotationDeg - 45.0) < 0.5]
    assert len(rot_nodes) == 1
    assert rot_nodes[0].bbox[2] == pytest.approx(80.0, abs=1.0)
    assert rot_nodes[0].bbox[3] == pytest.approx(80.0, abs=1.0)

    # Rich inline tspan + tail stays in 1 paragraph with 3 runs and preserves "Suffix"
    txt_node = next(n for n in scene.nodes if n.text and "Prefix" in n.text.plain_text)
    assert "Bold" in txt_node.text.plain_text
    assert "Suffix" in txt_node.text.plain_text
    assert len(txt_node.text.paragraphs) == 1

    # Disjoint M...L...M...L path splits into 2 separate edges
    assert len(scene.edges) == 2


def test_p1_html_border_only_hr_and_webp_data_uri(tmp_path: Path) -> None:
    buf = io.BytesIO()
    Image.new("RGBA", (32, 32), (18, 88, 166, 255)).save(buf, format="WEBP")
    b64_webp = base64.b64encode(buf.getvalue()).decode("ascii")

    html_f = tmp_path / "hr_webp.html"
    html_f.write_text(
        f"""<!doctype html><html><body style="width:600px;height:300px;margin:0;padding:20px;background:#fff">
        <h1>Heading</h1>
        <hr style="border:0;border-top:2px solid #999;background:transparent"/>
        <img src="data:image/webp;base64,{b64_webp}" width="32" height="32"/>
        </body></html>""",
        encoding="utf-8",
    )
    scene = import_html(html_f, viewport_width=600, viewport_height=300, assets_dir=tmp_path / "assets")
    out_pptx = tmp_path / "hr_webp.pptx"
    saved, stats, _ = export_pptx(scene, out_pptx, base_dir=tmp_path, allowed_roots=[tmp_path])
    assert saved.exists()
    assert stats.raster_images == 1


def test_p1_ellipse_connection_indices_and_honest_bound_counts(tmp_path: Path) -> None:
    assert get_connection_site_idx("rect", "right") == 3
    assert get_connection_site_idx("ellipse", "top") == 0
    assert get_connection_site_idx("ellipse", "left") == 2
    assert get_connection_site_idx("ellipse", "bottom") == 4
    assert get_connection_site_idx("ellipse", "right") == 6
    assert get_connection_site_idx("vector", "right") is None

    # Elbow edge with fromNode/toNode must be counted as semantic_edges, NOT bound_connectors
    scene = SceneGraph(
        canvas=CanvasSpec(width=600, height=400),
        nodes=[
            SceneNode(id="a", type="rect", bbox=(40, 100, 100, 60)),
            SceneNode(id="b", type="rect", bbox=(300, 100, 100, 60)),
        ],
        edges=[
            SceneEdge(id="e_str", fromNode="a", toNode="b", fromPort="right", toPort="left", points=[(140, 130), (300, 130)], routing="straight"),
            SceneEdge(id="e_elb", fromNode="b", toNode="a", fromPort="bottom", toPort="bottom", points=[(350, 160), (350, 260), (90, 260), (90, 160)], routing="elbow"),
        ],
    )
    _, stats, _ = export_pptx(scene, tmp_path / "cxn.pptx")
    assert stats.bound_connectors == 1
    assert stats.semantic_edges == 1


def test_p2_cli_negative_max_repairs_and_drawio_bad_page_index(tmp_path: Path) -> None:
    dummy = tmp_path / "a.json"
    SceneGraph().save(dummy)
    assert cli_main(["convert", str(dummy), "--max-repairs", "-1", "--no-verify"]) == 1

    dio = tmp_path / "one_page.drawio"
    dio.write_text("<mxfile><diagram name='P1'><mxGraphModel><root><mxCell id='0'/><mxCell id='1' parent='0'/></root></mxGraphModel></diagram></mxfile>", encoding="utf-8")
    with pytest.raises(ValueError, match="out of range"):
        import_drawio(dio, page_index=3)


def test_p0_full_slide_raster_violation_blocked_and_transparent_bitmap_ok(tmp_path: Path) -> None:
    # A Scene JSON that is just a flat full-slide image with zero text MUST be blocked
    img = tmp_path / "flat.png"
    Image.new("RGBA", (400, 300), (240, 245, 250, 255)).save(img)
    flat_scene = tmp_path / "flat_scene.json"
    SceneGraph(
        canvas=CanvasSpec(width=400, height=300),
        nodes=[SceneNode(id="bg", type="image", bbox=(0, 0, 400, 300), imagePath="flat.png")],
    ).save(flat_scene)
    with pytest.raises(ValueError, match="FULL_SLIDE_RASTER_VIOLATION"):
        convert_with_verification(flat_scene, tmp_path / "flat.pptx", verify=False)

    # Transparent PNG imported via bitmap importer should composite onto white, not black
    from PIL import ImageDraw
    from fig2pptx.importers.bitmap import import_bitmap

    trans = tmp_path / "transparent_diag.png"
    rgba = Image.new("RGBA", (400, 200), (0, 0, 0, 0))
    draw = ImageDraw.Draw(rgba)
    draw.rectangle((40, 40, 360, 160), fill=(255, 255, 255, 255), outline=(18, 88, 166, 255), width=3)
    rgba.save(trans)
    scene_b = import_bitmap(trans, assets_dir=tmp_path / "b_assets")
    # Background color must be light/white (#FFFFFF), not black (#000000)
    assert scene_b.canvas.background.upper() == "#FFFFFF"


def test_p1_drawio_relative_child_and_edge_label_and_slide_mode_forwarding(tmp_path: Path) -> None:
    dio = tmp_path / "rel.drawio"
    dio.write_text(
        """<mxfile><diagram name="P1"><mxGraphModel><root>
        <mxCell id="0"/><mxCell id="1" parent="0"/>
        <mxCell id="a" value="Service A" style="rounded=1;" vertex="1" parent="1">
          <mxGeometry x="40" y="100" width="120" height="60" as="geometry"/>
        </mxCell>
        <mxCell id="badge" value="v2" style="ellipse;" vertex="1" parent="a">
          <mxGeometry x="0.8" y="0.2" width="24" height="24" relative="1" as="geometry"/>
        </mxCell>
        <mxCell id="b" value="Service B" style="rounded=1;" vertex="1" parent="1">
          <mxGeometry x="340" y="100" width="120" height="60" as="geometry"/>
        </mxCell>
        <mxCell id="e1" value="" style="edgeStyle=orthogonalEdgeStyle;" edge="1" parent="1" source="a" target="b">
          <mxGeometry relative="1" as="geometry"/>
        </mxCell>
        <mxCell id="elbl" value="gRPC" style="edgeLabel;align=center;" vertex="1" connectable="0" parent="e1">
          <mxGeometry x="0.0" y="-12" relative="1" as="geometry"><mxPoint as="offset"/></mxGeometry>
        </mxCell>
        </root></mxGraphModel></diagram></mxfile>""",
        encoding="utf-8",
    )
    scene = import_diagram(dio, slide_mode="match")
    assert scene.canvas.slideMode == "match"
    badge = next(n for n in scene.nodes if n.text and "v2" in n.text.plain_text)
    # Relative x=0.8 inside parent x=40,w=120 -> 40 + 0.8*120 = 136 (not 40.8!)
    assert badge.bbox[0] == pytest.approx(136.0, abs=1.0)
    elbl = next(n for n in scene.nodes if n.text and "gRPC" in n.text.plain_text)
    # Edge spans x=160..340, midpoint x=250 -> label center should be near x=250
    assert 200.0 <= (elbl.bbox[0] + elbl.bbox[2] / 2.0) <= 300.0


def test_r2_browser_offline_csp_header_tag_and_no_localhost_exclusion(tmp_path: Path) -> None:
    from fig2pptx.renderers.browser import OFFLINE_BROWSER_FLAGS, inject_offline_html_guards

    assert all("EXCLUDE localhost" not in f for f in OFFLINE_BROWSER_FLAGS)

    # HTML lacking <head> but containing <header>, inline <script>, and <meta http-equiv="refresh">
    raw = (
        '<html><body><header>Title</header>'
        '<meta http-equiv="refresh" content="0;url=http://evil.test"/>'
        '<script>fetch("http://127.0.0.1:8080/leak")</script></body></html>'
    )
    guarded_shot = inject_offline_html_guards(raw, base_dir=tmp_path)
    assert "refresh" not in guarded_shot.lower()
    assert "script-src 'none'" in guarded_shot
    assert "form-action 'none'" in guarded_shot
    # Must inject <head> BEFORE <body>, NEVER inside <header>
    assert guarded_shot.index("Content-Security-Policy") < guarded_shot.index("<header>")

    guarded_probe = inject_offline_html_guards(raw, base_dir=tmp_path, extra_script_js="console.log(1);")
    assert "script-src 'nonce-" in guarded_probe
    assert "script-src 'unsafe-inline'" not in guarded_probe


def test_r2_direct_api_path_escape_spoofed_sourcefile_and_sidecar_protection(tmp_path: Path) -> None:
    secret_img = tmp_path / "secret.png"
    Image.new("RGB", (16, 16), (255, 0, 0)).save(secret_img)

    work = tmp_path / "work"
    work.mkdir()
    evil_json = work / "evil.json"
    # Attacker tries to spoof metadata.sourceFile to tmp_path to read ../secret.png via direct API
    SceneGraph(
        canvas=CanvasSpec(width=400, height=300),
        nodes=[SceneNode(id="img1", type="image", bbox=(10, 10, 50, 50), imagePath="../secret.png")],
        metadata={"sourceFile": str(tmp_path / "fake.json")},
    ).save(evil_json)

    with pytest.raises(ValueError, match="SECURITY_PATH_OUT_OF_BOUNDS"):
        import_diagram(evil_json)

    # Direct SceneGraph.load + export_pptx must also block traversal outside evil_json.parent
    loaded = SceneGraph.load(evil_json)
    with pytest.raises(ValueError, match="SECURITY_PATH_OUT_OF_BOUNDS"):
        export_pptx(loaded, work / "out.pptx")

    # Referenced image named report_rendered.png must be protected by _safe_sidecar_path
    from fig2pptx.quality.repair import _safe_sidecar_path

    ref_img = work / "report_rendered.png"
    Image.new("RGB", (32, 32), (10, 20, 30)).save(ref_img)
    safe = _safe_sidecar_path(work / "report_rendered.png", {work / "report.json", ref_img})
    assert safe.resolve() != ref_img.resolve()


def test_r2_hidden_tspan_icon_zorder_and_rotated_text_center(tmp_path: Path) -> None:
    svg = tmp_path / "r2.svg"
    svg.write_text(
        """<svg xmlns="http://www.w3.org/2000/svg" width="500" height="400">
        <text x="40" y="60">Keep <tspan display="none">SECRET_1</tspan><tspan visibility="hidden">SECRET_2</tspan> Tail</text>
        <g id="layered_icon" fill="#FF0000">
          <rect x="20" y="100" width="20" height="20"/>
          <circle cx="30" cy="110" r="8" fill="#0000FF"/>
          <path d="M 25 105 L 35 115" fill="none" stroke="#FFFFFF" stroke-width="2"/>
          <rect x="28" y="108" width="4" height="4" fill="#FF0000"/>
        </g>
        <text x="40" y="300" transform="rotate(-90 40 300)" font-size="16">Y-Axis Long Label</text>
        </svg>""",
        encoding="utf-8",
    )
    scene = import_svg(svg)
    all_txt = "\n".join(n.text.plain_text for n in scene.nodes if n.text)
    assert "Keep" in all_txt
    assert "Tail" in all_txt
    assert "SECRET_1" not in all_txt
    assert "SECRET_2" not in all_txt

    # Layered icon: red -> blue -> hollow white stroke (fill=None!) -> red = 4 ordered vector nodes
    icon_nodes = [n for n in scene.nodes if n.role == "icon"]
    assert len(icon_nodes) == 4
    assert icon_nodes[0].fill is not None and icon_nodes[0].fill.color == "#FF0000"
    assert icon_nodes[1].fill is not None and icon_nodes[1].fill.color == "#0000FF"
    assert icon_nodes[2].fill is None  # explicit fill="none" must NOT inherit parent #FF0000!
    assert icon_nodes[3].fill is not None and icon_nodes[3].fill.color == "#FF0000"

    # Rotated -90deg (=270deg) left-aligned text at (40, 300): center should be ABOVE y=300, NOT at y~290!
    rot_txt = next(n for n in scene.nodes if n.text and "Y-Axis Long Label" in n.text.plain_text)
    assert abs((rot_txt.rotationDeg % 360.0) - 270.0) < 0.5
    center_y = rot_txt.bbox[1] + rot_txt.bbox[3] / 2.0
    assert center_y < 270.0


def test_r2_medium_fixes_validator_drawio_mermaid_slidemode_and_portable_ir(tmp_path: Path) -> None:
    from fig2pptx.importers.scene_json import load_scene_json
    from fig2pptx.ir.schema import TextParagraph, TextRun
    from fig2pptx.ir.validator import validate_scene

    # #5: Full-slide image carrying fake text on itself MUST still trigger FULL_SLIDE_RASTER_VIOLATION
    img = tmp_path / "bg.png"
    Image.new("RGB", (400, 300), (220, 220, 220)).save(img)
    fake_scene = SceneGraph(
        canvas=CanvasSpec(width=400, height=300),
        nodes=[
            SceneNode(
                id="bg",
                type="image",
                bbox=(0, 0, 400, 300),
                imagePath=str(img),
                text=TextBlock(paragraphs=[TextParagraph(runs=[TextRun(content="Not actually rendered")])]),
            )
        ],
    )
    val = validate_scene(fake_scene, base_dir=tmp_path, allowed_roots=[tmp_path])
    assert any(e.code == "FULL_SLIDE_RASTER_VIOLATION" for e in val.errors)

    # #6 + #11: Draw.io visible extra non-vertex layer + vertical edge normal-offset label
    dio = tmp_path / "layers.drawio"
    dio.write_text(
        """<mxfile><diagram name="P1"><mxGraphModel><root>
        <mxCell id="0"/><mxCell id="1" parent="0"/>
        <mxCell id="layer2" value="Visible Layer 2" parent="0"/>
        <mxCell id="n1" value="Top" style="rounded=1;" vertex="1" parent="layer2">
          <mxGeometry x="100" y="20" width="100" height="40" as="geometry"/>
        </mxCell>
        <mxCell id="n2" value="Bottom" style="rounded=1;" vertex="1" parent="layer2">
          <mxGeometry x="100" y="220" width="100" height="40" as="geometry"/>
        </mxCell>
        <mxCell id="e1" value="Step" style="edgeStyle=orthogonalEdgeStyle;" edge="1" parent="layer2" source="n1" target="n2">
          <mxGeometry x="-0.5" y="25" relative="1" as="geometry"><mxPoint as="offset"/></mxGeometry>
        </mxCell>
        </root></mxGraphModel></diagram></mxfile>""",
        encoding="utf-8",
    )
    res_d = convert_with_verification(dio, tmp_path / "layers.pptx", verify=False)
    assert res_d.pptx_path.exists()
    # Vertical downward edge (x=150, y=60..220): normal is (-1, 0), so y=25 offsets x left of 150!
    step_lbl = next(n for n in res_d.scene.nodes if n.text and "Step" in n.text.plain_text)
    lbl_cx = step_lbl.bbox[0] + step_lbl.bbox[2] / 2.0
    assert lbl_cx < 140.0

    # #7 + #8 + #15: Scene JSON preserves slideMode="match" by default, portable cross-dir re-conversion,
    # and positional load_scene_json(path, True) sets strict=True
    src_dir = tmp_path / "diagrams"
    out_dir = tmp_path / "out_dir"
    src_dir.mkdir()
    icon = src_dir / "icon.png"
    Image.new("RGB", (24, 24), (18, 88, 166)).save(icon)
    s_path = src_dir / "custom_ratio.json"
    SceneGraph(
        canvas=CanvasSpec(width=1000, height=500, slideMode="match"),
        nodes=[
            SceneNode(id="ic", type="image", bbox=(20, 20, 40, 40), imagePath="icon.png"),
            SceneNode(
                id="t",
                type="text",
                bbox=(80, 20, 200, 40),
                text=TextBlock(paragraphs=[TextParagraph(runs=[TextRun(content="Title")])]),
            ),
        ],
    ).save(s_path)

    # Positional strict=True must still work cleanly
    loaded_strict = load_scene_json(s_path, True)
    assert loaded_strict.canvas.slideMode == "match"

    # Converting without explicit slide_mode preserves "match" and produces portable output scene.json
    res1 = convert_with_verification(s_path, out_dir / "demo.pptx", verify=False)
    assert res1.scene.canvas.slideMode == "match"
    # Re-converting the exported out_dir/demo_scene.json MUST succeed without missing-file errors!
    res2 = convert_with_verification(res1.scene_path, out_dir / "demo_reconvert.pptx", verify=False)
    assert res2.pptx_path.exists()

    # #14: Mermaid apostrophe inside label must NOT swallow arrow
    mmd = tmp_path / "apos.mmd"
    mmd.write_text("graph LR\n  A[User's request] --> B[Bob's reply]\n", encoding="utf-8")
    s_mmd = import_mermaid(mmd)
    mmd_texts = [n.text.plain_text for n in s_mmd.nodes if n.text]
    assert "User's request" in mmd_texts
    assert "Bob's reply" in mmd_texts
    assert len(s_mmd.edges) == 1

"""Tests for user-controlled selection track: multi-vault catalog, BYOT/upload security, SVG previews, Pin-or-Auto recipe, and hot-swap."""
from __future__ import annotations

import io
import json
from pathlib import Path
import zipfile

from lxml import etree as ET
from PIL import Image
import pytest

from openppt.control import (
    compose_from_controllable_recipe,
    draft_controllable_recipe,
    inspect_template_deck,
    list_catalog_decks,
    list_catalog_fonts,
    list_catalog_palettes,
    register_custom_template,
    register_uploaded_template_bytes,
    render_slide_wireframe_svg,
    search_catalog_slides,
    swap_deck_slide,
)
from openppt.engines.composer import _templates_available, build_deck
from openppt.errors import PackageError
from openppt.ooxml.package import A_NS, CT_NS, P_NS, R_NS, REL_NS, Package
from openppt.palettes import PALETTES
from openppt.privacy import audit_pptx_privacy
from openppt.rewriter import audit_faithful_pptx, extract_slot_contract

_MID_A = chr(0x00B7)
_MID_B = chr(0x30FB)


def _assert_no_middle_dots(obj: object) -> None:
    if isinstance(obj, str):
        assert _MID_A not in obj and _MID_B not in obj, f"Middle dot found in {obj!r}"
    elif isinstance(obj, list):
        for x in obj:
            _assert_no_middle_dots(x)
    elif isinstance(obj, dict):
        for k, v in obj.items():
            _assert_no_middle_dots(k)
            _assert_no_middle_dots(v)


def _build_fixture_decks(tmp_path: Path) -> tuple[Path, Path, Path]:
    """Create 3 self-contained vector PPTX decks (scientific chart, flagship table, branded org template)."""
    sci_chart_pptx = tmp_path / "sci_chart_deck.pptx"
    flagship_tbl_pptx = tmp_path / "flagship_table_deck.pptx"
    branded_org_pptx = tmp_path / "org_branded_deck.pptx"

    build_deck(
        {
            "topic": "光学互连测试系统",
            "mode": "scientific",
            "palette": "nsfc_navy",
            "chapters": ["背景", "方案", "实验", "总结"],
            "slides": [
                {"archetype": "cover", "title": "光学互连测试系统", "subtitle": "科研汇报测试模板"},
                {
                    "archetype": "data_chart",
                    "title": "传输吞吐量化对比",
                    "units": [{"metric": "3.2x", "title": "能效比提升", "body": "硅光通道功耗大幅下降"}],
                    "chart": {
                        "chart_type": "column_3d",
                        "title": "Throughput",
                        "categories": ["Q1", "Q2", "Q3"],
                        "series": [{"name": "Base", "values": [12, 18, 25]}, {"name": "Ours", "values": [24, 38, 62]}],
                    },
                },
                {"archetype": "closing", "title": "感谢各位专家指导", "subtitle": "欢迎提问交流"},
            ],
        },
        out_path=sci_chart_pptx,
        use_templates=False,
    )

    build_deck(
        {
            "topic": "异构算力底座路演",
            "mode": "flagship_3d",
            "palette": "neon_blue",
            "chapters": ["痛点", "架构", "对比", "展望"],
            "slides": [
                {"archetype": "cover", "title": "异构算力底座路演", "subtitle": "3D 路演基准模板"},
                {
                    "archetype": "comparison_table",
                    "title": "关键技术指标对比",
                    "table": {
                        "headers": ["指标", "传统方案", "本方案"],
                        "rows": [["功耗", "15 pJ/bit", "1.8 pJ/bit"], ["延迟", "420 ns", "85 ns"]],
                    },
                },
                {
                    "archetype": "bento_cards",
                    "title": "核心模块优势",
                    "units": [
                        {"title": "高速光互连", "body": "支持 3.2Tbps 高密度光交换"},
                        {"title": "超低时延", "body": "端到端确定性转发延迟小于 90ns"},
                    ],
                },
            ],
        },
        out_path=flagship_tbl_pptx,
        use_templates=False,
    )

    # Create a branded corporate/university template with an embedded picture, corner org text, dirty docProps, and notes
    raw_branded = tmp_path / "raw_branded.pptx"
    build_deck(
        {
            "topic": "示范品牌演示模板",
            "mode": "scientific",
            "palette": "teal_lab",
            "slides": [
                {"archetype": "cover", "title": "品牌标准汇报", "subtitle": "第一页主视觉"},
                {
                    "archetype": "bento_cards",
                    "title": "核心研究内容",
                    "units": [
                        {"title": "结构创新", "body": "多尺度微纳结构设计与验证"},
                        {"title": "应用落地", "body": "完成工程样机与稳定性测试"},
                    ],
                },
                {"archetype": "closing", "title": "敬请各位评委指正", "subtitle": "欢迎交流"},
            ],
        },
        out_path=raw_branded,
        use_templates=False,
    )

    # Inject a corner org brand box ("北京大学") + top-right OrgLogo + content pic + dirty core.xml/notesSlide
    img_buf = io.BytesIO()
    Image.new("RGB", (480, 300), (18, 120, 110)).save(img_buf, format="PNG")
    with zipfile.ZipFile(raw_branded, "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist()}

    zmap["docProps/core.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/">'
        "<dc:title>Secret Internal</dc:title><dc:creator>Alice Secret</dc:creator>"
        "<cp:lastModifiedBy>Bob Author</cp:lastModifiedBy></cp:coreProperties>"
    ).encode("utf-8")
    zmap["docProps/app.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        "<Application>Microsoft PowerPoint</Application><Company>Secret Corp Inc</Company></Properties>"
    ).encode("utf-8")

    # Add corner org brand shape + content photo to slide 2
    sl2 = ET.fromstring(zmap["ppt/slides/slide2.xml"])
    sp_tree2 = sl2.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree2 is not None
    brand_sp = ET.fromstring(
        f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
        '<p:nvSpPr><p:cNvPr id="880" name="OrgLogo"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="9800000" y="150000"/><a:ext cx="1800000" cy="400000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="1200"/>'
        "<a:t>北京大学</a:t></a:r></a:p></p:txBody></p:sp>"
    )
    sp_tree2.append(brand_sp)

    zmap["ppt/media/custom_photo.png"] = img_buf.getvalue()
    rels2 = ET.fromstring(zmap["ppt/slides/_rels/slide2.xml.rels"])
    ET.SubElement(
        rels2,
        f"{{{REL_NS}}}Relationship",
        Id="rId88",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target="../media/custom_photo.png",
    )
    pic_el = ET.fromstring(
        f'<p:pic xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">'
        '<p:nvPicPr><p:cNvPr id="881" name="ContentPhoto"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
        '<p:blipFill><a:blip r:embed="rId88"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        '<p:spPr><a:xfrm><a:off x="6200000" y="1600000"/><a:ext cx="4200000" cy="2600000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
    )
    sp_tree2.append(pic_el)
    zmap["ppt/slides/slide2.xml"] = ET.tostring(sl2, xml_declaration=True, encoding="UTF-8", standalone="yes")
    zmap["ppt/slides/_rels/slide2.xml.rels"] = ET.tostring(rels2, xml_declaration=True, encoding="UTF-8", standalone="yes")

    ct_root = ET.fromstring(zmap["[Content_Types].xml"])
    if not any(el.get("Extension", "").lower() == "png" for el in ct_root.findall(f"{{{CT_NS}}}Default")):
        ET.SubElement(ct_root, f"{{{CT_NS}}}Default", Extension="png", ContentType="image/png")
    zmap["[Content_Types].xml"] = ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    with zipfile.ZipFile(branded_org_pptx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    return sci_chart_pptx, flagship_tbl_pptx, branded_org_pptx


def _inject_vba_macro_bytes(pptx_path: Path) -> bytes:
    with zipfile.ZipFile(pptx_path, "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist()}

    zmap["ppt/vbaProject.bin"] = b"FAKE_VBA_MACRO_PAYLOAD"
    pres_rels = ET.fromstring(zmap["ppt/_rels/presentation.xml.rels"])
    ET.SubElement(
        pres_rels,
        f"{{{REL_NS}}}Relationship",
        Id="rId990",
        Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject",
        Target="vbaProject.bin",
    )
    zmap["ppt/_rels/presentation.xml.rels"] = ET.tostring(pres_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")

    ct_root = ET.fromstring(zmap["[Content_Types].xml"])
    ET.SubElement(
        ct_root,
        f"{{{CT_NS}}}Override",
        PartName="/ppt/vbaProject.bin",
        ContentType="application/vnd.ms-office.vbaProject",
    )
    zmap["[Content_Types].xml"] = ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)
    return buf.getvalue()


def test_catalog_fonts_palettes_and_multi_vault_search(tmp_path: Path) -> None:
    cache_dir = tmp_path / "cache"

    # 1. 24 curated commercial fonts + 17 palettes
    fonts = list_catalog_fonts(cache_dir=cache_dir)
    assert len(fonts) == 24
    assert all({"name", "font_family", "role", "available"} <= set(f.keys()) for f in fonts)
    assert {f["role"] for f in fonts} >= {"display", "brush", "heading", "body"}
    _assert_no_middle_dots(fonts)

    palettes = list_catalog_palettes()
    assert len(palettes) == len(PALETTES) == 20
    assert all({"palette_id", "mode", "swatches", "custom_hex_schema"} <= set(p.keys()) for p in palettes)
    sci_pals = list_catalog_palettes(mode="scientific")
    fl_pals = list_catalog_palettes(mode="flagship_3d")
    assert len(sci_pals) + len(fl_pals) == 20
    assert {"cobalt_light", "emerald_fresh", "warm_consumer"} <= {p["palette_id"] for p in fl_pals}
    _assert_no_middle_dots(palettes)

    # 2. Register two BYOT decks into isolated cache_dir and verify multi-vault search
    sci_p, fl_p, _ = _build_fixture_decks(tmp_path)
    reg_sci = register_custom_template(sci_p, name="sci_chart_tpl", mode="scientific", color_family="nsfc_navy", cache_dir=cache_dir)
    reg_fl = register_custom_template(fl_p, name="flagship_tbl_tpl", mode="flagship_3d", color_family="neon_blue", cache_dir=cache_dir)
    assert reg_sci["deck_id"] == "custom:sci_chart_tpl"
    assert reg_fl["deck_id"] == "custom:flagship_tbl_tpl"
    assert reg_sci["slide_count"] == 3
    assert reg_fl["slide_count"] == 3
    _assert_no_middle_dots(reg_sci)
    _assert_no_middle_dots(reg_fl)

    decks = list_catalog_decks(limit=80, cache_dir=cache_dir)
    deck_ids = {d["deck_id"] for d in decks}
    assert "custom:sci_chart_tpl" in deck_ids
    assert "custom:flagship_tbl_tpl" in deck_ids
    assert any(d["source"] == "hf_sci" for d in decks)
    for d in decks:
        assert {"deck_id", "source", "name", "mode", "color_family", "slide_count", "aspect_ratio", "is_cached", "scenes_available", "source_path"} <= set(d.keys())
    _assert_no_middle_dots(decks)

    # Exclude custom
    no_custom = list_catalog_decks(include_custom=False, limit=40, cache_dir=cache_dir)
    assert all(d["source"] != "custom" for d in no_custom)

    # Filter slides by chart & table & custom deck_id
    chart_slides = search_catalog_slides(has_chart=True, deck_id="custom:sci_chart_tpl", cache_dir=cache_dir)
    assert len(chart_slides) == 1
    assert chart_slides[0]["slide_ref"] == "custom:sci_chart_tpl#p02"
    assert chart_slides[0]["has_chart"] is True
    assert chart_slides[0]["charts_count"] == 1

    tbl_slides = search_catalog_slides(has_table=True, deck_id="custom:flagship_tbl_tpl", cache_dir=cache_dir)
    assert len(tbl_slides) == 1
    assert tbl_slides[0]["slide_ref"] == "custom:flagship_tbl_tpl#p02"
    assert tbl_slides[0]["has_table"] is True
    assert tbl_slides[0]["tables_count"] == 1
    _assert_no_middle_dots(chart_slides + tbl_slides)


@pytest.mark.skipif(not _templates_available("flagship_3d"), reason="Flagship cached vault missing")
def test_live_cached_ms_cool_and_hf_sci_catalog(tmp_path: Path) -> None:
    decks = list_catalog_decks(limit=250)
    assert any(d["deck_id"] == "ms_cool:D048" for d in decks)
    assert any(d["source"] == "hf_sci" for d in decks)
    d48_slides = search_catalog_slides(deck_id="ms_cool:D048", limit=30)
    assert len(d48_slides) >= 20
    assert d48_slides[0]["slide_ref"] == "ms_cool:D048#p01"
    _assert_no_middle_dots(d48_slides)


def test_upload_bytes_security_vba_strip_keep_branding_and_inspect_1to1(tmp_path: Path) -> None:
    cache_dir = tmp_path / "cache"
    _, _, branded_org_pptx = _build_fixture_decks(tmp_path)

    # 1. Reject invalid non-ZIP bytes, missing required parts, and Zip Slip traversal
    with pytest.raises(PackageError):
        register_uploaded_template_bytes("bad.pptx", b"not a zip archive", cache_dir=cache_dir)

    missing_pres_buf = io.BytesIO()
    with zipfile.ZipFile(missing_pres_buf, "w") as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
    with pytest.raises(PackageError):
        register_uploaded_template_bytes("incomplete.pptx", missing_pres_buf.getvalue(), cache_dir=cache_dir)

    zip_slip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_slip_buf, "w") as zf:
        zf.writestr("../evil.txt", b"escape")
        zf.writestr("[Content_Types].xml", "<Types/>")
        zf.writestr("ppt/presentation.xml", "<p:presentation/>")
    with pytest.raises(PackageError):
        register_uploaded_template_bytes("slip.pptx", zip_slip_buf.getvalue(), cache_dir=cache_dir)

    # 2. Valid upload with injected VBA macro + keep_branding=True
    vba_bytes = _inject_vba_macro_bytes(branded_org_pptx)
    reg_keep = register_uploaded_template_bytes(
        "univ_brand.pptx",
        vba_bytes,
        name="univ_keep_brand",
        keep_branding=True,
        cache_dir=cache_dir,
    )
    assert reg_keep["deck_id"] == "custom:univ_keep_brand"
    assert reg_keep["keep_branding"] is True
    assert "theme_colors" in reg_keep
    for key in ("stage_bg", "primary", "accent", "highlight"):
        assert reg_keep["theme_colors"][key].startswith("#")
        assert len(reg_keep["theme_colors"][key]) == 7

    stored_keep = Path(reg_keep["source_path"])
    assert Package(stored_keep.read_bytes()).validate() == []
    with zipfile.ZipFile(stored_keep, "r") as zf:
        names = zf.namelist()
        assert "ppt/vbaProject.bin" not in names
        sl2_xml = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert "北京大学" in sl2_xml
    priv_keep = audit_pptx_privacy(stored_keep)
    assert priv_keep["bad_creators"] == []
    assert priv_keep["tracking_parts"] == []

    # 3. Same template with keep_branding=False scrubs corner org logo/brand
    reg_scrub = register_uploaded_template_bytes(
        "third_party.pptx",
        vba_bytes,
        name="third_party_scrubbed",
        keep_branding=False,
        cache_dir=cache_dir,
    )
    stored_scrub = Path(reg_scrub["source_path"])
    assert Package(stored_scrub.read_bytes()).validate() == []
    with zipfile.ZipFile(stored_scrub, "r") as zf:
        sl2_scrub_xml = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert "北京大学" not in sl2_scrub_xml

    # 4. inspect_template_deck produces complete 1:1 pinned recipe + contract
    inspected = inspect_template_deck("custom:univ_keep_brand", keep_branding=True, cache_dir=cache_dir)
    assert set(inspected.keys()) == {"deck", "contract", "theme_colors", "recipe_1to1"}
    r11 = inspected["recipe_1to1"]
    assert r11["harmonize_shell"] is False
    assert r11["keep_branding"] is True
    assert len(r11["slides"]) == 3
    assert all(sl["pin"] is True for sl in r11["slides"])
    assert [sl["slide_ref"] for sl in r11["slides"]] == [
        "custom:univ_keep_brand#p01",
        "custom:univ_keep_brand#p02",
        "custom:univ_keep_brand#p03",
    ]
    assert inspected["contract"]["keep_branding"] is True
    assert inspected["contract"]["detected_donor_brands"] == []

    # Round-trip 1:1 composition preserves branding & passes OOXML validation
    out_1to1 = tmp_path / "composed_1to1.pptx"
    comp_res = compose_from_controllable_recipe(r11, out_1to1, cache_dir=cache_dir)
    assert comp_res["slide_count"] == 3
    assert comp_res["keep_branding"] is True
    assert comp_res["contract"]["keep_branding"] is True
    assert comp_res["compose"]["keep_branding_preserved"] is True
    assert Package(out_1to1.read_bytes()).validate() == []
    with zipfile.ZipFile(out_1to1, "r") as zf:
        assert "北京大学" in zf.read("ppt/slides/slide2.xml").decode("utf-8")


def test_render_slide_wireframe_svg_real_and_schematic_fallback(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setenv("OPENPPT_OFFLINE", "1")
    cache_dir = tmp_path / "cache"
    sci_p, fl_p, branded_p = _build_fixture_decks(tmp_path)

    register_custom_template(sci_p, name="svg_sci", cache_dir=cache_dir)
    register_custom_template(fl_p, name="svg_fl", cache_dir=cache_dir)
    register_custom_template(branded_p, name="svg_pic", cache_dir=cache_dir)

    # Local chart slide
    svg_chart = render_slide_wireframe_svg(f"local:{sci_p}#p02", cache_dir=cache_dir)
    assert svg_chart.startswith("<svg ") and 'viewBox="0 0 960 540"' in svg_chart
    assert "3D CHART" in svg_chart
    assert "u]" in svg_chart
    ET.fromstring(svg_chart.encode("utf-8"))
    _assert_no_middle_dots(svg_chart)

    # Custom table slide
    svg_tbl = render_slide_wireframe_svg("custom:svg_fl#p02", cache_dir=cache_dir)
    assert "TABLE" in svg_tbl
    ET.fromstring(svg_tbl.encode("utf-8"))
    _assert_no_middle_dots(svg_tbl)

    # Custom photo slide
    svg_pic = render_slide_wireframe_svg("custom:svg_pic#p02", cache_dir=cache_dir)
    assert "PIC" in svg_pic
    ET.fromstring(svg_pic.encode("utf-8"))
    _assert_no_middle_dots(svg_pic)

    # Offline uncached cloud ref falls back gracefully to schematic SVG
    svg_cloud_fb = render_slide_wireframe_svg("ms_cool:D048#p01", cache_dir=cache_dir)
    assert svg_cloud_fb.startswith("<svg ") and "SCHEMATIC" in svg_cloud_fb
    ET.fromstring(svg_cloud_fb.encode("utf-8"))
    _assert_no_middle_dots(svg_cloud_fb)


def test_draft_compose_pinned_hybrid_custom_hex_fonts_and_swap(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setenv("OPENPPT_OFFLINE", "1")
    cache_dir = tmp_path / "cache"
    sci_p, fl_p, branded_p = _build_fixture_decks(tmp_path)

    register_custom_template(sci_p, name="mix_sci", mode="scientific", color_family="nsfc_navy", cache_dir=cache_dir)
    register_custom_template(fl_p, name="mix_fl", mode="flagship_3d", color_family="neon_blue", cache_dir=cache_dir)
    register_custom_template(branded_p, name="mix_brand", mode="scientific", color_family="teal_lab", cache_dir=cache_dir)

    # 1. Draft controllable recipe
    drafted = draft_controllable_recipe(
        "多模态智能算力系统",
        mode="scientific",
        scenes=["cover", "market_charts", "comparison_table", "closing"],
        chapters=["背景", "实验", "对比", "总结"],
        anchor_ref="custom:mix_sci",
        candidates_per_slide=3,
        cache_dir=cache_dir,
    )
    assert len(drafted["slides"]) == 4
    assert drafted["harmonize_shell"] is True
    assert drafted["custom_palette"] is None
    assert all(sl["pin"] is False for sl in drafted["slides"])
    assert all(len(sl["alternatives"]) >= 1 for sl in drafted["slides"])
    assert all("component_bindings" in sl for sl in drafted["slides"])
    _assert_no_middle_dots(drafted)

    # 2. 100% Pinned cross-deck mix + custom Hex palette + custom font override
    pinned_recipe = {
        "topic": "全手工混拼定制测试",
        "mode": "flagship_3d",
        "anchor_ref": "custom:mix_fl",
        "harmonize_shell": True,
        "chapters": ["背景", "数据", "对比", "结论"],
        "custom_palette": {"primary": "#E11D48", "accent": "#F59E0B"},
        "font_profile": {
            "display_ea": "创客贴金刚体",
            "body_ea": "OPPOSans R",
            "body_latin": "Roboto",
            "hero_brush_ea": "演示夏行楷",
        },
        "slides": [
            {"out_slide": 1, "target_scene": "cover", "pin": True, "slide_ref": "custom:mix_fl#p01"},
            {
                "out_slide": 2,
                "target_scene": "market_charts",
                "pin": True,
                "slide_ref": "custom:mix_sci#p02",
                "component_bindings": {"chart_type": "cylinder_3d", "show_trend_arrow": True, "show_pedestal": True, "pic_components": []},
            },
            {"out_slide": 3, "target_scene": "comparison_table", "pin": True, "slide_ref": f"local:{fl_p}#p02"},
            {"out_slide": 4, "target_scene": "closing", "pin": True, "slide_ref": "custom:mix_brand#p03"},
        ],
    }
    pinned_out = tmp_path / "pinned_custom.pptx"
    pinned_contract_p = tmp_path / "pinned_contract.json"
    res_pinned = compose_from_controllable_recipe(
        pinned_recipe,
        pinned_out,
        contract_out=pinned_contract_p,
        cache_dir=cache_dir,
    )
    assert res_pinned["slide_count"] == 4
    assert res_pinned["pinned_slides"] == [1, 2, 3, 4]
    assert res_pinned["auto_slides"] == []
    assert res_pinned["charts_total"] >= 1
    assert res_pinned["tables_total"] >= 1
    assert Package(pinned_out.read_bytes()).validate() == []
    assert pinned_contract_p.is_file()

    c_json = json.loads(pinned_contract_p.read_text(encoding="utf-8"))
    assert c_json["custom_palette"]["primary"] == "E11D48"
    assert c_json["custom_palette"]["accent"] == "F59E0B"
    assert c_json["font_profile"]["display_ea"] == "创客贴金刚体"
    assert c_json["font_profile"]["body_ea"] == "OPPOSans R"
    assert c_json["recipe_bindings"]["2"]["component_bindings"]["chart_type"] == "cylinder_3d"
    assert len(c_json["slide_scenes"]) == 4

    with zipfile.ZipFile(pinned_out, "r") as zf:
        theme_xml = zf.read("ppt/theme/theme1.xml").decode("utf-8")
        assert 'val="E11D48"' in theme_xml
        assert 'val="F59E0B"' in theme_xml
        assert "创客贴金刚体" in theme_xml or "OPPOSans R" in theme_xml
        all_slide_xml = "".join(
            zf.read(f"ppt/slides/slide{i}.xml").decode("utf-8") for i in range(1, 5)
        )
        assert "OPPOSans" in all_slide_xml
    rw_audit = audit_faithful_pptx(pinned_out)
    assert rw_audit["unverified_fonts"] == []
    assert rw_audit["middle_dots"] == 0

    # 3. Hybrid Pin-or-Auto composition honoring structural filters
    hybrid_recipe = {
        "topic": "半自动混拼测试",
        "mode": "flagship_3d",
        "style": "emerald_cyber",
        "harmonize_shell": True,
        "slides": [
            {"out_slide": 1, "target_scene": "cover", "pin": True, "slide_ref": "custom:mix_fl#p01"},
            {"out_slide": 2, "target_scene": "market_charts", "pin": False, "slide_ref": "auto", "filters": {"has_chart": True}},
            {"out_slide": 3, "target_scene": "comparison_table", "pin": False, "slide_ref": "auto", "filters": {"has_table": True}},
            {"out_slide": 4, "target_scene": "closing", "pin": True, "slide_ref": "custom:mix_sci#p03"},
        ],
    }
    hybrid_out = tmp_path / "hybrid_out.pptx"
    res_hybrid = compose_from_controllable_recipe(hybrid_recipe, hybrid_out, cache_dir=cache_dir)
    assert res_hybrid["slide_count"] == 4
    assert res_hybrid["pinned_slides"] == [1, 4]
    assert res_hybrid["auto_slides"] == [2, 3]
    assert res_hybrid["resolved_style"] == "emerald_cyber"
    assert Package(hybrid_out.read_bytes()).validate() == []
    hy_contract = extract_slot_contract(hybrid_out)
    assert len(hy_contract["slides"][1]["charts"]) >= 1
    assert len(hy_contract["slides"][2]["tables"]) >= 1

    # 3b. 100% Auto mode with string custom Hex palette ("#0EA5E9")
    auto_recipe = {
        "topic": "全自动模式验证",
        "mode": "scientific",
        "custom_palette": "#0EA5E9",
        "slides": [
            {"target_scene": "cover"},
            {"slide_ref": "auto", "target_scene": "experimental_results", "filters": {"has_chart": True}},
            {"target_scene": "closing"},
        ],
    }
    auto_out = tmp_path / "auto_out.pptx"
    res_auto = compose_from_controllable_recipe(auto_recipe, auto_out, cache_dir=cache_dir)
    assert res_auto["slide_count"] == 3
    assert res_auto["pinned_slides"] == []
    assert res_auto["auto_slides"] == [1, 2, 3]
    assert res_auto["custom_palette"]["primary"] == "0EA5E9"
    assert Package(auto_out.read_bytes()).validate() == []
    assert len(extract_slot_contract(auto_out)["slides"][1]["charts"]) >= 1

    # 4. Hot-swap slide 3 without corrupting neighbor slides 1, 2, 4
    before_c = extract_slot_contract(hybrid_out)
    s1_texts_before = [s["text"] for s in before_c["slides"][0]["slots"]]
    s4_texts_before = [s["text"] for s in before_c["slides"][3]["slots"]]

    swapped_out = tmp_path / "swapped_out.pptx"
    swapped_contract_p = tmp_path / "swapped_contract.json"
    swap_res = swap_deck_slide(
        hybrid_out,
        3,
        "custom:mix_brand#p02",
        out_pptx=swapped_out,
        contract_out=swapped_contract_p,
        mode="flagship_3d",
        style="emerald_cyber",
        cache_dir=cache_dir,
    )
    assert swap_res["swapped_slide"] == 3
    assert swap_res["new_slide_ref"] == "custom:mix_brand#p02"
    assert swap_res["slide_count"] == 4
    assert Package(swapped_out.read_bytes()).validate() == []

    after_c = json.loads(swapped_contract_p.read_text(encoding="utf-8"))
    assert after_c["slide_count"] == 4
    assert [s["text"] for s in after_c["slides"][0]["slots"]] == s1_texts_before
    assert [s["text"] for s in after_c["slides"][3]["slots"]] == s4_texts_before
    s3_joined = " ".join(s["text"] for s in after_c["slides"][2]["slots"])
    assert "结构创新" in s3_joined or "多尺度" in s3_joined


def test_mixed_hue_alignment_and_same_family_swap(tmp_path: Path, monkeypatch) -> None:
    from openppt.control import recipe_composer

    monkeypatch.setenv("OPENPPT_OFFLINE", "1")
    cache = tmp_path / "cache"
    anchor, donor, _ = _build_fixture_decks(tmp_path)
    for path, name in ((anchor, "anchor"), (donor, "donor")):
        register_custom_template(path, name=name, mode="scientific", color_family="nsfc_navy", cache_dir=cache)
    recipe = {
        "mode": "scientific", "style": "auto", "anchor_ref": "custom:anchor",
        "slides": [{"slide_ref": ref} for ref in ("custom:anchor#p01", "custom:donor#p02", "custom:anchor#p03")],
    }
    output = tmp_path / "mixed.pptx"
    contract = tmp_path / "contract.json"
    aligned = []
    align = recipe_composer.align_donor_slides_to_anchor_hue

    def record_alignment(src, dst, sequence):
        aligned.append([i for i, item in enumerate(sequence, 1) if item["source_role"] == "donor"])
        return align(src, dst, sequence)

    monkeypatch.setattr(recipe_composer, "align_donor_slides_to_anchor_hue", record_alignment)
    summary = compose_from_controllable_recipe(recipe, output, contract_out=contract, cache_dir=cache)
    assert summary["hue_align"] is not None and aligned == [[2]]
    swap = swap_deck_slide(output, 2, "custom:donor#p03", contract_out=contract, cache_dir=cache)
    assert swap["recolored"] and aligned == [[2], [2]]
    assert Package(output.read_bytes()).validate() == []
    for override in ({"custom_palette": "#3182CE"}, {"style": "teal_lab"}):
        summary = compose_from_controllable_recipe({**recipe, **override}, output, cache_dir=cache)
        assert summary["recolor"] is not None and summary["hue_align"] is None
    assert aligned == [[2], [2]]


def test_control_sources_contain_zero_middle_dots() -> None:
    root = Path(__file__).resolve().parents[1]
    targets = [
        root / "src" / "openppt" / "control" / "__init__.py",
        root / "src" / "openppt" / "control" / "catalog.py",
        root / "src" / "openppt" / "control" / "recipe_composer.py",
        Path(__file__).resolve(),
    ]
    for fp in targets:
        txt = fp.read_text(encoding="utf-8")
        assert _MID_A not in txt and _MID_B not in txt, f"Forbidden middle dot in {fp}"

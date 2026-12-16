"""Tests for scientific palette diversity, scenario planning, flagship 3D planner, and dark-stage CLI audit."""
from __future__ import annotations

import json
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt

from openppt.assembler.full_stack_recolor import (
    ALL_RECOLOR_PRESETS,
    SOURCE_BANDS,
    align_donor_slides_to_anchor_hue,
    infer_source_band,
    recolor_pptx_full_stack,
)
from openppt.cli import _resolve_audit_palette, main as cli_main
from openppt.engines.composer import build_deck
from openppt.ooxml.package import Package
from openppt.palettes import PALETTES, get_palette, wcag_contrast
from openppt.scene_bank import (
    build_or_load_scientific_bank,
    infer_scientific_style,
    plan_flagship_deck,
    plan_scientific_deck,
)
from openppt.vault.credentials import get_cache_root


def _cool_bank_available() -> bool:
    return (get_cache_root() / "ms_cool" / "catalog" / "cool_slide_bank_v11.json").is_file()


def test_canonical_palettes_aliases_and_recolor_presets(tmp_path: Path) -> None:
    canonical = ("nsfc_navy", "crimson_award", "teal_lab", "academic_purple", "warm_academic", "slate_minimal")
    for name in canonical:
        assert name in PALETTES
        pal = get_palette(name, mode="scientific")
        assert pal.name == name
        assert pal.mode == "scientific"
        assert not pal.is_dark_stage
        assert wcag_contrast(pal.text_main, pal.stage_bg) >= 10.0
        assert wcag_contrast(pal.primary, pal.card_bg) >= 4.5

    alias_pairs = {
        "talent_crimson": "crimson_award",
        "academic_emerald": "teal_lab",
        "biomed_teal": "teal_lab",
        "quantum_indigo": "academic_purple",
        "nature_slate": "slate_minimal",
    }
    for alias, target in alias_pairs.items():
        assert alias in PALETTES
        assert get_palette(alias).name == target

    assert "warm_academic" in ALL_RECOLOR_PRESETS
    assert "slate_minimal" in ALL_RECOLOR_PRESETS
    assert ALL_RECOLOR_PRESETS["warm_academic"]["target_hue"] == pytest.approx(28.0)
    assert ALL_RECOLOR_PRESETS["slate_minimal"]["target_hue"] == pytest.approx(196.0)
    assert ALL_RECOLOR_PRESETS["slate_minimal"]["sat_scale"] == pytest.approx(0.45)
    assert "orange" in SOURCE_BANDS
    assert infer_source_band("warm_academic") == "orange"

    # Verify full-stack recoloring works with the new scientific presets
    src_pptx = tmp_path / "src_blue.pptx"
    out_warm = tmp_path / "out_warm.pptx"
    out_slate = tmp_path / "out_slate.pptx"
    build_deck(
        {
            "topic": "光学测试",
            "mode": "scientific",
            "palette": "nsfc_navy",
            "slides": [{"archetype": "cover", "title": "测试标题"}],
        },
        out_path=src_pptx,
        use_templates=False,
    )
    res_warm = recolor_pptx_full_stack(src_pptx, out_warm, to_style="warm_academic", from_band="blue")
    res_slate = recolor_pptx_full_stack(src_pptx, out_slate, to_style="slate_minimal", from_band="blue")
    assert res_warm["xml_parts_touched"] >= 1 and out_warm.is_file()
    assert res_slate["xml_parts_touched"] >= 1 and out_slate.is_file()
    assert Package(out_warm.read_bytes()).validate() == []
    assert Package(out_slate.read_bytes()).validate() == []


def test_seed_bank_multi_color_and_portable() -> None:
    seed_path = Path(__file__).resolve().parents[1] / "src" / "openppt" / "library" / "scientific_slide_bank_seed.json"
    seed = json.loads(seed_path.read_text(encoding="utf-8"))
    decks = seed["decks"]
    assert len(decks) >= 40
    assert all("path" not in d for d in decks)
    families = {d["color_family"] for d in decks}
    assert families == {"nsfc_navy", "crimson_award", "teal_lab", "academic_purple", "warm_academic", "slate_minimal"}


def test_scientific_auto_style_diversity_and_hash_spread() -> None:
    topics = [
        "人工智能大模型与视觉芯片架构设计",
        "全固态锂电池界面电化学表征研究",
        "肿瘤临床队列多组学与精准免疫治疗",
        "双碳生态催化与海洋微藻固碳机制",
        "每周组会文献汇报与统计理论综述",
        "太赫兹高速无线通信关键技术",
    ]
    resolved_styles: list[str] = []
    anchors: list[str] = []
    bank = build_or_load_scientific_bank()
    for topic in topics:
        plan = plan_scientific_deck(topic, palette="auto", bank=bank)
        resolved_styles.append(plan["resolved_style"])
        anchors.append(plan["anchor_deck"]["name"])
        assert plan["anchor_deck"]["color_family"] == plan["resolved_style"]

    assert len(set(resolved_styles)) >= 4
    assert len(set(anchors)) >= 4

    # Design DNA replaces arbitrary title-hash randomness with stable discipline/genre reasoning:
    # generic unhinted topics consistently use nsfc_navy, while distinct research fields spread cleanly.
    generic_topics = [f"通用学术课题编号 {i}" for i in range(12)]
    generic_styles = {infer_scientific_style(t, "auto") for t in generic_topics}
    assert generic_styles == {"nsfc_navy"}
    field_styles = {
        infer_scientific_style(t, "auto")
        for t in (
            "国家重点研发计划重点项目结题成果汇报",
            "临床肿瘤免疫治疗多组学分析",
            "全固态锂电池界面电化学表征研究",
            "NatureLM 蛋白质结构基础模型文献综述",
            "量子计算超导芯片交叉科学基金申报",
        )
    }
    assert len(field_styles) >= 4


def test_scientific_scenario_matching() -> None:
    bank = build_or_load_scientific_bank()

    p_defense = plan_scientific_deck("毕业论文答辩", palette="auto", bank=bank)
    assert any(k in p_defense["anchor_deck"]["name"] for k in ("答辩", "毕业"))

    p_lit = plan_scientific_deck("组会文献汇报", palette="auto", bank=bank)
    assert p_lit["resolved_style"] == "slate_minimal"
    assert "文献" in p_lit["anchor_deck"]["name"]

    p_award = plan_scientific_deck("科技进步奖申报", palette="auto", bank=bank)
    assert p_award["resolved_style"] == "crimson_award"
    assert "进步奖" in (p_award["anchor_deck"]["name"] + p_award["anchor_deck"]["rel"])

    p_battery = plan_scientific_deck("固态电池材料", palette="auto", bank=bank)
    assert p_battery["resolved_style"] == "warm_academic"

    p_tumor = plan_scientific_deck("肿瘤临床队列", palette="auto", bank=bank)
    assert p_tumor["resolved_style"] == "crimson_award"


@pytest.mark.skipif(not _cool_bank_available(), reason="ModelScope cool_slide_bank_v11.json not cached")
def test_flagship_cold_chain_iot_avoids_algae_and_uses_donors() -> None:
    topic = "星枢冷链：医药疫苗全程温控物联网与失温预警云平台"
    plan = plan_flagship_deck(topic, style="auto")
    anchor = plan["anchor_deck"]
    assert "藻" not in anchor["name"]
    assert abs(float(anchor["size_pt"][0]) - 960.0) <= 4.0
    assert abs(float(anchor["size_pt"][1]) - 540.0) <= 4.0

    donor_slides = [s for s in plan["slides"] if s.get("source_role") == "donor"]
    assert len(donor_slides) >= 1
    assert any(
        s["target_scene"] in (
            "toc",
            "market_charts",
            "tech_architecture",
            "process_workflow",
            "comparison_table",
            "finance_equity",
            "experimental_results",
            "china_or_world_map",
        )
        for s in donor_slides
    )


def test_cli_audit_auto_detects_dark_flagship_stage(tmp_path: Path, capsys) -> None:
    dark_pptx = tmp_path / "dark_flagship.pptx"
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0x06, 0x12, 0x29)

    tb = slide.shapes.add_textbox(Inches(1.0), Inches(1.5), Inches(8.0), Inches(1.2))
    tf = tb.text_frame
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "星枢冷链：医药疫苗全程温控云平台"
    run.font.size = Pt(28)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0x00, 0xD4, 0xFF)
    run.font.name = "HarmonyOS Sans SC Medium"
    prs.save(dark_pptx)

    pkg = Package(dark_pptx.read_bytes())
    resolved_pal = _resolve_audit_palette(pkg, "auto", mode="flagship_3d")
    assert resolved_pal.is_dark_stage
    assert resolved_pal.stage_bg != "F8FAFC"

    rc = cli_main(["audit", str(dark_pptx), "--mode", "flagship_3d"])
    out_json = json.loads(capsys.readouterr().out)
    assert out_json["contrast_issues"] == []
    assert rc in (0, 2)

    # Without explicit p:bg solidFill, a full-bleed dark backdrop shape + light text resolves cleanly to dark stage
    from pptx.enum.shapes import MSO_SHAPE

    no_bg_dark_pptx = tmp_path / "no_bg_dark.pptx"
    prs2 = Presentation()
    prs2.slide_width = Inches(13.333)
    prs2.slide_height = Inches(7.5)
    s2 = prs2.slides.add_slide(prs2.slide_layouts[6])
    bg_rect = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg_rect.fill.solid()
    bg_rect.fill.fore_color.rgb = RGBColor(0x06, 0x12, 0x29)
    tb2 = s2.shapes.add_textbox(Inches(1.0), Inches(1.5), Inches(8.0), Inches(1.2))
    r2 = tb2.text_frame.paragraphs[0].add_run()
    r2.text = "暗色霓虹场景测试文本"
    r2.font.size = Pt(24)
    r2.font.color.rgb = RGBColor(0xF1, 0xF5, 0xF9)
    prs2.save(no_bg_dark_pptx)

    pkg2 = Package(no_bg_dark_pptx.read_bytes())
    resolved_pal2 = _resolve_audit_palette(pkg2, "auto", mode="flagship_3d")
    assert resolved_pal2.is_dark_stage
    assert resolved_pal2.stage_bg != "F8FAFC"

    rc2 = cli_main(["audit", str(no_bg_dark_pptx), "--mode", "flagship_3d"])
    out_json2 = json.loads(capsys.readouterr().out)
    assert out_json2["contrast_issues"] == []
    assert rc2 in (0, 2)

    # Conversely, white text on an inherited white master bgRef (true white-on-white) is caught
    white_on_white_pptx = tmp_path / "white_on_white.pptx"
    prs3 = Presentation()
    prs3.slide_width = Inches(13.333)
    prs3.slide_height = Inches(7.5)
    s3 = prs3.slides.add_slide(prs3.slide_layouts[6])
    tb3 = s3.shapes.add_textbox(Inches(1.0), Inches(1.5), Inches(8.0), Inches(1.2))
    r3 = tb3.text_frame.paragraphs[0].add_run()
    r3.text = "白底白字真实漏检回归"
    r3.font.size = Pt(24)
    r3.font.color.rgb = RGBColor(0xF1, 0xF5, 0xF9)
    prs3.save(white_on_white_pptx)

    cli_main(["audit", str(white_on_white_pptx), "--mode", "auto"])
    out_json3 = json.loads(capsys.readouterr().out)
    assert len(out_json3["contrast_issues"]) == 1 and out_json3["contrast_issues"][0]["bg"] == "FFFFFF"


def test_cli_assemble_scientific_auto_respects_topic_style(tmp_path: Path) -> None:
    out_pptx = tmp_path / "sci_auto.pptx"
    contract_json = tmp_path / "sci_auto_contract.json"
    rc = cli_main([
        "assemble",
        "--topic", "全固态锂电池界面电化学表征研究",
        "--mode", "scientific",
        "--style", "auto",
        "--scenes", "cover,toc,experimental_results,closing",
        "--skip-fonts",
        "-o", str(out_pptx),
        "--contract", str(contract_json),
    ])
    assert rc == 0
    assert out_pptx.is_file() and contract_json.is_file()
    contract = json.loads(contract_json.read_text(encoding="utf-8"))
    assert contract["resolved_style"] == "warm_academic"


def _hue_deg_of_hex(hx: str) -> float:
    import colorsys

    r, g, b = int(hx[0:2], 16) / 255.0, int(hx[2:4], 16) / 255.0, int(hx[4:6], 16) / 255.0
    return colorsys.rgb_to_hsv(r, g, b)[0] * 360.0


def test_cool_recolor_and_donor_alignment_eliminate_burnt_orange_keep_gold(tmp_path: Path) -> None:
    import io
    import zipfile
    from lxml import etree as ET
    from PIL import Image, ImageDraw
    from openppt.assembler.full_stack_recolor import (
        _XML_HEX_RE,
        align_donor_slides_to_anchor_hue,
        transform_hex_color,
    )
    from openppt.assembler.ooxml_splicer import compose_pure_ooxml
    from openppt.ooxml.package import A_NS, P_NS, xml_bytes

    # 1. Direct hex verification under cyan_biotech
    preset = ALL_RECOLOR_PRESETS["cyan_biotech"]
    assert "all_chromatic_keep_gold" in SOURCE_BANDS
    for warm_hex in ("6C2705", "A13B08", "D74F0B", "CE7C00", "FFAA28", "ED7D31"):
        shifted = transform_hex_color(warm_hex, preset, "all_chromatic_keep_gold")
        h_deg = _hue_deg_of_hex(shifted)
        assert 130.0 <= h_deg <= 250.0, f"{warm_hex} -> {shifted} ({h_deg:.1f} deg)"
    assert transform_hex_color("FFC000", preset, "all_chromatic_keep_gold") == "FFC000"
    assert transform_hex_color("FFD700", preset, "all_chromatic_keep_gold") == "FFD700"

    # 2. Build anchor deck (cool blue + un-replaced warm RGB photo + theme accent2=ED7D31)
    anchor_p = tmp_path / "anchor_cool.pptx"
    prs_a = Presentation()
    prs_a.slide_width = Inches(13.333)
    prs_a.slide_height = Inches(7.5)
    blank_a = prs_a.slide_layouts[6]
    a_s1 = prs_a.slides.add_slide(blank_a)
    sh_bg = a_s1.shapes.add_shape(1, Inches(0.5), Inches(0.5), Inches(4.0), Inches(1.0))
    sh_bg.fill.solid()
    sh_bg.fill.fore_color.rgb = RGBColor(0x0A, 0xCF, 0xF0)
    sh_bg.text_frame.text = "锚点封面"
    a_s2 = prs_a.slides.add_slide(blank_a)
    for idx_b, col in enumerate(((0x0A, 0xCF, 0xF0), (0x1A, 0xA7, 0xEE), (0x0F, 0x5A, 0xB7))):
        b_sh = a_s2.shapes.add_shape(1, Inches(0.6 + idx_b * 2.2), Inches(1.0), Inches(2.0), Inches(1.2))
        b_sh.fill.solid()
        b_sh.fill.fore_color.rgb = RGBColor(*col)
        b_sh.text_frame.text = f"模块 {idx_b + 1}"
    # Add opaque warm RGB photo on anchor slide to ensure photo pixels never suppress warm-clash trigger
    warm_photo_p = tmp_path / "warm_photo.png"
    Image.new("RGB", (64, 64), (215, 79, 11)).save(warm_photo_p, format="PNG")
    a_s2.shapes.add_picture(str(warm_photo_p), Inches(8.0), Inches(1.0), Inches(2.0), Inches(2.0))
    prs_a.save(anchor_p)

    # Inject Office orange accent2=#ED7D31 into anchor theme1.xml
    pkg_a = Package(anchor_p.read_bytes())
    t1 = pkg_a.xml("ppt/theme/theme1.xml")
    ac2 = t1.find(f".//{{{A_NS}}}clrScheme/{{{A_NS}}}accent2")
    if ac2 is not None:
        for ch in list(ac2):
            ac2.remove(ch)
        ET.SubElement(ac2, f"{{{A_NS}}}srgbClr", val="ED7D31")
    anchor_p.write_bytes(pkg_a.write({"ppt/theme/theme1.xml": xml_bytes(t1)}))

    # 3. Build donor deck (Slide 4 style: same cool median hue ~190 deg + burnt-orange blocks + gold medal)
    donor_p = tmp_path / "donor_mixed.pptx"
    prs_d = Presentation()
    prs_d.slide_width = Inches(13.333)
    prs_d.slide_height = Inches(7.5)
    d_s1 = prs_d.slides.add_slide(prs_d.slide_layouts[6])
    for idx_c, col in enumerate((
        (0x0A, 0xCF, 0xF0),
        (0x0A, 0xCF, 0xF0),
        (0x18, 0x42, 0x94),
        (0x12, 0x32, 0x6F),
        (0x6C, 0x27, 0x05),
        (0xA1, 0x3B, 0x08),
        (0xD7, 0x4F, 0x0B),
        (0xCE, 0x7C, 0x00),
        (0xFF, 0xAA, 0x28),
        (0xFF, 0xC0, 0x00),
        (0xFF, 0xD7, 0x00),
    )):
        sh = d_s1.shapes.add_shape(1, Inches(0.5 + (idx_c % 4) * 2.5), Inches(0.8 + (idx_c // 4) * 1.6), Inches(2.0), Inches(1.1))
        sh.fill.solid()
        sh.fill.fore_color.rgb = RGBColor(*col)
    # Small alpha PNG orange UI badge on donor slide
    badge_im = Image.new("RGBA", (80, 80), (0, 0, 0, 0))
    ImageDraw.Draw(badge_im).ellipse((10, 10, 70, 70), fill=(215, 79, 11, 220))
    badge_p = tmp_path / "orange_badge.png"
    badge_im.save(badge_p, format="PNG")
    d_s1.shapes.add_picture(str(badge_p), Inches(10.5), Inches(1.0), Inches(1.2), Inches(1.2))
    prs_d.save(donor_p)

    # 4. Splicing via compose_pure_ooxml automatically triggers align_donor_slides_to_anchor_hue
    spliced_p = tmp_path / "spliced.pptx"
    seq = [
        {"src": str(anchor_p), "slide": 1, "source_role": "anchor", "target_scene": "cover"},
        {"src": str(anchor_p), "slide": 2, "source_role": "anchor", "target_scene": "pain_points"},
        {"src": str(donor_p), "slide": 1, "source_role": "donor", "target_scene": "market_charts"},
    ]
    comp_res = compose_pure_ooxml(
        {"anchor_pptx": str(anchor_p), "out_pptx": str(spliced_p), "sequence": seq},
        spliced_p,
    )
    assert comp_res["hue_align"] is not None
    assert comp_res["hue_align"]["anchor_warm_share"] < 0.08
    assert len(comp_res["hue_align"]["aligned_slides"]) == 1
    assert comp_res["hue_align"]["aligned_slides"][0]["slide"] == 3

    with zipfile.ZipFile(spliced_p, "r") as zs:
        sl3_xml = zs.read("ppt/slides/slide3.xml").decode("utf-8")
        for burnt in ("6C2705", "A13B08", "D74F0B", "CE7C00", "FFAA28"):
            assert burnt not in sl3_xml
        assert "FFC000" in sl3_xml and "FFD700" in sl3_xml

    # 5. Full-stack recolor into cyan_biotech also shifts theme1.xml #ED7D31 and keeps gold
    recol_p = tmp_path / "recol_cyan.pptx"
    rec_res = recolor_pptx_full_stack(spliced_p, recol_p, to_style="cyan_biotech", from_band="all_cool")
    assert rec_res["xml_band"] == "all_chromatic_keep_gold"
    with zipfile.ZipFile(recol_p, "r") as zr:
        t1_out = zr.read("ppt/theme/theme1.xml").decode("utf-8")
        assert "ED7D31" not in t1_out
        ac2_vals = [
            hx
            for _, hx, _ in _XML_HEX_RE.findall(t1_out)
            if hx not in ("000000", "FFFFFF", "E7E6E6", "EEECE1", "1F497D")
        ]
        assert any(130.0 <= _hue_deg_of_hex(hx) <= 250.0 for hx in ac2_vals)
        sl3_recol = zr.read("ppt/slides/slide3.xml").decode("utf-8")
        assert "FFC000" in sl3_recol and "FFD700" in sl3_recol
        for _, hx, _ in _XML_HEX_RE.findall(sl3_recol):
            if hx in ("FFC000", "FFD700"):
                continue
            r, g, b = int(hx[0:2], 16) / 255.0, int(hx[2:4], 16) / 255.0, int(hx[4:6], 16) / 255.0
            import colorsys
            hh, ss, _ = colorsys.rgb_to_hsv(r, g, b)
            if ss >= 0.25:
                assert 130.0 <= hh * 360.0 <= 250.0, f"Off-cool color {hx} ({hh*360:.1f})"

    # Direct align_donor_slides_to_anchor_hue preserves explicit idempotency
    aligned2_p = tmp_path / "aligned2.pptx"
    res2 = align_donor_slides_to_anchor_hue(spliced_p, aligned2_p, seq)
    assert res2["aligned_slides"] == []


def test_hero_cluster_coherence_ghost_blur_strip_and_keep_branding(tmp_path: Path) -> None:
    import zipfile
    from lxml import etree as ET
    from PIL import Image, ImageDraw
    from openppt.critic.auditor import audit_and_repair_package
    from openppt.ooxml.package import A_NS, P_NS, xml_bytes
    from openppt.rewriter.faithful_rewriter import rewrite_deck_in_place

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    # 1. Full-slide opaque dark backdrop (>70% slide area) -> must be preserved
    full_bg_p = tmp_path / "full_bg.png"
    Image.new("RGB", (160, 90), (8, 22, 54)).save(full_bg_p, format="PNG")
    bg_pic = s1.shapes.add_picture(str(full_bg_p), Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg_pic.name = "FullBg"

    # 2. Ghost calligraphy-blur PNG behind char_cluster (<70% area, 0.02<=alpha<=0.88 translucent glow) -> must be stripped
    ghost_im = Image.new("RGBA", (320, 120), (0, 0, 0, 0))
    ImageDraw.Draw(ghost_im).rectangle((40, 20, 280, 100), fill=(220, 240, 255, 110))
    ghost_p = tmp_path / "ghost_blur.png"
    ghost_im.save(ghost_p, format="PNG")
    ghost_pic = s1.shapes.add_picture(str(ghost_p), Inches(1.4), Inches(0.8), Inches(9.2), Inches(3.2))
    ghost_pic.name = "GhostBlur"

    # 3. Opaque product showcase PNG overlapping bottom edge of cluster -> must NOT be stripped
    prod_im = Image.new("RGBA", (120, 90), (20, 160, 220, 255))
    prod_p = tmp_path / "product_opaque.png"
    prod_im.save(prod_p, format="PNG")
    prod_pic = s1.shapes.add_picture(str(prod_p), Inches(1.6), Inches(1.1), Inches(2.2), Inches(1.6))
    prod_pic.name = "ProductPhoto"

    # 4. Corner brand PNG logo for keep_branding pass-through verification
    brand_im = Image.new("RGBA", (160, 24), (0, 0, 0, 0))
    ImageDraw.Draw(brand_im).rectangle((8, 4, 152, 20), fill=(200, 230, 255, 220))
    brand_p = tmp_path / "corner_brand.png"
    brand_im.save(brand_p, format="PNG")
    brand_pic = s1.shapes.add_picture(
        str(brand_p),
        Inches(33.8 / 72.0),
        Inches(31.9 / 72.0),
        Inches(316.1 / 72.0),
        Inches(26.7 / 72.0),
    )
    brand_pic.name = "Shape 114"

    # 5. Four single-char hero boxes ("智", "灾", "先", "锋")
    chars = [("智", 1.8), ("灾", 3.6), ("先", 5.4), ("锋", 7.2)]
    for ch, x_in in chars:
        tb = s1.shapes.add_textbox(Inches(x_in), Inches(1.0), Inches(1.6), Inches(2.6))
        tb.name = f"Hero_{ch}"
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = ch
        r.font.size = Pt(120)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    s2 = prs.slides.add_slide(blank)
    r_close = s2.shapes.add_textbox(Inches(3.0), Inches(2.5), Inches(7.0), Inches(1.2)).text_frame.paragraphs[0].add_run()
    r_close.text = "感谢各位专家指导"
    r_close.font.size = Pt(36)
    r_close.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    raw_p = tmp_path / "hero_raw.pptx"
    prs.save(raw_p)

    # Inject gold gradFill on '先' and deliberate out-of-order dark solidFill on '灾' (after <a:cs>)
    pkg = Package(raw_p.read_bytes())
    s1_part = pkg.slides()[0]
    root = pkg.xml(s1_part)
    for sp in root.findall(f".//{{{P_NS}}}sp"):
        txt = "".join(t.text or "" for t in sp.findall(f".//{{{A_NS}}}t")).strip()
        rpr = sp.find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr")
        if rpr is None:
            continue
        for old_f in list(rpr.findall(f"{{{A_NS}}}solidFill")) + list(rpr.findall(f"{{{A_NS}}}gradFill")):
            rpr.remove(old_f)
        if txt == "先":
            gf = ET.Element(f"{{{A_NS}}}gradFill")
            gsl = ET.SubElement(gf, f"{{{A_NS}}}gsLst")
            ET.SubElement(ET.SubElement(gsl, f"{{{A_NS}}}gs", pos="0"), f"{{{A_NS}}}srgbClr", val="FFC000")
            ET.SubElement(ET.SubElement(gsl, f"{{{A_NS}}}gs", pos="100000"), f"{{{A_NS}}}srgbClr", val="FFF6D9")
            rpr.insert(0, gf)
        elif txt == "灾":
            ET.SubElement(rpr, f"{{{A_NS}}}latin", typeface="优设标题黑")
            ET.SubElement(rpr, f"{{{A_NS}}}ea", typeface="演示镇魂行楷")
            ET.SubElement(rpr, f"{{{A_NS}}}cs", typeface="优设标题黑")
            sf = ET.SubElement(rpr, f"{{{A_NS}}}solidFill")
            ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val="0A0C10")
        else:
            sf = ET.Element(f"{{{A_NS}}}solidFill")
            ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val="FFFFFF")
            rpr.insert(0, sf)
    raw_p.write_bytes(pkg.write({s1_part: xml_bytes(root)}))

    # First verify auditor directly repairs dark sibling '灾' in valid ECMA-376 <a:rPr> order
    pal_cyan = get_palette("cyan_biotech", mode="flagship_3d")
    rep_pkg, rep_audit = audit_and_repair_package(
        Package(raw_p.read_bytes()),
        pal_cyan,
        auto_repair=True,
    )
    assert rep_audit["contrast_issues"] == [], rep_audit
    s1_rep = rep_pkg.xml(rep_pkg.slides()[0])
    for sp in s1_rep.findall(f".//{{{P_NS}}}sp"):
        txt = "".join(t.text or "" for t in sp.findall(f".//{{{A_NS}}}t")).strip()
        if txt == "灾":
            rpr = sp.find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr")
            tags = [ch.tag.split("}")[-1] for ch in rpr]
            assert tags.index("solidFill") < tags.index("latin")
            assert rpr.find(f"{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr").get("val") == pal_cyan.light
        elif txt == "先":
            assert sp.find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr/{{{A_NS}}}gradFill") is not None

    # Rewrite with keep_branding=True -> strips GhostBlur, locks polarity, preserves gold, keeps Shape 114
    spec_keep = {
        "style": "cyan_biotech",
        "mode": "flagship_3d",
        "keep_branding": True,
        "slides": {
            "1": {"slots": {"s01_t00": "全", "s01_t01": "程", "s01_t02": "温", "s01_t03": "控"}},
            "2": {"slots": {"s02_t00": "感谢各位专家指导"}},
        },
    }
    rw_keep = tmp_path / "rw_keep.pptx"
    res_keep = rewrite_deck_in_place(raw_p, spec_keep, rw_keep)
    assert res_keep.get("ghost_overlays_removed") == 1
    assert res_keep["privacy_sanitize"]["keep_branding"] is True
    assert Package(rw_keep.read_bytes()).validate() == []

    with zipfile.ZipFile(rw_keep, "r") as zk:
        s1_k = ET.fromstring(zk.read("ppt/slides/slide1.xml"))
        pic_names = [el.find(f".//{{{P_NS}}}cNvPr").get("name") for el in s1_k.findall(f".//{{{P_NS}}}pic")]
        assert "GhostBlur" not in pic_names
        assert "FullBg" in pic_names
        assert "ProductPhoto" in pic_names
        assert "Shape 114" in pic_names
        for sp in s1_k.findall(f".//{{{P_NS}}}sp"):
            txt = "".join(t.text or "" for t in sp.findall(f".//{{{A_NS}}}t")).strip()
            rpr = sp.find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr")
            if txt == "温":
                gf = rpr.find(f"{{{A_NS}}}gradFill")
                assert gf is not None
                assert any(c.get("val") == "FFC000" for c in gf.findall(f".//{{{A_NS}}}srgbClr"))
            elif txt == "程":
                tags = [ch.tag.split("}")[-1] for ch in rpr]
                assert tags.index("solidFill") < tags.index("latin")
                assert rpr.find(f"{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr").get("val") != "0A0C10"

    # Rewrite with keep_branding=False -> strips Shape 114 corner brand too
    spec_strip = {**spec_keep, "keep_branding": False}
    rw_strip = tmp_path / "rw_strip.pptx"
    res_strip = rewrite_deck_in_place(raw_p, spec_strip, rw_strip)
    assert res_strip["privacy_sanitize"]["keep_branding"] is False
    with zipfile.ZipFile(rw_strip, "r") as zs:
        s1_s = ET.fromstring(zs.read("ppt/slides/slide1.xml"))
        pic_names_s = [el.find(f".//{{{P_NS}}}cNvPr").get("name") for el in s1_s.findall(f".//{{{P_NS}}}pic")]
        assert "Shape 114" not in pic_names_s

    # Optional real-fixture guard on cached outputs/deepseek_codex_v2/work/assembled.pptx
    repo_root = Path(__file__).resolve().parents[2]
    cached_assembled = repo_root / "outputs" / "deepseek_codex_v2" / "work" / "assembled.pptx"
    if cached_assembled.is_file():
        seq_real = [
            {"src": str(cached_assembled), "slide": 1, "source_role": "anchor", "target_scene": "cover"},
            {"src": str(cached_assembled), "slide": 2, "source_role": "anchor", "target_scene": "toc"},
            {"src": str(cached_assembled), "slide": 3, "source_role": "anchor", "target_scene": "pain_points"},
            {"src": str(cached_assembled), "slide": 4, "source_role": "donor", "target_scene": "market_charts"},
            {"src": str(cached_assembled), "slide": 5, "source_role": "anchor", "target_scene": "tech_architecture"},
            {"src": str(cached_assembled), "slide": 6, "source_role": "anchor", "target_scene": "closing"},
        ]
        aligned_real = tmp_path / "real_aligned.pptx"
        al_res = align_donor_slides_to_anchor_hue(cached_assembled, aligned_real, seq_real)
        assert any(item["slide"] == 4 for item in al_res["aligned_slides"]), al_res
        spec_real = json.loads((cached_assembled.parent / "rewrite_spec.json").read_text(encoding="utf-8"))
        spec_real["contract"] = str(cached_assembled.parent / "contract.json")
        rw_real = tmp_path / "real_rw.pptx"
        rw_real_res = rewrite_deck_in_place(aligned_real, spec_real, rw_real)
        assert rw_real_res.get("ghost_overlays_removed", 0) >= 1
        assert rw_real_res["audit"]["hard_issues"] == 0
        with zipfile.ZipFile(rw_real, "r") as zr:
            s1_r = ET.fromstring(zr.read("ppt/slides/slide1.xml"))
            pics_r = [el.find(f".//{{{P_NS}}}cNvPr").get("name") for el in s1_r.findall(f".//{{{P_NS}}}pic")]
            assert "Shape 3" not in pics_r
            for sp in s1_r.findall(f".//{{{P_NS}}}sp"):
                txt = "".join(t.text or "" for t in sp.findall(f".//{{{A_NS}}}t")).strip()
                if txt == "温":
                    gf = sp.find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr/{{{A_NS}}}gradFill")
                    assert gf is not None
                    assert any(c.get("val") == "FFC000" for c in gf.findall(f".//{{{A_NS}}}srgbClr"))
            s4_xml = zr.read("ppt/slides/slide4.xml").decode("utf-8", errors="ignore")
            for burnt in ("6C2705", "A13B08", "D74F0B", "CE7C00", "FFAA28"):
                assert burnt not in s4_xml


def test_no_literal_middle_dots_in_modified_files() -> None:
    root = Path(__file__).resolve().parents[1]
    targets = [
        root / "src" / "openppt" / "assembler" / "full_stack_recolor.py",
        root / "src" / "openppt" / "assembler" / "ooxml_splicer.py",
        root / "src" / "openppt" / "critic" / "auditor.py",
        root / "src" / "openppt" / "rewriter" / "faithful_rewriter.py",
        Path(__file__).resolve(),
    ]
    for p in targets:
        text = p.read_text(encoding="utf-8")
        assert "\u00b7" not in text, f"Literal U+00B7 found in {p}"
        assert "\u30fb" not in text, f"Literal U+30FB found in {p}"


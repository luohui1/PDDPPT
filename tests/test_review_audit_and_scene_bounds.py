"""Targeted regression tests for scene bounds, custom template swap isolation, visual audit precision, and delivery verdict."""
from __future__ import annotations

import io
import json
from pathlib import Path
from typing import Any
import zipfile

from lxml import etree as ET
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt
import pytest

from openppt.assembler import compose_pure_ooxml
from openppt.cli import compute_delivery_status, main as cli_main
from openppt.critic.auditor import audit_pptx, inspect_package_visual_risks
from openppt.critic.visual_qa import analyze_rendered_slides
from openppt.ooxml.package import A_NS, P_NS, R_NS
from openppt.rewriter import build_spec_template, extract_slot_contract
import openppt.scene_bank.scene_validator as sv
from openppt.scene_bank import (
    inspect_custom_template,
    plan_and_materialize_custom_template,
    slide_meta_satisfies_scene,
    swap_single_slide_in_assembled,
    verify_contract_scene_structures,
)

REPO_ROOT = Path(__file__).resolve().parents[1]
OUTPUTS_ROOT = REPO_ROOT.parent / "outputs"


def _set_slide_solid_bg(slide: Any, hex_rgb: str) -> None:
    csld = slide._element.find(f"{{{P_NS}}}cSld")
    old = csld.find(f"{{{P_NS}}}bg")
    if old is not None:
        csld.remove(old)
    bg = ET.Element(f"{{{P_NS}}}bg")
    bg_pr = ET.SubElement(bg, f"{{{P_NS}}}bgPr")
    sf = ET.SubElement(bg_pr, f"{{{A_NS}}}solidFill")
    ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hex_rgb.lstrip("#").upper())
    ET.SubElement(bg_pr, f"{{{A_NS}}}effectLst")
    csld.insert(0, bg)


def _add_text(
    slide: Any,
    text: str,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    *,
    pt: float | None = 18.0,
    rgb: tuple[int, int, int] | None = None,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = text
    if pt is not None:
        run.font.size = Pt(pt)
    if rgb is not None:
        run.font.color.rgb = RGBColor(*rgb)
    return tb


def test_kpi_dashboard_rejected_for_workflow_and_closing_nav_help_gates(tmp_path: Path) -> None:
    kpi_slide = {
        "p": 5,
        "scene": "market_charts",
        "hdr": "年度营收与利润增长看板",
        "n_t": 12,
        "charts": 3,
        "tables": 0,
        "pics": 0,
    }
    for wf_sc in ("process_workflow", "timeline_roadmap", "roadmap_timeline", "method_pipeline"):
        assert not slide_meta_satisfies_scene(kpi_slide, wf_sc, mode="flagship_3d")

    valid_workflow = {
        "p": 5,
        "scene": "process_workflow",
        "hdr": "四阶段全链路执行闭环",
        "n_t": 8,
        "charts": 0,
        "tables": 0,
        "pics": 1,
    }
    assert slide_meta_satisfies_scene(valid_workflow, "process_workflow", mode="flagship_3d")

    # Misrouted closing slide carrying an 8-row data table MUST be rejected
    table_tagged_closing = {
        "p": 7,
        "scene": "closing",
        "hdr": "感谢聆听与核心指标附表",
        "n_t": 4,
        "charts": 0,
        "tables": 1,
        "pics": 0,
    }
    assert not slide_meta_satisfies_scene(table_tagged_closing, "closing", mode="flagship_3d")

    # Navigation help / template instructions must be rejected for content scenes
    nav_help_slide = {
        "p": 9,
        "scene": "comparison_table",
        "hdr": "导航帮助与模板说明",
        "n_t": 10,
        "charts": 0,
        "tables": 1,
        "pics": 0,
    }
    assert not slide_meta_satisfies_scene(nav_help_slide, "comparison_table", mode="flagship_3d")

    # Build real OOXML deck with 3 charts on slide 2 (process_workflow), nav-help on slide 3, and a table on slide 4 (closing)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    _add_text(prs.slides.add_slide(blank), "封面主标题", 1.0, 2.0, 8.0, 1.2, pt=40)

    s2 = prs.slides.add_slide(blank)
    for i in range(6):
        _add_text(s2, f"指标卡 {i + 1}", 0.6 + (i % 3) * 4.0, 0.5 + (i // 3) * 0.6, 3.2, 0.5, pt=16)
    for ci in range(3):
        cd = CategoryChartData()
        cd.categories = ["Q1", "Q2", "Q3"]
        cd.add_series(f"S{ci}", (10 + ci, 20 + ci, 35 + ci))
        s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.5 + ci * 4.1), Inches(2.2), Inches(3.8), Inches(3.2), cd)

    s3 = prs.slides.add_slide(blank)
    _add_text(s3, "导航帮助 模板使用说明与图标库替换指南", 0.8, 0.8, 10.0, 1.0, pt=22)
    for bi in range(4):
        _add_text(s3, f"说明条目 {bi}", 0.8, 2.0 + bi * 0.8, 8.0, 0.6, pt=14)

    s4 = prs.slides.add_slide(blank)
    _add_text(s4, "感谢聆听", 1.0, 0.5, 6.0, 0.8, pt=28)
    tbl = s4.shapes.add_table(4, 3, Inches(1.0), Inches(1.8), Inches(9.0), Inches(3.5)).table
    tbl.cell(0, 0).text = "维度"
    tbl.cell(0, 1).text = "方案A"
    tbl.cell(0, 2).text = "方案B"

    deck_p = tmp_path / "kpi_and_closing_mismatch.pptx"
    prs.save(str(deck_p))
    contract = extract_slot_contract(deck_p)
    contract["slide_scenes"] = [
        {"slide": 1, "target_scene": "cover", "deck_name": "d", "orig_p": 1},
        {"slide": 2, "target_scene": "process_workflow", "deck_name": "d", "orig_p": 2},
        {"slide": 3, "target_scene": "comparison_table", "deck_name": "d", "orig_p": 3},
        {"slide": 4, "target_scene": "closing", "deck_name": "d", "orig_p": 4},
    ]
    issues = verify_contract_scene_structures(contract)
    by_slide = {it["slide"]: it["reason"] for it in issues}
    assert by_slide.get(2) == "kpi_charts_in_workflow_scene"
    assert by_slide.get(3) == "nav_help_or_promo_in_content_scene"
    assert by_slide.get(4) == "data_table_or_chart_in_closing_scene"


def test_custom_template_swap_strict_isolation_and_divider_disambiguation(tmp_path: Path, monkeypatch) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # P1: Cover
    s1 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s1, "1A2744")
    _add_text(s1, "企业私有模板主标题", 1.0, 2.2, 9.0, 1.2, pt=44, rgb=(255, 255, 255))

    # P2: Partial-highlight chapter transition slide (1 dark purple item + 2 faint gray items on light slide)
    s2 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s2, "FFFFFF")
    _add_text(s2, "汇报提纲", 0.9, 1.5, 1.8, 3.5, pt=42, rgb=(117, 20, 151))
    _add_text(s2, "01", 3.4, 1.4, 0.8, 0.7, pt=28, rgb=(117, 20, 151))
    _add_text(s2, "研究背景与科学问题", 4.3, 1.4, 5.5, 0.7, pt=24, rgb=(117, 20, 151))
    _add_text(s2, "02", 3.4, 2.6, 0.8, 0.7, pt=28, rgb=(217, 217, 217))
    _add_text(s2, "核心架构与关键方法", 4.3, 2.6, 5.5, 0.7, pt=24, rgb=(217, 217, 217))
    _add_text(s2, "03", 3.4, 3.8, 0.8, 0.7, pt=28, rgb=(217, 217, 217))
    _add_text(s2, "实验评测与工程应用", 4.3, 3.8, 5.5, 0.7, pt=24, rgb=(217, 217, 217))

    # P3: True full-contrast TOC slide (all 3 items high-contrast dark navy)
    s3 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s3, "FFFFFF")
    _add_text(s3, "目录", 1.0, 0.7, 3.0, 0.9, pt=36, rgb=(20, 40, 90))
    for idx, label in enumerate(("01 研究背景与科学问题", "02 核心架构与关键方法", "03 实验评测与工程应用"), start=1):
        _add_text(s3, label, 2.5, 1.2 + idx * 1.1, 7.0, 0.7, pt=22, rgb=(20, 40, 90))

    # P4: Workflow content slide
    s4 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s4, "FFFFFF")
    _add_text(s4, "核心流程架构", 0.8, 0.4, 6.0, 0.7, pt=24, rgb=(20, 40, 90))
    for step_i in range(4):
        _add_text(s4, f"步骤{step_i + 1} 闭环节点说明", 0.8 + step_i * 2.9, 2.2, 2.6, 1.8, pt=15, rgb=(30, 30, 30))

    # P5: Comparison table slide (unused initially when assembling slides 1,3,4,6)
    s5 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s5, "FFFFFF")
    _add_text(s5, "多维指标对比矩阵", 0.8, 0.4, 6.0, 0.7, pt=24, rgb=(20, 40, 90))
    tb5 = s5.shapes.add_table(3, 3, Inches(0.8), Inches(1.6), Inches(11.0), Inches(3.6)).table
    tb5.cell(0, 0).text = "指标"
    tb5.cell(0, 1).text = "基线"
    tb5.cell(0, 2).text = "本文方案"

    # P6: Closing
    s6 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s6, "1A2744")
    _add_text(s6, "感谢各位专家批评指正", 2.0, 2.6, 9.0, 1.2, pt=40, rgb=(255, 255, 255))

    tpl_p = tmp_path / "private_enterprise.pptx"
    prs.save(str(tpl_p))

    prof = inspect_custom_template(tpl_p)
    by_p = {s["p"]: s for s in prof["slides"]}
    assert by_p[2]["scene"] == "section_divider"
    assert by_p[2].get("sub_role") == "chapter_highlight_divider"
    assert by_p[3]["scene"] == "toc"

    # Scene-based assembly MUST pick P3 (true TOC) rather than P2 (partial-highlight divider)
    plan, recipe = plan_and_materialize_custom_template(
        tpl_p,
        "测试私有模板组装",
        scenes=["cover", "toc", "process_workflow", "closing"],
    )
    picked_orig_ps = [s["orig_p"] for s in plan["slides"]]
    assert picked_orig_ps == [1, 3, 4, 6], f"Expected true TOC P3 instead of partial divider P2, got {picked_orig_ps}"

    assembled_p = tmp_path / "assembled.pptx"
    contract_p = tmp_path / "contract.json"
    spec_tpl_p = tmp_path / "spec_template.json"
    compose_pure_ooxml(recipe, assembled_p)
    contract = extract_slot_contract(assembled_p)
    contract["topic"] = "测试私有模板组装"
    contract["mode"] = plan["mode"]
    contract["custom_user_template"] = True
    contract["resolved_style"] = plan["resolved_style"]
    contract["font_profile"] = plan["font_profile"]
    contract["anchor_deck"] = plan["anchor_deck"]
    contract["slide_scenes"] = [
        {"slide": int(s["out_slide"]), "target_scene": s["target_scene"], "deck_name": s["deck_name"], "orig_p": int(s["orig_p"])}
        for s in plan["slides"]
    ]
    contract_p.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")
    spec_tpl_p.write_text(json.dumps(build_spec_template(contract, contract_path=contract_p), ensure_ascii=False, indent=2), encoding="utf-8")

    # Monkeypatch cloud replacement finder so any attempt to touch cloud vaults fails the test immediately
    def _forbid_cloud_vault(**_kwargs: Any) -> dict[str, Any]:
        raise AssertionError("swap_single_slide_in_assembled touched external cloud vault on custom_user_template!")

    monkeypatch.setattr(sv, "_find_verified_replacement_slide", _forbid_cloud_vault)

    # Swap slide 3 to comparison_table -> must pick P5 from user's OWN template!
    sw_ok = swap_single_slide_in_assembled(
        assembled_p,
        contract_p,
        slide_num=3,
        target_scene="comparison_table",
        spec_template_path=spec_tpl_p,
    )
    assert sw_ok["status"] == "swapped"
    assert "P5" in sw_ok["new_source"]
    refreshed_c = json.loads(contract_p.read_text(encoding="utf-8"))
    assert refreshed_c["custom_user_template"] is True

    # A second swap for comparison_table now has NO unused table/8-slot slide left in user's own template -> must raise LookupError!
    with pytest.raises(LookupError, match="已拒绝跨库混入外部模板"):
        swap_single_slide_in_assembled(
            assembled_p,
            contract_p,
            slide_num=3,
            target_scene="comparison_table",
            spec_template_path=spec_tpl_p,
        )


def test_swap_slide_rejects_white_donor_on_dark_black_gold_deck(tmp_path: Path, monkeypatch) -> None:
    prs_anchor = Presentation()
    prs_anchor.slide_width = Inches(13.333)
    prs_anchor.slide_height = Inches(7.5)
    blank = prs_anchor.slide_layouts[6]
    for title in ("黑金封面", "黑金痛点内页", "黑金待换内页", "黑金致谢"):
        sl = prs_anchor.slides.add_slide(blank)
        _set_slide_solid_bg(sl, "0D0E12")
        _add_text(sl, title, 0.8, 0.6, 8.0, 0.8, pt=28, rgb=(255, 217, 102))
        for k in range(4):
            _add_text(sl, f"深色卡片内容 {k}", 0.8 + k * 2.8, 2.5, 2.5, 1.5, pt=15, rgb=(242, 242, 242))
    assembled_p = tmp_path / "black_gold_assembled.pptx"
    prs_anchor.save(str(assembled_p))

    # Candidate 1 (higher cool_score, poisoned pure-white background!)
    prs_white = Presentation()
    prs_white.slide_width = Inches(13.333)
    prs_white.slide_height = Inches(7.5)
    sw_sl = prs_white.slides.add_slide(prs_white.slide_layouts[6])
    _set_slide_solid_bg(sw_sl, "FFFFFF")
    for k in range(5):
        _add_text(sw_sl, f"白底黑字异常页 {k}", 0.8, 0.8 + k * 1.0, 8.0, 0.6, pt=16, rgb=(15, 15, 15))
    white_cap = tmp_path / "white_capsule.pptx"
    prs_white.save(str(white_cap))

    # Candidate 2 (slightly lower cool_score, genuine dark black_gold stage!)
    prs_dark = Presentation()
    prs_dark.slide_width = Inches(13.333)
    prs_dark.slide_height = Inches(7.5)
    sd_sl = prs_dark.slides.add_slide(prs_dark.slide_layouts[6])
    _set_slide_solid_bg(sd_sl, "101218")
    for k in range(5):
        _add_text(sd_sl, f"黑金合规流程节点 {k}", 0.8, 0.8 + k * 1.0, 8.0, 0.6, pt=16, rgb=(255, 232, 175))
    dark_cap = tmp_path / "dark_capsule.pptx"
    prs_dark.save(str(dark_cap))

    fake_bank = {
        "decks": [
            {
                "name": "WhitePoisonDeck",
                "rel": "07/WhitePoisonDeck.pptx",
                "color_family": "black_gold",
                "polarity": "dark",
                "light_text_ratio": 0.9,
                "size_pt": [960, 540],
                "slides": [{"p": 3, "scene": "process_workflow", "hdr": "流程", "n_t": 6, "charts": [], "tables": [], "pic": 1, "vec": 24, "cool_score": 96.0}],
            },
            {
                "name": "TrueBlackGoldDeck",
                "rel": "07/TrueBlackGoldDeck.pptx",
                "color_family": "black_gold",
                "polarity": "dark",
                "light_text_ratio": 0.95,
                "size_pt": [960, 540],
                "slides": [{"p": 4, "scene": "process_workflow", "hdr": "黑金流程", "n_t": 6, "charts": [], "tables": [], "pic": 1, "vec": 24, "cool_score": 82.0}],
            },
        ]
    }
    fake_manifest = {
        "capsules": [
            {"orig_rel": "07/WhitePoisonDeck.pptx", "p": 3, "vault_path": "white_cap"},
            {"orig_rel": "07/TrueBlackGoldDeck.pptx", "p": 4, "vault_path": "dark_cap"},
        ],
        "decks": [],
    }

    import openppt.scene_bank.cool_bank as cb
    import openppt.vault.connectors as vc

    monkeypatch.setattr(cb, "load_cool_bank", lambda _cd=None: fake_bank)
    monkeypatch.setattr(cb, "load_cool_manifest", lambda _cd=None: fake_manifest)
    monkeypatch.setattr(
        vc.MSCoolVault,
        "fetch_file",
        lambda _self, vp, timeout=120: white_cap if vp == "white_cap" else dark_cap,
    )

    c_data = extract_slot_contract(assembled_p)
    c_data["mode"] = "flagship_3d"
    c_data["resolved_style"] = "black_gold"
    c_data["anchor_deck"] = {"name": "AnchorBG", "rel": "07/AnchorBG.pptx", "color_family": "black_gold", "size_pt": [960, 540]}
    c_data["slide_scenes"] = [
        {"slide": 1, "target_scene": "cover", "deck_name": "AnchorBG", "orig_p": 1},
        {"slide": 2, "target_scene": "pain_points", "deck_name": "AnchorBG", "orig_p": 2},
        {"slide": 3, "target_scene": "process_workflow", "deck_name": "AnchorBG", "orig_p": 3},
        {"slide": 4, "target_scene": "closing", "deck_name": "AnchorBG", "orig_p": 4},
    ]
    c_path = tmp_path / "bg_contract.json"
    c_path.write_text(json.dumps(c_data, ensure_ascii=False, indent=2), encoding="utf-8")

    sw_res = swap_single_slide_in_assembled(assembled_p, c_path, slide_num=3, target_scene="process_workflow")
    assert "TrueBlackGoldDeck" in sw_res["new_source"], f"Must reject white-background donor and pick TrueBlackGoldDeck: {sw_res}"
    post_pol = sv._inspect_pptx_slide_polarity(assembled_p, 3)
    assert post_pol["stage_lum"] <= 0.30, f"Swapped slide must preserve dark stage luminance, got {post_pol}"


def test_auditor_no_sz_crash_and_synthetic_defect_detectors(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # S1: Cover with an <a:rPr> lacking numeric sz attribute (regression test for P0-1 max() empty sequence crash)
    s1 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s1, "101A33")
    tb1 = _add_text(s1, "无字号属性防崩溃测试标题文字内容足够长触发测量", 1.0, 1.8, 6.0, 1.0, pt=None, rgb=(255, 255, 255))
    for rpr in tb1._element.findall(f".//{{{A_NS}}}rPr"):
        rpr.attrib.pop("sz", None)

    # S2: Light TOC with faint gray text (#D9D9D9 on #FFFFFF)
    s2 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s2, "FFFFFF")
    _add_text(s2, "目录", 1.0, 0.5, 3.0, 0.8, pt=32, rgb=(20, 40, 90))
    _add_text(s2, "1 背景分析", 2.0, 1.8, 5.0, 0.6, pt=20, rgb=(20, 40, 90))
    _add_text(s2, "2 方法设计", 2.0, 2.7, 5.0, 0.6, pt=20, rgb=(217, 217, 217))
    _add_text(s2, "3 实验结果", 2.0, 3.6, 5.0, 0.6, pt=20, rgb=(210, 210, 210))

    # S3: Section 2.1 + opaque photo added AFTER text box occluding >50% of text box
    s3 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s3, "101A33")
    _add_text(s3, "2.1 核心模块架构", 0.5, 0.4, 5.0, 0.6, pt=22, rgb=(255, 255, 255))
    _add_text(s3, "被上层无人机照片遮挡的底层正文卡片", 1.0, 2.5, 3.5, 1.2, pt=18, rgb=(255, 255, 255))
    photo_p = tmp_path / "opaque_drone.png"
    im_op = Image.new("RGBA", (400, 360), (40, 80, 140, 255))
    ImageDraw.Draw(im_op).rectangle([30, 30, 370, 330], fill=(70, 110, 175, 255))
    im_op.save(photo_p)
    s3.shapes.add_picture(str(photo_p), Inches(0.9), Inches(2.2), width=Inches(3.6), height=Inches(2.4))

    # S4: Section 3.1 + dark slide with stark flat white orphan empty frame
    s4 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s4, "0E1118")
    _add_text(s4, "3.1 性能对标评测", 0.5, 0.4, 5.0, 0.6, pt=22, rgb=(255, 255, 255))
    white_box_png = tmp_path / "empty_white.png"
    Image.new("RGBA", (320, 320), (255, 255, 255, 255)).save(white_box_png)
    s4.shapes.add_picture(str(white_box_png), Inches(7.5), Inches(3.8), width=Inches(2.2), height=Inches(2.2))

    # S5: Section 2.2 backwards jump after 3.1!
    s5 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s5, "FFFFFF")
    _add_text(s5, "2.2 倒序回退章节", 0.5, 0.4, 5.0, 0.6, pt=22, rgb=(20, 30, 60))
    _add_text(s5, "正常高对比度正文说明", 0.8, 2.0, 6.0, 1.0, pt=16, rgb=(20, 20, 20))

    # S6: Closing
    s6 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s6, "101A33")
    _add_text(s6, "感谢聆听", 3.0, 2.8, 6.0, 1.2, pt=40, rgb=(255, 255, 255))

    synth_pptx = tmp_path / "synth_defects.pptx"
    prs.save(str(synth_pptx))

    # Verify CLI `openppt audit` and `audit_pptx` both succeed without crashing on missing sz
    assert cli_main(["audit", str(synth_pptx), "--mode", "flagship_3d"]) in (0, 2)
    rep = audit_pptx(synth_pptx, mode="flagship_3d")
    by_type = {(w["slide"], w["type"]) for w in rep["visual_risks"]}
    assert (2, "faint_low_contrast_text") in by_type
    assert (3, "picture_occludes_text") in by_type
    assert (4, "orphan_empty_frame") in by_type
    assert (5, "section_number_disorder") in by_type

    # Synthetic rendered PNG test for visual_qa.analyze_rendered_slides
    r_dir = tmp_path / "renders"
    r_dir.mkdir()
    im_clean_dark = Image.new("RGB", (1920, 1080), (16, 22, 38))
    draw_cd = ImageDraw.Draw(im_clean_dark)
    for x_c in range(140, 1700, 380):
        draw_cd.rectangle([x_c, 260, x_c + 300, 820], outline=(0, 190, 255), width=4)
        for y_l in range(310, 760, 48):
            draw_cd.line([x_c + 30, y_l, x_c + 260, y_l], fill=(220, 235, 255), width=5)
    im_clean_dark.save(r_dir / "slide_001.png")

    im_bad_dark = im_clean_dark.copy()
    ImageDraw.Draw(im_bad_dark).rectangle([1180, 620, 1760, 960], fill=(255, 255, 255))
    im_bad_dark.save(r_dir / "slide_002.png")
    im_clean_dark.save(r_dir / "slide_003.png")

    vqa = analyze_rendered_slides(r_dir)
    assert vqa["flagged_slides"] == [2]
    assert any(w["slide"] == 2 and w["type"] == "rendered_orphan_white_box" for w in vqa["visual_qa_warnings"])


@pytest.mark.skipif(not OUTPUTS_ROOT.is_dir(), reason="Local review outputs directory not present")
def test_real_review_benchmark_decks_precision_and_zero_false_positives() -> None:
    # 1. Baseline case3_user_edrive_nsfc MUST have 0 false alarms in BOTH OOXML auditor and rendered visual_qa!
    c3_dir = OUTPUTS_ROOT / "custom_tpl_subagent_eval" / "case3_user_edrive_nsfc"
    if (c3_dir / "final.pptx").is_file():
        c3_risks = inspect_package_visual_risks(c3_dir / "final.pptx")
        assert c3_risks == [], f"Expected 0 visual risk false positives on case3_user_edrive_nsfc, got {c3_risks}"
    if (c3_dir / "renders").is_dir():
        c3_vqa = analyze_rendered_slides(c3_dir / "renders")
        assert c3_vqa["flagged_slides"] == [], f"Expected 0 VQA false positives on case3_user_edrive_nsfc, got {c3_vqa}"

    # 2. case1_low_altitude_logistics Slide 5: drone photo occluding left text
    c1_pptx = OUTPUTS_ROOT / "custom_tpl_subagent_eval" / "case1_low_altitude_logistics" / "final.pptx"
    if c1_pptx.is_file():
        c1_risks = inspect_package_visual_risks(c1_pptx)
        assert any(r["slide"] == 5 and r["type"] == "picture_occludes_text" for r in c1_risks), c1_risks

    # 3. 13_deepsea_mining_auv_8p Slide 5: 3 stark white empty boxes on dark slide
    ds_dir = OUTPUTS_ROOT / "hy_wild_swarm_10x" / "13_deepsea_mining_auv_8p"
    if (ds_dir / "final.pptx").is_file():
        ds_risks = inspect_package_visual_risks(ds_dir / "final.pptx")
        assert any(r["slide"] == 5 and r["type"] == "orphan_empty_frame" for r in ds_risks), ds_risks
    if (ds_dir / "renders").is_dir():
        ds_vqa = analyze_rendered_slides(ds_dir / "renders")
        assert 5 in ds_vqa["flagged_slides"], ds_vqa
        assert any(w["slide"] == 5 and w["type"] == "rendered_orphan_white_box" for w in ds_vqa["visual_qa_warnings"])

    # 4. case2_tsinghua_academic_custom: Slide 2 faint gray TOC items + Slide 5 duplicate chapter 02 (01 -> 02 -> 02)
    c2_pptx = OUTPUTS_ROOT / "custom_tpl_subagent_eval" / "case2_tsinghua_academic_custom" / "final.pptx"
    if c2_pptx.is_file():
        c2_risks = inspect_package_visual_risks(c2_pptx)
        assert any(r["slide"] == 2 and r["type"] == "faint_low_contrast_text" for r in c2_risks), c2_risks
        assert any(r["slide"] == 5 and r["type"] == "section_number_disorder" for r in c2_risks), c2_risks

    # 5. 16_deepseek_r1_paper_8p: Slide 6 backwards jump (2.1 -> 3.1 -> 2.2)
    r1_pptx = OUTPUTS_ROOT / "hy_wild_swarm_10x" / "16_deepseek_r1_paper_8p" / "final.pptx"
    if r1_pptx.is_file():
        r1_risks = inspect_package_visual_risks(r1_pptx)
        assert any(r["slide"] == 6 and r["type"] == "section_number_disorder" for r in r1_risks), r1_risks


def test_delivery_status_transitions_strict_exit_code_and_scaffold_review(tmp_path: Path, capsys, monkeypatch) -> None:
    # 1. Unit-verify all 4 delivery_status states
    st_failed = compute_delivery_status(
        {"audit": {"hard_issues": 1, "leaks": [{"slide": 2, "pattern": "Lorem ipsum"}], "layout_warnings": []}},
        render_dir=tmp_path,
    )
    assert st_failed["state"] == "blocked"
    assert [(h["slide"], h["code"]) for h in st_failed["hard_list"]] == [(2, "template_text_leak")]
    assert st_failed["deliverable"] is False
    assert 2 in st_failed["flagged_slides"]

    st_unverified = compute_delivery_status(
        {"audit": {"hard_issues": 0, "layout_warnings": []}},
        render_dir=None,
    )
    assert st_unverified["state"] == "visual_unverified"
    assert st_unverified["deliverable"] is False
    assert st_unverified["visual_verified"] is False

    st_review_from_audit = compute_delivery_status(
        {
            "audit": {
                "hard_issues": 0,
                "layout_warnings": [{"slide": 5, "type": "picture_occludes_text", "detail": "occluded"}],
            },
            "rendered_visual_qa": {"rendered_slides": 6, "flagged_slides": [], "visual_qa_warnings": []},
        },
        render_dir=tmp_path,
    )
    assert st_review_from_audit["state"] == "visual_review_required"
    assert st_review_from_audit["deliverable"] is False
    assert st_review_from_audit["flagged_slides"] == [5]

    st_deliverable = compute_delivery_status(
        {
            "audit": {"hard_issues": 0, "layout_warnings": []},
            "rendered_visual_qa": {"rendered_slides": 6, "flagged_slides": [], "visual_qa_warnings": []},
        },
        render_dir=tmp_path,
    )
    assert st_deliverable["state"] == "deliverable"
    assert st_deliverable["deliverable"] is True
    assert st_deliverable["visual_verified"] is True
    assert st_deliverable["flagged_slides"] == []
    assert st_deliverable["blocking_reasons"] == []

    # 2. End-to-end CLI `openppt assemble` (--max-donors + scaffold_review) & `openppt rewrite` (--strict-delivery)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s1, "16264C")
    _add_text(s1, "高精测试汇报主题", 1.0, 2.2, 8.0, 1.2, pt=40, rgb=(255, 255, 255))

    s2 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s2, "FFFFFF")
    _add_text(s2, "核心技术方案", 0.8, 0.5, 6.0, 0.7, pt=24, rgb=(20, 40, 90))
    for i in range(4):
        _add_text(s2, f"模块节点 {i + 1} 关键机理", 0.8 + i * 2.9, 2.3, 2.6, 1.5, pt=15, rgb=(25, 25, 25))

    s3 = prs.slides.add_slide(blank)
    _set_slide_solid_bg(s3, "16264C")
    _add_text(s3, "感谢各位专家聆听", 2.0, 2.6, 8.0, 1.2, pt=38, rgb=(255, 255, 255))

    user_tpl = tmp_path / "clean_tpl.pptx"
    prs.save(str(user_tpl))

    assembled_p = tmp_path / "assembled_cli.pptx"
    contract_p = tmp_path / "contract_cli.json"
    spec_p = tmp_path / "spec_cli.json"

    rc_asm = cli_main([
        "assemble",
        "--template", str(user_tpl),
        "--topic", "三维高斯实时渲染",
        "--max-donors", "0",
        "--skip-fonts",
        "-o", str(assembled_p),
        "--contract", str(contract_p),
        "--spec-template", str(spec_p),
    ])
    assert rc_asm == 0
    asm_out = json.loads(capsys.readouterr().out)
    assert "auto_repair_failures" in asm_out
    assert "scaffold_review" in asm_out
    assert asm_out["scaffold_review"]["anchor_slides"] == 3
    assert asm_out["scaffold_review"]["donor_slides"] == []
    assert len(asm_out["scaffold_review"]["per_slide_structure"]) == 3

    # Fill spec_template cleanly
    spec_data = json.loads(spec_p.read_text(encoding="utf-8"))
    for sl_val in (spec_data.get("slides") or {}).values():
        slots_d = sl_val.get("slots") or {}
        for k, v in list(slots_d.items()):
            if isinstance(v, str) and v.startswith("["):
                slots_d[k] = "三维高斯辐射场高保真加速"
    filled_spec_p = tmp_path / "rewrite_spec.json"
    filled_spec_p.write_text(json.dumps(spec_data, ensure_ascii=False, indent=2), encoding="utf-8")

    final_p = tmp_path / "final_cli.pptx"
    # Without --render-dir: default exit code is 0, delivery_status.state == "visual_unverified"
    rc_rw_default = cli_main(["rewrite", str(assembled_p), "--spec", str(filled_spec_p), "--contract", str(contract_p), "-o", str(final_p)])
    assert rc_rw_default == 0
    rw_out_default = json.loads(capsys.readouterr().out)
    assert rw_out_default["delivery_status"]["state"] == "visual_unverified"

    # With --strict-delivery and no --render-dir: returns exit code 3!
    rc_rw_strict_unver = cli_main([
        "rewrite", str(assembled_p), "--spec", str(filled_spec_p), "--contract", str(contract_p), "-o", str(final_p), "--strict-delivery"
    ])
    assert rc_rw_strict_unver == 3
    _ = capsys.readouterr()

    # With --render-dir + clean rendered PNGs + --strict-delivery: returns exit code 0 and state == "deliverable"!
    render_dir = tmp_path / "final_renders"

    def _fake_render(_pptx_in: Path, out_dir: Path) -> dict[str, Any]:
        out_dir.mkdir(parents=True, exist_ok=True)
        for idx in range(1, 4):
            im = Image.new("RGB", (960, 540), (245, 247, 252))
            dr = ImageDraw.Draw(im)
            for row_y in range(110, 450, 52):
                dr.rectangle([80, row_y, 420, row_y + 28], fill=(28, 52, 104))
                dr.rectangle([500, row_y, 860, row_y + 28], fill=(28, 52, 104))
            im.save(out_dir / f"slide_{idx:03d}.png")
        return {"status": "ok", "slides": 3}

    import openppt.cli as cli_mod

    monkeypatch.setattr(cli_mod, "render_pptx_to_pngs", _fake_render)
    rc_rw_strict_ok = cli_main([
        "rewrite",
        str(assembled_p),
        "--spec", str(filled_spec_p),
        "--contract", str(contract_p),
        "--render-dir", str(render_dir),
        "--strict-delivery",
        "-o", str(final_p),
    ])
    assert rc_rw_strict_ok == 0
    rw_out_ok = json.loads(capsys.readouterr().out)
    assert rw_out_ok["delivery_status"]["state"] == "deliverable"
    assert rw_out_ok["delivery_status"]["deliverable"] is True


def test_svg_blip_orphan_frame_and_assemble_auto_repair_failures_recorded(tmp_path: Path, capsys, monkeypatch) -> None:
    # 1. Inject an SVG-blip (<asvg:svgBlip>) white empty frame onto a dark slide where raster fallback is transparent
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    sl = prs.slides.add_slide(blank)
    _set_slide_solid_bg(sl, "0C101B")
    _add_text(sl, "深色页面主标题", 0.8, 0.5, 6.0, 0.8, pt=28, rgb=(255, 255, 255))
    trans_png = tmp_path / "trans_fallback.png"
    Image.new("RGBA", (200, 200), (0, 0, 0, 0)).save(trans_png)
    pic_sh = sl.shapes.add_picture(str(trans_png), Inches(6.5), Inches(3.2), width=Inches(2.5), height=Inches(2.2))

    raw_pptx = tmp_path / "svg_frame_raw.pptx"
    prs.save(str(raw_pptx))

    asvg_ns = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    with zipfile.ZipFile(str(raw_pptx), "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist() if not n.endswith("/")}
    zmap["ppt/media/frame_white.svg"] = (
        b'<svg xmlns="http://www.w3.org/2000/svg" width="240" height="200">'
        b'<rect x="0" y="0" width="240" height="200" fill="#FFFFFF"/></svg>'
    )
    rels_rt = ET.fromstring(zmap["ppt/slides/_rels/slide1.xml.rels"])
    ET.SubElement(
        rels_rt,
        f"{{{rel_ns}}}Relationship",
        Id="rIdSvg99",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target="../media/frame_white.svg",
    )
    zmap["ppt/slides/_rels/slide1.xml.rels"] = ET.tostring(rels_rt, xml_declaration=True, encoding="UTF-8", standalone="yes")

    sl_rt = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    blip = sl_rt.find(f".//{{{A_NS}}}blip")
    ext_lst = ET.SubElement(blip, f"{{{A_NS}}}extLst")
    ext_el = ET.SubElement(ext_lst, f"{{{A_NS}}}ext", uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}")
    svg_blip = ET.SubElement(ext_el, f"{{{asvg_ns}}}svgBlip")
    svg_blip.set(f"{{{R_NS}}}embed", "rIdSvg99")
    zmap["ppt/slides/slide1.xml"] = ET.tostring(sl_rt, xml_declaration=True, encoding="UTF-8", standalone="yes")

    svg_pptx = tmp_path / "svg_frame.pptx"
    with zipfile.ZipFile(str(svg_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    svg_risks = inspect_package_visual_risks(svg_pptx)
    assert any(r["slide"] == 1 and r["type"] == "orphan_empty_frame" for r in svg_risks), svg_risks

    # 2. Verify `_cmd_assemble` captures auto-swap exceptions into `auto_repair_failures` instead of swallowing them
    import openppt.cli as cli_mod

    anchor_src = tmp_path / "mismatched_anchor.pptx"
    prs2 = Presentation()
    prs2.slide_width = Inches(13.333)
    prs2.slide_height = Inches(7.5)
    b2 = prs2.slide_layouts[6]
    _add_text(prs2.slides.add_slide(b2), "封面", 1.0, 2.0, 6.0, 1.0, pt=36)
    # Slide 2 only has 1 text slot (triggers cover_or_divider_in_content_scene / comparison_table_missing_structure)
    _add_text(prs2.slides.add_slide(b2), "空洞单框页", 1.0, 2.0, 6.0, 1.0, pt=24)
    _add_text(prs2.slides.add_slide(b2), "感谢聆听", 1.0, 2.0, 6.0, 1.0, pt=36)
    prs2.save(str(anchor_src))

    fake_plan = {
        "mode": "scientific",
        "custom_user_template": False,
        "topic": "测试异常上报",
        "resolved_style": "nsfc_navy",
        "font_profile": {},
        "anchor_deck": {"name": "FakeSciAnchor", "rel": "FakeSciAnchor.pptx", "color_family": "nsfc_navy", "size_pt": [960, 540]},
        "slides": [
            {"out_slide": 1, "target_scene": "cover", "source_role": "anchor", "deck_name": "FakeSciAnchor", "orig_p": 1},
            {"out_slide": 2, "target_scene": "comparison_table", "source_role": "donor", "deck_name": "ExternalDonorDeck", "orig_p": 2},
            {"out_slide": 3, "target_scene": "closing", "source_role": "anchor", "deck_name": "FakeSciAnchor", "orig_p": 3},
        ],
    }
    fake_recipe = {
        "mode": "scientific",
        "topic": "测试异常上报",
        "resolved_style": "nsfc_navy",
        "font_profile": {},
        "anchor_pptx": str(anchor_src),
        "anchor_color_family": "nsfc_navy",
        "bg_mode": "donor",
        "strip_timing_audio": True,
        "sequence": [
            {"src": str(anchor_src), "slide": 1, "orig_p": 1, "source_role": "anchor", "target_scene": "cover", "color_family": "nsfc_navy"},
            {"src": str(anchor_src), "slide": 2, "orig_p": 2, "source_role": "donor", "target_scene": "comparison_table", "color_family": "nsfc_navy"},
            {"src": str(anchor_src), "slide": 3, "orig_p": 3, "source_role": "anchor", "target_scene": "closing", "color_family": "nsfc_navy"},
        ],
    }

    monkeypatch.setattr(cli_mod, "plan_scientific_deck", lambda *_a, **_kw: fake_plan)
    monkeypatch.setattr(cli_mod, "materialize_scientific_plan", lambda *_a, **_kw: dict(fake_recipe))

    def _boom_swap(*_a: Any, **_kw: Any) -> dict[str, Any]:
        raise RuntimeError("vault candidate exhausted for comparison_table")

    monkeypatch.setattr(cli_mod, "swap_single_slide_in_assembled", _boom_swap)

    out_asm2 = tmp_path / "asm2.pptx"
    out_c2 = tmp_path / "c2.json"
    rc2 = cli_main([
        "assemble",
        "--mode", "scientific",
        "--topic", "测试异常上报",
        "--max-donors", "1",
        "--skip-fonts",
        "-o", str(out_asm2),
        "--contract", str(out_c2),
    ])
    assert rc2 == 0
    out_json2 = json.loads(capsys.readouterr().out)
    assert len(out_json2["auto_repair_failures"]) == 1
    assert out_json2["auto_repair_failures"][0]["slide"] == 2
    assert "vault candidate exhausted" in out_json2["auto_repair_failures"][0]["error"]
    assert out_json2["scaffold_review"]["anchor_slides"] == 2
    assert out_json2["scaffold_review"]["donor_slides"] == [
        {"slide": 2, "deck_name": "ExternalDonorDeck", "target_scene": "comparison_table"}
    ]


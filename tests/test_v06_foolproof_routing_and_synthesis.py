"""Comprehensive unit and integration tests for OpenPPT v0.6.0 Track-A:
1. Anchor Cleanliness & OKLCH Aesthetic Restraint Gate (`cool_bank.py`, `scientific_bank.py`)
2. Hard Structural Validation for `toc`, `section_divider`, and `closing` (`scene_validator.py`)
3. Deterministic Scene Sequence Order Normalization (`normalize_scene_sequence`)
4. Automatic Same-Master Native OOXML Slide Synthesis (`source_role="anchor_synth"`, `ooxml_splicer.py`)
"""
from __future__ import annotations

from pathlib import Path
from typing import Any
import zipfile

from lxml import etree as ET
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
import pytest

from openppt.assembler.ooxml_splicer import BACKDROP_GRAFT_NAME, compose_pure_ooxml
from openppt.assembler.shell_harmonizer import auto_build_harmonize_spec, harmonize_assembled_shell
from openppt.ooxml.package import A_NS, P_NS, Package
from openppt.palettes import wcag_contrast
from openppt.rewriter import rewrite_deck_in_place
from openppt.rewriter.slot_contract import build_spec_template, extract_slot_contract
from openppt.scene_bank.cool_bank import (
    STYLE_FONT_PROFILES,
    _slide_matches_scene,
    compute_flagship_restraint_and_cleanliness,
    load_cool_bank,
    plan_flagship_deck,
    recommend_flagship_catalog,
    search_flagship_decks,
)
from openppt.scene_bank.scene_validator import (
    has_monotonic_chapter_list,
    inspect_pptx_slides_ooxml,
    is_true_closing_meta,
    is_true_section_divider_meta,
    is_true_toc_meta,
    normalize_scene_sequence,
    slide_meta_satisfies_scene,
    verify_contract_scene_structures,
)
from openppt.scene_bank.scientific_bank import (
    SCIENTIFIC_FONT_PROFILES,
    _sci_slide_affinity,
    build_or_load_scientific_bank,
    compute_scientific_restraint_and_cleanliness,
    plan_scientific_deck,
    recommend_scientific_catalog,
    search_scientific_decks,
)


def _new_widescreen_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(13.333333)
    prs.slide_height = Inches(7.5)
    return prs


def _set_solid_bg(slide: Any, hex_rgb: str) -> None:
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


def _add_textbox(
    slide: Any,
    text: str,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    *,
    pt: float = 18.0,
    rgb: tuple[int, int, int] = (20, 30, 50),
    bold: bool = False,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(pt)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(*rgb)
    return tb


def _clean_flagship_slides() -> list[dict[str, Any]]:
    return [
        {"p": 1, "scene": "cover", "cool_score": 90.0, "hdr": "智能系统总体汇报", "n_t": 3, "u_sum": 22, "pic": 1, "vec": 18, "charts": [], "tables": []},
        {"p": 2, "scene": "toc", "cool_score": 88.0, "hdr": "汇报目录 CONTENTS", "n_t": 8, "u_sum": 48, "pic": 0, "vec": 20, "charts": [], "tables": []},
        {"p": 3, "scene": "section_divider", "cool_score": 86.0, "hdr": "PART 01 核心背景", "n_t": 3, "u_sum": 22, "max_pt": 42.0, "pic": 0, "vec": 12, "charts": [], "tables": []},
        {"p": 4, "scene": "pain_points", "cool_score": 86.0, "hdr": "行业关键挑战分析", "n_t": 9, "u_sum": 64, "pic": 1, "vec": 24, "charts": [], "tables": []},
        {"p": 5, "scene": "tech_architecture", "cool_score": 89.0, "hdr": "系统总体技术架构", "n_t": 11, "u_sum": 78, "pic": 1, "vec": 28, "charts": [], "tables": []},
        {"p": 6, "scene": "process_workflow", "cool_score": 85.0, "hdr": "闭环协同工作流程", "n_t": 10, "u_sum": 70, "pic": 0, "vec": 26, "charts": [], "tables": []},
        {"p": 7, "scene": "market_charts", "cool_score": 88.0, "hdr": "市场规模增长趋势", "n_t": 7, "u_sum": 52, "pic": 0, "vec": 16, "charts": [{"type": "bar"}], "tables": []},
        {"p": 8, "scene": "comparison_table", "cool_score": 87.0, "hdr": "核心指标对比矩阵", "n_t": 8, "u_sum": 60, "pic": 0, "vec": 14, "charts": [], "tables": [{"rows": 5, "cols": 4, "merged": False}]},
        {"p": 9, "scene": "business_model", "cool_score": 84.0, "hdr": "商业合作与落地模式", "n_t": 9, "u_sum": 66, "pic": 1, "vec": 22, "charts": [], "tables": []},
        {"p": 10, "scene": "timeline_roadmap", "cool_score": 84.0, "hdr": "阶段演进规划路线", "n_t": 9, "u_sum": 62, "pic": 0, "vec": 22, "charts": [], "tables": []},
        {"p": 11, "scene": "case_impact", "cool_score": 84.0, "hdr": "典型应用验证成效", "n_t": 8, "u_sum": 58, "pic": 2, "vec": 20, "charts": [], "tables": []},
        {"p": 12, "scene": "closing", "cool_score": 88.0, "hdr": "感谢聆听 敬请指正", "n_t": 2, "u_sum": 16, "pic": 0, "vec": 14, "charts": [], "tables": []},
    ]


# ---------------------------------------------------------------------------
# 1. Anchor Cleanliness & OKLCH Aesthetic Restraint Gate
# ---------------------------------------------------------------------------


def test_dirty_and_garish_anchors_demoted_below_clean_anchors_and_exposed_in_catalog() -> None:
    # Decks the round-2 render review kept on the dirty list (a defect still visible in the cleaned vault).
    named_dirty_flagship = [
        "15-冠维科技",
        "17-蓝星慧聚",
        "36-矿井",
    ]
    clean_deck = {
        "id": "CLEAN_RESTRAINED",
        "name": "02-深空智算标准旗舰母版",
        "rel": "decks/02-深空智算标准旗舰母版.pptx",
        "mb": 14.0,
        "size_pt": [960.0, 540.0],
        "n_slides": 12,
        "color_family": "neon_blue",
        "polarity": "dark",
        "light_text_ratio": 0.98,
        "deck_cool_score": 88.0,
        "cover_editable": True,
        "total_charts": 1,
        "total_tables": 1,
        "unique_scenes": 11,
        "accents": ["#38BDF8", "#1E3A8A", "#0F172A"],
        "slides": _clean_flagship_slides(),
    }

    # Unseen template name with garish >=3 high-chroma OKLCH hue families (C > 0.17), photo walls, and contest boilerplate
    garish_unseen_deck = {
        "id": "UNSEEN_GARISH",
        "name": "99-未知高饱和多色块模板",
        "rel": "decks/99-未知高饱和多色块模板.pptx",
        "mb": 20.0,
        "size_pt": [960.0, 540.0],
        "n_slides": 12,
        "color_family": "neon_blue",
        "polarity": "dark",
        "light_text_ratio": 0.55,
        "deck_cool_score": 106.0,
        "cover_editable": False,
        "total_charts": 2,
        "total_tables": 2,
        "unique_scenes": 11,
        "accents": ["#FF0055", "#00FF33", "#0044FF", "#FFAA00"],
        "slides": [
            {**s, "pic": 14, "hdr": f"互联网+创新创业大赛 某科技有限公司 {s['hdr']}"}
            for s in _clean_flagship_slides()
        ],
    }

    clean_c, clean_r, _ = compute_flagship_restraint_and_cleanliness(clean_deck)
    garish_c, garish_r, _ = compute_flagship_restraint_and_cleanliness(garish_unseen_deck)
    assert clean_c >= 85.0 and clean_r >= 85.0
    assert garish_r < 55.0, f"Expected garish >=3 high-chroma hues to lower restraint_score, got {garish_r}"
    assert garish_c < 45.0, f"Expected garish/uneditable/photo-wall deck to score <45 cleanliness, got {garish_c}"

    dirty_decks = [
        {
            **clean_deck,
            "id": f"DIRTY_{i}",
            "name": nm,
            "rel": f"decks/{nm}.pptx",
            "deck_cool_score": 108.0,
        }
        for i, nm in enumerate(named_dirty_flagship)
    ]
    synthetic_cool_bank = {"decks": [*dirty_decks, garish_unseen_deck, clean_deck]}

    for nm in named_dirty_flagship:
        dc, _dr, dpen = compute_flagship_restraint_and_cleanliness({"name": nm, "rel": f"decks/{nm}.pptx", "slides": _clean_flagship_slides()})
        assert dc < 50.0 and dpen >= 60.0, f"Dirty flagship {nm} must carry strong dirty penalty, got clean={dc}, pen={dpen}"

    plan_f = plan_flagship_deck(
        "工业具身双臂巡检机器人技术汇报",
        style="neon_blue",
        scenes=["cover", "toc", "pain_points", "tech_architecture", "market_charts", "comparison_table", "closing"],
        bank=synthetic_cool_bank,
        manifest={"decks": [], "capsules": []},
        record_usage=False,
    )
    assert plan_f["anchor_deck"]["name"] == "02-深空智算标准旗舰母版"
    assert plan_f["cleanliness_score"] >= 85.0
    assert plan_f["anchor_deck"]["cleanliness_score"] >= 85.0

    # Explicit --anchor-deck query still honors user override
    explicit_f = plan_flagship_deck(
        "工业具身双臂巡检机器人技术汇报",
        style="neon_blue",
        anchor_query="17-蓝星慧聚",
        scenes=["cover", "toc", "pain_points", "closing"],
        bank=synthetic_cool_bank,
        manifest={"decks": [], "capsules": []},
        record_usage=False,
    )
    assert explicit_f["anchor_deck"]["name"] == "17-蓝星慧聚"

    cat_f = recommend_flagship_catalog(
        "工业具身双臂巡检机器人技术汇报",
        style="neon_blue",
        bank=synthetic_cool_bank,
    )
    assert len(cat_f["candidates"]) >= 1
    assert all("cleanliness_score" in c and "restraint_score" in c for c in cat_f["candidates"])
    assert cat_f["candidates"][0]["anchor_query"] == "02-深空智算标准旗舰母版"
    assert all(c["anchor_query"] not in set(named_dirty_flagship) for c in cat_f["candidates"])

    ranked_f = search_flagship_decks(synthetic_cool_bank, style="neon_blue", top_k=10)
    assert ranked_f[0]["name"] == "02-深空智算标准旗舰母版"

    # Scientific bank dirty demotion & catalog cleanliness exposure
    named_dirty_sci = [
        "学术答辩-08",
        "3深蓝白色系-国家自然科学项目申请答辩结题汇报PPT",
        "高性能全固态锂电池(蓝）",
    ]
    clean_sci_deck = {
        "id": "sci/clean_academic.pptx",
        "name": "学术答辩静 (15)-无校徽纯净学术母版",
        "rel": "sci/clean_academic.pptx",
        "path": "sci/clean_academic.pptx",
        "mb": 3.5,
        "size_pt": [960.0, 540.0],
        "n_slides": 12,
        "color_family": "nsfc_navy",
        "deck_cool_score": 86.0,
        "cover_editable": True,
        "total_charts": 1,
        "total_tables": 1,
        "unique_scenes": 10,
        "accents": ["#1E3A8A", "#2563EB", "#64748B"],
        "slides": [
            {
                **s,
                "charts": len(s["charts"]),
                "tables": len(s["tables"]),
                "pics": s["pic"],
            }
            for s in _clean_flagship_slides()
        ],
    }
    dirty_sci_decks = [
        {
            **clean_sci_deck,
            "id": f"sci/dirty_{i}.pptx",
            "name": nm,
            "rel": f"sci/{nm}.pptx",
            "path": f"sci/{nm}.pptx",
            "deck_cool_score": 105.0,
        }
        for i, nm in enumerate(named_dirty_sci)
    ]
    garish_sci_deck = {
        **clean_sci_deck,
        "id": "sci/garish_multi_hue.pptx",
        "name": "依托单位模板-高彩多色校徽版",
        "rel": "sci/garish_multi_hue.pptx",
        "path": "sci/garish_multi_hue.pptx",
        "deck_cool_score": 104.0,
        "cover_editable": False,
        "accents": ["#FF0044", "#00EE33", "#0055FF", "#FFBB00"],
        "slides": [
            {
                **s,
                "charts": len(s["charts"]),
                "tables": len(s["tables"]),
                "pics": 9,
                "hdr": f"依托单位：XX大学XX学院 {s['hdr']}",
            }
            for s in _clean_flagship_slides()
        ],
    }
    sci_bank = {"decks": [*dirty_sci_decks, garish_sci_deck, clean_sci_deck]}

    for nm in named_dirty_sci:
        sc_clean, _sc_rest, sc_pen = compute_scientific_restraint_and_cleanliness({"name": nm, "rel": f"sci/{nm}.pptx", "slides": clean_sci_deck["slides"]})
        assert sc_clean < 50.0 and sc_pen >= 60.0

    plan_s = plan_scientific_deck(
        "视觉语言模型对齐机制研究",
        palette="nsfc_navy",
        scenes=["cover", "toc", "pain_points", "tech_architecture", "market_charts", "comparison_table", "closing"],
        bank=sci_bank,
        record_usage=False,
    )
    assert plan_s["anchor_deck"]["name"] == "学术答辩静 (15)-无校徽纯净学术母版"
    assert plan_s["cleanliness_score"] >= 85.0

    cat_s = recommend_scientific_catalog("视觉语言模型对齐机制研究", palette="nsfc_navy", bank=sci_bank)
    assert cat_s["candidates"][0]["anchor_query"] == "学术答辩静 (15)-无校徽纯净学术母版"
    assert all("cleanliness_score" in c and "restraint_score" in c for c in cat_s["candidates"])
    assert all(c["anchor_query"] not in set(named_dirty_sci) for c in cat_s["candidates"])

    ranked_s = search_scientific_decks(sci_bank, color_family="nsfc_navy", top_k=10)
    assert ranked_s[0]["name"] == "学术答辩静 (15)-无校徽纯净学术母版"


# ---------------------------------------------------------------------------
# 2. Hard Structural Validation for `toc`, `section_divider`, and `closing`
# ---------------------------------------------------------------------------


def test_hard_validators_reject_finance_chart_problem_affiliation_partial_toc_and_20_card_grids(tmp_path: Path) -> None:
    # --- TOC hard validation ---
    valid_kw_toc = {
        "p": 2,
        "scene": "toc",
        "hdr": "汇报目录 CONTENTS",
        "n_t": 10,
        "u_sum": 56.0,
        "charts": 0,
        "tables": 0,
        "cxn_sp": 0,
    }
    valid_monotonic_toc = {
        "p": 2,
        "scene": "general_layout",
        "hdr": "01 研究背景",
        "preview_texts": ["01 研究背景", "02 核心方法", "03 实验验证", "04 总结展望"],
        "n_t": 8,
        "u_sum": 44.0,
        "charts": 0,
        "tables": 0,
        "cxn_sp": 2,
    }
    assert is_true_toc_meta(valid_kw_toc) is True
    assert has_monotonic_chapter_list("01 研究背景 02 核心方法 03 实验验证", ["01 研究背景", "02 核心方法", "03 实验验证"]) is True
    assert is_true_toc_meta(valid_monotonic_toc) is True

    bad_toc_cases = [
        # Target-customer page (p11)
        {"p": 11, "scene": "toc", "hdr": "目标客户细分与受众画像", "n_t": 8, "u_sum": 60.0, "charts": 0, "tables": 0},
        # Dual-chart financing/equity page (p14/p15)
        {"p": 14, "scene": "toc", "hdr": "汇报目录 融资计划与股权结构", "n_t": 8, "u_sum": 62.0, "charts": 2, "tables": 0},
        # "拟解决的问题" page (s13)
        {"p": 4, "scene": "toc", "hdr": "拟解决的关键科学问题", "n_t": 7, "u_sum": 58.0, "charts": 0, "tables": 0},
        # University / affiliation page (p23 in Swin)
        {"p": 23, "scene": "toc", "hdr": "依托单位：国家重点实验室与协作院校", "n_t": 6, "u_sum": 52.0, "charts": 0, "tables": 0},
        # Flowchart with cxnSp > 4
        {"p": 3, "scene": "toc", "hdr": "汇报目录", "n_t": 8, "u_sum": 48.0, "charts": 0, "tables": 0, "cxn_sp": 5},
        # Table inside TOC
        {"p": 2, "scene": "toc", "hdr": "CONTENTS", "n_t": 6, "u_sum": 40.0, "charts": 0, "tables": 1},
        # Partial-highlight active-chapter TOC
        {"p": 8, "scene": "toc", "hdr": "目录 CONTENTS", "n_t": 10, "u_sum": 50.0, "charts": 0, "tables": 0, "is_partial_highlight_toc": True},
        # Arbitrary content page with neither TOC keyword nor 01..0K monotonic list
        {"p": 3, "scene": "toc", "hdr": "系统多模态感知模块详解", "all_text": "系统多模态感知模块详解 传感器融合 实时推理", "n_t": 8, "u_sum": 54.0, "charts": 0, "tables": 0},
    ]
    for bad_toc in bad_toc_cases:
        assert is_true_toc_meta(bad_toc) is False, f"Expected bad TOC rejected: {bad_toc}"
        assert slide_meta_satisfies_scene(bad_toc, "toc", mode="flagship_3d") is False
        assert _slide_matches_scene(bad_toc, "toc") == 0.0
        assert _sci_slide_affinity(bad_toc, "toc") == 0.0

    # Verify live OOXML detection of dark-stage partial-highlight TOC (28-一触即发 s08 pattern: 1 bright item + 4 faded dark-gray items)
    prs = _new_widescreen_prs()
    blank = prs.slide_layouts[6]
    s_cov = prs.slides.add_slide(blank)
    _set_solid_bg(s_cov, "0B1120")
    _add_textbox(s_cov, "封面标题", 1.0, 2.0, 8.0, 1.0, pt=36, rgb=(255, 255, 255))

    s_dark_partial = prs.slides.add_slide(blank)
    _set_solid_bg(s_dark_partial, "0B1120")
    _add_textbox(s_dark_partial, "目录 CONTENTS", 0.8, 0.5, 4.0, 0.7, pt=28, rgb=(255, 255, 255), bold=True)
    _add_textbox(s_dark_partial, "01 市场痛点与需求洞察", 1.2, 1.6, 6.0, 0.6, pt=20, rgb=(255, 255, 255), bold=True)
    for faded_i in range(2, 6):
        _add_textbox(s_dark_partial, f"0{faded_i} 灰暗未激活子章节标题", 1.2, 1.6 + (faded_i - 1) * 0.9, 6.0, 0.6, pt=20, rgb=(55, 65, 82))

    # Light-stage partial-highlight TOC (1 dark item + 3 faded #C8CDD5 items)
    s_light_partial = prs.slides.add_slide(blank)
    _set_solid_bg(s_light_partial, "FFFFFF")
    _add_textbox(s_light_partial, "汇报目录", 0.8, 0.5, 4.0, 0.7, pt=28, rgb=(15, 23, 42), bold=True)
    _add_textbox(s_light_partial, "01 立项依据与科学问题", 1.2, 1.6, 6.0, 0.6, pt=20, rgb=(15, 23, 42), bold=True)
    for faded_i in range(2, 5):
        _add_textbox(s_light_partial, f"0{faded_i} 浅灰未激活章节条目", 1.2, 1.6 + (faded_i - 1) * 1.0, 6.0, 0.6, pt=20, rgb=(205, 210, 218))

    partial_pptx = tmp_path / "partial_highlight_tocs.pptx"
    prs.save(str(partial_pptx))
    inspected = inspect_pptx_slides_ooxml(partial_pptx)
    assert inspected[2]["is_partial_highlight_toc"] is True, f"Dark-stage partial TOC must be detected: {inspected[2]}"
    assert inspected[3]["is_partial_highlight_toc"] is True, f"Light-stage partial TOC must be detected: {inspected[3]}"
    assert is_true_toc_meta({"p": 2, "scene": "toc", **inspected[2]}) is False
    assert is_true_toc_meta({"p": 3, "scene": "toc", **inspected[3]}, mode="scientific") is False

    # --- section_divider hard validation ---
    valid_div = {"p": 4, "scene": "section_divider", "hdr": "PART 01 研究背景", "n_t": 3, "u_sum": 24.0, "max_pt": 38.0, "charts": 0, "tables": 0, "content_pics": 0}
    assert is_true_section_divider_meta(valid_div) is True
    for bad_div in (
        {**valid_div, "n_t": 9, "u_sum": 75.0},
        {**valid_div, "charts": 1},
        {**valid_div, "tables": 1},
        {**valid_div, "content_pics": 3},
    ):
        assert is_true_section_divider_meta(bad_div) is False
        assert _slide_matches_scene(bad_div, "section_divider") == 0.0
        assert _sci_slide_affinity(bad_div, "section_divider") == 0.0

    # --- closing hard validation ---
    valid_clos = {"p": 12, "scene": "closing", "hdr": "感谢聆听 敬请指正", "n_t": 2, "u_sum": 16.0, "charts": 0, "tables": 0, "content_pics": 0}
    assert is_true_closing_meta(valid_clos) is True
    for bad_clos in (
        # 20-card achievement grid (38-绿之源 s03/p21)
        {"p": 21, "scene": "closing", "hdr": "感谢聆听 项目核心成果总览", "n_t": 20, "u_sum": 165.0, "charts": 0, "tables": 0},
        # Patent table on closing
        {"p": 18, "scene": "closing", "hdr": "感谢专家指导", "n_t": 4, "u_sum": 28.0, "charts": 0, "tables": 1},
        # Chart on closing
        {"p": 15, "scene": "closing", "hdr": "THANK YOU", "n_t": 3, "u_sum": 18.0, "charts": 1, "tables": 0},
        # 8-slot affiliation wall
        {"p": 16, "scene": "closing", "hdr": "感谢聆听", "n_t": 8, "u_sum": 90.0, "charts": 0, "tables": 0},
        # Baked 0-text multi-bitmap closing page
        {"p": 22, "scene": "closing", "hdr": "", "n_t": 0, "u_sum": 0.0, "charts": 0, "tables": 0, "pic": 5},
    ):
        assert is_true_closing_meta(bad_clos) is False, f"Expected bad closing rejected: {bad_clos}"
        assert _slide_matches_scene(bad_clos, "closing") == 0.0
        assert _sci_slide_affinity(bad_clos, "closing") == 0.0


# ---------------------------------------------------------------------------
# 3. Deterministic Scene Sequence Order Normalization
# ---------------------------------------------------------------------------


def test_normalize_scene_sequence_fixes_toc_closing_cover_and_broken_dividers_invariantly() -> None:
    # Case A: Misplaced cover, early closing, out-of-order toc after content/divider
    raw_a = ["pain_points", "closing", "cover", "tech_architecture", "toc", "market_charts"]
    norm_a, rep_a = normalize_scene_sequence(raw_a, mode="flagship_3d")
    assert len(norm_a) == len(raw_a)
    assert norm_a[0] == "cover"
    assert norm_a[1] == "toc"
    assert norm_a[-1] == "closing"
    assert "moved_cover_to_start" in rep_a
    assert "moved_closing_to_end" in rep_a
    assert "moved_toc_after_cover" in rep_a

    # Case B: Back-to-back section_divider, section_divider redistributed cleanly into content block
    raw_b = [
        "cover",
        "toc",
        "section_divider",
        "section_divider",
        "pain_points",
        "tech_architecture",
        "process_workflow",
        "comparison_table",
        "closing",
    ]
    norm_b, rep_b = normalize_scene_sequence(raw_b, mode="flagship_3d")
    assert len(norm_b) == len(raw_b)
    assert norm_b[0] == "cover" and norm_b[1] == "toc" and norm_b[-1] == "closing"
    div_idxs_b = [i for i, sc in enumerate(norm_b) if sc == "section_divider"]
    assert len(div_idxs_b) == 2
    assert div_idxs_b[1] - div_idxs_b[0] >= 2, f"Consecutive section_dividers must be separated: {norm_b}"
    assert norm_b[-2] != "section_divider"
    assert "redistributed_consecutive_section_divider" in rep_b

    # Case C: Trailing orphan section_divider immediately before closing
    raw_c = ["cover", "toc", "section_divider", "pain_points", "tech_architecture", "section_divider", "closing"]
    norm_c, rep_c = normalize_scene_sequence(raw_c, mode="scientific")
    assert len(norm_c) == len(raw_c)
    assert norm_c == ["cover", "toc", "section_divider", "pain_points", "section_divider", "tech_architecture", "closing"]
    assert "swapped_trailing_orphan_section_divider" in rep_c

    # Case D: Duplicate cover / toc / closing entries deduplicated while keeping slide count N invariant
    raw_d = ["cover", "cover", "toc", "pain_points", "toc", "closing", "tech_architecture", "closing"]
    norm_d, rep_d = normalize_scene_sequence(raw_d, mode="flagship_3d")
    assert len(norm_d) == len(raw_d)
    assert norm_d.count("cover") == 1 and norm_d[0] == "cover"
    assert norm_d.count("toc") == 1 and norm_d[1] == "toc"
    assert norm_d.count("closing") == 1 and norm_d[-1] == "closing"
    assert "deduplicated_extra_cover" in rep_d
    assert "deduplicated_extra_toc" in rep_d
    assert "deduplicated_extra_closing" in rep_d


# ---------------------------------------------------------------------------
# 4. Automatic Same-Master Native OOXML Slide Synthesis (`anchor_synth`)
# ---------------------------------------------------------------------------


def _build_incomplete_anchor_pptx(
    pptx_path: Path,
    *,
    dark_stage: bool,
    backdrop_png: Path,
    legacy_slogan_png: Path,
) -> dict[str, Any]:
    """Create a realistic single-master `.pptx` whose TOC/divider/closing candidates are ALL invalid
    (chart-contaminated TOC, 14-slot hardware card page, 16-card achievement closing + baked slogan bitmap)."""
    prs = _new_widescreen_prs()
    blank = prs.slide_layouts[6]
    bg_hex = "0B1120" if dark_stage else "F8FAFC"
    fg_rgb = (248, 250, 252) if dark_stage else (15, 23, 42)

    # P1: Clean Cover
    s1 = prs.slides.add_slide(blank)
    _set_solid_bg(s1, bg_hex)
    if dark_stage:
        s1.shapes.add_picture(str(backdrop_png), 0, 0, prs.slide_width, prs.slide_height)
    _add_textbox(s1, "新一代智能系统关键技术汇报", 0.9, 2.3, 9.5, 1.1, pt=40, rgb=fg_rgb, bold=True)
    _add_textbox(s1, "总体架构设计与多场景量化验证", 0.9, 3.6, 7.5, 0.7, pt=18, rgb=fg_rgb)

    # P2: Invalid pseudo-TOC (dual-chart financing slide mis-tagged as toc)
    s2 = prs.slides.add_slide(blank)
    _set_solid_bg(s2, bg_hex)
    _add_textbox(s2, "融资计划与股权结构分配", 0.7, 0.4, 7.0, 0.7, pt=24, rgb=fg_rgb, bold=True)
    cd = CategoryChartData()
    cd.categories = ["Q1", "Q2", "Q3"]
    cd.add_series("S1", (20, 35, 55))
    s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.8), Inches(1.5), Inches(5.2), Inches(4.5), cd)
    s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6.6), Inches(1.5), Inches(5.2), Inches(4.5), cd)

    # P3: Clean interior content slide 1 (pain_points, 0 charts, 0 tables, shared dark backdrop)
    s3 = prs.slides.add_slide(blank)
    _set_solid_bg(s3, bg_hex)
    if dark_stage:
        s3.shapes.add_picture(str(backdrop_png), 0, 0, prs.slide_width, prs.slide_height)
    _add_textbox(s3, "核心行业瓶颈与现存挑战", 0.7, 0.4, 7.5, 0.7, pt=26, rgb=fg_rgb, bold=True)
    for idx_box in range(8):
        cx = 0.8 + (idx_box % 2) * 6.0
        cy = 1.5 + (idx_box // 2) * 1.3
        _add_textbox(s3, f"关键技术瓶颈分析要点 {idx_box + 1}", cx, cy, 5.4, 0.9, pt=16, rgb=fg_rgb)

    # P4: Clean interior content slide 2 (tech_architecture, 10 slots)
    s4 = prs.slides.add_slide(blank)
    _set_solid_bg(s4, bg_hex)
    if dark_stage:
        s4.shapes.add_picture(str(backdrop_png), 0, 0, prs.slide_width, prs.slide_height)
    _add_textbox(s4, "分层协同总体架构设计", 0.7, 0.4, 7.5, 0.7, pt=26, rgb=fg_rgb, bold=True)
    for idx_box in range(9):
        cx = 0.8 + (idx_box % 3) * 4.0
        cy = 1.6 + (idx_box // 3) * 1.6
        _add_textbox(s4, f"核心架构子模块功能单元 {idx_box + 1}", cx, cy, 3.6, 1.1, pt=15, rgb=fg_rgb)

    # P5: Clean interior content slide 3 (process_workflow, 8 slots)
    s5 = prs.slides.add_slide(blank)
    _set_solid_bg(s5, bg_hex)
    if dark_stage:
        s5.shapes.add_picture(str(backdrop_png), 0, 0, prs.slide_width, prs.slide_height)
    _add_textbox(s5, "端到端闭环执行流水线", 0.7, 0.4, 7.5, 0.7, pt=26, rgb=fg_rgb, bold=True)
    for idx_box in range(7):
        _add_textbox(s5, f"闭环阶段执行步骤 {idx_box + 1}", 0.9, 1.4 + idx_box * 0.75, 10.5, 0.55, pt=15, rgb=fg_rgb)

    # P6: Market charts slide (1 native chart)
    s6 = prs.slides.add_slide(blank)
    _set_solid_bg(s6, bg_hex)
    if dark_stage:
        s6.shapes.add_picture(str(backdrop_png), 0, 0, prs.slide_width, prs.slide_height)
    _add_textbox(s6, "实验性能与基准增长趋势", 0.7, 0.4, 7.5, 0.7, pt=26, rgb=fg_rgb, bold=True)
    s6.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1.0), Inches(1.5), Inches(10.5), Inches(4.8), cd)

    # P7: Comparison table slide (valid 4-col table)
    s7 = prs.slides.add_slide(blank)
    _set_solid_bg(s7, bg_hex)
    if dark_stage:
        s7.shapes.add_picture(str(backdrop_png), 0, 0, prs.slide_width, prs.slide_height)
    _add_textbox(s7, "多维性能指标横向对比表", 0.7, 0.4, 7.5, 0.7, pt=26, rgb=fg_rgb, bold=True)
    tbl_sh = s7.shapes.add_table(4, 4, Inches(0.9), Inches(1.6), Inches(11.2), Inches(4.4))
    for r_i in range(4):
        for c_i in range(4):
            cell_p = tbl_sh.table.cell(r_i, c_i).text_frame.paragraphs[0]
            run_c = cell_p.add_run()
            run_c.text = f"指标R{r_i + 1}C{c_i + 1}"
            run_c.font.size = Pt(14)
            run_c.font.color.rgb = RGBColor(*fg_rgb)

    # P8: Invalid 16-card achievement grid + legacy slogan bitmap mis-tagged as closing!
    s8 = prs.slides.add_slide(blank)
    _set_solid_bg(s8, bg_hex)
    s8.shapes.add_picture(str(legacy_slogan_png), Inches(8.5), Inches(0.4), Inches(3.2), Inches(1.1))
    _add_textbox(s8, "感谢聆听 团队十六项专利与获奖成果墙", 0.7, 0.4, 7.5, 0.7, pt=24, rgb=fg_rgb, bold=True)
    for idx_card in range(15):
        cx = 0.7 + (idx_card % 5) * 2.4
        cy = 1.5 + (idx_card // 5) * 1.7
        _add_textbox(s8, f"历史荣誉卡片条目 {idx_card + 1}", cx, cy, 2.1, 1.3, pt=13, rgb=fg_rgb)

    prs.save(str(pptx_path))

    ooxml_meta = inspect_pptx_slides_ooxml(pptx_path)
    raw_scenes = [
        "cover",
        "toc",
        "pain_points",
        "tech_architecture",
        "process_workflow",
        "market_charts",
        "comparison_table",
        "closing",
    ]
    slide_hdrs = [
        "新一代智能系统关键技术汇报",
        "融资计划与股权结构分配",
        "核心行业瓶颈与现存挑战",
        "分层协同总体架构设计",
        "端到端闭环执行流水线",
        "实验性能与基准增长趋势",
        "多维性能指标横向对比表",
        "感谢聆听 团队十六项专利与获奖成果墙",
    ]
    slides_catalog: list[dict[str, Any]] = []
    for pno, sc_tag in enumerate(raw_scenes, start=1):
        inf = ooxml_meta[pno]
        n_tbl = len(inf["table_cols"])
        n_pic = inf["content_pics"] + (1 if dark_stage and pno in (1, 3, 4, 5, 6, 7) else 0)
        slides_catalog.append({
            "p": pno,
            "scene": sc_tag,
            "tags": [sc_tag],
            "cool_score": 88.0,
            "hdr": slide_hdrs[pno - 1],
            "all_text": inf["all_text"],
            "n_t": inf["n_t"],
            "u_sum": inf["u_sum"],
            "max_pt": inf["max_pt"],
            "pic": n_pic,
            "pics": n_pic,
            "content_pics": inf["content_pics"],
            "vec": 18,
            "charts": [{"type": "bar"}] * inf["charts"] if dark_stage else inf["charts"],
            "tables": [{"rows": 4, "cols": c, "merged": False} for c in inf["table_cols"]] if dark_stage else n_tbl,
            "table_cols": inf["table_cols"],
            "cxn_sp": inf["cxn_sp"],
        })
    return {
        "id": str(pptx_path.name),
        "name": pptx_path.stem,
        "rel": f"decks/{pptx_path.name}",
        "path": str(pptx_path),
        "mb": 2.5,
        "size_pt": [960.0, 540.0],
        "n_slides": 8,
        "color_family": "neon_blue" if dark_stage else "nsfc_navy",
        "polarity": "dark" if dark_stage else "light",
        "light_text_ratio": 1.0 if dark_stage else 0.0,
        "deck_cool_score": 90.0,
        "cover_editable": True,
        "total_charts": 3,
        "total_tables": 1,
        "unique_scenes": 7,
        "slides": slides_catalog,
    }


@pytest.mark.parametrize("dark_stage", [True, False])
def test_end_to_end_same_master_native_synthesis_toc_dividers_closing_contrast_and_rewrite(
    tmp_path: Path,
    dark_stage: bool,
) -> None:
    backdrop_png = tmp_path / "shared_dark_backdrop.png"
    im_bd = Image.new("RGB", (960, 540), (11, 17, 32))
    draw_bd = ImageDraw.Draw(im_bd)
    draw_bd.rectangle((24, 24, 936, 516), outline=(38, 78, 145), width=2)
    im_bd.save(backdrop_png, format="PNG")

    legacy_slogan_png = tmp_path / "baked_legacy_slogan.png"
    Image.new("RGBA", (320, 110), (220, 40, 40, 255)).save(legacy_slogan_png, format="PNG")

    src_pptx = tmp_path / ("dark_incomplete_master.pptx" if dark_stage else "light_incomplete_master.pptx")
    deck_meta = _build_incomplete_anchor_pptx(
        src_pptx,
        dark_stage=dark_stage,
        backdrop_png=backdrop_png,
        legacy_slogan_png=legacy_slogan_png,
    )

    # Deliberately pass malformed scene order (misplaced toc, consecutive section_dividers, trailing divider before closing)
    # to test sequence normalization + K=3 TOC chapter synthesis + PART 01..03 monotonic dividers + closing synthesis together!
    malformed_scenes = [
        "pain_points",
        "cover",
        "section_divider",
        "section_divider",
        "toc",
        "tech_architecture",
        "process_workflow",
        "market_charts",
        "comparison_table",
        "section_divider",
        "closing",
    ]

    if dark_stage:
        plan = plan_flagship_deck(
            "深海自主作业机器人架构汇报",
            style="neon_blue",
            scenes=malformed_scenes,
            max_donors=0,
            bank={"decks": [deck_meta]},
            manifest={"decks": [{"orig_rel": deck_meta["rel"], "vault_path": str(src_pptx)}], "capsules": []},
            record_usage=False,
        )
        font_prof = STYLE_FONT_PROFILES["neon_blue"]
        mode_str = "flagship_3d"
    else:
        plan = plan_scientific_deck(
            "多模态医学影像基础模型研究",
            palette="nsfc_navy",
            scenes=malformed_scenes,
            max_donors=0,
            bank={"decks": [deck_meta]},
            record_usage=False,
        )
        font_prof = SCIENTIFIC_FONT_PROFILES["nsfc_navy"]
        mode_str = "scientific"

    # 1. Single-master unity, unsupported section_divider omission, & normalized scene order
    assert "omitted_unsupported_section_divider" in plan["sequence_repairs"]
    assert len(plan["slides"]) == 8
    assert len({s["deck_name"] for s in plan["slides"]}) == 1
    assert plan["sequence_repairs"], "Expected sequence normalization repairs recorded"
    norm_scenes = [s["target_scene"] for s in plan["slides"]]
    assert norm_scenes[0] == "cover"
    assert norm_scenes[1] == "toc"
    assert norm_scenes[-1] == "closing"
    assert "section_divider" not in norm_scenes

    # On an isolated 1-deck offline master (len(bank["decks"]) == 1) with no native TOC/closing/dividers:
    # - unsupported section_dividers are omitted rather than hand-crafted;
    # - toc and closing use the translucent-glass/open-stage offline fallback (zero opaque dark slabs).
    toc_item = next(s for s in plan["slides"] if s["target_scene"] == "toc")
    div_items = [s for s in plan["slides"] if s["target_scene"] == "section_divider"]
    clos_item = next(s for s in plan["slides"] if s["target_scene"] == "closing")
    assert toc_item["source_role"] == "anchor_synth"
    assert toc_item["toc_chapters"] == 4
    assert div_items == []
    assert clos_item["source_role"] == "anchor_synth"

    # 2. Materialize OOXML assembly + shell harmonization
    seq = [
        {
            "src": str(src_pptx),
            "slide": int(it["orig_p"]),
            "orig_p": int(it["orig_p"]),
            "source_role": it["source_role"],
            "target_scene": it["target_scene"],
            "color_family": it["color_family"],
            "toc_chapters": it.get("toc_chapters"),
            "divider_ordinal": it.get("divider_ordinal"),
            "font_profile": font_prof,
            "note": f"S{it['out_slide']:02d} {it['target_scene']}",
        }
        for it in plan["slides"]
    ]
    assembled_pptx = tmp_path / ("assembled_dark.pptx" if dark_stage else "assembled_light.pptx")
    comp_res = compose_pure_ooxml(
        {
            "anchor_pptx": str(src_pptx),
            "font_profile": font_prof,
            "sequence": seq,
        },
        assembled_pptx,
    )
    assert comp_res["slides_synthesized"] == 2
    h_spec = auto_build_harmonize_spec(assembled_pptx, seq, chapters=["研究背景", "核心架构", "流程机制", "实验对比"], mode=mode_str)
    harmonize_assembled_shell(assembled_pptx, assembled_pptx, h_spec)

    # Validate OOXML package integrity & zero dangling relationships
    assert Package(assembled_pptx.read_bytes()).validate() == []

    # 3. Extract contract & verify hard scene structures
    contract = extract_slot_contract(assembled_pptx)
    contract["topic"] = plan["topic"]
    contract["mode"] = mode_str
    contract["resolved_style"] = plan["resolved_style"]
    contract["font_profile"] = font_prof
    contract["anchor_deck"] = plan["anchor_deck"]
    contract["slide_scenes"] = [
        {
            "slide": int(s["out_slide"]),
            "target_scene": s["target_scene"],
            "deck_name": s["deck_name"],
            "orig_p": int(s["orig_p"]),
        }
        for s in plan["slides"]
    ]
    assert verify_contract_scene_structures(contract) == []

    by_out_slide = {int(sl["slide"]): sl for sl in contract["slides"]}

    # Verify offline-fallback TOC (Slide 2): 0 charts, 0 tables, K=4 chapters in top-to-bottom reading order
    toc_sl = by_out_slide[int(toc_item["out_slide"])]
    assert len(toc_sl["charts"]) == 0
    assert len(toc_sl["tables"]) == 0
    assert not any(p["role"] == "content_photo" for p in toc_sl["replaceable_pics"])
    assert toc_sl["dead_solid_placeholders"] == []
    toc_texts = [s["text"] for s in toc_sl["slots"]]
    assert "汇报目录" in toc_texts and "CONTENTS" in toc_texts
    badge_slots = [s for s in toc_sl["slots"] if s["text"] in ("01", "02", "03", "04")]
    assert [s["text"] for s in badge_slots] == ["01", "02", "03", "04"]
    badge_ys = [float(s["box_pt"][1]) for s in badge_slots]
    assert badge_ys == sorted(badge_ys) and len(set(badge_ys)) == 4
    toc_item_slots = [s for s in toc_sl["slots"] if s["text"] not in ("汇报目录", "CONTENTS", "01", "02", "03", "04")]
    assert len(toc_item_slots) == 4

    # Verify offline-fallback closing: 0 charts, 0 tables, 0 legacy slogan bitmaps, exactly 2 centered slots
    clos_sl = by_out_slide[int(clos_item["out_slide"])]
    assert len(clos_sl["charts"]) == 0
    assert len(clos_sl["tables"]) == 0
    assert not any(p["role"] == "content_photo" for p in clos_sl["replaceable_pics"])
    assert len(clos_sl["slots"]) == 2
    assert "感谢聆听" in clos_sl["slots"][0]["text"]

    # Verify >= 7:1 WCAG contrast, ZERO opaque charcoal solidFill boxes, and anchor font inheritance directly in OOXML
    expected_stage_hex = "#0B1120" if dark_stage else "#F8FAFC"
    synth_slide_indices = [int(toc_item["out_slide"]), int(clos_item["out_slide"])]
    with zipfile.ZipFile(str(assembled_pptx), "r") as zf:
        for s_no in synth_slide_indices:
            s_xml_bytes = zf.read(f"ppt/slides/slide{s_no}.xml")
            assert font_prof["display_ea"].encode("utf-8") in s_xml_bytes
            s_rt = ET.fromstring(s_xml_bytes)
            for pic_el in s_rt.findall(f".//{{{P_NS}}}pic"):
                nv = pic_el.find(f"{{{P_NS}}}nvPicPr/{{{P_NS}}}cNvPr")
                assert nv is not None and nv.get("name") == BACKDROP_GRAFT_NAME

            opaque_card_hexes = [
                clr.get("val")
                for sp_el in s_rt.findall(f".//{{{P_NS}}}sp")
                if not "".join(t.text or "" for t in sp_el.findall(f".//{{{A_NS}}}t")).strip()
                for clr in sp_el.findall(f"{{{P_NS}}}spPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
                if clr.get("val") and clr.find(f"{{{A_NS}}}alpha") is None
            ]
            assert opaque_card_hexes == [], f"Expected zero opaque solidFill card slabs, got {opaque_card_hexes}"
            for sp_el in s_rt.findall(f".//{{{P_NS}}}sp"):
                txt_val = "".join(t.text or "" for t in sp_el.findall(f".//{{{A_NS}}}t")).strip()
                if not txt_val:
                    continue
                for r_clr in sp_el.findall(f".//{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr"):
                    fg_hx = f"#{r_clr.get('val')}"
                    cr_stage = wcag_contrast(fg_hx, expected_stage_hex)
                    assert cr_stage >= 7.0, f"Slide {s_no} '{txt_val}' contrast {cr_stage:.2f} < 7.0 against stage {expected_stage_hex}"

    # 4. Verify 1-pass low-tier model workflow (`build_spec_template -> rewrite_deck_in_place`) succeeds with 0 hard_issues
    contract_path = tmp_path / f"contract_{mode_str}.json"
    spec_tpl = build_spec_template(contract, contract_path=contract_path)
    spec_tpl["allow_visual_warnings"] = True
    # The spec template's chart values are 0 placeholders and an all-zero chart is a hard issue (unfilled), so the
    # filler step writes real numbers, as a model filling the spec would.
    for sl_spec in spec_tpl["slides"].values():
        for ch_i, ch_spec in (sl_spec.get("charts") or {}).items():
            for se_i, ser in enumerate(ch_spec.get("series") or []):
                ser["values"] = [12.0 + 7.0 * k + 5.0 * se_i + 3.0 * int(ch_i) for k in range(len(ser.get("values") or []))]
    rewritten_pptx = tmp_path / f"rewritten_{mode_str}.pptx"
    rw_res = rewrite_deck_in_place(assembled_pptx, spec_tpl, rewritten_pptx)
    assert rw_res["audit"]["hard_issues"] == 0


def test_multi_deck_bank_borrows_real_designer_skeleton_and_never_synthesizes(tmp_path: Path) -> None:
    backdrop_png = tmp_path / "shared_dark_backdrop.png"
    Image.new("RGB", (960, 540), (11, 17, 32)).save(backdrop_png, format="PNG")
    legacy_slogan_png = tmp_path / "baked_legacy_slogan.png"
    Image.new("RGBA", (320, 110), (220, 40, 40, 255)).save(legacy_slogan_png, format="PNG")

    incomplete_pptx = tmp_path / "01_incomplete_anchor.pptx"
    incomplete_meta = _build_incomplete_anchor_pptx(
        incomplete_pptx,
        dark_stage=True,
        backdrop_png=backdrop_png,
        legacy_slogan_png=legacy_slogan_png,
    )

    # Build a clean same-color-family, same-polarity sibling template containing real designer TOC, divider, and closing
    donor_prs = _new_widescreen_prs()
    b_lay = donor_prs.slide_layouts[6]
    ds1 = donor_prs.slides.add_slide(b_lay)
    _set_solid_bg(ds1, "0B1120")
    _add_textbox(ds1, "兄弟模板封面标题", 1.0, 2.0, 8.0, 1.0, pt=40, rgb=(255, 255, 255), bold=True)

    ds2 = donor_prs.slides.add_slide(b_lay)
    _set_solid_bg(ds2, "0B1120")
    _add_textbox(ds2, "目录", 0.9, 1.2, 2.5, 0.9, pt=36, rgb=(255, 255, 255), bold=True)
    _add_textbox(ds2, "CONTENTS", 0.9, 2.1, 2.5, 0.5, pt=16, rgb=(148, 197, 255))
    for idx_ch in range(4):
        _add_textbox(ds2, f"0{idx_ch + 1}", 4.2, 1.2 + idx_ch * 1.1, 0.8, 0.6, pt=20, rgb=(56, 189, 248), bold=True)
        _add_textbox(ds2, f"核心章节主题{idx_ch + 1}", 5.2, 1.2 + idx_ch * 1.1, 4.5, 0.6, pt=20, rgb=(255, 255, 255), bold=True)

    ds3 = donor_prs.slides.add_slide(b_lay)
    _set_solid_bg(ds3, "0B1120")
    _add_textbox(ds3, "01", 1.2, 1.8, 1.8, 1.2, pt=64, rgb=(56, 189, 248), bold=True)
    _add_textbox(ds3, "核心技术章节过渡", 3.2, 2.1, 6.2, 0.9, pt=34, rgb=(255, 255, 255), bold=True)

    ds4 = donor_prs.slides.add_slide(b_lay)
    _set_solid_bg(ds4, "0B1120")
    _add_textbox(ds4, "感谢聆听 敬请指正", 2.0, 2.4, 9.0, 1.2, pt=44, rgb=(255, 255, 255), bold=True)

    donor_pptx = tmp_path / "02_complete_sibling.pptx"
    donor_prs.save(str(donor_pptx))
    donor_ooxml = inspect_pptx_slides_ooxml(donor_pptx)
    donor_meta = {
        "id": donor_pptx.name,
        "name": donor_pptx.stem,
        "rel": f"decks/{donor_pptx.name}",
        "path": str(donor_pptx),
        "mb": 1.2,
        "size_pt": [960.0, 540.0],
        "n_slides": 4,
        "color_family": "neon_blue",
        "polarity": "dark",
        "light_text_ratio": 1.0,
        "deck_cool_score": 92.0,
        "cover_editable": True,
        "total_charts": 0,
        "total_tables": 0,
        "unique_scenes": 4,
        "slides": [
            {
                "p": pno,
                "scene": sc_t,
                "tags": [sc_t],
                "cool_score": 90.0,
                "hdr": ["兄弟模板封面标题", "目录 CONTENTS", "01 核心技术章节过渡", "感谢聆听 敬请指正"][pno - 1],
                "all_text": donor_ooxml[pno]["all_text"],
                "n_t": donor_ooxml[pno]["n_t"],
                "u_sum": donor_ooxml[pno]["u_sum"],
                "max_pt": donor_ooxml[pno]["max_pt"],
                "pic": 0,
                "pics": 0,
                "content_pics": 0,
                "vec": 8,
                "charts": [],
                "tables": [],
                "table_cols": [],
                "cxn_sp": 0,
            }
            for pno, sc_t in enumerate(("cover", "toc", "section_divider", "closing"), start=1)
        ],
    }
    two_deck_bank = {"decks": [incomplete_meta, donor_meta]}
    two_deck_manifest = {
        "decks": [
            {"orig_rel": incomplete_meta["rel"], "vault_path": str(incomplete_pptx)},
            {"orig_rel": donor_meta["rel"], "vault_path": str(donor_pptx)},
        ],
        "capsules": [],
    }

    # A) max_donors=0 on pinned incomplete anchor: omits section_divider, borrows real designer toc & closing (0 anchor_synth!)
    plan0 = plan_flagship_deck(
        "深海自主作业机器人架构汇报",
        anchor_query="01_incomplete_anchor",
        style="neon_blue",
        scenes=["cover", "toc", "section_divider", "pain_points", "section_divider", "tech_architecture", "closing"],
        max_donors=0,
        bank=two_deck_bank,
        manifest=two_deck_manifest,
        record_usage=False,
    )
    assert "omitted_unsupported_section_divider" in plan0["sequence_repairs"]
    assert [s["target_scene"] for s in plan0["slides"]] == ["cover", "toc", "pain_points", "tech_architecture", "closing"]
    assert all(s["source_role"] != "anchor_synth" for s in plan0["slides"])
    assert plan0["slides"][1]["source_role"] == "donor" and plan0["slides"][1]["deck_name"] == donor_meta["name"]
    assert plan0["slides"][-1]["source_role"] == "donor" and plan0["slides"][-1]["deck_name"] == donor_meta["name"]

    # B) max_donors=1 on pinned incomplete anchor: borrows real designer section_divider too (0 anchor_synth!)
    plan1 = plan_flagship_deck(
        "深海自主作业机器人架构汇报",
        anchor_query="01_incomplete_anchor",
        style="neon_blue",
        scenes=["cover", "toc", "section_divider", "pain_points", "section_divider", "tech_architecture", "closing"],
        max_donors=1,
        bank=two_deck_bank,
        manifest=two_deck_manifest,
        record_usage=False,
    )
    assert "omitted_unsupported_section_divider" not in plan1["sequence_repairs"]
    assert [s["target_scene"] for s in plan1["slides"]] == [
        "cover", "toc", "section_divider", "pain_points", "section_divider", "tech_architecture", "closing"
    ]
    assert all(s["source_role"] != "anchor_synth" for s in plan1["slides"])
    divs1 = [s for s in plan1["slides"] if s["target_scene"] == "section_divider"]
    assert len(divs1) == 2
    assert all(d["source_role"] == "donor" and d["deck_name"] == donor_meta["name"] and int(d["orig_p"]) == 3 for d in divs1)
    assert [d["divider_ordinal"] for d in divs1] == [1, 2]


def test_synthesized_toc_defaults_to_4_chapters_when_fewer_than_2_section_dividers(tmp_path: Path) -> None:
    prs = _new_widescreen_prs()
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    _set_solid_bg(s1, "0F172A")
    _add_textbox(s1, "无过渡页四章默认目录合成测试", 1.0, 2.2, 9.0, 1.0, pt=38, rgb=(255, 255, 255), bold=True)
    s2 = prs.slides.add_slide(blank)
    _set_solid_bg(s2, "0F172A")
    _add_textbox(s2, "核心技术内页", 0.8, 0.5, 6.0, 0.7, pt=24, rgb=(255, 255, 255), bold=True)
    for i in range(6):
        _add_textbox(s2, f"内容卡片槽位 {i + 1}", 0.9, 1.5 + i * 0.8, 8.0, 0.6, pt=16, rgb=(241, 245, 249))

    src_p = tmp_path / "two_slide_anchor.pptx"
    prs.save(str(src_p))
    out_p = tmp_path / "four_chapter_toc.pptx"
    seq = [
        {"src": str(src_p), "slide": 1, "orig_p": 1, "source_role": "anchor", "target_scene": "cover"},
        {"src": str(src_p), "slide": 2, "orig_p": 2, "source_role": "anchor_synth", "target_scene": "toc"},
        {"src": str(src_p), "slide": 2, "orig_p": 2, "source_role": "anchor", "target_scene": "tech_architecture"},
        {"src": str(src_p), "slide": 2, "orig_p": 2, "source_role": "anchor_synth", "target_scene": "closing"},
    ]
    compose_pure_ooxml({"anchor_pptx": str(src_p), "sequence": seq}, out_p)
    contract = extract_slot_contract(out_p)
    s2_texts = [s["text"] for s in contract["slides"][1]["slots"]]
    assert [t for t in s2_texts if t in ("01", "02", "03", "04", "05")] == ["01", "02", "03", "04"]


def test_real_vault_banks_dirty_ranking_and_single_master_synthesis_readiness() -> None:
    cb = load_cool_bank()
    sb = build_or_load_scientific_bank()

    # Verify default routing across multiple topics never lands on named dirty anchors
    banned_anchors = {
        "10-高空外墙清洁无人机",
        "15-冠维科技",
        "17-蓝星慧聚",
        "28-一触即发",
        "34-汇星",
        "38-绿之源",
        "学术答辩-08",
        "3深蓝白色系-国家自然科学项目申请答辩结题汇报PPT",
        "高性能全固态锂电池(蓝）",
    }
    for t_flag in ("低空物流无人机集群调度系统", "高安全固态电池热失控预警平台", "绿色低碳园区微电网调度"):
        pf = plan_flagship_deck(
            t_flag,
            scenes=["cover", "toc", "section_divider", "pain_points", "tech_architecture", "section_divider", "market_charts", "closing"],
            bank=cb,
            manifest={"decks": [], "capsules": []},
            record_usage=False,
        )
        assert pf["anchor_deck"]["name"] not in banned_anchors
        assert len({s["deck_name"] for s in pf["slides"]}) == 1
        assert pf["cleanliness_score"] >= 50.0

    for t_sci, pal in (("视觉Transformer高效注意力机制研究", "nsfc_navy"), ("全固态电解质界面离子输运机制", "crimson_award")):
        ps = plan_scientific_deck(
            t_sci,
            palette=pal,
            scenes=["cover", "toc", "section_divider", "pain_points", "tech_architecture", "section_divider", "experimental_results", "closing"],
            bank=sb,
            record_usage=False,
        )
        assert ps["anchor_deck"]["name"] not in banned_anchors
        assert len({s["deck_name"] for s in ps["slides"]}) == 1
        assert ps["cleanliness_score"] >= 52.0

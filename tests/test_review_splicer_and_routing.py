"""Targeted regression tests for cross-deck dark-stage splicing, scene routing, style cohesion, and visual toolchain."""
from __future__ import annotations

import importlib
import io
from pathlib import Path
from typing import Any
import warnings

import numpy as np
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Pt

from openppt.assembler.ooxml_splicer import BACKDROP_GRAFT_NAME, compose_pure_ooxml
from openppt.assembler.shell_harmonizer import (
    _estimate_pptx_slide_stage_luminance,
    auto_build_harmonize_spec,
    harmonize_assembled_shell,
)
from openppt.rewriter.slot_contract import extract_slot_contract
from openppt.scene_bank.cool_bank import _slide_matches_scene, plan_flagship_deck, search_flagship_slides
from openppt.scene_bank.scientific_bank import _sci_slide_affinity, plan_scientific_deck, search_scientific_slides
import openppt.visuals.asset_sourcer as asset_sourcer_mod
from openppt.visuals.asset_sourcer import extract_paper_figures, fetch_commons_images
from openppt.visuals.visual_compositor import composite_replacement_image


def _new_widescreen_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = int(960 * 12700)
    prs.slide_height = int(540 * 12700)
    return prs


def test_dark_stage_anchor_splicing_light_donor_inherits_dark_backdrop_and_tags_graft(tmp_path: Path) -> None:
    """P0-3 & P0-5: Dark-stage anchor splicing a light donor slide inherits dark backdrop and tags grafted <p:pic>."""
    dark_bg_png = tmp_path / "dark_gold_bg.png"
    im_dark = Image.new("RGB", (960, 540), (10, 12, 18))
    draw_d = ImageDraw.Draw(im_dark)
    draw_d.rectangle((40, 40, 920, 500), outline=(180, 140, 45), width=3)
    im_dark.save(dark_bg_png, format="PNG")

    # Anchor deck whose master/bg defaults to white, while inner stage darkness comes from full-bleed z=0 <p:pic>
    anchor_path = tmp_path / "dark_anchor.pptx"
    prs_anc = _new_widescreen_prs()
    blank_anc = prs_anc.slide_layouts[6]

    s1 = prs_anc.slides.add_slide(blank_anc)
    s1.shapes.add_picture(str(dark_bg_png), 0, 0, prs_anc.slide_width, prs_anc.slide_height)
    tb1 = s1.shapes.add_textbox(Pt(80), Pt(180), Pt(600), Pt(80))
    r1 = tb1.text_frame.paragraphs[0].add_run()
    r1.text = "黑金清算旗舰封面"
    r1.font.color.rgb = RGBColor(0xFF, 0xE0, 0x82)

    s2 = prs_anc.slides.add_slide(blank_anc)
    s2.shapes.add_picture(str(dark_bg_png), 0, 0, prs_anc.slide_width, prs_anc.slide_height)
    tb2 = s2.shapes.add_textbox(Pt(60), Pt(80), Pt(500), Pt(60))
    r2 = tb2.text_frame.paragraphs[0].add_run()
    r2.text = "核心架构内页"
    r2.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    prs_anc.save(str(anchor_path))

    # Light donor deck with explicit white background + foreground content box
    donor_path = tmp_path / "light_donor.pptx"
    prs_don = _new_widescreen_prs()
    blank_don = prs_don.slide_layouts[6]
    sd1 = prs_don.slides.add_slide(blank_don)
    fill = sd1.background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    tbd = sd1.shapes.add_textbox(Pt(70), Pt(100), Pt(620), Pt(90))
    rd = tbd.text_frame.paragraphs[0].add_run()
    rd.text = "跨库借入对比矩阵内容"
    rd.font.color.rgb = RGBColor(0x1E, 0x29, 0x3B)
    prs_don.save(str(donor_path))

    spliced_path = tmp_path / "spliced_dark.pptx"
    seq = [
        {"src": str(anchor_path), "slide": 1, "source_role": "anchor", "target_scene": "cover"},
        {"src": str(anchor_path), "slide": 2, "source_role": "anchor", "target_scene": "tech_architecture"},
        {"src": str(donor_path), "slide": 1, "source_role": "donor", "target_scene": "comparison_table"},
    ]
    compose_pure_ooxml({"anchor_pptx": str(anchor_path), "out_pptx": str(spliced_path), "sequence": seq}, spliced_path)

    # Already dark right after compose_pure_ooxml, and stays dark + tagged after shell harmonization
    prs_mid = Presentation(str(spliced_path))
    assert _estimate_pptx_slide_stage_luminance(prs_mid.slides[2]) < 0.35

    harmonized_path = tmp_path / "harmonized_dark.pptx"
    h_spec = auto_build_harmonize_spec(spliced_path, seq, chapters=["背景", "架构", "对比"])
    harmonize_assembled_shell(spliced_path, harmonized_path, h_spec)

    prs_out = Presentation(str(harmonized_path))
    donor_slide_out = prs_out.slides[2]
    assert _estimate_pptx_slide_stage_luminance(donor_slide_out) < 0.35

    grafted_pics = [
        el
        for el in donor_slide_out.shapes._spTree.findall(".//" + qn("p:pic"))
        if (el.find(f"{qn('p:nvPicPr')}/{qn('p:cNvPr')}") is not None)
        and el.find(f"{qn('p:nvPicPr')}/{qn('p:cNvPr')}").get("name") == BACKDROP_GRAFT_NAME
    ]
    assert len(grafted_pics) >= 1

    contract = extract_slot_contract(harmonized_path)
    s3_pics = contract["slides"][2]["replaceable_pics"]
    assert not any(p["role"] == "content_photo" for p in s3_pics)


def test_closing_and_instruction_slide_contamination_guards() -> None:
    """P1-6: Reject table/chart/dense slides for closing and exclude navigation/help/instruction slides everywhere."""
    fake_cool_bank: dict[str, Any] = {
        "decks": [
            {
                "id": "D_ANC",
                "name": "08-测试生物芯片",
                "rel": "decks/08-测试生物芯片.pptx",
                "mb": 12.0,
                "size_pt": [960.0, 540.0],
                "n_slides": 5,
                "color_family": "cyan_biotech",
                "polarity": "dark",
                "light_text_ratio": 1.0,
                "deck_cool_score": 96.0,
                "cover_editable": True,
                "total_charts": 1,
                "total_tables": 2,
                "unique_scenes": 4,
                "slides": [
                    {"p": 1, "scene": "cover", "cool_score": 88.0, "hdr": "微脉智感", "n_t": 4, "u_sum": 24, "charts": [], "tables": []},
                    {"p": 2, "scene": "toc", "cool_score": 85.0, "hdr": "目录", "n_t": 6, "u_sum": 36, "charts": [], "tables": []},
                    {
                        "p": 3,
                        "scene": "comparison_table",
                        "cool_score": 100.0,
                        "hdr": "导航帮助页：复制导航栏使用说明",
                        "n_t": 12,
                        "u_sum": 80,
                        "charts": [],
                        "tables": [{"rows": 5, "cols": 4, "merged": False}],
                    },
                    {
                        "p": 4,
                        "scene": "comparison_table",
                        "cool_score": 82.0,
                        "hdr": "核心性能指标对比",
                        "n_t": 10,
                        "u_sum": 75,
                        "charts": [],
                        "tables": [{"rows": 4, "cols": 4, "merged": False}],
                    },
                    {
                        "p": 5,
                        "scene": "closing",
                        "cool_score": 95.0,
                        "hdr": "感谢聆听 附表数据",
                        "n_t": 14,
                        "u_sum": 120,
                        "charts": [],
                        "tables": [{"rows": 8, "cols": 4, "merged": False}],
                    },
                ],
            }
        ]
    }

    bad_help_slide = fake_cool_bank["decks"][0]["slides"][2]
    bad_closing_table_slide = fake_cool_bank["decks"][0]["slides"][4]
    for sc_check in ("cover", "toc", "comparison_table", "pain_points", "general_layout", "closing"):
        assert _slide_matches_scene(bad_help_slide, sc_check) == 0.0
    assert _slide_matches_scene(bad_closing_table_slide, "closing") == 0.0
    assert search_flagship_slides(fake_cool_bank, "closing", style="cyan_biotech") == []

    plan = plan_flagship_deck(
        "微脉智感芯片汇报",
        style="cyan_biotech",
        scenes=["cover", "toc", "comparison_table", "closing"],
        bank=fake_cool_bank,
        manifest={"decks": [], "capsules": []},
        record_usage=False,
    )
    by_scene = {s["target_scene"]: s for s in plan["slides"]}
    assert by_scene["comparison_table"]["orig_p"] == 4
    assert by_scene["closing"]["tables"] == 0
    assert by_scene["closing"]["charts"] == 0
    assert by_scene["closing"]["orig_p"] == 1  # adapted clean cover shell rather than P5 table slide

    # Scientific bank: reject navigation tutorial, template instruction, font/icon sheets, and table-contaminated closing
    fake_sci_bank: dict[str, Any] = {
        "decks": [
            {
                "id": "sci/pku_red.pptx",
                "name": "2-文献汇报论文答辩（北大红）",
                "rel": "sci/pku_red.pptx",
                "path": "sci/pku_red.pptx",
                "mb": 3.2,
                "size_pt": [960.0, 540.0],
                "n_slides": 6,
                "color_family": "crimson_award",
                "deck_cool_score": 95.0,
                "cover_editable": True,
                "total_charts": 0,
                "total_tables": 3,
                "unique_scenes": 4,
                "slides": [
                    {"p": 1, "scene": "cover", "cool_score": 90.0, "hdr": "学位论文答辩", "n_t": 3, "u_sum": 30, "charts": 0, "tables": 0, "pics": 1},
                    {"p": 2, "scene": "toc", "cool_score": 88.0, "hdr": "汇报目录", "n_t": 6, "u_sum": 40, "charts": 0, "tables": 0, "pics": 0},
                    {"p": 3, "scene": "comparison_table", "cool_score": 100.0, "hdr": "按需使用：竖排导航版式全选并右移页面", "n_t": 8, "u_sum": 60, "charts": 0, "tables": 5, "pics": 2},
                    {"p": 4, "scene": "comparison_table", "cool_score": 99.0, "hdr": "模板说明与字体说明及版权声明", "n_t": 9, "u_sum": 70, "charts": 0, "tables": 2, "pics": 0},
                    {"p": 5, "scene": "comparison_table", "cool_score": 78.0, "hdr": "主流基线方法定量对比", "n_t": 8, "u_sum": 68, "charts": 0, "tables": 1, "pics": 0},
                    {"p": 6, "scene": "closing", "cool_score": 92.0, "hdr": "感谢指正", "n_t": 12, "u_sum": 90, "charts": 0, "tables": 1, "pics": 0},
                ],
            }
        ]
    }
    for bad_idx in (2, 3):
        for sc_check in ("comparison_table", "toc", "pain_points", "general_layout", "closing"):
            assert _sci_slide_affinity(fake_sci_bank["decks"][0]["slides"][bad_idx], sc_check, deck=fake_sci_bank["decks"][0]) == 0.0
    assert _sci_slide_affinity(fake_sci_bank["decks"][0]["slides"][5], "closing", deck=fake_sci_bank["decks"][0]) == 0.0

    sci_hits = search_scientific_slides(fake_sci_bank, "comparison_table", color_family="crimson_award")
    assert [h["p"] for h in sci_hits] == [5]

    sci_plan = plan_scientific_deck(
        "数学推理强化学习研究",
        palette="crimson_award",
        scenes=["cover", "toc", "comparison_table", "closing"],
        bank=fake_sci_bank,
        record_usage=False,
    )
    sci_by_sc = {s["target_scene"]: s for s in sci_plan["slides"]}
    assert sci_by_sc["comparison_table"]["orig_p"] == 5
    assert sci_by_sc["closing"]["tables"] == 0
    assert sci_by_sc["closing"]["orig_p"] == 1


def test_dark_polarity_donor_guard_and_scientific_toc_divider_deprioritization() -> None:
    """P0-3 & P1-6: Dark 3D anchors reject light donors; scientific TOC prefers p in (2,3) full TOC over mid-deck repeats."""
    polarity_bank: dict[str, Any] = {
        "decks": [
            {
                "id": "BG_ANC",
                "name": "23-黑金锚点",
                "rel": "decks/23-黑金锚点.pptx",
                "mb": 15.0,
                "size_pt": [960.0, 540.0],
                "n_slides": 3,
                "color_family": "black_gold",
                "polarity": "dark",
                "light_text_ratio": 1.0,
                "deck_cool_score": 95.0,
                "cover_editable": True,
                "total_charts": 0,
                "total_tables": 0,
                "unique_scenes": 3,
                "slides": [
                    {"p": 1, "scene": "cover", "cool_score": 90.0, "hdr": "黑金封面", "n_t": 4, "u_sum": 20, "charts": [], "tables": []},
                    {"p": 2, "scene": "pain_points", "cool_score": 84.0, "hdr": "行业痛点", "n_t": 9, "u_sum": 60, "charts": [], "tables": []},
                    {"p": 3, "scene": "closing", "cool_score": 86.0, "hdr": "感谢观看", "n_t": 3, "u_sum": 14, "charts": [], "tables": []},
                ],
            },
            {
                "id": "LIGHT_DONOR",
                "name": "38-浅色蓝白供体",
                "rel": "decks/38-浅色蓝白供体.pptx",
                "mb": 10.0,
                "size_pt": [960.0, 540.0],
                "n_slides": 2,
                "color_family": "cobalt_light",
                "polarity": "light",
                "light_text_ratio": 0.15,
                "deck_cool_score": 99.0,
                "cover_editable": True,
                "total_charts": 0,
                "total_tables": 1,
                "unique_scenes": 2,
                "slides": [
                    {"p": 1, "scene": "cover", "cool_score": 92.0, "hdr": "浅色封面", "n_t": 4, "u_sum": 20, "charts": [], "tables": []},
                    {"p": 2, "scene": "comparison_table", "cool_score": 99.0, "hdr": "白底竞品表", "n_t": 10, "u_sum": 80, "charts": [], "tables": [{"rows": 5, "cols": 4, "merged": False}]},
                ],
            },
            {
                "id": "MISLABELED_LIGHT_BG",
                "name": "06-伪黑金白底内页",
                "rel": "decks/06-伪黑金白底内页.pptx",
                "mb": 10.0,
                "size_pt": [960.0, 540.0],
                "n_slides": 2,
                "color_family": "black_gold",
                "polarity": "light",
                "light_text_ratio": 0.35,
                "deck_cool_score": 98.0,
                "cover_editable": True,
                "total_charts": 0,
                "total_tables": 1,
                "unique_scenes": 2,
                "slides": [
                    {"p": 1, "scene": "cover", "cool_score": 90.0, "hdr": "伪黑金", "n_t": 4, "u_sum": 20, "charts": [], "tables": []},
                    {"p": 2, "scene": "comparison_table", "cool_score": 98.0, "hdr": "白底对比表", "n_t": 10, "u_sum": 80, "charts": [], "tables": [{"rows": 5, "cols": 4, "merged": False}]},
                ],
            },
            {
                "id": "DARK_GOLD_DONOR",
                "name": "03-纯正暗黑金供体",
                "rel": "decks/03-纯正暗黑金供体.pptx",
                "mb": 12.0,
                "size_pt": [960.0, 540.0],
                "n_slides": 2,
                "color_family": "black_gold",
                "polarity": "dark",
                "light_text_ratio": 1.0,
                "deck_cool_score": 85.0,
                "cover_editable": True,
                "total_charts": 0,
                "total_tables": 1,
                "unique_scenes": 2,
                "slides": [
                    {"p": 1, "scene": "cover", "cool_score": 84.0, "hdr": "暗黑金", "n_t": 4, "u_sum": 20, "charts": [], "tables": []},
                    {"p": 2, "scene": "comparison_table", "cool_score": 84.0, "hdr": "暗场竞品表", "n_t": 10, "u_sum": 80, "charts": [], "tables": [{"rows": 5, "cols": 4, "merged": False}]},
                ],
            },
        ]
    }
    plan_bg = plan_flagship_deck(
        "曜石跨境清算网络",
        style="black_gold",
        anchor_query="23-黑金锚点",
        scenes=["cover", "pain_points", "comparison_table", "closing"],
        max_donors=1,  # donors are opt-in since single-template became the default
        bank=polarity_bank,
        manifest={"decks": [], "capsules": []},
        record_usage=False,
    )
    tbl_sl = next(s for s in plan_bg["slides"] if s["target_scene"] == "comparison_table")
    assert tbl_sl["deck_name"] == "03-纯正暗黑金供体"

    # Scientific TOC deprioritization: p in (2, 3) full TOC beats mid-deck p=6, 11, 16 chapter dividers
    sci_toc_deck = {
        "id": "sci/dividers.pptx",
        "name": "科研目录与过渡页测试",
        "rel": "sci/dividers.pptx",
        "path": "sci/dividers.pptx",
        "mb": 4.0,
        "size_pt": [960.0, 540.0],
        "n_slides": 17,
        "color_family": "teal_lab",
        "deck_cool_score": 90.0,
        "cover_editable": True,
        "total_charts": 0,
        "total_tables": 0,
        "unique_scenes": 4,
        "slides": [
            {"p": 1, "scene": "cover", "cool_score": 88.0, "hdr": "项目汇报", "n_t": 3, "u_sum": 24, "charts": 0, "tables": 0, "pics": 0},
            {"p": 2, "scene": "toc", "cool_score": 82.0, "hdr": "汇报目录", "n_t": 10, "u_sum": 64, "charts": 0, "tables": 0, "pics": 0},
            {"p": 6, "scene": "toc", "cool_score": 95.0, "hdr": "01 立项意义", "n_t": 5, "u_sum": 32, "charts": 0, "tables": 0, "pics": 0},
            {"p": 11, "scene": "toc", "cool_score": 95.0, "hdr": "01 立项意义", "n_t": 5, "u_sum": 32, "charts": 0, "tables": 0, "pics": 0},
            {"p": 16, "scene": "toc", "cool_score": 95.0, "hdr": "01 立项意义", "n_t": 5, "u_sum": 32, "charts": 0, "tables": 0, "pics": 0},
            {"p": 17, "scene": "closing", "cool_score": 86.0, "hdr": "感谢专家指导", "n_t": 2, "u_sum": 14, "charts": 0, "tables": 0, "pics": 0},
        ],
    }
    aff_p2 = _sci_slide_affinity(sci_toc_deck["slides"][1], "toc", deck=sci_toc_deck)
    aff_p6 = _sci_slide_affinity(sci_toc_deck["slides"][2], "toc", deck=sci_toc_deck)
    assert aff_p2 > aff_p6 + 35.0
    plan_toc = plan_scientific_deck(
        "森林生态遥感研究",
        palette="teal_lab",
        scenes=["cover", "toc", "closing"],
        bank={"decks": [sci_toc_deck]},
        record_usage=False,
    )
    assert plan_toc["slides"][1]["orig_p"] == 2


def test_anchor_first_single_style_cohesion_and_max_donors_zero() -> None:
    """Anchor-first cohesion: keep 100% anchor slides when anchor satisfies scenes (affinity >= 60), and honor max_donors=0."""
    cohesion_bank: dict[str, Any] = {
        "decks": [
            {
                "id": "ANC_MAIN",
                "name": "17-主母版硅光",
                "rel": "decks/17-主母版硅光.pptx",
                "mb": 14.0,
                "size_pt": [960.0, 540.0],
                "n_slides": 6,
                "color_family": "neon_blue",
                "polarity": "dark",
                "light_text_ratio": 1.0,
                "deck_cool_score": 86.0,
                "cover_editable": True,
                "total_charts": 1,
                "total_tables": 1,
                "unique_scenes": 6,
                "slides": [
                    {"p": 1, "scene": "cover", "cool_score": 82.0, "hdr": "封面", "n_t": 4, "u_sum": 22, "charts": [], "tables": []},
                    {"p": 2, "scene": "toc", "cool_score": 76.0, "hdr": "目录", "n_t": 6, "u_sum": 36, "charts": [], "tables": []},
                    {"p": 3, "scene": "pain_points", "cool_score": 66.0, "hdr": "痛点剖析", "n_t": 9, "u_sum": 68, "charts": [], "tables": []},
                    {"p": 4, "scene": "tech_architecture", "cool_score": 68.0, "hdr": "核心架构", "n_t": 10, "u_sum": 74, "charts": [], "tables": []},
                    {"p": 5, "scene": "market_charts", "cool_score": 65.0, "hdr": "增长曲线", "n_t": 8, "u_sum": 58, "charts": [{"type": "bar"}], "tables": []},
                    {"p": 6, "scene": "closing", "cool_score": 75.0, "hdr": "感谢聆听", "n_t": 3, "u_sum": 14, "charts": [], "tables": []},
                ],
            },
            {
                "id": "DONOR_HIGH",
                "name": "34-高分外来模板",
                "rel": "decks/34-高分外来模板.pptx",
                "mb": 14.0,
                "size_pt": [960.0, 540.0],
                "n_slides": 5,
                "color_family": "neon_blue",
                "polarity": "dark",
                "light_text_ratio": 1.0,
                "deck_cool_score": 99.0,
                "cover_editable": True,
                "total_charts": 1,
                "total_tables": 1,
                "unique_scenes": 5,
                "slides": [
                    {"p": 1, "scene": "cover", "cool_score": 99.0, "hdr": "封面", "n_t": 4, "u_sum": 22, "charts": [], "tables": []},
                    {"p": 2, "scene": "pain_points", "cool_score": 99.0, "hdr": "外来痛点", "n_t": 9, "u_sum": 70, "charts": [], "tables": []},
                    {"p": 3, "scene": "tech_architecture", "cool_score": 99.0, "hdr": "外来架构", "n_t": 10, "u_sum": 75, "charts": [], "tables": []},
                    {"p": 4, "scene": "market_charts", "cool_score": 99.0, "hdr": "外来图表", "n_t": 8, "u_sum": 60, "charts": [{"type": "bar"}], "tables": []},
                    {"p": 5, "scene": "comparison_table", "cool_score": 99.0, "hdr": "外来表格", "n_t": 10, "u_sum": 80, "charts": [], "tables": [{"rows": 4, "cols": 4, "merged": False}]},
                ],
            },
        ]
    }
    plan_all_anc = plan_flagship_deck(
        "硅光互连系统",
        style="neon_blue",
        anchor_query="17-主母版硅光",
        scenes=["cover", "toc", "pain_points", "tech_architecture", "market_charts", "closing"],
        bank=cohesion_bank,
        manifest={"decks": [], "capsules": []},
        record_usage=False,
    )
    assert all(s["source_role"] == "anchor" for s in plan_all_anc["slides"])
    assert {s["deck_name"] for s in plan_all_anc["slides"]} == {"17-主母版硅光"}

    # Strict max_donors=0 keeps 100% single-template slides even when comparison_table is requested
    plan_strict_single = plan_flagship_deck(
        "硅光互连系统",
        style="neon_blue",
        anchor_query="17-主母版硅光",
        scenes=["cover", "pain_points", "comparison_table", "closing"],
        max_donors=0,
        bank=cohesion_bank,
        manifest={"decks": [], "capsules": []},
        record_usage=False,
    )
    assert all(s["source_role"] in ("anchor", "anchor_adapt") for s in plan_strict_single["slides"])
    assert {s["deck_name"] for s in plan_strict_single["slides"]} == {"17-主母版硅光"}

    # Scientific Anchor-First check
    sci_cohesion_bank: dict[str, Any] = {
        "decks": [
            {
                "id": "sci/anc.pptx",
                "name": "1-国自然主模板",
                "rel": "sci/anc.pptx",
                "path": "sci/anc.pptx",
                "mb": 4.0,
                "size_pt": [960.0, 540.0],
                "n_slides": 5,
                "color_family": "nsfc_navy",
                "deck_cool_score": 84.0,
                "cover_editable": True,
                "total_charts": 1,
                "total_tables": 0,
                "unique_scenes": 5,
                "slides": [
                    {"p": 1, "scene": "cover", "cool_score": 84.0, "hdr": "申报书封面", "n_t": 3, "u_sum": 28, "charts": 0, "tables": 0, "pics": 0},
                    {"p": 2, "scene": "toc", "cool_score": 80.0, "hdr": "目录", "n_t": 6, "u_sum": 40, "charts": 0, "tables": 0, "pics": 0},
                    {"p": 3, "scene": "pain_points", "cool_score": 66.0, "hdr": "立项依据", "n_t": 8, "u_sum": 70, "charts": 0, "tables": 0, "pics": 1},
                    {"p": 4, "scene": "experimental_results", "cool_score": 68.0, "hdr": "实验验证", "n_t": 7, "u_sum": 65, "charts": 1, "tables": 0, "pics": 1},
                    {"p": 5, "scene": "closing", "cool_score": 82.0, "hdr": "敬请批评指正", "n_t": 2, "u_sum": 12, "charts": 0, "tables": 0, "pics": 0},
                ],
            },
            {
                "id": "sci/don.pptx",
                "name": "2-高分科研供体",
                "rel": "sci/don.pptx",
                "path": "sci/don.pptx",
                "mb": 5.0,
                "size_pt": [960.0, 540.0],
                "n_slides": 4,
                "color_family": "nsfc_navy",
                "deck_cool_score": 99.0,
                "cover_editable": True,
                "total_charts": 1,
                "total_tables": 1,
                "unique_scenes": 4,
                "slides": [
                    {"p": 1, "scene": "cover", "cool_score": 98.0, "hdr": "封面", "n_t": 3, "u_sum": 28, "charts": 0, "tables": 0, "pics": 0},
                    {"p": 2, "scene": "pain_points", "cool_score": 99.0, "hdr": "外来立项依据", "n_t": 9, "u_sum": 80, "charts": 0, "tables": 0, "pics": 1},
                    {"p": 3, "scene": "experimental_results", "cool_score": 99.0, "hdr": "外来实验", "n_t": 9, "u_sum": 80, "charts": 1, "tables": 0, "pics": 1},
                    {"p": 4, "scene": "comparison_table", "cool_score": 99.0, "hdr": "外来对比表", "n_t": 8, "u_sum": 75, "charts": 0, "tables": 1, "pics": 0},
                ],
            },
        ]
    }
    sci_anc_plan = plan_scientific_deck(
        "国自然重点项目答辩",
        palette="nsfc_navy",
        anchor_query="1-国自然主模板",
        scenes=["cover", "toc", "pain_points", "experimental_results", "closing"],
        bank=sci_cohesion_bank,
        record_usage=False,
    )
    assert all(s["source_role"] == "anchor" for s in sci_anc_plan["slides"])

    sci_zero_donor = plan_scientific_deck(
        "国自然重点项目答辩",
        palette="nsfc_navy",
        anchor_query="1-国自然主模板",
        scenes=["cover", "pain_points", "comparison_table", "closing"],
        max_donors=0,
        bank=sci_cohesion_bank,
        record_usage=False,
    )
    assert all(s["source_role"] in ("anchor", "anchor_adapt") for s in sci_zero_donor["slides"])


def test_asset_sourcer_zero_warnings_references_stop_and_commons_fallback(tmp_path: Path, monkeypatch) -> None:
    """P2-10, P2-11, P2-12: Zero fitz deprecation warnings, References excluded from sections_preview, Commons 0-hit retry."""
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        importlib.reload(asset_sourcer_mod)
    dep_warnings = [w for w in caught if issubclass(w.category, DeprecationWarning)]
    assert dep_warnings == []

    fitz = asset_sourcer_mod.fitz
    pdf_path = tmp_path / "synthetic_paper.pdf"
    doc = fitz.open()
    pg1 = doc.new_page(width=595, height=842)
    pg1.insert_text((50, 50), "Efficient Optical Interconnects for Wafer-Scale Clusters", fontsize=16)
    pg1.insert_text(
        (50, 92),
        "Abstract: We propose a low-energy silicon photonic crossbar achieving 3.2 Tbps bandwidth across 64 nodes with deterministic sub-100ns tail latency.",
        fontsize=10,
    )
    pg1.insert_text((50, 142), "1. Introduction", fontsize=12)
    pg1.insert_text((50, 178), "Optical links eliminate electrical SerDes bottlenecks in dense accelerators.", fontsize=10)
    # Draw multi-subplot chart rectangle + bottom X-axis tick labels above Figure 1 caption
    sh = pg1.new_shape()
    sh.draw_rect(fitz.Rect(80, 215, 500, 360))
    sh.finish(color=(0.1, 0.3, 0.7), fill=(0.82, 0.90, 0.98), width=2.0)
    sh.draw_line(fitz.Point(95, 345), fitz.Point(485, 240))
    sh.finish(color=(0.85, 0.2, 0.15), width=2.5)
    sh.commit()
    pg1.insert_text((95, 376), "100G        400G        800G        1.6T        3.2T", fontsize=9, color=(0.05, 0.05, 0.05))
    pg1.insert_text((80, 412), "Figure 1: Throughput scaling across five optical link generations.", fontsize=10)
    pg1.insert_text((50, 464), "2. Experimental Setup", fontsize=12)
    pg1.insert_text((50, 502), "We evaluate bit-error rates across thermal sweeps from 25C to 85C.", fontsize=10)

    pg2 = doc.new_page(width=595, height=842)
    pg2.insert_text((50, 60), "References", fontsize=13)
    pg2.insert_text((50, 102), "1. Vaswani, A. Attention Is All You Need. NeurIPS 2017.", fontsize=10)
    pg2.insert_text((50, 144), "2. Dao, T. FlashAttention-2: Faster Attention with Better Parallelism.", fontsize=10)
    pg2.insert_text((50, 190), "参考文献", fontsize=12)
    pg2.insert_text((50, 232), "3. 王五. 硅基光电子芯片互连综述. 光学学报, 2025.", fontsize=10)
    doc.save(str(pdf_path))
    doc.close()

    digest = extract_paper_figures(str(pdf_path), tmp_path / "paper_out")
    sec_prev = digest["sections_preview"]
    assert any("1. Introduction" in s for s in sec_prev)
    assert any("2. Experimental Setup" in s for s in sec_prev)
    assert not any("References" in s or "Vaswani" in s or "FlashAttention" in s or "参考文献" in s or "王五" in s for s in sec_prev)
    assert digest["figures_count"] == 1
    fig_im = Image.open(digest["figures"][0]["path"])
    assert fig_im.width >= 300 and fig_im.height >= 200

    # Mock Commons search: 0 hits on 6-word query -> HTTP 429 backoff -> 200 hit on simplified 3-keyword query
    sample_jpg_buf = io.BytesIO()
    sample_im = Image.new("RGB", (800, 560), (24, 48, 92))
    dr = ImageDraw.Draw(sample_im)
    for idx_r in range(10):
        dr.rectangle((60 + idx_r * 65, 80 + (idx_r % 3) * 90, 110 + idx_r * 65, 220 + (idx_r % 3) * 90), fill=(40 + idx_r * 18, 170, 235))
    sample_im.save(sample_jpg_buf, format="JPEG", quality=90)
    sample_jpg_bytes = sample_jpg_buf.getvalue()

    seen_calls: list[tuple[str, dict[str, str] | None, dict[str, str]]] = []
    sleep_delays: list[float] = []
    monkeypatch.setattr(asset_sourcer_mod.time, "sleep", lambda d: sleep_delays.append(float(d)))

    class _FakeResp:
        def __init__(self, status_code: int, json_obj: dict[str, Any] | None = None, content: bytes = b"", headers: dict[str, str] | None = None):
            self.status_code = status_code
            self._json = json_obj or {}
            self.content = content
            self.headers = headers or {}

        def json(self) -> dict[str, Any]:
            return self._json

        def raise_for_status(self) -> None:
            if self.status_code >= 400:
                raise RuntimeError(f"HTTP {self.status_code}")

    api_attempt = {"n": 0}

    def _fake_get(self, url: str, params: dict[str, str] | None = None, timeout: float = 25.0, **kwargs: Any) -> _FakeResp:
        seen_calls.append((url, params, dict(self.headers)))
        if "api.php" in url:
            api_attempt["n"] += 1
            if api_attempt["n"] == 1:
                # Full >3 word query returns 0 hits
                return _FakeResp(200, {"query": {"pages": {}}})
            if api_attempt["n"] == 2:
                # Rate limit 429 triggers backoff retry
                return _FakeResp(429, headers={"Retry-After": "0.2"})
            return _FakeResp(
                200,
                {
                    "query": {
                        "pages": {
                            "101": {
                                "title": "File:Autonomous_quadruped_substation_inspection.jpg",
                                "imageinfo": [
                                    {
                                        "mime": "image/jpeg",
                                        "thumbwidth": 800,
                                        "thumbheight": 560,
                                        "thumburl": "https://upload.wikimedia.org/fake_thumb.jpg",
                                    }
                                ],
                            }
                        }
                    }
                },
            )
        return _FakeResp(200, content=sample_jpg_bytes)

    monkeypatch.setattr(asset_sourcer_mod.httpx.Client, "get", _fake_get)
    manifest = fetch_commons_images(
        "autonomous quadruped inspection robot mountain power grid",
        tmp_path / "commons_out",
        limit=2,
    )
    assert manifest["count"] == 1
    assert len(sleep_delays) == 1
    api_queries = [c[1]["gsrsearch"] for c in seen_calls if c[1] and "gsrsearch" in c[1]]
    assert len(api_queries) >= 2
    simplified_words = api_queries[1].replace(" filetype:bitmap", "").split()
    assert 2 <= len(simplified_words) <= 3
    ua = seen_calls[0][2].get("user-agent") or seen_calls[0][2].get("User-Agent") or ""
    assert "OpenPPT/" in ua


def test_visual_compositor_downsamples_oversized_opaque_and_preserves_alpha() -> None:
    """P2-12: Cap oversized 3600x2400 opaque images to slot budget (<=1920px) as JPEG q=88; keep PNG when alpha < 252."""
    rng = np.random.default_rng(42)
    yy = np.linspace(20, 220, 2400, dtype=np.float32)[:, None]
    xx = np.linspace(30, 200, 3600, dtype=np.float32)[None, :]
    rgb = np.stack(
        [
            np.clip(xx * 0.8 + rng.normal(0, 4, (2400, 3600)), 0, 255),
            np.clip(yy * 0.9 + rng.normal(0, 4, (2400, 3600)), 0, 255),
            np.clip((xx + yy) * 0.45, 0, 255),
            np.full((2400, 3600), 255.0, dtype=np.float32),
        ],
        axis=-1,
    ).astype(np.uint8)
    huge_opaque_rgba = Image.fromarray(rgb)

    # 300x200 pt card slot -> min(1440, max(640, int(300*2.2)=660)) = 660px long edge, opaque RGBA -> JPEG
    blob_card, ext_card = composite_replacement_image(
        huge_opaque_rgba,
        (60.0, 120.0, 300.0, 200.0),
        blend_mode="raw",
        is_dark_stage=False,
        fit_mode="cover",
    )
    assert ext_card == "jpg"
    im_card = Image.open(io.BytesIO(blob_card))
    assert max(im_card.size) == 660
    assert len(blob_card) < 350_000

    # Full-slide 960x540 pt slot -> int(960*2.2)=2112 clamped to 1440px max long edge
    blob_hero, ext_hero = composite_replacement_image(
        huge_opaque_rgba,
        (0.0, 0.0, 960.0, 540.0),
        blend_mode="raw",
        is_dark_stage=False,
        fit_mode="cover",
    )
    assert ext_hero == "jpg"
    im_hero = Image.open(io.BytesIO(blob_hero))
    assert max(im_hero.size) == 1440

    # True transparent RGBA cutout (alpha == 0 outer border) stays PNG and caps <= 1280px for 320x240 pt slot
    trans_arr = rgb.copy()
    trans_arr[:200, :, 3] = 0
    trans_arr[-200:, :, 3] = 0
    huge_trans_rgba = Image.fromarray(trans_arr)
    blob_png, ext_png = composite_replacement_image(
        huge_trans_rgba,
        (80.0, 120.0, 320.0, 240.0),
        blend_mode="raw",
        is_dark_stage=False,
        fit_mode="contain",
    )
    assert ext_png == "png"
    im_png = Image.open(io.BytesIO(blob_png))
    assert max(im_png.size) <= 1280
    assert int(np.asarray(im_png.convert("RGBA"))[..., 3].min()) == 0

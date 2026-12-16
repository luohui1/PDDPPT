"""Offline unit tests for Design DNA inference, deck DNA extraction, slide relations, and MMR retrieval."""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt
import pytest

from openppt.design_dna import (
    CANONICAL_SLIDE_RELATIONS,
    extract_deck_design_dna,
    infer_project_design_profile,
    infer_slide_content_relation,
    native_palette_fit,
)
from openppt.scene_bank.cool_bank import (
    COMPATIBLE_FAMILIES,
    STYLE_FONT_PROFILES,
    STYLE_LABELS_ZH,
    infer_flagship_style,
    plan_flagship_deck,
)
from openppt.scene_bank.scientific_bank import (
    _SCI_CORE_TEMPLATES,
    _classify_color_family,
    infer_scientific_style,
    plan_scientific_deck,
)


def _make_slide(
    p: int,
    scene: str,
    *,
    cool: float = 82.0,
    hdr: str = "核心模块说明",
    n_t: int = 10,
    pic: int = 1,
    vec: int = 18,
    charts: int = 0,
    tables: int = 0,
    ph_ratio: float = 0.0,
    tags: list[str] | None = None,
    has_backdrop_photo: bool = False,
) -> dict[str, Any]:
    return {
        "p": p,
        "scene": scene,
        "tags": list(tags or []),
        "cool_score": cool,
        "hdr": hdr,
        "n_t": n_t,
        "u_sum": n_t * 10,
        "pic": pic,
        "vec": vec,
        "ph_ratio": ph_ratio,
        "sc_big": 0,
        "svg_blip": 0,
        "dup_ov": 0,
        "charts": [{"idx": i} for i in range(charts)],
        "tables": [{"idx": i, "merged": False} for i in range(tables)],
        "wm": False,
        **({"has_backdrop_photo": True} if has_backdrop_photo else {}),
    }


def _make_sci_slide(
    p: int,
    scene: str,
    *,
    cool: float = 82.0,
    hdr: str = "研究内容",
    n_t: int = 8,
    pics: int = 1,
    charts: int = 0,
    tables: int = 0,
    tags: list[str] | None = None,
) -> dict[str, Any]:
    return {
        "p": p,
        "scene": scene,
        "tags": list(tags or []),
        "cool_score": cool,
        "hdr": hdr,
        "n_t": n_t,
        "u_sum": n_t * 12,
        "charts": charts,
        "tables": tables,
        "pics": pics,
    }


def _synthetic_cool_bank() -> dict[str, Any]:
    base_scenes = [
        ("cover", "项目主页", 4, 1, 0, 0),
        ("toc", "汇报目录", 8, 0, 0, 0),
        ("pain_points", "核心痛点与挑战", 10, 1, 0, 0),
        ("tech_architecture", "系统技术架构", 12, 2, 0, 0),
        ("process_workflow", "业务闭环流程", 10, 1, 0, 0),
        ("market_charts", "市场增长数据", 8, 0, 1, 0),
        ("comparison_table", "方案指标对比", 6, 0, 0, 1),
        ("business_model", "商业模式", 10, 1, 0, 0),
        ("timeline_roadmap", "发展里程碑", 8, 0, 0, 0),
        ("closing", "感谢聆听", 2, 0, 0, 0),
    ]

    def _deck(
        did: str,
        name: str,
        rel: str,
        family: str,
        polarity: str,
        cool: float,
        accents: list[str],
        hdr_prefix: str = "",
        extra_pic: int = 0,
        ph_ratio: float = 0.0,
        charts_override: int | None = None,
    ) -> dict[str, Any]:
        slides = []
        tot_charts = 0
        tot_tables = 0
        for pno, (sc, hdr, nt, pic, ch, tb) in enumerate(base_scenes, start=1):
            c_cnt = charts_override if (sc == "market_charts" and charts_override is not None) else ch
            tot_charts += c_cnt
            tot_tables += tb
            slides.append(
                _make_slide(
                    pno,
                    sc,
                    cool=cool,
                    hdr=f"{hdr_prefix}{hdr}".strip(),
                    n_t=nt,
                    pic=pic + extra_pic,
                    charts=c_cnt,
                    tables=tb,
                    ph_ratio=ph_ratio,
                )
            )
        return {
            "id": did,
            "name": name,
            "rel": rel,
            "mb": 12.0,
            "size_pt": [960.0, 540.0],
            "n_slides": len(slides),
            "color_family": family,
            "polarity": polarity,
            "accents": accents,
            "deck_cool_score": cool,
            "cover_editable": True,
            "total_charts": tot_charts,
            "total_tables": tot_tables,
            "unique_scenes": len(base_scenes),
            "slides": slides,
        }

    return {
        "decks": [
            _deck("d_saas", "01-云枢SaaS工作流UI模板", "A113/saas_ui.pptx", "cobalt_light", "light", 82.0, ["1D4ED8", "0EA5E9", "64748B"], hdr_prefix="软件平台 "),
            _deck("d_agri", "02-麦谷丰登农村种植项目", "A113/agri_rural.pptx", "emerald_fresh", "light", 86.0, ["16A34A", "F59E0B"], hdr_prefix="乡村振兴农业 ", extra_pic=8, ph_ratio=0.55),
            _deck("d_consumer", "03-暖心生活消费硬件", "A113/warm_consumer.pptx", "warm_consumer", "light", 81.0, ["EA580C", "0D9488"], hdr_prefix="智能穿戴产品 ", extra_pic=2),
            _deck("d_cyber", "04-星网工业智控3D工程", "A113/cyber_industrial.pptx", "neon_blue", "dark", 85.0, ["0B4F8A", "00D4FF", "38BDF8"], hdr_prefix="智能巡检装备 ", charts_override=2),
            _deck("d_traffic", "05-高速公路桥梁交通监控", "A113/traffic_road.pptx", "cobalt_light", "light", 88.0, ["0284C7", "F97316"], hdr_prefix="交通公路桥梁 ", extra_pic=6, ph_ratio=0.5),
            _deck("d_heritage", "06-古籍非遗瓷韵文化", "A113/heritage_craft.pptx", "warm_heritage", "light", 89.0, ["9A3412", "D97706"], hdr_prefix="非遗古籍 ", extra_pic=5, ph_ratio=0.45),
        ]
    }


def _synthetic_scientific_bank() -> dict[str, Any]:
    def _sci_deck(
        rel: str,
        name: str,
        family: str,
        n_slides: int,
        cool: float,
        charts: int,
        tables: int,
        hdr_prefix: str = "",
        kit_markers: bool = False,
    ) -> dict[str, Any]:
        core = [
            ("cover", "科研汇报封面", 3, 0, 0),
            ("toc", "汇报目录", 6, 0, 0),
            ("pain_points", "立项依据与科学问题", 9, 0, 0),
            ("tech_architecture", "研究内容与核心机制", 10, 0, 0),
            ("process_workflow", "技术路线与方法", 8, 0, 0),
            ("experimental_results", "实验结果与表征", 7, 1 if charts else 0, 0),
            ("market_charts", "定量曲线对比", 6, 1 if charts > 1 else 0, 0),
            ("comparison_table", "性能指标对比", 5, 0, 1 if tables else 0),
            ("timeline_roadmap", "年度研究计划", 6, 0, 0),
            ("patents_awards", "研究基础与成果", 8, 0, 0),
            ("closing", "感谢各位专家指导", 2, 0, 0),
        ]
        slides: list[dict[str, Any]] = []
        for idx in range(1, n_slides + 1):
            sc, hdr, nt, ch, tb = core[(idx - 1) % len(core)]
            if idx == 1:
                sc = "cover"
            elif idx == n_slides:
                sc = "closing"
            eff_hdr = f"按需添加：{hdr}" if (kit_markers and 2 <= idx <= 6) else f"{hdr_prefix}{hdr}"
            slides.append(_make_sci_slide(idx, sc, cool=cool, hdr=eff_hdr, n_t=nt, charts=ch, tables=tb))
        return {
            "id": rel,
            "name": name,
            "rel": rel,
            "path": rel,
            "mb": 6.0,
            "size_pt": [960.0, 540.0],
            "n_slides": n_slides,
            "color_family": family,
            "deck_cool_score": cool,
            "cover_editable": True,
            "total_charts": charts,
            "total_tables": tables,
            "unique_scenes": len(core),
            "slides": slides,
        }

    return {
        "decks": [
            _sci_deck("templates/kit_slate_58.pptx", "文献汇报论文答辩（灰）", "slate_minimal", 58, 137.2, 0, 17, kit_markers=True),
            _sci_deck("templates/compact_slate.pptx", "【高级灰】极简科研文献汇报", "slate_minimal", 24, 108.0, 3, 2, hdr_prefix="模型与算法 "),
            _sci_deck("templates/kit_teal_58.pptx", "文献汇报论文答辩（绿）", "teal_lab", 58, 137.2, 0, 17, kit_markers=True),
            _sci_deck("templates/compact_teal.pptx", "生科蛋白结构研究汇报（青绿）", "teal_lab", 20, 112.0, 3, 1, hdr_prefix="蛋白生物 "),
            _sci_deck("templates/forest_teal.pptx", "联合基金(亚热带岩性森林 绿色）", "teal_lab", 18, 121.0, 2, 1, hdr_prefix="森林生态 "),
            _sci_deck("templates/compact_navy.pptx", "深蓝白色系-国家自然科学基金汇报", "nsfc_navy", 20, 113.0, 2, 1),
            _sci_deck("templates/compact_warm.pptx", "【深蓝橙】能源材料科学基金汇报", "warm_academic", 22, 114.0, 2, 1),
            _sci_deck("templates/compact_crimson.pptx", "红色-重点项目结题与进步奖答辩", "crimson_award", 20, 112.0, 1, 2),
            _sci_deck("templates/compact_purple.pptx", "紫色-前沿量子物理汇报", "academic_purple", 20, 109.0, 1, 1),
        ]
    }


def test_infer_project_design_profile_archetypes_and_polarity() -> None:
    dify = infer_project_design_profile("Dify Agent 工作流编排与企业级 AI 应用开发平台")
    assert dify["archetype"] == "software_saas"
    assert dify["design_world"] == "clean_saas"
    assert dify["preferred_polarity"] == "light"
    assert dify["preferred_styles"] == ["cobalt_light", "neon_blue", "violet_cyber"]
    assert dify["preferred_chart_style"] == "clean_2d_or_kpi"
    assert dify["media_expectation"] == "product_ui_and_arch"

    dify_dark = infer_project_design_profile("Dify Agent 暗黑赛博控制台")
    assert dify_dark["archetype"] == "software_saas"
    assert dify_dark["preferred_polarity"] == "dark"

    pet = infer_project_design_profile("宠物智能健康项圈：多模态体征监测与走失预警伴侣硬件")
    assert pet["archetype"] == "consumer_hardware"
    assert pet["design_world"] == "warm_consumer"
    assert pet["preferred_polarity"] == "light"
    assert pet["preferred_styles"] == ["warm_consumer", "emerald_fresh", "cobalt_light"]
    assert pet["preferred_chart_style"] == "clean_2d_or_kpi"
    assert pet["media_expectation"] == "product_and_lifestyle_scene"

    cable = infer_project_design_profile("高压电缆巡检机器人")
    assert cable["archetype"] == "industrial_deeptech"
    assert cable["design_world"] == "cyber_3d"
    assert cable["preferred_polarity"] == "dark"
    assert cable["preferred_styles"][0] == "neon_blue"
    assert cable["preferred_chart_style"] == "volumetric_3d"
    assert cable["media_expectation"] == "hardware_engineering_scene"

    af3 = infer_project_design_profile("AlphaFold3 蛋白质结构预测精读")
    assert af3["archetype"] == "scientific_research"
    assert af3["design_world"] == "academic_editorial"
    assert af3["preferred_polarity"] == "light"
    assert af3["preferred_styles"] == ["teal_lab", "nsfc_navy", "slate_minimal"]

    nlm = infer_project_design_profile("NatureLM 科学基座大模型论文解读")
    assert nlm["archetype"] == "scientific_research"
    assert nlm["preferred_styles"] == ["slate_minimal", "nsfc_navy", "academic_purple"]

    bat = infer_project_design_profile("全固态锂电池界面电化学表征研究")
    assert bat["archetype"] == "scientific_research"
    assert bat["preferred_styles"] == ["warm_academic", "nsfc_navy"]


def test_flagship_archetypes_select_distinct_profiles_styles_and_anchors() -> None:
    bank = _synthetic_cool_bank()
    assert "warm_consumer" in COMPATIBLE_FAMILIES
    assert "warm_consumer" in STYLE_LABELS_ZH
    assert "warm_consumer" in STYLE_FONT_PROFILES

    p_dify = plan_flagship_deck("Dify Agent 工作流编排平台", style="auto", bank=bank)
    p_pet = plan_flagship_deck("宠物智能健康项圈", style="auto", bank=bank)
    p_cable = plan_flagship_deck("高压电缆巡检机器人", style="auto", bank=bank)

    assert p_dify["project_archetype"] == "software_saas"
    assert p_pet["project_archetype"] == "consumer_hardware"
    assert p_cable["project_archetype"] == "industrial_deeptech"

    assert {p_dify["design_world"], p_pet["design_world"], p_cable["design_world"]} == {
        "clean_saas",
        "warm_consumer",
        "cyber_3d",
    }
    assert {p_dify["resolved_style"], p_pet["resolved_style"], p_cable["resolved_style"]} == {
        "cobalt_light",
        "warm_consumer",
        "neon_blue",
    }
    assert {
        p_dify["anchor_deck"]["name"],
        p_pet["anchor_deck"]["name"],
        p_cable["anchor_deck"]["name"],
    } == {
        "01-云枢SaaS工作流UI模板",
        "03-暖心生活消费硬件",
        "04-星网工业智控3D工程",
    }

    for plan in (p_dify, p_pet, p_cable):
        assert "design_dna" in plan
        assert isinstance(plan["preserve_native_palette"], bool)
        assert plan["preserve_native_palette"] is True
        # Must remain 100% JSON serializable
        json.dumps(plan, ensure_ascii=False)

    # Explicit user overrides must remain honored
    assert infer_flagship_style("Dify Agent 工作流", style_hint="neon_blue") == "neon_blue"
    assert infer_flagship_style("高压电缆巡检机器人", style_hint="black_gold") == "black_gold"
    assert infer_flagship_style("高压电缆巡检机器人", style_hint="auto", prefer_dark=False) == "cobalt_light"


def test_cool_bank_graceful_fallback_when_warm_consumer_absent() -> None:
    bank = _synthetic_cool_bank()
    # Remove warm_consumer deck completely; consumer_hardware must degrade gracefully without raising
    bank["decks"] = [d for d in bank["decks"] if d["color_family"] != "warm_consumer"]
    plan = plan_flagship_deck("宠物智能健康项圈", style="auto", bank=bank)
    assert plan["resolved_style"] == "warm_consumer"
    assert plan["anchor_deck"]["color_family"] in ("cobalt_light", "emerald_fresh")
    assert plan["anchor_deck"]["name"] != "02-麦谷丰登农村种植项目"
    assert plan["preserve_native_palette"] is False

    # Even if only dark decks exist, plan_flagship_deck falls back cleanly without ValueError
    dark_only = {"decks": [d for d in bank["decks"] if d["polarity"] == "dark"]}
    plan_dark_fb = plan_flagship_deck("宠物智能健康项圈", style="auto", bank=dark_only)
    assert plan_dark_fb["anchor_deck"]["name"] == "04-星网工业智控3D工程"
    assert plan_dark_fb["preserve_native_palette"] is False


def test_cool_bank_has_zero_local_cache_bias(tmp_path: Path) -> None:
    ms_root = tmp_path / "ms_cool"
    (ms_root / "decks_full").mkdir(parents=True)

    # Create two identical clean PPTX covers so _inspect_cached_cover_quality reports zero defects
    for fname in ("deck_a.pptx", "deck_b.pptx"):
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        s1 = prs.slides.add_slide(prs.slide_layouts[6])
        for idx, txt in enumerate(("全矢量主标题", "清晰副标题说明", "核心指标亮点")):
            r = s1.shapes.add_textbox(Inches(1.0), Inches(1.2 + idx * 0.9), Inches(8.0), Inches(0.7)).text_frame.paragraphs[0].add_run()
            r.text = txt
            r.font.size = Pt(32 - idx * 6)
        s2 = prs.slides.add_slide(prs.slide_layouts[6])
        s2.shapes.add_textbox(Inches(2.0), Inches(2.5), Inches(6.0), Inches(1.0)).text_frame.text = "感谢聆听"
        prs.save(ms_root / "decks_full" / fname)

    base_a = {
        "id": "a",
        "name": "01-通用SaaS模版A",
        "rel": "A113/deck_a.pptx",
        "color_family": "cobalt_light",
        "polarity": "light",
        "size_pt": [960.0, 540.0],
        "deck_cool_score": 82.0,
        "cover_editable": True,
        "total_charts": 1,
        "total_tables": 1,
        "slides": [
            _make_slide(1, "cover", cool=85.0, n_t=3),
            _make_slide(2, "market_charts", cool=82.0, charts=1),
            _make_slide(3, "closing", cool=80.0, n_t=1),
        ],
    }
    base_b = {
        **base_a,
        "id": "b",
        "name": "02-通用SaaS模版B",
        "rel": "A113/deck_b.pptx",
        "deck_cool_score": 81.5,
    }
    bank = {"decks": [base_a, base_b]}

    # Case 1: Only deck_b is cached locally; deck_a (higher score) must still win
    man_only_b = {
        "decks": [
            {"orig_rel": "A113/deck_a.pptx", "vault_path": "decks_full/missing_a.pptx", "slim_mb": 10.0},
            {"orig_rel": "A113/deck_b.pptx", "vault_path": "decks_full/deck_b.pptx", "slim_mb": 10.0},
        ],
        "capsules": [],
    }
    p1 = plan_flagship_deck("Dify SaaS 应用平台", style="cobalt_light", scenes=["cover", "market_charts", "closing"], bank=bank, manifest=man_only_b, cache_dir=ms_root)

    # Case 2: Only deck_a is cached locally; selection must be identical
    man_only_a = {
        "decks": [
            {"orig_rel": "A113/deck_a.pptx", "vault_path": "decks_full/deck_a.pptx", "slim_mb": 10.0},
            {"orig_rel": "A113/deck_b.pptx", "vault_path": "decks_full/missing_b.pptx", "slim_mb": 10.0},
        ],
        "capsules": [],
    }
    p2 = plan_flagship_deck("Dify SaaS 应用平台", style="cobalt_light", scenes=["cover", "market_charts", "closing"], bank=bank, manifest=man_only_a, cache_dir=ms_root)
    assert p1["anchor_deck"]["name"] == p2["anchor_deck"]["name"] == "01-通用SaaS模版A"


def test_cool_bank_mmr_breaks_cloned_layout_monoculture() -> None:
    # Two near-identical cloned decks at score ~86 vs a genuinely distinct layout within the 12-pt band
    cloned_slides = [
        _make_slide(1, "cover", n_t=4),
        _make_slide(2, "pain_points", n_t=20),
        _make_slide(3, "tech_architecture", n_t=20),
        _make_slide(4, "closing", n_t=2),
    ]
    distinct_slides = [
        _make_slide(1, "cover", n_t=4),
        _make_slide(2, "pain_points", n_t=9),
        _make_slide(3, "comparison_table", n_t=6, tables=1),
        _make_slide(4, "market_charts", n_t=6, charts=2),
        _make_slide(5, "closing", n_t=2),
    ]
    bank = {
        "decks": [
            {
                "id": "c1", "name": "01-克隆布局Alpha", "rel": "A113/c1.pptx",
                "color_family": "cobalt_light", "polarity": "light", "size_pt": [960.0, 540.0],
                "deck_cool_score": 85.0, "cover_editable": True, "total_charts": 0, "total_tables": 0,
                "slides": cloned_slides,
            },
            {
                "id": "c2", "name": "02-克隆布局Beta", "rel": "A113/c2.pptx",
                "color_family": "cobalt_light", "polarity": "light", "size_pt": [960.0, 540.0],
                "deck_cool_score": 85.0, "cover_editable": True, "total_charts": 0, "total_tables": 0,
                "slides": cloned_slides,
            },
            {
                "id": "c3", "name": "03-克隆布局Gamma", "rel": "A113/c3.pptx",
                "color_family": "cobalt_light", "polarity": "light", "size_pt": [960.0, 540.0],
                "deck_cool_score": 85.0, "cover_editable": True, "total_charts": 0, "total_tables": 0,
                "slides": cloned_slides,
            },
            {
                "id": "u1", "name": "04-SaaS结构化表格模板", "rel": "A113/u1.pptx",
                "color_family": "cobalt_light", "polarity": "light", "size_pt": [960.0, 540.0],
                "deck_cool_score": 78.0, "cover_editable": True, "total_charts": 2, "total_tables": 1,
                "slides": distinct_slides,
            },
        ]
    }
    plan = plan_flagship_deck(
        "Dify 开发者工作流软件",
        style="cobalt_light",
        scenes=["cover", "pain_points", "closing"],
        bank=bank,
    )
    assert plan["anchor_deck"]["name"] == "04-SaaS结构化表格模板"


def test_cool_bank_donor_prefers_relation_compatible_and_avoids_backdrop_photos() -> None:
    anchor = {
        "id": "anc",
        "name": "01-干净SaaS主模板",
        "rel": "A113/anc.pptx",
        "color_family": "cobalt_light",
        "polarity": "light",
        "size_pt": [960.0, 540.0],
        "deck_cool_score": 82.0,
        "cover_editable": True,
        "total_charts": 0,
        "total_tables": 0,
        "slides": [
            _make_slide(1, "cover", cool=86.0, n_t=4),
            _make_slide(2, "closing", cool=84.0, n_t=2),
        ],
    }
    bad_donor = {
        "id": "bad_d",
        "name": "02-全图背景供体",
        "rel": "A113/bad_d.pptx",
        "color_family": "cobalt_light",
        "polarity": "light",
        "size_pt": [960.0, 540.0],
        "deck_cool_score": 84.0,
        "cover_editable": True,
        "total_charts": 1,
        "total_tables": 0,
        "slides": [
            _make_slide(1, "cover", cool=80.0, n_t=3),
            _make_slide(2, "market_charts", cool=88.0, hdr="大图背景页", n_t=4, pic=8, vec=8, charts=1, ph_ratio=0.72, has_backdrop_photo=True),
        ],
    }
    good_donor = {
        "id": "good_d",
        "name": "03-结构化图表供体",
        "rel": "A113/good_d.pptx",
        "color_family": "cobalt_light",
        "polarity": "light",
        "size_pt": [960.0, 540.0],
        "deck_cool_score": 80.0,
        "cover_editable": True,
        "total_charts": 1,
        "total_tables": 0,
        "slides": [
            _make_slide(1, "cover", cool=80.0, n_t=3),
            _make_slide(2, "market_charts", cool=84.0, hdr="市场规模与增速对比", n_t=8, pic=0, vec=24, charts=1, ph_ratio=0.0),
        ],
    }
    bank = {"decks": [anchor, bad_donor, good_donor]}
    plan = plan_flagship_deck(
        "Dify AI 工作流平台",
        anchor_query="干净SaaS主模板",
        scenes=["cover", "market_charts", "closing"],
        mode="hybrid",
        bank=bank,
    )
    market_slide = next(s for s in plan["slides"] if s["target_scene"] == "market_charts")
    assert market_slide["source_role"] == "donor"
    assert market_slide["deck_name"] == "03-结构化图表供体"
    assert market_slide["content_relation"] == "quantitative_chart"


def test_scientific_bank_no_sha256_and_mmr_avoids_58_slide_clones() -> None:
    # Unrelated generic topics must NOT scatter across random styles via SHA-256 title hash
    generic_styles = {infer_scientific_style(f"通用学术课题编号 {i}", "auto") for i in range(16)}
    assert generic_styles == {"nsfc_navy"}

    # Explicit hints and domain genres must resolve deterministically
    assert infer_scientific_style("通用课题", style_hint="academic_purple") == "academic_purple"
    assert infer_scientific_style("NatureLM 科学基座大模型", style_hint="auto") == "slate_minimal"
    assert infer_scientific_style("AlphaFold3 蛋白质结构预测", style_hint="auto") == "teal_lab"
    assert infer_scientific_style("全固态锂电池界面研究", style_hint="auto") == "warm_academic"

    # Core templates must cover diverse scientific families, not only blue
    core_families = {_classify_color_family(Path(rel).name, None) for rel in _SCI_CORE_TEMPLATES}
    assert len(core_families) >= 5

    bank = _synthetic_scientific_bank()
    p_af3 = plan_scientific_deck("AlphaFold3 蛋白质结构预测", palette="auto", bank=bank)
    p_nlm = plan_scientific_deck("NatureLM 科学基座大模型", palette="auto", bank=bank)

    assert p_af3["resolved_style"] == "teal_lab"
    assert p_nlm["resolved_style"] == "slate_minimal"
    assert p_af3["design_world"] == "academic_editorial"
    assert p_nlm["design_world"] == "academic_editorial"
    assert p_af3["preserve_native_palette"] is True
    assert p_nlm["preserve_native_palette"] is True
    assert p_af3["anchor_deck"]["name"] == "生科蛋白结构研究汇报（青绿）"
    assert p_nlm["anchor_deck"]["name"] == "【高级灰】极简科研文献汇报"
    assert "design_dna" in p_af3 and "design_dna" in p_nlm


def test_extract_deck_design_dna_on_real_pptx_and_relations(tmp_path: Path) -> None:
    # 1. Dark cyber PPTX
    dark_pptx = tmp_path / "dark_cyber.pptx"
    prs_d = Presentation()
    prs_d.slide_width = Inches(13.333)
    prs_d.slide_height = Inches(7.5)
    for idx in range(3):
        sl = prs_d.slides.add_slide(prs_d.slide_layouts[6])
        fill = sl.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(0x06, 0x12, 0x29)
        tb = sl.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(8.0), Inches(1.0))
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = "高压电缆巡检机器人" if idx == 0 else f"技术模块 {idx}"
        r.font.size = Pt(28)
        r.font.color.rgb = RGBColor(0xF1, 0xF5, 0xF9)
    prs_d.save(dark_pptx)

    dark_dna = extract_deck_design_dna(dark_pptx)
    assert dark_dna["surface_polarity"] == "dark"
    assert dark_dna["design_world"] == "cyber_3d"
    assert 0.0 <= dark_dna["domain_photo_risk"] <= 1.0
    assert 0.0 <= dark_dna["color_harmony_maturity"] <= 1.0
    assert dark_dna["layout_signature"]

    cable_prof = infer_project_design_profile("高压电缆巡检机器人")
    dify_prof = infer_project_design_profile("Dify Agent 工作流")
    assert dark_dna.native_palette_fit(dify_prof)[0] is False
    assert native_palette_fit(dark_dna, cable_prof)[0] is False or native_palette_fit(dark_dna, cable_prof)[1].startswith(("exact", "compatible"))

    # 2. Light clean SaaS PPTX
    light_pptx = tmp_path / "clean_saas.pptx"
    prs_l = Presentation()
    prs_l.slide_width = Inches(13.333)
    prs_l.slide_height = Inches(7.5)
    for idx in range(3):
        sl = prs_l.slides.add_slide(prs_l.slide_layouts[6])
        fill = sl.background.fill
        fill.solid()
        fill.fore_color.rgb = RGBColor(0xF8, 0xFA, 0xFC)
        tb = sl.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(8.0), Inches(1.0))
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = "Dify SaaS 工作流" if idx == 0 else f"能力模块 {idx}"
        r.font.size = Pt(28)
        r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
    prs_l.save(light_pptx)

    light_dna = extract_deck_design_dna(light_pptx)
    assert light_dna["surface_polarity"] == "light"
    assert light_dna["design_world"] in ("clean_saas", "academic_editorial")
    fits_saas, reason_saas = light_dna.native_palette_fit(dify_prof)
    assert fits_saas is True, reason_saas
    assert light_dna.native_palette_fit(cable_prof)[0] is False

    # 3. Color harmony maturity penalizes garish neon rainbow vs restrained cohesive palette
    refined_dna = extract_deck_design_dna({
        "color_family": "cobalt_light",
        "polarity": "light",
        "accents": ["1D4ED8", "0EA5E9", "64748B"],
        "slides": [_make_slide(1, "cover")],
    })
    garish_dna = extract_deck_design_dna({
        "color_family": "neon_blue",
        "polarity": "light",
        "accents": ["F4F6F8", "FF00FF", "00FF00", "FFFF00", "FF0000"],
        "slides": [_make_slide(1, "cover")],
    })
    assert refined_dna["color_harmony_maturity"] > garish_dna["color_harmony_maturity"]

    # 4. Slide content relation classification covers all 9 canonical relations
    samples = [
        _make_slide(1, "cover", hdr="主视觉"),
        _make_slide(10, "closing", hdr="感谢聆听"),
        _make_slide(5, "market_charts", hdr="市场规模趋势", charts=1),
        _make_slide(6, "comparison_table", hdr="竞品矩阵对比", tables=1),
        _make_slide(8, "timeline_roadmap", hdr="发展历程与规划"),
        _make_slide(4, "process_workflow", hdr="端到端闭环工艺流程"),
        _make_slide(7, "case_impact", hdr="硬件产品应用案例", pic=4, n_t=8),
        _make_slide(3, "pain_points", hdr="行业痛点与解决对策", n_t=10),
        _make_slide(2, "toc", hdr="汇报目录", n_t=8),
    ]
    observed = {infer_slide_content_relation(s) for s in samples}
    assert observed == set(CANONICAL_SLIDE_RELATIONS)


def test_no_literal_middle_dots_in_owned_files() -> None:
    root = Path(__file__).resolve().parents[1]
    targets = [
        root / "src" / "openppt" / "design_dna.py",
        root / "src" / "openppt" / "scene_bank" / "cool_bank.py",
        root / "src" / "openppt" / "scene_bank" / "scientific_bank.py",
        Path(__file__).resolve(),
    ]
    for path in targets:
        text = path.read_text(encoding="utf-8")
        assert "\u00b7" not in text, f"Literal U+00B7 found in {path}"
        assert "\u30fb" not in text, f"Literal U+30FB found in {path}"

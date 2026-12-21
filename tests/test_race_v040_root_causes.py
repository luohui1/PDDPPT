"""Regression tests for the v0.4.0 20-case audit root causes and the Eva seed palette.

Covers: single-template default planning, cross-slide sync groups bound by position, structure-checked TOC /
chapter dividers, the unified scorer redlines, and the Eva palette generator + PPTX application.
"""
from __future__ import annotations

import io
from pathlib import Path
import re
import zipfile

import numpy as np
import pytest

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

from openppt.critic.quality_scorer import _invisible_text_hits, score_presentation
from openppt.critic.auditor import _divider_chapter_number
from openppt.palette_design import (
    CURATED,
    SCHEME_VARIANTS,
    PaletteMapper,
    _recolor_media,
    analyze_template_colors,
    apply_designer_palette,
    generate_scheme,
    resolve_designer_palette,
    suggest_palettes,
)
from openppt.palette_gen import SEMANTIC_GROUPS, SHADE_STEPS, contrast_report, generate_eva_palette
from openppt.palettes import get_palette, hex_to_oklch, wcag_contrast
from openppt.rewriter.slot_contract import build_sync_groups
from openppt.scene_bank.scene_validator import (
    divider_structure_ok,
    effective_slide_scene,
    is_divider_continuation,
    slide_meta_satisfies_scene,
    toc_structure_ok,
    verify_contract_scene_structures,
)
from openppt.scene_bank.scientific_bank import plan_scientific_deck


# --------------------------------------------------------------------------------------------------
# 1. Single-template planning
# --------------------------------------------------------------------------------------------------

def _sci_deck(name: str, slides: list[dict]) -> dict:
    return {
        "id": f"sci/{name}.pptx",
        "name": name,
        "rel": f"sci/{name}.pptx",
        "path": f"sci/{name}.pptx",
        "mb": 3.0,
        "size_pt": [960.0, 540.0],
        "n_slides": len(slides),
        "color_family": "teal_lab",
        "deck_cool_score": 90.0,
        "cover_editable": True,
        "total_charts": 0,
        "total_tables": 0,
        "unique_scenes": 4,
        "slides": slides,
    }


def _s(p: int, scene: str, **kw) -> dict:
    base = {"p": p, "scene": scene, "cool_score": 80.0, "hdr": kw.pop("hdr", scene), "n_t": 8, "u_sum": 40,
            "charts": 0, "tables": 0, "pics": 0}
    base.update(kw)
    return base


def test_default_plan_uses_one_template_and_reports_scene_gaps():
    anchor = _sci_deck("锚点模板", [
        _s(1, "cover", n_t=3),
        _s(2, "pain_points"),
        _s(3, "tech_architecture"),
        _s(4, "closing", hdr="感谢聆听", n_t=2),
    ])
    donor = _sci_deck("供体模板", [
        _s(1, "cover", n_t=3),
        _s(2, "toc", hdr="目录", n_t=9),
        _s(3, "section_divider", hdr="01 研究背景", n_t=3, u_sum=20),
        _s(4, "experimental_results", charts=2),
    ])
    plan = plan_scientific_deck(
        "测试课题",
        palette="teal_lab",
        anchor_query="锚点模板",
        scenes=["cover", "toc", "pain_points", "section_divider", "tech_architecture", "experimental_results", "closing"],
        bank={"decks": [anchor, donor]},
        record_usage=False,
    )
    # Content pages never leave the anchor. Since v0.6.1 a missing TOC is filled with a real TOC page of a same-family
    # template even at max_donors=0 (never a content page dressed up as one); a missing divider is left out.
    content = [s for s in plan["slides"] if s["target_scene"] not in ("toc", "section_divider", "closing")]
    assert {s["deck_name"] for s in content} == {"锚点模板"}
    borrowed = [s for s in plan["slides"] if s["deck_name"] != "锚点模板"]
    assert all(s["target_scene"] == "toc" and s["source_role"] == "donor" for s in borrowed)
    assert all(s["orig_p"] == 2 for s in borrowed)  # the donor's real TOC, not its divider / results page
    policy = plan["assembly_policy"]
    assert policy["anchor_only"] is True and set(policy["donor_decks"]) <= {"供体模板"}
    gap_scenes = {g["scene"] for g in policy["scene_gaps"]}
    assert "section_divider" in gap_scenes  # never faked from a content page
    assert not any(s["target_scene"] == "section_divider" for s in plan["slides"])
    if not borrowed:
        assert "toc" in gap_scenes
    assert [s["out_slide"] for s in plan["slides"]] == list(range(1, len(plan["slides"]) + 1))


# --------------------------------------------------------------------------------------------------
# 2. Sync groups: only position-consistent navigation chrome is bound
# --------------------------------------------------------------------------------------------------

def _slot(sid: str, text: str, box: list[float], role: str = "body", pt: float = 12.0) -> dict:
    return {"slot_id": sid, "text": text, "box_pt": box, "role_hint": role, "max_pt": pt}


def test_sync_groups_bind_nav_tabs_not_repeated_titles():
    tabs = ["研究背景", "研究方法", "研究结果"]
    slides = []
    occ: dict[str, list[dict]] = {}

    def _add(s_no: int, slot: dict) -> None:
        nk = slot["text"]
        occ.setdefault(nk, []).append({"slide": s_no, "slot_id": slot["slot_id"], "text": slot["text"], "orig_u": 4, "budget_u": 4})

    for s_no in (2, 3, 4):
        slots = []
        for i, t in enumerate(tabs):
            sl = _slot(f"s{s_no}_tab{i}", t, [600.0 + i * 110, 10.0, 100.0, 24.0], pt=11.0)
            slots.append(sl)
            _add(s_no, sl)
        # same heading text on two pages but at different positions: a page title, not navigation
        title = _slot(f"s{s_no}_title", "核心结论", [40.0, 40.0 + s_no * 60, 300.0, 40.0], role="title", pt=28.0)
        slots.append(title)
        _add(s_no, title)
        slots.append(_slot(f"s{s_no}_body", f"正文{s_no}", [40.0, 300.0, 500.0, 80.0]))
        slides.append({"slide": s_no, "slots": slots})
    groups = build_sync_groups(slides, occ)
    texts = sorted(g["sample_text"] for g in groups)
    assert texts == sorted(tabs)
    assert all(len(g["slide_span"]) == 3 for g in groups)
    assert [g["order_index"] for g in groups] == [1, 2, 3]


# --------------------------------------------------------------------------------------------------
# 3. TOC / divider structure gates
# --------------------------------------------------------------------------------------------------

def test_divider_and_toc_labels_are_checked_against_structure():
    budget_table = _s(16, "section_divider", hdr="04 经费预算", n_t=2, u_sum=12, tables=1)
    assert not divider_structure_ok(budget_table)
    assert effective_slide_scene(budget_table) == "general_layout"
    assert not slide_meta_satisfies_scene(budget_table, "section_divider", mode="scientific")

    numbered_content = _s(22, "toc", hdr="2.3.2 研究内容：多模态筛选", n_t=15, u_sum=152, pics=2)
    assert not toc_structure_ok(numbered_content)
    assert effective_slide_scene(numbered_content) == "general_layout"

    toc_repeat = _s(8, "toc", hdr="项目背景与研究内容", n_t=11, u_sum=63, pics=3)
    assert not slide_meta_satisfies_scene(toc_repeat, "toc", mode="scientific")
    assert effective_slide_scene(toc_repeat) == "toc"  # never becomes a content page either
    assert not slide_meta_satisfies_scene(toc_repeat, "pain_points", mode="scientific")

    real_toc = _s(2, "toc", hdr="目录 CONTENTS", n_t=9, u_sum=30)
    assert slide_meta_satisfies_scene(real_toc, "toc", mode="scientific")
    assert not slide_meta_satisfies_scene(real_toc, "section_divider", mode="scientific")

    numbered_divider = _s(9, "section_divider", hdr="第二部分 方法阐述", n_t=3, u_sum=40)
    assert slide_meta_satisfies_scene(numbered_divider, "section_divider", mode="flagship_3d")
    # v0.6.1 text budget: a divider carrying ~95 units of text reads as a content page and is not used as a divider.
    assert not slide_meta_satisfies_scene({**numbered_divider, "u_sum": 95}, "section_divider", mode="flagship_3d")
    paragraph_page = _s(9, "section_divider", hdr="产品介绍", n_t=4, u_sum=201)
    assert not slide_meta_satisfies_scene(paragraph_page, "section_divider", mode="flagship_3d")

    deck = {"slides": [
        _s(13, "section_divider", hdr="03 项目成果展示", n_t=2, u_sum=16),
        _s(14, "section_divider", hdr="03 项目成果展示", n_t=4, u_sum=60),
    ]}
    assert not is_divider_continuation(deck["slides"][0], deck)
    assert is_divider_continuation(deck["slides"][1], deck)


def test_post_assembly_check_flags_fake_divider_and_gantt_comparison():
    slots = [{"slot_id": f"s{i}", "text": "预算明细" * 3, "box_pt": [40.0, 40.0 + i * 30, 300.0, 24.0]} for i in range(10)]
    contract = {
        "slide_size_pt": [960.0, 540.0],
        "slide_scenes": [
            {"slide": 1, "target_scene": "cover"},
            {"slide": 2, "target_scene": "section_divider"},
            {"slide": 3, "target_scene": "comparison_table"},
            {"slide": 4, "target_scene": "closing"},
        ],
        "slides": [
            {"slide": 1, "slots": slots[:2]},
            {"slide": 2, "slots": slots, "tables": [{"rows": 6, "cols": 4}]},
            {"slide": 3, "slots": slots[:4], "tables": [{"rows": 5, "cols": 16}]},
            {"slide": 4, "slots": slots[:2]},
        ],
    }
    reasons = {(i["slide"], i["reason"]) for i in verify_contract_scene_structures(contract)}
    assert (2, "fake_section_divider") in reasons
    assert (3, "gantt_or_invalid_cols_in_comparison_table") in reasons  # v0.6.1 name (was schedule_grid_in_comparison_scene)


# --------------------------------------------------------------------------------------------------
# 4. Scorer: invisible text needs render proof; template mixing is a redline unless opted in
# --------------------------------------------------------------------------------------------------

def test_invisible_text_requires_rendered_confirmation(tmp_path: Path):
    blank = Image.new("RGB", (960, 540), (255, 255, 255))
    blank.save(tmp_path / "slide_002.png")
    busy = Image.new("RGB", (960, 540), (255, 255, 255))
    for x in range(100, 400):
        for y in range(50, 90, 3):
            busy.putpixel((x, y), (20, 20, 20))
    busy.save(tmp_path / "slide_003.png")
    audit = {"contrast_issues": [
        {"slide": 2, "ratio": 1.05, "pt": 24.0, "text": "白字标题", "box_pt": [90.0, 40.0, 320.0, 60.0]},
        {"slide": 3, "ratio": 1.10, "pt": 24.0, "text": "其实可读", "box_pt": [90.0, 40.0, 320.0, 60.0]},
        {"slide": 4, "ratio": 1.10, "pt": 24.0, "text": "无渲染", "box_pt": [90.0, 40.0, 320.0, 60.0]},
    ]}
    hits, suspects = _invisible_text_hits(audit, [], render_dir=tmp_path, slide_pt=(960.0, 540.0))
    assert set(hits) == {2}
    assert [s["slide"] for s in suspects] == [4]


def _tiny_deck(path: Path, colors: list[str]) -> Path:
    prs = Presentation()
    for col in colors:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        box = slide.shapes.add_shape(1, Pt(40), Pt(40), Pt(300), Pt(120))
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor.from_string(col)
        tb = slide.shapes.add_textbox(Pt(40), Pt(200), Pt(400), Pt(40))
        run = tb.text_frame.paragraphs[0].add_run()
        run.text = "正文内容"
        run.font.color.rgb = RGBColor.from_string("222222")
    prs.save(str(path))
    return path


def test_mixing_templates_caps_score_only_without_opt_in(tmp_path: Path):
    deck = _tiny_deck(tmp_path / "mix.pptx", ["1D4ED8", "1D4ED8", "1D4ED8"])
    scenes = [
        {"slide": 1, "target_scene": "cover", "deck_name": "A"},
        {"slide": 2, "target_scene": "pain_points", "deck_name": "B"},
        {"slide": 3, "target_scene": "closing", "deck_name": "A"},
    ]
    legacy = score_presentation(deck, contract={"slide_scenes": scenes})
    assert any("混拼" in c["reason"] for c in legacy["triggered_caps"])
    opted = score_presentation(deck, contract={"slide_scenes": scenes, "assembly_policy": {"max_donors": 1}})
    assert not any("混拼" in c["reason"] for c in opted["triggered_caps"])
    assert any(it["code"] == "mixed_template_decks" for it in opted["dimensions"]["scene_structure"]["items"])
    assert legacy["evidence"]["package_checks_added"]  # standalone path ran the same package checks as rewrite
    # A real TOC borrowed by the planner (v0.6.1 policy, even at --max-donors 0) is no free mix: no redline cap.
    skeleton = [
        {"slide": 1, "target_scene": "cover", "deck_name": "A"},
        {"slide": 2, "target_scene": "toc", "deck_name": "B"},
        {"slide": 3, "target_scene": "closing", "deck_name": "A"},
    ]
    borrowed = score_presentation(
        deck, contract={"slide_scenes": skeleton, "assembly_policy": {"max_donors": 0}, "anchor_deck": {"name": "A"}}
    )
    assert not any("混拼" in c["reason"] for c in borrowed["triggered_caps"])


# --------------------------------------------------------------------------------------------------
# 5. Eva seed palette
# --------------------------------------------------------------------------------------------------

def test_eva_palette_shapes_and_contrast():
    for seed in ("3366FF", "0F3D7A", "10B981", "991B1B", "D4AF37", "7C3AED"):
        eva = generate_eva_palette(seed)
        assert set(eva.groups) == set(SEMANTIC_GROUPS) | {"basic"}
        for g, shades in eva.groups.items():
            ls = [hex_to_oklch(shades[st])[0] for st in SHADE_STEPS]
            assert all(a > b for a, b in zip(ls, ls[1:])), (seed, g, ls)  # 100 light -> 900 dark
        assert eva.groups["primary"][eva.seed_step] == seed
        hues = [eva.hues[g] for g in SEMANTIC_GROUPS]
        for i, a in enumerate(hues):
            for b in hues[i + 1:]:
                assert abs(((a - b + 180) % 360) - 180) >= 20.0, (seed, hues)
        for mode in ("scientific", "flagship_3d"):
            assert contrast_report(eva, mode)["all_ok"], (seed, mode)
    pal = get_palette("eva:#3366FF", mode="flagship_3d")
    assert pal.primary == "3366FF" and pal.is_dark_stage


def test_grey_seed_is_rejected():
    with pytest.raises(ValueError):
        generate_eva_palette("808080")
    with pytest.raises(ValueError):
        generate_scheme("#000000")


# --------------------------------------------------------------------------------------------------
# 6. Designer palettes: curated library, seed schemes, relationship-preserving re-colour
# --------------------------------------------------------------------------------------------------

def _hue_gap(a: float, b: float) -> float:
    return abs(((a - b + 180.0) % 360.0) - 180.0)


def test_curated_library_and_seed_schemes():
    assert len(CURATED) >= 30
    for p in CURATED.values():
        for hx in (p.primary, p.secondary, p.tertiary, p.accent, p.ink, p.paper):
            assert re.fullmatch(r"[0-9A-F]{6}", hx), (p.key, hx)
        assert hex_to_oklch(p.ink)[0] < 0.25 and hex_to_oklch(p.paper)[0] > 0.93
    schemes = {v: generate_scheme("#00877A", v) for v in SCHEME_VARIANTS}
    assert schemes["fidelity"].primary == "00877A" and schemes["fidelity"].keep_accent
    assert len({(p.secondary, p.tertiary, p.accent) for p in schemes.values()}) == len(SCHEME_VARIANTS)
    assert resolve_designer_palette("青花瓷").key == "qinghua"
    assert resolve_designer_palette("seed_00877a_tonal") == schemes["tonal"]  # lower-cased style names resolve
    picks = suggest_palettes(topic="高原电网巡检机器人", stage="dark", n=4)
    prim = [hex_to_oklch(p.primary) for p in picks if hex_to_oklch(p.primary)[1] >= 0.06]
    assert all(_hue_gap(a[2], b[2]) >= 40 for i, a in enumerate(prim) for b in prim[i + 1:])
    for name in ("designer:qinghua@light", "designer:seed-00877A-vibrant@dark"):
        mode = "flagship_3d" if name.endswith("@dark") else "scientific"
        tok = get_palette(name, mode=mode)
        assert wcag_contrast(tok.text_main, tok.stage_bg) >= 7.0
        assert wcag_contrast(tok.primary, tok.stage_bg) >= 3.0


def _theme_deck(path: Path) -> Path:
    from pptx.enum.dml import MSO_THEME_COLOR

    prs = Presentation()
    for _ in range(3):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        for k in range(3):
            shp = slide.shapes.add_shape(1, Pt(40 + k * 200), Pt(40), Pt(160), Pt(80))
            shp.fill.solid()
            shp.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1
        gold = slide.shapes.add_shape(1, Pt(40), Pt(160), Pt(160), Pt(40))
        gold.fill.solid()
        gold.fill.fore_color.rgb = RGBColor.from_string("F2B134")
        tb = slide.shapes.add_textbox(Pt(40), Pt(240), Pt(400), Pt(40))
        for txt, col in (("重点", "C00000"), ("正文", "222222")) * 3:
            run = tb.text_frame.paragraphs[0].add_run()
            run.text = txt
            run.font.color.rgb = RGBColor.from_string(col)
    prs.save(str(path))
    return path


def test_theme_brand_wins_over_red_text_and_relationships_survive(tmp_path: Path):
    src = _theme_deck(tmp_path / "theme.pptx")
    with zipfile.ZipFile(src) as z:
        parts = {n: z.read(n).decode("utf-8") for n in z.namelist() if n.endswith(".xml") and n.startswith("ppt/")}
    an = analyze_template_colors(parts)
    roles = {c["role"]: c for c in an["clusters"]}
    acc1_h = hex_to_oklch(an["theme"]["accent1"].lstrip("#"))[2]
    assert _hue_gap(roles["primary"]["h"], acc1_h) < 15  # schemeClr accent1 references make it the brand
    assert roles.get("keep") is not None  # the red emphasis text keeps its colour

    out = tmp_path / "forest.pptx"
    pal = CURATED["forest_gold"]
    stats = apply_designer_palette(src, out, pal)
    assert stats["theme_parts"] >= 1 and stats["colors_mapped"] > 0
    with zipfile.ZipFile(out) as z:
        theme = z.read("ppt/theme/theme1.xml").decode()
        slide_xml = z.read("ppt/slides/slide1.xml").decode()
    new_acc1 = re.search(r'<a:accent1>\s*<a:srgbClr val="([0-9A-F]{6})"', theme).group(1)
    assert _hue_gap(hex_to_oklch(new_acc1)[2], hex_to_oklch(pal.primary)[2]) < 20
    assert 'val="C00000"' in slide_xml and 'val="222222"' in slide_xml
    gold_new = [hx for hx in re.findall(r'srgbClr val="([0-9A-F]{6})"', slide_xml) if hx not in ("C00000", "222222")]
    assert gold_new and all(_hue_gap(hex_to_oklch(h)[2], hex_to_oklch(pal.accent)[2]) < 25 for h in gold_new)


def test_media_recolour_keeps_photos_and_maps_glows():
    an = {"clusters": [{"h": 250.0, "l": 0.55, "c": 0.15, "share": 1.0, "role": "primary"}]}
    mapper = PaletteMapper(an, CURATED["forest_gold"])
    yy, xx = np.mgrid[0:300, 0:400]
    glow = np.zeros((300, 400, 3), np.uint8)
    glow[..., 2] = (120 + 120 * np.exp(-((xx - 200) ** 2 + (yy - 150) ** 2) / 8000.0)).astype(np.uint8)
    glow[..., 1] = (40 * np.exp(-((xx - 200) ** 2 + (yy - 150) ** 2) / 8000.0)).astype(np.uint8)
    rng = np.random.RandomState(1)
    photo = np.clip(glow.astype(int) + rng.randint(-70, 70, glow.shape), 0, 255).astype(np.uint8)

    def _png(arr: np.ndarray) -> bytes:
        buf = io.BytesIO()
        Image.fromarray(arr).save(buf, "PNG")
        return buf.getvalue()

    assert _recolor_media("ppt/media/glow.png", _png(glow), mapper, force=False) is not None
    assert _recolor_media("ppt/media/photo.png", _png(photo), mapper, force=False) is None


def test_dark_stage_falls_to_ink_not_muddy_brand():
    an = {"clusters": [{"h": 250.0, "l": 0.54, "c": 0.157, "share": 1.0, "role": "primary"}]}
    m = PaletteMapper(an, CURATED["mojin"])
    L, C, _h = hex_to_oklch(m.map_hex("0B1E5B"))  # deep navy stage
    assert C < 0.03 and L < 0.35


# --------------------------------------------------------------------------------------------------
# 7. Review fixes: side / top navigation, TOC-style divider numbers, structure redline basis
# --------------------------------------------------------------------------------------------------

def test_side_nav_column_syncs_even_when_a_page_title_repeats_a_tab():
    tabs = ["基本信息", "研究背景", "研究思路", "研究结果"]
    slides, occ = [], {}
    for s_no in (2, 3, 4, 5):
        slots = []
        for i, t in enumerate(tabs):
            slots.append(_slot(f"s{s_no}_nav{i}", t, [15.0, 180.0 + i * 50, 132.0, 32.0], role="card_title", pt=20.0))
        if s_no == 3:  # this page's title repeats a tab name in the content area
            slots.append(_slot("s3_title", "研究背景", [190.0, 100.0, 300.0, 36.0], role="card_title", pt=20.0))
        slots.append(_slot(f"s{s_no}_ph", "这里输入你要探究的研究指标关系", [772.0, 172.0, 153.0, 42.0], role="card_title", pt=16.0))
        for b in range(3):  # each page has its own body, so the pages are not copies of one page
            slots.append(_slot(f"s{s_no}_body{b}", f"第{s_no}页正文{b}", [200.0 + b * 150, 300.0, 140.0, 60.0]))
        slides.append({"slide": s_no, "slots": slots})
        for sl in slots:
            occ.setdefault(sl["text"], []).append({"slide": s_no, "slot_id": sl["slot_id"], "text": sl["text"], "orig_u": 4, "budget_u": 4})
    groups = build_sync_groups(slides, occ, (960.0, 540.0))
    assert sorted(g["sample_text"] for g in groups) == sorted(tabs)
    bg = next(g for g in groups if g["sample_text"] == "研究背景")
    assert "s3_title" not in {o["slot_id"] for o in bg["occurrences"]}


def test_toc_style_divider_number_is_ambiguous():
    same = [(0, None, (100.0, 100.0 + i * 60, 300.0, 40.0), f"0{i + 1} 章节{i + 1}") for i in range(4)]
    assert _divider_chapter_number(same, 540.0) is None
    big = [(0, None, (100.0, 100.0, 300.0, 120.0), "03"), (0, None, (100.0, 260.0, 200.0, 30.0), "研究方法")]
    assert _divider_chapter_number(big, 540.0)[0] == 3


def test_text_volume_fake_divider_only_warns(tmp_path: Path):
    deck = _tiny_deck(tmp_path / "d.pptx", ["1D4ED8", "1D4ED8", "1D4ED8"])
    long_slots = [{"slot_id": f"s{i}", "text": "占位正文" * 10, "box_pt": [40.0, 40.0 + i * 30, 300.0, 24.0]} for i in range(5)]
    base = {
        "slide_size_pt": [960.0, 540.0],
        "slide_scenes": [{"slide": 1, "target_scene": "cover"}, {"slide": 2, "target_scene": "section_divider"},
                         {"slide": 3, "target_scene": "closing"}],
    }
    text_fake = {**base, "slides": [{"slide": 1, "slots": long_slots[:1]}, {"slide": 2, "slots": long_slots}, {"slide": 3, "slots": long_slots[:1]}]}
    res = score_presentation(deck, contract=text_fake)
    assert not any("假过渡页" in c["reason"] for c in res["triggered_caps"])
    table_fake = {**base, "slides": [{"slide": 1, "slots": long_slots[:1]},
                                     {"slide": 2, "slots": long_slots[:2], "tables": [{"rows": 4, "cols": 4}]},
                                     {"slide": 3, "slots": long_slots[:1]}]}
    res = score_presentation(deck, contract=table_fake)
    assert any("假过渡页" in c["reason"] for c in res["triggered_caps"])
    assert res["evidence"]["mode"] == "flagship_3d"


def test_highlight_toc_divider_is_not_a_continuation_of_the_toc():
    deck = {"slides": [
        {"p": 1, "scene": "cover", "hdr": "封面", "n_t": 3, "u_sum": 20},
        {"p": 2, "scene": "toc", "hdr": "目录", "n_t": 5, "u_sum": 40},
        {"p": 5, "scene": "section_divider", "sub_role": "chapter_highlight_divider", "hdr": "目录", "n_t": 5, "u_sum": 40},
        {"p": 6, "scene": "section_divider", "hdr": "第一部分", "n_t": 2, "u_sum": 12},
        {"p": 7, "scene": "section_divider", "hdr": "第一部分", "n_t": 3, "u_sum": 30},
    ]}
    from openppt.scene_bank.scene_validator import is_divider_continuation

    assert not is_divider_continuation(deck["slides"][2], deck)
    assert is_divider_continuation(deck["slides"][4], deck)


def test_logo_media_protected_and_odd_media_do_not_crash(tmp_path: Path):
    from openppt.palette_design import _protected_logo_media

    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for k, box in enumerate(((Pt(650), Pt(10), Pt(60), Pt(40)), (Pt(0), Pt(0), Pt(720), Pt(540)))):
        buf = io.BytesIO()  # distinct pixels, otherwise python-pptx stores one shared media part
        Image.new("RGB", (200, 120), (30, 80 + k, 200)).save(buf, "PNG")
        buf.seek(0)
        slide.shapes.add_picture(buf, *box)
    p = tmp_path / "logo.pptx"
    prs.save(str(p))
    with zipfile.ZipFile(p) as z:
        files = {n: z.read(n) for n in z.namelist()}
    prot = _protected_logo_media(files)
    assert len([n for n in files if n.startswith("ppt/media/")]) == 2
    assert len(prot) == 1  # the corner logo; the full-canvas backdrop stays re-colourable

    an = {"clusters": [{"h": 260.0, "l": 0.5, "c": 0.15, "share": 1.0, "role": "primary"}]}
    mapper = PaletteMapper(an, CURATED["forest_gold"])
    rgba_png = io.BytesIO()
    Image.new("RGBA", (300, 300), (30, 80, 200, 128)).save(rgba_png, "PNG")
    out = _recolor_media("ppt/media/image9.jpg", rgba_png.getvalue(), mapper, force=True)
    assert out is None or Image.open(io.BytesIO(out)).mode == "RGBA"
    svg = b'<svg><defs><linearGradient id="c0ffee"/></defs><rect fill="url(#c0ffee)" stroke="#1E40AF"/></svg>'
    new_svg = _recolor_media("ppt/media/a.svg", svg, mapper, force=True).decode()
    assert 'id="c0ffee"' in new_svg and "url(#c0ffee)" in new_svg and "#1E40AF" not in new_svg


def test_chart_series_follow_palette_roles_and_tokens_stay_in_palette():
    from openppt.palette_design import _chart_colour_map, designer_tokens

    an = {"clusters": [{"h": 250.0, "l": 0.5, "c": 0.15, "share": 1.0, "role": "primary"}]}
    pal = CURATED["steel_orange"]
    mapper = PaletteMapper(an, pal)
    xml = "".join(f'<c:ser><a:srgbClr val="{hx}"/></c:ser>' for hx in ("2563EB", "FCD56E", "B68F1E", "F472B6"))
    cmap = _chart_colour_map(xml, mapper, ([], []))
    assert "2563EB" not in cmap  # the template's main hue follows the deck mapping
    acc_h = hex_to_oklch(pal.accent)[2]
    assert _hue_gap(hex_to_oklch(cmap["FCD56E"])[2], acc_h) < 12 and _hue_gap(hex_to_oklch(cmap["B68F1E"])[2], acc_h) < 12
    assert hex_to_oklch(cmap["FCD56E"])[0] > hex_to_oklch(cmap["B68F1E"])[0]  # light / dark stops keep their order
    assert _hue_gap(hex_to_oklch(cmap["F472B6"])[2], hex_to_oklch(pal.tertiary)[2]) < 12
    for key in ("tianqing", "zhuqing", "peach_fuzz", "qinghua"):
        for st in ("dark", "light"):
            series = designer_tokens(CURATED[key], st).chart_series
            assert not {"1D4ED8", "DC2626", "38BDF8", "34D399"} & set(series), (key, st, series)


def test_layered_twin_text_boxes_share_one_value(tmp_path: Path) -> None:
    from openppt.rewriter.slot_contract import build_spec_template, extract_slot_contract
    from openppt.rewriter.faithful_rewriter import rewrite_deck_in_place

    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    for txt in ("数字化产业链赋予农业全新生产力", "数字化产业链赋予农业全新生产力，"):
        tb = sl.shapes.add_textbox(Pt(48), Pt(265), Pt(612), Pt(36))
        tb.text_frame.text = txt
        tb.text_frame.paragraphs[0].runs[0].font.size = Pt(24)
    other = sl.shapes.add_textbox(Pt(48), Pt(360), Pt(300), Pt(30))
    other.text_frame.text = "另一段说明文字"
    src = tmp_path / "twin.pptx"
    prs.save(src)

    c = extract_slot_contract(src)
    twins = [g for g in c["sync_groups"] if g.get("kind") == "layered_twin"]
    assert len(twins) == 1 and len(twins[0]["occurrences"]) == 2
    gid = twins[0]["group_id"]
    st = build_spec_template(c)
    assert gid in st["sync_groups"] and "叠层" in st["sync_groups"][gid]
    twin_ids = {o["slot_id"] for o in twins[0]["occurrences"]}
    assert not twin_ids & set(st["slides"]["1"]["slots"])

    # A spec that fills the two copies differently still prints one text twice, not two overlapping lines.
    a_id, b_id = sorted(twin_ids)
    spec = {"contract": c, "slides": {"1": {"slots": {a_id: "新标题一", b_id: "完全不同的第二句"}}}}
    out = tmp_path / "out.pptx"
    rewrite_deck_in_place(src, spec, out)
    texts = [sh.text_frame.text for sh in Presentation(out).slides[0].shapes if sh.has_text_frame]
    assert texts.count("新标题一") == 2 and "完全不同的第二句" not in texts


def test_all_zero_chart_is_flagged_but_single_zero_is_data() -> None:
    from openppt.ir import validate_chart_data

    all_zero = {"categories": ["a", "b"], "series": [{"name": "s", "values": [0, 0]}]}
    assert any(i["reason"] == "all_zero_values" for i in validate_chart_data(all_zero, reject_all_zero=True))
    assert validate_chart_data(all_zero) == []  # engines charting a brief may legitimately plot all zeros
    assert validate_chart_data({"categories": ["a", "b"], "series": [{"name": "s", "values": [0, 5]}]}) == []


def test_delivery_status_respects_quality_gate(tmp_path: Path) -> None:
    from openppt.cli import compute_delivery_status

    base = {
        "audit": {"hard_issues": 0, "layout_warnings": []},
        "rendered_visual_qa": {"rendered_slides": 6, "flagged_slides": [], "visual_qa_warnings": []},
    }
    low = compute_delivery_status({**base, "quality_score": {"score": 6.6, "pass_gate": False, "gate_threshold": 8.0}}, render_dir=tmp_path)
    assert low["state"] == "below_quality_gate" and not low["deliverable"]
    assert any(r.startswith("quality_score:6.6") for r in low["blocking_reasons"])
    ok = compute_delivery_status({**base, "quality_score": {"score": 8.4, "pass_gate": True}}, render_dir=tmp_path)
    assert ok["state"] == "deliverable"


def test_dash_titled_content_page_is_not_a_divider_and_kicker_header_marks_continuation() -> None:
    from openppt.scene_bank.scene_validator import divider_structure_ok, is_divider_continuation, mark_divider_continuations

    product = {"p": 5, "scene": "section_divider", "hdr": "解决方案——产品展示（灯带、车载终端）", "n_t": 3, "u_sum": 57.0, "pic": 4}
    assert not divider_structure_ok(product)
    assert divider_structure_ok({"p": 5, "scene": "section_divider", "hdr": "PART 02 — 解决方案", "n_t": 2, "u_sum": 12.0, "pic": 1})

    # A sparse page under a numbered chapter header already used by a content page sits inside that chapter.
    bank = {"decks": [{"name": "d", "slides": [
        {"p": 10, "scene": "process_workflow", "hdr": "03 项目成果展示", "n_t": 9, "u_sum": 345, "pics": 7, "charts": 0, "tables": 0},
        {"p": 13, "scene": "section_divider", "hdr": "03 项目成果展示", "n_t": 2, "u_sum": 18, "pics": 2, "charts": 0, "tables": 0},
    ]}]}
    mark_divider_continuations(bank)
    assert bank["decks"][0]["slides"][1].get("divider_continuation") is True
    assert is_divider_continuation(bank["decks"][0]["slides"][1], bank["decks"][0])

    # A bare chapter number shared with a body page's biggest text does not make the real divider a continuation.
    deck = {"name": "e", "slides": [
        {"p": 6, "scene": "general_layout", "hdr": "04", "n_t": 9, "u_sum": 300, "pics": 3, "charts": 0, "tables": 0},
        {"p": 21, "scene": "section_divider", "hdr": "04", "n_t": 2, "u_sum": 9, "pics": 0, "charts": 0, "tables": 0},
    ]}
    assert not is_divider_continuation(deck["slides"][1], deck)
    assert not divider_structure_ok({"p": 5, "scene": "section_divider", "hdr": "解决方案——产品展示", "n_t": 2, "u_sum": 12.0})
    assert divider_structure_ok({"p": 5, "scene": "section_divider", "hdr": "01——项目背景", "n_t": 2, "u_sum": 12.0, "pic": 0})


def test_rendered_page_overrides_static_contrast_and_polarity_guesses(tmp_path: Path) -> None:
    from openppt.critic.quality_scorer import _rendered_text_contrast

    # A dark-brown label on a white rendered card is readable whatever the XML backdrop guess says.
    img = Image.new("RGB", (960, 540), "white")
    from PIL import ImageDraw

    ImageDraw.Draw(img).rectangle((40, 280, 200, 300), fill=(0x51, 0x28, 0x27))
    img.save(tmp_path / "slide_010.png")
    ratio = _rendered_text_contrast(tmp_path, 10, [30.0, 270.0, 200.0, 40.0], (960.0, 540.0))
    assert ratio is not None and ratio > 7.0
    # With the flagged run's own colour known, a white run in the same box stays flagged on the white card.
    assert _rendered_text_contrast(tmp_path, 10, [30.0, 270.0, 200.0, 40.0], (960.0, 540.0), "FFFFFF") < 1.2
    assert _rendered_text_contrast(tmp_path, 10, [30.0, 270.0, 200.0, 40.0], (960.0, 540.0), "512827") > 7.0
    assert _rendered_text_contrast(tmp_path, 3, [30.0, 270.0, 200.0, 40.0], (960.0, 540.0)) is None


def test_latin_font_normalised_when_east_asian_font_is_a_theme_token() -> None:
    from openppt.rewriter.faithful_rewriter import normalize_package_fonts

    xml = (
        '<p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>'
        '<p:sp><p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="3600">'
        '<a:latin typeface="Open Sans"/><a:ea typeface="+mn-ea"/></a:defRPr></a:lvl1pPr></a:lstStyle>'
        '<a:p><a:r><a:t>x</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>'
    )
    zmap = {"ppt/slides/slide1.xml": xml.encode("utf-8")}
    assert normalize_package_fonts(zmap, {}) == 1
    out = zmap["ppt/slides/slide1.xml"].decode("utf-8")
    assert "Open Sans" not in out and 'typeface="+mn-ea"' in out


def test_slot_style_dicts_in_paragraph_lists_and_spelled_out_keys(tmp_path: Path) -> None:
    from openppt.rewriter.faithful_rewriter import apply_slot_spec

    prs = Presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    tb = sl.shapes.add_textbox(Pt(40), Pt(40), Pt(400), Pt(80))
    tb.text_frame.text = "第一段"
    tb.text_frame.add_paragraph().text = "第二段"
    tb2 = sl.shapes.add_textbox(Pt(40), Pt(200), Pt(400), Pt(40))
    tb2.text_frame.text = "旧文字"

    assert apply_slot_spec(tb._element, [{"t": "城商行年度汇报", "col": "7C0017"}, {"t": "数字金融部", "col": "7C0017"}], {})
    assert apply_slot_spec(tb2._element, {"text": "新文字", "color": "#7C0017"}, {})
    texts = tb.text_frame.text + "|" + tb2.text_frame.text
    assert "{" not in texts and "城商行年度汇报" in texts and "新文字" in texts and "旧文字" not in texts
    from lxml import etree

    assert b"7C0017" in etree.tostring(tb._element) and b"7C0017" in etree.tostring(tb2._element)


def test_both_colour_flags_are_rejected() -> None:
    import argparse
    from openppt.cli import _designer_palette_from_args

    with pytest.raises(SystemExit):
        _designer_palette_from_args(argparse.Namespace(color_scheme="qinghua", seed_color="#C8102E", scheme_variant=None))


def test_growing_text_box_that_runs_off_the_slide_is_an_overflow() -> None:
    from lxml import etree
    from openppt.critic.auditor import audit_pptx
    from openppt.ooxml.package import Package

    prs = Presentation()
    prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    long_tb = sl.shapes.add_textbox(Emu(8904956), Emu(4042757), Emu(2473122), Emu(1753235))
    long_tb.text_frame.word_wrap = True
    long_tb.text_frame.text = "候选掩膜的平均值作为最终分割结果，并与金标准计算 Dice、HD95 等指标；同时对低置信区域进行医生复核提示，形成人机协同的质控闭环，便于临床落地与风险管理。"
    short_tb = sl.shapes.add_textbox(Emu(900000), Emu(4042757), Emu(2473122), Emu(1753235))
    short_tb.text_frame.word_wrap = True
    short_tb.text_frame.text = "多次采样得到掩膜集合。"
    for tb in (long_tb, short_tb):
        body = tb.text_frame._txBody.find(qn("a:bodyPr"))
        for child in list(body):
            body.remove(child)
        etree.SubElement(body, qn("a:spAutoFit"))
        tb.text_frame.paragraphs[0].runs[0].font.bold = True  # a run rPr without sz, like the real template box
        p_pr = tb.text_frame.paragraphs[0]._p.get_or_add_pPr()
        ln = etree.SubElement(p_pr, qn("a:lnSpc"))
        etree.SubElement(ln, qn("a:spcPct")).set("val", "150000")
    buf = io.BytesIO()
    prs.save(buf)
    rep = audit_pptx(Package(buf.getvalue()), mode="flagship_3d", auto_repair=False)
    off = [o for o in rep["overflow_issues"] if o.get("reason") == "text_runs_off_slide"]
    assert [o["text_preview"][:4] for o in off] == ["候选掩膜"]


def test_paragraph_colours_stay_per_paragraph(tmp_path: Path) -> None:
    from lxml import etree
    from openppt.rewriter.faithful_rewriter import apply_slot_spec

    prs = Presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    tb = sl.shapes.add_textbox(Pt(40), Pt(40), Pt(400), Pt(120))
    tb.text_frame.text = "一"
    tb.text_frame.add_paragraph().text = "二"
    assert apply_slot_spec(tb._element, [{"t": "重点", "color": "#FF0000"}, "正文"], {})
    paras = tb._element.findall(".//" + qn("a:p"))
    assert b"FF0000" in etree.tostring(paras[0]) and b"FF0000" not in etree.tostring(paras[1])


def test_shadow_copy_of_a_nav_label_joins_the_nav_group() -> None:
    from openppt.rewriter.slot_contract import build_layered_twin_groups, norm_key

    slides_out, label_occ = [], {}
    for s in (2, 3, 4):
        slots = []
        for k, lab in enumerate(["背景", "痛点", "架构"]):
            for j, dx in enumerate((0.0, 1.0)):
                sid = f"s{s:02d}_t{2 * k + j:02d}"
                slots.append({"slot_id": sid, "text": lab, "box_pt": [600 + 80 * k + dx, 10 + dx, 60, 20],
                              "role_hint": "nav_tab", "max_pt": 12.0, "orig_u": 2.0, "budget_u": [1.0, 4.0]})
                label_occ.setdefault(norm_key(lab), []).append(
                    {"slide": s, "slot_id": sid, "text": lab, "orig_u": 2.0, "budget_u": [1.0, 4.0]})
        slots += [{"slot_id": f"s{s:02d}_c{j:02d}", "text": f"内容{s}-{j}正文", "box_pt": [100 + 50 * j, 200 + 30 * j, 200, 30],
                   "role_hint": "body", "max_pt": 14.0, "orig_u": 6.0, "budget_u": [2.0, 10.0]} for j in range(8)]
        slides_out.append({"slide": s, "slots": slots})
    groups = build_sync_groups(slides_out, label_occ, (960.0, 540.0))
    taken = {o["slot_id"] for g in groups for o in g["occurrences"]}
    assert taken and "s02_t01" not in taken  # the nav group takes one copy per page
    twins = build_layered_twin_groups(slides_out, taken, groups)
    in_groups = {o["slot_id"] for g in groups for o in g["occurrences"]}
    assert twins == [] and {"s02_t01", "s03_t03", "s04_t05"} <= in_groups


def test_recoloured_deck_keeps_matching_the_template_layout() -> None:
    from openppt.assembler.ooxml_splicer import _ordered_slide_paths, _read_zip_map, _same_template_dest_layout

    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[1])
    buf = io.BytesIO()
    prs.save(buf)
    src = {}
    with zipfile.ZipFile(io.BytesIO(buf.getvalue())) as z:
        src = {n: z.read(n) for n in z.namelist()}
    dest = dict(src)
    theme = next(k for k in dest if k.startswith("ppt/theme/"))
    dest[theme] = re.sub(rb'(<a:accent1>\s*<a:srgbClr val=")[0-9A-Fa-f]{6}', rb"\g<1>7C0017", dest[theme], count=1)
    assert dest[theme] != src[theme]
    slide = _ordered_slide_paths(src)[0]
    assert _same_template_dest_layout(src, slide, dest) == "ppt/slideLayouts/slideLayout2.xml"


def test_no_fitting_page_error_is_distinct_from_bad_input() -> None:
    from openppt.scene_bank.scene_validator import NoEligibleSlideError

    assert issubclass(NoEligibleSlideError, LookupError) and issubclass(NoEligibleSlideError, ValueError)
    assert not issubclass(ValueError, NoEligibleSlideError)


def test_brief_pages_follow_the_plan_when_a_structure_page_is_left_out() -> None:
    from openppt.rewriter.semantic_autobinder import _placeholder_brief_slide
    from openppt.scene_bank.scene_validator import requested_items_for_plan

    brief = [{"title": "封面"}, {"title": "目录"}, {"title": "背景"}, {"title": "致谢"}]
    asked = ["cover", "toc", "pain_points", "closing"]
    plan = {
        "slides": [{"target_scene": "cover"}, {"target_scene": "pain_points"}, {"target_scene": "closing"}],
        "assembly_policy": {"scene_gaps": [{"requested_index": 2, "scene": "toc", "reason": "navbar_deck_has_no_toc"}]},
    }
    assert [b["title"] for b in requested_items_for_plan(brief, asked, plan)] == ["封面", "背景", "致谢"]
    added = {"slides": [{"target_scene": "cover"}, {"target_scene": "toc"}, {"target_scene": "pain_points"}]}
    got = requested_items_for_plan(brief[:1] + brief[2:3], ["cover", "pain_points"], added)
    assert got[0]["title"] == "封面" and got[1] is None and got[2]["title"] == "背景"
    assert _placeholder_brief_slide("toc", "课题") == {"title": "", "archetype": "toc", "units": []}

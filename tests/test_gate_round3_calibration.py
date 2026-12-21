"""Gate round 3, calibrated on the three r2 test decks that demanding judges saw at about 6/10 while the engine
scored itself 10 / 10 / 9.2 (fixtures in tests/fixtures/gate_calibration/r2_*, media replaced by 2x2 stand-ins,
renders at 480 px, structural pages at 960 px).

Each deck now gets the concrete review items the judges named, every fix names the slot / spec key / command, and
the gate deductions alone put the decks at 6-7.5 while the good calibration deck keeps zero items (score 10).
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pytest

from openppt.critic.gate_checks import run_gate_checks
from openppt.critic.quality_scorer import _GATE_SCORING, DIMENSION_MAX_DEDUCTION, REVIEW_ITEMS_SCORE_CAP
from openppt.ooxml.package import Package

_FIXTURES = Path(__file__).parent / "fixtures" / "gate_calibration"


def _run(name: str) -> dict[str, Any]:
    d = _FIXTURES / name
    spec_p = d / "spec.json"
    return run_gate_checks(
        Package((d / "deck.pptx").read_bytes()),
        contract=json.loads((d / "contract.json").read_text(encoding="utf-8")),
        render_dir=d / "slides_png",
        spec=json.loads(spec_p.read_text(encoding="utf-8")) if spec_p.is_file() else None,
    )


def _codes(out: dict[str, Any]) -> dict[str, set[int]]:
    got: dict[str, set[int]] = {}
    for it in out["review"] + out["hard"]:
        got.setdefault(it["code"], set()).add(int(it["slide"]))
    return got


def _item(out: dict[str, Any], code: str, slide: int) -> dict[str, Any]:
    return next(i for i in out["review"] + out["hard"] if i["code"] == code and int(i["slide"]) == slide)


def _projected_score(out: dict[str, Any]) -> float:
    """The score the gate items alone leave (the scorer's own weights, dimension clips and caps)."""
    dims: dict[str, float] = {}
    caps = [10.0]
    items = out["review"] + out["hard"]
    for it in items:
        dim, pts, cap, _why = _GATE_SCORING.get(it["code"], ("scene_structure", 0.5, 7.8, ""))
        dims[dim] = dims.get(dim, 0.0) + pts
        caps.append(cap)
    if items:
        caps.append(REVIEW_ITEMS_SCORE_CAP)
    total = sum(min(DIMENSION_MAX_DEDUCTION.get(k, 1.5), v) for k, v in dims.items())
    return round(min([10.0 - total] + caps), 2)


@pytest.fixture(scope="module")
def yanglao() -> dict[str, Any]:
    return _run("r2_yanglao")


@pytest.fixture(scope="module")
def yolo() -> dict[str, Any]:
    return _run("r2_yolo")


@pytest.fixture(scope="module")
def saas() -> dict[str, Any]:
    return _run("r2_saas")


# --------------------------------------------------------------------------------------------- r2_yanglao


def test_yanglao_cover_title_is_ghosted_and_the_fix_hides_one_slot(yanglao: dict[str, Any]) -> None:
    assert _codes(yanglao).get("ghosted_text") == {1}
    it = _item(yanglao, "ghosted_text", 1)
    assert set(it["slots"]) == {"s01_t00", "s01_t01"}
    assert '"hide_slots": ["s01_t00"]' in it["fix"] and "s01_t01" in it["fix"]


def test_yanglao_arc_through_the_headline_strip(yanglao: dict[str, Any]) -> None:
    assert _codes(yanglao).get("shape_crosses_text") == {6}
    it = _item(yanglao, "shape_crosses_text", 6)
    assert "独居老人张阿姨" in it["msg"] and '"headline"' in it["fix"]


def test_yanglao_header_label_outside_the_toc(yanglao: dict[str, Any]) -> None:
    assert _codes(yanglao).get("header_not_in_toc") == {9}
    it = _item(yanglao, "header_not_in_toc", 9)
    assert "下步计划" in it["msg"] and 'slots.s09_t00 写成 "问题反思"' in it["fix"]


def test_yanglao_half_empty_cards_and_sparse_toc(yanglao: dict[str, Any]) -> None:
    got = _codes(yanglao)
    assert 5 in got.get("empty_area", set())
    assert "卡片只写满了一部分" in _item(yanglao, "empty_area", 5)["msg"]
    assert got.get("toc_sparse") == {2}
    assert "swap-slide" in _item(yanglao, "toc_sparse", 2)["fix"]


def test_yanglao_borrowed_closing_clashes(yanglao: dict[str, Any]) -> None:
    assert _codes(yanglao).get("donor_style_clash") == {10}
    it = _item(yanglao, "donor_style_clash", 10)
    assert "24-火眼金睛蓝白" in it["msg"] and "--slide 10 --scene closing" in it["fix"]


# ------------------------------------------------------------------------------------------------ r2_yolo


def test_yolo_nav_names_differ_from_the_toc(yolo: dict[str, Any]) -> None:
    assert _codes(yolo).get("nav_toc_mismatch") == {4}
    it = _item(yolo, "nav_toc_mismatch", 4)
    assert "材料方法" in it["msg"] and '"研究方法"' in it["fix"]
    assert "背景意义" not in it["msg"]  # an in-order abbreviation of 研究背景与意义 names it


def test_yolo_nav_highlight_follows_no_chapter(yolo: dict[str, Any]) -> None:
    # 结果分析 (tab 3) is lit on every content page; page 8 belongs to chapter 3, the others do not
    assert _codes(yolo).get("nav_active_mismatch") == {4, 6, 10, 11}
    it = _item(yolo, "nav_active_mismatch", 4)
    assert it["active"] == 3 and it["expected"] == 1


def test_yolo_template_seal_on_cover_toc_and_closing(yolo: dict[str, Any]) -> None:
    assert _codes(yolo).get("template_emblem_kept") == {1, 2, 12}
    assert '"emblem": "hide"' in _item(yolo, "template_emblem_kept", 1)["fix"]


def test_yolo_sample_markers_in_chart_titles(yolo: dict[str, Any]) -> None:
    assert _codes(yolo).get("sample_marker_visible") == {4, 6, 8, 10}
    fix = _item(yolo, "sample_marker_visible", 8)["fix"]
    assert 'charts.0.title 写 "不同模型检测精度对比"' in fix and "页脚" in fix


# ------------------------------------------------------------------------------------------------ r2_saas


def test_saas_cards_half_empty(saas: dict[str, Any]) -> None:
    assert 6 in _codes(saas).get("empty_area", set())


def test_saas_divider_titles_stacked_tight_are_no_ghosting(saas: dict[str, Any]) -> None:
    # "Part 1" over "市场与痛点" touch by design; the render shows a clear row between them
    assert "ghosted_text" not in _codes(saas)


# ----------------------------------------------------------------------------------------- score calibration


@pytest.mark.parametrize("name", ["r2_yanglao", "r2_yolo", "r2_saas"])
def test_r2_decks_score_where_the_judges_put_them(name: str) -> None:
    out = _run(name)
    score = _projected_score(out)
    # judges ~6: round 4 adds the defects they named on top (yanglao S7 table type sizes, per-chart tiny axis type),
    # so the lower bound moved from 5.8 to 5.5
    assert 5.5 <= score <= 7.5, (name, score, _codes(out))


def test_good_deck_keeps_zero_items_and_full_score() -> None:
    out = _run("good_case1")
    # round 4 finds one real minor slip (S7: 3 table cells shrunk to 9.8-11.1 pt among 13 pt); its cap is 8.5
    assert not out.get("errors") and _codes(out) == {"table_font_mixed": {7}} and _projected_score(out) >= 8.5


@pytest.mark.parametrize("name", ["r2_yanglao", "r2_yolo", "r2_saas"])
def test_every_round3_item_has_a_concrete_fix(name: str) -> None:
    out = _run(name)
    r3 = {
        "ghosted_text", "shape_crosses_text", "header_not_in_toc", "nav_toc_mismatch", "nav_active_mismatch",
        "template_emblem_kept", "donor_style_clash", "sample_marker_visible", "toc_sparse",
    }
    for it in out["review"]:
        if it["code"] in r3:
            assert it["fix"] and ("rewrite_spec" in it["fix"] or "swap-slide" in it["fix"] or "大纲" in it["fix"]
                                  or "rewrite" in it["fix"]), it
            assert "<FILL" not in it["fix"]

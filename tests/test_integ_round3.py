"""Round-3 integration fixes: review findings of round 2 and the chart gate's auto-minimum false positive."""
from __future__ import annotations

import openppt.cli  # noqa: F401 - import order (cli before scene_bank)
from openppt.critic.gate_checks import _chapter_no, _sized_slot_fix
from openppt.rewriter import chart_fit as cf
from openppt.rewriter.faithful_rewriter import _FICTION_WORD_RE
from openppt.rewriter.slot_semantics import _carried_block


def test_gate_models_office_auto_minimum_for_narrow_positive_range() -> None:
    # Template chart: majorUnit 0.01, no fixed min, data 0.762..0.785 -> PowerPoint draws 0.75..0.79 (5 ticks).
    scale = {"major": 0.01, "min": None, "max": None}
    a_min, a_max, n = cf.effective_ticks(0.762, 0.785, scale, True, office_auto_min=True)
    assert n <= 6 and a_min > 0.7 and a_max >= 0.785
    # The rewriter keeps the zero baseline (and so rescales the axis itself).
    assert cf.effective_ticks(0.762, 0.785, scale, True)[2] > 12
    # A wide range still starts at zero under the Office rule.
    assert cf.effective_ticks(0.063, 0.078, {"major": 0.03, "min": None, "max": None}, True, office_auto_min=True)[0] == 0.0


def test_swap_carries_row_list_tables_and_charts() -> None:
    assert _carried_block("tables", [["指标", "旧", "新"], ["成本", "10", "6"]])
    assert not _carried_block("tables", [])
    assert _carried_block("charts", {"categories": ["a"], "series": []})
    assert not _carried_block("charts", {"hide": True})


def test_sized_slot_fix_without_contract_names_the_text_not_none() -> None:
    fix = _sized_slot_fix(None, None, "研究背景与意义", 16)
    assert "None" not in fix and "研究背景与意义" in fix
    assert _sized_slot_fix("s03_t01", None, "研究背景", 16).startswith("槽位 s03_t01")


def test_chapter_no_reads_template_header_forms() -> None:
    assert _chapter_no("01市场分析") == 1
    assert _chapter_no("一 市场分析") == 1
    assert _chapter_no("02. 方案设计") == 2
    assert _chapter_no("3 大优势") is None
    assert _chapter_no("1.5倍") is None


def test_fiction_word_compares_whole_stand_in() -> None:
    txt = "示例科技有限公司"
    assert _FICTION_WORD_RE.match(txt, 0).group(0) == "示例科技有限公司"
    assert _FICTION_WORD_RE.match("主讲人：张三", 4).group(0) == "张三"

"""Deck-wide numbering audit (`audit_deck_numbering`) and its scorer hook.

Real decks come from the regress2 snapshot (OPENPPT_REGRESS2_DIR); those tests skip when it is absent.
Everything else runs on small synthetic python-pptx decks.
"""
from __future__ import annotations

import json
import os
from pathlib import Path
from typing import Any

import pytest
from pptx import Presentation
from pptx.util import Pt

from openppt.critic.auditor import (
    _chapter_token,
    _title_prefix,
    audit_deck_numbering,
    inspect_package_visual_risks,
)
from openppt.critic.quality_scorer import score_presentation

REGRESS2 = Path(os.environ.get("OPENPPT_REGRESS2_DIR", r"D:\Flies\claude\s\485506883877\scratchpad\regress2"))
NUMBERING_TYPES = {"toc_number_mismatch", "title_prefix_mixed", "divider_number_mismatch"}


# ---------------------------------------------------------------- helpers

def _text(slide: Any, text: str, x: float, y: float, w: float, h: float, pt: float) -> None:
    box = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    box.text_frame.text = text
    for para in box.text_frame.paragraphs:
        for run in para.runs:
            run.font.size = Pt(pt)


def _new_deck() -> Any:
    prs = Presentation()
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    return prs


def _slide(prs: Any) -> Any:
    return prs.slides.add_slide(prs.slide_layouts[6])


def _cover(prs: Any, title: str = "基于多模态感知的智能巡检系统研究") -> None:
    s = _slide(prs)
    _text(s, title, 120, 200, 720, 60, 40)
    _text(s, "汇报人：张三", 380, 300, 200, 30, 18)


def _closing(prs: Any) -> None:
    s = _slide(prs)
    _text(s, "感谢聆听", 330, 220, 300, 80, 48)


def _column_toc(prs: Any, numbers: list[str], entries: list[str]) -> None:
    """'目录' banner on the left, numbers left of their entries in one column."""
    s = _slide(prs)
    _text(s, "目录", 120, 220, 150, 70, 54)
    _text(s, "CONTENTS", 120, 295, 150, 30, 20)
    for i, ent in enumerate(entries):
        y = 130 + 80 * i
        if i < len(numbers) and numbers[i]:
            _text(s, numbers[i], 420, y, 60, 46, 32)
        _text(s, ent, 500, y + 4, 300, 38, 24)


def _highlight_divider(prs: Any, numbers: list[str], entries: list[str], lit: int) -> None:
    """Z-202-like highlight-TOC divider: the lit entry is 36pt (number 40pt), the others 24pt (number 32pt)."""
    s = _slide(prs)
    _text(s, "目录", 142, 240, 148, 82, 60)
    _text(s, "CONTENTS", 140, 322, 151, 40, 26)
    for i, ent in enumerate(entries):
        y = 155 + 78 * i
        if i == lit:
            _text(s, numbers[i], 435, y, 39, 56, 40)
            _text(s, ent, 472, y, 270, 52, 36)
        else:
            _text(s, numbers[i], 437, y + 2, 35, 46, 32)
            _text(s, ent, 472, y + 3, 204, 37, 24)


def _plain_divider(prs: Any, number: str, title: str) -> None:
    s = _slide(prs)
    _text(s, number, 140, 170, 200, 150, 110)
    _text(s, title, 380, 220, 420, 60, 40)


def _content(prs: Any, title: str, body: str = "本页给出关键数据与结论，正文内容足够长以模拟真实页面排版。") -> None:
    s = _slide(prs)
    _text(s, title, 50, 30, 600, 48, 28)
    _text(s, body, 60, 160, 840, 120, 16)


def _save(prs: Any, tmp_path: Path, name: str) -> Path:
    p = tmp_path / name
    prs.save(str(p))
    return p


def _contract(scenes: list[str]) -> dict[str, Any]:
    return {"slide_scenes": [{"slide": i, "target_scene": sc} for i, sc in enumerate(scenes, start=1)]}


def _by(issues: list[dict[str, Any]], kind: str) -> dict[int, dict[str, Any]]:
    return {int(i["slide"]): i for i in issues if i["type"] == kind}


def _regress(name: str, file: str = "preview.pptx") -> tuple[Path, dict[str, Any] | None]:
    d = REGRESS2 / name
    p = d / file
    if not p.is_file():
        pytest.skip(f"regress2 deck not available: {p}")
    c_path = d / "contract.json"
    contract = json.loads(c_path.read_text(encoding="utf-8")) if c_path.is_file() else None
    return p, contract


# ---------------------------------------------------------------- regress2 acceptance decks

def test_regress2_flag_toc3_preview_flagged_on_slide_2() -> None:
    p, contract = _regress("flag_toc3")
    issues = audit_deck_numbering(p, contract=contract)
    toc = _by(issues, "toc_number_mismatch")
    assert 2 in toc, issues
    assert toc[2]["severity"] == "error"
    assert "第 2 页" in toc[2]["detail"] and "01–03" in toc[2]["detail"]
    # The same finding reaches the delivery gate through the visual-risk pass.
    risks = inspect_package_visual_risks(p, contract=contract)
    assert any(r["type"] == "toc_number_mismatch" and r["slide"] == 2 for r in risks), risks


@pytest.mark.parametrize("name", ["sci_toc3", "sci_toc5"])
def test_regress2_scientific_toc_slide_2_clean(name: str) -> None:
    p, contract = _regress(name)
    issues = audit_deck_numbering(p, contract=contract)
    assert 2 not in _by(issues, "toc_number_mismatch"), issues
    assert not _by(issues, "divider_number_mismatch"), issues


def test_regress2_flag_charts_gets_no_new_errors() -> None:
    p, contract = _regress("flag_charts")
    assert audit_deck_numbering(p, contract=contract) == []
    risks = inspect_package_visual_risks(p, contract=contract)
    assert not [r for r in risks if r["type"] in NUMBERING_TYPES], risks


# ---------------------------------------------------------------- TOC pages

def test_consistent_synthetic_deck_returns_empty(tmp_path: Path) -> None:
    prs = _new_deck()
    _cover(prs)
    _column_toc(prs, ["01", "02", "03"], ["研究背景", "技术方案", "实验结果"])
    _plain_divider(prs, "01", "研究背景")
    _content(prs, "1.1 行业现状分析")
    _plain_divider(prs, "02", "技术方案")
    _content(prs, "2.1 系统总体架构")
    _plain_divider(prs, "03", "实验结果")
    _content(prs, "3.1 性能对比评测")
    _closing(prs)
    p = _save(prs, tmp_path, "consistent.pptx")
    contract = _contract([
        "cover", "toc", "section_divider", "pain_points", "section_divider", "tech_architecture",
        "section_divider", "experimental_results", "closing",
    ])
    assert audit_deck_numbering(p, contract=contract) == []
    assert audit_deck_numbering(p) == []  # without a contract too
    risks = inspect_package_visual_risks(p, contract=contract)
    assert not [r for r in risks if r["type"] in NUMBERING_TYPES | {"section_number_disorder"}], risks


def test_highlight_divider_with_duplicate_number_flagged(tmp_path: Path) -> None:
    entries = ["主要研究内容", "研究工作进展", "存在困难与问题", "下一步研究计划"]
    prs = _new_deck()
    _cover(prs)
    _column_toc(prs, ["1", "2", "3", "4"], entries)
    _highlight_divider(prs, ["1", "2", "2", "3"], entries, lit=0)  # Z-202: 1,2,2,3
    _content(prs, "研究内容概述")
    _highlight_divider(prs, ["1", "2", "3", "4"], entries, lit=1)
    _content(prs, "工作进展概述")
    _closing(prs)
    p = _save(prs, tmp_path, "z202.pptx")
    contract = _contract([
        "cover", "toc", "section_divider", "pain_points", "section_divider", "tech_architecture", "closing",
    ])
    issues = audit_deck_numbering(p, contract=contract)
    toc = _by(issues, "toc_number_mismatch")
    assert set(toc) == {3}, issues
    assert "duplicate" in toc[3]["problems"]
    assert toc[3]["numbers"] == ["1", "2", "2", "3"]
    assert "第 3 页过渡页目录" in toc[3]["detail"] and "1–4" in toc[3]["detail"]


def test_row_toc_missing_first_number_flagged(tmp_path: Path) -> None:
    """flag_toc3-like: three entries in a row, the numbers read 02, 03 and nothing."""
    prs = _new_deck()
    _cover(prs)
    s = _slide(prs)
    _text(s, "目录", 400, 40, 160, 60, 40)
    for i, (num, ent) in enumerate([("02", "市场现状"), ("03", "解决方案"), ("", "发展规划")]):
        x = 140 + 270 * i
        if num:
            _text(s, num, x + 40, 220, 80, 60, 40)
        _text(s, ent, x, 300, 160, 40, 24)
    _content(prs, "市场现状分析")
    _closing(prs)
    p = _save(prs, tmp_path, "row_toc.pptx")
    issues = audit_deck_numbering(p, contract=_contract(["cover", "toc", "pain_points", "closing"]))
    toc = _by(issues, "toc_number_mismatch")
    assert set(toc) == {2}, issues
    assert toc[2]["numbers"] == ["02", "03", None]
    assert "01–03" in toc[2]["detail"]


def test_toc_out_of_order_and_wrong_start_flagged(tmp_path: Path) -> None:
    prs = _new_deck()
    _cover(prs)
    _column_toc(prs, ["4", "1", "2", "3"], ["研究背景", "研究方法", "实验结果", "总结展望"])
    _content(prs, "研究背景")
    _closing(prs)
    p = _save(prs, tmp_path, "order.pptx")
    issues = audit_deck_numbering(p, contract=_contract(["cover", "toc", "pain_points", "closing"]))
    assert 2 in _by(issues, "toc_number_mismatch"), issues


# ---------------------------------------------------------------- dividers vs TOC

def test_divider_number_against_toc(tmp_path: Path) -> None:
    prs = _new_deck()
    _cover(prs)
    _column_toc(prs, ["01", "02", "03"], ["项目背景", "技术方案", "市场分析"])
    _plain_divider(prs, "02", "项目背景")  # TOC gives 项目背景 01
    _content(prs, "项目背景概述")
    _plain_divider(prs, "05", "附加材料")  # beyond the TOC's 3 chapters
    _content(prs, "附加材料说明")
    _closing(prs)
    p = _save(prs, tmp_path, "dividers.pptx")
    contract = _contract([
        "cover", "toc", "section_divider", "pain_points", "section_divider", "tech_architecture", "closing",
    ])
    div = _by(audit_deck_numbering(p, contract=contract), "divider_number_mismatch")
    assert set(div) == {3, 5}, div
    assert div[3]["expected"] == "01" and "改为 01" in div[3]["detail"]
    assert "超出" in div[5]["detail"]


def test_highlight_divider_count_differs_from_toc(tmp_path: Path) -> None:
    entries = ["研究背景", "研究方法", "实验结果", "总结展望"]
    prs = _new_deck()
    _cover(prs)
    _column_toc(prs, ["1", "2", "3", "4"], entries)
    _highlight_divider(prs, ["1", "2", "3"], entries[:3], lit=0)
    _content(prs, "研究背景概述")
    _closing(prs)
    p = _save(prs, tmp_path, "hl_count.pptx")
    issues = audit_deck_numbering(p, contract=_contract(["cover", "toc", "section_divider", "pain_points", "closing"]))
    assert 3 in _by(issues, "divider_number_mismatch"), issues
    assert not _by(issues, "toc_number_mismatch"), issues


# ---------------------------------------------------------------- content titles

def test_title_prefix_presence_mix_flags_unnumbered_title(tmp_path: Path) -> None:
    prs = _new_deck()
    _cover(prs)
    for t in ["一、项目背景", "二、技术方案", "市场分析", "四、团队介绍"]:
        _content(prs, t)
    _closing(prs)
    p = _save(prs, tmp_path, "presence.pptx")
    issues = audit_deck_numbering(p, contract=_contract(["cover"] + ["pain_points"] * 4 + ["closing"]))
    tp = _by(issues, "title_prefix_mixed")
    assert set(tp) == {4}, issues
    assert tp[4]["severity"] == "error"
    assert "第 4 页" in tp[4]["detail"] and "市场分析" in tp[4]["detail"]


def test_title_prefix_family_mix_flagged(tmp_path: Path) -> None:
    prs = _new_deck()
    _cover(prs)
    for t in ["01. 项目背景", "02. 技术方案", "三、市场分析", "04. 团队介绍"]:
        _content(prs, t)
    _closing(prs)
    p = _save(prs, tmp_path, "family.pptx")
    tp = _by(audit_deck_numbering(p, contract=_contract(["cover"] + ["pain_points"] * 4 + ["closing"])),
             "title_prefix_mixed")
    assert set(tp) == {4}, tp
    assert "三、" in tp[4]["detail"]


def test_quantity_titles_are_not_numbered(tmp_path: Path) -> None:
    titles = ["1.5倍性能提升", "3.5亿用户覆盖", "0.5mm级精度", "3 大优势", "5G网络建设"]
    prs = _new_deck()
    _cover(prs)
    for t in titles:
        _content(prs, t)
    _closing(prs)
    p = _save(prs, tmp_path, "quantities.pptx")
    contract = _contract(["cover"] + ["pain_points"] * len(titles) + ["closing"])
    assert audit_deck_numbering(p, contract=contract) == []
    risks = inspect_package_visual_risks(p, contract=contract)
    assert not [r for r in risks if r["type"] in NUMBERING_TYPES | {"section_number_disorder"}], risks


def test_two_digit_chapter_prefix_enters_section_order(tmp_path: Path) -> None:
    """'16.创新点' used to be skipped, hiding the backward jump to '03.'."""
    prs = _new_deck()
    _cover(prs)
    for t in ["01. 研究背景", "02. 研究方法", "16. 创新点", "03. 实验结果"]:
        _content(prs, t)
    _closing(prs)
    p = _save(prs, tmp_path, "gap16.pptx")
    risks = inspect_package_visual_risks(p, contract=_contract(["cover"] + ["pain_points"] * 4 + ["closing"]))
    assert any(r["type"] == "section_number_disorder" and r["slide"] == 5 for r in risks), risks


# ---------------------------------------------------------------- parser units

@pytest.mark.parametrize("text", [
    "1.5倍性能提升", "3.5亿用户覆盖", "0.5mm级精度", "3 大优势", "5G网络建设", "10.5%的增长", "2.5D封装技术",
    "2024年工作总结", "十四五规划", "三大基准实验验证", "1、2、3", "2.1 GHz主频",
    # phases, types, tiers, counts and durations (W1-2 / W1-5)
    "Ⅲ期临床试验结果", "Ⅱ型糖尿病患者获益", "ⅲ期研究", "Ⅲ 期临床试验", "三、四线城市下沉市场", "一、二期工程进展",
    "1、 2号机组运行", "2 型糖尿病研究进展", "1 号线运营", "24 小时全天候监测", "15 项核心专利", "12 个月实施路线",
    "10 年行业积累", "3.5 小时续航",
])
def test_title_prefix_rejects_quantities(text: str) -> None:
    assert _title_prefix(text) is None
    assert _title_prefix(text, loose=True) is None


@pytest.mark.parametrize("text, kind, family, value, rest", [
    ("一、项目背景", "chapter", "cn", 1, "项目背景"),
    ("二、3DGS 核心架构", "chapter", "cn", 2, "3DGS 核心架构"),
    ("（三）研究方法", "chapter", "cn", 3, "研究方法"),
    ("第二章 研究方法", "chapter", "cn", 2, "研究方法"),
    ("01.简介", "chapter", "arabic", 1, "简介"),
    ("16.创新点四", "chapter", "arabic", 16, "创新点四"),
    ("01 项目简介", "chapter", "arabic", 1, "项目简介"),
    ("PART 02 方法", "chapter", "arabic", 2, "方法"),
    ("2.1 研究内容", "section", "arabic", 2, "研究内容"),
    ("2.2研究内容", "section", "arabic", 2, "研究内容"),
    ("3.4 A100 推理吞吐", "section", "arabic", 3, "A100 推理吞吐"),
    ("①研究背景", "chapter", "circled", 1, "研究背景"),
    ("Ⅳ. 结论", "chapter", "roman", 4, "结论"),
])
def test_title_prefix_accepts_numbering_styles(text: str, kind: str, family: str, value: int, rest: str) -> None:
    pre = _title_prefix(text)
    assert pre is not None, text
    assert (pre.kind, pre.family, pre.value, pre.rest) == (kind, family, value, rest)


def test_title_prefix_keeps_counters_and_title_words_after_a_separator() -> None:
    assert _title_prefix("二、三大优势").rest == "三大优势"  # a counter, not a tier
    assert _title_prefix("Ⅳ 结论").rest == "结论"
    assert _title_prefix("2.1 期刊综述").rest == "期刊综述"
    assert _title_prefix("3 线上推广", loose=True).rest == "线上推广"
    # an enumeration is only ambiguous: enum_ok reads it as a prefix so the deck audit can leave it out
    assert _title_prefix("三、四线城市下沉市场", enum_ok=True).head == "三、"
    pre = _title_prefix("6.18 大促复盘")
    assert pre is not None and (pre.kind, pre.value, pre.sub) == ("section", 6, 18)


def _titles_deck(tmp_path: Path, name: str, titles: list[str]) -> tuple[Path, dict[str, Any]]:
    prs = _new_deck()
    _cover(prs)
    for t in titles:
        _content(prs, t)
    _closing(prs)
    return _save(prs, tmp_path, f"{name}.pptx"), _contract(["cover"] + ["pain_points"] * len(titles) + ["closing"])


@pytest.mark.parametrize("name, titles", [
    ("phase3", ["研究背景", "Ⅲ期临床试验结果", "安全性分析", "研究结论"]),
    ("tier34", ["市场概况", "三、四线城市下沉市场", "竞争格局", "发展策略"]),
    ("dates", ["市场概况", "6.18 大促复盘", "用户画像", "3.15 质量专项"]),
    ("dates_numbered", ["01. 市场概况", "02. 用户画像", "11.11 大促复盘", "03. 发展策略"]),
    ("counters", ["15 项核心专利", "市场空间分析", "12 个月实施路线", "团队介绍"]),
    ("hours", ["24 小时全天候监测", "10 年行业积累", "核心技术"]),
])
def test_phase_tier_date_and_count_titles_raise_no_numbering_issue(tmp_path: Path, name: str, titles: list[str]) -> None:
    p, contract = _titles_deck(tmp_path, name, titles)
    assert audit_deck_numbering(p, contract=contract) == []
    risks = inspect_package_visual_risks(p, contract=contract)
    assert not [r for r in risks if r["type"] in NUMBERING_TYPES | {"section_number_disorder"}], risks


def test_type_title_in_a_numbered_deck_is_not_a_numeral_family(tmp_path: Path) -> None:
    p, contract = _titles_deck(tmp_path, "cn_phase", ["一、研究背景", "二、Ⅲ期临床试验", "三、安全性分析", "Ⅱ型糖尿病患者获益"])
    tp = _by(audit_deck_numbering(p, contract=contract), "title_prefix_mixed")
    # 'Ⅱ型' is a type: at most the plain-title rule may speak, never a Ⅱ-against-一、 format mismatch
    assert all("格式不一致" not in d["detail"] and "「Ⅱ」" not in d["detail"] for d in tp.values()), tp


def test_enumeration_title_in_a_numbered_deck_is_left_alone(tmp_path: Path) -> None:
    for name, titles in (
        ("cn_enum", ["一、研究背景", "二、技术路线", "三、四线城市下沉市场", "四、发展策略"]),
        ("plain_enum", ["研究背景", "一、二期工程进展", "技术路线", "发展策略"]),
    ):
        p, contract = _titles_deck(tmp_path, name, titles)
        assert audit_deck_numbering(p, contract=contract) == [], name


def test_section_dates_shared_by_two_titles_still_count(tmp_path: Path) -> None:
    """'k.j' beyond 12 is a section once two titles share chapter k."""
    p, contract = _titles_deck(tmp_path, "sec13", ["3.12 子课题十二", "3.13 子课题十三", "市场分析"])
    tp = _by(audit_deck_numbering(p, contract=contract), "title_prefix_mixed")
    assert set(tp) == {4}, tp


def _divider_with_sections(prs: Any, number: str, title: str) -> None:
    s = _slide(prs)
    _text(s, number, 100, 150, 220, 160, 120)
    _text(s, title, 360, 170, 400, 60, 44)
    for j, sub in enumerate(["算法优化方案", "硬件设计要点", "平台集成路径"]):
        _text(s, f"0{j + 1}", 360, 260 + 50 * j, 40, 30, 18)
        _text(s, sub, 410, 262 + 50 * j, 240, 28, 18)


def test_divider_previewing_its_sections_is_a_plain_divider(tmp_path: Path) -> None:
    """A '01/02/03' list of the chapter's own sections is no highlight TOC; the big number is still checked."""
    entries = ["行业痛点", "核心技术", "商业模式", "团队介绍"]
    for wrong in (None, 2):
        prs = _new_deck()
        _cover(prs)
        _column_toc(prs, ["01", "02", "03", "04"], entries)
        for k, e in enumerate(entries, start=1):
            _divider_with_sections(prs, "04" if k - 1 == wrong else f"0{k}", e)
            _content(prs, f"{e}概述")
        _closing(prs)
        p = _save(prs, tmp_path, f"div_sub_{wrong}.pptx")
        contract = _contract(["cover", "toc"] + ["section_divider", "pain_points"] * 4 + ["closing"])
        issues = audit_deck_numbering(p, contract=contract)
        if wrong is None:
            assert issues == [], issues
        else:
            div = _by(issues, "divider_number_mismatch")
            assert set(div) == {7} and div[7]["expected"] == "03", issues
            assert not _by(issues, "toc_number_mismatch"), issues


def test_banner_less_highlight_divider_matching_the_toc_is_still_a_toc(tmp_path: Path) -> None:
    entries = ["研究背景", "研究方法", "实验结果", "总结展望"]
    prs = _new_deck()
    _cover(prs)
    _column_toc(prs, ["1", "2", "3", "4"], entries)
    s = _slide(prs)  # highlight divider without 目录 / CONTENTS, numbers 1,2,2,3
    for i, (num, ent) in enumerate(zip(["1", "2", "2", "3"], entries)):
        _text(s, num, 437, 157 + 78 * i, 35, 46, 40 if i == 0 else 32)
        _text(s, ent, 472, 158 + 78 * i, 270, 40, 36 if i == 0 else 24)
    _content(prs, "研究背景概述")
    _closing(prs)
    p = _save(prs, tmp_path, "hl_no_banner.pptx")
    issues = audit_deck_numbering(p, contract=_contract(["cover", "toc", "section_divider", "pain_points", "closing"]))
    toc = _by(issues, "toc_number_mismatch")
    assert set(toc) == {3} and "duplicate" in toc[3]["problems"], issues


def test_content_page_with_a_number_row_keeps_section_order(tmp_path: Path) -> None:
    """flag_toc3 slide 8: a content page showing 01-04 in its body is not a TOC page when the contract says so."""
    prs = _new_deck()
    _cover(prs)
    _content(prs, "01. 研究背景")
    _content(prs, "16. 创新点")
    s = _slide(prs)
    _text(s, "08. 实验结果", 50, 30, 600, 48, 28)
    for i in range(4):
        _text(s, f"0{i + 1}", 120 + 200 * i, 250, 60, 50, 36)
        _text(s, f"要点说明{i + 1}", 100 + 200 * i, 320, 160, 30, 16)
    _closing(prs)
    p = _save(prs, tmp_path, "number_row.pptx")
    risks = inspect_package_visual_risks(p, contract=_contract(["cover"] + ["pain_points"] * 3 + ["closing"]))
    assert any(r["type"] == "section_number_disorder" and r["slide"] == 4 for r in risks), risks


def test_section_badge_beside_the_title_enters_section_order(tmp_path: Path) -> None:
    """A '3.2' badge in its own box next to the title is still read as the page's section number."""
    prs = _new_deck()
    _cover(prs)
    for num, title in (("3.2", "研究背景与意义"), ("1.3", "实验流程及方法"), ("3.4", "实验结果及结论")):
        s = _slide(prs)
        _text(s, num, 30, 32, 51, 36, 24)
        _text(s, title, 80, 32, 185, 36, 24)
        _text(s, "本页给出关键数据与结论，正文内容足够长以模拟真实页面排版。", 60, 160, 840, 120, 16)
    _closing(prs)
    p = _save(prs, tmp_path, "sec_badge.pptx")
    risks = inspect_package_visual_risks(p, contract=_contract(["cover"] + ["pain_points"] * 3 + ["closing"]))
    assert any(r["type"] == "section_number_disorder" and r["slide"] == 3 for r in risks), risks


def test_regress2_flag_toc3_content_title_jump_reported() -> None:
    p, contract = _regress("flag_toc3")
    risks = inspect_package_visual_risks(p, contract=contract)
    assert any(r["type"] == "section_number_disorder" and r["slide"] == 8 for r in risks), risks


def test_loose_prefix_and_chapter_tokens() -> None:
    assert _title_prefix("3 研究思路") is None
    loose = _title_prefix("3 研究思路", loose=True)
    assert loose is not None and loose.value == 3
    assert _chapter_token("01") == ("arabic", 1)
    assert _chapter_token("PART ONE") == ("en_word", 1)
    assert _chapter_token("第三章") == ("cn", 3)
    assert _chapter_token("②") == ("circled", 2)
    assert _chapter_token("2024") is None and _chapter_token("2.5") is None


# ---------------------------------------------------------------- scorer hook

def _score_with(warnings: list[dict[str, Any]]) -> dict[str, Any]:
    return score_presentation(rewrite_result={"audit": {"layout_warnings": warnings}})


def _scene_items(res: dict[str, Any], code: str) -> list[dict[str, Any]]:
    dims = res.get("dimensions") or res.get("dimension_deductions") or {}
    found: list[dict[str, Any]] = []
    for key, val in dims.items():
        items = val.get("items") if isinstance(val, dict) else val
        for it in items or []:
            if isinstance(it, dict) and it.get("code") == code:
                found.append({**it, "dim": key})
    return found


def _caps(res: dict[str, Any]) -> list[float]:
    return [float(c["cap"]) for c in (res.get("triggered_caps") or res.get("caps") or [])]


def test_scorer_caps_toc_number_mismatch_at_7_5() -> None:
    base = _score_with([])
    res = _score_with([{
        "slide": 2, "type": "toc_number_mismatch", "severity": "error",
        "detail": "第 2 页目录编号有误（按条目顺序为 02、03、（无））；请按条目顺序改为 01–03，每项一个编号",
    }])
    assert 7.5 in _caps(res)
    assert float(res["score"]) <= 7.5 < float(base["score"])
    items = _scene_items(res, "toc_number_mismatch")
    assert len(items) == 1 and items[0]["dim"] == "scene_structure" and abs(items[0]["points"] + 0.3) < 1e-6


def test_scorer_deducts_title_prefix_mixed_without_cap() -> None:
    base = _score_with([])
    res = _score_with([{
        "slide": 8, "type": "title_prefix_mixed", "severity": "error",
        "detail": "第 8 页标题「后续图表补充」没有章节编号",
    }])
    assert 7.5 not in _caps(res)
    # Numbering errors are hard issues (delivery gate): -0.3 in the rubric, and the hard-issue cap 8.5.
    assert abs(float(base["score"]) - float(res["raw_score_before_caps"]) - 0.3) < 1e-6
    assert float(res["score"]) == 8.5 and res["pass_gate"] is False
    assert [(h["slide"], h["code"]) for h in res["hard_list"]] == [(8, "title_prefix_mixed")]
    items = _scene_items(res, "title_prefix_mixed")
    assert len(items) == 1 and items[0]["dim"] == "scene_structure"


def test_scorer_numbering_deduction_capped_per_type() -> None:
    warns = [
        {"slide": s, "type": "divider_number_mismatch", "severity": "error", "detail": f"第 {s} 页过渡页编号不一致"}
        for s in (3, 5, 7, 9, 11)
    ]
    warns.append(dict(warns[0]))  # same slide twice counts once
    res = _score_with(warns)
    assert len(_scene_items(res, "divider_number_mismatch")) == 3

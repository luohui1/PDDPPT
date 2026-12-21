"""Deck-wide chapter numbering helpers (rewriter/chapter_numbering.py): pure functions, inline fixtures only.

Slide fixtures are trimmed from the regress2 contracts (sci_toc5, flag_toc3, sci_toc3, sci_charts, flag_charts).
"""
from __future__ import annotations

import json

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
import pytest

from openppt.rewriter import chapter_numbering as cn
from openppt.rewriter.chapter_numbering import (
    NumStyle,
    chapter_index_by_slide,
    classify_number,
    content_title_slot,
    detect_content_badges,
    format_number,
    format_title_prefix,
    normalize_title_prefix,
    numeral,
    plan_deck_numbering,
    renumber_label,
    split_title_prefix,
    title_prefix_plan,
    title_prefix_policy,
)


# ---- fixtures ----------------------------------------------------------------------------------------------------

def _slot(sid: str, text: str, box: list[float], pt: float | None, role: str = "card_title", **kw) -> dict:
    d = {"slot_id": sid, "text": text, "box_pt": box, "max_pt": pt, "role_hint": role}
    d.update(kw)
    return d


def _scenes(*names: str) -> list[dict]:
    return [{"slide": i, "target_scene": sc} for i, sc in enumerate(names, start=1)]


SCI_TOC5_SCENES = _scenes(
    "cover", "toc", "section_divider", "pain_points", "section_divider", "tech_architecture", "section_divider",
    "process_workflow", "section_divider", "experimental_results", "section_divider", "timeline_roadmap", "closing",
)


def _sci_toc5_content(slide: int) -> dict:
    p = f"s{slide:02d}"
    return {"slide": slide, "slots": [
        _slot(f"{p}_t00", "二", [-11.5, 16.4, 113.7, 46.0], 32.0, "single_char"),
        _slot(f"{p}_t01", "个人业绩情况", [76.6, 16.5, 241.7, 46.0], 32.0, "slide_title"),
        _slot(f"{p}_t02", "教学工作\n单击此处输入你的正文", [53.3, 111.9, 337.6, 114.4], 24.0, "card_body"),
        _slot(f"{p}_t04", "教学", [412.9, 214.1, 141.7, 55.7], 40.0),
        _slot(f"{p}_t14", "越努力 · 越幸运", [34.5, 506.4, 90.9, 20.6], 11.0, "footer"),
    ]}


def _sci_toc5_contract() -> dict:
    return {
        "slide_size_pt": [960.0, 540.0],
        "mode": "scientific",
        "chapters": ["研究背景", "材料设计", "工艺路线", "性能验证", "总结展望"],
        "chapter_count": 5,
        "slide_scenes": SCI_TOC5_SCENES,
        "slides": [
            {"slide": 1, "slots": []},
            {"slide": 2, "slots": [
                _slot("s02_t00", "一", [297.6, 165.5, 70.3, 43.6], 30.0, "single_char"),
                _slot("s02_t01", "个人基本情况", [392.6, 166.1, 265.9, 43.6], 30.0),
                _slot("s02_t05", "二", [297.6, 267.0, 70.3, 43.6], 30.0, "single_char"),
                _slot("s02_t06", "个人业绩情况", [392.1, 267.1, 265.9, 43.6], 30.0),
            ]},
            {"slide": 3, "slots": [
                _slot("s03_t00", "一", [188.1, 217.0, 113.7, 65.4], 48.0, "single_char"),
                _slot("s03_t01", "个人基本情况", [341.8, 216.5, 430.1, 72.7], 54.0),
            ]},
            _sci_toc5_content(4),
            {"slide": 5, "slots": [_slot("s05_t00", "二", [188.1, 217.0, 113.7, 65.4], 48.0, "single_char")]},
            _sci_toc5_content(6),
            {"slide": 7, "slots": []},
            _sci_toc5_content(8),
            {"slide": 9, "slots": []},
            _sci_toc5_content(10),
            {"slide": 11, "slots": []},
            _sci_toc5_content(12),
            {"slide": 13, "slots": []},
        ],
    }


def _flag_toc3_contract() -> dict:
    def content(slide: int, title: str) -> dict:
        p = f"s{slide:02d}"
        return {"slide": slide, "slots": [
            _slot(f"{p}_t00", title, [274.4, 19.4, 411.0, 46.0], 32.0, "slide_title"),
            _slot(f"{p}_t02", "XXXXX", [65.0, 201.5, 192.0, 29.0], 20.0),
        ]}

    slide8 = content(8, "08.xxxxxx")
    slide8["slots"] += [
        _slot("s08_t01", "xxxxx", [353.3, 85.2, 253.3, 29.0], 24.0, "slide_title"),
        _slot("s08_t03", "01", [183.6, 144.2, 104.0, 65.0], 36.0, "section_num"),
        _slot("s08_t05", "02", [382.9, 144.2, 104.0, 65.0], 36.0, "section_num"),
        _slot("s08_t07", "03", [582.3, 144.2, 104.0, 65.0], 36.0, "section_num"),
        _slot("s08_t09", "04", [781.6, 144.2, 104.0, 65.0], 36.0, "section_num"),
    ]
    toc = {"slide": 2, "slots": [
        _slot(f"s02_t0{i + 2}", f"0{i + 1}", [82.3 + 224 * i, 232.2, 129.9, 65.9], 36.0, "section_num") for i in range(4)
    ]}
    dividers = [
        {"slide": s, "slots": [_slot(f"s{s:02d}_t00", n, [278.4, -35.0, 403.2, 326.4], 199.0, "section_num")]}
        for s, n in ((3, "03"), (5, "01"), (7, "02"))
    ]
    return {
        "slide_size_pt": [960.0, 540.0],
        "mode": "flagship_3d",
        "chapters": ["行业痛点", "核心技术", "商业落地"],
        "chapter_count": 3,
        "slide_scenes": _scenes(
            "cover", "toc", "section_divider", "pain_points", "section_divider", "tech_architecture",
            "section_divider", "business_model", "closing",
        ),
        "slides": [{"slide": 1, "slots": []}, toc, *dividers, content(4, "02.XXXXX"), content(6, "16.创新点四"), slide8,
                   {"slide": 9, "slots": []}],
    }


def _sci_charts_slide(slide: int, title: str) -> dict:
    p = f"s{slide:02d}"
    return {"slide": slide, "slots": [
        _slot(f"{p}_t00", title, [67.3, 6.0, 211.7, 31.5], 20.0, "slide_title"),
        _slot(f"{p}_t01", "研究内容", [497.5, 6.0, 95.3, 31.5], 20.0, "slide_title"),
        _slot(f"{p}_t02", "研究进展", [616.2, 6.0, 95.3, 31.5], 20.0, "slide_title"),
        _slot(f"{p}_t03", "困难及问题", [724.1, 6.2, 115.5, 31.5], 20.0, "slide_title"),
        _slot(f"{p}_t04", "研究计划", [854.1, 6.0, 95.3, 31.5], 20.0, "slide_title"),
        _slot(f"{p}_t05", "请输入您的表格标题", [548.9, 88.7, 202.8, 33.9], 20.0, "slide_title"),
    ]}


def _sci_charts_contract() -> dict:
    return {
        "slide_size_pt": [960.0, 540.0],
        "chapters": ["市场现状", "竞品对比", "应用成效"],
        "chapter_count": 3,
        "slide_scenes": _scenes("cover", "toc", "market_charts", "comparison_table", "experimental_results", "closing"),
        "slides": [
            {"slide": 1, "slots": []},
            {"slide": 2, "slots": [_slot("s02_t00", "1", [436.2, 154.8, 37.0, 50.9], 36.0, "section_num")]},
            _sci_charts_slide(3, "2.2 研究内容二"),
            _sci_charts_slide(4, "2.2 研究内容二"),
            _sci_charts_slide(5, "2.3 研究内容三"),
            {"slide": 6, "slots": []},
        ],
    }


# ---- classify_number ---------------------------------------------------------------------------------------------

@pytest.mark.parametrize("text, family, value, width, wrap, sep", [
    ("01", "arabic", 1, 2, "{}", ""),
    ("1", "arabic", 1, 1, "{}", ""),
    ("1.", "arabic", 1, 1, "{}", "."),
    ("03、", "arabic", 3, 2, "{}", "、"),
    ("2)", "arabic", 2, 1, "{}", ")"),
    ("一", "cn", 1, 1, "{}", ""),
    ("一、", "cn", 1, 1, "{}", "、"),
    ("十二", "cn", 12, 1, "{}", ""),
    ("二十一", "cn", 21, 1, "{}", ""),
    ("壹", "cn_cap", 1, 1, "{}", ""),
    ("拾贰", "cn_cap", 12, 1, "{}", ""),
    ("PART 01", "arabic", 1, 2, "PART {}", ""),
    ("Part1", "arabic", 1, 1, "Part{}", ""),
    ("PART\n02", "arabic", 2, 2, "PART {}", ""),
    ("CHAPTER 2", "arabic", 2, 1, "CHAPTER {}", ""),
    ("NO.3", "arabic", 3, 1, "NO.{}", ""),
    ("第一章", "cn", 1, 1, "第{}章", ""),
    ("第二部分", "cn", 2, 1, "第{}部分", ""),
    ("第3节", "arabic", 3, 1, "第{}节", ""),
    ("第壹篇", "cn_cap", 1, 1, "第{}篇", ""),
    ("（一）", "cn", 1, 1, "（{}）", ""),
    ("(2)", "arabic", 2, 1, "({})", ""),
    ("①", "circled", 1, 1, "{}", ""),
    ("⑳", "circled", 20, 1, "{}", ""),
    ("❷", "circled_neg", 2, 1, "{}", ""),
    ("➂", "circled_sans", 3, 1, "{}", ""),
    ("Ⅲ", "roman", 3, 1, "{}", ""),
    ("ⅳ", "roman_lower", 4, 1, "{}", ""),
    ("PART II", "roman_ascii", 2, 1, "PART {}", ""),
    ("IV.", "roman_ascii", 4, 1, "{}", "."),
    ("PART ONE", "en_word", 1, 1, "PART {}", ""),
    ("Chapter Two", "en_word_title", 2, 1, "Chapter {}", ""),
    ("０２", "arabic", 2, 2, "{}", ""),
    ("  05  ", "arabic", 5, 2, "{}", ""),
])
def test_classify_number_styles(text, family, value, width, wrap, sep):
    m = classify_number(text)
    assert m is not None, text
    assert (m.style.family, m.value, m.style.width, m.style.wrap, m.style.sep) == (family, value, width, wrap, sep)


@pytest.mark.parametrize("text", [
    None, "", "  ", "一流学科", "三维重建", "3D打印", "2024年", "5G", "2024", "00", "0", "100", "XXXXX", "XX", "X",
    "II", "VI", "NOV", "CHI", "NO ONE", "PARTI", "一二", "一十一", "Ⅰ Ⅱ", "IIII", "PART", "CHAPTER", "研究背景",
    "88.5 %", "12,345,678", "50%", "4.2",
])
def test_classify_number_rejects_non_labels(text):
    assert classify_number(text) is None


# ---- numeral / format_number / renumber_label --------------------------------------------------------------------

@pytest.mark.parametrize("k, family, width, out", [
    (3, "arabic", 2, "03"), (12, "arabic", 2, "12"), (3, "arabic", 1, "3"),
    (1, "cn", 1, "一"), (10, "cn", 1, "十"), (12, "cn", 1, "十二"), (20, "cn", 1, "二十"), (21, "cn", 1, "二十一"),
    (2, "cn_cap", 1, "贰"), (11, "cn_cap", 1, "拾壹"),
    (3, "circled", 1, "③"), (21, "circled", 1, "㉑"), (50, "circled", 1, "㊿"),
    (11, "circled_neg", 1, "⓫"), (4, "circled_sans_neg", 1, "➍"),
    (4, "roman", 1, "Ⅳ"), (13, "roman", 1, "XIII"), (2, "roman_lower", 1, "ⅱ"),
    (9, "roman_ascii", 1, "IX"), (14, "roman_ascii_lower", 1, "xiv"),
    (3, "en_word", 1, "THREE"), (3, "en_word_title", 1, "Three"), (3, "en_word_lower", 1, "three"),
])
def test_numeral(k, family, width, out):
    assert numeral(k, family, width) == out


@pytest.mark.parametrize("k, family", [
    (0, "arabic"), (-1, "cn"), (51, "circled"), (11, "circled_sans"), (100, "cn"), (21, "en_word"), (1, "bogus"),
    ("x", "arabic"),
])
def test_numeral_unwritable(k, family):
    assert numeral(k, family) is None


@pytest.mark.parametrize("label, k, out", [
    ("PART 01", 2, "PART 02"), ("第一章", 3, "第三章"), ("（一）", 4, "（四）"), ("1.", 5, "5."), ("①", 2, "②"),
    ("壹", 3, "叁"), ("Part1", 10, "Part10"), ("PART ONE", 4, "PART FOUR"), ("IV.", 2, "II."), ("01", 12, "12"),
])
def test_format_number_keeps_style(label, k, out):
    assert format_number(k, classify_number(label).style) == out


def test_format_number_accepts_dict_style_and_rejects_garbage():
    st = NumStyle("cn", 1, "第{}章", " ")
    assert format_number(2, st.as_dict()) == "第二章 "
    assert NumStyle.from_dict(st.as_dict()) == st
    assert format_number(2, {"family": "nope"}) is None
    assert format_number(2, None) is None
    assert format_number(0, st) is None


def test_renumber_label():
    assert renumber_label("  02 ", 3) == "  03 "
    assert renumber_label("二", 5) == "五"
    assert renumber_label("研究背景", 1) is None
    assert renumber_label("⑳", 21) == "㉑"
    assert renumber_label("➀", 11) is None  # past the last glyph of the family


@pytest.mark.parametrize("label", ["01", "1.", "一、", "壹", "PART 01", "第二部分", "（三）", "②", "Ⅳ", "PART IV", "Chapter Two"])
def test_classify_format_round_trip(label):
    m = classify_number(label)
    assert format_number(m.value, m.style) == label


# ---- split_title_prefix ------------------------------------------------------------------------------------------

@pytest.mark.parametrize("text, kind, value, rest, prefix", [
    ("2.3.1 研究内容", "d.d", (2, 3, 1), "研究内容", "2.3.1 "),
    ("2.2 研究内容二", "d.d", (2, 2), "研究内容二", "2.2 "),
    ("1.1项目背景与研究现状", "d.d", (1, 1), "项目背景与研究现状", "1.1"),
    ("2.1 大模型训练", "d.d", (2, 1), "大模型训练", "2.1 "),
    ("2.1 分析方法", "d.d", (2, 1), "分析方法", "2.1 "),
    ("1.1 Background", "d.d", (1, 1), "Background", "1.1 "),
    ("02.XXXXX", "chapter", 2, "XXXXX", "02."),
    ("16.创新点四", "chapter", 16, "创新点四", "16."),
    ("五、预期成果", "chapter", 5, "预期成果", "五、"),
    ("一、大数据背景", "chapter", 1, "大数据背景", "一、"),
    ("第一章 绪论", "chapter", 1, "绪论", "第一章 "),
    ("第二节：研究方法", "chapter", 2, "研究方法", "第二节："),
    ("PART 02 研究方法", "chapter", 2, "研究方法", "PART 02 "),
    ("PART 01研究背景", "chapter", 1, "研究背景", "PART 01"),
    ("Chapter Two: Methods", "chapter", 2, "Methods", "Chapter Two: "),
    ("（一）研究背景", "chapter", 1, "研究背景", "（一）"),
    ("①研究背景", "chapter", 1, "研究背景", "①"),
    ("II. 研究方法", "chapter", 2, "研究方法", "II. "),
    ("  三、研究方案", "chapter", 3, "研究方案", "  三、"),
])
def test_split_title_prefix_kinds(text, kind, value, rest, prefix):
    tp = split_title_prefix(text)
    assert tp is not None, text
    assert (tp.kind, tp.value, tp.rest, tp.prefix) == (kind, value, rest, prefix)
    assert tp.prefix + tp.rest == text


def test_split_title_prefix_styles():
    assert split_title_prefix("一、项目背景与研究内容 ——研究内容").style == NumStyle("cn", 1, "{}", "、")
    assert split_title_prefix("02.XXXXX").style == NumStyle("arabic", 2, "{}", ".")
    assert split_title_prefix("第一章 绪论").style == NumStyle("cn", 1, "第{}章", " ")
    assert split_title_prefix("2.2 研究内容二").style == NumStyle("arabic", 1, "{}", " ")


def test_bare_prefix_needs_bare_deck_style():
    assert split_title_prefix("4 研究结果1：MYSM1缺失") is None
    tp = split_title_prefix("4 研究结果1：MYSM1缺失", allow_bare=True)
    assert (tp.kind, tp.value, tp.rest) == ("bare", 4, "研究结果1：MYSM1缺失")
    tp = split_title_prefix("01 项目简介", allow_bare=True)
    assert (tp.kind, tp.value, tp.style) == ("bare", 1, NumStyle("arabic", 2, "{}", " "))
    assert split_title_prefix("01 大数据平台", allow_bare=True).rest == "大数据平台"
    assert split_title_prefix("2 个人业绩", allow_bare=True).rest == "个人业绩"


@pytest.mark.parametrize("text", [
    "1.5倍性能提升", "3.5亿用户覆盖", "0.5mm级精度", "3 大优势", "5G网络建设", "5G…", "3D打印技术", "2024年工作总结",
    "一流学科建设", "三维重建方法", "12,345,678", "88.5 %", "2.0时代", "1.0 版本", "1.2.3.4 多级编号", "4.95 我国茶叶",
    "60 mph", "1.5 倍提升", "2.5D封装", "10%增长", "5 个案例", "3:00 开会", "1:30", "二维码扫码", "十大成果", "X.XXXX",
    "PARTI 研究", "NO.1 产品", "一、", "02.", "2.2 ",
])
def test_split_title_prefix_leaves_quantities_alone(text):
    assert split_title_prefix(text, allow_bare=True) is None
    assert split_title_prefix(text, "2.2 研究内容二", 5, allow_bare=True) is None
    assert split_title_prefix(text, "01 项目简介", 5, allow_bare=True) is None


def test_template_guard():
    # the template slot itself must carry a prefix
    assert split_title_prefix("一、研究背景", "研究背景", 3) is None
    assert split_title_prefix("一、研究背景", "", 3) is None
    assert split_title_prefix("一、研究背景", "五、预期成果", 3).rest == "研究背景"
    # any prefix kind may be stripped against a prefixed template, except bare
    assert split_title_prefix("1.2 研究方法", "一、项目背景", 3).value == (1, 2)
    assert split_title_prefix("1 研究背景", "一、项目背景", 3) is None
    assert split_title_prefix("1 研究背景", "01 项目简介", 3, allow_bare=True).value == 1
    assert split_title_prefix("1 研究背景", "1 基本信息", 3) is None  # bare template unseen without allow_bare


def test_chapter_bound():
    assert split_title_prefix("16.创新点四", None, 3) is None
    assert split_title_prefix("16.创新点四").value == 16
    assert split_title_prefix("4.1 研究结论", "2.2 研究内容二", 3) is None
    assert split_title_prefix("3.1 研究结论", "2.2 研究内容二", 3).value == (3, 1)
    assert split_title_prefix("一、研究背景", "五、预期成果", 0) is None
    # a filler copying the template's own prefix is stripped whatever its value
    assert split_title_prefix("16.行业痛点", "16.创新点四", 3).rest == "行业痛点"
    assert split_title_prefix("17.行业痛点", "16.创新点四", 3) is None


# ---- title prefix policy -----------------------------------------------------------------------------------------

def test_title_prefix_policy_regressions():
    flag = title_prefix_plan(["02.XXXXX", "16.创新点四", "08.xxxxxx"], 3)
    assert (flag["policy"], flag["share"], flag["example"]) == ("chapter", 1.0, "01.")
    assert flag["style"] == NumStyle("arabic", 2, "{}", ".").as_dict()

    sci = title_prefix_plan(["一、项目背景与研究内容 ——研究内容", "一、项目背景与研究内容 ——项目背景", "后续图表补充",
                             "五、预期成果与风险分析——成果形式及考核指标"], 3)
    assert (sci["policy"], sci["share"], sci["example"]) == ("chapter", 0.75, "一、")

    charts = title_prefix_plan(["2.2 研究内容二", "2.2 研究内容二", "2.3 研究内容三"], 3)
    assert (charts["policy"], charts["example"]) == ("chapter_section", "1.1 ")

    assert title_prefix_policy(["带动就业", "科研成果", "技术报告"], 3) == "none"


def test_title_prefix_policy_thresholds_and_overrides():
    assert title_prefix_policy(["一、甲", "乙"], 3) == "chapter"  # P = 0.5
    assert title_prefix_policy(["一、甲", "乙", "丙"], 3) == "none"
    assert title_prefix_policy(["一、甲", "二、乙"], 0) == "none"
    assert title_prefix_policy([], 3) == "none"
    assert title_prefix_policy([None, "  "], 3) == "none"
    assert title_prefix_policy(["甲", "乙"], 3, explicit="chapter_section") == "chapter_section"
    assert title_prefix_policy(["一、甲", "二、乙"], 3, explicit="none") == "none"
    assert title_prefix_policy(["一、甲", "二、乙"], 3, explicit="bogus") == "chapter"
    # d.d majority decides between chapter and chapter_section
    assert title_prefix_policy(["2.1 甲", "2.2 乙", "一、丙"], 3) == "chapter_section"
    assert title_prefix_policy(["一、甲", "二、乙", "2.1 丙"], 3) == "chapter"
    # bare prefixes count only in a bare-digit deck
    assert title_prefix_policy(["01 项目简介", "02 研究内容", "总结"], 3) == "none"
    assert title_prefix_policy(["01 项目简介", "02 研究内容", "总结"], 3, allow_bare=True) == "chapter"
    plan = title_prefix_plan(["甲", "乙"], 3, explicit="chapter", default_style=NumStyle("cn", 1, "{}", "、"))
    assert plan["example"] == "一、"


# ---- format_title_prefix / normalize_title_prefix ----------------------------------------------------------------

def test_format_title_prefix():
    assert format_title_prefix(2, None, "chapter", NumStyle("arabic", 2, "{}", ".")) == "02."
    assert format_title_prefix(2) == "02."
    assert format_title_prefix(2, None, "chapter", NumStyle("cn", 1, "{}", "、")) == "二、"
    assert format_title_prefix(3, None, "chapter", NumStyle("cn", 1, "第{}章", " ")) == "第三章 "
    assert format_title_prefix(2, None, "chapter", NumStyle("arabic", 2, "{}", " ")) == "02 "
    assert format_title_prefix(2, None, "chapter", NumStyle("cn", 1, "{}", "")) == "二 "
    assert format_title_prefix(2, 3, "chapter_section") == "2.3 "
    assert format_title_prefix(2, 3, "chapter_section", NumStyle("arabic", 1, "{}", "")) == "2.3"
    assert format_title_prefix(2, 3, "chapter_section", {"family": "arabic", "width": 1, "wrap": "{}", "sep": " "}) == "2.3 "
    assert format_title_prefix(2, 3, "none") == ""
    assert format_title_prefix(None, 3, "chapter") == ""
    assert format_title_prefix(0, 3, "chapter") == ""


def test_normalize_title_prefix():
    cn_style = NumStyle("cn", 1, "{}", "、")
    d2 = NumStyle("arabic", 2, "{}", ".")
    sec = NumStyle("arabic", 1, "{}", " ")
    # flag_toc3: filler copied the template example; the page is chapter 2
    assert normalize_title_prefix("02.核心技术", 2, policy="chapter", style=d2, template_text="16.创新点四", n_chapters=3) \
        == "02.核心技术"
    assert normalize_title_prefix("16.核心技术", 2, policy="chapter", style=d2, template_text="16.创新点四", n_chapters=3) \
        == "02.核心技术"
    assert normalize_title_prefix("核心技术", 2, policy="chapter", style=d2, template_text="16.创新点四", n_chapters=3) \
        == "02.核心技术"
    # sci_toc3: wrong value '一、' on chapter 2
    assert normalize_title_prefix("一、方法设计", 2, policy="chapter", style=cn_style,
                                  template_text="一、项目背景与研究内容 ——研究内容", n_chapters=3) == "二、方法设计"
    # sci_charts d.d titles follow k.j
    assert normalize_title_prefix("2.2 市场规模", 1, j=1, policy="chapter_section", style=sec,
                                  template_text="2.2 研究内容二", n_chapters=3) == "1.1 市场规模"
    # policy none strips template-style prefixes
    assert normalize_title_prefix("01.行业痛点", 1, policy="none", template_text="02.XXXXX", n_chapters=3) == "行业痛点"
    # quantities are content, never prefixes
    assert normalize_title_prefix("1.5倍性能提升", 1, j=2, policy="chapter_section", style=sec,
                                  template_text="2.2 研究内容二", n_chapters=3) == "1.2 1.5倍性能提升"
    assert normalize_title_prefix("1.5倍性能提升", 1, policy="none", template_text="2.2 研究内容二", n_chapters=3) \
        == "1.5倍性能提升"
    assert normalize_title_prefix("3 大优势", 3, policy="none", template_text="01 项目简介", n_chapters=3,
                                  allow_bare=True) == "3 大优势"
    # unprefixed template slot: only a prefix naming this very page is stripped
    assert normalize_title_prefix("一、研究背景", 1, policy="chapter", style=cn_style, template_text="研究背景",
                                  n_chapters=3) == "一、研究背景"
    assert normalize_title_prefix("二、研究背景", 1, policy="chapter", style=cn_style, template_text="研究背景",
                                  n_chapters=3) == "一、二、研究背景"
    assert normalize_title_prefix("1.2 研究背景", 1, j=2, policy="chapter_section", style=sec, template_text=None,
                                  n_chapters=3) == "1.2 研究背景"
    # a page without a chapter gets no prefix
    assert normalize_title_prefix("02.行业痛点", None, policy="chapter", style=d2, template_text="02.XXXXX",
                                  n_chapters=3) == "行业痛点"
    assert normalize_title_prefix(None, 1, policy="chapter", style=d2) == "01."


@pytest.mark.parametrize("text", [
    "三、四线城市下沉市场分析", "一、二期工程进展对比", "1、2号机组运行对比", "Ⅲ期临床试验结果", "Ⅱ型糖尿病患者获益",
    "ⅲ期研究", "2 型糖尿病研究进展", "1 号线运营", "Ⅲ 期临床试验", "一、二、三产业融合发展", "1、2、3步走",
])
def test_enumerations_phases_and_types_are_content_not_prefixes(text):
    # numbers inside 1..n_chapters that read as tiers, phases or types: only a prefix may go in front of them
    assert split_title_prefix(text, allow_bare=True) is None
    for tpl in ("01.市场分析", "一、市场分析", "01 市场分析", text):
        assert split_title_prefix(text, tpl, 4, allow_bare=True) is None, (text, tpl)
    d2, cn_style, bare = NumStyle("arabic", 2, "{}", "."), NumStyle("cn", 1, "{}", "、"), NumStyle("arabic", 2, "{}", " ")
    for k in (1, 2, 3):
        assert normalize_title_prefix(text, k, policy="chapter", style=d2, template_text="01.市场分析",
                                      n_chapters=4) == f"0{k}.{text}"
        assert normalize_title_prefix(text, k, policy="chapter", style=cn_style, template_text="一、市场分析",
                                      n_chapters=4) == f"{'一二三'[k - 1]}、{text}"
        assert normalize_title_prefix(text, k, policy="chapter", style=bare, template_text="01 市场分析",
                                      n_chapters=4, allow_bare=True) == f"0{k} {text}"


def test_normalize_strips_only_the_decks_own_prefix():
    # review R4: kind must match the template prefix, and the value must be this page's chapter (or the prefix is
    # written in exactly the template's style, or is the template's example copied)
    d2 = NumStyle("arabic", 2, "{}", ".")
    sec = NumStyle("arabic", 1, "{}", " ")
    tpl = "02.活动背景介绍"
    for title in ("3.8妇女节活动策划", "2.14情人节营销复盘", "3.15晚会舆情分析"):
        for k in (2, 3):
            assert normalize_title_prefix(title, k, policy="chapter", style=d2, template_text=tpl, n_chapters=4) \
                == f"0{k}.{title}", (title, k)
    # other style, other value: content
    assert normalize_title_prefix("一、产业概况", 3, policy="chapter", style=d2, template_text=tpl, n_chapters=4) \
        == "03.一、产业概况"
    # other style, this page's value: the filler's chapter prefix
    assert normalize_title_prefix("三、产业概况", 3, policy="chapter", style=d2, template_text=tpl, n_chapters=4) \
        == "03.产业概况"
    # the template's style with a stale number: the deck's prefix
    assert normalize_title_prefix("04.产业概况", 3, policy="chapter", style=d2, template_text=tpl, n_chapters=4) \
        == "03.产业概况"
    # d.d template: a glued d.d must name this section, a spaced one of this chapter is a prefix
    assert normalize_title_prefix("2.14情人节", 2, j=1, policy="chapter_section", style=sec,
                                  template_text="2.1 研究内容", n_chapters=3) == "2.1 2.14情人节"
    assert normalize_title_prefix("2.1情人节", 2, j=1, policy="chapter_section", style=sec,
                                  template_text="2.1 研究内容", n_chapters=3) == "2.1 情人节"
    assert normalize_title_prefix("2.3 研究方法", 2, j=2, policy="chapter_section", style=sec,
                                  template_text="1.1 研究内容", n_chapters=3) == "2.2 研究方法"
    assert normalize_title_prefix("3.3 研究方法", 2, j=2, policy="chapter_section", style=sec,
                                  template_text="1.1研究内容", n_chapters=3) == "2.2 3.3 研究方法"
    # policy none: only the deck's own prefixes are dropped
    assert normalize_title_prefix("3.8妇女节活动策划", 1, policy="none", template_text=tpl, n_chapters=4) \
        == "3.8妇女节活动策划"


def test_separated_glyph_and_title_words_still_split():
    assert split_title_prefix("Ⅳ. 结论").rest == "结论"
    assert split_title_prefix("Ⅳ 结论").rest == "结论"
    assert split_title_prefix("二、三大优势").rest == "三大优势"  # a counter, not a tier: '三大优势' is the title
    assert split_title_prefix("二、3DGS 核心架构").rest == "3DGS 核心架构"
    assert split_title_prefix("2.1 期刊综述").rest == "期刊综述"
    assert split_title_prefix("3 线上推广", allow_bare=True).rest == "线上推广"
    assert split_title_prefix("第Ⅲ章研究方法").rest == "研究方法"


# ---- chapter_index_by_slide --------------------------------------------------------------------------------------

def test_chapter_index_from_dividers():
    idx = chapter_index_by_slide(_sci_toc5_contract())
    assert idx["source"] == "dividers"
    assert idx["n_chapters"] == 5
    assert idx["by_slide"] == {1: None, 2: None, 3: 1, 4: 1, 5: 2, 6: 2, 7: 3, 8: 3, 9: 4, 10: 4, 11: 5, 12: 5, 13: None}
    assert idx["section_by_slide"][4] == 1 and idx["section_by_slide"][3] is None
    assert idx["warnings"] == []


def test_chapter_index_sections_count_within_chapter():
    c = {"chapters": ["甲", "乙"], "slide_scenes": _scenes(
        "cover", "toc", "section_divider", "pain_points", "market_charts", "section_divider", "tech_architecture",
        "closing")}
    idx = chapter_index_by_slide(c)
    assert idx["by_slide"] == {1: None, 2: None, 3: 1, 4: 1, 5: 1, 6: 2, 7: 2, 8: None}
    assert idx["section_by_slide"] == {1: None, 2: None, 3: None, 4: 1, 5: 2, 6: None, 7: 1, 8: None}


def test_chapter_index_content_before_first_divider_is_unassigned():
    c = {"chapters": ["甲"], "slide_scenes": _scenes("cover", "pain_points", "section_divider", "market_charts")}
    assert chapter_index_by_slide(c)["by_slide"] == {1: None, 2: None, 3: 1, 4: 1}


def test_chapter_index_warns_when_dividers_missing():
    c = {"chapters": ["a", "b", "c", "d", "e"], "slide_scenes": _scenes(
        "cover", "toc", "section_divider", "pain_points", "section_divider", "market_charts", "section_divider",
        "tech_architecture", "closing")}
    idx = chapter_index_by_slide(c)
    assert idx["source"] == "dividers"
    assert [w["code"] for w in idx["warnings"]] == ["dividers_missing"]
    assert "5" in idx["warnings"][0]["msg"] and "3" in idx["warnings"][0]["msg"]
    assert idx["by_slide"][8] == 3


def test_chapter_index_extra_dividers_get_no_chapter():
    c = {"chapter_count": 2, "slide_scenes": _scenes(
        "section_divider", "pain_points", "section_divider", "market_charts", "section_divider", "tech_architecture")}
    idx = chapter_index_by_slide(c)
    assert idx["by_slide"] == {1: 1, 2: 1, 3: 2, 4: 2, 5: None, 6: None}
    assert [w["code"] for w in idx["warnings"]] == ["dividers_extra"]


def test_chapter_index_never_splits_evenly():
    assert chapter_index_by_slide(_sci_charts_contract()) is None
    assert chapter_index_by_slide({}) is None
    assert chapter_index_by_slide(None) is None
    assert chapter_index_by_slide({"chapters": ["a"], "slide_scenes": _scenes("cover", "pain_points")}) is None


def _outline_contract() -> dict:
    # outline page 5 (a divider) could not be placed: dividers alone would be off by one after it
    c = _sci_toc5_contract()
    c["slides"] = c["slides"][:8]
    c["chapters"] = ["研究背景", "材料设计", "工艺路线"]
    c["chapter_count"] = 3
    c["slide_scenes"] = _scenes("cover", "toc", "section_divider", "pain_points", "tech_architecture",
                                "section_divider", "process_workflow", "closing")
    c["outline"] = {
        "chapters": ["研究背景", "材料设计", "工艺路线"],
        "page_map": {"1": 1, "2": 2, "3": 3, "4": 4, "5": None, "6": 5, "7": 6, "8": 7, "9": 8},
        "pages": [
            {"scene": "cover"}, {"scene": "toc"},
            {"scene": "section_divider", "chapter": 1}, {"scene": "pain_points", "chapter": 1},
            {"scene": "section_divider", "chapter": 2}, {"scene": "tech_architecture", "chapter": "材料设计"},
            {"scene": "section_divider", "chapter": 3}, {"scene": "process_workflow"},
            {"scene": "closing"},
        ],
    }
    return c


def test_chapter_index_from_outline():
    c = _outline_contract()
    idx = chapter_index_by_slide(c)
    assert idx["source"] == "outline"
    assert idx["n_chapters"] == 3
    assert idx["by_slide"] == {1: None, 2: None, 3: 1, 4: 1, 5: 2, 6: 3, 7: 3, 8: None}
    assert idx["section_by_slide"] == {1: None, 2: None, 3: None, 4: 1, 5: 1, 6: None, 7: 1, 8: None}
    # the divider walk on the same deck would put slide 5 in chapter 1: the outline wins
    del c["outline"]
    assert chapter_index_by_slide(c)["by_slide"][5] == 1


def test_chapter_index_outline_without_page_map_is_one_to_one():
    c = {"chapters": ["甲", "乙"], "slide_scenes": _scenes("cover", "pain_points", "market_charts"),
         "outline": {"chapters": ["甲", "乙"], "pages": [
             {"scene": "cover"}, {"scene": "pain_points", "chapter": 1}, {"scene": "market_charts", "chapter": "2"}]}}
    idx = chapter_index_by_slide(c)
    assert idx["source"] == "outline"
    assert idx["by_slide"] == {1: None, 2: 1, 3: 2}


def test_chapter_index_outline_without_chapters_falls_back_to_dividers():
    c = _sci_toc5_contract()
    c["chapters"] = []
    c["outline"] = {"pages": [{"scene": "cover"}, {"scene": "pain_points", "chapter": 1}], "chapters": []}
    idx = chapter_index_by_slide(c)
    assert idx["source"] == "dividers"
    assert idx["n_chapters"] == 5  # chapter_count


def test_chapter_index_spec_override():
    idx = chapter_index_by_slide(_sci_toc5_contract(), {"slides": {"4": {"chapter": 3}, "6": {"chapter": "x"}}})
    assert idx["by_slide"][4] == 3 and idx["by_slide"][6] == 2
    assert idx["overridden"] == [4]
    only_spec = chapter_index_by_slide(_sci_charts_contract(), {"slides": {"3": {"chapter": 1}, "5": {"chapter": 3}}})
    assert only_spec["source"] == "spec"
    assert only_spec["by_slide"][3] == 1 and only_spec["by_slide"][4] is None and only_spec["by_slide"][5] == 3
    assert only_spec["section_by_slide"][5] == 1


# ---- content titles and badges -----------------------------------------------------------------------------------

def test_content_title_slot_prefers_widest_header_title():
    assert content_title_slot(_sci_charts_slide(3, "2.2 研究内容二"))["slot_id"] == "s03_t00"
    assert content_title_slot(_sci_toc5_content(4))["slot_id"] == "s04_t01"


def test_content_title_slot_fallback_and_merged_cluster():
    slide = {"slots": [
        _slot("s01_t00", "研究结果", [15.0, 18.0, 400.0, 40.0], None, "card_body"),
        _slot("s01_t01", "正文", [15.0, 200.0, 400.0, 40.0], 14.0, "card_body"),
    ]}
    assert content_title_slot(slide)["slot_id"] == "s01_t00"
    merged = {
        "slots": [
            _slot("s02_t00", "研", [80.0, 20.0, 40.0, 40.0], 32.0, "slide_title"),
            _slot("s02_t01", "究", [120.0, 20.0, 60.0, 40.0], 32.0, "slide_title"),
        ],
        "char_clusters": [{"cluster_kind": "merged_title", "lead_slot_id": "s02_t00", "member_slot_ids": ["s02_t00", "s02_t01"]}],
    }
    assert content_title_slot(merged)["slot_id"] == "s02_t00"
    assert content_title_slot({"slots": [_slot("a", "01", [10, 10, 300, 40], 32.0, "slide_title")]}) is None
    assert content_title_slot({}) is None


def test_detect_content_badges_sci_toc5():
    c = _sci_toc5_contract()
    badges = detect_content_badges(c, chapter_index_by_slide(c))
    assert [(b["slide"], b["slot_id"], b["reason"], b["chapter"], b["new_text"]) for b in badges] == [
        (4, "s04_t00", "beside_title", 1, "一"),
        (6, "s06_t00", "beside_title", 2, "二"),
        (8, "s08_t00", "beside_title", 3, "三"),
        (10, "s10_t00", "beside_title", 4, "四"),
        (12, "s12_t00", "beside_title", 5, "五"),
    ]
    assert badges[0]["value"] == 2 and badges[0]["title_slot_id"] == "s04_t01"
    assert badges[0]["style"] == {"family": "cn", "width": 1, "wrap": "{}", "sep": ""}
    # without a chapter index the badge is still found but nothing is proposed
    bare = detect_content_badges(c)
    assert len(bare) == 5 and all(b["chapter"] is None and b["new_text"] is None for b in bare)


def test_enumerations_and_kpis_are_not_badges():
    assert detect_content_badges(_flag_toc3_contract(), chapter_index_by_slide(_flag_toc3_contract())) == []
    kpi = {
        "slide_scenes": _scenes("market_charts"),
        "slides": [{"slide": 1, "slots": [
            _slot("s03_t00", "带动就业", [367.7, 7.4, 224.7, 65.4], 48.0, "slide_title"),
            _slot("s03_t10", "50", [515.3, 418.6, 79.1, 26.7], 20.0, "section_num"),
            _slot("s03_t11", "80", [717.9, 395.2, 79.1, 26.7], 20.0, "section_num"),
            _slot("s03_t12", "30", [127.7, 442.9, 79.1, 26.7], 20.0, "section_num"),
            _slot("s03_t13", "40", [316.9, 433.7, 79.1, 26.7], 20.0, "section_num"),
        ]}],
    }
    assert detect_content_badges(kpi) == []
    # a header row of step numbers is an enumeration even in the header band
    row = {"slides": [{"slide": 1, "slots": [
        _slot("t", "流程", [300.0, 10.0, 300.0, 40.0], 28.0, "slide_title"),
        _slot("a", "01", [40.0, 60.0, 40.0, 30.0], 20.0, "section_num"),
        _slot("b", "02", [140.0, 60.0, 40.0, 30.0], 20.0, "section_num"),
    ]}]}
    assert detect_content_badges(row) == []


def _header_page(*extra: dict) -> dict:
    return {
        "slide_size_pt": [960.0, 540.0],
        "chapters": ["甲", "乙", "丙"],
        "slide_scenes": _scenes("cover", "section_divider", "section_divider", "pain_points"),
        "slides": [{"slide": 4, "slots": [
            _slot("s04_t01", "研究进展", [140.0, 30.0, 400.0, 46.0], 32.0, "slide_title"), *extra]}],
    }


def test_badge_beside_above_and_header_band():
    c = _header_page(_slot("s04_t00", "02", [40.0, 30.0, 90.0, 46.0], 32.0, "section_num"))
    (b,) = detect_content_badges(c, chapter_index_by_slide(c))
    assert (b["reason"], b["chapter"], b["new_text"]) == ("beside_title", 2, "02")
    c = _header_page(_slot("s04_t00", "PART 01", [140.0, 8.0, 120.0, 22.0], 18.0))
    (b,) = detect_content_badges(c, chapter_index_by_slide(c))
    assert (b["reason"], b["new_text"]) == ("above_title", "PART 02")
    c = _header_page(_slot("s04_t00", "①", [700.0, 20.0, 50.0, 50.0], 30.0))
    (b,) = detect_content_badges(c, chapter_index_by_slide(c))
    assert (b["reason"], b["new_text"]) == ("header_band", "②")


def test_small_page_number_footer_and_body_numbers_are_not_badges():
    c = _header_page(
        _slot("pg", "5", [900.0, 20.0, 20.0, 14.0], 10.0),               # header-band page number: too small
        _slot("ft", "03", [40.0, 20.0, 60.0, 40.0], 30.0, "footer"),     # footer role
        _slot("body", "二", [400.0, 300.0, 60.0, 60.0], 40.0),           # body glyph, far from the title
    )
    assert detect_content_badges(c, chapter_index_by_slide(c)) == []


def test_badges_skip_structural_pages():
    c = _sci_toc5_contract()
    assert {b["slide"] for b in detect_content_badges(c)} == {4, 6, 8, 10, 12}


# ---- plan_deck_numbering -----------------------------------------------------------------------------------------

def test_plan_deck_numbering_sci_toc5():
    plan = plan_deck_numbering(_sci_toc5_contract())
    json.dumps(plan, ensure_ascii=False)
    assert plan["source"] == "dividers" and plan["n_chapters"] == 5
    assert plan["chapter_by_slide"]["4"] == 1 and plan["chapter_by_slide"]["12"] == 5
    assert plan["title_prefix"] == "none"
    assert plan["content_titles"] == {"4": "s04_t01", "6": "s06_t01", "8": "s08_t01", "10": "s10_t01", "12": "s12_t01"}
    assert [b["new_text"] for b in plan["badges"]] == ["一", "二", "三", "四", "五"]
    assert plan["note"]


def test_plan_deck_numbering_flag_toc3():
    plan = plan_deck_numbering(_flag_toc3_contract())
    assert (plan["title_prefix"], plan["title_example"], plan["allow_bare_prefix"]) == ("chapter", "01.", True)
    assert plan["title_style"] == {"family": "arabic", "width": 2, "wrap": "{}", "sep": "."}
    assert {k: v["prefix"] for k, v in plan["title_prefixes"].items()} == {"4": "02.", "6": "16.", "8": "08."}
    assert plan["title_prefixes"]["6"]["rest"] == "创新点四"
    assert plan["badges"] == []
    assert "01." in plan["note"]


def test_plan_deck_numbering_without_chapter_index_writes_nothing():
    plan = plan_deck_numbering(_sci_charts_contract())
    assert plan["source"] is None and plan["chapter_by_slide"] == {}
    assert plan["title_prefix"] == "none" and plan["title_prefix_source"] == "no_chapter_index"
    assert {k: v["kind"] for k, v in plan["title_prefixes"].items()} == {"3": "d.d", "4": "d.d", "5": "d.d"}
    # even an explicit policy cannot number pages whose chapter is unknown
    assert plan_deck_numbering(_sci_charts_contract(), title_prefix="chapter")["title_prefix"] == "none"


def test_plan_deck_numbering_explicit_policy_sources():
    c = _flag_toc3_contract()
    assert plan_deck_numbering(c, title_prefix="none")["title_prefix"] == "none"
    assert plan_deck_numbering(c, spec={"numbering": {"title_prefix": "chapter_section"}})["title_prefix"] == "chapter_section"
    c["outline"] = {"title_prefix": "none", "pages": []}
    assert plan_deck_numbering(c)["title_prefix"] == "none"


def test_plan_deck_numbering_mode_default_style():
    c = _sci_toc5_contract()
    plan = plan_deck_numbering(c, title_prefix="chapter")
    assert plan["title_example"] == "一、"  # scientific default when the template titles carry no prefix
    c["mode"] = "flagship_3d"
    assert plan_deck_numbering(c, title_prefix="chapter")["title_example"] == "01."


def test_plan_deck_numbering_empty_contract():
    plan = plan_deck_numbering(None)
    assert plan["source"] is None and plan["badges"] == [] and plan["title_prefix"] == "none"


def test_module_imports_no_engine_files():
    src = open(cn.__file__, encoding="utf-8").read()
    for mod in ("slot_contract", "faithful_rewriter", "cli"):
        assert f"from .{mod}" not in src and f"import {mod}" not in src and f"openppt.{mod}" not in src

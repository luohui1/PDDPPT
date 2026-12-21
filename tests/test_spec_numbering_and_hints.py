"""Spec template S6: vendor-safe hints, guarded TOC number ownership, lit entries on highlight-TOC dividers,
sync-group kinds, side-navigation chrome, and the deck numbering block (chapter per slide, literal badges,
prefix-free title hints)."""
from __future__ import annotations

import json
from pathlib import Path

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
from pptx import Presentation
from pptx.util import Pt
import pytest

from openppt.rewriter.semantic_autobinder import chapter_sync_values
from openppt.rewriter.slot_contract import (
    MUST_FILL_MARK,
    build_spec_template,
    echo_unsafe,
    extract_slot_contract,
    plan_toc_items,
)
from openppt.scene_bank.scene_validator import measure_page_facts

REGRESS = Path("D:/Flies/claude/s/485506883877/scratchpad/regress2")


def _slot(sid: str, text: str, box: list[float], pt: float | None, role: str = "card_title", **kw) -> dict:
    d = {"slot_id": sid, "text": text, "box_pt": box, "max_pt": pt, "role_hint": role}
    d.update(kw)
    return d


def _contract(slides: list[dict], scenes: list[tuple[int, str]] | None, chapters: list[str] | None = None) -> dict:
    c: dict = {"mode": "scientific", "slide_size_pt": [960, 540], "sync_groups": [], "slides": slides}
    if scenes is not None:
        c["slide_scenes"] = [{"slide": n, "target_scene": sc} for n, sc in scenes]
    if chapters:
        c["chapters"] = chapters
    return c


def _hint_text(val) -> str:
    return json.dumps(val, ensure_ascii=False)


# ---- 1. hints never echo vendor text or the agreed fictional values -----------------------------------------------

def test_echo_unsafe_catches_vendors_credit_lines_and_fictional_values_only() -> None:
    assert echo_unsafe("主讲人：半刻不晚")
    assert echo_unsafe("：慧灵PPT演示")
    assert echo_unsafe("职场PPT比赛设计案例")  # a pure credit line
    assert echo_unsafe("汇报人：张三") and echo_unsafe("示例大学计算机学院")
    assert not echo_unsafe("公众号运营方案")  # 公众号 is a vendor mark only in shape names
    assert not echo_unsafe("智慧灵活的调度")
    assert not echo_unsafe("研究背景") and not echo_unsafe("")


def test_vendor_and_fictional_template_text_becomes_a_must_fill_marker() -> None:
    cover = {"slide": 1, "slots": [
        _slot("s01_a", "半刻不晚团队PPT比赛设计案例", [200, 180, 560, 60], 36, "cover_title"),
        _slot("s01_b", "主讲人：半刻不晚", [380, 300, 200, 24], 14, "cover_meta"),
        _slot("s01_c", "汇报人：张三", [380, 330, 200, 24], 14, "cover_meta"),
        _slot("s01_d", "：慧灵\n：教学科研型副教授", [380, 360, 200, 60], 14, "cover_meta",
              paragraphs=["：慧灵", "：教学科研型副教授"]),
        _slot("s01_e", "公众号运营方案", [380, 430, 200, 24], 14, "cover_meta"),
        _slot("s01_f", "某个被清洗过的值", [380, 460, 200, 24], 14, "cover_meta", brand_scrubbed=True),
    ]}
    closing = {"slide": 2, "slots": [
        _slot("s02_a", "谢谢", [300, 220, 360, 80], 54, "closing_title"),
        _slot("s02_f", "制作PPT就找半刻不晚", [700, 510, 200, 20], 10, "footer"),
    ]}
    c = _contract([cover, closing], [(1, "cover"), (2, "closing")])
    c["sync_groups"] = [{
        "group_id": "sync_01", "kind": "footer", "order_index": 1, "sample_text": "制作PPT就找半刻不晚",
        "orig_u": 9.0, "budget_u": [6.0, 10.0], "toc_slot_id": None,
        "occurrences": [{"slide": 2, "slot_id": "s02_f"}],
    }]
    tpl = build_spec_template(c)
    s1 = tpl["slides"]["1"]
    slots = s1["slots"]
    assert slots["s01_a"].endswith(f"{MUST_FILL_MARK}封面主标题>")
    assert slots["s01_b"].endswith(f"{MUST_FILL_MARK}主讲人>")  # the field keeps its own label
    assert slots["s01_c"].endswith(f"{MUST_FILL_MARK}汇报人>")
    assert slots["s01_d"][0].endswith(">") and MUST_FILL_MARK in slots["s01_d"][0]
    assert slots["s01_d"][1].endswith("：教学科研型副教授")  # the clean line keeps its example
    assert slots["s01_e"].endswith("公众号运营方案")
    assert MUST_FILL_MARK in slots["s01_f"]  # the brand scrubber flagged it
    assert set(s1["must_fill"]) == {"s01_a", "s01_b", "s01_c", "s01_d", "s01_f"} and s1["_must_fill"]
    # The budget tag survives, so the outline check still reads the cap.
    assert slots["s01_b"].startswith("[") and "1行<=" in slots["s01_b"]
    blob = _hint_text(tpl["slides"]) + _hint_text(tpl["sync_groups"])
    for leaked in ("半刻不晚", "慧灵", "张三", "比赛设计案例"):
        assert leaked not in blob
    assert tpl["must_fill_sync"] == ["sync_01"] and MUST_FILL_MARK in tpl["sync_groups"]["sync_01"]
    # A marker left in place is a leak the rewrite audit reports (vendor marks are audited by the shared lexicon).
    assert MUST_FILL_MARK in tpl["extra_forbidden"]


def test_regress_sci_toc5_cover_and_closing_hints_have_no_vendor_text() -> None:
    p = REGRESS / "sci_toc5" / "contract.json"
    if not p.is_file():
        pytest.skip("regress2 fixture not present")
    tpl = build_spec_template(json.loads(p.read_text(encoding="utf-8")))
    assert "慧灵" not in _hint_text(tpl["slides"])
    assert tpl["slides"]["1"]["must_fill"] and tpl["slides"]["13"]["must_fill"]


# ---- 2a. guarded TOC number ownership --------------------------------------------------------------------------

def _flag_toc3_page() -> list[dict]:
    """25-蓝色模板 s2: four numbers above four titles; each number box reaches 24 pt into the next column."""
    slots = [_slot("t00", "目录", [316.8, 31.8, 326.4, 100.4], 72, "toc_fixed"),
             _slot("t01", "contents", [340.4, 110.1, 279.2, 33.9], 20, "toc_fixed")]
    for i, (nx, ex) in enumerate(((82.3, 69.2), (306.0, 295.2), (529.8, 519.8), (753.5, 740.0))):
        slots.append(_slot(f"t{2 + i:02d}", f"0{i + 1}", [nx, 232.2, 129.9, 65.9], 36, "section_num"))
        slots.append(_slot(f"s{i}", "XXXXX", [ex - 1.6, 303.0, 159.3, 20.9], 10))
        slots.append(_slot(f"e{i}", "输入标题", [ex, 273.5, 159.3, 42.1], 28))
    return slots


def test_toc_numbers_follow_their_entry_offset_not_the_neighbour() -> None:
    slots = _flag_toc3_page()
    roles = {s["slot_id"]: s["role_hint"] for s in slots}
    plan = plan_toc_items(slots, roles, 3)
    assert plan["keep"] == ["e0", "e1", "e2"]
    assert plan["renumber"] == {"t02": 1, "t03": 2, "t04": 3}  # was {t02: 2, t03: 3}: '01' read as entry 2's
    assert "t05" in plan["hide"] and "t04" not in plan["hide"]
    plan4 = plan_toc_items(slots, roles, 4)
    assert plan4["renumber"] == {"t02": 1, "t03": 2, "t04": 3, "t05": 4}


# ---- 2b. lit entry of a highlight-TOC divider ---------------------------------------------------------------------

def _z202_divider(lit_row: int) -> list[dict]:
    """Z-202 highlight-TOC divider: the current chapter's row is 36 pt / 52 pt high, the others 24 pt / 37 pt."""
    rows = [(154.8, 155.5), (234.7, 235.0), (311.4, 313.5), (390.2, 392.7)]
    slots = [_slot("toc", "目录", [141.8, 239.9, 147.8, 81.7], 60, "toc_fixed"),
             _slot("cnt", "CONTENTS", [140.4, 322.3, 150.7, 39.7], 26, "toc_fixed")]
    for i, (ny, ey) in enumerate(rows):
        lit = i == lit_row
        slots.append(_slot(f"n{i}", str(i + 1), [436.0, ny, 36.0, 55.7 if lit else 46.0], 40 if lit else 32, "section_num"))
        slots.append(_slot(f"e{i}", f"章节标题{i + 1}", [472.2, ey, 270.0 if lit else 205.0, 51.9 if lit else 37.0],
                           36 if lit else 24))
    return slots


@pytest.mark.parametrize("lit_row", [0, 2])
def test_highlighted_entry_of_a_toc_divider_stays_an_entry(lit_row: int) -> None:
    slots = _z202_divider(lit_row)
    roles = {s["slot_id"]: s["role_hint"] for s in slots}
    plan = plan_toc_items(slots, roles, 3)
    assert plan["items"] == 4
    assert plan["keep"] == ["e0", "e1", "e2"] and plan["dropped"] == ["e3"]
    assert plan["renumber"] == {"n0": 1, "n1": 2, "n2": 3}
    assert plan["lit"] == [f"e{lit_row}"] and plan["lit_rank"] == lit_row + 1
    assert plan_toc_items(slots, roles, 4)["renumber"] == {"n0": 1, "n1": 2, "n2": 3, "n3": 4}


def test_a_bigger_heading_without_a_number_is_not_a_lit_entry() -> None:
    slots = [s for s in _z202_divider(1) if s["slot_id"] not in ("e1", "n1")]
    slots.append(_slot("hd", "汇报提纲", [472.2, 222.0, 200.0, 51.9], 36))  # on the grid, aligned, no number
    roles = {s["slot_id"]: s["role_hint"] for s in slots}
    plan = plan_toc_items(slots, roles, 3)
    assert "hd" not in plan["keep"] + plan["dropped"] and "lit" not in plan


def test_spec_fills_the_lit_row_and_warns_when_it_is_the_wrong_chapter() -> None:
    def divider(no: int, lit_row: int) -> dict:
        return {"slide": no, "slots": [
            {**s, "slot_id": f"s{no:02d}_{s['slot_id']}"} for s in _z202_divider(lit_row)
        ]}

    tpl = build_spec_template(_contract(
        [{"slide": 1, "slots": [_slot("s01_a", "标题", [200, 200, 560, 80], 44, "cover_title")]},
         divider(2, 0), divider(3, 0)],
        [(1, "cover"), (2, "section_divider"), (3, "section_divider")],
        ["研究背景", "材料设计", "工艺路线"],
    ))
    first, second = tpl["slides"]["2"], tpl["slides"]["3"]
    assert first["slots"]["s02_e0"] == "研究背景" and first["slots"]["s02_n2"] == "3"
    assert {"s02_e3", "s02_n3"} <= set(first["hide_slots"])
    assert "高亮" not in first.get("_toc", "")
    assert "第 1 项" in second["_toc"] and "第 2 章" in second["_toc"]  # chapter 2 on a page lit at row 1


# ---- 2c. sync-group kinds, side navigation ----------------------------------------------------------------------

def _box(slide, x, y, w, h, text, pt):
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tb.text_frame.text = text
    for r in tb.text_frame.paragraphs[0].runs:
        r.font.size = Pt(pt)
    return tb


def _deck(path: Path, build) -> Path:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    blank = prs.slide_layouts[6]
    build(prs, blank)
    prs.save(str(path))
    return path


TABS = ["研究背景", "研究方法", "实验结果", "总结展望"]


def _tabs_and_footer(prs, blank) -> None:
    cover = prs.slides.add_slide(blank)
    _box(cover, 200, 200, 560, 80, "项目汇报标题", 44)
    toc = prs.slides.add_slide(blank)
    _box(toc, 100, 220, 160, 80, "目录", 48)
    for i, t in enumerate(TABS):
        _box(toc, 480, 120 + i * 80, 260, 40, t, 24)
    _box(toc, 380, 505, 200, 20, "越努力越幸运", 10)
    for p in range(4):
        s = prs.slides.add_slide(blank)
        for i, t in enumerate(TABS):
            _box(s, 300 + i * 130, 20, 120, 24, t, 12)
        _box(s, 60, 120, 500, 40, f"第{p + 1}页的标题内容", 28)
        _box(s, 380, 505, 200, 20, "越努力越幸运", 10)
    end = prs.slides.add_slide(blank)
    _box(end, 300, 220, 360, 80, "谢谢观看", 54)


def test_footer_on_the_toc_page_is_not_a_toc_entry_and_only_nav_gets_chapters(tmp_path: Path) -> None:
    c = extract_slot_contract(_deck(tmp_path / "tabs.pptx", _tabs_and_footer))
    kinds = {g["sample_text"]: g for g in c["sync_groups"]}
    assert [kinds[t]["kind"] for t in TABS] == ["nav"] * 4
    assert all(kinds[t]["toc_slot_id"] for t in TABS) and [kinds[t]["nav_index"] for t in TABS] == [1, 2, 3, 4]
    foot = kinds["越努力越幸运"]
    assert foot["kind"] == "footer" and foot["toc_slot_id"] is None and "nav_index" not in foot
    tpl = build_spec_template(c)
    assert "目录与导航" not in tpl["sync_groups"][foot["group_id"]] and "页脚" in tpl["sync_groups"][foot["group_id"]]
    assert "目录与导航第1项" in tpl["sync_groups"][kinds["研究背景"]["group_id"]]
    values = chapter_sync_values(c["sync_groups"], ["市场", "方案", "成效", "规划"])
    assert foot["group_id"] not in values
    assert [values[kinds[t]["group_id"]] for t in TABS] == ["市场", "方案", "成效", "规划"]


NAV = ["文献基本信息", "背景与意义", "策略及方法", "实验数据分析", "结论及讨论"]


def _side_nav(prs, blank) -> None:
    cover = prs.slides.add_slide(blank)
    _box(cover, 200, 200, 560, 80, "文献汇报", 44)
    toc = prs.slides.add_slide(blank)
    _box(toc, 100, 220, 160, 80, "目录", 48)
    for i, t in enumerate(NAV):  # TOC entries sit where the nav column sits on the other pages
        _box(toc, 0, 31 + i * 54, 170, 41, t, 16)
    for p in range(6):
        s = prs.slides.add_slide(blank)
        for i, t in enumerate(NAV):
            _box(s, 0, 31 + i * 54, 170, 41, t, 20 if i == p % 5 else 16)
        for k in range(3):
            _box(s, 260 + k * 220, 300, 200, 30, f"要点{p}{k}", 18)
    end = prs.slides.add_slide(blank)
    _box(end, 300, 220, 360, 80, "谢谢", 54)


def test_left_navigation_column_is_chrome_not_cards(tmp_path: Path) -> None:
    c = extract_slot_contract(_deck(tmp_path / "side.pptx", _side_nav))
    by_no = {int(s["slide"]): s for s in c["slides"]}
    for no in range(3, 9):
        nav = [x for x in by_no[no]["slots"] if x["box_pt"][0] < 1.0]
        assert len(nav) == 5 and all(x["role_hint"] == "nav_tab" and x.get("side_nav") for x in nav)
        assert measure_page_facts(by_no[no])["items"] == 3  # the three cards, not the five nav labels
    toc_entries = [x for x in by_no[2]["slots"] if x["box_pt"][0] < 1.0]
    assert toc_entries and not any(x.get("side_nav") for x in toc_entries)
    groups = {g["sample_text"]: g for g in c["sync_groups"]}
    assert all(groups[t]["kind"] == "nav" for t in NAV)
    assert len(groups[NAV[0]]["slide_span"]) >= 6  # alike content pages still count one by one


# ---- 2d. deck numbering in the spec ----------------------------------------------------------------------------

def _content(no: int, badge: str, title: str) -> dict:
    return {"slide": no, "slots": [
        _slot(f"s{no:02d}_b", badge, [60, 38, 48, 48], 32, "single_char", single_char=True),
        _slot(f"s{no:02d}_t", title, [120, 40, 400, 44], 32, "slide_title"),
        _slot(f"s{no:02d}_x", "正文内容示例文字", [120, 160, 600, 200], 16, "card_body"),
    ]}


def _divider(no: int, num: str) -> dict:
    return {"slide": no, "slots": [
        _slot(f"s{no:02d}_a", num, [400, 170, 160, 110], 96, "section_num"),
        _slot(f"s{no:02d}_c", "章节名称", [330, 300, 300, 50], 32, "slide_title"),
    ]}


def _numbered_deck() -> dict:
    slides = [
        {"slide": 1, "slots": [_slot("s01_a", "标题", [200, 200, 560, 80], 44, "cover_title")]},
        _divider(2, "一"), _content(3, "二", "02.XXXXX"),
        _divider(4, "一"), _content(5, "二", "02.XXXXX"),
        {"slide": 6, "slots": [_slot("s06_a", "谢谢", [300, 220, 360, 80], 54, "closing_title")]},
    ]
    return _contract(
        slides,
        [(1, "cover"), (2, "section_divider"), (3, "general_layout"), (4, "section_divider"), (5, "general_layout"),
         (6, "closing")],
        ["研究背景", "材料设计"],
    )


def test_spec_carries_chapters_literal_badges_and_prefix_free_titles() -> None:
    c = _numbered_deck()
    tpl = build_spec_template(c)
    num = tpl["numbering"]
    assert num["chapter_by_slide"] == {"2": 1, "3": 1, "4": 2, "5": 2}
    assert num["style"] == "cn" and num["title_prefix_policy"] == "chapter" == num["title_prefix"]
    assert num["source"] == "dividers"
    assert tpl["slides"]["3"]["_chapter_no"] == 1 and tpl["slides"]["5"]["_chapter_no"] == 2
    assert "第 2 章「材料设计」" in tpl["slides"]["5"]["_chapter"]
    assert tpl["slides"]["3"]["slots"]["s03_b"] == "一" and tpl["slides"]["5"]["slots"]["s05_b"] == "二"
    assert {"slide": 3, "slot_id": "s03_b", "text": "二", "new_text": "一"} in num["badges"]
    assert num["content_titles"] == {"3": "s03_t", "5": "s05_t"}
    # Title example without the template's '02.', cap cut by the '01.' the engine adds.
    plain = build_spec_template({**c, "slide_scenes": []})  # no chapter index: the old hint
    assert "numbering" not in plain
    old_hint, new_hint = plain["slides"]["5"]["slots"]["s05_t"], tpl["slides"]["5"]["slots"]["s05_t"]
    assert old_hint.endswith("02.XXXXX") and new_hint.endswith("] XXXXX")
    cap = lambda h: int(h.split("<=")[1].split("字")[0])  # noqa: E731
    assert cap(new_hint) == cap(old_hint) - 2
    # Dividers keep numbering 1..n in the template's own style.
    assert tpl["slides"]["4"]["slots"]["s04_a"] == "二" and tpl["slides"]["4"]["slots"]["s04_c"] == "材料设计"


def test_divider_chapter_comes_from_the_outline() -> None:
    c = _numbered_deck()
    c["chapters"] = ["研究背景", "材料设计", "工艺路线"]
    c["outline"] = {
        "chapters": ["研究背景", "材料设计", "工艺路线"],
        "page_map": {str(i): i for i in range(1, 7)},
        "pages": [
            {"scene": "cover"}, {"scene": "section_divider", "chapter": 1}, {"scene": "general_layout", "chapter": 1},
            {"scene": "section_divider", "chapter": 3}, {"scene": "general_layout", "chapter": 3}, {"scene": "closing"},
        ],
    }
    tpl = build_spec_template(c)
    assert tpl["numbering"]["source"] == "outline"
    second_div = tpl["slides"]["4"]
    assert second_div["slots"]["s04_a"] == "三" and second_div["slots"]["s04_c"] == "工艺路线"
    assert second_div["_chapter_no"] == 3 and tpl["slides"]["5"]["slots"]["s05_b"] == "三"


def test_regress_flag_toc3_toc_reads_01_02_03() -> None:
    p = REGRESS / "flag_toc3" / "contract.json"
    if not p.is_file():
        pytest.skip("regress2 fixture not present")
    tpl = build_spec_template(json.loads(p.read_text(encoding="utf-8")))
    toc = tpl["slides"]["2"]
    assert [toc["slots"][k] for k in ("s02_t02", "s02_t03", "s02_t04")] == ["01", "02", "03"]
    assert "s02_t05" in toc["hide_slots"] and "s02_t04" not in toc["hide_slots"]
    assert toc["drop_entries"]["numbers"] == {"s02_t02": 1, "s02_t03": 2, "s02_t04": 3}

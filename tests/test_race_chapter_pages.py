"""TOC / chapter-divider pages: real-layout divider judgement, anchor preference, TOC entry alignment and
chapter numbering in the spec template, and the gap report of `assemble`."""
from __future__ import annotations

from pathlib import Path

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
from pptx import Presentation
from pptx.util import Pt

from openppt.cli import _chapter_page_report
from openppt.rewriter.slot_contract import build_spec_template, plan_toc_items, renumber_chapter_token
from openppt.scene_bank.scene_validator import (
    apply_chapter_geometry,
    divider_geometry_ok,
    divider_structure_ok,
    prefer_structure_complete,
    record_template_geometry,
    slide_meta_satisfies_scene,
    verify_contract_scene_structures,
)

SIZE = (960.0, 540.0)


def _slot(sid: str, text: str, box: list[float], pt: float, role: str = "card_title") -> dict:
    return {"slot_id": sid, "text": text, "box_pt": box, "max_pt": pt, "role_hint": role}


def _photo(idx: int, box: list[float]) -> dict:
    return {"pic_idx": idx, "role": "content_photo", "box_pt": box, "area_pt2": box[2] * box[3]}


# ---- divider judgement -------------------------------------------------------------------------------------------

def test_content_page_under_a_chapter_header_bar_is_not_a_divider() -> None:
    # "一、项目背景" at 33 pt in the top band over three photos (the 智灾先锋 P3 case).
    page = {
        "slots": [
            _slot("t0", "一、项目背景", [56, 38, 222, 40], 33, "slide_title"),
            _slot("t1", "矿井外因火灾：外来火源引起的火灾", [113, 132, 807, 38], 25, "card_body"),
            _slot("t2", "明火点", [61, 418, 208, 46], 32),
        ],
        "replaceable_pics": [_photo(0, [60, 190, 260, 200]), _photo(1, [350, 190, 260, 200]), _photo(2, [640, 190, 260, 200])],
    }
    assert divider_geometry_ok(page, SIZE) is False
    page["replaceable_pics"] = []
    assert divider_geometry_ok(page, SIZE) is False  # still a header-bar title, no chapter mark


def test_giant_number_or_centred_title_is_a_divider() -> None:
    big_no = {"slots": [_slot("a", "01", [400, 180, 160, 120], 96), _slot("b", "项目背景", [360, 320, 240, 50], 32)]}
    assert divider_geometry_ok(big_no, SIZE) is True
    centred = {"slots": [_slot("a", "研究背景", [300, 210, 360, 70], 48), _slot("b", "Background", [380, 290, 200, 30], 18)]}
    assert divider_geometry_ok(centred, SIZE) is True
    assert divider_geometry_ok({"slots": [_slot("a", "研究背景", [0, 0, 0, 0], 0)]}, SIZE) is None


def test_flagship_content_label_needs_a_giant_chapter_mark() -> None:
    base = {"hdr": "项目背景", "n_t": 3, "u_sum": 20, "max_pt": 33, "buckets": {"heading": 1}}
    assert slide_meta_satisfies_scene({**base, "scene": "market_overview"}, "section_divider") is False
    assert slide_meta_satisfies_scene(
        {**base, "scene": "market_overview", "buckets": {"giant": 1}}, "section_divider"
    ) is True
    gallery = {**base, "scene": "section_divider", "pic": 15}
    assert slide_meta_satisfies_scene(gallery, "section_divider") is False
    assert slide_meta_satisfies_scene({**gallery, "buckets": {"giant": 1}}, "section_divider") is True


def test_measured_layout_verdict_overrides_the_metadata() -> None:
    meta = {"hdr": "01", "n_t": 2, "u_sum": 6, "max_pt": 96, "scene": "section_divider", "buckets": {"giant": 1}}
    assert slide_meta_satisfies_scene(meta, "section_divider") is True
    assert slide_meta_satisfies_scene({**meta, "div_geo_ok": False}, "section_divider") is False


def test_chapter_bar_with_vertical_bar_is_a_content_title() -> None:
    assert divider_structure_ok({"hdr": "项目背景┃解决人力资源短缺", "n_t": 3, "u_sum": 30}) is False


def _deck_with_divider_and_content(path: Path) -> None:
    prs = Presentation()
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    tb = s1.shapes.add_textbox(Pt(380), Pt(190), Pt(200), Pt(120))
    tb.text_frame.text = "01"
    tb.text_frame.paragraphs[0].runs[0].font.size = Pt(96)
    tb2 = s1.shapes.add_textbox(Pt(330), Pt(330), Pt(300), Pt(50))
    tb2.text_frame.text = "项目背景"
    tb2.text_frame.paragraphs[0].runs[0].font.size = Pt(32)
    s2 = prs.slides.add_slide(blank)
    hd = s2.shapes.add_textbox(Pt(40), Pt(30), Pt(300), Pt(44))
    hd.text_frame.text = "一、项目背景"
    hd.text_frame.paragraphs[0].runs[0].font.size = Pt(30)
    body = s2.shapes.add_textbox(Pt(60), Pt(140), Pt(800), Pt(200))
    body.text_frame.text = "高原电网线路长、环境恶劣，人工巡检效率低且风险高。"
    body.text_frame.paragraphs[0].runs[0].font.size = Pt(20)
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    prs.save(str(path))


def test_template_geometry_is_measured_once_and_applied_to_the_bank(tmp_path: Path) -> None:
    deck = tmp_path / "t.pptx"
    _deck_with_divider_and_content(deck)
    verdicts = record_template_geometry(deck, "x/t.pptx", cache_root=tmp_path)
    assert verdicts == {1: True, 2: False}
    assert (tmp_path / "chapter_page_geometry.json").is_file()
    bank = {"decks": [{"rel": "x/t.pptx", "slides": [{"p": 1}, {"p": 2}, {"p": 3}]}]}
    apply_chapter_geometry(bank, tmp_path)
    slides = bank["decks"][0]["slides"]
    assert slides[0]["div_geo_ok"] is True and slides[1]["div_geo_ok"] is False and "div_geo_ok" not in slides[2]
    # A vault sub-root resolves to the same store.
    bank2 = {"decks": [{"rel": "x/t.pptx", "slides": [{"p": 2}]}]}
    (tmp_path / "ms_cool").mkdir()
    apply_chapter_geometry(bank2, tmp_path / "ms_cool")
    assert bank2["decks"][0]["slides"][0]["div_geo_ok"] is False


def test_anchor_pool_keeps_decks_that_have_the_requested_chapter_pages() -> None:
    div = {"hdr": "01", "n_t": 2, "u_sum": 6, "max_pt": 96, "scene": "section_divider", "buckets": {"giant": 1}}
    has = {"name": "has", "slides": [div]}
    lacks = {"name": "lacks", "slides": [{"hdr": "市场", "n_t": 8, "u_sum": 300}]}
    cands = [(80.0, 3, lacks), (74.0, 3, has)]
    assert [c[2]["name"] for c in prefer_structure_complete(cands, ["section_divider"], "flagship_3d", 14.0)] == ["has"]
    assert prefer_structure_complete(cands, ["section_divider"], "flagship_3d", 3.0) == cands
    assert prefer_structure_complete(cands, ["pain_points"], "flagship_3d", 14.0) == cands


def test_assembled_divider_with_header_bar_layout_is_repairable() -> None:
    contract = {
        "slide_size_pt": [960, 540],
        "slide_scenes": [{"slide": 2, "target_scene": "section_divider"}],
        "slides": [
            {"slide": 1, "slots": []},
            {"slide": 2, "slots": [_slot("t0", "一、项目背景", [56, 38, 222, 40], 33), _slot("t1", "正文", [100, 200, 600, 40], 18)]},
            {"slide": 3, "slots": []},
        ],
    }
    issues = [i for i in verify_contract_scene_structures(contract) if i["slide"] == 2]
    assert issues and issues[0]["reason"] == "fake_section_divider" and issues[0]["basis"] == "layout"


# ---- TOC alignment and chapter numbering --------------------------------------------------------------------------

def test_chapter_number_keeps_its_style() -> None:
    assert renumber_chapter_token("01", 3) == "03"
    assert renumber_chapter_token("PART 01", 2) == "PART 02"
    assert renumber_chapter_token("壹", 2) == "贰"
    assert renumber_chapter_token("第一章", 2) == "第二章"
    assert renumber_chapter_token("1", 4) == "4"


def test_extra_toc_entries_are_hidden_with_their_numbers() -> None:
    slots = []
    for i in range(4):
        y = 150 + i * 80
        slots.append(_slot(f"n{i}", str(i + 1), [430, y, 36, 50], 36, "section_num"))
        slots.append(_slot(f"e{i}", f"章节{i + 1}", [474, y, 270, 42], 28))
    roles = {s["slot_id"]: s["role_hint"] for s in slots}
    plan = plan_toc_items(slots, roles, 3)
    assert plan["keep"] == ["e0", "e1", "e2"]
    assert set(plan["hide"]) == {"e3", "n3"}


def test_two_column_toc_keeps_one_column_for_few_chapters() -> None:
    slots = []
    for r in range(4):
        for c in range(2):
            slots.append(_slot(f"e{r}{c}", f"条目{r}{c}", [460 + c * 250, 100 + r * 115, 150, 40], 33))
    roles = {s["slot_id"]: "card_title" for s in slots}
    plan = plan_toc_items(slots, roles, 3)
    assert plan["keep"] == ["e00", "e10", "e20"]
    assert len(plan["hide"]) == 5


def test_spec_template_prefills_toc_and_divider_chapters() -> None:
    toc_slots = [_slot("s02_t0", "目录", [100, 220, 160, 80], 48, "toc_fixed")]
    for i in range(4):
        y = 150 + i * 80
        toc_slots.append(_slot(f"s02_n{i}", str(i + 1), [430, y, 36, 50], 36, "section_num"))
        toc_slots.append(_slot(f"s02_e{i}", f"章节{i + 1}", [474, y, 270, 42], 28))

    def divider(no: int) -> dict:
        return {"slide": no, "slots": [
            _slot(f"s0{no}_a", "01", [400, 170, 160, 110], 96, "section_num"),
            _slot(f"s0{no}_b", "项目背景", [330, 300, 300, 50], 32, "slide_title"),
        ]}

    contract = {
        "mode": "scientific",
        "slide_size_pt": [960, 540],
        "chapters": ["研究背景", "方法设计", "实验验证"],
        "slide_scenes": [
            {"slide": 1, "target_scene": "cover"}, {"slide": 2, "target_scene": "toc"},
            {"slide": 3, "target_scene": "section_divider"}, {"slide": 4, "target_scene": "section_divider"},
            {"slide": 5, "target_scene": "closing"},
        ],
        "slides": [
            {"slide": 1, "slots": [_slot("s01_a", "标题", [200, 200, 560, 80], 44, "cover_title")]},
            {"slide": 2, "slots": toc_slots},
            divider(3), divider(4),
            {"slide": 5, "slots": [_slot("s05_a", "谢谢", [300, 220, 360, 80], 54, "closing_title")]},
        ],
        "sync_groups": [],
    }
    tpl = build_spec_template(contract)
    toc = tpl["slides"]["2"]
    assert toc["slots"]["s02_e0"] == "研究背景" and toc["slots"]["s02_e2"] == "实验验证"
    assert {"s02_e3", "s02_n3"} <= set(toc["hide_slots"]) and "s02_e3" not in toc["slots"]
    assert "4 项" in toc["_toc"] and "3 章" in toc["_toc"]
    assert tpl["slides"]["3"]["slots"]["s03_a"] == "01" and tpl["slides"]["4"]["slots"]["s04_a"] == "02"
    assert tpl["slides"]["3"]["slots"]["s03_b"] == "研究背景" and tpl["slides"]["4"]["slots"]["s04_b"] == "方法设计"


def test_missing_chapter_pages_are_reported_up_front() -> None:
    plan = {"anchor_deck": {"name": "某母版"}}
    contract = {"slide_scenes": [{"slide": 1, "target_scene": "cover"}, {"slide": 2, "target_scene": "toc"}]}
    rep = _chapter_page_report(
        ["cover", "toc", "section_divider", "section_divider"], plan, contract, {"slides": {}}, "scientific", True, None
    )
    assert rep["missing"] == {"section_divider": 2}
    assert "章节过渡页" in rep["warning"] and "某母版" in rep["warning"]
    ok = _chapter_page_report(["cover", "toc"], plan, contract, {"slides": {}}, "scientific", True, None)
    assert "warning" not in ok


def test_dropped_toc_entry_takes_its_own_decoration_and_the_row_recentres() -> None:
    from openppt.rewriter.toc_entries import plan_entry_drop

    entries, shapes = [], []
    for i in range(4):
        x = 60 + i * 224
        entries.append((f"title{i}", (x, 273, 120, 30), i == 3))
        shapes.append((f"ring{i}", (x - 10, 190, 150, 150)))
        shapes.append((f"pedestal{i}", (x - 40, 360, 210, 60)))
    shapes.append(("heading", (330, 30, 300, 60)))  # "目录": no twin at the other entries
    shapes.append(("backdrop", (0, 340, 960, 200)))
    remove, shifts = plan_entry_drop(entries, shapes)
    assert set(remove) == {"ring3", "pedestal3"}
    moved = dict(shifts)
    assert set(moved) == {"title0", "title1", "title2", "ring0", "ring1", "ring2", "pedestal0", "pedestal1", "pedestal2"}
    assert abs(moved["ring0"] - 112.0) < 0.5  # half a pitch to the right


def test_divider_layout_reused_as_closing_hides_its_chapter_number() -> None:
    contract = {
        "mode": "scientific",
        "slide_size_pt": [960, 540],
        "slide_scenes": [{"slide": 1, "target_scene": "cover"}, {"slide": 2, "target_scene": "closing"}],
        "slides": [
            {"slide": 1, "slots": [_slot("s01_a", "标题", [200, 200, 560, 80], 44, "cover_title")]},
            {"slide": 2, "slots": [
                _slot("s02_a", "PART", [250, 160, 60, 20], 16),
                _slot("s02_b", "04", [250, 190, 120, 90], 60, "section_num"),
                _slot("s02_c", "研发团队与工作基础", [380, 200, 400, 60], 40, "slide_title"),
            ]},
        ],
        "sync_groups": [],
    }
    tpl = build_spec_template(contract)
    closing = tpl["slides"]["2"]
    assert {"s02_a", "s02_b"} <= set(closing["hide_slots"])
    assert "s02_c" in closing["slots"]


# ---- review round: real-template TOC shapes, prefixes, numbering ---------------------------------------------------

def test_arc_toc_numbers_follow_their_own_row() -> None:
    # Six entries on an arc; each number sits ~200 pt left of its title, closer to the next title than its own.
    slots, roles = [], {}
    for i in range(6):
        y = 60 + i * 72
        x = 520 + (40 if i in (2, 3) else 0)
        slots.append(_slot(f"n{i}", str(i + 1), [x - 210, y - 6, 40, 52], 30, "section_num"))
        slots.append(_slot(f"e{i}", f"章节{i + 1}", [x, y, 220, 40], 24))
    roles = {s["slot_id"]: s["role_hint"] for s in slots}
    plan = plan_toc_items(slots, roles, 3)
    assert plan["keep"] == ["e0", "e1", "e2"]
    assert set(plan["hide"]) == {"e3", "e4", "e5", "n3", "n4", "n5"}


def test_toc_entries_with_inherited_size_and_uneven_boxes_are_found() -> None:
    slots = []
    for i in range(5):
        h = 44 if i % 2 else 46
        slots.append({"slot_id": f"e{i}", "text": f"第{i + 1}部分内容", "box_pt": [480, 120 + i * 70, 300, h],
                      "max_pt": None if i in (0, 4) else 24, "role_hint": "card_body"})
    plan = plan_toc_items(slots, {s["slot_id"]: "card_body" for s in slots}, 3)
    assert plan is not None and plan["items"] == 5
    assert plan["keep"] == ["e0", "e1", "e2"] and plan["dropped"] == ["e3", "e4"]


def test_two_column_toc_renumbers_the_kept_entries() -> None:
    slots = []
    for r in range(3):
        for c in range(2):
            k = r * 2 + c + 1
            x = 120 + c * 400
            slots.append(_slot(f"n{r}{c}", f"0{k}", [x, 120 + r * 120, 50, 44], 32, "section_num"))
            slots.append(_slot(f"e{r}{c}", f"条目{k}", [x + 60, 124 + r * 120, 200, 36], 24))
    roles = {s["slot_id"]: s["role_hint"] for s in slots}
    plan = plan_toc_items(slots, roles, 3)
    assert plan["keep"] == ["e00", "e10", "e20"]
    assert plan["renumber"] == {"n00": 1, "n10": 2, "n20": 3}
    assert {"n01", "n11", "n21", "e01", "e11", "e21"} <= set(plan["hide"])


def test_chapter_prefix_needs_a_separator() -> None:
    from openppt.rewriter.slot_contract import _CHAPTER_TITLE_KICKER_RE, is_chapter_number_text

    for plain in ("一流学科建设", "十大亮点", "三维重建方法", "2.4 项目介绍"):
        assert _CHAPTER_TITLE_KICKER_RE.match(plain) is None, plain
    for kick in ("一、项目背景", "第十一章 总结", "第一部分 研究背景", "01. 背景", "PART 01 背景"):
        assert _CHAPTER_TITLE_KICKER_RE.match(kick) is not None, kick
    assert renumber_chapter_token("第十一章", 12) == "第十二章"
    assert renumber_chapter_token("第一部分", 2) == "第二部分"
    assert is_chapter_number_text("第一部分") and is_chapter_number_text("PART") and not is_chapter_number_text("一流学科")


def _contract_with(slides: list[dict], scenes: list[tuple[int, str]], chapters: list[str] | None = None) -> dict:
    c = {
        "mode": "scientific", "slide_size_pt": [960, 540], "sync_groups": [],
        "slide_scenes": [{"slide": n, "target_scene": sc} for n, sc in scenes], "slides": slides,
    }
    if chapters:
        c["chapters"] = chapters
    return c


def test_divider_renumbers_every_chapter_number_and_skips_number_titles() -> None:
    def divider(no: int) -> dict:
        return {"slide": no, "slots": [
            _slot(f"s0{no}_a", "01", [400, 120, 160, 110], 96, "section_num"),
            _slot(f"s0{no}_b", "PART 01", [400, 240, 160, 24], 14),
            _slot(f"s0{no}_c", "第一部分", [330, 280, 300, 70], 54),
            _slot(f"s0{no}_d", "研究背景", [330, 360, 300, 50], 36, "slide_title"),
        ]}

    tpl = build_spec_template(_contract_with(
        [{"slide": 1, "slots": [_slot("s01_a", "标题", [200, 200, 560, 80], 44, "cover_title")]}, divider(2), divider(3),
         {"slide": 4, "slots": [_slot("s04_a", "谢谢", [300, 220, 360, 80], 54, "closing_title")]}],
        [(1, "cover"), (2, "section_divider"), (3, "section_divider"), (4, "closing")],
        ["研究背景", "方法设计"],
    ))
    second = tpl["slides"]["3"]["slots"]
    assert second["s03_a"] == "02" and second["s03_b"] == "PART 02" and second["s03_c"] == "第二部分"
    assert second["s03_d"] == "方法设计"


def test_content_page_with_a_toc_nav_button_is_left_alone() -> None:
    slots = [_slot("s02_nav", "目录", [880, 10, 60, 20], 10, "nav_tab")]
    for i in range(4):
        slots.append(_slot(f"s02_c{i}", f"卡片{i + 1}", [60 + i * 220, 200, 180, 36], 22))
        slots.append(_slot(f"s02_b{i}", "正文内容正文内容", [60 + i * 220, 250, 180, 120], 14, "card_body"))
    tpl = build_spec_template(_contract_with(
        [{"slide": 1, "slots": [_slot("s01_a", "标题", [200, 200, 560, 80], 44, "cover_title")]}, {"slide": 2, "slots": slots},
         {"slide": 3, "slots": [_slot("s03_a", "谢谢", [300, 220, 360, 80], 54, "closing_title")]}],
        [(1, "cover"), (2, "pain_points"), (3, "closing")],
        ["甲", "乙", "丙"],
    ))
    page = tpl["slides"]["2"]
    assert "drop_entries" not in page and "_toc" not in page
    assert not any(v == "甲" for v in page["slots"].values())


def test_geometry_has_no_verdict_for_inherited_title_size_and_ignores_cutouts() -> None:
    inherited = {"slots": [
        {"slot_id": "a", "text": "研究背景", "box_pt": [250, 200, 460, 90], "max_pt": None},
        {"slot_id": "b", "text": "Background", "box_pt": [380, 300, 200, 24], "max_pt": 16},
    ]}
    assert divider_geometry_ok(inherited, SIZE) is None
    hero = {
        "slots": [_slot("a", "01", [400, 180, 160, 120], 96)],
        "replaceable_pics": [{**_photo(0, [40, 100, 300, 300]), "is_floating_hero": True},
                             {**_photo(1, [620, 100, 300, 300]), "is_cutout_sticker": True}],
    }
    assert divider_geometry_ok(hero, SIZE) is True


def test_old_rule_version_verdicts_are_ignored(tmp_path: Path) -> None:
    import json as _json

    (tmp_path / "chapter_page_geometry.json").write_text(
        _json.dumps({"x/t.pptx": {"sig": "1-1", "div": {"1": False}}}), encoding="utf-8"
    )
    bank = {"decks": [{"rel": "x/t.pptx", "slides": [{"p": 1}]}]}
    apply_chapter_geometry(bank, tmp_path)
    assert "div_geo_ok" not in bank["decks"][0]["slides"][0]


def test_missing_pages_counted_from_planner_gaps_with_default_scenes() -> None:
    plan = {"anchor_deck": {"name": "某母版"}, "assembly_policy": {"scene_gaps": [{"scene": "toc"}]}}
    contract = {"slide_scenes": [{"slide": 1, "target_scene": "cover"}]}
    rep = _chapter_page_report(None, plan, contract, {"slides": {}}, "scientific", True, None)
    assert rep["missing"] == {"toc": 1} and "目录页" in rep["warning"]


def test_entries_do_not_move_when_a_placeholder_inherits_its_position() -> None:
    from lxml import etree as ET
    from openppt.rewriter.toc_entries import shift_shapes_x

    ns = "http://schemas.openxmlformats.org/presentationml/2006/main"
    a = "http://schemas.openxmlformats.org/drawingml/2006/main"
    tree = ET.fromstring(
        f'<p:spTree xmlns:p="{ns}" xmlns:a="{a}">'
        '<p:sp><p:spPr><a:xfrm><a:off x="100" y="0"/><a:ext cx="10" cy="10"/></a:xfrm></p:spPr></p:sp>'
        '<p:sp><p:spPr/></p:sp></p:spTree>'
    )
    s1, s2 = list(tree)
    assert shift_shapes_x([(s1, 10.0), (s2, 10.0)], tree) == 0
    assert tree.find(f".//{{{a}}}off").get("x") == "100"


# ---- elastic TOC: numbers by page-wide side, drop + re-centre in any direction, clone missing entries ---------------

def test_numbers_follow_the_page_wide_side_even_when_closer_to_the_neighbour() -> None:
    # 2x3 grid, each number LEFT of its title; column-2 numbers sit 11 pt from column-1 titles, 16 pt from their own.
    slots = []
    for r in range(3):
        for c in range(2):
            if r == 2 and c == 0:
                continue
            x = 63 + c * 235
            slots.append(_slot(f"n{r}{c}", "壹贰叁肆伍"[len(slots) // 2], [x, 135 + r * 90, 44, 51], 36, "card_title"))
            slots.append(_slot(f"e{r}{c}", f"条目{r}{c}", [x + 61, 139 + r * 90, 163, 46], 32, "card_title"))
    roles = {s["slot_id"]: s["role_hint"] for s in slots}
    plan = plan_toc_items(slots, roles, 2)
    assert plan["keep"] == ["e00", "e10"]
    assert plan["renumber"] == {"n00": 1, "n10": 2}
    assert {"n01", "n11", "n21"} <= set(plan["hide"])


def test_wide_grid_keeps_its_first_row() -> None:
    slots = []
    for r in range(2):
        for c in range(3):
            slots.append(_slot(f"e{r}{c}", f"条目{r}{c}", [200 + c * 230, 300 + r * 100, 156, 37], 20))
    plan = plan_toc_items(slots, {s["slot_id"]: "card_title" for s in slots}, 2)
    assert plan["keep"] == ["e00", "e01"]


def test_spaced_out_of_sequence_numerals_are_not_merged_into_a_title() -> None:
    from openppt.rewriter.char_clusters import detect_char_clusters

    slots = [
        {"slot_id": "s01_t00", "text": "壹", "box_pt": [63, 135, 44, 51], "max_pt": 36.0},
        {"slot_id": "s01_t01", "text": "叁", "box_pt": [63, 225, 44, 51], "max_pt": 36.0},
        {"slot_id": "s01_t02", "text": "贰", "box_pt": [298, 135, 44, 51], "max_pt": 36.0},
        {"slot_id": "s01_t03", "text": "肆", "box_pt": [298, 224, 44, 51], "max_pt": 36.0},
    ]
    assert detect_char_clusters(slots, slide_idx=2, total_slides=9, target_scene="toc") == []


def _fit_entries(n: int, dropped: set[int], x0: float = 300.0, y0: float = 120.0, pitch: float = 60.0):
    entries = [(f"e{i}", (x0, y0 + i * pitch, 200.0, 30.0), i in dropped) for i in range(n)]
    shapes = []
    for i in range(n):
        shapes.append((f"badge{i}", (x0 - 60.0, y0 + i * pitch - 5.0, 40.0, 40.0)))
        shapes.append((f"line{i}", (x0 - 70.0, y0 + i * pitch + 36.0, 600.0, 0.0)))  # full-width underline
    shapes.append(("heading", (60.0, 40.0, 120.0, 60.0)))
    return entries, shapes


def test_column_drop_removes_badges_and_underlines_and_recentres_vertically() -> None:
    from openppt.rewriter.toc_entries import plan_toc_fit

    entries, shapes = _fit_entries(5, {3, 4})
    fit = plan_toc_fit(entries, shapes)
    assert fit["kind"] == "column"
    assert set(fit["remove"]) == {"badge3", "badge4", "line3", "line4"}
    moved = {k: (dx, dy) for k, dx, dy in fit["shifts"]}
    assert set(moved) == {"e0", "e1", "e2", "badge0", "badge1", "badge2", "line0", "line1", "line2"}
    # kept entries spread over the old list span (pitch 60 -> 96, capped at 1.6x) around its centre
    want = {0: 24.0, 1: 60.0, 2: 96.0}
    for k, (dx, dy) in moved.items():
        assert abs(dx) < 1e-6 and abs(dy - want[int(k[-1])]) < 1e-6, (k, dy)


def test_column_clone_continues_the_list_and_compresses_inside_its_frame() -> None:
    from openppt.rewriter.toc_entries import plan_toc_fit

    entries, shapes = _fit_entries(3, set(), y0=160.0, pitch=100.0)
    fit = plan_toc_fit(entries, shapes, n_extra=2, slide_size=(960.0, 540.0), frames=[(80.0, 90.0, 800.0, 370.0)])
    assert len(fit["clones"]) == 2 and [c["rank"] for c in fit["clones"]] == [4, 5]
    assert set(fit["clones"][0]["keys"]) == {"e2", "badge2", "line2"}
    # the fifth row's underline must stay inside the frame (bottom 460 - margin)
    last_line_y = 160.0 + 2 * 100.0 + 36.0 + fit["clones"][1]["dy"]
    assert last_line_y <= 454.0
    assert fit["shifts"], "existing rows are pulled closer together"


def test_clone_is_refused_when_rows_would_overlap() -> None:
    from openppt.rewriter.toc_entries import plan_toc_fit

    entries, shapes = _fit_entries(3, set(), y0=380.0, pitch=50.0)
    fit = plan_toc_fit(entries, shapes, n_extra=4, slide_size=(960.0, 540.0))
    assert fit["clones"] == [] and fit["note"] == "no_room"


def test_spec_template_asks_for_extra_titles_when_chapters_exceed_entries() -> None:
    slots = [_slot("s02_h", "目录", [60, 40, 120, 60], 40, "toc_fixed")]
    for i in range(3):
        slots.append(_slot(f"s02_n{i}", f"0{i + 1}", [240, 150 + i * 80, 50, 44], 28, "section_num"))
        slots.append(_slot(f"s02_e{i}", f"旧条目{i + 1}", [305, 152 + i * 80, 300, 40], 22))
    tpl = build_spec_template(_contract_with(
        [{"slide": 1, "slots": [_slot("s01_a", "标题", [200, 200, 560, 80], 44, "cover_title")]}, {"slide": 2, "slots": slots}],
        [(1, "cover"), (2, "toc")],
        ["甲", "乙", "丙", "丁", "戊"],
    ))
    page = tpl["slides"]["2"]
    assert page["drop_entries"]["extra"] == ["丁", "戊"]
    assert page["drop_entries"]["numbers"] == {"s02_n0": 1, "s02_n1": 2, "s02_n2": 3}
    assert "复制补齐" in page["_toc"]


def test_rewriter_clones_entry_with_number_and_new_title(tmp_path: Path) -> None:
    from pptx import Presentation
    from pptx.util import Pt
    from openppt.rewriter.faithful_rewriter import rewrite_deck_in_place
    import zipfile

    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    s = prs.slides.add_slide(prs.slide_layouts[6])

    def box(x, y, w, h, text, pt):
        tb = s.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
        tb.text_frame.text = text
        tb.text_frame.paragraphs[0].runs[0].font.size = Pt(pt)
        return tb

    box(60, 40, 120, 60, "目录", 40)
    for i in range(3):
        box(240, 150 + i * 80, 50, 44, f"0{i + 1}", 28)
        box(305, 152 + i * 80, 300, 40, f"旧条目{i + 1}", 22)
    src = tmp_path / "toc.pptx"
    prs.save(src)
    from openppt.rewriter.slot_contract import extract_slot_contract

    c = extract_slot_contract(src)
    c["chapters"] = ["甲", "乙", "丙", "丁"]
    c["slide_scenes"] = [{"slide": 1, "target_scene": "toc"}]
    tpl = build_spec_template(c)
    sl = tpl["slides"]["1"]
    spec = {"slides": {"1": {"slots": sl["slots"], "drop_entries": sl["drop_entries"]}}}
    out = tmp_path / "out.pptx"
    rep = rewrite_deck_in_place(src, spec, out)
    xml = zipfile.ZipFile(out).read("ppt/slides/slide1.xml").decode("utf-8")
    assert (rep.get("stats") or rep).get("toc_entries_cloned") == 1
    assert "丁" in xml and ">04<" in xml


# ---- page selection: real charts / comparison tables, tutorial pages, per-page index, item-count fit ----

def test_comparison_table_count_skips_gantt_reference_and_layout_tables():
    from openppt.scene_bank.scene_validator import comparison_table_count

    assert comparison_table_count({"tables": [{"r": 6, "c": 4}]}) == 1
    assert comparison_table_count({"tables": [{"r": 12, "c": 20}]}) == 0  # gantt weeks
    assert comparison_table_count({"tables": [{"r": 8, "c": 1}]}) == 0  # reference list
    assert comparison_table_count({"tables": [{"r": 1, "c": 1}]}) == 0  # layout frame
    assert comparison_table_count({"tables": 2}) == 2  # no sizes known: raw count
    # measured sizes win over the bank's
    assert comparison_table_count({"tables": [{"r": 6, "c": 4}], "table_dims": [[2, 2]]}) == 0


def test_chartless_page_is_only_a_last_resort_for_market_charts():
    from openppt.scene_bank.cool_bank import _slide_matches_scene

    bare = {"p": 13, "scene": "market_overview", "cool_score": 95.8, "charts": [], "tables": [], "n_t": 12}
    chart = {"p": 7, "scene": "market_charts", "cool_score": 72.0, "charts": [{"type": "doughnut"}], "tables": [], "n_t": 8}
    assert _slide_matches_scene(chart, "market_charts") > _slide_matches_scene(bare, "market_charts")
    # an indexed page with no real chart container loses its chart claim
    fake = dict(chart, idx_charts=0)
    assert _slide_matches_scene(fake, "market_charts") <= 18.0


def test_finance_page_is_no_comparison_table():
    from openppt.scene_bank.cool_bank import _slide_matches_scene

    fin = {"p": 25, "scene": "finance_equity", "cool_score": 90.0, "charts": [], "tables": [{"r": 5, "c": 3}], "n_t": 10}
    cmp_ = {"p": 9, "scene": "comparison_table", "cool_score": 70.0, "charts": [], "tables": [{"r": 5, "c": 4}], "n_t": 10}
    assert _slide_matches_scene(cmp_, "comparison_table") > _slide_matches_scene(fin, "comparison_table")


def test_tutorial_and_gift_pages_are_filtered():
    from openppt.scene_bank.cool_bank import _INSTRUCTION_OR_HELP_SLIDE_RE as rx

    for t in ("赠送：精美图标", "最常见的编辑问题", "WPS配色修改教程", "如何修改图片中的元素颜色", "Q1·如何替换图片"):
        assert rx.search(t), t
    for t in ("市场规模与增长", "核心技术优势", "如何提升巡检效率"):
        assert not rx.search(t), t


def test_scientific_classifier_tables_and_divider_vs_toc():
    from openppt.scene_bank.scientific_bank import _classify_scientific_slide as cls

    assert cls(5, 40, ["目录", "CONTENT", "01", "研究背景"], 0, 0, 1, 5)[0] == "section_divider"
    assert cls(3, 40, ["汇报目录", "研究背景", "方法", "结论", "展望"], 0, 0, 1, 5)[0] == "toc"
    assert cls(18, 40, ["进度安排"] + ["x"] * 9, 0, 1, 0, 5, [(14, 37)])[0] == "timeline_roadmap"
    assert cls(40, 40, ["感谢聆听", "汇报人"], 0, 1, 0, 5, [(2, 2)])[0] == "closing"
    assert cls(20, 40, ["参考文献"] + ["文献"] * 9, 0, 1, 0, 5, [(10, 1)])[0] != "comparison_table"


def test_count_fit_prefers_matching_item_count():
    from openppt.scene_bank.scene_validator import count_fit_delta

    assert count_fit_delta({"idx_items": 3}, 3) == 10.0
    assert count_fit_delta({"idx_items": 4}, 3) == 0.0
    assert count_fit_delta({"idx_items": 6}, 3) < 0
    assert count_fit_delta({"idx_items": 2}, 4) < count_fit_delta({"idx_items": 5}, 4)
    assert count_fit_delta({"idx_items": 0}, 3) == 0.0  # not a card layout: no opinion
    assert count_fit_delta({}, 3) == 0.0  # never indexed
    assert count_fit_delta({"idx_items": 3}, None) == 0.0


def test_page_index_is_applied_to_bank(tmp_path):
    import json as _json

    from openppt.scene_bank import scene_validator as sv

    store = {"deck/a.pptx": {"v": sv._GEOMETRY_RULE_VERSION, "sig": "x", "div": {"2": True, "3": None},
                             "pages": {"3": {"items": 4, "charts": 0, "tdims": [[6, 3]]}}}}
    (tmp_path / sv._GEOMETRY_FILE).write_text(_json.dumps(store), encoding="utf-8")
    bank = {"decks": [{"rel": "deck/a.pptx", "slides": [{"p": 2}, {"p": 3, "charts": [{"t": 1}]}]}]}
    sv.apply_chapter_geometry(bank, tmp_path)
    s2, s3 = bank["decks"][0]["slides"]
    assert s2["div_geo_ok"] is True
    assert s3["idx_items"] == 4 and sv.chart_count(s3) == 0 and sv.comparison_table_count(s3) == 1


def test_usage_memory_off_switch(monkeypatch, tmp_path):
    from openppt.scene_bank import diversity

    monkeypatch.setenv("OPENPPT_USAGE_FILE", "off")
    diversity.record_plan_usage("某模板.pptx", [], cache_dir=tmp_path)
    assert not (tmp_path / "recent_template_usage.json").exists()
    assert diversity.load_recent_usage(tmp_path) == {"anchors": [], "donors": []}
    fp = tmp_path / "u.json"
    monkeypatch.setenv("OPENPPT_USAGE_FILE", str(fp))
    diversity.record_plan_usage("某模板.pptx", [], cache_dir=tmp_path)
    assert fp.is_file() and diversity.load_recent_usage(tmp_path)["anchors"]


def test_cli_score_missing_and_bad_json_fail_cleanly(tmp_path, capsys):
    from openppt.cli import main

    assert main(["score", str(tmp_path / "none.pptx")]) == 1
    assert "找不到文件" in capsys.readouterr().err
    bad = tmp_path / "bad.json"
    bad.write_text("{bad", encoding="utf-8")
    assert main(["build", str(bad), "-o", str(tmp_path / "o.pptx")]) == 1
    assert "JSON" in capsys.readouterr().err


def test_parallel_item_count_tolerates_inherited_size_and_box_jitter():
    from openppt.scene_bank.scene_validator import measure_page_facts

    cards = [{"role_hint": "card_title", "text": "您的文本", "box_pt": [30 + i * 188, 210, 87 + (i % 2) * 3, 29],
              "max_pt": None if i == 0 else 18.0} for i in range(5)]
    bodies = [{"role_hint": "card_body", "text": "正文" * 8, "box_pt": [22 + i * 188, 240, 175, 77], "max_pt": 12.0}
              for i in range(5)]
    title = [{"role_hint": "slide_title", "text": "指导老师", "box_pt": [380, 20, 200, 40], "max_pt": 28.0}]
    facts = measure_page_facts({"slots": title + cards + bodies, "charts": [], "tables": [{"rows": 6, "cols": 3}]})
    assert facts == {"items": 5, "charts": 0, "tdims": [[6, 3]], "photos": 0}
    assert measure_page_facts({"slots": title})["items"] == 0


def test_soft_hyphen_stripped_and_wrapped_giant_title_keeps_length():
    from lxml import etree as ET

    from openppt.rewriter import slot_contract as scm

    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    tx = ET.fromstring(f'<p:txBody xmlns:p="x" xmlns:a="{A}"><a:p><a:r><a:t>智\u00ad能\u200b巡检</a:t></a:r></a:p></p:txBody>')
    assert scm._extract_txbody_info(tx)["text"] == "智能巡检"


def test_giant_wrapped_cover_title_budget_keeps_template_length():
    from openppt.rewriter.slot_contract import build_spec_template

    c = {"slide_size_pt": [960, 540], "slides": [{"slide": 1, "scene": "cover", "slots": [
        {"slot_id": "s1_0", "role_hint": "cover_title", "text": "年终总结", "box_pt": [80, 120, 230, 230], "max_pt": 96.0,
         "budget_u": [2.9, 4.24], "orig_u": 4.0, "single_char": False, "paragraphs": ["年终总结"]},
    ], "charts": [], "tables": [], "pics": []}]}
    assert "2行<=4字" in build_spec_template(c)["slides"]["1"]["slots"]["s1_0"]


def test_broken_anchor_is_remembered_and_replanned(tmp_path, monkeypatch):
    import zipfile as _zf

    from openppt import cli
    from openppt.errors import VaultError
    from openppt.scene_bank import scene_validator as sv

    monkeypatch.setattr(sv, "_geometry_store_path", lambda root=None: tmp_path / sv._GEOMETRY_FILE)
    monkeypatch.setattr(sv, "_load_geometry_store", lambda root=None: (
        __import__("json").loads((tmp_path / sv._GEOMETRY_FILE).read_text(encoding="utf-8"))
        if (tmp_path / sv._GEOMETRY_FILE).is_file() else {}))
    monkeypatch.setattr(cli, "_planned_dividers_fail_layout", lambda *a, **k: False)
    bank = {"decks": [{"rel": "bad.pptx", "slides": []}, {"rel": "good.pptx", "slides": []}]}

    def planner(topic, **kw):
        sv.apply_chapter_geometry(bank, None)
        d = next(d for d in bank["decks"] if not d.get("broken"))
        return {"anchor_deck": {"rel": d["rel"], "name": d["rel"]}, "slides": []}

    def materializer(plan, cache_dir=None):
        if plan["anchor_deck"]["rel"] == "bad.pptx":
            raise _zf.BadZipFile("File is not a zip file")
        return {"anchor_pptx": "x"}

    plan, _ = cli._plan_with_measured_dividers(planner, materializer, "t", {}, None)
    assert plan["anchor_deck"]["rel"] == "good.pptx"
    assert bank["decks"][0]["broken"]

    # a network failure is no verdict on the template
    def offline(plan, cache_dir=None):
        raise VaultError("VAULT_DOWNLOAD_FAILED", "offline")
    with __import__("pytest").raises(VaultError):
        cli._plan_with_measured_dividers(planner, offline, "t", {}, None)

    # the mark expires
    store = sv._load_geometry_store(None)
    store["bad.pptx"]["ts"] = 0
    (tmp_path / sv._GEOMETRY_FILE).write_text(__import__("json").dumps(store), encoding="utf-8")
    sv.apply_chapter_geometry(bank, None)
    assert not bank["decks"][0].get("broken")


def test_native_pie_keeps_type_and_all_categories_banner_not_required():
    from openppt.rewriter.slot_contract import build_spec_template

    cats = [f"类{i}" for i in range(7)]
    c = {"mode": "flagship_3d", "slide_size_pt": [960, 540], "slides": [
        {"slide": 1, "scene": "cover", "slots": [], "charts": [], "tables": [], "pics": []},
        {"slide": 2, "scene": "market_charts", "slots": [], "tables": [], "pics": [],
         "charts": [
             {"chart_idx": 0, "box_pt": [80, 120, 360, 300], "plot_kind": "pieChart", "categories": cats,
              "series": [{"name": "占比", "values": [1, 2, 3, 4, 5, 6, 7]}]},
             {"chart_idx": 1, "box_pt": [480, 120, 360, 300], "plot_kind": "barChart", "categories": cats,
              "series": [{"name": "规模", "values": [1, 2, 3, 4, 5, 6, 7]}]},
         ],
         "replaceable_pics": [{"pic_idx": 0, "role": "content_photo", "aspect": 10.56, "area_pt2": 87451,
                               "box_pt": [0, 449, 961, 91]}]},
        {"slide": 3, "scene": "closing", "slots": [], "charts": [], "tables": [], "pics": []},
    ]}
    t = build_spec_template(c)
    ch = t["slides"]["2"]["charts"]
    assert ch["0"]["chart_type"] == "auto" and len(ch["0"]["categories"]) == 7 and not ch["0"]["show_pedestal"]
    assert ch["1"]["chart_type"] == "cylinder_3d" and len(ch["1"]["categories"]) == 6
    assert not [v for v in t.get("required_visuals") or [] if v.get("slide") == 2]
    assert 0 not in (t["slides"]["2"].get("hide_pics") or [])


def test_accent_coloured_text_gets_contrast_fix_only_for_accent_slots():
    from lxml import etree as ET

    from openppt.palettes import enforce_text_contrast, get_palette

    A, P = "http://schemas.openxmlformats.org/drawingml/2006/main", "http://schemas.openxmlformats.org/presentationml/2006/main"

    def sp(clr: str) -> ET._Element:
        return ET.fromstring(
            f'<p:sp xmlns:p="{P}" xmlns:a="{A}"><p:txBody><a:p><a:r><a:rPr sz="1400"><a:solidFill>'
            f'<a:schemeClr val="{clr}"/></a:solidFill></a:rPr><a:t>浅蓝正文</a:t></a:r></a:p></p:txBody></p:sp>'
        )

    pal = get_palette("nsfc_navy", mode="scientific")
    scheme = {"accent1": "9CC3E6"}
    light = sp("accent1")
    assert enforce_text_contrast(light, "F7F9FC", pal, scheme_hex=scheme) == 1
    assert light.find(f".//{{{A}}}srgbClr") is not None and light.find(f".//{{{A}}}schemeClr") is None
    dark = sp("accent1")
    assert enforce_text_contrast(dark, "0B1A33", pal, scheme_hex=scheme) == 0
    alias = sp("tx1")
    assert enforce_text_contrast(alias, "F7F9FC", pal, scheme_hex=scheme) == 0
    assert enforce_text_contrast(sp("accent1"), "F7F9FC", pal) == 0  # no theme known: unchanged


def test_reused_chart_page_gets_its_own_chart_parts(tmp_path):
    import pytest

    from openppt.assembler.ooxml_splicer import compose_pure_ooxml
    from openppt.ooxml.package import Package
    from openppt.scene_bank.scientific_bank import build_or_load_scientific_bank, plan_scientific_deck, materialize_scientific_plan
    from openppt.scene_bank.scene_validator import chart_count

    bank = build_or_load_scientific_bank()
    deck = next((d for d in bank.get("decks") or [] if d.get("path") and sum(1 for s in d["slides"] if chart_count(s)) >= 1
                 and __import__("pathlib").Path(d["path"]).is_file()), None)
    if deck is None:
        pytest.skip("no cached scientific template with charts")
    p_chart = next(int(s["p"]) for s in deck["slides"] if chart_count(s))
    plan = plan_scientific_deck("图表页复用", scenes=["cover", "closing"], anchor_query=deck["name"], record_usage=False)
    recipe = materialize_scientific_plan(plan)
    first = recipe["sequence"][0]
    recipe["sequence"] = [first, dict(first, slide=p_chart), dict(first, slide=p_chart)]
    out = tmp_path / "o.pptx"
    recipe["out_pptx"] = str(out)
    compose_pure_ooxml(recipe, out)
    assert [e for e in Package(out.read_bytes()).validate() if e["code"] == "SHARED_SLIDE_PART"] == []

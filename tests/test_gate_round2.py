"""Gate round 2: the round-1 reviewer findings on the delivery gate and the tester false positives.

- TOC numbers the engine writes ('1.1 ', 'PART 01 ', 'Ⅰ. ') satisfy the TOC (chapter_numbering parses them).
- A header kicker is a page title only when the page has no written slide_title; the TOC fix names nav_tab slots only.
- Type-size fixes quote the slot's real text (or say "keep the text, add sz"), never a placeholder; the full
  conclusion goes to ``_title_plan.headline_slot`` / ``"headline"``; swap commands carry ``--spec``.
- Table rows that fit follow the rewriter's own row-height formula; long cells are shortened, not split.
- The four round-1 calibration decks run from tests/fixtures on any machine, through every gate check.
- False positives of round-1 testers: concentric badge rings counted as cards on a native 2-slot divider, the
  template's own undistorted strip reported as squashed, a fictional name the user's own outline writes reported as
  unfilled, and a page whose layout has no chapter badge reported as an un-numbered title.
"""
from __future__ import annotations

import io
import json
from pathlib import Path
import re
from typing import Any
import zipfile

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
import pytest

from openppt.critic.auditor import audit_deck_numbering, inspect_package_visual_risks
from openppt.critic.gate_checks import (
    _chapter_no,
    audit_readability,
    audit_toc_body,
    detect_empty_areas,
    run_gate_checks,
)
from openppt.critic.quality_scorer import _detect_crushed_content_pics_and_nav_collisions
from openppt.ooxml.package import Package
from openppt.rewriter.faithful_rewriter import audit_faithful_pptx

_FIXTURES = Path(__file__).parent / "fixtures" / "gate_calibration"


# ---------------------------------------------------------------------------------------------------- helpers


def _save(prs: Any, path: Path) -> Path:
    prs.core_properties.author = ""
    prs.core_properties.last_modified_by = ""
    prs.save(str(path))
    src = path.read_bytes()
    with zipfile.ZipFile(io.BytesIO(src)) as zin:
        items = [(i, zin.read(i.filename)) for i in zin.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for info, data in items:
            if info.filename == "docProps/thumbnail.jpeg":
                continue
            if info.filename == "_rels/.rels":
                data = re.sub(rb'<Relationship[^>]*thumbnail\.jpeg"[^>]*/>', b"", data)
            zout.writestr(info.filename, data)
    return path


def _prs() -> Any:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    return prs


def _tb(slide: Any, text: str, x: float, y: float, w: float, h: float, pt: float, name: str = "") -> Any:
    """A text box in pt; ``text`` lines become paragraphs."""
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    for i, line in enumerate(text.split("\n")):
        p = tb.text_frame.paragraphs[0] if i == 0 else tb.text_frame.add_paragraph()
        r = p.add_run()
        r.text, r.font.size = line, Pt(pt)
    if name:
        tb.name = name
    return tb


def _scenes(*names: str) -> list[dict[str, Any]]:
    return [{"slide": i, "target_scene": n} for i, n in enumerate(names, start=1)]


def _all_fix_text(items: list[dict[str, Any]]) -> str:
    return "\n".join(str(i.get("fix") or "") for i in items)


# ------------------------------------------------------------------------- #1 TOC chapter numbers as the engine writes


@pytest.mark.parametrize("prefix", ["1.1 ", "PART 01 ", "Ⅰ. ", "01. ", "一、", "第一章 "])
def test_chapter_no_reads_every_prefix_the_engine_writes(prefix: str) -> None:
    assert _chapter_no(prefix + "市场规模三年翻番") == 1
    assert _chapter_no(prefix.replace("1", "2").replace("一", "二").replace("Ⅰ", "Ⅱ") + "核心功能三件事") == 2


@pytest.mark.parametrize("title", ["1.5倍性能提升", "3 大优势", "5G网络建设", "2026年度回顾"])
def test_quantities_are_no_chapter_numbers(title: str) -> None:
    assert _chapter_no(title) is None


def _toc_deck(path: Path, prefixes: tuple[str, str]) -> Path:
    prs = _prs()
    blank = prs.slide_layouts[6]
    _tb(prs.slides.add_slide(blank), "项目汇报", 144, 216, 648, 72, 40)
    toc = prs.slides.add_slide(blank)
    _tb(toc, "目录", 72, 36, 288, 72, 40)
    _tb(toc, "01 市场分析", 144, 180, 288, 43, 24)
    _tb(toc, "02 产品方案", 144, 252, 288, 43, 24)
    for pre, title in zip(prefixes, ("市场规模三年翻番", "核心功能三件事")):
        s = prs.slides.add_slide(blank)
        _tb(s, pre + title, 43, 18, 576, 58, 28)
        _tb(s, "要点内容一二三四五六七八九十，说明这一页的结论和依据。", 72, 180, 720, 72, 16)
    _tb(prs.slides.add_slide(blank), "谢谢", 216, 216, 432, 72, 40)
    return _save(prs, path)


def _toc_contract() -> dict[str, Any]:
    pages = [{"scene": "cover"}, {"scene": "toc"},
             {"scene": "market_charts", "chapter": 1, "title": "市场规模三年翻番"},
             {"scene": "core_advantages", "chapter": 2, "title": "核心功能三件事"}, {"scene": "closing"}]
    return {
        "chapters": ["市场分析", "产品方案"],
        "slide_scenes": _scenes("cover", "toc", "market_charts", "core_advantages", "closing"),
        "outline": {"chapters": ["市场分析", "产品方案"], "pages": pages, "page_map": {str(i): i for i in range(1, 6)}},
        "slides": [
            {"slide": 3, "slots": [{"slot_id": "s03_t01", "shape_name": "Kicker", "box_pt": [700, 20, 200, 30],
                                    "role_hint": "slide_kicker"}]},
            {"slide": 4, "slots": [{"slot_id": "s04_t01", "shape_name": "Nav", "box_pt": [700, 20, 200, 30],
                                    "role_hint": "nav_tab"}]},
        ],
    }


@pytest.mark.parametrize("prefixes", [("1.1 ", "2.1 "), ("PART 01 ", "PART 02 "), ("Ⅰ. ", "Ⅱ. "), ("01. ", "02. ")])
def test_toc_numbers_written_as_section_part_or_roman_satisfy_the_toc(tmp_path: Path, prefixes: tuple[str, str]) -> None:
    pkg = Package(_toc_deck(tmp_path / "d.pptx", prefixes).read_bytes())
    assert audit_toc_body(pkg, contract=_toc_contract()) == []


def test_wrong_chapter_numbers_still_block_and_the_fix_names_nav_tab_only(tmp_path: Path) -> None:
    # both pages say chapter 1: chapter 2 shows nowhere
    pkg = Package(_toc_deck(tmp_path / "d.pptx", ("1.1 ", "1.2 ")).read_bytes())
    items = audit_toc_body(pkg, contract=_toc_contract())
    assert len(items) == 1 and items[0]["missing"] == ["产品方案"]
    fix = items[0]["fix"]
    assert "s04_t01" in fix and "s03_t01" not in fix  # nav_tab named, the slide_kicker never
    assert "--max-donors 1" in fix


# ------------------------------------------------------------------------------- #2 kicker vs title, #4 real fix text


def _kicker_deck(path: Path, *, title: bool, kicker_pt: float = 12.0, body_pt: float = 14.0) -> Path:
    prs = _prs()
    blank = prs.slide_layouts[6]
    _tb(prs.slides.add_slide(blank), "封面", 144, 216, 648, 72, 40)
    s2 = prs.slides.add_slide(blank)
    _tb(s2, "工作回顾", 43, 12, 200, 24, kicker_pt, name="Kicker")
    if title:
        _tb(s2, "全年服务量稳步增长", 43, 40, 600, 48, 28, name="TitleBox")
    _tb(s2, "独居高龄老人做饭不便，调研中百分之四十六提出助餐需求。", 72, 144, 396, 86, body_pt, name="BodyBox")
    _tb(prs.slides.add_slide(blank), "谢谢", 216, 216, 432, 72, 40)
    return _save(prs, path)


def _kicker_contract() -> dict[str, Any]:
    slots = [
        {"slot_id": "s02_t00", "shape_name": "Kicker", "box_pt": [43, 12, 200, 24], "role_hint": "slide_kicker"},
        {"slot_id": "s02_t01", "shape_name": "TitleBox", "box_pt": [43, 40, 600, 48], "role_hint": "slide_title"},
        {"slot_id": "s02_t03", "shape_name": "BodyBox", "box_pt": [72, 144, 396, 86], "role_hint": "card_body"},
    ]
    return {"slide_scenes": _scenes("cover", "pain_points", "closing"), "slides": [{"slide": 2, "slots": slots}]}


def test_a_12pt_kicker_beside_a_written_title_is_not_a_small_title(tmp_path: Path) -> None:
    pkg = Package(_kicker_deck(tmp_path / "d.pptx", title=True).read_bytes())
    assert audit_readability(pkg, contract=_kicker_contract()) == []


def test_a_kicker_that_is_the_only_title_is_still_judged_as_the_title(tmp_path: Path) -> None:
    pkg = Package(_kicker_deck(tmp_path / "d.pptx", title=False, kicker_pt=10.0).read_bytes())
    items = audit_readability(pkg, contract=_kicker_contract())
    assert [(i["slide"], i["code"]) for i in items] == [(2, "small_title_text")]
    assert '{"t": "工作回顾", "sz": 16}' in items[0]["fix"]


def test_size_fixes_quote_the_real_text_never_a_placeholder(tmp_path: Path) -> None:
    pkg = Package(_kicker_deck(tmp_path / "d.pptx", title=True, body_pt=8.0).read_bytes())
    items = audit_readability(pkg, contract=_kicker_contract())
    assert [i["code"] for i in items] == ["small_body_text"]
    fix = items[0]["fix"]
    assert '{"t": "独居高龄老人做饭不便，调研中百分之四十六提出助餐需求。", "sz": 12}' in fix
    assert "原文" not in fix and "原标题" not in fix


def test_size_fix_for_an_object_value_keeps_t_and_adds_sz(tmp_path: Path) -> None:
    pkg = Package(_kicker_deck(tmp_path / "d.pptx", title=True, body_pt=8.0).read_bytes())
    spec = {"slides": {"2": {"slots": {"s02_t03": {"t": "独居高龄老人做饭不便，调研中百分之四十六提出助餐需求。", "b": True}}}}}
    items = audit_readability(pkg, contract=_kicker_contract(), spec=spec)
    assert '槽位 s02_t03 的对象里 "t" 不变，只加 "sz": 12' in items[0]["fix"]


# ------------------------------------------------------------------- #7 title too long: headline slot, no --anchor-query


def _long_title_deck(path: Path) -> Path:
    prs = _prs()
    blank = prs.slide_layouts[6]
    _tb(prs.slides.add_slide(blank), "封面", 144, 216, 648, 72, 40)
    s2 = prs.slides.add_slide(blank)
    _tb(s2, "数字化覆盖率偏低三项指标均不足四成", 43, 18, 120, 30, 10, name="TitleBox")
    _tb(s2, "茶园、加工、销售三段的数字化水平都偏低。", 43, 60, 600, 40, 16, name="Lead")
    _tb(prs.slides.add_slide(blank), "谢谢", 216, 216, 432, 72, 40)
    return _save(prs, path)


def _long_title_contract() -> dict[str, Any]:
    slots = [{"slot_id": "s02_t01", "shape_name": "TitleBox", "box_pt": [43, 18, 120, 30], "role_hint": "slide_title"},
             {"slot_id": "s02_t02", "shape_name": "Lead", "box_pt": [43, 60, 600, 40], "role_hint": "subtitle"}]
    return {"slide_scenes": _scenes("cover", "pain_points", "closing"), "slides": [{"slide": 2, "slots": slots}]}


def test_a_title_that_does_not_fit_points_to_the_headline_slot(tmp_path: Path) -> None:
    pkg = Package(_long_title_deck(tmp_path / "d.pptx").read_bytes())
    spec = {"slides": {"2": {"_title_plan": {"title_slot": "s02_t01", "title_cap": 6, "headline_slot": "s02_t02"},
                             "slots": {"s02_t01": "数字化覆盖率偏低三项指标均不足四成"}}}}
    items = [i for i in audit_readability(pkg, contract=_long_title_contract(), spec=spec) if i["code"] == "small_title_text"]
    assert len(items) == 1
    fix = items[0]["fix"]
    assert "headline_slot 槽位 s02_t02" in fix and '"sz": 16' in fix
    assert "--anchor-query" not in fix and "原标题" not in fix


def test_without_a_headline_slot_the_fix_names_the_headline_key(tmp_path: Path) -> None:
    pkg = Package(_long_title_deck(tmp_path / "d.pptx").read_bytes())
    spec = {"slides": {"2": {"_title_plan": {"title_slot": "s02_t01", "title_cap": 6}}}}
    items = [i for i in audit_readability(pkg, contract=_long_title_contract(), spec=spec) if i["code"] == "small_title_text"]
    assert '"headline" 键' in items[0]["fix"] and "--anchor-query" not in items[0]["fix"]


# ------------------------------------------------------------------------------------------- #6 swap carries --spec


def test_every_swap_command_carries_the_filled_spec(tmp_path: Path) -> None:
    pkg = Package(_FIXTURES.joinpath("poor_case3", "deck.pptx").read_bytes())
    contract = json.loads(_FIXTURES.joinpath("poor_case3", "contract.json").read_text(encoding="utf-8"))
    items, _m = detect_empty_areas(pkg, _FIXTURES / "poor_case3" / "slides_png", contract=contract)
    assert items
    for it in items:
        cmds = re.findall(r"openppt swap-slide [^；。]*", it["fix"])
        assert cmds and all("--spec work/rewrite_spec.json" in c for c in cmds), it["fix"]


# ---------------------------------------------------------------------------------- #8 table rows by the rewriter


def _table_deck(path: Path, *, rows: int, frame_h_pt: float, cell_pt: float, cell_text: str = "指标",
                col_w_pt: float = 140.0) -> Path:
    prs = _prs()
    blank = prs.slide_layouts[6]
    _tb(prs.slides.add_slide(blank), "封面", 144, 216, 648, 72, 40)
    s2 = prs.slides.add_slide(blank)
    _tb(s2, "三类方案对比", 43, 18, 600, 48, 28)
    gf = s2.shapes.add_table(rows, 3, Pt(80), Pt(110), Pt(col_w_pt * 3), Pt(frame_h_pt))
    tbl = gf.table
    for c in range(3):
        tbl.columns[c].width = Pt(col_w_pt)
    for r in range(rows):
        tbl.rows[r].height = Pt(frame_h_pt / rows)
        for c in range(3):
            cell = tbl.cell(r, c)
            cell.text = f"{cell_text}{r}{c}"
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(cell_pt)
    _tb(prs.slides.add_slide(blank), "谢谢", 216, 216, 432, 72, 40)
    return _save(prs, path)


_TBL_CONTRACT = {"slide_scenes": _scenes("cover", "comparison_table", "closing")}


def test_row_limited_table_counts_rows_by_the_rewriter_formula(tmp_path: Path) -> None:
    # 14 rows in 220 pt: 15.7 pt per row -> (15.7 - 5) / 1.32 = 8.1 pt, floored to 9.5 by the rewriter
    pkg = Package(_table_deck(tmp_path / "d.pptx", rows=14, frame_h_pt=220.0, cell_pt=9.5).read_bytes())
    items = [i for i in audit_readability(pkg, contract=_TBL_CONTRACT) if i["code"] == "small_table_text"]
    assert len(items) == 1 and items[0]["cause"] == "rows"
    want = int(220.0 // (10.5 * 1.32 + 5.0))  # rows whose height lets the rewriter write >= 10.5 pt
    assert items[0]["max_rows"] == want == 11
    assert f"最多放 {want} 行" in items[0]["msg"] and "拆成两页" in items[0]["fix"] and "tables.0" in items[0]["fix"]


def test_long_cells_are_shortened_not_split(tmp_path: Path) -> None:
    # 4 rows with room to spare, but one column of long cells the rewriter shrank to fit
    pkg = Package(_table_deck(tmp_path / "d.pptx", rows=4, frame_h_pt=200.0, cell_pt=8.0,
                              cell_text="部署周期需要三个月以上，并且还要另外付费定制对接接口和数据迁移", col_w_pt=90.0).read_bytes())
    items = [i for i in audit_readability(pkg, contract=_TBL_CONTRACT) if i["code"] == "small_table_text"]
    assert len(items) == 1 and items[0]["cause"] == "long_cells"
    fix = items[0]["fix"]
    assert "缩到" in fix and "字以内" in fix and "不要删行、拆页" in fix and '"sz": 10.5' in fix


# --------------------------------------------------------------------------- #13 calibration decks, full gate run


def _fixture(name: str) -> tuple[Package, dict[str, Any], Path, dict[str, Any] | None]:
    d = _FIXTURES / name
    spec_p = d / "spec.json"
    return (
        Package((d / "deck.pptx").read_bytes()),
        json.loads((d / "contract.json").read_text(encoding="utf-8")),
        d / "slides_png",
        json.loads(spec_p.read_text(encoding="utf-8")) if spec_p.is_file() else None,
    )


def _codes(out: dict[str, Any]) -> dict[str, set[int]]:
    got: dict[str, set[int]] = {}
    for it in out["review"] + out["hard"]:
        got.setdefault(it["code"], set()).add(int(it["slide"]))
    return got


def test_calibration_good_case1_passes_every_gate_check() -> None:
    pkg, contract, rd, spec = _fixture("good_case1")
    out = run_gate_checks(pkg, contract=contract, render_dir=rd, spec=spec)
    # round 4: its S7 comparison table really has 3 cells shrunk to 9.8-11.1 pt among 13 pt ones (visible in the
    # render); that minor table_font_mixed item is the only one
    assert not out.get("errors") and _codes(out) == {"table_font_mixed": {7}}


def test_calibration_good_case2_only_its_shrunk_titles_and_body_text() -> None:
    # The rewriter shrank its kicker-slot titles to 9.9-10.6 pt and some body text to 11 pt (round-1 reviewer #13):
    # the gate is right to ask for sizes; nothing else on this deck is a defect.
    pkg, contract, rd, spec = _fixture("good_case2")
    out = run_gate_checks(pkg, contract=contract, render_dir=rd, spec=spec)
    got = _codes(out)
    # round 3: the two S08 cards are half empty (text in their top half only), the r2 judges' standard
    assert set(got) == {"small_title_text", "small_body_text", "empty_area"} and got["empty_area"] == {8}
    assert got["small_title_text"] == {3, 4, 5, 6, 7, 8, 9} and got["small_body_text"] <= {4, 6, 7}
    fixes = _all_fix_text(out["review"])
    assert "原标题" not in fixes and "原文" not in fixes
    assert '{"t": "四个断点拖住了茶农增收", "sz": 16}' in fixes


def test_calibration_poor_t4_is_still_caught() -> None:
    pkg, contract, rd, spec = _fixture("poor_t4")
    out = run_gate_checks(pkg, contract=contract, render_dir=rd, spec=spec)
    got = _codes(out)
    assert {3, 5, 6, 9} <= got.get("empty_area", set())
    assert {4, 6} <= got.get("small_body_text", set())
    assert got.get("toc_chapter_not_in_body") == {2}


def test_calibration_poor_case3_is_still_caught() -> None:
    pkg, contract, rd, spec = _fixture("poor_case3")
    out = run_gate_checks(pkg, contract=contract, render_dir=rd, spec=spec)
    assert {4, 6} <= _codes(out).get("empty_area", set())


# ------------------------------------------------------- tester false positive: badge rings on a native divider


def _circle(slide: Any, x: float, y: float, d: float, rgb: tuple[int, int, int]) -> None:
    shp = slide.shapes.add_shape(MSO_SHAPE.OVAL, Pt(x), Pt(y), Pt(d), Pt(d))
    shp.fill.solid()
    shp.fill.fore_color.rgb = RGBColor(*rgb)
    shp.line.fill.background()


def _divider_deck(path: Path, *, cards: bool) -> Path:
    prs = _prs()
    blank = prs.slide_layouts[6]
    _tb(prs.slides.add_slide(blank), "跨境电商SaaS商业计划书", 144, 216, 648, 72, 40)
    for k, name in enumerate(("市场与产品", "竞争与验证", "商业与融资"), start=1):
        s = prs.slides.add_slide(blank)
        _tb(s, f"0{k}", 221, 179, 134, 124, 72)
        _tb(s, name, 369, 179, 370, 114, 44)
        if cards:  # a cloned content page: nine separate filled cards
            for i in range(9):
                card = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(60 + 100 * i), Pt(330), Pt(90), Pt(80))
                card.fill.solid()
                card.fill.fore_color.rgb = RGBColor(40, 90, 160)
        else:  # the template's two icon badges: concentric rings around a glyph (r1_saas S03/S06/S09)
            for (x, y, d) in ((777, 364, 74), (782, 368, 65), (787, 374, 54), (787, 374, 54)):
                _circle(s, x, y, d, (30, 120, 200))
            for (x, y, d) in ((105, 316, 96), (111, 322, 85), (118, 330, 70), (118, 330, 70)):
                _circle(s, x, y, d, (30, 120, 200))
    _tb(prs.slides.add_slide(blank), "谢谢", 216, 216, 432, 72, 40)
    return _save(prs, path)


_DIV_CONTRACT = {"slide_scenes": _scenes("cover", "section_divider", "section_divider", "section_divider", "closing")}


def test_concentric_badge_rings_on_a_native_divider_are_not_dense_cards(tmp_path: Path) -> None:
    risks = inspect_package_visual_risks(_divider_deck(tmp_path / "d.pptx", cards=False), contract=_DIV_CONTRACT)
    assert not [r for r in risks if r["type"] == "cloned_dense_section_divider"], risks


def test_dividers_cloned_from_a_card_page_are_still_flagged(tmp_path: Path) -> None:
    risks = inspect_package_visual_risks(_divider_deck(tmp_path / "d.pptx", cards=True), contract=_DIV_CONTRACT)
    assert [r for r in risks if r["type"] == "cloned_dense_section_divider"], risks


# ------------------------------------------------ tester false positive: the template's own strip is not squashed


def _strip_png(path: Path, size: tuple[int, int]) -> Path:
    im = Image.new("RGB", size, (255, 255, 255))
    px = im.load()
    for x in range(size[0]):
        for y in range(size[1]):
            px[x, y] = ((x * 7) % 256, (y * 13) % 256, ((x + y) * 5) % 256)
    im.save(path)
    return path


def test_template_strip_inside_a_photo_slot_is_not_a_squashed_photo(tmp_path: Path) -> None:
    prs = _prs()
    blank = prs.slide_layouts[6]
    _tb(prs.slides.add_slide(blank), "封面", 144, 216, 648, 72, 40)
    s2 = prs.slides.add_slide(blank)
    photo = s2.shapes.add_picture(str(_strip_png(tmp_path / "photo.png", (500, 500))), Pt(49), Pt(82), Pt(372), Pt(372))
    photo.name = "图片 21"
    # the template's decorative strip, drawn at its own proportions (698x91 px = 7.67, box 211.5 x 27.6 pt = 7.66)
    strip = s2.shapes.add_picture(str(_strip_png(tmp_path / "strip.png", (698, 91))), Pt(165.8), Pt(311.1), Pt(211.5), Pt(27.6))
    strip.name = "图片 38"
    _tb(s2, "全球市场覆盖", 500, 100, 400, 50, 28)
    _tb(prs.slides.add_slide(blank), "谢谢", 216, 216, 432, 72, 40)
    deck = _save(prs, tmp_path / "d.pptx")
    contract = {
        "slide_scenes": _scenes("cover", "toc", "closing"),
        "slides": [{"slide": 2, "replaceable_pics": [
            {"pic_idx": 0, "role": "content_photo", "box_pt": [49.3, 82.5, 375.7, 375.0], "shape_name": "图片 21"},
            {"pic_idx": 2, "role": "lighting_overlay", "box_pt": [165.8, 311.1, 211.5, 27.6], "shape_name": "图片 38"},
        ]}],
    }
    defects = _detect_crushed_content_pics_and_nav_collisions(Package(deck.read_bytes()), contract=contract)
    assert not [d for d in defects if d["code"] == "crushed_or_distorted_content_pic"], defects


# ------------------------------------------- tester false positive: the user's own '汇报人：张三' is filled content


def _presenter_deck(path: Path, presenter: str) -> Path:
    prs = _prs()
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    _tb(s1, "基于 YOLOv8 的番茄叶片病害识别", 120, 200, 720, 60, 40, name="Title")
    _tb(s1, presenter, 380, 300, 260, 30, 18, name="Presenter")
    _tb(prs.slides.add_slide(blank), "谢谢", 216, 216, 432, 72, 40)
    return _save(prs, path)


def _presenter_contract(outline_subtitle: str) -> dict[str, Any]:
    return {
        "slide_scenes": _scenes("cover", "closing"),
        "slides": [{"slide": 1, "slots": [
            {"slot_id": "s01_t00", "shape_name": "Title", "box_pt": [120, 200, 720, 60], "text": "优青杰青人才申报答辩"},
            {"slot_id": "s01_t01", "shape_name": "Presenter", "box_pt": [380, 300, 260, 30], "text": "申报人：张三"},
        ]}],
        "outline": {"pages": [{"scene": "cover", "title": "基于 YOLOv8 的番茄叶片病害识别", "subtitle": outline_subtitle},
                              {"scene": "closing"}]},
    }


def test_a_fictional_name_the_users_outline_writes_is_filled(tmp_path: Path) -> None:
    deck = _presenter_deck(tmp_path / "d.pptx", "汇报人：张三")
    au = audit_faithful_pptx(deck, contract=_presenter_contract("汇报人：张三｜某某大学计算机学院｜2026年12月"))
    assert au["must_fill_unfilled"] == []


def test_the_templates_fictional_name_is_still_unfilled_when_the_outline_names_someone_else(tmp_path: Path) -> None:
    deck = _presenter_deck(tmp_path / "d.pptx", "汇报人：张三")
    au = audit_faithful_pptx(deck, contract=_presenter_contract("汇报人：李明｜某某大学计算机学院"))
    assert [(i["slide"], i["sample"]) for i in au["must_fill_unfilled"]] == [(1, "汇报人：张三")]


# ------------------------------- tester false positive: a page whose layout has no chapter badge is not un-numbered


def _badge_deck(path: Path, *, in_title: bool) -> Path:
    prs = _prs()
    blank = prs.slide_layouts[6]
    _tb(prs.slides.add_slide(blank), "基于 YOLOv8 的番茄叶片病害识别", 120, 200, 720, 60, 40)
    for k, title in ((1, "研究背景"), (2, "三步完成检测模型构建"), (3, "精度91.4%"), (4, "方案综合优势")):
        s = prs.slides.add_slide(blank)
        if k == 3:  # a chart page from another layout: title only, no badge slot
            _tb(s, title, 90, 23, 234, 41, 24)
        elif in_title:
            _tb(s, f"0{k}. {title}", 90, 23, 334, 41, 24)
        else:
            _tb(s, f"0{k}", 28, 23, 57, 41, 28)  # the chapter badge beside the title
            _tb(s, title, 90, 23, 334, 41, 24)
        _tb(s, "本页给出关键数据与结论，正文内容足够长以模拟真实页面排版。", 60, 160, 840, 120, 16)
    _tb(prs.slides.add_slide(blank), "谢谢", 330, 220, 300, 80, 48)
    return _save(prs, path)


_BADGE_CONTRACT = {"slide_scenes": _scenes("cover", "pain_points", "method_pipeline", "experimental_results",
                                           "core_advantages", "closing")}


def test_a_page_without_a_badge_slot_is_not_an_unnumbered_title(tmp_path: Path) -> None:
    issues = audit_deck_numbering(_badge_deck(tmp_path / "d.pptx", in_title=False), contract=_BADGE_CONTRACT)
    assert not [i for i in issues if i["type"] == "title_prefix_mixed"], issues


def test_numbers_written_into_the_titles_still_must_agree(tmp_path: Path) -> None:
    issues = audit_deck_numbering(_badge_deck(tmp_path / "d.pptx", in_title=True), contract=_BADGE_CONTRACT)
    assert [i["slide"] for i in issues if i["type"] == "title_prefix_mixed"] == [4], issues

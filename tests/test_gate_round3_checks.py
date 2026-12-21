"""Gate round 3 checks on small synthetic decks: each check fires on the defect, stays quiet on the fixed version,
and its fix names the slot / spec key / command to change."""
from __future__ import annotations

import io
import json
import math
from pathlib import Path
import re
from typing import Any
import zipfile

from lxml import etree as ET
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Pt
import pytest

from openppt.critic import gate_round3 as g3
from openppt.critic.quality_scorer import REVIEW_ITEMS_SCORE_CAP, score_presentation
from openppt.ooxml.package import Package

_FIXTURES = Path(__file__).parent / "fixtures" / "gate_calibration"


# ---------------------------------------------------------------------------------------------------- helpers


def _save(prs: Any, path: Path) -> Package:
    prs.core_properties.author = ""
    prs.core_properties.last_modified_by = ""
    buf = io.BytesIO()
    prs.save(buf)
    with zipfile.ZipFile(io.BytesIO(buf.getvalue())) as zin:
        items = [(i.filename, zin.read(i.filename)) for i in zin.infolist() if i.filename != "docProps/thumbnail.jpeg"]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in items:
            if name == "_rels/.rels":
                data = re.sub(rb'<Relationship[^>]*thumbnail\.jpeg"[^>]*/>', b"", data)
            zout.writestr(name, data)
    return Package(path.read_bytes())


def _prs() -> Any:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    return prs


def _slide(prs: Any) -> Any:
    return prs.slides.add_slide(prs.slide_layouts[6])


def _tb(slide: Any, text: str, x: float, y: float, w: float, h: float, pt: float, name: str = "", font: str = "") -> Any:
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    r = tb.text_frame.paragraphs[0].add_run()
    r.text, r.font.size = text, Pt(pt)
    if font:
        r.font.name = font
        rpr = r._r.get_or_add_rPr()
        ea = ET.SubElement(rpr, "{http://schemas.openxmlformats.org/drawingml/2006/main}ea")
        ea.set("typeface", font)
    if name:
        tb.name = name
    return tb


def _box(slide: Any, x: float, y: float, w: float, h: float, rgb: tuple[int, int, int], shape: Any = MSO_SHAPE.RECTANGLE) -> Any:
    sp = slide.shapes.add_shape(shape, Pt(x), Pt(y), Pt(w), Pt(h))
    sp.fill.solid()
    sp.fill.fore_color.rgb = RGBColor(*rgb)
    sp.line.fill.background()
    return sp


def _scenes(*names: str, decks: tuple[str, ...] | None = None) -> list[dict[str, Any]]:
    out = [{"slide": i, "target_scene": n} for i, n in enumerate(names, start=1)]
    if decks:
        for e, d in zip(out, decks):
            e["deck_name"] = d
    return out


def _codes(items: list[dict[str, Any]]) -> dict[str, set[int]]:
    got: dict[str, set[int]] = {}
    for it in items:
        got.setdefault(it["code"], set()).add(int(it["slide"]))
    return got


def _textured(draw: ImageDraw.ImageDraw, x0: int, y0: int, x1: int, y1: int) -> None:
    """Glyph-like ink: thin vertical strokes every 3 px (edges on every row, like rendered text)."""
    for x in range(x0, x1, 3):
        draw.line([(x, y0), (x, y1)], fill=(20, 20, 20), width=1)


# ------------------------------------------------------------------------------------------- 1. ghosted text


def _ghost_deck(tmp_path: Path) -> Package:
    prs = _prs()
    s = _slide(prs)
    _tb(s, "某街道社区服务中心", 100, 200, 600, 60, 40, name="Title 1")
    _tb(s, "养老服务站年度总结", 100, 215, 600, 60, 40, name="Title 2")
    _tb(_slide(prs), "谢谢", 400, 240, 160, 60, 40)
    return _save(prs, tmp_path / "ghost.pptx")


def test_ghosted_text_two_titles_printed_over_each_other(tmp_path: Path) -> None:
    pkg = _ghost_deck(tmp_path)
    items = g3.audit_ghosted_text(pkg, contract={"slide_scenes": _scenes("cover", "closing")})
    assert _codes(items) == {"ghosted_text": {1}}
    assert "hide_slots" in items[0]["fix"] and "swap-slide" in items[0]["fix"]


def test_ghosted_text_confirmed_by_the_render_and_cleared_by_a_blank_band(tmp_path: Path) -> None:
    pkg = _ghost_deck(tmp_path)
    contract = {"slide_scenes": _scenes("cover", "closing")}
    for name, gap in (("solid", False), ("gap", True)):
        rd = tmp_path / name
        rd.mkdir()
        im = Image.new("RGB", (960, 540), "white")
        d = ImageDraw.Draw(im)
        # the two lines' ink, estimated centres at y ~226 and ~241: a gap leaves rows 226-229 clear
        _textured(d, 100, 207, 460, 225 if gap else 240)
        _textured(d, 100, 230 if gap else 226, 460, 256)
        im.save(rd / "slide_001.png")
        Image.new("RGB", (960, 540), "white").save(rd / "slide_002.png")
        got = _codes(g3.audit_ghosted_text(pkg, contract=contract, render_dir=rd))
        assert got == ({} if gap else {"ghosted_text": {1}}), name


def test_ghosted_text_ignores_a_shadow_copy_and_a_big_number_over_its_label(tmp_path: Path) -> None:
    prs = _prs()
    s = _slide(prs)
    _tb(s, "市场与痛点", 100, 200, 400, 60, 40)
    _tb(s, "市场与痛点", 101, 201, 400, 60, 40)  # shadow copy 1 pt off
    _tb(s, "01", 600, 150, 200, 160, 120)
    _tb(s, "第一章 市场", 600, 200, 300, 40, 28)  # a 120 pt "01" behind its 28 pt label
    pkg = _save(prs, tmp_path / "d.pptx")
    assert g3.audit_ghosted_text(pkg, contract={"slide_scenes": _scenes("section_divider")}) == []


# ------------------------------------------------------------------------------------ 2. strokes through text


def _stroke_deck(tmp_path: Path, *, line_y: float, card: bool) -> Package:
    prs = _prs()
    s = _slide(prs)
    ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(60), Pt(line_y), Pt(760), Pt(line_y + 4))
    ln.line.color.rgb = RGBColor(200, 60, 60)
    ln.line.width = Pt(2)
    if card:
        _box(s, 80, 80, 560, 90, (255, 255, 255))  # an opaque card drawn over the line, under the text
    _tb(s, "独居老人张阿姨的温暖守护故事", 100, 100, 520, 50, 28, name="Body 1")
    return _save(prs, tmp_path / f"stroke_{line_y}_{card}.pptx")


def test_line_through_text_is_flagged(tmp_path: Path) -> None:
    items = g3.audit_strokes_through_text(_stroke_deck(tmp_path, line_y=118, card=False),
                                          contract={"slide_scenes": _scenes("content")})
    assert _codes(items) == {"shape_crosses_text": {1}}
    assert "独居老人张阿姨" in items[0]["msg"]


@pytest.mark.parametrize("line_y,card", [(300, False), (118, True)])
def test_line_away_from_text_or_hidden_under_a_card_is_fine(tmp_path: Path, line_y: float, card: bool) -> None:
    items = g3.audit_strokes_through_text(_stroke_deck(tmp_path, line_y=line_y, card=card),
                                          contract={"slide_scenes": _scenes("content")})
    assert items == []


# ---------------------------------------------------------------------------- 4/5. header labels, nav vs TOC

_CHAPTERS = ["市场分析", "产品方案", "商业模式"]


def _nav_deck(tmp_path: Path, *, headers: list[str], tabs: list[str], lit: list[int]) -> tuple[Package, dict, dict]:
    """cover, TOC, then one content page per header (chapters 1, 2, 3, 3). ``lit[i]``: highlighted tab of page i."""
    prs = _prs()
    _tb(_slide(prs), "年度汇报", 200, 200, 560, 80, 44)
    toc = _slide(prs)
    _tb(toc, "目录", 80, 40, 200, 50, 32)
    for k, n in enumerate(_CHAPTERS):
        _tb(toc, n, 200, 140 + 100 * k, 400, 50, 28, name=f"TocItem {k + 1}")
    c_slides: list[dict[str, Any]] = [{"slide": 2, "slots": [
        {"slot_id": f"s02_t0{k}", "shape_name": f"TocItem {k + 1}", "box_pt": [200, 140 + 100 * k, 400, 50], "role_hint": "toc_item"}
        for k in range(3)
    ]}]
    for i, head in enumerate(headers):
        s_no = 3 + i
        s = _slide(prs)
        slots = [{"slot_id": f"s{s_no:02d}_t00", "shape_name": "Header 1", "box_pt": [60, 30, 200, 30], "role_hint": "title"}]
        for k, tab in enumerate(tabs):
            if lit[i] == k + 1:
                _box(s, 596 + 100 * k, 18, 98, 34, (40, 90, 200), MSO_SHAPE.ROUNDED_RECTANGLE)
            _tb(s, tab, 600 + 100 * k, 20, 90, 30, 14, name=f"Nav {k + 1}")
            slots.append({"slot_id": f"s{s_no:02d}_n0{k}", "shape_name": f"Nav {k + 1}",
                          "box_pt": [600 + 100 * k, 20, 90, 30], "role_hint": "nav_tab"})
        _tb(s, head, 60, 30, 200, 30, 16, name="Header 1")
        _tb(s, "正文内容说明" * 4, 80, 200, 700, 200, 20)
        c_slides.append({"slide": s_no, "slots": slots})
    pkg = _save(prs, tmp_path / f"nav_{'_'.join(headers)}_{''.join(map(str, lit))}.pptx")
    contract = {
        "slide_scenes": _scenes("cover", "toc", *(["content"] * len(headers))),
        "chapters": list(_CHAPTERS),
        "slides": c_slides,
    }
    spec = {"slides": {str(3 + i): {"chapter": k} for i, k in enumerate([1, 2, 3, 3][: len(headers)])}}
    return pkg, contract, spec


def test_header_label_outside_the_toc_names_its_slot(tmp_path: Path) -> None:
    pkg, contract, spec = _nav_deck(tmp_path, headers=["市场分析", "产品方案", "商业模式", "下步计划"],
                                    tabs=_CHAPTERS, lit=[1, 2, 3, 3])
    items = g3.audit_headers_and_nav(pkg, contract=contract, spec=spec)
    assert _codes(items) == {"header_not_in_toc": {6}}
    assert 'slots.s06_t00 写成 "商业模式"' in items[0]["fix"]


def test_nav_names_differ_from_the_toc(tmp_path: Path) -> None:
    pkg, contract, spec = _nav_deck(tmp_path, headers=["市场分析", "产品方案", "商业模式", "商业模式"],
                                    tabs=["市场分析", "产品介绍", "商业模式"], lit=[1, 2, 3, 3])
    items = g3.audit_headers_and_nav(pkg, contract=contract, spec=spec)
    assert _codes(items) == {"nav_toc_mismatch": {3}}
    assert "产品介绍" in items[0]["msg"] and 'slots.s03_n01 写 "产品方案"' in items[0]["fix"]


def test_nav_abbreviation_in_order_counts_as_the_name(tmp_path: Path) -> None:
    pkg, contract, spec = _nav_deck(tmp_path, headers=["市场分析", "产品方案", "商业模式", "商业模式"],
                                    tabs=["市场", "产品", "商业"], lit=[1, 2, 3, 3])
    assert "nav_toc_mismatch" not in _codes(g3.audit_headers_and_nav(pkg, contract=contract, spec=spec))


def test_nav_highlight_on_the_wrong_tab_then_moved(tmp_path: Path) -> None:
    pkg, contract, spec = _nav_deck(tmp_path, headers=["市场分析", "产品方案", "商业模式", "商业模式"],
                                    tabs=_CHAPTERS, lit=[3, 3, 3, 3])
    items = g3.audit_headers_and_nav(pkg, contract=contract, spec=spec)
    assert _codes(items) == {"nav_active_mismatch": {3, 4}}
    it = next(i for i in items if i["slide"] == 3)
    assert it["active"] == 3 and it["expected"] == 1 and "rewrite" in it["fix"]
    # the mech fixer moves the highlight to each page's chapter: the check passes
    pkg, contract, spec = _nav_deck(tmp_path, headers=["市场分析", "产品方案", "商业模式", "商业模式"],
                                    tabs=_CHAPTERS, lit=[1, 2, 3, 3])
    assert g3.audit_headers_and_nav(pkg, contract=contract, spec=spec) == []


# --------------------------------------------------------------------------------------------- TOC density


def _toc_deck(tmp_path: Path, n: int, gap: float) -> Package:
    prs = _prs()
    _tb(_slide(prs), "年度汇报", 200, 200, 560, 80, 44)
    toc = _slide(prs)
    _tb(toc, "汇报目录", 80, 40, 300, 50, 32, name="Toc Title")
    for k in range(n):
        _box(toc, 60, 130 + gap * k, 840, 56, (235, 240, 248), MSO_SHAPE.ROUNDED_RECTANGLE)
        _tb(toc, f"第{k + 1}章 内容", 160, 140 + gap * k, 500, 36, 24, name=f"openppt_synth_toc_item_{k}")
    return _save(prs, tmp_path / f"toc_{n}_{gap}.pptx")


def test_toc_entries_squeezed_into_the_top_half(tmp_path: Path) -> None:
    items = g3.audit_toc_density(_toc_deck(tmp_path, 3, 66), contract={"slide_scenes": _scenes("cover", "toc")})
    assert _codes(items) == {"toc_sparse": {2}} and "swap-slide" in items[0]["fix"]


def test_toc_entries_spread_over_the_page_are_fine(tmp_path: Path) -> None:
    assert g3.audit_toc_density(_toc_deck(tmp_path, 4, 96), contract={"slide_scenes": _scenes("cover", "toc")}) == []


# ------------------------------------------------------------------------------------------ 6. template emblem


def _seal_deck(tmp_path: Path) -> Package:
    prs = _prs()
    s = _slide(prs)
    _tb(s, "基于深度学习的病害检测", 120, 300, 720, 60, 36)
    cx, cy, r = 480.0, 160.0, 60.0
    ring = s.shapes.add_shape(MSO_SHAPE.OVAL, Pt(cx - r), Pt(cy - r), Pt(2 * r), Pt(2 * r))
    ring.fill.background()
    ring.line.color.rgb = RGBColor(120, 20, 20)
    for k in range(14):  # the seal's lettering: 14 small glyph shapes on one radius
        a = 2 * math.pi * k / 14
        gx, gy = cx + 0.8 * r * math.cos(a), cy + 0.8 * r * math.sin(a)
        _box(s, gx - 4, gy - 4, 8, 8, (120, 20, 20))
    _tb(_slide(prs), "谢谢", 400, 240, 160, 60, 40)
    return _save(prs, tmp_path / "seal.pptx")


def test_template_seal_on_the_cover_is_flagged(tmp_path: Path) -> None:
    items = g3.audit_template_emblem(_seal_deck(tmp_path), contract={"slide_scenes": _scenes("cover", "closing")})
    assert _codes(items) == {"template_emblem_kept": {1}}
    assert '"emblem": "hide"' in items[0]["fix"] and '"emblem": "<' in items[0]["fix"]


def test_spec_emblem_keep_settles_it(tmp_path: Path) -> None:
    items = g3.audit_template_emblem(_seal_deck(tmp_path), contract={"slide_scenes": _scenes("cover", "closing")},
                                     spec={"emblem": "keep", "slides": {}})
    assert items == []


@pytest.mark.parametrize("emblem", ["hide", "assets/my_school.png"])
def test_spec_emblem_hide_or_path_is_still_verified_on_the_deck(tmp_path: Path, emblem: str) -> None:
    # The spec asked for hide / replace but the seal is still drawn (the rewriter did not run or missed it).
    items = g3.audit_template_emblem(_seal_deck(tmp_path), contract={"slide_scenes": _scenes("cover", "closing")},
                                     spec={"emblem": emblem, "slides": {}})
    assert _codes(items) == {"template_emblem_kept": {1}}
    assert "没能去掉" in items[0]["fix"] and "hide_pics" in items[0]["fix"]


# -------------------------------------------------------------------------------------- 7. borrowed page style


def test_borrowed_closing_with_another_palette_and_font(tmp_path: Path) -> None:
    prs = _prs()
    for text, font in (("年度工作汇报", "微软雅黑"), ("服务成效", "微软雅黑"), ("感谢聆听", "演示夏行楷")):
        _tb(_slide(prs), text, 200, 220, 560, 80, 40, font=font)
    pkg = _save(prs, tmp_path / "donor.pptx")
    rd = tmp_path / "renders"
    rd.mkdir()
    for i, (bg, accent) in enumerate((((250, 250, 252), (40, 110, 200)), ((250, 250, 252), (40, 110, 200)),
                                      ((60, 10, 10), (200, 40, 40))), start=1):
        im = Image.new("RGB", (960, 540), bg)
        ImageDraw.Draw(im).rectangle([0, 0, 960, 60], fill=accent)
        im.save(rd / f"slide_{i:03d}.png")
    contract = {"anchor_deck": {"name": "27-蓝白"}, "slide_scenes": _scenes("cover", "content", "closing", decks=("27-蓝白", "27-蓝白", "24-红金"))}
    items = g3.audit_donor_pages(pkg, contract=contract, render_dir=rd)
    assert _codes(items) == {"donor_style_clash": {3}}
    assert "演示夏行楷" in items[0]["msg"] and "--slide 3 --scene closing" in items[0]["fix"]


# -------------------------------------------------------------------------------------- 8. sample markers


def test_sample_marker_in_a_chart_title_and_leftover_fill_token(tmp_path: Path) -> None:
    prs = _prs()
    s = _slide(prs)
    data = CategoryChartData()
    data.categories = ["2024", "2025", "2026"]
    data.add_series("销量", (12, 18, 25))
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(80), Pt(120), Pt(500), Pt(320), data).chart
    ch.has_title = True
    ch.chart_title.text_frame.text = "三年销量对比（示例数据）"
    _tb(s, "<FILL_SUBTITLE>", 80, 460, 400, 30, 16)
    pkg = _save(prs, tmp_path / "sample.pptx")
    items = g3.audit_sample_markers(pkg, contract={"slide_scenes": _scenes("content")}, spec={"slides": {}})
    fixes = "\n".join(i["fix"] for i in items)
    assert _codes(items) == {"sample_marker_visible": {1}}
    assert 'charts.0.title 写 "三年销量对比"' in fixes and "FILL_SUBTITLE" in "\n".join(i["msg"] for i in items)


def test_clean_chart_title_passes(tmp_path: Path) -> None:
    prs = _prs()
    s = _slide(prs)
    data = CategoryChartData()
    data.categories = ["2024", "2025"]
    data.add_series("销量", (12, 18))
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(80), Pt(120), Pt(500), Pt(320), data).chart
    ch.has_title = True
    ch.chart_title.text_frame.text = "两年销量对比"
    pkg = _save(prs, tmp_path / "clean.pptx")
    assert g3.audit_sample_markers(pkg, contract={"slide_scenes": _scenes("content")}, spec={"slides": {}}) == []


# ------------------------------------------------------------------------------ flipped groups (world boxes)


def test_world_boxes_mirror_children_of_a_flipped_group(tmp_path: Path) -> None:
    prs = _prs()
    s = _slide(prs)
    grp = s.shapes.add_group_shape()
    grp.shapes.add_textbox(Pt(100), Pt(100), Pt(100), Pt(40)).text_frame.text = "左"
    grp.shapes.add_textbox(Pt(300), Pt(100), Pt(100), Pt(40)).text_frame.text = "右"
    pkg = _save(prs, tmp_path / "plain.pptx")
    part = pkg.slides()[0]
    root = pkg.xml(part)
    xfrm = root.find(".//{http://schemas.openxmlformats.org/presentationml/2006/main}grpSpPr/"
                     "{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm")
    assert xfrm is not None
    xfrm.set("flipH", "1")
    boxes = {g3.text_body(el, bx).text: bx for ln, el, bx in g3._world(pkg, part) if ln == "sp" and g3.text_body(el, bx)}
    # mirrored inside the group's frame [100, 400]: 左 now sits right of 右
    assert boxes["左"][0] == pytest.approx(300, abs=1) and boxes["右"][0] == pytest.approx(100, abs=1)


# ------------------------------------------------------------------------- 9. direct_ship needs zero review


def test_any_review_item_keeps_the_score_below_direct_ship() -> None:
    d = _FIXTURES / "r2_yolo"
    contract = json.loads((d / "contract.json").read_text(encoding="utf-8"))
    spec = json.loads((d / "spec.json").read_text(encoding="utf-8"))
    r = score_presentation(d / "deck.pptx", audit_report={}, contract=contract, render_dir=d / "slides_png",
                           mode="scientific", spec=spec)
    assert REVIEW_ITEMS_SCORE_CAP < 9.0
    assert r["review_items"] > 0 and r["tier"] != "direct_ship" and r["score"] <= 7.5
    assert any("待改项" in c["reason"] for c in r["triggered_caps"])

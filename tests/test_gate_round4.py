"""Gate round 4 (critic/gate_round4.py + round-3 follow-ups) on small synthetic decks and the good-template baseline.

r3 judges gave 3.5-5/10 to decks the engine scored 9-10: template screenshots left in device mockups, the cover
title cut to half a word, text walls, tables / parallel labels at mixed sizes, justified text pulled apart, a TOC in
another order than the body. Each check fires on the defect, stays quiet on the fixed version, and its fix names the
slot / spec key / command. The vendor templates' own sample slides (tests/fixtures/gate_calibration/good_tpl_*,
media shrunk, renders at 480 px) keep zero round-3 / round-4 items.
"""
from __future__ import annotations

import io
import json
import math
from pathlib import Path
import re
from typing import Any
import zipfile

from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt
import pytest

import openppt.cli  # noqa: F401  (import order: cli before scene_bank / critic, as the CLI does)
from openppt.critic import gate_round3 as g3
from openppt.critic import gate_round4 as g4
from openppt.critic.gate_checks import run_gate_checks
from openppt.critic.quality_scorer import (
    _GATE_SCORING,
    DIMENSION_MAX_DEDUCTION,
    REVIEW_ITEMS_SCORE_CAP,
    SOFT_GATE_CODES,
    _real_cluster_issue,
    delivery_verdict,
)
from openppt.ooxml.package import Package

_FIXTURES = Path(__file__).parent / "fixtures" / "gate_calibration"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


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


def _tb(slide: Any, text: str, x: float, y: float, w: float, h: float, pt: float, name: str = "", algn: str = "") -> Any:
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    tb.text_frame.word_wrap = True
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text, r.font.size = text, Pt(pt)
    if algn:
        p._p.get_or_add_pPr().set("algn", algn)
    if name:
        tb.name = name
    return tb


def _box(slide: Any, x: float, y: float, w: float, h: float, rgb: tuple[int, int, int], shape: Any = MSO_SHAPE.RECTANGLE) -> Any:
    sp = slide.shapes.add_shape(shape, Pt(x), Pt(y), Pt(w), Pt(h))
    sp.fill.solid()
    sp.fill.fore_color.rgb = RGBColor(*rgb)
    sp.line.fill.background()
    return sp


def _scenes(*names: str) -> list[dict[str, Any]]:
    return [{"slide": i, "target_scene": n} for i, n in enumerate(names, start=1)]


def _codes(items: list[dict[str, Any]]) -> dict[str, set[int]]:
    got: dict[str, set[int]] = {}
    for it in items:
        got.setdefault(it["code"], set()).add(int(it["slide"]))
    return got


def _png(path: Path, size: tuple[int, int], *, hole: bool, rgb: tuple[int, int, int]) -> Path:
    im = Image.new("RGBA", size, rgb + (255,))
    if hole:  # a device mockup: opaque bezel, transparent screen
        w, h = size
        for x in range(w // 8, w - w // 8):
            for y in range(h // 8, h - h // 8):
                im.putpixel((x, y), (0, 0, 0, 0))
    im.save(path)
    return path


# ------------------------------------------------------------------------------------- 1. template sample image


def _mockup_deck(tmp_path: Path, *, screen: str) -> tuple[Package, dict[str, Any]]:
    """A device frame (pic 0, transparent screen) over a template screenshot (pic 1), as the rewriter leaves it:
    untouched pictures keep the template's media parts. ``screen``: kept | gone (hidden) | replaced (own media)."""
    frame_png = _png(tmp_path / "frame.png", (80, 60), hole=True, rgb=(30, 30, 30))
    shot_png = _png(tmp_path / "shot.png", (64, 44), hole=False, rgb=(40, 120, 200))
    mine_png = _png(tmp_path / "mine.png", (64, 44), hole=False, rgb=(200, 120, 40))
    prs = _prs()
    _tb(_slide(prs), "年度汇报", 200, 200, 560, 80, 44)
    s = _slide(prs)
    _tb(s, "产品界面", 60, 30, 400, 40, 28)
    shot = s.shapes.add_picture(str(shot_png), Pt(130), Pt(130), Pt(340), Pt(230))
    s.shapes.add_picture(str(frame_png), Pt(100), Pt(100), Pt(400), Pt(290))
    _tb(_slide(prs), "谢谢", 400, 240, 160, 60, 40)
    tpl_path = tmp_path / "template.pptx"
    tpl = _save(prs, tpl_path)
    live = sorted(g4._live_pics(tpl, tpl.slides()[1]), key=lambda t: t[1][2] * t[1][3])
    shot_mp, frame_mp = live[0][2], live[1][2]
    if screen == "gone":
        shot._element.getparent().remove(shot._element)
    elif screen == "replaced":
        _img, rid = s.part.get_or_add_image_part(str(mine_png))
        shot._element.find(f".//{_A}blip").set(
            "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed", rid
        )
    pkg = _save(prs, tmp_path / f"mockup_{screen}.pptx")
    contract = {
        "slide_scenes": _scenes("cover", "content", "closing"),
        "source_pptx": str(tpl_path),
        "slides": [{"slide": 2, "slots": [], "replaceable_pics": [
            {"pic_idx": 0, "role": "content_photo", "box_pt": [100, 100, 400, 290], "media_part": frame_mp, "alpha_frac": 0.56},
            {"pic_idx": 1, "role": "content_photo", "box_pt": [130, 130, 340, 230], "media_part": shot_mp, "alpha_frac": 0.0},
        ]}],
    }
    return pkg, contract


def test_template_screenshot_left_in_its_mockup_is_flagged(tmp_path: Path) -> None:
    pkg, contract = _mockup_deck(tmp_path, screen="kept")
    items = g4.audit_template_sample_images(pkg, contract=contract, spec={"slides": {"2": {"slots": {}}}})
    assert _codes(items) == {"template_sample_image_kept": {2}}
    assert items[0]["pics"] == [1]
    assert "pics.1.src" in items[0]["fix"] and "hide_pics" in items[0]["fix"] and '"keep_pics"' in items[0]["fix"]


def test_hidden_screen_leaves_an_empty_device_frame(tmp_path: Path) -> None:
    pkg, contract = _mockup_deck(tmp_path, screen="gone")
    items = g4.audit_template_sample_images(pkg, contract=contract, spec={"slides": {"2": {"hide_pics": [1]}}})
    assert _codes(items) == {"template_sample_image_kept": {2}}
    assert "外框 0" in items[0]["msg"] and "pics.1.src" in items[0]["fix"]


@pytest.mark.parametrize("case", ["replaced", "keep_pics", "custom_template", "no_spec"])
def test_replaced_screen_kept_on_purpose_or_users_own_template_pass(tmp_path: Path, case: str) -> None:
    pkg, contract = _mockup_deck(tmp_path, screen="replaced" if case == "replaced" else "kept")
    spec: dict[str, Any] | None = {"slides": {"2": {"slots": {}}}}
    if case == "keep_pics":
        spec = {"slides": {"2": {"keep_pics": [1]}}}
    elif case == "custom_template":
        contract["custom_user_template"] = True
    elif case == "no_spec":
        spec = None
    assert g4.audit_template_sample_images(pkg, contract=contract, spec=spec) == []


# ------------------------------------------------------------------------------------------- 2. cover title cut


def _cover_deck(tmp_path: Path, lines: list[tuple[str, float]], title: str) -> tuple[Package, dict[str, Any]]:
    prs = _prs()
    s = _slide(prs)
    slots = []
    y = 120.0
    for k, (text, pt) in enumerate(lines):
        _tb(s, text, 100, y, 760, pt * 1.6, pt, name=f"Title {k + 1}")
        slots.append({"slot_id": f"s01_t0{k}", "shape_name": f"Title {k + 1}", "box_pt": [100, y, 760, pt * 1.6],
                      "role_hint": "cover_title", "max_pt": pt})
        y += pt * 1.8
    _tb(_slide(prs), "谢谢", 400, 240, 160, 60, 40)
    pkg = _save(prs, tmp_path / f"cover_{abs(hash(tuple(lines)))}.pptx")
    contract = {
        "slide_scenes": _scenes("cover", "closing"),
        "slides": [{"slide": 1, "slots": slots}],
        "outline": {"pages": [{"scene": "cover", "title": title}]},
    }
    return pkg, contract


def test_cover_art_title_is_half_a_word(tmp_path: Path) -> None:
    pkg, contract = _cover_deck(tmp_path, [("分类", 72)], "垃圾分类工作推进情况汇报")
    items = g4.audit_cover_title(pkg, contract=contract)
    assert _codes(items) == {"title_truncated": {1}}
    assert "半个词" in items[0]["msg"] and "垃圾分类" in items[0]["msg"]
    assert "slots.s01_t00" in items[0]["fix"] and "swap-slide" in items[0]["fix"]


def test_cover_title_drops_words_from_the_middle(tmp_path: Path) -> None:
    pkg, contract = _cover_deck(tmp_path, [("基于深度学习的负荷预测", 48)], "基于深度学习的短期电力负荷预测")
    items = g4.audit_cover_title(pkg, contract=contract)
    assert _codes(items) == {"title_truncated": {1}} and "短期电力" in items[0]["msg"]


@pytest.mark.parametrize("lines,title", [
    ([("垃圾分类", 72), ("工作汇报", 40)], "垃圾分类工作推进情况汇报"),  # short-name route: whole words, 2nd line goes on
    ([("山野茶事", 72), ("2026年度市场营销总结", 32)], "山野茶事2026年度市场营销总结"),  # full title over two lines
    ([("短期电力负荷预测方法研究", 44)], "短期电力负荷预测方法研究"),  # the full title
    ([("工作总结", 72)], "2026年工作总结"),  # a whole word after a date unit
])
def test_whole_word_short_titles_and_full_titles_pass(tmp_path: Path, lines: list[tuple[str, float]], title: str) -> None:
    pkg, contract = _cover_deck(tmp_path, lines, title)
    assert g4.audit_cover_title(pkg, contract=contract) == []


# ------------------------------------------------------------------------------------------------- 3. text wall


def _wall_deck(tmp_path: Path, *, picture: bool, n_chars: int = 110) -> tuple[Package, dict[str, Any]]:
    prs = _prs()
    _tb(_slide(prs), "年度汇报", 200, 200, 560, 80, 44)
    s = _slide(prs)
    _tb(s, "项目进展与问题", 60, 24, 600, 44, 28)
    body = ("本季度完成了负荷数据采集清洗与特征工程，模型在测试集上误差下降，但极端天气样本仍然不足需要补充" * 4)[:n_chars]
    x, w = (60, 840) if not picture else (60, 520)
    for k in range(4):
        _tb(s, body, x, 100 + 100 * k, w, 90, 14)
    if picture:
        _box(s, 610, 100, 300, 360, (60, 110, 180))
    _tb(_slide(prs), "谢谢", 400, 240, 160, 60, 40)
    pkg = _save(prs, tmp_path / f"wall_{picture}_{n_chars}.pptx")
    return pkg, {"slide_scenes": _scenes("cover", "content", "closing")}


def test_page_of_small_body_text_is_a_text_wall(tmp_path: Path) -> None:
    pkg, contract = _wall_deck(tmp_path, picture=False)
    items = g4.audit_text_wall(pkg, contract=contract)
    assert _codes(items) == {"text_wall": {2}}
    # details go to another page: the spec's "notes" key is accepted but written nowhere
    assert "拆到下一页" in items[0]["fix"] and "notes" not in items[0]["fix"] and "swap-slide" in items[0]["fix"]


@pytest.mark.parametrize("picture,n_chars", [(True, 110), (False, 40)])
def test_text_beside_a_diagram_or_a_few_bullets_is_no_wall(tmp_path: Path, picture: bool, n_chars: int) -> None:
    pkg, contract = _wall_deck(tmp_path, picture=picture, n_chars=n_chars)
    assert g4.audit_text_wall(pkg, contract=contract) == []


# ------------------------------------------------------------------------------------- 4. table type sizes


def _table_deck(tmp_path: Path, sizes: list[list[float]], texts: list[list[str]] | None = None) -> Package:
    prs = _prs()
    s = _slide(prs)
    rows, cols = len(sizes), len(sizes[0])
    tbl = s.shapes.add_table(rows, cols, Pt(60), Pt(100), Pt(840), Pt(40 * rows)).table
    for r in range(rows):
        for c in range(cols):
            cell = tbl.cell(r, c)
            run = cell.text_frame.paragraphs[0].add_run()
            run.text = texts[r][c] if texts else (f"指标{c}" if r == 0 else f"内容{r}{c}")
            run.font.size = Pt(sizes[r][c])
    return _save(prs, tmp_path / f"table_{abs(hash(str(sizes) + str(texts)))}.pptx")


def test_cells_shrunk_one_by_one_are_flagged(tmp_path: Path) -> None:
    sizes = [[16, 16, 16], [14, 14, 11], [14, 11.5, 14], [14, 14, 14], [14, 14, 14]]
    items = g4.audit_table_fonts(_table_deck(tmp_path, sizes))
    assert _codes(items) == {"table_font_mixed": {1}}
    assert "缩小" in items[0]["msg"] and "tables.0.cells" in items[0]["fix"]


def test_header_rows_and_a_total_row_set_apart_are_styling(tmp_path: Path) -> None:
    sizes = [[24, 24, 24], [16, 20, 16], [14, 14, 14], [14, 14, 14], [14, 14, 14], [20, 20, 20]]
    texts = [["请输入内容", "", ""], ["项目", "名称", "单价"]] + [[f"{r}", "内容", "111"] for r in range(3)] + [["合计", "", "333"]]
    texts[0] = ["请输入内容", "", ""]
    assert g4.audit_table_fonts(_table_deck(tmp_path, sizes, texts)) == []


# ----------------------------------------------------------------------------------------- 5. justified spread


def test_justified_line_pulled_apart_by_an_unbreakable_number_run(tmp_path: Path) -> None:
    prs = _prs()
    s = _slide(prs)
    _tb(s, "年费：0.98/2.98/6.98/9.98/12.98万元起按席位计费", 100, 100, 200, 120, 18, algn="just")
    items = g4.audit_text_spread(_save(prs, tmp_path / "spread.pptx"))
    assert _codes(items) == {"text_spread": {1}}
    assert "\\n" in items[0]["fix"]


@pytest.mark.parametrize("algn,text,w,pt", [
    ("l", "年费：0.98/2.98/6.98/9.98/12.98万元起按席位计费", 200, 18),  # left aligned: nothing is stretched
    # a display face fits the 20-character subtitle on one line (D124 cover); only the em-width guess spills it
    ("dist", "聚焦高性能计算及低功耗设计的先进科技芯片", 410, 22),
])
def test_left_aligned_or_a_one_line_distributed_title_is_fine(tmp_path: Path, algn: str, text: str, w: float, pt: float) -> None:
    prs = _prs()
    _tb(_slide(prs), text, 100, 100, w, 40, pt, algn=algn)
    assert g4.audit_text_spread(_save(prs, tmp_path / f"spread_ok_{algn}.pptx")) == []


# --------------------------------------------------------------------------------------- 6. parallel sizes


def _parallel_deck(tmp_path: Path, sizes: list[float]) -> tuple[Package, dict[str, Any]]:
    prs = _prs()
    s = _slide(prs)
    slots = []
    for k, pt in enumerate(sizes):
        x = 60 + 220 * k
        _tb(s, f"{790 + k}万", x, 200, 200, 50, pt, name=f"Num {k + 1}")
        slots.append({"slot_id": f"s01_t0{k}", "shape_name": f"Num {k + 1}", "box_pt": [x, 200, 200, 50],
                      "role_hint": "kpi_value", "max_pt": 28})
    pkg = _save(prs, tmp_path / f"parallel_{'_'.join(map(str, sizes))}.pptx")
    return pkg, {"slide_scenes": _scenes("content"), "slides": [{"slide": 1, "slots": slots}]}


def test_one_parallel_item_shrunk_alone_is_flagged(tmp_path: Path) -> None:
    pkg, contract = _parallel_deck(tmp_path, [28, 28, 20, 28])
    items = g4.audit_parallel_sizes(pkg, contract=contract)
    assert _codes(items) == {"parallel_size_mixed": {1}} and "slots.s01_t02" in items[0]["fix"]


def test_parallel_items_at_one_size_pass(tmp_path: Path) -> None:
    pkg, contract = _parallel_deck(tmp_path, [28, 28, 28, 28])
    assert g4.audit_parallel_sizes(pkg, contract=contract) == []


# ------------------------------------------------------------------------------------------ 7. TOC order


def _toc_order_deck(tmp_path: Path, shown: list[str]) -> tuple[Package, dict[str, Any]]:
    chapters = ["市场分析", "产品方案", "商业模式"]
    prs = _prs()
    _tb(_slide(prs), "年度汇报", 200, 200, 560, 80, 44)
    toc = _slide(prs)
    _tb(toc, "目录", 80, 40, 200, 50, 32)
    slots, plan = [], []
    for k, name in enumerate(shown):
        _tb(toc, f"0{k + 1}", 140, 140 + 100 * k, 50, 50, 28, name=f"TocNum {k + 1}")
        _tb(toc, name, 200, 140 + 100 * k, 400, 50, 28, name=f"TocItem {k + 1}")
        slots += [
            {"slot_id": f"s02_n0{k}", "shape_name": f"TocNum {k + 1}", "box_pt": [140, 140 + 100 * k, 50, 50], "role_hint": "toc_num"},
            {"slot_id": f"s02_t0{k}", "shape_name": f"TocItem {k + 1}", "box_pt": [200, 140 + 100 * k, 400, 50], "role_hint": "toc_item"},
        ]
        plan.append({"chapter": k + 1, "toc_slide": 2, "toc_slot_id": f"s02_t0{k}", "toc_num_slot_id": f"s02_n0{k}"})
    _tb(_slide(prs), "谢谢", 400, 240, 160, 60, 40)
    pkg = _save(prs, tmp_path / f"toc_{'_'.join(shown)}.pptx")
    return pkg, {"slide_scenes": _scenes("cover", "toc", "closing"), "chapters": chapters,
                 "chapter_plan": plan, "slides": [{"slide": 2, "slots": slots}]}


def test_toc_in_another_order_than_the_body(tmp_path: Path) -> None:
    pkg, contract = _toc_order_deck(tmp_path, ["产品方案", "市场分析", "商业模式"])
    items = g4.audit_toc_order(pkg, contract=contract)
    assert _codes(items) == {"toc_order_mismatch": {2}}
    assert "slots.s02_t00" in items[0]["fix"] and "市场分析" in items[0]["fix"]


def test_toc_in_body_order_passes(tmp_path: Path) -> None:
    pkg, contract = _toc_order_deck(tmp_path, ["市场分析", "产品方案", "商业模式"])
    assert g4.audit_toc_order(pkg, contract=contract) == []


def test_one_failing_round4_check_leaves_the_others(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:
    pkg, contract = _toc_order_deck(tmp_path, ["产品方案", "市场分析", "商业模式"])

    def boom(*_a: Any, **_k: Any) -> list[dict[str, Any]]:
        raise RuntimeError("broken estimate")

    monkeypatch.setattr(g4, "audit_text_wall", boom)
    review, errors = g4.run_round4_checks(pkg, contract=contract)
    assert "text_wall" in errors and _codes(review) == {"toc_order_mismatch": {2}}


# ------------------------------------------------------------------------- round-3 follow-ups (reviewer items)


@pytest.mark.parametrize("title,hit", [
    ("主要病害估算减产率（示意）(%)", True),
    ("各类病害mAP@0.5（示例数据）", True),
    ("不同模型检测精度对比 示例数据", True),
    ("系统架构示意图", False),
    ("典型应用示例", False),
    ("样例分析与讨论", False),
    ("Sample Efficiency of RL Agents", False),
])
def test_sample_marker_only_for_bracketed_or_trailing_marks(title: str, hit: bool) -> None:
    assert bool(g3._SAMPLE_RE.search(title)) is hit


def test_routed_short_title_is_the_pages_title_not_a_chapter_label(tmp_path: Path) -> None:
    prs = _prs()
    s = _slide(prs)
    _tb(s, "市场分析", 60, 30, 200, 30, 16, name="Header 1")
    pkg = _save(prs, tmp_path / "routed.pptx")
    tb = next(b for b in g3.text_bodies(g3._world(pkg, pkg.slides()[0])) if b.name == "Header 1")
    c_slide = {"slide": 1, "slots": [{"slot_id": "s01_t00", "shape_name": "Header 1", "box_pt": [60, 30, 200, 30], "role_hint": "title"}]}
    routed = {"slots": {"s01_t00": "市场规模三年翻倍，下沉市场是主要增量来源"}, "_title_plan": {"title_slot": "s01_t00", "title_cap": 6}}
    assert g3._title_slot_kind(c_slide, routed, tb) == "routed"
    assert g3._title_slot_kind(c_slide, {"slots": {"s01_t00": "市场分析"}}, tb) == "title"


def _seal_deck(tmp_path: Path, *, ticks: bool) -> Package:
    prs = _prs()
    s = _slide(prs)
    _tb(s, "基于深度学习的病害检测", 120, 300, 720, 60, 36)
    cx, cy, r = 480.0, 160.0, 60.0
    ring = s.shapes.add_shape(MSO_SHAPE.OVAL, Pt(cx - r), Pt(cy - r), Pt(2 * r), Pt(2 * r))
    ring.fill.background()
    ring.line.color.rgb = RGBColor(120, 20, 20)
    for k in range(24 if ticks else 14):
        a = 2 * math.pi * k / (24 if ticks else 14)
        gx, gy = cx + 1.05 * r * math.cos(a), cy + 1.05 * r * math.sin(a)
        if ticks:  # a HUD dial: hair-thin tick lines around the gauge
            s.shapes.add_connector(1, Pt(gx), Pt(gy), Pt(gx), Pt(gy + 4))
        else:  # seal lettering: small glyph shapes on one radius
            _box(s, gx - 4, gy - 4, 8, 8, (120, 20, 20))
    _tb(_slide(prs), "谢谢", 400, 240, 160, 60, 40)
    return _save(prs, tmp_path / f"seal_{ticks}.pptx")


def test_users_own_template_keeps_its_emblem(tmp_path: Path) -> None:
    pkg = _seal_deck(tmp_path, ticks=False)
    contract = {"slide_scenes": _scenes("cover", "closing")}
    assert _codes(g3.audit_template_emblem(pkg, contract=contract)) == {"template_emblem_kept": {1}}
    assert g3.audit_template_emblem(pkg, contract={**contract, "custom_user_template": True}) == []


def test_dial_ticks_around_a_gauge_are_no_seal(tmp_path: Path) -> None:
    pkg = _seal_deck(tmp_path, ticks=True)
    assert g3.audit_template_emblem(pkg, contract={"slide_scenes": _scenes("cover", "closing")}) == []


def test_score_takes_the_rewrite_emblem_setting(monkeypatch: pytest.MonkeyPatch) -> None:
    import openppt.cli as cli

    seen: dict[str, Any] = {}

    def fake_score(args: Any) -> int:
        seen["emblem"] = args.emblem
        return 0

    monkeypatch.setattr(cli, "_cmd_score", fake_score)
    try:
        cli.main(["score", "deck.pptx", "--emblem", "hide"])
    except SystemExit as exc:  # an unknown flag would exit 2 here
        assert exc.code in (0, None)
    assert seen.get("emblem") == "hide"


def test_every_chart_code_is_scored_and_monotony_is_only_advice() -> None:
    src = (Path(g3.__file__).parent / "chart_checks.py").read_text(encoding="utf-8")
    codes = set(re.findall(r'"code":\s*"(chart_[a-z_]+)"', src))
    assert codes and codes <= set(_GATE_SCORING)
    assert "chart_monotony" in SOFT_GATE_CODES and _GATE_SCORING["chart_monotony"][2] >= 8.5
    item = {"slide": 4, "code": "chart_monotony", "msg": "图表单调", "fix": "换图表类型"}
    v = delivery_verdict({"audit": {"gate_checks": {"review": [item], "hard": []}}}, render_dir=None)
    assert [a["code"] for a in v["advice_list"]] == ["chart_monotony"]
    assert all(r.get("code") != "chart_monotony" for r in v["review_list"])


def test_round4_codes_are_scored() -> None:
    for code in ("template_sample_image_kept", "title_truncated", "text_wall", "table_font_mixed", "text_spread",
                 "parallel_size_mixed", "toc_order_mismatch"):
        assert code in _GATE_SCORING, code


def _fake_render(pkg: Package, out: Path) -> Path:
    """960 px stand-in renders: filled shapes as flat boxes, estimated text lines as glyph-like strokes."""
    from PIL import ImageDraw

    out.mkdir(parents=True, exist_ok=True)
    for s_no, part in enumerate(pkg.slides(), start=1):
        im = Image.new("RGB", (960, 540), (255, 255, 255))
        dr = ImageDraw.Draw(im)
        final = g3._world(pkg, part)
        for ln, el, bx in final:
            fill = el.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr")
            if ln == "sp" and g3.text_body(el, bx) is None and fill is not None:
                rgb = tuple(int(fill.get("val")[i:i + 2], 16) for i in (0, 2, 4))
                dr.rectangle([bx[0], bx[1], bx[0] + bx[2], bx[1] + bx[3]], fill=rgb)
        for tb in g3.text_bodies(final):
            for lb, _pt in tb.lines:
                for x in range(int(lb[0]), int(lb[0] + lb[2]), 3):
                    dr.line([(x, lb[1] + 2), (x, lb[1] + lb[3] - 2)], fill=(20, 20, 20), width=1)
        im.save(out / f"slide_{s_no:03d}.png")
    return out


def test_card_estimate_failure_keeps_the_page_hole_check(monkeypatch: pytest.MonkeyPatch, tmp_path: Path) -> None:

    def boom(*_a: Any, **_k: Any) -> list[dict[str, Any]]:
        raise ValueError("bad card")

    monkeypatch.setattr(g3, "card_void_candidates", boom)
    pkg, contract = _empty_card_deck(tmp_path, filled=3)  # cards written only half way down: the card estimate runs
    out = run_gate_checks(pkg, contract=contract, render_dir=_fake_render(pkg, tmp_path / "r_boom"))
    assert "empty_area" not in out.get("errors", {})
    assert any("card_void_error" in m for m in out["metrics"].get("empty_area", []))


def _empty_card_deck(tmp_path: Path, *, filled: int = 2, body: str = "") -> tuple[Package, dict[str, Any]]:
    prs = _prs()
    _tb(_slide(prs), "年度汇报", 200, 200, 560, 80, 44)
    s = _slide(prs)
    _tb(s, "三项重点工作", 60, 24, 600, 44, 28)
    for k in range(3):
        x = 60 + 290 * k
        _box(s, x, 110, 260, 340, (225, 232, 240))
        if k < filled:
            _tb(s, f"重点{k + 1}", x + 20, 130, 220, 40, 22)
            _tb(s, body or "完成了社区站点的建设与人员培训，服务覆盖率提升到九成以上。" * 3, x + 20, 180, 220, 250, 14)
    _tb(_slide(prs), "谢谢", 400, 240, 160, 60, 40)
    pkg = _save(prs, tmp_path / f"cards_{filled}_{len(body)}.pptx")
    return pkg, {"slide_scenes": _scenes("cover", "content", "closing")}


def test_empty_card_in_a_row_of_filled_cards(tmp_path: Path) -> None:
    pkg, contract = _empty_card_deck(tmp_path, filled=2)
    out = run_gate_checks(pkg, contract=contract, render_dir=_fake_render(pkg, tmp_path / "r2"))
    item = next(i for i in out["review"] if i["code"] == "empty_area" and i["slide"] == 2)
    assert ("空卡片" in item["fix"] or "空框" in item["fix"]) and "swap-slide" in item["fix"]
    full, c2 = _empty_card_deck(tmp_path, filled=3, body="完成了社区站点的建设与人员培训，服务覆盖率提升到九成以上。" * 7)
    out3 = run_gate_checks(full, contract=c2, render_dir=_fake_render(full, tmp_path / "r3"))
    assert 2 not in _codes(out3["review"]).get("empty_area", set())


# ------------------------------------------------------------------ round-3 false positives on designer slides


def _toc_low_heading_deck(tmp_path: Path) -> tuple[Package, dict[str, Any]]:
    """A balloon-photo band over the top half, 目录 heading in the middle, four entries in a row below (sci_a S2)."""
    prs = _prs()
    _tb(_slide(prs), "年度汇报", 200, 200, 560, 80, 44)
    toc = _slide(prs)
    _box(toc, 0, 0, 960, 240, (120, 210, 200))
    _tb(toc, "目录", 420, 230, 120, 50, 36)
    _tb(toc, "contents", 420, 285, 120, 24, 16)
    slots = []
    for k in range(4):
        x = 70 + 220 * k
        _tb(toc, f"0{k + 1}", x + 60, 340, 80, 50, 32, name=f"TocNum {k + 1}")
        _tb(toc, "单击添加标题", x, 420, 200, 36, 22, name=f"TocItem {k + 1}")
        _tb(toc, "ADD YOUR TITLE", x, 460, 200, 24, 14, name=f"TocSub {k + 1}")
        slots += [
            {"slot_id": f"s02_n0{k}", "shape_name": f"TocNum {k + 1}", "box_pt": [x + 60, 340, 80, 50], "role_hint": "section_num"},
            {"slot_id": f"s02_t0{k}", "shape_name": f"TocItem {k + 1}", "box_pt": [x, 420, 200, 36], "role_hint": "toc_item"},
            {"slot_id": f"s02_s0{k}", "shape_name": f"TocSub {k + 1}", "box_pt": [x, 460, 200, 24], "role_hint": "toc_item"},
        ]
    _tb(_slide(prs), "谢谢", 400, 240, 160, 60, 40)
    pkg = _save(prs, tmp_path / "toc_low.pptx")
    return pkg, {"slide_scenes": _scenes("cover", "toc", "closing"), "slides": [{"slide": 2, "slots": slots}]}


def test_toc_under_a_low_heading_fills_its_region(tmp_path: Path) -> None:
    pkg, contract = _toc_low_heading_deck(tmp_path)
    assert g3.audit_toc_density(pkg, contract=contract) == []


def _dashed(sp: Any) -> None:
    ln = sp.line._get_or_add_ln()
    dash = ET.SubElement(ln, f"{_A}prstDash")
    dash.set("val", "sysDash")


def test_dashed_guide_line_through_text_is_no_crossing(tmp_path: Path) -> None:
    prs = _prs()
    s = _slide(prs)
    _tb(s, "根据需要可增减文字的说明", 300, 200, 360, 40, 20)
    line = s.shapes.add_connector(1, Pt(480), Pt(100), Pt(480), Pt(400))
    line.line.color.rgb = RGBColor(255, 255, 255)
    line.line.width = Pt(1)
    solid_pkg = _save(prs, tmp_path / "solid.pptx")
    assert _codes(g3.audit_strokes_through_text(solid_pkg)) == {"shape_crosses_text": {1}}
    _dashed(line)
    assert g3.audit_strokes_through_text(_save(prs, tmp_path / "dashed.pptx")) == []


def test_ring_hidden_under_the_ball_the_label_sits_on(tmp_path: Path) -> None:
    prs = _prs()
    s = _slide(prs)
    ring = s.shapes.add_shape(MSO_SHAPE.OVAL, Pt(300), Pt(100), Pt(300), Pt(300))
    ring.fill.background()
    ring.line.color.rgb = RGBColor(80, 200, 255)
    ring.line.width = Pt(1.5)
    _box(s, 260, 210, 80, 80, (20, 80, 200), MSO_SHAPE.OVAL)  # the ball over the ring's left edge
    _tb(s, "UWB", 266, 232, 70, 36, 18)
    assert g3.audit_strokes_through_text(_save(prs, tmp_path / "ball.pptx")) == []


def test_brush_display_word_in_its_designed_frame_fits() -> None:
    from openppt.critic.auditor import _fits_as_designed

    m = {"line_count": 1, "max_width_pt": 180.0, "overflow_height_in": 0.4}  # 谢谢 at 96 pt in a 91 pt frame
    node = ET.fromstring('<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>')
    assert _fits_as_designed(m, "谢谢", 96.0, 3.0, True, None, 1, node, None)
    assert not _fits_as_designed({**m, "line_count": 2}, "谢谢", 96.0, 3.0, True, None, 1, node, None)


def test_reduplicated_word_is_no_split_title() -> None:
    assert not _real_cluster_issue({"text": "谢谢"})
    assert _real_cluster_issue({"text": "谢 谢 大 家"}) and _real_cluster_issue({"text": "研究"})


def test_circular_toc_arcs_with_dot_ends_are_no_flowchart(tmp_path: Path) -> None:
    from openppt.critic.auditor import inspect_package_visual_risks

    def deck(end: str) -> Package:
        prs = _prs()
        _tb(_slide(prs), "年度汇报", 200, 200, 560, 80, 44)
        toc = _slide(prs)
        _tb(toc, "目录", 420, 30, 120, 50, 36)
        for k in range(10):  # icon nodes and their labels round a circle
            a = 2 * math.pi * k / 10
            x, y = 480 + 190 * math.cos(a), 300 + 190 * math.sin(a)
            _box(toc, x - 40, y - 25, 80, 50, (40, 90, 200))
        for k in range(5):
            arc = toc.shapes.add_shape(MSO_SHAPE.ARC, Pt(300 + 20 * k), Pt(120 + 10 * k), Pt(360), Pt(360))
            ln = arc.line._get_or_add_ln()
            for tag in ("headEnd", "tailEnd"):
                ET.SubElement(ln, f"{_A}{tag}").set("type", end)
        _tb(_slide(prs), "谢谢", 400, 240, 160, 60, 40)
        return _save(prs, tmp_path / f"circle_{end}.pptx")

    contract = {"slide_scenes": _scenes("cover", "toc", "closing")}
    types = lambda pkg: {r.get("type") for r in inspect_package_visual_risks(pkg, contract=contract)}  # noqa: E731
    assert "diagram_or_data_as_toc" not in types(deck("oval"))
    assert "diagram_or_data_as_toc" in types(deck("triangle"))


# ---------------------------------------------------------------------- good-template baseline (vendor samples)

_GOOD = sorted(p.name for p in _FIXTURES.glob("good_tpl_*") if (p / "deck.pptx").is_file())
_ROUND34 = {
    "ghosted_text", "shape_crosses_text", "header_not_in_toc", "nav_toc_mismatch", "nav_active_mismatch",
    "template_emblem_kept", "donor_style_clash", "sample_marker_visible", "toc_sparse", "empty_area",
    "template_sample_image_kept", "title_truncated", "text_wall", "table_font_mixed", "text_spread",
    "parallel_size_mixed", "toc_order_mismatch",
}
# Items the vendor samples really carry by the project's rules, owned elsewhere: 11 pt timeline captions / an 8 pt
# unit label (round-1 type floor) and the chart checks (critic/chart_checks.py, the chart fixer's calibration).
_OWNED_ELSEWHERE = re.compile(r"^(small_body_text|chart_\w+)$")


def _gate(name: str) -> dict[str, Any]:
    d = _FIXTURES / name
    return run_gate_checks(
        Package((d / "deck.pptx").read_bytes()),
        contract=json.loads((d / "contract.json").read_text(encoding="utf-8")),
        render_dir=d / "slides_png",
    )


def _projected(items: list[dict[str, Any]]) -> float:
    dims: dict[str, float] = {}
    caps = [10.0]
    for it in items:
        dim, pts, cap, _why = _GATE_SCORING.get(it["code"], ("scene_structure", 0.5, 7.8, ""))
        dims[dim] = dims.get(dim, 0.0) + pts
        caps.append(cap)
    if items:
        caps.append(REVIEW_ITEMS_SCORE_CAP)
    return round(min([10.0 - sum(min(DIMENSION_MAX_DEDUCTION.get(k, 1.5), v) for k, v in dims.items())] + caps), 2)


def test_baseline_has_eight_vendor_templates() -> None:
    assert len(_GOOD) >= 8, _GOOD


@pytest.mark.parametrize("name", _GOOD)
def test_vendor_sample_slides_get_no_round3_or_round4_items(name: str) -> None:
    out = _gate(name)
    assert not out["hard"], out["hard"]
    assert not out.get("errors"), out.get("errors")
    mine = [it for it in out["review"] if not _OWNED_ELSEWHERE.match(it["code"])]
    assert mine == [], [(i["slide"], i["code"], i["msg"][:80]) for i in mine]
    assert not {i["code"] for i in out["review"]} & _ROUND34
    assert _projected(mine) == 10.0


def test_most_vendor_samples_are_fully_clean() -> None:
    clean = [n for n in _GOOD if not _gate(n)["review"]]
    assert len(clean) >= 4, clean

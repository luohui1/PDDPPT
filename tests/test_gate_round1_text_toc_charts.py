"""Gate round 1, package side: type too small for a hall, TOC chapters the body never shows (hard), chart craft
(value labels that collide, category labels that are not the outline's, charts without data)."""
from __future__ import annotations

import io
from pathlib import Path
import re
from typing import Any
import zipfile

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

from openppt.critic.gate_checks import audit_chart_craft, audit_readability, audit_toc_body
from openppt.critic.quality_scorer import collect_hard_issues, delivery_verdict, score_presentation
from openppt.ooxml.package import Package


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
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    return prs


def _tb(slide: Any, text: str, x: float, y: float, w: float, h: float, pt: float, name: str = "") -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    r = tb.text_frame.paragraphs[0].add_run()
    r.text, r.font.size = text, Pt(pt)
    if name:
        tb.name = name
    return tb


def _scenes(*names: str) -> list[dict[str, Any]]:
    return [{"slide": i, "target_scene": n} for i, n in enumerate(names, start=1)]


# ------------------------------------------------------------------------------------------------ readability


def _text_deck(path: Path, *, body_pt: float, title_pt: float = 28.0, table_rows: int = 0, table_pt: float = 12.0) -> Path:
    prs = _prs()
    blank = prs.slide_layouts[6]
    _tb(prs.slides.add_slide(blank), "封面", 2, 3, 9, 1, 40)
    s2 = prs.slides.add_slide(blank)
    _tb(s2, "全年服务量稳步增长四季度突破五千", 0.6, 0.25, 9.0, 0.8, title_pt, name="TitleBox")
    _tb(s2, "独居高龄老人做饭不便，调研中百分之四十六提出助餐需求。", 1.0, 2.0, 5.5, 1.2, body_pt, name="BodyBox")
    if table_rows:
        tbl = s2.shapes.add_table(table_rows, 3, Inches(7.0), Inches(1.8), Inches(5.6), Inches(4.5)).table
        for r in range(table_rows):
            for c in range(3):
                cell = tbl.cell(r, c)
                cell.text = f"指标{r}{c}"
                for p in cell.text_frame.paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(table_pt)
    _tb(prs.slides.add_slide(blank), "谢谢", 3, 3, 6, 1, 40)
    return _save(prs, path)


def _text_contract(title_slot: bool = True) -> dict[str, Any]:
    slots = [{"slot_id": "s02_t03", "shape_name": "BodyBox", "box_pt": [72, 144, 396, 86.4], "role_hint": "card_body"}]
    if title_slot:
        slots.append({"slot_id": "s02_t00", "shape_name": "TitleBox", "box_pt": [43.2, 18, 648, 57.6], "role_hint": "slide_title"})
    return {"slide_scenes": _scenes("cover", "pain_points", "closing"), "slides": [{"slide": 2, "slots": slots}]}


def test_small_body_text_names_the_slot_and_the_size_to_write(tmp_path: Path) -> None:
    pkg = Package(_text_deck(tmp_path / "d.pptx", body_pt=8.0).read_bytes())
    items = audit_readability(pkg, contract=_text_contract())
    assert [(i["slide"], i["code"]) for i in items] == [(2, "small_body_text")]
    assert items[0]["pt"] == 8.0 and "s02_t03" in items[0]["fix"] and '"sz": 12' in items[0]["fix"]


def test_readable_body_and_title_pass(tmp_path: Path) -> None:
    pkg = Package(_text_deck(tmp_path / "d.pptx", body_pt=14.0).read_bytes())
    assert audit_readability(pkg, contract=_text_contract()) == []


def test_autofit_shrink_counts(tmp_path: Path) -> None:
    deck = _text_deck(tmp_path / "d.pptx", body_pt=14.0)
    raw = deck.read_bytes()
    with zipfile.ZipFile(io.BytesIO(raw)) as zin:
        items = [(i, zin.read(i.filename)) for i in zin.infolist()]
    with zipfile.ZipFile(deck, "w") as zout:
        for info, data in items:
            if info.filename == "ppt/slides/slide2.xml":
                # BodyBox: stored autofit shrink to 70% -> 9.8 pt on screen
                data = data.replace(b"<a:bodyPr", b"<a:bodyPr", 1)
                head, sep, tail = data.partition(b'name="BodyBox"')
                tail = re.sub(rb"<a:bodyPr([^>]*)/>", rb'<a:bodyPr\1><a:normAutofit fontScale="70000"/></a:bodyPr>', tail, count=1)
                tail = re.sub(rb"<a:bodyPr([^>]*)>(?!<a:normAutofit)", rb'<a:bodyPr\1><a:normAutofit fontScale="70000"/>', tail, count=1) if b"normAutofit" not in tail[:600] else tail
                data = head + sep + tail
            zout.writestr(info, data)
    items_r = audit_readability(Package(deck.read_bytes()), contract=_text_contract())
    assert [(i["code"], i["pt"]) for i in items_r] == [("small_body_text", 9.8)]


def test_small_title_text_is_its_own_item(tmp_path: Path) -> None:
    pkg = Package(_text_deck(tmp_path / "d.pptx", body_pt=14.0, title_pt=10.0).read_bytes())
    items = audit_readability(pkg, contract=_text_contract())
    assert [(i["slide"], i["code"]) for i in items] == [(2, "small_title_text")]
    assert "s02_t00" in items[0]["fix"] and '"sz": 16' in items[0]["fix"]


def test_engine_headline_strip_is_judged_as_a_conclusion_line_not_a_title(tmp_path: Path) -> None:
    # rewriter.headline places the full conclusion at 18/16/14pt under a short header tab: 14pt passes the body rule.
    from openppt.rewriter.headline import HEADLINE_SHAPE_NAME

    prs = _prs()
    blank = prs.slide_layouts[6]
    _tb(prs.slides.add_slide(blank), "封面", 2, 3, 9, 1, 40)
    s2 = prs.slides.add_slide(blank)
    _tb(s2, "痛点", 0.6, 0.25, 2.0, 0.8, 28, name="TitleBox")
    _tb(s2, "独居老人助餐需求集中在午餐时段", 0.6, 0.95, 8.0, 0.4, 14, name=HEADLINE_SHAPE_NAME)
    _tb(s2, "独居高龄老人做饭不便，调研中百分之四十六提出助餐需求。", 1.0, 2.0, 5.5, 1.2, 14, name="BodyBox")
    _tb(prs.slides.add_slide(blank), "谢谢", 3, 3, 6, 1, 40)
    pkg = Package(_save(prs, tmp_path / "d.pptx").read_bytes())
    assert audit_readability(pkg, contract=_text_contract()) == []


def test_table_cells_below_10_5pt_say_how_many_rows_fit(tmp_path: Path) -> None:
    # 8 rows in a 324 pt frame: 40 pt per row is room for 12 pt by the rewriter's row formula, so the rows are not
    # the cause (round 2: the fix sets the table size instead of cutting rows; row-limited tables: test_gate_round2).
    pkg = Package(_text_deck(tmp_path / "d.pptx", body_pt=14.0, table_rows=8, table_pt=8.0).read_bytes())
    items = [i for i in audit_readability(pkg, contract=_text_contract()) if i["code"] == "small_table_text"]
    assert len(items) == 1 and items[0]["rows"] == 8 and items[0]["cause"] == "template_size"
    assert '"sz": 10.5' in items[0]["fix"] and "tables.0" in items[0]["fix"] and "拆成两页" not in items[0]["fix"]


def test_source_notes_and_short_numbers_are_exempt(tmp_path: Path) -> None:
    prs = _prs()
    blank = prs.slide_layouts[6]
    _tb(prs.slides.add_slide(blank), "封面", 2, 3, 9, 1, 40)
    s2 = prs.slides.add_slide(blank)
    _tb(s2, "数据来源：服务站台账（示意数据，按季度汇总）", 1, 6.8, 6, 0.4, 8)
    _tb(s2, "2026", 1, 6.0, 2, 0.4, 7)
    _tb(prs.slides.add_slide(blank), "谢谢", 3, 3, 6, 1, 40)
    pkg = Package(_save(prs, tmp_path / "d.pptx").read_bytes())
    assert audit_readability(pkg, contract={"slide_scenes": _scenes("cover", "market_charts", "closing")}) == []


def test_small_text_caps_score_and_blocks_delivery_with_review_item(tmp_path: Path) -> None:
    deck = _text_deck(tmp_path / "d.pptx", body_pt=8.0)
    ev: dict[str, Any] = {}
    q = score_presentation(deck, audit_report=ev, contract=_text_contract())
    assert q["score"] < 8.0 and any(c["cap"] == 7.8 for c in q["triggered_caps"])
    v = delivery_verdict({"audit": ev, "quality_score": q})
    assert v["state"] == "visual_review_required" and "small_body_text@S02" in v["blocking_reasons"]
    assert any(r["code"] == "small_body_text" and "s02_t03" in r["fix"] for r in v["review_list"])


# ----------------------------------------------------------------------------------------------- TOC vs body


def _toc_deck(path: Path, *, header_labels: list[str] | None = None, title_prefix: bool = False,
              divider: bool = False) -> Path:
    prs = _prs()
    blank = prs.slide_layouts[6]
    _tb(prs.slides.add_slide(blank), "项目汇报", 2, 3, 9, 1, 40)
    toc = prs.slides.add_slide(blank)
    _tb(toc, "目录", 1, 0.5, 4, 1, 40)
    _tb(toc, "01 市场分析", 2, 2.5, 4, 0.6, 24)
    _tb(toc, "02 产品方案", 2, 3.5, 4, 0.6, 24)
    if divider:
        _tb(prs.slides.add_slide(blank), "市场分析", 3, 3, 6, 1, 40)
    for i, title in enumerate(("市场规模三年翻番", "核心功能三件事"), start=1):
        s = prs.slides.add_slide(blank)
        _tb(s, (f"0{i} " if title_prefix else "") + title, 0.6, 0.25, 8, 0.8, 28)
        if header_labels:
            _tb(s, header_labels[i - 1], 10.5, 0.3, 2.5, 0.5, 14, name="NavTab")
        _tb(s, "要点内容一二三四五六七八九十，说明这一页的结论和依据。", 1, 2.5, 10, 1, 16)
    _tb(prs.slides.add_slide(blank), "谢谢", 3, 3, 6, 1, 40)
    return _save(prs, path)


def _toc_contract(divider: bool = False) -> dict[str, Any]:
    names = ["cover", "toc"] + (["section_divider"] if divider else []) + ["market_charts", "core_advantages", "closing"]
    off = 1 if divider else 0
    pages = [{"scene": "cover"}, {"scene": "toc"}] + ([{"scene": "section_divider", "chapter": 1}] if divider else []) + [
        {"scene": "market_charts", "chapter": 1, "title": "市场规模三年翻番"},
        {"scene": "core_advantages", "chapter": 2, "title": "核心功能三件事"},
        {"scene": "closing"},
    ]
    return {
        "chapters": ["市场分析", "产品方案"],
        "slide_scenes": _scenes(*names),
        "outline": {"chapters": ["市场分析", "产品方案"], "pages": pages,
                    "page_map": {str(i): i for i in range(1, len(pages) + 1)}},
        "slides": [
            {"slide": 3 + off, "slots": [{"slot_id": f"s0{3 + off}_t01", "shape_name": "NavTab", "box_pt": [756, 21.6, 180, 36], "role_hint": "nav_tab"}]},
            {"slide": 4 + off, "slots": [{"slot_id": f"s0{4 + off}_t01", "shape_name": "NavTab", "box_pt": [756, 21.6, 180, 36], "role_hint": "nav_tab"}]},
        ],
    }


def test_toc_chapters_missing_from_body_block_with_exact_fixes(tmp_path: Path) -> None:
    pkg = Package(_toc_deck(tmp_path / "d.pptx").read_bytes())
    items = audit_toc_body(pkg, contract=_toc_contract())
    assert len(items) == 1 and items[0]["code"] == "toc_chapter_not_in_body" and items[0]["slide"] == 2
    assert items[0]["missing"] == ["市场分析", "产品方案"]
    fix = items[0]["fix"]
    assert "s03_t01" in fix and '"title_prefix"' in fix and "section_divider" in fix
    hard = collect_hard_issues({"gate_checks": {"hard": items}})
    assert [(h["slide"], h["code"]) for h in hard] == [(2, "toc_chapter_not_in_body")]


def test_header_chapter_labels_satisfy_the_toc(tmp_path: Path) -> None:
    pkg = Package(_toc_deck(tmp_path / "d.pptx", header_labels=["市场分析", "产品方案"]).read_bytes())
    assert audit_toc_body(pkg, contract=_toc_contract()) == []


def test_chapter_number_prefix_on_titles_satisfies_the_toc(tmp_path: Path) -> None:
    pkg = Package(_toc_deck(tmp_path / "d.pptx", title_prefix=True).read_bytes())
    assert audit_toc_body(pkg, contract=_toc_contract()) == []


def test_a_divider_covers_its_chapter_only(tmp_path: Path) -> None:
    pkg = Package(_toc_deck(tmp_path / "d.pptx", divider=True).read_bytes())
    items = audit_toc_body(pkg, contract=_toc_contract(divider=True))
    assert len(items) == 1 and items[0]["missing"] == ["产品方案"]


def test_toc_mismatch_blocks_delivery(tmp_path: Path) -> None:
    deck = _toc_deck(tmp_path / "d.pptx")
    ev: dict[str, Any] = {}
    q = score_presentation(deck, audit_report=ev, contract=_toc_contract())
    assert q["score"] <= 7.0
    v = delivery_verdict({"audit": ev, "quality_score": q})
    assert v["state"] == "blocked" and "toc_chapter_not_in_body@S02" in v["blocking_reasons"]


# ------------------------------------------------------------------------------------------------------ charts


def _chart_deck(path: Path, cats: list[str], series: dict[str, list[float]], *, labels: bool, w_in: float = 4.0) -> Path:
    prs = _prs()
    blank = prs.slide_layouts[6]
    _tb(prs.slides.add_slide(blank), "封面", 2, 3, 9, 1, 40)
    s2 = prs.slides.add_slide(blank)
    _tb(s2, "服务量稳步增长", 0.6, 0.25, 8, 0.8, 28)
    cd = CategoryChartData()
    cd.categories = cats
    for name, vals in series.items():
        cd.add_series(name, vals)
    gf = s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.5), Inches(w_in), Inches(4), cd)
    if labels:
        plot = gf.chart.plots[0]
        plot.has_data_labels = True
        plot.data_labels.show_value = True
    _tb(prs.slides.add_slide(blank), "谢谢", 3, 3, 6, 1, 40)
    return _save(prs, path)


def _chart_contract(cats: list[str] | None = None, values: list[float] | None = None) -> dict[str, Any]:
    pages = [{"scene": "cover"}, {"scene": "market_charts", "title": "服务量稳步增长"}, {"scene": "closing"}]
    if cats is not None:
        pages[1]["data"] = {"categories": cats, "series": [{"name": "人次", "values": values}]}
    return {"slide_scenes": _scenes("cover", "market_charts", "closing"), "outline": {"pages": pages}}


def test_crowded_value_labels_are_flagged(tmp_path: Path) -> None:
    cats = [f"{m}月" for m in range(1, 13)]
    deck = _chart_deck(tmp_path / "d.pptx", cats, {"甲": [1200.0 + m for m in range(12)], "乙": [900.0] * 12,
                                                   "丙": [700.0] * 12}, labels=True)
    items = audit_chart_craft(Package(deck.read_bytes()), contract=_chart_contract())
    assert [(i["slide"], i["code"]) for i in items] == [(2, "chart_value_label_overlap")]
    assert "hide_data_labels" in items[0]["fix"]


def test_roomy_value_labels_pass(tmp_path: Path) -> None:
    deck = _chart_deck(tmp_path / "d.pptx", ["一季度", "二季度", "三季度"], {"人次": [3120.0, 4180.0, 5230.0]},
                       labels=True, w_in=8.0)
    assert audit_chart_craft(Package(deck.read_bytes()), contract=_chart_contract()) == []


def test_category_labels_must_be_the_outline_categories(tmp_path: Path) -> None:
    vals = [3120.0, 4180.0, 5230.0]
    deck = _chart_deck(tmp_path / "d.pptx", ["类别 1", "类别 2", "类别 3"], {"人次": vals}, labels=False, w_in=8.0)
    items = audit_chart_craft(Package(deck.read_bytes()), contract=_chart_contract(["一季度", "二季度", "三季度"], vals))
    assert [(i["slide"], i["code"]) for i in items] == [(2, "chart_category_mismatch")]
    assert "一季度" in items[0]["fix"]
    good = _chart_deck(tmp_path / "g.pptx", ["一季度", "二季度", "三季度"], {"人次": vals}, labels=False, w_in=8.0)
    assert audit_chart_craft(Package(good.read_bytes()), contract=_chart_contract(["一季度", "二季度", "三季度"], vals)) == []


def test_category_check_reads_the_matching_block_when_data_is_a_list(tmp_path: Path) -> None:
    vals = [3120.0, 4180.0, 5230.0]
    deck = _chart_deck(tmp_path / "d.pptx", ["类别 1", "类别 2", "类别 3"], {"人次": vals}, labels=False, w_in=8.0)
    contract = _chart_contract()
    contract["outline"]["pages"][1]["data"] = [
        {"categories": ["华东", "华南"], "series": [{"name": "占比", "values": [60, 40]}]},
        {"categories": ["一季度", "二季度", "三季度"], "series": [{"name": "人次", "values": vals}]},
    ]
    items = audit_chart_craft(Package(deck.read_bytes()), contract=contract)
    assert [(i["slide"], i["code"]) for i in items] == [(2, "chart_category_mismatch")]
    assert "一季度" in items[0]["fix"] and "华东" not in items[0]["fix"]


def test_chart_without_data_is_flagged(tmp_path: Path) -> None:
    deck = _chart_deck(tmp_path / "d.pptx", ["A", "B", "C"], {"系列 1": [0.0, 0.0, 0.0]}, labels=False, w_in=8.0)
    items = audit_chart_craft(Package(deck.read_bytes()), contract=_chart_contract())
    assert [(i["slide"], i["code"]) for i in items] == [(2, "chart_without_data")]
    assert "hide_charts" in items[0]["fix"]

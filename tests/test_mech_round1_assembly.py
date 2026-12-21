"""Round-1 assembly / rewrite mechanics: connector healing, picture frames, chart title + unit, slot semantics,
swap carry-over, headline band, table row growth, two data blocks, slot map."""
from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Pt

from openppt.ooxml.connectors import dangling_glue, heal_dangling_connectors, heal_package_connectors, snapshot_shape_ids
from openppt.ooxml.package import Package

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"


def _zmap(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(str(path)) as z:
        return {n: z.read(n) for n in z.namelist() if not n.endswith("/")}


def _zip(zmap: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for k, v in zmap.items():
            z.writestr(k, v)
    return buf.getvalue()


def _png(path: Path, color=(40, 120, 200)) -> Path:
    Image.new("RGB", (64, 48), color).save(str(path))
    return path


# ---- D: connectors --------------------------------------------------------------------------------------------------


def _glued_deck(tmp_path: Path) -> Path:
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    a = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(50), Pt(50), Pt(100), Pt(60))
    b = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(400), Pt(50), Pt(100), Pt(60))
    cx = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(150), Pt(80), Pt(400), Pt(80))
    cx.begin_connect(a, 3)
    cx.end_connect(b, 1)
    cx2 = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(50), Pt(200), Pt(400), Pt(200))
    cx2.begin_connect(a, 2)
    b.name = "Target B"
    p = tmp_path / "glued.pptx"
    prs.save(str(p))
    return p


def test_connector_to_removed_shape_is_dropped_and_package_validates(tmp_path: Path) -> None:
    zmap = _zmap(_glued_deck(tmp_path))
    part = "ppt/slides/slide1.xml"
    prior = snapshot_shape_ids(zmap)
    root = ET.fromstring(zmap[part])
    target = next(sp for sp in root.iter(f"{{{P}}}sp") if sp.find(f".//{{{P}}}cNvPr").get("name") == "Target B")
    target.getparent().remove(target)
    zmap[part] = ET.tostring(root)
    assert any(e["code"] == "MISSING_CONNECTOR_TARGET" for e in Package(_zip(zmap)).validate())

    res = heal_package_connectors(zmap, prior)
    assert res == {"connectors_dropped": 1, "connector_refs_stripped": 0, "dangling_left": 0}
    root2 = ET.fromstring(zmap[part])
    assert len(list(root2.iter(f"{{{P}}}cxnSp"))) == 1  # the connector glued to the kept shape stays
    assert not any(e["code"] == "MISSING_CONNECTOR_TARGET" for e in Package(_zip(zmap)).validate())


def test_glue_to_a_never_existing_id_is_only_unglued() -> None:
    xml = (
        f'<p:spTree xmlns:p="{P}" xmlns:a="{A}">'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="a"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr></p:sp>'
        '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="3" name="line"/><p:cNvCxnSpPr>'
        '<a:stCxn id="2" idx="0"/><a:endCxn id="99" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr></p:cxnSp>'
        "</p:spTree>"
    )
    root = ET.fromstring(xml)
    res = heal_dangling_connectors(root, prior_ids={"2", "3"})
    assert res == {"connectors_dropped": 0, "connector_refs_stripped": 1}
    assert len(list(root.iter(f"{{{P}}}cxnSp"))) == 1 and dangling_glue(root) == []
    # Unknown history (None): a connector glued to a missing shape is removed.
    root = ET.fromstring(xml)
    assert heal_dangling_connectors(root, None)["connectors_dropped"] == 1


def test_assembly_heal_never_removes(tmp_path: Path) -> None:
    zmap = _zmap(_glued_deck(tmp_path))
    part = "ppt/slides/slide1.xml"
    root = ET.fromstring(zmap[part])
    target = next(sp for sp in root.iter(f"{{{P}}}sp") if sp.find(f".//{{{P}}}cNvPr").get("name") == "Target B")
    target.getparent().remove(target)
    zmap[part] = ET.tostring(root)
    res = heal_package_connectors(zmap, {})
    assert res["connectors_dropped"] == 0 and res["connector_refs_stripped"] == 1 and res["dangling_left"] == 0


# ---- C: picture frames ----------------------------------------------------------------------------------------------


def test_hidden_picture_takes_its_frame_and_border(tmp_path: Path) -> None:
    from openppt.rewriter.pic_frames import picture_frame_shapes, world_boxes

    img = _png(tmp_path / "a.png")
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    # Picture 1: grouped with its frame and shadow.
    grp = s.shapes.add_group_shape()
    shadow = grp.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(56), Pt(106), Pt(200), Pt(150))
    frame = grp.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(50), Pt(100), Pt(200), Pt(150))
    pic1 = grp.shapes.add_picture(str(img), Pt(58), Pt(108), Pt(184), Pt(134))
    # Picture 2: loose, inside an enclosing border; a caption under it stays.
    border = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(380), Pt(100), Pt(220), Pt(170))
    pic2 = s.shapes.add_picture(str(img), Pt(390), Pt(110), Pt(200), Pt(150))
    caption = s.shapes.add_textbox(Pt(380), Pt(280), Pt(220), Pt(24))
    caption.text_frame.text = "图注"
    # A text card nearby that must not be taken for a frame.
    card = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(640), Pt(100), Pt(200), Pt(170))
    card.text_frame.text = "要点卡片"

    tree = s.shapes._spTree
    boxes = world_boxes(tree)
    area = 720.0 * 540.0
    out1 = picture_frame_shapes(pic1._element, boxes[pic1._element], tree, slide_area=area, boxes=boxes)
    assert grp._element in out1  # the whole group (frame + shadow + picture) goes
    out2 = picture_frame_shapes(
        pic2._element, boxes[pic2._element], tree, slide_area=area, boxes=boxes, keep_boxes=[boxes[caption._element]],
    )
    assert border._element in out2
    assert caption._element not in out2 and card._element not in out2
    assert frame._element not in out2 and shadow._element not in out2


def test_frame_holding_kept_text_is_not_removed(tmp_path: Path) -> None:
    from openppt.rewriter.pic_frames import picture_frame_shapes, world_boxes

    img = _png(tmp_path / "b.png")
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    panel = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(40), Pt(80), Pt(300), Pt(260))
    pic = s.shapes.add_picture(str(img), Pt(60), Pt(100), Pt(260), Pt(150))
    txt = s.shapes.add_textbox(Pt(60), Pt(270), Pt(260), Pt(50))
    txt.text_frame.text = "保留的说明文字"
    tree = s.shapes._spTree
    boxes = world_boxes(tree)
    out = picture_frame_shapes(pic._element, boxes[pic._element], tree, slide_area=720.0 * 540.0, boxes=boxes,
                               keep_boxes=[boxes[txt._element]])
    assert panel._element not in out


# ---- I: chart title + unit ------------------------------------------------------------------------------------------


def _chart_deck(tmp_path: Path, *, own_title: bool) -> Path:
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    cd = CategoryChartData()
    cd.categories = ["2023", "2024"]
    cd.add_series("营收", (1.0, 2.0))
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(60), Pt(100), Pt(500), Pt(320), cd).chart
    ch.has_title = own_title
    if own_title:
        tf = ch.chart_title.text_frame
        tf.text = "旧标题第一行"
        tf.add_paragraph().text = "旧标题第二行"
    ch.value_axis.has_title = own_title
    if own_title:
        ch.value_axis.axis_title.text_frame.text = "旧轴标题"
    p = tmp_path / ("chart_t.pptx" if own_title else "chart_n.pptx")
    prs.save(str(p))
    return p


def _chart_parts(zmap: dict[str, bytes]) -> tuple[str, str | None]:
    cp = next(n for n in zmap if n.startswith("ppt/charts/chart") and n.endswith(".xml"))
    xp = next((n for n in zmap if n.startswith("ppt/embeddings/") and n.endswith(".xlsx")), None)
    return cp, xp


def test_chart_own_title_takes_title_and_unit_axis_title_untouched(tmp_path: Path) -> None:
    from openppt.rewriter.faithful_rewriter import update_chart_in_place

    zmap = _zmap(_chart_deck(tmp_path, own_title=True))
    cp, xp = _chart_parts(zmap)
    notes: list[str] = []
    spec = {"categories": ["2023", "2024"], "series": [{"name": "营收", "values": [3.5, 4.2]}], "title": "营收增长", "unit": "亿元"}
    assert update_chart_in_place(zmap, cp, xp, spec, {}, notes=notes)
    root = ET.fromstring(zmap[cp])
    own = root.find(f"{{{C}}}chart/{{{C}}}title")
    txt = "".join(t.text or "" for t in own.iter(f"{{{A}}}t"))
    assert txt == "营收增长（亿元）"
    assert len(own.findall(f".//{{{A}}}p")) == 1
    ax_t = root.find(f".//{{{C}}}valAx/{{{C}}}title")
    assert "旧轴标题" in "".join(t.text or "" for t in ax_t.iter(f"{{{A}}}t"))
    assert notes == []


def test_chart_without_title_puts_unit_on_value_axis_and_reports_title(tmp_path: Path) -> None:
    from openppt.rewriter.faithful_rewriter import update_chart_in_place

    zmap = _zmap(_chart_deck(tmp_path, own_title=False))
    cp, xp = _chart_parts(zmap)
    notes: list[str] = []
    spec = {"categories": ["2023", "2024"], "series": [{"name": "营收", "values": [3.5, 4.2]}], "title": "营收增长", "unit": "亿元"}
    assert update_chart_in_place(zmap, cp, xp, spec, {}, notes=notes)
    root = ET.fromstring(zmap[cp])
    own = root.find(f"{{{C}}}chart/{{{C}}}title")
    assert own is None or "营收增长" not in "".join(t.text or "" for t in own.iter(f"{{{A}}}t"))
    ax_t = root.find(f".//{{{C}}}valAx/{{{C}}}title")
    assert ax_t is not None and "亿元" in "".join(t.text or "" for t in ax_t.iter(f"{{{A}}}t"))
    assert any("营收增长" in n and "标题槽" in n for n in notes)


# ---- recursion guard ------------------------------------------------------------------------------------------------


def test_self_matching_placeholder_does_not_recurse(tmp_path: Path) -> None:
    from openppt.rewriter.faithful_rewriter import rewrite_deck_in_place

    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[1])
    s.shapes.title.text = "标题"
    s.placeholders[1].text = "正文"
    src = tmp_path / "ph.pptx"
    prs.save(str(src))
    zmap = _zmap(src)
    # Make the layout body placeholder inherit from itself (type + idx point at its own layout entry).
    lay = next(n for n in zmap if n.startswith("ppt/slideLayouts/slideLayout2.xml"))
    zmap[lay] = zmap[lay].replace(b'<p:ph idx="1"/>', b'<p:ph type="body" idx="1"/>')
    src.write_bytes(_zip(zmap))
    out = tmp_path / "out.pptx"
    rewrite_deck_in_place(src, {"slides": {"1": {"slots": {}}}}, out)
    assert out.is_file()


# ---- F: slot semantics, carry-over ----------------------------------------------------------------------------------


def _card_slots() -> dict[str, dict]:
    slots = {
        "t00": {"eff_role": "slide_title", "box": (40, 20, 200, 40), "cap": 5, "lines": 1, "max_pt": 28},
        "t01": {"eff_role": "slide_kicker", "box": (40, 70, 640, 28), "cap": 30, "lines": 1, "max_pt": 16},
    }
    for i in range(3):
        x = 40 + i * 300
        slots[f"h{i}"] = {"eff_role": "card_title", "box": (x, 200, 220, 30), "cap": 8, "lines": 1, "max_pt": 18}
        slots[f"b{i}"] = {"eff_role": "card_body", "box": (x, 236, 240, 90), "cap": 48, "lines": 3, "max_pt": 12}
    return slots


def test_slot_info_cards_pairs_and_title_plan() -> None:
    from openppt.rewriter.slot_semantics import build_slot_info

    info, cards, plan, _more = build_slot_info(_card_slots(), slide_size=(960.0, 540.0))
    assert [(c["head"], c["body"]) for c in cards] == [("h0", "b0"), ("h1", "b1"), ("h2", "b2")]
    assert [c["pos"] for c in cards] == ["r1c1", "r1c2", "r1c3"]
    assert info["h1"].startswith("heading | <=8字") and "配 b1" in info["h1"]
    assert plan["title_slot"] == "t00" and plan["headline_slot"] == "t01"
    assert "完整标题位" in info["t01"]


def test_nav_bar_is_not_the_page_title() -> None:
    from openppt.rewriter.slot_semantics import build_slot_info

    slots = {f"n{i}": {"eff_role": "slide_title", "box": (60 + 150 * i, 20, 120, 36), "cap": 4, "lines": 1, "max_pt": 24}
             for i in range(5)}
    slots["h0"] = {"eff_role": "card_title", "box": (60, 200, 200, 30), "cap": 8, "lines": 1, "max_pt": 18}
    slots["b0"] = {"eff_role": "card_body", "box": (60, 236, 220, 80), "cap": 40, "lines": 3, "max_pt": 12}
    info, _cards, plan, _ = build_slot_info(slots, slide_size=(960.0, 540.0))
    assert all(info[f"n{i}"].startswith("nav") for i in range(5))
    assert plan["title_slot"] is None and "headline" in plan["rule"]


def test_chart_labels_and_header_slot() -> None:
    from openppt.rewriter.slot_semantics import build_slot_info, chart_title_guide, nearest_header_slot

    slots = {
        "hd": {"eff_role": "card_title", "box": (100, 150, 300, 28), "cap": 12, "lines": 1, "max_pt": 18},
        "lb": {"eff_role": "card_body", "box": (150, 260, 60, 20), "cap": 4, "lines": 1, "max_pt": 11},
    }
    chart_box = (100, 190, 400, 260)
    info, _c, _p, _m = build_slot_info(slots, chart_boxes={"0": chart_box}, slide_size=(960.0, 540.0))
    assert info["lb"].startswith("chart_label") and "图表0" in info["lb"]
    roles = {k: v.split(" | ")[0] for k, v in info.items()}
    hdr = nearest_header_slot(chart_box, {k: v["box"] for k, v in slots.items()}, roles)
    assert hdr == "hd"
    assert "hd" in chart_title_guide(chart_box, False, True, hdr) and "数值轴" in chart_title_guide(chart_box, False, True, hdr)


def test_carry_over_moves_text_by_role_and_reports_unplaced() -> None:
    from openppt.rewriter.slot_semantics import build_slot_info, carry_over_slide

    old_slots = _card_slots()
    info, cards, plan, more = build_slot_info(old_slots, slide_size=(960.0, 540.0))
    old_tpl = {"slots": {k: f"[{k} | 1行<={v['cap']}字] 示例" for k, v in old_slots.items()}, "_slot_info": info, "_cards": cards,
               "_title_plan": plan}
    filled = {
        "slots": {"t00": "增长", "t01": "三年营收翻番，利润率同步提升", "h0": "规模", "b0": "营收 3.5 亿", "h1": "利润",
                  "b1": "利润率 18%", "h2": "客户", "b2": "客户 1200 家"},
        "headline": "三年营收翻番",
        "charts": {"0": {"categories": ["a", "b"], "series": [{"name": "s", "values": [1, 2]}]}},
    }
    # The new page has only two cards and no chart.
    new_slots = {k: v for k, v in old_slots.items() if k not in ("h2", "b2")}
    n_info, n_cards, n_plan, _ = build_slot_info(new_slots, slide_size=(960.0, 540.0))
    new_tpl = {"slots": {k: f"[{k} | 1行<={v['cap']}字] 示例" for k, v in new_slots.items()}, "_slot_info": n_info, "_cards": n_cards,
               "_title_plan": n_plan, "hide_slots": []}
    entry, unplaced = carry_over_slide(filled, old_tpl, new_tpl)
    assert entry["slots"]["h1"] == "利润" and entry["slots"]["b1"] == "利润率 18%"
    assert entry["slots"]["t01"] == "三年营收翻番，利润率同步提升"
    assert entry["headline"] == "三年营收翻番"
    froms = {u["from"] for u in unplaced}
    assert {"h2", "b2", "charts"} <= froms


def test_carry_over_into_spec_writes_entry_and_backup(tmp_path: Path) -> None:
    from openppt.rewriter.slot_semantics import build_slot_info, carry_over_into_spec

    slots = _card_slots()
    info, cards, plan, _ = build_slot_info(slots, slide_size=(960.0, 540.0))
    tpl = {"slots": {k: f"[{k} | 1行<=48字] 示例" for k in slots}, "_slot_info": info, "_cards": cards, "_title_plan": plan}
    spec_p = tmp_path / "rewrite_spec.json"
    spec_p.write_text(json.dumps({"slides": {"3": {"slots": {"h0": "规模", "b0": "营收 3.5 亿"}}}}, ensure_ascii=False), encoding="utf-8")
    rep = carry_over_into_spec(str(spec_p), 3, tpl, tpl)
    assert rep["ok"] and rep["placed"] == 2 and rep["unplaced"] == []
    new_spec = json.loads(spec_p.read_text(encoding="utf-8"))
    assert new_spec["slides"]["3"]["slots"]["h0"] == "规模"
    assert Path(rep["old_entry_backup"]).is_file()


# ---- G: headline band -----------------------------------------------------------------------------------------------


def test_headline_band_found_under_header_and_none_when_full(tmp_path: Path) -> None:
    from openppt.rewriter.headline import find_headline_band, place_headline_strip

    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    hdr = s.shapes.add_textbox(Pt(40), Pt(20), Pt(120), Pt(40))
    hdr.text_frame.text = "痛点"
    body = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(40), Pt(200), Pt(880), Pt(300))
    body.text_frame.text = "正文"
    tree = s.shapes._spTree
    found = find_headline_band(tree, "末端配送成本占比超过三成", (960.0, 540.0), anchor_x=40.0)
    assert found is not None
    (x, y, w, h), pt = found
    assert y >= 60.0 and y + h <= 200.0 and pt == 18.0 and abs(x - 40.0) < 1.0
    box = place_headline_strip(tree, "末端配送成本占比超过三成", (960.0, 540.0), shape_id=900, font_family="微软雅黑",
                               color_hex="1F2937", anchor_x=40.0)
    assert box is not None and "末端配送成本占比超过三成" in ET.tostring(tree, encoding="unicode")
    # No free band: a large panel fills everything under the header.
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    s2.shapes.add_textbox(Pt(40), Pt(20), Pt(120), Pt(40)).text_frame.text = "痛点"
    s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(0), Pt(64), Pt(960), Pt(250))
    assert find_headline_band(s2.shapes._spTree, "末端配送成本占比超过三成", (960.0, 540.0)) is None


# ---- H: table rows --------------------------------------------------------------------------------------------------


def _table_frame(tmp_path: Path, height_pt: float):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    gf = s.shapes.add_table(3, 3, Pt(60), Pt(100), Pt(600), Pt(height_pt))
    tbl = gf.table
    for c in range(3):
        tbl.cell(1, c).fill.solid()
        tbl.cell(1, c).fill.fore_color.rgb = RGBColor(0xEE, 0xEE, 0xEE)
        tbl.cell(2, c).fill.solid()
        tbl.cell(2, c).fill.fore_color.rgb = RGBColor(0xDD, 0xEE, 0xFF)
    return gf._element


def _rows_spec(n: int) -> list[list[str]]:
    return [["项目", "数值", "说明"]] + [[f"第{i}项", str(i * 10), "说明"] for i in range(1, n)]


def _fill_hex(tc) -> str:
    clr = tc.find(f"{{{A}}}tcPr/{{{A}}}solidFill/{{{A}}}srgbClr")
    return clr.get("val") if clr is not None else ""


def test_table_grows_rows_with_banding(tmp_path: Path) -> None:
    from openppt.rewriter.faithful_rewriter import update_table_in_place

    frame = _table_frame(tmp_path, 90)
    report: dict = {}
    assert update_table_in_place(frame, _rows_spec(7), {}, max_frame_h_pt=360.0, report=report)
    rows = frame.findall(f".//{{{A}}}tr")
    assert len(rows) == 7 and report["rows_added"] == 4 and report["rows_dropped"] == 0
    texts = ["".join(t.text or "" for t in r.findall(f".//{{{A}}}t")) for r in rows]
    assert texts[6].startswith("第6项60")
    bands = [_fill_hex(r.find(f"{{{A}}}tc")) for r in rows[1:]]
    assert bands == ["EEEEEE", "DDEEFF"] * 3
    assert report.get("body_pt", 99) >= 9.5


def test_table_reports_rows_it_cannot_fit(tmp_path: Path) -> None:
    from openppt.rewriter.faithful_rewriter import update_table_in_place

    frame = _table_frame(tmp_path, 60)
    report: dict = {}
    assert update_table_in_place(frame, _rows_spec(9), {}, max_frame_h_pt=80.0, report=report)
    rows = frame.findall(f".//{{{A}}}tr")
    assert len(rows) == report["rows_fit"] == 4 and report["rows_dropped"] == 5


# ---- I: two data blocks ---------------------------------------------------------------------------------------------


def _blk(vals: list[float]) -> dict:
    return {"categories": ["a", "b"], "series": [{"name": "s", "values": vals}], "unit": "%", "source": "x"}


def test_outline_accepts_a_list_of_data_blocks() -> None:
    from openppt.outline import check_outline, check_scaffold

    outline = {"topic": "x", "pages": [{"scene": "market_charts", "title": "两项指标都在涨", "data": [_blk([1, 2]), _blk([3, 4])]}]}
    codes = {x["code"] for x in check_outline(outline)}
    assert "data_invalid" not in codes and "page_empty" not in codes
    bad = {"topic": "x", "pages": [{"scene": "market_charts", "title": "两项", "data": [_blk([1, 2]), _blk([3])]}]}
    msgs = [x["msg"] for x in check_outline(bad) if x["code"] == "data_invalid"]
    assert msgs and "第2组" in msgs[0]

    chart = {"categories": ["a"], "series": [], "is_decorative": False}
    contract = {"slides": [{"slide": 1, "slots": [], "charts": [dict(chart, chart_idx=0), dict(chart, chart_idx=1)]}]}
    issues = check_scaffold(outline, contract, {"slides": {"1": {"slots": {}}}}, {1: 1})
    assert not [x for x in issues if x["code"] in ("charts_extra", "chart_without_data", "data_blocks_extra")]
    three = {"topic": "x", "pages": [{"scene": "market_charts", "title": "x", "data": [_blk([1, 2])] * 3}]}
    issues3 = check_scaffold(three, contract, {"slides": {"1": {"slots": {}}}}, {1: 1})
    assert [x["code"] for x in issues3] == ["data_blocks_extra"]


def test_annotate_maps_blocks_to_charts() -> None:
    from openppt.outline import annotate_spec_template

    outline = {"topic": "x", "pages": [{"scene": "market_charts", "title": "两项指标都在涨", "data": [_blk([1, 2]), _blk([3, 4])]}]}
    spec = {"slides": {"1": {"slots": {}, "charts": {"0": {}, "1": {}}}}}
    annotate_spec_template(spec, outline, {1: 1})
    note = spec["slides"]["1"]["_outline"]
    assert note["chart_data_map"] == {"0": 1, "1": 2} and len(note["data_blocks"]) == 2
    assert note["data"]["series"][0]["values"] == [1, 2]


# ---- F: slot map ----------------------------------------------------------------------------------------------------


def test_slot_map_labels_a_copy(tmp_path: Path) -> None:
    from openppt.rewriter.slot_map import build_slot_map_pptx

    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.shapes.add_textbox(Pt(40), Pt(20), Pt(300), Pt(40)).text_frame.text = "标题"
    s.shapes.add_textbox(Pt(40), Pt(100), Pt(300), Pt(80)).text_frame.text = "正文"
    src = tmp_path / "deck.pptx"
    prs.save(str(src))
    before = src.read_bytes()
    contract = {
        "slide_size_pt": [720, 540],
        "slides": [{
            "slide": 1, "part": "ppt/slides/slide1.xml",
            "slots": [{"slot_id": "s01_t00", "box_pt": [40, 20, 300, 40]}, {"slot_id": "s01_t01", "box_pt": [40, 100, 300, 80]}],
            "replaceable_pics": [{"pic_idx": 0, "box_pt": [400, 100, 200, 150]}],
            "charts": [], "tables": [],
        }],
    }
    spec_tpl = {"slides": {"1": {"slots": {"s01_t00": "[x]", "s01_t01": "[y]"}, "hide_slots": ["s01_t01"],
                                 "_slot_info": {"s01_t00": "title | <=12字"}}}}
    out = tmp_path / "map" / "slot_map.pptx"
    res = build_slot_map_pptx(src, out, contract=contract, spec_template=spec_tpl)
    assert res["labels"] == 3 and src.read_bytes() == before
    xml = _zmap(out)["ppt/slides/slide1.xml"].decode("utf-8")
    assert "s01_t00 title&lt;=12" in xml or "s01_t00 title<=12" in xml
    assert "s01_t01 ×" in xml and "pic 0" in xml


def test_scaffold_table_shape_counts_rows_the_rewriter_can_add() -> None:
    from openppt.outline import check_scaffold

    table = {"columns": ["项目", "数值", "说明"], "rows": [[f"第{i}项", str(i), "x"] for i in range(1, 7)], "source": "x"}
    outline = {"topic": "x", "pages": [{"scene": "comparison_table", "title": "六项指标对比", "table": table}]}
    spec = {"slides": {"1": {"slots": {}}}}
    roomy = {"slide_size_pt": [960, 540], "slides": [{"slide": 1, "slots": [], "tables": [
        {"table_idx": 0, "rows": 4, "cols": 3, "box_pt": [60, 120, 800, 120]}]}]}
    assert not [x for x in check_scaffold(outline, roomy, spec, {1: 1}) if x["code"] == "table_shape"]
    cramped = {"slide_size_pt": [960, 540], "slides": [{"slide": 1, "slots": [], "tables": [
        {"table_idx": 0, "rows": 4, "cols": 3, "box_pt": [60, 430, 800, 80]}]}]}
    shape = [x for x in check_scaffold(outline, cramped, spec, {1: 1}) if x["code"] == "table_shape"]
    assert shape and "拆到下一页" in shape[0]["fix"]


def test_rewrite_grows_table_and_reports_overflow(tmp_path: Path) -> None:
    from openppt.rewriter.faithful_rewriter import rewrite_deck_in_place

    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.shapes.add_textbox(Pt(40), Pt(20), Pt(500), Pt(40)).text_frame.text = "指标对比"
    s.shapes.add_table(3, 3, Pt(60), Pt(100), Pt(800), Pt(90))
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    s2.shapes.add_textbox(Pt(40), Pt(20), Pt(500), Pt(40)).text_frame.text = "指标对比"
    s2.shapes.add_table(3, 3, Pt(60), Pt(100), Pt(800), Pt(60))
    s2.shapes.add_textbox(Pt(60), Pt(190), Pt(800), Pt(40)).text_frame.text = "表下说明"
    src = tmp_path / "tbl.pptx"
    prs.save(str(src))
    out = tmp_path / "tbl_out.pptx"
    spec = {"slides": {
        "1": {"tables": {"0": {"cells": _rows_spec(8)}}},
        "2": {"tables": {"0": {"cells": _rows_spec(12)}}},
    }}
    res = rewrite_deck_in_place(src, spec, out)
    z = _zmap(out)
    r1 = ET.fromstring(z["ppt/slides/slide1.xml"]).findall(f".//{{{A}}}tr")
    r2 = ET.fromstring(z["ppt/slides/slide2.xml"]).findall(f".//{{{A}}}tr")
    assert len(r1) == 8
    assert 3 <= len(r2) < 12  # bounded by the caption under the table
    assert res.get("table_rows_added", 0) >= 5
    assert any(u["slide"] == 2 for u in res.get("table_rows_unplaced") or [])
    assert any("拆成两页" in w for w in res.get("spec_warnings") or [])


def test_rewrite_places_headline_strip_once(tmp_path: Path) -> None:
    from openppt.rewriter.faithful_rewriter import rewrite_deck_in_place

    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    for _ in range(2):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.shapes.add_textbox(Pt(40), Pt(20), Pt(160), Pt(40)).text_frame.text = "痛点"
        s.shapes.add_textbox(Pt(40), Pt(260), Pt(860), Pt(200)).text_frame.text = "正文说明"
    src = tmp_path / "hl.pptx"
    prs.save(str(src))
    out = tmp_path / "hl_out.pptx"
    sent = "末端配送成本占比超过三成"
    res = rewrite_deck_in_place(src, {"slides": {
        "1": {"headline": sent},
        "2": {"headline": sent, "slots": {"s02_t01": sent}},
    }}, out)
    placed = res.get("headlines_placed") or []
    assert [p["slide"] for p in placed if "strip_box" in p] == [1]
    xml1 = _zmap(out)["ppt/slides/slide1.xml"].decode("utf-8")
    assert xml1.count(sent) == 1 and "OpenPPT Headline" in xml1

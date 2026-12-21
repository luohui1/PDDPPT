"""Round-3 chart defects (judged r2 decks): template axis scaling that does not fit new data, data written into an
invisible helper series, unreadable small chart text, ``chart_type: auto`` keeping a pie for a category comparison,
and the chart readability gate (critic/chart_checks.py)."""
from __future__ import annotations

import io
from pathlib import Path
import zipfile

from lxml import etree as ET
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Pt

import openppt.cli  # noqa: F401  (import order: cli before scene_bank)
from openppt.ooxml.package import Package
from openppt.rewriter import chart_fit as cf
from openppt.rewriter.faithful_rewriter import update_chart_in_place

C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_C = f"{{{C}}}"
_A = f"{{{A}}}"


def _zmap(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(str(path)) as z:
        return {n: z.read(n) for n in z.namelist() if not n.endswith("/")}


def _zip(zmap: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for k, v in zmap.items():
            z.writestr(k, v)
    return buf.getvalue()


def _deck(tmp_path: Path, charts: list[tuple[XL_CHART_TYPE, list[str], dict[str, list[float]], tuple[float, float, float, float]]], name: str = "d.pptx") -> Path:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    for kind, cats, series, (x, y, w, h) in charts:
        s = prs.slides.add_slide(prs.slide_layouts[6])
        cd = CategoryChartData()
        cd.categories = cats
        for n, v in series.items():
            cd.add_series(n, v)
        s.shapes.add_chart(kind, Pt(x), Pt(y), Pt(w), Pt(h), cd)
    p = tmp_path / name
    prs.save(str(p))
    return p


def _chart_part(zmap: dict[str, bytes], k: int = 1) -> str:
    return f"ppt/charts/chart{k}.xml" if f"ppt/charts/chart{k}.xml" in zmap else sorted(n for n in zmap if n.startswith("ppt/charts/chart"))[k - 1]


def _patch(zmap: dict[str, bytes], part: str, fn) -> None:
    root = ET.fromstring(zmap[part])
    fn(root)
    zmap[part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def _val_ax(root: ET._Element) -> ET._Element:
    return next(ax for ax in root.iter(f"{_C}valAx") if not cf.is_deleted(ax))


def _fix_scale(root: ET._Element, *, major: float, mx: float | None = None, mn: float | None = None, font_sz: int | None = None) -> None:
    ax = _val_ax(root)
    if font_sz is not None:  # template-like chart text (python-pptx defaults to 18 pt)
        for d in root.iter(f"{_A}defRPr"):
            d.set("sz", str(font_sz))
    sc = ax.find(f"{_C}scaling")
    if mx is not None:
        cf._set_scaling(sc, "max", mx)
    if mn is not None:
        cf._set_scaling(sc, "min", mn)
    cf._set_axis_unit(ax, "majorUnit", major)
    cf._set_axis_unit(ax, "minorUnit", major * 0.375)


def _add_helper_area(root: ET._Element) -> None:
    """S11 template shape: a transparent '辅助' area series (mirroring the line) before the visible line."""
    pa = root.find(f".//{_C}plotArea")
    line = pa.find(f"{_C}lineChart")
    area = ET.Element(f"{_C}areaChart")
    ET.SubElement(area, f"{_C}grouping", val="standard")
    ET.SubElement(area, f"{_C}varyColors", val="0")
    ser = ET.fromstring(ET.tostring(line.find(f"{_C}ser")))
    ser.find(f"{_C}idx").set("val", "1")
    ser.find(f"{_C}order").set("val", "1")
    for v in ser.iter(f"{_C}tx"):
        for t in v.iter(f"{_C}v"):
            t.text = "辅助"
    for old in ser.findall(f"{_C}spPr") + ser.findall(f"{_C}marker") + ser.findall(f"{_C}smooth"):
        ser.remove(old)
    sp = ET.fromstring(
        f'<c:spPr xmlns:c="{C}" xmlns:a="{A}"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="0ACFF0"><a:alpha val="0"/>'
        f'</a:srgbClr></a:gs><a:gs pos="100000"><a:srgbClr val="0ACFF0"><a:alpha val="0"/></a:srgbClr></a:gs></a:gsLst>'
        f'<a:lin ang="5400000" scaled="1"/></a:gradFill><a:ln><a:noFill/></a:ln></c:spPr>'
    )
    ser.insert(3, sp)
    area.append(ser)
    for a in line.findall(f"{_C}axId"):
        area.append(ET.fromstring(ET.tostring(a)))
    line.addprevious(area)
    lsp = line.find(f"{_C}ser/{_C}spPr")
    if lsp is None:
        lsp = ET.SubElement(line.find(f"{_C}ser"), f"{_C}spPr")
        line.find(f"{_C}ser").insert(3, lsp)
    for ch in list(lsp):
        lsp.remove(ch)
    lsp.append(ET.fromstring(f'<a:ln xmlns:a="{A}" w="12700"><a:solidFill><a:srgbClr val="868686"/></a:solidFill></a:ln>'))


# ---------------------------------------------------------------------------------------------------- value axes


def test_fixed_major_unit_is_recomputed_to_fit_small_frame(tmp_path: Path) -> None:
    """r2_saas S11: majorUnit 500 on a 1500..3000 template axis, new data 420..11700 in a 188x83 pt frame."""
    zmap = _zmap(_deck(tmp_path, [(XL_CHART_TYPE.LINE, ["2020", "2021", "2022", "2023"], {"区域 1": [1733.9, 2046.1, 2455.3, 2946.4]}, (520, 250, 188, 83))]))
    cp = _chart_part(zmap)
    _patch(zmap, cp, lambda r: _fix_scale(r, major=500, mx=3000, mn=1500, font_sz=900))
    spec = {"chart_type": "auto", "categories": ["2025", "2026E", "2027E", "2028E"], "series": [{"name": "SaaS订阅收入", "values": [420, 1800, 5200, 11700]}]}
    assert update_chart_in_place(zmap, cp, None, spec, {}, chart_box_pt=(520, 250, 188, 83))
    sc = cf.axis_scale(_val_ax(ET.fromstring(zmap[cp])))
    assert sc["max"] >= 11700 and sc["min"] == 0
    n_ticks = (sc["max"] - sc["min"]) / sc["major"] + 1
    assert 3 <= n_ticks <= 5, sc


def test_stacked_axis_with_too_large_step_gets_a_finer_one(tmp_path: Path) -> None:
    """r2_saas S08: stacked bars summing to 240 under a template majorUnit 1000 (one interval, flat bars)."""
    zmap = _zmap(_deck(tmp_path, [(XL_CHART_TYPE.COLUMN_STACKED, ["Q1", "Q2"], {"a": [1000, 2000], "b": [500, 800], "c": [100, 300]}, (65, 324, 200, 152))]))
    cp = _chart_part(zmap)
    _patch(zmap, cp, lambda r: _fix_scale(r, major=1000))
    spec = {"categories": ["2025Q1", "2025Q2"], "series": [{"name": "基础版", "values": [70, 140]}, {"name": "专业版", "values": [38, 75]}, {"name": "旗舰版", "values": [12, 25]}]}
    assert update_chart_in_place(zmap, cp, None, spec, {}, chart_box_pt=(65, 324, 200, 152))
    sc = cf.axis_scale(_val_ax(ET.fromstring(zmap[cp])))
    assert 240 <= sc["max"] <= 400 and sc["major"] <= 100


def test_display_units_and_log_base_that_do_not_fit_are_dropped() -> None:
    xml = (
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/>'
        '<c:grouping val="clustered"/><c:varyColors val="0"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef>'
        '<c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>8</c:v></c:pt></c:numCache>'
        '</c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling>'
        '<c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>'
        '<c:valAx><c:axId val="2"/><c:scaling><c:logBase val="10"/><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>'
        '<c:axPos val="l"/><c:crossAx val="1"/><c:dispUnits><c:builtInUnit val="thousands"/></c:dispUnits></c:valAx>'
        '</c:plotArea></c:chart></c:chartSpace>'
    )
    root = ET.fromstring(xml)
    changed = cf.fit_value_axes(root, frame_pt=(300, 200))
    assert "logBase" in changed and "dispUnits" in changed
    assert root.find(f".//{_C}logBase") is None and root.find(f".//{_C}dispUnits") is None


def test_pick_scale_keeps_ticks_within_the_axis_height() -> None:
    for hi, max_int in ((11700, 3), (4100, 3), (650, 8), (0.074, 6), (97.4, 4)):
        a0, a1, st = cf.pick_scale(0.0, hi, 5, max_int)
        assert a1 >= hi and a0 == 0
        assert round((a1 - a0) / st) <= max_int


# ------------------------------------------------------------------------------------------------ series mapping


def test_data_goes_to_visible_series_and_helper_mirrors_it(tmp_path: Path) -> None:
    """r2_saas S11 / S04: the first spec series used to land in the transparent '辅助' area (blank chart)."""
    zmap = _zmap(_deck(tmp_path, [(XL_CHART_TYPE.LINE, ["2020", "2021", "2022", "2023"], {"区域 1": [1733.9, 2046.1, 2455.3, 2946.4]}, (520, 250, 188, 83))]))
    cp = _chart_part(zmap)
    _patch(zmap, cp, _add_helper_area)
    spec = {"chart_type": "auto", "categories": ["2025", "2026E", "2027E", "2028E"], "series": [{"name": "SaaS订阅收入", "values": [420, 1800, 5200, 11700]}]}
    assert update_chart_in_place(zmap, cp, None, spec, {}, chart_box_pt=(520, 250, 188, 83))
    root = ET.fromstring(zmap[cp])
    sers = {cf.local(g): s for g, s in cf.all_series(root)}
    assert cf.ser_name(sers["lineChart"]) == "SaaS订阅收入"
    assert cf.ser_values(sers["lineChart"]) == [420, 1800, 5200, 11700]
    assert cf.ser_values(sers["areaChart"]) == [420, 1800, 5200, 11700]  # helper mirrors, keeps its own name
    assert cf.ser_name(sers["areaChart"]) == "辅助"


def test_extra_spec_series_are_cloned_not_dropped(tmp_path: Path) -> None:
    """r2_saas S04 chart 1: two spec series, one visible template line -> the second series must still show."""
    zmap = _zmap(_deck(tmp_path, [(XL_CHART_TYPE.LINE, ["2020", "2021", "2022"], {"平台注册人数": [1.2, 7.3, 21.3]}, (56, 270, 254, 195))]))
    cp = _chart_part(zmap)
    _patch(zmap, cp, _add_helper_area)
    notes: list[str] = []
    spec = {"chart_type": "auto", "categories": ["2024", "2025", "2026"], "series": [{"name": "活跃跨境卖家", "values": [4.2, 6.8, 10.5]}, {"name": "SaaS渗透卖家", "values": [1.2, 2.2, 3.6]}]}
    assert update_chart_in_place(zmap, cp, None, spec, {}, chart_box_pt=(56, 270, 254, 195), notes=notes)
    root = ET.fromstring(zmap[cp])
    lines = [s for g, s in cf.all_series(root) if cf.local(g) == "lineChart"]
    assert [cf.ser_name(s) for s in lines] == ["活跃跨境卖家", "SaaS渗透卖家"]
    assert cf._first_color(lines[0]) != cf._first_color(lines[1])
    assert any("复制" in n for n in notes)


def test_same_coloured_data_series_get_distinct_colours() -> None:
    xml = (
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/>'
        '<c:grouping val="clustered"/><c:varyColors val="0"/>'
        + "".join(
            f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:spPr><a:solidFill><a:srgbClr val="0ACFF0"/></a:solidFill></c:spPr>'
            f'<c:val><c:numRef><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{i + 1}</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>'
            for i in range(2)
        )
        + '<c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>'
    )
    root = ET.fromstring(xml)
    pairs, _m, notes = cf.assign_series_to_template(root, 2)
    assert len(pairs) == 2 and cf._first_color(pairs[0][0]) != cf._first_color(pairs[1][0]) and notes


# ------------------------------------------------------------------------------------------------ text / labels


def test_small_chart_text_is_raised_to_the_floor(tmp_path: Path) -> None:
    """r2_yanglao S03: engine-built cylinder charts in 244x113 pt frames had 7 pt axis text."""
    zmap = _zmap(_deck(tmp_path, [(XL_CHART_TYPE.COLUMN_CLUSTERED, ["一季度", "二季度", "三季度", "四季度"], {"满意度": [95.2, 95.8, 96.4, 97.4]}, (669, 241, 244, 113))]))
    cp = _chart_part(zmap)
    spec = {"chart_type": "cylinder_3d", "unit": "%", "categories": ["一季度", "二季度", "三季度", "四季度"], "series": [{"name": "满意度", "values": [95.2, 95.8, 96.4, 97.4]}], "show_pedestal": False, "show_trend_arrow": False}
    assert update_chart_in_place(zmap, cp, None, spec, {}, chart_box_pt=(669, 241, 244, 113))
    root = ET.fromstring(zmap[cp])
    for ax in list(root.iter(f"{_C}catAx")) + list(root.iter(f"{_C}valAx")):
        if not cf.is_deleted(ax):
            assert cf.element_font_pt(ax, root) >= cf.MIN_CHART_PT


def test_font_floor_scales_with_slide_width() -> None:
    root = ET.fromstring(
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:valAx><c:axId val="1"/><c:delete val="0"/>'
        '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr></a:p></c:txPr></c:valAx></c:plotArea></c:chart></c:chartSpace>'
    )
    assert cf.enforce_font_floor(root, slide_w_pt=1280.0) == 1
    assert root.find(f".//{_A}defRPr").get("sz") == "1200"


def test_crowded_category_labels_shrink_then_turn_with_shorter_suggestion() -> None:
    def chart(cats: list[str], sz: int) -> ET._Element:
        pts = "".join(f'<c:pt idx="{i}"><c:v>{c}</c:v></c:pt>' for i, c in enumerate(cats))
        return ET.fromstring(
            f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/>'
            f'<c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:strCache><c:ptCount val="{len(cats)}"/>{pts}</c:strCache></c:strRef></c:cat></c:ser>'
            '<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/>'
            f'<c:txPr><a:bodyPr rot="0" vertOverflow="ellipsis"/><a:p><a:pPr><a:defRPr sz="{sz}"/></a:pPr></a:p></c:txPr><c:crossAx val="2"/></c:catAx>'
            '</c:plotArea></c:chart></c:chartSpace>'
        )
    # two categories slightly too wide at 14 pt -> smaller type, no rotation
    r2 = chart(["2026Q1", "2026Q2"], 1400)
    assert cf.fit_category_axis(r2, ["2026Q1", "2026Q2"], frame_pt=(110, 200)) == []
    assert int(r2.find(f".//{_C}catAx//{_A}defRPr").get("sz")) < 1400 and cf.label_rotation(r2.find(f".//{_C}catAx")) == 0
    # four year labels at the 9 pt floor -> turned 45 degrees, note quotes shorter labels
    cats = ["2025", "2026E", "2027E", "2028E"]
    r4 = chart(cats, 900)
    notes = cf.fit_category_axis(r4, cats, frame_pt=(120, 90))
    assert cf.label_rotation(r4.find(f".//{_C}catAx")) == -2700000
    assert notes and '"categories": ["25", "26E", "27E", "28E"]' in notes[0]


def test_shorter_labels_never_split_a_number() -> None:
    assert cf.shorter_labels(["2025Q1", "2025Q2"], 3.0) == ["25Q1", "25Q2"]
    assert cf.shorter_labels(["A组甲", "A组乙"], 1.5) == ["甲", "乙"]
    assert all(s for s in cf.shorter_labels(["2025", "2026E"], 2.5))


def test_manual_legend_no_longer_squeezes_the_plot_and_fits_its_entries() -> None:
    root = ET.fromstring(
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/>'
        + "".join(f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:tx><c:v>{n}</c:v></c:tx></c:ser>' for i, n in enumerate(["传统工具转化", "一体化SaaS转化"]))
        + '</c:barChart></c:plotArea><c:legend><c:legendPos val="r"/><c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/>'
        '<c:x val="0.27"/><c:y val="0.04"/><c:w val="0.3"/><c:h val="0.1"/></c:manualLayout></c:layout>'
        '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1200"/></a:pPr></a:p></c:txPr></c:legend></c:chart></c:chartSpace>'
    )
    changed = cf.fit_legend(root, (238, 225))
    assert root.find(f".//{_C}legendPos").get("val") == "t"
    w = float(root.find(f".//{_C}legend//{_C}w").get("val"))
    x = float(root.find(f".//{_C}legend//{_C}x").get("val"))
    assert "legend w" in changed and w * 238 >= 2 * 12 * 6 and x + w <= 1.0


# ------------------------------------------------------------------------------------------------ auto chart type


def test_data_shape_classification() -> None:
    assert cf.data_shape(["2024", "2025", "2026"], [{"values": [1, 2, 3]}]) == "time"
    assert cf.data_shape(["1-2月", "3-4月", "5-6月"], [{"values": [1, 2, 3]}]) == "time"
    assert cf.data_shape(["一季度", "二季度", "三季度", "四季度"], [{"values": [95, 96, 96, 97]}]) == "time"
    assert cf.data_shape(["线上", "线下", "其他"], [{"values": [55, 35, 10]}]) == "share"
    assert cf.data_shape(["YOLOv5s", "YOLOv8n", "本文"], [{"values": [0.85, 0.87, 0.91]}]) == "category"
    assert cf.data_shape(["A", "B", "C"], [{"values": [1200, 1500, 1800]}, {"values": [0.12, 0.15, 0.2]}]) == "two_measures"


def test_auto_converts_pie_for_category_comparison_and_keeps_pie_for_shares(tmp_path: Path) -> None:
    """r2_yolo: S067's pie / doughnut / line charts were kept for model-accuracy comparisons (Haiku forced column_3d)."""
    deck = _deck(tmp_path, [
        (XL_CHART_TYPE.PIE, ["类别一", "类别二", "类别三", "类别四"], {"销售额": [8.2, 3.2, 1.4, 1.2]}, (480, 200, 420, 300)),
        (XL_CHART_TYPE.PIE, ["类别一", "类别二", "类别三"], {"销售额": [8.2, 3.2, 1.4]}, (480, 200, 420, 300)),
        (XL_CHART_TYPE.LINE, ["类别 1", "类别 2", "类别 3"], {"系列 1": [4.3, 2.5, 3.5]}, (480, 200, 420, 300)),
    ])
    zmap = _zmap(deck)
    notes: list[str] = []
    cmp_spec = {"chart_type": "auto", "categories": ["YOLOv5s", "YOLOv7-tiny", "YOLOv8n", "YOLOv8s（本文）"], "series": [{"name": "mAP@0.5", "values": [0.85, 0.86, 0.87, 0.91]}]}
    assert update_chart_in_place(zmap, _chart_part(zmap, 1), None, cmp_spec, {}, chart_box_pt=(480, 200, 420, 300), notes=notes)
    r1 = ET.fromstring(zmap[_chart_part(zmap, 1)])
    assert r1.find(f".//{_C}pieChart") is None and r1.find(f".//{_C}barChart") is not None
    assert r1.find(f".//{_C}catAx") is not None and r1.find(f".//{_C}valAx") is not None
    assert cf.ser_values(next(s for _g, s in cf.all_series(r1))) == [0.85, 0.86, 0.87, 0.91]
    assert any("auto" in n and "饼图" in n for n in notes)
    share_spec = {"chart_type": "auto", "categories": ["线上", "线下", "其他"], "series": [{"name": "占比", "values": [55, 35, 10]}]}
    assert update_chart_in_place(zmap, _chart_part(zmap, 2), None, share_spec, {}, chart_box_pt=(480, 200, 420, 300))
    assert ET.fromstring(zmap[_chart_part(zmap, 2)]).find(f".//{_C}pieChart") is not None
    ts_spec = {"chart_type": "auto", "categories": ["2024", "2025", "2026"], "series": [{"name": "收入", "values": [1, 2, 3]}]}
    assert update_chart_in_place(zmap, _chart_part(zmap, 3), None, ts_spec, {}, chart_box_pt=(480, 200, 420, 300))
    assert ET.fromstring(zmap[_chart_part(zmap, 3)]).find(f".//{_C}lineChart") is not None
    out = tmp_path / "out.pptx"
    out.write_bytes(_zip(zmap))
    assert Presentation(str(out)).slides  # still opens


def test_auto_alternates_columns_and_bars_across_a_deck() -> None:
    def pie() -> ET._Element:
        return ET.fromstring(
            f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:layout/><c:pieChart><c:varyColors val="1"/>'
            '<c:ser><c:idx val="0"/><c:order val="0"/><c:dPt><c:idx val="0"/><c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></c:spPr></c:dPt>'
            '<c:val><c:numRef><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>'
            '</c:pieChart></c:plotArea></c:chart></c:chartSpace>'
        )
    key = 987654321
    kinds = []
    for _ in range(3):
        r = pie()
        cf.auto_chart_type(r, ["甲", "乙", "丙", "丁"], [{"values": [3, 5, 2, 4]}], (420, 300), deck_key=key)
        bd = r.find(f".//{_C}barDir")
        kinds.append(bd.get("val"))
        assert r.find(f".//{_C}ser/{_C}spPr/{_A}solidFill/{_A}schemeClr").get("val") == "accent1"  # template colour kept
    assert kinds[0] != kinds[1] and kinds[1] != kinds[2]


# ------------------------------------------------------------------------------------------------ gate


def _gate(path: Path) -> dict:
    from openppt.critic.chart_checks import audit_chart_readability

    return audit_chart_readability(Package(path.read_bytes()))


def test_gate_flags_stacked_tick_labels_as_hard_with_fix(tmp_path: Path) -> None:
    p = _deck(tmp_path, [(XL_CHART_TYPE.LINE, ["2025", "2026E", "2027E", "2028E"], {"SaaS订阅收入": [420, 1800, 5200, 11700]}, (520, 250, 188, 83))])
    zmap = _zmap(p)
    _patch(zmap, _chart_part(zmap), lambda r: _fix_scale(r, major=500))
    bad = tmp_path / "bad.pptx"
    bad.write_bytes(_zip(zmap))
    res = _gate(bad)
    hard = [h for h in res["hard"] if h["code"] == "chart_axis_unreadable"]
    assert hard and hard[0]["slide"] == 1 and "rewrite" in hard[0]["fix"] and "charts.0" in hard[0]["fix"]
    # the rewriter's own output passes
    assert update_chart_in_place(zmap, _chart_part(zmap), None, {"chart_type": "auto", "categories": ["2025", "2026E", "2027E", "2028E"], "series": [{"name": "SaaS订阅收入", "values": [420, 1800, 5200, 11700]}]}, {}, chart_box_pt=(520, 250, 188, 83))
    good = tmp_path / "good.pptx"
    good.write_bytes(_zip(zmap))
    assert not [h for h in _gate(good)["hard"] if h["code"] == "chart_axis_unreadable"]


def test_gate_review_items_range_legend_font_crowding(tmp_path: Path) -> None:
    p = _deck(tmp_path, [
        (XL_CHART_TYPE.COLUMN_STACKED, ["2025Q1", "2025Q2"], {"基础版": [70, 140], "系列 2": [0, 0]}, (65, 324, 200, 152)),
        (XL_CHART_TYPE.COLUMN_CLUSTERED, ["健康叶片", "早疫病", "晚疫病", "叶霉病", "灰叶斑病", "细菌斑点病", "花叶病毒病"], {"样本数": [420, 310, 290, 180, 160, 140, 200]}, (100, 200, 260, 160)),
    ])
    zmap = _zmap(p)

    def first(r: ET._Element) -> None:
        _fix_scale(r, major=1000)
        if r.find(f".//{_C}legend") is None:
            ET.SubElement(r.find(f"{_C}chart"), f"{_C}legend").append(ET.Element(f"{_C}legendPos", val="b"))

    def second(r: ET._Element) -> None:
        for ax in r.iter(f"{_C}catAx", f"{_C}valAx"):
            ax.append(ET.fromstring(f'<c:txPr xmlns:c="{C}" xmlns:a="{A}"><a:bodyPr/><a:p><a:pPr><a:defRPr sz="700"/></a:pPr></a:p></c:txPr>'))

    _patch(zmap, _chart_part(zmap, 1), first)
    _patch(zmap, _chart_part(zmap, 2), second)
    bad = tmp_path / "bad2.pptx"
    bad.write_bytes(_zip(zmap))
    codes = {(i["slide"], i["code"]) for i in _gate(bad)["review"]}
    assert (1, "chart_axis_range") in codes
    assert (1, "chart_legend_unfilled") in codes
    assert (2, "chart_font_small") in codes
    crowded = [i for i in _gate(bad)["review"] if i["code"] == "chart_category_crowded"]
    assert crowded and '"categories"' in crowded[0]["fix"]


def test_gate_flags_three_identical_data_pages(tmp_path: Path) -> None:
    charts = [
        (XL_CHART_TYPE.COLUMN_CLUSTERED, ["早疫病", "晚疫病", "叶霉病"], {"减产率": [12.5, 18.3, 9.7]}, (480, 200, 420, 300)),
        (XL_CHART_TYPE.COLUMN_CLUSTERED, ["健康", "早疫病", "晚疫病"], {"样本数": [420, 310, 290]}, (480, 200, 420, 300)),
        (XL_CHART_TYPE.COLUMN_CLUSTERED, ["YOLOv5s", "YOLOv8n", "本文"], {"mAP": [0.85, 0.87, 0.91]}, (480, 200, 420, 300)),
    ]
    res = _gate(_deck(tmp_path, charts))
    mono = [i for i in res["review"] if i["code"] == "chart_monotony"]
    assert mono and mono[0]["pages"] == [1, 2, 3] and '"chart_type"' in mono[0]["fix"]
    res2 = _gate(_deck(tmp_path, charts[:2], name="two.pptx"))
    assert not [i for i in res2["review"] if i["code"] == "chart_monotony"]


def test_gate_is_wired_into_run_gate_checks(tmp_path: Path) -> None:
    from openppt.critic.gate_checks import run_gate_checks

    p = _deck(tmp_path, [(XL_CHART_TYPE.LINE, ["2025", "2026E", "2027E", "2028E"], {"收入": [420, 1800, 5200, 11700]}, (520, 250, 188, 83))])
    zmap = _zmap(p)
    _patch(zmap, _chart_part(zmap), lambda r: _fix_scale(r, major=500))
    res = run_gate_checks(Package(_zip(zmap)))
    assert "chart_readability" not in (res.get("errors") or {})
    assert any(h["code"] == "chart_axis_unreadable" for h in res["hard"])

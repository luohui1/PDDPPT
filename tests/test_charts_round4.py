"""Round-4 chart fixes: gate calibration (round-3 review #1 #4 #6), tracks kept (#7), skip-on-error (#11), per-run
column / bar alternation that pages share (#12, kept template charts too), template categories for the data shape
(#13), finish_built_chart keeping a smaller category font (#5), thin / low-contrast series on dark slides
(r2_saas S11), template percent formats on non-fractions, a lone small chart (r3_waste P3), and the
``figure-style`` tool for figures the AI draws with matplotlib (r2_yolo P11, r3_load P6)."""
from __future__ import annotations

import io
import json
from pathlib import Path
import zipfile

from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Pt

import openppt.cli  # noqa: F401  (import order: cli before scene_bank)
from openppt.ooxml.package import Package
from openppt.palettes import wcag_contrast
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


def _deck(tmp_path: Path, charts: list, *, bg: str | None = None, name: str = "d.pptx") -> Path:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    for kind, cats, series, (x, y, w, h) in charts:
        s = prs.slides.add_slide(prs.slide_layouts[6])
        if bg:
            s.background.fill.solid()
            s.background.fill.fore_color.rgb = RGBColor.from_string(bg)
        cd = CategoryChartData()
        cd.categories = cats
        for n, v in series.items():
            cd.add_series(n, v)
        s.shapes.add_chart(kind, Pt(x), Pt(y), Pt(w), Pt(h), cd)
    p = tmp_path / name
    prs.save(str(p))
    return p


def _charts(zmap: dict[str, bytes]) -> list[str]:
    return sorted(n for n in zmap if n.startswith("ppt/charts/chart") and n.endswith(".xml"))


def _patch(zmap: dict[str, bytes], part: str, fn) -> None:
    root = ET.fromstring(zmap[part])
    fn(root)
    zmap[part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def _gate(data: bytes, **kw) -> dict:
    from openppt.critic.chart_checks import audit_chart_readability

    return audit_chart_readability(Package(data), **kw)


def _codes(items: list[dict], code: str) -> list[dict]:
    return [i for i in items if i["code"] == code]


def _set_fonts(root: ET._Element, sz: int) -> None:
    for ax in root.iter(f"{_C}catAx", f"{_C}valAx"):
        tx = ax.find(f"{_C}txPr")
        if tx is None:
            ax.append(ET.fromstring(f'<c:txPr xmlns:c="{C}" xmlns:a="{A}"><a:bodyPr/><a:p><a:pPr><a:defRPr sz="{sz}"/></a:pPr></a:p></c:txPr>'))
    for d in root.iter(f"{_A}defRPr"):
        d.set("sz", str(sz))


def _line_style(root: ET._Element, hx: str, w_emu: int) -> None:
    ser = root.find(f".//{_C}lineChart/{_C}ser")
    for old in ser.findall(f"{_C}spPr"):
        ser.remove(old)
    sp = ET.fromstring(f'<c:spPr xmlns:c="{C}" xmlns:a="{A}"><a:ln w="{w_emu}"><a:solidFill><a:srgbClr val="{hx}"/></a:solidFill></a:ln></c:spPr>')
    ser.find(f"{_C}tx").addnext(sp)


# ------------------------------------------------------------------------------------------- gate calibration


def test_axis_unreadable_is_hard_only_when_labels_collide(tmp_path: Path) -> None:
    """Review #1: 0-100 step 10 (11 ticks) at 12 pt in a 400x220 frame reads fine in PowerPoint -> never hard."""
    zmap = _zmap(_deck(tmp_path, [(XL_CHART_TYPE.COLUMN_CLUSTERED, ["甲", "乙", "丙", "丁"], {"得分": [35, 62, 80, 97]}, (100, 150, 400, 220))]))
    cp = _charts(zmap)[0]

    def tight(r: ET._Element) -> None:
        _set_fonts(r, 1200)
        ax = next(a for a in r.iter(f"{_C}valAx"))
        cf._set_scaling(ax.find(f"{_C}scaling"), "max", 100)
        cf._set_scaling(ax.find(f"{_C}scaling"), "min", 0)
        cf._set_axis_unit(ax, "majorUnit", 10)

    _patch(zmap, cp, tight)
    res = _gate(_zip(zmap))
    assert not _codes(res["hard"], "chart_axis_unreadable")
    # 25 ticks in the same frame do collide -> hard
    _patch(zmap, cp, lambda r: cf._set_axis_unit(next(a for a in r.iter(f"{_C}valAx")), "majorUnit", 4))
    assert _codes(_gate(_zip(zmap))["hard"], "chart_axis_unreadable")


def test_data_only_in_transparent_helper_is_hard(tmp_path: Path) -> None:
    """Review #4: the visible series is empty, the numbers sit in a transparent '辅助' series -> a blank chart."""
    zmap = _zmap(_deck(tmp_path, [(XL_CHART_TYPE.COLUMN_CLUSTERED, ["Q1", "Q2", "Q3"], {"收入": [1, 2, 3], "辅助": [5, 7, 9]}, (100, 150, 400, 240))]))

    def blank(r: ET._Element) -> None:
        s0, s1 = r.findall(f".//{_C}ser")
        for pt in s0.findall(f"{_C}val//{_C}pt"):
            pt.getparent().remove(pt)
        s1.find(f"{_C}tx").addnext(ET.fromstring(
            f'<c:spPr xmlns:c="{C}" xmlns:a="{A}"><a:solidFill><a:srgbClr val="0ACFF0"><a:alpha val="0"/></a:srgbClr></a:solidFill></c:spPr>'
        ))

    _patch(zmap, _charts(zmap)[0], blank)
    hard = _codes(_gate(_zip(zmap))["hard"], "chart_data_invisible")
    assert hard and "看不到任何数据" in hard[0]["msg"]


def test_font_small_fix_swaps_assembled_deck_with_scene(tmp_path: Path) -> None:
    """Review #6: the fix must run swap-slide on assembled.pptx with --spec-template and --scene (like the gate)."""
    zmap = _zmap(_deck(tmp_path, [(XL_CHART_TYPE.COLUMN_CLUSTERED, ["甲", "乙", "丙"], {"数量": [3, 5, 4]}, (100, 150, 300, 200))]))
    _patch(zmap, _charts(zmap)[0], lambda r: _set_fonts(r, 600))
    contract = {"slides": [{"slide": 1, "charts": [{"chart_idx": 0}]}], "slide_scenes": [{"slide": 1, "target_scene": "data_dashboard"}]}
    item = _codes(_gate(_zip(zmap), contract=contract)["review"], "chart_font_small")[0]
    assert "swap-slide work/assembled.pptx" in item["fix"] and "--spec-template work/spec_template.json" in item["fix"]
    assert "--scene data_dashboard" in item["fix"] and "final.pptx" not in item["fix"]


# ----------------------------------------------------------------------------------------- rewriter: charts


def test_progress_track_is_kept_and_rescaled(tmp_path: Path) -> None:
    """Review #7: an opaque '背景' track (100/100/100) behind the data stays, stretched to the new data."""
    zmap = _zmap(_deck(tmp_path, [(XL_CHART_TYPE.BAR_CLUSTERED, ["A", "B", "C"], {"完成率": [40, 60, 80], "背景": [100, 100, 100]}, (100, 150, 400, 240))]))
    cp = _charts(zmap)[0]
    spec = {"chart_type": "auto", "categories": ["华东", "华南", "华北", "西部"], "series": [{"name": "门店数", "values": [120, 300, 450, 90]}]}
    notes: list[str] = []
    assert update_chart_in_place(zmap, cp, None, spec, {}, chart_box_pt=(100, 150, 400, 240), notes=notes)
    infos = cf.series_infos(ET.fromstring(zmap[cp]))
    track = [i for i in infos if i["helper"]]
    assert len(track) == 1 and len(set(track[0]["old_vals"])) == 1 and track[0]["old_vals"][0] >= 450
    assert len(track[0]["old_vals"]) == 4  # one bar per category
    assert any("底轨" in n for n in notes)
    assert not _codes(_gate(_zip(zmap))["review"] + _gate(_zip(zmap))["hard"], "chart_data_invisible")


def test_chart_fit_errors_are_skipped_and_the_chart_restored(monkeypatch) -> None:
    """Review #11: an odd chart never breaks the rewrite; the chart keeps its template look and a note says so."""
    root = ET.fromstring(
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/>'
        '<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt>'
        '<c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart>'
        '<c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>'
        '<c:valAx><c:axId val="2"/><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>'
    )
    before = ET.tostring(root)

    def boom(*_a, **_k):
        raise KeyError("odd")

    monkeypatch.setattr(cf, "fit_value_axes", boom)
    notes: list[str] = []
    assert cf.fit_native_chart(root, ["a", "b"], (300, 200), notes=notes) == []
    assert ET.tostring(root) == before and notes and "跳过" in notes[0]
    monkeypatch.undo()
    # a category axis without c:scaling (allowed by the schema) turns into horizontal bars without AttributeError
    assert cf.set_bar_direction(root, True)
    cat = root.find(f".//{_C}catAx")
    assert cat.find(f"{_C}scaling/{_C}orientation").get("val") == "maxMin" and cat.find(f"{_C}axPos").get("val") == "l"


def _col_tpl() -> ET._Element:
    return ET.fromstring(
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/>'
        '<c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></c:spPr>'
        '<c:val><c:numRef><c:numCache><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>'
        '<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
        '<c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/>'
        '</c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/><c:crosses val="autoZero"/></c:valAx></c:plotArea></c:chart></c:chartSpace>'
    )


def _bar_dir(r: ET._Element) -> str:
    return r.find(f".//{_C}barDir").get("val")


def test_kept_column_charts_alternate_by_page_and_small_multiples_match() -> None:
    """Review #12 + SKILL: per-run state (no id() key), kept template column charts alternate between data pages,
    and the charts of one page keep one direction."""
    cats, ser = ["甲", "乙", "丙", "丁"], [{"name": "量", "values": [3, 5, 2, 4]}]
    state: list = []
    dirs = {}
    for page, n in ((3, 1), (5, 2), (7, 1)):
        for k in range(n):
            r = _col_tpl()
            cf.auto_chart_type(r, cats, ser, (420, 300), deck_state=state, page=page)
            dirs[(page, k)] = _bar_dir(r)
    assert dirs[(3, 0)] == "col" and dirs[(5, 0)] == "bar" and dirs[(5, 1)] == "bar" and dirs[(7, 0)] == "col"
    r = _col_tpl()  # a new run starts fresh: nothing leaks from the previous deck
    cf.auto_chart_type(r, cats, ser, (420, 300), deck_state=[], page=3)
    assert _bar_dir(r) == "col"


def test_series_without_categories_use_the_template_categories(tmp_path: Path) -> None:
    """Review #13: series only (no categories) on a yearly line template stays a line (time series)."""
    zmap = _zmap(_deck(tmp_path, [(XL_CHART_TYPE.LINE, ["2021", "2022", "2023", "2024"], {"营收": [1, 2, 3, 4]}, (100, 150, 400, 240))]))
    cp = _charts(zmap)[0]
    assert update_chart_in_place(zmap, cp, None, {"chart_type": "auto", "series": [{"name": "营收", "values": [5, 8, 9, 12]}]}, {},
                                 chart_box_pt=(100, 150, 400, 240), deck_state=[], page=2)
    root = ET.fromstring(zmap[cp])
    assert root.find(f".//{_C}lineChart") is not None and root.find(f".//{_C}barChart") is None


def test_finish_built_chart_keeps_a_smaller_category_font() -> None:
    """Review #5: the shrunk category font (no note, font floor unchanged) must not be thrown away."""
    cats = ["春山新芽", "夏果茶饮", "秋桂乌龙"]
    pts = "".join(f'<c:pt idx="{i}"><c:v>{c}</c:v></c:pt>' for i, c in enumerate(cats))
    xml = (
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/>'
        f'<c:ser><c:idx val="0"/><c:order val="0"/><c:cat><c:strRef><c:strCache><c:ptCount val="3"/>{pts}</c:strCache></c:strRef></c:cat></c:ser>'
        '<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:delete val="0"/><c:axPos val="b"/>'
        '<c:txPr><a:bodyPr rot="0"/><a:p><a:pPr><a:defRPr sz="1400"/></a:pPr></a:p></c:txPr><c:crossAx val="2"/></c:catAx>'
        '</c:plotArea></c:chart></c:chartSpace>'
    ).encode()
    out = cf.finish_built_chart(xml, (0, 0, 170, 150), 960.0, cats, [])
    assert out != xml
    assert int(ET.fromstring(out).find(f".//{_C}catAx//{_A}defRPr").get("sz")) < 1400


# ------------------------------------------------------------------------------- series contrast / line width


def test_thin_dark_line_on_dark_slide_is_widened_and_recoloured(tmp_path: Path) -> None:
    """r2_saas S11: a 0.75 pt dark-blue line on a dark-blue slide -> 2.25 pt in a theme accent that reads; the gate
    flags the template chart (chart_series_low_contrast) with a colors fix and passes the rewriter's output."""
    zmap = _zmap(_deck(tmp_path, [(XL_CHART_TYPE.LINE, ["2025", "2026", "2027", "2028"], {"收入": [420, 1800, 5200, 11700]}, (120, 150, 420, 240))], bg="0B1A33"))
    cp = _charts(zmap)[0]
    _patch(zmap, cp, lambda r: _line_style(r, "1F3864", 9525))
    item = _codes(_gate(_zip(zmap))["review"], "chart_series_low_contrast")
    assert item and '"colors": ["#' in item[0]["fix"] and "线宽" in item[0]["msg"]

    slide_part = "ppt/slides/slide1.xml"
    sl_root = ET.fromstring(zmap[slide_part])
    frame = next(el for el in sl_root.iter("{http://schemas.openxmlformats.org/presentationml/2006/main}graphicFrame"))
    bd = cf.frame_backdrop(zmap, slide_part, sl_root, frame)
    assert bd[0] and wcag_contrast(bd[0], "0B1A33") < 1.2 and bd[1].get("accent1")
    notes: list[str] = []
    spec = {"chart_type": "auto", "categories": ["2025", "2026", "2027", "2028"], "series": [{"name": "收入", "values": [420, 1800, 5200, 11700]}]}
    assert update_chart_in_place(zmap, cp, None, spec, {}, chart_box_pt=(120, 150, 420, 240), notes=notes, backdrop=bd)
    ln = ET.fromstring(zmap[cp]).find(f".//{_C}lineChart/{_C}ser/{_C}spPr/{_A}ln")
    assert int(ln.get("w")) >= int(cf.MIN_LINE_PT * 12700) - 1
    new = ln.find(f".//{_A}srgbClr").get("val")
    assert wcag_contrast(new, "0B1A33") >= cf.LINE_CONTRAST and any("对比度" in n for n in notes)
    assert not _codes(_gate(_zip(zmap))["review"], "chart_series_low_contrast")


def test_spec_colors_are_reported_not_replaced() -> None:
    root = ET.fromstring(
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:layout/><c:lineChart><c:grouping val="standard"/>'
        '<c:ser><c:idx val="0"/><c:order val="0"/><c:spPr><a:ln w="28575"><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill></a:ln></c:spPr>'
        '<c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>'
        '</c:ser><c:axId val="1"/><c:axId val="2"/></c:lineChart></c:plotArea></c:chart></c:chartSpace>'
    )
    notes: list[str] = []
    cf.ensure_series_visible(root, "0B1A33", {"accent1": "1F3864", "accent2": "00B0F0"}, keep_colors=True, notes=notes)
    assert root.find(f".//{_A}srgbClr").get("val") == "1F3864" and notes and "#00B0F0" in notes[0]
    cf.ensure_series_visible(root, "0B1A33", {"accent1": "1F3864", "accent2": "00B0F0"})
    assert root.find(f".//{_A}srgbClr").get("val") == "00B0F0"


def test_template_percent_format_on_whole_numbers_is_reset(tmp_path: Path) -> None:
    """r3_tea P7: the template's 0% axis showed 2.1 times a month as 210%."""
    zmap = _zmap(_deck(tmp_path, [(XL_CHART_TYPE.COLUMN_CLUSTERED, ["Q1", "Q2", "Q3", "Q4"], {"复购": [0.2, 0.3, 0.4, 0.5]}, (100, 150, 400, 240))]))
    cp = _charts(zmap)[0]

    def pct(r: ET._Element) -> None:
        ax = next(a for a in r.iter(f"{_C}valAx"))
        nf = ax.find(f"{_C}numFmt")
        if nf is None:
            nf = ET.Element(f"{_C}numFmt")
            ax.find(f"{_C}axPos").addnext(nf)
        nf.set("formatCode", "0%")
        nf.set("sourceLinked", "0")
        for k, pt in enumerate(r.findall(f".//{_C}val//{_C}pt")):
            pt.find(f"{_C}v").text = str([2.1, 2.3, 2.5, 2.6][k])

    _patch(zmap, cp, pct)
    assert _codes(_gate(_zip(zmap))["review"], "chart_number_format")
    assert update_chart_in_place(zmap, cp, None, {"chart_type": "auto", "categories": ["Q1", "Q2", "Q3", "Q4"],
                                                  "series": [{"name": "复购", "values": [2.1, 2.3, 2.5, 2.6]}]}, {},
                                 chart_box_pt=(100, 150, 400, 240))
    assert not _codes(_gate(_zip(zmap))["review"], "chart_number_format")


def test_lone_small_chart_with_hidden_siblings_is_flagged(tmp_path: Path) -> None:
    """r3_waste P3: one 188x83 pt chart left of four small multiples (three hidden) -> chart_too_small with swap."""
    zmap = _zmap(_deck(tmp_path, [(XL_CHART_TYPE.LINE, ["1月", "3月", "5月", "7月", "9月", "10月"], {"准确率": [62, 66, 70, 74, 78, 80]}, (520, 250, 188, 83))]))
    contract = {"slides": [{"slide": 1, "charts": [{"chart_idx": i} for i in range(4)]}],
                "slide_scenes": [{"slide": 1, "target_scene": "market_charts"}]}
    item = _codes(_gate(_zip(zmap), contract=contract)["review"], "chart_too_small")
    assert item and "3 个图表位被隐藏" in item[0]["msg"] and "swap-slide work/assembled.pptx" in item[0]["fix"]
    # a page that only ever had this one chart is not flagged
    one = {"slides": [{"slide": 1, "charts": [{"chart_idx": 0}]}]}
    assert not _codes(_gate(_zip(zmap), contract=one)["review"], "chart_too_small")


# ---------------------------------------------------------------------------------------------- figure-style


def _pic_deck(tmp_path: Path, bg: str) -> tuple[Path, Path]:
    img = tmp_path / "ph.png"
    Image.new("RGB", (400, 260), (200, 200, 200)).save(img)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = RGBColor.from_string(bg)
    s.shapes.add_picture(str(img), Pt(89.4), Pt(126.3), Pt(271.6), Pt(180.5))
    from pptx.enum.shapes import MSO_SHAPE

    frame = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(101.9), Pt(122.0), Pt(271.6), Pt(211.8))  # r2_yolo P11 frame
    frame.fill.background()
    deck = tmp_path / "assembled.pptx"
    prs.save(str(deck))
    contract = {
        "slide_size_pt": [960.0, 540.0], "font_profile": {"body_ea": "HarmonyOS Sans SC", "body_latin": "Roboto"},
        "slides": [{"slide": 1, "part": "ppt/slides/slide1.xml", "replaceable_pics": [
            {"pic_idx": 0, "box_pt": [89.4, 126.3, 271.6, 180.5], "role": "content_photo"},
            {"pic_idx": 1, "box_pt": [700, 30, 40, 40], "role": "decor_or_icon"},
        ]}],
    }
    c_path = tmp_path / "contract.json"
    c_path.write_text(json.dumps(contract), encoding="utf-8")
    return deck, c_path


def test_figure_style_sizes_fonts_and_palette(tmp_path: Path) -> None:
    from openppt.figure_style import figure_style, palette_for, style_for_slot

    _deck_p, c_path = _pic_deck(tmp_path, "0B1A33")
    res = figure_style(c_path)
    assert [(s["slide"], s["pic"]) for s in res["slots"]] == [(1, 0)]  # icons left out
    st = res["slots"][0]
    assert st["figsize"] == [3.77, 2.51] and 150 <= st["dpi"] <= 300 and st["min_font_pt"]["tick"] >= 14
    pal = st["palette"]
    assert pal["dark_background"] and wcag_contrast(pal["text"], pal["background"]) >= 4.5
    assert pal["series"] and all(wcag_contrast(c, pal["background"]) >= 3.0 for c in pal["series"])
    assert st["save_as"].endswith("fig_s01_p0.png") and st["spec"]["pics"]["0"]["src"] == st["save_as"]
    # the frame starts 12.5 pt right of the picture: tick labels are kept off its border
    assert st["frame_insets_pt"] == [12.5, 0.0, 0.0, 0.0]
    assert '"figure.constrained_layout.w_pad": 0.215' in st["python"]
    assert figure_style(c_path, slide=1, pic=1)["slots"][0]["pic"] == 1  # named slot whatever its role
    # 4:3 slide: same look needs smaller point sizes; light page: dark text
    assert style_for_slot([0, 0, 216, 144], 720.0, palette_for("FFFFFF", {}), ["Arial"])["min_font_pt"]["tick"] == 10.5
    assert wcag_contrast(palette_for("FFFFFF", {"tx1": "000000", "accent1": "FFC000"})["text"], "FFFFFF") >= 4.5

    # the paste-ready block runs and gives a figure exactly the slot's size
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    exec(st["python"], {})
    fig, ax = plt.subplots()
    ax.plot([1, 2, 3], [3, 1, 2])
    out = tmp_path / "f.png"
    fig.savefig(out)
    plt.close(fig)
    w, h = Image.open(out).size
    assert abs(w / st["dpi"] - 3.77) < 0.02 and abs(h / st["dpi"] - 2.51) < 0.02
    matplotlib.rcdefaults()


def test_figure_style_cli(tmp_path: Path, capsys) -> None:
    import sys

    from openppt.cli import main

    _deck_p, c_path = _pic_deck(tmp_path, "FFFFFF")
    old = sys.argv
    try:
        sys.argv = ["openppt", "figure-style", "--contract", str(c_path)]
        try:
            rc = main()
        except SystemExit as e:  # main() may exit with the command's code
            rc = e.code
        out = json.loads(capsys.readouterr().out)
        assert rc in (0, None) and out["slots"][0]["figsize"] == [3.77, 2.51]
        sys.argv = ["openppt", "figure-style", "--contract", str(c_path), "--py"]
        try:
            main()
        except SystemExit:
            pass
        assert "mpl.rcParams.update" in capsys.readouterr().out
    finally:
        sys.argv = old

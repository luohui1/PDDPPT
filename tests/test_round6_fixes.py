"""Round-6 fixes found by the snap6 acceptance decks (r6_ev / r6_safety)."""

from __future__ import annotations

from lxml import etree as ET

import openppt.cli  # noqa: F401 - import order: cli before scene_bank
from openppt.assembler.ooxml_splicer import strip_slide_timing
from openppt.rewriter.chart_fit import series_infos
from openppt.rewriter.faithful_rewriter import _collect_visual_layers_world
from openppt.scene_bank.anchor_pool import topic_tone

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
EMU = 12700


def test_timing_wrapped_in_alternate_content_is_stripped():
    # p14 decks wrap <p:timing> in mc:AlternateContent; a stale animation then points at a hidden shape and
    # PowerPoint refuses the file (0x80070570)
    xml = (
        f'<p:sld xmlns:p="{P_NS}" xmlns:mc="{MC_NS}"><p:cSld><p:spTree/></p:cSld>'
        '<mc:AlternateContent><mc:Choice Requires="p14"><p:timing><p:tnLst/></p:timing></mc:Choice>'
        '<mc:Fallback><p:timing><p:tnLst/></p:timing></mc:Fallback></mc:AlternateContent>'
        '<p:timing><p:tnLst/></p:timing></p:sld>'
    )
    root = ET.fromstring(xml)
    assert strip_slide_timing(root) == 2
    assert root.find(f".//{{{P_NS}}}timing") is None
    assert root.find(f"{{{MC_NS}}}AlternateContent") is None
    assert root.find(f"{{{P_NS}}}cSld") is not None


def test_quarter_turn_shape_box_is_swapped_about_centre():
    # S088's layout bar: 405x88pt turned 90 deg stands at the left edge, it does not lie across the body text
    xml = (
        f'<p:spTree xmlns:p="{P_NS}" xmlns:a="{A_NS}"><p:sp><p:spPr>'
        f'<a:xfrm rot="5400000"><a:off x="{-159 * EMU}" y="{159 * EMU}"/><a:ext cx="{405 * EMU}" cy="{88 * EMU}"/></a:xfrm>'
        '</p:spPr></p:sp></p:spTree>'
    )
    (_kind, _el, box), = _collect_visual_layers_world(ET.fromstring(xml))
    assert box == (-0.5, 0.5, 88.0, 405.0)


def test_campus_education_topic_rules_out_neon_tech():
    tone = topic_tone({"topic": "大学新生校园安全教育主题班会", "audience": "大一新生"})
    assert tone["avoid"] == ["tech"]
    assert tone["want"][0] in ("business", "warm")
    assert topic_tone({"topic": "动力电池热管理技术研究进展"})["want"][0] == "academic"


def test_progress_track_series_is_a_helper():
    xml = (
        f'<c:chartSpace xmlns:c="{C_NS}" xmlns:a="{A_NS}"><c:chart><c:plotArea><c:barChart>'
        '<c:ser><c:idx val="0"/><c:tx><c:v>完成率</c:v></c:tx></c:ser>'
        '<c:ser><c:idx val="1"/><c:tx><c:v>轨道余量</c:v></c:tx></c:ser>'
        '</c:barChart></c:plotArea></c:chart></c:chartSpace>'
    )
    infos = series_infos(ET.fromstring(xml))
    assert [i["helper"] for i in infos] == [False, True]


def test_justified_paragraph_with_soft_break_goes_left():
    from openppt.rewriter import faithful_rewriter as fr

    body = ET.fromstring(
        f'<p:txBody xmlns:p="{P_NS}" xmlns:a="{A_NS}"><a:bodyPr/><a:p><a:pPr algn="just"/>'
        '<a:r><a:rPr sz="1200"/><a:t>典型话术：动动手指兼职日赚百元。</a:t></a:r><a:br/>'
        '<a:r><a:rPr sz="1200"/><a:t>核心破绽：要求先垫资刷单再返现。</a:t></a:r></a:p></p:txBody>'
    )
    assert fr._relax_stretched_alignment(body, (0, 0, 130, 120)) == 1
    assert body.find(f".//{{{A_NS}}}pPr").get("algn") == "l"


def _deck_with_texts(texts):
    import io as _io

    from pptx import Presentation
    from pptx.util import Pt

    from openppt.ooxml.package import Package

    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    for x, y, w, h, txt, pt in texts:
        tb = sl.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
        tb.text_frame.word_wrap = True
        tb.text_frame.text = txt
        tb.text_frame.paragraphs[0].runs[0].font.size = Pt(pt)
    buf = _io.BytesIO()
    prs.save(buf)
    return Package(buf.getvalue())


def test_title_running_into_subtitle_is_flagged():
    from openppt.critic.gate_round4 import audit_text_collision

    spec = {"slides": {"1": {}}}
    pkg = _deck_with_texts([(48, 33, 230, 51, "推进工作概况", 36), (202, 55, 272, 27, "四项基础机制支撑分类工作常态运行", 16)])
    items = audit_text_collision(pkg, spec=spec)
    assert [x["code"] for x in items] == ["text_overlaps_text"]
    clear = _deck_with_texts([(48, 33, 150, 51, "推进", 36), (202, 55, 272, 27, "四项基础机制支撑分类工作常态运行", 16)])
    assert audit_text_collision(clear, spec=spec) == []
    assert audit_text_collision(pkg, spec=None) == []  # a raw template keeps its own overlaps


def test_percent_format_in_value_cache_is_reset_for_non_fractions():
    from openppt.rewriter.chart_fit import fit_number_format

    xml = (
        f'<c:chartSpace xmlns:c="{C_NS}"><c:chart><c:plotArea><c:lineChart><c:ser><c:idx val="0"/>'
        '<c:val><c:numRef><c:f>S!$B$2:$B$3</c:f><c:numCache><c:formatCode>0.00%</c:formatCode><c:ptCount val="2"/>'
        '<c:pt idx="0"><c:v>168</c:v></c:pt><c:pt idx="1"><c:v>156</c:v></c:pt></c:numCache></c:numRef></c:val>'
        '<c:dLbls><c:showVal val="1"/></c:dLbls>'
        '</c:ser></c:lineChart></c:plotArea></c:chart></c:chartSpace>'
    )
    root = ET.fromstring(xml.replace('<c:dLbls><c:showVal val="1"/></c:dLbls>', ""))
    assert fit_number_format(root) == []  # nothing prints the source format: leave it
    root = ET.fromstring(xml)
    assert "value cache format" in fit_number_format(root)
    assert root.find(f".//{{{C_NS}}}formatCode").text == "General"


def test_staggered_toc_rows_centre_each_row_after_drop():
    from openppt.rewriter.toc_entries import plan_toc_fit, toc_layout

    bx = [(47, 255, 203, 38), (397, 255, 165, 39), (729, 255, 165, 39), (211, 440, 168, 39), (554, 440, 166, 38)]
    assert toc_layout(bx)["kind"] == "rows"
    plan = plan_toc_fit([(f"e{i}", b, i == 4) for i, b in enumerate(bx)], [], slide_size=(960, 540))
    moves = {k: (dx, dy) for k, dx, dy in plan["shifts"]}
    assert moves["e3"][0] > 150 and moves["e0"] == (0.0, 0.0)


def test_percent_titled_axis_stops_at_100():
    from lxml import etree as ET

    from openppt.rewriter.chart_fit import fit_value_axes

    C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    vals = "".join(f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate([88.9, 93.4, 98.1]))
    xml = (
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea>'
        f'<c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:val><c:numRef><c:numCache>'
        f'<c:ptCount val="3"/>{vals}</c:numCache></c:numRef></c:val></c:ser>'
        f'<c:axId val="1"/><c:axId val="2"/></c:barChart>'
        f'<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="b"/>'
        f'<c:crossAx val="2"/></c:catAx>'
        f'<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling>'
        f'<c:axPos val="l"/><c:title><c:tx><c:rich><a:p><a:r><a:t>%</a:t></a:r></a:p></c:rich></c:tx></c:title>'
        f'<c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>'
    )
    root = ET.fromstring(xml)
    fit_value_axes(root, frame_pt=(800, 260))
    assert root.find(f".//{{{C}}}valAx/{{{C}}}scaling/{{{C}}}max").get("val") in ("100", "100.0")


def test_reference_and_acknowledgement_pages_are_not_content():
    from openppt.scene_bank.scene_validator import slide_meta_satisfies_scene

    refs = {"p": 27, "scene": "general_layout", "hdr": "[序号]主要责任者.文献题名[文献类型标识].出版地", "n_t": 3}
    thanks = {"p": 26, "scene": "patents_awards", "hdr": "5.4 致谢", "n_t": 3}
    assert not slide_meta_satisfies_scene(refs, "pain_points", mode="scientific")
    assert not slide_meta_satisfies_scene(thanks, "patents_awards", mode="scientific")


def _two_series_bar_xml(legend: str = "") -> str:
    C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    ser = "".join(
        f'<c:ser><c:idx val="{k}"/><c:order val="{k}"/><c:tx><c:v>S{k}</c:v></c:tx><c:val><c:numRef><c:numCache>'
        f'<c:ptCount val="2"/><c:pt idx="0"><c:v>{k + 1}</c:v></c:pt><c:pt idx="1"><c:v>{k + 2}</c:v></c:pt>'
        f'</c:numCache></c:numRef></c:val></c:ser>'
        for k in range(2)
    )
    return (
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>{ser}'
        f'<c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:axPos val="b"/>'
        f'<c:txPr><a:bodyPr rot="-60000000"/><a:p><a:pPr><a:defRPr sz="1000"/></a:pPr></a:p></c:txPr></c:catAx>'
        f'<c:valAx><c:axId val="2"/><c:axPos val="l"/></c:valAx></c:plotArea>{legend}</c:chart></c:chartSpace>'
    )


def test_two_series_without_legend_get_one():
    from lxml import etree as ET

    from openppt.rewriter.chart_fit import ensure_series_legend

    C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    root = ET.fromstring(_two_series_bar_xml())
    assert ensure_series_legend(root) == ["legend added"]
    lg = root.find(f"{{{C}}}chart/{{{C}}}legend")
    assert lg is not None and lg.find(f"{{{C}}}legendPos").get("val") == "t" and lg.find(f"{{{C}}}txPr") is not None
    kept = ET.fromstring(_two_series_bar_xml('<c:legend><c:legendPos val="b"/></c:legend>'))
    assert ensure_series_legend(kept) == []


def test_retyped_chart_drops_its_leader_lines_and_overlaid_arrow():
    from lxml import etree as ET

    from openppt.rewriter.faithful_rewriter import _drop_retyped_chart_leftovers

    P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    E = 12700

    def xfrm(x, y, w, h, tag="a:xfrm"):
        return f'<{tag}><a:off x="{x * E}" y="{y * E}"/><a:ext cx="{w * E}" cy="{h * E}"/></{tag}>'

    xml = (
        f'<p:sld xmlns:p="{P}" xmlns:a="{A}"><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>'
        f'<p:grpSp><p:nvGrpSpPr><p:cNvPr id="2" name="g"/></p:nvGrpSpPr><p:grpSpPr>'
        f'<a:xfrm><a:off x="{60 * E}" y="{150 * E}"/><a:ext cx="{400 * E}" cy="{300 * E}"/>'
        f'<a:chOff x="{60 * E}" y="{150 * E}"/><a:chExt cx="{400 * E}" cy="{300 * E}"/></a:xfrm></p:grpSpPr>'
        f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="chart"/></p:nvGraphicFramePr>'
        f'{xfrm(60, 150, 400, 300, "p:xfrm")}</p:graphicFrame>'
        f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="4" name="line"/></p:nvCxnSpPr><p:spPr>{xfrm(80, 200, 300, 0)}'
        f'<a:prstGeom prst="line"/></p:spPr></p:cxnSp></p:grpSp>'
        f'<p:sp><p:nvSpPr><p:cNvPr id="5" name="arrow"/></p:nvSpPr><p:spPr>{xfrm(100, 180, 200, 200)}'
        f'<a:prstGeom prst="swooshArrow"/></p:spPr></p:sp>'
        f'<p:sp><p:nvSpPr><p:cNvPr id="6" name="label"/></p:nvSpPr><p:spPr>{xfrm(100, 180, 100, 30)}'
        f'<a:prstGeom prst="rect"/></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>注</a:t></a:r></a:p></p:txBody></p:sp>'
        f'</p:spTree></p:cSld></p:sld>'
    )
    root = ET.fromstring(xml)
    frame = root.find(f".//{{{P}}}graphicFrame")
    assert _drop_retyped_chart_leftovers(root, frame, (60.0, 150.0, 400.0, 300.0)) == 2
    names = [e.get("name") for e in root.iter(f"{{{P}}}cNvPr")]
    assert "line" not in names and "arrow" not in names and "label" in names and "chart" in names


def test_arc_toc_keeps_middle_entries():
    from openppt.rewriter.slot_contract import plan_toc_items

    pts = [(485, 60), (536, 133), (556, 212), (556, 291), (536, 371), (485, 443)]
    items = [{"slot_id": f"e{i}", "box_pt": [x, y, 112, 36], "text": f"章节{i}"} for i, (x, y) in enumerate(pts)]
    plan = plan_toc_items(items, {x["slot_id"]: "toc_item" for x in items}, 3)
    assert plan["keep"] == ["e1", "e2", "e3"]
    column = [{"slot_id": f"c{i}", "box_pt": [480, 60 + 80 * i, 112, 36], "text": f"章节{i}"} for i in range(6)]
    assert plan_toc_items(column, {x["slot_id"]: "toc_item" for x in column}, 3)["keep"] == ["c0", "c1", "c2"]



def test_stacked_twin_titles_share_one_size():
    from lxml import etree as ET

    from openppt.rewriter.faithful_rewriter import _sync_twin_text_layers

    P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    E = 12700

    def sp(i, x, w, sz, txt):
        return (
            f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="t{i}"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{x * E}" y="{33 * E}"/>'
            f'<a:ext cx="{w * E}" cy="{51 * E}"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="{sz}"/>'
            f'<a:t>{txt}</a:t></a:r></a:p></p:txBody></p:sp>'
        )

    xml = (
        f'<p:sld xmlns:p="{P}" xmlns:a="{A}"><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>'
        + sp(2, 48, 195, 2810, "02.实验安全") + sp(3, 49, 215, 2250, "02.实验安全") + sp(4, 300, 200, 1600, "副标题")
        + "</p:spTree></p:cSld></p:sld>"
    )
    root = ET.fromstring(xml)
    assert _sync_twin_text_layers(root) == 1
    assert {r.get("sz") for r in root.iter(f"{{{A}}}rPr")} == {"2250", "1600"}


def test_template_legend_row_is_named_a_legend():
    from openppt.rewriter.slot_semantics import build_slot_info

    def sl(text, box, cap):
        return {"eff_role": "body", "box": box, "cap": cap, "lines": 1, "max_pt": 12.0, "text": text}

    slots = {
        "s05_t15": sl("3,200万元", (215, 341, 107, 38), 6),
        "s05_t16": sl("竞赛", (252, 490, 24, 18), 2),
        "s05_t17": sl("线上教育", (343, 490, 48, 18), 4),
        "s05_t18": sl("K12教育", (465, 490, 57, 18), 5),
        "s05_t19": sl("招聘", (583, 490, 24, 18), 2),
        "s05_t20": sl("非主营业务", (674, 490, 60, 18), 5),
    }
    charts = {"0": (64.8, 267.1, 200.1, 208.6), "1": (363.2, 219.4, 200.1, 251.1), "2": (650.8, 161.5, 200.1, 314.2)}
    info, *_ = build_slot_info(slots, chart_boxes=charts, series_names=["竞赛", "线上教育", "K12教育"])
    assert all(info[s].startswith("legend") for s in ("s05_t16", "s05_t17", "s05_t18", "s05_t19", "s05_t20"))
    assert not info["s05_t15"].startswith("legend")
    info2, *_ = build_slot_info(slots, chart_boxes=charts)
    assert not any(v.startswith("legend") for v in info2.values())


def test_replaced_picture_loses_template_frame_hole():
    from lxml import etree as ET

    from openppt.rewriter.faithful_rewriter import _open_frame_hole

    P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    xml = (
        f'<p:pic xmlns:p="{P}" xmlns:a="{A}"><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>'
        '<a:custGeom><a:pathLst><a:path w="1000" h="1000"><a:moveTo><a:pt x="1000" y="0"/></a:moveTo>'
        '<a:lnTo><a:pt x="0" y="0"/></a:lnTo><a:lnTo><a:pt x="0" y="1000"/></a:lnTo><a:lnTo><a:pt x="1000" y="1000"/></a:lnTo>'
        '<a:close/><a:moveTo><a:pt x="500" y="300"/></a:moveTo><a:cubicBezTo><a:pt x="600" y="300"/><a:pt x="700" y="400"/>'
        '<a:pt x="700" y="500"/></a:cubicBezTo><a:close/></a:path></a:pathLst></a:custGeom></p:spPr></p:pic>'
    )
    pic = ET.fromstring(xml)
    assert _open_frame_hole(pic)
    assert pic.find(f".//{{{A}}}custGeom") is None and pic.find(f".//{{{A}}}prstGeom").get("prst") == "rect"
    # a plain shaped crop (one closed outline, no hole) keeps its geometry
    blob = (
        f'<p:pic xmlns:p="{P}" xmlns:a="{A}"><p:spPr><a:custGeom><a:pathLst><a:path w="10" h="10">'
        '<a:moveTo><a:pt x="5" y="0"/></a:moveTo><a:lnTo><a:pt x="10" y="10"/></a:lnTo><a:lnTo><a:pt x="0" y="10"/></a:lnTo>'
        '<a:close/></a:path></a:pathLst></a:custGeom></p:spPr></p:pic>'
    )
    assert not _open_frame_hole(ET.fromstring(blob))


def test_one_series_on_stacked_template_takes_the_accent_colour():
    from lxml import etree as ET

    from openppt.rewriter.chart_fit import assign_series_to_template

    C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"

    def ser(i, name, hx):
        return (
            f'<c:ser><c:idx val="{i}"/><c:order val="{i}"/><c:tx><c:v>{name}</c:v></c:tx><c:spPr><a:solidFill>'
            f'<a:srgbClr val="{hx}"/></a:solidFill></c:spPr><c:cat><c:strLit><c:ptCount val="1"/><c:pt idx="0"><c:v>2021</c:v>'
            '</c:pt></c:strLit></c:cat><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>5</c:v></c:pt></c:numLit>'
            '</c:val></c:ser>'
        )

    xml = (
        f'<c:chartSpace xmlns:c="{C}" xmlns:a="{A}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/>'
        '<c:grouping val="stacked"/>' + ser(0, "base", "12306C") + ser(1, "mid", "184294") + ser(2, "accent", "0ACFF0")
        + '</c:barChart></c:plotArea></c:chart></c:chartSpace>'
    )
    root = ET.fromstring(xml)
    pairs, _m, _n = assign_series_to_template(root, 1, [[1, 2, 3, 4]], ["Q1", "Q2", "Q3", "Q4"])
    assert len(pairs) == 1
    assert pairs[0][0].find(f".//{{{A}}}srgbClr").get("val") == "0ACFF0"


def test_side_callout_narrows_the_plot():
    from lxml import etree as ET

    from openppt.rewriter.faithful_rewriter import _clear_plot_for_side_labels

    C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    zmap = {"c.xml": f'<c:chartSpace xmlns:c="{C}"><c:chart><c:plotArea><c:layout/></c:plotArea></c:chart></c:chartSpace>'.encode()}
    label = ET.fromstring(f'<p:sp xmlns:p="{P}" xmlns:a="{A}"><p:txBody><a:p><a:r><a:t>复购46%</a:t></a:r></a:p></p:txBody></p:sp>')
    holder = ET.Element("x")
    holder.append(label)
    assert _clear_plot_for_side_labels(zmap, "c.xml", (363.2, 219.4, 200.1, 251.1), [("s05_t13", label, (508, 290, 107, 38))])
    w = ET.fromstring(zmap["c.xml"]).find(f".//{{{C}}}manualLayout/{{{C}}}w")
    assert w is not None and float(w.get("val")) < 0.71


def test_figure_slot_photo_fill_is_not_the_page():
    from lxml import etree as ET

    from openppt.figure_style import _drop_stacked_photos

    P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    E = 12700
    xml = (
        f'<p:sld xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>'
        f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="椭圆 1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="{314 * E}" y="{152 * E}"/>'
        f'<a:ext cx="{331 * E}" cy="{331 * E}"/></a:xfrm><a:prstGeom prst="ellipse"/><a:blipFill><a:blip r:embed="rId2"/>'
        '</a:blipFill></p:spPr></p:sp></p:spTree></p:cSld></p:sld>'
    )
    root = ET.fromstring(xml)
    assert _drop_stacked_photos(root, [314, 152, 331, 331]) == 1
    assert root.find(f".//{{{A}}}blipFill") is None


def test_running_header_bar_titles_a_page_with_a_bigger_art_word():
    from openppt.rewriter.chapter_numbering import content_title_slot, running_header_box

    def slot(sid, box, pt, text="输入内容"):
        return {"slot_id": sid, "role_hint": "slide_title", "box_pt": box, "max_pt": pt, "text": text}

    bar = [350, 4, 261, 44]
    slides = [{"slide": n, "slots": [slot(f"s{n:02d}_t00", bar, 36.0)]} for n in (3, 4, 6, 7)]
    s05 = {"slide": 5, "slots": [slot("s05_t00", bar, 36.0), slot("s05_t02", [606, 78, 162, 54], 40.0)]}
    hb = running_header_box(slides + [s05])
    assert hb is not None
    assert content_title_slot(s05, 960, 540)["slot_id"] == "s05_t02"
    assert content_title_slot(s05, 960, 540, header_box=hb)["slot_id"] == "s05_t00"


def test_vertical_slot_with_figures_is_flagged():
    import io
    import zipfile

    from openppt.critic.gate_round4 import audit_vertical_latin
    from openppt.ooxml.package import Package

    P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

    def sp(i, txt):
        return (
            f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="t{i}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>'
            f'<a:off x="{i * 1270000}" y="1270000"/><a:ext cx="1270000" cy="3810000"/></a:xfrm></p:spPr><p:txBody>'
            f'<a:bodyPr vert="eaVert"/><a:p><a:r><a:t>{txt}</a:t></a:r></a:p></p:txBody></p:sp>'
        )

    sld = (
        f'<p:sld xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
        '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' + sp(2, "分期投入") + sp(3, "预计营收0.85、1.28亿元")
        + "</p:spTree></p:cSld></p:sld>"
    )
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/></Types>')
        z.writestr("_rels/.rels", f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{R}/officeDocument" Target="ppt/presentation.xml"/></Relationships>')
        z.writestr("ppt/presentation.xml", f'<p:presentation xmlns:p="{P}" xmlns:r="{R}"><p:sldIdLst><p:sldId id="256" r:id="rId2"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/></p:presentation>')
        z.writestr("ppt/_rels/presentation.xml.rels", f'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="{R}/slide" Target="slides/slide1.xml"/></Relationships>')
        z.writestr("ppt/slides/slide1.xml", sld)
    items = audit_vertical_latin(Package(buf.getvalue()), spec={"slides": {"1": {"slots": {}}}})
    assert [i["code"] for i in items] == ["vertical_text_latin"]

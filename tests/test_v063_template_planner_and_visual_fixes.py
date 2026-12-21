"""Regression tests for pure-template scarce-widget planning and v0.6.3 visual engine root-cause fixes."""
from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path

from lxml import etree as ET
from PIL import Image, ImageDraw

import openppt.cli  # noqa: F401
from openppt.critic.placeholder_art import is_placeholder_art
from openppt.critic.visual_qa import analyze_rendered_slides
from openppt.ooxml.package import A_NS, C_NS, P_NS, xml_bytes
from openppt.ooxml.primitives import attach_text_body, create_base_package, make_shape_sp
from openppt.outline import outline_plan_args, outline_widget_hints
from openppt.palettes import get_palette
from openppt.rewriter.chart_fit import convert_to_bar
from openppt.rewriter.emblem import strip_layout_marks
from openppt.rewriter.faithful_rewriter import (
    _drop_retyped_chart_leftovers,
    _format_pure_chapter_ordinal,
    _parse_pure_chapter_ordinal,
    rewrite_deck_in_place,
    update_table_in_place,
)
from openppt.rewriter.slot_contract import _iter_tree_world, build_spec_template, extract_slot_contract
from openppt.scene_bank.anchor_pool import load_anchor_pool, plan_needs, suggest_anchors
from openppt.scene_bank.scientific_bank import plan_scientific_deck


def test_uppercase_chinese_chapter_ordinals_recognized_and_formatted() -> None:
    for idx, ch in enumerate(("壹", "贰", "叁", "肆"), start=1):
        assert _parse_pure_chapter_ordinal(ch) == idx
    assert _format_pure_chapter_ordinal("壹", 3) == "叁"
    assert _format_pure_chapter_ordinal("第壹章", 4) == "第肆章"


def test_rotated_group_world_box_and_explicit_col_preserved(tmp_path: Path) -> None:
    """S134 divider regression: 90-deg rotated group (`rot=5400000`) places dark circle under '01' and explicit `col` stays white."""
    pal = get_palette("nsfc_navy", mode="scientific")
    pkg = create_base_package(pal, slide_count=1)
    s_root = pkg.xml("ppt/slides/slide1.xml")
    csld = s_root.find(f"{{{P_NS}}}cSld")
    bg = ET.Element(f"{{{P_NS}}}bg")
    bg_pr = ET.SubElement(bg, f"{{{P_NS}}}bgPr")
    ET.SubElement(ET.SubElement(bg_pr, f"{{{A_NS}}}solidFill"), f"{{{A_NS}}}srgbClr", val="243152")
    ET.SubElement(bg_pr, f"{{{A_NS}}}effectLst")
    csld.insert(0, bg)

    tree = csld.find(f"{{{P_NS}}}spTree")
    grp = ET.SubElement(tree, f"{{{P_NS}}}grpSp")
    nvg = ET.SubElement(grp, f"{{{P_NS}}}nvGrpSpPr")
    ET.SubElement(nvg, f"{{{P_NS}}}cNvPr", id="8", name="RotatedRibbon")
    ET.SubElement(nvg, f"{{{P_NS}}}cNvGrpSpPr")
    ET.SubElement(nvg, f"{{{P_NS}}}nvPr")
    gsp = ET.SubElement(grp, f"{{{P_NS}}}grpSpPr")
    gxf = ET.SubElement(gsp, f"{{{A_NS}}}xfrm", rot="5400000")
    ET.SubElement(gxf, f"{{{A_NS}}}off", x=str(int(360 * 12700)), y=str(int(55 * 12700)))
    ET.SubElement(gxf, f"{{{A_NS}}}ext", cx=str(int(240 * 12700)), cy=str(int(140 * 12700)))
    ET.SubElement(gxf, f"{{{A_NS}}}chOff", x="0", y="0")
    ET.SubElement(gxf, f"{{{A_NS}}}chExt", cx=str(int(240 * 12700)), cy=str(int(140 * 12700)))

    rib = make_shape_sp(3, "SilverRibbon", 0.0, 0.0, 140 / 72.0, 140 / 72.0, solid_hex="D3D3D3")
    circ = make_shape_sp(17, "NavyBadge", 130 / 72.0, 15 / 72.0, 110 / 72.0, 110 / 72.0, prst="ellipse", solid_hex="243152")
    grp.extend([rib, circ])

    ord_sp = make_shape_sp(12, "Ord01", 455 / 72.0, 175 / 72.0, 50 / 72.0, 40 / 72.0)
    attach_text_body(ord_sp, ["01"], font_family="Microsoft YaHei", font_pt=24.0, bold=True, color_hex="FFFFFF")
    tree.append(ord_sp)

    world = {el.find(f".//{{{P_NS}}}cNvPr").get("name"): bx for _ln, el, bx in _iter_tree_world(tree)}
    nb = world["NavyBadge"]
    assert abs((nb[0] + nb[2] * 0.5) - 480.0) < 12.0
    assert (nb[1] + nb[3] * 0.5) > 165.0

    src_pptx = tmp_path / "s134_div.pptx"
    src_pptx.write_bytes(pkg.write({"ppt/slides/slide1.xml": xml_bytes(s_root)}))
    contract = extract_slot_contract(src_pptx)
    c_path = tmp_path / "contract.json"
    c_path.write_text(json.dumps(contract, ensure_ascii=False), encoding="utf-8")

    out_pptx = tmp_path / "out.pptx"
    spec = {
        "contract": str(c_path),
        "slides": {"1": {"slots": {"s01_t00": {"t": "01", "col": "FFFFFF"}}}},
    }
    rewrite_deck_in_place(src_pptx, spec, out_pptx)
    with zipfile.ZipFile(out_pptx) as zf:
        out_root = ET.fromstring(zf.read("ppt/slides/slide1.xml"))
    clrs = [c.get("val") for c in out_root.findall(f".//{{{P_NS}}}sp//{{{P_NS}}}txBody//{{{A_NS}}}srgbClr")]
    assert clrs and set(clrs) == {"FFFFFF"}


def test_retyped_chart_removes_preceding_leader_lines_and_doughnut_hole_icon() -> None:
    """S134 & D112 regressions: `<p:cxnSp>` pie leader lines and centered doughnut-hole icons are removed when retyped."""
    sld = ET.Element(f"{{{P_NS}}}sld")
    csld = ET.SubElement(sld, f"{{{P_NS}}}cSld")
    tree = ET.SubElement(csld, f"{{{P_NS}}}spTree")

    cxn = ET.SubElement(tree, f"{{{P_NS}}}cxnSp")
    nv = ET.SubElement(cxn, f"{{{P_NS}}}nvCxnSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id="86", name="PieLeader")
    ET.SubElement(nv, f"{{{P_NS}}}cNvCxnSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    sp_pr = ET.SubElement(cxn, f"{{{P_NS}}}spPr")
    xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(150 * 12700)), y=str(int(180 * 12700)))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(140 * 12700)), cy=str(int(40 * 12700)))
    ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", prst="straightConnector1")

    hole_icon = make_shape_sp(99, "HoleCurrencyIcon", 384 / 72.0, 264 / 72.0, 32 / 72.0, 32 / 72.0, solid_hex="00E5FF")
    tree.append(hole_icon)

    gf = ET.SubElement(tree, f"{{{P_NS}}}graphicFrame")
    gxf = ET.SubElement(gf, f"{{{P_NS}}}xfrm")
    ET.SubElement(gxf, f"{{{A_NS}}}off", x=str(int(200 * 12700)), y=str(int(140 * 12700)))
    ET.SubElement(gxf, f"{{{A_NS}}}ext", cx=str(int(400 * 12700)), cy=str(int(280 * 12700)))

    removed = _drop_retyped_chart_leftovers(sld, gf, (200.0, 140.0, 400.0, 280.0))
    assert removed == 2
    assert tree.find(f"{{{P_NS}}}cxnSp") is None
    assert tree.find(f"{{{P_NS}}}sp") is None


def test_rendered_orphan_white_box_exempts_cards_with_text_and_flags_empty_white_hole(tmp_path: Path) -> None:
    im_cards = Image.new("RGB", (960, 540), (36, 49, 82))
    dr1 = ImageDraw.Draw(im_cards)
    for k in range(4):
        x0 = 60 + k * 215
        dr1.rectangle([x0, 150, x0 + 185, 450], fill=(250, 252, 255))
        dr1.ellipse([x0 + 70, 175, x0 + 115, 220], fill=(36, 78, 160))
        for ln_i in range(5):
            dr1.rectangle([x0 + 22, 260 + ln_i * 28, x0 + 162, 268 + ln_i * 28], fill=(30, 41, 59))
    im_cards.save(tmp_path / "slide_001.png")

    im_hole = Image.new("RGB", (960, 540), (20, 28, 48))
    dr2 = ImageDraw.Draw(im_hole)
    dr2.rectangle([120, 160, 380, 400], fill=(255, 255, 255))
    im_hole.save(tmp_path / "slide_002.png")

    rep = analyze_rendered_slides(
        tmp_path,
        slide_scenes=[{"slide": 1, "target_scene": "comparison_table"}, {"slide": 2, "target_scene": "pain_points"}],
    )
    flagged_slides = [w["slide"] for w in rep["visual_qa_warnings"] if w["type"] == "rendered_orphan_white_box"]
    assert 1 not in flagged_slides
    assert 2 in flagged_slides


def test_strip_layout_marks_removes_vector_outlined_corner_wordmark_and_adjacent_crest() -> None:
    im = Image.new("RGBA", (40, 64), (0, 0, 0, 0))
    dr = ImageDraw.Draw(im)
    dr.ellipse([4, 8, 36, 56], fill=(140, 80, 30, 255))
    buf = io.BytesIO()
    im.save(buf, format="PNG")

    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    lay = ET.Element(f"{{{P_NS}}}sldLayout", nsmap={"p": P_NS, "a": A_NS, "r": r_ns})
    tr = ET.SubElement(ET.SubElement(lay, f"{{{P_NS}}}cSld"), f"{{{P_NS}}}spTree")

    vec = ET.SubElement(tr, f"{{{P_NS}}}sp")
    nv = ET.SubElement(vec, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id="58", name="文本 57")
    ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    sp_pr = ET.SubElement(vec, f"{{{P_NS}}}spPr")
    xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(810 * 12700)), y=str(int(34 * 12700)))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(100 * 12700)), cy=str(int(16 * 12700)))
    cg = ET.SubElement(sp_pr, f"{{{A_NS}}}custGeom")
    pl = ET.SubElement(cg, f"{{{A_NS}}}pathLst")
    pth = ET.SubElement(pl, f"{{{A_NS}}}path", w="1000", h="200")
    for k in range(18):
        mv = ET.SubElement(pth, f"{{{A_NS}}}moveTo")
        ET.SubElement(mv, f"{{{A_NS}}}pt", x=str(k * 40), y="10")

    pic = ET.SubElement(tr, f"{{{P_NS}}}pic")
    nvp = ET.SubElement(pic, f"{{{P_NS}}}nvPicPr")
    ET.SubElement(nvp, f"{{{P_NS}}}cNvPr", id="45", name="Crest")
    ET.SubElement(nvp, f"{{{P_NS}}}cNvPicPr")
    ET.SubElement(nvp, f"{{{P_NS}}}nvPr")
    bf = ET.SubElement(pic, f"{{{P_NS}}}blipFill")
    ET.SubElement(bf, f"{{{A_NS}}}blip", **{f"{{{r_ns}}}embed": "rId1"})
    psp = ET.SubElement(pic, f"{{{P_NS}}}spPr")
    pxf = ET.SubElement(psp, f"{{{A_NS}}}xfrm")
    ET.SubElement(pxf, f"{{{A_NS}}}off", x=str(int(777 * 12700)), y=str(int(29 * 12700)))
    ET.SubElement(pxf, f"{{{A_NS}}}ext", cx=str(int(19 * 12700)), cy=str(int(32 * 12700)))

    rels = ET.Element(f"{{{rel_ns}}}Relationships")
    ET.SubElement(
        rels,
        f"{{{rel_ns}}}Relationship",
        Id="rId1",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target="../media/image4.png",
    )

    zmap = {
        "ppt/slideLayouts/slideLayout7.xml": xml_bytes(lay),
        "ppt/slideLayouts/_rels/slideLayout7.xml.rels": xml_bytes(rels),
        "ppt/media/image4.png": buf.getvalue(),
    }
    stripped = strip_layout_marks(zmap, (960.0, 540.0), set())
    assert stripped == 2
    out_lay = ET.fromstring(zmap["ppt/slideLayouts/slideLayout7.xml"])
    assert out_lay.find(f".//{{{P_NS}}}sp") is None
    assert out_lay.find(f".//{{{P_NS}}}pic") is None


def test_update_table_in_place_unifies_mixed_template_data_column_font_sizes_and_strips_diagonal() -> None:
    gf = ET.Element(f"{{{P_NS}}}graphicFrame")
    xf = ET.SubElement(gf, f"{{{P_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x="0", y="0")
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(600 * 12700)), cy=str(int(180 * 12700)))
    gd = ET.SubElement(ET.SubElement(gf, f"{{{A_NS}}}graphic"), f"{{{A_NS}}}graphicData")
    tbl = ET.SubElement(gd, f"{{{A_NS}}}tbl")
    grid = ET.SubElement(tbl, f"{{{A_NS}}}tblGrid")
    for _ in range(3):
        ET.SubElement(grid, f"{{{A_NS}}}gridCol", w=str(int(200 * 12700)))

    for ri in range(3):
        tr = ET.SubElement(tbl, f"{{{A_NS}}}tr", h=str(int(40 * 12700)))
        for ci in range(3):
            tc = ET.SubElement(tr, f"{{{A_NS}}}tc")
            tb = ET.SubElement(tc, f"{{{A_NS}}}txBody")
            ET.SubElement(tb, f"{{{A_NS}}}bodyPr")
            p = ET.SubElement(tb, f"{{{A_NS}}}p")
            r = ET.SubElement(p, f"{{{A_NS}}}r")
            sz = "1400" if (ri == 0 or ci < 2) else "1200"
            ET.SubElement(r, f"{{{A_NS}}}rPr", sz=sz)
            ET.SubElement(r, f"{{{A_NS}}}t").text = "旧值"
            tc_pr = ET.SubElement(tc, f"{{{A_NS}}}tcPr")
            if ri == 0 and ci == 0:
                ET.SubElement(tc_pr, f"{{{A_NS}}}lnTlToBr", w="12700")

    cells = [
        ["维度", "改造前", "改造后"],
        ["响应时延", "120ms", "38ms"],
        ["吞吐能力", "800QPS", "2400QPS"],
    ]
    assert update_table_in_place(gf, {"cells": cells}, {"body_ea": "Microsoft YaHei", "body_latin": "Microsoft YaHei"})
    data_sz = {
        rpr.get("sz")
        for r_el in tbl.findall(f"{{{A_NS}}}tr")[1:]
        for rpr in r_el.findall(f".//{{{A_NS}}}rPr")
        if rpr.get("sz")
    }
    assert data_sz == {"1400"}
    assert tbl.find(f".//{{{A_NS}}}lnTlToBr") is None


def test_click_add_title_promoted_to_slide_title_and_never_enters_sync_groups(tmp_path: Path) -> None:
    pal = get_palette("nsfc_navy", mode="scientific")
    pkg = create_base_package(pal, slide_count=3)
    updates: dict[str, bytes] = {}
    for s_no in (1, 2, 3):
        rt = pkg.xml(f"ppt/slides/slide{s_no}.xml")
        tr = rt.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if s_no == 1:
            sp = make_shape_sp(10, "Cover", 1.0, 2.0, 6.0, 1.0)
            attach_text_body(sp, ["封面标题"], font_family="Microsoft YaHei", font_pt=32.0, bold=True, color_hex="1E293B")
            tr.append(sp)
        else:
            hdr = make_shape_sp(12, "ClickTitle", 0.65, 0.25, 4.0, 0.45)
            attach_text_body(hdr, ["单击此处添加标题"], font_family="Microsoft YaHei", font_pt=14.0, bold=True, color_hex="1E293B")
            tr.append(hdr)
            b1 = make_shape_sp(13, "Card1", 0.8, 1.6, 5.0, 2.4)
            attach_text_body(b1, ["内容卡片说明段落文字"], font_family="Microsoft YaHei", font_pt=13.0, color_hex="334155")
            tr.append(b1)
        updates[f"ppt/slides/slide{s_no}.xml"] = xml_bytes(rt)

    deck_p = tmp_path / "click_title.pptx"
    deck_p.write_bytes(pkg.write(updates))
    c = extract_slot_contract(deck_p)
    st = build_spec_template(c)
    assert all("单击此处添加标题" not in str(v) for v in (st.get("sync_groups") or {}).values())
    assert st["slides"]["2"].get("_title_plan") is not None


def test_convert_to_bar_restores_hidden_tick_labels_and_separates_duplicate_area_colors() -> None:
    xml = f"""
    <c:chartSpace xmlns:c="{C_NS}" xmlns:a="{A_NS}">
      <c:chart>
        <c:plotArea>
          <c:areaChart>
            <c:grouping val="standard"/>
            <c:ser>
              <c:idx val="0"/><c:order val="0"/>
              <c:spPr><a:solidFill><a:srgbClr val="38B2AC"><a:alpha val="35000"/></a:srgbClr></a:solidFill></c:spPr>
              <c:cat><c:strRef><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:cat>
              <c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt></c:numCache></c:numRef></c:val>
            </c:ser>
            <c:ser>
              <c:idx val="1"/><c:order val="1"/>
              <c:spPr><a:solidFill><a:srgbClr val="38B2AC"><a:alpha val="70000"/></a:srgbClr></a:solidFill></c:spPr>
              <c:cat><c:strRef><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strCache></c:strRef></c:cat>
              <c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>15</c:v></c:pt><c:pt idx="1"><c:v>35</c:v></c:pt></c:numCache></c:numRef></c:val>
            </c:ser>
            <c:axId val="11"/><c:axId val="22"/>
          </c:areaChart>
          <c:catAx><c:axId val="11"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="b"/><c:tickLblPos val="none"/><c:crossAx val="22"/></c:catAx>
          <c:valAx><c:axId val="22"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="1"/><c:axPos val="l"/><c:tickLblPos val="none"/><c:crossAx val="11"/></c:valAx>
        </c:plotArea>
      </c:chart>
    </c:chartSpace>
    """
    rt = ET.fromstring(xml.encode("utf-8"))
    assert convert_to_bar(rt, horizontal=False)
    tick_pos = [el.get("val") for el in rt.findall(f".//{{{C_NS}}}tickLblPos")]
    assert tick_pos == ["nextTo", "nextTo"]
    ser_clrs = [el.get("val") for el in rt.findall(f".//{{{C_NS}}}barChart/{{{C_NS}}}ser/{{{C_NS}}}spPr//{{{A_NS}}}srgbClr")]
    assert len(ser_clrs) == 2 and ser_clrs[0] != ser_clrs[1]


def test_giant_watermark_ordinal_softened_and_vertical_toc_keeps_font_size(tmp_path: Path) -> None:
    """D166 regressions: 224pt background '壹' overlapping 45pt chapter title becomes 18% watermark tint, and vertical TOC keeps 20pt."""
    pal = get_palette("amber_gold", mode="flagship_3d")
    pkg = create_base_package(pal, slide_count=2)
    updates: dict[str, bytes] = {}

    s1 = pkg.xml("ppt/slides/slide1.xml")
    tr1 = s1.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    v_sp = make_shape_sp(10, "VertToc1", 3.0, 2.0, 0.67, 3.10)
    attach_text_body(v_sp, ["目录第一章节"], font_family="Microsoft YaHei", font_pt=20.0, bold=True, color_hex="3D2817")
    bp1 = v_sp.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr")
    bp1.set("vert", "eaVert")
    tr1.append(v_sp)
    updates["ppt/slides/slide1.xml"] = xml_bytes(s1)

    s2 = pkg.xml("ppt/slides/slide2.xml")
    csld2 = s2.find(f"{{{P_NS}}}cSld")
    bg2 = ET.Element(f"{{{P_NS}}}bg")
    bg_pr2 = ET.SubElement(bg2, f"{{{P_NS}}}bgPr")
    ET.SubElement(ET.SubElement(bg_pr2, f"{{{A_NS}}}solidFill"), f"{{{A_NS}}}srgbClr", val="F5EFE6")
    ET.SubElement(bg_pr2, f"{{{A_NS}}}effectLst")
    csld2.insert(0, bg2)
    tr2 = csld2.find(f"{{{P_NS}}}spTree")

    wm = make_shape_sp(20, "GiantWatermarkOrd", 4.2, 1.8, 3.6, 3.4)
    attach_text_body(wm, ["壹"], font_family="Microsoft YaHei", font_pt=224.0, bold=True, color_hex="EADBC8")
    tr2.append(wm)

    fg = make_shape_sp(21, "ChapterMainTitle", 3.2, 2.8, 6.2, 1.1)
    attach_text_body(fg, ["章节主标题"], font_family="Microsoft YaHei", font_pt=45.0, bold=True, color_hex="2C1E14")
    tr2.append(fg)
    updates["ppt/slides/slide2.xml"] = xml_bytes(s2)

    src_p = tmp_path / "d166_case.pptx"
    out_p = tmp_path / "d166_out.pptx"
    src_p.write_bytes(pkg.write(updates))

    c = extract_slot_contract(src_p)
    st = build_spec_template(c)
    s1_sid = next(iter(st["slides"]["1"]["slots"]))
    st["slides"]["1"]["slots"][s1_sid] = "宋韵水街空间活化策略"
    for sid, val in list(st["slides"]["2"]["slots"].items()):
        if "壹" in str(val):
            st["slides"]["2"]["slots"][sid] = "壹"
        else:
            st["slides"]["2"]["slots"][sid] = "空间叙事与夜游客流痛点"

    rewrite_deck_in_place(src_p, st, out_p)
    with zipfile.ZipFile(out_p, "r") as zf:
        out_s1 = ET.fromstring(zf.read("ppt/slides/slide1.xml"))
        out_s2 = ET.fromstring(zf.read("ppt/slides/slide2.xml"))

    s1_szs = [int(rpr.get("sz")) for rpr in out_s1.findall(f".//{{{A_NS}}}rPr") if (rpr.get("sz") or "").isdigit()]
    assert s1_szs and min(s1_szs) >= 1850

    wm_out = next(sp for sp in out_s2.findall(f".//{{{P_NS}}}sp") if "壹" in "".join(sp.itertext()))
    alphas = [int(a.get("val")) for a in wm_out.findall(f".//{{{A_NS}}}rPr//{{{A_NS}}}alpha") if (a.get("val") or "").isdigit()]
    assert alphas and max(alphas) <= 25000


def test_vault_captioned_photo_placeholder_card_detected_as_placeholder_art(tmp_path: Path) -> None:
    """D014 P13 regression: 4-bin de-identified grey card passes `is_placeholder_art` and `cNvPr descr='照片占位…'` becomes `content_photo`."""
    im = Image.new("RGBA", (547, 453), (228, 231, 236, 255))
    dr = ImageDraw.Draw(im)
    dr.rectangle([0, 240, 547, 453], fill=(235, 238, 242, 255))
    dr.rectangle([170, 95, 377, 265], fill=(182, 190, 201, 255))
    dr.rectangle([185, 305, 362, 336], fill=(142, 152, 164, 255))
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    assert is_placeholder_art(buf.getvalue())

    pal = get_palette("neon_blue", mode="flagship_3d")
    pkg = create_base_package(pal, slide_count=1)
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    s1 = pkg.xml("ppt/slides/slide1.xml")
    tr1 = s1.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    pic = ET.SubElement(tr1, f"{{{P_NS}}}pic")
    nvp = ET.SubElement(pic, f"{{{P_NS}}}nvPicPr")
    ET.SubElement(nvp, f"{{{P_NS}}}cNvPr", id="10", name="图片 9", descr="照片占位｜活动现场照片｜请换成用户自己的照片或开源图片")
    ET.SubElement(nvp, f"{{{P_NS}}}cNvPicPr")
    ET.SubElement(nvp, f"{{{P_NS}}}nvPr")
    bf = ET.SubElement(pic, f"{{{P_NS}}}blipFill")
    ET.SubElement(bf, f"{{{A_NS}}}blip", **{f"{{{r_ns}}}embed": "rIdPh9"})
    psp = ET.SubElement(pic, f"{{{P_NS}}}spPr")
    pxf = ET.SubElement(psp, f"{{{A_NS}}}xfrm")
    ET.SubElement(pxf, f"{{{A_NS}}}off", x=str(int(160 * 12700)), y=str(int(329 * 12700)))
    ET.SubElement(pxf, f"{{{A_NS}}}ext", cx=str(int(164 * 12700)), cy=str(int(136 * 12700)))
    rels = pkg.xml("ppt/slides/_rels/slide1.xml.rels")
    ET.SubElement(
        rels,
        f"{{{rel_ns}}}Relationship",
        Id="rIdPh9",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target="../media/ph_card.png",
    )
    deck_p = tmp_path / "ph_descr.pptx"
    deck_p.write_bytes(
        pkg.write({
            "ppt/slides/slide1.xml": xml_bytes(s1),
            "ppt/slides/_rels/slide1.xml.rels": xml_bytes(rels),
            "ppt/media/ph_card.png": buf.getvalue(),
        })
    )
    c = extract_slot_contract(deck_p)
    p0 = c["slides"][0]["replaceable_pics"][0]
    assert p0["role"] == "content_photo" and p0.get("is_placeholder_art") is True


def test_scientific_pool_unlocks_nsfc_health_100_over_unmeasured_cartoon() -> None:
    pool = {r["code"]: r for r in load_anchor_pool()}
    assert pool["S195"]["health"] == 100 and pool["S051"]["health"] == 100
    assert pool["S091"]["health"] is None

    outline = {
        "topic": "全固态锂金属电池复合电解质多尺度界面调控机制研究",
        "mode": "scientific",
        "chapters": ["研究背景与挑战", "多尺度界面设计", "电化学性能验证"],
        "pages": [
            {"scene": "cover", "title": "全固态锂金属电池复合电解质多尺度界面调控机制研究"},
            {"scene": "toc"},
            {"scene": "section_divider", "chapter": 1},
            {"scene": "pain_points", "chapter": 1, "title": "固固接触阻抗高", "items": ["接触差", "枝晶穿刺", "氧化分解"]},
            {"scene": "section_divider", "chapter": 2},
            {"scene": "method_pipeline", "chapter": 2, "title": "原位交联成膜工艺", "items": ["混浆", "涂布", "交联", "热压"]},
            {"scene": "section_divider", "chapter": 3},
            {
                "scene": "experimental_results",
                "chapter": 3,
                "title": "室温离子电导率提升十倍",
                "data": {"categories": ["PEO", "改性后"], "series": [{"name": "电导率", "values": [0.08, 0.86]}], "unit": "mS/cm", "source": "实验"},
            },
            {
                "scene": "comparison_table",
                "chapter": 3,
                "title": "综合指标全面领先",
                "table": {"columns": ["体系", "电导率", "窗口"], "rows": [["纯PEO", "0.08", "3.9V"], ["本文", "0.86", "4.65V"]], "source": "实验"},
            },
            {"scene": "closing", "title": "感谢聆听"},
        ],
    }
    needs = plan_needs(outline["topic"], outline=outline)
    res = suggest_anchors(outline["topic"], "scientific", n=8, needs=needs)
    cand_codes = [c["code"] for c in res["candidates"]]
    assert cand_codes[0] != "S091", f"Cartoon S091 should not beat health=100 templates: {cand_codes}"
    assert any(c in cand_codes[:5] for c in ("S195", "S051", "S054", "S134", "S127")), cand_codes


def test_pure_template_planner_reserves_scarce_chart_table_photo_pages_without_cannibalization() -> None:
    """Non-chart/non-photo pages (`pain_points`, `method_pipeline`, `timeline_roadmap`) must never steal scarce
    native `<c:chart>`, `<a:tbl>`, or 1-photo slides needed by `experimental_results`, `ablation_study`,
    `comparison_table`, and `tech_architecture`."""
    fake_bank = {
        "version": "scientific_slide_bank_v4",
        "total_files": 1,
        "total_decks": 1,
        "decks": [
            {
                "id": "sci_s067_mock",
                "name": "【深蓝】左侧导航栏毕业答辩PPT模板",
                "rel": "templates/s067_mock.pptx",
                "path": "",
                "size_pt": [960.0, 540.0],
                "color_family": "nsfc_navy",
                "cover_editable": True,
                "deck_cool_score": 88.0,
                "unique_scenes": 8,
                "slides": [
                    {"p": 1, "scene": "cover", "hdr": "博士学位论文答辩", "n_t": 4, "u_sum": 25.0, "charts": 0, "tables": 0, "pics": 0, "content_pics": 0, "cool_score": 82.0},
                    {"p": 2, "scene": "toc", "hdr": "目录 CONTENTS", "n_t": 10, "u_sum": 40.0, "charts": 0, "tables": 0, "pics": 0, "content_pics": 0, "cool_score": 84.0},
                    {"p": 3, "scene": "section_divider", "hdr": "01 研究背景", "n_t": 3, "u_sum": 16.0, "max_pt": 44.0, "charts": 0, "tables": 0, "pics": 0, "content_pics": 0, "cool_score": 80.0},
                    {"p": 4, "scene": "pain_points", "hdr": "研究现状与关键痛点", "n_t": 8, "u_sum": 68.0, "idx_items": 3, "charts": 0, "tables": 0, "pics": 0, "content_pics": 0, "cool_score": 78.0},
                    {"p": 10, "scene": "process_workflow", "hdr": "四步工艺制备路线", "n_t": 10, "u_sum": 72.0, "idx_items": 4, "charts": 0, "tables": 0, "pics": 0, "content_pics": 0, "cool_score": 80.0},
                    {"p": 13, "scene": "general_layout", "hdr": "电化学阻抗测试对比", "n_t": 7, "u_sum": 55.0, "charts": 1, "idx_charts": 1, "tables": 0, "pics": 0, "content_pics": 0, "cool_score": 98.0},
                    {"p": 16, "scene": "general_layout", "hdr": "消融实验性能增量", "n_t": 7, "u_sum": 54.0, "charts": 1, "idx_charts": 1, "tables": 0, "pics": 0, "content_pics": 0, "cool_score": 97.0},
                    {"p": 17, "scene": "comparison_table", "hdr": "多体系性能指标对比", "n_t": 5, "u_sum": 48.0, "charts": 0, "tables": 1, "table_dims": [[5, 5]], "table_cols": [5], "pics": 0, "content_pics": 0, "cool_score": 94.0},
                    {"p": 19, "scene": "general_layout", "hdr": "双图实验照片展示", "n_t": 6, "u_sum": 42.0, "charts": 0, "tables": 0, "pics": 2, "content_pics": 2, "idx_photos": 2, "cool_score": 89.0},
                    {"p": 22, "scene": "tech_architecture", "hdr": "双连续界面机理模型", "n_t": 8, "u_sum": 62.0, "idx_items": 3, "charts": 0, "tables": 0, "pics": 1, "content_pics": 1, "idx_photos": 1, "cool_score": 83.0},
                    {"p": 24, "scene": "timeline_roadmap", "hdr": "四阶段研究计划节点", "n_t": 11, "u_sum": 76.0, "idx_items": 4, "charts": 0, "tables": 0, "pics": 0, "content_pics": 0, "cool_score": 79.0},
                    {"p": 30, "scene": "closing", "hdr": "感谢各位专家批评指正", "n_t": 2, "u_sum": 14.0, "charts": 0, "tables": 0, "pics": 0, "content_pics": 0, "cool_score": 85.0},
                ],
            }
        ],
    }

    outline = {
        "topic": "全固态锂金属电池复合电解质多尺度界面调控机制研究",
        "mode": "scientific",
        "chapters": ["研究背景", "界面方法", "实验与计划"],
        "pages": [
            {"scene": "cover", "title": "全固态电池界面调控"},
            {"scene": "toc"},
            {"scene": "section_divider", "chapter": 1},
            {"scene": "pain_points", "chapter": 1, "title": "三大固固界面瓶颈", "items": ["阻抗高", "枝晶穿刺", "高压分解"]},
            {"scene": "tech_architecture", "chapter": 1, "title": "三维双连续导锂架构", "items": ["骨架层", "缓冲层", "锚定层"], "figures": ["fig_arch.png"]},
            {"scene": "section_divider", "chapter": 2},
            {"scene": "method_pipeline", "chapter": 2, "title": "四步原位紫外交联工艺", "items": ["球磨", "涂布", "紫外固化", "热压致密"]},
            {"scene": "experimental_results", "chapter": 2, "title": "室温电导率提升十倍", "data": {"categories": ["A", "B", "C"], "series": [{"name": "S", "values": [1, 2, 3]}], "unit": "mS/cm", "source": "实测"}},
            {"scene": "comparison_table", "chapter": 2, "title": "五维指标全面超越基线", "table": {"columns": ["体系", "电导率", "窗口"], "rows": [["PEO", "0.08", "3.9V"], ["本文", "0.86", "4.7V"]], "source": "实测"}},
            {"scene": "section_divider", "chapter": 3},
            {"scene": "ablation_study", "chapter": 3, "title": "各改性组分协同增益量化", "data": {"categories": ["M1", "M2", "M3"], "series": [{"name": "保持率", "values": [72, 84, 94]}], "unit": "%", "source": "消融"}},
            {"scene": "timeline_roadmap", "chapter": 3, "title": "四阶段放大验证里程碑", "items": ["2025Q1", "2025Q3", "2026Q1", "2026Q4"]},
            {"scene": "closing", "title": "感谢聆听"},
        ],
    }

    pa = outline_plan_args(outline)
    wh = outline_widget_hints(outline)
    cnts = [c if c is not None else ic for c, ic in zip(pa["counts"], wh["item_counts"])]
    plan = plan_scientific_deck(
        pa["topic"],
        scenes=pa["scenes"],
        scene_counts=cnts,
        scene_photos=pa["photos"],
        scene_charts=wh["charts"],
        scene_tables=wh["tables"],
        anchor_query="左侧导航栏毕业答辩",
        bank=fake_bank,
        record_usage=False,
    )
    by_out = {s["out_slide"]: s["orig_p"] for s in plan["slides"]}
    assert by_out[4] == 4, f"pain_points (0 chart, 0 photo, 3 items) must pick P04, got P{by_out[4]}"
    assert by_out[5] == 22, f"tech_architecture (1 figure, 3 items) must pick 1-photo P22, got P{by_out[5]}"
    assert by_out[7] in (10, 24), f"method_pipeline (4 steps, 0 chart) must pick 4-item P10/P24, got P{by_out[7]}"
    assert {by_out[8], by_out[11]} == {13, 16}, f"Both chart pages must reserve P13 & P16, got P{by_out[8]} & P{by_out[11]}"
    assert by_out[9] == 17, f"comparison_table must reserve P17, got P{by_out[9]}"
    assert by_out[12] in (24, 10) and by_out[12] != by_out[7], f"timeline_roadmap must pick distinct 4-item 0-photo page (not 2-photo P19), got P{by_out[12]}"

"""Targeted regression tests for the 5 object-rewriting & visual layout hygiene fixes in faithful_rewriter."""
from __future__ import annotations

import io
import json
from pathlib import Path
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image
import pytest

from openppt.engines.composer import build_deck
from openppt.ooxml.package import A_NS, C_NS, CT_NS, P_NS, R_NS, REL_NS, Package
from openppt.rewriter.faithful_rewriter import (
    ASVG_NS,
    XML_SPACE_ATTR,
    _set_paragraph_text_preserve_style,
    apply_slot_spec,
    rewrite_deck_in_place,
)
from openppt.rewriter.slot_contract import _iter_tree_world, _rels_path, _resolve_rel

EMU_PER_PT = 12700


def _make_base_two_slide_deck(out_path: Path) -> bytes:
    brief = {
        "topic": "深海智能装备验证",
        "subtitle": "原生对象改写测试基座",
        "presenter": "研发团队",
        "institution": "深海工程中心",
        "mode": "flagship_3d",
        "palette": "neon_blue",
        "chapters": ["技术方案", "数据实测"],
        "slides": [
            {
                "archetype": "cover",
                "title": "深海智能装备验证",
                "subtitle": "原生对象改写测试基座",
                "kicker": "2026 技术报告",
            },
            {
                "archetype": "data_chart",
                "chapter_index": 1,
                "kicker": "BENCHMARK",
                "title": "核心性能指标实测",
                "takeaway": "多维指标全面领先常规方案",
                "units": [
                    {"metric": "95%", "title": "定位精度", "body": "声光融合高精度闭环"},
                    {"metric": "92%", "title": "羽流抑制", "body": "低扰动环保集矿"},
                ],
                "chart": {
                    "chart_type": "column",
                    "title": "原始图表标题",
                    "unit": "%",
                    "categories": ["指标A", "指标B", "指标C"],
                    "series": [
                        {"name": "新方案", "values": [92.0, 95.0, 94.0]},
                        {"name": "旧方案", "values": [65.0, 70.0, 68.0]},
                    ],
                },
            },
        ],
    }
    raw_bytes, _ = build_deck(brief, out_path=out_path, use_templates=False)
    return raw_bytes


def _png_bytes(rgb: tuple[int, int, int], size: tuple[int, int] = (96, 96)) -> bytes:
    im = Image.new("RGB", size, rgb)
    bio = io.BytesIO()
    im.save(bio, format="PNG")
    return bio.getvalue()


def _photo_png_bytes(rgb: tuple[int, int, int], size: tuple[int, int] = (96, 96), seed: int = 7) -> bytes:
    """A photo-like frame (gradient + grain): v0.6 contracts treat a flat single-colour bitmap as decoration."""
    rng = np.random.default_rng(seed)
    w, h = size
    ramp = np.linspace(-40.0, 40.0, w, dtype=np.float32)[None, :, None]
    arr = np.asarray(rgb, dtype=np.float32)[None, None, :] + ramp + rng.normal(0.0, 18.0, (h, w, 3))
    im = Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8))
    bio = io.BytesIO()
    im.save(bio, format="PNG")
    return bio.getvalue()


def _make_decor_rect_sp(shape_id: int, name: str, box_pt: tuple[float, float, float, float]) -> ET._Element:
    x, y, w, h = box_pt
    sp = ET.Element(f"{{{P_NS}}}sp")
    nv = ET.SubElement(sp, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(shape_id), name=name)
    ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    sp_pr = ET.SubElement(sp, f"{{{P_NS}}}spPr")
    xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(round(x * EMU_PER_PT))), y=str(int(round(y * EMU_PER_PT))))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(round(w * EMU_PER_PT))), cy=str(int(round(h * EMU_PER_PT))))
    pg = ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", prst="rect")
    ET.SubElement(pg, f"{{{A_NS}}}avLst")
    sf = ET.SubElement(sp_pr, f"{{{A_NS}}}solidFill")
    ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val="FFFFFF")
    ln = ET.SubElement(sp_pr, f"{{{A_NS}}}ln", w="19050")
    lsf = ET.SubElement(ln, f"{{{A_NS}}}solidFill")
    ET.SubElement(lsf, f"{{{A_NS}}}srgbClr", val="D4AF37")
    return sp


def _make_pic_el(
    shape_id: int,
    name: str,
    rid_img: str,
    box_pt: tuple[float, float, float, float],
    *,
    rid_svg: str | None = None,
) -> ET._Element:
    x, y, w, h = box_pt
    pic = ET.Element(f"{{{P_NS}}}pic")
    nv = ET.SubElement(pic, f"{{{P_NS}}}nvPicPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(shape_id), name=name)
    c_nv_pic = ET.SubElement(nv, f"{{{P_NS}}}cNvPicPr")
    ET.SubElement(c_nv_pic, f"{{{A_NS}}}picLocks", noChangeAspect="1")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    bf = ET.SubElement(pic, f"{{{P_NS}}}blipFill")
    blip = ET.SubElement(bf, f"{{{A_NS}}}blip", {f"{{{R_NS}}}embed": rid_img})
    if rid_svg:
        ext_lst = ET.SubElement(blip, f"{{{A_NS}}}extLst")
        ext_el = ET.SubElement(ext_lst, f"{{{A_NS}}}ext", uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}")
        ET.SubElement(ext_el, f"{{{ASVG_NS}}}svgBlip", {f"{{{R_NS}}}embed": rid_svg})
    st = ET.SubElement(bf, f"{{{A_NS}}}stretch")
    ET.SubElement(st, f"{{{A_NS}}}fillRect")
    sp_pr = ET.SubElement(pic, f"{{{P_NS}}}spPr")
    xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(round(x * EMU_PER_PT))), y=str(int(round(y * EMU_PER_PT))))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(round(w * EMU_PER_PT))), cy=str(int(round(h * EMU_PER_PT))))
    pg = ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", prst="rect")
    ET.SubElement(pg, f"{{{A_NS}}}avLst")
    return pic


def _make_text_sp(
    shape_id: int,
    name: str,
    text: str,
    box_pt: tuple[float, float, float, float],
    *,
    sz_hundredths: int = 1800,
    color_hex: str = "FFFFFF",
    omit_insets: bool = True,
) -> ET._Element:
    x, y, w, h = box_pt
    sp = ET.Element(f"{{{P_NS}}}sp")
    nv = ET.SubElement(sp, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(shape_id), name=name)
    ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    sp_pr = ET.SubElement(sp, f"{{{P_NS}}}spPr")
    xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(round(x * EMU_PER_PT))), y=str(int(round(y * EMU_PER_PT))))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(round(w * EMU_PER_PT))), cy=str(int(round(h * EMU_PER_PT))))
    pg = ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", prst="ellipse")
    ET.SubElement(pg, f"{{{A_NS}}}avLst")
    tx = ET.SubElement(sp, f"{{{P_NS}}}txBody")
    bp = ET.SubElement(tx, f"{{{A_NS}}}bodyPr", wrap="square", anchor="ctr")
    if not omit_insets:
        bp.set("lIns", "91440")
        bp.set("rIns", "91440")
    ET.SubElement(tx, f"{{{A_NS}}}lstStyle")
    p = ET.SubElement(tx, f"{{{A_NS}}}p")
    ET.SubElement(p, f"{{{A_NS}}}pPr", algn="ctr")
    r = ET.SubElement(p, f"{{{A_NS}}}r")
    rpr = ET.SubElement(r, f"{{{A_NS}}}rPr", lang="zh-CN", sz=str(sz_hundredths), b="1")
    sf = ET.SubElement(rpr, f"{{{A_NS}}}solidFill")
    ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=color_hex)
    t = ET.SubElement(r, f"{{{A_NS}}}t")
    t.text = text
    return sp


def test_fix1_coextensive_sp_and_svg_pic_backing_frames_removed_on_hide_pics(tmp_path: Path) -> None:
    base_pptx = tmp_path / "base.pptx"
    raw_bytes = _make_base_two_slide_deck(base_pptx)
    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
        zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}

    zmap["ppt/media/test_fg_photo.png"] = _png_bytes((40, 120, 200))
    zmap["ppt/media/test_svg_preview.png"] = _png_bytes((255, 255, 255))
    zmap["ppt/media/test_backing.svg"] = (
        b'<svg width="130" height="146" xmlns="http://www.w3.org/2000/svg">'
        b'<rect width="130" height="146" fill="#FFFFFF"/></svg>'
    )
    ct_root = ET.fromstring(zmap["[Content_Types].xml"])
    if not any((el.get("Extension") or "").lower() == "svg" for el in ct_root):
        ct_root.insert(0, ET.Element(f"{{{CT_NS}}}Default", Extension="svg", ContentType="image/svg+xml"))
    zmap["[Content_Types].xml"] = ET.tostring(ct_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    s1_root = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    s1_rels = ET.fromstring(zmap["ppt/slides/_rels/slide1.xml.rels"])
    sp_tree = s1_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree is not None
    existing_pic_count = len([ln for ln, _, _ in _iter_tree_world(sp_tree) if ln == "pic"])

    ET.SubElement(
        s1_rels,
        f"{{{REL_NS}}}Relationship",
        Id="rId801",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target="../media/test_fg_photo.png",
    )
    ET.SubElement(
        s1_rels,
        f"{{{REL_NS}}}Relationship",
        Id="rId802",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target="../media/test_svg_preview.png",
    )
    ET.SubElement(
        s1_rels,
        f"{{{REL_NS}}}Relationship",
        Id="rId803",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target="../media/test_backing.svg",
    )

    target_box = (486.3, 359.1, 130.0, 146.5)
    sp_tree.append(_make_decor_rect_sp(8101, "CoextSpBacking", (482.0, 355.0, 138.0, 154.0)))
    sp_tree.append(_make_pic_el(8102, "CoextSvgPicBacking", "rId802", target_box, rid_svg="rId803"))
    sp_tree.append(_make_pic_el(8103, "ForegroundInnerPhoto", "rId801", target_box))

    zmap["ppt/slides/slide1.xml"] = ET.tostring(s1_root, encoding="UTF-8", xml_declaration=True, standalone=True)
    zmap["ppt/slides/_rels/slide1.xml.rels"] = ET.tostring(s1_rels, encoding="UTF-8", xml_declaration=True, standalone=True)

    src_pptx = tmp_path / "src_fix1.pptx"
    with zipfile.ZipFile(str(src_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    fg_pic_idx = existing_pic_count + 1
    out_pptx = tmp_path / "out_fix1.pptx"
    rewrite_deck_in_place(
        src_pptx,
        {
            "allow_visual_warnings": True,
            "slides": {
                "1": {
                    "hide_pics": [fg_pic_idx],
                }
            },
        },
        out_pptx=out_pptx,
    )

    with zipfile.ZipFile(str(out_pptx), "r") as zres:
        res_s1 = ET.fromstring(zres.read("ppt/slides/slide1.xml"))
    remaining_names = {
        c.get("name") or ""
        for c in res_s1.findall(f".//{{{P_NS}}}cNvPr")
    }
    assert "ForegroundInnerPhoto" not in remaining_names
    assert "CoextSpBacking" not in remaining_names
    assert "CoextSvgPicBacking" not in remaining_names
    assert Package(out_pptx.read_bytes()).validate() == []


def test_fix2_opaque_replaced_pic_demotes_behind_overlapped_kept_text_and_dims(tmp_path: Path) -> None:
    base_pptx = tmp_path / "base2.pptx"
    raw_bytes = _make_base_two_slide_deck(base_pptx)
    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
        zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}

    zmap["ppt/media/donor_slot.png"] = _photo_png_bytes((90, 100, 120), size=(120, 180))
    replacement_img = tmp_path / "bright_drone.png"
    replacement_img.write_bytes(_png_bytes((235, 240, 245), size=(240, 380)))

    s1_root = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    s1_rels = ET.fromstring(zmap["ppt/slides/_rels/slide1.xml.rels"])
    sp_tree = s1_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree is not None
    existing_pic_count = len([ln for ln, _, _ in _iter_tree_world(sp_tree) if ln == "pic"])

    ET.SubElement(
        s1_rels,
        f"{{{REL_NS}}}Relationship",
        Id="rId811",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target="../media/donor_slot.png",
    )
    sp_tree.append(_make_text_sp(8201, "LeftHeaderSlot", "上游核心供给", (102.8, 184.2, 180.8, 36.2)))
    sp_tree.append(_make_text_sp(8202, "LeftBodySlot", "飞控导航算法引擎", (75.0, 247.2, 130.8, 24.1)))
    sp_tree.append(_make_pic_el(8203, "HighZOrderDronePic", "rId811", (70.9, 171.9, 240.6, 382.1)))

    zmap["ppt/slides/slide1.xml"] = ET.tostring(s1_root, encoding="UTF-8", xml_declaration=True, standalone=True)
    zmap["ppt/slides/_rels/slide1.xml.rels"] = ET.tostring(s1_rels, encoding="UTF-8", xml_declaration=True, standalone=True)

    src_pptx = tmp_path / "src_fix2.pptx"
    with zipfile.ZipFile(str(src_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    out_pptx = tmp_path / "out_fix2.pptx"
    rewrite_deck_in_place(
        src_pptx,
        {
            "mode": "scientific",
            "allow_visual_warnings": True,
            "slides": {
                "1": {
                    "pics": {
                        str(existing_pic_count): {
                            "src": str(replacement_img),
                            "fit": "cover",
                            "blend": "raw",
                        }
                    }
                }
            },
        },
        out_pptx=out_pptx,
    )

    with zipfile.ZipFile(str(out_pptx), "r") as zres:
        res_map = {n: zres.read(n) for n in zres.namelist() if not n.endswith("/")}
    res_s1 = ET.fromstring(res_map["ppt/slides/slide1.xml"])
    res_tree = res_s1.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert res_tree is not None

    top_names = []
    pic_node_after = None
    for ch in res_tree:
        cnv = ch.find(f".//{{{P_NS}}}cNvPr")
        nm = cnv.get("name", "") if cnv is not None else ""
        top_names.append(nm)
        if nm == "HighZOrderDronePic":
            pic_node_after = ch

    assert pic_node_after is not None
    assert top_names.index("HighZOrderDronePic") < top_names.index("LeftHeaderSlot")
    assert top_names.index("HighZOrderDronePic") < top_names.index("LeftBodySlot")

    # Verify dark readability scrim dimmed the bright (235..245) replacement image for foreground text contrast
    rels_root = ET.fromstring(res_map[_rels_path("ppt/slides/slide1.xml")])
    rid_new = pic_node_after.find(f".//{{{A_NS}}}blip").get(f"{{{R_NS}}}embed")
    mp_new = next(
        _resolve_rel("ppt/slides/slide1.xml", r.get("Target", ""))
        for r in rels_root
        if r.get("Id") == rid_new
    )
    with Image.open(io.BytesIO(res_map[mp_new])) as dimmed_im:
        mean_luma = float(np.asarray(dimmed_im.convert("RGB"), dtype=np.float32).mean())
    assert mean_luma < 165.0, f"Expected ~0.52x dimmed photo behind light text, got mean RGB {mean_luma:.1f}"


def test_fix3_narrow_circular_badge_single_line_anti_orphan_wrap() -> None:
    badge_sp = _make_text_sp(
        8301,
        "CircularBadge",
        "请输入内容",
        (508.9, 215.5, 57.6, 43.6),
        sz_hundredths=1800,
        omit_insets=True,
    )
    fp = {"body_ea": "OPPOSans R", "body_bold_ea": "OPPOSans B", "display_ea": "Noto Serif SC"}
    updated = apply_slot_spec(badge_sp, "定位精准", fp, box_pt=(508.9, 215.5, 57.6, 43.6))
    assert updated is True

    bp = badge_sp.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr")
    assert bp is not None
    assert bp.get("lIns") == "38100"
    assert bp.get("rIns") == "38100"

    ps = badge_sp.findall(f"{{{P_NS}}}txBody/{{{A_NS}}}p")
    assert len(ps) == 1
    assert badge_sp.findall(f".//{{{A_NS}}}br") == []
    rpr = ps[0].find(f"{{{A_NS}}}r/{{{A_NS}}}rPr")
    assert rpr is not None
    sz_pt = int(rpr.get("sz", "0")) / 100.0
    # usable_w = 57.6 - 8.0 = 49.6 -> floor((49.6 / (4.0 * 1.08)) * 2) / 2 = 11.0pt
    assert 9.0 <= sz_pt <= 11.0


def test_fix4_external_floating_title_vs_rewritten_chart_top_legend_decollision(tmp_path: Path) -> None:
    base_pptx = tmp_path / "base4.pptx"
    raw_bytes = _make_base_two_slide_deck(base_pptx)
    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
        zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}

    s2_root = ET.fromstring(zmap["ppt/slides/slide2.xml"])
    sp_tree = s2_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree is not None

    chart_gf = None
    chart_box = None
    for ln, el, bx in _iter_tree_world(sp_tree):
        if ln == "graphicFrame" and el.find(f".//{{{C_NS}}}chart") is not None:
            chart_gf = el
            chart_box = bx
            break
    assert chart_gf is not None and chart_box is not None
    cx0, cy0, cw, ch = chart_box

    # Place an external floating header slot overlapping the top 20pt of chart_gf
    hdr_box = (cx0 + 24.0, cy0 - 8.0, min(220.0, cw * 0.7), 30.0)
    sp_tree.append(_make_text_sp(8401, "ExternalChartHeader", "请输入图表标题", hdr_box, sz_hundredths=1600))
    zmap["ppt/slides/slide2.xml"] = ET.tostring(s2_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    src_pptx = tmp_path / "src_fix4.pptx"
    with zipfile.ZipFile(str(src_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    out_pptx = tmp_path / "out_fix4.pptx"
    rewrite_deck_in_place(
        src_pptx,
        {
            "allow_visual_warnings": True,
            "slides": {
                "2": {
                    "charts": {
                        "0": {
                            "chart_type": "butterfly_25d",
                            "overlay_style": "none",
                            "title": "",
                            "unit": "%",
                            "categories": ["耐压指数", "结核回收", "羽流抑制", "导航精度"],
                            "series": [
                                {"name": "渊龙智潜", "values": [95, 94, 93, 96]},
                                {"name": "传统装备", "values": [68, 76, 58, 62]},
                            ],
                        }
                    }
                }
            },
        },
        out_pptx=out_pptx,
    )

    with zipfile.ZipFile(str(out_pptx), "r") as zres:
        res_s2 = ET.fromstring(zres.read("ppt/slides/slide2.xml"))
    res_tree = res_s2.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert res_tree is not None

    new_chart_box = None
    hdr_kept = False
    for ln, el, bx in _iter_tree_world(res_tree):
        if ln == "graphicFrame" and el.find(f".//{{{C_NS}}}chart") is not None:
            new_chart_box = bx
        elif ln == "sp":
            cnv = el.find(f".//{{{P_NS}}}cNvPr")
            if cnv is not None and cnv.get("name") == "ExternalChartHeader":
                hdr_kept = True

    assert hdr_kept is True
    assert new_chart_box is not None
    expected_min_y = hdr_box[1] + hdr_box[3] + 2.0
    assert new_chart_box[1] >= expected_min_y - 0.3
    assert abs((new_chart_box[1] + new_chart_box[3]) - (cy0 + ch)) <= 0.6


def test_fix5_specialty_font_connector_and_subset_space_run_splitting() -> None:
    # Case A: Calligraphy brush font splits em-dash / arrow / colon into safe fallback run while preserving brush glyphs
    p_brush = ET.Element(f"{{{A_NS}}}p")
    r0 = ET.SubElement(p_brush, f"{{{A_NS}}}r")
    rpr0 = ET.SubElement(r0, f"{{{A_NS}}}rPr", lang="zh-CN", sz="3600", b="1")
    sf0 = ET.SubElement(rpr0, f"{{{A_NS}}}solidFill")
    ET.SubElement(sf0, f"{{{A_NS}}}srgbClr", val="FFD700")
    ET.SubElement(rpr0, f"{{{A_NS}}}latin", typeface="演示镇魂行楷")
    ET.SubElement(rpr0, f"{{{A_NS}}}ea", typeface="演示镇魂行楷")
    ET.SubElement(r0, f"{{{A_NS}}}t").text = "旧标题"

    fp_brush = {
        "display_ea": "演示镇魂行楷",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
    }
    _set_paragraph_text_preserve_style(
        p_brush,
        "DeepSeek-R1\u2014推理强化学习精读",
        font_profile=fp_brush,
        font_ea_override="演示镇魂行楷",
    )
    runs_b = p_brush.findall(f"{{{A_NS}}}r")
    assert len(runs_b) == 3
    segs_b = [
        (
            r.find(f"{{{A_NS}}}t").text,
            r.find(f"{{{A_NS}}}rPr/{{{A_NS}}}ea").get("typeface"),
            r.find(f"{{{A_NS}}}rPr").get("sz"),
            r.find(f"{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr").get("val"),
        )
        for r in runs_b
    ]
    assert segs_b[0] == ("DeepSeek-R1", "演示镇魂行楷", "3600", "FFD700")
    assert segs_b[1][0] == "\u2014"
    assert segs_b[1][1] in ("HarmonyOS Sans SC Medium", "Microsoft YaHei")
    assert segs_b[1][2:] == ("3600", "FFD700")
    assert segs_b[2] == ("推理强化学习精读", "演示镇魂行楷", "3600", "FFD700")

    # Case B: Subset serif theme token (+mj-ea -> Source Han Serif SC Heavy) splits U+0020 space into Noto Serif SC
    p_serif = ET.Element(f"{{{A_NS}}}p")
    rs = ET.SubElement(p_serif, f"{{{A_NS}}}r")
    rprs = ET.SubElement(rs, f"{{{A_NS}}}rPr", lang="zh-CN", sz="4400", b="1")
    ET.SubElement(rprs, f"{{{A_NS}}}latin", typeface="+mj-ea")
    ET.SubElement(rprs, f"{{{A_NS}}}ea", typeface="+mj-ea")
    ET.SubElement(rs, f"{{{A_NS}}}t").text = "旧封面标题"

    _set_paragraph_text_preserve_style(
        p_serif,
        "DeepSeek-R1 推理强化学习精读",
        font_profile={
            "display_ea": "Source Han Serif SC Heavy",
            "display_latin": "Georgia",
            "body_bold_ea": "HarmonyOS Sans SC Medium",
            "body_ea": "HarmonyOS Sans SC",
        },
    )
    runs_s = p_serif.findall(f"{{{A_NS}}}r")
    assert len(runs_s) == 3
    assert runs_s[0].find(f"{{{A_NS}}}t").text == "DeepSeek-R1"
    assert runs_s[0].find(f"{{{A_NS}}}rPr/{{{A_NS}}}ea").get("typeface") == "+mj-ea"
    t_space = runs_s[1].find(f"{{{A_NS}}}t")
    assert t_space.text == " "
    assert t_space.get(XML_SPACE_ATTR) == "preserve"
    assert runs_s[1].find(f"{{{A_NS}}}rPr/{{{A_NS}}}latin").get("typeface") == "Noto Serif SC"
    assert runs_s[1].find(f"{{{A_NS}}}rPr/{{{A_NS}}}ea").get("typeface") == "Noto Serif SC"
    assert runs_s[2].find(f"{{{A_NS}}}t").text == "推理强化学习精读"

    # Case C: Core full-Unicode font (Microsoft YaHei) stays a single unsplit run
    p_core = ET.Element(f"{{{A_NS}}}p")
    rc = ET.SubElement(p_core, f"{{{A_NS}}}r")
    rprc = ET.SubElement(rc, f"{{{A_NS}}}rPr", lang="zh-CN", sz="2400")
    ET.SubElement(rprc, f"{{{A_NS}}}latin", typeface="Microsoft YaHei")
    ET.SubElement(rprc, f"{{{A_NS}}}ea", typeface="Microsoft YaHei")
    ET.SubElement(rc, f"{{{A_NS}}}t").text = "旧文本"
    _set_paragraph_text_preserve_style(
        p_core,
        "DeepSeek-R1\u2014推理强化学习精读",
        font_profile={"display_ea": "Microsoft YaHei", "body_ea": "Microsoft YaHei", "body_bold_ea": "Microsoft YaHei"},
        font_ea_override="Microsoft YaHei",
    )
    assert len(p_core.findall(f"{{{A_NS}}}r")) == 1


def _resolve_repo_outputs_dir() -> Path:
    repo_root = Path(__file__).resolve().parents[2]
    for cand in (repo_root / "outputs", repo_root.parent / "outputs"):
        if cand.is_dir():
            return cand
    return repo_root.parent / "outputs"


def test_real_sample_13_deepsea_mining_slide5_hygiene(tmp_path: Path) -> None:
    outputs_dir = _resolve_repo_outputs_dir()
    case_dir = outputs_dir / "hy_wild_swarm_10x" / "13_deepsea_mining_auv_8p"
    assembled = case_dir / "assembled.pptx"
    spec_path = case_dir / "rewrite_spec.json"
    if not (assembled.is_file() and spec_path.is_file()):
        pytest.skip("Local outputs/hy_wild_swarm_10x/13_deepsea_mining_auv_8p not available")

    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    spec["allow_visual_warnings"] = True
    out_pptx = tmp_path / "13_deepsea_rewritten.pptx"
    rewrite_deck_in_place(assembled, spec, out_pptx=out_pptx)

    with zipfile.ZipFile(str(out_pptx), "r") as zf:
        s5_root = ET.fromstring(zf.read("ppt/slides/slide5.xml"))
    sp_tree = s5_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree is not None

    bottom_right_white_pics = []
    chart_box = None
    header_box = None
    badge_sz_by_text: dict[str, float] = {}

    for ln, el, bx in _iter_tree_world(sp_tree):
        if ln == "pic":
            if bx[0] >= 460.0 and bx[1] >= 330.0 and bx[2] >= 100.0 and bx[3] >= 100.0:
                bottom_right_white_pics.append(bx)
        elif ln == "graphicFrame" and el.find(f".//{{{C_NS}}}chart") is not None:
            chart_box = bx
        elif ln == "sp":
            txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
            if txt == "核心指标实测对比表":
                header_box = bx
            elif txt in ("定位精准", "羽流抑制", "高回收率"):
                rpr = el.find(f".//{{{A_NS}}}rPr")
                assert rpr is not None and (rpr.get("sz") or "").isdigit()
                badge_sz_by_text[txt] = int(rpr.get("sz", "0")) / 100.0

    # 1) Blank white SVG boxes pic 5, 6, 7 removed alongside hide_pics [1, 2, 3]
    assert bottom_right_white_pics == []
    # 2) Chart 0 shifted cleanly below s05_t07 ("核心指标实测对比表")
    assert chart_box is not None and header_box is not None
    assert chart_box[1] >= header_box[1] + header_box[3] + 1.5
    # 3) All 3 circular 4-char badges fit cleanly onto 1 crisp centered line inside their widened circle boxes
    assert set(badge_sz_by_text.keys()) == {"定位精准", "羽流抑制", "高回收率"}
    for b_txt, b_pt in badge_sz_by_text.items():
        assert 9.0 <= b_pt <= 18.0, f"{b_txt} unexpected font pt {b_pt}"


def test_real_sample_case1_low_altitude_slide5_pic30_demotion(tmp_path: Path) -> None:
    outputs_dir = _resolve_repo_outputs_dir()
    case_dir = outputs_dir / "custom_tpl_subagent_eval" / "case1_low_altitude_logistics"
    assembled = case_dir / "assembled.pptx"
    spec_path = case_dir / "rewrite_spec.json"
    if not (assembled.is_file() and spec_path.is_file()):
        pytest.skip("Local outputs/custom_tpl_subagent_eval/case1_low_altitude_logistics not available")

    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    spec["allow_visual_warnings"] = True
    out_pptx = tmp_path / "case1_low_altitude_rewritten.pptx"
    rewrite_deck_in_place(assembled, spec, out_pptx=out_pptx)

    with zipfile.ZipFile(str(out_pptx), "r") as zf:
        s5_root = ET.fromstring(zf.read("ppt/slides/slide5.xml"))
    sp_tree = s5_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree is not None

    children = list(sp_tree)
    pic30_idx = None
    text_indices: dict[str, int] = {}
    for ln, el, bx in _iter_tree_world(sp_tree):
        top = el
        while top.getparent() is not None and top.getparent() is not sp_tree:
            top = top.getparent()
        if top.getparent() is not sp_tree:
            continue
        dom_pos = children.index(top)
        if ln == "pic" and 60.0 <= bx[0] <= 140.0 and 240.0 <= bx[1] <= 340.0 and (bx[1] + bx[3]) <= 508.0:
            pic30_idx = dom_pos
        elif ln == "sp":
            txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
            if txt in ("上游核心供给", "飞控导航算法引擎", "空域数字孪生底座"):
                text_indices[txt] = dom_pos

    assert pic30_idx is not None, "Expected pic 30 trimmed into lower card foreground sub-box without bottom overflow"
    assert set(text_indices.keys()) == {"上游核心供给", "飞控导航算法引擎", "空域数字孪生底座"}

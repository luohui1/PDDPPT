"""Comprehensive regression tests for Track-3 v0.5 fixes:
1. True local background luminance resolution & white-on-white / dark-on-dark text contrast self-healing.
2. Automatic 37-column Gantt table trimming, merged data cell unbinding, and column highlight frame shrinking.
3. Full-width top/bottom band & single-page cover/closing university crests, contest badges, seal watermarks,
   dead high-saturation solid blocks, and bookend calligraphy/outlined brand ghost removal.
4. Slot-aware 1440px/q84 visual compositing and >2.2 MB opaque backdrop re-encoding for <25 MB package hygiene.
"""
from __future__ import annotations

import io
from pathlib import Path
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image, ImageDraw

from openppt.engines.composer import build_deck
from openppt.ooxml.package import A_NS, CT_NS, P_NS, R_NS, REL_NS, Package
from openppt.privacy import audit_pptx_privacy
from openppt.rewriter.faithful_rewriter import _hex_luminance, rewrite_deck_in_place
from openppt.rewriter.slot_contract import _iter_tree_world, extract_slot_contract
from openppt.visuals.visual_compositor import composite_replacement_image

EMU_PER_PT = 12700


def _build_base_scientific_three_slide_zmap(tmp_path: Path) -> dict[str, bytes]:
    brief = {
        "topic": "基础大模型架构评测",
        "subtitle": "回归验证测试基座",
        "presenter": "评测课题组",
        "institution": "智能计算实验室",
        "mode": "scientific",
        "palette": "nsfc_navy",
        "chapters": ["研究背景", "基准对比"],
        "slides": [
            {"archetype": "cover", "title": "基础大模型架构评测", "subtitle": "回归验证测试基座", "kicker": "2026 学术报告"},
            {
                "archetype": "three_cards",
                "chapter_index": 1,
                "kicker": "BENCHMARK",
                "title": "主流模型综合评估",
                "units": [
                    {"metric": "86.4%", "title": "常识推理", "body": "零样本多任务显著提升"},
                    {"metric": "63.2%", "title": "代码生成", "body": "长上下文编译通过率"},
                    {"metric": "3.1x", "title": "吞吐加速", "body": "显存感知分块注意力"},
                ],
            },
            {"archetype": "cover", "title": "感谢聆听", "subtitle": "敬请专家批评指正", "kicker": "THANKS"},
        ],
    }
    raw_bytes, _ = build_deck(brief, out_path=tmp_path / "seed_base.pptx", use_templates=False)
    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
        return {info.filename: zf.read(info.filename) for info in zf.infolist() if not info.is_dir()}


def _ensure_ct_default(zmap: dict[str, bytes], ext: str, mime: str) -> None:
    ct_root = ET.fromstring(zmap["[Content_Types].xml"])
    if not any(el.tag.split("}")[-1] == "Default" and (el.get("Extension") or "").lower() == ext for el in ct_root):
        ct_root.insert(0, ET.Element(f"{{{CT_NS}}}Default", Extension=ext, ContentType=mime))
        zmap["[Content_Types].xml"] = ET.tostring(ct_root, encoding="UTF-8", xml_declaration=True, standalone=True)


def _add_img_rel(rels_root: ET._Element, rid: str, target: str) -> None:
    ET.SubElement(
        rels_root,
        f"{{{REL_NS}}}Relationship",
        Id=rid,
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target=target,
    )


def _make_sp_xml(
    shape_id: int,
    name: str,
    box_pt: tuple[float, float, float, float],
    *,
    text: str | None = None,
    font_pt: float = 18.0,
    fill_el: ET._Element | None = None,
    explicit_no_fill: bool = True,
    run_fill_el: ET._Element | None = None,
    omit_run_fill: bool = False,
    border_hex: str | None = None,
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
    pg = ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", prst="rect")
    ET.SubElement(pg, f"{{{A_NS}}}avLst")
    if fill_el is not None:
        sp_pr.append(fill_el)
    elif explicit_no_fill:
        ET.SubElement(sp_pr, f"{{{A_NS}}}noFill")
    if border_hex:
        ln = ET.SubElement(sp_pr, f"{{{A_NS}}}ln", w="25400")
        lsf = ET.SubElement(ln, f"{{{A_NS}}}solidFill")
        ET.SubElement(lsf, f"{{{A_NS}}}srgbClr", val=border_hex.lstrip("#").upper())

    if text is not None:
        tx = ET.SubElement(sp, f"{{{P_NS}}}txBody")
        ET.SubElement(tx, f"{{{A_NS}}}bodyPr", wrap="square", anchor="ctr")
        ET.SubElement(tx, f"{{{A_NS}}}lstStyle")
        p = ET.SubElement(tx, f"{{{A_NS}}}p")
        r = ET.SubElement(p, f"{{{A_NS}}}r")
        rpr = ET.SubElement(r, f"{{{A_NS}}}rPr", lang="zh-CN", sz=str(int(round(font_pt * 100))), b="1")
        if not omit_run_fill:
            if run_fill_el is not None:
                rpr.append(run_fill_el)
            else:
                sf = ET.SubElement(rpr, f"{{{A_NS}}}solidFill")
                ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val="FFFFFF")
        t = ET.SubElement(r, f"{{{A_NS}}}t")
        t.text = text
    return sp


def _make_pic_xml(
    shape_id: int,
    name: str,
    rid: str,
    box_pt: tuple[float, float, float, float],
    *,
    alpha_mod_amt: int | None = None,
) -> ET._Element:
    x, y, w, h = box_pt
    pic = ET.Element(f"{{{P_NS}}}pic")
    nv = ET.SubElement(pic, f"{{{P_NS}}}nvPicPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(shape_id), name=name)
    ET.SubElement(nv, f"{{{P_NS}}}cNvPicPr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    bf = ET.SubElement(pic, f"{{{P_NS}}}blipFill")
    blip = ET.SubElement(bf, f"{{{A_NS}}}blip", {f"{{{R_NS}}}embed": rid})
    if alpha_mod_amt is not None:
        ET.SubElement(blip, f"{{{A_NS}}}alphaModFix", amt=str(alpha_mod_amt))
    st = ET.SubElement(bf, f"{{{A_NS}}}stretch")
    ET.SubElement(st, f"{{{A_NS}}}fillRect")
    sp_pr = ET.SubElement(pic, f"{{{P_NS}}}spPr")
    xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(round(x * EMU_PER_PT))), y=str(int(round(y * EMU_PER_PT))))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(round(w * EMU_PER_PT))), cy=str(int(round(h * EMU_PER_PT))))
    pg = ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", prst="rect")
    ET.SubElement(pg, f"{{{A_NS}}}avLst")
    return pic


def _make_crisp_emblem_png(w: int = 160, h: int = 48, rgb: tuple[int, int, int] = (140, 20, 35)) -> bytes:
    arr = np.zeros((h, w, 4), dtype=np.uint8)
    arr[4 : h - 4, 4 : w - 4] = [rgb[0], rgb[1], rgb[2], 255]
    for x in range(10, w - 10, 9):
        arr[8 : h - 8, x : min(x + 3, w - 8)] = [252, 252, 255, 255]
    for y in range(10, h - 10, 8):
        arr[y : min(y + 2, h - 8), 8 : w - 8] = [255, 215, 70, 255]
    bio = io.BytesIO()
    Image.fromarray(arr).save(bio, format="PNG")
    return bio.getvalue()


def _make_faded_circular_seal_png(size_px: int = 320, *, pre_faded_opaque: bool = True) -> bytes:
    """Synthesize a circular university seal watermark (like Case 14 S08 Tsinghua seal)."""
    if pre_faded_opaque:
        im = Image.new("RGB", (size_px, size_px), (255, 255, 255))
        draw = ImageDraw.Draw(im)
        # Pale lavender/purple faded concentric seal rings + inner star spokes
        pale_purple = (232, 224, 238)
        draw.ellipse((14, 14, size_px - 15, size_px - 15), outline=pale_purple, width=10)
        draw.ellipse((34, 34, size_px - 35, size_px - 35), outline=pale_purple, width=6)
        draw.ellipse((86, 86, size_px - 87, size_px - 87), outline=pale_purple, width=7)
        for deg in range(0, 360, 20):
            rad = np.deg2rad(deg)
            cx, cy = size_px * 0.5, size_px * 0.5
            x0, y0 = cx + 48 * np.cos(rad), cy + 48 * np.sin(rad)
            x1, y1 = cx + 135 * np.cos(rad), cy + 135 * np.sin(rad)
            draw.line((x0, y0, x1, y1), fill=(236, 229, 241), width=4)
    else:
        im = Image.new("RGBA", (size_px, size_px), (0, 0, 0, 0))
        draw = ImageDraw.Draw(im)
        semi_purple = (110, 45, 145, 58)
        draw.ellipse((14, 14, size_px - 15, size_px - 15), outline=semi_purple, width=10)
        draw.ellipse((40, 40, size_px - 41, size_px - 41), outline=semi_purple, width=6)
        draw.ellipse((90, 90, size_px - 91, size_px - 91), outline=semi_purple, width=7)
    bio = io.BytesIO()
    im.save(bio, format="PNG")
    return bio.getvalue()


def test_item1_local_bg_luminance_cascade_and_contrast_self_healing(tmp_path: Path) -> None:
    """Verify 3-tier local_bg_lum + schemeClr/prstClr/tx1 run contrast auto-healing across white-on-white & dark-on-dark."""
    zmap = _build_base_scientific_three_slide_zmap(tmp_path)
    _ensure_ct_default(zmap, "png", "image/png")

    # Split backdrop image on Slide 3: left half dark emerald-black (lum ~0.07), right half bright white-ice (lum ~0.95)
    split_arr = np.zeros((240, 480, 3), dtype=np.uint8)
    split_arr[:, :240] = [8, 26, 20]
    split_arr[:, 240:] = [242, 246, 250]
    split_buf = io.BytesIO()
    Image.fromarray(split_arr).save(split_buf, format="PNG")
    zmap["ppt/media/test_split_stage.png"] = split_buf.getvalue()

    # Slide 2: Clear existing shapes, install white <p:bg>, and place dark top-bar on slideLayout for Slide 2
    s2_root = ET.fromstring(zmap["ppt/slides/slide2.xml"])
    s2_rels = ET.fromstring(zmap["ppt/slides/_rels/slide2.xml.rels"])
    s2_csld = s2_root.find(f"{{{P_NS}}}cSld")
    assert s2_csld is not None
    old_bg2 = s2_csld.find(f"{{{P_NS}}}bg")
    if old_bg2 is not None:
        s2_csld.remove(old_bg2)
    s2_tree = s2_csld.find(f"{{{P_NS}}}spTree")
    assert s2_tree is not None
    for ch in list(s2_tree):
        if ch.tag.split("}")[-1] not in ("nvGrpSpPr", "grpSpPr"):
            s2_tree.remove(ch)

    # Put a dark top bar (y=0..56) on Slide 2's slideLayout (leaving y > 60 white via master <p:bg>)
    s2_layout_part = None
    for r in s2_rels:
        if (r.get("Type") or "").endswith("/slideLayout"):
            s2_layout_part = "ppt/slideLayouts/" + Path(r.get("Target", "")).name
            break
    assert s2_layout_part and s2_layout_part in zmap
    ly_root = ET.fromstring(zmap[s2_layout_part])
    ly_tree = ly_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert ly_tree is not None
    ly_fill = ET.Element(f"{{{A_NS}}}solidFill")
    ET.SubElement(ly_fill, f"{{{A_NS}}}srgbClr", val="0F3D7A")
    ly_tree.append(_make_sp_xml(7101, "LayoutDarkTopBar", (0.0, 0.0, 960.0, 56.0), fill_el=ly_fill, explicit_no_fill=False))
    zmap[s2_layout_part] = ET.tostring(ly_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    # On Slide 2:
    # (a) White header over slideLayout's dark top bar -> MUST stay white!
    s2_tree.append(_make_sp_xml(7201, "ValidWhiteOnLayoutBar", (36.0, 10.0, 320.0, 36.0), text="01 正常深底白字页眉", font_pt=22.0))
    # (b) 60pt prstClr="white" closing-style hero on white body area (Case 15 S09) -> MUST heal to dark primary (lum <= 0.22)!
    prst_w_sf = ET.Element(f"{{{A_NS}}}solidFill")
    ET.SubElement(prst_w_sf, f"{{{A_NS}}}prstClr", val="white")
    s2_tree.append(
        _make_sp_xml(
            7202,
            "InvisibleWhiteHero60",
            (140.0, 120.0, 680.0, 88.0),
            text="感谢聆听 敬请专家批评指正",
            font_pt=60.0,
            run_fill_el=prst_w_sf,
        )
    )
    # (c) 24pt schemeClr="bg1" (white via clrMap bg1->lt1) header on white area (Case 11/16/17/19) -> MUST heal to dark primary!
    sch_w_sf = ET.Element(f"{{{A_NS}}}solidFill")
    ET.SubElement(sch_w_sf, f"{{{A_NS}}}schemeClr", val="bg1")
    s2_tree.append(
        _make_sp_xml(
            7203,
            "LostTopbarSchemeWhite",
            (60.0, 235.0, 360.0, 42.0),
            text="03 模型与实验",
            font_pt=24.0,
            run_fill_el=sch_w_sf,
        )
    )
    # (d) 14pt faint gray #D9D9D9 body/TOC item on white (Case 14/17) -> MUST heal to #1E293B!
    gray_sf = ET.Element(f"{{{A_NS}}}solidFill")
    ET.SubElement(gray_sf, f"{{{A_NS}}}srgbClr", val="D9D9D9")
    s2_tree.append(
        _make_sp_xml(
            7204,
            "FaintGrayBodyOnWhite",
            (60.0, 300.0, 420.0, 34.0),
            text="02 双向Transformer编码器与掩码预训练",
            font_pt=14.0,
            run_fill_el=gray_sf,
        )
    )
    # (e) White text inside a shape with its OWN dark schemeClr="accent1" shade fill -> MUST stay white!
    own_dark_sf = ET.Element(f"{{{A_NS}}}solidFill")
    sc_acc = ET.SubElement(own_dark_sf, f"{{{A_NS}}}schemeClr", val="accent1")
    ET.SubElement(sc_acc, f"{{{A_NS}}}shade", val="45000")
    s2_tree.append(
        _make_sp_xml(
            7205,
            "SelfDarkPillWhiteText",
            (60.0, 365.0, 220.0, 40.0),
            text="深底胶囊白字保持",
            font_pt=15.0,
            fill_el=own_dark_sf,
            explicit_no_fill=False,
        )
    )
    zmap["ppt/slides/slide2.xml"] = ET.tostring(s2_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    # Slide 3: Test split <p:pic> local crop sampling (Case 01 S09 dark-on-dark inherited tx1 + right-half white-on-light)
    s3_root = ET.fromstring(zmap["ppt/slides/slide3.xml"])
    s3_rels = ET.fromstring(zmap["ppt/slides/_rels/slide3.xml.rels"])
    s3_tree = s3_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s3_tree is not None
    for ch in list(s3_tree):
        if ch.tag.split("}")[-1] not in ("nvGrpSpPr", "grpSpPr"):
            s3_tree.remove(ch)
    _add_img_rel(s3_rels, "rId701", "../media/test_split_stage.png")
    s3_tree.append(_make_pic_xml(7301, "SplitStageBackdrop", "rId701", (0.0, 0.0, 960.0, 540.0)))
    # Left half (x=40..420 over dark green-black [8,26,20]) with NO explicit run color (inherits tx1=000000) -> MUST heal to F8FAFC!
    s3_tree.append(
        _make_sp_xml(
            7302,
            "DarkStageInheritedBlackHero",
            (48.0, 180.0, 360.0, 84.0),
            text="蔚蓝深潜",
            font_pt=54.0,
            omit_run_fill=True,
        )
    )
    # Right half (x=520..900 over bright ice [242,246,250]) with explicit white text -> MUST heal to dark primary!
    s3_tree.append(
        _make_sp_xml(
            7303,
            "BrightHalfWhiteTitle",
            (530.0, 180.0, 360.0, 64.0),
            text="亮区自适应深色标题",
            font_pt=28.0,
        )
    )
    zmap["ppt/slides/slide3.xml"] = ET.tostring(s3_root, encoding="UTF-8", xml_declaration=True, standalone=True)
    zmap["ppt/slides/_rels/slide3.xml.rels"] = ET.tostring(s3_rels, encoding="UTF-8", xml_declaration=True, standalone=True)

    src_pptx = tmp_path / "src_contrast.pptx"
    with zipfile.ZipFile(str(src_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    out_pptx = tmp_path / "out_contrast.pptx"
    res = rewrite_deck_in_place(
        src_pptx,
        {
            "mode": "scientific",
            "style": "crimson_award",
            "allow_visual_warnings": True,
            "slides": {
                "2": {"slots": {}},
                "3": {"slots": {}},
            },
        },
        out_pptx=out_pptx,
    )
    assert res["contrast_runs_healed"] >= 5
    assert Package(out_pptx.read_bytes()).validate() == []

    with zipfile.ZipFile(str(out_pptx), "r") as zres:
        res_s2 = ET.fromstring(zres.read("ppt/slides/slide2.xml"))
        res_s3 = ET.fromstring(zres.read("ppt/slides/slide3.xml"))

    def _run_hex_by_shape_name(root: ET._Element, target_name: str) -> str:
        for sp in root.findall(f".//{{{P_NS}}}sp"):
            cnv = sp.find(f".//{{{P_NS}}}cNvPr")
            if cnv is not None and cnv.get("name") == target_name:
                clr = sp.find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
                assert clr is not None, f"Expected explicit srgbClr on {target_name}"
                return (clr.get("val") or "").upper()
        raise AssertionError(f"Shape {target_name} not found")

    assert _run_hex_by_shape_name(res_s2, "ValidWhiteOnLayoutBar") == "FFFFFF"
    hero_hex = _run_hex_by_shape_name(res_s2, "InvisibleWhiteHero60")
    assert (_hex_luminance(hero_hex) or 1.0) <= 0.22
    lost_bar_hex = _run_hex_by_shape_name(res_s2, "LostTopbarSchemeWhite")
    assert (_hex_luminance(lost_bar_hex) or 1.0) <= 0.22
    assert _run_hex_by_shape_name(res_s2, "FaintGrayBodyOnWhite") == "1E293B"
    assert _run_hex_by_shape_name(res_s2, "SelfDarkPillWhiteText") == "FFFFFF"

    assert _run_hex_by_shape_name(res_s3, "DarkStageInheritedBlackHero") == "F8FAFC"
    bright_half_hex = _run_hex_by_shape_name(res_s3, "BrightHalfWhiteTitle")
    assert (_hex_luminance(bright_half_hex) or 1.0) <= 0.22


def _make_gantt_37col_table_gf(
    shape_id: int,
    box_pt: tuple[float, float, float, float],
    *,
    n_cols: int = 37,
    n_rows: int = 11,
) -> tuple[ET._Element, int]:
    x, y, w, h = box_pt
    gf = ET.Element(f"{{{P_NS}}}graphicFrame")
    nv = ET.SubElement(gf, f"{{{P_NS}}}nvGraphicFramePr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(shape_id), name="GanttTable37")
    ET.SubElement(nv, f"{{{P_NS}}}cNvGraphicFramePr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    xf = ET.SubElement(gf, f"{{{P_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(round(x * EMU_PER_PT))), y=str(int(round(y * EMU_PER_PT))))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(round(w * EMU_PER_PT))), cy=str(int(round(h * EMU_PER_PT))))

    gr = ET.SubElement(gf, f"{{{A_NS}}}graphic")
    gd = ET.SubElement(gr, f"{{{A_NS}}}graphicData", uri="http://schemas.openxmlformats.org/drawingml/2006/table")
    tbl = ET.SubElement(gd, f"{{{A_NS}}}tbl")
    ET.SubElement(tbl, f"{{{A_NS}}}tblPr", firstRow="1", bandRow="1")
    tgrid = ET.SubElement(tbl, f"{{{A_NS}}}tblGrid")

    col0_emu = int(round(92.0 * EMU_PER_PT))
    rem_emu = int(round(w * EMU_PER_PT)) - col0_emu
    per_week_emu = rem_emu // (n_cols - 1)
    col_ws = [col0_emu] + [per_week_emu] * (n_cols - 1)
    col_ws[-1] += int(round(w * EMU_PER_PT)) - sum(col_ws)
    for cw in col_ws:
        ET.SubElement(tgrid, f"{{{A_NS}}}gridCol", w=str(cw))

    row_h_emu = int(round((h / n_rows) * EMU_PER_PT))
    for ri in range(n_rows):
        tr = ET.SubElement(tbl, f"{{{A_NS}}}tr", h=str(row_h_emu))
        for ci in range(n_cols):
            tc = ET.SubElement(tr, f"{{{A_NS}}}tc")
            # Inject Gantt merged quarter header spans on row 0 AND row 3 col 1+2 merge (Case 14/16 S06)
            if ri == 0 and ci == 1:
                tc.set("gridSpan", "9")
            elif ri == 0 and 2 <= ci <= 9:
                tc.set("hMerge", "1")
            elif ri == 3 and ci == 1:
                tc.set("gridSpan", "2")
            elif ri == 3 and ci == 2:
                tc.set("hMerge", "1")

            tb = ET.SubElement(tc, f"{{{A_NS}}}txBody")
            ET.SubElement(tb, f"{{{A_NS}}}bodyPr")
            ET.SubElement(tb, f"{{{A_NS}}}lstStyle")
            p = ET.SubElement(tb, f"{{{A_NS}}}p")
            if tc.get("hMerge") != "1":
                r = ET.SubElement(p, f"{{{A_NS}}}r")
                rpr = ET.SubElement(r, f"{{{A_NS}}}rPr", lang="zh-CN", sz="1000")
                sf = ET.SubElement(rpr, f"{{{A_NS}}}solidFill")
                ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val="1E293B")
                ET.SubElement(r, f"{{{A_NS}}}t").text = f"R{ri}C{ci}"
                tc_pr = ET.SubElement(tc, f"{{{A_NS}}}tcPr")
                csf = ET.SubElement(tc_pr, f"{{{A_NS}}}solidFill")
                ET.SubElement(csf, f"{{{A_NS}}}srgbClr", val="0F3D7A" if ri == 0 else "F8FAFC")
            else:
                ET.SubElement(tc, f"{{{A_NS}}}tcPr")
    return gf, sum(col_ws)


def test_item2_gantt_37col_auto_trim_unmerge_and_highlight_box_shrink(tmp_path: Path) -> None:
    """Verify 37-column Gantt table trims to 6 readable columns preserving total_w, unmerges row 3 col 3, and shrinks column highlight frame."""
    zmap = _build_base_scientific_three_slide_zmap(tmp_path)
    s2_root = ET.fromstring(zmap["ppt/slides/slide2.xml"])
    s2_tree = s2_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s2_tree is not None
    for ch in list(s2_tree):
        if ch.tag.split("}")[-1] not in ("nvGrpSpPr", "grpSpPr"):
            s2_tree.remove(ch)

    tbl_box = (60.0, 110.0, 840.0, 330.0)
    gf_el, orig_total_w_emu = _make_gantt_37col_table_gf(7401, tbl_box, n_cols=37, n_rows=11)
    s2_tree.append(gf_el)
    # Add an orange column-highlight frame <p:sp> wrapping column 2 from y=106 down to y=444 (orig bottom 440 + 4pt)
    col_hl_sp = _make_sp_xml(
        7402,
        "OrangeColumnHighlightBox",
        (200.0, 106.0, 140.0, 338.0),
        text=None,
        explicit_no_fill=True,
        border_hex="F97316",
    )
    s2_tree.append(col_hl_sp)
    zmap["ppt/slides/slide2.xml"] = ET.tostring(s2_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    src_pptx = tmp_path / "src_tbl37.pptx"
    with zipfile.ZipFile(str(src_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    benchmark_rows = [
        ["模型名称", "参数量", "MMLU", "GSM8K", "HumanEval", "综合结论"],
        ["GPT-3", "175B", "43.9%", "14.6%", "0.0%", "闭源基线"],
        ["Chinchilla", "70B", "67.5%", "58.4%", "18.3%", "计算最优缩放"],
        ["ImageNet-Sketch", "25.2%", "60.2% (+35.0%)", "79.8%", "46.9%", "第3列不丢失"],
        ["LLaMA-65B", "65B", "63.4%", "50.9%", "23.7%", "全面超越同级"],
    ]
    out_pptx = tmp_path / "out_tbl37.pptx"
    rewrite_deck_in_place(
        src_pptx,
        {
            "mode": "scientific",
            "allow_visual_warnings": True,
            "slides": {
                "2": {
                    "tables": {
                        "0": {
                            "trim_rows": True,
                            "cells": benchmark_rows,
                        }
                    }
                }
            },
        },
        out_pptx=out_pptx,
    )
    assert Package(out_pptx.read_bytes()).validate() == []

    with zipfile.ZipFile(str(out_pptx), "r") as zres:
        res_s2 = ET.fromstring(zres.read("ppt/slides/slide2.xml"))

    tbl = res_s2.find(f".//{{{A_NS}}}tbl")
    assert tbl is not None
    gcs = tbl.findall(f"./{{{A_NS}}}tblGrid/{{{A_NS}}}gridCol")
    assert len(gcs) == 6
    new_ws = [int(gc.get("w", "0")) for gc in gcs]
    assert sum(new_ws) == orig_total_w_emu
    for w_emu in new_ws:
        assert (w_emu / EMU_PER_PT) >= 52.0

    trs = tbl.findall(f"{{{A_NS}}}tr")
    assert len(trs) == 5
    for tr in trs:
        tcs = tr.findall(f"{{{A_NS}}}tc")
        assert len(tcs) == 6
        for tc in tcs:
            for attr in ("gridSpan", "hMerge", "rowSpan", "vMerge"):
                assert attr not in tc.attrib

    row3_col2_txt = "".join(t.text or "" for t in trs[3].findall(f"{{{A_NS}}}tc")[2].findall(f".//{{{A_NS}}}t")).strip()
    assert row3_col2_txt == "60.2% (+35.0%)"

    res_tree = res_s2.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert res_tree is not None
    new_tbl_box = None
    new_hl_box = None
    for ln, el, bx in _iter_tree_world(res_tree):
        if ln == "graphicFrame":
            new_tbl_box = bx
        elif ln == "sp":
            cnv = el.find(f".//{{{P_NS}}}cNvPr")
            if cnv is not None and cnv.get("name") == "OrangeColumnHighlightBox":
                new_hl_box = bx
    assert new_tbl_box is not None and new_hl_box is not None
    assert new_tbl_box[3] < 240.0
    assert abs((new_hl_box[1] + new_hl_box[3]) - (new_tbl_box[1] + new_tbl_box[3] + 4.0)) <= 6.0


def _make_complex_calligraphy_custgeom_sp(shape_id: int, name: str, box_pt: tuple[float, float, float, float]) -> ET._Element:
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
    cg = ET.SubElement(sp_pr, f"{{{A_NS}}}custGeom")
    ET.SubElement(cg, f"{{{A_NS}}}avLst")
    ET.SubElement(cg, f"{{{A_NS}}}gdLst")
    ET.SubElement(cg, f"{{{A_NS}}}ahLst")
    ET.SubElement(cg, f"{{{A_NS}}}cxnLst")
    ET.SubElement(cg, f"{{{A_NS}}}rect", l="0", t="0", r="r", b="b")
    plst = ET.SubElement(cg, f"{{{A_NS}}}pathLst")
    path = ET.SubElement(plst, f"{{{A_NS}}}path", w="1000", h="1000")
    for k in range(8):
        mv = ET.SubElement(path, f"{{{A_NS}}}moveTo")
        ET.SubElement(mv, f"{{{A_NS}}}pt", x=str(k * 110), y="100")
        for s in range(3):
            ln = ET.SubElement(path, f"{{{A_NS}}}lnTo")
            ET.SubElement(ln, f"{{{A_NS}}}pt", x=str(k * 110 + 40 + s * 15), y=str(260 + s * 180))
        ET.SubElement(path, f"{{{A_NS}}}close")
    sf = ET.SubElement(sp_pr, f"{{{A_NS}}}solidFill")
    ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val="D4AF37")
    return sp


def test_item3_topband_crests_contest_seal_dead_color_blocks_and_calligraphy_ghosts(tmp_path: Path) -> None:
    """Verify full-width top/bottom band crests, single cover/closing logos, faded Tsinghua seal, #00B0F0/#FFC000 dead blocks, and overlapping calligraphy ghosts."""
    zmap = _build_base_scientific_three_slide_zmap(tmp_path)
    _ensure_ct_default(zmap, "png", "image/png")

    zmap["ppt/media/top_center_pku.png"] = _make_crisp_emblem_png(190, 52, (150, 20, 30))
    zmap["ppt/media/top_right_bnu_wide.png"] = _make_crisp_emblem_png(248, 56, (85, 30, 130))
    zmap["ppt/media/faded_tsinghua_seal.png"] = _make_faded_circular_seal_png(320, pre_faded_opaque=True)
    zmap["ppt/media/callig_ghost_you.png"] = _make_crisp_emblem_png(340, 130, (212, 165, 45))
    zmap["ppt/media/fullwidth_banner.png"] = _make_crisp_emblem_png(640, 64, (15, 61, 122))

    # Slide 1 (Cover):
    # - Top-center PKU crest <p:pic> (x=385, y=48, w=190, h=52) -> MUST BE REMOVED
    # - Top-right wide BNU crest <p:pic> (x=680, y=26, w=248, h=56) -> MUST BE REMOVED
    # - Top-center vendor text logo "像素答辩" (x=415, y=72, w=130, h=24) -> MUST BE REMOVED
    # - Full-width header banner (w=960 > 320pt) -> MUST BE PRESERVED
    # - Unreplaced donor calligraphy <p:pic> ("油有所治") & complex <a:custGeom> ("针织大师") overlapping rewritten cover_title -> MUST BE REMOVED
    s1_root = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    s1_rels = ET.fromstring(zmap["ppt/slides/_rels/slide1.xml.rels"])
    s1_tree = s1_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s1_tree is not None
    _add_img_rel(s1_rels, "rId751", "../media/top_center_pku.png")
    _add_img_rel(s1_rels, "rId752", "../media/top_right_bnu_wide.png")
    _add_img_rel(s1_rels, "rId753", "../media/callig_ghost_you.png")
    _add_img_rel(s1_rels, "rId754", "../media/fullwidth_banner.png")

    # Find cover_title box on Slide 1 so our ghosts overlap >= 25% with it
    cover_title_idx = None
    cover_title_box = (120.0, 120.0, 680.0, 110.0)
    slot_cursor = 0
    for ln, el, bx in _iter_tree_world(s1_tree):
        if ln == "sp":
            txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
            if txt:
                if "基础大模型架构评测" in txt:
                    cover_title_idx = slot_cursor
                    cover_title_box = bx
                slot_cursor += 1
    assert cover_title_idx is not None

    s1_tree.insert(2, _make_pic_xml(7501, "PreservedWideTopBanner", "rId754", (0.0, 0.0, 960.0, 52.0)))
    s1_tree.append(_make_pic_xml(7502, "TopCenterPKUCrest", "rId751", (385.0, 38.0, 190.0, 52.0)))
    s1_tree.append(_make_pic_xml(7503, "TopRightWideBNUCrest", "rId752", (680.0, 22.0, 248.0, 56.0)))
    s1_tree.append(_make_sp_xml(7504, "TopCenterVendorLogo", (415.0, 68.0, 130.0, 24.0), text="像素答辩", font_pt=14.0))
    gx = cover_title_box[0] + 40.0
    gy = cover_title_box[1] + 10.0
    s1_tree.append(_make_pic_xml(7505, "DonorCalligPicGhost", "rId753", (gx, gy, 320.0, 110.0)))
    s1_tree.append(_make_complex_calligraphy_custgeom_sp(7506, "DonorOutlinedCustGeomGhost", (gx + 120.0, gy, 280.0, 105.0)))
    zmap["ppt/slides/slide1.xml"] = ET.tostring(s1_root, encoding="UTF-8", xml_declaration=True, standalone=True)
    zmap["ppt/slides/_rels/slide1.xml.rels"] = ET.tostring(s1_rels, encoding="UTF-8", xml_declaration=True, standalone=True)

    # Slide 2 (Content):
    # - Glaring dead solid cyan #00B0F0 block (240x180pt = 43200 pt^2, no text) -> MUST BE REMOVED (Case 06)
    # - Glaring dead solid yellow #FFC000 block (320x150pt = 48000 pt^2, no text) -> MUST BE REMOVED (Case 05/08)
    # - Backing #00B0F0 card that DOES support kept text -> MUST BE PRESERVED
    # - Dark navy card #0D2142 (low luminance, no text) -> MUST BE PRESERVED
    s2_root = ET.fromstring(zmap["ppt/slides/slide2.xml"])
    s2_tree = s2_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s2_tree is not None
    for ch in list(s2_tree):
        if ch.tag.split("}")[-1] not in ("nvGrpSpPr", "grpSpPr"):
            s2_tree.remove(ch)
    cyan_sf = ET.Element(f"{{{A_NS}}}solidFill")
    ET.SubElement(cyan_sf, f"{{{A_NS}}}srgbClr", val="00B0F0")
    yellow_sf = ET.Element(f"{{{A_NS}}}solidFill")
    ET.SubElement(yellow_sf, f"{{{A_NS}}}srgbClr", val="FFC000")
    cyan_backed_sf = ET.Element(f"{{{A_NS}}}solidFill")
    ET.SubElement(cyan_backed_sf, f"{{{A_NS}}}srgbClr", val="00B0F0")
    dark_navy_sf = ET.Element(f"{{{A_NS}}}solidFill")
    ET.SubElement(dark_navy_sf, f"{{{A_NS}}}srgbClr", val="0D2142")

    s2_tree.append(_make_sp_xml(7601, "DeadCyanPlaceholder", (40.0, 120.0, 240.0, 180.0), fill_el=cyan_sf, explicit_no_fill=False))
    s2_tree.append(_make_sp_xml(7602, "DeadYellowPlaceholder", (320.0, 120.0, 320.0, 150.0), fill_el=yellow_sf, explicit_no_fill=False))
    s2_tree.append(_make_sp_xml(7603, "KeptTextBackingCyanCard", (680.0, 120.0, 220.0, 90.0), fill_el=cyan_backed_sf, explicit_no_fill=False))
    s2_tree.append(_make_sp_xml(7604, "KeptForegroundCardTitle", (700.0, 142.0, 180.0, 40.0), text="有效承载文本色块", font_pt=18.0))
    s2_tree.append(_make_sp_xml(7605, "PreservedDarkNavySurface", (40.0, 340.0, 240.0, 120.0), fill_el=dark_navy_sf, explicit_no_fill=False))
    zmap["ppt/slides/slide2.xml"] = ET.tostring(s2_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    # Slide 3 (Closing):
    # - Single-occurrence top-left contest badge "第九届中国国际“互联网+”大学生创新创业大赛" (x=32, y=26, w=268, h=32, Case 04 S08) -> MUST BE REMOVED
    # - Left-half faded circular Tsinghua seal watermark <p:pic> (430x430pt, Case 14 S08) -> MUST BE REMOVED
    s3_root = ET.fromstring(zmap["ppt/slides/slide3.xml"])
    s3_rels = ET.fromstring(zmap["ppt/slides/_rels/slide3.xml.rels"])
    s3_tree = s3_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s3_tree is not None
    _add_img_rel(s3_rels, "rId771", "../media/faded_tsinghua_seal.png")
    s3_tree.insert(2, _make_pic_xml(7701, "FadedTsinghuaCircularSeal", "rId771", (36.0, 48.0, 430.0, 430.0)))
    s3_tree.append(
        _make_sp_xml(
            7702,
            "SingleClosingContestBadge",
            (32.0, 24.0, 268.0, 32.0),
            text="第九届中国国际“互联网+”大学生创新创业大赛",
            font_pt=12.0,
        )
    )
    zmap["ppt/slides/slide3.xml"] = ET.tostring(s3_root, encoding="UTF-8", xml_declaration=True, standalone=True)
    zmap["ppt/slides/_rels/slide3.xml.rels"] = ET.tostring(s3_rels, encoding="UTF-8", xml_declaration=True, standalone=True)

    src_pptx = tmp_path / "src_hygiene.pptx"
    with zipfile.ZipFile(str(src_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    src_contract = extract_slot_contract(src_pptx)
    s1_slots_contract = next(sl["slots"] for sl in src_contract["slides"] if sl["slide"] == 1)
    cover_title_sid = next(s["slot_id"] for s in s1_slots_contract if "基础大模型架构评测" in s["text"])

    out_pptx = tmp_path / "out_hygiene.pptx"
    rewrite_deck_in_place(
        src_pptx,
        {
            "mode": "flagship_3d",
            "allow_visual_warnings": True,
            "slides": {
                "1": {"slots": {cover_title_sid: "光穹储能智能微网调度平台"}},
                "2": {"slots": {}},
                "3": {"slots": {}},
            },
        },
        out_pptx=out_pptx,
    )
    assert Package(out_pptx.read_bytes()).validate() == []
    assert audit_pptx_privacy(out_pptx)["privacy_issues"] == 0

    with zipfile.ZipFile(str(out_pptx), "r") as zres:
        s1_names = {c.get("name") or "" for c in ET.fromstring(zres.read("ppt/slides/slide1.xml")).findall(f".//{{{P_NS}}}cNvPr")}
        s2_names = {c.get("name") or "" for c in ET.fromstring(zres.read("ppt/slides/slide2.xml")).findall(f".//{{{P_NS}}}cNvPr")}
        s3_names = {c.get("name") or "" for c in ET.fromstring(zres.read("ppt/slides/slide3.xml")).findall(f".//{{{P_NS}}}cNvPr")}
        s1_txt = zres.read("ppt/slides/slide1.xml").decode("utf-8")
        s3_txt = zres.read("ppt/slides/slide3.xml").decode("utf-8")

    assert "TopCenterPKUCrest" not in s1_names
    assert "TopRightWideBNUCrest" not in s1_names
    assert "TopCenterVendorLogo" not in s1_names
    assert "像素答辩" not in s1_txt
    assert "DonorCalligPicGhost" not in s1_names
    assert "DonorOutlinedCustGeomGhost" not in s1_names
    assert "PreservedWideTopBanner" in s1_names

    assert "DeadCyanPlaceholder" not in s2_names
    assert "DeadYellowPlaceholder" not in s2_names
    assert "KeptTextBackingCyanCard" in s2_names
    assert "KeptForegroundCardTitle" in s2_names
    assert "PreservedDarkNavySurface" in s2_names

    assert "FadedTsinghuaCircularSeal" not in s3_names
    assert "SingleClosingContestBadge" not in s3_names
    assert "互联网+" not in s3_txt


def test_item4_visual_compositor_1440_q84_and_oversized_backdrop_slimming(tmp_path: Path) -> None:
    """Verify min(1440, max(640, int(slot_max_pt * 2.2))) JPEG q=84 cap and >2.2 MB opaque backdrop slimming."""
    rng = np.random.default_rng(2026)
    noisy_rgb = rng.integers(0, 256, size=(2160, 3840, 3), dtype=np.uint8)
    huge_im = Image.fromarray(noisy_rgb)

    # 1. Small 220x150 pt slot -> max(640, int(220 * 2.2)=484) = 640px JPEG
    b_small, ext_small = composite_replacement_image(
        huge_im,
        (40.0, 120.0, 220.0, 150.0),
        blend_mode="raw",
        is_dark_stage=False,
        fit_mode="cover",
    )
    assert ext_small == "jpg"
    with Image.open(io.BytesIO(b_small)) as im_s:
        assert max(im_s.size) == 640

    # 2. Medium 420x280 pt slot -> int(420 * 2.2) = 924px JPEG
    b_med, ext_med = composite_replacement_image(
        huge_im,
        (40.0, 120.0, 420.0, 280.0),
        blend_mode="raw",
        is_dark_stage=False,
        fit_mode="cover",
    )
    assert ext_med == "jpg"
    with Image.open(io.BytesIO(b_med)) as im_m:
        assert max(im_m.size) == 924

    # 3. Full-slide 960x540 pt slot -> min(1440, int(960 * 2.2)=2112) = 1440px JPEG
    b_full, ext_full = composite_replacement_image(
        huge_im,
        (0.0, 0.0, 960.0, 540.0),
        blend_mode="raw",
        is_dark_stage=False,
        fit_mode="cover",
    )
    assert ext_full == "jpg"
    with Image.open(io.BytesIO(b_full)) as im_f:
        assert max(im_f.size) == 1440

    # 4. Package-level slimming of unreplaced >2.2 MB opaque PNG backdrop vs preservation of >=2% transparent PNG
    zmap = _build_base_scientific_three_slide_zmap(tmp_path)
    _ensure_ct_default(zmap, "png", "image/png")

    opaque_bg_arr = rng.integers(10, 245, size=(1600, 2560, 3), dtype=np.uint8)
    opaque_buf = io.BytesIO()
    Image.fromarray(opaque_bg_arr).save(opaque_buf, format="PNG", compress_level=1)
    opaque_png_bytes = opaque_buf.getvalue()
    assert len(opaque_png_bytes) > int(2.2 * 1024 * 1024)
    zmap["ppt/media/huge_unreplaced_bg.png"] = opaque_png_bytes

    trans_arr = np.zeros((1500, 2200, 4), dtype=np.uint8)
    trans_arr[180:, :, :3] = rng.integers(0, 255, size=(1320, 2200, 3), dtype=np.uint8)
    trans_arr[180:, :, 3] = 255  # Top 12% rows are fully transparent (>= 2% transparency)
    trans_buf = io.BytesIO()
    Image.fromarray(trans_arr).save(trans_buf, format="PNG", compress_level=1)
    trans_png_bytes = trans_buf.getvalue()
    assert len(trans_png_bytes) > int(2.2 * 1024 * 1024)
    zmap["ppt/media/huge_cutout_alpha.png"] = trans_png_bytes

    s2_root = ET.fromstring(zmap["ppt/slides/slide2.xml"])
    s2_rels = ET.fromstring(zmap["ppt/slides/_rels/slide2.xml.rels"])
    s2_tree = s2_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s2_tree is not None
    _add_img_rel(s2_rels, "rId791", "../media/huge_unreplaced_bg.png")
    _add_img_rel(s2_rels, "rId792", "../media/huge_cutout_alpha.png")
    s2_tree.insert(2, _make_pic_xml(7901, "UnreplacedHugeBackdrop", "rId791", (0.0, 0.0, 960.0, 540.0)))
    s2_tree.append(_make_pic_xml(7902, "TransparentForegroundSubject", "rId792", (540.0, 120.0, 340.0, 320.0)))
    zmap["ppt/slides/slide2.xml"] = ET.tostring(s2_root, encoding="UTF-8", xml_declaration=True, standalone=True)
    zmap["ppt/slides/_rels/slide2.xml.rels"] = ET.tostring(s2_rels, encoding="UTF-8", xml_declaration=True, standalone=True)

    src_pptx = tmp_path / "src_bloat.pptx"
    with zipfile.ZipFile(str(src_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    out_pptx = tmp_path / "out_slimmed.pptx"
    res = rewrite_deck_in_place(
        src_pptx,
        {
            "mode": "scientific",
            "allow_visual_warnings": True,
            "slides": {"2": {"slots": {}}},
        },
        out_pptx=out_pptx,
    )
    assert res["media_slimmed"] >= 1
    assert res["media_bytes_saved"] > 1_500_000
    assert out_pptx.stat().st_size < 25 * 1024 * 1024
    assert Package(out_pptx.read_bytes()).validate() == []

    with zipfile.ZipFile(str(out_pptx), "r") as zres:
        names = set(zres.namelist())
        assert "ppt/media/huge_unreplaced_bg.png" not in names
        slim_jpgs = [n for n in names if n.startswith("ppt/media/huge_unreplaced_bg") and n.endswith(".jpg")]
        assert len(slim_jpgs) == 1
        with Image.open(io.BytesIO(zres.read(slim_jpgs[0]))) as slim_im:
            assert slim_im.width <= 1920 and slim_im.height <= 1080
        # Genuine transparent PNG (>=2% alpha) was NOT converted to lossy opaque JPEG
        assert "ppt/media/huge_cutout_alpha.png" in names


def test_track3_owned_files_contain_zero_middle_dots() -> None:
    """Ensure zero literal middle-dot characters (U+00B7 / U+30FB) exist in all Track-3 owned files."""
    repo_root = Path(__file__).resolve().parents[1]
    owned = [
        repo_root / "src" / "openppt" / "rewriter" / "faithful_rewriter.py",
        repo_root / "src" / "openppt" / "privacy" / "sanitizer.py",
        repo_root / "src" / "openppt" / "visuals" / "visual_compositor.py",
        Path(__file__).resolve(),
    ]
    forbidden = (chr(0x00B7), chr(0x30FB))
    for fp in owned:
        text = fp.read_text(encoding="utf-8")
        for ch in forbidden:
            assert ch not in text, f"Forbidden middle dot {hex(ord(ch))} found in {fp}"

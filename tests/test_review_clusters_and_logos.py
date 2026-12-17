"""Targeted regression tests for char_clusters reading order/ordinals and sanitizer raster corner logos & RFC-2606 emails."""
from __future__ import annotations

import io
from pathlib import Path
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image
from pptx import Presentation
from pptx.util import Pt

from openppt.engines.composer import build_deck
from openppt.ooxml.package import A_NS, CT_NS, P_NS, R_NS, REL_NS, Package
from openppt.privacy import audit_pptx_privacy, sanitize_pptx_file
from openppt.rewriter.char_clusters import (
    detect_char_clusters,
    is_ordinal_enumeration_sequence,
    resolve_cluster_rewrite_plan,
)
from openppt.rewriter.slot_contract import build_spec_template, extract_slot_contract

EMU_PER_PT = 12700


def _new_widescreen_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    return prs


def _add_box(
    slide,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
    text: str,
    font_pt: float,
    *,
    bold: bool = False,
):
    shp = slide.shapes.add_textbox(Pt(x_pt), Pt(y_pt), Pt(w_pt), Pt(h_pt))
    tf = shp.text_frame
    tf.text = text
    run = tf.paragraphs[0].runs[0]
    run.font.size = Pt(font_pt)
    run.font.bold = bold
    return shp


def _make_crisp_badge_png(width: int = 96, height: int = 40, seed_rgb: tuple[int, int, int] = (20, 90, 180)) -> bytes:
    """Synthesize a crisp high-gradient cutout badge PNG (`grad_vis >> 2.2`)."""
    arr = np.zeros((height, width, 4), dtype=np.uint8)
    arr[4 : height - 4, 4 : width - 4] = [seed_rgb[0], seed_rgb[1], seed_rgb[2], 255]
    # Add sharp internal emblem stripes so visible gradient is high
    for x in range(10, width - 10, 8):
        arr[8 : height - 8, x : min(x + 3, width - 8)] = [250, 250, 255, 255]
    for y in range(10, height - 10, 8):
        arr[y : min(y + 2, height - 8), 8 : width - 8] = [255, 210, 60, 255]
    buf = io.BytesIO()
    Image.fromarray(arr).save(buf, format="PNG")
    return buf.getvalue()


def _make_soft_alpha_flare_png(width: int = 96, height: int = 40) -> bytes:
    """Synthesize a decorative transparent light glow (`alpha_frac >= 0.92, grad_vis < 1.2`)."""
    arr = np.zeros((height, width, 4), dtype=np.uint8)
    arr[:, :, :3] = 200
    arr[:, :, 3] = 20  # Uniformly < 240 alpha, zero RGB gradient
    buf = io.BytesIO()
    Image.fromarray(arr).save(buf, format="PNG")
    return buf.getvalue()


def _make_text_sp_xml(
    shape_id: int,
    name: str,
    text: str,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
    font_pt: float = 14.0,
) -> ET._Element:
    sp = ET.Element(f"{{{P_NS}}}sp")
    nv = ET.SubElement(sp, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(shape_id), name=name)
    ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    sp_pr = ET.SubElement(sp, f"{{{P_NS}}}spPr")
    xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(x_pt * EMU_PER_PT)), y=str(int(y_pt * EMU_PER_PT)))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(w_pt * EMU_PER_PT)), cy=str(int(h_pt * EMU_PER_PT)))
    ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", prst="rect")
    tx = ET.SubElement(sp, f"{{{P_NS}}}txBody")
    ET.SubElement(tx, f"{{{A_NS}}}bodyPr")
    ET.SubElement(tx, f"{{{A_NS}}}lstStyle")
    p = ET.SubElement(tx, f"{{{A_NS}}}p")
    r = ET.SubElement(p, f"{{{A_NS}}}r")
    ET.SubElement(r, f"{{{A_NS}}}rPr", sz=str(int(round(font_pt * 100))))
    t = ET.SubElement(r, f"{{{A_NS}}}t")
    t.text = text
    return sp


def _make_pic_xml(
    shape_id: int,
    name: str,
    rid: str,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
) -> ET._Element:
    pic = ET.Element(f"{{{P_NS}}}pic")
    nv = ET.SubElement(pic, f"{{{P_NS}}}nvPicPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(shape_id), name=name)
    ET.SubElement(nv, f"{{{P_NS}}}cNvPicPr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    bf = ET.SubElement(pic, f"{{{P_NS}}}blipFill")
    ET.SubElement(bf, f"{{{A_NS}}}blip", {f"{{{R_NS}}}embed": rid})
    st = ET.SubElement(bf, f"{{{A_NS}}}stretch")
    ET.SubElement(st, f"{{{A_NS}}}fillRect")
    sp_pr = ET.SubElement(pic, f"{{{P_NS}}}spPr")
    xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(x_pt * EMU_PER_PT)), y=str(int(y_pt * EMU_PER_PT)))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(w_pt * EMU_PER_PT)), cy=str(int(h_pt * EMU_PER_PT)))
    ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", prst="rect")
    return pic


def _make_grp_with_pic_and_text_xml(
    shape_id: int,
    grp_name: str,
    rid: str,
    text: str,
    font_pt: float,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
) -> ET._Element:
    grp = ET.Element(f"{{{P_NS}}}grpSp")
    nv_grp = ET.SubElement(grp, f"{{{P_NS}}}nvGrpSpPr")
    ET.SubElement(nv_grp, f"{{{P_NS}}}cNvPr", id=str(shape_id), name=grp_name)
    ET.SubElement(nv_grp, f"{{{P_NS}}}cNvGrpSpPr")
    ET.SubElement(nv_grp, f"{{{P_NS}}}nvPr")
    grp_pr = ET.SubElement(grp, f"{{{P_NS}}}grpSpPr")
    xf = ET.SubElement(grp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(x_pt * EMU_PER_PT)), y=str(int(y_pt * EMU_PER_PT)))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(w_pt * EMU_PER_PT)), cy=str(int(h_pt * EMU_PER_PT)))
    ET.SubElement(xf, f"{{{A_NS}}}chOff", x="0", y="0")
    ET.SubElement(xf, f"{{{A_NS}}}chExt", cx=str(int(w_pt * EMU_PER_PT)), cy=str(int(h_pt * EMU_PER_PT)))

    grp.append(_make_pic_xml(shape_id + 1, f"{grp_name}_pic", rid, 0.0, 0.0, min(42.0, w_pt * 0.35), h_pt))
    if text:
        grp.append(_make_text_sp_xml(shape_id + 2, f"{grp_name}_txt", text, 44.0, 2.0, max(30.0, w_pt - 44.0), h_pt - 4.0, font_pt=font_pt))
    return grp


def _ensure_png_default_ct(ct_root: ET._Element) -> None:
    for df in ct_root.findall(f"{{{CT_NS}}}Default"):
        if (df.get("Extension") or "").lower() == "png":
            return
    ct_root.insert(0, ET.Element(f"{{{CT_NS}}}Default", Extension="png", ContentType="image/png"))


def _add_image_rel(rels_root: ET._Element, rid: str, target: str) -> None:
    ET.SubElement(
        rels_root,
        f"{{{REL_NS}}}Relationship",
        Id=rid,
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target=target,
    )


def test_bug1_vertical_toc_ordinals_never_merged_into_merged_title(tmp_path: Path) -> None:
    """Bug 1: Vertical TOC ordinals 一/二/三/四(/五), 01/02/03/04, ①..④, A..D, Ⅰ..Ⅳ are NOT merged into merged_title."""
    assert is_ordinal_enumeration_sequence(["一", "二", "三", "四"]) is True
    assert is_ordinal_enumeration_sequence(["一", "二", "三", "四", "五"]) is True
    assert is_ordinal_enumeration_sequence(["01", "02", "03", "04"]) is True
    assert is_ordinal_enumeration_sequence(["1", "2", "3", "4"]) is True
    assert is_ordinal_enumeration_sequence(["①", "②", "③", "④"]) is True
    assert is_ordinal_enumeration_sequence(["A", "B", "C", "D"]) is True
    assert is_ordinal_enumeration_sequence(["Ⅰ", "Ⅱ", "Ⅲ", "Ⅳ"]) is True
    assert is_ordinal_enumeration_sequence(["(一)", "(二)", "(三)", "(四)"]) is True

    # Non-ordinals and short English words must not false-match
    assert is_ordinal_enumeration_sequence(["火", "眼", "金", "睛"]) is False
    assert is_ordinal_enumeration_sequence(["芯", "片", "实", "测"]) is False
    assert is_ordinal_enumeration_sequence(["H", "I"]) is False
    assert is_ordinal_enumeration_sequence(["N", "O"]) is False

    # Test end-to-end TOC slide with vertical Chinese ordinals 一/二/三/四/五 alongside 5 list rows
    prs = _new_widescreen_prs()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    _add_box(s1, 60.0, 150.0, 520.0, 70.0, "重点研发项目申报答辩", 42.0, bold=True)

    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    _add_box(s2, 66.0, 66.0, 108.0, 56.0, "目录", 40.0, bold=True)
    zh_ords = ["一", "二", "三", "四", "五"]
    row_titles = ["项目背景与研究内容", "目标设置与技术路线", "任务分解与进度安排", "研发团队与工作基础", "预期成果与风险分析"]
    for idx, (ord_ch, title_txt) in enumerate(zip(zh_ords, row_titles)):
        y_row = 75.0 + idx * 76.5
        _add_box(s2, 256.0, y_row, 37.0, 44.0, ord_ch, 30.0, bold=True)
        _add_box(s2, 308.0, y_row + 1.5, 378.0, 46.0, title_txt, 28.0, bold=True)

    # Slide 3: TOC/list with 01/02/03/04 vertical column
    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    _add_box(s3, 66.0, 66.0, 108.0, 56.0, "目录", 40.0, bold=True)
    for idx, num_tok in enumerate(["01", "02", "03", "04"]):
        y_row = 100.0 + idx * 72.0
        _add_box(s3, 240.0, y_row, 48.0, 38.0, num_tok, 24.0, bold=True)
        _add_box(s3, 305.0, y_row + 2.0, 340.0, 36.0, f"章节专题模块{idx + 1}", 20.0, bold=True)

    pptx_p = tmp_path / "toc_ordinals.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    sl2 = contract["slides"][1]
    assert all(cl["cluster_kind"] != "merged_title" for cl in sl2["char_clusters"])
    assert len(sl2["char_clusters"]) == 1
    assert sl2["char_clusters"][0]["cluster_kind"] == "fixed_structural"
    assert sl2["char_clusters"][0]["combined_text"] == "一二三四五"

    sl3 = contract["slides"][2]
    assert all(cl["cluster_kind"] != "merged_title" for cl in sl3["char_clusters"])

    # Also test Latin A/B/C/D and Roman Ⅰ/Ⅱ/Ⅲ/Ⅳ vertical stacks directly
    for seq_tokens in (["一", "二", "三", "四"], ["A", "B", "C", "D"], ["Ⅰ", "Ⅱ", "Ⅲ", "Ⅳ"]):
        slots_seq = []
        for idx, tok in enumerate(seq_tokens):
            y_r = 110.0 + idx * 62.0
            slots_seq.append({"slot_id": f"s02_t{idx*2:02d}", "box_pt": [180.0, y_r, 38.0, 40.0], "max_pt": 26.0, "text": tok})
            slots_seq.append({"slot_id": f"s02_t{idx*2+1:02d}", "box_pt": [235.0, y_r, 280.0, 40.0], "max_pt": 20.0, "text": f"条目内容{idx+1}"})
        cls_seq = detect_char_clusters(slots_seq, slide_idx=2, total_slides=5, target_scene="toc")
        assert all(c["cluster_kind"] != "merged_title" for c in cls_seq)
        assert len(cls_seq) == 1 and cls_seq[0]["cluster_kind"] == "fixed_structural"

    # Verify spec_template keeps every list row and ordinal badge intact
    spec_tpl = build_spec_template(contract)
    s2_slots = spec_tpl["slides"]["2"]["slots"]
    sid_by_txt = {s["text"]: s["slot_id"] for s in sl2["slots"]}
    for ord_ch in zh_ords:
        assert s2_slots[sid_by_txt[ord_ch]] == ord_ch
    for title_txt in row_titles:
        assert sid_by_txt[title_txt] in s2_slots


def test_bug2_staggered_4char_cover_calligraphy_merges_left_to_right() -> None:
    """Bug 2: Staggered cover calligraphy y=[98, 124, 98, 120], pt=[156, 112, 156, 118] merges into ONE [火, 眼, 金, 睛] cluster."""
    # Feed slots in scrambled row-banded order ([火, 金, 眼, 睛]) to verify strict x_center sorting
    raw_glyphs = [
        ("s01_t00", "火", [70.0, 98.0, 148.0, 156.0], 156.0),
        ("s01_t01", "金", [294.0, 98.0, 148.0, 156.0], 156.0),
        ("s01_t02", "眼", [192.0, 124.0, 114.0, 114.0], 112.0),
        ("s01_t03", "睛", [418.0, 120.0, 118.0, 118.0], 118.0),
    ]
    slots = [
        {"slot_id": sid, "box_pt": bx, "max_pt": pt, "text": ch}
        for sid, ch, bx, pt in raw_glyphs
    ]
    slots.append({"slot_id": "s01_t04", "box_pt": [72.0, 286.0, 420.0, 36.0], "max_pt": 20.0, "text": "企业级多模态云边协同智能平台"})

    clusters = detect_char_clusters(slots, slide_idx=1, total_slides=7, target_scene="cover")
    assert len(clusters) == 1
    cl = clusters[0]
    assert cl["cluster_kind"] == "merged_title"
    assert cl["orientation"] == "horizontal"
    assert cl["combined_text"] == "火眼金睛"
    assert cl["member_slot_ids"] == ["s01_t00", "s01_t02", "s01_t01", "s01_t03"]
    assert cl["lead_slot_id"] == "s01_t00"

    # Also test wide font ratio up to 1.625x (156pt vs 96pt) with overlapping padded brush frames
    wide_ratio_slots = [
        {"slot_id": "s01_t00", "box_pt": [60.0, 98.0, 170.0, 158.0], "max_pt": 156.0, "text": "火"},
        {"slot_id": "s01_t01", "box_pt": [182.0, 134.0, 102.0, 98.0], "max_pt": 96.0, "text": "眼"},
        {"slot_id": "s01_t02", "box_pt": [250.0, 98.0, 170.0, 158.0], "max_pt": 156.0, "text": "金"},
        {"slot_id": "s01_t03", "box_pt": [376.0, 130.0, 108.0, 104.0], "max_pt": 102.0, "text": "睛"},
    ]
    cl_wide = detect_char_clusters(wide_ratio_slots, slide_idx=1, total_slides=7, target_scene="cover")
    assert len(cl_wide) == 1
    assert cl_wide[0]["combined_text"] == "火眼金睛"

    # Distribute 4-char title "云策智控" onto scrambled slot IDs in strict left-to-right visual order
    sp_boxes = {s["slot_id"]: tuple(s["box_pt"]) for s in slots}
    plan_4 = resolve_cluster_rewrite_plan(clusters, {"s01_t00": "云策智控"}, set(), sp_boxes)
    assert plan_4["slot_overrides"] == {
        "s01_t00": "云",
        "s01_t02": "策",
        "s01_t01": "智",
        "s01_t03": "控",
    }


def test_bug3_2x2_seal_grid_z_order_with_y_jitter() -> None:
    """Bug 3: 2x2 4-char seal grid (TL=芯, TR=片, BL=实, BR=测 with +-5pt y jitter) merges as 芯片实测 (never 测片实芯)."""
    # Scrambled input order [测, 片, 实, 芯] AND TR.y is 5pt higher than TL.y
    slots = [
        {"slot_id": "s04_t00", "box_pt": [154.0, 245.0, 50.0, 52.0], "max_pt": 38.0, "text": "测"},  # BR (+5pt y)
        {"slot_id": "s04_t01", "box_pt": [158.0, 180.0, 50.0, 52.0], "max_pt": 38.0, "text": "片"},  # TR (-5pt y)
        {"slot_id": "s04_t02", "box_pt": [103.0, 240.0, 50.0, 52.0], "max_pt": 38.0, "text": "实"},  # BL
        {"slot_id": "s04_t03", "box_pt": [100.0, 185.0, 50.0, 52.0], "max_pt": 38.0, "text": "芯"},  # TL
        {"slot_id": "s04_t04", "box_pt": [250.0, 192.0, 380.0, 96.0], "max_pt": 14.0, "text": "3.2T 硅光共封装模块在极端热循环下保持零误码传输。"},
    ]

    clusters = detect_char_clusters(slots, slide_idx=4, total_slides=7)
    assert len(clusters) == 1
    cl = clusters[0]
    assert cl["cluster_kind"] == "merged_title"
    assert cl["orientation"] == "grid_2x2"
    assert cl["combined_text"] == "芯片实测"
    assert cl["member_slot_ids"] == ["s04_t03", "s04_t01", "s04_t02", "s04_t00"]
    assert cl["lead_slot_id"] == "s04_t03"

    # 1. Exact 4-char rewrite distributes in Z-order: TL=硅, TR=光, BL=互, BR=连
    sp_boxes = {s["slot_id"]: tuple(s["box_pt"]) for s in slots}
    plan_dist = resolve_cluster_rewrite_plan(clusters, {"s04_t03": "硅光互连"}, set(), sp_boxes)
    assert plan_dist["cluster_actions"][0]["action"] == "distribute"
    assert plan_dist["slot_overrides"] == {
        "s04_t03": "硅",
        "s04_t01": "光",
        "s04_t02": "互",
        "s04_t00": "连",
    }

    # 2. 6-char rewrite merges into 2 balanced lines inside the seal box and removes the 3 follower boxes
    plan_merge = resolve_cluster_rewrite_plan(clusters, {"s04_t03": "硅光互连实测"}, set(), sp_boxes)
    assert plan_merge["cluster_actions"][0]["action"] == "merge"
    assert plan_merge["auto_remove_slot_ids"] == {"s04_t01", "s04_t02", "s04_t00"}
    ov = plan_merge["slot_overrides"]["s04_t03"]
    assert ov["t"] == "硅光互\n连实测"
    assert ov["wrap"] is True


def test_bug4_and_bug5_corner_logos_raster_emblems_and_rfc2606_emails(tmp_path: Path) -> None:
    """Bugs 4 & 5: Remove text/raster corner logos across slides/masters, preserve user_emblem_main & headings, exempt .example emails."""
    brief = {
        "topic": "下一代光互连架构",
        "subtitle": "系统验证汇报",
        "presenter": "研发团队",
        "institution": "光电子系统课题组",
        "mode": "scientific",
        "palette": "nsfc_navy",
        "chapters": ["背景挑战", "实验结果"],
        "slides": [
            {"archetype": "cover", "title": "下一代光互连架构", "subtitle": "系统验证汇报", "kicker": "2026 技术评审"},
            {
                "archetype": "three_cards",
                "chapter_index": 1,
                "kicker": "OVERVIEW",
                "title": "关键技术指标分析",
                "units": [
                    {"metric": "3.2T", "title": "交换容量", "body": "高密度共封装集成"},
                    {"metric": "1.9pJ", "title": "能效水平", "body": "全链路超低功耗"},
                    {"metric": "99.9%", "title": "良率表现", "body": "晶圆级自动化耦合"},
                ],
            },
            {"archetype": "cover", "title": "感谢各位专家指导", "subtitle": "联系邮箱：bp@heliovault.example", "kicker": "Q & A"},
        ],
    }
    base_pptx = tmp_path / "base3.pptx"
    raw_bytes, _ = build_deck(brief, out_path=base_pptx, use_templates=False)

    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
        zmap = {info.filename: zf.read(info.filename) for info in zf.infolist() if not info.is_dir()}

    ct_root = ET.fromstring(zmap["[Content_Types].xml"])
    _ensure_png_default_ct(ct_root)
    zmap["[Content_Types].xml"] = ET.tostring(ct_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    # Inject media blobs:
    # 1. Master crest PNG (e.g. Peking University crest on slideMaster1)
    zmap["ppt/media/donor_master_crest.png"] = _make_crisp_badge_png(64, 64, (150, 20, 30))
    # 2. Repeated top-left raster logo across slide1 & slide2 under DIFFERENT filenames with identical bytes
    repeated_logo_bytes = _make_crisp_badge_png(120, 40, (20, 85, 165))
    zmap["ppt/media/donor_corner_a.png"] = repeated_logo_bytes
    zmap["ppt/media/donor_corner_b_dup.png"] = repeated_logo_bytes
    # 3. Single-occurrence opaque/cutout badge on closing slide3 top-right
    zmap["ppt/media/closing_vendor_badge.png"] = _make_crisp_badge_png(110, 38, (15, 120, 90))
    # 4. Engine-owned user_emblem_main.png (MUST BE PRESERVED)
    zmap["ppt/media/user_emblem_main.png"] = _make_crisp_badge_png(100, 36, (40, 60, 140))
    # 5. Soft decorative alpha flare & backing icon for real slide heading group (MUST BE PRESERVED)
    zmap["ppt/media/soft_corner_flare.png"] = _make_soft_alpha_flare_png(120, 40)
    zmap["ppt/media/heading_icon.png"] = _make_crisp_badge_png(36, 36, (30, 100, 200))

    # Attach master crest + master placeholder "LOGO 您的单位标志"
    sm_root = ET.fromstring(zmap["ppt/slideMasters/slideMaster1.xml"])
    sm_rels = ET.fromstring(zmap["ppt/slideMasters/_rels/slideMaster1.xml.rels"])
    _add_image_rel(sm_rels, "rId81", "../media/donor_master_crest.png")
    sm_tree = sm_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sm_tree is not None
    sm_tree.append(_make_pic_xml(8101, "PKU_Crest", "rId81", 28.0, 14.0, 48.0, 48.0))
    sm_tree.append(_make_text_sp_xml(8102, "MasterLogoPh", "LOGO 您的单位标志", 760.0, 18.0, 160.0, 34.0))
    zmap["ppt/slideMasters/slideMaster1.xml"] = ET.tostring(sm_root, encoding="UTF-8", xml_declaration=True, standalone=True)
    zmap["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = ET.tostring(sm_rels, encoding="UTF-8", xml_declaration=True, standalone=True)

    # Slide 1 (Cover): repeated top-left raster logo + top-right "LOGO 您的单位标志" + preserved user_emblem_main.png
    s1_root = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    s1_rels = ET.fromstring(zmap["ppt/slides/_rels/slide1.xml.rels"])
    _add_image_rel(s1_rels, "rId91", "../media/donor_corner_a.png")
    _add_image_rel(s1_rels, "rId92", "../media/user_emblem_main.png")
    s1_tree = s1_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s1_tree is not None
    s1_tree.append(_make_pic_xml(9101, "DonorLeftLogo1", "rId91", 32.0, 16.0, 138.0, 42.0))
    s1_tree.append(_make_text_sp_xml(9102, "CoverLogoPlaceholder", "LOGO 您的单位标志", 745.0, 22.0, 165.0, 36.0))
    s1_tree.append(_make_pic_xml(9103, "UserEmblemStamp", "rId92", 812.0, 14.0, 112.0, 38.0))
    zmap["ppt/slides/slide1.xml"] = ET.tostring(s1_root, encoding="UTF-8", xml_declaration=True, standalone=True)
    zmap["ppt/slides/_rels/slide1.xml.rels"] = ET.tostring(s1_rels, encoding="UTF-8", xml_declaration=True, standalone=True)

    # Slide 2 (Content): repeated top-left raster logo inside grpSp + preserved heading grpSp (pt=24) + preserved soft flare + RFC-2606 emails
    s2_root = ET.fromstring(zmap["ppt/slides/slide2.xml"])
    s2_rels = ET.fromstring(zmap["ppt/slides/_rels/slide2.xml.rels"])
    _add_image_rel(s2_rels, "rId93", "../media/donor_corner_b_dup.png")
    _add_image_rel(s2_rels, "rId94", "../media/heading_icon.png")
    _add_image_rel(s2_rels, "rId95", "../media/soft_corner_flare.png")
    s2_tree = s2_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s2_tree is not None
    # Top-right grpSp with repeated logo pic + institution brand text (< 20pt) -> MUST BE REMOVED
    s2_tree.append(_make_grp_with_pic_and_text_xml(9201, "DonorRightBrandGrp", "rId93", "桥平科技", 13.0, 770.0, 14.0, 150.0, 42.0))
    # Top-left grpSp with icon pic + real slide title text (24pt >= 20pt, non-logo heading) -> MUST BE PRESERVED
    s2_tree.append(_make_grp_with_pic_and_text_xml(9210, "RealSlideHeadingGrp", "rId94", "核心芯片架构总览", 24.0, 36.0, 16.0, 188.0, 44.0))
    # Top-left numbered section badge -> MUST BE PRESERVED
    s2_tree.append(_make_text_sp_xml(9220, "SecNumBadge", "01", 36.0, 12.0, 36.0, 32.0, font_pt=18.0))
    # Soft alpha decorative flare -> MUST BE PRESERVED
    s2_tree.append(_make_pic_xml(9230, "SoftCornerGlow", "rId95", 790.0, 8.0, 130.0, 42.0))
    # RFC-2606 / placeholder emails -> MUST NOT trigger privacy_issues
    s2_tree.append(
        _make_text_sp_xml(
            9240,
            "DummyEmailsBox",
            "技术支持: bp@heliovault.example | ops@example.com | qa@example.org | dev@example.net | demo@test.com | info@yourdomain.com",
            60.0,
            490.0,
            820.0,
            26.0,
            font_pt=11.0,
        )
    )
    zmap["ppt/slides/slide2.xml"] = ET.tostring(s2_root, encoding="UTF-8", xml_declaration=True, standalone=True)
    zmap["ppt/slides/_rels/slide2.xml.rels"] = ET.tostring(s2_rels, encoding="UTF-8", xml_declaration=True, standalone=True)

    # Slide 3 (Closing): single-occurrence opaque/cutout corner badge -> MUST BE REMOVED
    s3_root = ET.fromstring(zmap["ppt/slides/slide3.xml"])
    s3_rels = ET.fromstring(zmap["ppt/slides/_rels/slide3.xml.rels"])
    _add_image_rel(s3_rels, "rId96", "../media/closing_vendor_badge.png")
    s3_tree = s3_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s3_tree is not None
    s3_tree.append(_make_pic_xml(9301, "ClosingCornerIcon", "rId96", 796.0, 16.0, 128.0, 42.0))
    zmap["ppt/slides/slide3.xml"] = ET.tostring(s3_root, encoding="UTF-8", xml_declaration=True, standalone=True)
    zmap["ppt/slides/_rels/slide3.xml.rels"] = ET.tostring(s3_rels, encoding="UTF-8", xml_declaration=True, standalone=True)

    dirty_pptx = tmp_path / "dirty_logos.pptx"
    with zipfile.ZipFile(str(dirty_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, blob in sorted(zmap.items()):
            zout.writestr(name, blob)

    clean_pptx = tmp_path / "clean_logos.pptx"
    stats = sanitize_pptx_file(dirty_pptx, clean_pptx, title="Clean Verified Deck", scrub_slide_pii=True)
    # 6 corner logos removed: 2 on master (PKU_Crest + MasterLogoPh), 2 on slide1, 1 on slide2 (DonorRightBrandGrp), 1 on slide3
    assert stats["corner_logos_removed"] == 6, stats

    post_audit = audit_pptx_privacy(clean_pptx)
    assert post_audit["privacy_issues"] == 0, post_audit
    assert Package(clean_pptx.read_bytes()).validate() == []

    with zipfile.ZipFile(str(clean_pptx), "r") as zc:
        names = set(zc.namelist())
        # Donor corner logo media files are unreferenced and GC-removed
        assert "ppt/media/donor_master_crest.png" not in names
        assert "ppt/media/donor_corner_a.png" not in names
        assert "ppt/media/donor_corner_b_dup.png" not in names
        assert "ppt/media/closing_vendor_badge.png" not in names

        # Engine-owned emblem, real heading icon, and soft corner flare are preserved
        assert "ppt/media/user_emblem_main.png" in names
        assert "ppt/media/heading_icon.png" in names
        assert "ppt/media/soft_corner_flare.png" in names

        sm_xml = zc.read("ppt/slideMasters/slideMaster1.xml").decode("utf-8")
        s1_xml = zc.read("ppt/slides/slide1.xml").decode("utf-8")
        s2_xml = zc.read("ppt/slides/slide2.xml").decode("utf-8")
        assert "您的单位标志" not in sm_xml
        assert "您的单位标志" not in s1_xml
        assert "桥平科技" not in s2_xml
        assert "UserEmblemStamp" in s1_xml
        assert "核心芯片架构总览" in s2_xml
        assert "SecNumBadge" in s2_xml
        # RFC-2606 dummy emails remain intact and unredacted
        assert "bp@heliovault.example" in s2_xml
        assert "qa@example.org" in s2_xml
        assert "info@yourdomain.com" in s2_xml


def test_strictly_owned_files_contain_zero_middle_dots() -> None:
    """Verify zero forbidden middle-dot characters in char_clusters.py, sanitizer.py, and this test file."""
    repo_root = Path(__file__).resolve().parents[1]
    owned = [
        repo_root / "src" / "openppt" / "rewriter" / "char_clusters.py",
        repo_root / "src" / "openppt" / "privacy" / "sanitizer.py",
        Path(__file__).resolve(),
    ]
    forbidden = (chr(0xB7), chr(0x30FB))
    for fp in owned:
        raw = fp.read_text(encoding="utf-8")
        for ch in forbidden:
            assert ch not in raw, f"Forbidden middle dot {hex(ord(ch))} found in {fp}"

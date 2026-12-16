"""Tests for semantic slot contract extraction and automatic rewrite spec validation/autofix."""
from __future__ import annotations

import copy
import io
from pathlib import Path
import zipfile

from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

from openppt.ooxml.package import A_NS, P_NS, Package, R_NS, REL_NS
from openppt.assembler import auto_build_harmonize_spec, harmonize_assembled_shell
from openppt.rewriter.faithful_rewriter import audit_faithful_pptx, rewrite_deck_in_place
from openppt.rewriter.slot_contract import extract_slot_contract
from openppt.rewriter.spec_validator import validate_and_autofix_rewrite_spec


def _save_png(path_or_bytes_io: io.BytesIO, size: tuple[int, int], rgba: tuple[int, int, int, int]) -> bytes:
    buf = io.BytesIO()
    Image.new("RGBA", size, rgba).save(buf, format="PNG")
    return buf.getvalue()


def _make_semi_transparent_overlay_png(size: tuple[int, int] = (120, 120)) -> bytes:
    """Create a PNG with ~50% opaque area (`alpha_frac` ~ 0.50 < 0.96) to trigger lighting_overlay."""
    im = Image.new("RGBA", size, (0, 0, 0, 0))
    solid = Image.new("RGBA", (size[0], size[1] // 2), (255, 60, 60, 255))
    im.paste(solid, (0, 0))
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return buf.getvalue()


def _build_semantic_test_pptx(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(5.625)
    blank = prs.slide_layouts[6]

    # Slide 1: Cover with 3-char gradient hero, defRPr gradFill, chrome KV pairs, dark card, pics
    s1 = prs.slides.add_slide(blank)

    bg_img = tmp_path / "bg.png"
    bg_img.write_bytes(_save_png(io.BytesIO(), (640, 360), (6, 18, 41, 255)))
    s1.shapes.add_picture(str(bg_img), Inches(0), Inches(0), Inches(10.0), Inches(5.625))

    overlay_img = tmp_path / "donor_mascot.png"
    overlay_img.write_bytes(_make_semi_transparent_overlay_png((160, 160)))
    s1.shapes.add_picture(str(overlay_img), Inches(7.5), Inches(0.4), Inches(1.8), Inches(1.8))

    glow_img = tmp_path / "soft_glow.png"
    glow_img.write_bytes(_save_png(io.BytesIO(), (160, 160), (0, 212, 255, 90)))
    s1.shapes.add_picture(str(glow_img), Inches(0.2), Inches(3.2), Inches(1.8), Inches(1.8))

    content_img = tmp_path / "content_photo.png"
    content_img.write_bytes(_save_png(io.BytesIO(), (400, 300), (20, 120, 180, 255)))
    s1.shapes.add_picture(str(content_img), Inches(6.2), Inches(2.5), Inches(2.6), Inches(1.95))

    for i, (ch, sz) in enumerate([("藻", 166), ("必", 96), ("净", 115)]):
        tb = s1.shapes.add_textbox(Inches(1.2 + i * 1.4), Inches(0.8), Inches(0.95), Inches(1.15))
        p = tb.text_frame.paragraphs[0]
        r = p.add_run()
        r.text = ch
        r.font.name = "演示流云楷"
        r.font.size = Pt(sz)

    # Headline with defRPr gradFill (added via XML post-pass)
    sub_tb = s1.shapes.add_textbox(Inches(1.2), Inches(2.2), Inches(4.5), Inches(0.55))
    sub_p = sub_tb.text_frame.paragraphs[0]
    sub_r = sub_p.add_run()
    sub_r.text = "智能水生态治理云平台"
    sub_r.font.size = Pt(18)

    # Compact cover KV pairs (label <= 2.4in, adjacent on X within 1.2in)
    for row_i, lbl in enumerate(["赛 道", "组 别"]):
        y_in = 3.2 + row_i * 0.48
        lbl_sp = s1.shapes.add_shape(5, Inches(2.5), Inches(y_in), Inches(1.3), Inches(0.32))  # roundRect
        lbl_sp.text_frame.paragraphs[0].text = lbl
        lbl_sp.text_frame.paragraphs[0].runs[0].font.size = Pt(12)

        val_tb = s1.shapes.add_textbox(Inches(3.95), Inches(y_in), Inches(2.0), Inches(0.34))
        val_tb.text_frame.paragraphs[0].text = "xxx"
        val_tb.text_frame.paragraphs[0].runs[0].font.size = Pt(13)

    # Slide 2: TOC with numbered section cards + decorative bar chart [1, 2, 3, 4]
    s2 = prs.slides.add_slide(blank)
    t2 = s2.shapes.add_textbox(Inches(0.6), Inches(0.3), Inches(3.2), Inches(0.5))
    t2.text_frame.paragraphs[0].text = "核心目录"
    t2.text_frame.paragraphs[0].runs[0].font.size = Pt(22)
    for ci, code in enumerate(["01", "02", "03", "04"]):
        c_tb = s2.shapes.add_textbox(Inches(0.6 + ci * 1.4), Inches(1.2), Inches(0.8), Inches(0.4))
        c_tb.text_frame.paragraphs[0].text = code
        c_tb.text_frame.paragraphs[0].runs[0].font.size = Pt(14)

    toc_cd = CategoryChartData()
    toc_cd.categories = ["背景", "技术", "市场", "展望"]
    toc_cd.add_series("索引", (1, 2, 3, 4))
    s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(5.0), Inches(1.2), Inches(3.8), Inches(2.6), toc_cd)

    # Slide 3: Content slide with real chart, compact ornament chart, and sequential counter chart
    s3 = prs.slides.add_slide(blank)
    h3 = s3.shapes.add_textbox(Inches(0.6), Inches(0.3), Inches(4.5), Inches(0.5))
    h3.text_frame.paragraphs[0].text = "市场规模与指标分析"
    h3.text_frame.paragraphs[0].runs[0].font.size = Pt(22)

    real_cd = CategoryChartData()
    real_cd.categories = ["2024", "2025E", "2026E"]
    real_cd.add_series("接入量", (18, 65, 142))
    s3.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.1), Inches(4.2), Inches(2.8), real_cd)

    mini_cd = CategoryChartData()
    mini_cd.categories = ["A", "B"]
    mini_cd.add_series("Mini", (40, 60))
    s3.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(5.2), Inches(1.1), Inches(1.4), Inches(1.2), mini_cd)

    seq_cd = CategoryChartData()
    seq_cd.categories = ["1", "2", "3", "4"]
    seq_cd.add_series("Seq", (1, 2, 3, 4))
    s3.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(6.9), Inches(1.1), Inches(2.6), Inches(2.2), seq_cd)

    # Solid dark card + child textbox inside it on Slide 3
    card_bg = s3.shapes.add_shape(1, Inches(0.6), Inches(4.1), Inches(4.2), Inches(1.1))
    card_bg.text_frame.text = ""
    card_txt = s3.shapes.add_textbox(Inches(0.8), Inches(4.25), Inches(3.8), Inches(0.8))
    card_txt.text_frame.paragraphs[0].text = "核心增长驱动说明"
    card_txt.text_frame.paragraphs[0].runs[0].font.size = Pt(12)

    # Slide 4: Closing slide with vertical KV pair + closing chart
    s4 = prs.slides.add_slide(blank)
    c4_title = s4.shapes.add_textbox(Inches(2.5), Inches(1.2), Inches(5.0), Inches(1.0))
    c4_title.text_frame.paragraphs[0].text = "感谢各位专家聆听"
    c4_title.text_frame.paragraphs[0].runs[0].font.size = Pt(42)

    v_lbl = s4.shapes.add_textbox(Inches(3.2), Inches(3.0), Inches(1.5), Inches(0.32))
    v_lbl.text_frame.paragraphs[0].text = "汇报人："
    v_lbl.text_frame.paragraphs[0].runs[0].font.size = Pt(12)
    v_val = s4.shapes.add_textbox(Inches(3.2), Inches(3.45), Inches(1.6), Inches(0.32))
    v_val.text_frame.paragraphs[0].text = "张三"
    v_val.text_frame.paragraphs[0].runs[0].font.size = Pt(13)

    raw_p = tmp_path / "raw.pptx"
    prs.save(raw_p)

    # Inject OOXML <a:gradFill> into rPr, defRPr, spPr, plus opaque dark solidFill on Slide 3 card
    with zipfile.ZipFile(raw_p, "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist()}

    s1_root = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    for sp in s1_root.findall(f".//{{{P_NS}}}sp"):
        txt = "".join(t.text or "" for t in sp.findall(f".//{{{A_NS}}}t")).strip()
        if txt in ("藻", "必", "净"):
            for rpr in sp.findall(f".//{{{A_NS}}}rPr"):
                gf = ET.SubElement(rpr, f"{{{A_NS}}}gradFill")
                gs_lst = ET.SubElement(gf, f"{{{A_NS}}}gsLst")
                gs0 = ET.SubElement(gs_lst, f"{{{A_NS}}}gs", pos="0")
                ET.SubElement(gs0, f"{{{A_NS}}}srgbClr", val="FFFFFF")
                gs1 = ET.SubElement(gs_lst, f"{{{A_NS}}}gs", pos="100000")
                ET.SubElement(gs1, f"{{{A_NS}}}srgbClr", val="29F0E5")
        elif txt == "智能水生态治理云平台":
            p0 = sp.find(f".//{{{A_NS}}}p")
            ppr = p0.find(f"{{{A_NS}}}pPr")
            if ppr is None:
                ppr = ET.Element(f"{{{A_NS}}}pPr")
                p0.insert(0, ppr)
            def_rpr = ET.SubElement(ppr, f"{{{A_NS}}}defRPr")
            gf = ET.SubElement(def_rpr, f"{{{A_NS}}}gradFill")
            gs_lst = ET.SubElement(gf, f"{{{A_NS}}}gsLst")
            gs0 = ET.SubElement(gs_lst, f"{{{A_NS}}}gs", pos="0")
            ET.SubElement(gs0, f"{{{A_NS}}}srgbClr", val="E0F2FE")
        elif txt in ("赛 道", "组 别"):
            sp_pr = sp.find(f"{{{P_NS}}}spPr")
            for ftag in ("solidFill", "noFill", "gradFill"):
                old = sp_pr.find(f"{{{A_NS}}}{ftag}")
                if old is not None:
                    sp_pr.remove(old)
            gf = ET.SubElement(sp_pr, f"{{{A_NS}}}gradFill")
            gs_lst = ET.SubElement(gf, f"{{{A_NS}}}gsLst")
            for pos, hx in (("0", "00B3D6"), ("100000", "0070C0")):
                gs = ET.SubElement(gs_lst, f"{{{A_NS}}}gs", pos=pos)
                ET.SubElement(gs, f"{{{A_NS}}}srgbClr", val=hx)

    zmap["ppt/slides/slide1.xml"] = ET.tostring(s1_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    s3_root = ET.fromstring(zmap["ppt/slides/slide3.xml"])
    for sp in s3_root.findall(f".//{{{P_NS}}}sp"):
        txt = "".join(t.text or "" for t in sp.findall(f".//{{{A_NS}}}t")).strip()
        if not txt:
            sp_pr = sp.find(f"{{{P_NS}}}spPr")
            for ftag in ("solidFill", "noFill", "gradFill"):
                old = sp_pr.find(f"{{{A_NS}}}{ftag}")
                if old is not None:
                    sp_pr.remove(old)
            sf = ET.SubElement(sp_pr, f"{{{A_NS}}}solidFill")
            ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val="061E27")
    zmap["ppt/slides/slide3.xml"] = ET.tostring(s3_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    out_p = tmp_path / "semantic.pptx"
    with zipfile.ZipFile(out_p, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)
    return out_p


def test_slot_contract_grad_fill_preserve_style_char_clusters_kv_pairs_and_overlays(tmp_path: Path) -> None:
    pptx_p = _build_semantic_test_pptx(tmp_path)
    contract = extract_slot_contract(pptx_p)

    assert contract["slide_count"] == 4
    s1, s2, s3, s4 = contract["slides"]

    # 1. Style-preservation hints + has_grad_fill (run, defRPr, spPr)
    s1_by_text = {sl["text"]: sl for sl in s1["slots"]}
    for ch in ("藻", "必", "净"):
        sl = s1_by_text[ch]
        assert sl["has_grad_fill"] is True
        assert sl["preserve_style_recommended"] is True
        assert sl["single_char"] is True
        assert "col" in sl["agent_hint"] and "sz" in sl["agent_hint"]
        assert isinstance(sl["budget_u"], list) and len(sl["budget_u"]) == 2

    def_grad_sl = s1_by_text["智能水生态治理云平台"]
    assert def_grad_sl["has_grad_fill"] is True
    assert def_grad_sl["preserve_style_recommended"] is True

    pill_sl = s1_by_text["赛 道"]
    assert pill_sl["has_grad_fill"] is True
    assert pill_sl["preserve_style_recommended"] is True
    assert pill_sl["fill_hex"] == "0092CB"

    # Non-gradient, small plain textbox should not require style preservation
    plain_val = next(sl for sl in s1["slots"] if sl["text"] == "xxx")
    assert plain_val["has_grad_fill"] is False
    assert plain_val["preserve_style_recommended"] is False
    assert "agent_hint" not in plain_val

    # 2. char_clusters on Slide 1
    assert len(s1["char_clusters"]) == 1
    cc = s1["char_clusters"][0]
    assert cc["exact_char_count"] == 3
    assert cc["orig_text"] == "藻必净"
    assert len(cc["slot_ids"]) == 3
    assert "abbreviation" in cc["agent_hint"]

    # 3. kv_pairs on Cover (horizontal) and Closing (vertical)
    assert len(s1["kv_pairs"]) == 2
    assert [p["orig_label"] for p in s1["kv_pairs"]] == ["赛 道", "组 别"]
    assert all(p["orig_value"] == "xxx" for p in s1["kv_pairs"])
    assert "metadata" in s1["kv_pairs"][0]["agent_hint"]

    assert len(s4["kv_pairs"]) == 1
    assert s4["kv_pairs"][0]["orig_label"] == "汇报人："
    assert s4["kv_pairs"][0]["orig_value"] == "张三"

    # 4. is_decorative / recommended_action on charts[]
    assert len(s2["charts"]) == 1
    assert s2["charts"][0]["is_decorative"] is True
    assert s2["charts"][0]["recommended_action"] == "omit_or_hide"

    assert len(s3["charts"]) == 3
    assert s3["charts"][0]["is_decorative"] is False
    assert "recommended_action" not in s3["charts"][0]
    # Compact ornament chart (1.4 x 1.2 in)
    assert s3["charts"][1]["is_decorative"] is True
    assert s3["charts"][1]["recommended_action"] == "omit_or_hide"
    # Sequential index counter chart [1, 2, 3, 4] with tiny categories
    assert s3["charts"][2]["is_decorative"] is True
    assert s3["charts"][2]["recommended_action"] == "omit_or_hide"

    # Enclosing dark card fill_hex on Slide 3
    s3_card_slot = next(sl for sl in s3["slots"] if sl["text"] == "核心增长驱动说明")
    assert s3_card_slot["fill_hex"] == "061E27"

    # 5. suspect_donor_overlays flags ONLY mid-sized alpha_frac < 0.96 lighting_overlay
    assert len(s1["suspect_donor_overlays"]) == 1
    ov = s1["suspect_donor_overlays"][0]
    assert ov["pic_idx"] == 1
    assert ov["box_in"] == [7.5, 0.4, 1.8, 1.8]
    assert "hide_pics" in ov["hint"]


def _sample_contract_and_bad_spec() -> tuple[dict, dict]:
    contract = {
        "topic": "星枢冷链：医药疫苗全程温控物联网平台",
        "anchor_deck": {"name": "43-藻必净"},
        "detected_donor_brands": ["藻必净"],
        "slide_scenes": [
            {"slide": 1, "target_scene": "cover"},
            {"slide": 2, "target_scene": "toc"},
            {"slide": 3, "target_scene": "pain_points"},
            {"slide": 4, "target_scene": "closing"},
        ],
        "sync_groups": [
            {
                "group_id": "sync_01",
                "sample_text": "在此输入内容在此输入内容",
                "orig_u": 12.0,
                "budget_u": [8.6, 12.7],
                "occurrences": [{"slide": 2, "slot_id": "s02_t00"}, {"slide": 3, "slot_id": "s03_t00"}],
            }
        ],
        "slides": [
            {
                "slide": 1,
                "slots": [
                    {
                        "slot_id": "s01_t00",
                        "shape_idx": 0,
                        "role_hint": "single_char",
                        "single_char": True,
                        "orig_u": 1.0,
                        "budget_u": [1.0, 1.2],
                        "max_pt": 166.0,
                        "has_grad_fill": True,
                        "preserve_style_recommended": True,
                        "text": "藻",
                    },
                    {
                        "slot_id": "s01_t01",
                        "shape_idx": 1,
                        "role_hint": "single_char",
                        "single_char": True,
                        "orig_u": 1.0,
                        "budget_u": [1.0, 1.2],
                        "max_pt": 96.0,
                        "has_grad_fill": True,
                        "preserve_style_recommended": True,
                        "text": "必",
                    },
                    {
                        "slot_id": "s01_t02",
                        "shape_idx": 2,
                        "role_hint": "single_char",
                        "single_char": True,
                        "orig_u": 1.0,
                        "budget_u": [1.0, 1.2],
                        "max_pt": 115.0,
                        "has_grad_fill": True,
                        "preserve_style_recommended": True,
                        "text": "净",
                    },
                    {
                        "slot_id": "s01_t03",
                        "shape_idx": 3,
                        "role_hint": "cover_title",
                        "single_char": False,
                        "orig_u": 10.0,
                        "budget_u": [7.2, 10.6],
                        "max_pt": 28.0,
                        "has_grad_fill": False,
                        "preserve_style_recommended": True,
                        "text": "xxxxxxxxxxxxxxxxxxxx",
                    },
                    {
                        "slot_id": "s01_t04",
                        "shape_idx": 4,
                        "role_hint": "cover_meta",
                        "single_char": False,
                        "orig_u": 5.0,
                        "budget_u": [3.6, 5.3],
                        "max_pt": 14.0,
                        "has_grad_fill": False,
                        "preserve_style_recommended": False,
                        "text": "汇报单位",
                    },
                ],
                "char_clusters": [
                    {
                        "cluster_id": "s01_cc01",
                        "slot_ids": ["s01_t00", "s01_t01", "s01_t02"],
                        "exact_char_count": 3,
                        "orig_text": "藻必净",
                    }
                ],
                "charts": [],
                "replaceable_pics": [
                    {"pic_idx": 0, "role": "backdrop_photo", "has_svg_blip": False},
                    {"pic_idx": 1, "role": "content_photo", "has_svg_blip": False},
                ],
                "suspect_donor_overlays": [],
            },
            {
                "slide": 2,
                "slots": [
                    {
                        "slot_id": "s02_t00",
                        "shape_idx": 0,
                        "role_hint": "card_body",
                        "single_char": False,
                        "orig_u": 12.0,
                        "budget_u": [8.6, 12.7],
                        "max_pt": 12.0,
                        "has_grad_fill": False,
                        "preserve_style_recommended": False,
                        "text": "在此输入内容在此输入内容",
                    },
                    {
                        "slot_id": "s02_t01",
                        "shape_idx": 1,
                        "role_hint": "kpi_value",
                        "single_char": False,
                        "orig_u": 2.0,
                        "budget_u": [1.4, 2.4],
                        "max_pt": 14.0,
                        "has_grad_fill": False,
                        "preserve_style_recommended": False,
                        "fill_hex": "00D4FF",
                        "text": "15%",
                    },
                ],
                "char_clusters": [],
                "charts": [
                    {
                        "chart_idx": 0,
                        "is_decorative": True,
                        "recommended_action": "omit_or_hide",
                    }
                ],
                "replaceable_pics": [],
                "suspect_donor_overlays": [],
            },
            {
                "slide": 3,
                "slots": [
                    {
                        "slot_id": "s03_t00",
                        "shape_idx": 0,
                        "role_hint": "card_body",
                        "single_char": False,
                        "orig_u": 12.0,
                        "budget_u": [8.6, 12.7],
                        "max_pt": 12.0,
                        "has_grad_fill": False,
                        "preserve_style_recommended": False,
                        "text": "在此输入内容在此输入内容",
                    },
                    {
                        "slot_id": "s03_t01",
                        "shape_idx": 1,
                        "role_hint": "card_title",
                        "single_char": False,
                        "orig_u": 6.0,
                        "budget_u": [4.3, 6.4],
                        "max_pt": 14.0,
                        "has_grad_fill": True,
                        "preserve_style_recommended": True,
                        "fill_hex": "00B1D5",
                        "text": "在此输入内容",
                    },
                    {
                        "slot_id": "s03_t02",
                        "shape_idx": 2,
                        "role_hint": "card_body",
                        "single_char": False,
                        "orig_u": 8.0,
                        "budget_u": [5.8, 8.5],
                        "max_pt": 14.0,
                        "has_grad_fill": False,
                        "preserve_style_recommended": False,
                        "fill_hex": "061E27",
                        "text": "痛点详述示例内容",
                    },
                ],
                "char_clusters": [],
                "charts": [],
                "replaceable_pics": [],
                "suspect_donor_overlays": [],
            },
            {
                "slide": 4,
                "slots": [
                    {
                        "slot_id": "s04_t00",
                        "shape_idx": 0,
                        "role_hint": "closing_title",
                        "single_char": False,
                        "orig_u": 6.0,
                        "budget_u": [4.3, 6.4],
                        "max_pt": 60.0,
                        "has_grad_fill": True,
                        "preserve_style_recommended": True,
                        "text": "在此输入标题",
                    }
                ],
                "char_clusters": [],
                "charts": [],
                "replaceable_pics": [],
                "suspect_donor_overlays": [],
            },
        ],
    }

    spec = {
        "title": "星枢冷链温控云平台",
        "mode": "flagship_3d",
        "sync_groups": {
            "sync_01": "全程可视\u00b7秒级告警闭环",
        },
        "slides": {
            "1": {
                "slots": {
                    "s01_t00": {"t": "星", "col": "E9FFFF", "sz": 54.0},
                    "s01_t01": {"t": "枢", "col": "E9FFFF", "sz": 54.0},
                    "s01_t02": {"t": "链", "col": "E9FFFF", "sz": 54.0},
                    "s01_t03": "星枢冷链\u30fb全程温控",
                    "s01_t04": {"t": "医学中心", "col": "061E27", "sz": 88.0},
                },
                "pics": {"1": {"src": "work/dashboard.png", "kind": "ui_screenshot"}},
            },
            "2": {
                "slots": {
                    "s02_t01": {"t": "100%", "col": "E9FFFF"},
                },
                "charts": {
                    "0": {
                        "chart_type": "bar_3d",
                        "title": "路演\u00b7索引",
                        "categories": ["痛点", "技术", "市场", "落地"],
                        "series": [{"name": "序号", "values": [1, 2, 3, 4]}],
                    }
                },
            },
            "3": {
                "slots": {
                    "s03_t01": {"t": "交接环节断点", "col": "061E27"},
                    "s03_t02": {"t": "温控链路断点", "col": "061E27", "sz": 4.0},
                },
            },
            "4": {
                "slots": {
                    "s04_t00": {"t": "星枢冷链云", "col": "E9FFFF"},
                },
            },
        },
    }
    return contract, spec


def test_spec_validator_autofixes_deepseek_pitfalls() -> None:
    contract, spec = _sample_contract_and_bad_spec()
    original_snapshot = copy.deepcopy(spec)

    cleaned, report = validate_and_autofix_rewrite_spec(contract, spec, mode="flagship_3d", autofix=True)

    # Caller input must not be mutated
    assert spec == original_snapshot
    assert report["valid"] is True, report
    assert report["errors"] == []

    fx = report["autofixes"]
    # 1. Middle dots replaced cleanly with " | " across sync_groups, slots, and chart titles
    assert fx["middle_dots_fixed"] == 3
    assert cleaned["sync_groups"]["sync_01"] == "全程可视 | 秒级告警闭环"
    assert cleaned["slides"]["1"]["slots"]["s01_t03"] == "星枢冷链 | 全程温控"

    # 2. Style overrides stripped on preserved/gradient slots and dict simplified when only "t" remains
    assert fx["style_overrides_stripped"] == 5
    assert "col" not in cleaned["slides"]["1"]["slots"]["s01_t00"]
    assert cleaned["slides"]["3"]["slots"]["s03_t01"] == "交接环节断点"
    assert cleaned["slides"]["4"]["slots"]["s04_t00"] == "星枢冷链云"

    # 3. Low-contrast manual "col" stripped against stage ("061229"), bright fill ("00D4FF"), and dark card ("061E27")
    assert fx["low_contrast_col_stripped"] == 3
    assert "col" not in cleaned["slides"]["1"]["slots"]["s01_t04"]
    assert cleaned["slides"]["2"]["slots"]["s02_t01"] == "100%"
    assert "col" not in cleaned["slides"]["3"]["slots"]["s03_t02"]

    # 4. Extreme font sizes clamped cleanly
    assert fx["extreme_sz_clamped"] == 5
    assert cleaned["slides"]["1"]["slots"]["s01_t00"]["sz"] == 112.9
    assert cleaned["slides"]["1"]["slots"]["s01_t01"]["sz"] == 65.3
    assert cleaned["slides"]["1"]["slots"]["s01_t02"]["sz"] == 78.2
    assert cleaned["slides"]["1"]["slots"]["s01_t04"]["sz"] == 17.5
    assert cleaned["slides"]["3"]["slots"]["s03_t02"]["sz"] == 9.5  # max(8.0, 14.0 * 0.68) = 9.52 -> 9.5

    # 5. Decorative TOC chart payload dropped and idx added to hide_charts
    assert fx["decorative_chart_skipped"] == 1
    assert cleaned["slides"]["2"]["charts"] == {}
    assert cleaned["slides"]["2"]["hide_charts"] == [0]

    # 6. extra_forbidden automatically enriched from anchor_deck name "43-藻必净"
    assert "藻必净" in cleaned["extra_forbidden"]


def test_spec_validator_errors_and_warnings() -> None:
    contract, spec = _sample_contract_and_bad_spec()

    # Introduce unmapped slot, omitted content_photo, single_char violation, budget underflow/overflow, and donor leak
    bad_spec = copy.deepcopy(spec)
    bad_spec["slides"]["1"]["slots"]["s01_t00"] = "星枢"  # single_char violation
    bad_spec["slides"]["1"]["slots"]["s01_t03"] = "这是一个远远超出原本字符预算限制的超长封面主标题文案测试内容"
    bad_spec["slides"]["2"]["slots"]["s02_t01"] = "1%"  # budget_underflow (0.9u < 1.4u)
    del bad_spec["slides"]["1"]["slots"]["s01_t04"]  # unmapped_slot
    del bad_spec["slides"]["1"]["pics"]  # omitted_content_photo
    bad_spec["slides"]["3"]["slots"]["s03_t01"] = "藻必净方案"  # donor brand leak

    _, report = validate_and_autofix_rewrite_spec(contract, bad_spec, mode="flagship_3d", autofix=False)
    assert report["valid"] is False
    err_types = {e["type"] for e in report["errors"]}
    assert "single_char_violation" in err_types
    assert "budget_overflow" in err_types
    assert "budget_underflow" in err_types
    assert "unmapped_slot" in err_types
    assert "omitted_content_photo" in err_types
    assert "forbidden_donor_leak" in err_types
    assert "middle_dot" in err_types
    assert "low_contrast_col" in err_types

    # Test concise multi-line warning vs soft overflow + mid-name truncation warning + suspect overlay warning
    warn_contract = copy.deepcopy(contract)
    warn_contract["slides"][2]["suspect_donor_overlays"] = [
        {"pic_idx": 2, "shape_name": "RedArrow", "box_in": [1.0, 1.0, 1.5, 1.5], "hint": "Inspect or hide"}
    ]
    warn_spec = copy.deepcopy(spec)
    warn_spec["slides"]["1"]["slots"]["s01_t00"] = "星"
    warn_spec["slides"]["1"]["slots"]["s01_t01"] = "枢"
    warn_spec["slides"]["1"]["slots"]["s01_t02"] = "冷"  # Prefix clip of "星枢冷链"
    warn_spec["slides"]["1"]["slots"]["s01_t03"] = "星枢冷链温控云平台"  # 9u in [7.2, 10.6]
    warn_spec["slides"]["3"]["slots"]["s03_t02"] = "第一行核心要点\n第二行关键指标"  # 14u (> 8.5*1.15) but concise 2-line

    _, warn_report = validate_and_autofix_rewrite_spec(warn_contract, warn_spec, mode="flagship_3d", autofix=True)
    assert warn_report["valid"] is True, warn_report["errors"]
    warn_types = {w["type"] for w in warn_report["warnings"]}
    assert "char_cluster_midword_truncation" in warn_types
    assert "budget_concise_multiline" in warn_types
    assert "suspect_donor_overlay" in warn_types


def test_spec_validator_list_slides_and_section_num_digits() -> None:
    contract = {
        "anchor_deck": {"name": "01-通用科技"},
        "slides": [
            {
                "slide": 1,
                "slots": [
                    {
                        "slot_id": "s01_t00",
                        "shape_idx": 0,
                        "role_hint": "section_num",
                        "single_char": True,
                        "orig_u": 1.1,
                        "budget_u": [1.0, 1.2],
                        "max_pt": 14.0,
                        "has_grad_fill": False,
                        "preserve_style_recommended": True,
                        "text": "01",
                    },
                    {
                        "slot_id": "s01_t01",
                        "shape_idx": 1,
                        "role_hint": "single_char",
                        "single_char": True,
                        "orig_u": 1.0,
                        "budget_u": [1.0, 1.2],
                        "max_pt": 20.0,
                        "has_grad_fill": False,
                        "preserve_style_recommended": True,
                        "text": "核",
                    },
                    {
                        "slot_id": "s01_t02",
                        "shape_idx": 2,
                        "role_hint": "card_title",
                        "single_char": False,
                        "orig_u": 4.0,
                        "budget_u": [2.9, 4.2],
                        "max_pt": 14.0,
                        "has_grad_fill": False,
                        "preserve_style_recommended": False,
                        "text": "隐藏占位",
                    },
                ],
                "char_clusters": [],
                "charts": [],
                "replaceable_pics": [],
                "suspect_donor_overlays": [],
            }
        ],
    }
    spec_list = {
        "slides": [
            {
                "slide": 1,
                "slots": {
                    "s01_t00": {"t": "01", "sz": 4.0},  # clamped to floor max(8.0, 14.0*0.68)=9.5
                    "s01_t01": "A",  # 1 ASCII char (0.55u) must pass single_char without < lo error
                },
                "hide_slots": ["s01_t02"],
            }
        ]
    }
    cleaned, report = validate_and_autofix_rewrite_spec(contract, spec_list, mode="flagship_3d", autofix=True)
    assert report["valid"] is True, report
    assert isinstance(cleaned["slides"], list)
    assert report["stats"]["covered_slots"] == 3
    assert cleaned["slides"][0]["slots"]["s01_t00"]["sz"] == 9.5


def _inject_layout_nav_and_orphan(pptx_path: Path) -> None:
    """Inject a D022-style 7-tab top nav bar + brand leak + middle dot into active slideLayout1, plus an orphan layout."""
    with zipfile.ZipFile(pptx_path, "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist()}

    # Ensure slide2 & slide3 both reference slideLayout1 (which is blank in default python-pptx? Wait: use slideLayouts[6] -> slideLayout7)
    s2_rels = ET.fromstring(zmap["ppt/slides/_rels/slide2.xml.rels"])
    lay_target = next(
        rel.get("Target", "")
        for rel in s2_rels
        if (rel.get("Type") or "").endswith("/slideLayout")
    )
    active_lay = "ppt/slideLayouts/" + Path(lay_target).name
    lay_root = ET.fromstring(zmap[active_lay])
    sp_tree = lay_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree is not None

    # Dark backdrop + 7 chevron shapes + 7 textboxes (including 太阳莲花) + corner brand + middle dot
    labels = ["项目背景", "太阳莲花", "公司运营", "创业团队", "教育维度", "社会效益", "发展规划"]
    next_id = 500
    for idx, lbl in enumerate(labels):
        x_bg = int(round((-14.7 + idx * 94.4) * 12700))
        x_tx = int(round((8.3 + idx * 94.4) * 12700))
        chev = ET.fromstring(
            f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
            f'<p:nvSpPr><p:cNvPr id="{next_id}" name="箭头: V 形 {idx + 4}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{x_bg}" y="63500"/><a:ext cx="1389380" cy="240030"/></a:xfrm>'
            '<a:prstGeom prst="chevron"><a:avLst/></a:prstGeom>'
            '<a:solidFill><a:srgbClr val="0E4C78"/></a:solidFill></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody>'
            "</p:sp>"
        )
        next_id += 1
        tb = ET.fromstring(
            f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
            f'<p:nvSpPr><p:cNvPr id="{next_id}" name="文本框 {idx + 11}"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{x_tx}" y="66040"/><a:ext cx="1024890" cy="261620"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            '<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:pPr algn="ctr"/>'
            '<a:r><a:rPr lang="zh-CN" sz="1050"><a:solidFill><a:schemeClr val="bg1"/></a:solidFill>'
            '<a:latin typeface="微软雅黑"/><a:ea typeface="微软雅黑"/></a:rPr>'
            f'<a:t>{lbl}</a:t></a:r></a:p></p:txBody></p:sp>'
        )
        next_id += 1
        sp_tree.append(chev)
        sp_tree.append(tb)

    corner_sp = ET.fromstring(
        f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
        f'<p:nvSpPr><p:cNvPr id="{next_id}" name="CornerLeak"/><p:cNvSpPr txBox="1"/><p:nvPr userDrawn="1"/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="9200000" y="6400000"/><a:ext cx="2000000" cy="300000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="1000"/>'
        '<a:t>虎牙大学\u00b7模板</a:t></a:r></a:p></p:txBody></p:sp>'
    )
    sp_tree.append(corner_sp)
    zmap[active_lay] = ET.tostring(lay_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    # Add an unreferenced orphan layout with 太阳莲花 and middle dot to verify audit skips unreferenced layouts
    orphan_lay = "ppt/slideLayouts/slideLayout99.xml"
    orphan_root = copy.deepcopy(lay_root)
    zmap[orphan_lay] = ET.tostring(orphan_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    with zipfile.ZipFile(pptx_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)


def test_layout_nav_bar_detection_harmonization_rewrite_and_audit(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(5.625)
    lay_blank = prs.slide_layouts[6]
    lay_title = prs.slide_layouts[0]

    s1 = prs.slides.add_slide(lay_title)
    s1.shapes.title.text = "星枢冷链"
    s2 = prs.slides.add_slide(lay_blank)
    t2 = s2.shapes.add_textbox(Inches(0.6), Inches(1.0), Inches(4.0), Inches(0.6))
    t2.text_frame.paragraphs[0].text = "痛点概述"
    s3 = prs.slides.add_slide(lay_blank)
    t3 = s3.shapes.add_textbox(Inches(0.6), Inches(1.0), Inches(4.0), Inches(0.6))
    t3.text_frame.paragraphs[0].text = "架构设计"

    raw_p = tmp_path / "layout_nav_raw.pptx"
    prs.save(raw_p)
    _inject_layout_nav_and_orphan(raw_p)

    # 1. slot_contract detects layout_nav_tabs and donor brands on active layouts
    raw_contract = extract_slot_contract(raw_p)
    assert raw_contract["layout_nav_tabs"] == [
        "项目背景",
        "太阳莲花",
        "公司运营",
        "创业团队",
        "教育维度",
        "社会效益",
        "发展规划",
    ]
    assert "太阳莲花" in raw_contract["detected_donor_brands"]
    assert "虎牙大学" in raw_contract["detected_donor_brands"]

    # 2. audit_faithful_pptx flags donor patterns + middle dots on active layouts
    raw_audit = audit_faithful_pptx(raw_p, extra_forbidden=["太阳莲花"])
    assert any(lk["pattern"] == "太阳莲花" and "slideLayout" in lk.get("part", "") for lk in raw_audit["leaks"])
    assert raw_audit["middle_dots"] >= 1

    # 3. shell_harmonizer rewrites active layout tabs, removes surplus chevrons & donor corners
    harmonized_p = tmp_path / "layout_nav_harmonized.pptx"
    seq_meta = [
        {"src": str(raw_p), "slide": 1, "source_role": "anchor", "target_scene": "cover"},
        {"src": str(raw_p), "slide": 2, "source_role": "anchor", "target_scene": "pain_points"},
        {"src": str(raw_p), "slide": 3, "source_role": "anchor", "target_scene": "tech_architecture"},
    ]
    h_spec = auto_build_harmonize_spec(
        raw_p,
        seq_meta,
        chapters=["行业痛点", "星枢架构", "实测数据", "商业规划"],
        mode="flagship_3d",
    )
    h_stats = harmonize_assembled_shell(raw_p, harmonized_p, h_spec)
    assert h_stats["layout_navs_harmonized"] >= 1
    assert h_stats["layout_shapes_removed"] >= 6

    harm_contract = extract_slot_contract(harmonized_p)
    assert harm_contract["layout_nav_tabs"] == ["行业痛点", "星枢架构", "实测数据", "商业规划"]
    assert "太阳莲花" not in harm_contract["detected_donor_brands"]
    assert "行业痛点" not in harm_contract["detected_donor_brands"]

    # 4. faithful_rewriter cleans layout nav tabs, middle dots, and donor brand on unharmonized raw deck
    rewritten_p = tmp_path / "layout_nav_rewritten.pptx"
    rw_spec = {
        "mode": "flagship_3d",
        "chapters": ["背景", "架构", "实测", "规划"],
        "slides": {
            "1": {"slots": {sl["slot_id"]: "星枢冷链" for sl in raw_contract["slides"][0]["slots"]}},
            "2": {"slots": {sl["slot_id"]: "行业痛点分析" for sl in raw_contract["slides"][1]["slots"]}},
            "3": {"slots": {sl["slot_id"]: "云端架构方案" for sl in raw_contract["slides"][2]["slots"]}},
        },
    }
    rw_res = rewrite_deck_in_place(raw_p, rw_spec, rewritten_p)
    assert rw_res["audit"]["leak_count"] == 0, rw_res["audit"]["leaks"]
    assert rw_res["audit"]["middle_dots"] == 0
    assert rw_res["audit"]["hard_issues"] == 0, rw_res["audit"]
    assert Package(rewritten_p.read_bytes()).validate() == []

    # Verify active layout has exactly 4 chevrons + 4 tabs and no 太阳莲花/虎牙大学, even though orphan layout still exists in raw
    with zipfile.ZipFile(rewritten_p, "r") as zf:
        lay7_xml = zf.read("ppt/slideLayouts/slideLayout7.xml").decode("utf-8")
    assert "太阳莲花" not in lay7_xml
    assert "虎牙大学" not in lay7_xml
    assert "实测" in lay7_xml


def test_dark_stage_mask_removal_across_groups_layouts_and_unspec_slides(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(5.625)
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    t1 = s1.shapes.add_textbox(Inches(0.6), Inches(0.4), Inches(4.0), Inches(0.6))
    t1.text_frame.paragraphs[0].text = "技术架构"
    t1.text_frame.paragraphs[0].runs[0].font.size = Pt(22)

    s2 = prs.slides.add_slide(blank)
    t2 = s2.shapes.add_textbox(Inches(0.6), Inches(0.4), Inches(4.0), Inches(0.6))
    t2.text_frame.paragraphs[0].text = "未映射暗页"
    t2.text_frame.paragraphs[0].runs[0].font.size = Pt(22)

    raw_p = tmp_path / "dark_masks.pptx"
    prs.save(raw_p)

    with zipfile.ZipFile(raw_p, "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist()}

    dark_bg = ET.fromstring(
        f'<p:bg xmlns:p="{P_NS}" xmlns:a="{A_NS}"><p:bgPr>'
        '<a:solidFill><a:srgbClr val="061229"/></a:solidFill><a:effectLst/>'
        "</p:bgPr></p:bg>"
    )

    # Slide 1: grouped Picture 17-mask + 02.太阳莲花_x264-mask + cyan glow 圆角矩形 1-mask (must stay)
    r1 = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    r1.find(f"{{{P_NS}}}cSld").insert(0, copy.deepcopy(dark_bg))
    for run in r1.findall(f".//{{{A_NS}}}rPr"):
        ET.SubElement(run, f"{{{A_NS}}}solidFill").append(ET.Element(f"{{{A_NS}}}srgbClr", val="FFFFFF"))
    st1 = r1.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    grp_mask = ET.fromstring(
        f'<p:grpSp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
        '<p:nvGrpSpPr><p:cNvPr id="801" name="MaskGroup"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="4000000" cy="3000000"/>'
        '<a:chOff x="0" y="0"/><a:chExt cx="4000000" cy="3000000"/></a:xfrm></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="802" name="Picture 17-mask"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="500000" y="1000000"/><a:ext cx="2200000" cy="2000000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
        "</p:grpSp>"
    )
    video_mask = ET.fromstring(
        f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
        '<p:nvSpPr><p:cNvPr id="803" name="02.太阳莲花_x264-mask"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="3000000" y="1000000"/><a:ext cx="2000000" cy="1800000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
    )
    cyan_glow = ET.fromstring(
        f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
        '<p:nvSpPr><p:cNvPr id="804" name="圆角矩形 1-mask"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="5200000" y="1000000"/><a:ext cx="2200000" cy="1800000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:gradFill><a:gsLst>'
        '<a:gs pos="0"><a:srgbClr val="00FFFF"><a:alpha val="0"/></a:srgbClr></a:gs>'
        '<a:gs pos="100000"><a:srgbClr val="00FFFF"><a:alpha val="43000"/></a:srgbClr></a:gs>'
        '</a:gsLst><a:lin ang="0" scaled="1"/></a:gradFill></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
    )
    st1.extend([grp_mask, video_mask, cyan_glow])
    zmap["ppt/slides/slide1.xml"] = ET.tostring(r1, xml_declaration=True, encoding="UTF-8", standalone="yes")

    # Slide 2 (will NOT be in rewrite_spec.slides!): Picture 14695-mask + orphan white rect 矩形 38
    r2 = ET.fromstring(zmap["ppt/slides/slide2.xml"])
    r2.find(f"{{{P_NS}}}cSld").insert(0, copy.deepcopy(dark_bg))
    for run in r2.findall(f".//{{{A_NS}}}rPr"):
        ET.SubElement(run, f"{{{A_NS}}}solidFill").append(ET.Element(f"{{{A_NS}}}srgbClr", val="FFFFFF"))
    st2 = r2.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    s2_mask = ET.fromstring(
        f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
        '<p:nvSpPr><p:cNvPr id="810" name="Picture 14695-mask"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="600000" y="1000000"/><a:ext cx="2200000" cy="2400000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
    )
    s2_rect = ET.fromstring(
        f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
        '<p:nvSpPr><p:cNvPr id="811" name="矩形 38"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="3200000" y="1000000"/><a:ext cx="2400000" cy="1800000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
    )
    st2.extend([s2_mask, s2_rect])
    zmap["ppt/slides/slide2.xml"] = ET.tostring(r2, xml_declaration=True, encoding="UTF-8", standalone="yes")

    # Active layout7: grouped Group 8-mask
    lay7 = ET.fromstring(zmap["ppt/slideLayouts/slideLayout7.xml"])
    lst7 = lay7.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    lay_grp = ET.fromstring(
        f'<p:grpSp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
        '<p:nvGrpSpPr><p:cNvPr id="820" name="LayoutMaskGroup"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="2000000"/>'
        '<a:chOff x="0" y="0"/><a:chExt cx="2000000" cy="2000000"/></a:xfrm></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="821" name="Group 8-mask"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="100000" y="100000"/><a:ext cx="1500000" cy="1500000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>'
        "</p:grpSp>"
    )
    lst7.append(lay_grp)
    zmap["ppt/slideLayouts/slideLayout7.xml"] = ET.tostring(lay7, xml_declaration=True, encoding="UTF-8", standalone="yes")

    with zipfile.ZipFile(raw_p, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    out_p = tmp_path / "dark_masks_clean.pptx"
    rw_res = rewrite_deck_in_place(
        raw_p,
        {
            "mode": "flagship_3d",
            "slides": {
                "1": {"slots": {"s01_t00": "星枢技术架构"}},
            },
        },
        out_p,
    )
    assert rw_res["masks_removed"] == 5
    assert rw_res["audit"]["hard_issues"] == 0, rw_res["audit"]
    assert Package(out_p.read_bytes()).validate() == []

    with zipfile.ZipFile(out_p, "r") as zchk:
        s1_names = {c.get("name") for c in ET.fromstring(zchk.read("ppt/slides/slide1.xml")).findall(f".//{{{P_NS}}}cNvPr")}
        s2_names = {c.get("name") for c in ET.fromstring(zchk.read("ppt/slides/slide2.xml")).findall(f".//{{{P_NS}}}cNvPr")}
        l7_names = {c.get("name") for c in ET.fromstring(zchk.read("ppt/slideLayouts/slideLayout7.xml")).findall(f".//{{{P_NS}}}cNvPr")}

    assert "Picture 17-mask" not in s1_names
    assert "02.太阳莲花_x264-mask" not in s1_names
    assert "圆角矩形 1-mask" in s1_names  # cyan glow preserved
    assert "Picture 14695-mask" not in s2_names
    assert "矩形 38" not in s2_names
    assert "Group 8-mask" not in l7_names


def test_peak_callout_pill_clamped_on_narrow_right_edge_chart(tmp_path: Path) -> None:
    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(5.625)
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s1.shapes.add_textbox(Inches(0.5), Inches(0.25), Inches(5.0), Inches(0.45))
    tb.text_frame.paragraphs[0].text = "终端接入与风险分布"
    tb.text_frame.paragraphs[0].runs[0].font.size = Pt(20)

    cd_narrow = CategoryChartData()
    cd_narrow.categories = ["餐饮", "交通", "居住"]
    cd_narrow.add_series("占比", (45, 32, 23))
    s1.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(7.4), Inches(1.1), Inches(2.2), Inches(2.4), cd_narrow)

    cd_wide = CategoryChartData()
    cd_wide.categories = ["2023", "2024", "2025E", "2026E"]
    cd_wide.add_series("终端", (0, 18, 65, 142))
    # Intentionally extend slightly past 10.0 in like D022 Slide 4 (right = 10.30 in)
    s1.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(4.65), Inches(3.2), Inches(5.65), Inches(2.1), cd_wide)

    src_p = tmp_path / "narrow_callout.pptx"
    out_p = tmp_path / "narrow_callout_out.pptx"
    prs.save(src_p)

    rw_res = rewrite_deck_in_place(
        src_p,
        {
            "mode": "flagship_3d",
            "style": "neon_blue",
            "slides": {
                "1": {
                    "slots": {"s01_t00": "财务占比与规模"},
                    "charts": {
                        "0": {
                            "chart_type": "pie_3d",
                            "title": "支出占比",
                            "unit": "%",
                            "categories": ["餐饮", "交通", "居住"],
                            "series": [{"name": "占比", "values": [45, 32, 23]}],
                            "peak_callout": True,
                        },
                        "1": {
                            "chart_type": "cylinder_3d",
                            "title": "终端规模",
                            "unit": "万台",
                            "categories": ["2023", "2024", "2025E", "2026E"],
                            "series": [{"name": "终端", "values": [0, 18, 65, 142]}],
                            "peak_callout": True,
                        },
                    },
                }
            },
        },
        out_p,
    )
    assert rw_res["charts_updated"] == 2
    assert rw_res["audit"]["hard_issues"] == 0, rw_res["audit"]

    with zipfile.ZipFile(out_p, "r") as zchk:
        r1 = ET.fromstring(zchk.read("ppt/slides/slide1.xml"))

    callouts: dict[str, tuple[float, float, float, float]] = {}
    for sp in r1.findall(f".//{{{P_NS}}}sp"):
        nv = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
        nm = (nv.get("name") or "") if nv is not None else ""
        if nm.startswith("openppt_chart_peak_callout_"):
            xf = sp.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
            off = xf.find(f"{{{A_NS}}}off")
            ext = xf.find(f"{{{A_NS}}}ext")
            callouts[nm] = (
                int(off.get("x")) / 914400.0,
                int(off.get("y")) / 914400.0,
                int(ext.get("cx")) / 914400.0,
                int(ext.get("cy")) / 914400.0,
            )

    assert "openppt_chart_peak_callout_0" in callouts
    assert "openppt_chart_peak_callout_1" in callouts

    bx0, _, bw0, _ = callouts["openppt_chart_peak_callout_0"]
    assert bx0 >= 7.4 - 1e-3
    assert bx0 + bw0 <= 7.4 + 2.2 - 0.12 + 1e-3
    assert bx0 + bw0 <= 10.0 - 0.18 + 1e-3

    bx1, _, bw1, _ = callouts["openppt_chart_peak_callout_1"]
    assert bx1 >= 0.18 - 1e-3
    assert bx1 + bw1 <= 10.0 - 0.18 + 1e-3


def test_carbon_verification_fixes_scheme_backdrop_latin_theme_and_chart_title_layout(tmp_path: Path) -> None:
    """Verify cross-script +mj-ea/+mj-lt repair, grouped schemeClr backdrop auditing, y_max, and title manualLayout."""
    from lxml import etree as ET
    from openppt.critic.auditor import audit_and_repair_package
    from openppt.engines.charts_tables import _infer_nice_y_max, build_standalone_chart_parts
    from openppt.ooxml.package import C_NS, Package, xml_bytes
    from openppt.palettes import get_palette
    from openppt.rewriter.faithful_rewriter import apply_slot_spec, normalize_package_fonts

    assert _infer_nice_y_max(1580.0) == 1600.0
    assert _infer_nice_y_max(390.0) == 400.0
    assert _infer_nice_y_max(290.0) == 300.0

    ch_bytes, _ = build_standalone_chart_parts(
        {
            "chart_type": "column_3d",
            "title": "各免疫亚群应答率对比",
            "unit": "%",
            "peak_callout": True,
            "categories": ["A", "B"],
            "series": [{"name": "S1", "values": [40.0, 68.4]}],
        },
        get_palette("crimson_award", mode="scientific"),
        "HarmonyOS Sans SC Medium",
    )
    ch_root = ET.fromstring(ch_bytes)
    t_lay = ch_root.find(f".//{{{C_NS}}}title/{{{C_NS}}}layout/{{{C_NS}}}manualLayout")
    assert t_lay is not None
    assert ch_root.find(f".//{{{C_NS}}}title//{{{A_NS}}}pPr").get("algn") == "l"

    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(5.625)
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s1.shapes.add_textbox(Inches(1.0), Inches(1.0), Inches(6.0), Inches(1.8))
    tb.text_frame.paragraphs[0].text = "Old Line 1"
    tb.text_frame.paragraphs[0].runs[0].font.size = Pt(72)
    src_p = tmp_path / "theme_fix.pptx"
    prs.save(src_p)

    pkg = Package(src_p.read_bytes())
    sp_part = pkg.slides()[0]
    root = pkg.xml(sp_part)
    sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree is not None

    # Test 72pt 2-line display text auto-scale within 1.8in (129.6pt) height box
    sp0 = sp_tree.find(f"{{{P_NS}}}sp")
    assert sp0 is not None
    apply_slot_spec(sp0, "第一行超大标题\n第二行超大标题", {"display_ea": "Source Han Serif SC Heavy", "display_latin": "Georgia"})
    scaled_sz = int(sp0.find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr").get("sz"))
    assert scaled_sz < 7200

    # Inject a grouped dark crimson pill (schemeClr accent6) behind white text + cross-script +mj-ea on <a:latin>
    grp = ET.SubElement(sp_tree, f"{{{P_NS}}}grpSp")
    nv_g = ET.SubElement(grp, f"{{{P_NS}}}nvGrpSpPr")
    ET.SubElement(nv_g, f"{{{P_NS}}}cNvPr", id="800", name="badge_grp")
    ET.SubElement(nv_g, f"{{{P_NS}}}cNvGrpSpPr")
    ET.SubElement(nv_g, f"{{{P_NS}}}nvPr")
    g_xf = ET.SubElement(ET.SubElement(grp, f"{{{P_NS}}}grpSpPr"), f"{{{A_NS}}}xfrm")
    ET.SubElement(g_xf, f"{{{A_NS}}}off", x="1828800", y="3657600")
    ET.SubElement(g_xf, f"{{{A_NS}}}ext", cx="2743200", cy="457200")
    ET.SubElement(g_xf, f"{{{A_NS}}}chOff", x="0", y="0")
    ET.SubElement(g_xf, f"{{{A_NS}}}chExt", cx="2743200", cy="457200")

    pill = ET.SubElement(grp, f"{{{P_NS}}}sp")
    nv_p = ET.SubElement(pill, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv_p, f"{{{P_NS}}}cNvPr", id="801", name="pill_bg")
    ET.SubElement(nv_p, f"{{{P_NS}}}cNvSpPr")
    ET.SubElement(nv_p, f"{{{P_NS}}}nvPr")
    p_pr = ET.SubElement(pill, f"{{{P_NS}}}spPr")
    p_xf = ET.SubElement(p_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(p_xf, f"{{{A_NS}}}off", x="0", y="0")
    ET.SubElement(p_xf, f"{{{A_NS}}}ext", cx="2743200", cy="457200")
    ET.SubElement(p_pr, f"{{{A_NS}}}prstGeom", prst="roundRect")
    ET.SubElement(ET.SubElement(p_pr, f"{{{A_NS}}}solidFill"), f"{{{A_NS}}}schemeClr", val="accent6")

    txt_sp = ET.SubElement(grp, f"{{{P_NS}}}sp")
    nv_t = ET.SubElement(txt_sp, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv_t, f"{{{P_NS}}}cNvPr", id="802", name="pill_txt")
    ET.SubElement(nv_t, f"{{{P_NS}}}cNvSpPr", txBox="1")
    ET.SubElement(nv_t, f"{{{P_NS}}}nvPr")
    t_pr = ET.SubElement(txt_sp, f"{{{P_NS}}}spPr")
    t_xf = ET.SubElement(t_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(t_xf, f"{{{A_NS}}}off", x="91440", y="45720")
    ET.SubElement(t_xf, f"{{{A_NS}}}ext", cx="2560320", cy="365760")
    ET.SubElement(t_pr, f"{{{A_NS}}}prstGeom", prst="rect")
    ET.SubElement(t_pr, f"{{{A_NS}}}noFill")
    tx_b = ET.SubElement(txt_sp, f"{{{P_NS}}}txBody")
    ET.SubElement(tx_b, f"{{{A_NS}}}bodyPr")
    ET.SubElement(tx_b, f"{{{A_NS}}}lstStyle")
    p_el = ET.SubElement(tx_b, f"{{{A_NS}}}p")
    r_el = ET.SubElement(p_el, f"{{{A_NS}}}r")
    rpr = ET.SubElement(r_el, f"{{{A_NS}}}rPr", sz="1600", b="1")
    ET.SubElement(ET.SubElement(rpr, f"{{{A_NS}}}solidFill"), f"{{{A_NS}}}srgbClr", val="FFFFFF")
    ET.SubElement(rpr, f"{{{A_NS}}}latin", typeface="+mj-ea")
    ET.SubElement(rpr, f"{{{A_NS}}}ea", typeface="+mj-ea")
    ET.SubElement(r_el, f"{{{A_NS}}}t").text = "2026 项目"

    # Set theme accent6 to dark crimson B22600 so schemeClr backdrop resolves accurately
    t_root = pkg.xml("ppt/theme/theme1.xml")
    ac6 = t_root.find(f".//{{{A_NS}}}clrScheme/{{{A_NS}}}accent6")
    if ac6 is not None:
        for ch in list(ac6):
            ac6.remove(ch)
        ET.SubElement(ac6, f"{{{A_NS}}}srgbClr", val="B22600")
    pkg = Package(pkg.write({sp_part: xml_bytes(root), "ppt/theme/theme1.xml": xml_bytes(t_root)}))

    zmap = dict(pkg.parts)
    normalize_package_fonts(zmap, {"display_ea": "Source Han Serif SC Heavy", "display_latin": "Georgia"})
    s1_norm = ET.fromstring(zmap[sp_part])
    pill_rpr = [n for n in s1_norm.findall(f".//{{{P_NS}}}sp") if n.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr").get("name") == "pill_txt"][0].find(f".//{{{A_NS}}}rPr")
    assert pill_rpr.find(f"{{{A_NS}}}latin").get("typeface") == "+mj-lt"
    assert pill_rpr.find(f"{{{A_NS}}}ea").get("typeface") == "+mj-ea"
    th_norm = ET.fromstring(zmap["ppt/theme/theme1.xml"])
    assert th_norm.find(f".//{{{A_NS}}}majorFont/{{{A_NS}}}ea").get("typeface") == "Noto Serif SC Bold"

    pkg_norm = Package(pkg.write({k: v for k, v in zmap.items() if k in pkg.parts}))
    _, audit_rep = audit_and_repair_package(pkg_norm, get_palette("crimson_award", mode="scientific"), auto_repair=False)
    assert audit_rep["contrast_issues"] == [], audit_rep["contrast_issues"]


def test_slot_contract_2x2_compact_real_charts_not_decorative(tmp_path: Path) -> None:
    """2x2 multi-year data charts (h_in ~ 1.19-1.40in) with 01/02/03 card badges must stay active."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    s1.shapes.add_textbox(Inches(1.0), Inches(2.0), Inches(8.0), Inches(1.0)).text_frame.text = "测试封面"

    s2 = prs.slides.add_slide(blank)
    for idx, code in enumerate(["01", "02", "03"]):
        tb = s2.shapes.add_textbox(Inches(0.6 + idx * 1.6), Inches(1.2), Inches(0.8), Inches(0.4))
        tb.text_frame.paragraphs[0].text = code
        tb.text_frame.paragraphs[0].runs[0].font.size = Pt(18)

    panel_specs = [
        (Inches(7.24), Inches(3.43), Inches(2.61), Inches(1.19), (1733.9, 2046.1, 2455.32, 2946.38)),
        (Inches(9.96), Inches(3.29), Inches(2.95), Inches(1.40), (88.3, 106.7, 126.4, 151.68)),
        (Inches(7.28), Inches(5.45), Inches(2.66), Inches(1.26), (15.0, 18.0, 20.0, 24.0)),
        (Inches(10.16), Inches(5.39), Inches(2.51), Inches(1.33), (733.9, 846.1, 1055.32, 1946.38)),
    ]
    for left, top, width, height, vals in panel_specs:
        cd = CategoryChartData()
        cd.categories = ["2020", "2021", "2022", "2023"]
        cd.add_series("规模", vals)
        s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, left, top, width, height, cd)

    tiny_cd = CategoryChartData()
    tiny_cd.categories = ["A", "B"]
    tiny_cd.add_series("Tiny", (10, 20))
    s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(5.8), Inches(1.0), Inches(0.8), tiny_cd)

    s3 = prs.slides.add_slide(blank)
    s3.shapes.add_textbox(Inches(2.0), Inches(2.5), Inches(6.0), Inches(1.0)).text_frame.text = "感谢聆听"

    out_p = tmp_path / "compact_2x2_charts.pptx"
    prs.save(out_p)

    contract = extract_slot_contract(out_p)
    charts_s2 = contract["slides"][1]["charts"]
    assert len(charts_s2) == 5
    for idx in range(4):
        assert charts_s2[idx]["is_decorative"] is False
        assert "recommended_action" not in charts_s2[idx]
    assert charts_s2[4]["is_decorative"] is True
    assert charts_s2[4]["recommended_action"] == "omit_or_hide"


def test_auditor_hero_glow_gradfill_and_dark_stage_cyan_pills(tmp_path: Path) -> None:
    """Sparse glow flares, gradFill max-stop contrast, and dark-stage cyan pills must not flip to #0A0C10."""
    from openppt.critic.auditor import audit_and_repair_package
    from openppt.ooxml.package import xml_bytes
    from openppt.palettes import get_palette

    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(5.625)
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)

    bg_p = tmp_path / "dark_bg.png"
    bg_p.write_bytes(_save_png(io.BytesIO(), (640, 360), (5, 27, 36, 255)))
    s1.shapes.add_picture(str(bg_p), Inches(0), Inches(0), Inches(10.0), Inches(5.625))

    # Sparse flare PNG: opaque white ONLY at center 28x28, transparent at all 4 quadrant points
    flare = Image.new("RGBA", (200, 200), (0, 0, 0, 0))
    flare.paste(Image.new("RGBA", (28, 28), (245, 252, 255, 255)), (86, 86))
    flare_buf = io.BytesIO()
    flare.save(flare_buf, format="PNG")
    flare_p = tmp_path / "flare.png"
    flare_p.write_bytes(flare_buf.getvalue())
    s1.shapes.add_picture(str(flare_p), Inches(1.0), Inches(0.8), Inches(2.0), Inches(2.0))

    hero_tb = s1.shapes.add_textbox(Inches(1.0), Inches(0.8), Inches(2.0), Inches(2.0))
    hr = hero_tb.text_frame.paragraphs[0].add_run()
    hr.text = "温"
    hr.font.size = Pt(72)

    # Bold/large cyan pill (#40CEF5) with white text (contrast ~ 1.85)
    pill_large = s1.shapes.add_shape(5, Inches(4.0), Inches(1.0), Inches(2.6), Inches(0.55))
    pr_l = pill_large.text_frame.paragraphs[0].add_run()
    pr_l.text = "精准采样"
    pr_l.font.size = Pt(18)
    pr_l.font.bold = True

    # Medium-weight cyan pill (#1AA7EE) with white text (10.5pt HarmonyOS Sans SC Medium)
    pill_med = s1.shapes.add_shape(5, Inches(4.0), Inches(1.8), Inches(1.8), Inches(0.35))
    pr_m = pill_med.text_frame.paragraphs[0].add_run()
    pr_m.text = "接入0台"
    pr_m.font.size = Pt(10.5)
    pr_m.font.name = "HarmonyOS Sans SC Medium"

    # White pill (#FFFFFF) with gray text -> must still repair to dark #0A0C10
    pill_white = s1.shapes.add_shape(5, Inches(4.0), Inches(2.4), Inches(1.8), Inches(0.35))
    pr_w = pill_white.text_frame.paragraphs[0].add_run()
    pr_w.text = "65万台"
    pr_w.font.size = Pt(10.5)

    # GradFill run where brightest stop (#0ACFF0) contrasts cleanly even if dark stop (#000000) is dim
    grad_tb = s1.shapes.add_textbox(Inches(4.0), Inches(3.1), Inches(3.6), Inches(0.5))
    gr = grad_tb.text_frame.paragraphs[0].add_run()
    gr.text = "冷库交接风险"
    gr.font.size = Pt(16)
    gr.font.bold = True

    # Unreadable dark text on dark stage -> must repair to light
    dark_tb = s1.shapes.add_textbox(Inches(4.0), Inches(3.9), Inches(3.0), Inches(0.45))
    dr = dark_tb.text_frame.paragraphs[0].add_run()
    dr.text = "暗色待修文本"
    dr.font.size = Pt(12)

    raw_p = tmp_path / "critic_guard.pptx"
    prs.save(raw_p)

    pkg = Package(raw_p.read_bytes())
    sp_part = pkg.slides()[0]
    root = pkg.xml(sp_part)
    root.find(f"{{{P_NS}}}cSld").insert(
        0,
        ET.fromstring(
            f'<p:bg xmlns:p="{P_NS}" xmlns:a="{A_NS}"><p:bgPr>'
            '<a:solidFill><a:srgbClr val="051B24"/></a:solidFill></p:bgPr></p:bg>'
        ),
    )

    for sp in root.findall(f".//{{{P_NS}}}sp"):
        txt = "".join(t.text or "" for t in sp.findall(f".//{{{A_NS}}}t")).strip()
        sp_pr = sp.find(f"{{{P_NS}}}spPr")
        rpr = sp.find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr")
        if txt == "温":
            gf = ET.SubElement(rpr, f"{{{A_NS}}}gradFill")
            gsl = ET.SubElement(gf, f"{{{A_NS}}}gsLst")
            ET.SubElement(ET.SubElement(gsl, f"{{{A_NS}}}gs", pos="0"), f"{{{A_NS}}}srgbClr", val="FFC000")
            ET.SubElement(ET.SubElement(gsl, f"{{{A_NS}}}gs", pos="100000"), f"{{{A_NS}}}srgbClr", val="FFF6D9")
        elif txt == "精准采样":
            for t_rm in ("solidFill", "noFill", "gradFill"):
                old = sp_pr.find(f"{{{A_NS}}}{t_rm}")
                if old is not None:
                    sp_pr.remove(old)
            ET.SubElement(ET.SubElement(sp_pr, f"{{{A_NS}}}solidFill"), f"{{{A_NS}}}srgbClr", val="40CEF5")
            ET.SubElement(ET.SubElement(rpr, f"{{{A_NS}}}solidFill"), f"{{{A_NS}}}srgbClr", val="FFFFFF")
        elif txt == "接入0台":
            for t_rm in ("solidFill", "noFill", "gradFill"):
                old = sp_pr.find(f"{{{A_NS}}}{t_rm}")
                if old is not None:
                    sp_pr.remove(old)
            ET.SubElement(ET.SubElement(sp_pr, f"{{{A_NS}}}solidFill"), f"{{{A_NS}}}srgbClr", val="1AA7EE")
            ET.SubElement(ET.SubElement(rpr, f"{{{A_NS}}}solidFill"), f"{{{A_NS}}}srgbClr", val="FFFFFF")
            ET.SubElement(rpr, f"{{{A_NS}}}ea", typeface="HarmonyOS Sans SC Medium")
        elif txt == "65万台":
            for t_rm in ("solidFill", "noFill", "gradFill"):
                old = sp_pr.find(f"{{{A_NS}}}{t_rm}")
                if old is not None:
                    sp_pr.remove(old)
            ET.SubElement(ET.SubElement(sp_pr, f"{{{A_NS}}}solidFill"), f"{{{A_NS}}}srgbClr", val="FFFFFF")
            ET.SubElement(ET.SubElement(rpr, f"{{{A_NS}}}solidFill"), f"{{{A_NS}}}srgbClr", val="808080")
        elif txt == "冷库交接风险":
            gf = ET.SubElement(rpr, f"{{{A_NS}}}gradFill")
            gsl = ET.SubElement(gf, f"{{{A_NS}}}gsLst")
            ET.SubElement(ET.SubElement(gsl, f"{{{A_NS}}}gs", pos="0"), f"{{{A_NS}}}srgbClr", val="0ACFF0")
            ET.SubElement(ET.SubElement(gsl, f"{{{A_NS}}}gs", pos="100000"), f"{{{A_NS}}}srgbClr", val="000000")
        elif txt == "暗色待修文本":
            ET.SubElement(ET.SubElement(rpr, f"{{{A_NS}}}solidFill"), f"{{{A_NS}}}srgbClr", val="08121A")

    pkg = Package(pkg.write({sp_part: xml_bytes(root)}))
    repaired_pkg, report = audit_and_repair_package(pkg, get_palette("black_gold", mode="flagship_3d"), auto_repair=True)
    assert report["hard_issues"] == 0, report
    assert report["contrast_issues"] == []

    by_txt = {
        "".join(t.text or "" for t in sp.findall(f".//{{{A_NS}}}t")).strip(): sp
        for sp in repaired_pkg.xml(repaired_pkg.slides()[0]).findall(f".//{{{P_NS}}}sp")
    }
    assert by_txt["温"].find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr/{{{A_NS}}}gradFill") is not None
    assert by_txt["冷库交接风险"].find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr/{{{A_NS}}}gradFill") is not None
    assert by_txt["精准采样"].find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr").get("val") == "FFFFFF"
    assert by_txt["接入0台"].find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr").get("val") == "FFFFFF"
    assert by_txt["65万台"].find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr").get("val") == "0A0C10"
    assert by_txt["暗色待修文本"].find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr").get("val") == "FAF8F2"


def test_normalize_package_fonts_preserves_bullet_and_symbol_fonts(tmp_path: Path) -> None:
    """normalize_package_fonts must preserve Wingdings/Arial buFont and symbol runs while cleaning orphan PUA bullets."""
    from openppt.rewriter.faithful_rewriter import normalize_package_fonts

    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(5.625)
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s1.shapes.add_textbox(Inches(0.8), Inches(1.0), Inches(6.0), Inches(3.0))
    p1 = tb.text_frame.paragraphs[0]
    p1.add_run().text = "保留Wingdings项目符号"
    p2 = tb.text_frame.add_paragraph()
    p2.add_run().text = "孤立私用区圆点清理"
    p3 = tb.text_frame.add_paragraph()
    p3.add_run().text = "\uf0a7 文本内私用区符号"
    p4 = tb.text_frame.add_paragraph()
    r4 = p4.add_run()
    r4.text = "l"
    r4.font.size = Pt(14)

    raw_p = tmp_path / "bullets.pptx"
    prs.save(raw_p)
    with zipfile.ZipFile(raw_p, "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist()}

    s1_root = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    ps = s1_root.findall(f".//{{{A_NS}}}p")

    p1_pr = ET.Element(f"{{{A_NS}}}pPr")
    ET.SubElement(p1_pr, f"{{{A_NS}}}buFont", typeface="Wingdings")
    ET.SubElement(p1_pr, f"{{{A_NS}}}buChar", char="\uf06c")
    ps[0].insert(0, p1_pr)

    p2_pr = ET.Element(f"{{{A_NS}}}pPr")
    ET.SubElement(p2_pr, f"{{{A_NS}}}buFont", typeface="思源黑体 CN Regular")
    ET.SubElement(p2_pr, f"{{{A_NS}}}buChar", char="\uf06c")
    ps[1].insert(0, p2_pr)

    p3_pr = ET.Element(f"{{{A_NS}}}pPr")
    ET.SubElement(p3_pr, f"{{{A_NS}}}buFont", typeface="Arial")
    ET.SubElement(p3_pr, f"{{{A_NS}}}buChar", char="•")
    ps[2].insert(0, p3_pr)

    p4_rpr = ps[3].find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr")
    assert p4_rpr is not None
    ET.SubElement(p4_rpr, f"{{{A_NS}}}latin", typeface="Wingdings")
    ET.SubElement(p4_rpr, f"{{{A_NS}}}ea", typeface="思源黑体 CN Regular")

    zmap["ppt/slides/slide1.xml"] = ET.tostring(s1_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    normalize_package_fonts(zmap, {"display_ea": "优设标题黑", "body_ea": "HarmonyOS Sans SC"})

    s1_out = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    ps_out = s1_out.findall(f".//{{{A_NS}}}p")
    assert ps_out[0].find(f"{{{A_NS}}}pPr/{{{A_NS}}}buFont").get("typeface") == "Wingdings"
    assert ps_out[0].find(f"{{{A_NS}}}pPr/{{{A_NS}}}buChar").get("char") == "\uf06c"
    assert ps_out[1].find(f"{{{A_NS}}}pPr/{{{A_NS}}}buFont").get("typeface") == "Source Han Sans CN"
    assert ps_out[1].find(f"{{{A_NS}}}pPr/{{{A_NS}}}buChar").get("char") == "•"
    assert ps_out[2].find(f"{{{A_NS}}}pPr/{{{A_NS}}}buFont").get("typeface") == "Arial"
    assert ps_out[2].find(f".//{{{A_NS}}}t").text == "▪ 文本内私用区符号"
    assert ps_out[3].find(f".//{{{A_NS}}}rPr/{{{A_NS}}}latin").get("typeface") == "Wingdings"
    assert ps_out[3].find(f".//{{{A_NS}}}rPr/{{{A_NS}}}ea").get("typeface") == "Source Han Sans CN"


def test_sanitizer_keep_branding_and_top_left_contest_logo_stripping(tmp_path: Path) -> None:
    """keep_branding=True preserves org logos while scrubbing tracking/docProps; keep_branding=False strips top-left contest logos."""
    from openppt.privacy import audit_pptx_privacy, sanitize_pptx_file

    prs = Presentation()
    prs.slide_width = Inches(10.0)
    prs.slide_height = Inches(5.625)
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    # Top-left raster contest PNG badge (box ~ 33.8, 31.9, 316.1, 26.7 pt, alpha_frac > 0.40)
    badge_png = _make_semi_transparent_overlay_png((320, 32))
    badge_p = tmp_path / "contest_badge.png"
    badge_p.write_bytes(badge_png)
    pic_tl = s1.shapes.add_picture(str(badge_p), Inches(33.8 / 72.0), Inches(31.9 / 72.0), Inches(316.1 / 72.0), Inches(26.7 / 72.0))
    pic_tl.name = "Shape 114"

    # Top-left contest text banner (formerly exempted by is_left_cover_contest)
    tb_contest = s1.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(4.5), Inches(0.4))
    tb_contest.text_frame.paragraphs[0].text = "第九届中国国际“互联网+”大学生创新创业大赛"

    # Top-right university logo shape
    tb_univ = s1.shapes.add_textbox(Inches(8.2), Inches(0.25), Inches(1.4), Inches(0.45))
    tb_univ.name = "School_Logo"
    tb_univ.text_frame.paragraphs[0].text = "河大logo 蓝"

    s1.shapes.add_textbox(Inches(1.5), Inches(2.0), Inches(7.0), Inches(1.0)).text_frame.text = "项目核心标题"

    s2 = prs.slides.add_slide(blank)
    s2.shapes.add_textbox(Inches(2.0), Inches(2.2), Inches(6.0), Inches(1.0)).text_frame.text = "感谢各位专家聆听"

    raw_p = tmp_path / "branding_test.pptx"
    prs.save(raw_p)

    with zipfile.ZipFile(raw_p, "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist()}
    zmap["docProps/core.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/">'
        "<dc:creator>PrivateUser</dc:creator><cp:lastModifiedBy>C:\\Users\\Alice</cp:lastModifiedBy>"
        "</cp:coreProperties>"
    ).encode("utf-8")
    zmap["ppt/notesSlides/notesSlide1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notes xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'
    ).encode("utf-8")
    zmap["ppt/media/orphan_unused.png"] = b"\x89PNG\r\n\x1a\nORPHAN"
    dirty_p = tmp_path / "branding_dirty.pptx"
    with zipfile.ZipFile(dirty_p, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    kept_out = tmp_path / "kept_branding.pptx"
    kb_stats = sanitize_pptx_file(dirty_p, kept_out, title="User Template", keep_branding=True)
    assert kb_stats["keep_branding"] is True
    assert kb_stats["corner_logos_removed"] == 0
    assert kb_stats["cnvpr_watermarks_scrubbed"] == 0
    with zipfile.ZipFile(kept_out, "r") as zk:
        assert "PrivateUser" not in zk.read("docProps/core.xml").decode("utf-8")
        assert "ppt/notesSlides/notesSlide1.xml" not in zk.namelist()
        assert "ppt/media/orphan_unused.png" not in zk.namelist()
        s1_kept = zk.read("ppt/slides/slide1.xml").decode("utf-8")
        assert "Shape 114" in s1_kept
        assert "创新创业大赛" in s1_kept
        assert "河大logo 蓝" in s1_kept

    stripped_out = tmp_path / "stripped_donor.pptx"
    st_stats = sanitize_pptx_file(dirty_p, stripped_out, title="Donor Scrubbed", keep_branding=False)
    assert st_stats["keep_branding"] is False
    assert st_stats["corner_logos_removed"] >= 3
    assert audit_pptx_privacy(stripped_out)["privacy_issues"] == 0
    with zipfile.ZipFile(stripped_out, "r") as zs:
        s1_stripped = zs.read("ppt/slides/slide1.xml").decode("utf-8")
        assert "Shape 114" not in s1_stripped
        assert "创新创业大赛" not in s1_stripped
        assert "河大logo 蓝" not in s1_stripped
        assert "项目核心标题" in s1_stripped


def test_cool_bank_penalizes_non_editable_and_raster_banner_covers(tmp_path: Path) -> None:
    """plan_flagship_deck must penalize cached covers with <=2 non-meta slots or wide transparent raster slogan PNGs."""
    from openppt.scene_bank.cool_bank import plan_flagship_deck

    ms_root = tmp_path / "ms_cool"
    decks_dir = ms_root / "decks_full"
    decks_dir.mkdir(parents=True)

    # Bad cover: 4 single_char boxes + 1 cover_title + wide mid-canvas transparent PNG slogan banner
    prs_bad = Presentation()
    prs_bad.slide_width = Inches(13.333)
    prs_bad.slide_height = Inches(7.5)
    b1 = prs_bad.slides.add_slide(prs_bad.slide_layouts[6])
    for idx, ch in enumerate(["智", "灾", "先", "锋"]):
        r = b1.shapes.add_textbox(Inches(2.0 + idx * 1.5), Inches(1.0), Inches(1.2), Inches(1.8)).text_frame.paragraphs[0].add_run()
        r.text = ch
        r.font.size = Pt(96)
    rt = b1.shapes.add_textbox(Inches(2.0), Inches(0.6), Inches(6.0), Inches(0.8)).text_frame.paragraphs[0].add_run()
    rt.text = "主标题单一槽位"
    rt.font.size = Pt(32)
    banner_p = tmp_path / "wide_slogan.png"
    banner_p.write_bytes(_make_semi_transparent_overlay_png((500, 60)))
    b1.shapes.add_picture(str(banner_p), Inches(2.5), Inches(3.8), Inches(6.0), Inches(0.8))
    b2 = prs_bad.slides.add_slide(prs_bad.slide_layouts[6])
    b2.shapes.add_textbox(Inches(2.0), Inches(2.5), Inches(6.0), Inches(1.0)).text_frame.text = "感谢聆听"
    prs_bad.save(decks_dir / "bad_cover.pptx")

    # Good cover: 3+ editable non-meta slots (title + subtitle + tagline), zero raster banner
    prs_good = Presentation()
    prs_good.slide_width = Inches(13.333)
    prs_good.slide_height = Inches(7.5)
    g1 = prs_good.slides.add_slide(prs_good.slide_layouts[6])
    for y_in, sz_pt, text in [
        (1.4, 42, "全矢量可编辑主标题"),
        (2.6, 22, "高对比可编辑副标题定位语"),
        (3.4, 18, "核心指标与行业场景简述"),
    ]:
        rg = g1.shapes.add_textbox(Inches(1.5), Inches(y_in), Inches(8.0), Inches(0.8)).text_frame.paragraphs[0].add_run()
        rg.text = text
        rg.font.size = Pt(sz_pt)
    g2 = prs_good.slides.add_slide(prs_good.slide_layouts[6])
    g2.shapes.add_textbox(Inches(2.0), Inches(2.5), Inches(6.0), Inches(1.0)).text_frame.text = "感谢聆听"
    prs_good.save(decks_dir / "good_cover.pptx")

    bank = {
        "decks": [
            {
                "id": "bad_1",
                "name": "99-半刻贴图封面",
                "rel": "A113/bad_cover.pptx",
                "color_family": "neon_blue",
                "polarity": "dark",
                "size_pt": [960.0, 540.0],
                "deck_cool_score": 92.0,
                "cover_editable": True,
                "total_charts": 0,
                "slides": [
                    {"p": 1, "scene": "cover", "cool_score": 90.0, "n_t": 5, "sc_big": 4, "hdr": "智 灾 先 锋"},
                    {"p": 2, "scene": "closing", "cool_score": 85.0, "n_t": 1, "hdr": "感谢聆听"},
                ],
            },
            {
                "id": "good_1",
                "name": "98-矢量可编辑封面",
                "rel": "A113/good_cover.pptx",
                "color_family": "neon_blue",
                "polarity": "dark",
                "size_pt": [960.0, 540.0],
                "deck_cool_score": 84.0,
                "cover_editable": True,
                "total_charts": 0,
                "slides": [
                    {"p": 1, "scene": "cover", "cool_score": 85.0, "n_t": 3, "sc_big": 0, "hdr": "全矢量可编辑主标题"},
                    {"p": 2, "scene": "closing", "cool_score": 85.0, "n_t": 1, "hdr": "感谢聆听"},
                ],
            },
        ]
    }
    manifest = {
        "decks": [
            {"orig_rel": "A113/bad_cover.pptx", "vault_path": "decks_full/bad_cover.pptx", "slim_mb": 10.0},
            {"orig_rel": "A113/good_cover.pptx", "vault_path": "decks_full/good_cover.pptx", "slim_mb": 10.0},
        ],
        "capsules": [],
    }
    plan = plan_flagship_deck(
        "智能冷链温控云平台",
        style="neon_blue",
        scenes=["cover", "closing"],
        bank=bank,
        manifest=manifest,
        cache_dir=ms_root,
    )
    assert plan["anchor_deck"]["name"] == "98-矢量可编辑封面"

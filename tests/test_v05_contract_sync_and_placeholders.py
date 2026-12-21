"""v0.5 regression tests for sync_groups safety fences, monotonic section_divider numbering,
outlined-curve banner sanitization, dead solid placeholders, blurred donor portrait rows,
scientific image-over-body anti-collision, overlapping char_cluster exclusivity, and vertical budgets.
"""
from __future__ import annotations

import io
from pathlib import Path
import re

from lxml import etree as ET
import numpy as np
from PIL import Image, ImageDraw, ImageFilter
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt

from openppt.ooxml.package import A_NS, P_NS
from openppt.rewriter import rewrite_deck_in_place
from openppt.rewriter.char_clusters import (
    detect_char_clusters,
    resolve_cluster_rewrite_plan,
    strip_slot_template_prefix,
)
from openppt.rewriter.slot_contract import (
    build_spec_template,
    extract_slot_contract,
)

EMU_PER_PT = 12700
WORKSPACE_ROOT = Path(__file__).resolve().parents[2]


def _new_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    return prs


def _add_textbox(
    slide,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
    text: str,
    font_pt: float = 14.0,
    *,
    bold: bool = False,
    vert: str | None = None,
):
    shp = slide.shapes.add_textbox(Pt(x_pt), Pt(y_pt), Pt(w_pt), Pt(h_pt))
    tf = shp.text_frame
    tf.text = text
    run = tf.paragraphs[0].runs[0]
    run.font.size = Pt(font_pt)
    run.font.bold = bold
    if vert is not None:
        body_pr = shp._element.find(f".//{{{A_NS}}}bodyPr")
        assert body_pr is not None
        body_pr.set("vert", vert)
    return shp


def _jpeg_bytes(img: Image.Image, quality: int = 85) -> io.BytesIO:
    buf = io.BytesIO()
    img.convert("RGB").save(buf, format="JPEG", quality=quality)
    buf.seek(0)
    return buf


def _make_blurred_portrait_jpeg(seed: int) -> io.BytesIO:
    """Synthesize a soft blurred opaque human-headshot thumbnail (`1.0 <= grad_vis < 4.2`, `alpha_frac == 0.0`)."""
    im = Image.new("RGB", (120, 150), (218, 222, 228))
    dr = ImageDraw.Draw(im)
    # Torso / suit shoulders
    dr.ellipse([16, 96, 104, 168], fill=(64 + (seed * 7) % 30, 72, 92))
    # Head / skin oval
    dr.ellipse([34, 28, 86, 94], fill=(224, 192 - (seed * 5) % 18, 170))
    # Hair cap
    dr.pieslice([33, 24, 87, 74], start=180, end=360, fill=(52, 48, 46))
    blurred = im.filter(ImageFilter.GaussianBlur(radius=4.2))
    return _jpeg_bytes(blurred, quality=82)


def _make_high_grad_figure_jpeg(seed: int) -> io.BytesIO:
    """Synthesize a crisp opaque figure/photo (`grad_vis >= 6.0`)."""
    rng = np.random.default_rng(seed)
    arr = rng.integers(25, 240, size=(160, 220, 3), dtype=np.uint8)
    return _jpeg_bytes(Image.fromarray(arr), quality=90)


def _make_outlined_curve_sp_xml(
    shape_id: int,
    name: str,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
    *,
    no_fill: bool = False,
) -> ET._Element:
    """Build a `<p:sp>` with `<a:custGeom>` containing 36 closed glyph-contour subpaths."""
    sp = ET.Element(f"{{{P_NS}}}sp")
    nv = ET.SubElement(sp, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(shape_id), name=name)
    ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")

    sp_pr = ET.SubElement(sp, f"{{{P_NS}}}spPr")
    xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(x_pt * EMU_PER_PT)), y=str(int(y_pt * EMU_PER_PT)))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(w_pt * EMU_PER_PT)), cy=str(int(h_pt * EMU_PER_PT)))

    cg = ET.SubElement(sp_pr, f"{{{A_NS}}}custGeom")
    ET.SubElement(cg, f"{{{A_NS}}}avLst")
    ET.SubElement(cg, f"{{{A_NS}}}gdLst")
    ET.SubElement(cg, f"{{{A_NS}}}ahLst")
    ET.SubElement(cg, f"{{{A_NS}}}cxnLst")
    ET.SubElement(cg, f"{{{A_NS}}}rect", l="l", t="t", r="r", b="b")
    pl = ET.SubElement(cg, f"{{{A_NS}}}pathLst")
    path_el = ET.SubElement(pl, f"{{{A_NS}}}path", w="3600", h="400")
    for idx in range(36):
        ox = idx * 95
        mv = ET.SubElement(path_el, f"{{{A_NS}}}moveTo")
        ET.SubElement(mv, f"{{{A_NS}}}pt", x=str(ox), y="40")
        for lx, ly in ((ox + 60, 40), (ox + 60, 320), (ox, 320)):
            ln = ET.SubElement(path_el, f"{{{A_NS}}}lnTo")
            ET.SubElement(ln, f"{{{A_NS}}}pt", x=str(lx), y=str(ly))
        ET.SubElement(path_el, f"{{{A_NS}}}close")

    if no_fill:
        ET.SubElement(sp_pr, f"{{{A_NS}}}noFill")
    else:
        sf = ET.SubElement(sp_pr, f"{{{A_NS}}}solidFill")
        ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val="D4AF37")

    tx = ET.SubElement(sp, f"{{{P_NS}}}txBody")
    ET.SubElement(tx, f"{{{A_NS}}}bodyPr")
    ET.SubElement(tx, f"{{{A_NS}}}lstStyle")
    ET.SubElement(tx, f"{{{A_NS}}}p")
    return sp


def test_sync_groups_strict_safety_fence_blocks_all_forbidden_patterns(tmp_path: Path) -> None:
    """Requirement 1: Enforce all 4 sync_groups fences while preserving valid inner edge-band <=15pt running labels."""
    prs = _new_prs()
    blank = prs.slide_layouts[6]

    # Slide 1: Cover (must NEVER enter sync_groups even if y<=34pt and pt<=15pt)
    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 40, 14, 220, 22, "中国国际创新大赛专项", 12.0)
    _add_textbox(s1, 60, 180, 520, 72, "灵犀农智多光谱巡检平台", 44.0, bold=True)

    # Slide 2: TOC without word '目录' (Case 02 S02: 6 duplicate items + shared label with S5)
    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 40, 14, 160, 22, "核心技术专题", 12.0)
    for i in range(6):
        _add_textbox(s2, 60 + i * 140, 120, 120, 28, "章节模块占位", 13.0)

    # Slide 3: Section divider (must NEVER enter sync_groups even when attached post-extraction)
    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 40, 14, 160, 22, "过渡页顶角标签", 12.0)
    _add_textbox(s3, 760, 14, 140, 20, "保密技术汇报", 11.0)
    _add_textbox(s3, 120, 200, 80, 60, "02", 42.0, bold=True)
    _add_textbox(s3, 220, 210, 420, 48, "核心系统架构", 32.0, bold=True)

    # Slide 4: Inner content slide A
    s4 = prs.slides.add_slide(blank)
    # Valid top-edge & bottom-edge running small labels (1x per slide, y<=34 or y>=504, pt<=15)
    _add_textbox(s4, 760, 14, 140, 20, "保密技术汇报", 11.0)
    _add_textbox(s4, 60, 512, 180, 18, "智慧农业实验室年度报告", 10.5)
    # Forbidden: chapter/ordinal prefixes in top edge band (Case 13/16/18)
    _add_textbox(s4, 40, 14, 180, 24, "01 研究背景", 13.0)
    _add_textbox(s4, 230, 14, 180, 24, "一、对齐痛点", 13.0)
    _add_textbox(s4, 420, 14, 160, 24, "第一篇章", 13.0)
    _add_textbox(s4, 590, 14, 150, 24, "PART 01 概述", 13.0)
    # Forbidden: font > 15pt in top edge band
    _add_textbox(s4, 40, 24, 220, 32, "大字页眉主标题", 18.0, bold=True)
    # Forbidden: outside edge band (y=75pt, between 34 and 504)
    _add_textbox(s4, 60, 75, 240, 24, "非边缘带重复导语", 12.0)
    # Forbidden: repeated >=2 times on same slide (Case 02 S07 timeline nodes)
    _add_textbox(s4, 80, 16, 120, 20, "同页重复里程碑", 11.0)
    _add_textbox(s4, 210, 16, 120, 20, "同页重复里程碑", 11.0)
    # Forbidden: card_body repeated across slides
    _add_textbox(s4, 60, 220, 380, 90, "承载着亿万农民对美好生活的期盼与向往，构建全天候监测闭环。", 12.0)

    # Slide 5: Inner content slide B
    s5 = prs.slides.add_slide(blank)
    _add_textbox(s5, 760, 14, 140, 20, "保密技术汇报", 11.0)
    _add_textbox(s5, 60, 512, 180, 18, "智慧农业实验室年度报告", 10.5)
    _add_textbox(s5, 40, 14, 160, 22, "核心技术专题", 12.0)  # Shared only with Slide 2 (TOC) -> must not sync!
    _add_textbox(s5, 210, 14, 160, 22, "过渡页顶角标签", 12.0)  # Shared only with Slide 3 (divider) -> must not sync!
    _add_textbox(s5, 40, 18, 180, 24, "01 研究背景", 13.0)
    _add_textbox(s5, 230, 18, 180, 24, "一、对齐痛点", 13.0)
    _add_textbox(s5, 420, 18, 160, 24, "第一篇章", 13.0)
    _add_textbox(s5, 590, 18, 150, 24, "PART 01 概述", 13.0)
    _add_textbox(s5, 40, 24, 220, 32, "大字页眉主标题", 18.0, bold=True)
    _add_textbox(s5, 60, 75, 240, 24, "非边缘带重复导语", 12.0)
    _add_textbox(s5, 80, 16, 120, 20, "同页重复里程碑", 11.0)
    _add_textbox(s5, 60, 220, 380, 90, "承载着亿万农民对美好生活的期盼与向往，构建全天候监测闭环。", 12.0)
    _add_textbox(s5, 60, 340, 120, 28, "章节模块占位", 13.0)

    # Slide 6: Closing (must NEVER enter sync_groups)
    s6 = prs.slides.add_slide(blank)
    _add_textbox(s6, 40, 14, 220, 22, "中国国际创新大赛专项", 12.0)
    _add_textbox(s6, 760, 14, 140, 20, "保密技术汇报", 11.0)
    _add_textbox(s6, 240, 210, 480, 80, "感谢聆听", 48.0, bold=True)

    pptx_p = tmp_path / "sync_fence.pptx"
    prs.save(pptx_p)

    # Simulate cli.py flow: extract_slot_contract first without slide_scenes, then attach slide_scenes before build_spec_template
    contract = extract_slot_contract(pptx_p)
    contract["slide_scenes"] = [
        {"slide": 1, "target_scene": "cover"},
        {"slide": 2, "target_scene": "toc"},
        {"slide": 3, "target_scene": "section_divider"},
        {"slide": 4, "target_scene": "pain_points"},
        {"slide": 5, "target_scene": "tech_architecture"},
        {"slide": 6, "target_scene": "closing"},
    ]
    spec_tpl = build_spec_template(contract)

    synced_samples = {grp["sample_text"] for grp in contract["sync_groups"]}
    assert synced_samples == {"保密技术汇报", "智慧农业实验室年度报告"}
    for grp in contract["sync_groups"]:
        assert grp["slide_span"] == [4, 5]
        assert len(grp["occurrences"]) == 2
    assert len(spec_tpl["sync_groups"]) == 2


def test_monotonic_section_divider_numbering_across_formats(tmp_path: Path) -> None:
    """Requirement 2: Multi section_divider slides auto-renumber monotonically preserving zero-padding and prefixes."""
    # Subcase A: Case 20 scrambled bare digits '2' -> '5' -> '3' become '1', '2', '3'
    prs_a = _new_prs()
    blank = prs_a.slide_layouts[6]
    _add_textbox(prs_a.slides.add_slide(blank), 60, 180, 500, 70, "Mamba 架构精读", 42.0)
    _add_textbox(prs_a.slides.add_slide(blank), 60, 40, 140, 44, "目录", 32.0)
    for donor_digit, ch_title in (("2", "背景与痛点"), ("5", "选择性状态空间"), ("3", "实验与对比")):
        sd = prs_a.slides.add_slide(blank)
        _add_textbox(sd, 120, 180, 70, 64, donor_digit, 48.0, bold=True)
        _add_textbox(sd, 210, 192, 420, 48, ch_title, 30.0, bold=True)
        sc = prs_a.slides.add_slide(blank)
        _add_textbox(sc, 60, 32, 360, 40, f"{ch_title}详情", 24.0)
    _add_textbox(prs_a.slides.add_slide(blank), 240, 210, 480, 80, "感谢聆听", 48.0)

    p_a = tmp_path / "dividers_bare.pptx"
    prs_a.save(p_a)
    c_a = extract_slot_contract(p_a)
    c_a["slide_scenes"] = [
        {"slide": 1, "target_scene": "cover"},
        {"slide": 2, "target_scene": "toc"},
        {"slide": 3, "target_scene": "section_divider"},
        {"slide": 4, "target_scene": "pain_points"},
        {"slide": 5, "target_scene": "section_divider"},
        {"slide": 6, "target_scene": "tech_architecture"},
        {"slide": 7, "target_scene": "section_divider"},
        {"slide": 8, "target_scene": "experimental_results"},
        {"slide": 9, "target_scene": "closing"},
    ]
    tpl_a = build_spec_template(c_a)
    assert "1" in tpl_a["slides"]["3"]["slots"].values()
    assert "2" in tpl_a["slides"]["5"]["slots"].values()
    assert "3" in tpl_a["slides"]["7"]["slots"].values()

    # Subcase B: Zero-padded '04', '02', '07' -> '01', '02', '03' AND 'PART 03', 'PART 08' -> 'PART 01', 'PART 02'
    prs_b = _new_prs()
    blank_b = prs_b.slide_layouts[6]
    _add_textbox(prs_b.slides.add_slide(blank_b), 60, 180, 500, 70, "封面标题", 42.0)
    for zp in ("04", "02", "07"):
        sd = prs_b.slides.add_slide(blank_b)
        _add_textbox(sd, 120, 180, 90, 64, zp, 44.0, bold=True)
        _add_textbox(sd, 230, 192, 360, 48, "章节主题", 28.0, bold=True)
    p_b = tmp_path / "dividers_zp.pptx"
    prs_b.save(p_b)
    c_b = extract_slot_contract(p_b)
    c_b["slide_scenes"] = [
        {"slide": 1, "target_scene": "cover"},
        {"slide": 2, "target_scene": "section_divider"},
        {"slide": 3, "target_scene": "section_divider"},
        {"slide": 4, "target_scene": "section_divider"},
    ]
    tpl_b = build_spec_template(c_b)
    assert "01" in tpl_b["slides"]["2"]["slots"].values()
    assert "02" in tpl_b["slides"]["3"]["slots"].values()
    assert "03" in tpl_b["slides"]["4"]["slots"].values()

    prs_c = _new_prs()
    blank_c = prs_c.slide_layouts[6]
    _add_textbox(prs_c.slides.add_slide(blank_c), 60, 180, 500, 70, "封面标题", 42.0)
    for pt_lbl in ("PART 03", "PART 06"):
        sd = prs_c.slides.add_slide(blank_c)
        _add_textbox(sd, 120, 180, 160, 54, pt_lbl, 32.0, bold=True)
        _add_textbox(sd, 300, 190, 360, 44, "篇章标题", 28.0, bold=True)
    p_c = tmp_path / "dividers_part.pptx"
    prs_c.save(p_c)
    c_c = extract_slot_contract(p_c)
    c_c["slide_scenes"] = [
        {"slide": 1, "target_scene": "cover"},
        {"slide": 2, "target_scene": "section_divider"},
        {"slide": 3, "target_scene": "section_divider"},
    ]
    tpl_c = build_spec_template(c_c)
    assert "PART 01" in tpl_c["slides"]["2"]["slots"].values()
    assert "PART 02" in tpl_c["slides"]["3"]["slots"].values()


def test_outlined_curve_banner_no_gibberish_and_closing_or_overlap_hidden(tmp_path: Path) -> None:
    """Requirement 3a: Outlined curve banners never emit '转曲副标题文本文本...' and auto-hide on closing/overlap."""
    prs = _new_prs()
    blank = prs.slide_layouts[6]

    # Slide 1: Cover with clean convertible outlined curve subtitle banner + stroke-only noFill wave (must ignore wave)
    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 80, 150, 520, 72, "智造织云柔性供应链", 44.0, bold=True)
    s1._element.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree").append(
        _make_outlined_curve_sp_xml(701, "CoverCurveBanner", 80.0, 250.0, 360.0, 28.0, no_fill=False)
    )
    s1._element.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree").append(
        _make_outlined_curve_sp_xml(702, "WireframeWaveDecor", 80.0, 310.0, 420.0, 26.0, no_fill=True)
    )

    # Slide 2: Inner slide where an outlined curve banner overlaps a real editable text box (Case 10 S04 double-render)
    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 60, 32, 320, 40, "行业痛点剖析", 26.0, bold=True)
    _add_textbox(s2, 120, 440, 520, 30, "真实可编辑底部标语层", 16.0)
    s2._element.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree").append(
        _make_outlined_curve_sp_xml(703, "ShadowCurveDup", 122.0, 442.0, 516.0, 28.0, no_fill=False)
    )

    # Slide 3: Closing slide with an outlined curve banner (Case 10 S12 -> must auto-hide, never leak!)
    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 240, 200, 480, 80, "感谢聆听", 52.0, bold=True)
    s3._element.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree").append(
        _make_outlined_curve_sp_xml(704, "ClosingDonorCurve", 250.0, 320.0, 460.0, 30.0, no_fill=False)
    )

    pptx_p = tmp_path / "curve_banners.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    spec_tpl = build_spec_template(contract, contract_path=None)
    contract_dump = str(contract)
    tpl_dump = str(spec_tpl)
    assert "转曲副标题" not in contract_dump
    assert "文本文本" not in contract_dump
    assert "转曲副标题" not in tpl_dump
    assert "文本文本" not in tpl_dump
    assert contract["sync_groups"] == []

    # Wireframe noFill curve ignored -> Slide 1 has only 2 slots (main title + 1 clean curve banner)
    assert len(contract["slides"][0]["slots"]) == 2
    s1_banner_sid = [s["slot_id"] for s in contract["slides"][0]["slots"] if s.get("is_outlined_curve_banner")][0]
    banner_prompt = spec_tpl["slides"]["1"]["slots"][s1_banner_sid]
    assert strip_slot_template_prefix(banner_prompt) == ""

    # Slide 2 overlapping curve banner & Slide 3 closing curve banner are both in hide_slots
    s2_banner_sid = [s["slot_id"] for s in contract["slides"][1]["slots"] if s.get("is_outlined_curve_banner")][0]
    assert s2_banner_sid in spec_tpl["slides"]["2"]["hide_slots"]
    assert s2_banner_sid not in spec_tpl["slides"]["2"]["slots"]

    s3_banner_sid = [s["slot_id"] for s in contract["slides"][2]["slots"] if s.get("is_outlined_curve_banner")][0]
    assert s3_banner_sid in spec_tpl["slides"]["3"]["hide_slots"]
    assert s3_banner_sid not in spec_tpl["slides"]["3"]["slots"]

    # Verify rewrite_deck_in_place leaves zero leaked text even if spec_tpl is applied untouched, and writes clean subtitle when filled
    out_pptx = tmp_path / "curve_rewritten.pptx"
    spec_run = dict(spec_tpl)
    spec_run["contract"] = contract
    rewrite_deck_in_place(pptx_p, spec_run, out_pptx)
    after_untouched = extract_slot_contract(out_pptx)
    assert "转曲" not in str(after_untouched)
    assert "副标题" not in str(after_untouched)

    out_filled_pptx = tmp_path / "curve_filled.pptx"
    spec_filled = dict(spec_tpl)
    spec_filled["contract"] = contract
    spec_filled["slides"] = {
        **spec_tpl["slides"],
        "1": {
            **spec_tpl["slides"]["1"],
            "slots": {
                **spec_tpl["slides"]["1"]["slots"],
                s1_banner_sid: "AI视觉验布与小单快反排产引擎",
            },
        },
    }
    rewrite_deck_in_place(pptx_p, spec_filled, out_filled_pptx)
    after_filled = extract_slot_contract(out_filled_pptx)
    s1_texts = [s["text"] for s in after_filled["slides"][0]["slots"]]
    assert "AI视觉验布与小单快反排产引擎" in s1_texts


def test_dead_solid_placeholders_detected_without_flagging_text_cards_or_dark_chrome(tmp_path: Path) -> None:
    """Requirement 3b: Detect empty #00B0F0 / #FFC000 dead solid rectangles while sparing text-hosting cards & dark fills."""
    prs = _new_prs()
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 60, 28, 360, 42, "多模态辅助诊断架构", 26.0, bold=True)

    # 1. Dead bright-cyan (#00B0F0) empty placeholder rectangle (Case 06)
    cyan_dead = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(60), Pt(120), Pt(240), Pt(160))
    cyan_dead.name = "DeadCyanBox"
    cyan_dead.fill.solid()
    cyan_dead.fill.fore_color.rgb = RGBColor(0x00, 0xB0, 0xF0)

    # 2. Dead pure-yellow (#FFC000) empty placeholder rounded rectangle (Case 05 / Case 08)
    yellow_dead = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(330), Pt(120), Pt(240), Pt(160))
    yellow_dead.name = "DeadYellowBox"
    yellow_dead.fill.solid()
    yellow_dead.fill.fore_color.rgb = RGBColor(0xFF, 0xC0, 0x00)

    # 3. Bright-cyan card that HOSTS a kept text slot -> must NOT be flagged as dead placeholder
    cyan_card = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(600), Pt(120), Pt(260), Pt(160))
    cyan_card.name = "HostedTextCyanCard"
    cyan_card.fill.solid()
    cyan_card.fill.fore_color.rgb = RGBColor(0x00, 0xB0, 0xF0)
    _add_textbox(s1, 620, 150, 220, 80, "承载真实正文内容的亮青色卡片底板", 16.0)

    # 4. Dark navy (#0D1F44) empty card frame -> low brightness value, must NOT be flagged
    dark_card = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(60), Pt(320), Pt(240), Pt(140))
    dark_card.name = "DarkNavyPanel"
    dark_card.fill.solid()
    dark_card.fill.fore_color.rgb = RGBColor(0x0D, 0x1F, 0x44)

    # 5. Full-width top header bar (#00B0F0, 960x54pt at y=0) -> chrome strip, must NOT be flagged
    top_bar = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(0), Pt(0), Pt(960), Pt(54))
    top_bar.name = "FullWidthTopHeader"
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = RGBColor(0x00, 0xB0, 0xF0)

    pptx_p = tmp_path / "dead_solids.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    dead = contract["slides"][0]["dead_solid_placeholders"]
    by_name = {d["shape_name"]: d for d in dead}
    assert set(by_name.keys()) == {"DeadCyanBox", "DeadYellowBox"}
    assert by_name["DeadCyanBox"]["fill_hex"] == "#00B0F0"
    assert by_name["DeadYellowBox"]["fill_hex"] == "#FFC000"
    for item in dead:
        assert {"shape_name", "dom_z", "box_pt", "fill_hex"} <= set(item.keys())
        assert isinstance(item["dom_z"], int)
        assert len(item["box_pt"]) == 4


def test_blurred_donor_portrait_row_and_avatar_placeholder_slots_auto_hidden(tmp_path: Path) -> None:
    """Requirement 3c: >=3 aligned blurred portraits promote to donor_portrait_or_badge & default_hide_pics; avatar text hides."""
    prs = _new_prs()
    blank = prs.slide_layouts[6]

    # Slide 1: Cover with legitimate '指导老师：李四教授' metadata (must remain editable on cover!)
    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 60, 170, 560, 70, "双向Transformer预训练语言模型", 40.0, bold=True)
    _add_textbox(s1, 60, 320, 360, 28, "汇报人：张三   指导老师：李四教授", 15.0)

    # Slide 2: TOC
    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 60, 40, 160, 44, "目录", 32.0, bold=True)

    # Slide 3: Case 12 S04 inner slide with avatar placeholder text slots ('照片占位', '专家头像', '指导老师')
    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 60, 28, 320, 40, "模型总体架构设计", 24.0, bold=True)
    _add_textbox(s3, 60, 120, 110, 140, "照片占位 / 专家头像", 12.0)
    _add_textbox(s3, 190, 120, 110, 140, "指导老师", 12.0)
    _add_textbox(s3, 340, 130, 480, 120, "采用多层双向自注意力编码器联合优化掩码语言模型与下一句预测目标。", 14.0)

    # Slide 4: Case 17 S08 inner slide with 6 aligned blurred donor professor portraits (1.0 <= grad_vis < 4.2)
    s4 = prs.slides.add_slide(blank)
    _add_textbox(s4, 60, 28, 320, 40, "GLUE 基准全面对比", 24.0, bold=True)
    for idx_p in range(6):
        s4.shapes.add_picture(
            _make_blurred_portrait_jpeg(idx_p),
            Pt(64.0 + idx_p * 138.0),
            Pt(110.0),
            Pt(68.0),
            Pt(86.0),
        )

    # Slide 5: Closing
    s5 = prs.slides.add_slide(blank)
    _add_textbox(s5, 240, 210, 480, 80, "感谢聆听", 48.0, bold=True)

    pptx_p = tmp_path / "portraits_and_avatars.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    contract["mode"] = "scientific"

    # Verify all 6 blurred portraits actually had 0.9 <= grad_vis < 4.2 and promoted to donor_portrait_or_badge
    s4_pics = contract["slides"][3]["replaceable_pics"]
    assert len(s4_pics) == 6
    for p_item in s4_pics:
        assert 0.9 <= p_item["grad_vis"] < 4.2, p_item
        assert p_item["role"] == "content_photo"
        assert p_item.get("sub_role") == "donor_portrait_or_badge"

    spec_tpl = build_spec_template(contract)
    # Cover advisor credit line remains editable
    s1_vals = " ".join(str(v) for v in spec_tpl["slides"]["1"]["slots"].values())
    # The slot stays (not hidden); the template's sample names (张三 / 李四) are never echoed back: the value is a
    # must-fill marker naming the credit fields.
    credit_sid = next(x["slot_id"] for x in contract["slides"][0]["slots"] if "指导老师" in x["text"])
    assert credit_sid in spec_tpl["slides"]["1"]["slots"]
    assert credit_sid not in (spec_tpl["slides"]["1"].get("hide_slots") or [])
    assert "<必填：" in s1_vals and "指导老师" in s1_vals and "李四" not in s1_vals

    # Slide 3 avatar placeholder text boxes are auto-hidden
    s3_sid_by_txt = {s["text"]: s["slot_id"] for s in contract["slides"][2]["slots"]}
    s3_hidden = set(spec_tpl["slides"]["3"].get("hide_slots") or [])
    assert s3_sid_by_txt["照片占位 / 专家头像"] in s3_hidden
    assert s3_sid_by_txt["指导老师"] in s3_hidden
    assert s3_sid_by_txt["模型总体架构设计"] in spec_tpl["slides"]["3"]["slots"]

    # Slide 4 blurred portraits are all in hide_pics and omitted from required_visuals / pics
    assert spec_tpl["slides"]["4"]["hide_pics"] == [0, 1, 2, 3, 4, 5]
    assert "pics" not in spec_tpl["slides"]["4"]
    assert [rv for rv in spec_tpl["required_visuals"] if rv["slide"] == 4] == []


def test_scientific_mode_image_over_body_text_collision_default_hidden(tmp_path: Path) -> None:
    """Requirement 4: In scientific mode, content_photo overlapping card_body (orig_u>=14) by >=22% auto-hides."""
    prs = _new_prs()
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 60, 180, 520, 70, "ResNet 残差网络深度汇报", 42.0, bold=True)

    # Slide 2 reproduces Case 13/19 S05 (绿色-重点项目结题答辩 p5): 2 wide card_body boxes + 6 overlapping photos + 1 clean side figure
    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 33, 18, 360, 40, "残差学习核心机制剖析", 24.0, bold=True)
    _add_textbox(
        s2,
        33.2,
        121.3,
        432.8,
        172.0,
        "恒等快捷连接机制：通过跨层恒等映射直接反传梯度信号，彻底消除深层卷积网络退化难题。",
        14.0,
    )
    _add_textbox(
        s2,
        496.6,
        121.3,
        432.8,
        172.0,
        "瓶颈残差模块设计：利用1x1降维与升维卷积包裹3x3空间卷积，大幅压缩计算复杂度与显存占用。",
        14.0,
    )
    # 3 photos overlapping left card_body + 3 photos overlapping right card_body
    overlap_boxes = [
        (42.9, 207.1, 90.0, 82.3),
        (145.0, 207.1, 165.0, 82.7),
        (322.5, 207.1, 135.3, 82.4),
        (504.3, 209.1, 111.2, 83.6),
        (622.0, 209.5, 168.0, 83.2),
        (798.5, 209.4, 125.1, 83.3),
    ]
    for idx_o, (px, py, pw, ph) in enumerate(overlap_boxes):
        s2.shapes.add_picture(_make_high_grad_figure_jpeg(20 + idx_o), Pt(px), Pt(py), Pt(pw), Pt(ph))
    # Pic 6: Clean non-overlapping paper figure slot in bottom band
    s2.shapes.add_picture(_make_high_grad_figure_jpeg(99), Pt(330.0), Pt(330.0), Pt(300.0), Pt(175.0))

    pptx_p = tmp_path / "sci_body_collision.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    contract["mode"] = "scientific"
    spec_sci = build_spec_template(contract)

    assert spec_sci["slides"]["2"]["hide_pics"] == [0, 1, 2, 3, 4, 5]
    assert set(spec_sci["slides"]["2"]["pics"].keys()) == {"6"}
    s2_reqs = [rv["pic_idx"] for rv in spec_sci["required_visuals"] if rv["slide"] == 2]
    assert s2_reqs == [6]


def test_overlapping_char_clusters_strict_exclusivity_and_shadow_absorption() -> None:
    """Requirement 5a: Overlapping merged_title layers & shadow single-char glyphs collapse into 1 mutually exclusive cluster."""
    # Reproduce Case 09 S01 (01-蒲公英教育 p1):
    # - s01_t00: isolated extra outline single-char '蒲' overlapping glyph 0
    # - Primary 5-char layer: '蒲','公','英','教','育'
    # - Offset shadow 4-char layer: '公','英','教','育' overlapping >= 35%
    slots = [
        {"slot_id": "s01_t00", "box_pt": [78.0, 148.0, 74.0, 84.0], "max_pt": 58.0, "text": "蒲"},
    ]
    for i, ch in enumerate(["蒲", "公", "英", "教", "育"]):
        slots.append({
            "slot_id": f"s01_t{i * 2 + 1:02d}",
            "box_pt": [80.0 + i * 76.0, 150.0, 72.0, 82.0],
            "max_pt": 60.0,
            "text": ch,
        })
    for i, ch in enumerate(["公", "英", "教", "育"], start=1):
        slots.append({
            "slot_id": f"s01_t{i * 2:02d}",
            "box_pt": [83.0 + i * 76.0, 153.0, 72.0, 82.0],
            "max_pt": 58.0,
            "text": ch,
        })
    slots.append({
        "slot_id": "s01_t20",
        "box_pt": [80.0, 262.0, 400.0, 32.0],
        "max_pt": 18.0,
        "text": "面向听障儿童的智能语音可视化平台",
    })

    clusters = detect_char_clusters(slots, slide_idx=1, total_slides=8, target_scene="cover")
    assert len(clusters) == 1
    cl = clusters[0]
    assert cl["cluster_kind"] == "merged_title"
    assert cl["combined_text"] == "蒲公英教育"
    assert len(cl["member_slot_ids"]) == 5

    # Every single-char calligraphy/shadow slot belongs to this 1 cluster (1 lead + 9 followers)
    all_single_ids = {s["slot_id"] for s in slots if s["slot_id"] != "s01_t20"}
    cluster_all_ids = {cl["lead_slot_id"]} | set(cl["member_slot_ids"]) | set(cl["follower_slot_ids"])
    assert cluster_all_ids == all_single_ids
    assert cl["lead_slot_id"] not in cl["follower_slot_ids"]

    # Verify spec_template exposes ONLY ONE lead slot for the entire 3-layer calligraphy stack
    spec_tpl = build_spec_template({
        "slide_size_pt": [960.0, 540.0],
        "slide_scenes": [{"slide": 1, "target_scene": "cover"}],
        "slides": [{"slide": 1, "slots": slots, "char_clusters": clusters}],
    })
    s1_slots_tpl = spec_tpl["slides"]["1"]["slots"]
    assert set(s1_slots_tpl.keys()) == {cl["lead_slot_id"], "s01_t20"}

    # Verify both 8-char merge AND exact 5-char distribute cleanly remove absorbed shadow layers
    sp_boxes = {s["slot_id"]: tuple(s["box_pt"]) for s in slots}
    plan_merge = resolve_cluster_rewrite_plan(clusters, {cl["lead_slot_id"]: "声纹筑梦听障康复"}, set(), sp_boxes)
    assert plan_merge["cluster_actions"][0]["action"] == "merge"
    assert plan_merge["auto_remove_slot_ids"] == (all_single_ids - {cl["lead_slot_id"]})

    plan_dist = resolve_cluster_rewrite_plan(clusters, {cl["lead_slot_id"]: "声纹筑梦云"}, set(), sp_boxes)
    assert plan_dist["cluster_actions"][0]["action"] == "distribute"
    expected_shadows = all_single_ids - set(cl["member_slot_ids"])
    assert plan_dist["auto_remove_slot_ids"] == expected_shadows


def test_vertical_text_detection_and_height_based_budget(tmp_path: Path) -> None:
    """Requirement 5b: <a:bodyPr vert='vert|eaVert|wordArtVert'> and w<=36,h>=90 set is_vertical=True & use h for budget."""
    prs = _new_prs()
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 60, 180, 500, 70, "柔性纺织智能制造", 42.0, bold=True)

    # Slide 2: TOC with eaVert 'CONTENT' + vert '汇报目录' + wordArtVert banner + 3 narrow-tall (w=28, h=190) TOC banners
    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 36, 120, 102, 274, "CONTENT", 28.0, bold=True, vert="eaVert")
    _add_textbox(s2, 150, 120, 52, 210, "汇报目录", 26.0, bold=True, vert="vert")
    _add_textbox(s2, 240, 130, 44, 195, "产业痛点", 18.0, bold=True, vert="wordArtVert")
    for idx_b, lbl in enumerate(("技术架构", "核心算法", "商业闭环")):
        # Geometry-inferred narrow-tall vertical boxes without explicit vert attribute (w=28 <= 36, h=195 >= 90)
        _add_textbox(s2, 340 + idx_b * 120, 130, 28, 195, lbl, 18.0, bold=True)

    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 240, 210, 480, 80, "感谢聆听", 48.0, bold=True)

    pptx_p = tmp_path / "vertical_toc.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    assert contract["slides"][0]["slots"][0]["is_vertical"] is False

    s2_by_txt = {s["text"]: s for s in contract["slides"][1]["slots"]}
    for v_txt in ("CONTENT", "汇报目录", "产业痛点", "技术架构", "核心算法", "商业闭环"):
        assert s2_by_txt[v_txt]["is_vertical"] is True, s2_by_txt[v_txt]

    spec_tpl = build_spec_template(contract)
    s2_tpl_slots = spec_tpl["slides"]["2"]["slots"]
    assert s2_tpl_slots[s2_by_txt["CONTENT"]["slot_id"]] == "CONTENT"

    for item_txt in ("产业痛点", "技术架构", "核心算法", "商业闭环"):
        prompt_str = s2_tpl_slots[s2_by_txt[item_txt]["slot_id"]]
        m_cap = re.search(r"1行<=(\d+)字\]", prompt_str)
        assert m_cap is not None, prompt_str
        cap_chars = int(m_cap.group(1))
        # Height is 195pt at 18pt font -> must NEVER miscompute as 1行<=1字; expects >= 5 chars
        assert cap_chars >= 5, prompt_str


def test_v05_owned_files_have_zero_middle_dots() -> None:
    """Hard rule verification: zero forbidden middle-dot characters in owned files."""
    repo_root = Path(__file__).resolve().parents[1]
    owned = [
        repo_root / "src" / "openppt" / "rewriter" / "slot_contract.py",
        repo_root / "src" / "openppt" / "rewriter" / "char_clusters.py",
        Path(__file__).resolve(),
    ]
    for fp in owned:
        content = fp.read_text(encoding="utf-8")
        assert chr(0xB7) not in content, f"Forbidden middle dot U+00B7 in {fp}"
        assert chr(0x30FB) not in content, f"Forbidden middle dot U+30FB in {fp}"

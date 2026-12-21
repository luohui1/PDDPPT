"""v0.5 regression tests for the 5 major quality_scorer / auditor blind spots and 20-case audit patterns."""
from __future__ import annotations

import io
import json
from pathlib import Path
from typing import Any
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Inches, Pt
import pytest

from openppt.cli import main as cli_main
from openppt.critic.auditor import audit_pptx, audit_slide_visuals, inspect_package_visual_risks
from openppt.critic.quality_scorer import score_presentation
from openppt.ooxml.package import A_NS, P_NS, R_NS
from openppt.rewriter import extract_slot_contract

REPO_ROOT = Path(__file__).resolve().parents[1]
OUTPUTS_ROOT = REPO_ROOT.parent / "outputs"
CACHE_TEMPLATES_ROOT = REPO_ROOT.parent / ".cache" / "openppt" / "hf_scientific" / "templates"


def _new_deck() -> tuple[Presentation, Any]:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs, prs.slide_layouts[6]


def _set_bg(slide: Any, hex_rgb: str) -> None:
    csld = slide._element.find(f"{{{P_NS}}}cSld")
    old = csld.find(f"{{{P_NS}}}bg")
    if old is not None:
        csld.remove(old)
    bg = ET.Element(f"{{{P_NS}}}bg")
    bg_pr = ET.SubElement(bg, f"{{{P_NS}}}bgPr")
    sf = ET.SubElement(bg_pr, f"{{{A_NS}}}solidFill")
    ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hex_rgb.lstrip("#").upper())
    ET.SubElement(bg_pr, f"{{{A_NS}}}effectLst")
    csld.insert(0, bg)


def _add_tb(
    slide: Any,
    text: str,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    *,
    pt: float = 18.0,
    rgb: tuple[int, int, int] | None = (20, 30, 50),
    scheme_val: str | None = None,
    no_fill: bool = True,
) -> Any:
    tb = slide.shapes.add_textbox(Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in))
    tb.text_frame.word_wrap = True
    if no_fill:
        sp_pr = tb._element.find(f"{{{P_NS}}}spPr")
        for tag in ("solidFill", "gradFill", "noFill"):
            old = sp_pr.find(f"{{{A_NS}}}{tag}")
            if old is not None:
                sp_pr.remove(old)
        ET.SubElement(sp_pr, f"{{{A_NS}}}noFill")
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(pt)
    if scheme_val is not None:
        rpr = run._r.get_or_add_rPr()
        for old_sf in list(rpr.findall(f"{{{A_NS}}}solidFill")):
            rpr.remove(old_sf)
        sf = ET.Element(f"{{{A_NS}}}solidFill")
        ET.SubElement(sf, f"{{{A_NS}}}schemeClr", val=scheme_val)
        rpr.insert(0, sf)
    elif rgb is not None:
        run.font.color.rgb = RGBColor(*rgb)
    return tb


def _make_textured_figure_png(path: Path, seed: int = 1, size: tuple[int, int] = (480, 320)) -> Path:
    rng = np.random.default_rng(seed)
    im = Image.new("RGBA", size, (255, 255, 255, 255))
    dr = ImageDraw.Draw(im)
    dr.rectangle([24, 20, size[0] - 20, size[1] - 24], outline=(20, 20, 20, 255), width=3)
    for k in range(6):
        pts = [(30 + step * 65, int(40 + (size[1] - 80) * rng.random())) for step in range(7)]
        dr.line(pts, fill=(int(30 + 35 * k), int(60 + 20 * k), int(180 - 20 * k), 255), width=4)
    for gx in range(60, size[0] - 30, 55):
        dr.line([(gx, 24), (gx, size[1] - 26)], fill=(180, 185, 195, 255), width=1)
    im.save(path)
    return path


def _make_crest_emblem_png(path: Path) -> Path:
    im = Image.new("RGBA", (180, 180), (0, 0, 0, 0))
    dr = ImageDraw.Draw(im)
    dr.ellipse([10, 10, 170, 170], outline=(165, 28, 48, 255), width=10)
    dr.ellipse([34, 34, 146, 146], outline=(165, 28, 48, 255), width=5)
    for deg_i in range(0, 360, 20):
        x1 = int(90 + 62 * np.cos(np.deg2rad(deg_i)))
        y1 = int(90 + 62 * np.sin(np.deg2rad(deg_i)))
        x2 = int(90 + 76 * np.cos(np.deg2rad(deg_i)))
        y2 = int(90 + 76 * np.sin(np.deg2rad(deg_i)))
        dr.line([(x1, y1), (x2, y2)], fill=(165, 28, 48, 255), width=3)
    dr.polygon([(90, 48), (122, 118), (58, 118)], fill=(165, 28, 48, 255))
    im.save(path)
    return path


def test_hard_issues_parity_across_standalone_score_audit_and_rewrite(tmp_path: Path) -> None:
    """Requirement 1: Standalone `openppt score` & `openppt audit` detect `duplicate_lazy_reuse` & `omitted_content_photo`."""
    prs, blank = _new_deck()
    fig_a = _make_textured_figure_png(tmp_path / "fig_a.png", seed=11)
    fig_b = _make_textured_figure_png(tmp_path / "fig_b.png", seed=22)

    s1 = prs.slides.add_slide(blank)
    _set_bg(s1, "FFFFFF")
    _add_tb(s1, "深度学习视觉基准研究", 1.0, 2.2, 9.0, 1.2, pt=36)

    s2 = prs.slides.add_slide(blank)
    _set_bg(s2, "FFFFFF")
    _add_tb(s2, "1 实验结果对比", 0.6, 0.4, 6.0, 0.7, pt=24)
    # Two distinct picture slots lazily reusing the exact same paper figure (Case 13/15/19 pattern)
    s2.shapes.add_picture(str(fig_a), Inches(0.8), Inches(1.6), width=Inches(4.2), height=Inches(2.8))
    s2.shapes.add_picture(str(fig_a.parent / "fig_a.png"), Inches(5.6), Inches(1.6), width=Inches(4.2), height=Inches(2.8))

    s3 = prs.slides.add_slide(blank)
    _set_bg(s3, "FFFFFF")
    _add_tb(s3, "2 消融分析", 0.6, 0.4, 6.0, 0.7, pt=24)
    # Unreplaced donor photo slot (will remain untouched as omitted_content_photo when contract is passed)
    s3.shapes.add_picture(str(fig_b), Inches(1.0), Inches(1.8), width=Inches(4.5), height=Inches(3.0))

    s4 = prs.slides.add_slide(blank)
    _set_bg(s4, "FFFFFF")
    _add_tb(s4, "感谢各位专家指导", 2.0, 2.8, 8.0, 1.2, pt=34)

    raw_p = tmp_path / "dup_and_omitted.pptx"
    prs.save(str(raw_p))

    # Simulate rewritten media naming on Slide 2 (`openppt_rw_1.png`, `openppt_rw_2.png`) while Slide 3 remains donor `image2.png`
    with zipfile.ZipFile(str(raw_p), "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist() if not n.endswith("/")}
    contract = extract_slot_contract(raw_p)
    contract["mode"] = "scientific"

    fig_a_bytes = fig_a.read_bytes()
    zmap["ppt/media/openppt_rw_1.png"] = fig_a_bytes
    zmap["ppt/media/openppt_rw_2.png"] = fig_a_bytes
    s2_rels = ET.fromstring(zmap["ppt/slides/_rels/slide2.xml.rels"])
    img_rels = [r for r in s2_rels if r.get("Type", "").endswith("/image")]
    img_rels[0].set("Target", "../media/openppt_rw_1.png")
    if len(img_rels) == 1:
        # python-pptx deduplicates identical blobs to 1 rId; split second <p:pic> to rIdDup2 -> openppt_rw_2.png
        ET.SubElement(
            s2_rels,
            img_rels[0].tag,
            Id="rIdDup2",
            Type=img_rels[0].get("Type", ""),
            Target="../media/openppt_rw_2.png",
        )
        s2_rt = ET.fromstring(zmap["ppt/slides/slide2.xml"])
        pics_s2 = s2_rt.findall(f".//{{{P_NS}}}pic")
        pics_s2[1].find(f".//{{{A_NS}}}blip").set(f"{{{R_NS}}}embed", "rIdDup2")
        zmap["ppt/slides/slide2.xml"] = ET.tostring(s2_rt, xml_declaration=True, encoding="UTF-8", standalone="yes")
    else:
        img_rels[1].set("Target", "../media/openppt_rw_2.png")
    zmap["ppt/slides/_rels/slide2.xml.rels"] = ET.tostring(s2_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")

    rewritten_p = tmp_path / "rewritten_dup.pptx"
    with zipfile.ZipFile(str(rewritten_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    # 1) Without contract: package dHash still catches duplicate_lazy_reuse and triggers 8.5 cap!
    vis_no_contract = audit_slide_visuals(rewritten_p, contract=None)
    assert any(e["type"] == "duplicate_lazy_reuse" for e in vis_no_contract["errors"])
    sc_no_contract = score_presentation(rewritten_p, mode="scientific")
    assert sc_no_contract["hard_issues"] >= 1
    assert sc_no_contract["pass_gate"] is False
    assert any(c["cap"] == 8.5 for c in sc_no_contract["triggered_caps"])
    assert any(it["code"] == "duplicate_lazy_reuse" for it in sc_no_contract["dimensions"]["visual_data_craft"]["items"])

    # 2) With contract: catches BOTH duplicate_lazy_reuse AND omitted_content_photo (6.5 + 8.5 caps)
    sc_with_contract = score_presentation(rewritten_p, contract=contract, mode="scientific")
    assert sc_with_contract["hard_issues"] >= 2
    assert sc_with_contract["pass_gate"] is False
    assert sc_with_contract["score"] <= 6.5
    caps_with = {c["cap"] for c in sc_with_contract["triggered_caps"]}
    assert 8.5 in caps_with and 6.5 in caps_with

    # 3) `audit_pptx` & `openppt score` CLI parity: hard issues -> blocked -> exit 2, the same code rewrite gives
    au_rep = audit_pptx(rewritten_p, mode="scientific", contract=contract)
    assert au_rep["hard_issues"] >= 2
    assert cli_main(["score", str(rewritten_p), "--mode", "scientific"]) == 2


def test_blindspot1_invisible_large_text_white_on_white_and_dark_on_dark_caps_6_5(tmp_path: Path) -> None:
    """Requirement 2: `sz >= 18pt` text with true local contrast `< 1.45:1` deducts `-1.5` and triggers `6.5` cap."""
    # Case A: White `<a:schemeClr val="bg1"/>` 60pt closing headline on default `#FFFFFF` white slide (Case 15 S09 / Case 19 S03)
    prs_w, blank_w = _new_deck()
    s1 = prs_w.slides.add_slide(blank_w)
    _add_tb(s1, "正常深色封面主标题", 1.0, 2.0, 9.0, 1.2, pt=36, rgb=(15, 35, 75))
    s2 = prs_w.slides.add_slide(blank_w)
    # Intentionally omit `_set_bg` so background traces slide -> layout -> master -> #FFFFFF default white
    _add_tb(s2, "感谢聆听 敬请专家批评指正", 1.5, 2.5, 10.0, 1.4, pt=60, rgb=None, scheme_val="bg1")
    white_on_white_p = tmp_path / "white_on_white.pptx"
    prs_w.save(str(white_on_white_p))

    sc_w = score_presentation(white_on_white_p, mode="scientific")
    assert sc_w["score"] <= 6.5
    assert sc_w["pass_gate"] is False
    assert any(c["cap"] == 6.5 for c in sc_w["triggered_caps"])
    pol_items_w = sc_w["dimensions"]["polarity_contrast"]["items"]
    assert any(it["code"] == "invisible_large_text" and it["points"] == -1.5 for it in pol_items_w)

    # Case B: Near-black `#0A1410` 44pt closing headline over dark green `#092218` backdrop image (Case 01 S09)
    prs_d, blank_d = _new_deck()
    sd1 = prs_d.slides.add_slide(blank_d)
    _set_bg(sd1, "092218")
    _add_tb(sd1, "蔚蓝深潜智能装备汇报", 1.0, 2.0, 9.0, 1.2, pt=36, rgb=(240, 250, 245))

    sd2 = prs_d.slides.add_slide(blank_d)
    dark_bg_png = tmp_path / "dark_green_stage.png"
    im_dark = Image.new("RGB", (960, 540), (9, 34, 24))
    # Add a small center golden glint like Case 01 S09 to verify 5-point glyph median ignores tiny lens flares
    ImageDraw.Draw(im_dark).ellipse([474, 244, 486, 256], fill=(255, 240, 120))
    im_dark.save(dark_bg_png)
    sd2.shapes.add_picture(str(dark_bg_png), Inches(0), Inches(0), width=Inches(13.333), height=Inches(7.5))
    _add_tb(sd2, "蔚蓝深潜", 3.2, 2.2, 7.0, 1.5, pt=54, rgb=(10, 20, 16))
    dark_on_dark_p = tmp_path / "dark_on_dark.pptx"
    prs_d.save(str(dark_on_dark_p))

    sc_d = score_presentation(dark_on_dark_p, mode="flagship_3d")
    assert sc_d["score"] <= 6.5
    assert sc_d["pass_gate"] is False
    assert any(c["cap"] == 6.5 for c in sc_d["triggered_caps"])
    pol_items_d = sc_d["dimensions"]["polarity_contrast"]["items"]
    assert any(it["code"] == "invisible_large_text" and it["points"] == -1.5 for it in pol_items_d)


def test_blindspot2_cross_deck_mixing_left_navbar_drop_and_centered_emblems(tmp_path: Path) -> None:
    """Requirement 3: `unique_deck_count > 1`, dropped left navbar, centered top-band crests & seal watermarks."""
    prs, blank = _new_deck()
    crest_png = _make_crest_emblem_png(tmp_path / "donor_crest.png")

    # S1: Cover with centered top-band university emblem (`x ~ 440pt, y = 40pt, w = 54pt, h = 54pt`)
    s1 = prs.slides.add_slide(blank)
    _set_bg(s1, "FFFFFF")
    s1.shapes.add_picture(str(crest_png), Inches(6.1), Inches(0.55), width=Inches(0.75), height=Inches(0.75))
    _add_tb(s1, "跨母版与居中校徽检测测试", 1.5, 2.4, 10.0, 1.2, pt=36)

    # S2: TOC
    s2 = prs.slides.add_slide(blank)
    _set_bg(s2, "FFFFFF")
    _add_tb(s2, "目录", 1.0, 0.6, 3.0, 0.8, pt=30)
    _add_tb(s2, "01 核心架构", 2.0, 1.8, 5.0, 0.6, pt=20)
    _add_tb(s2, "02 实验评估", 2.0, 2.7, 5.0, 0.6, pt=20)

    # S3: Anchor content slide WITH left resident navigation bar (x=0, w=126pt, h=540pt)
    s3 = prs.slides.add_slide(blank)
    _set_bg(s3, "FFFFFF")
    nav3 = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.0), Inches(1.75), Inches(7.5))
    nav3.fill.solid()
    nav3.fill.fore_color.rgb = RGBColor(16, 108, 74)
    _add_tb(s3, "1 核心架构设计", 2.2, 0.5, 8.0, 0.7, pt=24)
    _add_tb(s3, "片上缓存分块注意力计算路径", 2.2, 1.8, 8.0, 1.2, pt=16)

    # S4: Borrowed donor content slide MISSING the left navigation bar!
    s4 = prs.slides.add_slide(blank)
    _set_bg(s4, "FFFFFF")
    _add_tb(s4, "2 实验结果分析", 0.8, 0.5, 8.0, 0.7, pt=24)
    _add_tb(s4, "不同序列长度下的吞吐加速比", 0.8, 1.8, 8.0, 1.2, pt=16)

    # S5: Anchor content slide WITH left resident navigation bar
    s5 = prs.slides.add_slide(blank)
    _set_bg(s5, "FFFFFF")
    nav5 = s5.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.0), Inches(1.75), Inches(7.5))
    nav5.fill.solid()
    nav5.fill.fore_color.rgb = RGBColor(16, 108, 74)
    _add_tb(s5, "3 总结与展望", 2.2, 0.5, 8.0, 0.7, pt=24)
    _add_tb(s5, "硬件感知精确注意力机制总结", 2.2, 1.8, 8.0, 1.2, pt=16)

    # S6: Closing slide with faded giant circular seal watermark (Case 14 S08 pattern)
    s6 = prs.slides.add_slide(blank)
    _set_bg(s6, "FFFFFF")
    seal_png = tmp_path / "faded_seal.png"
    im_seal = Image.new("RGBA", (600, 600), (0, 0, 0, 0))
    dr_s = ImageDraw.Draw(im_seal)
    dr_s.ellipse([30, 30, 570, 570], outline=(110, 40, 130, 28), width=26)
    dr_s.ellipse([110, 110, 490, 490], outline=(110, 40, 130, 24), width=14)
    im_seal.save(seal_png)
    s6.shapes.add_picture(str(seal_png), Inches(0.6), Inches(0.3), width=Inches(6.8), height=Inches(6.8))
    _add_tb(s6, "感谢各位专家评审", 4.5, 3.0, 7.0, 1.2, pt=36)

    mixed_p = tmp_path / "mixed_navbar_emblem.pptx"
    prs.save(str(mixed_p))

    # 1) Standalone WITHOUT contract: must still detect left-navbar drop (-1.0) AND bookend crest/seal (-1.5 + 7.5 cap)!
    sc_standalone = score_presentation(mixed_p, mode="scientific")
    tp_codes = {it["code"]: it["points"] for it in sc_standalone["dimensions"]["template_purity"]["items"]}
    assert tp_codes.get("inconsistent_navigation_bar") == -1.0
    assert tp_codes.get("persistent_corner_logo") == -1.5
    assert any("--max-donors 0" in act for act in sc_standalone["repair_actions"])
    assert any(c["cap"] == 7.5 for c in sc_standalone["triggered_caps"])
    assert sc_standalone["score"] <= 7.5
    assert sc_standalone["pass_gate"] is False

    # 2) With 3-deck contract: must add `-1.6` (`2 * -0.8`) `cross_template_splice` and 3-deck 7.5 cap!
    contract_3 = {
        "mode": "scientific",
        "custom_user_template": False,
        "slide_scenes": [
            {"slide": 1, "target_scene": "cover", "deck_name": "Deck_A"},
            {"slide": 2, "target_scene": "toc", "deck_name": "Deck_A"},
            {"slide": 3, "target_scene": "pain_points", "deck_name": "Deck_A"},
            {"slide": 4, "target_scene": "experimental_results", "deck_name": "Deck_B"},
            {"slide": 5, "target_scene": "case_impact", "deck_name": "Deck_A"},
            {"slide": 6, "target_scene": "closing", "deck_name": "Deck_C"},
        ],
    }
    sc_3decks = score_presentation(mixed_p, contract=contract_3, mode="scientific")
    tp_items_3 = sc_3decks["dimensions"]["template_purity"]["items"]
    assert any(it["code"] == "cross_template_splice" and it["points"] == -1.6 for it in tp_items_3)
    assert any(c["cap"] == 7.5 and "3 套" in c["reason"] for c in sc_3decks["triggered_caps"])


def test_blindspot3_dead_color_block_crushed_37col_gantt_and_figure_under_text_cap_6_5(tmp_path: Path) -> None:
    """Requirement 4: `#00B0F0`/`#FFC000` dead blocks, 37-col crushed Gantt tables, and textured figures under noFill text."""
    # A) Solid bright cyan `#00B0F0` dead placeholder rectangle (Case 06 S05)
    prs_blk, blank = _new_deck()
    s1 = prs_blk.slides.add_slide(blank)
    _set_bg(s1, "0D2244")
    _add_tb(s1, "多模态辅助诊断平台", 0.8, 0.5, 8.0, 0.8, pt=28, rgb=(255, 255, 255))
    dead_rect = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.2), Inches(2.0), Inches(3.2), Inches(2.4))
    dead_rect.fill.solid()
    dead_rect.fill.fore_color.rgb = RGBColor(0x00, 0xB0, 0xF0)
    # Normal colored card carrying upper text MUST NOT be flagged as dead block
    live_card = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(6.0), Inches(2.0), Inches(3.2), Inches(2.4))
    live_card.fill.solid()
    live_card.fill.fore_color.rgb = RGBColor(0xFF, 0xC0, 0x00)
    _add_tb(s1, "承载正常上层文本的黄底卡片", 6.2, 2.6, 2.8, 1.0, pt=18, rgb=(15, 15, 15))
    dead_p = tmp_path / "dead_cyan_block.pptx"
    prs_blk.save(str(dead_p))

    risks_blk = [r for r in inspect_package_visual_risks(dead_p) if r["type"] == "dead_color_block"]
    assert len(risks_blk) == 1
    assert risks_blk[0]["fill_hex"] == "00B0F0"
    sc_blk = score_presentation(dead_p, mode="flagship_3d")
    assert sc_blk["score"] <= 6.5
    assert any(it["code"] == "dead_color_block" and it["points"] == -1.0 for it in sc_blk["dimensions"]["scene_structure"]["items"])
    assert any(c["cap"] == 6.5 for c in sc_blk["triggered_caps"])

    # B) 37-column Gantt wide table with 5 crushed data columns on the left (Case 15 S07 / Case 20 S08)
    prs_tbl, blank_t = _new_deck()
    st1 = prs_tbl.slides.add_slide(blank_t)
    _set_bg(st1, "FFFFFF")
    _add_tb(st1, "3.2 主流大模型基准对比", 0.8, 0.4, 8.0, 0.7, pt=24)
    tbl = st1.shapes.add_table(4, 37, Inches(0.6), Inches(1.6), Inches(12.0), Inches(3.8)).table
    rows_data = [
        ["模型", "参数", "MMLU", "GSM8K", "HumanEval"],
        ["Chinchilla", "70B", "67.5", "58.4", "42.1"],
        ["LLaMA-13B", "13B", "46.9", "17.8", "15.8"],
        ["LLaMA-65B", "65B", "63.4", "50.9", "23.7"],
    ]
    for r_i, row_vals in enumerate(rows_data):
        for c_i, val in enumerate(row_vals):
            tbl.cell(r_i, c_i).text = val
    gantt_p = tmp_path / "crushed_37col_gantt.pptx"
    prs_tbl.save(str(gantt_p))

    sc_tbl = score_presentation(gantt_p, mode="scientific")
    assert sc_tbl["score"] <= 6.5
    assert any(it["code"] == "crushed_or_gantt_table" and it["points"] == -1.2 for it in sc_tbl["dimensions"]["typography_collision"]["items"])
    assert any(c["cap"] == 6.5 for c in sc_tbl["triggered_caps"])

    # C) High-texture paper figure UNDERNEATH (`z_pic < z_txt`) a `<a:noFill/>` body text box on light academic slide
    prs_occ, blank_o = _new_deck()
    so1 = prs_occ.slides.add_slide(blank_o)
    _set_bg(so1, "FFFFFF")
    _add_tb(so1, "机制 1 分块在线注意力重缩放", 0.6, 0.4, 8.0, 0.7, pt=24)
    fig_plot = _make_textured_figure_png(tmp_path / "paper_plot.png", seed=99)
    # Add picture FIRST (lower Z-order) and unfilled >=10-char body text SECOND (higher Z-order)
    so1.shapes.add_picture(str(fig_plot), Inches(1.2), Inches(2.0), width=Inches(4.4), height=Inches(2.6))
    _add_tb(
        so1,
        "将键值矩阵按片上缓存容量切块加载并维护块级最大值统计量实现精确注意力计算",
        1.0,
        1.8,
        5.0,
        2.4,
        pt=16,
        rgb=(20, 20, 20),
        no_fill=True,
    )
    occ_p = tmp_path / "under_pic_collides_nofill_text.pptx"
    prs_occ.save(str(occ_p))

    sc_occ = score_presentation(occ_p, mode="scientific")
    assert sc_occ["score"] <= 6.5
    assert any(it["code"] == "picture_occludes_text" for it in sc_occ["dimensions"]["typography_collision"]["items"])
    assert any(c["cap"] == 6.5 for c in sc_occ["triggered_caps"])


def test_blindspot4_fake_divider_diagram_toc_divider_jump_and_vertical_overflow(tmp_path: Path) -> None:
    """Requirement 5: Fake section_divider, flowchart-as-TOC, 2->5->3 divider jumps, and vertical/rotated text calibration."""
    prs, blank = _new_deck()

    # S1: Cover
    s1 = prs.slides.add_slide(blank)
    _set_bg(s1, "FFFFFF")
    _add_tb(s1, "选择性状态空间线性序列建模", 1.0, 2.2, 10.0, 1.2, pt=34)

    # S2: Flowchart diagram misused as TOC (>=10 compact node boxes + >=5 connector arrows, Case 20 S02)
    s2 = prs.slides.add_slide(blank)
    _set_bg(s2, "FFFFFF")
    _add_tb(s2, "汇报目录与核心脉络总览", 2.5, 0.3, 8.0, 0.7, pt=26)
    node_boxes = []
    for i in range(11):
        nx = 0.8 + (i % 4) * 3.0
        ny = 1.4 + (i // 4) * 1.6
        sh_n = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(nx), Inches(ny), Inches(1.9), Inches(0.8))
        sh_n.text = f"0{i + 1} 模块节点" if i < 6 else f"状态方程 h_{i}"
        node_boxes.append((nx, ny))
    for i in range(6):
        cxn = s2.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT,
            Inches(node_boxes[i][0] + 1.9),
            Inches(node_boxes[i][1] + 0.4),
            Inches(node_boxes[i + 1][0]),
            Inches(node_boxes[i + 1][1] + 0.4),
        )
        # Arrowheads: since v0.6.1 a TOC-titled page 2/3 counts only arrow / routed connectors as a flowchart
        # (plain straight rules are native TOC dividers), so the misused flowchart carries real arrows.
        ln_el = cxn.line._get_or_add_ln()
        ln_el.append(ln_el.makeelement(f"{{{A_NS}}}tailEnd", {"type": "triangle"}))

    # S3: Fake section_divider #1 with table + standalone number '2'
    s3 = prs.slides.add_slide(blank)
    _set_bg(s3, "FFFFFF")
    _add_tb(s3, "2", 0.8, 0.5, 1.0, 1.0, pt=44)
    _add_tb(s3, "背景痛点与硬件瓶颈", 2.0, 0.6, 7.0, 0.8, pt=26)
    tb3 = s3.shapes.add_table(3, 3, Inches(1.0), Inches(2.0), Inches(9.0), Inches(2.8)).table
    tb3.cell(0, 0).text = "经费科目"
    tb3.cell(0, 1).text = "预算额"
    tb3.cell(0, 2).text = "占比"

    # S4: Content slide WITH vertical `eaVert` "CONTENT" & 90-deg rotated short label (must produce ZERO overflow!)
    s4 = prs.slides.add_slide(blank)
    _set_bg(s4, "FFFFFF")
    _add_tb(s4, "1.1 选择性扫描机理", 0.8, 0.4, 7.0, 0.7, pt=24)
    v_tb = _add_tb(s4, "CONTENT", 0.5, 1.2, 2.1, 5.6, pt=80)
    v_tb._element.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr").set("vert", "eaVert")
    r_tb = _add_tb(s4, "研究痛点", 3.0, 1.4, 0.7, 2.6, pt=24)
    r_tb._element.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm").set("rot", "5400000")

    # S5: Section divider #2 jumping to '5'
    s5 = prs.slides.add_slide(blank)
    _set_bg(s5, "FFFFFF")
    _add_tb(s5, "5", 1.2, 2.2, 1.4, 1.2, pt=52)
    _add_tb(s5, "实验评测与长序列扩展", 2.8, 2.4, 7.5, 1.0, pt=28)

    # S6: Section divider #3 jumping backwards to '3' (`2 -> 5 -> 3`, Case 20)
    s6 = prs.slides.add_slide(blank)
    _set_bg(s6, "FFFFFF")
    _add_tb(s6, "3", 1.2, 2.2, 1.4, 1.2, pt=52)
    _add_tb(s6, "总结与未来演进", 2.8, 2.4, 7.5, 1.0, pt=28)

    # S7: Closing
    s7 = prs.slides.add_slide(blank)
    _set_bg(s7, "FFFFFF")
    _add_tb(s7, "感谢聆听", 3.0, 2.8, 7.0, 1.2, pt=36)

    struct_p = tmp_path / "fake_div_diagram_toc_jump.pptx"
    prs.save(str(struct_p))

    au_rep = audit_pptx(struct_p, mode="scientific")
    s4_overflows = [ov for ov in au_rep["overflow_issues"] if ov["slide"] == 4]
    assert s4_overflows == [], f"Vertical/rotated labels on S4 must not false-overflow, got {s4_overflows}"

    contract_struct = {
        "mode": "scientific",
        "custom_user_template": False,
        "slide_scenes": [
            {"slide": 1, "target_scene": "cover", "deck_name": "AnchorOrange"},
            {"slide": 2, "target_scene": "toc", "deck_name": "AnchorOrange"},
            {"slide": 3, "target_scene": "section_divider", "deck_name": "AnchorOrange"},
            {"slide": 4, "target_scene": "pain_points", "deck_name": "AnchorOrange"},
            {"slide": 5, "target_scene": "section_divider", "deck_name": "AnchorOrange"},
            {"slide": 6, "target_scene": "section_divider", "deck_name": "AnchorOrange"},
            {"slide": 7, "target_scene": "closing", "deck_name": "AnchorOrange"},
        ],
    }
    sc_st = score_presentation(struct_p, contract=contract_struct, mode="scientific")
    ss_items = sc_st["dimensions"]["scene_structure"]["items"]
    ss_codes = {it["code"]: it["points"] for it in ss_items}
    assert ss_codes.get("diagram_or_data_as_toc") == -0.8
    assert ss_codes.get("fake_section_divider") == -0.6
    assert ss_codes.get("divider_number_disorder") == -0.6
    assert sc_st["dimensions"]["scene_structure"]["raw_deduction"] <= -2.0


@pytest.mark.skipif(not OUTPUTS_ROOT.is_dir(), reason="Local benchmark outputs directory not present")
def test_real_benchmarks_and_20case_cached_templates_verification(tmp_path: Path) -> None:
    """Verify golden `case3_user_edrive_nsfc` stays >= 9.4 while real 20-case cached defect templates are caught."""
    from openppt.assembler import compose_pure_ooxml

    nsfc_dir = OUTPUTS_ROOT / "custom_tpl_subagent_eval" / "case3_user_edrive_nsfc"
    if (nsfc_dir / "final.pptx").is_file():
        c_nsfc = json.loads((nsfc_dir / "contract.json").read_text(encoding="utf-8"))
        assert inspect_package_visual_risks(nsfc_dir / "final.pptx") == []
        sc_nsfc = score_presentation(
            nsfc_dir / "final.pptx",
            contract=c_nsfc,
            render_dir=nsfc_dir / "renders",
            mode="scientific",
        )
        assert sc_nsfc["score"] >= 9.4, f"Golden user NSFC deck must stay >= 9.4, got {sc_nsfc}"
        assert sc_nsfc["tier"] == "direct_ship"
        assert sc_nsfc["pass_gate"] is True
        assert sc_nsfc["triggered_caps"] == []

    # Real Case 18 S02 (`紫色-重点项目结题答辩` p2) + Case 18 closing (`B-201紫色` p29) + Case 14 closing (`OD3-清华紫` p19)
    p_case18_tpl = CACHE_TEMPLATES_ROOT / "重点项目结题答辩PPT" / "紫色-重点项目结题答辩.pptx"
    if p_case18_tpl.is_file():
        sub18 = tmp_path / "case18_s1_s2.pptx"
        compose_pure_ooxml(
            {
                "mode": "scientific",
                "anchor_pptx": str(p_case18_tpl),
                "sequence": [
                    {"src": str(p_case18_tpl), "slide": 1, "orig_p": 1, "source_role": "anchor", "target_scene": "cover"},
                    {"src": str(p_case18_tpl), "slide": 2, "orig_p": 2, "source_role": "anchor", "target_scene": "toc"},
                ],
            },
            sub18,
        )
        au18 = audit_pptx(sub18, mode="scientific")
        s2_ovs = [ov for ov in au18["overflow_issues"] if ov["slide"] == 2]
        assert s2_ovs == [], f"Expected 0 false overflows on Case 18 S02 template, got {s2_ovs}"

    p_b201_green = CACHE_TEMPLATES_ROOT / "文献汇报ppt1" / "B-201绿色左侧导航栏组会文献汇报 PPT 模板.pptx"
    if p_b201_green.is_file():
        from openppt.critic.quality_scorer import _detect_persistent_corner_logo_bleed
        from openppt.ooxml.package import Package

        b201_bleeds = _detect_persistent_corner_logo_bleed(Package(p_b201_green.read_bytes()))
        assert any(b.get("source") == "top_band_vector_crest" for b in b201_bleeds), b201_bleeds
        sc_b201 = score_presentation(
            p_b201_green,
            rewrite_result={"audit": {"hard_issues": 0}, "visual_audit": {"visual_issues": 0, "errors": []}},
            mode="scientific",
        )
        assert any(c["cap"] == 7.5 for c in sc_b201["triggered_caps"]), sc_b201["triggered_caps"]

    p_od3_tsinghua = CACHE_TEMPLATES_ROOT / "论文答辩汇报" / "开题答辩PPT" / "OD3-上导航栏开题答辩PPT模版（清华紫）.pptx"
    if p_od3_tsinghua.is_file():
        from openppt.critic.quality_scorer import _detect_persistent_corner_logo_bleed
        from openppt.ooxml.package import Package

        od3_bleeds = _detect_persistent_corner_logo_bleed(Package(p_od3_tsinghua.read_bytes()))
        assert any(b.get("source") == "faded_seal_watermark" for b in od3_bleeds), od3_bleeds
        sc_od3 = score_presentation(
            p_od3_tsinghua,
            rewrite_result={"audit": {"hard_issues": 0}, "visual_audit": {"visual_issues": 0, "errors": []}},
            mode="scientific",
        )
        assert any(c["cap"] == 7.5 for c in sc_od3["triggered_caps"]), sc_od3["triggered_caps"]


def test_page_logic_missing_divider_toc_mismatch_and_narrative_inversion(tmp_path: Path) -> None:
    """Verify TOC-vs-divider count mismatch, X.Y missing section_divider, and narrative order inversion."""
    prs, blank = _new_deck()
    # S01: cover
    s1 = prs.slides.add_slide(blank)
    _add_tb(s1, "项目汇报标题", 1.5, 2.5, 8.0, 1.2, pt=32.0)
    # S02: TOC with 4 chapters (Part 1 .. Part 4)
    s2 = prs.slides.add_slide(blank)
    _add_tb(s2, "目录", 1.0, 0.5, 3.0, 0.7, pt=26.0)
    for idx_ch, name_ch in enumerate(["Part 1 痛点剖析", "Part 2 核心方法", "Part 3 实验验证", "Part 4 研究计划"], start=1):
        _add_tb(s2, name_ch, 1.5, 1.2 + idx_ch * 0.9, 6.0, 0.6, pt=18.0)
    # S03: Chapter 1 divider
    s3 = prs.slides.add_slide(blank)
    _add_tb(s3, "01", 1.5, 2.4, 1.5, 1.0, pt=44.0)
    _add_tb(s3, "痛点剖析", 3.2, 2.5, 5.0, 0.9, pt=28.0)
    # S04: 1.1 Tech/method
    s4 = prs.slides.add_slide(blank)
    _add_tb(s4, "1.1 核心技术架构", 0.7, 0.4, 5.0, 0.6, pt=22.0)
    _add_tb(s4, "端到端多模态感知与闭环规划模型设计细节。", 0.8, 1.6, 8.0, 2.0, pt=15.0)
    # S05: market_charts sandwiched between tech_architecture (S04) and experimental_results (S06)
    s5 = prs.slides.add_slide(blank)
    _add_tb(s5, "1.2 市场规模预测", 0.7, 0.4, 5.0, 0.6, pt=22.0)
    _add_tb(s5, "2026-2030 年复合增长率达 34.5%。", 0.8, 1.6, 8.0, 2.0, pt=15.0)
    # S06: 1.3 Experimental validation
    s6 = prs.slides.add_slide(blank)
    _add_tb(s6, "1.3 实验基准验证", 0.7, 0.4, 5.0, 0.6, pt=22.0)
    _add_tb(s6, "主实验在三组公开基准上均显著超越基线。", 0.8, 1.6, 8.0, 2.0, pt=15.0)
    # S07: Chapter 2 divider
    s7 = prs.slides.add_slide(blank)
    _add_tb(s7, "02", 1.5, 2.4, 1.5, 1.0, pt=44.0)
    _add_tb(s7, "方案对标", 3.2, 2.5, 5.0, 0.9, pt=28.0)
    # S08: 2.1 Comparison
    s8 = prs.slides.add_slide(blank)
    _add_tb(s8, "2.1 多维体系对标", 0.7, 0.4, 5.0, 0.6, pt=22.0)
    _add_tb(s8, "对比四类主流技术路线。", 0.8, 1.6, 8.0, 2.0, pt=15.0)
    # S09: Jumps directly to 3.1 WITHOUT Chapter 3 section_divider!
    s9 = prs.slides.add_slide(blank)
    _add_tb(s9, "3.1 研究进度计划", 0.7, 0.4, 5.0, 0.6, pt=22.0)
    _add_tb(s9, "2026-2029 四年分阶段推进路线。", 0.8, 1.6, 8.0, 2.0, pt=15.0)
    # S10: Closing
    s10 = prs.slides.add_slide(blank)
    _add_tb(s10, "感谢聆听", 2.5, 2.8, 6.0, 1.0, pt=36.0)

    out_p = tmp_path / "logic_defects.pptx"
    prs.save(str(out_p))
    contract = {
        "slide_count": 10,
        "unique_deck_count": 1,
        "slide_scenes": [
            {"slide": 1, "target_scene": "cover", "deck_name": "TestMaster"},
            {"slide": 2, "target_scene": "toc", "deck_name": "TestMaster"},
            {"slide": 3, "target_scene": "section_divider", "deck_name": "TestMaster"},
            {"slide": 4, "target_scene": "tech_architecture", "deck_name": "TestMaster"},
            {"slide": 5, "target_scene": "market_charts", "deck_name": "TestMaster"},
            {"slide": 6, "target_scene": "experimental_results", "deck_name": "TestMaster"},
            {"slide": 7, "target_scene": "section_divider", "deck_name": "TestMaster"},
            {"slide": 8, "target_scene": "comparison_table", "deck_name": "TestMaster"},
            {"slide": 9, "target_scene": "timeline_roadmap", "deck_name": "TestMaster"},
            {"slide": 10, "target_scene": "closing", "deck_name": "TestMaster"},
        ],
    }
    sc = score_presentation(out_p, contract=contract, mode="scientific")
    struct_codes = {it["code"] for it in sc["dimensions"]["scene_structure"]["items"]}
    assert "toc_divider_count_mismatch" in struct_codes, struct_codes
    assert "missing_section_divider" in struct_codes, struct_codes
    assert "narrative_order_inversion" in struct_codes, struct_codes

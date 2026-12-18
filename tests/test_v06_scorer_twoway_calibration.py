"""v0.6 two-way calibration unit tests for quality_scorer, auditor, and visual_qa."""
from __future__ import annotations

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

from openppt.critic.auditor import inspect_package_visual_risks
from openppt.critic.quality_scorer import score_presentation
from openppt.critic.visual_qa import (
    _find_rendered_slide_png,
    _verify_rendered_text_contrast,
    analyze_rendered_slides,
)
from openppt.ooxml.package import A_NS, P_NS, R_NS
from openppt.privacy.sanitizer import sanitize_pptx_file


def _new_deck() -> tuple[Presentation, Any]:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs, prs.slide_layouts[6]


def _save_sanitized_deck(prs: Presentation, path: Path) -> Path:
    """Save `prs` with verified Windows theme fonts and clean docProps/tracking metadata like `openppt assemble`."""
    prs.save(str(path))
    with zipfile.ZipFile(str(path), "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist() if not n.endswith("/")}
    for k, blob in list(zmap.items()):
        if k.startswith("ppt/theme/theme") and k.endswith(".xml"):
            txt = blob.decode("utf-8", errors="ignore")
            txt = txt.replace("Calibri Light", "Arial").replace("Calibri", "Arial")
            zmap[k] = txt.encode("utf-8")
    with zipfile.ZipFile(str(path), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)
    sanitize_pptx_file(path, path, strip_corner_logos=False)
    return path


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
    rgb: tuple[int, int, int] = (20, 32, 56),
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
    run.font.name = "Microsoft YaHei"
    run.font.size = Pt(pt)
    run.font.color.rgb = RGBColor(*rgb)
    return tb


def _make_baked_brand_slogan_png(path: Path) -> Path:
    """Create a high-contrast baked brand logo + multi-stroke slogan bitmap (`CLEAN ANGEL` pattern)."""
    im = Image.new("RGBA", (420, 140), (0, 0, 0, 0))
    dr = ImageDraw.Draw(im)
    # Winged badge icon + crisp vertical/horizontal letter strokes across the banner
    dr.rounded_rectangle([8, 22, 102, 116], radius=16, fill=(14, 150, 215, 255), outline=(255, 255, 255, 255), width=4)
    dr.polygon([(30, 88), (55, 38), (80, 88)], outline=(255, 255, 255, 255), width=4)
    for idx_ch in range(11):
        lx = 122 + idx_ch * 25
        dr.rectangle([lx, 28, lx + 6, 76], fill=(255, 255, 255, 255))
        dr.rectangle([lx, 28, lx + 16, 35], fill=(255, 255, 255, 255))
        if idx_ch % 2 == 0:
            dr.rectangle([lx, 50, lx + 14, 56], fill=(255, 255, 255, 255))
            dr.rectangle([lx + 11, 50, lx + 17, 76], fill=(255, 255, 255, 255))
    # Baked secondary Chinese-like slogan stroke blocks underneath
    for idx_s in range(14):
        sx = 122 + idx_s * 19
        dr.rectangle([sx, 94, sx + 4, 116], fill=(220, 242, 255, 255))
        dr.rectangle([sx + 8, 94, sx + 12, 116], fill=(220, 242, 255, 255))
        dr.rectangle([sx, 102, sx + 13, 106], fill=(220, 242, 255, 255))
    im.save(path)
    return path


def _make_paper_figure_png(path: Path, size: tuple[int, int] = (640, 400), seed: int = 7) -> Path:
    rng = np.random.default_rng(seed)
    im = Image.new("RGB", size, (252, 253, 255))
    dr = ImageDraw.Draw(im)
    dr.rectangle([36, 28, size[0] - 28, size[1] - 36], outline=(24, 34, 52), width=3)
    for k in range(5):
        pts = [(48 + step * 92, int(48 + (size[1] - 96) * rng.random())) for step in range(7)]
        dr.line(pts, fill=(30 + k * 38, 70 + k * 20, 195 - k * 25), width=4)
    im.save(path)
    return path


def test_find_rendered_slide_png_supports_all_common_naming_conventions(tmp_path: Path) -> None:
    rdir = tmp_path / "renders_mixed"
    rdir.mkdir()
    names = ["overview_grid.png", "slide_001.png", "slide_02.png", "slide-03.png", "s04.png", "page_05.png"]
    for nm in names:
        Image.new("RGB", (64, 36), (240, 244, 248)).save(rdir / nm)

    assert _find_rendered_slide_png(rdir, 1) == rdir / "slide_001.png"
    assert _find_rendered_slide_png(rdir, 2) == rdir / "slide_02.png"
    assert _find_rendered_slide_png(rdir, 3) == rdir / "slide-03.png"
    assert _find_rendered_slide_png(rdir, 4) == rdir / "s04.png"
    assert _find_rendered_slide_png(rdir, 5) == rdir / "page_05.png"
    assert _find_rendered_slide_png(rdir, 6) is None


def test_single_master_unified_dark_dividers_do_not_trigger_polarity_bomb(tmp_path: Path) -> None:
    """Requirement 1: Single-master deck with 3 unified dark/accent section_divider slides scores >= 8.8."""
    prs, blank = _new_deck()
    rdir = tmp_path / "swin_renders"
    rdir.mkdir()

    scenes = [
        (1, "cover", "F8FAFC"),
        (2, "toc", "FFFFFF"),
        (3, "section_divider", "1B365D"),
        (4, "pain_points", "FFFFFF"),
        (5, "tech_architecture", "FFFFFF"),
        (6, "section_divider", "1B365D"),
        (7, "experimental_results", "FFFFFF"),
        (8, "comparison_table", "FFFFFF"),
        (9, "section_divider", "1B365D"),
        (10, "case_impact", "FFFFFF"),
        (11, "timeline_roadmap", "FFFFFF"),
        (12, "closing", "F8FAFC"),
    ]
    div_titles = {3: ("01", "研究背景与核心痛点"), 6: ("02", "移位窗口层级架构"), 9: ("03", "视觉基准实验验证")}

    for s_no, sc, bg_hex in scenes:
        sl = prs.slides.add_slide(blank)
        _set_bg(sl, bg_hex)
        rgb_bg = tuple(int(bg_hex[i : i + 2], 16) for i in (0, 2, 4))
        im_r = Image.new("RGB", (960, 540), rgb_bg)
        dr_r = ImageDraw.Draw(im_r)

        if sc == "cover":
            _add_tb(sl, "层级移位窗口视觉架构研究汇报", 1.2, 2.3, 10.5, 1.3, pt=36, rgb=(20, 42, 82))
            dr_r.rectangle([100, 180, 820, 260], fill=(20, 42, 82))
        elif sc == "toc":
            _add_tb(sl, "汇报目录", 0.9, 0.5, 4.0, 0.8, pt=28, rgb=(20, 42, 82))
            _add_tb(sl, "01 研究背景与核心痛点", 1.5, 1.8, 7.5, 0.6, pt=20, rgb=(28, 48, 84))
            _add_tb(sl, "02 移位窗口层级架构", 1.5, 2.7, 7.5, 0.6, pt=20, rgb=(28, 48, 84))
            _add_tb(sl, "03 视觉基准实验验证", 1.5, 3.6, 7.5, 0.6, pt=20, rgb=(28, 48, 84))
            for ry in (140, 210, 280):
                dr_r.rectangle([120, ry, 620, ry + 26], fill=(28, 48, 84))
        elif sc == "section_divider":
            ord_s, ttl_s = div_titles[s_no]
            _add_tb(sl, ord_s, 1.1, 2.2, 1.6, 1.3, pt=64, rgb=(245, 248, 255))
            _add_tb(sl, ttl_s, 3.0, 2.4, 8.2, 1.0, pt=32, rgb=(255, 255, 255))
            dr_r.rectangle([90, 175, 200, 260], fill=(245, 248, 255))
            dr_r.rectangle([230, 195, 760, 245], fill=(255, 255, 255))
        elif sc == "closing":
            _add_tb(sl, "感谢各位专家审阅指正", 2.2, 2.6, 8.5, 1.2, pt=36, rgb=(20, 42, 82))
            dr_r.rectangle([180, 200, 760, 265], fill=(20, 42, 82))
        elif sc == "comparison_table":
            _add_tb(sl, "主流视觉骨干网络性能对标矩阵", 0.8, 0.5, 9.0, 0.7, pt=24, rgb=(20, 42, 82))
            tbl = sl.shapes.add_table(3, 3, Inches(0.9), Inches(1.7), Inches(10.8), Inches(3.2)).table
            for r_i, row_v in enumerate([["模型", "参数量", "Top-1"], ["ViT-B", "86M", "77.9%"], ["Swin-B", "88M", "83.5%"]]):
                for c_i, cell_v in enumerate(row_v):
                    tbl.cell(r_i, c_i).text = cell_v
                    for p_c in tbl.cell(r_i, c_i).text_frame.paragraphs:
                        for r_c in p_c.runs:
                            r_c.font.name = "Microsoft YaHei"
                            r_c.font.size = Pt(15)
                            r_c.font.color.rgb = RGBColor(20, 32, 56)
            dr_r.rectangle([70, 42, 620, 78], fill=(20, 42, 82))
            dr_r.rectangle([70, 130, 860, 420], outline=(40, 80, 140), width=3)
        else:
            _add_tb(sl, f"核心技术与实验分析要点 P{s_no}", 0.8, 0.5, 9.0, 0.7, pt=24, rgb=(20, 42, 82))
            _add_tb(sl, "线性复杂度局部窗口自注意力与跨窗口特征交互机制。", 0.8, 1.7, 10.5, 2.2, pt=16, rgb=(36, 48, 68))
            dr_r.rectangle([70, 42, 620, 78], fill=(20, 42, 82))
            for ry in (135, 215, 295, 375):
                dr_r.rectangle([70, ry, 860, ry + 42], outline=(40, 80, 140), width=3)

        im_r.save(rdir / f"slide_{s_no:03d}.png")

    pptx_p = _save_sanitized_deck(prs, tmp_path / "sci_swin_unified.pptx")
    contract = {
        "mode": "scientific",
        "resolved_style": "nsfc_navy",
        "unique_deck_count": 1,
        "anchor_deck": {"name": "NSFC_Unified_Master"},
        "slide_scenes": [
            {"slide": s_no, "target_scene": sc, "deck_name": "NSFC_Unified_Master", "source_role": "anchor"}
            for s_no, sc, _ in scenes
        ],
    }

    vqa = analyze_rendered_slides(rdir, slide_scenes=contract["slide_scenes"], contract=contract)
    assert not any(w["type"] == "rendered_polarity_outlier" for w in vqa["visual_qa_warnings"]), vqa

    sc_rendered = score_presentation(pptx_p, contract=contract, render_dir=rdir, mode="scientific")
    pol_codes = [it["code"] for it in sc_rendered["dimensions"]["polarity_contrast"]["items"]]
    assert "polarity_white_or_dark_bomb" not in pol_codes
    assert sc_rendered["score"] >= 8.8, sc_rendered
    assert sc_rendered["pass_gate"] is True
    assert sc_rendered["triggered_caps"] == []

    # Standalone OOXML polarity check without render_dir must also exempt the 3 unified dividers
    sc_ooxml = score_presentation(pptx_p, contract=contract, mode="scientific")
    assert "polarity_white_or_dark_bomb" not in [
        it["code"] for it in sc_ooxml["dimensions"]["polarity_contrast"]["items"]
    ]
    assert sc_ooxml["score"] >= 8.8

    # Negative control: accidental dark bomb on a content slide (S05 tech_architecture) MUST still cap at 6.5
    im_bomb = Image.new("RGB", (960, 540), (12, 16, 24))
    ImageDraw.Draw(im_bomb).rectangle([80, 150, 820, 320], outline=(220, 230, 245), width=3)
    im_bomb.save(rdir / "slide_005.png")
    sc_bomb = score_presentation(pptx_p, contract=contract, render_dir=rdir, mode="scientific")
    assert any(
        it["code"] == "polarity_white_or_dark_bomb" and it["slide"] == 5
        for it in sc_bomb["dimensions"]["polarity_contrast"]["items"]
    )
    assert sc_bomb["score"] <= 6.5


def test_custgeom_dark_bbox_with_light_rendered_outer_ring_suppresses_invisible_text_cap(tmp_path: Path) -> None:
    """Requirement 2: `s09` custGeom dark circle bbox with light `#D6E6F4` rendered outer ring does NOT cap at 6.5."""
    prs, blank = _new_deck()
    s1 = prs.slides.add_slide(blank)
    _set_bg(s1, "FFFFFF")
    _add_tb(s1, "现代卷积网络架构演进研究", 1.2, 2.4, 10.0, 1.2, pt=34, rgb=(16, 38, 74))

    s2 = prs.slides.add_slide(blank)
    _set_bg(s2, "FFFFFF")
    _add_tb(s2, "核心模块吞吐与精度分析", 0.8, 0.4, 8.0, 0.7, pt=24, rgb=(16, 38, 74))
    # Backing shape whose XML bounding box covers [200..560, 120..480]pt with dark fill #1F4E79
    ring_sp = s2.shapes.add_shape(MSO_SHAPE.DONUT, Inches(2.78), Inches(1.67), Inches(5.0), Inches(5.0))
    ring_sp.fill.solid()
    ring_sp.fill.fore_color.rgb = RGBColor(0x1F, 0x4E, 0x79)
    # 18pt navy label "吞吐" (#003967) placed inside the shape's outer bbox [465, 168, 72, 34]pt
    _add_tb(s2, "吞吐", 6.46, 2.33, 1.0, 0.48, pt=18, rgb=(0x00, 0x39, 0x67), no_fill=True)
    _add_tb(s2, "大核深度可分离卷积显著降低访存带宽开销。", 0.7, 2.2, 1.9, 2.4, pt=15, rgb=(24, 38, 62))
    _add_tb(s2, "倒置瓶颈结构与层归一化提升推理吞吐与收敛稳定性。", 8.1, 2.2, 4.3, 2.4, pt=15, rgb=(24, 38, 62))

    s3 = prs.slides.add_slide(blank)
    _set_bg(s3, "FFFFFF")
    _add_tb(s3, "感谢聆听", 2.8, 2.6, 7.0, 1.1, pt=34, rgb=(16, 38, 74))

    pptx_p = _save_sanitized_deck(prs, tmp_path / "s09_custgeom_ring.pptx")

    # 1) Without render_dir: XML bbox hit-test sees #003967 on #1F4E79 (~1.36:1 < 1.45:1) -> invisible_large_text
    sc_no_render = score_presentation(pptx_p, mode="scientific")
    assert any(
        it["code"] == "invisible_large_text" for it in sc_no_render["dimensions"]["polarity_contrast"]["items"]
    )
    assert sc_no_render["score"] <= 6.5

    # 2) With rendered PNGs (`s01.png`, `s02.png`, `s03.png`) showing the actual light `#D6E6F4` outer ring behind "吞吐"
    rdir = tmp_path / "s09_renders"
    rdir.mkdir()
    for idx_r in (1, 2, 3):
        im = Image.new("RGB", (1920, 1080), (255, 255, 255))
        dr = ImageDraw.Draw(im)
        dr.rectangle([150, 90, 1100, 145], fill=(16, 38, 74))
        if idx_r == 2:
            # Outer puzzle ring in light gray-blue #D6E6F4, inner core in dark #1F4E79
            dr.ellipse([400, 240, 1120, 960], fill=(0xD6, 0xE6, 0xF4))
            dr.ellipse([540, 380, 880, 720], fill=(0x1F, 0x4E, 0x79))
            # Simulated dark #003967 glyph strokes inside the "吞吐" text box [930..1074, 336..404]px
            dr.rectangle([956, 354, 982, 382], fill=(0x00, 0x39, 0x67))
            dr.rectangle([996, 354, 1022, 382], fill=(0x00, 0x39, 0x67))
            for ry in (300, 460, 620, 780):
                dr.rectangle([1200, ry, 1780, ry + 80], outline=(35, 75, 130), width=4)
        im.save(rdir / f"s{idx_r:02d}.png")

    px_chk = _verify_rendered_text_contrast(rdir, 2, [465.1, 167.8, 72.0, 34.6], (960.0, 540.0), "003967")
    assert px_chk is not None and px_chk["rendered_wcag"] >= 2.8, px_chk

    assert not any(
        r["type"] in ("invisible_large_text", "faint_low_contrast_text")
        for r in inspect_package_visual_risks(pptx_p, render_dir=rdir)
    )
    sc_verified = score_presentation(pptx_p, render_dir=rdir, mode="scientific")
    assert sc_verified["dimensions"]["polarity_contrast"]["items"] == []
    assert not any(c["cap"] == 6.5 for c in sc_verified["triggered_caps"])
    assert sc_verified["score"] >= 9.0
    assert sc_verified["pass_gate"] is True


def test_structural_scene_mismatch_and_cloned_dense_dividers_hard_capped(tmp_path: Path) -> None:
    """Requirement 3: `diagram_or_data_as_toc` / `fake_section_divider` cap <= 7.2; cloned dense dividers cap <= 6.8."""
    # A) Deck with flowchart misused as TOC alone -> must be capped <= 7.2 (pass_gate == False)
    prs_toc, blank = _new_deck()
    s1 = prs_toc.slides.add_slide(blank)
    _set_bg(s1, "FFFFFF")
    _add_tb(s1, "跨海大桥无人机自主巡检系统", 1.2, 2.3, 10.0, 1.2, pt=34)

    s2 = prs_toc.slides.add_slide(blank)
    _set_bg(s2, "FFFFFF")
    _add_tb(s2, "目标客群与业务流向图", 1.0, 0.4, 7.0, 0.7, pt=24)
    nodes = []
    for i in range(11):
        nx, ny = 0.8 + (i % 4) * 2.9, 1.4 + (i // 4) * 1.6
        sh = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(nx), Inches(ny), Inches(1.9), Inches(0.8))
        sh.text = f"客群卡片 {i + 1}"
        nodes.append((nx, ny))
    for i in range(5):
        s2.shapes.add_connector(
            MSO_CONNECTOR.STRAIGHT,
            Inches(nodes[i][0] + 1.9),
            Inches(nodes[i][1] + 0.4),
            Inches(nodes[i + 1][0]),
            Inches(nodes[i + 1][1] + 0.4),
        )

    s3 = prs_toc.slides.add_slide(blank)
    _set_bg(s3, "FFFFFF")
    _add_tb(s3, "核心飞控感知架构", 0.8, 0.5, 8.0, 0.7, pt=24)
    _add_tb(s3, "毫米波雷达与双目视觉融合避障。", 0.8, 1.8, 9.0, 1.6, pt=16)

    s4 = prs_toc.slides.add_slide(blank)
    _set_bg(s4, "FFFFFF")
    _add_tb(s4, "感谢观看", 3.0, 2.6, 6.0, 1.1, pt=34)

    toc_bad_p = tmp_path / "diagram_as_toc.pptx"
    prs_toc.save(str(toc_bad_p))
    contract_toc = {
        "mode": "flagship_3d",
        "unique_deck_count": 1,
        "slide_scenes": [
            {"slide": 1, "target_scene": "cover", "deck_name": "DeckDrone"},
            {"slide": 2, "target_scene": "toc", "deck_name": "DeckDrone"},
            {"slide": 3, "target_scene": "tech_architecture", "deck_name": "DeckDrone"},
            {"slide": 4, "target_scene": "closing", "deck_name": "DeckDrone"},
        ],
    }
    sc_toc = score_presentation(toc_bad_p, contract=contract_toc, mode="flagship_3d")
    assert sc_toc["score"] <= 7.2
    assert sc_toc["pass_gate"] is False
    assert any(c["cap"] == 7.2 for c in sc_toc["triggered_caps"])

    # B) Cloned 16-slot dense fake section_divider slides (s01/s07 pattern) -> cloned_dense_section_divider, cap <= 6.8
    prs_cl, blank_cl = _new_deck()
    rdir_cl = tmp_path / "cloned_div_renders"
    rdir_cl.mkdir()
    cl_scenes = [
        (1, "cover"),
        (2, "toc"),
        (3, "section_divider"),
        (4, "pain_points"),
        (5, "section_divider"),
        (6, "experimental_results"),
        (7, "closing"),
    ]
    for s_no, sc in cl_scenes:
        sl = prs_cl.slides.add_slide(blank_cl)
        _set_bg(sl, "0D1B2A")
        im_c = Image.new("RGB", (960, 540), (13, 27, 42))
        dr_c = ImageDraw.Draw(im_c)
        if sc == "toc":
            _add_tb(sl, "目录", 0.9, 0.5, 3.0, 0.7, pt=28, rgb=(240, 248, 255))
            _add_tb(sl, "01 行业痛点", 1.4, 1.8, 5.0, 0.6, pt=20, rgb=(240, 248, 255))
            _add_tb(sl, "02 实验验证", 1.4, 2.8, 5.0, 0.6, pt=20, rgb=(240, 248, 255))
            dr_c.rectangle([100, 130, 520, 260], outline=(80, 190, 255), width=3)
        elif sc == "section_divider":
            ch_idx = 1 if s_no == 3 else 2
            _add_tb(sl, f"0{ch_idx}", 0.6, 0.4, 1.1, 0.8, pt=32, rgb=(255, 255, 255))
            for k in range(15):
                gx, gy = 0.7 + (k % 5) * 2.45, 1.5 + (k // 5) * 1.75
                _add_tb(sl, f"密集硬件指标槽位 {k + 1}", gx, gy, 2.1, 1.1, pt=13, rgb=(230, 242, 255))
                px0, py0 = int(gx * 72), int(gy * 72)
                dr_c.rectangle([px0, py0, px0 + 145, py0 + 75], outline=(60, 200, 245), width=3)
                dr_c.line([(px0 + 12, py0 + 36), (px0 + 132, py0 + 36)], fill=(220, 240, 255), width=3)
        else:
            _add_tb(sl, f"核心汇报内容页 P{s_no}", 0.9, 0.6, 8.5, 0.8, pt=26, rgb=(245, 250, 255))
            _add_tb(sl, "特高压走廊自主巡检集群协同定位与路径规划。", 0.9, 1.9, 9.5, 1.8, pt=16, rgb=(220, 235, 250))
            dr_c.rectangle([80, 140, 820, 380], outline=(70, 160, 230), width=3)
        im_c.save(rdir_cl / f"slide_{s_no:03d}.png")

    cloned_p = tmp_path / "s01_cloned_16slot_dividers.pptx"
    prs_cl.save(str(cloned_p))
    contract_cl = {
        "mode": "flagship_3d",
        "unique_deck_count": 1,
        "slide_scenes": [{"slide": s_no, "target_scene": sc, "deck_name": "Drone10"} for s_no, sc in cl_scenes],
    }
    sc_cl = score_presentation(cloned_p, contract=contract_cl, render_dir=rdir_cl, mode="flagship_3d")
    ss_codes_cl = {it["code"] for it in sc_cl["dimensions"]["scene_structure"]["items"]}
    assert "fake_section_divider" in ss_codes_cl
    assert "cloned_dense_section_divider" in ss_codes_cl
    assert any(c["cap"] == 6.8 for c in sc_cl["triggered_caps"])
    assert sc_cl["score"] <= 6.8
    assert sc_cl["pass_gate"] is False


def test_closing_unreplaced_baked_brand_slogan_bitmap_triggers_cap_6_8(tmp_path: Path) -> None:
    """Requirement 4: Closing slide retaining unreplaced high-edge brand/slogan bitmap caps <= 6.8."""
    prs, blank = _new_deck()
    brand_png = _make_baked_brand_slogan_png(tmp_path / "clean_angel_slogan.png")

    s1 = prs.slides.add_slide(blank)
    _set_bg(s1, "0B192C")
    _add_tb(s1, "穹翼巡检无人机集群系统", 1.2, 2.3, 10.0, 1.2, pt=36, rgb=(245, 250, 255))

    s2 = prs.slides.add_slide(blank)
    _set_bg(s2, "0B192C")
    _add_tb(s2, "1 多机协同飞控架构", 0.8, 0.5, 8.0, 0.7, pt=24, rgb=(245, 250, 255))
    _add_tb(s2, "厘米级实时动态差分定位与抗强风姿态控制。", 0.8, 1.8, 9.5, 1.6, pt=16, rgb=(220, 235, 250))

    s3 = prs.slides.add_slide(blank)
    _set_bg(s3, "0B192C")
    _add_tb(s3, "感谢您的观看", 3.2, 1.6, 6.8, 1.0, pt=36, rgb=(245, 250, 255))
    # Unreplaced hero brand/slogan bitmap occupying ~5.6% of the closing slide (>= 3% threshold)
    s3.shapes.add_picture(str(brand_png), Inches(4.0), Inches(3.6), width=Inches(4.5), height=Inches(1.5))

    dirty_closing_p = _save_sanitized_deck(prs, tmp_path / "closing_baked_brand.pptx")

    sc_dirty = score_presentation(dirty_closing_p, mode="flagship_3d")
    tp_codes = {it["code"] for it in sc_dirty["dimensions"]["template_purity"]["items"]}
    assert "unreplaced_template_brand_bitmap" in tp_codes, sc_dirty
    assert any(c["cap"] == 6.8 for c in sc_dirty["triggered_caps"])
    assert sc_dirty["score"] <= 6.8
    assert sc_dirty["pass_gate"] is False

    # When the slot IS replaced by a newly written `openppt_rw_*` asset, it must NOT be flagged as unreplaced template brand
    with zipfile.ZipFile(str(dirty_closing_p), "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist() if not n.endswith("/")}
    clean_fig = _make_paper_figure_png(tmp_path / "rw_clean.png", size=(480, 300))
    zmap["ppt/media/openppt_rw_closing.png"] = clean_fig.read_bytes()
    s3_rels = ET.fromstring(zmap["ppt/slides/_rels/slide3.xml.rels"])
    for r in s3_rels:
        if (r.get("Type") or "").endswith("/image"):
            r.set("Target", "../media/openppt_rw_closing.png")
    zmap["ppt/slides/_rels/slide3.xml.rels"] = ET.tostring(s3_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")
    replaced_p = tmp_path / "closing_replaced.pptx"
    with zipfile.ZipFile(str(replaced_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    sc_clean = score_presentation(replaced_p, mode="flagship_3d")
    assert "unreplaced_template_brand_bitmap" not in {
        it["code"] for it in sc_clean["dimensions"]["template_purity"]["items"]
    }
    assert sc_clean["pass_gate"] is True


def test_s10_crushed_narrow_picture_and_duplicate_nav_header_score_below_7_8(tmp_path: Path) -> None:
    """`s10` pattern: 0.37 crushed narrow figure (-0.6) + duplicate nav/header collision (-0.4) scores < 7.8."""
    prs, blank = _new_deck()
    fig1 = _make_paper_figure_png(tmp_path / "moco_fig1.png", size=(640, 400), seed=31)
    fig2 = _make_paper_figure_png(tmp_path / "moco_fig2.png", size=(640, 400), seed=42)

    s1 = prs.slides.add_slide(blank)
    _set_bg(s1, "FFFFFF")
    _add_tb(s1, "动量对比无监督视觉表征学习", 1.2, 2.3, 10.0, 1.2, pt=34)

    s2 = prs.slides.add_slide(blank)
    _set_bg(s2, "FFFFFF")
    # Left sidebar nav + duplicate top header label "背景痛点" on the same slide
    sidebar2 = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.0), Inches(1.6), Inches(7.5))
    sidebar2.fill.solid()
    sidebar2.fill.fore_color.rgb = RGBColor(152, 24, 36)
    _add_tb(s2, "背景痛点", 0.15, 2.1, 1.3, 0.5, pt=14, rgb=(255, 255, 255))
    _add_tb(s2, "背景痛点", 2.1, 0.45, 3.2, 0.6, pt=22, rgb=(152, 24, 36))
    _add_tb(s2, "端到端字典大小受限于显卡内存容量，难以构建大规模负样本队列。", 2.1, 1.7, 9.5, 1.8, pt=16)

    s3 = prs.slides.add_slide(blank)
    _set_bg(s3, "FFFFFF")
    sidebar3 = s3.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(0.0), Inches(1.6), Inches(7.5))
    sidebar3.fill.solid()
    sidebar3.fill.fore_color.rgb = RGBColor(152, 24, 36)
    _add_tb(s3, "线性分类基准实验对比", 2.1, 0.45, 7.5, 0.6, pt=22, rgb=(30, 35, 45))
    # Landscape paper figures crushed into 0.37 aspect-ratio tall narrow vertical strips (74pt x 200pt)
    s3.shapes.add_picture(str(fig1), Inches(2.2), Inches(1.8), width=Inches(1.03), height=Inches(2.78))
    s3.shapes.add_picture(str(fig2), Inches(6.0), Inches(1.8), width=Inches(1.03), height=Inches(2.78))

    s4 = prs.slides.add_slide(blank)
    _set_bg(s4, "FFFFFF")
    _add_tb(s4, "感谢各位老师同学指导", 2.6, 2.7, 7.5, 1.1, pt=34)

    s10_p = tmp_path / "s10_nav_and_crushed_pic.pptx"
    prs.save(str(s10_p))

    sc = score_presentation(s10_p, mode="scientific")
    typo_codes = [it["code"] for it in sc["dimensions"]["typography_collision"]["items"]]
    vis_codes = [it["code"] for it in sc["dimensions"]["visual_data_craft"]["items"]]
    assert "duplicate_nav_header_text" in typo_codes, sc
    assert vis_codes.count("crushed_or_distorted_content_pic") == 2, sc
    assert sc["score"] < 7.8, sc
    assert sc["pass_gate"] is False


def test_toc_divider_ordinals_orphan_trailing_divider_and_inverted_chapter_order(tmp_path: Path) -> None:
    """Priority Addendum: duplicated divider numbers, skipped TOC badges, trailing divider, and TOC-divider order inversion."""
    # 1) Cloned dividers showing duplicated numbers (02, 02, 02) -> non_monotonic_divider_numbers, cap <= 7.5
    prs_dup, blank = _new_deck()
    for idx_s, (sc, lines) in enumerate(
        [
            ("cover", [("研究课题总体汇报", 34)]),
            ("toc", [("目录", 28), ("01 痛点分析", 18), ("02 核心架构", 18), ("03 实验验证", 18)]),
            ("section_divider", [("02", 52), ("痛点分析", 28)]),
            ("pain_points", [("行业痛点详述", 22)]),
            ("section_divider", [("02", 52), ("核心架构", 28)]),
            ("tech_architecture", [("核心架构设计", 22)]),
            ("section_divider", [("02", 52), ("实验验证", 28)]),
            ("experimental_results", [("实验对比分析", 22)]),
            ("closing", [("感谢聆听", 34)]),
        ],
        start=1,
    ):
        sl = prs_dup.slides.add_slide(blank)
        _set_bg(sl, "FFFFFF")
        for l_i, (txt, pt_v) in enumerate(lines):
            _add_tb(sl, txt, 1.2, 0.8 + l_i * 0.95, 8.0, 0.75, pt=pt_v)
    dup_div_p = tmp_path / "dup_02_dividers.pptx"
    prs_dup.save(str(dup_div_p))
    c_dup = {
        "mode": "scientific",
        "unique_deck_count": 1,
        "slide_scenes": [
            {"slide": i, "target_scene": sc, "deck_name": "M1"}
            for i, sc in enumerate(
                [
                    "cover",
                    "toc",
                    "section_divider",
                    "pain_points",
                    "section_divider",
                    "tech_architecture",
                    "section_divider",
                    "experimental_results",
                    "closing",
                ],
                start=1,
            )
        ],
    }
    sc_dup = score_presentation(dup_div_p, contract=c_dup, mode="scientific")
    assert any(
        it["code"] == "non_monotonic_divider_numbers" for it in sc_dup["dimensions"]["scene_structure"]["items"]
    ), sc_dup
    assert sc_dup["score"] <= 7.5
    assert sc_dup["pass_gate"] is False

    # 2) Skipped TOC ordinal badges (01, 03) -> non_monotonic_toc_numbers, cap <= 7.5
    prs_sk, blank_sk = _new_deck()
    for sc, lines in [
        ("cover", [("项目汇报", 34)]),
        ("toc", [("目录", 28), ("01 痛点分析", 18), ("03 实验验证", 18)]),
        ("section_divider", [("01", 52), ("痛点分析", 28)]),
        ("pain_points", [("痛点内容", 22)]),
        ("section_divider", [("02", 52), ("实验验证", 28)]),
        ("experimental_results", [("实验结果", 22)]),
        ("closing", [("感谢聆听", 34)]),
    ]:
        sl = prs_sk.slides.add_slide(blank_sk)
        _set_bg(sl, "FFFFFF")
        for l_i, (txt, pt_v) in enumerate(lines):
            _add_tb(sl, txt, 1.2, 0.8 + l_i * 0.95, 8.0, 0.75, pt=pt_v)
    skip_toc_p = tmp_path / "skipped_toc_badges.pptx"
    prs_sk.save(str(skip_toc_p))
    c_sk = {
        "mode": "scientific",
        "unique_deck_count": 1,
        "slide_scenes": [
            {"slide": i, "target_scene": sc, "deck_name": "M1"}
            for i, sc in enumerate(
                ["cover", "toc", "section_divider", "pain_points", "section_divider", "experimental_results", "closing"],
                start=1,
            )
        ],
    }
    sc_sk = score_presentation(skip_toc_p, contract=c_sk, mode="scientific")
    assert any(
        it["code"] == "non_monotonic_toc_numbers" for it in sc_sk["dimensions"]["scene_structure"]["items"]
    ), sc_sk
    assert sc_sk["score"] <= 7.5
    assert sc_sk["pass_gate"] is False

    # 3) Orphan trailing section_divider immediately before closing -> orphan_trailing_divider, cap <= 7.2
    prs_tr, blank_tr = _new_deck()
    for sc, lines in [
        ("cover", [("项目汇报", 34)]),
        ("toc", [("目录", 28), ("01 痛点分析", 18), ("02 实验验证", 18)]),
        ("section_divider", [("01", 52), ("痛点分析", 28)]),
        ("pain_points", [("痛点内容", 22)]),
        ("section_divider", [("02", 52), ("实验验证", 28)]),
        ("closing", [("感谢聆听", 34)]),
    ]:
        sl = prs_tr.slides.add_slide(blank_tr)
        _set_bg(sl, "FFFFFF")
        for l_i, (txt, pt_v) in enumerate(lines):
            _add_tb(sl, txt, 1.2, 0.8 + l_i * 0.95, 8.0, 0.75, pt=pt_v)
    trail_p = tmp_path / "orphan_trailing_div.pptx"
    prs_tr.save(str(trail_p))
    c_tr = {
        "mode": "scientific",
        "unique_deck_count": 1,
        "slide_scenes": [
            {"slide": i, "target_scene": sc, "deck_name": "M1"}
            for i, sc in enumerate(
                ["cover", "toc", "section_divider", "pain_points", "section_divider", "closing"],
                start=1,
            )
        ],
    }
    sc_tr = score_presentation(trail_p, contract=c_tr, mode="scientific")
    assert any(
        it["code"] == "orphan_trailing_divider" for it in sc_tr["dimensions"]["scene_structure"]["items"]
    ), sc_tr
    assert sc_tr["score"] <= 7.2
    assert sc_tr["pass_gate"] is False

    # 4) Inverted TOC-vs-divider chapter title order -> toc_divider_order_mismatch, cap <= 7.4
    prs_inv, blank_inv = _new_deck()
    for sc, lines in [
        ("cover", [("项目汇报", 34)]),
        ("toc", [("目录", 28), ("01 痛点分析", 18), ("02 核心架构", 18), ("03 实验验证", 18)]),
        ("section_divider", [("01", 52), ("核心架构", 28)]),
        ("tech_architecture", [("核心架构详情", 22)]),
        ("section_divider", [("02", 52), ("痛点分析", 28)]),
        ("pain_points", [("痛点分析详情", 22)]),
        ("section_divider", [("03", 52), ("实验验证", 28)]),
        ("experimental_results", [("实验验证详情", 22)]),
        ("closing", [("感谢聆听", 34)]),
    ]:
        sl = prs_inv.slides.add_slide(blank_inv)
        _set_bg(sl, "FFFFFF")
        for l_i, (txt, pt_v) in enumerate(lines):
            _add_tb(sl, txt, 1.2, 0.8 + l_i * 0.95, 8.0, 0.75, pt=pt_v)
    inv_p = tmp_path / "inverted_toc_div_titles.pptx"
    prs_inv.save(str(inv_p))
    c_inv = {
        "mode": "scientific",
        "unique_deck_count": 1,
        "slide_scenes": [
            {"slide": i, "target_scene": sc, "deck_name": "M1"}
            for i, sc in enumerate(
                [
                    "cover",
                    "toc",
                    "section_divider",
                    "tech_architecture",
                    "section_divider",
                    "pain_points",
                    "section_divider",
                    "experimental_results",
                    "closing",
                ],
                start=1,
            )
        ],
    }
    sc_inv = score_presentation(inv_p, contract=c_inv, mode="scientific")
    assert any(
        it["code"] == "toc_divider_order_mismatch" for it in sc_inv["dimensions"]["scene_structure"]["items"]
    ), sc_inv
    assert sc_inv["score"] <= 7.4
    assert sc_inv["pass_gate"] is False

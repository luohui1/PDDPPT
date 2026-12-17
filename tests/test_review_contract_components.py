"""Targeted regression tests for template contract component grouping, brand badges, Z-order occlusion, banners, charts, and table side-columns."""
from __future__ import annotations

import io
from pathlib import Path

import numpy as np
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Pt
import pytest

from openppt.ooxml.package import A_NS
from openppt.rewriter.slot_contract import (
    ASVG_NS,
    build_spec_template,
    extract_slot_contract,
)

WORKSPACE_ROOT = Path(__file__).resolve().parents[2]


def _new_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    return prs


def _add_textbox(slide, x_pt: float, y_pt: float, w_pt: float, h_pt: float, text: str, font_pt: float = 16.0):
    shp = slide.shapes.add_textbox(Pt(x_pt), Pt(y_pt), Pt(w_pt), Pt(h_pt))
    tf = shp.text_frame
    tf.text = text
    tf.paragraphs[0].runs[0].font.size = Pt(font_pt)
    return shp


def _png_bytes(img: Image.Image) -> io.BytesIO:
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


def _jpeg_bytes(img: Image.Image) -> io.BytesIO:
    buf = io.BytesIO()
    img.convert("RGB").save(buf, format="JPEG", quality=92)
    buf.seek(0)
    return buf


def _make_white_mosaic_card(seed: int) -> io.BytesIO:
    """Create a white-background mosaic screenshot with low average pixel gradient (~1.8-2.8)."""
    arr = np.full((160, 280, 3), 252, dtype=np.uint8)
    rng = np.random.default_rng(seed)
    # Top slim orange bar + a few sparse muted mosaic blocks on white background
    arr[:8, :, :] = [245, 168, 35]
    for _ in range(10):
        ry = int(rng.integers(24, 136))
        rx = int(rng.integers(20, 240))
        arr[ry : ry + 10, rx : rx + 16, :] = rng.integers(150, 215, size=(3,), dtype=np.uint8)
    return _jpeg_bytes(Image.fromarray(arr))


def _make_high_gradient_photo(seed: int) -> io.BytesIO:
    """Create a richly textured high-gradient scene photo (grad_vis > 8.0)."""
    rng = np.random.default_rng(seed)
    base = rng.integers(20, 235, size=(160, 280, 3), dtype=np.uint8)
    return _jpeg_bytes(Image.fromarray(base))


def _make_soft_glow_strip() -> io.BytesIO:
    """Create a mostly transparent soft glow strip (alpha_frac >= 0.92, hard_of_vis ~ 0.0)."""
    arr = np.zeros((48, 320, 4), dtype=np.uint8)
    yy, xx = np.mgrid[0:48, 0:320]
    dist = ((xx - 160.0) / 90.0) ** 2 + ((yy - 24.0) / 10.0) ** 2
    alpha = np.clip(110.0 * np.exp(-dist * 1.8), 0, 110).astype(np.uint8)
    arr[..., 0] = 0
    arr[..., 1] = 190
    arr[..., 2] = 255
    arr[..., 3] = alpha
    return _png_bytes(Image.fromarray(arr))


def _make_thin_red_transparent_logo(variant: int) -> io.BytesIO:
    """Create a compact flat monochrome red brand emblem on transparent RGBA canvas."""
    # Use same-hue transparent background (230, 0, 18, 0) to reproduce low internal RGB grad_vis
    im = Image.new("RGBA", (240, 240), (230, 0, 18, 0))
    dr = ImageDraw.Draw(im)
    dr.ellipse([36, 26, 204, 174], outline=(230, 0, 18, 255), width=10)
    if variant == 0:
        dr.line([75, 70, 115, 115], fill=(230, 0, 18, 255), width=9)
        dr.line([155, 70, 115, 115], fill=(230, 0, 18, 255), width=9)
        dr.line([115, 115, 115, 150], fill=(230, 0, 18, 255), width=9)
    else:
        dr.line([85, 68, 85, 148], fill=(230, 0, 18, 255), width=9)
        dr.line([145, 68, 145, 148], fill=(230, 0, 18, 255), width=9)
        dr.line([85, 108, 145, 108], fill=(230, 0, 18, 255), width=9)
    dr.rectangle([56, 196, 184, 212], fill=(230, 0, 18, 255))
    return _png_bytes(im)


def _make_colorful_cutout_sticker(seed: int) -> io.BytesIO:
    """Create a multi-color transparent cutout sticker badge with high internal RGB gradient."""
    rng = np.random.default_rng(seed)
    arr = np.zeros((180, 180, 4), dtype=np.uint8)
    yy, xx = np.mgrid[0:180, 0:180]
    mask = ((xx - 90) ** 2 + (yy - 90) ** 2) <= 62 ** 2
    checker = (((xx // 8) + (yy // 8)) % 2) == 0
    arr[mask & checker] = [25, 130, 245, 255]
    arr[mask & (~checker)] = [250, 190, 40, 255]
    noise = rng.integers(0, 40, size=(180, 180, 3), dtype=np.uint8)
    arr[mask, :3] = np.clip(arr[mask, :3].astype(int) + noise[mask], 0, 255).astype(np.uint8)
    return _png_bytes(Image.fromarray(arr))


def test_sibling_parallel_card_photo_promotion_and_glow_safety(tmp_path: Path) -> None:
    """3-card parallel layout with 2 low-gradient mosaic cards + 1 photo promotes all 3 with shared sibling_group_id."""
    prs = _new_prs()
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 60, 180, 500, 70, "低空智能物流系统", 44)

    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 60, 30, 240, 42, "技术架构", 28)

    # Add 3 repeated identical soft glow strips sharing ONE media part (must NEVER promote!)
    glow_path = tmp_path / "shared_glow.png"
    glow_path.write_bytes(_make_soft_glow_strip().getvalue())
    for gx in (40.0, 330.0, 620.0):
        s2.shapes.add_picture(str(glow_path), Pt(gx), Pt(68.0), Pt(290.0), Pt(42.0))

    # Add 3 parallel card images: left & right low-grad white mosaic, center high-grad photo
    s2.shapes.add_picture(_make_white_mosaic_card(1), Pt(57.3), Pt(114.0), Pt(257.2), Pt(145.1))
    s2.shapes.add_picture(_make_high_gradient_photo(2), Pt(354.6), Pt(110.3), Pt(257.2), Pt(148.5))
    s2.shapes.add_picture(_make_white_mosaic_card(3), Pt(644.4), Pt(110.3), Pt(257.2), Pt(151.2))

    # Slide 3: 3 parallel cards where ALL 3 are distinct low-grad opaque screenshots
    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 60, 30, 240, 42, "应用矩阵", 28)
    for idx_c, cx_c in enumerate((58.0, 352.0, 646.0)):
        s3.shapes.add_picture(_make_white_mosaic_card(10 + idx_c), Pt(cx_c), Pt(120.0), Pt(250.0), Pt(145.0))

    s4 = prs.slides.add_slide(blank)
    _add_textbox(s4, 240, 210, 480, 80, "感谢聆听", 48)

    pptx_p = tmp_path / "parallel_cards.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    sl2_pics = contract["slides"][1]["replaceable_pics"]
    assert len(sl2_pics) == 6

    # First 3 are shared glow strips -> remain lighting_overlay, never content_photo
    for gp in sl2_pics[:3]:
        assert gp["role"] == "lighting_overlay"
        assert "sibling_group_id" not in gp

    # Last 3 are the 3 parallel cards -> all 3 promoted to content_photo with identical sibling_group_id
    card_pics = sl2_pics[3:]
    assert card_pics[0]["grad_vis"] < 4.2
    assert card_pics[2]["grad_vis"] < 4.2
    assert [p["role"] for p in card_pics] == ["content_photo", "content_photo", "content_photo"]
    gids = {p.get("sibling_group_id") for p in card_pics}
    assert gids == {"s02_pg00"}

    # Slide 3 distinct low-gradient opaque cards also promote together
    sl3_pics = contract["slides"][2]["replaceable_pics"]
    assert [p["role"] for p in sl3_pics] == ["content_photo", "content_photo", "content_photo"]
    assert {p.get("sibling_group_id") for p in sl3_pics} == {"s03_pg00"}

    spec_tpl = build_spec_template(contract)
    assert set(spec_tpl["slides"]["2"]["pics"].keys()) == {"3", "4", "5"}
    assert set(spec_tpl["slides"]["3"]["pics"].keys()) == {"0", "1", "2"}


def test_partner_logo_cluster_disambiguation_vs_lighting_overlay(tmp_path: Path) -> None:
    """2 thin monochrome red transparent brand logos beside 3 cutout stickers all classify as content_photo."""
    prs = _new_prs()
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 60, 180, 500, 70, "生态合作封面", 44)

    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 60, 30, 260, 42, "商业合作矩阵", 28)

    # Bottom-right partner cluster: 3 colorful cutout stickers + 2 thin red transparent logos
    s2.shapes.add_picture(_make_colorful_cutout_sticker(1), Pt(623.0), Pt(332.0), Pt(106.0), Pt(86.0))
    s2.shapes.add_picture(_make_thin_red_transparent_logo(0), Pt(740.0), Pt(345.0), Pt(60.0), Pt(55.0))
    s2.shapes.add_picture(_make_thin_red_transparent_logo(1), Pt(823.0), Pt(345.0), Pt(49.0), Pt(55.0))
    s2.shapes.add_picture(_make_colorful_cutout_sticker(2), Pt(634.0), Pt(405.0), Pt(115.0), Pt(93.0))
    s2.shapes.add_picture(_make_colorful_cutout_sticker(3), Pt(774.0), Pt(410.0), Pt(104.0), Pt(89.0))

    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 240, 210, 480, 80, "感谢聆听", 48)

    pptx_p = tmp_path / "partner_logos.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    sl2_pics = contract["slides"][1]["replaceable_pics"]
    assert len(sl2_pics) == 5
    roles = [p["role"] for p in sl2_pics]
    assert "lighting_overlay" not in roles
    assert roles == ["content_photo"] * 5
    assert sl2_pics[1].get("sub_role") == "brand_or_badge"
    assert sl2_pics[2].get("sub_role") == "brand_or_badge"

    spec_tpl = build_spec_template(contract)
    assert spec_tpl["slides"]["2"]["hide_pics"] == [0, 1, 2, 3, 4]
    guide = spec_tpl["slides"]["2"]["pic_guide"]["brand_or_badge_pics"]
    assert guide["pic_indices"] == [0, 1, 2, 3, 4]


def test_z_order_occlusion_annotation_and_coextensive_backing_pic_indices(tmp_path: Path) -> None:
    """Foreground content_photo above text marks occludes_slots; coextensive frame <p:pic> links via backing_pic_indices."""
    prs = _new_prs()
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 60, 180, 500, 70, "系统总览", 44)

    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 60, 28, 240, 40, "核心模块", 28)

    # Background photo placed BEFORE its caption text (dom_z < text dom_z -> must NOT mark occludes_slots)
    s2.shapes.add_picture(_make_high_gradient_photo(11), Pt(600.0), Pt(140.0), Pt(240.0), Pt(160.0))
    _add_textbox(s2, 620.0, 180.0, 180.0, 36.0, "浮于图片上方的标题", 20)

    # Left text slots placed BEFORE foreground photo (will be occluded!)
    _add_textbox(s2, 102.0, 184.0, 180.0, 36.0, "上游供应商", 22)
    _add_textbox(s2, 50.0, 247.0, 130.0, 24.0, "技术研发与供应", 14)

    # Coextensive SVG-blip backing frame picture placed right under foreground content_photo
    frame_im = Image.new("RGB", (240, 380), (255, 255, 255))
    frame_pic = s2.shapes.add_picture(_png_bytes(frame_im), Pt(68.0), Pt(170.0), Pt(244.0), Pt(370.0))
    # Inject <asvg:svgBlip> marker onto frame_pic's <a:blip> so it mimics an Office SVG frame pic
    blip_el = frame_pic._element.find(f".//{{{A_NS}}}blip")
    assert blip_el is not None
    ext_lst = blip_el.makeelement(f"{{{A_NS}}}extLst")
    ext_el = ext_lst.makeelement(f"{{{A_NS}}}ext", {"uri": "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"})
    svg_el = ext_el.makeelement(f"{{{ASVG_NS}}}svgBlip", {"embed": "rId999"})
    ext_el.append(svg_el)
    ext_lst.append(ext_el)
    blip_el.append(ext_lst)

    # Foreground photo placed AFTER the left text slots (dom_z > slot dom_z) and coextensive with frame_pic
    s2.shapes.add_picture(_make_high_gradient_photo(22), Pt(71.0), Pt(172.0), Pt(240.0), Pt(368.0))

    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 240, 210, 480, 80, "感谢聆听", 48)

    pptx_p = tmp_path / "z_order_and_backing.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    sl2 = contract["slides"][1]
    sid_by_text = {s["text"]: s["slot_id"] for s in sl2["slots"]}
    for s in sl2["slots"]:
        assert isinstance(s["dom_z"], int)

    pics_by_idx = {p["pic_idx"]: p for p in sl2["replaceable_pics"]}
    # pic 0 = background photo (under text), pic 1 = SVG frame, pic 2 = foreground photo (above text)
    assert "occludes_slots" not in pics_by_idx[0]
    assert pics_by_idx[1]["has_svg_blip"] is True
    fg_pic = pics_by_idx[2]
    assert fg_pic["role"] == "content_photo"
    assert set(fg_pic["occludes_slots"]) == {
        sid_by_text["上游供应商"],
        sid_by_text["技术研发与供应"],
    }
    assert fg_pic["backing_pic_indices"] == [1]

    spec_tpl = build_spec_template(contract)
    p2_tpl = spec_tpl["slides"]["2"]["pics"]["2"]
    assert "z_order_note" in p2_tpl
    assert sid_by_text["上游供应商"] in p2_tpl["z_order_note"]
    assert "2" in spec_tpl["slides"]["2"]["pic_guide"]


def test_full_width_banners_and_grafted_backdrops_never_content_photo(tmp_path: Path) -> None:
    """Full-width header/footer wave strips and secondary grafted backdrops classify as backdrop/lighting, never content_photo."""
    prs = _new_prs()
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    # Primary full-slide backdrop + secondary full-slide grafted backdrop + bottom stage banner
    s1.shapes.add_picture(_make_high_gradient_photo(31), Pt(0.0), Pt(0.0), Pt(960.0), Pt(540.0))
    grafted = s1.shapes.add_picture(_make_high_gradient_photo(32), Pt(0.0), Pt(20.0), Pt(960.0), Pt(500.0))
    grafted.name = "Picture Grafted"
    named_bg = s1.shapes.add_picture(_make_high_gradient_photo(33), Pt(40.0), Pt(40.0), Pt(300.0), Pt(200.0))
    named_bg.name = "openppt_backdrop_custom"
    _add_textbox(s1, 80, 180, 600, 80, "多模态大模型汇报", 44)

    s2 = prs.slides.add_slide(blank)
    # Full-width top header bar (h=57.6pt), full-width bottom footer strip (h=95pt), and one real figure card
    s2.shapes.add_picture(_make_high_gradient_photo(34), Pt(0.0), Pt(0.0), Pt(960.0), Pt(57.6))
    s2.shapes.add_picture(_make_high_gradient_photo(35), Pt(0.0), Pt(445.0), Pt(960.0), Pt(95.0))
    s2.shapes.add_picture(_make_high_gradient_photo(36), Pt(80.0), Pt(140.0), Pt(320.0), Pt(220.0))
    _add_textbox(s2, 60, 14, 360, 36, "关键机理与实验结果", 24)

    pptx_p = tmp_path / "banners_and_backdrops.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    s1_roles = [p["role"] for p in contract["slides"][0]["replaceable_pics"]]
    assert s1_roles == ["backdrop_photo", "backdrop_photo", "backdrop_photo"]

    s2_pics = contract["slides"][1]["replaceable_pics"]
    assert s2_pics[0]["role"] in ("backdrop_photo", "lighting_overlay")
    assert s2_pics[1]["role"] in ("backdrop_photo", "lighting_overlay")
    assert s2_pics[2]["role"] == "content_photo"


def test_small_doughnut_and_named_sidebar_charts_exposed_in_spec_template(tmp_path: Path) -> None:
    """Compact 140pt doughnut charts and 160pt named side bar charts on inner slides are NOT skipped as decorative."""
    prs = _new_prs()
    blank = prs.slide_layouts[6]

    # Slide 1: Cover with decorative mini chart
    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 60, 160, 500, 70, "射频前端芯片架构路演", 42)
    c_cov = CategoryChartData()
    c_cov.categories = ["A", "B"]
    c_cov.add_series("S1", (10, 20))
    s1.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(700), Pt(360), Pt(150), Pt(100), c_cov)

    # Slide 2: 3 side-by-side doughnut charts (w=145pt, h=108pt) + 1 side bar chart (w=160pt, h=105pt) with "Qorvo"
    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 50, 28, 360, 40, "良率分布与竞品对标", 26)
    for i in range(3):
        cd = CategoryChartData()
        cd.categories = ["达标", "余量"]
        cd.add_series("占比", (85 + i, 15 - i))
        s2.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Pt(50 + i * 165), Pt(160), Pt(145), Pt(108), cd)

    cb = CategoryChartData()
    cb.categories = ["Qorvo", "Skyworks", "本方案"]
    cb.add_series("PA效率", (62, 65, 79))
    s2.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Pt(620), Pt(160), Pt(160), Pt(105), cb)

    # Also a tiny 60x45pt decorative sparkline
    cs = CategoryChartData()
    cs.categories = ["1", "2"]
    cs.add_series("Series 1", (1, 2))
    s2.shapes.add_chart(XL_CHART_TYPE.LINE, Pt(840), Pt(32), Pt(60), Pt(45), cs)

    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 240, 210, 480, 80, "感谢聆听", 48)

    pptx_p = tmp_path / "compact_charts.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    assert contract["slides"][0]["charts"][0]["is_decorative"] is True

    s2_charts = contract["slides"][1]["charts"]
    assert len(s2_charts) == 5
    assert [c["is_decorative"] for c in s2_charts] == [False, False, False, False, True]

    spec_tpl = build_spec_template(contract)
    assert set(spec_tpl["slides"]["2"]["charts"].keys()) == {"0", "1", "2", "3"}
    assert "Qorvo" in spec_tpl["slides"]["2"]["charts"]["3"]["categories"]


def test_table_highlighted_side_column_slots_preserved_not_hidden(tmp_path: Path) -> None:
    """5 vertically aligned side-column card slots over <a:tbl> stay editable; isolated interior non-empty badge hides."""
    prs = _new_prs()
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 60, 180, 500, 70, "产品方案对比汇报", 44)

    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 60, 26, 360, 42, "核心性能全方位对比", 28)

    # 5x4 comparison table where rightmost column 3 has placeholder values under a highlighted floating "我方产品" column card
    tbl_shp = s2.shapes.add_table(5, 4, Pt(60.0), Pt(130.0), Pt(820.0), Pt(320.0))
    tbl = tbl_shp.table
    grid_data = [
        ["指标项", "竞品A", "竞品B", "占位"],
        ["组网时延", "45ms", "32ms", "-"],
        ["覆盖半径", "8km", "12km", "-"],
        ["抗风等级", "6级", "7级", "-"],
        ["续航时间", "35min", "42min", "-"],
    ]
    for r_i, row in enumerate(grid_data):
        for c_i, val in enumerate(row):
            tbl.cell(r_i, c_i).text = val

    # 5 floating vertical-card slots aligned over the rightmost column (x ~ 705pt)
    our_col_texts = ["我方产品", "8ms", "25km", "9级", "78min"]
    for r_i, val in enumerate(our_col_texts):
        _add_textbox(s2, 705.0, 142.0 + r_i * 62.0, 145.0, 32.0, val, 18.0 if r_i == 0 else 15.0)

    # 1 isolated floating callout badge strictly inside non-empty interior cell (row 2, col 1: "8km")
    _add_textbox(s2, 310.0, 272.0, 56.0, 22.0, "旧款", 11.0)

    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 240, 210, 480, 80, "感谢聆听", 48)

    pptx_p = tmp_path / "table_side_column.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    sl2 = contract["slides"][1]
    sid_by_txt = {s["text"]: s["slot_id"] for s in sl2["slots"]}

    hints = sl2["table_overlay_hints"]
    assert len(hints) == 1
    side_sids = set(hints[0].get("side_column_slots") or [])
    for val in our_col_texts:
        assert sid_by_txt[val] in side_sids

    spec_tpl = build_spec_template(contract)
    s2_tpl = spec_tpl["slides"]["2"]
    hidden_sids = set(s2_tpl.get("hide_slots") or [])
    editable_sids = set(s2_tpl["slots"].keys())

    for val in our_col_texts:
        assert sid_by_txt[val] in editable_sids
        assert sid_by_txt[val] not in hidden_sids
    assert sid_by_txt["旧款"] in hidden_sids


def test_real_case1_low_altitude_logistics_regression() -> None:
    pptx_p = WORKSPACE_ROOT / "outputs" / "custom_tpl_subagent_eval" / "case1_low_altitude_logistics" / "assembled.pptx"
    if not pptx_p.is_file():
        pytest.skip(f"Local sample not present: {pptx_p}")

    contract = extract_slot_contract(pptx_p)
    contract["mode"] = "flagship_3d"
    spec_tpl = build_spec_template(contract)

    # Slide 3 exposes all 3 parallel card pics 9, 10, 11 with shared sibling_group_id
    s3_by_idx = {p["pic_idx"]: p for p in contract["slides"][2]["replaceable_pics"]}
    for pid in (9, 10, 11):
        assert s3_by_idx[pid]["role"] == "content_photo"
    assert len({s3_by_idx[pid].get("sibling_group_id") for pid in (9, 10, 11)}) == 1
    assert s3_by_idx[9].get("sibling_group_id") is not None
    assert {"9", "10", "11"} <= set(spec_tpl["slides"]["3"]["pics"].keys())

    # Slide 5 exposes 25, 26, 27, 28, 29 as content_photo (0 lighting_overlay) and marks pic 30 with occludes_slots
    s5_by_idx = {p["pic_idx"]: p for p in contract["slides"][4]["replaceable_pics"]}
    for pid in (25, 26, 27, 28, 29):
        assert s5_by_idx[pid]["role"] == "content_photo"
    assert {25, 26, 27, 28, 29} <= set(spec_tpl["slides"]["5"]["hide_pics"])
    assert "s05_t01" in (s5_by_idx[30].get("occludes_slots") or [])
    assert "z_order_note" in spec_tpl["slides"]["5"]["pics"]["30"]


def test_real_deepsea_mining_slide5_backing_pics_regression() -> None:
    pptx_p = WORKSPACE_ROOT / "outputs" / "hy_wild_swarm_10x" / "13_deepsea_mining_auv_8p" / "assembled.pptx"
    if not pptx_p.is_file():
        pytest.skip(f"Local sample not present: {pptx_p}")

    contract = extract_slot_contract(pptx_p)
    s5_by_idx = {p["pic_idx"]: p for p in contract["slides"][4]["replaceable_pics"]}
    linked: set[int] = set()
    for pid in (1, 2, 3):
        b_ids = s5_by_idx[pid].get("backing_pic_indices") or []
        assert len(b_ids) == 1
        linked.update(b_ids)
    assert linked == {5, 6, 7}

    spec_tpl = build_spec_template(contract)
    assert {1, 2, 3, 5, 6, 7} <= set(spec_tpl["slides"]["5"]["hide_pics"])


def test_real_nsfc_3dgs_baseline_zero_regression() -> None:
    pptx_p = WORKSPACE_ROOT / "outputs" / "custom_tpl_subagent_eval" / "case3_user_edrive_nsfc" / "assembled.pptx"
    if not pptx_p.is_file():
        pytest.skip(f"Local sample not present: {pptx_p}")

    contract = extract_slot_contract(pptx_p)
    contract["mode"] = "scientific"
    # Cover (Slide 1) and Closing (Slide 8) stage banners remain backdrop_photo
    s1_by_idx = {p["pic_idx"]: p for p in contract["slides"][0]["replaceable_pics"]}
    s8_by_idx = {p["pic_idx"]: p for p in contract["slides"][7]["replaceable_pics"]}
    assert s1_by_idx[0]["role"] == "backdrop_photo"
    assert s1_by_idx[1]["role"] == "backdrop_photo"
    assert s8_by_idx[0]["role"] == "backdrop_photo"
    assert s8_by_idx[1]["role"] == "backdrop_photo"

    spec_tpl = build_spec_template(contract)
    assert "pics" not in spec_tpl["slides"]["1"]
    assert "pics" not in spec_tpl["slides"]["8"]


def test_real_nsfc_3_full_width_banners_not_content_photo() -> None:
    pptx_p = (
        WORKSPACE_ROOT
        / ".cache"
        / "openppt"
        / "hf_scientific"
        / "templates"
        / "国家自然科学申报PPT"
        / "3深蓝白色系-国家自然科学项目申请答辩结题汇报PPT.pptx"
    )
    if not pptx_p.is_file():
        pytest.skip(f"Cached scientific template not present: {pptx_p}")

    contract = extract_slot_contract(pptx_p)
    sw = float(contract["slide_size_pt"][0])
    fw_content = [
        (sl["slide"], p["pic_idx"], p["box_pt"])
        for sl in contract["slides"]
        for p in sl["replaceable_pics"]
        if float(p["box_pt"][2]) >= 0.90 * sw and p["role"] == "content_photo"
    ]
    assert fw_content == []


def test_contract_owned_files_have_zero_middle_dots() -> None:
    repo_root = Path(__file__).resolve().parents[1]
    for rel in ("src/openppt/rewriter/slot_contract.py", "tests/test_review_contract_components.py"):
        content = (repo_root / rel).read_text(encoding="utf-8")
        assert chr(0xB7) not in content, f"Forbidden middle-dot chr(0xB7) found in {rel}"
        assert chr(0x30FB) not in content, f"Forbidden middle-dot chr(0x30FB) found in {rel}"



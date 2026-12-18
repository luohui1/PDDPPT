"""Unit and integration tests for OpenPPT v0.6.0 contract, TOC/divider sync, and visual foolproofing."""
from __future__ import annotations

import io
import json
from pathlib import Path
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Pt

from openppt.cli import main as cli_main
from openppt.ooxml.package import A_NS, P_NS, R_NS
from openppt.privacy.sanitizer import sanitize_pptx_file
from openppt.rewriter.char_clusters import strip_slot_template_prefix
from openppt.rewriter.faithful_rewriter import rewrite_deck_in_place
from openppt.rewriter.slot_contract import (
    build_spec_template,
    compute_unique_deck_count,
    extract_slot_contract,
    materialize_picture_placeholders_in_pptx,
)
from openppt.visuals.visual_compositor import composite_replacement_image

EMU_PER_PT = 12700


def _new_widescreen_prs() -> Presentation:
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
    font_pt: float = 16.0,
    *,
    bold: bool = False,
) -> None:
    tb = slide.shapes.add_textbox(Pt(x_pt), Pt(y_pt), Pt(w_pt), Pt(h_pt))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = text
    run.font.size = Pt(font_pt)
    run.font.bold = bold
    run.font.name = "Microsoft YaHei"


def _make_textured_photo_bytes(seed: int, w_px: int = 320, h_px: int = 200) -> io.BytesIO:
    rng = np.random.default_rng(seed)
    yy, xx = np.mgrid[0:h_px, 0:w_px]
    arr = np.zeros((h_px, w_px, 3), dtype=np.uint8)
    arr[..., 0] = np.clip(40 + (xx * 160 // max(1, w_px)), 0, 255)
    arr[..., 1] = np.clip(60 + (yy * 140 // max(1, h_px)), 0, 255)
    arr[..., 2] = 175
    noise = rng.integers(-35, 36, size=(h_px, w_px, 3))
    arr = np.clip(arr.astype(int) + noise, 0, 255).astype(np.uint8)
    # Add crisp grid bars to simulate chart/photo detail
    arr[20:h_px - 20:32, 24:w_px - 24] = [245, 248, 252]
    buf = io.BytesIO()
    Image.fromarray(arr).save(buf, format="PNG")
    buf.seek(0)
    return buf


def _make_smooth_cutout_render_bytes(hue_shift: int) -> io.BytesIO:
    """Smooth 3D object on transparent background (alpha_frac ~0.50, hard_of_vis >0.85, grad_vis ~2.2-3.5)."""
    h_px, w_px = 180, 220
    arr = np.zeros((h_px, w_px, 4), dtype=np.uint8)
    yy, xx = np.mgrid[0:h_px, 0:w_px]
    body_mask = (np.abs(xx - 110) <= 74) & (np.abs(yy - 92) <= 56)
    cap_mask = (np.abs(xx - 110) <= 32) & (yy >= 24) & (yy <= 36)
    fg = body_mask | cap_mask
    shade = np.clip(110 + ((xx - 36) * 110 // 150), 60, 235).astype(np.uint8)
    arr[fg, 0] = np.clip(45 + hue_shift, 0, 240)
    arr[fg, 1] = shade[fg]
    arr[fg, 2] = np.clip(165 - hue_shift // 2, 30, 245)
    arr[fg, 3] = 255
    buf = io.BytesIO()
    Image.fromarray(arr).save(buf, format="PNG")
    buf.seek(0)
    return buf


def _make_redx_broken_icon_bytes() -> io.BytesIO:
    """Tiny 32x32 red-X broken-image placeholder icon."""
    im = Image.new("RGBA", (32, 32), (255, 255, 255, 255))
    dr = ImageDraw.Draw(im)
    dr.rectangle([1, 1, 30, 30], outline=(180, 180, 180, 255), width=1)
    dr.line([5, 5, 26, 26], fill=(225, 28, 28, 255), width=4)
    dr.line([26, 5, 5, 26], fill=(225, 28, 28, 255), width=4)
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    buf.seek(0)
    return buf


def test_unique_deck_count_top_level_and_cli_custom_template(tmp_path: Path, capsys) -> None:
    prs = _new_widescreen_prs()
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 80, 180, 600, 70, "多模态科学计算汇报", 40, bold=True)
    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 80, 40, 400, 44, "核心架构设计", 26, bold=True)
    _add_textbox(s2, 80, 130, 760, 180, "采用跨尺度稀疏注意力实现高分辨率物理场建模。", 16)
    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 260, 210, 440, 70, "感谢各位专家指正", 38, bold=True)
    src_pptx = tmp_path / "base_deck.pptx"
    prs.save(src_pptx)

    # 1. Direct extract_slot_contract defaults unique_deck_count to 1
    c_default = extract_slot_contract(src_pptx)
    assert c_default["unique_deck_count"] == 1

    # 2. Multi-source slide_scenes sets unique_deck_count == 2 and persists to contract.json via build_spec_template
    c_multi = extract_slot_contract(src_pptx)
    c_multi["slide_scenes"] = [
        {"slide": 1, "target_scene": "cover", "deck_name": "Deck_Alpha", "orig_p": 1},
        {"slide": 2, "target_scene": "tech_architecture", "deck_name": "Deck_Beta", "orig_p": 5},
        {"slide": 3, "target_scene": "closing", "deck_name": "Deck_Alpha", "orig_p": 12},
    ]
    c_json_p = tmp_path / "contract_multi.json"
    c_json_p.write_text(json.dumps(c_multi, ensure_ascii=False), encoding="utf-8")
    build_spec_template(c_multi, contract_path=c_json_p)
    assert c_multi["unique_deck_count"] == 2
    disk_contract = json.loads(c_json_p.read_text(encoding="utf-8"))
    assert disk_contract["unique_deck_count"] == 2
    assert compute_unique_deck_count(c_multi["slide_scenes"], custom_user_template=True) == 1

    # 3. CLI `assemble --template` writes top-level unique_deck_count to contract.json and stdout
    assembled_p = tmp_path / "cli_assembled.pptx"
    cli_contract_p = tmp_path / "cli_contract.json"
    cli_spec_tpl_p = tmp_path / "cli_spec_template.json"
    rc = cli_main([
        "assemble",
        "--topic", "跨尺度物理场智能建模",
        "--mode", "scientific",
        "--template", str(src_pptx),
        "--slides", "1,2,3",
        "--scenes", "cover,tech_architecture,closing",
        "--skip-fonts",
        "-o", str(assembled_p),
        "--contract", str(cli_contract_p),
        "--spec-template", str(cli_spec_tpl_p),
    ])
    assert rc == 0
    cli_out = json.loads(capsys.readouterr().out)
    assert cli_out["unique_deck_count"] == 1
    cli_c_obj = json.loads(cli_contract_p.read_text(encoding="utf-8"))
    assert cli_c_obj["unique_deck_count"] == 1
    assert "chapter_plan" in cli_c_obj


def test_toc_extra_item_auto_trimming_6_to_3_and_rewrite_hiding(tmp_path: Path) -> None:
    """6-item template TOC + 3 section_divider chapters trims items 04..06 (+ badges + sub-captions) into hide_slots."""
    prs = _new_widescreen_prs()
    blank = prs.slide_layouts[6]

    # S1: Cover
    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 80, 180, 680, 72, "检索增强生成系统汇报", 42, bold=True)

    # S2: 6-item TOC (with badges 01..06, 6 titles, and 6 English sub-captions)
    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 60, 32, 220, 46, "汇报目录", 30, bold=True)
    for idx in range(6):
        col = 0 if idx < 3 else 1
        row = idx % 3
        bx = 75.0 + col * 430.0
        by = 125.0 + row * 115.0
        _add_textbox(s2, bx, by, 48, 38, f"0{idx + 1}", 22, bold=True)
        _add_textbox(s2, bx + 60, by, 240, 32, f"原模板章节标题{idx + 1}", 18, bold=True)
        _add_textbox(s2, bx + 60, by + 34, 240, 22, f"SECTION SUBTITLE {idx + 1}", 10)

    # S3, S5, S7: 3 cloned section_divider slides (all originally labeled "02")
    # S4, S6, S8: content slides; S9: closing
    scene_defs = [
        (3, "section_divider"),
        (4, "pain_points"),
        (5, "section_divider"),
        (6, "tech_architecture"),
        (7, "section_divider"),
        (8, "experimental_results"),
        (9, "closing"),
    ]
    for s_no, sc_name in scene_defs:
        sl = prs.slides.add_slide(blank)
        if sc_name == "section_divider":
            _add_textbox(sl, 110, 185, 80, 56, "02", 40, bold=True)
            _add_textbox(sl, 210, 192, 460, 48, "原模板第二章标题", 30, bold=True)
        elif sc_name == "closing":
            _add_textbox(sl, 260, 210, 440, 70, "感谢聆听", 44, bold=True)
        else:
            _add_textbox(sl, 60, 34, 420, 42, f"内容页标题 {s_no}", 24, bold=True)
            _add_textbox(sl, 60, 120, 800, 200, "这里填写详细实验数据与对比结论分析。", 16)

    pptx_p = tmp_path / "toc_6_to_3.pptx"
    prs.save(pptx_p)

    slide_scenes = [
        {"slide": 1, "target_scene": "cover", "deck_name": "Academic_32", "orig_p": 1},
        {"slide": 2, "target_scene": "toc", "deck_name": "Academic_32", "orig_p": 2},
    ] + [
        {"slide": s_no, "target_scene": sc_name, "deck_name": "Academic_32", "orig_p": 4 if sc_name == "section_divider" else s_no}
        for s_no, sc_name in scene_defs
    ]

    contract = extract_slot_contract(pptx_p)
    contract["mode"] = "scientific"
    contract["slide_scenes"] = slide_scenes
    spec_tpl = build_spec_template(contract)

    s2_tpl = spec_tpl["slides"]["2"]
    s2_slots = s2_tpl["slots"]
    s2_hidden = set(s2_tpl.get("hide_slots") or [])

    # Exactly "汇报目录" + 3 chapters * (1 badge + 1 title + 1 sub-caption) = 10 slots kept; 9 excess slots hidden
    assert len(s2_slots) == 10
    assert len(s2_hidden) == 9
    joined_s2_vals = " ".join(str(v) for v in s2_slots.values())
    for kept_num in ("01", "02", "03"):
        assert kept_num in s2_slots.values()
    for trimmed_num in ("04", "05", "06"):
        assert trimmed_num not in s2_slots.values()
    for trimmed_idx in (4, 5, 6):
        assert f"原模板章节标题{trimmed_idx}" not in joined_s2_vals
        assert f"SECTION SUBTITLE {trimmed_idx}" not in joined_s2_vals

    # Verify chapter_plan maps chapters 1..3 cleanly to dividers on slides 3, 5, 7
    ch_plan = contract["chapter_plan"]
    assert len(ch_plan) == 3
    assert [c["chapter_index"] for c in ch_plan] == [1, 2, 3]
    assert [c["divider_slide"] for c in ch_plan] == [3, 5, 7]

    # Verify monotonic divider numbering (01, 02, 03 — never cloned 02, 02, 02)
    assert spec_tpl["slides"]["3"]["slots"][ch_plan[0]["divider_num_slot_id"]] == "01"
    assert spec_tpl["slides"]["5"]["slots"][ch_plan[1]["divider_num_slot_id"]] == "02"
    assert spec_tpl["slides"]["7"]["slots"][ch_plan[2]["divider_num_slot_id"]] == "03"

    # Simulate a weak LLM filling ONLY exposed slots in spec_template literally
    filled_spec = json.loads(json.dumps(spec_tpl))
    chapter_names = ["检索架构背景", "端到端联合训练", "知识密集型评测"]
    for ch_rec, ch_title in zip(ch_plan, chapter_names):
        filled_spec["slides"]["2"]["slots"][ch_rec["toc_slot_id"]] = ch_title
        div_s_str = str(ch_rec["divider_slide"])
        filled_spec["slides"][div_s_str]["slots"][ch_rec["divider_title_slot_id"]] = ch_title
    for s_key, sl_obj in filled_spec["slides"].items():
        for sid_k, val_k in list(sl_obj["slots"].items()):
            if isinstance(val_k, str) and val_k.startswith("["):
                sl_obj["slots"][sid_k] = strip_slot_template_prefix(val_k) or "核心模块结论"

    c_out = tmp_path / "toc_6_to_3_contract.json"
    c_out.write_text(json.dumps(contract, ensure_ascii=False), encoding="utf-8")
    filled_spec["contract"] = str(c_out)
    rewritten_p = tmp_path / "toc_6_to_3_rewritten.pptx"
    res = rewrite_deck_in_place(pptx_p, filled_spec, rewritten_p)
    assert rewritten_p.is_file()
    assert res["audit"]["hard_issues"] == 0

    prs_after = Presentation(str(rewritten_p))
    s2_texts_after = " | ".join(
        sh.text_frame.text.strip()
        for sh in prs_after.slides[1].shapes
        if sh.has_text_frame and sh.text_frame.text.strip()
    )
    for ch_title in chapter_names:
        assert ch_title in s2_texts_after
    for trimmed_tok in ("04", "05", "06", "原模板章节标题4", "原模板章节标题5", "原模板章节标题6"):
        assert trimmed_tok not in s2_texts_after


def test_multicolumn_toc_badge_order_sorting_and_undividered_ch1(tmp_path: Path) -> None:
    """2-column column-major TOC (01/02 left + 03/04 right) sorts strictly 01->02->03->04, never 01->03->02->04."""
    prs = _new_widescreen_prs()
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 80, 180, 620, 68, "大模型推理系统专题", 40, bold=True)

    # S2: Column-major 2-column TOC:
    # Top row has 01 (left, y=140) and 03 (right, y=140)
    # Bottom row has 02 (left, y=285) and 04 (right, y=285)
    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 60, 32, 200, 44, "目录", 28, bold=True)
    # Add in row-major DOM order to maximize difficulty
    _add_textbox(s2, 80, 140, 52, 36, "01", 22, bold=True)
    _add_textbox(s2, 142, 142, 240, 34, "第一部分原始文案", 18, bold=True)
    _add_textbox(s2, 520, 140, 52, 36, "03", 22, bold=True)
    _add_textbox(s2, 582, 142, 240, 34, "第三部分原始文案", 18, bold=True)
    _add_textbox(s2, 80, 285, 52, 36, "02", 22, bold=True)
    _add_textbox(s2, 142, 287, 240, 34, "第二部分原始文案", 18, bold=True)
    _add_textbox(s2, 520, 285, 52, 36, "04", 22, bold=True)
    _add_textbox(s2, 582, 287, 240, 34, "第四部分原始文案", 18, bold=True)

    # S3: un-dividered Chapter 1 content slide right after TOC!
    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 60, 36, 360, 40, "首章正文背景分析", 24, bold=True)
    _add_textbox(s3, 60, 120, 780, 180, "首章不设独立过渡页直接进入背景阐述。", 16)

    # S4 (Chapter 2 divider) & S6 (Chapter 3 divider) cloned with Chinese "第二部分"
    for s_i in range(4, 8):
        sl = prs.slides.add_slide(blank)
        if s_i in (4, 6):
            _add_textbox(sl, 120, 180, 160, 48, "第二部分", 26, bold=True)
            _add_textbox(sl, 120, 242, 480, 52, "克隆过渡页标题", 32, bold=True)
        elif s_i == 7:
            _add_textbox(sl, 260, 210, 420, 68, "感谢审阅", 42, bold=True)
        else:
            _add_textbox(sl, 60, 36, 360, 40, f"正文页 {s_i}", 24, bold=True)
            _add_textbox(sl, 60, 120, 780, 180, "章节核心实验分析内容。", 16)

    pptx_p = tmp_path / "col_major_toc.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    contract["slide_scenes"] = [
        {"slide": 1, "target_scene": "cover", "deck_name": "D1", "orig_p": 1},
        {"slide": 2, "target_scene": "toc", "deck_name": "D1", "orig_p": 2},
        {"slide": 3, "target_scene": "pain_points", "deck_name": "D1", "orig_p": 3},
        {"slide": 4, "target_scene": "section_divider", "deck_name": "D1", "orig_p": 4},
        {"slide": 5, "target_scene": "tech_architecture", "deck_name": "D1", "orig_p": 5},
        {"slide": 6, "target_scene": "section_divider", "deck_name": "D1", "orig_p": 4},
        {"slide": 7, "target_scene": "closing", "deck_name": "D1", "orig_p": 9},
    ]
    spec_tpl = build_spec_template(contract)

    # D = 2 dividers (S4, S6), with S3 content between TOC (S2) and first divider (S4) -> K = D + 1 = 3!
    # Item 04 + its title MUST be auto-hidden, while 01, 02, 03 appear in strict 1->2->3 order!
    s2_items = list(spec_tpl["slides"]["2"]["slots"].items())
    assert s2_items[0][1] == "目录"
    assert s2_items[1][1] == "01"
    assert "第1章目录项-对应第3页首章正文" in s2_items[2][1]
    assert "第一部分原始文案" in s2_items[2][1]
    assert s2_items[3][1] == "02"
    assert "第2章目录项-对应第4页过渡页" in s2_items[4][1]
    assert "第二部分原始文案" in s2_items[4][1]
    assert s2_items[5][1] == "03"
    assert "第3章目录项-对应第6页过渡页" in s2_items[6][1]
    assert "第三部分原始文案" in s2_items[6][1]
    assert len(s2_items) == 7
    assert len(spec_tpl["slides"]["2"]["hide_slots"]) == 2

    # Dividers on S4 & S6 correspond to Chapters 2 & 3 -> numbered "第二部分", "第三部分" and annotated accordingly
    ch_plan = contract["chapter_plan"]
    assert len(ch_plan) == 3
    assert ch_plan[0]["divider_slide"] is None
    assert ch_plan[1]["divider_slide"] == 4
    assert ch_plan[2]["divider_slide"] == 6
    assert spec_tpl["slides"]["4"]["slots"][ch_plan[1]["divider_num_slot_id"]] == "第二部分"
    assert spec_tpl["slides"]["6"]["slots"][ch_plan[2]["divider_num_slot_id"]] == "第三部分"
    assert "第2章过渡页主标题-须与目录第2项一致" in spec_tpl["slides"]["4"]["slots"][ch_plan[1]["divider_title_slot_id"]]
    assert "第3章过渡页主标题-须与目录第3项一致" in spec_tpl["slides"]["6"]["slots"][ch_plan[2]["divider_title_slot_id"]]

    # Prefix stripper cleanly removes the new chapter-order budget hint prefix
    assert strip_slot_template_prefix(s2_items[4][1]) == "第二部分原始文案"

    # Also verify 0-divider 2-column TOC still sorts strictly 01->02->03->04 while keeping standard 目录章节项 role tag
    no_div_contract = extract_slot_contract(pptx_p)
    no_div_tpl = build_spec_template(no_div_contract)
    nd_vals = list(no_div_tpl["slides"]["2"]["slots"].values())
    assert nd_vals[0] == "目录"
    assert [nd_vals[1], nd_vals[3], nd_vals[5], nd_vals[7]] == ["01", "02", "03", "04"]
    assert "第一部分原始文案" in nd_vals[2] and nd_vals[2].startswith("[目录章节项 18pt | 1行<=")
    assert "第二部分原始文案" in nd_vals[4]
    assert "第三部分原始文案" in nd_vals[6]
    assert "第四部分原始文案" in nd_vals[8]


def test_closing_slide_multicard_shielding_20_slots_to_le_4(tmp_path: Path) -> None:
    """Closing slide with 20 text slots (multi-card template page) exposes <= 4 slots and hides all excess cards."""
    prs = _new_widescreen_prs()
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 80, 180, 600, 70, "智能无人系统项目汇报", 40, bold=True)

    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 60, 36, 400, 42, "系统指标总览", 24, bold=True)
    _add_textbox(s2, 60, 120, 760, 180, "全天候自主导航与多机协同架构。", 16)

    # S3: Closing slide polluted with 20 slots (title + subtitle + 4*4 card slots + 2 metadata slots)
    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 240, 52, 480, 56, "感谢各位专家批评指正", 36, bold=True)
    _add_textbox(s3, 280, 114, 400, 30, "恳请各位评委老师提出宝贵意见", 16)
    for c_i in range(4):
        cx = 55.0 + c_i * 220.0
        _add_textbox(s3, cx, 175, 42, 30, f"0{c_i + 1}", 18, bold=True)
        _add_textbox(s3, cx + 46, 175, 150, 30, f"卡片小标题{c_i + 1}", 16, bold=True)
        _add_textbox(s3, cx, 215, 196, 85, f"原模板残留卡片详细说明文案段落内容{c_i + 1}。", 12)
        _add_textbox(s3, cx, 310, 196, 32, f"附加指标标签{c_i + 1}", 11)
    _add_textbox(s3, 250, 470, 220, 26, "汇报人：课题组团队", 12)
    _add_textbox(s3, 500, 470, 210, 26, "日期：2026年06月", 12)

    pptx_p = tmp_path / "closing_20_slots.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    contract["slide_scenes"] = [
        {"slide": 1, "target_scene": "cover", "deck_name": "D_Close", "orig_p": 1},
        {"slide": 2, "target_scene": "tech_architecture", "deck_name": "D_Close", "orig_p": 5},
        {"slide": 3, "target_scene": "closing", "deck_name": "D_Close", "orig_p": 18},
    ]
    assert len(contract["slides"][2]["slots"]) == 20

    spec_tpl = build_spec_template(contract)
    s3_tpl = spec_tpl["slides"]["3"]
    exposed_slots = s3_tpl["slots"]
    hidden_slots = s3_tpl.get("hide_slots") or []

    assert 1 <= len(exposed_slots) <= 4
    assert len(exposed_slots) + len(hidden_slots) == 20
    exposed_joined = " ".join(str(v) for v in exposed_slots.values())
    assert "感谢各位专家批评指正" in exposed_joined
    assert "卡片小标题" not in exposed_joined
    assert "原模板残留卡片" not in exposed_joined


def test_overlapping_pic_deduplication_and_grpsp_pic_discovery(tmp_path: Path) -> None:
    """Overlapping <p:pic> boxes (>=25% overlap) expose only primary frame; <p:grpSp>//<p:pic> smooth cutouts are discovered."""
    prs = _new_widescreen_prs()
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 80, 180, 620, 68, "实验图表版式保护测试", 40, bold=True)

    # S2: Two overlapping <p:pic> candidates (s12 S07 geometry: 420x250 primary + 330x200 stacked on top)
    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 60, 34, 420, 42, "检索增强实验结果", 24, bold=True)
    s2.shapes.add_picture(_make_textured_photo_bytes(101), Pt(430), Pt(140), Pt(440), Pt(260))
    s2.shapes.add_picture(_make_textured_photo_bytes(102), Pt(470), Pt(165), Pt(340), Pt(210))

    # S3: 3 smooth transparent cutout battery/apparatus renders nested inside a <p:grpSp> (s15 S05 geometry)
    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 60, 34, 420, 42, "全固态电池样品表征", 24, bold=True)
    grp = s3.shapes.add_group_shape()
    for idx_g in range(3):
        grp.shapes.add_picture(
            _make_smooth_cutout_render_bytes(idx_g * 35),
            Pt(70 + idx_g * 285),
            Pt(155),
            Pt(220),
            Pt(165),
        )

    s4 = prs.slides.add_slide(blank)
    _add_textbox(s4, 260, 210, 420, 68, "感谢聆听", 42, bold=True)

    pptx_p = tmp_path / "overlap_and_grp.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    contract["mode"] = "scientific"
    contract["slide_scenes"] = [
        {"slide": 1, "target_scene": "cover", "deck_name": "D_Pic", "orig_p": 1},
        {"slide": 2, "target_scene": "experimental_results", "deck_name": "D_Pic", "orig_p": 7},
        {"slide": 3, "target_scene": "experimental_results", "deck_name": "D_Pic", "orig_p": 5},
        {"slide": 4, "target_scene": "closing", "deck_name": "D_Pic", "orig_p": 12},
    ]
    spec_tpl = build_spec_template(contract)

    # S2: Only pic 0 (larger 440x260 frame) is exposed in pics; overlapping pic 1 is in hide_pics
    s2_tpl = spec_tpl["slides"]["2"]
    assert list(s2_tpl["pics"].keys()) == ["0"]
    assert 1 in s2_tpl["hide_pics"]
    assert "overlapping_duplicate_pics" in s2_tpl["pic_guide"]

    # S3: All 3 smooth cutout renders inside <p:grpSp> are discovered as content_photo (not lighting_overlay!)
    s3_pics = contract["slides"][2]["replaceable_pics"]
    assert len(s3_pics) == 3
    assert [p["role"] for p in s3_pics] == ["content_photo", "content_photo", "content_photo"]
    assert set(spec_tpl["slides"]["3"]["pics"].keys()) == {"0", "1", "2"}


def test_picture_placeholder_and_redx_empty_frame_materialization_and_cleanup(tmp_path: Path) -> None:
    """<p:ph type='pic'/> and >=110x80pt empty framed boxes with <48x48pt red-X icons expose picture slots and scrub red-X."""
    prs = _new_widescreen_prs()
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 80, 180, 620, 68, "学术答辩占位图框测试", 40, bold=True)

    s2 = prs.slides.add_slide(blank)
    _add_textbox(s2, 60, 32, 420, 42, "系统对比实验图槽", 24, bold=True)
    # 1) Add an empty framed rectangle (340x220pt) containing a tiny 24x24pt red-X icon + an orphan 20x20pt red-X icon
    rect = s2.shapes.add_shape(1, Pt(70), Pt(140), Pt(340), Pt(220))
    rect.fill.solid()
    rect.fill.fore_color.rgb = RGBColor(0xF5, 0xF7, 0xFA)
    s2.shapes.add_picture(_make_redx_broken_icon_bytes(), Pt(228), Pt(238), Pt(24), Pt(24))
    # Standalone tiny red-X icon outside any empty frame (should be scrubbed)
    s2.shapes.add_picture(_make_redx_broken_icon_bytes(), Pt(18), Pt(500), Pt(20), Pt(20))

    s3 = prs.slides.add_slide(blank)
    _add_textbox(s3, 260, 210, 420, 68, "感谢聆听", 42, bold=True)

    pptx_p = tmp_path / "ph_and_redx.pptx"
    prs.save(pptx_p)

    # Inject a native <p:sp> with <p:ph type="pic"/> (340x220pt) on slide 2 right side
    with zipfile.ZipFile(str(pptx_p), "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist()}
    s2_root = ET.fromstring(zmap["ppt/slides/slide2.xml"])
    sp_tree = s2_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree is not None
    ph_sp_xml = (
        f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
        f'  <p:nvSpPr>'
        f'    <p:cNvPr id="991" name="Picture Placeholder 8"/>'
        f'    <p:cNvSpPr/>'
        f'    <p:nvPr><p:ph type="pic" idx="14"/></p:nvPr>'
        f'  </p:nvSpPr>'
        f'  <p:spPr>'
        f'    <a:xfrm>'
        f'      <a:off x="{int(480 * EMU_PER_PT)}" y="{int(140 * EMU_PER_PT)}"/>'
        f'      <a:ext cx="{int(340 * EMU_PER_PT)}" cy="{int(220 * EMU_PER_PT)}"/>'
        f'    </a:xfrm>'
        f'    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        f'    <a:noFill/>'
        f'    <a:ln w="12700"><a:solidFill><a:srgbClr val="B0BEC5"/></a:solidFill></a:ln>'
        f'  </p:spPr>'
        f'</p:sp>'
    )
    sp_tree.append(ET.fromstring(ph_sp_xml))
    zmap["ppt/slides/slide2.xml"] = ET.tostring(s2_root, xml_declaration=True, encoding="UTF-8")
    with zipfile.ZipFile(str(pptx_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    # Even BEFORE materialization, extract_slot_contract discovers BOTH 340x220 picture placeholder frames
    raw_contract = extract_slot_contract(pptx_p)
    raw_s2_content_pics = [p for p in raw_contract["slides"][1]["replaceable_pics"] if p["role"] == "content_photo"]
    assert len(raw_s2_content_pics) == 2

    # Materialize placeholders in-place: converts both 340x220 frames to replaceable blipFills and deletes red-X <p:pic>s
    mat_count = materialize_picture_placeholders_in_pptx(pptx_p)
    assert mat_count == 2

    mat_contract = extract_slot_contract(pptx_p)
    mat_contract["mode"] = "scientific"
    mat_spec_tpl = build_spec_template(mat_contract)
    assert len(mat_spec_tpl["slides"]["2"]["pics"]) == 2

    # Verify rewriting both materialized placeholder frames with paper figures works end-to-end
    fig_a = tmp_path / "fig_a.png"
    fig_b = tmp_path / "fig_b.png"
    fig_a.write_bytes(_make_textured_photo_bytes(201, 640, 420).getvalue())
    fig_b.write_bytes(_make_textured_photo_bytes(202, 640, 420).getvalue())
    for idx_k, fig_p in zip(sorted(mat_spec_tpl["slides"]["2"]["pics"].keys()), (fig_a, fig_b)):
        mat_spec_tpl["slides"]["2"]["pics"][idx_k]["src"] = str(fig_p)
    for sl_obj in mat_spec_tpl["slides"].values():
        for sid_k, val_k in list(sl_obj["slots"].items()):
            if isinstance(val_k, str) and val_k.startswith("["):
                sl_obj["slots"][sid_k] = strip_slot_template_prefix(val_k) or "实验分析"

    out_pptx = tmp_path / "ph_rewritten.pptx"
    rw_res = rewrite_deck_in_place(pptx_p, mat_spec_tpl, out_pptx)
    assert out_pptx.is_file()
    assert rw_res["pics_replaced"] == 2


def test_extreme_aspect_ratio_contain_fallback_and_dark_cutout_feathering() -> None:
    """Extreme AR mismatch (>=2.0x) auto-switches cover->contain; dark rectangular cutout with >75% opaque border feathers edges."""
    # 1. Extreme AR mismatch: landscape chart (480x240, AR=2.0) into tall narrow slot (140x380pt, AR=0.368 -> ratio=5.43 >= 2.0)
    wide_img = Image.new("RGB", (480, 240), (245, 247, 250))
    dr = ImageDraw.Draw(wide_img)
    # Leftmost red marker bar & rightmost blue marker bar that would be cropped off by `cover`!
    dr.rectangle([6, 30, 28, 210], fill=(230, 35, 35))
    dr.rectangle([452, 30, 474, 210], fill=(25, 95, 230))
    buf = io.BytesIO()
    wide_img.save(buf, format="PNG")

    out_bytes, ext = composite_replacement_image(
        wide_img,
        box_pt=(80.0, 120.0, 140.0, 380.0),
        fit_mode="cover",
        blend_mode="auto",
        is_dark_stage=False,
    )
    assert ext == "png"
    comp = Image.open(io.BytesIO(out_bytes)).convert("RGBA")
    arr = np.asarray(comp)
    # Both the left red marker and right blue marker MUST remain visible inside the contained canvas!
    red_hits = (arr[..., 3] > 200) & (arr[..., 0] > 200) & (arr[..., 1] < 70)
    blue_hits = (arr[..., 3] > 200) & (arr[..., 2] > 200) & (arr[..., 0] < 70)
    assert int(red_hits.sum()) > 50
    assert int(blue_hits.sum()) > 50

    # 2. Dark-stage cutout on 3D pedestal with non-uniform dark background that resists chroma keying
    rng = np.random.default_rng(77)
    h_d, w_d = 260, 340
    yy, xx = np.mgrid[0:h_d, 0:w_d]
    dark_arr = np.zeros((h_d, w_d, 3), dtype=np.uint8)
    # Multi-hue textured border gradient (cyan top-left to purple bottom-right + high-variance noise) so border cannot key cleanly
    dark_arr[..., 0] = np.clip(28 + (xx * 130 // w_d) + rng.integers(-28, 29, size=(h_d, w_d)), 5, 220)
    dark_arr[..., 1] = np.clip(95 - (yy * 65 // h_d) + rng.integers(-28, 29, size=(h_d, w_d)), 5, 220)
    dark_arr[..., 2] = np.clip(55 + ((xx + yy) * 90 // (w_d + h_d)) + rng.integers(-28, 29, size=(h_d, w_d)), 10, 235)
    # Bright glowing subject in center
    center_mask = ((xx - w_d * 0.5) / 85.0) ** 2 + ((yy - h_d * 0.5) / 65.0) ** 2 <= 1.0
    dark_arr[center_mask] = [80, 210, 250]
    dark_im = Image.fromarray(dark_arr)

    cut_bytes, cut_ext = composite_replacement_image(
        dark_im,
        box_pt=(520.0, 140.0, 320.0, 240.0),
        fit_mode="contain",
        blend_mode="cutout",
        stage_bg_rgb=(11, 19, 43),
        is_dark_stage=True,
    )
    assert cut_ext == "png"
    cut_im = Image.open(io.BytesIO(cut_bytes)).convert("RGBA")
    cut_a = np.asarray(cut_im)[..., 3]
    # Outer corners/edges are smoothly feathered transparent, while center subject remains fully opaque
    assert int(cut_a[0, 0]) == 0
    assert int(cut_a[-1, -1]) == 0
    border_mean_a = float(np.concatenate([cut_a[0, :], cut_a[-1, :], cut_a[:, 0], cut_a[:, -1]]).mean())
    assert border_mean_a < 25.0
    assert int(cut_a[cut_a.shape[0] // 2, cut_a.shape[1] // 2]) == 255


def test_sanitizer_scrubs_vector_custgeom_university_crest_and_redx_icons(tmp_path: Path) -> None:
    """sanitizer.py removes multi-path custGeom (>=16 subpaths) corner crests and <48x48pt red-X icons while keeping body diagrams."""
    prs = _new_widescreen_prs()
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 140, 30, 520, 44, "新型光电材料体系研究", 26, bold=True)
    # Tiny standalone red-X broken placeholder icon
    s1.shapes.add_picture(_make_redx_broken_icon_bytes(), Pt(42), Pt(492), Pt(24), Pt(24))

    raw_pptx = tmp_path / "vector_crest_raw.pptx"
    prs.save(raw_pptx)

    # Inject:
    # (A) Top-left square 52x52pt traced vector seal (<p:sp> with 18 <a:path>/<a:cubicBezTo> subpaths at x=28, y=18) -> MUST remove
    # (B) Large center 340x190pt vector architecture diagram (<p:sp> with 20 subpaths at x=280, y=180) -> MUST keep
    subpaths_xml = "".join(
        f'<a:path w="1000" h="1000">'
        f'<a:moveTo><a:pt x="{i * 40}" y="{i * 35}"/></a:moveTo>'
        f'<a:cubicBezTo><a:pt x="200" y="100"/><a:pt x="400" y="300"/><a:pt x="600" y="500"/></a:cubicBezTo>'
        f'<a:close/>'
        f'</a:path>'
        for i in range(18)
    )
    crest_xml = (
        f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
        f'  <p:nvSpPr><p:cNvPr id="701" name="VectorSealTopLeft"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'  <p:spPr>'
        f'    <a:xfrm><a:off x="{int(28 * EMU_PER_PT)}" y="{int(18 * EMU_PER_PT)}"/>'
        f'    <a:ext cx="{int(52 * EMU_PER_PT)}" cy="{int(52 * EMU_PER_PT)}"/></a:xfrm>'
        f'    <a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
        f'    <a:pathLst>{subpaths_xml}</a:pathLst></a:custGeom>'
        f'    <a:solidFill><a:srgbClr val="0F3D7A"/></a:solidFill>'
        f'  </p:spPr>'
        f'</p:sp>'
    )
    body_diag_xml = (
        f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
        f'  <p:nvSpPr><p:cNvPr id="702" name="BodyVectorDiagram"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'  <p:spPr>'
        f'    <a:xfrm><a:off x="{int(280 * EMU_PER_PT)}" y="{int(180 * EMU_PER_PT)}"/>'
        f'    <a:ext cx="{int(340 * EMU_PER_PT)}" cy="{int(190 * EMU_PER_PT)}"/></a:xfrm>'
        f'    <a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
        f'    <a:pathLst>{subpaths_xml}</a:pathLst></a:custGeom>'
        f'    <a:solidFill><a:srgbClr val="1E88E5"/></a:solidFill>'
        f'  </p:spPr>'
        f'</p:sp>'
    )

    with zipfile.ZipFile(str(raw_pptx), "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist()}
    s1_root = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    sp_tree = s1_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree is not None
    sp_tree.append(ET.fromstring(crest_xml))
    sp_tree.append(ET.fromstring(body_diag_xml))
    zmap["ppt/slides/slide1.xml"] = ET.tostring(s1_root, xml_declaration=True, encoding="UTF-8")
    with zipfile.ZipFile(str(raw_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    clean_pptx = tmp_path / "vector_crest_clean.pptx"
    stats = sanitize_pptx_file(raw_pptx, clean_pptx)
    assert stats["corner_logos_removed"] >= 2

    with zipfile.ZipFile(str(clean_pptx), "r") as zchk:
        s1_after = ET.fromstring(zchk.read("ppt/slides/slide1.xml"))
    names_after = {
        (nv.get("name") or "")
        for nv in s1_after.findall(f".//{{{P_NS}}}cNvPr")
    }
    assert "VectorSealTopLeft" not in names_after
    assert "BodyVectorDiagram" in names_after
    assert s1_after.findall(f".//{{{P_NS}}}pic") == []


def test_scientific_dense_legacy_sample_grid_autohide_and_part_prefix_numbering(tmp_path: Path) -> None:
    """In scientific mode, 1 primary plot + 6 small legacy sample thumbnails exposes only the primary plot; PART 02 renumbers monotonically."""
    prs = _new_widescreen_prs()
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _add_textbox(s1, 80, 180, 620, 68, "国家自然科学基金项目汇报", 40, bold=True)

    # S2 & S3: Two cloned section_divider slides using English "PART 02"
    for _ in range(2):
        sd = prs.slides.add_slide(blank)
        _add_textbox(sd, 110, 180, 180, 48, "PART 02", 32, bold=True)
        _add_textbox(sd, 110, 240, 480, 48, "克隆章节主标题", 28, bold=True)

    # S4: Content slide with 6 medium-small (178x105pt, >165pt portrait cap) legacy sample thumbnails + 1 primary (281x185pt) figure frame
    s4 = prs.slides.add_slide(blank)
    _add_textbox(s4, 60, 32, 420, 42, "代表性实验与成果转化", 24, bold=True)
    for idx_t in range(6):
        r_i, c_i = divmod(idx_t, 3)
        s4.shapes.add_picture(
            _make_textured_photo_bytes(300 + idx_t, 260, 160),
            Pt(36.0 + c_i * 188.0),
            Pt(201.0 + r_i * 115.0),
            Pt(178.0),
            Pt(105.0),
        )
    s4.shapes.add_picture(_make_textured_photo_bytes(399, 480, 320), Pt(624.0), Pt(233.0), Pt(281.0), Pt(185.0))

    s5 = prs.slides.add_slide(blank)
    _add_textbox(s5, 260, 210, 420, 68, "感谢聆听", 42, bold=True)

    pptx_p = tmp_path / "sci_legacy_grid.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    contract["mode"] = "scientific"
    contract["slide_scenes"] = [
        {"slide": 1, "target_scene": "cover", "deck_name": "NSFC_3", "orig_p": 1},
        {"slide": 2, "target_scene": "section_divider", "deck_name": "NSFC_3", "orig_p": 14},
        {"slide": 3, "target_scene": "section_divider", "deck_name": "NSFC_3", "orig_p": 14},
        {"slide": 4, "target_scene": "case_impact", "deck_name": "NSFC_3", "orig_p": 3},
        {"slide": 5, "target_scene": "closing", "deck_name": "NSFC_3", "orig_p": 12},
    ]
    spec_tpl = build_spec_template(contract)

    # Cloned "PART 02" dividers renumber monotonically to "PART 01", "PART 02"
    ch_plan = contract["chapter_plan"]
    assert spec_tpl["slides"]["2"]["slots"][ch_plan[0]["divider_num_slot_id"]] == "PART 01"
    assert spec_tpl["slides"]["3"]["slots"][ch_plan[1]["divider_num_slot_id"]] == "PART 02"

    # Slide 4 exposes ONLY pic 6 (the 281x185pt primary plot) and auto-hides pics 0..5 (the 6 small sample thumbnails)
    s4_tpl = spec_tpl["slides"]["4"]
    assert list(s4_tpl["pics"].keys()) == ["6"]
    assert set(range(6)) <= set(s4_tpl["hide_pics"])
    assert "legacy_sample_grid_pics" in s4_tpl["pic_guide"]


def test_track_b_owned_files_have_zero_middle_dots() -> None:
    repo_root = Path(__file__).resolve().parents[1]
    owned = [
        "src/openppt/rewriter/slot_contract.py",
        "src/openppt/visuals/visual_compositor.py",
        "src/openppt/privacy/sanitizer.py",
        "src/openppt/cli.py",
        "tests/test_v06_contract_and_pic_foolproofing.py",
    ]
    for rel in owned:
        text = (repo_root / rel).read_text(encoding="utf-8")
        assert chr(0xB7) not in text, f"Middle-dot U+00B7 found in {rel}"
        assert chr(0x30FB) not in text, f"Middle-dot U+30FB found in {rel}"

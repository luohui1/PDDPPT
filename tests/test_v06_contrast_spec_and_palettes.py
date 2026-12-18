"""Unit and integration tests for OpenPPT v0.6.0 Track-C Foolproof Engine:
1. Full-luminance-range WCAG contrast self-healing across <p:sp> and <a:tbl> cells (including slideLayout dark backdrops).
2. Anti-truncation & anti-orphan-wrap typography auto-fit (eliminating CONTE/NT wraps and clip truncation).
3. Foolproof rewrite_spec alias normalization & fail-fast ValueError on unknown schema keys.
4. Deterministic TOC & cloned section_divider monotonic re-numbering and TOC-to-divider title fallback.
5. Chart-over-title collision downward auto-clearance across visible chart frames.
6. 36 researched elite PPTX palettes (WCAG >= 4.5:1) and consulting tonal + cool-slate + 1 focal accent chart ramps.
"""
from __future__ import annotations

import io
from pathlib import Path
import zipfile

from lxml import etree as ET
from PIL import Image
import pytest

from openppt.engines.charts_tables import (
    _is_consulting_tonal_focal_ramp,
    _resolve_series_palette,
    build_consulting_tonal_series_ramp,
)
from openppt.engines.composer import build_deck
from openppt.ir import ChartSeriesSpec, ChartSpec
from openppt.ooxml.package import A_NS, C_NS, P_NS, Package
from openppt.palettes import (
    PALETTES,
    get_palette,
    oklab_distance,
    wcag_contrast,
)
from openppt.rewriter.faithful_rewriter import (
    _estimate_line_visual_width_pt,
    normalize_rewrite_spec,
    rewrite_assembled_deck,
    rewrite_deck_in_place,
)
from openppt.rewriter.slot_contract import _iter_tree_world

EMU_PER_PT = 12700

NEW_36_PALETTE_IDS: tuple[str, ...] = (
    # Group 1: Big-Tech Keynote & SaaS (10)
    "apple_keynote_obsidian",
    "apple_titanium_slate",
    "linear_obsidian_indigo",
    "vercel_geist_carbon",
    "medtech_ice_cyan_void",
    "supabase_infra_graphite",
    "stripe_indigo_light",
    "figma_config_product",
    "yc_pitch_editorial",
    "coinbase_enterprise_light",
    # Group 2: Consulting, Executive & DataViz (8)
    "mckinsey_electric_navy",
    "mckinsey_classic_heritage",
    "bcg_forest_jade",
    "bain_executive_crimson",
    "ft_warm_parchment",
    "economist_cobalt_coral",
    "goldman_ice_navy",
    "bloomberg_dark_terminal",
    # Group 3: Scientific & Academic Journals (10)
    "nature_prussian_slate",
    "lancet_navy_rose",
    "science_oxford_ochre",
    "nejm_crimson_warmgray",
    "cell_bioteal_sage",
    "academic_royal_plum",
    "eth_minimalist_ink_ice",
    "okabe_ito_universal",
    "paul_tol_muted_editorial",
    "mit_jama_graphite_cardinal",
    # Group 4: Behance Editorial, Biotech, CleanTech & Neo-Chinese (8)
    "biotech_ice_mint",
    "genomic_obsidian_cyan",
    "esg_botanical_sage",
    "cleantech_deep_pine",
    "editorial_warm_terracotta",
    "pitch_cobalt_ivory",
    "hardware_titanium_gold",
    "neochinese_cinnabar_gold",
)

SHORTHAND_PALETTE_ALIASES: tuple[str, ...] = (
    "keynote_obsidian",
    "linear_indigo",
    "stripe_clarity",
    "mckinsey_electric_navy",
    "bcg_forest_emerald",
    "ft_warm_parchment",
    "nature_prussian_slate",
    "lancet_navy_rose",
    "okabe_ito_cvd",
    "biotech_ice_mint",
)


def _build_seed_zmap(tmp_path: Path, *, with_chart: bool = False) -> dict[str, bytes]:
    slides_brief: list[dict] = [
        {"archetype": "cover", "title": "边缘视觉架构报告", "subtitle": "基准测试母版", "kicker": "TECH REPORT"},
        {
            "archetype": "three_cards",
            "chapter_index": 1,
            "kicker": "OVERVIEW",
            "title": "关键能力矩阵",
            "units": [
                {"metric": "92%", "title": "特征提取", "body": "多尺度窗口自注意力"},
                {"metric": "4.2ms", "title": "低延迟", "body": "算子融合端侧推理"},
                {"metric": "1.8x", "title": "能效比", "body": "混合精度量化部署"},
            ],
        },
    ]
    if with_chart:
        slides_brief.append(
            {
                "archetype": "data_chart",
                "chapter_index": 1,
                "kicker": "BENCHMARK",
                "title": "下游任务精度对比",
                "chart": {
                    "chart_type": "bar",
                    "title": "mIoU (%)",
                    "categories": ["ADE20K", "Cityscapes", "COCO"],
                    "series": [
                        {"name": "Swin-T", "values": [45.8, 81.3, 50.4]},
                        {"name": "ResNet50", "values": [42.1, 78.5, 46.2]},
                    ],
                },
                "bullets": ["移位窗口显著提升密集预测表现", "计算复杂度随分辨率线性增长"],
            }
        )
    slides_brief.append({"archetype": "cover", "title": "感谢观看", "subtitle": "欢迎交流指导", "kicker": "THANKS"})
    brief = {
        "topic": "边缘视觉架构报告",
        "subtitle": "基准测试母版",
        "presenter": "系统架构组",
        "institution": "视觉智能中心",
        "mode": "scientific",
        "palette": "nsfc_navy",
        "chapters": ["关键能力"],
        "slides": slides_brief,
    }
    raw_bytes, _ = build_deck(brief, out_path=tmp_path / "seed_v06.pptx", use_templates=False)
    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
        return {info.filename: zf.read(info.filename) for info in zf.infolist() if not info.is_dir()}


def _make_solid_fill(hex_rgb: str, *, alpha_val: int | None = None) -> ET._Element:
    sf = ET.Element(f"{{{A_NS}}}solidFill")
    clr = ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hex_rgb.lstrip("#").upper())
    if alpha_val is not None:
        ET.SubElement(clr, f"{{{A_NS}}}alpha", val=str(alpha_val))
    return sf


def _make_sp(
    shape_id: int,
    name: str,
    box_pt: tuple[float, float, float, float],
    *,
    text: str | None = None,
    font_pt: float = 18.0,
    bold: bool = True,
    fill_hex: str | None = None,
    txt_hex: str | None = "FFFFFF",
    txt_alpha_val: int | None = None,
    algn: str | None = None,
    tx_box: bool = False,
    l_ins_pt: float | None = None,
    r_ins_pt: float | None = None,
    horz_overflow: str | None = None,
    vert_overflow: str | None = None,
    font_latin: str | None = None,
    font_ea: str | None = None,
) -> ET._Element:
    x, y, w, h = box_pt
    sp = ET.Element(f"{{{P_NS}}}sp")
    nv = ET.SubElement(sp, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(shape_id), name=name)
    c_nv_sp = ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr")
    if tx_box:
        c_nv_sp.set("txBox", "1")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")

    sp_pr = ET.SubElement(sp, f"{{{P_NS}}}spPr")
    xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(round(x * EMU_PER_PT))), y=str(int(round(y * EMU_PER_PT))))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(round(w * EMU_PER_PT))), cy=str(int(round(h * EMU_PER_PT))))
    pg = ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", prst="rect")
    ET.SubElement(pg, f"{{{A_NS}}}avLst")
    if fill_hex is not None:
        sp_pr.append(_make_solid_fill(fill_hex))
    else:
        ET.SubElement(sp_pr, f"{{{A_NS}}}noFill")

    if text is not None:
        tb = ET.SubElement(sp, f"{{{P_NS}}}txBody")
        bp = ET.SubElement(tb, f"{{{A_NS}}}bodyPr", wrap="square", anchor="ctr")
        if l_ins_pt is not None:
            bp.set("lIns", str(int(round(l_ins_pt * EMU_PER_PT))))
        if r_ins_pt is not None:
            bp.set("rIns", str(int(round(r_ins_pt * EMU_PER_PT))))
        if horz_overflow is not None:
            bp.set("horzOverflow", horz_overflow)
        if vert_overflow is not None:
            bp.set("vertOverflow", vert_overflow)
        ET.SubElement(tb, f"{{{A_NS}}}lstStyle")
        p = ET.SubElement(tb, f"{{{A_NS}}}p")
        if algn is not None:
            ET.SubElement(p, f"{{{A_NS}}}pPr", algn=algn)
        r = ET.SubElement(p, f"{{{A_NS}}}r")
        rpr = ET.SubElement(
            r,
            f"{{{A_NS}}}rPr",
            lang="zh-CN",
            sz=str(int(round(font_pt * 100))),
            b="1" if bold else "0",
        )
        if txt_hex is not None:
            rpr.append(_make_solid_fill(txt_hex, alpha_val=txt_alpha_val))
        if font_latin:
            ET.SubElement(rpr, f"{{{A_NS}}}latin", typeface=font_latin)
        if font_ea:
            ET.SubElement(rpr, f"{{{A_NS}}}ea", typeface=font_ea)
        t = ET.SubElement(r, f"{{{A_NS}}}t")
        t.text = text
    return sp


def _make_table_gf(
    shape_id: int,
    name: str,
    box_pt: tuple[float, float, float, float],
    cells: list[list[tuple[str, str | None, str | None]]],
) -> ET._Element:
    """Build `<p:graphicFrame>` table where each cell is `(text, cell_fill_hex_or_None_for_noFill, run_hex_or_None)`."""
    x, y, w, h = box_pt
    n_rows = len(cells)
    n_cols = len(cells[0])
    gf = ET.Element(f"{{{P_NS}}}graphicFrame")
    nv = ET.SubElement(gf, f"{{{P_NS}}}nvGraphicFramePr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(shape_id), name=name)
    ET.SubElement(nv, f"{{{P_NS}}}cNvGraphicFramePr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    xf = ET.SubElement(gf, f"{{{P_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(round(x * EMU_PER_PT))), y=str(int(round(y * EMU_PER_PT))))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(round(w * EMU_PER_PT))), cy=str(int(round(h * EMU_PER_PT))))

    gr = ET.SubElement(gf, f"{{{A_NS}}}graphic")
    gd = ET.SubElement(gr, f"{{{A_NS}}}graphicData", uri="http://schemas.openxmlformats.org/drawingml/2006/table")
    tbl = ET.SubElement(gd, f"{{{A_NS}}}tbl")
    ET.SubElement(tbl, f"{{{A_NS}}}tblPr", firstRow="1")
    tgrid = ET.SubElement(tbl, f"{{{A_NS}}}tblGrid")
    col_emu = int(round((w / n_cols) * EMU_PER_PT))
    for _ in range(n_cols):
        ET.SubElement(tgrid, f"{{{A_NS}}}gridCol", w=str(col_emu))
    row_emu = int(round((h / n_rows) * EMU_PER_PT))
    for row in cells:
        tr = ET.SubElement(tbl, f"{{{A_NS}}}tr", h=str(row_emu))
        for txt_c, bg_c, fg_c in row:
            tc = ET.SubElement(tr, f"{{{A_NS}}}tc")
            tb = ET.SubElement(tc, f"{{{A_NS}}}txBody")
            ET.SubElement(tb, f"{{{A_NS}}}bodyPr")
            ET.SubElement(tb, f"{{{A_NS}}}lstStyle")
            p = ET.SubElement(tb, f"{{{A_NS}}}p")
            r = ET.SubElement(p, f"{{{A_NS}}}r")
            rpr = ET.SubElement(r, f"{{{A_NS}}}rPr", lang="zh-CN", sz="1300")
            if fg_c is not None:
                rpr.append(_make_solid_fill(fg_c))
            ET.SubElement(r, f"{{{A_NS}}}t").text = txt_c
            tc_pr = ET.SubElement(tc, f"{{{A_NS}}}tcPr")
            if bg_c is None:
                ET.SubElement(tc_pr, f"{{{A_NS}}}noFill")
            else:
                tc_pr.append(_make_solid_fill(bg_c))
    return gf


def _get_sp_run_hex(root: ET._Element, shape_name: str) -> str:
    for sp in root.findall(f".//{{{P_NS}}}sp"):
        cnv = sp.find(f".//{{{P_NS}}}cNvPr")
        if cnv is not None and cnv.get("name") == shape_name:
            clr = sp.find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
            assert clr is not None, f"Missing explicit srgbClr on {shape_name}"
            return (clr.get("val") or "").upper()
    raise AssertionError(f"Shape {shape_name!r} not found")


def test_full_luminance_range_wcag_contrast_and_table_and_slidelayout_backdrop(tmp_path: Path) -> None:
    """Verify WaveCore mid-tone blues, light-cyan cards, dark table cells, watermark skip, and slideLayout dark stage."""
    zmap = _build_seed_zmap(tmp_path)

    # Slide 2: Mid-luminance & table cell contrast matrix + minimal-intervention checks
    s2_root = ET.fromstring(zmap["ppt/slides/slide2.xml"])
    s2_tree = s2_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s2_tree is not None
    for ch in list(s2_tree):
        if ch.tag.split("}")[-1] not in ("nvGrpSpPr", "grpSpPr"):
            s2_tree.remove(ch)

    # 1) WaveCore S03/S06/S09: 166pt chapter number #006FB6 on #00569D (1.40:1) -> MUST heal to >= 5.0:1
    assert 1.30 <= wcag_contrast("006FB6", "00569D") <= 1.50
    s2_tree.append(_make_sp(9101, "WaveCorePanel", (20.0, 20.0, 280.0, 220.0), fill_hex="00569D"))
    s2_tree.append(_make_sp(9102, "WaveCoreNum166", (36.0, 30.0, 240.0, 190.0), text="01", font_pt=166.0, txt_hex="006FB6"))

    # 2) WaveCore S05: purple #9C5BCD on #0170B3 (1.21:1) -> MUST heal to >= 5.0:1
    assert 1.15 <= wcag_contrast("9C5BCD", "0170B3") <= 1.30
    s2_tree.append(_make_sp(9103, "WaveCoreMidBlueCard", (320.0, 20.0, 280.0, 110.0), fill_hex="0170B3"))
    s2_tree.append(_make_sp(9104, "WaveCorePurpleTitle", (334.0, 42.0, 250.0, 56.0), text="多模态特征对齐", font_pt=20.0, txt_hex="9C5BCD"))

    # 3) s03 (38-绿之源): light-cyan text #B8F5EA on light-cyan card #99EDE0 (~1.13:1) -> MUST heal to dark ink >= 5.0:1
    assert wcag_contrast("B8F5EA", "99EDE0") < 1.35
    s2_tree.append(_make_sp(9105, "LightCyanCard", (620.0, 20.0, 300.0, 110.0), fill_hex="99EDE0"))
    s2_tree.append(_make_sp(9106, "LightCyanOnCyanText", (636.0, 44.0, 268.0, 52.0), text="生态循环指标", font_pt=18.0, txt_hex="B8F5EA"))

    # 4) Minimal intervention preservation:
    #    - 22pt large text #0369A1 on #FFFFFF (~5.9:1, >= 3.1) -> MUST stay exact #0369A1
    #    - 13pt body text #334155 on #F8FAFC (~9.8:1, >= 4.0) -> MUST stay exact #334155
    #    - Intentional translucent watermark with <a:alpha val="18000"/> -> MUST stay untouched #006FB6
    s2_tree.append(_make_sp(9107, "ReadableWhiteCard", (320.0, 145.0, 600.0, 95.0), fill_hex="FFFFFF"))
    s2_tree.append(_make_sp(9108, "ReadableLargeAccent", (336.0, 152.0, 260.0, 38.0), text="保留原母版主色", font_pt=22.0, txt_hex="0369A1"))
    s2_tree.append(_make_sp(9109, "ReadableBodySlate", (336.0, 194.0, 260.0, 32.0), text="高可读性正文颜色不干预", font_pt=13.0, txt_hex="334155"))
    s2_tree.append(
        _make_sp(
            9110,
            "IntentionalWatermarkAlpha",
            (610.0, 148.0, 290.0, 82.0),
            text="TECH",
            font_pt=64.0,
            txt_hex="006FB6",
            txt_alpha_val=18000,
        )
    )

    # 5) WaveCore S10 Table: dark stage backdrop behind transparent cols 0..1 + explicit dark cell fill + readable light col 2
    s2_tree.append(_make_sp(9111, "TableDarkBackdrop", (20.0, 255.0, 900.0, 240.0), fill_hex="041C3C"))
    tbl_gf = _make_table_gf(
        9112,
        "WaveCoreTableS10",
        (36.0, 270.0, 868.0, 200.0),
        [
            # Row 0: col0 explicit dark #00569D with dark #0F172A text; col1 transparent noFill over #041C3C with inherited black (None); col2 light #F8FAFC with #1E293B
            [("维度指标", "00569D", "0F172A"), ("基线方案", None, None), ("本方案优势", "F8FAFC", "1E293B")],
            [("吞吐延迟", "00569D", "111827"), ("42.8 ms", None, "1F2937"), ("6.4 ms", "F8FAFC", "1E293B")],
        ],
    )
    s2_tree.append(tbl_gf)
    zmap["ppt/slides/slide2.xml"] = ET.tostring(s2_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    # Slide 3: 45-智星鸿运 pattern — white <p:bg> on slide/master, but full-bleed dark #0B132B <p:sp> on slideLayout!
    s3_root = ET.fromstring(zmap["ppt/slides/slide3.xml"])
    s3_rels = ET.fromstring(zmap["ppt/slides/_rels/slide3.xml.rels"])
    layout_part_s3 = ""
    for rel in s3_rels:
        if (rel.get("Type") or "").endswith("/slideLayout"):
            tgt = rel.get("Target") or ""
            layout_part_s3 = "ppt/slideLayouts/" + Path(tgt).name
            break
    assert layout_part_s3 in zmap
    lay_root = ET.fromstring(zmap[layout_part_s3])
    lay_tree = lay_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert lay_tree is not None
    # Insert non-placeholder full-bleed dark backdrop shape at bottom of slideLayout spTree
    lay_tree.insert(2, _make_sp(9200, "LayoutFullBleedDarkStage", (0.0, 0.0, 960.0, 540.0), fill_hex="0B132B"))
    zmap[layout_part_s3] = ET.tostring(lay_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    # Slide 3 itself has white <p:bg> (overridden visually by slideLayout shapes in PowerPoint!)
    s3_csld = s3_root.find(f"{{{P_NS}}}cSld")
    assert s3_csld is not None
    old_bg = s3_csld.find(f"{{{P_NS}}}bg")
    if old_bg is not None:
        s3_csld.remove(old_bg)
    bg_el = ET.Element(f"{{{P_NS}}}bg")
    bg_pr = ET.SubElement(bg_el, f"{{{P_NS}}}bgPr")
    bg_pr.append(_make_solid_fill("FFFFFF"))
    ET.SubElement(bg_pr, f"{{{A_NS}}}effectLst")
    s3_csld.insert(0, bg_el)

    s3_tree = s3_csld.find(f"{{{P_NS}}}spTree")
    assert s3_tree is not None
    for ch in list(s3_tree):
        if ch.tag.split("}")[-1] not in ("nvGrpSpPr", "grpSpPr"):
            s3_tree.remove(ch)
    s3_tree.append(_make_sp(9201, "SplitTitleDarkFirstChar", (80.0, 140.0, 80.0, 80.0), text="智", font_pt=44.0, txt_hex="111827"))
    s3_tree.append(_make_sp(9202, "LayoutDarkValidWhiteTitle", (170.0, 140.0, 360.0, 80.0), text="星全域协同底座", font_pt=44.0, txt_hex="FFFFFF"))
    zmap["ppt/slides/slide3.xml"] = ET.tostring(s3_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    src_pptx = tmp_path / "src_v06_contrast.pptx"
    with zipfile.ZipFile(str(src_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    out_pptx = tmp_path / "out_v06_contrast.pptx"
    report = rewrite_deck_in_place(
        src_pptx,
        {"allow_visual_warnings": True, "slides": {"2": {"slots": {}}, "3": {"slots": {}}}},
        out_pptx=out_pptx,
    )
    assert report["contrast_runs_healed"] >= 8
    assert Package(out_pptx.read_bytes()).validate() == []

    with zipfile.ZipFile(str(out_pptx), "r") as zres:
        res_s2 = ET.fromstring(zres.read("ppt/slides/slide2.xml"))
        res_s3 = ET.fromstring(zres.read("ppt/slides/slide3.xml"))

    # Mid-luminance & light-cyan healed to >= 5.0:1
    assert wcag_contrast(_get_sp_run_hex(res_s2, "WaveCoreNum166"), "00569D") >= 5.0
    assert wcag_contrast(_get_sp_run_hex(res_s2, "WaveCorePurpleTitle"), "0170B3") >= 5.0
    assert wcag_contrast(_get_sp_run_hex(res_s2, "LightCyanOnCyanText"), "99EDE0") >= 5.0

    # Minimal-intervention preservation
    assert _get_sp_run_hex(res_s2, "ReadableLargeAccent") == "0369A1"
    assert _get_sp_run_hex(res_s2, "ReadableBodySlate") == "334155"
    assert _get_sp_run_hex(res_s2, "IntentionalWatermarkAlpha") == "006FB6"

    # Table cells: cols 0 & 1 healed to light ink (>= 5.0:1 vs #00569D / #041C3C), col 2 preserved #1E293B
    tbl_out = res_s2.find(f".//{{{A_NS}}}tbl")
    assert tbl_out is not None
    for ri, tr in enumerate(tbl_out.findall(f"{{{A_NS}}}tr")):
        tcs = tr.findall(f"{{{A_NS}}}tc")
        c0_clr = tcs[0].find(f".//{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
        c1_clr = tcs[1].find(f".//{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
        c2_clr = tcs[2].find(f".//{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
        assert c0_clr is not None and wcag_contrast(c0_clr.get("val", ""), "00569D") >= 5.0, f"Row {ri} col 0 not healed"
        assert c1_clr is not None and wcag_contrast(c1_clr.get("val", ""), "041C3C") >= 5.0, f"Row {ri} col 1 not healed"
        assert c2_clr is not None and (c2_clr.get("val") or "").upper() == "1E293B"

    # Slide 3: slideLayout full-bleed dark backdrop priority preserved 100%
    assert wcag_contrast(_get_sp_run_hex(res_s3, "SplitTitleDarkFirstChar"), "0B132B") >= 5.0
    assert _get_sp_run_hex(res_s3, "LayoutDarkValidWhiteTitle") == "FFFFFF"


def test_anti_orphan_wrap_and_zero_truncation_autofit(tmp_path: Path) -> None:
    """Verify CONTENT stays single-line (never CONTE/NT), respects neighbor bounds, and never clips/truncates text."""
    zmap = _build_seed_zmap(tmp_path)
    s2_root = ET.fromstring(zmap["ppt/slides/slide2.xml"])
    s2_tree = s2_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s2_tree is not None
    for ch in list(s2_tree):
        if ch.tag.split("}")[-1] not in ("nvGrpSpPr", "grpSpPr"):
            s2_tree.remove(ch)

    # 1) Untouched TOC header "CONTENT" at 24pt bold in tight 122pt box (avail_w = 122 - 14.4 = 107.6pt; needed_w ~ 137pt, ratio ~ 1.28)
    s2_tree.append(
        _make_sp(
            9301,
            "TightContentHeader",
            (60.0, 48.0, 122.0, 38.0),
            text="CONTENT",
            font_pt=24.0,
            bold=True,
            txt_hex="0F172A",
            algn="l",
            tx_box=False,
            l_ins_pt=7.2,
            r_ins_pt=7.2,
            font_latin="HarmonyOS Sans SC",
        )
    )

    # 2) Neighbor-constrained tight box "CONTENTS" at 20pt bold next to a sibling shape 6pt to its right (must NOT collide!)
    s2_tree.append(
        _make_sp(
            9302,
            "NeighborTightContents",
            (60.0, 130.0, 118.0, 34.0),
            text="CONTENTS",
            font_pt=20.0,
            bold=True,
            txt_hex="0F172A",
            algn="l",
            tx_box=False,
            l_ins_pt=3.0,
            r_ins_pt=3.0,
        )
    )
    s2_tree.append(_make_sp(9303, "RightNeighborObstacle", (184.0, 128.0, 160.0, 38.0), fill_hex="0F3D7A", text="目录章节", font_pt=16.0))

    # 3) Clip-prone slot rewritten with "SkyGuard" and "感谢您的观看" (must clear horzOverflow/vertOverflow clip & keep full text)
    s2_tree.append(
        _make_sp(
            9304,
            "ClipProneHero",
            (60.0, 220.0, 200.0, 42.0),
            text="预设短标题",
            font_pt=26.0,
            bold=True,
            txt_hex="0F172A",
            horz_overflow="clip",
            vert_overflow="clip",
        )
    )
    zmap["ppt/slides/slide2.xml"] = ET.tostring(s2_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    src_pptx = tmp_path / "src_v06_orphan.pptx"
    with zipfile.ZipFile(str(src_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    out_pptx = tmp_path / "out_v06_orphan.pptx"
    res = rewrite_deck_in_place(
        src_pptx,
        {
            "allow_visual_warnings": True,
            "slides": {
                "2": {
                    "slots": {
                        "3": "SkyGuard 感谢您的观看",
                    }
                }
            },
        },
        out_pptx=out_pptx,
    )
    assert res["typography_shapes_autofitted"] >= 2

    with zipfile.ZipFile(str(out_pptx), "r") as zres:
        res_s2 = ET.fromstring(zres.read("ppt/slides/slide2.xml"))
    res_tree = res_s2.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert res_tree is not None

    by_name: dict[str, tuple[ET._Element, tuple[float, float, float, float]]] = {}
    for ln, el, bx in _iter_tree_world(res_tree):
        if ln == "sp":
            cnv = el.find(f".//{{{P_NS}}}cNvPr")
            if cnv is not None and cnv.get("name"):
                by_name[cnv.get("name") or ""] = (el, bx)

    # Check 1: TightContentHeader fits on 1 line, widened <= 12%, shrunk <= 18% (>= 9.5pt), wrap="none", full text "CONTENT"
    sp_c, bx_c = by_name["TightContentHeader"]
    assert "".join(t.text or "" for t in sp_c.findall(f".//{{{A_NS}}}t")) == "CONTENT"
    assert 122.0 < bx_c[2] <= 122.0 * 1.12 + 0.2
    rpr_c = sp_c.find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr")
    assert rpr_c is not None
    pt_c = int(rpr_c.get("sz", "2400")) / 100.0
    assert 24.0 * 0.82 - 0.5 <= pt_c < 24.0
    assert pt_c >= 9.5
    bp_c = sp_c.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr")
    assert bp_c is not None and bp_c.get("wrap") == "none"
    l_ins_c = int(bp_c.get("lIns", "91440")) / EMU_PER_PT
    r_ins_c = int(bp_c.get("rIns", "91440")) / EMU_PER_PT
    avail_c = bx_c[2] - l_ins_c - r_ins_c
    assert _estimate_line_visual_width_pt("CONTENT", pt_c, is_bold=True, font_name="HarmonyOS Sans SC") <= avail_c * 1.01

    # Check 2: NeighborTightContents did NOT collide with RightNeighborObstacle at x=184
    sp_n, bx_n = by_name["NeighborTightContents"]
    _, bx_obs = by_name["RightNeighborObstacle"]
    assert bx_n[0] + bx_n[2] <= bx_obs[0] - 4.5
    rpr_n = sp_n.find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr")
    assert rpr_n is not None and (int(rpr_n.get("sz", "2000")) / 100.0) < 20.0

    # Check 3: Zero text truncation and clipping attributes removed
    sp_h, _ = by_name["ClipProneHero"]
    assert "".join(t.text or "" for t in sp_h.findall(f".//{{{A_NS}}}t")) == "SkyGuard 感谢您的观看"
    bp_h = sp_h.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr")
    assert bp_h is not None
    assert bp_h.get("horzOverflow") is None
    assert bp_h.get("vertOverflow") is None


def test_rewrite_spec_alias_normalization_and_fail_fast_unknown_keys(tmp_path: Path) -> None:
    """Verify weak-LLM aliases normalize cleanly, unreplaced <FILL_IMAGE_PATH> warns gracefully, and unknown keys raise ValueError."""
    zmap = _build_seed_zmap(tmp_path)
    # Inject a replaceable content <p:pic> on slide 2
    img_init = Image.new("RGB", (320, 200), (80, 110, 150))
    buf_init = io.BytesIO()
    img_init.save(buf_init, format="PNG")
    zmap["ppt/media/init_card.png"] = buf_init.getvalue()

    ct_root = ET.fromstring(zmap["[Content_Types].xml"])
    if not any(el.get("Extension") == "png" for el in ct_root):
        ct_root.insert(0, ET.Element("{http://schemas.openxmlformats.org/package/2006/content-types}Default", Extension="png", ContentType="image/png"))
        zmap["[Content_Types].xml"] = ET.tostring(ct_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    s2_rels = ET.fromstring(zmap["ppt/slides/_rels/slide2.xml.rels"])
    ET.SubElement(
        s2_rels,
        "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship",
        Id="rId99",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target="../media/init_card.png",
    )
    zmap["ppt/slides/_rels/slide2.xml.rels"] = ET.tostring(s2_rels, encoding="UTF-8", xml_declaration=True, standalone=True)

    s2_root = ET.fromstring(zmap["ppt/slides/slide2.xml"])
    s2_tree = s2_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s2_tree is not None
    pic_xml = f"""
    <p:pic xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
      <p:nvPicPr><p:cNvPr id="9401" name="CardPhoto0"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
      <p:blipFill><a:blip r:embed="rId99"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
      <p:spPr>
        <a:xfrm><a:off x="{int(80 * EMU_PER_PT)}" y="{int(180 * EMU_PER_PT)}"/><a:ext cx="{int(260 * EMU_PER_PT)}" cy="{int(160 * EMU_PER_PT)}"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
      </p:spPr>
    </p:pic>
    """
    s2_tree.append(ET.fromstring(pic_xml))
    zmap["ppt/slides/slide2.xml"] = ET.tostring(s2_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    src_pptx = tmp_path / "src_v06_spec.pptx"
    with zipfile.ZipFile(str(src_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    replacement_png = tmp_path / "new_visual.png"
    Image.new("RGB", (400, 250), (20, 140, 120)).save(replacement_png, format="PNG")

    # 1) Weak-model alias spec: slide_specs, S02, text_slots/slot_0, images/pic_0/path, and <FILL_IMAGE_PATH_1> placeholder
    weak_spec = {
        "allow_visual_warnings": True,
        "slide_specs": {
            "S02": {
                "text_slots": {
                    "slot_0": "OVERVIEW",
                    "s1": "归一化协议自动生效",
                },
                "images": {
                    "pic_0": {"path": str(replacement_png)},
                    "P01": "<FILL_IMAGE_PATH_1>",
                },
            }
        },
    }
    out_pptx = tmp_path / "out_v06_spec.pptx"
    report = rewrite_assembled_deck(src_pptx, weak_spec, out_pptx=out_pptx)
    assert report["pics_replaced"] == 1
    assert report["slots_updated"] >= 2
    assert any(w.get("type") == "ignored_unreplaced_pic_placeholder" for w in report["spec_warnings"])

    with zipfile.ZipFile(str(out_pptx), "r") as zres:
        s2_txt = "".join(t.text or "" for t in ET.fromstring(zres.read("ppt/slides/slide2.xml")).findall(f".//{{{A_NS}}}t"))
    assert "归一化协议自动生效" in s2_txt

    # 2) Fail-Fast ValueError on unknown slide-level key
    with pytest.raises(ValueError, match="my_wrong_pics_field"):
        rewrite_assembled_deck(
            src_pptx,
            {
                "slides": {
                    "2": {
                        "my_wrong_pics_field": {"0": str(replacement_png)},
                    }
                }
            },
            out_pptx=tmp_path / "should_fail_slide.pptx",
        )

    # 3) Fail-Fast ValueError on unknown top-level key
    with pytest.raises(ValueError, match="my_unknown_root_field"):
        normalize_rewrite_spec({"my_unknown_root_field": 123, "slides": {}})


def test_monotonic_cloned_section_dividers_toc_badges_and_title_fallback(tmp_path: Path) -> None:
    """Verify cloned section_divider '02, 02, 02' / 'PART 03' renumbering, TOC gap healing, and TOC-to-divider title fallback."""
    zmap = _build_seed_zmap(tmp_path)
    # Build a 5-slide deck: S1 Cover, S2 TOC (4 items with middle 2nd hidden -> 3 visible), S3..S5 cloned section_dividers
    base_slide_xml = zmap["ppt/slides/slide2.xml"]
    base_rels_xml = zmap["ppt/slides/_rels/slide2.xml.rels"]

    def _replace_sp_tree_children(raw_xml: bytes, shapes: list[ET._Element]) -> bytes:
        rt = ET.fromstring(raw_xml)
        st = rt.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        assert st is not None
        for ch in list(st):
            if ch.tag.split("}")[-1] not in ("nvGrpSpPr", "grpSpPr"):
                st.remove(ch)
        for sp in shapes:
            st.append(sp)
        return ET.tostring(rt, encoding="UTF-8", xml_declaration=True, standalone=True)

    # S2: TOC with header + 4 ordinal badges (01..04) + 4 item title boxes
    zmap["ppt/slides/slide2.xml"] = _replace_sp_tree_children(
        base_slide_xml,
        [
            _make_sp(9500, "TocHeader", (60.0, 36.0, 220.0, 44.0), text="目录", font_pt=28.0, txt_hex="0F172A"),
            _make_sp(9501, "TocNum1", (80.0, 130.0, 52.0, 36.0), text="01", font_pt=20.0, txt_hex="0F172A"),
            _make_sp(9502, "TocTitle1", (145.0, 130.0, 320.0, 36.0), text="预设目录一", font_pt=18.0, txt_hex="0F172A"),
            _make_sp(9503, "TocNum2", (80.0, 190.0, 52.0, 36.0), text="02", font_pt=20.0, txt_hex="0F172A"),
            _make_sp(9504, "TocTitle2", (145.0, 190.0, 320.0, 36.0), text="预设目录二", font_pt=18.0, txt_hex="0F172A"),
            _make_sp(9505, "TocNum3", (80.0, 250.0, 52.0, 36.0), text="03", font_pt=20.0, txt_hex="0F172A"),
            _make_sp(9506, "TocTitle3", (145.0, 250.0, 320.0, 36.0), text="预设目录三", font_pt=18.0, txt_hex="0F172A"),
            _make_sp(9507, "TocNum4", (80.0, 310.0, 52.0, 36.0), text="04", font_pt=20.0, txt_hex="0F172A"),
            _make_sp(9508, "TocTitle4", (145.0, 310.0, 320.0, 36.0), text="预设目录四", font_pt=18.0, txt_hex="0F172A"),
        ],
    )

    # S3, S4, S5: Cloned from a single section_divider anchor baked with "02" and "章节预设标题"
    for s_no in (3, 4, 5):
        zmap[f"ppt/slides/slide{s_no}.xml"] = _replace_sp_tree_children(
            base_slide_xml,
            [
                _make_sp(9600 + s_no * 10, f"DivNum_{s_no}", (120.0, 180.0, 110.0, 64.0), text="02", font_pt=44.0, txt_hex="0F172A"),
                _make_sp(9601 + s_no * 10, f"DivTitle_{s_no}", (250.0, 190.0, 460.0, 52.0), text="章节预设标题", font_pt=30.0, txt_hex="0F172A"),
            ],
        )
        zmap[f"ppt/slides/_rels/slide{s_no}.xml.rels"] = base_rels_xml

    # Register slide4.xml & slide5.xml in presentation.xml, presentation.xml.rels, and [Content_Types].xml
    pres_root = ET.fromstring(zmap["ppt/presentation.xml"])
    pres_rels = ET.fromstring(zmap["ppt/_rels/presentation.xml.rels"])
    ct_root = ET.fromstring(zmap["[Content_Types].xml"])
    sld_id_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
    assert sld_id_lst is not None
    max_sld_id = max(int(el.get("id", "256")) for el in sld_id_lst)
    used_rids = {el.get("Id") or "" for el in pres_rels}
    for s_no in (4, 5):
        rk = 1
        while f"rId{rk}" in used_rids:
            rk += 1
        rid_new = f"rId{rk}"
        used_rids.add(rid_new)
        ET.SubElement(
            pres_rels,
            "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship",
            Id=rid_new,
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
            Target=f"slides/slide{s_no}.xml",
        )
        max_sld_id += 1
        ET.SubElement(
            sld_id_lst,
            f"{{{P_NS}}}sldId",
            {"id": str(max_sld_id), "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id": rid_new},
        )
        ET.SubElement(
            ct_root,
            "{http://schemas.openxmlformats.org/package/2006/content-types}Override",
            PartName=f"/ppt/slides/slide{s_no}.xml",
            ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
        )
    zmap["ppt/presentation.xml"] = ET.tostring(pres_root, encoding="UTF-8", xml_declaration=True, standalone=True)
    zmap["ppt/_rels/presentation.xml.rels"] = ET.tostring(pres_rels, encoding="UTF-8", xml_declaration=True, standalone=True)
    zmap["[Content_Types].xml"] = ET.tostring(ct_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    src_pptx = tmp_path / "src_v06_dividers.pptx"
    with zipfile.ZipFile(str(src_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    # Weak LLM fills 3 TOC items (hiding item #2, leaving badges as 01, 03, 04),
    # writes "02" or wrong "03" on dividers, leaves S3 title untouched ("章节预设标题") and S4 title empty ("")!
    spec = {
        "allow_visual_warnings": True,
        "contract": {
            "slide_scenes": [
                {"slide": 1, "target_scene": "cover"},
                {"slide": 2, "target_scene": "toc"},
                {"slide": 3, "target_scene": "section_divider"},
                {"slide": 4, "target_scene": "section_divider"},
                {"slide": 5, "target_scene": "section_divider"},
            ]
        },
        "slides": {
            "2": {
                "slots": {
                    "2": "01 多源感知数据底座",
                    "6": "第二章 跨域特征协同推理",
                    "8": "03 端侧实时部署验证",
                },
                "hide_slots": ["3", "4"],
            },
            "3": {
                # Forgot to rewrite both section_num ("02") and slide_title ("章节预设标题")!
                "slots": {}
            },
            "4": {
                # Wrote out-of-order "03" and empty title ""!
                "slots": {"0": "03", "1": ""}
            },
            "5": {
                # Wrote "PART 02" on 3rd divider and unmodified template text!
                "slots": {"0": "PART 02", "1": "章节预设标题"}
            },
        },
    }

    out_pptx = tmp_path / "out_v06_dividers.pptx"
    res = rewrite_deck_in_place(src_pptx, spec, out_pptx=out_pptx)
    assert res["toc_ordinals_healed"] >= 2
    assert res["divider_ordinals_healed"] >= 3
    assert res["divider_titles_healed"] >= 3

    with zipfile.ZipFile(str(out_pptx), "r") as zres:
        s2_out = ET.fromstring(zres.read("ppt/slides/slide2.xml"))
        s3_out = ET.fromstring(zres.read("ppt/slides/slide3.xml"))
        s4_out = ET.fromstring(zres.read("ppt/slides/slide4.xml"))
        s5_out = ET.fromstring(zres.read("ppt/slides/slide5.xml"))

    def _texts_by_name(root: ET._Element) -> dict[str, str]:
        out: dict[str, str] = {}
        for sp in root.findall(f".//{{{P_NS}}}sp"):
            cnv = sp.find(f".//{{{P_NS}}}cNvPr")
            if cnv is not None and cnv.get("name"):
                out[cnv.get("name") or ""] = "".join(t.text or "" for t in sp.findall(f".//{{{A_NS}}}t")).strip()
        return out

    toc_map = _texts_by_name(s2_out)
    assert [toc_map["TocNum1"], toc_map["TocNum3"], toc_map["TocNum4"]] == ["01", "02", "03"]

    s3_map = _texts_by_name(s3_out)
    s4_map = _texts_by_name(s4_out)
    s5_map = _texts_by_name(s5_out)
    assert s3_map["DivNum_3"] == "01"
    assert s3_map["DivTitle_3"] == "多源感知数据底座"
    assert s4_map["DivNum_4"] == "02"
    assert s4_map["DivTitle_4"] == "跨域特征协同推理"
    assert s5_map["DivNum_5"] == "PART 03"
    assert s5_map["DivTitle_5"] == "端侧实时部署验证"


def test_chart_over_title_collision_downward_auto_clearance(tmp_path: Path) -> None:
    """Verify visible chart <p:graphicFrame> overlapping a section/card heading nudges downward to sp_bottom + 6pt with cy >= 65%."""
    zmap = _build_seed_zmap(tmp_path, with_chart=True)
    s3_root = ET.fromstring(zmap["ppt/slides/slide3.xml"])
    s3_tree = s3_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s3_tree is not None

    chart_gf = None
    orig_cbox = None
    for ln, el, bx in _iter_tree_world(s3_tree):
        if ln == "graphicFrame" and el.find(f".//{{{C_NS}}}chart") is not None:
            chart_gf = el
            orig_cbox = bx
            break
    assert chart_gf is not None and orig_cbox is not None
    cx0, cy0, cw0, ch0 = orig_cbox

    # Place "语义分割" card heading overlapping the top edge of chart_gf (sp_bottom = cy0 + 20pt)
    hdr_y = round(cy0 - 16.0, 1)
    hdr_h = 36.0
    hdr_bottom = hdr_y + hdr_h
    s3_tree.append(
        _make_sp(
            9701,
            "SwinCardHeading",
            (cx0 + 10.0, hdr_y, min(220.0, cw0 * 0.65), hdr_h),
            text="语义分割",
            font_pt=20.0,
            txt_hex="0F172A",
        )
    )
    zmap["ppt/slides/slide3.xml"] = ET.tostring(s3_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    src_pptx = tmp_path / "src_v06_chart_col.pptx"
    with zipfile.ZipFile(str(src_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    out_pptx = tmp_path / "out_v06_chart_col.pptx"
    res = rewrite_deck_in_place(
        src_pptx,
        {"allow_visual_warnings": True, "slides": {"3": {"slots": {}}}},
        out_pptx=out_pptx,
    )
    assert res.get("charts_collision_nudged", 0) >= 1

    with zipfile.ZipFile(str(out_pptx), "r") as zres:
        s3_out = ET.fromstring(zres.read("ppt/slides/slide3.xml"))
    out_tree = s3_out.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert out_tree is not None

    new_cbox = None
    for ln, el, bx in _iter_tree_world(out_tree):
        if ln == "graphicFrame" and el.find(f".//{{{C_NS}}}chart") is not None:
            new_cbox = bx
            break
    assert new_cbox is not None
    assert abs(new_cbox[1] - (hdr_bottom + 6.0)) <= 0.6
    assert new_cbox[3] >= ch0 * 0.65 - 0.5


def test_all_36_researched_palettes_wcag_and_consulting_tonal_chart_ramp() -> None:
    """Verify all 36 researched palettes + aliases load cleanly, pass WCAG >= 4.5:1, and generate restrained consulting chart ramps."""
    assert len(PALETTES) >= 56
    for pid in NEW_36_PALETTE_IDS:
        assert pid in PALETTES, f"Missing researched palette {pid!r} in PALETTES"
        pal = PALETTES[pid]
        assert wcag_contrast(pal.text_main, pal.stage_bg) >= 4.5, f"{pid}: text_main vs stage_bg < 4.5"
        assert wcag_contrast(pal.text_main, pal.card_bg) >= 4.5, f"{pid}: text_main vs card_bg < 4.5"
        assert wcag_contrast(pal.text_muted, pal.stage_bg) >= 4.5, f"{pid}: text_muted vs stage_bg < 4.5"
        assert wcag_contrast(pal.text_muted, pal.card_bg) >= 4.5, f"{pid}: text_muted vs card_bg < 4.5"

    for alias_id in SHORTHAND_PALETTE_ALIASES:
        pal_a = get_palette(alias_id)
        assert wcag_contrast(pal_a.text_main, pal_a.stage_bg) >= 4.5
        assert wcag_contrast(pal_a.text_main, pal_a.card_bg) >= 4.5

    # Verify consulting tonal + cool-slate + <=1 focal accent chart series ramp across every registered palette
    dummy_chart = ChartSpec(
        chart_type="bar_3d",
        categories=["Q1", "Q2", "Q3", "Q4"],
        series=[ChartSeriesSpec(name=f"S{i}", values=[10.0 + i, 12.0 + i, 15.0 + i, 18.0 + i]) for i in range(6)],
    )
    for pid, pal in PALETTES.items():
        ramp = build_consulting_tonal_series_ramp(pal, count=6)
        assert len(ramp) == 6
        assert _is_consulting_tonal_focal_ramp(ramp, pal.card_bg), f"Palette {pid} failed tonal+slate+1-focal restraint"
        resolved = _resolve_series_palette(dummy_chart, pal, count=6)
        assert resolved == ramp
        for i in range(len(ramp)):
            assert wcag_contrast(ramp[i], pal.card_bg) >= 2.45, f"{pid} series[{i}] {ramp[i]} low contrast on card_bg {pal.card_bg}"
            for j in range(i + 1, len(ramp)):
                assert oklab_distance(ramp[i], ramp[j]) >= 0.115, f"{pid} series[{i}]/{j} {ramp[i]} vs {ramp[j]} too close"

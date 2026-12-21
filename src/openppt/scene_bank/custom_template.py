"""Custom user-uploaded PPTX template deconstructor & non-destructive slide selector.

Allows any user or enterprise `.pptx` template to be inspected (`openppt inspect-template`)
and assembled (`openppt assemble --template user.pptx [--slides 1,3,5,8 | --scenes ...]`)
into a 1-pass `contract.json` + `spec_template.json` without modifying the original file.
"""
from __future__ import annotations

import io
import json
from pathlib import Path
import re
from typing import Any, Sequence
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..critic.renderer import render_pptx_to_pngs
from ..ooxml.package import A_NS, C_NS, EMU, NS, P_NS, R_NS
from ..palettes import apply_color_transforms, composite_over_hex
from ..rewriter.slot_contract import (
    _iter_tree_world,
    _rels_path,
    _resolve_rel,
    _slide_paths_and_size,
    cjk_units,
    extract_slot_contract,
)
from .cool_bank import SCENE_ALIASES, SCENE_LABELS_ZH
from .scene_validator import _resolve_clr_parent, _resolve_container_fill, _resolve_scheme_colors, slide_meta_satisfies_scene

_PROMO_OR_TRASH_RE = re.compile(
    r"(稻壳儿|docer|觅元素|包图网|千图网|摄图网|演界网|第一ppt|优品ppt|变色龙|islide|"
    r"导航帮助|使用说明|模板说明|图标库|"
    r"字体说明|字体版权|版权声明|商用授权|模板使用说明|使用指南|感谢您的下载|感谢下载|"
    r"更多模板|海量素材|矢量图标库|可编辑图标|常用图标|替换图片方法)",
    re.IGNORECASE,
)
_CLOSING_RE = re.compile(
    r"(感谢聆听|感谢观看|感谢您的|敬请批评|批评指正|谢谢大家|汇报完毕|thank\s*you|thanks\s*for|q\s*&\s*a)",
    re.IGNORECASE,
)
_TOC_RE = re.compile(r"^(?:目录|汇报目录|汇报提纲|报告提纲|contents?|agenda|catalog|index)\b", re.IGNORECASE)
_FIXED_TOC_BANNER_TOKENS = frozenset({
    "目",
    "录",
    "目录",
    "汇报目录",
    "汇报提纲",
    "报告提纲",
    "汇报答辩",
    "提纲",
    "导航",
    "CONTENTS",
    "CONTENT",
    "CATALOG",
    "INDEX",
    "AGENDA",
})
_CHAPTER_NUM_ONLY_RE = re.compile(r"^(?:0?[1-9]|1[0-2]|PART\s*0?[1-9]|(?:CH|CHAPTER)\s*0?[1-9])$", re.IGNORECASE)


def _rgb_hex_lum(hex_rgb: str) -> float:
    hx = str(hex_rgb or "000000").lstrip("#")
    if len(hx) != 6:
        return 0.0
    try:
        r, g, b = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
        return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0
    except Exception:
        return 0.0


def _detect_chapter_highlight_divider_slides(
    zmap: dict[str, bytes],
    slide_parts: list[str],
    sw_pt: float,
    sh_pt: float,
) -> dict[int, int]:
    """Return `{1_based_slide_no: faint_item_count}` for light partial-highlight chapter transition slides.

    Matches slides where 1 chapter title is dark/accent colored (`lum < 0.65`) while `>= 2` sibling items
    have washed-out faint gray text (`lum >= 0.74`) on a light background (`bg_lum >= 0.75`).
    """
    scheme = _resolve_scheme_colors(zmap)
    rel_layout = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
    rel_master = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
    slide_area = max(1.0, sw_pt * sh_pt)
    detected: dict[int, int] = {}

    def _part_rels(part_name: str | None) -> tuple[dict[str, str], str | None, str | None]:
        if not part_name:
            return {}, None, None
        rp = _rels_path(part_name)
        if rp not in zmap:
            return {}, None, None
        rm: dict[str, str] = {}
        lay, mas = None, None
        for r in ET.fromstring(zmap[rp]):
            if r.get("TargetMode") == "External":
                continue
            tgt = _resolve_rel(part_name, r.get("Target", ""))
            rm[r.get("Id") or ""] = tgt
            if r.get("Type") == rel_layout:
                lay = tgt
            elif r.get("Type") == rel_master:
                mas = tgt
        return rm, lay, mas

    for pno, sp in enumerate(slide_parts, start=1):
        if pno == 1:
            continue
        rm_s, lay_p, _ = _part_rels(sp)
        rm_l, _, mas_p = _part_rels(lay_p) if lay_p and lay_p in zmap else ({}, None, None)
        rm_m, _, _ = _part_rels(mas_p) if mas_p and mas_p in zmap else ({}, None, None)

        chain: list[tuple[str, ET._Element, dict[str, str]]] = []
        if mas_p and mas_p in zmap:
            chain.append((mas_p, ET.fromstring(zmap[mas_p]), rm_m))
        if lay_p and lay_p in zmap:
            chain.append((lay_p, ET.fromstring(zmap[lay_p]), rm_l))
        rt_s = ET.fromstring(zmap[sp])
        chain.append((sp, rt_s, rm_s))

        if rt_s.find(f".//{{{C_NS}}}chart") is not None or rt_s.find(f".//{{{A_NS}}}tbl") is not None:
            continue

        stage_bg = scheme.get("bg1", "FFFFFF")
        for _p_c, rt_c, rm_c in chain:
            bg_el = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg")
            if bg_el is not None:
                c = _resolve_container_fill(bg_el.find(f"{{{P_NS}}}bgPr"), scheme, rm_c, zmap)
                if c:
                    stage_bg = composite_over_hex(c[0], stage_bg, c[1])
                bg_ref = bg_el.find(f"{{{P_NS}}}bgRef")
                if bg_ref is not None:
                    cr = _resolve_clr_parent(bg_ref, scheme)
                    if cr:
                        stage_bg = composite_over_hex(cr[0], stage_bg, cr[1])

        all_layers: list[tuple[bool, str, ET._Element, tuple[float, float, float, float], dict[str, str]]] = []
        eff_slide_bg = stage_bg
        for p_c, rt_c, rm_c in chain:
            tr = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            if tr is None:
                continue
            is_sl = p_c == sp
            for ln, el, bx in _iter_tree_world(tr):
                if not is_sl and el.find(f".//{{{P_NS}}}ph") is not None:
                    continue
                all_layers.append((is_sl, ln, el, bx, rm_c))
                if bx[2] * bx[3] >= 0.60 * slide_area:
                    tx_chk = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip() if ln == "sp" else ""
                    if not tx_chk:
                        c = _resolve_container_fill(el.find(f"{{{P_NS}}}spPr"), scheme, rm_c, zmap) if ln == "sp" else None
                        if ln == "pic":
                            bf = el.find(f".//{{{A_NS}}}blip")
                            mp = rm_c.get(bf.get(f"{{{R_NS}}}embed", ""), "") if bf is not None else ""
                            if mp and mp in zmap:
                                try:
                                    with Image.open(io.BytesIO(zmap[mp])) as im:
                                        arr = np.asarray(im.convert("RGBA").resize((32, 18)), dtype=np.float32)
                                        a_m = float(arr[..., 3].mean() / 255.0)
                                        vis = arr[..., 3] >= 32
                                        if a_m >= 0.45 and vis.any():
                                            rm_v = round(float(arr[..., 0][vis].mean()))
                                            gm_v = round(float(arr[..., 1][vis].mean()))
                                            bm_v = round(float(arr[..., 2][vis].mean()))
                                            c = (f"{rm_v:02X}{gm_v:02X}{bm_v:02X}", a_m)
                                except Exception:
                                    pass
                        if c and c[1] >= 0.45:
                            eff_slide_bg = composite_over_hex(c[0], eff_slide_bg, c[1])

        if _rgb_hex_lum(eff_slide_bg) < 0.75:
            continue

        slide_text_boxes = [
            (idx_l, el, bx, rm_c, "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip())
            for idx_l, (is_sl, ln, el, bx, rm_c) in enumerate(all_layers)
            if is_sl and ln == "sp"
        ]
        slide_text_boxes = [it for it in slide_text_boxes if it[4] and it[2][0] < sw_pt - 2.0 and it[2][1] < sh_pt - 2.0]
        if not (3 <= len(slide_text_boxes) <= 16):
            continue

        has_toc_banner = any(
            re.sub(r"\s+", "", txt).upper() in _FIXED_TOC_BANNER_TOKENS or bool(_TOC_RE.match(txt))
            for _, _, _, _, txt in slide_text_boxes
        )
        num_badges = sum(1 for _, _, _, _, txt in slide_text_boxes if _CHAPTER_NUM_ONLY_RE.fullmatch(txt.strip()))
        inline_numbered_items = sum(
            1 for _, _, _, _, txt in slide_text_boxes if re.match(r"^(?:0?[1-9]|第[一二三四五六七八九][章部分节])\s*\S+", txt.strip())
        )
        if not (has_toc_banner or num_badges >= 2 or inline_numbered_items >= 3):
            continue

        dark_accent_items = 0
        faint_gray_items = 0
        for idx_l, el, bx, rm_c, txt in slide_text_boxes:
            compact = re.sub(r"\s+", "", txt)
            if compact.upper() in _FIXED_TOC_BANNER_TOKENS or _CHAPTER_NUM_ONLY_RE.fullmatch(txt.strip()):
                continue
            if bx[1] >= sh_pt - 45.0 or cjk_units(txt) < 2.0:
                continue

            # Resolve local background behind shape center so white text inside dark badges is ignored
            tcx, tcy = bx[0] + bx[2] * 0.5, bx[1] + bx[3] * 0.5
            local_bg = stage_bg
            for _, bln, bel, bbx, brm in all_layers[:idx_l]:
                if bbx[0] - 2.0 <= tcx <= bbx[0] + bbx[2] + 2.0 and bbx[1] - 2.0 <= tcy <= bbx[1] + bbx[3] + 2.0:
                    if bln == "sp":
                        bc = _resolve_container_fill(bel.find(f"{{{P_NS}}}spPr"), scheme, brm, zmap)
                        if bc is None and bel.find(f"{{{P_NS}}}spPr/{{{A_NS}}}noFill") is None:
                            bst = bel.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef")
                            if bst is not None and (bst.get("idx") or "0") != "0":
                                bc = _resolve_clr_parent(bst, scheme)
                        if bc and bc[1] >= 0.25:
                            local_bg = composite_over_hex(bc[0], local_bg, bc[1])
                    elif bln == "pic":
                        bf = bel.find(f".//{{{A_NS}}}blip")
                        mp = brm.get(bf.get(f"{{{R_NS}}}embed", ""), "") if bf is not None else ""
                        if mp and mp in zmap:
                            try:
                                with Image.open(io.BytesIO(zmap[mp])) as im:
                                    rgba = im.convert("RGBA")
                                    px = max(0, min(rgba.width - 1, round(((tcx - bbx[0]) / max(1.0, bbx[2])) * (rgba.width - 1))))
                                    py = max(0, min(rgba.height - 1, round(((tcy - bbx[1]) / max(1.0, bbx[3])) * (rgba.height - 1))))
                                    r_p, g_p, b_p, a_p = rgba.getpixel((px, py))
                                    if a_p >= 90:
                                        local_bg = composite_over_hex(f"{r_p:02X}{g_p:02X}{b_p:02X}", local_bg, a_p / 255.0)
                            except Exception:
                                pass
            own_c = _resolve_container_fill(el.find(f"{{{P_NS}}}spPr"), scheme, rm_c, zmap)
            if own_c is None and el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}noFill") is None:
                ost = el.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef")
                if ost is not None and (ost.get("idx") or "0") != "0":
                    own_c = _resolve_clr_parent(ost, scheme)
            if own_c and own_c[1] >= 0.25:
                local_bg = composite_over_hex(own_c[0], local_bg, own_c[1])
            if _rgb_hex_lum(local_bg) < 0.72:
                continue

            fg_hex = scheme.get("tx1", "000000")
            for r_el in el.findall(f".//{{{A_NS}}}r"):
                if not "".join(t.text or "" for t in r_el.findall(f"{{{A_NS}}}t")).strip():
                    continue
                rpr = r_el.find(f"{{{A_NS}}}rPr")
                fc = _resolve_clr_parent(rpr.find(f"{{{A_NS}}}solidFill") if rpr is not None else None, scheme)
                if fc:
                    fg_hex = composite_over_hex(fc[0], local_bg, fc[1])
                    break
            fg_lum = _rgb_hex_lum(fg_hex)
            if fg_lum >= 0.74:
                faint_gray_items += 1
            elif fg_lum < 0.65:
                dark_accent_items += 1

        if dark_accent_items == 1 and faint_gray_items >= 2:
            detected[pno] = faint_gray_items

    return detected


def _infer_custom_slide_scene(
    *,
    pno: int,
    total_slides: int,
    slots: list[dict[str, Any]],
    n_charts: int,
    n_tables: int,
    n_content_pics: int,
    n_vec_shapes: int,
) -> tuple[str, bool, str]:
    """Return `(inferred_scene, is_promo_or_skip, layout_summary)` for a slide in a user-provided `.pptx`."""
    texts = [str(s.get("text") or "").strip() for s in slots if str(s.get("text") or "").strip()]
    joined = " ".join(texts)
    low = joined.lower()
    total_chars = sum(len(re.sub(r"\s+", "", t)) for t in texts)
    lead_hdr = texts[0] if texts else ""

    # 1. Quarantine vendor promo / copyright / icon-dump pages
    if _PROMO_OR_TRASH_RE.search(joined):
        return ("template_promo", True, "模板宣传/版权/使用说明页 (自动跳过)")
    if pno > 1 and len(texts) <= 2 and total_chars <= 14 and n_vec_shapes >= 28 and n_charts == 0 and n_tables == 0 and n_content_pics == 0:
        return ("template_promo", True, f"矢量图标素材库页 ({n_vec_shapes} 个图形，自动跳过)")
    if len(texts) == 0 and n_charts == 0 and n_tables == 0 and n_content_pics == 0:
        return ("template_promo", True, "纯背景/无槽位空白页 (自动跳过)")

    # 2. Cover / Closing / TOC / Section Divider
    if pno == 1:
        return ("cover", False, f"封面主视觉 ({len(slots)} 文本槽 + {n_content_pics} 配图位)")

    if (pno >= max(3, total_slides - 2) or len(texts) <= 5) and _CLOSING_RE.search(joined) and n_charts == 0 and n_tables == 0:
        return ("closing", False, f"封底致谢页 ({len(slots)} 文本槽)")

    if (_TOC_RE.search(lead_hdr) or any(_TOC_RE.match(t) for t in texts[:3])) and n_charts == 0 and n_tables == 0 and len(slots) >= 3:
        return ("toc", False, f"目录导航页 ({len(slots)} 文本槽)")

    max_pt = max((float(s.get("max_pt") or 12.0) for s in slots), default=12.0)
    if len(slots) <= 3 and total_chars <= 36 and n_charts == 0 and n_tables == 0 and n_content_pics <= 1 and (
        max_pt >= 24.0 or bool(re.search(r"\b(?:0[1-9]|PART\s*\d|第[一二三四五六]部分|CHAPTER)\b", joined, re.IGNORECASE))
    ):
        return ("section_divider", False, f"章节过渡扉页 ({len(slots)} 文本槽)")

    # 3. Structural data & content scenes
    parts_desc: list[str] = [f"{len(slots)} 文本槽"]
    if n_charts:
        parts_desc.append(f"{n_charts} 原生图表")
    if n_tables:
        parts_desc.append(f"{n_tables} 原生表格")
    if n_content_pics:
        parts_desc.append(f"{n_content_pics} 内容图位")
    struct_desc = " + ".join(parts_desc)

    if n_tables >= 1:
        return ("comparison_table", False, f"原生表格/对比矩阵页 ({struct_desc})")
    if n_charts >= 1:
        if any(k in low for k in ("实验", "评测", "精度", "准确率", "benchmark", "ablation")):
            return ("experimental_results", False, f"实验图表分析页 ({struct_desc})")
        return ("market_charts", False, f"数据图表看板页 ({struct_desc})")
    if any(k in joined for k in ("历程", "路线", "规划", "里程碑", "进度", "阶段", "timeline", "roadmap")) or (
        len(re.findall(r"20\d{2}", joined)) >= 3
    ):
        return ("timeline_roadmap", False, f"时间轴/里程碑路线页 ({struct_desc})")
    if any(k in joined for k in ("痛点", "背景", "现状", "挑战", "问题", "需求")):
        return ("pain_points", False, f"痛点/背景拆解页 ({struct_desc})")
    if any(k in joined for k in ("流程", "步骤", "闭环", "链路", "方法", "工艺")):
        return ("process_workflow", False, f"流程/步骤闭环页 ({struct_desc})")
    if any(k in joined for k in ("架构", "核心技术", "原理", "框架", "模块", "系统", "方案")):
        return ("tech_architecture", False, f"技术架构/方案模块页 ({struct_desc})")
    if any(k in joined for k in ("商业", "盈利", "合作", "生态", "客户", "市场")):
        return ("business_model", False, f"商业模式/生态矩阵页 ({struct_desc})")
    if any(k in joined for k in ("团队", "成员", "顾问", "导师", "核心人员")):
        return ("team_org", False, f"团队与成员介绍页 ({struct_desc})")

    if n_content_pics >= 2:
        return ("case_impact", False, f"图文并茂案例展示页 ({struct_desc})")
    if len(slots) >= 8:
        return ("tech_architecture", False, f"多卡片高密度结构页 ({struct_desc})")
    return ("general_layout", False, f"通用图文内容页 ({struct_desc})")


def _detect_template_font_and_polarity(pptx_path: Path, contract: dict[str, Any]) -> tuple[dict[str, Any], str]:
    """Infer native font profile and dark/light stage polarity directly from user's `.pptx`."""
    font_counts: dict[str, int] = {}
    display_fonts: dict[str, int] = {}
    light_text_hits = 0
    dark_text_hits = 0

    for sl in contract.get("slides") or []:
        for slot in sl.get("slots") or []:
            mp = float(slot.get("max_pt") or 12.0)
            for fn in slot.get("fonts") or []:
                f_clean = str(fn).strip()
                if f_clean and not f_clean.startswith("+"):
                    font_counts[f_clean] = font_counts.get(f_clean, 0) + 1
                    if mp >= 22.0:
                        display_fonts[f_clean] = display_fonts.get(f_clean, 0) + 1
            for col in slot.get("colors") or []:
                c_hex = str(col).lstrip("#")
                if len(c_hex) == 6:
                    try:
                        r, g, b = int(c_hex[0:2], 16), int(c_hex[2:4], 16), int(c_hex[4:6], 16)
                        lum = (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0
                        if lum >= 0.72:
                            light_text_hits += 1
                        elif lum <= 0.35:
                            dark_text_hits += 1
                    except Exception:
                        pass

    body_font = max(font_counts.items(), key=lambda kv: kv[1])[0] if font_counts else "HarmonyOS Sans SC"
    disp_font = max(display_fonts.items(), key=lambda kv: kv[1])[0] if display_fonts else body_font
    polarity = "dark" if light_text_hits > max(3, int(dark_text_hits * 1.15)) else "light"
    profile = {
        "display_ea": disp_font,
        "display_latin": disp_font,
        "heading_ea": disp_font,
        "heading_latin": disp_font,
        "body_bold_ea": body_font,
        "body_ea": body_font,
        "body_latin": body_font,
        "hero_brush_ea": disp_font,
        "display_min_pt": 24.0,
    }
    return profile, polarity


def inspect_custom_template(
    template_pptx: str | Path,
    out_dir: str | Path | None = None,
    *,
    render_preview: bool = False,
) -> dict[str, Any]:
    """Deconstruct a user-uploaded `.pptx` template into `template_profile.json`, `intro.md`, and optional PNG previews."""
    src_p = Path(template_pptx).resolve()
    if not src_p.is_file():
        raise FileNotFoundError(f"User template not found: {src_p}")

    contract = extract_slot_contract(src_p)
    sw_pt, sh_pt = (contract.get("slide_size_pt") or [960.0, 540.0])[:2]

    vec_counts: dict[int, int] = {}
    with zipfile.ZipFile(src_p, "r") as zf:
        zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}
    ordered_slide_parts, _ = _slide_paths_and_size(zmap)
    for idx, s_name in enumerate(ordered_slide_parts, start=1):
        rt = ET.fromstring(zmap[s_name])
        vec_counts[idx] = len(rt.findall(".//p:sp", NS)) + len(rt.findall(".//p:grpSp", NS))

    highlight_dividers = _detect_chapter_highlight_divider_slides(zmap, ordered_slide_parts, sw_pt, sh_pt)
    font_profile, polarity = _detect_template_font_and_polarity(src_p, contract)
    slides_raw = contract.get("slides") or []
    total_slides = len(slides_raw)

    slide_catalog: list[dict[str, Any]] = []
    usable_slides: list[int] = []
    skipped_promo_slides: list[int] = []

    for sl in slides_raw:
        pno = int(sl["slide"])
        vis_slots = [
            s for s in (sl.get("slots") or [])
            if (s.get("box_pt") or [0, 0, 0, 0])[0] < sw_pt - 2.0
            and (s.get("box_pt") or [0, 0, 0, 0])[1] < sh_pt - 2.0
        ]
        real_charts = [c for c in (sl.get("charts") or []) if not c.get("is_decorative")]
        real_tables = list(sl.get("tables") or [])
        content_pics = [p for p in (sl.get("replaceable_pics") or []) if p.get("role") == "content_photo"]

        sc_inf, is_skip, summary_zh = _infer_custom_slide_scene(
            pno=pno,
            total_slides=total_slides,
            slots=vis_slots,
            n_charts=len(real_charts),
            n_tables=len(real_tables),
            n_content_pics=len(content_pics),
            n_vec_shapes=vec_counts.get(pno, 0),
        )
        sub_role: str | None = None
        if not is_skip and pno in highlight_dividers:
            sc_inf = "section_divider"
            sub_role = "chapter_highlight_divider"
            summary_zh = f"章节高亮过渡页 (1 项高亮 + {highlight_dividers[pno]} 项浅灰弱化，非全量目录)"

        if is_skip:
            skipped_promo_slides.append(pno)
        else:
            usable_slides.append(pno)

        sample_txts = [
            str(s.get("text") or "").replace("\n", " ").strip()[:28]
            for s in vis_slots[:4]
            if str(s.get("text") or "").strip()
        ]
        u_sum = round(sum(float(s.get("orig_u") or 0.0) for s in vis_slots), 1)
        entry: dict[str, Any] = {
            "p": pno,
            "scene": sc_inf,
            "scene_zh": SCENE_LABELS_ZH.get(sc_inf, "宣传/说明页(跳过)" if is_skip else sc_inf),
            "skip": is_skip,
            "layout_summary": summary_zh,
            "n_t": len(vis_slots),
            "u_sum": u_sum,
            "charts": len(real_charts),
            "tables": len(real_tables),
            "pics": len(content_pics),
            "char_clusters": len(sl.get("char_clusters") or []),
            "hdr": sample_txts[0] if sample_txts else "",
            "preview_texts": sample_txts,
        }
        if sub_role is not None:
            entry["sub_role"] = sub_role
        slide_catalog.append(entry)

    profile_out: dict[str, Any] = {
        "template_name": src_p.stem,
        "template_path": str(src_p),
        "slide_size_pt": [sw_pt, sh_pt],
        "polarity": polarity,
        "inferred_mode": "flagship_3d" if polarity == "dark" else "scientific",
        "font_profile": font_profile,
        "total_slides": total_slides,
        "usable_slides": usable_slides,
        "skipped_promo_slides": skipped_promo_slides,
        "slides": slide_catalog,
    }

    if out_dir is not None:
        od = Path(out_dir).resolve()
        od.mkdir(parents=True, exist_ok=True)
        (od / "template_profile.json").write_text(json.dumps(profile_out, ensure_ascii=False, indent=2), encoding="utf-8")
        (od / "contract_full.json").write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")

        md_lines = [
            f"# 自定义模板拆解报告：{src_p.name}",
            "",
            f"- **画布尺寸**：`{sw_pt:.0f} x {sh_pt:.0f} pt` | **明暗极性**：`{polarity}` | **主字体**：`{font_profile['display_ea']}` / `{font_profile['body_ea']}`",
            f"- **总页数**：`{total_slides}` 页（可用版式 `{len(usable_slides)}` 页，自动跳过宣传/图标页 `{skipped_promo_slides}`）",
            "",
            "## 逐页版式与承载能力清单",
            "",
            "| 页码 | 状态 | 识别场景 (`scene`) | 版式结构摘要 | 原文标题/示例 |",
            "|---:|:---:|:---|:---|:---|",
        ]
        for item in slide_catalog:
            st = "跳过" if item["skip"] else "可用"
            prev = " / ".join(item["preview_texts"][:2]) or "-"
            md_lines.append(
                f"| P{item['p']:02d} | {st} | `{item['scene']}` ({item['scene_zh']}) | {item['layout_summary']} | {prev} |"
            )
        md_lines.extend([
            "",
            "## 一键按需选页组装命令示例",
            "",
            "```bash",
            f'openppt assemble --template "{src_p}" --topic "你的汇报主题" --slides {",".join(str(p) for p in usable_slides[:8])} -o work/assembled.pptx --contract work/contract.json --spec-template work/spec_template.json',
            "```",
            "",
        ])
        (od / "intro.md").write_text("\n".join(md_lines), encoding="utf-8")
        profile_out["intro_md"] = str(od / "intro.md")
        profile_out["profile_json"] = str(od / "template_profile.json")

        if render_preview:
            r_dir = od / "renders"
            r_res = render_pptx_to_pngs(src_p, r_dir)
            profile_out["render"] = r_res
            if (r_dir / "overview_grid.png").is_file():
                profile_out["preview_grid"] = str((r_dir / "overview_grid.png").resolve())

    return profile_out


def plan_and_materialize_custom_template(
    template_pptx: str | Path,
    topic: str,
    *,
    slides: Sequence[int] | None = None,
    scenes: Sequence[str] | None = None,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Build `(plan, recipe)` from a user-provided `.pptx` template without modifying the source file."""
    prof = inspect_custom_template(template_pptx, out_dir=None, render_preview=False)
    src_p = Path(prof["template_path"])
    usable = [s for s in prof["slides"] if not s["skip"]]
    if not usable:
        raise ValueError(f"Custom template {src_p.name} has no editable non-promo slides.")

    by_p = {int(s["p"]): s for s in prof["slides"]}
    picked_entries: list[tuple[str, dict[str, Any]]] = []
    scene_gaps: list[dict[str, Any]] = []

    if slides:
        for pno in slides:
            if pno not in by_p:
                raise ValueError(f"Requested slide {pno} out of range (1..{prof['total_slides']}) in {src_p.name}")
            s_meta = by_p[pno]
            sc_tag = "general_layout" if s_meta["scene"] == "template_promo" else str(s_meta["scene"])
            picked_entries.append((sc_tag, s_meta))
    elif scenes:
        used_p: set[int] = set()
        for req_idx, raw_sc in enumerate(scenes, start=1):
            canon_sc = SCENE_ALIASES.get(raw_sc, raw_sc)
            best_s = None
            best_score = -1e9
            for s in usable:
                pno = int(s["p"])
                if not slide_meta_satisfies_scene(s, canon_sc, mode=prof["inferred_mode"]):
                    continue
                sc_bonus = 40.0 if s["scene"] == canon_sc else 0.0
                tb_bonus = 35.0 if (canon_sc == "comparison_table" and s["tables"] >= 1) else 0.0
                ch_bonus = 30.0 if (canon_sc in ("market_charts", "experimental_results") and s["charts"] >= 1) else 0.0
                reuse_pen = 55.0 if pno in used_p else 0.0
                score = sc_bonus + tb_bonus + ch_bonus + min(22.0, s["n_t"] * 1.4) - reuse_pen
                if score > best_score:
                    best_score = score
                    best_s = s
            if best_s is None and canon_sc == "toc":
                div_pool = [s for s in usable if s.get("sub_role") == "chapter_highlight_divider" and int(s["p"]) not in used_p]
                if div_pool:
                    best_s = div_pool[0]
            if best_s is None and canon_sc in ("toc", "section_divider"):
                # Same rule as the built-in banks: never fake a TOC / chapter page from a content page.
                scene_gaps.append({"requested_index": req_idx, "scene": canon_sc, "reason": "template_has_no_fitting_page"})
                continue
            if best_s is None:
                # Relaxed content fallback within user's own template (still excluding cover/closing/TOC/promo)
                pool = [
                    s for s in usable
                    if int(s["p"]) != 1
                    and s["scene"] not in ("cover", "toc", "closing", "section_divider")
                    and s["n_t"] >= 3
                ] or usable
                pool_unused = [s for s in pool if int(s["p"]) not in used_p] or pool
                best_s = max(pool_unused, key=lambda x: x["n_t"] + x["charts"] * 4 + x["tables"] * 4)
            used_p.add(int(best_s["p"]))
            picked_entries.append((canon_sc, best_s))
    else:
        # Default: keep all non-promo slides in the user template's natural narrative order!
        for s in usable:
            picked_entries.append((str(s["scene"]), s))

    plan_slides: list[dict[str, Any]] = []
    seq: list[dict[str, Any]] = []
    eff_style = "neon_blue" if prof["polarity"] == "dark" else "nsfc_navy"

    for out_idx, (target_sc, s_meta) in enumerate(picked_entries, start=1):
        pno = int(s_meta["p"])
        plan_slides.append({
            "out_slide": out_idx,
            "target_scene": target_sc,
            "scene_zh": SCENE_LABELS_ZH.get(target_sc, target_sc),
            "source_role": "anchor",
            "deck_name": prof["template_name"],
            "rel": src_p.name,
            "path": str(src_p),
            "color_family": eff_style,
            "orig_p": pno,
            "orig_scene": s_meta["scene"],
            "affinity": 100.0,
            "hdr": s_meta.get("hdr", ""),
            "n_t": s_meta.get("n_t", 0),
            "charts": s_meta.get("charts", 0),
            "tables": s_meta.get("tables", 0),
        })
        seq.append({
            "src": str(src_p),
            "slide": pno,
            "orig_p": pno,
            "source_role": "anchor",
            "target_scene": target_sc,
            "color_family": eff_style,
            "note": f"S{out_idx:02d} {target_sc} (Custom {src_p.name} P{pno})",
        })

    plan = {
        "mode": prof["inferred_mode"],
        "custom_user_template": True,
        "topic": topic,
        "resolved_style": eff_style,
        "font_profile": prof["font_profile"],
        "anchor_deck": {
            "name": prof["template_name"],
            "rel": src_p.name,
            "path": str(src_p),
            "color_family": eff_style,
            "size_pt": prof["slide_size_pt"],
            "deck_cool_score": 100.0,
            "cover_editable": True,
        },
        "slides": plan_slides,
        "assembly_policy": {
            "max_donors": 0,
            "anchor_only": True,
            "donor_decks": [],
            "unique_decks": 1,
            "requested_slides": len(scenes) if (scenes and not slides) else len(plan_slides),
            "planned_slides": len(plan_slides),
            "scene_gaps": scene_gaps,
        },
    }
    recipe = {
        "mode": prof["inferred_mode"],
        "custom_user_template": True,
        "topic": topic,
        "resolved_style": eff_style,
        "font_profile": prof["font_profile"],
        "anchor_pptx": str(src_p),
        "anchor_color_family": eff_style,
        "bg_mode": "donor",
        "strip_timing_audio": True,
        "sequence": seq,
    }
    return plan, recipe

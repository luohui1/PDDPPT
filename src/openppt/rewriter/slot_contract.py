"""Extract faithful per-slide slot contracts, budgets, charts, tables, overlays, and replaceable pics."""
from __future__ import annotations

from collections import OrderedDict
import hashlib
import io
import json
from pathlib import Path
import posixpath
import re
from typing import Any, Optional
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..ooxml.color_world import (
    _extract_shape_fill_info,
    _extract_theme_colors,
    _iter_tree_world,
    _resolve_color_el,
    _xfrm_box_pt,
)
from ..ooxml.package import A_NS, C_NS, P_NS, R_NS, REL_NS
from ..palettes import apply_color_transforms, clamp_hex
from ..privacy.sanitizer import (
    CORNER_BRAND_RE,
    CORNER_LOGO_NAME_RE,
    INSTITUTION_RE,
    MASTER_WATERMARK_RE,
    PERSON_ROLE_RE,
)

EMU_PER_PT = 12700.0
PT_PER_INCH = 72.0
ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"

_DISPLAY_OR_BRUSH_FONT_RE = re.compile(
    r"(优设标题黑|创客贴金刚体|演示光芒体|得意黑|猫啃网风雅宋|字体圈欣意冠黑|腾讯体|"
    r"YouSheBiaoTiHei|CKTKingKong|SlideTownsoul|Slidexiaxing|TencentSans|Bebas\s*Neue|"
    r"行楷|手书|镇魂|流云|春风|夏行|飞云|悠然|狂草|毛笔)",
    re.IGNORECASE,
)
_CHROME_PRST_GEOMS: set[str] = {
    "roundRect",
    "round1Rect",
    "round2SameRect",
    "round2DiagRect",
    "parallelogram",
    "homePlate",
    "chevron",
    "pentagon",
    "hexagon",
    "ellipse",
    "can",
    "pill",
}
_CHROME_NAME_TOKENS: tuple[str, ...] = (
    "圆角",
    "pill",
    "badge",
    "tag",
    "chip",
    "mask",
    "button",
    "btn",
    "标签",
)
_TOC_CUE_RE = re.compile(r"(目录|提纲|contents|agenda|outline|章节导航|核心目录)", re.IGNORECASE)
_CLOSING_CUE_RE = re.compile(r"(谢谢|感谢|thank|q&a|敬请|汇报完毕|致谢)", re.IGNORECASE)
_PAIN_CUE_RE = re.compile(r"(痛点|瓶颈|难题|挑战|现状|困扰|问题|problem|challenge|pain)", re.IGNORECASE)
_FLOW_CUE_RE = re.compile(r"(流程|步骤|链路|机制|原理|工作流|闭环|workflow|process|pipeline)", re.IGNORECASE)
_ARCH_CUE_RE = re.compile(r"(架构|系统|平台|方案|核心技术|模块|architecture|system|platform)", re.IGNORECASE)
_ROADMAP_CUE_RE = re.compile(r"(规划|路线|里程|阶段|计划|roadmap|timeline|milestone)", re.IGNORECASE)
_RESULT_CUE_RE = re.compile(r"(实测|效果|案例|结果|成果|验证|对比|指标|result|impact|benchmark)", re.IGNORECASE)
_UNIT_OR_SYMBOL_RE = re.compile(
    r"^(?:%|‰|\+|x|X|倍|万|亿|亿元|万元|元|秒|ms|s|Hz|dB|GB|MB|TB|km|°|℃|分|天|年|个|项|家|篇|起|例|次|人|位)$"
)
_HERO_NUMBER_RE = re.compile(r"^\s*[+\-]?\d+(?:\.\d+)?(?:\s*[%+xX倍])?\s*$")
_HERO_SHORT_NUM_TOKEN_RE = re.compile(
    r"^\s*[+\-<>≤≥≈~]?\s*\d+(?:[.,:/\-]\d+)?(?:\s*[%+xX倍万亿kKmMgGtTpP]+)?\s*$"
)
_CAPTION_EXPLICIT_RE = re.compile(r"(?:数据来源|来源\s*[:：]|注\s*[:：]|source\s*[:：]|\bsource\b)", re.IGNORECASE)
_CAPTION_SOFT_RE = re.compile(r"(?:数据|来源|注:|Source)", re.IGNORECASE)
_PRESERVE_STYLE_HINT = (
    "Keep donor gradient/badge fill (avoid overriding 'col' unless contrast fails); "
    "freely adjust 'dw'/'dy'/'box_pt' (within free_right_pt/free_bottom_pt) and 'sz'/'font_ea' to fit content hierarchy."
)
_KV_PAIR_HINT = (
    "Write concise authentic project/presenter/date metadata or hide_slots together; "
    "avoid robotic filler like B2B / V10."
)
_SUSPECT_OVERLAY_HINT = (
    "Inspect rendered thumbnail or include in hide_pics if donor mascot/arrow clashes with your topic."
)


def cjk_units(text: str) -> float:
    """Estimate Chinese-equivalent visual width units (CJK=1.0, ASCII=0.55, punct/space=0.35)."""
    u = 0.0
    for ch in text or "":
        if "\u4e00" <= ch <= "\u9fff" or "\u3000" <= ch <= "\u303f" or "\uff00" <= ch <= "\uffef":
            u += 1.0
        elif ch in ("\n", "\r", "\t"):
            continue
        elif ch.isspace() or ch in ",.;:!?-_/\\|()[]{}'\"~`@#$%^&*+=<>":
            u += 0.35
        else:
            u += 0.55
    return round(u, 2)


def norm_key(text: str) -> str:
    """Normalize text for cross-slide repeated label clustering."""
    s = re.sub(r"[\s\r\n\t\u00b7\u30fb\u2022]+", " ", str(text or "")).strip()
    return s.lower()


def _resolve_rel(owner_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(owner_part), target))


def _rels_path(part_path: str) -> str:
    d = posixpath.dirname(part_path)
    b = posixpath.basename(part_path)
    return f"{d}/_rels/{b}.rels" if d else f"_rels/{b}.rels"


def _slide_paths_and_size(zmap: dict[str, bytes]) -> tuple[list[str], tuple[float, float]]:
    pres = ET.fromstring(zmap["ppt/presentation.xml"])
    sz = pres.find(f"{{{P_NS}}}sldSz")
    sw = round(int(sz.get("cx", "12192000")) / EMU_PER_PT, 1) if sz is not None else 960.0
    sh = round(int(sz.get("cy", "6858000")) / EMU_PER_PT, 1) if sz is not None else 540.0

    rels = ET.fromstring(zmap["ppt/_rels/presentation.xml.rels"])
    r2t = {
        r.get("Id"): _resolve_rel("ppt/presentation.xml", r.get("Target", ""))
        for r in rels
        if r.get("TargetMode") != "External"
    }
    slides: list[str] = []
    sld_lst = pres.find(f"{{{P_NS}}}sldIdLst")
    if sld_lst is not None:
        for el in sld_lst.findall(f"{{{P_NS}}}sldId"):
            rid = el.get(f"{{{R_NS}}}id")
            if rid in r2t and r2t[rid] in zmap:
                slides.append(r2t[rid])
    return slides, (sw, sh)


def _extract_txbody_info(tx_body: ET._Element) -> dict[str, Any]:
    paras: list[str] = []
    sizes_pt: list[float] = []
    bolds: list[bool] = []
    fonts: list[str] = []
    colors: list[str] = []
    has_grad_fill = False
    has_non_flat_fill = False

    def _inspect_rpr_fill(rpr_node: Optional[ET._Element]) -> None:
        nonlocal has_grad_fill, has_non_flat_fill
        if rpr_node is None:
            return
        if rpr_node.find(f"{{{A_NS}}}gradFill") is not None:
            has_grad_fill = True
            has_non_flat_fill = True
        elif (
            rpr_node.find(f"{{{A_NS}}}blipFill") is not None
            or rpr_node.find(f"{{{A_NS}}}pattFill") is not None
        ):
            has_non_flat_fill = True

    for lst_def in tx_body.findall(f"./{{{A_NS}}}lstStyle//{{{A_NS}}}defRPr"):
        _inspect_rpr_fill(lst_def)

    lst_def_pt: Optional[float] = None
    for dr in tx_body.findall(f"./{{{A_NS}}}lstStyle//{{{A_NS}}}defRPr"):
        if dr.get("sz", "").isdigit():
            lst_def_pt = round(int(dr.get("sz", "0")) / 100.0, 1)
            break

    para_runs_list: list[list[tuple[str, Optional[float]]]] = []
    for p_el in tx_body.findall(f"{{{A_NS}}}p"):
        p_def_rpr = p_el.find(f"{{{A_NS}}}pPr/{{{A_NS}}}defRPr")
        _inspect_rpr_fill(p_def_rpr)
        _inspect_rpr_fill(p_el.find(f"{{{A_NS}}}endParaRPr"))
        p_def_pt = (
            round(int(p_def_rpr.get("sz", "0")) / 100.0, 1)
            if p_def_rpr is not None and p_def_rpr.get("sz", "").isdigit()
            else lst_def_pt
        )
        parts: list[str] = []
        cur_runs: list[tuple[str, Optional[float]]] = []
        for ch in p_el:
            ln = ch.tag.split("}")[-1]
            if ln in ("r", "fld"):
                rpr = ch.find(f"{{{A_NS}}}rPr")
                r_pt: Optional[float] = p_def_pt
                if rpr is not None:
                    _inspect_rpr_fill(rpr)
                    if rpr.get("sz") and rpr.get("sz", "").isdigit():
                        r_pt = round(int(rpr.get("sz", "0")) / 100.0, 1)
                        sizes_pt.append(r_pt)
                    if "b" in rpr.attrib:
                        bolds.append(rpr.get("b") in ("1", "true"))
                    for ft_tag in ("ea", "latin"):
                        ft = rpr.find(f"{{{A_NS}}}{ft_tag}")
                        if ft is not None and ft.get("typeface"):
                            fonts.append(ft.get("typeface") or "")
                    sc = rpr.find(f"{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
                    if sc is not None and sc.get("val"):
                        colors.append((sc.get("val") or "").upper())
                t_el = ch.find(f"{{{A_NS}}}t")
                if t_el is not None and t_el.text:
                    parts.append(t_el.text)
                    cur_runs.append((t_el.text, r_pt))
            elif ln == "br":
                parts.append("\n")
        paras.append("".join(parts))
        para_runs_list.append(cur_runs)

    # Fallback default paragraph properties when explicit run sz is omitted
    if not sizes_pt:
        for p_el in tx_body.findall(f"{{{A_NS}}}p"):
            dr = p_el.find(f"{{{A_NS}}}pPr/{{{A_NS}}}defRPr")
            if dr is not None and dr.get("sz", "").isdigit():
                sizes_pt.append(round(int(dr.get("sz", "0")) / 100.0, 1))
    if not sizes_pt:
        for dr in tx_body.findall(f"./{{{A_NS}}}lstStyle//{{{A_NS}}}defRPr"):
            if dr.get("sz", "").isdigit():
                sizes_pt.append(round(int(dr.get("sz", "0")) / 100.0, 1))

    non_empty = [p for p in paras if p.strip()]
    joined = "\n".join(paras).strip()

    split_unit_runs: Optional[dict[str, Any]] = None
    non_empty_para_runs = [pr for p_txt, pr in zip(paras, para_runs_list) if p_txt.strip()]
    if len(non_empty_para_runs) == 1:
        ne_runs = [(rt, rpt) for rt, rpt in non_empty_para_runs[0] if rt.strip()]
        if len(ne_runs) >= 2:
            lead_txt = "".join(rt for rt, _ in ne_runs[:-1]).strip()
            unit_txt = ne_runs[-1][0].strip()
            lead_pts = [rpt for _, rpt in ne_runs[:-1] if rpt is not None]
            num_pt = max(lead_pts) if lead_pts else (max(sizes_pt) if sizes_pt else None)
            unit_pt = ne_runs[-1][1]
            if (
                num_pt is not None
                and unit_pt is not None
                and unit_pt <= 0.72 * num_pt
                and any(ch.isdigit() for ch in lead_txt)
                and bool(_HERO_SHORT_NUM_TOKEN_RE.match(lead_txt))
                and (_UNIT_OR_SYMBOL_RE.match(unit_txt) or (len(unit_txt) <= 4 and not unit_txt.isdigit()))
            ):
                split_unit_runs = {
                    "num_pt": num_pt,
                    "unit_pt": unit_pt,
                    "orig_unit": unit_txt,
                }

    return {
        "paragraphs": paras,
        "non_empty_count": len(non_empty),
        "text": joined,
        "max_pt": max(sizes_pt) if sizes_pt else None,
        "min_pt": min(sizes_pt) if sizes_pt else None,
        "bold": any(bolds),
        "fonts": sorted(set(fonts)),
        "colors": sorted(set(colors)),
        "has_grad_fill": has_grad_fill,
        "has_non_flat_fill": has_non_flat_fill,
        "split_unit_runs": split_unit_runs,
    }


def _infer_role_hint(
    text: str,
    box: tuple[float, float, float, float],
    slide_idx: int,
    total_slides: int,
    max_pt: Optional[float],
    orig_u: float,
    slide_h: float,
    slide_w: float = 960.0,
) -> tuple[str, bool]:
    x, y, w, h = box
    stripped = re.sub(r"\s+", "", text)
    is_single_char = (
        len(stripped) == 1
        or (bool(re.fullmatch(r"\d{1,2}", stripped)) and orig_u <= 1.2)
    )
    if is_single_char:
        return ("section_num" if stripped.isdigit() else "single_char", True)

    pt = max_pt or 12.0
    if y >= slide_h - 48 and pt <= 12.5:
        return ("footer", False)
    if 1 < slide_idx < total_slides and y <= 68 and w <= 220 and orig_u <= 16.0 and pt <= 15.5:
        return ("nav_tab", False)
    if slide_idx == 1:
        if pt >= 26.0 or orig_u >= 4 and y < slide_h * 0.52 and pt >= 20.0:
            return ("cover_title", False)
        if pt >= 14.0 and y < slide_h * 0.68:
            return ("cover_subtitle", False)
        return ("cover_meta", False)
    if slide_idx == total_slides and total_slides >= 3:
        if pt >= 24.0:
            return ("closing_title", False)
        return ("closing_subtitle", False)
    is_centered_or_left_hdr = (x <= slide_w * 0.46) or (abs((x + w * 0.5) - slide_w * 0.5) <= 135.0)
    if y <= 78 and pt >= 17.5 and w >= 120 and is_centered_or_left_hdr:
        return ("slide_title", False)
    if y <= 105 and pt <= 14.0 and orig_u <= 18.0:
        return ("slide_kicker", False)
    if bool(re.fullmatch(r"[+-<>≤≥≈]?\s*\d+(?:[.,]\d+)?\s*(?:[%xX倍项篇件个年天小时分秒万亿kKmMgGtTpP/+]*)", stripped)):
        return ("kpi_value", False)
    if orig_u <= 18.0 and (pt >= 12.5 or h <= 36.0):
        return ("card_title", False)
    return ("card_body", False)


def _classify_slot_semantic_role(
    text: str,
    box: tuple[float, float, float, float],
    max_pt: Optional[float],
    bold: bool,
    b_hi: float,
    *,
    is_nav_tab: bool = False,
) -> str:
    """Assign a fine-grained semantic role for slot pairing, sync filtering, and guidance."""
    if is_nav_tab:
        return "nav_tab"
    orig_s = str(text or "").strip()
    font_pt = float(max_pt) if max_pt is not None else 12.0
    x, y, _, _ = box

    if _UNIT_OR_SYMBOL_RE.match(orig_s):
        return "unit_or_symbol"
    if y <= 78.0 and x <= 360.0 and font_pt >= 16.0:
        return "page_header"
    if (
        _CAPTION_EXPLICIT_RE.search(orig_s)
        or (font_pt <= 13.5 and _CAPTION_SOFT_RE.search(orig_s) and (y >= 360.0 or font_pt <= 12.5))
        or (y >= 475.0 and font_pt <= 12.0)
    ):
        return "caption_or_source"
    if y <= 90.0 and font_pt < 16.0 and re.fullmatch(r"0?\d{1,2}", orig_s):
        return "section_kicker"

    compact = re.sub(r"\s+", "", orig_s)
    if _HERO_NUMBER_RE.match(orig_s) or (
        font_pt >= 18.0
        and len(compact) <= 8
        and any(ch.isdigit() for ch in compact)
        and bool(_HERO_SHORT_NUM_TOKEN_RE.match(orig_s))
    ):
        return "hero_number"
    if y <= 90.0 and font_pt < 16.0:
        return "section_kicker"
    if b_hi <= 16.0 or (bold and font_pt >= 14.0):
        return "card_title"
    return "body_copy"


def _pair_number_and_unit_slots(slots: list[dict[str, Any]]) -> None:
    """Pair hero_number slots with adjacent right/overlapping unit_or_symbol slots."""
    hero_slots = [sl for sl in slots if sl.get("semantic_role") == "hero_number"]
    if not hero_slots:
        return

    for n_slot in hero_slots:
        nx, ny, nw, nh = (float(v) for v in n_slot["box_pt"])
        ncy = ny + nh * 0.5
        n_pt = float(n_slot["max_pt"]) if n_slot.get("max_pt") is not None else 12.0
        n_orig = str(n_slot.get("text") or "").strip()
        for u_slot in slots:
            if u_slot is n_slot:
                continue
            u_orig = str(u_slot.get("text") or "").strip()
            if u_slot.get("semantic_role") == "unit_or_symbol":
                continue
            if not u_orig or len(u_orig) > 3 or u_orig.isdigit():
                continue
            if u_slot.get("semantic_role") in ("nav_tab", "page_header", "section_kicker", "hero_number", "caption_or_source"):
                continue
            ux, uy, _, uh = (float(v) for v in u_slot["box_pt"])
            ucy = uy + uh * 0.5
            u_pt = float(u_slot["max_pt"]) if u_slot.get("max_pt") is not None else 12.0
            dx = ux - (nx + nw)
            if -10.0 <= dx <= 38.0 and abs(ucy - ncy) <= max(nh, uh) * 0.78 and u_pt < n_pt:
                if re.fullmatch(r"0\d", n_orig) and not _UNIT_OR_SYMBOL_RE.match(u_orig) and not re.fullmatch(r"[A-Za-z%+×/°℃μΩ]+", u_orig):
                    continue
                u_slot["semantic_role"] = "unit_or_symbol"

    unit_slots = [sl for sl in slots if sl.get("semantic_role") == "unit_or_symbol"]
    if not unit_slots:
        return

    candidates: list[tuple[tuple[float, float, float], dict[str, Any], dict[str, Any]]] = []
    for n_slot in hero_slots:
        nx, ny, nw, nh = (float(v) for v in n_slot["box_pt"])
        ncy = ny + nh * 0.5
        for u_slot in unit_slots:
            if u_slot is n_slot:
                continue
            ux, uy, _, uh = (float(v) for v in u_slot["box_pt"])
            ucy = uy + uh * 0.5
            dx = ux - (nx + nw)
            dy = abs(ucy - ncy)
            if -10.0 <= dx <= 38.0 and dy <= max(nh, uh) * 0.78:
                candidates.append(((round(dy, 2), round(max(0.0, dx), 2), round(abs(dx), 2)), n_slot, u_slot))

    candidates.sort(key=lambda item: item[0])
    paired_nums: set[str] = set()
    paired_units: set[str] = set()
    for _, n_slot, u_slot in candidates:
        nid = str(n_slot["slot_id"])
        uid = str(u_slot["slot_id"])
        if nid in paired_nums or uid in paired_units:
            continue
        paired_nums.add(nid)
        paired_units.add(uid)
        n_slot["paired_unit_slot"] = uid
        n_slot["paired_unit_text"] = str(u_slot.get("text") or "").strip()
        u_slot["paired_number_slot"] = nid


def _classify_picture_role(
    box: tuple[float, float, float, float],
    sem: dict[str, Any],
    *,
    has_svg: bool,
    is_tiled: bool,
    sw: float,
    sh: float,
    slide_area: float,
) -> tuple[str, bool, bool, Optional[str]]:
    """Classify `<p:pic>` role with secondary donor-subject guard on passive roles."""
    x0, y0, w, h = (float(v) for v in box)
    x1, y1 = x0 + w, y0 + h
    area = w * h
    alpha_frac = float(sem["alpha_frac"])
    core_opacity = float(sem["core_opacity"])
    is_photographic = bool(sem["is_photographic"])
    is_high_edge_var = bool(sem["is_high_edge_variance"])
    hue_bins = int(sem["hue_bins"])
    alpha_sharp_ratio = float(sem.get("alpha_sharp_ratio", 0.0))
    solid_vis_ratio = float(sem.get("solid_vis_ratio", 1.0))
    aspect_wh = w / max(1.0, h)
    is_flat_monochrome_glow_tile = (
        not has_svg
        and not is_tiled
        and not is_photographic
        and hue_bins <= 1
        and float(sem.get("edge_density", 0.0)) < 0.042
        and max(w, h) <= 115.0
    )
    is_off_canvas_bleed_orb = (
        not has_svg
        and not is_tiled
        and area < 0.45 * slide_area
        and (x0 < -20.0 or y0 < -20.0 or x1 > sw + 20.0 or y1 > sh + 20.0)
        and (not is_photographic or hue_bins <= 2)
    )
    is_monochrome_radial_orb = (
        not has_svg
        and not is_tiled
        and alpha_frac >= 0.25
        and hue_bins <= 2
        and alpha_sharp_ratio < 0.008
        and 0.78 <= aspect_wh <= 1.28
    )
    is_sharp_silhouette_cutout = (
        not has_svg
        and not is_tiled
        and 0.15 <= alpha_frac <= 0.94
        and solid_vis_ratio >= 0.38
        and alpha_sharp_ratio >= 0.035
        and hue_bins >= 2
        and min(w, h) >= 60.0
        and area >= 5400.0
        and w < 0.85 * sw
    )

    is_full_width_edge_band = (
        not has_svg
        and not is_tiled
        and w >= 0.88 * sw
        and h >= 0.22 * sh
        and x0 <= 12.0
        and x1 >= sw - 12.0
        and (y1 >= sh + 16.0 or y0 <= -16.0 or y0 >= 0.52 * sh or y1 <= 0.48 * sh)
        and alpha_frac < 0.50
    )
    is_monochrome_wave_band = (
        not has_svg
        and not is_tiled
        and w >= 0.88 * sw
        and x0 <= 12.0
        and x1 >= sw - 12.0
        and hue_bins <= 1
        and alpha_frac >= 0.40
    )

    is_domain_scene_bg = False
    is_donor_subject_risk = False
    bg_kind: Optional[str] = None

    if area >= 0.65 * slide_area:
        p_role = "backdrop_photo"
        is_domain_scene_bg = bool(is_photographic and is_high_edge_var)
        bg_kind = "domain_scene_bg" if is_domain_scene_bg else "abstract_stage_bg"
    elif is_full_width_edge_band:
        p_role = "backdrop_photo"
        is_domain_scene_bg = bool(
            is_photographic and (is_high_edge_var or float(sem["edge_density"]) >= 0.10)
        )
        bg_kind = "domain_edge_band_bg" if is_domain_scene_bg else "decorative_edge_band"
    elif is_monochrome_wave_band or (
        not has_svg
        and not is_tiled
        and not is_sharp_silhouette_cutout
        and alpha_frac >= 0.45
        and (not is_photographic or core_opacity < 0.14)
        and (
            min(w, h) >= 54.0
            or alpha_frac >= 0.75
            or (max(w, h) / max(1.0, min(w, h))) >= 3.2
        )
    ):
        p_role = "lighting_overlay"
    elif is_monochrome_radial_orb or is_flat_monochrome_glow_tile or is_off_canvas_bleed_orb:
        p_role = "decor_or_icon"
    elif (
        not has_svg
        and not is_tiled
        and not is_monochrome_wave_band
        and (
            (
                alpha_frac >= 0.15
                and is_photographic
                and core_opacity >= 0.16
                and min(w, h) >= 28.0
                and area >= 900.0
            )
            or is_sharp_silhouette_cutout
        )
    ):
        p_role = "cutout_subject_photo"
        is_donor_subject_risk = True
    elif not has_svg and not is_tiled and (
        (min(w, h) >= 36.0 and area >= 2200.0 and alpha_frac < 0.65)
        or (min(w, h) >= 18.0 and max(w, h) >= 52.0 and alpha_frac < 0.25)
    ):
        p_role = "content_photo"
    else:
        p_role = "decor_or_icon"

    if (
        p_role in ("decor_or_icon", "lighting_overlay")
        and is_photographic
        and alpha_frac < 0.35
        and core_opacity >= 0.75
        and is_high_edge_var
        and area >= 0.06 * slide_area
    ):
        if w >= 0.55 * sw or h >= 0.55 * sh:
            p_role = "backdrop_photo"
            is_domain_scene_bg = True
            bg_kind = "domain_scene_bg"
        else:
            p_role = "content_photo"

    return p_role, is_domain_scene_bg, is_donor_subject_risk, bg_kind


def _extract_chart_summary(chart_blob: bytes, r_map: dict[str, str], chart_part: str) -> dict[str, Any]:
    root = ET.fromstring(chart_blob)
    # Chart title
    title_t = "".join(t.text or "" for t in root.findall(f".//{{{C_NS}}}title//{{{A_NS}}}t")).strip()
    ser_nodes = root.findall(f".//{{{C_NS}}}ser")
    series: list[dict[str, Any]] = []
    cats: list[str] = []
    for si, ser in enumerate(ser_nodes):
        s_name = "".join(v.text or "" for v in ser.findall(f"./{{{C_NS}}}tx//{{{C_NS}}}v")).strip()
        if not s_name:
            s_name = "".join(t.text or "" for t in ser.findall(f"./{{{C_NS}}}tx//{{{A_NS}}}t")).strip()
        vals = [v.text or "" for v in ser.findall(f"./{{{C_NS}}}val//{{{C_NS}}}pt/{{{C_NS}}}v")]
        if not vals:
            vals = [v.text or "" for v in ser.findall(f"./{{{C_NS}}}yVal//{{{C_NS}}}pt/{{{C_NS}}}v")]
        series.append({"name": s_name or f"Series {si + 1}", "n_points": len(vals), "sample_values": vals[:8]})
        if si == 0:
            cats = [
                v.text or ""
                for v in ser.findall(f"./{{{C_NS}}}cat//{{{C_NS}}}strRef//{{{C_NS}}}pt/{{{C_NS}}}v")
            ]
            if not cats:
                cats = [
                    v.text or ""
                    for v in ser.findall(f"./{{{C_NS}}}cat//{{{C_NS}}}numRef//{{{C_NS}}}pt/{{{C_NS}}}v")
                ]

    xlsx_part = None
    for tgt in r_map.values():
        if tgt.endswith(".xlsx"):
            xlsx_part = tgt
            break

    return {
        "chart_part": chart_part,
        "xlsx_part": xlsx_part,
        "title": title_t,
        "categories": cats[:16],
        "series": series,
    }


def _extract_table_summary(tbl_el: ET._Element, idx: int, box: tuple[float, float, float, float]) -> dict[str, Any]:
    rows = tbl_el.findall(f"{{{A_NS}}}tr")
    preview: list[list[str]] = []
    max_cols = 0
    for r in rows:
        tcs = r.findall(f"{{{A_NS}}}tc")
        max_cols = max(max_cols, len(tcs))
        row_txts = [
            " ".join(
                "".join(t.text or "" for t in p.findall(f".//{{{A_NS}}}t")).strip()
                for p in tc.findall(f".//{{{A_NS}}}p")
            ).strip()
            for tc in tcs
        ]
        preview.append(row_txts)
    return {
        "table_idx": idx,
        "box_pt": list(box),
        "rows": len(rows),
        "cols": max_cols,
        "preview": preview,
    }


def _cluster_single_char_slots(slots: list[dict[str, Any]], s_idx: int) -> list[dict[str, Any]]:
    """Group spatially adjacent/sequential non-digit `single_char` display slots into `char_clusters`."""
    candidates = [
        sl
        for sl in slots
        if sl.get("single_char")
        and sl.get("role_hint") != "section_num"
        and not re.sub(r"\s+", "", str(sl.get("text") or "")).isdigit()
    ]
    if len(candidates) < 2:
        return []

    def _adjacent(a: dict[str, Any], b: dict[str, Any]) -> bool:
        ax, ay, aw, ah = a["box_pt"]
        bx, by, bw, bh = b["box_pt"]
        acx, acy = ax + aw * 0.5, ay + ah * 0.5
        bcx, bcy = bx + bw * 0.5, by + bh * 0.5
        gap_x = max(0.0, max(ax, bx) - min(ax + aw, bx + bw))
        gap_y = max(0.0, max(ay, by) - min(ay + ah, by + bh))
        horiz = abs(acy - bcy) <= max(ah, bh, 48.0) * 1.15 and gap_x <= max(aw, bw, 72.0) * 2.0
        vert = abs(acx - bcx) <= max(aw, bw, 48.0) * 1.15 and gap_y <= max(ah, bh, 72.0) * 2.0
        return horiz or vert

    n = len(candidates)
    visited = [False] * n
    clusters: list[dict[str, Any]] = []
    cc_counter = 1
    for i in range(n):
        if visited[i]:
            continue
        queue = [i]
        visited[i] = True
        comp_idx: list[int] = []
        while queue:
            cur = queue.pop(0)
            comp_idx.append(cur)
            for j in range(n):
                if not visited[j] and _adjacent(candidates[cur], candidates[j]):
                    visited[j] = True
                    queue.append(j)
        if len(comp_idx) < 2:
            continue
        comp = [candidates[idx] for idx in comp_idx]
        xs = [sl["box_pt"][0] + sl["box_pt"][2] * 0.5 for sl in comp]
        ys = [sl["box_pt"][1] + sl["box_pt"][3] * 0.5 for sl in comp]
        if (max(xs) - min(xs)) >= (max(ys) - min(ys)):
            comp.sort(key=lambda sl: (sl["box_pt"][0] + sl["box_pt"][2] * 0.5, sl["box_pt"][1]))
        else:
            comp.sort(key=lambda sl: (sl["box_pt"][1] + sl["box_pt"][3] * 0.5, sl["box_pt"][0]))
        char_count = len(comp)
        orig_text = "".join(re.sub(r"\s+", "", str(sl.get("text") or "")) for sl in comp)
        clusters.append({
            "cluster_id": f"s{s_idx:02d}_cc{cc_counter:02d}",
            "slot_ids": [sl["slot_id"] for sl in comp],
            "exact_char_count": char_count,
            "orig_text": orig_text,
            "agent_hint": (
                f"Fill with a cohesive {char_count}-character brand emblem/abbreviation; "
                f"never clip a longer name mid-word (for a {char_count + 1}-char brand use a "
                f"{char_count}-char abbreviation or hide unused boxes)."
            ),
        })
        cc_counter += 1
    return clusters


def _detect_kv_pairs(
    slots: list[dict[str, Any]],
    *,
    is_cover_or_closing: bool,
    own_fill_ids: set[str],
) -> list[dict[str, Any]]:
    """Detect compact label+value metadata pairs on cover/closing slides."""
    if not is_cover_or_closing or len(slots) < 2:
        return []

    max_gap_pt = 1.2 * PT_PER_INCH
    label_max_w = 2.4 * PT_PER_INCH + 0.5
    value_max_w = 3.6 * PT_PER_INCH + 0.5

    cands = [
        sl
        for sl in slots
        if not sl.get("single_char")
        and (sl.get("max_pt") is None or float(sl["max_pt"]) < 22.0)
        and (sl["box_pt"][3] / PT_PER_INCH) <= 0.9
        and float(sl.get("orig_u", 0.0)) <= 16.0
    ]
    if len(cands) < 2:
        return []

    scored: list[tuple[tuple[int, int, float, int], dict[str, Any], dict[str, Any]]] = []
    for a in cands:
        ax, ay, aw, ah = a["box_pt"]
        if aw > label_max_w:
            continue
        acx, acy = ax + aw * 0.5, ay + ah * 0.5
        a_txt = str(a.get("text") or "").strip()
        a_is_key_like = (
            a["slot_id"] in own_fill_ids
            or a_txt.endswith((":", "："))
            or float(a.get("orig_u", 0.0)) <= 6.0
        )
        for b in cands:
            if a["slot_id"] == b["slot_id"]:
                continue
            bx, by, bw, bh = b["box_pt"]
            if bw > value_max_w:
                continue
            bcx, bcy = bx + bw * 0.5, by + bh * 0.5
            b_txt = str(b.get("text") or "").strip()
            gap_x = bx - (ax + aw)
            gap_y = by - (ay + ah)
            horiz = (
                bcx > acx
                and -12.0 <= gap_x <= max_gap_pt
                and abs(acy - bcy) <= max(ah, bh, 24.0) * 0.95
            )
            vert = (
                bcy > acy
                and -8.0 <= gap_y <= max_gap_pt
                and (abs(acx - bcx) <= max(aw, bw, 40.0) * 0.95 or abs(ax - bx) <= 24.0)
            )
            if not (horiz or vert):
                continue
            if b["slot_id"] in own_fill_ids and a["slot_id"] not in own_fill_ids:
                continue
            key_cue = 0 if (a_is_key_like and (b["slot_id"] not in own_fill_ids or "xxx" in b_txt.lower() or not b_txt.endswith((":", "：")))) else 1
            orient_rank = 0 if horiz else 1
            eff_gap = max(0.0, gap_x if horiz else gap_y)
            scored.append(((orient_rank, key_cue, round(eff_gap, 2), int(a["shape_idx"])), a, b))

    scored.sort(key=lambda item: item[0])
    used: set[str] = set()
    pairs: list[tuple[tuple[float, float], dict[str, Any]]] = []
    for _, lbl, val in scored:
        lid, vid = lbl["slot_id"], val["slot_id"]
        if lid in used or vid in used:
            continue
        used.add(lid)
        used.add(vid)
        pairs.append((
            (lbl["box_pt"][1], lbl["box_pt"][0]),
            {
                "label_slot": lid,
                "value_slot": vid,
                "orig_label": lbl["text"],
                "orig_value": val["text"],
                "agent_hint": _KV_PAIR_HINT,
            },
        ))
    pairs.sort(key=lambda item: item[0])
    return [p for _, p in pairs]


def _infer_slide_scene_guess(
    s_idx: int,
    total_slides: int,
    slots: list[dict[str, Any]],
    tables: list[dict[str, Any]],
    explicit_scene: Optional[str] = None,
    charts: Optional[list[dict[str, Any]]] = None,
) -> str:
    if explicit_scene:
        return explicit_scene.strip().lower()
    if s_idx == 1 and total_slides >= 2:
        return "cover"
    joined = "\n".join(str(sl.get("text") or "") for sl in slots)
    if s_idx == total_slides and total_slides >= 2:
        if total_slides >= 4 or _CLOSING_CUE_RE.search(joined) or any(sl.get("role_hint") == "closing_title" for sl in slots):
            return "closing"
    if 2 <= s_idx < max(3, total_slides):
        sec_nums = sum(1 for sl in slots if sl.get("role_hint") == "section_num")
        if (_TOC_CUE_RE.search(joined) or (sec_nums >= 3 and not charts)) and not tables:
            return "toc"
    return "content"


def _is_decorative_chart(
    c_sum: dict[str, Any],
    box: tuple[float, float, float, float],
    *,
    slide_scene_guess: str,
) -> bool:
    w_in = box[2] / PT_PER_INCH
    h_in = box[3] / PT_PER_INCH
    if slide_scene_guess in ("cover", "toc", "closing"):
        return True
    if w_in < 1.15 or h_in < 0.85:
        return True
    # Only flag compact ornament charts when BOTH width and height are small;
    # 2x2 real data panels (w ~ 2.5-3.0in, h ~ 1.19-1.40in) must remain active charts.
    if w_in < 1.60 and h_in < 1.35:
        return True

    cats = c_sum.get("categories") or []
    series = c_sum.get("series") or []
    if not series:
        return False
    cat_units = [cjk_units(str(c).strip()) for c in cats]
    tiny_cats = (not cats) or all(u <= 4.5 for u in cat_units)
    if not tiny_cats:
        return False

    for ser in series:
        vals_raw = ser.get("sample_values") or []
        if len(vals_raw) < 2:
            return False
        try:
            nums = [float(v) for v in vals_raw]
        except (TypeError, ValueError):
            return False
        n = len(nums)
        seq_one = all(abs(nums[i] - float(i + 1)) <= 1e-6 for i in range(n))
        seq_zero = all(abs(nums[i] - float(i)) <= 1e-6 for i in range(n))
        very_tiny_cats = (not cats) or all(u <= 2.0 for u in cat_units)
        if not ((seq_one or seq_zero) and (n >= 3 or very_tiny_cats)):
            return False
    return True


def _collect_active_layouts_and_masters(
    zmap: dict[str, bytes],
    slide_parts: list[str],
) -> tuple[list[str], list[str]]:
    """Trace active slideLayout and slideMaster parts referenced by slides in presentation order."""
    active_layouts: list[str] = []
    seen_layouts: set[str] = set()
    for sp_part in slide_parts:
        rels_p = _rels_path(sp_part)
        if rels_p not in zmap:
            continue
        for rel in ET.fromstring(zmap[rels_p]):
            if rel.get("TargetMode") == "External":
                continue
            if (rel.get("Type") or "").endswith("/slideLayout"):
                tgt = _resolve_rel(sp_part, rel.get("Target", ""))
                if tgt in zmap and tgt not in seen_layouts:
                    seen_layouts.add(tgt)
                    active_layouts.append(tgt)

    active_masters: list[str] = []
    seen_masters: set[str] = set()
    for lay_part in active_layouts:
        rels_p = _rels_path(lay_part)
        if rels_p not in zmap:
            continue
        for rel in ET.fromstring(zmap[rels_p]):
            if rel.get("TargetMode") == "External":
                continue
            if (rel.get("Type") or "").endswith("/slideMaster"):
                tgt = _resolve_rel(lay_part, rel.get("Target", ""))
                if tgt in zmap and tgt not in seen_masters:
                    seen_masters.add(tgt)
                    active_masters.append(tgt)

    return active_layouts, active_masters


def _is_field_only_shape(el: ET._Element) -> bool:
    t_all = [t for t in el.findall(f".//{{{A_NS}}}t") if (t.text or "").strip()]
    if not t_all:
        return False
    txt = "".join(t.text or "" for t in t_all).strip()
    if txt in ("‹#›", "<#>"):
        return True
    fld_t_ids = {id(t) for fld in el.findall(f".//{{{A_NS}}}fld") for t in fld.findall(f".//{{{A_NS}}}t")}
    return all(id(t) in fld_t_ids for t in t_all)


def _scan_layout_and_master_parts(
    zmap: dict[str, bytes],
    active_layouts: list[str],
    active_masters: list[str],
    sw: float,
    sh: float,
    explicit_brand_re: re.Pattern[str],
) -> tuple[list[str], set[str]]:
    """Scan non-placeholder `<p:sp>` texts on active layouts/masters for nav tabs & donor brands."""
    layout_nav_tabs: list[str] = []
    seen_nav: set[str] = set()
    donor_brands: set[str] = set()
    generic_labels = {"contents", "outline", "目录", "提纲", "agenda"}
    max_tab_w = max(260.0, sw * 0.30)

    for part_path in active_layouts + active_masters:
        root = ET.fromstring(zmap[part_path])
        sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            continue

        nav_cands: list[tuple[ET._Element, tuple[float, float, float, float], str, bool]] = []
        corner_cands: list[tuple[ET._Element, str, bool]] = []

        for ln, el, box in _iter_tree_world(sp_tree):
            if ln != "sp" or el.find(f".//{{{P_NS}}}ph") is not None:
                continue
            if _is_field_only_shape(el):
                continue
            tx_body = el.find(f"{{{P_NS}}}txBody")
            if tx_body is None:
                continue
            text = _extract_txbody_info(tx_body)["text"].strip()
            if not text:
                continue

            c_nv = el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
            is_harmonized = bool(
                c_nv is not None
                and (
                    c_nv.get("descr") == "openppt_harmonized_nav"
                    or (c_nv.get("name") or "").startswith("openppt_nav_tab_")
                )
            )
            if not is_harmonized:
                for rx in (CORNER_BRAND_RE, INSTITUTION_RE, PERSON_ROLE_RE, MASTER_WATERMARK_RE, explicit_brand_re):
                    for m in rx.finditer(text):
                        hit = m.group(0).strip()
                        if hit:
                            donor_brands.add(hit)

            x, y, w, h = box
            if (
                -15.0 <= y <= 68.0
                and h <= 68.0
                and 24.0 <= w <= max_tab_w
                and 1 <= len(text) <= 18
                and text.lower() not in generic_labels
            ):
                nav_cands.append((el, box, text, is_harmonized))
            elif y <= 68.0 or y >= sh - 56.0:
                corner_cands.append((el, text, is_harmonized))

        nav_els: set[int] = set()
        if len(nav_cands) >= 3:
            best_row: list[tuple[ET._Element, tuple[float, float, float, float], str, bool]] = []
            for seed in nav_cands:
                scy = seed[1][1] + seed[1][3] * 0.5
                row = [c for c in nav_cands if abs((c[1][1] + c[1][3] * 0.5) - scy) <= 28.0]
                if len(row) > len(best_row):
                    best_row = row
            if 3 <= len(best_row) <= 10:
                best_row.sort(key=lambda item: (item[1][0], item[1][1]))
                span = max(item[1][0] + item[1][2] for item in best_row) - min(item[1][0] for item in best_row)
                x_spread = best_row[-1][1][0] - best_row[0][1][0]
                if span >= sw * 0.25 and x_spread >= sw * 0.20:
                    for el, _, text, is_harm in best_row:
                        nav_els.add(id(el))
                        if text not in seen_nav:
                            seen_nav.add(text)
                            layout_nav_tabs.append(text)
                        if not is_harm and len(text) >= 2 and not text.isdigit():
                            donor_brands.add(text)

        for el, text, is_harm in corner_cands:
            if id(el) in nav_els or is_harm:
                continue
            if len(text) >= 3 and len(text) <= 24 and not text.isdigit() and text.lower() not in generic_labels:
                donor_brands.add(text)

    return layout_nav_tabs, donor_brands


_MEDIA_SEMANTICS_CACHE: OrderedDict[tuple[int, bytes], dict[str, Any]] = OrderedDict()
_MEDIA_SEMANTICS_CACHE_MAX = 512


def _analyze_media_semantics(blob: bytes) -> dict[str, Any]:
    """Analyze raster image semantics on a fast 64x64 thumbnail using NumPy (memoized by SHA-1)."""
    default: dict[str, Any] = {
        "width": 0,
        "height": 0,
        "alpha_frac": 0.0,
        "core_opacity": 0.0,
        "edge_density": 0.0,
        "edge_variance": 0.0,
        "block_edge_std": 0.0,
        "hue_bins": 0,
        "solid_vis_ratio": 0.0,
        "alpha_sharp_ratio": 0.0,
        "is_photographic": False,
        "is_high_edge_variance": False,
    }
    if not blob:
        return default
    cache_key = (len(blob), hashlib.sha1(blob).digest())
    cached = _MEDIA_SEMANTICS_CACHE.get(cache_key)
    if cached is not None:
        _MEDIA_SEMANTICS_CACHE.move_to_end(cache_key)
        return dict(cached)
    try:
        with Image.open(io.BytesIO(blob)) as im:
            iw, ih = im.size
            if iw <= 0 or ih <= 0:
                return default
            has_alpha = im.mode in ("RGBA", "LA", "PA") or "transparency" in im.info
            rgba = im.convert("RGBA")
            thumb = rgba.resize((64, 64), Image.Resampling.LANCZOS)
            arr = np.asarray(thumb, dtype=np.uint8)
    except Exception:
        return default

    alpha_u8 = arr[..., 3]
    alpha_frac = float((alpha_u8 < 240).mean()) if has_alpha else 0.0
    y0, y1 = int(round(64 * 0.2)), int(round(64 * 0.8))
    x0, x1 = int(round(64 * 0.2)), int(round(64 * 0.8))
    core_opacity = float((alpha_u8[y0:y1, x0:x1] >= 230).mean()) if has_alpha else 1.0

    a01 = alpha_u8.astype(np.float32) / 255.0
    if has_alpha:
        vis_alpha_cnt = max(1, int((alpha_u8 >= 24).sum()))
        solid_vis_ratio = float((alpha_u8 >= 225).sum()) / float(vis_alpha_cnt)
        da_max = np.maximum(np.abs(a01[:-1, 1:] - a01[:-1, :-1]), np.abs(a01[1:, :-1] - a01[:-1, :-1]))
        alpha_sharp_ratio = float((da_max >= 0.30).mean())
    else:
        solid_vis_ratio = 1.0
        alpha_sharp_ratio = 0.0
    rgb_raw = arr[..., :3].astype(np.float32) / 255.0
    rgb_eff = rgb_raw * a01[..., None]
    lum = 0.2126 * rgb_eff[..., 0] + 0.7152 * rgb_eff[..., 1] + 0.0722 * rgb_eff[..., 2]

    dx = np.abs(lum[:-1, 1:] - lum[:-1, :-1])
    dy = np.abs(lum[1:, :-1] - lum[:-1, :-1])
    drgb_x = np.abs(rgb_eff[:-1, 1:, :] - rgb_eff[:-1, :-1, :]).max(axis=2)
    drgb_y = np.abs(rgb_eff[1:, :-1, :] - rgb_eff[:-1, :-1, :]).max(axis=2)
    gmag = np.minimum(1.0, (dx + dy) + 0.35 * (drgb_x + drgb_y))

    if has_alpha and alpha_frac >= 0.15:
        vis_edge = (a01[:-1, :-1] >= 0.12) | (a01[:-1, 1:] >= 0.12) | (a01[1:, :-1] >= 0.12)
        edge_density = float(gmag[vis_edge].mean()) if vis_edge.any() else 0.0
    else:
        edge_density = float(gmag.mean())
    edge_variance = float(np.var(gmag))
    blocks = gmag[:60, :60].reshape(4, 15, 4, 15).mean(axis=(1, 3))
    block_edge_std = float(np.std(blocks))

    cmax = rgb_raw.max(axis=2)
    cmin = rgb_raw.min(axis=2)
    delta = cmax - cmin
    sat = np.where(cmax > 1e-6, delta / np.maximum(cmax, 1e-6), 0.0)
    vis_mask = alpha_u8 >= 32
    vis_cnt = max(1, int(vis_mask.sum()))
    cmask = vis_mask & (cmax >= 0.08) & (sat >= 0.18) & (delta >= 0.05)
    hue_bins = 0
    if cmask.any():
        r_ch, g_ch, b_ch = rgb_raw[..., 0], rgb_raw[..., 1], rgb_raw[..., 2]
        hue = np.zeros_like(cmax)
        nz = delta > 1e-6
        rm = nz & (cmax == r_ch)
        gm = nz & (cmax == g_ch) & (~rm)
        bm = nz & (~rm) & (~gm)
        hue[rm] = ((g_ch[rm] - b_ch[rm]) / delta[rm]) % 6.0
        hue[gm] = ((b_ch[gm] - r_ch[gm]) / delta[gm]) + 2.0
        hue[bm] = ((r_ch[bm] - g_ch[bm]) / delta[bm]) + 4.0
        buckets = (np.floor((hue[cmask] / 6.0) * 12.0).astype(np.int32)) % 12
        counts = np.bincount(buckets, minlength=12)
        hue_bins = int(((counts / float(vis_cnt)) >= 0.015).sum())

    is_photographic = bool(edge_density >= 0.045 and (hue_bins >= 3 or core_opacity >= 0.35))
    is_high_edge_variance = bool(
        edge_variance >= 0.002 and (hue_bins >= 2 or edge_density >= 0.065 or block_edge_std >= 0.012)
    )
    res = {
        "width": int(iw),
        "height": int(ih),
        "alpha_frac": round(alpha_frac, 3),
        "core_opacity": round(core_opacity, 3),
        "edge_density": round(edge_density, 4),
        "edge_variance": round(edge_variance, 5),
        "block_edge_std": round(block_edge_std, 4),
        "hue_bins": hue_bins,
        "solid_vis_ratio": round(solid_vis_ratio, 3),
        "alpha_sharp_ratio": round(alpha_sharp_ratio, 4),
        "is_photographic": is_photographic,
        "is_high_edge_variance": is_high_edge_variance,
    }
    _MEDIA_SEMANTICS_CACHE[cache_key] = res
    if len(_MEDIA_SEMANTICS_CACHE) > _MEDIA_SEMANTICS_CACHE_MAX:
        _MEDIA_SEMANTICS_CACHE.popitem(last=False)
    return dict(res)


def _infer_slide_communicative_role(
    slide_scene_guess: str,
    slots: list[dict[str, Any]],
    charts: list[dict[str, Any]],
    tables: list[dict[str, Any]],
    explicit_scene: Optional[str] = None,
) -> str:
    if explicit_scene and explicit_scene.strip():
        return explicit_scene.strip().lower()
    if slide_scene_guess in ("cover", "toc", "closing"):
        return slide_scene_guess
    if charts and any(not c.get("is_decorative") for c in charts):
        return "market_charts"
    if tables:
        return "comparison_table"
    joined = "\n".join(str(sl.get("text") or "") for sl in slots if sl.get("role_hint") not in ("nav_tab", "footer"))
    if _PAIN_CUE_RE.search(joined):
        return "pain_points"
    if _FLOW_CUE_RE.search(joined):
        return "process_workflow"
    if _ARCH_CUE_RE.search(joined):
        return "tech_architecture"
    if _RESULT_CUE_RE.search(joined):
        return "experimental_results"
    if _ROADMAP_CUE_RE.search(joined):
        return "timeline_roadmap"
    return slide_scene_guess or "content"


def _compute_local_context_text(
    pic_box: tuple[float, float, float, float],
    slots: list[dict[str, Any]],
) -> str:
    """Gather concise text from the nearest text slots around ``pic_box``."""
    bx, by, bw, bh = pic_box
    pcx, pcy = bx + bw * 0.5, by + bh * 0.5
    candidates: list[tuple[float, int, str]] = []
    title_fallback: list[str] = []
    for sl in slots:
        txt = re.sub(r"[\s\r\n\t\u00b7\u30fb]+", " ", str(sl.get("text") or "")).strip()
        if not txt:
            continue
        role = str(sl.get("role_hint") or "")
        if role in ("nav_tab", "footer", "section_num", "single_char"):
            continue
        if role in ("slide_title", "cover_title", "closing_title"):
            title_fallback.append(txt)
        sbox = sl.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
        sx, sy, sw_s, sh_s = float(sbox[0]), float(sbox[1]), float(sbox[2]), float(sbox[3])
        gap_x = max(0.0, max(bx, sx) - min(bx + bw, sx + sw_s))
        gap_y = max(0.0, max(by, sy) - min(by + bh, sy + sh_s))
        edge_dist = (gap_x * gap_x + gap_y * gap_y) ** 0.5
        center_dist = (((sx + sw_s * 0.5) - pcx) ** 2 + ((sy + sh_s * 0.5) - pcy) ** 2) ** 0.5
        rank = 0 if role in ("card_title", "card_body", "cover_subtitle", "closing_subtitle", "kpi_value") else 1
        candidates.append((edge_dist + center_dist * 0.15, rank, txt))

    candidates.sort(key=lambda item: (item[0], item[1]))
    picked: list[str] = []
    for dist, _, txt in candidates:
        if dist <= 220.0 or not picked:
            if txt not in picked:
                picked.append(txt)
        if len(picked) >= 2:
            break
    if not picked and title_fallback:
        picked = title_fallback[:1]
    joined = " | ".join(picked)
    return joined[:160]


def _extract_slide_bg_media(
    sl_root: ET._Element,
    sp_part: str,
    r_map: dict[str, str],
    zmap: dict[str, bytes],
    analyze_fn: Any,
) -> dict[str, Any] | None:
    """Inspect `<p:bg><p:bgPr><a:blipFill>` on slide or inherited `<p:sldLayout>`."""
    def _inspect_bg_root(root_el: ET._Element, part_path: str, part_rmap: dict[str, str], source_kind: str) -> dict[str, Any] | None:
        bg_el = root_el.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg")
        if bg_el is None:
            return None
        blip = bg_el.find(f"./{{{P_NS}}}bgPr/{{{A_NS}}}blipFill/{{{A_NS}}}blip")
        if blip is None:
            return None
        rid = blip.get(f"{{{R_NS}}}embed", "")
        media_part = part_rmap.get(rid, "")
        if not media_part or media_part not in zmap:
            return None
        sem = analyze_fn(media_part)
        is_domain = bool(sem["is_photographic"] and sem["is_high_edge_variance"])
        return {
            "part": media_part,
            "kind": "domain_scene_bg" if is_domain else "abstract_stage_bg",
            "is_domain_photo": is_domain,
            "inherited_from": source_kind,
        }

    sl_bg = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg")
    if sl_bg is not None:
        return _inspect_bg_root(sl_root, sp_part, r_map, "slide")

    # Inherit from slideLayout only when slide omits <p:bg>
    rels_p = _rels_path(sp_part)
    lay_part: str | None = None
    if rels_p in zmap:
        for rel in ET.fromstring(zmap[rels_p]):
            if rel.get("TargetMode") != "External" and (rel.get("Type") or "").endswith("/slideLayout"):
                cand = _resolve_rel(sp_part, rel.get("Target", ""))
                if cand in zmap:
                    lay_part = cand
                    break
    if not lay_part:
        return None
    lay_rels_p = _rels_path(lay_part)
    lay_rmap: dict[str, str] = {}
    if lay_rels_p in zmap:
        for rel in ET.fromstring(zmap[lay_rels_p]):
            if rel.get("TargetMode") != "External":
                lay_rmap[rel.get("Id") or ""] = _resolve_rel(lay_part, rel.get("Target", ""))
    try:
        lay_root = ET.fromstring(zmap[lay_part])
    except Exception:
        return None
    return _inspect_bg_root(lay_root, lay_part, lay_rmap, "layout")


def extract_slot_contract(
    pptx_path: str | Path,
    out_json: str | Path | None = None,
    *,
    include_empty: bool = False,
    slide_scenes: list[dict[str, Any]] | dict[int, str] | None = None,
) -> dict[str, Any]:
    """Extract an actionable slot-by-slot contract for lossless rewriting.

    Captures:
    - Ordered text slots with world-coordinate bounding boxes (`x_pt, y_pt, w_pt, h_pt`),
      `orig_u`, `[min_u, max_u]` (`0.72x..1.06x`), `single_char` flags, fonts, `role_hint`,
      `has_grad_fill`, `preserve_style_recommended`, `fill_hex`, and `agent_hint`.
    - `char_clusters` grouping adjacent single-character display boxes.
    - `kv_pairs` detecting compact cover/closing label+value metadata pairs.
    - `sync_groups` clustering repeating cross-slide labels (navigation tabs, section kickers, footers).
    - `charts` (native `<c:chart>` title, categories, series, linked `.xlsx`, and `is_decorative` flags).
    - `tables` + `table_overlay_hints` (text shapes overlapping or adjacent to `<a:tbl>` frames).
    - `replaceable_pics` classifying `<p:pic>` photos vs tiled/svg/decorative icons + `suspect_donor_overlays`.
    """
    src = Path(pptx_path).resolve()
    with zipfile.ZipFile(str(src), "r") as z:
        zmap = {n: z.read(n) for n in z.namelist() if not n.endswith("/")}

    theme_colors = _extract_theme_colors(zmap)
    scene_override: dict[int, str] = {}
    if isinstance(slide_scenes, dict):
        for k, v in slide_scenes.items():
            scene_override[int(k)] = str(v or "")
    elif isinstance(slide_scenes, list):
        for item in slide_scenes:
            if isinstance(item, dict) and item.get("slide") is not None:
                scene_override[int(item["slide"])] = str(item.get("target_scene") or "")

    slide_parts, (sw, sh) = _slide_paths_and_size(zmap)
    total_slides = len(slide_parts)
    slide_area = max(1.0, sw * sh)

    slides_out: list[dict[str, Any]] = []
    harmonized_nav_slot_ids: set[str] = set()
    media_cache: dict[str, dict[str, Any]] = {}
    detected_donor_brands: set[str] = set()
    explicit_brand_re = re.compile(r"(慧灵办公|LOGO\s*HERE|某某科技|某某大学|某某学院)", re.IGNORECASE)

    def _inspect_media(part_name: str) -> dict[str, Any]:
        if part_name in media_cache:
            return media_cache[part_name]
        sem = _analyze_media_semantics(zmap.get(part_name, b""))
        media_cache[part_name] = sem
        return sem

    for s_idx, sp_part in enumerate(slide_parts, start=1):
        sl_root = ET.fromstring(zmap[sp_part])
        rels_p = _rels_path(sp_part)
        r_map: dict[str, str] = {}
        if rels_p in zmap:
            for rel in ET.fromstring(zmap[rels_p]):
                if rel.get("TargetMode") != "External":
                    r_map[rel.get("Id") or ""] = _resolve_rel(sp_part, rel.get("Target", ""))

        slide_bg_media = _extract_slide_bg_media(sl_root, sp_part, r_map, zmap, _inspect_media)
        sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            slides_out.append({
                "slide": s_idx,
                "part": sp_part,
                "slide_communicative_role": "cover" if s_idx == 1 else "content",
                "slide_bg_media": slide_bg_media,
                "slots": [],
                "char_clusters": [],
                "kv_pairs": [],
                "charts": [],
                "tables": [],
                "table_overlay_hints": [],
                "replaceable_pics": [],
                "suspect_donor_overlays": [],
            })
            continue

        slots: list[dict[str, Any]] = []
        charts: list[dict[str, Any]] = []
        tables: list[dict[str, Any]] = []
        pics: list[dict[str, Any]] = []
        suspect_overlays: list[dict[str, Any]] = []
        own_fill_slot_ids: set[str] = set()
        opaque_bg_cards: list[tuple[tuple[float, float, float, float], str]] = []
        frame_wall_boxes: list[tuple[float, float, float, float]] = []

        for ch in sp_tree:
            ch_ln = ch.tag.split("}")[-1]
            if ch_ln in ("nvGrpSpPr", "grpSpPr", "extLst"):
                continue
            cx, cy, cw, ch_h = _xfrm_box_pt(ch)
            if cw <= 0.0 or ch_h <= 0.0:
                continue
            ch_txt = "".join(t.text or "" for t in ch.findall(f".//{{{A_NS}}}t")).strip()
            in_corner = cy <= 56.0 and ch_h <= 62.0 and cw <= 245.0 and (cx >= sw - 255.0 or cx <= 220.0)
            if ch_ln in ("grpSp", "sp") and in_corner and ch_txt:
                if CORNER_BRAND_RE.search(ch_txt) or INSTITUTION_RE.search(ch_txt) or MASTER_WATERMARK_RE.search(ch_txt):
                    for rx in (CORNER_BRAND_RE, INSTITUTION_RE, MASTER_WATERMARK_RE):
                        for m in rx.finditer(ch_txt):
                            detected_donor_brands.add(m.group(0).strip())
            if cx >= sw - 210.0 and cy <= 46.0 and cw <= 195.0 and ch_h <= 54.0:
                for nv in ch.findall(f".//{{{P_NS}}}cNvPr"):
                    nv_name = (nv.get("name") or "").strip()
                    if nv_name and CORNER_LOGO_NAME_RE.search(nv_name):
                        detected_donor_brands.add(f"logo:{nv_name}")

        slot_i = 0
        pic_i = 0
        chart_i = 0
        tbl_i = 0
        top_bar_cands: list[tuple[str, tuple[float, float, float, float]]] = []

        for ln, el, box in _iter_tree_world(sp_tree):
            nv_pr = el.find(f".//{{{P_NS}}}cNvPr")
            shape_name = nv_pr.get("name", "") if nv_pr is not None else ""
            if ln == "sp":
                sp_fill = _extract_shape_fill_info(el, theme_colors)
                if sp_fill["has_own_fill"] and sp_fill["fill_alpha"] >= 0.72 and (box[2] * box[3]) < 0.85 * slide_area:
                    opaque_bg_cards.append((box, sp_fill["fill_hex"]))
                has_ln_border = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}ln/{{{A_NS}}}solidFill") is not None or el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}ln/{{{A_NS}}}gradFill") is not None
                if (sp_fill["has_own_fill"] or has_ln_border) and 2400.0 <= (box[2] * box[3]) < 0.80 * slide_area:
                    frame_wall_boxes.append(box)

                tx_body = el.find(f"{{{P_NS}}}txBody")
                if tx_body is None:
                    continue
                info = _extract_txbody_info(tx_body)
                text = info["text"]
                if not text and not include_empty:
                    continue
                orig_u = cjk_units(text)
                b_lo = round(max(1.0, orig_u * 0.72), 1)
                b_hi = round(max(1.5, orig_u * 1.06), 1)
                role_hint, single_char = _infer_role_hint(
                    text, box, s_idx, total_slides, info["max_pt"], orig_u, sh, sw
                )
                if single_char:
                    b_lo = 1.0
                    b_hi = round(max(1.2, orig_u), 1)
                slot_id = f"s{s_idx:02d}_t{slot_i:02d}"

                is_harmonized_nav = bool(
                    nv_pr is not None
                    and (
                        nv_pr.get("descr") == "openppt_harmonized_nav"
                        or (nv_pr.get("name") or "").startswith("openppt_nav_tab_")
                    )
                )
                if is_harmonized_nav:
                    harmonized_nav_slot_ids.add(slot_id)
                font_pt_val = float(info["max_pt"]) if info["max_pt"] is not None else 12.0
                orig_stripped = text.strip()
                if (
                    not is_harmonized_nav
                    and -10.0 <= box[1] <= 46.0
                    and box[3] <= 48.0
                    and 24.0 <= box[2] <= max(260.0, sw * 0.30)
                    and 1 <= len(orig_stripped) <= 18
                    and font_pt_val <= 15.5
                    and not orig_stripped.isdigit()
                ):
                    top_bar_cands.append((slot_id, box))

                semantic_role = _classify_slot_semantic_role(
                    text,
                    box,
                    info["max_pt"],
                    bool(info["bold"]),
                    b_hi,
                    is_nav_tab=is_harmonized_nav,
                )

                has_grad_fill = bool(info["has_grad_fill"] or sp_fill["has_grad_fill"])
                has_non_flat = bool(info["has_non_flat_fill"] or sp_fill["has_non_flat_fill"])
                has_display_font = any(_DISPLAY_OR_BRUSH_FONT_RE.search(f) for f in info["fonts"])
                is_large_display = info["max_pt"] is not None and float(info["max_pt"]) >= 26.0
                name_low = shape_name.lower()
                is_chrome_pill = bool(
                    sp_fill["has_own_fill"]
                    and (
                        sp_fill["prst_geom"] in _CHROME_PRST_GEOMS
                        or any(tok in name_low for tok in _CHROME_NAME_TOKENS)
                        or (box[3] <= 54.0 and orig_u <= 16.0)
                    )
                )
                preserve_style_recommended = bool(
                    has_grad_fill
                    or has_non_flat
                    or has_display_font
                    or is_large_display
                    or is_chrome_pill
                    or single_char
                )

                eff_fill_hex = sp_fill["fill_hex"] if sp_fill["has_own_fill"] else None
                if sp_fill["has_own_fill"]:
                    own_fill_slot_ids.add(slot_id)
                elif opaque_bg_cards:
                    scx = box[0] + box[2] * 0.5
                    scy = box[1] + box[3] * 0.5
                    for card_box, card_hex in reversed(opaque_bg_cards):
                        cx0, cy0, cw0, ch0 = card_box
                        if cx0 <= scx <= cx0 + cw0 and cy0 <= scy <= cy0 + ch0:
                            eff_fill_hex = card_hex
                            break

                slot_rec: dict[str, Any] = {
                    "slot_id": slot_id,
                    "shape_idx": slot_i,
                    "shape_name": shape_name,
                    "box_pt": list(box),
                    "role_hint": role_hint,
                    "semantic_role": semantic_role,
                    "single_char": single_char,
                    "orig_u": orig_u,
                    "budget_u": [b_lo, b_hi],
                    "max_pt": info["max_pt"],
                    "bold": info["bold"],
                    "fonts": info["fonts"],
                    "colors": info["colors"],
                    "has_grad_fill": has_grad_fill,
                    "preserve_style_recommended": preserve_style_recommended,
                    "para_count": len(info["paragraphs"]),
                    "text": text,
                }
                if eff_fill_hex is not None:
                    slot_rec["fill_hex"] = eff_fill_hex
                if preserve_style_recommended:
                    slot_rec["agent_hint"] = _PRESERVE_STYLE_HINT
                if info.get("split_unit_runs") is not None:
                    slot_rec["split_unit_runs"] = info["split_unit_runs"]
                if len(info["paragraphs"]) > 1:
                    slot_rec["paragraphs"] = info["paragraphs"]
                slots.append(slot_rec)
                slot_i += 1

                for rx in (CORNER_BRAND_RE, INSTITUTION_RE, PERSON_ROLE_RE, MASTER_WATERMARK_RE, explicit_brand_re):
                    for m in rx.finditer(text):
                        hit = m.group(0).strip()
                        if hit:
                            detected_donor_brands.add(hit)

            elif ln == "pic":
                blip = el.find(f".//{{{A_NS}}}blip")
                rid = blip.get(f"{{{R_NS}}}embed", "") if blip is not None else ""
                media_part = r_map.get(rid, "")
                has_svg = blip is not None and blip.find(f".//{{{ASVG_NS}}}svgBlip") is not None
                is_tiled = el.find(f"{{{P_NS}}}blipFill/{{{A_NS}}}tile") is not None
                w, h = box[2], box[3]
                area = round(w * h, 1)
                sem = _inspect_media(media_part)
                px_w = int(sem["width"])
                px_h = int(sem["height"])
                alpha_frac = float(sem["alpha_frac"])
                core_opacity = float(sem["core_opacity"])
                is_photographic = bool(sem["is_photographic"])

                p_role, is_domain_scene_bg, is_donor_subject_risk, bg_kind = _classify_picture_role(
                    box,
                    sem,
                    has_svg=has_svg,
                    is_tiled=is_tiled,
                    sw=sw,
                    sh=sh,
                    slide_area=slide_area,
                )

                pic_rec: dict[str, Any] = {
                    "pic_idx": pic_i,
                    "shape_name": shape_name,
                    "box_pt": list(box),
                    "aspect": round(w / max(1.0, h), 3),
                    "area_pt2": area,
                    "pixel_size": [px_w, px_h],
                    "alpha_frac": alpha_frac,
                    "media_part": media_part,
                    "has_svg_blip": has_svg,
                    "is_tiled": is_tiled,
                    "role": p_role,
                    "is_domain_scene_bg": is_domain_scene_bg,
                    "is_donor_subject_risk": is_donor_subject_risk,
                    "media_semantics": {
                        "core_opacity": core_opacity,
                        "edge_density": sem["edge_density"],
                        "edge_variance": sem["edge_variance"],
                        "hue_bins": sem["hue_bins"],
                        "is_photographic": is_photographic,
                    },
                }
                if bg_kind is not None:
                    pic_rec["bg_kind"] = bg_kind
                pics.append(pic_rec)
                if p_role == "lighting_overlay":
                    w_in = w / PT_PER_INCH
                    h_in = h / PT_PER_INCH
                    if 0.7 <= w_in <= 3.2 and 0.7 <= h_in <= 3.2 and alpha_frac < 0.96:
                        suspect_overlays.append({
                            "pic_idx": pic_i,
                            "shape_name": shape_name,
                            "box_in": [
                                round(box[0] / PT_PER_INCH, 2),
                                round(box[1] / PT_PER_INCH, 2),
                                round(w_in, 2),
                                round(h_in, 2),
                            ],
                            "hint": _SUSPECT_OVERLAY_HINT,
                        })
                pic_i += 1

            elif ln == "graphicFrame":
                ch_ref = el.find(f".//{{{C_NS}}}chart")
                if ch_ref is not None:
                    c_rid = ch_ref.get(f"{{{R_NS}}}id", "")
                    c_part = r_map.get(c_rid, "")
                    if c_part and c_part in zmap:
                        c_rels_p = _rels_path(c_part)
                        c_rmap: dict[str, str] = {}
                        if c_rels_p in zmap:
                            for cr in ET.fromstring(zmap[c_rels_p]):
                                if cr.get("TargetMode") != "External":
                                    c_rmap[cr.get("Id") or ""] = _resolve_rel(c_part, cr.get("Target", ""))
                        c_sum = _extract_chart_summary(zmap[c_part], c_rmap, c_part)
                        c_sum["chart_idx"] = chart_i
                        c_sum["box_pt"] = list(box)
                        charts.append(c_sum)
                        chart_i += 1
                tbl_el = el.find(f".//{{{A_NS}}}tbl")
                if tbl_el is not None:
                    tables.append(_extract_table_summary(tbl_el, tbl_i, box))
                    tbl_i += 1

        if len(top_bar_cands) >= 3:
            best_top_row: list[tuple[str, tuple[float, float, float, float]]] = []
            for seed_id, seed_box in top_bar_cands:
                scy = seed_box[1] + seed_box[3] * 0.5
                row = [item for item in top_bar_cands if abs((item[1][1] + item[1][3] * 0.5) - scy) <= 22.0]
                if len(row) > len(best_top_row):
                    best_top_row = row
            if 3 <= len(best_top_row) <= 10:
                best_top_row.sort(key=lambda item: (item[1][0], item[1][1]))
                span = max(item[1][0] + item[1][2] for item in best_top_row) - min(item[1][0] for item in best_top_row)
                x_spread = best_top_row[-1][1][0] - best_top_row[0][1][0]
                if span >= sw * 0.25 and x_spread >= sw * 0.20:
                    nav_row_ids = {item[0] for item in best_top_row}
                    for sl_item in slots:
                        if sl_item["slot_id"] in nav_row_ids and sl_item.get("semantic_role") != "page_header":
                            sl_item["semantic_role"] = "nav_tab"

        _pair_number_and_unit_slots(slots)

        slide_scene_guess = _infer_slide_scene_guess(
            s_idx,
            total_slides,
            slots,
            tables,
            explicit_scene=scene_override.get(s_idx),
            charts=charts,
        )
        slide_comm_role = _infer_slide_communicative_role(
            slide_scene_guess,
            slots,
            charts,
            tables,
            explicit_scene=scene_override.get(s_idx),
        )
        mp_counts: dict[str, int] = {}
        for pr_c in pics:
            mp_k = str(pr_c.get("media_part") or "")
            if mp_k and float(pr_c["box_pt"][2]) <= 125.0 and float(pr_c["box_pt"][3]) <= 125.0:
                mp_counts[mp_k] = mp_counts.get(mp_k, 0) + 1

        for pic_rec in pics:
            if mp_counts.get(str(pic_rec.get("media_part") or ""), 0) >= 3 and pic_rec.get("role") == "content_photo":
                pic_rec["role"] = "decor_or_icon"
                pic_rec["is_donor_subject_risk"] = False
            p_box_tuple = (
                float(pic_rec["box_pt"][0]),
                float(pic_rec["box_pt"][1]),
                float(pic_rec["box_pt"][2]),
                float(pic_rec["box_pt"][3]),
            )
            pic_rec["local_context_text"] = _compute_local_context_text(p_box_tuple, slots)
            pic_rec["slide_communicative_role"] = slide_comm_role
            px0, py0, pw, ph = p_box_tuple
            px1, py1 = px0 + pw, py0 + ph
            p_area_cur = max(1.0, pw * ph)
            is_bg_role = pic_rec.get("role") == "backdrop_photo"
            enclosed_slots: list[str] = []
            for sl in slots:
                sx0, sy0, sw_s, sh_s = (float(v) for v in sl["box_pt"])
                scx, scy = sx0 + sw_s * 0.5, sy0 + sh_s * 0.5
                center_in = (px0 + 4.0 <= scx <= px1 - 4.0) and (py0 + 4.0 <= scy <= py1 - 4.0)
                ratio_hit = False
                if not is_bg_role and p_area_cur < 0.55 * slide_area:
                    ix0, iy0 = max(px0, sx0), max(py0, sy0)
                    ix1, iy1 = min(px1, sx0 + sw_s), min(py1, sy0 + sh_s)
                    if ix1 > ix0 and iy1 > iy0:
                        inter = (ix1 - ix0) * (iy1 - iy0)
                        min_a = max(1.0, min(p_area_cur, sw_s * sh_s))
                        ratio_hit = (inter / min_a) >= 0.30
                if center_in or ratio_hit:
                    enclosed_slots.append(sl["slot_id"])
            if enclosed_slots:
                pic_rec["overlaps_text_slots"] = enclosed_slots
                pic_rec["overlap_hint"] = (
                    f"Active text slots ({', '.join(enclosed_slots)}) sit inside this picture; "
                    "prefer hide_pics or text-free artwork instead of a text-heavy diagram."
                )
            p_hbins = int((pic_rec.get("media_semantics") or {}).get("hue_bins", 0))
            if slide_scene_guess in ("toc", "section_divider") and pic_rec.get("role") in ("content_photo", "cutout_subject_photo"):
                if enclosed_slots or p_hbins <= 2:
                    pic_rec["role"] = "decor_or_icon"
                    pic_rec["is_donor_subject_risk"] = False
            elif (
                pic_rec.get("role") == "content_photo"
                and enclosed_slots
                and p_area_cur < 0.25 * slide_area
                and (slide_scene_guess in ("cover", "closing") or p_hbins <= 2)
            ):
                pic_rec["role"] = "decor_or_icon"
                pic_rec["is_donor_subject_risk"] = False
            elif (
                slide_comm_role == "patents_awards"
                and pic_rec.get("role") == "cutout_subject_photo"
                and abs((px0 + pw * 0.5) - sw * 0.5) <= 90.0
                and p_area_cur >= 12000.0
            ):
                pic_rec["role"] = "decor_or_icon"
                pic_rec["is_donor_subject_risk"] = False
        for ch_entry in charts:
            c_box = tuple(ch_entry["box_pt"])
            is_dec = _is_decorative_chart(ch_entry, c_box, slide_scene_guess=slide_scene_guess)
            ch_entry["is_decorative"] = is_dec
            if is_dec:
                ch_entry["recommended_action"] = "omit_or_hide"

        char_clusters = _cluster_single_char_slots(slots, s_idx)

        # Separate compact top 4-char chapter pills from main slide_title, and compute spatial clearance + companion icons
        if 1 < s_idx < total_slides and slide_comm_role != "toc":
            top_pills = [
                sl for sl in slots
                if sl.get("role_hint") == "slide_title"
                and float(sl["box_pt"][1]) <= 46.0
                and float(sl.get("orig_u") or 0.0) <= 6.2
                and float(sl["box_pt"][2]) <= 255.0
                and abs((float(sl["box_pt"][0]) + float(sl["box_pt"][2]) * 0.5) - sw * 0.5) <= 135.0
            ]
            lower_hdrs = [
                sl for sl in slots
                if sl not in top_pills
                and not sl.get("single_char")
                and 42.0 <= float(sl["box_pt"][1]) <= 135.0
                and float(sl["box_pt"][0]) <= sw * 0.36
                and float(sl.get("max_pt") or 12.0) >= 18.0
                and float(sl["box_pt"][2]) >= 140.0
            ]
            for tp in top_pills:
                tp["role_hint"] = "chapter_pill"
            if top_pills and lower_hdrs and not any(sl.get("role_hint") == "slide_title" for sl in slots):
                best_hdr = min(lower_hdrs, key=lambda sl: (float(sl["box_pt"][1]), float(sl["box_pt"][0])))
                best_hdr["role_hint"] = "slide_title"

        obstacle_boxes: list[tuple[str, tuple[float, float, float, float]]] = [
            (sl["slot_id"], tuple(sl["box_pt"])) for sl in slots
        ]
        for ci_obs, ch_obs in enumerate(charts):
            obstacle_boxes.append((f"chart_{ci_obs}", tuple(ch_obs["box_pt"])))
        for ti_obs, tb_obs in enumerate(tables):
            obstacle_boxes.append((f"table_{ti_obs}", tuple(tb_obs["box_pt"])))
        for p_obs in pics:
            if p_obs.get("role") in ("content_photo", "cutout_subject_photo"):
                obstacle_boxes.append((f"pic_{p_obs['pic_idx']}", tuple(p_obs["box_pt"])))

        small_icons = [
            p for p in pics
            if p.get("role") in ("decor_or_icon", "lighting_overlay")
            and not p.get("is_domain_scene_bg")
            and 8.0 <= float(p["box_pt"][2]) <= 72.0
            and 8.0 <= float(p["box_pt"][3]) <= 72.0
            and float(p["box_pt"][2]) * float(p["box_pt"][3]) <= 3800.0
        ]
        for sl in slots:
            sx, sy, sw_s, sh_s = (float(v) for v in sl["box_pt"])
            free_r = max(0.0, (sw - 34.0) - (sx + sw_s))
            free_b = max(0.0, (sh - 24.0) - (sy + sh_s))
            # Clamp expansion inside any enclosing card/panel frame wall (including translucent bordered glass panels)
            for fx, fy, fw, fh in frame_wall_boxes:
                if (fx - 4.0 <= sx) and (sx + sw_s <= fx + fw + 6.0) and (fy - 4.0 <= sy) and (sy + sh_s <= fy + fh + 6.0):
                    if fw > sw_s + 8.0 or fh > sh_s + 8.0:
                        free_r = min(free_r, max(0.0, (fx + fw - 10.0) - (sx + sw_s)))
                        free_b = min(free_b, max(0.0, (fy + fh - 8.0) - (sy + sh_s)))
            eff_sh_band = max(sh_s * 1.75, 34.0)
            for oid, (ox, oy, ow, oh) in obstacle_boxes:
                if oid == sl["slot_id"]:
                    continue
                if ox <= sx <= ox + ow and oy <= sy and sx + sw_s <= ox + ow and sy + sh_s <= oy + oh:
                    continue
                v_ov = min(sy + eff_sh_band, oy + oh) - max(sy - 6.0, oy)
                if v_ov > 4.0 and ox >= sx + sw_s - 6.0:
                    free_r = min(free_r, max(0.0, ox - (sx + sw_s) - 10.0))
                h_ov = min(sx + sw_s, ox + ow) - max(sx, ox)
                if h_ov > min(sw_s, ow) * 0.25 and oy >= sy + sh_s - 4.0:
                    free_b = min(free_b, max(0.0, oy - (sy + sh_s) - 6.0))
            sl["free_right_pt"] = round(free_r, 1)
            sl["free_bottom_pt"] = round(free_b, 1)

            comp_icons: list[int] = []
            for ic in small_icons:
                ix, iy, iw, ih = (float(v) for v in ic["box_pt"])
                icx, icy = ix + iw * 0.5, iy + ih * 0.5
                left_adj = (-12.0 <= (sx - (ix + iw)) <= 42.0) and (sy - 14.0 <= icy <= sy + sh_s + 22.0)
                top_adj = (-10.0 <= (sy - (iy + ih)) <= 32.0) and (sx - 18.0 <= icx <= sx + sw_s + 18.0)
                if left_adj or top_adj:
                    comp_icons.append(int(ic["pic_idx"]))
            if comp_icons:
                sl["companion_pics"] = comp_icons
        kv_pairs = _detect_kv_pairs(
            slots,
            is_cover_or_closing=(
                slide_scene_guess in ("cover", "closing")
                or s_idx == 1
                or (s_idx == total_slides and total_slides >= 2 and not charts)
            ),
            own_fill_ids=own_fill_slot_ids,
        )

        # Detect overlay/adjacent text slots over native tables
        overlay_hints: list[dict[str, Any]] = []
        for tbl in tables:
            tx, ty, tw, th = tbl["box_pt"]
            near_slots = []
            for sl in slots:
                sx, sy, sw_s, sh_s = sl["box_pt"]
                cx = sx + sw_s * 0.5
                cy = sy + sh_s * 0.5
                if (tx - 16.0 <= cx <= tx + tw + 16.0) and (ty - 42.0 <= cy <= ty + th + 16.0):
                    near_slots.append(sl["slot_id"])
            if near_slots:
                overlay_hints.append({
                    "table_idx": tbl["table_idx"],
                    "table_box_pt": tbl["box_pt"],
                    "overlapping_slots": near_slots,
                })

        slides_out.append({
            "slide": s_idx,
            "part": sp_part,
            "slide_communicative_role": slide_comm_role,
            "slide_bg_media": slide_bg_media,
            "slots": slots,
            "char_clusters": char_clusters,
            "kv_pairs": kv_pairs,
            "charts": charts,
            "tables": tables,
            "table_overlay_hints": overlay_hints,
            "replaceable_pics": pics,
            "suspect_donor_overlays": suspect_overlays,
        })

    # Promote cross-slide repeated y<=46pt chapter bar items to nav_tab, then build sync_groups safely
    top_bar_slides_by_nk: dict[str, set[int]] = {}
    for sl in slides_out:
        s_idx = int(sl.get("slide", 0))
        for slot in sl.get("slots") or []:
            bx = slot.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
            font_pt = float(slot["max_pt"]) if slot.get("max_pt") is not None else 12.0
            nk = norm_key(str(slot.get("text") or ""))
            if (
                nk
                and not nk.isdigit()
                and -10.0 <= float(bx[1]) <= 46.0
                and float(bx[3]) <= 48.0
                and float(bx[2]) <= max(260.0, sw * 0.30)
                and 1.2 <= float(slot.get("orig_u", 0.0)) <= 16.0
                and font_pt <= 17.5
                and slot.get("semantic_role") not in ("page_header", "unit_or_symbol", "caption_or_source")
            ):
                top_bar_slides_by_nk.setdefault(nk, set()).add(s_idx)

    repeated_top_bar_nks = {nk for nk, sset in top_bar_slides_by_nk.items() if len(sset) >= 2}
    if repeated_top_bar_nks:
        for sl in slides_out:
            for slot in sl.get("slots") or []:
                bx = slot.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
                font_pt = float(slot["max_pt"]) if slot.get("max_pt") is not None else 12.0
                nk = norm_key(str(slot.get("text") or ""))
                if (
                    nk in repeated_top_bar_nks
                    and -10.0 <= float(bx[1]) <= 46.0
                    and font_pt <= 17.5
                    and slot.get("semantic_role") not in ("page_header", "unit_or_symbol", "caption_or_source")
                ):
                    slot["semantic_role"] = "nav_tab"

    label_occurrences: dict[str, list[dict[str, Any]]] = {}
    for sl in slides_out:
        s_idx = int(sl.get("slide", 0))
        is_interior = 1 < s_idx < total_slides
        for slot in sl.get("slots") or []:
            sid = str(slot["slot_id"])
            text = str(slot.get("text") or "")
            orig_u = float(slot.get("orig_u", 0.0))
            nk = norm_key(text)
            if not nk or slot.get("single_char") or not (1.2 <= orig_u <= 24.0) or nk.isdigit():
                continue
            sem_role = str(slot.get("semantic_role") or "")
            font_pt = float(slot["max_pt"]) if slot.get("max_pt") is not None else 12.0
            if sem_role == "page_header" or (is_interior and font_pt >= 16.0 and sem_role != "nav_tab"):
                continue
            bx = slot.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
            sx, sy, sw_s = float(bx[0]), float(bx[1]), float(bx[2])
            is_cover_closing_meta = (
                not is_interior
                and font_pt <= 18.0
                and slot.get("role_hint") not in ("cover_title", "closing_title")
            )
            is_small_chrome = (
                font_pt <= 14.5
                and (
                    sem_role in ("section_kicker", "caption_or_source")
                    or slot.get("role_hint") in ("nav_tab", "footer", "slide_kicker")
                    or sy <= 90.0
                    or sy >= sh - 70.0
                    or sx <= 40.0
                    or (sx + sw_s) >= sw - 40.0
                )
            )
            if sem_role == "nav_tab" or sid in harmonized_nav_slot_ids or is_small_chrome or is_cover_closing_meta:
                label_occurrences.setdefault(nk, []).append({
                    "slide": s_idx,
                    "slot_id": sid,
                    "text": text,
                    "orig_u": orig_u,
                    "budget_u": slot["budget_u"],
                })

    # Cluster repeating labels across >=2 distinct slides into sync_groups
    sync_groups: list[dict[str, Any]] = []
    slot_to_group: dict[str, str] = {}
    g_counter = 1
    for nk, occs in sorted(label_occurrences.items(), key=lambda kv: (-len(kv[1]), kv[0])):
        distinct_slides = {o["slide"] for o in occs}
        if len(distinct_slides) < 2:
            continue
        gid = f"sync_{g_counter:02d}"
        g_counter += 1
        sync_groups.append({
            "group_id": gid,
            "sample_text": occs[0]["text"],
            "orig_u": occs[0]["orig_u"],
            "budget_u": occs[0]["budget_u"],
            "count": len(occs),
            "slide_span": sorted(distinct_slides),
            "occurrences": [{"slide": o["slide"], "slot_id": o["slot_id"]} for o in occs],
        })
        for o in occs:
            slot_to_group[o["slot_id"]] = gid

    for sl in slides_out:
        for slot in sl["slots"]:
            if slot["slot_id"] in slot_to_group:
                slot["sync_group"] = slot_to_group[slot["slot_id"]]

    active_layouts, active_masters = _collect_active_layouts_and_masters(zmap, slide_parts)
    layout_nav_tabs, layout_donor_brands = _scan_layout_and_master_parts(
        zmap,
        active_layouts,
        active_masters,
        sw,
        sh,
        explicit_brand_re,
    )
    detected_donor_brands |= layout_donor_brands

    contract = {
        "source_pptx": str(src),
        "slide_size_pt": [sw, sh],
        "slide_count": total_slides,
        "detected_donor_brands": sorted(detected_donor_brands),
        "layout_nav_tabs": layout_nav_tabs,
        "sync_groups": sync_groups,
        "slides": slides_out,
    }
    if out_json is not None:
        out_p = Path(out_json)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")
    return contract

"""Lossless in-place OOXML rewriter for assembled template decks and comprehensive post-audit."""
from __future__ import annotations

import copy
import io
import json
import math
import os
from pathlib import Path
import posixpath
import re
from typing import Any, Optional
import zipfile

from lxml import etree as ET
import numpy as np
import openpyxl
from PIL import Image, ImageFilter

from ..engines.charts_tables import (
    VIEW3D_CHART_TYPES,
    analyze_chart_trend,
    build_standalone_chart_parts,
    mount_chart_visual_overlays,
)
from ..ir import CHART_TYPE_ALIASES, CHART_TYPES_ALL, ChartSpec, resolve_peak_callout, validate_chart_data
from ..ooxml.package import A_NS, C_NS, CT_NS, P_NS, R_NS, REL_NS
from ..ooxml.primitives import attach_text_body, inject_picture_box, make_shape_sp
from ..ooxml.typography import measure_text, substitute_cjk_or_latin_font
from ..palettes import (
    apply_color_transforms,
    apply_eva_system_to_theme_xml,
    best_text_on,
    clamp_hex,
    composite_over_hex,
    extract_pptx_dominant_brand_hex,
    generate_eva_pptx_system,
    get_palette,
    hex_to_oklch,
    oklch_to_hex,
    wcag_contrast,
)
from ..privacy.sanitizer import (
    CONTEST_OR_UNIV_EMBLEM_RE,
    CORNER_BRAND_RE,
    CORNER_LOGO_NAME_RE,
    CORNER_PLACEHOLDER_LOGO_RE,
    INSTITUTION_RE,
    _prune_embedded_fonts_in_zmap,
    audit_pptx_privacy,
    sanitize_pptx_zmap,
)
from ..visuals.domain_artists import render_hud_edge_flare_rgba
from ..visuals.visual_compositor import composite_replacement_image
from ..visuals.visual_constraints import verify_visual_assets
from .char_clusters import (
    detect_char_clusters,
    expand_and_merge_cluster_in_slide_xml,
    resolve_cluster_rewrite_plan,
    strip_slot_template_prefix,
)
from .slot_contract import (
    _iter_tree_world,
    _rels_path,
    _resolve_rel,
    _slide_paths_and_size,
    cjk_units,
    extract_slot_contract,
    is_outlined_curve_banner,
    sort_slot_records_visually,
    visual_slot_sort_key,
)

EMU_PER_PT = 12700.0
ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
XML_SPACE_ATTR = "{http://www.w3.org/XML/1998/namespace}space"

# Guaranteed full-Unicode system & CJK reference fonts that do not require connector splitting
CORE_FULL_UNICODE_FONTS: set[str] = {
    "Microsoft YaHei",
    "微软雅黑",
    "微软雅黑 Light",
    "SimHei",
    "黑体",
    "SimSun",
    "宋体",
    "DengXian",
    "等线",
    "Noto Sans SC",
    "Noto Serif SC",
    "Arial",
    "Calibri",
    "Segoe UI",
    "Times New Roman",
}

# High-risk punctuation/connectors frequently missing (.notdef tofu box) in calligraphy/display fonts
SPECIALTY_FONT_CONNECTOR_CHARS: set[str] = {
    "\u2014",
    "\u2013",
    "\u2015",
    "\u2212",
    "\u2022",
    "\u25aa",
    "\u2192",
    "\u2194",
    "\uff5e",
    "\u2236",
    "~",
    "|",
    "/",
    ":",
    "\uff1a",
}

# Standard UI body/Latin fonts known to carry a valid U+0020 space glyph even when not in CORE_FULL_UNICODE_FONTS
_SAFE_SPACE_BODY_FONTS: set[str] = {
    "HarmonyOS Sans SC",
    "HarmonyOS Sans SC Thin",
    "HarmonyOS Sans SC Light",
    "HarmonyOS Sans SC Medium",
    "HarmonyOS Sans SC Semibold",
    "HarmonyOS Sans SC Bold",
    "HarmonyOS Sans SC Black",
    "OPPOSans R",
    "OPPOSans M",
    "OPPOSans B",
    "OPPOSans H",
    "Alibaba PuHuiTi R",
    "Alibaba PuHuiTi M",
    "阿里巴巴普惠体 R",
    "阿里巴巴普惠体 M",
    "阿里巴巴普惠体 B",
    "阿里巴巴普惠体 L",
    "Source Han Sans CN",
    "Source Han Sans CN Light",
    "Source Han Sans CN Medium",
    "Source Han Sans CN Bold",
    "Source Han Sans CN Heavy",
    "Source Han Serif CN",
    "Source Han Serif CN Medium",
    "Source Han Serif CN Bold",
    "Source Han Serif CN Heavy",
    "Roboto",
    "Roboto Light",
    "Roboto Medium",
    "Roboto Bold",
    "Roboto Black",
    "Georgia",
    "Bahnschrift",
    "Bahnschrift SemiBold",
    "Bebas Neue",
    "Consolas",
}

_PURE_SYMBOL_FONTS: set[str] = {
    "Wingdings",
    "Wingdings 2",
    "Wingdings 3",
    "Webdings",
    "Symbol",
}

_SPECIALTY_FONT_INDEX: Optional[dict[str, Path]] = None
_SPECIALTY_CMAP_CACHE: dict[str, Optional[set[int]]] = {}

# Symbol and theme-reference font tokens left untouched
THEME_OR_SYMBOL_FONTS: set[str] = {
    "+mj-ea",
    "+mn-ea",
    "+mj-lt",
    "+mn-lt",
    "Wingdings",
    "Wingdings 2",
    "Wingdings 3",
    "Webdings",
    "Symbol",
    "Arial Unicode MS",
}

FORBIDDEN_BODY_DISPLAY_FONTS: set[str] = {
    "优设标题黑",
    "创客贴金刚体",
    "演示镇魂行楷",
    "演示夏行楷",
    "得意黑",
}

# Alias map converting legacy / PostScript names into GDI-registered families
FONT_ALIAS_MAP: dict[str, str] = {
    "YouSheBiaoTiHei": "优设标题黑",
    "SlideTownsoul": "演示镇魂行楷",
    "Slidexiaxing": "演示夏行楷",
    "CKTKingKong": "创客贴金刚体",
    "TencentSans": "腾讯体 W7",
    "Alibaba PuHuiTi": "阿里巴巴普惠体 R",
    "OPPOSans": "OPPOSans R",
    "思源黑体 CN": "Source Han Sans CN",
    "思源黑体 CN Regular": "Source Han Sans CN",
    "思源黑体 CN Normal": "Source Han Sans CN",
    "思源黑体 CN Medium": "Source Han Sans CN Medium",
    "思源黑体 CN Bold": "Source Han Sans CN Bold",
    "思源黑体 CN Heavy": "Source Han Sans CN Heavy",
    "思源黑体 CN Light": "HarmonyOS Sans SC Light",
    "思源宋体 CN": "Source Han Serif CN",
    "思源宋体 CN Regular": "Source Han Serif CN",
    "思源宋体 CN Medium": "Source Han Serif CN Medium",
    "思源宋体 CN Bold": "Source Han Serif CN Bold",
    "思源宋体 CN Heavy": "Source Han Serif SC Heavy",
}

# Installed Windows / Linux / macOS fonts accepted verbatim without substitution
VERIFIED_WIN_FONTS: set[str] = {
    "优设标题黑",
    "演示镇魂行楷",
    "演示夏行楷",
    "演示新手书",
    "演示流云楷",
    "演示春风楷",
    "演示悠然小楷",
    "演示光芒体",
    "创客贴金刚体",
    "腾讯体 W7",
    "腾讯字体",
    "字体圈欣意冠黑体",
    "字体圈欣意冠黑体2.0",
    "三极行楷简体-粗",
    "云峰飞云体",
    "猫啃网风雅宋",
    "方正姚体",
    "HarmonyOS Sans SC",
    "HarmonyOS Sans SC Thin",
    "HarmonyOS Sans SC Light",
    "HarmonyOS Sans SC Medium",
    "HarmonyOS Sans SC Semibold",
    "HarmonyOS Sans SC Bold",
    "HarmonyOS Sans SC Black",
    "鸿蒙黑体",
    "鸿蒙黑体 Medium",
    "鸿蒙黑体 Bold",
    "鸿蒙黑体 Black",
    "OPPOSans R",
    "OPPOSans M",
    "OPPOSans B",
    "OPPOSans H",
    "Alibaba PuHuiTi R",
    "Alibaba PuHuiTi M",
    "阿里巴巴普惠体 R",
    "阿里巴巴普惠体 M",
    "阿里巴巴普惠体 B",
    "阿里巴巴普惠体 L",
    "梦源黑体 CN W14",
    "梦源黑体 CN W15",
    "梦源黑体 CN W18",
    "梦源黑体 CN W20",
    "梦源黑体 CN W21",
    "梦源黑体 CN W27",
    "梦源宋体 CN W27",
    "Source Han Sans CN",
    "Source Han Sans CN Light",
    "Source Han Sans CN Medium",
    "Source Han Sans CN Bold",
    "Source Han Sans CN Heavy",
    "Source Han Serif CN",
    "Source Han Serif CN Medium",
    "Source Han Serif CN Bold",
    "Source Han Serif CN Heavy",
    "Source Han Serif SC Heavy",
    "Noto Sans SC",
    "Noto Sans SC Light",
    "Noto Sans SC Medium",
    "Noto Sans SC Bold",
    "Noto Sans SC Black",
    "Noto Serif SC",
    "Noto Serif SC Medium",
    "Noto Serif SC SemiBold",
    "Noto Serif SC Bold",
    "Noto Serif SC Black",
    "Microsoft YaHei",
    "微软雅黑",
    "微软雅黑 Light",
    "SimHei",
    "黑体",
    "SimSun",
    "宋体",
    "KaiTi",
    "楷体",
    "FangSong",
    "仿宋",
    "DengXian",
    "等线",
    "Bahnschrift",
    "Bahnschrift SemiBold",
    "Bebas Neue",
    "Roboto",
    "Roboto Light",
    "Roboto Medium",
    "Roboto Bold",
    "Roboto Black",
    "Georgia",
    "Arial",
    "Calibri",
    "Consolas",
    "Times New Roman",
    "PingFang SC",
    "WenQuanYi Micro Hei",
    "Noto Sans CJK SC",
}

FORBIDDEN_PATTERNS: tuple[str, ...] = (
    "点击添加",
    "单击此处",
    "请输入",
    "这里输入",
    "更换文字",
    "添加小标题",
    "添加文本",
    "添加内容",
    "文字是您思想的提炼",
    "请在此处输入",
    "半刻不晚",
    "寻创设计",
    "慧灵办公",
    "像素答辩",
    "广西民族大学",
    "熊猫办公",
    "摄图网",
    "千图网",
    "千库网",
    "包图网",
    "稻壳儿",
    "优品PPT",
    "第一PPT",
    "某某科技",
    "某某大学",
    "某某学院",
    "汇报人：XXX",
    "指导老师：XXX",
    "YOUR LOGO",
    "Lorem ipsum",
    "ipsum dolor",
    "consectetur adipiscing",
    "LOGO HERE",
    "{{title}}",
    "{{body}}",
    "{{badge}}",
)

MASTER_WATERMARK_RE = re.compile(
    r"(熊猫办公|千库网|千图网|包图网|摄图网|稻壳儿|优品PPT|第一PPT|51ppt|tudou|iban|sheji99|半刻不晚|寻创设计|慧灵办公|像素答辩)",
    re.IGNORECASE,
)


def _strip_middle_dots(text: str) -> str:
    return text.replace("\u00b7", " ").replace("\u30fb", " ")


def _map_font_alias(name: Optional[str]) -> str:
    s = str(name or "").strip()
    return FONT_ALIAS_MAP.get(s, s)


def _coerce_font_profile(raw_profile: Optional[dict[str, Any]]) -> dict[str, Any]:
    """Normalize either rich `STYLE_FONT_PROFILES` or shorthand `{title, body, latin}` into unified schema."""
    p = dict(raw_profile or {})
    body_ea = _map_font_alias(p.get("body_ea") or p.get("body") or "HarmonyOS Sans SC")
    body_lat = _map_font_alias(p.get("body_latin") or p.get("latin") or p.get("num") or body_ea)
    body_bold_ea = _map_font_alias(p.get("body_bold_ea") or p.get("heading_ea") or ("HarmonyOS Sans SC Medium" if body_ea == "HarmonyOS Sans SC" else body_ea))
    display_ea = _map_font_alias(p.get("display_ea") or p.get("title") or "优设标题黑")
    display_lat = _map_font_alias(p.get("display_latin") or p.get("title_latin") or display_ea)
    heading_ea = _map_font_alias(p.get("heading_ea") or body_bold_ea)
    heading_lat = _map_font_alias(p.get("heading_latin") or body_lat)
    hero_brush = _map_font_alias(p.get("hero_brush_ea") or "演示镇魂行楷")
    return {
        "display_ea": display_ea,
        "display_latin": display_lat,
        "heading_ea": heading_ea,
        "heading_latin": heading_lat,
        "body_bold_ea": body_bold_ea,
        "body_ea": body_ea,
        "body_latin": body_lat,
        "hero_brush_ea": hero_brush,
        "display_min_pt": float(p.get("display_min_pt", 26.0)),
    }


def _set_typeface(rpr: ET._Element, ea_font: str, latin_font: str) -> None:
    """Set `<a:latin>`, `<a:ea>`, and `<a:cs>` in strict OOXML `<a:rPr>` child order."""
    for tname in ("latin", "ea", "cs"):
        el = rpr.find(f"{{{A_NS}}}{tname}")
        if el is not None:
            rpr.remove(el)
    insert_before = {
        f"{{{A_NS}}}sym",
        f"{{{A_NS}}}hlinkClick",
        f"{{{A_NS}}}hlinkMouseOver",
        f"{{{A_NS}}}rtl",
        f"{{{A_NS}}}extLst",
    }
    pos = len(rpr)
    for i, ch in enumerate(rpr):
        if ch.tag in insert_before:
            pos = i
            break
    for off, (tname, face) in enumerate((("latin", latin_font), ("ea", ea_font), ("cs", latin_font))):
        el = ET.Element(f"{{{A_NS}}}{tname}")
        el.set("typeface", face)
        rpr.insert(pos + off, el)


def _pick_font_for_run(
    pt: float,
    is_bold: bool,
    orig_font: str,
    font_profile: dict[str, Any],
    *,
    text_u: float = 0.0,
    is_sentence: bool = False,
) -> tuple[str, str]:
    """Select size/weight/brush-aware `(ea_font, latin_font)` pair from verified GDI fonts."""
    fp = _coerce_font_profile(font_profile)
    display_floor = float(fp.get("display_min_pt", 28.0))
    if pt < display_floor and (text_u > 10.5 or (is_sentence and pt < 21.0)):
        ea = fp["body_bold_ea"] if is_bold else fp["body_ea"]
        lat = fp["body_latin"]
        if ea in FORBIDDEN_BODY_DISPLAY_FONTS:
            ea = "HarmonyOS Sans SC Medium" if is_bold else "HarmonyOS Sans SC"
        if lat in FORBIDDEN_BODY_DISPLAY_FONTS:
            lat = "HarmonyOS Sans SC"
        return (ea, lat)

    low = (orig_font or "").lower()

    is_brush = any(
        k in orig_font
        for k in ("新手书", "手书", "行楷", "镇魂", "流云", "春风", "夏行", "飞云", "飞龙", "悠然", "狂草", "毛笔")
    )
    if is_brush:
        return (fp["hero_brush_ea"], fp["display_latin"])

    is_heavy = any(k in low for k in ("heavy", "black", "粗", "金刚", "标题", "冠黑", "奥运", "w27"))
    is_medium = any(k in low for k in ("medium", "bold", "semibold", "w7", "w21", "旗黑", "雅宋"))
    if pt >= float(fp["display_min_pt"]) or (pt >= 20.0 and (is_heavy or is_bold)):
        return (fp["display_ea"], fp["display_latin"])
    if is_bold or pt >= 17.5 or is_medium:
        return (fp["heading_ea"] if pt >= 17.5 else fp["body_bold_ea"], fp["heading_latin"] if pt >= 17.5 else fp["body_latin"])
    return (fp["body_ea"], fp["body_latin"])


def _normalize_rpr(
    rpr: ET._Element,
    font_profile: dict[str, Any],
    *,
    sz_override: Optional[float] = None,
    bold_override: Optional[bool] = None,
    spc_override: Optional[int] = None,
    color_override: Optional[str] = None,
    font_ea_override: Optional[str] = None,
    font_latin_override: Optional[str] = None,
    min_pt_floor: Optional[float] = None,
    scale_factor: float = 1.0,
    fallback_pt: float = 14.0,
    text_u: float = 0.0,
    is_sentence: bool = False,
) -> None:
    if sz_override is not None:
        rpr.set("sz", str(int(round(max(6.0, float(sz_override)) * 100))))
    else:
        cur_sz = rpr.get("sz")
        if cur_sz and cur_sz.isdigit() and scale_factor < 0.999:
            orig_pt = int(cur_sz) / 100.0
            scaled_pt = orig_pt * scale_factor
            if min_pt_floor is not None:
                floor_pt = min(orig_pt, float(min_pt_floor))
                scaled_pt = max(floor_pt, scaled_pt)
            rpr.set("sz", str(int(round(scaled_pt * 100))))

    if bold_override is not None:
        rpr.set("b", "1" if bold_override else "0")
    if spc_override is not None:
        rpr.set("spc", str(int(spc_override)))

    if color_override is not None:
        hex_c = str(color_override).strip().lstrip("#").upper()
        if re.fullmatch(r"[0-9A-Fa-f]{6}", hex_c):
            for fill_tag in ("solidFill", "gradFill", "noFill", "pattFill", "blipFill"):
                old = rpr.find(f"{{{A_NS}}}{fill_tag}")
                if old is not None:
                    rpr.remove(old)
            sf = ET.Element(f"{{{A_NS}}}solidFill")
            ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hex_c)
            ins_pos = 1 if rpr.find(f"{{{A_NS}}}ln") is not None else 0
            rpr.insert(ins_pos, sf)

    ea_el = rpr.find(f"{{{A_NS}}}ea")
    lat_el = rpr.find(f"{{{A_NS}}}latin")
    orig_ea = ea_el.get("typeface", "") if ea_el is not None else ""
    orig_lat = lat_el.get("typeface", "") if lat_el is not None else ""
    orig_any = orig_ea or orig_lat
    if orig_any in THEME_OR_SYMBOL_FONTS and not font_ea_override and not font_latin_override:
        return

    cur_sz_str = rpr.get("sz")
    eff_pt = int(cur_sz_str) / 100.0 if cur_sz_str and cur_sz_str.isdigit() else fallback_pt
    if (text_u > 10.5 or (is_sentence and eff_pt < 21.0)) and eff_pt < 19.0:
        rpr.attrib.pop("i", None)
    eff_bold = rpr.get("b") in ("1", "true")
    picked_ea, picked_lat = _pick_font_for_run(
        eff_pt,
        eff_bold,
        orig_any,
        font_profile,
        text_u=text_u,
        is_sentence=is_sentence,
    )

    final_ea = _map_font_alias(font_ea_override) if font_ea_override else picked_ea
    if font_latin_override:
        final_lat = _map_font_alias(font_latin_override)
    elif font_ea_override and font_ea_override in VERIFIED_WIN_FONTS:
        final_lat = final_ea
    else:
        final_lat = picked_lat
    _set_typeface(rpr, final_ea, final_lat)


def _set_paragraph_text_preserve_style(
    p_el: ET._Element,
    text: str,
    *,
    font_profile: dict[str, str],
    sz_override: Optional[float] = None,
    bold_override: Optional[bool] = None,
    spc_override: Optional[int] = None,
    color_override: Optional[str] = None,
    algn_override: Optional[str] = None,
    line_spc_pct: Optional[int] = None,
    min_pt_floor: Optional[float] = None,
    template_rPr: Optional[ET._Element] = None,
    font_ea_override: Optional[str] = None,
    font_latin_override: Optional[str] = None,
    scale_factor: float = 1.0,
) -> None:
    clean_text = _strip_middle_dots(text)
    text_u = cjk_units(clean_text)
    is_sentence = any(ch in clean_text for ch in "。，；：、！？,;")

    # Capture fallback default size & bold from paragraph's defRPr when runs omit sz
    ppr_existing = p_el.find(f"{{{A_NS}}}pPr")
    def_rpr = ppr_existing.find(f"{{{A_NS}}}defRPr") if ppr_existing is not None else None
    def_pt = 14.0
    if def_rpr is not None and def_rpr.get("sz", "").isdigit():
        def_pt = int(def_rpr.get("sz", "1400")) / 100.0

    eff_line_spc_pct = line_spc_pct
    if eff_line_spc_pct is None and text_u >= 15.0 and def_pt <= 18.0 and (sz_override is None or float(sz_override) <= 18.0):
        old_ls = ppr_existing.find(f"{{{A_NS}}}lnSpc") if ppr_existing is not None else None
        spc_pct_el = old_ls.find(f"{{{A_NS}}}spcPct") if old_ls is not None else None
        cur_spc_val = int(spc_pct_el.get("val", "0")) if spc_pct_el is not None and (spc_pct_el.get("val") or "").isdigit() else 0
        if cur_spc_val < 120000:
            eff_line_spc_pct = 128

    if algn_override is not None or eff_line_spc_pct is not None:
        ppr = ppr_existing
        if ppr is None:
            ppr = ET.Element(f"{{{A_NS}}}pPr")
            p_el.insert(0, ppr)
        if algn_override is not None:
            ppr.set("algn", str(algn_override))
        if eff_line_spc_pct is not None:
            old_ls = ppr.find(f"{{{A_NS}}}lnSpc")
            if old_ls is not None:
                ppr.remove(old_ls)
            ls = ET.Element(f"{{{A_NS}}}lnSpc")
            ET.SubElement(ls, f"{{{A_NS}}}spcPct", val=str(int(eff_line_spc_pct) * 1000))
            ppr.insert(0, ls)

    # Capture style from existing first run if template_rPr wasn't given
    run_rpr = None
    first_r = p_el.find(f"{{{A_NS}}}r")
    if first_r is not None and first_r.find(f"{{{A_NS}}}rPr") is not None:
        run_rpr = copy.deepcopy(first_r.find(f"{{{A_NS}}}rPr"))
    elif template_rPr is not None:
        run_rpr = copy.deepcopy(template_rPr)
    elif def_rpr is not None:
        run_rpr = copy.deepcopy(def_rpr)
        run_rpr.tag = f"{{{A_NS}}}rPr"
    else:
        run_rpr = ET.Element(f"{{{A_NS}}}rPr", lang="zh-CN", dirty="0")

    _normalize_rpr(
        run_rpr,
        font_profile,
        sz_override=sz_override,
        bold_override=bold_override,
        spc_override=spc_override,
        color_override=color_override,
        font_ea_override=font_ea_override,
        font_latin_override=font_latin_override,
        min_pt_floor=min_pt_floor,
        scale_factor=scale_factor,
        fallback_pt=def_pt,
        text_u=text_u,
        is_sentence=is_sentence,
    )

    # Normalize <a:defRPr> so paragraph-level fallback fonts also stay verified
    if def_rpr is not None:
        _normalize_rpr(
            def_rpr,
            font_profile,
            font_ea_override=font_ea_override,
            font_latin_override=font_latin_override,
            fallback_pt=def_pt,
            text_u=text_u,
            is_sentence=is_sentence,
        )

    # Detect split number + smaller unit run (e.g. 32pt "200" + 14pt "%") before removing old runs
    split_tail_rpr = None
    old_runs = p_el.findall(f"{{{A_NS}}}r")
    if sz_override is None and len(old_runs) >= 2:
        r0_t = "".join(t.text or "" for t in old_runs[0].findall(f"{{{A_NS}}}t")).strip()
        rn_rpr_el = old_runs[-1].find(f"{{{A_NS}}}rPr")
        r0_rpr_el = old_runs[0].find(f"{{{A_NS}}}rPr")
        if (
            r0_t
            and re.match(r"^[+-<>≤≥≈]?\s*\d", r0_t)
            and r0_rpr_el is not None
            and rn_rpr_el is not None
            and (r0_rpr_el.get("sz") or "").isdigit()
            and (rn_rpr_el.get("sz") or "").isdigit()
        ):
            sz0 = int(r0_rpr_el.get("sz", "0"))
            szn = int(rn_rpr_el.get("sz", "0"))
            if sz0 > 0 and szn <= int(sz0 * 0.80):
                split_tail_rpr = copy.deepcopy(rn_rpr_el)
                _normalize_rpr(
                    split_tail_rpr,
                    font_profile,
                    bold_override=bold_override,
                    spc_override=spc_override,
                    color_override=color_override,
                    font_ea_override=font_ea_override,
                    font_latin_override=font_latin_override,
                    min_pt_floor=min(min_pt_floor, szn / 100.0),
                    scale_factor=scale_factor,
                    fallback_pt=szn / 100.0,
                    text_u=1.0,
                    is_sentence=False,
                )

    # Remove old runs, breaks, fields while retaining <a:pPr> & <a:endParaRPr>
    end_para = p_el.find(f"{{{A_NS}}}endParaRPr")
    for ch in list(p_el):
        if ch.tag.split("}")[-1] in ("r", "br", "fld"):
            p_el.remove(ch)

    if end_para is not None:
        _normalize_rpr(
            end_para,
            font_profile,
            sz_override=sz_override,
            bold_override=bold_override,
            color_override=color_override,
            font_ea_override=font_ea_override,
            font_latin_override=font_latin_override,
            min_pt_floor=min_pt_floor,
            scale_factor=scale_factor,
            fallback_pt=def_pt,
            text_u=text_u,
            is_sentence=is_sentence,
        )

    lines = clean_text.split("\n")
    insert_idx = 1 if p_el.find(f"{{{A_NS}}}pPr") is not None else 0
    for li, line_str in enumerate(lines):
        if li > 0:
            br = ET.Element(f"{{{A_NS}}}br")
            br.append(copy.deepcopy(run_rpr))
            p_el.insert(insert_idx, br)
            insert_idx += 1
        m_num_unit = (
            re.match(r"^([+-<>≤≥≈]?\s*\d[\d.,]*)\s*([^\d\s].{0,5})$", line_str.strip())
            if (split_tail_rpr is not None and len(lines) == 1)
            else None
        )
        if m_num_unit:
            for part_txt, part_rpr in ((m_num_unit.group(1), run_rpr), (m_num_unit.group(2), split_tail_rpr)):
                r_el = ET.Element(f"{{{A_NS}}}r")
                r_el.append(copy.deepcopy(part_rpr))
                t_el = ET.SubElement(r_el, f"{{{A_NS}}}t")
                t_el.text = part_txt
                p_el.insert(insert_idx, r_el)
                insert_idx += 1
        else:
            for seg_txt, seg_rpr in _split_line_runs_for_specialty_font(line_str, run_rpr, font_profile):
                r_el = ET.Element(f"{{{A_NS}}}r")
                r_el.append(copy.deepcopy(seg_rpr))
                t_el = ET.SubElement(r_el, f"{{{A_NS}}}t")
                if seg_txt and (seg_txt[0].isspace() or seg_txt[-1].isspace()):
                    t_el.set(XML_SPACE_ATTR, "preserve")
                t_el.text = seg_txt
                p_el.insert(insert_idx, r_el)
                insert_idx += 1


def _ensure_specialty_font_index() -> dict[str, Path]:
    """Lazily index local/cached specialty font files for fast `fontTools` cmap verification."""
    global _SPECIALTY_FONT_INDEX
    if _SPECIALTY_FONT_INDEX is not None:
        return _SPECIALTY_FONT_INDEX
    idx: dict[str, Path] = {}
    try:
        from fontTools.ttLib import TTFont  # type: ignore[import-untyped]
    except Exception:
        _SPECIALTY_FONT_INDEX = idx
        return idx

    cand_dirs: list[tuple[Path, bool]] = []
    cwd_cache = Path.cwd() / ".cache" / "openppt" / "fonts"
    if cwd_cache.is_dir():
        cand_dirs.append((cwd_cache, True))
    pkg_cache = Path(__file__).resolve().parents[3] / ".cache" / "openppt" / "fonts"
    if pkg_cache.is_dir() and pkg_cache != cwd_cache:
        cand_dirs.append((pkg_cache, True))
    if os.name == "nt":
        local_app = os.environ.get("LOCALAPPDATA")
        if local_app:
            u_fonts = Path(local_app) / "Microsoft" / "Windows" / "Fonts"
            if u_fonts.is_dir():
                cand_dirs.append((u_fonts, True))
        win_fonts = Path(os.environ.get("WINDIR") or r"C:\Windows") / "Fonts"
        if win_fonts.is_dir():
            cand_dirs.append((win_fonts, False))
    else:
        for nix_d in (Path.home() / ".local" / "share" / "fonts", Path("/usr/local/share/fonts"), Path("/usr/share/fonts")):
            if nix_d.is_dir():
                cand_dirs.append((nix_d, False))

    priority_stems = (
        "sourcehan",
        "noto",
        "slide",
        "youshe",
        "ckt",
        "kingkong",
        "harmony",
        "oppo",
        "alibaba",
        "xingkai",
        "simkai",
        "fangsong",
        "supplied",
        "yanshi",
        "fontquan",
    )
    for folder, scan_all in cand_dirs:
        try:
            entries = list(folder.iterdir())
        except OSError:
            continue
        for p in entries:
            if not p.is_file() or p.suffix.lower() not in (".ttf", ".otf"):
                continue
            low_stem = p.stem.lower()
            if not scan_all and not any(tok in low_stem for tok in priority_stems):
                continue
            try:
                tt = TTFont(str(p), lazy=True)
                if "name" in tt:
                    for rec in tt["name"].names:
                        if rec.nameID in (1, 4, 6, 16):
                            nm = rec.toUnicode().strip()
                            if nm:
                                idx.setdefault(nm.casefold(), p)
                tt.close()
            except Exception:
                continue
    _SPECIALTY_FONT_INDEX = idx
    return idx


def _get_specialty_font_cmap(font_name: str) -> Optional[set[int]]:
    """Return cached Unicode codepoint set for `font_name` if its TTF/OTF file is discoverable locally."""
    clean = _map_font_alias(font_name).strip()
    if not clean:
        return None
    key = clean.casefold()
    if key in _SPECIALTY_CMAP_CACHE:
        return _SPECIALTY_CMAP_CACHE[key]
    idx = _ensure_specialty_font_index()
    p = idx.get(key)
    if p is None:
        for raw_alias, mapped_val in FONT_ALIAS_MAP.items():
            if mapped_val.casefold() == key and raw_alias.casefold() in idx:
                p = idx[raw_alias.casefold()]
                break
    if p is None:
        _SPECIALTY_CMAP_CACHE[key] = None
        return None
    try:
        from fontTools.ttLib import TTFont  # type: ignore[import-untyped]

        tt = TTFont(str(p), lazy=True)
        raw_cmap = tt.getBestCmap() or {}
        pts = set(raw_cmap.keys())
        tt.close()
        _SPECIALTY_CMAP_CACHE[key] = pts
        return pts
    except Exception:
        _SPECIALTY_CMAP_CACHE[key] = None
        return None


def _pick_safe_connector_fallback_font(
    eff_ea: str,
    eff_lat: str,
    fp: dict[str, Any],
    fallback_chars: set[str],
) -> tuple[str, str]:
    """Choose a guaranteed full-glyph fallback typeface pair matching serif vs sans weight."""
    is_serif = (
        any(tok in eff_ea.lower() for tok in ("serif", "宋", "姚"))
        or any(tok in eff_lat.lower() for tok in ("serif", "georgia", "times"))
    )
    if is_serif:
        return ("Noto Serif SC", "Noto Serif SC")
    cand = _map_font_alias(fp.get("body_bold_ea") or "Microsoft YaHei")
    unsafe_tokens = ("演示", "优设", "金刚", "手书", "行楷", "飞云", "Source Han Serif SC")
    if (
        not cand
        or cand not in VERIFIED_WIN_FONTS
        or cand in FORBIDDEN_BODY_DISPLAY_FONTS
        or any(tok in cand for tok in unsafe_tokens)
    ):
        cand = "Microsoft YaHei"
    else:
        cand_cmap = _get_specialty_font_cmap(cand)
        if cand_cmap is not None and any(ord(ch) not in cand_cmap for ch in fallback_chars):
            cand = "Microsoft YaHei"
    return (cand, cand)


def _split_line_runs_for_specialty_font(
    line_str: str,
    base_rpr: ET._Element,
    font_profile: dict[str, Any],
) -> list[tuple[str, ET._Element]]:
    """Split high-risk missing-glyph connectors/spaces out of specialty display/calligraphy runs."""
    if not line_str:
        return [(line_str, base_rpr)]
    ea_el = base_rpr.find(f"{{{A_NS}}}ea")
    lat_el = base_rpr.find(f"{{{A_NS}}}latin")
    raw_ea = (ea_el.get("typeface") or "").strip() if ea_el is not None else ""
    raw_lat = (lat_el.get("typeface") or "").strip() if lat_el is not None else ""
    if raw_ea in _PURE_SYMBOL_FONTS or raw_lat in _PURE_SYMBOL_FONTS:
        return [(line_str, base_rpr)]

    fp = _coerce_font_profile(font_profile)
    theme_map = {
        "+mj-ea": fp["display_ea"],
        "+mn-ea": fp["body_ea"],
        "+mj-lt": fp["display_latin"],
        "+mn-lt": fp["body_latin"],
    }
    eff_ea = _map_font_alias(theme_map.get(raw_ea, raw_ea) or fp["body_ea"])
    eff_lat = _map_font_alias(theme_map.get(raw_lat, raw_lat) or eff_ea)
    ea_is_spec = eff_ea not in CORE_FULL_UNICODE_FONTS
    lat_is_spec = eff_lat not in CORE_FULL_UNICODE_FONTS
    if not ea_is_spec and not lat_is_spec:
        return [(line_str, base_rpr)]

    ea_cmap = _get_specialty_font_cmap(eff_ea) if ea_is_spec else None
    lat_cmap = _get_specialty_font_cmap(eff_lat) if lat_is_spec else None
    space_is_risky = lat_is_spec and eff_lat not in _SAFE_SPACE_BODY_FONTS

    flags: list[bool] = []
    fb_chars: set[str] = set()
    for ch in line_str:
        cp = ord(ch)
        need_fb = False
        if ch in SPECIALTY_FONT_CONNECTOR_CHARS:
            need_fb = True
        elif ch in (" ", "\u00a0", "\u3000") and space_is_risky:
            need_fb = True
        elif cp < 0x0250 and lat_cmap is not None and cp not in lat_cmap:
            need_fb = True
        elif cp >= 0x0250 and ea_cmap is not None and cp not in ea_cmap:
            need_fb = True
        flags.append(need_fb)
        if need_fb:
            fb_chars.add(ch)

    if not fb_chars:
        return [(line_str, base_rpr)]

    fb_ea, fb_lat = _pick_safe_connector_fallback_font(eff_ea, eff_lat, fp, fb_chars)
    fb_rpr = copy.deepcopy(base_rpr)
    _set_typeface(fb_rpr, fb_ea, fb_lat)

    segments: list[tuple[str, ET._Element]] = []
    cur_start = 0
    cur_flag = flags[0]
    for idx in range(1, len(line_str)):
        if flags[idx] != cur_flag:
            segments.append((line_str[cur_start:idx], fb_rpr if cur_flag else base_rpr))
            cur_start = idx
            cur_flag = flags[idx]
    segments.append((line_str[cur_start:], fb_rpr if cur_flag else base_rpr))
    return segments


def _shift_shape_world_pt(
    sp: ET._Element,
    *,
    dx: float = 0.0,
    dy: float = 0.0,
    dw: float = 0.0,
    dh: float = 0.0,
) -> None:
    """Shift/resize `<p:sp>` or `<p:graphicFrame>` in slide-world points, accounting for `<p:grpSp>` scaling."""
    xf = sp.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
    if xf is None:
        xf = sp.find(f"{{{P_NS}}}xfrm")
    if xf is None:
        xf = sp.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
    if xf is None:
        return
    sx, sy = 1.0, 1.0
    cur = sp.getparent()
    while cur is not None:
        if cur.tag.split("}")[-1] == "grpSp":
            gxf = cur.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
            if gxf is not None:
                ext = gxf.find(f"{{{A_NS}}}ext")
                cext = gxf.find(f"{{{A_NS}}}chExt")
                if ext is not None and cext is not None:
                    gw, gh = float(ext.get("cx", "0") or 0), float(ext.get("cy", "0") or 0)
                    cw, ch = float(cext.get("cx", "0") or 0), float(cext.get("cy", "0") or 0)
                    if gw > 0 and cw > 0:
                        sx *= cw / gw
                    if gh > 0 and ch > 0:
                        sy *= ch / gh
        cur = cur.getparent()
    off = xf.find(f"{{{A_NS}}}off")
    ext = xf.find(f"{{{A_NS}}}ext")
    if off is not None:
        off.set("x", str(int(round(int(off.get("x", "0")) + dx * EMU_PER_PT * sx))))
        off.set("y", str(int(round(int(off.get("y", "0")) + dy * EMU_PER_PT * sy))))
    if ext is not None and (dw or dh):
        ext.set("cx", str(max(int(EMU_PER_PT), int(round(int(ext.get("cx", "0")) + dw * EMU_PER_PT * sx)))))
        ext.set("cy", str(max(int(EMU_PER_PT), int(round(int(ext.get("cy", "0")) + dh * EMU_PER_PT * sy)))))


def _nudge_shape_box(sp: ET._Element, *, dx: float = 0.0, dy: float = 0.0, dw: float = 0.0, dh: float = 0.0) -> None:
    _shift_shape_world_pt(sp, dx=dx, dy=dy, dw=dw, dh=dh)


def _convert_outlined_curve_banner_to_textbox(
    sp_el: ET._Element,
    box: tuple[float, float, float, float],
    slide_is_dark: bool,
    primary_hex: str,
) -> None:
    """Convert an Illustrator/PPT outlined-curve text `<p:sp>` (`<a:custGeom>`) into a clean native editable text box."""
    sp_pr = sp_el.find(f"{{{P_NS}}}spPr")
    if sp_pr is not None:
        cg = sp_pr.find(f"{{{A_NS}}}custGeom")
        if cg is not None:
            pg = ET.Element(f"{{{A_NS}}}prstGeom", prst="rect")
            ET.SubElement(pg, f"{{{A_NS}}}avLst")
            sp_pr.replace(cg, pg)
        for f_tag in ("solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
            old_f = sp_pr.find(f"{{{A_NS}}}{f_tag}")
            if old_f is not None:
                sp_pr.remove(old_f)
        if sp_pr.find(f"{{{A_NS}}}noFill") is None:
            ln_el = sp_pr.find(f"{{{A_NS}}}ln")
            if ln_el is not None:
                sp_pr.insert(list(sp_pr).index(ln_el), ET.Element(f"{{{A_NS}}}noFill"))
            else:
                sp_pr.append(ET.Element(f"{{{A_NS}}}noFill"))
    tx_body = sp_el.find(f"{{{P_NS}}}txBody")
    if tx_body is None:
        tx_body = ET.SubElement(sp_el, f"{{{P_NS}}}txBody")
    for ch_tb in list(tx_body):
        tx_body.remove(ch_tb)
    ET.SubElement(
        tx_body,
        f"{{{A_NS}}}bodyPr",
        wrap="none",
        anchor="ctr",
        lIns="0",
        rIns="0",
        tIns="0",
        bIns="0",
    )
    ET.SubElement(tx_body, f"{{{A_NS}}}lstStyle")
    p_el = ET.SubElement(tx_body, f"{{{A_NS}}}p")
    ET.SubElement(p_el, f"{{{A_NS}}}pPr", algn="ctr")
    r_el = ET.SubElement(p_el, f"{{{A_NS}}}r")
    est_pt = round(min(20.0, max(13.0, box[3] * 0.56)), 1)
    rpr_el = ET.SubElement(
        r_el,
        f"{{{A_NS}}}rPr",
        lang="zh-CN",
        sz=str(int(round(est_pt * 100))),
        b="1",
        spc="120",
    )
    sf_el = ET.SubElement(rpr_el, f"{{{A_NS}}}solidFill")
    ET.SubElement(
        sf_el,
        f"{{{A_NS}}}srgbClr",
        val="E2F1FF" if slide_is_dark else primary_hex.lstrip("#").upper(),
    )
    t_el = ET.SubElement(r_el, f"{{{A_NS}}}t")
    t_el.text = "副标题"


def _clean_template_prefix(val: Any) -> Any:
    return strip_slot_template_prefix(val)


def apply_slot_spec(
    sp: ET._Element,
    spec: Any,
    font_profile: dict[str, str],
    *,
    default_min_body_pt: float = 9.5,
    box_pt: Optional[tuple[float, float, float, float]] = None,
) -> bool:
    """Apply a rewrite spec (`str`, `list[str]`, `dict[int, str]`, or rich style dict) to `<p:sp>`.

    Returns True if shape was updated/removed.
    """
    txBody = sp.find(f"{{{P_NS}}}txBody")
    if txBody is None:
        return False

    spec = _clean_template_prefix(spec)
    opts: dict[str, Any] = {}
    if isinstance(spec, dict):
        opts = spec
        t_val = spec.get("t", None)
    else:
        t_val = spec

    if opts.get("hide"):
        parent = sp.getparent()
        if parent is not None:
            parent.remove(sp)
        return True

    dx = float(opts.get("dx", 0.0))
    dy = float(opts.get("dy", 0.0))
    dw = float(opts.get("dw", 0.0))
    dh = float(opts.get("dh", 0.0))
    if any((dx, dy, dw, dh)):
        _nudge_shape_box(sp, dx=dx, dy=dy, dw=dw, dh=dh)

    bodyPr = txBody.find(f"{{{A_NS}}}bodyPr")
    if bodyPr is not None:
        if "wrap" in opts:
            bodyPr.set("wrap", "square" if opts["wrap"] else "none")
        if "margin_lr" in opts:
            m_emu = str(int(round(float(opts["margin_lr"]) * EMU_PER_PT)))
            bodyPr.set("lIns", m_emu)
            bodyPr.set("rIns", m_emu)
        if "anchor" in opts:
            bodyPr.set("anchor", str(opts["anchor"]))
        nf = bodyPr.find(f"{{{A_NS}}}normAutofit")
        if nf is not None and opts.get("clear_autofit", True):
            bodyPr.remove(nf)

    if t_val is None:
        return True

    all_ps = txBody.findall(f"{{{A_NS}}}p")
    if not all_ps:
        return False

    non_empty_ps = [p for p in all_ps if "".join(t.text or "" for t in p.findall(f".//{{{A_NS}}}t")).strip()]
    target_ps = non_empty_ps if non_empty_ps else [all_ps[0]]
    orig_full = "\n".join(
        "".join(t.text or "" for t in p.findall(f".//{{{A_NS}}}t")).strip()
        for p in target_ps
    )
    orig_u = cjk_units(orig_full)

    # If caller passed a multi-item list into a shallow 1-line header/banner box, join onto 1 auto-fitted line
    if (
        box_pt is not None
        and len(target_ps) == 1
        and "\n" not in orig_full
        and box_pt[3] <= (
            max(
                [int(r.get("sz", "0")) / 100.0 for p in target_ps for r in p.findall(f".//{{{A_NS}}}rPr") if (r.get("sz") or "").isdigit() and int(r.get("sz", "0")) > 0]
                or [14.0]
            )
            * 2.25
        )
        and isinstance(t_val, list)
        and len(t_val) >= 2
    ):
        t_val = "  ".join(str(x).strip() for x in t_val if str(x).strip())

    # Proportional gentle auto-fit guard + physical single-line pill/badge orphan-wrap prevention
    orig_sz_vals = [
        int(rpr.get("sz", "0")) / 100.0
        for p in target_ps
        for rpr in p.findall(f".//{{{A_NS}}}rPr")
        if (rpr.get("sz") or "").isdigit() and int(rpr.get("sz", "0")) > 0
    ]
    def_sz_vals = [
        int(dr.get("sz", "0")) / 100.0
        for p in target_ps
        for dr in p.findall(f".//{{{A_NS}}}defRPr")
        if (dr.get("sz") or "").isdigit() and int(dr.get("sz", "0")) > 0
    ]
    orig_max_pt = max(orig_sz_vals) if orig_sz_vals else (max(def_sz_vals) if def_sz_vals else 14.0)

    tmpl_rPr = None
    for p in target_ps:
        r0 = p.find(f"{{{A_NS}}}r")
        if r0 is not None and r0.find(f"{{{A_NS}}}rPr") is not None:
            tmpl_rPr = copy.deepcopy(r0.find(f"{{{A_NS}}}rPr"))
            break

    auto_scale = 1.0
    eff_sz_override = opts.get("sz")
    eff_spc_override = opts.get("spc")
    eff_algn_override = opts.get("algn")
    eff_min_pt_floor = float(opts.get("min_pt", default_min_body_pt))

    c_nv_sp = sp.find(f"{{{P_NS}}}cNvSpPr")
    is_txbox = bool(c_nv_sp is not None and c_nv_sp.get("txBox") in ("1", "true"))
    sp_pr_node = sp.find(f"{{{P_NS}}}spPr")
    has_box_border = bool(
        sp_pr_node is not None
        and sp_pr_node.find(f"{{{A_NS}}}ln") is not None
        and sp_pr_node.find(f"{{{A_NS}}}ln/{{{A_NS}}}noFill") is None
    )
    is_floating_transparent_box = bool(
        is_txbox
        or (
            sp_pr_node is not None
            and sp_pr_node.find(f"{{{A_NS}}}noFill") is not None
            and not has_box_border
        )
    )
    orig_algns = [
        p.find(f"{{{A_NS}}}pPr").get("algn")
        for p in target_ps
        if p.find(f"{{{A_NS}}}pPr") is not None and p.find(f"{{{A_NS}}}pPr").get("algn")
    ]
    primary_algn = orig_algns[0] if orig_algns else None

    new_full_str = (
        "\n".join(str(x) for x in t_val)
        if isinstance(t_val, list)
        else ("\n".join(str(v) for v in t_val.values()) if isinstance(t_val, dict) else str(t_val))
    )
    new_u_all = cjk_units(new_full_str)

    # Convert distributed-aligned banners ('dist') to clean center-aligned ('ctr') when replacement copy is shorter,
    # and auto-center full-width horizontal banner boxes whose donor copy only appeared centered by filling the box.
    if eff_algn_override is None and len(target_ps) == 1 and "\n" not in new_full_str:
        if primary_algn == "dist" and orig_u >= 5.0 and new_u_all < 0.84 * orig_u:
            eff_algn_override = "ctr"
            if eff_spc_override is None and orig_max_pt >= 18.0:
                eff_spc_override = 160
        elif (
            primary_algn in (None, "l")
            and box_pt is not None
            and box_pt[2] >= 360.0
            and box_pt[3] <= 64.0
            and (box_pt[1] >= 420.0 or box_pt[1] <= 115.0)
            and abs((box_pt[0] + box_pt[2] * 0.5) - 480.0) <= 48.0
            and orig_u >= 11.0
            and (new_u_all * orig_max_pt * 1.15) < box_pt[2] * 0.72
        ):
            eff_algn_override = "ctr"

    if eff_sz_override is None:
        new_full = new_full_str
        new_u = new_u_all
        if orig_u >= 1.8 and new_u > 1.12 * orig_u:
            min_scale_floor = 0.44 if orig_max_pt >= 28.0 else 0.76
            auto_scale = max(min_scale_floor, min(1.0, (1.08 * orig_u / new_u) ** 0.75))
        if orig_max_pt >= 28.0 and box_pt is not None and new_u > 8.5:
            # Guard giant display/closing hero boxes (>=28pt) from overflowing across the slide when fed long copy
            cap_scale = (box_pt[2] * 1.45) / max(1.0, new_u * orig_max_pt * 1.10)
            auto_scale = min(auto_scale, max(0.42, cap_scale))

        is_horz_text = bodyPr is None or (bodyPr.get("vert") or "horz") in ("horz", "")
        is_short_badge_label = (
            box_pt is not None
            and is_horz_text
            and len(target_ps) == 1
            and isinstance(t_val, str)
            and "\n" not in t_val
            and 2.0 <= new_u <= 5.5
            and 28.0 <= box_pt[2] <= 145.0
            and box_pt[3] >= 18.0
        )
        is_single_line_shape = (
            box_pt is not None
            and len(target_ps) == 1
            and "\n" not in orig_full
            and isinstance(t_val, str)
            and "\n" not in t_val
            and box_pt[3] <= orig_max_pt * 2.25
        )
        eff_algn_cur = eff_algn_override or primary_algn
        if is_short_badge_label and box_pt is not None:
            # Symmetrically widen narrow floating borderless centered badge textboxes (e.g. 57pt inside a 124pt circle)
            # before shrinking font size so 4-char labels stay crisp (15-18pt) instead of tiny 11pt.
            if is_floating_transparent_box and eff_algn_cur == "ctr" and "dw" not in opts:
                max_badge_w = min(104.0, box_pt[2] + 38.0)
                par_el = sp.getparent()
                if par_el is not None and par_el.tag.split("}")[-1] == "grpSp":
                    gxf = par_el.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm/{{{A_NS}}}ext")
                    if gxf is not None and (gxf.get("cx") or "").isdigit():
                        grp_w_pt = int(gxf.get("cx", "0")) / EMU_PER_PT
                        if grp_w_pt >= 64.0:
                            max_badge_w = min(108.0, grp_w_pt * 0.78)
                desired_w = new_u * orig_max_pt * 1.14 + 8.0
                if desired_w > box_pt[2] + 2.0 and max_badge_w > box_pt[2] + 4.0:
                    grow_w = round(min(max_badge_w - box_pt[2], desired_w - box_pt[2]), 1)
                    _nudge_shape_box(sp, dx=-grow_w * 0.5, dw=grow_w)
                    box_pt = (box_pt[0] - grow_w * 0.5, box_pt[1], box_pt[2] + grow_w, box_pt[3])

            if bodyPr is not None and "margin_lr" not in opts:
                raw_l = bodyPr.get("lIns")
                cur_l_emu = int(raw_l) if (raw_l is not None and raw_l.lstrip("-").isdigit()) else 91440
                if cur_l_emu > 38100:
                    bodyPr.set("lIns", "38100")
                raw_r = bodyPr.get("rIns")
                cur_r_emu = int(raw_r) if (raw_r is not None and raw_r.lstrip("-").isdigit()) else 91440
                if cur_r_emu > 38100:
                    bodyPr.set("rIns", "38100")
            usable_w = max(16.0, box_pt[2] - 8.0)
            badge_cap_pt = max(9.0, math.floor((usable_w / max(1.0, new_u * 1.10)) * 2.0) / 2.0)
            eff_min_pt_floor = min(eff_min_pt_floor, 9.0)
            eff_orig_badge_pt = max(orig_sz_vals) if orig_sz_vals else (max(def_sz_vals) if def_sz_vals else 18.0)
            if badge_cap_pt < eff_orig_badge_pt:
                if len(set(orig_sz_vals)) <= 1:
                    eff_sz_override = min(badge_cap_pt, orig_max_pt * auto_scale) if orig_sz_vals else badge_cap_pt
                    eff_sz_override = max(9.0, math.floor(float(eff_sz_override) * 2.0) / 2.0)
                else:
                    auto_scale = min(auto_scale, badge_cap_pt / eff_orig_badge_pt)
                if (
                    eff_spc_override is None
                    and tmpl_rPr is not None
                    and (tmpl_rPr.get("spc") or "0").lstrip("-").isdigit()
                    and int(tmpl_rPr.get("spc", "0")) > 0
                ):
                    eff_spc_override = 0
        elif is_single_line_shape and box_pt is not None and new_u > 0.4:
            l_ins_pt = int(bodyPr.get("lIns", "91440")) / EMU_PER_PT if (bodyPr is not None and (bodyPr.get("lIns") or "91440").lstrip("-").isdigit()) else 7.2
            r_ins_pt = int(bodyPr.get("rIns", "91440")) / EMU_PER_PT if (bodyPr is not None and (bodyPr.get("rIns") or "91440").lstrip("-").isdigit()) else 7.2
            avail_w = max(12.0, box_pt[2] - l_ins_pt - r_ins_pt - 3.0)
            spc_pt_est = (float(eff_spc_override) / 100.0) if isinstance(eff_spc_override, (int, float)) else 0.0
            need_w = new_u * orig_max_pt * 1.14 + max(0.0, new_u - 1.0) * spc_pt_est
            if need_w > avail_w and bodyPr is not None and "margin_lr" not in opts and (l_ins_pt + r_ins_pt) > 4.0:
                tight_ins = 1.5
                bodyPr.set("lIns", str(int(round(tight_ins * EMU_PER_PT))))
                bodyPr.set("rIns", str(int(round(tight_ins * EMU_PER_PT))))
                avail_w = max(12.0, box_pt[2] - tight_ins * 2.0 - 3.0)
            if need_w > avail_w and is_floating_transparent_box and eff_algn_cur == "ctr" and "dw" not in opts:
                grow_sl = round(min(28.0, need_w - avail_w + 6.0), 1)
                _nudge_shape_box(sp, dx=-grow_sl * 0.5, dw=grow_sl)
                box_pt = (box_pt[0] - grow_sl * 0.5, box_pt[1], box_pt[2] + grow_sl, box_pt[3])
                avail_w += grow_sl
            if need_w > avail_w:
                auto_scale = min(auto_scale, max(0.58, avail_w / need_w))
            if bodyPr is not None and "wrap" not in opts and box_pt[3] <= orig_max_pt * 2.05:
                # CRITICAL: On PowerPoint txBox="1" or centered/distributed/right paragraphs, wrap="none"
                # collapses layout width to intrinsic glyph width and destroys centering! Keep wrap="square".
                if is_txbox or eff_algn_cur in ("ctr", "r", "dist", "just"):
                    bodyPr.set("wrap", "square")
                else:
                    bodyPr.set("wrap", "none")

    kwargs: dict[str, Any] = dict(
        font_profile=font_profile,
        sz_override=eff_sz_override,
        bold_override=opts.get("b"),
        spc_override=eff_spc_override,
        color_override=opts.get("col"),
        algn_override=eff_algn_override,
        line_spc_pct=opts.get("line_pct"),
        min_pt_floor=eff_min_pt_floor,
        template_rPr=tmpl_rPr,
        font_ea_override=opts.get("font_ea"),
        font_latin_override=opts.get("font_latin"),
        scale_factor=auto_scale,
    )

    if isinstance(t_val, str):
        if t_val == "":
            for p in all_ps:
                _set_paragraph_text_preserve_style(p, "", **kwargs)
            return True
        _set_paragraph_text_preserve_style(target_ps[0], t_val, **kwargs)
        for extra in all_ps:
            if extra is not target_ps[0]:
                txBody.remove(extra)
    elif isinstance(t_val, list):
        for i, txt in enumerate(t_val):
            if i < len(target_ps):
                _set_paragraph_text_preserve_style(target_ps[i], str(txt), **kwargs)
            else:
                new_p = copy.deepcopy(target_ps[-1])
                txBody.append(new_p)
                target_ps.append(new_p)
                _set_paragraph_text_preserve_style(new_p, str(txt), **kwargs)
        keep_set = set(target_ps[: len(t_val)])
        for p in list(txBody.findall(f"{{{A_NS}}}p")):
            if p not in keep_set and len(txBody.findall(f"{{{A_NS}}}p")) > max(1, len(t_val)):
                if opts.get("keep_empty_spacers"):
                    txt_p = "".join(t.text or "" for t in p.findall(f".//{{{A_NS}}}t")).strip()
                    if not txt_p:
                        continue
                txBody.remove(p)
    elif isinstance(t_val, dict):
        for k_idx, txt in t_val.items():
            idx = int(k_idx)
            if 0 <= idx < len(all_ps):
                _set_paragraph_text_preserve_style(all_ps[idx], str(txt), **kwargs)
    return True


def update_table_in_place(
    tbl_frame: ET._Element,
    tbl_spec: Any,
    font_profile: dict[str, str],
    *,
    default_min_body_pt: float = 9.0,
    header_bg_hex: Optional[str] = None,
) -> bool:
    """Update `<a:tbl>` cells in place while trimming surplus columns, unbinding merged data cells, and preserving total width."""
    tbl = tbl_frame.find(f".//{{{A_NS}}}tbl")
    if tbl is None:
        return False
    rows = tbl.findall(f"{{{A_NS}}}tr")
    tbl_grid = tbl.find(f"./{{{A_NS}}}tblGrid")
    grid_cols = tbl.findall(f"./{{{A_NS}}}tblGrid/{{{A_NS}}}gridCol")
    orig_row_cnt = len(rows)
    orig_tr_sum_emu = sum(max(127000, int(r.get("h", "300000") or 300000)) for r in rows)

    cell_map: dict[tuple[int, int], Any] = {}
    trim_rows: Optional[int] = None
    trim_cols: Optional[int] = None
    default_col_override: Optional[str] = None
    default_sz_override: Optional[float] = None
    list_max_cols = 0
    tc_flag: Any = True

    if isinstance(tbl_spec, dict):
        raw_cells = tbl_spec.get("cells", tbl_spec)
        if "trim_rows" in tbl_spec:
            tr_val = tbl_spec["trim_rows"]
            if tr_val is True and isinstance(raw_cells, list):
                trim_rows = len(raw_cells)
            elif isinstance(tr_val, int) and not isinstance(tr_val, bool):
                trim_rows = tr_val
        tc_flag = tbl_spec.get("trim_cols", True)
        default_col_override = tbl_spec.get("col")
        default_sz_override = tbl_spec.get("sz")
        if isinstance(raw_cells, list):
            list_max_cols = max((len(r) for r in raw_cells if isinstance(r, list)), default=0)
            for ri, row_vals in enumerate(raw_cells):
                if isinstance(row_vals, list):
                    for ci, val in enumerate(row_vals):
                        if val is not None:
                            cell_map[(ri, ci)] = val
        elif isinstance(raw_cells, dict):
            for k, val in raw_cells.items():
                if isinstance(k, tuple) and len(k) == 2:
                    cell_map[(int(k[0]), int(k[1]))] = val
                elif isinstance(k, str) and "," in k:
                    a, b = k.split(",", 1)
                    if a.strip().lstrip("-").isdigit() and b.strip().lstrip("-").isdigit():
                        cell_map[(int(a.strip()), int(b.strip()))] = val
    elif isinstance(tbl_spec, list):
        list_max_cols = max((len(r) for r in tbl_spec if isinstance(r, list)), default=0)
        for ri, row_vals in enumerate(tbl_spec):
            if isinstance(row_vals, list):
                for ci, val in enumerate(row_vals):
                    if val is not None:
                        cell_map[(ri, ci)] = val

    map_max_cols = (max((ci for (_ri, ci) in cell_map), default=-1) + 1) if cell_map else 0
    max_input_cols = max(list_max_cols, map_max_cols)
    if tc_flag is True:
        if max_input_cols >= 2:
            trim_cols = max_input_cols
    elif isinstance(tc_flag, int) and not isinstance(tc_flag, bool) and tc_flag >= 1:
        trim_cols = tc_flag

    # Step 1: Unbind residual gridSpan / hMerge / rowSpan / vMerge on all data rows & non-single-banner header rows
    # so column 3+ values are never swallowed by donor merged cells (e.g. Case 14/16 S06 & 37-col Gantt headers).
    if rows and cell_map:
        r0_tcs = rows[0].findall(f"{{{A_NS}}}tc")
        r0_had_full_span = bool(
            len(r0_tcs) >= 2
            and ((r0_tcs[0].get("gridSpan") or "1").isdigit() and int(r0_tcs[0].get("gridSpan", "1")) >= len(r0_tcs))
        )
        r0_non_empty = sum(
            1
            for ci_chk in range(max(len(r0_tcs), max_input_cols))
            if str(
                (cell_map.get((0, ci_chk)) or {}).get("t")
                if isinstance(cell_map.get((0, ci_chk)), dict)
                else (cell_map.get((0, ci_chk)) or "")
            ).strip()
        )
        keep_r0_single_banner = bool(r0_had_full_span and r0_non_empty == 1 and (0, 0) in cell_map)

        # Find a clean reference data cell style for restoring stripped hMerge/vMerge follower cells
        fallback_data_tc: Optional[ET._Element] = None
        for r_probe in rows[1:] if len(rows) > 1 else rows:
            for tc_probe in r_probe.findall(f"{{{A_NS}}}tc"):
                if (
                    tc_probe.get("hMerge") not in ("1", "true")
                    and tc_probe.get("vMerge") not in ("1", "true")
                    and tc_probe.find(f"{{{A_NS}}}tcPr") is not None
                ):
                    fallback_data_tc = tc_probe
                    break
            if fallback_data_tc is not None:
                break

        prev_row_tcs: list[ET._Element] = []
        r0_was_unmerged = False
        for ri_u, r_u in enumerate(rows):
            u_tcs = r_u.findall(f"{{{A_NS}}}tc")
            if ri_u == 0 and keep_r0_single_banner:
                for tc_b in u_tcs:
                    tc_b.attrib.pop("rowSpan", None)
                    tc_b.attrib.pop("vMerge", None)
                prev_row_tcs = u_tcs
                continue

            row_had_merge = any(
                any(k in tc_chk.attrib for k in ("gridSpan", "hMerge", "rowSpan", "vMerge"))
                for tc_chk in u_tcs
            )
            if ri_u == 0 and row_had_merge and r0_non_empty >= 2:
                r0_was_unmerged = True

            if row_had_merge:
                h_lead_tc: Optional[ET._Element] = u_tcs[0] if u_tcs else fallback_data_tc
                for ci_u, tc_u in enumerate(u_tcs):
                    was_h_follower = tc_u.get("hMerge") in ("1", "true")
                    was_v_follower = tc_u.get("vMerge") in ("1", "true")
                    if not was_h_follower:
                        h_lead_tc = tc_u
                    for merge_attr in ("gridSpan", "hMerge", "rowSpan", "vMerge"):
                        tc_u.attrib.pop(merge_attr, None)
                    if was_h_follower or was_v_follower:
                        donor_ref = (
                            h_lead_tc
                            if (was_h_follower and h_lead_tc is not None and h_lead_tc is not tc_u)
                            else (
                                prev_row_tcs[ci_u]
                                if (was_v_follower and ci_u < len(prev_row_tcs))
                                else fallback_data_tc
                            )
                        )
                        if donor_ref is not None:
                            ref_tcpr = donor_ref.find(f"{{{A_NS}}}tcPr")
                            if ref_tcpr is not None:
                                old_pr = tc_u.find(f"{{{A_NS}}}tcPr")
                                if old_pr is not None:
                                    tc_u.replace(old_pr, copy.deepcopy(ref_tcpr))
                                else:
                                    tc_u.append(copy.deepcopy(ref_tcpr))
                            tb_u = tc_u.find(f"{{{A_NS}}}txBody")
                            if tb_u is None:
                                tb_u = ET.Element(f"{{{A_NS}}}txBody")
                                ET.SubElement(tb_u, f"{{{A_NS}}}bodyPr")
                                ET.SubElement(tb_u, f"{{{A_NS}}}lstStyle")
                                ET.SubElement(tb_u, f"{{{A_NS}}}p")
                                tc_u.insert(0, tb_u)
                            p_u = tb_u.find(f"{{{A_NS}}}p")
                            if p_u is None:
                                p_u = ET.SubElement(tb_u, f"{{{A_NS}}}p")
                            ref_ppr = donor_ref.find(f".//{{{A_NS}}}p/{{{A_NS}}}pPr")
                            if ref_ppr is not None and p_u.find(f"{{{A_NS}}}pPr") is None:
                                p_u.insert(0, copy.deepcopy(ref_ppr))
                            ref_rpr = donor_ref.find(f".//{{{A_NS}}}rPr")
                            if ref_rpr is not None and p_u.find(f"{{{A_NS}}}r") is None:
                                r_new = ET.SubElement(p_u, f"{{{A_NS}}}r")
                                r_new.append(copy.deepcopy(ref_rpr))
                                ET.SubElement(r_new, f"{{{A_NS}}}t").text = ""
            prev_row_tcs = u_tcs

        # Normalize Row 1 data cells if Row 0 was previously a full-row title banner and Row 1 acted as sub-header
        if r0_was_unmerged and len(rows) >= 3:
            r1_tcs = rows[1].findall(f"{{{A_NS}}}tc")
            r2_tcs = rows[2].findall(f"{{{A_NS}}}tc")
            for tc1, tc2 in zip(r1_tcs, r2_tcs):
                pr1, pr2 = tc1.find(f"{{{A_NS}}}tcPr"), tc2.find(f"{{{A_NS}}}tcPr")
                if pr2 is not None:
                    if pr1 is not None:
                        tc1.replace(pr1, copy.deepcopy(pr2))
                    else:
                        tc1.append(copy.deepcopy(pr2))
                rpr2 = tc2.find(f".//{{{A_NS}}}rPr")
                if rpr2 is not None:
                    for r1_el in tc1.findall(f".//{{{A_NS}}}r"):
                        old_rpr1 = r1_el.find(f"{{{A_NS}}}rPr")
                        if old_rpr1 is not None:
                            r1_el.replace(old_rpr1, copy.deepcopy(rpr2))

    # Step 2: Trim surplus donor columns M..N-1 (e.g. 37-column Gantt schedule -> 5-6 benchmark columns)
    # and redistribute kept <a:gridCol> widths to preserve exact total_w while guaranteeing readable column widths.
    if trim_cols is not None and 2 <= trim_cols < len(grid_cols) and tbl_grid is not None:
        orig_total_w = sum(max(0, int(gc.get("w", "0") or 0)) for gc in grid_cols)
        if orig_total_w <= 0:
            ext_gf = tbl_frame.find(f"{{{P_NS}}}xfrm/{{{A_NS}}}ext")
            orig_total_w = int(ext_gf.get("cx", str(len(grid_cols) * 1270000))) if ext_gf is not None else len(grid_cols) * 1270000
        kept_gcs = grid_cols[:trim_cols]
        kept_orig_ws = [max(1, int(gc.get("w", "1270000") or 1270000)) for gc in kept_gcs]
        kept_sum = max(1, sum(kept_orig_ws))
        for gc_rm in grid_cols[trim_cols:]:
            tbl_grid.remove(gc_rm)

        for r_idx_t, r_el in enumerate(rows):
            r_tcs = r_el.findall(f"{{{A_NS}}}tc")
            for tc_rm in r_tcs[trim_cols:]:
                r_el.remove(tc_rm)
            if r_idx_t == 0 and r_tcs:
                gs0 = r_tcs[0].get("gridSpan")
                if gs0 and gs0.isdigit() and int(gs0) > trim_cols:
                    r_tcs[0].set("gridSpan", str(trim_cols))

        act_rows_tc = trim_rows if (trim_rows is not None and 1 <= trim_rows <= len(rows)) else len(rows)
        col_demand_u: list[float] = []
        for ci_d in range(trim_cols):
            mx_u_d = 2.0
            for ri_d in range(act_rows_tc):
                cv_d = cell_map.get((ri_d, ci_d))
                cs_d = str(cv_d.get("t") if isinstance(cv_d, dict) else (cv_d or "")).strip()
                if cs_d:
                    mx_u_d = max(mx_u_d, max((cjk_units(seg) for seg in cs_d.split("\n")), default=2.0))
            col_demand_u.append(mx_u_d)

        prop_fracs = [w / float(kept_sum) for w in kept_orig_ws]
        min_col_emu = min(
            orig_total_w // trim_cols,
            max(int(round(52.0 * EMU_PER_PT)), int(round(orig_total_w * (0.48 / trim_cols)))),
        )
        # When proportional scaling leaves ultra-narrow Gantt columns or one bloated column, blend with content demand
        if any(orig_total_w * f < min_col_emu for f in prop_fracs) or max(prop_fracs) > 0.50:
            u_sum = max(1e-6, sum(col_demand_u))
            raw_fracs = [0.68 * (col_demand_u[i] / u_sum) + 0.32 * prop_fracs[i] for i in range(trim_cols)]
        else:
            raw_fracs = prop_fracs

        f_sum = max(1e-9, sum(raw_fracs))
        alloc_ws = [max(min_col_emu, int(round(orig_total_w * (f / f_sum)))) for f in raw_fracs]
        cur_sum = sum(alloc_ws)
        if cur_sum != orig_total_w:
            if cur_sum > orig_total_w:
                slack = [max(0, w - min_col_emu) for w in alloc_ws]
                tot_slack = sum(slack)
                excess = cur_sum - orig_total_w
                if tot_slack > 0:
                    for i_s in range(trim_cols):
                        cut = min(slack[i_s], int(round(excess * (slack[i_s] / float(tot_slack)))))
                        alloc_ws[i_s] -= cut
            diff_final = orig_total_w - sum(alloc_ws)
            if diff_final != 0:
                best_idx = max(range(trim_cols), key=lambda idx_w: alloc_ws[idx_w])
                alloc_ws[best_idx] = max(127000, alloc_ws[best_idx] + diff_final)

        for gc_k, w_emu_new in zip(kept_gcs, alloc_ws):
            gc_k.set("w", str(w_emu_new))
        grid_cols = tbl.findall(f"./{{{A_NS}}}tblGrid/{{{A_NS}}}gridCol")

    # Step 3: Auto-rebalance narrow index columns when unmerged content demand exceeds a narrow donor column
    has_remaining_h_merge = any(
        tc.get("hMerge") in ("1", "true") or ((tc.get("gridSpan") or "1").isdigit() and int(tc.get("gridSpan", "1")) > 1)
        for r_el in rows[1:]
        for tc in r_el.findall(f"{{{A_NS}}}tc")
    )
    if not has_remaining_h_merge and len(grid_cols) >= 2 and cell_map:
        cur_ws = [max(127000, int(gc.get("w", "1270000") or 1270000)) for gc in grid_cols]
        tot_w_emu = sum(cur_ws)
        act_rows = trim_rows if (trim_rows is not None and 1 <= trim_rows <= len(rows)) else len(rows)
        col_max_u: list[float] = []
        needs_rebalance = False
        for ci_g in range(len(grid_cols)):
            mx_u = 1.8
            for ri_g in range(act_rows):
                cv = cell_map.get((ri_g, ci_g))
                cs = str(cv.get("t") if isinstance(cv, dict) else (cv or "")).strip()
                if cs:
                    mx_u = max(mx_u, max((cjk_units(seg) for seg in cs.split("\n")), default=1.8))
            col_max_u.append(mx_u)
            w_pt_g = cur_ws[ci_g] / EMU_PER_PT
            if (w_pt_g < 56.0 and mx_u >= 4.2) or (mx_u * 10.2 > w_pt_g * 1.45):
                needs_rebalance = True
        if needs_rebalance and sum(col_max_u) > 0:
            sum_u = sum(col_max_u)
            weights = [
                0.72 * (col_max_u[i] / sum_u) + 0.28 * (cur_ws[i] / float(tot_w_emu))
                for i in range(len(grid_cols))
            ]
            w_sum = sum(weights)
            min_reb_emu = min(tot_w_emu // len(grid_cols), 381000)
            reb_ws = [max(min_reb_emu, int(round(tot_w_emu * (wt / w_sum)))) for wt in weights]
            if sum(reb_ws) > tot_w_emu:
                slack_r = [max(0, w - min_reb_emu) for w in reb_ws]
                tot_sl_r = sum(slack_r)
                exc_r = sum(reb_ws) - tot_w_emu
                if tot_sl_r > 0:
                    for i_r in range(len(reb_ws)):
                        reb_ws[i_r] -= min(slack_r[i_r], int(round(exc_r * (slack_r[i_r] / float(tot_sl_r)))))
            rem_r = tot_w_emu - sum(reb_ws)
            if rem_r != 0:
                widest_i = max(range(len(reb_ws)), key=lambda k_i: reb_ws[k_i])
                reb_ws[widest_i] = max(127000, reb_ws[widest_i] + rem_r)
            for gc_i, nw_i in zip(grid_cols, reb_ws):
                gc_i.set("w", str(nw_i))

    col_widths_pt = [int(gc.get("w", "1270000") or 1270000) / EMU_PER_PT for gc in grid_cols]

    # Compact vertical cell padding and row height floor on dense >=6-row tables so they never expand into below-table captions
    act_row_cnt = trim_rows if (trim_rows is not None and 1 <= trim_rows <= len(rows)) else len(rows)
    if act_row_cnt >= 6:
        default_min_body_pt = min(default_min_body_pt, 8.0)
        if default_sz_override is None:
            default_sz_override = 8.5
        for r_c in rows[:act_row_cnt]:
            if (r_c.get("h") or "").isdigit() and int(r_c.get("h", "0")) > 260000:
                r_c.set("h", "245000")
            for tc_c in r_c.findall(f"{{{A_NS}}}tc"):
                tc_pr_c = tc_c.find(f"{{{A_NS}}}tcPr")
                if tc_pr_c is None:
                    tc_pr_c = ET.SubElement(tc_c, f"{{{A_NS}}}tcPr")
                tc_pr_c.set("marT", "19050")
                tc_pr_c.set("marB", "19050")
                tc_pr_c.set("marL", "38100")
                tc_pr_c.set("marR", "38100")

    for (ri, ci), spec in cell_map.items():
        if ri < 0 or ri >= len(rows):
            continue
        tcs = rows[ri].findall(f"{{{A_NS}}}tc")
        if ci < 0 or ci >= len(tcs):
            continue
        tc = tcs[ci]
        txBody = tc.find(f"{{{A_NS}}}txBody")
        if txBody is None:
            continue
        opts = spec if isinstance(spec, dict) else {"t": spec}
        t_val = opts.get("t")
        if t_val is None:
            continue
        ps = txBody.findall(f"{{{A_NS}}}p")
        if not ps:
            ps = [ET.SubElement(txBody, f"{{{A_NS}}}p")]
        orig_cell_txt = "".join(t.text or "" for p_i in ps for t in p_i.findall(f".//{{{A_NS}}}t")).strip()
        orig_u = cjk_units(orig_cell_txt)
        new_u = cjk_units(str(t_val))
        cell_scale = 1.0
        if opts.get("sz") is None and default_sz_override is None:
            if orig_u >= 1.5 and new_u > 1.15 * orig_u:
                cell_scale = min(cell_scale, max(0.75, (1.08 * orig_u / new_u) ** 0.7))
            if ci < len(col_widths_pt) and col_widths_pt[ci] > 20.0 and new_u * 10.5 > col_widths_pt[ci] * 1.15:
                cell_scale = min(cell_scale, max(0.75, (col_widths_pt[ci] * 1.1) / max(1.0, new_u * 10.5)))

        _set_paragraph_text_preserve_style(
            ps[0],
            str(t_val),
            font_profile=font_profile,
            sz_override=opts.get("sz", default_sz_override),
            bold_override=opts.get("b"),
            color_override=opts.get("col", default_col_override),
            algn_override=opts.get("algn"),
            min_pt_floor=opts.get("min_pt", default_min_body_pt),
            scale_factor=cell_scale,
        )
        for extra in ps[1:]:
            txBody.remove(extra)

        # Prevent white-on-transparent invisible Row 0 table headers on light-stage academic tables
        if ri == 0 and header_bg_hex:
            tc_pr = tc.find(f"{{{A_NS}}}tcPr")
            if tc_pr is not None and tc_pr.find(f"{{{A_NS}}}noFill") is not None:
                has_white_txt = any(
                    (_hex_luminance(clr.get("val", "")) or 0.0) > 0.78
                    for clr in txBody.findall(f".//{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
                )
                if has_white_txt:
                    nf = tc_pr.find(f"{{{A_NS}}}noFill")
                    sf_hdr = ET.Element(f"{{{A_NS}}}solidFill")
                    ET.SubElement(sf_hdr, f"{{{A_NS}}}srgbClr", val=header_bg_hex.lstrip("#").upper())
                    tc_pr.replace(nf, sf_hdr)

    if trim_rows is not None and 1 <= trim_rows < orig_row_cnt:
        for r_extra in rows[trim_rows:]:
            tbl.remove(r_extra)
        kept_rows = tbl.findall(f"{{{A_NS}}}tr")
        est_total_h_emu = 0
        for r_k in kept_rows:
            tr_h_emu = max(127000, int(r_k.get("h", "245000") or 245000))
            row_need_emu = tr_h_emu
            for ci_k, tc_k in enumerate(r_k.findall(f"{{{A_NS}}}tc")):
                txt_k = "".join(t.text or "" for t in tc_k.findall(f".//{{{A_NS}}}t")).strip()
                if not txt_k:
                    continue
                sz_vals_k = [
                    int(rpr_k.get("sz", "0")) / 100.0
                    for rpr_k in tc_k.findall(f".//{{{A_NS}}}rPr")
                    if (rpr_k.get("sz") or "").isdigit() and int(rpr_k.get("sz", "0")) > 0
                ]
                pt_k = max(sz_vals_k) if sz_vals_k else 9.5
                cw_pt = col_widths_pt[ci_k] if ci_k < len(col_widths_pt) else 90.0
                avail_cw = max(16.0, cw_pt - 7.0)
                n_lines_k = sum(
                    max(1, int(math.ceil((cjk_units(seg) * pt_k * 1.12) / avail_cw)))
                    for seg in txt_k.split("\n")
                )
                need_emu = int(round((n_lines_k * pt_k * 1.38 + 6.0) * EMU_PER_PT))
                if need_emu > row_need_emu:
                    row_need_emu = need_emu
            est_total_h_emu += row_need_emu

        ext_gf = tbl_frame.find(f"{{{P_NS}}}xfrm/{{{A_NS}}}ext")
        if ext_gf is not None and est_total_h_emu > 0:
            old_cy = int(ext_gf.get("cy", str(orig_tr_sum_emu)) or orig_tr_sum_emu)
            scaled_cy = int(round(old_cy * (est_total_h_emu / float(max(1, orig_tr_sum_emu)))))
            new_cy = max(est_total_h_emu, min(old_cy, scaled_cy))
            if new_cy < old_cy:
                ext_gf.set("cy", str(new_cy))
    return True


def _update_chart_cache(ref_container: Optional[ET._Element], values: list[Any], *, is_numeric: bool) -> None:
    if ref_container is None:
        return
    # Handle strRef / multiLvlStrRef / numRef
    ml_ref = ref_container.find(f"{{{C_NS}}}multiLvlStrRef")
    if ml_ref is not None and not is_numeric:
        parent = ml_ref.getparent()
        f_el = ml_ref.find(f"{{{C_NS}}}f")
        sr = ET.Element(f"{{{C_NS}}}strRef")
        if f_el is not None:
            sr.append(copy.deepcopy(f_el))
        parent.replace(ml_ref, sr)
        target = sr
    else:
        target = ref_container.find(f"{{{C_NS}}}numRef" if is_numeric else f"{{{C_NS}}}strRef")
        if target is None:
            target = ref_container.find(f"{{{C_NS}}}strRef" if is_numeric else f"{{{C_NS}}}numRef")
        if target is None:
            return
    cache_tag = f"{{{C_NS}}}numCache" if target.tag.endswith("numRef") else f"{{{C_NS}}}strCache"
    cache = target.find(cache_tag)
    if cache is None:
        cache = ET.SubElement(target, cache_tag)
    for child in list(cache):
        if child.tag in (f"{{{C_NS}}}ptCount", f"{{{C_NS}}}pt"):
            cache.remove(child)
    ET.SubElement(cache, f"{{{C_NS}}}ptCount", val=str(len(values)))
    for i, val in enumerate(values):
        pt = ET.SubElement(cache, f"{{{C_NS}}}pt", idx=str(i))
        v_el = ET.SubElement(pt, f"{{{C_NS}}}v")
        v_el.text = str(val)


def update_chart_in_place(
    zmap: dict[str, bytes],
    chart_part: str,
    xlsx_part: Optional[str],
    chart_spec: dict[str, Any],
    font_profile: dict[str, str],
    *,
    is_dark_stage: bool = False,
    palette_name: Optional[str] = None,
    ct_defaults: Optional[dict[str, str]] = None,
    chart_box_pt: Optional[tuple[float, float, float, float]] = None,
    suppress_internal_title: bool = False,
) -> bool:
    """Update `<c:chart>` XML caches + embedded `.xlsx` workbook together in place."""
    if chart_part not in zmap:
        return False

    is_tiny = bool(chart_box_pt and (chart_box_pt[2] < 195.0 or chart_box_pt[3] < 115.0))
    no_title = is_tiny or suppress_internal_title
    if chart_spec.get("chart_type") and str(chart_spec.get("chart_type")) != "auto":
        issues = validate_chart_data(chart_spec)
        if issues:
            raise ValueError("; ".join(item["detail"] for item in issues))
        raw_ser = chart_spec.get("series")
        spec_series: list[dict[str, Any]] = []
        if isinstance(raw_ser, dict):
            spec_series = [{"name": str(k), "values": list(v)} for k, v in raw_ser.items()]
        elif isinstance(raw_ser, list):
            for s in raw_ser:
                if isinstance(s, dict):
                    s_entry: dict[str, Any] = {
                        "name": str(s.get("name", "Series")),
                        "values": list(s.get("values", [])),
                    }
                    for extra_sk in ("x_values", "sizes", "error", "axis"):
                        if s.get(extra_sk) is not None:
                            s_entry[extra_sk] = s[extra_sk]
                    spec_series.append(s_entry)
        eff_mode = "flagship_3d" if is_dark_stage else "scientific"
        eff_pal_name = str(palette_name or ("neon_blue" if is_dark_stage else "nsfc_navy"))
        pal = get_palette(eff_pal_name, mode=eff_mode)
        fp_coerced = _coerce_font_profile(font_profile)
        chart_font = str(fp_coerced.get("body_bold_ea") or fp_coerced.get("body_ea") or "HarmonyOS Sans SC")
        raw_pc = chart_spec.get("peak_callout", "")
        clean_pc: str | bool = False if is_tiny else (raw_pc if isinstance(raw_pc, bool) else _strip_middle_dots(str(raw_pc or "")))
        c_payload: dict[str, Any] = {
            "chart_type": chart_spec.get("chart_type"),
            "title": "" if no_title else _strip_middle_dots(str(chart_spec.get("title") or "")),
            "unit": "" if suppress_internal_title else _strip_middle_dots(str(chart_spec.get("unit") or "")),
            "secondary_unit": _strip_middle_dots(str(chart_spec.get("secondary_unit") or "")),
            "secondary_num_fmt": str(chart_spec.get("secondary_num_fmt") or ""),
            "center_kpi": _strip_middle_dots(str(chart_spec.get("center_kpi") or "")),
            "center_label": _strip_middle_dots(str(chart_spec.get("center_label") or "")),
            "x_axis_title": _strip_middle_dots(str(chart_spec.get("x_axis_title") or "")),
            "y_axis_title": _strip_middle_dots(str(chart_spec.get("y_axis_title") or "")),
            "categories": [_strip_middle_dots(str(c)) for c in (chart_spec.get("categories") or [])],
            "series": spec_series,
            "peak_callout": clean_pc,
            "show_pedestal": False if is_tiny else bool(chart_spec.get("show_pedestal", True)),
            "show_trend_arrow": False if is_tiny else chart_spec.get("show_trend_arrow", "auto"),
            "overlay_style": "none" if is_tiny else str(chart_spec.get("overlay_style") or "auto"),
            "colors": list(chart_spec.get("colors") or []),
            "compact_labels": chart_spec.get("compact_labels"),
            "hide_data_labels": True if is_tiny else bool(chart_spec.get("hide_data_labels", False)),
            "num_fmt": str(chart_spec.get("num_fmt") or ""),
        }
        if chart_spec.get("target_value") is not None:
            c_payload["target_value"] = chart_spec["target_value"]
        if chart_spec.get("reference_line") is not None:
            c_payload["reference_line"] = chart_spec["reference_line"]
        chart_bytes, xlsx_bytes = build_standalone_chart_parts(
            c_payload,
            pal,
            chart_font,
            xlsx_rel_id="rId1",
            include_internal_title=not no_title,
            chart_box_pt=chart_box_pt,
        )

        target_xlsx = xlsx_part
        if not target_xlsx:
            base_stem = Path(chart_part).stem
            cand = f"ppt/embeddings/{base_stem}_data.xlsx"
            idx_x = 1
            while cand in zmap:
                idx_x += 1
                cand = f"ppt/embeddings/{base_stem}_data_{idx_x}.xlsx"
            target_xlsx = cand

        zmap[chart_part] = chart_bytes
        zmap[target_xlsx] = xlsx_bytes
        c_rels_p = _rels_path(chart_part)
        rel_tgt = posixpath.relpath(target_xlsx, posixpath.dirname(chart_part))
        rels_root = ET.Element(f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS})
        ET.SubElement(
            rels_root,
            f"{{{REL_NS}}}Relationship",
            Id="rId1",
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
            Target=rel_tgt,
        )
        zmap[c_rels_p] = ET.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        if ct_defaults is not None:
            ct_defaults.setdefault(
                "xlsx",
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            ct_defaults.setdefault(
                "rels",
                "application/vnd.openxmlformats-package.relationships+xml",
            )
        return True

    if chart_spec.get("categories") is not None or chart_spec.get("series") is not None:
        if chart_spec.get("categories") is not None and chart_spec.get("series") is not None:
            issues = validate_chart_data(chart_spec)
            if issues:
                raise ValueError("; ".join(item["detail"] for item in issues))

    root = ET.fromstring(zmap[chart_part])

    # Purge legacy Excel callout <c:extLst> debris before label/color updates
    for parent_tag in ("dLbls", "dLbl", "ser", "plotArea"):
        for p_node in root.findall(f".//{{{C_NS}}}{parent_tag}"):
            for ext_el in list(p_node.findall(f"{{{C_NS}}}extLst")):
                p_node.remove(ext_el)
    for ext_el in list(root.findall(f".//{{{C_NS}}}extLst")):
        ext_xml = ET.tostring(ext_el, encoding="unicode")
        if any(tok in ext_xml for tok in ("callout", "spPr", "wedgeRectCallout")):
            parent = ext_el.getparent()
            if parent is not None:
                parent.remove(ext_el)

    # Title + Unit
    unit_s = _strip_middle_dots(str(chart_spec.get("unit") or "").strip())
    if chart_spec.get("title") or unit_s:
        t_nodes = root.findall(f".//{{{C_NS}}}title//{{{A_NS}}}p")
        if t_nodes:
            raw_title = _strip_middle_dots(str(chart_spec.get("title") or "").strip())
            if not raw_title:
                raw_title = "".join(t.text or "" for t in t_nodes[0].findall(f".//{{{A_NS}}}t")).strip() or "核心数据趋势"
            if unit_s and f"({unit_s.lower()})" not in raw_title.lower() and unit_s.lower() not in raw_title.lower():
                raw_title = f"{raw_title} ({unit_s})"
            _set_paragraph_text_preserve_style(
                t_nodes[0],
                raw_title,
                font_profile=font_profile,
                min_pt_floor=10.5,
            )
            parent_tb = t_nodes[0].getparent()
            if parent_tb is not None:
                for extra in t_nodes[1:]:
                    parent_tb.remove(extra)

    cats = chart_spec.get("categories")
    raw_series = chart_spec.get("series")
    norm_series: list[dict[str, Any]] = []
    if isinstance(raw_series, dict):
        for s_name, s_vals in raw_series.items():
            norm_series.append({"name": str(s_name), "values": list(s_vals)})
    elif isinstance(raw_series, list):
        for item in raw_series:
            if isinstance(item, dict):
                norm_series.append({"name": str(item.get("name", "")), "values": list(item.get("values", []))})

    ser_nodes = root.findall(f".//{{{C_NS}}}ser")
    if norm_series and ser_nodes:
        keep_n = min(len(ser_nodes), len(norm_series))
        for si, s_node in enumerate(ser_nodes):
            if si >= keep_n:
                parent = s_node.getparent()
                if parent is not None:
                    parent.remove(s_node)
                continue
            s_spec = norm_series[si]
            if s_spec.get("name"):
                tx_node = s_node.find(f"{{{C_NS}}}tx")
                if tx_node is not None:
                    if tx_node.find(f"{{{C_NS}}}strRef") is not None:
                        _update_chart_cache(tx_node, [s_spec["name"]], is_numeric=False)
                    else:
                        v_el = tx_node.find(f"{{{C_NS}}}v")
                        if v_el is not None:
                            v_el.text = _strip_middle_dots(s_spec["name"])
            if cats is not None:
                _update_chart_cache(s_node.find(f"{{{C_NS}}}cat"), [_strip_middle_dots(str(c)) for c in cats], is_numeric=False)
                _update_chart_cache(s_node.find(f"{{{C_NS}}}xVal"), [_strip_middle_dots(str(c)) for c in cats], is_numeric=False)
            vals = s_spec.get("values")
            if vals is not None:
                _update_chart_cache(s_node.find(f"{{{C_NS}}}val"), vals, is_numeric=True)
                _update_chart_cache(s_node.find(f"{{{C_NS}}}yVal"), vals, is_numeric=True)

    num_fmt = chart_spec.get("num_fmt")
    if num_fmt:
        for nf_el in root.findall(f".//{{{C_NS}}}numFmt"):
            nf_el.set("formatCode", str(num_fmt))
            nf_el.set("sourceLinked", "0")

    is_circular = (
        root.find(f".//{{{C_NS}}}pieChart") is not None
        or root.find(f".//{{{C_NS}}}doughnutChart") is not None
    )
    if chart_spec.get("hide_data_labels"):
        for dl in root.findall(f".//{{{C_NS}}}dLbls"):
            for ch in list(dl):
                dl.remove(ch)
            ET.SubElement(dl, f"{{{C_NS}}}delete", val="1")
    elif chart_spec.get("compact_labels", is_circular):
        dl_flags = (
            ("showLegendKey", "0"),
            ("showVal", "0"),
            ("showCatName", "1"),
            ("showSerName", "0"),
            ("showPercent", "1"),
        )
        after_tags = {
            f"{{{C_NS}}}showBubbleSize",
            f"{{{C_NS}}}separator",
            f"{{{C_NS}}}showLeaderLines",
            f"{{{C_NS}}}leaderLines",
            f"{{{C_NS}}}extLst",
        }
        for dl in root.findall(f".//{{{C_NS}}}dLbls"):
            del_el = dl.find(f"{{{C_NS}}}delete")
            if del_el is not None:
                dl.remove(del_el)
            for tag_k, _ in dl_flags:
                old = dl.find(f"{{{C_NS}}}{tag_k}")
                if old is not None:
                    dl.remove(old)
            ins_pos = len(dl)
            for idx_ch, ch in enumerate(list(dl)):
                if ch.tag in after_tags:
                    ins_pos = idx_ch
                    break
            for off_k, (tag_k, val_s) in enumerate(dl_flags):
                dl.insert(ins_pos + off_k, ET.Element(f"{{{C_NS}}}{tag_k}", val=val_s))

    slice_colors = chart_spec.get("colors")
    if is_dark_stage and not slice_colors and ser_nodes:
        has_dark_ser = False
        for s_node in ser_nodes:
            sp_targets = []
            s_sp = s_node.find(f"{{{C_NS}}}spPr")
            if s_sp is not None:
                sp_targets.append(s_sp)
            for dp in s_node.findall(f"{{{C_NS}}}dPt"):
                dp_sp = dp.find(f"{{{C_NS}}}spPr")
                if dp_sp is not None:
                    sp_targets.append(dp_sp)
            for sp_pr in sp_targets:
                for clr in sp_pr.findall(f".//{{{A_NS}}}srgbClr"):
                    hx = (clr.get("val") or "").strip().lstrip("#")
                    if re.fullmatch(r"[0-9A-Fa-f]{6}", hx):
                        rv, gv, bv = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
                        if max(rv, gv, bv) / 255.0 < 0.36:
                            has_dark_ser = True
                            break
                if has_dark_ser:
                    break
            if has_dark_ser:
                break
        if has_dark_ser:
            slice_colors = ["00E5FF", "38BDF8", "F59E0B", "10B981", "818CF8", "F472B6"]

    if isinstance(slice_colors, list) and slice_colors and ser_nodes:
        clean_hexes = [str(c).strip().lstrip("#").upper() for c in slice_colors if re.fullmatch(r"[0-9A-Fa-f]{6}", str(c).strip().lstrip("#"))]
        if is_circular and clean_hexes:
            s0 = ser_nodes[0]
            existing_dpts = {
                int(dp.find(f"{{{C_NS}}}idx").get("val")): dp
                for dp in s0.findall(f"{{{C_NS}}}dPt")
                if dp.find(f"{{{C_NS}}}idx") is not None and (dp.find(f"{{{C_NS}}}idx").get("val") or "").isdigit()
            }
            for pi, hx in enumerate(clean_hexes):
                dp = existing_dpts.get(pi)
                if dp is None:
                    dp = ET.Element(f"{{{C_NS}}}dPt")
                    ET.SubElement(dp, f"{{{C_NS}}}idx", val=str(pi))
                    ins_at = len(s0)
                    for idx_c, ch in enumerate(list(s0)):
                        if ch.tag in (f"{{{C_NS}}}dLbls", f"{{{C_NS}}}cat", f"{{{C_NS}}}val"):
                            ins_at = idx_c
                            break
                    s0.insert(ins_at, dp)
                old_sp = dp.find(f"{{{C_NS}}}spPr")
                if old_sp is not None:
                    dp.remove(old_sp)
                sp_pr = ET.SubElement(dp, f"{{{C_NS}}}spPr")
                sf = ET.SubElement(sp_pr, f"{{{A_NS}}}solidFill")
                ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hx)
                ln = ET.SubElement(sp_pr, f"{{{A_NS}}}ln", w="19050")
                ET.SubElement(ln, f"{{{A_NS}}}noFill")
        elif clean_hexes:
            for si, s_node in enumerate(ser_nodes):
                hx = clean_hexes[si % len(clean_hexes)]
                old_sp = s_node.find(f"{{{C_NS}}}spPr")
                had_ln = old_sp is not None and old_sp.find(f"{{{A_NS}}}ln") is not None and old_sp.find(f"{{{A_NS}}}solidFill") is None
                if old_sp is not None:
                    s_node.remove(old_sp)
                sp_pr = ET.Element(f"{{{C_NS}}}spPr")
                if had_ln:
                    ln_el = ET.SubElement(sp_pr, f"{{{A_NS}}}ln", w="28575")
                    sf = ET.SubElement(ln_el, f"{{{A_NS}}}solidFill")
                    ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hx)
                else:
                    sf = ET.SubElement(sp_pr, f"{{{A_NS}}}solidFill")
                    ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hx)
                ins_s = len(s_node)
                for idx_c, ch in enumerate(list(s_node)):
                    if ch.tag in (f"{{{C_NS}}}invertIfNegative", f"{{{C_NS}}}dPt", f"{{{C_NS}}}dLbls", f"{{{C_NS}}}cat", f"{{{C_NS}}}val"):
                        ins_s = idx_c
                        break
                s_node.insert(ins_s, sp_pr)

    if is_dark_stage:
        safe_label_fonts = {
            "HarmonyOS Sans SC",
            "HarmonyOS Sans SC Medium",
            "OPPOSans R",
            "OPPOSans M",
            "OPPOSans B",
            "Microsoft YaHei",
            "Arial",
            "Bahnschrift",
        }
        fp_coerced = _coerce_font_profile(font_profile)
        label_font = str(fp_coerced.get("body_bold_ea") or "HarmonyOS Sans SC Medium")
        rpr_nodes = root.findall(f".//{{{C_NS}}}dLbls//{{{A_NS}}}defRPr") + root.findall(f".//{{{C_NS}}}dLbl//{{{A_NS}}}rPr")
        for rpr_n in rpr_nodes:
            sf = rpr_n.find(f"{{{A_NS}}}solidFill")
            if sf is not None:
                sc_el = sf.find(f"{{{A_NS}}}schemeClr")
                sr_el = sf.find(f"{{{A_NS}}}srgbClr")
                needs_bright = sc_el is not None and (sc_el.get("val") or "").lower() in ("tx1", "dk1")
                if not needs_bright and sr_el is not None:
                    hx = (sr_el.get("val") or "").strip().lstrip("#")
                    if re.fullmatch(r"[0-9A-Fa-f]{6}", hx):
                        rv, gv, bv = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
                        if max(rv, gv, bv) / 255.0 < 0.48:
                            needs_bright = True
                if needs_bright:
                    for ch_sf in list(sf):
                        sf.remove(ch_sf)
                    ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val="F8FAFC")
            elif not any(
                rpr_n.find(f"{{{A_NS}}}{ft}") is not None
                for ft in ("noFill", "gradFill", "blipFill", "pattFill", "grpFill")
            ):
                sf_new = ET.Element(f"{{{A_NS}}}solidFill")
                ET.SubElement(sf_new, f"{{{A_NS}}}srgbClr", val="F8FAFC")
                ins_r = 1 if rpr_n.find(f"{{{A_NS}}}ln") is not None else 0
                rpr_n.insert(ins_r, sf_new)

            for tag_n in ("latin", "ea", "cs"):
                for f_el in rpr_n.findall(f"{{{A_NS}}}{tag_n}"):
                    tf = (f_el.get("typeface") or "").strip()
                    if tf and tf not in safe_label_fonts:
                        f_el.set("typeface", label_font)
                        f_el.attrib.pop("panose", None)
                        f_el.attrib.pop("charset", None)

    zmap[chart_part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    # Synchronize linked .xlsx sheet (or rebuild a clean .xlsx if donor workbook was missing/corrupt)
    if cats or norm_series:
        target_xlsx = xlsx_part
        wb = None
        if target_xlsx and target_xlsx in zmap:
            try:
                wb = openpyxl.load_workbook(io.BytesIO(zmap[target_xlsx]))
            except Exception:
                wb = None
        if wb is None:
            wb = openpyxl.Workbook()
            if not target_xlsx:
                base_stem = Path(chart_part).stem
                cand = f"ppt/embeddings/{base_stem}_data.xlsx"
                idx_x = 1
                while cand in zmap:
                    idx_x += 1
                    cand = f"ppt/embeddings/{base_stem}_data_{idx_x}.xlsx"
                target_xlsx = cand
                c_rels_p = _rels_path(chart_part)
                rels_root = ET.fromstring(zmap[c_rels_p]) if c_rels_p in zmap else ET.Element(f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS})
                used_crids = {r.get("Id") for r in rels_root}
                crk = 1
                while f"rId{crk}" in used_crids:
                    crk += 1
                new_crid = f"rId{crk}"
                ET.SubElement(
                    rels_root,
                    f"{{{REL_NS}}}Relationship",
                    Id=new_crid,
                    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
                    Target=posixpath.relpath(target_xlsx, posixpath.dirname(chart_part)),
                )
                zmap[c_rels_p] = ET.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                ed_el = root.find(f"{{{C_NS}}}externalData")
                if ed_el is None:
                    ed_el = ET.SubElement(root, f"{{{C_NS}}}externalData")
                ed_el.set(f"{{{R_NS}}}id", new_crid)
                zmap[chart_part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                if ct_defaults is not None:
                    ct_defaults.setdefault("xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                    ct_defaults.setdefault("rels", "application/vnd.openxmlformats-package.relationships+xml")
        ws = wb.active
        n_rows = len(cats) if cats else max((len(s["values"]) for s in norm_series), default=0)
        if cats and norm_series:
            for merged in list(ws.merged_cells.ranges):
                if merged.min_row <= n_rows + 1 and merged.min_col <= len(norm_series) + 1:
                    ws.unmerge_cells(str(merged))
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        cell.value = None
        if cats:
            ws.cell(row=1, column=1, value="Category")
            for ri, c_label in enumerate(cats, start=2):
                ws.cell(row=ri, column=1, value=_strip_middle_dots(str(c_label)))
        for si, s_spec in enumerate(norm_series, start=2):
            ws.cell(row=1, column=si, value=_strip_middle_dots(s_spec.get("name") or f"Series {si - 1}"))
            for ri, v in enumerate(s_spec.get("values", [])[:n_rows], start=2):
                ws.cell(row=ri, column=si, value=v)
        bio = io.BytesIO()
        wb.save(bio)
        zmap[target_xlsx] = bio.getvalue()
    return True


def _hex_to_rgb_tuple(hx: str | None, fallback: tuple[int, int, int] = (0, 212, 255)) -> tuple[int, int, int]:
    s = str(hx or "").strip().lstrip("#")
    if len(s) == 6 and all(c in "0123456789abcdefABCDEF" for c in s):
        return (int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
    return fallback


def _inspect_blob_layer_stats(blob: bytes | None) -> tuple[float, float, float, tuple[int, int, int]]:
    """Return `(alpha_frac, hard_of_vis, grad_vis, dark_stage_rgb)` for a slide media blob."""
    if not blob:
        return (0.0, 0.0, 0.0, (8, 18, 34))
    try:
        with Image.open(io.BytesIO(blob)) as im:
            rgba = im.convert("RGBA")
            iw, ih = rgba.size
            thumb = rgba.resize((min(128, max(2, iw)), min(96, max(2, ih))), Image.Resampling.BILINEAR)
            arr = np.asarray(thumb, dtype=np.float32)
            rgb = arr[..., :3]
            a_ch = arr[..., 3]
            if im.mode in ("RGBA", "LA") or "transparency" in im.info:
                alpha_frac = float((a_ch < 240).mean())
                vis_mask = a_ch >= 32
                hard_of_vis = float((a_ch[vis_mask] >= 225).mean()) if vis_mask.any() else 0.0
            else:
                alpha_frac = 0.0
                vis_mask = np.ones(a_ch.shape, dtype=bool)
                hard_of_vis = 1.0
            gx = np.abs(np.diff(rgb, axis=1))
            gy = np.abs(np.diff(rgb, axis=0))
            vm_x = (a_ch[:, :-1] >= 40) & (a_ch[:, 1:] >= 40)
            vm_y = (a_ch[:-1, :] >= 40) & (a_ch[1:, :] >= 40)
            grad_vis = float(
                0.5
                * (
                    (gx[vm_x].mean() if vm_x.any() else 0.0)
                    + (gy[vm_y].mean() if vm_y.any() else 0.0)
                )
            )
            if vis_mask.any():
                vrgb = rgb[vis_mask]
                vluma = 0.2126 * vrgb[:, 0] + 0.7152 * vrgb[:, 1] + 0.0722 * vrgb[:, 2]
                dark_sub = vrgb[vluma <= np.percentile(vluma, 45)]
                med = np.median(dark_sub if len(dark_sub) >= 4 else vrgb, axis=0)
                stage_rgb = (int(round(med[0])), int(round(med[1])), int(round(med[2])))
            else:
                stage_rgb = (8, 18, 34)
            return (alpha_frac, hard_of_vis, grad_vis, stage_rgb)
    except Exception:
        return (0.0, 0.0, 0.0, (8, 18, 34))


def _defocus_donor_photo_backdrop_blob(blob: bytes, is_dark_stage: bool = True) -> bytes:
    """Dissolve recognizable donor street/highway/building/object photography on z=0 into a smooth native-hue atmospheric stage."""
    try:
        with Image.open(io.BytesIO(blob)) as im:
            rgb_im = im.convert("RGB")
            iw, ih = rgb_im.size
            cap_w, cap_h = (1920, 1080) if iw >= ih else (1080, 1920)
            sc_out = min(1.0, cap_w / float(max(1, iw)), cap_h / float(max(1, ih)))
            ow, oh = max(1, int(round(iw * sc_out))), max(1, int(round(ih * sc_out)))
            # Fast high-radius optical bokeh via downsampled multi-pass Gaussian blur
            dw = max(160, min(640, iw // 3))
            dh = max(90, min(360, ih // 3))
            blurred = rgb_im.resize((dw, dh), Image.Resampling.BILINEAR).filter(
                ImageFilter.GaussianBlur(radius=max(12.0, min(dw, dh) * 0.075))
            )
            arr = np.asarray(blurred.resize((ow, oh), Image.Resampling.BILINEAR), dtype=np.float32)
            if is_dark_stage:
                # Calm bright photo highlights so foreground white/gold typography & 3D HUD stay crisp
                med_bg = np.percentile(arr.reshape(-1, 3), 25, axis=0)[None, None, :]
                arr = arr * 0.68 + med_bg * 0.32
            out_im = Image.fromarray(np.clip(arr, 0.0, 255.0).astype(np.uint8))
            bio = io.BytesIO()
            out_im.save(bio, format="JPEG", quality=85, optimize=True)
            return bio.getvalue()
    except Exception:
        return blob


def replace_picture_in_place(
    pic_el: ET._Element,
    src_img_path: str | Path,
    zmap: dict[str, bytes],
    sl_rels: ET._Element,
    slide_part: str,
    box_pt: tuple[float, float, float, float],
    counter_ref: list[int],
    *,
    fit_mode: str = "cover",
    ct_defaults: dict[str, str],
    blend_mode: str = "auto",
    is_dark_stage: bool = True,
    slide_size_pt: tuple[float, float] = (960.0, 540.0),
    accent_rgb: tuple[int, int, int] = (0, 212, 255),
    stage_bg_rgb: tuple[int, int, int] = (6, 18, 34),
    is_floating_cutout: bool = False,
) -> bool:
    """Replace a `<p:pic>` media asset cleanly, stripping `extLst`/`tile` overrides and compositing stage blend."""
    img_p = Path(src_img_path)
    if not img_p.is_file():
        return False

    blip = pic_el.find(f".//{{{A_NS}}}blip")
    if blip is None:
        return False

    old_rid = blip.get(f"{{{R_NS}}}embed")
    if blend_mode != "raw":
        pic_xf = pic_el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
        if pic_xf is not None:
            drop_attrs = ("rot", "flipH", "flipV") if pic_el.tag.split("}")[-1] == "pic" else ("flipH", "flipV")
            for attr_k in drop_attrs:
                pic_xf.attrib.pop(attr_k, None)
    ln_el = pic_el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}ln")
    has_visible_frame = bool(
        ln_el is not None
        and ln_el.find(f"{{{A_NS}}}noFill") is None
        and (
            ln_el.find(f"{{{A_NS}}}solidFill") is not None
            or ln_el.find(f"{{{A_NS}}}gradFill") is not None
        )
    )

    with Image.open(img_p) as im:
        blob, ext = composite_replacement_image(
            im,
            box_pt,
            slide_size_pt,
            blend_mode=blend_mode,
            is_dark_stage=is_dark_stage,
            accent_rgb=accent_rgb,
            stage_bg_rgb=stage_bg_rgb,
            has_visible_frame=has_visible_frame,
            is_floating_cutout=is_floating_cutout,
            fit_mode=fit_mode,
        )
    if ext == "png":
        ct_defaults.setdefault("png", "image/png")
    else:
        ct_defaults.setdefault("jpg", "image/jpeg")

    # Strip all extLst / duotone / clrChange / grayscl overrides on <a:blip>
    strip_blip_tags = {
        f"{{{A_NS}}}extLst",
        f"{{{A_NS}}}duotone",
        f"{{{A_NS}}}clrChange",
        f"{{{A_NS}}}grayscl",
    }
    for ch in list(blip):
        if ch.tag in strip_blip_tags:
            blip.remove(ch)

    # Ensure <p:blipFill> or <p:spPr>/<a:blipFill> uses crisp stretch fill instead of tiled wallpaper
    blip_fill = pic_el.find(f"{{{P_NS}}}blipFill")
    if blip_fill is None:
        blip_fill = pic_el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill")
    if blip_fill is not None:
        # The new bitmap already fits this frame. Do not crop it a second time.
        for tag in ("srcRect", "tile", "stretch"):
            for child in blip_fill.findall(f"{{{A_NS}}}{tag}"):
                blip_fill.remove(child)
        st = ET.SubElement(blip_fill, f"{{{A_NS}}}stretch")
        ET.SubElement(st, f"{{{A_NS}}}fillRect")

    # Allocate isolated media part so shared background images on other slides are never clobbered
    while True:
        idx = counter_ref[0]
        counter_ref[0] += 1
        media_part = f"ppt/media/openppt_rw_{idx}.{ext}"
        if media_part not in zmap:
            break
    zmap[media_part] = blob

    used_rids = {r.get("Id") for r in sl_rels}
    rk = 1
    while f"rId{rk}" in used_rids:
        rk += 1
    new_rid = f"rId{rk}"
    rel = ET.SubElement(sl_rels, f"{{{REL_NS}}}Relationship")
    rel.set("Id", new_rid)
    rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
    rel.set("Target", posixpath.relpath(media_part, posixpath.dirname(slide_part)))
    blip.set(f"{{{R_NS}}}embed", new_rid)
    for child in list(blip):
        blip.remove(child)

    if old_rid and old_rid != new_rid:
        sl_root = pic_el.getroottree().getroot()
        still_used = False
        if sl_root is not None:
            rel_keys = (f"{{{R_NS}}}embed", f"{{{R_NS}}}link", f"{{{R_NS}}}id")
            for node in sl_root.iter():
                if any(node.get(ak) == old_rid for ak in rel_keys):
                    still_used = True
                    break
        if not still_used:
            for rel_el in list(sl_rels):
                if rel_el.get("Id") == old_rid:
                    sl_rels.remove(rel_el)
    return True


def _scrub_dangling_tags_in_package(zmap: dict[str, bytes]) -> int:
    """Remove dangling `<p:tags r:id="..."/>` (and empty `<p:custDataLst>`) missing from `.rels`."""
    removed = 0
    for part_name, blob in list(zmap.items()):
        if not (
            part_name.endswith(".xml")
            and part_name.startswith(("ppt/slides/slide", "ppt/slideLayouts/slideLayout", "ppt/slideMasters/slideMaster"))
        ):
            continue
        rels_p = _rels_path(part_name)
        valid_rids: set[str] = set()
        if rels_p in zmap:
            valid_rids = {r.get("Id") or "" for r in ET.fromstring(zmap[rels_p])}
        root = ET.fromstring(blob)
        changed = False
        for tag_el in list(root.findall(f".//{{{P_NS}}}tags")):
            rid = tag_el.get(f"{{{R_NS}}}id") or ""
            if rid not in valid_rids and tag_el.getparent() is not None:
                tag_el.getparent().remove(tag_el)
                removed += 1
                changed = True
        for cdl in list(root.findall(f".//{{{P_NS}}}custDataLst")):
            if len(cdl) == 0 and cdl.getparent() is not None:
                cdl.getparent().remove(cdl)
                changed = True
        if changed:
            zmap[part_name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    return removed


_REWRITER_ENGINE_TOKENS: tuple[str, ...] = (
    "user_emblem_main",
    "user_emblem_",
    "useremblem",
    "openppt_",
    "hud_",
    "sci_hdr_",
    "sci_cov_",
    "sci_corner_",
    "bento_",
    "nav_pill_",
    "pedestal_",
    "chflr_",
    "chhdr_",
    "chped_",
    "charr_",
    "hero3d",
    "sciban",
)


def _is_rewriter_engine_owned(el: ET._Element, rmap: Optional[dict[str, str]] = None) -> bool:
    for nv in el.findall(f".//{{{P_NS}}}cNvPr"):
        for attr in ("name", "descr", "title"):
            val = (nv.get(attr) or "").strip().lower()
            if val and any(tok in val for tok in _REWRITER_ENGINE_TOKENS):
                return True
    if rmap:
        for blip in el.findall(f".//{{{A_NS}}}blip"):
            mp = (rmap.get(blip.get(f"{{{R_NS}}}embed", ""), "") or "").lower()
            if mp and any(tok in mp for tok in _REWRITER_ENGINE_TOKENS):
                return True
    return False


def _is_academic_corner_emblem(
    el: ET._Element,
    box: tuple[float, float, float, float],
    sw_pt: float,
    sh_pt: float = 540.0,
    slide_idx: int = 2,
    total_slides: int = 10,
    rmap: Optional[dict[str, str]] = None,
) -> bool:
    """Detect full-width top-band, corner, and cover/closing donor university/contest/vendor emblem badges."""
    if el.find(f".//{{{P_NS}}}ph") is not None or _is_rewriter_engine_owned(el, rmap):
        return False
    x, y, w, h = box
    if w <= 10.0 or h <= 10.0 or h > 118.0 or w > 280.0:
        return False
    asp = w / max(1.0, h)
    if asp > 6.5 or asp < 0.35:
        return False
    is_square_crest = 0.75 <= asp <= 1.32 and 22.0 <= w <= 118.0
    is_bookend = (slide_idx == 1) or (total_slides >= 2 and slide_idx == total_slides)
    in_tl = -12.0 <= y <= 68.0 and h <= 76.0 and x <= 190.0 and w <= 220.0
    in_tr = -12.0 <= y <= 68.0 and h <= 76.0 and x >= sw_pt - 250.0 and w <= 250.0
    in_bookend_top_band = is_bookend and (-16.0 <= y <= 96.0) and (14.0 <= w <= 280.0) and (14.0 <= h <= 76.0)
    in_top_any = (-16.0 <= y <= 96.0) and (14.0 <= w <= 280.0) and (14.0 <= h <= 76.0)
    in_sidebar_bl = is_square_crest and x <= 155.0 and y >= sh_pt - 168.0
    in_bookend_bot = is_bookend and y >= sh_pt - 86.0 and 28.0 <= w <= 260.0 and 20.0 <= h <= 76.0 and (x <= 240.0 or x >= sw_pt - 260.0)

    ln = el.tag.split("}")[-1]
    txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
    has_emblem_txt = bool(
        txt
        and (
            CORNER_PLACEHOLDER_LOGO_RE.search(txt)
            or CORNER_BRAND_RE.search(txt)
            or INSTITUTION_RE.search(txt)
            or CONTEST_OR_UNIV_EMBLEM_RE.search(txt)
            or MASTER_WATERMARK_RE.search(txt)
        )
    )
    if in_top_any and has_emblem_txt:
        return True
    if not (in_tl or in_tr or in_bookend_top_band or in_sidebar_bl or in_bookend_bot):
        return False
    if ln == "pic":
        return True
    if ln == "grpSp":
        if has_emblem_txt:
            return True
        if not txt and (len(el.findall(f".//{{{A_NS}}}custGeom")) >= 3 or el.find(f".//{{{P_NS}}}pic") is not None):
            return True
    return False


def _scrub_master_watermarks(
    zmap: dict[str, bytes],
    *,
    scrub_academic_corner_badges: bool = False,
    slide_size_pt: tuple[float, float] = (960.0, 540.0),
) -> int:
    scrubbed = 0
    sw_pt = slide_size_pt[0]
    for part_name, blob in list(zmap.items()):
        if not (
            (part_name.startswith("ppt/slideMasters/") or part_name.startswith("ppt/slideLayouts/"))
            and part_name.endswith(".xml")
        ):
            continue
        root = ET.fromstring(blob)
        sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            continue
        changed = False
        for sp in list(sp_tree.findall(f".//{{{P_NS}}}sp")):
            if sp.find(f".//{{{P_NS}}}ph") is not None:
                continue
            txt = "".join(t.text or "" for t in sp.findall(f".//{{{A_NS}}}t")).strip()
            if txt and MASTER_WATERMARK_RE.search(txt):
                parent = sp.getparent()
                if parent is not None:
                    parent.remove(sp)
                    scrubbed += 1
                    changed = True
        if scrub_academic_corner_badges:
            for _ln_m, el_m, bx_m in list(_iter_tree_world(sp_tree)):
                if _is_academic_corner_emblem(el_m, bx_m, sw_pt, slide_size_pt[1], slide_idx=1) and el_m.getparent() is not None:
                    el_m.getparent().remove(el_m)
                    scrubbed += 1
                    changed = True
            for ch_m in list(sp_tree):
                if ch_m.tag.split("}")[-1] == "grpSp":
                    xf = ch_m.find(f".//{{{A_NS}}}xfrm")
                    if xf is not None and xf.find(f"{{{A_NS}}}off") is not None and xf.find(f"{{{A_NS}}}ext") is not None:
                        off, ext = xf.find(f"{{{A_NS}}}off"), xf.find(f"{{{A_NS}}}ext")
                        bx_g = (
                            int(off.get("x", "0")) / EMU_PER_PT,
                            int(off.get("y", "0")) / EMU_PER_PT,
                            int(ext.get("cx", "0")) / EMU_PER_PT,
                            int(ext.get("cy", "0")) / EMU_PER_PT,
                        )
                        if _is_academic_corner_emblem(ch_m, bx_g, sw_pt, slide_size_pt[1], slide_idx=1):
                            sp_tree.remove(ch_m)
                            scrubbed += 1
                            changed = True
        if changed:
            zmap[part_name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    return scrubbed


def _extract_embedded_fonts(zmap: dict[str, bytes]) -> set[str]:
    """Return embedded font typefaces declared in `ppt/presentation.xml` backed by `.fntdata` parts."""
    has_fnt = any(n.endswith(".fntdata") for n in zmap)
    if not has_fnt or "ppt/presentation.xml" not in zmap:
        return set()
    pres = ET.fromstring(zmap["ppt/presentation.xml"])
    found: set[str] = set()
    for ef in pres.findall(f".//{{{P_NS}}}embeddedFont"):
        f_el = ef.find(f"{{{P_NS}}}font")
        if f_el is not None and f_el.get("typeface"):
            found.add(f_el.get("typeface", "").strip())
    return found


def normalize_package_fonts(
    zmap: dict[str, bytes],
    font_profile: dict[str, Any],
    embedded_fonts: Optional[set[str]] = None,
) -> int:
    """Normalize theme fontScheme and all remaining unverified fonts across slides, masters, layouts, and charts."""
    fp = _coerce_font_profile(font_profile)
    allowed = VERIFIED_WIN_FONTS | THEME_OR_SYMBOL_FONTS | (embedded_fonts or set())
    changed_parts = 0

    for part_name, blob in list(zmap.items()):
        if not part_name.endswith(".xml"):
            continue
        if part_name.startswith("ppt/theme/theme"):
            root = ET.fromstring(blob)
            touched = False
            for grp_tag, ea_k, lat_k in (
                ("majorFont", "display_ea", "display_latin"),
                ("minorFont", "body_ea", "body_latin"),
            ):
                grp = root.find(f".//{{{A_NS}}}{grp_tag}")
                if grp is None:
                    continue
                ea_val, lat_val = fp[ea_k], fp[lat_k]
                for tn, fv in (("latin", lat_val), ("ea", ea_val), ("cs", lat_val)):
                    el = grp.find(f"{{{A_NS}}}{tn}")
                    if el is not None:
                        el.set("typeface", fv)
                        touched = True
                for f_el in grp.findall(f"{{{A_NS}}}font"):
                    if f_el.get("script") in ("Hans", "Hant"):
                        f_el.set("typeface", ea_val)
                        touched = True
            if touched:
                zmap[part_name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                changed_parts += 1
        elif part_name.startswith((
            "ppt/slides/slide",
            "ppt/slideLayouts/slideLayout",
            "ppt/slideMasters/slideMaster",
            "ppt/charts/",
        )):
            root = ET.fromstring(blob)
            touched = False
            for tag_name in ("rPr", "defRPr", "endParaRPr"):
                for rpr in root.findall(f".//{{{A_NS}}}{tag_name}"):
                    ea_el = rpr.find(f"{{{A_NS}}}ea")
                    lat_el = rpr.find(f"{{{A_NS}}}latin")
                    cs_el = rpr.find(f"{{{A_NS}}}cs")
                    if ea_el is None and lat_el is None and cs_el is None:
                        continue
                    orig_ea = ea_el.get("typeface", "").strip() if ea_el is not None else ""
                    orig_lat = lat_el.get("typeface", "").strip() if lat_el is not None else ""
                    orig_any = orig_ea or orig_lat
                    if not orig_any or orig_any in THEME_OR_SYMBOL_FONTS:
                        continue
                    # Map alias names if any; replace unverified names with hierarchy-matched font
                    mapped_ea = _map_font_alias(orig_ea) if orig_ea else ""
                    mapped_lat = _map_font_alias(orig_lat) if orig_lat else ""
                    ea_ok = (not orig_ea) or (mapped_ea in allowed)
                    lat_ok = (not orig_lat) or (mapped_lat in allowed)
                    if ea_ok and lat_ok and mapped_ea == orig_ea and mapped_lat == orig_lat:
                        continue
                    sz_str = rpr.get("sz")
                    pt = int(sz_str) / 100.0 if sz_str and sz_str.isdigit() else 12.0
                    is_bold = rpr.get("b") in ("1", "true")
                    picked_ea, picked_lat = _pick_font_for_run(pt, is_bold, orig_any, fp)
                    final_ea = mapped_ea if (orig_ea and mapped_ea in allowed) else picked_ea
                    final_lat = mapped_lat if (orig_lat and mapped_lat in allowed) else picked_lat
                    _set_typeface(rpr, final_ea, final_lat)
                    touched = True
            if touched:
                zmap[part_name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                changed_parts += 1

    return changed_parts


def _hex_luminance(hex_val: str) -> Optional[float]:
    hx = (hex_val or "").strip().lstrip("#")
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", hx):
        return None
    r = int(hx[0:2], 16) / 255.0
    g = int(hx[2:4], 16) / 255.0
    b = int(hx[4:6], 16) / 255.0
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


_ECMA_PRESET_COLORS_LOWER: dict[str, str] = {
    "aliceblue": "F0F8FF", "antiquewhite": "FAEBD7", "aqua": "00FFFF", "aquamarine": "7FFFD4",
    "azure": "F0FFFF", "beige": "F5F5DC", "bisque": "FFE4C4", "black": "000000",
    "blanchedalmond": "FFEBCD", "blue": "0000FF", "blueviolet": "8A2BE2", "brown": "A52A2A",
    "burlywood": "DEB887", "cadetblue": "5F9EA0", "chartreuse": "7FFF00", "chocolate": "D2691E",
    "coral": "FF7F50", "cornflowerblue": "6495ED", "cornsilk": "FFF8DC", "crimson": "DC143C",
    "cyan": "00FFFF", "darkblue": "00008B", "darkcyan": "008B8B", "darkgoldenrod": "B8860B",
    "darkgray": "A9A9A9", "darkgreen": "006400", "darkgrey": "A9A9A9", "darkkhaki": "BDB76B",
    "darkmagenta": "8B008B", "darkolivegreen": "556B2F", "darkorange": "FF8C00", "darkorchid": "9932CC",
    "darkred": "8B0000", "darksalmon": "E9967A", "darkseagreen": "8FBC8F", "darkslateblue": "483D8B",
    "darkslategray": "2F4F4F", "darkslategrey": "2F4F4F", "darkturquoise": "00CED1", "darkviolet": "9400D3",
    "deeppink": "FF1493", "deepskyblue": "00BFFF", "dimgray": "696969", "dimgrey": "696969",
    "dkblue": "00008B", "dkcyan": "008B8B", "dkgoldenrod": "B8860B", "dkgray": "A9A9A9",
    "dkgreen": "006400", "dkgrey": "A9A9A9", "dkkhaki": "BDB76B", "dkmagenta": "8B008B",
    "dkolivegreen": "556B2F", "dkorange": "FF8C00", "dkorchid": "9932CC", "dkred": "8B0000",
    "dksalmon": "E9967A", "dkseagreen": "8FBC8F", "dkslateblue": "483D8B", "dkslategray": "2F4F4F",
    "dkslategrey": "2F4F4F", "dkturquoise": "00CED1", "dkviolet": "9400D3", "dodgerblue": "1E90FF",
    "firebrick": "B22222", "floralwhite": "FFFAF0", "forestgreen": "228B22", "fuchsia": "FF00FF",
    "gainsboro": "DCDCDC", "ghostwhite": "F8F8FF", "gold": "FFD700", "goldenrod": "DAA520",
    "gray": "808080", "green": "008000", "greenyellow": "ADFF2F", "grey": "808080",
    "honeydew": "F0FFF0", "hotpink": "FF69B4", "indianred": "CD5C5C", "indigo": "4B0082",
    "ivory": "FFFFF0", "khaki": "F0E68C", "lavender": "E6E6FA", "lavenderblush": "FFF0F5",
    "lawngreen": "7CFC00", "lemonchiffon": "FFFACD", "lightblue": "ADD8E6", "lightcoral": "F08080",
    "lightcyan": "E0FFFF", "lightgoldenrodyellow": "FAFAD2", "lightgray": "D3D3D3", "lightgreen": "90EE90",
    "lightgrey": "D3D3D3", "lightpink": "FFB6C1", "lightsalmon": "FFA07A", "lightseagreen": "20B2AA",
    "lightskyblue": "87CEFA", "lightslategray": "778899", "lightslategrey": "778899", "lightsteelblue": "B0C4DE",
    "lightyellow": "FFFFE0", "lime": "00FF00", "limegreen": "32CD32", "linen": "FAF0E6",
    "ltblue": "ADD8E6", "ltcoral": "F08080", "ltcyan": "E0FFFF", "ltgoldenrodyellow": "FAFAD2",
    "ltgray": "D3D3D3", "ltgreen": "90EE90", "ltgrey": "D3D3D3", "ltpink": "FFB6C1",
    "ltsalmon": "FFA07A", "ltseagreen": "20B2AA", "ltskyblue": "87CEFA", "ltslategray": "778899",
    "ltslategrey": "778899", "ltsteelblue": "B0C4DE", "ltyellow": "FFFFE0", "magenta": "FF00FF",
    "maroon": "800000", "medaquamarine": "66CDAA", "medblue": "0000CD", "mediumaquamarine": "66CDAA",
    "mediumblue": "0000CD", "mediumorchid": "BA55D3", "mediumpurple": "9370DB", "mediumseagreen": "3CB371",
    "mediumslateblue": "7B68EE", "mediumspringgreen": "00FA9A", "mediumturquoise": "48D1CC", "mediumvioletred": "C71585",
    "medorchid": "BA55D3", "medpurple": "9370DB", "medseagreen": "3CB371", "medslateblue": "7B68EE",
    "medspringgreen": "00FA9A", "medturquoise": "48D1CC", "medvioletred": "C71585", "midnightblue": "191970",
    "mintcream": "F5FFFA", "mistyrose": "FFE4E1", "moccasin": "FFE4B5", "navajowhite": "FFDEAD",
    "navy": "000080", "oldlace": "FDF5E6", "olive": "808000", "olivedrab": "6B8E23",
    "orange": "FFA500", "orangered": "FF4500", "orchid": "DA70D6", "palegoldenrod": "EEE8AA",
    "palegreen": "98FB98", "paleturquoise": "AFEEEE", "palevioletred": "DB7093", "papayawhip": "FFEFD5",
    "peachpuff": "FFDAB9", "peru": "CD853F", "pink": "FFC0CB", "plum": "DDA0DD",
    "powderblue": "B0E0E6", "purple": "800080", "red": "FF0000", "rosybrown": "BC8F8F",
    "royalblue": "4169E1", "saddlebrown": "8B4513", "salmon": "FA8072", "sandybrown": "F4A460",
    "seagreen": "2E8B57", "seashell": "FFF5EE", "sienna": "A0522D", "silver": "C0C0C0",
    "skyblue": "87CEEB", "slateblue": "6A5ACD", "slategray": "708090", "slategrey": "708090",
    "snow": "FFFAFA", "springgreen": "00FF7F", "steelblue": "4682B4", "tan": "D2B48C",
    "teal": "008080", "thistle": "D8BFD8", "tomato": "FF6347", "turquoise": "40E0D0",
    "violet": "EE82EE", "wheat": "F5DEB3", "white": "FFFFFF", "whitesmoke": "F5F5F5",
    "yellow": "FFFF00", "yellowgreen": "9ACD32",
}

_DEFAULT_OOXML_CLR_MAP: dict[str, str] = {
    "bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2",
    "accent1": "accent1", "accent2": "accent2", "accent3": "accent3",
    "accent4": "accent4", "accent5": "accent5", "accent6": "accent6",
    "hlink": "hlink", "folHlink": "folHlink",
}


def _box_inter_area(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
    ix = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    iy = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    if ix <= 0.0 or iy <= 0.0:
        return 0.0
    return ix * iy


def _parse_part_rmap(zmap: dict[str, bytes], owner_part: str) -> dict[str, str]:
    rp = _rels_path(owner_part)
    if rp not in zmap:
        return {}
    try:
        rels = ET.fromstring(zmap[rp])
    except Exception:
        return {}
    return {
        r.get("Id") or "": _resolve_rel(owner_part, r.get("Target", ""))
        for r in rels
        if r.get("TargetMode") != "External" and r.get("Id")
    }


def _find_related_part_by_suffix(zmap: dict[str, bytes], owner_part: str, suffix: str, rels_el: Optional[ET._Element] = None) -> str:
    if rels_el is None:
        rp = _rels_path(owner_part)
        if rp not in zmap:
            return ""
        try:
            rels_el = ET.fromstring(zmap[rp])
        except Exception:
            return ""
    for r in rels_el:
        if r.get("TargetMode") == "External":
            continue
        if (r.get("Type") or "").rstrip("/").endswith(suffix):
            tgt = _resolve_rel(owner_part, r.get("Target", ""))
            if tgt in zmap:
                return tgt
    return ""


class _SlideCascadeResolver:
    """Resolve DrawingML colors, fills, backgrounds, and text style inheritance across slide -> layout -> master -> theme."""

    def __init__(
        self,
        zmap: dict[str, bytes],
        slide_part: str,
        slide_root: ET._Element,
        slide_rels: ET._Element,
    ) -> None:
        self.zmap = zmap
        self.slide_part = slide_part
        self.slide_root = slide_root
        self.slide_rmap = {
            r.get("Id") or "": _resolve_rel(slide_part, r.get("Target", ""))
            for r in slide_rels
            if r.get("TargetMode") != "External" and r.get("Id")
        }
        self.layout_part = _find_related_part_by_suffix(zmap, slide_part, "/slideLayout", rels_el=slide_rels)
        self.layout_root = self._safe_xml(self.layout_part)
        self.layout_rmap = _parse_part_rmap(zmap, self.layout_part) if self.layout_part else {}

        self.master_part = _find_related_part_by_suffix(zmap, self.layout_part, "/slideMaster") if self.layout_part else ""
        if not self.master_part:
            masters = sorted(k for k in zmap if k.startswith("ppt/slideMasters/slideMaster") and k.endswith(".xml"))
            self.master_part = masters[0] if masters else ""
        self.master_root = self._safe_xml(self.master_part)
        self.master_rmap = _parse_part_rmap(zmap, self.master_part) if self.master_part else {}

        self.theme_part = _find_related_part_by_suffix(zmap, self.master_part, "/theme") if self.master_part else ""
        if not self.theme_part:
            themes = sorted(k for k in zmap if k.startswith("ppt/theme/theme") and k.endswith(".xml"))
            self.theme_part = themes[0] if themes else ""
        self.theme_root = self._safe_xml(self.theme_part)

        self.theme_ovr_part = (
            _find_related_part_by_suffix(zmap, slide_part, "/themeOverride", rels_el=slide_rels)
            or (_find_related_part_by_suffix(zmap, self.layout_part, "/themeOverride") if self.layout_part else "")
        )
        self.theme_ovr_root = self._safe_xml(self.theme_ovr_part)

        self.clr_map = self._build_clr_map()
        self.clr_scheme = self._build_clr_scheme()
        self.fill_styles, self.bg_fill_styles = self._build_fmt_fills()
        self.layout_phs = self._index_phs(self.layout_root)
        self.master_phs = self._index_phs(self.master_root)
        self.master_tx_styles = self.master_root.find(f"{{{P_NS}}}txStyles") if self.master_root is not None else None
        pres_root = self._safe_xml("ppt/presentation.xml")
        self.pres_default_tx = pres_root.find(f"{{{P_NS}}}defaultTextStyle") if pres_root is not None else None
        self._img_rgba_cache: dict[str, Optional[np.ndarray]] = {}
        self._img_is_flare_cache: dict[str, bool] = {}

    def _safe_xml(self, part_name: str) -> Optional[ET._Element]:
        if not part_name or part_name not in self.zmap:
            return None
        try:
            return ET.fromstring(self.zmap[part_name])
        except Exception:
            return None

    def _build_clr_map(self) -> dict[str, str]:
        cmap = dict(_DEFAULT_OOXML_CLR_MAP)
        if self.master_root is not None:
            cm = self.master_root.find(f"{{{P_NS}}}clrMap")
            if cm is None:
                cm = self.master_root.find(f".//{{{A_NS}}}clrMap")
            if cm is not None:
                for k, v in cm.attrib.items():
                    if v:
                        cmap[k] = v
        for rt in (self.layout_root, self.slide_root):
            if rt is None:
                continue
            ovr = rt.find(f"{{{P_NS}}}clrMapOvr")
            if ovr is not None:
                custom = ovr.find(f"{{{A_NS}}}overrideClrMapping")
                if custom is not None:
                    for k, v in custom.attrib.items():
                        if v:
                            cmap[k] = v
            direct_cm = rt.find(f"{{{P_NS}}}clrMap")
            if direct_cm is None:
                direct_cm = rt.find(f"{{{A_NS}}}clrMap")
            if direct_cm is not None:
                for k, v in direct_cm.attrib.items():
                    if v:
                        cmap[k] = v
        return cmap

    def _raw_base_hex(self, clr_el: ET._Element) -> Optional[str]:
        ln = clr_el.tag.split("}")[-1]
        if ln == "srgbClr":
            v = (clr_el.get("val") or "").strip().lstrip("#")
            return v.upper() if re.fullmatch(r"[0-9A-Fa-f]{6}", v) else None
        if ln == "prstClr":
            v = (clr_el.get("val") or "").strip().lower()
            return _ECMA_PRESET_COLORS_LOWER.get(v)
        if ln == "sysClr":
            last = (clr_el.get("lastClr") or "").strip().lstrip("#")
            if re.fullmatch(r"[0-9A-Fa-f]{6}", last):
                return last.upper()
            sv = (clr_el.get("val") or "").strip().lower()
            if any(k in sv for k in ("text", "frame", "shadow", "dk")):
                return "000000"
            if any(k in sv for k in ("window", "menu", "btnhighlight", "3dlight", "scrollbar")):
                return "FFFFFF"
            return "000000"
        if ln == "scrgbClr":
            def _pct_ch(attr_k: str) -> int:
                raw_v = (clr_el.get(attr_k) or "0").strip().rstrip("%")
                try:
                    fv = float(raw_v)
                    if "%" in (clr_el.get(attr_k) or ""):
                        return max(0, min(255, int(round(fv * 2.55))))
                    return max(0, min(255, int(round((fv / 100000.0) * 255.0))))
                except ValueError:
                    return 0
            return f"{_pct_ch('r'):02X}{_pct_ch('g'):02X}{_pct_ch('b'):02X}"
        return None

    def _build_clr_scheme(self) -> dict[str, str]:
        scheme: dict[str, str] = {
            "dk1": "000000", "lt1": "FFFFFF", "dk2": "1F2937", "lt2": "F3F4F6",
            "accent1": "1E3A8A", "accent2": "0284C7", "accent3": "D97706",
            "accent4": "DC2626", "accent5": "7C3AED", "accent6": "059669",
            "hlink": "2563EB", "folHlink": "7C3AED",
        }
        cs = None
        if self.theme_ovr_root is not None:
            cs = self.theme_ovr_root.find(f".//{{{A_NS}}}clrScheme")
        if cs is None and self.theme_root is not None:
            cs = self.theme_root.find(f".//{{{A_NS}}}clrScheme")
        if cs is None:
            return scheme
        for slot_el in cs:
            if not isinstance(slot_el.tag, str):
                continue
            slot_name = slot_el.tag.split("}")[-1]
            for c0 in slot_el:
                if isinstance(c0.tag, str):
                    base = self._raw_base_hex(c0)
                    if base:
                        eff_hex, _ = apply_color_transforms(base, list(c0))
                        scheme[slot_name] = eff_hex
                    break
        return scheme

    def _build_fmt_fills(self) -> tuple[list[ET._Element], list[ET._Element]]:
        fills: list[ET._Element] = []
        bg_fills: list[ET._Element] = []
        if self.theme_root is None:
            return fills, bg_fills
        fmt = self.theme_root.find(f".//{{{A_NS}}}fmtScheme")
        if fmt is None:
            return fills, bg_fills
        fs_el = fmt.find(f"{{{A_NS}}}fillStyleLst")
        if fs_el is not None:
            fills.extend([ch for ch in fs_el if isinstance(ch.tag, str)])
        bfs_el = fmt.find(f"{{{A_NS}}}bgFillStyleLst")
        if bfs_el is not None:
            bg_fills.extend([ch for ch in bfs_el if isinstance(ch.tag, str)])
        return fills, bg_fills

    def _index_phs(self, root: Optional[ET._Element]) -> dict[tuple[str, str], ET._Element]:
        out: dict[tuple[str, str], ET._Element] = {}
        if root is None:
            return out
        for sp in root.findall(f".//{{{P_NS}}}sp"):
            ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
            if ph is not None:
                pt, pi = ph.get("type", "obj"), ph.get("idx", "0")
                out[(pt, pi)] = sp
                out.setdefault((pt, "*"), sp)
                out.setdefault(("*", pi), sp)
        return out

    def match_placeholders(self, sp_el: ET._Element) -> tuple[Optional[ET._Element], Optional[ET._Element], str]:
        ph = sp_el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
        if ph is None:
            return (None, None, "")
        pt, pi = ph.get("type", "obj"), ph.get("idx", "0")
        l_sp = self.layout_phs.get((pt, pi))
        if l_sp is None:
            l_sp = self.layout_phs.get(("*", pi))
        if l_sp is None:
            l_sp = self.layout_phs.get((pt, "*"))
        m_sp = self.master_phs.get((pt, pi))
        if m_sp is None:
            m_sp = self.master_phs.get(("*", pi))
        if m_sp is None:
            m_sp = self.master_phs.get((pt, "*"))
        return (l_sp, m_sp, pt)

    def resolve_token(self, token: str, ph_hex: Optional[str] = None) -> Optional[str]:
        tok = (token or "").strip()
        if not tok:
            return None
        if tok == "phClr":
            return ph_hex or self.clr_scheme.get(self.clr_map.get("accent1", "accent1"))
        mapped = self.clr_map.get(tok, tok)
        return self.clr_scheme.get(mapped) or self.clr_scheme.get(tok)

    def resolve_color_container(self, container: Optional[ET._Element], ph_hex: Optional[str] = None) -> Optional[tuple[str, float]]:
        if container is None:
            return None
        for ch in container:
            if not isinstance(ch.tag, str):
                continue
            ln = ch.tag.split("}")[-1]
            base: Optional[str] = None
            if ln == "schemeClr":
                base = self.resolve_token(ch.get("val", ""), ph_hex=ph_hex)
            elif ln in ("srgbClr", "prstClr", "sysClr", "scrgbClr"):
                base = self._raw_base_hex(ch)
            if base:
                return apply_color_transforms(base, list(ch))
        return None

    def _get_cached_rgba(self, media_part: str) -> tuple[Optional[np.ndarray], bool]:
        if media_part in self._img_rgba_cache:
            return self._img_rgba_cache[media_part], self._img_is_flare_cache.get(media_part, False)
        blob = self.zmap.get(media_part)
        if not blob:
            self._img_rgba_cache[media_part] = None
            self._img_is_flare_cache[media_part] = False
            return None, False
        try:
            with Image.open(io.BytesIO(blob)) as im:
                iw, ih = im.size
                rgba = im.convert("RGBA").resize((min(192, max(4, iw)), min(144, max(4, ih))), Image.Resampling.BILINEAR)
                arr = np.asarray(rgba, dtype=np.float32)
                has_alpha = im.mode in ("RGBA", "LA", "PA") or "transparency" in im.info
                a_ch = arr[..., 3]
                alpha_frac = float((a_ch < 240).mean()) if has_alpha else 0.0
                rgb = arr[..., :3]
                gx = np.abs(np.diff(rgb, axis=1))
                gy = np.abs(np.diff(rgb, axis=0))
                vm_x = (a_ch[:, :-1] >= 40) & (a_ch[:, 1:] >= 40)
                vm_y = (a_ch[:-1, :] >= 40) & (a_ch[1:, :] >= 40)
                grad_vis = float(0.5 * ((gx[vm_x].mean() if vm_x.any() else 0.0) + (gy[vm_y].mean() if vm_y.any() else 0.0)))
                low_mp = media_part.lower()
                is_flare = bool(
                    any(tok in low_mp for tok in ("hud_flare", "flare_", "chflr_"))
                    or (alpha_frac >= 0.88 and grad_vis < 1.35)
                )
                self._img_rgba_cache[media_part] = arr
                self._img_is_flare_cache[media_part] = is_flare
                return arr, is_flare
        except Exception:
            self._img_rgba_cache[media_part] = None
            self._img_is_flare_cache[media_part] = False
            return None, False

    def sample_blip_crop_fill(
        self,
        el_or_bf: ET._Element,
        src_box: tuple[float, float, float, float],
        target_box: tuple[float, float, float, float],
        rmap: dict[str, str],
    ) -> Optional[tuple[str, float]]:
        for nv in el_or_bf.findall(f".//{{{P_NS}}}cNvPr"):
            nm = (nv.get("name") or "").lower()
            if any(tok in nm for tok in ("hud_flare", "hero_top_flare", "hero_bot_flare", "hud_hdr_flare", "chflr_")):
                return None
        if el_or_bf.tag.split("}")[-1] == "blipFill":
            bf = el_or_bf
        else:
            bf = el_or_bf.find(f"{{{P_NS}}}blipFill")
            if bf is None:
                bf = el_or_bf.find(f".//{{{A_NS}}}blipFill")
        if bf is None:
            return None
        blip = bf.find(f".//{{{A_NS}}}blip")
        if blip is None:
            return None
        mp = rmap.get(blip.get(f"{{{R_NS}}}embed", ""), "")
        if not mp:
            return None
        arr, is_flare = self._get_cached_rgba(mp)
        if arr is None or is_flare:
            return None

        hh, ww = arr.shape[:2]
        sr = bf.find(f"{{{A_NS}}}srcRect")
        sl_f, st_f, sr_f, sb_f = 0.0, 0.0, 0.0, 0.0
        if sr is not None:
            for k_sr, attr_sr in (("l", "l"), ("t", "t"), ("r", "r"), ("b", "b")):
                rv = sr.get(attr_sr) or "0"
                if rv.lstrip("-").isdigit():
                    val_f = max(0.0, min(0.90, int(rv) / 100000.0))
                    if k_sr == "l":
                        sl_f = val_f
                    elif k_sr == "t":
                        st_f = val_f
                    elif k_sr == "r":
                        sr_f = val_f
                    else:
                        sb_f = val_f

        px, py, pw, ph = src_box
        tx, ty, tw, th = target_box
        ix0, iy0 = max(px, tx), max(py, ty)
        ix1, iy1 = min(px + pw, tx + tw), min(py + ph, ty + th)
        if ix1 <= ix0 or iy1 <= iy0 or pw <= 0.5 or ph <= 0.5:
            u0, u1, v0, v1 = 0.25, 0.75, 0.25, 0.75
        else:
            ru0 = max(0.0, min(1.0, (ix0 - px) / pw))
            ru1 = max(0.0, min(1.0, (ix1 - px) / pw))
            rv0 = max(0.0, min(1.0, (iy0 - py) / ph))
            rv1 = max(0.0, min(1.0, (iy1 - py) / ph))
            span_u = max(0.02, 1.0 - sl_f - sr_f)
            span_v = max(0.02, 1.0 - st_f - sb_f)
            u0, u1 = sl_f + ru0 * span_u, sl_f + ru1 * span_u
            v0, v1 = st_f + rv0 * span_v, st_f + rv1 * span_v

        x0_i = max(0, min(ww - 1, int(math.floor(u0 * ww))))
        x1_i = max(x0_i + 1, min(ww, int(math.ceil(u1 * ww))))
        y0_i = max(0, min(hh - 1, int(math.floor(v0 * hh))))
        y1_i = max(y0_i + 1, min(hh, int(math.ceil(v1 * hh))))
        patch = arr[y0_i:y1_i, x0_i:x1_i]
        if patch.size == 0:
            return None

        alpha_mul = 1.0
        amf = blip.find(f"{{{A_NS}}}alphaModFix")
        if amf is not None and (amf.get("amt") or "").isdigit():
            alpha_mul = max(0.0, min(1.0, int(amf.get("amt", "100000")) / 100000.0))
        mean_alpha = float((patch[..., 3].mean() / 255.0) * alpha_mul)
        if mean_alpha < 0.22:
            return None
        vis_m = patch[..., 3] >= 28.0
        if not vis_m.any():
            return None
        vis_rgb = patch[..., :3][vis_m]
        weights = patch[..., 3][vis_m] / 255.0
        w_sum = max(1e-6, float(weights.sum()))
        rm = float((vis_rgb[:, 0] * weights).sum() / w_sum)
        gm = float((vis_rgb[:, 1] * weights).sum() / w_sum)
        bm = float((vis_rgb[:, 2] * weights).sum() / w_sum)

        lum_mod = blip.find(f"{{{A_NS}}}lum")
        if lum_mod is not None:
            brt_s = (lum_mod.get("brt") or "0").lstrip("+")
            if brt_s.lstrip("-").isdigit():
                brt = int(brt_s) / 100000.0
                if brt > 0:
                    rm = rm + (255.0 - rm) * brt
                    gm = gm + (255.0 - gm) * brt
                    bm = bm + (255.0 - bm) * brt
                elif brt < 0:
                    rm, gm, bm = rm * (1.0 + brt), gm * (1.0 + brt), bm * (1.0 + brt)

        hx = f"{max(0, min(255, round(rm))):02X}{max(0, min(255, round(gm))):02X}{max(0, min(255, round(bm))):02X}"
        return (hx, mean_alpha)

    def resolve_fill_node(
        self,
        fill_node: ET._Element,
        src_box: tuple[float, float, float, float],
        target_box: tuple[float, float, float, float],
        rmap: dict[str, str],
        ph_hex: Optional[str] = None,
    ) -> Optional[tuple[str, float]]:
        ftag = fill_node.tag.split("}")[-1]
        if ftag == "noFill":
            return ("FFFFFF", 0.0)
        if ftag == "solidFill":
            return self.resolve_color_container(fill_node, ph_hex=ph_hex)
        if ftag == "gradFill":
            stops: list[tuple[int, str, float]] = []
            for gs in fill_node.findall(f"./{{{A_NS}}}gsLst/{{{A_NS}}}gs"):
                c = self.resolve_color_container(gs, ph_hex=ph_hex)
                if c is not None:
                    pos_s = gs.get("pos") or "0"
                    pos_v = int(pos_s) if pos_s.lstrip("-").isdigit() else 0
                    stops.append((max(0, min(100000, pos_v)), c[0], c[1]))
            if not stops:
                return None
            stops.sort(key=lambda it: it[0])
            lin = fill_node.find(f"{{{A_NS}}}lin")
            if lin is not None and len(stops) >= 2 and src_box[2] > 1.0 and src_box[3] > 1.0:
                ang_s = lin.get("ang") or "0"
                ang_deg = (int(ang_s) / 60000.0) if ang_s.lstrip("-").isdigit() else 0.0
                rad = math.radians(ang_deg)
                tcx = target_box[0] + target_box[2] * 0.5
                tcy = target_box[1] + target_box[3] * 0.5
                u = max(0.0, min(1.0, (tcx - src_box[0]) / src_box[2]))
                v = max(0.0, min(1.0, (tcy - src_box[1]) / src_box[3]))
                proj = max(0.0, min(1.0, 0.5 + (u - 0.5) * math.cos(rad) + (v - 0.5) * math.sin(rad)))
                p_val = proj * 100000.0
                if p_val <= stops[0][0]:
                    return (stops[0][1], stops[0][2])
                if p_val >= stops[-1][0]:
                    return (stops[-1][1], stops[-1][2])
                for i_st in range(len(stops) - 1):
                    p0, h0, a0 = stops[i_st]
                    p1, h1, a1 = stops[i_st + 1]
                    if p0 <= p_val <= p1:
                        t_f = (p_val - p0) / max(1.0, float(p1 - p0))
                        r_i = round(int(h0[0:2], 16) * (1.0 - t_f) + int(h1[0:2], 16) * t_f)
                        g_i = round(int(h0[2:4], 16) * (1.0 - t_f) + int(h1[2:4], 16) * t_f)
                        b_i = round(int(h0[4:6], 16) * (1.0 - t_f) + int(h1[4:6], 16) * t_f)
                        a_i = a0 * (1.0 - t_f) + a1 * t_f
                        return (f"{max(0, min(255, r_i)):02X}{max(0, min(255, g_i)):02X}{max(0, min(255, b_i)):02X}", a_i)
            r_m = round(sum(int(h[0:2], 16) for _, h, _ in stops) / len(stops))
            g_m = round(sum(int(h[2:4], 16) for _, h, _ in stops) / len(stops))
            b_m = round(sum(int(h[4:6], 16) for _, h, _ in stops) / len(stops))
            a_m = sum(a for _, _, a in stops) / len(stops)
            return (f"{r_m:02X}{g_m:02X}{b_m:02X}", a_m)
        if ftag == "blipFill":
            return self.sample_blip_crop_fill(fill_node, src_box, target_box, rmap)
        if ftag == "pattFill":
            fg = self.resolve_color_container(fill_node.find(f"{{{A_NS}}}fgClr"), ph_hex=ph_hex)
            bg = self.resolve_color_container(fill_node.find(f"{{{A_NS}}}bgClr"), ph_hex=ph_hex)
            if fg and bg:
                return (composite_over_hex(fg[0], bg[0], 0.35), max(fg[1], bg[1]))
            return bg or fg
        return None

    def resolve_shape_or_group_fill(
        self,
        el: ET._Element,
        el_box: tuple[float, float, float, float],
        target_box: tuple[float, float, float, float],
        rmap: dict[str, str],
    ) -> Optional[tuple[str, float]]:
        ln = el.tag.split("}")[-1]
        if ln == "pic":
            return self.sample_blip_crop_fill(el, el_box, target_box, rmap)
        pr = el.find(f"{{{P_NS}}}grpSpPr") if ln == "grpSp" else el.find(f"{{{P_NS}}}spPr")
        has_explicit_fill = False
        if pr is not None:
            for ch in pr:
                if not isinstance(ch.tag, str):
                    continue
                ft = ch.tag.split("}")[-1]
                if ft == "noFill":
                    return None
                if ft == "grpFill":
                    anc = el.getparent()
                    while anc is not None:
                        if anc.tag.split("}")[-1] == "grpSp":
                            gf_res = self.resolve_shape_or_group_fill(anc, el_box, target_box, rmap)
                            if gf_res is not None:
                                return gf_res
                        anc = anc.getparent()
                    return None
                if ft in ("solidFill", "gradFill", "blipFill", "pattFill"):
                    has_explicit_fill = True
                    res = self.resolve_fill_node(ch, el_box, target_box, rmap)
                    if res is not None and res[1] > 0.05:
                        return res
                    return None

        if not has_explicit_fill and ln == "sp":
            fill_ref = el.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef")
            if fill_ref is not None:
                idx_s = fill_ref.get("idx") or "0"
                idx_i = int(idx_s) if idx_s.isdigit() else 0
                if idx_i > 0:
                    ref_c = self.resolve_color_container(fill_ref)
                    ph_h = ref_c[0] if ref_c is not None else None
                    tpl = (
                        self.fill_styles[idx_i - 1]
                        if 1 <= idx_i <= len(self.fill_styles)
                        else (
                            self.bg_fill_styles[idx_i - 1001]
                            if idx_i >= 1001 and (idx_i - 1001) < len(self.bg_fill_styles)
                            else None
                        )
                    )
                    if tpl is not None:
                        res = self.resolve_fill_node(tpl, el_box, target_box, rmap, ph_hex=ph_h)
                        if res is not None:
                            eff_a = res[1] * (ref_c[1] if ref_c is not None else 1.0)
                            if eff_a > 0.05:
                                return (res[0], eff_a)
                    elif ref_c is not None and ref_c[1] > 0.05:
                        return ref_c

            l_ph, m_ph, _ = self.match_placeholders(el)
            for donor_ph, donor_rmap in ((l_ph, self.layout_rmap), (m_ph, self.master_rmap)):
                if donor_ph is not None:
                    d_res = self.resolve_shape_or_group_fill(donor_ph, el_box, target_box, donor_rmap)
                    if d_res is not None:
                        return d_res
        return None

    def resolve_part_bg(
        self,
        part_root: Optional[ET._Element],
        rmap: dict[str, str],
        slide_box: tuple[float, float, float, float],
        target_box: tuple[float, float, float, float],
    ) -> Optional[tuple[str, float]]:
        if part_root is None:
            return None
        bg_el = part_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg")
        if bg_el is None:
            return None
        bg_pr = bg_el.find(f"{{{P_NS}}}bgPr")
        if bg_pr is not None:
            for ch in bg_pr:
                if not isinstance(ch.tag, str):
                    continue
                ft = ch.tag.split("}")[-1]
                if ft in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill"):
                    res = self.resolve_fill_node(ch, slide_box, target_box, rmap)
                    if res is not None and res[1] > 0.05:
                        return res
                    return None
        bg_ref = bg_el.find(f"{{{P_NS}}}bgRef")
        if bg_ref is not None:
            idx_s = bg_ref.get("idx") or "0"
            idx_i = int(idx_s) if idx_s.isdigit() else 0
            ref_c = self.resolve_color_container(bg_ref)
            ph_h = ref_c[0] if ref_c is not None else None
            if idx_i > 0:
                tpl = (
                    self.fill_styles[idx_i - 1]
                    if 1 <= idx_i <= len(self.fill_styles)
                    else (
                        self.bg_fill_styles[idx_i - 1001]
                        if idx_i >= 1001 and (idx_i - 1001) < len(self.bg_fill_styles)
                        else None
                    )
                )
                if tpl is not None:
                    res = self.resolve_fill_node(tpl, slide_box, target_box, rmap, ph_hex=ph_h)
                    if res is not None and res[1] > 0.05:
                        return (res[0], res[1] * (ref_c[1] if ref_c is not None else 1.0))
                if ref_c is not None and ref_c[1] > 0.05:
                    return ref_c
        return None

    def resolve_rpr_fill(self, rpr: Optional[ET._Element]) -> Optional[tuple[str, float]]:
        if rpr is None:
            return None
        if rpr.find(f"{{{A_NS}}}noFill") is not None:
            return ("FFFFFF", 0.0)
        sf = rpr.find(f"{{{A_NS}}}solidFill")
        if sf is not None:
            return self.resolve_color_container(sf)
        gf = rpr.find(f"{{{A_NS}}}gradFill")
        if gf is not None:
            return self.resolve_fill_node(gf, (0.0, 0.0, 100.0, 30.0), (0.0, 0.0, 100.0, 30.0), self.slide_rmap)
        return None

    def _find_lst_def_rpr(self, lst_el: Optional[ET._Element], lvl: int) -> Optional[ET._Element]:
        if lst_el is None:
            return None
        lvl_clamped = max(0, min(8, lvl))
        for tag_try in (f"lvl{lvl_clamped + 1}pPr", "lvl1pPr", "defPPr"):
            dr = lst_el.find(f"{{{A_NS}}}{tag_try}/{{{A_NS}}}defRPr")
            if dr is not None:
                return dr
        return None

    def resolve_run_color_and_pt(
        self,
        sp_el: ET._Element,
        p_el: ET._Element,
        r_el: ET._Element,
    ) -> tuple[str, float, float]:
        ppr = p_el.find(f"{{{A_NS}}}pPr")
        lvl_s = (ppr.get("lvl") or "0") if ppr is not None else "0"
        lvl = int(lvl_s) if lvl_s.isdigit() else 0
        rpr = r_el.find(f"{{{A_NS}}}rPr")
        tx_body = sp_el.find(f"{{{P_NS}}}txBody")
        lst_style = tx_body.find(f"{{{A_NS}}}lstStyle") if tx_body is not None else None
        l_ph, m_ph, ph_type = self.match_placeholders(sp_el)

        master_style_node: Optional[ET._Element] = None
        if self.master_tx_styles is not None:
            if ph_type in ("title", "ctrTitle"):
                master_style_node = self.master_tx_styles.find(f"{{{P_NS}}}titleStyle")
            elif ph_type in ("body", "subTitle", "obj"):
                master_style_node = self.master_tx_styles.find(f"{{{P_NS}}}bodyStyle")
            else:
                master_style_node = self.master_tx_styles.find(f"{{{P_NS}}}otherStyle")

        rpr_chain: list[Optional[ET._Element]] = [
            rpr,
            ppr.find(f"{{{A_NS}}}defRPr") if ppr is not None else None,
            self._find_lst_def_rpr(lst_style, lvl),
        ]
        for donor_ph in (l_ph, m_ph):
            if donor_ph is not None:
                d_tb = donor_ph.find(f"{{{P_NS}}}txBody")
                if d_tb is not None:
                    rpr_chain.append(self._find_lst_def_rpr(d_tb.find(f"{{{A_NS}}}lstStyle"), lvl))
                    rpr_chain.append(d_tb.find(f"{{{A_NS}}}p/{{{A_NS}}}pPr/{{{A_NS}}}defRPr"))
        rpr_chain.append(self._find_lst_def_rpr(master_style_node, lvl))
        rpr_chain.append(self._find_lst_def_rpr(self.pres_default_tx, lvl))

        # Resolve effective font size in points
        eff_pt: Optional[float] = None
        for cand_rpr in rpr_chain:
            if cand_rpr is not None:
                sz_s = cand_rpr.get("sz") or ""
                if sz_s.isdigit() and int(sz_s) > 0:
                    eff_pt = int(sz_s) / 100.0
                    break
        if eff_pt is None:
            eff_pt = 24.0 if ph_type in ("title", "ctrTitle") else 14.0

        # Resolve effective text run color
        for idx_c, cand_rpr in enumerate(rpr_chain):
            c_res = self.resolve_rpr_fill(cand_rpr)
            if c_res is not None:
                return (c_res[0], c_res[1], eff_pt)
            # Shape <p:style>/<a:fontRef> sits right after shape's own lstStyle before layout/master placeholders
            if idx_c == 2:
                f_ref = sp_el.find(f"{{{P_NS}}}style/{{{A_NS}}}fontRef")
                f_clr = self.resolve_color_container(f_ref)
                if f_clr is not None:
                    return (f_clr[0], f_clr[1], eff_pt)

        for donor_ph in (l_ph, m_ph):
            if donor_ph is not None:
                df_clr = self.resolve_color_container(donor_ph.find(f"{{{P_NS}}}style/{{{A_NS}}}fontRef"))
                if df_clr is not None:
                    return (df_clr[0], df_clr[1], eff_pt)

        tx1_hex = self.resolve_token("tx1") or "000000"
        return (tx1_hex, 1.0, eff_pt)


def _collect_visual_layers_world(
    parent_el: Optional[ET._Element],
    *,
    skip_placeholders: bool = False,
    tx: float = 0.0,
    ty: float = 0.0,
    sx: float = 1.0,
    sy: float = 1.0,
) -> list[tuple[str, ET._Element, tuple[float, float, float, float]]]:
    """Collect `('grpSp'|'sp'|'pic', el, world_box)` in exact bottom-to-top painting order."""
    out: list[tuple[str, ET._Element, tuple[float, float, float, float]]] = []
    if parent_el is None:
        return out
    for ch in parent_el:
        if not isinstance(ch.tag, str):
            continue
        ln = ch.tag.split("}")[-1]
        if ln in ("nvGrpSpPr", "grpSpPr", "extLst"):
            continue
        if skip_placeholders and ch.find(f".//{{{P_NS}}}ph") is not None:
            continue
        xf = (
            ch.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
            if ln == "grpSp"
            else (ch.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm") if ln != "graphicFrame" else ch.find(f"{{{P_NS}}}xfrm"))
        )
        if xf is not None and xf.find(f"{{{A_NS}}}off") is not None and xf.find(f"{{{A_NS}}}ext") is not None:
            off_el = xf.find(f"{{{A_NS}}}off")
            ext_el = xf.find(f"{{{A_NS}}}ext")
            bx = (
                round(tx + (int(off_el.get("x", "0") or 0) / EMU_PER_PT) * sx, 1),
                round(ty + (int(off_el.get("y", "0") or 0) / EMU_PER_PT) * sy, 1),
                round((int(ext_el.get("cx", "0") or 0) / EMU_PER_PT) * sx, 1),
                round((int(ext_el.get("cy", "0") or 0) / EMU_PER_PT) * sy, 1),
            )
        else:
            bx = (round(tx, 1), round(ty, 1), 0.0, 0.0)

        if ln == "grpSp":
            if bx[2] > 0.5 and bx[3] > 0.5:
                out.append(("grpSp", ch, bx))
            ch_tx, ch_ty, ch_sx, ch_sy = bx[0], bx[1], sx, sy
            if xf is not None:
                cext = xf.find(f"{{{A_NS}}}chExt")
                coff = xf.find(f"{{{A_NS}}}chOff")
                ext_g = xf.find(f"{{{A_NS}}}ext")
                if ext_g is not None and cext is not None:
                    ew, eh = int(ext_g.get("cx", "0") or 0), int(ext_g.get("cy", "0") or 0)
                    cw, ch_h = int(cext.get("cx", "0") or 0), int(cext.get("cy", "0") or 0)
                    if cw > 0:
                        ch_sx = sx * (ew / float(cw))
                    if ch_h > 0:
                        ch_sy = sy * (eh / float(ch_h))
                if coff is not None:
                    ch_tx = bx[0] - (int(coff.get("x", "0") or 0) / EMU_PER_PT) * ch_sx
                    ch_ty = bx[1] - (int(coff.get("y", "0") or 0) / EMU_PER_PT) * ch_sy
            out.extend(
                _collect_visual_layers_world(
                    ch,
                    skip_placeholders=skip_placeholders,
                    tx=ch_tx,
                    ty=ch_ty,
                    sx=ch_sx,
                    sy=ch_sy,
                )
            )
        elif ln in ("sp", "pic"):
            out.append((ln, ch, bx))
    return out


def _pick_dark_heading_ink(pal_for_slide: Any) -> str:
    """Return a high-contrast dark primary hex from `pal_for_slide` guaranteed to have `_hex_luminance <= 0.22`."""
    raw_pri = clamp_hex(getattr(pal_for_slide, "primary", "1E3A8A"), "1E3A8A")
    lum0 = _hex_luminance(raw_pri)
    if lum0 is not None and lum0 <= 0.22:
        return raw_pri
    l0, c0, h0 = hex_to_oklch(raw_pri)
    eff_c = min(0.16, max(0.04, c0) if c0 >= 0.025 else c0)
    for l_try in (0.40, 0.37, 0.34, 0.31, 0.28, 0.25, 0.22):
        cand = oklch_to_hex(min(l0, l_try), eff_c, h0)
        c_lum = _hex_luminance(cand)
        if c_lum is not None and c_lum <= 0.215:
            return cand
    return "1E293B"


def _set_explicit_rpr_srgb(rpr: ET._Element, hex_rgb: str) -> None:
    hx = hex_rgb.strip().lstrip("#").upper()
    for f_tag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        old = rpr.find(f"{{{A_NS}}}{f_tag}")
        if old is not None:
            rpr.remove(old)
    sf = ET.Element(f"{{{A_NS}}}solidFill")
    ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hx)
    ins_pos = 1 if rpr.find(f"{{{A_NS}}}ln") is not None else 0
    rpr.insert(ins_pos, sf)


def _heal_slide_local_text_contrast(
    zmap: dict[str, bytes],
    slide_part: str,
    sl_root: ET._Element,
    sl_rels: ET._Element,
    slide_size_pt: tuple[float, float],
    pal_for_slide: Any,
) -> int:
    """Resolve true local background luminance under every kept `<p:sp>` and self-heal unreadable light-on-light / dark-on-dark runs."""
    sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if sp_tree is None:
        return 0

    resolver = _SlideCascadeResolver(zmap, slide_part, sl_root, sl_rels)
    sw_pt, sh_pt = max(1.0, float(slide_size_pt[0])), max(1.0, float(slide_size_pt[1]))
    slide_box = (0.0, 0.0, sw_pt, sh_pt)
    slide_area = sw_pt * sh_pt

    slide_layers = _collect_visual_layers_world(sp_tree, skip_placeholders=False)
    show_master_on_slide = (sl_root.get("showMasterSp") or "1").strip().lower() not in ("0", "false")
    layout_sp_tree = resolver.layout_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree") if resolver.layout_root is not None else None
    layout_layers = _collect_visual_layers_world(layout_sp_tree, skip_placeholders=True) if show_master_on_slide else []
    show_master_on_layout = (
        show_master_on_slide
        and (resolver.layout_root is None or (resolver.layout_root.get("showMasterSp") or "1").strip().lower() not in ("0", "false"))
    )
    master_sp_tree = resolver.master_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree") if resolver.master_root is not None else None
    master_layers = _collect_visual_layers_world(master_sp_tree, skip_placeholders=True) if show_master_on_layout else []

    dark_heading_hex = _pick_dark_heading_ink(pal_for_slide)
    dark_body_hex = "1E293B"
    bright_light_hex = "F8FAFC"
    healed_runs = 0

    for idx_layer, (ln_kind, target_sp, raw_box) in enumerate(slide_layers):
        if ln_kind != "sp":
            continue
        tx_body = target_sp.find(f"{{{P_NS}}}txBody")
        if tx_body is None:
            continue
        if not any((t.text or "").strip() for t in tx_body.findall(f".//{{{A_NS}}}t")):
            continue

        t_box = raw_box
        if t_box[2] <= 0.5 or t_box[3] <= 0.5:
            l_ph_b, m_ph_b, _ = resolver.match_placeholders(target_sp)
            for d_ph in (l_ph_b, m_ph_b):
                if d_ph is not None:
                    d_xf = d_ph.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
                    if d_xf is not None and d_xf.find(f"{{{A_NS}}}off") is not None and d_xf.find(f"{{{A_NS}}}ext") is not None:
                        t_box = (
                            int(d_xf.find(f"{{{A_NS}}}off").get("x", "0") or 0) / EMU_PER_PT,
                            int(d_xf.find(f"{{{A_NS}}}off").get("y", "0") or 0) / EMU_PER_PT,
                            int(d_xf.find(f"{{{A_NS}}}ext").get("cx", "0") or 0) / EMU_PER_PT,
                            int(d_xf.find(f"{{{A_NS}}}ext").get("cy", "0") or 0) / EMU_PER_PT,
                        )
                        if t_box[2] > 0.5 and t_box[3] > 0.5:
                            break
        if t_box[2] <= 0.5 or t_box[3] <= 0.5:
            continue

        t_area = max(1.0, t_box[2] * t_box[3])
        overlays_front_to_back: list[tuple[str, float]] = []
        base_hex: Optional[str] = None

        # 1. Self spPr / style / inherited placeholder fill
        own_fill = resolver.resolve_shape_or_group_fill(target_sp, t_box, t_box, resolver.slide_rmap)
        if own_fill is not None:
            if own_fill[1] >= 0.82:
                base_hex = own_fill[0]
            elif own_fill[1] >= 0.12:
                overlays_front_to_back.append(own_fill)

        # 2. Reverse DOM scan of current slide <p:sp> / <p:grpSp> / <p:pic> below target_sp covering >= 40% area
        if base_hex is None:
            anc_set = set(target_sp.iterancestors())
            for prev_idx in range(idx_layer - 1, -1, -1):
                c_kind, c_el, c_box = slide_layers[prev_idx]
                if c_box[2] <= 0.5 or c_box[3] <= 0.5:
                    continue
                if c_kind == "grpSp" and c_el not in anc_set:
                    if _box_inter_area(c_box, t_box) / t_area < 0.40:
                        continue
                elif c_el not in anc_set and (_box_inter_area(c_box, t_box) / t_area) < 0.40:
                    continue
                c_fill = resolver.resolve_shape_or_group_fill(c_el, c_box, t_box, resolver.slide_rmap)
                if c_fill is None:
                    continue
                if c_fill[1] >= 0.80:
                    base_hex = c_fill[0]
                    break
                if c_fill[1] >= 0.16:
                    overlays_front_to_back.append(c_fill)

        # 3. ECMA-376 true front-to-back fallback chain:
        # ALL slideLayout <p:spTree> shapes -> ALL slideMaster <p:spTree> shapes -> single effective <p:bg> (slide else layout else master else #FFFFFF).
        # Note: In PowerPoint, slideLayout and slideMaster shapes ALWAYS paint in front of <p:bg>, even when a shape covers 100% of the slide!
        if base_hex is None:
            def _scan_aux_layers(
                layers: list[tuple[str, ET._Element, tuple[float, float, float, float]]],
                rmap_aux: dict[str, str],
            ) -> Optional[str]:
                for _ak, a_el, a_box in reversed(layers):
                    a_area = a_box[2] * a_box[3]
                    if a_area <= 0.5:
                        continue
                    if (_box_inter_area(a_box, t_box) / t_area) < 0.40:
                        continue
                    a_fill = resolver.resolve_shape_or_group_fill(a_el, a_box, t_box, rmap_aux)
                    if a_fill is None:
                        continue
                    if a_fill[1] >= 0.80:
                        return a_fill[0]
                    if a_fill[1] >= 0.16:
                        overlays_front_to_back.append(a_fill)
                return None

            base_hex = _scan_aux_layers(layout_layers, resolver.layout_rmap)
            if base_hex is None:
                base_hex = _scan_aux_layers(master_layers, resolver.master_rmap)

            if base_hex is None:
                # Only ONE <p:bg> element is active in OOXML inheritance: slide <p:bg>, else layout <p:bg>, else master <p:bg>
                eff_part_bg: Optional[tuple[str, float]] = None
                if sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg") is not None:
                    eff_part_bg = resolver.resolve_part_bg(sl_root, resolver.slide_rmap, slide_box, t_box)
                elif resolver.layout_root is not None and resolver.layout_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg") is not None:
                    eff_part_bg = resolver.resolve_part_bg(resolver.layout_root, resolver.layout_rmap, slide_box, t_box)
                elif resolver.master_root is not None:
                    eff_part_bg = resolver.resolve_part_bg(resolver.master_root, resolver.master_rmap, slide_box, t_box)

                if eff_part_bg is not None:
                    if eff_part_bg[1] >= 0.80:
                        base_hex = eff_part_bg[0]
                    elif eff_part_bg[1] >= 0.16:
                        overlays_front_to_back.append(eff_part_bg)

            if base_hex is None:
                base_hex = "FFFFFF"

        eff_bg_hex = base_hex
        for ov_hex, ov_alpha in reversed(overlays_front_to_back):
            eff_bg_hex = composite_over_hex(ov_hex, eff_bg_hex, ov_alpha)
        local_bg_lum = _hex_luminance(eff_bg_hex)
        if local_bg_lum is None:
            local_bg_lum = 1.0

        if not (local_bg_lum >= 0.72 or local_bg_lum <= 0.24):
            continue

        for p_el in tx_body.findall(f"{{{A_NS}}}p"):
            p_healed_hex: Optional[str] = None
            for ch_p in p_el:
                if not isinstance(ch_p.tag, str) or ch_p.tag.split("}")[-1] not in ("r", "fld"):
                    continue
                t_el = ch_p.find(f"{{{A_NS}}}t")
                if t_el is None or not (t_el.text or "").strip():
                    continue
                txt_hex, txt_alpha, eff_pt = resolver.resolve_run_color_and_pt(target_sp, p_el, ch_p)
                eff_txt_hex = composite_over_hex(txt_hex, eff_bg_hex, txt_alpha) if txt_alpha < 0.88 else txt_hex
                txt_lum = _hex_luminance(eff_txt_hex)
                if txt_lum is None:
                    continue

                repair_hex: Optional[str] = None
                if local_bg_lum >= 0.72 and txt_lum >= 0.60:
                    repair_hex = dark_heading_hex if eff_pt >= 18.0 else dark_body_hex
                elif local_bg_lum <= 0.24 and txt_lum <= 0.26:
                    # Preserve metallic/glowing <a:gradFill> wordart on dark stages when its bright stop is already legible
                    rpr_chk = ch_p.find(f"{{{A_NS}}}rPr")
                    gf_chk = rpr_chk.find(f"{{{A_NS}}}gradFill") if rpr_chk is not None else None
                    keep_metallic_grad = False
                    if gf_chk is not None:
                        for gs_c in gf_chk.findall(f".//{{{A_NS}}}gs"):
                            c_gs = resolver.resolve_color_container(gs_c)
                            if c_gs is not None and (_hex_luminance(c_gs[0]) or 0.0) >= 0.30 and c_gs[1] >= 0.50:
                                keep_metallic_grad = True
                                break
                    if not keep_metallic_grad:
                        repair_hex = bright_light_hex

                if repair_hex is not None:
                    rpr_el = ch_p.find(f"{{{A_NS}}}rPr")
                    if rpr_el is None:
                        rpr_el = ET.Element(f"{{{A_NS}}}rPr", lang="zh-CN", dirty="0")
                        ch_p.insert(0, rpr_el)
                    _set_explicit_rpr_srgb(rpr_el, repair_hex)
                    p_healed_hex = repair_hex
                    healed_runs += 1

            if p_healed_hex is not None:
                def_rpr = p_el.find(f"{{{A_NS}}}pPr/{{{A_NS}}}defRPr")
                if def_rpr is not None and resolver.resolve_rpr_fill(def_rpr) is not None:
                    _set_explicit_rpr_srgb(def_rpr, p_healed_hex)

    return healed_runs


def _is_complex_outlined_glyph_shape(el: ET._Element) -> bool:
    """Return True if `el` (`<p:sp>` or `<p:grpSp>`) is a textless converted-to-curves brand/calligraphy glyph graphic."""
    txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
    if txt:
        return False
    custs = el.findall(f".//{{{A_NS}}}custGeom")
    if not custs:
        return False
    n_moveto = len(el.findall(f".//{{{A_NS}}}custGeom/{{{A_NS}}}pathLst/{{{A_NS}}}path/{{{A_NS}}}moveTo"))
    n_segs = sum(
        len(el.findall(f".//{{{A_NS}}}custGeom/{{{A_NS}}}pathLst/{{{A_NS}}}path/{{{A_NS}}}{seg_t}"))
        for seg_t in ("lnTo", "cubicBezTo", "quadBezTo", "arcTo")
    )
    if n_moveto >= 6 or n_segs >= 20:
        return True
    if el.tag.split("}")[-1] == "grpSp" and len(custs) >= 2 and n_segs >= 16:
        return True
    return False


def _slim_oversized_package_media(zmap: dict[str, bytes], max_bytes: int = int(2.2 * 1024 * 1024)) -> dict[str, int]:
    """Re-encode live opaque/near-opaque (`<2%` transparency) bitmaps `> 2.2 MB` to `<= 1920x1080` JPEG quality 85."""
    skip_exts = (".svg", ".emf", ".wmf", ".wdp", ".gif", ".mp4", ".m4v", ".mov", ".avi", ".mp3", ".wav")
    renamed_parts: dict[str, str] = {}
    slimmed_count = 0
    bytes_saved = 0

    for mp in sorted(list(zmap)):
        if not mp.startswith("ppt/media/"):
            continue
        low_mp = mp.lower()
        if low_mp.endswith(skip_exts) or "user_emblem_" in low_mp:
            continue
        blob = zmap[mp]
        if len(blob) <= max_bytes:
            continue
        try:
            with Image.open(io.BytesIO(blob)) as im:
                if getattr(im, "is_animated", False):
                    continue
                has_alpha = im.mode in ("RGBA", "LA", "PA") or "transparency" in im.info
                if has_alpha:
                    rgba = im.convert("RGBA")
                    a_arr = np.asarray(rgba.getchannel("A"), dtype=np.uint8)
                    trans_frac = float((a_arr < 245).mean())
                    if trans_frac >= 0.02:
                        continue
                    bg = Image.new("RGB", rgba.size, (255, 255, 255))
                    bg.paste(rgba, mask=rgba.split()[3])
                    rgb_im = bg
                else:
                    rgb_im = im.convert("RGB")

                w0, h0 = rgb_im.size
                cap_w, cap_h = (1920, 1080) if w0 >= h0 else (1080, 1920)
                scale = min(1.0, cap_w / float(max(1, w0)), cap_h / float(max(1, h0)))
                if scale < 0.999:
                    rgb_im = rgb_im.resize(
                        (max(1, int(round(w0 * scale))), max(1, int(round(h0 * scale)))),
                        Image.Resampling.LANCZOS,
                    )
                bio = io.BytesIO()
                rgb_im.save(bio, format="JPEG", quality=85, optimize=True)
                new_blob = bio.getvalue()
        except Exception:
            continue

        if len(new_blob) >= len(blob):
            continue

        bytes_saved += len(blob) - len(new_blob)
        slimmed_count += 1
        if low_mp.endswith((".jpg", ".jpeg")):
            zmap[mp] = new_blob
        else:
            stem = Path(mp).stem
            cand_new = f"ppt/media/{stem}_slim.jpg"
            sfx = 1
            while cand_new in zmap:
                sfx += 1
                cand_new = f"ppt/media/{stem}_slim_{sfx}.jpg"
            zmap[cand_new] = new_blob
            del zmap[mp]
            renamed_parts[mp] = cand_new

    if renamed_parts:
        for rp in sorted(list(zmap)):
            if not rp.endswith(".rels"):
                continue
            owner = (
                ""
                if rp == "_rels/.rels"
                else (rp.replace("/_rels/", "/").removesuffix(".rels") if "/_rels/" in rp else rp.removeprefix("_rels/").removesuffix(".rels"))
            )
            try:
                r_root = ET.fromstring(zmap[rp])
            except Exception:
                continue
            r_changed = False
            for rel in r_root:
                if rel.get("TargetMode") == "External":
                    continue
                resolved = _resolve_rel(owner, rel.get("Target", ""))
                if resolved in renamed_parts:
                    new_tgt = renamed_parts[resolved]
                    rel.set("Target", posixpath.relpath(new_tgt, posixpath.dirname(owner)) if owner else new_tgt)
                    r_changed = True
            if r_changed:
                zmap[rp] = ET.tostring(r_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

        if "[Content_Types].xml" in zmap:
            try:
                ct_r = ET.fromstring(zmap["[Content_Types].xml"])
                has_jpg_def = any(
                    el.tag.split("}")[-1] == "Default" and (el.get("Extension") or "").lower() == "jpg"
                    for el in ct_r
                )
                if not has_jpg_def:
                    ct_r.insert(0, ET.Element(f"{{{CT_NS}}}Default", Extension="jpg", ContentType="image/jpeg"))
                old_set = {p.lstrip("/") for p in renamed_parts}
                for ov in list(ct_r):
                    if ov.tag.split("}")[-1] == "Override" and (ov.get("PartName") or "").lstrip("/") in old_set:
                        ct_r.remove(ov)
                zmap["[Content_Types].xml"] = ET.tostring(ct_r, xml_declaration=True, encoding="UTF-8", standalone="yes")
            except Exception:
                pass

    return {"media_slimmed": slimmed_count, "media_bytes_saved": bytes_saved}


def _detect_slide_dark_stage(
    sl_root: ET._Element,
    font_profile: dict[str, Any],
    slide_size_pt: tuple[float, float],
) -> bool:
    c_sld = sl_root.find(f"{{{P_NS}}}cSld")
    if c_sld is not None:
        bg_el = c_sld.find(f"{{{P_NS}}}bg")
        if bg_el is not None:
            bg_lums = [
                lum
                for clr in bg_el.findall(f".//{{{A_NS}}}srgbClr")
                if (lum := _hex_luminance(clr.get("val", ""))) is not None
            ]
            if bg_lums:
                return (sum(bg_lums) / len(bg_lums)) < 0.35

        sp_tree = c_sld.find(f"{{{P_NS}}}spTree")
        if sp_tree is not None:
            slide_area = max(1.0, slide_size_pt[0] * slide_size_pt[1])
            for ln, el, box in _iter_tree_world(sp_tree):
                if ln == "sp" and (box[2] * box[3]) >= slide_area * 0.45:
                    sp_pr = el.find(f"{{{P_NS}}}spPr")
                    if sp_pr is not None:
                        bd_lums = [
                            lum
                            for clr in sp_pr.findall(f".//{{{A_NS}}}srgbClr")
                            if (lum := _hex_luminance(clr.get("val", ""))) is not None
                        ]
                        if bd_lums:
                            mean_l = sum(bd_lums) / len(bd_lums)
                            if mean_l < 0.35:
                                return True
                            if mean_l > 0.65:
                                return False

    run_lums: list[float] = []
    for rpr in sl_root.findall(f".//{{{A_NS}}}rPr"):
        sf = rpr.find(f"{{{A_NS}}}solidFill")
        if sf is not None:
            clr = sf.find(f"{{{A_NS}}}srgbClr")
            if clr is not None:
                lum = _hex_luminance(clr.get("val", ""))
                if lum is not None:
                    run_lums.append(lum)
    if run_lums:
        bright_n = sum(1 for lum in run_lums if lum > 0.72)
        dark_n = sum(1 for lum in run_lums if lum < 0.35)
        if bright_n > len(run_lums) * 0.5:
            return True
        if dark_n > len(run_lums) * 0.5:
            return False

    return font_profile.get("display_ea") in ("优设标题黑", "Noto Serif SC", "Source Han Serif SC Heavy")


def rewrite_deck_in_place(
    src_pptx: str | Path,
    rewrite_spec: dict[str, Any] | str | Path,
    out_pptx: str | Path | None = None,
) -> dict[str, Any]:
    """Faithfully rewrite an assembled deck according to `rewrite_spec.json` and post-audit it."""
    if isinstance(rewrite_spec, (str, Path)):
        spec = json.loads(Path(rewrite_spec).read_text(encoding="utf-8"))
    else:
        spec = dict(rewrite_spec)

    src_p = Path(src_pptx).resolve()
    dest_p = Path(out_pptx or spec.get("out_pptx") or src_pptx).resolve()
    font_profile = _coerce_font_profile(spec.get("font_profile"))

    with zipfile.ZipFile(str(src_p), "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist() if not n.endswith("/")}

    _prune_embedded_fonts_in_zmap(zmap)
    embedded_fonts = _extract_embedded_fonts(zmap)
    _scrub_dangling_tags_in_package(zmap)

    slide_parts, slide_size_pt = _slide_paths_and_size(zmap)

    # Expand sync_groups and detected donor brands from contract when provided
    contract_hint = spec.get("contract")
    per_slide_specs: dict[int, dict[str, Any]] = {}
    raw_slides = spec.get("slides", {})
    if isinstance(raw_slides, dict):
        for sk, sv in raw_slides.items():
            per_slide_specs[int(sk)] = copy.deepcopy(sv)
    elif isinstance(raw_slides, list):
        for item in raw_slides:
            per_slide_specs[int(item["slide"])] = copy.deepcopy(item)

    c_data = None
    if contract_hint:
        c_data = (
            json.loads(Path(contract_hint).read_text(encoding="utf-8"))
            if isinstance(contract_hint, (str, Path))
            else contract_hint
        )

    sync_map = spec.get("sync_groups", {})
    if sync_map and c_data:
        grp_lookup = {g["group_id"]: g for g in c_data.get("sync_groups", [])}
        for gid, new_val in sync_map.items():
            if gid not in grp_lookup:
                continue
            for occ in grp_lookup[gid].get("occurrences", []):
                s_num = int(occ["slide"])
                sl_dict = per_slide_specs.setdefault(s_num, {})
                sl_slots = sl_dict.setdefault("slots", {})
                sl_slots.setdefault(occ["slot_id"], new_val)

    merged_extra_forbidden = [str(x) for x in (spec.get("extra_forbidden") or []) if str(x).strip()]
    if isinstance(c_data, dict):
        user_written_texts: list[str] = [str(v) for v in (sync_map or {}).values()]
        for sv in per_slide_specs.values():
            for sl_val in (sv.get("slots") or {}).values():
                if isinstance(sl_val, dict):
                    user_written_texts.append(str(sl_val.get("text") or ""))
                else:
                    user_written_texts.append(str(sl_val or ""))
        joined_user_texts = "\n".join(user_written_texts)
        for brand in c_data.get("detected_donor_brands") or []:
            b_str = str(brand).strip()
            if not b_str or b_str.startswith("logo:") or len(b_str) < 3:
                continue
            if b_str not in joined_user_texts and b_str not in merged_extra_forbidden:
                merged_extra_forbidden.append(b_str)

    # Track [Content_Types].xml extensions
    ct_root = ET.fromstring(zmap["[Content_Types].xml"])
    ct_defaults: dict[str, str] = {}
    for el in ct_root:
        if el.tag.split("}")[-1] == "Default":
            ct_defaults[(el.get("Extension") or "").lower()] = el.get("ContentType") or ""

    resolved_style_hint = (
        spec.get("style")
        or (c_data.get("resolved_style") if isinstance(c_data, dict) else None)
    )
    eff_visual_mode = str(spec.get("mode") or "")
    if eff_visual_mode not in ("flagship_3d", "scientific"):
        rs_low = str(resolved_style_hint or "").lower()
        if any(k in rs_low for k in ("nsfc", "scientific", "academic", "crimson_award", "teal_lab")):
            eff_visual_mode = "scientific"
        elif resolved_style_hint or font_profile.get("display_ea") in ("优设标题黑", "Noto Serif SC", "Source Han Serif SC Heavy", "创客贴金刚体", "OPPOSans H"):
            eff_visual_mode = "flagship_3d"
        else:
            eff_visual_mode = "scientific"

    tpl_brand_hex = extract_pptx_dominant_brand_hex(
        src_p,
        fallback="0B4F8A" if eff_visual_mode == "flagship_3d" else "0F3D7A",
    )
    explicit_style_raw = str(spec.get("style") or "").strip()
    m_explicit_eva = re.fullmatch(
        r"(?:eva(?:_(dark|light))?[:_#]+|#)?([0-9A-Fa-f]{6})",
        explicit_style_raw,
        re.IGNORECASE,
    ) if (explicit_style_raw.lower().startswith("eva") or explicit_style_raw.startswith("#")) else None
    eva_theme_slots_synced = 0
    if m_explicit_eva is not None:
        eva_pol = (m_explicit_eva.group(1).lower() if m_explicit_eva.group(1) else "auto")
        eva_sys_for_theme = generate_eva_pptx_system(
            m_explicit_eva.group(2),
            mode="flagship_3d" if eff_visual_mode == "flagship_3d" else "scientific",
            polarity=eva_pol,  # type: ignore[arg-type]
        )
        for t_part in sorted(k for k in zmap if k.startswith("ppt/theme/theme") and k.endswith(".xml")):
            t_root = ET.fromstring(zmap[t_part])
            cnt_t = apply_eva_system_to_theme_xml(t_root, eva_sys_for_theme)
            if cnt_t > 0:
                eva_theme_slots_synced += cnt_t
                zmap[t_part] = ET.tostring(t_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    is_custom_user_template = bool(
        spec.get("custom_user_template")
        or (isinstance(c_data, dict) and c_data.get("custom_user_template"))
    )
    raw_emblem_path = spec.get("emblem")
    emblem_path: Optional[Path] = Path(str(raw_emblem_path)).resolve() if raw_emblem_path and Path(str(raw_emblem_path)).is_file() else None
    emblem_media_part: Optional[str] = None
    emblem_aspect: float = 1.0
    if emblem_path is not None:
        with Image.open(emblem_path) as emb_im:
            emb_rgba = emb_im.convert("RGBA")
            emblem_aspect = max(0.25, min(4.5, emb_rgba.width / max(1.0, float(emb_rgba.height))))
            emb_buf = io.BytesIO()
            emb_rgba.save(emb_buf, format="PNG", optimize=True)
            emblem_media_part = "ppt/media/user_emblem_main.png"
            zmap[emblem_media_part] = emb_buf.getvalue()

    if spec.get("scrub_master_watermarks", True):
        _scrub_master_watermarks(
            zmap,
            scrub_academic_corner_badges=not is_custom_user_template,
            slide_size_pt=slide_size_pt,
        )

    def _stamp_user_emblem_on_slide(
        sp_tree_el: ET._Element,
        sl_rels_el: ET._Element,
        slide_part_name: str,
        target_box_pt: tuple[float, float, float, float],
        shape_id: int,
    ) -> ET._Element:
        assert emblem_media_part is not None
        bx_x, bx_y, bx_w, bx_h = target_box_pt
        if bx_w / max(1.0, bx_h) > emblem_aspect:
            fit_h = bx_h
            fit_w = bx_h * emblem_aspect
        else:
            fit_w = bx_w
            fit_h = bx_w / max(0.1, emblem_aspect)
        fx = bx_x + (bx_w - fit_w) * 0.5
        fy = bx_y + (bx_h - fit_h) * 0.5

        used_r = {r.get("Id") for r in sl_rels_el}
        rk_i = 1
        while f"rId{rk_i}" in used_r:
            rk_i += 1
        rid_e = f"rId{rk_i}"
        rel_e = ET.SubElement(sl_rels_el, f"{{{REL_NS}}}Relationship")
        rel_e.set("Id", rid_e)
        rel_e.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
        rel_e.set("Target", posixpath.relpath(emblem_media_part, posixpath.dirname(slide_part_name)))
        ct_defaults.setdefault("png", "image/png")

        pic_node = ET.Element(f"{{{P_NS}}}pic")
        nv_pic = ET.SubElement(pic_node, f"{{{P_NS}}}nvPicPr")
        ET.SubElement(nv_pic, f"{{{P_NS}}}cNvPr", id=str(shape_id), name=f"UserEmblem {shape_id}")
        c_nv_pic = ET.SubElement(nv_pic, f"{{{P_NS}}}cNvPicPr")
        ET.SubElement(c_nv_pic, f"{{{A_NS}}}picLocks", noChangeAspect="1")
        ET.SubElement(nv_pic, f"{{{P_NS}}}nvPr")

        bf = ET.SubElement(pic_node, f"{{{P_NS}}}blipFill")
        ET.SubElement(bf, f"{{{A_NS}}}blip", {f"{{{R_NS}}}embed": rid_e})
        st_e = ET.SubElement(bf, f"{{{A_NS}}}stretch")
        ET.SubElement(st_e, f"{{{A_NS}}}fillRect")

        sp_pr_e = ET.SubElement(pic_node, f"{{{P_NS}}}spPr")
        xf_e = ET.SubElement(sp_pr_e, f"{{{A_NS}}}xfrm")
        ET.SubElement(xf_e, f"{{{A_NS}}}off", x=str(int(round(fx * EMU_PER_PT))), y=str(int(round(fy * EMU_PER_PT))))
        ET.SubElement(xf_e, f"{{{A_NS}}}ext", cx=str(max(12700, int(round(fit_w * EMU_PER_PT)))), cy=str(max(12700, int(round(fit_h * EMU_PER_PT)))))
        pg_e = ET.SubElement(sp_pr_e, f"{{{A_NS}}}prstGeom", prst="rect")
        ET.SubElement(pg_e, f"{{{A_NS}}}avLst")
        sp_tree_el.append(pic_node)
        return pic_node

    pic_counter = [1]
    stats = {
        "slots_updated": 0,
        "slots_hidden": 0,
        "charts_updated": 0,
        "tables_updated": 0,
        "pics_replaced": 0,
        "pics_hidden": 0,
        "emblems_placed": 0,
        "eva_theme_slots_synced": eva_theme_slots_synced,
    }
    chart_data_errors: list[dict[str, Any]] = []
    cluster_char_errors: list[dict[str, Any]] = []
    c_slides_by_no = {
        int(sl["slide"]): sl
        for sl in ((c_data.get("slides") if isinstance(c_data, dict) else None) or [])
        if isinstance(sl, dict) and "slide" in sl
    }
    c_scenes_by_no = {
        int(item["slide"]): str(item.get("target_scene") or "")
        for item in ((c_data.get("slide_scenes") if isinstance(c_data, dict) else None) or [])
        if isinstance(item, dict) and "slide" in item
    }
    fp_coerced = _coerce_font_profile(font_profile)
    callout_font = str(fp_coerced.get("body_bold_ea") or fp_coerced.get("body_ea") or "HarmonyOS Sans SC Medium")

    for s_idx, sp_part in enumerate(slide_parts, start=1):
        sl_spec = per_slide_specs.get(s_idx)
        if not sl_spec:
            continue
        sl_root = ET.fromstring(zmap[sp_part])
        sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            continue
        slide_is_dark = _detect_slide_dark_stage(sl_root, font_profile, slide_size_pt)
        hint_clean = str(resolved_style_hint or "").strip()
        if not hint_clean or hint_clean.lower() == "auto":
            slide_style_seed = f"eva_{'dark' if slide_is_dark else 'light'}:#{tpl_brand_hex}"
        else:
            slide_style_seed = hint_clean
        pal_for_slide = get_palette(
            slide_style_seed,
            mode="flagship_3d" if slide_is_dark else "scientific",
        )
        max_sp_id = max(
            (int(c.get("id", "0")) for c in sp_tree.findall(f".//{{{P_NS}}}cNvPr") if (c.get("id") or "").isdigit()),
            default=100,
        )

        rels_p = _rels_path(sp_part)
        sl_rels = ET.fromstring(zmap[rels_p]) if rels_p in zmap else ET.Element(f"{{{REL_NS}}}Relationships")
        r_map = {r.get("Id") or "": _resolve_rel(sp_part, r.get("Target", "")) for r in sl_rels if r.get("TargetMode") != "External"}

        raw_sp_nodes: list[tuple[int, ET._Element, tuple[float, float, float, float]]] = []
        nontext_decor_nodes: list[tuple[str, ET._Element, tuple[float, float, float, float]]] = []
        sp_items: list[tuple[str, ET._Element]] = []
        sp_boxes: dict[str, tuple[float, float, float, float]] = {}
        pic_items: list[tuple[ET._Element, tuple[float, float, float, float]]] = []
        chart_items: list[tuple[str, Optional[str]]] = []
        chart_frames: list[ET._Element] = []
        chart_boxes: list[tuple[float, float, float, float]] = []
        table_items: list[ET._Element] = []
        table_boxes: list[tuple[float, float, float, float]] = []

        for dom_idx, (ln, el, box) in enumerate(_iter_tree_world(sp_tree)):
            if ln == "sp":
                tx_body = el.find(f"{{{P_NS}}}txBody")
                txt = "".join(t.text or "" for t in tx_body.findall(f".//{{{A_NS}}}t")).strip() if tx_body is not None else ""
                sp_blip_fill = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill")
                if not txt and sp_blip_fill is not None and sp_blip_fill.find(f".//{{{A_NS}}}blip") is not None:
                    pic_items.append((el, box))
                    nontext_decor_nodes.append(("pic", el, box))
                    continue
                if not txt and is_outlined_curve_banner(el, box):
                    raw_sp_nodes.append((dom_idx, el, box))
                    continue
                if not txt:
                    nontext_decor_nodes.append((ln, el, box))
                    continue
                raw_sp_nodes.append((dom_idx, el, box))
            elif ln == "pic":
                pic_items.append((el, box))
                nontext_decor_nodes.append((ln, el, box))
            elif ln == "graphicFrame":
                ch_ref = el.find(f".//{{{C_NS}}}chart")
                if ch_ref is not None:
                    c_part = r_map.get(ch_ref.get(f"{{{R_NS}}}id", ""), "")
                    x_part = None
                    if c_part and _rels_path(c_part) in zmap:
                        for cr in ET.fromstring(zmap[_rels_path(c_part)]):
                            if cr.get("TargetMode") == "External":
                                continue
                            raw_t = cr.get("Target", "")
                            if ":" in raw_t or "\\" in raw_t:
                                continue
                            tgt = _resolve_rel(c_part, raw_t)
                            if tgt.startswith("ppt/") and tgt.endswith(".xlsx") and tgt in zmap:
                                x_part = tgt
                                break
                    chart_items.append((c_part, x_part))
                    chart_frames.append(el)
                    chart_boxes.append(box)
                if el.find(f".//{{{A_NS}}}tbl") is not None:
                    table_items.append(el)
                    table_boxes.append(box)

        raw_sp_nodes = sort_slot_records_visually(
            raw_sp_nodes,
            box_getter=lambda item: item[2],
            dom_idx_getter=lambda item: item[0],
        )
        for slot_i, (_dom_idx, el, box) in enumerate(raw_sp_nodes):
            sid = f"s{s_idx:02d}_t{slot_i:02d}"
            sp_items.append((sid, el))
            sp_boxes[sid] = box

        # Lift dead pure-black (#000000) UI pill/card fills on dark blue/cyan/violet/emerald flagship slides
        if slide_is_dark and str(pal_for_slide.name) != "black_gold":
            sapphire_pill_hex = str(pal_for_slide.card_bg or "0D1F44").lstrip("#").upper()
            for _d_ln, d_el, d_box in nontext_decor_nodes + [("sp", el, sp_boxes[sid]) for sid, el in sp_items]:
                if d_el.tag.split("}")[-1] != "sp":
                    continue
                if d_box[2] < 480.0 and d_box[3] < 145.0 and (d_box[2] * d_box[3]) >= 600.0:
                    sp_pr = d_el.find(f"{{{P_NS}}}spPr")
                    if sp_pr is not None:
                        for fill_tag in ("solidFill", "gradFill"):
                            f_node = sp_pr.find(f"{{{A_NS}}}{fill_tag}")
                            if f_node is not None:
                                for srgb_el in f_node.findall(f".//{{{A_NS}}}srgbClr"):
                                    if (srgb_el.get("val") or "").upper() == "000000":
                                        a_el = srgb_el.find(f"{{{A_NS}}}alpha")
                                        a_val = int(a_el.get("val", "100000")) if a_el is not None and (a_el.get("val") or "").isdigit() else 100000
                                        if a_val >= 35000:
                                            srgb_el.set("val", sapphire_pill_hex)

        # 1. Hide specified slots/pics cleanly BEFORE slot edits, or collect to remove after
        hide_slot_ids = {str(x) for x in sl_spec.get("hide_slots", [])}
        to_remove_els: list[ET._Element] = []
        hidden_slot_boxes: list[tuple[float, float, float, float]] = []
        kept_slot_items: list[tuple[str, ET._Element, tuple[float, float, float, float]]] = []
        rewritten_slot_ids: set[str] = set()

        slot_specs_raw = sl_spec.get("slots", {})
        by_key: dict[str, Any] = {str(k): v for k, v in slot_specs_raw.items()}
        # Resolve split single-character clusters (e.g. 4-box cover calligraphy titles & TOC [目][录]) automatically
        c_sl_entry = c_slides_by_no.get(s_idx) or {}
        slide_clusters = list(c_sl_entry.get("char_clusters") or [])
        if not slide_clusters and sp_items:
            synth_slots = []
            for sid_c, sp_c in sp_items:
                tx_c = "".join(t.text or "" for t in sp_c.findall(f".//{{{A_NS}}}t")).strip()
                szs_c = [
                    int(r.get("sz", "0")) / 100.0
                    for r in sp_c.findall(f".//{{{A_NS}}}rPr")
                    if (r.get("sz") or "").isdigit() and int(r.get("sz", "0")) > 0
                ]
                synth_slots.append({
                    "slot_id": sid_c,
                    "text": tx_c,
                    "box_pt": list(sp_boxes[sid_c]),
                    "max_pt": max(szs_c) if szs_c else 14.0,
                    "single_char": len(re.sub(r"\s+", "", tx_c)) == 1,
                })
            slide_clusters = detect_char_clusters(
                synth_slots,
                slide_idx=s_idx,
                total_slides=len(slide_parts),
                target_scene=c_scenes_by_no.get(s_idx, ""),
                slide_size_pt=slide_size_pt,
            )

        auto_merged_remove_ids: set[str] = set()
        if slide_clusters:
            s_area_obs = max(1.0, slide_size_pt[0] * slide_size_pt[1])
            obs_boxes = (
                [pb for _pe, pb in pic_items if 1200.0 <= (pb[2] * pb[3]) < 0.58 * s_area_obs]
                + list(chart_boxes)
                + list(table_boxes)
            )
            # Also normalize numeric-index keys into canonical sXX_tYY keys for cluster resolution
            norm_by_key = dict(by_key)
            for idx_k, (sid_k, _el_k) in enumerate(sp_items):
                if sid_k not in norm_by_key and str(idx_k) in norm_by_key:
                    norm_by_key[sid_k] = norm_by_key[str(idx_k)]
            c_plan = resolve_cluster_rewrite_plan(
                slide_clusters,
                norm_by_key,
                hide_slot_ids,
                sp_boxes,
                slide_size_pt=slide_size_pt,
                obstacle_boxes=obs_boxes,
            )
            for r_err in c_plan.get("repeated_char_errors") or []:
                cluster_char_errors.append({"slide": s_idx, **r_err})
            by_key.update(c_plan.get("slot_overrides") or {})
            hide_slot_ids |= set(c_plan.get("extra_hide_slot_ids") or set())
            auto_merged_remove_ids = set(c_plan.get("auto_remove_slot_ids") or set())
            merged_rm_els = expand_and_merge_cluster_in_slide_xml(c_plan, dict(sp_items), sp_boxes)
            to_remove_els.extend(merged_rm_els)

        for idx, (sid, sp_el) in enumerate(sp_items):
            if sid in auto_merged_remove_ids:
                stats["slots_hidden"] += 1
                continue
            orig_tx_b = sp_el.find(f"{{{P_NS}}}txBody")
            orig_sp_txt = "".join(t.text or "" for t in orig_tx_b.findall(f".//{{{A_NS}}}t")).strip() if orig_tx_b is not None else ""
            if (
                len(orig_sp_txt) == 1
                and not orig_sp_txt.isalnum()
                and ord(orig_sp_txt) < 0x2460
                and (sp_boxes[sid][2] * sp_boxes[sid][3]) >= 25000.0
                and sp_el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}custGeom") is not None
            ):
                # Stray designer punctuation (e.g. ".") on a giant decorative vector curve: clear text, preserve curve
                if orig_tx_b is not None:
                    for t_n in orig_tx_b.findall(f".//{{{A_NS}}}t"):
                        t_n.text = ""
                nontext_decor_nodes.append(("sp", sp_el, sp_boxes[sid]))
                continue
            sp_val = by_key.get(sid)
            if sp_val is None:
                sp_val = by_key.get(str(idx))
            is_dict_hide = isinstance(sp_val, dict) and bool(sp_val.get("hide"))
            if sid in hide_slot_ids or str(idx) in hide_slot_ids or is_dict_hide or sp_val == "":
                to_remove_els.append(sp_el)
                hidden_slot_boxes.append(sp_boxes[sid])
                stats["slots_hidden"] += 1
                continue
            kept_slot_items.append((sid, sp_el, sp_boxes[sid]))
            if sp_val is not None:
                cur_tx_b = sp_el.find(f"{{{P_NS}}}txBody")
                cur_txt = "".join(t.text or "" for t in cur_tx_b.findall(f".//{{{A_NS}}}t")).strip() if cur_tx_b is not None else ""
                if not cur_txt and is_outlined_curve_banner(sp_el, sp_boxes[sid]):
                    _convert_outlined_curve_banner_to_textbox(
                        sp_el,
                        sp_boxes[sid],
                        slide_is_dark=slide_is_dark,
                        primary_hex=str(pal_for_slide.primary),
                    )
                if apply_slot_spec(sp_el, sp_val, font_profile, box_pt=sp_boxes[sid]):
                    stats["slots_updated"] += 1
                    rewritten_slot_ids.add(sid)

        # Fix white top-header text on light-stage donor slides that cover/lack a dark top navigation bar
        if not slide_is_dark:
            has_slide_dark_topbar = False
            for _d_ln_tb, d_el_tb, d_bx_tb in nontext_decor_nodes:
                if _d_ln_tb == "sp" and d_bx_tb[1] <= 18.0 and d_bx_tb[2] >= 280.0 and d_bx_tb[3] <= 72.0:
                    sp_pr_tb = d_el_tb.find(f"{{{P_NS}}}spPr")
                    if sp_pr_tb is not None:
                        lums_tb = [
                            lum
                            for clr in sp_pr_tb.findall(f".//{{{A_NS}}}srgbClr")
                            if (lum := _hex_luminance(clr.get("val", ""))) is not None
                        ]
                        if lums_tb and min(lums_tb) < 0.45:
                            has_slide_dark_topbar = True
                            break
            has_full_height_light_columns = sum(
                1 for _d_ln_c, _d_el_c, d_bx_c in nontext_decor_nodes
                if d_bx_c[1] <= 4.0 and d_bx_c[3] >= slide_size_pt[1] * 0.85 and 80.0 <= d_bx_c[2] <= 260.0
            ) >= 2
            if has_full_height_light_columns and not has_slide_dark_topbar:
                prim_hex = str(pal_for_slide.primary).lstrip("#").upper()
                for _ksid_h, kel_h, (_kx_h, ky_h, _kw_h, kh_h) in kept_slot_items:
                    if ky_h <= 36.0 and kh_h <= 48.0:
                        for clr_h in kel_h.findall(f".//{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr"):
                            if (_hex_luminance(clr_h.get("val", "")) or 0.0) > 0.78:
                                clr_h.set("val", prim_hex)

        # Remove orphan backing pill capsules & adjacent left bullet icons belonging exclusively to hidden slots
        if hidden_slot_boxes:
            def _overlaps_kept(cand_box: tuple[float, float, float, float]) -> bool:
                cx0, cy0, cw_c, ch_c = cand_box
                cx1, cy1 = cx0 + cw_c, cy0 + ch_c
                for _ksid, _kel, (kx0, ky0, kw_k, kh_k) in kept_slot_items:
                    ix = min(cx1, kx0 + kw_k) - max(cx0, kx0)
                    iy = min(cy1, ky0 + kh_k) - max(cy0, ky0)
                    if ix >= 4.0 and iy >= 4.0:
                        return True
                return False

            for hbx in hidden_slot_boxes:
                hx, hy, hw, hh = hbx
                hcx, hcy = hx + hw * 0.5, hy + hh * 0.5
                for _d_ln, d_el, dbx in nontext_decor_nodes:
                    if d_el in to_remove_els:
                        continue
                    dx0, dy0, dw_d, dh_d = dbx
                    area_d = dw_d * dh_d
                    if area_d <= 0.0 or area_d > 28000.0:
                        continue
                    dcx, dcy = dx0 + dw_d * 0.5, dy0 + dh_d * 0.5
                    is_backing_capsule = (
                        dw_d <= hw * 2.6 + 52.0
                        and dh_d <= hh * 4.6 + 32.0
                        and abs(dcx - hcx) <= hw * 0.52 + 22.0
                        and abs(dcy - hcy) <= hh * 1.15 + 26.0
                        and not _overlaps_kept(dbx)
                    )
                    gap_left = hx - (dx0 + dw_d)
                    is_left_bullet_icon = (
                        dw_d <= 70.0
                        and dh_d <= 70.0
                        and -14.0 <= gap_left <= 36.0
                        and abs(dcy - hcy) <= 19.0
                        and not any(
                            -14.0 <= (kx0 - (dx0 + dw_d)) <= 36.0 and abs(dcy - (ky0 + kh_k * 0.5)) <= 19.0
                            for _ksid, _kel, (kx0, ky0, _kw_k, kh_k) in kept_slot_items
                        )
                    )
                    if is_backing_capsule or is_left_bullet_icon:
                        to_remove_els.append(d_el)

        # 2. Pictures replace & hide (+ de-semanticize donor backdrop layers & track hidden card frames)
        hide_pic_ids = {int(x) for x in sl_spec.get("hide_pics", [])}
        raw_pic_map = sl_spec.get("pics") or sl_spec.get("pictures") or {}
        pic_specs = {int(k): v for k, v in raw_pic_map.items()} if isinstance(raw_pic_map, dict) else {}
        hidden_opaque_card_pics: list[tuple[float, float, float, float]] = []
        s_area_total = max(1.0, slide_size_pt[0] * slide_size_pt[1])
        slide_stage_rgb = _hex_to_rgb_tuple(getattr(pal_for_slide, "bg", None), fallback=(8, 18, 34))
        default_acc_rgb = _hex_to_rgb_tuple(
            getattr(pal_for_slide, "highlight", None) or getattr(pal_for_slide, "accent", None),
            fallback=(0, 212, 255),
        )
        has_slide_base_bg = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg") is not None
        defocused_bg_media: set[str] = stats.setdefault("_defocused_bg_parts", set())  # type: ignore[assignment]

        def _canvas_area_pt2(pbx: tuple[float, float, float, float]) -> float:
            ix0, iy0 = max(0.0, pbx[0]), max(0.0, pbx[1])
            ix1 = min(slide_size_pt[0], pbx[0] + pbx[2])
            iy1 = min(slide_size_pt[1], pbx[1] + pbx[3])
            return max(0.0, ix1 - ix0) * max(0.0, iy1 - iy0)

        def _is_opaque_card_photo(pic_node: ET._Element, pbx: tuple[float, float, float, float]) -> bool:
            pw_p, ph_p = pbx[2], pbx[3]
            if pw_p < 130.0 or ph_p < 78.0 or (pw_p * ph_p) >= 0.34 * s_area_total:
                return False
            bl = pic_node.find(f".//{{{A_NS}}}blip")
            mp = r_map.get(bl.get(f"{{{R_NS}}}embed", ""), "") if bl is not None else ""
            blob = zmap.get(mp)
            if not blob:
                return False
            try:
                with Image.open(io.BytesIO(blob)) as im:
                    if im.mode not in ("RGBA", "LA") and "transparency" not in im.info:
                        return True
                    rgba = im.convert("RGBA").resize((32, 32), Image.Resampling.NEAREST)
                    alpha_min_frac = sum(1 for a in rgba.getdata(3) if a < 235) / 1024.0
                    return alpha_min_frac < 0.12
            except Exception:
                return False

        def _extract_blip_clr_key(bl_node: Optional[ET._Element]) -> Optional[tuple[int, int, int]]:
            if bl_node is None:
                return None
            cc = bl_node.find(f"{{{A_NS}}}clrChange")
            if cc is None:
                return None
            c_to = cc.find(f"{{{A_NS}}}clrTo")
            if c_to is None:
                return None
            als = [int(a.get("val", "100000")) for a in c_to.findall(f".//{{{A_NS}}}alpha") if (a.get("val") or "").isdigit()]
            if not als or min(als) > 5000:
                return None
            c_fr = cc.find(f"{{{A_NS}}}clrFrom")
            if c_fr is not None:
                s_el = c_fr.find(f".//{{{A_NS}}}srgbClr")
                if s_el is not None and len(s_el.get("val") or "") == 6:
                    hx_c = (s_el.get("val") or "FFFFFF").upper()
                    try:
                        return (int(hx_c[0:2], 16), int(hx_c[2:4], 16), int(hx_c[4:6], 16))
                    except ValueError:
                        pass
            return (255, 255, 255)

        def _donor_foreground_subbox(
            blob_bytes: Optional[bytes],
            pbx: tuple[float, float, float, float],
            clr_key: Optional[tuple[int, int, int]],
        ) -> tuple[float, float, Optional[tuple[float, float, float, float]]]:
            if not blob_bytes:
                return (0.0, 1.0, None)
            try:
                with Image.open(io.BytesIO(blob_bytes)) as im_fg:
                    rgba_fg = im_fg.convert("RGBA")
                    th_fg = rgba_fg.resize((min(160, max(4, im_fg.width)), min(160, max(4, im_fg.height))), Image.Resampling.BILINEAR)
                    arr_fg = np.asarray(th_fg, dtype=np.float32)
                    fg_m = arr_fg[..., 3] >= 28.0
                    if clr_key is not None:
                        kr, kg, kb = clr_key
                        km = (
                            (np.abs(arr_fg[..., 0] - kr) <= 22.0)
                            & (np.abs(arr_fg[..., 1] - kg) <= 22.0)
                            & (np.abs(arr_fg[..., 2] - kb) <= 22.0)
                        )
                        fg_m = fg_m & (~km)
                    fg_ratio = float(fg_m.mean())
                    eff_a = round(1.0 - fg_ratio, 3)
                    if not fg_m.any() or fg_ratio >= 0.82 or fg_ratio < 0.015:
                        return (eff_a, fg_ratio, None)
                    ys, xs = np.where(fg_m)
                    hh_f, ww_f = fg_m.shape
                    u0 = max(0.0, (float(xs.min()) / max(1.0, float(ww_f))) - 0.03)
                    u1 = min(1.0, (float(xs.max() + 1) / max(1.0, float(ww_f))) + 0.03)
                    v0 = max(0.0, (float(ys.min()) / max(1.0, float(hh_f))) - 0.03)
                    v1 = min(1.0, (float(ys.max() + 1) / max(1.0, float(hh_f))) + 0.03)
                    fx0 = max(6.0, pbx[0] + u0 * pbx[2])
                    fy0 = max(6.0, pbx[1] + v0 * pbx[3])
                    fx1 = min(slide_size_pt[0] - 6.0, pbx[0] + u1 * pbx[2])
                    fy1 = min(slide_size_pt[1] - 6.0, pbx[1] + v1 * pbx[3])
                    if (fx1 - fx0) < 24.0 or (fy1 - fy0) < 24.0:
                        return (eff_a, fg_ratio, None)
                    return (eff_a, fg_ratio, (round(fx0, 1), round(fy0, 1), round(fx1 - fx0, 1), round(fy1 - fy0, 1)))
            except Exception:
                return (0.0, 1.0, None)

        pic_layer_meta: list[dict[str, Any]] = []
        for _pi_m, (pic_el_m, p_box_m) in enumerate(pic_items):
            bl_m = pic_el_m.find(f".//{{{A_NS}}}blip")
            mp_m = r_map.get(bl_m.get(f"{{{R_NS}}}embed", ""), "") if bl_m is not None else ""
            has_svg_m = bl_m is not None and bl_m.find(f".//{{{ASVG_NS}}}svgBlip") is not None
            clr_key_m = _extract_blip_clr_key(bl_m)
            c_area_m = _canvas_area_pt2(p_box_m)
            a_frac_m, hard_vis_m, grad_vis_m, sampled_bg_m = _inspect_blob_layer_stats(zmap.get(mp_m))
            fg_ratio_m = 1.0 - a_frac_m
            fg_subbox_m: Optional[tuple[float, float, float, float]] = None
            if clr_key_m is not None or a_frac_m >= 0.18:
                eff_a_m, fg_ratio_m, fg_subbox_m = _donor_foreground_subbox(zmap.get(mp_m), p_box_m, clr_key_m)
                if clr_key_m is not None and eff_a_m > a_frac_m:
                    a_frac_m = eff_a_m
            is_stage_banner_m = (
                not has_svg_m
                and clr_key_m is None
                and p_box_m[2] >= 0.90 * slide_size_pt[0]
                and 0.40 * slide_size_pt[1] <= p_box_m[3] <= 0.84 * slide_size_pt[1]
                and a_frac_m < 0.08
            )
            is_primary_bg_m = (
                (not has_slide_base_bg and clr_key_m is None and c_area_m >= 0.84 * s_area_total and a_frac_m < 0.10)
                or is_stage_banner_m
            )
            if is_primary_bg_m:
                has_slide_base_bg = True
                if slide_is_dark:
                    slide_stage_rgb = sampled_bg_m
            pic_layer_meta.append({
                "mp": mp_m,
                "has_svg": has_svg_m,
                "has_clr_key": clr_key_m is not None,
                "fg_ratio": fg_ratio_m,
                "fg_subbox": fg_subbox_m,
                "c_area": c_area_m,
                "a_frac": a_frac_m,
                "hard_vis": hard_vis_m,
                "grad_vis": grad_vis_m,
                "sampled_bg": sampled_bg_m,
                "is_primary_bg": is_primary_bg_m,
            })

        coext_removed_pic_ids: set[int] = set()

        def _remove_coextensive_backing_frames(pbx: tuple[float, float, float, float], hidden_pi: int) -> None:
            for d_ln_f, d_el_f, d_bx_f in nontext_decor_nodes:
                if (
                    d_ln_f == "sp"
                    and (d_bx_f[2] * d_bx_f[3]) < 0.45 * s_area_total
                    and abs(d_bx_f[0] - pbx[0]) <= 24.0
                    and abs(d_bx_f[1] - pbx[1]) <= 24.0
                    and abs(d_bx_f[2] - pbx[2]) <= 28.0
                    and abs(d_bx_f[3] - pbx[3]) <= 28.0
                ):
                    if d_el_f not in to_remove_els:
                        to_remove_els.append(d_el_f)
            for pj, (pic_el_j, p_box_j) in enumerate(pic_items):
                if pj == hidden_pi or pj in pic_specs or pic_layer_meta[pj]["is_primary_bg"]:
                    continue
                if (
                    (p_box_j[2] * p_box_j[3]) < 0.45 * s_area_total
                    and abs(p_box_j[0] - pbx[0]) <= 24.0
                    and abs(p_box_j[1] - pbx[1]) <= 24.0
                    and abs(p_box_j[2] - pbx[2]) <= 28.0
                    and abs(p_box_j[3] - pbx[3]) <= 28.0
                ):
                    coext_removed_pic_ids.add(pj)
                    if pic_el_j not in to_remove_els:
                        to_remove_els.append(pic_el_j)
                        stats["pics_hidden"] += 1

        def _dim_demoted_picture_for_contrast(
            pic_node: ET._Element,
            overlapped_els: list[ET._Element],
        ) -> None:
            bl_d = pic_node.find(f".//{{{A_NS}}}blip")
            rid_d = bl_d.get(f"{{{R_NS}}}embed", "") if bl_d is not None else ""
            if not rid_d:
                return
            mp_d = ""
            for rel_d in sl_rels:
                if rel_d.get("Id") == rid_d and rel_d.get("TargetMode") != "External":
                    mp_d = _resolve_rel(sp_part, rel_d.get("Target", ""))
                    break
            if not mp_d or mp_d not in zmap:
                return
            txt_lums = [
                lum
                for t_sp in overlapped_els
                for clr in t_sp.findall(f".//{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
                if (lum := _hex_luminance(clr.get("val", ""))) is not None
            ]
            use_dark_scrim = bool(slide_is_dark or not txt_lums or max(txt_lums) >= 0.28)
            try:
                with Image.open(io.BytesIO(zmap[mp_d])) as im_d:
                    has_alpha = im_d.mode in ("RGBA", "LA") or "transparency" in im_d.info
                    work = im_d.convert("RGBA" if has_alpha else "RGB")
                    arr = np.asarray(work, dtype=np.float32).copy()
                    if use_dark_scrim:
                        arr[..., :3] = arr[..., :3] * 0.52
                    else:
                        arr[..., :3] = arr[..., :3] * 0.45 + 255.0 * 0.55
                    out_im = Image.fromarray(np.clip(arr, 0.0, 255.0).astype(np.uint8))
                    bio_d = io.BytesIO()
                    if mp_d.lower().endswith(".png") or has_alpha:
                        out_im.save(bio_d, format="PNG", optimize=True)
                    else:
                        out_im.convert("RGB").save(bio_d, format="JPEG", quality=90, optimize=True)
                    zmap[mp_d] = bio_d.getvalue()
            except Exception:
                pass

        for pi, (pic_el, p_box) in enumerate(pic_items):
            if pi in coext_removed_pic_ids:
                continue
            p_meta = pic_layer_meta[pi]
            mp_cur = p_meta["mp"]
            has_svg_cur = p_meta["has_svg"]
            c_area_cur = p_meta["c_area"]
            a_frac_cur = p_meta["a_frac"]
            hard_vis_cur = p_meta["hard_vis"]
            grad_vis_cur = p_meta["grad_vis"]
            sampled_bg_cur = p_meta["sampled_bg"]
            is_primary_bg_layer = p_meta["is_primary_bg"]

            if pi in hide_pic_ids:
                if not is_primary_bg_layer:
                    if _is_opaque_card_photo(pic_el, p_box):
                        hidden_opaque_card_pics.append(p_box)
                    _remove_coextensive_backing_frames(p_box, pi)
                    if pic_el not in to_remove_els:
                        to_remove_els.append(pic_el)
                        stats["pics_hidden"] += 1
                continue

            if pi in pic_specs:
                pv = pic_specs[pi]
                if isinstance(pv, dict) and pv.get("hide"):
                    if not is_primary_bg_layer:
                        if _is_opaque_card_photo(pic_el, p_box):
                            hidden_opaque_card_pics.append(p_box)
                        _remove_coextensive_backing_frames(p_box, pi)
                        if pic_el not in to_remove_els:
                            to_remove_els.append(pic_el)
                            stats["pics_hidden"] += 1
                else:
                    # Never overwrite thin decorative gold-foil / metallic banner <p:sp>/<a:blipFill> pills with rectangular photos
                    asp_cur = max(p_box[2], p_box[3]) / max(1.0, min(p_box[2], p_box[3]))
                    if pic_el.tag.split("}")[-1] == "sp" and (min(p_box[2], p_box[3]) <= 44.0 or asp_cur >= 3.0):
                        continue
                    src_img = pv.get("src", "") if isinstance(pv, dict) else str(pv)
                    fit_m = pv.get("fit", "cover") if isinstance(pv, dict) else "cover"
                    kind_m = str((pv.get("kind") or pv.get("asset_kind") or "")).strip().lower() if isinstance(pv, dict) else ""
                    raw_blend = (pv.get("blend") or pv.get("blend_mode") or "auto") if isinstance(pv, dict) else "auto"
                    blend_m = (
                        "ui_device_frame"
                        if (raw_blend == "auto" and kind_m in ("ui_screenshot", "screenshot", "app_ui", "paper_figure"))
                        else raw_blend
                    )
                    acc_raw = pv.get("accent_rgb") if isinstance(pv, dict) else None
                    acc_rgb = (
                        (int(acc_raw[0]), int(acc_raw[1]), int(acc_raw[2]))
                        if isinstance(acc_raw, (list, tuple)) and len(acc_raw) == 3
                        else default_acc_rgb
                    )
                    is_cover_or_closing_sl = (s_idx == 1) or (s_idx == len(slide_parts) and len(slide_parts) >= 4)
                    has_clr_key_cur = bool(p_meta.get("has_clr_key"))
                    fg_subbox_cur = p_meta.get("fg_subbox")
                    is_floating_slot = bool(
                        eff_visual_mode != "scientific"
                        and kind_m not in ("ui_screenshot", "screenshot", "app_ui", "paper_figure")
                        and (
                            has_clr_key_cur
                            or a_frac_cur >= 0.12
                            or (is_cover_or_closing_sl and c_area_cur < 0.62 * s_area_total)
                        )
                    )
                    if (
                        has_clr_key_cur
                        and eff_visual_mode != "scientific"
                        and kind_m not in ("ui_screenshot", "screenshot", "app_ui", "paper_figure")
                        and raw_blend == "auto"
                    ):
                        blend_m = "cutout"
                        fit_m = "contain"
                    if fg_subbox_cur is not None and (has_clr_key_cur or str(blend_m).strip().lower() == "cutout"):
                        fx0, fy0, fw0, fh0 = fg_subbox_cur
                        # Clamp inside any enclosing column card frame so cutout never overflows bottom/sides of card
                        for d_ln_c, _d_el_c, (cx_c, cy_c, cw_c, ch_c) in nontext_decor_nodes:
                            if d_ln_c == "sp" and 180.0 <= cw_c <= 440.0 and 220.0 <= ch_c <= 460.0:
                                ix_c = max(0.0, min(fx0 + fw0, cx_c + cw_c) - max(fx0, cx_c))
                                iy_c = max(0.0, min(fy0 + fh0, cy_c + ch_c) - max(fy0, cy_c))
                                if (ix_c * iy_c) >= 0.50 * max(1.0, fw0 * fh0):
                                    nx0 = max(fx0, cx_c + 12.0)
                                    nx1 = min(fx0 + fw0, cx_c + cw_c - 12.0)
                                    ny1 = min(fy0 + fh0, cy_c + ch_c - 12.0)
                                    # Stay cleanly below top pill buttons inside the same card
                                    pills_bottom = cy_c + 10.0
                                    for _ks_p, _ke_p, (kx_p, ky_p, kw_p, kh_p) in kept_slot_items:
                                        if (
                                            cx_c - 4.0 <= kx_p + kw_p * 0.5 <= cx_c + cw_c + 4.0
                                            and cy_c <= ky_p <= cy_c + ch_c * 0.52
                                            and kh_p <= 52.0
                                        ):
                                            pills_bottom = max(pills_bottom, ky_p + kh_p + 8.0)
                                    ny0 = max(fy0, pills_bottom)
                                    if (nx1 - nx0) >= 60.0 and (ny1 - ny0) >= 60.0:
                                        fx0, fy0, fw0, fh0 = round(nx0, 1), round(ny0, 1), round(nx1 - nx0, 1), round(ny1 - ny0, 1)
                                    break
                        _shift_shape_world_pt(
                            pic_el,
                            dx=fx0 - p_box[0],
                            dy=fy0 - p_box[1],
                            dw=fw0 - p_box[2],
                            dh=fh0 - p_box[3],
                        )
                        p_box = (fx0, fy0, fw0, fh0)
                    if replace_picture_in_place(
                        pic_el,
                        src_img,
                        zmap,
                        sl_rels,
                        sp_part,
                        p_box,
                        pic_counter,
                        fit_mode=fit_m,
                        ct_defaults=ct_defaults,
                        blend_mode=blend_m,
                        is_dark_stage=slide_is_dark,
                        slide_size_pt=slide_size_pt,
                        accent_rgb=acc_rgb,
                        stage_bg_rgb=slide_stage_rgb,
                        is_floating_cutout=is_floating_slot,
                    ):
                        stats["pics_replaced"] += 1
                        is_cutout_result = bool(is_floating_slot or str(blend_m).strip().lower() == "cutout")
                        if kept_slot_items:
                            pic_top = pic_el
                            while pic_top.getparent() is not None and pic_top.getparent() is not sp_tree:
                                pic_top = pic_top.getparent()
                            can_move_pic = pic_top.getparent() is sp_tree and (
                                pic_top is pic_el or len(pic_top.findall(f".//{{{P_NS}}}sp")) == 0
                            )
                            if can_move_pic:
                                sp_children = list(sp_tree)
                                pic_dom_pos = sp_children.index(pic_top)
                                earliest_pos: Optional[int] = None
                                overlapped_text_els: list[ET._Element] = []
                                px0, py0, pw_p, ph_p = p_box
                                for _ksid_z, kel_z, (kx0, ky0, kw_k, kh_k) in kept_slot_items:
                                    if (kw_k * kh_k) >= 0.45 * s_area_total:
                                        continue
                                    k_txt = "".join(t.text or "" for t in kel_z.findall(f".//{{{A_NS}}}t")).strip()
                                    if not k_txt:
                                        continue
                                    ix = max(0.0, min(px0 + pw_p, kx0 + kw_k) - max(px0, kx0))
                                    iy = max(0.0, min(py0 + ph_p, ky0 + kh_k) - max(py0, ky0))
                                    ov_ratio = (ix * iy) / max(1.0, kw_k * kh_k)
                                    if ov_ratio < (0.10 if is_cutout_result else 0.25):
                                        continue
                                    k_top = kel_z
                                    while k_top.getparent() is not None and k_top.getparent() is not sp_tree:
                                        k_top = k_top.getparent()
                                    if k_top.getparent() is sp_tree and k_top is not pic_top:
                                        k_pos = sp_children.index(k_top)
                                        if pic_dom_pos > k_pos:
                                            overlapped_text_els.append(kel_z)
                                            if earliest_pos is None or k_pos < earliest_pos:
                                                earliest_pos = k_pos
                                if earliest_pos is not None:
                                    anchor_before = sp_children[earliest_pos]
                                    sp_tree.remove(pic_top)
                                    sp_tree.insert(list(sp_tree).index(anchor_before), pic_top)
                                    if not is_cutout_result:
                                        _dim_demoted_picture_for_contrast(pic_el, overlapped_text_els)
                continue

            # Unreplaced picture layers:
            # (a) If sole z=0 base background is a real-world donor photograph (streets/cars/buildings/objects),
            #     dissolve its recognizable donor content into a smooth native-hue atmospheric bokeh stage!
            if is_primary_bg_layer and slide_is_dark and not has_svg_cur and grad_vis_cur >= 8.2 and mp_cur in zmap:
                if mp_cur not in defocused_bg_media:
                    zmap[mp_cur] = _defocus_donor_photo_backdrop_blob(zmap[mp_cur], is_dark_stage=True)
                    defocused_bg_media.add(mp_cur)
                    _, _, _, slide_stage_rgb = _inspect_blob_layer_stats(zmap.get(mp_cur))
                continue

            # (b) If a stacked photographic donor scene/subject layer sits ABOVE an existing base background
            #     (e.g. ceramic artisan, clay hands, pottery shelves, donor human/product cutouts), strip it!
            if (
                not is_primary_bg_layer
                and has_slide_base_bg
                and not has_svg_cur
                and eff_visual_mode != "scientific"
                and (
                    (c_area_cur >= 0.58 * s_area_total and grad_vis_cur >= 7.8 and hard_vis_cur >= 0.11)
                    or (c_area_cur >= 0.16 * s_area_total and a_frac_cur >= 0.15 and grad_vis_cur >= 7.8 and hard_vis_cur >= 0.24)
                )
            ):
                if pic_el not in to_remove_els:
                    to_remove_els.append(pic_el)
                    stats["pics_hidden"] += 1
                continue

            # (c) Strip unreplaced blank pure-white placeholder <p:pic> rectangles (including SVG white frames) on dark flagship slides
            if (
                slide_is_dark
                and not is_primary_bg_layer
                and bool(mp_cur and mp_cur in zmap)
                and 1200.0 <= c_area_cur <= 0.35 * s_area_total
                and a_frac_cur < 0.15
                and grad_vis_cur < 1.8
                and (sampled_bg_cur[0] + sampled_bg_cur[1] + sampled_bg_cur[2]) / 3.0 >= 205.0
            ):
                _remove_coextensive_backing_frames(p_box, pi)
                if pic_el not in to_remove_els:
                    to_remove_els.append(pic_el)
                    stats["pics_hidden"] += 1

        # 2c. Remove unexposed large high-saturation solid dead placeholder blocks (<p:sp>, area >= 4800 pt^2, sat >= 0.65)
        #     that carry no text and do not back any kept text, chart, table, or kept/replaced foreground picture (Case 05/06/08).
        slide_cascade_pre = _SlideCascadeResolver(zmap, sp_part, sl_root, sl_rels)
        active_fg_pic_boxes = [
            p_box_fg
            for pi_fg, (pic_el_fg, p_box_fg) in enumerate(pic_items)
            if pic_el_fg not in to_remove_els
            and pi_fg not in hide_pic_ids
            and not pic_layer_meta[pi_fg]["is_primary_bg"]
            and (p_box_fg[2] * p_box_fg[3]) < 0.72 * s_area_total
        ]
        active_chart_tbl_boxes = [
            chart_boxes[ci_a] for ci_a in range(len(chart_boxes)) if ci_a not in {int(x) for x in sl_spec.get("hide_charts", [])}
        ] + [
            table_boxes[ti_a] for ti_a in range(len(table_boxes)) if ti_a not in {int(x) for x in sl_spec.get("hide_tables", [])}
        ]
        for d_ln_dead, d_el_dead, d_bx_dead in nontext_decor_nodes:
            if d_ln_dead != "sp" or d_el_dead in to_remove_els or _is_rewriter_engine_owned(d_el_dead, r_map):
                continue
            dead_w, dead_h = d_bx_dead[2], d_bx_dead[3]
            dead_area = dead_w * dead_h
            if dead_area < 4800.0 or dead_area >= 0.72 * s_area_total or min(dead_w, dead_h) < 32.0:
                continue
            sp_pr_dead = d_el_dead.find(f"{{{P_NS}}}spPr")
            if sp_pr_dead is None or sp_pr_dead.find(f"{{{A_NS}}}gradFill") is not None or sp_pr_dead.find(f"{{{A_NS}}}blipFill") is not None:
                continue
            sf_dead = sp_pr_dead.find(f"{{{A_NS}}}solidFill")
            dead_fill = (
                slide_cascade_pre.resolve_color_container(sf_dead)
                if sf_dead is not None
                else slide_cascade_pre.resolve_shape_or_group_fill(d_el_dead, d_bx_dead, d_bx_dead, r_map)
            )
            if dead_fill is None or dead_fill[1] < 0.72:
                continue
            dhx = dead_fill[0]
            dr_f, dg_f, db_f = int(dhx[0:2], 16) / 255.0, int(dhx[2:4], 16) / 255.0, int(dhx[4:6], 16) / 255.0
            mx_c, mn_c = max(dr_f, dg_f, db_f), min(dr_f, dg_f, db_f)
            hsv_sat = (mx_c - mn_c) / max(1e-6, mx_c)
            dead_lum = 0.2126 * dr_f + 0.7152 * dg_f + 0.0722 * db_f
            if hsv_sat < 0.65 or mx_c < 0.55 or (mx_c - mn_c) < 0.42 or dead_lum < 0.20:
                continue
            overlaps_kept_text = any(
                _box_inter_area(d_bx_dead, kbx_d) >= 16.0
                for _ks_d, kel_d, kbx_d in kept_slot_items
                if "".join(t.text or "" for t in kel_d.findall(f".//{{{A_NS}}}t")).strip()
            )
            if overlaps_kept_text:
                continue
            overlaps_chart_or_tbl = any(
                _box_inter_area(d_bx_dead, obx_d) >= 36.0
                for obx_d in active_chart_tbl_boxes
            )
            if overlaps_chart_or_tbl:
                continue
            overlaps_fg_pic = any(
                _box_inter_area(d_bx_dead, pbx_d) / max(1.0, min(dead_area, pbx_d[2] * pbx_d[3])) >= 0.25
                for pbx_d in active_fg_pic_boxes
            )
            if overlaps_fg_pic:
                continue
            to_remove_els.append(d_el_dead)

        # 2d. On Cover (S01) and Closing (last slide), strip unreplaced donor calligraphy wordmark <p:pic>
        #     or complex outlined-curve <a:custGeom> ghosts overlapping >= 25% with rewritten main title slots (Case 03/04/10).
        is_bookend_slide = (s_idx == 1) or (len(slide_parts) >= 2 and s_idx == len(slide_parts))
        if is_bookend_slide and rewritten_slot_ids:
            live_boxes_pre = {el_lb: bx_lb for _ln_lb, el_lb, bx_lb in _iter_tree_world(sp_tree)}
            rewritten_candidates: list[tuple[float, tuple[float, float, float, float]]] = []
            for ksid_b, kel_b, kbx_b in kept_slot_items:
                if ksid_b not in rewritten_slot_ids:
                    continue
                cur_bx_b = live_boxes_pre.get(kel_b, kbx_b)
                if cur_bx_b[2] <= 2.0 or cur_bx_b[3] <= 2.0:
                    continue
                szs_b = [
                    int(r.get("sz", "0")) / 100.0
                    for r in kel_b.findall(f".//{{{A_NS}}}rPr") + kel_b.findall(f".//{{{A_NS}}}defRPr")
                    if (r.get("sz") or "").isdigit() and int(r.get("sz", "0")) > 0
                ]
                max_pt_b = max(szs_b) if szs_b else 18.0
                rewritten_candidates.append((max_pt_b, cur_bx_b))

            hero_title_boxes = [bx_h for pt_h, bx_h in rewritten_candidates if pt_h >= 22.0 or bx_h[3] >= 42.0]
            if not hero_title_boxes and rewritten_candidates:
                top_pt, top_bx = max(rewritten_candidates, key=lambda it: it[0])
                if top_pt >= 18.0:
                    hero_title_boxes.append(top_bx)

            # Include union bounding box of any distributed single-char cover/closing calligraphy cluster
            for cl_b in slide_clusters:
                if cl_b.get("cluster_kind") == "merged_title":
                    m_boxes = [
                        live_boxes_pre.get(kel_m, kbx_m)
                        for ksid_m, kel_m, kbx_m in kept_slot_items
                        if ksid_m in set(cl_b.get("member_slot_ids") or []) and ksid_m in rewritten_slot_ids
                    ]
                    if len(m_boxes) >= 2:
                        ux0 = min(b[0] for b in m_boxes)
                        uy0 = min(b[1] for b in m_boxes)
                        ux1 = max(b[0] + b[2] for b in m_boxes)
                        uy1 = max(b[1] + b[3] for b in m_boxes)
                        hero_title_boxes.append((ux0, uy0, ux1 - ux0, uy1 - uy0))

            if hero_title_boxes:
                for pi_g, (pic_el_g, p_box_g) in enumerate(pic_items):
                    if (
                        pi_g in pic_specs
                        or pi_g in hide_pic_ids
                        or pic_el_g in to_remove_els
                        or pic_layer_meta[pi_g]["is_primary_bg"]
                        or _is_rewriter_engine_owned(pic_el_g, r_map)
                    ):
                        continue
                    p_area_g = p_box_g[2] * p_box_g[3]
                    if p_area_g < 2200.0 or p_area_g >= 0.35 * s_area_total:
                        continue
                    a_fr_g = pic_layer_meta[pi_g]["a_frac"]
                    gr_v_g = pic_layer_meta[pi_g]["grad_vis"]
                    if (a_fr_g < 0.10 and gr_v_g < 1.8) or (a_fr_g >= 0.92 and gr_v_g < 1.2):
                        continue
                    if any(
                        _box_inter_area(p_box_g, hbx) / max(1.0, min(p_area_g, hbx[2] * hbx[3])) >= 0.25
                        for hbx in hero_title_boxes
                    ):
                        to_remove_els.append(pic_el_g)
                        stats["pics_hidden"] += 1

                for d_ln_cg, d_el_cg, d_bx_cg in nontext_decor_nodes:
                    if d_ln_cg != "sp" or d_el_cg in to_remove_els or _is_rewriter_engine_owned(d_el_cg, r_map):
                        continue
                    cg_area = d_bx_cg[2] * d_bx_cg[3]
                    if cg_area < 1600.0 or cg_area >= 0.35 * s_area_total:
                        continue
                    if not _is_complex_outlined_glyph_shape(d_el_cg):
                        continue
                    if any(
                        _box_inter_area(d_bx_cg, hbx) / max(1.0, min(cg_area, hbx[2] * hbx[3])) >= 0.25
                        for hbx in hero_title_boxes
                    ):
                        to_remove_els.append(d_el_cg)

                for ch_cg_grp in list(sp_tree):
                    if ch_cg_grp.tag.split("}")[-1] != "grpSp" or ch_cg_grp in to_remove_els or _is_rewriter_engine_owned(ch_cg_grp, r_map):
                        continue
                    xf_cg = ch_cg_grp.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
                    if xf_cg is None or xf_cg.find(f"{{{A_NS}}}off") is None or xf_cg.find(f"{{{A_NS}}}ext") is None:
                        continue
                    gbx_cg = (
                        int(xf_cg.find(f"{{{A_NS}}}off").get("x", "0") or 0) / EMU_PER_PT,
                        int(xf_cg.find(f"{{{A_NS}}}off").get("y", "0") or 0) / EMU_PER_PT,
                        int(xf_cg.find(f"{{{A_NS}}}ext").get("cx", "0") or 0) / EMU_PER_PT,
                        int(xf_cg.find(f"{{{A_NS}}}ext").get("cy", "0") or 0) / EMU_PER_PT,
                    )
                    g_area_cg = gbx_cg[2] * gbx_cg[3]
                    if g_area_cg < 1600.0 or g_area_cg >= 0.35 * s_area_total:
                        continue
                    if _is_complex_outlined_glyph_shape(ch_cg_grp) and any(
                        _box_inter_area(gbx_cg, hbx) / max(1.0, min(g_area_cg, hbx[2] * hbx[3])) >= 0.25
                        for hbx in hero_title_boxes
                    ):
                        to_remove_els.append(ch_cg_grp)

        # Scrub donor crests across both scientific and flagship_3d modes (or replace/stamp user university emblem when --emblem is supplied)
        stamped_emblem_on_slide = False
        if not is_custom_user_template:
            for pi_e, (pic_el_e, p_box_e) in enumerate(pic_items):
                if (
                    pi_e not in pic_specs
                    and pi_e not in hide_pic_ids
                    and pic_el_e not in to_remove_els
                    and _is_academic_corner_emblem(
                        pic_el_e, p_box_e, slide_size_pt[0], slide_size_pt[1],
                        slide_idx=s_idx, total_slides=len(slide_parts), rmap=r_map,
                    )
                ):
                    to_remove_els.append(pic_el_e)
                    if emblem_media_part is not None and not stamped_emblem_on_slide:
                        max_sp_id += 1
                        _stamp_user_emblem_on_slide(sp_tree, sl_rels, sp_part, p_box_e, max_sp_id)
                        stats["emblems_placed"] += 1
                        stamped_emblem_on_slide = True
            for ch_e in list(sp_tree):
                if ch_e.tag.split("}")[-1] == "grpSp" and ch_e not in to_remove_els:
                    xf_e = ch_e.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
                    if xf_e is None:
                        xf_e = ch_e.find(f".//{{{A_NS}}}xfrm")
                    if xf_e is not None and xf_e.find(f"{{{A_NS}}}off") is not None and xf_e.find(f"{{{A_NS}}}ext") is not None:
                        off_e, ext_e = xf_e.find(f"{{{A_NS}}}off"), xf_e.find(f"{{{A_NS}}}ext")
                        bx_e = (
                            int(off_e.get("x", "0")) / EMU_PER_PT,
                            int(off_e.get("y", "0")) / EMU_PER_PT,
                            int(ext_e.get("cx", "0")) / EMU_PER_PT,
                            int(ext_e.get("cy", "0")) / EMU_PER_PT,
                        )
                        if _is_academic_corner_emblem(
                            ch_e, bx_e, slide_size_pt[0], slide_size_pt[1],
                            slide_idx=s_idx, total_slides=len(slide_parts), rmap=r_map,
                        ):
                            to_remove_els.append(ch_e)
                            if emblem_media_part is not None and not stamped_emblem_on_slide:
                                max_sp_id += 1
                                _stamp_user_emblem_on_slide(sp_tree, sl_rels, sp_part, bx_e, max_sp_id)
                                stats["emblems_placed"] += 1
                                stamped_emblem_on_slide = True
        if emblem_media_part is not None and s_idx == 1 and not stamped_emblem_on_slide:
            # Stamp crisp user university emblem in a non-overlapping top header corner on cover slide
            emb_h = 46.0
            emb_w = min(165.0, max(46.0, emb_h * emblem_aspect))
            cand_corners = [
                (slide_size_pt[0] - emb_w - 26.0, 18.0, emb_w, emb_h),
                (26.0, 18.0, emb_w, emb_h),
            ]
            chosen_corner = cand_corners[0]
            for cbx in cand_corners:
                overlaps_txt = any(
                    (min(cbx[0] + cbx[2], kbx[0] + kbx[2]) - max(cbx[0], kbx[0])) > 4.0
                    and (min(cbx[1] + cbx[3], kbx[1] + kbx[3]) - max(cbx[1], kbx[1])) > 4.0
                    for _ks, _ke, kbx in kept_slot_items
                )
                if not overlaps_txt:
                    chosen_corner = cbx
                    break
            max_sp_id += 1
            _stamp_user_emblem_on_slide(sp_tree, sl_rels, sp_part, chosen_corner, max_sp_id)
            stats["emblems_placed"] += 1

        hidden_charts = {int(i) for i in sl_spec.get("hide_charts", [])}
        hidden_tables = {int(i) for i in sl_spec.get("hide_tables", [])}
        to_remove_els.extend(chart_frames[i] for i in hidden_charts)
        to_remove_els.extend(table_items[i] for i in hidden_tables)
        # Release only relationships owned exclusively by deleted shapes. The
        # package reachability pass then prunes their charts, XLSX and images.
        removed_ids = {v for shape in to_remove_els for node in shape.iter()
                       for k, v in node.attrib.items() if k.startswith(f"{{{R_NS}}}")}
        for el_rm in to_remove_els:
            parent = el_rm.getparent()
            if parent is not None:
                parent.remove(el_rm)
        if removed_ids:
            removed_ids.difference_update(v for node in sl_root.iter() for k, v in node.attrib.items()
                                          if k.startswith(f"{{{R_NS}}}"))
            for rel in list(sl_rels):
                if rel.get("Id") in removed_ids:
                    sl_rels.remove(rel)

        # 2a-bis. Re-center badge text inside <p:grpSp> circles/medallions whose upper icon <p:pic> was hidden,
        # center wide summary captions spanning symmetric >=3 sibling badge rows, and rebalance 2-column vertical voids.
        removed_bottom_half_boxes = [
            p_box_rm
            for pi_rm, (pic_el_rm, p_box_rm) in enumerate(pic_items)
            if (pi_rm in hide_pic_ids or pi_rm in coext_removed_pic_ids or pic_el_rm in to_remove_els)
            and p_box_rm[1] >= slide_size_pt[1] * 0.52
            and 6000.0 <= (p_box_rm[2] * p_box_rm[3]) <= 0.25 * s_area_total
        ]
        # Refresh kept_slot_items boxes from live world coordinates (after badge widening)
        live_world_by_el = {el_w: bx_w for _ln_w, el_w, bx_w in _iter_tree_world(sp_tree)}
        kept_slot_items = [
            (ksid_r, kel_r, live_world_by_el.get(kel_r, sp_boxes.get(ksid_r, kbx_r)))
            for ksid_r, kel_r, kbx_r in kept_slot_items
            if kel_r.getparent() is not None
        ]
        for ksid_r, _kel_r, kbx_r in kept_slot_items:
            sp_boxes[ksid_r] = kbx_r

        # (i) Vertically & horizontally center single badge label inside a <p:grpSp> medallion after its icon pic was removed
        for _ln_g, grp_el, gbx in list(_iter_tree_world(sp_tree)):
            if _ln_g != "grpSp" or not (80.0 <= gbx[2] <= 230.0 and 80.0 <= gbx[3] <= 230.0):
                continue
            if len(grp_el.findall(f".//{{{P_NS}}}pic")) > 0:
                continue
            grp_slots = [
                (ks_g, ke_g, kb_g)
                for ks_g, ke_g, kb_g in kept_slot_items
                if ke_g in set(grp_el.findall(f".//{{{P_NS}}}sp"))
            ]
            if len(grp_slots) == 1:
                ks_g, ke_g, kb_g = grp_slots[0]
                dy_med = round((gbx[1] + (gbx[3] - kb_g[3]) * 0.5) - kb_g[1], 1)
                dx_med = round((gbx[0] + (gbx[2] - kb_g[2]) * 0.5) - kb_g[0], 1)
                if abs(dy_med) >= 4.0 or abs(dx_med) >= 3.0:
                    _shift_shape_world_pt(ke_g, dx=dx_med, dy=dy_med)
                    new_kb = (kb_g[0] + dx_med, kb_g[1] + dy_med, kb_g[2], kb_g[3])
                    sp_boxes[ks_g] = new_kb
                    kept_slot_items = [
                        (ks_g, ke_g, new_kb) if s_i == ks_g else (s_i, e_i, b_i)
                        for s_i, e_i, b_i in kept_slot_items
                    ]
                bp_g = ke_g.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr")
                if bp_g is not None:
                    bp_g.set("anchor", "ctr")

        # (ii) Center wide summary captions positioned symmetrically beneath/above a >=3-item horizontal sibling row
        horz_candidates = [
            (ks_h, ke_h, kb_h)
            for ks_h, ke_h, kb_h in kept_slot_items
            if 28.0 <= kb_h[2] <= 260.0 and 16.0 <= kb_h[3] <= 90.0 and kb_h[1] >= 100.0
        ]
        used_row_sids: set[str] = set()
        for i_r, (sid_a, _el_a, bx_a) in enumerate(horz_candidates):
            if sid_a in used_row_sids:
                continue
            row_grp = [(sid_a, _el_a, bx_a)]
            for j_r in range(i_r + 1, len(horz_candidates)):
                sid_b, el_b, bx_b = horz_candidates[j_r]
                if (
                    abs((bx_b[1] + bx_b[3] * 0.5) - (bx_a[1] + bx_a[3] * 0.5)) <= 16.0
                    and max(bx_a[2], bx_b[2]) <= min(bx_a[2], bx_b[2]) * 1.35 + 8.0
                    and abs((bx_b[0] + bx_b[2] * 0.5) - (bx_a[0] + bx_a[2] * 0.5)) >= 55.0
                ):
                    row_grp.append((sid_b, el_b, bx_b))
            if len(row_grp) >= 3:
                for s_m, _, _ in row_grp:
                    used_row_sids.add(s_m)
                rx0 = min(b[0] for _, _, b in row_grp)
                rx1 = max(b[0] + b[2] for _, _, b in row_grp)
                ry1 = max(b[1] + b[3] for _, _, b in row_grp)
                row_span_w = rx1 - rx0
                row_cx = (rx0 + rx1) * 0.5
                for ks_c, ke_c, kb_c in list(kept_slot_items):
                    if ks_c in used_row_sids:
                        continue
                    cap_cx = kb_c[0] + kb_c[2] * 0.5
                    if (
                        kb_c[2] >= max(240.0, row_span_w * 0.68)
                        and kb_c[3] <= 115.0
                        and abs(cap_cx - row_cx) <= 44.0
                        and -8.0 <= (kb_c[1] - ry1) <= 95.0
                    ):
                        ps_c = ke_c.findall(f".//{{{A_NS}}}p")
                        if 1 <= len(ps_c) <= 3:
                            max_p_u = max(
                                (cjk_units("".join(t.text or "" for t in p_c.findall(f".//{{{A_NS}}}t")).strip()) for p_c in ps_c),
                                default=0.0,
                            )
                            if max_p_u <= 22.0:
                                bp_c = ke_c.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr")
                                if bp_c is not None:
                                    bp_c.set("wrap", "square")
                                for p_c in ps_c:
                                    ppr_c = p_c.find(f"{{{A_NS}}}pPr")
                                    if ppr_c is None:
                                        ppr_c = ET.Element(f"{{{A_NS}}}pPr")
                                        p_c.insert(0, ppr_c)
                                    ppr_c.set("algn", "ctr")
                                dx_cap = round(row_cx - cap_cx, 1)
                                if abs(dx_cap) >= 3.0:
                                    _shift_shape_world_pt(ke_c, dx=dx_cap)
                                    sp_boxes[ks_c] = (kb_c[0] + dx_cap, kb_c[1], kb_c[2], kb_c[3])

        # (iii) Rebalance 2-column vertical void when >=2 bottom-half placeholder frames were removed on one side
        if len(removed_bottom_half_boxes) >= 2:
            rm_right = [b for b in removed_bottom_half_boxes if (b[0] + b[2] * 0.5) >= slide_size_pt[0] * 0.50]
            rm_left = [b for b in removed_bottom_half_boxes if (b[0] + b[2] * 0.5) < slide_size_pt[0] * 0.50]
            target_right = len(rm_right) >= 2 and len(rm_left) == 0
            target_left = len(rm_left) >= 2 and len(rm_right) == 0
            if target_right or target_left:
                left_max_y = 0.0
                right_max_y = 0.0
                top_shapes_with_box: list[tuple[ET._Element, tuple[float, float, float, float]]] = []
                for ch_top in list(sp_tree):
                    ln_top = ch_top.tag.split("}")[-1]
                    if ln_top in ("nvGrpSpPr", "grpSpPr", "extLst"):
                        continue
                    bx_top = live_world_by_el.get(ch_top)
                    if bx_top is None or bx_top[2] >= slide_size_pt[0] * 0.80 or bx_top[1] < 130.0:
                        continue
                    top_shapes_with_box.append((ch_top, bx_top))
                    cx_top = bx_top[0] + bx_top[2] * 0.5
                    if cx_top < slide_size_pt[0] * 0.48:
                        left_max_y = max(left_max_y, bx_top[1] + bx_top[3])
                    elif cx_top > slide_size_pt[0] * 0.52:
                        right_max_y = max(right_max_y, bx_top[1] + bx_top[3])
                gap_y = (left_max_y - right_max_y) if target_right else (right_max_y - left_max_y)
                if gap_y >= 115.0:
                    shift_base = round(min(46.0, gap_y * 0.28), 1)
                    for ch_s, bx_s in top_shapes_with_box:
                        cx_s = bx_s[0] + bx_s[2] * 0.5
                        on_target_side = (cx_s > slide_size_pt[0] * 0.50) if target_right else (cx_s < slide_size_pt[0] * 0.50)
                        if on_target_side and bx_s[1] >= 138.0:
                            extra_low = 14.0 if bx_s[1] >= 260.0 else 0.0
                            _shift_shape_world_pt(ch_s, dy=shift_base + extra_low)

        # 2b. Card Photo-Void Vertical Reflow: when interior card photos are hidden without replacement,
        # re-center below-card column text straight into the vacated glowing card frames so cards never sit blank.
        if hidden_opaque_card_pics and kept_slot_items:
            unfilled_pics = [
                pb for pb in hidden_opaque_card_pics
                if not any(
                    (pb[0] - 8.0 <= kx0 + kw_k * 0.5 <= pb[0] + pb[2] + 8.0)
                    and (pb[1] - 6.0 <= ky0 + kh_k * 0.5 <= pb[1] + pb[3] + 6.0)
                    for _ks, _ke, (kx0, ky0, kw_k, kh_k) in kept_slot_items
                )
            ]
            moved_sids: set[str] = set()
            # Mode A: Directly horizontally-aligned vertical stack beneath OR above each hidden photo
            for px0, py0, pw_p, ph_p in sorted(unfilled_pics, key=lambda b: b[0]):
                py1 = py0 + ph_p
                col_slots = [
                    (ksid, kel, kbx)
                    for ksid, kel, kbx in kept_slot_items
                    if ksid not in moved_sids
                    and kbx[2] < 400.0
                    and (px0 - 18.0 <= (kbx[0] + kbx[2] * 0.5) <= px0 + pw_p + 18.0)
                    and (
                        (py1 - 22.0 <= kbx[1] <= py1 + 175.0)
                        or (kbx[1] >= 105.0 and (py0 - 195.0 <= (kbx[1] + kbx[3]) <= py0 + 22.0))
                    )
                    and (
                        kel.getparent() is None
                        or kel.getparent().tag.split("}")[-1] != "grpSp"
                        or kel.getparent().find(f"{{{P_NS}}}cxnSp") is None
                    )
                ]
                if col_slots:
                    grp_y0 = min(b[1] for _, _, b in col_slots)
                    grp_y1 = max(b[1] + b[3] for _, _, b in col_slots)
                    grp_h = max(18.0, grp_y1 - grp_y0)
                    span_y0 = min(py0, grp_y0)
                    span_y1 = max(py1, grp_y1)
                    total_span = max(grp_h, span_y1 - span_y0)
                    target_y0 = span_y0 + (total_span - grp_h) * 0.44
                    dy_shift = round(target_y0 - grp_y0, 1)
                    if abs(dy_shift) >= 18.0:
                        for ksid, kel, kbx in col_slots:
                            _shift_shape_world_pt(kel, dy=dy_shift)
                            sp_boxes[ksid] = (kbx[0], kbx[1] + dy_shift, kbx[2], kbx[3])
                            moved_sids.add(ksid)

            # Mode B: Row of N>=2 hidden card photos paired 1:1 with N below-card caption clusters (e.g. S04)
            rem_pics = sorted(
                [
                    pb for pb in unfilled_pics
                    if not any(
                        (pb[0] - 8.0 <= sp_boxes[ks][0] + sp_boxes[ks][2] * 0.5 <= pb[0] + pb[2] + 8.0)
                        and (pb[1] - 6.0 <= sp_boxes[ks][1] + sp_boxes[ks][3] * 0.5 <= pb[1] + pb[3] + 30.0)
                        for ks, _, _ in kept_slot_items
                    )
                ],
                key=lambda b: b[0],
            )
            if len(rem_pics) >= 2 and (max(b[1] for b in rem_pics) - min(b[1] for b in rem_pics)) <= 28.0:
                row_py1 = max(b[1] + b[3] for b in rem_pics)
                below_cands = sorted(
                    [
                        (ksid, kel, kbx)
                        for ksid, kel, kbx in kept_slot_items
                        if ksid not in moved_sids
                        and kbx[2] < 360.0
                        and (row_py1 + 10.0 <= kbx[1] <= row_py1 + 165.0)
                    ],
                    key=lambda it: it[2][0],
                )
                clusters: list[list[tuple[str, ET._Element, tuple[float, float, float, float]]]] = []
                for item_c in below_cands:
                    icx = item_c[2][0] + item_c[2][2] * 0.5
                    if clusters and abs(icx - (clusters[-1][0][2][0] + clusters[-1][0][2][2] * 0.5)) <= 95.0:
                        clusters[-1].append(item_c)
                    else:
                        clusters.append([item_c])
                if len(clusters) == len(rem_pics):
                    orphan_connector_els: list[ET._Element] = []
                    for (px0, py0, pw_p, ph_p), cl_items in zip(rem_pics, clusters):
                        gx0 = min(b[0] for _, _, b in cl_items)
                        gx1 = max(b[0] + b[2] for _, _, b in cl_items)
                        gy0 = min(b[1] for _, _, b in cl_items)
                        gy1 = max(b[1] + b[3] for _, _, b in cl_items)
                        dx_s = round((px0 + pw_p * 0.5) - (gx0 + gx1) * 0.5, 1)
                        dy_s = round((py0 + ph_p * 0.5) - (gy0 + gy1) * 0.5, 1)
                        parent_grps: set[ET._Element] = set()
                        for ksid, kel, kbx in cl_items:
                            _shift_shape_world_pt(kel, dx=dx_s, dy=dy_s)
                            sp_boxes[ksid] = (kbx[0] + dx_s, kbx[1] + dy_s, kbx[2], kbx[3])
                            moved_sids.add(ksid)
                            for p_node in kel.findall(f".//{{{A_NS}}}p"):
                                ppr = p_node.find(f"{{{A_NS}}}pPr")
                                if ppr is None:
                                    ppr = ET.Element(f"{{{A_NS}}}pPr")
                                    p_node.insert(0, ppr)
                                ppr.set("algn", "ctr")
                            if kel.getparent() is not None and kel.getparent().tag.split("}")[-1] == "grpSp":
                                parent_grps.add(kel.getparent())
                        for pgrp in parent_grps:
                            for ch_g in list(pgrp):
                                ln_g = ch_g.tag.split("}")[-1]
                                if ln_g == "cxnSp":
                                    orphan_connector_els.append(ch_g)
                                elif ln_g == "sp":
                                    tx_g = "".join(t.text or "" for t in ch_g.findall(f".//{{{A_NS}}}t")).strip()
                                    if not tx_g:
                                        orphan_connector_els.append(ch_g)
                    for oc_el in orphan_connector_els:
                        if oc_el.getparent() is not None:
                            oc_el.getparent().remove(oc_el)

        # 3. Native tables (+ auto-remove floating overlay text & Gantt bar shapes colliding onto rewritten table cells)
        tbl_specs = {int(k): v for k, v in sl_spec.get("tables", {}).items()}
        tbl_hdr_hex = None if slide_is_dark else str(pal_for_slide.primary)
        for ti, tbl_el in enumerate(table_items):
            if ti not in hidden_tables and ti in tbl_specs and update_table_in_place(tbl_el, tbl_specs[ti], font_profile, header_bg_hex=tbl_hdr_hex):
                stats["tables_updated"] += 1
                if ti < len(table_boxes):
                    tx0, ty0, tw_b, th_b = table_boxes[ti]
                    tbl_node = tbl_el.find(f".//{{{A_NS}}}tbl")
                    non_empty_header = False
                    if tbl_node is not None:
                        tr0 = tbl_node.find(f"{{{A_NS}}}tr")
                        if tr0 is not None:
                            non_empty_header = sum(
                                1 for tc in tr0.findall(f"{{{A_NS}}}tc")
                                if "".join(t.text or "" for t in tc.findall(f".//{{{A_NS}}}t")).strip()
                            ) >= 2
                    if non_empty_header:
                        for sid_o, sp_o in sp_items:
                            if sp_o.getparent() is None or sid_o in hide_slot_ids:
                                continue
                            raw_sv = by_key.get(sid_o)
                            if isinstance(raw_sv, dict) and raw_sv.get("keep_over_table"):
                                continue
                            bx_o = sp_boxes.get(sid_o)
                            if bx_o and bx_o[2] < tw_b * 0.65 and bx_o[3] < th_b * 0.55:
                                scx, scy = bx_o[0] + bx_o[2] * 0.5, bx_o[1] + bx_o[3] * 0.5
                                if (tx0 + 6.0) <= scx <= (tx0 + tw_b - 6.0) and (ty0 + 3.0) <= scy <= (ty0 + th_b - 3.0):
                                    sp_o.getparent().remove(sp_o)
                        for d_ln_t, d_el_t, d_bx_t in nontext_decor_nodes:
                            if d_ln_t == "sp" and d_el_t.getparent() is not None and d_bx_t[2] < tw_b * 0.78 and d_bx_t[3] < th_b * 0.36:
                                dcx, dcy = d_bx_t[0] + d_bx_t[2] * 0.5, d_bx_t[1] + d_bx_t[3] * 0.5
                                if (tx0 + 6.0) <= dcx <= (tx0 + tw_b - 6.0) and (ty0 + 6.0) <= dcy <= (ty0 + th_b - 6.0):
                                    d_el_t.getparent().remove(d_el_t)

                    # Shrink column/table highlight frames (<p:sp>, e.g. Case 10 S10 orange column box) to align with trimmed table bottom
                    ext_tbl_now = tbl_el.find(f"{{{P_NS}}}xfrm/{{{A_NS}}}ext")
                    new_th_b = (
                        int(ext_tbl_now.get("cy", "0")) / EMU_PER_PT
                        if (ext_tbl_now is not None and (ext_tbl_now.get("cy") or "").isdigit())
                        else th_b
                    )
                    if 12.0 <= new_th_b < th_b - 4.0:
                        table_boxes[ti] = (tx0, ty0, tw_b, new_th_b)
                        live_tbl_world = {el_tw: bx_tw for _ln_tw, el_tw, bx_tw in _iter_tree_world(sp_tree)}
                        for ln_hl, el_hl, bx_hl in list(_iter_tree_world(sp_tree)):
                            if ln_hl != "sp" or el_hl.getparent() is None:
                                continue
                            sx0, sy0, sw0, sh0 = live_tbl_world.get(el_hl, bx_hl)
                            if not (
                                sx0 >= tx0 - 18.0
                                and (sx0 + sw0) <= (tx0 + tw_b + 18.0)
                                and (ty0 - 28.0) <= sy0 <= (ty0 + 44.0)
                                and (sy0 + sh0) > (ty0 + new_th_b + 6.0)
                                and (sy0 + sh0) <= (ty0 + th_b + 38.0)
                            ):
                                continue
                            hl_txt = "".join(t.text or "" for t in el_hl.findall(f".//{{{A_NS}}}t")).strip()
                            if hl_txt and cjk_units(hl_txt) > 10.0:
                                continue
                            orig_bot_pad = min(8.0, max(0.0, (sy0 + sh0) - (ty0 + th_b)))
                            target_sh = max(18.0, (ty0 + new_th_b + orig_bot_pad) - sy0)
                            if target_sh < sh0 - 3.0:
                                _shift_shape_world_pt(el_hl, dh=round(target_sh - sh0, 1))

        # 4. Native Excel charts (+ 3D holographic pedestal & peak callout badge)
        ch_specs = {int(k): v for k, v in sl_spec.get("charts", {}).items()}
        for ci, (c_part, x_part) in enumerate(chart_items):
            if ci in hidden_charts:
                continue
            c_box_i = chart_boxes[ci] if ci < len(chart_boxes) else None
            if ci not in ch_specs:
                # Scrub donor legend/title text on unrewritten decorative mini-charts so donor labels never leak
                is_dec_ch = bool(s_idx == 1 or (c_box_i and (c_box_i[2] < 195.0 or c_box_i[3] < 115.0)))
                if is_dec_ch and c_part in zmap:
                    c_dec_root = ET.fromstring(zmap[c_part])
                    dec_changed = False
                    for dec_tag in ("legend", "title"):
                        for dec_node in list(c_dec_root.findall(f".//{{{C_NS}}}{dec_tag}")):
                            if dec_node.getparent() is not None:
                                dec_node.getparent().remove(dec_node)
                                dec_changed = True
                    if dec_changed:
                        zmap[c_part] = ET.tostring(c_dec_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                continue
            c_spec_i = ch_specs[ci]
            if isinstance(c_spec_i, dict) and (
                c_spec_i.get("chart_type") not in (None, "", "auto")
                or c_spec_i.get("categories") is not None
                or c_spec_i.get("series") is not None
            ):
                if c_spec_i.get("categories") is not None or c_spec_i.get("series") is not None:
                    c_issues = validate_chart_data(c_spec_i)
                    if c_issues:
                        chart_data_errors.append({"slide": s_idx, "chart_idx": ci, "issues": c_issues})
                        continue
            has_overlapping_header_slot = False
            if c_box_i is not None:
                cx0_b, cy0_b, cw_b, ch_b = c_box_i
                c_title_empty = not str(c_spec_i.get("title") or "").strip() if isinstance(c_spec_i, dict) else True
                max_hdr_bottom = cy0_b
                for _ks_h, ke_h, (kx0_h, ky0_h, kw_h, kh_h) in kept_slot_items:
                    x_ov = min(cx0_b + cw_b, kx0_h + kw_h) - max(cx0_b, kx0_h)
                    if x_ov >= min(cw_b, kw_h) * 0.35 and (cy0_b - 58.0 <= ky0_h <= cy0_b + 32.0) and kh_h <= 58.0:
                        has_overlapping_header_slot = True
                    bp_h = ke_h.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr")
                    is_horz_h = bp_h is None or (bp_h.get("vert") or "horz") in ("horz", "")
                    kcx_h = kx0_h + kw_h * 0.5
                    in_top_band = (
                        (cy0_b - 10.0 <= ky0_h <= cy0_b + 32.0)
                        or (cy0_b - 24.0 <= ky0_h < cy0_b and (ky0_h + kh_h) > cy0_b + 1.0)
                    )
                    if (
                        is_horz_h
                        and kh_h <= 42.0
                        and (cx0_b - 15.0 <= kcx_h <= cx0_b + cw_b + 15.0)
                        and in_top_band
                    ):
                        has_overlapping_header_slot = True
                        max_hdr_bottom = max(max_hdr_bottom, ky0_h + kh_h + 2.0)
                if c_title_empty and max_hdr_bottom > cy0_b + 0.5:
                    dy_ch = round(max_hdr_bottom - cy0_b, 2)
                    if (ch_b - dy_ch) >= 120.0 and ci < len(chart_frames):
                        _shift_shape_world_pt(chart_frames[ci], dy=dy_ch, dh=-dy_ch)
                        c_box_i = (cx0_b, round(cy0_b + dy_ch, 2), cw_b, round(ch_b - dy_ch, 2))
                        if ci < len(chart_boxes):
                            chart_boxes[ci] = c_box_i
            if update_chart_in_place(
                zmap,
                c_part,
                x_part,
                c_spec_i,
                font_profile,
                is_dark_stage=slide_is_dark,
                palette_name=resolved_style_hint,
                ct_defaults=ct_defaults,
                chart_box_pt=c_box_i,
                suppress_internal_title=has_overlapping_header_slot,
            ):
                stats["charts_updated"] += 1
                # Auto-remove floating donor pie-callout text boxes colliding inside rewritten standalone chart plot box
                if isinstance(c_spec_i, dict) and c_spec_i.get("chart_type") not in (None, "", "auto") and c_box_i is not None:
                    cx0_o, cy0_o, cw_o, ch_o = c_box_i
                    for sid_co, sp_co in sp_items:
                        if sp_co.getparent() is None or sid_co in hide_slot_ids:
                            continue
                        raw_cv = by_key.get(sid_co)
                        if isinstance(raw_cv, dict) and raw_cv.get("keep_over_chart"):
                            continue
                        bx_co = sp_boxes.get(sid_co)
                        if bx_co and bx_co[2] < cw_o * 0.62 and bx_co[3] < ch_o * 0.48:
                            ccx, ccy = bx_co[0] + bx_co[2] * 0.5, bx_co[1] + bx_co[3] * 0.5
                            if (cx0_o + 6.0 <= ccx <= cx0_o + cw_o - 6.0) and (cy0_o + 22.0 <= ccy <= cy0_o + ch_o - 6.0):
                                sp_co.getparent().remove(sp_co)
                if isinstance(c_spec_i, dict) and c_box_i is not None:
                    cx_pt, cy_pt, cw_pt, ch_pt = c_box_i
                    cx_in, cy_in, cw_in, ch_in = cx_pt / 72.0, cy_pt / 72.0, cw_pt / 72.0, ch_pt / 72.0
                    raw_ct = str(c_spec_i.get("chart_type") or "").strip().lower()
                    eff_ct = CHART_TYPE_ALIASES.get(raw_ct, raw_ct)
                    if eff_ct and eff_ct != "auto" and cw_in >= 2.3 and ch_in >= 1.55:
                        raw_ser_c = c_spec_i.get("series")
                        ser_for_ov = (
                            [{"name": str(k), "values": list(v)} for k, v in raw_ser_c.items()]
                            if isinstance(raw_ser_c, dict)
                            else (raw_ser_c or [])
                        )
                        ov_spec_dict = dict(c_spec_i)
                        ov_spec_dict["chart_type"] = eff_ct
                        ov_spec_dict["series"] = ser_for_ov
                        raw_arrow = c_spec_i.get("show_trend_arrow", False)
                        ov_style = str(c_spec_i.get("overlay_style") or "auto").strip().lower()
                        want_arrow = bool(raw_arrow is True or (raw_arrow == "auto" and ov_style not in ("none", "auto")) or ov_style not in ("none", "auto"))
                        trend_info = (
                            analyze_chart_trend(
                                eff_ct,
                                list(c_spec_i.get("categories") or []),
                                ser_for_ov,
                            )
                            if want_arrow
                            else None
                        )
                        anchor_node = chart_frames[ci]
                        while anchor_node.getparent() is not None and anchor_node.getparent() is not sp_tree:
                            anchor_node = anchor_node.getparent()
                        max_sp_id = mount_chart_visual_overlays(
                            sp_tree,
                            sl_rels,
                            zmap,
                            max_sp_id + 1,
                            pal_for_slide,
                            callout_font,
                            chart_type=eff_ct,
                            chart_frame_el=anchor_node,
                            gf_box_in=(cx_in, cy_in, cw_in, ch_in),
                            container_box_in=(cx_in, cy_in, cw_in, ch_in),
                            show_pedestal=bool(c_spec_i.get("show_pedestal", True)),
                            trend_info=trend_info,
                            name_prefix=f"openppt_s{s_idx}_ch{ci}",
                            pedestal_name=f"openppt_chart_pedestal_{ci}",
                            chart_spec=ov_spec_dict,
                            has_internal_title=bool(str(c_spec_i.get("title") or "").strip()),
                        )
                        ct_defaults.setdefault("png", "image/png")

                        # Also mount explicit peak_callout badge if requested and not already covered by peak_crown
                        callout_txt = resolve_peak_callout(
                            c_spec_i.get("peak_callout"),
                            c_spec_i.get("categories"),
                            ser_for_ov,
                            str(c_spec_i.get("unit") or ""),
                        )
                        if callout_txt and ov_style != "peak_crown" and trend_info is None:
                            res_f, _ = substitute_cjk_or_latin_font(callout_font)
                            m_txt = measure_text(callout_txt, res_f, 10.5, 4.0, 0.34, bold=True, margin_in=0.0, leading=1.15)
                            badge_w = round(max(1.20, min(min(3.6, cw_in * 0.45), m_txt["max_width_pt"] / 72.0 + 0.36)), 3)
                            badge_h = 0.32
                            badge_x = round(cx_in + cw_in - badge_w - 0.14, 4)
                            badge_y = round(max(0.25, cy_in + 0.06), 4)
                            badge_fg = (
                                pal_for_slide.highlight
                                if wcag_contrast(pal_for_slide.highlight, pal_for_slide.card_bg) >= 4.5
                                else ("FFFFFF" if slide_is_dark else best_text_on(pal_for_slide.card_bg, light_hex="FFFFFF", dark_hex=pal_for_slide.primary))
                            )
                            max_sp_id += 1
                            badge_sp = make_shape_sp(
                                max_sp_id,
                                f"openppt_chart_peak_callout_{ci}",
                                badge_x,
                                badge_y,
                                badge_w,
                                badge_h,
                                prst="roundRect",
                                corner_radius_in=0.16,
                                solid_hex=pal_for_slide.card_bg,
                                solid_alpha=0.95 if slide_is_dark else 0.98,
                                border_hex=pal_for_slide.highlight,
                                border_pt=1.25,
                                border_alpha=0.95,
                                glow_hex=pal_for_slide.highlight if slide_is_dark else None,
                                glow_rad_pt=6.0,
                                glow_alpha=0.35,
                            )
                            attach_text_body(
                                badge_sp,
                                [callout_txt],
                                font_family=callout_font,
                                font_pt=10.0,
                                min_font_pt=8.0,
                                bold=True,
                                color_hex=badge_fg,
                                align="ctr",
                                anchor="ctr",
                                l_ins_in=0.08,
                                r_ins_in=0.08,
                                t_ins_in=0.02,
                                b_ins_in=0.02,
                                box_in=(badge_w, badge_h),
                                leading=1.15,
                                space_after_pt=0.0,
                            )
                            sp_tree.append(badge_sp)

        # 5. True local background luminance resolution & white-on-white / dark-on-dark auto self-healing
        healed_cnt = _heal_slide_local_text_contrast(
            zmap,
            sp_part,
            sl_root,
            sl_rels,
            slide_size_pt,
            pal_for_slide,
        )
        stats["contrast_runs_healed"] = stats.get("contrast_runs_healed", 0) + healed_cnt

        zmap[sp_part] = ET.tostring(sl_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        zmap[rels_p] = ET.tostring(sl_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")

    # Refresh Default Content_Types cleanly BEFORE Override elements per ECMA-376
    existing_exts = {(el.get("Extension") or "").lower() for el in ct_root if el.tag.split("}")[-1] == "Default"}
    for ext_k, ct_v in sorted(ct_defaults.items()):
        if ext_k and ext_k not in existing_exts:
            d_el = ET.Element(f"{{{CT_NS}}}Default", Extension=ext_k, ContentType=ct_v)
            ct_root.insert(0, d_el)
    zmap["[Content_Types].xml"] = ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    stats["font_parts_normalized"] = normalize_package_fonts(zmap, font_profile, embedded_fonts=embedded_fonts)
    stats["privacy_sanitize"] = sanitize_pptx_zmap(
        zmap,
        title=str(spec.get("title") or "OpenPPT Presentation"),
        strip_corner_logos=not is_custom_user_template or bool(spec.get("strip_corner_logos", False)),
    )
    slim_stats = _slim_oversized_package_media(zmap)
    stats["media_slimmed"] = slim_stats["media_slimmed"]
    stats["media_bytes_saved"] = slim_stats["media_bytes_saved"]

    stats.pop("_defocused_bg_parts", None)
    dest_p.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(str(dest_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    c_for_visual = c_data if isinstance(c_data, dict) else extract_slot_contract(src_p)
    audit = audit_faithful_pptx(dest_p, extra_forbidden=merged_extra_forbidden, contract=c_for_visual)
    visual_audit = verify_visual_assets(spec, c_for_visual, mode=eff_visual_mode)
    audit["visual_audit"] = visual_audit
    audit["visual_issues"] = int(visual_audit.get("visual_issues", 0))
    audit["chart_issues"] = chart_data_errors
    audit["cluster_char_issues"] = cluster_char_errors
    audit["hard_issues"] = int(audit.get("hard_issues", 0)) + len(chart_data_errors) + len(cluster_char_errors)
    if not bool(spec.get("allow_visual_warnings", False)):
        audit["hard_issues"] = int(audit.get("hard_issues", 0)) + audit["visual_issues"]
    return {
        "out_pptx": str(dest_p),
        "slides": len(slide_parts),
        **stats,
        "visual_audit": visual_audit,
        "audit": audit,
    }


def audit_faithful_pptx(
    pptx_path: str | Path,
    *,
    extra_forbidden: Optional[list[str]] = None,
    contract: Optional[dict[str, Any]] = None,
) -> dict[str, Any]:
    """Audit rewritten PPTX for template leaks, middle dots, structural mismatches, blank voids, duplicate charts, and OOXML health."""
    p = Path(pptx_path)
    patterns = list(FORBIDDEN_PATTERNS) + [str(x) for x in (extra_forbidden or []) if str(x).strip()]
    leaks: list[dict[str, Any]] = []
    middle_dots = 0
    timing_nodes = 0
    audio_parts = 0
    empty_ext_lsts = 0
    unmapped_rids = 0
    duplicate_charts: list[dict[str, Any]] = []
    scene_mismatches: list[dict[str, Any]] = []
    hollow_slides: list[dict[str, Any]] = []
    layout_warnings: list[dict[str, Any]] = []
    chart_fingerprints: dict[tuple[Any, ...], tuple[int, str]] = {}

    with zipfile.ZipFile(str(p), "r") as z:
        zmap = {n: z.read(n) for n in z.namelist() if not n.endswith("/")}

    _prune_embedded_fonts_in_zmap(zmap)
    embedded_fonts = _extract_embedded_fonts(zmap)
    allowed_fonts = VERIFIED_WIN_FONTS | THEME_OR_SYMBOL_FONTS | embedded_fonts
    unverified_fonts: set[str] = set()

    audio_parts = sum(1 for k in zmap if k.lower().endswith((".mp3", ".wav", ".m4a", ".mp4")))
    slide_parts, (sw_aud, sh_aud) = _slide_paths_and_size(zmap)
    total_sl_aud = len(slide_parts)
    slide_area_aud = max(1.0, sw_aud * sh_aud)
    scene_by_slide_aud = {
        int(it["slide"]): str(it.get("target_scene") or "")
        for it in ((contract.get("slide_scenes") if isinstance(contract, dict) else None) or [])
        if isinstance(it, dict) and "slide" in it
    }
    is_custom_tpl_aud = bool(isinstance(contract, dict) and contract.get("custom_user_template"))

    for s_idx, sp_part in enumerate(slide_parts, start=1):
        root = ET.fromstring(zmap[sp_part])
        timing_nodes += len(root.findall(f".//{{{P_NS}}}timing"))
        empty_ext_lsts += sum(1 for ex in root.findall(f".//{{{A_NS}}}extLst") if len(ex) == 0)

        for ft_tag in ("ea", "latin"):
            for f_el in root.findall(f".//{{{A_NS}}}{ft_tag}"):
                tf = (f_el.get("typeface") or "").strip()
                if tf and tf not in allowed_fonts:
                    unverified_fonts.add(tf)

        rels_p = _rels_path(sp_part)
        rids: set[str] = set()
        if rels_p in zmap:
            rids = {r.get("Id") or "" for r in ET.fromstring(zmap[rels_p])}
        for node in root.iter():
            for ak, av in node.attrib.items():
                if ak in (f"{{{R_NS}}}embed", f"{{{R_NS}}}link", f"{{{R_NS}}}id") and av not in rids:
                    unmapped_rids += 1

        texts = ["".join(t.text or "" for t in sp.findall(f".//{{{A_NS}}}t")) for sp in root.findall(f".//{{{P_NS}}}sp")]
        tbl_texts = ["".join(t.text or "" for t in tc.findall(f".//{{{A_NS}}}t")) for tc in root.findall(f".//{{{A_NS}}}tc")]
        chart_texts: list[str] = []
        r_map_aud: dict[str, str] = {}
        if rels_p in zmap:
            for r_el in ET.fromstring(zmap[rels_p]):
                if r_el.get("TargetMode") != "External":
                    r_map_aud[r_el.get("Id") or ""] = _resolve_rel(sp_part, r_el.get("Target", ""))

        # Inspect spatial occupancy, overcrowding, scene structure, and chart data fingerprints
        sp_tree_aud = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        active_boxes: list[tuple[float, float, float, float]] = []
        nonempty_text_cnt = 0
        vis_chart_cnt = 0
        vis_table_cnt = 0
        vis_content_pic_cnt = 0
        if sp_tree_aud is not None:
            for ln_a, el_a, bx_a in _iter_tree_world(sp_tree_aud):
                ax, ay, aw, ah = bx_a
                if aw <= 2.0 or ah <= 2.0 or ax >= sw_aud - 2.0 or ay >= sh_aud - 2.0:
                    continue
                if ln_a == "sp":
                    tx_a = "".join(t.text or "" for t in el_a.findall(f".//{{{A_NS}}}t")).strip()
                    if tx_a:
                        nonempty_text_cnt += 1
                        active_boxes.append(bx_a)
                        # Check severe text overcrowding inside bounded multi-char text boxes
                        u_a = cjk_units(tx_a)
                        if u_a >= 8.0 and aw >= 40.0 and ah >= 16.0:
                            sz_list_a = [
                                int(r.get("sz", "0")) / 100.0
                                for r in el_a.findall(f".//{{{A_NS}}}rPr")
                                if (r.get("sz") or "").isdigit() and int(r.get("sz", "0")) > 0
                            ]
                            pt_a = max(sz_list_a) if sz_list_a else 12.0
                            est_text_area = u_a * (pt_a * 1.06) * (pt_a * 1.32)
                            if est_text_area > (aw * ah) * 2.05:
                                layout_warnings.append({
                                    "slide": s_idx,
                                    "type": "overcrowded_textbox",
                                    "sample": tx_a[:22],
                                    "detail": f"第 {s_idx} 页文本框内容超出物理框面积约 {est_text_area / max(1.0, aw * ah):.1f} 倍，可能发生拥挤或遮挡",
                                })
                elif ln_a == "pic":
                    p_area = aw * ah
                    if 1600.0 <= p_area < 0.58 * slide_area_aud:
                        vis_content_pic_cnt += 1
                        active_boxes.append(bx_a)
                elif ln_a == "graphicFrame":
                    if el_a.find(f".//{{{A_NS}}}tbl") is not None:
                        vis_table_cnt += 1
                        active_boxes.append(bx_a)
                    ch_el_f = el_a.find(f".//{{{C_NS}}}chart")
                    if ch_el_f is not None:
                        is_dec_f = aw < 195.0 or ah < 115.0 or s_idx == 1
                        if not is_dec_f:
                            vis_chart_cnt += 1
                        active_boxes.append(bx_a)

        sc_aud = scene_by_slide_aud.get(s_idx, "cover" if s_idx == 1 else ("closing" if s_idx == total_sl_aud else ""))
        is_content_aud = s_idx not in (1, total_sl_aud) and sc_aud not in ("cover", "toc", "closing", "section_divider")
        if is_content_aud and not is_custom_tpl_aud:
            if sc_aud == "comparison_table" and vis_table_cnt == 0 and nonempty_text_cnt < 6:
                scene_mismatches.append({
                    "slide": s_idx,
                    "scene": sc_aud,
                    "detail": f"第 {s_idx} 页目标场景为 comparison_table，但无表格且仅有 {nonempty_text_cnt} 个文本块（疑似抽到封面/过渡页）",
                    "action": f"运行 openppt swap-slide --slide {s_idx} --scene comparison_table 更换带真实表格的母版页",
                })
            elif nonempty_text_cnt <= 1 and vis_chart_cnt == 0 and vis_table_cnt == 0 and vis_content_pic_cnt == 0:
                hollow_slides.append({
                    "slide": s_idx,
                    "scene": sc_aud,
                    "detail": f"第 {s_idx} 页内容几乎全空（文本块={nonempty_text_cnt}，图表/表格/配图=0）",
                    "action": f"补充槽位内容或运行 openppt swap-slide --slide {s_idx} 换页",
                })

        # Grid occupancy check on content slides (24x14 coarse body grid over y in [16%..90%])
        if is_content_aud and active_boxes:
            gx_n, gy_n = 24, 14
            grid = np.zeros((gy_n, gx_n), dtype=bool)
            by0_pt, by1_pt = sh_aud * 0.16, sh_aud * 0.90
            bh_pt = max(1.0, by1_pt - by0_pt)
            for bx0, by0, bw0, bh0 in active_boxes:
                ix0 = max(0, min(gx_n - 1, int(((bx0) / max(1.0, sw_aud)) * gx_n)))
                ix1 = max(0, min(gx_n, int(((bx0 + bw0) / max(1.0, sw_aud)) * gx_n) + 1))
                iy0 = max(0, min(gy_n - 1, int(((by0 - by0_pt) / bh_pt) * gy_n)))
                iy1 = max(0, min(gy_n, int(((by0 + bh0 - by0_pt) / bh_pt) * gy_n) + 1))
                if by0 + bh0 > by0_pt and by0 < by1_pt:
                    grid[iy0:iy1, ix0:ix1] = True
            cov_frac = float(grid.mean())
            left_frac = float(grid[:, : gx_n // 2 - 1].mean())
            right_frac = float(grid[:, gx_n // 2 + 1 :].mean())
            if cov_frac < 0.08 and vis_chart_cnt == 0 and vis_table_cnt == 0 and vis_content_pic_cnt == 0:
                hollow_slides.append({
                    "slide": s_idx,
                    "scene": sc_aud,
                    "coverage_pct": round(cov_frac * 100.0, 1),
                    "detail": f"第 {s_idx} 页主体有效面积占比仅 {cov_frac * 100.0:.1f}%，存在严重炸页留空",
                })
            elif (left_frac == 0.0 and right_frac >= 0.18) or (right_frac == 0.0 and left_frac >= 0.18):
                empty_half = "左半幅" if left_frac == 0.0 else "右半幅"
                layout_warnings.append({
                    "slide": s_idx,
                    "scene": sc_aud,
                    "type": "half_slide_empty_void",
                    "detail": f"第 {s_idx} 页{empty_half}无任何文字、图表或内容配图，建议检查是否漏填图片或用 swap-slide 换页",
                })

        for ch_ref_a in root.findall(f".//{{{C_NS}}}chart"):
            cp_a = r_map_aud.get(ch_ref_a.get(f"{{{R_NS}}}id", ""), "")
            if cp_a and cp_a in zmap:
                c_rt_a = ET.fromstring(zmap[cp_a])
                has_lg_a = c_rt_a.find(f".//{{{C_NS}}}legend") is not None
                for t_a in c_rt_a.findall(f".//{{{C_NS}}}title//{{{A_NS}}}t"):
                    if t_a.text:
                        chart_texts.append(t_a.text)
                cats_fp: list[str] = []
                for str_c in c_rt_a.findall(f".//{{{C_NS}}}cat//{{{C_NS}}}v"):
                    if str_c.text:
                        chart_texts.append(str_c.text)
                        cats_fp.append(str_c.text.strip())
                if has_lg_a:
                    for ser_v in c_rt_a.findall(f".//{{{C_NS}}}ser/{{{C_NS}}}tx//{{{C_NS}}}v"):
                        if ser_v.text:
                            chart_texts.append(ser_v.text)
                # Fingerprint numeric series values on non-decorative charts to catch duplicate copy-pasted charts
                if s_idx > 1:
                    ser_nums: list[tuple[float, ...]] = []
                    for ser_node in c_rt_a.findall(f".//{{{C_NS}}}ser"):
                        pts_num: list[float] = []
                        for nv in ser_node.findall(f"./{{{C_NS}}}val//{{{C_NS}}}pt/{{{C_NS}}}v") + ser_node.findall(f"./{{{C_NS}}}yVal//{{{C_NS}}}pt/{{{C_NS}}}v"):
                            try:
                                pts_num.append(round(float(nv.text or "0"), 4))
                            except Exception:
                                pass
                        if len(pts_num) >= 2:
                            ser_nums.append(tuple(pts_num))
                    if ser_nums:
                        fp_key = (tuple(cats_fp[:12]), tuple(ser_nums))
                        if fp_key in chart_fingerprints:
                            prev_sl, prev_cp = chart_fingerprints[fp_key]
                            if prev_cp != cp_a:
                                duplicate_charts.append({
                                    "slides": [prev_sl, s_idx],
                                    "charts": [prev_cp, cp_a],
                                    "detail": f"第 {prev_sl} 页与第 {s_idx} 页存在数据完全重复的图表，请提供差异化指标或隐藏冗余图表",
                                })
                        else:
                            chart_fingerprints[fp_key] = (s_idx, cp_a)
        full_s = "\n".join(texts + tbl_texts + chart_texts)
        middle_dots += full_s.count("\u00b7") + full_s.count("\u30fb")
        for pat in patterns:
            if pat.lower() in full_s.lower():
                leaks.append({"slide": s_idx, "pattern": pat})

    for ch_part, blob in zmap.items():
        if ch_part.startswith(("ppt/charts/", "ppt/theme/theme")) and ch_part.endswith(".xml"):
            c_root = ET.fromstring(blob)
            for ft_tag in ("ea", "latin"):
                for f_el in c_root.findall(f".//{{{A_NS}}}{ft_tag}"):
                    tf = (f_el.get("typeface") or "").strip()
                    if tf and tf not in allowed_fonts:
                        unverified_fonts.add(tf)

    # Verify layout and master relationship integrity so COM never hits 0x80070570
    for aux_part, blob in zmap.items():
        if not (
            aux_part.endswith(".xml")
            and aux_part.startswith(("ppt/slideLayouts/slideLayout", "ppt/slideMasters/slideMaster"))
        ):
            continue
        aux_root = ET.fromstring(blob)
        aux_rels_p = _rels_path(aux_part)
        aux_rids = {r.get("Id") or "" for r in ET.fromstring(zmap[aux_rels_p])} if aux_rels_p in zmap else set()
        for node in aux_root.iter():
            for ak, av in node.attrib.items():
                if ak in (f"{{{R_NS}}}embed", f"{{{R_NS}}}link", f"{{{R_NS}}}id") and av not in aux_rids:
                    unmapped_rids += 1

    sorted_unverified = sorted(unverified_fonts)
    priv = audit_pptx_privacy(p)
    privacy_issues = int(priv.get("privacy_issues", 0))
    return {
        "slides": len(slide_parts),
        "size_mb": round(p.stat().st_size / (1024 * 1024), 2),
        "leaks": leaks,
        "leak_count": len(leaks),
        "middle_dots": middle_dots,
        "timing_nodes": timing_nodes,
        "audio_parts": audio_parts,
        "empty_ext_lsts": empty_ext_lsts,
        "unmapped_rids": unmapped_rids,
        "unverified_fonts": sorted_unverified,
        "duplicate_charts": duplicate_charts,
        "scene_mismatches": scene_mismatches,
        "hollow_slides": hollow_slides,
        "layout_warnings": layout_warnings,
        "privacy": priv,
        "privacy_issues": privacy_issues,
        "hard_issues": (
            len(leaks)
            + middle_dots
            + timing_nodes
            + audio_parts
            + unmapped_rids
            + len(sorted_unverified)
            + privacy_issues
            + len(duplicate_charts)
            + len(scene_mismatches)
            + len(hollow_slides)
        ),
    }

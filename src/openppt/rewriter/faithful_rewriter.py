"""Lossless in-place OOXML rewriter for assembled template decks and comprehensive post-audit."""
from __future__ import annotations

import copy
from dataclasses import replace as dc_replace
import inspect
import io
import json
from pathlib import Path
import posixpath
import re
import tempfile
from typing import Any, Optional, Sequence
import zipfile

from lxml import etree as ET
import numpy as np
import openpyxl
from PIL import Image

from ..engines import charts_tables as _charts_tables_mod
from ..engines.charts_tables import (
    VIEW3D_CHART_TYPES,
    analyze_chart_trend,
    build_standalone_chart_parts,
    mount_chart_visual_overlays,
)
from ..ir import CHART_TYPE_ALIASES, CHART_TYPES_ALL, resolve_peak_callout, validate_chart_data
from ..ooxml.package import A_NS, C_NS, CT_NS, P_NS, R_NS, REL_NS
from ..ooxml.primitives import attach_text_body, make_shape_sp
from ..ooxml.typography import measure_text, substitute_cjk_or_latin_font
from ..palettes import (
    Palette,
    best_text_on,
    clamp_hex,
    enforce_text_contrast,
    get_palette,
    harmonious_text_color_on,
    relative_luminance,
    wcag_contrast,
)
from ..assembler.shell_harmonizer import (
    _prune_dangling_connectors,
    detect_layout_top_nav,
    harmonize_layout_top_nav_tree,
    scrub_layout_master_donor_chrome,
)
from ..components.registry import instantiate_motif_component, render_visual_component
from ..privacy.sanitizer import CORNER_BRAND_RE, INSTITUTION_RE, audit_pptx_privacy, sanitize_pptx_zmap
from ..visuals.visual_compositor import composite_replacement_image
from ..visuals.visual_constraints import audit_visual_submission, verify_visual_assets
from .slot_contract import (
    _analyze_media_semantics,
    _extract_theme_colors,
    _iter_tree_world,
    _rels_path,
    _resolve_color_el,
    _resolve_rel,
    _slide_paths_and_size,
    cjk_units,
    extract_slot_contract,
)
from .spec_validator import validate_and_autofix_rewrite_spec

EMU_PER_PT = 12700.0
_GENERIC_BODY_EMBEDDED_FONTS_LOW: frozenset[str] = frozenset({
    "等线",
    "等线 light",
    "dengxian",
    "dengxian light",
    "微软雅黑",
    "微软雅黑 light",
    "microsoft yahei",
    "microsoft yahei light",
    "microsoft yahei ui",
    "宋体",
    "新宋体",
    "simsun",
    "nsimsun",
    "黑体",
    "simhei",
    "华文细黑",
    "stxihei",
    "楷体",
    "kaiti",
    "仿宋",
    "fangsong",
    "calibri",
    "calibri light",
    "arial",
    "times new roman",
    "consolas",
})
_ZIP_STORED_EXTS = (
    ".png", ".jpg", ".jpeg", ".webp", ".gif",
    ".fntdata", ".odttf", ".ttf", ".otf",
    ".xlsx", ".xlsm", ".mp4", ".mp3", ".wav", ".m4a",
)

ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"

# Symbol and theme-reference font tokens left untouched
SYMBOL_BULLET_FONTS: set[str] = {
    "Wingdings",
    "Wingdings 2",
    "Wingdings 3",
    "Webdings",
    "Symbol",
    "Arial Unicode MS",
    "ZapfDingbats",
}

THEME_OR_SYMBOL_FONTS: set[str] = {
    "+mj-ea",
    "+mn-ea",
    "+mj-lt",
    "+mn-lt",
    *SYMBOL_BULLET_FONTS,
}

_PRESERVED_BULLET_FONTS: set[str] = {
    *THEME_OR_SYMBOL_FONTS,
    "Arial",
    "Calibri",
    "Times New Roman",
    "Segoe UI Symbol",
}

_PUA_BULLET_FALLBACK: dict[str, str] = {
    "\uf06c": "•",
    "\uf06e": "▪",
    "\uf071": "▪",
    "\uf075": "◆",
    "\uf076": "❖",
    "\uf0a7": "▪",
    "\uf0b7": "•",
    "\uf0d8": "▸",
    "\uf0fc": "✓",
}


def _is_symbol_font(face: Optional[str]) -> bool:
    f = (face or "").strip()
    if not f:
        return False
    low = f.lower()
    return f in SYMBOL_BULLET_FONTS or low.startswith(("wingding", "webding", "symbol", "zapfdingbat"))


def _is_preserved_bullet_font(face: Optional[str]) -> bool:
    f = (face or "").strip()
    return _is_symbol_font(f) or f in _PRESERVED_BULLET_FONTS


def _replace_orphan_pua_bullets(text: str) -> str:
    if not text:
        return text
    changed = False
    chars: list[str] = []
    for ch in text:
        if 0xF000 <= ord(ch) <= 0xF0FF:
            chars.append(_PUA_BULLET_FALLBACK.get(ch, "•"))
            changed = True
        else:
            chars.append(ch)
    return "".join(chars) if changed else text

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
    "思源宋体 CN Heavy": "Source Han Serif CN Heavy",
    "Source Han Serif SC Heavy": "Noto Serif SC Bold",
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
    "华文细黑",
    "STXihei",
    "SimSun",
    "宋体",
    "KaiTi",
    "楷体",
    "FangSong",
    "仿宋",
    "DengXian",
    "DengXian Light",
    "等线",
    "等线 Light",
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
    "Calibri Light",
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
    r"(熊猫办公|千库网|千图网|包图网|摄图网|稻壳儿|优品PPT|第一PPT|51ppt|tudou|iban|sheji99|半刻不晚|寻创设计)",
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


def _insert_fill_into_rpr(rpr: ET._Element, fill_el: ET._Element) -> None:
    """Insert a DrawingML fill element in strict ECMA-376 `<a:rPr>` order (right after `<a:ln>`)."""
    for fill_tag in ("solidFill", "gradFill", "noFill", "pattFill", "blipFill", "grpFill"):
        for old in list(rpr.findall(f"{{{A_NS}}}{fill_tag}")):
            rpr.remove(old)
    ln_tag = f"{{{A_NS}}}ln"
    pos = 0
    for idx, ch in enumerate(rpr):
        if ch.tag == ln_tag:
            pos = idx + 1
    rpr.insert(pos, fill_el)


def _set_typeface(
    rpr: ET._Element,
    ea_font: str,
    latin_font: str,
    cs_font: Optional[str] = None,
) -> None:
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
    eff_cs = cs_font or latin_font
    for off, (tname, face) in enumerate((("latin", latin_font), ("ea", ea_font), ("cs", eff_cs))):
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
    """Select size/weight/brush-aware `(ea_font, latin_font)` pair while preserving verified designer fonts."""
    fp = _coerce_font_profile(font_profile)
    mapped_orig = _map_font_alias(orig_font) if orig_font else ""
    dense_small_body = pt < 16.0 and (text_u > 18.0 or (is_sentence and pt < 15.0))
    if dense_small_body:
        ea = fp["body_bold_ea"] if is_bold else fp["body_ea"]
        lat = fp["body_latin"]
        if ea in FORBIDDEN_BODY_DISPLAY_FONTS:
            ea = "HarmonyOS Sans SC Medium" if is_bold else "HarmonyOS Sans SC"
        if lat in FORBIDDEN_BODY_DISPLAY_FONTS:
            lat = "HarmonyOS Sans SC"
        return (ea, lat)

    # Preserve intentional designer display/calligraphy fonts on >=16pt headings and subtitles
    if mapped_orig in FORBIDDEN_BODY_DISPLAY_FONTS and pt >= 16.0:
        return (mapped_orig, fp["display_latin"])

    low = (orig_font or "").lower()

    is_brush = any(
        k in orig_font
        for k in ("新手书", "手书", "行楷", "镇魂", "流云", "春风", "夏行", "飞云", "飞龙", "悠然", "狂草", "毛笔")
    )
    if is_brush:
        return (fp["hero_brush_ea"], fp["display_latin"])

    is_heavy = any(k in low for k in ("heavy", "black", "粗", "金刚", "标题", "冠黑", "奥运", "w27"))
    is_medium = any(k in low for k in ("medium", "bold", "semibold", "w7", "w21", "旗黑", "雅宋"))
    if pt >= float(fp["display_min_pt"]) or (pt >= 18.0 and (is_heavy or is_bold)):
        return (fp["display_ea"], fp["display_latin"])
    if is_bold or pt >= 16.5 or is_medium:
        return (fp["heading_ea"] if pt >= 16.5 else fp["body_bold_ea"], fp["heading_latin"] if pt >= 16.5 else fp["body_latin"])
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
            sf = ET.Element(f"{{{A_NS}}}solidFill")
            ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hex_c)
            _insert_fill_into_rpr(rpr, sf)

    ea_el = rpr.find(f"{{{A_NS}}}ea")
    lat_el = rpr.find(f"{{{A_NS}}}latin")
    cs_el = rpr.find(f"{{{A_NS}}}cs")
    orig_ea = ea_el.get("typeface", "").strip() if ea_el is not None else ""
    orig_lat = lat_el.get("typeface", "").strip() if lat_el is not None else ""
    orig_cs = cs_el.get("typeface", "").strip() if cs_el is not None else ""
    if lat_el is not None and orig_lat in ("+mj-ea", "+mn-ea"):
        orig_lat = "+mj-lt" if orig_lat == "+mj-ea" else "+mn-lt"
        lat_el.set("typeface", orig_lat)
    if cs_el is not None and orig_cs in ("+mj-ea", "+mn-ea"):
        orig_cs = "+mj-lt" if orig_cs == "+mj-ea" else "+mn-lt"
        cs_el.set("typeface", orig_cs)
    if ea_el is not None and orig_ea in ("+mj-lt", "+mn-lt"):
        orig_ea = "+mj-ea" if orig_ea == "+mj-lt" else "+mn-ea"
        ea_el.set("typeface", orig_ea)
    orig_any = orig_ea or orig_lat
    if (orig_any in THEME_OR_SYMBOL_FONTS or _is_symbol_font(orig_lat) or _is_symbol_font(orig_ea)) and not font_ea_override and not font_latin_override:
        if (orig_ea in THEME_OR_SYMBOL_FONTS or not orig_ea) and (orig_lat in THEME_OR_SYMBOL_FONTS or not orig_lat):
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

    final_ea = _map_font_alias(font_ea_override) if font_ea_override else (orig_ea if _is_symbol_font(orig_ea) else picked_ea)
    if font_latin_override:
        final_lat = _map_font_alias(font_latin_override)
    elif _is_symbol_font(orig_lat):
        final_lat = orig_lat
    elif font_ea_override and font_ea_override in VERIFIED_WIN_FONTS:
        final_lat = final_ea
    else:
        final_lat = picked_lat
    final_cs = orig_cs if _is_symbol_font(orig_cs) else final_lat
    _set_typeface(rpr, final_ea, final_lat, cs_font=final_cs)


_SPLIT_NUM_UNIT_RE = re.compile(
    r"^\s*([+\-<>≤≥≈~]?\s*\d+(?:[.,:/\-]\d+)?(?:\s*[-~～至]\s*\d+(?:[.,]\d+)?)?)\s*"
    r"(%|‰|\+|x|X|倍\+|倍|%\+|万\+|亿\+|亿元|万元|亿|万|元|毫秒|秒|ms|s|Hz|kHz|MHz|GHz|dB|GB|MB|TB|KB|km|m|nm|°|℃|个月|小时|分|天|年|月|周|时|个|项|家|篇|起|例|次|人|位|台|套|款|种|条|步|级|类)\s*$"
)


def _rpr_pt(rpr: Optional[ET._Element], fallback_pt: float) -> float:
    if rpr is not None and (rpr.get("sz") or "").isdigit():
        return int(rpr.get("sz", "0")) / 100.0
    return fallback_pt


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
    box_w_pt: Optional[float] = None,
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

    first_r_tmp = p_el.find(f"{{{A_NS}}}r")
    first_rpr_tmp = first_r_tmp.find(f"{{{A_NS}}}rPr") if first_r_tmp is not None else None
    run_pt_hint = (
        int(first_rpr_tmp.get("sz")) / 100.0
        if (first_rpr_tmp is not None and (first_rpr_tmp.get("sz") or "").isdigit())
        else (
            int(template_rPr.get("sz")) / 100.0
            if (template_rPr is not None and (template_rPr.get("sz") or "").isdigit())
            else def_pt
        )
    )
    eff_line_spc_pct = line_spc_pct
    if eff_line_spc_pct is None and text_u >= 15.0 and run_pt_hint <= 18.0 and (sz_override is None or float(sz_override) <= 18.0):
        old_ls = ppr_existing.find(f"{{{A_NS}}}lnSpc") if ppr_existing is not None else None
        spc_pct_el = old_ls.find(f"{{{A_NS}}}spcPct") if old_ls is not None else None
        cur_spc_val = int(spc_pct_el.get("val", "0")) if spc_pct_el is not None and (spc_pct_el.get("val") or "").isdigit() else 0
        if cur_spc_val < 120000:
            eff_line_spc_pct = 128

    eff_algn_override = algn_override
    if eff_algn_override is None and box_w_pt is not None:
        donor_algn = ppr_existing.get("algn") if ppr_existing is not None else None
        clean_s = clean_text.strip()
        if donor_algn in ("just", "dist") and (
            (0.0 < box_w_pt < 235.0)
            or (len(clean_s) <= 14 and any(ch.isdigit() or ch == "%" for ch in clean_s))
        ):
            eff_algn_override = "l"

    if eff_algn_override is not None or eff_line_spc_pct is not None:
        ppr = ppr_existing
        if ppr is None:
            ppr = ET.Element(f"{{{A_NS}}}pPr")
            p_el.insert(0, ppr)
        if eff_algn_override is not None:
            ppr.set("algn", str(eff_algn_override))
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

    # Detect split-font number + unit donor runs (e.g. "200" 32pt + "%" 14pt) BEFORE removing old runs
    orig_ne_runs: list[tuple[ET._Element, str]] = []
    for r_orig in p_el.findall(f"{{{A_NS}}}r"):
        r_txt = "".join(t.text or "" for t in r_orig.findall(f"{{{A_NS}}}t"))
        if r_txt.strip():
            orig_ne_runs.append((r_orig, r_txt))

    split_match: Optional[tuple[str, str]] = None
    unit_run_rpr: Optional[ET._Element] = None
    if "\n" not in clean_text and len(orig_ne_runs) >= 2:
        lead_txt = "".join(t for _, t in orig_ne_runs[:-1]).strip()
        unit_r_orig, unit_txt_orig = orig_ne_runs[-1]
        r0_rpr_orig = orig_ne_runs[0][0].find(f"{{{A_NS}}}rPr")
        r1_rpr_orig = unit_r_orig.find(f"{{{A_NS}}}rPr")
        sz_big = _rpr_pt(r0_rpr_orig, def_pt)
        sz_small = _rpr_pt(r1_rpr_orig, def_pt)
        if (
            sz_big > 0.0
            and sz_small > 0.0
            and sz_small <= 0.72 * sz_big
            and any(ch.isdigit() for ch in lead_txt)
            and len(unit_txt_orig.strip()) <= 5
            and not unit_txt_orig.strip().isdigit()
        ):
            m_split = _SPLIT_NUM_UNIT_RE.match(clean_text)
            if m_split is not None:
                num_part = m_split.group(1).strip()
                unit_part = m_split.group(2).strip()
                split_match = (num_part, unit_part)
                unit_run_rpr = copy.deepcopy(r1_rpr_orig) if r1_rpr_orig is not None else copy.deepcopy(run_rpr)
                unit_sz_ovr = (
                    max(6.0, round(float(sz_override) * (sz_small / sz_big), 1))
                    if sz_override is not None
                    else None
                )
                _normalize_rpr(
                    unit_run_rpr,
                    font_profile,
                    sz_override=unit_sz_ovr,
                    bold_override=bold_override,
                    spc_override=spc_override,
                    color_override=color_override,
                    font_ea_override=font_ea_override,
                    font_latin_override=font_latin_override,
                    min_pt_floor=min_pt_floor,
                    scale_factor=scale_factor,
                    fallback_pt=sz_small,
                    text_u=cjk_units(unit_part),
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
    if split_match is not None and unit_run_rpr is not None:
        r_num = ET.Element(f"{{{A_NS}}}r")
        r_num.append(copy.deepcopy(run_rpr))
        t_num = ET.SubElement(r_num, f"{{{A_NS}}}t")
        t_num.text = split_match[0]
        p_el.insert(insert_idx, r_num)
        insert_idx += 1

        r_unit = ET.Element(f"{{{A_NS}}}r")
        r_unit.append(copy.deepcopy(unit_run_rpr))
        t_unit = ET.SubElement(r_unit, f"{{{A_NS}}}t")
        t_unit.text = split_match[1]
        p_el.insert(insert_idx, r_unit)
        insert_idx += 1
    else:
        for li, line_str in enumerate(lines):
            if li > 0:
                br = ET.Element(f"{{{A_NS}}}br")
                br.append(copy.deepcopy(run_rpr))
                p_el.insert(insert_idx, br)
                insert_idx += 1
            r_el = ET.Element(f"{{{A_NS}}}r")
            r_el.append(copy.deepcopy(run_rpr))
            t_el = ET.SubElement(r_el, f"{{{A_NS}}}t")
            t_el.text = line_str
            p_el.insert(insert_idx, r_el)
            insert_idx += 1


def _group_chain_transforms(sp: ET._Element) -> list[tuple[float, float, float, float, float, float]]:
    """Return outermost-to-innermost `(ox, oy, ecx, ecy, cox, coy, cecx, cecy)` group affine tuples."""
    chain = []
    cur = sp.getparent()
    while cur is not None:
        if cur.tag.endswith("}grpSp"):
            gxf = cur.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
            if gxf is not None:
                off = gxf.find(f"{{{A_NS}}}off")
                ext = gxf.find(f"{{{A_NS}}}ext")
                coff = gxf.find(f"{{{A_NS}}}chOff")
                cext = gxf.find(f"{{{A_NS}}}chExt")
                if off is not None and ext is not None and coff is not None and cext is not None:
                    ecx = float(ext.get("cx", "0") or 0)
                    ecy = float(ext.get("cy", "0") or 0)
                    cecx = float(cext.get("cx", "0") or 0)
                    cecy = float(cext.get("cy", "0") or 0)
                    if ecx > 0 and ecy > 0 and cecx > 0 and cecy > 0:
                        chain.append((
                            float(off.get("x", "0") or 0),
                            float(off.get("y", "0") or 0),
                            ecx,
                            ecy,
                            float(coff.get("x", "0") or 0),
                            float(coff.get("y", "0") or 0),
                            cecx,
                            cecy,
                        ))
        cur = cur.getparent()
    chain.reverse()
    return chain


def _set_or_nudge_world_box(
    sp: ET._Element,
    *,
    target_box_pt: Optional[Sequence[float]] = None,
    dx: float = 0.0,
    dy: float = 0.0,
    dw: float = 0.0,
    dh: float = 0.0,
) -> Optional[tuple[float, float, float, float]]:
    """Set or nudge `<p:sp>` geometry in true slide-world points, accounting for parent `<p:grpSp>` scaling."""
    xf = sp.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
    if xf is None:
        return None
    off = xf.find(f"{{{A_NS}}}off")
    ext = xf.find(f"{{{A_NS}}}ext")
    if off is None or ext is None:
        return None
    chain = _group_chain_transforms(sp)

    lx = float(off.get("x", "0") or 0)
    ly = float(off.get("y", "0") or 0)
    lw = float(ext.get("cx", "0") or 0)
    lh = float(ext.get("cy", "0") or 0)

    # Forward local -> world (EMU)
    wx, wy, ww, wh = lx, ly, lw, lh
    for ox, oy, ecx, ecy, cox, coy, cecx, cecy in reversed(chain):
        wx = ox + (wx - cox) * (ecx / cecx)
        wy = oy + (wy - coy) * (ecy / cecy)
        ww = ww * (ecx / cecx)
        wh = wh * (ecy / cecy)

    if target_box_pt is not None and len(target_box_pt) >= 4:
        nwx = float(target_box_pt[0]) * EMU_PER_PT
        nwy = float(target_box_pt[1]) * EMU_PER_PT
        nww = max(EMU_PER_PT, float(target_box_pt[2]) * EMU_PER_PT)
        nwh = max(EMU_PER_PT, float(target_box_pt[3]) * EMU_PER_PT)
    else:
        nwx = wx + dx * EMU_PER_PT
        nwy = wy + dy * EMU_PER_PT
        nww = max(EMU_PER_PT, ww + dw * EMU_PER_PT)
        nwh = max(EMU_PER_PT, wh + dh * EMU_PER_PT)

    # Inverse world -> local (EMU)
    nlx, nly, nlw, nlh = nwx, nwy, nww, nwh
    for ox, oy, ecx, ecy, cox, coy, cecx, cecy in chain:
        nlx = cox + (nlx - ox) * (cecx / ecx)
        nly = coy + (nly - oy) * (cecy / ecy)
        nlw = max(EMU_PER_PT, nlw * (cecx / ecx))
        nlh = max(EMU_PER_PT, nlh * (cecy / ecy))

    off.set("x", str(int(round(nlx))))
    off.set("y", str(int(round(nly))))
    ext.set("cx", str(int(round(nlw))))
    ext.set("cy", str(int(round(nlh))))
    return (nwx / EMU_PER_PT, nwy / EMU_PER_PT, nww / EMU_PER_PT, nwh / EMU_PER_PT)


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

    old_w_pt = float(box_pt[2]) if box_pt is not None else 0.0
    old_h_pt = float(box_pt[3]) if box_pt is not None else 0.0
    target_box_opt = opts.get("box_pt")
    dx = float(opts.get("dx", 0.0))
    dy = float(opts.get("dy", 0.0))
    dw = float(opts.get("dw", 0.0))
    dh = float(opts.get("dh", 0.0))
    updated_world_box: Optional[tuple[float, float, float, float]] = None
    if (isinstance(target_box_opt, (list, tuple)) and len(target_box_opt) >= 4) or any((dx, dy, dw, dh)):
        updated_world_box = _set_or_nudge_world_box(
            sp,
            target_box_pt=target_box_opt if isinstance(target_box_opt, (list, tuple)) else None,
            dx=dx,
            dy=dy,
            dw=dw,
            dh=dh,
        )
    eff_box_pt = updated_world_box or box_pt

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

    # Enable wrapping automatically if a single-line nowrap box receives a long sentence (>15u)
    if bodyPr is not None and "wrap" not in opts and bodyPr.get("wrap") == "none" and t_val is not None:
        cand_txt_wrap = str(t_val) if isinstance(t_val, str) else ""
        r0_chk = txBody.find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr")
        pt_chk = (int(r0_chk.get("sz", "1400")) / 100.0) if (r0_chk is not None and (r0_chk.get("sz") or "").isdigit()) else 14.0
        if cjk_units(cand_txt_wrap) >= 15.0 and pt_chk <= 18.5:
            bodyPr.set("wrap", "square")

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

    tmpl_rPr = None
    for p in target_ps:
        r0 = p.find(f"{{{A_NS}}}r")
        if r0 is not None and r0.find(f"{{{A_NS}}}rPr") is not None:
            tmpl_rPr = copy.deepcopy(r0.find(f"{{{A_NS}}}rPr"))
            break

    # Proportional gentle auto-fit guard only when no explicit `sz` override was supplied
    auto_scale = 1.0
    if opts.get("sz") is None:
        new_full = (
            "\n".join(str(x) for x in t_val)
            if isinstance(t_val, list)
            else ("\n".join(str(v) for v in t_val.values()) if isinstance(t_val, dict) else str(t_val))
        )
        new_u = cjk_units(new_full)
        w_expand = (
            max(1.0, float(eff_box_pt[2]) / max(24.0, old_w_pt))
            if (eff_box_pt is not None and old_w_pt > 0.0)
            else 1.0
        )
        eff_orig_u = orig_u * w_expand
        if eff_orig_u >= 1.8 and new_u > 1.12 * eff_orig_u:
            auto_scale = max(0.78, min(1.0, (1.08 * eff_orig_u / new_u) ** 0.75))
        lines_list = new_full.splitlines()
        if len(lines_list) >= 2:
            if eff_box_pt is not None and eff_box_pt[3] > 0.0:
                box_h_pt = float(eff_box_pt[3])
            else:
                ext_el = sp.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm/{{{A_NS}}}ext")
                box_h_pt = (int(ext_el.get("cy", "0")) / EMU_PER_PT) if ext_el is not None and (ext_el.get("cy") or "").isdigit() else 0.0
            tmpl_sz_str = tmpl_rPr.get("sz", "") if tmpl_rPr is not None else ""
            if not tmpl_sz_str:
                def_rpr_0 = target_ps[0].find(f"{{{A_NS}}}pPr/{{{A_NS}}}defRPr")
                tmpl_sz_str = def_rpr_0.get("sz", "") if def_rpr_0 is not None else ""
            tmpl_sz_pt = (int(tmpl_sz_str) / 100.0) if tmpl_sz_str.isdigit() else 0.0
            if box_h_pt > 20.0 and tmpl_sz_pt >= 18.0:
                spc_el = target_ps[0].find(f"{{{A_NS}}}pPr/{{{A_NS}}}lnSpc/{{{A_NS}}}spcPct")
                ln_mult = (int(spc_el.get("val", "120000")) / 100000.0) if spc_el is not None and (spc_el.get("val") or "").isdigit() else 1.20
                est_h_pt = len(lines_list) * tmpl_sz_pt * max(1.26, ln_mult)
                if est_h_pt > box_h_pt * 0.94:
                    auto_scale = min(auto_scale, max(0.78, (box_h_pt * 0.90) / est_h_pt))

    if eff_box_pt is not None:
        box_w_pt = float(eff_box_pt[2])
    else:
        ext_el_w = sp.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm/{{{A_NS}}}ext")
        box_w_pt = (
            int(ext_el_w.get("cx", "0")) / EMU_PER_PT
            if ext_el_w is not None and (ext_el_w.get("cx") or "").isdigit()
            else 0.0
        )

    kwargs: dict[str, Any] = dict(
        font_profile=font_profile,
        sz_override=opts.get("sz"),
        bold_override=opts.get("b"),
        spc_override=opts.get("spc"),
        color_override=opts.get("col"),
        algn_override=opts.get("algn"),
        line_spc_pct=opts.get("line_pct"),
        min_pt_floor=opts.get("min_pt", default_min_body_pt),
        template_rPr=tmpl_rPr,
        font_ea_override=opts.get("font_ea"),
        font_latin_override=opts.get("font_latin"),
        scale_factor=auto_scale,
        box_w_pt=box_w_pt,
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


def _extract_explicit_tc_fill_hexes(tc: ET._Element) -> list[str]:
    tc_pr = tc.find(f"{{{A_NS}}}tcPr")
    if tc_pr is None or tc_pr.find(f"{{{A_NS}}}noFill") is not None:
        return []
    hexes: list[str] = []
    sf = tc_pr.find(f"{{{A_NS}}}solidFill")
    if sf is not None:
        for sc in sf.findall(f"{{{A_NS}}}srgbClr"):
            hx = (sc.get("val") or "").strip().lstrip("#").upper()
            if re.fullmatch(r"[0-9A-F]{6}", hx):
                hexes.append(hx)
    if not hexes:
        gf = tc_pr.find(f"{{{A_NS}}}gradFill")
        if gf is not None:
            for sc in gf.findall(f".//{{{A_NS}}}gs/{{{A_NS}}}srgbClr"):
                hx = (sc.get("val") or "").strip().lstrip("#").upper()
                if re.fullmatch(r"[0-9A-F]{6}", hx):
                    hexes.append(hx)
    return hexes


def _extract_rpr_fill_hexes(rpr: Optional[ET._Element]) -> list[str]:
    if rpr is None:
        return []
    hexes: list[str] = []
    sf = rpr.find(f"{{{A_NS}}}solidFill")
    if sf is not None:
        for sc in sf.findall(f"{{{A_NS}}}srgbClr"):
            hx = (sc.get("val") or "").strip().lstrip("#").upper()
            if re.fullmatch(r"[0-9A-F]{6}", hx):
                hexes.append(hx)
        if not hexes:
            sch = sf.find(f"{{{A_NS}}}schemeClr")
            if sch is not None:
                val_s = (sch.get("val") or "").strip().lower()
                if val_s in ("lt1", "bg1"):
                    hexes.append("FFFFFF")
                elif val_s in ("dk1", "tx1"):
                    hexes.append("000000")
    if not hexes:
        gf = rpr.find(f"{{{A_NS}}}gradFill")
        if gf is not None:
            for sc in gf.findall(f".//{{{A_NS}}}gs/{{{A_NS}}}srgbClr"):
                hx = (sc.get("val") or "").strip().lstrip("#").upper()
                if re.fullmatch(r"[0-9A-F]{6}", hx):
                    hexes.append(hx)
    return hexes


def _guard_table_cell_contrast(tc: ET._Element, p_el: ET._Element) -> None:
    """Fix white-on-white or dark-on-dark run fills inside explicitly filled table cells."""
    cell_hexes = _extract_explicit_tc_fill_hexes(tc)
    if not cell_hexes:
        return
    cell_lum = sum(relative_luminance(hx) for hx in cell_hexes) / len(cell_hexes)
    cell_rep_hex = cell_hexes[0]

    def_rpr_lst = tc.find(f"{{{A_NS}}}txBody/{{{A_NS}}}lstStyle/{{{A_NS}}}lvl1pPr/{{{A_NS}}}defRPr")
    rpr_targets = list(p_el.findall(f"./{{{A_NS}}}r/{{{A_NS}}}rPr"))
    end_rpr = p_el.find(f"./{{{A_NS}}}endParaRPr")
    if end_rpr is not None:
        rpr_targets.append(end_rpr)

    for rpr_el in rpr_targets:
        run_hexes = _extract_rpr_fill_hexes(rpr_el)
        if not run_hexes and not any(
            rpr_el.find(f"{{{A_NS}}}{ft}") is not None
            for ft in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")
        ):
            run_hexes = _extract_rpr_fill_hexes(def_rpr_lst)
        if not run_hexes:
            continue
        run_lum = sum(relative_luminance(hx) for hx in run_hexes) / len(run_hexes)
        run_rep_hex = run_hexes[0]
        replacement_hex: Optional[str] = None
        if cell_lum > 0.65 and run_lum > 0.72 and wcag_contrast(run_rep_hex, cell_rep_hex) < 2.5:
            replacement_hex = "0F172A"
        elif cell_lum < 0.15 and run_lum < 0.18:
            replacement_hex = "F8FAFC"
        if replacement_hex is not None:
            sf_new = ET.Element(f"{{{A_NS}}}solidFill")
            ET.SubElement(sf_new, f"{{{A_NS}}}srgbClr", val=replacement_hex)
            _insert_fill_into_rpr(rpr_el, sf_new)


def update_table_in_place(
    tbl_frame: ET._Element,
    tbl_spec: Any,
    font_profile: dict[str, str],
    *,
    default_min_body_pt: float = 9.0,
) -> bool:
    """Update `<a:tbl>` cells in place while preserving fills, borders, anchors, and spans."""
    tbl = tbl_frame.find(f".//{{{A_NS}}}tbl")
    if tbl is None:
        return False
    rows = tbl.findall(f"{{{A_NS}}}tr")
    grid_cols = tbl.findall(f"./{{{A_NS}}}tblGrid/{{{A_NS}}}gridCol")
    col_widths_pt = [int(gc.get("w", "1270000")) / EMU_PER_PT for gc in grid_cols]

    cell_map: dict[tuple[int, int], Any] = {}
    trim_rows: Optional[int] = None
    default_col_override: Optional[str] = None
    default_sz_override: Optional[float] = None
    if isinstance(tbl_spec, dict):
        if "trim_rows" in tbl_spec:
            tr_val = tbl_spec["trim_rows"]
            if tr_val is True and isinstance(tbl_spec.get("cells"), list):
                trim_rows = len(tbl_spec["cells"])
            elif isinstance(tr_val, int):
                trim_rows = tr_val
        default_col_override = tbl_spec.get("col")
        default_sz_override = tbl_spec.get("sz")
        raw_cells = tbl_spec.get("cells", tbl_spec)
        if isinstance(raw_cells, list):
            for ri, row_vals in enumerate(raw_cells):
                if isinstance(row_vals, list):
                    for ci, val in enumerate(row_vals):
                        if val is not None:
                            cell_map[(ri, ci)] = val
        elif isinstance(raw_cells, dict):
            for k, val in raw_cells.items():
                if isinstance(k, tuple):
                    cell_map[(int(k[0]), int(k[1]))] = val
                elif isinstance(k, str) and "," in k:
                    a, b = k.split(",", 1)
                    cell_map[(int(a.strip()), int(b.strip()))] = val
    elif isinstance(tbl_spec, list):
        for ri, row_vals in enumerate(tbl_spec):
            if isinstance(row_vals, list):
                for ci, val in enumerate(row_vals):
                    if val is not None:
                        cell_map[(ri, ci)] = val

    row_default_rpr: dict[int, ET._Element] = {}
    for ri_pre, tr_pre in enumerate(rows):
        tcs_pre = tr_pre.findall(f"{{{A_NS}}}tc")
        explicit_rprs: list[ET._Element] = []
        non_empty_n = 0
        for tc_pre in tcs_pre:
            txt_pre = "".join(t.text or "" for t in tc_pre.findall(f".//{{{A_NS}}}t")).strip()
            if txt_pre:
                non_empty_n += 1
            for rpr_pre in tc_pre.findall(f".//{{{A_NS}}}r/{{{A_NS}}}rPr"):
                sf_pre = rpr_pre.find(f"{{{A_NS}}}solidFill")
                gf_pre = rpr_pre.find(f"{{{A_NS}}}gradFill")
                if (sf_pre is not None and len(sf_pre) > 0) or (gf_pre is not None and len(gf_pre) > 0):
                    explicit_rprs.append(copy.deepcopy(rpr_pre))
                    break
        if explicit_rprs and len(explicit_rprs) >= max(1, (non_empty_n + 1) // 2):
            row_default_rpr[ri_pre] = explicit_rprs[0]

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
        orig_had_r_fill = any(
            (
                (rpr_i.find(f"{{{A_NS}}}solidFill") is not None and len(rpr_i.find(f"{{{A_NS}}}solidFill")) > 0)
                or (rpr_i.find(f"{{{A_NS}}}gradFill") is not None and len(rpr_i.find(f"{{{A_NS}}}gradFill")) > 0)
            )
            for rpr_i in ps[0].findall(f"./{{{A_NS}}}r/{{{A_NS}}}rPr")
        )
        orig_cell_txt = "".join(t.text or "" for p_i in ps for t in p_i.findall(f".//{{{A_NS}}}t")).strip()
        orig_u = cjk_units(orig_cell_txt)
        new_u = cjk_units(str(t_val))
        cell_scale = 1.0
        if opts.get("sz") is None and default_sz_override is None:
            if orig_u >= 1.5 and new_u > 1.15 * orig_u:
                cell_scale = min(cell_scale, max(0.75, (1.08 * orig_u / new_u) ** 0.7))
            if ci < len(col_widths_pt) and col_widths_pt[ci] > 20.0 and new_u * 10.5 > col_widths_pt[ci] * 1.15:
                cell_scale = min(cell_scale, max(0.75, (col_widths_pt[ci] * 1.1) / max(1.0, new_u * 10.5)))

        eff_cell_col = opts.get("col", default_col_override)
        sibling_tmpl_rpr = copy.deepcopy(row_default_rpr[ri]) if (not orig_cell_txt and ri in row_default_rpr) else None
        _set_paragraph_text_preserve_style(
            ps[0],
            str(t_val),
            font_profile=font_profile,
            sz_override=opts.get("sz", default_sz_override),
            bold_override=opts.get("b"),
            color_override=eff_cell_col,
            algn_override=opts.get("algn"),
            min_pt_floor=opts.get("min_pt", default_min_body_pt),
            template_rPr=sibling_tmpl_rpr,
            scale_factor=cell_scale,
        )
        if eff_cell_col is None and (not orig_cell_txt or not orig_had_r_fill) and ri in row_default_rpr:
            tmpl_rpr = row_default_rpr[ri]
            tmpl_fill = tmpl_rpr.find(f"{{{A_NS}}}solidFill")
            if tmpl_fill is None or len(tmpl_fill) == 0:
                tmpl_fill = tmpl_rpr.find(f"{{{A_NS}}}gradFill")
            tmpl_b = tmpl_rpr.get("b")
            for rpr_el in ps[0].findall(f"./{{{A_NS}}}r/{{{A_NS}}}rPr"):
                if tmpl_fill is not None and len(tmpl_fill) > 0:
                    has_cur_fill = (
                        (rpr_el.find(f"{{{A_NS}}}solidFill") is not None and len(rpr_el.find(f"{{{A_NS}}}solidFill")) > 0)
                        or (rpr_el.find(f"{{{A_NS}}}gradFill") is not None and len(rpr_el.find(f"{{{A_NS}}}gradFill")) > 0)
                    )
                    if not orig_cell_txt or not has_cur_fill:
                        _insert_fill_into_rpr(rpr_el, copy.deepcopy(tmpl_fill))
                if not orig_cell_txt and opts.get("b") is None and tmpl_b is not None:
                    rpr_el.set("b", tmpl_b)
            end_rpr = ps[0].find(f"./{{{A_NS}}}endParaRPr")
            if end_rpr is not None:
                if tmpl_fill is not None and len(tmpl_fill) > 0:
                    has_end_fill = (
                        (end_rpr.find(f"{{{A_NS}}}solidFill") is not None and len(end_rpr.find(f"{{{A_NS}}}solidFill")) > 0)
                        or (end_rpr.find(f"{{{A_NS}}}gradFill") is not None and len(end_rpr.find(f"{{{A_NS}}}gradFill")) > 0)
                    )
                    if not orig_cell_txt or not has_end_fill:
                        _insert_fill_into_rpr(end_rpr, copy.deepcopy(tmpl_fill))
                if not orig_cell_txt and opts.get("b") is None and tmpl_b is not None:
                    end_rpr.set("b", tmpl_b)
        _guard_table_cell_contrast(tc, ps[0])
        for extra in ps[1:]:
            txBody.remove(extra)

    if trim_rows is not None and 1 <= trim_rows < len(rows):
        for r_extra in rows[trim_rows:]:
            tbl.remove(r_extra)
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


def _infer_3d_chart_type_from_donor(chart_bytes: bytes, *, is_dark_stage: bool) -> str:
    """Map any donor chart XML deterministically to one of the 9 pure 3D volumetric chart types."""
    root = ET.fromstring(chart_bytes)
    if (
        root.find(f".//{{{C_NS}}}pieChart") is not None
        or root.find(f".//{{{C_NS}}}doughnutChart") is not None
        or root.find(f".//{{{C_NS}}}pie3DChart") is not None
    ):
        return "pie_3d"
    if root.find(f".//{{{C_NS}}}areaChart") is not None or root.find(f".//{{{C_NS}}}area3DChart") is not None:
        return "area_3d"
    if any((bd.get("val") or "").strip() == "bar" for bd in root.findall(f".//{{{C_NS}}}barDir")):
        return "bar_3d"
    if any((gr.get("val") or "").strip() == "percentStacked" for gr in root.findall(f".//{{{C_NS}}}grouping")):
        return "percent_stacked_column_3d"
    if any((gr.get("val") or "").strip() == "stacked" for gr in root.findall(f".//{{{C_NS}}}grouping")):
        return "stacked_column_3d"
    return "cylinder_3d" if is_dark_stage else "column_3d"


def _adapt_palette_to_slide_polarity(pal: Palette, slide_is_dark: bool) -> Palette:
    """Keep brand/series hues while aligning stage/card/text ink polarity to actual slide backdrop."""
    if pal.is_dark_stage and not slide_is_dark:
        return dc_replace(
            pal,
            mode="scientific",
            stage_bg="F8FAFC",
            stage_bg_alt="EFF4FA",
            card_bg="FFFFFF",
            card_border="CBD5E1",
            text_main="0F172A",
            text_muted="475569",
        )
    if (not pal.is_dark_stage) and slide_is_dark:
        return dc_replace(
            pal,
            mode="flagship_3d",
            stage_bg="081226",
            stage_bg_alt="10203E",
            card_bg="132544",
            card_border=pal.accent,
            text_main="F8FAFC",
            text_muted="CBD5E1",
        )
    return pal


def _resolve_upgrade_chart_type(
    raw_chart_type: Any,
    donor_xml_bytes: bytes,
    *,
    is_dark_stage: bool,
) -> str:
    ct_s = str(raw_chart_type or "").strip().lower().replace("-", "_").replace(" ", "_")
    ct_s = CHART_TYPE_ALIASES.get(ct_s, ct_s)
    if ct_s in CHART_TYPES_ALL:
        return ct_s
    return _infer_3d_chart_type_from_donor(donor_xml_bytes, is_dark_stage=is_dark_stage)


def _extract_donor_chart_payload(chart_bytes: bytes) -> tuple[str, list[str], list[dict[str, Any]]]:
    """Read cached title, categories, and series from a donor chart XML without inventing numbers."""
    root = ET.fromstring(chart_bytes)
    t_nodes = root.findall(f".//{{{C_NS}}}title//{{{A_NS}}}p")
    donor_title = ""
    if t_nodes:
        donor_title = "".join(t.text or "" for t in t_nodes[0].findall(f".//{{{A_NS}}}t")).strip()

    def _read_pts(cache_el: ET._Element | None) -> list[str]:
        if cache_el is None:
            return []
        pts: list[tuple[int, str]] = []
        for idx_fallback, pt in enumerate(cache_el.findall(f"{{{C_NS}}}pt")):
            raw_idx = pt.get("idx")
            pi = int(raw_idx) if raw_idx and raw_idx.isdigit() else idx_fallback
            v_el = pt.find(f"{{{C_NS}}}v")
            pts.append((pi, (v_el.text or "").strip() if v_el is not None else ""))
        pts.sort(key=lambda item: item[0])
        return [val for _, val in pts]

    donor_cats: list[str] = []
    donor_series: list[dict[str, Any]] = []
    for si, ser in enumerate(root.findall(f".//{{{C_NS}}}ser")):
        if not donor_cats:
            for c_tag in ("cat", "xVal"):
                c_node = ser.find(f"{{{C_NS}}}{c_tag}")
                if c_node is not None:
                    c_cache = c_node.find(f".//{{{C_NS}}}strCache")
                    if c_cache is None:
                        c_cache = c_node.find(f".//{{{C_NS}}}numCache")
                    cand_cats = _read_pts(c_cache)
                    if cand_cats:
                        donor_cats = cand_cats
                        break
        s_name = f"Series {si + 1}"
        tx = ser.find(f"{{{C_NS}}}tx")
        if tx is not None:
            tx_cache = tx.find(f".//{{{C_NS}}}strCache")
            tx_vals = _read_pts(tx_cache)
            if tx_vals and tx_vals[0]:
                s_name = tx_vals[0]
            else:
                v_el = tx.find(f"{{{C_NS}}}v")
                if v_el is not None and (v_el.text or "").strip():
                    s_name = (v_el.text or "").strip()
        vals: list[float] = []
        for v_tag in ("val", "yVal"):
            v_node = ser.find(f"{{{C_NS}}}{v_tag}")
            if v_node is not None:
                raw_nums = _read_pts(v_node.find(f".//{{{C_NS}}}numCache"))
                if raw_nums:
                    parsed: list[float] = []
                    ok = True
                    for item in raw_nums:
                        try:
                            parsed.append(float(item))
                        except ValueError:
                            ok = False
                            break
                    if ok:
                        vals = parsed
                        break
        if vals:
            donor_series.append({"name": s_name, "values": vals})
    return donor_title, donor_cats, donor_series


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
) -> bool:
    """Update `<c:chart>` XML caches + embedded `.xlsx` workbook together in place as pure 3D."""
    if chart_part not in zmap:
        return False

    donor_bytes = zmap[chart_part]
    eff_ct = _resolve_upgrade_chart_type(
        chart_spec.get("chart_type"),
        donor_bytes,
        is_dark_stage=is_dark_stage,
    )
    donor_title, donor_cats, donor_series = _extract_donor_chart_payload(donor_bytes)
    has_explicit_data = ("categories" in chart_spec) or ("series" in chart_spec)
    eff_cats = chart_spec.get("categories") if "categories" in chart_spec else donor_cats
    raw_ser = chart_spec.get("series") if "series" in chart_spec else donor_series

    if has_explicit_data or (eff_cats and raw_ser):
        validation_spec = dict(chart_spec)
        validation_spec["chart_type"] = eff_ct
        validation_spec["categories"] = eff_cats
        validation_spec["series"] = raw_ser
        issues = validate_chart_data(validation_spec)
        if issues:
            raise ValueError("; ".join(item["detail"] for item in issues))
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
                    for opt_k in ("x_values", "x", "sizes", "bubble_sizes", "error", "errors", "axis"):
                        if opt_k in s and s[opt_k] is not None:
                            s_entry[opt_k] = s[opt_k]
                    spec_series.append(s_entry)
        eff_mode = "flagship_3d" if is_dark_stage else "scientific"
        eff_pal_name = str(palette_name or ("neon_blue" if is_dark_stage else "nsfc_navy"))
        pal = _adapt_palette_to_slide_polarity(get_palette(eff_pal_name, mode=eff_mode), is_dark_stage)
        fp_coerced = _coerce_font_profile(font_profile)
        chart_font = str(fp_coerced.get("body_bold_ea") or fp_coerced.get("body_ea") or "HarmonyOS Sans SC")
        raw_pc = chart_spec.get("peak_callout", "")
        clean_pc: str | bool = raw_pc if isinstance(raw_pc, bool) else _strip_middle_dots(str(raw_pc or ""))
        eff_title = _strip_middle_dots(str(chart_spec.get("title") or donor_title or ""))
        clean_cats = [_strip_middle_dots(str(c)) for c in (eff_cats or [])]
        c_payload: dict[str, Any] = {
            "chart_type": eff_ct,
            "title": eff_title,
            "unit": _strip_middle_dots(str(chart_spec.get("unit") or "")),
            "secondary_unit": _strip_middle_dots(str(chart_spec.get("secondary_unit") or "")),
            "categories": clean_cats,
            "series": spec_series,
            "peak_callout": clean_pc,
            "show_pedestal": bool(chart_spec.get("show_pedestal", True)),
            "show_trend_arrow": chart_spec.get("show_trend_arrow", False),
            "overlay_style": str(chart_spec.get("overlay_style") or "auto"),
            "colors": list(chart_spec.get("colors") or []),
            "compact_labels": chart_spec.get("compact_labels"),
            "hide_data_labels": bool(chart_spec.get("hide_data_labels", False)),
            "num_fmt": str(chart_spec.get("num_fmt") or ""),
            "secondary_num_fmt": str(chart_spec.get("secondary_num_fmt") or ""),
            "reference_line": chart_spec.get("reference_line"),
            "target_value": chart_spec.get("target_value"),
            "center_kpi": chart_spec.get("center_kpi", ""),
            "center_label": _strip_middle_dots(str(chart_spec.get("center_label") or "")),
            "x_axis_title": _strip_middle_dots(str(chart_spec.get("x_axis_title") or "")),
            "y_axis_title": _strip_middle_dots(str(chart_spec.get("y_axis_title") or "")),
            "connect_line": bool(chart_spec.get("connect_line", False)),
            "waterfall_totals": list(chart_spec.get("waterfall_totals") or []),
            "preserve_donor_style": bool(chart_spec.get("preserve_donor_style", False)),
        }
        inc_title = bool(chart_spec.get("include_internal_title", True))
        _, xlsx_bytes = build_standalone_chart_parts(
            c_payload,
            pal,
            chart_font,
            xlsx_rel_id="rId1",
            include_internal_title=inc_title,
            chart_box_pt=chart_box_pt,
        )
        chart_bytes: bytes | None = None
        if bool(chart_spec.get("preserve_donor_style", False)) and clean_cats and spec_series:
            try:
                d_root = ET.fromstring(donor_bytes)
                d_sers = d_root.findall(f".//{{{C_NS}}}ser")
                if d_sers and all(s.find(f"{{{C_NS}}}val") is not None for s in d_sers):
                    for d_si, d_ser in enumerate(d_sers):
                        src_s = spec_series[min(d_si, len(spec_series) - 1)]
                        col_l = chr(65 + ((d_si + 1) % 26)) if d_si < 25 else "B"
                        tx_f = d_ser.find(f"{{{C_NS}}}tx/{{{C_NS}}}strRef/{{{C_NS}}}f")
                        if tx_f is not None:
                            tx_f.text = f"Sheet1!${col_l}$1"
                        for tx_v in d_ser.findall(f"{{{C_NS}}}tx//{{{C_NS}}}v"):
                            tx_v.text = _strip_middle_dots(str(src_s["name"]))
                        cat_node = d_ser.find(f"{{{C_NS}}}cat")
                        if cat_node is not None:
                            for child_c in list(cat_node):
                                cat_node.remove(child_c)
                            sr_c = ET.SubElement(cat_node, f"{{{C_NS}}}strRef")
                            ET.SubElement(sr_c, f"{{{C_NS}}}f").text = f"Sheet1!$A$2:$A${len(clean_cats) + 1}"
                            sc_c = ET.SubElement(sr_c, f"{{{C_NS}}}strCache")
                            ET.SubElement(sc_c, f"{{{C_NS}}}ptCount", val=str(len(clean_cats)))
                            for ci_c, c_lbl in enumerate(clean_cats):
                                pt_c = ET.SubElement(sc_c, f"{{{C_NS}}}pt", idx=str(ci_c))
                                ET.SubElement(pt_c, f"{{{C_NS}}}v").text = c_lbl
                        val_node = d_ser.find(f"{{{C_NS}}}val")
                        if val_node is not None:
                            for child_v in list(val_node):
                                val_node.remove(child_v)
                            nr_v = ET.SubElement(val_node, f"{{{C_NS}}}numRef")
                            ET.SubElement(nr_v, f"{{{C_NS}}}f").text = f"Sheet1!${col_l}$2:${col_l}${len(clean_cats) + 1}"
                            nc_v = ET.SubElement(nr_v, f"{{{C_NS}}}numCache")
                            ET.SubElement(nc_v, f"{{{C_NS}}}formatCode").text = "General"
                            ET.SubElement(nc_v, f"{{{C_NS}}}ptCount", val=str(len(clean_cats)))
                            for ci_v, v_num in enumerate(src_s["values"][: len(clean_cats)]):
                                pt_v = ET.SubElement(nc_v, f"{{{C_NS}}}pt", idx=str(ci_v))
                                ET.SubElement(pt_v, f"{{{C_NS}}}v").text = str(float(v_num))
                    if eff_title:
                        t_runs = d_root.findall(f".//{{{C_NS}}}title//{{{A_NS}}}t")
                        if t_runs:
                            t_runs[0].text = eff_title
                            for extra_tr in t_runs[1:]:
                                extra_tr.text = ""
                    ext_d = d_root.find(f"{{{C_NS}}}externalData")
                    if ext_d is None:
                        ext_d = ET.SubElement(d_root, f"{{{C_NS}}}externalData")
                    ext_d.set(f"{{{R_NS}}}id", "rId1")
                    chart_bytes = ET.tostring(d_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            except Exception:
                chart_bytes = None
        if chart_bytes is None:
            chart_bytes, xlsx_bytes = build_standalone_chart_parts(
                c_payload,
                pal,
                chart_font,
                xlsx_rel_id="rId1",
                include_internal_title=inc_title,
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
        or root.find(f".//{{{C_NS}}}pie3DChart") is not None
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

    # Synchronize linked .xlsx sheet so opening Data in PowerPoint stays consistent
    if xlsx_part and xlsx_part in zmap and (cats or norm_series):
        xlsx_blob = zmap[xlsx_part]
        if xlsx_blob and zipfile.is_zipfile(io.BytesIO(xlsx_blob)):
            try:
                wb = openpyxl.load_workbook(io.BytesIO(xlsx_blob))
                ws = wb.active
                n_rows = len(cats) if cats else max((len(s["values"]) for s in norm_series), default=0)
                if cats and norm_series:
                    # A full replacement can be smaller than the donor's data range.
                    # ws.cell(..., value=None) only retrieves the cell, leaving old data intact.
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
                zmap[xlsx_part] = bio.getvalue()
            except Exception:
                pass
    return True


def _synthesize_workbook_from_cache(
    cats: list[str],
    series: list[dict[str, Any]],
) -> Optional[bytes]:
    """Synthesize a valid `.xlsx` workbook from chart XML caches (preferring charts_tables.synthesize_chart_workbook)."""
    synth_fn = getattr(_charts_tables_mod, "synthesize_chart_workbook", None)
    if callable(synth_fn):
        try:
            sig = inspect.signature(synth_fn)
            params = list(sig.parameters.keys())
            if len(params) >= 2:
                blob = synth_fn(cats, series)
            elif len(params) == 1:
                blob = synth_fn({"categories": cats, "series": series})
            else:
                blob = None
            if isinstance(blob, (bytes, bytearray)) and zipfile.is_zipfile(io.BytesIO(bytes(blob))):
                return bytes(blob)
        except Exception:
            pass

    if not cats or not series:
        return None
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Sheet1"
        ws.cell(row=1, column=1, value="Category")
        for ri, cat_val in enumerate(cats, start=2):
            ws.cell(row=ri, column=1, value=_strip_middle_dots(str(cat_val)))
        for si, ser in enumerate(series, start=2):
            ws.cell(row=1, column=si, value=_strip_middle_dots(str(ser.get("name") or f"Series {si - 1}")))
            vals = list(ser.get("values") or [])
            for ri, v in enumerate(vals, start=2):
                ws.cell(row=ri, column=si, value=v)
        bio = io.BytesIO()
        wb.save(bio)
        raw_bytes = bio.getvalue()
        return raw_bytes if zipfile.is_zipfile(io.BytesIO(raw_bytes)) else None
    except Exception:
        return None


def _sync_chart_formulas_to_sheet1(root: ET._Element, n_cats: int, n_series: int) -> None:
    """Align `<c:f>` cell references inside `<c:ser>` to `Sheet1` cells of a rebuilt workbook."""
    if n_cats <= 0 or n_series <= 0:
        return
    for si, ser in enumerate(root.findall(f".//{{{C_NS}}}ser")):
        if si >= n_series:
            break
        col_let = openpyxl.utils.get_column_letter(si + 2)
        tx_f = ser.find(f"./{{{C_NS}}}tx/{{{C_NS}}}strRef/{{{C_NS}}}f")
        if tx_f is not None:
            tx_f.text = f"Sheet1!${col_let}$1"
        for c_tag in ("cat", "xVal"):
            c_node = ser.find(f"./{{{C_NS}}}{c_tag}")
            if c_node is not None:
                for ref_tag in ("strRef", "numRef"):
                    cf = c_node.find(f"./{{{C_NS}}}{ref_tag}/{{{C_NS}}}f")
                    if cf is not None:
                        cf.text = f"Sheet1!$A$2:$A${n_cats + 1}"
        for v_tag in ("val", "yVal"):
            v_node = ser.find(f"./{{{C_NS}}}{v_tag}")
            if v_node is not None:
                vf = v_node.find(f"./{{{C_NS}}}numRef/{{{C_NS}}}f")
                if vf is not None:
                    vf.text = f"Sheet1!${col_let}$2:${col_let}${n_cats + 1}"


def _ensure_chart_workbooks_healthy(
    zmap: dict[str, bytes],
    ct_defaults: Optional[dict[str, str]] = None,
) -> dict[str, Any]:
    """Rebuild broken/missing chart `.xlsx` workbooks from XML caches; only strip + warn if unrecoverable."""
    rebuilt = 0
    healed = 0
    degraded: list[dict[str, Any]] = []

    chart_to_slide: dict[str, int] = {}
    try:
        slide_parts, _ = _slide_paths_and_size(zmap)
        for s_idx, sp_part in enumerate(slide_parts, start=1):
            sp_rels_p = _rels_path(sp_part)
            if sp_rels_p not in zmap:
                continue
            for rel in ET.fromstring(zmap[sp_rels_p]):
                if rel.get("TargetMode") == "External":
                    continue
                tgt = _resolve_rel(sp_part, rel.get("Target", ""))
                if tgt.startswith("ppt/charts/") and tgt.endswith(".xml"):
                    chart_to_slide.setdefault(tgt, s_idx)
    except Exception:
        pass

    rebuilt_counter = 1
    for chart_part in sorted(list(zmap)):
        if not (chart_part.startswith("ppt/charts/chart") and chart_part.endswith(".xml")):
            continue
        try:
            root = ET.fromstring(zmap[chart_part])
        except Exception:
            continue
        ext_nodes = root.findall(f".//{{{C_NS}}}externalData")
        if not ext_nodes:
            continue

        rels_p = _rels_path(chart_part)
        rels_root = None
        if rels_p in zmap:
            try:
                rels_root = ET.fromstring(zmap[rels_p])
            except Exception:
                rels_root = None
        rel_by_id = {r.get("Id") or "": r for r in rels_root} if rels_root is not None else {}

        broken_reasons: list[str] = []
        broken_rids: list[str] = []
        for ext_el in ext_nodes:
            rid = ext_el.get(f"{{{R_NS}}}id") or ""
            rel_el = rel_by_id.get(rid)
            reason = ""
            if rel_el is None:
                reason = "missing_chart_relationship"
            elif rel_el.get("TargetMode") == "External":
                reason = "external_workbook_link"
            else:
                target = _resolve_rel(chart_part, rel_el.get("Target", ""))
                blob = zmap.get(target)
                if not blob or not zipfile.is_zipfile(io.BytesIO(blob)):
                    reason = "missing_or_corrupt_xlsx_part"
                else:
                    try:
                        with zipfile.ZipFile(io.BytesIO(blob), "r") as xzf:
                            if "xl/workbook.xml" not in xzf.namelist():
                                reason = "corrupt_xlsx_structure"
                    except Exception:
                        reason = "corrupt_xlsx_zip"
            if reason:
                broken_reasons.append(reason)
                if rid:
                    broken_rids.append(rid)

        if not broken_reasons:
            continue

        # Attempt to rebuild a valid .xlsx workbook from XML caches first
        try:
            _, donor_cats, donor_series = _extract_donor_chart_payload(zmap[chart_part])
        except Exception:
            donor_cats, donor_series = [], []

        rebuilt_blob = _synthesize_workbook_from_cache(donor_cats, donor_series) if (donor_cats and donor_series) else None

        for ext_el in ext_nodes:
            parent = ext_el.getparent()
            if parent is not None:
                parent.remove(ext_el)

        if rels_root is not None and broken_rids:
            still_used = {
                av
                for node in root.iter()
                for ak, av in node.attrib.items()
                if ak in (f"{{{R_NS}}}embed", f"{{{R_NS}}}link", f"{{{R_NS}}}id")
            }
            for rid in broken_rids:
                if rid in still_used:
                    continue
                rel_el = rel_by_id.get(rid)
                if rel_el is not None and rel_el.getparent() is rels_root:
                    rels_root.remove(rel_el)

        if rebuilt_blob is not None:
            while f"ppt/embeddings/rebuilt_chart_{rebuilt_counter}.xlsx" in zmap:
                rebuilt_counter += 1
            rebuilt_part = f"ppt/embeddings/rebuilt_chart_{rebuilt_counter}.xlsx"
            rebuilt_counter += 1
            zmap[rebuilt_part] = rebuilt_blob

            if rels_root is None:
                rels_root = ET.Element(f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS})
            existing_rids = {r.get("Id") or "" for r in rels_root}
            new_rid = "rId1"
            rk = 1
            while new_rid in existing_rids:
                rk += 1
                new_rid = f"rId{rk}"
            ET.SubElement(
                rels_root,
                f"{{{REL_NS}}}Relationship",
                Id=new_rid,
                Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
                Target=posixpath.relpath(rebuilt_part, posixpath.dirname(chart_part)),
            )
            _sync_chart_formulas_to_sheet1(root, len(donor_cats), len(donor_series))
            ext_new = ET.SubElement(root, f"{{{C_NS}}}externalData", **{f"{{{R_NS}}}id": new_rid})
            ET.SubElement(ext_new, f"{{{C_NS}}}autoUpdate", val="0")

            if ct_defaults is not None:
                ct_defaults.setdefault("xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
                ct_defaults.setdefault("rels", "application/vnd.openxmlformats-package.relationships+xml")
            elif "[Content_Types].xml" in zmap:
                ct_r = ET.fromstring(zmap["[Content_Types].xml"])
                ex_set = {(el.get("Extension") or "").lower() for el in ct_r if el.tag.split("}")[-1] == "Default"}
                ct_touched = False
                for ek, cv in (
                    ("xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
                    ("rels", "application/vnd.openxmlformats-package.relationships+xml"),
                ):
                    if ek not in ex_set:
                        ct_r.insert(0, ET.Element(f"{{{CT_NS}}}Default", Extension=ek, ContentType=cv))
                        ct_touched = True
                if ct_touched:
                    zmap["[Content_Types].xml"] = ET.tostring(ct_r, xml_declaration=True, encoding="UTF-8", standalone="yes")

            zmap[chart_part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            zmap[rels_p] = ET.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            rebuilt += 1
            healed += 1
        else:
            zmap[chart_part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            if rels_root is not None:
                zmap[rels_p] = ET.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            degraded.append({
                "chart_part": chart_part,
                "slide": chart_to_slide.get(chart_part, 0),
                "reason": f"{broken_reasons[0]}; empty_or_unrecoverable_xml_cache",
            })
            healed += 1

    return {"rebuilt": rebuilt, "healed": healed, "degraded": degraded}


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
    source_origin: str = "user_supplied",
    preserved_media_out: Optional[set[str]] = None,
    media_provenance_out: Optional[dict[str, str]] = None,
) -> bool:
    """Replace a `<p:pic>` media asset cleanly, stripping `extLst`/`tile` overrides and compositing stage blend."""
    raw_src = str(src_img_path or "").strip()
    img_bytes: bytes | None = None
    if raw_src.startswith("data:image/"):
        import base64 as _b64

        if "," not in raw_src:
            return False
        try:
            img_bytes = _b64.b64decode(raw_src.split(",", 1)[1], validate=False)
        except Exception:
            return False
    else:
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
            for attr_k in ("rot", "flipH", "flipV"):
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

    img_source = io.BytesIO(img_bytes) if img_bytes is not None else Path(src_img_path)
    with Image.open(img_source) as im:
        blob, ext = composite_replacement_image(
            im,
            box_pt,
            slide_size_pt,
            blend_mode=blend_mode,
            is_dark_stage=is_dark_stage,
            accent_rgb=accent_rgb,
            has_visible_frame=has_visible_frame,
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

    # Ensure <p:blipFill> uses crisp stretch fill instead of tiled wallpaper
    blip_fill = pic_el.find(f"{{{P_NS}}}blipFill")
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
    if preserved_media_out is not None:
        preserved_media_out.add(media_part)
    if media_provenance_out is not None:
        media_provenance_out[media_part] = source_origin

    nv = pic_el.find(f".//{{{P_NS}}}cNvPr")
    if nv is not None:
        nv.attrib.pop("descr", None)
        nv.attrib.pop("title", None)
        pic_id = nv.get("id", "1")
        nv_prefix = "openppt_comp_" if source_origin == "engine_generated" else "openppt_user_"
        nv.set("name", f"{nv_prefix}{pic_id}")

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


def _scrub_master_watermarks(zmap: dict[str, bytes]) -> int:
    scrubbed = 0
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
                    parent = rpr.getparent()
                    if parent is not None and parent.tag == f"{{{A_NS}}}buFont":
                        continue
                    ea_el = rpr.find(f"{{{A_NS}}}ea")
                    lat_el = rpr.find(f"{{{A_NS}}}latin")
                    cs_el = rpr.find(f"{{{A_NS}}}cs")
                    if ea_el is None and lat_el is None and cs_el is None:
                        continue
                    orig_ea = ea_el.get("typeface", "").strip() if ea_el is not None else ""
                    orig_lat = lat_el.get("typeface", "").strip() if lat_el is not None else ""
                    orig_cs = cs_el.get("typeface", "").strip() if cs_el is not None else ""
                    if lat_el is not None and orig_lat in ("+mj-ea", "+mn-ea"):
                        orig_lat = "+mj-lt" if orig_lat == "+mj-ea" else "+mn-lt"
                        lat_el.set("typeface", orig_lat)
                        touched = True
                    if cs_el is not None and orig_cs in ("+mj-ea", "+mn-ea"):
                        orig_cs = "+mj-lt" if orig_cs == "+mj-ea" else "+mn-lt"
                        cs_el.set("typeface", orig_cs)
                        touched = True
                    if ea_el is not None and orig_ea in ("+mj-lt", "+mn-lt"):
                        orig_ea = "+mj-ea" if orig_ea == "+mj-lt" else "+mn-ea"
                        ea_el.set("typeface", orig_ea)
                        touched = True
                    orig_any = orig_ea or orig_lat
                    if not orig_any:
                        continue
                    # Preserve symbol/bullet fonts cleanly without collapsing Wingdings/Webdings/Symbol
                    ea_sym = _is_symbol_font(orig_ea)
                    lat_sym = _is_symbol_font(orig_lat)
                    cs_sym = _is_symbol_font(orig_cs)
                    if (orig_ea in THEME_OR_SYMBOL_FONTS or not orig_ea) and (orig_lat in THEME_OR_SYMBOL_FONTS or not orig_lat):
                        continue
                    # Map alias names if any; replace unverified names with hierarchy-matched font
                    mapped_ea = _map_font_alias(orig_ea) if orig_ea else ""
                    mapped_lat = _map_font_alias(orig_lat) if orig_lat else ""
                    ea_ok = (not orig_ea) or ea_sym or (mapped_ea in allowed)
                    lat_ok = (not orig_lat) or lat_sym or (mapped_lat in allowed)
                    if ea_ok and lat_ok and mapped_ea == orig_ea and mapped_lat == orig_lat:
                        continue
                    sz_str = rpr.get("sz")
                    pt = int(sz_str) / 100.0 if sz_str and sz_str.isdigit() else 12.0
                    is_bold = rpr.get("b") in ("1", "true")
                    picked_ea, picked_lat = _pick_font_for_run(pt, is_bold, orig_any, fp)
                    final_ea = orig_ea if ea_sym else (mapped_ea if (orig_ea and mapped_ea in allowed) else picked_ea)
                    final_lat = orig_lat if lat_sym else (mapped_lat if (orig_lat and mapped_lat in allowed) else picked_lat)
                    final_cs = orig_cs if cs_sym else final_lat
                    _set_typeface(rpr, final_ea, final_lat, cs_font=final_cs)
                    touched = True

            # Preserve <a:buFont> for Wingdings/Webdings/Symbol/Arial/Calibri and sanitize orphan PUA bullet chars
            for p_node in root.iter():
                if not p_node.tag.endswith(("pPr", "lvl1pPr", "lvl2pPr", "lvl3pPr", "lvl4pPr", "lvl5pPr", "lvl6pPr", "lvl7pPr", "lvl8pPr", "lvl9pPr")):
                    continue
                bu_font = p_node.find(f"{{{A_NS}}}buFont")
                bu_char = p_node.find(f"{{{A_NS}}}buChar")
                bf_face = (bu_font.get("typeface") or "").strip() if bu_font is not None else ""
                has_sym_bu = _is_symbol_font(bf_face)
                if bu_char is not None:
                    ch = bu_char.get("char") or ""
                    if not has_sym_bu:
                        clean_ch = _replace_orphan_pua_bullets(ch)
                        if clean_ch != ch:
                            bu_char.set("char", clean_ch)
                            touched = True
                if bu_font is not None and bf_face and not _is_preserved_bullet_font(bf_face):
                    mapped_bf = _map_font_alias(bf_face)
                    if mapped_bf not in allowed:
                        bu_font.set("typeface", fp["body_latin"])
                        touched = True
                    elif mapped_bf != bf_face:
                        bu_font.set("typeface", mapped_bf)
                        touched = True

            # Convert orphan Private-Use bullet codepoints in non-symbol text runs so they never render as tofu
            for r_node in root.findall(f".//{{{A_NS}}}r"):
                rpr = r_node.find(f"{{{A_NS}}}rPr")
                is_sym_run = False
                if rpr is not None:
                    for tag_n in ("latin", "ea", "cs", "sym"):
                        fel = rpr.find(f"{{{A_NS}}}{tag_n}")
                        if fel is not None and _is_symbol_font(fel.get("typeface")):
                            is_sym_run = True
                            break
                if is_sym_run:
                    continue
                for t_el in r_node.findall(f"{{{A_NS}}}t"):
                    if t_el.text:
                        clean_t = _replace_orphan_pua_bullets(t_el.text)
                        if clean_t != t_el.text:
                            t_el.text = clean_t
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


def _collect_active_layout_and_master_parts(
    zmap: dict[str, bytes],
    slide_parts: list[str],
) -> tuple[list[str], list[str], dict[str, list[int]], dict[int, str]]:
    """Trace active slideLayout and slideMaster parts referenced by slides in order."""
    active_layouts: list[str] = []
    seen_layouts: set[str] = set()
    layout_to_slides: dict[str, list[int]] = {}
    slide_to_layout: dict[int, str] = {}

    for s_idx, sp_part in enumerate(slide_parts, start=1):
        rels_p = _rels_path(sp_part)
        if rels_p not in zmap:
            continue
        for rel in ET.fromstring(zmap[rels_p]):
            if rel.get("TargetMode") == "External":
                continue
            if (rel.get("Type") or "").endswith("/slideLayout"):
                tgt = _resolve_rel(sp_part, rel.get("Target", ""))
                if tgt in zmap:
                    slide_to_layout[s_idx] = tgt
                    layout_to_slides.setdefault(tgt, []).append(s_idx)
                    if tgt not in seen_layouts:
                        seen_layouts.add(tgt)
                        active_layouts.append(tgt)
                    break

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
                break

    return active_layouts, active_masters, layout_to_slides, slide_to_layout


def _hex_chroma(hex_val: str) -> float:
    hx = (hex_val or "").strip().lstrip("#")
    if not re.fullmatch(r"[0-9A-Fa-f]{6}", hx):
        return 0.0
    r = int(hx[0:2], 16) / 255.0
    g = int(hx[2:4], 16) / 255.0
    b = int(hx[4:6], 16) / 255.0
    return max(r, g, b) - min(r, g, b)


def _extract_container_lums(
    container: ET._Element,
    theme_colors: Optional[dict[str, str]],
) -> list[float]:
    lums: list[float] = []
    tmap = theme_colors or {}
    for clr in container.findall(f".//{{{A_NS}}}srgbClr"):
        lum = _hex_luminance(clr.get("val", ""))
        if lum is not None:
            lums.append(lum)
    if tmap:
        for sch in container.findall(f".//{{{A_NS}}}schemeClr"):
            key = (sch.get("val") or "").strip()
            if key in tmap:
                parent = sch.getparent()
                resolved = _resolve_color_el(parent, tmap) if parent is not None else None
                if resolved is not None and resolved[1] > 0.15:
                    lum = _hex_luminance(resolved[0])
                    if lum is not None:
                        lums.append(lum)
    return lums


def _has_full_canvas_pic(root_cand: Optional[ET._Element], slide_area: float) -> bool:
    if root_cand is None:
        return False
    sp_tree = root_cand.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if sp_tree is None:
        return False
    return any(ln == "pic" and (box[2] * box[3]) >= slide_area * 0.55 for ln, _, box in _iter_tree_world(sp_tree))


def _sample_full_canvas_pic_lum(
    root_cand: Optional[ET._Element],
    part_path: Optional[str],
    zmap: Optional[dict[str, bytes]],
    slide_area: float,
) -> Optional[float]:
    if root_cand is None or not part_path or not zmap:
        return None
    sp_tree = root_cand.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if sp_tree is None:
        return None
    rels_p = _rels_path(part_path)
    if rels_p not in zmap:
        return None
    r_map = {
        rel.get("Id") or "": _resolve_rel(part_path, rel.get("Target", ""))
        for rel in ET.fromstring(zmap[rels_p])
        if rel.get("TargetMode") != "External"
    }
    for ln, el, box in _iter_tree_world(sp_tree):
        if ln == "pic" and (box[2] * box[3]) >= slide_area * 0.55:
            blip = el.find(f".//{{{A_NS}}}blip")
            rid = blip.get(f"{{{R_NS}}}embed", "") if blip is not None else ""
            blob = zmap.get(r_map.get(rid, ""))
            if not blob:
                continue
            try:
                with Image.open(io.BytesIO(blob)) as im:
                    thumb = im.convert("RGB").resize((24, 24), Image.Resampling.BILINEAR)
                    pxs = list(thumb.getdata())
                    return sum((0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0 for r, g, b in pxs) / max(1, len(pxs))
            except Exception:
                continue
    return None


def _detect_slide_dark_stage(
    sl_root: ET._Element,
    font_profile: dict[str, Any],
    slide_size_pt: tuple[float, float],
    *,
    theme_colors: Optional[dict[str, str]] = None,
    layout_root: Optional[ET._Element] = None,
    master_root: Optional[ET._Element] = None,
    zmap: Optional[dict[str, bytes]] = None,
    slide_part: Optional[str] = None,
    layout_part: Optional[str] = None,
    master_part: Optional[str] = None,
) -> bool:
    slide_area = max(1.0, slide_size_pt[0] * slide_size_pt[1])

    def _full_sp_darkness(root_cand: Optional[ET._Element]) -> Optional[bool]:
        if root_cand is None:
            return None
        sp_tree = root_cand.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            return None
        for ln, el, box in _iter_tree_world(sp_tree):
            if ln == "sp" and (box[2] * box[3]) >= slide_area * 0.45:
                sp_pr = el.find(f"{{{P_NS}}}spPr")
                if sp_pr is not None:
                    bd_lums = _extract_container_lums(sp_pr, theme_colors)
                    if bd_lums:
                        mean_l = sum(bd_lums) / len(bd_lums)
                        if mean_l < 0.35:
                            return True
                        if mean_l > 0.65:
                            return False
        return None

    # 1. Topmost slide full-canvas shape (covers pictures/bg)
    res_sl_sp = _full_sp_darkness(sl_root)
    if res_sl_sp is not None:
        return res_sl_sp

    # 2. Full-canvas backdrop picture on slide or layout (occludes <p:bg>)
    has_pic_bd = _has_full_canvas_pic(sl_root, slide_area) or _has_full_canvas_pic(layout_root, slide_area)
    if has_pic_bd:
        for rc, rp in ((sl_root, slide_part), (layout_root, layout_part), (master_root, master_part)):
            pic_lum = _sample_full_canvas_pic_lum(rc, rp, zmap, slide_area)
            if pic_lum is not None:
                if pic_lum < 0.45:
                    return True
                if pic_lum > 0.65:
                    return False

    # 3. Layout/Master full-canvas shape
    for rc_sp in (layout_root, master_root):
        res_lay_sp = _full_sp_darkness(rc_sp)
        if res_lay_sp is not None:
            return res_lay_sp

    # 4. Slide/layout/master <p:bg> (covers <p:bgPr> and <p:bgRef><a:schemeClr val="bg1"/></p:bgRef>)
    if not has_pic_bd:
        for root_cand, cand_part in ((sl_root, slide_part), (layout_root, layout_part), (master_root, master_part)):
            if root_cand is None:
                continue
            c_sld = root_cand.find(f"{{{P_NS}}}cSld")
            bg_el = c_sld.find(f"{{{P_NS}}}bg") if c_sld is not None else None
            if bg_el is not None:
                bg_lums = _extract_container_lums(bg_el, theme_colors)
                if bg_lums:
                    return (sum(bg_lums) / len(bg_lums)) < 0.35
                if cand_part and zmap:
                    bg_blip = bg_el.find(f".//{{{A_NS}}}blip")
                    if bg_blip is not None:
                        rid = bg_blip.get(f"{{{R_NS}}}embed", "")
                        rels_p = _rels_path(cand_part)
                        if rid and rels_p in zmap:
                            for rel in ET.fromstring(zmap[rels_p]):
                                if rel.get("Id") == rid:
                                    blob = zmap.get(_resolve_rel(cand_part, rel.get("Target", "")))
                                    if blob:
                                        try:
                                            with Image.open(io.BytesIO(blob)) as im:
                                                pxs = list(im.convert("RGB").resize((24, 24), Image.Resampling.BILINEAR).getdata())
                                                ml = sum((0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0 for r, g, b in pxs) / max(1, len(pxs))
                                                return ml < 0.45
                                        except Exception:
                                            pass

    # 5. Text run brightness (only when background across slide/layout/master could not be resolved)
    run_lums: list[float] = []
    for rpr in sl_root.findall(f".//{{{A_NS}}}rPr"):
        sf = rpr.find(f"{{{A_NS}}}solidFill")
        if sf is not None:
            if theme_colors:
                res = _resolve_color_el(sf, theme_colors)
                if res is not None:
                    lum = _hex_luminance(res[0])
                    if lum is not None:
                        run_lums.append(lum)
                        continue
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

    return False


def _slide_needs_orphaned_dark_stage_restore(
    sl_root: ET._Element,
    layout_root: Optional[ET._Element],
    master_root: Optional[ET._Element],
    theme_colors: Optional[dict[str, str]],
    slide_size_pt: tuple[float, float],
) -> bool:
    """Detect dark donor slides whose inherited background vanished against a light master `bg1`."""
    slide_area = max(1.0, slide_size_pt[0] * slide_size_pt[1])
    if _has_full_canvas_pic(sl_root, slide_area) or _has_full_canvas_pic(layout_root, slide_area):
        return False
    for rc in (sl_root, layout_root):
        if rc is None:
            continue
        c_sld = rc.find(f"{{{P_NS}}}cSld")
        if c_sld is not None and c_sld.find(f"{{{P_NS}}}bg") is not None:
            return False
    if master_root is not None:
        m_csld = master_root.find(f"{{{P_NS}}}cSld")
        m_bg = m_csld.find(f"{{{P_NS}}}bg") if m_csld is not None else None
        if m_bg is not None:
            m_lums = _extract_container_lums(m_bg, theme_colors)
            if m_lums and (sum(m_lums) / len(m_lums)) < 0.55:
                return False

    sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if sp_tree is None:
        return False
    unfilled_lums: list[float] = []
    for sp_el in sp_tree.findall(f".//{{{P_NS}}}sp"):
        if _shape_has_opaque_fill(sp_el):
            continue
        for rpr in sp_el.findall(f".//{{{A_NS}}}rPr"):
            sf = rpr.find(f"{{{A_NS}}}solidFill")
            if sf is None:
                continue
            if theme_colors:
                res = _resolve_color_el(sf, theme_colors)
                if res is not None:
                    lum = _hex_luminance(res[0])
                    if lum is not None:
                        unfilled_lums.append(lum)
                        continue
            clr = sf.find(f"{{{A_NS}}}srgbClr")
            if clr is not None:
                lum = _hex_luminance(clr.get("val", ""))
                if lum is not None:
                    unfilled_lums.append(lum)
    if len(unfilled_lums) < 2:
        return False
    bright_cnt = sum(1 for lum in unfilled_lums if lum >= 0.72)
    return bright_cnt >= len(unfilled_lums) * 0.55


def _is_light_mask_fill(
    sp_el: ET._Element,
    theme_colors: dict[str, str],
) -> tuple[bool, bool]:
    """Return `(is_light_mask, is_opaque_white_solid)` for an empty `<p:sp>`."""
    sp_pr = sp_el.find(f"{{{P_NS}}}spPr")
    if sp_pr is None:
        return (False, False)

    sf = sp_pr.find(f"{{{A_NS}}}solidFill")
    if sf is not None:
        sc = sf.find(f"{{{A_NS}}}schemeClr")
        if sc is not None:
            val_low = (sc.get("val") or "").strip().lower()
            al_el = sc.find(f"{{{A_NS}}}alpha")
            raw_al = int(al_el.get("val", "100000")) if al_el is not None and (al_el.get("val") or "").isdigit() else 100000
            resolved = _resolve_color_el(sf, theme_colors) if theme_colors else None
            if resolved is not None:
                lum = _hex_luminance(resolved[0])
                chroma = _hex_chroma(resolved[0])
                eff_al = resolved[1]
                is_light = bool(val_low in ("bg1", "lt1", "lt2", "tx2") and lum is not None and lum >= 0.72 and eff_al > 0.05)
                is_white = bool(val_low in ("bg1", "lt1", "lt2") and lum is not None and lum >= 0.88 and chroma <= 0.12 and eff_al >= 0.50)
                return (is_light, is_white)
            is_light = val_low in ("bg1", "lt1", "tx2") and raw_al > 5000
            is_white = val_low in ("bg1", "lt1") and raw_al >= 50000
            return (is_light, is_white)

        sr = sf.find(f"{{{A_NS}}}srgbClr")
        if sr is not None:
            resolved = _resolve_color_el(sf, theme_colors)
            if resolved is not None:
                lum = _hex_luminance(resolved[0])
                chroma = _hex_chroma(resolved[0])
                eff_al = resolved[1]
                is_light = bool(lum is not None and lum >= 0.72 and eff_al > 0.05)
                is_white = bool(lum is not None and lum >= 0.88 and chroma <= 0.12 and eff_al >= 0.50)
                return (is_light, is_white)
        return (False, False)

    gf = sp_pr.find(f"{{{A_NS}}}gradFill")
    if gf is not None:
        stops: list[tuple[float, float, float, str]] = []
        for gs in gf.findall(f"./{{{A_NS}}}gsLst/{{{A_NS}}}gs"):
            sc = gs.find(f"{{{A_NS}}}schemeClr")
            s_key = (sc.get("val") or "").strip().lower() if sc is not None else ""
            res = _resolve_color_el(gs, theme_colors)
            if res is not None:
                lum = _hex_luminance(res[0])
                if lum is not None:
                    stops.append((lum, _hex_chroma(res[0]), res[1], s_key))
            elif s_key in ("bg1", "lt1"):
                al_el = sc.find(f"{{{A_NS}}}alpha")
                raw_al = (int(al_el.get("val", "100000")) / 100000.0) if al_el is not None and (al_el.get("val") or "").isdigit() else 1.0
                stops.append((1.0, 0.0, raw_al, s_key))
        vis = [st for st in stops if st[2] > 0.05]
        if vis and any(st[2] >= 0.35 for st in vis):
            if all((st[0] >= 0.80 and st[1] <= 0.22) or st[3] in ("bg1", "lt1") for st in vis):
                return (True, False)
        return (False, False)

    has_explicit_fill = any(
        sp_pr.find(f"{{{A_NS}}}{ft}") is not None
        for ft in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")
    )
    if not has_explicit_fill:
        fill_ref = sp_el.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef")
        if fill_ref is not None and (fill_ref.get("idx") or "0") != "0":
            res = _resolve_color_el(fill_ref, theme_colors)
            if res is not None:
                lum = _hex_luminance(res[0])
                if lum is not None and lum >= 0.80 and _hex_chroma(res[0]) <= 0.22 and res[1] > 0.05:
                    return (True, False)
    return (False, False)


def _collect_dark_mask_shapes(
    sp_tree: ET._Element,
    theme_colors: dict[str, str],
) -> list[ET._Element]:
    """Identify light-filled `-mask` shapes and orphan white rectangles across `<p:spTree>` and `<p:grpSp>`."""
    empty_sps: list[tuple[ET._Element, tuple[float, float, float, float], str]] = []
    dark_text_centers: list[tuple[float, float]] = []
    frame_boxes: list[tuple[float, float, float, float]] = []

    for ln, el, box in _iter_tree_world(sp_tree):
        if ln == "graphicFrame":
            frame_boxes.append(box)
            continue
        if ln != "sp" or el.find(f".//{{{P_NS}}}ph") is not None:
            continue
        tx_body = el.find(f"{{{P_NS}}}txBody")
        txt = "".join(t.text or "" for t in tx_body.findall(f".//{{{A_NS}}}t")).strip() if tx_body is not None else ""
        if not txt:
            c_nv = el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
            nm = (c_nv.get("name") or "").strip() if c_nv is not None else ""
            empty_sps.append((el, box, nm))
        else:
            sp_pr = el.find(f"{{{P_NS}}}spPr")
            has_own_fill = sp_pr is not None and (
                sp_pr.find(f"{{{A_NS}}}solidFill") is not None or sp_pr.find(f"{{{A_NS}}}gradFill") is not None
            )
            if not has_own_fill:
                lums = _extract_container_lums(tx_body, theme_colors)
                if lums and (sum(lums) / len(lums)) < 0.45:
                    dark_text_centers.append((box[0] + box[2] * 0.5, box[1] + box[3] * 0.5))

    mask_els: list[ET._Element] = []
    for el, box, nm in empty_sps:
        is_light_any, is_opaque_white = _is_light_mask_fill(el, theme_colors)
        if nm.lower().endswith("-mask") and is_light_any:
            mask_els.append(el)
            continue
        if is_opaque_white and box[2] >= 55.0 and box[3] >= 40.0:
            geom = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}prstGeom")
            prst = (geom.get("prst") or "rect").strip() if geom is not None else "rect"
            if prst != "rect":
                continue
            bx0, by0, bw, bh = box
            bx1, by1 = bx0 + bw, by0 + bh
            has_dark_txt = any(bx0 <= cx <= bx1 and by0 <= cy <= by1 for cx, cy in dark_text_centers)
            box_area = max(1.0, bw * bh)
            has_frame = any(
                max(0.0, min(bx1, fx + fw) - max(bx0, fx)) * max(0.0, min(by1, fy + fh) - max(by0, fy)) >= box_area * 0.30
                for fx, fy, fw, fh in frame_boxes
            )
            if not has_dark_txt and not has_frame:
                mask_els.append(el)

    return mask_els


def _remove_elements_and_prune(
    root: ET._Element,
    rels_el: Optional[ET._Element],
    els: list[ET._Element],
) -> int:
    if not els:
        return 0
    removed_ids = {
        v
        for shape in els
        for node in shape.iter()
        for k, v in node.attrib.items()
        if k.startswith(f"{{{R_NS}}}")
    }
    removed_count = 0
    for el_rm in els:
        parent = el_rm.getparent()
        if parent is not None:
            parent.remove(el_rm)
            removed_count += 1
    if removed_count:
        _prune_dangling_connectors(root)
    if removed_ids and rels_el is not None:
        removed_ids.difference_update(
            v
            for node in root.iter()
            for k, v in node.attrib.items()
            if k.startswith(f"{{{R_NS}}}")
        )
        for rel in list(rels_el):
            if rel.get("Id") in removed_ids:
                rels_el.remove(rel)
    return removed_count


def _slide_has_native_top_nav(sl_root: ET._Element, sw_pt: float) -> bool:
    sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if sp_tree is None:
        return False
    for ch in sp_tree:
        if ch.tag.split("}")[-1] != "grpSp":
            continue
        xf = ch.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
        if xf is None:
            continue
        off = xf.find(f"{{{A_NS}}}off")
        ext = xf.find(f"{{{A_NS}}}ext")
        if off is None or ext is None:
            continue
        y = int(off.get("y", "0") or 0) / EMU_PER_PT
        w = int(ext.get("cx", "0") or 0) / EMU_PER_PT
        h = int(ext.get("cy", "0") or 0) / EMU_PER_PT
        if -15.0 <= y <= 24.0 and h <= 68.0 and w >= sw_pt * 0.50:
            return True
    return False


def _box_overlap_ratio(cover_box: tuple[float, float, float, float], target_box: tuple[float, float, float, float]) -> float:
    cx, cy, cw, ch = cover_box
    tx, ty, tw, th = target_box
    t_area = tw * th
    if t_area <= 1e-6 or cw <= 0.0 or ch <= 0.0:
        return 0.0
    ix = max(0.0, min(cx + cw, tx + tw) - max(cx, tx))
    iy = max(0.0, min(cy + ch, ty + th) - max(cy, ty))
    return (ix * iy) / t_area


def _is_ghost_calligraphy_blur_png(
    pic_el: ET._Element,
    media_part: str,
    zmap: dict[str, bytes],
) -> bool:
    """Return True if `<p:pic>` is a semi-transparent translucent raster PNG glow/calligraphy blur."""
    if not media_part or not media_part.lower().endswith(".png") or media_part not in zmap:
        return False
    blip = pic_el.find(f".//{{{A_NS}}}blip")
    if blip is None or blip.find(f".//{{{ASVG_NS}}}svgBlip") is not None:
        return False
    if pic_el.find(f"{{{P_NS}}}blipFill/{{{A_NS}}}tile") is not None:
        return False
    try:
        with Image.open(io.BytesIO(zmap[media_part])) as im:
            has_alpha = im.mode in ("RGBA", "LA", "PA") or (im.mode == "P" and "transparency" in im.info)
            if not has_alpha:
                return False
            alpha = np.array(im.convert("RGBA"), dtype=np.uint8)[..., 3]
    except Exception:
        return False
    visible_frac = float((alpha > 8).mean())
    translucent_frac = float(((alpha > 8) & (alpha < 245)).mean())
    opaque_frac = float((alpha >= 245).mean())
    return bool(0.02 <= visible_frac <= 0.88 and translucent_frac >= 0.02 and translucent_frac >= opaque_frac * 0.8)


def _rpr_effective_lum(
    rpr: ET._Element,
    theme_colors: dict[str, str],
) -> Optional[float]:
    sf = rpr.find(f"{{{A_NS}}}solidFill")
    if sf is not None:
        res = _resolve_color_el(sf, theme_colors)
        if res is not None:
            return relative_luminance(res[0])
        srgb = sf.find(f"{{{A_NS}}}srgbClr")
        if srgb is not None and srgb.get("val"):
            return _hex_luminance(srgb.get("val", ""))
    gf = rpr.find(f"{{{A_NS}}}gradFill")
    if gf is not None:
        effs = [c for c in (_resolve_color_el(gs, theme_colors) for gs in gf.findall(f"{{{A_NS}}}gsLst/{{{A_NS}}}gs")) if c is not None]
        if effs:
            return max(relative_luminance(h) for h, _ in effs)
    return None


def _lock_rewritten_char_cluster_polarity(
    cluster_els: list[ET._Element],
    theme_colors: dict[str, str],
    light_hex: str,
) -> int:
    """Ensure rewritten dark-stage hero char_cluster runs never stay dark (<0.25 luminance)."""
    safe_light = clamp_hex(light_hex, "FFFFFF")
    tx1_lum = _hex_luminance(clamp_hex(theme_colors.get("tx1", "000000"), "000000"))
    tx1_val = tx1_lum if tx1_lum is not None else 0.0
    locked = 0
    for sp_el in cluster_els:
        tx_body = sp_el.find(f"{{{P_NS}}}txBody")
        if tx_body is None:
            continue
        def_rprs = list(tx_body.findall(f".//{{{A_NS}}}pPr/{{{A_NS}}}defRPr"))
        run_rprs = list(tx_body.findall(f".//{{{A_NS}}}r/{{{A_NS}}}rPr"))
        def_lums = [l for l in (_rpr_effective_lum(d, theme_colors) for d in def_rprs) if l is not None]
        fallback_lum = def_lums[0] if def_lums else tx1_val
        targets = run_rprs if run_rprs else def_rprs
        for rpr in targets:
            lum = _rpr_effective_lum(rpr, theme_colors)
            eff_lum = lum if lum is not None else fallback_lum
            if eff_lum < 0.25:
                sf_new = ET.Element(f"{{{A_NS}}}solidFill")
                ET.SubElement(sf_new, f"{{{A_NS}}}srgbClr", val=safe_light)
                _insert_fill_into_rpr(rpr, sf_new)
                locked += 1
    return locked


def _collect_ghost_blur_cluster_pics(
    rewritten_clusters: list[list[tuple[str, ET._Element, tuple[float, float, float, float], int]]],
    pic_items: list[tuple[ET._Element, tuple[float, float, float, float]]],
    pic_world_indices: list[int],
    pic_specs: dict[int, Any],
    hide_pic_ids: set[int],
    already_removed_ids: set[int],
    r_map: dict[str, str],
    zmap: dict[str, bytes],
    slide_area: float,
) -> list[ET._Element]:
    """Identify decorative semi-transparent PNG brush blurs behind rewritten hero char_clusters."""
    ghost_els: list[ET._Element] = []
    chosen_ids: set[int] = set(already_removed_ids)
    for cluster_items in rewritten_clusters:
        if len(cluster_items) < 2:
            continue
        c_min_widx = min(w_idx for _, _, _, w_idx in cluster_items)
        c_boxes = [box for _, _, box, _ in cluster_items]
        ux0 = min(b[0] for b in c_boxes)
        uy0 = min(b[1] for b in c_boxes)
        ux1 = max(b[0] + b[2] for b in c_boxes)
        uy1 = max(b[1] + b[3] for b in c_boxes)
        union_box = (ux0, uy0, max(1.0, ux1 - ux0), max(1.0, uy1 - uy0))

        for pi, ((pic_el, p_box), p_widx) in enumerate(zip(pic_items, pic_world_indices)):
            if pi in hide_pic_ids or pi in pic_specs or id(pic_el) in chosen_ids:
                continue
            if p_widx >= c_min_widx:
                continue
            if (p_box[2] * p_box[3]) >= 0.70 * slide_area:
                continue
            ov_union = _box_overlap_ratio(p_box, union_box)
            max_char_ov = max(_box_overlap_ratio(p_box, cb) for cb in c_boxes)
            if ov_union < 0.40 and max_char_ov < 0.50:
                continue
            blip = pic_el.find(f".//{{{A_NS}}}blip")
            rid = blip.get(f"{{{R_NS}}}embed", "") if blip is not None else ""
            media_part = r_map.get(rid, "")
            if _is_ghost_calligraphy_blur_png(pic_el, media_part, zmap):
                ghost_els.append(pic_el)
                chosen_ids.add(id(pic_el))
    return ghost_els


def _next_sp_tree_shape_id(sp_tree: ET._Element) -> int:
    """Return the next unused numeric cNvPr id within a slide spTree."""
    return (
        max(
            (int(c.get("id", "0")) for c in sp_tree.findall(f".//{{{P_NS}}}cNvPr") if (c.get("id") or "").isdigit()),
            default=100,
        )
        + 1
    )


def _prune_orphan_rels(root: ET._Element, rels_el: Optional[ET._Element], candidate_rids: list[str]) -> None:
    """Remove candidate relationship IDs from `rels_el` once no node in `root` references them."""
    if not candidate_rids or rels_el is None:
        return
    still_used = {
        v
        for node in root.iter()
        for k, v in node.attrib.items()
        if k.startswith(f"{{{R_NS}}}")
    }
    to_drop = set(candidate_rids) - still_used
    if not to_drop:
        return
    for rel in list(rels_el):
        if rel.get("Id") in to_drop:
            rels_el.remove(rel)


def _bg_blip_is_domain_scene(
    root_el: Optional[ET._Element],
    owner_part: Optional[str],
    zmap: dict[str, bytes],
) -> tuple[bool, Optional[str]]:
    """Return (is_domain_scene_bg, media_part) for a slide/layout `<p:bg><p:bgPr><a:blipFill>`."""
    if root_el is None or not owner_part:
        return (False, None)
    bg_pr = root_el.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg/{{{P_NS}}}bgPr")
    if bg_pr is None:
        return (False, None)
    blip = bg_pr.find(f"{{{A_NS}}}blipFill/{{{A_NS}}}blip")
    if blip is None:
        return (False, None)
    rid = blip.get(f"{{{R_NS}}}embed") or ""
    if not rid:
        return (False, None)
    rels_p = _rels_path(owner_part)
    if rels_p not in zmap:
        return (False, None)
    rels_root = ET.fromstring(zmap[rels_p])
    media_part: Optional[str] = None
    for rel in rels_root:
        if rel.get("Id") == rid and rel.get("TargetMode") != "External":
            media_part = _resolve_rel(owner_part, rel.get("Target", ""))
            break
    if not media_part or media_part not in zmap:
        return (False, None)
    sem = _analyze_media_semantics(zmap[media_part])
    is_domain = bool(sem.get("is_photographic") and sem.get("is_high_edge_variance"))
    return (is_domain, media_part)


def _apply_stage_gradient_bg(
    sl_root: ET._Element,
    palette: Palette,
    *,
    solid_hex: Optional[str] = None,
    gradient_pair: Optional[tuple[str, str]] = None,
) -> list[str]:
    """Replace `<p:bg>` cleanly with a native palette stage `<a:gradFill>` (or solid fill) and return old rIds."""
    c_sld = sl_root.find(f"{{{P_NS}}}cSld")
    if c_sld is None:
        return []
    old_rids: list[str] = []
    for old_bg in list(c_sld.findall(f"{{{P_NS}}}bg")):
        for node in old_bg.iter():
            for ak, av in node.attrib.items():
                if ak.startswith(f"{{{R_NS}}}") and av:
                    old_rids.append(av)
        c_sld.remove(old_bg)

    new_bg = ET.Element(f"{{{P_NS}}}bg")
    bg_pr = ET.SubElement(new_bg, f"{{{P_NS}}}bgPr")
    if solid_hex:
        sf = ET.SubElement(bg_pr, f"{{{A_NS}}}solidFill")
        ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=clamp_hex(solid_hex, palette.stage_bg))
    else:
        c0, c1 = gradient_pair if gradient_pair else (palette.stage_bg, palette.stage_bg_alt)
        gf = ET.SubElement(bg_pr, f"{{{A_NS}}}gradFill", rotWithShape="1")
        gs_lst = ET.SubElement(gf, f"{{{A_NS}}}gsLst")
        gs0 = ET.SubElement(gs_lst, f"{{{A_NS}}}gs", pos="0")
        ET.SubElement(gs0, f"{{{A_NS}}}srgbClr", val=clamp_hex(c0, palette.stage_bg))
        gs1 = ET.SubElement(gs_lst, f"{{{A_NS}}}gs", pos="100000")
        ET.SubElement(gs1, f"{{{A_NS}}}srgbClr", val=clamp_hex(c1, palette.stage_bg_alt))
        ET.SubElement(gf, f"{{{A_NS}}}lin", ang="2700000", scaled="1")
    ET.SubElement(bg_pr, f"{{{A_NS}}}effectLst")
    c_sld.insert(0, new_bg)
    return old_rids


def _shape_has_opaque_fill(sp_el: ET._Element) -> bool:
    """Return True if shape spPr defines a visibly opaque solid/gradient fill."""
    sp_pr = sp_el.find(f"{{{P_NS}}}spPr")
    if sp_pr is None or sp_pr.find(f"{{{A_NS}}}noFill") is not None:
        return False
    sf = sp_pr.find(f"{{{A_NS}}}solidFill")
    if sf is not None:
        for clr in list(sf):
            a_el = clr.find(f"{{{A_NS}}}alpha")
            if a_el is not None and (a_el.get("val") or "").isdigit():
                if int(a_el.get("val") or "100000") < 45000:
                    return False
        return True
    gf = sp_pr.find(f"{{{A_NS}}}gradFill")
    if gf is not None:
        for gs in gf.findall(f".//{{{A_NS}}}gs"):
            for clr in list(gs):
                a_el = clr.find(f"{{{A_NS}}}alpha")
                if a_el is None or not (a_el.get("val") or "").isdigit() or int(a_el.get("val") or "100000") >= 45000:
                    return True
        return False
    return False


def _inject_craft_motif_entry(
    sp_tree: ET._Element,
    cm_entry: dict[str, Any],
    palette: Palette,
    callout_font: str,
    next_sp_id: int,
) -> tuple[int, int]:
    """Instantiate and append a real template-distilled OOXML Craft Motif `<p:grpSp>` onto `sp_tree`."""
    mid = str(cm_entry.get("motif_id") or cm_entry.get("component_id") or "").strip()
    if not mid:
        return (0, next_sp_id)
    items = [dict(it) for it in (cm_entry.get("items") or []) if isinstance(it, dict)]
    if not items:
        return (0, next_sp_id)

    raw_box = cm_entry.get("box_pt") or cm_entry.get("box") or [38.0, 104.0, 884.0, 396.0]
    if isinstance(raw_box, (list, tuple)) and len(raw_box) >= 4:
        x_in, y_in, w_in, h_in = (
            max(0.5, float(raw_box[i]) / 72.0) if i >= 2 else float(raw_box[i]) / 72.0
            for i in range(4)
        )
    else:
        x_in, y_in, w_in, h_in = 0.52, 1.44, 12.28, 5.50

    used_ids = {
        int(c.get("id", "0"))
        for c in sp_tree.findall(f".//{{{P_NS}}}cNvPr")
        if (c.get("id") or "").isdigit()
    }
    cur_id = max(100, int(next_sp_id))
    while cur_id in used_ids:
        cur_id += 1

    res = instantiate_motif_component(
        mid,
        items,
        box_in=(x_in, y_in, w_in, h_in),
        style=palette.name,
        mode=palette.mode,
        palette=palette,
        columns=cm_entry.get("columns"),
        gap_in=float(cm_entry.get("gap_in", 0.24)),
        font_family=cm_entry.get("font_family") or callout_font,
        start_id=cur_id,
    )
    root_el = ET.fromstring(res["group_xml"].encode("utf-8"))
    for cnv in root_el.findall(f".//{{{P_NS}}}cNvPr"):
        while cur_id in used_ids:
            cur_id += 1
        cnv.set("id", str(cur_id))
        used_ids.add(cur_id)
        cur_id += 1
    sp_tree.append(root_el)
    return (1, cur_id)


def rewrite_deck_in_place(
    src_pptx: str | Path,
    rewrite_spec: dict[str, Any] | str | Path,
    out_pptx: str | Path | None = None,
    *,
    sanitize_donor_residue: bool | None = None,
) -> dict[str, Any]:
    """Faithfully rewrite an assembled deck according to `rewrite_spec.json` and post-audit it."""
    with tempfile.TemporaryDirectory(prefix="openppt_comp_") as tmp_dir:
        return _rewrite_deck_in_place_with_tmp(
            src_pptx,
            rewrite_spec,
            out_pptx,
            Path(tmp_dir),
            sanitize_donor_residue=sanitize_donor_residue,
        )


def _rewrite_deck_in_place_with_tmp(
    src_pptx: str | Path,
    rewrite_spec: dict[str, Any] | str | Path,
    out_pptx: str | Path | None,
    comp_tmp_dir: Path,
    *,
    sanitize_donor_residue: bool | None = None,
) -> dict[str, Any]:
    if isinstance(rewrite_spec, (str, Path)):
        spec = json.loads(Path(rewrite_spec).read_text(encoding="utf-8"))
    else:
        spec = dict(rewrite_spec)

    src_p = Path(src_pptx).resolve()
    dest_p = Path(out_pptx or spec.get("out_pptx") or src_pptx).resolve()
    font_profile = _coerce_font_profile(spec.get("font_profile"))

    with zipfile.ZipFile(str(src_p), "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist() if not n.endswith("/")}

    embedded_fonts = _extract_embedded_fonts(zmap)
    if spec.get("scrub_master_watermarks", True):
        _scrub_master_watermarks(zmap)
    _scrub_dangling_tags_in_package(zmap)

    slide_parts, slide_size_pt = _slide_paths_and_size(zmap)

    # Load contract when provided so validator, sync_groups, and visual audit share context
    contract_hint = spec.get("contract")
    c_data = None
    if contract_hint:
        c_data = (
            json.loads(Path(contract_hint).read_text(encoding="utf-8"))
            if isinstance(contract_hint, (str, Path))
            else contract_hint
        )

    resolved_style_hint = (
        spec.get("style")
        or (c_data.get("resolved_style") if isinstance(c_data, dict) else None)
    )
    eff_visual_mode = str(spec.get("mode") or "")
    if eff_visual_mode not in ("flagship_3d", "scientific"):
        rs_low = str(resolved_style_hint or "").lower()
        if any(k in rs_low for k in ("nsfc", "scientific", "academic", "crimson_award", "teal_lab", "warm_academic", "slate_minimal")):
            eff_visual_mode = "scientific"
        elif resolved_style_hint or font_profile.get("display_ea") in ("优设标题黑", "Noto Serif SC", "Source Han Serif SC Heavy", "创客贴金刚体", "OPPOSans H"):
            eff_visual_mode = "flagship_3d"
        else:
            eff_visual_mode = "scientific"

    c_for_autofix = c_data if isinstance(c_data, dict) else extract_slot_contract(src_p)
    use_autofix = bool(spec.get("autofix", True))
    cleaned_spec, spec_validation = validate_and_autofix_rewrite_spec(
        c_for_autofix,
        spec,
        mode=eff_visual_mode,
        autofix=use_autofix,
    )
    if use_autofix:
        spec = cleaned_spec
        font_profile = _coerce_font_profile(spec.get("font_profile"))

    # Expand sync_groups and detected donor brands from contract when provided
    per_slide_specs: dict[int, dict[str, Any]] = {}
    raw_slides = spec.get("slides", {})
    if isinstance(raw_slides, dict):
        for sk, sv in raw_slides.items():
            per_slide_specs[int(sk)] = copy.deepcopy(sv)
    elif isinstance(raw_slides, list):
        for item in raw_slides:
            per_slide_specs[int(item["slide"])] = copy.deepcopy(item)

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
    contract_for_brands = c_data if isinstance(c_data, dict) else c_for_autofix
    raw_kb = spec.get("keep_branding")
    if raw_kb is None and isinstance(contract_for_brands, dict):
        raw_kb = contract_for_brands.get("keep_branding")
    keep_branding = bool(raw_kb)
    if isinstance(contract_for_brands, dict) and not keep_branding:
        user_written_texts: list[str] = [str(v) for v in (sync_map or {}).values()]
        for sv in per_slide_specs.values():
            for sl_val in (sv.get("slots") or {}).values():
                if isinstance(sl_val, dict):
                    user_written_texts.append(str(sl_val.get("text") or sl_val.get("t") or ""))
                else:
                    user_written_texts.append(str(sl_val or ""))
        joined_user_texts = "\n".join(user_written_texts)
        for brand in contract_for_brands.get("detected_donor_brands") or []:
            b_str = str(brand).strip()
            if not b_str or b_str.startswith("logo:") or len(b_str) < 3:
                continue
            if b_str not in joined_user_texts and b_str not in merged_extra_forbidden:
                merged_extra_forbidden.append(b_str)

    contract_slides_by_no = (
        {int(sl.get("slide", 0)): sl for sl in (c_for_autofix.get("slides") or []) if isinstance(sl, dict)}
        if isinstance(c_for_autofix, dict)
        else {}
    )

    theme_colors = _extract_theme_colors(zmap)
    active_layouts, active_masters, layout_to_slides, slide_to_layout = _collect_active_layout_and_master_parts(
        zmap,
        slide_parts,
    )

    # Track [Content_Types].xml extensions
    ct_root = ET.fromstring(zmap["[Content_Types].xml"])
    ct_defaults: dict[str, str] = {}
    for el in ct_root:
        if el.tag.split("}")[-1] == "Default":
            ct_defaults[(el.get("Extension") or "").lower()] = el.get("ContentType") or ""

    if sanitize_donor_residue is not None:
        eff_sanitize_donor = bool(sanitize_donor_residue)
    elif spec.get("sanitize_donor_residue") is not None:
        eff_sanitize_donor = bool(spec.get("sanitize_donor_residue"))
    else:
        eff_sanitize_donor = not keep_branding

    neutralized_donor_media: list[dict[str, Any]] = []
    neutralized_pics: set[tuple[int, int]] = set()
    preserved_media_parts: set[str] = set()
    media_provenance: dict[str, str] = {}
    slides_keeping_layout_bg: dict[str, bool] = {}
    layout_pal_map: dict[str, Palette] = {}

    pic_counter = [1]
    stats: dict[str, Any] = {
        "slots_updated": 0,
        "slots_hidden": 0,
        "charts_updated": 0,
        "tables_updated": 0,
        "pics_replaced": 0,
        "pics_hidden": 0,
        "masks_removed": 0,
        "craft_motifs_inserted": 0,
        "broken_chart_workbooks_healed": 0,
        "chart_workbooks_rebuilt": 0,
        "chart_editability_degraded": [],
    }
    chart_data_errors: list[dict[str, Any]] = []
    fp_coerced = _coerce_font_profile(font_profile)
    callout_font = str(fp_coerced.get("body_bold_ea") or fp_coerced.get("body_ea") or "HarmonyOS Sans SC Medium")
    spec_for_visual_updates: dict[tuple[int, int], dict[str, Any]] = {}

    layout_to_master: dict[str, str] = {}
    for lay_p in active_layouts:
        lrels_p = _rels_path(lay_p)
        if lrels_p in zmap:
            for rel in ET.fromstring(zmap[lrels_p]):
                if rel.get("TargetMode") != "External" and (rel.get("Type") or "").endswith("/slideMaster"):
                    mtgt = _resolve_rel(lay_p, rel.get("Target", ""))
                    if mtgt in zmap:
                        layout_to_master[lay_p] = mtgt
                    break

    deck_hint_is_dark = False
    if resolved_style_hint:
        try:
            deck_hint_is_dark = get_palette(str(resolved_style_hint), mode=eff_visual_mode).is_dark_stage
        except Exception:
            deck_hint_is_dark = False

    slide_dark_map: dict[int, bool] = {}
    slide_native_nav_map: dict[int, bool] = {}
    for s_idx, sp_part in enumerate(slide_parts, start=1):
        sl_root = ET.fromstring(zmap[sp_part])
        lay_part = slide_to_layout.get(s_idx)
        lay_root = ET.fromstring(zmap[lay_part]) if lay_part and lay_part in zmap else None
        mst_part = layout_to_master.get(lay_part) if lay_part else None
        mst_root = ET.fromstring(zmap[mst_part]) if mst_part and mst_part in zmap else None
        if (
            eff_sanitize_donor
            and deck_hint_is_dark
            and not bool((per_slide_specs.get(s_idx) or {}).get("keep_bg"))
            and _slide_needs_orphaned_dark_stage_restore(sl_root, lay_root, mst_root, theme_colors, slide_size_pt)
        ):
            restore_pal = _adapt_palette_to_slide_polarity(
                get_palette(str(resolved_style_hint or "neon_blue"), mode="flagship_3d"),
                True,
            )
            _apply_stage_gradient_bg(sl_root, restore_pal)
            zmap[sp_part] = ET.tostring(sl_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            neutralized_donor_media.append(
                {
                    "slide": s_idx,
                    "kind": "orphaned_dark_slide_bg_restored",
                    "action": "applied_dark_stage_gradient",
                }
            )
        slide_dark_map[s_idx] = _detect_slide_dark_stage(
            sl_root,
            font_profile,
            slide_size_pt,
            theme_colors=theme_colors,
            layout_root=lay_root,
            master_root=mst_root,
            zmap=zmap,
            slide_part=sp_part,
            layout_part=lay_part,
            master_part=mst_part,
        )
        slide_native_nav_map[s_idx] = _slide_has_native_top_nav(sl_root, slide_size_pt[0])

    # Derive explicit or sync-group chapter tabs when supplied
    raw_tabs_opt = spec.get("tabs") or spec.get("chapters")
    derived_tabs: Optional[list[str]] = None
    if isinstance(raw_tabs_opt, (list, tuple)):
        clean_opt = [_strip_middle_dots(str(x)).strip()[:8] for x in raw_tabs_opt if str(x).strip()]
        if clean_opt:
            derived_tabs = clean_opt[:6]
    if derived_tabs is None and sync_map and isinstance(c_for_autofix, dict):
        nav_tab_gids: list[str] = []
        for sl_c in c_for_autofix.get("slides") or []:
            for sl_slot in sl_c.get("slots") or []:
                if sl_slot.get("role_hint") == "nav_tab" and sl_slot.get("sync_group"):
                    gid = str(sl_slot["sync_group"])
                    if gid not in nav_tab_gids:
                        nav_tab_gids.append(gid)
        if len(nav_tab_gids) >= 3:
            cand_tabs = [
                _strip_middle_dots(str(sync_map[gid])).strip()[:8]
                for gid in nav_tab_gids
                if gid in sync_map and str(sync_map[gid]).strip()
            ]
            if len(cand_tabs) >= 3:
                derived_tabs = cand_tabs[:6]

    forbidden_check_tokens = [
        tok.lower()
        for tok in (list(FORBIDDEN_PATTERNS) + list(merged_extra_forbidden))
        if str(tok).strip()
    ]

    for aux_part in active_layouts + active_masters:
        aux_root = ET.fromstring(zmap[aux_part])
        aux_tree = aux_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if aux_tree is None:
            continue
        aux_changed = False

        # Scrub middle dots across non-placeholder shapes in active layout/master XML parts
        for sp in aux_tree.findall(f".//{{{P_NS}}}sp"):
            if sp.find(f".//{{{P_NS}}}ph") is not None:
                continue
            for t_el in sp.findall(f".//{{{A_NS}}}t"):
                if t_el.text and ("\u00b7" in t_el.text or "\u30fb" in t_el.text):
                    t_el.text = _strip_middle_dots(t_el.text)
                    aux_changed = True

        # Rewrite/clean layout top-nav tabs when chapters/tabs supplied or donor brands detected
        nav_info = detect_layout_top_nav(aux_tree, slide_size_pt[0], slide_size_pt[1])
        if nav_info is not None:
            has_unharmonized_donor = False
            for tab_sp, _, _, tab_tx in nav_info["tabs"]:
                c_nv = tab_sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
                is_harm = bool(
                    c_nv is not None
                    and (
                        c_nv.get("descr") == "openppt_harmonized_nav"
                        or (c_nv.get("name") or "").startswith("openppt_nav_tab_")
                    )
                )
                if is_harm:
                    continue
                t_low = tab_tx.lower()
                if (
                    any(tok in t_low for tok in forbidden_check_tokens)
                    or MASTER_WATERMARK_RE.search(tab_tx)
                    or CORNER_BRAND_RE.search(tab_tx)
                    or INSTITUTION_RE.search(tab_tx)
                ):
                    has_unharmonized_donor = True
                    break
            if derived_tabs is not None or has_unharmonized_donor:
                ref_pnos = layout_to_slides.get(aux_part, [])
                all_slide_nav = bool(ref_pnos) and all(slide_native_nav_map.get(pno, False) for pno in ref_pnos)
                eff_tabs = derived_tabs or ["背景", "痛点", "架构", "实测", "规划"]
                nav_res = harmonize_layout_top_nav_tree(
                    aux_root,
                    eff_tabs,
                    sw_pt=slide_size_pt[0],
                    sh_pt=slide_size_pt[1],
                    active_tab_idx=None,
                    title_font=fp_coerced["display_ea"],
                    tab_font=fp_coerced["body_bold_ea"],
                    remove_entire_bar=all_slide_nav,
                )
                if nav_res["tabs_rewritten"] > 0 or nav_res["surplus_removed"] > 0:
                    aux_changed = True

        # Remove explicit forbidden/donor brand non-placeholder shapes in active layouts/masters
        if scrub_layout_master_donor_chrome(
            aux_root,
            sw_pt=slide_size_pt[0],
            sh_pt=slide_size_pt[1],
            extra_forbidden=merged_extra_forbidden,
            aggressive_corner_hf=False,
        ):
            aux_changed = True

        # Remove dark-stage light mask rectangles inside active dark slideLayouts (incl. grpSp)
        aux_rels_p = _rels_path(aux_part)
        aux_rels = ET.fromstring(zmap[aux_rels_p]) if aux_rels_p in zmap else None
        if aux_part in active_layouts:
            ref_pnos = layout_to_slides.get(aux_part, [])
            lay_is_dark = (
                (bool(ref_pnos) and all(slide_dark_map.get(pno, False) for pno in ref_pnos))
                or _detect_slide_dark_stage(
                    aux_root,
                    font_profile,
                    slide_size_pt,
                    theme_colors=theme_colors,
                    zmap=zmap,
                    slide_part=aux_part,
                )
            )
            if lay_is_dark:
                lay_masks = _collect_dark_mask_shapes(aux_tree, theme_colors)
                if lay_masks:
                    stats["masks_removed"] += _remove_elements_and_prune(aux_root, aux_rels, lay_masks)
                    aux_changed = True

        if aux_changed:
            zmap[aux_part] = ET.tostring(aux_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            if aux_rels is not None:
                zmap[aux_rels_p] = ET.tostring(aux_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")

    for s_idx, sp_part in enumerate(slide_parts, start=1):
        sl_spec_raw = per_slide_specs.get(s_idx)
        sl_spec = sl_spec_raw or {}
        sl_root = ET.fromstring(zmap[sp_part])
        sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            continue
        slide_is_dark = slide_dark_map.get(s_idx, False)
        rels_p = _rels_path(sp_part)
        sl_rels = ET.fromstring(zmap[rels_p]) if rels_p in zmap else ET.Element(f"{{{REL_NS}}}Relationships")

        pal_for_slide = _adapt_palette_to_slide_polarity(
            get_palette(
                str(resolved_style_hint or ("neon_blue" if slide_is_dark else "nsfc_navy")),
                mode="flagship_3d" if slide_is_dark else "scientific",
            ),
            slide_is_dark,
        )
        lay_part = slide_to_layout.get(s_idx)
        raw_rep_bg = sl_spec.get("replace_bg", spec.get("replace_bg"))
        keep_slide_bg = bool(sl_spec.get("keep_bg"))
        if lay_part:
            layout_pal_map.setdefault(lay_part, pal_for_slide)
            if not eff_sanitize_donor or keep_slide_bg or raw_rep_bg not in (None, False):
                slides_keeping_layout_bg[lay_part] = True

        if not sl_spec_raw and not eff_sanitize_donor:
            if slide_is_dark:
                mask_remove_els = _collect_dark_mask_shapes(sp_tree, theme_colors)
                if mask_remove_els:
                    stats["masks_removed"] += _remove_elements_and_prune(sl_root, sl_rels, mask_remove_els)
                    zmap[sp_part] = ET.tostring(sl_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                    zmap[rels_p] = ET.tostring(sl_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")
            continue

        max_sp_id = max(
            (int(c.get("id", "0")) for c in sp_tree.findall(f".//{{{P_NS}}}cNvPr") if (c.get("id") or "").isdigit()),
            default=100,
        )

        r_map = {r.get("Id") or "": _resolve_rel(sp_part, r.get("Target", "")) for r in sl_rels if r.get("TargetMode") != "External"}

        sp_items: list[tuple[str, ET._Element]] = []
        sp_meta: dict[str, tuple[ET._Element, tuple[float, float, float, float], int]] = {}
        nontext_sp_items: list[tuple[ET._Element, tuple[float, float, float, float]]] = []
        pic_items: list[tuple[ET._Element, tuple[float, float, float, float]]] = []
        pic_world_indices: list[int] = []
        chart_items: list[tuple[str, Optional[str]]] = []
        chart_frames: list[ET._Element] = []
        chart_boxes: list[tuple[float, float, float, float]] = []
        table_items: list[ET._Element] = []
        table_boxes: list[tuple[float, float, float, float]] = []
        mask_remove_els = _collect_dark_mask_shapes(sp_tree, theme_colors) if slide_is_dark else []

        slot_i = 0
        for world_idx, (ln, el, box) in enumerate(_iter_tree_world(sp_tree)):
            if ln == "sp":
                tx_body = el.find(f"{{{P_NS}}}txBody")
                txt = "".join(t.text or "" for t in tx_body.findall(f".//{{{A_NS}}}t")).strip() if tx_body is not None else ""
                if not txt:
                    nontext_sp_items.append((el, box))
                    continue
                sid = f"s{s_idx:02d}_t{slot_i:02d}"
                sp_items.append((sid, el))
                sp_meta[sid] = (el, box, world_idx)
                slot_i += 1
            elif ln == "pic":
                pic_items.append((el, box))
                pic_world_indices.append(world_idx)
            elif ln == "graphicFrame":
                ch_ref = el.find(f".//{{{C_NS}}}chart")
                if ch_ref is not None:
                    c_part = r_map.get(ch_ref.get(f"{{{R_NS}}}id", ""), "")
                    x_part = None
                    if c_part and _rels_path(c_part) in zmap:
                        for cr in ET.fromstring(zmap[_rels_path(c_part)]):
                            tgt = _resolve_rel(c_part, cr.get("Target", ""))
                            if tgt.endswith(".xlsx"):
                                x_part = tgt
                                break
                    chart_items.append((c_part, x_part))
                    chart_frames.append(el)
                    chart_boxes.append(box)
                if el.find(f".//{{{A_NS}}}tbl") is not None:
                    table_items.append(el)
                    table_boxes.append(box)

        # 1. Hide specified slots/pics cleanly BEFORE slot edits, or collect to remove after
        hide_slot_ids = {str(x) for x in sl_spec.get("hide_slots", [])} | {
            str(x) for x in sl_spec.get("hide_shapes", [])
        }
        to_remove_els: list[ET._Element] = list(mask_remove_els)
        stats["masks_removed"] += len(mask_remove_els)

        slot_specs_raw = sl_spec.get("slots", {})
        by_key: dict[str, Any] = {str(k): v for k, v in slot_specs_raw.items()}
        updated_sids: set[str] = set()
        for idx, (sid, sp_el) in enumerate(sp_items):
            if sid in hide_slot_ids or str(idx) in hide_slot_ids:
                to_remove_els.append(sp_el)
                stats["slots_hidden"] += 1
                continue
            sp_val = by_key.get(sid)
            if sp_val is None:
                sp_val = by_key.get(str(idx))
            if sp_val is not None:
                if apply_slot_spec(sp_el, sp_val, font_profile, box_pt=sp_meta[sid][1]):
                    stats["slots_updated"] += 1
                    updated_sids.add(sid)

        # 2. Pictures replace, Craft-Motif displacement, & donor residue neutralization
        sl_contract = contract_slides_by_no.get(s_idx, {})
        contract_pics_by_idx: dict[int, dict[str, Any]] = {}
        for cp in (sl_contract.get("pics") or []) + (sl_contract.get("replaceable_pics") or []):
            if isinstance(cp, dict) and cp.get("pic_idx") is not None:
                contract_pics_by_idx[int(cp["pic_idx"])] = cp

        cm_entries = [cm for cm in (sl_spec.get("craft_motifs") or []) if isinstance(cm, dict)]
        cm_replace_pic_ids: set[int] = set()
        for cm in cm_entries:
            for rpi in cm.get("replace_pic_idxs") or []:
                cm_replace_pic_ids.add(int(rpi))
                neutralized_pics.add((s_idx, int(rpi)))

        hide_pic_ids = {int(x) for x in sl_spec.get("hide_pics", [])} | cm_replace_pic_ids
        keep_pics_ids = {int(x) for x in (sl_spec.get("keep_pics") or [])}
        pic_specs = {int(k): v for k, v in sl_spec.get("pics", {}).items()}
        slide_area = max(1.0, slide_size_pt[0] * slide_size_pt[1])
        bg_replaced_on_slide = False

        for pi, (pic_el, p_box) in enumerate(pic_items):
            if pi in hide_pic_ids:
                to_remove_els.append(pic_el)
                stats["pics_hidden"] += 1
                if pi in cm_replace_pic_ids:
                    neutralized_donor_media.append(
                        {"slide": s_idx, "kind": "craft_motif_displaced_pic", "pic_idx": pi, "action": "removed_shape"}
                    )
                continue
            if pi in pic_specs:
                pv = pic_specs[pi]
                if isinstance(pv, dict) and pv.get("hide"):
                    to_remove_els.append(pic_el)
                    stats["pics_hidden"] += 1
                    neutralized_pics.add((s_idx, pi))
                else:
                    raw_blend_set = isinstance(pv, dict) and ("blend" in pv or "blend_mode" in pv)
                    comp_raw = str(pv.get("component") or "").strip() if isinstance(pv, dict) else ""
                    src_img = pv.get("src", "") if isinstance(pv, dict) else str(pv)
                    fit_m = pv.get("fit", "cover") if isinstance(pv, dict) else "cover"
                    kind_m = str((pv.get("kind") or pv.get("asset_kind") or "")).strip().lower() if isinstance(pv, dict) else ""
                    raw_blend = (pv.get("blend") or pv.get("blend_mode") or "auto") if isinstance(pv, dict) else "auto"
                    raw_origin = str(pv.get("source_origin") or "").strip() if isinstance(pv, dict) else ""
                    pic_source_origin = (
                        "engine_generated"
                        if (not src_img and comp_raw) or raw_origin == "engine_generated"
                        else (raw_origin if raw_origin in ("engine_generated", "user_supplied") else "user_supplied")
                    )
                    if not src_img and comp_raw:
                        comp_short = comp_raw.split(":", 1)[-1].lower()
                        bw_pt, bh_pt = float(p_box[2]), float(p_box[3])
                        slot_ar = (bw_pt / bh_pt) if bh_pt > 1.0 else 1.6
                        target_w = max(1200, min(2000, int(round(1000 * slot_ar))))
                        props_val = dict(pv.get("props") or {}) if isinstance(pv.get("props"), dict) else {}
                        comp_png = comp_tmp_dir / f"s{s_idx:02d}_p{pi:02d}_{comp_short}.png"
                        render_kwargs: dict[str, Any] = {
                            "style": str(resolved_style_hint or ("neon_blue" if slide_is_dark else "nsfc_navy")),
                            "mode": "flagship_3d" if slide_is_dark else "scientific",
                            "out_path": comp_png,
                            "size": (target_w, 1000),
                        }
                        try:
                            if "slot_box_pt" in inspect.signature(render_visual_component).parameters:
                                render_kwargs["slot_box_pt"] = (float(p_box[2]), float(p_box[3]))
                        except (TypeError, ValueError):
                            pass
                        render_visual_component(
                            comp_raw,
                            props_val,
                            **render_kwargs,
                        )
                        src_img = str(comp_png)
                        pv_upd = dict(pv)
                        pv_upd["src"] = src_img
                        if comp_short == "ui_dashboard" and not kind_m:
                            raw_ls = props_val.get("light_surface")
                            if raw_ls is None or bool(raw_ls):
                                kind_m = "ui_screenshot"
                                pv_upd["kind"] = "ui_screenshot"
                        if "fit" not in pv_upd and abs((target_w / 1000.0) - slot_ar) / max(0.1, slot_ar) > 0.15:
                            fit_m = "contain"
                            pv_upd["fit"] = "contain"
                        if not raw_blend_set:
                            if kind_m in ("ui_screenshot", "screenshot", "app_ui"):
                                raw_blend = "ui_device_frame"
                            else:
                                raw_blend = "raw"
                            pv_upd["blend"] = raw_blend
                        spec_for_visual_updates[(s_idx, pi)] = pv_upd
                    blend_m = (
                        "ui_device_frame"
                        if (raw_blend == "auto" and kind_m in ("ui_screenshot", "screenshot", "app_ui"))
                        else raw_blend
                    )
                    acc_raw = pv.get("accent_rgb") if isinstance(pv, dict) else None
                    acc_rgb = (
                        (int(acc_raw[0]), int(acc_raw[1]), int(acc_raw[2]))
                        if isinstance(acc_raw, (list, tuple)) and len(acc_raw) == 3
                        else (0, 212, 255)
                    )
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
                        source_origin=pic_source_origin,
                        preserved_media_out=preserved_media_parts,
                        media_provenance_out=media_provenance,
                    ):
                        stats["pics_replaced"] += 1
                continue

            if eff_sanitize_donor and pi not in keep_pics_ids:
                p_info = contract_pics_by_idx.get(pi, {})
                p_role = str(p_info.get("role") or "")
                p_bg_kind = str(p_info.get("bg_kind") or "")
                p_area = float(p_box[2] * p_box[3])
                is_donor_cutout = (p_role == "cutout_subject_photo") or bool(p_info.get("is_donor_subject_risk"))
                is_domain_pic_bg = (p_role == "backdrop_photo") and bool(p_info.get("is_domain_scene_bg"))
                is_edge_band_pic = p_bg_kind == "domain_edge_band_bg"
                if not p_info:
                    p_blip = pic_el.find(f".//{{{A_NS}}}blip")
                    p_rid = p_blip.get(f"{{{R_NS}}}embed", "") if p_blip is not None else ""
                    p_media = r_map.get(p_rid, "")
                    if p_media and p_media in zmap and not p_media.lower().endswith(".svg"):
                        p_sem = _analyze_media_semantics(zmap[p_media])
                        px0, py0 = float(p_box[0]), float(p_box[1])
                        pw, ph = float(p_box[2]), float(p_box[3])
                        px1, py1 = px0 + pw, py0 + ph
                        sw_pt, sh_pt = float(slide_size_pt[0]), float(slide_size_pt[1])
                        fallback_edge_band = (
                            pw >= 0.88 * sw_pt
                            and ph >= 0.22 * sh_pt
                            and px0 <= 12.0
                            and px1 >= sw_pt - 12.0
                            and (py1 >= sh_pt + 16.0 or py0 <= -16.0 or py0 >= 0.52 * sh_pt or py1 <= 0.48 * sh_pt)
                            and float(p_sem.get("alpha_frac", 0.0)) < 0.50
                        )
                        fallback_mono_wave = (
                            pw >= 0.88 * sw_pt
                            and px0 <= 12.0
                            and px1 >= sw_pt - 12.0
                            and int(p_sem.get("hue_bins", 0)) <= 1
                            and float(p_sem.get("alpha_frac", 0.0)) >= 0.40
                        )
                        if p_area >= 0.65 * slide_area:
                            is_domain_pic_bg = bool(p_sem.get("is_photographic") and p_sem.get("is_high_edge_variance"))
                        elif fallback_edge_band:
                            is_domain_pic_bg = bool(
                                p_sem.get("is_photographic")
                                and (p_sem.get("is_high_edge_variance") or float(p_sem.get("edge_density", 0.0)) >= 0.10)
                            )
                            is_edge_band_pic = is_domain_pic_bg
                        elif (
                            not fallback_mono_wave
                            and p_sem.get("alpha_frac", 0.0) >= 0.15
                            and p_sem.get("is_photographic")
                            and p_sem.get("core_opacity", 0.0) >= 0.16
                            and min(p_box[2], p_box[3]) >= 28.0
                            and p_area >= 900.0
                        ):
                            is_donor_cutout = True
                if is_donor_cutout:
                    to_remove_els.append(pic_el)
                    stats["pics_hidden"] += 1
                    neutralized_pics.add((s_idx, pi))
                    neutralized_donor_media.append(
                        {"slide": s_idx, "kind": "cutout_subject_photo", "pic_idx": pi, "action": "removed_shape"}
                    )
                elif is_domain_pic_bg and not keep_slide_bg and raw_rep_bg in (None, False):
                    to_remove_els.append(pic_el)
                    stats["pics_hidden"] += 1
                    neutralized_pics.add((s_idx, pi))
                    if is_edge_band_pic or p_area < 0.65 * slide_area:
                        neutralized_donor_media.append(
                            {"slide": s_idx, "kind": "domain_edge_band_bg", "pic_idx": pi, "action": "removed_edge_band_photo"}
                        )
                    else:
                        bg_replaced_on_slide = True
                        neutralized_donor_media.append(
                            {"slide": s_idx, "kind": "domain_scene_bg_pic", "pic_idx": pi, "action": "replaced_with_stage_gradient"}
                        )

        # Slide <p:bg> replacement / domain-scene background neutralization
        if raw_rep_bg not in (None, False):
            old_bg_rids: list[str] = []
            if isinstance(raw_rep_bg, str) and re.fullmatch(r"#?[0-9A-Fa-f]{6}", raw_rep_bg.strip()):
                old_bg_rids = _apply_stage_gradient_bg(sl_root, pal_for_slide, solid_hex=raw_rep_bg.strip())
            elif isinstance(raw_rep_bg, dict):
                raw_grad = raw_rep_bg.get("gradient") or raw_rep_bg.get("colors")
                if isinstance(raw_grad, (list, tuple)) and len(raw_grad) >= 2:
                    old_bg_rids = _apply_stage_gradient_bg(
                        sl_root,
                        pal_for_slide,
                        gradient_pair=(str(raw_grad[0]), str(raw_grad[1])),
                    )
                elif raw_rep_bg.get("color"):
                    old_bg_rids = _apply_stage_gradient_bg(sl_root, pal_for_slide, solid_hex=str(raw_rep_bg["color"]))
            _prune_orphan_rels(sl_root, sl_rels, old_bg_rids)
            bg_replaced_on_slide = bool(old_bg_rids or bg_replaced_on_slide)
        elif eff_sanitize_donor and not keep_slide_bg:
            sl_bg_is_domain, sl_bg_media = _bg_blip_is_domain_scene(sl_root, sp_part, zmap)
            sl_bg_meta = sl_contract.get("slide_bg_media")
            meta_is_domain = isinstance(sl_bg_meta, dict) and sl_bg_meta.get("kind") == "domain_scene_bg"
            if sl_bg_is_domain or meta_is_domain or bg_replaced_on_slide:
                old_bg_rids = _apply_stage_gradient_bg(sl_root, pal_for_slide)
                _prune_orphan_rels(sl_root, sl_rels, old_bg_rids)
                bg_replaced_on_slide = True
                if sl_bg_is_domain or meta_is_domain:
                    neutralized_donor_media.append(
                        {
                            "slide": s_idx,
                            "kind": "domain_scene_bg",
                            "media_part": sl_bg_media or (sl_bg_meta.get("part") if isinstance(sl_bg_meta, dict) else None),
                            "action": "replaced_with_stage_gradient",
                        }
                    )

        hidden_charts = {int(i) for i in sl_spec.get("hide_charts", [])}
        hidden_tables = {int(i) for i in sl_spec.get("hide_tables", [])}
        to_remove_els.extend(chart_frames[i] for i in hidden_charts)
        to_remove_els.extend(table_items[i] for i in hidden_tables)

        sl_scene = str(sl_spec.get("scene") or sl_contract.get("scene") or "").lower()
        is_cover_or_closing = (
            sl_scene in ("cover", "closing")
            or s_idx == 1
            or (s_idx == len(slide_parts) and len(slide_parts) >= 2 and not chart_items)
        )
        if is_cover_or_closing and updated_sids:
            removed_id_set = {id(x) for x in to_remove_els}
            rewritten_clusters: list[list[tuple[str, ET._Element, tuple[float, float, float, float], int]]] = []
            for cluster in sl_contract.get("char_clusters") or []:
                c_sids = [str(x) for x in (cluster.get("slot_ids") or [])]
                if not any(sid in updated_sids for sid in c_sids):
                    continue
                c_items = [
                    (sid, *sp_meta[sid])
                    for sid in c_sids
                    if sid in sp_meta and id(sp_meta[sid][0]) not in removed_id_set
                ]
                if len(c_items) >= 2:
                    rewritten_clusters.append(c_items)
                    if slide_is_dark:
                        _lock_rewritten_char_cluster_polarity(
                            [el for _, el, _, _ in c_items],
                            theme_colors,
                            pal_for_slide.light,
                        )
            if rewritten_clusters:
                ghost_pics = _collect_ghost_blur_cluster_pics(
                    rewritten_clusters,
                    pic_items,
                    pic_world_indices,
                    pic_specs,
                    hide_pic_ids,
                    removed_id_set,
                    r_map,
                    zmap,
                    slide_area,
                )
                if ghost_pics:
                    to_remove_els.extend(ghost_pics)
                    stats["pics_hidden"] += len(ghost_pics)
                    stats["ghost_overlays_removed"] = stats.get("ghost_overlays_removed", 0) + len(ghost_pics)

        # Prune orphaned empty badge/pill/speech-bubble/circle backing shapes and orphan mini vector icons
        if hide_slot_ids or hidden_charts or hidden_tables:
            removed_set_now = {id(x) for x in to_remove_els}
            hidden_boxes_all: list[tuple[float, float, float, float]] = [
                sp_meta[sid][1]
                for idx_h, (sid, _) in enumerate(sp_items)
                if (sid in hide_slot_ids or str(idx_h) in hide_slot_ids) and sid in sp_meta
            ]
            hidden_boxes_all.extend(chart_boxes[ci] for ci in hidden_charts if 0 <= ci < len(chart_boxes))
            hidden_boxes_all.extend(table_boxes[ti] for ti in hidden_tables if 0 <= ti < len(table_boxes))

            kept_boxes_all: list[tuple[float, float, float, float]] = [
                sp_meta[sid][1]
                for idx_k, (sid, _) in enumerate(sp_items)
                if sid not in hide_slot_ids and str(idx_k) not in hide_slot_ids and sid in sp_meta
            ]
            kept_boxes_all.extend(chart_boxes[ci] for ci in range(len(chart_boxes)) if ci not in hidden_charts)
            kept_boxes_all.extend(table_boxes[ti] for ti in range(len(table_boxes)) if ti not in hidden_tables)

            def _ov_area(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> float:
                ix = max(0.0, min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0]))
                iy = max(0.0, min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1]))
                return ix * iy

            if hidden_boxes_all:
                for nt_el, nt_box in nontext_sp_items:
                    if id(nt_el) in removed_set_now:
                        continue
                    bx, by, bw, bh = nt_box
                    b_area = bw * bh
                    if b_area < 140.0 or b_area >= 0.16 * slide_area or by <= 52.0:
                        continue
                    backs_hidden = any(
                        ((bx - 8.0 <= hx + hw * 0.5 <= bx + bw + 8.0) and (by - 8.0 <= hy + hh * 0.5 <= by + bh + 8.0))
                        or (_ov_area(nt_box, (hx, hy, hw, hh)) >= 0.45 * max(1.0, min(b_area, hw * hh)))
                        for hx, hy, hw, hh in hidden_boxes_all
                    )
                    if not backs_hidden:
                        continue
                    touches_kept = any(
                        ((bx - 4.0 <= kx + kw * 0.5 <= bx + bw + 4.0) and (by - 4.0 <= ky + kh * 0.5 <= by + bh + 4.0))
                        or (_ov_area(nt_box, (kx, ky, kw, kh)) >= 0.12 * max(1.0, min(b_area, kw * kh)))
                        for kx, ky, kw, kh in kept_boxes_all
                    )
                    if not touches_kept:
                        to_remove_els.append(nt_el)
                        removed_set_now.add(id(nt_el))

                for ch_top in list(sp_tree):
                    if not ch_top.tag.endswith("}grpSp") or id(ch_top) in removed_set_now:
                        continue
                    if any("".join(t.text or "" for t in ch_top.findall(f".//{{{A_NS}}}t")).strip() for _ in (0,)):
                        continue
                    gxf = ch_top.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
                    goff = gxf.find(f"{{{A_NS}}}off") if gxf is not None else None
                    gext = gxf.find(f"{{{A_NS}}}ext") if gxf is not None else None
                    if goff is None or gext is None:
                        continue
                    gbx = (
                        float(goff.get("x", "0") or 0) / EMU_PER_PT,
                        float(goff.get("y", "0") or 0) / EMU_PER_PT,
                        float(gext.get("cx", "0") or 0) / EMU_PER_PT,
                        float(gext.get("cy", "0") or 0) / EMU_PER_PT,
                    )
                    gx, gy, gw, gh = gbx
                    if not (80.0 <= gw * gh <= 3800.0 and max(gw, gh) <= 68.0 and gy > 60.0):
                        continue
                    gcx, gcy = gx + gw * 0.5, gy + gh * 0.5
                    paired_hid = any(
                        (-10.0 <= hx - (gx + gw) <= 44.0 and hy - 14.0 <= gcy <= hy + hh + 24.0)
                        for hx, hy, hw, hh in hidden_boxes_all
                    )
                    paired_kept = any(
                        (-14.0 <= kx - (gx + gw) <= 56.0 and ky - 18.0 <= gcy <= ky + kh + 28.0)
                        or (_ov_area(gbx, (kx, ky, kw, kh)) > 10.0)
                        for kx, ky, kw, kh in kept_boxes_all
                    )
                    if paired_hid and not paired_kept:
                        to_remove_els.append(ch_top)
                        removed_set_now.add(id(ch_top))

        # Release only relationships owned exclusively by deleted shapes. The
        # package reachability pass then prunes their charts, XLSX and images.
        _remove_elements_and_prune(sl_root, sl_rels, to_remove_els)

        if bg_replaced_on_slide:
            for _, sp_el in sp_items:
                if sp_el.getparent() is not None and not _shape_has_opaque_fill(sp_el):
                    enforce_text_contrast(sp_el, pal_for_slide.stage_bg, pal_for_slide, min_ratio=4.5)

        # 3. Native tables
        tbl_specs = {int(k): v for k, v in sl_spec.get("tables", {}).items()}
        for ti, tbl_el in enumerate(table_items):
            if ti not in hidden_tables and ti in tbl_specs and update_table_in_place(tbl_el, tbl_specs[ti], font_profile):
                stats["tables_updated"] += 1

        # 4. Native Excel charts (+ 3D holographic pedestal & peak callout badge)
        ch_specs = {int(k): v for k, v in sl_spec.get("charts", {}).items()}
        for ci, (c_part, x_part) in enumerate(chart_items):
            if ci in hidden_charts or ci not in ch_specs:
                continue
            c_spec_i = dict(ch_specs[ci]) if isinstance(ch_specs[ci], dict) else ch_specs[ci]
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
            has_ext_chart_title = False
            overlaps_internal_chart_title = False
            inc_internal_title = True
            if isinstance(c_spec_i, dict) and ci < len(chart_boxes):
                cx_pt_chk, cy_pt_chk, cw_pt_chk, ch_pt_chk = chart_boxes[ci]
                for chk_sid, (_, chk_box, _) in sp_meta.items():
                    if chk_sid in hide_slot_ids:
                        continue
                    sx0, sy0, sw0, sh0 = chk_box
                    h_ov = max(0.0, min(cx_pt_chk + cw_pt_chk, sx0 + sw0) - max(cx_pt_chk, sx0))
                    if h_ov >= 0.30 * min(cw_pt_chk, sw0):
                        if (cy_pt_chk - 38.0) <= (sy0 + sh0) <= (cy_pt_chk + 30.0):
                            has_ext_chart_title = True
                        if (sy0 + sh0) > (cy_pt_chk + 10.0) and sy0 < (cy_pt_chk + 34.0):
                            overlaps_internal_chart_title = True
                if "include_internal_title" in c_spec_i:
                    inc_internal_title = bool(c_spec_i.get("include_internal_title"))
                elif overlaps_internal_chart_title or (
                    has_ext_chart_title
                    and not str(c_spec_i.get("title") or "").strip()
                    and not str(c_spec_i.get("unit") or "").strip()
                ):
                    inc_internal_title = False
                    c_spec_i["include_internal_title"] = False
            donor_chart_bytes = zmap.get(c_part, b"")
            c_box_cur = chart_boxes[ci] if ci < len(chart_boxes) else None
            if update_chart_in_place(
                zmap,
                c_part,
                x_part,
                c_spec_i,
                font_profile,
                is_dark_stage=slide_is_dark,
                palette_name=resolved_style_hint,
                ct_defaults=ct_defaults,
                chart_box_pt=c_box_cur,
            ):
                stats["charts_updated"] += 1
                if isinstance(c_spec_i, dict) and ci < len(chart_boxes):
                    cx_pt, cy_pt, cw_pt, ch_pt = chart_boxes[ci]
                    cx_in, cy_in, cw_in, ch_in = cx_pt / 72.0, cy_pt / 72.0, cw_pt / 72.0, ch_pt / 72.0
                    eff_ct = _resolve_upgrade_chart_type(
                        c_spec_i.get("chart_type"),
                        donor_chart_bytes or zmap.get(c_part, b""),
                        is_dark_stage=slide_is_dark,
                    )
                    _, donor_cats_c, donor_ser_c = (
                        _extract_donor_chart_payload(donor_chart_bytes) if donor_chart_bytes else ("", [], [])
                    )
                    cats_for_ov = list(c_spec_i.get("categories") or donor_cats_c)
                    raw_ser_c = c_spec_i.get("series") if "series" in c_spec_i else donor_ser_c
                    ser_for_pc = (
                        [{"name": str(k), "values": list(v)} for k, v in raw_ser_c.items()]
                        if isinstance(raw_ser_c, dict)
                        else (raw_ser_c or [])
                    )
                    raw_sta = c_spec_i.get("show_trend_arrow", False)
                    trend_info = analyze_chart_trend(
                        eff_ct,
                        cats_for_ov,
                        ser_for_pc,
                        unit=str(c_spec_i.get("unit") or ""),
                        show_trend_arrow=raw_sta if raw_sta is not None else False,
                        is_dark=slide_is_dark,
                    )
                    show_ped = bool(
                        eff_ct in VIEW3D_CHART_TYPES
                        and slide_is_dark
                        and bool(c_spec_i.get("show_pedestal", True))
                        and cw_in >= 1.5
                        and ch_in >= 1.0
                    )
                    eff_trend_info = trend_info if (cw_in >= 2.8 and ch_in >= 1.65) else None
                    if (show_ped or eff_trend_info or eff_ct == "doughnut_kpi") and cw_in >= 1.5 and ch_in >= 1.0:
                        max_sp_id = mount_chart_visual_overlays(
                            sp_tree,
                            sl_rels,
                            zmap,
                            max_sp_id + 1,
                            pal_for_slide,
                            callout_font,
                            chart_type=eff_ct,
                            chart_frame_el=chart_frames[ci],
                            gf_box_in=(cx_in, cy_in, cw_in, ch_in),
                            container_box_in=(cx_in, cy_in, cw_in, ch_in),
                            show_pedestal=show_ped,
                            trend_info=eff_trend_info,
                            name_prefix=f"openppt_chart_{ci}",
                            pedestal_name=f"openppt_chart_pedestal_{ci}",
                            chart_spec=c_spec_i,
                            has_internal_title=inc_internal_title,
                        ) - 1
                        if show_ped or eff_trend_info:
                            ct_defaults.setdefault("png", "image/png")

                    raw_pc_flag = c_spec_i.get("peak_callout")
                    callout_txt = resolve_peak_callout(
                        raw_pc_flag,
                        cats_for_ov,
                        ser_for_pc,
                        str(c_spec_i.get("unit") or ""),
                    )
                    if callout_txt and cw_in >= 1.6 and ch_in >= 1.0:
                        slide_w_in = slide_size_pt[0] / 72.0
                        slide_h_in = slide_size_pt[1] / 72.0
                        res_f, _ = substitute_cjk_or_latin_font(callout_font)
                        m_txt = measure_text(callout_txt, res_f, 9.0, 3.4, 0.28, bold=True, margin_in=0.0, leading=1.12)
                        max_badge_w = max(0.75, min(2.6, cw_in * 0.44 if inc_internal_title else cw_in * 0.56, cw_in - 0.24, slide_w_in - 0.36))
                        badge_w = round(max(min(1.05, max_badge_w), min(max_badge_w, m_txt["max_width_pt"] / 72.0 + 0.26)), 3)
                        badge_h = 0.25
                        badge_x = round(
                            max(0.18, min(cx_in + cw_in - badge_w - 0.12, slide_w_in - badge_w - 0.18)),
                            4,
                        )
                        badge_y_raw = (cy_in - 0.18) if (inc_internal_title and cw_in < 4.6 and cy_in >= 0.42) else (cy_in + 0.04)
                        badge_y = round(max(0.20, min(badge_y_raw, slide_h_in - badge_h - 0.18)), 4)
                        badge_fg = harmonious_text_color_on(pal_for_slide.card_bg, pal_for_slide, min_ratio=4.5)
                        max_sp_id += 1
                        badge_sp = make_shape_sp(
                            max_sp_id,
                            f"openppt_chart_peak_callout_{ci}",
                            badge_x,
                            badge_y,
                            badge_w,
                            badge_h,
                            prst="roundRect",
                            corner_radius_in=0.125,
                            solid_hex=pal_for_slide.card_bg,
                            solid_alpha=0.95 if slide_is_dark else 0.98,
                            border_hex=pal_for_slide.highlight if slide_is_dark else pal_for_slide.primary,
                            border_pt=1.0,
                            border_alpha=0.90,
                            glow_hex=pal_for_slide.highlight if slide_is_dark else None,
                            glow_rad_pt=5.0,
                            glow_alpha=0.30,
                        )
                        attach_text_body(
                            badge_sp,
                            [callout_txt],
                            font_family=callout_font,
                            font_pt=8.5,
                            min_font_pt=6.5,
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

        # 5. Template-distilled OOXML Craft Motifs (<p:grpSp>)
        if cm_entries:
            cur_cm_id = _next_sp_tree_shape_id(sp_tree)
            for cm_item in cm_entries:
                added_n, cur_cm_id = _inject_craft_motif_entry(
                    sp_tree,
                    cm_item,
                    pal_for_slide,
                    callout_font,
                    cur_cm_id,
                )
                if added_n > 0:
                    stats["craft_motifs_inserted"] += 1

        zmap[sp_part] = ET.tostring(sl_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        zmap[rels_p] = ET.tostring(sl_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")

    # Neutralize layout-level domain scene backgrounds only when no keeping slide depends on that layout
    if eff_sanitize_donor:
        fallback_pal = get_palette(
            str(resolved_style_hint or ("neon_blue" if eff_visual_mode == "flagship_3d" else "nsfc_navy")),
            mode=eff_visual_mode,
        )
        for lay_part in active_layouts:
            if slides_keeping_layout_bg.get(lay_part):
                continue
            lay_root = ET.fromstring(zmap[lay_part])
            is_dom_lay, lay_bg_media = _bg_blip_is_domain_scene(lay_root, lay_part, zmap)
            if is_dom_lay:
                lay_rels_p = _rels_path(lay_part)
                lay_rels = ET.fromstring(zmap[lay_rels_p]) if lay_rels_p in zmap else None
                lay_pal = layout_pal_map.get(lay_part) or fallback_pal
                old_lay_rids = _apply_stage_gradient_bg(lay_root, lay_pal)
                _prune_orphan_rels(lay_root, lay_rels, old_lay_rids)
                zmap[lay_part] = ET.tostring(lay_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                if lay_rels is not None:
                    zmap[lay_rels_p] = ET.tostring(lay_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")
                neutralized_donor_media.append(
                    {
                        "slide": 0,
                        "part": lay_part,
                        "kind": "domain_scene_bg_layout",
                        "media_part": lay_bg_media,
                        "action": "replaced_with_stage_gradient",
                    }
                )

    wb_health = _ensure_chart_workbooks_healthy(zmap, ct_defaults=ct_defaults)
    stats["broken_chart_workbooks_healed"] = int(wb_health.get("healed", 0))
    stats["chart_workbooks_rebuilt"] = int(wb_health.get("rebuilt", 0))
    stats["chart_editability_degraded"] = list(wb_health.get("degraded") or [])

    # Refresh Default Content_Types cleanly BEFORE Override elements per ECMA-376
    existing_exts = {(el.get("Extension") or "").lower() for el in ct_root if el.tag.split("}")[-1] == "Default"}
    for ext_k, ct_v in sorted(ct_defaults.items()):
        if ext_k and ext_k not in existing_exts:
            d_el = ET.Element(f"{{{CT_NS}}}Default", Extension=ext_k, ContentType=ct_v)
            ct_root.insert(0, d_el)
    zmap["[Content_Types].xml"] = ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    stage_trace_raw = spec.get("stage_trace_dir")
    if stage_trace_raw:
        st_dir = Path(str(stage_trace_raw))
        st_dir.mkdir(parents=True, exist_ok=True)
        st_pre = st_dir / "03_rewritten_before_cleanup.pptx"
        with zipfile.ZipFile(str(st_pre), "w", compression=zipfile.ZIP_DEFLATED) as zst:
            for k_st, v_st in zmap.items():
                ctype_st = zipfile.ZIP_STORED if k_st.lower().endswith(_ZIP_STORED_EXTS) else zipfile.ZIP_DEFLATED
                zst.writestr(k_st, v_st, compress_type=ctype_st)
        stats["stage3_snapshot_pptx"] = str(st_pre.resolve())

    san_kwargs: dict[str, Any] = {
        "title": str(spec.get("title") or "OpenPPT Presentation"),
        "keep_branding": keep_branding,
    }
    strip_all_embedded = False
    try:
        san_params = inspect.signature(sanitize_pptx_zmap).parameters
        if "preserve_media" in san_params:
            san_kwargs["preserve_media"] = preserved_media_parts
        if "media_provenance" in san_params:
            san_kwargs["media_provenance"] = media_provenance
        if "strip_embedded_fonts" in san_params:
            if bool(spec.get("keep_embedded_fonts", False)):
                eff_strip_fonts: Any = False
            else:
                eff_strip_fonts = spec.get("strip_embedded_fonts", "unused")
            san_kwargs["strip_embedded_fonts"] = eff_strip_fonts
            strip_all_embedded = (
                eff_strip_fonts is True
                or str(eff_strip_fonts).strip().lower() in ("all", "true", "1", "force")
            )
    except (TypeError, ValueError):
        pass

    keep_all_embedded = bool(spec.get("keep_embedded_fonts", False))
    if strip_all_embedded:
        eff_embedded_fonts: set[str] = set()
    elif keep_all_embedded:
        eff_embedded_fonts = set(embedded_fonts)
    else:
        eff_embedded_fonts = {
            f for f in embedded_fonts if f.strip().lower() not in _GENERIC_BODY_EMBEDDED_FONTS_LOW
        }
    stats["font_parts_normalized"] = normalize_package_fonts(zmap, font_profile, embedded_fonts=eff_embedded_fonts)
    stats["privacy_sanitize"] = sanitize_pptx_zmap(zmap, **san_kwargs)

    dest_p.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(str(dest_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            ctype = zipfile.ZIP_STORED if k.lower().endswith(_ZIP_STORED_EXTS) else zipfile.ZIP_DEFLATED
            zout.writestr(k, v, compress_type=ctype)

    from ..critic.auditor import audit_and_repair_package, resolve_deck_audit_palette
    from ..ooxml.package import Package

    critic_report: dict[str, Any] = {}
    try:
        pkg_pre = Package(dest_p.read_bytes())
        pal_hint = str(resolved_style_hint).strip() if (resolved_style_hint and str(resolved_style_hint).strip().lower() != "auto") else None
        critic_pal = resolve_deck_audit_palette(pkg_pre, pal_hint, mode_hint=eff_visual_mode)
        do_auto_repair = bool(spec.get("auto_repair_contrast", True))
        do_auto_repair_overflow = bool(spec.get("auto_repair_overflow", False))
        pkg_post, critic_report = audit_and_repair_package(
            pkg_pre,
            critic_pal,
            auto_repair=do_auto_repair,
            auto_repair_overflow=do_auto_repair_overflow,
            rendered_png_dir=spec.get("rendered_png_dir"),
            extra_forbidden=merged_extra_forbidden,
            chart_editability_degraded=stats.get("chart_editability_degraded"),
        )
        rep_counts = critic_report.get("repairs") or {}
        if do_auto_repair and sum(int(v or 0) for v in rep_counts.values()) > 0:
            dest_p.write_bytes(pkg_post.source_bytes)
    except Exception as exc:
        critic_report = {"critic_error": str(exc)}

    audit = audit_faithful_pptx(dest_p, extra_forbidden=merged_extra_forbidden)
    for k_cr in (
        "contrast_issues",
        "overflow_issues",
        "overlap_issues",
        "palette_consistency_issues",
        "needs_review_issues",
        "density_warnings",
        "repairs",
        "verification_status",
    ):
        if k_cr in critic_report:
            audit[k_cr] = critic_report[k_cr]
    combined_guidance: list[dict[str, Any]] = []
    if isinstance(spec_validation, dict):
        combined_guidance.extend(list(spec_validation.get("agent_guidance") or []))
    combined_guidance.extend(list(critic_report.get("agent_guidance") or []))
    audit["agent_guidance"] = combined_guidance
    c_for_visual = c_for_autofix
    spec_for_visual = copy.deepcopy(spec)
    if spec_for_visual_updates:
        sv_slides = spec_for_visual.get("slides")
        for (us_no, up_idx), up_pv in spec_for_visual_updates.items():
            if isinstance(sv_slides, dict):
                sl_entry = sv_slides.get(str(us_no)) or sv_slides.get(us_no)
            elif isinstance(sv_slides, list):
                sl_entry = next((it for it in sv_slides if isinstance(it, dict) and int(it.get("slide", -1)) == us_no), None)
            else:
                sl_entry = None
            if isinstance(sl_entry, dict) and isinstance(sl_entry.get("pics"), dict):
                p_dict = sl_entry["pics"]
                if str(up_idx) in p_dict:
                    p_dict[str(up_idx)] = up_pv
                else:
                    p_dict[up_idx] = up_pv
    visual_audit = audit_visual_submission(
        spec_for_visual,
        c_for_visual,
        mode=eff_visual_mode,
        neutralized_pics=neutralized_pics,
    )
    audit["visual_audit"] = visual_audit
    audit["visual_issues"] = int(visual_audit.get("visual_issues", 0))
    audit["chart_issues"] = chart_data_errors
    audit["chart_editability_degraded"] = list(stats.get("chart_editability_degraded") or [])
    audit["neutralized_donor_media"] = neutralized_donor_media

    unresolved_spec_errors: list[dict[str, Any]] = []
    hard_spec_types = {
        "partial_char_cluster",
        "char_cluster_stutter",
        "visual_card_overlaps_active_text_or_decor",
        "invalid_override",
        "missing_data",
        "single_char_violation",
        "invalid_visual_component",
        "invalid_craft_motif",
        "deprecated_synthetic_diagram",
        "motif_overlaps_template_slot",
        "forbidden_donor_leak",
        "middle_dot",
        "low_contrast_col",
    }
    strict_spec = bool(spec.get("strict_validation") or spec.get("strict_spec") or not use_autofix)
    if isinstance(spec_validation, dict):
        for err in spec_validation.get("errors") or []:
            if not isinstance(err, dict):
                continue
            etype = str(err.get("type") or "")
            eslide = int(err.get("slide") or 0)
            epic = err.get("pic_idx")
            if etype == "unreplaced_donor_residue" and epic is not None and (eslide, int(epic)) in neutralized_pics:
                continue
            if etype == "omitted_content_photo":
                if bool(spec.get("allow_visual_warnings", False)) or (epic is not None and (eslide, int(epic)) in neutralized_pics):
                    continue
                if not strict_spec:
                    continue
            if etype in hard_spec_types or strict_spec:
                unresolved_spec_errors.append(err)

    polarity_outlier_cnt = sum(
        1
        for it in (audit.get("palette_consistency_issues") or [])
        if isinstance(it, dict) and it.get("kind") == "white_page_or_polarity_outlier"
    )
    audit["spec_validation_errors"] = unresolved_spec_errors
    audit["hard_issues"] = (
        int(audit.get("hard_issues", 0))
        + len(chart_data_errors)
        + len(unresolved_spec_errors)
        + polarity_outlier_cnt
    )
    if not bool(spec.get("allow_visual_warnings", False)):
        audit["hard_issues"] = (
            int(audit.get("hard_issues", 0))
            + audit["visual_issues"]
            + len(audit.get("contrast_issues") or [])
        )
    if bool(spec.get("strict_visual_audit", False)):
        audit["hard_issues"] = (
            int(audit.get("hard_issues", 0))
            + len(audit.get("overflow_issues") or [])
        )
    return {
        "out_pptx": str(dest_p),
        "slides": len(slide_parts),
        **stats,
        **({"spec_validation": spec_validation} if spec_validation is not None else {}),
        "neutralized_donor_media": neutralized_donor_media,
        "visual_audit": visual_audit,
        "verification_status": audit.get("verification_status", "unverified_visual"),
        "agent_guidance": audit.get("agent_guidance", []),
        "audit": audit,
    }


def audit_faithful_pptx(
    pptx_path: str | Path,
    *,
    extra_forbidden: Optional[list[str]] = None,
) -> dict[str, Any]:
    """Audit rewritten PPTX for template leaks, middle dots, timing/audio debris, and OOXML health."""
    p = Path(pptx_path)
    patterns = list(FORBIDDEN_PATTERNS) + [str(x) for x in (extra_forbidden or []) if str(x).strip()]
    leaks: list[dict[str, Any]] = []
    middle_dots = 0
    timing_nodes = 0
    audio_parts = 0
    empty_ext_lsts = 0
    unmapped_rids = 0

    with zipfile.ZipFile(str(p), "r") as z:
        zmap = {n: z.read(n) for n in z.namelist() if not n.endswith("/")}

    embedded_fonts = _extract_embedded_fonts(zmap)
    allowed_fonts = VERIFIED_WIN_FONTS | THEME_OR_SYMBOL_FONTS | embedded_fonts
    unverified_fonts: set[str] = set()

    audio_parts = sum(1 for k in zmap if k.lower().endswith((".mp3", ".wav", ".m4a", ".mp4")))
    slide_parts, _ = _slide_paths_and_size(zmap)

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
        full_s = "\n".join(texts)
        middle_dots += full_s.count("\u00b7") + full_s.count("\u30fb")
        for pat in patterns:
            if pat.lower() in full_s.lower():
                leaks.append({"slide": s_idx, "pattern": pat})

    active_layouts, active_masters, layout_to_slides, _ = _collect_active_layout_and_master_parts(zmap, slide_parts)
    for aux_part in active_layouts + active_masters:
        aux_root = ET.fromstring(zmap[aux_part])
        aux_texts = [
            "".join(t.text or "" for t in sp.findall(f".//{{{A_NS}}}t"))
            for sp in aux_root.findall(f".//{{{P_NS}}}sp")
            if sp.find(f".//{{{P_NS}}}ph") is None
        ]
        aux_s = "\n".join(aux_texts)
        middle_dots += aux_s.count("\u00b7") + aux_s.count("\u30fb")
        ref_slide_no = layout_to_slides[aux_part][0] if aux_part in layout_to_slides else 0
        for pat in patterns:
            if pat.lower() in aux_s.lower():
                leaks.append({"slide": ref_slide_no, "part": aux_part, "pattern": pat})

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
        "privacy": priv,
        "privacy_issues": privacy_issues,
        "hard_issues": len(leaks) + middle_dots + timing_nodes + audio_parts + unmapped_rids + len(sorted_unverified) + privacy_issues,
    }

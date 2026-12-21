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
from typing import Any, Optional, Sequence
import zipfile

from lxml import etree as ET
import numpy as np
import openpyxl
from PIL import Image, ImageFilter

from ..engines.charts_tables import (
    VIEW3D_CHART_TYPES,
    analyze_chart_trend,
    build_consulting_tonal_series_ramp,
    build_standalone_chart_parts,
    mount_chart_visual_overlays,
)
from ..ir import CHART_TYPE_ALIASES, CHART_TYPES_ALL, ChartSpec, resolve_peak_callout, validate_chart_data
from ..ooxml.package import A_NS, C_NS, CT_NS, P_NS, R_NS, REL_NS
from ..ooxml.connectors import heal_package_connectors, snapshot_shape_ids
from ..ooxml.pp_blockers import heal_powerpoint_blockers, num_ref_to_str_ref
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
from ..privacy import sanitizer as _sanitizer_mod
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
from ..critic.forbidden_words import forbidden_template_words
from ..privacy.vendor_lexicon import FICTIONAL_VALUE_RE, VENDOR_ANYWHERE_RE, find_vendor_hits, is_signature_line
from ..visuals.domain_artists import render_hud_edge_flare_rgba
from ..visuals.visual_compositor import composite_replacement_image
from ..visuals.visual_constraints import verify_visual_assets
from .char_clusters import (
    detect_char_clusters,
    expand_and_merge_cluster_in_slide_xml,
    is_ordinal_enumeration_sequence,
    resolve_cluster_rewrite_plan,
    strip_slot_template_prefix,
)
from .chapter_numbering import (
    STRUCTURAL_SCENES,
    TITLE_PREFIX_POLICIES,
    NumStyle,
    content_title_slot,
    detect_content_badges,
    format_number,
    normalize_title_prefix,
    renumber_label,
    title_prefix_plan,
)
from .toc_entries import clone_entry_shapes, plan_toc_fit, set_plain_text, shift_shapes
from .card_fit import card_entries, plan_card_drop
from . import chart_fit as _chart_fit
from .pic_frames import picture_frame_shapes, world_boxes as pic_world_boxes
from .headline import headline_unplaced_fix, place_headline_strip
from .ghost_text import (
    gradient_fades,
    has_cjk,
    is_section_label,
    join_title_parts,
    mark_fade_ghost_slots,
    title_room_right,
    visible_picture_box,
)
from .slot_contract import _extract_txbody_info
from .nav_tabs import move_active_nav_tab, nav_short_label
from .emblem import (
    EMBLEM_HIDE,
    EMBLEM_KEEP,
    blob_digest,
    emblem_mode,
    find_logo_marks,
    running_corner_marks,
    running_slide_marks,
    strip_layout_marks,
    world_leaves,
)
from .title_route import route_cover_art_title, route_long_title
from .spec_pages import mismatch_message, spec_page_mismatches
from ..errors import OpenPPTError
from .shrink_warnings import shrink_stat, slide_shrink_records
from .slot_contract import (
    MUST_FILL_MARK,
    _iter_tree_world,
    placeholder_boxes_for_slide,
    is_chapter_number_text,
    renumber_chapter_token,
    _rels_path,
    _resolve_rel,
    _slide_paths_and_size,
    build_spec_template,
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
    # Template-shop / stock-site marks are not listed here: privacy.vendor_lexicon is the single vendor list.
    "广西民族大学",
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

# Template-shop and stock-site watermarks: privacy.vendor_lexicon is the single source (kept under the old name).
MASTER_WATERMARK_RE = VENDOR_ANYWHERE_RE


def _has_vendor_mark(text: str) -> bool:
    """Master/layout decoration text that only exists to brand the template (watermarks, vendor names, ads)."""
    if not text:
        return False
    if find_vendor_hits(text):
        return True
    return any(is_signature_line(ln) for ln in re.split(r"[\r\n\v]+", text) if ln.strip())


# Vendor scrub of a FILLED deck from privacy.sanitizer: shape names / alt text, theme / layout / section names and vendor
# hyperlinks; never visible text (template text is cleaned at assemble time, filler leftovers are reported by the audit).
# Looked up at call time so the rewriter keeps working with a sanitizer that does not provide it.
_VENDOR_SCRUB_NAMES: tuple[str, ...] = ("scrub_vendor_marks_zmap",)


def _run_vendor_scrub(zmap: dict[str, bytes]) -> Any:
    for name in _VENDOR_SCRUB_NAMES:
        fn = getattr(_sanitizer_mod, name, None)
        if callable(fn):
            res = fn(zmap)
            return sorted(res) if isinstance(res, (set, frozenset)) else res
    return None


def _clip(text: str, n: int = 24) -> str:
    t = re.sub(r"\s+", " ", str(text or "")).strip()
    return t if len(t) <= n else t[: n - 1] + "…"


def _leak_fix(where: str, slide: Optional[int], sample: str, token: str, part: str = "") -> str:
    """One Chinese instruction telling the filler exactly how to remove a template leak."""
    pg = f"第{slide}页" if slide else ""
    if where == "text":
        return f"把{pg}「{sample}」改成你的内容，或删掉这段文字（「{token}」是模板自带的文字，不能出现在成品里）"
    if where == "table":
        return f"把{pg}表格里的「{sample}」改成你的内容，或删掉（「{token}」是模板自带的文字）"
    if where == "chart":
        return f"把{pg}图表里的「{sample}」改成你的标题/类别/系列名，或删掉（「{token}」是模板自带的文字）"
    if where == "shape_name":
        return (
            f"{pg}有形状的名称/替代文字是「{sample}」，含模板商标记「{token}」：运行 openppt sanitize 清理成品"
            f"（选择窗格和读屏软件能看到它）"
        )
    if where in ("layout_text", "master_text", "layout_name", "master_name"):
        kind = "版式" if where.startswith("layout") else "母版"
        used = f"（{pg}用的就是它）" if pg else "（没有页面在用）"
        if where.endswith("_name"):
            return (
                f"{kind} {posixpath.basename(part)}{used}的名称/形状名「{sample}」含模板商标记「{token}」："
                f"运行 openppt sanitize 清理成品"
            )
        swap = f"；仍在就用 openppt swap-slide --slide {slide} 换一张页面" if slide else ""
        return (
            f"{kind} {posixpath.basename(part)}{used}上印着模板商标记「{sample}」：不要关掉 scrub_master_watermarks，"
            f"运行 openppt sanitize 清理成品{swap}"
        )
    if where == "theme_name":
        return f"主题名称「{sample}」含模板商标记「{token}」：运行 openppt sanitize 清理成品"
    return f"把{pg}「{sample}」改成你的内容，或删掉"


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
    # The 1 pt floor is in the shape's own (group child) units: a raw 12700 inside a scaled group is a giant box
    # (a 2-char badge grew to 30 pt x 30 pt and its glyph slid out of its circle).
    if ext is not None and dw:
        ext.set("cx", str(max(max(1, int(EMU_PER_PT * sx)), int(round(int(ext.get("cx", "0")) + dw * EMU_PER_PT * sx)))))
    if ext is not None and dh:
        ext.set("cy", str(max(max(1, int(EMU_PER_PT * sy)), int(round(int(ext.get("cy", "0")) + dh * EMU_PER_PT * sy)))))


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


_WIDE_UPPER_LATIN = frozenset("WM")
_ROUND_UPPER_LATIN = frozenset("CDGHNOQUVA")
_STD_UPPER_LATIN = frozenset("BEFKRSTXYZP")
_NARROW_LOWER_LATIN = frozenset("iljtfr")
_WIDE_LOWER_LATIN = frozenset("mw")
_NARROW_ASCII_PUNCT = frozenset(".,:;!|'\"()[]/-\\`")
_WIDE_ASCII_SYMS = frozenset("%&@+=<>~#$^*_")
_HEAVY_DISPLAY_FONT_TOKENS = ("优设", "金刚", "heavy", "black", "ultrabold", "extrabold", "opposans h", "粗黑")
# Brush / handwriting display faces set CJK on a roomy ~1.2 em advance (演示夏行楷 1.20, 演示春风楷 1.14).
_WIDE_SCRIPT_FONT_TOKENS = ("演示", "slide", "行楷", "手书", "春风", "夏行")


def _estimate_line_visual_width_pt(
    text: str,
    font_pt: float,
    *,
    is_bold: bool = False,
    spc_hundredths: float = 0.0,
    font_name: str = "",
) -> float:
    """Estimate single-line DirectWrite rendered width in points across CJK, uppercase/lowercase Latin, digits, and tracking."""
    if not text or font_pt <= 0.0:
        return 0.0
    fn_low = (font_name or "").lower()
    heavy = is_bold or any(tok in fn_low for tok in _HEAVY_DISPLAY_FONT_TOKENS)
    em_sum = 0.0
    vis_chars = 0
    for ch in text:
        if ch in ("\r", "\n"):
            continue
        vis_chars += 1
        cp = ord(ch)
        if ch in (" ", "\u00a0"):
            em_sum += 0.33
        elif ch == "\u3000":
            em_sum += 1.00
        elif ch == "\t":
            em_sum += 1.20
        elif cp >= 0x2E80:
            em_sum += 1.2 if any(tok in fn_low for tok in _WIDE_SCRIPT_FONT_TOKENS) else (1.07 if heavy else 1.03)
        elif "A" <= ch <= "Z":
            if ch in _WIDE_UPPER_LATIN:
                em_sum += 0.98 if heavy else 0.92
            elif ch == "I":
                em_sum += 0.45 if heavy else 0.40
            elif ch in ("J", "L"):
                em_sum += 0.64 if heavy else 0.58
            elif ch in _ROUND_UPPER_LATIN:
                em_sum += 0.82 if heavy else 0.76
            elif ch in _STD_UPPER_LATIN:
                em_sum += 0.76 if heavy else 0.70
            else:
                em_sum += 0.78 if heavy else 0.72
        elif "a" <= ch <= "z":
            if ch in _WIDE_LOWER_LATIN:
                em_sum += 0.86 if heavy else 0.82
            elif ch in _NARROW_LOWER_LATIN:
                em_sum += 0.40 if heavy else 0.36
            else:
                em_sum += 0.60 if heavy else 0.56
        elif "0" <= ch <= "9":
            em_sum += 0.66 if heavy else 0.62
        elif ch in _NARROW_ASCII_PUNCT:
            em_sum += 0.35
        elif ch in _WIDE_ASCII_SYMS:
            em_sum += 0.72
        elif cp < 0x0250:
            em_sum += 0.62 if heavy else 0.58
        else:
            em_sum += 0.88 if heavy else 0.84

    spc_pt = float(spc_hundredths) / 100.0
    if spc_pt >= 0.0:
        track_pt = vis_chars * spc_pt
    else:
        track_pt = max(0, vis_chars - 1) * spc_pt
    return max(0.0, em_sum * font_pt * 1.03 + track_pt)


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
        # Accept the spelled-out keys too ({"text": ..., "color": "#RRGGBB"}); unknown keys used to drop the text.
        if "t" not in spec and "text" in spec:
            spec = {**spec, "t": spec["text"]}
        if "col" not in spec and spec.get("color"):
            spec = {**spec, "col": str(spec["color"])}
        opts = spec
        t_val = spec.get("t", None)
    else:
        t_val = spec
    para_cols: list[Optional[str]] = []
    if isinstance(t_val, list) and any(isinstance(x, dict) for x in t_val):
        # Paragraph lists may carry per-paragraph style dicts ({"t": ..., "col": ...}); never print the dict itself.
        # Each paragraph keeps its own colour; when every paragraph names the same one it is the box colour too
        # (so it survives joining a short list onto one line).
        para_cols = [
            (str(x.get("col") or x.get("color") or "") or None) if isinstance(x, dict) else None for x in t_val
        ]
        if "col" not in opts and para_cols and all(para_cols) and len(set(para_cols)) == 1:
            opts = {**opts, "col": para_cols[0]}
        t_val = [str(x.get("t", x.get("text", "")) or "") if isinstance(x, dict) else x for x in t_val]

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
        if "horzOverflow" not in opts and bodyPr.get("horzOverflow") == "clip":
            bodyPr.attrib.pop("horzOverflow", None)
        if "vertOverflow" not in opts and bodyPr.get("vertOverflow") in ("clip", "ellipsis"):
            bodyPr.attrib.pop("vertOverflow", None)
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
        is_horz_text = (
            bodyPr is None or (bodyPr.get("vert") or "horz") in ("horz", "")
        ) and not (box_pt is not None and box_pt[2] <= 56.0 and box_pt[3] >= 130.0)
        phys_u = 0.0
        if box_pt is not None and box_pt[2] > 16.0 and box_pt[3] > 14.0 and orig_max_pt > 0:
            if not is_horz_text:
                v_cols = max(1, int(max(1.0, box_pt[2] - 6.0) / max(8.0, orig_max_pt * 1.25)))
                v_chars = max(1.0, (box_pt[3] - 8.0) / max(8.0, orig_max_pt * 1.06))
                phys_u = v_cols * v_chars * 0.94
            elif orig_max_pt < 22.0 and box_pt[3] >= orig_max_pt * 2.3:
                h_lines = max(1, int((box_pt[3] - 8.0) / (orig_max_pt * 1.38)))
                h_cols = max(1.0, (box_pt[2] - 16.0) / (orig_max_pt * 1.10))
                phys_u = h_lines * h_cols * 0.85
            else:
                h_lines = max(1, int((box_pt[3] - 4.0) / (orig_max_pt * 1.28))) if box_pt[3] >= orig_max_pt * 2.25 else 1
                h_cols = max(1.0, (box_pt[2] - 14.0) / (orig_max_pt * 1.12))
                phys_u = h_lines * h_cols * 0.90
        eff_base_u = max(orig_u, phys_u)
        if eff_base_u >= 1.8 and new_u > 1.12 * eff_base_u:
            min_scale_floor = 0.44 if orig_max_pt >= 28.0 else 0.76
            auto_scale = max(min_scale_floor, min(1.0, (1.08 * eff_base_u / new_u) ** 0.75))
        if orig_max_pt >= 28.0 and is_horz_text and box_pt is not None and new_u > 8.5:
            # Guard giant display/closing hero boxes (>=28pt) from overflowing across the slide when fed long copy
            cap_scale = (box_pt[2] * 1.45) / max(1.0, new_u * orig_max_pt * 1.10)
            auto_scale = min(auto_scale, max(0.42, cap_scale))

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
            and ((box_pt[3] if is_horz_text else box_pt[2]) <= orig_max_pt * 2.45)
        )
        if (
            not is_single_line_shape
            and box_pt is not None
            and len(target_ps) == 1
            and isinstance(t_val, str)
            and "\n" not in t_val
            and orig_max_pt >= 24.0
            and box_pt[1] <= 120.0
            and 0 < len(t_val.strip()) <= 10
            and bodyPr is not None
        ):
            # A short page title a little too wide for one line breaks a word ('01.示范引|领'): keep it on one line
            # (shrink a touch) instead of leaving an orphan; a title twice the width stays a designed two-liner.
            def _ins0(k: str) -> float:
                v = bodyPr.get(k) or "91440"
                return int(v) / EMU_PER_PT if v.lstrip("-").isdigit() else 7.2

            ea0 = tmpl_rPr.find(f"{{{A_NS}}}ea") if tmpl_rPr is not None else None
            fn0 = str((ea0.get("typeface") if ea0 is not None else "") or opts.get("font_ea") or "")
            avail0 = box_pt[2] - _ins0("lIns") - _ins0("rIns") - 2.0
            need0 = _estimate_line_visual_width_pt(str(t_val), orig_max_pt, font_name=fn0)
            if avail0 > 12.0 and avail0 < need0 <= 1.45 * avail0:
                is_single_line_shape = True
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
            is_vert_flow = (
                (bodyPr is not None and (bodyPr.get("vert") or "horz") != "horz")
                or (box_pt[2] <= 56.0 and box_pt[3] >= 130.0)
            )
            if is_vert_flow:
                t_ins_pt = int(bodyPr.get("tIns", "45720")) / EMU_PER_PT if (bodyPr is not None and (bodyPr.get("tIns") or "45720").lstrip("-").isdigit()) else 3.6
                b_ins_pt = int(bodyPr.get("bIns", "45720")) / EMU_PER_PT if (bodyPr is not None and (bodyPr.get("bIns") or "45720").lstrip("-").isdigit()) else 3.6
                avail_w = max(12.0, box_pt[3] - t_ins_pt - b_ins_pt - 2.0)
                l_ins_pt, r_ins_pt = t_ins_pt, b_ins_pt
            else:
                l_ins_pt = int(bodyPr.get("lIns", "91440")) / EMU_PER_PT if (bodyPr is not None and (bodyPr.get("lIns") or "91440").lstrip("-").isdigit()) else 7.2
                r_ins_pt = int(bodyPr.get("rIns", "91440")) / EMU_PER_PT if (bodyPr is not None and (bodyPr.get("rIns") or "91440").lstrip("-").isdigit()) else 7.2
                avail_w = max(12.0, box_pt[2] - l_ins_pt - r_ins_pt - 2.0)
            spc_hun_est = (
                float(eff_spc_override)
                if isinstance(eff_spc_override, (int, float))
                else (
                    float(int(tmpl_rPr.get("spc", "0")))
                    if (tmpl_rPr is not None and (tmpl_rPr.get("spc") or "0").lstrip("-").isdigit())
                    else 0.0
                )
            )
            is_bold_est = bool(
                opts.get("b")
                or (tmpl_rPr is not None and tmpl_rPr.get("b") in ("1", "true"))
                or orig_max_pt >= 20.0
            )
            est_font_nm = str(opts.get("font_latin") or opts.get("font_ea") or (font_profile or {}).get("display_ea") or "")
            ea_t = tmpl_rPr.find(f"{{{A_NS}}}ea") if tmpl_rPr is not None else None
            if ea_t is not None and ea_t.get("typeface") and not opts.get("font_ea"):
                est_font_nm = f"{ea_t.get('typeface')} {est_font_nm}".strip()  # the template face the run keeps
            need_w = _estimate_line_visual_width_pt(
                str(t_val),
                orig_max_pt,
                is_bold=is_bold_est,
                spc_hundredths=spc_hun_est,
                font_name=est_font_nm if orig_max_pt >= 18.0 else "",
            )
            if need_w > avail_w and not is_vert_flow and bodyPr is not None and "margin_lr" not in opts and (l_ins_pt + r_ins_pt) > 4.0:
                tight_ins = 1.5
                bodyPr.set("lIns", str(int(round(tight_ins * EMU_PER_PT))))
                bodyPr.set("rIns", str(int(round(tight_ins * EMU_PER_PT))))
                avail_w = max(12.0, box_pt[2] - tight_ins * 2.0 - 2.0)
            if need_w > avail_w and not is_vert_flow and is_floating_transparent_box and eff_algn_cur == "ctr" and "dw" not in opts:
                grow_sl = round(min(28.0, need_w - avail_w + 6.0), 1)
                _nudge_shape_box(sp, dx=-grow_sl * 0.5, dw=grow_sl)
                box_pt = (box_pt[0] - grow_sl * 0.5, box_pt[1], box_pt[2] + grow_sl, box_pt[3])
                avail_w += grow_sl
            if need_w > avail_w:
                auto_scale = min(auto_scale, max(0.58, (avail_w * 0.985) / need_w))
            if bodyPr is not None and "wrap" not in opts and box_pt[3] <= orig_max_pt * 2.05:
                # CRITICAL: On PowerPoint txBox="1" or centered/distributed/right paragraphs, wrap="none"
                # collapses layout width to intrinsic glyph width and destroys centering! Keep wrap="square".
                if is_txbox or eff_algn_cur in ("ctr", "r", "dist", "just"):
                    bodyPr.set("wrap", "square")
                elif (need_w * auto_scale) <= avail_w * 1.01:
                    sp_af = bodyPr.find(f"{{{A_NS}}}spAutoFit")
                    if sp_af is not None:
                        bodyPr.remove(sp_af)
                    bodyPr.set("wrap", "none")

    # A chapter number ("02", "PART 02", "叁") in a small box: the deck's display font may draw digits wider than the
    # template's, wrapping "02" into "0" / "2". Drop the side insets, then shrink so it stays on one line.
    num_txt = t_val.strip() if isinstance(t_val, str) else ""
    if (
        num_txt and box_pt is not None and bodyPr is not None and "\n" not in num_txt and len(num_txt) <= 8
        and (bodyPr.get("vert") or "horz") == "horz" and is_chapter_number_text(num_txt)
    ):
        # Display fonts (优设标题黑 etc.) draw "02" ~1.42 em wide in bold italic: budget 0.75 em per Latin glyph.
        em_w = sum(1.0 if ord(ch) >= 0x2E80 else (0.3 if ch == " " else 0.75) for ch in num_txt) * 1.03

        def _ins_pt(key: str) -> float:
            raw = bodyPr.get(key)
            return int(raw) / EMU_PER_PT if (raw or "").lstrip("-").isdigit() else 7.2

        cur_pt = float(eff_sz_override) if eff_sz_override else orig_max_pt * auto_scale
        l_i, r_i = _ins_pt("lIns"), _ins_pt("rIns")
        if em_w * cur_pt > box_pt[2] - l_i - r_i - 1.0 and "margin_lr" not in opts:
            bodyPr.set("lIns", "0")
            bodyPr.set("rIns", "0")
            l_i = r_i = 0.0
        avail_num = box_pt[2] - l_i - r_i - 1.0
        if em_w * cur_pt > avail_num > 4.0:
            fit_pt = math.floor(avail_num / em_w * 2.0) / 2.0
            if eff_sz_override:
                eff_sz_override = max(fit_pt, float(eff_sz_override) * 0.6)
            else:
                auto_scale = min(auto_scale, max(0.6, fit_pt / max(1.0, orig_max_pt)))

    if (
        bodyPr is not None
        and "anchor" not in opts
        and (bodyPr.get("vert") or "horz") not in ("horz", "")
        and box_pt is not None
        and box_pt[2] <= 76.0
        and box_pt[3] >= 120.0
    ):
        # Center vertical scroll text horizontally inside narrow vertical TOC / plaque frames (e.g. D166 S02)
        bodyPr.set("anchor", "ctr")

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
            p_kwargs = kwargs
            if i < len(para_cols) and para_cols[i]:
                p_kwargs = {**kwargs, "color_override": para_cols[i]}
            if i < len(target_ps):
                _set_paragraph_text_preserve_style(target_ps[i], str(txt), **p_kwargs)
            else:
                new_p = copy.deepcopy(target_ps[-1])
                txBody.append(new_p)
                target_ps.append(new_p)
                _set_paragraph_text_preserve_style(new_p, str(txt), **p_kwargs)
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
    if not opts.get("algn") and abs(new_u_all - orig_u) > max(0.5, 0.08 * orig_u):
        # same length as the template's text: a designed spread ('年 度 总 结' across a pill) stays as drawn
        _relax_stretched_alignment(txBody, box_pt)
    return True


# Distributed / justified alignment and the plain alignment that keeps the template's intent once the new text no
# longer fills its line: a distributed one-line label stays centred, everything else reads left-aligned.
def _relieve_header_collisions(sl_root: ET._Element) -> int:
    """A short big title (<= 10 characters, >= 24 pt, one line, left-aligned) running into the text that starts to its
    right on the same band: shrink it to end 4 pt before that text, down to 72 % (r6_waste S04: 「推进概况」 in the
    brush face 演示夏行楷 printed over 「四项基础机制…」). Returns the titles changed."""
    from ..critic.gate_round3 import text_body
    from ..critic.gate_round4 import _scaled_lines

    sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if sp_tree is None:
        return 0
    bodies = []
    for kind, el, bx in _collect_visual_layers_world(sp_tree):
        if kind != "sp":
            continue
        tb = text_body(el, bx)
        if tb is not None and tb.opacity >= 0.5:
            bodies.append((tb, _scaled_lines(tb)))
    changed = 0
    for tb, lines in bodies:
        txt = re.sub(r"\s+", "", tb.text)
        if len(lines) != 1 or not 0 < len(txt) <= 10:
            continue
        (lx, ly, lw, lh), pt = lines[0]
        if pt < 24.0 or abs(lx - tb.box[0]) > 12.0:
            continue
        limit = None
        for ob, olines in bodies:
            if ob is tb or re.sub(r"\s+", "", ob.text) == txt:
                continue
            for (ox, oy, ow, oh), opt in olines:
                iy = min(ly + lh, oy + oh) - max(ly, oy)
                if ox > lx + 0.3 * lw and ox < lx + lw and iy >= 0.4 * min(lh, oh) and opt < pt:
                    limit = ox if limit is None else min(limit, ox)
        if limit is None:
            continue
        ratio = max(0.72, (limit - 4.0 - lx) / max(1.0, lw))
        if ratio >= 0.99:
            continue
        for rpr in tb.el.iter(f"{{{A_NS}}}rPr", f"{{{A_NS}}}endParaRPr"):
            sz = rpr.get("sz")
            if (sz or "").isdigit():
                rpr.set("sz", str(max(100, int(int(sz) * ratio / 50) * 50)))
        changed += 1
    return changed


def _sync_twin_text_layers(sl_root: ET._Element) -> int:
    """Stacked copies of one heading (a shadow / outline layer under the face, 17-净水's titles) printed at different
    sizes after fitting no longer coincide and read as a ghost (r8_kids S07: 「02.实验安全」 at 28 pt over itself at
    22.5 pt). Every copy takes the smallest copy's size. Returns the copies changed."""
    sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if sp_tree is None:
        return 0
    items: list[tuple[ET._Element, tuple[float, float, float, float], str, int]] = []
    for kind, el, bx in _collect_visual_layers_world(sp_tree):
        if kind != "sp" or bx[2] <= 1.0 or bx[3] <= 1.0:
            continue
        txt = re.sub(r"\s+", "", "".join(t.text or "" for t in el.iter(f"{{{A_NS}}}t")))
        sizes = [int(r.get("sz")) for r in el.iter(f"{{{A_NS}}}rPr") if (r.get("sz") or "").isdigit()]
        if txt and sizes:
            items.append((el, bx, txt, max(sizes)))
    changed = 0
    seen: set[int] = set()
    for i, (el, bx, txt, mx) in enumerate(items):
        if i in seen:
            continue
        group = [i]
        for j in range(i + 1, len(items)):
            e2, b2, t2, _m2 = items[j]
            if j in seen or t2 != txt:
                continue
            ix = min(bx[0] + bx[2], b2[0] + b2[2]) - max(bx[0], b2[0])
            iy = min(bx[1] + bx[3], b2[1] + b2[3]) - max(bx[1], b2[1])
            if ix > 0 and iy > 0 and ix * iy >= 0.6 * min(bx[2] * bx[3], b2[2] * b2[3]):
                group.append(j)
        if len(group) < 2:
            continue
        seen.update(group)
        target = min(items[k][3] for k in group)
        for k in group:
            el_k, _b, _t, mx_k = items[k]
            if mx_k <= target:
                continue
            ratio = target / float(mx_k)
            for rpr in el_k.iter(f"{{{A_NS}}}rPr", f"{{{A_NS}}}endParaRPr"):
                sz = rpr.get("sz")
                if (sz or "").isdigit():
                    rpr.set("sz", str(max(100, int(round(int(sz) * ratio / 50.0)) * 50)))
            changed += 1
    return changed


def _sister_wordmark(
    pic: ET._Element, blob: Optional[bytes], aspects: list[float], slide_size_pt: tuple[float, float]
) -> bool:
    """A recoloured copy of the deck's running wordmark (white 'Q青山水务' on 17-净水's dark-green panel, r6_waste S09):
    a small top-corner picture, a crisp one-ink cut-out, the same image proportions (within 10 %)."""
    if not blob or not aspects:
        return False
    xf = pic.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
    off = xf.find(f"{{{A_NS}}}off") if xf is not None else None
    ext = xf.find(f"{{{A_NS}}}ext") if xf is not None else None
    if off is None or ext is None:
        return False
    sw, sh = max(1.0, slide_size_pt[0]), max(1.0, slide_size_pt[1])
    x, y = int(off.get("x", "0")) / EMU_PER_PT, int(off.get("y", "0")) / EMU_PER_PT
    w, h = int(ext.get("cx", "0")) / EMU_PER_PT, int(ext.get("cy", "0")) / EMU_PER_PT
    if w <= 0 or h <= 0 or y + h > 0.25 * sh or w * h > 0.04 * sw * sh or (0.3 * sw < x + w / 2 < 0.7 * sw):
        return False
    try:
        from PIL import Image as _PILImage

        from .emblem import wordmark_like

        with _PILImage.open(io.BytesIO(blob)) as im:
            asp = im.width / float(max(1, im.height))
        return any(abs(asp - a) <= 0.1 * a for a in aspects) and wordmark_like(blob)
    except Exception:  # noqa: BLE001
        return False


_STRETCH_ALGNS = {"dist": "ctr", "thaiDist": "ctr", "just": "l", "justLow": "l"}


def _relax_stretched_alignment(tx_body: ET._Element, box_pt: Optional[tuple[float, float, float, float]]) -> int:
    """'dist' / 'just' paragraphs that do not exactly fill one line are switched to 'ctr' / 'l'.

    Written text shorter or longer than the template's pulls the characters apart: a distributed short label
    ('年 度 总 结'), or a justified line broken early by a long number token ('年 费 订 阅 ：' then '0.98/2.98万').
    A paragraph whose estimated width fills 90-102 % of the line keeps its alignment. Returns the paragraphs changed."""
    if box_pt is None or box_pt[2] <= 4.0:
        return 0
    body_pr = tx_body.find(f"{{{A_NS}}}bodyPr")
    if body_pr is not None and (body_pr.get("vert") or "horz") not in ("horz", ""):
        return 0

    def _ins(key: str) -> float:
        raw = body_pr.get(key) if body_pr is not None else None
        return int(raw) / EMU_PER_PT if (raw or "").lstrip("-").isdigit() else 7.2

    avail = box_pt[2] - _ins("lIns") - _ins("rIns")
    if avail <= 4.0:
        return 0
    changed = 0
    for p_el in tx_body.findall(f"{{{A_NS}}}p"):
        ppr = p_el.find(f"{{{A_NS}}}pPr")
        algn = ppr.get("algn") if ppr is not None else None
        if algn not in _STRETCH_ALGNS:
            continue
        txt = "".join(t.text or "" for t in p_el.iter(f"{{{A_NS}}}t"))
        if not txt.strip():
            continue
        rpr = next((r for r in p_el.iter(f"{{{A_NS}}}rPr") if (r.get("sz") or "").isdigit()), None)
        if rpr is None:
            rpr = p_el.find(f"{{{A_NS}}}pPr/{{{A_NS}}}defRPr")
        sz = int(rpr.get("sz")) / 100.0 if rpr is not None and (rpr.get("sz") or "").isdigit() else 18.0
        spc = float(rpr.get("spc")) if rpr is not None and (rpr.get("spc") or "").lstrip("-").isdigit() else 0.0
        bold = rpr is not None and rpr.get("b") in ("1", "true")
        width = _estimate_line_visual_width_pt(txt, sz, is_bold=bold, spc_hundredths=spc)
        if 0.9 * avail <= width <= 1.02 * avail:
            continue
        if algn in ("just", "justLow"):
            # Justify leaves a last / single line alone and spreads CJK lines invisibly: only a wrapped line broken
            # early by an unbreakable Latin / number token ('0.98/2.98/6.98万') shows the gaps.
            # A soft break (<a:br/>) shows them too: PowerPoint justifies the line before it to the full width, so a
            # short line opens wide gaps (r6_safety S08 cards: 「…日 赚 百 元 。<br>核心破绽…」).
            soft_break = p_el.find(f"{{{A_NS}}}br") is not None
            if not soft_break and (width <= 1.02 * avail or not _LONG_TOKEN_RE.search(txt)):
                continue
            new_algn = "l"
        else:
            # A distributed label keeps its symmetric intent (centred) up to two lines; longer text reads left.
            new_algn = "ctr" if width <= 2.05 * avail else "l"
        ppr.set("algn", new_algn)
        changed += 1
    return changed


_LONG_TOKEN_RE = re.compile(r"[0-9A-Za-z.,/%:+\-_]{5,}")


_TABLE_MIN_ROW_PT = 19.0  # one line of ~10.5pt text plus cell margins: below this a hall cannot read the table
_TABLE_MAX_ROWS = 14


def _clear_row_text(tr: ET._Element) -> None:
    for tc in tr.findall(f"{{{A_NS}}}tc"):
        tb = tc.find(f"{{{A_NS}}}txBody")
        if tb is None:
            continue
        ps = tb.findall(f"{{{A_NS}}}p")
        for p_extra in ps[1:]:
            tb.remove(p_extra)
        if ps:
            runs = ps[0].findall(f"{{{A_NS}}}r")
            for r_extra in runs[1:]:
                ps[0].remove(r_extra)
            for t_el in ps[0].iter(f"{{{A_NS}}}t"):
                t_el.text = ""


def grow_table_rows(
    tbl_frame: ET._Element,
    want_rows: int,
    *,
    max_frame_h_pt: Optional[float] = None,
) -> dict[str, Any]:
    """Give `<a:tbl>` `want_rows` rows (header included) by copying its own data rows (style, fills, borders and the
    banding rhythm kept), as many as stay readable (>= `_TABLE_MIN_ROW_PT` per row) inside `max_frame_h_pt` (the frame
    may grow down to it). Returns {"rows_added", "rows_fit", "rows_dropped", "row_h_pt"}."""
    tbl = tbl_frame.find(f".//{{{A_NS}}}tbl")
    out: dict[str, Any] = {"rows_added": 0, "rows_fit": 0, "rows_dropped": 0, "row_h_pt": None}
    if tbl is None:
        return out
    rows = tbl.findall(f"{{{A_NS}}}tr")
    n0 = len(rows)
    out["rows_fit"] = n0
    if want_rows <= n0 or n0 < 2:
        out["rows_dropped"] = max(0, want_rows - n0) if n0 < 2 else 0
        return out
    ext = tbl_frame.find(f"{{{P_NS}}}xfrm/{{{A_NS}}}ext")
    frame_h_pt = (int(ext.get("cy", "0") or 0) / EMU_PER_PT) if ext is not None else 0.0
    if frame_h_pt <= 0.0:
        frame_h_pt = sum(max(127000, int(r.get("h", "300000") or 300000)) for r in rows) / EMU_PER_PT
    avail_h = max(frame_h_pt, float(max_frame_h_pt or 0.0))
    n_fit = max(n0, min(_TABLE_MAX_ROWS, int(avail_h // _TABLE_MIN_ROW_PT)))
    n_new = min(want_rows, n_fit)
    # Banding: copy the last two data rows alternately so stripes continue; a 2-row table repeats its data row.
    data_rows = rows[1:]
    for k in range(n0, n_new):
        src = data_rows[-2 + ((k - n0) % 2)] if len(data_rows) >= 2 else data_rows[-1]
        dup = copy.deepcopy(src)
        _clear_row_text(dup)
        for tc in dup.findall(f"{{{A_NS}}}tc"):
            for merge_attr in ("rowSpan", "vMerge"):
                tc.attrib.pop(merge_attr, None)
        tbl.findall(f"{{{A_NS}}}tr")[-1].addnext(dup)
    rows = tbl.findall(f"{{{A_NS}}}tr")
    # Rows share the frame height evenly, header keeps its own share when it was taller.
    new_frame_h = min(avail_h, max(frame_h_pt, n_new * _TABLE_MIN_ROW_PT))
    hdr_h = max(127000, int(rows[0].get("h", "0") or 0))
    row_h_emu = int(round(new_frame_h * EMU_PER_PT / n_new))
    hdr_h = min(hdr_h, int(row_h_emu * 1.35))
    body_h = int(round((new_frame_h * EMU_PER_PT - hdr_h) / max(1, n_new - 1)))
    rows[0].set("h", str(hdr_h))
    for r in rows[1:]:
        r.set("h", str(max(127000, body_h)))
    if ext is not None:
        ext.set("cy", str(int(round(new_frame_h * EMU_PER_PT))))
    out.update({
        "rows_added": n_new - n0,
        "rows_fit": n_new,
        "rows_dropped": max(0, want_rows - n_new),
        "row_h_pt": round(body_h / EMU_PER_PT, 1),
    })
    return out


def update_table_in_place(
    tbl_frame: ET._Element,
    tbl_spec: Any,
    font_profile: dict[str, str],
    *,
    default_min_body_pt: float = 9.0,
    header_bg_hex: Optional[str] = None,
    max_frame_h_pt: Optional[float] = None,
    report: Optional[dict[str, Any]] = None,
) -> bool:
    """Update `<a:tbl>` cells in place while trimming surplus columns, unbinding merged data cells, and preserving total width.

    More outline rows than the template table has: rows are added by copying the table's own data rows, as many as
    stay readable within `max_frame_h_pt`; `report` receives {"rows_added", "rows_dropped", "rows_fit", "body_pt"}.
    """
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

    # More rows than the template table: add rows (copies of its own data rows) while they stay readable; rows that
    # still do not fit are reported, never silently dropped.
    want_rows = (max((ri for (ri, _ci) in cell_map), default=-1) + 1) if cell_map else 0
    if trim_rows is not None and trim_rows >= 1:
        want_rows = min(want_rows, trim_rows) if want_rows else trim_rows
    if want_rows > len(rows):
        grow = grow_table_rows(tbl_frame, want_rows, max_frame_h_pt=max_frame_h_pt)
        rows = tbl.findall(f"{{{A_NS}}}tr")
        if report is not None:
            report.update(grow)
        if grow.get("rows_dropped"):
            cell_map = {k: v for k, v in cell_map.items() if k[0] < len(rows)}
        if trim_rows is not None and trim_rows > len(rows):
            trim_rows = len(rows)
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
        # Type size follows the row height the frame gives each row (single line + margins), not a blanket 8.5pt:
        # a tall frame keeps 11-12pt, only a genuinely cramped one goes down, and never below 9.5pt.
        ext_d = tbl_frame.find(f"{{{P_NS}}}xfrm/{{{A_NS}}}ext")
        frame_h_d = (int(ext_d.get("cy", "0") or 0) / EMU_PER_PT) if ext_d is not None else 0.0
        row_h_d = (frame_h_d / act_row_cnt) if frame_h_d > 0 else 19.3
        fit_pt = max(9.5, min(12.0, (row_h_d - 5.0) / 1.32))
        default_min_body_pt = min(default_min_body_pt, 9.5)
        if default_sz_override is None:
            default_sz_override = round(fit_pt * 2) / 2.0
        if report is not None:
            report["body_pt"] = default_sz_override
        row_cap_emu = max(245000, int(round(row_h_d * EMU_PER_PT)))
        for r_c in rows[:act_row_cnt]:
            if (r_c.get("h") or "").isdigit() and int(r_c.get("h", "0")) > row_cap_emu:
                r_c.set("h", str(row_cap_emu))
            for tc_c in r_c.findall(f"{{{A_NS}}}tc"):
                tc_pr_c = tc_c.find(f"{{{A_NS}}}tcPr")
                if tc_pr_c is None:
                    tc_pr_c = ET.SubElement(tc_c, f"{{{A_NS}}}tcPr")
                tc_pr_c.set("marT", "19050")
                tc_pr_c.set("marB", "19050")
                tc_pr_c.set("marL", "38100")
                tc_pr_c.set("marR", "38100")

    # Unify pre-existing mixed column font sizes across template data rows (e.g. D014 P25 col 1-2 14pt vs col 3 12pt)
    # and keep data-row cells at one uniform font size rather than shrinking individual cells against short dummy text.
    uniform_data_pt: Optional[float] = None
    if default_sz_override is None and len(rows) >= 2:
        data_sz_counts: dict[float, int] = {}
        for r_ds in rows[1:act_row_cnt]:
            for tc_ds in r_ds.findall(f"{{{A_NS}}}tc"):
                for rpr_ds in tc_ds.findall(f".//{{{A_NS}}}rPr") + tc_ds.findall(f".//{{{A_NS}}}defRPr"):
                    sz_s = rpr_ds.get("sz") or ""
                    if sz_s.isdigit() and int(sz_s) > 0:
                        pt_ds = round(int(sz_s) / 100.0, 1)
                        data_sz_counts[pt_ds] = data_sz_counts.get(pt_ds, 0) + 1
                        break
        if data_sz_counts:
            dom_pt = max(data_sz_counts.items(), key=lambda kv: (kv[1], kv[0]))[0]
            base_pt = max(10.0, min(14.0, dom_pt))
            min_scale = 1.0
            for (ri_chk, ci_chk), sp_chk in cell_map.items():
                if ri_chk < 1 or ri_chk >= act_row_cnt:
                    continue
                opts_chk = sp_chk if isinstance(sp_chk, dict) else {"t": sp_chk}
                if opts_chk.get("sz") is not None or opts_chk.get("t") is None:
                    continue
                u_chk = cjk_units(str(opts_chk.get("t")))
                if ci_chk < len(col_widths_pt) and col_widths_pt[ci_chk] > 20.0:
                    # Allow up to 2 lines in wide prose columns before shrinking the table's uniform data font size
                    avail_u = (col_widths_pt[ci_chk] - 10.0) * 1.85 / max(9.5, base_pt * 1.05)
                    if u_chk > avail_u > 0:
                        min_scale = min(min_scale, max(0.75, avail_u / u_chk))
            if len(data_sz_counts) >= 2 or min_scale < 0.999:
                uniform_data_pt = round(max(default_min_body_pt, base_pt * min_scale) * 2.0) / 2.0
                unif_sz = str(int(round(uniform_data_pt * 100)))
                for r_ds in rows[1:act_row_cnt]:
                    for tc_ds in r_ds.findall(f"{{{A_NS}}}tc"):
                        for rpr_ds in tc_ds.findall(f".//{{{A_NS}}}rPr") + tc_ds.findall(f".//{{{A_NS}}}defRPr"):
                            if (rpr_ds.get("sz") or "").isdigit():
                                rpr_ds.set("sz", unif_sz)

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
        eff_sz_ovr = opts.get("sz", default_sz_override if (ri == 0 or uniform_data_pt is None) else uniform_data_pt)
        if eff_sz_ovr is None:
            if ri == 0 and orig_u >= 1.5 and new_u > 1.35 * orig_u and ci < len(col_widths_pt) and new_u * 11.0 > col_widths_pt[ci]:
                cell_scale = min(cell_scale, max(0.80, (1.15 * orig_u / new_u) ** 0.7))
            if ci < len(col_widths_pt) and col_widths_pt[ci] > 20.0 and new_u * 10.5 > col_widths_pt[ci] * 1.45:
                cell_scale = min(cell_scale, max(0.78, (col_widths_pt[ci] * 1.35) / max(1.0, new_u * 10.5)))

        _set_paragraph_text_preserve_style(
            ps[0],
            str(t_val),
            font_profile=font_profile,
            sz_override=eff_sz_ovr,
            bold_override=opts.get("b"),
            color_override=opts.get("col", default_col_override),
            algn_override=opts.get("algn"),
            min_pt_floor=opts.get("min_pt", default_min_body_pt),
            scale_factor=cell_scale,
        )
        for extra in ps[1:]:
            txBody.remove(extra)

        # Strip template diagonal slash borders (<a:lnTlToBr>, <a:lnBlToTr>, <a:tl2br>, <a:bl2tr>) when rewritten cell text is a normal single header
        tc_pr_diag = tc.find(f"{{{A_NS}}}tcPr")
        if tc_pr_diag is not None and not any(sep in str(t_val) for sep in ("/", "\\", "\n")):
            for diag_tag in ("lnTlToBr", "lnBlToTr", "tl2br", "bl2tr"):
                d_el = tc_pr_diag.find(f"{{{A_NS}}}{diag_tag}")
                if d_el is not None:
                    tc_pr_diag.remove(d_el)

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
        if target.tag.endswith("numRef") and not is_numeric:
            # Category labels go into a numeric cache only when every label is a number (2025, 2026); "2025E" or
            # "Q1" in a numCache makes PowerPoint refuse the whole file.
            def _num(v: Any) -> bool:
                try:
                    float(str(v).strip())
                except ValueError:
                    return False
                return bool(str(v).strip())

            if not all(_num(v) for v in values):
                target = num_ref_to_str_ref(target)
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


def _num_or_none(v: Any) -> Optional[float]:
    try:
        return None if v is None or isinstance(v, bool) else float(v)
    except (TypeError, ValueError):
        return None


_LENGTH_CHART_TAGS = ("barChart", "bar3DChart", "areaChart", "area3DChart")


def fix_value_axis_scaling(root: ET._Element, values: Sequence[float]) -> list[str]:
    """Make a template chart's value axis fit the new data. A fixed ``c:max`` below the new peak (clipped bars) or
    more than twice it (a 250 axis for 0..100 data: bars squashed to the floor), and a fixed ``c:min`` above the new
    low, are template leftovers and are dropped. Column / bar / area charts with no negative value then get an
    explicit zero minimum, since PowerPoint's automatic axis lifts it when values sit close together (91.5..97.8
    starts at 88). Line and scatter axes keep their automatic minimum. Returns what changed (for tests / reports)."""
    if not values:
        return []
    lo, hi = min(values), max(values)
    length_chart = any(root.find(f".//{{{C_NS}}}{t}") is not None for t in _LENGTH_CHART_TAGS) and (
        root.find(f".//{{{C_NS}}}scatterChart") is None and root.find(f".//{{{C_NS}}}bubbleChart") is None
    )
    changed: list[str] = []
    for ax in root.iter(f"{{{C_NS}}}valAx"):
        sc = ax.find(f"{{{C_NS}}}scaling")
        if sc is None:
            continue
        mx, mn = sc.find(f"{{{C_NS}}}max"), sc.find(f"{{{C_NS}}}min")
        mx_v = _num_or_none(mx.get("val")) if mx is not None else None
        mn_v = _num_or_none(mn.get("val")) if mn is not None else None
        if mx is not None and mx_v is not None and (mx_v < hi or (hi > 0 and mx_v > 2.0 * hi)):
            sc.remove(mx)
            changed.append(f"max {mx_v:g}")
        if mn is not None and mn_v is not None and (mn_v > lo or (length_chart and lo >= 0 and mn_v > 0)):
            sc.remove(mn)
            changed.append(f"min {mn_v:g}")
            mn = None
        if length_chart and lo >= 0 and sc.find(f"{{{C_NS}}}min") is None:
            new_min = ET.Element(f"{{{C_NS}}}min", val="0")
            ext = sc.find(f"{{{C_NS}}}extLst")
            if ext is not None:
                ext.addprevious(new_min)
            else:
                sc.append(new_min)
            changed.append("min 0")
    return changed


_BADGE_NUM_RE = re.compile(r"^(?:PART\s*)?[0-9０-９]{1,3}[.、．]?$|^[一二三四五六七八九十]{1,2}$|^[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]$", re.IGNORECASE)


def nowrap_number_badges(sl_root: ET._Element) -> int:
    """A chapter / step number in its own small box ('02', 'PART 03', '四') never breaks across lines: a display font
    a little wider than the template's draws '0' over '2' in a 60 pt badge. Such boxes get ``wrap="none"`` (the text
    stays centred on the box). Returns how many boxes changed."""
    n = 0
    for sp in sl_root.iter(f"{{{P_NS}}}sp"):
        body = sp.find(f"{{{P_NS}}}txBody")
        if body is None:
            continue
        paras = [p for p in body.findall(f"{{{A_NS}}}p") if "".join(t.text or "" for t in p.iter(f"{{{A_NS}}}t")).strip()]
        if len(paras) != 1:
            continue
        txt = "".join(t.text or "" for t in paras[0].iter(f"{{{A_NS}}}t")).strip()
        if not txt or not _BADGE_NUM_RE.match(txt):
            continue
        bp = body.find(f"{{{A_NS}}}bodyPr")
        if bp is None or bp.get("wrap") == "none" or bp.get("vert") not in (None, "horz"):
            continue
        bp.set("wrap", "none")
        n += 1
    return n


def chart_own_title(root: ET._Element) -> Optional[ET._Element]:
    """The chart's own visible title (`c:chart/c:title`), or None when it has none or hides it (autoTitleDeleted)."""
    chart_el = root.find(f"{{{C_NS}}}chart")
    if chart_el is None:
        return None
    own = chart_el.find(f"{{{C_NS}}}title")
    if own is None:
        return None
    auto_del = chart_el.find(f"{{{C_NS}}}autoTitleDeleted")
    if auto_del is not None and (auto_del.get("val") or "1") in ("1", "true"):
        return None
    return own


def _chart_title_text(title_el: ET._Element) -> str:
    return "".join(t.text or "" for t in title_el.findall(f".//{{{A_NS}}}t")).strip()


def _rich_title_xml(text: str, *, sz: int, rot: Optional[int] = None, fill_src: Optional[ET._Element] = None) -> ET._Element:
    tx = ET.Element(f"{{{C_NS}}}tx")
    rich = ET.SubElement(tx, f"{{{C_NS}}}rich")
    body = ET.SubElement(rich, f"{{{A_NS}}}bodyPr")
    if rot is not None:
        body.set("rot", str(rot))
        body.set("vert", "horz")
    ET.SubElement(rich, f"{{{A_NS}}}lstStyle")
    p = ET.SubElement(rich, f"{{{A_NS}}}p")
    ppr = ET.SubElement(p, f"{{{A_NS}}}pPr")
    def_rpr = ET.SubElement(ppr, f"{{{A_NS}}}defRPr", sz=str(sz), b="0")
    r = ET.SubElement(p, f"{{{A_NS}}}r")
    rpr = ET.SubElement(r, f"{{{A_NS}}}rPr", lang="zh-CN", sz=str(sz), b="0")
    if fill_src is not None:
        def_rpr.append(copy.deepcopy(fill_src))
        rpr.append(copy.deepcopy(fill_src))
    ET.SubElement(r, f"{{{A_NS}}}t").text = text
    return tx


def _set_chart_title_text(title_el: ET._Element, text: str, font_profile: dict[str, str]) -> None:
    """Write `text` into a chart title: its first rich paragraph keeps the template style, other paragraphs of the
    same title go; a title linked to a cell (strRef) or auto-generated from the series name becomes rich text."""
    rich = title_el.find(f"{{{C_NS}}}tx/{{{C_NS}}}rich")
    paras = rich.findall(f"{{{A_NS}}}p") if rich is not None else []
    if paras:
        _set_paragraph_text_preserve_style(paras[0], text, font_profile=font_profile, min_pt_floor=10.5)
        for extra in paras[1:]:
            rich.remove(extra)
        return
    old_tx = title_el.find(f"{{{C_NS}}}tx")
    if old_tx is not None:
        title_el.remove(old_tx)
    title_el.insert(0, _rich_title_xml(text, sz=1400))


_VAL_AX_TITLE_BEFORE = (
    "numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx", "crosses", "crossesAt",
    "crossBetween", "majorUnit", "minorUnit", "dispUnits", "extLst",
)


def _set_value_axis_unit(root: ET._Element, unit: str) -> bool:
    """Put `unit` on the first visible value axis as its title (rotated on a vertical axis); False when there is no
    visible value axis (pie / doughnut, or the template hid the axis) or no room left of a manual plot layout."""
    for val_ax in root.findall(f".//{{{C_NS}}}plotArea/{{{C_NS}}}valAx"):
        del_el = val_ax.find(f"{{{C_NS}}}delete")
        if del_el is not None and (del_el.get("val") or "1") in ("1", "true"):
            continue
        ax_pos = (val_ax.find(f"{{{C_NS}}}axPos").get("val") if val_ax.find(f"{{{C_NS}}}axPos") is not None else "l") or "l"
        vertical = ax_pos in ("l", "r")
        inner_x = root.find(f".//{{{C_NS}}}plotArea/{{{C_NS}}}layout/{{{C_NS}}}manualLayout/{{{C_NS}}}x")
        if vertical and inner_x is not None:
            try:
                if float(inner_x.get("val") or "1") < 0.06:
                    return False  # the plot hugs the left edge: an axis title would sit on the tick labels
            except ValueError:
                pass
        old = val_ax.find(f"{{{C_NS}}}title")
        if old is not None:
            if unit.lower() not in _chart_title_text(old).lower():
                _set_chart_title_text(old, unit, {})
            return True
        fill_src = val_ax.find(f"{{{C_NS}}}txPr//{{{A_NS}}}defRPr/{{{A_NS}}}solidFill")
        title = ET.Element(f"{{{C_NS}}}title")
        title.append(_rich_title_xml(unit, sz=1000, rot=-5400000 if vertical else 0, fill_src=fill_src))
        ET.SubElement(title, f"{{{C_NS}}}overlay", val="0")
        anchor = next((ch for ch in val_ax if ch.tag.split("}")[-1] in _VAL_AX_TITLE_BEFORE), None)
        if anchor is not None:
            anchor.addprevious(title)
        else:
            val_ax.append(title)
        return True
    return False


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
    notes: Optional[list[str]] = None,
    slide_w_pt: float = 960.0,
    deck_state: Optional[list[Any]] = None,
    page: Optional[int] = None,
    backdrop: Optional[tuple[Optional[str], dict[str, str]]] = None,
) -> bool:
    """Update `<c:chart>` XML caches + embedded `.xlsx` workbook together in place.

    `notes` collects what could not be placed (a title for a chart without a title of its own, a unit with no value
    axis to carry it) so the caller can report it instead of dropping the words. `deck_state` / `page`: this run's
    chart kinds for the column / bar alternation (chart_fit.record_chart_kind); `backdrop`: (hex behind the frame,
    theme colours) so lines and series colours are made to stand out from the page (chart_fit.frame_backdrop).
    """
    bd_hex, bd_scheme = backdrop if backdrop else (None, {})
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
        try:
            from ..palettes import wcag_contrast as _wcag

            bd_clean = str(bd_hex or "").lstrip("#").upper()
            if len(bd_clean) == 6 and _wcag(str(pal.text_main), bd_clean) < 3.0:
                # the deck's style palette is for the other stage: its text would vanish on what sits behind this
                # frame (r7_clinic S06: dark-stage legend #F1F5F9 on a light panel)
                alt_dark = _wcag("FFFFFF", bd_clean) > _wcag("111827", bd_clean)
                pal = get_palette("neon_blue" if alt_dark else "nsfc_navy", mode="flagship_3d" if alt_dark else "scientific")
        except Exception:  # noqa: BLE001 - keep the style palette
            pass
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
            # With the internal title suppressed (a heading slot sits above the chart) the unit moves to the value
            # axis instead of vanishing: "480" without "万本" misstates the data.
            "y_axis_title": _strip_middle_dots(str(chart_spec.get("y_axis_title") or "")) or (
                _strip_middle_dots(str(chart_spec.get("unit") or "")) if (suppress_internal_title and not is_tiny) else ""
            ),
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

        zmap[chart_part] = _chart_fit.finish_built_chart(
            chart_bytes, chart_box_pt, slide_w_pt, c_payload["categories"], notes,
            backdrop_hex=bd_hex, theme_colors=bd_scheme, keep_colors=bool(c_payload["colors"]),
        )
        try:  # an explicit column / bar page takes part in the auto pages' alternation
            _chart_fit.record_chart_kind(deck_state, _chart_fit._kept_kind(ET.fromstring(zmap[chart_part])), page)
        except Exception:  # noqa: BLE001  (advisory)
            pass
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

    # Title + Unit (native chart). Only the chart's own title (c:chart/c:title) takes `title`; axis titles are other
    # <c:title> nodes and stay. Without a visible title of its own the unit goes to the value-axis title and the
    # title is reported back (it belongs in the text slot above the chart), never silently dropped.
    unit_s = _strip_middle_dots(str(chart_spec.get("unit") or "").strip())
    title_s = _strip_middle_dots(str(chart_spec.get("title") or "").strip())
    if title_s or unit_s:
        own_title = chart_own_title(root)
        if own_title is not None:
            raw_title = title_s or _chart_title_text(own_title) or ""
            if unit_s and raw_title and unit_s.lower() not in raw_title.lower():
                raw_title = f"{raw_title}（{unit_s}）"
            elif unit_s and not raw_title:
                raw_title = f"单位：{unit_s}"
            _set_chart_title_text(own_title, raw_title, font_profile)
        else:
            if unit_s and not _set_value_axis_unit(root, unit_s):
                if notes is not None:
                    notes.append(f"unit「{unit_s}」没有放处（图表没有自带标题，也没有可见的数值轴）：写进图表上方的标题/说明槽")
            if title_s and notes is not None:
                notes.append(f"title「{title_s[:20]}」没有写进图表（图表没有自带标题）：写进图表上方的标题槽")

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

    frame_wh = (chart_box_pt[2], chart_box_pt[3]) if chart_box_pt else None
    if norm_series and str(chart_spec.get("chart_type") or "auto") == "auto":
        # without spec categories the template's own labels decide the data shape (inside auto_chart_type)
        _chart_fit.auto_chart_type(root, cats or [], norm_series, frame_wh, notes, deck_state=deck_state, page=page)
    else:
        try:  # a template chart kept with its own data is a data page too
            _chart_fit.record_chart_kind(deck_state, _chart_fit._kept_kind(root), page)
        except Exception:  # noqa: BLE001  (advisory)
            pass
    ser_nodes = root.findall(f".//{{{C_NS}}}ser")
    if norm_series and ser_nodes:
        # Visible series take the data first; helpers (invisible glow / "辅助" series) mirror theirs, progress-bar
        # tracks stay (rescaled to the new data), other helpers go.
        ser_pairs, ser_mirrors, map_notes = _chart_fit.assign_series_to_template(
            root, len(norm_series), [s.get("values") or [] for s in norm_series], list(cats) if cats else None
        )
        if notes is not None:
            notes.extend(map_notes)
        mirror_ids = {id(m) for m, _k in ser_mirrors}
        for s_node, si in ser_pairs + ser_mirrors:
            s_spec = norm_series[si]
            if s_spec.get("name") and id(s_node) not in mirror_ids:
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
        ser_nodes = root.findall(f".//{{{C_NS}}}ser")

    new_vals = [
        f for s_spec in norm_series for f in (_num_or_none(v) for v in (s_spec.get("values") or [])) if f is not None
    ]
    if new_vals:
        fix_value_axis_scaling(root, new_vals)
        # majorUnit / dispUnits / logBase / plot room / fonts fixed for the template's numbers -> fit the new ones
        _chart_fit.fit_native_chart(root, [str(c) for c in (cats or [])], frame_wh, slide_w_pt, notes)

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
            slice_colors = build_consulting_tonal_series_ramp(
                get_palette(str(palette_name or "neon_blue"), mode="flagship_3d"),
                count=6,
            )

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

    # Clean integer value-axis tick formats ("0.0" -> "#,##0" / "0") when all series values are integers
    if not num_fmt and new_vals and all(float(v).is_integer() for v in new_vals):
        for vax_nf in root.findall(f".//{{{C_NS}}}valAx/{{{C_NS}}}numFmt"):
            fc_cur = str(vax_nf.get("formatCode") or "")
            if "%" not in fc_cur and re.search(r"0\.0+", fc_cur):
                vax_nf.set("formatCode", "#,##0" if max((abs(v) for v in new_vals), default=0.0) >= 1000.0 else "0")
                vax_nf.set("sourceLinked", "0")

    # Hide orphan secondary value axes that no plotted series references
    referenced_ax_ids = {
        ax_el.get("val")
        for g_el in _chart_fit.chart_groups(root)
        for ax_el in g_el.findall(f"{{{C_NS}}}axId")
        if ax_el.get("val")
    }
    if referenced_ax_ids:
        for vax_orphan in root.findall(f".//{{{C_NS}}}plotArea/{{{C_NS}}}valAx"):
            aid_el = vax_orphan.find(f"{{{C_NS}}}axId")
            if aid_el is not None and aid_el.get("val") not in referenced_ax_ids:
                del_ax = vax_orphan.find(f"{{{C_NS}}}delete")
                if del_ax is None:
                    del_ax = ET.SubElement(vax_orphan, f"{{{C_NS}}}delete")
                del_ax.set("val", "1")

    eff_dark_chart = bool(is_dark_stage)
    if bd_hex:
        bd_lum = _hex_luminance(clamp_hex(bd_hex, "FFFFFF"))
        if bd_lum is not None:
            eff_dark_chart = bd_lum < 0.28
    # Check whether chartSpace / plotArea paints its own opaque light fill over a dark slide
    for c_holder in (root.find(f"{{{C_NS}}}spPr"), root.find(f".//{{{C_NS}}}plotArea/{{{C_NS}}}spPr")):
        if c_holder is not None:
            c_sr = c_holder.find(f"{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
            c_al = c_sr.find(f"{{{A_NS}}}alpha") if c_sr is not None else None
            if c_sr is not None and (c_al is None or int(c_al.get("val") or "100000") >= 75000):
                c_lum = _hex_luminance(c_sr.get("val") or "")
                if c_lum is not None:
                    eff_dark_chart = c_lum < 0.28

    if eff_dark_chart:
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
        rpr_nodes = (
            root.findall(f".//{{{C_NS}}}dLbls//{{{A_NS}}}defRPr")
            + root.findall(f".//{{{C_NS}}}dLbl//{{{A_NS}}}rPr")
            + root.findall(f".//{{{C_NS}}}title//{{{A_NS}}}defRPr")
            + root.findall(f".//{{{C_NS}}}title//{{{A_NS}}}rPr")
            + root.findall(f".//{{{C_NS}}}catAx/{{{C_NS}}}txPr//{{{A_NS}}}defRPr")
            + root.findall(f".//{{{C_NS}}}catAx/{{{C_NS}}}txPr//{{{A_NS}}}rPr")
            + root.findall(f".//{{{C_NS}}}valAx/{{{C_NS}}}txPr//{{{A_NS}}}defRPr")
            + root.findall(f".//{{{C_NS}}}valAx/{{{C_NS}}}txPr//{{{A_NS}}}rPr")
            + root.findall(f".//{{{C_NS}}}legend/{{{C_NS}}}txPr//{{{A_NS}}}defRPr")
            + root.findall(f".//{{{C_NS}}}legend/{{{C_NS}}}txPr//{{{A_NS}}}rPr")
        )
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

    # Lines at least 2.25 pt, series colours that stand out from the page behind the chart (dark-blue hairlines on a
    # dark slide become a theme accent that passes); guarded inside, spec "colors" are only reported.
    _chart_fit.ensure_series_visible(
        root, bd_hex, bd_scheme, slide_w_pt=slide_w_pt, keep_colors=bool(chart_spec.get("colors")), notes=notes
    )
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

    try:
        _open_frame_hole(pic_el)
    except Exception:  # noqa: BLE001 - keep the template geometry
        pass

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


def _open_frame_hole(pic_el: ET._Element) -> bool:
    """A template picture cut as a full-frame rectangle with a hole in it (17-净水's cover: a white veil over the hand-
    and-globe photo, a circle cut out of it) keeps punching that hole through whatever image replaces it (r8_street: a
    white disc over the middle of the AI's KPI card). The replacement gets the plain rectangle."""
    sp_pr = pic_el.find(f"{{{P_NS}}}spPr")
    cg = sp_pr.find(f"{{{A_NS}}}custGeom") if sp_pr is not None else None
    if cg is None:
        return False
    paths = cg.findall(f"{{{A_NS}}}pathLst/{{{A_NS}}}path")
    if len(paths) != 1:
        return False
    path = paths[0]
    w, h = int(path.get("w") or 0), int(path.get("h") or 0)
    if w <= 0 or h <= 0:
        return False
    subpaths: list[list[tuple[int, int]]] = []
    for seg in path:
        tag = ET.QName(seg).localname
        pts = [(int(pt.get("x") or 0), int(pt.get("y") or 0)) for pt in seg.findall(f"{{{A_NS}}}pt")]
        if tag == "moveTo":
            subpaths.append(list(pts))
        elif subpaths and tag != "close":
            subpaths[-1].extend(pts)
    if len(subpaths) < 2:
        return False
    tol_x, tol_y = 0.01 * w, 0.01 * h
    outer = subpaths[0]
    on_corner = all(
        (abs(x) <= tol_x or abs(x - w) <= tol_x) and (abs(y) <= tol_y or abs(y - h) <= tol_y) for x, y in outer
    )
    corners = {(abs(x) > tol_x, abs(y) > tol_y) for x, y in outer}
    if not on_corner or len(corners) < 4:
        return False
    geom = ET.Element(f"{{{A_NS}}}prstGeom", prst="rect")
    ET.SubElement(geom, f"{{{A_NS}}}avLst")
    sp_pr.replace(cg, geom)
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
            txt = "\n".join(
                "".join(t.text or "" for t in p_el.findall(f".//{{{A_NS}}}t")) for p_el in sp.findall(f".//{{{A_NS}}}p")
            ).strip()
            if txt and _has_vendor_mark(txt):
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
            for ft_tag_th, fallback_th in (("ea", fp["body_ea"]), ("latin", fp["body_latin"])):
                for f_el_th in root.findall(f".//{{{A_NS}}}{ft_tag_th}"):
                    tf_th = (f_el_th.get("typeface") or "").strip()
                    if not tf_th or tf_th in allowed:
                        continue
                    mapped_th = _map_font_alias(tf_th)
                    f_el_th.set("typeface", mapped_th if mapped_th in allowed else fallback_th)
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
                    # A theme token (+mn-ea) on one script must not hide a named, unverified font on the other.
                    ea_theme = orig_ea in THEME_OR_SYMBOL_FONTS
                    lat_theme = orig_lat in THEME_OR_SYMBOL_FONTS
                    orig_any = (orig_ea if not ea_theme else "") or (orig_lat if not lat_theme else "")
                    if not orig_any:
                        continue
                    # Map alias names if any; replace unverified names with hierarchy-matched font
                    mapped_ea = orig_ea if ea_theme else (_map_font_alias(orig_ea) if orig_ea else "")
                    mapped_lat = orig_lat if lat_theme else (_map_font_alias(orig_lat) if orig_lat else "")
                    ea_ok = (not orig_ea) or ea_theme or (mapped_ea in allowed)
                    lat_ok = (not orig_lat) or lat_theme or (mapped_lat in allowed)
                    if ea_ok and lat_ok and mapped_ea == orig_ea and mapped_lat == orig_lat:
                        continue
                    sz_str = rpr.get("sz")
                    pt = int(sz_str) / 100.0 if sz_str and sz_str.isdigit() else 12.0
                    is_bold = rpr.get("b") in ("1", "true")
                    picked_ea, picked_lat = _pick_font_for_run(pt, is_bold, orig_any, fp)
                    final_ea = orig_ea if ea_theme else (mapped_ea if (orig_ea and mapped_ea in allowed) else picked_ea)
                    final_lat = orig_lat if lat_theme else (mapped_lat if (orig_lat and mapped_lat in allowed) else picked_lat)
                    _set_typeface(rpr, final_ea, final_lat)
                    touched = True
            # Sweep any remaining <a:ea> / <a:latin> outside rPr/defRPr/endParaRPr (e.g. fontRef, chart style parts)
            for ft_tag, fallback_tf in (("ea", fp["body_ea"]), ("latin", fp["body_latin"])):
                for f_el in root.findall(f".//{{{A_NS}}}{ft_tag}"):
                    tf_cur = (f_el.get("typeface") or "").strip()
                    if not tf_cur or tf_cur in allowed:
                        continue
                    mapped_tf = _map_font_alias(tf_cur)
                    f_el.set("typeface", mapped_tf if mapped_tf in allowed else fallback_tf)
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
        self.table_styles, self.default_table_style_id = self._build_table_styles()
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
        _seen: Optional[set[int]] = None,
    ) -> Optional[tuple[str, float]]:
        # Placeholder inheritance walks slide -> layout -> master once: a layout placeholder matches itself in
        # layout_phs, and without this guard the walk recursed until RecursionError (S091 content titles).
        seen = _seen if _seen is not None else set()
        if id(el) in seen or len(seen) >= 8:
            return None
        seen.add(id(el))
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
                if donor_ph is not None and donor_ph is not el and id(donor_ph) not in seen:
                    d_res = self.resolve_shape_or_group_fill(donor_ph, el_box, target_box, donor_rmap, seen)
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

    def _build_table_styles(self) -> tuple[dict[str, ET._Element], str]:
        styles: dict[str, ET._Element] = {}
        default_id = ""
        ts_root = self._safe_xml("ppt/tableStyles.xml")
        if ts_root is None:
            return styles, default_id
        default_id = (ts_root.get("default") or "").strip().upper()
        for st_el in ts_root.findall(f"{{{A_NS}}}tblStyle"):
            sid = (st_el.get("styleId") or "").strip().upper()
            if sid:
                styles[sid] = st_el
        return styles, default_id

    def _resolve_fill_ref_el(
        self,
        fill_ref: Optional[ET._Element],
        src_box: tuple[float, float, float, float],
        target_box: tuple[float, float, float, float],
        rmap: dict[str, str],
    ) -> Optional[tuple[str, float]]:
        if fill_ref is None:
            return None
        idx_s = fill_ref.get("idx") or "0"
        idx_i = int(idx_s) if idx_s.isdigit() else 0
        if idx_i <= 0:
            return None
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
            res = self.resolve_fill_node(tpl, src_box, target_box, rmap, ph_hex=ph_h)
            if res is not None:
                eff_a = res[1] * (ref_c[1] if ref_c is not None else 1.0)
                if eff_a > 0.05:
                    return (res[0], eff_a)
        elif ref_c is not None and ref_c[1] > 0.05:
            return ref_c
        return None

    def resolve_table_cell_style_parts(
        self,
        tbl_el: ET._Element,
        ri: int,
        ci: int,
        n_rows: int,
        n_cols: int,
    ) -> tuple[Optional[ET._Element], list[ET._Element]]:
        tbl_pr = tbl_el.find(f"{{{A_NS}}}tblPr")
        if tbl_pr is None:
            return None, []
        inline_st = tbl_pr.find(f"{{{A_NS}}}tableStyle")
        st_el: Optional[ET._Element] = inline_st
        if st_el is None:
            sid_el = tbl_pr.find(f"{{{A_NS}}}tableStyleId")
            sid_txt = (sid_el.text if sid_el is not None and sid_el.text else "").strip().upper()
            st_el = self.table_styles.get(sid_txt)
            if st_el is None and self.default_table_style_id:
                st_el = self.table_styles.get(self.default_table_style_id)
        if st_el is None:
            return None, []

        def _flag(attr_k: str) -> bool:
            return (tbl_pr.get(attr_k) or "0").strip().lower() in ("1", "true", "on")

        first_row = _flag("firstRow")
        last_row = _flag("lastRow")
        first_col = _flag("firstCol")
        last_col = _flag("lastCol")
        band_row = _flag("bandRow")
        band_col = _flag("bandCol")

        part_tags: list[str] = []
        if ri == 0 and ci == 0 and first_row and first_col:
            part_tags.append("nwCell")
        if ri == 0 and ci == n_cols - 1 and first_row and last_col:
            part_tags.append("neCell")
        if ri == n_rows - 1 and ci == 0 and last_row and first_col:
            part_tags.append("swCell")
        if ri == n_rows - 1 and ci == n_cols - 1 and last_row and last_col:
            part_tags.append("seCell")
        if ri == 0 and first_row:
            part_tags.append("firstRow")
        elif ri == n_rows - 1 and last_row and n_rows > 1:
            part_tags.append("lastRow")
        if ci == 0 and first_col:
            part_tags.append("firstCol")
        elif ci == n_cols - 1 and last_col and n_cols > 1:
            part_tags.append("lastCol")
        if band_row and not (ri == 0 and first_row) and not (ri == n_rows - 1 and last_row):
            d_ri = ri - (1 if first_row else 0)
            if d_ri >= 0:
                part_tags.append("band1H" if (d_ri % 2 == 0) else "band2H")
        if band_col and not (ci == 0 and first_col) and not (ci == n_cols - 1 and last_col):
            d_ci = ci - (1 if first_col else 0)
            if d_ci >= 0:
                part_tags.append("band1V" if (d_ci % 2 == 0) else "band2V")
        part_tags.append("wholeTbl")

        parts = [p_el for tg in part_tags if (p_el := st_el.find(f"{{{A_NS}}}{tg}")) is not None]
        return st_el, parts

    def resolve_table_cell_fill(
        self,
        tbl_el: ET._Element,
        tc_el: ET._Element,
        ri: int,
        ci: int,
        n_rows: int,
        n_cols: int,
        tbl_box: tuple[float, float, float, float],
        cell_box: tuple[float, float, float, float],
    ) -> Optional[tuple[str, float]]:
        tc_pr = tc_el.find(f"{{{A_NS}}}tcPr")
        if tc_pr is not None:
            for ch in tc_pr:
                if not isinstance(ch.tag, str):
                    continue
                ft = ch.tag.split("}")[-1]
                if ft == "noFill":
                    # Explicit <a:noFill/> on cell overrides tableStyle band/wholeTbl fill with transparency
                    return ("FFFFFF", 0.0)
                if ft in ("solidFill", "gradFill", "blipFill", "pattFill"):
                    res = self.resolve_fill_node(ch, cell_box, cell_box, self.slide_rmap)
                    if res is not None and res[1] > 0.05:
                        return res
                    return ("FFFFFF", 0.0)

        st_el, parts = self.resolve_table_cell_style_parts(tbl_el, ri, ci, n_rows, n_cols)
        for p_el in parts:
            tc_st = p_el.find(f"{{{A_NS}}}tcStyle")
            if tc_st is None:
                continue
            f_wrap = tc_st.find(f"{{{A_NS}}}fill")
            if f_wrap is not None:
                for ch in f_wrap:
                    if not isinstance(ch.tag, str):
                        continue
                    ft = ch.tag.split("}")[-1]
                    if ft in ("solidFill", "gradFill", "blipFill", "pattFill"):
                        res = self.resolve_fill_node(ch, cell_box, cell_box, self.slide_rmap)
                        if res is not None and res[1] > 0.05:
                            return res
            f_ref = self._resolve_fill_ref_el(tc_st.find(f"{{{A_NS}}}fillRef"), cell_box, cell_box, self.slide_rmap)
            if f_ref is not None:
                return f_ref

        if st_el is not None:
            tbl_bg = st_el.find(f"{{{A_NS}}}tblBg")
            if tbl_bg is not None:
                f_wrap = tbl_bg.find(f"{{{A_NS}}}fill")
                if f_wrap is not None:
                    for ch in f_wrap:
                        if isinstance(ch.tag, str) and ch.tag.split("}")[-1] in ("solidFill", "gradFill", "blipFill", "pattFill"):
                            res = self.resolve_fill_node(ch, tbl_box, cell_box, self.slide_rmap)
                            if res is not None and res[1] > 0.05:
                                return res
                f_ref = self._resolve_fill_ref_el(tbl_bg.find(f"{{{A_NS}}}fillRef"), tbl_box, cell_box, self.slide_rmap)
                if f_ref is not None:
                    return f_ref

        tbl_pr = tbl_el.find(f"{{{A_NS}}}tblPr")
        if tbl_pr is not None:
            for ch in tbl_pr:
                if not isinstance(ch.tag, str):
                    continue
                ft = ch.tag.split("}")[-1]
                if ft == "noFill":
                    return ("FFFFFF", 0.0)
                if ft in ("solidFill", "gradFill", "blipFill", "pattFill"):
                    res = self.resolve_fill_node(ch, tbl_box, cell_box, self.slide_rmap)
                    if res is not None and res[1] > 0.05:
                        return res
        return None

    def resolve_table_run_color_and_pt(
        self,
        tbl_el: ET._Element,
        tc_el: ET._Element,
        p_el: ET._Element,
        r_el: ET._Element,
        ri: int,
        ci: int,
        n_rows: int,
        n_cols: int,
    ) -> tuple[str, float, float]:
        ppr = p_el.find(f"{{{A_NS}}}pPr")
        lvl_s = (ppr.get("lvl") or "0") if ppr is not None else "0"
        lvl = int(lvl_s) if lvl_s.isdigit() else 0
        rpr = r_el.find(f"{{{A_NS}}}rPr")
        tx_body = tc_el.find(f"{{{A_NS}}}txBody")
        lst_style = tx_body.find(f"{{{A_NS}}}lstStyle") if tx_body is not None else None
        rpr_chain: list[Optional[ET._Element]] = [
            rpr,
            ppr.find(f"{{{A_NS}}}defRPr") if ppr is not None else None,
            self._find_lst_def_rpr(lst_style, lvl),
            self._find_lst_def_rpr(self.pres_default_tx, lvl),
        ]
        eff_pt: Optional[float] = None
        for cand_rpr in rpr_chain:
            if cand_rpr is not None:
                sz_s = cand_rpr.get("sz") or ""
                if sz_s.isdigit() and int(sz_s) > 0:
                    eff_pt = int(sz_s) / 100.0
                    break
        if eff_pt is None:
            eff_pt = 12.0

        for cand_rpr in rpr_chain[:3]:
            c_res = self.resolve_rpr_fill(cand_rpr)
            if c_res is not None:
                return (c_res[0], c_res[1], eff_pt)

        _st_el, parts = self.resolve_table_cell_style_parts(tbl_el, ri, ci, n_rows, n_cols)
        for p_style_el in parts:
            tx_st = p_style_el.find(f"{{{A_NS}}}tcTxStyle")
            if tx_st is None:
                continue
            direct_c = self.resolve_color_container(tx_st)
            if direct_c is not None:
                return (direct_c[0], direct_c[1], eff_pt)
            fref_c = self.resolve_color_container(tx_st.find(f"{{{A_NS}}}fontRef"))
            if fref_c is not None:
                return (fref_c[0], fref_c[1], eff_pt)

        c_def = self.resolve_rpr_fill(rpr_chain[3])
        if c_def is not None:
            return (c_def[0], c_def[1], eff_pt)
        tx1_hex = self.resolve_token("tx1") or "000000"
        return (tx1_hex, 1.0, eff_pt)


_LEFTOVER_PRST_RE = re.compile(r"arrow|chevron|line|connector", re.IGNORECASE)


def _clear_plot_for_side_labels(
    zmap: dict[str, bytes], c_part: str, box: tuple[float, float, float, float], kept: list[Any]
) -> bool:
    """A template chart drew fewer bars than the new data (45-智星鸿运 P24: one cylinder, its value callout
    「12,600万元」 parked beside it inside the frame). Spread over four categories the bars run under that callout
    (r8_coffee S05: 「复购46%」 printed across the Q4 bar). End the plot area 4 pt before the leftmost such label when
    the plot keeps >= 55 % of the frame."""
    cx, cy, cw, ch = box
    if cw <= 40.0 or ch <= 40.0:
        return False
    limit = None
    for _sid, el, bx in kept:
        if el.getparent() is None or not bx:
            continue
        if not "".join(t.text or "" for t in el.iter(f"{{{A_NS}}}t")).strip():
            continue
        lx, ly, lw, lh = bx
        mid_y = ly + 0.5 * lh
        if not (cx + 0.45 * cw <= lx < cx + cw - 8.0) or lw > 0.6 * cw:
            continue
        if not (cy + 0.12 * ch <= mid_y <= cy + 0.85 * ch):
            continue
        limit = lx if limit is None else min(limit, lx)
    if limit is None:
        return False
    frac = (limit - 4.0 - cx) / cw
    if frac < 0.55:
        return False
    root = ET.fromstring(zmap[c_part])
    pa = root.find(f".//{{{C_NS}}}plotArea")
    if pa is None:
        return False
    lay = pa.find(f"{{{C_NS}}}layout")
    if lay is None:
        lay = ET.Element(f"{{{C_NS}}}layout")
        pa.insert(0, lay)
    ml = lay.find(f"{{{C_NS}}}manualLayout")

    def _v(tag: str, dflt: float) -> float:
        el = ml.find(f"{{{C_NS}}}{tag}") if ml is not None else None
        try:
            return float(el.get("val")) if el is not None else dflt
        except (TypeError, ValueError):
            return dflt

    if ml is not None and (ml.find(f"{{{C_NS}}}xMode") is None or ml.find(f"{{{C_NS}}}xMode").get("val") == "edge"):
        x, w = _v("x", 0.05), _v("w", 0.9)
        if x + w <= frac:
            return False
        new_w = max(0.2, frac - x)
        w_el = ml.find(f"{{{C_NS}}}w")
        if w_el is None:
            w_el = ET.SubElement(ml, f"{{{C_NS}}}w")
        w_el.set("val", f"{new_w:.4f}")
    else:
        for ch_el in list(lay):
            lay.remove(ch_el)
        ml = ET.SubElement(lay, f"{{{C_NS}}}manualLayout")
        for tag, val in (("layoutTarget", "outer"), ("xMode", "edge"), ("yMode", "edge"),
                         ("x", "0.02"), ("y", "0.04"), ("w", f"{max(0.2, frac - 0.02):.4f}"), ("h", "0.92")):
            ET.SubElement(ml, f"{{{C_NS}}}{tag}", val=val)
    zmap[c_part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    return True


def _drop_retyped_chart_leftovers(
    sl_root: ET._Element, frame: ET._Element, box: tuple[float, float, float, float]
) -> int:
    """A template chart turned into bars (``chart_type: auto``) loses the drawing that only fitted the old chart:
    the pie's leader lines grouped with it, an arrow laid over it (r7_aicc S10 dashed line, S11 rising arrow).

    Removes textless line / arrow pieces that sit in the chart's own group, or that are drawn above the chart and
    cover it (>= 40 % of their own area inside the frame, no larger than it). Returns how many went.
    """
    def textless(el: ET._Element) -> bool:
        return not any((t.text or "").strip() for t in el.iter(f"{{{A_NS}}}t"))

    def line_or_arrow(el: ET._Element) -> bool:
        leaves = [e for e in el.iter() if isinstance(e.tag, str) and e.tag.split("}")[-1] in ("sp", "cxnSp", "pic")]
        drawn = 0
        for lf in leaves:
            ln = lf.tag.split("}")[-1]
            if ln == "pic":
                continue
            if ln == "sp":
                sp_pr_lf = lf.find(f"{{{P_NS}}}spPr")
                g = sp_pr_lf.find(f"{{{A_NS}}}prstGeom") if sp_pr_lf is not None else None
                cg = sp_pr_lf.find(f"{{{A_NS}}}custGeom") if sp_pr_lf is not None else None
                if g is not None and _LEFTOVER_PRST_RE.search(g.get("prst") or ""):
                    pass
                elif cg is not None and sp_pr_lf is not None:
                    has_fill = any(
                        sp_pr_lf.find(f"{{{A_NS}}}{ft}") is not None
                        for ft in ("solidFill", "gradFill", "blipFill", "pattFill")
                    )
                    ln_stroke = sp_pr_lf.find(f"{{{A_NS}}}ln")
                    has_stroke = ln_stroke is not None and ln_stroke.find(f"{{{A_NS}}}noFill") is None
                    if has_fill or not has_stroke:
                        return False
                else:
                    return False
            drawn += 1
        return drawn > 0

    def is_center_hole_icon(bx_c: tuple[float, float, float, float]) -> bool:
        if cw <= 40.0 or ch <= 40.0:
            return False
        if bx_c[2] > 0.44 * cw or bx_c[3] > 0.50 * ch or (bx_c[2] * bx_c[3]) > 0.16 * (cw * ch):
            return False
        bcx = bx_c[0] + bx_c[2] * 0.5
        bcy = bx_c[1] + bx_c[3] * 0.5
        return abs(bcx - (cx + cw * 0.5)) <= 0.24 * cw and abs(bcy - (cy + ch * 0.54)) <= 0.25 * ch

    kinds = ("sp", "cxnSp", "grpSp", "pic")
    removed = 0
    cx, cy, cw, ch = box
    parent = frame.getparent()
    if parent is not None and parent.tag == f"{{{P_NS}}}grpSp":
        p_layers = _collect_visual_layers_world(parent)
        sibs = [c for c in parent if c is not frame and isinstance(c.tag, str) and c.tag.split("}")[-1] in kinds]
        for c in sibs:
            c_bx = next((b for _k, e, b in p_layers if e is c), None)
            if textless(c) and (line_or_arrow(c) or (c_bx is not None and is_center_hole_icon(c_bx))):
                parent.remove(c)
                removed += 1
    tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if tree is None:
        return removed
    top = frame
    while top.getparent() is not None and top.getparent() is not tree:
        top = top.getparent()
    if top.getparent() is not tree:
        return removed
    layers = _collect_visual_layers_world(tree)  # kept alive: lxml proxies are re-made, ids alone get reused
    for el in list(tree):
        if el is top:
            continue
        if not isinstance(el.tag, str) or el.tag.split("}")[-1] not in kinds:
            continue
        if el.find(f".//{{{P_NS}}}ph") is not None or not textless(el):
            continue
        bx = next((b for _k, e, b in layers if e is el), None)
        if bx is None:
            xf = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
            off = xf.find(f"{{{A_NS}}}off") if xf is not None else None
            ext = xf.find(f"{{{A_NS}}}ext") if xf is not None else None
            if off is None or ext is None:
                continue
            bx = (int(off.get("x", "0")) / EMU_PER_PT, int(off.get("y", "0")) / EMU_PER_PT,
                  int(ext.get("cx", "0")) / EMU_PER_PT, int(ext.get("cy", "0")) / EMU_PER_PT)
        if not (line_or_arrow(el) or is_center_hole_icon(bx)):
            continue
        area = max(bx[2], 1.0) * max(bx[3], 1.0)
        ix = min(bx[0] + bx[2], cx + cw) - max(bx[0], cx)
        iy = min(bx[1] + bx[3], cy + ch) - max(bx[1], cy)
        if ix < -0.5 or iy < -0.5:  # flat vertical or horizontal lines inside the frame still count
            continue
        inside = max(ix, 1.0) * max(iy, 1.0)
        min_cov = 0.18 if el.tag.split("}")[-1] == "cxnSp" else 0.30
        if inside >= min_cov * area and area <= 1.25 * cw * ch:
            tree.remove(el)
            removed += 1
    return removed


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
        if ln in ("sp", "pic") and xf is not None:
            # a shape turned a quarter (rot 90 / 270) paints its box swapped about the centre: S088's layout bars
            # (405x88 rotated 90 deg) stand at the left edge, not across the body text they would cover unrotated
            try:
                rot_deg = (int(xf.get("rot", "0") or 0) / 60000.0) % 180.0
            except ValueError:
                rot_deg = 0.0
            if 45.0 < rot_deg < 135.0:
                cx_r, cy_r = bx[0] + bx[2] / 2.0, bx[1] + bx[3] / 2.0
                bx = (round(cx_r - bx[3] / 2.0, 1), round(cy_r - bx[2] / 2.0, 1), bx[3], bx[2])

        if ln == "grpSp":
            unrot_bx = bx
            rot_rad_g = 0.0
            flip_h_g = False
            flip_v_g = False
            if xf is not None:
                try:
                    rot_rad_g = (int(xf.get("rot", "0") or 0) / 60000.0) * (math.pi / 180.0)
                except ValueError:
                    rot_rad_g = 0.0
                flip_h_g = xf.get("flipH") in ("1", "true")
                flip_v_g = xf.get("flipV") in ("1", "true")
            gcx_g = unrot_bx[0] + unrot_bx[2] * 0.5
            gcy_g = unrot_bx[1] + unrot_bx[3] * 0.5
            if abs(rot_rad_g) > 1e-4 or flip_h_g or flip_v_g:
                from .slot_contract import _transform_group_child_box

                grp_world_bx = _transform_group_child_box(unrot_bx, gcx_g, gcy_g, rot_rad_g, flip_h_g, flip_v_g)
            else:
                grp_world_bx = unrot_bx
            if grp_world_bx[2] > 0.5 and grp_world_bx[3] > 0.5:
                out.append(("grpSp", ch, grp_world_bx))
            ch_tx, ch_ty, ch_sx, ch_sy = unrot_bx[0], unrot_bx[1], sx, sy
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
                    ch_tx = unrot_bx[0] - (int(coff.get("x", "0") or 0) / EMU_PER_PT) * ch_sx
                    ch_ty = unrot_bx[1] - (int(coff.get("y", "0") or 0) / EMU_PER_PT) * ch_sy
            sub_layers = _collect_visual_layers_world(
                ch,
                skip_placeholders=skip_placeholders,
                tx=ch_tx,
                ty=ch_ty,
                sx=ch_sx,
                sy=ch_sy,
            )
            if abs(rot_rad_g) > 1e-4 or flip_h_g or flip_v_g:
                from .slot_contract import _transform_group_child_box

                for s_k, s_el, s_bx in sub_layers:
                    out.append((s_k, s_el, _transform_group_child_box(s_bx, gcx_g, gcy_g, rot_rad_g, flip_h_g, flip_v_g)))
            else:
                out.extend(sub_layers)
        elif ln in ("sp", "pic"):
            out.append((ln, ch, bx))
        elif ln == "graphicFrame" and ch.find(f".//{{{A_NS}}}tbl") is not None:
            out.append(("tblFrame", ch, bx))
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


def _choose_healed_ink(eff_bg_hex: str, eff_pt: float, dark_heading_hex: str) -> str:
    """Choose a clean high-contrast ink (`>= 5.0:1` wherever physically possible in sRGB) against `eff_bg_hex` across `[0.0, 1.0]` luminance."""
    c_white = wcag_contrast("FFFFFF", eff_bg_hex)
    c_black = wcag_contrast("000000", eff_bg_hex)
    if c_white >= c_black:
        # Dark or mid-dark stage/card/cell (e.g. #00569D, #0170B3, #0B132B)
        if wcag_contrast("F8FAFC", eff_bg_hex) >= 5.0:
            return "F8FAFC"
        return "FFFFFF"
    # Light or mid-light stage/card/cell (e.g. #FFFFFF, #F8FAFC, light-cyan #B8F2E6 / #7CE8DF)
    if eff_pt >= 18.0:
        for cand in (dark_heading_hex, "0F172A", "102A43", "000000"):
            if wcag_contrast(cand, eff_bg_hex) >= 5.0:
                return cand
        return "000000"
    for cand in ("1E293B", "0F172A", "102A43", "000000"):
        if wcag_contrast(cand, eff_bg_hex) >= 5.0:
            return cand
    return "000000"


def _compute_sp_glyph_core_box(
    sp_el: ET._Element,
    t_box: tuple[float, float, float, float],
    resolver: _SlideCascadeResolver,
) -> tuple[float, float, float, float]:
    """Estimate tight glyph core sub-box inside `t_box` so oversized display textboxes sample the true background behind their glyphs."""
    tx_body = sp_el.find(f"{{{P_NS}}}txBody")
    if tx_body is None or t_box[2] <= 4.0 or t_box[3] <= 4.0:
        return t_box
    body_pr = tx_body.find(f"{{{A_NS}}}bodyPr")
    anchor = (body_pr.get("anchor") or "t").strip() if body_pr is not None else "t"
    max_line_w = 0.0
    max_pt = 14.0
    n_vis_lines = 0
    primary_algn: Optional[str] = None
    for p_el in tx_body.findall(f"{{{A_NS}}}p"):
        ppr = p_el.find(f"{{{A_NS}}}pPr")
        if primary_algn is None and ppr is not None and ppr.get("algn"):
            primary_algn = ppr.get("algn")
        cur_w = 0.0
        has_txt = False
        for ch_p in p_el:
            if not isinstance(ch_p.tag, str):
                continue
            ln_c = ch_p.tag.split("}")[-1]
            if ln_c == "br":
                if has_txt:
                    max_line_w = max(max_line_w, cur_w)
                    n_vis_lines += 1
                    cur_w = 0.0
                    has_txt = False
            elif ln_c in ("r", "fld"):
                t_el = ch_p.find(f"{{{A_NS}}}t")
                s_txt = (t_el.text or "") if t_el is not None else ""
                if not s_txt.strip():
                    continue
                has_txt = True
                _hx, _al, r_pt = resolver.resolve_run_color_and_pt(sp_el, p_el, ch_p)
                max_pt = max(max_pt, r_pt)
                rpr = ch_p.find(f"{{{A_NS}}}rPr")
                is_b = bool(rpr is not None and rpr.get("b") in ("1", "true"))
                spc_h = float(int(rpr.get("spc", "0"))) if (rpr is not None and (rpr.get("spc") or "0").lstrip("-").isdigit()) else 0.0
                cur_w += _estimate_line_visual_width_pt(s_txt, r_pt, is_bold=is_b, spc_hundredths=spc_h)
        if has_txt:
            max_line_w = max(max_line_w, cur_w)
            n_vis_lines += 1

    if max_line_w <= 1.0 or n_vis_lines == 0:
        return t_box
    est_w = min(t_box[2], max(12.0, min(max_line_w, t_box[2])))
    wrapped_lines = max(n_vis_lines, int(math.ceil(max_line_w / max(12.0, t_box[2]))))
    est_h = min(t_box[3], max(12.0, wrapped_lines * max_pt * 1.22))
    if primary_algn == "ctr":
        gx0 = t_box[0] + (t_box[2] - est_w) * 0.5
    elif primary_algn == "r":
        gx0 = t_box[0] + t_box[2] - est_w
    else:
        gx0 = t_box[0]
    if anchor == "ctr":
        gy0 = t_box[1] + (t_box[3] - est_h) * 0.5
    elif anchor == "b":
        gy0 = t_box[1] + t_box[3] - est_h
    else:
        gy0 = t_box[1]
    return (round(gx0, 2), round(gy0, 2), round(est_w, 2), round(est_h, 2))


def _heal_slide_local_text_contrast(
    zmap: dict[str, bytes],
    slide_part: str,
    sl_root: ET._Element,
    sl_rels: ET._Element,
    slide_size_pt: tuple[float, float],
    pal_for_slide: Any,
    *,
    protected_shape_ids: Optional[set[str]] = None,
) -> int:
    """Evaluate true WCAG 2.1 contrast across the full `[0.0, 1.0]` background luminance range on `<p:sp>` and `<a:tbl>` cells and self-heal unreadable runs."""
    sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if sp_tree is None:
        return 0

    resolver = _SlideCascadeResolver(zmap, slide_part, sl_root, sl_rels)
    sw_pt, sh_pt = max(1.0, float(slide_size_pt[0])), max(1.0, float(slide_size_pt[1]))
    slide_box = (0.0, 0.0, sw_pt, sh_pt)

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
    healed_runs = 0
    # Only a true ghost word (a fading echo lying over a title-sized solid text box, not a 'Part 1' / '01' label)
    # keeps its designed fade; every other faded run that fails contrast is healed as before.
    ghost_els: set[int] = set()
    try:
        live_gh: list[dict[str, Any]] = []
        for gi, (g_kind, g_el, g_box) in enumerate(slide_layers):
            g_tb = g_el.find(f"{{{P_NS}}}txBody") if g_kind == "sp" else None
            if g_tb is None:
                continue
            g_inf = _extract_txbody_info(g_tb)
            live_gh.append({
                "slot_id": str(gi), "text": g_inf.get("text") or "", "box_pt": list(g_box),
                "max_pt": g_inf.get("max_pt") or 0.0, "fade_fill": bool(g_inf.get("fade_fill")), "_el": g_el,
            })
        mark_fade_ghost_slots(live_gh)
        ghost_els = {id(g["_el"]) for g in live_gh if g.get("fade_ghost")}
        # Giant (>=72pt) background chapter watermark numerals (e.g. D166 224pt '壹/贰/叁' behind '街区现状与活化策略')
        # must NEVER be healed to solid opaque dark ink over the foreground chapter title, and if opaque should soften!
        for gi_a, g_a in enumerate(live_gh):
            pt_a = float(g_a.get("max_pt") or 0.0)
            txt_a = str(g_a.get("text") or "").strip()
            if pt_a < 72.0 or _parse_pure_chapter_ordinal(txt_a) is None:
                continue
            bx_a = tuple(float(v) for v in g_a["box_pt"])
            area_a = max(1.0, bx_a[2] * bx_a[3])
            overlapped_by_fg_title = False
            for g_b in live_gh:
                if g_b is g_a:
                    continue
                pt_b = float(g_b.get("max_pt") or 0.0)
                txt_b = str(g_b.get("text") or "").strip()
                if len(txt_b) < 3 or pt_b < 16.0 or pt_b >= pt_a * 0.78:
                    continue
                bx_b = tuple(float(v) for v in g_b["box_pt"])
                area_b = max(1.0, bx_b[2] * bx_b[3])
                inter_ab = _box_inter_area(bx_a, bx_b)
                if inter_ab >= 0.22 * min(area_a, area_b):
                    overlapped_by_fg_title = True
                    break
            if overlapped_by_fg_title:
                ghost_els.add(id(g_a["_el"]))
                for rpr_tag in ("rPr", "defRPr", "endParaRPr"):
                    for rpr_w in g_a["_el"].findall(f".//{{{P_NS}}}txBody//{{{A_NS}}}{rpr_tag}"):
                        sf_w = rpr_w.find(f"{{{A_NS}}}solidFill")
                        if sf_w is not None and len(sf_w):
                            clr_w = sf_w[0]
                            al_w = clr_w.find(f"{{{A_NS}}}alpha")
                            if al_w is None:
                                ET.SubElement(clr_w, f"{{{A_NS}}}alpha", val="18000")
                                healed_runs += 1
                            elif (al_w.get("val") or "").isdigit() and int(al_w.get("val") or "100000") > 24000:
                                al_w.set("val", "18000")
                                healed_runs += 1
    except Exception:  # advisory: an unreadable shape only means nothing is treated as a ghost
        ghost_els = set()

    def _resolve_backdrop_below(
        max_layer_idx: int,
        target_el: ET._Element,
        outer_box: tuple[float, float, float, float],
        sample_box: tuple[float, float, float, float],
        initial_overlays: Optional[list[tuple[str, float]]] = None,
    ) -> str:
        o_area = max(1.0, outer_box[2] * outer_box[3])
        s_area = max(1.0, sample_box[2] * sample_box[3])
        overlays_ftb: list[tuple[str, float]] = list(initial_overlays or [])
        base_hex_loc: Optional[str] = None
        anc_set = set(target_el.iterancestors())

        for prev_idx in range(max_layer_idx - 1, -1, -1):
            c_kind, c_el, c_box = slide_layers[prev_idx]
            if c_kind == "tblFrame" or c_box[2] <= 0.5 or c_box[3] <= 0.5:
                continue
            if c_el not in anc_set:
                cov_outer = _box_inter_area(c_box, outer_box) / o_area
                cov_core = _box_inter_area(c_box, sample_box) / s_area
                if cov_outer < 0.40 and cov_core < 0.48:
                    continue
            c_fill = resolver.resolve_shape_or_group_fill(c_el, c_box, sample_box, resolver.slide_rmap)
            if c_fill is None:
                continue
            if c_fill[1] >= 0.80:
                base_hex_loc = c_fill[0]
                break
            if c_fill[1] >= 0.16:
                overlays_ftb.append(c_fill)

        # ECMA-376 front-to-back fallback chain:
        # ALL slideLayout <p:spTree> shapes -> ALL slideMaster <p:spTree> shapes -> single active <p:bg> (slide else layout else master else #FFFFFF).
        if base_hex_loc is None:
            def _scan_aux(
                layers: list[tuple[str, ET._Element, tuple[float, float, float, float]]],
                rmap_aux: dict[str, str],
            ) -> Optional[str]:
                for a_kind, a_el, a_box in reversed(layers):
                    if a_kind == "tblFrame" or (a_box[2] * a_box[3]) <= 0.5:
                        continue
                    cov_outer = _box_inter_area(a_box, outer_box) / o_area
                    cov_core = _box_inter_area(a_box, sample_box) / s_area
                    if cov_outer < 0.40 and cov_core < 0.48:
                        continue
                    a_fill = resolver.resolve_shape_or_group_fill(a_el, a_box, sample_box, rmap_aux)
                    if a_fill is None:
                        continue
                    if a_fill[1] >= 0.80:
                        return a_fill[0]
                    if a_fill[1] >= 0.16:
                        overlays_ftb.append(a_fill)
                return None

            base_hex_loc = _scan_aux(layout_layers, resolver.layout_rmap)
            if base_hex_loc is None:
                base_hex_loc = _scan_aux(master_layers, resolver.master_rmap)

            if base_hex_loc is None:
                eff_part_bg: Optional[tuple[str, float]] = None
                if sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg") is not None:
                    eff_part_bg = resolver.resolve_part_bg(sl_root, resolver.slide_rmap, slide_box, sample_box)
                elif resolver.layout_root is not None and resolver.layout_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg") is not None:
                    eff_part_bg = resolver.resolve_part_bg(resolver.layout_root, resolver.layout_rmap, slide_box, sample_box)
                elif resolver.master_root is not None:
                    eff_part_bg = resolver.resolve_part_bg(resolver.master_root, resolver.master_rmap, slide_box, sample_box)

                if eff_part_bg is not None:
                    if eff_part_bg[1] >= 0.80:
                        base_hex_loc = eff_part_bg[0]
                    elif eff_part_bg[1] >= 0.16:
                        overlays_ftb.append(eff_part_bg)

            if base_hex_loc is None:
                base_hex_loc = "FFFFFF"

        eff_hex = base_hex_loc
        for ov_h, ov_a in reversed(overlays_ftb):
            eff_hex = composite_over_hex(ov_h, eff_hex, ov_a)
        return eff_hex

    for idx_layer, (ln_kind, target_el, raw_box) in enumerate(slide_layers):
        if ln_kind == "sp":
            if protected_shape_ids:
                nv_sp = target_el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
                if nv_sp is not None and (nv_sp.get("id") or "") in protected_shape_ids:
                    continue
            tx_body = target_el.find(f"{{{P_NS}}}txBody")
            if tx_body is None:
                continue
            if not any((t.text or "").strip() for t in tx_body.findall(f".//{{{A_NS}}}t")):
                continue

            t_box = raw_box
            if t_box[2] <= 0.5 or t_box[3] <= 0.5:
                l_ph_b, m_ph_b, _ = resolver.match_placeholders(target_el)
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

            core_box = _compute_sp_glyph_core_box(target_el, t_box, resolver)
            init_ovs: list[tuple[str, float]] = []
            own_fill = resolver.resolve_shape_or_group_fill(target_el, t_box, core_box, resolver.slide_rmap)
            if own_fill is not None and own_fill[1] >= 0.82:
                eff_bg_hex = own_fill[0]
            else:
                if own_fill is not None and own_fill[1] >= 0.12:
                    init_ovs.append(own_fill)
                eff_bg_hex = _resolve_backdrop_below(idx_layer, target_el, t_box, core_box, init_ovs)

            for p_el in tx_body.findall(f"{{{A_NS}}}p"):
                p_healed_hex: Optional[str] = None
                p_kept_unhealed = False
                for ch_p in p_el:
                    if not isinstance(ch_p.tag, str) or ch_p.tag.split("}")[-1] not in ("r", "fld"):
                        continue
                    t_el = ch_p.find(f"{{{A_NS}}}t")
                    if t_el is None or not (t_el.text or "").strip():
                        continue
                    txt_hex, txt_alpha, eff_pt = resolver.resolve_run_color_and_pt(target_el, p_el, ch_p)
                    # Skip hollow stroke-only WordArt (<a:noFill/> -> alpha 0.0) and intentional watermarks (<a:alpha val<=25000/>)
                    if txt_alpha <= 0.25:
                        p_kept_unhealed = True
                        continue
                    eff_txt_hex = composite_over_hex(txt_hex, eff_bg_hex, txt_alpha) if txt_alpha < 0.92 else txt_hex
                    min_req = 3.1 if eff_pt >= 18.0 else 4.0
                    ratio = wcag_contrast(eff_txt_hex, eff_bg_hex)
                    if ratio >= min_req:
                        p_kept_unhealed = True
                        continue

                    # Preserve metallic/glowing <a:gradFill> display WordArt only if a visible stop meets min_req contrast
                    rpr_chk = ch_p.find(f"{{{A_NS}}}rPr")
                    gf_chk = rpr_chk.find(f"{{{A_NS}}}gradFill") if rpr_chk is not None else None
                    if id(target_el) in ghost_els and gradient_fades(gf_chk, A_NS):
                        # A gradient fading to transparent over a title is a designed ghost / echo word, not
                        # unreadable ink: healing it to a solid fill prints it as a second line over the title.
                        p_kept_unhealed = True
                        continue
                    if gf_chk is not None:
                        max_stop_ratio = 0.0
                        for gs_c in gf_chk.findall(f".//{{{A_NS}}}gs"):
                            c_gs = resolver.resolve_color_container(gs_c)
                            if c_gs is not None and c_gs[1] >= 0.50:
                                max_stop_ratio = max(max_stop_ratio, wcag_contrast(c_gs[0], eff_bg_hex))
                        if max_stop_ratio >= min_req and ratio >= min_req * 0.78:
                            p_kept_unhealed = True
                            continue

                    repair_hex = _choose_healed_ink(eff_bg_hex, eff_pt, dark_heading_hex)
                    rpr_el = ch_p.find(f"{{{A_NS}}}rPr")
                    if rpr_el is None:
                        rpr_el = ET.Element(f"{{{A_NS}}}rPr", lang="zh-CN", dirty="0")
                        ch_p.insert(0, rpr_el)
                    _set_explicit_rpr_srgb(rpr_el, repair_hex)
                    p_healed_hex = repair_hex
                    healed_runs += 1

                if p_healed_hex is not None and not p_kept_unhealed:
                    def_rpr = p_el.find(f"{{{A_NS}}}pPr/{{{A_NS}}}defRPr")
                    if def_rpr is not None and resolver.resolve_rpr_fill(def_rpr) is not None:
                        _set_explicit_rpr_srgb(def_rpr, p_healed_hex)

        elif ln_kind == "tblFrame":
            tbl_el = target_el.find(f".//{{{A_NS}}}tbl")
            if tbl_el is None or raw_box[2] <= 2.0 or raw_box[3] <= 2.0:
                continue
            rows_t = tbl_el.findall(f"{{{A_NS}}}tr")
            gcols_t = tbl_el.findall(f"./{{{A_NS}}}tblGrid/{{{A_NS}}}gridCol")
            n_rows = len(rows_t)
            if n_rows == 0:
                continue
            n_cols = max(len(gcols_t), max((len(r.findall(f"{{{A_NS}}}tc")) for r in rows_t), default=0))
            if n_cols == 0:
                continue

            raw_cw = [
                max(1.0, int(gc.get("w", "0") or 0) / EMU_PER_PT)
                for gc in gcols_t
            ]
            if len(raw_cw) < n_cols:
                fill_w = (raw_box[2] / n_cols) if not raw_cw else (sum(raw_cw) / len(raw_cw))
                raw_cw.extend([max(1.0, fill_w)] * (n_cols - len(raw_cw)))
            sum_cw = max(1.0, sum(raw_cw[:n_cols]))
            col_w_pts = [w * (raw_box[2] / sum_cw) for w in raw_cw[:n_cols]]
            col_x_offs = [0.0]
            for w_c in col_w_pts:
                col_x_offs.append(col_x_offs[-1] + w_c)

            raw_rh = [max(1.0, int(tr.get("h", "0") or 0) / EMU_PER_PT) for tr in rows_t]
            sum_rh = max(1.0, sum(raw_rh))
            row_h_pts = [h * (raw_box[3] / sum_rh) for h in raw_rh]
            row_y_offs = [0.0]
            for h_r in row_h_pts:
                row_y_offs.append(row_y_offs[-1] + h_r)

            for ri, tr_el in enumerate(rows_t):
                tcs_r = tr_el.findall(f"{{{A_NS}}}tc")
                for ci, tc_el in enumerate(tcs_r):
                    if ci >= n_cols:
                        break
                    if tc_el.get("hMerge") in ("1", "true") or tc_el.get("vMerge") in ("1", "true"):
                        continue
                    tc_tb = tc_el.find(f"{{{A_NS}}}txBody")
                    if tc_tb is None or not any((t.text or "").strip() for t in tc_tb.findall(f".//{{{A_NS}}}t")):
                        continue

                    g_span = int(tc_el.get("gridSpan", "1")) if (tc_el.get("gridSpan") or "1").isdigit() else 1
                    r_span = int(tc_el.get("rowSpan", "1")) if (tc_el.get("rowSpan") or "1").isdigit() else 1
                    ci_end = min(n_cols, ci + max(1, g_span))
                    ri_end = min(n_rows, ri + max(1, r_span))
                    cell_box = (
                        round(raw_box[0] + col_x_offs[ci], 2),
                        round(raw_box[1] + row_y_offs[ri], 2),
                        round(max(2.0, col_x_offs[ci_end] - col_x_offs[ci]), 2),
                        round(max(2.0, row_y_offs[ri_end] - row_y_offs[ri]), 2),
                    )
                    cell_fill = resolver.resolve_table_cell_fill(
                        tbl_el, tc_el, ri, ci, n_rows, n_cols, raw_box, cell_box
                    )
                    if cell_fill is not None and cell_fill[1] >= 0.82:
                        eff_cell_bg = cell_fill[0]
                    else:
                        c_ovs: list[tuple[str, float]] = []
                        if cell_fill is not None and cell_fill[1] >= 0.12:
                            c_ovs.append(cell_fill)
                        eff_cell_bg = _resolve_backdrop_below(idx_layer, target_el, cell_box, cell_box, c_ovs)

                    for p_el in tc_tb.findall(f"{{{A_NS}}}p"):
                        p_healed_c: Optional[str] = None
                        p_kept_c = False
                        for ch_p in p_el:
                            if not isinstance(ch_p.tag, str) or ch_p.tag.split("}")[-1] not in ("r", "fld"):
                                continue
                            t_el = ch_p.find(f"{{{A_NS}}}t")
                            if t_el is None or not (t_el.text or "").strip():
                                continue
                            txt_hex, txt_alpha, eff_pt = resolver.resolve_table_run_color_and_pt(
                                tbl_el, tc_el, p_el, ch_p, ri, ci, n_rows, n_cols
                            )
                            if txt_alpha <= 0.25:
                                p_kept_c = True
                                continue
                            eff_txt_hex = composite_over_hex(txt_hex, eff_cell_bg, txt_alpha) if txt_alpha < 0.92 else txt_hex
                            min_req = 3.1 if eff_pt >= 18.0 else 4.0
                            if wcag_contrast(eff_txt_hex, eff_cell_bg) >= min_req:
                                p_kept_c = True
                                continue
                            repair_hex = _choose_healed_ink(eff_cell_bg, eff_pt, dark_heading_hex)
                            rpr_el = ch_p.find(f"{{{A_NS}}}rPr")
                            if rpr_el is None:
                                rpr_el = ET.Element(f"{{{A_NS}}}rPr", lang="zh-CN", dirty="0")
                                ch_p.insert(0, rpr_el)
                            _set_explicit_rpr_srgb(rpr_el, repair_hex)
                            p_healed_c = repair_hex
                            healed_runs += 1
                        if p_healed_c is not None and not p_kept_c:
                            def_rpr = p_el.find(f"{{{A_NS}}}pPr/{{{A_NS}}}defRPr")
                            if def_rpr is not None and resolver.resolve_rpr_fill(def_rpr) is not None:
                                _set_explicit_rpr_srgb(def_rpr, p_healed_c)

    return healed_runs


def _autofit_slide_typography_anti_orphan(
    zmap: dict[str, bytes],
    slide_part: str,
    sl_root: ET._Element,
    sl_rels: ET._Element,
    slide_size_pt: tuple[float, float],
) -> int:
    """Prevent 1..2-char trailing orphan wraps (`CONTE/NT`, `代`, `键`) and clip truncation across all horizontal `<p:sp>` boxes."""
    sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if sp_tree is None:
        return 0
    resolver = _SlideCascadeResolver(zmap, slide_part, sl_root, sl_rels)
    sw_pt, sh_pt = max(1.0, float(slide_size_pt[0])), max(1.0, float(slide_size_pt[1]))
    slide_area = sw_pt * sh_pt
    all_items = list(_iter_tree_world(sp_tree))
    adjusted_shapes = 0

    def _measure_para_lines(sp_el: ET._Element, p_el: ET._Element) -> tuple[list[float], float, bool]:
        lines_w: list[float] = []
        cur_w = 0.0
        has_seg = False
        has_br = False
        max_pt_p = 0.0
        for ch_p in p_el:
            if not isinstance(ch_p.tag, str):
                continue
            ln_c = ch_p.tag.split("}")[-1]
            if ln_c == "br":
                has_br = True
                lines_w.append(cur_w)
                cur_w = 0.0
                has_seg = False
            elif ln_c in ("r", "fld"):
                t_el = ch_p.find(f"{{{A_NS}}}t")
                raw_s = (t_el.text or "") if t_el is not None else ""
                if not raw_s:
                    continue
                _hx, _al, r_pt = resolver.resolve_run_color_and_pt(sp_el, p_el, ch_p)
                max_pt_p = max(max_pt_p, r_pt)
                rpr = ch_p.find(f"{{{A_NS}}}rPr")
                is_b = bool(rpr is not None and rpr.get("b") in ("1", "true"))
                spc_h = float(int(rpr.get("spc", "0"))) if (rpr is not None and (rpr.get("spc") or "0").lstrip("-").isdigit()) else 0.0
                ea_el = rpr.find(f"{{{A_NS}}}ea") if rpr is not None else None
                lat_el = rpr.find(f"{{{A_NS}}}latin") if rpr is not None else None
                fn_nm = (
                    (lat_el.get("typeface") if lat_el is not None and lat_el.get("typeface") else "")
                    or (ea_el.get("typeface") if ea_el is not None and ea_el.get("typeface") else "")
                )
                parts_nl = raw_s.split("\n")
                if len(parts_nl) > 1:
                    has_br = True
                for idx_nl, seg_s in enumerate(parts_nl):
                    if idx_nl > 0:
                        lines_w.append(cur_w)
                        cur_w = 0.0
                    if seg_s:
                        has_seg = True
                        cur_w += _estimate_line_visual_width_pt(
                            seg_s, r_pt, is_bold=is_b, spc_hundredths=spc_h, font_name=fn_nm
                        )
        if has_seg or not lines_w:
            lines_w.append(cur_w)
        return lines_w, (max_pt_p if max_pt_p > 0.0 else 14.0), has_br

    def _scale_sp_runs(sp_el: ET._Element, scale: float, *, tighten_positive_spc: bool = False) -> None:
        tx_b = sp_el.find(f"{{{P_NS}}}txBody")
        if tx_b is None:
            return
        for p_el in tx_b.findall(f"{{{A_NS}}}p"):
            for ch_p in p_el:
                if not isinstance(ch_p.tag, str) or ch_p.tag.split("}")[-1] not in ("r", "fld"):
                    continue
                t_el = ch_p.find(f"{{{A_NS}}}t")
                if t_el is None or not (t_el.text or ""):
                    continue
                _hx, _al, orig_pt = resolver.resolve_run_color_and_pt(sp_el, p_el, ch_p)
                rpr = ch_p.find(f"{{{A_NS}}}rPr")
                if rpr is None:
                    rpr = ET.Element(f"{{{A_NS}}}rPr", lang="zh-CN", dirty="0")
                    ch_p.insert(0, rpr)
                floor_pt = min(orig_pt, 9.5)
                new_pt = max(floor_pt, math.floor(orig_pt * scale * 2.0) / 2.0)
                if new_pt >= orig_pt and orig_pt > floor_pt and scale < 0.995:
                    new_pt = max(floor_pt, orig_pt - 0.5)
                rpr.set("sz", str(int(round(new_pt * 100))))
                if tighten_positive_spc and (rpr.get("spc") or "0").lstrip("-").isdigit():
                    cur_spc = int(rpr.get("spc", "0"))
                    if cur_spc > 0:
                        rpr.set("spc", str(int(round(cur_spc * max(0.35, scale * 0.65)))))
            for aux_rpr in (
                p_el.find(f"{{{A_NS}}}pPr/{{{A_NS}}}defRPr"),
                p_el.find(f"{{{A_NS}}}endParaRPr"),
            ):
                if aux_rpr is not None and (aux_rpr.get("sz") or "").isdigit() and int(aux_rpr.get("sz", "0")) > 0:
                    a_orig = int(aux_rpr.get("sz", "1400")) / 100.0
                    a_floor = min(a_orig, 9.5)
                    a_new = max(a_floor, math.floor(a_orig * scale * 2.0) / 2.0)
                    aux_rpr.set("sz", str(int(round(a_new * 100))))

    for ln_k, sp_el, bx in all_items:
        if ln_k != "sp":
            continue
        tx0, ty0, tw0, th0 = bx
        if tw0 <= 10.0 or th0 <= 6.0:
            continue
        cnv = sp_el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
        nm = (cnv.get("name") or "") if cnv is not None else ""
        if nm.startswith("openppt_"):
            continue
        xf_sp = sp_el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
        if xf_sp is None:
            continue
        rot_s = xf_sp.get("rot") or "0"
        if rot_s.lstrip("-").isdigit() and abs(int(rot_s)) > 180000:
            continue

        tx_body = sp_el.find(f"{{{P_NS}}}txBody")
        if tx_body is None:
            continue
        body_pr = tx_body.find(f"{{{A_NS}}}bodyPr")
        if body_pr is not None:
            if (body_pr.get("vert") or "horz") not in ("horz", ""):
                continue
            if body_pr.get("horzOverflow") == "clip":
                body_pr.attrib.pop("horzOverflow", None)
            if body_pr.get("vertOverflow") in ("clip", "ellipsis"):
                body_pr.attrib.pop("vertOverflow", None)

        non_empty_ps = [
            p for p in tx_body.findall(f"{{{A_NS}}}p")
            if "".join(t.text or "" for t in p.findall(f".//{{{A_NS}}}t")).strip()
        ]
        if not non_empty_ps:
            continue

        raw_l = body_pr.get("lIns") if body_pr is not None else None
        raw_r = body_pr.get("rIns") if body_pr is not None else None
        l_ins_pt = (int(raw_l) / EMU_PER_PT) if (raw_l is not None and raw_l.lstrip("-").isdigit()) else 7.2
        r_ins_pt = (int(raw_r) / EMU_PER_PT) if (raw_r is not None and raw_r.lstrip("-").isdigit()) else 7.2
        avail_w = max(6.0, tw0 - l_ins_pt - r_ins_pt)

        p_metrics = [_measure_para_lines(sp_el, p_i) for p_i in non_empty_ps]
        max_pt = max((m[1] for m in p_metrics), default=14.0)
        if max_pt < 9.5:
            continue

        p0_txt = "".join(t.text or "" for t in non_empty_ps[0].findall(f".//{{{A_NS}}}t")).strip()
        is_single_line_cand = (
            len(non_empty_ps) == 1
            and not p_metrics[0][2]
            and len(p_metrics[0][0]) == 1
            and (
                (body_pr is not None and body_pr.get("wrap") == "none")
                or th0 <= max_pt * 2.45
                or (cjk_units(p0_txt) <= 10.0 and th0 <= max(54.0, max_pt * 2.85))
            )
        )

        c_nv_sp = sp_el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvSpPr")
        if c_nv_sp is None:
            c_nv_sp = sp_el.find(f"{{{P_NS}}}cNvSpPr")
        is_txbox = bool(c_nv_sp is not None and c_nv_sp.get("txBox") in ("1", "true"))
        p0_pr = non_empty_ps[0].find(f"{{{A_NS}}}pPr")
        eff_algn = (p0_pr.get("algn") if p0_pr is not None else None) or None

        if is_single_line_cand:
            needed_w = p_metrics[0][0][0]
            ov_ratio = needed_w / max(1.0, avail_w)
            if 1.0 < ov_ratio <= 1.38:
                changed_this = False
                # 1) Compute collision-free horizontal margin on the slide (up to 12% widening)
                left_lim = 12.0
                right_lim = sw_pt - 12.0
                tx1 = tx0 + tw0
                ty1 = ty0 + th0
                anc_and_self = set(sp_el.iterancestors()) | {sp_el}
                for o_ln, o_el, (ox0, oy0, ow0, oh0) in all_items:
                    if o_el in anc_and_self or ow0 <= 2.0 or oh0 <= 2.0:
                        continue
                    if sp_el in set(o_el.iterancestors()):
                        continue
                    o_area = ow0 * oh0
                    if o_area >= 0.38 * slide_area:
                        continue
                    v_ov = min(ty1, oy0 + oh0) - max(ty0, oy0)
                    if v_ov <= 1.0:
                        continue
                    ox1 = ox0 + ow0
                    # Enclosing card/pill frame: stay inside its walls by >= 3pt
                    if ox0 <= tx0 + 1.5 and ox1 >= tx1 - 1.5 and oh0 >= th0 * 0.85:
                        left_lim = max(left_lim, ox0 + 3.0)
                        right_lim = min(right_lim, ox1 - 3.0)
                    elif ox0 >= tx1 - 2.0:
                        right_lim = min(right_lim, ox0 - 5.0)
                    elif ox1 <= tx0 + 2.0:
                        left_lim = max(left_lim, ox1 + 5.0)

                if eff_algn == "ctr":
                    free_w = 2.0 * min(max(0.0, tx0 - left_lim), max(0.0, right_lim - tx1))
                elif eff_algn == "r":
                    free_w = max(0.0, tx0 - left_lim)
                else:
                    free_w = max(0.0, right_lim - tx1)
                max_widen = min(tw0 * 0.12, free_w)

                # Balance slight widening (up to 12%) with proportional sz step-down (up to 18%, floor 9.5pt)
                gap_w = needed_w * 1.02 - avail_w
                if max_widen >= 1.0 and gap_w > 0.5:
                    # Use full max_widen when 18% font shrink alone wouldn't suffice, else split gently 50/50
                    want_widen = gap_w if (needed_w * 0.82 > avail_w) else (gap_w * 0.50)
                    grow_w = round(min(max_widen, max(1.0, want_widen)), 2)
                    dx_w = round(-grow_w * 0.5, 2) if eff_algn == "ctr" else (round(-grow_w, 2) if eff_algn == "r" else 0.0)
                    _shift_shape_world_pt(sp_el, dx=dx_w, dw=grow_w)
                    tx0 += dx_w
                    tw0 += grow_w
                    avail_w += grow_w
                    changed_this = True

                # Trim excessive horizontal insets only if 18% sz shrink still needs margin relief
                if body_pr is not None and (needed_w * 0.82) > avail_w and (l_ins_pt + r_ins_pt) > 4.0:
                    new_l = min(l_ins_pt, 2.0)
                    new_r = min(r_ins_pt, 2.0)
                    body_pr.set("lIns", str(int(round(new_l * EMU_PER_PT))))
                    body_pr.set("rIns", str(int(round(new_r * EMU_PER_PT))))
                    avail_w = max(6.0, tw0 - new_l - new_r)
                    changed_this = True

                if needed_w > avail_w * 0.99:
                    req_scale = (avail_w * 0.98) / max(1.0, needed_w)
                    eff_scale = max(0.82, min(0.99, req_scale))
                    _scale_sp_runs(sp_el, eff_scale, tighten_positive_spc=True)
                    changed_this = True

                re_lines, _re_pt, _re_br = _measure_para_lines(sp_el, non_empty_ps[0])
                final_w = re_lines[0] if re_lines else needed_w
                has_horiz_neighbor = (right_lim < sw_pt - 16.0) or (left_lim > 16.0)
                if body_pr is not None and final_w <= avail_w * 1.01:
                    if is_txbox or has_horiz_neighbor or eff_algn in ("ctr", "r", "dist", "just"):
                        body_pr.set("wrap", "square")
                    else:
                        sp_af = body_pr.find(f"{{{A_NS}}}spAutoFit")
                        if sp_af is not None:
                            body_pr.remove(sp_af)
                        body_pr.set("wrap", "none")
                if changed_this:
                    adjusted_shapes += 1
        else:
            # Multi-line body/subtitle box: eliminate 1-2 char orphan tail on line k+1 (k in 1..2) via <=18% sz step-down
            best_needed_scale = 1.0
            for lines_w, p_max_pt, _h_br in p_metrics:
                for lw in lines_w:
                    if lw <= avail_w:
                        continue
                    for k_full in (1, 2):
                        rem_w = lw - k_full * avail_w
                        max_orphan_w = min(avail_w * 0.28, p_max_pt * 1.80)
                        if 0.0 < rem_w <= max_orphan_w:
                            cand_sc = (k_full * avail_w * 0.98) / max(1.0, lw)
                            if cand_sc >= 0.82:
                                best_needed_scale = min(best_needed_scale, cand_sc)
                            break
            if best_needed_scale < 0.995:
                _scale_sp_runs(sp_el, max(0.82, best_needed_scale), tighten_positive_spc=False)
                adjusted_shapes += 1

    return adjusted_shapes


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


_TOP_LEVEL_SPEC_ALIASES: dict[str, str] = {
    "slide_specs": "slides",
    "pages": "slides",
}

_VALID_REWRITE_TOP_KEYS: frozenset[str] = frozenset({
    "font_profile",
    "contract",
    "extra_forbidden",
    "required_visuals",
    "sync_groups",
    "slides",
    "palette",
    "style",
    "mode",
    "title",
    "out_pptx",
    "emblem",
    "custom_user_template",
    "scrub_master_watermarks",
    "strip_corner_logos",
    "allow_visual_warnings",
    "meta",
    "_comment",
    "notes",
    # spec builder (chapter numbering / must-fill markers)
    "numbering",
    "must_fill_sync",
})

_SLIDE_LEVEL_SPEC_ALIASES: dict[str, str] = {
    "text_slots": "slots",
    "texts": "slots",
    "content": "slots",
    "images": "pics",
    "pictures": "pics",
    "replace_pics": "pics",
    "visuals": "pics",
    "remove_slots": "hide_slots",
    "remove_pics": "hide_pics",
    "remove_charts": "hide_charts",
    "remove_tables": "hide_tables",
}

_VALID_REWRITE_SLIDE_KEYS: frozenset[str] = frozenset({
    "slide",
    "_scene",
    "_comment",
    "notes",
    "slots",
    "hide_slots",
    "charts",
    "hide_charts",
    "tables",
    "hide_tables",
    "pics",
    "pic_guide",
    "hide_pics",
    "overlays",
    "table_styles",
    "unplaced",
    # spec builder: elastic TOC plan, chapter of the page, must-fill slot list
    "drop_entries",
    "chapter",
    "must_fill",
    # the page's full one-sentence conclusion when its header title slot is short (see rewriter.headline)
    "headline",
    # gate only (critic.gate_round4 template_sample_image_kept): template pictures kept on purpose
    "keep_pics",
})

_SLIDE_KEY_PARSE_RE = re.compile(r"^(?:s|slide|p|page)?[_\-\s]*0*([1-9]\d*)$", re.IGNORECASE)
_CANON_SLOT_ID_RE = re.compile(r"^s\d+_t\d+$", re.IGNORECASE)
_ALIAS_SLOT_IDX_RE = re.compile(r"^(?:slot[_\-\s]*|s)?0*(\d+)$", re.IGNORECASE)
_ALIAS_PIC_IDX_RE = re.compile(r"^(?:pic|picture|img|image|p)?[_\-\s]*0*(\d+)$", re.IGNORECASE)
_ALIAS_CHART_IDX_RE = re.compile(r"^(?:chart|ch|c)?[_\-\s]*0*(\d+)$", re.IGNORECASE)
_ALIAS_TABLE_IDX_RE = re.compile(r"^(?:table|tbl|t)?[_\-\s]*0*(\d+)$", re.IGNORECASE)
_PIC_PLACEHOLDER_SRC_RE = re.compile(r"^<(?:FILL|TODO|PLACEHOLDER|IMAGE)[^>]*>$", re.IGNORECASE)


def _normalize_slot_key_token(raw_k: Any) -> str:
    s = str(raw_k).strip()
    if _CANON_SLOT_ID_RE.fullmatch(s):
        return s.lower()
    m = _ALIAS_SLOT_IDX_RE.fullmatch(s)
    if m:
        return str(int(m.group(1)))
    return s


def _normalize_nonneg_index_token(raw_k: Any, pattern: re.Pattern[str], label: str, slide_key: str) -> str:
    s = str(raw_k).strip()
    m = pattern.fullmatch(s)
    if not m:
        raise ValueError(f"Invalid {label} index key {raw_k!r} on slide {slide_key} in rewrite_spec.")
    return str(int(m.group(1)))


def normalize_rewrite_spec(raw_spec: dict[str, Any]) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """Normalize common weak-LLM aliases in `rewrite_spec` and fail fast on unknown schema keys."""
    if not isinstance(raw_spec, dict):
        raise ValueError(f"rewrite_spec must be a JSON object/dict, got {type(raw_spec).__name__}.")

    warnings: list[dict[str, Any]] = []
    norm_top: dict[str, Any] = {}
    for raw_tk, raw_tv in raw_spec.items():
        tk_str = str(raw_tk).strip()
        canon_tk = _TOP_LEVEL_SPEC_ALIASES.get(tk_str.lower(), tk_str)
        if canon_tk not in _VALID_REWRITE_TOP_KEYS and not canon_tk.startswith("_"):
            valid_list = ", ".join(sorted(_VALID_REWRITE_TOP_KEYS))
            raise ValueError(
                f"Unknown top-level key {raw_tk!r} in rewrite_spec. Valid top-level schema keys: [{valid_list}]"
            )
        if canon_tk in norm_top and isinstance(norm_top[canon_tk], dict) and isinstance(raw_tv, dict):
            merged_d = dict(norm_top[canon_tk])
            merged_d.update(raw_tv)
            norm_top[canon_tk] = merged_d
        else:
            norm_top[canon_tk] = copy.deepcopy(raw_tv)

    raw_slides = norm_top.get("slides")
    if raw_slides is not None:
        if not isinstance(raw_slides, (dict, list)):
            raise ValueError(f"'slides' in rewrite_spec must be a dict or list, got {type(raw_slides).__name__}.")
        slide_pairs: list[tuple[Any, Any]] = []
        if isinstance(raw_slides, dict):
            slide_pairs = list(raw_slides.items())
        else:
            for idx_item, item in enumerate(raw_slides, start=1):
                if not isinstance(item, dict):
                    raise ValueError(f"Slide entry #{idx_item} in 'slides' list must be a dict.")
                sk_raw = item.get("slide", idx_item)
                slide_pairs.append((sk_raw, item))

        norm_slides: dict[str, dict[str, Any]] = {}
        for raw_sk, raw_sv in slide_pairs:
            sk_s = str(raw_sk).strip()
            m_sk = _SLIDE_KEY_PARSE_RE.fullmatch(sk_s)
            if not m_sk:
                raise ValueError(
                    f"Invalid slide key {raw_sk!r} in rewrite_spec['slides']; expected 1-based slide number or 'S01'/'slide_1'."
                )
            s_key = str(int(m_sk.group(1)))
            if not isinstance(raw_sv, dict):
                raise ValueError(f"Slide {s_key} specification must be a dict, got {type(raw_sv).__name__}.")

            norm_sl: dict[str, Any] = dict(norm_slides.get(s_key) or {})
            for raw_fk, raw_fv in raw_sv.items():
                fk_str = str(raw_fk).strip()
                canon_fk = _SLIDE_LEVEL_SPEC_ALIASES.get(fk_str.lower(), fk_str)
                # "_"-prefixed keys are notes (the spec builder writes _scene, _toc, _chapter, _must_fill ...).
                if canon_fk not in _VALID_REWRITE_SLIDE_KEYS and not canon_fk.startswith("_"):
                    valid_sl_list = ", ".join(sorted(_VALID_REWRITE_SLIDE_KEYS - {"slide"}))
                    raise ValueError(
                        f"Unknown key {raw_fk!r} on slide {s_key} in rewrite_spec. "
                        f"Valid slide schema keys: [{valid_sl_list}]"
                    )
                if canon_fk == "slide":
                    continue
                if canon_fk in norm_sl and isinstance(norm_sl[canon_fk], dict) and isinstance(raw_fv, dict):
                    merged_f = dict(norm_sl[canon_fk])
                    merged_f.update(raw_fv)
                    norm_sl[canon_fk] = merged_f
                elif canon_fk in norm_sl and isinstance(norm_sl[canon_fk], list) and isinstance(raw_fv, list):
                    norm_sl[canon_fk] = list(norm_sl[canon_fk]) + list(raw_fv)
                else:
                    norm_sl[canon_fk] = copy.deepcopy(raw_fv)

            # Normalize "slots"
            if "slots" in norm_sl and norm_sl["slots"] is not None:
                raw_slots_obj = norm_sl["slots"]
                if isinstance(raw_slots_obj, list):
                    raw_slots_iter = [(str(i_sl), v_sl) for i_sl, v_sl in enumerate(raw_slots_obj)]
                elif isinstance(raw_slots_obj, dict):
                    raw_slots_iter = list(raw_slots_obj.items())
                else:
                    raise ValueError(f"'slots' on slide {s_key} must be a dict or list.")
                norm_slots_map: dict[str, Any] = {}
                for sl_k, sl_v in raw_slots_iter:
                    nk = _normalize_slot_key_token(sl_k)
                    if isinstance(sl_v, dict):
                        sl_v_copy = dict(sl_v)
                        if "t" not in sl_v_copy and "text" in sl_v_copy:
                            sl_v_copy["t"] = sl_v_copy.pop("text")
                        norm_slots_map[nk] = sl_v_copy
                    else:
                        norm_slots_map[nk] = sl_v
                norm_sl["slots"] = norm_slots_map

            # Normalize "hide_slots"
            if "hide_slots" in norm_sl and norm_sl["hide_slots"] is not None:
                norm_sl["hide_slots"] = [_normalize_slot_key_token(x) for x in (norm_sl["hide_slots"] or [])]

            # Normalize "pics"
            placeholder_hidden_pics: list[int] = []
            if "pics" in norm_sl and norm_sl["pics"] is not None:
                raw_pics_obj = norm_sl["pics"]
                if isinstance(raw_pics_obj, list):
                    raw_pics_iter = [(str(i_p), v_p) for i_p, v_p in enumerate(raw_pics_obj)]
                elif isinstance(raw_pics_obj, dict):
                    raw_pics_iter = list(raw_pics_obj.items())
                else:
                    raise ValueError(f"'pics' on slide {s_key} must be a dict or list.")
                norm_pics_map: dict[str, Any] = {}
                for pk_raw, pv_raw in raw_pics_iter:
                    pk_norm = _normalize_nonneg_index_token(pk_raw, _ALIAS_PIC_IDX_RE, "picture", s_key)
                    if pv_raw is None:
                        continue
                    if isinstance(pv_raw, (str, Path)):
                        pv_dict: dict[str, Any] = {"src": str(pv_raw)}
                    elif isinstance(pv_raw, dict):
                        pv_dict = dict(pv_raw)
                        if "src" not in pv_dict:
                            for src_alias in ("path", "image", "file", "url", "img"):
                                if src_alias in pv_dict:
                                    pv_dict["src"] = pv_dict.pop(src_alias)
                                    break
                    else:
                        raise ValueError(
                            f"Picture entry {pk_raw!r} on slide {s_key} must be a path string or dict."
                        )

                    if not pv_dict.get("hide"):
                        src_s = str(pv_dict.get("src") or "").strip()
                        if (
                            not src_s
                            or _PIC_PLACEHOLDER_SRC_RE.fullmatch(src_s)
                            or "<FILL_IMAGE_PATH" in src_s
                        ):
                            # An unfilled picture slot would ship the template's own sample photo: hide it and say
                            # exactly how to fill it instead.
                            placeholder_hidden_pics.append(int(pk_norm))
                            warnings.append({
                                "slide": int(s_key),
                                "pic_idx": int(pk_norm),
                                "type": "ignored_unreplaced_pic_placeholder",
                                "action": "hidden",
                                "src": src_s,
                                "detail": (
                                    f"第{s_key}页 pic {pk_norm} 还是占位 {src_s!r}，没有图：已自动隐藏这个图位（模板样图不会留在成品里）。"
                                    f"要放图就把 slides.{s_key}.pics.{pk_norm}.src 改成真实图片路径；"
                                    f"不放图就把 {pk_norm} 写进本页 hide_pics、删掉这条 pics"
                                ),
                            })
                            continue
                    norm_pics_map[pk_norm] = pv_dict
                norm_sl["pics"] = norm_pics_map

            # Normalize "hide_pics", "hide_charts", "hide_tables"
            if "hide_pics" in norm_sl and norm_sl["hide_pics"] is not None:
                norm_sl["hide_pics"] = [
                    int(_normalize_nonneg_index_token(x, _ALIAS_PIC_IDX_RE, "hide_pics", s_key))
                    for x in (norm_sl["hide_pics"] or [])
                ]
            if placeholder_hidden_pics:
                # Merged into hide_pics after the template defaults are inherited (an explicit hide_pics here would
                # block that inheritance).
                norm_sl["_placeholder_hide_pics"] = placeholder_hidden_pics
            if "hide_charts" in norm_sl and norm_sl["hide_charts"] is not None:
                norm_sl["hide_charts"] = [
                    int(_normalize_nonneg_index_token(x, _ALIAS_CHART_IDX_RE, "hide_charts", s_key))
                    for x in (norm_sl["hide_charts"] or [])
                ]
            if "hide_tables" in norm_sl and norm_sl["hide_tables"] is not None:
                norm_sl["hide_tables"] = [
                    int(_normalize_nonneg_index_token(x, _ALIAS_TABLE_IDX_RE, "hide_tables", s_key))
                    for x in (norm_sl["hide_tables"] or [])
                ]

            # Normalize "charts" & "tables" index keys
            if "charts" in norm_sl and isinstance(norm_sl["charts"], dict):
                norm_sl["charts"] = {
                    _normalize_nonneg_index_token(ck, _ALIAS_CHART_IDX_RE, "chart", s_key): cv
                    for ck, cv in norm_sl["charts"].items()
                }
            if "tables" in norm_sl and isinstance(norm_sl["tables"], dict):
                norm_sl["tables"] = {
                    _normalize_nonneg_index_token(tk, _ALIAS_TABLE_IDX_RE, "table", s_key): tv
                    for tk, tv in norm_sl["tables"].items()
                }

            norm_slides[s_key] = norm_sl
        norm_top["slides"] = norm_slides

    return norm_top, warnings


_ZH_NUMERALS_1_TO_12: tuple[str, ...] = (
    "一", "二", "三", "四", "五", "六", "七", "八", "九", "十", "十一", "十二"
)
_ZH_CAP_NUMERALS_1_TO_12: tuple[str, ...] = (
    "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖", "拾", "拾壹", "拾贰"
)
_ZH_NUM_TO_INT: dict[str, int] = {tok: i + 1 for i, tok in enumerate(_ZH_NUMERALS_1_TO_12)}
_ZH_CAP_TO_INT: dict[str, int] = {tok: i + 1 for i, tok in enumerate(_ZH_CAP_NUMERALS_1_TO_12)}
_PURE_ASCII_ORDINAL_RE = re.compile(
    r"^(?P<pre>(?:PART|CHAPTER|CH|SEC|SECTION|NO\.?|STEP)?[\s./_-]*)(?P<num>0?[1-9]|1[0-9]|20)(?P<suf>[.\s/_-]*)$",
    re.IGNORECASE,
)
_PURE_ZH_CHAPTER_RE = re.compile(
    r"^第\s*(?P<num>0?[1-9]|1[0-2]|[一二三四五六七八九十]{1,2}|[壹贰叁肆伍陆柒捌玖拾]{1,2})\s*(?P<unit>[章节部分篇])$"
)
_LEADING_CHAPTER_PREFIX_STRIP_RE = re.compile(
    r"^(?:"
    r"第\s*(?:0?[1-9]|1[0-2]|[一二三四五六七八九十]{1,2})\s*[章节部分篇][:：、.\s\-]*"
    r"|(?:[一二三四五六七八九十]{1,2})[、.．:：\s]+"
    r"|(?:PART|CHAPTER|CH|SEC|SECTION)\s*(?:0?[1-9]|1[0-2])[:：、.\s\-]+"
    r"|(?:0[1-9]|1[0-2]|[1-9])(?:[、.．:：\-]+\s*|\s+)"
    r")",
    re.IGNORECASE,
)
_TOC_FIXED_HEADER_NORMS: frozenset[str] = frozenset({
    "目", "录", "目录", "汇报目录", "目录导航", "提纲", "汇报提纲", "导航",
    "CONTENT", "CONTENTS", "CATALOG", "INDEX", "TABLEOFCONTENTS",
})


def _parse_pure_chapter_ordinal(text: str) -> Optional[int]:
    cleaned = re.sub(r"\s+", " ", str(text or "")).strip()
    if not cleaned:
        return None
    if cleaned in _ZH_NUM_TO_INT:
        return _ZH_NUM_TO_INT[cleaned]
    if cleaned in _ZH_CAP_TO_INT:
        return _ZH_CAP_TO_INT[cleaned]
    m_zh = _PURE_ZH_CHAPTER_RE.fullmatch(cleaned)
    if m_zh:
        n_tok = m_zh.group("num")
        if n_tok.isdigit():
            return int(n_tok)
        return _ZH_NUM_TO_INT.get(n_tok) or _ZH_CAP_TO_INT.get(n_tok)
    m_as = _PURE_ASCII_ORDINAL_RE.fullmatch(cleaned)
    if m_as:
        pre_clean = re.sub(r"[\s./_-]+", "", m_as.group("pre") or "").upper()
        if pre_clean in ("", "PART", "CHAPTER", "CH", "SEC", "SECTION", "NO", "STEP"):
            return int(m_as.group("num"))
    return None


def _format_pure_chapter_ordinal(seed_text: str, seq_idx: int) -> str:
    cleaned = re.sub(r"\s+", " ", str(seed_text or "")).strip()
    if cleaned in _ZH_NUM_TO_INT and 1 <= seq_idx <= len(_ZH_NUMERALS_1_TO_12):
        return _ZH_NUMERALS_1_TO_12[seq_idx - 1]
    if cleaned in _ZH_CAP_TO_INT and 1 <= seq_idx <= len(_ZH_CAP_NUMERALS_1_TO_12):
        return _ZH_CAP_NUMERALS_1_TO_12[seq_idx - 1]
    m_zh = _PURE_ZH_CHAPTER_RE.fullmatch(cleaned)
    if m_zh:
        n_tok = m_zh.group("num")
        unit = m_zh.group("unit")
        if n_tok.isdigit():
            zp = len(n_tok) >= 2 and n_tok.startswith("0")
            num_out = f"{seq_idx:0{len(n_tok)}d}" if zp else str(seq_idx)
        elif n_tok in _ZH_CAP_TO_INT:
            num_out = _ZH_CAP_NUMERALS_1_TO_12[seq_idx - 1] if 1 <= seq_idx <= len(_ZH_CAP_NUMERALS_1_TO_12) else str(seq_idx)
        else:
            num_out = _ZH_NUMERALS_1_TO_12[seq_idx - 1] if 1 <= seq_idx <= len(_ZH_NUMERALS_1_TO_12) else str(seq_idx)
        return f"第{num_out}{unit}"
    m_as = _PURE_ASCII_ORDINAL_RE.fullmatch(cleaned)
    if m_as:
        pre = m_as.group("pre")
        num_s = m_as.group("num")
        suf = m_as.group("suf")
        zp = len(num_s) >= 2 and num_s.startswith("0")
        num_out = f"{seq_idx:0{len(num_s)}d}" if zp else str(seq_idx)
        return f"{pre}{num_out}{suf}"
    return f"{seq_idx:02d}"


def _strip_redundant_chapter_prefix(title_text: str) -> str:
    s = re.sub(r"\s+", " ", str(title_text or "")).strip()
    stripped = _LEADING_CHAPTER_PREFIX_STRIP_RE.sub("", s, count=1).strip()
    return stripped if len(stripped) >= 2 else s


def _heal_chapter_sequence_and_dividers(
    per_slide_specs: dict[int, dict[str, Any]],
    c_data: dict[str, Any],
    slide_size_pt: tuple[float, float],
) -> dict[str, int]:
    """Deterministically enforce monotonic TOC & section_divider ordinals and TOC-to-divider title fallback."""
    healed = {"toc_ordinals_healed": 0, "divider_ordinals_healed": 0, "divider_titles_healed": 0}
    slides_c = c_data.get("slides") or []
    if not slides_c:
        return healed
    sw_pt, sh_pt = max(1.0, float(slide_size_pt[0])), max(1.0, float(slide_size_pt[1]))
    total_slides = len(slides_c)

    c_slides_map: dict[int, dict[str, Any]] = {
        int(sl["slide"]): sl for sl in slides_c if isinstance(sl, dict) and "slide" in sl
    }
    scene_by_no: dict[int, str] = {
        int(it["slide"]): str(it.get("target_scene") or "").strip()
        for it in (c_data.get("slide_scenes") or [])
        if isinstance(it, dict) and "slide" in it
    }
    for s_no, sl_sp in per_slide_specs.items():
        if not scene_by_no.get(s_no) and isinstance(sl_sp, dict) and sl_sp.get("_scene"):
            sc_tok = str(sl_sp.get("_scene") or "").split("|", 1)[0].strip()
            if sc_tok:
                scene_by_no[s_no] = sc_tok

    # Fallback structural TOC slide detection when slide_scenes did not explicitly tag toc
    if "toc" not in scene_by_no.values():
        for s_no in sorted(c_slides_map):
            if s_no in (1, total_slides) or scene_by_no.get(s_no) in ("cover", "section_divider", "closing"):
                continue
            sl_c = c_slides_map[s_no]
            if (sl_c.get("charts") or []) or (sl_c.get("tables") or []):
                continue
            comp_tokens = {
                re.sub(r"\s+", "", str(st.get("text") or "")).upper()
                for st in (sl_c.get("slots") or [])
            }
            if (comp_tokens & {"目录", "汇报目录", "目录导航", "CONTENTS", "CONTENT", "CATALOG"}) or (
                "目" in comp_tokens and "录" in comp_tokens
            ):
                scene_by_no[s_no] = "toc"
                break

    def _is_footer_or_off_slot(slot_m: dict[str, Any]) -> bool:
        if str(slot_m.get("role_hint") or "") == "footer":
            return True
        bx = slot_m.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
        x, y, w, h = float(bx[0]), float(bx[1]), float(bx[2]), float(bx[3])
        if x >= sw_pt - 2.0 or y >= sh_pt - 2.0 or (x + w) <= 2.0 or (y + h) <= 2.0:
            return True
        mp = float(slot_m.get("max_pt") or 14.0)
        if y >= sh_pt * 0.89 and mp <= 13.5 and (x >= sw_pt * 0.84 or x <= sw_pt * 0.12 or abs((x + w * 0.5) - sw_pt * 0.5) <= 36.0):
            return True
        return False

    def _lookup_slot_state(s_no: int, sid: str, idx: int, orig_text: str) -> tuple[Any, str, bool, bool]:
        """Return `(raw_val, clean_effective_text, is_hidden, was_user_customized)`."""
        sl_sp = per_slide_specs.get(s_no) or {}
        hide_set = {str(x) for x in (sl_sp.get("hide_slots") or [])}
        slots_d = sl_sp.get("slots") or {}
        has_sid = sid in slots_d
        raw_v = slots_d[sid] if has_sid else slots_d.get(str(idx))
        if sid in hide_set or str(idx) in hide_set:
            return (raw_v, "", True, False)
        if isinstance(raw_v, dict) and raw_v.get("hide"):
            return (raw_v, "", True, False)
        if raw_v == "":
            return (raw_v, "", True, False)
        if raw_v is None:
            return (None, re.sub(r"\s+", " ", orig_text).strip(), False, False)
        t_part = raw_v.get("t") if isinstance(raw_v, dict) else raw_v
        if isinstance(t_part, list):
            t_raw_s = " ".join(str(x) for x in t_part)
        else:
            t_raw_s = str(t_part or "")
        stripped_s = re.sub(r"\s+", " ", str(strip_slot_template_prefix(t_raw_s))).strip()
        orig_clean = re.sub(r"\s+", " ", orig_text).strip()
        had_bracket_stub = t_raw_s.lstrip().startswith("[")
        # A spec-builder must-fill marker ("<必填：…>") left in place is not the filler's own text either.
        is_forb = MUST_FILL_MARK in stripped_s or any(pat.lower() in stripped_s.lower() for pat in FORBIDDEN_PATTERNS)
        was_custom = bool(
            stripped_s
            and not is_forb
            and (not had_bracket_stub or (stripped_s != orig_clean))
        )
        return (raw_v, stripped_s, False, was_custom)

    def _write_healed_slot(s_no: int, sid: str, idx: int, new_text: str) -> None:
        sl_sp = per_slide_specs.setdefault(s_no, {})
        slots_d = sl_sp.setdefault("slots", {})
        existing_key = sid if (sid in slots_d or str(idx) not in slots_d) else str(idx)
        cur_v = slots_d.get(existing_key)
        if isinstance(cur_v, dict):
            upd = dict(cur_v)
            upd.pop("hide", None)
            upd["t"] = new_text
            slots_d[existing_key] = upd
        else:
            slots_d[existing_key] = new_text
        if "hide_slots" in sl_sp and isinstance(sl_sp["hide_slots"], list):
            sl_sp["hide_slots"] = [x for x in sl_sp["hide_slots"] if str(x) not in (sid, str(idx))]

    # Step 1: Process TOC slide(s) — renumber visible ordinal badges 1..K & harvest TOC chapter titles
    toc_slides = sorted(s_no for s_no, sc in scene_by_no.items() if sc == "toc" and s_no in c_slides_map)
    toc_titles: list[tuple[str, bool]] = []  # (clean_title, was_user_customized)
    primary_toc_slide: Optional[int] = toc_slides[0] if toc_slides else None

    for s_toc in toc_slides:
        sl_c = c_slides_map[s_toc]
        sl_slots = list(sl_c.get("slots") or [])
        merged_followers = {
            str(fid)
            for cl in (sl_c.get("char_clusters") or [])
            if cl.get("cluster_kind") == "merged_title"
            for fid in (cl.get("follower_slot_ids") or [])
        }
        all_badge_records: list[tuple[int, dict[str, Any], int, str, bool]] = []
        for idx_s, sm in enumerate(sl_slots):
            sid = str(sm["slot_id"])
            if sid in merged_followers or _is_footer_or_off_slot(sm):
                continue
            orig_t = str(sm.get("text") or "")
            _rv, eff_t, is_hid, _wc = _lookup_slot_state(s_toc, sid, idx_s, orig_t)
            orig_num = _parse_pure_chapter_ordinal(orig_t)
            eff_num = _parse_pure_chapter_ordinal(eff_t) if not is_hid else None
            if orig_num is not None or eff_num is not None:
                all_badge_records.append((idx_s, sm, orig_num if orig_num is not None else (eff_num or 99), eff_t or orig_t, is_hid))

        # Detect column-major 2-column TOC ordering when original numbers strictly increase down columns first
        if len(all_badge_records) >= 4:
            xs = sorted(float((rec[1].get("box_pt") or [0, 0, 0, 0])[0]) for rec in all_badge_records)
            max_gap_i = max(range(len(xs) - 1), key=lambda i: xs[i + 1] - xs[i])
            if (xs[max_gap_i + 1] - xs[max_gap_i]) >= 110.0:
                split_x = 0.5 * (xs[max_gap_i] + xs[max_gap_i + 1])
                row_nums = [rec[2] for rec in all_badge_records]
                col_sorted = sorted(
                    all_badge_records,
                    key=lambda rec: (
                        0 if float((rec[1].get("box_pt") or [0, 0, 0, 0])[0]) < split_x else 1,
                        float((rec[1].get("box_pt") or [0, 0, 0, 0])[1]),
                    ),
                )
                col_nums = [rec[2] for rec in col_sorted]
                if all(col_nums[i] < col_nums[i + 1] for i in range(len(col_nums) - 1)) and not all(
                    row_nums[i] < row_nums[i + 1] for i in range(len(row_nums) - 1)
                ):
                    all_badge_records = col_sorted

        kept_badges = [rec for rec in all_badge_records if not rec[4]]
        badge_sids = {str(rec[1]["slot_id"]) for rec in all_badge_records}
        for seq_k, (idx_b, sm_b, _onum, seed_b, _hid_b) in enumerate(kept_badges, start=1):
            sid_b = str(sm_b["slot_id"])
            orig_b = str(sm_b.get("text") or "")
            fmt_seed = seed_b if _parse_pure_chapter_ordinal(seed_b) is not None else orig_b
            expected_b = _format_pure_chapter_ordinal(fmt_seed, seq_k)
            _rv_b, cur_eff_b, _ih_b, _wc_b = _lookup_slot_state(s_toc, sid_b, idx_b, orig_b)
            if cur_eff_b != expected_b:
                _write_healed_slot(s_toc, sid_b, idx_b, expected_b)
                healed["toc_ordinals_healed"] += 1

        if s_toc == primary_toc_slide:
            cand_title_slots: list[tuple[int, dict[str, Any], str, bool]] = []
            for idx_t, sm_t in enumerate(sl_slots):
                sid_t = str(sm_t["slot_id"])
                if sid_t in badge_sids or sid_t in merged_followers or _is_footer_or_off_slot(sm_t):
                    continue
                if str(sm_t.get("role_hint") or "") in ("toc_fixed", "nav_tab", "footer"):
                    continue
                orig_tt = str(sm_t.get("text") or "")
                _rv_t, eff_tt, is_hid_t, wc_t = _lookup_slot_state(s_toc, sid_t, idx_t, orig_tt)
                if is_hid_t or not eff_tt:
                    continue
                comp_tt = re.sub(r"\s+", "", eff_tt).upper()
                if comp_tt in _TOC_FIXED_HEADER_NORMS:
                    continue
                cand_title_slots.append((idx_t, sm_t, eff_tt, wc_t))

            if kept_badges and cand_title_slots:
                used_t_sids: set[str] = set()
                for _idx_b, sm_b, _onum, _seed_b, _hid_b in kept_badges:
                    bbx = sm_b.get("box_pt") or [0.0, 0.0, 40.0, 28.0]
                    bcx, bcy = float(bbx[0]) + float(bbx[2]) * 0.5, float(bbx[1]) + float(bbx[3]) * 0.5
                    best_cand: Optional[tuple[float, int, dict[str, Any], str, bool]] = None
                    for idx_t, sm_t, eff_tt, wc_t in cand_title_slots:
                        sid_t = str(sm_t["slot_id"])
                        if sid_t in used_t_sids:
                            continue
                        tbx = sm_t.get("box_pt") or [0.0, 0.0, 120.0, 28.0]
                        tcx, tcy = float(tbx[0]) + float(tbx[2]) * 0.5, float(tbx[1]) + float(tbx[3]) * 0.5
                        dx = tcx - bcx
                        dy = abs(tcy - bcy)
                        if dx < -float(bbx[2]) * 0.9 - 28.0:
                            continue
                        mp_t = float(sm_t.get("max_pt") or 14.0)
                        role_bonus = -35.0 if str(sm_t.get("role_hint") or "") in ("toc_item", "card_title", "slide_title") else 0.0
                        score = dy * 2.4 + max(0.0, dx) * 0.55 - mp_t * 1.8 + role_bonus
                        if best_cand is None or score < best_cand[0]:
                            best_cand = (score, idx_t, sm_t, eff_tt, wc_t)
                    if best_cand is not None:
                        used_t_sids.add(str(best_cand[2]["slot_id"]))
                        toc_titles.append((best_cand[3], best_cand[4]))
            elif cand_title_slots:
                toc_item_only = [
                    it for it in cand_title_slots
                    if str(it[1].get("role_hint") or "") in ("toc_item", "card_title")
                ] or cand_title_slots
                if len(toc_item_only) == 1:
                    idx_1, sm_1, _eff_1, wc_1 = toc_item_only[0]
                    sid_1 = str(sm_1["slot_id"])
                    raw_1, _e1, _h1, _w1 = _lookup_slot_state(s_toc, sid_1, idx_1, str(sm_1.get("text") or ""))
                    t_part_1 = raw_1.get("t") if isinstance(raw_1, dict) else raw_1
                    raw_lines_1: Optional[list[str]] = None
                    was_list_1 = False
                    if isinstance(t_part_1, list) and len(t_part_1) >= 2:
                        raw_lines_1 = [str(strip_slot_template_prefix(str(x))).strip() for x in t_part_1 if str(x).strip()]
                        was_list_1 = True
                    elif isinstance(t_part_1, str) and "\n" in t_part_1:
                        split_l = [str(strip_slot_template_prefix(ln)).strip() for ln in t_part_1.splitlines() if ln.strip()]
                        if len(split_l) >= 2:
                            raw_lines_1 = split_l
                    elif raw_1 is None and "\n" in str(sm_1.get("text") or ""):
                        split_l = [ln.strip() for ln in str(sm_1.get("text") or "").splitlines() if ln.strip()]
                        if len(split_l) >= 2:
                            raw_lines_1 = split_l
                    if raw_lines_1 and len(raw_lines_1) >= 2:
                        changed_1 = False
                        new_lines_1: list[str] = []
                        for seq_k, ln_s in enumerate(raw_lines_1, start=1):
                            m_pref = re.match(r"^(0[1-9]|[1-9])([、.．:：\-\s]+)(.+)$", ln_s)
                            if m_pref:
                                zp_p = len(m_pref.group(1)) == 2 and m_pref.group(1).startswith("0")
                                exp_p = f"{seq_k:02d}" if zp_p else str(seq_k)
                                if m_pref.group(1) != exp_p:
                                    ln_s = f"{exp_p}{m_pref.group(2)}{m_pref.group(3)}"
                                    changed_1 = True
                                    healed["toc_ordinals_healed"] += 1
                            new_lines_1.append(ln_s)
                            toc_titles.append((ln_s, wc_1))
                        if changed_1:
                            sl_sp_1 = per_slide_specs.setdefault(s_toc, {})
                            slots_d_1 = sl_sp_1.setdefault("slots", {})
                            ex_k_1 = sid_1 if (sid_1 in slots_d_1 or str(idx_1) not in slots_d_1) else str(idx_1)
                            val_out_1: Any = new_lines_1 if was_list_1 else "\n".join(new_lines_1)
                            if isinstance(slots_d_1.get(ex_k_1), dict):
                                upd_1 = dict(slots_d_1[ex_k_1])
                                upd_1["t"] = val_out_1
                                slots_d_1[ex_k_1] = upd_1
                            else:
                                slots_d_1[ex_k_1] = val_out_1
                        toc_item_only = []
                for seq_k, (idx_t, sm_t, eff_tt, wc_t) in enumerate(toc_item_only, start=1):
                    m_pref = re.match(r"^(0[1-9]|[1-9])([、.．:：\-\s]+)(.+)$", eff_tt)
                    if m_pref and len(toc_item_only) >= 2:
                        zp_p = len(m_pref.group(1)) == 2 and m_pref.group(1).startswith("0")
                        exp_p = f"{seq_k:02d}" if zp_p else str(seq_k)
                        if m_pref.group(1) != exp_p:
                            fixed_tt = f"{exp_p}{m_pref.group(2)}{m_pref.group(3)}"
                            _write_healed_slot(s_toc, str(sm_t["slot_id"]), idx_t, fixed_tt)
                            eff_tt = fixed_tt
                            healed["toc_ordinals_healed"] += 1
                    toc_titles.append((eff_tt, wc_t))

    # Step 2: Process section_divider slides in ascending slide order
    divider_slides = sorted(
        s_no for s_no, sc in scene_by_no.items() if sc == "section_divider" and s_no in c_slides_map
    )
    if not divider_slides:
        return healed

    d_cnt = len(divider_slides)
    plan_ord_by_slide: dict[int, int] = {}
    plan_title_by_ord: dict[int, str] = {}
    raw_cplan = c_data.get("chapter_plan")
    if isinstance(raw_cplan, dict):
        for k_s, v_o in (raw_cplan.get("divider_ordinals") or {}).items():
            if str(k_s).isdigit() and isinstance(v_o, int):
                plan_ord_by_slide[int(k_s)] = int(v_o)
        for it_p in (raw_cplan.get("dividers") or raw_cplan.get("chapters") or []):
            if isinstance(it_p, dict):
                sl_p = it_p.get("divider_slide") or it_p.get("slide")
                ord_p = it_p.get("chapter_index") or it_p.get("ordinal") or it_p.get("chapter") or it_p.get("index")
                if isinstance(sl_p, int) and isinstance(ord_p, int):
                    plan_ord_by_slide[int(sl_p)] = int(ord_p)
                if isinstance(ord_p, int) and str(it_p.get("title") or "").strip():
                    plan_title_by_ord[int(ord_p)] = str(it_p["title"]).strip()
    elif isinstance(raw_cplan, list):
        for it_p in raw_cplan:
            if isinstance(it_p, dict):
                sl_p = it_p.get("divider_slide") or it_p.get("slide")
                ord_p = it_p.get("chapter_index") or it_p.get("ordinal") or it_p.get("chapter") or it_p.get("index")
                if isinstance(sl_p, int) and isinstance(ord_p, int):
                    plan_ord_by_slide[int(sl_p)] = int(ord_p)
                if isinstance(ord_p, int) and str(it_p.get("title") or "").strip():
                    plan_title_by_ord[int(ord_p)] = str(it_p["title"]).strip()

    if (
        not plan_ord_by_slide
        and primary_toc_slide is not None
        and divider_slides[0] > primary_toc_slide + 1
        and len(toc_titles) == d_cnt + 1
    ):
        start_ord = 2
    else:
        start_ord = 1

    for pos_i, s_div in enumerate(divider_slides):
        chap_k = plan_ord_by_slide.get(s_div, start_ord + pos_i)
        sl_c = c_slides_map[s_div]
        sl_slots = list(sl_c.get("slots") or [])
        merged_followers = {
            str(fid)
            for cl in (sl_c.get("char_clusters") or [])
            if cl.get("cluster_kind") == "merged_title"
            for fid in (cl.get("follower_slot_ids") or [])
        }

        # 2a. Find and normalize section_num / pure ordinal badge(s) on this section_divider slide
        div_ord_cands: list[tuple[int, dict[str, Any], int, str]] = []
        for idx_d, sm_d in enumerate(sl_slots):
            sid_d = str(sm_d["slot_id"])
            if sid_d in merged_followers or _is_footer_or_off_slot(sm_d):
                continue
            orig_d = str(sm_d.get("text") or "")
            _rv_d, eff_d, is_hid_d, _wc_d = _lookup_slot_state(s_div, sid_d, idx_d, orig_d)
            if is_hid_d:
                continue
            orig_n = _parse_pure_chapter_ordinal(orig_d)
            eff_n = _parse_pure_chapter_ordinal(eff_d)
            if orig_n is not None or (str(sm_d.get("role_hint") or "") == "section_num" and eff_n is not None):
                div_ord_cands.append((idx_d, sm_d, orig_n if orig_n is not None else (eff_n or chap_k), eff_d or orig_d))

        target_ord_cands: list[tuple[int, dict[str, Any], int, str]] = []
        if len(div_ord_cands) == 1:
            target_ord_cands = div_ord_cands
        elif len(div_ord_cands) >= 2:
            distinct_orig = {it[2] for it in div_ord_cands}
            if len(distinct_orig) == 1:
                target_ord_cands = div_ord_cands
            else:
                orig_toks = [str(it[1].get("text") or "").strip() for it in div_ord_cands]
                is_card_enum = (
                    len(div_ord_cands) >= 3
                    and div_ord_cands[0][2] == 1
                    and is_ordinal_enumeration_sequence(orig_toks)
                )
                pts_d = [float(it[1].get("max_pt") or 14.0) for it in div_ord_cands]
                mx_pt, mn_pt = max(pts_d), min(pts_d)
                if not is_card_enum or (mn_pt > 0.0 and mx_pt >= mn_pt * 1.45):
                    hero_n = max(div_ord_cands, key=lambda it: float(it[1].get("max_pt") or 14.0))[2]
                    target_ord_cands = [
                        it for it in div_ord_cands
                        if it[2] == hero_n and float(it[1].get("max_pt") or 14.0) >= mx_pt - 2.0
                    ]

        div_ord_sids = {str(it[1]["slot_id"]) for it in div_ord_cands}
        has_divider_num_badge = len(target_ord_cands) > 0
        for idx_o, sm_o, _on_o, seed_o in target_ord_cands:
            sid_o = str(sm_o["slot_id"])
            orig_o = str(sm_o.get("text") or "")
            fmt_seed_o = seed_o if _parse_pure_chapter_ordinal(seed_o) is not None else orig_o
            expected_o = _format_pure_chapter_ordinal(fmt_seed_o, chap_k)
            _rv_o, cur_eff_o, _ih_o, _wc_o = _lookup_slot_state(s_div, sid_o, idx_o, orig_o)
            if cur_eff_o != expected_o:
                _write_healed_slot(s_div, sid_o, idx_o, expected_o)
                healed["divider_ordinals_healed"] += 1

        # 2b. TOC <-> section_divider title fallback when divider title was left empty or unmodified donor text
        fallback_title = plan_title_by_ord.get(chap_k, "")
        if not fallback_title and 1 <= chap_k <= len(toc_titles):
            cand_toc_t, cand_toc_custom = toc_titles[chap_k - 1]
            if cand_toc_custom and cand_toc_t:
                fallback_title = cand_toc_t
        if not fallback_title:
            continue

        explicit_hide_set = {str(x) for x in ((per_slide_specs.get(s_div) or {}).get("hide_slots") or [])}
        title_cands: list[tuple[tuple[int, int, float, float], int, dict[str, Any]]] = []
        for idx_dt, sm_dt in enumerate(sl_slots):
            sid_dt = str(sm_dt["slot_id"])
            if (
                sid_dt in div_ord_sids
                or sid_dt in merged_followers
                or sid_dt in explicit_hide_set
                or str(idx_dt) in explicit_hide_set
                or _is_footer_or_off_slot(sm_dt)
            ):
                continue
            role_dt = str(sm_dt.get("role_hint") or "")
            if role_dt in ("toc_fixed", "section_num", "nav_tab", "footer"):
                continue
            orig_dt = re.sub(r"\s+", " ", str(sm_dt.get("text") or "")).strip()
            if _parse_pure_chapter_ordinal(orig_dt) is not None:
                continue
            if re.sub(r"\s+", "", orig_dt).upper() in _TOC_FIXED_HEADER_NORMS:
                continue
            has_cjk = 1 if any("\u4e00" <= ch <= "\u9fff" for ch in orig_dt) else 0
            is_title_role = 1 if role_dt in ("slide_title", "cover_title", "closing_title") else 0
            mp_dt = float(sm_dt.get("max_pt") or 14.0)
            by_dt = float((sm_dt.get("box_pt") or [0.0, 0.0, 0.0, 0.0])[1])
            title_cands.append(((is_title_role, has_cjk, mp_dt, -by_dt), idx_dt, sm_dt))

        if not title_cands:
            continue
        title_cands.sort(key=lambda it: it[0], reverse=True)
        _prio, title_idx, title_sm = title_cands[0]
        title_sid = str(title_sm["slot_id"])
        orig_div_title = re.sub(r"\s+", " ", str(title_sm.get("text") or "")).strip()
        # For merged_title char clusters, compare against combined cluster text as well
        for cl_d in (sl_c.get("char_clusters") or []):
            if cl_d.get("cluster_kind") == "merged_title" and str(cl_d.get("lead_slot_id")) == title_sid:
                comb_d = re.sub(r"\s+", " ", str(cl_d.get("combined_text") or "")).strip()
                if comb_d:
                    orig_div_title = comb_d
                break

        raw_dt_v, eff_dt_txt, _is_hid_dt, was_dt_custom = _lookup_slot_state(
            s_div, title_sid, title_idx, orig_div_title
        )
        is_explicit_dict_hide = isinstance(raw_dt_v, dict) and bool(raw_dt_v.get("hide"))
        if is_explicit_dict_hide:
            continue

        clean_fb = _strip_redundant_chapter_prefix(fallback_title) if has_divider_num_badge else fallback_title.strip()
        if not clean_fb:
            continue

        needs_title_heal = (
            not was_dt_custom
            or not eff_dt_txt
            or (orig_div_title and eff_dt_txt == orig_div_title and eff_dt_txt != clean_fb)
        )
        if needs_title_heal and eff_dt_txt != clean_fb:
            _write_healed_slot(s_div, title_sid, title_idx, clean_fb)
            healed["divider_titles_healed"] += 1

    return healed


# ---- engine-owned content numbering (badges and title prefixes) ---------------------------------------------------

def _as_int(v: Any) -> Optional[int]:
    if isinstance(v, bool):
        return None
    try:
        return int(v)
    except (TypeError, ValueError):
        return None


def _nav_slot_indices(c_data: Any) -> dict[tuple[int, str], int]:
    """(slide, slot_id) -> nav index (1-based, = chapter number) for every occurrence of a nav sync group."""
    out: dict[tuple[int, str], int] = {}
    for grp in (c_data.get("sync_groups") if isinstance(c_data, dict) else None) or []:
        if not isinstance(grp, dict) or grp.get("kind") != "nav":
            continue
        k = _as_int(grp.get("nav_index") or grp.get("order_index"))
        if k is None or k < 1:
            continue
        for occ in grp.get("occurrences") or []:
            s = _as_int(occ.get("slide")) if isinstance(occ, dict) else None
            if s is not None:
                out[(s, str(occ.get("slot_id")))] = k
    return out


def _slide_chapter_no(s_idx: int, sl_spec: dict[str, Any], spec: dict[str, Any]) -> Optional[int]:
    for key in ("chapter", "_chapter_no"):
        k = _as_int(sl_spec.get(key)) if isinstance(sl_spec, dict) else None
        if k is not None and k >= 1:
            return k
    numbering = spec.get("numbering") if isinstance(spec, dict) else None
    by = numbering.get("chapter_by_slide") if isinstance(numbering, dict) else None
    if isinstance(by, dict):
        k = _as_int(by.get(str(s_idx), by.get(s_idx)))
        if k is not None and k >= 1:
            return k
    return None


def _move_nav_highlight_on_slide(
    s_idx: int,
    sl_spec: dict[str, Any],
    spec: dict[str, Any],
    c_data: Any,
    sp_tree: ET._Element,
    kept_slot_items: list[tuple[str, ET._Element, tuple[float, float, float, float]]],
    ph_boxes: Any,
) -> Optional[dict[str, Any]]:
    """Move the nav bar's active-tab highlight to this page's chapter tab (see `nav_tabs.move_active_nav_tab`)."""
    nav_idx = _nav_slot_indices(c_data)
    if not nav_idx:
        return None
    k = _slide_chapter_no(s_idx, sl_spec, spec)
    if k is None:
        return None
    live = {el: bx for _ln, el, bx in _iter_tree_world(sp_tree, ph_boxes=ph_boxes)}
    tabs = [
        (nav_idx[(s_idx, sid)], el, live.get(el, bx))
        for sid, el, bx in kept_slot_items
        if (s_idx, sid) in nav_idx and el.getparent() is not None
    ]
    if len(tabs) < 2:
        return None
    decor = [
        (el, bx) for ln, el, bx in _iter_tree_world(sp_tree, ph_boxes=ph_boxes)
        if ln in ("sp", "pic") and not "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
    ]
    rec = move_active_nav_tab(
        tabs, decor, k, lambda el, dx, dy: _shift_shape_world_pt(el, dx=dx, dy=dy),
    )
    rec["slide"] = s_idx
    return rec


def _slot_text_of(val: Any) -> Optional[str]:
    """The text a slot value writes (first paragraph of a list); None when unfilled, hidden or not text."""
    if isinstance(val, str):
        return val
    if isinstance(val, dict):
        if val.get("hide"):
            return None
        inner = val.get("t", val.get("text"))
        return _slot_text_of(inner) if isinstance(inner, (str, list)) else None
    if isinstance(val, list) and val:
        return _slot_text_of(val[0])
    return None


def _slot_with_text(val: Any, new: str) -> Any:
    """``val`` with its (first-paragraph) text replaced by ``new``, keeping style keys and other paragraphs."""
    if isinstance(val, dict):
        out = dict(val)
        key = "t" if "t" in out else ("text" if "text" in out else "t")
        inner = out.get(key)
        out[key] = _slot_with_text(inner, new) if isinstance(inner, list) else new
        return out
    if isinstance(val, list) and val:
        return [_slot_with_text(val[0], new)] + list(val[1:])
    return new


def _family_title_style(family: str) -> NumStyle:
    """How a title prefix is written for a deck whose chapter numbers use ``family`` ('01.', '一、', '① ')."""
    if family == "arabic" or family.startswith("en_word"):
        return NumStyle("arabic", 2, "{}", ".")
    if family in ("cn", "cn_cap"):
        return NumStyle(family, 1, "{}", "、")
    return NumStyle(family, 1, "{}", "")


def _numbering_title_style(
    numbering: dict[str, Any], policy: str, template_titles: list[str], n_chapters: int, allow_bare: bool
) -> Optional[NumStyle]:
    raw = numbering.get("title_style")
    if raw is None and isinstance(numbering.get("style"), dict):
        raw = numbering["style"]
    st = NumStyle.from_dict(raw) if raw is not None else None
    if st is not None:
        return st
    fam = numbering.get("style") if isinstance(numbering.get("style"), str) else None
    fam = fam if fam and NumStyle.from_dict({"family": fam}) is not None else None
    plan = title_prefix_plan(
        template_titles, n_chapters, explicit=policy, allow_bare=allow_bare,
        default_style=_family_title_style(fam) if fam else None,
    )
    st = NumStyle.from_dict(plan.get("style"))
    if fam and policy == "chapter" and (st is None or st.family != fam):
        st = _family_title_style(fam)  # free-text prefixes follow the deck's chapter-number family
    return st


def enforce_numbering_in_specs(
    per_slide_specs: dict[int, dict[str, Any]],
    numbering: Optional[dict[str, Any]],
    contract: Optional[dict[str, Any]] = None,
) -> list[dict[str, Any]]:
    """Write chapter badges and content-title prefixes from the deck numbering plan, in place.

    ``numbering`` is ``spec["numbering"]`` from the spec builder: ``chapter_by_slide`` {slide: k} (required),
    ``title_prefix_policy`` ('chapter' | 'chapter_section' | 'none'; also read as ``title_prefix``), ``style`` (number
    family or a NumStyle dict; ``title_style`` wins), optional ``section_by_slide``, ``content_titles`` {slide: slot},
    ``badges`` [{slide, slot_id, text}], ``n_chapters`` and ``allow_bare_prefix``. Without it nothing changes: a
    guessed chapter is never written. A slide spec ``"chapter": k`` overrides the plan for that slide.

    Only content pages are touched (scene known from the contract and not cover/toc/section_divider/closing, or
    listed by the plan); TOC and divider numbers belong to the spec builder. Badges take the chapter number in the
    template badge's own style ('二' -> '三', 'PART 02' -> 'PART 03') even when the filler left them out; titles the
    filler wrote are normalised with `normalize_title_prefix` (template prefix or a prefix naming this page is
    stripped, the policy prefix is added). Hidden or unfilled titles are left alone. Layered twin copies of a changed
    slot get the same text. Returns one record per changed slot.
    """
    if not isinstance(numbering, dict) or not isinstance(numbering.get("chapter_by_slide"), dict):
        return []
    chapter_by: dict[int, int] = {}
    for key, val in numbering["chapter_by_slide"].items():
        s, k = _as_int(key), _as_int(val)
        if s is not None and k is not None and k >= 1:
            chapter_by[s] = k
    for s, sl in per_slide_specs.items():
        k = _as_int(sl.get("chapter")) if isinstance(sl, dict) else None
        if k is not None and k >= 1:
            chapter_by[int(s)] = k
    if not chapter_by:
        return []

    contract = contract if isinstance(contract, dict) else {}
    scenes: dict[int, str] = {}
    for it in contract.get("slide_scenes") or []:
        s = _as_int(it.get("slide")) if isinstance(it, dict) else None
        if s is not None:
            scenes[s] = str(it.get("target_scene") or "").strip()
    c_slides = {
        _as_int(sl.get("slide")): sl for sl in contract.get("slides") or [] if isinstance(sl, dict) and _as_int(sl.get("slide"))
    }
    slot_text = {
        (s, str(x.get("slot_id"))): str(x.get("text") or "")
        for s, sl in c_slides.items()
        for x in sl.get("slots") or []
        if isinstance(x, dict)
    }
    sz = contract.get("slide_size_pt") or [960.0, 540.0]
    sw, sh = (float(sz[0]), float(sz[1])) if isinstance(sz, (list, tuple)) and len(sz) >= 2 else (960.0, 540.0)

    plan_titles = numbering.get("content_titles") if isinstance(numbering.get("content_titles"), dict) else None
    plan_badges = numbering.get("badges") if isinstance(numbering.get("badges"), list) else None
    listed = {_as_int(s) for s in (plan_titles or {})} | {
        _as_int(b.get("slide")) for b in (plan_badges or []) if isinstance(b, dict)
    }

    def is_content(s: int) -> bool:
        sc = scenes.get(s)
        if sc is None:
            return s in listed  # no scene known: only pages the plan itself lists as content pages
        return sc not in STRUCTURAL_SCENES

    twins: dict[tuple[int, str], list[str]] = {}
    for grp in contract.get("sync_groups") or []:
        if not isinstance(grp, dict) or grp.get("kind") != "layered_twin":
            continue
        occs = [(_as_int(o.get("slide")), str(o.get("slot_id"))) for o in grp.get("occurrences") or [] if isinstance(o, dict)]
        for s, sid in occs:
            if s is not None:
                twins.setdefault((s, sid), []).extend(o_sid for o_s, o_sid in occs if o_s == s and o_sid != sid)

    changes: list[dict[str, Any]] = []

    def write(s: int, sid: str, new_text: str, kind: str, *, fill_missing: bool) -> None:
        sl = per_slide_specs.setdefault(s, {})
        hidden = {str(x) for x in sl.get("hide_slots") or []}
        slots = sl.setdefault("slots", {})
        for tid in [sid] + twins.get((s, sid), []):
            if tid in hidden:
                continue
            cur = slots.get(tid)
            if cur == "" or (isinstance(cur, dict) and cur.get("hide")):
                continue
            if cur is None and not fill_missing:
                continue
            old = _slot_text_of(cur) if cur is not None else None
            if old is not None and strip_slot_template_prefix(old) == new_text:
                continue
            slots[tid] = _slot_with_text(cur, new_text) if cur is not None else new_text
            changes.append({"slide": s, "slot_id": tid, "kind": kind, "old": old, "new": new_text})

    # 1. Chapter badges on content-page headers: the chapter number in the badge's own style.
    badges = plan_badges if plan_badges is not None else (detect_content_badges(contract) if c_slides else [])
    for b in badges:
        if not isinstance(b, dict):
            continue
        s, sid = _as_int(b.get("slide")), str(b.get("slot_id") or "")
        k = chapter_by.get(s) if s is not None else None
        if s is None or not sid or k is None or not is_content(s):
            continue
        tpl = str(b.get("text") or slot_text.get((s, sid)) or "")
        new = renumber_label(tpl, k) if tpl else None
        if new is None and b.get("style"):
            new = format_number(k, b.get("style"))
        if new is not None and new.strip():
            write(s, sid, new.strip(), "badge", fill_missing=True)

    # 2. Content-title prefixes: one policy for the whole deck.
    policy = numbering.get("title_prefix_policy", numbering.get("title_prefix"))
    tp_alias = numbering.get("title_prefix")
    if tp_alias in TITLE_PREFIX_POLICIES and tp_alias != policy:
        # spec_template writes both keys with one value and every fix says "title_prefix": an AI that edits only
        # that one means it (r7_clinic: title_prefix "chapter" was ignored behind the prefilled policy "none")
        policy = tp_alias
    if policy not in TITLE_PREFIX_POLICIES:
        return changes
    titles: dict[int, str] = {}
    if plan_titles is not None:
        for s_key, sid in plan_titles.items():
            s = _as_int(s_key)
            if s is not None and sid:
                titles[s] = str(sid)
    else:
        for s, sl in c_slides.items():
            if s is not None and is_content(s):
                t = content_title_slot(sl, sw, sh)
                if t is not None and t.get("slot_id"):
                    titles[s] = str(t["slot_id"])
    n_chapters = _as_int(numbering.get("n_chapters")) or len(
        [c for c in contract.get("chapters") or [] if isinstance(c, str) and c.strip()]
    ) or max(chapter_by.values())
    allow_bare = bool(numbering.get("allow_bare_prefix"))
    style = _numbering_title_style(
        numbering, str(policy), [slot_text.get((s, sid), "") for s, sid in sorted(titles.items())], n_chapters, allow_bare
    )
    sections: dict[int, int] = {}
    raw_sec = numbering.get("section_by_slide")
    if isinstance(raw_sec, dict):
        for s_key, j in raw_sec.items():
            s, jj = _as_int(s_key), _as_int(j)
            if s is not None and jj:
                sections[s] = jj
    else:
        seen: dict[int, int] = {}
        for s in sorted(chapter_by):
            if is_content(s):
                seen[chapter_by[s]] = seen.get(chapter_by[s], 0) + 1
                sections[s] = seen[chapter_by[s]]
    for s, sid in sorted(titles.items()):
        k = chapter_by.get(s)
        if k is None or not is_content(s):
            continue
        cur = (per_slide_specs.get(s) or {}).get("slots", {}).get(sid)
        text = _slot_text_of(cur)
        if text is None:
            continue  # unfilled: the template title stays and the audit reports it
        text = strip_slot_template_prefix(text)
        new = normalize_title_prefix(
            text, k, j=sections.get(s), policy=str(policy), style=style,
            template_text=slot_text.get((s, sid)), n_chapters=n_chapters, allow_bare=allow_bare,
        )
        if new.strip():
            write(s, sid, new, "title_prefix", fill_missing=False)
    return changes


def rewrite_deck_in_place(
    src_pptx: str | Path,
    rewrite_spec: dict[str, Any] | str | Path,
    out_pptx: str | Path | None = None,
) -> dict[str, Any]:
    """Faithfully rewrite an assembled deck according to `rewrite_spec.json` and post-audit it."""
    if isinstance(rewrite_spec, (str, Path)):
        raw_loaded = json.loads(Path(rewrite_spec).read_text(encoding="utf-8"))
    else:
        raw_loaded = dict(rewrite_spec)
    spec, spec_warnings = normalize_rewrite_spec(raw_loaded)

    src_p = Path(src_pptx).resolve()
    dest_p = Path(out_pptx or spec.get("out_pptx") or src_pptx).resolve()
    font_profile = _coerce_font_profile(spec.get("font_profile"))

    with zipfile.ZipFile(str(src_p), "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist() if not n.endswith("/")}
    # The text the filler starts from: the audit tells template leftovers from the filler's own words with it.
    template_lines = deck_template_lines(zmap)
    # Shape ids each connector-carrying part had before any removal: a connector glued to a shape this run deletes
    # goes with it, a stale glue reference the template already had is only unglued (see ooxml.connectors).
    prior_connector_ids = snapshot_shape_ids(zmap)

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
        if isinstance(contract_hint, dict):
            c_data = contract_hint
        elif isinstance(contract_hint, (str, Path)):
            ch_p = Path(contract_hint)
            if ch_p.is_file() and ch_p.suffix.lower() == ".json":
                c_data = json.loads(ch_p.read_text(encoding="utf-8"))
    if not isinstance(c_data, dict):
        c_data = extract_slot_contract(src_p)
    elif not c_data.get("slides"):
        base_c_data = extract_slot_contract(src_p, slide_scenes=c_data.get("slide_scenes"))
        merged_c_data = dict(base_c_data)
        merged_c_data.update(c_data)
        merged_c_data["slides"] = base_c_data.get("slides", [])
        c_data = merged_c_data

    # Every slide must be written into the page it was filled for (spec "_scene" stamp vs contract slide_scenes).
    page_mismatch = spec_page_mismatches(spec, c_data if isinstance(c_data, dict) else None)
    if page_mismatch:
        raise OpenPPTError("SPEC_PAGE_MISMATCH", mismatch_message(page_mismatch), pages=page_mismatch)

    sync_map = spec.get("sync_groups", {})
    if sync_map and c_data:
        grp_lookup = {g["group_id"]: g for g in c_data.get("sync_groups", [])}
        # Nav tabs left with the template's own labels ('背景意义 / 材料方法 …') take the TOC chapter names.
        chapters_nav = [str(c) for c in (c_data.get("chapters") or []) if str(c or "").strip()]
        for gid, new_val in list(sync_map.items()):
            grp_n = grp_lookup.get(gid) or {}
            k_n = _as_int(grp_n.get("nav_index")) if grp_n.get("kind") == "nav" else None
            cur_n = _slot_text_of(new_val)
            if k_n is None or not (1 <= k_n <= len(chapters_nav)) or not cur_n:
                continue
            norm_n = lambda t: re.sub(r"\s+", "", strip_slot_template_prefix(str(t or "")))  # noqa: E731
            if norm_n(cur_n) != norm_n(grp_n.get("sample_text")) or norm_n(cur_n) == norm_n(chapters_nav[k_n - 1]):
                continue
            cap_n = float((grp_n.get("budget_u") or [0, 0])[1] or 0) or float(len(norm_n(cur_n)))
            label_n = nav_short_label(chapters_nav[k_n - 1], cap_n)
            if not label_n or norm_n(label_n) == norm_n(cur_n):
                continue
            sync_map = dict(sync_map) if sync_map is spec.get("sync_groups") else sync_map
            sync_map[gid] = _slot_with_text(new_val, label_n)
            spec_warnings.append(
                f"sync_groups.{gid}: 导航第{k_n}项还是模板原文「{cur_n}」，已改成第{k_n}章「{chapters_nav[k_n - 1]}」"
                + (f"的短名「{label_n}」（导航位≤{int(cap_n)}字）" if label_n != chapters_nav[k_n - 1] else "")
                + f"；要别的写法就在 sync_groups.{gid} 写本章名或它的简称"
            )
        for gid, new_val in sync_map.items():
            if gid not in grp_lookup:
                continue
            for occ in grp_lookup[gid].get("occurrences", []):
                s_num = int(occ["slide"])
                sl_dict = per_slide_specs.setdefault(s_num, {})
                sl_slots = sl_dict.setdefault("slots", {})
                sl_slots.setdefault(occ["slot_id"], new_val)
    if c_data:
        # Copies of one text box drawn twice at the same spot must carry one text, or two lines print on top of
        # each other: the group value wins, else the first copy the spec filled.
        for grp in c_data.get("sync_groups", []):
            if grp.get("kind") != "layered_twin":
                continue
            occs = grp.get("occurrences") or []
            if not occs:
                continue
            pick = (sync_map or {}).get(grp["group_id"])
            styled_at = len(occs) - 1  # a style dict from the group value goes to the topmost copy
            if pick is None:
                for j, occ in enumerate(occs):
                    cur = (per_slide_specs.get(int(occ["slide"])) or {}).get("slots", {}).get(occ["slot_id"])
                    if cur is not None:
                        pick, styled_at = cur, j
                        break
            if pick is None:
                continue
            # Other copies (often a shadow or outline behind the text) take the words only and keep their own look.
            plain = pick
            if isinstance(pick, dict):
                plain = pick.get("t", pick.get("text", ""))
            for j, occ in enumerate(occs):
                per_slide_specs.setdefault(int(occ["slide"]), {}).setdefault("slots", {})[occ["slot_id"]] = (
                    pick if j == styled_at else plain
                )

    # Per-slide title plans (header slot / wider headline slot) for slides whose filler wrote "headline".
    default_tpl_slides: dict[str, Any] = {}
    # Inherit pre-computed default hide_slots (e.g. excess TOC chapters > K, excess closing cards)
    # and default hide_pics (brand badges, portraits, overlapping duplicate frames) when omitted by 1-pass LLMs
    if isinstance(c_data, dict) and c_data.get("slide_scenes") and c_data.get("slides"):
        try:
            default_tpl = build_spec_template(c_data)
            default_tpl_slides = dict(default_tpl.get("slides") or {})
            for s_str_d, tpl_sl_d in (default_tpl.get("slides") or {}).items():
                if not str(s_str_d).isdigit():
                    continue
                s_no_d = int(s_str_d)
                sl_target_d = per_slide_specs.setdefault(s_no_d, {})
                explicit_slot_keys = {str(k) for k in (sl_target_d.get("slots") or {}).keys()}
                if "hide_slots" not in sl_target_d and tpl_sl_d.get("hide_slots"):
                    sl_target_d["hide_slots"] = [
                        str(hid) for hid in tpl_sl_d["hide_slots"] if str(hid) not in explicit_slot_keys
                    ]
                    # The elastic-TOC plan behind those hides (drop surplus entries' decorations, re-centre) comes
                    # along, unless it would clone entries titled with unfilled "[第N章标题]" placeholders.
                    drop_d = tpl_sl_d.get("drop_entries")
                    if (
                        "drop_entries" not in sl_target_d
                        and isinstance(drop_d, dict)
                        and not any(str(x).lstrip().startswith("[") for x in drop_d.get("extra") or [])
                    ):
                        sl_target_d["drop_entries"] = copy.deepcopy(drop_d)
                explicit_pic_keys = {str(k) for k in (sl_target_d.get("pics") or {}).keys()}
                if "hide_pics" not in sl_target_d and tpl_sl_d.get("hide_pics"):
                    sl_target_d["hide_pics"] = [
                        int(pid) for pid in tpl_sl_d["hide_pics"] if str(pid) not in explicit_pic_keys
                    ]
                # The anchor's off-topic subject photos (pool imagery_slots): hidden unless the filler gave a picture.
                stock_d = {int(pid) for pid in tpl_sl_d.get("_auto_hide_stock_pics") or [] if str(pid) not in explicit_pic_keys}
                if stock_d:
                    sl_target_d["hide_pics"] = sorted({int(x) for x in sl_target_d.get("hide_pics") or []} | stock_d)
        except Exception:
            pass

    # Picture slots still carrying a <FILL_IMAGE_PATH_…> placeholder are hidden (spec_warning already written); merged
    # after the template defaults so an explicit hide_pics does not block their inheritance.
    for s_ph, sl_ph in per_slide_specs.items():
        ph_hide = sl_ph.pop("_placeholder_hide_pics", None) if isinstance(sl_ph, dict) else None
        if ph_hide:
            hp_cur = [int(x) for x in sl_ph.get("hide_pics") or []]
            sl_ph["hide_pics"] = hp_cur + [int(i) for i in ph_hide if int(i) not in hp_cur]
            # The visual audit reads the spec itself: it must see these slots as hidden, not omitted.
            spec_sl_ph = (spec.get("slides") or {}).get(str(s_ph)) if isinstance(spec.get("slides"), dict) else None
            if isinstance(spec_sl_ph, dict):
                spec_sl_ph.pop("_placeholder_hide_pics", None)
                hp_spec = [int(x) for x in spec_sl_ph.get("hide_pics") or []]
                spec_sl_ph["hide_pics"] = hp_spec + [int(i) for i in sl_ph["hide_pics"] if int(i) not in hp_spec]

    # TOC / divider ordinals and divider titles follow the chapter sequence (the TOC is the source).
    seq_heal_stats = _heal_chapter_sequence_and_dividers(per_slide_specs, c_data, slide_size_pt)

    # Chapter badges and content-title prefixes are engine-owned: written from spec["numbering"] (spec builder) after
    # sync expansion, so a filler's stale '二' or '02.' never reaches the deck. TOC/divider numbers are not touched.
    numbering_changes = enforce_numbering_in_specs(
        per_slide_specs, spec.get("numbering"), c_data if isinstance(c_data, dict) else None
    )

    # The one template-word list `rewrite`, `score` and `audit` share (critic.forbidden_words): the spec's
    # extra_forbidden plus every brand the template carried, however short (慧灵), minus words the user's own outline /
    # topic contains (a user from the template's school writes its name legitimately). The audit judges these words by
    # origin: kept from the template is a leak, the filler's own is a warning.
    merged_extra_forbidden = forbidden_template_words(spec, c_data if isinstance(c_data, dict) else None)

    # Track [Content_Types].xml extensions
    ct_root = ET.fromstring(zmap["[Content_Types].xml"])
    ct_defaults: dict[str, str] = {}
    for el in ct_root:
        if el.tag.split("}")[-1] == "Default":
            ct_defaults[(el.get("Extension") or "").lower()] = el.get("ContentType") or ""

    resolved_style_hint = (
        spec.get("style")
        or spec.get("palette")
        or (c_data.get("palette_style") if isinstance(c_data, dict) else None)
        or (c_data.get("resolved_style") if isinstance(c_data, dict) else None)
    )
    eff_visual_mode = str(spec.get("mode") or (c_data.get("mode") if isinstance(c_data, dict) else "") or "")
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

    try:  # read before the layout scrub below removes them: the template's running corner logo images
        running_logo_marks = running_corner_marks(zmap, slide_size_pt)
    except Exception:  # noqa: BLE001 - advisory
        running_logo_marks = set()
    try:  # a brand wordmark the slides themselves repeat in a top corner (17-净水 'Q青山水务' on every page)
        running_page_logos = running_slide_marks(zmap, slide_size_pt)
    except Exception:  # noqa: BLE001 - advisory
        running_page_logos = set()
    running_logo_aspects: list[float] = []  # image w/h of those wordmarks: a recoloured copy (white on a dark panel)
    if running_page_logos or running_logo_marks:
        try:
            from PIL import Image as _PILImage

            for mp_l, blob_l in list(zmap.items()):
                if mp_l.startswith("ppt/media/") and blob_digest(blob_l) in (set(running_page_logos) | set(running_logo_marks)):
                    with _PILImage.open(io.BytesIO(blob_l)) as im_l:
                        if im_l.height:
                            running_logo_aspects.append(im_l.width / float(im_l.height))
        except Exception:  # noqa: BLE001 - advisory
            running_logo_aspects = []
    if not is_custom_user_template and (emblem_mode(spec.get("emblem")) == EMBLEM_HIDE or emblem_media_part is not None):
        try:  # the layouts' running logo on every content page goes with the cover's (emblem hide / own emblem)
            n_layout_logos = strip_layout_marks(
                zmap, slide_size_pt, set(running_logo_marks),
                emblem_part=emblem_media_part if emblem_mode(spec.get("emblem")) != EMBLEM_HIDE else None,
                emblem_aspect=emblem_aspect,
            )
        except Exception:  # noqa: BLE001 - advisory
            n_layout_logos = 0
        if n_layout_logos and emblem_media_part is not None:
            ct_defaults.setdefault("png", "image/png")
    else:
        n_layout_logos = 0
    n_layout_nav = 0
    if not is_custom_user_template:
        try:  # the template's own nav tabs on its layouts ("调研背景 | 调研对象 | …"): no spec can rewrite them
            from .layout_nav import strip_layout_nav

            def _spec_strings(v: Any) -> Any:
                if isinstance(v, str):
                    yield v
                elif isinstance(v, dict):
                    for vv in v.values():
                        yield from _spec_strings(vv)
                elif isinstance(v, (list, tuple)):
                    for vv in v:
                        yield from _spec_strings(vv)

            n_layout_nav = strip_layout_nav(
                zmap, slide_size_pt,
                list(_spec_strings([
                    sl.get("slots") for sl in (
                        (spec.get("slides") or {}).values() if isinstance(spec.get("slides"), dict)
                        else (spec.get("slides") or [])
                    ) if isinstance(sl, dict)
                ]))
                + list(_spec_strings(spec.get("numbering") or {})),
            )
        except Exception:  # noqa: BLE001 - advisory
            n_layout_nav = 0
    running_logo_marks = set(running_logo_marks) | running_page_logos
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
        "template_layout_logos": n_layout_logos,
        "template_layout_nav_labels_removed": n_layout_nav,
        "eva_theme_slots_synced": eva_theme_slots_synced,
        **seq_heal_stats,
    }
    if numbering_changes:
        stats["numbering_enforced"] = numbering_changes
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
    deck_chart_kinds: list[Any] = []  # this run's data-chart kinds (column / bar alternation), never shared across runs
    user_colored_shape_ids_by_slide: dict[int, set[str]] = {}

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
        # Placeholders without their own xfrm: the box inherited from the layout / master (same as the contract).
        ph_boxes_s = placeholder_boxes_for_slide(zmap, sp_part)

        for dom_idx, (ln, el, box) in enumerate(_iter_tree_world(sp_tree, ph_boxes=ph_boxes_s)):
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
            elif ln == "cxnSp":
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
        orig_slot_texts: dict[str, str] = {}

        slot_specs_raw = sl_spec.get("slots", {})
        by_key: dict[str, Any] = {str(k): v for k, v in slot_specs_raw.items()}
        # "headline": the full conclusion goes into the page's wider headline slot when the filler left it free;
        # otherwise it is placed as a strip under the header after removals (see the end of this slide's pass).
        headline_txt = str(sl_spec.get("headline") or "").strip()
        headline_pending = bool(headline_txt)
        title_plan_s = (default_tpl_slides.get(str(s_idx)) or {}).get("_title_plan") or {}
        # Cover art title (2-4 huge brush characters): a whole short name there, the rest of the title on the line
        # below; the short-title advice below must not then tell the filler to cut the name to the template's 2.
        try:
            if s_idx == 1 or c_scenes_by_no.get(s_idx, "") == "cover":
                outline_s = sl_spec.get("_outline") if isinstance(sl_spec.get("_outline"), dict) else {}
                deck_title_s = str(outline_s.get("title") or "").strip() or None
                if deck_title_s is None and isinstance(c_data, dict) and isinstance(c_data.get("outline"), dict):
                    pages_o = c_data["outline"].get("slides") or c_data["outline"].get("pages") or []
                    if pages_o and isinstance(pages_o[0], dict):
                        deck_title_s = str(pages_o[0].get("title") or "").strip() or None
                art_r = route_cover_art_title(
                    s_idx, list((c_slides_by_no.get(s_idx) or {}).get("slots") or []), by_key, hide_slot_ids,
                    _slot_text_of, _slot_with_text, deck_title=deck_title_s,
                )
                if art_r is not None:
                    spec_warnings.append(art_r["warning"])
                    stats.setdefault("cover_art_title_routed", []).append({k: v for k, v in art_r.items() if k != "warning"})
                    if str(title_plan_s.get("title_slot") or "") == art_r.get("art_slot"):
                        title_plan_s = {**title_plan_s, "title_cap": max(int(title_plan_s.get("title_cap") or 0), int(art_r["cap"]))}
                elif str(title_plan_s.get("title_slot") or ""):
                    # an art slot already holding a whole name of up to 4 characters is fine as written
                    art_sl_c = next(
                        (g for g in (c_slides_by_no.get(s_idx) or {}).get("slots") or []
                         if isinstance(g, dict) and str(g.get("slot_id")) == str(title_plan_s.get("title_slot"))
                         and float(g.get("max_pt") or 0.0) >= 60.0 and float(g.get("orig_u") or 99) <= 4),
                        None,
                    )
                    if art_sl_c is not None:
                        title_plan_s = {**title_plan_s, "title_cap": max(int(title_plan_s.get("title_cap") or 0), 4)}
        except Exception:  # advisory: never break the rewrite
            pass
        # A sentence written into a short title slot: moved to the headline slot when it is free, else an exact fix.
        try:
            k_tr = _slide_chapter_no(s_idx, sl_spec, spec)
            chs_tr = [str(c) for c in ((c_data.get("chapters") if isinstance(c_data, dict) else None) or [])]
            tr = route_long_title(
                s_idx, title_plan_s, by_key, hide_slot_ids, _slot_text_of, _slot_with_text,
                chapter=chs_tr[k_tr - 1] if k_tr is not None and 1 <= k_tr <= len(chs_tr) else None,
                has_headline=bool(headline_txt),
            )
            if tr is not None:
                spec_warnings.append(tr["warning"])
                stats.setdefault("titles_routed" if tr["routed"] else "titles_too_long", []).append(
                    {k: v for k, v in tr.items() if k != "warning"}
                )
        except Exception:  # advisory: never break the rewrite
            pass
        if headline_txt and title_plan_s.get("headline_slot"):
            hl_sid = str(title_plan_s["headline_slot"])
            hl_cur = by_key.get(hl_sid)
            hl_cur_txt = hl_cur.get("t", hl_cur.get("text")) if isinstance(hl_cur, dict) else hl_cur
            if hl_cur is None or (isinstance(hl_cur_txt, str) and hl_cur_txt.lstrip().startswith("[")):
                by_key[hl_sid] = headline_txt
                hide_slot_ids.discard(hl_sid)
                headline_pending = False
                stats.setdefault("headlines_placed", []).append({"slide": s_idx, "slot": hl_sid})
            elif isinstance(hl_cur_txt, str) and re.sub(r"\s+", "", hl_cur_txt) == re.sub(r"\s+", "", headline_txt):
                headline_pending = False  # already written into the headline slot: no second copy in a strip
        if headline_pending and any(
            isinstance(v, (str, dict)) and re.sub(r"\s+", "", str(v.get("t", v.get("text", "")) if isinstance(v, dict) else v))
            == re.sub(r"\s+", "", headline_txt)
            for v in by_key.values()
        ):
            headline_pending = False  # the filler already put the same sentence in a slot
        if headline_pending and not title_plan_s.get("headline_slot"):
            # No planned headline slot: a free kicker / subtitle line of the page that holds the sentence takes it
            # (left empty, hidden or still a template placeholder) before a strip is squeezed under the header.
            try:
                hl_u = cjk_units(headline_txt)
                for g in (c_slides_by_no.get(s_idx) or {}).get("slots") or []:
                    if not isinstance(g, dict) or str(g.get("role_hint") or "") not in ("slide_kicker", "cover_subtitle", "subtitle"):
                        continue
                    g_sid = str(g.get("slot_id"))
                    g_cur = _slot_text_of(by_key.get(g_sid))
                    free_g = g_sid in hide_slot_ids or g_cur is None or not g_cur.strip() or g_cur.lstrip().startswith("[")
                    if free_g and float((g.get("budget_u") or [0, 0])[1] or 0) >= 0.9 * hl_u:
                        by_key[g_sid] = headline_txt
                        hide_slot_ids.discard(g_sid)
                        headline_pending = False
                        stats.setdefault("headlines_placed", []).append({"slide": s_idx, "slot": g_sid, "via": "kicker"})
                        break
            except Exception:  # advisory: the strip below still tries
                pass
        # Ghost words behind a title (fading echo such as 'MING JIAOO'): CJK text written into one would print as a
        # second title line over the real one, so it folds into the title it sits on and the ghost is hidden.
        try:
            ghost_slots = [
                g for g in (c_slides_by_no.get(s_idx) or {}).get("slots") or []
                if isinstance(g, dict) and g.get("fade_ghost")
                # a contract from before the label rule may mark a divider's stacked 'Part 1' as a ghost
                and not is_section_label(g.get("text"), g.get("role_hint"))
            ]
            if not ghost_slots:
                # A contract written before ghosts were marked: find them on the page itself.
                live_g: list[dict[str, Any]] = []
                for sid_g, el_g in sp_items:
                    tb_g = el_g.find(f"{{{P_NS}}}txBody")
                    if tb_g is None:
                        continue
                    inf_g = _extract_txbody_info(tb_g)
                    live_g.append({
                        "slot_id": sid_g, "text": inf_g.get("text") or "", "box_pt": list(sp_boxes[sid_g]),
                        "max_pt": inf_g.get("max_pt") or 0.0, "fade_fill": bool(inf_g.get("fade_fill")),
                    })
                mark_fade_ghost_slots(live_g)
                ghost_slots = [g for g in live_g if g.get("fade_ghost")]
            for g_slot in ghost_slots:
                g_sid, host_sid = str(g_slot.get("slot_id")), str(g_slot.get("ghost_of") or "")
                g_txt = _slot_text_of(by_key.get(g_sid))
                if g_sid in hide_slot_ids or not g_txt or not g_txt.strip() or not has_cjk(g_txt):
                    continue
                host_val = by_key.get(host_sid) if host_sid and host_sid not in hide_slot_ids else None
                host_txt = _slot_text_of(host_val) if host_val is not None else None
                if not host_sid or host_sid in hide_slot_ids:
                    merged_txt = None
                else:
                    merged_txt = join_title_parts(g_txt, host_txt or "")
                    by_key[host_sid] = _slot_with_text(host_val, merged_txt) if host_val is not None else merged_txt
                    # The longer line must not run under the picture the filler put on its right: narrow the box
                    # to the picture's visible edge so the fit sizes the title for the room it really has.
                    host_el_g = dict(sp_items).get(host_sid)
                    if host_el_g is not None and host_sid in sp_boxes:
                        hide_p_g = {int(x) for x in sl_spec.get("hide_pics") or [] if str(x).lstrip("-").isdigit()}
                        vis_g = []
                        for pk_g, pv_g in (sl_spec.get("pics") or {}).items():
                            pi_g = _as_int(pk_g)
                            if pi_g is None or pi_g in hide_p_g or not (0 <= pi_g < len(pic_items)) or not isinstance(pv_g, dict) or pv_g.get("hide"):
                                continue
                            vb_g = visible_picture_box(pv_g.get("src"), str(pv_g.get("fit") or "cover"), pic_items[pi_g][1])
                            if vb_g is not None:
                                vis_g.append(vb_g)
                        new_right_g = title_room_right(sp_boxes[host_sid], vis_g)
                        if new_right_g is not None:
                            hb_g = sp_boxes[host_sid]
                            _shift_shape_world_pt(host_el_g, dw=new_right_g - (hb_g[0] + hb_g[2]))
                            sp_boxes[host_sid] = (hb_g[0], hb_g[1], new_right_g - hb_g[0], hb_g[3])
                by_key.pop(g_sid, None)
                hide_slot_ids.add(g_sid)
                spec_warnings.append(
                    f"Slide {s_idx}: {g_sid} 是主标题 {host_sid or '?'} 背后半透明渐隐的装饰字（模板原文「{g_slot.get('text')}」），"
                    f"写中文会和主标题叠印成重影：已隐藏 {g_sid}"
                    + (f"，把「{g_txt.strip()}」并进 {host_sid}（现为「{merged_txt}」）" if merged_txt else "")
                    + f"。以后整句标题只写 {host_sid or '主标题位'}；要留装饰字就只写同一标题的英文或拼音"
                )
                stats.setdefault("ghost_text_folded", []).append({"slide": s_idx, "slot": g_sid, "into": host_sid})
        except Exception:  # advisory: never break the rewrite
            pass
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
            # Nudge down any cover subtitle shape vertically collided by an expanded merged cover headline
            if s_idx == 1:
                sp_map_cov = dict(sp_items)
                for m_op in c_plan.get("merge_ops") or []:
                    lead_id_m = m_op.get("lead_slot_id")
                    mbx_m = sp_boxes.get(str(lead_id_m)) if lead_id_m else None
                    if not mbx_m:
                        continue
                    mx0, my0, mw0, mh0 = mbx_m
                    for o_sid_m, o_sp_m in sp_items:
                        if o_sid_m == lead_id_m or o_sid_m in auto_merged_remove_ids or o_sid_m in hide_slot_ids:
                            continue
                        obx_m = sp_boxes.get(o_sid_m)
                        if not obx_m:
                            continue
                        ox0, oy0, ow0, oh0 = obx_m
                        ix_m = min(mx0 + mw0, ox0 + ow0) - max(mx0, ox0)
                        iy_m = min(my0 + mh0, oy0 + oh0) - max(my0, oy0)
                        if ix_m > 12.0 and iy_m > 3.0 and oh0 < mh0 * 0.85 and oy0 >= my0 - 12.0:
                            dy_push = (my0 + mh0 + 8.0) - oy0
                            if 0.0 < dy_push <= 85.0 and o_sid_m in sp_map_cov:
                                _shift_shape_world_pt(sp_map_cov[o_sid_m], dy=dy_push)
                                sp_boxes[o_sid_m] = (ox0, oy0 + dy_push, ow0, oh0)

        # Move nav highlight BEFORE hiding unused trailing nav tabs (e.g. S067 P23 where active pill/arrow starts on hidden tab #4!)
        pre_nav_rec: Optional[dict[str, Any]] = None
        try:
            all_pre_slots = [(sid_p, el_p, sp_boxes[sid_p]) for sid_p, el_p in sp_items if sid_p in sp_boxes]
            pre_nav_rec = _move_nav_highlight_on_slide(
                s_idx, sl_spec, spec, c_data, sp_tree, all_pre_slots, ph_boxes_s,
            )
        except Exception:  # advisory: never break the rewrite
            pre_nav_rec = None

        for idx, (sid, sp_el) in enumerate(sp_items):
            if sid in auto_merged_remove_ids:
                stats["slots_hidden"] += 1
                continue
            orig_tx_b = sp_el.find(f"{{{P_NS}}}txBody")
            orig_sp_txt = "".join(t.text or "" for t in orig_tx_b.findall(f".//{{{A_NS}}}t")).strip() if orig_tx_b is not None else ""
            orig_slot_texts[sid] = orig_sp_txt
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
                    has_explicit_col = (
                        isinstance(sp_val, dict)
                        and (
                            bool(sp_val.get("col") or sp_val.get("color"))
                            or (
                                isinstance(sp_val.get("t"), list)
                                and any(isinstance(x, dict) and bool(x.get("col") or x.get("color")) for x in sp_val["t"])
                            )
                        )
                    )
                    if has_explicit_col:
                        nv_col = sp_el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
                        if nv_col is not None and nv_col.get("id"):
                            user_colored_shape_ids_by_slide.setdefault(s_idx, set()).add(str(nv_col.get("id")))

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
                    if (dw_d <= 0.0 and dh_d <= 0.0) or area_d > 28000.0:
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
                        and dh_d <= max(84.0, hh * 2.4 + 20.0)
                        and -18.0 <= gap_left <= 42.0
                        and abs(dcy - hcy) <= max(24.0, hh * 0.85)
                        and not any(
                            -18.0 <= (kx0 - (dx0 + dw_d)) <= 42.0 and abs(dcy - (ky0 + kh_k * 0.5)) <= max(24.0, kh_k * 0.85)
                            for _ksid, _kel, (kx0, ky0, _kw_k, kh_k) in kept_slot_items
                        )
                    )
                    if is_backing_capsule or is_left_bullet_icon:
                        to_remove_els.append(d_el)

        # Surplus TOC entries: drop each one's own decoration (ring/icon/pedestal) and re-centre a one-row TOC.
        drop_cfg = sl_spec.get("drop_entries")
        if isinstance(drop_cfg, dict):
            el_by_sid = dict(sp_items)
            listed = [str(x) for x in list(drop_cfg.get("keep") or []) + list(drop_cfg.get("drop") or []) if str(x) in el_by_sid]
            # Only entries really hidden on this page are dropped: an entry the author chose to fill again stays.
            drop_e = [x for x in dict.fromkeys(listed) if el_by_sid[x] in to_remove_els]
            keep_e = [x for x in dict.fromkeys(listed) if el_by_sid[x] not in to_remove_els]
            extra_txt = [str(x).strip() for x in drop_cfg.get("extra") or [] if str(x).strip()] if not drop_e else []
            if keep_e and (drop_e or extra_txt):
                entries_d = [(el_by_sid[s_e], sp_boxes[s_e], s_e in drop_e) for s_e in keep_e + drop_e]
                entry_els = {e_d[0] for e_d in entries_d}
                slide_area_pt2 = max(1.0, float(slide_size_pt[0]) * float(slide_size_pt[1]))
                cand_shapes = [
                    (d_el, dbx) for _d_ln, d_el, dbx in nontext_decor_nodes if dbx[2] * dbx[3] <= 0.2 * slide_area_pt2
                ]
                # Hidden numbers/subtitles of dropped entries still count: they prove the per-entry repetition.
                cand_shapes += [(el_t, sp_boxes[sid_t]) for sid_t, el_t in sp_items if el_t not in entry_els]
                # Connector lines (entry underlines / leader lines) are not collected as decoration elsewhere.
                cand_shapes += [(el_c, bx_c) for ln_c, el_c, bx_c in _iter_tree_world(sp_tree, ph_boxes=ph_boxes_s) if ln_c == "cxnSp"]
                frames_pt = [
                    dbx for _d_ln, _d_el, dbx in nontext_decor_nodes
                    if 0.04 * slide_area_pt2 <= dbx[2] * dbx[3] <= 0.9 * slide_area_pt2
                ]
                # Panels and bars drawn on the slide's layout bound the list as well.
                for lay_part in [t_p for t_p in r_map.values() if t_p.startswith("ppt/slideLayouts/")][:1]:
                    try:
                        lay_tree = ET.fromstring(zmap[lay_part]).find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
                    except (KeyError, ET.XMLSyntaxError):
                        lay_tree = None
                    if lay_tree is not None:
                        frames_pt += [
                            lbx for _l_ln, l_el, lbx in _iter_tree_world(lay_tree)
                            if l_el.find(f".//{{{P_NS}}}nvPr/{{{P_NS}}}ph") is None and lbx[2] * lbx[3] <= 0.9 * slide_area_pt2
                        ]
                fit = plan_toc_fit(
                    entries_d, cand_shapes, n_extra=len(extra_txt),
                    slide_size=(float(slide_size_pt[0]), float(slide_size_pt[1])), frames=frames_pt,
                )
                for el_r in fit["remove"]:
                    if el_r not in to_remove_els:
                        to_remove_els.append(el_r)
                stats["toc_entry_shapes_removed"] = stats.get("toc_entry_shapes_removed", 0) + len(fit["remove"])
                if extra_txt and not fit["clones"]:
                    stats.setdefault("toc_clone_skipped", []).append({"slide": s_idx, "reason": fit["note"] or "no_plan"})
                sid_by_el = {el_x: sid_x for sid_x, el_x in sp_items}
                num_rank = {str(k): int(v) for k, v in (drop_cfg.get("numbers") or {}).items() if str(v).isdigit()}
                n_cloned = 0
                for c_i, cl in enumerate(fit["clones"]):
                    if c_i >= len(extra_txt):
                        break
                    leaf_map = clone_entry_shapes(
                        [k for k in cl["keys"] if k not in to_remove_els], cl["dx"], cl["dy"], sp_tree, sl_root
                    )
                    if not leaf_map:
                        stats.setdefault("toc_clone_skipped", []).append({"slide": s_idx, "reason": "inherited_position"})
                        break
                    for src_el, dup_el in leaf_map.items():
                        src_sid = sid_by_el.get(src_el)
                        if src_el is cl["keys"][0]:
                            set_plain_text(dup_el, extra_txt[c_i])
                        elif src_sid is not None and src_sid in num_rank:
                            src_txt = "".join(t.text or "" for t in src_el.iter(f"{{{A_NS}}}t"))
                            set_plain_text(dup_el, renumber_chapter_token(src_txt, int(cl["rank"])))
                        elif src_sid is not None:
                            set_plain_text(dup_el, "")  # a copied subtitle would repeat the previous entry's words
                    n_cloned += 1
                stats["toc_entries_cloned"] = stats.get("toc_entries_cloned", 0) + n_cloned
                stats["toc_entry_shapes_moved"] = stats.get("toc_entry_shapes_moved", 0) + shift_shapes(
                    [(el_s, dx_s, dy_s) for el_s, dx_s, dy_s in fit["shifts"] if el_s not in to_remove_els], sp_tree
                )
        else:
            # Elastic cards: cards the author left empty (head and body hidden) lose their frame, banner and icon,
            # and the kept cards close up around the row's centre (never an empty box mid-row).
            try:
                el_by_sid_c = dict(sp_items)
                card_ids = [x for x in card_entries(list(c_sl_entry.get("slots") or [])) if x in el_by_sid_c]
                entries_c = [(el_by_sid_c[x], sp_boxes[x], el_by_sid_c[x] in to_remove_els) for x in card_ids]
                if len(entries_c) >= 3 and any(e_c[2] for e_c in entries_c) and not all(e_c[2] for e_c in entries_c):
                    area_c = max(1.0, float(slide_size_pt[0]) * float(slide_size_pt[1]))
                    entry_els_c = {e_c[0] for e_c in entries_c}
                    cand_c = [(d_el, dbx) for _d_ln, d_el, dbx in nontext_decor_nodes if dbx[2] * dbx[3] <= 0.2 * area_c]
                    cand_c += [(el_t, sp_boxes[sid_t]) for sid_t, el_t in sp_items if el_t not in entry_els_c]
                    plan_c = plan_card_drop(entries_c, cand_c)
                    text_els_c = {el_t for _sid_t, el_t in sp_items}
                    # A dropped card still holding words (its body was filled) is not empty: leave the row alone.
                    if plan_c["remove"] and not any(k in text_els_c and k not in to_remove_els for k in plan_c["remove"]):
                        removed_c = [k for k in plan_c["remove"] if k not in to_remove_els]
                        moved_c = shift_shapes(
                            [(el_s, dx_s, dy_s) for el_s, dx_s, dy_s in plan_c["shifts"] if el_s not in to_remove_els],
                            sp_tree,
                        )
                        to_remove_els.extend(removed_c)
                        stats.setdefault("cards_dropped", []).append({
                            "slide": s_idx,
                            "cards": [x for x, e_c in zip(card_ids, entries_c) if e_c[2]],
                            "shapes_removed": len(removed_c),
                            "shapes_moved": moved_c,
                        })
            except Exception:  # noqa: BLE001 - an unplannable row stays as the template drew it
                pass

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
            # Borders, shadow plates, corner brackets and decoration-only groups around the hidden photo go too:
            # a hidden picture must not leave an empty frame (t1 slide 6 black empty photo frames).
            if not (0 <= hidden_pi < len(pic_items)):
                return
            if not frame_world_boxes:
                frame_world_boxes.update(pic_world_boxes(sp_tree))
            hidden_now = set(hide_pic_ids) | coext_removed_pic_ids | {hidden_pi}
            keep_bx: list[tuple[float, float, float, float]] = [
                kb for _ks, kel, kb in kept_slot_items if kel not in to_remove_els
            ]
            keep_bx += [cb for c_i, cb in enumerate(chart_boxes) if c_i not in {int(x) for x in sl_spec.get("hide_charts", [])}]
            keep_bx += [tb for t_i, tb in enumerate(table_boxes) if t_i not in {int(x) for x in sl_spec.get("hide_tables", [])}]
            keep_bx += [
                pb_k for pk, (pel_k, pb_k) in enumerate(pic_items)
                if pk not in hidden_now and pel_k not in to_remove_els
                and not pic_layer_meta[pk]["is_primary_bg"] and (pb_k[2] * pb_k[3]) < 0.45 * s_area_total
            ]
            for fr_el in picture_frame_shapes(
                pic_items[hidden_pi][0], pbx, sp_tree,
                slide_area=s_area_total, removed=to_remove_els, keep_boxes=keep_bx, boxes=frame_world_boxes,
            ):
                if fr_el not in to_remove_els:
                    to_remove_els.append(fr_el)
                    stats["pic_frames_removed"] = stats.get("pic_frames_removed", 0) + 1

        frame_world_boxes: dict[ET._Element, tuple[float, float, float, float]] = {}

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
                c_pic_by_idx = {
                    int(rp_item["pic_idx"]): rp_item
                    for rp_item in (c_sl_entry.get("replaceable_pics") or [])
                    if isinstance(rp_item, dict) and "pic_idx" in rp_item
                }
                c_pic_rec = c_pic_by_idx.get(pi)
                is_stage_floor_or_ribbon = (
                    p_box[2] >= 0.80 * slide_size_pt[0]
                    and p_box[3] <= 0.44 * slide_size_pt[1]
                    and (p_box[1] <= 0.18 * slide_size_pt[1] or p_box[1] + p_box[3] >= 0.80 * slide_size_pt[1])
                )
                is_non_replaceable_bg_or_decor = (
                    is_primary_bg_layer
                    or c_area_cur >= 0.62 * s_area_total
                    or is_stage_floor_or_ribbon
                    or (c_pic_rec is not None and c_pic_rec.get("role") in ("backdrop_photo", "lighting_overlay", "decor_or_icon", "donor_backdrop_overlay"))
                )
                if is_non_replaceable_bg_or_decor:
                    spec_warnings.append(
                        f"Slide {s_idx} pic {pi} is a non-replaceable background/decorative layer and was preserved untouched."
                    )
                    continue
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
                            if pic_top.getparent() is sp_tree:
                                sp_children = list(sp_tree)
                                pic_dom_pos = sp_children.index(pic_top)
                                earliest_pos: Optional[int] = None
                                overlapped_text_els: list[ET._Element] = []
                                promote_text_tops: list[ET._Element] = []
                                px0, py0, pw_p, ph_p = p_box
                                for idx_ks, (ksid_z, kel_z, (kx0, ky0, kw_k, kh_k)) in enumerate(list(kept_slot_items)):
                                    if (kw_k * kh_k) >= 0.45 * s_area_total:
                                        continue
                                    k_txt = "".join(t.text or "" for t in kel_z.findall(f".//{{{A_NS}}}t")).strip()
                                    if not k_txt:
                                        continue
                                    ix = max(0.0, min(px0 + pw_p, kx0 + kw_k) - max(px0, kx0))
                                    iy = max(0.0, min(py0 + ph_p, ky0 + kh_k) - max(py0, ky0))
                                    ov_ratio = (ix * iy) / max(1.0, kw_k * kh_k)
                                    if ov_ratio < 0.06:
                                        continue
                                    k_top = kel_z
                                    while k_top.getparent() is not None and k_top.getparent() is not sp_tree:
                                        k_top = k_top.getparent()
                                    if k_top.getparent() is not sp_tree or k_top is pic_top:
                                        continue
                                    # First choice: if text sits just above pic card and overlaps its top edge by <=48pt, nudge text up into open margin
                                    btm_ov = (ky0 + kh_k) - py0
                                    if ky0 < py0 - 4.0 and 0.0 < btm_ov <= 48.0:
                                        ceil_y = 16.0
                                        for _osid_u, oel_u, (ox_u, oy_u, ow_u, oh_u) in kept_slot_items:
                                            if oel_u is kel_z:
                                                continue
                                            if min(kx0 + kw_k, ox_u + ow_u) - max(kx0, ox_u) > 6.0 and (oy_u + oh_u) <= ky0 + 2.0:
                                                ceil_y = max(ceil_y, oy_u + oh_u + 6.0)
                                        need_up = btm_ov + 6.0
                                        if (ky0 - ceil_y) >= need_up:
                                            _shift_shape_world_pt(kel_z, dy=-need_up)
                                            kept_slot_items[idx_ks] = (ksid_z, kel_z, (kx0, ky0 - need_up, kw_k, kh_k))
                                            continue
                                    sp_children = list(sp_tree)
                                    pic_dom_pos = sp_children.index(pic_top)
                                    k_pos = sp_children.index(k_top)
                                    if pic_dom_pos > k_pos:
                                        if can_move_pic:
                                            overlapped_text_els.append(kel_z)
                                            if earliest_pos is None or k_pos < earliest_pos:
                                                earliest_pos = k_pos
                                        elif len(k_top.findall(f".//{{{P_NS}}}pic")) == 0 and k_top not in promote_text_tops:
                                            promote_text_tops.append(k_top)
                                if can_move_pic and earliest_pos is not None:
                                    anchor_before = list(sp_tree)[earliest_pos]
                                    sp_tree.remove(pic_top)
                                    sp_tree.insert(list(sp_tree).index(anchor_before), pic_top)
                                    if not is_cutout_result:
                                        _dim_demoted_picture_for_contrast(pic_el, overlapped_text_els)
                                elif promote_text_tops:
                                    for kt_p in promote_text_tops:
                                        sp_tree.remove(kt_p)
                                        pic_idx_now = list(sp_tree).index(pic_top)
                                        sp_tree.insert(pic_idx_now + 1, kt_p)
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
            live_boxes_pre = {el_lb: bx_lb for _ln_lb, el_lb, bx_lb in _iter_tree_world(sp_tree, ph_boxes=ph_boxes_s)}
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
        # Template logos / seals on cover, TOC and closing pages: spec "emblem" = keep (default) | hide | <image path>.
        try:
            emb_mode = emblem_mode(spec.get("emblem"))
            scene_e = c_scenes_by_no.get(s_idx, "")
            is_bookend_e = s_idx == 1 or s_idx == len(slide_parts) or scene_e in ("cover", "toc", "closing")
            # A user's own template keeps its logo by default; "hide" / a path still applies to it (SKILL: keep is
            # only written for the user's own logo).
            if is_bookend_e and (not is_custom_user_template or emb_mode != EMBLEM_KEEP):
                used_pic_ids = {id(pic_items[i][0]) for i in pic_specs if isinstance(i, int) and 0 <= i < len(pic_items)}
                rm_ids_e = {id(e) for e in to_remove_els}

                def _gone_e(el_g: ET._Element) -> bool:
                    while el_g is not None and el_g is not sp_tree:
                        if id(el_g) in rm_ids_e:
                            return True
                        el_g = el_g.getparent()
                    return False

                # Same rule as the delivery gate (template_emblem_kept): logo role / logo-named picture, or a vector
                # seal; never just any text-less square picture (TOC icons, card pictures).
                leaves_e = [lf for lf in world_leaves(zmap, sp_part, sl_root) if not _gone_e(lf[1])]

                def _blob_e(el_b: ET._Element) -> Optional[bytes]:
                    blip_b = el_b.find(f".//{{{A_NS}}}blip")
                    part_b = r_map.get(blip_b.get(f"{{{R_NS}}}embed") or "") if blip_b is not None else None
                    return zmap.get(part_b) if part_b else None

                logos_e = find_logo_marks(
                    leaves_e, slide_size_pt, c_slides_by_no.get(s_idx), exclude=used_pic_ids,
                    blob_of=_blob_e, running_marks=running_logo_marks,
                )
                if logos_e and emb_mode == EMBLEM_KEEP:
                    spec_warnings.append(
                        f"Slide {s_idx}: 有 {len(logos_e)} 个模板自带的校徽/徽标（{scene_e or '封面/封底'}页，位置 "
                        + "、".join(f"({lg['box'][0]:.0f},{lg['box'][1]:.0f}) {lg['box'][2]:.0f}x{lg['box'][3]:.0f}pt" for lg in logos_e)
                        + "）原样保留：不是你的学校/单位就在 rewrite_spec 顶层写 \"emblem\": \"hide\"，"
                        "或 \"emblem\": \"<自己的校徽图片路径>\" 换掉（封面、目录、封底一起换）"
                    )
                elif logos_e and (emb_mode == EMBLEM_HIDE or emblem_media_part is not None):
                    for lg in logos_e:  # one entry per logo position: one user emblem each, never one per piece
                        to_remove_els.extend(e for e in lg["els"] if e not in to_remove_els)
                        if emb_mode == EMBLEM_HIDE:
                            to_remove_els.extend(b for b in lg["backing"] if b not in to_remove_els)
                        elif emblem_media_part is not None:
                            max_sp_id += 1
                            _stamp_user_emblem_on_slide(sp_tree, sl_rels, sp_part, tuple(lg["box"]), max_sp_id)
                            stats["emblems_placed"] += 1
                            stamped_emblem_on_slide = True
                    stats.setdefault("template_logos_" + ("hidden" if emb_mode == EMBLEM_HIDE else "replaced"), []).append(
                        {"slide": s_idx, "count": len(logos_e)}
                    )
                elif emb_mode == "path" and emblem_media_part is None and s_idx == 1:
                    spec_warnings.append(
                        f"emblem: 找不到图片「{spec.get('emblem')}」，校徽没有替换：写存在的图片路径，或写 \"hide\" / \"keep\""
                    )
            elif (
                (running_page_logos or running_logo_aspects) and not is_custom_user_template
                and (emb_mode == EMBLEM_HIDE or emblem_media_part is not None)
            ):
                # Content pages carry the template's brand wordmark too: hide it, or put the user's emblem there.
                rm_ids_r = {id(e) for e in to_remove_els}
                for pic_r in sp_tree.findall(f"{{{P_NS}}}pic"):
                    if id(pic_r) in rm_ids_r:
                        continue
                    blip_r = pic_r.find(f".//{{{A_NS}}}blip")
                    part_r = r_map.get(blip_r.get(f"{{{R_NS}}}embed") or "") if blip_r is not None else None
                    if not part_r:
                        continue
                    if blob_digest(zmap.get(part_r)) not in running_page_logos and not _sister_wordmark(
                        pic_r, zmap.get(part_r), running_logo_aspects, slide_size_pt
                    ):
                        continue
                    to_remove_els.append(pic_r)
                    stats.setdefault("template_page_logos_" + ("hidden" if emb_mode == EMBLEM_HIDE else "replaced"), []).append(s_idx)
                    if emblem_media_part is not None and emb_mode != EMBLEM_HIDE:
                        off_r = pic_r.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm/{{{A_NS}}}off")
                        ext_r = pic_r.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm/{{{A_NS}}}ext")
                        if off_r is not None and ext_r is not None:
                            max_sp_id += 1
                            _stamp_user_emblem_on_slide(sp_tree, sl_rels, sp_part, (
                                int(off_r.get("x", "0")) / EMU_PER_PT, int(off_r.get("y", "0")) / EMU_PER_PT,
                                int(ext_r.get("cx", "0")) / EMU_PER_PT, int(ext_r.get("cy", "0")) / EMU_PER_PT,
                            ), max_sp_id)
                            stats["emblems_placed"] += 1
        except Exception:  # advisory: never break the rewrite
            pass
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
        bad_hide = sorted(i for i in hidden_charts if not 0 <= i < len(chart_frames)) + sorted(
            i for i in hidden_tables if not 0 <= i < len(table_items)
        )
        if bad_hide:
            spec_warnings.append(
                f"Slide {s_idx}: hide_charts / hide_tables 序号 {bad_hide} 超出本页（图表 {len(chart_frames)} 个、"
                f"表格 {len(table_items)} 个），已忽略"
            )
        to_remove_els.extend(chart_frames[i] for i in hidden_charts if 0 <= i < len(chart_frames))
        to_remove_els.extend(table_items[i] for i in hidden_tables if 0 <= i < len(table_items))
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
        live_world_by_el = {el_w: bx_w for _ln_w, el_w, bx_w in _iter_tree_world(sp_tree, ph_boxes=ph_boxes_s)}
        kept_slot_items = [
            (ksid_r, kel_r, live_world_by_el.get(kel_r, sp_boxes.get(ksid_r, kbx_r)))
            for ksid_r, kel_r, kbx_r in kept_slot_items
            if kel_r.getparent() is not None
        ]
        for ksid_r, _kel_r, kbx_r in kept_slot_items:
            sp_boxes[ksid_r] = kbx_r

        # (i) Vertically & horizontally center single badge label inside a <p:grpSp> medallion after its icon pic was removed
        for _ln_g, grp_el, gbx in list(_iter_tree_world(sp_tree, ph_boxes=ph_boxes_s)):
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

            def _seated(kel_s: ET._Element, kbx_s: tuple[float, float, float, float]) -> bool:
                """The text sits on its own filled bar / chip in the same group: it moves with it or not at all
                (r7_clinic S07: six step labels lifted off their blue bars into a hidden collage's space)."""
                par_s = kel_s.getparent()
                if par_s is None or par_s.tag.split("}")[-1] != "grpSp":
                    return False
                cx_s, cy_s = kbx_s[0] + kbx_s[2] * 0.5, kbx_s[1] + kbx_s[3] * 0.5
                for sib in par_s.iter(f"{{{P_NS}}}sp"):
                    if sib is kel_s or any((t.text or "").strip() for t in sib.iter(f"{{{A_NS}}}t")):
                        continue
                    sppr_s = sib.find(f"{{{P_NS}}}spPr")
                    if sppr_s is None or (
                        sppr_s.find(f"{{{A_NS}}}solidFill") is None and sppr_s.find(f"{{{A_NS}}}gradFill") is None
                    ):
                        continue
                    sb = live_world_by_el.get(sib)
                    if (
                        sb is not None
                        and sb[0] - 2.0 <= cx_s <= sb[0] + sb[2] + 2.0
                        and sb[1] - 2.0 <= cy_s <= sb[1] + sb[3] + 2.0
                        and sb[2] * sb[3] <= 8.0 * max(1.0, kbx_s[2] * kbx_s[3])
                    ):
                        return True
                return False

            # Mode A: Directly horizontally-aligned vertical stack beneath OR above each hidden photo
            for px0, py0, pw_p, ph_p in sorted(unfilled_pics, key=lambda b: b[0]):
                py1 = py0 + ph_p
                col_slots = [
                    (ksid, kel, kbx)
                    for ksid, kel, kbx in kept_slot_items
                    if ksid not in moved_sids
                    and kbx[2] < 400.0
                    and not _seated(kel, kbx)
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
            # Room the table may grow into: down to the first kept text / chart / table / picture under it.
            tbl_room_h: Optional[float] = None
            if ti < len(table_boxes):
                tbx_r = table_boxes[ti]
                below_tops = [
                    ob[1]
                    for ob in (
                        [kb for _ks, kel_r, kb in kept_slot_items if kel_r.getparent() is not None
                         and "".join(t.text or "" for t in kel_r.findall(f".//{{{A_NS}}}t")).strip()]
                        + [cb for c_i, cb in enumerate(chart_boxes) if c_i not in hidden_charts]
                        + [tb for t_i, tb in enumerate(table_boxes) if t_i != ti and t_i not in hidden_tables]
                        + [pb for pel_r, pb in pic_items if pel_r.getparent() is not None and pb[2] * pb[3] < 0.6 * s_area_total]
                    )
                    if ob[1] >= tbx_r[1] + tbx_r[3] - 4.0
                    and min(ob[0] + ob[2], tbx_r[0] + tbx_r[2]) - max(ob[0], tbx_r[0]) > 0.2 * min(ob[2], tbx_r[2])
                ]
                floor_y = min(below_tops) - 6.0 if below_tops else slide_size_pt[1] - 24.0
                tbl_room_h = max(tbx_r[3], floor_y - tbx_r[1])
            tbl_report: dict[str, Any] = {}
            if ti not in hidden_tables and ti in tbl_specs and update_table_in_place(
                tbl_el, tbl_specs[ti], font_profile, header_bg_hex=tbl_hdr_hex,
                max_frame_h_pt=tbl_room_h, report=tbl_report,
            ):
                stats["tables_updated"] += 1
                if tbl_report.get("rows_added"):
                    stats["table_rows_added"] = stats.get("table_rows_added", 0) + int(tbl_report["rows_added"])
                if tbl_report.get("rows_dropped"):
                    n_fit_t = int(tbl_report.get("rows_fit") or 0)
                    spec_warnings.append(
                        f"Slide {s_idx} table {ti}: 只放得下 {n_fit_t} 行（含表头，行高≥{_TABLE_MIN_ROW_PT:.0f}pt 才看得清），"
                        f"多出的 {tbl_report['rows_dropped']} 行没有放：拆成两页（第二页同表头接着写）或合并行"
                    )
                    stats.setdefault("table_rows_unplaced", []).append(
                        {"slide": s_idx, "table_idx": ti, "rows_fit": n_fit_t, "rows_dropped": int(tbl_report["rows_dropped"])}
                    )
                if ti < len(table_boxes) and tbl_report.get("rows_added"):
                    ext_t = tbl_el.find(f"{{{P_NS}}}xfrm/{{{A_NS}}}ext")
                    if ext_t is not None:
                        tb_old = table_boxes[ti]
                        table_boxes[ti] = (tb_old[0], tb_old[1], tb_old[2], int(ext_t.get("cy", "0") or 0) / EMU_PER_PT)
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
                        live_tbl_world = {el_tw: bx_tw for _ln_tw, el_tw, bx_tw in _iter_tree_world(sp_tree, ph_boxes=ph_boxes_s)}
                        for ln_hl, el_hl, bx_hl in list(_iter_tree_world(sp_tree, ph_boxes=ph_boxes_s)):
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

        # 4. Native Excel charts (+ chart-over-title collision clearance, 3D pedestal & peak callout badge)
        live_pre_chart_world = {el_pc: bx_pc for _ln_pc, el_pc, bx_pc in _iter_tree_world(sp_tree, ph_boxes=ph_boxes_s)}
        kept_slot_items = [
            (ks_pc, ke_pc, live_pre_chart_world.get(ke_pc, sp_boxes.get(ks_pc, kb_pc)))
            for ks_pc, ke_pc, kb_pc in kept_slot_items
            if ke_pc.getparent() is not None
        ]
        ch_raw = sl_spec.get("charts") or {}
        # A list ("charts": [...]) addresses the slide's charts in order, like keys "0", "1", ...
        ch_items = enumerate(ch_raw) if isinstance(ch_raw, list) else (ch_raw.items() if isinstance(ch_raw, dict) else [])
        ch_specs = {int(k): v for k, v in ch_items if str(k).lstrip("-").isdigit() and isinstance(v, dict)}
        for ci, (c_part, x_part) in enumerate(chart_items):
            if ci in hidden_charts:
                continue
            c_box_i = chart_boxes[ci] if ci < len(chart_boxes) else None
            c_spec_i_opt = ch_specs.get(ci)
            has_overlapping_header_slot = False

            # Chart-over-title collision auto-clearance across EVERY visible chart <p:graphicFrame>
            if c_box_i is not None and ci < len(chart_frames) and c_box_i[3] >= 60.0:
                cx0_b, cy0_b, cw_b, ch_b = c_box_i
                is_rewritten_typed_chart = bool(
                    isinstance(c_spec_i_opt, dict)
                    and c_spec_i_opt.get("chart_type") not in (None, "", "auto")
                )
                max_hdr_clear_y = cy0_b
                for ks_h, ke_h, (kx0_h, ky0_h, kw_h, kh_h) in kept_slot_items:
                    if ke_h.getparent() is None or (kw_h * kh_h) >= 0.35 * s_area_total:
                        continue
                    txt_h = "".join(t.text or "" for t in ke_h.findall(f".//{{{A_NS}}}t")).strip()
                    if not txt_h:
                        continue
                    bp_h = ke_h.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr")
                    if bp_h is not None and (bp_h.get("vert") or "horz") not in ("horz", ""):
                        continue
                    # Ignore stale unrewritten pie-callout labels sitting deep inside a typed chart plot area
                    if (
                        is_rewritten_typed_chart
                        and ks_h not in rewritten_slot_ids
                        and kw_h < cw_b * 0.58
                        and ky0_h >= cy0_b + 10.0
                        and (ky0_h + kh_h * 0.5) >= cy0_b + 22.0
                    ):
                        continue
                    x_ov = min(cx0_b + cw_b, kx0_h + kw_h) - max(cx0_b, kx0_h)
                    min_w_pair = min(cw_b, kw_h)
                    if min_w_pair <= 1.0 or x_ov < 0.30 * min_w_pair:
                        continue
                    sp_bottom = ky0_h + kh_h
                    if ky0_h <= cy0_b + 32.0 and ky0_h >= cy0_b - 58.0 and kh_h <= 65.0:
                        has_overlapping_header_slot = True
                    if ky0_h <= cy0_b + 24.0 and sp_bottom > cy0_b - 4.0 and kh_h <= 65.0:
                        has_overlapping_header_slot = True
                        max_hdr_clear_y = max(max_hdr_clear_y, sp_bottom + 6.0)

                if max_hdr_clear_y > cy0_b + 0.5:
                    delta_y = round(max_hdr_clear_y - cy0_b, 2)
                    dh_shrink = round(min(delta_y, ch_b * 0.35), 2)
                    _shift_shape_world_pt(chart_frames[ci], dy=delta_y, dh=-dh_shrink)
                    c_box_i = (cx0_b, round(cy0_b + delta_y, 2), cw_b, round(ch_b - dh_shrink, 2))
                    if ci < len(chart_boxes):
                        chart_boxes[ci] = c_box_i
                    stats["charts_collision_nudged"] = stats.get("charts_collision_nudged", 0) + 1

            if ci not in ch_specs:
                # Scrub preset legend/title text on unrewritten decorative mini-charts so preset labels never leak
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
                    c_issues = validate_chart_data(c_spec_i, reject_all_zero=True)
                    if c_issues:
                        chart_data_errors.append({"slide": s_idx, "chart_idx": ci, "issues": c_issues})
                        continue
            chart_notes: list[str] = []
            chart_bd = None
            try:  # what the page shows behind the frame (the gate's own resolver), for line width / series contrast
                if ci < len(chart_frames):
                    chart_bd = _chart_fit.frame_backdrop(zmap, sp_part, sl_root, chart_frames[ci])
            except Exception:  # noqa: BLE001  (advisory: no backdrop, no contrast fix)
                chart_bd = None
            orig_was_radial_chart = False
            try:  # how many categories the template chart drew (a one-bar chart leaves room beside its bar)
                orig_ch_rt = ET.fromstring(zmap[c_part])
                orig_was_radial_chart = any(
                    orig_ch_rt.find(f".//{{{C_NS}}}{ptag}") is not None
                    for ptag in ("pieChart", "pie3DChart", "doughnutChart", "ofPieChart")
                )
                n_cat_tpl = max(
                    (len(i.get("old_vals") or []) for i in _chart_fit.series_infos(orig_ch_rt)),
                    default=0,
                )
            except Exception:  # noqa: BLE001
                n_cat_tpl = 0
            chart_ok = update_chart_in_place(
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
                notes=chart_notes,
                slide_w_pt=slide_size_pt[0],
                deck_state=deck_chart_kinds,
                page=s_idx,
                backdrop=chart_bd,
            )
            for c_note in chart_notes:
                spec_warnings.append(f"Slide {s_idx} chart {ci}: {c_note}")
                stats.setdefault("chart_text_unplaced", []).append({"slide": s_idx, "chart_idx": ci, "note": c_note})
            if chart_ok:
                stats["charts_updated"] += 1
                req_ct_l = str((c_spec_i or {}).get("chart_type") or "").strip().lower() if isinstance(c_spec_i, dict) else ""
                explicit_non_radial = (
                    orig_was_radial_chart
                    and req_ct_l not in ("", "auto", "pie", "pie_2d", "pie_3d", "doughnut", "donut", "doughnut_2d", "doughnut_kpi")
                )
                if (
                    ci < len(chart_frames) and c_box_i is not None
                    and (any(str(n).startswith("chart_type auto：") for n in chart_notes) or explicit_non_radial)
                ):
                    n_left = _drop_retyped_chart_leftovers(sl_root, chart_frames[ci], c_box_i)
                    if n_left:
                        stats["chart_leftovers_removed"] = stats.get("chart_leftovers_removed", 0) + n_left
                n_cat_new = len(c_spec_i.get("categories") or []) if isinstance(c_spec_i, dict) else 0
                if c_box_i is not None and n_cat_tpl and n_cat_new > n_cat_tpl:
                    try:
                        if _clear_plot_for_side_labels(zmap, c_part, c_box_i, kept_slot_items):
                            stats["chart_plots_narrowed"] = stats.get("chart_plots_narrowed", 0) + 1
                    except Exception:  # noqa: BLE001 - advisory
                        pass
                # Auto-remove floating donor pie-callout text boxes colliding inside rewritten standalone chart plot box
                if isinstance(c_spec_i, dict) and c_spec_i.get("chart_type") not in (None, "", "auto") and c_box_i is not None:
                    cx0_o, cy0_o, cw_o, ch_o = c_box_i
                    for sid_co, sp_co in sp_items:
                        if sp_co.getparent() is None or sid_co in hide_slot_ids:
                            continue
                        raw_cv = by_key.get(sid_co)
                        if isinstance(raw_cv, dict) and raw_cv.get("keep_over_chart"):
                            continue
                        cv_txt = raw_cv.get("t") if isinstance(raw_cv, dict) else raw_cv
                        if isinstance(cv_txt, list):
                            cv_txt = "".join(str(x) for x in cv_txt)
                        if cv_txt and (
                            (isinstance(raw_cv, dict) and len(raw_cv) > 1)
                            or re.sub(r"\s+", "", str(cv_txt)) != re.sub(r"\s+", "", orig_slot_texts.get(sid_co, ""))
                        ):
                            # the spec wrote this callout itself (r7_clinic S06: "58% 非常满意" beside the donut);
                            # only the template's own leftover callouts go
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

        if headline_pending:
            t_sid_hl = str(title_plan_s.get("title_slot") or "")
            t_box_hl = sp_boxes.get(t_sid_hl) if t_sid_hl else None
            max_sp_id += 1
            hl_box = place_headline_strip(
                sp_tree,
                headline_txt,
                slide_size_pt,
                shape_id=max_sp_id,
                font_family=str(fp_coerced.get("heading_ea") or fp_coerced.get("body_bold_ea") or "HarmonyOS Sans SC Bold"),
                color_hex="F8FAFC" if slide_is_dark else "1F2937",
                anchor_x=t_box_hl[0] if t_box_hl else None,
                ph_boxes=ph_boxes_s,
            )
            if hl_box is not None:
                stats.setdefault("headlines_placed", []).append({"slide": s_idx, "strip_box": list(hl_box)})
            else:
                spec_warnings.append(headline_unplaced_fix(
                    s_idx, headline_txt, list(c_sl_entry.get("slots") or []), by_key, hide_slot_ids,
                    title_plan_s, c_scenes_by_no.get(s_idx, "") or "",
                ))
                stats.setdefault("headlines_unplaced", []).append(s_idx)

        # Text the fit shrank below the gate's readability floor: say so now, with the character count that fits the
        # frame at the readable size (a one-pass filler shortens it instead of meeting small_body_text at the gate).
        try:
            roles_sw = {
                str(sm.get("slot_id")): str(sm.get("role_hint") or "")
                for sm in (c_sl_entry.get("slots") or []) if isinstance(sm, dict)
            }
            live_sw = {el_w: bx_w for _l_w, el_w, bx_w in _iter_tree_world(sp_tree, ph_boxes=ph_boxes_s)}
            written_sw = [
                (k_sid, k_el, live_sw.get(k_el, k_bx)) for k_sid, k_el, k_bx in kept_slot_items
                if k_sid in rewritten_slot_ids and k_el.getparent() is not None
            ]
            tables_sw = [
                (t_i, t_el, live_sw.get(t_el, table_boxes[t_i] if t_i < len(table_boxes) else (0.0, 0.0, 0.0, 0.0)))
                for t_i, t_el in enumerate(table_items) if t_i in tbl_specs and t_i not in hidden_tables
            ]
            for rec_sw in slide_shrink_records(
                s_idx, c_scenes_by_no.get(s_idx, ""), written_sw, roles_sw, slide_size_pt, tables_sw,
                n_slides=len(slide_parts), spec_vals=by_key,
            ):
                spec_warnings.append(rec_sw["msg"])
                stats.setdefault("text_below_gate", []).append(shrink_stat(rec_sw))
        except Exception:  # advisory: never break the rewrite
            pass

        # Nav bar: record pre-hide highlight move, or retry on kept_slot_items if pre-hide did not move.
        try:
            nav_rec = pre_nav_rec
            if nav_rec is None or (not nav_rec.get("moved") and nav_rec.get("how") != "already_active"):
                nav_rec = _move_nav_highlight_on_slide(
                    s_idx, sl_spec, spec, c_data, sp_tree, kept_slot_items, ph_boxes_s,
                )
            if nav_rec is not None:
                stats.setdefault("nav_highlight", []).append(nav_rec)
        except Exception:  # advisory: never break the rewrite
            pass

        nowrap_number_badges(sl_root)
        try:  # template animations (also mc:AlternateContent-wrapped) go: they may point at shapes hidden above
            from ..assembler.ooxml_splicer import strip_slide_timing

            n_tm = strip_slide_timing(sl_root)
            if n_tm:
                stats["timing_stripped"] = int(stats.get("timing_stripped", 0)) + n_tm
        except Exception:  # noqa: BLE001 - advisory
            pass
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

    # Global post-font-normalization pass across ALL slides:
    # (a) Chart-over-title collision clearance on slides omitted from per_slide_specs
    # (b) Anti-orphan-wrap & anti-clipping typography auto-fit (including untouched TOC/divider headers like CONTENT)
    # (c) Full-luminance-range WCAG contrast self-healing across <p:sp> and <a:tbl> cells
    s_area_global = max(1.0, slide_size_pt[0] * slide_size_pt[1])
    for _s_idx_g, sp_part_g in enumerate(slide_parts, start=1):
        sl_root_g = ET.fromstring(zmap[sp_part_g])
        rels_p_g = _rels_path(sp_part_g)
        sl_rels_g = ET.fromstring(zmap[rels_p_g]) if rels_p_g in zmap else ET.Element(f"{{{REL_NS}}}Relationships")
        nudged_g = 0
        if not per_slide_specs.get(_s_idx_g):
            sp_tree_g = sl_root_g.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            if sp_tree_g is not None:
                items_g = list(_iter_tree_world(sp_tree_g))
                txt_sps_g = [
                    (el_g, bx_g)
                    for ln_g, el_g, bx_g in items_g
                    if ln_g == "sp"
                    and (bx_g[2] * bx_g[3]) < 0.35 * s_area_global
                    and bx_g[3] <= 65.0
                    and "".join(t.text or "" for t in el_g.findall(f".//{{{A_NS}}}t")).strip()
                    and (
                        el_g.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr") is None
                        or (el_g.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr").get("vert") or "horz") in ("horz", "")
                    )
                ]
                for ln_g, gf_g, (cx_g, cy_g, cw_g, ch_g) in items_g:
                    if ln_g != "graphicFrame" or gf_g.find(f".//{{{C_NS}}}chart") is None or ch_g < 60.0:
                        continue
                    max_y_g = cy_g
                    for _sp_g, (kx_g, ky_g, kw_g, kh_g) in txt_sps_g:
                        x_ov_g = min(cx_g + cw_g, kx_g + kw_g) - max(cx_g, kx_g)
                        min_w_g = min(cw_g, kw_g)
                        if min_w_g <= 1.0 or x_ov_g < 0.30 * min_w_g:
                            continue
                        if ky_g <= cy_g + 24.0 and (ky_g + kh_g) > cy_g - 4.0:
                            max_y_g = max(max_y_g, ky_g + kh_g + 6.0)
                    if max_y_g > cy_g + 0.5:
                        dy_g = round(max_y_g - cy_g, 2)
                        dh_g = round(min(dy_g, ch_g * 0.35), 2)
                        _shift_shape_world_pt(gf_g, dy=dy_g, dh=-dh_g)
                        nudged_g += 1
        slide_is_dark_g = _detect_slide_dark_stage(sl_root_g, font_profile, slide_size_pt)
        hint_clean_g = str(resolved_style_hint or "").strip()
        if not hint_clean_g or hint_clean_g.lower() == "auto":
            slide_style_seed_g = f"eva_{'dark' if slide_is_dark_g else 'light'}:#{tpl_brand_hex}"
        else:
            slide_style_seed_g = hint_clean_g
        pal_for_slide_g = get_palette(
            slide_style_seed_g,
            mode="flagship_3d" if slide_is_dark_g else "scientific",
        )
        autofit_cnt_g = _autofit_slide_typography_anti_orphan(
            zmap,
            sp_part_g,
            sl_root_g,
            sl_rels_g,
            slide_size_pt,
        )
        try:
            relieved_g = _relieve_header_collisions(sl_root_g)
        except Exception:  # noqa: BLE001 - advisory
            relieved_g = 0
        if relieved_g:
            stats["header_titles_shrunk"] = stats.get("header_titles_shrunk", 0) + relieved_g
            autofit_cnt_g += relieved_g
        try:
            twins_g = _sync_twin_text_layers(sl_root_g)
        except Exception:  # noqa: BLE001 - advisory
            twins_g = 0
        if twins_g:
            stats["twin_text_layers_synced"] = stats.get("twin_text_layers_synced", 0) + twins_g
            autofit_cnt_g += twins_g
        healed_cnt_g = _heal_slide_local_text_contrast(
            zmap,
            sp_part_g,
            sl_root_g,
            sl_rels_g,
            slide_size_pt,
            pal_for_slide_g,
            protected_shape_ids=user_colored_shape_ids_by_slide.get(_s_idx_g),
        )
        stats["charts_collision_nudged"] = stats.get("charts_collision_nudged", 0) + nudged_g
        stats["typography_shapes_autofitted"] = stats.get("typography_shapes_autofitted", 0) + autofit_cnt_g
        stats["contrast_runs_healed"] = stats.get("contrast_runs_healed", 0) + healed_cnt_g
        if nudged_g > 0 or autofit_cnt_g > 0 or healed_cnt_g > 0:
            zmap[sp_part_g] = ET.tostring(sl_root_g, xml_declaration=True, encoding="UTF-8", standalone="yes")

    stats["privacy_sanitize"] = sanitize_pptx_zmap(
        zmap,
        title=str(spec.get("title") or "OpenPPT Presentation"),
        strip_corner_logos=not is_custom_user_template or bool(spec.get("strip_corner_logos", False)),
    )
    slim_stats = _slim_oversized_package_media(zmap)
    stats["media_slimmed"] = slim_stats["media_slimmed"]
    stats["media_bytes_saved"] = slim_stats["media_bytes_saved"]
    vendor_scrub = _run_vendor_scrub(zmap)
    if vendor_scrub is not None:
        stats["vendor_scrub"] = vendor_scrub

    # Last structural pass: every removal above (hide_pics / hide_slots, scrubs, TOC drops, sanitizer logos) may have
    # left a connector glued to a deleted shape, which PowerPoint refuses to open (MISSING_CONNECTOR_TARGET).
    stats["connector_heal"] = heal_package_connectors(zmap, prior_connector_ids)
    pp_heal = heal_powerpoint_blockers(zmap)
    if any(pp_heal.values()):
        stats["powerpoint_blocker_heal"] = pp_heal
    stats.pop("_defocused_bg_parts", None)
    dest_p.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(str(dest_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    c_for_visual = c_data if isinstance(c_data, dict) else extract_slot_contract(src_p)
    audit = audit_faithful_pptx(
        dest_p, extra_forbidden=merged_extra_forbidden, contract=c_for_visual, template_texts=template_lines
    )
    visual_audit = verify_visual_assets(spec, c_for_visual, mode=eff_visual_mode)
    audit["visual_audit"] = visual_audit
    audit["visual_issues"] = int(visual_audit.get("visual_issues", 0))
    audit["chart_issues"] = chart_data_errors
    audit["cluster_char_issues"] = cluster_char_errors
    audit["spec_warnings"] = spec_warnings
    audit["hard_issues"] = int(audit.get("hard_issues", 0)) + len(chart_data_errors) + len(cluster_char_errors)
    if not bool(spec.get("allow_visual_warnings", False)):
        audit["hard_issues"] = int(audit.get("hard_issues", 0)) + audit["visual_issues"]
    return {
        "out_pptx": str(dest_p),
        "slides": len(slide_parts),
        **stats,
        "spec_warnings": spec_warnings,
        "visual_audit": visual_audit,
        "audit": audit,
    }


rewrite_assembled_deck = rewrite_deck_in_place


# ---- template leak audit (vendor marks, placeholder phrases, template brands) -------------------------------------

def _paragraph_texts(el: ET._Element) -> list[str]:
    out: list[str] = []
    for p_el in el.findall(f".//{{{A_NS}}}p"):
        t = "".join(t.text or "" for t in p_el.findall(f".//{{{A_NS}}}t")).strip()
        if t:
            out.append(t)
    return out


def _leak(slide: Optional[int], where: str, token: str, sample: str, part: str, **extra: Any) -> dict[str, Any]:
    sample_c = _clip(sample)
    rec: dict[str, Any] = {
        "slide": slide,
        "pattern": token,
        "token": token,
        "where": where,
        "part": part,
        "sample": sample_c,
        "fix": _leak_fix(where, slide, sample_c, token, part),
    }
    rec.update(extra)
    return rec


def _window(text: str, needle: str, pad: int = 8) -> str:
    i = text.lower().find(needle.lower())
    if i < 0:
        return text
    return text[max(0, i - pad): i + len(needle) + pad]


def _template_signature_lines(contract: Optional[dict[str, Any]]) -> list[str]:
    """Vendor advert lines the template itself carried ('制作PPT就找X', 'X团队PPT比赛设计案例'): forbidden in the output.
    A custom user template's own lines are the user's, so they are not collected."""
    if not isinstance(contract, dict) or contract.get("custom_user_template"):
        return []
    out: list[str] = []
    for sl in contract.get("slides") or []:
        for slot in (sl.get("slots") or []) if isinstance(sl, dict) else []:
            if not isinstance(slot, dict):
                continue
            for ln in re.split(r"[\r\n\v]+", str(slot.get("text") or "")):
                ln = ln.strip()
                if len(ln) >= 4 and is_signature_line(ln) and ln not in out:
                    out.append(ln)
    return out


# ---- template-origin evidence: was a word in the finished deck already in the template, or did the filler write it?

def _norm_line(text: Any) -> str:
    return re.sub(r"\s+", "", str(text or "")).lower()


class TemplateText:
    """The template's own visible text (the deck before the filler wrote anything).

    Vendor marks and the scrubber's fictional stand-ins are only defects when they came from the template; the same
    word in text the filler wrote is the user's content (a real name 陈慧灵, a credit 图片来源：视觉中国)."""

    def __init__(self, lines: Any) -> None:
        self.lines = {n for n in (_norm_line(x) for x in (lines or [])) if n}
        self.blob = "\n".join(sorted(self.lines))

    def __bool__(self) -> bool:
        return bool(self.lines)

    def carries(self, text: str, token: str, pad: int = 2) -> bool:
        """``token`` inside ``text`` came from the template: the whole line is template text, or the token with up to
        ``pad`` characters of its own context on each side is (a filler who rewrote the rest of a template line kept
        that part). A token that is the whole line must be a whole template line."""
        nt, tok = _norm_line(text), _norm_line(token)
        if not tok or tok not in self.blob:
            return False
        if nt in self.lines:
            return True
        i = nt.find(tok)
        while i >= 0:
            lo, hi = max(0, i - pad), min(len(nt), i + len(tok) + pad)
            if (lo, hi) == (i, i + len(tok)):
                if tok in self.lines:
                    return True
            elif nt[lo:hi] in self.blob:
                return True
            i = nt.find(tok, i + 1)
        return False


def _slide_visible_texts(root: ET._Element, zmap: dict[str, bytes], r_map: dict[str, str]) -> list[tuple[str, str]]:
    """(where, paragraph text) for every text paragraph of a slide: shapes, table cells and chart text."""
    visible: list[tuple[str, str]] = []
    for sp in root.findall(f".//{{{P_NS}}}sp"):
        visible += [("text", t) for t in _paragraph_texts(sp)]
    for tc in root.findall(f".//{{{A_NS}}}tc"):
        visible += [("table", t) for t in _paragraph_texts(tc)]
    for ch_ref in root.findall(f".//{{{C_NS}}}chart"):
        cp = r_map.get(ch_ref.get(f"{{{R_NS}}}id", ""), "")
        if cp and cp in zmap:
            try:
                ch_root = ET.fromstring(zmap[cp])
            except ET.XMLSyntaxError:
                continue
            for node in ch_root.iter(f"{{{A_NS}}}t", f"{{{C_NS}}}v"):
                if node.text and node.text.strip():
                    visible.append(("chart", node.text.strip()))
    return visible


def deck_template_lines(zmap: dict[str, bytes]) -> list[str]:
    """Every visible text paragraph of a deck's slides (shapes, tables, charts): the template text a filler starts
    from when this is the assembled deck."""
    out: list[str] = []
    slide_parts, _size = _slide_paths_and_size(zmap)
    for sp_part in slide_parts:
        try:
            root = ET.fromstring(zmap[sp_part])
        except ET.XMLSyntaxError:
            continue
        r_map: dict[str, str] = {}
        rels_p = _rels_path(sp_part)
        if rels_p in zmap:
            for r_el in ET.fromstring(zmap[rels_p]):
                if r_el.get("TargetMode") != "External":
                    r_map[r_el.get("Id") or ""] = _resolve_rel(sp_part, r_el.get("Target", ""))
        out += [t for _w, t in _slide_visible_texts(root, zmap, r_map)]
    return out


def _contract_template_lines(contract: Optional[dict[str, Any]]) -> list[str]:
    """Template text recorded in a slot contract: slot text, table cells, chart titles / categories / series."""
    if not isinstance(contract, dict):
        return []
    out: list[str] = []
    for sl in contract.get("slides") or []:
        if not isinstance(sl, dict):
            continue
        for slot in sl.get("slots") or []:
            if isinstance(slot, dict):
                out += re.split(r"[\r\n\v]+", str(slot.get("text") or ""))
                out += [str(p) for p in slot.get("paragraphs") or []]
        for tb in sl.get("tables") or []:
            for row in (tb.get("preview") or []) if isinstance(tb, dict) else []:
                out += [str(c) for c in row or []]
        for ch in sl.get("charts") or []:
            if isinstance(ch, dict):
                out += [str(ch.get("title") or "")] + [str(c) for c in ch.get("categories") or []]
                out += [str(se.get("name") or "") for se in ch.get("series") or [] if isinstance(se, dict)]
    return out


def template_text_for_audit(
    pptx_path: Optional[str | Path], contract: Optional[dict[str, Any]], template_texts: Optional[Any] = None
) -> Optional[TemplateText]:
    """The template text the audited deck was filled from: lines given by the caller (rewrite reads them from the
    assembled deck before filling), the contract's slot text, and the contract's source deck when it is another file
    than ``pptx_path``. None when nothing is known (every vendor mark then counts as the template's).

    Other audits use it the same way: ``tmpl.carries(line, token)`` is True when ``token`` in ``line`` came from the
    template (a leak); False means the filler wrote it (a warning at most)."""
    lines: list[str] = [str(x) for x in (template_texts or [])]
    lines += _contract_template_lines(contract)
    src = str((contract or {}).get("source_pptx") or "") if isinstance(contract, dict) else ""
    if src and template_texts is None and pptx_path is not None:
        try:
            src_p = Path(src).resolve()
            if src_p.is_file() and src_p != Path(pptx_path).resolve():
                with zipfile.ZipFile(str(src_p), "r") as z_src:
                    src_map = {n: z_src.read(n) for n in z_src.namelist() if n.endswith((".xml", ".rels"))}
                lines += deck_template_lines(src_map)
        except (OSError, zipfile.BadZipFile, KeyError, ET.XMLSyntaxError):
            pass
    tmpl = TemplateText(lines)
    return tmpl if tmpl else None


# The agreed fictional stand-ins (privacy.vendor_lexicon: 张三 / 示例大学 / 示例团队, 示例设计, 李四 ...): left in
# template text they are fields the filler has not filled yet.
_FICTION_VALUE_RE = FICTIONAL_VALUE_RE
# The whole word a stand-in starts (up to the next space / punctuation, at most 16 characters).
_FICTION_WORD_RE = re.compile(r"[^\s，。；、,.;:：()（）「」“”\"'|/]{1,16}")
# Template brand words that are also real names a user may write (the template's school): judged by origin like
# vendor marks.
_REAL_NAME_PATTERNS: frozenset[str] = frozenset({"广西民族大学"})


def _must_fill_fix(slide: int, sample: str) -> str:
    return (
        f"第{slide}页「{sample}」还没填，换成你的内容（在 rewrite_spec 第{slide}页找到这个槽位写真实内容；"
        f"用不上就写空字符串或加入 hide_slots）"
    )


def _outline_user_text(contract: Optional[dict[str, Any]]) -> str:
    """Every text value of the outline embedded in the contract: what the user wrote (their own '汇报人：张三')."""
    ob = contract.get("outline") if isinstance(contract, dict) else None
    out: list[str] = []

    def walk(v: Any, key: str = "") -> None:
        if key in ("path", "scene", "mode", "genre", "page_map", "layout", "src"):
            return
        if isinstance(v, str):
            out.append(v)
        elif isinstance(v, dict):
            for k, x in v.items():
                walk(x, str(k))
        elif isinstance(v, list):
            for x in v:
                walk(x, key)

    if isinstance(ob, dict):
        walk(ob)
    return _norm_line("\n".join(out))


def _must_fill_records(
    s_idx: int, sp_part: str, root: ET._Element, tmpl: Optional[TemplateText], user_text: str = ""
) -> list[dict[str, Any]]:
    """Fields still holding a must-fill marker ('<必填：汇报人>', always) or a fictional stand-in the template carried
    ('主讲人：张三' / '公司名称：示例团队' left as assembled; only judged when the template text is known).

    A stand-in the user's own outline also writes (``user_text``: an outline whose cover says '汇报人：张三') is the
    user's value, filled as intended, even where the template's sample happened to carry the same name."""
    out: list[dict[str, Any]] = []
    seen: set[str] = set()
    cands: list[tuple[str, str]] = []
    for sp in root.findall(f".//{{{P_NS}}}sp"):
        nv = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
        if nv is not None and nv.get("hidden") in ("1", "true"):
            continue
        cands += [("text", t) for t in _paragraph_texts(sp)]
    for tc in root.findall(f".//{{{A_NS}}}tc"):
        cands += [("table", t) for t in _paragraph_texts(tc)]
    for where, txt in cands:
        if MUST_FILL_MARK in txt:
            token = MUST_FILL_MARK
        elif tmpl is not None:
            token = next(
                (
                    m.group(0) for m in _FICTION_VALUE_RE.finditer(txt)
                    # The user check compares the whole stand-in word ('示例科技有限公司'), not just a lookahead
                    # match such as '示例': an outline that says '示例数据' does not fill a template company name.
                    if tmpl.carries(txt, m.group(0))
                    and not (user_text and _norm_line((_FICTION_WORD_RE.match(txt, m.start()) or m).group(0)) in user_text)
                ),
                "",
            )
        else:
            token = ""
        if not token or txt in seen:
            continue
        seen.add(txt)
        sample = _clip(txt)
        out.append({
            "slide": s_idx, "code": "must_fill_unfilled", "where": where, "token": token, "sample": sample,
            "part": sp_part, "fix": _must_fill_fix(s_idx, sample),
        })
    return out


def _vendor_warning(slide: int, where: str, token: str, sample: str, part: str) -> dict[str, Any]:
    sample_c = _clip(sample)
    return {
        "slide": slide, "type": "vendor_like_text", "severity": "warning", "where": where, "token": token,
        "sample": sample_c, "part": part,
        "detail": f"第{slide}页「{sample_c}」含有模板店铺也用过的词「{token}」，模板原文里没有这段，按你写的内容处理",
        "fix": f"如果「{token}」是你自己的内容（人名、署名、引用）就保留；如果是从模板抄来的，把第{slide}页这段改成你的内容",
    }


def _vendor_names(root: ET._Element) -> list[str]:
    """Shape names / alt text / titles (``p:cNvPr``) that carry a vendor mark."""
    names: list[str] = []
    for nv in root.iter(f"{{{P_NS}}}cNvPr"):
        for attr in ("name", "descr", "title"):
            v = (nv.get(attr) or "").strip()
            if v and find_vendor_hits(v, where="name") and v not in names:
                names.append(v)
    return names


def _slide_template_leaks(
    s_idx: int,
    sp_part: str,
    root: ET._Element,
    zmap: dict[str, bytes],
    r_map: dict[str, str],
    patterns: list[str],
    *,
    texts: list[str],
    tbl_texts: list[str],
    chart_texts: list[str],
    tmpl: Optional[TemplateText] = None,
    origin_patterns: frozenset[str] | set[str] = frozenset(),
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Every template leak on one slide, each with the page, where it is, the token and a fix line; plus warnings.

    Vendor marks (privacy.vendor_lexicon) in shape text, table cells and chart text are leaks when they came from the
    template (``tmpl.carries``; every mark counts when the template text is unknown). The same word in text the
    filler wrote is the user's content: a warning (``vendor_like_text``), never a leak. Shape names / alt text are
    always the template's (one aggregated record per slide). Forbidden placeholder phrases and the template's vendor
    advert lines keep the one-record-per-pattern-per-slide rule; patterns in ``origin_patterns`` (the template's
    detected brands, its school) are judged by origin like vendor marks. The must-fill marker is reported by
    `_must_fill_records`, not here.
    """
    out: list[dict[str, Any]] = []
    warns: list[dict[str, Any]] = []
    seen: set[tuple[str, str]] = set()
    visible = _slide_visible_texts(root, zmap, r_map)
    hard_tokens: list[str] = []
    warn_tokens: list[str] = []
    for where, txt in visible:
        hits = find_vendor_hits(txt)
        if not hits:
            continue
        key = (where, txt.lower())
        if key in seen:
            continue
        seen.add(key)
        if tmpl is None or any(tmpl.carries(txt, h) for h in hits):
            hard_tokens += hits
            out.append(_leak(s_idx, where, hits[0], txt, sp_part, tokens=sorted(set(hits))))
        else:
            warn_tokens += hits
            warns.append(_vendor_warning(s_idx, where, hits[0], txt, sp_part))

    sources = (("text", texts), ("table", tbl_texts), ("chart", chart_texts))
    for pat in patterns:
        pl = pat.lower()
        if pat == MUST_FILL_MARK:
            continue  # reported as must_fill_unfilled
        by_origin = tmpl is not None and pat in origin_patterns
        if any(pl in v.lower() or v.lower() in pl for v in hard_tokens + (warn_tokens if by_origin else [])):
            continue  # already reported as a vendor mark on this page
        if by_origin:
            # Every line holding the word is judged: one the template carried is a leak, even when the filler also
            # wrote the word elsewhere on the page; only when none did is it the filler's (one warning).
            paras = [(w, t) for w, t in visible if pl in t.lower()]
            carried = next(((w, t) for w, t in paras if tmpl.carries(t, pat)), None)
            if carried is not None:
                out.append(_leak(s_idx, carried[0], pat, _window(carried[1], pat), sp_part))
            elif paras:
                warns.append(_vendor_warning(s_idx, paras[0][0], pat, paras[0][1], sp_part))
            else:
                hit_src = next(((w, s) for w, strs in sources for s in strs if pl in s.lower()), None)
                if hit_src is not None and not tmpl.carries(hit_src[1], pat):
                    warns.append(_vendor_warning(s_idx, hit_src[0], pat, hit_src[1], sp_part))
                elif hit_src is not None:
                    out.append(_leak(s_idx, hit_src[0], pat, _window(hit_src[1], pat), sp_part))
            continue
        for where, strs in sources:
            hit = next((s for s in strs if pl in s.lower()), None)
            if hit is None:
                continue
            out.append(_leak(s_idx, where, pat, _window(hit, pat), sp_part))
            break

    names = _vendor_names(root)
    if names:
        tok = find_vendor_hits(names[0], where="name")[0]
        out.append(_leak(s_idx, "shape_name", tok, names[0], sp_part, count=len(names), samples=[_clip(n) for n in names[:3]]))
    return out, warns


def _package_vendor_leaks(zmap: dict[str, bytes], slide_parts: list[str]) -> list[dict[str, Any]]:
    """Vendor marks outside the slides: layout / master decoration text and names, and theme names.

    Each layout/master record names the first slide that uses it, so the filler knows which page shows it.
    Placeholder prompt text on layouts is not visible on slides and is not checked.
    """
    layout_master: dict[str, str] = {}
    for part in zmap:
        if part.startswith("ppt/slideLayouts/slideLayout") and part.endswith(".xml") and _rels_path(part) in zmap:
            for r_el in ET.fromstring(zmap[_rels_path(part)]):
                if (r_el.get("Type") or "").endswith("/slideMaster"):
                    layout_master[part] = _resolve_rel(part, r_el.get("Target", ""))
    first_user: dict[str, int] = {}
    for s_idx, sp_part in enumerate(slide_parts, start=1):
        rels_p = _rels_path(sp_part)
        if rels_p not in zmap:
            continue
        for r_el in ET.fromstring(zmap[rels_p]):
            if (r_el.get("Type") or "").endswith("/slideLayout"):
                lay = _resolve_rel(sp_part, r_el.get("Target", ""))
                first_user.setdefault(lay, s_idx)
                if lay in layout_master:
                    first_user.setdefault(layout_master[lay], s_idx)

    out: list[dict[str, Any]] = []
    for part in sorted(zmap):
        if not part.endswith(".xml"):
            continue
        if part.startswith("ppt/theme/theme"):
            t_root = ET.fromstring(zmap[part])
            for el in [t_root] + [
                x for tag in ("clrScheme", "fontScheme", "fmtScheme") for x in t_root.iter(f"{{{A_NS}}}{tag}")
            ]:
                nm = (el.get("name") or "").strip()
                hits = find_vendor_hits(nm, where="name")
                if hits:
                    out.append(_leak(None, "theme_name", hits[0], nm, part))
                    break
            continue
        if part.startswith("ppt/slideLayouts/slideLayout"):
            kind = "layout"
        elif part.startswith("ppt/slideMasters/slideMaster"):
            kind = "master"
        else:
            continue
        slide = first_user.get(part)
        root = ET.fromstring(zmap[part])
        seen: set[str] = set()
        for sp in root.iter(f"{{{P_NS}}}sp"):
            if sp.find(f".//{{{P_NS}}}ph") is not None:
                continue
            for txt in _paragraph_texts(sp):
                hits = find_vendor_hits(txt)
                if hits and txt.lower() not in seen:
                    seen.add(txt.lower())
                    out.append(_leak(slide, f"{kind}_text", hits[0], txt, part))
        c_sld = root.find(f"{{{P_NS}}}cSld")
        c_name = (c_sld.get("name") or "").strip() if c_sld is not None else ""
        names = ([c_name] if c_name and find_vendor_hits(c_name, where="name") else []) + _vendor_names(root)
        if names:
            tok = find_vendor_hits(names[0], where="name")[0]
            out.append(
                _leak(slide, f"{kind}_name", tok, names[0], part, count=len(names), samples=[_clip(n) for n in names[:3]])
            )
    return out


def audit_faithful_pptx(
    pptx_path: str | Path,
    *,
    extra_forbidden: Optional[list[str]] = None,
    contract: Optional[dict[str, Any]] = None,
    template_texts: Optional[list[str]] = None,
) -> dict[str, Any]:
    """Audit rewritten PPTX for template leaks, middle dots, structural mismatches, blank voids, duplicate charts, and OOXML health.

    ``template_texts`` are the visible text lines of the deck the filler started from (`deck_template_lines` of the
    assembled deck); with the contract's slot text they tell template text from the filler's own words:

    - ``leaks`` (hard): template text left in the deck, including vendor marks the template carried.
    - ``vendor_warnings`` (never hard): a vendor-like word in text the filler wrote (a real name, a credit).
    - ``must_fill_unfilled`` (hard): a '<必填：…>' marker, or a fictional stand-in (张三 / 示例大学 / 示例团队) the
      assembled template carried, still in the deck.
    """
    p = Path(pptx_path)
    patterns = list(FORBIDDEN_PATTERNS) + [str(x) for x in (extra_forbidden or []) if str(x).strip()]
    patterns += _template_signature_lines(contract)
    patterns = list(dict.fromkeys(patterns))  # one word listed twice is still one leak
    tmpl = template_text_for_audit(p, contract, template_texts)
    # Unfilled fictional stand-ins are judged against the fillable slots when the contract lists them: text the spec
    # cannot reach (a decoration outside every slot) must not block with a fix the filler cannot apply.
    fill_tmpl = TemplateText(_contract_template_lines(contract)) or tmpl
    user_fill_text = _outline_user_text(contract)
    origin_patterns = set(_REAL_NAME_PATTERNS) | {
        str(b).strip()
        for b in ((contract.get("detected_donor_brands") if isinstance(contract, dict) else None) or [])
        if str(b).strip() and not str(b).startswith("logo:")
    }
    leaks: list[dict[str, Any]] = []
    vendor_warnings: list[dict[str, Any]] = []
    must_fill_unfilled: list[dict[str, Any]] = []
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
                    "detail": f"第 {s_idx} 页主体有效面积占比仅 {cov_frac * 100.0:.1f}%，存在严重版式异常留空",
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
        s_leaks, s_warns = _slide_template_leaks(
            s_idx, sp_part, root, zmap, r_map_aud, patterns, texts=texts, tbl_texts=tbl_texts, chart_texts=chart_texts,
            tmpl=tmpl, origin_patterns=origin_patterns,
        )
        leaks.extend(s_leaks)
        vendor_warnings.extend(s_warns)
        must_fill_unfilled.extend(_must_fill_records(s_idx, sp_part, root, fill_tmpl, user_fill_text))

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

    leaks.extend(_package_vendor_leaks(zmap, slide_parts))

    sorted_unverified = sorted(unverified_fonts)
    priv = audit_pptx_privacy(p)
    privacy_issues = int(priv.get("privacy_issues", 0))
    return {
        "slides": len(slide_parts),
        "size_mb": round(p.stat().st_size / (1024 * 1024), 2),
        "leaks": leaks,
        "leak_count": len(leaks),
        "vendor_warnings": vendor_warnings,
        "must_fill_unfilled": must_fill_unfilled,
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
            + len(must_fill_unfilled)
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

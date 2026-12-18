"""Extract faithful per-slide slot contracts, budgets, charts, tables, overlays, and replaceable pics."""
from __future__ import annotations

import hashlib
import io
import json
import math
from pathlib import Path
import posixpath
import re
from typing import Any, Optional
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..ooxml.package import A_NS, C_NS, P_NS, R_NS, REL_NS
try:
    from ..palettes import apply_color_transforms
except ImportError:  # pragma: no cover - fallback for isolated test module loading
    def apply_color_transforms(base_hex: str, children: list[ET._Element]) -> tuple[str, float]:
        alpha = 1.0
        for ch in children:
            if ch.tag.split("}")[-1] == "alpha" and (ch.get("val") or "").isdigit():
                alpha = max(0.0, min(1.0, int(ch.get("val", "100000")) / 100000.0))
        return (base_hex.lstrip("#").upper(), alpha)
from ..privacy.sanitizer import (
    CORNER_BRAND_RE,
    CORNER_LOGO_NAME_RE,
    INSTITUTION_RE,
    MASTER_WATERMARK_RE,
    PERSON_ROLE_RE,
)
from .char_clusters import detect_char_clusters, is_ordinal_enumeration_sequence

EMU_PER_PT = 12700.0
ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"

ROLE_LABELS_ZH: dict[str, str] = {
    "cover_title": "封面主标题",
    "cover_subtitle": "封面副标题",
    "cover_meta": "封面团队/元信息",
    "toc_fixed": "目录固定标识",
    "toc_item": "目录章节项",
    "section_num": "序号标识",
    "slide_title": "页眉主标题",
    "slide_kicker": "页眉副标/导语",
    "nav_tab": "顶部章节导航",
    "card_title": "模块小标题",
    "card_body": "正文内容",
    "kpi_value": "核心数据指标",
    "closing_title": "封底致谢主标语-勿填长正文",
    "closing_subtitle": "封底愿景/署名",
    "footer": "页脚信息",
    "single_char": "单字标识",
}

_TOC_SLIDE_TRIGGER_TOKENS: set[str] = {
    "目录",
    "汇报目录",
    "目录导航",
    "汇报提纲",
    "报告提纲",
    "CONTENTS",
    "CONTENT",
    "CATALOG",
    "CATALOGUE",
    "OUTLINE",
    "AGENDA",
    "TABLEOFCONTENTS",
}

_TOC_FIXED_TOKENS: set[str] = {
    "目",
    "录",
    "目录",
    "汇报目录",
    "报告目录",
    "汇报提纲",
    "报告提纲",
    "提纲",
    "导航",
    "目录导航",
    "CONTENTS",
    "CONTENT",
    "INDEX",
    "CATALOG",
    "CATALOGUE",
    "OUTLINE",
    "AGENDA",
    "TABLEOFCONTENTS",
}

_DIGIT_SECTION_NUM_RE = re.compile(r"^(?:0[1-9]|1[0-9]|20|[1-9])$")
_MULTI_CHAR_SECTION_NUM_RE = re.compile(
    r"^(?:PART\s*0?[1-9]|PART\s*1[0-2]|(?:CH|CHAPTER)\s*0?[1-9]|(?:CH|CHAPTER)\s*1[0-2]"
    r"|(?:SEC|SECTION)\s*0?[1-9]|NO\.?\s*0?[1-9]|STEP\s*0?[1-9]"
    r"|第\s*(?:0?[1-9]|1[0-2]|[一二三四五六七八九十]{1,2}|[壹贰叁肆伍陆柒捌玖拾])\s*(?:篇章|部分|章节|阶段|单元|板块|专题|模块|[章节篇讲]))$",
    re.IGNORECASE,
)
_CLEAN_LITERAL_SECTION_NUM_RE = re.compile(
    r"^(?:0?\d{1,2}|PART\s*0?\d{1,2}|(?:CH|CHAPTER)\s*0?\d{1,2}"
    r"|(?:SEC|SECTION)\s*0?\d{1,2}|NO\.?\s*0?\d{1,2}|STEP\s*0?\d{1,2}"
    r"|第\s*(?:0?\d{1,2}|[一二三四五六七八九十]{1,2}|[壹贰叁肆伍陆柒捌玖拾])\s*(?:篇章|部分|章节|阶段|单元|板块|专题|模块|[章节篇讲]))$",
    re.IGNORECASE,
)
_CLOSING_PHRASE_RE = re.compile(
    r"(感谢聆听|感谢观看|感谢各位|感谢审阅|敬请批评指正|敬请指正|恳请各位|欢迎提问|THANK\s*YOU|THANKS\s*FOR|Q\s*&\s*A)",
    re.IGNORECASE,
)
_NEVER_DONOR_BRAND_NORMS: set[str] = {
    "目录",
    "汇报目录",
    "提纲",
    "汇报提纲",
    "导航",
    "目录导航",
    "致谢",
    "感谢",
    "感谢聆听",
    "感谢观看",
    "敬请指正",
    "contents",
    "content",
    "index",
    "catalog",
    "table of contents",
    "thanks",
    "thank you",
    "q&a",
}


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


_NORM_KEY_SEP_RE = re.compile("[" + r"\s\r\n\t" + chr(0xB7) + chr(0x30FB) + chr(0x2022) + "]+")


def norm_key(text: str) -> str:
    """Normalize text for cross-slide repeated label clustering."""
    s = _NORM_KEY_SEP_RE.sub(" ", str(text or "")).strip()
    return s.lower()


def visual_slot_sort_key(box: tuple[float, float, float, float], dom_idx: int) -> tuple[int, float, float, int]:
    """Fallback single-box visual sort key."""
    band_y = int((box[1] + min(box[3], 36.0) * 0.25) // 28.0)
    return (band_y, round(box[0], 1), round(box[1], 1), dom_idx)


def sort_slot_records_visually(records: list[Any], box_getter: Any, dom_idx_getter: Any) -> list[Any]:
    """Cluster text boxes into horizontal reading rows by vertical overlap, then sort left-to-right within each row.

    Handles both normal card/pill grids and staggered giant 200pt+ cover calligraphy glyphs without row-boundary cliffs.
    """
    if len(records) <= 1:
        return list(records)
    by_cy = sorted(
        records,
        key=lambda r: (
            box_getter(r)[1] + min(box_getter(r)[3], 260.0) * 0.45,
            box_getter(r)[0],
            dom_idx_getter(r),
        ),
    )
    rows: list[tuple[float, float, list[Any]]] = []
    for rec in by_cy:
        bx = box_getter(rec)
        cy = bx[1] + min(bx[3], 260.0) * 0.45
        h = max(8.0, min(bx[3], 260.0))
        placed = False
        for r_idx, (row_cy, row_max_h, row_items) in enumerate(rows):
            tol = max(22.0, 0.45 * max(h, row_max_h))
            if abs(cy - row_cy) <= tol:
                new_n = len(row_items) + 1
                new_cy = (row_cy * len(row_items) + cy) / new_n
                rows[r_idx] = (new_cy, max(row_max_h, h), row_items + [rec])
                placed = True
                break
        if not placed:
            rows.append((cy, h, [rec]))
    rows.sort(key=lambda r: r[0])
    ordered: list[Any] = []
    for _rcy, _rmh, row_items in rows:
        row_items.sort(key=lambda r: (round(box_getter(r)[0], 1), round(box_getter(r)[1], 1), dom_idx_getter(r)))
        ordered.extend(row_items)
    return ordered


_GENERIC_SYNC_PLACEHOLDERS: set[str] = {
    "输入内容", "请输入内容", "请输入", "点击输入", "点击添加", "添加文本", "添加标题",
    "添加内容", "在此输入", "请输入文本", "请输入标题", "标题文本", "正文内容",
    "输入您的内容", "请输入您的内容", "您的内容", "请在此输入", "请在此处输入",
    "点击输入文本", "添加您的文本", "标题内容", "文本内容", "转曲副标题",
    "title", "text", "content", "subtitle",
}

_VERTICAL_TEXT_ATTRS: set[str] = {
    "vert",
    "eaVert",
    "vert270",
    "wordArtVert",
    "wordArtVertRtl",
    "mongolianVert",
}

_SYNC_FORBIDDEN_ROLES: set[str] = {
    "slide_title",
    "cover_title",
    "closing_title",
    "toc_item",
    "toc_fixed",
    "section_num",
    "card_title",
    "card_body",
    "kpi_value",
    "single_char",
    "cover_subtitle",
    "cover_meta",
    "closing_subtitle",
}

_SYNC_CHAPTER_OR_ORDINAL_RE = re.compile(
    r"(?:"
    r"^\s*0?\d{1,2}(?!\d)(?:[.\-—_、:：\s/]|$)"
    r"|^\s*\d{1,2}\.\d{1,2}\b"
    r"|\b\d{1,2}\.\d{1,2}\b"
    r"|(?:^|[\s|/_-])0[1-9](?!\d)"
    r"|^\s*[一二三四五六七八九十百壹贰叁肆伍陆柒捌玖拾]+[、.．:：\s\-—]"
    r"|^\s*[([（【][一二三四五六七八九十壹贰叁肆伍陆柒捌玖拾0-9]+[)\]）】]"
    r"|[\u2460-\u2473\u2776-\u277f\u24f5-\u24fe\u2160-\u217f]"
    r"|第\s*[一二三四五六七八九十百壹贰叁肆伍陆柒捌玖拾0-9]+\s*(?:篇章|部分|章节|阶段|单元|板块|专题|模块|[章节篇步讲项])"
    r"|\b(?:PART|CHAPTER|SECTION|STEP)\b"
    r"|\b(?:CH|SEC|NO)\.?\s*0?\d{1,2}\b"
    r"|^\s*(?:I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII)[.、:：\s\-]"
    r")",
    re.IGNORECASE,
)

_AVATAR_PLACEHOLDER_ALWAYS_RE = re.compile(
    r"(照片占位|头像占位|专家头像|导师头像|个人头像|一寸照|二寸照|免冠照|个人寸照|粘贴照片|插入照片)",
    re.IGNORECASE,
)
_AVATAR_ADVISOR_RE = re.compile(r"指导老师")
_MONOTONIC_SECTION_NUM_FMT_RE = re.compile(
    r"^(?P<pre>[A-Za-z.\s/_-]*?)(?P<num>0?\d{1,2})(?P<suf>[.\s/_-]*)$"
)
_ZH_SECTION_DIGIT_FMT_RE = re.compile(
    r"^(?P<pre>第\s*)(?P<num>0?\d{1,2})(?P<suf>\s*(?:篇章|部分|章节|阶段|单元|板块|专题|模块|[章节篇讲]))$"
)
_ZH_SECTION_KANJI_FMT_RE = re.compile(
    r"^(?P<pre>第\s*)(?P<knum>[一二三四五六七八九十]{1,2}|[壹贰叁肆伍陆柒捌玖拾])(?P<suf>\s*(?:篇章|部分|章节|阶段|单元|板块|专题|模块|[章节篇讲]))$"
)
_ZH_LOWER_NUMS: tuple[str, ...] = ("一", "二", "三", "四", "五", "六", "七", "八", "九", "十", "十一", "十二")
_ZH_UPPER_NUMS: tuple[str, ...] = ("壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖", "拾", "拾壹", "拾贰")
_ROMAN_UPPER_NUMS: tuple[str, ...] = ("I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX", "X", "XI", "XII")
_ORD_STRIP_WRAP_RE = re.compile(
    r"^[\s()（）\[\]【】<>《》「」『』.、,，:：\-—_/|]+|[\s()（）\[\]【】<>《》「」『』.、,，:：\-—_/|]+$"
)
_LEADING_TOC_ORD_RE = re.compile(
    r"^\s*(?:"
    r"[([（【]?(?P<arab>0?[1-9]|1[0-9]|20)[)\]）】]?(?:[.\-—_、:：\s/|]+|(?=[\u4e00-\u9fffA-Za-z]))"
    r"|(?:PART|CHAPTER|CH|SECTION|SEC|STEP|NO\.?)\s*(?P<pref_arab>0?[1-9]|1[0-9]|20)(?:[.\-—_、:：\s/|]+|$)"
    r"|第\s*(?P<di_tok>0?[1-9]|1[0-2]|[一二三四五六七八九十]{1,2}|[壹贰叁肆伍陆柒捌玖拾])\s*(?:篇章|部分|章节|阶段|单元|板块|专题|模块|[章节篇讲])(?:[.\-—_、:：\s/|]*)"
    r"|[([（【]?(?P<zh_tok>十一|十二|[一二三四五六七八九十]|[壹贰叁肆伍陆柒捌玖拾])[)\]）】]?(?:[、.．:：\s\-—/|]+)"
    r"|(?P<circ>[\u2460-\u2473\u2776-\u277f\u24f5-\u24fe\u2160-\u216b])\s*"
    r"|(?P<rom>XII|XI|IX|VIII|VII|VI|IV|V|III|II|I|X)(?:[.、:：\s\-—/|]+)"
    r")(?P<rest>.*)$",
    re.IGNORECASE,
)
_CLOSING_META_CUE_RE = re.compile(
    r"(?:汇报人|答辩人|申请人|负责人|指导老师|指导教师|导师|团队|课题组|单位|学院|大学|研究所|实验室|邮箱|电话|联系|日期|时间|20\d{2}\s*[年./\-])",
    re.IGNORECASE,
)
_RECT_LIKE_PRST_GEOMS: set[str] = {
    "",
    "rect",
    "roundRect",
    "snip1Rect",
    "snip2SameRect",
    "snip2DiagRect",
    "snipRoundRect",
    "round1Rect",
    "round2SameRect",
    "round2DiagRect",
    "frame",
    "plaque",
}


def compute_unique_deck_count(
    slide_scenes: list[dict[str, Any]] | None = None,
    *,
    custom_user_template: bool = False,
) -> int:
    """Return distinct source template `deck_name` count across `slide_scenes` (defaults to 1)."""
    if custom_user_template:
        return 1
    names = {
        str(sc.get("deck_name") or sc.get("deck_title") or "").strip()
        for sc in (slide_scenes or [])
        if isinstance(sc, dict) and str(sc.get("deck_name") or sc.get("deck_title") or "").strip()
    }
    return max(1, len(names))


def _rect_inter_area_pt2(
    a: list[float] | tuple[float, ...],
    b: list[float] | tuple[float, ...],
) -> float:
    ix = min(float(a[0]) + float(a[2]), float(b[0]) + float(b[2])) - max(float(a[0]), float(b[0]))
    iy = min(float(a[1]) + float(a[3]), float(b[1]) + float(b[3])) - max(float(a[1]), float(b[1]))
    if ix <= 0.0 or iy <= 0.0:
        return 0.0
    return ix * iy


def _kanji_or_symbol_to_int(tok: str) -> Optional[int]:
    s = tok.strip()
    if not s:
        return None
    if s.isdigit():
        v = int(s)
        return v if 1 <= v <= 20 else None
    if s in _ZH_LOWER_NUMS:
        return _ZH_LOWER_NUMS.index(s) + 1
    if s in _ZH_UPPER_NUMS:
        return _ZH_UPPER_NUMS.index(s) + 1
    up = s.upper()
    if up in _ROMAN_UPPER_NUMS:
        return _ROMAN_UPPER_NUMS.index(up) + 1
    if len(s) == 1:
        cp = ord(s)
        if 0x2460 <= cp <= 0x2473:
            return cp - 0x2460 + 1
        if 0x2776 <= cp <= 0x277F:
            return cp - 0x2776 + 1
        if 0x24F5 <= cp <= 0x24FE:
            return cp - 0x24F5 + 1
        if 0x2160 <= cp <= 0x216B:
            return cp - 0x2160 + 1
        if 0x2170 <= cp <= 0x217B:
            return cp - 0x2170 + 1
    return None


def _parse_toc_ordinal_int(text: str) -> Optional[int]:
    """Parse a standalone ordinal badge (`01`, `3`, `PART 02`, `第一章`, `二`, `壹`, `③`, `IV`) into `1..20`."""
    raw = re.sub(r"\s+", " ", str(text or "")).strip()
    if not raw:
        return None
    unwrapped = _ORD_STRIP_WRAP_RE.sub("", raw)
    if not unwrapped:
        return None
    direct = _kanji_or_symbol_to_int(unwrapped)
    if direct is not None:
        return direct
    m_num = _MONOTONIC_SECTION_NUM_FMT_RE.fullmatch(unwrapped)
    if m_num:
        pre = re.sub(r"[\s._/-]+", "", m_num.group("pre") or "").upper()
        if pre in ("", "PART", "CH", "CHAPTER", "SEC", "SECTION", "NO", "STEP"):
            v = int(m_num.group("num"))
            return v if 1 <= v <= 20 else None
    m_zhd = _ZH_SECTION_DIGIT_FMT_RE.fullmatch(unwrapped)
    if m_zhd:
        v = int(m_zhd.group("num"))
        return v if 1 <= v <= 20 else None
    m_zhk = _ZH_SECTION_KANJI_FMT_RE.fullmatch(unwrapped)
    if m_zhk:
        return _kanji_or_symbol_to_int(m_zhk.group("knum"))
    return None


def _parse_leading_toc_ordinal_int(text: str) -> Optional[int]:
    """Parse an inline leading ordinal prefix from a TOC item title (e.g. `'02 技术架构'` -> `2`)."""
    raw = re.sub(r"\s+", " ", str(text or "")).strip()
    if not raw or _parse_toc_ordinal_int(raw) is not None:
        return None
    m = _LEADING_TOC_ORD_RE.match(raw)
    if not m:
        return None
    rest = (m.group("rest") or "").strip()
    if not rest:
        return None
    for grp_k in ("arab", "pref_arab", "di_tok", "zh_tok", "circ", "rom"):
        val_s = m.group(grp_k)
        if val_s:
            return _kanji_or_symbol_to_int(val_s)
    return None


def has_chapter_or_ordinal_pattern(text: str) -> bool:
    """Return True if `text` contains any chapter/section/ordinal prefix or marker."""
    s = str(text or "").strip()
    if not s:
        return False
    return bool(_SYNC_CHAPTER_OR_ORDINAL_RE.search(s))


def _format_monotonic_section_num(orig_text: str, seq_idx: int) -> str:
    """Format 1-based `seq_idx` preserving the zero-padding, prefix/suffix, or Chinese numeral style of `orig_text`."""
    cleaned = re.sub(r"\s+", " ", str(orig_text or "")).strip()
    idx_clamped = max(1, int(seq_idx))
    m = _MONOTONIC_SECTION_NUM_FMT_RE.fullmatch(cleaned)
    if m:
        pre = m.group("pre")
        num_s = m.group("num")
        suf = m.group("suf")
        zero_padded = len(num_s) >= 2 and num_s.startswith("0")
        width = len(num_s) if zero_padded else 1
        formatted_num = f"{idx_clamped:0{width}d}" if zero_padded else str(idx_clamped)
        return f"{pre}{formatted_num}{suf}"
    m_zhd = _ZH_SECTION_DIGIT_FMT_RE.fullmatch(cleaned)
    if m_zhd:
        num_s = m_zhd.group("num")
        zero_padded = len(num_s) >= 2 and num_s.startswith("0")
        width = len(num_s) if zero_padded else 1
        formatted_num = f"{idx_clamped:0{width}d}" if zero_padded else str(idx_clamped)
        return f"{m_zhd.group('pre')}{formatted_num}{m_zhd.group('suf')}"
    m_zhk = _ZH_SECTION_KANJI_FMT_RE.fullmatch(cleaned)
    if m_zhk:
        k_orig = m_zhk.group("knum")
        tbl = _ZH_UPPER_NUMS if k_orig in _ZH_UPPER_NUMS else _ZH_LOWER_NUMS
        k_new = tbl[idx_clamped - 1] if idx_clamped <= len(tbl) else str(idx_clamped)
        return f"{m_zhk.group('pre')}{k_new}{m_zhk.group('suf')}"
    if cleaned in _ZH_UPPER_NUMS and idx_clamped <= len(_ZH_UPPER_NUMS):
        return _ZH_UPPER_NUMS[idx_clamped - 1]
    if cleaned in _ZH_LOWER_NUMS and idx_clamped <= len(_ZH_LOWER_NUMS):
        return _ZH_LOWER_NUMS[idx_clamped - 1]
    return f"{idx_clamped:02d}"


def _resolve_theme_scheme_colors(zmap: dict[str, bytes]) -> dict[str, str]:
    """Resolve OOXML theme `<a:clrScheme>` + master `<p:clrMap>` colors to 6-char uppercase RGB hex."""
    cmap = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
    for k, blob in zmap.items():
        if k.startswith("ppt/slideMasters/slideMaster") and k.endswith(".xml"):
            try:
                mr = ET.fromstring(blob)
                cm = mr.find(f"{{{P_NS}}}clrMap")
                if cm is not None:
                    for ak, av in cm.attrib.items():
                        cmap[ak] = av
                break
            except Exception:
                pass
    scheme: dict[str, str] = {
        "lt1": "FFFFFF",
        "dk1": "000000",
        "lt2": "E7E6E6",
        "dk2": "44546A",
        "accent1": "4472C4",
        "accent2": "ED7D31",
        "accent3": "A5A5A5",
        "accent4": "FFC000",
        "accent5": "5B9BD5",
        "accent6": "70AD47",
    }
    for k in sorted(zmap):
        if k.startswith("ppt/theme/theme") and k.endswith(".xml"):
            try:
                th = ET.fromstring(zmap[k])
                cs = th.find(f".//{{{A_NS}}}clrScheme")
                if cs is not None:
                    for ch in cs:
                        nm = ch.tag.split("}")[-1]
                        srgb = ch.find(f"{{{A_NS}}}srgbClr")
                        sysc = ch.find(f"{{{A_NS}}}sysClr")
                        if srgb is not None and srgb.get("val"):
                            scheme[nm] = (srgb.get("val") or "").upper()
                        elif sysc is not None and sysc.get("lastClr"):
                            scheme[nm] = (sysc.get("lastClr") or "").upper()
                break
            except Exception:
                pass
    for k, v in list(cmap.items()):
        if v in scheme:
            scheme[k] = scheme[v]
    return scheme


def _extract_solid_sp_fill_hex_and_sat(
    sp_el: ET._Element,
    scheme: dict[str, str],
) -> Optional[tuple[str, float, float, float]]:
    """If `<p:sp>` has a pure non-gradient solid fill, return `(hex6, hsv_sat, hsv_val, alpha)`."""
    sp_pr = sp_el.find(f"{{{P_NS}}}spPr")
    if sp_pr is None:
        return None
    for non_solid_tag in ("noFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        if sp_pr.find(f"{{{A_NS}}}{non_solid_tag}") is not None:
            return None

    prst_el = sp_pr.find(f"{{{A_NS}}}prstGeom")
    cust_el = sp_pr.find(f"{{{A_NS}}}custGeom")
    if prst_el is not None:
        prst_name = (prst_el.get("prst") or "").strip()
        if prst_name not in _RECT_LIKE_PRST_GEOMS:
            return None
    elif cust_el is not None:
        n_moves = len(cust_el.findall(f".//{{{A_NS}}}moveTo"))
        n_lines = len(cust_el.findall(f".//{{{A_NS}}}lnTo"))
        n_curves = len(cust_el.findall(f".//{{{A_NS}}}cubicBezTo")) + len(cust_el.findall(f".//{{{A_NS}}}quadBezTo"))
        if n_moves > 2 or not (3 <= n_lines <= 8) or n_curves > 4:
            return None

    clr_container = sp_pr.find(f"{{{A_NS}}}solidFill")
    if clr_container is None:
        fill_ref = sp_el.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef")
        if fill_ref is None or (fill_ref.get("idx") or "0") == "0":
            return None
        clr_container = fill_ref

    resolved: Optional[tuple[str, float]] = None
    srgb = clr_container.find(f"{{{A_NS}}}srgbClr")
    if srgb is not None and len(srgb.get("val") or "") == 6:
        resolved = apply_color_transforms((srgb.get("val") or "").upper(), list(srgb))
    else:
        sc = clr_container.find(f"{{{A_NS}}}schemeClr")
        if sc is not None and sc.get("val"):
            base_hex = scheme.get(sc.get("val") or "")
            if base_hex and len(base_hex) == 6:
                resolved = apply_color_transforms(base_hex, list(sc))
        else:
            sysc = clr_container.find(f"{{{A_NS}}}sysClr")
            if sysc is not None and len(sysc.get("lastClr") or "") == 6:
                resolved = apply_color_transforms((sysc.get("lastClr") or "").upper(), list(sysc))

    if resolved is None:
        return None
    hex6, alpha = resolved[0].lstrip("#").upper(), float(resolved[1])
    if len(hex6) != 6:
        return None
    try:
        r = int(hex6[0:2], 16) / 255.0
        g = int(hex6[2:4], 16) / 255.0
        b = int(hex6[4:6], 16) / 255.0
    except ValueError:
        return None
    c_max = max(r, g, b)
    c_min = min(r, g, b)
    hsv_s = ((c_max - c_min) / c_max) if c_max > 1e-6 else 0.0
    return (hex6, hsv_s, c_max, alpha)


def _is_sync_eligible_slot(
    slot_rec: dict[str, Any],
    *,
    slide_idx: int,
    total_slides: int,
    slide_h: float,
    target_scene: str,
    slide_is_toc: bool,
    slide_is_closing: bool,
    slide_nk_count: int,
) -> bool:
    """Strict safety fence for cross-slide `sync_groups` clustering."""
    # 1. Never bind text appearing >= 2 times on the same slide
    if slide_nk_count != 1:
        return False
    # 2. Never bind Cover (Slide 1), TOC (Slide 2 / toc), Section Divider, or Closing (last slide)
    if (
        slide_idx == 1
        or slide_idx == 2
        or slide_idx == total_slides
        or slide_is_toc
        or slide_is_closing
        or target_scene in ("cover", "toc", "section_divider", "closing")
    ):
        return False
    if slot_rec.get("is_outlined_curve_banner") or slot_rec.get("single_char") or slot_rec.get("cluster_id"):
        return False
    text = str(slot_rec.get("text") or "").strip()
    nk = norm_key(text)
    if (
        not nk
        or nk in _GENERIC_SYNC_PLACEHOLDERS
        or nk in _NEVER_DONOR_BRAND_NORMS
        or nk.isdigit()
    ):
        return False
    # 3. Never bind any slot containing chapter/ordinal prefixes or patterns
    if has_chapter_or_ordinal_pattern(text):
        return False
    # 4. Strict role_hint, font size (<= 15.0pt), and top/bottom edge band (y <= 34pt or y >= sh - 36pt) fence
    role_hint = str(slot_rec.get("role_hint") or "")
    if role_hint in _SYNC_FORBIDDEN_ROLES:
        return False
    max_pt = float(slot_rec.get("max_pt") or 12.0)
    if max_pt > 15.0:
        return False
    box_s = slot_rec.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
    y_pt = float(box_s[1])
    w_pt = float(box_s[2])
    if not (y_pt <= 34.0 or y_pt >= (slide_h - 36.0)):
        return False
    orig_u = float(slot_rec.get("orig_u") or 0.0)
    if w_pt < 42.0 or not (1.6 <= orig_u <= 24.0):
        return False
    return True


def is_outlined_curve_banner(el: ET._Element, box: tuple[float, float, float, float]) -> bool:
    """Detect Illustrator/PPT converted-to-curves text strips (<p:sp> with filled <a:custGeom> glyph paths)."""
    w, h = box[2], box[3]
    if not (14.0 <= h <= 56.0 and w >= 160.0 and (w / max(1.0, h)) >= 5.5):
        return False
    sp_pr = el.find(f"{{{P_NS}}}spPr")
    if sp_pr is None or sp_pr.find(f"{{{A_NS}}}custGeom") is None:
        return False
    if sp_pr.find(f"{{{A_NS}}}noFill") is not None:
        return False
    return len(el.findall(f".//{{{A_NS}}}moveTo")) >= 35 and len(el.findall(f".//{{{A_NS}}}close")) >= 15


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


def _xfrm_box_pt(
    el: ET._Element,
    tx: float = 0.0,
    ty: float = 0.0,
    sx: float = 1.0,
    sy: float = 1.0,
) -> tuple[float, float, float, float]:
    tag = el.tag.split("}")[-1]
    if tag == "graphicFrame":
        xf = el.find(f"{{{P_NS}}}xfrm")
    elif tag == "grpSp":
        xf = el.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
    else:
        xf = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
    if xf is None:
        return (round(tx, 1), round(ty, 1), 0.0, 0.0)
    off = xf.find(f"{{{A_NS}}}off")
    ext = xf.find(f"{{{A_NS}}}ext")
    x = int(off.get("x", "0")) / EMU_PER_PT if off is not None else 0.0
    y = int(off.get("y", "0")) / EMU_PER_PT if off is not None else 0.0
    w = int(ext.get("cx", "0")) / EMU_PER_PT if ext is not None else 0.0
    h = int(ext.get("cy", "0")) / EMU_PER_PT if ext is not None else 0.0
    return (round(tx + x * sx, 1), round(ty + y * sy, 1), round(w * sx, 1), round(h * sy, 1))


def _iter_tree_world(
    parent_el: ET._Element,
    tx: float = 0.0,
    ty: float = 0.0,
    sx: float = 1.0,
    sy: float = 1.0,
):
    """Yield `(tag_local, element, (x_pt, y_pt, w_pt, h_pt))` in exact recursive traversal order."""
    for ch in parent_el:
        ln = ch.tag.split("}")[-1]
        if ln in ("nvGrpSpPr", "grpSpPr", "extLst"):
            continue
        box = _xfrm_box_pt(ch, tx=tx, ty=ty, sx=sx, sy=sy)
        if ln == "grpSp":
            xf = ch.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
            ch_tx, ch_ty, ch_sx, ch_sy = box[0], box[1], sx, sy
            if xf is not None:
                ch_off = xf.find(f"{{{A_NS}}}chOff")
                ch_ext = xf.find(f"{{{A_NS}}}chExt")
                ext = xf.find(f"{{{A_NS}}}ext")
                if ext is not None and ch_ext is not None:
                    ew = int(ext.get("cx", "0"))
                    eh = int(ext.get("cy", "0"))
                    cw = int(ch_ext.get("cx", "0"))
                    chh = int(ch_ext.get("cy", "0"))
                    if cw > 0:
                        ch_sx = sx * (ew / float(cw))
                    if chh > 0:
                        ch_sy = sy * (eh / float(chh))
                if ch_off is not None:
                    cx0 = int(ch_off.get("x", "0")) / EMU_PER_PT
                    cy0 = int(ch_off.get("y", "0")) / EMU_PER_PT
                    ch_tx = box[0] - cx0 * ch_sx
                    ch_ty = box[1] - cy0 * ch_sy
            yield from _iter_tree_world(ch, tx=ch_tx, ty=ch_ty, sx=ch_sx, sy=ch_sy)
        else:
            yield (ln, ch, box)


def _extract_txbody_info(tx_body: ET._Element) -> dict[str, Any]:
    paras: list[str] = []
    sizes_pt: list[float] = []
    bolds: list[bool] = []
    fonts: list[str] = []
    colors: list[str] = []

    for p_el in tx_body.findall(f"{{{A_NS}}}p"):
        parts: list[str] = []
        for ch in p_el:
            ln = ch.tag.split("}")[-1]
            if ln in ("r", "fld"):
                rpr = ch.find(f"{{{A_NS}}}rPr")
                if rpr is not None:
                    if rpr.get("sz") and rpr.get("sz", "").isdigit():
                        sizes_pt.append(round(int(rpr.get("sz", "0")) / 100.0, 1))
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
            elif ln == "br":
                parts.append("\n")
        paras.append("".join(parts))

    # Fallback default paragraph properties when explicit run sz is omitted
    if not sizes_pt:
        for p_el in tx_body.findall(f"{{{A_NS}}}p"):
            dr = p_el.find(f"{{{A_NS}}}pPr/{{{A_NS}}}defRPr")
            if dr is not None and dr.get("sz", "").isdigit():
                sizes_pt.append(round(int(dr.get("sz", "0")) / 100.0, 1))

    body_pr = tx_body.find(f"{{{A_NS}}}bodyPr")
    vert_attr = (body_pr.get("vert") or "").strip() if body_pr is not None else ""
    non_empty = [p for p in paras if p.strip()]
    joined = "\n".join(paras).strip()
    return {
        "paragraphs": paras,
        "non_empty_count": len(non_empty),
        "text": joined,
        "max_pt": max(sizes_pt) if sizes_pt else None,
        "min_pt": min(sizes_pt) if sizes_pt else None,
        "bold": any(bolds),
        "fonts": sorted(set(fonts)),
        "colors": sorted(set(colors)),
        "is_vertical": vert_attr in _VERTICAL_TEXT_ATTRS,
    }


def _infer_role_hint(
    text: str,
    box: tuple[float, float, float, float],
    slide_idx: int,
    total_slides: int,
    max_pt: Optional[float],
    orig_u: float,
    slide_h: float,
    *,
    target_scene: str = "",
    slide_is_toc: bool = False,
    slide_is_closing: bool = False,
    is_vertical: bool = False,
) -> tuple[str, bool]:
    x, y, w, h = box
    stripped = re.sub(r"\s+", "", text)
    compact_spaced = re.sub(r"\s+", " ", text).strip()

    is_toc = (target_scene == "toc") or slide_is_toc
    if is_toc and stripped.upper() in _TOC_FIXED_TOKENS:
        return ("toc_fixed", False)
    if stripped in ("目录", "汇报目录"):
        return ("toc_fixed", False)

    if _DIGIT_SECTION_NUM_RE.fullmatch(stripped) and orig_u <= 1.2:
        return ("section_num", True)
    if _MULTI_CHAR_SECTION_NUM_RE.fullmatch(compact_spaced):
        return ("section_num", False)

    is_single_char = (
        len(stripped) == 1
        or (bool(re.fullmatch(r"\d{1,2}", stripped)) and orig_u <= 1.2)
    )
    if is_single_char:
        return ("section_num" if stripped.isdigit() else "single_char", True)

    pt = max_pt or 12.0
    if y >= slide_h - 48 and pt <= 12.5:
        return ("footer", False)
    if 1 < slide_idx < total_slides and not is_toc and y <= 68 and w <= 220 and orig_u <= 16.0 and pt <= 15.5:
        return ("nav_tab", False)

    is_closing = (target_scene == "closing") or (
        not target_scene and not is_toc and slide_is_closing
    )
    is_cover = (target_scene == "cover") or (
        not target_scene and not is_toc and not is_closing and slide_idx == 1
    )

    if is_cover:
        if pt >= 25.0 or (orig_u >= 4 and y < slide_h * 0.52 and pt >= 20.0):
            return ("cover_title", False)
        if pt >= 14.0 and y < slide_h * 0.68:
            return ("cover_subtitle", False)
        return ("cover_meta", False)
    if is_closing:
        if pt >= 24.0:
            return ("closing_title", False)
        return ("closing_subtitle", False)
    if y >= slide_h - 36 and pt <= 15.0:
        return ("footer", False)
    if y <= 105 and pt >= 17.5:
        return ("slide_title", False)
    if y <= 34 and pt <= 15.0 and orig_u <= 24.0:
        return ("slide_kicker", False)
    if y <= 105 and pt <= 14.0 and orig_u <= 18.0:
        return ("slide_kicker", False)
    if bool(re.fullmatch(r"[+-<>≤≥≈]?\s*\d+(?:[.,]\d+)?\s*(?:[%xX倍项篇件个年天小时分秒万亿kKmMgGtTpP/+]*)", stripped)):
        return ("kpi_value", False)
    cross_dim = w if is_vertical else h
    if orig_u <= 18.0 and (pt >= 12.5 or cross_dim <= 36.0):
        if target_scene == "toc" or is_toc:
            return ("toc_item", False)
        return ("card_title", False)
    return ("card_body", False)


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
    raw_row_h: list[float] = []
    for r in rows:
        h_attr = r.get("h", "")
        raw_row_h.append(int(h_attr) / EMU_PER_PT if h_attr.isdigit() and int(h_attr) > 0 else 0.0)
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

    grid_cols = tbl_el.findall(f"{{{A_NS}}}tblGrid/{{{A_NS}}}gridCol")
    raw_col_w = [
        int(gc.get("w", "0")) / EMU_PER_PT
        for gc in grid_cols
        if (gc.get("w") or "").isdigit() and int(gc.get("w", "0")) > 0
    ]
    summary: dict[str, Any] = {
        "table_idx": idx,
        "box_pt": list(box),
        "rows": len(rows),
        "cols": max_cols,
        "preview": preview,
    }
    if raw_col_w and len(raw_col_w) == max_cols and sum(raw_col_w) > 0.0 and box[2] > 0.0:
        scale_w = box[2] / sum(raw_col_w)
        summary["col_widths_pt"] = [round(w * scale_w, 1) for w in raw_col_w]
    if raw_row_h and all(h > 0.0 for h in raw_row_h) and sum(raw_row_h) > 0.0 and box[3] > 0.0:
        scale_h = box[3] / sum(raw_row_h)
        summary["row_heights_pt"] = [round(h * scale_h, 1) for h in raw_row_h]
    return summary


def _is_top_corner_academic_crest(
    box: tuple[float, float, float, float],
    sw_pt: float,
    sh_pt: float,
    slide_idx: int,
) -> bool:
    """Detect top-corner or cover-top-center institutional/university crest positions."""
    x, y, w, h = box
    if w <= 4.0 or h <= 4.0 or h > 115.0 or w > 220.0:
        return False
    asp = w / max(1.0, h)
    is_square_crest = 0.78 <= asp <= 1.28 and 24.0 <= w <= 112.0
    in_tl = y <= 40.0 and h <= 78.0 and x <= 68.0 and w <= 86.0
    in_tr = y <= 40.0 and h <= 78.0 and x >= sw_pt - 215.0 and w <= 210.0
    in_cover_top_center = (slide_idx == 1) and is_square_crest and y <= 115.0 and (sw_pt * 0.35 <= (x + w * 0.5) <= sw_pt * 0.65)
    return bool(in_tl or in_tr or in_cover_top_center)


def _locate_axis_index(offset: float, spans: list[float], total_len: float, count: int) -> int:
    if count <= 1 or total_len <= 0.0:
        return 0
    clamped = max(0.0, min(total_len - 1e-3, offset))
    if spans and len(spans) == count and sum(spans) > 0.0:
        acc = 0.0
        for idx_s, sp_w in enumerate(spans):
            acc += sp_w
            if clamped <= acc or idx_s == count - 1:
                return idx_s
    step = total_len / float(count)
    return max(0, min(count - 1, int(clamped // max(1e-3, step))))


def _classify_table_overlay_slots(
    tables: list[dict[str, Any]],
    slots: list[dict[str, Any]],
) -> tuple[list[dict[str, Any]], set[str]]:
    """Classify slots near/overlapping `<a:tbl>` into protected side-column card slots vs auto-hidden interior ghosts."""
    overlay_hints: list[dict[str, Any]] = []
    auto_hide_ids: set[str] = set()
    if not tables or not slots:
        return overlay_hints, auto_hide_ids

    for tbl in tables:
        tbx = tbl.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
        tx, ty, tw, th = float(tbx[0]), float(tbx[1]), float(tbx[2]), float(tbx[3])
        if tw <= 0.0 or th <= 0.0:
            continue

        near_records: list[dict[str, Any]] = []
        for sl in slots:
            sbx = sl.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
            sx, sy, sw_s, sh_s = float(sbx[0]), float(sbx[1]), float(sbx[2]), float(sbx[3])
            cx = sx + sw_s * 0.5
            cy = sy + sh_s * 0.5
            if (tx - 16.0 <= cx <= tx + tw + 16.0) and (ty - 42.0 <= cy <= ty + th + 16.0):
                near_records.append(sl)

        # Group vertically aligned column-card slots (>=3 stacked slots forming a distinct column over/near the table)
        col_cand = [
            sl for sl in near_records
            if float((sl.get("box_pt") or [0, 0, 0, 0])[2]) < tw * 0.65
        ]
        n_cand = len(col_cand)
        visited = [False] * n_cand
        side_column_sids: set[str] = set()
        for i in range(n_cand):
            if visited[i]:
                continue
            comp_idx = [i]
            visited[i] = True
            q_idx = [i]
            while q_idx:
                cur = q_idx.pop()
                bx_a = col_cand[cur].get("box_pt") or [0.0, 0.0, 0.0, 0.0]
                xa, ya, wa, ha = float(bx_a[0]), float(bx_a[1]), float(bx_a[2]), float(bx_a[3])
                cxa = xa + wa * 0.5
                for j in range(n_cand):
                    if visited[j]:
                        continue
                    bx_b = col_cand[j].get("box_pt") or [0.0, 0.0, 0.0, 0.0]
                    xb, yb, wb, hb = float(bx_b[0]), float(bx_b[1]), float(bx_b[2]), float(bx_b[3])
                    cxb = xb + wb * 0.5
                    if (abs(cxa - cxb) <= 32.0 or abs(xa - xb) <= 28.0) and max(wa, wb) <= min(wa, wb) * 2.4 + 24.0:
                        visited[j] = True
                        comp_idx.append(j)
                        q_idx.append(j)
            if len(comp_idx) >= 3:
                cys = [
                    float((col_cand[k].get("box_pt") or [0, 0, 0, 0])[1])
                    + float((col_cand[k].get("box_pt") or [0, 0, 0, 0])[3]) * 0.5
                    for k in comp_idx
                ]
                distinct_rows = len({int(round(cy_v / 14.0)) for cy_v in cys})
                if distinct_rows >= 3 and (max(cys) - min(cys)) >= 32.0:
                    for k in comp_idx:
                        side_column_sids.add(str(col_cand[k]["slot_id"]))

        preview = tbl.get("preview") or []
        n_rows = max(1, int(tbl.get("rows") or len(preview) or 1))
        n_cols = max(1, int(tbl.get("cols") or max((len(r) for r in preview), default=1) or 1))
        col_widths = [float(x) for x in (tbl.get("col_widths_pt") or [])]
        row_heights = [float(x) for x in (tbl.get("row_heights_pt") or [])]

        tbl_ghost_sids: list[str] = []
        for sl in near_records:
            sid = str(sl["slot_id"])
            sbx = sl.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
            sx, sy, sw_s, sh_s = float(sbx[0]), float(sbx[1]), float(sbx[2]), float(sbx[3])
            cx = sx + sw_s * 0.5
            cy = sy + sh_s * 0.5
            strictly_inside = (
                sw_s < tw * 0.65
                and sh_s < th * 0.55
                and (tx + 6.0 <= cx <= tx + tw - 6.0)
                and (ty + 3.0 <= cy <= ty + th - 3.0)
                and sx >= tx - 6.0
                and (sx + sw_s) <= (tx + tw + 6.0)
            )
            if not strictly_inside or sid in side_column_sids:
                continue

            # Keep slot editable when the underlying table cell or column is empty/placeholder background
            if preview:
                c_idx = _locate_axis_index(cx - tx, col_widths, tw, n_cols)
                r_idx = _locate_axis_index(cy - ty, row_heights, th, n_rows)
                cell_txt = ""
                if 0 <= r_idx < len(preview) and 0 <= c_idx < len(preview[r_idx]):
                    cell_txt = str(preview[r_idx][c_idx] or "").strip()
                col_non_empty = sum(
                    1 for row in preview if 0 <= c_idx < len(row) and str(row[c_idx] or "").strip()
                )
                if not cell_txt or col_non_empty <= max(1, len(preview) // 3):
                    continue

            tbl_ghost_sids.append(sid)
            auto_hide_ids.add(sid)

        if near_records:
            hint_entry: dict[str, Any] = {
                "table_idx": tbl.get("table_idx", 0),
                "table_box_pt": list(tbx),
                "overlapping_slots": [str(sl["slot_id"]) for sl in near_records],
            }
            if side_column_sids:
                hint_entry["side_column_slots"] = [
                    str(sl["slot_id"]) for sl in near_records if str(sl["slot_id"]) in side_column_sids
                ]
            if tbl_ghost_sids:
                hint_entry["interior_ghost_slots"] = tbl_ghost_sids
            overlay_hints.append(hint_entry)

    return overlay_hints, auto_hide_ids


_PLACEHOLDER_PIC_PH_TYPES: set[str] = {"pic", "clipart", "obj", "bitmap"}
_MATERIALIZED_PH_MEDIA_NAME = "ppt/media/ph_slot_frame.png"
_IMAGE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


def _make_neutral_placeholder_png_bytes() -> bytes:
    """Build a lightweight neutral textured placeholder PNG (grad_vis > 6.0, opaque) for empty picture frames."""
    arr = np.full((48, 64, 3), 238, dtype=np.uint8)
    for y_i in range(0, 48, 8):
        for x_i in range(0, 64, 8):
            if ((x_i // 8) + (y_i // 8)) % 2 == 1:
                arr[y_i : y_i + 8, x_i : x_i + 8, :] = (218, 225, 235)
    arr[0:2, :, :] = (196, 206, 220)
    arr[-2:, :, :] = (196, 206, 220)
    arr[:, 0:2, :] = (196, 206, 220)
    arr[:, -2:, :] = (196, 206, 220)
    buf = io.BytesIO()
    Image.fromarray(arr).save(buf, format="PNG")
    return buf.getvalue()


def _extract_layout_pic_ph_xfrms(
    zmap: dict[str, bytes],
    slide_part: str,
    rels_root: Optional[ET._Element],
) -> tuple[dict[str, ET._Element], dict[str, ET._Element]]:
    """Return `(by_idx, by_type)` `<a:xfrm>` maps from a slide's `slideLayout` XML."""
    by_idx: dict[str, ET._Element] = {}
    by_type: dict[str, ET._Element] = {}
    if rels_root is None:
        return (by_idx, by_type)
    layout_part = ""
    for rel in rels_root:
        if rel.get("TargetMode") == "External":
            continue
        rtype = (rel.get("Type") or "").lower()
        if rtype.endswith("/slidelayout"):
            layout_part = _resolve_rel(slide_part, rel.get("Target", ""))
            break
    if not layout_part or layout_part not in zmap:
        return (by_idx, by_type)
    try:
        l_root = ET.fromstring(zmap[layout_part])
    except Exception:
        return (by_idx, by_type)
    for sp in l_root.findall(f".//{{{P_NS}}}sp"):
        ph = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
        xf = sp.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
        if ph is None or xf is None:
            continue
        ph_idx = (ph.get("idx") or "").strip()
        ph_type = (ph.get("type") or "").strip().lower()
        if ph_idx and ph_idx not in by_idx:
            by_idx[ph_idx] = xf
        if ph_type and ph_type not in by_type:
            by_type[ph_type] = xf
    return (by_idx, by_type)


def _inject_sp_blipfill(sp_el: ET._Element, rid: str) -> bool:
    """Insert `<a:blipFill>` into `<p:spPr>` in schema-valid child order while preserving `<a:ln>` border."""
    sp_pr = sp_el.find(f"{{{P_NS}}}spPr")
    if sp_pr is None:
        return False
    for old_fill_ln in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
        for old_el in list(sp_pr.findall(f"{{{A_NS}}}{old_fill_ln}")):
            sp_pr.remove(old_el)
    bf = ET.Element(f"{{{A_NS}}}blipFill")
    bl = ET.SubElement(bf, f"{{{A_NS}}}blip")
    bl.set(f"{{{R_NS}}}embed", rid)
    st = ET.SubElement(bf, f"{{{A_NS}}}stretch")
    ET.SubElement(st, f"{{{A_NS}}}fillRect")
    insert_at = len(sp_pr)
    after_tags = {
        f"{{{A_NS}}}ln",
        f"{{{A_NS}}}effectLst",
        f"{{{A_NS}}}effectDag",
        f"{{{A_NS}}}scene3d",
        f"{{{A_NS}}}sp3d",
        f"{{{A_NS}}}extLst",
    }
    for idx_ch, ch in enumerate(sp_pr):
        if ch.tag in after_tags:
            insert_at = idx_ch
            break
    sp_pr.insert(insert_at, bf)
    return True


def _is_valid_image_blob(blob: Optional[bytes]) -> bool:
    if not blob:
        return False
    try:
        with Image.open(io.BytesIO(blob)) as im:
            return im.width > 0 and im.height > 0
    except Exception:
        return False


def _is_redx_tiny_icon_blob(blob: Optional[bytes]) -> bool:
    """Return True if `blob` is invalid/missing or renders a high-red corner-cross broken-image icon."""
    if not blob:
        return True
    try:
        with Image.open(io.BytesIO(blob)) as im:
            rgba = im.convert("RGBA").resize((32, 32), Image.Resampling.BILINEAR)
            arr = np.asarray(rgba, dtype=np.float32)
    except Exception:
        return True
    vis = arr[..., 3] >= 40.0
    if float(vis.mean()) < 0.02:
        return True
    red_px = vis & (arr[..., 0] >= 175.0) & ((arr[..., 0] - arr[..., 1]) >= 65.0) & ((arr[..., 0] - arr[..., 2]) >= 65.0)
    red_frac = float(red_px.sum()) / max(1.0, float(vis.sum()))
    if red_frac < 0.10:
        return False
    yy, xx = np.mgrid[0:32, 0:32]
    diag = (np.abs(xx - yy) <= 4) | (np.abs((31 - xx) - yy) <= 4)
    in_diag = float((red_px & diag).sum())
    out_diag = float((red_px & (~diag)).sum())
    return in_diag >= max(6.0, out_diag * 1.25)


def materialize_picture_placeholders_in_pptx(pptx_path: str | Path) -> int:
    """Materialize empty `<p:ph type='pic|clipArt|obj'/>` shapes, broken/external `<p:pic>` frames,
    and empty framed `>=110x80pt` boxes containing `<48x48pt` broken/red-X icons into clean replaceable
    image slots backed by `ppt/media/ph_slot_frame.png`.

    Returns the number of materialized/repaired placeholder frames.
    """
    target_p = Path(pptx_path).resolve()
    if not target_p.is_file():
        return 0
    with zipfile.ZipFile(str(target_p), "r") as zf:
        names = [n for n in zf.namelist() if not n.endswith("/")]
        zmap = {n: zf.read(n) for n in names}

    if "ppt/presentation.xml" not in zmap or "ppt/_rels/presentation.xml.rels" not in zmap:
        return 0
    slide_parts, (sw, sh) = _slide_paths_and_size(zmap)
    slide_area = max(1.0, sw * sh)
    materialized = 0
    need_ph_media = False

    def _ensure_ph_rel(rels_el: ET._Element) -> str:
        for r_el in rels_el:
            if r_el.get("Target") == "../media/ph_slot_frame.png" and r_el.get("TargetMode") != "External":
                return r_el.get("Id") or "rId999"
        used_ids = {r_el.get("Id") or "" for r_el in rels_el}
        n_id = len(used_ids) + 1
        while f"rId{n_id}" in used_ids:
            n_id += 1
        rid_new = f"rId{n_id}"
        r_new = ET.SubElement(rels_el, f"{{{REL_NS}}}Relationship")
        r_new.set("Id", rid_new)
        r_new.set("Type", _IMAGE_REL_TYPE)
        r_new.set("Target", "../media/ph_slot_frame.png")
        return rid_new

    for sp_part in slide_parts:
        sl_root = ET.fromstring(zmap[sp_part])
        sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            continue
        rels_p = _rels_path(sp_part)
        if rels_p in zmap:
            rels_root = ET.fromstring(zmap[rels_p])
        else:
            rels_root = ET.Element(f"{{{REL_NS}}}Relationships")

        r_map_int: dict[str, str] = {}
        r_ext_ids: set[str] = set()
        for rel in rels_root:
            rid_k = rel.get("Id") or ""
            if rel.get("TargetMode") == "External":
                r_ext_ids.add(rid_k)
            else:
                r_map_int[rid_k] = _resolve_rel(sp_part, rel.get("Target", ""))

        by_idx_xf, by_type_xf = _extract_layout_pic_ph_xfrms(zmap, sp_part, rels_root)
        slide_dirty = False

        # First ensure layout-inherited <a:xfrm> is copied onto empty <p:ph type="pic|clipArt|obj"/> shapes
        for sp_el in sp_tree.findall(f".//{{{P_NS}}}sp"):
            ph_el = sp_el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
            if ph_el is None:
                continue
            ph_type = (ph_el.get("type") or "").strip().lower()
            ph_idx = (ph_el.get("idx") or "").strip()
            if ph_type not in _PLACEHOLDER_PIC_PH_TYPES:
                continue
            sp_pr = sp_el.find(f"{{{P_NS}}}spPr")
            if sp_pr is not None and sp_pr.find(f"{{{A_NS}}}xfrm") is None:
                src_xf = by_idx_xf.get(ph_idx) if ph_idx in by_idx_xf else by_type_xf.get(ph_type)
                if src_xf is not None:
                    sp_pr.insert(0, ET.fromstring(ET.tostring(src_xf)))

        world_nodes = list(_iter_tree_world(sp_tree))
        parent_map = {child: parent for parent in sp_tree.iter() for child in parent}

        occupied_boxes: list[tuple[float, float, float, float]] = []
        tiny_broken_or_icon_pics: list[tuple[ET._Element, tuple[float, float, float, float], bool]] = []
        empty_frame_sps: list[tuple[ET._Element, tuple[float, float, float, float]]] = []

        for ln, el, box in world_nodes:
            w, h = box[2], box[3]
            if ln == "sp":
                tx_b = el.find(f"{{{P_NS}}}txBody")
                txt = "".join(t.text or "" for t in tx_b.findall(f".//{{{A_NS}}}t")).strip() if tx_b is not None else ""
                sbf = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill")
                if txt:
                    occupied_boxes.append(box)
                    continue
                if sbf is not None and sbf.find(f".//{{{A_NS}}}blip") is not None:
                    bl = sbf.find(f".//{{{A_NS}}}blip")
                    rid = bl.get(f"{{{R_NS}}}embed", "") if bl is not None else ""
                    rlink = bl.get(f"{{{R_NS}}}link", "") if bl is not None else ""
                    mp = r_map_int.get(rid, "")
                    has_svg_b = bl is not None and bl.find(f".//{{{ASVG_NS}}}svgBlip") is not None
                    if not has_svg_b and (not mp or not _is_valid_image_blob(zmap.get(mp)) or (not rid and rlink in r_ext_ids)):
                        if w >= 68.0 and h >= 52.0 and (w * h) < 0.58 * slide_area and bl is not None:
                            ph_rid = _ensure_ph_rel(rels_root)
                            bl.set(f"{{{R_NS}}}embed", ph_rid)
                            bl.attrib.pop(f"{{{R_NS}}}link", None)
                            need_ph_media = True
                            slide_dirty = True
                            materialized += 1
                    occupied_boxes.append(box)
                    continue
                ph_el = el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                ph_type = (ph_el.get("type") or "").strip().lower() if ph_el is not None else ""
                if ph_type in _PLACEHOLDER_PIC_PH_TYPES and w >= 68.0 and h >= 52.0 and (w * h) < 0.62 * slide_area:
                    ph_rid = _ensure_ph_rel(rels_root)
                    if _inject_sp_blipfill(el, ph_rid):
                        need_ph_media = True
                        slide_dirty = True
                        materialized += 1
                        occupied_boxes.append(box)
                    continue
                sp_pr = el.find(f"{{{P_NS}}}spPr")
                prst = sp_pr.find(f"{{{A_NS}}}prstGeom") if sp_pr is not None else None
                prst_n = (prst.get("prst") or "") if prst is not None else ""
                has_border_or_fill = sp_pr is not None and (
                    sp_pr.find(f"{{{A_NS}}}ln") is not None
                    or sp_pr.find(f"{{{A_NS}}}solidFill") is not None
                    or el.find(f"{{{P_NS}}}style/{{{A_NS}}}lnRef") is not None
                )
                if (
                    w >= 110.0
                    and h >= 80.0
                    and (w * h) < 0.52 * slide_area
                    and prst_n in _RECT_LIKE_PRST_GEOMS
                    and has_border_or_fill
                ):
                    empty_frame_sps.append((el, box))
            elif ln == "pic":
                bl = el.find(f".//{{{A_NS}}}blip")
                rid = bl.get(f"{{{R_NS}}}embed", "") if bl is not None else ""
                rlink = bl.get(f"{{{R_NS}}}link", "") if bl is not None else ""
                mp = r_map_int.get(rid, "")
                has_svg_b = bl is not None and bl.find(f".//{{{ASVG_NS}}}svgBlip") is not None
                blob_p = zmap.get(mp) if mp else None
                is_broken = (not has_svg_b) and (not mp or not _is_valid_image_blob(blob_p) or (not rid and rlink in r_ext_ids))
                if w < 48.0 and h < 48.0:
                    is_redx_or_broken = is_broken or (not has_svg_b and _is_redx_tiny_icon_blob(blob_p))
                    tiny_broken_or_icon_pics.append((el, box, is_redx_or_broken))
                else:
                    if is_broken and w >= 68.0 and h >= 52.0 and (w * h) < 0.58 * slide_area and bl is not None:
                        ph_rid = _ensure_ph_rel(rels_root)
                        bl.set(f"{{{R_NS}}}embed", ph_rid)
                        bl.attrib.pop(f"{{{R_NS}}}link", None)
                        need_ph_media = True
                        slide_dirty = True
                        materialized += 1
                    occupied_boxes.append(box)
            elif ln == "graphicFrame":
                occupied_boxes.append(box)

        # Pair empty >=110x80pt framed rectangles with enclosed <48x48pt broken/placeholder icons
        removed_tiny: set[ET._Element] = set()
        for frame_el, f_box in empty_frame_sps:
            fx, fy, fw, fh = f_box
            f_area = max(1.0, fw * fh)
            if any(_rect_inter_area_pt2(f_box, obx) / max(1.0, min(f_area, obx[2] * obx[3])) >= 0.25 for obx in occupied_boxes):
                continue
            enclosed_icons: list[tuple[ET._Element, bool]] = []
            for t_el, t_box, is_rx in tiny_broken_or_icon_pics:
                if t_el in removed_tiny:
                    continue
                tcx = t_box[0] + t_box[2] * 0.5
                tcy = t_box[1] + t_box[3] * 0.5
                if (fx + 2.0 <= tcx <= fx + fw - 2.0) and (fy + 2.0 <= tcy <= fy + fh - 2.0):
                    enclosed_icons.append((t_el, is_rx))
            if len(enclosed_icons) == 1:
                icon_el, _is_rx = enclosed_icons[0]
                ph_rid = _ensure_ph_rel(rels_root)
                if _inject_sp_blipfill(frame_el, ph_rid):
                    par = parent_map.get(icon_el)
                    if par is not None:
                        par.remove(icon_el)
                        removed_tiny.add(icon_el)
                    need_ph_media = True
                    slide_dirty = True
                    materialized += 1
                    occupied_boxes.append(f_box)

        # Remove any remaining standalone <48x48pt broken/red-X icons not belonging to a valid image
        for t_el, _t_box, is_rx in tiny_broken_or_icon_pics:
            if t_el in removed_tiny or not is_rx:
                continue
            par = parent_map.get(t_el)
            if par is not None:
                par.remove(t_el)
                removed_tiny.add(t_el)
                slide_dirty = True

        if slide_dirty:
            zmap[sp_part] = ET.tostring(sl_root, xml_declaration=True, encoding="UTF-8")
            zmap[rels_p] = ET.tostring(rels_root, xml_declaration=True, encoding="UTF-8")

    if materialized <= 0 and not need_ph_media:
        # Still persist if broken tiny red-X icons were cleaned on any slide
        pass
    if need_ph_media and _MATERIALIZED_PH_MEDIA_NAME not in zmap:
        zmap[_MATERIALIZED_PH_MEDIA_NAME] = _make_neutral_placeholder_png_bytes()
        if "[Content_Types].xml" in zmap:
            ct_root = ET.fromstring(zmap["[Content_Types].xml"])
            has_png_ct = any((el.get("Extension") or "").lower() == "png" for el in ct_root)
            if not has_png_ct:
                ct_ns = ct_root.tag.split("}")[0].lstrip("{") if "}" in ct_root.tag else ""
                d_tag = f"{{{ct_ns}}}Default" if ct_ns else "Default"
                d_el = ET.SubElement(ct_root, d_tag)
                d_el.set("Extension", "png")
                d_el.set("ContentType", "image/png")
                zmap["[Content_Types].xml"] = ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8")

    if materialized > 0 or need_ph_media:
        tmp_out = target_p.with_suffix(".ph_tmp.pptx")
        with zipfile.ZipFile(str(tmp_out), "w", compression=zipfile.ZIP_DEFLATED) as zout:
            written: set[str] = set()
            for n in names:
                if n in zmap:
                    zout.writestr(n, zmap[n])
                    written.add(n)
            for n, blob in zmap.items():
                if n not in written:
                    zout.writestr(n, blob)
        tmp_out.replace(target_p)
    return materialized


def extract_slot_contract(
    pptx_path: str | Path,
    out_json: str | Path | None = None,
    *,
    include_empty: bool = False,
    slide_scenes: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Extract an actionable slot-by-slot contract for lossless rewriting.

    Captures:
    - Ordered text slots with world-coordinate bounding boxes (`x_pt, y_pt, w_pt, h_pt`),
      `orig_u`, `[min_u, max_u]` (`0.72x..1.06x`), `single_char` flags, fonts, and `role_hint`.
    - `sync_groups` clustering repeating cross-slide labels (navigation tabs, section kickers, footers).
    - `charts` (native `<c:chart>` title, categories, series, and linked `.xlsx`).
    - `tables` + `table_overlay_hints` (text shapes overlapping or adjacent to `<a:tbl>` frames).
    - `replaceable_pics` classifying `<p:pic>` photos vs tiled/svg/decorative icons.
    """
    src = Path(pptx_path).resolve()
    with zipfile.ZipFile(str(src), "r") as z:
        zmap = {n: z.read(n) for n in z.namelist() if not n.endswith("/")}

    slide_parts, (sw, sh) = _slide_paths_and_size(zmap)
    total_slides = len(slide_parts)
    slide_area = max(1.0, sw * sh)
    theme_scheme = _resolve_theme_scheme_colors(zmap)

    # Pre-count distinct slide appearances per media signature to distinguish master background chrome from single-slide portrait rows
    media_sig_cache: dict[str, str] = {}

    def _media_sig(part_name: str) -> str:
        if not part_name:
            return ""
        if part_name not in media_sig_cache:
            blob = zmap.get(part_name)
            media_sig_cache[part_name] = hashlib.sha1(blob).hexdigest() if blob else part_name
        return media_sig_cache[part_name]

    deck_media_slide_counts: dict[str, int] = {}
    for _sp_scan in slide_parts:
        _rels_scan = _rels_path(_sp_scan)
        _rm_scan: dict[str, str] = {}
        if _rels_scan in zmap:
            try:
                for _rel in ET.fromstring(zmap[_rels_scan]):
                    if _rel.get("TargetMode") != "External":
                        _rm_scan[_rel.get("Id") or ""] = _resolve_rel(_sp_scan, _rel.get("Target", ""))
            except Exception:
                pass
        try:
            _rt_scan = ET.fromstring(zmap[_sp_scan])
        except Exception:
            continue
        _seen_sigs: set[str] = set()
        for _bl in _rt_scan.findall(f".//{{{A_NS}}}blip"):
            _mp = _rm_scan.get(_bl.get(f"{{{R_NS}}}embed", ""), "")
            if _mp:
                _sig = _media_sig(_mp)
                if _sig:
                    _seen_sigs.add(_sig)
        for _sig in _seen_sigs:
            deck_media_slide_counts[_sig] = deck_media_slide_counts.get(_sig, 0) + 1
    master_repeat_slide_thresh = max(3, int(math.ceil(total_slides * 0.45))) if total_slides >= 4 else 3

    slides_out: list[dict[str, Any]] = []
    label_occurrences: dict[str, list[dict[str, Any]]] = {}
    media_cache: dict[str, tuple[int, int, float, float, float, float]] = {}
    detected_donor_brands: set[str] = set()
    explicit_brand_re = re.compile(r"(慧灵办公|LOGO\s*HERE|某某科技|某某大学|某某学院)", re.IGNORECASE)
    scene_by_slide: dict[int, str] = {
        int(item["slide"]): str(item.get("target_scene") or "")
        for item in (slide_scenes or [])
        if isinstance(item, dict) and "slide" in item
    }

    def _extract_clr_change_key_rgb(blip_node: Optional[ET._Element]) -> Optional[tuple[int, int, int]]:
        if blip_node is None:
            return None
        cc = blip_node.find(f"{{{A_NS}}}clrChange")
        if cc is None:
            return None
        clr_to = cc.find(f"{{{A_NS}}}clrTo")
        if clr_to is None:
            return None
        alphas = [int(a.get("val", "100000")) for a in clr_to.findall(f".//{{{A_NS}}}alpha") if (a.get("val") or "").isdigit()]
        if not alphas or min(alphas) > 5000:
            return None
        clr_from = cc.find(f"{{{A_NS}}}clrFrom")
        if clr_from is not None:
            srgb = clr_from.find(f".//{{{A_NS}}}srgbClr")
            if srgb is not None and len(srgb.get("val") or "") == 6:
                hx = (srgb.get("val") or "FFFFFF").upper()
                try:
                    return (int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))
                except ValueError:
                    pass
        return (255, 255, 255)

    def _compute_foreground_subbox(
        part_name: str,
        box_xywh: tuple[float, float, float, float],
        clr_key_rgb: Optional[tuple[int, int, int]] = None,
    ) -> tuple[float, float, Optional[list[float]]]:
        blob = zmap.get(part_name)
        if not blob:
            return (0.0, 1.0, None)
        try:
            with Image.open(io.BytesIO(blob)) as im:
                rgba = im.convert("RGBA")
                thumb = rgba.resize((min(160, max(4, im.width)), min(160, max(4, im.height))), Image.Resampling.BILINEAR)
                arr = np.asarray(thumb, dtype=np.float32)
                fg_mask = arr[..., 3] >= 28.0
                if clr_key_rgb is not None:
                    kr, kg, kb = clr_key_rgb
                    key_mask = (
                        (np.abs(arr[..., 0] - kr) <= 22.0)
                        & (np.abs(arr[..., 1] - kg) <= 22.0)
                        & (np.abs(arr[..., 2] - kb) <= 22.0)
                    )
                    fg_mask = fg_mask & (~key_mask)
                fg_frac = float(fg_mask.mean())
                eff_alpha = round(1.0 - fg_frac, 3)
                eff_opaque = round(fg_frac, 3)
                if not fg_mask.any() or fg_frac >= 0.82 or fg_frac < 0.015:
                    return (eff_alpha, eff_opaque, None)
                ys, xs = np.where(fg_mask)
                th_h, th_w = fg_mask.shape
                u0 = max(0.0, (float(xs.min()) / max(1.0, float(th_w))) - 0.03)
                u1 = min(1.0, (float(xs.max() + 1) / max(1.0, float(th_w))) + 0.03)
                v0 = max(0.0, (float(ys.min()) / max(1.0, float(th_h))) - 0.03)
                v1 = min(1.0, (float(ys.max() + 1) / max(1.0, float(th_h))) + 0.03)
                bx0, by0, bw0, bh0 = box_xywh
                fg_box = [
                    round(bx0 + u0 * bw0, 1),
                    round(by0 + v0 * bh0, 1),
                    round(max(20.0, (u1 - u0) * bw0), 1),
                    round(max(20.0, (v1 - v0) * bh0), 1),
                ]
                return (eff_alpha, eff_opaque, fg_box)
        except Exception:
            return (0.0, 1.0, None)

    def _inspect_media(part_name: str) -> tuple[int, int, float, float, float, float]:
        if part_name in media_cache:
            return media_cache[part_name]
        blob = zmap.get(part_name)
        if not blob:
            media_cache[part_name] = (0, 0, 0.0, 0.0, 0.0, 0.0)
            return (0, 0, 0.0, 0.0, 0.0, 0.0)
        try:
            with Image.open(io.BytesIO(blob)) as im:
                iw, ih = im.size
                rgba = im.convert("RGBA")
                thumb = rgba.resize((min(128, max(2, iw)), min(96, max(2, ih))), Image.Resampling.BILINEAR)
                arr = np.asarray(thumb, dtype=np.float32)
                rgb = arr[..., :3]
                a_ch = arr[..., 3]
                if im.mode in ("RGBA", "LA") or "transparency" in im.info:
                    alpha_frac = float((a_ch < 240).mean())
                    opaque_frac = float((a_ch >= 245).mean())
                    vis_mask = a_ch >= 32
                    hard_of_vis = float((a_ch[vis_mask] >= 225).mean()) if vis_mask.any() else 0.0
                else:
                    alpha_frac = 0.0
                    opaque_frac = 1.0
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
                media_cache[part_name] = (
                    int(iw),
                    int(ih),
                    round(alpha_frac, 3),
                    round(opaque_frac, 3),
                    round(hard_of_vis, 3),
                    round(grad_vis, 2),
                )
        except Exception:
            media_cache[part_name] = (0, 0, 0.0, 0.0, 0.0, 0.0)
        return media_cache[part_name]

    for s_idx, sp_part in enumerate(slide_parts, start=1):
        sl_root = ET.fromstring(zmap[sp_part])
        sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            slides_out.append({
                "slide": s_idx,
                "part": sp_part,
                "slots": [],
                "char_clusters": [],
                "charts": [],
                "tables": [],
                "table_overlay_hints": [],
                "replaceable_pics": [],
                "dead_solid_placeholders": [],
            })
            continue

        rels_p = _rels_path(sp_part)
        r_map: dict[str, str] = {}
        rels_root_cur: Optional[ET._Element] = None
        if rels_p in zmap:
            rels_root_cur = ET.fromstring(zmap[rels_p])
            for rel in rels_root_cur:
                if rel.get("TargetMode") != "External":
                    r_map[rel.get("Id") or ""] = _resolve_rel(sp_part, rel.get("Target", ""))
        layout_xf_by_idx, layout_xf_by_type = _extract_layout_pic_ph_xfrms(zmap, sp_part, rels_root_cur)

        slots: list[dict[str, Any]] = []
        charts: list[dict[str, Any]] = []
        tables: list[dict[str, Any]] = []
        pics: list[dict[str, Any]] = []
        unmaterialized_sp_pic_placeholders: list[tuple[int, str, tuple[float, float, float, float]]] = []
        empty_framed_sp_boxes: list[tuple[float, float, float, float]] = []
        has_base_backdrop = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg") is not None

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
                            hit_c = m.group(0).strip()
                            if hit_c and norm_key(hit_c) not in _NEVER_DONOR_BRAND_NORMS:
                                detected_donor_brands.add(hit_c)
            if cx >= sw - 210.0 and cy <= 46.0 and cw <= 195.0 and ch_h <= 54.0:
                for nv in ch.findall(f".//{{{P_NS}}}cNvPr"):
                    nv_name = (nv.get("name") or "").strip()
                    if nv_name and CORNER_LOGO_NAME_RE.search(nv_name):
                        detected_donor_brands.add(f"logo:{nv_name}")

        raw_sp_candidates: list[tuple[int, str, tuple[float, float, float, float], dict[str, Any]]] = []
        raw_solid_rect_candidates: list[dict[str, Any]] = []
        pic_i = 0
        chart_i = 0
        tbl_i = 0

        world_nodes = list(_iter_tree_world(sp_tree))
        slide_media_counts: dict[str, int] = {}
        for _pre_ln, _pre_el, _pre_box in world_nodes:
            _m_part = ""
            if _pre_ln == "pic":
                _bl = _pre_el.find(f".//{{{A_NS}}}blip")
                _rid = _bl.get(f"{{{R_NS}}}embed", "") if _bl is not None else ""
                _m_part = r_map.get(_rid, "")
            elif _pre_ln == "sp":
                _tx_b = _pre_el.find(f"{{{P_NS}}}txBody")
                _has_t = any((t.text or "").strip() for t in _tx_b.findall(f".//{{{A_NS}}}t")) if _tx_b is not None else False
                _sbf = _pre_el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill")
                if not _has_t and _sbf is not None:
                    _bl = _sbf.find(f".//{{{A_NS}}}blip")
                    _rid = _bl.get(f"{{{R_NS}}}embed", "") if _bl is not None else ""
                    _m_part = r_map.get(_rid, "")
            if _m_part:
                slide_media_counts[_m_part] = slide_media_counts.get(_m_part, 0) + 1

        for dom_idx, (ln, el, box) in enumerate(world_nodes):
            nv_pr = el.find(f".//{{{P_NS}}}cNvPr")
            shape_name = nv_pr.get("name", "") if nv_pr is not None else ""
            is_sp_blip_fill = False
            if ln == "sp":
                tx_body = el.find(f"{{{P_NS}}}txBody")
                info = (
                    _extract_txbody_info(tx_body)
                    if tx_body is not None
                    else {
                        "text": "",
                        "paragraphs": [],
                        "max_pt": 12.0,
                        "bold": False,
                        "fonts": [],
                        "colors": [],
                        "is_vertical": False,
                    }
                )
                text = info["text"]
                sp_blip_fill = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill")
                if not text and sp_blip_fill is not None and sp_blip_fill.find(f".//{{{A_NS}}}blip") is not None:
                    ln = "pic"
                    is_sp_blip_fill = True
                elif not text and is_outlined_curve_banner(el, box):
                    est_pt = round(min(22.0, max(13.0, box[3] * 0.56)), 1)
                    est_chars = max(6, min(18, int(round(box[2] / max(14.0, est_pt * 1.15)))))
                    info = {
                        "text": "",
                        "paragraphs": [],
                        "max_pt": est_pt,
                        "bold": True,
                        "fonts": [],
                        "colors": ["FFFFFF"],
                        "is_vertical": False,
                        "is_outlined_curve_banner": True,
                        "est_banner_u": float(est_chars),
                    }
                    raw_sp_candidates.append((dom_idx, shape_name or "outlined_curve_banner", box, info))
                    continue
                else:
                    if not text:
                        ph_el_sp = el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
                        ph_type_sp = (ph_el_sp.get("type") or "").strip().lower() if ph_el_sp is not None else ""
                        ph_idx_sp = (ph_el_sp.get("idx") or "").strip() if ph_el_sp is not None else ""
                        eff_sp_box = box
                        if ph_type_sp in _PLACEHOLDER_PIC_PH_TYPES and (eff_sp_box[2] <= 0.0 or eff_sp_box[3] <= 0.0):
                            inh_xf = layout_xf_by_idx.get(ph_idx_sp) if ph_idx_sp in layout_xf_by_idx else layout_xf_by_type.get(ph_type_sp)
                            if inh_xf is not None:
                                _off_i = inh_xf.find(f"{{{A_NS}}}off")
                                _ext_i = inh_xf.find(f"{{{A_NS}}}ext")
                                eff_sp_box = (
                                    round(int(_off_i.get("x", "0")) / EMU_PER_PT, 1) if _off_i is not None else 0.0,
                                    round(int(_off_i.get("y", "0")) / EMU_PER_PT, 1) if _off_i is not None else 0.0,
                                    round(int(_ext_i.get("cx", "0")) / EMU_PER_PT, 1) if _ext_i is not None else 0.0,
                                    round(int(_ext_i.get("cy", "0")) / EMU_PER_PT, 1) if _ext_i is not None else 0.0,
                                )
                        if (
                            ph_type_sp in _PLACEHOLDER_PIC_PH_TYPES
                            and eff_sp_box[2] >= 68.0
                            and eff_sp_box[3] >= 52.0
                            and (eff_sp_box[2] * eff_sp_box[3]) < 0.62 * slide_area
                        ):
                            unmaterialized_sp_pic_placeholders.append((dom_idx, shape_name or f"Picture Placeholder {len(unmaterialized_sp_pic_placeholders) + 1}", eff_sp_box))
                            continue

                        sp_pr_f = el.find(f"{{{P_NS}}}spPr")
                        prst_f = sp_pr_f.find(f"{{{A_NS}}}prstGeom") if sp_pr_f is not None else None
                        prst_nf = (prst_f.get("prst") or "") if prst_f is not None else ""
                        has_border_f = sp_pr_f is not None and (
                            sp_pr_f.find(f"{{{A_NS}}}ln") is not None
                            or sp_pr_f.find(f"{{{A_NS}}}solidFill") is not None
                            or el.find(f"{{{P_NS}}}style/{{{A_NS}}}lnRef") is not None
                        )
                        if (
                            box[2] >= 110.0
                            and box[3] >= 80.0
                            and (box[2] * box[3]) < 0.52 * slide_area
                            and prst_nf in _RECT_LIKE_PRST_GEOMS
                            and has_border_f
                        ):
                            empty_framed_sp_boxes.append(box)

                        ix0_s, iy0_s = max(0.0, box[0]), max(0.0, box[1])
                        ix1_s, iy1_s = min(sw, box[0] + box[2]), min(sh, box[1] + box[3])
                        vw_s, vh_s = max(0.0, ix1_s - ix0_s), max(0.0, iy1_s - iy0_s)
                        v_area_s = vw_s * vh_s
                        is_full_backdrop_sp = v_area_s >= 0.78 * slide_area
                        is_edge_chrome_bar = (
                            (vw_s >= 0.85 * sw and vh_s <= 0.24 * sh and (iy0_s <= 18.0 or iy1_s >= sh - 18.0))
                            or (vh_s >= 0.82 * sh and vw_s <= 0.22 * sw and (ix0_s <= 12.0 or ix1_s >= sw - 12.0))
                        )
                        if (
                            v_area_s >= 4800.0
                            and (box[2] * box[3]) >= 4800.0
                            and min(vw_s, vh_s) >= 36.0
                            and not is_full_backdrop_sp
                            and not is_edge_chrome_bar
                        ):
                            solid_info = _extract_solid_sp_fill_hex_and_sat(el, theme_scheme)
                            if solid_info is not None:
                                hex6_s, hsv_sat_s, hsv_val_s, alpha_s = solid_info
                                if alpha_s >= 0.55 and hsv_sat_s >= 0.62 and hsv_val_s >= 0.52:
                                    raw_solid_rect_candidates.append({
                                        "shape_name": shape_name,
                                        "dom_z": dom_idx,
                                        "box_pt": list(box),
                                        "fill_hex": f"#{hex6_s}",
                                        "area_pt2": round(box[2] * box[3], 1),
                                        "saturation": round(hsv_sat_s, 3),
                                    })
                        if not include_empty:
                            continue
                    t_str = text.strip()
                    if (
                        len(t_str) == 1
                        and not t_str.isalnum()
                        and ord(t_str) < 0x2460
                        and (box[2] * box[3]) >= 25000.0
                        and el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}custGeom") is not None
                    ):
                        info["is_stray_geom_punct"] = True
                    raw_sp_candidates.append((dom_idx, shape_name, box, info))
                    continue

            if ln == "pic":
                blip = el.find(f".//{{{A_NS}}}blip")
                rid = blip.get(f"{{{R_NS}}}embed", "") if blip is not None else ""
                media_part = r_map.get(rid, "")
                has_svg = blip is not None and blip.find(f".//{{{ASVG_NS}}}svgBlip") is not None
                clr_key_rgb = _extract_clr_change_key_rgb(blip)
                has_clr_change_key = clr_key_rgb is not None
                bf_node = el.find(f"{{{P_NS}}}blipFill")
                if bf_node is None:
                    bf_node = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill")
                is_tiled = bf_node is not None and bf_node.find(f"{{{A_NS}}}tile") is not None
                w, h = box[2], box[3]
                area = round(w * h, 1)
                ix0, iy0 = max(0.0, box[0]), max(0.0, box[1])
                ix1, iy1 = min(sw, box[0] + w), min(sh, box[1] + h)
                canvas_area = max(0.0, ix1 - ix0) * max(0.0, iy1 - iy0)
                px_w, px_h, alpha_frac, opaque_frac, hard_of_vis, grad_vis = _inspect_media(media_part)
                fg_box_pt: Optional[list[float]] = None
                if has_clr_change_key or alpha_frac >= 0.18:
                    eff_a, eff_op, fg_box_pt = _compute_foreground_subbox(media_part, box, clr_key_rgb)
                    if has_clr_change_key and eff_a > alpha_frac:
                        alpha_frac = eff_a
                        opaque_frac = eff_op
                aspect_max = max(w, h) / max(1.0, min(w, h))
                media_use_count = slide_media_counts.get(media_part, 0)

                is_named_backdrop = shape_name.lower().startswith("openppt_backdrop")
                is_full_slide_backdrop_layer = (
                    not has_svg
                    and not is_tiled
                    and w >= 0.90 * sw
                    and h >= 0.82 * sh
                    and alpha_frac < 0.20
                )
                is_full_width_stage_banner = (
                    not has_svg
                    and not is_tiled
                    and w >= 0.90 * sw
                    and alpha_frac < 0.20
                    and (
                        (0.40 * sh <= h < 0.82 * sh)
                        or (0.24 * sh < h < 0.40 * sh and (box[1] <= 0.08 * sh or (box[1] + h) >= 0.92 * sh))
                    )
                )
                is_full_width_header_footer_strip = (
                    not has_svg
                    and not is_tiled
                    and w >= 0.84 * sw
                    and h <= 0.42 * sh
                    and (box[1] <= 0.18 * sh or (box[1] + h) >= 0.80 * sh)
                )
                is_top_header_strip = (
                    not has_svg
                    and box[1] <= 8.0
                    and h <= 64.0
                    and aspect_max >= 3.6
                    and box[0] >= sw * 0.58
                )
                is_primary_base_backdrop = (
                    is_named_backdrop
                    or is_full_slide_backdrop_layer
                    or is_full_width_stage_banner
                    or (not has_base_backdrop and canvas_area >= 0.84 * slide_area and alpha_frac < 0.10)
                )
                is_stacked_donor_scene_overlay = (
                    has_base_backdrop
                    and not is_primary_base_backdrop
                    and not is_full_width_header_footer_strip
                    and not has_svg
                    and not is_tiled
                    and canvas_area >= 0.58 * slide_area
                    and grad_vis >= 7.8
                    and hard_of_vis >= 0.11
                )
                is_materialized_ph = media_part.endswith("ph_slot_frame.png")
                is_unbacked_broken_frame = (
                    not has_svg
                    and not is_tiled
                    and px_w == 0
                    and px_h == 0
                    and w >= 68.0
                    and h >= 52.0
                    and canvas_area >= 3500.0
                    and canvas_area < 0.58 * slide_area
                )
                is_thin_pill_foil = (not is_materialized_ph) and is_sp_blip_fill and (min(w, h) <= 44.0 or aspect_max >= 3.0)

                is_compact_near_square = (
                    max(w, h) <= 140.0
                    and aspect_max <= 2.35
                    and canvas_area < 16500.0
                )
                is_ultra_faint_glow = (
                    (not is_unbacked_broken_frame)
                    and grad_vis < 0.42
                    and hard_of_vis < 0.08
                    and opaque_frac < 0.008
                )
                allow_lighting_overlay = (
                    not is_compact_near_square
                    or media_use_count >= 3
                    or is_ultra_faint_glow
                )
                is_smooth_light_ribbon = (
                    not has_svg
                    and not is_tiled
                    and not has_clr_change_key
                    and alpha_frac >= 0.35
                    and grad_vis < 5.4
                    and (hard_of_vis < 0.42 or opaque_frac < 0.10 or aspect_max >= 3.0)
                    and allow_lighting_overlay
                )
                is_large_hero_cutout = (
                    not has_svg
                    and not is_tiled
                    and not is_thin_pill_foil
                    and (
                        (has_clr_change_key and canvas_area >= 16500.0 and min(w, h) >= 36.0)
                        or (
                            alpha_frac >= 0.15
                            and 0.16 * slide_area <= canvas_area < 0.58 * slide_area
                            and grad_vis >= 6.5
                            and hard_of_vis >= 0.24
                        )
                    )
                )
                is_small_cutout_sticker = (
                    not has_svg
                    and not is_tiled
                    and not is_thin_pill_foil
                    and alpha_frac >= 0.15
                    and 1400.0 <= canvas_area < 0.16 * slide_area
                    and min(w, h) >= 20.0
                    and (
                        (0.055 <= opaque_frac <= 0.88 and min(w, h) >= 38.0 and aspect_max <= 2.65 and grad_vis >= 6.0)
                        or (hard_of_vis >= 0.24 and opaque_frac >= 0.015 and grad_vis >= 6.0)
                        or (box[1] <= 90.0 and h <= 62.0 and aspect_max >= 4.2 and alpha_frac >= 0.40)
                    )
                )

                is_engine_owned_asset = (not is_named_backdrop) and (
                    shape_name.lower().startswith(("openppt_", "useremblem", "hud_", "pedestal_", "chart_"))
                    or any(tok in media_part.lower() for tok in ("openppt_", "user_emblem_", "pedestal", "hud_flare", "chflr_", "chhdr_", "chped_", "charr_"))
                )
                if is_primary_base_backdrop:
                    p_role = "backdrop_photo"
                    has_base_backdrop = True
                elif is_engine_owned_asset or is_top_header_strip or is_full_width_header_footer_strip:
                    p_role = "lighting_overlay"
                elif is_stacked_donor_scene_overlay:
                    p_role = "donor_backdrop_overlay"
                elif canvas_area >= 0.65 * slide_area and grad_vis < 7.8:
                    p_role = "backdrop_photo"
                    has_base_backdrop = True
                elif is_thin_pill_foil:
                    p_role = "decor_or_icon"
                elif is_smooth_light_ribbon or (
                    allow_lighting_overlay
                    and not has_svg
                    and not is_tiled
                    and alpha_frac >= 0.45
                    and hard_of_vis < 0.24
                    and (min(w, h) >= 54.0 or alpha_frac >= 0.75 or aspect_max >= 3.2)
                ):
                    p_role = "lighting_overlay"
                elif is_materialized_ph or is_unbacked_broken_frame:
                    p_role = "content_photo"
                elif is_large_hero_cutout or is_small_cutout_sticker:
                    p_role = "content_photo"
                elif not has_svg and not is_tiled and (
                    (min(w, h) >= 36.0 and canvas_area >= 2200.0 and alpha_frac < 0.65 and grad_vis >= 4.2)
                    or (min(w, h) >= 18.0 and max(w, h) >= 52.0 and alpha_frac < 0.25 and grad_vis >= 4.2)
                    or (
                        min(w, h) >= 38.0
                        and 2400.0 <= canvas_area < 0.58 * slide_area
                        and alpha_frac >= 0.15
                        and alpha_frac < 0.72
                        and hard_of_vis >= 0.55
                        and opaque_frac >= 0.12
                        and grad_vis >= 0.16
                        and not _is_top_corner_academic_crest(box, sw, sh, s_idx)
                        and deck_media_slide_counts.get(_media_sig(media_part), 0) < master_repeat_slide_thresh
                    )
                ):
                    p_role = "content_photo"
                else:
                    p_role = "decor_or_icon"
                pic_rec: dict[str, Any] = {
                    "pic_idx": pic_i,
                    "dom_z": dom_idx,
                    "shape_name": shape_name,
                    "box_pt": list(box),
                    "aspect": round(w / max(1.0, h), 3),
                    "area_pt2": area,
                    "canvas_area_pt2": round(canvas_area, 1),
                    "pixel_size": [px_w, px_h],
                    "alpha_frac": alpha_frac,
                    "grad_vis": grad_vis,
                    "is_cutout_sticker": is_small_cutout_sticker,
                    "is_floating_hero": bool(is_large_hero_cutout or has_clr_change_key),
                    "has_clr_change_key": has_clr_change_key,
                    **({"fg_box_pt": fg_box_pt} if fg_box_pt is not None else {}),
                    **({"is_placeholder_frame": True} if (is_materialized_ph or is_unbacked_broken_frame) else {}),
                    "media_part": media_part,
                    "has_svg_blip": has_svg,
                    "is_tiled": is_tiled,
                    "role": p_role,
                    "_opaque_frac": opaque_frac,
                    "_hard_of_vis": hard_of_vis,
                    "_is_engine_owned": is_engine_owned_asset,
                    "_is_header_footer_strip": bool(is_top_header_strip or is_full_width_header_footer_strip),
                    "_is_thin_pill_foil": is_thin_pill_foil,
                    "_is_ultra_faint_glow": is_ultra_faint_glow,
                }
                pics.append(pic_rec)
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
                        cats_clean = [str(c).strip() for c in (c_sum.get("categories") or []) if str(c).strip()]
                        generic_ser_re = re.compile(r"^(?:series|系列|列|s)\s*\d*$", re.IGNORECASE)
                        has_named_series = any(
                            str(s.get("name") or "").strip()
                            and not generic_ser_re.fullmatch(str(s.get("name") or "").strip())
                            for s in (c_sum.get("series") or [])
                        )
                        has_real_chart_labels = (
                            len(cats_clean) >= 2
                            or has_named_series
                            or bool(str(c_sum.get("title") or "").strip())
                        )
                        is_cover_chart = (s_idx == 1 and total_slides >= 2) or (scene_by_slide.get(s_idx) == "cover")
                        if is_cover_chart:
                            c_sum["is_decorative"] = True
                        elif has_real_chart_labels:
                            c_sum["is_decorative"] = bool(box[2] < 75.0 or box[3] < 60.0)
                        else:
                            c_sum["is_decorative"] = bool(box[2] < 88.0 or box[3] < 72.0)
                        charts.append(c_sum)
                        chart_i += 1
                tbl_el = el.find(f".//{{{A_NS}}}tbl")
                if tbl_el is not None:
                    tables.append(_extract_table_summary(tbl_el, tbl_i, box))
                    tbl_i += 1

        # Promote tiny (<48x48pt) broken/red-X/placeholder icons sitting inside empty >=110x80pt framed boxes,
        # and append any un-materialized <p:sp> <p:ph type="pic|clipArt|obj"/> shapes after existing pic indices.
        if empty_framed_sp_boxes:
            non_tiny_occ_boxes: list[tuple[float, float, float, float]] = (
                [item[2] for item in raw_sp_candidates if str(item[3].get("text") or "").strip()]
                + [tuple(float(v) for v in ch["box_pt"]) for ch in charts]
                + [tuple(float(v) for v in tb["box_pt"]) for tb in tables]
                + [
                    tuple(float(v) for v in p["box_pt"])
                    for p in pics
                    if float(p["box_pt"][2]) >= 48.0 or float(p["box_pt"][3]) >= 48.0
                ]
            )
            promoted_tiny_ids: set[int] = set()
            for f_box in empty_framed_sp_boxes:
                fx, fy, fw, fh = f_box
                f_area = max(1.0, fw * fh)
                if any(_rect_inter_area_pt2(f_box, obx) / max(1.0, min(f_area, obx[2] * obx[3])) >= 0.25 for obx in non_tiny_occ_boxes):
                    continue
                inside_tiny = [
                    p
                    for p in pics
                    if int(p["pic_idx"]) not in promoted_tiny_ids
                    and float(p["box_pt"][2]) < 48.0
                    and float(p["box_pt"][3]) < 48.0
                    and not p.get("has_svg_blip")
                    and (fx + 2.0 <= float(p["box_pt"][0]) + float(p["box_pt"][2]) * 0.5 <= fx + fw - 2.0)
                    and (fy + 2.0 <= float(p["box_pt"][1]) + float(p["box_pt"][3]) * 0.5 <= fy + fh - 2.0)
                ]
                if len(inside_tiny) == 1:
                    tp = inside_tiny[0]
                    promoted_tiny_ids.add(int(tp["pic_idx"]))
                    ix0_f, iy0_f = max(0.0, fx), max(0.0, fy)
                    ix1_f, iy1_f = min(sw, fx + fw), min(sh, fy + fh)
                    tp["box_pt"] = list(f_box)
                    tp["fg_box_pt"] = list(f_box)
                    tp["aspect"] = round(fw / max(1.0, fh), 3)
                    tp["area_pt2"] = round(fw * fh, 1)
                    tp["canvas_area_pt2"] = round(max(0.0, ix1_f - ix0_f) * max(0.0, iy1_f - iy0_f), 1)
                    tp["role"] = "content_photo"
                    tp["is_cutout_sticker"] = False
                    tp["is_floating_hero"] = False
                    tp["is_placeholder_frame"] = True

        for ph_dom_z, ph_name, ph_box in unmaterialized_sp_pic_placeholders:
            pw_ph, ph_ph = ph_box[2], ph_box[3]
            ix0_ph, iy0_ph = max(0.0, ph_box[0]), max(0.0, ph_box[1])
            ix1_ph, iy1_ph = min(sw, ph_box[0] + pw_ph), min(sh, ph_box[1] + ph_ph)
            pics.append({
                "pic_idx": pic_i,
                "dom_z": ph_dom_z,
                "shape_name": ph_name,
                "box_pt": list(ph_box),
                "aspect": round(pw_ph / max(1.0, ph_ph), 3),
                "area_pt2": round(pw_ph * ph_ph, 1),
                "canvas_area_pt2": round(max(0.0, ix1_ph - ix0_ph) * max(0.0, iy1_ph - iy0_ph), 1),
                "pixel_size": [0, 0],
                "alpha_frac": 0.0,
                "grad_vis": 0.0,
                "is_cutout_sticker": False,
                "is_floating_hero": False,
                "has_clr_change_key": False,
                "is_placeholder_frame": True,
                "is_sp_placeholder": True,
                "media_part": "",
                "has_svg_blip": False,
                "is_tiled": False,
                "role": "content_photo",
                "_opaque_frac": 1.0,
                "_hard_of_vis": 1.0,
                "_is_engine_owned": False,
                "_is_header_footer_strip": False,
                "_is_thin_pill_foil": False,
                "_is_ultra_faint_glow": False,
            })
            pic_i += 1

        raw_sp_candidates = sort_slot_records_visually(
            raw_sp_candidates,
            box_getter=lambda item: item[2],
            dom_idx_getter=lambda item: item[0],
        )
        sc_target = scene_by_slide.get(s_idx, "")
        slide_stripped_upper = {
            re.sub(r"\s+", "", item[3]["text"]).upper()
            for item in raw_sp_candidates
            if item[3].get("text")
        }
        slide_joined_text = " ".join(
            str(item[3]["text"]) for item in raw_sp_candidates if item[3].get("text")
        )
        slide_is_toc = (
            sc_target == "toc"
            or bool(slide_stripped_upper & _TOC_SLIDE_TRIGGER_TOKENS)
            or ("目" in slide_stripped_upper and "录" in slide_stripped_upper)
        )
        slide_is_closing = (
            sc_target == "closing"
            or (
                not sc_target
                and not slide_is_toc
                and (
                    (s_idx == total_slides and total_slides >= 3)
                    or (s_idx == total_slides and bool(_CLOSING_PHRASE_RE.search(slide_joined_text)))
                )
            )
        )

        for slot_i, (_dom_idx, shape_name, box, info) in enumerate(raw_sp_candidates):
            text = info["text"]
            is_curve_banner = bool(info.get("is_outlined_curve_banner"))
            is_vertical = bool(info.get("is_vertical") or (box[2] <= 36.0 and box[3] >= 90.0))
            if is_curve_banner:
                orig_u = float(info.get("est_banner_u") or 10.0)
                b_lo = round(max(2.0, orig_u * 0.65), 1)
                b_hi = round(max(4.0, orig_u), 1)
                role_hint, _sc_unused = _infer_role_hint(
                    "副标题文案",
                    box,
                    s_idx,
                    total_slides,
                    info["max_pt"],
                    orig_u,
                    sh,
                    target_scene=sc_target,
                    slide_is_toc=slide_is_toc,
                    slide_is_closing=slide_is_closing,
                    is_vertical=is_vertical,
                )
                single_char = False
            else:
                orig_u = cjk_units(text)
                b_lo = round(max(1.0, orig_u * 0.72), 1)
                b_hi = round(max(1.5, orig_u * 1.06), 1)
                role_hint, single_char = _infer_role_hint(
                    text,
                    box,
                    s_idx,
                    total_slides,
                    info["max_pt"],
                    orig_u,
                    sh,
                    target_scene=sc_target,
                    slide_is_toc=slide_is_toc,
                    slide_is_closing=slide_is_closing,
                    is_vertical=is_vertical,
                )
                if single_char:
                    b_lo = 1.0
                    b_hi = round(max(1.2, orig_u), 1)
            slot_id = f"s{s_idx:02d}_t{slot_i:02d}"
            slot_rec: dict[str, Any] = {
                "slot_id": slot_id,
                "shape_idx": slot_i,
                "dom_z": _dom_idx,
                "shape_name": shape_name,
                "box_pt": list(box),
                "role_hint": role_hint,
                "single_char": single_char,
                "is_vertical": is_vertical,
                "orig_u": orig_u,
                "budget_u": [b_lo, b_hi],
                "max_pt": info["max_pt"],
                "bold": info["bold"],
                "fonts": info["fonts"],
                "colors": info["colors"],
                "para_count": len(info["paragraphs"]),
                "text": text,
            }
            if is_curve_banner:
                slot_rec["is_outlined_curve_banner"] = True
            if info.get("is_stray_geom_punct"):
                slot_rec["is_stray_geom_punct"] = True
            if len(info["paragraphs"]) > 1:
                slot_rec["paragraphs"] = info["paragraphs"]
            slots.append(slot_rec)

        clusters = detect_char_clusters(
            slots,
            slide_idx=s_idx,
            total_slides=total_slides,
            target_scene="toc" if slide_is_toc else ("closing" if slide_is_closing else sc_target),
            slide_size_pt=(sw, sh),
        )
        slot_by_id = {sl_r["slot_id"]: sl_r for sl_r in slots}
        for cl in clusters:
            cid = cl["cluster_id"]
            ckind = cl["cluster_kind"]
            lead_sid = cl["lead_slot_id"]
            ubox = tuple(float(v) for v in cl["union_box_pt"])
            comb_txt = str(cl["combined_text"] or "")
            if ckind == "fixed_structural":
                cl_role = "toc_fixed" if comb_txt in _TOC_FIXED_TOKENS else "card_title"
            else:
                cl_role, _ = _infer_role_hint(
                    comb_txt,
                    ubox,
                    s_idx,
                    total_slides,
                    float(cl["max_pt"]),
                    cjk_units(comb_txt),
                    sh,
                    target_scene=sc_target,
                    slide_is_toc=slide_is_toc,
                    slide_is_closing=slide_is_closing,
                )
            cl["role_hint"] = cl_role
            all_cl_sids = list(dict.fromkeys(list(cl["member_slot_ids"]) + list(cl.get("follower_slot_ids") or [])))
            for mid in all_cl_sids:
                m_slot = slot_by_id.get(mid)
                if m_slot is None:
                    continue
                m_slot["cluster_id"] = cid
                m_slot["cluster_kind"] = ckind
                m_slot["is_cluster_lead"] = (mid == lead_sid)
                m_slot["is_cluster_follower"] = (mid != lead_sid)
                if ckind == "fixed_structural" and comb_txt in _TOC_FIXED_TOKENS:
                    m_slot["role_hint"] = "toc_fixed"
                    m_slot["single_char"] = False
                elif ckind == "merged_title":
                    m_slot["role_hint"] = cl_role

        slide_nk_counts: dict[str, int] = {}
        for _sl_cnt in slots:
            _nk_c = norm_key(_sl_cnt.get("text") or "")
            if _nk_c:
                slide_nk_counts[_nk_c] = slide_nk_counts.get(_nk_c, 0) + 1

        for slot_rec in slots:
            text = slot_rec["text"]
            role_hint = slot_rec["role_hint"]
            orig_u = slot_rec["orig_u"]
            b_lo, b_hi = slot_rec["budget_u"]
            slot_id = slot_rec["slot_id"]

            if role_hint != "toc_fixed" and norm_key(text) not in _NEVER_DONOR_BRAND_NORMS:
                for rx in (CORNER_BRAND_RE, INSTITUTION_RE, PERSON_ROLE_RE, MASTER_WATERMARK_RE, explicit_brand_re):
                    for m in rx.finditer(text):
                        hit = m.group(0).strip()
                        if hit and norm_key(hit) not in _NEVER_DONOR_BRAND_NORMS:
                            detected_donor_brands.add(hit)

            nk = norm_key(text)
            if _is_sync_eligible_slot(
                slot_rec,
                slide_idx=s_idx,
                total_slides=total_slides,
                slide_h=sh,
                target_scene=sc_target,
                slide_is_toc=slide_is_toc,
                slide_is_closing=slide_is_closing,
                slide_nk_count=slide_nk_counts.get(nk, 0),
            ):
                label_occurrences.setdefault(nk, []).append(
                    {"slide": s_idx, "slot_id": slot_id, "text": text, "orig_u": orig_u, "budget_u": [b_lo, b_hi]}
                )

        # Post-pass 0: Promote aligned >=3 small opaque portrait/headshot rows (e.g. blurred donor professor/academician avatars)
        portrait_cands: list[dict[str, Any]] = []
        for p in pics:
            pw_p, ph_p = float(p["box_pt"][2]), float(p["box_pt"][3])
            asp_p = float(p["aspect"])
            mp_p = str(p.get("media_part") or "")
            sig_p = _media_sig(mp_p)
            is_deck_master_repeat = bool(sig_p and deck_media_slide_counts.get(sig_p, 0) >= master_repeat_slide_thresh)
            if (
                p["role"] in ("backdrop_photo", "donor_backdrop_overlay")
                or p["_is_engine_owned"]
                or p["_is_header_footer_strip"]
                or p["is_tiled"]
                or p["has_svg_blip"]
                or p["_is_thin_pill_foil"]
                or is_deck_master_repeat
                or float(p["alpha_frac"]) >= 0.28
                or min(pw_p, ph_p) < 32.0
                or max(pw_p, ph_p) > 165.0
                or not (0.55 <= asp_p <= 1.65)
                or float(p["grad_vis"]) < 0.9
            ):
                continue
            portrait_cands.append(p)

        n_pc = len(portrait_cands)
        pc_vis = [False] * n_pc
        for i_pc in range(n_pc):
            if pc_vis[i_pc]:
                continue
            comp_port = [portrait_cands[i_pc]]
            pc_vis[i_pc] = True
            q_port = [i_pc]
            while q_port:
                cur_pc = q_port.pop()
                bx_pa = portrait_cands[cur_pc]["box_pt"]
                xa_p, ya_p, wa_p, ha_p = float(bx_pa[0]), float(bx_pa[1]), float(bx_pa[2]), float(bx_pa[3])
                cxa_p, cya_p = xa_p + wa_p * 0.5, ya_p + ha_p * 0.5
                for j_pc in range(n_pc):
                    if pc_vis[j_pc]:
                        continue
                    bx_pb = portrait_cands[j_pc]["box_pt"]
                    xb_p, yb_p, wb_p, hb_p = float(bx_pb[0]), float(bx_pb[1]), float(bx_pb[2]), float(bx_pb[3])
                    cxb_p, cyb_p = xb_p + wb_p * 0.5, yb_p + hb_p * 0.5
                    if abs(wa_p - wb_p) / max(1.0, max(wa_p, wb_p)) > 0.22 or abs(ha_p - hb_p) / max(1.0, max(ha_p, hb_p)) > 0.22:
                        continue
                    if math.hypot(cxa_p - cxb_p, cya_p - cyb_p) < 0.45 * min(min(wa_p, ha_p), min(wb_p, hb_p)):
                        continue
                    if (
                        abs(ya_p - yb_p) <= 24.0
                        or abs(cya_p - cyb_p) <= 24.0
                        or abs(xa_p - xb_p) <= 24.0
                        or abs(cxa_p - cxb_p) <= 24.0
                    ):
                        pc_vis[j_pc] = True
                        comp_port.append(portrait_cands[j_pc])
                        q_port.append(j_pc)
            if len(comp_port) >= 3:
                for m_port in comp_port:
                    m_port["role"] = "content_photo"
                    m_port["sub_role"] = "donor_portrait_or_badge"

        # Post-pass 1: Promote aligned parallel sibling card/module photo groups (e.g. 3-card mosaic + photo row)
        card_cands: list[dict[str, Any]] = []
        for p in pics:
            pw_c, ph_c = float(p["box_pt"][2]), float(p["box_pt"][3])
            mp_c = str(p["media_part"] or "")
            if (
                p["role"] in ("backdrop_photo", "donor_backdrop_overlay")
                or p["_is_engine_owned"]
                or p["_is_header_footer_strip"]
                or p["is_tiled"]
                or p["has_svg_blip"]
                or p["_is_thin_pill_foil"]
                or min(pw_c, ph_c) < 34.0
                or float(p["canvas_area_pt2"]) < 2200.0
            ):
                continue
            if float(p["alpha_frac"]) >= 0.80 and slide_media_counts.get(mp_c, 0) >= 3 and p["role"] != "content_photo":
                continue
            if float(p["alpha_frac"]) >= 0.65 and p["role"] != "content_photo":
                continue
            card_cands.append(p)

        n_cc = len(card_cands)
        cc_vis = [False] * n_cc
        pg_counter = 0
        for i_cc in range(n_cc):
            if cc_vis[i_cc]:
                continue
            comp_p = [card_cands[i_cc]]
            cc_vis[i_cc] = True
            queue_cc = [i_cc]
            while queue_cc:
                cur_cc = queue_cc.pop()
                bx_a = card_cands[cur_cc]["box_pt"]
                xa, ya, wa, ha = float(bx_a[0]), float(bx_a[1]), float(bx_a[2]), float(bx_a[3])
                cxa, cya = xa + wa * 0.5, ya + ha * 0.5
                for j_cc in range(n_cc):
                    if cc_vis[j_cc]:
                        continue
                    bx_b = card_cands[j_cc]["box_pt"]
                    xb, yb, wb, hb = float(bx_b[0]), float(bx_b[1]), float(bx_b[2]), float(bx_b[3])
                    cxb, cyb = xb + wb * 0.5, yb + hb * 0.5
                    if abs(wa - wb) / max(1.0, max(wa, wb)) > 0.22 or abs(ha - hb) / max(1.0, max(ha, hb)) > 0.22:
                        continue
                    if math.hypot(cxa - cxb, cya - cyb) < 0.45 * min(min(wa, ha), min(wb, hb)):
                        continue
                    if abs(ya - yb) <= 24.0 or abs(cya - cyb) <= 24.0 or abs(xa - xb) <= 24.0 or abs(cxa - cxb) <= 24.0:
                        cc_vis[j_cc] = True
                        comp_p.append(card_cands[j_cc])
                        queue_cc.append(j_cc)
            if len(comp_p) >= 2:
                has_content_member = any(m["role"] == "content_photo" for m in comp_p)
                distinct_mps = {str(m["media_part"]) for m in comp_p if m.get("media_part")}
                is_distinct_opaque_cards = (
                    len(distinct_mps) >= 2
                    and (
                        all(float(m["alpha_frac"]) < 0.35 and float(m["canvas_area_pt2"]) >= 4500.0 for m in comp_p)
                        or all(
                            float(m["alpha_frac"]) < 0.72
                            and float(m["_hard_of_vis"]) >= 0.55
                            and float(m["_opaque_frac"]) >= 0.12
                            and float(m["grad_vis"]) >= 0.15
                            and float(m["canvas_area_pt2"]) >= 3200.0
                            for m in comp_p
                        )
                    )
                )
                if has_content_member or is_distinct_opaque_cards:
                    gid_p = f"s{s_idx:02d}_pg{pg_counter:02d}"
                    pg_counter += 1
                    for m in comp_p:
                        m["role"] = "content_photo"
                        m["sibling_group_id"] = gid_p

        # Post-pass 2: Promote compact partner/brand logos clustered near cutout stickers or unique .bin/.emf/.wmf emblems
        def _is_anchor_sticker(p_item: dict[str, Any]) -> bool:
            if p_item["role"] != "content_photo":
                return False
            bx_s = p_item["box_pt"]
            ws, hs = float(bx_s[2]), float(bx_s[3])
            return bool(
                p_item.get("is_cutout_sticker")
                or p_item.get("sub_role") == "brand_or_badge"
                or (float(p_item["alpha_frac"]) >= 0.15 and 20.0 <= min(ws, hs) <= 135.0 and max(ws, hs) <= 155.0)
            )

        changed_badge = True
        while changed_badge:
            changed_badge = False
            anchors = [p for p in pics if _is_anchor_sticker(p)]
            for p in pics:
                if p["role"] in ("content_photo", "backdrop_photo", "donor_backdrop_overlay"):
                    continue
                if p["has_svg_blip"] or p["is_tiled"] or p["_is_engine_owned"] or p["_is_thin_pill_foil"] or p["_is_ultra_faint_glow"]:
                    continue
                bx_l = tuple(float(v) for v in p["box_pt"])
                xl, yl, wl, hl = bx_l
                asp_l = max(wl, hl) / max(1.0, min(wl, hl))
                mp_l = str(p.get("media_part") or "")
                if not (22.0 <= min(wl, hl) <= 125.0 and max(wl, hl) <= 145.0 and asp_l <= 2.5):
                    continue
                if not mp_l or slide_media_counts.get(mp_l, 0) > 2:
                    continue
                if _is_top_corner_academic_crest(bx_l, sw, sh, s_idx):
                    continue
                cxl, cyl = xl + wl * 0.5, yl + hl * 0.5
                matched_anchor = None
                for anc in anchors:
                    abx = anc["box_pt"]
                    acx = float(abx[0]) + float(abx[2]) * 0.5
                    acy = float(abx[1]) + float(abx[3]) * 0.5
                    if (
                        math.hypot(cxl - acx, cyl - acy) <= 160.0
                        or (abs(cyl - acy) <= 28.0 and abs(cxl - acx) <= 260.0)
                        or (abs(cxl - acx) <= 28.0 and abs(cyl - acy) <= 220.0)
                    ):
                        matched_anchor = anc
                        break
                is_unique_vector_emblem = (
                    mp_l.lower().endswith((".bin", ".emf", ".wmf"))
                    and slide_media_counts.get(mp_l, 0) == 1
                    and yl >= 72.0
                    and (float(p["_hard_of_vis"]) >= 0.20 or float(p["_opaque_frac"]) >= 0.015 or float(p["grad_vis"]) >= 0.55)
                )
                if matched_anchor is not None or is_unique_vector_emblem:
                    p["role"] = "content_photo"
                    p["sub_role"] = "brand_or_badge"
                    for anc_near in anchors:
                        if not anc_near.get("is_cutout_sticker"):
                            continue
                        nbx = anc_near["box_pt"]
                        ncx = float(nbx[0]) + float(nbx[2]) * 0.5
                        ncy = float(nbx[1]) + float(nbx[3]) * 0.5
                        if (
                            math.hypot(cxl - ncx, cyl - ncy) <= 165.0
                            or (abs(cyl - ncy) <= 28.0 and abs(cxl - ncx) <= 260.0)
                            or (abs(cxl - ncx) <= 28.0 and abs(cyl - ncy) <= 220.0)
                        ):
                            anc_near.setdefault("sub_role", "brand_or_badge")
                    changed_badge = True

        # Post-pass 3: Annotate Z-order text occlusion (occludes_slots) & link coextensive/paired backing frame pics
        for p in pics:
            if p["role"] != "content_photo" or p["has_svg_blip"]:
                continue
            px, py, pw, ph = (float(v) for v in p["box_pt"])
            pz = int(p["dom_z"])
            occluded: list[str] = []
            for sl in slots:
                if pz <= int(sl.get("dom_z", -1)):
                    continue
                sx, sy, sw_s, sh_s = (float(v) for v in sl["box_pt"])
                if sx >= sw - 2.0 or sy >= sh - 2.0 or (sx + sw_s) <= 2.0 or (sy + sh_s) <= 2.0:
                    continue
                sl_area = sw_s * sh_s
                if sl_area <= 1.0:
                    continue
                if float(sl.get("orig_u") or 0.0) <= 0.4 and sl_area >= 0.25 * slide_area:
                    continue
                ix = max(0.0, min(px + pw, sx + sw_s) - max(px, sx))
                iy = max(0.0, min(py + ph, sy + sh_s) - max(py, sy))
                if (ix * iy) / sl_area >= 0.25:
                    occluded.append(str(sl["slot_id"]))
            if occluded:
                p["occludes_slots"] = occluded

        linked_backing_ids: set[int] = set()
        backing_by_pic: dict[int, list[int]] = {}
        for p in pics:
            if p["role"] != "content_photo":
                continue
            px, py, pw, ph = (float(v) for v in p["box_pt"])
            p_idx_cur = int(p["pic_idx"])
            for q in pics:
                q_idx_cur = int(q["pic_idx"])
                if q_idx_cur == p_idx_cur or q["role"] in ("backdrop_photo", "donor_backdrop_overlay", "content_photo"):
                    continue
                qx, qy, qw, qh = (float(v) for v in q["box_pt"])
                if abs(qx - px) <= 24.0 and abs(qy - py) <= 24.0 and abs(qw - pw) <= 28.0 and abs(qh - ph) <= 28.0:
                    backing_by_pic.setdefault(p_idx_cur, []).append(q_idx_cur)
                    linked_backing_ids.add(q_idx_cur)

        # Pair aligned blank placeholder SVG/solid frame boxes (e.g. 3 blank bordered frames aligned with 3 column badges)
        blank_frame_pics = [
            q for q in pics
            if int(q["pic_idx"]) not in linked_backing_ids
            and q["role"] == "decor_or_icon"
            and float(q["grad_vis"]) <= 0.15
            and float(q["alpha_frac"]) <= 0.05
            and 2500.0 <= float(q["canvas_area_pt2"]) < 0.35 * slide_area
        ]
        content_pics_on_slide = [p for p in pics if p["role"] == "content_photo"]
        if len(blank_frame_pics) >= 2 and len(content_pics_on_slide) >= len(blank_frame_pics):
            tentative_pairs: list[tuple[int, int]] = []
            used_content_p: set[int] = set()
            for q in blank_frame_pics:
                qx, qy, qw, qh = (float(v) for v in q["box_pt"])
                qcx, qcy = qx + qw * 0.5, qy + qh * 0.5
                best_p: Optional[int] = None
                best_dist = 1e9
                for p in content_pics_on_slide:
                    p_id_c = int(p["pic_idx"])
                    if p_id_c in used_content_p:
                        continue
                    px, py, pw, ph = (float(v) for v in p["box_pt"])
                    pcx, pcy = px + pw * 0.5, py + ph * 0.5
                    col_ok = abs(qcx - pcx) <= 24.0 or abs(qx - px) <= 24.0
                    row_ok = abs(qcy - pcy) <= 24.0 or abs(qy - py) <= 24.0
                    if col_ok or row_ok:
                        d_align = min(abs(qcx - pcx), abs(qx - px)) if col_ok else min(abs(qcy - pcy), abs(qy - py))
                        if d_align < best_dist:
                            best_dist = d_align
                            best_p = p_id_c
                if best_p is not None:
                    used_content_p.add(best_p)
                    tentative_pairs.append((best_p, int(q["pic_idx"])))
            if len(tentative_pairs) >= 2:
                for p_id_m, q_id_m in tentative_pairs:
                    backing_by_pic.setdefault(p_id_m, []).append(q_id_m)
                    linked_backing_ids.add(q_id_m)

        for p in pics:
            b_list = backing_by_pic.get(int(p["pic_idx"]))
            if b_list:
                p["backing_pic_indices"] = sorted(set(b_list))
            for tmp_k in (
                "_opaque_frac",
                "_hard_of_vis",
                "_is_engine_owned",
                "_is_header_footer_strip",
                "_is_thin_pill_foil",
                "_is_ultra_faint_glow",
            ):
                p.pop(tmp_k, None)

        # Detect overlay/adjacent text slots over native tables (preserving >=3 vertically aligned side-column card slots)
        overlay_hints, _tbl_ghost_ids = _classify_table_overlay_slots(tables, slots)

        # Filter high-saturation solid placeholder rectangles: exclude shapes hosting kept text slots, charts, tables, or content photos
        dead_solid_placeholders: list[dict[str, Any]] = []
        if raw_solid_rect_candidates:
            hosted_text_boxes: list[tuple[float, float, float, float]] = []
            for sl_chk in slots:
                if sl_chk.get("is_stray_geom_punct") or sl_chk.get("is_outlined_curve_banner"):
                    continue
                t_chk = str(sl_chk.get("text") or "").strip()
                if not t_chk or _AVATAR_PLACEHOLDER_ALWAYS_RE.search(t_chk):
                    continue
                bx_chk = tuple(float(v) for v in sl_chk["box_pt"])
                if bx_chk[0] >= sw - 2.0 or bx_chk[1] >= sh - 2.0 or (bx_chk[0] + bx_chk[2]) <= 2.0 or (bx_chk[1] + bx_chk[3]) <= 2.0:
                    continue
                if str(sl_chk["slot_id"]) in _tbl_ghost_ids:
                    continue
                hosted_text_boxes.append(bx_chk)

            hosted_visual_boxes: list[tuple[float, float, float, float]] = (
                [tuple(float(v) for v in ch["box_pt"]) for ch in charts if not ch.get("is_decorative")]
                + [tuple(float(v) for v in tb["box_pt"]) for tb in tables]
                + [tuple(float(v) for v in pc["box_pt"]) for pc in pics if pc.get("role") == "content_photo"]
            )
            for cand_rect in raw_solid_rect_candidates:
                rx, ry, rw, rh = (float(v) for v in cand_rect["box_pt"])
                r_area = max(1.0, rw * rh)
                hosts_text = False
                for sx_c, sy_c, sw_c, sh_c in hosted_text_boxes:
                    s_area_c = max(1.0, sw_c * sh_c)
                    ix_c = max(0.0, min(rx + rw, sx_c + sw_c) - max(rx, sx_c))
                    iy_c = max(0.0, min(ry + rh, sy_c + sh_c) - max(ry, sy_c))
                    inter_c = ix_c * iy_c
                    if (inter_c / s_area_c) >= 0.30 or (inter_c / r_area) >= 0.12:
                        hosts_text = True
                        break
                if hosts_text:
                    continue
                hosts_visual = False
                for vx_c, vy_c, vw_c, vh_c in hosted_visual_boxes:
                    v_area_c = max(1.0, vw_c * vh_c)
                    ix_v = max(0.0, min(rx + rw, vx_c + vw_c) - max(rx, vx_c))
                    iy_v = max(0.0, min(ry + rh, vy_c + vh_c) - max(ry, vy_c))
                    inter_v = ix_v * iy_v
                    if (inter_v / v_area_c) >= 0.35 or (inter_v / r_area) >= 0.25:
                        hosts_visual = True
                        break
                if hosts_visual:
                    continue
                dead_solid_placeholders.append(cand_rect)

        slides_out.append({
            "slide": s_idx,
            "part": sp_part,
            "slots": slots,
            "char_clusters": clusters,
            "charts": charts,
            "tables": tables,
            "table_overlay_hints": overlay_hints,
            "replaceable_pics": pics,
            "dead_solid_placeholders": dead_solid_placeholders,
        })

    # Cluster repeating labels across >=2 distinct inner slides into sync_groups (at most 1 per slide)
    sync_groups: list[dict[str, Any]] = []
    slot_to_group: dict[str, str] = {}
    g_counter = 1
    for nk, occs in sorted(label_occurrences.items(), key=lambda kv: (-len(kv[1]), kv[0])):
        per_slide_counts: dict[int, int] = {}
        for o in occs:
            s_o = int(o["slide"])
            per_slide_counts[s_o] = per_slide_counts.get(s_o, 0) + 1
        unique_occs = [o for o in occs if per_slide_counts.get(int(o["slide"]), 0) == 1]
        distinct_slides = {int(o["slide"]) for o in unique_occs}
        if len(distinct_slides) < 2:
            continue
        gid = f"sync_{g_counter:02d}"
        g_counter += 1
        sync_groups.append({
            "group_id": gid,
            "sample_text": unique_occs[0]["text"],
            "orig_u": unique_occs[0]["orig_u"],
            "budget_u": unique_occs[0]["budget_u"],
            "count": len(unique_occs),
            "slide_span": sorted(distinct_slides),
            "occurrences": [{"slide": o["slide"], "slot_id": o["slot_id"]} for o in unique_occs],
        })
        for o in unique_occs:
            slot_to_group[o["slot_id"]] = gid

    for sl in slides_out:
        for slot in sl["slots"]:
            if slot["slot_id"] in slot_to_group:
                slot["sync_group"] = slot_to_group[slot["slot_id"]]

    contract: dict[str, Any] = {
        "source_pptx": str(src),
        "slide_size_pt": [sw, sh],
        "slide_count": total_slides,
        "unique_deck_count": compute_unique_deck_count(slide_scenes),
        "detected_donor_brands": sorted(detected_donor_brands),
        "sync_groups": sync_groups,
        "slides": slides_out,
    }
    if slide_scenes is not None:
        contract["slide_scenes"] = slide_scenes
        build_spec_template(contract)
    if out_json is not None:
        out_p = Path(out_json)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")
    return contract


def build_spec_template(
    contract: dict[str, Any],
    *,
    contract_path: str | Path | None = None,
) -> dict[str, Any]:
    """Generate a compact ~180-line 1-pass ready-to-fill `spec_template.json` from `contract.json`.

    Pre-wires `font_profile`, `contract`, `extra_forbidden`, `sync_groups`, all `slot_id`s in visual
    reading order with physical `[N行<=M字]` budgets, default `hide_slots` for off-canvas/table-interior
    ghost boxes, default `hide_pics` for all donor `content_photo`/cutout stickers, and chart/table stubs.
    """
    sw_pt, sh_pt = (contract.get("slide_size_pt") or [960.0, 540.0])[:2]
    mode = str(contract.get("mode") or "flagship_3d")
    default_chart_type = "column_3d" if mode == "scientific" else "cylinder_3d"
    contract["unique_deck_count"] = compute_unique_deck_count(
        contract.get("slide_scenes"),
        custom_user_template=bool(contract.get("custom_user_template")),
    )

    slot_lookup: dict[tuple[int, str], dict[str, Any]] = {}
    slides_list = contract.get("slides") or []
    total_slides = len(slides_list)
    for sl in slides_list:
        s_no = int(sl["slide"])
        for slot in sl.get("slots") or []:
            slot_lookup[(s_no, slot["slot_id"])] = slot

    scene_lookup = {
        int(item["slide"]): item
        for item in (contract.get("slide_scenes") or [])
        if isinstance(item, dict) and "slide" in item
    }

    def _role_tag_with_pt(eff_role: str, max_pt: float) -> str:
        pt_int = int(round(max_pt))
        if eff_role == "closing_title":
            return f"封底致谢主标语 {pt_int}pt-勿填长正文"
        role_zh = ROLE_LABELS_ZH.get(eff_role, "正文内容")
        return f"{role_zh} {pt_int}pt"

    def _resolve_effective_role(
        slot: dict[str, Any],
        *,
        target_scene: str,
        is_toc_slide: bool,
        is_closing_slide: bool,
        is_cover_slide: bool,
    ) -> str:
        raw_role = str(slot.get("role_hint") or "card_body")
        txt = str(slot.get("text") or "")
        stripped = re.sub(r"\s+", "", txt)
        compact_spaced = re.sub(r"\s+", " ", txt).strip()
        max_pt = float(slot.get("max_pt") or 14.0)

        if (is_toc_slide or target_scene == "toc") and stripped.upper() in _TOC_FIXED_TOKENS:
            return "toc_fixed"
        if stripped in ("目录", "汇报目录"):
            return "toc_fixed"
        if raw_role in ("toc_fixed", "section_num"):
            return raw_role
        if _DIGIT_SECTION_NUM_RE.fullmatch(stripped) or _MULTI_CHAR_SECTION_NUM_RE.fullmatch(compact_spaced):
            return "section_num"

        if is_closing_slide or target_scene == "closing":
            if raw_role in ("cover_title", "slide_title", "closing_title") or max_pt >= 24.0:
                return "closing_title"
            if raw_role != "footer":
                return "closing_subtitle"
        if is_cover_slide or target_scene == "cover":
            if raw_role in ("closing_title", "slide_title", "cover_title") or max_pt >= 25.0:
                return "cover_title"
            if raw_role in ("closing_subtitle", "slide_kicker", "cover_subtitle") and max_pt >= 14.0:
                return "cover_subtitle"
            if raw_role not in ("cover_title", "cover_subtitle", "cover_meta"):
                return "cover_meta"
        if (is_toc_slide or target_scene == "toc") and raw_role == "card_title":
            return "toc_item"
        return raw_role

    def _display_single_line_cap(
        eff_role: str,
        flow_len_pt: float,
        max_pt: float,
        b_hi: float,
        *,
        is_vertical: bool = False,
    ) -> int:
        pitch = 1.10 if is_vertical else 1.06
        phys_1line = max(1, int((flow_len_pt - 6.0) / (max_pt * pitch)))
        raw_b = max(1, int(round(b_hi + 0.3)))
        if is_vertical and phys_1line >= 4 and eff_role in ("toc_item", "card_title", "slide_title"):
            raw_b = max(raw_b, min(phys_1line, 6))
        if eff_role == "closing_title":
            base = max(raw_b, min(phys_1line, 8)) if phys_1line >= 6 else min(raw_b, phys_1line)
            return max(1, min(base, phys_1line, 10))
        if eff_role == "cover_title":
            base = max(raw_b, min(phys_1line, 8)) if phys_1line >= 6 else min(raw_b, phys_1line)
            return max(1, min(base, phys_1line, 12))
        if eff_role == "slide_title":
            base = max(raw_b, min(phys_1line, 10)) if phys_1line >= 8 else min(raw_b, phys_1line)
            return max(1, min(base, phys_1line, 18))
        if eff_role == "kpi_value":
            return max(1, min(max(1, int(round(b_hi + 0.5))), phys_1line, 8))
        return max(1, min(raw_b, phys_1line, 12))

    def _slot_template_value(slot: dict[str, Any], eff_role: str) -> str | list[str]:
        orig_txt = re.sub(r"\s+", " ", str(slot.get("text") or "")).strip()
        if eff_role == "toc_fixed":
            return orig_txt
        if eff_role == "section_num" and _CLEAN_LITERAL_SECTION_NUM_RE.fullmatch(orig_txt):
            return orig_txt

        bx = slot.get("box_pt") or [0.0, 0.0, 120.0, 28.0]
        w_pt, h_pt = max(12.0, float(bx[2])), max(10.0, float(bx[3]))
        is_vert = bool(slot.get("is_vertical") or (float(bx[2]) <= 36.0 and float(bx[3]) >= 90.0))
        flow_len_pt = h_pt if is_vert else w_pt
        cross_span_pt = w_pt if is_vert else h_pt
        pitch = 1.10 if is_vert else 1.06
        max_pt = max(9.0, float(slot.get("max_pt") or 14.0))
        b_hi = float((slot.get("budget_u") or [1.0, 8.0])[1])
        role_pt_tag = _role_tag_with_pt(eff_role, max_pt)

        if slot.get("is_outlined_curve_banner"):
            phys_banner = max(1, int((flow_len_pt - 6.0) / (max_pt * pitch)))
            cap_banner = max(4, min(int(round(b_hi)), phys_banner, 18))
            return f"[{role_pt_tag} | 1行<={cap_banner}字]"

        if slot.get("single_char") and eff_role == "single_char":
            p0 = orig_txt[:4]
            return f"[{role_pt_tag} | 单字<=1字] {p0}".strip()

        # Giant-font / hero display roles MUST ALWAYS be concise 1-line display copy, never multi-line body text
        is_display_single_line = (
            max_pt >= 25.0
            or eff_role in ("cover_title", "closing_title", "slide_title", "kpi_value")
        )
        if is_display_single_line:
            cap = _display_single_line_cap(eff_role, flow_len_pt, max_pt, b_hi, is_vertical=is_vert)
            return f"[{role_pt_tag} | 1行<={cap}字] {orig_txt[:28]}".strip()

        paras = [str(p).strip() for p in (slot.get("paragraphs") or []) if str(p).strip()]
        if len(paras) >= 2:
            out_lines: list[str] = []
            for li, p_txt in enumerate(paras, start=1):
                lu = max(1.5, cjk_units(p_txt))
                phys_1 = max(1, int((flow_len_pt - 6.0) / (max_pt * pitch)))
                if cross_span_pt <= max_pt * (len(paras) + 0.9) * 1.35:
                    l_cap = max(1, min(int(round(lu * 1.06 + 0.4)), phys_1))
                    out_lines.append(f"[{role_pt_tag} | 第{li}行<={l_cap}字] {p_txt[:26]}")
                else:
                    l_cap = max(2, int(round(lu * 1.06 + 0.5)))
                    out_lines.append(f"[{role_pt_tag} | 第{li}段<={l_cap}字] {p_txt[:28]}")
            return out_lines

        phys_1line = max(1, int((flow_len_pt - 6.0) / (max_pt * pitch)))
        is_one_line = (
            cross_span_pt <= max_pt * 2.25
            or eff_role in ("toc_item", "nav_tab", "footer")
            or (
                eff_role in ("card_title", "slide_kicker", "cover_subtitle", "closing_subtitle")
                and cjk_units(orig_txt) <= phys_1line * 1.1
            )
        )
        if is_one_line:
            raw_cap = int(round(b_hi + 0.3))
            if is_vert and phys_1line >= 4 and eff_role in ("toc_item", "card_title", "slide_kicker"):
                raw_cap = max(raw_cap, min(phys_1line, 6))
            cap = max(1, min(raw_cap, phys_1line))
            return f"[{role_pt_tag} | 1行<={cap}字] {orig_txt[:28]}".strip()
        est_lines = max(2, min(6, int(round(cross_span_pt / max(12.0, max_pt * 1.32)))))
        raw_multi = int(round(b_hi + 0.6))
        if is_vert and phys_1line * est_lines >= 6:
            raw_multi = max(raw_multi, min(phys_1line * est_lines, 8))
        cap_multi = max(4, min(raw_multi, phys_1line * est_lines))
        return f"[{role_pt_tag} | {est_lines}行<={cap_multi}字] {orig_txt[:32]}".strip()

    # Pre-classify per-slide scene flags and duplicate text counts so sync_groups honors post-attached slide_scenes
    slide_ctx_by_no: dict[int, dict[str, Any]] = {}
    for sl_pre in slides_list:
        s_no_pre = int(sl_pre["slide"])
        sc_meta_pre = scene_lookup.get(s_no_pre) or {}
        sc_name_pre = str(sc_meta_pre.get("target_scene") or sl_pre.get("target_scene") or "")
        sl_slots_pre = sl_pre.get("slots") or []
        sl_upper_pre = {
            re.sub(r"\s+", "", str(s_item.get("text") or "")).upper()
            for s_item in sl_slots_pre
            if s_item.get("text")
        }
        sl_joined_pre = " ".join(str(s_item.get("text") or "") for s_item in sl_slots_pre if s_item.get("text"))
        is_toc_pre = (
            sc_name_pre == "toc"
            or any(s_item.get("role_hint") == "toc_fixed" for s_item in sl_slots_pre)
            or bool(sl_upper_pre & _TOC_SLIDE_TRIGGER_TOKENS)
            or ("目" in sl_upper_pre and "录" in sl_upper_pre)
        )
        is_closing_pre = (
            sc_name_pre == "closing"
            or (
                not sc_name_pre
                and not is_toc_pre
                and (
                    any(s_item.get("role_hint") == "closing_title" for s_item in sl_slots_pre)
                    or (s_no_pre == total_slides and total_slides >= 3)
                    or (s_no_pre == total_slides and bool(_CLOSING_PHRASE_RE.search(sl_joined_pre)))
                )
            )
        )
        is_cover_pre = (
            sc_name_pre == "cover"
            or (not sc_name_pre and not is_toc_pre and not is_closing_pre and s_no_pre == 1)
        )
        nk_counts_pre: dict[str, int] = {}
        for s_item in sl_slots_pre:
            nk_i = norm_key(s_item.get("text") or "")
            if nk_i:
                nk_counts_pre[nk_i] = nk_counts_pre.get(nk_i, 0) + 1
        slide_ctx_by_no[s_no_pre] = {
            "sc_name": sc_name_pre,
            "is_toc": is_toc_pre,
            "is_closing": is_closing_pre,
            "is_cover": is_cover_pre,
            "nk_counts": nk_counts_pre,
        }

    sync_out: dict[str, str] = {}
    synced_slot_ids: set[str] = set()
    sanitized_sync_groups: list[dict[str, Any]] = []
    for grp in contract.get("sync_groups") or []:
        gid = grp["group_id"]
        occs = grp.get("occurrences") or []
        valid_occs: list[dict[str, Any]] = []
        per_sl_occ_cnt: dict[int, int] = {}
        for oc in occs:
            s_oc = int(oc["slide"])
            per_sl_occ_cnt[s_oc] = per_sl_occ_cnt.get(s_oc, 0) + 1
        for oc in occs:
            s_oc = int(oc["slide"])
            sid_oc = str(oc["slot_id"])
            if per_sl_occ_cnt.get(s_oc, 0) != 1:
                continue
            sl_meta = slot_lookup.get((s_oc, sid_oc))
            s_ctx = slide_ctx_by_no.get(s_oc)
            if sl_meta is not None and s_ctx is not None:
                nk_oc = norm_key(sl_meta.get("text") or "")
                if not _is_sync_eligible_slot(
                    sl_meta,
                    slide_idx=s_oc,
                    total_slides=max(1, total_slides),
                    slide_h=float(sh_pt),
                    target_scene=str(s_ctx["sc_name"]),
                    slide_is_toc=bool(s_ctx["is_toc"]),
                    slide_is_closing=bool(s_ctx["is_closing"]),
                    slide_nk_count=int(s_ctx["nk_counts"].get(nk_oc, 0)),
                ):
                    continue
            valid_occs.append(oc)

        distinct_valid_slides = {int(oc["slide"]) for oc in valid_occs}
        if len(distinct_valid_slides) < 2:
            continue

        updated_grp = dict(grp)
        updated_grp["count"] = len(valid_occs)
        updated_grp["slide_span"] = sorted(distinct_valid_slides)
        updated_grp["occurrences"] = [{"slide": int(oc["slide"]), "slot_id": str(oc["slot_id"])} for oc in valid_occs]
        sanitized_sync_groups.append(updated_grp)

        caps: list[int] = []
        sync_role = "nav_tab"
        sync_pt = 14.0
        for idx_oc, oc in enumerate(valid_occs):
            synced_slot_ids.add(str(oc["slot_id"]))
            sl_meta = slot_lookup.get((int(oc["slide"]), str(oc["slot_id"])))
            if sl_meta:
                bx = sl_meta.get("box_pt") or [0.0, 0.0, 120.0, 28.0]
                is_v_oc = bool(sl_meta.get("is_vertical") or (float(bx[2]) <= 36.0 and float(bx[3]) >= 90.0))
                flow_oc = float(bx[3]) if is_v_oc else float(bx[2])
                mp = max(9.0, float(sl_meta.get("max_pt") or 14.0))
                caps.append(max(1, int((flow_oc - 4.0) / (mp * 1.04))))
                if idx_oc == 0:
                    sync_role = str(sl_meta.get("role_hint") or "nav_tab")
                    sync_pt = mp
        b_hi_g = int(round(float((grp.get("budget_u") or [2.0, 8.0])[1])))
        eff_cap = min([b_hi_g] + caps) if caps else b_hi_g
        sample = str(grp.get("sample_text") or "").replace("\n", " ").strip()[:24]
        sync_out[gid] = f"[{_role_tag_with_pt(sync_role, sync_pt)} | 1行<={max(2, eff_cap)}字] {sample}".strip()

    if "sync_groups" in contract:
        contract["sync_groups"] = sanitized_sync_groups

    def _rewrite_template_role_tag(tpl_val: Any, new_role_tag: str) -> Any:
        if isinstance(tpl_val, str):
            if tpl_val.startswith("[") and " | " in tpl_val:
                old_tag, rest = tpl_val[1:].split(" | ", 1)
                merge_m = re.search(r"(-自动合并\d+字框)", old_tag)
                merge_suf = merge_m.group(1) if (merge_m and merge_m.group(1) not in new_role_tag) else ""
                return f"[{new_role_tag}{merge_suf} | {rest}"
            return tpl_val
        if isinstance(tpl_val, list):
            return [_rewrite_template_role_tag(item, new_role_tag) for item in tpl_val]
        return tpl_val

    vp_lookup = {
        (int(vp["slide"]), int(vp["pic_idx"])): vp
        for vp in (contract.get("visual_prompts") or [])
        if isinstance(vp, dict) and "slide" in vp and "pic_idx" in vp
    }
    default_fit = "contain" if mode == "scientific" else "cover"
    required_visuals: list[dict[str, Any]] = []

    toc_slide_nos = sorted(s_k for s_k, ctx_k in slide_ctx_by_no.items() if ctx_k["is_toc"])
    divider_slide_nos = sorted(s_k for s_k, ctx_k in slide_ctx_by_no.items() if ctx_k["sc_name"] == "section_divider")
    num_dividers = len(divider_slide_nos)
    num_content_slides = sum(
        1
        for ctx_k in slide_ctx_by_no.values()
        if not ctx_k["is_cover"]
        and not ctx_k["is_toc"]
        and not ctx_k["is_closing"]
        and ctx_k["sc_name"] != "section_divider"
    )
    primary_toc_slide_no = toc_slide_nos[0] if toc_slide_nos else None
    has_pre_divider_content = bool(
        primary_toc_slide_no is not None
        and 2 <= num_dividers < 4
        and any(
            primary_toc_slide_no < s_mid < divider_slide_nos[0]
            and not slide_ctx_by_no[s_mid]["is_cover"]
            and not slide_ctx_by_no[s_mid]["is_toc"]
            and not slide_ctx_by_no[s_mid]["is_closing"]
            for s_mid in slide_ctx_by_no
        )
    )
    toc_plan_records: list[dict[str, Any]] = []
    divider_plan_records: dict[int, dict[str, Any]] = {}
    chapter_offset_for_dividers = 0

    slides_tpl: dict[str, Any] = {}
    section_divider_ordinal = 0
    for sl in slides_list:
        s_no = int(sl["slide"])
        sc_meta = scene_lookup.get(s_no) or {}
        s_ctx_cur = slide_ctx_by_no[s_no]
        sc_name_cur = str(s_ctx_cur["sc_name"])
        sl_slots = sl.get("slots") or []
        is_toc_sl = bool(s_ctx_cur["is_toc"])
        is_closing_sl = bool(s_ctx_cur["is_closing"])
        is_cover_sl = bool(s_ctx_cur["is_cover"])
        is_section_divider_sl = (sc_name_cur == "section_divider")
        if is_section_divider_sl:
            section_divider_ordinal += 1
        eff_scene = "toc" if is_toc_sl else ("closing" if is_closing_sl else ("cover" if is_cover_sl else sc_name_cur))

        # Obtain or detect split-char clusters for this slide with scene awareness
        slide_clusters: list[dict[str, Any]] = list(sl.get("char_clusters") or [])
        if "char_clusters" not in sl or (sc_name_cur and slide_clusters):
            slide_clusters = detect_char_clusters(
                sl_slots,
                slide_idx=s_no,
                total_slides=max(1, total_slides),
                target_scene=eff_scene,
                slide_size_pt=(sw_pt, sh_pt),
            )
            sl["char_clusters"] = slide_clusters

        merged_cluster_by_lead: dict[str, dict[str, Any]] = {}
        merged_follower_ids: set[str] = set()
        fixed_cluster_member_ids: set[str] = set()
        fixed_toc_cluster_ids: set[str] = set()
        for cl in slide_clusters:
            if cl.get("cluster_kind") == "fixed_structural":
                comb_fixed = re.sub(r"\s+", "", str(cl.get("combined_text") or "")).upper()
                is_toc_fixed_cl = comb_fixed in _TOC_FIXED_TOKENS
                for mid in cl.get("member_slot_ids") or []:
                    fixed_cluster_member_ids.add(str(mid))
                    if is_toc_fixed_cl:
                        fixed_toc_cluster_ids.add(str(mid))
            elif cl.get("cluster_kind") == "merged_title":
                lead_sid = str(cl["lead_slot_id"])
                merged_cluster_by_lead[lead_sid] = cl
                for fid in cl.get("follower_slot_ids") or []:
                    merged_follower_ids.add(str(fid))

        _ov_hints_tpl, tbl_ghost_slot_ids = _classify_table_overlay_slots(sl.get("tables") or [], sl_slots)
        main_chart_boxes = [
            tuple(float(v) for v in (ch.get("box_pt") or [0, 0, 0, 0]))
            for ch in (sl.get("charts") or [])
            if not ch.get("is_decorative")
        ]

        # Pre-collect real text boxes on this slide so overlapping synthetic curve banners are cleanly hidden
        real_on_canvas_text_boxes: list[tuple[str, tuple[float, float, float, float]]] = []
        for _sl_r in sl_slots:
            if _sl_r.get("is_outlined_curve_banner") or _sl_r.get("is_stray_geom_punct"):
                continue
            _t_r = str(_sl_r.get("text") or "").strip()
            if not _t_r:
                continue
            _bx_r = tuple(float(v) for v in (_sl_r.get("box_pt") or [0.0, 0.0, 0.0, 0.0]))
            if _bx_r[0] >= sw_pt - 2.0 or _bx_r[1] >= sh_pt - 2.0 or (_bx_r[0] + _bx_r[2]) <= 2.0 or (_bx_r[1] + _bx_r[3]) <= 2.0:
                continue
            real_on_canvas_text_boxes.append((str(_sl_r["slot_id"]), _bx_r))

        # Determine which section_num / ordinal slots on a section_divider slide should be monotonically renumbered
        divider_renumber_sids: set[str] = set()
        divider_renumber_orig: dict[str, str] = {}
        if is_section_divider_sl:
            div_sec_cands: list[tuple[str, str, int, float]] = []
            for _sl_d in sl_slots:
                _sid_d = str(_sl_d["slot_id"])
                if _sid_d in merged_follower_ids or _sid_d in tbl_ghost_slot_ids:
                    continue
                _bx_d = tuple(float(v) for v in (_sl_d.get("box_pt") or [0.0, 0.0, 0.0, 0.0]))
                if _bx_d[0] >= sw_pt - 2.0 or _bx_d[1] >= sh_pt - 2.0 or (_bx_d[0] + _bx_d[2]) <= 2.0 or (_bx_d[1] + _bx_d[3]) <= 2.0:
                    continue
                _eff_d = _resolve_effective_role(
                    _sl_d,
                    target_scene=sc_name_cur,
                    is_toc_slide=is_toc_sl,
                    is_closing_slide=is_closing_sl,
                    is_cover_slide=is_cover_sl,
                )
                _orig_d = re.sub(r"\s+", " ", str(_sl_d.get("text") or "")).strip()
                _ord_d = _parse_toc_ordinal_int(_orig_d)
                is_div_ord_cand = (
                    _ord_d is not None
                    and (
                        (_eff_d == "section_num" and _CLEAN_LITERAL_SECTION_NUM_RE.fullmatch(_orig_d))
                        or (_orig_d in _ZH_LOWER_NUMS or _orig_d in _ZH_UPPER_NUMS)
                    )
                )
                if is_div_ord_cand and _ord_d is not None:
                    div_sec_cands.append((
                        _sid_d,
                        _orig_d,
                        int(_ord_d),
                        float(_sl_d.get("max_pt") or 14.0),
                    ))
            if len(div_sec_cands) == 1:
                divider_renumber_sids.add(div_sec_cands[0][0])
                divider_renumber_orig[div_sec_cands[0][0]] = div_sec_cands[0][1]
            elif len(div_sec_cands) >= 2:
                distinct_vals = {item[2] for item in div_sec_cands}
                if len(distinct_vals) == 1:
                    for _sid_u, _orig_u_s, _v_u, _pt_u in div_sec_cands:
                        divider_renumber_sids.add(_sid_u)
                        divider_renumber_orig[_sid_u] = _orig_u_s
                else:
                    toks_d = [item[1] for item in div_sec_cands]
                    is_card_enum = (
                        len(div_sec_cands) >= 3
                        and div_sec_cands[0][2] == 1
                        and is_ordinal_enumeration_sequence(toks_d)
                    )
                    max_pt_d = max(item[3] for item in div_sec_cands)
                    min_pt_d = min(item[3] for item in div_sec_cands)
                    if not is_card_enum or (min_pt_d > 0.0 and max_pt_d >= min_pt_d * 1.45):
                        hero_val = max(div_sec_cands, key=lambda item: item[3])[2]
                        for _sid_h, _orig_h, _val_h, _pt_h in div_sec_cands:
                            if _val_h == hero_val and _pt_h >= max_pt_d - 2.0:
                                divider_renumber_sids.add(_sid_h)
                                divider_renumber_orig[_sid_h] = _orig_h

        auto_hide_slots: list[str] = []
        slots_map: dict[str, Any] = {}
        kept_boxes_by_sid: dict[str, tuple[float, float, float, float]] = {}
        kept_body_by_sid: dict[str, tuple[float, float, float, float]] = {}
        slot_meta_by_sid: dict[str, dict[str, Any]] = {}

        def _hide_slot_and_followers(target_sid: str) -> None:
            slots_map.pop(target_sid, None)
            kept_boxes_by_sid.pop(target_sid, None)
            kept_body_by_sid.pop(target_sid, None)
            if target_sid not in auto_hide_slots:
                auto_hide_slots.append(target_sid)
            cl_m = merged_cluster_by_lead.get(target_sid)
            if cl_m is not None:
                for f_sid in cl_m.get("follower_slot_ids") or []:
                    f_str = str(f_sid)
                    kept_boxes_by_sid.pop(f_str, None)
                    kept_body_by_sid.pop(f_str, None)
                    if f_str not in auto_hide_slots:
                        auto_hide_slots.append(f_str)

        for slot in sl_slots:
            sid = str(slot["slot_id"])
            bx = tuple(float(v) for v in (slot.get("box_pt") or [0.0, 0.0, 0.0, 0.0]))
            # Auto-hide off-canvas speaker/margin scratch boxes
            if bx[0] >= sw_pt - 2.0 or bx[1] >= sh_pt - 2.0 or (bx[0] + bx[2]) <= 2.0 or (bx[1] + bx[3]) <= 2.0:
                auto_hide_slots.append(sid)
                continue
            # Auto-hide preset avatar/photo placeholder text boxes (Case 12 S04)
            raw_slot_txt = str(slot.get("text") or "").strip()
            is_avatar_placeholder = bool(_AVATAR_PLACEHOLDER_ALWAYS_RE.search(raw_slot_txt)) or (
                bool(_AVATAR_ADVISOR_RE.search(raw_slot_txt))
                and (
                    (not is_cover_sl and not is_closing_sl)
                    or (bx[2] <= 185.0 and bx[3] <= 230.0 and ":" not in raw_slot_txt and "：" not in raw_slot_txt)
                )
            )
            if is_avatar_placeholder:
                auto_hide_slots.append(sid)
                continue
            # Auto-hide synthetic outlined curve banners on closing slides or when overlapping real text slots (Case 10 S04 & S12)
            if slot.get("is_outlined_curve_banner"):
                b_area = max(1.0, bx[2] * bx[3])
                overlaps_real_txt = any(
                    (
                        max(0.0, min(bx[0] + bx[2], rbx[0] + rbx[2]) - max(bx[0], rbx[0]))
                        * max(0.0, min(bx[1] + bx[3], rbx[1] + rbx[3]) - max(bx[1], rbx[1]))
                    )
                    / max(1.0, min(b_area, rbx[2] * rbx[3]))
                    >= 0.28
                    for _rsid, rbx in real_on_canvas_text_boxes
                )
                if is_closing_sl or overlaps_real_txt:
                    auto_hide_slots.append(sid)
                    continue
            # Auto-hide floating ghost cells sitting strictly inside a native <a:tbl> non-empty cell or main <c:chart> plot area
            in_tbl_or_chart = sid in tbl_ghost_slot_ids
            scx, scy = bx[0] + bx[2] * 0.5, bx[1] + bx[3] * 0.5
            if not in_tbl_or_chart:
                for cx0_m, cy0_m, cw_m, ch_m in main_chart_boxes:
                    if bx[2] < cw_m * 0.62 and bx[3] < ch_m * 0.48 and (cx0_m + 6.0 <= scx <= cx0_m + cw_m - 6.0) and (cy0_m + 22.0 <= scy <= cy0_m + ch_m - 6.0):
                        in_tbl_or_chart = True
                        break
            if in_tbl_or_chart:
                auto_hide_slots.append(sid)
                continue
            kept_boxes_by_sid[sid] = bx

            # Omit follower slots of merged_title clusters (do NOT add to hide_slots unless lead is later hidden)
            if sid in merged_follower_ids:
                continue

            if sid in fixed_cluster_member_ids:
                orig_fixed = re.sub(r"\s+", " ", str(slot.get("text") or "")).strip()
                slots_map[sid] = orig_fixed
                slot_meta_by_sid[sid] = {
                    "slot": slot,
                    "box": bx,
                    "eff_role": "toc_fixed" if sid in fixed_toc_cluster_ids else "section_num",
                    "text": orig_fixed,
                    "max_pt": float(slot.get("max_pt") or 14.0),
                }
                continue

            if sid in merged_cluster_by_lead:
                cl = merged_cluster_by_lead[sid]
                k_cnt = len(cl.get("member_slot_ids") or [])
                comb_txt = str(cl.get("combined_text") or "").strip()
                ubx = tuple(float(v) for v in (cl.get("union_box_pt") or bx))
                cl_pt = float(cl.get("max_pt") or slot.get("max_pt") or 16.0)
                eff_cl_role = _resolve_effective_role(
                    {
                        **slot,
                        "role_hint": cl.get("role_hint") or slot.get("role_hint") or "card_title",
                        "text": comb_txt,
                        "max_pt": cl_pt,
                    },
                    target_scene=sc_name_cur,
                    is_toc_slide=is_toc_sl,
                    is_closing_slide=is_closing_sl,
                    is_cover_slide=is_cover_sl,
                )
                rec_max = int(cl.get("recommended_max_chars") or max(4, k_cnt * 2))
                if eff_cl_role == "closing_title":
                    rec_max = min(rec_max, 10)
                    cl_label = f"封底致谢主标语-自动合并{k_cnt}字框-勿填长正文"
                else:
                    if eff_cl_role == "cover_title":
                        rec_max = min(rec_max, 12)
                    role_zh = ROLE_LABELS_ZH.get(eff_cl_role, "模块小标题")
                    cl_label = f"{role_zh}-自动合并{k_cnt}字框"
                slots_map[sid] = f"[{cl_label} | 1行<={rec_max}字] {comb_txt}".strip()
                slot_meta_by_sid[sid] = {
                    "slot": slot,
                    "box": ubx,
                    "eff_role": eff_cl_role,
                    "text": comb_txt,
                    "max_pt": cl_pt,
                    "is_merged_lead": True,
                }
                continue

            eff_role = _resolve_effective_role(
                slot,
                target_scene=sc_name_cur,
                is_toc_slide=is_toc_sl,
                is_closing_slide=is_closing_sl,
                is_cover_slide=is_cover_sl,
            )
            orig_clean = re.sub(r"\s+", " ", str(slot.get("text") or "")).strip()
            if slot.get("is_stray_geom_punct") or (
                len(orig_clean) == 1
                and not orig_clean.isalnum()
                and ord(orig_clean) < 0x2460
                and (bx[2] * bx[3]) >= 25000.0
            ):
                continue

            slot_is_vert = bool(slot.get("is_vertical") or (bx[2] <= 36.0 and bx[3] >= 90.0))
            slot_cross_pt = bx[2] if slot_is_vert else bx[3]
            slot_max_pt = max(9.0, float(slot.get("max_pt") or 12.0))
            if not slot.get("is_outlined_curve_banner") and (
                eff_role == "card_body"
                or (
                    eff_role not in ("cover_title", "closing_title", "slide_title", "toc_fixed", "section_num", "nav_tab", "footer")
                    and float(slot.get("orig_u") or 0.0) >= 14.0
                    and (
                        int(slot.get("para_count") or 1) >= 2
                        or "\n" in str(slot.get("text") or "")
                        or slot_cross_pt >= slot_max_pt * 2.0
                    )
                )
            ):
                kept_body_by_sid[sid] = bx

            if eff_role == "toc_fixed":
                slots_map[sid] = orig_clean
                slot_meta_by_sid[sid] = {
                    "slot": slot,
                    "box": bx,
                    "eff_role": eff_role,
                    "text": orig_clean,
                    "max_pt": slot_max_pt,
                }
                continue
            if sid in divider_renumber_sids:
                eff_div_idx = section_divider_ordinal + chapter_offset_for_dividers
                slots_map[sid] = _format_monotonic_section_num(orig_clean, eff_div_idx)
                slot_meta_by_sid[sid] = {
                    "slot": slot,
                    "box": bx,
                    "eff_role": "section_num",
                    "text": orig_clean,
                    "max_pt": slot_max_pt,
                }
                continue
            if eff_role == "section_num" and _CLEAN_LITERAL_SECTION_NUM_RE.fullmatch(orig_clean):
                slots_map[sid] = orig_clean
                slot_meta_by_sid[sid] = {
                    "slot": slot,
                    "box": bx,
                    "eff_role": eff_role,
                    "text": orig_clean,
                    "max_pt": slot_max_pt,
                }
                continue

            if sid in synced_slot_ids:
                continue

            slots_map[sid] = _slot_template_value(slot, eff_role)
            slot_meta_by_sid[sid] = {
                "slot": slot,
                "box": bx,
                "eff_role": eff_role,
                "text": orig_clean,
                "max_pt": slot_max_pt,
            }

        # Cover Merged-Title Stray Single-Char Shielding: hide stray non-cluster 1-char boxes sitting in the cover title band
        if s_no == 1 and slots_map:
            merged_lead_boxes = [
                slot_meta_by_sid[_ms]["box"]
                for _ms in list(slots_map.keys())
                if slot_meta_by_sid.get(_ms, {}).get("is_merged_lead")
            ]
            if merged_lead_boxes:
                for _csid_cov in list(slots_map.keys()):
                    _cm_cov = slot_meta_by_sid.get(_csid_cov)
                    if not _cm_cov or _cm_cov.get("is_merged_lead"):
                        continue
                    _sl_cov = _cm_cov["slot"]
                    if not bool(_sl_cov.get("single_char")) or _sl_cov.get("cluster_id"):
                        continue
                    _cbx_cov = _cm_cov["box"]
                    for _mbx_cov in merged_lead_boxes:
                        if (
                            _cbx_cov[1] <= _mbx_cov[1] + _mbx_cov[3] + 28.0
                            and (_cbx_cov[1] + _cbx_cov[3]) >= _mbx_cov[1] - 28.0
                            and _cbx_cov[0] <= _mbx_cov[0] + _mbx_cov[2] + 130.0
                            and (_cbx_cov[0] + _cbx_cov[2]) >= _mbx_cov[0] - 130.0
                        ):
                            _hide_slot_and_followers(_csid_cov)
                            break

        # Closing Slide Multi-Card Shielding: never expose > 4 text slots on any closing slide (e.g. s03 20-card repeat)
        if is_closing_sl and len(slots_map) > 4:
            cur_closing_sids = list(slots_map.keys())
            grid_sig_counts: dict[tuple[int, int, int], int] = {}
            for _csid in cur_closing_sids:
                _cm = slot_meta_by_sid.get(_csid)
                if _cm is None:
                    continue
                _cbx = _cm["box"]
                _gsig = (int(round(_cbx[2] / 12.0)), int(round(_cbx[3] / 10.0)), int(round(_cm["max_pt"])))
                grid_sig_counts[_gsig] = grid_sig_counts.get(_gsig, 0) + 1

            def _is_card_grid_cell(c_sid: str) -> bool:
                _cm = slot_meta_by_sid.get(c_sid)
                if _cm is None:
                    return False
                _cbx = _cm["box"]
                _gsig = (int(round(_cbx[2] / 12.0)), int(round(_cbx[3] / 10.0)), int(round(_cm["max_pt"])))
                return grid_sig_counts.get(_gsig, 0) >= 3

            non_badge_closing = [
                _csid
                for _csid in cur_closing_sids
                if slot_meta_by_sid.get(_csid, {}).get("eff_role") not in ("section_num", "single_char", "toc_fixed")
                and _parse_toc_ordinal_int(slot_meta_by_sid.get(_csid, {}).get("text", "")) is None
            ]
            if not non_badge_closing:
                non_badge_closing = list(cur_closing_sids)

            def _closing_title_rank(c_sid: str) -> tuple[int, int, float, float, float]:
                _cm = slot_meta_by_sid[c_sid]
                _txt = str(_cm["text"] or "")
                _cbx = _cm["box"]
                _cy = _cbx[1] + _cbx[3] * 0.5
                return (
                    1 if _CLOSING_PHRASE_RE.search(_txt) else 0,
                    0 if _is_card_grid_cell(c_sid) else 1,
                    float(_cm["max_pt"]),
                    -abs(_cy - sh_pt * 0.45),
                    float(_cbx[2] * _cbx[3]),
                )

            primary_closing_sid = max(non_badge_closing, key=_closing_title_rank)
            p_cm = slot_meta_by_sid[primary_closing_sid]
            if p_cm["eff_role"] != "closing_title" and not p_cm.get("is_merged_lead"):
                slots_map[primary_closing_sid] = _slot_template_value(p_cm["slot"], "closing_title")
                p_cm["eff_role"] = "closing_title"

            kept_closing_set: set[str] = {primary_closing_sid}
            p_box_cl = p_cm["box"]
            p_cy_cl = p_box_cl[1] + p_box_cl[3] * 0.5

            # Pick at most 1 primary closing_subtitle (non-grid slogan/thanks subline)
            sub_cands_cl = [
                _csid
                for _csid in non_badge_closing
                if _csid not in kept_closing_set
                and slot_meta_by_sid[_csid]["eff_role"] != "footer"
                and not _CLOSING_META_CUE_RE.search(str(slot_meta_by_sid[_csid]["text"] or ""))
                and not _is_card_grid_cell(_csid)
                and cjk_units(str(slot_meta_by_sid[_csid]["text"] or "")) <= 32.0
            ]
            if sub_cands_cl:
                best_sub_cl = max(
                    sub_cands_cl,
                    key=lambda _cs: (
                        float(slot_meta_by_sid[_cs]["max_pt"]),
                        -abs((slot_meta_by_sid[_cs]["box"][1] + slot_meta_by_sid[_cs]["box"][3] * 0.5) - (p_cy_cl + 48.0)),
                    ),
                )
                kept_closing_set.add(best_sub_cl)

            # Pick up to 2 metadata/footer slots (never exceeding 4 total slots)
            meta_budget = min(2, 4 - len(kept_closing_set))
            if meta_budget > 0:
                meta_cands_cl = [
                    _csid
                    for _csid in non_badge_closing
                    if _csid not in kept_closing_set
                    and (
                        bool(_CLOSING_META_CUE_RE.search(str(slot_meta_by_sid[_csid]["text"] or "")))
                        or slot_meta_by_sid[_csid]["eff_role"] == "footer"
                        or (not _is_card_grid_cell(_csid) and cjk_units(str(slot_meta_by_sid[_csid]["text"] or "")) <= 26.0)
                    )
                ]
                meta_cands_cl.sort(
                    key=lambda _cs: (
                        1 if _CLOSING_META_CUE_RE.search(str(slot_meta_by_sid[_cs]["text"] or "")) else 0,
                        1 if slot_meta_by_sid[_cs]["eff_role"] == "footer" else 0,
                        0 if _is_card_grid_cell(_cs) else 1,
                        float(slot_meta_by_sid[_cs]["box"][1]),
                    ),
                    reverse=True,
                )
                for _msid in meta_cands_cl[:meta_budget]:
                    kept_closing_set.add(_msid)

            for _csid in cur_closing_sids:
                if _csid not in kept_closing_set:
                    _hide_slot_and_followers(_csid)

        # Multi-Column TOC Badge-Order Sorting, Chapter Count K Trimming & Pairing Metadata
        if is_toc_sl and slots_map:
            toc_all_sids = list(slots_map.keys())
            toc_fixed_header_sids: list[str] = []
            toc_footer_sids: list[str] = []
            toc_work_sids: list[str] = []
            for _tsid in toc_all_sids:
                _tm = slot_meta_by_sid.get(_tsid)
                if _tm is None:
                    toc_fixed_header_sids.append(_tsid)
                    continue
                _ter = _tm["eff_role"]
                _ttxt_up = re.sub(r"\s+", "", str(_tm["text"] or "")).upper()
                if _ter == "toc_fixed" or _tsid in fixed_toc_cluster_ids or _ttxt_up in _TOC_FIXED_TOKENS:
                    toc_fixed_header_sids.append(_tsid)
                elif _ter in ("footer", "nav_tab"):
                    toc_footer_sids.append(_tsid)
                else:
                    toc_work_sids.append(_tsid)

            # Detect standalone ordinal badges (01..12, 1..12, PART 1..12, 一..十二, 壹..拾, etc.)
            raw_badge_by_ord: dict[int, list[str]] = {}
            for _tsid in toc_work_sids:
                _tm = slot_meta_by_sid[_tsid]
                if _tm.get("is_merged_lead"):
                    continue
                _ord_v = _parse_toc_ordinal_int(_tm["text"])
                if _ord_v is not None and 1 <= _ord_v <= 12 and (
                    _tm["eff_role"] in ("section_num", "single_char")
                    or _tsid in fixed_cluster_member_ids
                    or cjk_units(_tm["text"]) <= 4.5
                ):
                    raw_badge_by_ord.setdefault(_ord_v, []).append(_tsid)

            distinct_ords = sorted(raw_badge_by_ord.keys())
            has_valid_badge_set = (
                len(distinct_ords) >= 2
                and distinct_ords[0] == 1
                and distinct_ords[-1] <= len(distinct_ords) + 1
                and (len(toc_work_sids) - sum(len(v) for v in raw_badge_by_ord.values())) >= len(distinct_ords)
            )

            toc_entries_ordered: list[dict[str, Any]] = []
            extra_unassigned_sids: list[str] = []

            if has_valid_badge_set:
                all_raw_badge_sids = {s_b for s_list in raw_badge_by_ord.values() for s_b in s_list}
                non_badge_pool = [s_w for s_w in toc_work_sids if s_w not in all_raw_badge_sids]

                # Choose 1 primary badge per ordinal integer (closest to non_badge_pool if duplicated)
                chosen_badge_by_ord: dict[int, str] = {}
                for _ov in distinct_ords:
                    cands_b = raw_badge_by_ord[_ov]
                    if len(cands_b) == 1 or not non_badge_pool:
                        chosen_badge_by_ord[_ov] = cands_b[0]
                    else:
                        def _min_d_to_pool(b_sid: str) -> float:
                            bbx = slot_meta_by_sid[b_sid]["box"]
                            bcx, bcy = bbx[0] + bbx[2] * 0.5, bbx[1] + bbx[3] * 0.5
                            return min(
                                math.hypot(
                                    (slot_meta_by_sid[ps]["box"][0] + slot_meta_by_sid[ps]["box"][2] * 0.5) - bcx,
                                    (slot_meta_by_sid[ps]["box"][1] + slot_meta_by_sid[ps]["box"][3] * 0.5) - bcy,
                                )
                                for ps in non_badge_pool
                            )
                        chosen_badge_by_ord[_ov] = min(cands_b, key=_min_d_to_pool)
                duplicate_badge_by_ord: dict[int, list[str]] = {
                    _ov: [s_b for s_b in raw_badge_by_ord[_ov] if s_b != chosen_badge_by_ord[_ov]]
                    for _ov in distinct_ords
                }

                min_badge_y = min(slot_meta_by_sid[b_s]["box"][1] for b_s in chosen_badge_by_ord.values())
                item_pool: list[str] = []
                for _psid in non_badge_pool:
                    _pm = slot_meta_by_sid[_psid]
                    _pbx = _pm["box"]
                    if (
                        len(non_badge_pool) > len(distinct_ords)
                        and _pm["eff_role"] in ("slide_title", "slide_kicker")
                        and (_pbx[1] + _pbx[3]) <= min_badge_y - 14.0
                        and _parse_leading_toc_ordinal_int(_pm["text"]) is None
                    ):
                        toc_fixed_header_sids.append(_psid)
                    else:
                        item_pool.append(_psid)

                def _badge_title_cost(b_sid: str, t_sid: str) -> float:
                    bbx = slot_meta_by_sid[b_sid]["box"]
                    tbx = slot_meta_by_sid[t_sid]["box"]
                    t_pt = float(slot_meta_by_sid[t_sid]["max_pt"])
                    bcx, bcy = bbx[0] + bbx[2] * 0.5, bbx[1] + bbx[3] * 0.5
                    tcx, tcy = tbx[0] + tbx[2] * 0.5, tbx[1] + tbx[3] * 0.5
                    if tbx[0] >= bbx[0] - 24.0 and abs(tcy - bcy) <= max(44.0, bbx[3] * 0.85, tbx[3] * 0.85):
                        gap_x = max(0.0, tbx[0] - (bbx[0] + bbx[2]))
                        sp_d = gap_x * 0.65 + abs(tcy - bcy) * 1.15
                    elif abs(tcx - bcx) <= max(68.0, bbx[2] * 0.9, tbx[2] * 0.60) and -12.0 <= (tbx[1] - (bbx[1] + bbx[3] * 0.35)) <= 155.0:
                        gap_y = max(0.0, tbx[1] - (bbx[1] + bbx[3]))
                        sp_d = gap_y * 0.85 + abs(tcx - bcx) * 1.15
                    else:
                        pen_l = 180.0 if tcx < bcx - bbx[2] * 0.6 else 0.0
                        pen_u = 140.0 if tcy < bcy - bbx[3] * 0.7 else 0.0
                        sp_d = math.hypot(tcx - bcx, tcy - bcy) + pen_l + pen_u
                    return sp_d - min(t_pt, 28.0) * 1.25

                # Initial greedy closest-pair assignment + 2-opt swap refinement for globally optimal 1-to-1 badge->title pairing
                assigned_title_by_ord: dict[int, str] = {}
                used_titles: set[str] = set()
                all_pairs = sorted(
                    (
                        (_badge_title_cost(chosen_badge_by_ord[_ov], _ts), _ov, _ts)
                        for _ov in distinct_ords
                        for _ts in item_pool
                    ),
                    key=lambda x: x[0],
                )
                for _cost_p, _ov_p, _ts_p in all_pairs:
                    if _ov_p not in assigned_title_by_ord and _ts_p not in used_titles:
                        assigned_title_by_ord[_ov_p] = _ts_p
                        used_titles.add(_ts_p)

                improved_2opt = True
                while improved_2opt:
                    improved_2opt = False
                    for i_o in range(len(distinct_ords)):
                        ov_a = distinct_ords[i_o]
                        if ov_a not in assigned_title_by_ord:
                            continue
                        b_a = chosen_badge_by_ord[ov_a]
                        t_a = assigned_title_by_ord[ov_a]
                        for j_o in range(i_o + 1, len(distinct_ords)):
                            ov_b = distinct_ords[j_o]
                            if ov_b not in assigned_title_by_ord:
                                continue
                            b_b = chosen_badge_by_ord[ov_b]
                            t_b = assigned_title_by_ord[ov_b]
                            cur_c = _badge_title_cost(b_a, t_a) + _badge_title_cost(b_b, t_b)
                            swp_c = _badge_title_cost(b_a, t_b) + _badge_title_cost(b_b, t_a)
                            if swp_c + 1e-4 < cur_c:
                                assigned_title_by_ord[ov_a] = t_b
                                assigned_title_by_ord[ov_b] = t_a
                                t_a = t_b
                                improved_2opt = True
                        for t_free in list(item_pool):
                            if t_free in used_titles:
                                continue
                            if _badge_title_cost(b_a, t_free) + 1e-4 < _badge_title_cost(b_a, t_a):
                                used_titles.remove(t_a)
                                used_titles.add(t_free)
                                assigned_title_by_ord[ov_a] = t_free
                                t_a = t_free
                                improved_2opt = True

                subs_by_ord: dict[int, list[str]] = {_ov: list(duplicate_badge_by_ord.get(_ov, [])) for _ov in distinct_ords}
                for _rem_sid in item_pool:
                    if _rem_sid in used_titles:
                        continue
                    rb = slot_meta_by_sid[_rem_sid]["box"]
                    rcx, rcy = rb[0] + rb[2] * 0.5, rb[1] + rb[3] * 0.5
                    best_ov: Optional[int] = None
                    best_sub_d = 1e9
                    for _ov in distinct_ords:
                        t_anc = assigned_title_by_ord.get(_ov)
                        b_anc = chosen_badge_by_ord[_ov]
                        bbx = slot_meta_by_sid[b_anc]["box"]
                        d_b = math.hypot(rcx - (bbx[0] + bbx[2] * 0.5), rcy - (bbx[1] + bbx[3] * 0.5))
                        d_t = 1e9
                        if t_anc is not None:
                            tbx = slot_meta_by_sid[t_anc]["box"]
                            dy_t = rb[1] - tbx[1]
                            if -10.0 <= dy_t <= 105.0 and (abs(rb[0] - tbx[0]) <= 42.0 or abs(rcx - (tbx[0] + tbx[2] * 0.5)) <= 64.0):
                                d_t = abs(dy_t) * 0.75 + min(abs(rb[0] - tbx[0]), abs(rcx - (tbx[0] + tbx[2] * 0.5)))
                            else:
                                d_t = math.hypot(rcx - (tbx[0] + tbx[2] * 0.5), rcy - (tbx[1] + tbx[3] * 0.5))
                        d_min = min(d_b, d_t)
                        if d_min < best_sub_d:
                            best_sub_d = d_min
                            best_ov = _ov
                    if best_ov is not None and best_sub_d <= 145.0:
                        subs_by_ord[best_ov].append(_rem_sid)
                    else:
                        extra_unassigned_sids.append(_rem_sid)

                for _ov in distinct_ords:
                    if _ov in assigned_title_by_ord:
                        toc_entries_ordered.append({
                            "ord": _ov,
                            "num_sid": chosen_badge_by_ord[_ov],
                            "title_sid": assigned_title_by_ord[_ov],
                            "sub_sids": subs_by_ord.get(_ov, []),
                        })
            else:
                # Case B: Inline leading ordinals (e.g. "01 研究背景", "02 技术路线") without standalone badge shapes
                inline_by_ord: dict[int, str] = {}
                non_inline_sids: list[str] = []
                for _tsid in toc_work_sids:
                    _tm = slot_meta_by_sid[_tsid]
                    _l_ord = _parse_leading_toc_ordinal_int(_tm["text"])
                    if _l_ord is not None and 1 <= _l_ord <= 12 and _l_ord not in inline_by_ord:
                        inline_by_ord[_l_ord] = _tsid
                    else:
                        non_inline_sids.append(_tsid)
                inline_ords = sorted(inline_by_ord.keys())
                if len(inline_ords) >= 2 and inline_ords[0] == 1 and inline_ords[-1] <= len(inline_ords) + 1:
                    min_in_y = min(slot_meta_by_sid[s_i]["box"][1] for s_i in inline_by_ord.values())
                    subs_in_by_ord: dict[int, list[str]] = {_ov: [] for _ov in inline_ords}
                    for _nsid in non_inline_sids:
                        _nm = slot_meta_by_sid[_nsid]
                        _nbx = _nm["box"]
                        if _nm["eff_role"] in ("slide_title", "slide_kicker") and (_nbx[1] + _nbx[3]) <= min_in_y - 14.0:
                            toc_fixed_header_sids.append(_nsid)
                            continue
                        ncx, ncy = _nbx[0] + _nbx[2] * 0.5, _nbx[1] + _nbx[3] * 0.5
                        best_ov_i: Optional[int] = None
                        best_d_i = 1e9
                        for _ov in inline_ords:
                            tbx = slot_meta_by_sid[inline_by_ord[_ov]]["box"]
                            d_cur = math.hypot(ncx - (tbx[0] + tbx[2] * 0.5), ncy - (tbx[1] + tbx[3] * 0.5))
                            if d_cur < best_d_i:
                                best_d_i = d_cur
                                best_ov_i = _ov
                        if best_ov_i is not None and best_d_i <= 135.0:
                            subs_in_by_ord[best_ov_i].append(_nsid)
                        else:
                            extra_unassigned_sids.append(_nsid)
                    for _ov in inline_ords:
                        toc_entries_ordered.append({
                            "ord": _ov,
                            "num_sid": None,
                            "title_sid": inline_by_ord[_ov],
                            "sub_sids": subs_in_by_ord[_ov],
                        })
                else:
                    # Case C: Unnumbered TOC items — group primary toc_item tier and attach smaller sub-captions.
                    # When fixed TOC emblem tokens ("目"/"录"/"目录"/"CONTENTS") already exist, top-row radial TOC items
                    # at y <= 105pt may carry eff_role == "slide_title" despite sharing the exact peer font/width tier.
                    base_toc_items = [
                        _tsid
                        for _tsid in toc_work_sids
                        if slot_meta_by_sid[_tsid]["eff_role"] in ("toc_item", "card_title")
                    ]
                    peer_pts_c = [float(slot_meta_by_sid[_tsid]["max_pt"]) for _tsid in base_toc_items]
                    peer_ws_c = [float(slot_meta_by_sid[_tsid]["box"][2]) for _tsid in base_toc_items]
                    primary_toc_cands = list(base_toc_items)
                    if toc_fixed_header_sids and base_toc_items:
                        for _tsid in toc_work_sids:
                            if _tsid in primary_toc_cands:
                                continue
                            _tm_c = slot_meta_by_sid[_tsid]
                            if _tm_c["eff_role"] == "slide_title":
                                _tpt = float(_tm_c["max_pt"])
                                _tw = float(_tm_c["box"][2])
                                if any(abs(_tpt - pp) <= 2.5 for pp in peer_pts_c) or any(abs(_tw - pw) <= 24.0 for pw in peer_ws_c):
                                    primary_toc_cands.append(_tsid)
                        primary_toc_cands.sort(key=lambda sid_k: toc_work_sids.index(sid_k))
                    if len(primary_toc_cands) >= 2:
                        lead_pt_c = max(slot_meta_by_sid[_tsid]["max_pt"] for _tsid in primary_toc_cands)
                        tier_primaries = [
                            _tsid
                            for _tsid in primary_toc_cands
                            if abs(slot_meta_by_sid[_tsid]["max_pt"] - lead_pt_c) <= 2.5
                        ]
                        if len(tier_primaries) >= 2:
                            prim_set = set(tier_primaries)
                            subs_c: dict[int, list[str]] = {idx_c + 1: [] for idx_c in range(len(tier_primaries))}
                            min_p_y = min(slot_meta_by_sid[_ps]["box"][1] for _ps in tier_primaries)
                            for _osid in toc_work_sids:
                                if _osid in prim_set:
                                    continue
                                _om = slot_meta_by_sid[_osid]
                                _obx = _om["box"]
                                if _om["eff_role"] in ("slide_title", "slide_kicker") and (_obx[1] + _obx[3]) <= min_p_y - 14.0:
                                    toc_fixed_header_sids.append(_osid)
                                    continue
                                ocx, ocy = _obx[0] + _obx[2] * 0.5, _obx[1] + _obx[3] * 0.5
                                best_ci = 1
                                best_dc = 1e9
                                for idx_c, _ps in enumerate(tier_primaries, start=1):
                                    tbx = slot_meta_by_sid[_ps]["box"]
                                    dc = math.hypot(ocx - (tbx[0] + tbx[2] * 0.5), ocy - (tbx[1] + tbx[3] * 0.5))
                                    if dc < best_dc:
                                        best_dc = dc
                                        best_ci = idx_c
                                if best_dc <= 135.0:
                                    subs_c[best_ci].append(_osid)
                                else:
                                    extra_unassigned_sids.append(_osid)
                            for idx_c, _ps in enumerate(tier_primaries, start=1):
                                toc_entries_ordered.append({
                                    "ord": idx_c,
                                    "num_sid": None,
                                    "title_sid": _ps,
                                    "sub_sids": subs_c[idx_c],
                                })

            if toc_entries_ordered:
                m_toc = len(toc_entries_ordered)
                if num_dividers >= 2:
                    if has_pre_divider_content and m_toc > num_dividers:
                        k_chapters = num_dividers + 1
                        if s_no == primary_toc_slide_no:
                            chapter_offset_for_dividers = 1
                    else:
                        k_chapters = num_dividers
                        if s_no == primary_toc_slide_no:
                            chapter_offset_for_dividers = 0
                elif num_dividers == 0 and 2 <= num_content_slides < m_toc:
                    k_chapters = num_content_slides
                else:
                    k_chapters = m_toc

                should_trim_toc = m_toc > k_chapters and (num_dividers >= 2 or (num_dividers == 0 and num_content_slides >= 2))
                kept_toc_entries = toc_entries_ordered[:k_chapters] if should_trim_toc else toc_entries_ordered
                trimmed_toc_entries = toc_entries_ordered[k_chapters:] if should_trim_toc else []

                for _tr_e in trimmed_toc_entries:
                    if _tr_e["num_sid"] is not None:
                        _hide_slot_and_followers(str(_tr_e["num_sid"]))
                    _hide_slot_and_followers(str(_tr_e["title_sid"]))
                    for _sub_s in _tr_e["sub_sids"]:
                        _hide_slot_and_followers(str(_sub_s))

                # Reorder slots_map strictly in 1..K chapter order and annotate TOC item prompts
                reordered_toc_slots: dict[str, Any] = {}
                for _h_sid in toc_fixed_header_sids:
                    if _h_sid in slots_map:
                        reordered_toc_slots[_h_sid] = slots_map[_h_sid]

                for ch_idx_1b, _ke in enumerate(kept_toc_entries, start=1):
                    _nsid = _ke["num_sid"]
                    _tsid = str(_ke["title_sid"])
                    if _nsid is not None and _nsid in slots_map:
                        reordered_toc_slots[_nsid] = slots_map[_nsid]
                    if _tsid in slots_map:
                        _t_meta = slot_meta_by_sid[_tsid]
                        if _t_meta["eff_role"] == "slide_title" and not _t_meta.get("is_merged_lead"):
                            slots_map[_tsid] = _slot_template_value(_t_meta["slot"], "toc_item")
                            _t_meta["eff_role"] = "toc_item"
                        _pt_i = int(round(float(_t_meta["max_pt"])))
                        div_target_slide: Optional[int] = None
                        if num_dividers >= 1:
                            div_arr_idx = ch_idx_1b - 1 - (chapter_offset_for_dividers if s_no == primary_toc_slide_no else 0)
                            if 0 <= div_arr_idx < num_dividers:
                                div_target_slide = divider_slide_nos[div_arr_idx]
                        if div_target_slide is not None:
                            new_toc_tag = f"第{ch_idx_1b}章目录项-对应第{div_target_slide}页过渡页 {_pt_i}pt"
                            reordered_toc_slots[_tsid] = _rewrite_template_role_tag(slots_map[_tsid], new_toc_tag)
                        elif num_dividers >= 2 and ch_idx_1b == 1 and chapter_offset_for_dividers == 1:
                            new_toc_tag = f"第1章目录项-对应第{s_no + 1}页首章正文 {_pt_i}pt"
                            reordered_toc_slots[_tsid] = _rewrite_template_role_tag(slots_map[_tsid], new_toc_tag)
                        else:
                            reordered_toc_slots[_tsid] = slots_map[_tsid]
                    for _sub_s in _ke["sub_sids"]:
                        if _sub_s in slots_map and _sub_s not in reordered_toc_slots:
                            reordered_toc_slots[_sub_s] = slots_map[_sub_s]
                    if s_no == primary_toc_slide_no:
                        toc_plan_records.append({
                            "chapter_index": ch_idx_1b,
                            "toc_slide": s_no,
                            "toc_slot_id": _tsid,
                            "toc_num_slot_id": _nsid,
                        })

                for _ex_s in extra_unassigned_sids + toc_footer_sids:
                    if _ex_s in slots_map and _ex_s not in reordered_toc_slots:
                        reordered_toc_slots[_ex_s] = slots_map[_ex_s]
                for _rem_k, _rem_v in slots_map.items():
                    if _rem_k not in reordered_toc_slots:
                        reordered_toc_slots[_rem_k] = _rem_v
                slots_map = reordered_toc_slots

        # Annotate section_divider main chapter title slot & record divider chapter metadata
        if is_section_divider_sl:
            eff_div_ch = section_divider_ordinal + chapter_offset_for_dividers
            for _dsid_num, _dorig_num in divider_renumber_orig.items():
                if _dsid_num in slots_map:
                    slots_map[_dsid_num] = _format_monotonic_section_num(_dorig_num, eff_div_ch)
            div_num_primary_sid = next((s_id for s_id in slots_map if s_id in divider_renumber_sids), None)
            div_title_cands = [
                s_id
                for s_id in slots_map
                if s_id not in divider_renumber_sids
                and slot_meta_by_sid.get(s_id, {}).get("eff_role") not in ("section_num", "toc_fixed", "footer", "nav_tab", "single_char")
                and _parse_toc_ordinal_int(slot_meta_by_sid.get(s_id, {}).get("text", "")) is None
            ]
            div_title_sid: Optional[str] = None
            if div_title_cands:
                div_title_sid = max(
                    div_title_cands,
                    key=lambda s_id: (
                        float(slot_meta_by_sid[s_id]["max_pt"]),
                        1 if slot_meta_by_sid[s_id]["slot"].get("bold") else 0,
                        -abs((slot_meta_by_sid[s_id]["box"][1] + slot_meta_by_sid[s_id]["box"][3] * 0.5) - sh_pt * 0.48),
                        float(slot_meta_by_sid[s_id]["box"][2]),
                    ),
                )
                d_pt_int = int(round(float(slot_meta_by_sid[div_title_sid]["max_pt"])))
                if toc_plan_records and eff_div_ch <= len(toc_plan_records):
                    div_tag = f"第{eff_div_ch}章过渡页主标题-须与目录第{eff_div_ch}项一致 {d_pt_int}pt"
                else:
                    div_tag = f"第{eff_div_ch}章过渡页主标题 {d_pt_int}pt"
                slots_map[div_title_sid] = _rewrite_template_role_tag(slots_map[div_title_sid], div_tag)
            divider_plan_records[eff_div_ch] = {
                "divider_slide": s_no,
                "divider_title_slot_id": div_title_sid,
                "divider_num_slot_id": div_num_primary_sid,
            }

        kept_boxes: list[tuple[float, float, float, float]] = list(kept_boxes_by_sid.values())
        kept_body_boxes: list[tuple[str, tuple[float, float, float, float]]] = list(kept_body_by_sid.items())

        default_hide_pics: list[int] = []
        pics_tpl: dict[str, Any] = {}
        pic_guide: dict[str, Any] = {}
        brand_badge_indices: list[int] = []
        donor_portrait_indices: list[int] = []
        sci_body_collision_indices: list[int] = []
        overlapping_dup_indices: list[int] = []
        legacy_grid_indices: list[int] = []
        is_cover_or_closing = (s_no == 1) or (s_no == total_slides and s_no >= 4)
        is_sci_non_figure_structural = mode == "scientific" and (is_toc_sl or is_section_divider_sl or is_closing_sl)

        candidate_pic_entries: list[dict[str, Any]] = []
        for p in sl.get("replaceable_pics") or []:
            if p.get("has_svg_blip"):
                continue
            p_role_item = p.get("role")
            p_idx = int(p["pic_idx"])
            if p_role_item == "donor_backdrop_overlay":
                if mode != "scientific":
                    default_hide_pics.append(p_idx)
                continue
            if p_role_item != "content_photo":
                continue
            asp_p = float(p.get("aspect") or 1.0)
            is_brand_badge = p.get("sub_role") == "brand_or_badge"
            is_donor_portrait = p.get("sub_role") == "donor_portrait_or_badge"
            is_small_sticker_or_banner = bool(p.get("is_cutout_sticker")) or is_brand_badge or is_donor_portrait
            backing_ids = [int(b_i) for b_i in (p.get("backing_pic_indices") or [])]
            occ_slots = [str(s_id) for s_id in (p.get("occludes_slots") or []) if str(s_id) not in auto_hide_slots]

            pbx = [float(v) for v in (p.get("fg_box_pt") or p.get("box_pt") or [0.0, 0.0, 200.0, 140.0])]
            p_area_eff = max(1.0, pbx[2] * pbx[3])
            # Preserve full-width/full-height edge decorative ribbons/dividers (e.g. 960x47pt bottom wave strip) untouched
            is_edge_decor_strip = (
                not bool(p.get("is_placeholder_frame"))
                and not is_brand_badge
                and not is_donor_portrait
                and (
                    (pbx[2] >= 0.68 * sw_pt and pbx[3] <= 0.42 * sh_pt and (pbx[1] <= 0.18 * sh_pt or pbx[1] + pbx[3] >= 0.80 * sh_pt))
                    or (pbx[3] >= 0.65 * sh_pt and pbx[2] <= 72.0)
                    or (pbx[2] / max(1.0, pbx[3]) >= 7.5 and pbx[3] <= 64.0)
                )
            )
            if is_edge_decor_strip:
                continue
            is_sci_body_collision = False
            if mode == "scientific" and kept_body_boxes and not is_small_sticker_or_banner:
                px_b, py_b, pw_b, ph_b = pbx[0], pbx[1], max(1.0, pbx[2]), max(1.0, pbx[3])
                p_area_b = pw_b * ph_b
                for _bsid, (bsx, bsy, bsw, bsh) in kept_body_boxes:
                    b_area_b = max(1.0, bsw * bsh)
                    ix_b = max(0.0, min(px_b + pw_b, bsx + bsw) - max(px_b, bsx))
                    iy_b = max(0.0, min(py_b + ph_b, bsy + bsh) - max(py_b, bsy))
                    inter_b = ix_b * iy_b
                    if (inter_b / p_area_b) >= 0.22 or (inter_b / b_area_b) >= 0.22:
                        is_sci_body_collision = True
                        break

            if is_small_sticker_or_banner or is_sci_body_collision or (is_sci_non_figure_structural and not p.get("is_placeholder_frame")):
                default_hide_pics.append(p_idx)
                for b_id in backing_ids:
                    default_hide_pics.append(b_id)
                if is_brand_badge:
                    brand_badge_indices.append(p_idx)
                if is_donor_portrait:
                    donor_portrait_indices.append(p_idx)
                if is_sci_body_collision:
                    sci_body_collision_indices.append(p_idx)
                elif is_sci_non_figure_structural:
                    legacy_grid_indices.append(p_idx)
            else:
                candidate_pic_entries.append({
                    "p": p,
                    "p_idx": p_idx,
                    "asp_p": asp_p,
                    "pbx": pbx,
                    "area": p_area_eff,
                    "backing_ids": backing_ids,
                    "occ_slots": occ_slots,
                    "is_ph": bool(p.get("is_placeholder_frame")),
                })

        # Step 1: Deduplicate overlapping <p:pic> slots (intersection / min(area_a, area_b) >= 0.25, e.g. s12 S07)
        deduped_pic_entries: list[dict[str, Any]] = []
        if len(candidate_pic_entries) <= 1:
            deduped_pic_entries = candidate_pic_entries
        else:
            ranked_cands = sorted(
                candidate_pic_entries,
                key=lambda item: (
                    1 if item["occ_slots"] else 0,
                    0 if (0.50 <= item["asp_p"] <= 2.50) else 1,
                    -item["area"],
                    item["p_idx"],
                ),
            )
            for cand_item in ranked_cands:
                cbx_p = cand_item["pbx"]
                c_area_p = cand_item["area"]
                is_overlap_dup = any(
                    _rect_inter_area_pt2(cbx_p, kept_item["pbx"]) / max(1.0, min(c_area_p, kept_item["area"])) >= 0.25
                    for kept_item in deduped_pic_entries
                )
                if is_overlap_dup:
                    default_hide_pics.append(cand_item["p_idx"])
                    for b_id in cand_item["backing_ids"]:
                        default_hide_pics.append(b_id)
                    overlapping_dup_indices.append(cand_item["p_idx"])
                else:
                    deduped_pic_entries.append(cand_item)
            deduped_pic_entries.sort(key=lambda item: item["p_idx"])

        # Step 2: In scientific mode, auto-hide dense legacy sample thumbnail grids (>= 4 non-placeholder photos, e.g. s13 S09 / s15 S07)
        final_pic_entries: list[dict[str, Any]] = deduped_pic_entries
        if mode == "scientific":
            ph_entries = [it for it in deduped_pic_entries if it["is_ph"]]
            leg_entries = [it for it in deduped_pic_entries if not it["is_ph"]]
            if len(leg_entries) >= 4:
                leg_by_area = sorted(leg_entries, key=lambda it: (-it["area"], it["p_idx"]))
                if leg_by_area[0]["area"] >= 22000.0:
                    keep_n = (
                        2
                        if (
                            leg_by_area[1]["area"] >= 0.72 * leg_by_area[0]["area"]
                            and leg_by_area[1]["area"] >= 1.35 * leg_by_area[2]["area"]
                        )
                        else 1
                    )
                else:
                    keep_n = (
                        0
                        if (len(leg_by_area) >= 5 and sc_name_cur not in ("experimental_results", "tech_architecture"))
                        else 1
                    )
                kept_leg_ids = {it["p_idx"] for it in leg_by_area[:keep_n]}
                for it in leg_by_area[keep_n:]:
                    default_hide_pics.append(it["p_idx"])
                    for b_id in it["backing_ids"]:
                        default_hide_pics.append(b_id)
                    legacy_grid_indices.append(it["p_idx"])
                final_pic_entries = sorted(
                    ph_entries + [it for it in leg_entries if it["p_idx"] in kept_leg_ids],
                    key=lambda it: it["p_idx"],
                )

        for item in final_pic_entries:
            p = item["p"]
            p_idx = item["p_idx"]
            asp_p = item["asp_p"]
            pbx = item["pbx"]
            backing_ids = item["backing_ids"]
            occ_slots = item["occ_slots"]

            z_order_note = ""
            if occ_slots:
                occ_desc = f"{', '.join(occ_slots[:3])} 等" if len(occ_slots) > 1 else occ_slots[0]
                z_order_note = f"该图片原位于文字层上方(遮挡 {occ_desc})：若替换为不透明实景图将自动下沉至文字下方，或可直接加入 hide_pics"

            vp_meta = vp_lookup.get((s_no, p_idx)) or {}
            is_cutout_layer = (
                mode != "scientific"
                and not item["is_ph"]
                and (
                    bool(p.get("has_clr_change_key"))
                    or float(p.get("alpha_frac") or 0.0) >= 0.12
                    or bool(p.get("is_floating_hero"))
                    or is_cover_or_closing
                    or sc_name_cur in ("cover", "toc", "section_divider", "closing")
                )
            )
            is_extreme_aspect_slot = asp_p <= 0.55 or asp_p >= 2.45
            slot_fit = "contain" if (mode == "scientific" or is_cutout_layer or is_extreme_aspect_slot) else default_fit
            rec_px = vp_meta.get("recommended_size_px") or [max(640, int(pbx[2] * 4)), max(480, int(pbx[3] * 4))]
            base_prompt = str(vp_meta.get("prompt_zh") or vp_meta.get("prompt_en") or f"Slide {s_no} topic visual matching {pbx[2]:.0f}x{pbx[3]:.0f}pt frame")
            if is_cutout_layer and "自动抠图" not in base_prompt:
                base_prompt = f"【悬浮3D主体层 - 引擎自动抠图去背景】生成独立完整居中3D核心主体特写（主体饱满占画面80%、边缘完整不裁切、材质高光锐利；严禁死黑烟雾背景，使用干净均匀纯色高对比摄影棚底以便引擎彻底分离主体）：{base_prompt}"
            req_item: dict[str, Any] = {
                "slide": s_no,
                "pic_idx": p_idx,
                "layer_role": "floating_cutout" if is_cutout_layer else ("paper_figure" if mode == "scientific" else "framed_card"),
                "box_pt": pbx,
                "aspect_ratio": round(asp_p, 2),
                "recommended_size_px": rec_px,
                "recommended_fit": slot_fit,
                "ai_image_prompt": base_prompt,
            }
            if p.get("sibling_group_id"):
                req_item["sibling_group_id"] = str(p["sibling_group_id"])
            if backing_ids:
                req_item["backing_pic_indices"] = backing_ids
            if z_order_note:
                req_item["occludes_slots"] = occ_slots
                req_item["z_order_note"] = z_order_note
            required_visuals.append(req_item)
            pic_stub: dict[str, Any] = {
                "src": f"<FILL_IMAGE_PATH_S{s_no:02d}_PIC{p_idx}>",
                "fit": slot_fit,
            }
            if is_cutout_layer:
                pic_stub["blend"] = "cutout"
            if z_order_note:
                pic_stub["z_order_note"] = z_order_note
                pic_guide[str(p_idx)] = {"occludes_slots": occ_slots, "z_order_note": z_order_note}
            pics_tpl[str(p_idx)] = pic_stub

        if brand_badge_indices:
            pic_guide["brand_or_badge_pics"] = {
                "pic_indices": sorted(set(brand_badge_indices)),
                "note": "原模板合作方/品牌徽标组已默认加入 hide_pics 以防无关品牌残留；如需展示新品牌图标可在 pics 中替换并移出 hide_pics",
            }
        if donor_portrait_indices:
            pic_guide["donor_portrait_or_badge_pics"] = {
                "pic_indices": sorted(set(donor_portrait_indices)),
                "note": "原模板人像/专家头像排已默认加入 hide_pics 以防无关人物头像残留",
            }
        if sci_body_collision_indices:
            pic_guide["scientific_body_collision_pics"] = {
                "pic_indices": sorted(set(sci_body_collision_indices)),
                "note": "学术模式下与多行正文重叠面积>=22%的图片框已默认加入 hide_pics，防止白底论文图遮挡正文",
            }
        if overlapping_dup_indices:
            pic_guide["overlapping_duplicate_pics"] = {
                "pic_indices": sorted(set(overlapping_dup_indices)),
                "note": "原模板中与主图框重叠面积>=25%的次级叠层图框已默认加入 hide_pics，避免双图叠压",
            }
        if legacy_grid_indices:
            pic_guide["legacy_sample_grid_pics"] = {
                "pic_indices": sorted(set(legacy_grid_indices)),
                "note": "学术模式下结构页或密集示例缩略图组已默认加入 hide_pics，保留主图框供论文图表替换",
            }
        if default_hide_pics:
            default_hide_pics = sorted(set(default_hide_pics))

        charts_tpl: dict[str, Any] = {}
        for ch in sl.get("charts") or []:
            if ch.get("is_decorative"):
                continue
            ci = int(ch["chart_idx"])
            cbx = ch.get("box_pt") or [0.0, 0.0, 260.0, 180.0]
            cx0, cy0, cw_c, ch_c = float(cbx[0]), float(cbx[1]), float(cbx[2]), float(cbx[3])
            has_hdr_slot = any(
                (min(cx0 + cw_c, kx0 + kw_k) - max(cx0, kx0)) >= min(cw_c, kw_k) * 0.35
                and (cy0 - 58.0 <= ky0 <= cy0 + 32.0)
                and kh_k <= 58.0
                for (kx0, ky0, kw_k, kh_k) in kept_boxes
            )
            cats = [str(x) for x in (ch.get("categories") or ["类别1", "类别2", "类别3", "类别4"])[:6]] or ["2023", "2024", "2025", "2026"]
            ser_list = ch.get("series") or [{"name": "核心指标", "values": [10, 20, 30, 40][: len(cats)]}]
            charts_tpl[str(ci)] = {
                "chart_type": default_chart_type,
                "title": "" if has_hdr_slot else str(ch.get("title") or ""),
                "unit": "",
                "categories": cats,
                "series": [
                    {"name": str(s.get("name") or f"系列{si+1}"), "values": list(s.get("values") or [0] * len(cats))[: len(cats)]}
                    for si, s in enumerate(ser_list[:3])
                ],
                "show_pedestal": mode == "flagship_3d",
                "show_trend_arrow": False,
            }

        tables_tpl: dict[str, Any] = {}
        for tb in sl.get("tables") or []:
            ti = int(tb["table_idx"])
            tables_tpl[str(ti)] = {
                "trim_rows": True,
                "cells": tb.get("preview") or [["维度", "传统方案", "本方案"]],
            }

        sl_entry: dict[str, Any] = {}
        if sc_meta:
            sl_entry["_scene"] = f"{sc_meta.get('target_scene', '')} | {sc_meta.get('deck_name', '')} p{sc_meta.get('orig_p', '')}"
        sl_entry["slots"] = slots_map
        if auto_hide_slots:
            sl_entry["hide_slots"] = auto_hide_slots
        if charts_tpl:
            sl_entry["charts"] = charts_tpl
        if tables_tpl:
            sl_entry["tables"] = tables_tpl
        if pics_tpl:
            sl_entry["pics"] = pics_tpl
        if pic_guide:
            sl_entry["pic_guide"] = pic_guide
        if default_hide_pics:
            sl_entry["hide_pics"] = default_hide_pics
        slides_tpl[str(s_no)] = sl_entry

    max_chapter_idx = max(
        len(toc_plan_records),
        max(divider_plan_records.keys(), default=0),
    )
    chapter_plan: list[dict[str, Any]] = []
    toc_by_ch = {int(rec["chapter_index"]): rec for rec in toc_plan_records}
    for ch_i in range(1, max_chapter_idx + 1):
        t_rec = toc_by_ch.get(ch_i) or {}
        d_rec = divider_plan_records.get(ch_i) or {}
        chapter_plan.append({
            "chapter_index": ch_i,
            "toc_slide": t_rec.get("toc_slide"),
            "toc_slot_id": t_rec.get("toc_slot_id"),
            "toc_num_slot_id": t_rec.get("toc_num_slot_id"),
            "divider_slide": d_rec.get("divider_slide"),
            "divider_title_slot_id": d_rec.get("divider_title_slot_id"),
            "divider_num_slot_id": d_rec.get("divider_num_slot_id"),
        })
    contract["chapter_plan"] = chapter_plan
    if contract_path is not None:
        cp_obj = Path(contract_path)
        if cp_obj.suffix.lower() == ".json" and cp_obj.is_file():
            cp_obj.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")

    extra_forb = [
        str(b).strip()
        for b in (contract.get("detected_donor_brands") or [])
        if str(b).strip()
        and not str(b).startswith("logo:")
        and len(str(b).strip()) >= 2
        and norm_key(str(b)) not in _NEVER_DONOR_BRAND_NORMS
    ]
    return {
        "font_profile": contract.get("font_profile") or {},
        "contract": str(Path(contract_path).resolve()) if contract_path else str(contract.get("source_pptx") or ""),
        "extra_forbidden": extra_forb,
        "required_visuals": required_visuals,
        "sync_groups": sync_out,
        "slides": slides_tpl,
    }

"""Extract faithful per-slide slot contracts, budgets, charts, tables, overlays, and replaceable pics."""
from __future__ import annotations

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

from ..ooxml.package import A_NS, C_NS, P_NS, R_NS, REL_NS
from ..privacy.sanitizer import (
    CORNER_BRAND_RE,
    CORNER_LOGO_NAME_RE,
    INSTITUTION_RE,
    MASTER_WATERMARK_RE,
    PERSON_ROLE_RE,
)
from .char_clusters import detect_char_clusters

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
    "CONTENTS",
    "CONTENT",
    "CATALOG",
    "TABLEOFCONTENTS",
}

_TOC_FIXED_TOKENS: set[str] = {
    "目",
    "录",
    "目录",
    "汇报目录",
    "提纲",
    "导航",
    "CONTENTS",
    "CONTENT",
    "INDEX",
    "CATALOG",
    "TABLEOFCONTENTS",
}

_DIGIT_SECTION_NUM_RE = re.compile(r"^(?:0[1-9]|1[0-9]|20|[1-9])$")
_MULTI_CHAR_SECTION_NUM_RE = re.compile(
    r"^(?:PART\s*0?[1-9]|PART\s*1[0-2]|(?:CH|CHAPTER)\s*0?[1-9]|(?:CH|CHAPTER)\s*1[0-2]"
    r"|(?:SEC|SECTION)\s*0?[1-9]|NO\.?\s*0?[1-9]|STEP\s*0?[1-9])$",
    re.IGNORECASE,
)
_CLEAN_LITERAL_SECTION_NUM_RE = re.compile(
    r"^(?:0?\d{1,2}|PART\s*0?\d{1,2}|(?:CH|CHAPTER)\s*0?\d{1,2}"
    r"|(?:SEC|SECTION)\s*0?\d{1,2}|NO\.?\s*0?\d{1,2}|STEP\s*0?\d{1,2})$",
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
    "title", "text", "content", "subtitle",
}


def is_outlined_curve_banner(el: ET._Element, box: tuple[float, float, float, float]) -> bool:
    """Detect Illustrator/PPT converted-to-curves text strips (<p:sp> with <a:custGeom> and >=35 glyph subpaths)."""
    w, h = box[2], box[3]
    if not (14.0 <= h <= 56.0 and w >= 160.0 and (w / max(1.0, h)) >= 5.5):
        return False
    if el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}custGeom") is None:
        return False
    return len(el.findall(f".//{{{A_NS}}}moveTo")) >= 35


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
    if y <= 105 and pt >= 17.5:
        return ("slide_title", False)
    if y <= 105 and pt <= 14.0 and orig_u <= 18.0:
        return ("slide_kicker", False)
    if bool(re.fullmatch(r"[+-<>≤≥≈]?\s*\d+(?:[.,]\d+)?\s*(?:[%xX倍项篇件个年天小时分秒万亿kKmMgGtTpP/+]*)", stripped)):
        return ("kpi_value", False)
    if orig_u <= 18.0 and (pt >= 12.5 or h <= 36.0):
        if target_scene == "toc":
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
            slides_out.append({"slide": s_idx, "part": sp_part, "slots": [], "char_clusters": [], "charts": [], "tables": [], "table_overlay_hints": [], "replaceable_pics": []})
            continue

        rels_p = _rels_path(sp_part)
        r_map: dict[str, str] = {}
        if rels_p in zmap:
            for rel in ET.fromstring(zmap[rels_p]):
                if rel.get("TargetMode") != "External":
                    r_map[rel.get("Id") or ""] = _resolve_rel(sp_part, rel.get("Target", ""))

        slots: list[dict[str, Any]] = []
        charts: list[dict[str, Any]] = []
        tables: list[dict[str, Any]] = []
        pics: list[dict[str, Any]] = []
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
        pic_i = 0
        chart_i = 0
        tbl_i = 0

        for dom_idx, (ln, el, box) in enumerate(_iter_tree_world(sp_tree)):
            nv_pr = el.find(f".//{{{P_NS}}}cNvPr")
            shape_name = nv_pr.get("name", "") if nv_pr is not None else ""
            is_sp_blip_fill = False
            if ln == "sp":
                tx_body = el.find(f"{{{P_NS}}}txBody")
                info = _extract_txbody_info(tx_body) if tx_body is not None else {"text": "", "paragraphs": [], "max_pt": 12.0, "bold": False, "fonts": [], "colors": []}
                text = info["text"]
                sp_blip_fill = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill")
                if not text and sp_blip_fill is not None and sp_blip_fill.find(f".//{{{A_NS}}}blip") is not None:
                    ln = "pic"
                    is_sp_blip_fill = True
                elif not text and is_outlined_curve_banner(el, box):
                    est_pt = round(min(22.0, max(13.0, box[3] * 0.56)), 1)
                    est_chars = max(8, min(22, int(round(box[2] / max(14.0, est_pt * 1.15)))))
                    synth_txt = "转曲副标题" + ("文本" * max(1, (est_chars - 5) // 2))
                    info = {
                        "text": synth_txt[:est_chars],
                        "paragraphs": [synth_txt[:est_chars]],
                        "max_pt": est_pt,
                        "bold": True,
                        "fonts": [],
                        "colors": ["FFFFFF"],
                    }
                    raw_sp_candidates.append((dom_idx, shape_name or "outlined_curve_banner", box, info))
                    continue
                else:
                    if not text and not include_empty:
                        continue
                    raw_sp_candidates.append((dom_idx, shape_name, box, info))
                    continue

            if ln == "pic":
                blip = el.find(f".//{{{A_NS}}}blip")
                rid = blip.get(f"{{{R_NS}}}embed", "") if blip is not None else ""
                media_part = r_map.get(rid, "")
                has_svg = blip is not None and blip.find(f".//{{{ASVG_NS}}}svgBlip") is not None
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
                aspect_max = max(w, h) / max(1.0, min(w, h))

                is_full_width_stage_banner = (
                    not has_svg
                    and not is_tiled
                    and w >= 0.90 * sw
                    and 0.40 * sh <= h <= 0.84 * sh
                    and alpha_frac < 0.08
                )
                is_top_header_strip = (
                    not has_svg
                    and box[1] <= 8.0
                    and h <= 64.0
                    and aspect_max >= 3.6
                    and box[0] >= sw * 0.58
                )
                is_primary_base_backdrop = (
                    not has_base_backdrop
                    and (
                        (canvas_area >= 0.84 * slide_area and alpha_frac < 0.10)
                        or is_full_width_stage_banner
                    )
                )
                is_stacked_donor_scene_overlay = (
                    has_base_backdrop
                    and not is_full_width_stage_banner
                    and not has_svg
                    and not is_tiled
                    and canvas_area >= 0.58 * slide_area
                    and grad_vis >= 7.8
                    and hard_of_vis >= 0.11
                )
                is_thin_pill_foil = is_sp_blip_fill and (min(w, h) <= 44.0 or aspect_max >= 3.0)
                is_smooth_light_ribbon = (
                    not has_svg
                    and not is_tiled
                    and alpha_frac >= 0.35
                    and grad_vis < 5.4
                )
                is_large_hero_cutout = (
                    not has_svg
                    and not is_tiled
                    and not is_thin_pill_foil
                    and alpha_frac >= 0.15
                    and 0.16 * slide_area <= canvas_area < 0.58 * slide_area
                    and grad_vis >= 6.5
                    and hard_of_vis >= 0.24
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

                is_engine_owned_asset = (
                    shape_name.lower().startswith(("openppt_", "useremblem", "hud_", "pedestal_", "chart_"))
                    or any(tok in media_part.lower() for tok in ("openppt_", "user_emblem_", "pedestal", "hud_flare", "chflr_", "chhdr_", "chped_", "charr_"))
                )
                if is_primary_base_backdrop or is_full_width_stage_banner:
                    p_role = "backdrop_photo"
                    has_base_backdrop = True
                elif is_engine_owned_asset or is_top_header_strip:
                    p_role = "lighting_overlay"
                elif is_stacked_donor_scene_overlay:
                    p_role = "donor_backdrop_overlay"
                elif canvas_area >= 0.65 * slide_area and grad_vis < 7.8:
                    p_role = "backdrop_photo"
                    has_base_backdrop = True
                elif is_thin_pill_foil:
                    p_role = "decor_or_icon"
                elif is_smooth_light_ribbon or (
                    not has_svg
                    and not is_tiled
                    and alpha_frac >= 0.45
                    and hard_of_vis < 0.24
                    and (min(w, h) >= 54.0 or alpha_frac >= 0.75 or aspect_max >= 3.2)
                ):
                    p_role = "lighting_overlay"
                elif is_large_hero_cutout or is_small_cutout_sticker:
                    p_role = "content_photo"
                elif not has_svg and not is_tiled and (
                    (min(w, h) >= 36.0 and canvas_area >= 2200.0 and alpha_frac < 0.65 and grad_vis >= 4.2)
                    or (min(w, h) >= 18.0 and max(w, h) >= 52.0 and alpha_frac < 0.25 and grad_vis >= 4.2)
                ):
                    p_role = "content_photo"
                else:
                    p_role = "decor_or_icon"
                pics.append({
                    "pic_idx": pic_i,
                    "shape_name": shape_name,
                    "box_pt": list(box),
                    "aspect": round(w / max(1.0, h), 3),
                    "area_pt2": area,
                    "canvas_area_pt2": round(canvas_area, 1),
                    "pixel_size": [px_w, px_h],
                    "alpha_frac": alpha_frac,
                    "grad_vis": grad_vis,
                    "is_cutout_sticker": is_small_cutout_sticker,
                    "is_floating_hero": is_large_hero_cutout,
                    "media_part": media_part,
                    "has_svg_blip": has_svg,
                    "is_tiled": is_tiled,
                    "role": p_role,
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
                        c_sum["is_decorative"] = bool(s_idx == 1 or box[2] < 195.0 or box[3] < 115.0)
                        charts.append(c_sum)
                        chart_i += 1
                tbl_el = el.find(f".//{{{A_NS}}}tbl")
                if tbl_el is not None:
                    tables.append(_extract_table_summary(tbl_el, tbl_i, box))
                    tbl_i += 1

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
            )
            if single_char:
                b_lo = 1.0
                b_hi = round(max(1.2, orig_u), 1)
            slot_id = f"s{s_idx:02d}_t{slot_i:02d}"
            slot_rec: dict[str, Any] = {
                "slot_id": slot_id,
                "shape_idx": slot_i,
                "shape_name": shape_name,
                "box_pt": list(box),
                "role_hint": role_hint,
                "single_char": single_char,
                "orig_u": orig_u,
                "budget_u": [b_lo, b_hi],
                "max_pt": info["max_pt"],
                "bold": info["bold"],
                "fonts": info["fonts"],
                "colors": info["colors"],
                "para_count": len(info["paragraphs"]),
                "text": text,
            }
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
            for mid in cl["member_slot_ids"]:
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

        for slot_rec in slots:
            text = slot_rec["text"]
            role_hint = slot_rec["role_hint"]
            single_char = slot_rec["single_char"]
            orig_u = slot_rec["orig_u"]
            b_lo, b_hi = slot_rec["budget_u"]
            box_s = slot_rec["box_pt"]
            slot_id = slot_rec["slot_id"]

            if role_hint != "toc_fixed" and norm_key(text) not in _NEVER_DONOR_BRAND_NORMS:
                for rx in (CORNER_BRAND_RE, INSTITUTION_RE, PERSON_ROLE_RE, MASTER_WATERMARK_RE, explicit_brand_re):
                    for m in rx.finditer(text):
                        hit = m.group(0).strip()
                        if hit and norm_key(hit) not in _NEVER_DONOR_BRAND_NORMS:
                            detected_donor_brands.add(hit)

            nk = norm_key(text)
            if (
                nk
                and nk not in _GENERIC_SYNC_PLACEHOLDERS
                and nk not in _NEVER_DONOR_BRAND_NORMS
                and not single_char
                and role_hint not in ("section_num", "toc_fixed")
                and not slot_rec.get("cluster_id")
                and box_s[2] >= 58.0
                and 1.6 <= orig_u <= 24.0
                and not nk.isdigit()
            ):
                label_occurrences.setdefault(nk, []).append(
                    {"slide": s_idx, "slot_id": slot_id, "text": text, "orig_u": orig_u, "budget_u": [b_lo, b_hi]}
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
            "slots": slots,
            "char_clusters": clusters,
            "charts": charts,
            "tables": tables,
            "table_overlay_hints": overlay_hints,
            "replaceable_pics": pics,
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

    contract: dict[str, Any] = {
        "source_pptx": str(src),
        "slide_size_pt": [sw, sh],
        "slide_count": total_slides,
        "detected_donor_brands": sorted(detected_donor_brands),
        "sync_groups": sync_groups,
        "slides": slides_out,
    }
    if slide_scenes is not None:
        contract["slide_scenes"] = slide_scenes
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

    def _display_single_line_cap(eff_role: str, w_pt: float, max_pt: float, b_hi: float) -> int:
        phys_1line = max(1, int((w_pt - 6.0) / (max_pt * 1.06)))
        raw_b = max(1, int(round(b_hi + 0.3)))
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
        max_pt = max(9.0, float(slot.get("max_pt") or 14.0))
        b_hi = float((slot.get("budget_u") or [1.0, 8.0])[1])
        role_pt_tag = _role_tag_with_pt(eff_role, max_pt)

        if slot.get("single_char") and eff_role == "single_char":
            p0 = orig_txt[:4]
            return f"[{role_pt_tag} | 单字<=1字] {p0}".strip()

        # Giant-font / hero display roles MUST ALWAYS be concise 1-line display copy, never multi-line body text
        is_display_single_line = (
            max_pt >= 25.0
            or eff_role in ("cover_title", "closing_title", "slide_title", "kpi_value")
        )
        if is_display_single_line:
            cap = _display_single_line_cap(eff_role, w_pt, max_pt, b_hi)
            return f"[{role_pt_tag} | 1行<={cap}字] {orig_txt[:28]}".strip()

        paras = [str(p).strip() for p in (slot.get("paragraphs") or []) if str(p).strip()]
        if len(paras) >= 2:
            out_lines: list[str] = []
            for li, p_txt in enumerate(paras, start=1):
                lu = max(1.5, cjk_units(p_txt))
                phys_1 = max(1, int((w_pt - 6.0) / (max_pt * 1.06)))
                if h_pt <= max_pt * (len(paras) + 0.9) * 1.35:
                    l_cap = max(1, min(int(round(lu * 1.06 + 0.4)), phys_1))
                    out_lines.append(f"[{role_pt_tag} | 第{li}行<={l_cap}字] {p_txt[:26]}")
                else:
                    l_cap = max(2, int(round(lu * 1.06 + 0.5)))
                    out_lines.append(f"[{role_pt_tag} | 第{li}段<={l_cap}字] {p_txt[:28]}")
            return out_lines

        phys_1line = max(1, int((w_pt - 6.0) / (max_pt * 1.06)))
        is_one_line = (
            h_pt <= max_pt * 2.25
            or eff_role in ("toc_item", "nav_tab", "footer")
            or (
                eff_role in ("card_title", "slide_kicker", "cover_subtitle", "closing_subtitle")
                and cjk_units(orig_txt) <= phys_1line * 1.1
            )
        )
        if is_one_line:
            cap = max(1, min(int(round(b_hi + 0.3)), phys_1line))
            return f"[{role_pt_tag} | 1行<={cap}字] {orig_txt[:28]}".strip()
        est_lines = max(2, min(6, int(round(h_pt / max(12.0, max_pt * 1.32)))))
        cap_multi = max(4, min(int(round(b_hi + 0.6)), phys_1line * est_lines))
        return f"[{role_pt_tag} | {est_lines}行<={cap_multi}字] {orig_txt[:32]}".strip()

    sync_out: dict[str, str] = {}
    synced_slot_ids: set[str] = set()
    for grp in contract.get("sync_groups") or []:
        gid = grp["group_id"]
        occs = grp.get("occurrences") or []
        caps: list[int] = []
        sync_role = "nav_tab"
        sync_pt = 14.0
        for idx_oc, oc in enumerate(occs):
            synced_slot_ids.add(str(oc["slot_id"]))
            sl_meta = slot_lookup.get((int(oc["slide"]), str(oc["slot_id"])))
            if sl_meta:
                bx = sl_meta.get("box_pt") or [0.0, 0.0, 120.0, 28.0]
                mp = max(9.0, float(sl_meta.get("max_pt") or 14.0))
                caps.append(max(1, int((float(bx[2]) - 4.0) / (mp * 1.04))))
                if idx_oc == 0:
                    sync_role = str(sl_meta.get("role_hint") or "nav_tab")
                    sync_pt = mp
        b_hi_g = int(round(float((grp.get("budget_u") or [2.0, 8.0])[1])))
        eff_cap = min([b_hi_g] + caps) if caps else b_hi_g
        sample = str(grp.get("sample_text") or "").replace("\n", " ").strip()[:24]
        sync_out[gid] = f"[{_role_tag_with_pt(sync_role, sync_pt)} | 1行<={max(2, eff_cap)}字] {sample}".strip()

    vp_lookup = {
        (int(vp["slide"]), int(vp["pic_idx"])): vp
        for vp in (contract.get("visual_prompts") or [])
        if isinstance(vp, dict) and "slide" in vp and "pic_idx" in vp
    }
    default_fit = "contain" if mode == "scientific" else "cover"
    required_visuals: list[dict[str, Any]] = []

    slides_tpl: dict[str, Any] = {}
    for sl in slides_list:
        s_no = int(sl["slide"])
        sc_meta = scene_lookup.get(s_no) or {}
        sc_name_cur = str(sc_meta.get("target_scene") or "")
        sl_slots = sl.get("slots") or []

        sl_stripped_upper = {
            re.sub(r"\s+", "", str(s_item.get("text") or "")).upper()
            for s_item in sl_slots
            if s_item.get("text")
        }
        sl_joined_txt = " ".join(str(s_item.get("text") or "") for s_item in sl_slots if s_item.get("text"))
        is_toc_sl = (
            sc_name_cur == "toc"
            or any(s_item.get("role_hint") == "toc_fixed" for s_item in sl_slots)
            or bool(sl_stripped_upper & _TOC_SLIDE_TRIGGER_TOKENS)
            or ("目" in sl_stripped_upper and "录" in sl_stripped_upper)
        )
        is_closing_sl = (
            sc_name_cur == "closing"
            or (
                not sc_name_cur
                and not is_toc_sl
                and (
                    any(s_item.get("role_hint") == "closing_title" for s_item in sl_slots)
                    or (s_no == total_slides and total_slides >= 3)
                    or (s_no == total_slides and bool(_CLOSING_PHRASE_RE.search(sl_joined_txt)))
                )
            )
        )
        is_cover_sl = (
            sc_name_cur == "cover"
            or (not sc_name_cur and not is_toc_sl and not is_closing_sl and s_no == 1)
        )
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
        for cl in slide_clusters:
            if cl.get("cluster_kind") == "fixed_structural":
                for mid in cl.get("member_slot_ids") or []:
                    fixed_cluster_member_ids.add(str(mid))
            elif cl.get("cluster_kind") == "merged_title":
                lead_sid = str(cl["lead_slot_id"])
                merged_cluster_by_lead[lead_sid] = cl
                for fid in cl.get("follower_slot_ids") or []:
                    merged_follower_ids.add(str(fid))

        tbl_boxes = [tuple(float(v) for v in (tb.get("box_pt") or [0, 0, 0, 0])) for tb in (sl.get("tables") or [])]
        main_chart_boxes = [
            tuple(float(v) for v in (ch.get("box_pt") or [0, 0, 0, 0]))
            for ch in (sl.get("charts") or [])
            if not ch.get("is_decorative")
        ]

        auto_hide_slots: list[str] = []
        slots_map: dict[str, Any] = {}
        kept_boxes: list[tuple[float, float, float, float]] = []

        for slot in sl_slots:
            sid = str(slot["slot_id"])
            bx = tuple(float(v) for v in (slot.get("box_pt") or [0.0, 0.0, 0.0, 0.0]))
            # Auto-hide off-canvas speaker/margin scratch boxes
            if bx[0] >= sw_pt - 2.0 or bx[1] >= sh_pt - 2.0 or (bx[0] + bx[2]) <= 2.0 or (bx[1] + bx[3]) <= 2.0:
                auto_hide_slots.append(sid)
                continue
            # Auto-hide floating ghost cells sitting strictly inside a native <a:tbl> grid or main <c:chart> plot area
            in_tbl_or_chart = False
            scx, scy = bx[0] + bx[2] * 0.5, bx[1] + bx[3] * 0.5
            for tx0, ty0, tw_b, th_b in tbl_boxes:
                if bx[2] < tw_b * 0.65 and bx[3] < th_b * 0.55 and (tx0 + 6.0 <= scx <= tx0 + tw_b - 6.0) and (ty0 + 3.0 <= scy <= ty0 + th_b - 3.0):
                    in_tbl_or_chart = True
                    break
            if not in_tbl_or_chart:
                for cx0_m, cy0_m, cw_m, ch_m in main_chart_boxes:
                    if bx[2] < cw_m * 0.62 and bx[3] < ch_m * 0.48 and (cx0_m + 6.0 <= scx <= cx0_m + cw_m - 6.0) and (cy0_m + 22.0 <= scy <= cy0_m + ch_m - 6.0):
                        in_tbl_or_chart = True
                        break
            if in_tbl_or_chart:
                auto_hide_slots.append(sid)
                continue
            kept_boxes.append(bx)

            # Omit follower slots of merged_title clusters (do NOT add to hide_slots)
            if sid in merged_follower_ids:
                continue

            if sid in fixed_cluster_member_ids:
                slots_map[sid] = re.sub(r"\s+", " ", str(slot.get("text") or "")).strip()
                continue

            if sid in merged_cluster_by_lead:
                cl = merged_cluster_by_lead[sid]
                k_cnt = len(cl.get("member_slot_ids") or [])
                comb_txt = str(cl.get("combined_text") or "").strip()
                eff_cl_role = _resolve_effective_role(
                    {
                        **slot,
                        "role_hint": cl.get("role_hint") or slot.get("role_hint") or "card_title",
                        "text": comb_txt,
                        "max_pt": cl.get("max_pt") or slot.get("max_pt"),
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
                continue

            eff_role = _resolve_effective_role(
                slot,
                target_scene=sc_name_cur,
                is_toc_slide=is_toc_sl,
                is_closing_slide=is_closing_sl,
                is_cover_slide=is_cover_sl,
            )
            orig_clean = re.sub(r"\s+", " ", str(slot.get("text") or "")).strip()
            if eff_role == "toc_fixed" or (
                eff_role == "section_num" and _CLEAN_LITERAL_SECTION_NUM_RE.fullmatch(orig_clean)
            ):
                slots_map[sid] = orig_clean
                continue

            if sid in synced_slot_ids:
                continue

            slots_map[sid] = _slot_template_value(slot, eff_role)

        default_hide_pics: list[int] = []
        pics_tpl: dict[str, Any] = {}
        is_cover_or_closing = (s_no == 1) or (s_no == total_slides and s_no >= 4)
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
            area_p = float(p.get("area_pt2") or 0.0)
            asp_p = float(p.get("aspect") or 1.0)
            is_small_sticker_or_banner = bool(p.get("is_cutout_sticker"))
            if is_small_sticker_or_banner:
                default_hide_pics.append(p_idx)
            else:
                vp_meta = vp_lookup.get((s_no, p_idx)) or {}
                pbx = p.get("box_pt") or [0.0, 0.0, 200.0, 140.0]
                is_cutout_layer = (
                    mode != "scientific"
                    and (
                        float(p.get("alpha_frac") or 0.0) >= 0.12
                        or bool(p.get("is_floating_hero"))
                        or is_cover_or_closing
                        or sc_name_cur in ("cover", "toc", "section_divider", "closing")
                    )
                )
                slot_fit = "contain" if (mode == "scientific" or is_cutout_layer) else default_fit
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
                required_visuals.append(req_item)
                pic_stub: dict[str, Any] = {
                    "src": f"<FILL_IMAGE_PATH_S{s_no:02d}_PIC{p_idx}>",
                    "fit": slot_fit,
                }
                if is_cutout_layer:
                    pic_stub["blend"] = "cutout"
                pics_tpl[str(p_idx)] = pic_stub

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
        if default_hide_pics:
            sl_entry["hide_pics"] = default_hide_pics
        slides_tpl[str(s_no)] = sl_entry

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

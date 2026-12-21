"""Standardized 10.0-point visual & structural quality scorer with 3 hard-cap redlines.

Rubric (Base = 10.0):
1. Template Purity (max -3.5):
   - Donor text / PII leak: -1.5 / occurrence
   - Persistent donor corner bitmap logo / school crest across slides: -1.5
   - Unreplaced required content photo / closing donor slogan block: -1.0 / slide
2. Polarity & Contrast (max -2.0):
   - Dark-deck white-slide bomb (or light-deck black-slide bomb): -1.5 / slide
   - Low-contrast unreadable text (black-on-dark, faint-gray-on-white): -0.4 / slide
3. Typography & Collision Hygiene (max -2.0):
   - Picture occluding text / chart-axis overlap / shape collision: -0.5 / occurrence
   - Highlighted table product column wiped empty: -1.5
   - Split-char calligraphy scramble or repeated single chars: -0.5 / occurrence
   - Orphan wrap / text overflow / edge clipping: -0.2 / occurrence
4. Scene & Structural Fit (max -1.5):
   - Severe scene mismatch (table->nav help, closing->data table, workflow->multi-chart KPI): -0.6 / slide
   - Hollow >50% void or stark empty white frame after hiding images: -0.4 / slide
   - Header loss / sync misuse / non-monotonic section numbering: -0.3 / occurrence
   - TOC numbers not 1..k in entry order, content titles mixing numbered/unnumbered or numbering styles,
     divider number differing from the TOC: -0.3 / slide (at most -0.9 per kind)
5. Visual & Data Craft (max -1.0):
   - Stretched / low-res / lazy-duplicated image asset: -0.3 / occurrence
   - Duplicate or unupdated chart series: -0.5 / occurrence
   - Package bloat (>30 MB on non-scientific deck): -0.2

Hard-Cap Redlines:
- Cap 6.5: Full-slide/full-block failure (polarity white-page bomb, major donor block bleed,
  wiped comparison highlight column, opaque photo burying body text, stark empty white boxes on dark stage,
  or title-size text nearly the same colour as its backdrop — white-on-white after a lost header bar).
- Cap 7.5: Persistent donor corner bitmap logo across slides; pages from more than one template deck;
  fake chapter divider / fake TOC / schedule grid standing in for a comparison table;
  TOC numbers out of order, duplicated or missing (`toc_number_mismatch`).
- Cap 8.5: `hard_issues > 0`.

Scene & Structural Fit also deducts chapter dividers whose title is missing from the TOC page.

Delivery Tiers:
- 9.0 - 10.0: `direct_ship` (直出级)
- 8.0 - 8.9:  `ready_minor_polish` (准交付级)
- 7.0 - 7.9:  `rework_required` (需返工级)
- < 7.0:      `rejected` (不及格)
"""
from __future__ import annotations

import hashlib
import io
from pathlib import Path
import re
from typing import Any

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..ooxml.package import A_NS, C_NS, NS, P, P_NS, Package, R_NS
from ..palettes import composite_over_hex
from ..privacy.sanitizer import audit_pptx_privacy
from ..privacy.vendor_lexicon import find_vendor_hits
from .auditor import (
    _ASVG_NS,
    _PURE_ORDINAL_LABEL_RE,
    _REL_LAYOUT,
    _REL_MASTER,
    _REL_THEME,
    _TOC_BANNER_RE,
    _clean_chapter_title_text,
    _extract_divider_chapter_num,
    _is_engine_media,
    _rect_inter_area,
    _resolve_clr_node,
    _resolve_fill_container,
    _resolve_slide_scheme,
    _resolve_sp_fill,
    _slide_bg_hex,
    audit_pptx,
    audit_slide_visuals,
)
from .forbidden_words import MUST_FILL_MARK, forbidden_template_words
from .gate_checks import run_gate_checks
from .visual_qa import (
    _TRANSITION_SCENES,
    _divider_non_num_similarity_64x36,
    _extract_anchor_deck_name,
    _find_rendered_slide_png,
    _verify_rendered_text_contrast,
    analyze_rendered_slides,
    cloned_divider_fix,
)

_ENGINE_ASSET_PREFIXES = (
    "openppt_",
    "useremblem",
    "user_emblem",
    "hud_",
    "pedestal_",
    "chart_",
    "chflr_",
    "chhdr_",
    "chped_",
    "charr_",
)
_EXPLICIT_DONOR_EMBLEM_TEXT_RE = re.compile(
    r"(?:转曲副标题|像素答辩|互联网\+|大学生创新创业大赛|挑战杯|创青春|半刻不晚|寻创设计|熊猫办公|千图网|千库网|包图网|摄图网|\u7a3b\u58f3\u513f|优品PPT|第一PPT|慧灵办公"
    r"|北京大学|清华大学|北京师范大学|华南农业大学|中国科学院|中国工程院|中国科技学院|浙江大学|复旦大学|上海交通大学|南京大学|武汉大学|中山大学|华中科技大学|中国科学技术大学|哈尔滨工业大学|西安交通大学|同济大学|南开大学|天津大学|四川大学|山东大学|厦门大学|中南大学|东南大学|吉林大学|中国人民大学|北京航空航天大学|北京理工大学|西北工业大学"
    r"|PEKING\s+UNIVERSITY|TSINGHUA\s+UNIVERSITY|BEIJING\s+NORMAL\s+UNIVERSITY|SOUTH\s+CHINA\s+AGRICULTURAL\s+UNIVERSITY|CHINESE\s+ACADEMY\s+OF\s+SCIENCES)",
    re.IGNORECASE,
)
_TOP_BAND_INSTITUTION_TEXT_RE = re.compile(
    r"(?:[\u4e00-\u9fa5]{2,12}(?:大学(?!生|城|科)|学院|科学院)|\bUNIVERSITY\b|\bACADEMY\s+OF\s+SCIENCES\b|Zhong\s*guo\s*ke\s*(?:ji\s*)?xue\s*yuan)",
    re.IGNORECASE,
)


def _hex_lum(hex_str: str) -> float:
    h = (hex_str or "FFFFFF").strip().lstrip("#")
    if len(h) != 6:
        return 1.0
    try:
        r = int(h[0:2], 16) / 255.0
        g = int(h[2:4], 16) / 255.0
        b = int(h[4:6], 16) / 255.0
        return 0.2126 * r + 0.7152 * g + 0.0722 * b
    except Exception:
        return 1.0


def _resolve_ooxml_slide_lums_and_scenes(
    pkg: Package,
    *,
    contract: dict[str, Any] | None = None,
    default_bg: str = "FFFFFF",
) -> tuple[dict[int, float], dict[int, str], bool]:
    """Trace effective per-slide OOXML background luminance, scene role, and single-master status."""
    from ..rewriter.slot_contract import _iter_tree_world

    EMU_PT = 12700.0
    sw_pt, sh_pt = 960.0, 540.0
    if "ppt/presentation.xml" in pkg.parts:
        pres = pkg.xml("ppt/presentation.xml")
        sld_sz = pres.find(P + "sldSz")
        if sld_sz is not None:
            if (sld_sz.get("cx") or "").isdigit():
                sw_pt = int(sld_sz.get("cx", "12192000")) / EMU_PT
            if (sld_sz.get("cy") or "").isdigit():
                sh_pt = int(sld_sz.get("cy", "6858000")) / EMU_PT
    slide_area = max(1.0, sw_pt * sh_pt)

    slides = pkg.slides()
    total_slides = len(slides)
    scene_map: dict[int, str] = {
        int(it["slide"]): str(it.get("target_scene") or "")
        for it in ((contract.get("slide_scenes") if isinstance(contract, dict) else None) or [])
        if isinstance(it, dict) and "slide" in it
    }
    lums_by_slide: dict[int, float] = {}
    masters_seen: set[str] = set()

    for idx, sp in enumerate(slides, start=1):
        rt_s = pkg.xml(sp)
        rm_s = {r["id"]: r["resolved"] for r in pkg.relationships(sp) if not r["external"]}
        lay_p = next((r["resolved"] for r in pkg.relationships(sp) if not r["external"] and r["type"] == _REL_LAYOUT), None)
        rm_l = {r["id"]: r["resolved"] for r in pkg.relationships(lay_p) if not r["external"]} if (lay_p and lay_p in pkg.parts) else {}
        mas_p = (
            next((r["resolved"] for r in pkg.relationships(lay_p) if not r["external"] and r["type"] == _REL_MASTER), None)
            if (lay_p and lay_p in pkg.parts)
            else None
        )
        if mas_p:
            masters_seen.add(mas_p)
        rm_m = {r["id"]: r["resolved"] for r in pkg.relationships(mas_p) if not r["external"]} if (mas_p and mas_p in pkg.parts) else {}
        thm_p = (
            next((r["resolved"] for r in pkg.relationships(mas_p) if not r["external"] and r["type"] == _REL_THEME), None)
            if (mas_p and mas_p in pkg.parts)
            else None
        )

        rt_l = pkg.xml(lay_p) if (lay_p and lay_p in pkg.parts) else None
        rt_m = pkg.xml(mas_p) if (mas_p and mas_p in pkg.parts) else None
        scheme = _resolve_slide_scheme(pkg.parts, slide_root=rt_s, lay_root=rt_l, mas_root=rt_m, theme_part=thm_p)

        stage_bg = default_bg
        bg_chain: list[tuple[ET._Element, dict[str, str]]] = []
        if rt_m is not None:
            bg_chain.append((rt_m, rm_m))
        if rt_l is not None:
            bg_chain.append((rt_l, rm_l))
        bg_chain.append((rt_s, rm_s))
        for rt_c, rm_c in bg_chain:
            bg_el = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg")
            if bg_el is not None:
                c = _resolve_fill_container(bg_el.find(f"{{{P_NS}}}bgPr"), scheme, rm_c, pkg.parts)
                if c:
                    stage_bg = composite_over_hex(c[0], stage_bg, c[1])
                bg_ref = bg_el.find(f"{{{P_NS}}}bgRef")
                if bg_ref is not None and (bg_ref.get("idx") or "0") not in ("0", "1000"):
                    cr_bg = _resolve_clr_node(bg_ref, scheme)
                    if cr_bg:
                        stage_bg = composite_over_hex(cr_bg[0], stage_bg, cr_bg[1])

        sl_show = (rt_s.get("showMasterSp") or "1").lower() not in ("0", "false")
        lay_show = (rt_l.get("showMasterSp") or "1").lower() not in ("0", "false") if rt_l is not None else True
        shape_chain: list[tuple[bool, ET._Element, dict[str, str]]] = []
        if rt_m is not None and sl_show and lay_show:
            shape_chain.append((False, rt_m, rm_m))
        if rt_l is not None and sl_show:
            shape_chain.append((False, rt_l, rm_l))
        shape_chain.append((True, rt_s, rm_s))

        eff_bg = stage_bg
        text_shapes_sl: list[tuple[int, ET._Element, tuple[float, float, float, float], str]] = []
        has_tbl_or_chart = False
        mid_pics = 0
        for is_sl, rt_c, rm_c in shape_chain:
            tr = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            if tr is None:
                continue
            for z_i, (ln, el, bx) in enumerate(_iter_tree_world(tr)):
                if not is_sl and el.find(f".//{{{P_NS}}}ph") is not None:
                    continue
                if bx[2] * bx[3] >= 0.65 * slide_area:
                    tx_chk = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip() if ln == "sp" else ""
                    if not tx_chk:
                        if ln == "sp":
                            c_sp = _resolve_sp_fill(el, scheme, rm_c, pkg.parts)
                            if c_sp and c_sp[1] >= 0.45:
                                eff_bg = composite_over_hex(c_sp[0], eff_bg, c_sp[1])
                        elif ln == "pic":
                            bf = el.find(f".//{{{A_NS}}}blip")
                            mp = rm_c.get(bf.get(f"{{{R_NS}}}embed", ""), "") if bf is not None else ""
                            if mp and mp in pkg.parts:
                                try:
                                    with Image.open(io.BytesIO(pkg.parts[mp])) as im:
                                        arr = np.asarray(im.convert("RGBA").resize((32, 18)), dtype=np.float32)
                                        a_m = float(arr[..., 3].mean() / 255.0)
                                        vis = arr[..., 3] >= 32
                                        if a_m >= 0.45 and vis.any():
                                            rm_v = round(float(arr[..., 0][vis].mean()))
                                            gm_v = round(float(arr[..., 1][vis].mean()))
                                            bm_v = round(float(arr[..., 2][vis].mean()))
                                            eff_bg = composite_over_hex(f"{rm_v:02X}{gm_v:02X}{bm_v:02X}", eff_bg, a_m)
                                except Exception:
                                    pass
                if is_sl:
                    if ln == "sp":
                        txt_s = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                        if txt_s:
                            text_shapes_sl.append((z_i, el, bx, txt_s))
                    elif ln == "graphicFrame":
                        if el.find(f".//{{{A_NS}}}tbl") is not None or el.find(f".//{{{C_NS}}}chart") is not None:
                            has_tbl_or_chart = True
                    elif ln == "pic" and 1200.0 <= (bx[2] * bx[3]) < 0.58 * slide_area:
                        mid_pics += 1

        lums_by_slide[idx] = _hex_lum(eff_bg)
        if not scene_map.get(idx):
            if idx == 1:
                scene_map[idx] = "cover"
            elif idx == total_slides and total_slides >= 4:
                scene_map[idx] = "closing"
            elif not has_tbl_or_chart and any(_TOC_BANNER_RE.match(re.sub(r"\s+", "", t)) for _, _, _, t in text_shapes_sl):
                scene_map[idx] = "toc"
            elif (
                1 < idx < total_slides
                and not has_tbl_or_chart
                and mid_pics < 3
                and 1 <= len(text_shapes_sl) <= 6
                and _extract_divider_chapter_num(text_shapes_sl, sh_pt, sw_pt) is not None
            ):
                scene_map[idx] = "section_divider"

    has_dnr = any(re.search(r"(?:^|/)dnr\d+_", k) is not None for k in pkg.parts)
    single_master_ooxml = (not has_dnr) and len(masters_seen) <= 1
    return lums_by_slide, scene_map, single_master_ooxml


def _is_exempt_structural_polarity_slide(
    slide_no: int,
    *,
    target_scene: str,
    slide_meta: dict[str, Any] | None,
    anchor_deck_name: str,
    unique_deck_count: int,
    has_contract_scenes: bool,
    single_master_ooxml: bool,
    divider_lums: list[float],
    verified_invisible_slides: set[int],
) -> bool:
    """Return True if `slide_no` is an intentional structural transition slide exempt from polarity bomb caps."""
    if target_scene not in _TRANSITION_SCENES:
        return False
    if slide_no in verified_invisible_slides:
        return False

    s_deck = str((slide_meta or {}).get("deck_name") or "").strip()
    s_role = str((slide_meta or {}).get("source_role") or "").strip()
    cond_single_or_anchor = (
        (has_contract_scenes and unique_deck_count <= 1)
        or (not has_contract_scenes and single_master_ooxml)
        or (bool(s_deck) and bool(anchor_deck_name) and s_deck == anchor_deck_name)
        or s_role in ("anchor", "anchor_adapt", "anchor_synth")
    )
    cond_consistent_dividers = (
        target_scene == "section_divider"
        and len(divider_lums) >= 1
        and (max(divider_lums) - min(divider_lums)) <= 0.14
    )
    return bool(cond_single_or_anchor or cond_consistent_dividers)


def _detect_ooxml_polarity_outliers(
    pkg: Package,
    *,
    contract: dict[str, Any] | None = None,
    verified_invisible_slides: set[int] | None = None,
    default_bg: str = "FFFFFF",
) -> list[dict[str, Any]]:
    """Detect accidental cross-donor polarity mismatches on content slides or broken unreadable white-outs."""
    slides = pkg.slides()
    if len(slides) < 4:
        return []
    lums_map, scene_map, single_master_ooxml = _resolve_ooxml_slide_lums_and_scenes(
        pkg,
        contract=contract,
        default_bg=default_bg,
    )
    slide_scenes_list = (contract.get("slide_scenes") if isinstance(contract, dict) else None) or []
    has_contract_scenes = bool(slide_scenes_list)
    meta_by_no = {
        int(it["slide"]): it
        for it in slide_scenes_list
        if isinstance(it, dict) and "slide" in it
    }
    anchor_deck_name, unique_deck_count = _extract_anchor_deck_name(slide_scenes_list, contract)
    divider_lums = [lv for s_no, lv in lums_map.items() if scene_map.get(s_no) == "section_divider"]
    inv_set = verified_invisible_slides or set()

    inner = [(s_no, lv) for s_no, lv in sorted(lums_map.items()) if s_no not in (1, len(slides))]
    content_inner = [(s_no, lv) for s_no, lv in inner if scene_map.get(s_no, "") not in _TRANSITION_SCENES]
    baseline = content_inner if len(content_inner) >= 3 else inner
    if len(baseline) < 3:
        return []
    med = float(np.median([lv for _, lv in baseline]))
    outliers: list[dict[str, Any]] = []
    if med <= 0.30 or med >= 0.70:
        for s_no, lv in inner:
            if abs(lv - med) < 0.44:
                continue
            if _is_exempt_structural_polarity_slide(
                s_no,
                target_scene=scene_map.get(s_no, ""),
                slide_meta=meta_by_no.get(s_no),
                anchor_deck_name=anchor_deck_name,
                unique_deck_count=unique_deck_count,
                has_contract_scenes=has_contract_scenes,
                single_master_ooxml=single_master_ooxml,
                divider_lums=divider_lums,
                verified_invisible_slides=inv_set,
            ):
                continue
            outliers.append({
                "slide": s_no,
                "slide_lum": round(lv, 3),
                "deck_inner_median_lum": round(med, 3),
            })
    return outliers


def _inspect_baked_brand_stroke_bitmap(blob: bytes) -> tuple[bool, float, float, float]:
    """Detect high-contrast embedded text/calligraphy/brand logo stroke edges inside a raster bitmap."""
    try:
        with Image.open(io.BytesIO(blob)) as im:
            rgba = im.convert("RGBA")
            orig_w, orig_h = rgba.size
            if orig_w < 24 or orig_h < 14:
                return (False, 0.0, 0.0, 0.0)
            scale = min(1.0, 240.0 / float(max(orig_w, orig_h)))
            tw = max(16, int(round(orig_w * scale)))
            th = max(12, int(round(orig_h * scale)))
            arr = np.asarray(rgba.resize((tw, th), Image.Resampling.BILINEAR), dtype=np.float32)
    except Exception:
        return (False, 0.0, 0.0, 0.0)

    alpha = arr[..., 3:4] / 255.0
    if float(alpha.mean()) < 0.035:
        return (False, 0.0, 0.0, 0.0)
    rgb = arr[..., :3]

    best_grad = 0.0
    best_sharp_frac = 0.0
    best_stroke_peaks = 0.0
    for bg_rgb in ((16.0, 24.0, 40.0), (248.0, 250.0, 252.0)):
        bg_arr = np.array(bg_rgb, dtype=np.float32).reshape((1, 1, 3))
        comp = rgb * alpha + bg_arr * (1.0 - alpha)
        lum = 0.2126 * comp[..., 0] + 0.7152 * comp[..., 1] + 0.0722 * comp[..., 2]
        dx = np.abs(np.diff(lum, axis=1))
        dy = np.abs(np.diff(lum, axis=0))
        grad_m = float(0.5 * (dx.mean() + dy.mean()))
        sharp_f = float(((dx[:-1, :] >= 28.0) | (dy[:, :-1] >= 28.0)).mean())
        row_peaks = float(np.percentile((dx >= 30.0).sum(axis=1), 90)) if dx.size else 0.0
        col_peaks = float(np.percentile((dy >= 30.0).sum(axis=0), 90)) if dy.size else 0.0
        peaks = max(row_peaks, col_peaks)
        if sharp_f * peaks > best_sharp_frac * best_stroke_peaks:
            best_grad = grad_m
            best_sharp_frac = sharp_f
            best_stroke_peaks = peaks

    is_baked = bool(best_sharp_frac >= 0.035 and best_stroke_peaks >= 6.0 and best_grad >= 3.2)
    return (is_baked, round(best_grad, 2), round(best_sharp_frac, 4), round(best_stroke_peaks, 1))


def _detect_unreplaced_template_brand_bitmaps(
    pkg: Package,
    *,
    contract: dict[str, Any] | None = None,
    spec_obj: dict[str, Any] | None = None,
    is_custom_user_template: bool = False,
    omitted_pic_slides: set[int] | None = None,
) -> list[dict[str, Any]]:
    """Detect unreplaced template foreground/hero brand or baked slogan bitmaps (`area >= 3%`) on cover/closing."""
    if is_custom_user_template:
        return []
    from ..rewriter.slot_contract import _iter_tree_world

    EMU_PT = 12700.0
    sw_pt, sh_pt = 960.0, 540.0
    if "ppt/presentation.xml" in pkg.parts:
        pres = pkg.xml("ppt/presentation.xml")
        sld_sz = pres.find(P + "sldSz")
        if sld_sz is not None:
            if (sld_sz.get("cx") or "").isdigit():
                sw_pt = int(sld_sz.get("cx", "12192000")) / EMU_PT
            if (sld_sz.get("cy") or "").isdigit():
                sh_pt = int(sld_sz.get("cy", "6858000")) / EMU_PT
    slide_area = max(1.0, sw_pt * sh_pt)

    slides = pkg.slides()
    total_slides = len(slides)
    if total_slides == 0:
        return []

    scene_map = {
        int(it["slide"]): str(it.get("target_scene") or "")
        for it in ((contract.get("slide_scenes") if isinstance(contract, dict) else None) or [])
        if isinstance(it, dict) and "slide" in it
    }
    contract_pics_by_slide: dict[int, list[dict[str, Any]]] = {}
    if isinstance(contract, dict) and isinstance(contract.get("slides"), list):
        for c_sl in contract["slides"]:
            if isinstance(c_sl, dict) and "slide" in c_sl:
                contract_pics_by_slide[int(c_sl["slide"])] = list(c_sl.get("replaceable_pics") or [])

    # Pre-scan repeated identical media positions across slides so recurring master ornaments aren't misflagged
    media_pos_slides: dict[tuple[str, int, int, int, int], set[int]] = {}
    per_slide_pics: dict[int, list[dict[str, Any]]] = {}
    for s_no, sp in enumerate(slides, start=1):
        rt = pkg.xml(sp)
        rm = {r["id"]: r["resolved"] for r in pkg.relationships(sp) if not r["external"]}
        tr = rt.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if tr is None:
            continue
        for ln, el, bx in _iter_tree_world(tr):
            if ln == "sp":
                tx = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                if tx or el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill/{{{A_NS}}}blip") is None:
                    continue
            elif ln != "pic":
                continue
            blip = el.find(".//a:blip", NS)
            if blip is None:
                continue
            if blip.find(f".//{{{_ASVG_NS}}}svgBlip") is not None:
                continue
            bf_node = el.find(f"{{{P_NS}}}blipFill")
            if bf_node is None:
                bf_node = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill")
            if bf_node is not None and bf_node.find(f"{{{A_NS}}}tile") is not None:
                continue
            mp = rm.get(blip.get(f"{{{R_NS}}}embed", ""), "")
            if not mp or mp not in pkg.parts:
                continue
            nv = el.find(f".//{{{P_NS}}}cNvPr")
            nm_low = ((nv.get("name") or "") if nv is not None else "").lower()
            amf = blip.find(f"{{{A_NS}}}alphaModFix")
            amf_mul = (int(amf.get("amt", "100000")) / 100000.0) if (amf is not None and (amf.get("amt") or "").isdigit()) else 1.0
            pos_key = (mp, round(bx[0] / 12.0), round(bx[1] / 12.0), round(bx[2] / 12.0), round(bx[3] / 12.0))
            media_pos_slides.setdefault(pos_key, set()).add(s_no)
            per_slide_pics.setdefault(s_no, []).append({
                "media_part": mp,
                "name_low": nm_low,
                "box_pt": bx,
                "amf_mul": amf_mul,
                "pos_key": pos_key,
            })

    hits: list[dict[str, Any]] = []
    omitted_set = omitted_pic_slides or set()
    for s_no, pic_list in sorted(per_slide_pics.items()):
        sc = scene_map.get(s_no, "")
        is_bookend = (s_no == 1) or (total_slides >= 2 and s_no == total_slides) or sc in ("cover", "closing")
        c_pics = contract_pics_by_slide.get(s_no) or []
        if not is_bookend and (s_no in omitted_set or not c_pics):
            continue

        for prec in pic_list:
            mp = prec["media_part"]
            mp_low = mp.lower()
            nm_low = prec["name_low"]
            if "openppt_rw_" in mp_low or nm_low.startswith(_ENGINE_ASSET_PREFIXES) or _is_engine_media(mp_low):
                continue
            if any(tok in mp_low for tok in ("user_emblem_", "useremblem", "openppt_", "pedestal", "hud_flare", "chflr_", "chhdr_", "chped_", "charr_")):
                continue
            if len(media_pos_slides.get(prec["pos_key"], set())) >= 3:
                continue

            x, y, w, h = prec["box_pt"]
            ix0, iy0 = max(0.0, x), max(0.0, y)
            ix1, iy1 = min(sw_pt, x + w), min(sh_pt, y + h)
            canvas_area = max(0.0, ix1 - ix0) * max(0.0, iy1 - iy0)
            area_frac = canvas_area / slide_area
            if area_frac < 0.03 or area_frac >= 0.65:
                continue
            if min(w, h) < 22.0:
                continue
            if w >= 0.88 * sw_pt and h <= 0.18 * sh_pt and (y <= 12.0 or (y + h) >= sh_pt - 12.0):
                continue

            # If contract recorded replaceable_pics for this slide, verify whether this slot was replaced or exposed
            matched_cpic: dict[str, Any] | None = None
            for cp in c_pics:
                cbx = cp.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
                if len(cbx) == 4 and _rect_inter_area((x, y, w, h), (float(cbx[0]), float(cbx[1]), float(cbx[2]), float(cbx[3]))) >= 0.55 * max(
                    1.0, min(w * h, float(cbx[2]) * float(cbx[3]))
                ):
                    matched_cpic = cp
                    break
            if matched_cpic is not None:
                c_role = str(matched_cpic.get("role") or "")
                if c_role and c_role not in ("content_photo", "brand_or_badge"):
                    continue
                sl_sp_keep = ((spec_obj or {}).get("slides") or {}).get(str(s_no)) if isinstance(spec_obj, dict) else None
                keep_set = {str(x) for x in ((sl_sp_keep or {}).get("keep_pics") or [])} if isinstance(sl_sp_keep, dict) else set()
                if str(matched_cpic.get("pic_idx")) in keep_set:
                    continue
                orig_mp = str(matched_cpic.get("media_part") or "")
                if orig_mp and orig_mp != mp:
                    continue
            elif not is_bookend or sc == "toc":
                continue

            blob = pkg.parts.get(mp)
            if not blob:
                continue
            a_mean, _a_frac, _hard_vis, _grad_vis, _corner_a = _inspect_logo_bitmap_detail(blob)
            if (a_mean * prec["amf_mul"]) < 0.28:
                continue

            is_baked, grad_m, sharp_f, stroke_peaks = _inspect_baked_brand_stroke_bitmap(blob)
            if is_baked:
                hits.append({
                    "slide": s_no,
                    "scene": sc or ("cover" if s_no == 1 else ("closing" if s_no == total_slides else "content")),
                    "media": mp,
                    "area_pct": round(area_frac * 100.0, 1),
                    "grad_mean": grad_m,
                    "sharp_edge_frac": sharp_f,
                    "stroke_peaks": stroke_peaks,
                    "box_pt": [round(v, 1) for v in (x, y, w, h)],
                })
                break
    return hits


def _detect_crushed_content_pics_and_nav_collisions(
    pkg: Package,
    *,
    contract: dict[str, Any] | None = None,
    is_custom_user_template: bool = False,
) -> list[dict[str, Any]]:
    """Detect crushed/narrow-strip content `<p:pic>` frames (`-0.6`) and duplicate nav/header labels (`-0.4`)."""
    if is_custom_user_template:
        return []
    from ..rewriter.slot_contract import _iter_tree_world

    EMU_PT = 12700.0
    sw_pt, sh_pt = 960.0, 540.0
    if "ppt/presentation.xml" in pkg.parts:
        pres = pkg.xml("ppt/presentation.xml")
        sld_sz = pres.find(P + "sldSz")
        if sld_sz is not None:
            if (sld_sz.get("cx") or "").isdigit():
                sw_pt = int(sld_sz.get("cx", "12192000")) / EMU_PT
            if (sld_sz.get("cy") or "").isdigit():
                sh_pt = int(sld_sz.get("cy", "6858000")) / EMU_PT
    slide_area = max(1.0, sw_pt * sh_pt)

    slides = pkg.slides()
    total_slides = len(slides)
    scene_map = {
        int(it["slide"]): str(it.get("target_scene") or "")
        for it in ((contract.get("slide_scenes") if isinstance(contract, dict) else None) or [])
        if isinstance(it, dict) and "slide" in it
    }
    contract_content_pics: dict[int, list[dict[str, Any]]] = {}
    contract_pics_by_name: dict[int, dict[str, list[dict[str, Any]]]] = {}
    if isinstance(contract, dict) and isinstance(contract.get("slides"), list):
        for c_sl in contract["slides"]:
            if isinstance(c_sl, dict) and "slide" in c_sl:
                s_i = int(c_sl["slide"])
                contract_content_pics[s_i] = [
                    p for p in (c_sl.get("replaceable_pics") or []) if isinstance(p, dict) and p.get("role") == "content_photo"
                ]
                for p in c_sl.get("replaceable_pics") or []:
                    if isinstance(p, dict) and p.get("shape_name") and len(p.get("box_pt") or []) == 4:
                        contract_pics_by_name.setdefault(s_i, {}).setdefault(str(p["shape_name"]), []).append(p)

    from ..rewriter.slot_contract import placeholder_boxes_for_slide

    media_pos_slides: dict[tuple[str, int, int, int, int], set[int]] = {}
    for s_no, sp in enumerate(slides, start=1):
        rt = pkg.xml(sp)
        rm = {r["id"]: r["resolved"] for r in pkg.relationships(sp) if not r["external"]}
        tr = rt.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if tr is None:
            continue
        for ln, el, bx in _iter_tree_world(tr, ph_boxes=placeholder_boxes_for_slide(pkg.parts, sp)):
            if ln == "pic":
                blip = el.find(".//a:blip", NS)
                mp = rm.get(blip.get(f"{{{R_NS}}}embed", ""), "") if blip is not None else ""
                if mp:
                    pos_key =(mp, round(bx[0] / 10.0), round(bx[1] / 10.0), round(bx[2] / 10.0), round(bx[3] / 10.0))
                    media_pos_slides.setdefault(pos_key, set()).add(s_no)

    defects: list[dict[str, Any]] = []
    for s_no, sp in enumerate(slides, start=1):
        rt_s = pkg.xml(sp)
        rm_s = {r["id"]: r["resolved"] for r in pkg.relationships(sp) if not r["external"]}
        sc = scene_map.get(s_no, "")

        # 1) Crushed or narrow-strip content/paper figures
        tr_s = rt_s.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if tr_s is not None:
            c_req = contract_content_pics.get(s_no) or []
            for ln, el, bx in _iter_tree_world(tr_s, ph_boxes=placeholder_boxes_for_slide(pkg.parts, sp)):
                if ln != "pic":
                    continue
                x, y, w, h = bx
                if w <= 2.0 or h <= 2.0:
                    continue
                blip = el.find(".//a:blip", NS)
                if blip is None or blip.find(f".//{{{_ASVG_NS}}}svgBlip") is not None:
                    continue
                bf_node = el.find(f"{{{P_NS}}}blipFill")
                if bf_node is not None and bf_node.find(f"{{{A_NS}}}tile") is not None:
                    continue
                mp = rm_s.get(blip.get(f"{{{R_NS}}}embed", ""), "")
                if not mp or mp not in pkg.parts:
                    continue
                mp_low = mp.lower()
                nv = el.find(f".//{{{P_NS}}}cNvPr")
                nm_raw = (nv.get("name") or "") if nv is not None else ""
                nm_low = nm_raw.lower()
                if nm_low.startswith(_ENGINE_ASSET_PREFIXES) or _is_engine_media(mp_low) or any(
                    tok in mp_low for tok in ("user_emblem_", "useremblem", "openppt_backdrop", "openppt_chart_", "pedestal", "hud_flare", "chflr_", "chhdr_", "chped_", "charr_")
                ):
                    continue
                ix0, iy0 = max(0.0, x), max(0.0, y)
                ix1, iy1 = min(sw_pt, x + w), min(sh_pt, y + h)
                c_area = max(0.0, ix1 - ix0) * max(0.0, iy1 - iy0)
                if c_area >= 0.58 * slide_area or (w >= 0.88 * sw_pt and h >= 0.78 * sh_pt):
                    continue

                is_rw = "openppt_rw_" in mp_low
                # The contract entry of this very picture (same shape name, box centre within 40 pt) says what it is:
                # a glow strip lying inside a content photo's box is still a glow strip (r1_saas S02). Without a named
                # entry, a content-photo box counts when the two boxes mostly coincide (by the larger of the two).
                own_entries = [
                    cp for cp in (contract_pics_by_name.get(s_no) or {}).get(nm_raw, [])
                    if abs(float(cp["box_pt"][0]) + float(cp["box_pt"][2]) / 2.0 - (x + w / 2.0)) <= 40.0
                    and abs(float(cp["box_pt"][1]) + float(cp["box_pt"][3]) / 2.0 - (y + h / 2.0)) <= 40.0
                ]
                if own_entries:
                    is_contract_photo = any(cp.get("role") == "content_photo" for cp in own_entries)
                else:
                    is_contract_photo = any(
                        len(cp.get("box_pt") or []) == 4
                        and _rect_inter_area(
                            (x, y, w, h),
                            (float(cp["box_pt"][0]), float(cp["box_pt"][1]), float(cp["box_pt"][2]), float(cp["box_pt"][3])),
                        )
                        >= 0.55 * max(1.0, max(w * h, float(cp["box_pt"][2]) * float(cp["box_pt"][3])))
                        for cp in c_req
                    )

                pos_key = (mp, round(x / 10.0), round(y / 10.0), round(w / 10.0), round(h / 10.0))
                # Always skip full-width or full-height edge decorative ribbons/stage pedestals (e.g. 960x164pt cover bottom 3D stage floor)
                if (
                    w >= 0.68 * sw_pt
                    and h <= 0.42 * sh_pt
                    and (y <= 0.18 * sh_pt or y + h >= 0.80 * sh_pt)
                ) or (
                    h >= 0.65 * sh_pt and w <= 72.0
                ):
                    continue
                if not is_rw and not is_contract_photo:
                    if len(media_pos_slides.get(pos_key, set())) >= 3:
                        continue
                    if (y <= 38.0 and h <= 44.0) or (y + h >= sh_pt - 38.0 and h <= 44.0):
                        continue
                    if x <= 15.0 and h >= 0.65 * sh_pt:
                        continue
                    if max(w, h) < 75.0 or (w * h) < 1600.0:
                        continue

                try:
                    with Image.open(io.BytesIO(pkg.parts[mp])) as im:
                        px_w, px_h = im.size
                        has_alpha = im.mode in ("RGBA", "LA", "PA") or ("transparency" in im.info)
                        rgba_s = np.asarray(im.convert("RGBA").resize((48, 48), Image.Resampling.BILINEAR), dtype=np.float32)
                        alpha_frac = float((rgba_s[..., 3] < 240).mean()) if has_alpha else 0.0
                        gray_s = 0.2126 * rgba_s[..., 0] + 0.7152 * rgba_s[..., 1] + 0.0722 * rgba_s[..., 2]
                        gray_std = float(gray_s.std())
                        grad_vis = float(0.5 * (np.abs(np.diff(gray_s, axis=1)).mean() + np.abs(np.diff(gray_s, axis=0)).mean()))
                except Exception:
                    continue

                img_ar = px_w / float(max(1, px_h))
                # Always skip full-width or full-height edge decorative ribbons/stage pedestals (e.g. 960x164pt cover bottom 3D stage floor)
                if (
                    w >= 0.68 * sw_pt
                    and h <= 0.42 * sh_pt
                    and (y <= 0.18 * sh_pt or y + h >= 0.80 * sh_pt)
                ) or (
                    h >= 0.65 * sh_pt and w <= 72.0
                ):
                    continue
                if not is_rw and not is_contract_photo:
                    # Ensure standalone candidate is a genuine 2D figure/photo rather than a 1D decorative bar or cutout icon
                    if px_w < 140 or px_h < 100 or not (0.48 <= img_ar <= 3.6):
                        continue
                    if alpha_frac >= 0.40 or gray_std < 10.0 or grad_vis < 2.5:
                        continue

                box_ar = w / max(1.0, h)
                is_crushed_dim = min(w, h) < 45.0 and max(w, h) >= 85.0
                is_narrow_strip = (box_ar < 0.42 or box_ar > 4.2) and max(w, h) >= 75.0
                ar_mismatch = max(img_ar / max(0.05, box_ar), box_ar / max(0.05, img_ar))
                has_crop_rect = (
                    bf_node is not None
                    and bf_node.find(f"{{{A_NS}}}srcRect") is not None
                    and any(bf_node.find(f"{{{A_NS}}}srcRect").get(k, "0") not in ("0", "") for k in ("l", "t", "r", "b"))  # type: ignore[union-attr]
                )
                is_severe_ar_crush = (not has_crop_rect) and ar_mismatch >= 2.8 and (box_ar < 0.52 or box_ar > 3.5)
                if not is_rw and not has_crop_rect and ar_mismatch <= 1.12:
                    continue  # the template's own picture drawn at its own proportions: a designed strip, not a squash

                if is_crushed_dim or is_narrow_strip or is_severe_ar_crush:
                    defects.append({
                        "slide": s_no,
                        "dim": "visual_data_craft",
                        "pts": 0.6,
                        "extreme": bool(is_crushed_dim or is_narrow_strip),
                        "code": "crushed_or_distorted_content_pic",
                        "detail": (
                            f"第 {s_no} 页内容配图框长宽比或尺寸严重挤压 "
                            f"({w:.0f}x{h:.0f}pt, 框比例={box_ar:.2f}, 原图比例={img_ar:.2f})"
                        ),
                        "action": f"S{s_no:02d}: 调整图槽尺寸或运行 openppt swap-slide --slide {s_no} 换用宽幅配图版式，避免论文图/实景图被压成细条",
                    })

        # 2) Repeated identical nav/header text collision on the same inner content slide
        if 1 < s_no < total_slides and sc not in _TRANSITION_SCENES:
            lay_p = next((r["resolved"] for r in pkg.relationships(sp) if not r["external"] and r["type"] == _REL_LAYOUT), None)
            mas_p = (
                next((r["resolved"] for r in pkg.relationships(lay_p) if not r["external"] and r["type"] == _REL_MASTER), None)
                if (lay_p and lay_p in pkg.parts)
                else None
            )
            rt_l = pkg.xml(lay_p) if (lay_p and lay_p in pkg.parts) else None
            rt_m = pkg.xml(mas_p) if (mas_p and mas_p in pkg.parts) else None
            sl_show = (rt_s.get("showMasterSp") or "1").lower() not in ("0", "false")
            lay_show = (rt_l.get("showMasterSp") or "1").lower() not in ("0", "false") if rt_l is not None else True

            roots_nav: list[tuple[bool, ET._Element]] = []
            if rt_m is not None and sl_show and lay_show:
                roots_nav.append((False, rt_m))
            if rt_l is not None and sl_show:
                roots_nav.append((False, rt_l))
            roots_nav.append((True, rt_s))

            nav_header_labels: list[tuple[str, str, float, float, bool]] = []
            for is_sl, rt_c in roots_nav:
                tr_c = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
                if tr_c is None:
                    continue
                for ln, el, bx in _iter_tree_world(tr_c):
                    if ln != "sp":
                        continue
                    if not is_sl and el.find(f".//{{{P_NS}}}ph") is not None:
                        continue
                    x, y, w, h = bx
                    if w <= 2.0 or h <= 2.0 or y >= sh_pt - 48.0:
                        continue
                    in_top_hdr = y <= 105.0
                    in_left_nav = x <= 155.0 and (x + w) <= 210.0
                    if not (in_top_hdr or in_left_nav):
                        continue
                    raw_txt = re.sub(r"\s+", " ", "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t"))).strip()
                    if not raw_txt or _PURE_ORDINAL_LABEL_RE.fullmatch(raw_txt):
                        continue
                    clean_lbl = re.sub(r"\s+", "", _clean_chapter_title_text(raw_txt))
                    if not (2 <= len(clean_lbl) <= 12) or clean_lbl.isdigit():
                        continue
                    nav_header_labels.append((clean_lbl.lower(), raw_txt, x + w * 0.5, y + h * 0.5, in_top_hdr))

            dup_hit_lbl: str | None = None
            for i_a in range(len(nav_header_labels)):
                la, raw_a, cxa, cya, top_a = nav_header_labels[i_a]
                for i_b in range(i_a + 1, len(nav_header_labels)):
                    lb, _raw_b, cxb, cyb, top_b = nav_header_labels[i_b]
                    if la != lb:
                        continue
                    if not (top_a or top_b):
                        # Two items both inside the left sidebar stack with identical tab text is also a nav collision
                        pass
                    dist = float(np.hypot(cxa - cxb, cya - cyb))
                    if dist >= 28.0:
                        dup_hit_lbl = raw_a
                        break
                if dup_hit_lbl is not None:
                    break

            if dup_hit_lbl is not None:
                defects.append({
                    "slide": s_no,
                    "dim": "typography_collision",
                    "pts": 0.4,
                    "extreme": False,
                    "code": "duplicate_nav_header_text",
                    "detail": f"第 {s_no} 页导航栏与页眉区域重复出现相同标签文本「{dup_hit_lbl[:16]}」",
                    "action": f"S{s_no:02d}: 将页眉标题改写为具体信息论断标题，避免与侧栏/顶栏章节导航标签机械重复",
                })

    return defects


def _inspect_logo_bitmap_detail(blob: bytes) -> tuple[float, float, float, float, float]:
    """Return `(alpha_mean, alpha_frac, hard_of_vis, grad_vis, corner_alpha_mean)` for a raster media blob."""
    try:
        with Image.open(io.BytesIO(blob)) as im:
            rgba = im.convert("RGBA")
            tw = min(96, max(4, rgba.width))
            th = min(96, max(4, rgba.height))
            arr = np.asarray(rgba.resize((tw, th), Image.Resampling.BILINEAR), dtype=np.float32)
            a_ch = arr[..., 3]
            rgb = arr[..., :3]
            has_a = im.mode in ("RGBA", "LA", "PA") or ("transparency" in im.info)
            alpha_mean = float(a_ch.mean() / 255.0) if has_a else 1.0
            alpha_frac = float((a_ch < 240).mean()) if has_a else 0.0
            vis = a_ch >= 28
            hard_of_vis = float((a_ch[vis] >= 210).mean()) if (has_a and vis.any()) else (1.0 if not has_a else 0.0)
            gx = np.abs(np.diff(rgb, axis=1))
            gy = np.abs(np.diff(rgb, axis=0))
            vm_x = (a_ch[:, :-1] >= 20) & (a_ch[:, 1:] >= 20)
            vm_y = (a_ch[:-1, :] >= 20) & (a_ch[1:, :] >= 20)
            grad_vis = float(
                0.5 * ((gx[vm_x].mean() if vm_x.any() else 0.0) + (gy[vm_y].mean() if vm_y.any() else 0.0))
            )
            c_sz = max(1, min(tw, th) // 10)
            corners = np.concatenate([
                a_ch[:c_sz, :c_sz].reshape(-1),
                a_ch[:c_sz, -c_sz:].reshape(-1),
                a_ch[-c_sz:, :c_sz].reshape(-1),
                a_ch[-c_sz:, -c_sz:].reshape(-1),
            ])
            corner_a = float(corners.mean() / 255.0) if has_a else 1.0
            return (alpha_mean, alpha_frac, hard_of_vis, grad_vis, corner_a)
    except Exception:
        return (1.0, 0.0, 0.0, 0.0, 1.0)


def _detect_persistent_corner_logo_bleed(
    pkg: Package,
    *,
    is_custom_user_template: bool = False,
) -> list[dict[str, Any]]:
    """Detect unscrubbed donor corner/top-bar emblems, vector crests, seal watermarks, and vendor/competition branding."""
    if is_custom_user_template:
        return []
    from ..rewriter.slot_contract import _iter_tree_world, _xfrm_box_pt

    EMU_PT = 12700.0
    sw_pt, sh_pt = 960.0, 540.0
    if "ppt/presentation.xml" in pkg.parts:
        pres = pkg.xml("ppt/presentation.xml")
        sld_sz = pres.find(P + "sldSz")
        if sld_sz is not None:
            if (sld_sz.get("cx") or "").isdigit():
                sw_pt = int(sld_sz.get("cx", "12192000")) / EMU_PT
            if (sld_sz.get("cy") or "").isdigit():
                sh_pt = int(sld_sz.get("cy", "6858000")) / EMU_PT

    slides = pkg.slides()
    total_slides = len(slides)
    digest_slides: dict[str, set[int]] = {}
    master_hits: list[str] = []
    single_emblem_hits: list[dict[str, Any]] = []

    referenced_aux: set[str] = set()
    for sp in slides:
        for r in pkg.relationships(sp):
            if not r["external"] and r["type"] == _REL_LAYOUT and r["resolved"] in pkg.parts:
                lay_p = r["resolved"]
                referenced_aux.add(lay_p)
                for rl in pkg.relationships(lay_p):
                    if not rl["external"] and rl["type"] == _REL_MASTER and rl["resolved"] in pkg.parts:
                        referenced_aux.add(rl["resolved"])

    def _is_engine_or_user_emblem(nm_low: str, mp_low: str) -> bool:
        if nm_low.startswith(_ENGINE_ASSET_PREFIXES) or _is_engine_media(mp_low):
            return True
        return any(tok in mp_low for tok in ("user_emblem_", "useremblem", "openppt_", "pedestal", "hud_flare", "chflr_", "chhdr_", "chped_", "charr_"))

    def _scan_part(part_name: str, slide_idx: int | None) -> None:
        root = pkg.xml(part_name)
        rel_map = {r["id"]: r["resolved"] for r in pkg.relationships(part_name) if not r["external"]}
        sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            return
        is_bookend = slide_idx is not None and (slide_idx == 1 or slide_idx == total_slides)

        # 1) Top-level vector crest groups (<p:grpSp> / <p:sp>) in full-width top band (y <= 96pt, 16<=w<=260pt, 16<=h<=76pt)
        for ch in sp_tree:
            ln_top = ch.tag.split("}")[-1]
            if ln_top in ("nvGrpSpPr", "grpSpPr", "extLst"):
                continue
            bx_top = _xfrm_box_pt(ch)
            tx_top, ty_top, tw_top, th_top = bx_top
            if tw_top <= 0.0 or th_top <= 0.0:
                continue
            nv_top = ch.find(f".//{{{P_NS}}}cNvPr")
            nm_top = ((nv_top.get("name") or "") if nv_top is not None else "").lower()
            if nm_top.startswith(_ENGINE_ASSET_PREFIXES):
                continue
            txt_top = "".join(t.text or "" for t in ch.findall(f".//{{{A_NS}}}t")).strip()
            in_top_emblem_band = ty_top <= 96.0 and 16.0 <= tw_top <= 265.0 and 16.0 <= th_top <= 78.0
            if (is_bookend or slide_idx is None) and in_top_emblem_band and not txt_top and ln_top in ("grpSp", "sp"):
                if len(ch.findall(f".//{{{P_NS}}}pic")) == 0:
                    mv_cnt = len(ch.findall(f".//{{{A_NS}}}moveTo"))
                    seg_cnt = len(ch.findall(f".//{{{A_NS}}}lnTo")) + len(ch.findall(f".//{{{A_NS}}}cubicBezTo"))
                    if mv_cnt >= 25 and seg_cnt >= 100:
                        single_emblem_hits.append({
                            "source": "top_band_vector_crest",
                            "slide": slide_idx,
                            "part": part_name,
                            "box_pt": list(bx_top),
                            "paths": mv_cnt,
                        })

        # 2) World-coordinate scan for text brand/institution leaks, top-band/corner emblem bitmaps & large seal watermarks
        for ln, el, bx in _iter_tree_world(sp_tree):
            x, y, w, h = bx
            if w <= 1.0 or h <= 1.0:
                continue
            nv = el.find(f".//{{{P_NS}}}cNvPr")
            nm_low = ((nv.get("name") or "") if nv is not None else "").lower()

            if ln == "sp":
                if el.find(f".//{{{P_NS}}}ph") is not None and slide_idx is None:
                    continue
                txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                if txt:
                    m_exp = _EXPLICIT_DONOR_EMBLEM_TEXT_RE.search(txt)
                    in_top_or_corner_badge = (y <= 96.0 and h <= 82.0 and w <= 340.0) or (
                        is_bookend and y >= sh_pt - 92.0 and h <= 78.0 and w <= 300.0 and (x <= 240.0 or x >= sw_pt - 310.0)
                    )
                    m_inst = _TOP_BAND_INSTITUTION_TEXT_RE.search(txt) if in_top_or_corner_badge else None
                    hit_tok = (m_exp.group(0) if m_exp else (m_inst.group(0) if m_inst else "")).strip()
                    if hit_tok:
                        single_emblem_hits.append({
                            "source": "donor_emblem_or_brand_text",
                            "slide": slide_idx,
                            "token": hit_tok[:24],
                            "box_pt": list(bx),
                        })
                        continue
                if txt or el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill/{{{A_NS}}}blip") is None:
                    continue

            if ln in ("pic", "sp"):
                blip = el.find(".//a:blip", NS)
                if blip is None:
                    continue
                rid = blip.get(f"{{{R_NS}}}embed", "")
                mp = rel_map.get(rid, "")
                if not mp or _is_engine_or_user_emblem(nm_low, mp.lower()):
                    continue
                blob = pkg.parts.get(mp)
                if not blob:
                    continue
                amf = blip.find(f"{{{A_NS}}}alphaModFix")
                amf_mul = (int(amf.get("amt", "100000")) / 100000.0) if (amf is not None and (amf.get("amt") or "").isdigit()) else 1.0
                a_mean, a_frac, hard_vis, grad_vis, corner_a = _inspect_logo_bitmap_detail(blob)
                eff_a_mean = a_mean * amf_mul

                in_top_band = y <= 96.0 and 14.0 <= w <= 262.0 and 14.0 <= h <= 76.0 and (w / max(1.0, h)) <= 5.2
                in_corner = y <= 56.0 and 14.0 <= w <= 195.0 and 14.0 <= h <= 64.0 and (x <= 185.0 or x >= sw_pt - 215.0) and (w / max(1.0, h)) <= 4.5
                in_closing_corner = (
                    slide_idx == total_slides
                    and y >= sh_pt - 96.0
                    and 16.0 <= w <= 260.0
                    and 16.0 <= h <= 76.0
                    and (x <= 220.0 or x >= sw_pt - 280.0)
                    and (w / max(1.0, h)) <= 5.2
                )

                if in_corner or in_top_band:
                    dig = hashlib.sha1(blob).hexdigest()[:12]
                    if slide_idx is None and (in_corner or grad_vis >= 3.2):
                        master_hits.append(f"{part_name}:{mp}")
                    elif slide_idx is not None:
                        digest_slides.setdefault(dig, set()).add(slide_idx)

                # Single-slide cover/closing independent high-detail emblem bitmap in full-width top band or closing corner
                if is_bookend and (in_top_band or in_closing_corner):
                    is_cutout_crest = 0.12 <= a_frac <= 0.98 and hard_vis >= 0.15 and grad_vis >= 4.0
                    is_square_seal = 0.68 <= (w / max(1.0, h)) <= 1.48 and max(w, h) <= 92.0 and grad_vis >= 5.2
                    if is_cutout_crest or is_square_seal:
                        single_emblem_hits.append({
                            "source": "bookend_top_or_corner_emblem",
                            "slide": slide_idx,
                            "media": mp,
                            "box_pt": list(bx),
                        })
                        continue

                # Cover/closing giant faded circular seal watermark (e.g. Case 14 S08 Tsinghua seal 558x521, alpha_mean ~ 0.036)
                # Require crisp seal ring/glyph edges (grad_vis >= 2.6) so smooth spotlight beams (D018 S12) are not misflagged.
                if is_bookend and w >= 160.0 and h >= 160.0 and w < 0.82 * sw_pt and 0.75 <= (w / max(1.0, h)) <= 1.32:
                    if 0.005 <= eff_a_mean <= 0.38 and (corner_a * amf_mul) <= 0.03 and a_frac >= 0.50 and grad_vis >= 2.6:
                        single_emblem_hits.append({
                            "source": "faded_seal_watermark",
                            "slide": slide_idx,
                            "media": mp,
                            "box_pt": list(bx),
                            "alpha_mean": round(eff_a_mean, 3),
                        })

    for part in sorted(referenced_aux):
        _scan_part(part, None)
    for part in sorted(pkg.parts):
        if part not in referenced_aux and (part.startswith("ppt/slideMasters/") or part.startswith("ppt/slideLayouts/")) and part.endswith(".xml"):
            if not slides:
                _scan_part(part, None)
    for s_no, sp in enumerate(slides, start=1):
        _scan_part(sp, s_no)

    bleeds: list[dict[str, Any]] = []
    if master_hits:
        bleeds.append({"source": "master_or_layout", "items": master_hits[:4]})
    for dig, s_set in digest_slides.items():
        if len(s_set) >= max(3, total_slides // 2):
            bleeds.append({"source": "repeated_slide_corner_logo", "digest": dig, "slides": sorted(s_set)})
    if single_emblem_hits:
        bleeds.extend(single_emblem_hits[:6])
    return bleeds


def _detect_ooxml_navbar_and_master_inconsistency(
    pkg: Package,
    *,
    contract: dict[str, Any] | None = None,
    is_custom_user_template: bool = False,
) -> dict[str, Any]:
    """Inspect inner slides (2..N-1) for inconsistent left/top navigation bars and cross-master splicing."""
    if is_custom_user_template:
        return {"navbar_inconsistent": False, "referenced_inner_masters": []}

    from ..rewriter.slot_contract import _iter_tree_world

    EMU_PT = 12700.0
    sw_pt, sh_pt = 960.0, 540.0
    if "ppt/presentation.xml" in pkg.parts:
        pres = pkg.xml("ppt/presentation.xml")
        sld_sz = pres.find(P + "sldSz")
        if sld_sz is not None:
            if (sld_sz.get("cx") or "").isdigit():
                sw_pt = int(sld_sz.get("cx", "12192000")) / EMU_PT
            if (sld_sz.get("cy") or "").isdigit():
                sh_pt = int(sld_sz.get("cy", "6858000")) / EMU_PT

    slides = pkg.slides()
    total_slides = len(slides)
    if total_slides < 4:
        return {"navbar_inconsistent": False, "referenced_inner_masters": []}

    scene_map = {
        int(it["slide"]): str(it.get("target_scene") or "")
        for it in ((contract.get("slide_scenes") if isinstance(contract, dict) else None) or [])
        if isinstance(it, dict) and "slide" in it
    }

    inner_records: list[dict[str, Any]] = []
    inner_masters: list[str] = []

    for s_no in range(2, total_slides):
        sp = slides[s_no - 1]
        rt_s = pkg.xml(sp)
        lay_p: str | None = None
        mas_p: str | None = None
        for r in pkg.relationships(sp):
            if not r["external"] and r["type"] == _REL_LAYOUT:
                lay_p = r["resolved"]
                break
        if lay_p and lay_p in pkg.parts:
            for rl in pkg.relationships(lay_p):
                if not rl["external"] and rl["type"] == _REL_MASTER:
                    mas_p = rl["resolved"]
                    break
        if mas_p and mas_p not in inner_masters:
            inner_masters.append(mas_p)

        rt_l = pkg.xml(lay_p) if (lay_p and lay_p in pkg.parts) else None
        rt_m = pkg.xml(mas_p) if (mas_p and mas_p in pkg.parts) else None
        sl_show = (rt_s.get("showMasterSp") or "1").lower() not in ("0", "false")
        lay_show = (rt_l.get("showMasterSp") or "1").lower() not in ("0", "false") if rt_l is not None else True

        roots_to_scan: list[tuple[bool, ET._Element]] = []
        if rt_m is not None and sl_show and lay_show:
            roots_to_scan.append((False, rt_m))
        if rt_l is not None and sl_show:
            roots_to_scan.append((False, rt_l))
        roots_to_scan.append((True, rt_s))

        has_left_nav = False
        top_tab_xs: list[tuple[float, float]] = []
        slide_texts: list[str] = []
        for is_sl, rt_c in roots_to_scan:
            tr = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            if tr is None:
                continue
            for ln, el, bx in _iter_tree_world(tr):
                if not is_sl and el.find(f".//{{{P_NS}}}ph") is not None:
                    continue
                x, y, w, h = bx
                if -20.0 <= x <= 15.0 and 75.0 <= w <= 165.0 and h >= 0.65 * sh_pt:
                    if ln in ("pic", "grpSp"):
                        has_left_nav = True
                    elif ln == "sp":
                        has_vis_sp = (
                            el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}noFill") is None
                            or el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}ln/{{{A_NS}}}solidFill") is not None
                            or bool("".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip())
                        )
                        if has_vis_sp:
                            has_left_nav = True
                if ln == "sp":
                    t_s = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                    if t_s:
                        if is_sl:
                            slide_texts.append(t_s)
                        t_clean = re.sub(r"\s+", "", t_s)
                        if y <= 62.0 and h <= 44.0 and 24.0 <= w <= 165.0 and 2 <= len(t_clean) <= 8:
                            top_tab_xs.append((x + w * 0.5, y + h * 0.5))

        has_top_nav = False
        if len(top_tab_xs) >= 4:
            for _cx_ref, cy_ref in top_tab_xs:
                aligned = [cx for cx, cy in top_tab_xs if abs(cy - cy_ref) <= 10.0]
                if len(aligned) >= 4 and (max(aligned) - min(aligned)) >= 0.40 * sw_pt:
                    has_top_nav = True
                    break

        sc = scene_map.get(s_no, "")
        is_toc = (sc == "toc") or (
            s_no == 2
            and total_slides >= 5
            and any(_TOC_BANNER_RE.match(re.sub(r"\s+", "", t)) for t in slide_texts)
        )
        inner_records.append({
            "slide": s_no,
            "scene": sc,
            "is_toc": is_toc,
            "is_divider": sc == "section_divider",
            "has_left_nav": has_left_nav,
            "has_top_nav": has_top_nav,
        })

    non_toc_inner = [r for r in inner_records if not r["is_toc"]]
    check_pool = non_toc_inner if len(non_toc_inner) >= 2 else inner_records
    content_only = [r for r in check_pool if not r["is_divider"]]
    nav_pool = content_only if len(content_only) >= 2 else check_pool

    left_with = [r["slide"] for r in nav_pool if r["has_left_nav"]]
    left_without = [r["slide"] for r in nav_pool if not r["has_left_nav"]]
    if left_with and left_without:
        return {
            "navbar_inconsistent": True,
            "kind": "left_sidebar",
            "with_nav": left_with,
            "without_nav": left_without,
            "referenced_inner_masters": inner_masters,
        }

    top_with = [r["slide"] for r in nav_pool if r["has_top_nav"]]
    top_without = [r["slide"] for r in nav_pool if not r["has_top_nav"]]
    if top_with and top_without:
        return {
            "navbar_inconsistent": True,
            "kind": "top_navbar",
            "with_nav": top_with,
            "without_nav": top_without,
            "referenced_inner_masters": inner_masters,
        }

    return {
        "navbar_inconsistent": False,
        "referenced_inner_masters": inner_masters,
    }


_VALID_BI_SUFFIXES = {"对比", "占比", "配比", "同比", "环比", "评比", "类比", "之比", "性价比"}


def _detect_layout_symmetry_and_copy_defects(pkg: Package) -> list[dict[str, Any]]:
    """Detect broken txBox centering, severe 2-column vertical imbalance, and chopped 3-char headings."""
    EMU_PT = 12700.0
    sw_pt, sh_pt = 960.0, 540.0
    if "ppt/presentation.xml" in pkg.parts:
        pres = pkg.xml("ppt/presentation.xml")
        sld_sz = pres.find(P + "sldSz")
        if sld_sz is not None:
            if (sld_sz.get("cx") or "").isdigit():
                sw_pt = int(sld_sz.get("cx", "12192000")) / EMU_PT
            if (sld_sz.get("cy") or "").isdigit():
                sh_pt = int(sld_sz.get("cy", "6858000")) / EMU_PT
    slides = pkg.slides()
    total_slides = len(slides)
    defects: list[dict[str, Any]] = []

    for s_no, sp_part in enumerate(slides, start=1):
        root = pkg.xml(sp_part)
        sp_tree = root.find(".//" + P + "cSld/" + P + "spTree")
        if sp_tree is None:
            continue
        left_bottom = 0.0
        right_bottom = 0.0
        left_count = 0
        right_count = 0

        for ch in sp_tree:
            tag = ch.tag.split("}")[-1]
            if tag in ("nvGrpSpPr", "grpSpPr", "extLst"):
                continue
            xf = (
                ch.find(P + "grpSpPr/a:xfrm", NS)
                if tag == "grpSp"
                else (ch.find(P + "spPr/a:xfrm", NS) if ch.find(P + "spPr/a:xfrm", NS) is not None else ch.find(P + "xfrm", NS))
            )
            if xf is None:
                continue
            off = xf.find("a:off", NS)
            ext = xf.find("a:ext", NS)
            if off is None or ext is None:
                continue
            try:
                x = int(off.get("x", "0")) / EMU_PT
                y = int(off.get("y", "0")) / EMU_PT
                w = int(ext.get("cx", "0")) / EMU_PT
                h = int(ext.get("cy", "0")) / EMU_PT
            except Exception:
                continue

            # Track 2-column vertical balance on inner content slides (exclude full-width backdrops/banners)
            if 1 < s_no < total_slides and w < sw_pt * 0.72 and h < sh_pt * 0.80 and y >= 120.0 and (w * h) >= 2400.0:
                has_content = tag in ("grpSp", "graphicFrame", "pic") or bool(
                    "".join(t.text or "" for t in ch.findall(".//a:t", NS)).strip()
                )
                if has_content:
                    cx = x + w * 0.5
                    if cx < sw_pt * 0.48:
                        left_count += 1
                        left_bottom = max(left_bottom, y + h)
                    elif cx > sw_pt * 0.52:
                        right_count += 1
                        right_bottom = max(right_bottom, y + h)

            if tag == "sp":
                txt = "".join(t.text or "" for t in ch.findall(".//a:t", NS)).strip()
                if not txt:
                    continue
                c_nv_sp = ch.find(P + "cNvSpPr")
                is_txbox = bool(c_nv_sp is not None and c_nv_sp.get("txBox") in ("1", "true"))
                bp = ch.find(P + "txBody/a:bodyPr", NS)
                wrap_val = (bp.get("wrap") or "square") if bp is not None else "square"
                algns = [
                    ppr.get("algn")
                    for ppr in ch.findall(P + "txBody/a:p/a:pPr", NS)
                    if ppr.get("algn")
                ]
                algn0 = algns[0] if algns else None
                sz_vals = [
                    int(rpr.get("sz", "0")) / 100.0
                    for rpr in ch.findall(".//a:rPr", NS)
                    if (rpr.get("sz") or "").isdigit() and int(rpr.get("sz", "0")) > 0
                ]
                max_sz = max(sz_vals) if sz_vals else 14.0

                # 1) txBox="1" with algn=ctr/dist/r and wrap="none" collapses width in PowerPoint and breaks centering
                if (
                    is_txbox
                    and wrap_val == "none"
                    and algn0 in ("ctr", "dist", "r")
                    and w >= 200.0
                    and (len(txt) * max_sz * 1.12) < w * 0.80
                ):
                    defects.append({
                        "slide": s_no,
                        "dim": "typography_collision",
                        "pts": 0.4,
                        "code": "banner_centering_broken",
                        "detail": f"第 {s_no} 页居中横幅文本框 '{txt[:14]}' 因 wrap=none 导致居中失效偏左",
                        "action": f"S{s_no:02d}: 将横幅文本框保持 wrap='square' 与 algn='ctr' 确保水平居中",
                    })

                # 2) Unnatural chopped 3-char Chinese heading ending in bare '比' (e.g. '硬核比')
                if (
                    max_sz >= 26.0
                    and len(txt) == 3
                    and txt.endswith("比")
                    and txt[-2:] not in _VALID_BI_SUFFIXES
                    and all("\u4e00" <= c <= "\u9fff" for c in txt)
                ):
                    defects.append({
                        "slide": s_no,
                        "dim": "typography_collision",
                        "pts": 0.3,
                        "code": "awkward_truncated_heading",
                        "detail": f"第 {s_no} 页大标题 '{txt}' 存在生硬截词，建议改为完整四字词（如 '{txt[:2]}对比'）",
                        "action": f"S{s_no:02d}: 将截断标题 '{txt}' 改为完整自然的四字短语（如 '{txt[:2]}对标'）",
                    })

        if (
            left_count >= 2
            and right_count >= 2
            and max(left_bottom, right_bottom) >= 465.0
            and abs(left_bottom - right_bottom) >= 145.0
        ):
            short_side = "右侧" if right_bottom < left_bottom else "左侧"
            defects.append({
                "slide": s_no,
                "dim": "scene_structure",
                "pts": 0.5,
                "code": "column_vertical_asymmetry",
                "detail": f"第 {s_no} 页双栏版式上下严重不对称（{short_side}下半区留空差达 {abs(left_bottom - right_bottom):.0f}pt）",
                "action": f"S{s_no:02d}: 补齐{short_side}配图槽位、垂直居中平衡该栏组件，或用 swap-slide 更换对称版式",
            })

    return defects


_A_TAG = "{" + NS["a"] + "}"
_TOC_CHROME_TEXT_RE = re.compile(
    r"^(?:目录|提纲|contents?|catalog|index|part\d*|第?[0-9一二三四五六七八九十壹贰叁肆伍陆柒捌玖]{1,3}(?:部分|章|节)?|[0-9.]+)$",
    re.IGNORECASE,
)
_CJK_RE = re.compile(r"[一-鿿]")


def _norm_cmp(text: str) -> str:
    return re.sub(r"[\W_]+", "", text or "").lower()


def _slide_text_paragraphs(pkg: Package, sp_part: str) -> list[tuple[float, str]]:
    """(largest font pt of the shape, paragraph text) for every non-empty paragraph on the slide."""
    out: list[tuple[float, str]] = []
    root = pkg.xml(sp_part)
    for sp_el in root.iter(P + "sp"):
        tx = sp_el.find(P + "txBody")
        if tx is None:
            continue
        sizes = [
            int(r.get("sz")) / 100.0
            for r in tx.iter(_A_TAG + "rPr", _A_TAG + "defRPr", _A_TAG + "endParaRPr")
            if (r.get("sz") or "").isdigit()
        ]
        pt = max(sizes) if sizes else 18.0
        for p_el in tx.findall(_A_TAG + "p"):
            txt = "".join(t.text or "" for t in p_el.iter(_A_TAG + "t")).strip()
            if txt:
                out.append((pt, txt))
    return out


def _detect_toc_divider_mismatch(pkg: Package, contract: dict[str, Any] | None) -> list[dict[str, Any]]:
    """Chapter dividers whose title appears nowhere on the TOC page (TOC and body tell different stories)."""
    if not isinstance(contract, dict):
        return []
    slides = pkg.slides()
    scenes = {
        int(it["slide"]): str(it.get("target_scene") or "")
        for it in (contract.get("slide_scenes") or [])
        if isinstance(it, dict) and str(it.get("slide", "")).isdigit()
    }
    toc_nos = [n for n, sc in scenes.items() if sc == "toc" and 1 <= n <= len(slides)]
    div_nos = sorted(n for n, sc in scenes.items() if sc == "section_divider" and 1 <= n <= len(slides))
    if not toc_nos or not div_nos:
        return []
    toc_items: list[str] = []
    for n in toc_nos:
        for _pt, txt in _slide_text_paragraphs(pkg, slides[n - 1]):
            nt = _norm_cmp(txt)
            if len(nt) >= 2 and not _TOC_CHROME_TEXT_RE.match(nt):
                toc_items.append(nt)
    if len(toc_items) < 2:
        return []
    toc_joined = "|".join(toc_items)
    issues: list[dict[str, Any]] = []
    for n in div_nos:
        cands = [
            (pt, txt)
            for pt, txt in _slide_text_paragraphs(pkg, slides[n - 1])
            if len(_CJK_RE.findall(txt)) >= 2 and not _TOC_CHROME_TEXT_RE.match(_norm_cmp(txt))
        ]
        if not cands:
            continue
        title = max(cands, key=lambda c: (c[0], len(c[1])))[1]
        nt = _norm_cmp(re.sub(r"^\s*(?:PART\s*)?0?\d+[\s.、:：|-]*", "", title, flags=re.IGNORECASE))
        if len(nt) < 2:
            continue
        if nt in toc_joined or any(item in nt for item in toc_items if len(item) >= 2):
            continue
        issues.append({
            "slide": n,
            "title": title[:24],
            "detail": f"第 {n} 页章节过渡页标题「{title[:18]}」在目录页中找不到对应章节",
        })
    return issues


def _contract_deck_names(contract: dict[str, Any] | None) -> list[str]:
    if not isinstance(contract, dict) or contract.get("custom_user_template"):
        return []
    names = [
        str(it.get("deck_name") or "").strip()
        for it in (contract.get("slide_scenes") or [])
        if isinstance(it, dict)
    ]
    return sorted({n for n in names if n})


def _slide_size_pt(pkg: Package) -> tuple[float, float]:
    sw_pt, sh_pt = 960.0, 540.0
    if "ppt/presentation.xml" in pkg.parts:
        sld_sz = pkg.xml("ppt/presentation.xml").find(P + "sldSz")
        if sld_sz is not None and (sld_sz.get("cx") or "").isdigit() and (sld_sz.get("cy") or "").isdigit():
            sw_pt, sh_pt = int(sld_sz.get("cx")) / 12700.0, int(sld_sz.get("cy")) / 12700.0
    return sw_pt, sh_pt


def _rendered_box_blank(
    render_dir: Path,
    slide: int,
    box_pt: list[float],
    slide_pt: tuple[float, float],
    *,
    text: str = "",
    pt: float = 0.0,
) -> bool | None:
    """True when the rendered text box shows (almost) no glyph ink, i.e. the text really is invisible.

    Glyph pixels are those that differ from the box's median luminance by > 0.15. A short title in a wide box covers
    well under 1% of it, so the test compares the ink pixel count with what the text itself should leave behind
    (characters x glyph cell area x a conservative stroke coverage) instead of looking at a percentile spread.
    """
    png = _find_rendered_slide_png(render_dir, slide)
    if png is None or not png.is_file() or not box_pt or len(box_pt) < 4:
        return None
    from PIL import Image

    with Image.open(png) as im:
        gray = im.convert("L")
        sx, sy = gray.width / max(1.0, slide_pt[0]), gray.height / max(1.0, slide_pt[1])
        x0, y0, w, h = box_pt[:4]
        left, top = max(0, int((x0 + 1.0) * sx)), max(0, int((y0 + 1.0) * sy))
        right, bottom = min(gray.width, int((x0 + w - 1.0) * sx)), min(gray.height, int((y0 + h - 1.0) * sy))
        if right - left < 4 or bottom - top < 4:
            return None
        arr = np.asarray(gray.crop((left, top, right, bottom)), dtype=np.float32) / 255.0
    ink = int((np.abs(arr - float(np.median(arr))) > _INVISIBLE_INK_DELTA).sum())
    n_chars = max(1, len(re.sub(r"\s+", "", text or "")))
    cell_px = max(1.0, (pt or 14.0) * sx) * max(1.0, (pt or 14.0) * sy)
    expected = min(arr.size * 0.5, n_chars * cell_px * _INVISIBLE_STROKE_COVERAGE)
    return ink < max(6.0, expected * 0.25)


def _rendered_text_contrast(
    render_dir: Path,
    slide: int,
    box_pt: list[float],
    slide_pt: tuple[float, float],
    fg_hex: str | None = None,
) -> float | None:
    """WCAG contrast between a rendered text box's backdrop (median pixel) and the text colour.

    The text colour is `fg_hex` when the static audit knows the flagged run's colour (a box can mix a readable
    run with the flagged one, so measuring the box's ink could clear the wrong run); otherwise the glyph ink
    (the 3% of pixels farthest from the median). None when the box cannot be measured."""
    png = _find_rendered_slide_png(render_dir, slide)
    if png is None or not png.is_file() or not box_pt or len(box_pt) < 4:
        return None
    from PIL import Image

    with Image.open(png) as im:
        rgb = im.convert("RGB")
        sx, sy = rgb.width / max(1.0, slide_pt[0]), rgb.height / max(1.0, slide_pt[1])
        x0, y0, w, h = box_pt[:4]
        left, top = max(0, int((x0 + 1.0) * sx)), max(0, int((y0 + 1.0) * sy))
        right, bottom = min(rgb.width, int((x0 + w - 1.0) * sx)), min(rgb.height, int((y0 + h - 1.0) * sy))
        if right - left < 4 or bottom - top < 4:
            return None
        arr = np.asarray(rgb.crop((left, top, right, bottom)), dtype=np.float32).reshape(-1, 3) / 255.0
    lin = np.where(arr <= 0.04045, arr / 12.92, ((arr + 0.055) / 1.055) ** 2.4)
    lum = lin @ np.array([0.2126, 0.7152, 0.0722], dtype=np.float32)
    bg = float(np.median(lum))
    hx = str(fg_hex or "").lstrip("#")
    if len(hx) == 6 and all(c in "0123456789abcdefABCDEF" for c in hx):
        ch = np.array([int(hx[k:k + 2], 16) / 255.0 for k in (0, 2, 4)], dtype=np.float32)
        ch = np.where(ch <= 0.04045, ch / 12.92, ((ch + 0.055) / 1.055) ** 2.4)
        fg_lum = float(ch @ np.array([0.2126, 0.7152, 0.0722], dtype=np.float32))
        return (max(bg, fg_lum) + 0.05) / (min(bg, fg_lum) + 0.05)
    diff = np.abs(lum - bg)
    cut = max(float(np.quantile(diff, 0.97)), 0.02)
    ink = lum[diff >= cut]
    if ink.size < 6:
        return None
    fg = float(np.median(ink))
    return (max(bg, fg) + 0.05) / (min(bg, fg) + 0.05)


def _invisible_text_hits(
    audit_obj: dict[str, Any],
    lw_list: list[dict[str, Any]],
    *,
    render_dir: Path | None,
    slide_pt: tuple[float, float],
) -> tuple[dict[int, dict[str, Any]], list[dict[str, Any]]]:
    """Title-size text whose colour nearly equals its backdrop (white-on-white after a lost header bar).

    The static colour estimate alone over-reports (theme/recolour/gradient text), so a hit only counts when the
    rendered PNG confirms the text box is blank. Returns (confirmed hits by slide, unconfirmed suspects).
    """
    hits: dict[int, dict[str, Any]] = {}
    suspects: list[dict[str, Any]] = []
    cands: list[tuple[int, float, float, str, list[float] | None]] = []
    for ci in (audit_obj.get("contrast_issues") or []):
        if isinstance(ci, dict) and ci.get("slide") is not None and ci.get("pt") is not None:
            cands.append((int(ci["slide"]), float(ci.get("ratio") or 99.0), float(ci["pt"]), str(ci.get("text") or ""), ci.get("box_pt")))
    for lw in lw_list:
        if lw.get("type") == "faint_low_contrast_text" and lw.get("slide") is not None and lw.get("pt") is not None:
            cands.append((int(lw["slide"]), float(lw.get("contrast_ratio") or 99.0), float(lw["pt"]), str(lw.get("text") or ""), lw.get("box_pt")))
    for s_no, ratio, pt, txt, box in cands:
        if ratio >= _INVISIBLE_RATIO or pt < _INVISIBLE_MIN_PT:
            continue
        entry = {"slide": s_no, "ratio": ratio, "pt": pt, "text": txt[:18]}
        blank = (
            _rendered_box_blank(render_dir, s_no, box, slide_pt, text=txt, pt=pt)
            if render_dir is not None and box
            else None
        )
        if blank is True:
            prev = hits.get(s_no)
            if prev is None or ratio < prev["ratio"]:
                hits[s_no] = entry
        elif blank is None:
            suspects.append(entry)
    return hits, suspects


_INVISIBLE_RATIO = 1.5
_INVISIBLE_MIN_PT = 14.0
_INVISIBLE_INK_DELTA = 0.15
_INVISIBLE_STROKE_COVERAGE = 0.12
# Scene-validator reasons that are a redline (cap 7.5). The Gantt / schedule grid standing in for a comparison table
# carries either name (race: schedule_grid_in_comparison_scene, v0.6: gantt_or_invalid_cols_in_comparison_table).
_STRUCTURE_REDLINE_REASONS = {
    "fake_section_divider",
    "fake_toc",
    "schedule_grid_in_comparison_scene",
    "gantt_or_invalid_cols_in_comparison_table",
}


def _forbidden_words(spec_obj: dict[str, Any] | None, contract: dict[str, Any] | None) -> list[str]:
    """The extra leak words every command audits with (``critic.forbidden_words.forbidden_template_words``)."""
    return forbidden_template_words(spec_obj, contract)


def _complete_package_evidence(
    audit_obj: dict[str, Any],
    pkg: Package,
    *,
    mode: str,
    contract: dict[str, Any] | None,
    visual_sink: dict[str, Any] | None = None,
) -> list[str]:
    """Fill in every package-derived check the caller did not run, so `rewrite` and `score` see the same evidence.

    ``visual_sink`` (optional) receives the package audit's own ``visual_audit`` when one was synthesized, so the
    caller need not run the picture audit a second time."""
    added: list[str] = []
    synth_keys = ("contrast_issues", "overflow_issues", "vendor_leaks")
    need_synth = any(key not in audit_obj for key in synth_keys)
    synth: dict[str, Any] = {}
    if need_synth:
        synth = audit_pptx(pkg, mode=mode, auto_repair=False, contract=contract)
        for key in synth_keys:
            if key not in audit_obj:
                audit_obj[key] = list(synth.get(key) or [])
                added.append(key)
        audit_obj.setdefault("ooxml_validation_errors", synth.get("ooxml_validation_errors", []))
        if visual_sink is not None and isinstance(synth.get("visual_audit"), dict):
            visual_sink["visual_audit"] = synth["visual_audit"]
    if "visual_risks" not in audit_obj:
        if synth.get("visual_risks") is not None:
            vis_risks = list(synth.get("visual_risks") or [])
        else:
            from .auditor import inspect_package_visual_risks

            vis_risks = inspect_package_visual_risks(pkg, contract=contract)
        merged_lw = [w for w in (audit_obj.get("layout_warnings") or []) if isinstance(w, dict)]
        seen = {(w.get("slide"), w.get("type"), w.get("detail")) for w in merged_lw}
        for rk in vis_risks:
            sig = (rk.get("slide"), rk.get("type"), rk.get("detail"))
            if sig not in seen:
                merged_lw.append(rk)
                seen.add(sig)
        audit_obj["layout_warnings"] = merged_lw
        audit_obj["visual_risks"] = vis_risks
        added.append("visual_risks")
    return added


def _normalized_visual_issues(visual_audit: dict[str, Any]) -> list[dict[str, Any]]:
    """Unify ``verify_visual_assets`` output (``errors`` with ``type``/``message``) with the legacy ``issues`` shape.

    Without this, duplicate-image (dHash) and other visual errors counted as hard issues were never deducted
    from the visual_data_craft dimension.
    """
    out: list[dict[str, Any]] = []
    seen: set[tuple[Any, Any, Any]] = set()
    for raw in list(visual_audit.get("issues") or []) + list(visual_audit.get("errors") or []):
        if not isinstance(raw, dict):
            continue
        kind = str(raw.get("issue") or raw.get("type") or "")
        key = (kind, raw.get("slide"), raw.get("pic_idx"))
        if key in seen:
            continue
        seen.add(key)
        out.append({
            **raw,
            "issue": kind,
            "detail": raw.get("detail") or raw.get("message") or "",
        })
    return out


def _tier_for_score(score: float) -> tuple[str, str]:
    if score >= 9.0:
        return ("direct_ship", "直出级 (9.0-10.0) | 零原模板残留、零硬错、零重叠，可直接交付演示")
    if score >= 8.0:
        return ("ready_minor_polish", "准交付级 (8.0-8.9) | 主体干净统一，无红线硬伤，可交付")
    if score >= 7.0:
        return ("rework_required", "需返工级 (7.0-7.9) | 存在角标残留或版式/排版缺陷，需按 repair_actions 局部返修")
    return ("rejected", "不及格 (<7.0) | 存在原模板预设元素残留、版式极性异常或严重结构错配，禁止交付，必须换页或修复后重出")


def _lookup_slide_text_boxes_for_render_verify(
    pkg: Package | None,
    slide_no: int,
    text_hint: str | None = None,
) -> tuple[tuple[float, float], list[tuple[float, float, float, float]]]:
    """Locate world `(x, y, w, h)` text boxes on `slide_no` matching `text_hint` for rendered pixel verification."""
    if pkg is None:
        return ((960.0, 540.0), [])
    from ..rewriter.slot_contract import _iter_tree_world

    EMU_PT = 12700.0
    sw_pt, sh_pt = 960.0, 540.0
    if "ppt/presentation.xml" in pkg.parts:
        pres = pkg.xml("ppt/presentation.xml")
        sld_sz = pres.find(P + "sldSz")
        if sld_sz is not None:
            if (sld_sz.get("cx") or "").isdigit():
                sw_pt = int(sld_sz.get("cx", "12192000")) / EMU_PT
            if (sld_sz.get("cy") or "").isdigit():
                sh_pt = int(sld_sz.get("cy", "6858000")) / EMU_PT

    slides = pkg.slides()
    if slide_no < 1 or slide_no > len(slides):
        return ((sw_pt, sh_pt), [])
    rt = pkg.xml(slides[slide_no - 1])
    tr = rt.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if tr is None:
        return ((sw_pt, sh_pt), [])

    hint = (text_hint or "").strip()
    exact_boxes: list[tuple[float, float, float, float]] = []
    all_boxes: list[tuple[float, float, float, float]] = []
    for ln, el, bx in _iter_tree_world(tr):
        if ln != "sp" or bx[2] <= 2.0 or bx[3] <= 2.0:
            continue
        txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
        if not txt:
            continue
        all_boxes.append(bx)
        if hint and (hint in txt or txt in hint):
            exact_boxes.append(bx)
    return ((sw_pt, sh_pt), exact_boxes if exact_boxes else all_boxes)


def _is_contrast_warning_cleared_by_render(
    warn_dict: dict[str, Any],
    pkg: Package | None,
    render_dir: str | Path | None,
) -> bool:
    """Return True if rendered slide PNG crop shows legible contrast (`rendered_wcag >= 2.8`)."""
    if render_dir is None or warn_dict.get("slide") is None:
        return False
    s_no = int(warn_dict["slide"])
    if _find_rendered_slide_png(render_dir, s_no) is None:
        return False

    fg_hex = str(warn_dict.get("fg_hex") or warn_dict.get("fg") or "").strip().lstrip("#") or None
    box_pt = warn_dict.get("box_pt")
    glyph_box_pt = warn_dict.get("glyph_box_pt")
    sw_sh, fallback_boxes = _lookup_slide_text_boxes_for_render_verify(pkg, s_no, str(warn_dict.get("text") or ""))

    if isinstance(box_pt, (list, tuple)) and len(box_pt) == 4:
        chk = _verify_rendered_text_contrast(
            render_dir,
            s_no,
            box_pt,
            sw_sh,
            fg_hex,
            glyph_box_pt=glyph_box_pt if (isinstance(glyph_box_pt, (list, tuple)) and len(glyph_box_pt) == 4) else None,
        )
        return bool(chk is not None and float(chk.get("rendered_wcag", 0.0)) >= 2.8)

    if fallback_boxes:
        return all(
            (chk := _verify_rendered_text_contrast(render_dir, s_no, fb_bx, sw_sh, fg_hex)) is not None
            and float(chk.get("rendered_wcag", 0.0)) >= 2.8
            for fb_bx in fallback_boxes
        )
    return False


# ---- Delivery gate: one judgement for `rewrite`, `score` and `audit` -----------------------------------------------
#
# Every hard issue is one item {"slide", "code", "msg", "fix"} (Chinese msg / fix, slide None for deck-wide
# problems); `hard_issues` is the number of items. Body text below 4.5:1, overflow and other layout warnings are
# review items (state `visual_review_required`), never hard.

HARD_CONTRAST_MIN_PT = 18.0
HARD_CONTRAST_RATIO = 3.0
_NUMBERING_HARD_TYPES = frozenset({"toc_number_mismatch", "title_prefix_mixed", "divider_number_mismatch"})
_NUMBERING_FIX = {
    "toc_number_mismatch": "按目录条目顺序把编号改成 1..k（每项一个，不重复不缺号），改在 rewrite_spec 该页的编号槽位",
    "title_prefix_mixed": "内容页标题的章节编号统一：要么全部带同一种编号格式，要么全部去掉",
    "divider_number_mismatch": "把过渡页编号改成目录里该章的编号",
}
# Outline divider checks that describe the same defect as the numbering audit: one defect, one hard item.
_OUTLINE_COVERS = {
    "divider_number_missing": ("divider_number_mismatch",),
    "divider_number_wrong": ("divider_number_mismatch",),
}
_LEAK_WHERE_CLASS = {
    "text": "text", "table": "table", "chart": "chart",
    "layout_text": "layout_text", "master_text": "master_text",
    "shape_name": "name", "layout_name": "name", "master_name": "name", "theme_name": "theme",
}
_VISIBLE_LEAK_CLASSES = frozenset({"text", "table", "chart", "layout_text", "master_text"})
# Gate-check codes (critic.gate_checks): (dimension, points per slide, score cap, cap reason). Every cap is below the
# 8.0 gate, so a deck with any of these defects cannot pass on points.
_GATE_SCORING: dict[str, tuple[str, float, float, str]] = {
    "empty_area": ("scene_structure", 0.8, 7.5, "版面半空：隐藏图位/空卡片/大块空白"),
    "small_body_text": ("typography_collision", 0.6, 7.8, "正文字号过小，会场看不清"),
    "small_title_text": ("typography_collision", 0.6, 7.8, "标题字号过小"),
    "small_table_text": ("typography_collision", 0.8, 7.8, "表格字号过小（行数超出表格容量）"),
    "toc_chapter_not_in_body": ("scene_structure", 1.0, 7.0, "目录章节在正文里找不到（无过渡页、无章节标签/章号）"),
    "chart_value_label_overlap": ("visual_data_craft", 0.5, 7.8, "图表数值标签重叠"),
    "chart_category_mismatch": ("visual_data_craft", 0.5, 7.8, "图表类别标签与大纲数据不符"),
    "chart_without_data": ("visual_data_craft", 0.6, 7.5, "图表没有数据"),
    # round 3 (critic.gate_round3): what the r2 judges saw at about 6/10 while the engine said 9.2-10
    "ghosted_text": ("typography_collision", 0.6, 7.0, "文字叠印成重影"),
    "shape_crosses_text": ("typography_collision", 0.4, 7.5, "装饰线/弧线穿过文字"),
    "header_not_in_toc": ("scene_structure", 0.4, 7.5, "页眉章节标签和目录对不上"),
    "nav_toc_mismatch": ("scene_structure", 0.4, 7.5, "导航栏章节名和目录不一致"),
    "nav_active_mismatch": ("scene_structure", 0.2, 7.5, "导航栏高亮不是本页所属章"),
    "template_emblem_kept": ("template_purity", 0.4, 7.0, "保留了模板自带的校徽/标志"),
    "donor_style_clash": ("template_purity", 0.6, 7.5, "借来的页和本套风格不搭"),
    "sample_marker_visible": ("visual_data_craft", 0.2, 7.8, "标题里印着示例/占位字样"),
    "toc_sparse": ("scene_structure", 0.3, 7.8, "目录项只占半页，其余大块空着"),
    # round 5/6 (critic.gate_round4)
    "placeholder_image_kept": ("template_purity", 0.6, 7.5, "图片位还是灰色人像剪影/照片占位示意"),
    "text_overlaps_text": ("typography_collision", 0.6, 7.5, "两段文字叠在一起"),
    "vertical_text_latin": ("typography_collision", 0.4, 7.8, "竖排文字里的数字/英文横躺着"),
    "emptied_photo_frame": ("template_purity", 0.4, 7.8, "图片隐藏后相框/圆框空着"),
    # chart readability (critic.chart_checks)
    "chart_axis_unreadable": ("visual_data_craft", 0.6, 7.0, "图表坐标轴刻度挤成一条，读不出数值"),
    "chart_data_invisible": ("visual_data_craft", 0.6, 7.0, "图表数据画在看不见的系列里，图上一片空白"),
    "chart_axis_range": ("visual_data_craft", 0.4, 7.8, "坐标轴范围和数据不符（柱/线压在底部或被截断）"),
    "chart_legend_unfilled": ("visual_data_craft", 0.3, 7.8, "图例还是模板默认名、空白或透明系列"),
    "chart_category_crowded": ("visual_data_craft", 0.3, 7.8, "图表类别标签挤在一起，会重叠或被隔一个省略"),
    "chart_font_small": ("visual_data_craft", 0.3, 7.8, "图表坐标轴/数据标签字号太小，会场看不清"),
    "chart_series_low_contrast": ("visual_data_craft", 0.3, 7.8, "数据系列颜色和背景太接近，线/柱看不清"),
    "chart_number_format": ("visual_data_craft", 0.4, 7.8, "图表沿用模板的百分比格式，数字显示错（2.1 显示成 210%）"),
    "chart_too_small": ("visual_data_craft", 0.4, 7.8, "页上只留一张小图表，其余图表位空着，数据挤在小图里看不清"),
    # soft: an advice (verdict advice_list), never a review item, so on its own it leaves the deck deliverable
    "chart_monotony": ("visual_data_craft", 0.2, 8.5, "多页图表同一类型同一配色，版面单调（建议项）"),
    # round 4 (critic.gate_round4): what the r3 judges saw at 3.5-5/10 while the engine said 9-10
    "template_sample_image_kept": ("template_purity", 0.6, 7.0, "留着模板自带的样图/截图/空设备框"),
    "title_truncated": ("typography_collision", 0.8, 6.8, "封面主标题被截断或拆成两截，看不出完整题目"),
    "text_wall": ("visual_data_craft", 0.5, 7.5, "整页密排小字（文字墙），没有层次和图示"),
    # minor type slips (a few cells / one paragraph / one row of labels): review items, cap only 8.5
    "table_font_mixed": ("typography_collision", 0.3, 8.5, "表格各列字号不一致"),
    "text_spread": ("typography_collision", 0.3, 8.5, "两端/分散对齐把字拉散，字距忽大忽小"),
    "toc_order_mismatch": ("scene_structure", 0.8, 7.0, "目录章节顺序和正文章节顺序对不上"),
    "parallel_size_mixed": ("typography_collision", 0.3, 8.5, "并列条目字号不一致（逐条各自缩小）"),
    "slots_mostly_hidden": ("scene_structure", 0.6, 7.5, "一页的内容位大半被隐藏，表格线/步骤框空架子留在页上"),
}
# Gate codes that are advice only: listed in the verdict's advice_list, never in review_list, so alone they neither
# keep the deck out of "deliverable" nor trigger the 8.9 review cap (their own _GATE_SCORING cap still applies).
SOFT_GATE_CODES = frozenset({"chart_monotony"})
# Share of the deck's pages that carry review / hard items -> score cap. Judges grade a deck by how many of its pages
# look wrong; 0.5-0.8 deductions per item cannot say "most pages are flawed" on their own (r3: 9-10 vs judges 3.5-5).
FLAWED_PAGE_SHARE_CAPS: tuple[tuple[float, float], ...] = ((0.6, 5.5), (0.45, 6.0), (0.3, 6.8))
# Review items of any kind (gate, layout warnings, rendered QA) keep a deck out of direct_ship: 9.0 needs zero.
REVIEW_ITEMS_SCORE_CAP = 8.9
# Most points one dimension can lose (score_presentation sums each dimension's items, then clips to this).
DIMENSION_MAX_DEDUCTION: dict[str, float] = {
    "template_purity": 3.5,
    "polarity_contrast": 2.0,
    "typography_collision": 2.0,
    "scene_structure": 1.5,
    "visual_data_craft": 1.0,
}
# What to do for review items whose producer gave no fix (the verdict's review_list always carries one).
_REVIEW_DEFAULT_FIX = {
    "low_contrast_text": "打开该页渲染图核对：看不清就在 rewrite_spec 该页把这段文字写成 {\"t\": \"…\", \"col\": \"FFFFFF\"}（深底）或 \"1F2937\"（浅底）；看得清就是估计值，不用改",
    "faint_low_contrast_text": "打开该页渲染图核对：看不清就改字色（{\"t\": \"…\", \"col\": \"RRGGBB\"}，深底浅字、浅底深字）",
    "text_overflow": "把该页溢出的文字缩短到槽位 [...] 里的字数上限内，或拆成两页",
    "slide_text_overcrowded": "精简该页每个槽位的文字，或拆成两页",
    "picture_occludes_text": "把压字的图位加入 hide_pics、换抠图，或 swap-slide 换图文分离的版式",
    "orphan_empty_frame": "补上该框的图片 / 文字，或 swap-slide 换没有这个框的版式",
    "rendered_half_slide_blank": "补内容或 swap-slide 换紧凑版式",
    "rendered_bottom_half_blank": "补内容或 swap-slide 换紧凑版式",
    "rendered_nearly_empty_slide": "该页几乎是空的：补内容或 swap-slide 换页",
    "rendered_orphan_white_box": "隐藏图位后残留白框：补图或 swap-slide 换页",
    "rendered_polarity_outlier": "swap-slide 换回与整套同明暗的版式页",
}


# Reduplicated words are words: "谢谢" typed into a closing's art-title lead slot is the phrase, not a filler that put
# one character into every box (char_clusters flags any 2+ identical CJK characters in the lead slot).
_REDUP_WORDS = frozenset({
    "谢谢", "天天", "年年", "人人", "步步", "处处", "常常", "渐渐", "看看", "层层", "节节", "事事", "时时", "日日",
    "岁岁", "欣欣", "蒸蒸", "久久", "冉冉", "徐徐", "熠熠", "灼灼", "济济", "堂堂", "满满", "点点", "家家", "户户",
})


def _real_cluster_issue(cl: dict[str, Any]) -> bool:
    """False for a split-char 'repeated character' hit that is a reduplicated word (谢谢), True otherwise."""
    txt = re.sub(r"\s+", "", str(cl.get("text") or ""))
    return not (len(txt) == 2 and txt in _REDUP_WORDS)


def _opt_int(v: Any) -> int | None:
    try:
        return int(v) if v is not None and str(v).strip() != "" else None
    except (TypeError, ValueError):
        return None


def _norm_line(s: Any) -> str:
    return re.sub(r"\s+", "", str(s or "")).rstrip("…").lower()


def _origin_split(audit_obj: dict[str, Any]) -> tuple[list[Any], list[Any], list[dict[str, Any]]]:
    """Package-auditor hits that are the filler's own text, split off by the faithful audit's origin verdict.

    The package auditor (``vendor_leaks`` on slide text / table cells, and its placeholder list in ``leaks``, entries
    without ``where``, which holds a real school name) does not know where a line came from; the faithful audit does
    (``TemplateText.carries``): a vendor-like word in text the filler wrote is a ``vendor_warnings`` entry (the user's
    name, a photo credit, the user's school). An auditor hit on the same slide with the same token (and the same
    line, when it names one) as such a warning, and on no line the faithful audit calls the template's, is that
    warning again: not a leak. Layout / master / name / theme marks are always the template's and never split off.
    Returns (leaks kept, vendor_leaks kept, cleared entries)."""
    leaks = list(audit_obj.get("leaks") or [])
    vendor = list(audit_obj.get("vendor_leaks") or [])
    warns = [
        w for w in audit_obj.get("vendor_warnings") or []
        if isinstance(w, dict) and _opt_int(w.get("slide")) is not None
    ]
    if not warns:
        return leaks, vendor, []
    faithful = [lk for lk in leaks if isinstance(lk, dict) and lk.get("where")]

    def toks(e: dict[str, Any]) -> list[str]:
        raw_t = [str(e.get("token") or e.get("pattern") or ""), *[str(x) for x in e.get("tokens") or []]]
        return [t.strip().lower() for t in raw_t if t.strip()]

    def user_text(e: Any, *, by_line: bool) -> bool:
        if not isinstance(e, dict):
            return False
        s_no = _opt_int(e.get("slide"))
        if s_no is None or (by_line and str(e.get("where") or "text") not in ("text", "table")):
            return False
        e_toks, e_line = toks(e), _norm_line(e.get("sample")) if by_line else ""

        def same(rec: dict[str, Any]) -> bool:
            if _opt_int(rec.get("slide")) != s_no:
                return False
            if not any(x in y or y in x for x in e_toks for y in toks(rec)):
                return False
            if not by_line:
                return True
            r_line = _norm_line(rec.get("sample"))
            return bool(e_line and r_line) and (e_line in r_line or r_line in e_line)

        return any(same(w) for w in warns) and not any(same(f) for f in faithful)

    cleared: list[dict[str, Any]] = []
    kept_l: list[Any] = []
    for lk in leaks:
        if isinstance(lk, dict) and not lk.get("where") and user_text(lk, by_line=False):
            cleared.append({**lk, "src": "leaks"})
        else:
            kept_l.append(lk)
    kept_v: list[Any] = []
    for vl in vendor:
        if user_text(vl, by_line=True):
            cleared.append({**vl, "src": "vendor_leaks"})
        else:
            kept_v.append(vl)
    return kept_l, kept_v, cleared


def _apply_origin_verdict(audit_obj: dict[str, Any]) -> int:
    """Move the package auditor's hits on the filler's own text (``_origin_split``) out of ``leaks`` /
    ``vendor_leaks`` into ``vendor_marks_in_user_text``, in place, so the score, the hard list and the verdict all
    see the faithful audit's origin judgement. Returns how many moved."""
    kept_l, kept_v, cleared = _origin_split(audit_obj)
    if not cleared:
        return 0
    audit_obj["leaks"] = kept_l
    audit_obj["vendor_leaks"] = kept_v
    audit_obj["vendor_marks_in_user_text"] = list(audit_obj.get("vendor_marks_in_user_text") or []) + cleared
    return len(cleared)


def _leak_records(audit_obj: dict[str, Any]) -> list[dict[str, Any]]:
    """Template-text leaks (rewriter / auditor ``leaks``) and vendor marks (auditor ``vendor_leaks``) merged so one
    leftover yields one record: same place (slide, or the layout / master / theme part) and overlapping tokens.
    Auditor hits on text the filler wrote (``_origin_split``) are not leaks."""
    raw: list[dict[str, Any]] = []
    kept_leaks, kept_vendor, _cleared = _origin_split(audit_obj)
    for src, entries in (("leaks", kept_leaks), ("vendor_leaks", kept_vendor)):
        for lk in entries:
            if isinstance(lk, dict):
                tok = str(lk.get("token") or lk.get("pattern") or lk.get("text") or "").strip()
                where = str(lk.get("where") or "")
                raw.append({
                    "slide": _opt_int(lk.get("slide")),
                    "where": where,
                    "cls": _LEAK_WHERE_CLASS.get(where, "text" if src == "vendor_leaks" else ""),
                    "token": tok,
                    "sample": str(lk.get("sample") or lk.get("text") or tok).strip()[:28],
                    "part": str(lk.get("part") or ""),
                    "fix": str(lk.get("fix") or ""),
                    "slides": [s for s in (lk.get("slides") or []) if _opt_int(s) is not None],
                    "toks": [t for t in [tok, *[str(x) for x in (lk.get("tokens") or [])]] if t],
                    "src": src,
                })
            elif str(lk or "").strip():
                raw.append({"slide": None, "where": "", "cls": "", "token": str(lk).strip(), "sample": str(lk).strip()[:28],
                            "part": "", "fix": "", "slides": [], "toks": [str(lk).strip()], "src": src})

    def same_place(a: dict[str, Any], b: dict[str, Any]) -> bool:
        if a["cls"] and b["cls"] and a["cls"] != b["cls"]:
            # A leak without a location (rewriter's slide text scan) matches any visible text of its slide.
            return False
        if not a["cls"] or not b["cls"]:
            other = b if not a["cls"] else a
            return a["slide"] == b["slide"] and other["cls"] in ("", "text", "table", "chart")
        if a["cls"] in ("text", "table", "chart"):
            return a["slide"] == b["slide"]
        if a["part"] and b["part"]:
            return a["part"] == b["part"]
        return a["slide"] == b["slide"]

    def overlap(a: dict[str, Any], b: dict[str, Any]) -> bool:
        if a["sample"] and a["sample"].lower() == b["sample"].lower():
            return True
        return any(x.lower() in y.lower() or y.lower() in x.lower() for x in a["toks"] for y in b["toks"] if x and y)

    out: list[dict[str, Any]] = []
    for rec in raw:
        twin = next((o for o in out if same_place(o, rec) and overlap(o, rec)), None)
        if twin is None:
            out.append({**rec, "srcs": {rec["src"]}})
            continue
        twin["srcs"].add(rec["src"])
        twin["toks"] = list(dict.fromkeys(twin["toks"] + rec["toks"]))
        for key in ("where", "cls", "part", "fix"):
            if not twin[key] and rec[key]:
                twin[key] = rec[key]
        if len(rec["sample"]) > len(twin["sample"]):
            twin["sample"] = rec["sample"]
    for rec in out:
        rec["vendor"] = bool(
            "vendor_leaks" in rec["srcs"] or rec["cls"] in ("name", "theme") or find_vendor_hits(rec["token"], where="name")
        )
    return out


def _design_dimmed(item: dict[str, Any]) -> bool:
    """A faded entry of a chapter-highlight list (auditor ``dimmed_entry``) on a page not planned as the TOC: the
    template's design, neither a hard item nor a review item. On a TOC page it stays a review item (a single-chapter
    highlight is the wrong page for a full TOC)."""
    return bool(item.get("dimmed_entry")) and not item.get("on_toc_page")


def _derive_unreadable(audit_obj: dict[str, Any]) -> list[dict[str, Any]]:
    """Title-size text (>= 18 pt) below 3.0:1, minus what a render already cleared.

    A render's measurement always counts. Without one, only items whose text and backdrop colours the XML pins down
    (``bg_exact``: own / group / theme fills, slide / layout / master background) are hard; a guessed backdrop
    (pictures, gradients, custom geometry, a palette default) leaves the item a review item. The faded entries of a
    chapter-highlight list (``dimmed_entry``) are never hard."""
    out: list[dict[str, Any]] = []
    seen: set[tuple[int, str]] = set()
    cands: list[dict[str, Any]] = []
    for ci in audit_obj.get("contrast_issues") or []:
        if isinstance(ci, dict):
            cands.append({**ci, "_ratio": ci.get("rendered_ratio", ci.get("ratio")), "_bg": ci.get("bg")})
    for lw in audit_obj.get("layout_warnings") or []:
        if isinstance(lw, dict) and lw.get("type") == "faint_low_contrast_text":
            cands.append({**lw, "_ratio": lw.get("rendered_ratio", lw.get("contrast_ratio")), "_bg": lw.get("bg_hex")})
    for c in cands:
        s_no, pt = _opt_int(c.get("slide")), c.get("pt")
        try:
            ratio, pt_f = float(c.get("_ratio")), float(pt)
        except (TypeError, ValueError):
            continue
        if s_no is None or c.get("cleared_by_render") or pt_f < HARD_CONTRAST_MIN_PT or ratio >= HARD_CONTRAST_RATIO:
            continue
        if c.get("dimmed_entry"):
            continue  # a faded entry of a chapter-highlight list: the template's design, never hard
        if c.get("rendered_ratio") is None and not c.get("bg_exact"):
            continue  # static guess of the backdrop: review item (low_contrast_text), a render may confirm it
        key = (s_no, str(c.get("text") or "")[:12])
        if key in seen:
            continue
        seen.add(key)
        out.append({
            "slide": s_no, "pt": round(pt_f, 1), "ratio": round(ratio, 2), "text": str(c.get("text") or "")[:18],
            "bg": str(c.get("_bg") or ""), "rendered": c.get("rendered_ratio") is not None,
        })
    return out


def _split_detail(detail: str, fix: str | None, default_fix: str) -> tuple[str, str]:
    """Audit details read '第 N 页…；请…': the part after the last '；' is the fix when no explicit fix is given."""
    d = str(detail or "").strip()
    if fix:
        return d, str(fix)
    if "；" in d:
        head, tail = d.rsplit("；", 1)
        if tail.strip():
            return head.strip(), tail.strip()
    return d, default_fix


def _hard_key(item: dict[str, Any]) -> tuple[Any, ...]:
    if item.get("code") == "outline_mismatch":
        return ("outline", item.get("slide"), item.get("outline_code"), item.get("page"))
    return (item.get("slide"), item.get("code"), item.get("key") or item.get("msg"))


def collect_hard_issues(
    audit_obj: dict[str, Any],
    *,
    outline_issues: list[dict[str, Any]] | None = None,
    visual_audit: dict[str, Any] | None = None,
    base_hard: int | None = None,
) -> list[dict[str, Any]]:
    """Every hard issue in ``audit_obj`` (plus outline errors) as {"slide", "code", "msg", "fix"} items.

    Hard: template-text and vendor leaks (slide text, tables, layout / master text, shape names, theme name),
    unfilled must-fill markers (``must_fill_unfilled`` from the rewriter's audit, or ``<必填：`` left in the text; one
    ``must_fill_unfilled`` item per page), unreadable title-size text (``unreadable_text`` from the scorer, else >= 18 pt below 3.0:1 not cleared by a render),
    numbering errors (``audit_deck_numbering``) and any layout warning with ``severity: error``, outline errors,
    scene mismatches / hollow slides / duplicate charts, chart data and split-title errors, content-photo errors
    (unless ``visual_warnings_allowed``), middle dots, animation / audio, broken relationships, unverified fonts,
    privacy hits and OOXML validation errors. ``base_hard`` is a producer's own count: whatever part of it no
    category explains becomes one ``unclassified_hard_issue`` item, so a count is never silently dropped.
    """
    items: list[dict[str, Any]] = []
    seen: set[tuple[Any, ...]] = set()

    def add(slide: int | None, code: str, msg: str, fix: str, *, key: Any = None, **extra: Any) -> None:
        item: dict[str, Any] = {"slide": slide, "code": code, "msg": msg, "fix": fix, **extra}
        if key is not None:
            item["key"] = key
        k = _hard_key(item)
        if k in seen:
            return
        seen.add(k)
        items.append(item)

    # 1. Template text and vendor marks; unfilled must-fill markers get their own code (one item per page).
    from .auditor import _VENDOR_WHERE_ZH, _vendor_fix

    must_fill: dict[int | None, dict[str, Any]] = {}

    def must_fill_hit(s_no: int | None, sample: str, fix: str = "", slot: str = "") -> None:
        ent = must_fill.setdefault(s_no, {"samples": [], "fixes": [], "slots": []})
        if sample and sample not in ent["samples"]:
            ent["samples"].append(sample)
        if fix and fix not in ent["fixes"]:
            ent["fixes"].append(fix)
        if slot and slot not in ent["slots"]:
            ent["slots"].append(slot)

    mf_raw = audit_obj.get("must_fill_unfilled")
    for mf in mf_raw if isinstance(mf_raw, list) else []:
        if isinstance(mf, dict):
            must_fill_hit(
                _opt_int(mf.get("slide")),
                str(mf.get("text") or mf.get("sample") or mf.get("marker") or MUST_FILL_MARK).strip()[:28],
                str(mf.get("fix") or ""), str(mf.get("slot_id") or mf.get("slot") or ""),
            )
        elif str(mf or "").strip():
            must_fill_hit(None, str(mf).strip()[:28])

    for rec in _leak_records(audit_obj):
        s_no, tok, sample = rec["slide"], rec["token"], rec["sample"]
        pg = f"第 {s_no} 页" if s_no else "整套"
        if MUST_FILL_MARK in tok or MUST_FILL_MARK in sample:
            must_fill_hit(s_no, sample if MUST_FILL_MARK in sample else tok)
            continue
        if rec["vendor"]:
            where = rec["where"] if rec["where"] in _VENDOR_WHERE_ZH else {
                "name": "shape_name", "theme": "theme_name", "chart": "chart",
            }.get(rec["cls"], "text")
            what = _VENDOR_WHERE_ZH.get(where, "文字")
            msg = f"{pg}{what}含模板商标记「{tok}」" + (f"：「{sample}」" if sample and sample != tok else "")
            fix = rec["fix"] or _vendor_fix(where or "text", s_no, sample or tok, tok, rec["part"], len(rec["slides"]))
            add(s_no, "vendor_leak", msg, fix, key=(rec["cls"], rec["part"] or s_no, tok.lower()))
        else:
            fix = rec["fix"] or (
                f"在 rewrite_spec 第{s_no}页找到含「{tok}」的槽位改写成你的内容；用不上的槽位写空字符串或加入 hide_slots，然后重新 rewrite"
                if s_no else f"找到含「{tok}」的页面改写成你的内容后重新 rewrite"
            )
            add(s_no, "template_text_leak", f"{pg}残留原模板文字「{tok}」", fix, key=tok.lower())
    for s_no, ent in sorted(must_fill.items(), key=lambda kv: (kv[0] is None, kv[0] or 0)):
        pg = f"第 {s_no} 页" if s_no else "成品"
        shown = "、".join(f"「{s}」" for s in ent["samples"][:3]) or f"「{MUST_FILL_MARK}…>」"
        fix = ent["fixes"][0] if len(ent["fixes"]) == 1 else (
            f"在 rewrite_spec 第{s_no}页" if s_no else "在 rewrite_spec 里"
        ) + (
            f"（槽位 {'、'.join(ent['slots'][:4])}）" if ent["slots"] else ""
        ) + "把「<必填：…>」换成本稿的真实信息（汇报人、单位、日期等；导航/页脚这类同步组改 sync_groups 里那一组），" \
            "用不上就写 \"\" 并放进 hide_slots，然后重新 rewrite"
        add(s_no, "must_fill_unfilled", f"{pg}还有没填的必填项{shown}（原是模板的署名或样例信息）", fix,
            key=("must_fill", s_no))

    # 2. Unreadable title-size text.
    unread = audit_obj.get("unreadable_text")
    for u in unread if isinstance(unread, list) else _derive_unreadable(audit_obj):
        if not isinstance(u, dict) or _opt_int(u.get("slide")) is None:
            continue
        s_no = int(u["slide"])
        col = "FFFFFF" if _hex_lum(str(u.get("bg") or "FFFFFF")) < 0.5 else "1F2937"
        how = "渲染图确认看不清" if u.get("rendered") else f"字色和底色 #{u.get('bg')} 都写在 XML 里"
        fix = (
            f"在 rewrite_spec 第{s_no}页把这段文字写成 {{\"t\": \"…\", \"col\": \"{col}\"}}（深底用浅字、浅底用深字）；"
            f"若是换页丢了深色页眉/底板，运行 openppt swap-slide --slide {s_no} 换回同版式页"
        )
        if not u.get("rendered"):
            fix += "；带 --render-dir 重跑会再用渲染图复核"
        add(
            s_no, "unreadable_text",
            f"第 {s_no} 页 {float(u.get('pt') or 0):.0f}pt 文字「{u.get('text')}」与底色对比度 {float(u.get('ratio') or 0):.2f}:1"
            f"（≥18pt 至少 3.0，{how}）",
            fix, key=str(u.get("text") or "")[:12],
        )

    # 3. Outline errors (one item per error; the outline divider checks stand in for the numbering audit's).
    outline_given = outline_issues is not None
    covered: set[tuple[int | None, str]] = set()
    for iss in outline_issues or []:
        if not isinstance(iss, dict) or iss.get("level") != "error":
            continue
        s_no, code = _opt_int(iss.get("slide")), str(iss.get("code") or "")
        covers = list(_OUTLINE_COVERS.get(code, ()))
        covered.update((s_no, c) for c in covers)
        add(
            s_no, "outline_mismatch", str(iss.get("msg") or ""), str(iss.get("fix") or "按 outline_check 修复"),
            outline_code=code, page=_opt_int(iss.get("page")), **({"covers": covers} if covers else {}),
        )

    # 4. Numbering errors and every other error-level layout warning.
    lw_all = [w for w in (audit_obj.get("layout_warnings") or []) if isinstance(w, dict)]
    lw_all += [w for w in (audit_obj.get("visual_risks") or []) if isinstance(w, dict) and w not in lw_all]
    for w in lw_all:
        t = str(w.get("type") or "")
        s_no = _opt_int(w.get("slide"))
        if t == "outline_mismatch":
            if outline_given:
                continue  # already itemised from outline_check
            msg, fix = _split_detail(str(w.get("detail") or ""), w.get("fix"), "按 outline_check 修复")
            add(s_no, "outline_mismatch", msg, fix, outline_code=str(w.get("code") or ""), page=_opt_int(w.get("page")))
            continue
        if (t in _NUMBERING_HARD_TYPES or w.get("severity") == "error") and (s_no, t) not in covered:
            msg, fix = _split_detail(str(w.get("detail") or ""), w.get("fix"), _NUMBERING_FIX.get(t, "按 detail 修复该页"))
            add(s_no, t, msg, fix, key=t)

    # 5. Structure, charts, split titles, content photos.
    for key_l, code, default_fix in (
        ("scene_mismatches", "scene_mismatch", "运行 openppt swap-slide --slide {s} 换成结构匹配的版式页"),
        ("hollow_slides", "hollow_slide", "补充该页槽位内容，或运行 openppt swap-slide --slide {s} 换页"),
    ):
        for it in audit_obj.get(key_l) or []:
            if isinstance(it, dict):
                s_no = _opt_int(it.get("slide"))
                add(s_no, code, str(it.get("detail") or f"第 {s_no} 页{code}"),
                    str(it.get("action") or default_fix.format(s=s_no or "N")))
    for dup in audit_obj.get("duplicate_charts") or []:
        if isinstance(dup, dict):
            sls = [int(s) for s in dup.get("slides") or [] if _opt_int(s) is not None]
            pair = "、".join(str(s) for s in sls)
            add(sls[-1] if sls else None, "duplicate_chart_data",
                str(dup.get("detail") or f"第 {pair} 页图表数据完全相同"),
                f"给第 {pair} 页的图表分别填不同的真实数据，或隐藏重复的那张", key=pair)
    for ch in audit_obj.get("chart_issues") or []:
        if isinstance(ch, dict):
            s_no = _opt_int(ch.get("slide"))
            why = "；".join(str(i.get("detail") or i.get("reason") or "") for i in ch.get("issues") or [] if isinstance(i, dict))
            add(s_no, "chart_data_error", f"第 {s_no} 页第 {ch.get('chart_idx')} 张图表数据无效：{why}",
                f"在 rewrite_spec 第{s_no}页 charts 里给这张图表填完整的 categories 和 series（不能全是 0），不需要就隐藏它",
                key=ch.get("chart_idx"))
    for cl in audit_obj.get("cluster_char_issues") or []:
        if isinstance(cl, dict) and _real_cluster_issue(cl):
            s_no = _opt_int(cl.get("slide"))
            lead = cl.get("lead_slot_id") or "主槽"
            add(s_no, "split_title_chars", f"第 {s_no} 页单字拼合标题被逐框填了重复单字（「{str(cl.get('text') or '')[:12]}」）",
                f"只在 {lead} 填完整短语，其余单字槽留空，不要逐框填单字", key=cl.get("cluster_id"))
    va = visual_audit if isinstance(visual_audit, dict) else audit_obj.get("visual_audit")
    if (
        not audit_obj.get("visual_warnings_allowed")
        and int(audit_obj.get("visual_issues") or 0) > 0
        and isinstance(va, dict)
    ):
        for err in va.get("errors") or []:
            if not isinstance(err, dict):
                continue
            s_no, kind = _opt_int(err.get("slide")), str(err.get("type") or err.get("issue") or "visual_asset_error")
            pic = err.get("pic_idx")
            fix = (
                f"在 rewrite_spec 第{s_no}页 pics 里给图位 {pic} 换上内容配图，或把它加入 hide_pics"
                if kind == "omitted_content_photo"
                else f"第{s_no}页图位 {pic}：换一张清晰、不重复、比例合适的图片（pics），或把它加入 hide_pics"
            )
            add(s_no, kind, str(err.get("message") or err.get("detail") or kind), fix, key=pic)

    # 5b. Gate checks that block outright (critic.gate_checks: a TOC chapter the body never shows).
    gate_obj = audit_obj.get("gate_checks")
    for g_item in (gate_obj.get("hard") or []) if isinstance(gate_obj, dict) else []:
        if isinstance(g_item, dict) and g_item.get("code"):
            add(_opt_int(g_item.get("slide")), str(g_item["code"]), str(g_item.get("msg") or ""),
                str(g_item.get("fix") or ""), key=str(g_item["code"]))

    # 6. Deck-wide problems (no single slide).
    mdots = max(int(audit_obj.get("middle_dots") or 0), int(audit_obj.get("middle_dots_remaining") or 0))
    if mdots:
        add(None, "middle_dot", f"成品文字里还有 {mdots} 个中间点「·」", "把 rewrite_spec 文字里的「·」改成「｜」或空格后重新 rewrite", n=mdots)
    for key_c, code, msg_t, fix_t in (
        ("timing_nodes", "animation_left", "成品残留 {n} 个模板动画/计时节点", "重新 rewrite（引擎会清掉模板动画）；仍在就把带动画的页 swap-slide 换掉"),
        ("audio_parts", "audio_left", "成品残留 {n} 个音频/视频文件", "重新 rewrite；仍在就把带音频的页 swap-slide 换掉"),
        ("unmapped_rids", "broken_relationship", "版式/母版里有 {n} 个指向不存在部件的引用（PowerPoint 可能打不开）",
         "重新 assemble 和 rewrite；仍在就换一套模板（--anchor-query）"),
        ("privacy_issues", "privacy_leak", "检测到 {n} 处个人信息/作者残留{sample}",
         "运行 openppt sanitize <成品.pptx>；仍有残留就把对应文字改写成虚构信息（张三 / 示例大学）"),
    ):
        n_c = int(audit_obj.get(key_c) or 0)
        sample = ""
        if n_c > 0 and code == "privacy_leak":
            # Vendor marks the privacy scan also counts (watermark text, shape names) are already vendor_leak items.
            priv = audit_obj.get("privacy") if isinstance(audit_obj.get("privacy"), dict) else {}
            hits = [str(h) for h in (priv.get("pii_hits") or priv.get("hits") or [])]
            vendor_hits = [
                h for h in hits
                if len(h.split(":", 2)) == 3
                and find_vendor_hits(h.split(":", 2)[2], where="name" if h.split(":", 2)[1] == "cnvpr" else "text")
            ]
            n_c -= len(vendor_hits)
            rest = [h for h in hits if h not in vendor_hits][:3]
            sample = f"（如 {'；'.join(rest)}）" if rest else ""
        if n_c > 0:
            add(None, code, msg_t.format(n=n_c, sample=sample), fix_t, n=n_c)
    fonts = [str(f) for f in audit_obj.get("unverified_fonts") or [] if str(f).strip()]
    if fonts:
        add(None, "unverified_font", f"用到了 {len(fonts)} 个没经过验证的字体：{'、'.join(fonts[:6])}",
            "在 rewrite_spec 顶层 font_profile 指定常用字体（如 {\"title\": \"微软雅黑\", \"body\": \"微软雅黑\"}）后重新 rewrite",
            n=len(fonts))
    val_errs = [str(e) for e in audit_obj.get("ooxml_validation_errors") or []]
    if val_errs:
        add(None, "ooxml_invalid", f"OOXML 校验错误 {len(val_errs)} 处：{'；'.join(val_errs[:3])[:160]}",
            "重新 rewrite；仍报错就把出错的页 swap-slide 换掉或换一套模板", n=len(val_errs))
    unplaced = [u for u in audit_obj.get("unplaced") or [] if isinstance(u, dict)]
    if unplaced:
        add(None, "content_unplaced", f"有 {len(unplaced)} 类内容没写进成品："
            + "、".join(f"{u.get('field')} {u.get('actual')}/{u.get('expected')}" for u in unplaced[:4]),
            "检查 rewrite_spec 里对应的 pics / charts / tables 槽位编号是否存在后重新 rewrite", n=len(unplaced))

    # 7. A producer's count that no category above explains.
    if base_hard:
        explained = (
            len(audit_obj.get("leaks") or []) + len(audit_obj.get("vendor_leaks") or []) + mdots
            + (len(mf_raw) if isinstance(mf_raw, list) else 0)
            + sum(int(audit_obj.get(k) or 0) for k in ("timing_nodes", "audio_parts", "unmapped_rids", "privacy_issues"))
            + len(fonts) + len(val_errs) + len(unplaced)
            + sum(len(audit_obj.get(k) or []) for k in (
                "duplicate_charts", "scene_mismatches", "hollow_slides", "chart_issues", "cluster_char_issues"))
            + (int(audit_obj.get("visual_issues") or 0) if not audit_obj.get("visual_warnings_allowed") else 0)
        )
        if int(base_hard) > explained:
            n_u = int(base_hard) - explained
            add(None, "unclassified_hard_issue", f"引擎报告了 {n_u} 个未归类的硬问题",
                "查看 audit 里各检查项（leaks / chart_issues / visual_audit.errors 等）逐项修复后重跑", n=n_u)
    for it in items:
        it.pop("key", None)
    return items


def _hard_token(item: dict[str, Any]) -> str:
    """`blocking_reasons` token for one hard item (outline tokens keep their established forms)."""
    s_no = item.get("slide")
    if item.get("code") == "outline_mismatch":
        if s_no is not None:
            return f"outline_mismatch@S{int(s_no):02d}"
        pg = item.get("page")
        return f"outline_mismatch:{item.get('outline_code')}" + (f"@P{int(pg):02d}" if pg else "")
    return f"{item.get('code')}@S{int(s_no):02d}" if s_no is not None else str(item.get("code"))


def delivery_verdict(res: dict[str, Any], *, render_dir: str | Path | None = None) -> dict[str, Any]:
    """The one delivery judgement `rewrite`, `score` and `audit` share.

    ``res`` holds ``audit`` (the evidence; ``hard_list`` when the scorer already itemised it), and optionally
    ``quality_score``, ``outline_check`` and ``rendered_visual_qa``. States, first match wins:

    - ``blocked``: hard issues remain (``hard_list``: slide, code, msg, fix). Never deliver.
    - ``visual_review_required``: flagged pages (layout warnings, body text below 4.5:1, overflow, rendered QA).
    - ``below_quality_gate``: ``quality_score.pass_gate`` is false.
    - ``visual_unverified``: nothing flagged, but the pages were not rendered.
    - ``deliverable``.
    """
    audit_obj = res.get("audit") if isinstance(res.get("audit"), dict) else {}
    oc = res.get("outline_check")
    o_issues = [i for i in (oc.get("issues") or []) if isinstance(i, dict)] if isinstance(oc, dict) else []
    q_obj = res.get("quality_score") if isinstance(res.get("quality_score"), dict) else {}
    stored = audit_obj.get("hard_list")
    if not isinstance(stored, list) and isinstance(q_obj.get("hard_list"), list):
        stored = q_obj["hard_list"]
    if isinstance(stored, list):
        hard_list = [dict(i) for i in stored if isinstance(i, dict)]
        have = {_hard_key(i) for i in hard_list}
        for extra in collect_hard_issues({}, outline_issues=o_issues):
            if _hard_key(extra) not in have:
                hard_list.append(extra)
    else:
        hard_list = collect_hard_issues(
            audit_obj, outline_issues=o_issues if oc is not None else None, base_hard=_opt_int(audit_obj.get("hard_issues"))
        )

    blocking_reasons: list[str] = []

    def reason(tok: str) -> None:
        if tok not in blocking_reasons:
            blocking_reasons.append(tok)

    hard_slides = {int(i["slide"]) for i in hard_list if i.get("slide") is not None}
    covered: set[tuple[int, str]] = set()
    for item in hard_list:
        reason(_hard_token(item))
        if item.get("slide") is not None:
            s_no = int(item["slide"])
            covered.add((s_no, "outline_mismatch" if item.get("code") == "outline_mismatch" else str(item.get("code"))))
            covered.update((s_no, str(c)) for c in item.get("covers") or [])

    covered |= {  # an unreadable-title hard item already names the page's contrast problem
        (int(i["slide"]), w_t)
        for i in hard_list if i.get("code") == "unreadable_text" and i.get("slide") is not None
        for w_t in ("low_contrast_text", "faint_low_contrast_text")
    }

    review_slides: set[int] = set()
    review_list: list[dict[str, Any]] = []
    review_at: dict[tuple[int, str], dict[str, Any]] = {}

    def review(s_no: Any, w_type: str, msg: Any = "", fix: Any = "") -> None:
        s_i = _opt_int(s_no)
        if s_i is None or (s_i, w_type) in covered:
            return
        review_slides.add(s_i)
        reason(f"{w_type}@S{s_i:02d}")
        ent = review_at.get((s_i, w_type))
        if ent is None:
            ent = {"slide": s_i, "code": w_type, "msg": "", "fix": ""}
            review_at[(s_i, w_type)] = ent
            review_list.append(ent)
        if msg and not ent["msg"]:
            ent["msg"] = str(msg)[:300]
        if fix and not ent["fix"]:
            ent["fix"] = str(fix)[:600]

    # A warning a render already cleared (text measured readable on the rendered page) is no review item, whichever
    # list carries the copy that was marked.
    def _w_sig(w: dict[str, Any]) -> tuple[Any, ...]:
        return (w.get("slide"), w.get("type"), str(w.get("text") or ""), tuple(w.get("box_pt") or ()))

    cleared_sigs = {
        _w_sig(w)
        for w_key in ("layout_warnings", "visual_risks")
        for w in audit_obj.get(w_key) or []
        if isinstance(w, dict) and w.get("cleared_by_render")
    }
    for w_key in ("layout_warnings", "visual_risks"):
        for w in audit_obj.get(w_key) or []:
            if not isinstance(w, dict):
                continue
            if w.get("cleared_by_render") or _w_sig(w) in cleared_sigs or _design_dimmed(w):
                continue
            w_type = str(w.get("type") or "layout_warning")
            w_msg = w.get("detail") or w.get("msg") or ""
            w_fix = w.get("fix") or w.get("action") or _REVIEW_DEFAULT_FIX.get(w_type, "")
            if w.get("slide") is not None:
                review(w["slide"], w_type, w_msg, w_fix)
            for s_j in w.get("slides") or []:
                review(s_j, w_type, w_msg, w_fix)
    for ci in audit_obj.get("contrast_issues") or []:
        if isinstance(ci, dict) and not ci.get("cleared_by_render") and not _design_dimmed(ci):
            review(
                ci.get("slide"), "low_contrast_text",
                f"第 {ci.get('slide')} 页文字「{str(ci.get('text') or '')[:14]}」对比度 {ci.get('ratio')}:1（正文至少 4.5:1）",
                _REVIEW_DEFAULT_FIX["low_contrast_text"],
            )
    for ov in audit_obj.get("overflow_issues") or []:
        if isinstance(ov, dict):
            review(
                ov.get("slide"), "text_overflow",
                f"第 {ov.get('slide')} 页文字溢出或掉行：「{str(ov.get('text_preview') or '')[:18]}」",
                _REVIEW_DEFAULT_FIX["text_overflow"],
            )
    # Gate checks (critic.gate_checks): empty areas, small type, chart craft; each names the slot / command to fix.
    gate_obj = audit_obj.get("gate_checks")
    advice_list: list[dict[str, Any]] = []
    for g_item in (gate_obj.get("review") or []) if isinstance(gate_obj, dict) else []:
        if isinstance(g_item, dict) and g_item.get("code"):
            if str(g_item["code"]) in SOFT_GATE_CODES or g_item.get("level") == "advice":
                advice_list.append({k: g_item.get(k) for k in ("slide", "code", "msg", "fix")})
                continue
            review(g_item.get("slide"), str(g_item["code"]), g_item.get("msg"), g_item.get("fix"))

    rendered_vqa = res.get("rendered_visual_qa") or {}
    rendered_slides = int(rendered_vqa.get("rendered_slides", 0) or 0)
    for s_v in rendered_vqa.get("flagged_slides") or []:
        if _opt_int(s_v) is not None:
            review_slides.add(int(s_v))
    for vw in rendered_vqa.get("visual_qa_warnings") or []:
        if isinstance(vw, dict) and vw.get("slide") is not None:
            vw_type = str(vw.get("type") or "visual_qa_warning")
            review(vw["slide"], vw_type, vw.get("detail"), vw.get("action") or _REVIEW_DEFAULT_FIX.get(vw_type, ""))

    visual_verified = bool(render_dir and rendered_slides > 0)
    if not visual_verified:
        reason("visual_unverified")

    below_gate = q_obj.get("pass_gate") is False
    if below_gate and not hard_list:
        try:
            q_score, q_gate = float(q_obj.get("score", 0.0)), float(q_obj.get("gate_threshold", 8.0))
        except (TypeError, ValueError):
            q_score, q_gate = 0.0, 8.0
        if q_score < q_gate:
            reason(f"quality_score:{q_obj.get('score')}<{q_obj.get('gate_threshold', 8.0)}")

    if hard_list:
        state = "blocked"
    elif review_slides:
        state = "visual_review_required"
    elif below_gate:
        state = "below_quality_gate"
    elif not visual_verified:
        state = "visual_unverified"
    else:
        state = "deliverable"

    def _pages(sl: set[int]) -> str:
        return "、".join(str(s) for s in sorted(sl)[:12])

    next_step = {
        "blocked": f"有 {len(hard_list)} 个硬问题，不能交付：按 hard_list 每条的 fix 修复"
        + (f"（第 {_pages(hard_slides)} 页）" if hard_slides else "") + "，再重跑检查",
        "visual_review_required": (
            f"第 {_pages(review_slides)} 页要改：按 review_list 每条的 fix 改（写明了改哪个槽位、spec 键或运行哪条 swap-slide），"
            "改完重跑；打开这些页的渲染图确认改好了"
        ),
        "below_quality_gate": "质量分低于门槛：按 quality_score.repair_actions 修复后重跑",
        "visual_unverified": "还没渲染核验：带 --render-dir <目录> 重跑（rewrite 或 score），看过渲染图才能交付",
        "deliverable": "可以交付",
    }[state]
    flagged = review_slides | hard_slides
    return {
        "state": state,
        "deliverable": state == "deliverable",
        "visual_verified": visual_verified,
        "flagged_slides": sorted(flagged),
        "blocking_reasons": [] if state == "deliverable" else blocking_reasons,
        "review_list": [] if state == "deliverable" else [
            {**r, "fix": r["fix"] or "打开该页渲染图核对，按 msg 修改或 swap-slide 换页"} for r in review_list
        ],
        "hard_issues": len(hard_list),
        "hard_list": hard_list,
        # advice (SOFT_GATE_CODES): worth doing, never blocking
        "advice_list": advice_list,
        "next_step": next_step,
    }


def score_presentation(
    pptx_path: str | Path | None = None,
    *,
    rewrite_result: dict[str, Any] | None = None,
    audit_report: dict[str, Any] | None = None,
    contract: dict[str, Any] | None = None,
    rendered_visual_qa: dict[str, Any] | None = None,
    render_dir: str | Path | None = None,
    mode: str = "flagship_3d",
    min_pass_score: float = 8.0,
    spec: dict[str, Any] | str | Path | None = None,
    outline_issues: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Compute standardized 10.0-point quality score, 5-dimension deductions, redline caps, and repair actions.

    `rewrite`, standalone `score` and `audit` share one evidence set: every package-derived check (faithful audit,
    contrast/overflow audit, vendor marks, visual risks) runs whenever the caller did not supply it, and the
    spec-based content-photo audit runs whenever a rewrite spec is available. `evidence` in the result lists what
    was used. The evidence is written back into the caller's dict (``rewrite_result["audit"]`` / ``audit_report``),
    together with ``hard_list`` / ``hard_issues`` from ``collect_hard_issues`` (outline errors included when
    ``outline_issues`` is given), so the delivery verdict (``delivery_verdict``) sees exactly what was scored.
    """
    pkg: Package | None = None
    size_mb = 0.0
    if pptx_path is not None and Path(pptx_path).is_file():
        p = Path(pptx_path)
        raw_bytes = p.read_bytes()
        size_mb = round(len(raw_bytes) / (1024.0 * 1024.0), 2)
        pkg = Package(raw_bytes)

    eff_mode = str((contract or {}).get("mode") or mode or "flagship_3d")

    if rewrite_result is not None:
        if not isinstance(rewrite_result.get("audit"), dict):
            rewrite_result["audit"] = {}
        audit_obj = rewrite_result["audit"]  # in place: contrast / vendor / hard evidence must reach res["audit"]
        visual_audit = dict(rewrite_result.get("visual_audit") or audit_obj.get("visual_audit") or {})
        privacy_san = dict(rewrite_result.get("privacy_sanitize") or {})
        if rendered_visual_qa is None and isinstance(rewrite_result.get("rendered_visual_qa"), dict):
            rendered_visual_qa = rewrite_result["rendered_visual_qa"]
    else:
        audit_obj = audit_report if isinstance(audit_report, dict) else {}
        visual_audit = dict(audit_obj.get("visual_audit") or {}) if isinstance(audit_obj.get("visual_audit"), dict) else {}
        privacy_san = {}


    spec_obj: dict[str, Any] | None = None
    if spec is not None:
        if isinstance(spec, dict):
            spec_obj = spec
        else:
            import json as _json

            spec_obj = _json.loads(Path(spec).read_text(encoding="utf-8"))
    # One mode for every check: the deck's own mode (contract, then spec) beats the caller's default.
    mode = str((contract or {}).get("mode") or (spec_obj or {}).get("mode") or mode or "flagship_3d")
    eff_mode = mode

    evidence: dict[str, Any] = {
        "source": "rewrite" if rewrite_result is not None else ("audit_report" if audit_obj else "package"),
        "mode": mode,
    }
    # The producers' own hard count (rewrite / faithful audit), kept across repeated scoring of the same result.
    base_hard = _opt_int(audit_obj.get("_producer_hard"))
    if base_hard is None:
        base_hard = 0 if isinstance(audit_obj.get("hard_list"), list) else int(audit_obj.get("hard_issues", 0) or 0)
    if pkg is not None and pptx_path is not None and "leak_count" not in audit_obj:
        # The rewriter's own audit (template text, vendor marks, fonts, privacy, structure) runs for `score` and
        # `audit` too, so all three commands judge the same evidence.
        from ..rewriter.faithful_rewriter import audit_faithful_pptx

        faithful_au = audit_faithful_pptx(pptx_path, contract=contract, extra_forbidden=_forbidden_words(spec_obj, contract))
        merged_lw = [w for w in (audit_obj.get("layout_warnings") or []) if isinstance(w, dict)]
        merged_lw += [w for w in (faithful_au.get("layout_warnings") or []) if isinstance(w, dict) and w not in merged_lw]
        merged_leaks = list(faithful_au.get("leaks") or [])
        merged_leaks += [lk for lk in (audit_obj.get("leaks") or []) if lk not in merged_leaks]
        merged = {
            **faithful_au,
            **{k: v for k, v in audit_obj.items() if k not in ("layout_warnings", "hard_issues", "leaks")},
            "leaks": merged_leaks,
            "layout_warnings": merged_lw,
        }
        base_hard = max(base_hard, int(faithful_au.get("hard_issues", 0) or 0))
        audit_obj.clear()
        audit_obj.update(merged)
        evidence["faithful_audit"] = "computed"
    audit_obj["_producer_hard"] = base_hard
    pkg_visual: dict[str, Any] = {}
    if pkg is not None:
        try:
            evidence["package_checks_added"] = _complete_package_evidence(
                audit_obj, pkg, mode=mode, contract=contract, visual_sink=pkg_visual
            )
        except Exception as exc:  # noqa: BLE001 - a failing extra check must not sink a finished rewrite
            evidence["package_checks_error"] = f"{type(exc).__name__}: {exc}"[:200]
    # The package auditor's text hits are judged by origin like the faithful audit's (one verdict for all commands).
    n_user = _apply_origin_verdict(audit_obj)
    if n_user:
        evidence["vendor_marks_in_user_text"] = n_user
    if rewrite_result is None:
        # Errors only the rewrite step can see (spec data that did not fit a chart, split-title clusters).
        evidence["rewrite_only_checks"] = "not_available_standalone"

    if not visual_audit and spec_obj is not None:
        from ..visuals.visual_constraints import verify_visual_assets

        visual_audit = verify_visual_assets(spec_obj, contract if contract else spec_obj.get("contract"), mode=mode)
        # Counted as hard by collect_hard_issues unless the spec allows visual warnings.
        audit_obj["visual_issues"] = int(visual_audit.get("visual_issues", 0) or 0)
        audit_obj["visual_warnings_allowed"] = bool(spec_obj.get("allow_visual_warnings", False))
        evidence["visual_audit"] = "computed_from_spec"
    elif visual_audit:
        evidence["visual_audit"] = "from_rewrite" if rewrite_result is not None else "from_audit_report"
    elif rewrite_result is None and pkg is not None:
        # No spec: the package's own pictures are still checked (lazy duplicates, unreplaced content-photo slots,
        # blank or low-resolution images) and count as hard visual issues, like the auditor's report does.
        visual_audit = dict(pkg_visual.get("visual_audit") or {}) or audit_slide_visuals(
            pkg, contract=contract, mode=mode, allow_visual_warnings=False
        )
        audit_obj["visual_audit"] = visual_audit
        audit_obj["visual_issues"] = int(visual_audit.get("visual_issues", 0) or 0)
        audit_obj.setdefault("visual_warnings_allowed", False)
        evidence["visual_audit"] = "computed_from_package"
    else:
        evidence["visual_audit"] = "unavailable_without_spec"

    if rendered_visual_qa is None and render_dir is not None and Path(render_dir).is_dir():
        slide_scenes_meta = contract.get("slide_scenes") if isinstance(contract, dict) else None
        rendered_visual_qa = analyze_rendered_slides(render_dir, slide_scenes=slide_scenes_meta, contract=contract)
    rendered_vqa = dict(rendered_visual_qa or {})

    is_custom_tpl = bool(
        (isinstance(contract, dict) and contract.get("custom_user_template"))
        or (isinstance(rewrite_result, dict) and rewrite_result.get("custom_user_template"))
    )

    dim_items: dict[str, list[dict[str, Any]]] = {
        "template_purity": [],
        "polarity_contrast": [],
        "typography_collision": [],
        "scene_structure": [],
        "visual_data_craft": [],
    }
    dim_caps = dict(DIMENSION_MAX_DEDUCTION)
    triggered_caps: list[dict[str, Any]] = []
    repair_actions: list[str] = []

    def _add_deduction(dim: str, pts: float, code: str, detail: str, slide: int | None = None, action: str | None = None) -> None:
        dim_items[dim].append({
            "slide": slide,
            "code": code,
            "points": -round(abs(pts), 2),
            "detail": detail,
        })
        if action and action not in repair_actions:
            repair_actions.append(action)

    def _trigger_cap(cap_val: float, reason: str) -> None:
        if not any(abs(c["cap"] - cap_val) < 1e-6 and c["reason"] == reason for c in triggered_caps):
            triggered_caps.append({"cap": cap_val, "reason": reason})

    # Render clearing, marked in place (``cleared_by_render`` / ``rendered_ratio``) so the deductions, the hard list
    # and the delivery verdict all read the same evidence. The static estimate guesses each backdrop from XML
    # (picture fills, custGeom rings, recoloured themes); when the rendered page shows the text readable, the pixels
    # win: either the box-level measure against the run's own colour reaches the static bar (3.0:1 for title-size
    # text, else the item's own minimum / 4.5:1), or the glyph-aligned crop check reads >= 2.8:1.
    render_root = Path(render_dir) if render_dir is not None and Path(render_dir).is_dir() else None
    lc_slide_pt = _slide_size_pt(pkg) if pkg is not None else (960.0, 540.0)
    cleared_by_render: list[dict[str, Any]] = []

    def _render_clears(item: dict[str, Any], need: float, fg_key: str) -> bool:
        if item.get("cleared_by_render"):
            return True
        if render_root is None or item.get("slide") is None:
            return False
        r_val = item.get("rendered_ratio")
        if r_val is None and item.get("box_pt"):
            r_val = _rendered_text_contrast(render_root, int(item["slide"]), item.get("box_pt"), lc_slide_pt, item.get(fg_key))
            if r_val is not None:
                item["rendered_ratio"] = round(r_val, 2)
        cleared = r_val is not None and float(r_val) >= need
        if not cleared and _is_contrast_warning_cleared_by_render(item, pkg, render_dir):
            cleared = True
            item["render_check"] = "glyph"
        if cleared:
            item["cleared_by_render"] = True
            cleared_by_render.append({
                "slide": int(item["slide"]), "text": str(item.get("text") or "")[:12], "rendered_ratio": item.get("rendered_ratio"),
            })
        return cleared

    _contrast_warn_types = ("invisible_large_text", "faint_low_contrast_text")
    raw_lw_list = [w for w in (audit_obj.get("layout_warnings") or []) if isinstance(w, dict)]
    lw_cleared: dict[tuple[Any, ...], dict[str, Any]] = {}
    for w_item in raw_lw_list:
        if w_item.get("type") not in _contrast_warn_types or w_item.get("slide") is None:
            continue
        try:
            w_pt = float(w_item.get("pt") or w_item.get("font_pt") or 0.0)
        except (TypeError, ValueError):
            w_pt = 0.0
        need_w = HARD_CONTRAST_RATIO if (w_item.get("type") == "invisible_large_text" or w_pt >= HARD_CONTRAST_MIN_PT) else 4.5
        if _render_clears(w_item, need_w, "fg_hex"):
            lw_cleared[(w_item.get("slide"), w_item.get("type"), str(w_item.get("text") or ""), tuple(w_item.get("box_pt") or ()))] = w_item
    for ci_item in audit_obj.get("contrast_issues") or []:
        if isinstance(ci_item, dict) and ci_item.get("slide") is not None:
            _render_clears(ci_item, float(ci_item.get("min") or HARD_CONTRAST_RATIO), "fg")
    if lw_cleared:
        # ``visual_risks`` may hold its own copies of the same warnings: mark them too, so every reader agrees.
        for vr in audit_obj.get("visual_risks") or []:
            if not isinstance(vr, dict):
                continue
            hit = lw_cleared.get((vr.get("slide"), vr.get("type"), str(vr.get("text") or ""), tuple(vr.get("box_pt") or ())))
            if hit is not None:
                vr["rendered_ratio"], vr["cleared_by_render"] = hit.get("rendered_ratio"), True
    if cleared_by_render:
        evidence["contrast_cleared_by_render"] = cleared_by_render[:12]
    lw_list: list[dict[str, Any]] = [
        w for w in raw_lw_list if not (w.get("type") in _contrast_warn_types and w.get("cleared_by_render"))
    ]

    vqa_list = [w for w in (rendered_vqa.get("visual_qa_warnings") or []) if isinstance(w, dict)]

    # --- Dimension 1: Template Purity (max -3.5) ---
    leaks = list(audit_obj.get("leaks") or [])
    for lk in leaks:
        sl = lk.get("slide") if isinstance(lk, dict) else None
        if isinstance(lk, dict):
            tok = str(lk.get("pattern") or lk.get("token") or lk.get("text") or "").strip()
        else:
            tok = str(lk)
        _add_deduction(
            "template_purity",
            1.5,
            "donor_text_leak",
            f"第 {sl} 页残留原模板/禁词文本: {tok}",
            slide=sl,
            action=f"S{sl or 0:02d}: " + (str(lk.get("fix")) if isinstance(lk, dict) and lk.get("fix") else f"清理或重写残留原模板文本 '{tok}'"),
        )
    # Vendor marks only the package audit found (layout / master text, shape names, theme name, tables).
    for rec in _leak_records(audit_obj):
        if rec["srcs"] != {"vendor_leaks"}:
            continue
        sl_v = rec["slide"]
        visible = rec["cls"] in _VISIBLE_LEAK_CLASSES
        _add_deduction(
            "template_purity",
            1.5 if visible else 0.5,
            "vendor_mark_leak",
            f"{'第 %s 页' % sl_v if sl_v else '整套'}残留模板商标记「{rec['token']}」（{rec['where'] or 'text'}）",
            slide=sl_v,
            action=(f"S{sl_v:02d}: " if sl_v else "") + (rec["fix"] or f"清除模板商标记「{rec['token']}」"),
        )
    if len(leaks) >= 2:
        _trigger_cap(6.5, f"多处原模板预设文本残留 ({len(leaks)} 处)")

    if pptx_path is not None and Path(pptx_path).is_file() and not privacy_san:
        priv = audit_pptx_privacy(pptx_path)
        for p_hit in (priv.get("hits") or [])[:3]:
            _add_deduction(
                "template_purity",
                1.5,
                "privacy_pii_leak",
                f"检测到未清理个人信息/机构残留: {p_hit}",
                action="运行 openppt sanitize 彻底清除作者与联系方式残留",
            )

    # Normalize visual_audit entries across both `issues` and `errors` keys
    norm_vis_entries: list[dict[str, Any]] = []
    seen_vis_sigs: set[tuple[Any, Any, str]] = set()
    for raw_ve in list(visual_audit.get("issues") or []) + list(visual_audit.get("errors") or []):
        if not isinstance(raw_ve, dict):
            continue
        v_code = str(raw_ve.get("issue") or raw_ve.get("type") or "visual_asset_defect")
        v_sl = raw_ve.get("slide")
        v_pi = raw_ve.get("pic_idx")
        v_sig = (v_sl, v_pi, v_code)
        if v_sig in seen_vis_sigs:
            continue
        seen_vis_sigs.add(v_sig)
        norm_vis_entries.append({
            "slide": int(v_sl) if v_sl is not None else None,
            "pic_idx": v_pi,
            "code": v_code,
            "detail": str(raw_ve.get("detail") or raw_ve.get("message") or "配图比例变形、低清或重复复用"),
        })

    # Cross-template splicing & navigation bar consistency checks (Dimension 1: template_purity)
    unique_deck_count = 0
    unique_deck_names: list[str] = []
    if not is_custom_tpl and isinstance(contract, dict):
        unique_deck_names = sorted({
            str(it.get("deck_name") or "").strip()
            for it in (contract.get("slide_scenes") or [])
            if isinstance(it, dict) and str(it.get("deck_name") or "").strip()
        })
        unique_deck_count = int(contract.get("unique_deck_count") or len(unique_deck_names))
        if unique_deck_count > 1:
            extra_donors = unique_deck_count - 1
            _add_deduction(
                "template_purity",
                round(0.8 * extra_donors, 2),
                "cross_template_splice",
                f"跨 {unique_deck_count} 套外部模板混拼 ({', '.join(unique_deck_names[:4])})，破坏母版视觉一致性",
                action="重新运行 openppt assemble --max-donors 0 锁定单一主母版，消除跨模板混拼",
            )
            if unique_deck_count >= 3:
                _trigger_cap(7.5, f"跨 {unique_deck_count} 套模板混拼导致全套母版严重割裂")

    if pkg is not None:
        nav_chk = _detect_ooxml_navbar_and_master_inconsistency(
            pkg,
            contract=contract,
            is_custom_user_template=is_custom_tpl,
        )
        if nav_chk.get("navbar_inconsistent"):
            nav_lbl = "左侧常驻导航栏" if nav_chk.get("kind") == "left_sidebar" else "顶部章节导航栏"
            _add_deduction(
                "template_purity",
                1.0,
                "inconsistent_navigation_bar",
                f"内页{nav_lbl}忽有忽无 (带导航页={nav_chk.get('with_nav')}, 缺失页={nav_chk.get('without_nav')})",
                action=f"重新运行 openppt assemble --max-donors 0 统一全套单一母版，确保内页{nav_lbl}一致",
            )
        elif not is_custom_tpl and unique_deck_count == 0:
            dnr_indices = {
                m_dnr.group(1)
                for part_k in pkg.parts
                if (m_dnr := re.search(r"(?:^|/)dnr(\d+)_", part_k)) is not None
            }
            ref_inner_masters = list(nav_chk.get("referenced_inner_masters") or [])
            inferred_decks = max(1 + len(dnr_indices) if dnr_indices else 1, len(ref_inner_masters) if dnr_indices else 1)
            if inferred_decks > 1:
                extra_inferred = inferred_decks - 1
                _add_deduction(
                    "template_purity",
                    round(0.8 * extra_inferred, 2),
                    "cross_template_splice",
                    f"检测到包内跨 {inferred_decks} 套外部模板拼接痕迹，母版与版式未统一",
                    action="重新运行 openppt assemble --max-donors 0 锁定单一主母版",
                )
                if inferred_decks >= 3:
                    _trigger_cap(7.5, f"跨 {inferred_decks} 套模板混拼导致母版割裂")

        logo_bleeds = _detect_persistent_corner_logo_bleed(pkg, is_custom_user_template=is_custom_tpl)
        if logo_bleeds:
            first_b = logo_bleeds[0]
            sl_b = first_b.get("slide") if isinstance(first_b, dict) else None
            tok_b = first_b.get("token") or first_b.get("source") or "logo"
            _add_deduction(
                "template_purity",
                1.5,
                "persistent_corner_logo",
                f"存在未清除的原模板校徽/机构徽标/赛事标残留 ({len(logo_bleeds)} 处, 样本: {tok_b})",
                slide=int(sl_b) if sl_b is not None else None,
                action="运行 openppt sanitize 或隐藏封面/封底/顶栏残留的原模板校徽与机构徽标",
            )
            _trigger_cap(7.5, "存在原模板校徽/机构徽标/赛事标残留")

    omitted_pic_slides: set[int] = set()
    for v_iss in norm_vis_entries:
        if v_iss["code"] == "omitted_content_photo":
            sl_p = int(v_iss["slide"] or 0)
            if sl_p not in omitted_pic_slides:
                omitted_pic_slides.add(sl_p)
                _add_deduction(
                    "template_purity",
                    1.0,
                    "omitted_content_photo",
                    f"第 {sl_p} 页存在必填内容图槽未替换也未隐藏",
                    slide=sl_p,
                    action=f"S{sl_p:02d}: 在 pics 中替换内容配图或将其加入 hide_pics",
                )
    if omitted_pic_slides:
        _trigger_cap(6.5, f"存在未处理的原项目内容图槽残留 (页码 {sorted(omitted_pic_slides)})")

    if pkg is not None:
        brand_bmp_hits = _detect_unreplaced_template_brand_bitmaps(
            pkg,
            contract=contract,
            spec_obj=spec_obj,
            is_custom_user_template=is_custom_tpl,
            omitted_pic_slides=omitted_pic_slides,
        )
        for bb_hit in brand_bmp_hits:
            sl_bb = int(bb_hit["slide"])
            _add_deduction(
                "template_purity",
                1.5,
                "unreplaced_template_brand_bitmap",
                (
                    f"第 {sl_bb} 页 ({bb_hit['scene']}) 残留未替换原模板品牌/口号主视觉位图 "
                    f"({bb_hit['media']}, 占画面 {bb_hit['area_pct']:.1f}%)"
                ),
                slide=sl_bb,
                action=f"S{sl_bb:02d}: 替换或隐藏原模板预设品牌/标语位图 ({bb_hit['media']})",
            )
            _trigger_cap(6.8, f"第 {sl_bb} 页残留未替换的原模板品牌/口号主视觉位图")

    # --- Dimension 2: Polarity & Contrast (max -2.0) ---
    invisible_text_slides: dict[int, dict[str, Any]] = {}
    for lw in lw_list:
        if lw.get("type") == "invisible_large_text" and lw.get("slide") is not None and not _design_dimmed(lw):
            sl_inv = int(lw["slide"])
            invisible_text_slides.setdefault(sl_inv, lw)

    # Build deck scene & luminance context to exempt intentional unified transition slides (cover/toc/section_divider/closing)
    slide_scenes_list = (contract.get("slide_scenes") if isinstance(contract, dict) else None) or []
    has_contract_scenes = bool(slide_scenes_list)
    scene_meta_by_no = {
        int(it["slide"]): it
        for it in slide_scenes_list
        if isinstance(it, dict) and "slide" in it
    }
    scene_by_no_pol = {s_i: str(it.get("target_scene") or "") for s_i, it in scene_meta_by_no.items()}
    anchor_deck_pol, udc_pol = _extract_anchor_deck_name(slide_scenes_list, contract)
    if unique_deck_count > 0:
        udc_pol = max(udc_pol, unique_deck_count)

    ooxml_lums_map: dict[int, float] = {}
    single_master_ooxml = True
    if pkg is not None:
        ooxml_lums_map, inferred_sc_map, single_master_ooxml = _resolve_ooxml_slide_lums_and_scenes(pkg, contract=contract)
        for s_i, sc_inf in inferred_sc_map.items():
            if not scene_by_no_pol.get(s_i):
                scene_by_no_pol[s_i] = sc_inf

    vqa_lums_by_no = {
        int(m_it["slide"]): float(m_it["median_lum"])
        for m_it in (rendered_vqa.get("metrics") or [])
        if isinstance(m_it, dict) and m_it.get("slide") is not None and m_it.get("median_lum") is not None
    }
    divider_lums_all = [
        vqa_lums_by_no.get(s_i, ooxml_lums_map.get(s_i, 0.5))
        for s_i, sc_v in scene_by_no_pol.items()
        if sc_v == "section_divider" and (s_i in vqa_lums_by_no or s_i in ooxml_lums_map)
    ]

    polarity_outlier_slides: set[int] = set()
    for vw in vqa_list:
        if vw.get("type") == "rendered_polarity_outlier" and vw.get("slide") is not None:
            sl_cand = int(vw["slide"])
            sc_cand = scene_by_no_pol.get(sl_cand) or str(vw.get("scene") or "")
            if (has_contract_scenes or pkg is not None or sc_cand in _TRANSITION_SCENES) and _is_exempt_structural_polarity_slide(
                sl_cand,
                target_scene=sc_cand,
                slide_meta=scene_meta_by_no.get(sl_cand),
                anchor_deck_name=anchor_deck_pol,
                unique_deck_count=udc_pol,
                has_contract_scenes=has_contract_scenes,
                single_master_ooxml=single_master_ooxml,
                divider_lums=divider_lums_all,
                verified_invisible_slides=set(invisible_text_slides),
            ):
                continue
            polarity_outlier_slides.add(sl_cand)

    if pkg is not None and not polarity_outlier_slides and int(rendered_vqa.get("rendered_slides", 0) or 0) == 0:
        for out_item in _detect_ooxml_polarity_outliers(
            pkg,
            contract=contract,
            verified_invisible_slides=set(invisible_text_slides),
        ):
            polarity_outlier_slides.add(int(out_item["slide"]))

    for sl_pol in sorted(polarity_outlier_slides):
        _add_deduction(
            "polarity_contrast",
            1.5,
            "polarity_white_or_dark_bomb",
            f"第 {sl_pol} 页背景明暗极性与整套严重冲突（版式极性异常）",
            slide=sl_pol,
            action=f"S{sl_pol:02d}: 运行 openppt swap-slide --slide {sl_pol} 换回同明暗极性的主母版页",
        )
        _trigger_cap(6.5, f"第 {sl_pol} 页出现整页明暗极性崩坏（版式极性异常）")

    for sl_inv in sorted(invisible_text_slides):
        inv_w = invisible_text_slides[sl_inv]
        _add_deduction(
            "polarity_contrast",
            1.5,
            "invisible_large_text",
            str(inv_w.get("detail") or f"第 {sl_inv} 页主标题/大字与局部背景对比度 < 1.45:1 发生隐身"),
            slide=sl_inv,
            action=f"S{sl_inv:02d}: 修正隐身大字颜色（如白底白字改为深色主色、暗底黑字改为亮白字）确保对比度 >= 4.5:1",
        )
        _trigger_cap(6.5, f"第 {sl_inv} 页主标题/大字与局部真实背景对比度 < 1.45:1 发生隐身")

    invisible_hits, invisible_suspects = _invisible_text_hits(
        audit_obj,
        lw_list,
        render_dir=render_root,
        slide_pt=lc_slide_pt,
    )
    if invisible_suspects:
        evidence["invisible_text_unconfirmed"] = invisible_suspects[:6]
    for sl_iv, hit in sorted(invisible_hits.items()):
        if sl_iv in invisible_text_slides:
            continue  # the page's invisible_large_text deduction already covers it (the hard item stays)
        _add_deduction(
            "polarity_contrast",
            1.0,
            "invisible_title_text",
            f"第 {sl_iv} 页 {hit['pt']:.0f}pt 文字「{hit['text']}」与底色几乎同色 (对比度 {hit['ratio']:.2f}:1)，白字白底不可读",
            slide=sl_iv,
            action=f"S{sl_iv:02d}: 该页丢了原模板的深色页眉/底板，运行 openppt swap-slide --slide {sl_iv} 换回主模板同版式页",
        )
    if invisible_hits:
        _trigger_cap(6.5, f"白字白底/文字与底色同色 (页码 {sorted(invisible_hits)})")

    low_contrast_slides: set[int] = set()
    kept_contrast: list[dict[str, Any]] = [
        ci
        for ci in (audit_obj.get("contrast_issues") or [])
        if isinstance(ci, dict) and ci.get("slide") is not None and not ci.get("cleared_by_render")
    ]
    for ci in kept_contrast:
        if _design_dimmed(ci):
            continue  # a faded chapter-highlight entry on a divider page: the template's design
        low_contrast_slides.add(int(ci["slide"]))
    for lw in lw_list:
        if lw.get("type") == "faint_low_contrast_text" and lw.get("slide") is not None:
            if _design_dimmed(lw):
                continue
            low_contrast_slides.add(int(lw["slide"]))
    low_contrast_slides -= set(invisible_hits) | set(invisible_text_slides)
    # Hard: rendered-blank title text, and >= 18 pt text below 3.0:1 that no render cleared.
    unreadable = [
        {"slide": s_iv, "pt": hit["pt"], "ratio": hit["ratio"], "text": hit["text"], "bg": "", "rendered": True}
        for s_iv, hit in sorted(invisible_hits.items())
    ]
    have_unread = {(u["slide"], str(u["text"])[:12]) for u in unreadable}
    for u in _derive_unreadable(audit_obj):
        if u["slide"] not in invisible_hits and (u["slide"], str(u["text"])[:12]) not in have_unread:
            unreadable.append(u)
    audit_obj["unreadable_text"] = unreadable
    lc_samples: dict[int, list[str]] = {}
    for ci in kept_contrast:
        if ci.get("text") and not _design_dimmed(ci):
            lc_samples.setdefault(int(ci["slide"]), []).append(f"「{str(ci['text'])[:12]}」{ci.get('ratio')}:1")
    lc_scene = {
        int(sc.get("slide", 0) or 0): str(sc.get("target_scene") or "")
        for sc in ((contract or {}).get("slide_scenes") or [])
        if isinstance(sc, dict)
    }
    for sl_lc in sorted(low_contrast_slides):
        where = "、".join(lc_samples.get(sl_lc, [])[:3])
        hint = (
            "；若是仅高亮单章的灰色过渡目录页，用 swap-slide 换成全亮总目录页"
            if lc_scene.get(sl_lc) == "toc"
            else "：把这些文字改成与底色反差足够的颜色（槽位写 {\"t\": \"文字\", \"col\": \"RRGGBB\"}），或换短文本避开浅色图形"
        )
        _add_deduction(
            "polarity_contrast",
            0.4,
            "low_contrast_text",
            f"第 {sl_lc} 页存在低对比度难辨识文字（暗底深字或浅底灰字）" + (f"：{where}" if where else ""),
            slide=sl_lc,
            action=f"S{sl_lc:02d}: 修正低对比文字" + (f" {where}" if where else "") + hint,
        )

    # --- Dimension 3: Typography & Collision Hygiene (max -2.0) ---
    crushed_tbl_slides: set[int] = set()
    for lw in lw_list:
        wtype = str(lw.get("type") or "")
        sl_w = int(lw["slide"]) if lw.get("slide") is not None else None
        if wtype == "picture_occludes_text":
            _add_deduction(
                "typography_collision",
                0.5,
                "picture_occludes_text",
                str(lw.get("detail") or f"第 {sl_w} 页图片遮挡或叠压正文文字"),
                slide=sl_w,
                action=f"S{sl_w or 0:02d}: 将压字图片加入 hide_pics、换用透明抠图或更换图文分离版式",
            )
            _trigger_cap(6.5, f"第 {sl_w} 页正文与高纹理/不透明图片严重叠压遮挡")
        elif wtype == "empty_table_highlight_column":
            _add_deduction(
                "typography_collision",
                1.5,
                "empty_table_highlight_column",
                str(lw.get("detail") or f"第 {sl_w} 页对比表高亮产品列被清空"),
                slide=sl_w,
                action=f"S{sl_w or 0:02d}: 恢复并填写表侧高亮列槽位，切勿将其放入 hide_slots",
            )
            _trigger_cap(6.5, f"第 {sl_w} 页对比表高亮列整列空白")
        elif wtype == "crushed_or_gantt_table" and sl_w not in crushed_tbl_slides:
            if sl_w is not None:
                crushed_tbl_slides.add(sl_w)
            _add_deduction(
                "typography_collision",
                1.2,
                "crushed_or_gantt_table",
                str(lw.get("detail") or f"第 {sl_w} 页表格数据列被压扁或误用超宽甘特表"),
                slide=sl_w,
                action=f"S{sl_w or 0:02d}: 运行 openppt swap-slide --slide {sl_w or 0} --scene comparison_table 更换为 <=8 列的正常对比矩阵页",
            )
            _trigger_cap(6.5, f"第 {sl_w} 页表格列宽严重压扁 (<28pt) 或误用超宽甘特表")

    for cl_iss in (audit_obj.get("cluster_char_issues") or []):
        if isinstance(cl_iss, dict) and not _real_cluster_issue(cl_iss):
            continue
        sl_c = int(cl_iss.get("slide") or 0) if isinstance(cl_iss, dict) else None
        _add_deduction(
            "typography_collision",
            0.5,
            "char_cluster_defect",
            str(cl_iss.get("detail") if isinstance(cl_iss, dict) else cl_iss),
            slide=sl_c,
            action=f"S{sl_c or 0:02d}: 向单字合并主槽填入完整自然短语，禁止逐框填重复单字",
        )

    # Overflow is counted per slide (at most 2 hits each) so one dense page cannot sink the whole deck.
    overflow_by_slide: dict[int, list[dict[str, Any]]] = {}
    for ov in (audit_obj.get("overflow_issues") or []):
        if isinstance(ov, dict):
            overflow_by_slide.setdefault(int(ov.get("slide") or 0), []).append(ov)
    for sl_o, ovs in sorted(overflow_by_slide.items()):
        for ov in ovs[:2]:
            _add_deduction(
                "typography_collision",
                0.2,
                "text_overflow_or_wrap",
                f"第 {sl_o} 页文本框溢出或掉行 ({ov.get('text_preview') or ''}；本页共 {len(ovs)} 处)",
                slide=sl_o,
                action=f"S{sl_o:02d}: 按 budget_u 精简字数消除换行溢出",
            )
    for lw in lw_list:
        if lw.get("type") == "slide_text_overcrowded" and lw.get("slide") is not None:
            sl_ov = int(lw["slide"])
            _add_deduction(
                "typography_collision",
                0.2,
                "slide_overcrowded",
                str(lw.get("detail") or f"第 {sl_ov} 页文字过密"),
                slide=sl_ov,
                action=f"S{sl_ov:02d}: 精简每槽文案或拆分为两页展示",
            )

    if pkg is not None:
        for sym_def in _detect_layout_symmetry_and_copy_defects(pkg):
            _add_deduction(
                str(sym_def["dim"]),
                float(sym_def["pts"]),
                str(sym_def["code"]),
                str(sym_def["detail"]),
                slide=int(sym_def["slide"]),
                action=str(sym_def["action"]),
            )
        for pic_nav_def in _detect_crushed_content_pics_and_nav_collisions(
            pkg,
            contract=contract,
            is_custom_user_template=is_custom_tpl,
        ):
            _add_deduction(
                str(pic_nav_def["dim"]),
                float(pic_nav_def["pts"]),
                str(pic_nav_def["code"]),
                str(pic_nav_def["detail"]),
                slide=int(pic_nav_def["slide"]),
                action=str(pic_nav_def["action"]),
            )
            if pic_nav_def["code"] == "crushed_or_distorted_content_pic" and pic_nav_def.get("extreme"):
                _trigger_cap(7.7, f"第 {pic_nav_def['slide']} 页内容配图长宽比或尺寸严重挤压成细条")

    # --- Dimension 4: Scene & Structural Fit (max -1.5) ---
    dead_block_slides: dict[int, dict[str, Any]] = {}
    fake_divider_slides: dict[int, dict[str, Any]] = {}
    diagram_toc_slides: dict[int, dict[str, Any]] = {}
    divider_jump_items: list[dict[str, Any]] = []
    cloned_dense_div_items: list[dict[str, Any]] = []

    for lw in lw_list:
        ltype = str(lw.get("type") or "")
        if ltype == "dead_color_block" and lw.get("slide") is not None:
            dead_block_slides.setdefault(int(lw["slide"]), lw)
        elif ltype == "fake_section_divider" and lw.get("slide") is not None:
            fake_divider_slides.setdefault(int(lw["slide"]), lw)
        elif ltype == "diagram_or_data_as_toc" and lw.get("slide") is not None:
            diagram_toc_slides.setdefault(int(lw["slide"]), lw)
        elif ltype == "divider_number_disorder":
            divider_jump_items.append(lw)
        elif ltype == "cloned_dense_section_divider":
            cloned_dense_div_items.append(lw)
    for vw in vqa_list:
        if vw.get("type") == "cloned_dense_section_divider":
            cloned_dense_div_items.append(vw)
    # Native dividers of one template look alike by design (same photo band, different page): they are no clones.
    _prov = {
        int(r["slide"]): (str(r.get("deck_name") or ""), r.get("orig_p"))
        for r in ((contract or {}).get("slide_scenes") or [])
        if isinstance(r, dict) and isinstance(r.get("slide"), int)
    }

    def _native_distinct(item: dict[str, Any]) -> bool:
        nos = [int(s) for s in (item.get("slides") or [item.get("slide")]) if isinstance(s, int)]
        prov = [_prov.get(s) for s in nos]
        if len(nos) < 2 or any(p is None or p[1] is None for p in prov):
            return False
        return len({p[0] for p in prov}) == 1 and len({p[1] for p in prov}) == len(prov)

    cloned_dense_div_items = [it for it in cloned_dense_div_items if not _native_distinct(it)]

    if not cloned_dense_div_items and len(fake_divider_slides) >= 2:
        cloned_dense_div_items.append({
            "slide": min(fake_divider_slides),
            "slides": sorted(fake_divider_slides),
            "type": "cloned_dense_section_divider",
            "detail": f"多张章节过渡页 {sorted(fake_divider_slides)} 重复使用高密度内容版式 (>=7 个槽位/组件)",
        })
    elif not cloned_dense_div_items and pkg is not None and render_dir is not None and not is_custom_tpl:
        # Cross-check rendered 64x36 pixel similarity across section_divider slides containing >=5 body/card shapes
        div_candidates = [s_i for s_i, sc_v in sorted(scene_by_no_pol.items()) if sc_v == "section_divider"]
        if len(div_candidates) >= 2:
            from ..rewriter.slot_contract import _iter_tree_world

            slides_pkg = pkg.slides()
            div_thumbs_check: dict[int, np.ndarray] = {}
            for s_div in div_candidates:
                if s_div < 1 or s_div > len(slides_pkg):
                    continue
                tr_d = pkg.xml(slides_pkg[s_div - 1]).find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
                if tr_d is None:
                    continue
                vis_nodes = [
                    1
                    for ln_d, el_d, bx_d in _iter_tree_world(tr_d)
                    if bx_d[2] >= 18.0
                    and bx_d[3] >= 18.0
                    and (bx_d[2] * bx_d[3]) < 0.62 * 960.0 * 540.0
                    and (
                        ln_d in ("pic", "graphicFrame")
                        or (ln_d == "sp" and bool("".join(t.text or "" for t in el_d.findall(f".//{{{A_NS}}}t")).strip()))
                    )
                ]
                if len(vis_nodes) < 6:
                    continue
                p_div = _find_rendered_slide_png(render_dir, s_div)
                if p_div is not None:
                    try:
                        with Image.open(p_div) as im_d:
                            div_thumbs_check[s_div] = np.asarray(
                                im_d.convert("RGB").resize((64, 36), Image.Resampling.BILINEAR),
                                dtype=np.float32,
                            )
                    except Exception:
                        pass
            if len(div_thumbs_check) >= 2:
                d_keys = sorted(div_thumbs_check)
                for ia in range(len(d_keys)):
                    for ib in range(ia + 1, len(d_keys)):
                        cs_d, ms_d = _divider_non_num_similarity_64x36(div_thumbs_check[d_keys[ia]], div_thumbs_check[d_keys[ib]])
                        if max(cs_d, ms_d) >= 0.94:
                            cloned_dense_div_items.append({
                                "slide": d_keys[ia],
                                "slides": [d_keys[ia], d_keys[ib]],
                                "type": "cloned_dense_section_divider",
                                "detail": (
                                    f"章节过渡页 {[d_keys[ia], d_keys[ib]]} 含密集正文/卡片且渲染外观高度雷同 "
                                    f"(64x36 相似度 {max(cs_d, ms_d):.2f} >= 0.94)"
                                ),
                            })
                            break
                    if cloned_dense_div_items:
                        break

    for sl_db in sorted(dead_block_slides):
        db_w = dead_block_slides[sl_db]
        _add_deduction(
            "scene_structure",
            1.0,
            "dead_color_block",
            str(db_w.get("detail") or f"第 {sl_db} 页残留大面积高饱和纯色死块"),
            slide=sl_db,
            action=f"S{sl_db:02d}: 移除未暴露的大面积纯色占位死块或运行 openppt swap-slide --slide {sl_db} 换页",
        )
        _trigger_cap(6.5, f"第 {sl_db} 页残留未替换的大面积高饱和纯色死块")

    for sl_fd in sorted(fake_divider_slides):
        fd_w = fake_divider_slides[sl_fd]
        _add_deduction(
            "scene_structure",
            0.6,
            "fake_section_divider",
            str(fd_w.get("detail") or f"第 {sl_fd} 页伪章节过渡页（实为高密度表格/图表/多图内容页）"),
            slide=sl_fd,
            action=f"S{sl_fd:02d}: 运行 openppt swap-slide --slide {sl_fd} --scene section_divider 换为纯净章节过渡页",
        )
    if fake_divider_slides:
        _trigger_cap(7.2, f"章节过渡页误用高密度内容版式 (页码 {sorted(fake_divider_slides)})")

    cloned_dense_div_items = [it for it in cloned_dense_div_items if not _native_distinct(it)]
    if cloned_dense_div_items:
        cd_w = cloned_dense_div_items[0]
        sl_cd = int(cd_w["slide"]) if cd_w.get("slide") is not None else None
        _add_deduction(
            "scene_structure",
            1.0,
            "cloned_dense_section_divider",
            str(cd_w.get("detail") or "多张章节过渡页重复克隆同一高密度内容卡片版式"),
            slide=sl_cd,
            action=cloned_divider_fix([int(x) for x in (cd_w.get("slides") or ([sl_cd] if sl_cd else []))]),
        )
        _trigger_cap(6.8, "多张章节过渡页重复克隆高密度内容卡片页")

    for sl_dt in sorted(diagram_toc_slides):
        dt_w = diagram_toc_slides[sl_dt]
        _add_deduction(
            "scene_structure",
            0.8,
            "diagram_or_data_as_toc",
            str(dt_w.get("detail") or f"第 {sl_dt} 页目录页误用流程图或数据表版式"),
            slide=sl_dt,
            action=f"S{sl_dt:02d}: 运行 openppt swap-slide --slide {sl_dt} --scene toc 更换为标准章节目录页",
        )
    if diagram_toc_slides:
        _trigger_cap(7.2, f"目录页误用非目录流程图或数据表版式 (页码 {sorted(diagram_toc_slides)})")

    if divider_jump_items:
        dj_w = divider_jump_items[0]
        sl_dj = int(dj_w["slide"]) if dj_w.get("slide") is not None else None
        _add_deduction(
            "scene_structure",
            0.6,
            "divider_number_disorder",
            str(dj_w.get("detail") or "章节过渡页大数字编号出现跳号或倒序"),
            slide=sl_dj,
            action="统一所有 section_divider 页母版并按 01/02/03 严格单调递增重编号",
        )

    scene_mismatch_slides: set[int] = set()
    for sm in (audit_obj.get("scene_mismatches") or []):
        if isinstance(sm, dict) and sm.get("slide") is not None:
            scene_mismatch_slides.add(int(sm["slide"]))
    structure_redline_slides: dict[int, str] = {}
    if isinstance(contract, dict) and contract.get("slides") and not is_custom_tpl:
        from ..scene_bank.scene_validator import verify_contract_scene_structures
        for sc_iss in verify_contract_scene_structures(contract):
            if sc_iss.get("slide") is not None:
                if sc_iss.get("basis") == "text":
                    # Text volume in the contract is assembly-time template text: report it, do not deduct.
                    evidence.setdefault("scene_text_warnings", []).append(
                        {"slide": int(sc_iss["slide"]), "reason": str(sc_iss.get("reason") or "")}
                    )
                    continue
                scene_mismatch_slides.add(int(sc_iss["slide"]))
                # Only table/chart/photo evidence is a redline: text volume in the contract is the template's
                # placeholder text from assembly time, not what was finally written. User templates only deduct.
                if (
                    sc_iss.get("reason") in _STRUCTURE_REDLINE_REASONS
                    and sc_iss.get("basis", "structure") == "structure"
                    and not is_custom_tpl
                ):
                    structure_redline_slides[int(sc_iss["slide"])] = str(sc_iss["reason"])
    if structure_redline_slides:
        _trigger_cap(
            7.5,
            "假过渡页/假目录/甘特表冒充对比表 ("
            + ", ".join(f"S{k:02d} {v}" for k, v in sorted(structure_redline_slides.items()))
            + ")",
        )

    deck_names = _contract_deck_names(contract)
    if len(deck_names) > 1:
        policy = (contract or {}).get("assembly_policy") if isinstance(contract, dict) else None
        anchor_name = str(((contract or {}).get("anchor_deck") or {}).get("name") or "") if isinstance(contract, dict) else ""
        accepted = set((policy or {}).get("accepted_donor_decks") or []) if isinstance(policy, dict) else set()
        # Opt-in: --max-donors > 0 at assembly, or every borrowed page came from an explicit swap-slide --donor.
        opted_in = isinstance(policy, dict) and (
            int(policy.get("max_donors") or 0) > 0
            or (bool(accepted) and {n for n in deck_names if n != anchor_name} <= accepted)
        )
        # The v0.6.1 planners fill a TOC / closing the anchor lacks with a real page of a same-family template even at
        # --max-donors 0 (and borrow real dividers at 1). Only structure pages from other templates is that planner
        # policy, not a free mix: template_purity already deducts it, it is no redline.
        scene_rows = [it for it in (contract or {}).get("slide_scenes") or [] if isinstance(it, dict)]
        anchor_eff = anchor_name or next(
            (str(it.get("deck_name") or "").strip() for it in scene_rows if int(it.get("slide") or 0) == 1), ""
        )
        foreign_rows = [
            it for it in scene_rows
            if str(it.get("deck_name") or "").strip() and str(it.get("deck_name") or "").strip() != anchor_eff
        ]
        skeleton_only_borrow = bool(anchor_eff) and bool(foreign_rows) and all(
            str(it.get("target_scene") or "") in ("toc", "section_divider", "closing") for it in foreign_rows
        )
        opted_in = opted_in or skeleton_only_borrow
        # The points for mixing are taken once, in template_purity (`cross_template_splice`, -0.8 per extra deck);
        # this item only records the mix here when that deduction already covers it.
        _add_deduction(
            "scene_structure",
            0.0 if unique_deck_count > 1 else 0.6,
            "mixed_template_decks",
            f"整套混用了 {len(deck_names)} 套模板的页面: {', '.join(deck_names[:4])}"
            + ("（扣分计入 template_purity.cross_template_splice）" if unique_deck_count > 1 else ""),
            action="重新 assemble（默认 --max-donors 0 只用一套模板），或对外来页运行 swap-slide 换回主模板页",
        )
        if not opted_in:
            # Mixing without an explicit --max-donors opt-in (legacy auto-raise or anchor-only violation) is a redline.
            _trigger_cap(7.5, f"混拼 {len(deck_names)} 套模板，页眉/导航/配色风格不统一")
    evidence["template_decks"] = len(deck_names) if deck_names else None

    if pkg is not None:
        for mm in _detect_toc_divider_mismatch(pkg, contract):
            _add_deduction(
                "scene_structure",
                0.3,
                "toc_divider_mismatch",
                mm["detail"],
                slide=int(mm["slide"]),
                action=f"S{int(mm['slide']):02d}: 过渡页标题与目录章节保持一致（同步改目录项或改过渡页标题）",
            )
    for sl_sm in sorted(scene_mismatch_slides - set(fake_divider_slides) - set(diagram_toc_slides)):
        _add_deduction(
            "scene_structure",
            0.6,
            "scene_structure_mismatch",
            f"第 {sl_sm} 页母版物理结构与目标场景不匹配",
            slide=sl_sm,
            action=f"S{sl_sm:02d}: 运行 openppt swap-slide --slide {sl_sm} 更换为结构匹配的版式页",
        )

    void_or_frame_slides: set[int] = set()
    stark_orphan_frame_slides: set[int] = set()
    for lw in lw_list:
        if lw.get("type") in ("orphan_empty_frame", "hollow_slide_low_coverage") and lw.get("slide") is not None:
            s_vf = int(lw["slide"])
            void_or_frame_slides.add(s_vf)
            if lw.get("type") == "orphan_empty_frame":
                stark_orphan_frame_slides.add(s_vf)
    for hs in (audit_obj.get("hollow_slides") or []):
        if isinstance(hs, dict) and hs.get("slide") is not None:
            void_or_frame_slides.add(int(hs["slide"]))
    for vw in vqa_list:
        if vw.get("type") in (
            "rendered_orphan_white_box",
            "rendered_nearly_empty_slide",
            "rendered_half_slide_blank",
            "rendered_bottom_half_blank",
        ) and vw.get("slide") is not None:
            s_rv = int(vw["slide"])
            void_or_frame_slides.add(s_rv)
            if vw.get("type") == "rendered_orphan_white_box":
                stark_orphan_frame_slides.add(s_rv)

    for sl_vf in sorted(void_or_frame_slides):
        _add_deduction(
            "scene_structure",
            0.4,
            "void_or_orphan_empty_frame",
            f"第 {sl_vf} 页存在隐藏图片遗留的空白底框或大面积空洞留白",
            slide=sl_vf,
            action=f"S{sl_vf:02d}: 补充配图/移除遗留空白外框，或运行 openppt swap-slide --slide {sl_vf} 换用紧凑版式",
        )
    if stark_orphan_frame_slides:
        _trigger_cap(6.5, f"暗场页面遗留刺眼空白框 (页码 {sorted(stark_orphan_frame_slides)})")

    seen_logic_codes: set[tuple[str, int | None]] = set()
    for lw in lw_list:
        ltype_logic = str(lw.get("type") or "")
        sl_logic_opt = int(lw["slide"]) if lw.get("slide") is not None else None
        if ltype_logic == "section_number_disorder" and sl_logic_opt is not None:
            _add_deduction(
                "scene_structure",
                0.3,
                "section_number_disorder",
                str(lw.get("detail") or f"第 {sl_logic_opt} 页章节编号跳号或与目录不一致"),
                slide=sl_logic_opt,
                action=f"S{sl_logic_opt:02d}: 校对跨页章节序号与目录页保持严格递增一致",
            )
        elif ltype_logic == "non_monotonic_divider_numbers":
            if ("non_monotonic_divider_numbers", None) in seen_logic_codes:
                continue
            seen_logic_codes.add(("non_monotonic_divider_numbers", None))
            _add_deduction(
                "scene_structure",
                0.8,
                "non_monotonic_divider_numbers",
                str(lw.get("detail") or "章节过渡页编号重复、跳号或非单调递增"),
                slide=sl_logic_opt,
                action="将所有 section_divider 过渡页章节号按 01 -> 02 -> 03 严格单调递增重写",
            )
            _trigger_cap(7.5, "章节过渡页序号重复、跳号或乱序")
        elif ltype_logic == "non_monotonic_toc_numbers":
            if ("non_monotonic_toc_numbers", sl_logic_opt) in seen_logic_codes:
                continue
            seen_logic_codes.add(("non_monotonic_toc_numbers", sl_logic_opt))
            _add_deduction(
                "scene_structure",
                0.6,
                "non_monotonic_toc_numbers",
                str(lw.get("detail") or "目录页章节序号跳号、重复或乱序"),
                slide=sl_logic_opt,
                action=f"S{sl_logic_opt or 2:02d}: 修正目录页章节徽标序号为连续递增的 01..0N，隐藏未使用的多余条目",
            )
            _trigger_cap(7.5, f"第 {sl_logic_opt or 2} 页目录章节序号跳号或乱序")
        elif ltype_logic == "toc_divider_order_mismatch":
            if ("toc_divider_order_mismatch", None) in seen_logic_codes:
                continue
            seen_logic_codes.add(("toc_divider_order_mismatch", None))
            _add_deduction(
                "scene_structure",
                0.8,
                "toc_divider_order_mismatch",
                str(lw.get("detail") or "目录章节顺序与章节过渡页实际出现顺序颠倒或错位"),
                slide=sl_logic_opt,
                action="对齐目录页章节标题顺序与各 section_divider 过渡页标题顺序，保持 1:1 严格一致",
            )
            _trigger_cap(7.4, "目录章节顺序与章节过渡页实际顺序颠倒")
        elif ltype_logic in ("empty_section_divider", "orphan_trailing_divider"):
            _add_deduction(
                "scene_structure",
                0.8,
                ltype_logic,
                str(lw.get("detail") or "章节过渡页后缺少正文支撑页"),
                slide=sl_logic_opt,
                action=f"S{sl_logic_opt or 0:02d}: 为该章节补充正文页或移除无正文的空置/末尾过渡页",
            )
            _trigger_cap(7.2, f"第 {sl_logic_opt or 0} 页出现无正文支撑的连续或末尾悬空章节过渡页")
        elif ltype_logic in ("missing_section_divider", "toc_divider_count_mismatch"):
            _add_deduction(
                "scene_structure",
                0.8,
                ltype_logic,
                str(lw.get("detail") or "章节过渡页缺失或与目录章节数不匹配"),
                slide=sl_logic_opt,
                action=(
                    f"S{sl_logic_opt or 0:02d}: 确保「目录章节数 = section_divider 过渡页数 = 正文主章号」严格 1:1 对齐（补齐缺失章节过渡页，或隐藏目录多余章节槽位）"
                ),
            )
            _trigger_cap(7.5, "目录章节数与章节过渡页数量不匹配或缺失过渡页")
        elif ltype_logic == "narrative_order_inversion":
            _add_deduction(
                "scene_structure",
                0.8 if lw.get("structural_sequence_error") else 0.5,
                "narrative_order_inversion",
                str(lw.get("detail") or "页面叙事逻辑顺序错位"),
                slide=sl_logic_opt,
                action=(
                    f"S{sl_logic_opt or 0:02d}: 修正封面/目录/过渡页/封底及章节叙事页面顺序（封面置顶、目录置于前3页且在过渡页之前、封底置末）"
                ),
            )
            _trigger_cap(7.2, f"第 {sl_logic_opt or 0} 页页面顺序错乱")

    # Deck-wide numbering consistency (see auditor.audit_deck_numbering): -0.3 per slide, at most -0.9 per type.
    numbering_actions = {
        "toc_number_mismatch": "按目录条目顺序重排编号（1..k，每项一个、不重复不缺号）",
        "title_prefix_mixed": "统一内容页标题的章节编号：要么全部带同一种编号格式，要么全部去掉",
        "divider_number_mismatch": "让过渡页编号与目录页对应章节的编号一致",
    }
    numbering_seen: set[tuple[str, int]] = set()
    numbering_pts: dict[str, float] = {}
    toc_bad_slides: list[int] = []
    for lw in lw_list:
        t_nb = str(lw.get("type") or "")
        if t_nb not in numbering_actions or lw.get("slide") is None:
            continue
        try:
            sl_nb = int(lw["slide"])
        except (TypeError, ValueError):
            continue
        if (t_nb, sl_nb) in numbering_seen:
            continue
        numbering_seen.add((t_nb, sl_nb))
        if t_nb == "toc_number_mismatch":
            toc_bad_slides.append(sl_nb)
        if numbering_pts.get(t_nb, 0.0) >= 0.9 - 1e-6:
            continue
        numbering_pts[t_nb] = numbering_pts.get(t_nb, 0.0) + 0.3
        _add_deduction(
            "scene_structure",
            0.3,
            t_nb,
            str(lw.get("detail") or f"第 {sl_nb} 页编号与全篇不一致"),
            slide=sl_nb,
            action=f"S{sl_nb:02d}: {numbering_actions[t_nb]}",
        )
    if toc_bad_slides:
        _trigger_cap(7.5, f"目录章节编号错乱 (页码 {sorted(toc_bad_slides)})")

    # --- Dimension 5: Visual & Data Craft (max -1.0) ---
    for v_iss in norm_vis_entries:
        if v_iss["code"] != "omitted_content_photo":
            sl_vi = v_iss["slide"]
            _add_deduction(
                "visual_data_craft",
                0.3,
                v_iss["code"],
                v_iss["detail"],
                slide=sl_vi,
                action=f"S{sl_vi or 0:02d}: 更换比例匹配、无重复的高清主题配图",
            )

    dup_charts = list(audit_obj.get("duplicate_charts") or [])
    for dc in dup_charts:
        sls_dc = dc.get("slides") if isinstance(dc, dict) else None
        _add_deduction(
            "visual_data_craft",
            0.5,
            "duplicate_chart_data",
            f"多张图表复用了完全相同的数据序列 (页码 {sls_dc})",
            action=f"为页码 {sls_dc} 的不同图表分别绑定独立的真实指标数据",
        )
    for lw in lw_list:
        if lw.get("type") == "duplicate_chart_data" and not dup_charts:
            _add_deduction(
                "visual_data_craft",
                0.5,
                "duplicate_chart_data",
                str(lw.get("detail") or "检测到重复图表数据"),
                action="为每张图表填入互不重复的真实指标序列",
            )

    if size_mb > 30.0 and eff_mode != "scientific":
        _add_deduction(
            "visual_data_craft",
            0.2,
            "package_size_bloat",
            f"成品文件体积偏大 ({size_mb:.1f} MB > 30 MB)",
            action="按槽位尺寸下采样超大外部图片并剥离未引用媒体",
        )

    # --- Delivery-gate checks (gate_checks): empty areas, small type, TOC chapters missing in the body, chart craft.
    # Written back as audit["gate_checks"] so the verdict (review_list / hard_list) reads what was scored. Every such
    # defect caps the score below the 8.0 gate: a deck that looks poor is never "deliverable" on points alone.
    gate_res: dict[str, Any] = {"review": [], "hard": [], "metrics": {}}
    if pkg is not None:
        try:
            gate_res = run_gate_checks(pkg, contract=contract, render_dir=render_root, spec=spec_obj)
        except Exception as exc:  # noqa: BLE001 - a failing extra check must not sink a finished rewrite
            evidence["gate_checks_error"] = f"{type(exc).__name__}: {exc}"[:200]
    audit_obj["gate_checks"] = gate_res
    if gate_res.get("errors"):
        evidence["gate_checks_errors"] = gate_res["errors"]
    gate_slides: dict[str, list[int]] = {}
    for g_item in list(gate_res.get("review") or []) + list(gate_res.get("hard") or []):
        g_code = str(g_item.get("code") or "")
        dim_g, pts_g, _cap_g, _why_g = _GATE_SCORING.get(g_code, ("scene_structure", 0.5, 7.8, "版面缺陷"))
        s_g = _opt_int(g_item.get("slide"))
        _add_deduction(
            dim_g, pts_g, g_code, str(g_item.get("msg") or g_code), slide=s_g,
            action=(f"S{s_g:02d}: " if s_g is not None else "") + str(g_item.get("fix") or ""),
        )
        gate_slides.setdefault(g_code, []).append(s_g or 0)
    for g_code, g_sl in gate_slides.items():
        _dim, _pts, cap_g, why_g = _GATE_SCORING.get(g_code, ("scene_structure", 0.5, 7.8, "版面缺陷"))
        _trigger_cap(cap_g, f"{why_g} (页码 {sorted(set(g_sl))})")

    # Hard-issues redline cap 8.5: one itemised list (slide + fix per issue), written back for the delivery verdict.
    hard_list = collect_hard_issues(
        audit_obj, outline_issues=outline_issues, visual_audit=visual_audit, base_hard=base_hard
    )
    audit_obj["hard_list"] = hard_list
    audit_obj["hard_issues"] = len(hard_list)
    hard_issues = len(hard_list)
    for h_item in hard_list:
        h_act = (f"S{int(h_item['slide']):02d}: " if h_item.get("slide") is not None else "") + str(h_item.get("fix") or "")
        if h_item.get("code") not in ("outline_mismatch", "template_text_leak") and h_act not in repair_actions:
            repair_actions.append(h_act)
    if hard_issues > 0:
        _trigger_cap(8.5, f"程序硬门禁 hard_issues = {hard_issues} > 0")
    # direct_ship needs zero review items: the verdict's own review_list (same evidence) caps the score below 9.0.
    review_preview: list[dict[str, Any]] = []
    try:
        review_preview = delivery_verdict(
            {"audit": audit_obj, "rendered_visual_qa": rendered_vqa if isinstance(rendered_vqa, dict) else {}},
            render_dir=render_root,
        ).get("review_list") or []
    except Exception as exc:  # noqa: BLE001 - the preview must not sink the score
        evidence["review_preview_error"] = f"{type(exc).__name__}: {exc}"[:200]
    if review_preview:
        rv_slides = sorted({int(r["slide"]) for r in review_preview if _opt_int(r.get("slide")) is not None})
        _trigger_cap(
            REVIEW_ITEMS_SCORE_CAP,
            f"还有 {len(review_preview)} 条待改项（review_list，页码 {rv_slides[:12]}），清零前不是直出级",
        )
    # Most of the deck's pages flawed: the deck reads as poor, however small each item's own deduction is.
    n_pages_fl = len(pkg.slides()) if pkg is not None else 0
    flawed_pages = {int(r["slide"]) for r in review_preview if _opt_int(r.get("slide")) is not None} | {
        int(h["slide"]) for h in hard_list if _opt_int(h.get("slide")) is not None
    }
    if n_pages_fl >= 4 and flawed_pages:
        share_fl = len(flawed_pages) / float(n_pages_fl)
        for min_share, cap_fl in FLAWED_PAGE_SHARE_CAPS:
            if share_fl >= min_share:
                _trigger_cap(
                    cap_fl,
                    f"{len(flawed_pages)}/{n_pages_fl} 页有待改或硬问题（{round(share_fl * 100)}%，页码 {sorted(flawed_pages)[:14]}），"
                    "整套观感偏差",
                )
                break

    # Aggregate capped dimension deductions
    dimensions_out: dict[str, Any] = {}
    total_deduction = 0.0
    for dim_key, max_d in dim_caps.items():
        raw_d = sum(abs(float(x["points"])) for x in dim_items[dim_key])
        eff_d = min(max_d, round(raw_d, 2))
        total_deduction += eff_d
        dimensions_out[dim_key] = {
            "deduction": -round(eff_d, 2),
            "raw_deduction": -round(raw_d, 2),
            "max_deduction": -max_d,
            "items": dim_items[dim_key],
        }

    raw_score = max(0.0, round(10.0 - total_deduction, 2))
    final_score = raw_score
    for cap_entry in triggered_caps:
        final_score = min(final_score, float(cap_entry["cap"]))
    final_score = round(final_score, 2)

    tier_code, tier_label = _tier_for_score(final_score)
    pass_gate = bool(final_score >= min_pass_score and hard_issues == 0)
    if not pass_gate and hard_issues > 0 and final_score >= min_pass_score:
        # The 8.5 hard-issue cap leaves a "deliverable" looking score; the label must not claim it is.
        tier_label = "硬门禁拦截 (封顶 8.5) | 存在未清零 hard_issues，修复后方可交付"
    rendered_n = int(rendered_vqa.get("rendered_slides", 0) or 0)
    expected_n = len(pkg.slides()) if pkg is not None else 0
    # Partial renders (e.g. 3 of 20 pages) are not "visually verified".
    visual_verified = bool(rendered_n > 0 and (expected_n <= 0 or rendered_n >= expected_n))

    return {
        "score": final_score,
        "raw_score_before_caps": raw_score,
        "max_score": 10.0,
        "tier": tier_code,
        "tier_label": tier_label,
        "pass_gate": pass_gate,
        "gate_threshold": min_pass_score,
        "hard_issues": hard_issues,
        "review_items": len(review_preview),
        "visual_issues": int(visual_audit.get("visual_issues", 0) or 0),
        "visual_rendered_checked": visual_verified,
        "size_mb": size_mb,
        "triggered_caps": triggered_caps,
        "dimensions": dimensions_out,
        "repair_actions": repair_actions,
        "hard_issues": hard_issues,
        "hard_list": hard_list,
        "evidence": evidence,
    }

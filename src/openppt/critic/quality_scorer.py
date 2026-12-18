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
5. Visual & Data Craft (max -1.0):
   - Stretched / low-res / lazy-duplicated image asset: -0.3 / occurrence
   - Duplicate or unupdated chart series: -0.5 / occurrence
   - Package bloat (>30 MB on non-scientific deck): -0.2

Hard-Cap Redlines:
- Cap 6.5: Full-slide/full-block failure (polarity white-page bomb, major donor block bleed,
  wiped comparison highlight column, opaque photo burying body text, or stark empty white boxes on dark stage).
- Cap 7.5: Persistent donor corner bitmap logo / university crest remaining across slides.
- Cap 8.5: `hard_issues > 0`.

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
from .auditor import (
    _ASVG_NS,
    _PURE_ORDINAL_LABEL_RE,
    _REL_LAYOUT,
    _REL_MASTER,
    _REL_THEME,
    _TOC_BANNER_RE,
    _clean_chapter_title_text,
    _extract_divider_chapter_num,
    _rect_inter_area,
    _resolve_clr_node,
    _resolve_fill_container,
    _resolve_slide_scheme,
    _resolve_sp_fill,
    _slide_bg_hex,
    audit_pptx,
    audit_slide_visuals,
)
from .visual_qa import (
    _TRANSITION_SCENES,
    _divider_non_num_similarity_64x36,
    _extract_anchor_deck_name,
    _find_rendered_slide_png,
    _verify_rendered_text_contrast,
    analyze_rendered_slides,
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
            if "openppt_rw_" in mp_low or nm_low.startswith(_ENGINE_ASSET_PREFIXES):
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
                orig_mp = str(matched_cpic.get("media_part") or "")
                if orig_mp and orig_mp != mp:
                    continue
            elif not is_bookend:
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
    if isinstance(contract, dict) and isinstance(contract.get("slides"), list):
        for c_sl in contract["slides"]:
            if isinstance(c_sl, dict) and "slide" in c_sl:
                s_i = int(c_sl["slide"])
                contract_content_pics[s_i] = [
                    p for p in (c_sl.get("replaceable_pics") or []) if isinstance(p, dict) and p.get("role") == "content_photo"
                ]

    media_pos_slides: dict[tuple[str, int, int, int, int], set[int]] = {}
    for s_no, sp in enumerate(slides, start=1):
        rt = pkg.xml(sp)
        rm = {r["id"]: r["resolved"] for r in pkg.relationships(sp) if not r["external"]}
        tr = rt.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if tr is None:
            continue
        for ln, el, bx in _iter_tree_world(tr):
            if ln == "pic":
                blip = el.find(".//a:blip", NS)
                mp = rm.get(blip.get(f"{{{R_NS}}}embed", ""), "") if blip is not None else ""
                if mp:
                    pos_key = (mp, round(bx[0] / 10.0), round(bx[1] / 10.0), round(bx[2] / 10.0), round(bx[3] / 10.0))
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
            for ln, el, bx in _iter_tree_world(tr_s):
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
                nm_low = ((nv.get("name") or "") if nv is not None else "").lower()
                if nm_low.startswith(_ENGINE_ASSET_PREFIXES) or any(
                    tok in mp_low for tok in ("user_emblem_", "useremblem", "openppt_backdrop", "openppt_chart_", "pedestal", "hud_flare", "chflr_", "chhdr_", "chped_", "charr_")
                ):
                    continue
                ix0, iy0 = max(0.0, x), max(0.0, y)
                ix1, iy1 = min(sw_pt, x + w), min(sh_pt, y + h)
                c_area = max(0.0, ix1 - ix0) * max(0.0, iy1 - iy0)
                if c_area >= 0.58 * slide_area or (w >= 0.88 * sw_pt and h >= 0.78 * sh_pt):
                    continue

                is_rw = "openppt_rw_" in mp_low
                is_contract_photo = any(
                    len(cp.get("box_pt") or []) == 4
                    and _rect_inter_area(
                        (x, y, w, h),
                        (float(cp["box_pt"][0]), float(cp["box_pt"][1]), float(cp["box_pt"][2]), float(cp["box_pt"][3])),
                    )
                    >= 0.55 * max(1.0, min(w * h, float(cp["box_pt"][2]) * float(cp["box_pt"][3])))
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
        if nm_low.startswith(_ENGINE_ASSET_PREFIXES):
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
                if is_bookend and w >= 160.0 and h >= 160.0 and w < 0.82 * sw_pt and 0.75 <= (w / max(1.0, h)) <= 1.32:
                    if 0.005 <= eff_a_mean <= 0.38 and (corner_a * amf_mul) <= 0.03 and a_frac >= 0.50:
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

    left_with = [r["slide"] for r in check_pool if r["has_left_nav"]]
    left_without = [r["slide"] for r in check_pool if not r["has_left_nav"]]
    if left_with and left_without:
        return {
            "navbar_inconsistent": True,
            "kind": "left_sidebar",
            "with_nav": left_with,
            "without_nav": left_without,
            "referenced_inner_masters": inner_masters,
        }

    content_only = [r for r in check_pool if not r["is_divider"]]
    top_pool = content_only if len(content_only) >= 2 else check_pool
    top_with = [r["slide"] for r in top_pool if r["has_top_nav"]]
    top_without = [r["slide"] for r in top_pool if not r["has_top_nav"]]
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
) -> dict[str, Any]:
    """Compute standardized 10.0-point quality score, 5-dimension deductions, 3 redline caps, and repair actions."""
    pkg: Package | None = None
    size_mb = 0.0
    if pptx_path is not None and Path(pptx_path).is_file():
        p = Path(pptx_path)
        raw_bytes = p.read_bytes()
        size_mb = round(len(raw_bytes) / (1024.0 * 1024.0), 2)
        pkg = Package(raw_bytes)

    eff_mode = str((contract or {}).get("mode") or mode or "flagship_3d")

    if rewrite_result is not None:
        audit_obj = dict(rewrite_result.get("audit") or {})
        visual_audit = dict(rewrite_result.get("visual_audit") or audit_obj.get("visual_audit") or {})
        privacy_san = dict(rewrite_result.get("privacy_sanitize") or {})
        if rendered_visual_qa is None and isinstance(rewrite_result.get("rendered_visual_qa"), dict):
            rendered_visual_qa = rewrite_result["rendered_visual_qa"]
    else:
        audit_obj = dict(audit_report or {})
        visual_audit = dict(audit_obj.get("visual_audit") or {}) if isinstance(audit_obj.get("visual_audit"), dict) else {}
        privacy_san = {}

    if rewrite_result is None and pkg is not None:
        from ..rewriter.faithful_rewriter import audit_faithful_pptx
        from .auditor import inspect_package_visual_risks

        if not audit_obj:
            faithful_au = audit_faithful_pptx(pptx_path, contract=contract) if pptx_path is not None else {}
            synth_au = audit_pptx(pkg, mode=eff_mode, auto_repair=False, contract=contract, render_dir=render_dir)
            vis_risks = list(synth_au.get("visual_risks") or inspect_package_visual_risks(pkg, contract=contract, render_dir=render_dir))
            visual_audit = dict(synth_au.get("visual_audit") or {})
            if not visual_audit:
                visual_audit = audit_slide_visuals(pkg, contract=contract, mode=eff_mode, allow_visual_warnings=False)
            merged_lw = list(faithful_au.get("layout_warnings") or [])
            seen_lw = {(w.get("slide"), w.get("type"), w.get("detail")) for w in merged_lw if isinstance(w, dict)}
            for rk in vis_risks:
                sig = (rk.get("slide"), rk.get("type"), rk.get("detail"))
                if sig not in seen_lw:
                    merged_lw.append(rk)
                    seen_lw.add(sig)
            hard_vis_cnt = int(visual_audit.get("hard_visual_issues", visual_audit.get("visual_issues", 0)) or 0)
            audit_obj = {
                **faithful_au,
                "hard_issues": int(faithful_au.get("hard_issues", 0) or 0) + hard_vis_cnt,
                "ooxml_validation_errors": synth_au.get("ooxml_validation_errors", []),
                "contrast_issues": synth_au.get("contrast_issues", []),
                "overflow_issues": synth_au.get("overflow_issues", []),
                "visual_audit": visual_audit,
                "visual_issues": int(visual_audit.get("visual_issues", 0) or 0),
                "layout_warnings": merged_lw,
                "visual_risks": vis_risks,
            }
        else:
            if not visual_audit:
                visual_audit = audit_slide_visuals(pkg, contract=contract, mode=eff_mode, allow_visual_warnings=False)
                hard_vis_cnt = int(visual_audit.get("hard_visual_issues", visual_audit.get("visual_issues", 0)) or 0)
                audit_obj["visual_audit"] = visual_audit
                audit_obj["visual_issues"] = int(visual_audit.get("visual_issues", 0) or 0)
                audit_obj["hard_issues"] = int(audit_obj.get("hard_issues", 0) or 0) + hard_vis_cnt
            if "visual_risks" not in audit_obj:
                vis_risks = inspect_package_visual_risks(pkg, contract=contract, render_dir=render_dir)
                merged_lw = list(audit_obj.get("layout_warnings") or [])
                seen_lw = {(w.get("slide"), w.get("type"), w.get("detail")) for w in merged_lw if isinstance(w, dict)}
                for rk in vis_risks:
                    sig = (rk.get("slide"), rk.get("type"), rk.get("detail"))
                    if sig not in seen_lw:
                        merged_lw.append(rk)
                        seen_lw.add(sig)
                audit_obj["layout_warnings"] = merged_lw
                audit_obj["visual_risks"] = vis_risks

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
    dim_caps = {
        "template_purity": 3.5,
        "polarity_contrast": 2.0,
        "typography_collision": 2.0,
        "scene_structure": 1.5,
        "visual_data_craft": 1.0,
    }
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

    # Collect unified warnings from OOXML audit & rendered visual QA (filtering XML bbox false contrast alarms via rendered PNGs)
    raw_lw_list = [w for w in (audit_obj.get("layout_warnings") or []) if isinstance(w, dict)]
    lw_list: list[dict[str, Any]] = []
    for w_item in raw_lw_list:
        if w_item.get("type") in ("invisible_large_text", "faint_low_contrast_text") and _is_contrast_warning_cleared_by_render(
            w_item,
            pkg,
            render_dir,
        ):
            continue
        lw_list.append(w_item)

    raw_contrast_issues = [ci for ci in (audit_obj.get("contrast_issues") or []) if isinstance(ci, dict)]
    verified_contrast_issues: list[dict[str, Any]] = []
    cleared_contrast_hard_cnt = 0
    for ci_item in raw_contrast_issues:
        if _is_contrast_warning_cleared_by_render(ci_item, pkg, render_dir):
            cleared_contrast_hard_cnt += 1
            continue
        verified_contrast_issues.append(ci_item)

    vqa_list = [w for w in (rendered_vqa.get("visual_qa_warnings") or []) if isinstance(w, dict)]

    # --- Dimension 1: Template Purity (max -3.5) ---
    leaks = list(audit_obj.get("leaks") or [])
    for lk in leaks:
        sl = lk.get("slide") if isinstance(lk, dict) else None
        tok = lk.get("token", "") if isinstance(lk, dict) else str(lk)
        _add_deduction(
            "template_purity",
            1.5,
            "donor_text_leak",
            f"第 {sl} 页残留原模板/禁词文本: {tok}",
            slide=sl,
            action=f"S{sl or 0:02d}: 清理或重写残留原模板文本 '{tok}'",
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
        if lw.get("type") == "invisible_large_text" and lw.get("slide") is not None:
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

    low_contrast_slides: set[int] = set()
    for ci in verified_contrast_issues:
        if ci.get("slide") is not None:
            low_contrast_slides.add(int(ci["slide"]))
    for lw in lw_list:
        if lw.get("type") == "faint_low_contrast_text" and lw.get("slide") is not None:
            low_contrast_slides.add(int(lw["slide"]))
    for sl_lc in sorted(low_contrast_slides - set(invisible_text_slides)):
        _add_deduction(
            "polarity_contrast",
            0.4,
            "low_contrast_text",
            f"第 {sl_lc} 页存在低对比度难辨识文字（暗底深字或浅底灰字）",
            slide=sl_lc,
            action=f"S{sl_lc:02d}: 修正低对比文字颜色，若是仅高亮单章的灰色过渡目录页请用 swap-slide 更换为全亮总目录页",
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
        sl_c = int(cl_iss.get("slide") or 0) if isinstance(cl_iss, dict) else None
        _add_deduction(
            "typography_collision",
            0.5,
            "char_cluster_defect",
            str(cl_iss.get("detail") if isinstance(cl_iss, dict) else cl_iss),
            slide=sl_c,
            action=f"S{sl_c or 0:02d}: 向单字合并主槽填入完整自然短语，禁止逐框填重复单字",
        )

    overflow_list = list(audit_obj.get("overflow_issues") or [])
    for ov in overflow_list:
        sl_o = int(ov.get("slide") or 0) if isinstance(ov, dict) else None
        _add_deduction(
            "typography_collision",
            0.2,
            "text_overflow_or_wrap",
            f"第 {sl_o} 页文本框溢出或掉行 ({(ov.get('text_preview') if isinstance(ov, dict) else '')})",
            slide=sl_o,
            action=f"S{sl_o or 0:02d}: 按 budget_u 精简字数消除换行溢出",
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

    if cloned_dense_div_items:
        cd_w = cloned_dense_div_items[0]
        sl_cd = int(cd_w["slide"]) if cd_w.get("slide") is not None else None
        _add_deduction(
            "scene_structure",
            1.0,
            "cloned_dense_section_divider",
            str(cd_w.get("detail") or "多张章节过渡页重复克隆同一高密度内容卡片版式"),
            slide=sl_cd,
            action="将所有伪章节过渡页替换为极简原生章节过渡页，禁止多章克隆同一密集内容页",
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
    if isinstance(contract, dict) and contract.get("slides") and not is_custom_tpl:
        from ..scene_bank.scene_validator import verify_contract_scene_structures
        for sc_iss in verify_contract_scene_structures(contract):
            if sc_iss.get("slide") is not None:
                scene_mismatch_slides.add(int(sc_iss["slide"]))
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

    # Hard-issues redline cap 8.5 (subtract any XML contrast_issues cleared by rendered PNG verification)
    hard_issues = max(0, int(audit_obj.get("hard_issues", 0) or 0) - cleared_contrast_hard_cnt)
    if hard_issues > 0:
        _trigger_cap(8.5, f"程序硬门禁 hard_issues = {hard_issues} > 0")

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
    visual_verified = bool(rendered_vqa.get("rendered_slides", 0) > 0)

    return {
        "score": final_score,
        "raw_score_before_caps": raw_score,
        "max_score": 10.0,
        "tier": tier_code,
        "tier_label": tier_label,
        "pass_gate": bool(final_score >= min_pass_score and hard_issues == 0),
        "gate_threshold": min_pass_score,
        "hard_issues": hard_issues,
        "visual_issues": int(visual_audit.get("visual_issues", 0) or 0),
        "visual_rendered_checked": visual_verified,
        "size_mb": size_mb,
        "triggered_caps": triggered_caps,
        "dimensions": dimensions_out,
        "repair_actions": repair_actions,
    }

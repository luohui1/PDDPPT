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

from ..ooxml.package import A_NS, NS, P, P_NS, Package, R_NS
from ..privacy.sanitizer import audit_pptx_privacy
from .auditor import _REL_LAYOUT, _REL_MASTER, _TOC_BANNER_RE, _slide_bg_hex, audit_pptx, audit_slide_visuals
from .visual_qa import analyze_rendered_slides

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
    r"(?:转曲副标题|像素答辩|互联网\+|大学生创新创业大赛|挑战杯|创青春|半刻不晚|寻创设计|熊猫办公|千图网|千库网|包图网|摄图网|稻壳儿|优品PPT|第一PPT|慧灵办公"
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


def _detect_ooxml_polarity_outliers(pkg: Package, *, default_bg: str = "0B1120") -> list[dict[str, Any]]:
    """Detect white-slide bombs in dark decks (or black-slide bombs in light decks) directly from OOXML."""
    slides = pkg.slides()
    if len(slides) < 4:
        return []
    lums: list[tuple[int, float]] = []
    for idx, sp in enumerate(slides, start=1):
        root = pkg.xml(sp)
        bg_hex = _slide_bg_hex(pkg, sp, root, default_bg)
        lums.append((idx, _hex_lum(bg_hex)))

    inner = [(s_no, lv) for s_no, lv in lums if s_no not in (1, len(slides))]
    if len(inner) < 3:
        return []
    med = float(np.median([lv for _, lv in inner]))
    outliers: list[dict[str, Any]] = []
    if med <= 0.30 or med >= 0.70:
        for s_no, lv in inner:
            if abs(lv - med) >= 0.44:
                outliers.append({
                    "slide": s_no,
                    "slide_lum": round(lv, 3),
                    "deck_inner_median_lum": round(med, 3),
                })
    return outliers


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
        return ("direct_ship", "直出级 (9.0-10.0) | 零穿帮、零硬错、零重叠，可直接交付演示")
    if score >= 8.0:
        return ("ready_minor_polish", "准交付级 (8.0-8.9) | 主体干净统一，无红线硬伤，可交付")
    if score >= 7.0:
        return ("rework_required", "需返工级 (7.0-7.9) | 存在角标残留或版式/排版缺陷，需按 repair_actions 局部返修")
    return ("rejected", "不及格 (<7.0) | 存在穿帮、白页炸页或严重错配，禁止交付，必须换页或修复后重出")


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
            synth_au = audit_pptx(pkg, mode=eff_mode, auto_repair=False, contract=contract)
            vis_risks = list(synth_au.get("visual_risks") or inspect_package_visual_risks(pkg, contract=contract))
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
                vis_risks = inspect_package_visual_risks(pkg, contract=contract)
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
        rendered_visual_qa = analyze_rendered_slides(render_dir, slide_scenes=slide_scenes_meta)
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

    # Collect unified warnings from OOXML audit & rendered visual QA
    lw_list = [w for w in (audit_obj.get("layout_warnings") or []) if isinstance(w, dict)]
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
        _trigger_cap(6.5, f"多处原模板文本穿帮 ({len(leaks)} 处)")

    if pptx_path is not None and Path(pptx_path).is_file() and not privacy_san:
        priv = audit_pptx_privacy(pptx_path)
        for p_hit in (priv.get("hits") or [])[:3]:
            _add_deduction(
                "template_purity",
                1.5,
                "privacy_pii_leak",
                f"检测到未脱敏个人信息/机构残留: {p_hit}",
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

    # --- Dimension 2: Polarity & Contrast (max -2.0) ---
    polarity_outlier_slides: set[int] = set()
    for vw in vqa_list:
        if vw.get("type") == "rendered_polarity_outlier" and vw.get("slide") is not None:
            polarity_outlier_slides.add(int(vw["slide"]))
    if pkg is not None and not polarity_outlier_slides:
        for out_item in _detect_ooxml_polarity_outliers(pkg):
            polarity_outlier_slides.add(int(out_item["slide"]))

    for sl_pol in sorted(polarity_outlier_slides):
        _add_deduction(
            "polarity_contrast",
            1.5,
            "polarity_white_or_dark_bomb",
            f"第 {sl_pol} 页背景明暗极性与整套严重冲突（如暗场炸成纯白底）",
            slide=sl_pol,
            action=f"S{sl_pol:02d}: 运行 openppt swap-slide --slide {sl_pol} 换回同明暗极性的主母版页",
        )
        _trigger_cap(6.5, f"第 {sl_pol} 页出现整页明暗极性崩坏（白底/黑底炸页）")

    invisible_text_slides: dict[int, dict[str, Any]] = {}
    for lw in lw_list:
        if lw.get("type") == "invisible_large_text" and lw.get("slide") is not None:
            sl_inv = int(lw["slide"])
            invisible_text_slides.setdefault(sl_inv, lw)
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
    for ci in (audit_obj.get("contrast_issues") or []):
        if isinstance(ci, dict) and ci.get("slide") is not None:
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

    # --- Dimension 4: Scene & Structural Fit (max -1.5) ---
    dead_block_slides: dict[int, dict[str, Any]] = {}
    fake_divider_slides: dict[int, dict[str, Any]] = {}
    diagram_toc_slides: dict[int, dict[str, Any]] = {}
    divider_jump_items: list[dict[str, Any]] = []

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

    for lw in lw_list:
        ltype_logic = lw.get("type")
        if ltype_logic == "section_number_disorder" and lw.get("slide") is not None:
            sl_sn = int(lw["slide"])
            _add_deduction(
                "scene_structure",
                0.3,
                "section_number_disorder",
                str(lw.get("detail") or f"第 {sl_sn} 页章节编号跳号或与目录不一致"),
                slide=sl_sn,
                action=f"S{sl_sn:02d}: 校对跨页章节序号与目录页保持严格递增一致",
            )
        elif ltype_logic in ("missing_section_divider", "toc_divider_count_mismatch", "empty_section_divider"):
            sl_lg = int(lw["slide"]) if lw.get("slide") is not None else None
            _add_deduction(
                "scene_structure",
                0.8,
                str(ltype_logic),
                str(lw.get("detail") or "章节过渡页缺失或与目录章节数不匹配"),
                slide=sl_lg,
                action=(
                    f"S{sl_lg or 0:02d}: 确保「目录章节数 = section_divider 过渡页数 = 正文主章号」严格 1:1 对齐（补齐缺失章节过渡页，或隐藏目录多余章节槽位）"
                ),
            )
        elif ltype_logic == "narrative_order_inversion":
            sl_no = int(lw["slide"]) if lw.get("slide") is not None else None
            _add_deduction(
                "scene_structure",
                0.5,
                "narrative_order_inversion",
                str(lw.get("detail") or "页面叙事逻辑顺序错位"),
                slide=sl_no,
                action=(
                    f"S{sl_no or 0:02d}: 调整页面顺序，避免在技术架构与实验验证中间穿插市场/商业页（市场背景放前章，商业落地放实验验证之后）"
                ),
            )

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

    # Hard-issues redline cap 8.5
    hard_issues = int(audit_obj.get("hard_issues", 0) or 0)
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

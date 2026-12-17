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
from pathlib import Path
from typing import Any

import numpy as np

from ..ooxml.package import NS, P, Package, R_NS
from ..privacy.sanitizer import audit_pptx_privacy
from .auditor import _slide_bg_hex, audit_pptx
from .visual_qa import analyze_rendered_slides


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


def _detect_persistent_corner_logo_bleed(
    pkg: Package,
    *,
    is_custom_user_template: bool = False,
) -> list[dict[str, Any]]:
    """Check whether repeated non-user corner bitmap logos remain across >=3 slides or on slideMasters."""
    if is_custom_user_template:
        return []
    EMU_PT = 12700.0
    sw_pt = 960.0
    if "ppt/presentation.xml" in pkg.parts:
        pres = pkg.xml("ppt/presentation.xml")
        sld_sz = pres.find(P + "sldSz")
        if sld_sz is not None and (sld_sz.get("cx") or "").isdigit():
            sw_pt = int(sld_sz.get("cx", "12192000")) / EMU_PT
    digest_slides: dict[str, set[int]] = {}
    master_hits: list[str] = []

    def _scan_part(part_name: str, slide_idx: int | None) -> None:
        root = pkg.xml(part_name)
        rel_map = {r["id"]: r["resolved"] for r in pkg.relationships(part_name) if not r["external"]}
        for pic in root.findall(".//" + P + "pic"):
            nv = pic.find(P + "nvPicPr/" + P + "cNvPr")
            nm = (nv.get("name") or "").lower() if nv is not None else ""
            if nm.startswith(("openppt_", "useremblem", "hud_", "pedestal_", "chart_")):
                continue
            xf = pic.find(P + "spPr/a:xfrm", NS)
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
            if not (y <= 56.0 and 14.0 <= w <= 195.0 and 14.0 <= h <= 64.0 and (x <= 185.0 or x >= sw_pt - 215.0)):
                continue
            if w / max(1.0, h) > 4.5:
                continue
            blip = pic.find(".//a:blip", NS)
            if blip is None:
                continue
            rid = blip.get(f"{{{R_NS}}}embed", "")
            mp = rel_map.get(rid, "")
            if not mp or "user_emblem_" in mp.lower() or "openppt_" in mp.lower():
                continue
            blob = pkg.parts.get(mp)
            if not blob:
                continue
            dig = hashlib.sha1(blob).hexdigest()[:12]
            if slide_idx is None:
                master_hits.append(f"{part_name}:{mp}")
            else:
                digest_slides.setdefault(dig, set()).add(slide_idx)

    for part in pkg.parts:
        if (part.startswith("ppt/slideMasters/") or part.startswith("ppt/slideLayouts/")) and part.endswith(".xml"):
            _scan_part(part, None)
    for s_no, sp in enumerate(pkg.slides(), start=1):
        _scan_part(sp, s_no)

    bleeds: list[dict[str, Any]] = []
    if master_hits:
        bleeds.append({"source": "master_or_layout", "items": master_hits[:4]})
    for dig, s_set in digest_slides.items():
        if len(s_set) >= max(3, len(pkg.slides()) // 2):
            bleeds.append({"source": "repeated_slide_corner_logo", "digest": dig, "slides": sorted(s_set)})
    return bleeds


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

    if rewrite_result is not None:
        audit_obj = dict(rewrite_result.get("audit") or {})
        visual_audit = dict(rewrite_result.get("visual_audit") or {})
        privacy_san = dict(rewrite_result.get("privacy_sanitize") or {})
        if rendered_visual_qa is None and isinstance(rewrite_result.get("rendered_visual_qa"), dict):
            rendered_visual_qa = rewrite_result["rendered_visual_qa"]
    else:
        audit_obj = dict(audit_report or {})
        visual_audit = {}
        privacy_san = {}

    if not audit_obj and pkg is not None:
        from ..rewriter.faithful_rewriter import audit_faithful_pptx
        from .auditor import inspect_package_visual_risks

        faithful_au = audit_faithful_pptx(pptx_path) if pptx_path is not None else {}
        synth_au = audit_pptx(pkg, mode=mode, auto_repair=False, contract=contract)
        vis_risks = inspect_package_visual_risks(pkg, contract=contract)
        merged_lw = list(faithful_au.get("layout_warnings") or [])
        seen_lw = {(w.get("slide"), w.get("type"), w.get("detail")) for w in merged_lw if isinstance(w, dict)}
        for rk in vis_risks:
            sig = (rk.get("slide"), rk.get("type"), rk.get("detail"))
            if sig not in seen_lw:
                merged_lw.append(rk)
                seen_lw.add(sig)
        audit_obj = {
            **faithful_au,
            "hard_issues": int(faithful_au.get("hard_issues", 0) or 0),
            "ooxml_validation_errors": synth_au.get("ooxml_validation_errors", []),
            "contrast_issues": synth_au.get("contrast_issues", []),
            "overflow_issues": synth_au.get("overflow_issues", []),
            "layout_warnings": merged_lw,
            "visual_risks": vis_risks,
        }

    if rendered_visual_qa is None and render_dir is not None and Path(render_dir).is_dir():
        slide_scenes_meta = contract.get("slide_scenes") if isinstance(contract, dict) else None
        rendered_visual_qa = analyze_rendered_slides(render_dir, slide_scenes=slide_scenes_meta)
    rendered_vqa = dict(rendered_visual_qa or {})

    is_custom_tpl = bool(
        (isinstance(contract, dict) and contract.get("custom_user_template"))
        or (isinstance(rewrite_result, dict) and rewrite_result.get("custom_user_template"))
    )
    eff_mode = str((contract or {}).get("mode") or mode or "flagship_3d")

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

    if pkg is not None:
        logo_bleeds = _detect_persistent_corner_logo_bleed(pkg, is_custom_user_template=is_custom_tpl)
        if logo_bleeds:
            _add_deduction(
                "template_purity",
                1.5,
                "persistent_corner_logo",
                f"存在跨页母版/角标位图 Logo 残留 ({len(logo_bleeds)} 组)",
                action="运行 openppt sanitize 或隐藏残留的原模板页角机构标志/校徽",
            )
            _trigger_cap(7.5, "存在全套/跨页原模板位图角标 Logo 残留")

    omitted_pic_slides: set[int] = set()
    for v_iss in (visual_audit.get("issues") or []):
        if isinstance(v_iss, dict) and str(v_iss.get("issue") or "") == "omitted_content_photo":
            sl_p = int(v_iss.get("slide") or 0)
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

    low_contrast_slides: set[int] = set()
    for ci in (audit_obj.get("contrast_issues") or []):
        if isinstance(ci, dict) and ci.get("slide") is not None:
            low_contrast_slides.add(int(ci["slide"]))
    for lw in lw_list:
        if lw.get("type") == "faint_low_contrast_text" and lw.get("slide") is not None:
            low_contrast_slides.add(int(lw["slide"]))
    for sl_lc in sorted(low_contrast_slides):
        _add_deduction(
            "polarity_contrast",
            0.4,
            "low_contrast_text",
            f"第 {sl_lc} 页存在低对比度难辨识文字（暗底深字或浅底灰字）",
            slide=sl_lc,
            action=f"S{sl_lc:02d}: 修正低对比文字颜色，若是仅高亮单章的灰色过渡目录页请用 swap-slide 更换为全亮总目录页",
        )

    # --- Dimension 3: Typography & Collision Hygiene (max -2.0) ---
    for lw in lw_list:
        wtype = str(lw.get("type") or "")
        sl_w = int(lw["slide"]) if lw.get("slide") is not None else None
        if wtype == "picture_occludes_text":
            _add_deduction(
                "typography_collision",
                0.5,
                "picture_occludes_text",
                str(lw.get("detail") or f"第 {sl_w} 页不透明图片遮挡底层文字"),
                slide=sl_w,
                action=f"S{sl_w or 0:02d}: 将压字图片加入 hide_pics、换用 blend='cutout' 透明主体或下沉图层",
            )
            _trigger_cap(6.5, f"第 {sl_w} 页正文被上层不透明图片遮挡")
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
    scene_mismatch_slides: set[int] = set()
    for sm in (audit_obj.get("scene_mismatches") or []):
        if isinstance(sm, dict) and sm.get("slide") is not None:
            scene_mismatch_slides.add(int(sm["slide"]))
    if isinstance(contract, dict) and contract.get("slides"):
        from ..scene_bank.scene_validator import verify_contract_scene_structures
        for sc_iss in verify_contract_scene_structures(contract):
            if sc_iss.get("slide") is not None:
                scene_mismatch_slides.add(int(sc_iss["slide"]))
    for sl_sm in sorted(scene_mismatch_slides):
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
        if lw.get("type") == "section_number_disorder" and lw.get("slide") is not None:
            sl_sn = int(lw["slide"])
            _add_deduction(
                "scene_structure",
                0.3,
                "section_number_disorder",
                str(lw.get("detail") or f"第 {sl_sn} 页章节编号跳号或与目录不一致"),
                slide=sl_sn,
                action=f"S{sl_sn:02d}: 校对跨页章节序号与目录页保持严格递增一致",
            )

    # --- Dimension 5: Visual & Data Craft (max -1.0) ---
    for v_iss in (visual_audit.get("issues") or []):
        if isinstance(v_iss, dict) and str(v_iss.get("issue") or "") != "omitted_content_photo":
            sl_vi = int(v_iss.get("slide") or 0) if v_iss.get("slide") is not None else None
            _add_deduction(
                "visual_data_craft",
                0.3,
                str(v_iss.get("issue") or "visual_asset_defect"),
                str(v_iss.get("detail") or "配图比例变形、低清或重复复用"),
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
        "visual_rendered_checked": visual_verified,
        "size_mb": size_mb,
        "triggered_caps": triggered_caps,
        "dimensions": dimensions_out,
        "repair_actions": repair_actions,
    }

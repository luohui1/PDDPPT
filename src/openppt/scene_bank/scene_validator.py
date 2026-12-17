"""Scene-structure verification & single-slide OOXML hot-swap engine.

Eliminates blind tag-only slide selection ('comparison_table' pulling a cover/divider page)
and enables 1-command single-slide replacement (`openppt swap-slide`) during visual QA.
"""
from __future__ import annotations

import io
import json
from pathlib import Path
import re
import shutil
import tempfile
from typing import Any
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..assembler import (
    align_donor_slides_to_anchor_hue,
    auto_build_harmonize_spec,
    compose_pure_ooxml,
    harmonize_assembled_shell,
)
from ..ooxml.package import A_NS, P_NS, R_NS
from ..palettes import apply_color_transforms, composite_over_hex, get_palette
from ..rewriter.slot_contract import (
    _iter_tree_world,
    _rels_path,
    _resolve_rel,
    _slide_paths_and_size,
    build_spec_template,
    extract_slot_contract,
)
from ..visuals import compile_visual_constraints

_CLOSING_HDR_RE = re.compile(r"^(?:感谢|致谢|谢谢|敬请|欢迎批评|汇报完毕|THANK\s*YOU|THANKS|Q\s*&\s*A)", re.IGNORECASE)
_TOC_HDR_RE = re.compile(r"^(?:目录|汇报目录|汇报提纲|CONTENTS?|CATALOG|INDEX)\b", re.IGNORECASE)
_NAV_HELP_OR_PROMO_RE = re.compile(
    r"(导航帮助|使用说明|模板说明|图标库|版权声明|字体说明|商用授权|模板使用说明|使用指南|矢量图标库|替换图片方法)",
    re.IGNORECASE,
)
_WORKFLOW_TIMELINE_SCENES = frozenset({
    "process_workflow",
    "timeline_roadmap",
    "roadmap_timeline",
    "method_pipeline",
})
_DARK_FLAGSHIP_STYLES = frozenset({
    "neon_blue",
    "cyan_biotech",
    "violet_cyber",
    "emerald_cyber",
    "black_gold",
    "crimson_red",
    "warm_heritage",
    "obsidian_gold",
    "quantum_cyan",
    "void_purple",
})
_CONTENT_SCENES = frozenset({
    "pain_points",
    "tech_architecture",
    "process_workflow",
    "market_charts",
    "market_overview",
    "experimental_results",
    "comparison_table",
    "china_or_world_map",
    "business_model",
    "finance_equity",
    "timeline_roadmap",
    "case_impact",
    "patents_awards",
    "team_org",
    "general_layout",
    "core_advantages",
    "product_overview",
    "experiment_validation",
    "method_pipeline",
    "paper_overview",
    "ablation_study",
    "roadmap_timeline",
    "financial_plan",
    "case_study",
    "team_honors",
})


def _count_meta(val: Any) -> int:
    if isinstance(val, (list, tuple, set)):
        return len(val)
    try:
        return int(val or 0)
    except Exception:
        return 0


def slide_meta_satisfies_scene(
    slide_meta: dict[str, Any],
    target_scene: str,
    *,
    mode: str = "flagship_3d",
) -> bool:
    """Hard structural gate preventing mislabeled cover/TOC/divider/closing/KPI slides from entering mismatched scenes."""
    pno = int(slide_meta.get("p", 0) or 0)
    orig_sc = str(slide_meta.get("scene") or "")
    sub_role = str(slide_meta.get("sub_role") or "")
    hdr = str(slide_meta.get("hdr") or "").strip()
    preview_joined = " ".join(str(x) for x in (slide_meta.get("preview_texts") or []))
    hdr_corpus = f"{hdr} {preview_joined}".strip()
    n_t = _count_meta(slide_meta.get("n_t"))
    n_ch = _count_meta(slide_meta.get("charts"))
    n_tb = _count_meta(slide_meta.get("tables"))
    n_pic = _count_meta(slide_meta.get("pics") if "pics" in slide_meta else slide_meta.get("n_pic"))

    if orig_sc == "template_promo" or bool(slide_meta.get("skip")):
        return False

    if target_scene == "cover":
        return pno == 1 or orig_sc == "cover"
    if pno == 1:
        return False

    if target_scene == "closing":
        if n_tb > 0 or n_ch > 0 or _NAV_HELP_OR_PROMO_RE.search(hdr_corpus):
            return False
        return orig_sc == "closing" or bool(_CLOSING_HDR_RE.search(hdr))

    if target_scene == "toc":
        if sub_role == "chapter_highlight_divider" or orig_sc == "section_divider" or _NAV_HELP_OR_PROMO_RE.search(hdr_corpus):
            return False
        return orig_sc == "toc" or (bool(_TOC_HDR_RE.search(hdr)) and n_t >= 3 and n_ch == 0 and n_tb == 0)

    if target_scene == "section_divider":
        return (
            orig_sc == "section_divider"
            or sub_role == "chapter_highlight_divider"
            or (1 <= n_t <= 6 and n_ch == 0 and n_tb == 0)
        )

    # For ALL content scenes: strictly forbid cover, closing, TOC, promo/help, or 1-2 box section divider pages!
    if orig_sc in ("cover", "closing", "toc", "section_divider", "template_promo") or sub_role == "chapter_highlight_divider":
        return False
    if _CLOSING_HDR_RE.search(hdr) or _TOC_HDR_RE.search(hdr) or _NAV_HELP_OR_PROMO_RE.search(hdr_corpus):
        return False
    if n_t <= 2 and n_ch == 0 and n_tb == 0:
        return False

    if target_scene in _WORKFLOW_TIMELINE_SCENES:
        if n_ch >= 2:
            return False
        return n_t >= 4 and n_ch <= 1

    if target_scene == "comparison_table":
        # Must carry a real native <a:tbl> OR a rich >=8-slot vector comparison matrix — never a 3-slot title page!
        return n_tb >= 1 or n_t >= 8

    if target_scene in ("market_charts", "finance_equity", "financial_plan"):
        return n_ch >= 1 or n_tb >= 1 or n_t >= 6

    if target_scene in ("experimental_results", "experiment_validation", "ablation_study"):
        return n_ch >= 1 or n_tb >= 1 or (n_pic >= 1 and n_t >= 4) or n_t >= 6

    return n_t >= 4 or (n_t >= 2 and (n_ch + n_tb + n_pic) >= 1)


def verify_contract_scene_structures(contract: dict[str, Any]) -> list[dict[str, Any]]:
    """Inspect real extracted OOXML `contract['slides']` to verify every slide's physical structure fits `target_scene`."""
    slides = contract.get("slides") or []
    total_slides = len(slides)
    scene_map = {
        int(item["slide"]): str(item.get("target_scene") or "")
        for item in (contract.get("slide_scenes") or [])
        if isinstance(item, dict) and "slide" in item
    }
    sw_pt, sh_pt = (contract.get("slide_size_pt") or [960.0, 540.0])[:2]

    issues: list[dict[str, Any]] = []
    for sl in slides:
        s_no = int(sl["slide"])
        sc = scene_map.get(s_no, "cover" if s_no == 1 else ("closing" if s_no == total_slides else ""))
        vis_slots = [
            s for s in (sl.get("slots") or [])
            if (s.get("box_pt") or [0, 0, 0, 0])[0] < sw_pt - 2.0
            and (s.get("box_pt") or [0, 0, 0, 0])[1] < sh_pt - 2.0
        ]
        real_charts = [c for c in (sl.get("charts") or []) if not c.get("is_decorative")]
        real_tables = list(sl.get("tables") or [])
        content_pics = [p for p in (sl.get("replaceable_pics") or []) if p.get("role") == "content_photo"]
        joined_sample = " ".join(str(s.get("text") or "").strip() for s in vis_slots[:6]).strip()
        all_slide_text = " ".join(str(s.get("text") or "").strip() for s in vis_slots).strip()

        if sc == "closing" and (real_tables or real_charts):
            issues.append({
                "slide": s_no,
                "target_scene": sc,
                "reason": "data_table_or_chart_in_closing_scene",
                "detail": f"第 {s_no} 页目标场景为 closing（封底致谢页），但实际混入了数据表格({len(real_tables)})或图表({len(real_charts)})",
            })
            continue

        if sc in _CONTENT_SCENES or (s_no not in (1, total_slides) and sc not in ("cover", "toc", "closing", "section_divider")):
            if _NAV_HELP_OR_PROMO_RE.search(all_slide_text):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "nav_help_or_promo_in_content_scene",
                    "detail": f"第 {s_no} 页目标场景为 {sc}，但实际抽到了模板导航帮助/使用说明/图标版权页",
                })
                continue
            if _CLOSING_HDR_RE.search(joined_sample) and len(vis_slots) <= 5 and not real_charts and not real_tables:
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "closing_slide_in_content_scene",
                    "detail": f"第 {s_no} 页目标场景为 {sc}，但实际抽到了致谢/封底页 ({joined_sample[:24]})",
                })
                continue
            if _TOC_HDR_RE.search(joined_sample) and not real_charts and not real_tables and len(vis_slots) <= 10:
                # Check if top display word is literally 目录
                lead_txts = [str(s.get("text") or "").strip() for s in vis_slots[:3]]
                if any(t in ("目录", "汇报目录", "CONTENTS", "CONTENT") for t in lead_txts) or "".join(lead_txts[:2]) == "目录":
                    issues.append({
                        "slide": s_no,
                        "target_scene": sc,
                        "reason": "toc_slide_in_content_scene",
                        "detail": f"第 {s_no} 页目标场景为 {sc}，但实际抽到了目录页",
                    })
                    continue
            if len(vis_slots) <= 2 and not real_charts and not real_tables:
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "cover_or_divider_in_content_scene",
                    "detail": f"第 {s_no} 页目标场景为 {sc}，但实际仅有 {len(vis_slots)} 个文字框且无图表/表格（疑似封面或章节过渡页）",
                })
                continue

        if sc in _WORKFLOW_TIMELINE_SCENES and len(real_charts) >= 2:
            issues.append({
                "slide": s_no,
                "target_scene": sc,
                "reason": "kpi_charts_in_workflow_scene",
                "detail": f"第 {s_no} 页目标场景为 {sc}（有序步骤/时间轴场景），但实际混入了 {len(real_charts)} 张图表的 KPI 多图看板",
            })
        elif sc == "comparison_table" and not real_tables and len(vis_slots) < 7:
            issues.append({
                "slide": s_no,
                "target_scene": sc,
                "reason": "comparison_table_missing_structure",
                "detail": f"第 {s_no} 页目标场景为 comparison_table，但无原生表格且文字槽位仅 {len(vis_slots)} 个，无法承载多维对比",
            })
        elif sc in ("market_charts", "finance_equity", "financial_plan") and not real_charts and not real_tables and len(vis_slots) < 5:
            issues.append({
                "slide": s_no,
                "target_scene": sc,
                "reason": "chart_scene_missing_chart",
                "detail": f"第 {s_no} 页目标场景为 {sc}，但无图表/表格且槽位不足",
            })
        elif sc == "toc" and len(vis_slots) < 3:
            issues.append({
                "slide": s_no,
                "target_scene": sc,
                "reason": "toc_too_sparse",
                "detail": f"第 {s_no} 页目录页仅 {len(vis_slots)} 个槽位，缺少章节条目",
            })
        elif len(vis_slots) == 0 and not real_charts and not real_tables and not content_pics:
            issues.append({
                "slide": s_no,
                "target_scene": sc,
                "reason": "empty_uneditable_slide",
                "detail": f"第 {s_no} 页无任何可编辑文字框、图表或内容图槽位",
            })

    return issues


_REL_TYPE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
_REL_TYPE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"


def _hex_lum(hex_rgb: str) -> float:
    hx = str(hex_rgb or "FFFFFF").lstrip("#")
    if len(hx) != 6:
        return 1.0
    try:
        r, g, b = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
        return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0
    except Exception:
        return 1.0


def _resolve_scheme_colors(zmap: dict[str, bytes]) -> dict[str, str]:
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
    scheme: dict[str, str] = {"lt1": "FFFFFF", "dk1": "000000"}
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
                            scheme[nm] = srgb.get("val", "").upper()
                        elif sysc is not None and sysc.get("lastClr"):
                            scheme[nm] = sysc.get("lastClr", "").upper()
                break
            except Exception:
                pass
    for k, v in list(cmap.items()):
        if v in scheme:
            scheme[k] = scheme[v]
    return scheme


def _resolve_clr_parent(node: ET._Element | None, scheme: dict[str, str]) -> tuple[str, float] | None:
    if node is None:
        return None
    srgb = node.find(f"{{{A_NS}}}srgbClr")
    if srgb is not None and srgb.get("val"):
        return apply_color_transforms(srgb.get("val", "FFFFFF"), list(srgb))
    sc = node.find(f"{{{A_NS}}}schemeClr")
    if sc is not None and sc.get("val"):
        base = scheme.get(sc.get("val", ""))
        if base:
            return apply_color_transforms(base, list(sc))
    sysc = node.find(f"{{{A_NS}}}sysClr")
    if sysc is not None and sysc.get("lastClr"):
        return apply_color_transforms(sysc.get("lastClr", "FFFFFF"), list(sysc))
    pr = node.find(f"{{{A_NS}}}prstClr")
    if pr is not None:
        val = (pr.get("val") or "").lower()
        if val == "white":
            return apply_color_transforms("FFFFFF", list(pr))
        if val == "black":
            return apply_color_transforms("000000", list(pr))
    return None


def _resolve_container_fill(
    container: ET._Element | None,
    scheme: dict[str, str],
    rmap: dict[str, str],
    zmap: dict[str, bytes],
) -> tuple[str, float] | None:
    if container is None or container.find(f"{{{A_NS}}}noFill") is not None:
        return None
    sf = container.find(f"{{{A_NS}}}solidFill")
    if sf is not None:
        return _resolve_clr_parent(sf, scheme)
    stops = container.findall(f"{{{A_NS}}}gradFill/{{{A_NS}}}gsLst/{{{A_NS}}}gs")
    if stops:
        effs = [c for gs in stops if (c := _resolve_clr_parent(gs, scheme)) is not None]
        if effs:
            r = round(sum(int(h[0:2], 16) for h, _ in effs) / len(effs))
            g = round(sum(int(h[2:4], 16) for h, _ in effs) / len(effs))
            b = round(sum(int(h[4:6], 16) for h, _ in effs) / len(effs))
            return (f"{r:02X}{g:02X}{b:02X}", sum(a for _, a in effs) / len(effs))
    bf = container.find(f"{{{A_NS}}}blipFill/{{{A_NS}}}blip")
    if bf is not None:
        mp = rmap.get(bf.get(f"{{{R_NS}}}embed", ""), "")
        if mp and mp in zmap:
            try:
                with Image.open(io.BytesIO(zmap[mp])) as im:
                    arr = np.asarray(im.convert("RGBA").resize((32, 18)), dtype=np.float32)
                    a_m = float(arr[..., 3].mean() / 255.0)
                    vis = arr[..., 3] >= 32
                    if a_m > 0.1 and vis.any():
                        rm = round(float(arr[..., 0][vis].mean()))
                        gm = round(float(arr[..., 1][vis].mean()))
                        bm = round(float(arr[..., 2][vis].mean()))
                        return (f"{rm:02X}{gm:02X}{bm:02X}", a_m)
            except Exception:
                pass
    return None


def _inspect_pptx_slide_polarity(pptx_path: str | Path, slide_idx: int) -> dict[str, Any]:
    """Inspect actual OOXML stage background luminance and text luminance polarity of 1-based `slide_idx`."""
    try:
        with zipfile.ZipFile(str(pptx_path), "r") as zf:
            zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}
        slide_parts, (sw, sh) = _slide_paths_and_size(zmap)
        if not (1 <= slide_idx <= len(slide_parts)):
            return {"stage_lum": 0.5, "stage_hex": "808080", "light_text_runs": 0, "dark_text_runs": 0}
        sp = slide_parts[slide_idx - 1]
        scheme = _resolve_scheme_colors(zmap)

        def _part_rmap(part_name: str | None) -> tuple[dict[str, str], str | None, str | None]:
            if not part_name:
                return {}, None, None
            rp = _rels_path(part_name)
            if rp not in zmap:
                return {}, None, None
            rm: dict[str, str] = {}
            lay, mas = None, None
            for r in ET.fromstring(zmap[rp]):
                if r.get("TargetMode") == "External":
                    continue
                tgt = _resolve_rel(part_name, r.get("Target", ""))
                rm[r.get("Id") or ""] = tgt
                if r.get("Type") == _REL_TYPE_LAYOUT:
                    lay = tgt
                elif r.get("Type") == _REL_TYPE_MASTER:
                    mas = tgt
            return rm, lay, mas

        rm_s, lay_p, _ = _part_rmap(sp)
        rm_l, _, mas_p = _part_rmap(lay_p) if lay_p and lay_p in zmap else ({}, None, None)
        rm_m, _, _ = _part_rmap(mas_p) if mas_p and mas_p in zmap else ({}, None, None)

        chain: list[tuple[str, ET._Element, dict[str, str]]] = []
        if mas_p and mas_p in zmap:
            chain.append((mas_p, ET.fromstring(zmap[mas_p]), rm_m))
        if lay_p and lay_p in zmap:
            chain.append((lay_p, ET.fromstring(zmap[lay_p]), rm_l))
        rt_s = ET.fromstring(zmap[sp])
        chain.append((sp, rt_s, rm_s))

        stage_hex = scheme.get("bg1", "FFFFFF")
        for _p_c, rt_c, rm_c in chain:
            bg_el = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg")
            if bg_el is not None:
                c = _resolve_container_fill(bg_el.find(f"{{{P_NS}}}bgPr"), scheme, rm_c, zmap)
                if c:
                    stage_hex = composite_over_hex(c[0], stage_hex, c[1])
                bg_ref = bg_el.find(f"{{{P_NS}}}bgRef")
                if bg_ref is not None:
                    cr = _resolve_clr_parent(bg_ref, scheme)
                    if cr:
                        stage_hex = composite_over_hex(cr[0], stage_hex, cr[1])

        slide_area = max(1.0, sw * sh)
        for p_c, rt_c, rm_c in chain:
            tr = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            if tr is None:
                continue
            is_sl = p_c == sp
            for ln, el, bx in _iter_tree_world(tr):
                if not is_sl and el.find(f".//{{{P_NS}}}ph") is not None:
                    continue
                if bx[2] * bx[3] < 0.60 * slide_area:
                    continue
                if ln == "sp":
                    tx = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                    if tx:
                        continue
                    c = _resolve_container_fill(el.find(f"{{{P_NS}}}spPr"), scheme, rm_c, zmap)
                    if c is None and el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}noFill") is None:
                        st = el.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef")
                        if st is not None and (st.get("idx") or "0") != "0":
                            c = _resolve_clr_parent(st, scheme)
                    if c and c[1] >= 0.45:
                        stage_hex = composite_over_hex(c[0], stage_hex, c[1])
                elif ln == "pic":
                    bf = el.find(f".//{{{A_NS}}}blip")
                    mp = rm_c.get(bf.get(f"{{{R_NS}}}embed", ""), "") if bf is not None else ""
                    if mp and mp in zmap:
                        try:
                            with Image.open(io.BytesIO(zmap[mp])) as im:
                                arr = np.asarray(im.convert("RGBA").resize((32, 18)), dtype=np.float32)
                                a_m = float(arr[..., 3].mean() / 255.0)
                                vis = arr[..., 3] >= 32
                                if a_m >= 0.45 and vis.any():
                                    rm = round(float(arr[..., 0][vis].mean()))
                                    gm = round(float(arr[..., 1][vis].mean()))
                                    bm = round(float(arr[..., 2][vis].mean()))
                                    stage_hex = composite_over_hex(f"{rm:02X}{gm:02X}{bm:02X}", stage_hex, a_m)
                        except Exception:
                            pass

        light_runs = 0
        dark_runs = 0
        for r_el in rt_s.findall(f".//{{{A_NS}}}r"):
            if not "".join(t.text or "" for t in r_el.findall(f"{{{A_NS}}}t")).strip():
                continue
            rpr = r_el.find(f"{{{A_NS}}}rPr")
            fc = _resolve_clr_parent(rpr.find(f"{{{A_NS}}}solidFill") if rpr is not None else None, scheme)
            if fc and fc[1] >= 0.5:
                rl = _hex_lum(fc[0])
                if rl >= 0.68:
                    light_runs += 1
                elif rl <= 0.35:
                    dark_runs += 1

        return {
            "stage_lum": round(_hex_lum(stage_hex), 3),
            "stage_hex": stage_hex,
            "light_text_runs": light_runs,
            "dark_text_runs": dark_runs,
        }
    except Exception:
        return {"stage_lum": 0.5, "stage_hex": "808080", "light_text_runs": 0, "dark_text_runs": 0}


def _ensure_swapped_slide_stage_polarity(
    pptx_path: Path,
    *,
    slide_num: int,
    want_dark: bool,
    ref_dark_hex: str,
) -> None:
    """Guarantee a swapped slide in a dark deck never renders on an unharmonized white background."""
    if not want_dark:
        return
    pol = _inspect_pptx_slide_polarity(pptx_path, slide_num)
    if pol["stage_lum"] < 0.42:
        return

    with zipfile.ZipFile(str(pptx_path), "r") as zf:
        zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}
    slide_parts, (sw, sh) = _slide_paths_and_size(zmap)
    if not (1 <= slide_num <= len(slide_parts)):
        return
    sp = slide_parts[slide_num - 1]
    scheme = _resolve_scheme_colors(zmap)
    rt = ET.fromstring(zmap[sp])
    csld = rt.find(f"{{{P_NS}}}cSld")
    if csld is None:
        return

    # Remove any full-canvas empty bright white <p:sp> backdrop sitting directly on the swapped slide
    sp_tree = csld.find(f"{{{P_NS}}}spTree")
    slide_area = max(1.0, sw * sh)
    if sp_tree is not None:
        for ln, el, bx in list(_iter_tree_world(sp_tree)):
            if ln == "sp" and bx[2] * bx[3] >= 0.72 * slide_area:
                tx = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                if not tx:
                    c = _resolve_container_fill(el.find(f"{{{P_NS}}}spPr"), scheme, {}, zmap)
                    if c and _hex_lum(c[0]) >= 0.75 and el.getparent() is not None:
                        el.getparent().remove(el)

    dark_hex = ref_dark_hex.lstrip("#").upper()
    if len(dark_hex) != 6 or _hex_lum(dark_hex) >= 0.35:
        dark_hex = "0B0F1A"

    old_bg = csld.find(f"{{{P_NS}}}bg")
    if old_bg is not None:
        csld.remove(old_bg)
    bg_el = ET.Element(f"{{{P_NS}}}bg")
    bg_pr = ET.SubElement(bg_el, f"{{{P_NS}}}bgPr")
    sf_el = ET.SubElement(bg_pr, f"{{{A_NS}}}solidFill")
    ET.SubElement(sf_el, f"{{{A_NS}}}srgbClr", val=dark_hex)
    ET.SubElement(bg_pr, f"{{{A_NS}}}effectLst")
    csld.insert(0, bg_el)

    zmap[sp] = ET.tostring(rt, xml_declaration=True, encoding="UTF-8", standalone="yes")
    with zipfile.ZipFile(str(pptx_path), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)


def _find_verified_replacement_slide(
    *,
    mode: str,
    target_scene: str,
    resolved_style: str,
    anchor_deck_meta: dict[str, Any],
    excluded_pairs: set[tuple[str, int]],
    donor_query: str | None = None,
    cache_dir: Path | None = None,
    expected_polarity: str | None = None,
) -> dict[str, Any]:
    """Locate the highest-affinity structurally-verified replacement slide in the same color family & stage polarity."""
    from .cool_bank import (
        COMPATIBLE_FAMILIES,
        SCENE_ALIASES,
        _effective_deck_polarity,
        _slide_matches_scene,
        load_cool_bank,
        load_cool_manifest,
        _resolve_ms_root,
    )
    from .scientific_bank import (
        _resolve_hf_root,
        _sci_slide_affinity,
        build_or_load_scientific_bank,
    )
    from ..vault.connectors import HFScientificVault, MSCoolVault

    canon_sc = SCENE_ALIASES.get(target_scene, target_scene) if mode == "flagship_3d" else target_scene

    if mode == "flagship_3d":
        ms_root = _resolve_ms_root(cache_dir)
        bank = load_cool_bank(cache_dir)
        manifest = load_cool_manifest(cache_dir)
        cap_lookup = {(c.get("orig_rel"), int(c.get("p", 0))): c for c in (manifest.get("capsules") or [])}
        deck_slim_lookup = {d.get("orig_rel"): d for d in (manifest.get("decks") or [])}
        compat_fams = set(COMPATIBLE_FAMILIES.get(resolved_style, [resolved_style]))
        anchor_rel = str(anchor_deck_meta.get("rel") or "")
        anchor_entry = next((d for d in bank.get("decks", []) if d.get("rel") == anchor_rel or d.get("name") == anchor_deck_meta.get("name")), None)
        default_pol = "light" if resolved_style in ("cobalt_light", "emerald_fresh") else "dark"
        target_pol = expected_polarity or (_effective_deck_polarity(anchor_entry) if anchor_entry else default_pol)
        target_sz = tuple(round(x) for x in (anchor_deck_meta.get("size_pt") or [960, 540]))

        scored: list[tuple[float, dict[str, Any], dict[str, Any]]] = []
        for d in bank.get("decks", []):
            if donor_query and donor_query.lower() not in (d.get("name", "") + " " + d.get("rel", "")).lower():
                continue
            if not donor_query:
                if d.get("color_family") not in compat_fams:
                    continue
                if _effective_deck_polarity(d) != target_pol:
                    continue
                if tuple(round(x) for x in d.get("size_pt", [0, 0])) != target_sz:
                    continue
            same_anchor_b = 14.0 if d.get("rel") == anchor_rel else 0.0
            exact_fam_b = 18.0 if d.get("color_family") == resolved_style else 0.0
            has_cap_deck = d.get("rel")
            for s in d.get("slides", []):
                pno = int(s["p"])
                if (d["name"], pno) in excluded_pairs or (d["rel"], pno) in excluded_pairs:
                    continue
                if not slide_meta_satisfies_scene(s, canon_sc, mode="flagship_3d"):
                    continue
                aff = _slide_matches_scene(s, canon_sc)
                if aff <= 0:
                    continue
                if canon_sc == "comparison_table" and not s.get("tables"):
                    aff -= 35.0
                if canon_sc in ("market_charts", "experimental_results") and not s.get("charts"):
                    aff -= 28.0
                cap_b = 6.0 if (has_cap_deck, pno) in cap_lookup else 0.0
                scored.append((aff + same_anchor_b + exact_fam_b + cap_b, d, s))

        if not scored:
            raise ValueError(f"No structurally verified flagship slide found for scene={target_scene!r}, style={resolved_style!r}")
        scored.sort(key=lambda x: -x[0])
        vault = MSCoolVault(cache_dir=ms_root)
        for _sc_val, win_d, win_s in scored:
            pno_w = int(win_s["p"])
            cap_hit = cap_lookup.get((win_d["rel"], pno_w))
            if cap_hit and cap_hit.get("vault_path"):
                local_src = vault.fetch_file(cap_hit["vault_path"], timeout=120)
                src_slide_idx = 1
            else:
                vp = (deck_slim_lookup.get(win_d["rel"]) or {}).get("vault_path")
                if not vp:
                    continue
                local_src = vault.fetch_file(vp, timeout=240)
                src_slide_idx = pno_w

            pol = _inspect_pptx_slide_polarity(local_src, src_slide_idx)
            if target_pol == "dark":
                if pol["stage_lum"] >= 0.45:
                    continue
                if pol["dark_text_runs"] >= 2 and pol["dark_text_runs"] > pol["light_text_runs"]:
                    continue
            else:
                if canon_sc not in ("cover", "closing") and pol["stage_lum"] <= 0.32:
                    continue

            return {
                "src": str(local_src),
                "slide": src_slide_idx,
                "orig_p": pno_w,
                "deck_name": win_d["name"],
                "rel": win_d["rel"],
                "color_family": win_d["color_family"],
                "target_scene": canon_sc,
                "source_role": "anchor" if win_d["rel"] == anchor_rel else "donor",
            }
        raise ValueError(
            f"No polarity-compatible structurally verified flagship slide found for scene={target_scene!r}, style={resolved_style!r}, polarity={target_pol!r}"
        )

    # Scientific mode
    hf_root = _resolve_hf_root(cache_dir)
    s_bank = build_or_load_scientific_bank(cache_dir)
    anchor_rel_s = str(anchor_deck_meta.get("rel") or "")
    scored_s: list[tuple[float, dict[str, Any], dict[str, Any]]] = []
    for d in s_bank.get("decks", []):
        if donor_query and donor_query.lower() not in (d.get("name", "") + " " + d.get("rel", "")).lower():
            continue
        if not donor_query and d.get("color_family") != resolved_style:
            continue
        same_a_b = 14.0 if d.get("rel") == anchor_rel_s else 0.0
        for s in d.get("slides", []):
            pno = int(s["p"])
            if (d["name"], pno) in excluded_pairs or (d["rel"], pno) in excluded_pairs:
                continue
            if not slide_meta_satisfies_scene(s, canon_sc, mode="scientific"):
                continue
            aff = _sci_slide_affinity(s, canon_sc)
            if aff <= 0:
                continue
            if canon_sc == "comparison_table" and int(s.get("tables", 0) or 0) < 1:
                aff -= 35.0
            if canon_sc in ("market_charts", "experimental_results") and int(s.get("charts", 0) or 0) < 1:
                aff -= 25.0
            scored_s.append((aff + same_a_b, d, s))

    if not scored_s:
        raise ValueError(f"No structurally verified scientific slide found for scene={target_scene!r}, palette={resolved_style!r}")
    scored_s.sort(key=lambda x: -x[0])
    sci_want_dark = expected_polarity == "dark"
    for _sc_val, win_d, win_s in scored_s:
        cand_p = Path(win_d["path"]) if win_d.get("path") else (hf_root / Path(win_d["rel"]))
        if not (cand_p.is_file() and cand_p.stat().st_size > 0):
            cand_p = HFScientificVault(cache_dir=hf_root).fetch_file(win_d["rel"], timeout=120)
        pol = _inspect_pptx_slide_polarity(cand_p, int(win_s["p"]))
        if sci_want_dark:
            if pol["stage_lum"] >= 0.45:
                continue
        elif canon_sc not in ("cover", "closing") and pol["stage_lum"] <= 0.32:
            continue
        return {
            "src": str(cand_p),
            "slide": int(win_s["p"]),
            "orig_p": int(win_s["p"]),
            "deck_name": win_d["name"],
            "rel": win_d["rel"],
            "color_family": win_d["color_family"],
            "target_scene": canon_sc,
            "source_role": "anchor" if win_d["rel"] == anchor_rel_s else "donor",
        }
    raise ValueError(f"No polarity-compatible scientific slide found for scene={target_scene!r}, palette={resolved_style!r}")


def _find_custom_template_replacement_slide(
    *,
    anchor_meta: dict[str, Any],
    eff_scene: str,
    resolved_style: str,
    excluded_pairs: set[tuple[str, int]],
) -> dict[str, Any]:
    """Strictly select an unused replacement slide from the user's OWN custom `.pptx` template without touching cloud vaults."""
    from .cool_bank import SCENE_ALIASES
    from .custom_template import inspect_custom_template

    raw_path = str(anchor_meta.get("path") or "").strip()
    if not raw_path:
        raise ValueError("自定义模板 contract 缺少 anchor_deck.path，无法在自有模板内安全换页")
    user_pptx = Path(raw_path).resolve()
    if not user_pptx.is_file():
        raise ValueError(f"自定义模板源文件不存在: {user_pptx}")

    prof = inspect_custom_template(user_pptx, out_dir=None, render_preview=False)
    tpl_name = str(anchor_meta.get("name") or prof.get("template_name") or user_pptx.stem)
    tpl_rel = str(anchor_meta.get("rel") or user_pptx.name)
    canon_eff = SCENE_ALIASES.get(eff_scene, eff_scene)
    inf_mode = str(prof.get("inferred_mode") or "scientific")

    used_pnos: set[int] = set()
    for dn, op in excluded_pairs:
        if dn in (tpl_name, prof.get("template_name"), tpl_rel, user_pptx.name, user_pptx.stem):
            used_pnos.add(int(op))

    scored_custom: list[tuple[float, dict[str, Any]]] = []
    for s in prof.get("slides") or []:
        pno = int(s.get("p", 0) or 0)
        if pno <= 0 or s.get("skip") or s.get("scene") == "template_promo":
            continue
        if pno in used_pnos or (tpl_name, pno) in excluded_pairs or (tpl_rel, pno) in excluded_pairs:
            continue
        satisfies = slide_meta_satisfies_scene(s, eff_scene, mode=inf_mode) or (
            canon_eff != eff_scene and slide_meta_satisfies_scene(s, canon_eff, mode=inf_mode)
        )
        if not satisfies:
            continue
        sc_bonus = 45.0 if s.get("scene") in (eff_scene, canon_eff) else 0.0
        tb_bonus = 35.0 if (canon_eff == "comparison_table" and int(s.get("tables", 0) or 0) >= 1) else 0.0
        ch_bonus = 30.0 if (canon_eff in ("market_charts", "experimental_results", "finance_equity") and int(s.get("charts", 0) or 0) >= 1) else 0.0
        slot_bonus = min(22.0, float(s.get("n_t", 0) or 0) * 1.4)
        scored_custom.append((sc_bonus + tb_bonus + ch_bonus + slot_bonus, s))

    if not scored_custom:
        raise LookupError(
            f"自定义模板 {tpl_name} 中未找到满足场景 '{eff_scene}' 的其他可用候选页（已拒绝跨库混入外部模板）"
        )

    scored_custom.sort(key=lambda item: (-item[0], int(item[1]["p"])))
    win_s = scored_custom[0][1]
    return {
        "src": str(user_pptx),
        "slide": int(win_s["p"]),
        "orig_p": int(win_s["p"]),
        "deck_name": tpl_name,
        "rel": tpl_rel,
        "color_family": resolved_style,
        "target_scene": eff_scene,
        "source_role": "anchor",
    }


def swap_single_slide_in_assembled(
    assembled_pptx: str | Path,
    contract_path: str | Path,
    *,
    slide_num: int,
    target_scene: str | None = None,
    donor_query: str | None = None,
    spec_template_path: str | Path | None = None,
    cache_dir: Path | None = None,
    extra_excluded: set[tuple[str, int]] | None = None,
) -> dict[str, Any]:
    """Hot-swap a single slide (1-based `slide_num`) inside `assembled.pptx`, preserving all other slides untouched."""
    pptx_p = Path(assembled_pptx).resolve()
    c_p = Path(contract_path).resolve()
    old_contract = json.loads(c_p.read_text(encoding="utf-8"))
    total_slides = len(old_contract.get("slides") or [])
    if not (1 <= slide_num <= total_slides):
        raise ValueError(f"slide_num={slide_num} out of range (1..{total_slides})")

    is_custom_tpl = bool(old_contract.get("custom_user_template"))
    mode = str(old_contract.get("mode") or "flagship_3d")
    topic = str(old_contract.get("topic") or "Presentation")
    resolved_style = str(old_contract.get("resolved_style") or ("nsfc_navy" if mode == "scientific" else "neon_blue"))
    font_profile = old_contract.get("font_profile") or {}
    anchor_meta = old_contract.get("anchor_deck") or {}
    slide_scenes = list(old_contract.get("slide_scenes") or [])

    cur_meta = next((x for x in slide_scenes if int(x.get("slide", 0)) == slide_num), {})
    eff_scene = target_scene or str(cur_meta.get("target_scene") or "general_layout")

    excluded: set[tuple[str, int]] = set(extra_excluded or set())
    for item in slide_scenes:
        dn = str(item.get("deck_name") or "")
        op = int(item.get("orig_p") or 0)
        if dn and op > 0:
            excluded.add((dn, op))
        if is_custom_tpl and op > 0:
            if anchor_meta.get("name"):
                excluded.add((str(anchor_meta["name"]), op))
            if anchor_meta.get("rel"):
                excluded.add((str(anchor_meta["rel"]), op))

    # Measure current deck stage polarity before swapping so dark flagship decks stay strictly dark
    ref_stage_lums: list[float] = []
    ref_dark_hex = get_palette(resolved_style, mode=mode).stage_bg
    if not is_custom_tpl and pptx_p.is_file():
        ref_indices = [i for i in range(2, total_slides) if i != slide_num] or [i for i in range(1, total_slides + 1) if i != slide_num]
        for r_idx in ref_indices:
            p_inf = _inspect_pptx_slide_polarity(pptx_p, r_idx)
            ref_stage_lums.append(float(p_inf["stage_lum"]))
            if float(p_inf["stage_lum"]) <= 0.32:
                ref_dark_hex = str(p_inf["stage_hex"])
    if ref_stage_lums:
        want_dark_stage = float(np.median(ref_stage_lums)) <= 0.35
    else:
        want_dark_stage = (mode == "flagship_3d" and resolved_style in _DARK_FLAGSHIP_STYLES)

    if is_custom_tpl:
        rep = _find_custom_template_replacement_slide(
            anchor_meta=anchor_meta,
            eff_scene=eff_scene,
            resolved_style=resolved_style,
            excluded_pairs=excluded,
        )
    else:
        rep = _find_verified_replacement_slide(
            mode=mode,
            target_scene=eff_scene,
            resolved_style=resolved_style,
            anchor_deck_meta=anchor_meta,
            excluded_pairs=excluded,
            donor_query=donor_query,
            cache_dir=cache_dir,
            expected_polarity="dark" if want_dark_stage else ("light" if mode == "flagship_3d" else None),
        )

    with tempfile.TemporaryDirectory(prefix="openppt_swap_") as td:
        snap_pptx = Path(td) / "prev_assembled.pptx"
        shutil.copy2(pptx_p, snap_pptx)
        seq: list[dict[str, Any]] = []
        for idx in range(1, total_slides + 1):
            if idx == slide_num:
                # For vault swaps from external/capsule files, mark source_role='donor' during shell harmonization
                # so anchor dark backdrop & top chrome are always unified onto the replacement slide.
                eff_role = (
                    rep["source_role"]
                    if is_custom_tpl
                    else ("donor" if Path(rep["src"]).resolve() != snap_pptx.resolve() else rep["source_role"])
                )
                seq.append({
                    "src": rep["src"],
                    "slide": int(rep["slide"]),
                    "orig_p": int(rep["orig_p"]),
                    "source_role": eff_role,
                    "target_scene": rep["target_scene"],
                    "color_family": rep["color_family"],
                    "note": f"S{idx:02d} {rep['target_scene']} ({rep['deck_name']} P{rep['orig_p']})",
                })
            else:
                prev_sc = next((x for x in slide_scenes if int(x.get("slide", 0)) == idx), {})
                seq.append({
                    "src": str(snap_pptx),
                    "slide": idx,
                    "orig_p": int(prev_sc.get("orig_p") or idx),
                    "source_role": "anchor",
                    "target_scene": str(prev_sc.get("target_scene") or "general_layout"),
                    "color_family": resolved_style,
                    "note": f"S{idx:02d} kept",
                })

        recipe = {
            "mode": mode,
            "custom_user_template": is_custom_tpl,
            "topic": topic,
            "resolved_style": resolved_style,
            "font_profile": font_profile,
            "anchor_pptx": str(snap_pptx),
            "anchor_color_family": anchor_meta.get("color_family") or resolved_style,
            "bg_mode": "donor",
            "strip_timing_audio": True,
            "sequence": seq,
        }
        compose_pure_ooxml(recipe, pptx_p)
        if not is_custom_tpl:
            h_spec = auto_build_harmonize_spec(pptx_p, seq, chapters=None, mode=mode)
            harmonize_assembled_shell(pptx_p, pptx_p, h_spec)
            _ensure_swapped_slide_stage_polarity(
                pptx_p,
                slide_num=slide_num,
                want_dark=want_dark_stage,
                ref_dark_hex=ref_dark_hex,
            )
            if mode == "scientific" or (rep["color_family"] and rep["color_family"] != (anchor_meta.get("color_family") or resolved_style)):
                align_donor_slides_to_anchor_hue(pptx_p, pptx_p, seq)

    # Refresh contract & spec_template while preserving deck-level metadata
    new_contract = extract_slot_contract(pptx_p)
    new_contract["topic"] = topic
    new_contract["mode"] = mode
    new_contract["custom_user_template"] = is_custom_tpl
    new_contract["resolved_style"] = resolved_style
    new_contract["font_profile"] = font_profile
    new_contract["anchor_deck"] = anchor_meta

    updated_scenes: list[dict[str, Any]] = []
    for idx in range(1, total_slides + 1):
        if idx == slide_num:
            updated_scenes.append({
                "slide": idx,
                "target_scene": rep["target_scene"],
                "deck_name": rep["deck_name"],
                "orig_p": int(rep["orig_p"]),
            })
        else:
            prev_sc = next((x for x in slide_scenes if int(x.get("slide", 0)) == idx), {"slide": idx, "target_scene": "general_layout", "deck_name": "", "orig_p": idx})
            updated_scenes.append(prev_sc)
    new_contract["slide_scenes"] = updated_scenes
    new_contract["visual_prompts"] = compile_visual_constraints(
        new_contract,
        topic=topic,
        mode=mode,
        style=resolved_style,
        anchor_hue=None,
    )
    c_p.write_text(json.dumps(new_contract, ensure_ascii=False, indent=2), encoding="utf-8")

    st_p = Path(spec_template_path).resolve() if spec_template_path else (c_p.parent / "spec_template.json")
    new_spec_tpl = build_spec_template(new_contract, contract_path=c_p)
    if st_p.is_file():
        try:
            existing_tpl = json.loads(st_p.read_text(encoding="utf-8"))
            existing_slides = existing_tpl.get("slides") or {}
            existing_slides[str(slide_num)] = (new_spec_tpl.get("slides") or {}).get(str(slide_num), {})
            existing_tpl["slides"] = existing_slides
            existing_tpl["sync_groups"] = new_spec_tpl.get("sync_groups", {})
            existing_tpl["required_visuals"] = new_spec_tpl.get("required_visuals", [])
            st_p.write_text(json.dumps(existing_tpl, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            st_p.write_text(json.dumps(new_spec_tpl, ensure_ascii=False, indent=2), encoding="utf-8")
    else:
        st_p.write_text(json.dumps(new_spec_tpl, ensure_ascii=False, indent=2), encoding="utf-8")

    swapped_slide_tpl = (new_spec_tpl.get("slides") or {}).get(str(slide_num), {})
    swapped_visuals = [rv for rv in (new_spec_tpl.get("required_visuals") or []) if int(rv.get("slide", 0)) == slide_num]
    return {
        "status": "swapped",
        "slide": slide_num,
        "target_scene": rep["target_scene"],
        "previous_source": f"{cur_meta.get('deck_name', '')} P{cur_meta.get('orig_p', '')}".strip(),
        "new_source": f"{rep['deck_name']} P{rep['orig_p']}",
        "assembled_pptx": str(pptx_p),
        "contract": str(c_p),
        "spec_template": str(st_p),
        "new_slide_spec_template": swapped_slide_tpl,
        "new_slide_required_visuals": swapped_visuals,
    }

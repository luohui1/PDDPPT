"""Scene-structure verification & single-slide OOXML hot-swap engine.

Eliminates blind tag-only slide selection ('comparison_table' pulling a cover/divider page)
and enables 1-command single-slide replacement (`openppt swap-slide`) during visual QA.
"""
from __future__ import annotations

import json
from pathlib import Path
import re
import shutil
import tempfile
from typing import Any

from ..assembler import (
    align_donor_slides_to_anchor_hue,
    auto_build_harmonize_spec,
    compose_pure_ooxml,
    harmonize_assembled_shell,
)
from ..rewriter.slot_contract import build_spec_template, extract_slot_contract
from ..visuals import compile_visual_constraints

_CLOSING_HDR_RE = re.compile(r"^(?:感谢|致谢|谢谢|敬请|欢迎批评|汇报完毕|THANK\s*YOU|THANKS|Q\s*&\s*A)", re.IGNORECASE)
_TOC_HDR_RE = re.compile(r"^(?:目录|汇报目录|汇报提纲|CONTENTS?|CATALOG|INDEX)\b", re.IGNORECASE)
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
    """Hard structural gate preventing mislabeled cover/TOC/divider/closing slides from entering content scenes."""
    pno = int(slide_meta.get("p", 0) or 0)
    orig_sc = str(slide_meta.get("scene") or "")
    hdr = str(slide_meta.get("hdr") or "").strip()
    n_t = _count_meta(slide_meta.get("n_t"))
    n_ch = _count_meta(slide_meta.get("charts"))
    n_tb = _count_meta(slide_meta.get("tables"))
    n_pic = _count_meta(slide_meta.get("pics") if "pics" in slide_meta else slide_meta.get("n_pic"))

    if target_scene == "cover":
        return pno == 1 or orig_sc == "cover"
    if pno == 1:
        return False

    if target_scene == "closing":
        return orig_sc == "closing" or bool(_CLOSING_HDR_RE.search(hdr))

    if target_scene == "toc":
        return orig_sc == "toc" or (bool(_TOC_HDR_RE.search(hdr)) and n_t >= 3)

    if target_scene == "section_divider":
        return orig_sc == "section_divider" or (1 <= n_t <= 6 and n_ch == 0 and n_tb == 0)

    # For ALL content scenes: strictly forbid cover, closing, TOC, or 1-2 box section divider pages!
    if orig_sc in ("cover", "closing", "toc", "section_divider"):
        return False
    if _CLOSING_HDR_RE.search(hdr) or _TOC_HDR_RE.search(hdr):
        return False
    if n_t <= 2 and n_ch == 0 and n_tb == 0:
        return False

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

        if sc in _CONTENT_SCENES or (s_no not in (1, total_slides) and sc not in ("cover", "toc", "closing", "section_divider")):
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

        if sc == "comparison_table" and not real_tables and len(vis_slots) < 7:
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


def _find_verified_replacement_slide(
    *,
    mode: str,
    target_scene: str,
    resolved_style: str,
    anchor_deck_meta: dict[str, Any],
    excluded_pairs: set[tuple[str, int]],
    donor_query: str | None = None,
    cache_dir: Path | None = None,
) -> dict[str, Any]:
    """Locate the highest-affinity structurally-verified replacement slide in the same color family & polarity."""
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
        target_pol = _effective_deck_polarity(anchor_entry) if anchor_entry else "dark"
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
        _, win_d, win_s = scored[0]
        vault = MSCoolVault(cache_dir=ms_root)
        pno_w = int(win_s["p"])
        cap_hit = cap_lookup.get((win_d["rel"], pno_w))
        if cap_hit and cap_hit.get("vault_path"):
            local_src = vault.fetch_file(cap_hit["vault_path"], timeout=120)
            src_slide_idx = 1
        else:
            vp = (deck_slim_lookup.get(win_d["rel"]) or {}).get("vault_path")
            if not vp:
                raise FileNotFoundError(f"Vault path missing for {win_d['rel']}")
            local_src = vault.fetch_file(vp, timeout=240)
            src_slide_idx = pno_w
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
    _, win_d, win_s = scored_s[0]
    cand_p = Path(win_d["path"]) if win_d.get("path") else (hf_root / Path(win_d["rel"]))
    if not (cand_p.is_file() and cand_p.stat().st_size > 0):
        cand_p = HFScientificVault(cache_dir=hf_root).fetch_file(win_d["rel"], timeout=120)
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

    rep = _find_verified_replacement_slide(
        mode=mode,
        target_scene=eff_scene,
        resolved_style=resolved_style,
        anchor_deck_meta=anchor_meta,
        excluded_pairs=excluded,
        donor_query=donor_query,
        cache_dir=cache_dir,
    )

    with tempfile.TemporaryDirectory(prefix="openppt_swap_") as td:
        snap_pptx = Path(td) / "prev_assembled.pptx"
        shutil.copy2(pptx_p, snap_pptx)
        seq: list[dict[str, Any]] = []
        for idx in range(1, total_slides + 1):
            if idx == slide_num:
                seq.append({
                    "src": rep["src"],
                    "slide": int(rep["slide"]),
                    "orig_p": int(rep["orig_p"]),
                    "source_role": rep["source_role"],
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
        h_spec = auto_build_harmonize_spec(pptx_p, seq, chapters=None, mode=mode)
        harmonize_assembled_shell(pptx_p, pptx_p, h_spec)
        if mode == "scientific" or (rep["color_family"] and rep["color_family"] != (anchor_meta.get("color_family") or resolved_style)):
            align_donor_slides_to_anchor_hue(pptx_p, pptx_p, seq)

    # Refresh contract & spec_template while preserving deck-level metadata
    new_contract = extract_slot_contract(pptx_p)
    new_contract["topic"] = topic
    new_contract["mode"] = mode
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

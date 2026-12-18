"""CLI entry point for OpenPPT."""
from __future__ import annotations

import argparse
import inspect
import json
from pathlib import Path
import sys
from typing import Any

from .assembler import (
    ALL_RECOLOR_PRESETS,
    align_donor_slides_to_anchor_hue,
    auto_build_harmonize_spec,
    compose_pure_ooxml,
    harmonize_assembled_shell,
    infer_source_band,
    recolor_pptx_full_stack,
)
from .critic.auditor import audit_and_repair_package, inspect_package_visual_risks
from .critic.quality_scorer import score_presentation
from .critic.renderer import render_pptx_to_pngs
from .critic.visual_qa import analyze_rendered_slides
from .distiller import run_distillation
from .engines.composer import build_deck
from .ir import CHART_TYPES_ALL, OpenPPTBrief
from .mcp_server import serve_stdio
from .ooxml.package import Package
from .palettes import (
    PALETTES,
    apply_eva_system_to_theme_xml,
    extract_pptx_dominant_brand_hex,
    generate_eva_pptx_system,
    get_palette,
)
from .privacy import audit_pptx_privacy, sanitize_pptx_file, sanitize_vault_directory
from .rewriter import audit_faithful_pptx, build_spec_template, extract_slot_contract, rewrite_deck_in_place
from .rewriter.semantic_autobinder import resolve_recolor_from_band
from .rewriter.slot_contract import compute_unique_deck_count, materialize_picture_placeholders_in_pptx
from .scene_bank import (
    inspect_custom_template,
    materialize_flagship_plan,
    materialize_scientific_plan,
    plan_and_materialize_custom_template,
    plan_flagship_deck,
    plan_scientific_deck,
    recommend_flagship_catalog,
    recommend_scientific_catalog,
    swap_single_slide_in_assembled,
    verify_contract_scene_structures,
)
from .scene_bank.scientific_bank import infer_scientific_palette
from .visuals import compile_visual_constraints, extract_paper_figures, fetch_external_images, fetch_school_emblem, verify_visual_assets
from .vault.fonts import (
    ensure_profile_fonts_ready,
    ensure_windows_user_fonts_registered,
    sync_public_vault_fonts,
    verify_font_pack,
)


def _cmd_schema(_: argparse.Namespace) -> int:
    out = {
        "modes": ["scientific", "flagship_3d"],
        "scientific_palettes": [k for k, v in PALETTES.items() if v.mode == "scientific"],
        "flagship_3d_palettes": [k for k, v in PALETTES.items() if v.mode == "flagship_3d"],
        "archetypes": [
            "cover", "toc", "section", "bento_cards", "process_flow",
            "roadmap_diagram", "evidence_split", "versus_comparison",
            "data_chart", "comparison_table", "timeline", "closing",
        ],
        "chart_types": list(CHART_TYPES_ALL),
        "schema": OpenPPTBrief.model_json_schema(),
    }
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


def _cmd_build(args: argparse.Namespace) -> int:
    brief_path = Path(args.brief)
    raw = json.loads(brief_path.read_text(encoding="utf-8"))
    for slide in raw.get("slides") or raw.get("pages") or []:
        for owner in [slide, *(slide.get("units") or slide.get("cards") or slide.get("items") or slide.get("steps") or [])]:
            if isinstance(owner, dict) and owner.get("screenshot"):
                owner["screenshot"] = str((brief_path.parent / owner["screenshot"]).resolve())
    out_pptx = Path(args.output)
    _, report = build_deck(raw, out_path=out_pptx, use_templates=not args.no_templates)

    if args.render_dir:
        render_res = render_pptx_to_pngs(out_pptx, Path(args.render_dir))
        report["render"] = render_res
    if args.report:
        rp = Path(args.report)
        rp.parent.mkdir(parents=True, exist_ok=True)
        rp.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(json.dumps({
        "output": str(out_pptx.resolve()),
        "engine": report.get("engine", "vector_v2"),
        "unplaced": report["audit"].get("unplaced", []),
        "slide_count": report["slide_count"],
        "palette": report["palette"],
        "hard_issues": report["audit"]["hard_issues"],
        "avg_vector_shapes_per_slide": report["audit"].get("craft_metrics", {}).get("avg_vector_shapes_per_slide"),
        "render_status": report.get("render", {}).get("status"),
    }, ensure_ascii=False, indent=2))
    return 0 if report["audit"]["hard_issues"] == 0 else 2


def _cmd_assemble(args: argparse.Namespace) -> int:
    scenes = [s.strip() for s in args.scenes.split(",") if s.strip()] if args.scenes else None
    chapters = [c.strip() for c in args.chapters.split(",") if c.strip()] if args.chapters else None
    cache_dir = Path(args.cache_dir) if args.cache_dir else None

    if not getattr(args, "skip_fonts", False):
        try:
            ensure_profile_fonts_ready(cache_dir=cache_dir)
        except Exception:
            pass

    custom_tpl = getattr(args, "template", None)
    max_donors = getattr(args, "max_donors", 0)
    max_donors_int = 0 if max_donors is None else max(0, int(max_donors))
    explicit_slides = (
        [int(x.strip()) for x in args.slides.split(",") if x.strip().isdigit()]
        if getattr(args, "slides", None)
        else None
    )
    if custom_tpl:
        plan, recipe = plan_and_materialize_custom_template(
            custom_tpl,
            args.topic,
            slides=explicit_slides,
            scenes=scenes,
        )
        eff_mode = str(plan.get("mode") or args.mode)
    elif args.mode == "flagship_3d":
        flag_kwargs: dict[str, Any] = {
            "style": args.style,
            "scenes": scenes,
            "anchor_query": args.anchor_query,
            "variant": getattr(args, "variant", None),
            "cache_dir": cache_dir,
        }
        if "max_donors" in inspect.signature(plan_flagship_deck).parameters:
            flag_kwargs["max_donors"] = max_donors_int
        plan = plan_flagship_deck(args.topic, **flag_kwargs)
        recipe = materialize_flagship_plan(plan, cache_dir=cache_dir)
        eff_mode = "flagship_3d"
    else:
        sci_kwargs: dict[str, Any] = {
            "palette": args.style,
            "scenes": scenes,
            "anchor_query": args.anchor_query,
            "variant": getattr(args, "variant", None),
            "cache_dir": cache_dir,
        }
        if "max_donors" in inspect.signature(plan_scientific_deck).parameters:
            sci_kwargs["max_donors"] = max_donors_int
        plan = plan_scientific_deck(args.topic, **sci_kwargs)
        recipe = materialize_scientific_plan(plan, cache_dir=cache_dir)
        eff_mode = "scientific"

    is_custom_tpl = bool(plan.get("custom_user_template", False))
    out_p = Path(args.output)
    recipe["out_pptx"] = str(out_p)
    comp_stats = compose_pure_ooxml(recipe, out_p)

    if is_custom_tpl:
        harm_stats = {"skipped": "custom_user_template"}
        hue_stats = {"anchor_hue": None, "aligned_slides": [], "recolored_slides": []}
    else:
        h_spec = auto_build_harmonize_spec(out_p, recipe["sequence"], chapters=chapters, mode=eff_mode)
        harm_stats = harmonize_assembled_shell(out_p, out_p, h_spec)

        resolved_style = plan.get("resolved_style") or args.style
        anchor_fam = recipe.get("anchor_color_family") or plan.get("anchor_deck", {}).get("color_family") or ""
        has_cross_family_donor = any(
            s.get("source_role") == "donor"
            and s.get("color_family")
            and anchor_fam
            and s.get("color_family") != anchor_fam
            for s in (plan.get("slides") or [])
        )
        if eff_mode == "scientific" or has_cross_family_donor:
            hue_stats = align_donor_slides_to_anchor_hue(out_p, out_p, recipe["sequence"])
        else:
            hue_stats = {"anchor_hue": None, "aligned_slides": [], "recolored_slides": []}

    resolved_style = plan.get("resolved_style") or args.style
    anchor_fam = recipe.get("anchor_color_family") or plan.get("anchor_deck", {}).get("color_family") or ""
    recol_stats = None
    # Preserve native designer template colors: never full-stack recolor in auto mode or on user custom templates
    need_explicit_recolor = (
        not is_custom_tpl
        and args.style != "auto"
        and resolved_style in ALL_RECOLOR_PRESETS
        and bool(anchor_fam)
        and anchor_fam != resolved_style
    )
    from_band = (
        resolve_recolor_from_band(resolved_style, anchor_fam, (hue_stats or {}).get("anchor_hue"))
        if need_explicit_recolor
        else None
    )
    if need_explicit_recolor and from_band is not None:
        tmp_recol = out_p.with_name(f"{out_p.stem}.recol_tmp{out_p.suffix}")
        try:
            recol_stats = recolor_pptx_full_stack(
                out_p,
                tmp_recol,
                to_style=resolved_style,
                from_band=from_band,
            )
            tmp_recol.replace(out_p)
        finally:
            if tmp_recol.exists():
                tmp_recol.unlink()

    if not is_custom_tpl:
        materialize_picture_placeholders_in_pptx(out_p)
    contract = extract_slot_contract(out_p)
    contract["topic"] = args.topic
    contract["mode"] = eff_mode
    contract["custom_user_template"] = is_custom_tpl
    contract["resolved_style"] = resolved_style
    contract["font_profile"] = plan.get("font_profile")
    contract["anchor_deck"] = plan.get("anchor_deck")
    contract["slide_scenes"] = [
        {
            "slide": int(s["out_slide"]),
            "target_scene": s["target_scene"],
            "deck_name": s.get("deck_name") or s.get("deck_title", ""),
            "orig_p": int(s["orig_p"]),
        }
        for s in plan["slides"]
    ]
    contract["unique_deck_count"] = compute_unique_deck_count(
        contract["slide_scenes"],
        custom_user_template=is_custom_tpl,
    )
    eff_anchor_hue = None if recol_stats is not None else (hue_stats or {}).get("anchor_hue")
    contract["visual_prompts"] = compile_visual_constraints(
        contract,
        topic=args.topic,
        mode=eff_mode,
        style=resolved_style,
        anchor_hue=eff_anchor_hue,
    )
    c_path = Path(args.contract)
    c_path.parent.mkdir(parents=True, exist_ok=True)
    st_path = Path(args.spec_template) if getattr(args, "spec_template", None) else (c_path.parent / "spec_template.json")
    spec_tpl = build_spec_template(contract, contract_path=c_path)
    c_path.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")
    st_path.parent.mkdir(parents=True, exist_ok=True)
    st_path.write_text(json.dumps(spec_tpl, ensure_ascii=False, indent=2), encoding="utf-8")

    # Post-splice actual OOXML scene-structure verification & automatic hot-swap repair
    auto_repaired_slides: list[dict[str, Any]] = []
    auto_repair_failures: list[dict[str, Any]] = []
    if not is_custom_tpl:
        struct_issues = verify_contract_scene_structures(contract)
        for iss in struct_issues:
            bad_sl = int(iss["slide"])
            try:
                sw_res = swap_single_slide_in_assembled(
                    out_p,
                    c_path,
                    slide_num=bad_sl,
                    target_scene=str(iss["target_scene"]),
                    spec_template_path=st_path,
                    cache_dir=cache_dir,
                )
                auto_repaired_slides.append({
                    "slide": bad_sl,
                    "reason": iss["reason"],
                    "previous": sw_res["previous_source"],
                    "replaced_with": sw_res["new_source"],
                })
            except Exception as exc:
                auto_repair_failures.append({
                    "slide": bad_sl,
                    "target_scene": str(iss["target_scene"]),
                    "reason": iss["reason"],
                    "error": str(exc),
                })
        if auto_repaired_slides:
            contract = json.loads(c_path.read_text(encoding="utf-8"))

    if args.plan_out:
        pp = Path(args.plan_out)
        pp.parent.mkdir(parents=True, exist_ok=True)
        pp.write_text(json.dumps({"plan": plan, "recipe": recipe}, ensure_ascii=False, indent=2), encoding="utf-8")

    anchor_deck_name = str((plan.get("anchor_deck") or {}).get("name") or "")
    plan_by_slide = {int(s["out_slide"]): s for s in (plan.get("slides") or []) if isinstance(s, dict) and "out_slide" in s}
    scene_by_slide = {int(s["slide"]): s for s in (contract.get("slide_scenes") or []) if isinstance(s, dict) and "slide" in s}
    anchor_slides_cnt = 0
    donor_slides: list[dict[str, Any]] = []
    per_slide_structure: list[dict[str, Any]] = []
    for sl in contract.get("slides") or []:
        s_no = int(sl["slide"])
        sc_meta = scene_by_slide.get(s_no) or {}
        pl_meta = plan_by_slide.get(s_no) or {}
        sl_deck_name = str(sc_meta.get("deck_name") or pl_meta.get("deck_name") or pl_meta.get("deck_title") or anchor_deck_name)
        sl_scene = str(sc_meta.get("target_scene") or pl_meta.get("target_scene") or "")
        if is_custom_tpl or (sl_deck_name and anchor_deck_name and sl_deck_name == anchor_deck_name):
            src_role = "anchor"
        elif sl_deck_name and anchor_deck_name and sl_deck_name != anchor_deck_name:
            src_role = "donor"
        else:
            src_role = "donor" if str(pl_meta.get("source_role") or "") == "donor" else "anchor"
        sl_photos = sum(1 for pic in (sl.get("replaceable_pics") or []) if pic.get("role") == "content_photo")
        per_slide_structure.append({
            "slide": s_no,
            "scene": sl_scene,
            "source_role": src_role,
            "slots": len(sl.get("slots") or []),
            "charts": len(sl.get("charts") or []),
            "tables": len(sl.get("tables") or []),
            "content_photos": sl_photos,
        })
        if src_role == "donor":
            donor_slides.append({
                "slide": s_no,
                "deck_name": sl_deck_name,
                "target_scene": sl_scene,
            })
        else:
            anchor_slides_cnt += 1

    card_comp_slides = [
        int(it["slide"])
        for it in per_slide_structure
        if it.get("scene") == "comparison_table" and int(it.get("tables") or 0) == 0
    ]
    for it in per_slide_structure:
        if int(it["slide"]) in card_comp_slides:
            it["note"] = "卡片对比版式（无原生<a:tbl>）"
    card_comp_hint = (
        f" 注意：第 {', '.join(f'S{s:02d}' for s in card_comp_slides)} 页 comparison_table 为双栏/并列卡片对比版式（无原生 <a:tbl>），请直接按卡片槽位填写对比内容。"
        if card_comp_slides
        else ""
    )
    scaffold_review = {
        "anchor_slides": anchor_slides_cnt,
        "donor_slides": donor_slides,
        "card_comparison_slides": card_comp_slides,
        "per_slide_structure": per_slide_structure,
        "review_hint": (
            "填写 rewrite_spec.json 前请先核对 per_slide_structure 的卡片/槽位数、图表/表格与配图位是否匹配每页内容节点数，"
            "必要时先运行 openppt render 检查 assembled.pptx 整套风格一致性（默认 --max-donors 0 锁定单一母版，若单页版式不适配可 swap-slide）。"
            + card_comp_hint
        ),
    }

    charts_total = sum(len(sl.get("charts", [])) for sl in contract["slides"])
    tables_total = sum(len(sl.get("tables", [])) for sl in contract["slides"])
    photos_total = sum(
        1
        for sl in contract["slides"]
        for pic in sl.get("replaceable_pics", [])
        if pic.get("role") == "content_photo"
    )
    print(json.dumps({
        "out_pptx": str(out_p.resolve()),
        "contract": str(c_path.resolve()),
        "spec_template": str(st_path.resolve()),
        "anchor_deck": anchor_deck_name,
        "resolved_style": resolved_style,
        "slide_count": contract["slide_count"],
        "unique_deck_count": int(contract.get("unique_deck_count") or 1),
        "sync_group_count": len(contract["sync_groups"]),
        "charts_total": charts_total,
        "tables_total": tables_total,
        "content_photos_total": photos_total,
        "visual_prompts_count": len(contract["visual_prompts"]),
        "custom_user_template": is_custom_tpl,
        "auto_repaired_slides": auto_repaired_slides,
        "auto_repair_failures": auto_repair_failures,
        "scaffold_review": scaffold_review,
        "compose": comp_stats,
        "harmonize": harm_stats,
        "hue_align": hue_stats,
        "recolor": recol_stats,
    }, ensure_ascii=False, indent=2))
    return 0


def compute_delivery_status(
    res: dict[str, Any],
    *,
    render_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Classify rewrite output into `structure_failed`, `visual_review_required`, `visual_unverified`, or `deliverable`."""
    audit_obj = res.get("audit") or {}
    hard_issues = int(audit_obj.get("hard_issues", 0) or 0)
    audit_warn_slides: set[int] = set()
    hard_slides: set[int] = set()
    blocking_reasons: list[str] = []

    if hard_issues > 0:
        blocking_reasons.append(f"hard_issues:{hard_issues}")
        for h_key in ("leaks", "scene_mismatches", "hollow_slides", "contrast_issues", "overflow_issues", "chart_issues", "cluster_char_issues"):
            for item in audit_obj.get(h_key) or []:
                if isinstance(item, dict) and item.get("slide") is not None:
                    hard_slides.add(int(item["slide"]))
        for dup in audit_obj.get("duplicate_charts") or []:
            if isinstance(dup, dict):
                for s_d in dup.get("slides") or []:
                    hard_slides.add(int(s_d))

    for w_list_key in ("layout_warnings", "visual_risks"):
        for w in audit_obj.get(w_list_key) or []:
            if not isinstance(w, dict):
                continue
            w_type = str(w.get("type") or "layout_warning")
            if w.get("slide") is not None:
                sl_i = int(w["slide"])
                audit_warn_slides.add(sl_i)
                tok = f"{w_type}@S{sl_i:02d}"
                if tok not in blocking_reasons:
                    blocking_reasons.append(tok)
            for sl_j in w.get("slides") or []:
                sl_j_int = int(sl_j)
                audit_warn_slides.add(sl_j_int)
                tok = f"{w_type}@S{sl_j_int:02d}"
                if tok not in blocking_reasons:
                    blocking_reasons.append(tok)

    rendered_vqa = res.get("rendered_visual_qa") or {}
    rendered_slides = int(rendered_vqa.get("rendered_slides", 0) or 0)
    rendered_flagged: set[int] = {int(s) for s in (rendered_vqa.get("flagged_slides") or [])}
    for vw in rendered_vqa.get("visual_qa_warnings") or []:
        if isinstance(vw, dict) and vw.get("slide") is not None:
            sl_v = int(vw["slide"])
            rendered_flagged.add(sl_v)
            v_tok = f"{vw.get('type') or 'visual_qa_warning'}@S{sl_v:02d}"
            if v_tok not in blocking_reasons:
                blocking_reasons.append(v_tok)

    union_flagged_slides = audit_warn_slides | rendered_flagged
    visual_verified = bool(render_dir and rendered_slides > 0)
    if not visual_verified and "visual_unverified" not in blocking_reasons:
        blocking_reasons.append("visual_unverified")

    if hard_issues > 0:
        state = "structure_failed"
    elif union_flagged_slides:
        state = "visual_review_required"
    elif not render_dir or rendered_slides == 0:
        state = "visual_unverified"
    else:
        state = "deliverable"

    return {
        "state": state,
        "deliverable": state == "deliverable",
        "visual_verified": visual_verified,
        "flagged_slides": sorted(union_flagged_slides | hard_slides) if hard_issues > 0 else sorted(union_flagged_slides),
        "blocking_reasons": [] if state == "deliverable" else blocking_reasons,
    }


def _cmd_rewrite(args: argparse.Namespace) -> int:
    spec_input: str | Path | dict[str, Any] = args.spec
    contract_arg = getattr(args, "contract", None)
    skip_vv = getattr(args, "skip_visual_verify", False)
    emblem_arg = getattr(args, "emblem", None)
    loaded_contract: dict[str, Any] | None = None
    if contract_arg and Path(contract_arg).is_file():
        try:
            loaded_contract = json.loads(Path(contract_arg).read_text(encoding="utf-8"))
        except Exception:
            loaded_contract = None
    if contract_arg or skip_vv or emblem_arg:
        spec_obj = json.loads(Path(args.spec).read_text(encoding="utf-8"))
        if contract_arg:
            spec_obj["contract"] = contract_arg
        elif isinstance(spec_obj.get("contract"), dict) and loaded_contract is None:
            loaded_contract = spec_obj["contract"]
        if skip_vv:
            spec_obj["allow_visual_warnings"] = True
        if emblem_arg:
            spec_obj["emblem"] = emblem_arg
        spec_input = spec_obj
    elif Path(args.spec).is_file():
        try:
            raw_spec_peek = json.loads(Path(args.spec).read_text(encoding="utf-8"))
            c_ref = raw_spec_peek.get("contract")
            if isinstance(c_ref, dict):
                loaded_contract = c_ref
            elif isinstance(c_ref, str) and Path(c_ref).is_file():
                loaded_contract = json.loads(Path(c_ref).read_text(encoding="utf-8"))
        except Exception:
            loaded_contract = None

    res = rewrite_deck_in_place(args.pptx, spec_input, args.output)
    out_pptx_p = Path(args.output)
    if out_pptx_p.is_file() and isinstance(res.get("audit"), dict):
        extra_risks = inspect_package_visual_risks(out_pptx_p, contract=loaded_contract)
        existing_lw = list(res["audit"].get("layout_warnings") or [])
        seen_sigs = {
            (w.get("slide"), w.get("type"), w.get("detail"))
            for w in existing_lw
            if isinstance(w, dict)
        }
        for rk in extra_risks:
            sig = (rk.get("slide"), rk.get("type"), rk.get("detail"))
            if sig not in seen_sigs:
                existing_lw.append(rk)
                seen_sigs.add(sig)
        res["audit"]["layout_warnings"] = existing_lw
        res["audit"]["visual_risks"] = extra_risks

    render_dir = getattr(args, "render_dir", None)
    if render_dir:
        r_res = render_pptx_to_pngs(out_pptx_p, Path(render_dir))
        slide_scenes_meta = loaded_contract.get("slide_scenes") if isinstance(loaded_contract, dict) else None
        res["render"] = r_res
        res["rendered_visual_qa"] = analyze_rendered_slides(render_dir, slide_scenes=slide_scenes_meta)

    res["delivery_status"] = compute_delivery_status(res, render_dir=render_dir)
    min_gate = getattr(args, "min_score", None)
    eff_gate = float(min_gate) if min_gate is not None else 8.0
    res["quality_score"] = score_presentation(
        out_pptx_p if out_pptx_p.is_file() else None,
        rewrite_result=res,
        contract=loaded_contract,
        render_dir=render_dir,
        min_pass_score=eff_gate,
    )

    if args.report:
        rp = Path(args.report)
        rp.parent.mkdir(parents=True, exist_ok=True)
        rp.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if res["audit"]["hard_issues"] > 0:
        return 2
    if getattr(args, "strict_delivery", False) and res["delivery_status"]["state"] != "deliverable":
        return 3
    if min_gate is not None and not res["quality_score"]["pass_gate"]:
        return 4
    return 0


def _cmd_visual_verify(args: argparse.Namespace) -> int:
    res = verify_visual_assets(
        args.spec,
        contract=args.contract,
        mode=args.mode,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if int(res.get("visual_issues", 0)) == 0 else 2


def _cmd_recolor(args: argparse.Namespace) -> int:
    band = "blue" if args.from_band == "auto" else args.from_band
    res = recolor_pptx_full_stack(args.pptx, args.output, to_style=args.to_style, from_band=band)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def _cmd_audit(args: argparse.Namespace) -> int:
    p = Path(args.pptx)
    pkg = Package(p.read_bytes())
    pal_name = ("neon_blue" if args.mode == "flagship_3d" else "nsfc_navy") if args.palette == "auto" else args.palette
    pal = get_palette(pal_name, mode=args.mode)
    _, report = audit_and_repair_package(pkg, pal, auto_repair=False)
    report["quality_score"] = score_presentation(p, audit_report=report, mode=args.mode)
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["hard_issues"] == 0 else 2


def _cmd_score(args: argparse.Namespace) -> int:
    p = Path(args.pptx)
    loaded_contract = None
    if args.contract and Path(args.contract).is_file():
        loaded_contract = json.loads(Path(args.contract).read_text(encoding="utf-8"))
    res = score_presentation(
        p,
        contract=loaded_contract,
        render_dir=args.render_dir,
        mode=args.mode,
        min_pass_score=float(args.min_score),
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["pass_gate"] else 4


def _cmd_render(args: argparse.Namespace) -> int:
    res = render_pptx_to_pngs(Path(args.pptx), Path(args.output_dir))
    res["visual_qa"] = analyze_rendered_slides(args.output_dir)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def _cmd_distill(args: argparse.Namespace) -> int:
    res = run_distillation(
        hf_limit=args.hf_limit,
        ms_capsule_limit=args.ms_limit,
        ms_deck_limit=args.ms_deck_limit,
        local_dir=Path(args.local_dir) if args.local_dir else None,
        download_fonts=not args.no_fonts,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def _cmd_fonts(args: argparse.Namespace) -> int:
    cache_dir = Path(args.cache_dir) if args.cache_dir else None
    synced_files: list[str] = []
    if getattr(args, "sync", False):
        synced = sync_public_vault_fonts(cache_dir=cache_dir, all_fonts=True)
        synced_files = [p.name for p in synced]
    res = ensure_windows_user_fonts_registered(cache_dir=cache_dir)
    if synced_files:
        res["synced_count"] = len(synced_files)
        res["synced_files"] = synced_files
    rc = 0
    if getattr(args, "verify", False) or getattr(args, "sync", False):
        ver = verify_font_pack(cache_dir=cache_dir, check_all=True)
        res["verification"] = ver
        rc = 0 if ver["complete"] else 2
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return rc


def _cmd_sanitize(args: argparse.Namespace) -> int:
    target = Path(args.target)
    if args.vault:
        res = sanitize_vault_directory(target, out_folder=args.output)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res.get("files_failed", 0) == 0 else 2

    if target.is_dir():
        files = sorted(target.rglob("*.pptx"))
        out_root = Path(args.output) if args.output else None
        results: list[dict[str, Any]] = []
        total_issues = 0
        for fp in files:
            dest = (out_root / fp.relative_to(target)) if out_root is not None else fp
            st = sanitize_pptx_file(fp, dest, scrub_slide_pii=args.scrub_slide_pii)
            au = audit_pptx_privacy(dest)
            total_issues += int(au.get("privacy_issues", 0))
            results.append({"file": str(dest), "privacy_issues": au["privacy_issues"], "stats": st})
        print(json.dumps({"files": len(results), "total_privacy_issues": total_issues, "results": results}, ensure_ascii=False, indent=2))
        return 0 if total_issues == 0 else 2

    dest = Path(args.output) if args.output else target
    st = sanitize_pptx_file(target, dest, scrub_slide_pii=args.scrub_slide_pii)
    au = audit_pptx_privacy(dest)
    print(json.dumps({"file": str(dest), "stats": st, "audit": au}, ensure_ascii=False, indent=2))
    return 0 if int(au.get("privacy_issues", 0)) == 0 else 2


def _cmd_paper_figs(args: argparse.Namespace) -> int:
    res = extract_paper_figures(args.source, args.output_dir, max_figs=args.max_figs)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def _cmd_fetch_images(args: argparse.Namespace) -> int:
    res = fetch_external_images(
        args.query,
        args.output_dir,
        limit=args.limit,
        dark_stage=args.dark_stage,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def _cmd_fetch_emblem(args: argparse.Namespace) -> int:
    res = fetch_school_emblem(args.school, args.output)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def _cmd_swap_slide(args: argparse.Namespace) -> int:
    cache_dir = Path(args.cache_dir) if args.cache_dir else None
    res = swap_single_slide_in_assembled(
        args.pptx,
        args.contract,
        slide_num=int(args.slide),
        target_scene=args.scene,
        donor_query=args.donor_query,
        spec_template_path=args.spec_template,
        cache_dir=cache_dir,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def _cmd_inspect_template(args: argparse.Namespace) -> int:
    res = inspect_custom_template(
        args.template,
        out_dir=args.output_dir,
        render_preview=bool(args.render),
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def _cmd_palette(args: argparse.Namespace) -> int:
    import zipfile
    from lxml import etree as ET

    if args.from_pptx:
        seed_hex = extract_pptx_dominant_brand_hex(
            args.from_pptx,
            fallback="2563EB" if args.mode == "flagship_3d" else "0F3D7A",
        )
    else:
        seed_hex = str(args.brand or ("2563EB" if args.mode == "flagship_3d" else "0F3D7A")).strip()
    eva_sys = generate_eva_pptx_system(
        seed_hex,
        mode=args.mode,
        polarity=args.polarity,
        accent_hex=args.accent,
    )
    payload = eva_sys.to_dict()
    if args.from_pptx:
        payload["extracted_from_pptx"] = str(Path(args.from_pptx))
    if args.apply_theme:
        in_p = Path(args.apply_theme)
        out_p = Path(args.output) if args.output else in_p
        with zipfile.ZipFile(in_p, "r") as zin:
            zmap = {n: zin.read(n) for n in zin.namelist() if not n.endswith("/")}
        synced_slots = 0
        synced_themes = 0
        for t_part in sorted(k for k in zmap if k.startswith("ppt/theme/theme") and k.endswith(".xml")):
            t_root = ET.fromstring(zmap[t_part])
            cnt = apply_eva_system_to_theme_xml(t_root, eva_sys)
            if cnt > 0:
                synced_slots += cnt
                synced_themes += 1
                zmap[t_part] = ET.tostring(t_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        out_p.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(out_p, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for k, v in zmap.items():
                zout.writestr(k, v)
        payload["applied_theme"] = {
            "input_pptx": str(in_p),
            "output_pptx": str(out_p),
            "themes_updated": synced_themes,
            "clr_scheme_slots_updated": synced_slots,
        }
    elif args.output:
        out_json = Path(args.output)
        out_json.parent.mkdir(parents=True, exist_ok=True)
        out_json.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    return 0


def _cmd_catalog(args: argparse.Namespace) -> int:
    cache_dir = Path(args.cache_dir) if args.cache_dir else None
    if args.mode == "flagship_3d":
        res = recommend_flagship_catalog(
            args.topic,
            style=args.style,
            top_k=args.top_k,
            cache_dir=cache_dir,
        )
    else:
        res = recommend_scientific_catalog(
            args.topic,
            palette=args.style,
            top_k=args.top_k,
            cache_dir=cache_dir,
        )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="openppt", description="OpenPPT dual-flagship native PPTX engine")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_schema = sub.add_parser("schema", help="Print compact OpenPPT-IR JSON schema & palettes")
    p_schema.set_defaults(func=_cmd_schema)

    p_build = sub.add_parser("build", help="Compile brief.json into native editable .pptx")
    p_build.add_argument("brief", help="Path to OpenPPTBrief JSON file")
    p_build.add_argument("-o", "--output", required=True, help="Output .pptx file path")
    p_build.add_argument("--no-templates", action="store_true", help="Disable cached vault templates and use vector fallback")
    p_build.add_argument("--render-dir", default=None, help="Optional PNG output directory")
    p_build.add_argument("--report", default=None, help="Optional build report JSON path")
    p_build.set_defaults(func=_cmd_build)

    p_assemble = sub.add_parser("assemble", help="Assemble cross-deck template scaffold + extract slot_contract.json")
    p_assemble.add_argument("--topic", required=True, help="Presentation topic for semantic deck/scene selection")
    p_assemble.add_argument("--mode", default="flagship_3d", choices=["flagship_3d", "scientific"])
    p_assemble.add_argument("--style", "--palette", dest="style", default="auto", help="Preset style or palette (default auto)")
    p_assemble.add_argument("--template", default=None, help="Optional user-uploaded custom .pptx template path (non-destructive)")
    p_assemble.add_argument("--slides", default=None, help="Optional 1-based slide list (e.g. 1,2,4,4,7,11) when using --template")
    p_assemble.add_argument("--scenes", default=None, help="Comma-separated scene list")
    p_assemble.add_argument("--chapters", default=None, help="Comma-separated top nav chapter labels")
    p_assemble.add_argument("--anchor-query", default=None, help="Optional substring to prefer an anchor deck")
    p_assemble.add_argument("--variant", type=int, default=None, help="Optional diversity variant index (0..9) across top-tier candidate decks")
    p_assemble.add_argument(
        "--max-donors",
        type=int,
        default=0,
        help="Max external donor decks to borrow (default 0 locks strictly to 1 single anchor master template)",
    )
    p_assemble.add_argument("--cache-dir", default=None, help="Optional template vault cache directory")
    p_assemble.add_argument("-o", "--output", required=True, help="Output assembled .pptx path")
    p_assemble.add_argument("--contract", required=True, help="Output slot_contract.json path")
    p_assemble.add_argument("--spec-template", default=None, help="Optional 1-pass spec_template.json output path (default: <contract_dir>/spec_template.json)")
    p_assemble.add_argument("--plan-out", default=None, help="Optional path to save selected plan & recipe JSON")
    p_assemble.add_argument("--skip-fonts", action="store_true", help="Skip automatic missing-font pack check")
    p_assemble.set_defaults(func=_cmd_assemble)

    p_rewrite = sub.add_parser("rewrite", help="Faithfully rewrite an assembled deck via rewrite_spec.json and audit")
    p_rewrite.add_argument("pptx", help="Input assembled .pptx file")
    p_rewrite.add_argument("--spec", required=True, help="Path to rewrite_spec.json")
    p_rewrite.add_argument("-o", "--output", required=True, help="Output rewritten .pptx path")
    p_rewrite.add_argument("--contract", default=None, help="Optional contract.json path for slot, sync_group, and visual verification")
    p_rewrite.add_argument("--emblem", default=None, help="Optional transparent RGBA university/institute emblem PNG to place on academic slides")
    p_rewrite.add_argument("--render-dir", default=None, help="Optional directory to render 1080p PNGs + overview_grid.png and run visual QA")
    p_rewrite.add_argument("--report", default=None, help="Optional rewrite audit report JSON")
    p_rewrite.add_argument("--skip-visual-verify", action="store_true", help="Keep visual audit in report without failing hard_issues")
    p_rewrite.add_argument(
        "--strict-delivery",
        action="store_true",
        help="Return exit code 3 when delivery_status.state != 'deliverable'",
    )
    p_rewrite.add_argument(
        "--min-score",
        type=float,
        default=None,
        help="Optional minimum 10-point rubric score gate (e.g. 8.0); returns exit code 4 if quality_score.score < min_score",
    )
    p_rewrite.set_defaults(func=_cmd_rewrite)

    p_vv = sub.add_parser("visual-verify", help="Audit replacement AI images for resolution, duplicate dHash reuse, and background polarity")
    p_vv.add_argument("spec", help="Path to rewrite_spec.json")
    p_vv.add_argument("--contract", default=None, help="Optional contract.json for aspect-ratio checks")
    p_vv.add_argument("--mode", default="flagship_3d", choices=["flagship_3d", "scientific"])
    p_vv.set_defaults(func=_cmd_visual_verify)

    p_recolor = sub.add_parser("recolor", help="Run 4-layer palette recolor on an existing .pptx")
    p_recolor.add_argument("pptx", help="Input .pptx file")
    p_recolor.add_argument("--to-style", required=True, choices=sorted(ALL_RECOLOR_PRESETS.keys()))
    p_recolor.add_argument("--from-band", default="auto", help="Source hue band or auto")
    p_recolor.add_argument("-o", "--output", required=True, help="Output recolored .pptx path")
    p_recolor.set_defaults(func=_cmd_recolor)

    p_audit = sub.add_parser("audit", help="Audit an existing .pptx file")
    p_audit.add_argument("pptx", help="Path to .pptx file")
    p_audit.add_argument("--palette", default="nsfc_navy")
    p_audit.add_argument("--mode", default="scientific", choices=["scientific", "flagship_3d"])
    p_audit.set_defaults(func=_cmd_audit)

    p_score = sub.add_parser("score", help="Score a .pptx deliverable on the standardized 10.0-point 5-dimension rubric with 3 redline caps")
    p_score.add_argument("pptx", help="Path to .pptx file")
    p_score.add_argument("--contract", default=None, help="Optional contract.json path")
    p_score.add_argument("--render-dir", default=None, help="Optional directory containing rendered slide_*.png")
    p_score.add_argument("--mode", default="flagship_3d", choices=["flagship_3d", "scientific"])
    p_score.add_argument("--min-score", type=float, default=8.0, help="Pass threshold (default 8.0)")
    p_score.set_defaults(func=_cmd_score)

    p_render = sub.add_parser("render", help="Render .pptx slides to 1920x1080 PNGs")
    p_render.add_argument("pptx", help="Path to .pptx file")
    p_render.add_argument("-o", "--output-dir", required=True, help="Directory for slide_*.png")
    p_render.set_defaults(func=_cmd_render)

    p_distill = sub.add_parser("distill", help="Distill pure-vector Craft Motifs and layout priors")
    p_distill.add_argument("--hf-limit", type=int, default=16)
    p_distill.add_argument("--ms-limit", type=int, default=36)
    p_distill.add_argument("--ms-deck-limit", type=int, default=3)
    p_distill.add_argument("--local-dir", default=None)
    p_distill.add_argument("--no-fonts", action="store_true")
    p_distill.set_defaults(func=_cmd_distill)

    p_fonts = sub.add_parser("fonts", help="Register local user and cached vault fonts for PowerPoint GDI")
    p_fonts.add_argument("--cache-dir", default=None, help="Optional template vault cache directory")
    p_fonts.add_argument("--sync", action="store_true", help="Download free commercial fonts from public cloud vault before registering")
    p_fonts.add_argument("--all", action="store_true", help="Download and verify all 24 vault fonts (default on sync)")
    p_fonts.add_argument("--verify", action="store_true", help="Verify 24/24 font pack SHA-256, binary TrueType headers, and OS registration")
    p_fonts.set_defaults(func=_cmd_fonts)

    p_san = sub.add_parser("sanitize", help="Run 7-layer privacy sanitization on PPTX deliverables or raw template vaults")
    p_san.add_argument("target", help="Input .pptx file or directory")
    p_san.add_argument("-o", "--output", default=None, help="Optional output .pptx file or directory")
    p_san.add_argument("--vault", action="store_true", help="Batch-scrub raw template vault (strips PII across slide text too)")
    p_san.add_argument("--scrub-slide-pii", action="store_true", help="Also redact PII strings in slide body text")
    p_san.set_defaults(func=_cmd_sanitize)

    p_pfigs = sub.add_parser("paper-figs", help="Extract 300-DPI figures, captions, and digest from an arXiv ID, PDF URL, or local PDF")
    p_pfigs.add_argument("source", help="arXiv ID (e.g. 2305.18290), PDF URL, or local .pdf path")
    p_pfigs.add_argument("-o", "--output-dir", required=True, help="Directory to save extracted fig_*.png and paper_digest.json")
    p_pfigs.add_argument("--max-figs", type=int, default=10, help="Maximum figures to extract")
    p_pfigs.set_defaults(func=_cmd_paper_figs)

    p_fimg = sub.add_parser("fetch-images", help="Fetch open-access high-res external images from Wikimedia Commons")
    p_fimg.add_argument("--query", required=True, help="English or topic search keywords")
    p_fimg.add_argument("-o", "--output-dir", required=True, help="Directory to save fetched images and images_manifest.json")
    p_fimg.add_argument("--limit", type=int, default=4, help="Max images to download")
    p_fimg.add_argument("--dark-stage", action="store_true", help="Vignette-adapt white-bordered images for flagship_3d dark stage")
    p_fimg.set_defaults(func=_cmd_fetch_images)

    p_cat = sub.add_parser("catalog", help="Browse diverse non-repeating candidate anchor templates and all 18 scenes for creative AI selection")
    p_cat.add_argument("--topic", required=True, help="Presentation topic")
    p_cat.add_argument("--mode", default="flagship_3d", choices=["flagship_3d", "scientific"])
    p_cat.add_argument("--style", "--palette", dest="style", default="auto", help="Style/palette filter or auto")
    p_cat.add_argument("--top-k", type=int, default=10, help="Number of diverse candidate templates to return")
    p_cat.add_argument("--cache-dir", default=None, help="Optional template vault cache directory")
    p_cat.set_defaults(func=_cmd_catalog)

    p_emblem = sub.add_parser("fetch-emblem", help="Fetch an official transparent RGBA university/institute emblem PNG")
    p_emblem.add_argument("school", help="University or research institute name (e.g. 清华大学, 浙江大学, MIT)")
    p_emblem.add_argument("-o", "--output", required=True, help="Output PNG path (e.g. work/emblem.png)")
    p_emblem.set_defaults(func=_cmd_fetch_emblem)

    p_swap = sub.add_parser("swap-slide", help="Hot-swap a single mismatched/blank/crowded slide in assembled.pptx and refresh contract + spec_template")
    p_swap.add_argument("pptx", help="Path to assembled.pptx")
    p_swap.add_argument("--contract", required=True, help="Path to contract.json")
    p_swap.add_argument("--slide", type=int, required=True, help="1-based slide number to replace")
    p_swap.add_argument("--scene", default=None, help="Optional target scene override for the replacement slide")
    p_swap.add_argument("--donor-query", default=None, help="Optional donor template substring preference")
    p_swap.add_argument("--spec-template", default=None, help="Optional spec_template.json path to update in place")
    p_swap.add_argument("--cache-dir", default=None, help="Optional template vault cache directory")
    p_swap.set_defaults(func=_cmd_swap_slide)

    p_insp = sub.add_parser("inspect-template", help="Deconstruct a user-uploaded custom .pptx template into intro.md, template_profile.json, and optional previews")
    p_insp.add_argument("template", help="Path to user's .pptx template file")
    p_insp.add_argument("-o", "--output-dir", default=None, help="Optional directory to write template_profile.json and intro.md")
    p_insp.add_argument("--render", action="store_true", help="Also render slide_001..png and overview_grid.png previews")
    p_insp.set_defaults(func=_cmd_inspect_template)

    p_pal = sub.add_parser("palette", help="Generate Eva Design (colors.eva.design) 100..900 OKLCH PPTX color scales, 60-30-10 roles, and native theme clrScheme")
    p_pal.add_argument("--brand", default=None, help="Brand primary hex seed (e.g. '#3366FF')")
    p_pal.add_argument("--accent", default=None, help="Optional secondary/info accent hex")
    p_pal.add_argument("--from-pptx", default=None, help="Optional .pptx file from which to extract the dominant brand hex")
    p_pal.add_argument("--mode", default="flagship_3d", choices=["flagship_3d", "scientific"])
    p_pal.add_argument("--polarity", default="auto", choices=["auto", "dark", "light"])
    p_pal.add_argument("--apply-theme", default=None, help="Optional .pptx path whose ppt/theme/theme*.xml <a:clrScheme> should be updated")
    p_pal.add_argument("-o", "--output", default=None, help="Optional output .pptx (with --apply-theme) or .json path")
    p_pal.set_defaults(func=_cmd_palette)

    p_mcp = sub.add_parser("mcp", help="Run OpenPPT stdio MCP server")
    p_mcp.set_defaults(func=lambda _: serve_stdio())

    args = parser.parse_args(argv)
    return int(args.func(args))


if __name__ == "__main__":
    raise SystemExit(main())

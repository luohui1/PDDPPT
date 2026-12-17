"""CLI entry point for OpenPPT."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
from typing import Any
from zipfile import BadZipFile

from . import control
from .assembler import (
    ALL_RECOLOR_PRESETS,
    align_donor_slides_to_anchor_hue,
    auto_build_harmonize_spec,
    compose_pure_ooxml,
    harmonize_assembled_shell,
    infer_source_band,
    recolor_pptx_full_stack,
)
from .components.registry import get_component_schema, list_components, render_visual_component
from .critic.auditor import (
    _sample_image_pixel_hex,
    _shape_fill_hex,
    _slide_bg_hex,
    audit_and_repair_package,
    resolve_deck_audit_palette,
)
from .critic.renderer import render_pptx_to_pngs
from .distiller import run_distillation
from .engines.composer import build_deck
from .errors import OpenPPTError
from .ir import CHART_TYPES_ALL, OpenPPTBrief
from .mcp_server import catalog_search, serve_stdio, write_json
from .ooxml.motif_reflow import read_box_emu
from .ooxml.package import EMU, NS, Package, R
from .palettes import PALETTES, Palette, get_palette, hex_to_oklch, relative_luminance
from .privacy import audit_pptx_privacy, sanitize_pptx_file, sanitize_vault_directory
from .rewriter import audit_faithful_pptx, extract_slot_contract, rewrite_deck_in_place, validate_and_autofix_rewrite_spec
from .rewriter.semantic_autobinder import resolve_recolor_from_band
from .scene_bank import (
    materialize_flagship_plan,
    materialize_scientific_plan,
    plan_flagship_deck,
    plan_scientific_deck,
)
from .studio import create_studio_server
from .visuals import compile_visual_constraints, verify_visual_assets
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


def _csv(value: str | None) -> list[str] | None:
    return [item.strip() for item in value.split(",") if item.strip()] if value else None


def _cmd_catalog(args: argparse.Namespace) -> int:
    if args.kind == "add-template":
        result = control.register_custom_template(
            args.pptx, name=args.name, mode=args.mode, color_family=args.color_family,
            keep_branding=args.keep_branding, cache_dir=args.cache_dir,
        )
    else:
        result = catalog_search(vars(args))
    if args.kind == "svg":
        if args.output:
            target = Path(args.output)
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(result["svg"], encoding="utf-8")
        else:
            print(result["svg"])
    else:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


def _cmd_inspect(args: argparse.Namespace) -> int:
    result = control.inspect_template_deck(
        args.deck_id_or_pptx, keep_branding=args.keep_branding, cache_dir=args.cache_dir,
    )
    contract = result["contract"]
    summary = {
        "deck_id": result["deck"]["deck_id"],
        "keep_branding": contract["keep_branding"],
        "slide_count": contract["slide_count"],
        "slot_count": sum(len(slide["slots"]) for slide in contract["slides"]),
        "theme_colors": result["theme_colors"],
        "scenes": [slide["target_scene"] for slide in contract["slide_scenes"]],
        "contract_out": write_json(args.output, contract) if args.output else None,
        "recipe_out": write_json(args.recipe_out, result["recipe_1to1"]) if args.recipe_out else None,
    }
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


def _cmd_plan(args: argparse.Namespace) -> int:
    recipe = control.draft_controllable_recipe(
        args.topic, mode=args.mode, style=args.style, scenes=_csv(args.scenes), chapters=_csv(args.chapters),
        anchor_ref=args.anchor_ref, candidates_per_slide=args.candidates, cache_dir=args.cache_dir,
    )
    print(json.dumps({
        "recipe_out": write_json(args.output, recipe),
        "anchor_ref": recipe["anchor_ref"],
        "resolved_style": recipe["resolved_style"],
        "slide_count": len(recipe["slides"]),
    }, ensure_ascii=False, indent=2))
    return 0


def _cmd_compose(args: argparse.Namespace) -> int:
    cache_dir = Path(args.cache_dir) if args.cache_dir else None
    result = control.compose_from_controllable_recipe(
        args.recipe, args.output, contract_out=args.contract, cache_dir=cache_dir,
    )
    if getattr(args, "sync_studio", None):
        rec_obj = json.loads(Path(args.recipe).read_text(encoding="utf-8"))
        sync_snap = control.push_agent_state(
            args.sync_studio,
            pptx_path=args.output,
            recipe=rec_obj,
            contract=result.get("contract"),
            actor="openppt-cli",
            message=f"compose 同步演示稿到 Studio ({Path(args.output).name})",
            cache_dir=cache_dir,
        )
        result["studio_revision"] = sync_snap.get("revision")
    result.pop("contract", None)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


def _cmd_swap_slide(args: argparse.Namespace) -> int:
    result = control.swap_deck_slide(
        args.pptx, args.slide, args.to, out_pptx=args.output, contract_out=args.contract,
        mode=args.mode, style=args.style, chapters=_csv(args.chapters), cache_dir=args.cache_dir,
    )
    if getattr(args, "sync_studio", None):
        target_pptx = args.output or args.pptx
        sync_snap = control.push_agent_state(
            args.sync_studio,
            pptx_path=target_pptx,
            contract=args.contract,
            actor="openppt-cli",
            message=f"swap-slide 替换第 {args.slide} 页并同步 Studio",
            cache_dir=args.cache_dir,
        )
        result["studio_revision"] = sync_snap.get("revision")
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


def _cmd_studio_session(args: argparse.Namespace) -> int:
    snap = control.load_studio_session(
        args.session,
        include_pptx=bool(getattr(args, "include_pptx", False)),
        cache_dir=args.cache_dir,
    )
    print(json.dumps(snap, ensure_ascii=False, indent=2))
    return 0


def _cmd_studio_progress(args: argparse.Namespace) -> int:
    from .control.agent_bridge import report_studio_progress

    result = report_studio_progress(args.session, message=args.message, actor=args.actor,
                                    page=args.page, x=args.x, y=args.y, cache_dir=args.cache_dir)
    print(json.dumps(result, ensure_ascii=False))
    return 0


def _cmd_studio_inbox(args: argparse.Namespace) -> int:
    inbox = control.pull_agent_inbox(args.session, cache_dir=args.cache_dir)
    print(json.dumps(inbox, ensure_ascii=False, indent=2))
    return 0


def _cmd_studio_push(args: argparse.Namespace) -> int:
    snap = control.push_agent_state(
        args.session,
        pptx_path=args.pptx,
        recipe=args.recipe,
        slot_overrides=args.overrides,
        contract=args.contract,
        actor=args.actor,
        message=args.message,
        complete_request_id=args.complete_request,
        cache_dir=args.cache_dir,
    )
    snap.pop("contract", None)
    print(json.dumps(snap, ensure_ascii=False, indent=2))
    return 0


def _cmd_studio_reply(args: argparse.Namespace) -> int:
    snap = control.complete_agent_request(
        args.session,
        args.request_id,
        status=args.status,
        reply=args.reply,
        pptx_path=args.pptx,
        recipe=args.recipe,
        slot_overrides=args.overrides,
        contract=args.contract,
        actor=args.actor,
        cache_dir=args.cache_dir,
    )
    snap.pop("contract", None)
    print(json.dumps(snap, ensure_ascii=False, indent=2))
    return 0


def _cmd_assemble(args: argparse.Namespace) -> int:
    if args.recipe:
        return _cmd_compose(args)
    if not args.topic:
        args.usage_error("--topic is required unless --recipe is supplied")
    scenes = _csv(args.scenes)
    chapters = _csv(args.chapters)
    cache_dir = Path(args.cache_dir) if args.cache_dir else None
    scene_reqs = None
    raw_sreqs = getattr(args, "scene_requirements", None)
    if raw_sreqs:
        sr_p = Path(str(raw_sreqs))
        scene_reqs = json.loads(sr_p.read_text(encoding="utf-8")) if sr_p.is_file() else json.loads(str(raw_sreqs))

    if not getattr(args, "skip_fonts", False):
        try:
            ensure_profile_fonts_ready(cache_dir=cache_dir)
        except Exception:
            pass

    if args.mode == "flagship_3d":
        plan = plan_flagship_deck(
            args.topic,
            style=args.style,
            scenes=scenes,
            scene_requirements=scene_reqs,
            anchor_query=args.anchor_query,
            cache_dir=cache_dir,
        )
        recipe = materialize_flagship_plan(plan, cache_dir=cache_dir)
    else:
        pal = args.style
        plan = plan_scientific_deck(
            args.topic,
            palette=pal,
            scenes=scenes,
            scene_requirements=scene_reqs,
            anchor_query=args.anchor_query,
            cache_dir=cache_dir,
        )
        recipe = materialize_scientific_plan(plan, cache_dir=cache_dir)

    out_p = Path(args.output)
    recipe["out_pptx"] = str(out_p)
    has_donor_slides = any(item.get("source_role") == "donor" for item in recipe.get("sequence", []))
    if has_donor_slides:
        recipe["align_donor_hues"] = False
    comp_stats = compose_pure_ooxml(recipe, out_p)

    h_spec = auto_build_harmonize_spec(out_p, recipe["sequence"], chapters=chapters, mode=args.mode)
    harm_stats = harmonize_assembled_shell(out_p, out_p, h_spec)

    hue_stats = None
    if has_donor_slides:
        hue_stats = align_donor_slides_to_anchor_hue(
            out_p,
            out_p,
            recipe["sequence"],
            min_hue_diff_deg=14.0 if args.mode == "flagship_3d" else 35.0,
        )

    resolved_style = plan.get("resolved_style") or args.style
    anchor_fam = recipe.get("anchor_color_family") or ""
    preserve_native = (args.style == "auto" and bool(plan.get("preserve_native_palette")))
    recol_stats = None
    from_band = resolve_recolor_from_band(
        resolved_style,
        anchor_fam if (args.style != "auto" or args.mode == "scientific") else None,
        (hue_stats or {}).get("anchor_hue"),
    )
    if (
        not preserve_native
        and resolved_style in ALL_RECOLOR_PRESETS
        and from_band is not None
        and anchor_fam != resolved_style
    ):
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

    slide_scenes_list = [
        {
            "slide": int(s["out_slide"]),
            "target_scene": s["target_scene"],
            "deck_name": s.get("deck_name") or s.get("deck_title", ""),
            "orig_p": int(s["orig_p"]),
            "rel": s.get("rel", ""),
            "src_path": str(recipe["sequence"][idx].get("src", "")) if idx < len(recipe.get("sequence", [])) else "",
        }
        for idx, s in enumerate(plan["slides"])
    ]
    contract = extract_slot_contract(out_p, slide_scenes=slide_scenes_list)
    contract["topic"] = args.topic
    contract["font_profile"] = plan.get("font_profile")
    contract["anchor_deck"] = plan.get("anchor_deck")
    contract["anchor_domain"] = plan.get("anchor_domain")
    contract["anchor_fit_score"] = plan.get("anchor_fit_score")
    contract["anchor_fit_note"] = plan.get("anchor_fit_note")
    contract["resolved_style"] = resolved_style
    contract["design_world"] = plan.get("design_world")
    contract["project_archetype"] = plan.get("project_archetype")
    contract["preserve_native_palette"] = preserve_native
    contract["slide_scenes"] = slide_scenes_list
    eff_anchor_hue = None if recol_stats is not None else (hue_stats or {}).get("anchor_hue")
    contract["visual_prompts"] = compile_visual_constraints(
        contract,
        topic=args.topic,
        mode=args.mode,
        style=resolved_style,
        anchor_hue=eff_anchor_hue,
    )
    c_path = Path(args.contract)
    c_path.parent.mkdir(parents=True, exist_ok=True)
    c_path.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")

    if args.plan_out:
        pp = Path(args.plan_out)
        pp.parent.mkdir(parents=True, exist_ok=True)
        pp.write_text(json.dumps({"plan": plan, "recipe": recipe}, ensure_ascii=False, indent=2), encoding="utf-8")

    charts_total = sum(len(sl.get("charts", [])) for sl in contract["slides"])
    tables_total = sum(len(sl.get("tables", [])) for sl in contract["slides"])
    photos_total = sum(
        1
        for sl in contract["slides"]
        for pic in sl.get("replaceable_pics", [])
        if pic.get("role") == "content_photo"
    )
    sync_rev: int | None = None
    if getattr(args, "sync_studio", None):
        studio_recipe = {
            "topic": args.topic,
            "mode": args.mode,
            "style": args.style,
            "resolved_style": resolved_style,
            "anchor_ref": (plan.get("anchor_deck") or {}).get("deck_id") or (plan.get("anchor_deck") or {}).get("name"),
            "harmonize_shell": True,
            "keep_branding": False,
            "slides": [
                {
                    "out_slide": int(s["out_slide"]),
                    "target_scene": s["target_scene"],
                    "orig_p": int(s["orig_p"]),
                    "deck_name": s.get("deck_name") or s.get("deck_title", ""),
                    "slide_ref": f"{(plan.get('anchor_deck') or {}).get('deck_id') or 'cool:auto'}#p{int(s['orig_p']):02d}",
                }
                for s in plan.get("slides") or []
            ],
        }
        snap = control.push_agent_state(
            args.sync_studio,
            pptx_path=out_p,
            recipe=studio_recipe,
            contract=contract,
            actor="openppt-cli",
            message=f"assemble 拼装完成并同步 Studio ({args.topic})",
            cache_dir=cache_dir,
        )
        sync_rev = snap.get("revision")

    print(json.dumps({
        "out_pptx": str(out_p.resolve()),
        "contract": str(c_path.resolve()),
        "anchor_deck": plan["anchor_deck"]["name"],
        "anchor_domain": plan.get("anchor_domain"),
        "anchor_fit_score": plan.get("anchor_fit_score"),
        "anchor_fit_note": plan.get("anchor_fit_note"),
        "resolved_style": resolved_style,
        "slide_count": contract["slide_count"],
        "sync_group_count": len(contract["sync_groups"]),
        "charts_total": charts_total,
        "tables_total": tables_total,
        "content_photos_total": photos_total,
        "visual_prompts_count": len(contract["visual_prompts"]),
        "studio_revision": sync_rev,
        "compose": comp_stats,
        "harmonize": harm_stats,
        "hue_align": hue_stats,
        "recolor": recol_stats,
    }, ensure_ascii=False, indent=2))
    return 0


def _cmd_rewrite(args: argparse.Namespace) -> int:
    spec_input: str | Path | dict[str, Any] = args.spec
    contract_arg = getattr(args, "contract", None)
    skip_vv = getattr(args, "skip_visual_verify", False)
    trace_dir = getattr(args, "trace_stages_dir", None)
    if contract_arg or skip_vv or trace_dir:
        spec_obj = json.loads(Path(args.spec).read_text(encoding="utf-8"))
        if contract_arg:
            spec_obj["contract"] = contract_arg
        if skip_vv:
            spec_obj["allow_visual_warnings"] = True
        if trace_dir:
            spec_obj["stage_trace_dir"] = trace_dir
        spec_input = spec_obj
    res = rewrite_deck_in_place(args.pptx, spec_input, args.output)
    if getattr(args, "sync_studio", None) and res["audit"]["hard_issues"] == 0:
        snap = control.push_agent_state(
            args.sync_studio,
            pptx_path=args.output,
            actor="openppt-cli",
            message=f"rewrite 成稿完成并同步 Studio ({Path(args.output).name})",
        )
        res["studio_revision"] = snap.get("revision")
    if args.report:
        rp = Path(args.report)
        rp.parent.mkdir(parents=True, exist_ok=True)
        rp.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["audit"]["hard_issues"] == 0 else 2


def _cmd_visual_verify(args: argparse.Namespace) -> int:
    res = verify_visual_assets(
        args.spec,
        contract=args.contract,
        mode=args.mode,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if int(res.get("visual_issues", 0)) == 0 else 2


def _cmd_component(args: argparse.Namespace) -> int:
    action = getattr(args, "comp_cmd", "")
    if action == "list":
        items = list_components(category=args.category, mode=args.mode)
        if not getattr(args, "full", False):
            items = [
                {
                    "component_id": item["component_id"],
                    "category": item["category"],
                    "name": item.get("name", ""),
                    "description": item.get("description", ""),
                    **({"mode": item["mode"]} if "mode" in item else {"supported_modes": item.get("supported_modes", [])}),
                }
                for item in items
            ]
        print(json.dumps(items, ensure_ascii=False, indent=2))
        return 0
    if action == "schema":
        schema = get_component_schema(args.component_id)
        print(json.dumps(schema, ensure_ascii=False, indent=2))
        return 0
    if action == "render":
        raw_props = str(args.props or "{}").strip()
        p_file = Path(raw_props)
        props_obj = json.loads(p_file.read_text(encoding="utf-8")) if p_file.is_file() else json.loads(raw_props)
        out_p = Path(args.output)
        png_bytes = render_visual_component(
            args.component_id,
            props_obj,
            style=args.style,
            mode=args.mode,
            out_path=out_p,
            size=(int(args.width), int(args.height)),
        )
        print(json.dumps({
            "component_id": args.component_id,
            "out_png": str(out_p.resolve()),
            "bytes": len(png_bytes),
        }, ensure_ascii=False, indent=2))
        return 0
    raise ValueError(f"Unsupported component subcommand: {action!r}")


def _cmd_validate_spec(args: argparse.Namespace) -> int:
    spec_path = Path(args.spec)
    contract_path = Path(args.contract)
    spec_obj = json.loads(spec_path.read_text(encoding="utf-8"))
    contract_obj = json.loads(contract_path.read_text(encoding="utf-8"))
    raw_mode = str(args.mode or "auto").strip().lower()
    if raw_mode in ("flagship_3d", "scientific"):
        eff_mode = raw_mode
    else:
        style_hint = str(spec_obj.get("style") or contract_obj.get("resolved_style") or "").lower()
        eff_mode = (
            "scientific"
            if any(k in style_hint for k in ("nsfc", "scientific", "academic", "crimson_award", "teal_lab", "warm_academic", "slate_minimal"))
            else "flagship_3d"
        )
    cleaned, report = validate_and_autofix_rewrite_spec(
        contract_obj,
        spec_obj,
        mode=eff_mode,
        autofix=not getattr(args, "no_autofix", False),
    )
    out_target = Path(args.output) if args.output else (spec_path if getattr(args, "in_place", False) and not getattr(args, "no_autofix", False) else None)
    out_payload = dict(report)
    if out_target is not None:
        out_target.parent.mkdir(parents=True, exist_ok=True)
        out_target.write_text(json.dumps(cleaned, ensure_ascii=False, indent=2), encoding="utf-8")
        out_payload["out_spec"] = str(out_target.resolve())
    print(json.dumps(out_payload, ensure_ascii=False, indent=2))
    return 0 if report.get("valid") else 2


def _cmd_recolor(args: argparse.Namespace) -> int:
    band = "blue" if args.from_band == "auto" else args.from_band
    res = recolor_pptx_full_stack(args.pptx, args.output, to_style=args.to_style, from_band=band)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def _resolve_audit_palette(pkg: Package, palette_arg: str | None, mode: str) -> Palette:
    """Resolve an audit palette, inspecting slide backdrops & pixel luminance when `--palette auto`."""
    raw = (palette_arg or "auto").strip()
    if raw and raw.lower() != "auto":
        return get_palette(raw, mode=mode)

    bg_samples: list[str] = []
    text_lums: list[float] = []
    slide_w_emu = 13.333 * EMU
    slide_h_emu = 7.5 * EMU
    try:
        pres = pkg.xml("ppt/presentation.xml")
        sz = pres.find("p:sldSz", NS)
        if sz is not None:
            slide_w_emu = float(sz.get("cx", str(int(slide_w_emu))))
            slide_h_emu = float(sz.get("cy", str(int(slide_h_emu))))
    except Exception:
        pass

    sentinel = "010203" if mode == "flagship_3d" else "FDFEFF"
    for sp in pkg.slides()[:4]:
        try:
            root = pkg.xml(sp)
        except Exception:
            continue
        explicit_bg = root.find("./p:cSld/p:bg/p:bgPr", NS)
        if explicit_bg is not None:
            if explicit_bg.find("a:solidFill/a:srgbClr", NS) is not None or explicit_bg.find("a:blipFill/a:blip", NS) is not None:
                bg_samples.append(_slide_bg_hex(pkg, sp, root, sentinel))
            else:
                gs = explicit_bg.find("a:gradFill/a:gsLst/a:gs/a:srgbClr", NS)
                if gs is not None and gs.get("val"):
                    bg_samples.append(gs.get("val", sentinel).upper())
        else:
            rel_map = {r["id"]: r["resolved"] for r in pkg.relationships(sp) if not r["external"]}
            tree = root.find("p:cSld/p:spTree", NS)
            if tree is not None:
                for node in list(tree)[:6]:
                    box = read_box_emu(node)
                    if box is None:
                        continue
                    if box[2] >= 0.6 * slide_w_emu and box[3] >= 0.6 * slide_h_emu:
                        tag = node.tag.rsplit("}", 1)[-1]
                        if tag == "pic":
                            blip = node.find(".//a:blip", NS)
                            if blip is not None:
                                mp = rel_map.get(blip.get(R + "embed", ""))
                                if mp and mp in pkg.parts:
                                    sampled = _sample_image_pixel_hex(pkg.parts[mp], 0.35, 0.38)
                                    if sampled is not None and sampled[1] >= 0.7:
                                        bg_samples.append(sampled[0])
                                        break
                        elif tag == "sp":
                            fill = _shape_fill_hex(node)
                            if fill is not None and fill[1] >= 0.7:
                                bg_samples.append(fill[0])
                                break

        for srgb in root.findall(".//a:rPr/a:solidFill/a:srgbClr", NS)[:24]:
            hx = srgb.get("val", "")
            if len(hx) == 6:
                try:
                    text_lums.append(relative_luminance(hx))
                except Exception:
                    pass

    if bg_samples:
        avg_lum = sum(relative_luminance(h) for h in bg_samples) / len(bg_samples)
        if avg_lum < 0.25:
            # Match closest dark flagship palette by hue when chromatic
            dark_cands = [p for p in PALETTES.values() if p.mode == "flagship_3d" and p.is_dark_stage]
            _, c_avg, h_avg = hex_to_oklch(bg_samples[0])
            if c_avg > 0.03 and dark_cands:
                return min(dark_cands, key=lambda p: abs(((hex_to_oklch(p.primary)[2] - h_avg + 180.0) % 360.0) - 180.0))
            return get_palette("neon_blue", mode="flagship_3d")
        if mode == "flagship_3d":
            return get_palette("cobalt_executive", mode="flagship_3d")
        return get_palette("nsfc_navy", mode="scientific")

    if text_lums and (sum(text_lums) / len(text_lums)) > 0.52:
        return get_palette("neon_blue", mode="flagship_3d")

    return get_palette("neon_blue" if mode == "flagship_3d" else "nsfc_navy", mode=mode)


def _cmd_audit(args: argparse.Namespace) -> int:
    p = Path(args.pptx)
    pkg = Package(p.read_bytes())
    pal = resolve_deck_audit_palette(pkg, args.palette, mode_hint=args.mode)
    _, report = audit_and_repair_package(
        pkg,
        pal,
        auto_repair=False,
        rendered_png_dir=getattr(args, "rendered_dir", None),
    )
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["hard_issues"] == 0 else 2


def _cmd_render(args: argparse.Namespace) -> int:
    risk_raw = getattr(args, "risk_slides", None)
    risk_list = [int(x) for x in _csv(risk_raw) if str(x).strip().isdigit()] if risk_raw else None
    res = render_pptx_to_pngs(
        Path(args.pptx),
        Path(args.output_dir),
        write_overview=not bool(getattr(args, "no_overview", False)),
        risk_slides=risk_list,
    )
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

    eff_strip_fonts: str | bool = "none" if getattr(args, "keep_embedded_fonts", False) else getattr(args, "embedded_fonts", "unused")
    if target.is_dir():
        files = sorted(target.rglob("*.pptx"))
        out_root = Path(args.output) if args.output else None
        results: list[dict[str, Any]] = []
        total_issues = 0
        for fp in files:
            dest = (out_root / fp.relative_to(target)) if out_root is not None else fp
            st = sanitize_pptx_file(fp, dest, scrub_slide_pii=args.scrub_slide_pii, strip_embedded_fonts=eff_strip_fonts)
            au = audit_pptx_privacy(dest)
            total_issues += int(au.get("privacy_issues", 0))
            results.append({"file": str(dest), "privacy_issues": au["privacy_issues"], "stats": st})
        print(json.dumps({"files": len(results), "total_privacy_issues": total_issues, "results": results}, ensure_ascii=False, indent=2))
        return 0 if total_issues == 0 else 2

    dest = Path(args.output) if args.output else target
    st = sanitize_pptx_file(target, dest, scrub_slide_pii=args.scrub_slide_pii, strip_embedded_fonts=eff_strip_fonts)
    au = audit_pptx_privacy(dest)
    print(json.dumps({"file": str(dest), "stats": st, "audit": au}, ensure_ascii=False, indent=2))
    return 0 if int(au.get("privacy_issues", 0)) == 0 else 2


def _cmd_studio(args: argparse.Namespace) -> int:
    hot_reload = bool(getattr(args, "reload", True))
    srv = create_studio_server(host=args.host, port=args.port, hot_reload=hot_reload, prefer_web_dist=True)
    print(f"OpenPPT Studio listening on http://{args.host}:{args.port} (hot_reload={hot_reload})", flush=True)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()
    return 0


def _add_control_parsers(sub: argparse._SubParsersAction) -> None:
    modes = ("flagship_3d", "scientific")
    cache = argparse.ArgumentParser(add_help=False)
    cache.add_argument("--cache-dir", type=Path, help="Template vault cache directory")
    branding = argparse.ArgumentParser(add_help=False)
    brand = branding.add_mutually_exclusive_group()
    brand.add_argument("--keep-branding", action="store_true", help="Preserve school or company branding (default)")
    brand.add_argument("--scrub-branding", dest="keep_branding", action="store_false", help="Remove third-party branding")
    branding.set_defaults(keep_branding=True)

    catalog = sub.add_parser("catalog", help="Browse templates, preview slides or register a local PPTX")
    catalog.set_defaults(func=_cmd_catalog)
    kinds = catalog.add_subparsers(dest="kind", required=True)
    decks = kinds.add_parser("decks", parents=[cache], help="List template decks")
    slides = kinds.add_parser("slides", parents=[cache], help="Search slide layouts and content slots")
    for search, limit in ((decks, 60), (slides, 40)):
        search.add_argument("--mode", choices=(*modes, "custom"), help="Design mode or custom templates only")
        search.add_argument("--color-family")
        search.add_argument("--query")
        search.add_argument("--limit", type=int, default=limit, help="Maximum results (default %(default)s)")
    slides.add_argument("--scene")
    slides.add_argument("--deck-id")
    slides.add_argument("--has-chart", action="store_true", default=None)
    slides.add_argument("--has-table", action="store_true", default=None)
    slides.add_argument("--min-photos", type=int)
    kinds.add_parser("fonts", parents=[cache], help="List fonts and local availability")
    palettes = kinds.add_parser("palettes", help="List palette swatches and custom Hex options")
    palettes.add_argument("--mode", choices=modes)
    svg = kinds.add_parser("svg", parents=[cache], help="Preview a slide as an SVG wireframe")
    svg.add_argument("slide_ref", help="Slide reference from catalog slides, e.g. custom:lab#p02")
    svg.add_argument("-o", "--output", help="Save the SVG instead of printing it")
    register = kinds.add_parser("add-template", parents=[cache, branding], help="Register a sanitized template copy")
    register.add_argument("pptx")
    register.add_argument("--name")
    register.add_argument("--mode", choices=("auto", *modes), default="auto")
    register.add_argument("--color-family", default="auto")

    inspect = sub.add_parser("inspect", parents=[cache, branding], help="Inspect a template and export a pinned 1:1 recipe")
    inspect.add_argument("deck_id_or_pptx")
    inspect.add_argument("-o", "--output", help="Save the full slot contract as JSON")
    inspect.add_argument("--recipe-out", help="Save a recipe with each original slide pinned in order")
    inspect.set_defaults(func=_cmd_inspect)

    plan = sub.add_parser("plan", parents=[cache], help="Draft an editable recipe with alternative layouts")
    plan.add_argument("--topic", required=True)
    plan.add_argument("--mode", choices=modes, default="flagship_3d")
    plan.add_argument("--style", default="auto")
    plan.add_argument("--scenes", help="Comma-separated scene list")
    plan.add_argument("--chapters", help="Comma-separated navigation labels")
    plan.add_argument("--anchor-ref", help="Anchor deck ID or local PPTX path")
    plan.add_argument("--candidates", type=int, default=4, help="Alternatives per slide (default 4)")
    plan.add_argument("-o", "--output", required=True, help="Output recipe JSON path")
    plan.set_defaults(func=_cmd_plan)

    compose = sub.add_parser("compose", parents=[cache], help="Assemble pinned and automatic slides from a recipe")
    compose.add_argument("recipe", help="Recipe JSON path")
    compose.add_argument("-o", "--output", required=True, help="Output PPTX path")
    compose.add_argument("--contract", help="Save the slot contract as JSON")
    compose.add_argument("--sync-studio", nargs="?", const="active", default=None, help="Push composed deck to live Studio session")
    compose.set_defaults(func=_cmd_compose)

    swap = sub.add_parser("swap-slide", parents=[cache], help="Replace one slide in a deck")
    swap.add_argument("pptx")
    swap.add_argument("--slide", type=int, required=True, help="1-based position to replace")
    swap.add_argument("--to", required=True, metavar="SLIDE_REF", help="Replacement slide reference")
    swap.add_argument("-o", "--output", help="Output PPTX path (default updates the input in place)")
    swap.add_argument("--contract", help="Read and update the deck's slot contract or create one")
    swap.add_argument("--mode", choices=("auto", *modes), default="auto")
    swap.add_argument("--style", default="auto")
    swap.add_argument("--chapters", help="Comma-separated navigation labels")
    swap.add_argument("--sync-studio", nargs="?", const="active", default=None, help="Push swapped deck to live Studio session")
    swap.set_defaults(func=_cmd_swap_slide)

    st_sess = sub.add_parser("studio-session", parents=[cache], help="Inspect shared live Studio Agent session")
    st_sess.add_argument("--session", default="active")
    st_sess.add_argument("--include-pptx", action="store_true")
    st_sess.set_defaults(func=_cmd_studio_session)

    progress = sub.add_parser("studio-progress", parents=[cache], help="Show a temporary Agent status or cursor in Studio")
    progress.add_argument("--session", default="active")
    progress.add_argument("--message", required=True, help="Current action, empty to clear")
    progress.add_argument("--actor", default="Agent")
    progress.add_argument("--page", type=int, help="One-based slide number")
    progress.add_argument("--x", type=float, help="Horizontal fraction from left, 0 to 1")
    progress.add_argument("--y", type=float, help="Vertical fraction from top, 0 to 1")
    progress.set_defaults(func=_cmd_studio_progress)

    st_inbox = sub.add_parser("studio-inbox", parents=[cache], help="Pull pending user requests & locked slots from open Studio")
    st_inbox.add_argument("--session", default="active")
    st_inbox.set_defaults(func=_cmd_studio_inbox)

    st_push = sub.add_parser("studio-push", parents=[cache], help="Push Agent-built PPTX/recipe/overrides live into open Studio canvas")
    st_push.add_argument("--session", default="active")
    st_push.add_argument("--pptx", default=None)
    st_push.add_argument("--recipe", default=None)
    st_push.add_argument("--overrides", default=None)
    st_push.add_argument("--contract", default=None)
    st_push.add_argument("--complete-request", default=None)
    st_push.add_argument("--actor", default="openppt-agent")
    st_push.add_argument("--message", default="Agent 已推送最新演示稿")
    st_push.set_defaults(func=_cmd_studio_push)

    st_reply = sub.add_parser("studio-reply", parents=[cache], help="Complete a queued Studio request and push live updates")
    st_reply.add_argument("--session", default="active")
    st_reply.add_argument("--request-id", required=True)
    st_reply.add_argument("--status", choices=("completed", "failed"), default="completed")
    st_reply.add_argument("--reply", default="")
    st_reply.add_argument("--pptx", default=None)
    st_reply.add_argument("--recipe", default=None)
    st_reply.add_argument("--overrides", default=None)
    st_reply.add_argument("--contract", default=None)
    st_reply.add_argument("--actor", default="openppt-agent")
    st_reply.set_defaults(func=_cmd_studio_reply)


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
    p_assemble.add_argument("--topic", help="Presentation topic for automatic selection (required without --recipe)")
    p_assemble.add_argument("--recipe", help="Compose from a recipe JSON path instead of automatic selection")
    p_assemble.add_argument("--mode", default="flagship_3d", choices=["flagship_3d", "scientific"])
    p_assemble.add_argument("--style", "--palette", dest="style", default="auto", help="Preset style or palette (default auto)")
    p_assemble.add_argument("--scenes", default=None, help="Comma-separated scene list")
    p_assemble.add_argument("--scene-requirements", default=None, help="JSON string or path to per-scene structure constraints")
    p_assemble.add_argument("--chapters", default=None, help="Comma-separated top nav chapter labels")
    p_assemble.add_argument("--anchor-query", default=None, help="Optional substring to prefer an anchor deck")
    p_assemble.add_argument("--cache-dir", default=None, help="Optional template vault cache directory")
    p_assemble.add_argument("-o", "--output", required=True, help="Output assembled .pptx path")
    p_assemble.add_argument("--contract", required=True, help="Output slot_contract.json path")
    p_assemble.add_argument("--plan-out", default=None, help="Optional path to save selected plan & recipe JSON")
    p_assemble.add_argument("--skip-fonts", action="store_true", help="Skip automatic missing-font pack check")
    p_assemble.add_argument("--sync-studio", nargs="?", const="active", default=None, help="Push assembled deck to live Studio session")
    p_assemble.set_defaults(func=_cmd_assemble, usage_error=p_assemble.error)

    _add_control_parsers(sub)

    p_rewrite = sub.add_parser("rewrite", help="Faithfully rewrite an assembled deck via rewrite_spec.json and audit")
    p_rewrite.add_argument("pptx", help="Input assembled .pptx file")
    p_rewrite.add_argument("--spec", required=True, help="Path to rewrite_spec.json")
    p_rewrite.add_argument("-o", "--output", required=True, help="Output rewritten .pptx path")
    p_rewrite.add_argument("--contract", default=None, help="Optional contract.json path for slot, sync_group, and visual verification")
    p_rewrite.add_argument("--report", default=None, help="Optional rewrite audit report JSON")
    p_rewrite.add_argument("--skip-visual-verify", action="store_true", help="Keep visual audit in report without failing hard_issues")
    p_rewrite.add_argument("--trace-stages-dir", default=None, help="Save pre-cleanup stage PPTX snapshot for 4-stage visual causality trace")
    p_rewrite.add_argument("--sync-studio", nargs="?", const="active", default=None, help="Push rewritten deck to live Studio session")
    p_rewrite.set_defaults(func=_cmd_rewrite)

    p_vv = sub.add_parser("visual-verify", help="Audit replacement AI images for resolution, duplicate dHash reuse, and background polarity")
    p_vv.add_argument("spec", help="Path to rewrite_spec.json")
    p_vv.add_argument("--contract", default=None, help="Optional contract.json for aspect-ratio checks")
    p_vv.add_argument("--mode", default="flagship_3d", choices=["flagship_3d", "scientific"])
    p_vv.set_defaults(func=_cmd_visual_verify)

    p_comp = sub.add_parser("component", help="Discover schemas or render OpenPPT declarative visual cards, 3D charts, and motifs")
    comp_sub = p_comp.add_subparsers(dest="comp_cmd", required=True)
    p_comp_list = comp_sub.add_parser("list", help="List available components by category and mode")
    p_comp_list.add_argument("--category", default=None, help="visual_card, chart_3d, or craft_motif")
    p_comp_list.add_argument("--mode", default=None, choices=["flagship_3d", "scientific"])
    p_comp_list.add_argument("--full", action="store_true", help="Include full JSON schemas and examples")
    p_comp_list.set_defaults(func=_cmd_component)

    p_comp_schema = comp_sub.add_parser("schema", help="Print full JSON schema and example props for a component")
    p_comp_schema.add_argument("component_id", help="Component ID (e.g. ui_dashboard, cylinder_3d)")
    p_comp_schema.set_defaults(func=_cmd_component)

    p_comp_render = comp_sub.add_parser("render", help="Render a declarative visual_card component into a crisp 2x PNG")
    p_comp_render.add_argument("component_id", help="visual_card ID (ui_dashboard, arch_blueprint, workflow_loop, metric_spotlight)")
    p_comp_render.add_argument("--props", required=True, help="JSON string or path to props JSON file")
    p_comp_render.add_argument("-o", "--output", required=True, help="Output PNG path")
    p_comp_render.add_argument("--style", default="auto", help="Palette preset (default auto)")
    p_comp_render.add_argument("--mode", default="flagship_3d", choices=["flagship_3d", "scientific"])
    p_comp_render.add_argument("--width", type=int, default=1600, help="Logical output width in px")
    p_comp_render.add_argument("--height", type=int, default=1000, help="Logical output height in px")
    p_comp_render.set_defaults(func=_cmd_component)

    p_val = sub.add_parser("validate-spec", help="Pre-flight validate and autofix rewrite_spec.json against contract.json")
    p_val.add_argument("spec", help="Path to rewrite_spec.json")
    p_val.add_argument("--contract", required=True, help="Path to contract.json")
    p_val.add_argument("--mode", default="auto", choices=["auto", "flagship_3d", "scientific"])
    p_val.add_argument("--no-autofix", action="store_true", help="Report issues without stripping unsafe overrides or fixing middle dots")
    p_val.add_argument("--in-place", action="store_true", help="Overwrite input spec JSON with cleaned spec after autofix")
    p_val.add_argument("-o", "--output", default=None, help="Optional output path to save cleaned rewrite_spec.json")
    p_val.set_defaults(func=_cmd_validate_spec)

    p_recolor = sub.add_parser("recolor", help="Run 4-layer palette recolor on an existing .pptx")
    p_recolor.add_argument("pptx", help="Input .pptx file")
    p_recolor.add_argument("--to-style", required=True, choices=sorted(ALL_RECOLOR_PRESETS.keys()))
    p_recolor.add_argument("--from-band", default="auto", help="Source hue band or auto")
    p_recolor.add_argument("-o", "--output", required=True, help="Output recolored .pptx path")
    p_recolor.set_defaults(func=_cmd_recolor)

    p_audit = sub.add_parser("audit", help="Audit an existing .pptx file")
    p_audit.add_argument("pptx", help="Path to .pptx file")
    p_audit.add_argument("--palette", default="auto")
    p_audit.add_argument("--mode", default="auto", choices=["auto", "scientific", "flagship_3d"])
    p_audit.add_argument("--rendered-dir", default=None, help="Directory with rendered slide_NNN.png files for pixel-verified audit")
    p_audit.set_defaults(func=_cmd_audit)

    p_render = sub.add_parser("render", help="Render .pptx slides to 1920x1080 PNGs + overview_grid.png")
    p_render.add_argument("pptx", help="Path to .pptx file")
    p_render.add_argument("-o", "--output-dir", required=True, help="Directory for slide_*.png and overview_grid.png")
    p_render.add_argument("--no-overview", action="store_true", help="Skip generating overview_grid.png contact sheet")
    p_render.add_argument("--risk-slides", default=None, help="Optional comma-separated 1-based risk slide numbers to highlight in result")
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
    p_san.add_argument("--scrub-slide-pii", action=argparse.BooleanOptionalAction, default=True, help="Redact personal text, school names and portrait images (default: on)")
    p_san.add_argument("--embedded-fonts", default="unused", choices=["unused", "none", "all"], help="Prune unused donor embedded fonts (default), keep all (none), or strip all (all)")
    p_san.add_argument("--keep-embedded-fonts", action="store_true", help="Preserve all embedded .fntdata fonts untouched")
    p_san.set_defaults(func=_cmd_sanitize)

    p_studio = sub.add_parser("studio", help="Start OpenPPT Studio HTTP workbench")
    p_studio.add_argument("--host", default="127.0.0.1")
    p_studio.add_argument("--port", type=int, default=8788)
    reload_grp = p_studio.add_mutually_exclusive_group()
    reload_grp.add_argument("--reload", dest="reload", action="store_true", help="Enable AST-guarded live hot reload (default)")
    reload_grp.add_argument("--no-reload", dest="reload", action="store_false", help="Disable live module hot reload")
    p_studio.set_defaults(reload=True, func=_cmd_studio)

    p_mcp = sub.add_parser("mcp", help="Run OpenPPT stdio MCP server")
    p_mcp.set_defaults(func=lambda _: serve_stdio())

    args = parser.parse_args(argv)
    if args.cmd in {"catalog", "inspect", "plan", "compose", "swap-slide"} or (args.cmd == "assemble" and args.recipe):
        try:
            return int(args.func(args))
        except (OpenPPTError, OSError, BadZipFile, ValueError, IndexError) as exc:
            print(f"openppt {args.cmd}: {exc}", file=sys.stderr)
            return 2
    return int(args.func(args))


if __name__ == "__main__":
    raise SystemExit(main())

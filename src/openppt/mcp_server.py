"""Minimal stdio JSON-RPC MCP server exposing OpenPPT tools for coding agents."""
from __future__ import annotations

import json
from pathlib import Path
import sys
from typing import Any

from .critic.auditor import audit_and_repair_package
from .engines.composer import build_deck
from .ir import OpenPPTBrief
from .ooxml.package import Package
from .palettes import PALETTES, get_palette


def write_json(path: str | Path, payload: dict[str, Any]) -> str:
    target = Path(path).resolve()
    target.parent.mkdir(parents=True, exist_ok=True)
    target.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return str(target)


def catalog_search(args: dict[str, Any]) -> list[dict[str, Any]] | dict[str, str]:
    """Apply the same catalog filters and defaults for CLI and MCP callers."""
    from . import control

    kind = args.get("kind", "slides")
    cache_dir = args.get("cache_dir")
    mode = args.get("mode")
    if kind == "fonts":
        return control.list_catalog_fonts(cache_dir=cache_dir)
    if kind == "palettes":
        return control.list_catalog_palettes(mode=mode)
    if kind == "svg":
        if not args.get("slide_ref"):
            raise ValueError("slide_ref is required for SVG previews")
        svg = control.render_slide_wireframe_svg(args["slide_ref"], cache_dir=cache_dir)
        return {"slide_ref": args["slide_ref"], "svg": svg}
    if kind not in ("decks", "slides"):
        raise ValueError(f"Unknown catalog kind: {kind!r}")

    # A custom deck still has a design mode. Filter by source before taking the limit.
    custom_only = mode == "custom"
    limit = args.get("limit", 60 if kind == "decks" else 40)
    filters = {
        "mode": None if custom_only else mode,
        "color_family": args.get("color_family"),
        "query": args.get("query"),
        "limit": -1 if custom_only else limit,
        "cache_dir": cache_dir,
    }
    if kind == "decks":
        rows = control.list_catalog_decks(**filters)
    else:
        rows = control.search_catalog_slides(
            **filters,
            scene=args.get("scene"), deck_id=args.get("deck_id"),
            has_chart=args.get("has_chart"), has_table=args.get("has_table"),
            min_photos=args.get("min_photos"),
        )
    if custom_only:
        rows = [row for row in rows if row["deck_id"].startswith("custom:")]
        if limit >= 0:
            rows = rows[:limit]
    return rows


def _control_tools() -> list[dict[str, Any]]:
    text = {"type": "string"}
    strings = {"type": "array", "items": text}
    modes = ["flagship_3d", "scientific"]
    auto_mode = {"type": "string", "enum": ["auto", *modes], "default": "auto"}
    branding = {"type": "boolean", "default": True, "description": "Preserve the user's logos and branding."}

    def tool(name: str, description: str, properties: dict[str, Any], *required: str) -> dict[str, Any]:
        return {
            "name": name,
            "description": description,
            "inputSchema": {
                "type": "object",
                "properties": {**properties, "cache_dir": text},
                "required": list(required),
            },
        }

    return [
        tool(
            "openppt_catalog_search",
            "Browse decks, slides (default), fonts or palettes. Use kind=svg with slide_ref for a wireframe.",
            {
                "kind": {"type": "string", "enum": ["decks", "slides", "fonts", "palettes", "svg"], "default": "slides"},
                "mode": {"type": "string", "enum": [*modes, "custom"]},
                "color_family": text, "query": text, "scene": text, "deck_id": text,
                "has_chart": {"type": "boolean"}, "has_table": {"type": "boolean"},
                "min_photos": {"type": "integer", "minimum": 0}, "limit": {"type": "integer"},
                "slide_ref": text,
            },
        ),
        tool(
            "openppt_register_template",
            "Register a sanitized copy of a local PPTX in the custom vault.",
            {"pptx_path": text, "name": text, "mode": auto_mode, "color_family": text, "keep_branding": branding},
            "pptx_path",
        ),
        tool(
            "openppt_inspect_template",
            "Return the deck metadata, theme colors, slot contract and pinned 1:1 recipe. Optionally save both JSON files.",
            {"deck_id_or_path": text, "keep_branding": branding, "contract_out": text, "recipe_out": text},
            "deck_id_or_path",
        ),
        tool(
            "openppt_plan_recipe",
            "Draft an editable recipe with slide alternatives and optionally save it as JSON.",
            {
                "topic": text, "mode": {"type": "string", "enum": modes, "default": "flagship_3d"},
                "style": text, "scenes": strings, "chapters": strings, "anchor_ref": text,
                "candidates_per_slide": {"type": "integer", "minimum": 1, "default": 4},
                "output_recipe_path": text,
            },
            "topic",
        ),
        tool(
            "openppt_compose_recipe",
            "Compose a PPTX from a recipe object or JSON file path and optionally save its slot contract.",
            {"recipe": {"oneOf": [{"type": "object"}, text]}, "output_path": text, "contract_path": text},
            "recipe", "output_path",
        ),
        tool(
            "openppt_swap_slide",
            "Replace one slide by 1-based position. Omit output_path to update the original PPTX in place.",
            {
                "pptx_path": text, "slide_number": {"type": "integer", "minimum": 1}, "new_slide_ref": text,
                "output_path": text, "contract_path": text, "mode": auto_mode, "style": text, "chapters": strings,
            },
            "pptx_path", "slide_number", "new_slide_ref",
        ),
        tool(
            "openppt_studio_get_session",
            "Read the live shared OpenPPT Studio Workbench session (recipe, locked_slots, current pptx path, pending requests).",
            {"session_id": text, "include_pptx": {"type": "boolean", "default": False}},
        ),
        tool(
            "openppt_studio_progress",
            "Report real work for 30 seconds. Set actor to your client name (e.g. Codex or Claude Code), stable across calls. Optional cursor: one-based page and x,y fractions from top left. Empty message clears only this actor.",
            {"session_id": text, "message": text, "actor": text,
             "page": {"type": "integer", "minimum": 1},
             "x": {"type": "number", "minimum": 0, "maximum": 1},
             "y": {"type": "number", "minimum": 0, "maximum": 1}},
            "message",
        ),
        tool(
            "openppt_studio_pull_requests",
            "Pull pending user requests from the Studio Workbench Agent Co-Pilot queue without any external API key.",
            {"session_id": text},
        ),
        tool(
            "openppt_studio_push_state",
            "Push an updated PPTX, recipe, or slot overrides from the Agent live onto the open Studio 16:9 canvas.",
            {
                "session_id": text,
                "actor": text,
                "pptx_path": text,
                "recipe": {"oneOf": [{"type": "object"}, text]},
                "slot_overrides": {"oneOf": [{"type": "object"}, text]},
                "message": text,
                "complete_request_id": text,
            },
        ),
        tool(
            "openppt_studio_complete_request",
            "Complete a pending Studio Workbench Agent request and refresh the user's browser canvas live.",
            {
                "session_id": text,
                "actor": text,
                "request_id": text,
                "status": {"type": "string", "enum": ["completed", "failed"], "default": "completed"},
                "reply": text,
                "pptx_path": text,
                "recipe": {"oneOf": [{"type": "object"}, text]},
                "slot_overrides": {"oneOf": [{"type": "object"}, text]},
            },
            "request_id",
        ),
    ]


def _schema_payload() -> dict[str, Any]:
    return {
        "modes": ["scientific", "flagship_3d"],
        "palettes": list(PALETTES.keys()),
        "archetypes": [
            "cover", "toc", "section", "bento_cards", "process_flow",
            "roadmap_diagram", "evidence_split", "versus_comparison",
            "data_chart", "comparison_table", "timeline", "closing",
        ],
        "brief_schema": OpenPPTBrief.model_json_schema(),
    }


def handle_rpc_request(req: dict[str, Any]) -> dict[str, Any] | None:
    method = req.get("method", "")
    req_id = req.get("id")
    params = req.get("params") or {}

    if method == "initialize":
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "result": {
                "protocolVersion": "2024-11-05",
                "serverInfo": {"name": "openppt", "version": "0.1.0"},
                "capabilities": {"tools": {}},
            },
        }
    if method == "notifications/initialized":
        return None
    if method == "tools/list":
        return {
            "jsonrpc": "2.0",
            "id": req_id,
            "result": {
                "tools": [
                    {
                        "name": "openppt_schema",
                        "description": "Return supported palettes, archetypes, and OpenPPTBrief JSON schema.",
                        "inputSchema": {"type": "object", "properties": {}},
                    },
                    {
                        "name": "openppt_build",
                        "description": "Compile an OpenPPTBrief JSON object into a native editable .pptx file.",
                        "inputSchema": {
                            "type": "object",
                            "properties": {
                                "brief": {"type": "object"},
                                "output_path": {"type": "string"},
                            },
                            "required": ["brief", "output_path"],
                        },
                    },
                    {
                        "name": "openppt_audit",
                        "description": "Audit a compiled .pptx deck for leaks, true local contrast, overflow, overlaps, palette consistency, and OOXML integrity.",
                        "inputSchema": {
                            "type": "object",
                            "properties": {
                                "pptx_path": {"type": "string"},
                                "palette": {"type": "string"},
                                "mode": {"type": "string", "enum": ["auto", "scientific", "flagship_3d"]},
                                "rendered_dir": {"type": "string"},
                            },
                            "required": ["pptx_path"],
                        },
                    },
                    {
                        "name": "openppt_render",
                        "description": "Render .pptx slides to 1920x1080 PNGs plus an automatic overview_grid.png contact sheet.",
                        "inputSchema": {
                            "type": "object",
                            "properties": {
                                "pptx_path": {"type": "string"},
                                "output_dir": {"type": "string"},
                                "write_overview": {"type": "boolean"},
                                "risk_slides": {"type": "array", "items": {"type": "integer"}},
                            },
                            "required": ["pptx_path", "output_dir"],
                        },
                    },
                    {
                        "name": "openppt_assemble",
                        "description": "Assemble a cross-deck template scaffold and extract slot_contract.json.",
                        "inputSchema": {
                            "type": "object",
                            "properties": {
                                "topic": {"type": "string"},
                                "mode": {"type": "string", "enum": ["flagship_3d", "scientific"]},
                                "style": {"type": "string"},
                                "scenes": {"type": "array", "items": {"type": "string"}},
                                "scene_requirements": {"type": "array", "items": {"type": "object"}},
                                "chapters": {"type": "array", "items": {"type": "string"}},
                                "output_path": {"type": "string"},
                                "contract_path": {"type": "string"},
                            },
                            "required": ["topic", "output_path", "contract_path"],
                        },
                    },
                    {
                        "name": "openppt_rewrite",
                        "description": "Rewrite an assembled template .pptx in place from a rewrite_spec JSON object.",
                        "inputSchema": {
                            "type": "object",
                            "properties": {
                                "pptx_path": {"type": "string"},
                                "rewrite_spec": {"type": "object"},
                                "output_path": {"type": "string"},
                            },
                            "required": ["pptx_path", "rewrite_spec", "output_path"],
                        },
                    },
                    {
                        "name": "openppt_recolor",
                        "description": "Recolor a .pptx across theme, XML shapes, charts, and media textures.",
                        "inputSchema": {
                            "type": "object",
                            "properties": {
                                "pptx_path": {"type": "string"},
                                "to_style": {"type": "string"},
                                "from_band": {"type": "string"},
                                "output_path": {"type": "string"},
                            },
                            "required": ["pptx_path", "to_style", "output_path"],
                        },
                    },
                    {
                        "name": "openppt_component_list",
                        "description": "List registered visual cards, 2D/3D charts, and template-distilled Craft Motifs.",
                        "inputSchema": {
                            "type": "object",
                            "properties": {
                                "category": {"type": "string", "enum": ["visual_card", "chart_3d", "chart_2d", "craft_motif"]},
                                "mode": {"type": "string", "enum": ["flagship_3d", "scientific"]},
                            },
                        },
                    },
                    {
                        "name": "openppt_component_schema",
                        "description": "Return JSON schema and example props for a registered component_id.",
                        "inputSchema": {
                            "type": "object",
                            "properties": {"component_id": {"type": "string"}},
                            "required": ["component_id"],
                        },
                    },
                    {
                        "name": "openppt_component_render",
                        "description": "Render a declarative visual_card component into a crisp 2x-supersampled PNG.",
                        "inputSchema": {
                            "type": "object",
                            "properties": {
                                "component_id": {"type": "string"},
                                "props": {"type": "object"},
                                "output_path": {"type": "string"},
                                "style": {"type": "string"},
                                "mode": {"type": "string", "enum": ["flagship_3d", "scientific"]},
                                "width": {"type": "integer"},
                                "height": {"type": "integer"},
                            },
                            "required": ["component_id", "props", "output_path"],
                        },
                    },
                    {
                        "name": "openppt_validate_spec",
                        "description": "Validate and deterministically autofix rewrite_spec against contract JSON.",
                        "inputSchema": {
                            "type": "object",
                            "properties": {
                                "contract_path": {"type": "string"},
                                "rewrite_spec": {"type": "object"},
                                "mode": {"type": "string", "enum": ["flagship_3d", "scientific"]},
                                "autofix": {"type": "boolean"},
                                "output_spec_path": {"type": "string"},
                            },
                            "required": ["contract_path", "rewrite_spec"],
                        },
                    },
                    *_control_tools(),
                ]
            },
        }
    if method == "tools/call":
        name = params.get("name")
        args = params.get("arguments") or {}
        try:
            if name == "openppt_schema":
                out = _schema_payload()
            elif name == "openppt_build":
                _, out = build_deck(args["brief"], out_path=Path(args["output_path"]))
            elif name == "openppt_audit":
                from .critic.auditor import resolve_deck_audit_palette

                pkg = Package(Path(args["pptx_path"]).read_bytes())
                pal = resolve_deck_audit_palette(
                    pkg,
                    args.get("palette", "auto"),
                    mode_hint=args.get("mode", "auto"),
                )
                _, out = audit_and_repair_package(
                    pkg,
                    pal,
                    auto_repair=False,
                    rendered_png_dir=args.get("rendered_dir"),
                )
            elif name == "openppt_render":
                from .critic.renderer import render_pptx_to_pngs

                out = render_pptx_to_pngs(
                    Path(args["pptx_path"]),
                    Path(args["output_dir"]),
                    write_overview=bool(args.get("write_overview", True)),
                    risk_slides=args.get("risk_slides"),
                )
            elif name == "openppt_assemble":
                from .assembler import (
                    ALL_RECOLOR_PRESETS,
                    align_donor_slides_to_anchor_hue,
                    auto_build_harmonize_spec,
                    compose_pure_ooxml,
                    harmonize_assembled_shell,
                    recolor_pptx_full_stack,
                )
                from .rewriter import extract_slot_contract
                from .rewriter.semantic_autobinder import resolve_recolor_from_band
                from .scene_bank import (
                    materialize_flagship_plan,
                    materialize_scientific_plan,
                    plan_flagship_deck,
                    plan_scientific_deck,
                )
                from .visuals import compile_visual_constraints

                mode = args.get("mode", "flagship_3d")
                style = args.get("style", "auto")
                scenes = args.get("scenes")
                scene_reqs = args.get("scene_requirements")
                chapters = args.get("chapters")
                out_p = Path(args["output_path"])
                if mode == "flagship_3d":
                    plan = plan_flagship_deck(args["topic"], style=style, scenes=scenes, scene_requirements=scene_reqs)
                    recipe = materialize_flagship_plan(plan)
                else:
                    plan = plan_scientific_deck(args["topic"], palette=style, scenes=scenes, scene_requirements=scene_reqs)
                    recipe = materialize_scientific_plan(plan)
                compose_pure_ooxml(recipe, out_p)
                h_spec = auto_build_harmonize_spec(out_p, recipe["sequence"], chapters=chapters, mode=mode)
                harmonize_assembled_shell(out_p, out_p, h_spec)
                hue_stats = (
                    align_donor_slides_to_anchor_hue(
                        out_p,
                        out_p,
                        recipe["sequence"],
                        min_hue_diff_deg=14.0 if mode == "flagship_3d" else 35.0,
                    )
                    if any(item.get("source_role") == "donor" for item in recipe.get("sequence", []))
                    else None
                )
                resolved_style = plan.get("resolved_style") or style
                anchor_fam = recipe.get("anchor_color_family") or ""
                preserve_native = (style == "auto" and bool(plan.get("preserve_native_palette")))
                recol_stats = None
                from_band = resolve_recolor_from_band(
                    resolved_style,
                    anchor_fam if (style != "auto" or mode == "scientific") else None,
                    (hue_stats or {}).get("anchor_hue"),
                )
                if (
                    not preserve_native
                    and resolved_style in ALL_RECOLOR_PRESETS
                    and from_band is not None
                    and (mode != "scientific" or anchor_fam != resolved_style)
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
                    }
                    for s in plan["slides"]
                ]
                contract = extract_slot_contract(out_p, slide_scenes=slide_scenes_list)
                contract["topic"] = args["topic"]
                contract["font_profile"] = plan.get("font_profile")
                contract["anchor_deck"] = plan.get("anchor_deck")
                contract["resolved_style"] = resolved_style
                contract["slide_scenes"] = slide_scenes_list
                eff_anchor_hue = None if recol_stats is not None else (hue_stats or {}).get("anchor_hue")
                contract["visual_prompts"] = compile_visual_constraints(
                    contract,
                    topic=args["topic"],
                    mode=mode,
                    style=resolved_style,
                    anchor_hue=eff_anchor_hue,
                )
                c_path = Path(args["contract_path"])
                c_path.parent.mkdir(parents=True, exist_ok=True)
                c_path.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")
                out = {
                    "out_pptx": str(out_p.resolve()),
                    "contract": str(c_path.resolve()),
                    "anchor_deck": plan["anchor_deck"]["name"],
                    "anchor_domain": plan.get("anchor_domain"),
                    "anchor_fit_score": plan.get("anchor_fit_score"),
                    "anchor_fit_note": plan.get("anchor_fit_note"),
                    "resolved_style": resolved_style,
                    "slide_count": contract["slide_count"],
                }
            elif name == "openppt_rewrite":
                from .rewriter import rewrite_deck_in_place

                out = rewrite_deck_in_place(args["pptx_path"], args["rewrite_spec"], args["output_path"])
            elif name == "openppt_recolor":
                from .assembler import recolor_pptx_full_stack

                out = recolor_pptx_full_stack(
                    args["pptx_path"],
                    args["output_path"],
                    to_style=args["to_style"],
                    from_band=args.get("from_band", "blue"),
                )
            elif name == "openppt_component_list":
                from .components.registry import list_components

                items = list_components(category=args.get("category"), mode=args.get("mode"))
                out = [
                    {
                        "component_id": item["component_id"],
                        "category": item["category"],
                        "name": item.get("name", ""),
                        "description": item.get("description", ""),
                        **({"mode": item["mode"]} if "mode" in item else {"supported_modes": item.get("supported_modes", [])}),
                    }
                    for item in items
                ]
            elif name == "openppt_component_schema":
                from .components.registry import get_component_schema

                out = get_component_schema(args["component_id"])
            elif name == "openppt_component_render":
                from .components.registry import render_visual_component

                out_p = Path(args["output_path"])
                png_bytes = render_visual_component(
                    args["component_id"],
                    args.get("props") or {},
                    style=args.get("style", "auto"),
                    mode=args.get("mode", "flagship_3d"),
                    out_path=out_p,
                    size=(int(args.get("width", 1600)), int(args.get("height", 1000))),
                )
                out = {"component_id": args["component_id"], "out_png": str(out_p.resolve()), "bytes": len(png_bytes)}
            elif name == "openppt_validate_spec":
                from .rewriter import validate_and_autofix_rewrite_spec

                contract_obj = json.loads(Path(args["contract_path"]).read_text(encoding="utf-8"))
                raw_spec = args["rewrite_spec"]
                spec_obj = json.loads(Path(raw_spec).read_text(encoding="utf-8")) if isinstance(raw_spec, str) else dict(raw_spec)
                cleaned, report = validate_and_autofix_rewrite_spec(
                    contract_obj,
                    spec_obj,
                    mode=args.get("mode", "flagship_3d"),
                    autofix=bool(args.get("autofix", True)),
                )
                if args.get("output_spec_path"):
                    sp_out = Path(args["output_spec_path"])
                    sp_out.parent.mkdir(parents=True, exist_ok=True)
                    sp_out.write_text(json.dumps(cleaned, ensure_ascii=False, indent=2), encoding="utf-8")
                    report["out_spec"] = str(sp_out.resolve())
                out = report
            elif name == "openppt_catalog_search":
                out = catalog_search(args)
            elif name == "openppt_register_template":
                from .control import register_custom_template

                out = register_custom_template(
                    args["pptx_path"], name=args.get("name"), mode=args.get("mode", "auto"),
                    color_family=args.get("color_family", "auto"), keep_branding=args.get("keep_branding", True),
                    cache_dir=args.get("cache_dir"),
                )
            elif name == "openppt_inspect_template":
                from .control import inspect_template_deck

                out = inspect_template_deck(
                    args["deck_id_or_path"], keep_branding=args.get("keep_branding", True), cache_dir=args.get("cache_dir"),
                )
                if args.get("contract_out"):
                    write_json(args["contract_out"], out["contract"])
                if args.get("recipe_out"):
                    write_json(args["recipe_out"], out["recipe_1to1"])
            elif name == "openppt_plan_recipe":
                from .control import draft_controllable_recipe

                out = draft_controllable_recipe(
                    args["topic"], mode=args.get("mode", "flagship_3d"), style=args.get("style", "auto"),
                    scenes=args.get("scenes"), chapters=args.get("chapters"), anchor_ref=args.get("anchor_ref"),
                    candidates_per_slide=args.get("candidates_per_slide", 4), cache_dir=args.get("cache_dir"),
                )
                if args.get("output_recipe_path"):
                    write_json(args["output_recipe_path"], out)
            elif name == "openppt_compose_recipe":
                from .control import compose_from_controllable_recipe

                out = compose_from_controllable_recipe(
                    args["recipe"], args["output_path"], contract_out=args.get("contract_path"), cache_dir=args.get("cache_dir"),
                )
                if out["contract_out"]:
                    out.pop("contract")
            elif name == "openppt_swap_slide":
                from .control import swap_deck_slide

                out = swap_deck_slide(
                    args["pptx_path"], args["slide_number"], args["new_slide_ref"],
                    out_pptx=args.get("output_path"), contract_out=args.get("contract_path"),
                    mode=args.get("mode", "auto"), style=args.get("style", "auto"),
                    chapters=args.get("chapters"), cache_dir=args.get("cache_dir"),
                )
            elif name == "openppt_studio_get_session":
                from . import control

                out = control.load_studio_session(
                    args.get("session_id", "active"),
                    include_pptx=bool(args.get("include_pptx", False)),
                    cache_dir=args.get("cache_dir"),
                )
            elif name == "openppt_studio_progress":
                from .control.agent_bridge import report_studio_progress

                out = report_studio_progress(
                    args.get("session_id", "active"), message=args["message"], actor=args.get("actor", "Agent"),
                    page=args.get("page"), x=args.get("x"), y=args.get("y"), cache_dir=args.get("cache_dir"),
                )
            elif name == "openppt_studio_pull_requests":
                from . import control

                out = control.pull_agent_inbox(args.get("session_id", "active"), cache_dir=args.get("cache_dir"))
            elif name == "openppt_studio_push_state":
                from . import control

                out = control.push_agent_state(
                    args.get("session_id", "active"),
                    pptx_path=args.get("pptx_path"),
                    recipe=args.get("recipe"),
                    slot_overrides=args.get("slot_overrides"),
                    actor=args.get("actor") or "openppt-mcp-agent",
                    message=str(args.get("message") or "MCP Agent 已推送更新到画布"),
                    complete_request_id=args.get("complete_request_id"),
                    cache_dir=args.get("cache_dir"),
                )
            elif name == "openppt_studio_complete_request":
                from . import control

                out = control.complete_agent_request(
                    args.get("session_id", "active"),
                    args["request_id"],
                    status=str(args.get("status") or "completed"),
                    reply=str(args.get("reply") or "MCP Agent 已完成画布任务"),
                    pptx_path=args.get("pptx_path"),
                    recipe=args.get("recipe"),
                    slot_overrides=args.get("slot_overrides"),
                    actor=args.get("actor") or "openppt-mcp-agent",
                    cache_dir=args.get("cache_dir"),
                )
            else:
                return {"jsonrpc": "2.0", "id": req_id, "error": {"code": -32601, "message": f"Unknown tool: {name}"}}
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {"content": [{"type": "text", "text": json.dumps(out, ensure_ascii=False)}]},
            }
        except Exception as exc:
            return {
                "jsonrpc": "2.0",
                "id": req_id,
                "result": {"isError": True, "content": [{"type": "text", "text": str(exc)}]},
            }
    return {"jsonrpc": "2.0", "id": req_id, "error": {"code": -32601, "message": f"Unsupported method: {method}"}}


def serve_stdio() -> int:
    for line in sys.stdin:
        raw = line.strip()
        if not raw:
            continue
        req = json.loads(raw)
        resp = handle_rpc_request(req)
        if resp is not None:
            sys.stdout.write(json.dumps(resp, ensure_ascii=False) + "\n")
            sys.stdout.flush()
    return 0

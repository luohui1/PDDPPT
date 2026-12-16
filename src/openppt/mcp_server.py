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
                        "description": "Audit a compiled .pptx deck for leaks, contrast, overflow, and OOXML integrity.",
                        "inputSchema": {
                            "type": "object",
                            "properties": {"pptx_path": {"type": "string"}},
                            "required": ["pptx_path"],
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
                pkg = Package(Path(args["pptx_path"]).read_bytes())
                _, out = audit_and_repair_package(pkg, get_palette(None), auto_repair=False)
            elif name == "openppt_assemble":
                from .assembler import auto_build_harmonize_spec, compose_pure_ooxml, harmonize_assembled_shell
                from .rewriter import extract_slot_contract
                from .scene_bank import (
                    materialize_flagship_plan,
                    materialize_scientific_plan,
                    plan_flagship_deck,
                    plan_scientific_deck,
                )

                mode = args.get("mode", "flagship_3d")
                style = args.get("style", "auto")
                scenes = args.get("scenes")
                chapters = args.get("chapters")
                out_p = Path(args["output_path"])
                if mode == "flagship_3d":
                    plan = plan_flagship_deck(args["topic"], style=style, scenes=scenes)
                    recipe = materialize_flagship_plan(plan)
                else:
                    pal = "nsfc_navy" if style == "auto" else style
                    plan = plan_scientific_deck(args["topic"], palette=pal, scenes=scenes)
                    recipe = materialize_scientific_plan(plan)
                compose_pure_ooxml(recipe, out_p)
                h_spec = auto_build_harmonize_spec(out_p, recipe["sequence"], chapters=chapters, mode=mode)
                harmonize_assembled_shell(out_p, out_p, h_spec)
                contract = extract_slot_contract(out_p, out_json=args["contract_path"])
                out = {
                    "out_pptx": str(out_p.resolve()),
                    "contract": str(Path(args["contract_path"]).resolve()),
                    "anchor_deck": plan["anchor_deck"]["name"],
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

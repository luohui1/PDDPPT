"""CLI entry point for OpenPPT."""
from __future__ import annotations

import argparse
import inspect
import json
import os
import re
from pathlib import Path
import sys
import time as _time
from typing import Any
import zipfile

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
from .critic.quality_scorer import delivery_verdict, score_presentation
from .critic.renderer import render_pptx_to_pngs
from .critic.visual_qa import analyze_rendered_slides
from .distiller import run_distillation
from .engines.composer import build_deck
from lxml import etree as ET

from .errors import OpenPPTError, VaultError
from .ir import CHART_TYPES_ALL, OpenPPTBrief
from .mcp_server import serve_stdio
from .ooxml.package import Package
from .outline import (
    GENRES,
    OutlineError,
    annotate_spec_template,
    check_deck_against_outline,
    check_outline,
    check_scaffold,
    embed_outline,
    load_outline,
    map_pages_to_slides,
    outline_plan_args,
    outline_skeleton,
    outline_widget_hints,
    summarize_issues,
)
from .palette_design import (
    SCHEME_VARIANTS,
    apply_designer_palette,
    designer_contract_block,
    designer_style_name,
    designer_tokens,
    generate_scheme,
    list_palettes,
    render_palette_strip,
    resolve_designer_palette,
    suggest_palettes,
)
from .palettes import (
    PALETTES,
    UnknownPaletteError,
    apply_eva_system_to_theme_xml,
    check_palette_name,
    extract_pptx_dominant_brand_hex,
    generate_eva_pptx_system,
    get_palette,
)
from .privacy import audit_pptx_privacy, sanitize_pptx_file, sanitize_vault_directory
from .rewriter import audit_faithful_pptx, build_spec_template, extract_slot_contract, rewrite_deck_in_place
from .rewriter.semantic_autobinder import check_brief_archetypes, resolve_recolor_from_band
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
from .scene_bank.cool_bank import load_cool_bank
from .scene_bank.diversity import record_plan_usage
from .scene_bank.scene_validator import (
    record_broken_template,
    NoEligibleSlideError,
    chapter_page_alternatives,
    mark_divider_continuations,
    record_template_geometry,
)
from .scene_bank.scientific_bank import build_or_load_scientific_bank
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
    if isinstance(raw, dict) and raw.get("palette"):
        _check_style_arg(str(raw["palette"]), str(raw.get("mode") or "scientific"))
    if not args.no_templates and isinstance(raw, dict) and len(raw.get("slides") or []) >= 3:
        # The template path refuses unknown archetypes; check first so the result does not depend on whether
        # templates are cached (otherwise the vector engine would silently turn them into cards).
        check_brief_archetypes(raw.get("slides"))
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


def _planned_dividers_fail_layout(plan: dict[str, Any], recipe: dict[str, Any], cache_dir: Path | None) -> bool:
    """Measure the downloaded anchor template; True when a planned chapter divider is really a content page.

    The verdicts are remembered (see ``record_template_geometry``), so planning again skips those pages and the
    anchor ranking knows whether this template has real dividers at all.
    """
    items = [
        s for s in plan.get("slides") or []
        if s.get("target_scene") == "section_divider" and str(s.get("source_role") or "anchor") in ("anchor", "anchor_adapt")
    ]
    rel = str((plan.get("anchor_deck") or {}).get("rel") or "")
    if not rel or not recipe.get("anchor_pptx"):
        return False
    try:
        # Every downloaded anchor is indexed once (dividers, items per page, real charts / tables), so later
        # plans rank its pages by what they really hold.
        verdicts = record_template_geometry(recipe["anchor_pptx"], rel, cache_root=cache_dir)
    except Exception:
        return False
    return any(verdicts.get(int(s.get("orig_p") or 0)) is False for s in items)


def _cmd_index_pages(args: argparse.Namespace) -> int:
    """Measure every locally cached template page once (dividers, parallel items, charts, tables)."""
    cache_dir = Path(args.cache_dir) if args.cache_dir else None
    jobs: list[tuple[str, Path]] = []
    if args.mode in ("flagship_3d", "all"):
        from .scene_bank.cool_bank import _resolve_ms_root, load_cool_manifest

        ms_root = _resolve_ms_root(cache_dir)
        vp_by_rel = {d.get("orig_rel"): d.get("vault_path") for d in load_cool_manifest(cache_dir).get("decks") or []}
        for d in load_cool_bank(cache_dir).get("decks") or []:
            vp = vp_by_rel.get(d.get("rel"))
            if vp and (ms_root / vp).is_file():
                jobs.append((str(d["rel"]), ms_root / vp))
    if args.mode in ("scientific", "all"):
        for d in build_or_load_scientific_bank(cache_dir).get("decks") or []:
            if d.get("path") and Path(d["path"]).is_file():
                jobs.append((str(d["rel"]), Path(d["path"])))
    done, failed = 0, []
    for rel, path in jobs[: args.limit or None]:
        try:
            record_template_geometry(path, rel, cache_root=cache_dir)
            done += 1
        except Exception as exc:  # one broken template must not stop the index
            failed.append({"rel": rel, "error": f"{type(exc).__name__}: {exc}"[:160]})
    print(json.dumps({"indexed": done, "failed": failed, "local_templates": len(jobs)}, ensure_ascii=False, indent=2))
    return 0


def _plan_with_measured_dividers(
    planner: Any,
    materializer: Any,
    topic: str,
    kwargs: dict[str, Any],
    cache_dir: Path | None,
    attempts: int = 3,
    *,
    include_unhealthy: bool = False,
    auto_anchor: bool = False,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Plan, download, and re-plan (at most ``attempts`` times) while a planned divider turns out to be a content
    page on the real template. Usage is recorded once, for the final plan only, so a rejected first pick does not
    penalise itself and cold/warm caches pick alike.

    Measuring the downloaded anchor also stores its health; when it is below ``HEALTH_FLOOR`` and the user named no
    template (``anchor_query``) nor passed ``include_unhealthy``, the deck is re-planned once (the planners skip
    measured unhealthy anchors).

    ``auto_anchor``: ``anchor_query`` is the engine's own pick from the anchor pool, not the user's. It is held to the
    same health / broken-package rules as an unnamed anchor, and when the planner cannot use it (no match, broken,
    unhealthy) the query is dropped and the planner picks by its own scoring."""
    plan: dict[str, Any] = {}
    recipe: dict[str, Any] = {}
    broken_left = 3  # poison templates (corrupt / truncated packages) skipped before giving up
    health_left = 0 if ((kwargs.get("anchor_query") and not auto_anchor) or include_unhealthy) else 1
    unmatched_noted = False
    tries = 0

    def _drop_auto(why: str) -> bool:
        nonlocal kwargs
        if not (auto_anchor and kwargs.get("anchor_query")):
            return False
        print(f"openppt: 自动选的母版用不了（{why}），改按评分选母版", file=sys.stderr)
        kwargs = {**kwargs, "anchor_query": None}
        return True

    while True:
        try:
            plan = planner(topic, **{**kwargs, "record_usage": False})
        except (ValueError, OpenPPTError) as exc:
            if _drop_auto(str(exc)[:120]):
                continue
            raise
        if auto_anchor and kwargs.get("anchor_query") and plan.get("anchor_query_unmatched"):
            _drop_auto("本机模板库里没有这套")
            continue
        named = bool(kwargs.get("anchor_query")) and not plan.get("anchor_query_unmatched") and not auto_anchor
        if plan.get("anchor_query_unmatched") and not unmatched_noted:
            # The query named no template, so the planner picked by score: health applies as if none was given.
            unmatched_noted = True
            if not include_unhealthy:
                health_left = max(health_left, 1)
            anchor0 = plan.get("anchor_deck") or {}
            print(
                f"openppt: --anchor-query「{plan['anchor_query_unmatched']}」没有匹配到任何模板，已按评分改用"
                f"「{anchor0.get('name') or anchor0.get('rel')}」；模板编号用 openppt templates suggest 或 openppt templates list 查",
                file=sys.stderr,
            )
        try:
            recipe = materializer(plan, cache_dir=cache_dir)
        except (VaultError, zipfile.BadZipFile, KeyError, ET.XMLSyntaxError) as exc:
            rel = str((plan.get("anchor_deck") or {}).get("rel") or "")
            corrupt = not isinstance(exc, VaultError) or getattr(exc, "code", "") == "VAULT_CORRUPT_ZIP"
            if not corrupt or broken_left <= 0 or not rel or named:
                if _drop_auto(f"{type(exc).__name__}"):
                    continue
                raise  # a network failure is no verdict on the template; a named template is the user's pick
            # Remember the broken package; the next plan picks another anchor.
            record_broken_template(rel, f"{type(exc).__name__}: {exc}", cache_root=cache_dir)
            broken_left -= 1
            _drop_auto("模板包打不开")
            continue
        tries += 1
        rel_cur = str((plan.get("anchor_deck") or {}).get("rel") or "")
        anc_file = Path(str(recipe.get("anchor_pptx") or "")) if recipe.get("anchor_pptx") else None
        had_geo_before = False
        if rel_cur and anc_file is not None and anc_file.is_file():
            try:
                from .scene_bank.scene_validator import _GEOMETRY_RULE_VERSION, _load_geometry_store

                st_entry = _load_geometry_store(cache_dir).get(rel_cur)
                had_geo_before = isinstance(st_entry, dict) and st_entry.get("v") == _GEOMETRY_RULE_VERSION and isinstance(st_entry.get("pages"), dict)
            except Exception:
                had_geo_before = True
        dividers_bad = _planned_dividers_fail_layout(plan, recipe, cache_dir)  # also records the anchor's health
        if health_left > 0:
            anchor = plan.get("anchor_deck") or {}
            h = _anchor_health(str(anchor.get("rel") or ""), cache_dir)
            if h is not None and float(h["score"]) < _health_floor():
                why = "；".join(str(r) for r in (h.get("reasons") or [])[:3])
                print(
                    f"openppt: 母版「{anchor.get('name') or anchor.get('rel')}」实测健康分 {float(h['score']):.0f}"
                    f"（低于 {_health_floor():g}）{('：' + why) if why else ''}；换一套重新规划",
                    file=sys.stderr,
                )
                # Dropping the pool's own pick keeps the one health re-plan for the planner's scored choice.
                if not _drop_auto("健康分低"):
                    health_left -= 1
                continue
        if not dividers_bad and tries == 1 and rel_cur and anc_file is not None and anc_file.is_file() and not had_geo_before:
            # Cold download just indexed exact page facts (`idx_items`, `idx_photos`, `idx_charts`, `table_dims`);
            # re-plan once in memory on this exact anchor so page selection uses measured geometry instead of guesses.
            try:
                plan_re = planner(topic, **{**kwargs, "anchor_query": rel_cur, "record_usage": False})
                recipe_re = materializer(plan_re, cache_dir=cache_dir)
                plan, recipe = plan_re, recipe_re
            except Exception:
                pass
        if tries >= max(1, attempts) or not dividers_bad:
            break
    cat = (plan.get("anchor_deck") or {}).get("catalog") or {}
    if isinstance(cat, dict) and cat.get("verdict") == "淘汰":
        print(
            f"openppt: 母版「{(plan.get('anchor_deck') or {}).get('name')}」（{cat.get('code')}）在模板筛选中判为淘汰："
            f"{cat.get('reject_reason') or ''}；是点名或 --include-unhealthy 才会用到，不想用就去掉 --anchor-query 重跑",
            file=sys.stderr,
        )
    try:
        donors = [
            (str(ps.get("deck_name") or ""), int(ps.get("orig_p") or 0))
            for ps in plan.get("slides") or []
            if ps.get("source_role") == "donor"
        ]
        record_plan_usage(str((plan.get("anchor_deck") or {}).get("name") or ""), donors, cache_dir=cache_dir)
    except Exception:
        pass
    return plan, recipe


def _divider_gaps(plan: dict[str, Any]) -> list[dict[str, Any]]:
    return [
        g for g in ((plan.get("assembly_policy") or {}).get("scene_gaps") or [])
        if isinstance(g, dict) and g.get("scene") == "section_divider"
    ]


def _borrow_missing_dividers(
    planner: Any, materializer: Any, topic: str, kwargs: dict[str, Any], cache_dir: Path | None,
    plan: dict[str, Any], recipe: dict[str, Any],
) -> tuple[dict[str, Any], dict[str, Any], dict[str, Any] | None]:
    """The anchor has no real chapter divider and borrowing is off (``--max-donors 0``): the outline's divider pages
    would be dropped. Plan once more allowing one donor and keep that plan only when it borrows real same-colour
    dividers and nothing else (every other page the same anchor page as before). Returns (plan, recipe, info|None)."""
    gaps = _divider_gaps(plan)
    if not gaps or "max_donors" not in kwargs or int(kwargs.get("max_donors") or 0) > 0 or plan.get("custom_user_template"):
        return plan, recipe, None
    anchor = plan.get("anchor_deck") or {}
    rel = str(anchor.get("rel") or "")
    if not rel:
        return plan, recipe, None

    def _own_pages(p: dict[str, Any]) -> list[tuple[Any, Any]]:
        return [
            (s.get("target_scene"), s.get("orig_p")) for s in p.get("slides") or [] if s.get("target_scene") != "section_divider"
        ]

    try:
        plan2 = planner(topic, **{**kwargs, "max_donors": 1, "anchor_query": rel, "record_usage": False})
    except Exception:  # noqa: BLE001 - no second plan: the dropped pages are reported below
        return plan, recipe, None
    donors = [s for s in plan2.get("slides") or [] if s.get("source_role") == "donor"]
    if (
        str((plan2.get("anchor_deck") or {}).get("rel") or "") != rel or _divider_gaps(plan2) or not donors
        or any(s.get("target_scene") != "section_divider" for s in donors) or _own_pages(plan2) != _own_pages(plan)
    ):
        return plan, recipe, None
    try:
        recipe2 = materializer(plan2, cache_dir=cache_dir)
    except Exception:  # noqa: BLE001
        return plan, recipe, None
    src = sorted({f"{s.get('deck_name')} P{s.get('orig_p')}" for s in donors})
    return plan2, recipe2, {"borrowed": len(donors), "from": src}


def _dropped_pages_message(fit: dict[str, Any] | None, anchor_name: str) -> str | None:
    """A loud stop line when outline pages got no slide (assemble then exits non-zero)."""
    if not isinstance(fit, dict):
        return None
    pm = fit.get("page_map") or {}
    dropped = [int(k) for k, v in pm.items() if v is None and str(k).isdigit()]
    if not dropped:
        return None
    return (
        f"openppt: 停一下——大纲第 {'、'.join(str(k) for k in sorted(dropped))} 页在成品里没有幻灯片（母版「{anchor_name}」"
        "没有能用的这类页，比如没有章节过渡页，也借不到同色系的）。先处理再填 rewrite_spec：① 换一套有原生过渡页的模板"
        "（templates suggest 里 A 类）重新 assemble；② 加 --max-donors 1 允许借一张同色系过渡页；③ 不要这些页就从大纲里删掉再 "
        "assemble。直接往下做，成品会少这几页、score 会判 page_dropped"
    )


def _template_health_block(plan: dict[str, Any], is_custom_tpl: bool, cache_dir: Path | None) -> dict[str, Any]:
    """`template_health` of the assemble output: the anchor's measured health (score, reasons) or why there is none."""
    anchor = plan.get("anchor_deck") or {}
    name = str(anchor.get("name") or anchor.get("title") or anchor.get("rel") or "")
    if is_custom_tpl:
        return {"anchor": name, "score": None, "reasons": [], "source": "user_template"}
    cat = anchor.get("catalog") if isinstance(anchor.get("catalog"), dict) else None
    extra = {"catalog": cat} if cat else {}
    h = _anchor_health(str(anchor.get("rel") or ""), cache_dir)
    if h is None:
        return {"anchor": name, "score": None, "reasons": [], "source": "unmeasured", **extra}
    return {
        "anchor": name,
        "score": round(float(h["score"]), 1),
        "reasons": [str(r) for r in h.get("reasons") or []],
        "source": "measured",
        **extra,
    }


def _chapter_page_report(
    scenes: list[str] | None,
    plan: dict[str, Any],
    contract: dict[str, Any],
    spec_tpl: dict[str, Any],
    mode: str,
    is_custom_tpl: bool,
    cache_dir: Path | None,
) -> dict[str, Any]:
    """Requested vs placed TOC / chapter-divider pages, TOC item notes, and a warning when some are missing."""
    placed = {
        sc: sum(1 for x in contract.get("slide_scenes") or [] if str(x.get("target_scene")) == sc)
        for sc in ("toc", "section_divider")
    }
    if scenes:
        asked = {sc: sum(1 for x in scenes if x == sc) for sc in ("toc", "section_divider")}
    else:  # default scene list: requested = placed + the planner's gaps
        gaps = ((plan.get("assembly_policy") or {}).get("scene_gaps") or []) if isinstance(plan, dict) else []
        asked = {sc: placed[sc] + sum(1 for g in gaps if isinstance(g, dict) and g.get("scene") == sc) for sc in placed}
    out: dict[str, Any] = {"requested": asked, "placed": placed}
    toc_notes = {
        k: v["_toc"] for k, v in (spec_tpl.get("slides") or {}).items() if isinstance(v, dict) and v.get("_toc")
    }
    if toc_notes:
        out["toc"] = toc_notes
    missing = {sc: asked[sc] - placed[sc] for sc in asked if asked[sc] > placed[sc]}
    if not missing:
        return out
    anchor = str((plan.get("anchor_deck") or {}).get("name") or "")
    names = {"toc": "目录页", "section_divider": "章节过渡页"}
    what = "、".join(f"{names[sc]} {n} 张" for sc, n in missing.items())
    alt: list[str] = []
    if not is_custom_tpl:
        try:
            bank = load_cool_bank(cache_dir) if mode == "flagship_3d" else build_or_load_scientific_bank(cache_dir)
            mark_divider_continuations(bank, cache_dir)
            alt = [n for n in chapter_page_alternatives(bank, list(missing), mode) if n != anchor]
        except Exception:
            alt = []
    hint = f"可加 --anchor-query 换一个有这类页的母版，如：{'、'.join(alt[:3])}" if alt else "可换一个母版（--anchor-query）"
    out["missing"] = missing
    out["alternatives"] = alt
    out["warning"] = f"母版「{anchor}」没有真正的{'/'.join(names[sc] for sc in missing)}，已省略{what}（页数相应减少）。{hint}。"
    return out


# ---- outline closed loop ----------------------------------------------------------------------------------------

# Flags that would contradict the outline (it already fixes scenes, item / photo counts and chapters).
_OUTLINE_CONFLICTS = (
    ("--scenes", "scenes"),
    ("--counts", "counts"),
    ("--chapters", "chapters"),
    ("--photos", "photos"),
    ("--slides", "slides"),
)


def _issue_line(iss: dict[str, Any]) -> str:
    tag = "错误" if iss.get("level") == "error" else "警告"
    return f"  [{tag}] {iss.get('msg')}；{iss.get('fix')}"


def _csv_ints(raw: str | None) -> list[int | None] | None:
    """`0,0,3,,4` -> [0, 0, 3, None, 4] (blank / non-numeric = no preference)."""
    if not raw:
        return None
    return [int(x) if x.strip().isdigit() else None for x in str(raw).split(",")]


def _cmd_outline_new(args: argparse.Namespace) -> int:
    out_p = Path(args.output)
    if out_p.exists() and not args.force:
        print(f"openppt: {out_p} 已存在，没有覆盖（里面可能是填好的大纲）：换一个 -o 路径，或加 --force 覆盖", file=sys.stderr)
        return 1
    sk = outline_skeleton(args.genre, pages=args.pages, mode=args.mode, topic=args.topic)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    out_p.write_text(json.dumps(sk, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps({
        "outline": str(out_p.resolve()),
        "pages": len(sk["pages"]),
        "genre": sk.get("genre"),
        "mode": sk.get("mode"),
        "chapters": sk.get("chapters"),
        "next": f"逐页填写（title 写一句话结论、2–6 条 items、数据写 source、images 写图片路径），再运行 openppt outline check {out_p}",
    }, ensure_ascii=False, indent=2))
    return 0


def _cmd_outline_check(args: argparse.Namespace) -> int:
    outline = load_outline(args.outline)
    out = summarize_issues(check_outline(outline))
    out["plan"] = outline_plan_args(outline)
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0 if out["ok"] else 1


def _assemble_outline_inputs(args: argparse.Namespace) -> tuple[dict[str, Any], dict[str, Any]] | None:
    """Load and check `assemble --outline`; returns (outline, plan args), or None after printing why assembly must
    not start (conflicting flags or outline errors). Nothing is planned or downloaded before this passes."""
    clash = [flag for flag, attr in _OUTLINE_CONFLICTS if getattr(args, attr, None)]
    if clash:
        print(
            f"openppt: --outline 不能和 {'、'.join(clash)} 一起用：页型、要点数、图片数和章节都以大纲为准。"
            "删掉这些参数，要改就改大纲文件",
            file=sys.stderr,
        )
        return None
    outline = load_outline(args.outline)
    issues = check_outline(outline)
    errors = [i for i in issues if i.get("level") == "error"]
    warns = [i for i in issues if i.get("level") != "error"]
    if errors:
        print(f"openppt: 大纲有 {len(errors)} 个错误，没有组装。改好大纲（openppt outline check 通过）再运行：", file=sys.stderr)
        for iss in errors:
            print(_issue_line(iss), file=sys.stderr)
        return None
    if warns:
        print(f"openppt: 大纲有 {len(warns)} 个警告（继续组装）：", file=sys.stderr)
        for iss in warns:
            print(_issue_line(iss), file=sys.stderr)
    plan_args = outline_plan_args(outline)
    o_mode = str(outline.get("mode") or "").strip()
    if args.mode and o_mode and args.mode != o_mode:
        print(f"openppt: --mode {args.mode} 与大纲 mode「{o_mode}」不同，按大纲用 {o_mode}", file=sys.stderr)
    plan_args["mode"] = o_mode or args.mode or "flagship_3d"
    if args.topic and args.topic.strip() != plan_args["topic"]:
        print(f"openppt: --topic 与大纲 topic 不同，按大纲用「{plan_args['topic']}」", file=sys.stderr)
    return outline, plan_args


def _apply_outline_to_scaffold(
    outline: dict[str, Any],
    outline_path: str | Path,
    c_path: Path,
    st_path: Path,
) -> tuple[dict[str, Any], dict[str, Any], dict[str, Any]]:
    """After assembly (and any auto-swap): map outline pages to slides, check the template pages against the
    outline, write each page into its spec slide (`_outline`) and into contract["outline"].
    Returns (contract, spec_template, outline_fit)."""
    contract = json.loads(c_path.read_text(encoding="utf-8"))
    spec_tpl = json.loads(st_path.read_text(encoding="utf-8"))
    pages = outline.get("pages") if isinstance(outline.get("pages"), list) else []
    gaps = (contract.get("assembly_policy") or {}).get("scene_gaps") or []
    page_map = map_pages_to_slides(len(pages), gaps)
    # The scaffold was built before the outline was known: without chapter dividers it had no chapter per slide,
    # so content-page badges kept the template's numbers ('03', '04') and per-page chapter labels had no chapter.
    # Rebuild it from the contract with the outline embedded (numbering, badges and chapter labels follow the outline).
    embed_outline(contract, outline, page_map, outline_path)
    try:
        fresh = build_spec_template(contract)
        # Notes written onto the first scaffold (auto-swap results...) that a rebuild does not produce stay.
        for key, val in spec_tpl.items():
            fresh.setdefault(key, val)
        fresh_slides = fresh.get("slides") if isinstance(fresh.get("slides"), dict) else {}
        for s_key, old_slide in (spec_tpl.get("slides") or {}).items():
            if isinstance(old_slide, dict) and isinstance(fresh_slides.get(s_key), dict):
                for key, val in old_slide.items():
                    fresh_slides[s_key].setdefault(key, val)
        spec_tpl = fresh
    except Exception as exc:  # noqa: BLE001 - keep the first scaffold rather than fail the assembly
        print(f"openppt: 按大纲重建 spec 模板失败（{type(exc).__name__}: {str(exc)[:100]}），沿用组装时的版本", file=sys.stderr)
    issues = check_scaffold(outline, contract, spec_tpl, page_map)
    n_mapped = sum(1 for v in page_map.values() if v is not None)
    n_slides = len(contract.get("slides") or [])
    if n_mapped != n_slides:
        issues.insert(0, {
            "level": "warn",
            "page": None,
            "slide": None,
            "code": "page_count_mismatch",
            "msg": f"大纲 {len(pages)} 页（模板缺 {len(pages) - n_mapped} 页）应得 {n_mapped} 张幻灯片，组装结果是 {n_slides} 张",
            "fix": "页码对应可能错位：对照 outline_fit.page_map 和 scaffold_review 核对每页，必要时用大纲重新 assemble",
        })
    annotate_spec_template(spec_tpl, outline, page_map)
    embed_outline(contract, outline, page_map, outline_path)
    c_path.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")
    st_path.write_text(json.dumps(spec_tpl, ensure_ascii=False, indent=2), encoding="utf-8")
    fit = summarize_issues(issues)
    fit["page_map"] = {str(k): v for k, v in sorted(page_map.items())}
    return contract, spec_tpl, fit


def _outline_fit_line(fit: dict[str, Any]) -> str:
    if fit.get("errors") or fit.get("warnings"):
        return (
            f"openppt: 大纲对照：{fit.get('errors', 0)} 个错误、{fit.get('warnings', 0)} 个警告。"
            "先按 outline_fit.issues 的 fix 处理（swap-slide / 改大纲 / hide_slots / hide_pics），再填 rewrite_spec.json"
        )
    return "openppt: 大纲对照通过：每页模板都装得下大纲内容，按各页 _outline 填 rewrite_spec.json"


def _outline_block_for_check(
    contract: dict[str, Any] | None,
    explicit_path: str | None = None,
) -> tuple[dict[str, Any] | None, list[dict[str, Any]]]:
    """The outline a finished deck is checked against, plus notes.

    An explicit file (`score --outline`) wins; otherwise the outline file recorded at assemble time is re-read, so
    edits made after assembly (shorter titles, new numbers) count as long as the page count and page types are
    unchanged and the file still passes `check_outline`; otherwise the copy embedded in the contract (with an
    error note when the file was broken or restructured). The page -> slide map always comes from the contract."""
    embedded = contract.get("outline") if isinstance(contract, dict) and isinstance(contract.get("outline"), dict) else None
    src = explicit_path or (embedded or {}).get("path")
    fresh: dict[str, Any] | None = None
    if explicit_path:
        fresh = load_outline(explicit_path)
    elif src and Path(str(src)).is_file():
        try:
            fresh = load_outline(str(src))
        except (OutlineError, OSError, UnicodeDecodeError):
            fresh = None
    if fresh is None:
        return embedded, []
    n_pages = len(fresh["pages"]) if isinstance(fresh.get("pages"), list) else 0
    pm = (embedded or {}).get("page_map")
    notes: list[dict[str, Any]] = []
    if isinstance(pm, dict) and pm and len(pm) != n_pages:
        if not explicit_path:
            notes.append({
                "level": "warn", "page": None, "slide": None, "code": "outline_changed",
                "msg": f"大纲文件现在 {n_pages} 页，组装时是 {len(pm)} 页：按组装时的大纲检查",
                "fix": "增删页后要用大纲重新 assemble；只改文字、数据不用",
            })
            return embedded, notes
        notes.append({
            "level": "warn", "page": None, "slide": None, "code": "outline_changed",
            "msg": f"--outline 有 {n_pages} 页，组装时的大纲是 {len(pm)} 页：按第 N 页对第 N 张检查，可能错位",
            "fix": "用组装时的大纲检查，或用这份大纲重新 assemble",
        })
        pm = None
    # The re-read file is trusted only while it is still a valid outline with the same page types in the same
    # order: emptied titles / chapters would silence the checks, and swapped pages would be compared with the
    # wrong slides.
    errs = [i for i in check_outline(fresh) if i.get("level") == "error"]
    moved: list[int] = []
    if embedded is not None and pm:
        old_pages = embedded.get("pages") if isinstance(embedded.get("pages"), list) else []
        new_pages = fresh.get("pages") if isinstance(fresh.get("pages"), list) else []

        def _scene_of(p: Any) -> str:
            return str(p.get("scene") or "").strip() if isinstance(p, dict) else ""

        moved = [k for k, (a, b) in enumerate(zip(old_pages, new_pages), start=1) if _scene_of(a) != _scene_of(b)]
    if errs or moved:
        parts: list[str] = []
        if errs:
            parts.append(f"有 {len(errs)} 个错误（{'、'.join(sorted({str(e.get('code')) for e in errs}))}）")
        if moved:
            parts.append(f"第{'、'.join(str(k) for k in moved[:8])}页的页型和组装时不同")
        what = "，".join(parts)
        if embedded is not None and pm:
            notes.append({
                "level": "error", "page": None, "slide": None, "code": "outline_changed",
                "msg": f"大纲文件{what}：仍按组装时的大纲检查",
                "fix": "改好大纲（openppt outline check 通过）再检查；改了页型或页序要用大纲重新 assemble",
            })
            return embedded, notes
        notes.append({
            "level": "error", "page": None, "slide": None, "code": "outline_invalid",
            "msg": f"--outline 大纲{what}", "fix": "改好大纲（openppt outline check 通过）再检查",
        })
    holder: dict[str, Any] = {"mode": (contract or {}).get("mode")}
    embed_outline(holder, fresh, pm or {}, str(explicit_path or src))
    return holder["outline"], notes


def _cached_bank(mode: str, cache_dir: Path | None) -> dict[str, Any] | None:
    """The slide bank of ``mode`` when it is already on disk (never downloads or rescans), else None."""
    from .scene_bank.cool_bank import _resolve_ms_root
    from .scene_bank.scientific_bank import _resolve_hf_root

    if mode == "flagship_3d":
        path = Path(os.fspath(_resolve_ms_root(cache_dir))) / "catalog" / "cool_slide_bank_v11.json"
    else:
        path = Path(os.fspath(_resolve_hf_root(cache_dir))) / "scientific_slide_bank.json"
    try:
        data = json.loads(path.read_text(encoding="utf-8")) if path.is_file() else None
    except (OSError, ValueError):
        return None
    return data if isinstance(data, dict) else None


def _auto_anchor_pick(
    topic: str,
    mode: str,
    scenes: list[str] | None,
    photos: list[int | None] | None,
    outline: dict[str, Any] | None,
    cache_dir: Path | None,
) -> dict[str, Any] | None:
    """The anchor ``assemble`` uses when the user names none: the anchor pool's best class-A match for the topic
    and outline, rotated by the usage log (``anchor_pool.auto_anchor``). ``{"anchor_query": rel, "entry": record}``
    or None (no proven anchor fits: the planner picks by its own scoring). The pool's records go through the
    planner's own unnamed-anchor gates first (``anchor_pool.planner_gate_exclusions``), since the pick reaches the
    planner as ``anchor_query``, which those gates exempt. Never downloads anything and never fails the assembly; a
    missing pool or a failure is said on stderr."""
    try:
        from .scene_bank.anchor_pool import (
            auto_anchor,
            bank_anchor_query,
            load_anchor_pool,
            local_exclusions,
            plan_needs,
        )
        from .scene_bank.diversity import load_recent_usage

        pool = load_anchor_pool(mode)
        if not pool:
            print("openppt: 没有读到母版池数据（anchor_pool_v1.json），母版按评分选", file=sys.stderr)
            return None
        bank = _cached_bank(mode, cache_dir)
        queries = {r["code"]: (bank_anchor_query(r, bank) if bank else str(r.get("rel") or "")) for r in pool}
        present = [r for r in pool if queries.get(r["code"])]
        needs = plan_needs(topic, scenes=scenes, photos=photos, outline=outline)
        pick = auto_anchor(
            topic, mode, needs=needs, usage=load_recent_usage(cache_dir),
            exclude=local_exclusions(cache_dir, present), pool=present, bank=bank,
        )
    except Exception as exc:  # noqa: BLE001 - the pool is a preference, never a reason to fail assembly
        print(f"openppt: 母版池自动选择出错（{type(exc).__name__}: {str(exc)[:120]}），母版按评分选", file=sys.stderr)
        return None
    return {"anchor_query": queries[pick["code"]], "entry": pick} if pick else None


def _resolve_anchor_code(query: str | None, mode: str, cache_dir: Path | None) -> str | None:
    """``--anchor-query S049`` (a scientific vault code) -> the template's rel; anything else unchanged.

    The code is looked up in the anchor pool, the local bank and the vault manifest (so ``templates list`` codes
    outside the pool work too). A template the local bank does not hold yet (``templates suggest --no-preview``
    downloads nothing) is downloaded first, so the planner can match it instead of silently picking another deck.
    A code nobody knows, or a template that cannot be downloaded, stops the assembly with the reason."""
    from .scene_bank.anchor_pool import SCI_CODE_RE, bank_anchor_query, resolve_anchor_query

    q = str(query or "").strip()
    if mode != "scientific" or not SCI_CODE_RE.fullmatch(q):
        return query
    try:
        bank: dict[str, Any] | None = build_or_load_scientific_bank(cache_dir)  # the bank the planner will match on
    except Exception:  # noqa: BLE001
        bank = _cached_bank(mode, cache_dir)
    codes = {code: rel for m, rel, code in _cached_manifest_decks(cache_dir) if m == mode}
    rel = resolve_anchor_query(q, mode, bank, codes=codes)
    if not rel or rel == q:
        raise OpenPPTError(
            "ANCHOR_CODE_UNKNOWN",
            f"--anchor-query {q} 不是已知的科研模板编号；编号用 openppt templates suggest 或 openppt templates list 查",
        )
    if bank is not None and bank_anchor_query({"rel": rel}, bank):
        return rel
    from .scene_bank.scientific_bank import _resolve_hf_root
    from .vault.connectors import HFScientificVault

    root = Path(os.fspath(_resolve_hf_root(cache_dir)))
    local = root / Path(*[x for x in rel.replace("\\", "/").split("/") if x])
    if not (local.is_file() and local.stat().st_size > 0):
        print(f"openppt: 本机还没有 {q}（{Path(rel).name}），先下载", file=sys.stderr)
        try:
            HFScientificVault(cache_dir=root).fetch_file(rel, timeout=120)
        except Exception as exc:  # noqa: BLE001 - say why instead of planning on another deck
            raise OpenPPTError(
                "ANCHOR_DOWNLOAD_FAILED",
                f"--anchor-query {q} 的模板下载失败（{type(exc).__name__}: {str(exc)[:120]}）；联网后重试，或换一个编号",
            ) from exc
    return rel


def _anchor_choice_block(
    auto_pick: dict[str, Any] | None, plan: dict[str, Any], outline_path: str | None, topic: str, mode: str,
) -> dict[str, Any] | None:
    """``anchor_choice`` of the assemble report when the engine chose the anchor from the pool (None otherwise)."""
    if not auto_pick:
        return None
    rel = str((plan.get("anchor_deck") or {}).get("rel") or "").replace("\\", "/").lower()
    if rel != str(auto_pick["anchor_query"]).replace("\\", "/").lower():
        return None
    ent = auto_pick["entry"]
    src = f"--outline {outline_path}" if outline_path else f"--topic \"{topic}\" --mode {mode}"
    return {
        "auto": True,
        "code": ent.get("code"),
        "name": ent.get("name"),
        "class": ent.get("cls"),
        "why": ent.get("why"),
        "others": f"还有别的候选：openppt templates suggest {src} 看预览图，换就加 --anchor-query <code> 重新组装",
    }


_ACTIVE_CLOCKS: list["_StageClock"] = []


def _stop_clocks() -> None:
    """Silence every stage heartbeat (main() calls it when a command returns or raises)."""
    while _ACTIVE_CLOCKS:
        c = _ACTIVE_CLOCKS.pop()
        if c._stop is not None:
            c._stop.set()


class _StageClock:
    """Progress of a long command on stderr: one line when a stage starts / ends, and a heartbeat every `every`
    seconds inside a stage (template downloads can take minutes), so a caller with a timeout sees it is alive.
    `timing` holds the seconds per stage key for the JSON result."""

    def __init__(self, cmd: str, every: float = 30.0) -> None:
        self.cmd = cmd
        self.every = every
        self.t0 = _time.monotonic()
        self.timing: dict[str, float] = {}
        self._key: str | None = None
        self._label = ""
        self._ts = 0.0
        self._stop: Any = None
        _ACTIVE_CLOCKS.append(self)

    def begin(self, key: str, label: str) -> None:
        import threading

        self.end()
        self._key, self._label, self._ts = key, label, _time.monotonic()
        _progress(f"{self.cmd}：{label}…")
        stop = threading.Event()
        self._stop = stop
        t_start, lbl = self._ts, label

        def _beat() -> None:
            while not stop.wait(self.every):
                _progress(f"{self.cmd}：仍在{lbl}（这一步已用 {_time.monotonic() - t_start:.0f}s，总计 {_time.monotonic() - self.t0:.0f}s）")

        threading.Thread(target=_beat, daemon=True).start()

    def end(self) -> None:
        if self._key is None:
            return
        self._stop.set()
        self.timing[self._key] = round(_time.monotonic() - self._ts, 1)
        _progress(f"{self.cmd}：{self._label}完成（{self.timing[self._key]:.0f}s）")
        self._key = None

    def total(self) -> dict[str, float]:
        self.end()
        return {**self.timing, "total_s": round(_time.monotonic() - self.t0, 1)}


def _cmd_assemble(args: argparse.Namespace) -> int:
    clock = _StageClock("assemble")
    outline_obj: dict[str, Any] | None = None
    o_plan: dict[str, Any] | None = None
    if getattr(args, "outline", None):
        got = _assemble_outline_inputs(args)
        if got is None:
            return 1
        outline_obj, o_plan = got
        args.mode = o_plan["mode"]
        topic = str(o_plan["topic"])
        scenes = list(o_plan["scenes"])
        chapters = list(o_plan["chapters"]) if o_plan["chapters"] else None
    else:
        args.mode = args.mode or "flagship_3d"
        topic = args.topic
        scenes = [s.strip() for s in args.scenes.split(",") if s.strip()] if args.scenes else None
        chapters = [c.strip() for c in args.chapters.split(",") if c.strip()] if args.chapters else None
    cache_dir = Path(args.cache_dir) if args.cache_dir else None
    designer_pal = _designer_palette_from_args(args)  # validate colour options before any assembly work
    _check_style_arg(getattr(args, "style", None), getattr(args, "mode", None))

    if not getattr(args, "skip_fonts", False):
        clock.begin("fonts_s", "检查展示字体")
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
    # --counts 0,0,3,4,...: parallel items each requested page will carry (aligned with --scenes).
    # --photos 0,0,1,2,...: images each requested page will carry (prefer pages with that many photo slots).
    if o_plan is not None:
        scene_counts = list(o_plan["counts"])
        scene_photos = list(o_plan["photos"])
        w_hints = outline_widget_hints(outline_obj) if outline_obj is not None else {"charts": None, "tables": None, "item_counts": None}
        scene_charts = w_hints["charts"]
        scene_tables = w_hints["tables"]
        if w_hints["item_counts"] is not None:
            scene_counts = [
                c if c is not None else ic
                for c, ic in zip(scene_counts, w_hints["item_counts"])
            ]
    else:
        scene_counts = _csv_ints(getattr(args, "counts", None))
        scene_photos = _csv_ints(getattr(args, "photos", None))
        scene_charts = None
        scene_tables = None
    # No template named: take the topic's best proven class-A anchor from the pool, rotated by the usage log, so
    # repeated runs do not keep landing on the same deck. A named scientific code (S049) becomes its rel.
    anchor_query = getattr(args, "anchor_query", None)
    auto_pick: dict[str, Any] | None = None
    if not custom_tpl:
        if anchor_query:
            anchor_query = _resolve_anchor_code(anchor_query, args.mode, cache_dir)
        elif getattr(args, "variant", None) is None and str(getattr(args, "style", None) or "auto") == "auto":
            auto_pick = _auto_anchor_pick(topic, args.mode, scenes, scene_photos, outline_obj, cache_dir)
            if auto_pick:
                anchor_query = auto_pick["anchor_query"]
    clock.begin("plan_and_download_s", "选模板页并准备模板文件（本机没有的模板要先下载，可能要几分钟）")
    borrowed_div: dict[str, Any] | None = None
    if custom_tpl:
        tpl_kwargs: dict[str, Any] = {"slides": explicit_slides, "scenes": scenes}
        tpl_params = inspect.signature(plan_and_materialize_custom_template).parameters
        if scene_counts is not None and "scene_counts" in tpl_params:
            tpl_kwargs["scene_counts"] = scene_counts
        if scene_photos is not None and "scene_photos" in tpl_params:
            tpl_kwargs["scene_photos"] = scene_photos
        plan, recipe = plan_and_materialize_custom_template(custom_tpl, topic, **tpl_kwargs)
        eff_mode = str(plan.get("mode") or args.mode)
        if o_plan is not None:
            if "scene_counts" not in tpl_params or "scene_photos" not in tpl_params:
                print(
                    "openppt: --template 只按大纲页型选页，不按要点数 / 图片数；组装后按 outline_fit 的 "
                    "slots_* / photo_slots_* 提示 swap-slide 或隐藏多余位",
                    file=sys.stderr,
                )
            if eff_mode != o_plan["mode"]:
                print(f"openppt: --template 的模式按模板推断为 {eff_mode}（大纲 mode 是 {o_plan['mode']}）", file=sys.stderr)
    elif args.mode == "flagship_3d":
        flag_kwargs: dict[str, Any] = {
            "style": args.style,
            "scenes": scenes,
            "scene_counts": scene_counts,
            "anchor_query": anchor_query,
            "variant": getattr(args, "variant", None),
            "cache_dir": cache_dir,
        }
        flag_params = inspect.signature(plan_flagship_deck).parameters
        if "max_donors" in flag_params:
            flag_kwargs["max_donors"] = max_donors_int
        if getattr(args, "include_unhealthy", False) and "include_unhealthy" in flag_params:
            flag_kwargs["include_unhealthy"] = True
        if scene_photos is not None and "scene_photos" in flag_params:
            flag_kwargs["scene_photos"] = scene_photos
        if scene_charts is not None and "scene_charts" in flag_params:
            flag_kwargs["scene_charts"] = scene_charts
        if scene_tables is not None and "scene_tables" in flag_params:
            flag_kwargs["scene_tables"] = scene_tables
        plan, recipe = _plan_with_measured_dividers(
            plan_flagship_deck, materialize_flagship_plan, topic, flag_kwargs, cache_dir,
            include_unhealthy=bool(getattr(args, "include_unhealthy", False)), auto_anchor=auto_pick is not None,
        )
        plan, recipe, borrowed_div = _borrow_missing_dividers(
            plan_flagship_deck, materialize_flagship_plan, topic, flag_kwargs, cache_dir, plan, recipe,
        )
        eff_mode = "flagship_3d"
    else:
        sci_kwargs: dict[str, Any] = {
            "palette": args.style,
            "scenes": scenes,
            "scene_counts": scene_counts,
            "anchor_query": anchor_query,
            "variant": getattr(args, "variant", None),
            "cache_dir": cache_dir,
        }
        sci_params = inspect.signature(plan_scientific_deck).parameters
        if "max_donors" in sci_params:
            sci_kwargs["max_donors"] = max_donors_int
        if getattr(args, "include_unhealthy", False) and "include_unhealthy" in sci_params:
            sci_kwargs["include_unhealthy"] = True
        if scene_photos is not None and "scene_photos" in sci_params:
            sci_kwargs["scene_photos"] = scene_photos
        if scene_charts is not None and "scene_charts" in sci_params:
            sci_kwargs["scene_charts"] = scene_charts
        if scene_tables is not None and "scene_tables" in sci_params:
            sci_kwargs["scene_tables"] = scene_tables
        plan, recipe = _plan_with_measured_dividers(
            plan_scientific_deck, materialize_scientific_plan, topic, sci_kwargs, cache_dir,
            include_unhealthy=bool(getattr(args, "include_unhealthy", False)), auto_anchor=auto_pick is not None,
        )
        plan, recipe, borrowed_div = _borrow_missing_dividers(
            plan_scientific_deck, materialize_scientific_plan, topic, sci_kwargs, cache_dir, plan, recipe,
        )
        eff_mode = "scientific"

    is_custom_tpl = bool(plan.get("custom_user_template", False))
    out_p = Path(args.output)
    recipe["out_pptx"] = str(out_p)
    clock.begin("compose_s", f"拼装 {len(recipe.get('sequence') or [])} 页")
    comp_stats = compose_pure_ooxml(recipe, out_p)

    clock.begin("finish_s", "统一页眉底色、配色，提取槽位合同")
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
        designer_pal is None
        and not is_custom_tpl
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

    pal_stats = None
    pal_stage = "light"
    palette_style = resolved_style
    if designer_pal is not None:
        # Explicit colour scheme: re-colour keeping the template's own colour relationships (theme slots included).
        # ``resolved_style`` stays the template's colour family so vault look-ups (swap / repair) keep working.
        pal_stats = apply_designer_palette(out_p, out_p, designer_pal)
        pal_stage = _deck_stage(eff_mode, anchor_fam)
        palette_style = designer_style_name(designer_pal, pal_stage)

    if not is_custom_tpl:
        # Empty / broken picture placeholders become clean replaceable image slots (after any re-colouring).
        materialize_picture_placeholders_in_pptx(out_p)
    contract = extract_slot_contract(out_p)
    contract["topic"] = topic
    contract["mode"] = eff_mode
    contract["custom_user_template"] = is_custom_tpl
    contract["resolved_style"] = resolved_style
    contract["font_profile"] = plan.get("font_profile")
    contract["anchor_deck"] = plan.get("anchor_deck")
    if pal_stats is not None:
        contract["palette_style"] = palette_style
        contract["designer_palette"] = designer_contract_block(pal_stats, pal_stage)
    contract["assembly_policy"] = plan.get("assembly_policy") or {
        "max_donors": 0 if is_custom_tpl else max_donors_int,
        "anchor_only": True if is_custom_tpl else max_donors_int <= 0,
    }
    if chapters:
        contract["chapters"] = chapters
    n_div_asked = sum(1 for sc in (scenes or []) if sc == "section_divider")
    if chapters or n_div_asked:
        contract["chapter_count"] = len(chapters) if chapters else n_div_asked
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
    eff_anchor_hue = None if (recol_stats is not None or pal_stats is not None) else (hue_stats or {}).get("anchor_hue")
    contract["visual_prompts"] = compile_visual_constraints(
        contract,
        topic=topic,
        mode=eff_mode,
        style=palette_style,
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
        clock.begin("auto_repair_s", "核对每页版式，不合格的页自动换页")
        # Table/chart evidence and measured layout ("layout": header-bar title, small type, framed photos) are
        # repaired automatically; text volume is assembly-time placeholder text, so it only warns.
        struct_issues = [
            iss for iss in verify_contract_scene_structures(contract)
            if iss.get("basis", "structure") in ("structure", "layout")
        ]
        for iss in struct_issues:
            bad_sl = int(iss["slide"])
            _progress(f"assemble：第 {bad_sl} 页版式不合格（{str(iss.get('reason') or '')[:40]}），自动换页")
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

    outline_fit: dict[str, Any] | None = None
    if outline_obj is not None:
        clock.begin("outline_s", "对照大纲检查底稿")
        # After every auto-swap, so the contract / spec template on disk are final: check them against the
        # outline, annotate each spec slide with its outline page and embed the outline in the contract.
        contract, spec_tpl, outline_fit = _apply_outline_to_scaffold(outline_obj, args.outline, c_path, st_path)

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
        "assembly_policy": contract.get("assembly_policy"),
        "palette": (
            {k: v for k, v in contract["designer_palette"].items() if k != "analysis"}
            if contract.get("designer_palette")
            else None
        ),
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

    chapter_pages = _chapter_page_report(scenes, plan, contract, spec_tpl, eff_mode, is_custom_tpl, cache_dir)
    if chapter_pages.get("warning"):
        print(f"openppt: {chapter_pages['warning']}", file=sys.stderr)

    charts_total = sum(len(sl.get("charts", [])) for sl in contract["slides"])
    tables_total = sum(len(sl.get("tables", [])) for sl in contract["slides"])
    photos_total = sum(
        1
        for sl in contract["slides"]
        for pic in sl.get("replaceable_pics", [])
        if pic.get("role") == "content_photo"
    )
    report: dict[str, Any] = {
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
        "chapter_pages": chapter_pages,
        "scaffold_review": scaffold_review,
        "compose": comp_stats,
        "harmonize": harm_stats,
        "hue_align": hue_stats,
        "recolor": recol_stats,
        "designer_palette": (
            {k: v for k, v in pal_stats.items() if k not in ("theme_changes", "analysis")} if pal_stats else None
        ),
    }
    report["template_health"] = _template_health_block(plan, is_custom_tpl, cache_dir)
    choice = _anchor_choice_block(auto_pick, plan, getattr(args, "outline", None), topic, eff_mode)
    if choice is not None:
        report["anchor_choice"] = choice
    if plan.get("anchor_query_unmatched") and not auto_pick:
        # The named template was not found: the planner chose by score. Say it where the agent reads, not only stderr.
        report["anchor_query_unmatched"] = {
            "query": str(getattr(args, "anchor_query", None) or plan["anchor_query_unmatched"]),
            "used_instead": str((plan.get("anchor_deck") or {}).get("name") or (plan.get("anchor_deck") or {}).get("rel") or ""),
            "fix": "编号用 openppt templates suggest / templates list 查，换成存在的编号重新 assemble",
        }
    if outline_fit is not None:
        report["outline"] = str(Path(args.outline).resolve())
        report["outline_fit"] = outline_fit
    if borrowed_div:
        report["borrowed_dividers"] = borrowed_div
    dropped_msg = _dropped_pages_message(outline_fit, str(anchor_deck_name or ""))
    if dropped_msg:
        report["pages_dropped"] = {
            "pages": sorted(int(k) for k, v in (outline_fit or {}).get("page_map", {}).items() if v is None and str(k).isdigit()),
            "msg": dropped_msg.removeprefix("openppt: "),
            "exit_code": ASSEMBLE_PAGES_DROPPED_EXIT,
        }
    # Seconds per stage (plan_and_download_s includes fetching a template that was not cached yet).
    report["timing"] = clock.total()
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if borrowed_div:
        print(
            f"openppt: 母版没有章节过渡页：已借用同色系模板的真过渡页 {borrowed_div['borrowed']} 张（{'、'.join(borrowed_div['from'])}），"
            "其余页仍全部来自母版",
            file=sys.stderr,
        )
    if choice is not None:
        print(
            f"openppt: 没指定母版，按主题从验证过的模板里选了 {choice['code']}「{choice['name']}」（{choice['class']} 类）。"
            + choice["others"],
            file=sys.stderr,
        )
    th = report["template_health"]
    if th.get("score") is not None and float(th["score"]) < _health_floor():
        why = "；".join(str(r) for r in (th.get("reasons") or [])[:3])
        print(
            f"openppt: 母版「{th['anchor']}」健康分 {float(th['score']):.0f}，低于 {_health_floor():g}"
            f"{('：' + why) if why else ''}。按 template_health.reasons 逐页检查，必要时 swap-slide 或换模板",
            file=sys.stderr,
        )
    if outline_fit is not None:
        print(_outline_fit_line(outline_fit), file=sys.stderr)
    if dropped_msg:
        print(dropped_msg, file=sys.stderr)
        return ASSEMBLE_PAGES_DROPPED_EXIT
    return 0


# assemble exit code when outline pages got no slide (files are still written for inspection)
ASSEMBLE_PAGES_DROPPED_EXIT = 3


def compute_delivery_status(
    res: dict[str, Any],
    *,
    render_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Delivery verdict of a rewrite / score / audit result: `blocked` (hard issues, each with slide and fix in
    `hard_list`), `visual_review_required`, `below_quality_gate`, `visual_unverified`, or `deliverable`.

    Thin wrapper of `critic.quality_scorer.delivery_verdict`, the one judgement all three commands share.
    """
    return delivery_verdict(res, render_dir=render_dir)


def _note_render_error(status: dict[str, Any], err: dict[str, str]) -> None:
    """A render that failed leaves the deck visually unverified: the verdict says why and what to do next (for flagged
    pages too: with no PNGs, the review items are judged from the audit's evidence)."""
    status["render_error"] = err
    if status.get("state") == "visual_review_required":
        # No render PNGs exist: the review items must be judged from the audit's own evidence.
        judge = (
            "没有渲染图可看：review_list 里写了槽位/spec 键的条目（字号、图表）照 fix 直接改；其余逐条读 blocking_reasons 对应页在 audit 里的明细（layout_warnings / contrast_issues 里的 "
            "text、fg、bg、ratio、detail）。能确定看不清的，按明细改字色（rewrite_spec 写 {\"t\": \"…\", \"col\": \"RRGGBB\"}）"
            "或 swap-slide 后重跑；剩下的是估计值或模板本身的设计，硬问题已清零就照样交付，并告诉用户成品没经过渲染核验，"
            f"请用户自己看一眼第 {'、'.join(str(s) for s in (status.get('flagged_slides') or [])[:12])} 页"
        )
        if err.get("code") == "RENDERER_UNAVAILABLE":
            status["next_step"] = "本机没有可用的渲染器（PowerPoint 或 LibreOffice），" + judge
        else:
            status["next_step"] = (
                f"渲染失败（{err.get('code')}：{err.get('message')}）：关掉正在打开这个文件的 PowerPoint 后带 --render-dir "
                "重跑一次（渲染不要并发）；仍失败就按没有渲染器处理：" + judge
            )
        return
    if status.get("state") != "visual_unverified":
        return
    if err.get("code") == "RENDERER_UNAVAILABLE":
        status["next_step"] = (
            "本机没有可用的渲染器（PowerPoint 或 LibreOffice），做不了渲染核验。硬问题已清零：能装渲染器就装上后带 "
            "--render-dir 重跑；装不了就交付，并告诉用户成品没经过渲染核验"
        )
    else:
        status["next_step"] = (
            f"渲染失败（{err.get('code')}：{err.get('message')}）：关掉正在打开这个文件的 PowerPoint 后带 --render-dir "
            "重跑一次（渲染不要并发）；仍失败就按没有渲染器处理：交付并告诉用户成品没经过渲染核验"
        )


# Exit codes: ONE contract for every command. rewrite / score / audit derive the code from
# delivery_status.state alone, so the same deck gives the same code from all three, and the process exit code always
# equals the JSON's delivery_status.exit_code. (A caller that runs us through `pwsh -Command "..."` sees every
# non-zero code as 1: that is PowerShell; read delivery_status.exit_code, or `$LASTEXITCODE` inside the same command.)
EXIT_FAILED = 1   # the command could not run: missing / broken input, unknown name (message on stderr)
EXIT_HARD = 2     # blocked: hard issues (hard_list)
EXIT_STRICT = 3   # --strict-delivery and not deliverable; swap-slide: no eligible page (deck unchanged)
EXIT_GATE = 4     # below_quality_gate: nothing flagged, quality score below the gate (--min-score, default 8.0)
EXIT_BLOCKED = 5  # visual_review_required: flagged pages (review_list)
EXIT_CODES_HELP = (
    "exit codes (every command): 0 ok / deliverable (also visual_unverified unless --strict-delivery); "
    "1 command failed (bad or missing input, see stderr); 2 blocked: hard issues; "
    "3 --strict-delivery and not deliverable, or swap-slide found no eligible page; "
    "4 below_quality_gate; 5 visual_review_required. rewrite / score / audit print the same code as "
    "delivery_status.exit_code (`pwsh -Command` shows any non-zero code as 1: trust the JSON)."
)
_STATE_EXIT = {
    "blocked": EXIT_HARD,
    "below_quality_gate": EXIT_GATE,
    "visual_review_required": EXIT_BLOCKED,
    "visual_unverified": 0,
    "deliverable": 0,
}
_EXIT_MEANING = {
    0: "可以交付（visual_unverified 时还没渲染核验）",
    EXIT_HARD: "blocked：有硬问题，按 hard_list 修",
    EXIT_STRICT: "--strict-delivery：没到 deliverable",
    EXIT_GATE: "below_quality_gate：质量分低于门槛，按 quality_score.repair_actions 修",
    EXIT_BLOCKED: "visual_review_required：有要改的页，按 review_list 修",
}


def _delivery_exit_code(status: dict[str, Any], *, strict: bool = False) -> int:
    """The exit code of a delivery verdict (see `EXIT_CODES_HELP`): a function of ``status["state"]`` only, plus
    3 for ``--strict-delivery`` when the deck is not deliverable (blocked stays 2)."""
    state = str(status.get("state") or "")
    rc = _STATE_EXIT.get(state, EXIT_BLOCKED)
    if strict and state not in ("deliverable", "blocked"):
        return EXIT_STRICT
    return rc


def _stamp_exit_code(status: dict[str, Any], rc: int) -> None:
    """Write the code into delivery_status and, when non-zero, say it on stderr too (a shell may collapse it to 1)."""
    status["exit_code"] = rc
    status["exit_meaning"] = _EXIT_MEANING.get(rc, "")
    if rc:
        print(
            f"openppt: 退出码 {rc}（{status['exit_meaning']}）；与 JSON 里 delivery_status.exit_code 相同。"
            "用 pwsh -Command 调用时进程退出码会显示成 1，以 JSON 为准",
            file=sys.stderr,
        )


def _apply_outline_gate(q: dict[str, Any], o_issues: list[dict[str, Any]], gate: float) -> None:
    """An outline mismatch fails the quality gate the same way in `rewrite` and `score`: pass_gate False, a tier
    label that says why, and one repair action per error."""
    errors = [i for i in o_issues if isinstance(i, dict) and i.get("level") == "error"]
    if not errors or not isinstance(q, dict):
        return
    q["pass_gate"] = False
    try:
        score, thr = float(q.get("score") or 0.0), float(q.get("gate_threshold") or gate)
    except (TypeError, ValueError):
        score, thr = 0.0, gate
    if score >= thr:
        q["tier_label"] = f"大纲对照未通过 | {len(errors)} 处与大纲不符，按 outline_check 修复后方可交付"
    actions = list(q.get("repair_actions") or [])
    for iss in errors:
        sl = iss.get("slide")
        act = (f"S{int(sl):02d}: " if sl is not None else "") + f"{iss.get('fix')}（{iss.get('msg')}）"
        if act not in actions:
            actions.append(act)
    q["repair_actions"] = actions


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
        elif loaded_contract is None:
            # The spec's own contract (a path, as spec_template.json writes it, or inline): the outline gate,
            # visual risks and scoring must see it whatever flags are given.
            c_ref = spec_obj.get("contract")
            if isinstance(c_ref, dict):
                loaded_contract = c_ref
            elif isinstance(c_ref, str) and Path(c_ref).is_file():
                try:
                    loaded_contract = json.loads(Path(c_ref).read_text(encoding="utf-8"))
                except Exception:
                    loaded_contract = None
        if skip_vv:
            spec_obj["allow_visual_warnings"] = True
        if emblem_arg:
            spec_obj["emblem"] = emblem_arg
            # --emblem is the spec's top-level "emblem": keep the spec file in step so a later `score --spec` (and the
            # next rewrite without the flag) judges template logos exactly the way this rewrite treated them.
            try:
                spec_file_obj = json.loads(Path(args.spec).read_text(encoding="utf-8"))
                if isinstance(spec_file_obj, dict) and spec_file_obj.get("emblem") != emblem_arg:
                    spec_file_obj["emblem"] = emblem_arg
                    Path(args.spec).write_text(json.dumps(spec_file_obj, ensure_ascii=False, indent=1), encoding="utf-8")
                    print(
                        f"openppt: --emblem {emblem_arg} 已写进 {args.spec} 顶层 \"emblem\"（score --spec 按同一设定判校徽）",
                        file=sys.stderr,
                    )
            except Exception:
                pass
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

    # per-step seconds on stderr and in the JSON (testers saw 10+ minute rewrites without knowing which step)
    rw_clock = _StageClock("rewrite")
    rw_clock.begin("rewrite_s", "改写文字、图表和图片")
    res = rewrite_deck_in_place(args.pptx, spec_input, args.output)
    rw_clock.begin("audit_s", "检查版面和大纲")
    out_pptx_p = Path(args.output)
    if not isinstance(res.get("audit"), dict):
        res["audit"] = {}
    try:
        spec_flags = spec_input if isinstance(spec_input, dict) else json.loads(Path(args.spec).read_text(encoding="utf-8"))
    except Exception:
        spec_flags = {}
    # The rewriter counted content-photo errors as hard only without this flag; the gate follows it.
    res["audit"]["visual_warnings_allowed"] = bool((spec_flags or {}).get("allow_visual_warnings", False))
    o_issues: list[dict[str, Any]] | None = None
    if out_pptx_p.is_file():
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

    if (
        out_pptx_p.is_file()
        and isinstance(res.get("audit"), dict)
        and isinstance(loaded_contract, dict)
        and isinstance(loaded_contract.get("outline"), dict)
    ):
        # Assembled from an outline: the finished deck must really show it (titles, TOC / divider chapters,
        # chart numbers, images). A mismatch blocks delivery as `outline_mismatch@Sxx`.
        spec_used: dict[str, Any] | None = spec_input if isinstance(spec_input, dict) else None
        if spec_used is None:
            try:
                spec_used = json.loads(Path(args.spec).read_text(encoding="utf-8"))
            except Exception:
                spec_used = None
        o_block, o_notes = _outline_block_for_check(loaded_contract)
        o_issues = o_notes + check_deck_against_outline(out_pptx_p, o_block or {}, spec=spec_used, contract=loaded_contract)
        res["outline_check"] = summarize_issues(o_issues)
        lw_out = list(res["audit"].get("layout_warnings") or [])
        for iss in o_issues:
            if iss.get("level") == "error" and iss.get("slide") is not None:
                lw_out.append({
                    "slide": int(iss["slide"]),
                    "type": "outline_mismatch",
                    "detail": str(iss.get("msg") or ""),
                    "fix": str(iss.get("fix") or ""),
                })
        res["audit"]["layout_warnings"] = lw_out

    render_dir = getattr(args, "render_dir", None)
    render_error: dict[str, str] | None = None
    if render_dir:
        rw_clock.begin("render_s", "用 PowerPoint 渲染每页（与其他进程共用 PowerPoint，可能要排队）")
        try:
            r_res = render_pptx_to_pngs(out_pptx_p, Path(render_dir))
        except Exception as exc:  # noqa: BLE001 - no renderer (or a failed export) must not hide the audit verdict
            if os.environ.get("OPENPPT_DEBUG"):
                raise
            render_error = {
                "code": str(getattr(exc, "code", "") or type(exc).__name__),
                "message": str(getattr(exc, "message", "") or exc)[:300],
            }
            res["render_error"] = render_error
            # Old PNGs in the directory belong to an earlier round: nothing below may read them as this deck's.
            render_dir = None
        else:
            slide_scenes_meta = loaded_contract.get("slide_scenes") if isinstance(loaded_contract, dict) else None
            res["render"] = r_res
            rw_clock.begin("visual_qa_s", "看渲染图")
            res["rendered_visual_qa"] = analyze_rendered_slides(render_dir, slide_scenes=slide_scenes_meta)

    min_gate = getattr(args, "min_score", None)
    eff_gate = float(min_gate) if min_gate is not None else 8.0
    rw_clock.begin("score_s", "评分")
    res["quality_score"] = score_presentation(
        out_pptx_p if out_pptx_p.is_file() else None,
        rewrite_result=res,
        contract=loaded_contract,
        render_dir=render_dir,
        mode=str((loaded_contract or {}).get("mode") or "flagship_3d"),
        min_pass_score=eff_gate,
        outline_issues=o_issues,
        spec=spec_flags or None,
    )
    if isinstance(res.get("outline_check"), dict):
        # Same verdict as `score`: an outline mismatch fails the gate (and `--min-score`).
        _apply_outline_gate(res["quality_score"], res["outline_check"].get("issues") or [], eff_gate)
    # After scoring, so a deck below the quality gate is never reported as deliverable.
    status = compute_delivery_status(res, render_dir=render_dir)
    if render_error is not None:
        _note_render_error(status, render_error)
    res["audit"]["hard_list"] = status["hard_list"]
    res["audit"]["hard_issues"] = status["hard_issues"]
    # --min-score is in the verdict already (a missed gate is the state below_quality_gate when nothing else is).
    rc = _delivery_exit_code(status, strict=bool(getattr(args, "strict_delivery", False)))
    _stamp_exit_code(status, rc)
    res["delivery_status"] = status
    res["timing"] = rw_clock.total()

    if args.report:
        rp = Path(args.report)
        rp.parent.mkdir(parents=True, exist_ok=True)
        rp.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return rc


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


def _designer_palette_from_args(args: argparse.Namespace):
    """``--color-scheme NAME`` (curated / seed key) or ``--seed-color #RRGGBB [--scheme-variant V]``; None = keep."""
    scheme = getattr(args, "color_scheme", None)
    seed = getattr(args, "seed_color", None)
    variant = getattr(args, "scheme_variant", None) or "tonal"
    if scheme and seed:
        raise SystemExit("--color-scheme 与 --seed-color 只能二选一：用现成配色写 --color-scheme，用品牌色生成写 --seed-color")
    try:
        if scheme:
            return resolve_designer_palette(scheme, variant)
        if seed:
            return generate_scheme(seed, variant)
    except ValueError as exc:
        raise SystemExit(_designer_error_line(exc)) from exc
    return None


def _designer_error_line(exc: Exception) -> str:
    """A designer-palette error; an unknown name also lists every curated key (never a silent fallback)."""
    msg = str(exc)
    if msg.startswith("未知配色 "):
        keys = [str(p.get("key")) for p in list_palettes() if p.get("key")]
        msg += f"。可用策展配色：{', '.join(keys)}"
    return msg


def _planner_style_names() -> list[str]:
    """Style names the planners accept besides palette names: template colour families and re-colour presets."""
    from .scene_bank import cool_bank, scientific_bank

    names: list[str] = list(ALL_RECOLOR_PRESETS)
    for mod, attr in (
        (cool_bank, "STYLE_LABELS_ZH"),
        (cool_bank, "_MAP_PALETTE_TO_STYLE"),
        (scientific_bank, "SCIENTIFIC_FONT_PROFILES"),
    ):
        names.extend(str(k) for k in (getattr(mod, attr, None) or {}))
    return names


def _check_style_arg(style: str | None, mode: str | None) -> None:
    """An unknown ``--style`` / ``--palette`` / brief ``palette`` is an error that lists the available names
    (``UnknownPaletteError``, printed as one line by ``main``) instead of silently falling back to a default."""
    check_palette_name(
        style,
        mode="flagship_3d" if mode == "flagship_3d" else "scientific",
        extra_names=_planner_style_names(),
    )


def _deck_stage(mode: str, color_family: str | None) -> str:
    if mode == "scientific":
        return "light"
    fam = str(color_family or "").lower()
    return "light" if fam in ("cobalt_light", "emerald_fresh") or fam.endswith(("_light", "_fresh")) else "dark"


_PALETTE_DESIGNER_FLAGS = ("list", "suggest", "name", "seed", "apply", "swatch")
_PALETTE_EVA_FLAGS = ("brand", "from_pptx", "apply_theme", "accent")


def _cmd_palette(args: argparse.Namespace) -> int:
    """`palette`: designer palettes (list / suggest / seed schemes, swatch candidates, --apply) or an Eva brand system
    (--brand / --from-pptx, --apply-theme). Without either family's options it prints the default Eva system."""
    designer = [f for f in _PALETTE_DESIGNER_FLAGS if getattr(args, f, None)]
    eva = [f for f in _PALETTE_EVA_FLAGS if getattr(args, f, None)]
    if designer and eva:
        raise SystemExit(
            "palette：设计师配色（--list/--suggest/--name/--seed/--swatch/--apply）和 Eva 品牌色"
            "（--brand/--from-pptx/--accent/--apply-theme）一次只用一类"
        )
    if designer:
        return _cmd_palette_designer(args)
    return _cmd_palette_eva(args)


def _cmd_palette_designer(args: argparse.Namespace) -> int:
    stage = "dark" if args.stage == "dark" else "light"
    out: dict[str, Any] = {}
    if args.list:
        tags = [t for t in (args.tags or "").split(",") if t.strip()]
        listed = list_palettes(tags)
        out["palettes"] = [{k: v for k, v in p.items() if k != "keep_accent"} for p in listed]
        out["variants"] = SCHEME_VARIANTS
        if not args.swatch:
            print(json.dumps(out, ensure_ascii=False, indent=2))
            return 0
    try:
        if args.list:
            chosen = [resolve_designer_palette(str(p["key"])) for p in listed]
        elif args.suggest:
            chosen = suggest_palettes(topic=args.topic or "", stage=stage, n=args.count)
        elif args.name:
            chosen = [resolve_designer_palette(args.name, args.variant)]
        elif args.seed:
            variants = list(SCHEME_VARIANTS) if args.variant == "all" else [args.variant or "tonal"]
            chosen = [generate_scheme(args.seed, v) for v in variants]
        else:
            raise SystemExit("palette：请给 --list、--suggest、--name 或 --seed 之一（Eva 品牌色用 --brand / --from-pptx）")
    except ValueError as exc:
        raise SystemExit(_designer_error_line(exc)) from exc
    rows = []
    for pal in chosen:
        tok = designer_tokens(pal, stage)
        rows.append({
            **pal.as_dict(),
            "style": designer_style_name(pal, stage),
            "engine_tokens": {
                "stage": stage,
                "primary": f"#{tok.primary}",
                "secondary": f"#{tok.accent}",
                "accent": f"#{tok.highlight}",
                "stage_bg": f"#{tok.stage_bg}",
                "card_bg": f"#{tok.card_bg}",
                "text_main": f"#{tok.text_main}",
                "chart_series": [f"#{c}" for c in tok.chart_series],
            },
        })
    out["palettes"] = rows
    if args.swatch:
        from PIL import Image, ImageDraw

        strips = [render_palette_strip(p, 420, 64) for p in chosen]
        font = None
        for fp in ("C:/Windows/Fonts/msyh.ttc", "/System/Library/Fonts/PingFang.ttc", "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc"):
            try:
                from PIL import ImageFont

                font = ImageFont.truetype(fp, 20)
                break
            except OSError:
                continue
        probe = ImageDraw.Draw(Image.new("RGB", (1, 1)))
        label_w = max((probe.textlength(p.name, font=font) for p in chosen), default=160) + 24
        board = Image.new("RGB", (int(label_w) + 430, 76 * len(strips) + 12), "white")
        dr = ImageDraw.Draw(board)
        for i, (p, st) in enumerate(zip(chosen, strips)):
            y = 6 + i * 76
            board.paste(st, (int(label_w), y))
            dr.text((8, y + 18), p.name, fill="#111827", font=font)
        Path(args.swatch).parent.mkdir(parents=True, exist_ok=True)
        board.save(args.swatch)
        out["swatch_png"] = str(Path(args.swatch).resolve())
    if args.apply:
        if not args.output:
            raise SystemExit("--apply needs -o/--output")
        if len(chosen) != 1:
            raise SystemExit("--apply needs exactly one palette (--name, or --seed with one --variant)")
        st = apply_designer_palette(args.apply, args.output, chosen[0], recolor_media=not args.keep_media)
        out["apply"] = {k: v for k, v in st.items() if k not in ("theme_changes",)}
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


def _load_contract_and_spec(contract_arg: str | None, spec_arg: str | None) -> tuple[dict[str, Any] | None, dict[str, Any] | None]:
    """`--contract` / `--spec` of score and audit; a spec's own contract (path or inline) when no --contract."""
    for given in (contract_arg, spec_arg):
        if given and not Path(given).is_file():
            raise FileNotFoundError(2, "No such file", str(given))
    contract = json.loads(Path(contract_arg).read_text(encoding="utf-8")) if contract_arg else None
    spec = json.loads(Path(spec_arg).read_text(encoding="utf-8")) if spec_arg else None
    if contract is None and isinstance(spec, dict):
        c_ref = spec.get("contract")
        if isinstance(c_ref, dict):
            contract = c_ref
        elif isinstance(c_ref, str) and Path(c_ref).is_file():
            contract = json.loads(Path(c_ref).read_text(encoding="utf-8"))
    return contract, spec


def _cmd_audit(args: argparse.Namespace) -> int:
    p = Path(args.pptx)
    pkg = Package(p.read_bytes())
    contract, spec = _load_contract_and_spec(getattr(args, "contract", None), getattr(args, "spec", None))
    mode = str((contract or {}).get("mode") or args.mode)
    pal_name = ("neon_blue" if mode == "flagship_3d" else "nsfc_navy") if args.palette == "auto" else args.palette
    pal = get_palette(pal_name, mode=mode, strict=True)
    _, report = audit_and_repair_package(pkg, pal, auto_repair=False, contract=contract)
    # The auditor's own count also holds body-text contrast and overflow, which the shared gate treats as review
    # items; the verdict below (same as `rewrite` / `score`) decides `hard_issues`. The contract and spec give the
    # same template-word list as rewrite (critic.forbidden_words).
    report["auditor_hard_issues"] = int(report.pop("hard_issues", 0) or 0)
    report["quality_score"] = score_presentation(p, audit_report=report, mode=mode, contract=contract, spec=spec)
    status = compute_delivery_status({"audit": report, "quality_score": report["quality_score"]})
    report["hard_issues"] = status["hard_issues"]
    report["hard_list"] = status["hard_list"]
    rc = _delivery_exit_code(status)
    _stamp_exit_code(status, rc)
    report["delivery_status"] = status
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return rc


def _cmd_score(args: argparse.Namespace) -> int:
    p = Path(args.pptx)
    # A missing input must fail loudly: scoring nothing used to return 10.0 / direct_ship.
    outline_arg = getattr(args, "outline", None)
    for given in (args.pptx, args.contract, getattr(args, "spec", None), outline_arg):
        if given and not Path(given).is_file():
            raise FileNotFoundError(2, "No such file", str(given))
    loaded_contract = None
    if args.contract and Path(args.contract).is_file():
        loaded_contract = json.loads(Path(args.contract).read_text(encoding="utf-8"))
    spec_arg = getattr(args, "spec", None)
    spec_obj = None
    if spec_arg and Path(spec_arg).is_file():
        spec_obj = json.loads(Path(spec_arg).read_text(encoding="utf-8"))
        if loaded_contract is None:
            c_ref = spec_obj.get("contract")
            if isinstance(c_ref, dict):
                loaded_contract = c_ref
            elif isinstance(c_ref, str) and Path(c_ref).is_file():
                loaded_contract = json.loads(Path(c_ref).read_text(encoding="utf-8"))
    emblem_arg = getattr(args, "emblem", None)
    if emblem_arg and isinstance(spec_obj, dict):
        # rewrite --emblem writes the same key into the spec it scores with: score must judge with it too.
        spec_obj["emblem"] = emblem_arg
    has_embedded = isinstance(loaded_contract, dict) and isinstance(loaded_contract.get("outline"), dict)
    o_issues: list[dict[str, Any]] | None = None
    if outline_arg or has_embedded:
        o_block, o_notes = _outline_block_for_check(loaded_contract, outline_arg)
        o_issues = o_notes + check_deck_against_outline(p, o_block or {}, spec=spec_obj, contract=loaded_contract)
    evidence: dict[str, Any] = {}
    rvqa: dict[str, Any] | None = None
    if args.render_dir and Path(args.render_dir).is_dir():
        slide_scenes_meta = loaded_contract.get("slide_scenes") if isinstance(loaded_contract, dict) else None
        rvqa = analyze_rendered_slides(args.render_dir, slide_scenes=slide_scenes_meta)
    res = score_presentation(
        p,
        audit_report=evidence,
        contract=loaded_contract,
        rendered_visual_qa=rvqa,
        render_dir=args.render_dir,
        mode=args.mode,
        min_pass_score=float(args.min_score),
        spec=spec_obj,
        outline_issues=o_issues,
    )
    verdict_in: dict[str, Any] = {"audit": evidence, "quality_score": res}
    if o_issues is not None:
        res["outline_check"] = summarize_issues(o_issues)
        _apply_outline_gate(res, o_issues, float(args.min_score))
        verdict_in["outline_check"] = res["outline_check"]
    if isinstance(rvqa, dict):
        verdict_in["rendered_visual_qa"] = rvqa
    status = compute_delivery_status(verdict_in, render_dir=args.render_dir)
    # Same code as rewrite / audit for the same verdict (score used to answer 4 for blocked and for any missed gate).
    rc = _delivery_exit_code(status)
    _stamp_exit_code(status, rc)
    res["delivery_status"] = status
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return rc


def _cmd_render(args: argparse.Namespace) -> int:
    if getattr(args, "slot_ids", False):
        # Slot map: render a labelled copy so one look shows where every slot / picture / chart / table is.
        from .rewriter.slot_map import build_slot_map_pptx

        out_dir = Path(args.output_dir)
        contract_p, spec_p = args.contract, args.spec_template
        side_c = Path(args.pptx).with_name("contract.json")
        if contract_p is None and side_c.is_file():
            # The contract next to the deck describes it only when it was extracted from this very file
            # (assembled.pptx); for final.pptx the slot ids are re-extracted.
            try:
                src_c = json.loads(side_c.read_text(encoding="utf-8")).get("source_pptx") or ""
                if src_c and Path(src_c).resolve() == Path(args.pptx).resolve():
                    contract_p = str(side_c)
                    side_s = Path(args.pptx).with_name("spec_template.json")
                    spec_p = spec_p or (str(side_s) if side_s.is_file() else None)
            except (OSError, ValueError):
                pass
        sm = build_slot_map_pptx(args.pptx, out_dir / "slot_map.pptx", contract=contract_p, spec_template=spec_p)
        res = render_pptx_to_pngs(Path(sm["out_pptx"]), out_dir)
        res["slot_map"] = sm
        res["legend"] = (
            "黄=可填文字槽(槽位id 角色<=字数 卡k)；灰×=默认隐藏；蓝sync=跨页同步(在 sync_groups 写一次)；"
            "橙=图位 pic i；绿=图表 chart i；紫=表格 table i (行x列)"
        )
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0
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


def _cmd_figure_style(args: argparse.Namespace) -> int:
    from .figure_style import figure_style

    res = figure_style(args.contract, slide=args.slide, pic=args.pic, pptx=args.pptx)
    if args.py:  # only the paste-ready matplotlib blocks
        for it in res["slots"]:
            print(f"# 第 {it['slide']} 页图片位 {it['pic']} -> {it['save_as']}\n{it['python']}\n")
        return 0 if res["slots"] else 1
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["slots"] else 1


def _restore_outline_after_swap(
    contract_path: str | Path,
    spec_template_path: str | Path | None,
    outline_block: dict[str, Any],
    slide_num: int,
    res: dict[str, Any],
) -> None:
    """swap-slide rebuilds contract.json / the spec template from the deck; put the outline back, annotate the
    new page and report how it fits its outline page (`outline_fit`)."""
    c_p = Path(contract_path)
    contract = json.loads(c_p.read_text(encoding="utf-8"))
    contract["outline"] = outline_block
    page_map = outline_block.get("page_map") or {}
    st_p = Path(spec_template_path) if spec_template_path else (c_p.parent / "spec_template.json")
    spec_tpl: dict[str, Any] = {}
    if st_p.is_file():
        spec_tpl = json.loads(st_p.read_text(encoding="utf-8"))
        annotate_spec_template(spec_tpl, outline_block, page_map)
        st_p.write_text(json.dumps(spec_tpl, ensure_ascii=False, indent=2), encoding="utf-8")
    c_p.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")
    note = ((spec_tpl.get("slides") or {}).get(str(slide_num)) or {}).get("_outline")
    if note and isinstance(res.get("new_slide_spec_template"), dict):
        res["new_slide_spec_template"]["_outline"] = note
    issues = [i for i in check_scaffold(outline_block, contract, spec_tpl, page_map) if i.get("slide") == slide_num]
    res["outline_fit"] = {"slide": slide_num, **summarize_issues(issues)}


def _cmd_swap_slide(args: argparse.Namespace) -> int:
    cache_dir = Path(args.cache_dir) if args.cache_dir else None
    outline_block: dict[str, Any] | None = None
    old_sem_slide: dict[str, Any] | None = None
    try:
        old_c = json.loads(Path(args.contract).read_text(encoding="utf-8"))
        if isinstance(old_c, dict) and isinstance(old_c.get("outline"), dict):
            outline_block = old_c["outline"]
        if getattr(args, "spec", None) and isinstance(old_c, dict):
            # The page as the filler saw it (roles, cards, title plan): needed to carry its text to the new page.
            from .rewriter.slot_semantics import semantic_slide_view

            st_old = Path(args.spec_template) if args.spec_template else Path(args.contract).with_name("spec_template.json")
            old_tpl_all = json.loads(st_old.read_text(encoding="utf-8")) if st_old.is_file() else {}
            old_sem_slide = semantic_slide_view(
                old_c, int(args.slide), ((old_tpl_all.get("slides") or {}).get(str(int(args.slide))) or {})
            )
    except Exception:
        pass  # the swap itself reports a missing / broken contract
    try:
        res = swap_single_slide_in_assembled(
            args.pptx,
            args.contract,
            slide_num=int(args.slide),
            target_scene=args.scene,
            donor_query=args.donor_query,
            spec_template_path=args.spec_template,
            cache_dir=cache_dir,
        )
    except NoEligibleSlideError as exc:
        print(json.dumps({
            "ok": False,
            "slide": int(args.slide),
            "error": str(exc),
            "hint": (
                "当前模板里没有结构合格、可替换的页。可选：换一个 --scene（如内容页场景）；"
                "或在 rewrite_spec 里删掉这一页；或加 --donor-query <模板名> 明确从另一套模板借一页（会混用模板风格）。"
            ),
        }, ensure_ascii=False, indent=2))
        return 3
    except (ValueError, LookupError) as exc:
        # Bad input (broken contract JSON, slide number out of range, unknown palette key): the deck is untouched.
        print(json.dumps({"ok": False, "slide": int(args.slide), "error": str(exc)}, ensure_ascii=False, indent=2))
        return 1
    if outline_block is not None:
        _restore_outline_after_swap(args.contract, args.spec_template, outline_block, int(args.slide), res)
    if getattr(args, "spec", None) and old_sem_slide is not None:
        from .rewriter.slot_semantics import carry_over_into_spec, semantic_slide_view

        try:
            st_new = Path(args.spec_template) if args.spec_template else Path(args.contract).with_name("spec_template.json")
            new_tpl_all = json.loads(st_new.read_text(encoding="utf-8")) if st_new.is_file() else {}
            new_c = json.loads(Path(args.contract).read_text(encoding="utf-8"))
            new_sem = semantic_slide_view(
                new_c, int(args.slide), ((new_tpl_all.get("slides") or {}).get(str(int(args.slide))) or {})
            )
            res["carry_over"] = carry_over_into_spec(args.spec, int(args.slide), old_sem_slide, new_sem)
        except Exception as exc:  # noqa: BLE001 - the swap itself succeeded; report why nothing was carried
            res["carry_over"] = {"ok": False, "error": f"{type(exc).__name__}: {str(exc)[:160]}"}
    elif not getattr(args, "spec", None):
        res["carry_over_hint"] = "加 --spec work/rewrite_spec.json，已填的文字会按角色自动搬到新页，并报告放不下的内容"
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


def _cmd_palette_eva(args: argparse.Namespace) -> int:
    for given in (args.from_pptx, args.apply_theme):
        if given and not Path(given).is_file():
            raise FileNotFoundError(2, "No such file", str(given))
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
    _check_style_arg(args.style, args.mode)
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


# ---- template control: health table and blocklist -------------------------------------------------------------

_TEMPLATE_API_NAMES = ("load_template_blocklist", "block_template", "unblock_template", "deck_health", "HEALTH_FLOOR")


def _template_api() -> dict[str, Any]:
    """Health store / blocklist API from scene_validator, looked up lazily so the CLI loads before it lands."""
    from .scene_bank import scene_validator as sv

    missing = [n for n in _TEMPLATE_API_NAMES if not hasattr(sv, n)]
    if missing:
        raise OpenPPTError(
            "TEMPLATE_API_MISSING",
            f"这个版本的模板库还没有健康分/黑名单接口（缺 {', '.join(missing)}）：升级 openppt 后再用 openppt templates",
        )
    return {n: getattr(sv, n) for n in _TEMPLATE_API_NAMES}


def _anchor_health(rel: str, cache_dir: Path | None) -> dict[str, Any] | None:
    """Stored health of a template (``deck_health``), or None when unmeasured or the API is not there yet."""
    if not rel:
        return None
    try:
        from .scene_bank import scene_validator as sv

        fn = getattr(sv, "deck_health", None)
        h = fn(rel, cache_root=cache_dir) if callable(fn) else None
    except Exception:
        return None
    return h if isinstance(h, dict) and h.get("score") is not None else None


def _health_floor() -> float:
    from .scene_bank import scene_validator as sv

    return float(getattr(sv, "HEALTH_FLOOR", 50.0))


def _blocked_reason(blocklist: dict[str, Any], deck: dict[str, Any]) -> str | None:
    """Blocklist match by rel, name / title (case-insensitive) or the rel's file name (with or without .pptx)."""
    if deck.get("blocked"):
        return str(deck["blocked"])
    try:
        from .scene_bank.scene_validator import blocked_entry

        hit = blocked_entry(deck, {str(k): (v if isinstance(v, dict) else {"reason": str(v)}) for k, v in (blocklist or {}).items()})
        return hit[1] if hit else None
    except ImportError:
        pass
    rel = str(deck.get("rel") or "")
    base = rel.replace("\\", "/").rsplit("/", 1)[-1]
    names = {x.strip().lower() for x in (rel, deck.get("name"), deck.get("title"), base, base.rsplit(".", 1)[0]) if x and str(x).strip()}
    for key, val in (blocklist or {}).items():
        if str(key).strip().lower() in names:
            return str((val or {}).get("reason") or "已拉黑") if isinstance(val, dict) else str(val or "已拉黑")
    return None


def _template_rows(mode: str, cache_dir: Path | None) -> tuple[list[dict[str, Any]], float]:
    api = _template_api()
    floor = float(api["HEALTH_FLOOR"])
    bank = load_cool_bank(cache_dir) if mode == "flagship_3d" else build_or_load_scientific_bank(cache_dir)
    try:
        from .scene_bank.scene_validator import apply_chapter_geometry

        apply_chapter_geometry(bank, cache_dir)
    except Exception:
        pass
    blocklist = api["load_template_blocklist"](cache_root=cache_dir) or {}
    rows: list[dict[str, Any]] = []
    for deck in (bank or {}).get("decks") or []:
        rel = str(deck.get("rel") or "")
        score = deck.get("health")
        reasons = list(deck.get("health_reasons") or [])
        if score is None:
            h = _anchor_health(rel, cache_dir)
            if h is not None:
                score, reasons = h.get("score"), list(h.get("reasons") or [])
        blocked = _blocked_reason(blocklist, deck)
        cat = _catalog_listing(deck) if mode == "flagship_3d" else {}
        rejected = cat.get("verdict") == "淘汰"
        rows.append({
            "name": str(deck.get("name") or deck.get("title") or rel),
            "rel": rel,
            "health": round(float(score), 1) if score is not None else None,
            "health_source": "measured" if score is not None else "unmeasured",
            "reasons": reasons,
            "blocked": blocked,
            "usable": not blocked and not rejected and (score is None or float(score) >= floor),
            **cat,
        })
    return rows, floor


def _catalog_listing(deck: dict[str, Any]) -> dict[str, Any]:
    """Screened-catalog labels of a flagship deck for listings (code, verdict, look, topics, one_line, structure;
    reject_reason for 淘汰), or {} when the catalog does not list it."""
    try:
        from .scene_bank.flagship_catalog import catalog_fields
    except ImportError:
        return {}
    cat = catalog_fields(deck)
    cat.pop("best_pages", None)  # the list stays compact; openppt catalog shows the best pages
    return cat


def _cached_deck_codes(cache_dir: Path | None) -> dict[str, str]:
    """Deck rel -> vault code (D012 flagship, S003 scientific) from the manifests already on disk (no download)."""
    return {rel: code for _mode, rel, code in _cached_manifest_decks(cache_dir)}


def _cached_manifest_decks(cache_dir: Path | None) -> list[tuple[str, str, str]]:
    """``(mode, rel, code)`` of every template the vault manifests on disk list, downloaded or not (no download)."""
    from .scene_bank.cool_bank import _resolve_ms_root
    from .scene_bank.scientific_bank import _resolve_hf_root

    out: list[tuple[str, str, str]] = []
    sci_root = Path(os.fspath(_resolve_hf_root(cache_dir)))
    sci_mans = sorted(sci_root.glob("manifest_scientific_v*.json")) if sci_root.is_dir() else []
    sources = [("flagship_3d", _resolve_ms_root(cache_dir) / "manifest_v12.json", "decks", "deck_code", "orig_rel")]
    sources += [("scientific", p, "templates", "code", "path") for p in sci_mans[-1:]]
    for mode, path, list_key, code_key, rel_key in sources:
        try:
            path = Path(os.fspath(path))
            data = json.loads(path.read_text(encoding="utf-8")) if path.is_file() else {}
        except (OSError, ValueError):
            continue
        for it in (data.get(list_key) or []) if isinstance(data, dict) else []:
            if isinstance(it, dict) and it.get(code_key) and it.get(rel_key):
                out.append((mode, str(it[rel_key]), str(it[code_key])))
    return out


def _template_catalog(cache_dir: Path | None) -> list[dict[str, Any]]:
    """Every template the user can name (both banks, plus manifest templates not downloaded yet): mode, rel, name,
    title and vault code. A not-yet-downloaded template is named by its rel, which its bank entry keeps later."""
    listed = _cached_manifest_decks(cache_dir)
    codes = {rel: code for _mode, rel, code in listed}
    out: list[dict[str, Any]] = []
    for mode, loader in (("flagship_3d", load_cool_bank), ("scientific", build_or_load_scientific_bank)):
        try:
            bank = loader(cache_dir)
        except Exception:  # noqa: BLE001 - a bank that cannot load has no templates to name
            continue
        for d in (bank or {}).get("decks") or []:
            rel = str(d.get("rel") or "")
            out.append({
                "mode": mode, "rel": rel, "name": str(d.get("name") or ""), "title": str(d.get("title") or ""),
                "code": codes.get(rel, ""),
            })
    in_bank = {d["rel"] for d in out}
    for mode, rel, code in listed:
        if rel not in in_bank:
            in_bank.add(rel)
            out.append({"mode": mode, "rel": rel, "name": Path(rel).stem, "title": "", "code": code})
    return out


def _cmd_templates_suggest(args: argparse.Namespace) -> int:
    """``templates suggest``: n proven anchors for the topic / outline, diverse in look, class A first, recently
    used ones later, each with labels, one-liner, why and a local preview image."""
    from .scene_bank.anchor_pool import (
        bank_anchor_query,
        ensure_preview,
        imagery_label,
        load_anchor_pool,
        local_exclusions,
        look_label,
        plan_needs,
        planner_gate_split,
        suggest_anchors,
        tone_label,
    )
    from .scene_bank.diversity import load_recent_usage

    cache_dir = Path(args.cache_dir) if getattr(args, "cache_dir", None) else None
    outline: dict[str, Any] | None = None
    o_plan: dict[str, Any] = {}
    if getattr(args, "outline", None):
        outline = load_outline(args.outline)
        o_plan = outline_plan_args(outline)
    topic = str(args.topic or o_plan.get("topic") or "").strip()
    if not topic or _PLACEHOLDER_TOPIC_RE.search(topic):
        print("openppt: 缺少主题：写 --topic，或用填好 topic 的 --outline", file=sys.stderr)
        return 1
    mode = args.mode or (o_plan.get("mode") if o_plan.get("mode") in ("flagship_3d", "scientific") else None) or "flagship_3d"
    needs = plan_needs(
        topic, scenes=o_plan.get("scenes") if outline else None, photos=o_plan.get("photos") if outline else None,
        outline=outline, audience=getattr(args, "audience", None),
    )
    pool = load_anchor_pool(mode)
    if not pool:
        print("openppt: 没有读到母版池数据（anchor_pool_v1.json）；用 openppt templates list 看全部模板", file=sys.stderr)
        return 1
    exclude = local_exclusions(cache_dir, pool)
    bank = _cached_bank(mode, cache_dir)
    if bank:
        try:  # the layout verdicts assemble applies: divider counts read off an unmarked bank say 0 (r9_town: D166
            # was offered with "没有原生过渡页" and assembled four real ones)
            mark_divider_continuations(bank, cache_dir)
        except Exception:  # noqa: BLE001 - advisory
            pass
    # Same gates as the ranking (rank_anchors passes the outline needs), so the counts match the candidate list.
    held, flagged = planner_gate_split(needs.get("topic") or topic, mode, pool, bank, needs)
    res = suggest_anchors(
        topic, mode, needs=needs, usage=load_recent_usage(cache_dir), exclude=exclude, n=max(1, int(args.n)), pool=pool,
        bank=bank,
    )
    in_bank = {r["code"] for r in pool if bank_anchor_query(r, bank)} if bank else None
    cands: list[dict[str, Any]] = []
    # Previews share one time budget: a scientific preview downloads the template and renders pages through the
    # shared (serialized) PowerPoint, so 8 of them could take half an hour while another job holds PowerPoint.
    budget = max(0.0, float(getattr(args, "preview_budget", _SUGGEST_PREVIEW_BUDGET_S) or 0.0))
    t_prev0 = _time.monotonic()
    deferred: list[str] = []
    n_c = len(res["candidates"])
    for rank, c in enumerate(res["candidates"], start=1):
        prev, skip_why = _suggest_preview(c, cache_dir, fetch=not args.no_preview, budget=budget, t0=t_prev0,
                                          ensure_preview=ensure_preview)
        _progress(
            f"templates suggest：预览 {rank}/{n_c} {c['code']} "
            + (f"跳过（{skip_why}）" if skip_why else ("完成" if prev.get("preview") else "没有预览"))
            + f"，已用 {_time.monotonic() - t_prev0:.0f}s"
        )
        if skip_why:
            deferred.append(str(c["code"]))
            prev = {**prev, "preview_note": (
                f"{skip_why}，这次没生成预览：稍后运行 openppt templates preview {c['code']} 单独生成"
                "（要下载整套模板再渲染时可能要几分钟，PowerPoint 被占用时会排队）"
            )}
        item: dict[str, Any] = {
            "rank": rank,
            "code": c["code"],
            "name": c.get("name"),
            "class": c.get("cls"),
            "labels": look_label(c) or "未标注（看预览图）",
            "topics": list(c.get("topics") or []),
            "one_line": c.get("one_line") or "",
            "imagery": imagery_label(c),
            **({"tone": tone_label(c)} if mode == "flagship_3d" else {}),
            "why": c.get("why"),
            "recently_used": bool(c.get("recency")),
            "preview": prev["preview"],
        }
        if c.get("flag"):
            item["quality_flag"] = c["flag"]
        if prev.get("preview_note"):
            item["preview_note"] = prev["preview_note"]
        if mode == "scientific" and in_bank is not None and c["code"] not in in_bank:
            item["local"] = False
            item["local_note"] = "本机模板库还没有这套；assemble --anchor-query 点名时会先下载（要联网）"
        cands.append(item)
    src = f"--outline {args.outline}" if outline else f"--topic \"{topic}\""
    out: dict[str, Any] = {
        "topic": topic,
        "mode": mode,
        "pool": {
            "usable": res["pool_size"],
            "A": sum(1 for r in pool if r.get("cls") == "A"),
            "S": sum(1 for r in pool if r.get("cls") == "S"),
            "B": sum(1 for r in pool if r.get("cls") == "B"),
            "excluded_here": len(exclude),
            "held_by_planner_gates": len(set(held) - set(exclude)),
            "ranked_lower_by_quality_flags": len(set(flagged) - set(exclude)),
        },
    }
    if needs.get("known"):
        out["outline_needs"] = {k: needs[k] for k in ("dividers", "chart_pages", "table_pages", "photo_pages", "images")}
    if res.get("pick"):
        out["pick"] = res["pick"]  # the one recommendation (before the list, so a model commits at once)
        # Its preview / the runner-up's: the local file of the same candidate (the pool only knows the vault path).
        local_prev = {c["code"]: c.get("preview") for c in cands if c.get("preview")}
        for p in (out["pick"], out["pick"].get("runner_up")):
            if isinstance(p, dict) and p.get("code") in local_prev:
                p["preview"] = local_prev[p["code"]]  # else the vault path stays (--no-preview, nothing cached)
    if mode == "flagship_3d":  # the tone the ranking looked for (topic + audience)
        from .scene_bank.anchor_pool import TONE_NAMES, topic_tone  # noqa: PLC0415

        tone = topic_tone(needs)
        out["tone_wanted"] = {
            "for": tone["label"] or "没有特定场合",
            "audience": needs.get("audience") or "",
            "prefer": [TONE_NAMES[t] for t in tone["want"]],
            "avoid": [TONE_NAMES[t] for t in tone["avoid"]],
        }
    out["diversity_relaxed"] = res["diversity_relaxed"]
    out["candidates"] = cands
    out["timing"] = {"preview_seconds": round(_time.monotonic() - t_prev0, 1), "preview_budget_seconds": budget}
    if deferred:
        out["preview_deferred"] = deferred
        out["preview_deferred_note"] = (
            f"预览总时长上限 {budget:.0f}s（--preview-budget 可改）用完、PowerPoint 正忙或模板还没下载到本机，这几套没生成预览；"
            "要看就逐个运行 openppt templates preview <code>"
        )
    pick_code = (res.get("pick") or {}).get("code") or "<code>"
    out["next"] = (
        f"直接用 pick（{pick_code}）：openppt assemble {src} --anchor-query {pick_code} ...，不用逐张翻预览图；"
        "告诉用户选了哪套和备选 runner_up。只有用户要换风格，或打开 pick 的 preview 一眼就不合适时，才改用 runner_up / 其余候选；"
        "都不合适：加 --n 8 看更多，或 openppt templates list 看全部"
    )
    print(json.dumps(out, ensure_ascii=False, indent=2))
    return 0


_PLACEHOLDER_TOPIC_RE = re.compile(r"^<[^<>]*>$")

# `templates suggest`: total seconds spent producing previews (downloads + renders) before the rest are deferred.
_SUGGEST_PREVIEW_BUDGET_S = 90.0
# A preview that must download / render is only started with at least this much budget left.
_SUGGEST_RENDER_MIN_LEFT_S = 30.0


def _progress(msg: str) -> None:
    """One progress line on stderr (stdout stays the JSON result), flushed so a waiting caller sees it at once."""
    print(f"openppt: {msg}", file=sys.stderr, flush=True)


def _powerpoint_render_busy() -> bool:
    """True when another process holds the shared PowerPoint render lock right now (Windows; never waits)."""
    if os.name != "nt":
        return False
    import msvcrt
    import tempfile

    try:
        fh = open(Path(tempfile.gettempdir()) / "openppt_powerpoint_com.lock", "a+b")
    except OSError:
        return False
    try:
        fh.seek(0)
        msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
    except OSError:
        fh.close()
        return True
    try:
        fh.seek(0)
        msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)
    except OSError:
        pass
    fh.close()
    return False


def _suggest_preview(
    c: dict[str, Any], cache_dir: Path | None, *, fetch: bool, budget: float, t0: float, ensure_preview: Any,
) -> tuple[dict[str, Any], str]:
    """(preview result, why it was skipped or ""): a cached preview is always shown; a new one is fetched only while
    the suggest preview budget lasts, and a render (no vault sheet) only when PowerPoint is free right now."""
    cached = ensure_preview(c, cache_dir, fetch=False)
    if cached.get("preview") or not fetch:
        return cached, ""
    left = budget - (_time.monotonic() - t0)
    needs_render = not (isinstance(c.get("preview"), dict) and c["preview"].get("path"))
    if left <= 0.0:
        return cached, f"预览总时长 {budget:.0f}s 已用完"
    if c.get("mode") == "scientific":
        # A scientific record names a dataset sheet that may not be uploaded yet; then the preview is a render of the
        # template. suggest fetches the small sheet, renders only a template already here (a whole template can take
        # minutes to download: `templates preview <code>` does that), and renders only under the guards below.
        got = ensure_preview(c, cache_dir, fetch=True, download_template=False, render=False)
        if got.get("preview"):
            return got, ""
        if got.get("template_not_local"):
            return got, "模板还没下载到本机（整套下载可能要几分钟）"
        needs_render = True
    if needs_render and left < _SUGGEST_RENDER_MIN_LEFT_S:
        return cached, f"剩余预览时间 {left:.0f}s 不够下载渲染一套"
    if needs_render and _powerpoint_render_busy():
        return cached, "PowerPoint 正在给别的任务渲染"
    if c.get("mode") == "scientific":
        return ensure_preview(c, cache_dir, fetch=True, download_template=False), ""
    return ensure_preview(c, cache_dir, fetch=True), ""


def _cmd_templates_preview(args: argparse.Namespace) -> int:
    """``templates preview <code>``: the preview image of one pool template (downloaded / rendered now if needed)."""
    from .scene_bank.anchor_pool import ensure_preview, load_anchor_pool

    cache_dir = Path(args.cache_dir) if getattr(args, "cache_dir", None) else None
    code = str(args.code).strip().upper()
    rec = next(
        (r for m in ("flagship_3d", "scientific") for r in load_anchor_pool(m) if str(r.get("code") or "").upper() == code),
        None,
    )
    if rec is None:
        print(f"openppt: 母版池里没有 {code}；代码见 templates suggest 的 candidates[].code", file=sys.stderr)
        return 1
    t0 = _time.monotonic()
    _progress(f"templates preview：生成 {code} 的预览（可能要下载模板并等 PowerPoint 空闲后渲染）")
    prev = ensure_preview(rec, cache_dir, fetch=True)
    print(json.dumps({
        "code": code,
        "name": rec.get("name"),
        "preview": prev.get("preview"),
        "preview_note": prev.get("preview_note") or "",
        "seconds": round(_time.monotonic() - t0, 1),
    }, ensure_ascii=False, indent=2))
    return 0 if prev.get("preview") else 1


def _cmd_templates(args: argparse.Namespace) -> int:
    cache_dir = Path(args.cache_dir) if getattr(args, "cache_dir", None) else None
    action = args.templates_cmd
    if action in ("block", "unblock"):
        api = _template_api()
        from .scene_bank.scene_validator import match_templates, template_forms

        name = str(args.name).strip()
        if not name:
            print("openppt: 模板名不能为空（写 templates list 里的 name、rel 或编号）", file=sys.stderr)
            return 1
        catalog = _template_catalog(cache_dir)
        found = match_templates(name, catalog)
        if action == "block":
            if not found:
                import difflib

                close = difflib.get_close_matches(name, [d["name"] for d in catalog if d["name"]], n=3, cutoff=0.6)
                print(
                    f"openppt: 没有叫「{name}」的模板，没有拉黑任何模板。写 openppt templates list --all 里的 name、rel"
                    f" 或编号（如 D012 / S003）" + (f"；是不是：{'、'.join(close)}" if close else ""),
                    file=sys.stderr,
                )
                return 1
            for d in found:
                api["block_template"](
                    d["rel"] or d["name"], str(args.reason), cache_root=cache_dir,
                    aliases=[x for x in (d["name"], d["title"], d["code"], name) if x],
                )
            print(json.dumps({
                "blocked": name, "reason": args.reason,
                "templates": [{k: d[k] for k in ("mode", "name", "rel", "code")} for d in found],
                "next": f"以后规划不会再选它；要恢复运行 openppt templates unblock \"{name}\"",
            }, ensure_ascii=False, indent=2))
            return 0
        # Any name of the same template unblocks it, whichever name it was blocked by.
        aliases = sorted({f for d in found for f in template_forms(d)} | {
            x for d in found for x in (d["rel"], d["name"], d["title"], d["code"]) if x
        })
        removed = bool(api["unblock_template"](name, cache_root=cache_dir, aliases=aliases))
        print(json.dumps({"unblocked": name, "removed": removed}, ensure_ascii=False, indent=2))
        if not removed:
            print(f"openppt: 黑名单里没有「{name}」（openppt templates list --all 可查看）", file=sys.stderr)
            return 1
        return 0

    rows: list[dict[str, Any]] = []
    floor = 50.0
    modes = ["flagship_3d", "scientific"] if args.mode == "all" else [args.mode]
    for m in modes:
        got, floor = _template_rows(m, cache_dir)
        rows.extend({**r, "mode": m} for r in got)
    if action == "list":
        shown = rows if args.all else [r for r in rows if r["usable"]]
        shown.sort(key=lambda r: (r["mode"], r["name"]))
        hint = (
            "只列出规划会用的模板；加 --all 连同低于健康线、已拉黑和筛选淘汰（verdict 淘汰，看 reject_reason）的一起列出。"
            "旗舰模板带 verdict / look / topics / one_line / structure：按 topics 挑主题相近的，"
            "要目录或过渡页就看 structure，再用 assemble --anchor-query \"<name 或 code>\""
        )
    else:
        measured = [r for r in rows if r["health"] is not None]
        shown = rows if args.all else [r for r in measured if r["blocked"] or r["health"] < floor] + [
            r for r in rows if r["health"] is None and (r["blocked"] or r.get("verdict") == "淘汰")
        ] + [r for r in measured if r.get("verdict") == "淘汰" and not r["blocked"] and r["health"] >= floor]
        shown.sort(key=lambda r: (r["health"] is None, r["health"] if r["health"] is not None else 0.0, r["name"]))
        hint = (
            f"健康分低于 {floor:g} 和筛选淘汰的模板规划时自动跳过（--anchor-query 点名或 assemble --include-unhealthy 才会用）；"
            "加 --all 看全部。没量过的模板在第一次下载组装时自动测量"
        )
    head = json.dumps({
        "mode": args.mode,
        "health_floor": floor,
        "total": len(rows),
        "measured": sum(1 for r in rows if r["health"] is not None),
        "blocked": sum(1 for r in rows if r["blocked"]),
        "screened_out": sum(1 for r in rows if r.get("verdict") == "淘汰"),
        "shown": len(shown),
        "hint": hint,
    }, ensure_ascii=False, indent=2)
    # One line per template keeps a 170-template table readable; the whole output is still one JSON object.
    body = ",\n".join("    " + json.dumps(r, ensure_ascii=False) for r in shown)
    print(head[:-2] + ',\n  "templates": [' + (f"\n{body}\n  " if shown else "") + "]\n}")
    return 0


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(prog="openppt", description="OpenPPT dual-flagship native PPTX engine", epilog=EXIT_CODES_HELP)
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

    p_outline = sub.add_parser("outline", help="Outline file (single source of truth): write a genre skeleton / check a filled outline")
    outline_sub = p_outline.add_subparsers(dest="outline_cmd", required=True)
    p_on = outline_sub.add_parser("new", help="Write a fill-in outline skeleton for a genre")
    p_on.add_argument("--genre", required=True, help=f"Genre: {' / '.join(GENRES)} (aliases such as 毕业答辩 / 项目路演 work)")
    p_on.add_argument("--pages", type=int, default=None, help="Target total page count (content pages are added / trimmed)")
    p_on.add_argument("--mode", default=None, choices=["flagship_3d", "scientific"], help="Override the genre's default mode")
    p_on.add_argument("--topic", default=None, help="Topic (also the cover title)")
    p_on.add_argument("-o", "--output", required=True, help="Output outline.json path")
    p_on.add_argument("--force", action="store_true", help="Overwrite an existing file")
    p_on.set_defaults(func=_cmd_outline_new)
    p_oc = outline_sub.add_parser("check", help="Check a filled outline; exit 0 only when it has no errors")
    p_oc.add_argument("outline", help="Path to outline.json")
    p_oc.set_defaults(func=_cmd_outline_check)

    p_assemble = sub.add_parser("assemble", help="Assemble cross-deck template scaffold + extract slot_contract.json")
    p_assemble.add_argument(
        "--outline",
        default=None,
        help="outline.json (from `openppt outline new`): drives topic, mode, scenes, item / photo counts and chapters; "
        "checked before planning and embedded in the contract",
    )
    p_assemble.add_argument("--topic", default=None, help="Presentation topic for semantic deck/scene selection (required unless --outline)")
    p_assemble.add_argument("--mode", default=None, choices=["flagship_3d", "scientific"], help="Default flagship_3d (with --outline: the outline's mode)")
    p_assemble.add_argument("--style", "--palette", dest="style", default="auto", help="Preset style or palette (default auto)")
    p_assemble.add_argument(
        "--color-scheme",
        dest="color_scheme",
        default=None,
        help="Re-colour with a designer palette (curated key/name from `openppt palette --list`, e.g. qinghua / 青花瓷)",
    )
    p_assemble.add_argument(
        "--seed-color",
        "--brand-color",
        dest="seed_color",
        default=None,
        help="Brand seed colour (#RRGGBB): generate a scheme from it (see --scheme-variant) and re-colour the deck",
    )
    p_assemble.add_argument(
        "--scheme-variant",
        dest="scheme_variant",
        default="tonal",
        choices=sorted(SCHEME_VARIANTS),
        help="Seed scheme style: tonal(稳重) vibrant(鲜明) expressive(大胆) fidelity(贴近原色) monochrome(单色)",
    )
    p_assemble.add_argument("--template", default=None, help="Optional user-uploaded custom .pptx template path (non-destructive)")
    p_assemble.add_argument("--slides", default=None, help="Optional 1-based slide list (e.g. 1,2,4,4,7,11) when using --template")
    p_assemble.add_argument("--scenes", default=None, help="Comma-separated scene list")
    p_assemble.add_argument(
        "--counts",
        default=None,
        help="Comma-separated parallel item counts per scene (e.g. 0,0,3,4): prefer pages with that many cards/rows",
    )
    p_assemble.add_argument(
        "--photos",
        default=None,
        help="Comma-separated image counts per scene (e.g. 0,0,1,2): prefer pages with that many photo slots",
    )
    p_assemble.add_argument("--chapters", default=None, help="Comma-separated top nav chapter labels")
    p_assemble.add_argument(
        "--anchor-query", default=None,
        help="Anchor template: a code from `templates suggest` (D071 / S158), a name or a rel substring. Default: the "
        "topic's best proven class-A template, rotated by the usage log",
    )
    p_assemble.add_argument("--variant", type=int, default=None, help="Optional diversity variant index (0..9) across top-tier candidate decks")
    p_assemble.add_argument(
        "--max-donors",
        type=int,
        default=0,
        help=(
            "Hard cap on other template decks to borrow pages from (default 0 = every slide from the one anchor "
            "template; a missing chapter divider is borrowed from a same-colour template when that changes no other "
            "page, else assemble stops with exit 3 and pages_dropped). 1 borrows a real same-colour divider / chart / "
            "table page. Raise only when you accept mixed headers/nav bars."
        ),
    )
    p_assemble.add_argument(
        "--include-unhealthy",
        action="store_true",
        help="Also plan with templates whose measured health is below the floor (see `openppt templates health`)",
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
    p_rewrite.add_argument(
        "--emblem",
        default=None,
        help="Template logos/seals on cover, TOC and closing: keep (default) | hide | path to your own emblem PNG "
        "(same as the rewrite_spec top-level key \"emblem\")",
    )
    p_rewrite.add_argument("--render-dir", default=None, help="Optional directory to render 1080p PNGs + overview_grid.png and run visual QA")
    p_rewrite.add_argument("--report", default=None, help="Optional rewrite audit report JSON")
    p_rewrite.add_argument("--skip-visual-verify", action="store_true", help="Keep visual audit in report without failing hard_issues")
    p_rewrite.add_argument(
        "--strict-delivery",
        action="store_true",
        help="Return exit code 3 when delivery_status.state is not 'deliverable' (blocked still returns 2)",
    )
    p_rewrite.add_argument(
        "--min-score",
        type=float,
        default=None,
        help="Minimum 10-point rubric score gate (default 8.0); below it the state is below_quality_gate (exit 4) when nothing else is flagged; review items give exit 5, hard items exit 2",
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

    p_palette = sub.add_parser(
        "palette",
        help=(
            "Colour: designer palettes (--list / --suggest / --name / --seed, --swatch candidates, --apply a .pptx) "
            "or an Eva brand system (--brand / --from-pptx, --apply-theme). Default deck colours stay the template's own"
        ),
    )
    p_palette.add_argument("--list", action="store_true", help="List curated palettes (filter with --tags)")
    p_palette.add_argument("--tags", default=None, help="Comma-separated mood tags for --list (e.g. 国风,学术)")
    p_palette.add_argument("--suggest", action="store_true", help="Suggest curated palettes for --topic / --stage")
    p_palette.add_argument("--topic", default=None, help="Topic text used by --suggest")
    p_palette.add_argument("--count", type=int, default=4, help="How many palettes --suggest returns")
    p_palette.add_argument("--name", default=None, help="Curated palette key or name (e.g. qinghua / 青花瓷)")
    p_palette.add_argument("--seed", default=None, help="Seed colour #RRGGBB for a generated scheme")
    p_palette.add_argument(
        "--variant", default=None, choices=sorted(SCHEME_VARIANTS) + ["all"], help="Seed scheme variant (default tonal; all = every variant)"
    )
    p_palette.add_argument("--stage", default="light", choices=["dark", "light"], help="Background polarity for engine tokens")
    p_palette.add_argument("--swatch", default=None, help="Optional PNG path for a swatch board")
    p_palette.add_argument("--apply", default=None, help="Optional .pptx to re-colour onto the chosen designer palette")
    p_palette.add_argument("--keep-media", action="store_true", help="With --apply: leave pictures untouched")
    # Eva Design (colors.eva.design) brand system: 100..900 OKLCH scales, 60-30-10 roles, native theme clrScheme.
    p_palette.add_argument("--brand", default=None, help="Eva: brand primary hex seed (e.g. '#3366FF')")
    p_palette.add_argument("--accent", default=None, help="Eva: optional secondary/info accent hex")
    p_palette.add_argument("--from-pptx", default=None, help="Eva: .pptx file from which to extract the dominant brand hex")
    p_palette.add_argument("--mode", default="flagship_3d", choices=["flagship_3d", "scientific"], help="Eva: deck mode")
    p_palette.add_argument("--polarity", default="auto", choices=["auto", "dark", "light"], help="Eva: stage polarity")
    p_palette.add_argument(
        "--apply-theme", default=None, help="Eva: .pptx whose ppt/theme/theme*.xml <a:clrScheme> gets the Eva roles"
    )
    p_palette.add_argument(
        "-o", "--output", default=None,
        help="Output .pptx (with --apply / --apply-theme) or .json path (Eva system without --apply-theme)",
    )
    p_palette.set_defaults(func=_cmd_palette)

    p_audit = sub.add_parser("audit", help="Audit an existing .pptx file")
    p_audit.add_argument("pptx", help="Path to .pptx file")
    p_audit.add_argument(
        "--palette", default="auto",
        help="Palette for the default backdrop when a page's background is not in the XML (default auto: by --mode)",
    )
    p_audit.add_argument("--mode", default="scientific", choices=["scientific", "flagship_3d"])
    p_audit.add_argument("--contract", default=None, help="Optional contract.json (template brands, mode, outline)")
    p_audit.add_argument("--spec", default=None, help="Optional rewrite_spec.json (extra_forbidden, content photos)")
    p_audit.set_defaults(func=_cmd_audit)

    p_score = sub.add_parser("score", help="Score a .pptx deliverable on the standardized 10.0-point 5-dimension rubric with 3 redline caps")
    p_score.add_argument("pptx", help="Path to .pptx file")
    p_score.add_argument("--contract", default=None, help="Optional contract.json path")
    p_score.add_argument(
        "--spec",
        default=None,
        help="Optional rewrite_spec.json; enables the content-photo audit so the score matches `rewrite`",
    )
    p_score.add_argument(
        "--outline",
        default=None,
        help="Optional outline.json to check the deck against (default: the outline embedded in --contract)",
    )
    p_score.add_argument("--render-dir", default=None, help="Optional directory containing rendered slide_*.png")
    p_score.add_argument(
        "--emblem",
        default=None,
        help="The --emblem given to rewrite (keep | hide | PNG path), when it is not in the spec: the score then "
        "judges template logos the way rewrite did",
    )
    p_score.add_argument("--mode", default="flagship_3d", choices=["flagship_3d", "scientific"])
    p_score.add_argument("--min-score", type=float, default=8.0, help="Pass threshold (default 8.0)")
    p_score.set_defaults(func=_cmd_score)

    p_render = sub.add_parser("render", help="Render .pptx slides to 1920x1080 PNGs")
    p_render.add_argument("pptx", help="Path to .pptx file")
    p_render.add_argument("-o", "--output-dir", required=True, help="Directory for slide_*.png")
    p_render.add_argument(
        "--slot-ids", action="store_true",
        help="Slot map: render a labelled copy (slot ids, roles, caps, pic/chart/table indices) instead of the deck",
    )
    p_render.add_argument("--contract", default=None, help="contract.json for --slot-ids (default: next to the pptx)")
    p_render.add_argument("--spec-template", default=None, help="spec_template.json for --slot-ids (default: next to the pptx)")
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

    p_fig = sub.add_parser(
        "figure-style",
        help="figsize / dpi / readable font sizes / template palette + matplotlib rcParams for each picture slot",
    )
    p_fig.add_argument("--contract", required=True, help="Path to contract.json")
    p_fig.add_argument("--slide", type=int, default=None, help="Only this 1-based slide")
    p_fig.add_argument("--pic", type=int, default=None, help="Only this picture slot (pic_idx), whatever its role")
    p_fig.add_argument("--pptx", default=None, help="Deck to read the theme / background from (default: assembled.pptx)")
    p_fig.add_argument("--py", action="store_true", help="Print only the ready-to-paste matplotlib blocks")
    p_fig.set_defaults(func=_cmd_figure_style)

    p_swap = sub.add_parser("swap-slide", help="Hot-swap a single mismatched/blank/crowded slide in assembled.pptx and refresh contract + spec_template")
    p_swap.add_argument("pptx", help="Path to assembled.pptx")
    p_swap.add_argument("--contract", required=True, help="Path to contract.json")
    p_swap.add_argument("--slide", type=int, required=True, help="1-based slide number to replace")
    p_swap.add_argument("--scene", default=None, help="Optional target scene override for the replacement slide")
    p_swap.add_argument("--donor-query", default=None, help="Optional donor template substring preference")
    p_swap.add_argument("--spec-template", default=None, help="Optional spec_template.json path to update in place")
    p_swap.add_argument(
        "--spec", default=None,
        help="Filled rewrite_spec.json: carry this page's written text over to the new page by slot role and report what does not fit",
    )
    p_swap.add_argument("--cache-dir", default=None, help="Optional template vault cache directory")
    p_swap.set_defaults(func=_cmd_swap_slide)

    p_insp = sub.add_parser("inspect-template", help="Deconstruct a user-uploaded custom .pptx template into intro.md, template_profile.json, and optional previews")
    p_insp.add_argument("template", help="Path to user's .pptx template file")
    p_insp.add_argument("-o", "--output-dir", default=None, help="Optional directory to write template_profile.json and intro.md")
    p_insp.add_argument("--render", action="store_true", help="Also render slide_001..png and overview_grid.png previews")
    p_insp.set_defaults(func=_cmd_inspect_template)

    p_idx = sub.add_parser("index-pages", help="Measure locally cached templates page by page (dividers, items, charts, tables)")
    p_idx.add_argument("--mode", default="all", choices=["all", "flagship_3d", "scientific"])
    p_idx.add_argument("--cache-dir", default=None, help="Optional template vault cache directory")
    p_idx.add_argument("--limit", type=int, default=0, help="Index at most N templates (0 = all)")
    p_idx.set_defaults(func=_cmd_index_pages)

    p_tpl = sub.add_parser("templates", help="Template suggestions, health table and blocklist (suggest | list | health | block | unblock)")
    tpl_sub = p_tpl.add_subparsers(dest="templates_cmd", required=True)
    for tpl_name, tpl_help in (
        ("list", "List templates the planners can use, with screened catalog labels (--all: with unhealthy, blocked and screened-out ones)"),
        ("health", "Measured health table: templates below the health floor and blocked ones (--all: every template)"),
    ):
        p_tl = tpl_sub.add_parser(tpl_name, help=tpl_help)
        p_tl.add_argument("--mode", default="flagship_3d", choices=["flagship_3d", "scientific", "all"])
        p_tl.add_argument("--all", action="store_true", help="Show every template")
        p_tl.add_argument("--cache-dir", default=None, help="Optional template vault cache directory")
        p_tl.set_defaults(func=_cmd_templates)
    p_tb = tpl_sub.add_parser("block", help="Never plan with this template again (name or rel from `templates list`)")
    p_tb.add_argument("name")
    p_tb.add_argument("--reason", required=True, help="Why (shown when the template is skipped)")
    p_tb.add_argument("--cache-dir", default=None, help="Optional template vault cache directory")
    p_tb.set_defaults(func=_cmd_templates)
    p_ts = tpl_sub.add_parser(
        "suggest",
        help="N proven anchor templates for a topic / outline: diverse looks, class A first, recently used ones later, "
        "each with a local preview image",
    )
    p_ts.add_argument("--topic", default=None, help="Topic (default: the outline's topic)")
    p_ts.add_argument(
        "--audience", default=None,
        help="Who the deck is for (区领导 / 投资人 / 消费者 / 新员工 / 评审专家 ...; default: the outline's audience): it "
        "steers the tone (formal / warm / tech / academic / business)",
    )
    p_ts.add_argument("--mode", default=None, choices=["flagship_3d", "scientific"], help="Default: the outline's mode, else flagship_3d")
    p_ts.add_argument("--outline", default=None, help="outline.json: its chapters / titles, data, tables and images refine the fit")
    p_ts.add_argument("--n", type=int, default=4, help="How many candidates (default 4)")
    p_ts.add_argument("--no-preview", action="store_true", help="Do not download / render previews (cached ones are still shown)")
    p_ts.add_argument(
        "--preview-budget", type=float, default=_SUGGEST_PREVIEW_BUDGET_S,
        help="Total seconds for downloading / rendering previews (default 90); the rest are listed in preview_deferred "
        "with the `templates preview <code>` command to get them later",
    )
    p_ts.add_argument("--cache-dir", default=None, help="Optional template vault cache directory")
    p_ts.set_defaults(func=_cmd_templates_suggest)
    p_tp = tpl_sub.add_parser("preview", help="Preview image of one pool template by code (downloads / renders it if needed)")
    p_tp.add_argument("code", help="Template code from `templates suggest` (e.g. D014, S152)")
    p_tp.add_argument("--cache-dir", default=None, help="Optional template vault cache directory")
    p_tp.set_defaults(func=_cmd_templates_preview)
    p_tu = tpl_sub.add_parser("unblock", help="Allow a blocked template again")
    p_tu.add_argument("name")
    p_tu.add_argument("--cache-dir", default=None, help="Optional template vault cache directory")
    p_tu.set_defaults(func=_cmd_templates)

    p_mcp = sub.add_parser("mcp", help="Run OpenPPT stdio MCP server")
    p_mcp.set_defaults(func=lambda _: serve_stdio())

    args = parser.parse_args(argv)
    if args.cmd == "assemble" and not args.outline and not (args.topic or "").strip():
        p_assemble.error("缺少 --topic：不用 --outline 时必须写主题（推荐先 openppt outline new 写大纲，再 assemble --outline）")
    try:
        return _run_command(args)
    finally:
        _stop_clocks()  # no progress heartbeat outlives its command (in-process callers, errors mid-stage)


def _run_command(args: argparse.Namespace) -> int:
    try:
        return int(args.func(args))
    except (OutlineError, UnknownPaletteError) as exc:
        # A broken outline file, an unknown genre or an unknown palette name: the message already says what to fix
        # (an unknown palette lists every available name).
        if os.environ.get("OPENPPT_DEBUG"):
            raise
        print(f"openppt: {exc}", file=sys.stderr)
        return 1
    except (FileNotFoundError, zipfile.BadZipFile, json.JSONDecodeError, UnicodeDecodeError, OpenPPTError) as exc:
        # A missing or broken input file is for the user to fix: name it instead of printing a traceback.
        if os.environ.get("OPENPPT_DEBUG"):
            raise
        if isinstance(exc, FileNotFoundError):
            msg = f"找不到文件：{exc.filename}" if exc.filename else f"找不到文件：{exc}"
        elif isinstance(exc, zipfile.BadZipFile):
            msg = f"输入文件不是有效的 .pptx（无法按 zip 读取）：{exc}"
        elif isinstance(exc, json.JSONDecodeError):
            msg = f"JSON 文件格式错误（第 {exc.lineno} 行第 {exc.colno} 列）：{exc.msg}"
        elif isinstance(exc, UnicodeDecodeError):
            msg = f"输入文件不是 UTF-8 文本：{exc}"
        else:
            msg = f"{exc.message}（{exc.code}）"
        print(f"openppt: {msg}（设置环境变量 OPENPPT_DEBUG=1 可查看完整堆栈）", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())

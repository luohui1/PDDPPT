"""Deterministic Brief-IR -> Template Assembly + Slot Rewriting bridge (`compile_brief_via_templates`)."""
from __future__ import annotations

from pathlib import Path
import re
import tempfile
from typing import Any

from ..assembler import (
    align_donor_slides_to_anchor_hue,
    auto_build_harmonize_spec,
    compose_pure_ooxml,
    harmonize_assembled_shell,
    infer_source_band,
    recolor_pptx_full_stack,
)
from ..scene_bank import (
    materialize_flagship_plan,
    materialize_scientific_plan,
    plan_flagship_deck,
    plan_scientific_deck,
)
from ..scene_bank.scene_validator import requested_items_for_plan
from ..errors import OpenPPTError
from ..ir import _ARCHETYPE_ALIASES as _IR_ARCHETYPE_ALIASES
from ..ir import ChartSpec, UnitSpec, validate_chart_data
from .faithful_rewriter import rewrite_deck_in_place
from .slot_contract import cjk_units, extract_slot_contract

_ARCHETYPE_TO_SCENE: dict[str, str] = {
    "cover": "cover",
    "toc": "toc",
    "section": "pain_points",
    "bento_cards": "pain_points",
    "versus_comparison": "tech_architecture",
    "roadmap_diagram": "tech_architecture",
    "diagram": "tech_architecture",
    "process": "process_workflow",
    "process_flow": "process_workflow",
    "evidence_split": "experimental_results",
    "data_chart": "market_charts",
    "comparison_table": "comparison_table",
    "timeline": "timeline_roadmap",
    "patents_awards": "patents_awards",
    "closing": "closing",
}

_MODE_COLOR_TO_STYLE: dict[str, str] = {
    "neon_blue": "neon_blue",
    "cyber_violet": "violet_cyber",
    "violet_cyber": "violet_cyber",
    "emerald_cyber": "emerald_cyber",
    "cyan_biotech": "cyan_biotech",
    "black_gold": "black_gold",
    "crimson_red": "crimson_red",
    "nsfc_navy": "nsfc_navy",
    "academic_emerald": "teal_lab",
    "teal_lab": "teal_lab",
    "crimson_award": "crimson_award",
    "academic_purple": "academic_purple",
    "science_plum": "academic_purple",
}


def _strip_md(s: str) -> str:
    return re.sub(r"\*\*(.+?)\*\*", r"\1", str(s or "")).replace("\u00b7", " ").replace("\u30fb", " ").strip()


def _truncate_to_budget(text: str, max_u: float) -> str:
    s = _strip_md(text)
    if not s or cjk_units(s) <= max_u * 1.1:
        return s
    acc = ""
    for ch in s:
        cand = acc + ch
        if cjk_units(cand) > max_u * 1.05:
            break
        acc = cand
    return acc.rstrip(" ,;:.、，；：-") or s[: max(1, int(max_u))]


def chapter_sync_values(sync_groups: list[dict[str, Any]], chapters: list[str]) -> dict[str, str]:
    """Chapter name k for the k-th navigation sync group (``kind == "nav"``), cut to the group's budget.

    Only nav groups take chapter names: a footer slogan or a header kicker repeated on every page is a sync group
    too, and writing a chapter into it would print a chapter name as the footer. Long labels (> 14 units) are not
    tabs and keep their own value.
    """
    out: dict[str, str] = {}
    nav = [g for g in sync_groups or [] if g.get("kind") == "nav"]
    for gi, grp in enumerate(nav):
        if gi < len(chapters) and float(grp.get("orig_u") or 0) <= 14:
            out[str(grp["group_id"])] = _truncate_to_budget(chapters[gi], float((grp.get("budget_u") or [1, 8])[1]))
    return out


def _content_units(slide, chapters):
    """One row per feature, including empty cells. Never compact columns independently."""
    units = []

    def append(item):
        if isinstance(item, str):
            item = {"body": item}
        if not isinstance(item, dict):
            raise ValueError("Expected an object or string for each unit")
        metric = item.get("metric")
        body = item.get("body") or " / ".join(map(str, item.get("bullets") or []))
        units.append({
            "title": _strip_md(item.get("title")), "body": _strip_md(body),
            "metric": _strip_md(str(metric)) if metric is not None else "",
            "screenshot": item.get("screenshot") or "",
        })

    for item in slide.get("units") or slide.get("points") or []:
        append(item)
    for side in ("left", "right"):
        col = (slide.get("versus") or {}).get(side)
        if col:
            append({"title": col.get("heading"), "bullets": col.get("points")})
    if not units:
        for tier in (slide.get("roadmap") or {}).get("tiers", []):
            for node in tier.get("nodes") or [{"title": tier.get("title") or tier.get("label"), "body": tier.get("detail")}]:
                append(node)
        for node in (slide.get("schematic") or {}).get("nodes", []):
            append(node)
    if not units and slide.get("archetype") == "toc":
        for chapter in chapters:
            append({"title": chapter})
    return units


def _bind_data_frames(contract, slide, entry):
    charts = contract.get("charts", [])
    raw_chart = slide.get("chart")
    if raw_chart is not None or slide.get("archetype") == "data_chart":
        chart_issues = validate_chart_data(raw_chart)
        if chart_issues:
            entry["unplaced"].extend(chart_issues)
        else:
            chart = dict(raw_chart or {})
            chart_obj = ChartSpec.model_validate(chart)
            cats = [str(c) for c in chart_obj.categories]
            series = [
                {
                    "name": s.name,
                    "values": list(s.values),
                    **({"x_values": list(s.x_values)} if s.x_values is not None else {}),
                    **({"sizes": list(s.sizes)} if s.sizes is not None else {}),
                    **({"error": list(s.error)} if s.error is not None else {}),
                    **({"axis": s.axis} if s.axis != "primary" else {}),
                }
                for s in chart_obj.series
            ]
            if not charts:
                entry["unplaced"].append({"field": "chart", "reason": "capacity", "detail": "当前模板页不包含图表容器"})
            else:
                target_ci = 0
                eff_ct = chart_obj.chart_type
                if eff_ct == "auto":
                    for ci, target in enumerate(charts):
                        if not target.get("is_decorative") and len(target.get("series", series)) >= len(series):
                            target_ci = ci
                            break
                    else:
                        target_ci = 0
                        eff_ct = "cylinder_3d"
                bound_chart: dict[str, Any] = {
                    "title": chart_obj.title or _strip_md(slide.get("title") or ""),
                    "categories": cats,
                    "series": series,
                }
                if eff_ct != "auto":
                    bound_chart["chart_type"] = eff_ct
                for opt_k in (
                    "unit",
                    "secondary_unit",
                    "secondary_num_fmt",
                    "center_kpi",
                    "center_label",
                    "x_axis_title",
                    "y_axis_title",
                    "num_fmt",
                ):
                    val_k = getattr(chart_obj, opt_k, "")
                    if val_k:
                        bound_chart[opt_k] = val_k
                if chart_obj.target_value is not None:
                    bound_chart["target_value"] = chart_obj.target_value
                if chart_obj.overlay_style and chart_obj.overlay_style != "auto":
                    bound_chart["overlay_style"] = chart_obj.overlay_style
                if "show_trend_arrow" in chart:
                    bound_chart["show_trend_arrow"] = chart_obj.show_trend_arrow
                if chart_obj.reference_line is not None:
                    bound_chart["reference_line"] = chart_obj.reference_line.model_dump()
                if "peak_callout" in chart or chart_obj.peak_callout:
                    bound_chart["peak_callout"] = chart_obj.peak_callout
                if "show_pedestal" in chart:
                    bound_chart["show_pedestal"] = bool(chart["show_pedestal"])
                elif not chart_obj.show_pedestal:
                    bound_chart["show_pedestal"] = False
                if chart_obj.colors:
                    bound_chart["colors"] = list(chart_obj.colors)
                if chart_obj.compact_labels is not None:
                    bound_chart["compact_labels"] = chart_obj.compact_labels
                if "hide_data_labels" in chart:
                    bound_chart["hide_data_labels"] = bool(chart["hide_data_labels"])
                entry["charts"] = {str(target_ci): bound_chart}
    entry["hide_charts"] = [i for i in range(len(charts)) if str(i) not in entry.get("charts", {})]

    tables = contract.get("tables", [])
    table = slide.get("table") or {}
    headers = table.get("headers")
    matrix = ([headers] if headers else []) + list(table.get("rows") or [])
    if matrix:
        for ti, target in enumerate(tables):
            cols = target["cols"]
            if len(matrix) <= target["rows"] and all(len(row) <= cols for row in matrix):
                padded = [["" if v is None else str(v) for v in row] + [""] * (cols - len(row)) for row in matrix]
                entry["tables"] = {str(ti): {"cells": padded, "trim_rows": len(matrix)}}
                break
        else:
            entry["unplaced"].append({"field": "table", "reason": "capacity"})
    elif table or slide.get("archetype") == "comparison_table":
        entry["unplaced"].append({"field": "table", "reason": "missing_or_invalid_data"})
    entry["hide_tables"] = [i for i in range(len(tables)) if str(i) not in entry.get("tables", {})]


def _reading_order(item):
    x, y = item.get("box_pt", (0, 0))[:2]
    return round(y / 24), x


def _unit_rows(contract):
    """Group dedicated slots by feature, in the same order for planning and writing."""
    fields = {"card_title": "title", "toc_item": "title", "card_body": "body", "kpi_value": "metric"}
    columns = {field: [] for field in fields.values()}
    for slot in sorted(contract.get("slots", []), key=_reading_order):
        field = fields.get(slot.get("role_hint", "card_body"))
        if field and not slot.get("single_char"):
            columns[field].append(slot["slot_id"])
    return [{field: ids[i] for field, ids in columns.items() if i < len(ids)}
            for i in range(max(map(len, columns.values())))]


def _unit_destinations(row):
    # A number can share the feature's text, but a KPI badge cannot hold a paragraph.
    return {"title": row.get("title", row.get("body")),
            "body": row.get("body", row.get("title")),
            "metric": row.get("metric", row.get("body", row.get("title")))}


def _content_photos(contract):
    return sorted((p for p in contract.get("replaceable_pics", [])
                   if p.get("role") == "content_photo" and not p.get("has_svg_blip")), key=_reading_order)


def _bind_units(contract, slide, units, entry, photo_pack):
    slots = entry["slots"]
    hidden = entry["hide_slots"]
    unplaced = entry["unplaced"]
    rows = _unit_rows(contract)
    for i, unit in enumerate(units):
        targets = _unit_destinations(rows[i] if i < len(rows) else {})
        for field, sid in targets.items():
            value = unit[field]
            if not value:
                continue
            if sid is None:
                unplaced.append({"unit": i, "field": field, "reason": "capacity"})
            elif sid in slots:
                slots[sid] += ("：" if field == "body" else "  ") + value
            else:
                slots[sid] = value
    if not units and rows and "body" in rows[0]:
        summary = _strip_md(slide.get("subtitle") or slide.get("takeaway"))
        if summary:
            slots[rows[0]["body"]] = summary
    hidden.extend(sid for row in rows for sid in row.values() if sid not in slots)

    photos = _content_photos(contract)
    sources = [u["screenshot"] for u in units]
    page_image = slide.get("screenshot")
    page_index = None
    if page_image and page_image not in sources:
        if not any(sources):
            sources = []
        page_index = len(sources)
        sources.append(page_image)
    elif not any(sources):
        sources = photo_pack.get("by_slide", {}).get(str(contract["slide"]), [])
    for i, pic in enumerate(photos):
        idx = pic["pic_idx"]
        if i < len(sources) and sources[i]:
            entry.setdefault("pics", {})[str(idx)] = {"src": str(sources[i]), "fit": "contain", "kind": "ui_screenshot"}
        else:
            entry.setdefault("hide_pics", []).append(idx)
    for i in range(len(photos), len(sources)):
        if sources[i]:
            owner = {} if i == page_index else {"unit": i}
            unplaced.append({**owner, "field": "screenshot", "reason": "capacity"})


def _slide_text_pools(slide_spec: dict[str, Any], brief: dict[str, Any], slide_idx: int, total_slides: int) -> dict[str, Any]:
    title = _strip_md(slide_spec.get("title") or brief.get("topic") or "核心汇报")
    kicker = _strip_md(slide_spec.get("kicker") or f"SECTION {slide_idx:02d}")
    subtitle = _strip_md(slide_spec.get("subtitle") or slide_spec.get("takeaway") or "")
    chapters = [_strip_md(c) for c in brief.get("chapters", []) if _strip_md(c)]

    units = _content_units(slide_spec, chapters)

    meta_items: list[str] = []
    for m in slide_spec.get("meta", []) or []:
        if isinstance(m, dict) and m.get("value"):
            meta_items.append(f"{_strip_md(m.get('label', ''))}: {_strip_md(m['value'])}".strip(": "))
    if brief.get("presenter"):
        meta_items.append(_strip_md(brief["presenter"]))
    if brief.get("institution"):
        meta_items.append(_strip_md(brief["institution"]))

    return {
        "title": title,
        "kicker": kicker,
        "subtitle": subtitle,
        "chapters": chapters,
        "units": units,
        "meta_items": meta_items,
    }


def _cover_content(slots, pools, brief):
    """Use each supplied cover field once, even on templates with several title boxes."""
    cover = [s for s in slots if s.get("role_hint", "").startswith("cover_") and not s.get("single_char")]
    if not cover:
        return {}
    def take(roles):
        for role in roles:
            candidates = [s for s in cover if s["role_hint"] == role]
            if candidates:
                choice = max(candidates, key=lambda s: s["box_pt"][2] * s["box_pt"][3])
                cover.remove(choice)
                return choice["slot_id"]

    title_id = take(("cover_title", "cover_subtitle", "cover_meta"))
    content = {title_id: pools["title"]}
    subtitle = pools["subtitle"] or _strip_md(brief.get("subtitle"))
    if subtitle and subtitle != pools["title"] and cover:
        content[take(("cover_subtitle", "cover_title", "cover_meta"))] = subtitle
    for slot, value in zip(cover, pools["meta_items"]):
        content[slot["slot_id"]] = value
    return content


def _build_slide_rewrite_entries(
    sl_contract: dict[str, Any],
    slide_spec: dict[str, Any],
    brief: dict[str, Any],
    total_slides: int,
    photo_pack: dict[str, Any],
) -> dict[str, Any]:
    s_num = int(sl_contract["slide"])
    pools = _slide_text_pools(slide_spec, brief, s_num, total_slides)
    presenter_str = _strip_md(brief.get("presenter") or "")
    inst_str = _strip_md(brief.get("institution") or "")
    footer_txt = "  |  ".join(x for x in (inst_str, presenter_str) if x) or _strip_md(brief.get("topic", ""))

    # Sort slots top-to-bottom then left-to-right for natural card reading order
    sorted_slots = sorted(
        sl_contract.get("slots", []),
        key=lambda sl: (round(sl["box_pt"][1] / 24.0), sl["box_pt"][0]),
    )

    units = pools["units"]
    cover = _cover_content(sorted_slots, pools, brief)
    hidden = []
    mt_idx = 0
    num_idx = 1
    title_assigned = False
    closing_title_done = False
    closing_sub_done = False

    slots_out: dict[str, Any] = {}
    for sl in sorted_slots:
        sid = sl["slot_id"]
        role = sl.get("role_hint", "card_body")
        b_lo, b_hi = sl.get("budget_u", [2.0, 12.0])
        orig_text = (sl.get("text") or "").strip()

        if sl.get("single_char"):
            if re.fullmatch(r"\d{1,2}", orig_text):
                if num_idx > len(units) and (units or slide_spec.get("archetype") == "toc"):
                    hidden.append(sid)
                else:
                    slots_out[sid] = f"{num_idx:02d}" if len(orig_text) == 2 else str(num_idx)
                num_idx += 1
            elif len(orig_text) == 1 and orig_text.isalpha() and ord(orig_text[0]) < 128:
                slots_out[sid] = orig_text
            else:
                if num_idx <= len(units) and units[num_idx - 1]["title"]:
                    slots_out[sid] = units[num_idx - 1]["title"][0]
                else:
                    hidden.append(sid)
                num_idx += 1
            continue

        if role in ("cover_title", "cover_subtitle", "cover_meta"):
            if sid in cover:
                slots_out[sid] = cover[sid]
            else:
                hidden.append(sid)
        elif role == "closing_title":
            # A closing page can carry several display boxes; write the thank-you line once, keep an English
            # decorative box as "THANK YOU", the subtitle into the next one, and hide the rest instead of
            # repeating the same slogan.
            if not closing_title_done:
                slots_out[sid] = _truncate_to_budget(pools["title"] or "感谢各位专家评审指导", max(b_hi, 12.0))
                closing_title_done = True
            elif orig_text and all(ord(c) < 128 for c in orig_text):
                slots_out[sid] = "THANK YOU"
            elif not closing_sub_done:
                slots_out[sid] = _truncate_to_budget(pools["subtitle"] or footer_txt, max(b_hi, 12.0))
                closing_sub_done = True
            else:
                hidden.append(sid)
        elif role == "closing_subtitle":
            if not closing_sub_done:
                slots_out[sid] = _truncate_to_budget(pools["subtitle"] or footer_txt, max(b_hi, 12.0))
                closing_sub_done = True
            else:
                hidden.append(sid)
        elif role == "slide_title":
            if not title_assigned:
                slots_out[sid] = _truncate_to_budget(pools["title"], max(b_hi * 1.1, 12.0))
                title_assigned = True
            else:
                slots_out[sid] = _truncate_to_budget(pools["kicker"], max(b_hi, 10.0))
        elif role == "slide_kicker":
            slots_out[sid] = _truncate_to_budget(pools["kicker"], max(b_hi, 8.0))
        elif role == "footer":
            slots_out[sid] = _truncate_to_budget(footer_txt, max(b_hi, 12.0)) if s_num > 1 else ""
        elif role == "nav_tab":
            if sl.get("sync_group"):
                # Let sync_group or chapters cleanly populate without overwriting donor words
                ch_name = pools["chapters"][mt_idx % len(pools["chapters"])] if pools["chapters"] else pools["title"]
                mt_idx += 1
                slots_out[sid] = _truncate_to_budget(ch_name, b_hi)
            else:
                slots_out[sid] = ""

    out_entry = {"slots": slots_out, "hide_slots": hidden, "unplaced": []}
    _bind_units(sl_contract, slide_spec, units, out_entry, photo_pack)
    _bind_data_frames(sl_contract, slide_spec, out_entry)
    return out_entry


_EXPECTED_STYLE_HUE_BAND: dict[str, tuple[float, float]] = {
    "neon_blue": (188.0, 248.0),
    "cyan_biotech": (165.0, 212.0),
    "emerald_cyber": (105.0, 175.0),
    "violet_cyber": (245.0, 315.0),
}


def resolve_recolor_from_band(
    resolved_style: str,
    anchor_fam: str | None,
    measured_hue: float | None,
) -> str | None:
    """Return source color band ONLY when anchor family genuinely differs from `resolved_style`."""
    if anchor_fam and anchor_fam == resolved_style:
        return None
    if anchor_fam and resolved_style != anchor_fam:
        return infer_source_band(anchor_fam)
    return None


def _paginate_units(slides, sequence, contracts):
    """Use measured template capacities and keep each feature intact across pages."""
    if len(slides) != len(sequence) or len(slides) != len(contracts):
        raise ValueError("Template plan and input slide counts differ")
    pages, sources, origins = [], [], []
    for page, (slide, source, layout) in enumerate(zip(slides, sequence, contracts), 1):
        items = slide.get("units") or []
        rows = _unit_rows(layout)
        limits = {field: sum(_unit_destinations(row)[field] is not None for row in rows)
                  for field in ("title", "body", "metric")}
        limits["screenshot"] = len(_content_photos(layout))
        chunks = [0]
        if items and slide.get("archetype") not in ("cover", "closing", "section"):
            for index, unit in enumerate(_content_units({"units": items}, [])):
                offset = index - chunks[-1]
                if offset and any(value and 0 < limits[key] <= offset for key, value in unit.items()):
                    chunks.append(index)
        for part, start in enumerate(chunks):
            spec = dict(slide)
            if len(chunks) > 1:
                end = chunks[part + 1] if part + 1 < len(chunks) else len(items)
                spec["units"] = items[start:end]
                if part:
                    for field in ("chart", "table", "screenshot", "versus", "roadmap", "schematic"):
                        spec.pop(field, None)
                    spec["archetype"] = "bento_cards"
            pages.append(spec)
            sources.append(dict(source))
            origins.append({"input_slide": page, "unit_offset": start})
    return pages, sources, origins


class BriefArchetypeError(OpenPPTError, ValueError):
    """A brief slide names an archetype the template path does not know (Chinese message; the CLI prints it as
    one line)."""

    def __init__(self, message: str) -> None:
        super().__init__("brief_archetype_invalid", message)


def _placeholder_brief_slide(target_scene: str, topic: str) -> dict[str, Any]:
    """A brief page for a planned slide no requested page maps to (the planner added or moved a structure page)."""
    arch = {"cover": "cover", "toc": "toc", "closing": "closing", "section_divider": "section"}.get(target_scene, "bento_cards")
    return {"title": topic if arch == "cover" else "", "archetype": arch, "units": []}


def check_brief_archetypes(slides: Any) -> None:
    """Raise BriefArchetypeError for the first slide whose archetype the template path cannot map, before any
    planning, download or fallback engine runs."""
    for i, s in enumerate(slides if isinstance(slides, list) else [], start=1):
        if isinstance(s, dict):
            _resolve_archetype(s.get("archetype"), i)


def _resolve_archetype(raw: Any, slide_no: int) -> tuple[str, str]:
    """(archetype, template scene) for a brief slide. A missing archetype is the IR default (bento_cards); IR
    aliases (``chart``, ``agenda``, ...) resolve to their archetype; anything else is an error instead of a silent
    pain_points page, so a typo cannot quietly turn a chart or table slide into cards."""
    key = str(raw or "").strip().lower() or "bento_cards"
    if key in _ARCHETYPE_TO_SCENE:
        return key, _ARCHETYPE_TO_SCENE[key]
    alias = _IR_ARCHETYPE_ALIASES.get(key)
    if alias in _ARCHETYPE_TO_SCENE:
        return alias, _ARCHETYPE_TO_SCENE[alias]
    raise BriefArchetypeError(
        f"第{slide_no}页 archetype「{raw}」无效：改成 {'、'.join(sorted(_ARCHETYPE_TO_SCENE))} 之一"
        "（也接受 chart、table、agenda、thanks 等常见别名）"
    )


def compile_brief_via_templates(
    brief: dict[str, Any],
    out_path: str | Path | None = None,
    *,
    mode: str | None = None,
    palette: str | None = None,
    cache_dir: str | Path | None = None,
) -> tuple[bytes, dict[str, Any]]:
    """Compile a structured Brief JSON dict via real cached vaults + OOXML assembly + in-place rewriting."""
    eff_mode = str(mode or brief.get("mode") or "scientific")
    eff_palette = str(palette or brief.get("palette") or ("neon_blue" if eff_mode == "flagship_3d" else "nsfc_navy"))
    eff_style = _MODE_COLOR_TO_STYLE.get(eff_palette, eff_palette)
    topic = str(brief.get("topic") or "专题汇报")
    raw_slides = []
    for raw in brief.get("slides") or []:
        slide = dict(raw)
        items = next((slide.get(k) for k in ("units", "items", "cards", "steps", "points", "milestones") if slide.get(k)), [])
        slide["units"] = [UnitSpec.model_validate(item).model_dump() for item in items]
        slide.pop("points", None)
        raw_slides.append(slide)
    chapters = [_strip_md(c) for c in brief.get("chapters", []) if _strip_md(c)]

    resolved = [_resolve_archetype(s.get("archetype"), i) for i, s in enumerate(raw_slides, start=1)]
    for slide, (arch, _scene) in zip(raw_slides, resolved):
        if slide.get("archetype") is not None and slide["archetype"] != arch:
            slide["archetype"] = arch  # alias / case variant: later steps compare the canonical name
    scenes = [scene for _arch, scene in resolved]
    if not scenes:
        scenes = ["cover", "toc", "pain_points", "tech_architecture", "closing"]
        raw_slides = [{"title": topic, "archetype": scene} for scene in scenes]
    # Cards / steps / points per slide: the planner prefers pages with that many parallel slots.
    unit_counts = [len(s.get("units") or []) or None for s in raw_slides]

    resolved_cache = Path(cache_dir) if cache_dir else None
    with tempfile.TemporaryDirectory(prefix="openppt_tpl_") as tmp_d:
        tmp_root = Path(tmp_d)
        if eff_mode == "flagship_3d":
            plan = plan_flagship_deck(
                topic, style=eff_style, scenes=scenes, scene_counts=unit_counts, cache_dir=resolved_cache
            )
            recipe = materialize_flagship_plan(plan, cache_dir=resolved_cache)
        else:
            plan = plan_scientific_deck(
                topic, palette=eff_style, scenes=scenes, scene_counts=unit_counts, cache_dir=resolved_cache
            )
            recipe = materialize_scientific_plan(plan, cache_dir=resolved_cache)

        assembled_p = tmp_root / "assembled.pptx"
        harmonized_p = tmp_root / "harmonized.pptx"
        target_out = Path(out_path) if out_path is not None else (tmp_root / "final.pptx")

        recipe["out_pptx"] = str(assembled_p)
        compose_pure_ooxml(recipe, assembled_p)
        initial = extract_slot_contract(assembled_p)
        # Page-count guard: the planner may leave out a TOC / divider the anchor lacks (scene_gaps / omitted divider)
        # or move TOC / closing; pair every planned slide with the brief page it serves before paginating.
        planned = [ps for ps in (plan.get("slides") or []) if isinstance(ps, dict)]
        if len(raw_slides) != len(recipe["sequence"]) and len(planned) == len(recipe["sequence"]):
            raw_slides = [
                b_sl if b_sl is not None else _placeholder_brief_slide(str(ps.get("target_scene") or ""), topic)
                for b_sl, ps in zip(requested_items_for_plan(raw_slides, scenes, plan, fill=None), planned)
            ]
        raw_slides, sequence, origins = _paginate_units(raw_slides, recipe["sequence"], initial["slides"])
        if len(sequence) != len(recipe["sequence"]):
            recipe["sequence"] = sequence
            compose_pure_ooxml(recipe, assembled_p)

        h_spec = auto_build_harmonize_spec(assembled_p, recipe["sequence"], chapters=chapters or None, mode=eff_mode)
        harmonize_assembled_shell(assembled_p, harmonized_p, h_spec)
        anc_fam = recipe.get("anchor_color_family") or plan.get("anchor_deck", {}).get("color_family") or ""
        has_cross_fam_donor = any(
            s.get("source_role") == "donor" and s.get("color_family") and anc_fam and s.get("color_family") != anc_fam
            for s in (plan.get("slides") or [])
        )
        hue_stats = None
        if eff_mode == "scientific" or has_cross_fam_donor:
            hue_stats = align_donor_slides_to_anchor_hue(harmonized_p, harmonized_p, recipe["sequence"])

        # Preserve native template colors unless anchor family explicitly differs from requested style
        work_p = harmonized_p
        from_band = (
            resolve_recolor_from_band(eff_style, anc_fam, (hue_stats or {}).get("anchor_hue"))
            if eff_mode == "flagship_3d" and eff_style in _MODE_COLOR_TO_STYLE.values() and bool(anc_fam) and anc_fam != eff_style
            else None
        )
        if from_band is not None:
            recol_p = tmp_root / "recolored.pptx"
            recolor_pptx_full_stack(harmonized_p, recol_p, to_style=eff_style, from_band=from_band)
            work_p = recol_p

        slide_scenes_meta = [
            {
                "slide": idx_s,
                "target_scene": str(seq_it.get("target_scene") or ""),
                "orig_p": int(seq_it.get("orig_p") or seq_it.get("slide") or idx_s),
            }
            for idx_s, seq_it in enumerate(recipe["sequence"], start=1)
        ]
        contract = extract_slot_contract(work_p, slide_scenes=slide_scenes_meta)
        contract["slide_scenes"] = slide_scenes_meta
        unplaced = []

        slides_rw: dict[str, Any] = {}
        total_sl = len(contract["slides"])
        for sl_c, b_sl, origin in zip(contract["slides"], raw_slides, origins, strict=True):
            entry = _build_slide_rewrite_entries(sl_c, b_sl, brief, total_sl, {})
            for key, pic in list(entry.get("pics", {}).items()):
                if not Path(pic["src"]).is_file():
                    entry["pics"].pop(key)
                    entry.setdefault("hide_pics", []).append(int(key))
                    entry["unplaced"].append({"field": "screenshot", "picture": int(key), "reason": "missing_file"})
            for issue in entry.pop("unplaced"):
                if "unit" in issue:
                    issue["unit"] += origin["unit_offset"]
                unplaced.append({"slide": sl_c["slide"], "input_slide": origin["input_slide"], **issue})
            slides_rw[str(sl_c["slide"])] = entry

        sync_rw = chapter_sync_values(contract.get("sync_groups", []), chapters)

        rw_spec = {
            "mode": eff_mode,
            "style": eff_style,
            "title": topic,
            "font_profile": plan.get("font_profile"),
            "contract": contract,
            "sync_groups": sync_rw,
            "scrub_master_watermarks": True,
            "slides": slides_rw,
        }
        rw_res = rewrite_deck_in_place(work_p, rw_spec, target_out)
        for field, counter in (("pics", "pics_replaced"), ("charts", "charts_updated"), ("tables", "tables_updated")):
            expected = sum(len(s.get(field, {})) for s in slides_rw.values())
            if rw_res[counter] != expected:
                unplaced.append({"field": field, "reason": "rewrite_failed", "expected": expected, "actual": rw_res[counter]})
        rw_res["audit"]["unplaced"] = unplaced
        rw_res["audit"]["hard_issues"] += len(unplaced)
        out_bytes = target_out.read_bytes()

    report = {
        "engine": "template_v3",
        "topic": topic,
        "mode": eff_mode,
        "palette": eff_palette,
        "resolved_style": eff_style,
        "anchor_deck": plan["anchor_deck"]["name"],
        "slide_count": rw_res["slides"],
        "page_sources": origins,
        "rewrite_stats": {k: rw_res[k] for k in ("slots_updated", "charts_updated", "tables_updated", "pics_replaced", "pics_hidden")},
        "audit": rw_res["audit"],
    }
    return out_bytes, report

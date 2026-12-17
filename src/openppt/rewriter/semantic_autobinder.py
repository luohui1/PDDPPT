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
    return re.sub(r"\*\*(.+?)\*\*", r"\1", str(s or "")).replace("\u00b7", " ").strip()


def _truncate_to_budget(text: str, max_u: float) -> str:
    s = _strip_md(text)
    if not s or cjk_units(s) <= max_u * 1.12:
        return s
    # Prefer cutting cleanly at natural clause separators before hard slicing
    for sep in ("：", ":", " | ", " / ", "，", ",", "、", " "):
        if sep in s:
            head = s.split(sep)[0].strip()
            if 3.0 <= cjk_units(head) <= max_u * 1.12:
                return head
    acc = ""
    for ch in s:
        cand = acc + ch
        if cjk_units(cand) > max_u * 1.08:
            break
        acc = cand
    cleaned = acc.rstrip(" ,;:.、，；：-的与和及在向从对为")
    return cleaned if cjk_units(cleaned) >= 2.0 else (acc.rstrip(" ,;:.、，；：-") or s[: max(1, int(max_u))])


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
            series = [{"name": s.name, "values": list(s.values)} for s in chart_obj.series]
            if not charts:
                entry["unplaced"].append({"field": "chart", "reason": "capacity", "detail": "当前模板页不包含图表容器"})
            else:
                target_ci = 0
                t_box = charts[0].get("box_pt") or [0, 0, 320, 220]
                is_mini_chart = len(charts) >= 4 and float(t_box[2]) < 215.0 and float(t_box[3]) < 118.0
                eff_ct = chart_obj.chart_type
                if eff_ct == "auto":
                    for ci, target in enumerate(charts):
                        if len(target.get("series", series)) >= len(series):
                            target_ci = ci
                            t_box = target.get("box_pt") or [0, 0, 320, 220]
                            is_mini_chart = len(charts) >= 4 and float(t_box[2]) < 215.0 and float(t_box[3]) < 118.0
                            break
                    eff_ct = "progress_bar_2d" if is_mini_chart else "cylinder_3d"
                bound_chart: dict[str, Any] = {
                    "title": chart_obj.title or _strip_md(slide.get("title") or ""),
                    "categories": cats,
                    "series": series,
                    "chart_type": "progress_bar_2d" if (is_mini_chart and eff_ct.endswith("_3d") and "chart_type" not in chart) else eff_ct,
                }
                if chart_obj.unit:
                    bound_chart["unit"] = chart_obj.unit
                if chart_obj.secondary_unit:
                    bound_chart["secondary_unit"] = chart_obj.secondary_unit
                if "peak_callout" in chart:
                    bound_chart["peak_callout"] = chart_obj.peak_callout
                elif chart_obj.peak_callout and not is_mini_chart:
                    bound_chart["peak_callout"] = chart_obj.peak_callout
                if "show_pedestal" in chart:
                    bound_chart["show_pedestal"] = bool(chart["show_pedestal"])
                elif is_mini_chart or not chart_obj.show_pedestal:
                    bound_chart["show_pedestal"] = False
                if "show_trend_arrow" in chart:
                    bound_chart["show_trend_arrow"] = chart_obj.show_trend_arrow
                if chart_obj.overlay_style and chart_obj.overlay_style != "auto":
                    bound_chart["overlay_style"] = chart_obj.overlay_style
                if chart_obj.colors:
                    bound_chart["colors"] = list(chart_obj.colors)
                if chart_obj.compact_labels is not None:
                    bound_chart["compact_labels"] = chart_obj.compact_labels
                if "hide_data_labels" in chart:
                    bound_chart["hide_data_labels"] = bool(chart["hide_data_labels"])
                if chart_obj.num_fmt:
                    bound_chart["num_fmt"] = chart_obj.num_fmt
                if chart_obj.secondary_num_fmt:
                    bound_chart["secondary_num_fmt"] = chart_obj.secondary_num_fmt
                if chart_obj.reference_line is not None:
                    bound_chart["reference_line"] = chart_obj.reference_line
                if chart_obj.target_value is not None:
                    bound_chart["target_value"] = chart_obj.target_value
                if chart_obj.center_kpi:
                    bound_chart["center_kpi"] = chart_obj.center_kpi
                if chart_obj.center_label:
                    bound_chart["center_label"] = chart_obj.center_label
                if chart_obj.x_axis_title:
                    bound_chart["x_axis_title"] = chart_obj.x_axis_title
                if chart_obj.y_axis_title:
                    bound_chart["y_axis_title"] = chart_obj.y_axis_title
                if chart_obj.connect_line:
                    bound_chart["connect_line"] = True
                if chart_obj.waterfall_totals:
                    bound_chart["waterfall_totals"] = list(chart_obj.waterfall_totals)
                if chart_obj.preserve_donor_style:
                    bound_chart["preserve_donor_style"] = True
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
    return round(y / 28), x


_DECOR_TOC_WORDS = {"contents", "content", "agenda", "outline", "catalogue", "directory"}


def _is_decor_toc_label(slot: dict[str, Any], is_toc: bool = False) -> bool:
    txt = (slot.get("text") or "").strip().lower()
    if not txt:
        return False
    if txt in _DECOR_TOC_WORDS:
        return is_toc or float((slot.get("box_pt") or [0])[0]) < 360.0
    return False


def _unit_rows(contract, *, exclude_sids: set[str] | None = None, has_metrics: bool = False):
    """Pair `(title, body, metric)` by 2D spatial proximity, ordering columns left-to-right on horizontal spreads."""
    excl = exclude_sids or set()
    fields = {"card_title": "title", "card_body": "body", "kpi_value": "metric"}
    by_field: dict[str, list[dict[str, Any]]] = {"title": [], "body": [], "metric": []}
    is_toc = str(contract.get("slide_communicative_role") or "") == "toc"
    for slot in contract.get("slots", []):
        sid = slot.get("slot_id")
        if not sid or sid in excl or slot.get("single_char") or _is_decor_toc_label(slot, is_toc):
            continue
        field = fields.get(slot.get("role_hint", "card_body"))
        if field:
            by_field[field].append(slot)

    if not any(by_field.values()):
        return []

    def _center(sl: dict[str, Any]) -> tuple[float, float]:
        bx = sl.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
        return (float(bx[0]) + float(bx[2]) * 0.5, float(bx[1]) + float(bx[3]) * 0.5)

    def _sort_spatial(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
        if len(items) >= 3:
            xs = sorted(float((s.get("box_pt") or [0.0])[0]) for s in items)
            min_dx = min(xs[k + 1] - xs[k] for k in range(len(xs) - 1))
            if min_dx >= 72.0 and (xs[-1] - xs[0]) >= 260.0:
                return sorted(items, key=lambda s: (float((s.get("box_pt") or [0.0])[0]), float((s.get("box_pt") or [0, 0])[1])))
        return sorted(items, key=_reading_order)

    anchor_key = "title" if by_field["title"] else ("body" if by_field["body"] else "metric")
    anchors = _sort_spatial(by_field[anchor_key])
    rows: list[dict[str, Any]] = [{anchor_key: a["slot_id"], "_anchor": a} for a in anchors]

    for other_key in ("body", "metric", "title"):
        if other_key == anchor_key or not by_field[other_key]:
            continue
        pool = _sort_spatial(by_field[other_key])
        pairs: list[tuple[float, int, int]] = []
        for ri, r_obj in enumerate(rows):
            ax, ay, aw, ah = (float(v) for v in (r_obj["_anchor"].get("box_pt") or [0, 0, 100, 30]))
            acx, acy = ax + aw * 0.5, ay + ah * 0.5
            for pi, cand in enumerate(pool):
                bx, by, bw, bh = (float(v) for v in (cand.get("box_pt") or [0, 0, 100, 30]))
                bcx, bcy = bx + bw * 0.5, by + bh * 0.5
                dx = abs(bcx - acx)
                dy = abs(bcy - acy)
                if dx <= max(aw, bw, 165.0) * 1.15 and dy <= 230.0:
                    order_pen = 36.0 if (other_key == "body" and bcy < acy - 14.0) else 0.0
                    dist = (dx * dx + (dy * 0.85) ** 2) ** 0.5 + order_pen
                    pairs.append((dist, ri, pi))
        pairs.sort(key=lambda t: t[0])
        used_r: set[int] = set()
        used_p: set[int] = set()
        for _, ri, pi in pairs:
            if ri not in used_r and pi not in used_p:
                rows[ri][other_key] = pool[pi]["slot_id"]
                used_r.add(ri)
                used_p.add(pi)
        for pi, cand in enumerate(pool):
            if pi not in used_p:
                rows.append({other_key: cand["slot_id"], "_anchor": cand})

    # When caller supplies KPI metrics and template has dedicated metric pedestals + separate summary headers, prioritize metric rows
    if has_metrics and any("metric" in r for r in rows) and any("metric" not in r for r in rows):
        rows.sort(key=lambda r: (0 if "metric" in r else 1))

    return [{k: v for k, v in r.items() if k != "_anchor"} for r in rows]


def _unit_destinations(row, slot_by_id: dict[str, dict[str, Any]] | None = None, *, strict_badge_guard: bool = False):
    # A number can share a roomy text box; only guard narrow pedestal badges (<7.5u, <140pt) on multi-unit pages from 30+ char paragraphs.
    t_id = row.get("title", row.get("body"))
    b_id = row.get("body")
    if b_id is None and t_id is not None and strict_badge_guard and slot_by_id is not None and t_id in slot_by_id:
        tsl = slot_by_id[t_id]
        b_hi = float((tsl.get("budget_u") or [2.0, 10.0])[1])
        t_pt = float(tsl.get("max_pt") or 14.0)
        max_w = float((tsl.get("box_pt") or [0, 0, 100, 30])[2]) + float(tsl.get("free_right_pt") or 0.0)
        is_large_short_heading = t_pt >= 18.0 and b_hi <= 8.5
        if not is_large_short_heading and (b_hi >= 7.5 or max_w >= 210.0):
            b_id = t_id
    elif b_id is None:
        b_id = t_id
    m_id = row.get("metric")
    if m_id is None:
        m_id = row.get("body", row.get("title"))
    return {"title": t_id, "body": b_id, "metric": m_id}


def _content_photos(contract):
    return sorted((p for p in contract.get("replaceable_pics", [])
                   if p.get("role") == "content_photo" and not p.get("has_svg_blip")), key=_reading_order)


def _apply_elastic_slot_reflow(
    contract: dict[str, Any],
    slots: dict[str, Any],
    hidden: list[str],
    entry: dict[str, Any],
) -> None:
    """Widen cramped text boxes into open right whitespace, rebalance sparse cards, and prune orphan icons."""
    slot_by_id = {s["slot_id"]: s for s in contract.get("slots", []) if s.get("slot_id")}
    has_spatial = any("free_right_pt" in s for s in slot_by_id.values())
    if not has_spatial:
        return

    hidden_set = set(hidden)
    active_icons: set[int] = set()
    for sid in slots:
        sl = slot_by_id.get(sid)
        if sl:
            active_icons.update(int(x) for x in (sl.get("companion_pics") or []))
    for sid in hidden_set:
        sl = slot_by_id.get(sid)
        if sl:
            for p_idx in sl.get("companion_pics") or []:
                if int(p_idx) not in active_icons:
                    hp = entry.setdefault("hide_pics", [])
                    if int(p_idx) not in hp:
                        hp.append(int(p_idx))

    n_hidden_cards = sum(
        1 for sid in hidden_set
        if slot_by_id.get(sid, {}).get("role_hint") in ("card_title", "card_body", "kpi_value")
    )
    sparse_card_mode = n_hidden_cards >= 4

    for sid, cur_val in list(slots.items()):
        sl = slot_by_id.get(sid)
        if not sl or sl.get("single_char") or isinstance(cur_val, dict):
            continue
        txt = str(cur_val or "")
        if not txt.strip():
            continue
        b_lo, b_hi = (float(x) for x in (sl.get("budget_u") or [2.0, 12.0]))
        bx = sl.get("box_pt") or [0.0, 0.0, 120.0, 28.0]
        cur_w, cur_h = float(bx[2]), float(bx[3])
        free_r = float(sl.get("free_right_pt") or 0.0)
        free_b = float(sl.get("free_bottom_pt") or 0.0)
        pt = float(sl.get("max_pt") or 14.0)
        val_u = cjk_units(txt)

        dw = 0.0
        role_cur = sl.get("role_hint")
        is_toc_slide = str(contract.get("slide_communicative_role") or "") == "toc"
        allow_widen = is_toc_slide or role_cur in ("slide_title", "chapter_pill", "cover_title", "cover_subtitle", "closing_title", "closing_subtitle", "kpi_value", "card_title")
        is_ctr_hdr_role = role_cur in ("slide_title", "chapter_pill", "cover_title", "cover_subtitle", "closing_title", "closing_subtitle")
        is_kpi_pedestal = role_cur == "kpi_value" and cur_w <= 92.0
        is_sym_center = (is_ctr_hdr_role and abs((float(bx[0]) + cur_w * 0.5) - 480.0) <= 95.0) or is_kpi_pedestal
        min_free = min(free_r, max(0.0, float(bx[0]) - 24.0)) if is_sym_center else free_r
        eff_room = (min_free * 2.0) if is_sym_center else free_r
        kpi_tight = is_kpi_pedestal and cur_w < (val_u * pt * 1.25 + 28.0)
        # Never dw-expand multi-sentence paragraphs wrapped onto card_title/card_body across multi-column interiors
        if allow_widen and (is_toc_slide or is_ctr_hdr_role or is_kpi_pedestal or val_u <= 16.0):
            if (val_u > b_hi * 1.04 or kpi_tight) and eff_room >= 16.0:
                needed_w = val_u * max(13.0, min(32.0, pt * (1.25 if kpi_tight else 0.96))) + (28.0 if kpi_tight else 20.0)
                if needed_w > cur_w + 6.0:
                    dw = round(min(eff_room, needed_w - cur_w), 1)

        opts: dict[str, Any] = {}
        if dw >= 6.0:
            opts["dw"] = dw
            if is_sym_center:
                opts["dx"] = round(-dw * 0.5, 1)
                opts["algn"] = "ctr"

        eff_w = cur_w + dw
        is_single_line_role = (
            is_toc_slide
            or role_cur in ("closing_title", "closing_subtitle", "slide_title", "chapter_pill")
            or (role_cur == "card_title" and val_u <= 15.0 and pt >= 15.0)
        )
        if is_single_line_role and (val_u * pt * 1.10) > max(12.0, eff_w - 6.0):
            min_sl_pt = 22.0 if role_cur == "closing_title" and pt >= 36.0 else 11.5
            fit_pt = round(max(min_sl_pt, min(pt, (eff_w - 8.0) / max(1.0, val_u * 1.10))), 1)
            if fit_pt < pt - 0.4:
                opts["sz"] = fit_pt
        elif pt >= 18.0 and val_u > 15.0:
            # Donor heading box forced to carry multi-clause summary: size cleanly to 2-line caption
            fit_multi_pt = round(max(12.0, min(14.5, (eff_w * 2.05) / max(16.0, val_u * 1.12))), 1)
            opts["sz"] = fit_multi_pt

        if (
            sparse_card_mode
            and sl.get("role_hint") in ("card_title", "card_body")
            and free_b >= 95.0
            and cur_w >= 110.0
            and "sz" not in opts
        ):
            opts["dy"] = round(min(24.0, free_b * 0.18), 1)
            opts["dh"] = round(min(44.0, free_b * 0.35), 1)
            if dw < 6.0 and free_r >= 36.0:
                opts["dw"] = round(min(free_r * 0.65, 120.0), 1)
            if 10.5 <= pt <= 15.0:
                opts["sz"] = round(min(15.5, pt + 1.5), 1)
                opts["line_pct"] = 132

        if opts:
            slots[sid] = {"t": txt, **opts}
        elif txt != cur_val:
            slots[sid] = txt


def _bind_units(contract, slide, units, entry, photo_pack):
    slots = entry["slots"]
    hidden = entry["hide_slots"]
    unplaced = entry["unplaced"]
    slot_by_id = {s["slot_id"]: s for s in contract.get("slots", []) if s.get("slot_id")}
    has_spatial = any("free_right_pt" in s for s in slot_by_id.values())
    is_toc = slide.get("archetype") == "toc" or str(contract.get("slide_communicative_role") or "") == "toc"
    has_metrics = any(bool(u.get("metric")) for u in units)
    rows = _unit_rows(contract, exclude_sids=set(slots) | set(hidden), has_metrics=has_metrics)

    strict_pedestal_guard = has_spatial and not is_toc and len(units) >= 3
    for i, unit in enumerate(units):
        row = rows[i] if i < len(rows) else {}
        targets = _unit_destinations(row, slot_by_id if has_spatial else None, strict_badge_guard=strict_pedestal_guard)
        for field, sid in targets.items():
            value = unit[field]
            if not value:
                continue
            if is_toc and field == "body" and sid in slots and len(units) >= 5:
                tsl = slot_by_id.get(sid) or {}
                max_toc_w = float((tsl.get("box_pt") or [0, 0, 100, 28])[2]) + float(tsl.get("free_right_pt") or 0.0)
                if max_toc_w < 240.0:
                    continue
            if sid is None:
                if not has_spatial:
                    unplaced.append({"unit": i, "field": field, "reason": "capacity"})
            elif sid in slots:
                slots[sid] += ("  |  " if is_toc else ("：" if field == "body" else "  ")) + value
            else:
                slots[sid] = value

    # Populate remaining large summary headings (e.g. left/right group headers above pedestals) concisely instead of leaving empty holes
    unused_rows = [r for r in rows[len(units):] if "title" in r and r["title"] not in slots]
    if has_spatial and unused_rows and units and len(unused_rows) <= 2 and all("metric" not in r for r in unused_rows):
        for ui, r_rem in enumerate(unused_rows):
            sid_rem = r_rem["title"]
            sl_rem = slot_by_id.get(sid_rem) or {}
            b_hi_rem = float((sl_rem.get("budget_u") or [2.0, 8.0])[1])
            src_u = units[min(len(units) - 1, ui * max(1, len(units) // len(unused_rows)))]
            cand_txt = src_u.get("title") or slide.get("subtitle") or ""
            if cand_txt and b_hi_rem >= 4.5:
                slots[sid_rem] = _truncate_to_budget(cand_txt, max(b_hi_rem * 1.25, 10.0))

    if not units and rows and "body" in rows[0]:
        summary = _strip_md(slide.get("subtitle") or slide.get("takeaway"))
        if summary:
            slots[rows[0]["body"]] = summary
    hidden.extend(sid for row in rows for sid in row.values() if sid not in slots and sid not in hidden)
    _apply_elastic_slot_reflow(contract, slots, hidden, entry)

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
    kicker = _strip_md(slide_spec.get("kicker") or "")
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
    """Use each supplied cover field once, prioritizing hero font size & top y for the main title."""
    cover = [s for s in slots if s.get("role_hint", "").startswith("cover_") and not s.get("single_char")]
    if not cover:
        return {}

    def _is_logo_emblem(s):
        txt_s = (s.get("text") or "").strip()
        has_cjk = any("\u4e00" <= ch <= "\u9fff" for ch in txt_s)
        bx_s = s.get("box_pt") or [0.0, 0.0, 200.0, 60.0]
        is_centered_hero = has_cjk and abs((float(bx_s[0]) + float(bx_s[2]) * 0.5) - 480.0) <= 130.0
        if is_centered_hero:
            return False
        return float(s.get("max_pt") or 12.0) >= 48.0 and float(s.get("orig_u") or 10.0) <= 2.2

    def take(roles, *, prefer_hero: bool = False):
        for role in roles:
            candidates = [s for s in cover if s["role_hint"] == role and (prefer_hero or not _is_logo_emblem(s))]
            if not candidates and prefer_hero:
                candidates = [s for s in cover if s["role_hint"] == role]
            if candidates:
                if prefer_hero:
                    choice = max(
                        candidates,
                        key=lambda s: (
                            0 if _is_logo_emblem(s) else 1,
                            round(float(s.get("max_pt") or 24.0), 1),
                            -float(s["box_pt"][1]),
                            s["box_pt"][2] * s["box_pt"][3],
                        ),
                    )
                else:
                    choice = max(candidates, key=lambda s: s["box_pt"][2] * s["box_pt"][3])
                cover.remove(choice)
                return choice["slot_id"]

    title_id = take(("cover_title", "cover_subtitle", "cover_meta"), prefer_hero=True)
    content = {title_id: pools["title"]} if title_id else {}
    subtitle = pools["subtitle"] or _strip_md(brief.get("subtitle"))
    if subtitle and subtitle != pools["title"] and cover:
        sub_id = take(("cover_subtitle", "cover_title", "cover_meta"), prefer_hero=False)
        if sub_id:
            content[sub_id] = subtitle
    meta_targets = [s for s in cover if float(s.get("max_pt") or 14.0) < 26.0]
    for slot, value in zip(meta_targets, pools["meta_items"]):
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

    is_cover_slide = slide_spec.get("archetype") == "cover" or s_num == 1
    is_toc_slide = slide_spec.get("archetype") == "toc" or str(sl_contract.get("slide_communicative_role") or "") == "toc"
    is_closing_slide = slide_spec.get("archetype") == "closing" or (s_num == total_slides and total_slides >= 3)
    closing_cjk: list[str] = []
    for cand_src in (pools["title"], pools["subtitle"], _strip_md(brief.get("topic") or "")):
        for seg in re.split(r"[|｜/\s—\-:：]+", cand_src or ""):
            seg_cjk = [ch for ch in seg if "\u4e00" <= ch <= "\u9fff"]
            if len(seg_cjk) == 4:
                closing_cjk = seg_cjk
                break
        if closing_cjk:
            break
    if not closing_cjk:
        raw_t_cjk = [ch for ch in (pools["title"] or "") if "\u4e00" <= ch <= "\u9fff"]
        closing_cjk = raw_t_cjk[:4] if 4 <= len(raw_t_cjk) <= 6 else ["感", "谢", "指", "正"]
    closing_char_i = 0

    slots_out: dict[str, Any] = {}
    hero_cluster_handled: set[str] = set()
    hero_title_placed_in_cluster = False

    # Dynamic Cover Hero Reflow: merge or populate multi-box hero calligraphy clusters instead of deleting the spotlight title
    if is_cover_slide and pools["title"]:
        slot_lookup = {s["slot_id"]: s for s in sorted_slots}
        for cl in sl_contract.get("char_clusters") or []:
            c_ids = [str(cid) for cid in (cl.get("slot_ids") or []) if str(cid) in slot_lookup]
            c_slots = [slot_lookup[cid] for cid in c_ids]
            if len(c_slots) >= 2 and max(float(s.get("max_pt") or 0.0) for s in c_slots) >= 44.0 and min(float(s["box_pt"][1]) for s in c_slots) <= 210.0:
                clean_hero = re.sub(r"\s+", "", pools["title"])
                if len(clean_hero) == len(c_slots):
                    for c_sl, ch_val in zip(c_slots, clean_hero):
                        slots_out[c_sl["slot_id"]] = ch_val
                        hero_cluster_handled.add(c_sl["slot_id"])
                    hero_title_placed_in_cluster = True
                elif 2 <= len(clean_hero) <= 10:
                    min_x = min(float(s["box_pt"][0]) for s in c_slots)
                    max_r = max(float(s["box_pt"][0]) + float(s["box_pt"][2]) for s in c_slots)
                    min_y = min(float(s["box_pt"][1]) for s in c_slots)
                    max_h = max(float(s["box_pt"][3]) for s in c_slots)
                    max_orig_pt = max(float(s.get("max_pt") or 72.0) for s in c_slots)
                    cx = 480.0 if abs(((min_x + max_r) * 0.5) - 480.0) <= 120.0 else ((min_x + max_r) * 0.5)
                    t_sz = round(max(48.0, min(max_orig_pt, 94.0 - 4.8 * len(clean_hero))), 1)
                    t_w = round(min(880.0, max(max_r - min_x + 72.0, cjk_units(pools["title"]) * t_sz * 1.24 + 54.0)), 1)
                    t_x = round(max(40.0, min(920.0 - t_w, cx - t_w * 0.5)), 1)
                    t_h = round(max(max_h, t_sz * 1.32), 1)
                    slots_out[c_slots[0]["slot_id"]] = {
                        "t": pools["title"],
                        "box_pt": [t_x, round(min_y, 1), t_w, t_h],
                        "sz": t_sz,
                        "algn": "ctr",
                    }
                    hero_cluster_handled.add(c_slots[0]["slot_id"])
                    for extra_sl in c_slots[1:]:
                        hidden.append(extra_sl["slot_id"])
                        hero_cluster_handled.add(extra_sl["slot_id"])
                    hero_title_placed_in_cluster = True
                break

    if hero_title_placed_in_cluster:
        rem_pools = dict(pools)
        rem_pools["title"] = pools["subtitle"] or _strip_md(brief.get("subtitle")) or pools["kicker"]
        rem_pools["subtitle"] = pools["kicker"] if (pools["kicker"] and pools["kicker"] != rem_pools["title"]) else ""
        cover = _cover_content(sorted_slots, rem_pools, brief)
    else:
        cover = _cover_content(sorted_slots, pools, brief)

    # Pre-order horizontal single-char clusters (closing calligraphy & horizontal step digits) strictly left-to-right by x
    digit_sc = [
        sl for sl in sorted_slots
        if sl.get("single_char") and re.fullmatch(r"\d{1,2}", (sl.get("text") or "").strip())
    ]
    if len(digit_sc) >= 3:
        d_xs = sorted(float(s["box_pt"][0]) for s in digit_sc)
        if min(d_xs[k + 1] - d_xs[k] for k in range(len(d_xs) - 1)) >= 65.0:
            digit_sc_sorted = sorted(digit_sc, key=lambda s: float(s["box_pt"][0]))
            digit_rank = {s["slot_id"]: idx + 1 for idx, s in enumerate(digit_sc_sorted)}
        else:
            digit_rank = {}
    else:
        digit_rank = {}

    closing_sc_map: dict[str, str | None] = {}
    if is_closing_slide:
        cjk_sc = sorted(
            [
                sl for sl in sorted_slots
                if sl.get("single_char")
                and not re.fullmatch(r"\d{1,2}", (sl.get("text") or "").strip())
                and not (len((sl.get("text") or "").strip()) == 1 and (sl.get("text") or "").strip().isalpha() and ord((sl.get("text") or "").strip()[0]) < 128)
            ],
            key=lambda s: float(s["box_pt"][0]),
        )
        for ci_pos, c_sl in enumerate(cjk_sc):
            closing_sc_map[c_sl["slot_id"]] = closing_cjk[ci_pos] if ci_pos < len(closing_cjk) else None

    cluster_sc_ids = {
        str(cid)
        for cl in (sl_contract.get("char_clusters") or [])
        if len(cl.get("slot_ids") or []) >= 3
        for cid in (cl.get("slot_ids") or [])
    }
    has_dedicated_slide_title = any(sl.get("role_hint") == "slide_title" for sl in sorted_slots)
    primary_cover_hero_sid = next(iter(cover), None) if is_cover_slide and cover else None

    for sl in sorted_slots:
        sid = sl["slot_id"]
        if sid in hero_cluster_handled:
            continue
        role = sl.get("role_hint", "card_body")
        b_lo, b_hi = sl.get("budget_u", [2.0, 12.0])
        orig_text = (sl.get("text") or "").strip()

        if _is_decor_toc_label(sl, is_toc_slide):
            slots_out[sid] = orig_text or "CONTENTS"
            continue

        if sl.get("single_char"):
            if re.fullmatch(r"\d{1,2}", orig_text):
                eff_num = digit_rank.get(sid, num_idx)
                if eff_num > len(units) and (units or is_toc_slide):
                    hidden.append(sid)
                else:
                    slots_out[sid] = f"{eff_num:02d}" if len(orig_text) == 2 else str(eff_num)
                num_idx += 1
            elif is_toc_slide and orig_text in ("目", "录"):
                slots_out[sid] = orig_text
            elif len(orig_text) == 1 and orig_text.isalpha() and ord(orig_text[0]) < 128:
                slots_out[sid] = orig_text
            elif sid in closing_sc_map:
                ch_mapped = closing_sc_map[sid]
                if ch_mapped is not None:
                    slots_out[sid] = ch_mapped
                else:
                    hidden.append(sid)
            elif is_cover_slide or sl.get("semantic_role") == "unit_or_symbol" or (sid not in cluster_sc_ids and any("free_right_pt" in x for x in sorted_slots)):
                hidden.append(sid)
            else:
                if num_idx <= len(units) and units[num_idx - 1]["title"]:
                    slots_out[sid] = units[num_idx - 1]["title"][0]
                else:
                    hidden.append(sid)
                num_idx += 1
            continue

        if role in ("cover_title", "cover_subtitle", "cover_meta"):
            if sid in cover:
                c_val = cover[sid]
                sl_pt = float(sl.get("max_pt") or 16.0)
                bx_cov = sl.get("box_pt") or [160.0, 80.0, 640.0, 110.0]
                if sid == primary_cover_hero_sid and sl_pt >= 72.0 and float(sl.get("orig_u") or 4.0) <= 2.6 and cjk_units(c_val) > 2.4:
                    t_sz_cov = round(max(56.0, min(sl_pt, 110.0 - 6.8 * cjk_units(c_val))), 1)
                    t_w_cov = round(min(840.0, max(float(bx_cov[2]), cjk_units(c_val) * t_sz_cov * 1.25 + 48.0)), 1)
                    cx_cov = float(bx_cov[0]) + float(bx_cov[2]) * 0.5
                    t_x_cov = round(max(48.0, min(912.0 - t_w_cov, cx_cov - t_w_cov * 0.5)), 1)
                    slots_out[sid] = {
                        "t": c_val,
                        "box_pt": [t_x_cov, round(float(bx_cov[1]), 1), t_w_cov, round(float(bx_cov[3]), 1)],
                        "sz": t_sz_cov,
                        "algn": "ctr",
                    }
                elif sid != primary_cover_hero_sid and sl_pt >= 44.0:
                    slots_out[sid] = {"t": c_val, "sz": 28.0}
                else:
                    slots_out[sid] = c_val
            else:
                hidden.append(sid)
        elif role == "closing_title":
            slots_out[sid] = _truncate_to_budget(pools["title"] or "感谢各位专家评审指导", max(b_hi, 18.0))
        elif role == "closing_subtitle":
            slots_out[sid] = _truncate_to_budget(pools["subtitle"] or footer_txt, max(b_hi, 18.0))
        elif role == "chapter_pill":
            if has_dedicated_slide_title:
                ch_idx = min(max(0, len(pools["chapters"]) - 1), max(0, (s_num - 2) * max(1, len(pools["chapters"])) // max(1, total_slides - 2)))
                pill_txt = pools["chapters"][ch_idx] if pools["chapters"] else (pools["kicker"] or orig_text or pools["title"])
                slots_out[sid] = _truncate_to_budget(pill_txt, max(b_hi, 4.5))
            else:
                # Top centered HUD banner is the sole header on this slide: widen & tune sz so full un-chopped title stays single-line
                bx_p = sl.get("box_pt") or [380.0, 28.0, 200.0, 38.0]
                full_hdr = _truncate_to_budget(pools["title"], 20.0)
                hdr_u = cjk_units(full_hdr)
                if hdr_u <= b_hi * 1.08:
                    slots_out[sid] = full_hdr
                else:
                    fit_sz = round(max(16.5, min(22.0, 340.0 / max(10.0, hdr_u))), 1)
                    new_w = min(560.0, max(float(bx_p[2]), hdr_u * (fit_sz * 1.08) + 36.0))
                    cx_p = float(bx_p[0]) + float(bx_p[2]) * 0.5
                    slots_out[sid] = {
                        "t": full_hdr,
                        "box_pt": [round(cx_p - new_w * 0.5, 1), round(float(bx_p[1]), 1), round(new_w, 1), round(float(bx_p[3]), 1)],
                        "sz": fit_sz,
                        "algn": "ctr",
                    }
                title_assigned = True
        elif role == "slide_title":
            if not title_assigned:
                free_r_t = float(sl.get("free_right_pt") or 0.0)
                bx_t = sl.get("box_pt") or [40.0, 36.0, 360.0, 38.0]
                is_ctr_hdr = abs((float(bx_t[0]) + float(bx_t[2]) * 0.5) - 480.0) <= 95.0
                sym_room = min(free_r_t, max(0.0, float(bx_t[0]) - 36.0)) * 2.0 if is_ctr_hdr else free_r_t
                eff_title_cap = 20.0 if is_ctr_hdr else max(b_hi * (1.0 + min(1.4, sym_room / max(80.0, float(bx_t[2])))), 16.0)
                t_clean = _truncate_to_budget(pools["title"], eff_title_cap)
                t_u = cjk_units(t_clean)
                if t_u > b_hi * 1.06 and sym_room >= 24.0:
                    fit_sz_t = round(max(16.5, min(22.0, 350.0 / max(10.0, t_u))), 1) if is_ctr_hdr else float(sl.get("max_pt") or 22.0)
                    need_dw = min(sym_room, max(12.0, t_u * (fit_sz_t * 1.08) + 32.0 - float(bx_t[2])))
                    dw_v = round(max(12.0, need_dw), 1)
                    if is_ctr_hdr:
                        slots_out[sid] = {
                            "t": t_clean,
                            "dx": round(-dw_v * 0.5, 1),
                            "dw": dw_v,
                            "sz": fit_sz_t,
                            "algn": "ctr",
                        }
                    else:
                        slots_out[sid] = {"t": t_clean, "dw": dw_v}
                else:
                    slots_out[sid] = t_clean
                title_assigned = True
            elif pools["kicker"]:
                slots_out[sid] = _truncate_to_budget(pools["kicker"], max(b_hi, 10.0))
            else:
                hidden.append(sid)
        elif role == "slide_kicker":
            if pools["kicker"]:
                slots_out[sid] = _truncate_to_budget(pools["kicker"], max(b_hi, 8.0))
            else:
                hidden.append(sid)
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
    "cobalt_light": (195.0, 248.0),
    "cyan_biotech": (165.0, 212.0),
    "emerald_cyber": (105.0, 175.0),
    "emerald_fresh": (110.0, 178.0),
    "violet_cyber": (245.0, 315.0),
    "warm_consumer": (8.0, 52.0),
    "black_gold": (24.0, 56.0),
    "crimson_red": (336.0, 20.0),
}


def resolve_recolor_from_band(
    resolved_style: str,
    anchor_fam: str | None,
    measured_hue: float | None,
) -> str | None:
    """Return source color band when anchor hue or family mismatches `resolved_style`."""
    if measured_hue is not None and resolved_style in _EXPECTED_STYLE_HUE_BAND:
        lo, hi = _EXPECTED_STYLE_HUE_BAND[resolved_style]
        mh = float(measured_hue) % 360.0
        in_band = (lo <= mh <= hi) if lo <= hi else (mh >= lo or mh <= hi)
        if not in_band:
            if 180.0 <= mh <= 260.0:
                return "blue"
            if 90.0 <= mh < 180.0:
                return "green"
            if 260.0 < mh <= 330.0:
                return "violet"
            if mh < 90.0 or mh > 330.0:
                return "all_cool"
            return infer_source_band(anchor_fam or "")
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

    scenes: list[str] = []
    scene_reqs: list[dict[str, Any]] = []
    for s in raw_slides:
        arch = str(s.get("archetype", ""))
        sc = "comparison_table" if s.get("table") and arch not in ("cover", "toc", "closing") else _ARCHETYPE_TO_SCENE.get(arch, "pain_points")
        scenes.append(sc)
        req: dict[str, Any] = {"scene": sc}
        n_u = len(s.get("units") or [])
        if arch in ("process", "process_flow", "process_workflow") and n_u >= 3:
            req["min_items"] = n_u
            req["max_items"] = n_u
            req["relation"] = "sequential_flow"
        elif n_u >= 2 and sc not in ("cover", "toc", "closing"):
            req["min_items"] = n_u
            req["max_items"] = n_u
        if sc not in ("cover", "toc", "closing"):
            req["needs_chart"] = bool(s.get("chart"))
            if s.get("chart"):
                req["target_charts"] = 1
        scene_reqs.append(req)
    if not scenes:
        scenes = ["cover", "toc", "pain_points", "tech_architecture", "closing"]
        raw_slides = [{"title": topic, "archetype": scene} for scene in scenes]
        scene_reqs = [{"scene": sc} for sc in scenes]

    resolved_cache = Path(cache_dir) if cache_dir else None
    with tempfile.TemporaryDirectory(prefix="openppt_tpl_") as tmp_d:
        tmp_root = Path(tmp_d)
        if eff_mode == "flagship_3d":
            plan = plan_flagship_deck(topic, style=eff_style, scenes=scenes, scene_requirements=scene_reqs, cache_dir=resolved_cache)
            recipe = materialize_flagship_plan(plan, cache_dir=resolved_cache)
        else:
            plan = plan_scientific_deck(topic, palette=eff_style, scenes=scenes, scene_requirements=scene_reqs, cache_dir=resolved_cache)
            recipe = materialize_scientific_plan(plan, cache_dir=resolved_cache)

        assembled_p = tmp_root / "assembled.pptx"
        harmonized_p = tmp_root / "harmonized.pptx"
        target_out = Path(out_path) if out_path is not None else (tmp_root / "final.pptx")

        recipe["out_pptx"] = str(assembled_p)
        compose_pure_ooxml(recipe, assembled_p)
        initial = extract_slot_contract(assembled_p)
        raw_slides, sequence, origins = _paginate_units(raw_slides, recipe["sequence"], initial["slides"])
        if len(sequence) != len(recipe["sequence"]):
            recipe["sequence"] = sequence
            compose_pure_ooxml(recipe, assembled_p)

        h_spec = auto_build_harmonize_spec(assembled_p, recipe["sequence"], chapters=chapters or None, mode=eff_mode)
        harmonize_assembled_shell(assembled_p, harmonized_p, h_spec)
        hue_stats = align_donor_slides_to_anchor_hue(
            harmonized_p,
            harmonized_p,
            recipe["sequence"],
            min_hue_diff_deg=14.0 if eff_mode == "flagship_3d" else 35.0,
        )

        # Recolor when anchor family mismatches or measured anchor hue lies outside target style band
        anc_fam = recipe.get("anchor_color_family")
        work_p = harmonized_p
        from_band = (
            resolve_recolor_from_band(eff_style, anc_fam, (hue_stats or {}).get("anchor_hue"))
            if eff_mode == "flagship_3d" and eff_style in _MODE_COLOR_TO_STYLE.values()
            else None
        )
        if from_band is not None:
            recol_p = tmp_root / "recolored.pptx"
            recolor_pptx_full_stack(harmonized_p, recol_p, to_style=eff_style, from_band=from_band)
            work_p = recol_p

        contract = extract_slot_contract(work_p)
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

        # Synchronize chapter nav tabs consistently when contract discovered sync_groups
        sync_rw: dict[str, str] = {}
        for gi, grp in enumerate(contract.get("sync_groups", [])):
            if chapters and gi < len(chapters) and grp.get("orig_u", 0) <= 14:
                sync_rw[grp["group_id"]] = _truncate_to_budget(chapters[gi], grp["budget_u"][1])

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

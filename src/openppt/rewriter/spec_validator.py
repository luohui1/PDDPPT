"""Validate and deterministically autofix external AI rewrite specs against slot contracts."""
from __future__ import annotations

import copy
import json
from pathlib import Path
import re
from typing import Any, Optional

from ..palettes import relative_luminance, wcag_contrast
from .slot_contract import cjk_units

_MIDDLE_DOT_RE = re.compile(r"[ \t]*[\u00b7\u30fb]+[ \t]*")
_HEX6_RE = re.compile(r"^[0-9A-Fa-f]{6}$")
_CJK_TOKEN_RE = re.compile(r"[\u4e00-\u9fff]{3,12}")
_LATIN_TOKEN_RE = re.compile(r"\b[A-Za-z][A-Za-z0-9]{3,20}\b")
_VALID_ALIGNS: set[str] = {"l", "ctr", "r", "just", "dist", "left", "center", "right"}

_BUILTIN_FORBIDDEN: tuple[str, ...] = (
    "在此输入",
    "点击添加",
    "单击此处",
    "请输入",
    "这里输入",
    "更换文字",
    "添加小标题",
    "添加文本",
    "添加内容",
    "文字是您思想的提炼",
    "请在此处输入",
    "半刻不晚",
    "寻创设计",
    "慧灵办公",
    "熊猫办公",
    "摄图网",
    "千图网",
    "千库网",
    "包图网",
    "稻壳儿",
    "优品PPT",
    "第一PPT",
    "某某科技",
    "某某大学",
    "某某学院",
    "YOUR LOGO",
    "Lorem ipsum",
    "LOGO HERE",
)

_GENERIC_DECK_WORDS: set[str] = {
    "pptx",
    "ppt",
    "template",
    "demo",
    "deck",
    "slide",
    "slides",
    "科技",
    "蓝色",
    "黑色",
    "红色",
    "绿色",
    "紫色",
    "青色",
    "金色",
    "商业",
    "路演",
    "答辩",
    "汇报",
    "项目",
    "计划",
    "方案",
    "创新",
    "创赛",
    "模板",
    "通用",
    "学术",
    "科研",
    "医疗",
    "生物",
    "智能",
    "数字",
    "新能源",
}


def _safe_int(val: Any) -> Optional[int]:
    try:
        return int(val)
    except (TypeError, ValueError):
        return None


def _box_intersection_area(
    a: tuple[float, float, float, float],
    b: tuple[float, float, float, float],
) -> float:
    x0 = max(a[0], b[0])
    y0 = max(a[1], b[1])
    x1 = min(a[0] + a[2], b[0] + b[2])
    y1 = min(a[1] + a[3], b[1] + b[3])
    if x1 <= x0 or y1 <= y0:
        return 0.0
    return (x1 - x0) * (y1 - y0)


def _load_dict(obj: dict[str, Any] | str | Path) -> dict[str, Any]:
    if isinstance(obj, (str, Path)):
        return json.loads(Path(obj).read_text(encoding="utf-8"))
    return obj


def _replace_middle_dots(text: str) -> str:
    replaced = _MIDDLE_DOT_RE.sub(" | ", text)
    if text and not text[0].isspace() and text[0] in ("\u00b7", "\u30fb"):
        replaced = replaced.lstrip(" |")
    if text and not text[-1].isspace() and text[-1] in ("\u00b7", "\u30fb"):
        replaced = replaced.rstrip(" |")
    return replaced


def _extract_slot_text(val: Any) -> tuple[str, bool]:
    """Return `(flattened_text, is_hidden_via_dict)` for a slot spec value."""
    if isinstance(val, dict):
        if val.get("hide"):
            return ("", True)
        t_val = val.get("t")
        if t_val is None and "text" in val:
            t_val = val.get("text")
        if isinstance(t_val, list):
            return ("\n".join(str(x) for x in t_val), False)
        if isinstance(t_val, dict):
            return ("\n".join(str(v) for v in t_val.values()), False)
        return ("" if t_val is None else str(t_val), False)
    if isinstance(val, list):
        return ("\n".join(str(x) for x in val), False)
    if val is None:
        return ("", False)
    return (str(val), False)


def _simplify_slot_dict_inplace(container: dict[Any, Any], key: Any) -> None:
    """Simplify `{\"t\": val}` to plain `val` once style overrides are stripped."""
    item = container.get(key)
    if isinstance(item, dict) and set(item.keys()) == {"t"}:
        container[key] = item["t"]


def _scrub_middle_dots_in_spec(
    cleaned: dict[str, Any],
    *,
    autofix: bool,
    autofix_log: list[dict[str, Any]],
    errors: list[dict[str, Any]],
) -> int:
    fixed = 0

    def _check_str(val: str, loc: str) -> str:
        nonlocal fixed
        count = val.count("\u00b7") + val.count("\u30fb")
        if count == 0:
            return val
        if autofix:
            new_val = _replace_middle_dots(val)
            fixed += count
            autofix_log.append({
                "action": "middle_dots_fixed",
                "location": loc,
                "before": val,
                "after": new_val,
            })
            return new_val
        errors.append({
            "type": "middle_dot",
            "location": loc,
            "message": f"Forbidden middle-dot character in {loc}: {val!r}",
        })
        return val

    def _walk(node: Any, loc: str, skip_key: Optional[str] = None) -> Any:
        if isinstance(node, str):
            return _check_str(node, loc)
        if isinstance(node, list):
            return [_walk(item, f"{loc}[{i}]") for i, item in enumerate(node)]
        if isinstance(node, dict):
            for k in list(node.keys()):
                if k == skip_key:
                    continue
                if loc == "root" and k in ("contract", "out_pptx", "mode", "style", "font_profile", "extra_forbidden"):
                    continue
                if loc.endswith(".pics") and isinstance(node[k], str):
                    continue
                if (".pics." in loc or ".pics[" in loc) and k in (
                    "src", "path", "file", "component", "kind", "asset_kind", "fit", "blend", "blend_mode"
                ):
                    continue
                node[k] = _walk(node[k], f"{loc}.{k}")
            return node
        return node

    _walk(cleaned, "root")
    return fixed


def _extract_anchor_brand_tokens(contract: dict[str, Any], topic_str: str) -> list[str]:
    """Derive obvious donor project/brand tokens from `anchor_deck` and `detected_donor_brands`."""
    candidates: list[str] = []
    anchor = contract.get("anchor_deck")
    raw_names: list[str] = []
    if isinstance(anchor, dict):
        if anchor.get("name"):
            raw_names.append(str(anchor["name"]))
        if anchor.get("rel"):
            raw_names.append(Path(str(anchor["rel"])).stem)
    elif isinstance(anchor, str) and anchor.strip():
        raw_names.append(Path(anchor.strip()).stem)

    for raw in raw_names:
        stem = re.sub(r"^\d+[-_.\s]*", "", raw.strip())
        if stem:
            candidates.append(stem)
        for tok in re.split(r"[-_/\\|()（）\[\]\s]+", stem):
            tok = tok.strip()
            if tok:
                candidates.append(tok)

    for brand in contract.get("detected_donor_brands") or []:
        b_str = str(brand).strip()
        if not b_str or b_str.startswith("logo:"):
            continue
        candidates.append(b_str)

    topic_low = topic_str.lower()
    seen: set[str] = set()
    out: list[str] = []
    for cand in candidates:
        c_low = cand.lower()
        is_ascii = all(ord(ch) < 128 for ch in cand)
        if (is_ascii and len(cand) < 4) or (not is_ascii and len(cand) < 2):
            continue
        if c_low in _GENERIC_DECK_WORDS:
            continue
        if c_low in topic_low:
            continue
        if c_low not in seen:
            seen.add(c_low)
            out.append(cand)
    return out


def _collect_all_spec_texts(spec: dict[str, Any]) -> list[tuple[str, str]]:
    """Collect `(location, text)` across title, sync_groups, slides.slots, charts, and tables."""
    items: list[tuple[str, str]] = []
    if spec.get("title"):
        items.append(("title", str(spec["title"])))
    for gid, val in (spec.get("sync_groups") or {}).items():
        txt, hidden = _extract_slot_text(val)
        if not hidden and txt:
            items.append((f"sync_groups.{gid}", txt))

    raw_slides = spec.get("slides")
    slide_pairs: list[tuple[int, dict[str, Any]]] = []
    if isinstance(raw_slides, dict):
        for sk, sv in raw_slides.items():
            s_no = _safe_int(sk)
            if s_no is not None and isinstance(sv, dict):
                slide_pairs.append((s_no, sv))
    elif isinstance(raw_slides, list):
        for sv in raw_slides:
            if isinstance(sv, dict) and sv.get("slide") is not None:
                s_no = _safe_int(sv["slide"])
                if s_no is not None:
                    slide_pairs.append((s_no, sv))

    for s_no, sv in slide_pairs:
        hide_slots = {str(x) for x in (sv.get("hide_slots") or [])}
        for sid, sval in (sv.get("slots") or {}).items():
            if str(sid) in hide_slots:
                continue
            txt, hidden = _extract_slot_text(sval)
            if not hidden and txt:
                items.append((f"slides.{s_no}.slots.{sid}", txt))
        hide_charts = {hc for hc in (_safe_int(x) for x in (sv.get("hide_charts") or [])) if hc is not None}
        for cid, cval in (sv.get("charts") or {}).items():
            ci = _safe_int(cid)
            if ci is not None and ci in hide_charts:
                continue
            if not isinstance(cval, dict):
                continue
            for field in ("title", "unit", "peak_callout"):
                if isinstance(cval.get(field), str) and cval[field]:
                    items.append((f"slides.{s_no}.charts.{cid}.{field}", cval[field]))
            for cat in cval.get("categories") or []:
                items.append((f"slides.{s_no}.charts.{cid}.categories", str(cat)))
            raw_ser = cval.get("series")
            if isinstance(raw_ser, dict):
                for s_name in raw_ser:
                    items.append((f"slides.{s_no}.charts.{cid}.series", str(s_name)))
            elif isinstance(raw_ser, list):
                for ser in raw_ser:
                    if isinstance(ser, dict) and ser.get("name"):
                        items.append((f"slides.{s_no}.charts.{cid}.series", str(ser["name"])))
        hide_tables = {ht for ht in (_safe_int(x) for x in (sv.get("hide_tables") or [])) if ht is not None}
        for tid, tval in (sv.get("tables") or {}).items():
            ti = _safe_int(tid)
            if ti is not None and ti in hide_tables:
                continue
            cells = tval.get("cells") if isinstance(tval, dict) else tval
            if isinstance(cells, list):
                for r in cells:
                    if isinstance(r, list):
                        for cell in r:
                            txt, _ = _extract_slot_text(cell)
                            if txt:
                                items.append((f"slides.{s_no}.tables.{tid}", txt))
            elif isinstance(cells, dict):
                for cell in cells.values():
                    txt, _ = _extract_slot_text(cell)
                    if txt:
                        items.append((f"slides.{s_no}.tables.{tid}", txt))
        hide_pics = {hp for hp in (_safe_int(x) for x in (sv.get("hide_pics") or [])) if hp is not None}
        for pid, pv in (sv.get("pics") or {}).items():
            pi = _safe_int(pid)
            if (pi is not None and pi in hide_pics) or not isinstance(pv, dict) or pv.get("hide"):
                continue
            props_val = pv.get("props")
            if isinstance(props_val, dict):
                stack: list[tuple[str, Any]] = [(f"slides.{s_no}.pics.{pid}.props", props_val)]
                while stack:
                    cur_loc, cur_node = stack.pop()
                    if isinstance(cur_node, str) and cur_node.strip():
                        items.append((cur_loc, cur_node))
                    elif isinstance(cur_node, list):
                        for idx_i, elem in enumerate(cur_node):
                            stack.append((f"{cur_loc}[{idx_i}]", elem))
                    elif isinstance(cur_node, dict):
                        for ck, cv in cur_node.items():
                            stack.append((f"{cur_loc}.{ck}", cv))
        for mi, cm in enumerate(sv.get("craft_motifs") or []):
            if not isinstance(cm, dict):
                continue
            for ii, m_item in enumerate(cm.get("items") or []):
                if not isinstance(m_item, dict):
                    continue
                for fk in ("badge", "title", "body", "metric"):
                    val = m_item.get(fk)
                    if isinstance(val, str) and val.strip():
                        items.append((f"slides.{s_no}.craft_motifs[{mi}].items[{ii}].{fk}", val))
                for bi, b_val in enumerate(m_item.get("bullets") or []):
                    if isinstance(b_val, str) and b_val.strip():
                        items.append((f"slides.{s_no}.craft_motifs[{mi}].items[{ii}].bullets[{bi}]", b_val))
    return items


def validate_and_autofix_rewrite_spec(
    contract: dict[str, Any],
    spec: dict[str, Any],
    *,
    mode: str = "flagship_3d",
    autofix: bool = True,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Validate an AI-generated rewrite spec against a slot contract and apply safe style autofixes.

    Returns `(cleaned_spec, report)` where `report` contains `valid`, `errors`, `warnings`,
    `autofixes`, and `autofix_log`.
    """
    c_data = _load_dict(contract)
    cleaned = copy.deepcopy(_load_dict(spec))
    eff_mode = "scientific" if mode == "scientific" else "flagship_3d"

    errors: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    agent_guidance: list[dict[str, Any]] = []
    autofixes: dict[str, int] = {
        "middle_dots_fixed": 0,
        "style_overrides_stripped": 0,
        "low_contrast_col_stripped": 0,
        "extreme_sz_clamped": 0,
        "decorative_chart_skipped": 0,
        "paired_unit_cleared": 0,
        "char_cluster_stutter_fixed": 0,
        "colliding_visual_card_stripped": 0,
    }
    autofix_log: list[dict[str, Any]] = []

    # 1. Strip or flag middle dots across all spec text fields
    autofixes["middle_dots_fixed"] = _scrub_middle_dots_in_spec(
        cleaned,
        autofix=autofix,
        autofix_log=autofix_log,
        errors=errors,
    )

    # Index slide entries while preserving caller's dict/list structure
    raw_slides = cleaned.get("slides")
    if raw_slides is None:
        raw_slides = {}
        cleaned["slides"] = raw_slides

    slide_spec_by_no: dict[int, dict[str, Any]] = {}
    if isinstance(raw_slides, dict):
        for sk, sv in raw_slides.items():
            s_no = _safe_int(sk)
            if s_no is not None and isinstance(sv, dict):
                slide_spec_by_no[s_no] = sv
    elif isinstance(raw_slides, list):
        for sv in raw_slides:
            if isinstance(sv, dict) and sv.get("slide") is not None:
                s_no = _safe_int(sv["slide"])
                if s_no is not None:
                    slide_spec_by_no[s_no] = sv

    scene_by_slide: dict[int, str] = {}
    for sc in c_data.get("slide_scenes") or []:
        if isinstance(sc, dict) and sc.get("slide") is not None:
            s_no = _safe_int(sc["slide"])
            if s_no is not None:
                scene_by_slide[s_no] = str(sc.get("target_scene") or "").strip().lower()

    # Index sync_groups coverage & validate sync_group budgets
    sync_group_defs = {
        str(g["group_id"]): g
        for g in (c_data.get("sync_groups") or [])
        if isinstance(g, dict) and g.get("group_id")
    }
    spec_sync = cleaned.get("sync_groups") or {}
    active_sync_slots: dict[tuple[int, str], str] = {}
    for gid, sg_val in spec_sync.items():
        g_def = sync_group_defs.get(str(gid))
        if not g_def:
            continue
        for occ in g_def.get("occurrences") or []:
            active_sync_slots[(int(occ["slide"]), str(occ["slot_id"]))] = str(gid)
        sg_text, sg_hidden = _extract_slot_text(sg_val)
        if not sg_hidden:
            b_range = g_def.get("budget_u") or [1.0, 999.0]
            lo_u, hi_u = float(b_range[0]), float(b_range[1])
            val_u = cjk_units(sg_text)
            if val_u < lo_u:
                errors.append({
                    "type": "budget_underflow",
                    "sync_group": gid,
                    "units": val_u,
                    "budget_u": [lo_u, hi_u],
                    "message": f"sync_group {gid} is too short ({val_u}u < {lo_u}u).",
                })
            elif hi_u < val_u <= hi_u * 1.15:
                warnings.append({
                    "type": "budget_soft_overflow",
                    "sync_group": gid,
                    "units": val_u,
                    "budget_u": [lo_u, hi_u],
                    "message": f"sync_group {gid} slightly exceeds budget ({val_u}u > {hi_u}u).",
                })
            elif val_u > hi_u * 1.15:
                lines = [ln.strip() for ln in sg_text.split("\n") if ln.strip()]
                is_concise_ml = (
                    len(lines) >= 2
                    and max((cjk_units(ln) for ln in lines), default=0.0) <= hi_u * 1.15
                    and val_u <= hi_u * 1.65
                )
                target_bucket = warnings if is_concise_ml else errors
                target_bucket.append({
                    "type": "budget_concise_multiline" if is_concise_ml else "budget_overflow",
                    "sync_group": gid,
                    "units": val_u,
                    "budget_u": [lo_u, hi_u],
                    "message": f"sync_group {gid} exceeds budget ({val_u}u > {hi_u}u * 1.15).",
                })

    total_slots = 0
    covered_slots = 0
    required_photos = 0

    # 2. Per-slide validation and deterministic autofixes
    for sl_contract in c_data.get("slides") or []:
        slide_no = int(sl_contract.get("slide", 0))
        sl_spec = slide_spec_by_no.get(slide_no)
        if sl_spec is None:
            sl_spec = {}
        sl_slots = sl_spec.get("slots") if isinstance(sl_spec.get("slots"), dict) else {}
        hide_slots = {str(x) for x in (sl_spec.get("hide_slots") or [])} | {
            str(x) for x in (sl_spec.get("hide_shapes") or [])
        }
        slide_scene = scene_by_slide.get(slide_no, str(sl_contract.get("target_scene") or "").strip().lower())

        contract_slots = sl_contract.get("slots") or []
        contract_slots_by_id = {str(s["slot_id"]): s for s in contract_slots if isinstance(s, dict) and s.get("slot_id")}
        autofixed_unit_slots: set[str] = set()
        cleared_hero_slots: set[str] = set()

        def _ensure_slide_slots_dict() -> dict[str, Any]:
            nonlocal sl_spec, sl_slots
            if slide_no not in slide_spec_by_no:
                if isinstance(raw_slides, dict):
                    sl_spec = {"slots": {}}
                    raw_slides[str(slide_no)] = sl_spec
                elif isinstance(raw_slides, list):
                    sl_spec = {"slide": slide_no, "slots": {}}
                    raw_slides.append(sl_spec)
                slide_spec_by_no[slide_no] = sl_spec
            if not isinstance(sl_spec.get("slots"), dict):
                sl_spec["slots"] = {}
            sl_slots = sl_spec["slots"]
            return sl_slots

        if autofix:
            for slot in contract_slots:
                if slot.get("semantic_role") != "hero_number" or not slot.get("paired_unit_slot"):
                    continue
                hero_sid = str(slot["slot_id"])
                hero_idx = str(slot.get("shape_idx")) if slot.get("shape_idx") is not None else ""
                unit_sid = str(slot["paired_unit_slot"])
                unit_meta = contract_slots_by_id.get(unit_sid, {})
                unit_idx = str(unit_meta.get("shape_idx")) if unit_meta.get("shape_idx") is not None else ""
                unit_orig = str(slot.get("paired_unit_text") or unit_meta.get("text") or "").strip()

                unit_key = unit_sid if unit_sid in sl_slots else (unit_idx if unit_idx and unit_idx in sl_slots else None)
                unit_in_hide = (unit_sid in hide_slots) or (bool(unit_idx) and unit_idx in hide_slots)
                unit_in_sync = (slide_no, unit_sid) in active_sync_slots
                unit_overridden = (unit_key is not None) or unit_in_hide or unit_in_sync

                hero_hidden = (hero_sid in hide_slots) or (bool(hero_idx) and hero_idx in hide_slots)
                hero_key = hero_sid if hero_sid in sl_slots else (hero_idx if hero_idx and hero_idx in sl_slots else None)
                hero_txt: Optional[str] = None
                if hero_key is not None:
                    hero_txt, h_dict_hide = _extract_slot_text(sl_slots[hero_key])
                    hero_hidden = hero_hidden or h_dict_hide
                elif (slide_no, hero_sid) in active_sync_slots:
                    gid = active_sync_slots[(slide_no, hero_sid)]
                    hero_txt, h_dict_hide = _extract_slot_text(spec_sync.get(gid))
                    hero_hidden = hero_hidden or h_dict_hide

                hero_stripped = (hero_txt or "").strip()
                is_hero_cleared = hero_hidden or (hero_txt is not None and hero_stripped == "")
                unit_suffixes = tuple(dict.fromkeys([u for u in (unit_orig, "%", "倍", "x", "X", "+") if u]))
                has_unit_suffix = bool(hero_stripped) and any(hero_stripped.endswith(suf) for suf in unit_suffixes)

                should_clear = False
                reason = ""
                if is_hero_cleared:
                    if not unit_overridden:
                        should_clear = True
                        reason = "hero_cleared_or_hidden"
                    elif unit_key is not None and not unit_in_hide:
                        cur_u_txt, cur_u_hide = _extract_slot_text(sl_slots[unit_key])
                        if not cur_u_hide and cur_u_txt.strip() == unit_orig and unit_orig:
                            should_clear = True
                            reason = "hero_cleared_orphan_unit"
                elif has_unit_suffix and not unit_overridden:
                    should_clear = True
                    reason = "unit_already_in_hero_value"

                if should_clear:
                    dst_slots = _ensure_slide_slots_dict()
                    dst_slots[unit_key or unit_sid] = ""
                    autofixed_unit_slots.add(unit_sid)
                    if is_hero_cleared:
                        cleared_hero_slots.add(hero_sid)
                    autofixes["paired_unit_cleared"] += 1
                    autofix_log.append({
                        "action": "paired_unit_cleared",
                        "slide": slide_no,
                        "hero_slot": hero_sid,
                        "unit_slot": unit_sid,
                        "reason": reason,
                    })

        slot_resolved_texts: dict[str, str] = {}
        slide_total_u = 0.0
        over_budget_135_sids: list[str] = []

        for slot in contract_slots:
            total_slots += 1
            sid = str(slot["slot_id"])
            idx_key = str(slot.get("shape_idx")) if slot.get("shape_idx") is not None else ""

            if sid in hide_slots or (idx_key and idx_key in hide_slots):
                covered_slots += 1
                continue

            matched_key: Optional[str] = None
            if sid in sl_slots:
                matched_key = sid
            elif idx_key and idx_key in sl_slots:
                matched_key = idx_key

            if matched_key is None:
                if (slide_no, sid) in active_sync_slots:
                    covered_slots += 1
                    gid = active_sync_slots[(slide_no, sid)]
                    sg_txt, _ = _extract_slot_text(spec_sync.get(gid))
                    slot_resolved_texts[sid] = sg_txt
                else:
                    errors.append({
                        "type": "unmapped_slot",
                        "slide": slide_no,
                        "slot_id": sid,
                        "message": f"Slide {slide_no} slot {sid} is not mapped in slots, hide_slots, or sync_groups.",
                    })
                continue

            covered_slots += 1
            raw_val = sl_slots[matched_key]
            text_val, is_dict_hidden = _extract_slot_text(raw_val)
            if is_dict_hidden:
                continue
            slot_resolved_texts[sid] = text_val

            # Deterministic style-protection & override integrity validation on dict overrides
            if isinstance(raw_val, dict):
                if "col" in raw_val and raw_val.get("col") is not None:
                    raw_col_check = str(raw_val.get("col") or "").strip().lstrip("#")
                    if not _HEX6_RE.match(raw_col_check):
                        errors.append({
                            "type": "invalid_override",
                            "slide": slide_no,
                            "slot_id": sid,
                            "field": "col",
                            "value": raw_val.get("col"),
                            "message": f"Slot {sid} has invalid hex color override {raw_val.get('col')!r}.",
                        })
                if "sz" in raw_val and raw_val.get("sz") is not None:
                    try:
                        sz_num = float(raw_val["sz"])
                    except (TypeError, ValueError):
                        sz_num = -1.0
                    if sz_num <= 0.0:
                        errors.append({
                            "type": "invalid_override",
                            "slide": slide_no,
                            "slot_id": sid,
                            "field": "sz",
                            "value": raw_val.get("sz"),
                            "message": f"Slot {sid} has invalid font size override {raw_val.get('sz')!r}.",
                        })
                if "algn" in raw_val and raw_val.get("algn") is not None:
                    if str(raw_val.get("algn") or "").strip() not in _VALID_ALIGNS:
                        errors.append({
                            "type": "invalid_override",
                            "slide": slide_no,
                            "slot_id": sid,
                            "field": "algn",
                            "value": raw_val.get("algn"),
                            "message": f"Slot {sid} has invalid alignment override {raw_val.get('algn')!r}.",
                        })

                preserve_rec = bool(slot.get("preserve_style_recommended") or slot.get("has_grad_fill"))
                if "col" in raw_val:
                    if preserve_rec:
                        if autofix:
                            old_col = raw_val.pop("col")
                            autofixes["style_overrides_stripped"] += 1
                            autofix_log.append({
                                "action": "style_overrides_stripped",
                                "slide": slide_no,
                                "slot_id": sid,
                                "removed_col": old_col,
                            })
                            _simplify_slot_dict_inplace(sl_slots, matched_key)
                        else:
                            warnings.append({
                                "type": "style_override_on_preserved_slot",
                                "slide": slide_no,
                                "slot_id": sid,
                                "message": f"Slot {sid} recommends preserving donor styling; avoid overriding 'col'.",
                            })
                    else:
                        col_hex = str(raw_val.get("col") or "").strip().lstrip("#").upper()
                        raw_fill = slot.get("fill_hex")
                        bg_hex: Optional[str] = None
                        if isinstance(raw_fill, str) and _HEX6_RE.match(raw_fill.strip().lstrip("#")):
                            bg_hex = raw_fill.strip().lstrip("#").upper()
                        elif eff_mode == "flagship_3d":
                            bg_hex = "061229"

                        if bg_hex is not None and _HEX6_RE.match(col_hex):
                            ratio = wcag_contrast(col_hex, bg_hex)
                            if ratio < 3.0:
                                safer_hex = (
                                    "#F8FAFC"
                                    if wcag_contrast("F8FAFC", bg_hex) >= wcag_contrast("0F172A", bg_hex)
                                    else "#0F172A"
                                )
                                if autofix:
                                    old_col = raw_val.pop("col")
                                    autofixes["low_contrast_col_stripped"] += 1
                                    autofix_log.append({
                                        "action": "low_contrast_col_stripped",
                                        "slide": slide_no,
                                        "slot_id": sid,
                                        "removed_col": old_col,
                                        "backdrop_hex": bg_hex,
                                        "contrast": round(ratio, 2),
                                    })
                                    _simplify_slot_dict_inplace(sl_slots, matched_key)
                                else:
                                    errors.append({
                                        "type": "low_contrast_col",
                                        "slide": slide_no,
                                        "slot_id": sid,
                                        "col": col_hex,
                                        "backdrop_hex": bg_hex,
                                        "contrast": round(ratio, 2),
                                        "message": f"Slot {sid} color #{col_hex} has low contrast ({ratio:.2f} < 3.0) on #{bg_hex}.",
                                    })
                                agent_guidance.append({
                                    "type": "low_contrast_col",
                                    "slide": slide_no,
                                    "slot_id": sid,
                                    "col": col_hex,
                                    "backdrop_hex": bg_hex,
                                    "contrast": round(ratio, 2),
                                    "suggested_hex": safer_hex,
                                    "message": (
                                        f"第 {slide_no} 页槽位 {sid} 文字颜色 #{col_hex} 在背景 #{bg_hex} 上对比度仅 "
                                        f"{ratio:.2f}（低于 3.0），{'已自动移除覆盖；' if autofix else '请更换颜色；'}"
                                        f"建议改用高对比度颜色 {safer_hex}。"
                                    ),
                                })

                # Clamp extreme manual font size overrides
                cur_entry = sl_slots.get(matched_key)
                if isinstance(cur_entry, dict) and cur_entry.get("sz") is not None:
                    orig_sz_raw = slot.get("sz_pt") if slot.get("sz_pt") is not None else slot.get("max_pt")
                    if orig_sz_raw is not None:
                        try:
                            orig_sz = float(orig_sz_raw)
                            manual_sz = float(cur_entry["sz"])
                        except (TypeError, ValueError):
                            orig_sz = 0.0
                            manual_sz = 0.0
                        if orig_sz > 0.0 and manual_sz > 0.0:
                            has_box_reflow = isinstance(cur_entry.get("box_pt"), (list, tuple)) or any(
                                abs(float(cur_entry.get(k) or 0.0)) > 1.0 for k in ("dw", "dh", "dx", "dy")
                            )
                            lo_sz = max(8.0, orig_sz * (0.48 if has_box_reflow else 0.68))
                            hi_sz = min(max(96.0, orig_sz), orig_sz * (1.45 if has_box_reflow else 1.25))
                            clamped_sz = round(max(lo_sz, min(hi_sz, manual_sz)), 1)
                            if abs(clamped_sz - manual_sz) > 1e-6:
                                if autofix:
                                    cur_entry["sz"] = clamped_sz
                                    autofixes["extreme_sz_clamped"] += 1
                                    autofix_log.append({
                                        "action": "extreme_sz_clamped",
                                        "slide": slide_no,
                                        "slot_id": sid,
                                        "before_sz": manual_sz,
                                        "after_sz": clamped_sz,
                                        "bounds": [round(lo_sz, 1), round(hi_sz, 1)],
                                    })
                                else:
                                    warnings.append({
                                        "type": "extreme_sz_override",
                                        "slide": slide_no,
                                        "slot_id": sid,
                                        "sz": manual_sz,
                                        "bounds": [round(lo_sz, 1), round(hi_sz, 1)],
                                        "message": f"Slot {sid} font size {manual_sz}pt is outside [{lo_sz:.1f}, {hi_sz:.1f}].",
                                    })

            # Compute effective width expansion ratio when box_pt or dw reflows the slot
            orig_box = slot.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
            orig_w_pt = float(orig_box[2]) if len(orig_box) >= 3 else 0.0
            new_w_pt = orig_w_pt
            if isinstance(raw_val, dict):
                if isinstance(raw_val.get("box_pt"), (list, tuple)) and len(raw_val["box_pt"]) >= 3:
                    new_w_pt = float(raw_val["box_pt"][2])
                elif raw_val.get("dw") is not None:
                    new_w_pt = orig_w_pt + float(raw_val["dw"])
            w_expand_ratio = max(1.0, new_w_pt / max(24.0, orig_w_pt)) if orig_w_pt > 0.0 else 1.0
            is_merged_hero_box = bool(slot.get("single_char")) and new_w_pt >= max(160.0, orig_w_pt * 1.6)

            # single_char check
            stripped = re.sub(r"\s+", "", text_val)
            is_single_char = bool(slot.get("single_char")) and not is_merged_hero_box
            valid_single_char = False
            if is_single_char:
                if stripped == "":
                    valid_single_char = True
                elif slot.get("role_hint") == "section_num" and re.fullmatch(r"\d{1,2}", stripped):
                    valid_single_char = True
                elif len(stripped) == 1:
                    valid_single_char = True
                else:
                    errors.append({
                        "type": "single_char_violation",
                        "slide": slide_no,
                        "slot_id": sid,
                        "value": text_val,
                        "message": f"Slot {sid} is single_char=True; expected 1 char or empty, got {text_val!r}.",
                    })

            # budget_u check
            b_range = slot.get("budget_u")
            if isinstance(b_range, (list, tuple)) and len(b_range) >= 2 and not (is_single_char and valid_single_char) and not is_merged_hero_box:
                lo_u, hi_u = float(b_range[0]), round(float(b_range[1]) * w_expand_ratio, 1)
                val_u = cjk_units(text_val)
                if val_u > hi_u * 1.35:
                    over_budget_135_sids.append(sid)
                is_intentionally_cleared_unit = (
                    stripped == ""
                    and (
                        sid in autofixed_unit_slots
                        or sid in cleared_hero_slots
                        or slot.get("semantic_role") == "unit_or_symbol"
                        or bool(slot.get("paired_number_slot"))
                        or (slot.get("semantic_role") == "hero_number" and bool(slot.get("paired_unit_slot")))
                    )
                )
                if val_u < lo_u and not is_intentionally_cleared_unit:
                    errors.append({
                        "type": "budget_underflow",
                        "slide": slide_no,
                        "slot_id": sid,
                        "units": val_u,
                        "budget_u": [lo_u, hi_u],
                        "message": f"Slot {sid} is under budget ({val_u}u < {lo_u}u) for {text_val!r}.",
                    })
                elif hi_u < val_u <= hi_u * 1.15:
                    warnings.append({
                        "type": "budget_soft_overflow",
                        "slide": slide_no,
                        "slot_id": sid,
                        "units": val_u,
                        "budget_u": [lo_u, hi_u],
                        "message": f"Slot {sid} slightly exceeds budget ({val_u}u > {hi_u}u) for {text_val!r}.",
                    })
                elif val_u > hi_u * 1.15:
                    lines = [ln.strip() for ln in text_val.split("\n") if ln.strip()]
                    para_cap = max(2, int(slot.get("para_count") or 1) + 1)
                    is_concise_ml = (
                        len(lines) >= 2
                        and len(lines) <= para_cap
                        and max((cjk_units(ln) for ln in lines), default=0.0) <= hi_u * 1.15
                        and val_u <= hi_u * 1.65
                    )
                    bucket = warnings if is_concise_ml else errors
                    bucket.append({
                        "type": "budget_concise_multiline" if is_concise_ml else "budget_overflow",
                        "slide": slide_no,
                        "slot_id": sid,
                        "units": val_u,
                        "budget_u": [lo_u, hi_u],
                        "message": f"Slot {sid} exceeds budget ({val_u}u > {hi_u}u * 1.15) for {text_val!r}.",
                    })

        slide_total_u = sum(cjk_units(txt) for txt in slot_resolved_texts.values() if txt.strip())
        if slide_total_u > 520.0 or over_budget_135_sids:
            dense_sids = list(over_budget_135_sids)
            if not dense_sids:
                longest = sorted(
                    ((cjk_units(txt), k) for k, txt in slot_resolved_texts.items() if txt.strip()),
                    reverse=True,
                )
                dense_sids = [k for _, k in longest[:3]]
            warnings.append({
                "type": "slide_density_high",
                "slide": slide_no,
                "total_units": round(slide_total_u, 1),
                "slot_ids": dense_sids,
                "message": (
                    f"Slide {slide_no} has high text density (total={slide_total_u:.1f}u; "
                    f"tighten slots: {', '.join(dense_sids) or 'none'})."
                ),
            })
            reason_parts: list[str] = []
            if slide_total_u > 520.0:
                reason_parts.append(f"整页总字数约 {slide_total_u:.0f}u（超过 520u 阈值）")
            if over_budget_135_sids:
                reason_parts.append(f"槽位 {', '.join(over_budget_135_sids)} 超出预算 1.35 倍以上")
            agent_guidance.append({
                "type": "slide_density_high",
                "slide": slide_no,
                "slot_ids": dense_sids,
                "total_units": round(slide_total_u, 1),
                "message": (
                    f"第 {slide_no} 页文案密度偏高（{'，'.join(reason_parts)}）。"
                    f"建议优先精简槽位 {', '.join(dense_sids)} 的表述，或通过 swap-slide 拆页/换更宽松的版式。"
                ),
            })

        # Check char_clusters for partial filling or mid-name truncation
        for cluster in sl_contract.get("char_clusters") or []:
            c_ids = [str(x) for x in (cluster.get("slot_ids") or [])]
            active_ids = [cid for cid in c_ids if cid not in hide_slots]
            if not active_ids:
                continue
            chars = [re.sub(r"\s+", "", slot_resolved_texts.get(cid, "")) for cid in active_ids]
            if any(chars) and any(not ch for ch in chars):
                errors.append({
                    "type": "partial_char_cluster",
                    "slide": slide_no,
                    "cluster_id": cluster.get("cluster_id"),
                    "message": (
                        f"Slide {slide_no} char_cluster {cluster.get('cluster_id')} has mixed empty and filled boxes; "
                        "either fill all active boxes or include unused slots in hide_slots."
                    ),
                })
            elif len(active_ids) >= 2 and all(len(ch) == 1 for ch in chars) and len(set(chars)) == 1 and not chars[0].isdigit():
                stutter_char = chars[0]
                if autofix:
                    seed_src = f"{cleaned.get('title') or ''} {c_data.get('topic') or ''}".strip()
                    cjk_seq: list[str] = []
                    for ch_s in seed_src:
                        if "\u4e00" <= ch_s <= "\u9fff" and (not cjk_seq or cjk_seq[-1] != ch_s):
                            cjk_seq.append(ch_s)
                    if stutter_char in cjk_seq:
                        st_pos = cjk_seq.index(stutter_char)
                        rep_chars = cjk_seq[st_pos : st_pos + len(active_ids)]
                    else:
                        rep_chars = cjk_seq[: len(active_ids)]
                    if len(rep_chars) < len(active_ids):
                        fallback_tail = ["敬", "请", "指", "正"] if slide_scene == "closing" else ["创", "新", "领", "航", "智", "汇"]
                        for fc in fallback_tail:
                            if len(rep_chars) >= len(active_ids):
                                break
                            if fc not in rep_chars:
                                rep_chars.append(fc)
                    if len(rep_chars) >= len(active_ids) and len(set(rep_chars[: len(active_ids)])) >= 2:
                        dst_slots = _ensure_slide_slots_dict()
                        for cid_k, new_ch in zip(active_ids, rep_chars[: len(active_ids)]):
                            if cid_k in dst_slots and isinstance(dst_slots[cid_k], dict):
                                dst_slots[cid_k]["t"] = new_ch
                            else:
                                dst_slots[cid_k] = new_ch
                            slot_resolved_texts[cid_k] = new_ch
                        chars = list(rep_chars[: len(active_ids)])
                        autofixes["char_cluster_stutter_fixed"] += 1
                        autofix_log.append({
                            "action": "char_cluster_stutter_fixed",
                            "slide": slide_no,
                            "cluster_id": cluster.get("cluster_id"),
                            "before": stutter_char * len(active_ids),
                            "after": "".join(chars),
                        })
                else:
                    errors.append({
                        "type": "char_cluster_stutter",
                        "slide": slide_no,
                        "cluster_id": cluster.get("cluster_id"),
                        "value": "".join(chars),
                        "message": (
                            f"Slide {slide_no} char_cluster {cluster.get('cluster_id')} repeats identical character "
                            f"{stutter_char!r} across {len(active_ids)} boxes; use a distinct multi-character phrase or hide surplus boxes."
                        ),
                    })
            combined = "".join(chars)
            if len(combined) >= 2:
                other_tokens: set[str] = set()
                for loc, txt in _collect_all_spec_texts(cleaned):
                    if any(loc.endswith(f".{cid}") for cid in c_ids):
                        continue
                    for tok in _CJK_TOKEN_RE.findall(txt):
                        other_tokens.add(tok)
                    for tok in _LATIN_TOKEN_RE.findall(txt):
                        other_tokens.add(tok)
                clipped_match = next(
                    (
                        tok
                        for tok in sorted(other_tokens)
                        if len(tok) > len(combined) and tok.lower().startswith(combined.lower())
                    ),
                    None,
                )
                if clipped_match:
                    warnings.append({
                        "type": "char_cluster_midword_truncation",
                        "slide": slide_no,
                        "cluster_id": cluster.get("cluster_id"),
                        "cluster_text": combined,
                        "matched_word": clipped_match,
                        "message": (
                            f"Slide {slide_no} char_cluster text {combined!r} clips {clipped_match!r} mid-word; "
                            "prefer a cohesive abbreviation or hide unused boxes."
                        ),
                    })

        # Check decorative charts
        sl_charts = sl_spec.get("charts") if isinstance(sl_spec.get("charts"), dict) else None
        for ch_meta in sl_contract.get("charts") or []:
            c_idx = int(ch_meta.get("chart_idx", 0))
            is_dec = bool(ch_meta.get("is_decorative")) or slide_scene in ("toc", "cover", "closing")
            if not is_dec or not sl_charts:
                continue
            matched_c_key: Optional[Any] = None
            if str(c_idx) in sl_charts:
                matched_c_key = str(c_idx)
            elif c_idx in sl_charts:
                matched_c_key = c_idx
            if matched_c_key is not None:
                if autofix:
                    sl_charts.pop(matched_c_key, None)
                    if slide_scene == "toc":
                        hide_ch = [
                            hi for hi in (_safe_int(x) for x in (sl_spec.get("hide_charts") or [])) if hi is not None
                        ]
                        if c_idx not in hide_ch:
                            hide_ch.append(c_idx)
                            hide_ch.sort()
                            sl_spec["hide_charts"] = hide_ch
                    autofixes["decorative_chart_skipped"] += 1
                    autofix_log.append({
                        "action": "decorative_chart_skipped",
                        "slide": slide_no,
                        "chart_idx": c_idx,
                        "slide_scene": slide_scene or "unknown",
                    })
                else:
                    warnings.append({
                        "type": "decorative_chart_override",
                        "slide": slide_no,
                        "chart_idx": c_idx,
                        "message": f"Slide {slide_no} chart {c_idx} is decorative; omit or hide instead of overwriting.",
                    })

        # Validate chart & table data completeness (non-hidden, non-decorative)
        hide_charts_set = {
            hc for hc in (_safe_int(x) for x in (sl_spec.get("hide_charts") or [])) if hc is not None
        }
        if sl_charts:
            for c_key, c_val in sl_charts.items():
                c_num = _safe_int(c_key)
                if c_num is not None and c_num in hide_charts_set:
                    continue
                if not isinstance(c_val, dict):
                    errors.append({
                        "type": "missing_data",
                        "slide": slide_no,
                        "chart_idx": c_key,
                        "message": f"Slide {slide_no} chart {c_key} spec must be a dict.",
                    })
                    continue
                has_cats = "categories" in c_val
                has_ser = "series" in c_val
                if has_cats or has_ser:
                    cats_v = c_val.get("categories")
                    ser_v = c_val.get("series")
                    if not isinstance(cats_v, list) or len(cats_v) == 0:
                        errors.append({
                            "type": "missing_data",
                            "slide": slide_no,
                            "chart_idx": c_key,
                            "message": f"Slide {slide_no} chart {c_key} is missing categories.",
                        })
                    elif not ser_v or not isinstance(ser_v, (list, dict)):
                        errors.append({
                            "type": "missing_data",
                            "slide": slide_no,
                            "chart_idx": c_key,
                            "message": f"Slide {slide_no} chart {c_key} is missing series data.",
                        })
                    else:
                        ser_items = (
                            [{"name": k, "values": v} for k, v in ser_v.items()]
                            if isinstance(ser_v, dict)
                            else [s for s in ser_v if isinstance(s, dict)]
                        )
                        if not ser_items:
                            errors.append({
                                "type": "missing_data",
                                "slide": slide_no,
                                "chart_idx": c_key,
                                "message": f"Slide {slide_no} chart {c_key} has empty series list.",
                            })
                        else:
                            for s_item in ser_items:
                                vals = s_item.get("values")
                                if not isinstance(vals, list) or len(vals) != len(cats_v) or any(v is None for v in vals):
                                    errors.append({
                                        "type": "missing_data",
                                        "slide": slide_no,
                                        "chart_idx": c_key,
                                        "message": f"Slide {slide_no} chart {c_key} series has missing or mismatched values.",
                                    })
                                    break

        hide_tables_set = {
            ht for ht in (_safe_int(x) for x in (sl_spec.get("hide_tables") or [])) if ht is not None
        }
        sl_tables = sl_spec.get("tables") if isinstance(sl_spec.get("tables"), dict) else None
        if sl_tables:
            for t_key, t_val in sl_tables.items():
                t_num = _safe_int(t_key)
                if t_num is not None and t_num in hide_tables_set:
                    continue
                if isinstance(t_val, dict):
                    if "cells" in t_val:
                        cells_v = t_val.get("cells")
                        if not cells_v or (isinstance(cells_v, list) and all(not r for r in cells_v if isinstance(r, list))):
                            errors.append({
                                "type": "missing_data",
                                "slide": slide_no,
                                "table_idx": t_key,
                                "message": f"Slide {slide_no} table {t_key} has empty cells.",
                            })
                elif isinstance(t_val, list):
                    if not t_val or all(not r for r in t_val if isinstance(r, list)):
                        errors.append({
                            "type": "missing_data",
                            "slide": slide_no,
                            "table_idx": t_key,
                            "message": f"Slide {slide_no} table {t_key} has empty rows.",
                        })

        if sl_spec.get("native_diagrams") is not None:
            errors.append({
                "type": "deprecated_synthetic_diagram",
                "slide": slide_no,
                "field": "native_diagrams",
                "message": (
                    f"Slide {slide_no} uses deprecated synthetic native_diagrams; "
                    "use native template slots, template slide selection, or real template-distilled craft_motifs."
                ),
            })

        # Validate craft_motifs entries, guard against overlapping active template slots, and collect displaced pics
        motif_displaced_pics: set[int] = set()
        raw_craft_motifs = sl_spec.get("craft_motifs")
        if raw_craft_motifs is not None:
            if not isinstance(raw_craft_motifs, list):
                errors.append({
                    "type": "invalid_override",
                    "slide": slide_no,
                    "field": "craft_motifs",
                    "message": f"Slide {slide_no} craft_motifs must be a list.",
                })
            else:
                from ..components.registry import get_component_schema

                raw_sz = c_data.get("slide_size_pt") or [960.0, 540.0]
                try:
                    sw_pt = float(raw_sz[0])
                    sh_pt = float(raw_sz[1])
                except (TypeError, ValueError, IndexError):
                    sw_pt, sh_pt = 960.0, 540.0

                active_slot_boxes: list[tuple[str, tuple[float, float, float, float]]] = []
                for sl_c in sl_contract.get("slots") or []:
                    s_cid = str(sl_c.get("slot_id") or "")
                    s_cidx = str(sl_c.get("shape_idx")) if sl_c.get("shape_idx") is not None else ""
                    if s_cid in hide_slots or (s_cidx and s_cidx in hide_slots):
                        continue
                    mk = s_cid if s_cid in sl_slots else (s_cidx if s_cidx and s_cidx in sl_slots else None)
                    if mk is not None:
                        _, is_dh = _extract_slot_text(sl_slots[mk])
                        if is_dh:
                            continue
                    b_raw = sl_c.get("box_pt")
                    if isinstance(b_raw, (list, tuple)) and len(b_raw) == 4:
                        active_slot_boxes.append((s_cid, tuple(float(v) for v in b_raw)))

                active_gf_boxes: list[tuple[str, tuple[float, float, float, float]]] = []
                for ch_m in sl_contract.get("charts") or []:
                    c_i = _safe_int(ch_m.get("chart_idx"))
                    if c_i is not None and c_i in hide_charts_set:
                        continue
                    b_raw = ch_m.get("box_pt")
                    if isinstance(b_raw, (list, tuple)) and len(b_raw) == 4:
                        active_gf_boxes.append((f"chart:{ch_m.get('chart_idx')}", tuple(float(v) for v in b_raw)))
                for tb_m in sl_contract.get("tables") or []:
                    t_i = _safe_int(tb_m.get("table_idx"))
                    if t_i is not None and t_i in hide_tables_set:
                        continue
                    b_raw = tb_m.get("box_pt")
                    if isinstance(b_raw, (list, tuple)) and len(b_raw) == 4:
                        active_gf_boxes.append((f"table:{tb_m.get('table_idx')}", tuple(float(v) for v in b_raw)))

                for mi, cm in enumerate(raw_craft_motifs):
                    if not isinstance(cm, dict):
                        errors.append({
                            "type": "invalid_craft_motif",
                            "slide": slide_no,
                            "field": f"craft_motifs[{mi}]",
                            "message": f"Slide {slide_no} craft_motifs[{mi}] must be an object.",
                        })
                        continue
                    mid_raw = str(cm.get("motif_id") or cm.get("component_id") or "").strip()
                    if not mid_raw:
                        errors.append({
                            "type": "invalid_craft_motif",
                            "slide": slide_no,
                            "field": f"craft_motifs[{mi}].motif_id",
                            "message": f"Slide {slide_no} craft_motifs[{mi}] is missing motif_id.",
                        })
                    else:
                        try:
                            m_schema = get_component_schema(mid_raw)
                            if m_schema.get("category") != "craft_motif":
                                errors.append({
                                    "type": "invalid_craft_motif",
                                    "slide": slide_no,
                                    "motif_id": mid_raw,
                                    "field": f"craft_motifs[{mi}].motif_id",
                                    "message": (
                                        f"Slide {slide_no} craft_motifs[{mi}] id {mid_raw!r} has category "
                                        f"{m_schema.get('category')!r}; expected 'craft_motif'."
                                    ),
                                })
                        except ValueError as exc:
                            errors.append({
                                "type": "invalid_craft_motif",
                                "slide": slide_no,
                                "motif_id": mid_raw,
                                "field": f"craft_motifs[{mi}].motif_id",
                                "message": str(exc),
                            })

                    items_val = cm.get("items")
                    if (
                        not isinstance(items_val, list)
                        or len(items_val) == 0
                        or not all(isinstance(it, dict) for it in items_val)
                    ):
                        errors.append({
                            "type": "missing_data",
                            "slide": slide_no,
                            "field": f"craft_motifs[{mi}].items",
                            "message": f"Slide {slide_no} craft_motifs[{mi}].items must be a non-empty list of objects.",
                        })

                    bpt = cm.get("box_pt")
                    ok_box = isinstance(bpt, (list, tuple)) and len(bpt) == 4
                    m_box: Optional[tuple[float, float, float, float]] = None
                    if ok_box:
                        try:
                            bx_m, by_m, bw_m, bh_m = (float(x) for x in bpt)
                            if (
                                bw_m >= 60.0
                                and bh_m >= 40.0
                                and bx_m >= -4.0
                                and by_m >= -4.0
                                and (bx_m + bw_m) <= sw_pt + 4.0
                                and (by_m + bh_m) <= sh_pt + 4.0
                            ):
                                m_box = (bx_m, by_m, bw_m, bh_m)
                            else:
                                ok_box = False
                        except (TypeError, ValueError):
                            ok_box = False
                    if not ok_box or m_box is None:
                        errors.append({
                            "type": "invalid_override",
                            "slide": slide_no,
                            "field": f"craft_motifs[{mi}].box_pt",
                            "message": (
                                f"Slide {slide_no} craft_motifs[{mi}] box_pt must be [x, y, w, h] with "
                                f"w>=60, h>=40 inside canvas ({sw_pt:.0f}x{sh_pt:.0f}pt)."
                            ),
                        })
                    else:
                        motif_area = max(1.0, m_box[2] * m_box[3])
                        for target_name, t_box in active_slot_boxes + active_gf_boxes:
                            inter = _box_intersection_area(m_box, t_box)
                            if inter <= 0.0:
                                continue
                            t_area = max(1.0, t_box[2] * t_box[3])
                            if (inter / t_area) > 0.12 or (inter / motif_area) > 0.15:
                                errors.append({
                                    "type": "motif_overlaps_template_slot",
                                    "slide": slide_no,
                                    "field": f"craft_motifs[{mi}].box_pt",
                                    "target": target_name,
                                    "overlap_ratio": round(max(inter / t_area, inter / motif_area), 3),
                                    "message": (
                                        f"Slide {slide_no} craft_motifs[{mi}] overlaps active template element "
                                        f"{target_name!r}; move motif to a free picture zone or select a clean slide layout."
                                    ),
                                })

                    for rpi in cm.get("replace_pic_idxs") or []:
                        pi_int = _safe_int(rpi)
                        if pi_int is not None:
                            motif_displaced_pics.add(pi_int)

        # Check required content_photo & cutout_subject_photo coverage
        hide_pics = {
            hp for hp in (_safe_int(x) for x in (sl_spec.get("hide_pics") or [])) if hp is not None
        }
        keep_pics = {
            kp for kp in (_safe_int(x) for x in (sl_spec.get("keep_pics") or [])) if kp is not None
        }
        sl_pics_raw = sl_spec.get("pics") if isinstance(sl_spec.get("pics"), dict) else {}
        sl_pics: dict[int, Any] = {}
        for k, v in sl_pics_raw.items():
            pk = _safe_int(k)
            if pk is not None:
                sl_pics[pk] = v
        for pic in sl_contract.get("replaceable_pics") or []:
            p_idx = int(pic.get("pic_idx", -1))
            p_role = str(pic.get("role") or "")
            if p_idx >= 0 and p_idx in sl_pics and p_idx not in hide_pics and p_idx not in motif_displaced_pics:
                pv_chk = sl_pics[p_idx]
                if isinstance(pv_chk, dict) and not pv_chk.get("hide"):
                    comp_chk = str(pv_chk.get("component") or "").strip()
                    active_ov_sids = [
                        str(ov_s)
                        for ov_s in (pic.get("overlaps_text_slots") or [])
                        if str(ov_s) not in hide_slots
                    ]
                    is_bad_card_target = bool(comp_chk) and (
                        slide_scene in ("toc", "section_divider")
                        or p_role in ("lighting_overlay", "decor_or_icon", "backdrop_photo")
                        or bool(active_ov_sids)
                    )
                    if is_bad_card_target:
                        if autofix:
                            sl_pics_raw.pop(str(p_idx), None)
                            sl_pics_raw.pop(p_idx, None)
                            sl_pics.pop(p_idx, None)
                            autofixes["colliding_visual_card_stripped"] += 1
                            autofix_log.append({
                                "action": "colliding_visual_card_stripped",
                                "slide": slide_no,
                                "pic_idx": p_idx,
                                "role": p_role,
                                "component": comp_chk,
                                "overlaps_text_slots": active_ov_sids,
                            })
                            agent_guidance.append({
                                "type": "colliding_visual_card_stripped",
                                "slide": slide_no,
                                "pic_idx": p_idx,
                                "component": comp_chk,
                                "message": (
                                    f"第 {slide_no} 页图槽 pics.{p_idx}（角色 {p_role}）位于文字或目录装饰层后方，"
                                    f"已自动移除冲突组件 {comp_chk} 以避免压盖标题或目录主视觉。"
                                ),
                            })
                            continue
                        errors.append({
                            "type": "visual_card_overlaps_active_text_or_decor",
                            "slide": slide_no,
                            "pic_idx": p_idx,
                            "role": p_role,
                            "component": comp_chk,
                            "overlaps_text_slots": active_ov_sids,
                            "message": (
                                f"Slide {slide_no} pic {p_idx} (role={p_role}, scene={slide_scene}) backs active text or "
                                f"TOC/lighting chrome; cannot overwrite with visual_card {comp_chk!r}."
                            ),
                        })
                    bpt_chk = pic.get("box_pt")
                    if comp_chk and isinstance(bpt_chk, (list, tuple)) and len(bpt_chk) == 4:
                        pw_c, ph_c = float(bpt_chk[2]), float(bpt_chk[3])
                        if pw_c > 0.0 and ph_c > 0.0 and ((pw_c * ph_c < 26000.0) or (min(pw_c, ph_c) < 120.0)):
                            props_chk = pv_chk.get("props") if isinstance(pv_chk.get("props"), dict) else {}
                            dense_n = max(
                                (
                                    len(props_chk[k])
                                    for k in ("layers", "items", "satellites", "stages", "steps", "kpis", "alerts", "events")
                                    if isinstance(props_chk.get(k), list)
                                ),
                                default=0,
                            )
                            if dense_n > 3:
                                pic_sid = f"pics.{p_idx}"
                                warnings.append({
                                    "type": "small_slot_dense_component",
                                    "slide": slide_no,
                                    "pic_idx": p_idx,
                                    "slot_id": pic_sid,
                                    "size_pt": [round(pw_c, 1), round(ph_c, 1)],
                                    "area_pt2": round(pw_c * ph_c, 1),
                                    "component": comp_chk,
                                    "item_count": dense_n,
                                    "message": (
                                        f"Slide {slide_no} picture slot {pic_sid} ({pw_c:.0f}x{ph_c:.0f}pt) is small "
                                        f"for dense visual_card {comp_chk!r} ({dense_n} items > 3)."
                                    ),
                                })
                                agent_guidance.append({
                                    "type": "small_slot_dense_component",
                                    "slide": slide_no,
                                    "pic_idx": p_idx,
                                    "slot_id": pic_sid,
                                    "size_pt": [round(pw_c, 1), round(ph_c, 1)],
                                    "component": comp_chk,
                                    "item_count": dense_n,
                                    "message": (
                                        f"第 {slide_no} 页图片槽位 {pic_sid}（尺寸 {pw_c:.0f}x{ph_c:.0f}pt，面积 {pw_c * ph_c:.0f}pt2）较小，"
                                        f"放入包含 {dense_n} 项内容的 {comp_chk} 组件会导致元素拥挤发糊。建议缩减至 3 项以内、换用简洁配图，或用 swap-slide 切换更大主图版式。"
                                    ),
                                })
            if p_idx >= 0 and p_role in ("content_photo", "cutout_subject_photo") and not pic.get("has_svg_blip"):
                required_photos += 1
                if p_idx in hide_pics or p_idx in motif_displaced_pics or p_idx in keep_pics:
                    continue
                if p_idx in sl_pics:
                    pv = sl_pics[p_idx]
                    if isinstance(pv, dict) and pv.get("hide"):
                        continue
                    comp_raw = str(pv.get("component") or "").strip() if isinstance(pv, dict) else ""
                    if comp_raw:
                        try:
                            from ..components.registry import get_component_schema

                            schema = get_component_schema(comp_raw)
                            if schema.get("category") != "visual_card":
                                errors.append({
                                    "type": "invalid_visual_component",
                                    "slide": slide_no,
                                    "pic_idx": p_idx,
                                    "component": comp_raw,
                                    "message": (
                                        f"Slide {slide_no} pic {p_idx} component {comp_raw!r} has category "
                                        f"{schema.get('category')!r}; expected 'visual_card'."
                                    ),
                                })
                        except ValueError as exc:
                            errors.append({
                                "type": "invalid_visual_component",
                                "slide": slide_no,
                                "pic_idx": p_idx,
                                "component": comp_raw,
                                "message": str(exc),
                            })
                        continue
                    src_val = str(pv.get("src") or "").strip() if isinstance(pv, dict) else str(pv or "").strip()
                    if not src_val:
                        errors.append({
                            "type": "omitted_content_photo" if p_role == "content_photo" else "unreplaced_donor_residue",
                            "slide": slide_no,
                            "pic_idx": p_idx,
                            "message": f"Slide {slide_no} pic {p_idx} has an empty 'src' value.",
                        })
                    continue
                if p_role == "cutout_subject_photo":
                    if not autofix:
                        errors.append({
                            "type": "unreplaced_donor_residue",
                            "slide": slide_no,
                            "pic_idx": p_idx,
                            "message": (
                                f"Slide {slide_no} pic {p_idx} is a cutout_subject_photo donor residue that must be "
                                "mapped in pics, hide_pics, keep_pics, or replace_pic_idxs."
                            ),
                        })
                    else:
                        warnings.append({
                            "type": "unreplaced_donor_residue_auto_neutralize",
                            "slide": slide_no,
                            "pic_idx": p_idx,
                            "message": (
                                f"Slide {slide_no} pic {p_idx} is a cutout_subject_photo donor residue and will be "
                                "neutralized unless keep_pics or keep_branding preserves it."
                            ),
                        })
                else:
                    errors.append({
                        "type": "omitted_content_photo",
                        "slide": slide_no,
                        "pic_idx": p_idx,
                        "message": (
                            f"Slide {slide_no} pic {p_idx} is a content_photo that must be mapped in pics or hide_pics."
                        ),
                    })

        # Warn on uninspected suspect_donor_overlays if neither hidden nor replaced
        for ov in sl_contract.get("suspect_donor_overlays") or []:
            ov_idx = int(ov.get("pic_idx", -1))
            if ov_idx >= 0 and ov_idx not in hide_pics and ov_idx not in sl_pics:
                warnings.append({
                    "type": "suspect_donor_overlay",
                    "slide": slide_no,
                    "pic_idx": ov_idx,
                    "shape_name": ov.get("shape_name", ""),
                    "message": ov.get("hint", "Inspect rendered thumbnail or hide suspect donor overlay."),
                })

    # 3. Check extra_forbidden & residual donor brand words from anchor_deck
    topic_str = f"{cleaned.get('title') or ''} {c_data.get('topic') or ''}".strip()
    anchor_brands = _extract_anchor_brand_tokens(c_data, topic_str)
    spec_forbidden = [str(x).strip() for x in (cleaned.get("extra_forbidden") or []) if str(x).strip()]
    spec_forbidden_low = {x.lower() for x in spec_forbidden}

    missing_anchor_brands = [b for b in anchor_brands if b.lower() not in spec_forbidden_low]
    if missing_anchor_brands:
        if autofix:
            existing_fb = cleaned.setdefault("extra_forbidden", [])
            for b in missing_anchor_brands:
                existing_fb.append(b)
                spec_forbidden.append(b)
                spec_forbidden_low.add(b.lower())
            autofix_log.append({
                "action": "extra_forbidden_enriched",
                "added": missing_anchor_brands,
            })
        else:
            warnings.append({
                "type": "missing_anchor_brand_in_extra_forbidden",
                "missing": missing_anchor_brands,
                "message": f"Consider adding anchor_deck donor brand terms to extra_forbidden: {missing_anchor_brands}",
            })

    all_forbidden: list[str] = []
    seen_fb: set[str] = set()
    for pat in [*_BUILTIN_FORBIDDEN, *spec_forbidden, *anchor_brands]:
        p_low = pat.lower()
        if pat and p_low not in seen_fb:
            seen_fb.add(p_low)
            all_forbidden.append(pat)

    for loc, txt in _collect_all_spec_texts(cleaned):
        txt_low = txt.lower()
        for pat in all_forbidden:
            if pat.lower() in txt_low:
                errors.append({
                    "type": "forbidden_donor_leak",
                    "location": loc,
                    "pattern": pat,
                    "message": f"Residual donor/forbidden term {pat!r} found at {loc}.",
                })

    report = {
        "valid": len(errors) == 0,
        "errors": errors,
        "warnings": warnings,
        "agent_guidance": agent_guidance,
        "autofixes": autofixes,
        "autofix_log": autofix_log,
        "stats": {
            "total_slots": total_slots,
            "covered_slots": covered_slots,
            "required_content_photos": required_photos,
            "mode": eff_mode,
        },
    }
    return cleaned, report

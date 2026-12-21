"""Text the rewrite left smaller than the delivery gate's readability floor, reported as a spec warning.

Autofit (``apply_slot_spec``: fontScale floor 0.76, body floor 9.5pt) and table sizing (9.5-12pt by row height) shrink
long copy to fit the template's frame. The gate (`critic.gate_checks.audit_readability`) then reports
``small_body_text`` / ``small_title_text`` / ``small_table_text`` and a one-pass filler needs another round. The
rewriter now checks every slot it wrote with the gate's own rules and thresholds and writes one `spec_warnings`
line per slot: the size it came out at, and how many characters fit the frame at the readable size, so the filler
shortens the text (or splits the page) in the same pass.
"""
from __future__ import annotations

from typing import Any, Iterable, Mapping, Optional, Sequence

from lxml import etree as ET

from ..ooxml.package import A_NS, P_NS

Box = tuple[float, float, float, float]


def _gate():  # lazy: critic imports rewriter modules
    from ..critic import gate_checks as g  # noqa: PLC0415

    return g


def slide_shrink_records(
    s_idx: int,
    scene: str,
    written: Iterable[tuple[str, ET._Element, Box]],
    roles: Mapping[str, str],
    slide_size: tuple[float, float],
    tables: Sequence[tuple[int, ET._Element, Box]] = (),
    n_slides: int = 0,
    spec_vals: Optional[Mapping[str, Any]] = None,
) -> list[dict[str, Any]]:
    """Records ``{slide, slot | table, role, kind, pt, min_pt, chars, max_chars | rows, max_rows, msg}`` for the
    slots / tables written on one slide that render below the gate floor (13.33 in slide equivalent). Pages the gate
    does not judge are skipped the same way (cover / TOC / dividers / closing; without scenes slide 1 and the last of
    3+)."""
    g = _gate()
    if scene in g._TRANSITION or (not scene and (s_idx == 1 or (n_slides >= 3 and s_idx == n_slides))):
        return []
    k_eq = 960.0 / max(1.0, float(slide_size[0]))
    out: list[dict[str, Any]] = []
    for sid, el, box in written:
        if el.getparent() is None or box[2] <= 0.0 or box[3] <= 0.0:
            continue
        role = str(roles.get(sid) or "")
        if role in g._EXEMPT_ROLES:
            continue
        tx = el.find(f"{{{P_NS}}}txBody")
        if tx is None:
            continue
        scale = g._font_scale(tx)
        worst: Optional[dict[str, Any]] = None
        # Paragraphs joined with a line break: a multi-paragraph slot is never quoted back as one merged sentence.
        full = "\n".join(
            "".join(t.text or "" for t in p.iter(f"{{{A_NS}}}t")) for p in tx.findall(f"{{{A_NS}}}p")
        ).strip()
        for p in tx.findall(f"{{{A_NS}}}p"):
            txt = "".join(t.text or "" for t in p.iter(f"{{{A_NS}}}t")).strip()
            if not txt or g._SOURCE_NOTE_RE.match(txt) or g.re.fullmatch(r"[\d\s./%-]+", txt):
                continue
            if g._units(txt) <= 60 and g._DISCLAIMER_RE.search(txt):
                continue
            pt = g._para_pt(p, tx)
            if pt is None:
                continue
            eff = round(pt * scale * k_eq, 1)
            u = g._units(txt)
            if role == "slide_title":
                kind, floor, target = "title", g.TITLE_MIN_PT, g.TITLE_MIN_PT
            elif u >= 10:
                kind, floor, target = "body", g.BODY_MIN_PT, g.TARGET_BODY_PT
            elif u >= 4:
                kind, floor, target = "label", g.LABEL_MIN_PT, g.LABEL_MIN_PT
            else:
                continue
            if eff < floor and (worst is None or eff < worst["pt"]):
                worst = {"kind": kind, "pt": eff, "min_pt": floor, "target_pt": target}
        if worst is None:
            continue
        max_chars = g._chars_fit(box, worst["target_pt"] / k_eq)
        rec = {
            "slide": s_idx, "slot": sid, "role": role or "?", **worst,
            "chars": len(full.replace("\n", "")), "max_chars": max_chars,
        }
        sz_fix = g._sized_slot_fix(sid, (spec_vals or {}).get(sid), full, int(round(worst["target_pt"])))
        rec["msg"] = _text_msg(rec, sz_fix)
        out.append(rec)
    for t_idx, frame, box in tables:
        tbl = frame.find(f".//{{{A_NS}}}tbl")
        if tbl is None or frame.getparent() is None:
            continue
        item = g._table_item(s_idx, scene, frame, tbl, box, k_eq, table_idx=t_idx)
        if item is None:
            continue
        rec = {
            "slide": s_idx, "table": t_idx, "kind": "table", "pt": item.get("pt"), "min_pt": g.TABLE_MIN_PT,
            "rows": item.get("rows"), "max_rows": item.get("max_rows"),
        }
        rec["msg"] = (
            f"Slide {s_idx}: 表格 tables.{t_idx} 写进去后单元格只有 {rec['pt']}pt（低于 {g.TABLE_MIN_PT}pt，交付检查会报 "
            f"small_table_text）：{item.get('fix') or '拆成两页或删行'}"
        )
        out.append(rec)
    return out


def _text_msg(rec: Mapping[str, Any], sz_fix: str = "") -> str:
    what = {"title": "标题", "body": "正文", "label": "短标签"}[str(rec["kind"])]
    code = "small_title_text" if rec["kind"] == "title" else "small_body_text"
    head = (
        f"Slide {rec['slide']}: {rec['slot']}（{what}）写进去后只有 {rec['pt']}pt，低于 {rec['min_pt']}pt"
        f"（交付检查会报 {code}）："
    )
    if rec["kind"] == "title" and not (rec["chars"] <= rec["max_chars"] and sz_fix):
        return head + (
            f"标题槽按 {rec['target_pt']:.0f}pt 只放得下 {rec['max_chars']} 字：写 ≤{rec['max_chars']} 字的短标题，"
            "完整结论放进本页 _title_plan.headline_slot，没有就写本页 \"headline\" 键"
        )
    if rec["chars"] <= rec["max_chars"] and sz_fix:
        # The frame holds the text at the readable size: the fit shrank it by length alone. Keep the text, set the size.
        return head + (
            f"按 {rec['target_pt']:.0f}pt 这个框放得下 {rec['max_chars']} 字，这段 {rec['chars']} 字放得下：{sz_fix}"
        )
    if rec["max_chars"] >= max(6, min(int(rec["chars"]), 8)):
        return head + (
            f"按 {rec['target_pt']:.0f}pt 这个框只放得下 {rec['max_chars']} 字（现在 {rec['chars']} 字）：缩到 "
            f"≤{rec['max_chars']} 字（删修饰语，不截断句子）再 rewrite；还放不下就拆成两页或 swap-slide 换正文位大的版式"
        )
    return head + "这个文字框太小，写不下可读的正文：swap-slide 换正文位大的版式，或把这条并进别的槽位"


def shrink_stat(rec: Mapping[str, Any]) -> dict[str, Any]:
    """The record without its message (for ``stats.text_below_gate``)."""
    return {k: v for k, v in rec.items() if k != "msg"}


__all__ = ["shrink_stat", "slide_shrink_records"]

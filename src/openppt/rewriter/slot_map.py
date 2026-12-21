"""Slot map: a labelled copy of a deck, so one render shows where every fillable slot, picture, chart and table is.

`openppt render <pptx> -o <dir> --slot-ids [--contract c.json] [--spec-template spec_template.json]` draws, on a
copy (`<dir>/slot_map.pptx`), a coloured outline and a tag on every element the filler addresses:

- text slots: yellow tag ``s05_t07 heading<=5``; grey with ``×`` when the spec template hides it by default; blue
  ``sync`` when it belongs to a cross-page sync group (fill it once under ``sync_groups``);
- pictures: orange ``pic 3`` (grey ``pic 3 ×`` when hidden by default);
- charts: green ``chart 0``; tables: purple ``table 0 (5x3)``.

The original deck is never modified.
"""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Mapping, Optional
import zipfile

from lxml import etree as ET

from ..ooxml.package import P_NS
from ..ooxml.primitives import attach_text_body, make_shape_sp

Box = tuple[float, float, float, float]

_COLORS = {
    "slot": ("FFD43B", "1A1A1A", "F59F00"),
    "hidden": ("ADB5BD", "1A1A1A", "868E96"),
    "sync": ("74C0FC", "0B1F33", "1C7ED6"),
    "pic": ("FFA94D", "1A1A1A", "E8590C"),
    "chart": ("8CE99A", "0B2E13", "2F9E44"),
    "table": ("D0BFFF", "1F0B3A", "7048E8"),
}


def _short_role(line: str) -> str:
    """'heading | <=5字 | 卡2 r1c2 | 配 s05_t16' -> 'heading<=5 卡2'."""
    parts = [p.strip() for p in str(line or "").split("|")]
    if not parts or not parts[0]:
        return ""
    out = parts[0]
    for p in parts[1:]:
        if p.startswith("<="):
            out += p.split("字", 1)[0]
        elif p.startswith(("卡", "组")):
            out += " " + p.split(" ", 1)[0]
    return out


def _label_shapes(
    shape_id: int,
    box: Box,
    label: str,
    kind: str,
    slide_size: tuple[float, float],
) -> list[ET._Element]:
    fill, ink, line = _COLORS[kind]
    x, y, w, h = box
    sw, sh = slide_size
    x = max(0.0, min(x, sw - 4.0))
    y = max(0.0, min(y, sh - 4.0))
    w = max(4.0, min(w, sw - x))
    h = max(4.0, min(h, sh - y))
    frame = make_shape_sp(
        shape_id, f"SlotMap Frame {label}", x / 72.0, y / 72.0, w / 72.0, h / 72.0,
        border_hex=line, border_pt=1.5, dash="dash",
    )
    tag_w = min(sw - x, max(30.0, len(label) * 5.4 + 8.0))
    tag_h = 13.0
    tag_y = y if h >= 2.2 * tag_h else max(0.0, y - tag_h)
    tag = make_shape_sp(
        shape_id + 1, f"SlotMap Tag {label}", x / 72.0, tag_y / 72.0, tag_w / 72.0, tag_h / 72.0,
        solid_hex=fill, solid_alpha=0.92, border_hex=line, border_pt=0.75,
    )
    attach_text_body(
        tag, [label], font_family="Arial", font_pt=7.5, min_font_pt=6.0, bold=True, color_hex=ink,
        align="l", anchor="ctr", l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.0, b_ins_in=0.0,
        box_in=(tag_w / 72.0, tag_h / 72.0), leading=1.0, space_after_pt=0.0,
    )
    return [frame, tag]


def build_slot_map_pptx(
    src_pptx: str | Path,
    out_pptx: str | Path,
    *,
    contract: Optional[Mapping[str, Any] | str | Path] = None,
    spec_template: Optional[Mapping[str, Any] | str | Path] = None,
) -> dict[str, Any]:
    """Write the labelled copy (see module doc); returns {"out_pptx", "labels", "slides"}."""
    from .slot_contract import build_spec_template, extract_slot_contract

    src_p = Path(src_pptx)
    if isinstance(contract, (str, Path)):
        contract = json.loads(Path(contract).read_text(encoding="utf-8"))
    if not isinstance(contract, Mapping) or not contract.get("slides"):
        contract = extract_slot_contract(src_p)
    if isinstance(spec_template, (str, Path)):
        spec_template = json.loads(Path(spec_template).read_text(encoding="utf-8"))
    if not isinstance(spec_template, Mapping):
        try:
            spec_template = build_spec_template(json.loads(json.dumps(contract)))
        except Exception:
            spec_template = {}
    slide_size = tuple(float(v) for v in (contract.get("slide_size_pt") or [960.0, 540.0])[:2])
    synced: set[tuple[int, str]] = {
        (int(o["slide"]), str(o["slot_id"]))
        for g in contract.get("sync_groups") or []
        for o in g.get("occurrences") or []
        if isinstance(o, dict) and "slide" in o and "slot_id" in o
    }
    tpl_slides = (spec_template or {}).get("slides") or {}
    # A spec template written before slot semantics existed has no `_slot_info`: take the roles from a fresh build.
    info_slides: Mapping[str, Any] = tpl_slides
    if tpl_slides and not any(isinstance(v, dict) and v.get("_slot_info") for v in tpl_slides.values()):
        try:
            info_slides = build_spec_template(json.loads(json.dumps(contract))).get("slides") or {}
        except Exception:
            info_slides = tpl_slides

    with zipfile.ZipFile(str(src_p), "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist() if not n.endswith("/")}

    n_labels = 0
    per_slide: dict[str, int] = {}
    for sl in contract.get("slides") or []:
        part = str(sl.get("part") or "")
        if part not in zmap:
            continue
        s_no = int(sl["slide"])
        tpl = tpl_slides.get(str(s_no)) or {}
        info = tpl.get("_slot_info") or (info_slides.get(str(s_no)) or {}).get("_slot_info") or {}
        fillable = set((tpl.get("slots") or {}).keys())
        hidden = {str(x) for x in tpl.get("hide_slots") or []}
        hidden_pics = {int(x) for x in tpl.get("hide_pics") or [] if str(x).lstrip("-").isdigit()}
        root = ET.fromstring(zmap[part])
        tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if tree is None:
            continue
        next_id = max(
            (int(c.get("id")) for c in root.iter(f"{{{P_NS}}}cNvPr") if (c.get("id") or "").isdigit()),
            default=100,
        ) + 1
        followers = {
            str(f) for cl in sl.get("char_clusters") or [] if isinstance(cl, dict) for f in cl.get("follower_slot_ids") or []
        }
        marks: list[tuple[Box, str, str]] = []
        for slot in sl.get("slots") or []:
            sid = str(slot.get("slot_id") or "")
            bx = slot.get("box_pt") or []
            if len(bx) != 4 or slot.get("is_cluster_follower") or sid in followers:
                continue
            if float(bx[2]) <= 1.0 or float(bx[3]) <= 1.0:
                continue
            if (s_no, sid) in synced:
                kind, label = "sync", f"{sid} sync"
            elif sid in hidden or (fillable and sid not in fillable):
                kind, label = "hidden", f"{sid} ×"
            else:
                kind = "slot"
                label = f"{sid} {_short_role(info.get(sid, ''))}".strip()
            marks.append((tuple(float(v) for v in bx), label, kind))  # type: ignore[arg-type]
        for p in sl.get("replaceable_pics") or []:
            bx = p.get("box_pt") or []
            if len(bx) != 4:
                continue
            b4 = tuple(float(v) for v in bx)
            if b4[2] * b4[3] >= 0.85 * slide_size[0] * slide_size[1]:
                continue  # full-slide backdrop: a frame around the whole page tells nothing
            pi = int(p.get("pic_idx", -1))
            marks.append((b4, f"pic {pi}" + (" ×" if pi in hidden_pics else ""), "hidden" if pi in hidden_pics else "pic"))  # type: ignore[arg-type]
        for ch in sl.get("charts") or []:
            bx = ch.get("box_pt") or []
            if len(bx) == 4:
                marks.append((tuple(float(v) for v in bx), f"chart {ch.get('chart_idx')}", "chart"))  # type: ignore[arg-type]
        for tb in sl.get("tables") or []:
            bx = tb.get("box_pt") or []
            if len(bx) == 4:
                marks.append((tuple(float(v) for v in bx), f"table {tb.get('table_idx')} ({tb.get('rows')}x{tb.get('cols')})", "table"))  # type: ignore[arg-type]
        # Larger elements first so small tags stay on top.
        for b4, label, kind in sorted(marks, key=lambda m: -(m[0][2] * m[0][3])):
            for el in _label_shapes(next_id, b4, label, kind, slide_size):  # type: ignore[arg-type]
                tree.append(el)
            next_id += 2
            n_labels += 1
        per_slide[str(s_no)] = len(marks)
        zmap[part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    out_p = Path(out_pptx)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(str(out_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)
    return {"out_pptx": str(out_p), "labels": n_labels, "slides": per_slide}


__all__ = ["build_slot_map_pptx"]

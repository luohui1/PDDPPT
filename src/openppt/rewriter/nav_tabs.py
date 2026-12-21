"""Chapter navigation bars: tab labels from the TOC and the active-tab highlight on the page's own chapter.

Templates with a side / top navigation bar draw every content page with one tab highlighted (a filled pill behind it,
an arrow beside it, white bold text) - the tab of the sample page the template author made. Copying that page for
every chapter keeps the highlight on the same tab everywhere. `move_active_nav_tab` finds the highlighted tab by its
markers (a shape behind that tab only, a small arrow / dot lined up with that tab only) or, failing that, by its odd
text style, then moves the markers to the tab of the page's chapter and swaps the two tabs' text styles.
`nav_short_label` gives the chapter name a nav tab can hold.
"""
from __future__ import annotations

import copy
import re
from typing import Any, Callable, Optional, Sequence

from lxml import etree as ET

from ..ooxml.package import A_NS

Box = tuple[float, float, float, float]

_NAV_SPLIT_RE = re.compile(r"\s*(?:与|和|及|以及|、|：|:|，|,|/|｜|\||—|-|\s)\s*")


def _units(text: str) -> float:
    return sum(1.0 if ord(ch) > 0x2E7F else 0.5 for ch in str(text or "") if not ch.isspace())


def nav_short_label(name: str, cap: float) -> str:
    """The chapter name a nav tab of ``cap`` characters can hold: whole, else its first phrase, else cut.

    '研究背景与意义' (cap 4) -> '研究背景'; '实验与结果' -> '实验'; '研究方法' stays."""
    name = re.sub(r"\s+", " ", str(name or "")).strip()
    if not name or cap <= 0 or _units(name) <= cap + 0.3:
        return name
    joined = re.sub(r"(?<=[㐀-鿿])(?:与|和|及|、)(?=[㐀-鿿])", "", name)
    if joined != name and _units(joined) <= cap + 0.3:
        return joined  # '实验与结果' -> '实验结果'
    for part in _NAV_SPLIT_RE.split(name):
        part = part.strip()
        if part and 2.0 <= _units(part) <= cap + 0.3:
            return part
    out = ""
    for ch in name:
        if _units(out + ch) > cap + 0.3:
            break
        out += ch
    return out.strip() or name[: max(1, int(cap))]


def _center(b: Box) -> tuple[float, float]:
    return b[0] + b[2] / 2.0, b[1] + b[3] / 2.0


def _contains(b: Box, pt: tuple[float, float], pad: float = 1.0) -> bool:
    return b[0] - pad <= pt[0] <= b[0] + b[2] + pad and b[1] - pad <= pt[1] <= b[1] + b[3] + pad


def _geom_key(el: ET._Element) -> str:
    pg = el.find(f".//{{{A_NS}}}prstGeom")
    if pg is not None:
        return str(pg.get("prst") or "")
    return "cust" if el.find(f".//{{{A_NS}}}custGeom") is not None else el.tag.split("}")[-1]


def _first_rpr(el: ET._Element) -> Optional[ET._Element]:
    for r in el.iter(f"{{{A_NS}}}r"):
        t = r.find(f"{{{A_NS}}}t")
        if t is not None and (t.text or "").strip():
            return r.find(f"{{{A_NS}}}rPr")
    return None


def _style_signature(el: ET._Element) -> str:
    """Bold flag and text fill of a tab label (run properties first, then the box's own list style)."""
    bold = ""
    fill = ""
    rpr = _first_rpr(el)
    sources = [rpr] if rpr is not None else []
    lst = el.find(f".//{{{A_NS}}}lstStyle")
    if lst is not None:
        sources.extend(lst.iter(f"{{{A_NS}}}defRPr"))
    for p_pr in el.iter(f"{{{A_NS}}}pPr"):
        sources.extend(p_pr.findall(f"{{{A_NS}}}defRPr"))
    for src in sources:
        if src is None:
            continue
        if not bold and src.get("b") is not None:
            bold = "b1" if src.get("b") in ("1", "true") else "b0"
        if not fill:
            for tag in ("solidFill", "gradFill", "noFill", "pattFill"):
                f = src.find(f"{{{A_NS}}}{tag}")
                if f is not None:
                    fill = ET.tostring(f, method="c14n").decode("utf-8", "replace")
                    fill = re.sub(r"\sxmlns(:\w+)?=\"[^\"]*\"", "", fill)
                    break
    return f"{bold or 'b0'}|{fill}"


def _axis(tab_boxes: Sequence[Box]) -> str:
    cx = [_center(b)[0] for b in tab_boxes]
    cy = [_center(b)[1] for b in tab_boxes]
    return "y" if (max(cy) - min(cy)) >= (max(cx) - min(cx)) else "x"


def find_active_tab(
    tabs: Sequence[tuple[int, ET._Element, Box]],
    decor: Sequence[tuple[ET._Element, Box]],
) -> tuple[Optional[int], list[ET._Element], str]:
    """(position in ``tabs`` of the highlighted tab, its marker shapes, how it was found) or (None, [], reason)."""
    if len(tabs) < 2:
        return None, [], "fewer_than_two_tabs"
    boxes = [b for _k, _e, b in tabs]
    axis = _axis(boxes)
    a_i = 1 if axis == "y" else 0
    centers = [_center(b) for b in boxes]
    along = sorted(c[a_i] for c in centers)
    pitch = min((b - a) for a, b in zip(along, along[1:])) if len(along) >= 2 else 40.0
    pitch = max(pitch, 8.0)
    tab_els = {id(e) for _k, e, _b in tabs}
    votes: dict[int, list[ET._Element]] = {}
    small_by_tab: dict[int, list[tuple[ET._Element, Box]]] = {}
    for el, bx in decor:
        if id(el) in tab_els or bx[2] <= 0.5 or bx[3] <= 0.5:
            continue
        inside = [i for i, c in enumerate(centers) if _contains(bx, c)]
        if len(inside) == 1:
            i = inside[0]
            t_area = max(1.0, boxes[i][2] * boxes[i][3])
            if 0.4 * t_area <= bx[2] * bx[3] <= 4.0 * t_area:
                votes.setdefault(i, []).append(el)  # a pill / bar drawn behind this tab only
            continue
        if inside:
            continue  # a backdrop behind several tabs
        size_along = bx[3] if axis == "y" else bx[2]
        if size_along > 0.8 * pitch:
            continue
        c = _center(bx)
        aligned = [i for i, tc in enumerate(centers) if abs(tc[a_i] - c[a_i]) <= 0.3 * pitch]
        cross = abs(c[1 - a_i] - centers[aligned[0]][1 - a_i]) if aligned else 1e9
        cross_span = (boxes[aligned[0]][2] if axis == "y" else boxes[aligned[0]][3]) if aligned else 0.0
        if len(aligned) == 1 and cross <= cross_span * 1.2 + 40.0:
            small_by_tab.setdefault(aligned[0], []).append((el, bx))
    # A small shape beside one tab marks it only when no look-alike sits beside the other tabs (bullets, icons).
    for i, items in small_by_tab.items():
        for el, bx in items:
            twins = [
                1 for j, others in small_by_tab.items() if j != i
                for o_el, o_bx in others
                if _geom_key(o_el) == _geom_key(el) and abs(o_bx[2] - bx[2]) <= 0.25 * max(bx[2], 1.0)
                and abs(o_bx[3] - bx[3]) <= 0.25 * max(bx[3], 1.0)
            ]
            if not twins:
                votes.setdefault(i, []).append(el)
    if len(votes) == 1:
        i = next(iter(votes))
        return i, votes[i], "marker"
    sigs = [_style_signature(e) for _k, e, _b in tabs]
    counts: dict[str, int] = {}
    for s in sigs:
        counts[s] = counts.get(s, 0) + 1
    odd = [i for i, s in enumerate(sigs) if counts[s] == 1]
    if len(odd) == 1 and len(tabs) >= 3 and max(counts.values()) >= 2:
        i = odd[0]
        return i, votes.get(i, []), "style"
    return None, [], "no_highlight" if not votes else "ambiguous_markers"


def _text_style_parts(el: ET._Element) -> dict[str, Any]:
    tx = el.find(f".//{{{A_NS}}}lstStyle/..")
    lst = el.find(f".//{{{A_NS}}}lstStyle")
    p0 = el.find(f".//{{{A_NS}}}p")
    ppr = p0.find(f"{{{A_NS}}}pPr") if p0 is not None else None
    end = p0.find(f"{{{A_NS}}}endParaRPr") if p0 is not None else None
    return {
        "tx": tx,
        "lst": copy.deepcopy(lst) if lst is not None else None,
        "ppr": copy.deepcopy(ppr) if ppr is not None else None,
        "rpr": copy.deepcopy(_first_rpr(el)) if _first_rpr(el) is not None else None,
        "end": copy.deepcopy(end) if end is not None else None,
    }


def _apply_text_style(el: ET._Element, st: dict[str, Any]) -> None:
    lst = el.find(f".//{{{A_NS}}}lstStyle")
    if lst is not None and st["lst"] is not None:
        lst.getparent().replace(lst, copy.deepcopy(st["lst"]))
    for p in el.iter(f"{{{A_NS}}}p"):
        old_ppr = p.find(f"{{{A_NS}}}pPr")
        if st["ppr"] is not None:
            new_ppr = copy.deepcopy(st["ppr"])
            if old_ppr is not None:
                p.replace(old_ppr, new_ppr)
            else:
                p.insert(0, new_ppr)
        elif old_ppr is not None:
            p.remove(old_ppr)
        for r in p.findall(f"{{{A_NS}}}r"):
            old = r.find(f"{{{A_NS}}}rPr")
            own_sz = old.get("sz") if old is not None else None
            new = copy.deepcopy(st["rpr"]) if st["rpr"] is not None else ET.Element(f"{{{A_NS}}}rPr", lang="zh-CN")
            if own_sz:
                new.set("sz", own_sz)  # the fit may have sized this label; keep it
            elif new.get("sz") and old is not None and old.get("sz") is None:
                pass
            if old is not None:
                r.replace(old, new)
            else:
                r.insert(0, new)
        end = p.find(f"{{{A_NS}}}endParaRPr")
        if end is not None and st["end"] is not None:
            p.replace(end, copy.deepcopy(st["end"]))


def move_active_nav_tab(
    tabs: Sequence[tuple[int, ET._Element, Box]],
    decor: Sequence[tuple[ET._Element, Box]],
    target_nav_index: int,
    shift: Callable[[ET._Element, float, float], None],
) -> dict[str, Any]:
    """Put the nav highlight on the tab whose nav index is ``target_nav_index``.

    ``tabs``: (nav_index, element, world box) of the nav labels kept on the page; ``decor``: (element, world box) of
    the page's non-text shapes; ``shift(el, dx, dy)`` moves a shape in slide points. Returns a record with
    ``moved`` (bool), ``from`` / ``to`` nav indices and ``how``.
    """
    rec: dict[str, Any] = {"moved": False, "to": int(target_nav_index)}
    act, markers, how = find_active_tab(tabs, decor)
    rec["how"] = how
    if act is None:
        return rec
    rec["from"] = int(tabs[act][0])
    tgt = next((i for i, (k, _e, _b) in enumerate(tabs) if int(k) == int(target_nav_index)), None)
    if tgt is None:
        rec["how"] = "target_tab_missing"
        return rec
    if tgt == act:
        rec["how"] = "already_active"
        return rec
    a_box, t_box = tabs[act][2], tabs[tgt][2]
    (acx, acy), (tcx, tcy) = _center(a_box), _center(t_box)
    axis = _axis([b for _k, _e, b in tabs])
    dx, dy = (0.0, tcy - acy) if axis == "y" else (tcx - acx, 0.0)
    for el in markers:
        shift(el, dx, dy)
    a_el, t_el = tabs[act][1], tabs[tgt][1]
    if _style_signature(a_el) != _style_signature(t_el):
        a_style, t_style = _text_style_parts(a_el), _text_style_parts(t_el)
        _apply_text_style(t_el, a_style)
        _apply_text_style(a_el, t_style)
        rec["styles_swapped"] = True
    rec.update({"moved": True, "markers": len(markers), "shift_pt": [round(dx, 1), round(dy, 1)]})
    return rec

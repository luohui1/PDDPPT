"""Template navigation bars drawn on slide layouts / masters.

53-药店调研 puts "调研背景 | 调研对象 | 调研过程 | … | 总结展望" across the top of its content layouts. The slot contract
only covers slide shapes, so no spec can rewrite those tabs: on a deck about family doctors they announce a survey
report on every page (r7_clinic). When none of the tab labels shows up in the deck's own text, the row goes: its
labels and the small tab / separator shapes inside it. Full-width header bars stay.
"""

from __future__ import annotations

import re
from typing import Iterable

from lxml import etree as ET

from ..ooxml.package import A_NS, P_NS
from .pic_frames import world_boxes

Box = tuple[float, float, float, float]

NAV_MAX_CHARS = 6
NAV_MIN_ITEMS = 4
_WS_RE = re.compile(r"\s+")


def _local(el: ET._Element) -> str:
    return el.tag.split("}")[-1] if isinstance(el.tag, str) else ""


def _text(el: ET._Element) -> str:
    return _WS_RE.sub("", "".join(t.text or "" for t in el.iter(f"{{{A_NS}}}t")))


def nav_rows(sp_tree: ET._Element, slide_size_pt: tuple[float, float]) -> list[list[tuple[ET._Element, Box, str]]]:
    """Rows of >= 4 short, distinct non-placeholder labels in the top band, spread over >= 30 % of the width."""
    sw, sh = slide_size_pt
    boxes = world_boxes(sp_tree)
    labels: list[tuple[ET._Element, Box, str]] = []
    for el, b in boxes.items():
        if _local(el) != "sp" or el.find(f".//{{{P_NS}}}ph") is not None:
            continue
        t = _text(el)
        if not t or len(t) > NAV_MAX_CHARS or b[1] + b[3] > 0.16 * sh:
            continue
        labels.append((el, b, t))
    labels.sort(key=lambda z: z[1][1] + z[1][3] / 2.0)
    rows: list[list[tuple[ET._Element, Box, str]]] = []
    for item in labels:
        cy = item[1][1] + item[1][3] / 2.0
        if rows:
            r_cy = sum(z[1][1] + z[1][3] / 2.0 for z in rows[-1]) / len(rows[-1])
            if abs(cy - r_cy) <= max(6.0, 0.5 * item[1][3]):
                rows[-1].append(item)
                continue
        rows.append([item])
    out = []
    for row in rows:
        texts = [t for _e, _b, t in row]
        if len(row) < NAV_MIN_ITEMS or len(set(texts)) < len(texts):
            continue
        x0 = min(b[0] for _e, b, _t in row)
        x1 = max(b[0] + b[2] for _e, b, _t in row)
        if x1 - x0 >= 0.3 * sw:
            out.append(sorted(row, key=lambda z: z[1][0]))
    return out


def strip_nav_row(sp_tree: ET._Element, row: list[tuple[ET._Element, Box, str]]) -> int:
    """Remove the row's labels and the small textless shapes (tabs, highlight, separators) lying inside it."""
    boxes = world_boxes(sp_tree)
    x0 = min(b[0] for _e, b, _t in row) - 8.0
    x1 = max(b[0] + b[2] for _e, b, _t in row) + 8.0
    y0 = min(b[1] for _e, b, _t in row) - 6.0
    y1 = max(b[1] + b[3] for _e, b, _t in row) + 6.0
    gone: list[ET._Element] = [e for e, _b, _t in row]
    for el, b in boxes.items():
        if _local(el) not in ("sp", "cxnSp", "pic") or el in gone or el.find(f".//{{{P_NS}}}ph") is not None:
            continue
        if _text(el):
            continue
        inside = b[0] >= x0 and b[0] + b[2] <= x1 and b[1] >= y0 and b[1] + b[3] <= y1
        if inside and b[2] <= 0.35 * (x1 - x0):
            gone.append(el)
    n = 0
    for el in gone:
        par = el.getparent()
        if par is None:
            continue
        par.remove(el)
        n += 1
        while par is not None and par is not sp_tree and _local(par) == "grpSp" and not any(
            _local(c) in ("sp", "cxnSp", "pic", "grpSp", "graphicFrame") for c in par
        ):
            up = par.getparent()
            if up is None:
                break
            up.remove(par)
            par = up
    return n


def strip_layout_nav(zmap: dict[str, bytes], slide_size_pt: tuple[float, float], deck_texts: Iterable[str]) -> int:
    """Strip every layout / master nav row none of whose labels the deck's own text uses. Returns labels removed."""
    corpus = _WS_RE.sub("", "".join(str(t) for t in deck_texts))
    n = 0
    for part in [k for k in zmap if k.startswith(("ppt/slideLayouts/slideLayout", "ppt/slideMasters/slideMaster"))
                 and k.endswith(".xml")]:
        try:
            root = ET.fromstring(zmap[part])
        except ET.XMLSyntaxError:
            continue
        tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if tree is None:
            continue
        changed = False
        for row in nav_rows(tree, slide_size_pt):
            if any(t in corpus for _e, _b, t in row):
                continue
            n += len(row)
            strip_nav_row(tree, row)
            changed = True
        if changed:
            zmap[part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    return n


__all__ = ["nav_rows", "strip_layout_nav", "strip_nav_row"]

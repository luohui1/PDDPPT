"""Package-level repairs for markup PowerPoint refuses to open (``RENDER_COM_FAILED`` / "PowerPoint could not open
the file") although the zip and every XML part are well formed. Both were found in outside-model test decks:

- an ink stroke (``<p:contentPart>`` inside ``<mc:AlternateContent>``) whose ``r:id`` is gone or points at nothing:
  the ink part did not survive the splice, so the choice branch is dead. The whole block is dropped (its fallback
  picture is not valid primary content);
- a chart category cache written as ``<c:numRef>/<c:numCache>`` with text points (``2025E``, ``Q1``): numCache may
  only hold numbers. The reference becomes ``<c:strRef>/<c:strCache>`` with the same formula and points. A value
  cache with text points keeps its numeric points only (a blank point is legal, a text one is not).

`heal_powerpoint_blockers` runs once on the finished package map (assembly and rewrite), like the connector healer;
`find_powerpoint_blockers` lists what is left for `Package.validate`.
"""
from __future__ import annotations

import posixpath
import re
from typing import Iterable, Optional

from lxml import etree as ET

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
C_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

_DRAWING_PART_RE = re.compile(r"ppt/(?:slides/slide|slideLayouts/slideLayout|slideMasters/slideMaster)\d+\.xml")
_CHART_PART_RE = re.compile(r"ppt/charts/[^/]+\.xml")
_CATEGORY_TAGS = (f"{{{C_NS}}}cat", f"{{{C_NS}}}xVal")


def _rels_name(part: str) -> str:
    d, b = posixpath.split(part)
    return f"{d}/_rels/{b}.rels"


def _live_rel_ids(zmap: dict[str, bytes], part: str) -> set[str]:
    """Relationship ids of `part` whose internal target exists in the package (external ones count as live)."""
    data = zmap.get(_rels_name(part))
    if not data:
        return set()
    try:
        root = ET.fromstring(data)
    except ET.XMLSyntaxError:
        return set()
    base = posixpath.dirname(part)
    live: set[str] = set()
    for rel in root:
        rid = rel.get("Id")
        if not rid:
            continue
        if rel.get("TargetMode") == "External":
            live.add(rid)
            continue
        tgt = rel.get("Target", "")
        full = tgt.lstrip("/") if tgt.startswith("/") else posixpath.normpath(posixpath.join(base, tgt))
        if full in zmap:
            live.add(rid)
    return live


def _dead_content_parts(root: ET._Element, live: set[str]) -> list[ET._Element]:
    return [
        cp
        for cp in root.iter(f"{{{P_NS}}}contentPart")
        if (cp.get(f"{{{R_NS}}}id") or "") not in live
    ]


def _heal_content_parts(root: ET._Element, live: set[str]) -> int:
    """Drop each dead ink block (the whole ``mc:AlternateContent``); returns how many were dropped.

    The ``mc:Fallback`` picture is not reused: PowerPoint writes it as a bare ``p:pic`` without ``p:cNvPicPr`` /
    ``p:nvPr``, which it tolerates only inside a fallback branch and refuses as primary content. A stray ink stroke
    is template debris anyway."""
    fixed = 0
    for cp in _dead_content_parts(root, live):
        if cp.getparent() is None:
            continue  # already removed with an earlier block
        alt = next((a for a in cp.iterancestors(f"{{{MC_NS}}}AlternateContent")), None)
        victim = alt if alt is not None else cp
        parent = victim.getparent()
        if parent is None:
            continue
        parent.remove(victim)
        fixed += 1
    return fixed


def _is_number(text: Optional[str]) -> bool:
    if text is None:
        return False
    try:
        float(text.strip())
    except ValueError:
        return False
    return bool(text.strip())


def _text_points(cache: ET._Element) -> list[ET._Element]:
    return [
        pt for pt in cache.findall(f"{{{C_NS}}}pt") if not _is_number(pt.findtext(f"{{{C_NS}}}v"))
    ]


def num_ref_to_str_ref(num_ref: ET._Element) -> ET._Element:
    """Turn a ``c:numRef`` (formula + numCache) into an equivalent ``c:strRef`` in place; returns the new element."""
    sr = ET.Element(f"{{{C_NS}}}strRef")
    f_el = num_ref.find(f"{{{C_NS}}}f")
    if f_el is not None:
        sr.append(f_el)
    nc = num_ref.find(f"{{{C_NS}}}numCache")
    sc = ET.SubElement(sr, f"{{{C_NS}}}strCache")
    pts = nc.findall(f"{{{C_NS}}}pt") if nc is not None else []
    cnt = nc.find(f"{{{C_NS}}}ptCount") if nc is not None else None
    ET.SubElement(sc, f"{{{C_NS}}}ptCount", val=(cnt.get("val") if cnt is not None else str(len(pts))))
    for pt in pts:
        npt = ET.SubElement(sc, f"{{{C_NS}}}pt", idx=pt.get("idx", "0"))
        ET.SubElement(npt, f"{{{C_NS}}}v").text = pt.findtext(f"{{{C_NS}}}v") or ""
    parent = num_ref.getparent()
    if parent is not None:
        parent.replace(num_ref, sr)
    return sr


def _heal_chart_caches(root: ET._Element) -> dict[str, int]:
    out = {"category_caches_to_text": 0, "text_value_points_dropped": 0}
    for nr in list(root.iter(f"{{{C_NS}}}numRef")):
        nc = nr.find(f"{{{C_NS}}}numCache")
        if nc is None:
            continue
        bad = _text_points(nc)
        if not bad:
            continue
        parent = nr.getparent()
        if parent is not None and parent.tag in _CATEGORY_TAGS:
            num_ref_to_str_ref(nr)
            out["category_caches_to_text"] += 1
        else:
            for pt in bad:
                nc.remove(pt)
            out["text_value_points_dropped"] += len(bad)
    # Literal caches (c:numLit) follow the same rule.
    for nl in root.iter(f"{{{C_NS}}}numLit"):
        bad = _text_points(nl)
        for pt in bad:
            nl.remove(pt)
        out["text_value_points_dropped"] += len(bad)
    return out


def heal_powerpoint_blockers(zmap: dict[str, bytes]) -> dict[str, int]:
    """Repair dead ink blocks on slides / layouts / masters and text in numeric chart caches, in place."""
    out = {"ink_blocks_dropped": 0, "category_caches_to_text": 0, "text_value_points_dropped": 0}
    for name in list(zmap):
        data = zmap[name]
        if _DRAWING_PART_RE.fullmatch(name):
            if b"contentPart" not in data:
                continue
            try:
                root = ET.fromstring(data)
            except ET.XMLSyntaxError:
                continue
            live = _live_rel_ids(zmap, name)
            if not _dead_content_parts(root, live):
                continue
            out["ink_blocks_dropped"] += _heal_content_parts(root, live)
            zmap[name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        elif _CHART_PART_RE.fullmatch(name):
            if b"numCache" not in data and b"numLit" not in data:
                continue
            try:
                root = ET.fromstring(data)
            except ET.XMLSyntaxError:
                continue
            res = _heal_chart_caches(root)
            if any(res.values()):
                for k, v in res.items():
                    out[k] += v
                zmap[name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    return out


def find_powerpoint_blockers(parts: Iterable[str], get_root, live_rel_ids) -> list[dict]:
    """Validation view: ``CONTENT_PART_UNBOUND`` per drawing part with a dead ink block, ``CHART_CACHE_NOT_NUMERIC``
    per chart part with text in a numeric cache. `get_root(name)` returns the parsed part, `live_rel_ids(name)` its
    relationship ids that resolve."""
    errors: list[dict] = []
    for name in parts:
        if _DRAWING_PART_RE.fullmatch(name):
            root = get_root(name)
            if root is not None and _dead_content_parts(root, live_rel_ids(name)):
                errors.append({"code": "CONTENT_PART_UNBOUND", "part": name})
        elif _CHART_PART_RE.fullmatch(name):
            root = get_root(name)
            if root is None:
                continue
            caches = list(root.iter(f"{{{C_NS}}}numCache")) + list(root.iter(f"{{{C_NS}}}numLit"))
            if any(_text_points(c) for c in caches):
                errors.append({"code": "CHART_CACHE_NOT_NUMERIC", "part": name})
    return errors

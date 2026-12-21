"""Connector hygiene: no `<a:stCxn>` / `<a:endCxn>` may point at a shape id that is not on the part.

PowerPoint refuses to open a slide whose connector is glued to a missing shape (``MISSING_CONNECTOR_TARGET`` in
`Package.validate`, ``RENDER_COM_FAILED`` in the renderer). Any step that deletes shapes (hide_pics, hide_slots,
dead-placeholder / emblem / watermark scrubs, TOC entry drops) can leave such a connector behind, so the rewriter runs
`heal_package_connectors` once on the finished package instead of patching every removal site.

Policy per connector end that points at a missing id:

- the id was on the part before the edit (the shape it was glued to has been removed): the connector is removed too,
  a line leading to an empty spot is template debris;
- the id was never on the part (the template already carried a stale glue reference): only the reference is dropped,
  the line keeps its own geometry and still draws where it did.
"""
from __future__ import annotations

import re
from typing import Iterable, Mapping, Optional

from lxml import etree as ET

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"

_GLUE_TAGS = (f"{{{A_NS}}}stCxn", f"{{{A_NS}}}endCxn")
_DRAWING_PART_RE = re.compile(r"ppt/(?:slides/slide|slideLayouts/slideLayout|slideMasters/slideMaster)\d+\.xml")


def _shape_ids(root: ET._Element) -> set[str]:
    return {c.get("id") or "" for c in root.iter(f"{{{P_NS}}}cNvPr")}


def has_glue(data: bytes) -> bool:
    return b"stCxn" in data or b"endCxn" in data


def part_shape_ids(data: bytes) -> set[str]:
    """Shape ids on one drawing part (cheap enough to snapshot every slide before an edit)."""
    try:
        return _shape_ids(ET.fromstring(data))
    except ET.XMLSyntaxError:
        return set()


def dangling_glue(root: ET._Element) -> list[str]:
    """Ids referenced by connector glue that no shape on this part carries."""
    ids = _shape_ids(root)
    return [g.get("id") or "" for tag in _GLUE_TAGS for g in root.iter(tag) if (g.get("id") or "") not in ids]


def heal_dangling_connectors(root: ET._Element, prior_ids: Optional[Iterable[str]] = None) -> dict[str, int]:
    """Fix every connector on one part whose glue points at a missing shape (see module doc for the policy).

    `prior_ids`: shape ids the part carried before the edit; None means unknown, in which case a connector glued to
    a missing shape is removed (the conservative reading: something deleted its shape). Returns counts.
    """
    prior = set(prior_ids) if prior_ids is not None else None
    dropped = 0
    stripped = 0
    while True:
        ids = _shape_ids(root)
        changed = False
        for cxn in list(root.iter(f"{{{P_NS}}}cxnSp")):
            glue = [g for tag in _GLUE_TAGS for g in cxn.iter(tag)]
            missing = [g for g in glue if (g.get("id") or "") not in ids]
            if not missing:
                continue
            removed_target = prior is None or any((g.get("id") or "") in prior for g in missing)
            parent = cxn.getparent()
            if removed_target and parent is not None:
                parent.remove(cxn)
                dropped += 1
                changed = True
                continue
            for g in missing:
                g_parent = g.getparent()
                if g_parent is not None:
                    g_parent.remove(g)
                    stripped += 1
        # A removed connector can itself have been a glue target (rare): go round once more.
        if not changed:
            break
    # Glue outside a p:cxnSp (malformed templates) has no line to keep: drop the reference.
    ids = _shape_ids(root)
    for tag in _GLUE_TAGS:
        for g in list(root.iter(tag)):
            if (g.get("id") or "") not in ids and g.getparent() is not None:
                g.getparent().remove(g)
                stripped += 1
    return {"connectors_dropped": dropped, "connector_refs_stripped": stripped}


def snapshot_shape_ids(zmap: Mapping[str, bytes]) -> dict[str, set[str]]:
    """Shape ids of every drawing part that carries connector glue (the only parts the healer can need)."""
    return {
        name: part_shape_ids(data)
        for name, data in zmap.items()
        if _DRAWING_PART_RE.fullmatch(name) and has_glue(data)
    }


def heal_package_connectors(
    zmap: dict[str, bytes],
    prior_ids_by_part: Optional[Mapping[str, set[str]]] = None,
) -> dict[str, int]:
    """Run `heal_dangling_connectors` over every slide / layout / master part in place; returns summed counts plus
    ``dangling_left`` (always 0 unless a part fails to parse).

    `prior_ids_by_part`: `snapshot_shape_ids` taken before the edit; ``{}`` unglues every stale reference and removes
    nothing (assembly: nothing was deleted on purpose); None removes every connector glued to a missing shape.
    """
    out = {"connectors_dropped": 0, "connector_refs_stripped": 0, "dangling_left": 0}
    for name in list(zmap):
        if not _DRAWING_PART_RE.fullmatch(name):
            continue
        data = zmap[name]
        if not has_glue(data):
            continue
        try:
            root = ET.fromstring(data)
        except ET.XMLSyntaxError:
            continue
        if not dangling_glue(root):
            continue
        # A part missing from the snapshot had no glue before the edit: whatever glue it has now never had a shape
        # this run deleted, so it is only unglued.
        prior = prior_ids_by_part.get(name, set()) if prior_ids_by_part is not None else None
        res = heal_dangling_connectors(root, prior)
        out["connectors_dropped"] += res["connectors_dropped"]
        out["connector_refs_stripped"] += res["connector_refs_stripped"]
        out["dangling_left"] += len(dangling_glue(root))
        zmap[name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    return out

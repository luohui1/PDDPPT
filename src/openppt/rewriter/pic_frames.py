"""Shapes that only frame a picture: when the picture is hidden they go with it, or the slide shows an empty frame.

Template photo slots are rarely a bare `<p:pic>`: a black or gold border, a drop-shadow twin, corner brackets, a glass
overlay or a whole bracket group sits around or on top of the photo. `hide_pics` used to remove the photo alone and
left these behind (black empty photo frames on t1 slide 6). `picture_frame_shapes` finds them:

- the outermost group that holds the picture plus decoration only (no live text, no chart / table, no other kept
  picture) and wraps it tightly;
- ungrouped text-free shapes that enclose the picture with a narrow margin, sit on it as an overlay, or repeat it as
  an offset shadow, as long as no kept text, chart, table or other kept picture lies inside them (a card that also
  holds the caption is a card, not a frame).
"""
from __future__ import annotations

from typing import Iterable, Optional, Sequence

from lxml import etree as ET

from ..ooxml.package import A_NS, C_NS, P_NS
from .slot_contract import _iter_tree_world

Box = tuple[float, float, float, float]

_SHAPE_TAGS = ("sp", "pic", "grpSp", "cxnSp", "graphicFrame")


def _local(el: ET._Element) -> str:
    return el.tag.split("}")[-1] if isinstance(el.tag, str) else ""


def _area(b: Box) -> float:
    return max(0.0, b[2]) * max(0.0, b[3])


def _center_in(b: Box, outer: Box, pad: float = 0.0) -> bool:
    cx, cy = b[0] + b[2] * 0.5, b[1] + b[3] * 0.5
    return outer[0] - pad <= cx <= outer[0] + outer[2] + pad and outer[1] - pad <= cy <= outer[1] + outer[3] + pad


def _has_live_text(el: ET._Element, removed: set[int]) -> bool:
    for sp in [el] if _local(el) == "sp" else el.iter(f"{{{P_NS}}}sp"):
        if id(sp) in removed:
            continue
        if any((t.text or "").strip() for t in sp.iter(f"{{{A_NS}}}t")):
            return True
    return False


def _blip_shapes(el: ET._Element) -> list[ET._Element]:
    out = [p for p in el.iter(f"{{{P_NS}}}pic")]
    out += [s for s in el.iter(f"{{{P_NS}}}sp") if s.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill") is not None]
    if _local(el) in ("pic", "sp") and el not in out and (
        _local(el) == "pic" or el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill") is not None
    ):
        out.append(el)
    return out


def world_boxes(sp_tree: ET._Element) -> dict[ET._Element, Box]:
    """World box of every leaf shape and every group (a group's box is the union of its leaves)."""
    boxes: dict[ET._Element, Box] = {}
    for _ln, el, box in _iter_tree_world(sp_tree):
        boxes[el] = box
        anc = el.getparent()
        while anc is not None and anc is not sp_tree and _local(anc) == "grpSp":
            if anc in boxes:
                gb = boxes[anc]
                x0, y0 = min(gb[0], box[0]), min(gb[1], box[1])
                x1, y1 = max(gb[0] + gb[2], box[0] + box[2]), max(gb[1] + gb[3], box[1] + box[3])
                boxes[anc] = (x0, y0, x1 - x0, y1 - y0)
            else:
                boxes[anc] = box
            anc = anc.getparent()
    return boxes


def _wraps(frame: Box, pic: Box, *, max_area_ratio: float) -> bool:
    """`frame` encloses `pic` with a narrow margin (border / mat / shadow plate around the photo)."""
    pw, ph = max(1.0, pic[2]), max(1.0, pic[3])
    margin = max(30.0, 0.24 * min(pw, ph))
    left, top = pic[0] - frame[0], pic[1] - frame[1]
    right = (frame[0] + frame[2]) - (pic[0] + pic[2])
    bottom = (frame[1] + frame[3]) - (pic[1] + pic[3])
    if min(left, top, right, bottom) < -4.0 or max(left, top, right, bottom) > margin:
        return False
    return _area(frame) <= max_area_ratio * pw * ph


def _overlay(frame: Box, pic: Box) -> bool:
    """`frame` lies on the photo (inner border, glass sheen, caption plate drawn over it) and covers most of it."""
    inside = (
        frame[0] >= pic[0] - 4.0
        and frame[1] >= pic[1] - 4.0
        and frame[0] + frame[2] <= pic[0] + pic[2] + 4.0
        and frame[1] + frame[3] <= pic[1] + pic[3] + 4.0
    )
    return inside and _area(frame) >= 0.55 * _area(pic)


def _shadow_twin(frame: Box, pic: Box) -> bool:
    """`frame` repeats the photo's size a little offset (drop shadow / stacked-card plate)."""
    pw, ph = max(1.0, pic[2]), max(1.0, pic[3])
    return (
        abs(frame[2] - pw) <= max(6.0, 0.14 * pw)
        and abs(frame[3] - ph) <= max(6.0, 0.14 * ph)
        and abs(frame[0] - pic[0]) <= max(24.0, 0.16 * pw)
        and abs(frame[1] - pic[1]) <= max(24.0, 0.16 * ph)
    )


def picture_frame_shapes(
    pic_el: ET._Element,
    pic_box: Box,
    sp_tree: ET._Element,
    *,
    slide_area: float,
    removed: Iterable[ET._Element] = (),
    keep_boxes: Sequence[Box] = (),
    boxes: Optional[dict[ET._Element, Box]] = None,
) -> list[ET._Element]:
    """Shapes to remove together with the hidden picture `pic_el` (see module doc). `removed`: shapes already going
    (hidden slots / pictures) — they neither protect a frame nor count as its content. `keep_boxes`: kept text slots,
    charts, tables and kept pictures; a candidate frame holding the centre of any of them stays."""
    removed_ids = {id(e) for e in removed}
    removed_ids.add(id(pic_el))
    wb = boxes if boxes is not None else world_boxes(sp_tree)
    p_area = max(1.0, _area(pic_box))
    out: list[ET._Element] = []

    def _protects(b: Box) -> bool:
        return any(_center_in(kb, b, pad=-2.0) for kb in keep_boxes)

    # 1. The outermost decoration-only group around the picture.
    anc = pic_el.getparent()
    group_pick: Optional[ET._Element] = None
    while anc is not None and anc is not sp_tree and _local(anc) == "grpSp":
        gb = wb.get(anc)
        if gb is None or _area(gb) > min(2.8 * p_area, 0.45 * slide_area):
            break
        if _has_live_text(anc, removed_ids):
            break
        if anc.find(f".//{{{C_NS}}}chart") is not None or anc.find(f".//{{{A_NS}}}tbl") is not None:
            break
        if any(id(b) not in removed_ids for b in _blip_shapes(anc) if b is not pic_el):
            break
        group_pick = anc
        anc = anc.getparent()
    if group_pick is not None:
        out.append(group_pick)
        removed_ids.update(id(e) for e in group_pick.iter())

    # 2. Text-free shapes around / on / behind the picture anywhere on the slide (whole groups before their leaves).
    ordered = sorted(wb.items(), key=lambda kv: 0 if _local(kv[0]) == "grpSp" else 1)
    for el, b in ordered:
        if id(el) in removed_ids or _local(el) not in ("sp", "grpSp", "pic"):
            continue
        if any(id(a) in removed_ids for a in el.iterancestors()):
            continue
        if _area(b) <= 0.0 or _area(b) >= 0.45 * slide_area:
            continue
        if _has_live_text(el, removed_ids):
            continue
        blips = [bp for bp in _blip_shapes(el) if id(bp) not in removed_ids]
        if blips:
            # Allow a decorative foil/ring <p:pic> or <a:blipFill> <p:sp> tightly framing the hidden photo (e.g. D018 gold rings)
            if not (len(blips) == 1 and blips[0] is el and _wraps(b, pic_box, max_area_ratio=2.4)):
                continue
            if any(abs(b[k] - kb[k]) <= 2.0 for kb in keep_boxes for k in range(4) if all(abs(b[m] - kb[m]) <= 2.0 for m in range(4))):
                continue
        if el.find(f".//{{{C_NS}}}chart") is not None or el.find(f".//{{{A_NS}}}tbl") is not None:
            continue
        if not (_wraps(b, pic_box, max_area_ratio=2.4) or _overlay(b, pic_box) or _shadow_twin(b, pic_box)):
            continue
        if _protects(b):
            continue
        out.append(el)
        removed_ids.update(id(e) for e in el.iter())
    return out

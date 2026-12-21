"""A page's one-sentence conclusion when its header title slot holds only a few characters.

Templates with a 3-character header tab ("痛点", "对比表") forced fillers to cut the conclusion headline. The spec
template's ``_title_plan`` names a wider slot on the page for the full headline when there is one; otherwise the
filler writes ``"headline": "..."`` on the slide and `place_headline_strip` puts it into the first free horizontal
band under the header (never over text, pictures, charts or tables), or reports that the page has no room.
"""
from __future__ import annotations

from typing import Any, Mapping, Optional

from lxml import etree as ET

from ..ooxml.package import A_NS
from ..ooxml.primitives import attach_text_body, make_shape_sp
from .slot_contract import _iter_tree_world, cjk_units

Box = tuple[float, float, float, float]
# Shape name of the placed strip: the gate's readability check reads it as a conclusion line (body size rule), not
# as the page title (16pt rule), since the strip may step down to 14pt to fit.
HEADLINE_SHAPE_NAME = "OpenPPT Headline"


def _has_text(el: ET._Element) -> bool:
    return any((t.text or "").strip() for t in el.iter(f"{{{A_NS}}}t"))


def find_headline_band(
    sp_tree: ET._Element,
    text: str,
    slide_size: tuple[float, float],
    *,
    anchor_x: Optional[float] = None,
    font_pt: float = 18.0,
    ph_boxes: Optional[Mapping[str, Any]] = None,
) -> Optional[tuple[Box, float]]:
    """(box, font_pt) of the first free band under the header that fits `text` on one line, or None.

    `ph_boxes` (`slot_contract.placeholder_boxes_for_slide`): placeholders without their own xfrm count as obstacles
    at the box they inherit from the layout / master."""
    sw, sh = float(slide_size[0]), float(slide_size[1])
    s_area = sw * sh
    header_bottom = 0.0
    obstacles: list[Box] = []
    for ln, el, b in _iter_tree_world(sp_tree, ph_boxes=ph_boxes):
        if b[2] <= 0.5 or b[3] <= 0.5:
            continue
        area = b[2] * b[3]
        if area >= 0.6 * s_area:
            continue  # backdrop
        txt = ln == "sp" and _has_text(el)
        if txt and b[1] < 0.2 * sh and b[1] + b[3] < 0.3 * sh:
            header_bottom = max(header_bottom, b[1] + b[3])
        if ln in ("pic", "graphicFrame") or txt or (ln == "sp" and area >= 300.0):
            obstacles.append(b)
    if header_bottom <= 0.0:
        header_bottom = 0.1 * sh
    left, right = 0.05 * sw, 0.95 * sw
    if anchor_x is not None and 0.02 * sw <= anchor_x < left:
        left = float(anchor_x)  # line up with the header title when it sits closer to the edge
    for pt in (font_pt, font_pt - 2.0, font_pt - 4.0):
        h = pt * 1.75
        need_w = cjk_units(text) * pt * 1.06 + 18.0
        if need_w > right - left:
            continue
        y = header_bottom + 6.0
        while y + h <= 0.46 * sh:
            band = sorted(
                (o for o in obstacles if o[1] < y + h and o[1] + o[3] > y),
                key=lambda o: o[0],
            )
            free: list[tuple[float, float]] = []
            cur = left
            for o in band:
                if o[0] > cur:
                    free.append((cur, min(o[0], right)))
                cur = max(cur, o[0] + o[2])
            if cur < right:
                free.append((cur, right))
            # A headline reads from the left: a sliver of free space at the right edge is not a place for it.
            start_max = max(0.35 * sw, (anchor_x or 0.0) + 24.0)
            fits = [(a, b) for a, b in free if b - a >= need_w and a <= start_max]
            if fits:
                if anchor_x is not None:
                    a0, b0 = min(fits, key=lambda ab: 0.0 if ab[0] <= anchor_x <= ab[1] else min(abs(ab[0] - anchor_x), abs(ab[1] - anchor_x)))
                    x = max(a0, min(anchor_x, b0 - need_w))
                else:
                    a0, b0 = fits[0]
                    x = a0
                return ((round(x, 1), round(y, 1), round(min(b0 - x, max(need_w, 0.45 * sw)), 1), round(h, 1)), pt)
            y += 4.0
    return None


def place_headline_strip(
    sp_tree: ET._Element,
    text: str,
    slide_size: tuple[float, float],
    *,
    shape_id: int,
    font_family: str,
    color_hex: str,
    anchor_x: Optional[float] = None,
    ph_boxes: Optional[Mapping[str, Any]] = None,
) -> Optional[Box]:
    """Add the headline text box in the free band (see `find_headline_band`); returns its box, or None (no room)."""
    found = find_headline_band(sp_tree, text, slide_size, anchor_x=anchor_x, ph_boxes=ph_boxes)
    if found is None:
        return None
    (x, y, w, h), pt = found
    sp = make_shape_sp(shape_id, HEADLINE_SHAPE_NAME, x / 72.0, y / 72.0, w / 72.0, h / 72.0)
    attach_text_body(
        sp,
        [text],
        font_family=font_family,
        font_pt=pt,
        min_font_pt=max(12.0, pt - 4.0),
        bold=True,
        color_hex=color_hex,
        align="l",
        anchor="ctr",
        l_ins_in=0.04,
        r_ins_in=0.04,
        t_ins_in=0.02,
        b_ins_in=0.02,
        box_in=(w / 72.0, h / 72.0),
        leading=1.1,
        space_after_pt=0.0,
    )
    sp_tree.append(sp)
    return (x, y, w, h)


_BODY_ROLES = ("card_body", "body", "bullet", "desc", "paragraph")
_SWAP_HL = (
    "openppt swap-slide work/assembled.pptx --contract work/contract.json --spec-template work/spec_template.json "
    "--spec work/rewrite_spec.json --slide {s} --scene {scene}"
)


def _slot_txt(val: Any) -> str:
    if isinstance(val, dict):
        val = val.get("t", val.get("text"))
    if isinstance(val, list):
        return "\n".join(str(x.get("t", "") if isinstance(x, dict) else x) for x in val)
    return str(val or "")


def headline_unplaced_fix(
    s_idx: int,
    headline: str,
    c_slots: list[dict[str, Any]],
    slot_vals: Mapping[str, Any],
    hidden: set[str],
    title_plan: Mapping[str, Any],
    scene: str,
) -> str:
    """The spec_warning for a headline the page cannot place, with the exact edits that do place it.

    Options in order: the first line of the page's widest kept body slot (written out as the slot's new list), the
    title slot when the sentence fits its cap, a swap-slide to a layout of the same scene, or dropping the key."""
    hl = str(headline or "").strip()
    opts: list[str] = []
    bodies = [
        g for g in c_slots
        if isinstance(g, dict) and str(g.get("role_hint") or "") in _BODY_ROLES and str(g.get("slot_id")) not in hidden
        and float((g.get("box_pt") or [0, 0, 0, 0])[2]) >= 180.0
    ]
    if bodies:
        b = max(bodies, key=lambda g: float((g.get("box_pt") or [0, 0, 0, 0])[2]) * float((g.get("box_pt") or [0, 0, 0, 0])[3]))
        b_sid = str(b.get("slot_id"))
        cur = [ln for ln in _slot_txt(slot_vals.get(b_sid)).split("\n") if ln.strip() and not ln.lstrip().startswith("[")]
        new_val = [hl] + cur
        import json as _json  # noqa: PLC0415

        opts.append(f"写成正文位第一行：\"slots\": {{\"{b_sid}\": {_json.dumps(new_val, ensure_ascii=False)}}}，并删掉 \"headline\"")
    t_sid = str(title_plan.get("title_slot") or "")
    t_cap = int(title_plan.get("title_cap") or 0)
    if t_sid and t_cap and cjk_units(hl) <= t_cap:
        opts.append(f"整句写进标题位：\"slots\": {{\"{t_sid}\": \"{hl}\"}}（≤{t_cap} 字），并删掉 \"headline\"")
    if scene:
        opts.append(f"换一张有结论位的版式：{_SWAP_HL.format(s=s_idx, scene=scene)}，再按输出的 new_slide_spec_template 填 headline")
    opts.append("这页不需要结论句就删掉 \"headline\"")
    marks = "①②③④⑤"
    return (
        f"Slide {s_idx}: headline「{hl}」没有地方放（页眉下方没有空白条，本页也没有空着的副标题/导语位）。"
        + "；".join(f"{marks[i]} {o}" for i, o in enumerate(opts))
    )


__all__ = ["find_headline_band", "headline_unplaced_fix", "place_headline_strip"]


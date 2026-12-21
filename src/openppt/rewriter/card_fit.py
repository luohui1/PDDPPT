"""Elastic card rows: drop the cards the author left empty and re-centre the rest.

A four-card template filled with three items used to keep the fourth card's frame, banner and icon as an empty
box in the middle of the row (r3_waste P4/P5), and an icon row kept five icons over three cards (r2_yanglao S05).
``plan_card_drop`` treats each card's head slot (or its body slot when cards have no head) as an entry, finds every
shape that repeats once per card at one common offset (frame, banner, icon, number, body text - the same proof the
elastic TOC uses), removes the dropped cards' own shapes and packs the kept cards at the row's pitch around the
row's original centre. Shapes shared by the whole row (a connector line, a wave) are nobody's and stay.
"""

from __future__ import annotations

from typing import Any, Sequence

from .toc_entries import close_entry_groups, entry_decoration_owners, toc_layout

Box = tuple[float, float, float, float]

__all__ = ["CARD_HEAD_ROLES", "CARD_BODY_ROLES", "card_entries", "plan_card_drop"]

CARD_HEAD_ROLES = ("card_title",)
CARD_BODY_ROLES = ("card_body",)


def card_entries(slots: Sequence[dict[str, Any]]) -> list[str]:
    """Slot ids of a slide's card entries: its card heads when it has at least three, else its card bodies."""
    for roles in (CARD_HEAD_ROLES, CARD_BODY_ROLES):
        ids = [str(s.get("slot_id")) for s in slots if isinstance(s, dict) and str(s.get("role_hint") or "") in roles]
        if len(ids) >= 3:
            return ids
    return []


def plan_card_drop(
    entries: Sequence[tuple[Any, Box, bool]],
    shapes: Sequence[tuple[Any, Box]],
) -> dict[str, Any]:
    """Plan removing the cards flagged True and packing the others.

    ``entries`` are ``(key, box, dropped)`` per card entry slot; ``shapes`` are the candidate decorations
    ``(key, box)``. Returns ``{"kind", "remove": [keys], "shifts": [(key, dx, dy)], "owned": {entry index: [keys]},
    "note"}``; only a one-row or one-column list is packed (a grid or a free layout returns no plan).
    """
    out: dict[str, Any] = {"kind": "free", "remove": [], "shifts": [], "owned": {}, "note": ""}
    dropped = [bool(d) for _k, _b, d in entries]
    kept = [i for i, d in enumerate(dropped) if not d]
    if len(entries) < 2 or not kept or not any(dropped):
        out["note"] = "nothing_to_drop"
        return out
    lay = toc_layout([b for _k, b, _d in entries])
    out["kind"] = lay["kind"]
    if lay["kind"] not in ("row", "column"):
        out["note"] = "not_one_row"
        return out
    per_entry, _torn = close_entry_groups(lay, entries, shapes, entry_decoration_owners(lay, shapes))
    owned: dict[int, list[Any]] = {}
    for k, _b, i in per_entry:
        owned.setdefault(i, []).append(k)
    out["owned"] = owned
    out["remove"] = [k for k, _b, i in per_entry if dropped[i]]
    axis = 0 if lay["kind"] == "row" else 1
    pitch = lay["pitch_x"] if axis == 0 else lay["pitch_y"]
    cents = lay["centres"]
    if pitch <= 0:
        out["note"] = "no_pitch"
        return out
    mid = (min(c[axis] for c in cents) + max(c[axis] for c in cents)) / 2.0
    order = sorted(kept, key=lambda i: cents[i][axis])
    start = mid - (len(order) - 1) * pitch / 2.0
    for r, i in enumerate(order):
        d = start + r * pitch - cents[i][axis]
        if abs(d) < 0.5:
            continue
        dx, dy = (d, 0.0) if axis == 0 else (0.0, d)
        out["shifts"].append((entries[i][0], dx, dy))
        out["shifts"] += [(k, dx, dy) for k in owned.get(i, [])]
    return out

"""Fit a template TOC to the deck's chapter count: drop surplus entries, clone missing ones, re-centre the list.

A TOC entry is rarely one shape: its title, number, subtitle, ring, icon, underline and pedestal are separate shapes
(often in separate groups). The entries' layout decides ownership:

* a column (vertical list): a shape belongs to the entry whose row band (+-half the row pitch) holds its centre, so a
  badge far to the left or a full-width underline still finds its row;
* a row (horizontal list): the same with column bands;
* a grid: row band and column band together;
* anything else (arc, scattered): the nearest entry within 0.75 pitch.

A shape is that entry's own decoration when another entry has a shape of the same size at the same offset - the
per-entry repetition that tells it from a slide-wide backdrop or the "目录" heading. Templates are not always identical
per entry (one ring holds an extra inner disc), so ownership is then closed over the OOXML groups: a group whose owned
shapes all belong to one entry, and which stays in that entry's band, is that entry's whole unit. Dropping an entry
removes its own decoration; the kept entries are re-centred on the list's old centre. Cloning copies the last entry
with its own decoration one pitch further, compressing the pitch when the list would leave the slide.
"""
from __future__ import annotations

import copy
from statistics import median
from typing import Any, Sequence

from lxml import etree as ET

from ..ooxml.package import A_NS, P_NS

Box = tuple[float, float, float, float]
_EMU_PER_PT = 12700.0
_LEAF_TAGS = ("sp", "pic", "cxnSp", "graphicFrame")


def _centre(b: Box) -> tuple[float, float]:
    return b[0] + b[2] / 2.0, b[1] + b[3] / 2.0


def _same_size(a: Box, b: Box) -> bool:
    return all(
        (max(x, y) <= 4.0) or (0.8 <= (x / y if y else 0.0) <= 1.25)
        for x, y in ((a[2], b[2]), (a[3], b[3]))
    )


def _clusters(vals: Sequence[float], tol: float) -> list[list[int]]:
    order = sorted(range(len(vals)), key=lambda i: vals[i])
    groups: list[list[int]] = []
    for i in order:
        if groups and vals[i] - vals[groups[-1][-1]] <= tol:
            groups[-1].append(i)
        else:
            groups.append([i])
    return groups


def _spread(vals: Sequence[float], groups: list[list[int]]) -> float:
    return sum(max(vals[i] for i in g) - min(vals[i] for i in g) for g in groups)


def toc_layout(boxes: Sequence[Box]) -> dict[str, Any]:
    """Classify entry title boxes as a column, row, grid or free layout, with pitches and alignment anchors."""
    n = len(boxes)
    lefts = [b[0] for b in boxes]
    tops = [b[1] for b in boxes]
    cxs = [_centre(b)[0] for b in boxes]
    cys = [_centre(b)[1] for b in boxes]
    tol_y = max(6.0, 0.5 * min(b[3] for b in boxes))
    tol_x = max(6.0, 0.25 * min(b[2] for b in boxes))
    rows = _clusters(cys, tol_y)
    cols_l, cols_c = _clusters(lefts, tol_x), _clusters(cxs, tol_x)
    cols = cols_l if len(cols_l) <= len(cols_c) else cols_c
    kind = "free"
    if n >= 2 and len(rows) == n and len(cols) == 1:
        kind = "column"
    elif n >= 2 and len(rows) == 1 and len(cols) == n:
        kind = "row"
    elif len(rows) >= 2 and len(cols) >= 2 and len(rows) * len(cols) >= n:
        cells = {(next(r for r, g in enumerate(rows) if i in g), next(c for c, g in enumerate(cols) if i in g)) for i in range(n)}
        if len(cells) == n and n >= (len(rows) - 1) * len(cols) + 1:  # only the last row may be partial
            kind = "grid"
    if kind == "free" and n >= 3 and len(rows) >= 2:
        # staggered rows sharing one centre line (S069: 3 entries over 2 set between them): "rows"
        mids = [(min(cxs[i] for i in g) + max(cxs[i] for i in g)) / 2.0 for g in rows]
        if max(mids) - min(mids) <= 2.0 * tol_x:
            kind = "rows"
    # Anchor each entry on the edge its column / row really aligns on (left edges vs centres, tops vs centres).
    ax = lefts if kind in ("column", "grid") and _spread(lefts, cols) <= _spread(cxs, cols) else cxs
    ay = tops if kind in ("row", "grid") and _spread(tops, rows) < _spread(cys, rows) else cys
    row_pos = sorted(median([cys[i] for i in g]) for g in rows)
    col_pos = sorted(median([ax[i] for i in g]) for g in cols)
    pitch_y = median([b - a for a, b in zip(row_pos, row_pos[1:])]) if len(row_pos) >= 2 else 0.0
    pitch_x = median([b - a for a, b in zip(col_pos, col_pos[1:])]) if len(col_pos) >= 2 else 0.0
    return {
        "kind": kind, "anchors": list(zip(ax, ay)), "centres": list(zip(cxs, cys)),
        "pitch_x": pitch_x, "pitch_y": pitch_y, "n_rows": len(rows), "n_cols": len(cols),
        "row_pos": row_pos, "col_pos": col_pos,
    }


def entry_decoration_owners(lay: dict[str, Any], shapes: Sequence[tuple[Any, Box]]) -> list[tuple[Any, Box, int]]:
    """Each entry's own decoration: same-size shapes that sit at one common offset from their entries' anchors.

    ``lay`` is ``toc_layout(entry boxes)``; ``shapes`` are ``(key, box)`` pairs with any key. Returns
    ``(key, box, entry index)`` for the shapes proven to repeat per entry; the rest have no owner.

    Shapes are grouped by size; inside a group the offset pairing the most shapes one-to-one with entries wins
    (then the smaller offset). This survives badges far to the left, full-width underlines and numbers that sit
    closer to the neighbouring title than to their own. The rest of a group is tried again for a second offset.
    """
    anchors = lay["anchors"]
    n = len(anchors)
    cents = lay["centres"]
    pmin = min(
        ((cents[i][0] - cents[j][0]) ** 2 + (cents[i][1] - cents[j][1]) ** 2) ** 0.5
        for i in range(n) for j in range(i + 1, n)
    )
    if pmin < 8.0:
        return []
    tol = max(8.0, min(0.12 * pmin, 24.0))
    need = max(2, -(-n // 2))
    kind, px, py = lay["kind"], lay["pitch_x"], lay["pitch_y"]

    def band_ok(d: tuple[float, float]) -> bool:
        if kind in ("column", "grid") and abs(d[1]) > py / 2.0:
            return False
        if kind in ("row", "grid") and abs(d[0]) > px / 2.0:
            return False
        return True

    # A family is every shape the size of its seed, and a shape may sit in several: a family is no longer keyed on
    # whichever shape came first, so a 37x51 "1" that is also the size of an earlier 46x46 fragment still pairs with
    # the 34x51 "2/3/4". A shape one family claims is out of the later ones.
    seeds: list[int] = []
    for idx, (_k, b) in enumerate(shapes):
        if not any(_same_size(shapes[s][1], b) for s in seeds):
            seeds.append(idx)
    fams = [[idx for idx, (_k, b) in enumerate(shapes) if _same_size(shapes[s][1], b)] for s in seeds]
    claimed: set[int] = set()
    out: list[tuple[Any, Box, int]] = []
    for fam in fams:
        left = [m for m in fam if m not in claimed]
        while len(left) >= 2:
            mcs = {m: _centre(shapes[m][1]) for m in left}
            cands = {
                (round(mcs[m][0] - anchors[i][0], 1), round(mcs[m][1] - anchors[i][1], 1))
                for m in left for i in range(n)
            }
            best: tuple[tuple[float, float, float], list[tuple[int, int]]] | None = None
            for d in cands:
                if not band_ok(d):
                    continue
                pairs = []
                for m in left:
                    r, i = min(
                        (((mcs[m][0] - anchors[i][0] - d[0]) ** 2 + (mcs[m][1] - anchors[i][1] - d[1]) ** 2) ** 0.5, i)
                        for i in range(n)
                    )
                    if r <= tol:
                        pairs.append((r, m, i))
                pairs.sort()
                used_e: set[int] = set()
                used_m: set[int] = set()
                sel: list[tuple[int, int]] = []
                res = 0.0
                for r, m, i in pairs:
                    if i in used_e or m in used_m:
                        continue
                    used_e.add(i)
                    used_m.add(m)
                    sel.append((m, i))
                    res += r
                key = (-float(len(sel)), res, abs(d[0]) + abs(d[1]))
                if best is None or key < best[0]:
                    best = (key, sel)
            if best is None or len(best[1]) < need:
                break
            out += [(shapes[m][0], shapes[m][1], i) for m, i in best[1]]
            taken = {m for m, _i in best[1]}
            claimed |= taken
            left = [m for m in left if m not in taken]
    return out


_per_entry = entry_decoration_owners  # the old private name, kept for callers and probes written against it


def _in_band(lay: dict[str, Any], b: Box, i: int) -> bool:
    """Whether box ``b`` stays in entry ``i``'s own band along the list: its centre within half a pitch of the entry's
    centre and its extent at most 1.2 pitches (row: x, column: y, grid: both). A free layout has no bands."""
    kind = lay["kind"]
    if kind in ("free", "rows"):
        return False
    cx, cy = _centre(b)
    ex, ey = lay["centres"][i]
    px, py = lay["pitch_x"], lay["pitch_y"]
    if kind in ("row", "grid") and (abs(cx - ex) > px / 2.0 or b[2] > 1.2 * px):
        return False
    if kind in ("column", "grid") and (abs(cy - ey) > py / 2.0 or b[3] > 1.2 * py):
        return False
    return True


def _leaves(group: ET._Element) -> list[ET._Element]:
    return list(group.iter(*(f"{{{P_NS}}}{t}" for t in _LEAF_TAGS)))


def _xfrm_vals(xf: ET._Element | None, parts: Sequence[str]) -> list[float] | None:
    """The x/y (or cx/cy) values of ``parts`` (e.g. "off", "ext") of an xfrm, in EMU; None when one is missing."""
    vals: list[float] = []
    for part in parts:
        node = xf.find(f"{{{A_NS}}}{part}") if xf is not None else None
        if node is None:
            return None
        a, b = ("cx", "cy") if part in ("ext", "chExt") else ("x", "y")
        try:
            vals += [float(node.get(a, "0")), float(node.get(b, "0"))]
        except ValueError:
            return None
    return vals


def _world_box(el: ET._Element) -> Box | None:
    """A shape's box in slide points through its enclosing groups' child transforms (None without an own xfrm)."""
    own = _xfrm_vals(_xfrm(el), ("off", "ext"))
    if own is None:
        return None
    x, y, w, h = own
    par = el.getparent()
    while par is not None and ET.QName(par).localname == "grpSp":
        grp = _xfrm_vals(par.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm"), ("off", "ext", "chOff", "chExt"))
        if grp is not None:  # a group without a full xfrm leaves its children where they are
            ox, oy, ex, ey, cox, coy, cex, cey = grp
            sx, sy = (ex / cex if cex > 0 else 1.0), (ey / cey if cey > 0 else 1.0)
            x, y, w, h = ox + (x - cox) * sx, oy + (y - coy) * sy, w * sx, h * sy
        par = par.getparent()
    return x / _EMU_PER_PT, y / _EMU_PER_PT, w / _EMU_PER_PT, h / _EMU_PER_PT


def close_entry_groups(
    lay: dict[str, Any],
    entries: Sequence[tuple[Any, Box, bool]],
    shapes: Sequence[tuple[Any, Box]],
    owners: Sequence[tuple[Any, Box, int]],
) -> tuple[list[tuple[Any, Box, int]], dict[ET._Element, int]]:
    """Close each entry's ownership over its OOXML group subtree (lxml keys only; other keys pass through).

    A template is not always identical per entry: one entry's ring group may hold an extra inner disc that has no
    same-size twin elsewhere, so ``entry_decoration_owners`` leaves it unowned and a re-centred list leaves it
    behind. Every ``grpSp`` above a shape (up to the shape tree) whose owned leaves - entry titles included - all
    belong to one entry ``i``, and whose whole box stays in ``i``'s band, hands its unowned candidate shapes to ``i``.
    Groups shared by several entries, groups with no owned leaf (the "目录" heading) and groups reaching outside the
    entry's band (a page-wide bar) claim nothing.

    Returns ``(owners + claimed shapes, torn)``: ``torn`` maps each one-entry group that still holds a leaf the entry
    does not own (out-of-band, or not a candidate shape) to that entry - moving or removing the entry splits it.
    """
    out = list(owners)
    cand: dict[ET._Element, Box] = {k: b for k, b in shapes if isinstance(k, ET._Element)}
    if not cand:
        return out, {}
    box_of = dict(cand)
    owner_of: dict[ET._Element, int] = {k: i for k, _b, i in owners if isinstance(k, ET._Element)}
    for i, (k, b, _d) in enumerate(entries):
        if isinstance(k, ET._Element):
            owner_of.setdefault(k, i)
            box_of.setdefault(k, b)
    # Every group above a known shape, up to the shape tree, with all its leaves (the dict keeps their proxies alive).
    leaves_of: dict[ET._Element, list[ET._Element]] = {}
    for k in list(box_of):
        for anc in k.iterancestors():
            if ET.QName(anc).localname != "grpSp":
                break
            if anc not in leaves_of:
                leaves_of[anc] = _leaves(anc)
    for g, leaves in leaves_of.items():
        own = {owner_of[x] for x in leaves if x in owner_of}
        if len(own) != 1:
            continue
        i = own.pop()
        bxs = [b for b in (box_of.get(x) or _world_box(x) for x in leaves) if b is not None]
        if not bxs:
            continue
        x0, y0 = min(b[0] for b in bxs), min(b[1] for b in bxs)
        gb = (x0, y0, max(b[0] + b[2] for b in bxs) - x0, max(b[1] + b[3] for b in bxs) - y0)
        if not _in_band(lay, gb, i):
            continue
        for x in leaves:
            # A leaf without its own offset cannot move on its own: claiming it could stop shift_shapes for the page.
            if x not in owner_of and x in cand and _xfrm_off(x) is not None:
                owner_of[x] = i
                out.append((x, cand[x], i))
    torn: dict[ET._Element, int] = {}
    for g, leaves in leaves_of.items():
        own = {owner_of[x] for x in leaves if x in owner_of}
        if len(own) == 1 and any(x not in owner_of for x in leaves):
            torn[g] = own.pop()
    return out, torn


def _split_groups(torn: dict[ET._Element, int], plan: dict[str, Any]) -> int:
    """How many one-entry groups the plan tears apart: the outermost torn groups holding a shape it removes, moves or
    copies."""
    if not torn:
        return 0
    acted = [k for k in plan["remove"] if isinstance(k, ET._Element)]
    acted += [k for k, _dx, _dy in plan["shifts"] if isinstance(k, ET._Element)]
    acted += [k for c in plan["clones"] for k in c["keys"] if isinstance(k, ET._Element)]
    if not acted:
        return 0
    acted_set = set(acted)
    return sum(
        1 for g in torn
        if not any(anc in torn for anc in g.iterancestors()) and any(x in acted_set for x in _leaves(g))
    )


def plan_toc_fit(
    entries: Sequence[tuple[Any, Box, bool]],
    shapes: Sequence[tuple[Any, Box]],
    *,
    n_extra: int = 0,
    slide_size: tuple[float, float] = (960.0, 540.0),
    frames: Sequence[Box] = (),
) -> dict[str, Any]:
    """Plan dropping the entries flagged True, or cloning ``n_extra`` more entries after the last one.

    Returns ``{"kind", "remove": [shape keys], "shifts": [(key, dx, dy)], "clones": [{"rank", "keys", "dx", "dy"}],
    "unit": [keys of the cloned entry's own shapes], "note", "stats": {"toc_group_split": int}}``. ``keys`` of a
    clone are the title key followed by its own shapes; ranks continue after the kept entries. With lxml keys an
    entry's ownership is closed over its OOXML groups (``close_entry_groups``), so remove, shifts and the clone unit
    treat its nested groups as one piece; ``toc_group_split`` counts the one-entry groups the plan still splits.
    """
    out: dict[str, Any] = {
        "kind": "free", "remove": [], "shifts": [], "clones": [], "unit": [], "note": "",
        "stats": {"toc_group_split": 0},
    }
    if len(entries) < 2:
        out["note"] = "too_few_entries"
        return out
    lay = toc_layout([b for _k, b, _d in entries])
    out["kind"] = lay["kind"]
    per_entry, torn = close_entry_groups(lay, entries, shapes, entry_decoration_owners(lay, shapes))
    _fit_entries(out, lay, entries, shapes, per_entry, n_extra, slide_size, frames)
    out["stats"]["toc_group_split"] = _split_groups(torn, out)
    return out


def _fit_entries(
    out: dict[str, Any],
    lay: dict[str, Any],
    entries: Sequence[tuple[Any, Box, bool]],
    shapes: Sequence[tuple[Any, Box]],
    per_entry: Sequence[tuple[Any, Box, int]],
    n_extra: int,
    slide_size: tuple[float, float],
    frames: Sequence[Box],
) -> None:
    """Fill ``out`` (see ``plan_toc_fit``) from the entries' layout and their (group-closed) own shapes."""
    boxes = [b for _k, b, _d in entries]
    dropped = [d for _k, _b, d in entries]
    kept_idx = [i for i, d in enumerate(dropped) if not d]
    if not kept_idx:
        return
    if any(dropped):
        out["remove"] = [k for k, _b, i in per_entry if dropped[i]]
        if lay["kind"] == "column" and len(kept_idx) >= 2:
            # Spread the kept entries over the list's old span (pitch grows, at most 1.6x) instead of bunching
            # them at its centre: 3 chapters in a 4-entry TOC keep the page filled (toc_sparse).
            ax = 1
            cents = lay["centres"]
            p0 = float(lay.get("pitch_y" if ax else "pitch_x") or 0.0)
            lo, hi = min(c[ax] for c in cents), max(c[ax] for c in cents)
            order = sorted(kept_idx, key=lambda i: cents[i][ax])
            k = len(order)
            p_new = (hi - lo) / (k - 1)
            if p0 > 0.0:
                p_new = min(p_new, 1.6 * p0)
            start = (lo + hi) / 2.0 - (k - 1) * p_new / 2.0
            for r, i in enumerate(order):
                d = start + r * p_new - cents[i][ax]
                d = 0.0 if abs(d) < 0.5 else d  # listed even unmoved: the entry keeps its own decoration
                dx, dy = (0.0, d) if ax else (d, 0.0)
                out["shifts"].append((entries[i][0], dx, dy))
                out["shifts"] += [(kk, dx, dy) for kk, _b, j in per_entry if j == i]
            return
        if lay["kind"] != "free":
            cents = lay["centres"]
            dx = dy = 0.0
            if lay["kind"] in ("row", "grid"):
                dx = (min(c[0] for c in cents) + max(c[0] for c in cents)) / 2.0 - (
                    min(cents[i][0] for i in kept_idx) + max(cents[i][0] for i in kept_idx)) / 2.0
            if lay["kind"] in ("column", "grid"):
                dy = (min(c[1] for c in cents) + max(c[1] for c in cents)) / 2.0 - (
                    min(cents[i][1] for i in kept_idx) + max(cents[i][1] for i in kept_idx)) / 2.0
            if lay["kind"] == "rows":
                dy = (min(c[1] for c in cents) + max(c[1] for c in cents)) / 2.0 - (
                    min(cents[i][1] for i in kept_idx) + max(cents[i][1] for i in kept_idx)) / 2.0
            row_dx: dict[int, float] = {}
            if lay["kind"] in ("grid", "rows"):
                # each row centres its own kept entries: a 3+2 grid that drops one shows 3 + 1 centred, not 3 + 1
                # stuck at the left (r7_thesis S069 TOC)
                hs = sorted(boxes[i][3] for i in range(len(boxes)))
                tol = 0.5 * hs[len(hs) // 2] if hs else 10.0
                mid_x = (min(c[0] for c in cents) + max(c[0] for c in cents)) / 2.0
                for i in kept_idx:
                    row_all = [j for j in range(len(cents)) if abs(cents[j][1] - cents[i][1]) <= tol]
                    row_kept = [j for j in row_all if not dropped[j]]
                    if len(row_kept) < len(row_all):
                        row_dx[i] = mid_x - (min(cents[j][0] for j in row_kept) + max(cents[j][0] for j in row_kept)) / 2.0
                    else:
                        row_dx[i] = 0.0
            if row_dx and any(abs(v) >= 2.0 for v in row_dx.values()):
                for i in kept_idx:
                    dx_i = row_dx.get(i, 0.0)
                    out["shifts"].append((entries[i][0], dx_i, dy))
                    out["shifts"] += [(k, dx_i, dy) for k, _b, j in per_entry if j == i]
            elif abs(dx) >= 2.0 or abs(dy) >= 2.0:
                out["shifts"] = [(entries[i][0], dx, dy) for i in kept_idx]
                out["shifts"] += [(k, dx, dy) for k, _b, i in per_entry if not dropped[i]]
        return
    if n_extra <= 0:
        return
    if lay["kind"] in ("free", "rows"):
        out["note"] = "irregular_layout"
        return
    # Clone the last entry (reading order) with its own decoration.
    last = max(kept_idx, key=lambda i: (lay["centres"][i][1], lay["centres"][i][0]) if lay["kind"] != "row" else (lay["centres"][i][0], 0))
    unit = [(k, b) for k, b, i in per_entry if i == last]
    out["unit"] = [k for k, _b in unit]
    u_boxes = [boxes[last]] + [b for _k, b in unit]
    u_x0 = min(b[0] for b in u_boxes)
    u_x1 = max(b[0] + b[2] for b in u_boxes)
    u_y0 = min(b[1] for b in u_boxes)
    u_y1 = max(b[1] + b[3] for b in u_boxes)
    sw, sh = float(slide_size[0]), float(slide_size[1])
    # A panel / frame holding the whole list bounds where copies may go.
    lim_l, lim_r, lim_b = sw * 0.04, sw * 0.96, sh * 0.95
    ex0, ex1 = min(b[0] for b in boxes), max(b[0] + b[2] for b in boxes)
    ey0, ey1 = min(b[1] for b in boxes), max(b[1] + b[3] for b in boxes)
    for fb in frames:
        if fb[0] <= ex0 + 2.0 and fb[1] <= ey0 + 2.0 and fb[0] + fb[2] >= ex1 - 2.0 and fb[1] + fb[3] >= ey1 - 2.0:
            lim_l = max(lim_l, fb[0] + 6.0)
            lim_r = min(lim_r, fb[0] + fb[2] - 6.0)
            lim_b = min(lim_b, fb[1] + fb[3] - 6.0)
    # A bar or line spanning the whole list just below it (on the slide or its layout) is its floor.
    own = {id(k) for k, _b, _i in per_entry}
    for fb in [b for k, b in shapes if id(k) not in own] + list(frames):
        if fb[1] < ey1 - 2.0 or fb[3] > 0.1 * sh:
            continue
        if min(fb[0] + fb[2], ex1) - max(fb[0], ex0) >= 0.8 * (ex1 - ex0):
            lim_b = min(lim_b, fb[1] - 4.0)
    n = len(entries)
    total = n + n_extra
    cents = lay["centres"]
    shifts: list[tuple[int, float, float]] = []  # (entry index, dx, dy) for existing entries
    clone_pos: list[tuple[float, float]] = []  # offsets from the last entry
    if lay["kind"] == "column":
        p = lay["pitch_y"]
        order = sorted(range(n), key=lambda i: cents[i][1])
        first_cy = cents[order[0]][1]
        below = u_y1 - cents[last][1]
        limit = lim_b
        if first_cy + (total - 1) * p + below > limit:
            p_new = (limit - below - first_cy) / max(1, total - 1)
            if p_new < (u_y1 - u_y0) * 1.02:
                out["note"] = "no_room"
                return
            shifts = [(i, 0.0, r * (p_new - p)) for r, i in enumerate(order)]
            p_eff = p_new
        else:
            p_eff = p
        last_cy_new = first_cy + (n - 1) * p_eff
        clone_pos = [(0.0, last_cy_new + (m + 1) * p_eff - cents[last][1]) for m in range(n_extra)]
    elif lay["kind"] == "row":
        p = lay["pitch_x"]
        order = sorted(range(n), key=lambda i: cents[i][0])
        width_unit = u_x1 - u_x0
        span = (total - 1) * p + width_unit
        if span > lim_r - lim_l:
            p = (lim_r - lim_l - width_unit) / max(1, total - 1)
            if p < width_unit * 1.02:
                out["note"] = "no_room"
                return
        row_mid = (min(c[0] for c in cents) + max(c[0] for c in cents)) / 2.0
        start = row_mid - (total - 1) * p / 2.0
        start = min(start, lim_r - (u_x1 - cents[last][0]) - (total - 1) * p)
        start = max(lim_l + (cents[last][0] - u_x0), start)
        shifts = [(i, start + r * p - cents[i][0], 0.0) for r, i in enumerate(order)]
        clone_pos = [(start + (n + m) * p - cents[last][0], 0.0) for m in range(n_extra)]
    else:  # grid: continue row by row
        n_cols = lay["n_cols"]
        py = lay["pitch_y"]
        col_x, row_y0 = lay["col_pos"], lay["row_pos"][0]
        last_rows = -(-total // n_cols)
        if row_y0 + (last_rows - 1) * py + (u_y1 - cents[last][1]) > lim_b:
            out["note"] = "no_room"
            return
        for m in range(n_extra):
            r, c = divmod(n + m, n_cols)
            clone_pos.append((col_x[c] - lay["anchors"][last][0], row_y0 + r * py - cents[last][1]))
    for i, dx, dy in shifts:
        if abs(dx) >= 0.5 or abs(dy) >= 0.5:
            out["shifts"].append((entries[i][0], dx, dy))
            out["shifts"] += [(k, dx, dy) for k, _b, j in per_entry if j == i]
    # Clone offsets are measured from the last entry's ORIGINAL place: clone first, then shift the originals.
    out["clones"] = [
        {"rank": len(kept_idx) + m + 1, "keys": [entries[last][0]] + out["unit"], "dx": dx, "dy": dy}
        for m, (dx, dy) in enumerate(clone_pos)
    ]


def plan_entry_drop(
    entries: Sequence[tuple[Any, Box, bool]],
    shapes: Sequence[tuple[Any, Box]],
) -> tuple[list[Any], list[tuple[Any, float]]]:
    """Back-compat wrapper: (shapes to remove, (shape, dx) shifts) for a one-row TOC drop."""
    plan = plan_toc_fit(entries, shapes)
    return plan["remove"], [(k, dx) for k, dx, _dy in plan["shifts"]]


def _xfrm(el: ET._Element) -> ET._Element | None:
    tag = ET.QName(el).localname
    if tag == "grpSp":
        return el.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
    if tag == "graphicFrame":
        return el.find(f"{{{P_NS}}}xfrm")
    return el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")


def _xfrm_off(el: ET._Element) -> ET._Element | None:
    xf = _xfrm(el)
    return xf.find(f"{{{A_NS}}}off") if xf is not None else None


def _world_scale(el: ET._Element) -> tuple[float, float]:
    """Slide EMUs per local EMU (x, y) for a shape nested in groups."""
    sx = sy = 1.0
    par = el.getparent()
    while par is not None and ET.QName(par).localname == "grpSp":
        xf = par.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
        ext = xf.find(f"{{{A_NS}}}ext") if xf is not None else None
        ch_ext = xf.find(f"{{{A_NS}}}chExt") if xf is not None else None
        for attr, idx in (("cx", 0), ("cy", 1)):
            try:
                v, ch = float(ext.get(attr)), float(ch_ext.get(attr))  # type: ignore[union-attr]
                if ch > 0:
                    if idx == 0:
                        sx *= v / ch
                    else:
                        sy *= v / ch
            except (AttributeError, TypeError, ValueError):
                pass
        par = par.getparent()
    return (sx or 1.0), (sy or 1.0)


def _world_scale_x(el: ET._Element) -> float:
    return _world_scale(el)[0]


def _lift(els: dict[ET._Element, Any], sp_tree: ET._Element) -> dict[ET._Element, Any]:
    """Replace leaves by their highest ancestor group whose every leaf carries the same value."""
    targets: dict[ET._Element, Any] = {}
    for el, val in els.items():
        node = el
        par = node.getparent()
        while par is not None and par is not sp_tree and ET.QName(par).localname == "grpSp":
            leaves = [x for x in par.iter() if ET.QName(x).localname in _LEAF_TAGS]
            if leaves and all(x in els and els[x] == val for x in leaves):
                node = par
                par = node.getparent()
            else:
                break
        targets[node] = val
    return {node: v for node, v in targets.items() if not any(anc in targets for anc in node.iterancestors())}


def _move(node: ET._Element, dx: float, dy: float) -> bool:
    off = _xfrm_off(node)
    if off is None:
        return False
    sx, sy = _world_scale(node)
    try:
        off.set("x", str(int(round(float(off.get("x", "0")) + dx * _EMU_PER_PT / sx))))
        off.set("y", str(int(round(float(off.get("y", "0")) + dy * _EMU_PER_PT / sy))))
    except ValueError:
        return False
    return True


def shift_shapes(shifts: Sequence[tuple[ET._Element, float, float]], sp_tree: ET._Element) -> int:
    """Move shapes by (dx, dy) points. A group whose shapes all move alike moves as one piece."""
    nodes = _lift({el: (round(dx, 3), round(dy, 3)) for el, dx, dy in shifts}, sp_tree)
    if any(_xfrm_off(node) is None for node in nodes):
        return 0  # a placeholder inheriting its position cannot move: shift nothing rather than split an entry
    return sum(1 for node, (dx, dy) in nodes.items() if _move(node, dx, dy))


def shift_shapes_x(shifts: Sequence[tuple[ET._Element, float]], sp_tree: ET._Element) -> int:
    return shift_shapes([(el, dx, 0.0) for el, dx in shifts], sp_tree)


def _next_ids(root: ET._Element) -> int:
    ids = [int(x.get("id")) for x in root.iter(f"{{{P_NS}}}cNvPr") if (x.get("id") or "").isdigit()]
    return (max(ids) if ids else 1) + 1


def set_plain_text(el: ET._Element, text: str) -> None:
    """Replace a shape's text with ``text`` in its first run's style (other runs and paragraphs removed)."""
    body = el.find(f"{{{P_NS}}}txBody")
    if body is None:
        return
    paras = body.findall(f"{{{A_NS}}}p")
    if not paras:
        return
    p0 = paras[0]
    for extra in paras[1:]:
        body.remove(extra)
    run = p0.find(f"{{{A_NS}}}r")
    if run is None:
        end = p0.find(f"{{{A_NS}}}endParaRPr")
        run = ET.Element(f"{{{A_NS}}}r")
        rpr = copy.deepcopy(end) if end is not None else ET.Element(f"{{{A_NS}}}rPr")
        rpr.tag = f"{{{A_NS}}}rPr"
        run.append(rpr)
        if end is not None:
            end.addprevious(run)
        else:
            p0.append(run)
    for x in list(p0):
        if x is not run and ET.QName(x).localname in ("r", "br", "fld"):
            p0.remove(x)
    t = run.find(f"{{{A_NS}}}t")
    if t is None:
        t = ET.SubElement(run, f"{{{A_NS}}}t")
    t.text = text


def clone_entry_shapes(
    keys: Sequence[ET._Element],
    dx: float,
    dy: float,
    sp_tree: ET._Element,
    slide_root: ET._Element,
) -> dict[ET._Element, ET._Element]:
    """Deep-copy the entry's shapes (whole per-entry groups when possible), insert each copy right after its source,
    give every copied shape a fresh id and move it by (dx, dy). Returns {source leaf: copied leaf}."""
    nodes = _lift({el: "unit" for el in keys}, sp_tree)
    if any(_xfrm_off(node) is None for node in nodes):
        return {}
    next_id = _next_ids(slide_root)
    leaf_map: dict[ET._Element, ET._Element] = {}
    for node in nodes:
        dup = copy.deepcopy(node)
        src_leaves = [x for x in node.iter() if ET.QName(x).localname in _LEAF_TAGS] or [node]
        dup_leaves = [x for x in dup.iter() if ET.QName(x).localname in _LEAF_TAGS] or [dup]
        for nv in dup.iter(f"{{{P_NS}}}cNvPr"):
            nv.set("id", str(next_id))
            nv.set("name", f"{nv.get('name') or 'Shape'} copy {next_id}")
            next_id += 1
        node.addnext(dup)
        _move(dup, dx, dy)
        for s_l, d_l in zip(src_leaves, dup_leaves):
            leaf_map[s_l] = d_l
    return leaf_map

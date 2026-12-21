"""Slot semantics for the filler: what each slot is, how long it may be, which slots form one card, where it sits.

Testers had to render a deck to learn that `s05_t09` is the second card's heading and `s05_t16` its body. The spec
builder now writes, per slide:

- ``_slot_info``: one line per fillable slot, ``"<role> | <=N字[ xL] | 卡k r1c2 | 配 s05_t16"``.
  Roles: title (page / cover / closing headline), subtitle (kicker, sub-headline), heading (card heading),
  body (card text), number (KPI / big figure / ordinal badge), label (single character, small tag),
  chart_label (text drawn on or right beside a chart: numbers or a 2-6 character tag, not a sentence),
  caption (one line under / over a picture), nav, footer, meta (cover team / date), toc_item, fixed (目录 / CONTENTS).
- ``_cards``: the page's repeated cards in reading order (row by row, left to right): ``{"card": k, "pos": "r1c2",
  "head": sid, "body": sid, "number": sid}``; outline item k goes into card k.
- ``_title_plan``: the header title slot and its cap, and (when the cap is short) a wider slot on the same page for
  the full one-sentence headline (``headline_slot``), so the conclusion is never cut to fit a 3-character tab.

`carry_over_slide` uses the same structure to move already-filled text from a page to its swap-slide replacement.
"""
from __future__ import annotations

import re
from typing import Iterable, Any, Mapping, Optional, Sequence

Box = tuple[float, float, float, float]

ROLE_OF_EFF: dict[str, str] = {
    "cover_title": "title",
    "closing_title": "title",
    "slide_title": "title",
    "cover_subtitle": "subtitle",
    "closing_subtitle": "subtitle",
    "slide_kicker": "subtitle",
    "card_title": "heading",
    "card_body": "body",
    "kpi_value": "number",
    "section_num": "number",
    "single_char": "label",
    "nav_tab": "nav",
    "footer": "footer",
    "cover_meta": "meta",
    "toc_item": "toc_item",
    "toc_fixed": "fixed",
}

_CAP_RE = re.compile(r"(?:(\d+)行|单字|第\d+[行段])<=(\d+)字")


def parse_cap(val: Any) -> tuple[Optional[int], Optional[int]]:
    """(max chars, lines) from a spec-template slot value ("[正文内容 12pt | 4行<=29字] ..." or a list of line tags)."""
    if isinstance(val, list):
        caps = [parse_cap(x) for x in val]
        caps_ok = [c for c in caps if c[0] is not None]
        if not caps_ok:
            return (None, None)
        return (sum(int(c[0] or 0) for c in caps_ok), len(caps_ok))
    if not isinstance(val, str) or not val.startswith("["):
        return (None, None)
    m = None
    for m in _CAP_RE.finditer(val.split("]", 1)[0]):
        pass
    if m is None:
        return (None, None)
    lines = int(m.group(1)) if m.group(1) else 1
    return (int(m.group(2)), lines)


def _cx(b: Box) -> float:
    return b[0] + b[2] * 0.5


def _cy(b: Box) -> float:
    return b[1] + b[3] * 0.5


def _x_overlap(a: Box, b: Box) -> float:
    return max(0.0, min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0]))


def _y_overlap(a: Box, b: Box) -> float:
    return max(0.0, min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1]))


def _inside(b: Box, outer: Box, pad_x: float, pad_y: float) -> bool:
    return outer[0] - pad_x <= _cx(b) <= outer[0] + outer[2] + pad_x and outer[1] - pad_y <= _cy(b) <= outer[1] + outer[3] + pad_y


def _pair_cost(head: Box, body: Box) -> Optional[float]:
    """Distance-like cost of `body` being the text of the card headed by `head`; None when they cannot pair."""
    min_w = max(1.0, min(head[2], body[2]))
    dy = body[1] - (head[1] + head[3])
    if -8.0 <= dy <= max(40.0, 1.6 * head[3]) and _x_overlap(head, body) >= 0.4 * min_w:
        return abs(dy) + 0.15 * abs(head[0] - body[0])
    # Side by side: a narrow heading to the left of its text on the same line band.
    dx = body[0] - (head[0] + head[2])
    if -6.0 <= dx <= 44.0 and _y_overlap(head, body) >= 0.5 * min(head[3], body[3]):
        return 6.0 + dx + 0.3 * abs(head[1] - body[1])
    return None


def _rows(items: list[tuple[str, Box]]) -> list[list[tuple[str, Box]]]:
    """Cluster boxes into visual rows (by vertical centre), each row left to right."""
    if not items:
        return []
    hs = sorted(b[3] for _k, b in items)
    tol = max(22.0, 0.55 * hs[len(hs) // 2])
    rows: list[list[tuple[str, Box]]] = []
    for k, b in sorted(items, key=lambda kv: _cy(kv[1])):
        if rows and abs(_cy(b) - sum(_cy(x[1]) for x in rows[-1]) / len(rows[-1])) <= tol:
            rows[-1].append((k, b))
        else:
            rows.append([(k, b)])
    return [sorted(r, key=lambda kv: kv[1][0]) for r in rows]


def build_slot_info(
    slots: Mapping[str, Mapping[str, Any]],
    *,
    chart_boxes: Mapping[str, Box] | None = None,
    pic_boxes: Mapping[str, Box] | None = None,
    slide_size: tuple[float, float] = (960.0, 540.0),
    series_names: Iterable[str] | None = None,
    header_box: Optional[Box] = None,
) -> tuple[dict[str, str], list[dict[str, Any]], Optional[dict[str, Any]], list[list[dict[str, Any]]]]:
    """`slots[sid]` = {"eff_role", "box", "cap", "lines", "max_pt"} for every fillable slot of one slide.

    Returns (``_slot_info`` lines, ``_cards``, ``_title_plan``, ``_cards_more``) as described in the module doc.
    """
    chart_boxes = dict(chart_boxes or {})
    pic_boxes = dict(pic_boxes or {})
    sw, sh = float(slide_size[0]), float(slide_size[1])
    role: dict[str, str] = {}
    box: dict[str, Box] = {}
    cap: dict[str, Optional[int]] = {}
    extra: dict[str, str] = {}
    for sid, meta in slots.items():
        b = tuple(float(v) for v in (meta.get("box") or (0.0, 0.0, 0.0, 0.0)))[:4]
        if len(b) != 4:
            continue
        box[sid] = b  # type: ignore[assignment]
        cap[sid] = meta.get("cap")
        role[sid] = ROLE_OF_EFF.get(str(meta.get("eff_role") or ""), "body")

    # Three or more "titles" side by side on one line are a navigation bar (研发历程 | 团队简介 | 商业模式 ...), not the
    # page title: the page title is one slot.
    titles0 = [s for s in box if role[s] == "title"]
    for s in titles0:
        same_row = [
            o for o in titles0
            if abs(_cy(box[o]) - _cy(box[s])) <= 12.0 and abs(box[o][3] - box[s][3]) <= max(8.0, 0.35 * box[s][3])
        ]
        if len(same_row) >= 3:
            for o in same_row:
                role[o] = "nav"

    # Text on or right beside a chart is a chart label (numbers / short tags), text under a photo is its caption.
    for sid, b in box.items():
        if role[sid] not in ("heading", "body", "number", "label"):
            continue
        short = (cap[sid] or 99) <= 14
        for ci, cb in chart_boxes.items():
            heads_chart = _cy(b) < cb[1] and b[2] >= 0.45 * cb[2]  # a wide line just above the plot is its heading
            if short and not heads_chart and _inside(b, cb, 18.0, 30.0) and b[2] * b[3] < 0.3 * max(1.0, cb[2] * cb[3]):
                role[sid] = "chart_label"
                extra[sid] = f"图表{ci}"
                break
        if role[sid] == "chart_label" or not short or role[sid] == "number":
            continue
        for pi, pb in pic_boxes.items():
            gap_below = b[1] - (pb[1] + pb[3])
            gap_above = pb[1] - (b[1] + b[3])
            if _x_overlap(b, pb) >= 0.5 * max(1.0, b[2]) and (-6.0 <= gap_below <= 24.0 or -6.0 <= gap_above <= 18.0):
                role[sid] = "caption"
                extra[sid] = f"图{pi}"
                break

    # A row of short labels that spell the template charts' series names is the charts' hand-drawn legend (45-智星鸿运
    # P24: 竞赛 / 线上教育 / K12教育 … under three cylinder charts). Told only "chart_label", the filler wrote
    # Q1 / 理性定价 / 高频复购 there (r8_coffee S05).
    names = {re.sub(r"\s+", "", str(n)) for n in (series_names or ()) if str(n).strip()}
    if names:
        hits = [
            sid for sid in box
            if re.sub(r"\s+", "", str(slots[sid].get("text") or "")) in names and (cap[sid] or 99) <= 8
        ]
        if len(hits) >= 2:
            row_cy = sorted(_cy(box[h]) for h in hits)[len(hits) // 2]
            row_h = max(box[h][3] for h in hits)
            legend = [
                sid for sid in box
                if (cap[sid] or 99) <= 8 and abs(_cy(box[sid]) - row_cy) <= max(6.0, 0.5 * row_h)
                and box[sid][3] <= 1.6 * row_h and role[sid] not in ("title", "nav")
            ]
            if all(h in legend for h in hits):
                for sid in legend:
                    role[sid] = "legend"
                    extra[sid] = "图表图例（旁边色块对应模板系列）：写你图表里的系列名，系列比图例少就把多余的放进 hide_slots；单系列图整行隐藏"

    # Head <-> body pairs (greedy by cost, one to one), then numbers attach to the nearest card.
    heads = [s for s in box if role[s] == "heading"]
    bodies = [s for s in box if role[s] == "body"]
    numbers = [s for s in box if role[s] == "number"]
    cands: list[tuple[float, str, str]] = []
    for h in heads:
        for b_sid in bodies:
            c = _pair_cost(box[h], box[b_sid])
            if c is not None:
                cands.append((c, h, b_sid))
    pair: dict[str, str] = {}
    for _c, h, b_sid in sorted(cands):
        if h in pair or b_sid in pair:
            continue
        pair[h] = b_sid
        pair[b_sid] = h
    cards_raw: list[dict[str, Any]] = []
    for h in heads:
        cards_raw.append({"head": h, "body": pair.get(h)})
    for b_sid in bodies:
        if b_sid not in pair:
            cards_raw.append({"head": None, "body": b_sid})

    def _card_box(cd: dict[str, Any]) -> Box:
        bs = [box[s] for s in (cd.get("head"), cd.get("body")) if s]
        x0, y0 = min(b[0] for b in bs), min(b[1] for b in bs)
        x1, y1 = max(b[0] + b[2] for b in bs), max(b[1] + b[3] for b in bs)
        return (x0, y0, x1 - x0, y1 - y0)

    for n_sid in numbers:
        nb = box[n_sid]
        best: Optional[tuple[float, dict[str, Any]]] = None
        for cd in cards_raw:
            if cd.get("number"):
                continue
            cb = _card_box(cd)
            d = ((_cx(nb) - _cx(cb)) ** 2 + (_cy(nb) - _cy(cb)) ** 2) ** 0.5
            near = (
                _inside(nb, cb, 70.0, 70.0)
                or (_x_overlap(nb, cb) > 0 and -90.0 <= cb[1] - (nb[1] + nb[3]) <= 90.0)
                or (_y_overlap(nb, cb) > 0 and -90.0 <= cb[0] - (nb[0] + nb[2]) <= 90.0)
            )
            if near and (best is None or d < best[0]):
                best = (d, cd)
        if best is not None:
            best[1]["number"] = n_sid
    # A lone numbers row (KPI strip without headings) still forms cards: each number its own card.
    for n_sid in numbers:
        if not any(cd.get("number") == n_sid for cd in cards_raw):
            cards_raw.append({"head": None, "body": None, "number": n_sid})

    def _cbox_any(cd: dict[str, Any]) -> Box:
        bs = [box[s] for s in (cd.get("head"), cd.get("body"), cd.get("number")) if s]
        x0, y0 = min(b[0] for b in bs), min(b[1] for b in bs)
        x1, y1 = max(b[0] + b[2] for b in bs), max(b[1] + b[3] for b in bs)
        return (x0, y0, x1 - x0, y1 - y0)

    # Only repeated structures are cards: the largest set of look-alike blocks (same parts, similar slot sizes and
    # type size). A lone heading+body block, a chart tag or a decorative keyword stays plain page text.
    def _alike(a: dict[str, Any], b: dict[str, Any]) -> bool:
        if {p for p in ("head", "body", "number") if a.get(p)} != {p for p in ("head", "body", "number") if b.get(p)}:
            return False
        for part in ("head", "body", "number"):
            sa, sb = a.get(part), b.get(part)
            if not sa:
                continue
            ba, bb = box[sa], box[sb]
            if abs(ba[2] - bb[2]) > max(14.0, 0.22 * max(ba[2], bb[2])):
                return False
            if abs(ba[3] - bb[3]) > max(8.0, 0.3 * max(ba[3], bb[3])):
                return False
            pa, pb = float(slots[sa].get("max_pt") or 0.0), float(slots[sb].get("max_pt") or 0.0)
            if abs(pa - pb) > 1.6:
                return False
        return True

    comp: list[int] = list(range(len(cards_raw)))

    def _root(i: int) -> int:
        while comp[i] != i:
            comp[i] = comp[comp[i]]
            i = comp[i]
        return i

    for i in range(len(cards_raw)):
        for j in range(i + 1, len(cards_raw)):
            if _alike(cards_raw[i], cards_raw[j]):
                comp[_root(i)] = _root(j)
    groups: dict[int, list[int]] = {}
    for i in range(len(cards_raw)):
        groups.setdefault(_root(i), []).append(i)
    def _rank(g: list[int]) -> tuple[int, int, int, float]:
        parts0 = {p for p in ("head", "body", "number") if cards_raw[g[0]].get(p)}
        return (
            1 if "body" in parts0 else 0,
            len(parts0),
            len(g),
            sum(_cbox_any(cards_raw[i])[2] * _cbox_any(cards_raw[i])[3] for i in g),
        )

    card_sets = sorted((g for g in groups.values() if len(g) >= 2), key=_rank, reverse=True)

    def _number_set(members: list[int]) -> list[dict[str, Any]]:
        out_set: list[dict[str, Any]] = []
        keyed = [(str(i), _cbox_any(cards_raw[i])) for i in sorted(members)]
        k = 0
        for r_i, row in enumerate(_rows(keyed), start=1):
            for c_i, (key, _b) in enumerate(row, start=1):
                k += 1
                cd = cards_raw[int(key)]
                entry: dict[str, Any] = {"card": k, "pos": f"r{r_i}c{c_i}"}
                for part in ("head", "body", "number"):
                    if cd.get(part):
                        entry[part] = cd[part]
                out_set.append(entry)
        return out_set

    # The main set (cards with text first, then the larger set) takes outline items in order; other repeated sets
    # (a label column beside the cards, a milestone row) are listed as more sets.
    cards: list[dict[str, Any]] = _number_set(card_sets[0]) if card_sets else []
    more_sets: list[list[dict[str, Any]]] = [_number_set(g) for g in card_sets[1:3]]
    card_of: dict[str, tuple[str, str]] = {
        s: (f"卡{cd['card']}", cd["pos"]) for cd in cards for s in (cd.get("head"), cd.get("body"), cd.get("number")) if s
    }
    for set_i, cset in enumerate(more_sets, start=2):
        for cd in cset:
            for s in (cd.get("head"), cd.get("body"), cd.get("number")):
                if s and s not in card_of:
                    card_of[s] = (f"组{set_i}-卡{cd['card']}", cd["pos"])

    # Header title and, when it is short, a wider slot for the one-sentence headline.
    title_plan: Optional[dict[str, Any]] = None
    titles = [s for s in box if role[s] == "title"]
    if not titles and any(role[s] == "nav" for s in box) and (cards or any(role[s] in ("heading", "body") for s in box)):
        title_plan = {
            "title_slot": None,
            "rule": "本页没有页面标题位（顶部是导航栏）：在 rewrite_spec 本页写 \"headline\": \"完整结论\"，引擎放进导航栏下方的空白条",
        }
    if titles:
        t_sid = max(titles, key=lambda s: (float(slots[s].get("max_pt") or 0.0), -box[s][1]))
        if header_box is not None:
            # the deck's running header bar titles this page too, whatever bigger art word sits lower down
            in_bar = [
                s for s in titles
                if sum(abs(a - b) for a, b in zip(box[s], header_box)) <= 12.0 and _cy(box[s]) <= 0.2 * sh
            ]
            if in_bar:
                t_sid = in_bar[0]
        t_cap = cap.get(t_sid)
        title_plan = {"title_slot": t_sid, "title_cap": t_cap}
        if t_cap is not None and t_cap < 10:
            def _headline_like(s: str) -> bool:
                n_lines = int(slots[s].get("lines") or 1)
                if role[s] in ("subtitle", "title"):
                    # a second, wider title line under a 4-character header label holds the sentence title
                    return n_lines <= 2
                if role[s] == "heading":
                    return n_lines == 1
                return role[s] == "body" and n_lines <= 2 and (cap.get(s) or 0) <= 44  # a paragraph is not a headline

            pool = [
                s for s in box
                if s != t_sid and s not in card_of and _headline_like(s)
                and box[s][1] < 0.45 * sh and (cap.get(s) or 0) >= max(10, (t_cap or 0) + 4)
                and box[s][2] >= 0.3 * sw
            ]
            if pool:
                h_sid = min(pool, key=lambda s: (0 if role[s] == "subtitle" else 1, abs(box[s][1] - box[t_sid][1])))
                title_plan.update({
                    "headline_slot": h_sid,
                    "headline_cap": cap.get(h_sid),
                    "rule": (
                        f"标题位只有 {t_cap} 字：完整一句话结论写进 {h_sid}（≤{cap.get(h_sid)} 字），"
                        f"{t_sid} 写取自大纲标题的 ≤{t_cap} 字短标题"
                    ),
                })
            else:
                title_plan["rule"] = (
                    f"标题位只有 {t_cap} 字，本页没有更宽的标题/导语位：在 rewrite_spec 本页写 \"headline\": \"完整结论\"，"
                    f"引擎把它放进页眉下方的空白条；{t_sid} 写 ≤{t_cap} 字短标题"
                )

    info: dict[str, str] = {}
    for sid in slots:
        if sid not in box:
            continue
        parts = [role[sid]]
        c = cap.get(sid)
        ln = slots[sid].get("lines")
        if c is not None:
            parts.append(f"<={c}字" + (f" {ln}行" if ln and int(ln) > 1 else ""))
        if sid in card_of:
            parts.append(f"{card_of[sid][0]} {card_of[sid][1]}")
        if sid in pair:
            parts.append(f"配 {pair[sid]}")
        if sid in extra:
            parts.append(extra[sid])
        if slots[sid].get("vertical") and (c or 0) > 8:
            # a long vertical body prints digits and Latin lying on their side (r9_town S11: 「0.85、1.28…亿元」)
            parts.append("竖排：数字和英文会横躺，只写中文短句，数据放图表或别的槽")
        elif slots[sid].get("vertical"):
            parts.append("竖排：只写汉字")
        if title_plan and sid == title_plan.get("headline_slot"):
            parts.append("完整标题位")
        info[sid] = " | ".join(parts)
    return info, cards, title_plan, more_sets


# ---- swap-slide carry-over -----------------------------------------------------------------------------------------

def _role_of(spec_slide: Mapping[str, Any], sid: str) -> str:
    line = str((spec_slide.get("_slot_info") or {}).get(sid) or "")
    return line.split("|", 1)[0].strip() if line else ""


def _filled(val: Any) -> bool:
    """A value the filler wrote (not a template tag / must-fill marker left in place)."""
    if isinstance(val, dict):
        val = val.get("t", val.get("text"))
    if isinstance(val, list):
        return any(_filled(v) for v in val)
    return isinstance(val, str) and bool(val.strip()) and not val.lstrip().startswith(("[", "<必填"))


def _text_of(val: Any) -> str:
    if isinstance(val, dict):
        val = val.get("t", val.get("text", ""))
    if isinstance(val, list):
        return "\n".join(str(v) for v in val)
    return str(val or "")


def carry_over_slide(
    old_filled: Mapping[str, Any],
    old_tpl: Mapping[str, Any],
    new_tpl: Mapping[str, Any],
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    """Move the text a filler already wrote for a page (`old_filled`: its rewrite_spec slide, `old_tpl`: the spec
    template slide it was written against) onto the swap-slide replacement page (`new_tpl`).

    Title -> title (full headline to the headline slot when the new title slot is short), subtitle -> subtitle,
    card k head/body/number -> card k, captions in order, images by order. Returns (new rewrite_spec slide entry,
    unplaced texts as [{"from": sid, "role": ..., "text": ...}]).
    """
    old_slots = {str(k): v for k, v in (old_filled.get("slots") or {}).items()}
    new_slots_tpl = {str(k): v for k, v in (new_tpl.get("slots") or {}).items()}
    out_slots: dict[str, Any] = {}
    used_old: set[str] = set()
    unplaced: list[dict[str, Any]] = []

    def _put(new_sid: Optional[str], old_sid: Optional[str]) -> bool:
        if not new_sid or not old_sid or new_sid in out_slots or old_sid in used_old:
            return False
        if new_sid not in new_slots_tpl or not _filled(old_slots.get(old_sid)):
            return False
        val = old_slots[old_sid]
        c, _ln = parse_cap(new_slots_tpl.get(new_sid))
        if c is not None and len(_text_of(val).replace("\n", "")) > int(c * 1.25) + 1:
            return False  # does not fit the new slot; reported below instead of overflowing
        out_slots[new_sid] = val
        used_old.add(old_sid)
        return True

    # Title / headline.
    op, np_ = old_tpl.get("_title_plan") or {}, new_tpl.get("_title_plan") or {}
    headline_from_slot: Optional[str] = None
    for o_sid, targets in (
        (op.get("title_slot"), (np_.get("title_slot"), np_.get("headline_slot"))),
        (op.get("headline_slot"), (np_.get("headline_slot"), np_.get("title_slot"))),
    ):
        if not o_sid or not _filled(old_slots.get(o_sid)):
            continue
        if not any(_put(n_sid, o_sid) for n_sid in targets):
            if o_sid == op.get("headline_slot") and not np_.get("headline_slot"):
                headline_from_slot = o_sid  # the full headline: the engine strip takes it (`headline` key)
    # Cards in order.
    old_cards = list(old_tpl.get("_cards") or [])
    new_cards = list(new_tpl.get("_cards") or [])
    for oc, nc in zip(old_cards, new_cards):
        for part in ("head", "body", "number"):
            _put(nc.get(part), oc.get(part))
    # Remaining roles matched in reading order (subtitle, caption, chart_label, label, heading, body ...).
    old_by_role: dict[str, list[str]] = {}
    for sid in old_slots:
        if sid in used_old or not _filled(old_slots[sid]):
            continue
        old_by_role.setdefault(_role_of(old_tpl, sid) or "body", []).append(sid)
    new_free_by_role: dict[str, list[str]] = {}
    for sid in new_slots_tpl:
        if sid in out_slots:
            continue
        r = _role_of(new_tpl, sid)
        if r in ("fixed", "nav", "footer"):
            continue  # engine / sync-owned
        new_free_by_role.setdefault(r or "body", []).append(sid)
    for r, olds in old_by_role.items():
        if r in ("fixed", "nav", "footer"):
            continue
        frees = new_free_by_role.get(r, [])
        for o_sid in olds:
            while frees:
                if _put(frees.pop(0), o_sid):
                    break
    for sid in old_slots:
        if sid not in used_old and _filled(old_slots[sid]) and _role_of(old_tpl, sid) not in ("fixed", "nav", "footer"):
            unplaced.append({"from": sid, "role": _role_of(old_tpl, sid) or "?", "text": _text_of(old_slots[sid])[:60]})

    entry: dict[str, Any] = {}
    for key in _CARRY_NOTE_KEYS:
        if key in new_tpl:
            entry[key] = new_tpl[key]
    # Unfilled slots of the new page keep their template tags so the filler sees what is left to write.
    entry["slots"] = {sid: out_slots.get(sid, tag) for sid, tag in new_slots_tpl.items()}
    for key in _CARRY_LAYOUT_KEYS:
        if key in new_tpl:
            entry[key] = list(new_tpl[key]) if isinstance(new_tpl[key], list) else new_tpl[key]
    # Images by order, charts / tables by index (data blocks belong to the page, not the layout). Positions the old
    # page hid (hide_pics / hide_charts / hide_tables, template defaults included) carry nothing: their entries are
    # still template placeholders. When the filler hid positions of the old page, the new page's surplus positions
    # stay hidden as well (the filler has nothing for them); otherwise they keep the template entry and are listed
    # in `carry_over.still_to_fill` as pics.k / charts.k / tables.k.
    carried_hidden: dict[str, list[int]] = {}
    open_positions: list[str] = []
    for key, hide_key in (("pics", "hide_pics"), ("charts", "hide_charts"), ("tables", "hide_tables")):
        old_hidden = _hidden_indices(old_filled, old_tpl, hide_key)
        old_default_hidden = _hidden_indices({}, old_tpl, hide_key)
        new_default_hidden = _hidden_indices({}, new_tpl, hide_key)
        old_raw = old_filled.get(key) or {}
        if isinstance(old_raw, list):  # "charts": [...] addresses the page's charts in order, like keys "0", "1" ...
            old_raw = {str(i): v for i, v in enumerate(old_raw)}
        old_vals = [
            v for k, v in sorted(old_raw.items(), key=lambda kv: _ikey(kv[0]))
            if _ikey(k) not in old_hidden and _carried_block(key, v)
        ] if isinstance(old_raw, dict) else []
        new_keys = sorted((new_tpl.get(key) or {}).keys(), key=_ikey)
        if not old_vals and not new_keys:
            continue
        targets = [k for k in new_keys if _ikey(k) not in new_default_hidden]
        blocks: dict[str, Any] = {str(k): (new_tpl.get(key) or {})[k] for k in new_keys}
        for k_new, v_old in zip(targets, old_vals):
            blocks[str(k_new)] = v_old
        surplus = [_ikey(k) for k in targets[len(old_vals):]]
        hide_now = sorted(new_default_hidden)
        if surplus and (old_hidden - old_default_hidden):
            hide_now = sorted(set(hide_now) | set(surplus))
            carried_hidden[key] = surplus
        elif surplus:
            open_positions.extend(f"{key}.{i}" for i in surplus)
        if blocks:
            entry[key] = blocks
        if hide_now or hide_key in new_tpl:
            entry[hide_key] = hide_now
        if len(old_vals) > len(targets):
            what = {"pics": "张图没有图位", "charts": "个图表数据块没有位置", "tables": "个表格数据块没有位置"}[key]
            unplaced.append({"from": key, "role": {"pics": "image", "charts": "chart", "tables": "table"}[key],
                             "text": f"{len(old_vals) - len(targets)} {what}"})
    if carried_hidden:
        # Note for the filler (and the swap report): surplus positions hidden because the old page hid its own.
        noun = {"pics": "图位", "charts": "图表", "tables": "表格"}
        entry["_carried_hidden"] = {
            k: f"旧页隐藏了没有内容的{noun[k]}，新页多出的 {v} 也一并隐藏；有内容就从 hide_{k} 里删掉再填"
            for k, v in carried_hidden.items()
        }
    if open_positions:
        entry["_open_positions"] = open_positions
    if str(old_filled.get("headline") or "").strip():
        entry["headline"] = old_filled["headline"]
    elif headline_from_slot and headline_from_slot not in used_old:
        entry["headline"] = _text_of(old_slots[headline_from_slot])
        unplaced = [u for u in unplaced if u["from"] != headline_from_slot]
    return entry, unplaced


# Notes of the spec template that describe the new page (copied as they are) and its layout-owned lists / guides.
_CARRY_NOTE_KEYS: tuple[str, ...] = (
    "_scene", "_toc", "_chapter", "_chapter_no", "_must_fill", "_outline", "_slot_info", "_cards", "_cards_more",
    "_title_plan", "_chart_guide", "_ghost_text",
)
_CARRY_LAYOUT_KEYS: tuple[str, ...] = ("hide_slots", "drop_entries", "must_fill", "pic_guide")
_PIC_PLACEHOLDER_RE = re.compile(r"^\s*<(?:FILL|TODO|PLACEHOLDER|IMAGE)[^>]*>\s*$", re.IGNORECASE)


def _ikey(k: Any) -> int:
    m = re.search(r"\d+", str(k))
    return int(m.group(0)) if m else 0


def _hidden_indices(filled: Mapping[str, Any], tpl: Mapping[str, Any], hide_key: str) -> set[int]:
    """Indices a page hides: the filler's own list when it wrote one, else the template default (as rewrite does)."""
    src = filled.get(hide_key) if hide_key in filled else tpl.get(hide_key)
    return {_ikey(x) for x in (src or []) if re.search(r"\d", str(x))}


def _carried_block(key: str, val: Any) -> bool:
    """A pics / charts / tables entry worth carrying: a real image (not a `<FILL_IMAGE_PATH_…>` placeholder), a
    chart / table block (any dict, or a non-empty row list such as `"tables": {"0": [["指标", "值"], ...]}`)."""
    if key != "pics":
        if isinstance(val, list):
            return bool(val)
        return isinstance(val, dict) and not val.get("hide")
    if isinstance(val, dict):
        if val.get("hide"):
            return False
        val = val.get("src") or val.get("path") or val.get("image") or ""
    return isinstance(val, str) and bool(val.strip()) and not _PIC_PLACEHOLDER_RE.match(val)


def slot_semantics_for_slide(spec_tpl_slide: Mapping[str, Any]) -> dict[str, Any]:
    """The three semantic blocks of a spec-template slide (empty when the template predates them)."""
    return {k: spec_tpl_slide.get(k) for k in ("_slot_info", "_cards", "_cards_more", "_title_plan") if spec_tpl_slide.get(k)}


def chart_title_guide(
    chart_box: Box,
    has_own_title: bool,
    value_axis: bool,
    header_slot: Optional[str],
) -> str:
    """How `charts.<i>.title` / `unit` are placed for one chart (written into the spec template's `_chart_guide`)."""
    if has_own_title:
        return "图表自带标题：title 写进图表标题，unit 自动加在标题后括号里"
    where = f"上方标题槽 {header_slot}" if header_slot else "图表上方的标题/说明槽"
    unit_rule = "unit 写到数值轴标题（引擎自动）" if value_axis else f"unit 写进{where}（这类图没有数值轴）"
    return f"图表没有自带标题：title 留空、写进{where}；{unit_rule}"


_NOT_CHART_HEADER_ROLES = frozenset({"title", "nav", "footer", "chart_label", "legend", "fixed", "meta", "number", "label", "toc_item"})


def nearest_header_slot(chart_box: Box, slot_boxes: Mapping[str, Box], roles: Mapping[str, str]) -> Optional[str]:
    """A heading / subtitle slot sitting right above the chart (its own heading), if any; the page title, nav tabs
    and labels drawn on the chart are not chart headings."""
    best: Optional[tuple[float, str]] = None
    for sid, b in slot_boxes.items():
        if str(roles.get(sid) or "") in _NOT_CHART_HEADER_ROLES:
            continue
        if _x_overlap(chart_box, b) < 0.35 * max(1.0, min(chart_box[2], b[2])):
            continue
        gap = chart_box[1] - (b[1] + b[3])
        if -24.0 <= gap <= 58.0 and b[3] <= 60.0:
            if best is None or abs(gap) < best[0]:
                best = (abs(gap), sid)
    return best[1] if best else None


__all__: Sequence[str] = (
    "ROLE_OF_EFF",
    "build_slot_info",
    "carry_over_into_spec",
    "carry_over_slide",
    "refresh_numbering_title",
    "semantic_slide_view",
    "chart_title_guide",
    "nearest_header_slot",
    "parse_cap",
    "slot_semantics_for_slide",
)


def semantic_slide_view(contract: Mapping[str, Any], slide_num: int, tpl_slide: Mapping[str, Any] | None) -> dict[str, Any]:
    """A spec-template slide that surely carries `_slot_info` / `_cards` / `_title_plan`: `tpl_slide` when it has them,
    else the same slide of a fresh build from `contract` (templates written before slot semantics existed)."""
    base = dict(tpl_slide or {})
    if base.get("_slot_info"):
        return base
    try:
        import copy as _copy

        from .slot_contract import build_spec_template

        fresh = (build_spec_template(_copy.deepcopy(dict(contract))).get("slides") or {}).get(str(slide_num)) or {}
    except Exception:
        return base
    for key in ("_slot_info", "_cards", "_cards_more", "_title_plan"):
        if fresh.get(key) and not base.get(key):
            base[key] = fresh[key]
    if not base.get("slots") and fresh.get("slots"):
        base["slots"] = fresh["slots"]
    return base


def refresh_numbering_title(
    numbering: Any,
    slide_num: int,
    new_tpl_slide: Mapping[str, Any],
    new_numbering: Mapping[str, Any] | None = None,
) -> Optional[str]:
    """After a page swap, point ``numbering.content_titles[slide]`` at the new page's title slot (in place).

    The new page's slot ids differ (``s07_t03`` -> ``s07_t00``): a stale entry made the numbering pass edit a slot
    that is no longer the title. The fresh template's own entry wins, else the new page's ``_title_plan.title_slot``;
    a page that has neither loses its entry. Returns the slot now listed (None when nothing changed or no entry).
    """
    if not isinstance(numbering, dict) or not isinstance(numbering.get("content_titles"), dict):
        return None
    titles = numbering["content_titles"]
    key = str(int(slide_num))
    fresh = (new_numbering or {}).get("content_titles") if isinstance(new_numbering, Mapping) else None
    if key not in titles and not (isinstance(fresh, Mapping) and fresh.get(key)):
        return None
    plan = new_tpl_slide.get("_title_plan") if isinstance(new_tpl_slide, Mapping) else None
    slot = (fresh.get(key) if isinstance(fresh, Mapping) else None) or (
        plan.get("title_slot") if isinstance(plan, Mapping) else None
    )
    if slot:
        if titles.get(key) == str(slot):
            return None
        titles[key] = str(slot)
        return str(slot)
    titles.pop(key, None)
    return None


def carry_over_into_spec(
    spec_path: str,
    slide_num: int,
    old_tpl_slide: Mapping[str, Any],
    new_tpl_slide: Mapping[str, Any],
) -> dict[str, Any]:
    """swap-slide --spec: rewrite slide `slide_num` of the filled rewrite_spec at `spec_path` for the new page
    (`carry_over_slide`), keeping a copy of the old entry next to it. Returns a report for the swap output."""
    import json as _json
    from pathlib import Path as _Path

    sp = _Path(spec_path)
    if not sp.is_file():
        return {"ok": False, "error": f"rewrite_spec 不存在：{sp}"}
    spec = _json.loads(sp.read_text(encoding="utf-8"))
    slides = spec.get("slides")
    if not isinstance(slides, dict):
        return {"ok": False, "error": "rewrite_spec 的 slides 不是按页号的字典，没有搬运"}
    old_filled = slides.get(str(slide_num)) or {}
    # The numbering block copied from the spec template names this page's title slot: follow the new page.
    num_fixed = refresh_numbering_title(spec.get("numbering"), slide_num, new_tpl_slide)
    if not old_filled:
        if num_fixed:
            sp.write_text(_json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8")
        return {"ok": True, "placed": 0, "unplaced": [], "note": "rewrite_spec 里这一页还没填，没有可搬的文字",
                **({"numbering_title_slot": num_fixed} if num_fixed else {})}
    entry, unplaced = carry_over_slide(old_filled, old_tpl_slide, new_tpl_slide)
    tpl_slots = {str(k): v for k, v in (new_tpl_slide.get("slots") or {}).items()}
    placed = sum(1 for sid, v in (entry.get("slots") or {}).items() if v != tpl_slots.get(sid))
    backup = sp.with_name(f"{sp.stem}.before_swap_s{slide_num:02d}.json")
    backup.write_text(_json.dumps({str(slide_num): old_filled}, ensure_ascii=False, indent=2), encoding="utf-8")
    slides[str(slide_num)] = entry
    sp.write_text(_json.dumps(spec, ensure_ascii=False, indent=2), encoding="utf-8")
    left = [sid for sid, v in (entry.get("slots") or {}).items() if v == tpl_slots.get(sid) and not _filled(v)]
    left += list(entry.get("_open_positions") or [])
    hidden_carried = {
        k: sorted(set(entry.get(f"hide_{k}") or []) - _hidden_indices({}, new_tpl_slide, f"hide_{k}"))
        for k in ("pics", "charts", "tables")
        if k in (entry.get("_carried_hidden") or {})
    }
    return {
        "ok": True,
        "placed": placed,
        "unplaced": unplaced,
        "still_to_fill": left,
        **({"hidden_carried": hidden_carried} if hidden_carried else {}),
        **({"numbering_title_slot": num_fixed} if num_fixed else {}),
        "old_entry_backup": str(backup),
        "note": (
            "已把旧页已填的文字按角色搬到新页（标题→标题、卡k→卡k、说明→说明、图按顺序；旧页 hide_pics / hide_charts / "
            "hide_tables 里的位置不搬，隐藏状态保留）；unplaced 是新页放不下的内容，still_to_fill 是新页还保留模板提示、"
            "要补写或放进 hide_slots 的槽位（pics.k / charts.k / tables.k 是还没内容的图位、图表、表格），"
            "hidden_carried 是因为旧页也隐藏了而一并隐藏的位置"
        ),
    }

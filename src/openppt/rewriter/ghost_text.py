"""Ghost words behind a title: template text printed in a fading fill over the real title.

Flagship covers often print a large pinyin / English echo ('MING JIAOO') in a gradient that fades to transparent,
half overlapping the real title. Role inference sees two title-sized boxes and a filler writes the title's first half
into the ghost box: with the fill turned solid it prints as a second line on top of the title (a double-printed
cover). The contract marks such boxes ``fade_ghost`` (with ``ghost_of`` = the title they sit on); the spec template
hides them by default, and the rewriter folds CJK text written into one back into its title.
"""
from __future__ import annotations

import re
from typing import Any, Optional, Sequence

_CJK_RE = re.compile(r"[㐀-鿿豈-﫿]")
_GHOST_MIN_OVERLAP = 0.25  # share of the ghost box covered by the title box
_GHOST_MIN_HOST_PT = 20.0
# A section label ('Part 1', 'PART 02', '01', '第一章', 'Chapter 3') printed in a fading fill is the divider's own
# stacked label layer, not an echo of the title: it is never hidden, folded or left unhealed as a ghost.
_SECTION_LABEL_RE = re.compile(
    r"^\s*(?:(?:part|chapter|section|no\.?|step)\s*(?:[0-9０-９ivx]{1,4}|one|two|three|four|five|six|seven|eight|nine|ten)"
    r"|[0-9０-９]{1,3}|"
    r"第\s*[一二三四五六七八九十百零〇0-9]{1,3}\s*[章节部篇单讲回]?分?|[一二三四五六七八九十]{1,3})\s*[.、:：]?\s*$",
    re.IGNORECASE,
)
_SECTION_ROLES = frozenset({"section_num", "toc_num", "toc_fixed", "chapter_num"})


def is_section_label(text: Any, role: Any = None) -> bool:
    """'Part 1' / '01' / '第二章' (or a section-number role): a divider or TOC label, never a ghost word."""
    if str(role or "") in _SECTION_ROLES:
        return True
    return bool(_SECTION_LABEL_RE.match(str(text or "")))


def _box(slot: dict[str, Any]) -> tuple[float, float, float, float]:
    b = slot.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
    return float(b[0]), float(b[1]), float(b[2]), float(b[3])


def _inter(a: Sequence[float], b: Sequence[float]) -> float:
    ix = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    iy = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return max(0.0, ix) * max(0.0, iy)


def mark_fade_ghost_slots(slots: list[dict[str, Any]]) -> list[str]:
    """Flag fading-fill text boxes that sit on a title-sized text box; returns the flagged slot ids.

    A slot qualifies when every run fades (``fade_fill`` from the contract extractor), at least a quarter of its box
    lies under another, solid text box whose type is title-sized (>= 20 pt and >= 60 % of the ghost's size). The slot
    gets ``fade_ghost`` and ``ghost_of`` (the host title's slot id).
    """
    out: list[str] = []
    for g in slots:
        g.pop("fade_ghost", None)
        g.pop("ghost_of", None)
        if not g.get("fade_fill") or not str(g.get("text") or "").strip():
            continue
        if is_section_label(g.get("text"), g.get("role_hint") or g.get("role")):
            # D016 dividers stack a fading 'Part 1' just above the chapter title: a designed label layer.
            continue
        gb = _box(g)
        g_area = gb[2] * gb[3]
        if g_area <= 1.0:
            continue
        g_pt = float(g.get("max_pt") or 0.0)
        best: Optional[tuple[float, dict[str, Any]]] = None
        for t in slots:
            if t is g or t.get("fade_fill") or not str(t.get("text") or "").strip():
                continue
            t_pt = float(t.get("max_pt") or 0.0)
            if t_pt < _GHOST_MIN_HOST_PT or (g_pt and t_pt < 0.6 * g_pt):
                continue
            share = _inter(gb, _box(t)) / g_area
            if share >= _GHOST_MIN_OVERLAP and (best is None or share > best[0]):
                best = (share, t)
        if best is not None:
            g["fade_ghost"] = True
            g["ghost_of"] = str(best[1].get("slot_id"))
            out.append(str(g.get("slot_id")))
    return out


def has_cjk(text: Any) -> bool:
    return bool(_CJK_RE.search(str(text or "")))


def join_title_parts(head: str, tail: str) -> str:
    """'某街道社区' + '养老服务站' -> '某街道社区养老服务站'; Latin pieces keep a space between them."""
    head, tail = str(head or "").strip(), str(tail or "").strip()
    if not head:
        return tail
    if not tail:
        return head
    if re.sub(r"\s+", "", head) in re.sub(r"\s+", "", tail):
        return tail
    if has_cjk(head[-1:]) or has_cjk(tail[:1]):
        return head + tail
    return f"{head} {tail}"


def gradient_fades(grad_fill: Any, a_ns: str, max_alpha: int = 25000) -> bool:
    """A ``<a:gradFill>`` with a stop at or below ``max_alpha`` (1/1000 %): an intentional fade, not low contrast."""
    if grad_fill is None:
        return False
    for a_el in grad_fill.findall(f".//{{{a_ns}}}gs//{{{a_ns}}}alpha"):
        val = a_el.get("val") or ""
        if val.isdigit() and int(val) <= max_alpha:
            return True
    return False


def visible_picture_box(src: Any, fit: str, slot_box: Sequence[float]) -> Optional[tuple[float, float, float, float]]:
    """Where a replacement picture actually shows inside its slot (pt): the slot for 'cover'; for 'contain' the
    letterboxed image, narrowed to its opaque pixels when it has an alpha channel. None when unreadable."""
    try:
        from PIL import Image  # local: keeps this module light for the contract extractor
    except Exception:  # pragma: no cover
        return None
    x, y, w, h = (float(v) for v in slot_box)
    if w <= 0 or h <= 0:
        return None
    if str(fit or "cover").lower() not in ("contain", "fit", "inside"):
        return (x, y, w, h)
    try:
        with Image.open(str(src)) as im:
            iw, ih = im.size
            bbox = None
            if im.mode in ("RGBA", "LA") or "transparency" in im.info:
                bbox = im.convert("RGBA").getchannel("A").point(lambda a: 255 if a > 24 else 0).getbbox()
    except Exception:
        return None
    if iw <= 0 or ih <= 0:
        return None
    sc = min(w / iw, h / ih)
    dx, dy = x + (w - iw * sc) / 2.0, y + (h - ih * sc) / 2.0
    if bbox:
        return (dx + bbox[0] * sc, dy + bbox[1] * sc, (bbox[2] - bbox[0]) * sc, (bbox[3] - bbox[1]) * sc)
    return (dx, dy, iw * sc, ih * sc)


def title_room_right(
    host_box: Sequence[float],
    picture_boxes: Sequence[Sequence[float]],
    gap: float = 12.0,
    keep_share: float = 0.5,
) -> Optional[float]:
    """New right edge for a title box whose line would run under a picture on its right, or None.

    Only pictures overlapping at least 30 % of the title's height and starting inside the right half of the title box
    count; the title keeps at least ``keep_share`` of its width."""
    hx, hy, hw, hh = (float(v) for v in host_box)
    right = hx + hw
    best = right
    for pb in picture_boxes:
        px, py, pw, ph = (float(v) for v in pb)
        v_over = min(hy + hh, py + ph) - max(hy, py)
        if v_over < 0.3 * hh or not (hx + 0.5 * hw < px < right):
            continue
        best = min(best, px - gap)
    if best >= right - 1.0 or best - hx < keep_share * hw:
        return None
    return best

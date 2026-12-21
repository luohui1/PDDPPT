"""Round-3 delivery-gate checks: defects demanding judges saw on the r2 decks while the engine scored 9.2-10.

Every item is ``{"slide", "code", "msg", "fix", ...}`` (review level) with a fix that names the slot, spec key or
command to change:

- ``ghosted_text``: two text bodies whose estimated glyph areas collide (a title printed over another line).
- ``shape_crosses_text``: a decorative line / arc / ring outline runs through the glyphs of a text body.
- ``header_not_in_toc``: a header chapter label that is no TOC chapter (or another chapter than the page's own).
- ``nav_toc_mismatch``: nav-bar tab names that differ from the TOC chapter names.
- ``nav_active_mismatch``: the highlighted nav tab is not the page's chapter.
- ``template_emblem_kept``: the template's seal / logo stays on the cover, TOC or closing while the spec sets no
  ``"emblem"``.
- ``donor_style_clash``: a borrowed page whose colours, background or type differ from the anchor template's pages.
- ``sample_marker_visible``: 示例 / 示意 / sample markers in chart or page titles, leftover ``<FILL_...>`` tokens.
- ``toc_sparse``: the TOC entries fill under 55% of the height below the TOC heading.

``card_void_candidates`` feeds ``gate_checks.detect_empty_areas``: cards whose text fills only part of the card.
"""
from __future__ import annotations

import json
import math
from pathlib import Path
import re
from typing import Any, NamedTuple

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..ooxml.package import A_NS, C_NS, P_NS, R_NS, Package

_A = f"{{{A_NS}}}"
_P = f"{{{P_NS}}}"
_C = f"{{{C_NS}}}"
_R = f"{{{R_NS}}}"
_EMU = 12700.0
_TRANSITION = frozenset({"cover", "toc", "section_divider", "closing"})

Box = tuple[float, float, float, float]

_SWAP_CMD = (
    "openppt swap-slide work/assembled.pptx --contract work/contract.json --spec-template work/spec_template.json "
    "--spec work/rewrite_spec.json --slide {s} --scene {scene}"
)


# ---------------------------------------------------------------------------------------------------- helpers


def _int(v: Any) -> int | None:
    try:
        return int(v) if v is not None and str(v).strip() != "" else None
    except (TypeError, ValueError):
        return None


def _norm(text: str) -> str:
    return re.sub(r"[\W_]+", "", str(text or "")).lower()


def _overlap(a: Box, b: Box) -> tuple[float, float]:
    ix = max(0.0, min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0]))
    iy = max(0.0, min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1]))
    return ix, iy


def _inside(inner: Box, outer: Box, tol: float = 2.0) -> bool:
    return (
        inner[0] >= outer[0] - tol and inner[1] >= outer[1] - tol
        and inner[0] + inner[2] <= outer[0] + outer[2] + tol and inner[1] + inner[3] <= outer[1] + outer[3] + tol
    )


def _lcs(a: str, b: str) -> int:
    prev = [0] * (len(b) + 1)
    for ch in a:
        cur = [0]
        for j, tc in enumerate(b, start=1):
            cur.append(prev[j - 1] + 1 if ch == tc else max(prev[j], cur[j - 1]))
        prev = cur
    return prev[-1]


def _same_label(got: str, want: str) -> bool:
    """``got`` names chapter ``want``: equal, or an in-order abbreviation of >= 2 characters ("背景与意义" for
    "研究背景与意义"), or the name with at most one character dropped."""
    g, w = _norm(got), _norm(want)
    if not g or not w:
        return False
    if g == w or g in w or w in g:
        return True
    short, long_ = sorted((g, w), key=len)
    if len(short) >= 3 and _lcs(short, long_) == len(short):
        return True
    return len(w) >= 4 and abs(len(g) - len(w)) <= 1 and _lcs(g, w) >= len(w) - 1


def _scenes(contract: dict[str, Any] | None, n: int) -> dict[int, str]:
    out: dict[int, str] = {}
    for it in (contract or {}).get("slide_scenes") or [] if isinstance(contract, dict) else []:
        if isinstance(it, dict) and _int(it.get("slide")) is not None:
            out[int(it["slide"])] = str(it.get("target_scene") or "")
    if not out and n >= 3:
        out = {1: "cover", n: "closing"}
    return out


def _contract_slides(contract: dict[str, Any] | None) -> dict[int, dict[str, Any]]:
    out: dict[int, dict[str, Any]] = {}
    for sl in (contract or {}).get("slides") or [] if isinstance(contract, dict) else []:
        if isinstance(sl, dict) and _int(sl.get("slide")) is not None:
            out[int(sl["slide"])] = sl
    return out


def _spec_slides(spec: dict[str, Any] | None) -> dict[int, dict[str, Any]]:
    raw = spec.get("slides") if isinstance(spec, dict) else None
    out: dict[int, dict[str, Any]] = {}
    if isinstance(raw, dict):
        for k, v in raw.items():
            if _int(k) is not None and isinstance(v, dict):
                out[int(k)] = v
    elif isinstance(raw, list):
        for v in raw:
            if isinstance(v, dict) and _int(v.get("slide")) is not None:
                out[int(v["slide"])] = v
    return out


def _world(pkg: Package, part: str) -> list[tuple[str, ET._Element, Box]]:
    """Visible leaf shapes with their drawn boxes. Like ``gate_checks._world_shapes``, but a group's flipH / flipV
    (and 180-degree turn) mirrors its children the way PowerPoint draws them."""
    from .gate_checks import _world_shapes

    base = _world_shapes(pkg, part)
    tree = pkg.xml(part).find(f"{_P}cSld/{_P}spTree")
    if tree is None or not any(
        xf.get("flipH") in ("1", "true") or xf.get("flipV") in ("1", "true") or (_int(xf.get("rot")) or 0) % 21600000
        for xf in tree.iter(f"{_A}xfrm") if xf.getparent() is not None and xf.getparent().tag == f"{_P}grpSpPr"
    ):
        return base
    fixed: dict[int, Box] = {}

    def walk(parent: ET._Element, mx: tuple[float, float, float, float]) -> None:
        # mx: x' = ax * x + bx, y' = ay * y + by (pt), flips make ax / ay negative
        ax, bx_, ay, by_ = mx
        for ch in parent:
            ln = ET.QName(ch).localname
            if ln == "grpSp":
                xf = ch.find(f"{_P}grpSpPr/{_A}xfrm")
                if xf is None:
                    walk(ch, mx)
                    continue
                off, ext = xf.find(f"{_A}off"), xf.find(f"{_A}ext")
                cof, cex = xf.find(f"{_A}chOff"), xf.find(f"{_A}chExt")
                if off is None or ext is None:
                    walk(ch, mx)
                    continue
                ox, oy = (_int(off.get("x")) or 0) / _EMU, (_int(off.get("y")) or 0) / _EMU
                ew, eh = (_int(ext.get("cx")) or 0) / _EMU, (_int(ext.get("cy")) or 0) / _EMU
                cx0 = (_int(cof.get("x")) or 0) / _EMU if cof is not None else ox
                cy0 = (_int(cof.get("y")) or 0) / _EMU if cof is not None else oy
                cw = (_int(cex.get("cx")) or 0) / _EMU if cex is not None else ew
                chh = (_int(cex.get("cy")) or 0) / _EMU if cex is not None else eh
                gx, gy = (ew / cw if cw > 0 else 1.0), (eh / chh if chh > 0 else 1.0)
                fh, fv = xf.get("flipH") in ("1", "true"), xf.get("flipV") in ("1", "true")
                if round(((_int(xf.get("rot")) or 0) / 60000.0) % 360.0) == 180:
                    fh, fv = not fh, not fv
                # child -> group frame (pt, in the parent's coordinates)
                cax, cbx = gx, ox - cx0 * gx
                cay, cby = gy, oy - cy0 * gy
                if fh:
                    cax, cbx = -cax, 2 * ox + ew - cbx
                if fv:
                    cay, cby = -cay, 2 * oy + eh - cby
                walk(ch, (ax * cax, ax * cbx + bx_, ay * cay, ay * cby + by_))
            elif ln in ("sp", "pic", "graphicFrame", "cxnSp"):
                xf = ch.find(f"{_P}spPr/{_A}xfrm") if ln != "graphicFrame" else ch.find(f"{_P}xfrm")
                off = xf.find(f"{_A}off") if xf is not None else None
                ext = xf.find(f"{_A}ext") if xf is not None else None
                if off is None or ext is None:
                    continue
                x0, y0 = (_int(off.get("x")) or 0) / _EMU, (_int(off.get("y")) or 0) / _EMU
                x1, y1 = x0 + (_int(ext.get("cx")) or 0) / _EMU, y0 + (_int(ext.get("cy")) or 0) / _EMU
                xa, xb = sorted((ax * x0 + bx_, ax * x1 + bx_))
                ya, yb = sorted((ay * y0 + by_, ay * y1 + by_))
                fixed[id(ch)] = (xa, ya, xb - xa, yb - ya)

    walk(tree, (1.0, 0.0, 1.0, 0.0))
    from .gate_checks import _visual_box

    return [(ln, el, _visual_box(el, fixed[id(el)]) if id(el) in fixed else bx) for ln, el, bx in base]


def _shape_name(el: ET._Element) -> str:
    nv = el.find(f".//{_P}cNvPr")
    return str(nv.get("name") or "") if nv is not None else ""


def _geom(el: ET._Element) -> str:
    pg = el.find(f"{_P}spPr/{_A}prstGeom")
    if pg is not None:
        return str(pg.get("prst") or "")
    return "custGeom" if el.find(f"{_P}spPr/{_A}custGeom") is not None else ""


def _slot_of(c_slide: dict[str, Any] | None, name: str, box: Box) -> dict[str, Any] | None:
    from .gate_checks import _match_slot

    if not isinstance(c_slide, dict):
        return None
    return _match_slot(c_slide.get("slots") or [], name, box)


def _toc_as_designed(c_slide: dict[str, Any] | None, entries: list[Any]) -> bool:
    """True when the TOC shows exactly the template's own entry slots, each still at its template position."""
    if not isinstance(c_slide, dict):
        return False
    tpl = [sl for sl in c_slide.get("slots") or [] if str(sl.get("role_hint") or "") == "toc_item"]
    if len(tpl) < 2:
        return False
    hit: set[str] = set()
    for tb in entries:
        sl = _slot_of(c_slide, tb.name, tb.box)
        if not sl or str(sl.get("role_hint") or "") != "toc_item":
            continue
        bx = sl.get("box_pt") or []
        if len(bx) != 4 or abs(float(bx[0]) - tb.box[0]) > 6.0 or abs(float(bx[1]) - tb.box[1]) > 6.0:
            return False
        hit.add(str(sl.get("slot_id")))
    return len(hit) == len(tpl)


def _chapters(contract: dict[str, Any] | None) -> list[str]:
    if not isinstance(contract, dict):
        return []
    outline = contract.get("outline") if isinstance(contract.get("outline"), dict) else {}
    return [str(c).strip() for c in (contract.get("chapters") or outline.get("chapters") or []) if str(c).strip()]


def _by_slide(contract: dict[str, Any] | None, spec: dict[str, Any] | None) -> dict[int, int]:
    try:
        from ..rewriter.chapter_numbering import chapter_index_by_slide

        idx = chapter_index_by_slide(contract, spec) or {}
    except Exception:  # noqa: BLE001 - no chapter map is no finding
        idx = {}
    return {int(k): int(v) for k, v in (idx.get("by_slide") or {}).items() if _int(k) is not None and _int(v)}


# ------------------------------------------------------------------------------------------- text layout estimate


def _char_units(ch: str) -> float:
    o = ord(ch)
    if ch.isspace():
        return 0.3
    if o >= 0x2E80 or 0xFF00 <= o <= 0xFFEF:
        return 1.0
    if ch.isdigit() or ch.isupper():
        return 0.62
    if ch.isalpha():
        return 0.52
    return 0.4


def _run_opacity(rpr: ET._Element | None) -> float:
    """How opaque a run's fill is (1 = solid; gradients count their most opaque stop; noFill 0)."""
    if rpr is None:
        return 1.0
    if rpr.find(f"{_A}noFill") is not None:
        return 0.0
    for tag in ("solidFill", "gradFill"):
        f = rpr.find(f"{_A}{tag}")
        if f is None:
            continue
        colours = [c for c in f.iter() if c.tag in (f"{_A}srgbClr", f"{_A}schemeClr", f"{_A}prstClr", f"{_A}sysClr")]
        if not colours:
            return 1.0
        best = 0.0
        for c in colours:
            al = c.find(f"{_A}alpha")
            best = max(best, (_int(al.get("val")) or 0) / 100000.0 if al is not None else 1.0)
        return best
    return 1.0


def _run_colour(rpr: ET._Element | None) -> str:
    if rpr is None:
        return ""
    f = rpr.find(f"{_A}solidFill")
    if f is None:
        g = rpr.find(f"{_A}gradFill")
        return "grad" if g is not None else ""
    for c in f:
        if c.tag == f"{_A}srgbClr":
            return "rgb:" + str(c.get("val") or "").upper()
        if c.tag == f"{_A}schemeClr":
            mods = "".join(f"{ET.QName(m).localname}{m.get('val')}" for m in c)
            return "scheme:" + str(c.get("val") or "") + mods
        if c.tag == f"{_A}prstClr":
            return "prst:" + str(c.get("val") or "")
    return ""


class TextBody(NamedTuple):
    el: ET._Element
    box: Box
    name: str
    text: str
    lines: list[tuple[Box, float]]  # (ink box, font pt) per estimated line
    block: Box | None
    opacity: float
    colour: str


def _lst_pt(tx: ET._Element, lvl: int) -> float | None:
    node = tx.find(f"{_A}lstStyle/{_A}lvl{lvl + 1}pPr/{_A}defRPr")
    if node is not None and (node.get("sz") or "").isdigit():
        return int(node.get("sz")) / 100.0
    return None


def text_body(el: ET._Element, box: Box) -> TextBody | None:
    """Estimated glyph lines of a shape's text (None without visible text, or for rotated / vertical text)."""
    tx = el.find(f"{_P}txBody")
    if tx is None:
        return None
    text = "\n".join("".join(t.text or "" for t in p.iter(f"{_A}t")) for p in tx.findall(f"{_A}p")).strip()
    if not text:
        return None
    xf = el.find(f"{_P}spPr/{_A}xfrm")
    rot = (_int(xf.get("rot")) or 0) if xf is not None else 0
    if abs((rot / 60000.0) % 360.0) > 2.0 and abs((rot / 60000.0) % 360.0 - 360.0) > 2.0:
        return None
    body = tx.find(f"{_A}bodyPr")
    if body is not None and str(body.get("vert") or "horz") not in ("horz", ""):
        return None

    def ins(key: str, dflt: float) -> float:
        v = _int(body.get(key)) if body is not None else None
        return v / _EMU if v is not None else dflt

    l_in, t_in, r_in, b_in = ins("lIns", 7.2), ins("tIns", 3.6), ins("rIns", 7.2), ins("bIns", 3.6)
    wrap = body is None or body.get("wrap") != "none"
    anchor = str(body.get("anchor") or "t") if body is not None else "t"
    scale, ln_red = 1.0, 0.0
    na = body.find(f"{_A}normAutofit") if body is not None else None
    if na is not None:
        scale = max(0.25, min(1.0, (_int(na.get("fontScale")) or 100000) / 100000.0))
        ln_red = max(0.0, min(0.5, (_int(na.get("lnSpcReduction")) or 0) / 100000.0))
    avail_w = max(4.0, box[2] - l_in - r_in)
    rows: list[tuple[float, float, float, str]] = []  # (width, line height, pt, align) per visual line
    opac: list[float] = []
    cols: list[str] = []
    gaps: list[float] = []
    for p in tx.findall(f"{_A}p"):
        ppr = p.find(f"{_A}pPr")
        lvl = (_int(ppr.get("lvl")) or 0) if ppr is not None else 0
        algn = str(ppr.get("algn") or "l") if ppr is not None else "l"
        width, pt_max = 0.0, 0.0
        for r in p:
            if r.tag not in (f"{_A}r", f"{_A}fld"):
                continue
            t = "".join(x.text or "" for x in r.iter(f"{_A}t"))
            rpr = r.find(f"{_A}rPr")
            pt = (_int(rpr.get("sz")) or 0) / 100.0 if rpr is not None else 0.0
            pt = pt or _lst_pt(tx, lvl) or 18.0
            spc = ((_int(rpr.get("spc")) or 0) / 100.0) if rpr is not None else 0.0
            width += sum(_char_units(ch) * pt * scale + spc for ch in t)
            if t.strip():
                pt_max = max(pt_max, pt * scale)
                opac.append(_run_opacity(rpr))
                cols.append(_run_colour(rpr))
        if pt_max <= 0:
            end = p.find(f"{_A}endParaRPr")
            pt_max = ((_int(end.get("sz")) or 0) / 100.0 if end is not None else 0.0) or _lst_pt(tx, lvl) or 18.0
            pt_max *= scale
        factor, lh_abs = 1.0, None
        bef = aft = 0.0
        if ppr is not None:
            sp_pct = ppr.find(f"{_A}lnSpc/{_A}spcPct")
            sp_pts = ppr.find(f"{_A}lnSpc/{_A}spcPts")
            if sp_pct is not None:
                factor = (_int(sp_pct.get("val")) or 100000) / 100000.0
            elif sp_pts is not None:
                lh_abs = (_int(sp_pts.get("val")) or 0) / 100.0
            bpt = ppr.find(f"{_A}spcBef/{_A}spcPts")
            apt = ppr.find(f"{_A}spcAft/{_A}spcPts")
            bef = (_int(bpt.get("val")) or 0) / 100.0 if bpt is not None else 0.0
            aft = (_int(apt.get("val")) or 0) / 100.0 if apt is not None else 0.0
        lh = lh_abs if lh_abs else pt_max * 1.2 * max(0.5, factor - ln_red)
        n_lines = max(1, math.ceil(width / avail_w - 1e-6)) if wrap and width > 0 else 1
        gaps.append(bef)
        for k in range(n_lines):
            w_k = min(width, avail_w) if wrap and n_lines > 1 and k < n_lines - 1 else (
                width - avail_w * (n_lines - 1) if wrap and n_lines > 1 else width
            )
            rows.append((max(0.0, w_k), lh, pt_max, algn))
            if k < n_lines - 1:
                gaps.append(0.0)
        gaps[-1] += 0.0
        if aft:
            gaps.append(aft)
            rows.append((0.0, 0.0, 0.0, algn))
    total_h = sum(r[1] for r in rows) + sum(gaps[: len(rows)])
    avail_h = box[3] - t_in - b_in
    if anchor == "ctr":
        y = box[1] + t_in + (avail_h - total_h) / 2.0
    elif anchor == "b":
        y = box[1] + box[3] - b_in - total_h
    else:
        y = box[1] + t_in
    lines: list[tuple[Box, float]] = []
    for i, (w_k, lh, pt, algn) in enumerate(rows):
        y += gaps[i] if i < len(gaps) else 0.0
        if w_k > 0 and pt > 0:
            if algn in ("ctr", "dist", "just") and algn == "ctr":
                x = box[0] + l_in + (avail_w - w_k) / 2.0
            elif algn == "r":
                x = box[0] + box[2] - r_in - w_k
            else:
                x = box[0] + l_in
            # glyphs fill about one em of the 1.2 em line, a little below the line top
            top = y + max(0.0, (lh - pt) * 0.45)
            lines.append(((x, top, w_k, pt * 0.95), pt))
        y += lh
    if not lines:
        return None
    xs0 = min(b[0] for b, _ in lines)
    ys0 = min(b[1] for b, _ in lines)
    xs1 = max(b[0] + b[2] for b, _ in lines)
    ys1 = max(b[1] + b[3] for b, _ in lines)
    return TextBody(
        el, box, _shape_name(el), text, lines, (xs0, ys0, xs1 - xs0, ys1 - ys0),
        max(opac) if opac else 1.0, cols[0] if cols and len(set(cols)) == 1 else (cols[0] if cols else ""),
    )


def text_bodies(final: list[tuple[str, ET._Element, Box]]) -> list[TextBody]:
    out: list[TextBody] = []
    for ln, el, bx in final:
        if ln != "sp":
            continue
        tb = text_body(el, bx)
        if tb is not None:
            out.append(tb)
    return out


def _quote(text: str, n: int = 14) -> str:
    t = re.sub(r"\s+", "", text)
    return t[:n] + ("…" if len(t) > n else "")


def _slot_id(c_slide: dict[str, Any] | None, spec_slide: dict[str, Any] | None, tb: TextBody) -> str | None:
    sl = _slot_of(c_slide, tb.name, tb.box)
    if sl is not None and sl.get("slot_id"):
        return str(sl["slot_id"])
    slots = spec_slide.get("slots") if isinstance(spec_slide, dict) else None
    if isinstance(slots, dict):
        want = _norm(tb.text)
        hits = [str(k) for k, v in slots.items() if isinstance(v, str) and _norm(v) == want and want]
        if len(hits) == 1:
            return hits[0]
    return None


def _slot_cap(spec_slide: dict[str, Any] | None, sid: str | None) -> int | None:
    info = (spec_slide or {}).get("_slot_info") if isinstance(spec_slide, dict) else None
    if not sid or not isinstance(info, dict):
        return None
    m = re.search(r"<=\s*(\d+)\s*字", str(info.get(sid) or ""))
    return int(m.group(1)) if m else None


# --------------------------------------------------------------------------------------------- 1. ghosted text

_HEADLINE = "OpenPPT Headline"


def _render_grad(render_dir: str | Path | None, s_no: int) -> np.ndarray | None:
    """Luminance edge map of the rendered slide (None without a render)."""
    from .visual_qa import _find_rendered_slide_png

    png = _find_rendered_slide_png(render_dir, s_no) if render_dir else None
    if png is None:
        return None
    try:
        with Image.open(png) as im:
            arr = np.asarray(im.convert("L"), dtype=np.float32) / 255.0
    except Exception:  # noqa: BLE001
        return None
    gx = np.zeros_like(arr)
    gy = np.zeros_like(arr)
    gx[:, 1:] = np.abs(np.diff(arr, axis=1))
    gy[1:, :] = np.abs(np.diff(arr, axis=0))
    return np.maximum(gx, gy)


def _blank_between(grad: np.ndarray, slide_pt: tuple[float, float], la: Box, lb: Box, ix: float) -> bool:
    """True when the render has a blank horizontal band between the centres of two estimated text lines, inside the
    columns both lines share: the glyphs do not really touch (display fonts draw smaller than their em)."""
    h, w = grad.shape
    sx, sy = w / slide_pt[0], h / slide_pt[1]
    x0 = max(la[0], lb[0])
    x1 = min(la[0] + la[2], lb[0] + lb[2])
    up, lo = (la, lb) if la[1] + la[3] / 2.0 <= lb[1] + lb[3] / 2.0 else (lb, la)
    y0, y1 = up[1] + up[3] / 2.0, lo[1] + lo[3] / 2.0
    c0, c1 = max(0, int(x0 * sx)), min(w, int(math.ceil(x1 * sx)))
    r0, r1 = max(0, int(y0 * sy)), min(h, int(math.ceil(y1 * sy)))
    if c1 - c0 < 4 or r1 - r0 < 3:
        return False
    # a row without glyph edges: under 2% of its pixels show a strong edge (soft background streaks do not count)
    rows = (grad[r0:r1, c0:c1] >= 0.15).mean(axis=1) < 0.02
    run = best = 0
    for b in rows.tolist():
        run = run + 1 if b else 0
        best = max(best, run)
    return best >= max(1, math.ceil(1.0 * sy - 0.01))  # >= 1 pt of clear rows (1 px at 960 px wide)


_FIXED_ROLES = frozenset({"toc_fixed", "single_char", "section_num", "fixed"})


def _decorative_glyph_pair(a: TextBody, b: TextBody) -> bool:
    """One text is a 1-2 character glyph (a big number or character) set at >= 1.8x the other's size."""
    pa, pb = max(p for _b, p in a.lines), max(p for _b, p in b.lines)
    for big, small, pbig, psmall in ((a, b, pa, pb), (b, a, pb, pa)):
        if len(_norm(big.text)) <= 2 and pbig >= 1.8 * psmall:
            return True
    return False


def _both_template_fixed(
    a: TextBody, b: TextBody, c_slide: dict[str, Any] | None, spec_slide: dict[str, Any] | None
) -> bool:
    """Both texts are the template's own fixed labels (role toc_fixed / single_char / section_num, or a slot the
    spec does not write): the overlap is the template's design, not the filler's."""
    written = ((spec_slide or {}).get("slots") or {}) if isinstance(spec_slide, dict) else {}
    info = ((spec_slide or {}).get("_slot_info") or {}) if isinstance(spec_slide, dict) else {}
    for tb in (a, b):
        sl = _slot_of(c_slide, tb.name, tb.box)
        sid = str(sl.get("slot_id")) if sl else ""
        role = str(sl.get("role_hint") or "") if sl else ""
        fixed = role in _FIXED_ROLES or str(info.get(sid) or "").startswith("fixed")
        if spec_slide is not None and sid and sid not in written:
            fixed = True
        if not fixed:
            return False
    return True


def audit_ghosted_text(
    pkg: Package,
    *,
    contract: dict[str, Any] | None = None,
    spec: dict[str, Any] | None = None,
    render_dir: str | Path | None = None,
) -> list[dict[str, Any]]:
    """Two text bodies printed over each other: their estimated glyph lines collide (>= 12% of the smaller font's
    em) and, when the slide was rendered, no blank band separates them there."""
    slides = pkg.slides()
    c_slides, s_slides = _contract_slides(contract), _spec_slides(spec)
    scenes = _scenes(contract, len(slides))
    items: list[dict[str, Any]] = []
    from .gate_checks import _slide_size_pt

    sw, sh = _slide_size_pt(pkg)
    for s_no, part in enumerate(slides, start=1):
        bodies = [b for b in text_bodies(_world(pkg, part)) if b.opacity >= 0.5]
        hits: list[tuple[TextBody, TextBody, float]] = []
        grad = _render_grad(render_dir, s_no) if len(bodies) >= 2 else None
        for i, a in enumerate(bodies):
            for b in bodies[i + 1:]:
                if a.block is None or b.block is None:
                    continue
                bx, by = _overlap(a.block, b.block)
                if bx <= 0 or by <= 0:
                    continue
                if _decorative_glyph_pair(a, b) or _both_template_fixed(a, b, c_slides.get(s_no), s_slides.get(s_no)):
                    continue  # a big "01" / "录" laid over its label, or two template labels drawn that way
                if _norm(a.text) == _norm(b.text):
                    pt = min(a.lines[0][1], b.lines[0][1])
                    if abs(a.block[0] - b.block[0]) <= 0.25 * pt and abs(a.block[1] - b.block[1]) <= 0.25 * pt:
                        continue  # a shadow / outline copy drawn right under the text: one reading
                best = 0.0
                for la, pa in a.lines:
                    for lb, pb in b.lines:
                        ix, iy = _overlap(la, lb)
                        pt = min(pa, pb)
                        if iy < 0.12 * pt or ix < max(1.2 * pt, 0.25 * min(la[2], lb[2])):
                            continue
                        if grad is not None and _blank_between(grad, (sw, sh), la, lb, ix):
                            continue  # the render shows a clear gap between the two lines
                        if grad is not None and grad.shape[0] / sh < 1.0 and iy < 0.6 * pt:
                            continue  # a thin overlap under 1 px/pt: the render is too coarse to show the 1 pt gap
                        best = max(best, iy / pt)
                if best > 0:
                    hits.append((a, b, best))
        if not hits:
            continue
        a, b, frac = max(hits, key=lambda h: h[2])
        c_sl, s_sl = c_slides.get(s_no), s_slides.get(s_no)
        sa, sb = _slot_id(c_sl, s_sl, a), _slot_id(c_sl, s_sl, b)
        if _HEADLINE in (a.name, b.name):
            other = b if a.name == _HEADLINE else a
            so = sb if a.name == _HEADLINE else sa
            fix = (
                f"去掉 rewrite_spec 第{s_no}页的 \"headline\"（引擎放的结论条压在「{_quote(other.text)}」上），"
                f"结论写进本页已有的标题/导语槽位" + (f"（{so} 以外的槽位）" if so else "")
                + f"；没有合适槽位就运行 {_SWAP_CMD.format(s=s_no, scene=scenes.get(s_no) or '<本页 scene>')}"
            )
        else:
            keep, drop = (b, a) if (b.lines[0][1] >= a.lines[0][1]) else (a, b)
            sk, sd = (sb, sa) if keep is b else (sa, sb)
            cap = _slot_cap(s_sl, sk)
            full = _quote(a.text, 30) + _quote(b.text, 30) if a.box[1] <= b.box[1] else _quote(b.text, 30) + _quote(a.text, 30)
            fix = (
                f"① 只留一行：把 {sd or '上面那段文字的槽位'} 放进第{s_no}页 hide_slots（如 \"hide_slots\": [\"{sd or '<槽位>'}\"]），"
                f"{sk or '另一个槽位'} 写完整标题（如 {json.dumps(full, ensure_ascii=False)}"
                + (f"，超过 {cap} 字就写 ≤{cap} 字短标题，完整标题写进副标题位" if cap else "")
                + "）；② 两行都要：把两个槽位都缩到一行写得下的短词，让两行不再叠印；"
                f"③ 仍重叠就运行 {_SWAP_CMD.format(s=s_no, scene=scenes.get(s_no) or '<本页 scene>')} 换版式"
            )
        items.append({
            "slide": s_no, "code": "ghosted_text",
            "msg": f"第 {s_no} 页「{_quote(a.text)}」和「{_quote(b.text)}」两段文字叠印在一起（重叠约 {round(frac * 100)}% 行高），看起来像重影/乱码",
            "fix": fix, "slots": [x for x in (sa, sb) if x],
        })
    return items


# -------------------------------------------------------------------------------------- 2. strokes through text

_LINE_GEOMS = frozenset({
    "line", "straightConnector1", "bentConnector2", "bentConnector3", "bentConnector4", "bentConnector5",
    "curvedConnector2", "curvedConnector3", "curvedConnector4", "curvedConnector5", "arc",
})


def _stroke_visible(el: ET._Element) -> bool:
    ln = el.find(f"{_P}spPr/{_A}ln")
    if ln is not None:
        if ln.find(f"{_A}noFill") is not None:
            return False
        dash = ln.find(f"{_A}prstDash")
        if dash is not None and str(dash.get("val") or "solid") != "solid":
            return False  # a dashed / dotted guide (a funnel's centre axis) reads through text, it does not cover it
        if ln.find(f"{_A}solidFill") is not None or ln.find(f"{_A}gradFill") is not None:
            return _run_opacity(ln) >= 0.4
    st = el.find(f"{_P}style/{_A}lnRef")
    return st is not None and (st.get("idx") or "0") != "0"


def _fill_none(el: ET._Element) -> bool:
    sp_pr = el.find(f"{_P}spPr")
    if sp_pr is None:
        return False
    if sp_pr.find(f"{_A}noFill") is not None:
        return True
    for tag in ("solidFill", "gradFill"):
        f = sp_pr.find(f"{_A}{tag}")
        if f is not None:
            return _run_opacity(f) < 0.15
    return False


def _fill_solid(el: ET._Element) -> bool:
    """The shape paints an opaque fill (solid / gradient / picture at >= 85% opacity, or a theme fill style)."""
    sp_pr = el.find(f"{_P}spPr")
    if sp_pr is None:
        return False
    for tag in ("solidFill", "gradFill", "blipFill", "pattFill"):
        f = sp_pr.find(f"{_A}{tag}")
        if f is not None:
            return tag == "blipFill" or _run_opacity(f) >= 0.85
    if sp_pr.find(f"{_A}noFill") is not None:
        return False
    st = el.find(f"{_P}style/{_A}fillRef")
    return st is not None and (st.get("idx") or "0") != "0"


def _flips(el: ET._Element) -> tuple[bool, bool]:
    xf = el.find(f"{_P}spPr/{_A}xfrm")
    if xf is None:
        return False, False
    return xf.get("flipH") in ("1", "true"), xf.get("flipV") in ("1", "true")


def _outline_points(el: ET._Element, geom: str, bx: Box) -> list[tuple[float, float]]:
    x, y, w, h = bx
    fh, fv = _flips(el)
    pts: list[tuple[float, float]] = []
    if geom in ("line", "straightConnector1") or geom.startswith(("bentConnector", "curvedConnector")):
        x0, x1 = (x + w, x) if fh else (x, x + w)
        y0, y1 = (y + h, y) if fv else (y, y + h)
        pts = [(x0 + (x1 - x0) * k / 60.0, y0 + (y1 - y0) * k / 60.0) for k in range(61)]
    elif geom in ("ellipse", "arc", "donut", "blockArc"):
        a0, a1 = 0.0, 360.0
        if geom == "arc":
            gd = {g.get("name"): g.get("fmla") for g in el.iter(f"{_A}gd")}

            def adj(name: str, dflt: float) -> float:
                m = re.match(r"val\s+(-?\d+)", str(gd.get(name) or ""))
                return int(m.group(1)) / 60000.0 if m else dflt

            a0, a1 = adj("adj1", 270.0), adj("adj2", 0.0)
            if a1 <= a0:
                a1 += 360.0
        n = 240
        for k in range(n + 1):
            t = math.radians(a0 + (a1 - a0) * k / n)
            px, py = x + w / 2.0 + w / 2.0 * math.cos(t), y + h / 2.0 + h / 2.0 * math.sin(t)
            if fh:
                px = 2 * (x + w / 2.0) - px
            if fv:
                py = 2 * (y + h / 2.0) - py
            pts.append((px, py))
    elif geom == "custGeom":
        for path in el.iter(f"{_A}path"):
            pw, ph = _int(path.get("w")) or 0, _int(path.get("h")) or 0
            if pw <= 0 or ph <= 0:
                continue
            prev: tuple[float, float] | None = None
            for cmd in path:
                tag = ET.QName(cmd).localname
                cps = [(_int(p.get("x")) or 0, _int(p.get("y")) or 0) for p in cmd.findall(f"{_A}pt")]
                if not cps:
                    continue
                mapped = [(x + px / pw * w, y + py / ph * h) for px, py in cps]
                if tag == "moveTo":
                    prev = mapped[-1]
                    continue
                end = mapped[-1]
                if prev is not None:
                    for k in range(1, 21):
                        pts.append((prev[0] + (end[0] - prev[0]) * k / 20.0, prev[1] + (end[1] - prev[1]) * k / 20.0))
                prev = end
    return pts


def audit_strokes_through_text(
    pkg: Package,
    *,
    contract: dict[str, Any] | None = None,
    spec: dict[str, Any] | None = None,
    render_dir: str | Path | None = None,
) -> list[dict[str, Any]]:
    """A decorative line, connector, arc or ring outline (no fill) drawn through the middle of a text's glyphs."""
    from .visual_qa import _find_rendered_slide_png

    slides = pkg.slides()
    c_slides, s_slides = _contract_slides(contract), _spec_slides(spec)
    scenes = _scenes(contract, len(slides))
    from .gate_checks import _slide_size_pt

    sw, sh = _slide_size_pt(pkg)
    items: list[dict[str, Any]] = []
    for s_no, part in enumerate(slides, start=1):
        final = _world(pkg, part)
        bodies = [b for b in text_bodies(final) if b.opacity >= 0.5]
        if not bodies:
            continue
        grad = None
        png = _find_rendered_slide_png(render_dir, s_no) if render_dir else None
        if png is not None:
            try:
                with Image.open(png) as im:
                    arr = np.asarray(im.convert("L"), dtype=np.float32) / 255.0
                gx = np.zeros_like(arr)
                gy = np.zeros_like(arr)
                gx[:, 1:] = np.abs(np.diff(arr, axis=1))
                gy[1:, :] = np.abs(np.diff(arr, axis=0))
                grad = np.maximum(gx, gy)
            except Exception:  # noqa: BLE001
                grad = None
        found: list[tuple[str, TextBody]] = []
        z_of = {id(el): i for i, (_ln, el, _bx) in enumerate(final)}
        opaque = [
            (i, bx) for i, (ln, el, bx) in enumerate(final)
            if ln in ("sp", "pic") and (ln == "pic" or (_fill_solid(el) and not _fill_none(el)))
        ]
        for ln, el, bx in final:
            if ln not in ("sp", "cxnSp"):
                continue
            geom = _geom(el)
            if ln == "sp" and text_body(el, bx) is not None:
                continue
            line_like = ln == "cxnSp" or geom in _LINE_GEOMS
            ring_like = geom in ("ellipse", "custGeom", "arc", "blockArc") and _fill_none(el)
            if not (line_like or ring_like) or not _stroke_visible(el):
                continue
            if max(bx[2], bx[3]) < 40.0:
                continue
            z_s = z_of.get(id(el), -1)
            pts = _outline_points(el, "line" if ln == "cxnSp" and geom not in _LINE_GEOMS else geom, bx)
            if len(pts) < 2:
                continue
            for tb in bodies:
                if tb.el is el or tb.block is None:
                    continue
                if ring_like and not line_like and bx[2] < 1.5 * tb.block[2]:
                    continue  # a small outline (an icon frame, a panel edge) is the text's own decoration
                z_t = z_of.get(id(tb.el), -1)
                for ink, pt in tb.lines:
                    inner = (ink[0] + 0.5 * pt, ink[1] + 0.22 * ink[3], ink[2] - 1.0 * pt, ink[3] * 0.56)
                    if inner[2] <= 0:
                        continue
                    inside = [
                        p for p in pts
                        if inner[0] <= p[0] <= inner[0] + inner[2] and inner[1] <= p[1] <= inner[1] + inner[3]
                    ]
                    if len(inside) < 2:
                        continue
                    # a line drawn along the text (an underline that sits inside the box) is no crossing unless
                    # it really runs through the glyph band; an outline that only grazes a corner is ignored
                    span = max(p[0] for p in inside) - min(p[0] for p in inside)
                    if span < min(2.0 * pt, 0.3 * inner[2]) and (max(p[1] for p in inside) - min(p[1] for p in inside)) < 0.4 * inner[3]:
                        continue
                    if z_t > z_s and any(
                        z_s < zi < z_t and _inside((inner[0], inner[1], inner[2], inner[3]), ob, 1.0) for zi, ob in opaque
                    ):
                        continue  # an opaque label / card between the line and the text hides the line there
                    if z_t > z_s and all(
                        any(
                            z_s < zi < z_t and ob[0] + 1.0 <= p[0] <= ob[0] + ob[2] - 1.0
                            and ob[1] + 1.0 <= p[1] <= ob[1] + ob[3] - 1.0
                            for zi, ob in opaque
                        )
                        for p in inside
                    ):
                        continue  # every crossing point lies under an opaque shape (a ball, a badge) below the text
                    if grad is not None and not _stroke_drawn(grad, pts, ink, (sw, sh)):
                        continue
                    found.append((_shape_name(el) or geom, tb))
                    break
                else:
                    continue
                break
        seen: set[int] = set()
        for shp, tb in found:
            if id(tb.el) in seen:
                continue
            seen.add(id(tb.el))
            sid = _slot_id(c_slides.get(s_no), s_slides.get(s_no), tb)
            swap = _SWAP_CMD.format(s=s_no, scene=scenes.get(s_no) or "<本页 scene>")
            if tb.name == _HEADLINE:
                fix = (
                    f"去掉 rewrite_spec 第{s_no}页的 \"headline\"（引擎放的结论条落在装饰线上），结论写进本页的标题/导语槽位；"
                    f"没有合适槽位就运行 {swap} 换版式"
                )
            else:
                fix = (
                    f"① 把 {sid or '这段文字的槽位'} 缩短成一行、让它落在装饰线之外的那一侧（或放进第{s_no}页 hide_slots）；"
                    f"② 运行 {swap} 换没有这条装饰线压字的版式"
                )
            items.append({
                "slide": s_no, "code": "shape_crosses_text",
                "msg": f"第 {s_no} 页装饰线/弧线（{shp}）穿过文字「{_quote(tb.text)}」，文字被压住读不清",
                "fix": fix, "slot": sid,
            })
    return items


def _stroke_drawn(grad: np.ndarray, pts: list[tuple[float, float]], ink: Box, slide_pt: tuple[float, float]) -> bool:
    """The outline is visible in the render near the text (outside the glyph box): edges along the path there."""
    h, w = grad.shape
    sx, sy = w / slide_pt[0], h / slide_pt[1]
    pad = 3.0 * max(4.0, ink[3])
    near = [
        p for p in pts
        if (ink[0] - pad <= p[0] <= ink[0] + ink[2] + pad and ink[1] - pad <= p[1] <= ink[1] + ink[3] + pad)
        and not (ink[0] - 2 <= p[0] <= ink[0] + ink[2] + 2 and ink[1] - 2 <= p[1] <= ink[1] + ink[3] + 2)
    ]
    if len(near) < 3:
        return True  # no free stretch of the path beside the text: trust the package
    hit = 0
    for px, py in near:
        xi, yi = int(round(px * sx)), int(round(py * sy))
        if 2 <= xi < w - 2 and 2 <= yi < h - 2 and float(grad[yi - 2: yi + 3, xi - 2: xi + 3].max()) >= 0.05:
            hit += 1
    return hit >= 0.4 * len(near)


# ------------------------------------------------------------------------------------------ 3. half-empty cards


def card_void_candidates(
    final: list[tuple[str, ET._Element, Box]],
    occ: Any,
    panels: list[Box],
    slide_pt: tuple[float, float],
    *,
    s_no: int,
    c_slide: dict[str, Any] | None = None,
    spec_slide: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Cards whose content (estimated text glyphs, pictures, charts, icons) leaves >= 40% of the card's height blank
    in one band that the render confirms empty (thin lines crossing it allowed). Two such cards on one page, or one
    whose blank band is >= 5% of the slide, make one ``empty_area`` candidate."""
    sw, sh = slide_pt
    slide_area = sw * sh
    bodies = text_bodies(final)
    voids: list[tuple[Box, float, float, list[str]]] = []
    empties: list[Box] = []  # cards with nothing in them at all
    filled_cards: list[Box] = []
    for card in panels:
        inner = (card[0] + 4.0, card[1] + 4.0, card[2] - 8.0, card[3] - 8.0)
        content: list[Box] = []
        slots: list[str] = []
        for tb in bodies:
            cx, cy = tb.box[0] + tb.box[2] / 2.0, tb.box[1] + tb.box[3] / 2.0
            if not (card[0] <= cx <= card[0] + card[2] and card[1] <= cy <= card[1] + card[3]) or tb.block is None:
                continue
            content.append(tb.block)
            sid = _slot_id(c_slide, spec_slide, tb)
            if sid:
                slots.append(sid)
        if not content:
            # nothing drawn inside the card at all (its slots and header art hidden): empty, whatever a busy backdrop
            # shows through it in the render (r3_waste P4/P5: light streaks over the fourth card)
            bare = not any(_inside(bx, card, 3.0) and bx != card for _ln, _el, bx in final)
            if bare or (not any(
                _inside(bx, card, 3.0) and bx != card and max(bx[2], bx[3]) >= 0.25 * min(card[2], card[3])
                for ln, el, bx in final if ln in ("pic", "graphicFrame")
            ) and _render_blank(occ, (inner[0] + 4.0, inner[1] + 4.0, inner[2] - 8.0, inner[3] - 8.0))):
                empties.append(card)
            continue
        filled_cards.append(card)
        for ln, el, bx in final:
            if bx == card or ln not in ("sp", "pic", "graphicFrame", "cxnSp"):
                continue
            if ln == "sp" and text_body(el, bx) is not None:
                continue
            if bx[2] * bx[3] >= 0.8 * card[2] * card[3] or not _inside(bx, card, 3.0):
                continue
            if max(bx[2], bx[3]) < 6.0:
                continue
            content.append(bx)
        # clip the card to what is visible: an opaque band drawn later across the card's foot (a wave, a floor) ends it
        top, bot = inner[1], inner[1] + inner[3]
        ys = sorted((max(top, b[1]), min(bot, b[1] + b[3])) for b in content if b[1] + b[3] > top and b[1] < bot)
        if not ys:
            continue
        gaps = [(top, ys[0][0])]
        cur = ys[0][1]
        for y0, y1 in ys[1:]:
            if y0 > cur:
                gaps.append((cur, y0))
            cur = max(cur, y1)
        gaps.append((cur, bot))
        g0, g1 = max(gaps, key=lambda g: g[1] - g[0])
        band_h = g1 - g0
        if band_h < 0.40 * inner[3] or band_h < 40.0:
            continue
        band = (inner[0] + 4.0, g0 + 4.0, inner[2] - 8.0, band_h - 8.0)
        if not _render_blank(occ, band):
            continue
        voids.append((card, band_h / inner[3], band[2] * band[3] / slide_area, slots))
    # an empty card in a row of filled ones (same size, same row or column): the filler hid its slots
    empty_rows = [
        e for e in empties
        if any(
            abs(f[2] - e[2]) <= 0.15 * e[2] and abs(f[3] - e[3]) <= 0.15 * e[3]
            and (abs(f[1] - e[1]) <= 15.0 or abs(f[0] - e[0]) <= 15.0)
            for f in filled_cards
        )
    ]
    out: list[dict[str, Any]] = []
    if empty_rows:
        row = sorted(filled_cards + empty_rows, key=lambda b: (round(b[1] / 40.0), b[0]))
        nos = [row.index(e) + 1 for e in empty_rows]
        hidden = _slots_in(c_slide, spec_slide, empty_rows)
        caps = [f"{s}（≤{_slot_cap(spec_slide, s)}字）" if _slot_cap(spec_slide, s) else s for s in hidden]
        out.append({
            "kind": "card", "frac": 1.0, "hole": empty_rows[0], "panel": empty_rows[0],
            "area": sum(e[2] * e[3] for e in empty_rows) / slide_area,
            "msg": f"{len(row)} 张卡片里第 {'、'.join(map(str, nos))} 张完全空着（卡片还在，字被隐藏了）",
            "fix": (
                f"第{s_no}页第 {'、'.join(map(str, nos))} 张卡片要么写满（"
                + (f"槽位 {'、'.join(caps[:4])} 移出 hide_slots 并写上一条要点" if caps else "给卡片里的标题/正文槽写一条要点")
                + f"）；要点只有 {len(filled_cards)} 条就按下面的 swap-slide 换卡片数等于要点数的版式。不要只藏文字留空卡片"
            ),
        })
    if not voids:
        return out
    big = [v for v in voids if v[2] >= 0.05]
    if len(voids) < 2 and not big:
        return out
    card, frac, area, _sl = max(voids, key=lambda v: v[2])
    slots = list(dict.fromkeys(s for v in voids for s in v[3]))
    caps = [f"{s}（≤{_slot_cap(spec_slide, s)}字）" for s in slots if _slot_cap(spec_slide, s)]
    n = len(voids)
    return out + [{
        "kind": "card", "frac": frac, "hole": card, "panel": card, "area": sum(v[2] for v in voids),
        "msg": f"{n} 张卡片只写满了一部分，每张约 {round(frac * 100)}% 的高度空着（最大的在 {[round(v) for v in card]} pt）",
        "fix": (
            f"把卡片正文写足：第{s_no}页卡片里的槽位 " + ("、".join(caps[:6]) if caps else "、".join(slots[:6]) or "各卡片正文槽")
            + " 每张写 2-3 句、接近字数上限（数据、做法、结果各一句）"
        ),
    }]


def _render_blank(occ: Any, band: Box) -> bool:
    """The render shows ``band`` blank: under 12% occupied cells once thin lines across it (a wave edge, a divider,
    rows >= 60% busy) are set aside, and such lines fill at most a quarter of its rows."""
    r0, c0, r1, c1 = occ.cells(band)
    if r1 - r0 < 2 or c1 - c0 < 2:
        return False
    raw = occ.raw[r0:r1, c0:c1]
    rows_busy = raw.mean(axis=1)
    filled = float(raw[rows_busy < 0.6].mean()) if (rows_busy < 0.6).any() else 1.0
    busy_rows = float((rows_busy >= 0.6).mean())
    return filled <= 0.12 and busy_rows <= 0.25


def _slots_in(c_slide: dict[str, Any] | None, spec_slide: dict[str, Any] | None, cards: list[Box]) -> list[str]:
    """Contract slots inside the cards that the spec hides or leaves empty."""
    hidden = {str(x) for x in ((spec_slide or {}).get("hide_slots") or [])} if isinstance(spec_slide, dict) else set()
    written = ((spec_slide or {}).get("slots") or {}) if isinstance(spec_slide, dict) else {}
    out: list[str] = []
    for sl in (c_slide or {}).get("slots") or [] if isinstance(c_slide, dict) else []:
        b = sl.get("box_pt") if isinstance(sl, dict) else None
        if not isinstance(b, (list, tuple)) or len(b) != 4:
            continue
        cx, cy = b[0] + b[2] / 2.0, b[1] + b[3] / 2.0
        if not any(c[0] <= cx <= c[0] + c[2] and c[1] <= cy <= c[1] + c[3] for c in cards):
            continue
        sid = str(sl.get("slot_id") or "")
        val = written.get(sid)
        if sid and (sid in hidden or val in (None, "") or (isinstance(val, dict) and (val.get("hide") or not val.get("t")))):
            out.append(sid)
    return out


_TOC_ROLES = frozenset({"toc_item", "section_num"})


def audit_toc_density(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """A TOC whose entries (with their row cards) fill under 55% of the height below the TOC heading: the list sits
    in one part of the page and the rest is blank (empty-area checks skip structural pages)."""
    from .gate_checks import _fill_visible, _slide_size_pt

    slides = pkg.slides()
    scenes = _scenes(contract, len(slides))
    c_slides = _contract_slides(contract)
    sw, sh = _slide_size_pt(pkg)
    items: list[dict[str, Any]] = []
    for s_no, part in enumerate(slides, start=1):
        if scenes.get(s_no) != "toc":
            continue
        final = _world(pkg, part)
        bodies = text_bodies(final)
        entries: list[TextBody] = []
        for tb in bodies:
            sl = _slot_of(c_slides.get(s_no), tb.name, tb.box)
            role = str(sl.get("role_hint") or "") if sl else ""
            if role in _TOC_ROLES or re.search(r"toc_(item|badg|num)", tb.name):
                entries.append(tb)
        if len(entries) < 2:
            continue
        if _toc_as_designed(c_slides.get(s_no), entries):
            # every entry sits where the template drew it and none was dropped or cloned: the spacing is the
            # designer's (45-智星鸿运 P2: three rows over the upper two thirds), not a fill fault (r8_coffee S02)
            continue
        boxes = [tb.block for tb in entries if tb.block is not None]
        for ln, el, bx in final:
            if ln != "sp" or bx[2] * bx[3] > 0.25 * sw * sh or not _fill_visible(el):
                continue
            if any(bx[0] <= b[0] + b[2] / 2.0 <= bx[0] + bx[2] and bx[1] <= b[1] + b[3] / 2.0 <= bx[1] + bx[3] for b in boxes):
                boxes.append(bx)
        top = min(b[1] for b in boxes)
        bot = max(b[1] + b[3] for b in boxes)
        heads = [
            tb.box[1] + tb.box[3] for tb in bodies
            if tb not in entries and tb.box[1] + tb.box[3] <= top + 2.0 and (
                tb.box[1] + tb.box[3] / 2.0 <= 0.3 * sh
                # a 目录 / CONTENTS heading set low on the page (a photo band above it) still heads the list
                or re.search(r"目\s*录|contents|catalog|agenda", tb.text, re.IGNORECASE)
            )
        ]
        region_top = max(heads) if heads else 0.0
        # a large element beside the list (a "目录" medallion, a photo) fills the page too
        for ln, el, bx in final:
            if ln not in ("sp", "pic") or not (0.02 * sw * sh <= bx[2] * bx[3] <= 0.6 * sw * sh) or bx[2] >= 0.9 * sw:
                continue
            # (a medallion behind the heading that reaches well down into the list region fills its upper part)
            if bx[1] + bx[3] <= region_top + 0.25 * bx[3] or (ln == "sp" and not _fill_visible(el) and text_body(el, bx) is None):
                continue
            top, bot = min(top, max(bx[1], region_top)), max(bot, min(bx[1] + bx[3], sh))
        # a full-width band along the bottom (a wave, a floor strip) ends the usable region: nothing goes on it
        floor = min(
            [bx[1] for ln, el, bx in final
             if ln in ("sp", "pic") and bx[2] >= 0.85 * sw and bx[1] + bx[3] >= 0.95 * sh and bx[1] >= bot - 2.0
             and bx[1] > region_top and (ln == "pic" or _fill_visible(el))] or [sh]
        )
        region = floor - region_top
        share = (bot - top) / region if region > 0 else 1.0
        if share >= 0.55:
            continue
        below, above = floor - bot, top - region_top
        where = "下方" if below >= above else "上方"
        items.append({
            "slide": s_no, "code": "toc_sparse",
            "msg": f"第 {s_no} 页目录 {len([e for e in entries if len(_norm(e.text)) > 2])} 项只占目录标题下方 {round(share * 100)}% 的高度，"
            f"{where}大块空着（{round(max(below, above))}pt）",
            "fix": (
                f"运行 {_SWAP_CMD.format(s=s_no, scene='toc')} 换一张目录项排得满的目录页；"
                "或在大纲把内容多的一章拆成两章，让目录项数和模板的目录位一致，重新 assemble"
            ),
            "share": round(share, 2),
        })
    return items


# ------------------------------------------------------------------------------------ 4/5. headers and nav vs TOC


def _toc_names(pkg: Package, contract: dict[str, Any] | None, spec: dict[str, Any] | None) -> list[str]:
    """Chapter names as the TOC page shows them (spec toc slots, else the contract chapters)."""
    chapters = _chapters(contract)
    plan = (contract or {}).get("chapter_plan") if isinstance(contract, dict) else None
    s_slides = _spec_slides(spec)
    shown: list[str] = []
    if isinstance(plan, list) and plan:
        for ent in plan:
            if not isinstance(ent, dict):
                continue
            toc_s, sid = _int(ent.get("toc_slide")), ent.get("toc_slot_id")
            val = ((s_slides.get(toc_s) or {}).get("slots") or {}).get(sid) if toc_s and sid else None
            if isinstance(val, dict):
                val = val.get("t")
            shown.append(str(val).strip() if isinstance(val, str) and val.strip() else "")
    if len(shown) == len(chapters) and all(shown):
        return shown
    return chapters


def _nav_tabs(
    final: list[tuple[str, ET._Element, Box]], c_slide: dict[str, Any] | None
) -> list[tuple[TextBody, Box]]:
    """The page's nav-bar tabs (contract role nav_tab), in reading order."""
    if not isinstance(c_slide, dict):
        return []
    tabs: list[tuple[TextBody, Box]] = []
    for ln, el, bx in final:
        if ln != "sp":
            continue
        sl = _slot_of(c_slide, _shape_name(el), bx)
        if sl is None or sl.get("role_hint") != "nav_tab":
            continue
        tb = text_body(el, bx)
        if tb is not None:
            tabs.append((tb, bx))
    if len(tabs) < 2:
        return []
    vertical = (max(b[1] for _t, b in tabs) - min(b[1] for _t, b in tabs)) > (
        max(b[0] for _t, b in tabs) - min(b[0] for _t, b in tabs)
    )
    tabs.sort(key=lambda t: (t[1][1], t[1][0]) if vertical else (t[1][0], t[1][1]))
    return tabs


def _active_tab(final: list[tuple[str, ET._Element, Box]], tabs: list[tuple[TextBody, Box]]) -> int | None:
    """Index of the highlighted tab: the only one sitting on its own filled shape, or the only one whose text colour
    differs from all its siblings. None when no tab stands out."""
    from .gate_checks import _fill_visible

    marks: list[int] = []
    for i, (tb, bx) in enumerate(tabs):
        cx, cy = bx[0] + bx[2] / 2.0, bx[1] + bx[3] / 2.0
        for ln, el, sbx in final:
            if ln != "sp" or el is tb.el or text_body(el, sbx) is not None or not _fill_visible(el):
                continue
            if not (sbx[0] <= cx <= sbx[0] + sbx[2] and sbx[1] <= cy <= sbx[1] + sbx[3]):
                continue
            if sbx[2] * sbx[3] > 4.0 * bx[2] * bx[3]:
                continue  # the nav panel behind every tab
            if sum(
                1 for _t, ob in tabs
                if sbx[0] <= ob[0] + ob[2] / 2.0 <= sbx[0] + sbx[2] and sbx[1] <= ob[1] + ob[3] / 2.0 <= sbx[1] + sbx[3]
            ) == 1:
                marks.append(i)
                break
    if len(set(marks)) == 1:
        return marks[0]
    if len(tabs) >= 3:
        cols = [tb.colour for tb, _b in tabs]
        odd = [i for i, c in enumerate(cols) if cols.count(c) == 1]
        if len(odd) == 1 and len(set(cols)) == 2:
            return odd[0]
    return None


_TITLE_ROLES = frozenset({"slide_title", "title"})


def _title_slot_kind(c_slide: dict[str, Any] | None, spec_slide: dict[str, Any] | None, tb: TextBody) -> str:
    """'routed' when the text is title_route's short title (the spec wrote a sentence far longer than the title slot's
    cap there, or other text than the slide shows); 'title' for any other page-title slot; '' for labels."""
    sl = _slot_of(c_slide, tb.name, tb.box)
    sid = str(sl.get("slot_id") or "") if sl else ""
    role = str(sl.get("role_hint") or "") if sl else ""
    plan = (spec_slide or {}).get("_title_plan") if isinstance(spec_slide, dict) else None
    is_title_slot = bool(sid) and isinstance(plan, dict) and str(plan.get("title_slot") or "") == sid
    if role not in _TITLE_ROLES and not is_title_slot:
        return ""
    val = ((spec_slide or {}).get("slots") or {}).get(sid) if sid and isinstance(spec_slide, dict) else None
    if isinstance(val, dict):
        val = val.get("t", val.get("text"))
    if isinstance(val, str) and val.strip():
        units = sum(1.0 if ord(ch) > 0x2E7F else 0.5 for ch in val if not ch.isspace())
        cap = _int((plan or {}).get("title_cap")) if is_title_slot else None
        if (cap and units > cap * 1.3 + 1.0) or _norm(val) != _norm(tb.text):
            return "routed"
    return "title"


def audit_headers_and_nav(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """Header chapter labels and nav bars measured against the TOC.

    - ``header_not_in_toc``: the header position that names the chapter on most content pages holds, on some page,
      a label that is no TOC chapter or another chapter than the page's own.
    - ``nav_toc_mismatch``: nav tab k does not name TOC chapter k (an in-order abbreviation counts as the name).
    - ``nav_active_mismatch``: the highlighted tab is not the tab of the page's chapter."""
    if not isinstance(contract, dict):
        return []
    names = _toc_names(pkg, contract, spec)
    if len(names) < 2:
        return []
    slides = pkg.slides()
    scenes = _scenes(contract, len(slides))
    if not any(sc == "toc" for sc in scenes.values()):
        return []
    by_slide = _by_slide(contract, spec)
    c_slides, s_slides = _contract_slides(contract), _spec_slides(spec)
    from .gate_checks import _slide_size_pt

    sw, sh = _slide_size_pt(pkg)
    items: list[dict[str, Any]] = []

    # --- header chapter labels: the text at the same header spot on most content pages is a TOC chapter name
    spots: dict[tuple[int, int], list[tuple[int, TextBody, int | None]]] = {}
    nav_pages: dict[int, list[tuple[TextBody, Box]]] = {}
    finals: dict[int, list[tuple[str, ET._Element, Box]]] = {}
    for s_no, part in enumerate(slides, start=1):
        if scenes.get(s_no, "") in _TRANSITION:
            continue
        final = _world(pkg, part)
        finals[s_no] = final
        tabs = _nav_tabs(final, c_slides.get(s_no))
        if tabs:
            nav_pages[s_no] = tabs
        tab_els = {id(t.el) for t, _b in tabs}
        for tb in text_bodies(final):
            if id(tb.el) in tab_els or tb.box[1] + tb.box[3] / 2.0 > 0.22 * sh or tb.name == _HEADLINE:
                continue
            if len(_norm(tb.text)) < 2 or len(_norm(tb.text)) > 12:
                continue
            kind = _title_slot_kind(c_slides.get(s_no), s_slides.get(s_no), tb)
            if kind == "routed":
                continue  # title_route put the chapter name there as a short title: the page's title, no label
            key = (int(round(tb.box[0] / 24.0)), int(round(tb.box[1] / 24.0)))
            match = next((k for k, n in enumerate(names, start=1) if _same_label(tb.text, n)), None)
            spots.setdefault(key, []).append((s_no, tb, match, kind == "title"))
    for key, ents in spots.items():
        pages = {e[0] for e in ents}
        matched = [e for e in ents if e[2] is not None]
        # A page-title slot is a chapter label only when the filler wrote chapter names there on nearly every page
        # (>= 80%); otherwise its short titles ("痛点明确") are titles, whatever a few pages hold.
        share = 0.8 if any(e[3] for e in ents) else 0.6
        need = max(2, min(math.ceil(share * len(ents)), len(ents) - 1))  # a short deck may still have one odd page
        if len(pages) < 3 or len(matched) < need:
            continue
        ents = [e[:3] for e in ents]
        for s_no, tb, k_match in ents:
            want = by_slide.get(s_no)
            if k_match is not None and (want is None or k_match == want):
                continue
            sid = _slot_id(c_slides.get(s_no), s_slides.get(s_no), tb)
            right = names[want - 1] if want and 1 <= want <= len(names) else None
            what = "不是目录里的章名" if k_match is None else f"是第 {k_match} 章的章名"
            fix = (
                (f"把第{s_no}页 slots.{sid} 写成 {json.dumps(right, ensure_ascii=False)}（本页属第 {want} 章，页眉章节标签要和目录一致）"
                 if right and sid else
                 f"把第{s_no}页页眉的章节标签改成本页所属章在目录里的写法")
                + (f"；如果「{_quote(tb.text, 12)}」本来就该是单独一章，就在大纲 chapters 里加这一章、这页的 chapter 改成它，再重新 assemble"
                   if k_match is None else
                   f"；如果这页其实属于第 {k_match} 章，就把大纲这页的 chapter 改成 {k_match}")
            )
            items.append({
                "slide": s_no, "code": "header_not_in_toc",
                "msg": f"第 {s_no} 页页眉章节标签「{_quote(tb.text, 12)}」{what}"
                + (f"，本页属第 {want} 章「{right}」" if right else "") + f"（目录：{'／'.join(names)}）",
                "fix": fix, "slot": sid,
            })

    # --- nav bars: names and the highlighted tab
    name_reported = False
    for s_no, tabs in sorted(nav_pages.items()):
        if len(tabs) < len(names):
            continue
        sel = tabs[: len(names)]
        if not name_reported:
            wrong = [(k, tb) for k, (tb, _b) in enumerate(sel, start=1) if not _same_label(tb.text, names[k - 1])]
            if wrong:
                name_reported = True
                pages = sorted(nav_pages)
                c_sl = c_slides.get(s_no)
                pairs = []
                for k, tb in wrong[:6]:
                    sid = _slot_id(c_sl, s_slides.get(s_no), tb)
                    pairs.append(f"slots.{sid or '<第' + str(k) + '个导航槽>'} 写 {json.dumps(names[k - 1], ensure_ascii=False)}")
                items.append({
                    "slide": s_no, "code": "nav_toc_mismatch",
                    "msg": "导航栏的章节名和目录不一致：" + "；".join(
                        f"第 {k} 项「{_quote(tb.text, 10)}」≠ 目录「{names[k - 1]}」" for k, tb in wrong[:6]
                    ) + f"（有导航栏的页：{'、'.join(map(str, pages[:12]))}）",
                    "fix": (
                        f"在 rewrite_spec 把每页导航槽写成目录章名（第{s_no}页：" + "；".join(pairs)
                        + "，其余页同一位置照此写，可放进 sync_groups 写一次）；导航框放不下就把目录和导航统一改成同一个短写法"
                        "（目录槽和导航槽写同样的字）"
                    ),
                })
        want = by_slide.get(s_no)
        if not want or want > len(sel):
            continue
        act = _active_tab(finals[s_no], sel)
        if act is None or act + 1 == want:
            continue
        items.append({
            "slide": s_no, "code": "nav_active_mismatch",
            "msg": f"第 {s_no} 页导航栏高亮的是第 {act + 1} 项「{_quote(sel[act][0].text, 10)}」，但本页属第 {want} 章「{names[want - 1]}」",
            "fix": (
                f"导航高亮要跟本页所属章走：第{s_no}页应高亮第 {want} 项。重新运行 rewrite（引擎按大纲每页的 chapter 移动导航高亮）；"
                f"如果这页其实属于第 {act + 1} 章，就把大纲这页的 chapter 改成 {act + 1} 再重跑；"
                f"仍不对就运行 {_SWAP_CMD.format(s=s_no, scene=scenes.get(s_no) or '<本页 scene>')} 换没有导航栏的版式"
            ),
            "active": act + 1, "expected": want,
        })
    return items


# ------------------------------------------------------------------------------------------- 6. template emblem

_LOGO_NAME_RE = re.compile(r"logo|emblem|seal|crest|badge|校徽|院徽|徽标|标志|校标", re.IGNORECASE)
_LOGO_ROLES = frozenset({"brand_or_badge", "logo", "emblem", "school_logo", "badge"})


def _seal_clusters(final: list[tuple[str, ET._Element, Box]], slide_pt: tuple[float, float]) -> list[Box]:
    """Vector seals: a round shape (30-220 pt) with >= 8 small glyph shapes whose centres ring its centre."""
    out: list[Box] = []
    rounds = [
        bx for ln, el, bx in final
        if ln == "sp" and _geom(el) in ("ellipse", "custGeom", "donut", "flowChartConnector")
        and 30.0 <= bx[2] <= 220.0 and 0.85 <= bx[2] / max(1.0, bx[3]) <= 1.18
    ]
    # glyph shapes only: dial ticks (lines, hair-thin bars) ringing a HUD gauge are no seal lettering
    smalls = [
        bx for ln, el, bx in final
        if ln == "sp" and max(bx[2], bx[3]) <= 30.0 and min(bx[2], bx[3]) >= 1.0
        and _geom(el) not in ("line", "straightConnector1") and text_body(el, bx) is None
    ]
    for rb in rounds:
        if any(_inside(rb, o, 1.0) and o != rb for o in out):
            continue
        cx, cy, r = rb[0] + rb[2] / 2.0, rb[1] + rb[3] / 2.0, rb[2] / 2.0
        near: list[tuple[float, float]] = []  # (distance / r, angle) of small shapes around the centre
        for sb in smalls:
            if max(sb[2], sb[3]) > 0.25 * rb[2]:
                continue
            d = math.hypot(sb[0] + sb[2] / 2.0 - cx, sb[1] + sb[3] / 2.0 - cy) / max(1.0, r)
            if d <= 1.4:
                near.append((d, math.atan2(sb[1] + sb[3] / 2.0 - cy, sb[0] + sb[2] / 2.0 - cx)))
        if len(near) < 8:
            continue
        # seal lettering sits on one radius (spread <= 10%); an icon's parts scatter from the centre outwards
        med = float(np.median([d for d, _a in near]))
        ring = [a for d, a in near if abs(d - med) <= 0.1 * max(med, 0.5)]
        octants = {int(((a + math.pi) / (2 * math.pi)) * 8) % 8 for a in ring}
        if med >= 0.55 and len(ring) >= 8 and len(ring) >= 0.7 * len(near) and len(octants) >= 5:
            out = [o for o in out if not _inside(o, rb, 1.0)]
            out.append(rb)
    return out


def audit_template_emblem(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """The template's own seal / logo still on the cover, TOC or closing. ``"emblem": "keep"`` (the user's own
    template logo) skips the check; with ``"hide"`` or a path the deck is still checked, so a seal the rewriter could
    not remove is reported instead of trusted."""
    emb_mode = str(spec.get("emblem") or "").strip() if isinstance(spec, dict) else ""
    if emb_mode.lower() == "keep":
        return []
    if isinstance(contract, dict) and contract.get("custom_user_template"):
        # The user's own template: its logo is the user's (the rewriter leaves it alone too, whatever "emblem" says).
        return []
    slides = pkg.slides()
    scenes = _scenes(contract, len(slides))
    c_slides, s_slides = _contract_slides(contract), _spec_slides(spec)
    from .gate_checks import _slide_size_pt

    sw, sh = _slide_size_pt(pkg)
    pages: list[tuple[int, str, str]] = []
    for s_no, part in enumerate(slides, start=1):
        scene = scenes.get(s_no, "")
        if scene not in ("cover", "toc", "closing"):
            continue
        final = _world(pkg, part)
        kinds: list[str] = []
        if _seal_clusters(final, (sw, sh)):
            kinds.append("矢量校徽/印章")
        c_sl = c_slides.get(s_no) or {}
        s_pics = (s_slides.get(s_no) or {}).get("pics") or {}
        for ln, el, bx in final:
            if ln != "pic" or "UserEmblem" in _shape_name(el):
                continue
            if not (0.002 * sw * sh <= bx[2] * bx[3] <= 0.08 * sw * sh) or not 0.7 <= bx[2] / max(1.0, bx[3]) <= 1.4:
                continue
            role, idx = "", None
            for rp in c_sl.get("replaceable_pics") or []:
                b = rp.get("box_pt") or []
                if len(b) == 4 and _overlap(bx, tuple(b))[0] * _overlap(bx, tuple(b))[1] >= 0.6 * bx[2] * bx[3]:
                    role, idx = str(rp.get("role") or ""), rp.get("pic_idx")
                    break
            filled = idx is not None and isinstance(s_pics, dict) and isinstance(s_pics.get(str(idx)), dict) and (
                s_pics.get(str(idx)) or {}
            ).get("src")
            if filled:
                continue
            if role in _LOGO_ROLES or _LOGO_NAME_RE.search(_shape_name(el)):
                kinds.append(f"模板 logo 图片（{_shape_name(el) or role}）")
        if kinds:
            pages.append((s_no, scene, "、".join(dict.fromkeys(kinds))))
    if not pages:
        return []
    names = {"cover": "封面", "toc": "目录", "closing": "封底"}
    where = "、".join(f"第 {s} 页{names.get(sc, sc)}" for s, sc, _k in pages)
    return [{
        "slide": s_no, "code": "template_emblem_kept",
        "msg": f"第 {s_no} 页{names.get(sc, sc)}还留着模板自带的{k}，和本稿学校/单位对不上（{where}）",
        "fix": (
            (
                f"rewrite_spec 顶层已写 \"emblem\": {json.dumps(emb_mode, ensure_ascii=False)}，但引擎没能去掉第 {s_no} 页这枚标志："
                f"把它所在的图位写进第 {s_no} 页 hide_pics（矢量印章就把它旁边的印章文字槽放进 hide_slots），"
                f"或 swap-slide --slide {s_no} --scene {sc} 换一页"
            ) if emb_mode else (
                "在 rewrite_spec 顶层写 \"emblem\": \"<用户校徽/单位标志图片路径>\"（引擎把模板标志换成它）；"
                "没有校徽就写 \"emblem\": \"hide\"（引擎隐藏模板标志）。不要保留别的学校的校徽"
                "（用户自己的模板、标志就是用户单位的，写 \"emblem\": \"keep\"）"
            )
        ),
        "pages": [p[0] for p in pages],
    } for s_no, sc, k in pages]


# ------------------------------------------------------------------------------------- 7. borrowed page style


def _render_style(png: Path) -> dict[str, float] | None:
    try:
        with Image.open(png) as im:
            rgb = np.asarray(im.convert("RGB").resize((160, 90), Image.Resampling.BILINEAR), dtype=np.float32) / 255.0
    except Exception:  # noqa: BLE001
        return None
    mx, mn = rgb.max(axis=2), rgb.min(axis=2)
    lum = 0.2126 * rgb[..., 0] + 0.7152 * rgb[..., 1] + 0.0722 * rgb[..., 2]
    sat = np.where(mx > 1e-6, (mx - mn) / np.maximum(mx, 1e-6), 0.0)
    # hue of saturated pixels
    r, g, b = rgb[..., 0], rgb[..., 1], rgb[..., 2]
    hue = np.zeros_like(mx)
    d = np.maximum(mx - mn, 1e-6)
    hue = np.where(mx == r, ((g - b) / d) % 6.0, hue)
    hue = np.where(mx == g, (b - r) / d + 2.0, hue)
    hue = np.where(mx == b, (r - g) / d + 4.0, hue)
    hue = hue * 60.0
    m = (sat >= 0.35) & (mx >= 0.25)
    hist = np.zeros(12)
    if m.any():
        for hv in hue[m].ravel():
            hist[int(hv // 30.0) % 12] += 1
        hist /= hist.sum()
    border = np.concatenate([lum[:6].ravel(), lum[-6:].ravel(), lum[:, :8].ravel(), lum[:, -8:].ravel()])
    return {"lum": float(np.median(border)), "sat_share": float(m.mean()), "hist": hist.tolist()}


def _slide_fonts(pkg: Package, part: str) -> set[str]:
    out: set[str] = set()
    for el in pkg.xml(part).iter(f"{_A}latin", f"{_A}ea"):
        tf = str(el.get("typeface") or "")
        if tf and not tf.startswith("+"):
            out.add(tf)
    return out


def audit_donor_pages(
    pkg: Package, *, contract: dict[str, Any] | None = None, render_dir: str | Path | None = None
) -> list[dict[str, Any]]:
    """Pages borrowed from another template whose colours, background brightness or fonts differ from the anchor
    template's pages (``slide_scenes[*].deck_name`` vs ``anchor_deck.name``)."""
    from .visual_qa import _find_rendered_slide_png

    if not isinstance(contract, dict) or render_dir is None:
        return []
    anchor = str(((contract.get("anchor_deck") or {}) if isinstance(contract.get("anchor_deck"), dict) else {}).get("name") or "")
    ents = [e for e in contract.get("slide_scenes") or [] if isinstance(e, dict) and _int(e.get("slide"))]
    if not anchor or not ents:
        return []
    decks = {int(e["slide"]): str(e.get("deck_name") or anchor) for e in ents}
    donors = [s for s, d in decks.items() if d and d != anchor]
    natives = [s for s, d in decks.items() if d == anchor]
    if not donors or len(natives) < 2:
        return []
    slides = pkg.slides()
    styles: dict[int, dict[str, float]] = {}
    for s in natives + donors:
        png = _find_rendered_slide_png(render_dir, s)
        st = _render_style(png) if png is not None else None
        if st is not None:
            styles[s] = st
    nat = [styles[s] for s in natives if s in styles]
    if len(nat) < 2:
        return []
    nat_hist = np.mean([np.asarray(st["hist"]) for st in nat], axis=0)
    nat_lum = float(np.median([st["lum"] for st in nat]))
    nat_fonts: set[str] = set()
    for s in natives:
        if 1 <= s <= len(slides):
            nat_fonts |= _slide_fonts(pkg, slides[s - 1])
    scenes = {int(e["slide"]): str(e.get("target_scene") or "") for e in ents}
    items: list[dict[str, Any]] = []
    for s in donors:
        st = styles.get(s)
        if st is None:
            continue
        reasons: list[str] = []
        hist = np.asarray(st["hist"])
        # colour family: share of the donor's saturated colour that falls in hue bins the anchor barely uses
        foreign = float(sum(hist[i] for i in range(12) if nat_hist[i] < 0.04)) if hist.sum() > 0 else 0.0
        if foreign >= 0.25 and st["sat_share"] >= 0.02:
            reasons.append(f"配色出现模板没有的色相（约 {round(foreign * 100)}% 的彩色像素）")
        if abs(st["lum"] - nat_lum) >= 0.35:
            reasons.append("背景明暗和其余页相反" if (st["lum"] > 0.5) != (nat_lum > 0.5) else "背景明暗差别大")
        fonts = _slide_fonts(pkg, slides[s - 1]) if 1 <= s <= len(slides) else set()
        new_fonts = sorted(f for f in fonts if f not in nat_fonts)
        if new_fonts and nat_fonts:
            reasons.append(f"用了其余页没有的字体（{'、'.join(new_fonts[:3])}）")
        if not reasons:
            continue
        scene = scenes.get(s) or "<本页 scene>"
        swap = _SWAP_CMD.format(s=s, scene=scene)
        items.append({
            "slide": s, "code": "donor_style_clash",
            "msg": f"第 {s} 页借自另一套模板「{decks[s]}」，和本套「{anchor}」风格不搭：" + "；".join(reasons),
            "fix": (
                f"① 运行 {swap} --donor-query \"{anchor}\" 换一张和本套同系的页；"
                + ("② 母版没有合适的封底就从大纲去掉 closing 页，以最后一页内容收尾，重新 assemble；" if scene == "closing" else
                   "② 没有同系的页就从大纲去掉这页或并入相邻页，重新 assemble；")
                + "不要带着风格割裂的借页交付"
            ),
            "reasons": reasons, "donor_deck": decks[s],
        })
    return items


# ------------------------------------------------------------------------------------- 8. sample markers

# Only a mark that labels the title as sample: a bracketed note (（示例）/（示意，非实测）/【sample】/(dummy data)) or a
# trailing data-nature phrase (…示例数据 / …sample data / …placeholder). Words that merely contain the characters
# (示意图, 应用示例, 样例分析, Sample Efficiency) are real titles and never match.
_SAMPLE_RE = re.compile(
    r"\s*[（(【\[][^（()）【】\[\]]{0,8}?(?:示例|示意|样例|模拟|sample|dummy|placeholder|demo)[^（()）【】\[\]]{0,8}[)）】\]]"
    r"|\s*[-—–:：]?\s*(?:示例数据|示意数据|模拟数据|样例数据|sample\s+data|dummy\s+data|placeholder)\s*$",
    re.IGNORECASE,
)
_FILL_RE = re.compile(r"<\s*FILL_[A-Z0-9_]*\s*>|\bFILL_[A-Z0-9_]{3,}\b")


def _chart_title(pkg: Package, slide_part: str, frame: ET._Element) -> tuple[str | None, str]:
    from .gate_checks import _chart_part


    cpart = _chart_part(pkg, slide_part, frame)
    if not cpart or cpart not in pkg.parts:
        return None, ""
    root = pkg.xml(cpart)
    t = root.find(f".//{_C}title")
    txt = "".join(x.text or "" for x in t.iter(f"{_A}t")) if t is not None else ""
    return cpart, txt


def audit_sample_markers(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """Sample / placeholder markers printed on a delivered deck: 示例 / 示意 / sample in a chart title or a page
    title, and leftover ``<FILL_...>`` tokens anywhere."""
    slides = pkg.slides()
    c_slides, s_slides = _contract_slides(contract), _spec_slides(spec)
    from .gate_checks import _slide_size_pt

    sw, sh = _slide_size_pt(pkg)
    items: list[dict[str, Any]] = []
    for s_no, part in enumerate(slides, start=1):
        final = _world(pkg, part)
        found: list[str] = []
        fixes: list[str] = []
        s_sl = s_slides.get(s_no) or {}
        chart_i = 0
        for ln, el, bx in final:
            if ln == "graphicFrame" and el.find(f".//{_C}chart") is not None:
                _cp, title = _chart_title(pkg, part, el)
                m = _SAMPLE_RE.search(title or "")
                if m:
                    idx = chart_i
                    sc = (s_sl.get("charts") or {}) if isinstance(s_sl.get("charts"), dict) else {}
                    if str(idx) not in sc and len(sc) == 1:
                        idx = int(next(iter(sc)))
                    clean = _SAMPLE_RE.sub("", title).strip(" （）()") or "<这张图表的真实标题>"
                    found.append(f"图表标题「{_quote(title, 24)}」")
                    fixes.append(
                        f"rewrite_spec 第{s_no}页 charts.{idx}.title 写 {json.dumps(clean, ensure_ascii=False)}（去掉「{m.group(0).strip()}」），"
                        "数据性质写进页脚来源小字（如本页来源/备注槽写「注：数据为示例」）"
                    )
                chart_i += 1
                continue
            if ln != "sp":
                continue
            tb = text_body(el, bx)
            if tb is None:
                continue
            if _FILL_RE.search(tb.text):
                sid = _slot_id(c_slides.get(s_no), s_sl, tb)
                found.append(f"占位符「{_quote(_FILL_RE.search(tb.text).group(0), 30)}」")
                fixes.append(
                    f"rewrite_spec 第{s_no}页 " + (f"slots.{sid} 写真实内容" if sid else "这段文字写真实内容")
                    + "（或放进 hide_slots），不要留 <FILL_…>"
                )
                continue
            is_title = tb.name == _HEADLINE or (
                tb.box[1] + tb.box[3] / 2.0 <= 0.22 * sh and max(p for _b, p in tb.lines) >= 16.0
            )
            m = _SAMPLE_RE.search(tb.text)
            if is_title and m and len(_norm(tb.text)) <= 40:
                sid = _slot_id(c_slides.get(s_no), s_sl, tb)
                clean = _SAMPLE_RE.sub("", tb.text).strip(" （）()") or "<这页的真实标题>"
                found.append(f"标题「{_quote(tb.text, 24)}」")
                fixes.append(
                    (f"rewrite_spec 第{s_no}页 slots.{sid} 写 {json.dumps(clean, ensure_ascii=False)}" if sid and tb.name != _HEADLINE
                     else f"rewrite_spec 第{s_no}页 \"headline\" 写 {json.dumps(clean, ensure_ascii=False)}")
                    + "（示例/示意字样放进页脚来源小字）"
                )
        if not found:
            continue
        items.append({
            "slide": s_no, "code": "sample_marker_visible",
            "msg": f"第 {s_no} 页标题里印着示例/占位字样：" + "、".join(found[:4]) + "，交付稿上不该出现",
            "fix": "；".join(dict.fromkeys(fixes)),
        })
    return items


# --------------------------------------------------------------------------------------------- orchestrator


def run_round3_checks(
    pkg: Package,
    *,
    contract: dict[str, Any] | None = None,
    spec: dict[str, Any] | None = None,
    render_dir: str | Path | None = None,
) -> tuple[list[dict[str, Any]], dict[str, str]]:
    """All round-3 review items (each check fails soft: its error is returned, the others still run)."""
    review: list[dict[str, Any]] = []
    errors: dict[str, str] = {}
    rd = render_dir if render_dir is not None and Path(render_dir).is_dir() else None
    for name, fn, kw in (
        ("ghosted_text", audit_ghosted_text, {"contract": contract, "spec": spec, "render_dir": rd}),
        ("strokes", audit_strokes_through_text, {"contract": contract, "spec": spec, "render_dir": rd}),
        ("headers_nav", audit_headers_and_nav, {"contract": contract, "spec": spec}),
        ("toc_density", audit_toc_density, {"contract": contract, "spec": spec}),
        ("emblem", audit_template_emblem, {"contract": contract, "spec": spec}),
        ("donor_pages", audit_donor_pages, {"contract": contract, "render_dir": rd}),
        ("sample_markers", audit_sample_markers, {"contract": contract, "spec": spec}),
    ):
        try:
            review.extend(fn(pkg, **kw))
        except Exception as exc:  # noqa: BLE001 - one failing check must not sink the verdict
            errors[name] = f"{type(exc).__name__}: {exc}"[:200]
    return review, errors

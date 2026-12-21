"""Delivery-gate checks the package and its render can prove, each item naming the slide and the exact fix.

- ``empty_area`` (render + package): a picture / chart / table the spec hid left a hole, a card / frame / panel is
  mostly empty, or a large part of the content area is blank.
- ``small_body_text`` / ``small_title_text`` / ``small_table_text`` (package): type that renders below what a hall
  can read on a 13.33 in slide (after the stored autofit shrink); table cells say how many rows the table holds.
- ``toc_chapter_not_in_body`` (package + contract, hard): a chapter the TOC lists shows nowhere in the body (no
  divider page, no header chapter label, no chapter number on its pages).
- ``chart_value_label_overlap`` / ``chart_category_mismatch`` / ``chart_without_data`` (package + contract).

``run_gate_checks`` returns ``{"review": [...], "hard": [...], "metrics": {...}}``; every item is
``{"slide", "code", "msg", "fix", ...}`` with Chinese msg / fix that name the command or the spec key to change.
"""
from __future__ import annotations

import json
import math
from pathlib import Path
import re
from typing import Any

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..ooxml.package import A_NS, C_NS, P_NS, R_NS, Package
from ..outline import _page_data_blocks
from .visual_qa import _find_rendered_slide_png

_A = f"{{{A_NS}}}"
_P = f"{{{P_NS}}}"
_C = f"{{{C_NS}}}"
_R = f"{{{R_NS}}}"

_TRANSITION = frozenset({"cover", "toc", "section_divider", "closing"})

# ---- thresholds (calibrated on real renders, see tests/test_gate_round1_*.py) ------------------------------------
GRID_W = 480  # render analysed at 480 px wide (one cell = CELL px = 16 pt on a 960 pt slide)
CELL = 8
INK_DELTA = 0.07  # per-channel step between neighbouring pixels that counts as a glyph / graphic edge
CELL_INK_FRAC = 0.04  # a cell holding >= 4% edge pixels is occupied
HEADER_FRAC = 0.17  # content box: below the header band ...
FOOTER_FRAC = 0.94  # ... above the footer strip
SIDE_FRAC = 0.04
VACATED_MIN_SLIDE = 0.04  # a hidden picture / chart / table of >= 4% of the slide ...
VACATED_HOLE = 0.55  # ... whose box is >= 55% one empty rectangle in the render
PANEL_MIN_SLIDE = 0.04
PANEL_HOLE = 0.50  # a visible card / panel whose interior is >= 50% one empty rectangle ...
PANEL_HOLE_SLIDE = 0.05  # ... and that hole is >= 5% of the slide, or
PANEL_EMPTY = 0.60  # ... whose interior is >= 60% empty cells ...
PANEL_EMPTY_SLIDE = 0.06  # ... adding up to >= 6% of the slide
PAGE_HOLE = 0.36  # one empty rectangle >= 36% of the content box

BODY_MIN_PT = 11.5  # sentences (>= 10 units) below ~12 pt on a 13.33 in slide
LABEL_MIN_PT = 9.0  # short labels (4-9 units)
TITLE_MIN_PT = 16.0  # page titles
TABLE_MIN_PT = 10.5  # table cells
TARGET_BODY_PT = 12.0

_SOURCE_NOTE_RE = re.compile(
    # 单位：万元 is a unit note beside a chart / table, set small like a source line by design (D104 sample: 8 pt)
    r"^\s*(?:数据)?(?:来源|资料来源|出处|注[:：]|备注|示意|单位[:：]|source|note|data\s*source|copyright|©|www\.|https?:)",
    re.IGNORECASE,
)
# Disclaimers are fine print wherever the phrase sits ("图片为行业场景示意素材，不代表本行实际业务。").
_DISCLAIMER_RE = re.compile(r"示意(?:图|素材|数据|图片)|仅供参考|不代表.{0,12}(?:实际|观点|立场)|图片来源|图片为|数据为模拟")
# rewriter.headline.HEADLINE_SHAPE_NAME: the engine's one-sentence conclusion strip (18/16/14pt) under a short header
# title is a conclusion line, judged by the body rule, not the 16pt title rule (literal here: no rewriter import cycle).
_HEADLINE_SHAPE = "OpenPPT Headline"
_EXEMPT_ROLES = frozenset({"nav_tab", "footer", "section_num", "toc_fixed", "single_char", "kpi_value"})
_RECT_GEOMS = frozenset({
    "rect", "roundRect", "snip1Rect", "snip2SameRect", "snip2DiagRect", "snipRoundRect", "round1Rect",
    "round2SameRect", "round2DiagRect", "plaque", "frame", "flowChartProcess", "flowChartAlternateProcess",
    "homePlate", "chevron", "hexagon", "octagon", "parallelogram", "trapezoid",
})

_OVERLAY_PIC_ROLES = frozenset({"lighting_overlay", "backdrop_photo", "brand_or_badge"})

# Gate items come after rewrite, so the spec is already filled: --spec carries this page's text over to the new page.
_SWAP_CMD = (
    "openppt swap-slide work/assembled.pptx --contract work/contract.json --spec-template work/spec_template.json "
    "--spec work/rewrite_spec.json --slide {s} --scene {scene}"
)


# ---------------------------------------------------------------------------------------------------- small helpers


def _int(v: Any) -> int | None:
    try:
        return int(v) if v is not None and str(v).strip() != "" else None
    except (TypeError, ValueError):
        return None


def _units(text: str) -> float:
    """Reading length: a CJK character is 1, any other visible character 0.5."""
    n = 0.0
    for ch in text:
        if ch.isspace():
            continue
        n += 1.0 if ord(ch) >= 0x2E80 else 0.5
    return n


def _norm(text: str) -> str:
    return re.sub(r"[\W_]+", "", str(text or "")).lower()


def _slide_size_pt(pkg: Package) -> tuple[float, float]:
    try:
        cx, cy = pkg.slide_size_emu()
        return cx / 12700.0, cy / 12700.0
    except Exception:
        return 960.0, 540.0


def _scene_map(contract: dict[str, Any] | None, n_slides: int) -> dict[int, str]:
    scenes: dict[int, str] = {}
    for it in (contract or {}).get("slide_scenes") or [] if isinstance(contract, dict) else []:
        if isinstance(it, dict) and _int(it.get("slide")) is not None:
            scenes[int(it["slide"])] = str(it.get("target_scene") or "")
    if not scenes and n_slides >= 3:
        scenes = {1: "cover", n_slides: "closing"}
    return scenes


def _is_hidden(el: ET._Element) -> bool:
    nv = el.find(f".//{_P}cNvPr")
    return nv is not None and nv.get("hidden") in ("1", "true")


def _shape_name(el: ET._Element) -> str:
    nv = el.find(f".//{_P}cNvPr")
    return str(nv.get("name") or "") if nv is not None else ""


def _world_shapes(pkg: Package, part: str) -> list[tuple[str, ET._Element, tuple[float, float, float, float]]]:
    from ..rewriter.slot_contract import _iter_tree_world, placeholder_boxes_for_slide

    tree = pkg.xml(part).find(f"{_P}cSld/{_P}spTree")
    if tree is None:
        return []
    # A placeholder frame without its own xfrm is drawn at its layout / master box, not at (0, 0, 0, 0).
    ph_boxes = placeholder_boxes_for_slide(pkg.parts, part)
    return [
        (ln, el, _visual_box(el, bx)) for ln, el, bx in _iter_tree_world(tree, ph_boxes=ph_boxes) if not _is_hidden(el)
    ]


def _visual_box(el: ET._Element, bx: tuple[float, float, float, float]) -> tuple[float, float, float, float]:
    """The box as drawn: a shape turned by ~90 / 270 degrees occupies its height x width around the same centre."""
    xf = el.find(f"{_P}spPr/{_A}xfrm")
    rot = _int(xf.get("rot")) if xf is not None else None
    if not rot:
        return bx
    deg = (rot / 60000.0) % 180.0
    if 45.0 <= deg < 135.0:
        cx, cy = bx[0] + bx[2] / 2.0, bx[1] + bx[3] / 2.0
        return (cx - bx[3] / 2.0, cy - bx[2] / 2.0, bx[3], bx[2])
    return bx


def _overlap(a: tuple[float, ...], b: tuple[float, ...]) -> float:
    ix = max(0.0, min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0]))
    iy = max(0.0, min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1]))
    return ix * iy


def _iou(a: tuple[float, ...], b: tuple[float, ...]) -> float:
    inter = _overlap(a, b)
    union = a[2] * a[3] + b[2] * b[3] - inter
    return inter / union if union > 0 else 0.0


def _contract_slides(contract: dict[str, Any] | None) -> dict[int, dict[str, Any]]:
    out: dict[int, dict[str, Any]] = {}
    for sl in (contract or {}).get("slides") or [] if isinstance(contract, dict) else []:
        if isinstance(sl, dict) and _int(sl.get("slide")) is not None:
            out[int(sl["slide"])] = sl
    return out


def _spec_slides(spec: dict[str, Any] | None) -> dict[int, dict[str, Any]]:
    """rewrite_spec pages by slide number ({"slides": {"3": {...}}} or a list of {"slide": 3, ...})."""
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


def _spec_value_text(val: Any) -> str:
    """All text a spec slot value writes (str, {"t": ...}, or a list of paragraphs), paragraphs joined by newlines."""
    if isinstance(val, str):
        return val
    if isinstance(val, dict):
        return "" if val.get("hide") else _spec_value_text(val.get("t", val.get("text")))
    if isinstance(val, list):
        return "\n".join(_spec_value_text(v) for v in val)
    return ""


def _sized_slot_fix(slot_id: str | None, spec_val: Any, shape_text: str, pt: int) -> str:
    """How to keep a slot's text and set its size, quoting the real text (never a placeholder the filler could copy).

    ``spec_val`` is what rewrite_spec writes into the slot (None when unknown); ``shape_text`` the text on the slide."""
    if slot_id:
        where = f"槽位 {slot_id}"
    else:
        snippet = str(shape_text or "").strip().replace("\n", " ")[:16]
        where = f"写着「{snippet}」的槽位" if snippet else "这个文字框"
    if isinstance(spec_val, dict) and not spec_val.get("hide"):
        return f"{where} 的对象里 \"t\" 不变，只加 \"sz\": {pt}"
    if isinstance(spec_val, list) and spec_val:
        return f"{where} 的文字不变，只加 \"sz\": {pt}：把现在的段落列表原样放进对象的 \"t\"，再加 \"sz\": {pt}"
    text = spec_val if isinstance(spec_val, str) else shape_text
    text = str(text or "").strip()
    if text and "\n" not in text and len(text) <= 80:
        return f"{where} 写成 {json.dumps({'t': text, 'sz': pt}, ensure_ascii=False)}"
    return f"{where} 的文字不变，只加 \"sz\": {pt}：把它现在的值原样放进对象的 \"t\"，再加 \"sz\": {pt}"


def _match_slot(
    slots: list[dict[str, Any]], name: str, box: tuple[float, float, float, float]
) -> dict[str, Any] | None:
    """The contract slot of a final shape: same shape name, nearest box centre (<= 40 pt)."""
    best: tuple[float, dict[str, Any]] | None = None
    cx, cy = box[0] + box[2] / 2.0, box[1] + box[3] / 2.0
    for sl in slots:
        if not isinstance(sl, dict) or str(sl.get("shape_name") or "") != name:
            continue
        b = sl.get("box_pt") or []
        if len(b) != 4:
            continue
        d = math.hypot(cx - (b[0] + b[2] / 2.0), cy - (b[1] + b[3] / 2.0))
        if d <= 40.0 and (best is None or d < best[0]):
            best = (d, sl)
    return best[1] if best else None


# ---------------------------------------------------------------------------------------------- render occupancy


class _Occupancy:
    """Edge-based occupancy grid of one rendered slide (text, lines, pictures, chart marks are 'ink')."""

    def __init__(self, png: Path, slide_pt: tuple[float, float]) -> None:
        sw, sh = slide_pt
        self.sw, self.sh = max(1.0, sw), max(1.0, sh)
        w = GRID_W
        h = max(CELL * 4, int(round(GRID_W * self.sh / self.sw)))
        with Image.open(png) as im:
            arr = np.asarray(im.convert("RGB").resize((w, h), Image.Resampling.BILINEAR), dtype=np.float32) / 255.0
        gx = np.zeros(arr.shape[:2], dtype=np.float32)
        gy = np.zeros(arr.shape[:2], dtype=np.float32)
        gx[:, 1:] = np.abs(np.diff(arr, axis=1)).max(axis=2)
        gy[1:, :] = np.abs(np.diff(arr, axis=0)).max(axis=2)
        self.grad = np.maximum(gx, gy)
        self.ink = self.grad >= INK_DELTA
        self.arr = arr
        self.rows, self.cols = h // CELL, w // CELL
        blocks = self.ink[: self.rows * CELL, : self.cols * CELL].reshape(self.rows, CELL, self.cols, CELL)
        occ = blocks.mean(axis=(1, 3)) >= CELL_INK_FRAC
        dil = occ.copy()
        dil[1:, :] |= occ[:-1, :]
        dil[:-1, :] |= occ[1:, :]
        dil[:, 1:] |= occ[:, :-1]
        dil[:, :-1] |= occ[:, 1:]
        self.raw = occ
        self.occ = dil
        self.cell_pt_w = self.sw / self.cols
        self.cell_pt_h = self.sh / self.rows

    def mark_box(self, box: tuple[float, float, float, float]) -> None:
        r0, c0, r1, c1 = self.cells(box, inner=False)
        if r1 > r0 and c1 > c0:
            self.occ[r0:r1, c0:c1] = True

    def cells(self, box: tuple[float, float, float, float], *, inner: bool = True) -> tuple[int, int, int, int]:
        """Cell index range (r0, c0, r1, c1) of a pt box: cells fully inside (inner) or touched (outer)."""
        x0, y0 = box[0] / self.cell_pt_w, box[1] / self.cell_pt_h
        x1, y1 = (box[0] + box[2]) / self.cell_pt_w, (box[1] + box[3]) / self.cell_pt_h
        if inner:
            c0, r0, c1, r1 = math.ceil(x0 - 1e-6), math.ceil(y0 - 1e-6), math.floor(x1 + 1e-6), math.floor(y1 + 1e-6)
        else:
            c0, r0, c1, r1 = math.floor(x0), math.floor(y0), math.ceil(x1), math.ceil(y1)
        return (
            max(0, min(self.rows, r0)), max(0, min(self.cols, c0)),
            max(0, min(self.rows, r1)), max(0, min(self.cols, c1)),
        )

    def hole(self, box: tuple[float, float, float, float]) -> tuple[float, tuple[float, float, float, float] | None]:
        """Largest empty rectangle inside ``box``: (fraction of the box's cells, its pt box)."""
        r0, c0, r1, c1 = self.cells(box)
        if r1 - r0 < 2 or c1 - c0 < 2:
            return 0.0, None
        sub = ~self.occ[r0:r1, c0:c1]
        area, rr0, cc0, rr1, cc1 = _largest_rect(sub)
        if area <= 0:
            return 0.0, None
        frac = area / float(sub.size)
        pt_box = (
            (c0 + cc0) * self.cell_pt_w, (r0 + rr0) * self.cell_pt_h,
            (cc1 - cc0 + 1) * self.cell_pt_w, (rr1 - rr0 + 1) * self.cell_pt_h,
        )
        return frac, pt_box

    def empty_share(self, box: tuple[float, float, float, float]) -> tuple[float, float]:
        """(share of empty cells inside ``box``, their area in pt^2)."""
        r0, c0, r1, c1 = self.cells(box)
        if r1 - r0 < 1 or c1 - c0 < 1:
            return 0.0, 0.0
        empty = ~self.occ[r0:r1, c0:c1]
        n = int(empty.sum())
        return n / float(empty.size), n * self.cell_pt_w * self.cell_pt_h

    def visible_outline(self, box: tuple[float, float, float, float]) -> bool:
        """True when the render shows the box as a distinct panel: an edge along most of its outline, or an interior
        colour that differs from the ring around it."""
        h, w = self.grad.shape
        sx, sy = w / self.sw, h / self.sh
        x0, y0 = int(round(box[0] * sx)), int(round(box[1] * sy))
        x1, y1 = int(round((box[0] + box[2]) * sx)), int(round((box[1] + box[3]) * sy))
        x0, y0, x1, y1 = max(1, x0), max(1, y0), min(w - 2, x1), min(h - 2, y1)
        if x1 - x0 < 8 or y1 - y0 < 8:
            return False
        band: list[float] = []
        for yy in (y0, y1):
            seg = self.grad[max(0, yy - 1): yy + 2, x0:x1].max(axis=0)
            band.extend((seg >= 0.025).tolist())
        for xx in (x0, x1):
            seg = self.grad[y0:y1, max(0, xx - 1): xx + 2].max(axis=1)
            band.extend((seg >= 0.025).tolist())
        if band and float(np.mean(band)) >= 0.45:
            return True
        pad = 4
        inner = self.arr[y0 + pad: y1 - pad, x0 + pad: x1 - pad].reshape(-1, 3)
        ring = np.concatenate([
            self.arr[max(0, y0 - pad - 3): max(0, y0 - pad), x0:x1].reshape(-1, 3),
            self.arr[y1 + pad: y1 + pad + 3, x0:x1].reshape(-1, 3),
        ])
        if inner.size == 0 or ring.size == 0:
            return False
        return float(np.abs(np.median(inner, axis=0) - np.median(ring, axis=0)).max()) >= 0.06


def _largest_rect(empty: np.ndarray) -> tuple[int, int, int, int, int]:
    """Largest all-True axis-aligned rectangle of a boolean grid: (area, r0, c0, r1, c1), inclusive ends."""
    rows, cols = empty.shape
    hts = np.zeros(cols, dtype=int)
    best = (0, 0, 0, 0, 0)
    for r in range(rows):
        hts = np.where(empty[r], hts + 1, 0)
        stack: list[tuple[int, int]] = []
        for c in range(cols + 1):
            h = int(hts[c]) if c < cols else 0
            start = c
            while stack and stack[-1][1] >= h:
                s, sh = stack.pop()
                area = sh * (c - s)
                if area > best[0]:
                    best = (area, r - sh + 1, s, r, c - 1)
                start = s
            stack.append((start, h))
    return best


# ------------------------------------------------------------------------------------------------- 1. empty areas


def _fill_visible(el: ET._Element) -> bool:
    sp_pr = el.find(f"{_P}spPr")
    if sp_pr is None:
        return False
    for tag in ("solidFill", "gradFill", "blipFill", "pattFill"):
        f = sp_pr.find(f"{_A}{tag}")
        if f is None:
            continue
        alphas = [_int(a.get("val")) or 0 for a in f.iter(f"{_A}alpha")]
        if alphas and max(alphas) < 8000:
            continue
        return True
    ln = sp_pr.find(f"{_A}ln")
    if ln is not None and ln.find(f"{_A}noFill") is None and (
        ln.find(f"{_A}solidFill") is not None or ln.find(f"{_A}gradFill") is not None
    ):
        return True
    if sp_pr.find(f"{_A}noFill") is None:
        st = el.find(f"{_P}style/{_A}fillRef")
        if st is not None and (st.get("idx") or "0") != "0":
            return True
    return False


def _panel_geom_ok(el: ET._Element) -> bool:
    pg = el.find(f"{_P}spPr/{_A}prstGeom")
    if pg is not None:
        return str(pg.get("prst") or "") in _RECT_GEOMS
    return el.find(f"{_P}spPr/{_A}custGeom") is not None


def _text_of(el: ET._Element) -> str:
    return "".join(t.text or "" for t in el.iter(f"{_A}t")).strip()


def _vacated_boxes(
    c_slide: dict[str, Any] | None,
    final: list[tuple[str, ET._Element, tuple[float, float, float, float]]],
    slide_area: float,
) -> list[dict[str, Any]]:
    """Pictures / charts / tables of the assembled page (contract) that the final page no longer has."""
    if not isinstance(c_slide, dict):
        return []
    # full-slide backdrop pictures are the page itself, not what fills a slot
    pics = [bx for ln, _el, bx in final if ln == "pic" and bx[2] * bx[3] < 0.6 * slide_area]
    frames = [bx for ln, _el, bx in final if ln == "graphicFrame"]
    out: list[dict[str, Any]] = []
    for kind, key, pool, idx_key in (
        ("pic", "replaceable_pics", pics, "pic_idx"),
        ("chart", "charts", frames, "chart_idx"),
        ("table", "tables", frames, "table_idx"),
    ):
        for i, it in enumerate(c_slide.get(key) or []):
            if not isinstance(it, dict):
                continue
            b = it.get("box_pt") or []
            if len(b) != 4 or b[2] * b[3] < VACATED_MIN_SLIDE * slide_area or it.get("is_decorative"):
                continue
            if kind == "pic" and str(it.get("role") or "") in _OVERLAY_PIC_ROLES:
                continue  # a glow / backdrop layer leaves nothing to fill when it goes
            box = (float(b[0]), float(b[1]), float(b[2]), float(b[3]))
            if any(_iou(box, f) >= 0.5 or _overlap(box, f) >= 0.3 * box[2] * box[3] for f in pool):
                continue  # still there (a contain-fit picture may sit smaller inside its slot)
            out.append({"kind": kind, "idx": it.get(idx_key, i), "box": box, "role": str(it.get("role") or "")})
    return out


def _backdrop_pic_boxes(c_slide: dict[str, Any] | None, sw: float) -> list[tuple[float, float, float, float]]:
    """Boxes of the page's glow / backdrop picture layers (contract roles), which fill no content area."""
    out: list[tuple[float, float, float, float]] = []
    for it in (c_slide or {}).get("replaceable_pics") or [] if isinstance(c_slide, dict) else []:
        b = it.get("box_pt") if isinstance(it, dict) else None
        if isinstance(b, (list, tuple)) and len(b) == 4 and str(it.get("role") or "") in _OVERLAY_PIC_ROLES:
            out.append((float(b[0]), float(b[1]), float(b[2]), float(b[3])))
    return out


def detect_empty_areas(
    pkg: Package,
    render_dir: str | Path,
    *,
    contract: dict[str, Any] | None = None,
    spec: dict[str, Any] | None = None,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Review items (``empty_area``) and per-slide metrics for the content slides of a rendered deck."""
    slides = pkg.slides()
    sw, sh = _slide_size_pt(pkg)
    slide_area = sw * sh
    scenes = _scene_map(contract, len(slides))
    c_slides = _contract_slides(contract)
    items: list[dict[str, Any]] = []
    metrics: list[dict[str, Any]] = []
    content_box = (sw * SIDE_FRAC, sh * HEADER_FRAC, sw * (1 - 2 * SIDE_FRAC), sh * (FOOTER_FRAC - HEADER_FRAC))
    for s_no, part in enumerate(slides, start=1):
        scene = scenes.get(s_no, "")
        if scene in _TRANSITION or (not scene and (s_no == 1 or (s_no == len(slides) and len(slides) >= 3))):
            continue
        png = _find_rendered_slide_png(render_dir, s_no)
        if png is None:
            continue
        try:
            occ = _Occupancy(png, (sw, sh))
        except Exception:
            continue
        final = _world_shapes(pkg, part)
        backdrop = _backdrop_pic_boxes(c_slides.get(s_no), sw)
        for ln, _el, bx in final:
            if ln in ("pic", "graphicFrame") and bx[2] * bx[3] < 0.6 * slide_area and bx[2] > 4 and bx[3] > 4:
                # a full-width band picture or a glow layer is backdrop: its render shows what it covers, it fills
                # nothing (marking it hid the blank lower halves of cards drawn over a floor strip)
                if ln == "pic" and (bx[2] >= 0.85 * sw or any(_iou(bx, b) >= 0.6 for b in backdrop)):
                    continue
                occ.mark_box(bx)

        cands: list[dict[str, Any]] = []
        # a. hidden pictures / charts / tables that left a hole
        for vb in _vacated_boxes(c_slides.get(s_no), final, slide_area):
            clip = (
                max(vb["box"][0], 0.0), max(vb["box"][1], sh * 0.12),
                min(vb["box"][0] + vb["box"][2], sw) - max(vb["box"][0], 0.0),
                min(vb["box"][1] + vb["box"][3], sh) - max(vb["box"][1], sh * 0.12),
            )
            if clip[2] <= 0 or clip[3] <= 0:
                continue
            frac, hb = occ.hole(clip)
            if hb is not None and frac >= VACATED_HOLE and hb[2] * hb[3] >= VACATED_MIN_SLIDE * slide_area * 0.75:
                cands.append({"kind": "vacated", "frac": frac, "hole": hb, **{k: vb[k] for k in ("idx", "role")},
                              "what": vb["kind"], "area": hb[2] * hb[3] / slide_area})
        # b. visible cards / panels / frames whose interior is mostly empty
        panels: list[tuple[float, float, float, float]] = []
        for ln, el, bx in final:
            if ln != "sp" or not (PANEL_MIN_SLIDE * slide_area <= bx[2] * bx[3] <= 0.75 * slide_area):
                continue
            if bx[2] < 0.12 * sw or bx[3] < 0.15 * sh or bx[1] + bx[3] / 2.0 < 0.2 * sh or bx[1] < 0.08 * sh:
                continue
            if bx[2] >= 0.92 * sw or bx[0] < -0.05 * sw or bx[0] + bx[2] > 1.05 * sw or bx[1] + bx[3] > 1.05 * sh:
                continue  # full-width bands, stage floors and pedestals bleeding off the slide are backdrop, not cards
            if not _panel_geom_ok(el) or not _fill_visible(el):
                continue
            if any(_iou(bx, p) >= 0.8 for p in panels):
                continue
            panels.append(bx)
        for bx in panels:
            inset_x, inset_y = max(6.0, bx[2] * 0.05), max(6.0, bx[3] * 0.06)
            inner = (bx[0] + inset_x, max(bx[1] + inset_y, sh * 0.12), bx[2] - 2 * inset_x, 0.0)
            inner = (inner[0], inner[1], inner[2], bx[1] + bx[3] - inset_y - inner[1])
            if inner[2] <= 0 or inner[3] <= 0:
                continue
            frac, hb = occ.hole(inner)
            empty_frac, empty_area = occ.empty_share(inner)
            # a wide row band holds left-aligned lines, so its right part is normally blank: judge it harder
            wide = bx[2] >= 4.0 * bx[3]
            hole_min, share_min = (0.65, 0.75) if wide else (PANEL_HOLE, PANEL_EMPTY)
            by_hole = hb is not None and frac >= hole_min and hb[2] * hb[3] >= PANEL_HOLE_SLIDE * slide_area
            by_share = empty_frac >= share_min and empty_area >= PANEL_EMPTY_SLIDE * slide_area
            if not (by_hole or by_share) or hb is None or not occ.visible_outline(bx):
                continue
            cands.append({
                "kind": "panel", "frac": max(frac, empty_frac), "hole": bx, "panel": bx,
                "area": max(hb[2] * hb[3], empty_area) / slide_area,
            })
        # b2. cards whose text fills only their top part (critic.gate_round3: estimated glyphs + render)
        if not any(c["kind"] == "panel" for c in cands):
            try:  # its own try: one failing card estimate must not switch off the page-hole check for the deck
                from .gate_round3 import card_void_candidates

                cands.extend(card_void_candidates(
                    final, occ, panels, (sw, sh), s_no=s_no, c_slide=c_slides.get(s_no),
                    spec_slide=_spec_slides(spec).get(s_no) if spec else None,
                ))
            except Exception as exc:  # noqa: BLE001
                cands_err = f"{type(exc).__name__}: {exc}"[:160]
                metrics.append({"slide": s_no, "card_void_error": cands_err})
        # c. a large blank part of the content area
        page_frac, page_hole = occ.hole(content_box)
        if page_hole is not None and page_frac >= PAGE_HOLE:
            cands.append({"kind": "page", "frac": page_frac, "hole": page_hole, "area": page_hole[2] * page_hole[3] / slide_area})

        metrics.append({
            "slide": s_no, "scene": scene, "page_hole": round(page_frac, 3),
            "occupied": round(float(occ.raw.mean()), 3),
            "holes": [
                {"kind": c["kind"], "frac": round(c["frac"], 2), "slide_pct": round(c["area"] * 100, 1)} for c in cands
            ],
        })
        if not cands:
            continue
        if any(c["kind"] != "page" for c in cands):
            cands = [c for c in cands if c["kind"] != "page"]  # the specific hole explains the blank page
        items.append(_empty_item(s_no, scene, sorted(cands, key=lambda c: -c["area"])))
    return items, metrics


def _empty_item(s_no: int, scene: str, cands: list[dict[str, Any]]) -> dict[str, Any]:
    """One review item per slide: every hole the page has, the largest first, each with its own remedy."""
    swap = _SWAP_CMD.format(s=s_no, scene=scene or "<本页 scene>")
    msgs: list[str] = []
    fixes: list[str] = []
    panels = [c for c in cands if c["kind"] == "panel"]
    for c in cands:
        pct = max(1, round(c["area"] * 100))
        if c["kind"] == "vacated":
            what = {"pic": "图位", "chart": "图表", "table": "表格"}[c["what"]]
            msgs.append(f"隐藏的{what} {c['idx']} 留下空洞（约占整页 {pct}%）")
            fixes.append({
                "pic": f"在 rewrite_spec 第{s_no}页 pics 里给图位 {c['idx']} 放一张内容图（src 写图片路径）并移出 hide_pics",
                "chart": f"在 rewrite_spec 第{s_no}页 charts.{c['idx']} 填大纲 data（大纲这页没有 data 就补上）并移出 hide_charts",
                "table": f"在 rewrite_spec 第{s_no}页 tables.{c['idx']} 填大纲 table 并移出 hide_tables",
            }[c["what"]])
        elif c["kind"] == "panel" and c is panels[0]:
            more = f"{len(panels)} 个卡片/框" if len(panels) > 1 else "一个卡片/框"
            hb = [round(v) for v in c["panel"]]
            msgs.append(f"{more}里大半是空的（最大的在 {hb} pt，空白约占整页 {pct}%）")
            fixes.append(
                f"把这页要点分写进每个框里的槽位（spec 第{s_no}页里位置落在框内的小标题/正文槽，一框一条；"
                "要点比框少时不要只藏文字留空框）"
            )
        elif c.get("msg"):  # a candidate that words its own finding (gate_round3 half-empty cards)
            msgs.append(f"{c['msg']}（空白约占整页 {pct}%）")
            fixes.append(str(c.get("fix") or ""))
        elif c["kind"] == "page":
            hb = [round(v) for v in c["hole"]]
            msgs.append(f"内容区有一大块空白（{hb} pt，约占整页 {pct}%）")
            fixes.append(f"给第{s_no}页补内容（配图 pics、图表 charts，或把要点写满并列槽位）")
    fix = (
        "二选一：① " + "；".join(dict.fromkeys(fixes))
        + f"；② 没有这些内容就运行 {swap} 换成紧凑版式（框数、图位数和要点数一致），再按输出的 new_slide_spec_template 重填这页。"
        "不要靠 hide_* 留着空洞交付"
    )
    top = cands[0]
    return {
        "slide": s_no, "code": "empty_area", "kind": top["kind"],
        "msg": f"第 {s_no} 页版面空洞：" + "；".join(msgs),
        "fix": fix,
        "hole_pt": [round(v) for v in top["hole"]], "hole_pct": max(1, round(top["area"] * 100)),
        "hole_frac": round(top["frac"], 2),
        "holes": [{"kind": x["kind"], "slide_pct": round(x["area"] * 100, 1), "frac": round(x["frac"], 2)} for x in cands],
    }


# ------------------------------------------------------------------------------------------------- 2. readability


def _lst_size(tx: ET._Element, lvl: int) -> float | None:
    lst = tx.find(f"{_A}lstStyle")
    if lst is None:
        return None
    node = lst.find(f"{_A}lvl{lvl + 1}pPr/{_A}defRPr")
    if node is not None and (node.get("sz") or "").isdigit():
        return int(node.get("sz")) / 100.0
    return None


def _para_pt(p: ET._Element, tx: ET._Element) -> float | None:
    sizes = [
        int(r.get("sz")) / 100.0
        for r in p.iter(f"{_A}rPr")
        if (r.get("sz") or "").isdigit() and int(r.get("sz")) > 0
        and "".join(t.text or "" for t in r.getparent().iter(f"{_A}t")).strip()
    ]
    if sizes:
        return min(sizes)
    ppr = p.find(f"{_A}pPr")
    lvl = _int(ppr.get("lvl")) if ppr is not None else 0
    return _lst_size(tx, lvl or 0)


def _font_scale(tx: ET._Element) -> float:
    na = tx.find(f"{_A}bodyPr/{_A}normAutofit")
    if na is None:
        return 1.0
    fs = _int(na.get("fontScale"))
    return max(0.25, min(1.0, fs / 100000.0)) if fs else 1.0


def _chars_fit(box: tuple[float, float, float, float], pt: float) -> int:
    """CJK characters a text box holds at ``pt`` (insets ~7 pt each side, line height 1.2)."""
    inner_w, inner_h = max(0.0, box[2] - 14.4), max(0.0, box[3] - 7.2)
    per_line = int(inner_w // max(1.0, pt))
    lines = max(1, int(inner_h // max(1.0, pt * 1.2)))
    return max(0, per_line * lines)


def _spec_slot_by_text(spec_slide: dict[str, Any], text: str) -> str | None:
    """The slot id whose spec value writes ``text`` (for text whose shape no longer matches its slot by name / box)."""
    want = _norm(text)
    slots = spec_slide.get("slots") if isinstance(spec_slide, dict) else None
    if len(want) < 4 or not isinstance(slots, dict):
        return None
    hits = [str(sid) for sid, val in slots.items() if want in _norm(_spec_value_text(val))]
    return hits[0] if len(hits) == 1 else None


def audit_readability(
    pkg: Package, *, contract: dict[str, Any] | None = None, spec: dict[str, Any] | None = None
) -> list[dict[str, Any]]:
    """Body text, titles and table cells that render too small for a hall (13.33 in slide equivalent).

    ``spec`` (the filled rewrite_spec, optional) lets each fix quote the slot's real text and name the page's
    ``_title_plan.headline_slot``."""
    slides = pkg.slides()
    sw, sh = _slide_size_pt(pkg)
    k_eq = 960.0 / max(1.0, sw)  # pt on this slide -> pt on a 13.33 in (960 pt) slide
    scenes = _scene_map(contract, len(slides))
    c_slides = _contract_slides(contract)
    s_slides = _spec_slides(spec)
    items: list[dict[str, Any]] = []
    for s_no, part in enumerate(slides, start=1):
        scene = scenes.get(s_no, "")
        # Without scenes: slide 1 is the cover (its top-band kicker is not a page title), the last of 3+ the closing.
        if scene in _TRANSITION or (not scene and (s_no == 1 or (s_no == len(slides) and len(slides) >= 3))):
            continue
        c_slide = c_slides.get(s_no) or {}
        slots = [x for x in c_slide.get("slots") or [] if isinstance(x, dict)]
        spec_slide = s_slides.get(s_no) or {}
        body_hits: list[dict[str, Any]] = []
        title_hits: list[dict[str, Any]] = []
        shapes = _world_shapes(pkg, part)
        matched: list[tuple[str, ET._Element, tuple[float, float, float, float], dict[str, Any] | None]] = [
            (ln, el, bx, _match_slot(slots, _shape_name(el), bx) if ln == "sp" else None) for ln, el, bx in shapes
        ]
        # A header kicker / unmatched header line is the page title only when the page has no written slide_title
        # (slide_kicker is the <= 14pt label above or beside the title, and the TOC fix asks for chapter names there).
        has_title = any(
            str((slot or {}).get("role_hint") or "") == "slide_title" and _text_of(el)
            for ln, el, _bx, slot in matched if ln == "sp"
        )
        table_no = 0
        for ln, el, bx, slot in matched:
            if ln == "graphicFrame":
                tbl = el.find(f".//{_A}tbl")
                if tbl is not None:
                    t_idx = _table_index(c_slide, bx, table_no)
                    table_no += 1
                    t_item = _table_item(s_no, scene, el, tbl, bx, k_eq, table_idx=t_idx)
                    if t_item is not None:
                        items.append(t_item)
                continue
            if ln != "sp":
                continue
            tx = el.find(f"{_P}txBody")
            if tx is None:
                continue
            role = str((slot or {}).get("role_hint") or "")
            if role in _EXEMPT_ROLES:
                continue
            scale = _font_scale(tx)
            # No geometry at all (an unresolved inherited placeholder): position unknown, not "in the header".
            in_header = bx[2] > 0.0 and bx[3] > 0.0 and (bx[1] + bx[3] / 2.0) < 0.17 * sh
            paras = [p for p in tx.findall(f"{_A}p") if "".join(t.text or "" for t in p.iter(f"{_A}t")).strip()]
            for p in tx.findall(f"{_A}p"):
                txt = "".join(t.text or "" for t in p.iter(f"{_A}t")).strip()
                if not txt or _SOURCE_NOTE_RE.match(txt) or re.fullmatch(r"[\d\s./%-]+", txt):
                    continue
                if _units(txt) <= 60 and _DISCLAIMER_RE.search(txt):
                    continue
                pt = _para_pt(p, tx)
                if pt is None:
                    continue
                eff = round(pt * scale * k_eq, 1)
                u = _units(txt)
                is_title = role == "slide_title" or (
                    in_header and u >= 4 and role in ("", "slide_kicker") and _shape_name(el) != _HEADLINE_SHAPE
                    and not has_title
                )
                slot_id = (slot or {}).get("slot_id") or _spec_slot_by_text(spec_slide, txt)
                slots_spec = spec_slide.get("slots") if isinstance(spec_slide.get("slots"), dict) else {}
                rec = {"pt": eff, "text": txt[:24], "full": txt, "n": len(txt), "box": bx, "slot": slot_id,
                       "role": role, "design_pt": (slot or {}).get("max_pt"),
                       "spec_val": slots_spec.get(slot_id) if slot_id else None,
                       "single": len(paras) == 1}
                if is_title:
                    if eff < TITLE_MIN_PT:
                        title_hits.append(rec)
                elif u >= 10 and eff < BODY_MIN_PT:
                    body_hits.append(rec)
                elif 4 <= u < 10 and eff < LABEL_MIN_PT:
                    body_hits.append(rec)
        if title_hits:
            items.append(_title_item(s_no, scene, title_hits, k_eq, spec_slide=spec_slide))
        if body_hits:
            items.append(_body_item(s_no, scene, body_hits, k_eq))
    return items


def _headline_target(s_no: int, spec_slide: dict[str, Any]) -> str:
    """Where the full one-sentence conclusion goes when the title slot only holds a short phrase (SKILL ④-3): the
    page's ``_title_plan.headline_slot``, else the page key ``"headline"`` (never another template)."""
    plan = spec_slide.get("_title_plan") if isinstance(spec_slide.get("_title_plan"), dict) else None
    h_sid = str((plan or {}).get("headline_slot") or "")
    if h_sid:
        return f"本页 _title_plan.headline_slot 槽位 {h_sid}"
    if plan is not None:
        return f"rewrite_spec 第{s_no}页的 \"headline\" 键（本页没有 headline_slot，引擎把它放进页眉下方的空白条）"
    return (
        f"本页 _title_plan 写的 headline_slot 槽位；没有 headline_slot 就在 rewrite_spec 第{s_no}页加 \"headline\" 键"
        "（引擎把它放进页眉下方的空白条）"
    )


def _title_item(
    s_no: int, scene: str, hits: list[dict[str, Any]], k_eq: float, *, spec_slide: dict[str, Any] | None = None
) -> dict[str, Any]:
    h = min(hits, key=lambda r: r["pt"])
    pt_here = TITLE_MIN_PT / k_eq
    box = h["box"]
    if box[3] < 2.4 * pt_here:  # a one-line title slot: count one line only
        box = (box[0], box[1], box[2], pt_here * 1.2 + 7.2)
    fit = _chars_fit(box, pt_here)
    sz = int(TITLE_MIN_PT)
    where = f"槽位 {h['slot']}" if h["slot"] else "标题框"
    headline = _headline_target(s_no, spec_slide or {})
    msg = f"第 {s_no} 页标题「{h['text']}」只有 {h['pt']:.1f}pt（13.33 英寸页面上标题至少 {TITLE_MIN_PT:.0f}pt），会场看不清"
    if fit >= 4 and h["n"] <= fit:
        fix = f"在 rewrite_spec 第{s_no}页：" + _sized_slot_fix(
            h["slot"], h.get("spec_val"), h["full"] if h.get("single") else "", sz
        )
    elif fit >= 4:
        fix = (
            f"在 rewrite_spec 第{s_no}页：{where} 按 {sz}pt 只放得下 {fit} 字，改成不超过 {fit} 字的短标题"
            f"（从大纲标题按原字序取完整的词，不截成残词），写成对象并加 \"sz\": {sz}；完整的一句话结论写进{headline}"
        )
    else:
        fix = (
            f"这页标题框按 {sz}pt 只放得下 {fit} 字：完整的一句话结论写进{headline}，{where} 只写 ≤{max(1, fit)} 字的词并加 "
            f"\"sz\": {sz}；或运行 {_SWAP_CMD.format(s=s_no, scene=scene or '<本页 scene>')} 换标题位宽的版式"
        )
    return {"slide": s_no, "code": "small_title_text", "msg": msg, "fix": fix, "pt": h["pt"], "slot_id": h["slot"],
            "text": h["text"]}


def _body_item(s_no: int, scene: str, hits: list[dict[str, Any]], k_eq: float) -> dict[str, Any]:
    hits = sorted(hits, key=lambda r: r["pt"])
    h = hits[0]
    target = TARGET_BODY_PT / k_eq
    parts: list[str] = []
    swap_needed = False
    for r in hits[:4]:
        fit = _chars_fit(r["box"], target)
        if fit >= max(6, min(r["n"], 8)):
            if r["n"] <= fit:
                if r["slot"]:
                    parts.append(_sized_slot_fix(r["slot"], r.get("spec_val"), r["full"] if r.get("single") else "", 12))
                else:
                    parts.append(
                        f"写着「{r['full'][:40]}」的槽位（在 rewrite_spec 本页找到写这段字的槽位）文字不变，只加 \"sz\": 12"
                    )
            else:
                where = f"槽位 {r['slot']}" if r["slot"] else f"写着「{r['full'][:16]}…」的槽位"
                parts.append(f"{where} 缩到 {fit} 字以内（删修饰语，不截断句子），写成对象并加 \"sz\": 12")
        else:
            swap_needed = True
    more = f"等 {len(hits)} 处" if len(hits) > 1 else ""
    msg = (
        f"第 {s_no} 页正文「{h['text']}」{more}渲染只有 {h['pt']:.1f}pt"
        f"（13.33 英寸页面正文至少 {TARGET_BODY_PT:.0f}pt、短标签至少 {LABEL_MIN_PT:.0f}pt），会场看不清"
    )
    swap = _SWAP_CMD.format(s=s_no, scene=scene or "<本页 scene>")
    if parts:
        fix = f"在 rewrite_spec 第{s_no}页：" + "；".join(parts) + "（放不下就拆成两页，不要缩小字号硬塞）"
        if swap_needed:
            fix += f"；其余文字框太小，运行 {swap} 换正文位大的版式"
    else:
        fix = f"这页的正文框按 12pt 放不下这些字（模板设计的就是小字框）：运行 {swap} 换正文位大的版式再重填，或把要点拆成两页"
    return {"slide": s_no, "code": "small_body_text", "msg": msg, "fix": fix, "pt": h["pt"], "count": len(hits),
            "slot_ids": [r["slot"] for r in hits if r["slot"]][:8]}


def _table_index(c_slide: dict[str, Any], box: tuple[float, float, float, float], order: int) -> int:
    """The spec ``tables.N`` index of a table frame: the contract table at the same place, else its order on the page."""
    for i, it in enumerate(c_slide.get("tables") or []):
        b = it.get("box_pt") if isinstance(it, dict) else None
        if isinstance(b, list) and len(b) == 4 and _iou(box, tuple(float(v) for v in b)) >= 0.5:
            return int(_int(it.get("table_idx")) if _int(it.get("table_idx")) is not None else i)
    return order


# faithful_rewriter's table type size for >= 6 rows: (row height - 5) / 1.32, clamped to 9.5..12 pt (row height = frame
# height / rows). Fewer rows keep the template size, shrunk to >= 75% only for cells longer than the column holds.
_ROW_PAD_PT = 5.0
_ROW_LINE_K = 1.32
_ROW_FORMULA_MIN_ROWS = 6


def _table_item(
    s_no: int, scene: str, frame: ET._Element, tbl: ET._Element, box: tuple[float, float, float, float], k_eq: float,
    *, table_idx: int = 0,
) -> dict[str, Any] | None:
    rows = tbl.findall(f"{_A}tr")
    if len(rows) < 2:
        return None
    sizes: list[float] = []
    cells: list[tuple[int, int, str]] = []
    for ri, tr in enumerate(rows):
        for ci, tc in enumerate(tr.findall(f"{_A}tc")):
            c_txt = "".join(t.text or "" for t in tc.iter(f"{_A}t")).strip()
            if c_txt and tc.get("hMerge") not in ("1", "true") and tc.get("vMerge") not in ("1", "true"):
                cells.append((ri, ci, c_txt))
            for p in tc.iter(f"{_A}p"):
                if not "".join(t.text or "" for t in p.iter(f"{_A}t")).strip():
                    continue
                ps = [int(r.get("sz")) / 100.0 for r in p.iter(f"{_A}rPr") if (r.get("sz") or "").isdigit()]
                if ps:
                    sizes.append(min(ps))
    if not sizes:
        return None
    pt = round(float(np.median(sizes)) * k_eq, 1)
    if pt >= TABLE_MIN_PT:
        return None
    n = len(rows)
    frame_h = max(1.0, box[3])
    target_here = TABLE_MIN_PT / k_eq
    row_need = _ROW_LINE_K * target_here + _ROW_PAD_PT  # row height the rewriter needs to write >= 10.5 pt
    # rows this frame holds at >= 10.5 pt by the rewriter's own formula (the header row counts)
    max_rows = max(2, int(math.floor(frame_h / row_need + 1e-6)))
    row_pt = (frame_h / n - _ROW_PAD_PT) / _ROW_LINE_K * k_eq
    rows_cause = n >= _ROW_FORMULA_MIN_ROWS and row_pt < TABLE_MIN_PT
    swap = _SWAP_CMD.format(s=s_no, scene=scene or "comparison_table")
    where = f"rewrite_spec 第{s_no}页 tables.{table_idx}"
    base = {"slide": s_no, "code": "small_table_text", "pt": pt, "rows": n, "table_idx": table_idx}
    if rows_cause:
        return {
            **base, "max_rows": max_rows, "cause": "rows",
            "msg": (
                f"第 {s_no} 页表格 {n} 行挤在 {frame_h:.0f}pt 高的框里，单元格字号只有 {pt:.1f}pt（至少 {TABLE_MIN_PT}pt）；"
                f"这张表按 {TABLE_MIN_PT}pt 最多放 {max_rows} 行（含表头）"
            ),
            "fix": (
                f"三选一：① 把 {where} 的 cells 删减到 {max_rows} 行（含表头，大纲 table 同步删减）；② 拆成两页：在大纲里把 "
                f"table 分成两段（每段不超过 {max_rows} 行，含表头）、加一页 comparison_table 后重新 assemble；③ 运行 {swap} "
                "换行高更大的表格页"
            ),
        }
    # The rows have room: long cells were shrunk to fit their column (or the template's own type is small).
    grid = [_int(gc.get("w")) or 0 for gc in tbl.findall(f"{_A}tblGrid/{_A}gridCol")]
    scale_w = box[2] / (sum(grid) / 12700.0) if sum(grid) > 0 else 1.0
    col_pt = [w / 12700.0 * scale_w for w in grid]
    lines = max(1, int((frame_h / n - 3.0) // (target_here * 1.2)))
    long_cells: list[str] = []
    for ri, ci, c_txt in sorted(cells, key=lambda c: -_units(c[2])):
        if ci >= len(col_pt):
            continue
        cap = max(2, int((col_pt[ci] - 7.2) // max(1.0, target_here)) * lines)
        if _units(c_txt) > cap and len(long_cells) < 4:
            long_cells.append(f"第{ri + 1}行第{ci + 1}列「{c_txt[:12]}{'…' if len(c_txt) > 12 else ''}」缩到 {cap} 字以内")
    add_sz = (
        f"在 {where} 顶层加 \"sz\": {TABLE_MIN_PT}（与 \"cells\" 并列；tables.{table_idx} 现在直接是行列表的，"
        "改成对象，原列表原样放进 \"cells\"）"
    )
    if long_cells:
        fix = (
            f"行数不是原因（{n} 行这个框放得下），是单元格字太长被自动缩小：在 {where} 里" + "；".join(long_cells)
            + f"（删修饰语，不要删行、拆页），然后{add_sz}"
        )
    else:
        fix = f"行数不是原因（{n} 行这个框放得下），单元格文字不变：{add_sz}"
    return {
        **base, "max_rows": max(n, max_rows), "cause": "long_cells" if long_cells else "template_size",
        "msg": f"第 {s_no} 页表格 {n} 行，单元格字号只有 {pt:.1f}pt（至少 {TABLE_MIN_PT}pt）",
        "fix": fix,
    }


# --------------------------------------------------------------------------------------------- 3. TOC vs the body


def _chapter_no(text: str) -> int | None:
    """The chapter number a header text shows, read the way the engine writes it (chapter_numbering): a bare label
    ('01', 'PART 01', '第一章', 'Ⅱ', '①') or a title prefix ('1.1 ', '02. ', '一、', 'PART 01 ', 'Ⅰ. '); a 'k.j'
    section number counts for chapter k. Quantities ('1.5倍', '3 大优势', '5G') are no chapter numbers."""
    from ..rewriter.chapter_numbering import classify_number, split_title_prefix

    t = re.sub(r"\s+", " ", str(text or "")).strip()
    if not t:
        return None
    nm = classify_number(t)
    if nm is not None:
        return int(nm.value)
    tp = split_title_prefix(t, allow_bare=True)
    if tp is None:
        # Template header forms the engine never writes: a zero-padded number glued to the name ('01市场分析') or a
        # Chinese numeral and a space ('一 市场分析'). Plain quantities ('3 大优势', '1.5倍') stay no chapter numbers.
        m = re.match(r"^0([1-9])(?=[一-鿿])", t)
        if m:
            return int(m.group(1))
        m = re.match(r"^([一二三四五六七八九十])\s+(?=[一-鿿]{2})", t)
        if m:
            return "一二三四五六七八九十".index(m.group(1)) + 1
        return None
    return int(tp.value[0]) if tp.kind == "d.d" else int(tp.value)


def _para_texts(el: ET._Element) -> list[str]:
    return [s for s in ("".join(t.text or "" for t in p.iter(f"{_A}t")).strip() for p in el.iter(f"{_A}p")) if s]


def _lcs(a: str, b: str) -> int:
    """Length of the longest common subsequence."""
    prev = [0] * (len(b) + 1)
    for ch in a:
        cur = [0]
        for j, tc in enumerate(b, start=1):
            cur.append(prev[j - 1] + 1 if ch == tc else max(prev[j], cur[j - 1]))
        prev = cur
    return prev[-1]


def _near_label(name: str, tok: str) -> bool:
    """``tok`` (a header label) is ``name`` with at most one character dropped, in order."""
    if not tok or len(tok) > len(name) + 4 or len(tok) < len(name) - 1:
        return False
    return _lcs(name, tok) >= len(name) - 1


def _same_category(got: str, want: str) -> bool:
    """An axis label that is the outline category or an in-order abbreviation of it ("无人机试点" for
    "无人机配送(试点)", "2026年" for "2026")."""
    if got == want:
        return True
    if not got or not want:
        return False
    short, long_ = sorted((got, want), key=len)
    return len(short) >= 2 and _lcs(short, long_) == len(short)


def audit_toc_body(pkg: Package, *, contract: dict[str, Any] | None = None) -> list[dict[str, Any]]:
    """Hard items for TOC chapters that show nowhere in the body (no divider, no header label, no chapter number)."""
    if not isinstance(contract, dict):
        return []
    outline = contract.get("outline") if isinstance(contract.get("outline"), dict) else {}
    chapters = [str(c).strip() for c in (contract.get("chapters") or outline.get("chapters") or []) if str(c).strip()]
    if len(chapters) < 2:
        return []
    slides = pkg.slides()
    scenes = _scene_map(contract, len(slides))
    toc_nos = [s for s, sc in scenes.items() if sc == "toc" and 1 <= s <= len(slides)]
    if not toc_nos:
        return []
    toc_no = min(toc_nos)
    sw, sh = _slide_size_pt(pkg)
    try:
        from ..rewriter.chapter_numbering import chapter_index_by_slide

        idx = chapter_index_by_slide(contract) or {}
    except Exception:
        idx = {}
    by_slide = {int(k): v for k, v in (idx.get("by_slide") or {}).items() if _int(k) is not None}
    body_text: dict[int, str] = {}
    header_tokens: dict[int, set[str]] = {}
    header_nums: dict[int, set[int]] = {}
    for s_no, part in enumerate(slides, start=1):
        if s_no <= toc_no or scenes.get(s_no) in ("toc", "cover", "closing"):
            continue
        texts: list[str] = []
        toks: set[str] = set()
        nums: set[int] = set()
        for ln, el, bx in _world_shapes(pkg, part):
            if ln != "sp":
                continue
            t = _text_of(el)
            if not t:
                continue
            texts.append(t)
            if bx[1] + bx[3] / 2.0 < 0.25 * sh or scenes.get(s_no) == "section_divider":
                toks.add(_norm(t))
                paras = _para_texts(el)
                for cand in dict.fromkeys(paras + [" ".join(paras)]):
                    k_no = _chapter_no(cand)
                    if k_no is not None:
                        nums.add(k_no)
        body_text[s_no] = _norm(" ".join(texts))
        header_tokens[s_no] = toks
        header_nums[s_no] = nums
    div_slides = [s for s, sc in scenes.items() if sc == "section_divider"]
    missing: list[tuple[int, str]] = []
    for k, name in enumerate(chapters, start=1):
        nn = _norm(name)
        if len(nn) >= 2 and any(nn in txt for txt in body_text.values()):
            continue
        if len(nn) >= 4 and any(_near_label(nn, tok) for toks_s in header_tokens.values() for tok in toks_s):
            continue  # a header label that shortens the chapter name ("问题与反思" -> "问题反思")
        ch_pages = [s for s, ch in by_slide.items() if ch == k and s in body_text] or (
            [] if by_slide else list(body_text)
        )
        if any(k in header_nums.get(s, set()) for s in ch_pages + [d for d in div_slides if d in header_nums]):
            if by_slide or div_slides:
                continue
        missing.append((k, name))
    if not missing:
        return []
    c_slides = _contract_slides(contract)
    label_slots: dict[int, list[str]] = {}
    for s_no in body_text:
        for sl in (c_slides.get(s_no) or {}).get("slots") or []:
            # nav_tab only: a slide_kicker is the page's small header line, often the title's own slot
            if isinstance(sl, dict) and sl.get("role_hint") == "nav_tab":
                label_slots.setdefault(s_no, []).append(str(sl.get("slot_id")))
    names = "、".join(f"第{k}章「{n}」" for k, n in missing[:6])
    pages_hint = ""
    if label_slots:
        demo = []
        for k, name in missing[:3]:
            pg = [s for s, ch in by_slide.items() if ch == k and s in label_slots][:2]
            if pg:
                demo.append(f"第{k}章的第 {'、'.join(map(str, pg))} 页写「{name}」（槽位 {label_slots[pg[0]][0]}）")
        if demo:
            pages_hint = "① 把每页的页眉标签槽写成本章名（不要放进 hide_slots）：" + "；".join(demo) + "，其余页照此；"
    fix = (
        (pages_hint or "")
        + ("②" if pages_hint else "①")
        + " 在 rewrite_spec 顶层 numbering 里把 \"title_prefix\" 改成 \"chapter\"，引擎会给每页标题加本章编号，与目录编号对应；"
        + ("③" if pages_hint else "②")
        + " 或在大纲每章开头加 {\"scene\": \"section_divider\", \"chapter\": k} 过渡页后重新 assemble（母版没有过渡页就加 --max-donors 1）"
    )
    return [{
        "slide": toc_no, "code": "toc_chapter_not_in_body",
        "msg": f"目录列了 {len(chapters)} 章，正文里看不到{names}：没有过渡页，页眉也没有章节标签或章号，目录和正文对不上",
        "fix": fix, "missing": [n for _k, n in missing],
    }]


# ------------------------------------------------------------------------------------------------- 4. chart craft


def _chart_part(pkg: Package, slide_part: str, frame: ET._Element) -> str | None:
    ch = frame.find(f".//{_C}chart")
    rid = ch.get(f"{_R}id") if ch is not None else None
    if not rid:
        return None
    for r in pkg.relationships(slide_part):
        if r["id"] == rid and not r["external"]:
            return r["resolved"] if r["resolved"] in pkg.parts else None
    return None


def _cache_strings(holder: ET._Element | None) -> list[str]:
    if holder is None:
        return []
    pts = sorted(
        ((int(pt.get("idx") or 0), "".join(v.text or "" for v in pt.findall(f"{_C}v"))) for pt in holder.iter(f"{_C}pt")),
        key=lambda x: x[0],
    )
    return [v for _i, v in pts]


def _num(v: Any) -> float | None:
    try:
        return float(str(v).replace(",", "").replace("%", "").strip())
    except (TypeError, ValueError):
        return None


def _first(node: ET._Element, *tags: str) -> ET._Element | None:
    """First child among ``tags`` (c: namespace); explicit None checks, lxml elements without children are falsy."""
    for tag in tags:
        found = node.find(f"{_C}{tag}")
        if found is not None:
            return found
    return None


def _shows_values(node: ET._Element) -> bool:
    for dl in node.iter(f"{_C}dLbls"):
        sv = dl.find(f"{_C}showVal")
        if sv is not None and sv.get("val", "1") in ("1", "true"):
            dele = dl.find(f"{_C}delete")
            if dele is None or dele.get("val") in ("0", "false"):
                return True
    return False


def _outline_page_for_slide(contract: dict[str, Any], s_no: int) -> dict[str, Any] | None:
    ob = contract.get("outline") if isinstance(contract.get("outline"), dict) else None
    if not ob or not isinstance(ob.get("pages"), list):
        return None
    pm = ob.get("page_map")
    if isinstance(pm, dict) and pm:
        for k, v in pm.items():
            if _int(v) == s_no and _int(k) is not None and 1 <= int(k) <= len(ob["pages"]):
                pg = ob["pages"][int(k) - 1]
                return pg if isinstance(pg, dict) else None
        return None
    if 1 <= s_no <= len(ob["pages"]):
        pg = ob["pages"][s_no - 1]
        return pg if isinstance(pg, dict) else None
    return None


def audit_chart_craft(pkg: Package, *, contract: dict[str, Any] | None = None) -> list[dict[str, Any]]:
    """Review items for charts: value labels wider than their bar slot, category labels that are not the outline's,
    visible charts without data."""
    slides = pkg.slides()
    sw, _sh = _slide_size_pt(pkg)
    k_eq = 960.0 / max(1.0, sw)
    items: list[dict[str, Any]] = []
    for s_no, part in enumerate(slides, start=1):
        frames = [(el, bx) for ln, el, bx in _world_shapes(pkg, part) if ln == "graphicFrame"]
        n_chart = 0
        for el, bx in frames:
            cp = _chart_part(pkg, part, el)
            if cp is None:
                continue
            n_chart += 1
            try:
                root = pkg.xml(cp)
            except Exception:
                continue
            plot = root.find(f".//{_C}plotArea")
            if plot is None:
                continue
            sers = list(plot.iter(f"{_C}ser"))
            vals = [
                [f for f in (_num(v) for v in _cache_strings(_first(s, "val", "yVal"))) if f is not None]
                for s in sers
            ]
            cats = _cache_strings(sers[0].find(f"{_C}cat")) if sers else []
            if bx[2] < 120 or bx[3] < 70:
                continue  # decorative mini chart
            if not sers or not any(vals) or all(abs(v) < 1e-12 for vs in vals for v in vs):
                items.append({
                    "slide": s_no, "code": "chart_without_data", "chart_idx": n_chart - 1,
                    "msg": f"第 {s_no} 页第 {n_chart} 张图表没有数据（没有系列或全是 0），渲染出来是空图",
                    "fix": f"在 rewrite_spec 第{s_no}页 charts.{n_chart - 1} 填大纲这页的 data（categories + series values）；这页不需要图表就把 {n_chart - 1} 写进 hide_charts，留空洞时再 swap-slide",
                })
                continue
            # value labels wider than their category slot (bar / column charts)
            bar = _first(plot, "barChart", "bar3DChart")
            if bar is not None and _shows_values(bar) and cats:
                bar_dir = bar.find(f"{_C}barDir")
                horizontal = bar_dir is not None and bar_dir.get("val") == "bar"
                grouping = bar.find(f"{_C}grouping")
                stacked = grouping is not None and grouping.get("val") in ("stacked", "percentStacked")
                n_ser = 1 if stacked else max(1, len([v for v in vals if v]))
                lbl_sz = None
                for dl in bar.iter(f"{_C}dLbls"):
                    d = dl.find(f".//{_A}defRPr")
                    if d is not None and (d.get("sz") or "").isdigit():
                        lbl_sz = int(d.get("sz")) / 100.0
                        break
                lbl_pt = (lbl_sz or 10.0)
                fmt_len = max((len(f"{v:g}") for vs in vals for v in vs), default=1)
                label_w = fmt_len * lbl_pt * 0.58 + 2.0
                span = (bx[3] if horizontal else bx[2]) * 0.78
                slot = span / max(1, len(cats)) / n_ser
                need = lbl_pt * 1.15 if horizontal else label_w
                if slot < need * 0.95:
                    items.append({
                        "slide": s_no, "code": "chart_value_label_overlap", "chart_idx": n_chart - 1,
                        "msg": (
                            f"第 {s_no} 页第 {n_chart} 张图表数值标签挤在一起：{len(cats)} 类 x {n_ser} 组，每根柱只有约 {slot:.0f}pt 宽，"
                            f"标签要 {need:.0f}pt，会相互重叠或压住柱子"
                        ),
                        "fix": (
                            f"在 rewrite_spec 第{s_no}页 charts.{n_chart - 1} 里三选一：减少类别或系列（每张图 ≤{max(2, int(span / max(1.0, need) / n_ser))} 类）；"
                            "写 \"hide_data_labels\": true 并把关键数字写进旁边的文字槽；数值改用更短的单位（如 1.2万）"
                        ),
                    })
            # category labels vs the outline data
            if isinstance(contract, dict) and cats:
                page = _outline_page_for_slide(contract, s_no)
                # `data` is one block or a list (one block per chart): compare with the block whose numbers this
                # chart carries (ties -> the block at this chart's position).
                pool = [v for vs in vals for v in vs]
                data, want, want_vals, best = None, [], [], -1.0
                for bi, blk in enumerate(_page_data_blocks(page) if isinstance(page, dict) else []):
                    b_cats = [str(c).strip() for c in blk.get("categories") or []]
                    b_vals = [
                        f for s in (blk.get("series") or []) if isinstance(s, dict)
                        for f in (_num(v) for v in s.get("values") or []) if f is not None
                    ]
                    if len(b_cats) < 2 or not b_vals:
                        continue
                    share = sum(
                        1 for v in b_vals if any(abs(v - p) <= max(1e-9, 1e-6 * abs(v)) or abs(v / 100 - p) < 1e-9 for p in pool)
                    ) / len(b_vals) + (0.001 if bi == n_chart - 1 else 0.0)
                    if share > best:
                        data, want, want_vals, best = blk, b_cats, b_vals, share
                if len(want) >= 2:
                    is_outline_chart = bool(want_vals) and best >= 0.6
                    got_n = [_norm(c) for c in cats]
                    want_n = [_norm(c) for c in want]
                    if is_outline_chart and (
                        len(got_n) != len(want_n) or not all(_same_category(g, w) for g, w in zip(got_n, want_n))
                    ):
                        items.append({
                            "slide": s_no, "code": "chart_category_mismatch", "chart_idx": n_chart - 1,
                            "msg": (
                                f"第 {s_no} 页第 {n_chart} 张图表的类别标签是「{'、'.join(cats[:5])}」，大纲 data 是「{'、'.join(want[:5])}」，"
                                "轴标签和数据对不上"
                            ),
                            "fix": (
                                f"在 rewrite_spec 第{s_no}页 charts.{n_chart - 1} 写 \"categories\": "
                                f"{json.dumps(want[:12], ensure_ascii=False)}（与 series values 一一对应），然后重新 rewrite"
                            ),
                        })
        _ = k_eq
    return items


# --------------------------------------------------------------------------------------------------- orchestrator


def run_gate_checks(
    pkg: Package,
    *,
    contract: dict[str, Any] | None = None,
    render_dir: str | Path | None = None,
    spec: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """All gate checks of one finished deck. Each check fails soft (its error is recorded, the others still run).

    ``spec`` (the filled rewrite_spec) is optional: with it the type-size fixes quote each slot's own text and name
    the page's ``_title_plan.headline_slot``."""
    review: list[dict[str, Any]] = []
    hard: list[dict[str, Any]] = []
    metrics: dict[str, Any] = {}
    errors: dict[str, str] = {}
    spec_d = spec if isinstance(spec, dict) else None
    if render_dir is not None and Path(render_dir).is_dir():
        try:
            emp, m = detect_empty_areas(pkg, render_dir, contract=contract, spec=spec_d)
            review.extend(emp)
            metrics["empty_area"] = m
        except Exception as exc:  # noqa: BLE001 - one failing check must not sink the verdict
            errors["empty_area"] = f"{type(exc).__name__}: {exc}"[:200]
    try:
        review.extend(audit_readability(pkg, contract=contract, spec=spec_d))
    except Exception as exc:  # noqa: BLE001
        errors["readability"] = f"{type(exc).__name__}: {exc}"[:200]
    for name, fn in (("charts", audit_chart_craft),):
        try:
            review.extend(fn(pkg, contract=contract))
        except Exception as exc:  # noqa: BLE001
            errors[name] = f"{type(exc).__name__}: {exc}"[:200]
    try:  # chart readability (critic/chart_checks.py): unreadable axes are hard, the rest review
        from .chart_checks import audit_chart_readability

        ch_r = audit_chart_readability(pkg, contract=contract, spec=spec_d, render_dir=render_dir)
        review.extend(ch_r["review"])
        hard.extend(ch_r["hard"])
    except Exception as exc:  # noqa: BLE001
        errors["chart_readability"] = f"{type(exc).__name__}: {exc}"[:200]
    try:
        hard.extend(audit_toc_body(pkg, contract=contract))
    except Exception as exc:  # noqa: BLE001
        errors["toc_body"] = f"{type(exc).__name__}: {exc}"[:200]
    try:  # round 3 (critic/gate_round3.py): ghosting, strokes over text, header/nav vs TOC, emblem, donor, markers
        from .gate_round3 import run_round3_checks

        r3_review, r3_err = run_round3_checks(pkg, contract=contract, spec=spec_d, render_dir=render_dir)
        review.extend(r3_review)
        errors.update({f"round3.{k}": v for k, v in r3_err.items()})
    except Exception as exc:  # noqa: BLE001
        errors["round3"] = f"{type(exc).__name__}: {exc}"[:200]
    try:  # round 4 (critic/gate_round4.py): template sample images, cut cover title, text wall, table / spread type
        from .gate_round4 import run_round4_checks

        r4_review, r4_err = run_round4_checks(pkg, contract=contract, spec=spec_d, render_dir=render_dir)
        review.extend(r4_review)
        errors.update({f"round4.{k}": v for k, v in r4_err.items()})
    except Exception as exc:  # noqa: BLE001
        errors["round4"] = f"{type(exc).__name__}: {exc}"[:200]
    out: dict[str, Any] = {"review": review, "hard": hard, "metrics": metrics}
    if errors:
        out["errors"] = errors
    return out

"""Rebuild ``src/openppt/data/donor_style_v1.json``: the colour, stage luminance and photo share of every page of the
flagship vault, which the planner compares before it borrows a TOC / divider / closing page from another template
(``scene_bank.donor_style``).

    PYTHONPATH=src python scripts/build_donor_style.py --style <dir of Dxxx.json> [--sheets <dir of Dxxx_sheet.jpg>]
        [--review scripts/anchor_pool_review.json]

* ``--style``: one ``Dxxx.json`` per vault deck from the Colab measuring job (``python-pptx`` over ``decks_full``):
  every picture covering >= 2 % of a slide (the slide's own and its layout's when master shapes show; pictures,
  also inside groups, and shapes filled with a picture) with its area,
  opaque share and photo metrics (distinct 4-bit colours, hue entropy, ``palette_design._detail_share``). A picture
  counts as a photo when its visible area is >= 2 % of the slide and it has >= 250 distinct colours with some detail,
  or >= 90 with a lot of detail (a duotone-tinted photo).
* ``--sheets``: the vault's preview sheets (``previews/decks/Dxxx_sheet.jpg``, 4 thumbnails a row). Each page's
  rendered thumbnail gives its mean luminance and dominant hue (OKLCH hue of the chromatic pixels), which is what
  the eye sees, also for templates whose colour lives in pictures rather than in theme colours.

Per deck: ``hue`` / ``chroma`` (dominant hue over the content pages, chroma = mean of the chromatic pixels),
``lum`` (median luminance of the content pages) and ``pages``: ``{p: [lum, hue | null, chroma, photo]}``.
"""
from __future__ import annotations

import argparse
import json
import math
import sys
from pathlib import Path

import numpy as np

REPO = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(REPO / "src"))

import openppt.cli  # noqa: E402,F401  (import order: breaks the scene_bank <-> rewriter cycle)
from openppt.scene_bank.flagship_catalog import load_flagship_catalog  # noqa: E402

# Preview sheet grid: 4 thumbnails a row, 360 x 202 px, first row at y = 80, row pitch 236, column pitch 370.
_COL_X, _ROW_Y, _COL_P, _ROW_P, _W, _H, _M = 10, 80, 370, 236, 360, 202, 10
_M1 = np.array([[0.4122214708, 0.5363325363, 0.0514459929], [0.2119034982, 0.6806995451, 0.1073969566],
                [0.0883024619, 0.2817188376, 0.6299787005]])
_M2 = np.array([[0.2104542553, 0.7936177850, -0.0040720468], [1.9779984951, -2.4285922050, 0.4505937099],
                [0.0259040371, 0.7827717662, -0.8086757660]])


def is_photo(p: dict) -> float:
    """Visible area of a picture that is a photo (0 when it is a flat graphic, icon, gradient or texture)."""
    if "uniq" not in p:
        return 0.0
    eff = float(p.get("area") or 0.0) * float(p.get("opaque", 1.0) or 0.0)
    if eff < 0.02:  # a row of small thumbnails adds up: each counts from 2 % of the slide
        return 0.0
    u, det = int(p.get("uniq") or 0), float(p.get("detail") or 0.0)
    if (u >= 250 and det >= 0.05) or (u >= 90 and det >= 0.15):
        return eff
    # A framed opaque picture (not a page backdrop) with many colours: a soft / dark photo the detail test misses.
    framed = float(p.get("area") or 0.0) <= 0.6 and float(p.get("opaque", 1.0) or 0.0) >= 0.95
    return eff if framed and u >= 120 else 0.0


def _thumb_stats(px: np.ndarray) -> tuple[float, float | None, float]:
    """(mean relative luminance, dominant OKLCH hue of chromatic pixels or None, their mean chroma)."""
    rgb = px.reshape(-1, 3).astype(np.float64) / 255.0
    lin = np.where(rgb <= 0.04045, rgb / 12.92, ((rgb + 0.055) / 1.055) ** 2.4)
    lum = float((lin @ np.array([0.2126, 0.7152, 0.0722])).mean())
    lab = np.cbrt(lin @ _M1.T) @ _M2.T
    c = np.hypot(lab[:, 1], lab[:, 2])
    ch = c > 0.05
    if ch.sum() < 0.04 * len(c):
        return lum, None, 0.0
    h = (np.degrees(np.arctan2(lab[ch, 2], lab[ch, 1])) + 360.0) % 360.0
    w = c[ch]
    bins = np.bincount((h // 10).astype(int) % 36, weights=w, minlength=36)
    sm = bins + 0.5 * np.roll(bins, 1) + 0.5 * np.roll(bins, -1)
    b = int(np.argmax(sm))
    sel = np.abs(((h - (b * 10 + 5)) + 180.0) % 360.0 - 180.0) <= 25.0
    ang = math.degrees(math.atan2(float((w[sel] * np.sin(np.radians(h[sel]))).sum()),
                                  float((w[sel] * np.cos(np.radians(h[sel]))).sum()))) % 360.0
    return lum, round(ang, 1), round(float(w.mean()), 4)


def sheet_pages(sheet: Path, n: int) -> dict[int, tuple[float, float | None, float]]:
    from PIL import Image

    im = np.asarray(Image.open(sheet).convert("RGB"))
    out = {}
    for k in range(n):
        r, c = divmod(k, 4)
        x0, y0 = _COL_X + c * _COL_P, _ROW_Y + r * _ROW_P
        if y0 + _H > im.shape[0]:
            break
        out[k + 1] = _thumb_stats(im[y0 + _M:y0 + _H - _M, x0 + _M:x0 + _W - _M])
    return out


def _circ_mean(hues: list[tuple[float, float]]) -> float | None:
    if not hues:
        return None
    sx = sum(w * math.cos(math.radians(h)) for h, w in hues)
    sy = sum(w * math.sin(math.radians(h)) for h, w in hues)
    return round(math.degrees(math.atan2(sy, sx)) % 360.0, 1) if (sx or sy) else None


def build(style_dir: Path, sheets_dir: Path | None, veto: dict | None = None) -> dict:
    """``veto``: ``{code: {"pages": [p, ...], "why": str}}`` from the review (``donor_veto``), pages a visual review
    ruled out as borrowed structure pages for every anchor (a near-empty pale closing, a brand motif ...)."""
    decks = {}
    for cat in load_flagship_catalog():
        code = cat["code"]
        f = style_dir / f"{code}.json"
        st = json.loads(f.read_text(encoding="utf-8")) if f.is_file() else {}
        slides = {int(s["p"]): s for s in st.get("slides") or []}
        n = int(cat.get("n") or len(slides) or 0)
        shots = sheet_pages(sheets_dir / f"{code}_sheet.jpg", n) if sheets_dir and (sheets_dir / f"{code}_sheet.jpg").is_file() else {}
        struct = {cat.get("toc"), cat.get("closing"), 1, *(cat.get("dividers") or [])} - {None}
        pages, lums, hues = {}, [], []
        for p in range(1, n + 1):
            lum, hue, chroma = shots.get(p, (None, None, 0.0))
            photo = round(min(1.0, sum(is_photo(x) for x in (slides.get(p) or {}).get("pics") or [])), 3)
            if lum is None and p in slides and slides[p].get("lum") is not None:
                lum = float(slides[p]["lum"])  # no thumbnail: the XML estimate
            pages[str(p)] = [round(lum, 4) if lum is not None else None, hue, chroma, photo]
            if p not in struct and lum is not None:
                lums.append(lum)
                if hue is not None:
                    hues.append((hue, chroma))
        chromas = [c for _, c in hues]
        decks[code] = {
            "id": cat.get("id"),
            "hue": _circ_mean(hues),
            "chroma": round(float(np.median(chromas)), 4) if chromas else 0.0,
            "lum": round(float(np.median(lums)), 4) if lums else None,
            "pages": pages,
        }
        v = (veto or {}).get(code) or {}
        if v.get("pages"):
            decks[code]["veto"] = {str(int(x)): str(v.get("why") or "复核否决") for x in v["pages"]}
    return {
        "version": 1,
        "source": "每页渲染缩略图（金库预览图）的亮度 / 主色相 + python-pptx 量出的照片面积（照片 = 可见面积 >= 5% 且色彩丰富、有细节的位图，含图片填充的形状）；veto = 渲染复核否决的借页",
        "decks": decks,
    }


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--style", required=True)
    ap.add_argument("--sheets", default=None)
    ap.add_argument("--review", default=None, help="anchor_pool_review.json (its donor_veto pages)")
    ap.add_argument("-o", "--output", default=str(REPO / "src" / "openppt" / "data" / "donor_style_v1.json"))
    a = ap.parse_args()
    veto = json.loads(Path(a.review).read_text(encoding="utf-8")).get("donor_veto") if a.review else None
    data = build(Path(a.style), Path(a.sheets) if a.sheets else None, veto)
    body = ",\n".join(f"{json.dumps(k)}:{json.dumps(v, ensure_ascii=False, separators=(',', ':'))}" for k, v in data["decks"].items())
    head = {k: v for k, v in data.items() if k != "decks"}
    text = json.dumps(head, ensure_ascii=False)[:-1] + ',"decks":{\n' + body + "\n}}\n"
    json.loads(text)
    Path(a.output).write_text(text, encoding="utf-8")
    print(json.dumps({"written": a.output, "decks": len(data["decks"]),
                      "no_hue": [k for k, v in data["decks"].items() if v["hue"] is None]}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

"""Colour, stage brightness and photo share of every flagship vault page (package data ``data/donor_style_v1.json``,
built by ``scripts/build_donor_style.py``) and the check the planner runs before it borrows a TOC / divider /
closing page from another template.

A borrowed structure page is re-shelled onto the anchor's background, so what has to match is what it brings along:
its graphics and type (colour), the stage they were designed for (a page made for a dark stage carries light text)
and its pictures. ``structure_donor_verdict`` keeps a donor page only when

* it carries no photo (``photo`` = visible area of photographic pictures, picture-filled shapes included, at most
  ``PHOTO_MAX`` of the slide: a tractor, a drone over fields or a portrait on a borrowed TOC is always foreign);
* its dominant hue is within ``HUE_TOL`` degrees of the anchor's (both measured on the rendered thumbnails, OKLCH
  hue of the chromatic pixels; the theme colours alone miss templates whose colour lives in pictures);
* it was made for the same stage: a dark page (mean luminance < ``DARK``) never goes onto a light anchor (>
  ``LIGHT``) and vice versa;
* its imagery style (party red, fields, ink / guochao, neon stage) is one the anchor already has;
* a render review has not vetoed it (``veto``: e.g. a near-empty pale closing or a brand motif, from
  ``scripts/anchor_pool_review.json`` ``donor_veto``).
* it is not far busier than the anchor's own pages (``vec`` vector shapes of the slide bank), its biggest type is
  not far bigger than the anchor's cover title, and it brings no brush / calligraphy display face the anchor lacks
  (``bank_style_verdict``);
* for a pool anchor, the review's settlement of that page comes first (``reviewed_supply``): 母版页合成 means the
  anchor's own page is composed and nothing is borrowed, 借同色系 X means only X is borrowed.

The same check runs when the assembler hot-swaps a structure page in from another template
(``scene_validator._find_verified_replacement_slide``).

No data for either deck (a custom template, an older bank) means no verdict: the planner's own family and
polarity rules decide alone. When no donor passes, the planner falls back to the anchor's own page restyled
(``anchor_synth`` TOC / closing) or omits the divider.
"""

from __future__ import annotations

import json
import re
from functools import lru_cache
from pathlib import Path
from typing import Any, Mapping

DONOR_STYLE_PATH = Path(__file__).resolve().parents[1] / "data" / "donor_style_v1.json"
HUE_TOL = 30.0
PHOTO_MAX = 0.04
DARK = 0.25
LIGHT = 0.40
MIN_CHROMA = 0.04
_STYLE_TAGS = {"红色党建": "party", "田园乡村": "rural", "国潮非遗": "heritage"}
_FX_STYLES = frozenset({"科技光效", "3D立体舞台"})


@lru_cache(maxsize=2)
def _load(path_str: str) -> dict[str, Any]:
    try:
        data = json.loads(Path(path_str).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {"by_code": {}, "by_id": {}}
    decks = data.get("decks") if isinstance(data, dict) else None
    by_code = {str(k): v for k, v in (decks or {}).items() if isinstance(v, dict)}
    by_id = {str(v["id"]): v for v in by_code.values() if v.get("id")}
    return {"by_code": by_code, "by_id": by_id}


def deck_style(deck: Mapping[str, Any], *, path: str | Path | None = None) -> dict[str, Any] | None:
    """The measured record of a bank deck (by its id, catalog code or catalog name), or None."""
    data = _load(str(path or DONOR_STYLE_PATH))
    hit = data["by_id"].get(str(deck.get("id") or ""))
    if hit is None:
        code = str(deck.get("code") or "")
        if not code:
            ent = _catalog(deck)
            code = str((ent or {}).get("code") or "")
        hit = data["by_code"].get(code)
    return hit


def _catalog(deck: Mapping[str, Any]) -> dict[str, Any] | None:
    from .flagship_catalog import catalog_entry  # noqa: PLC0415

    try:
        return catalog_entry(dict(deck))
    except Exception:  # noqa: BLE001 - no catalog: no imagery verdict
        return None


def _hue_diff(a: float, b: float) -> float:
    d = abs(float(a) - float(b)) % 360.0
    return min(d, 360.0 - d)


def _stage(lum: float | None) -> str:
    if lum is None:
        return ""
    return "dark" if lum < DARK else ("light" if lum > LIGHT else "")


def imagery_styles(deck: Mapping[str, Any]) -> set[str]:
    """Imagery styles of a deck from its catalog style tags: party / rural / heritage, ``fx`` for a dark neon /
    3D-stage look."""
    ent = _catalog(deck) or {}
    style = {str(s) for s in ent.get("style") or []}
    tags = {_STYLE_TAGS[s] for s in style if s in _STYLE_TAGS}
    if style & _FX_STYLES and str(ent.get("polarity") or "") == "深底":
        tags.add("fx")
    return tags


_SUPPLY_KEYS = {"toc": "toc", "closing": "closing", "section_divider": "dividers"}


def reviewed_supply(anchor: Mapping[str, Any], scene: str | None) -> str | None:
    """What the anchor-pool review settled for this anchor's missing ``scene`` page: ``"compose"`` (the anchor's own
    page restyled = 母版页合成 / the nav bar, rendered native), the donor template name (``借同色系 <name>``), or None
    (no pool record / nothing reviewed: the measured checks decide)."""
    key = _SUPPLY_KEYS.get(str(scene or ""))
    if not key:
        return None
    code = str(anchor.get("code") or (_catalog(anchor) or {}).get("code") or "")
    if not code:
        return None
    from .anchor_pool import pool_entry  # noqa: PLC0415 - lazy: anchor_pool imports the planners lazily as well

    rec = pool_entry(code, "flagship_3d")
    if not rec:
        return None
    sup = str((rec.get("supplied") or {}).get(key) or "")
    if not sup:
        return "compose" if key == "toc" and "目录导航栏代替" in (rec.get("reasons") or []) else None
    if "合成" in sup:
        return "compose"
    m = re.match(r"借同色系\s*(.+)$", sup)
    return m.group(1).strip() if m else None


# Bank-measured style of a structure page (``slides[]`` of the slide bank: ``vec`` vector shapes, ``max_pt`` biggest
# type, ``giant`` display characters; ``fonts`` of the deck). A borrowed page may not be far busier, shout in far
# bigger type or bring a brush / calligraphy display face the anchor never uses (a 3D cone, orange balls and a
# 239 pt 云峰飞云体 「致谢」 on a flat 80 pt sans deck).
VEC_FLOOR = 60
VEC_RATIO = 2.5
PT_RATIO = 1.8
PT_FLOOR = 60.0
_BRUSH_FONT_WORDS = ("书法", "行楷", "手书", "字迹", "飞云", "书体", "毛笔", "草书", "隶书", "魏碑", "行书", "镇魂")


def _bank_slide(deck: Mapping[str, Any], page: int) -> Mapping[str, Any] | None:
    return next((s for s in deck.get("slides") or [] if isinstance(s, Mapping) and int(s.get("p") or 0) == int(page)), None)


def _brush_fonts(deck: Mapping[str, Any]) -> list[str]:
    return [str(f) for f in deck.get("fonts") or [] if any(w in str(f) for w in _BRUSH_FONT_WORDS)]


def bank_style_verdict(anchor: Mapping[str, Any], donor: Mapping[str, Any], page: int) -> tuple[bool, str]:
    """``(ok, reason)`` from the slide-bank measures (decoration density, type size, display face); no bank slides
    for either deck = no verdict."""
    ds = _bank_slide(donor, page)
    a_slides = [s for s in anchor.get("slides") or [] if isinstance(s, Mapping)]
    if not ds or not a_slides:
        return True, ""
    vecs = sorted(int(s.get("vec") or 0) for s in a_slides)
    cov = _bank_slide(anchor, 1) or {}
    lim = max(VEC_FLOOR, VEC_RATIO * vecs[len(vecs) // 2], VEC_RATIO * int(cov.get("vec") or 0))
    vec = int(ds.get("vec") or 0)
    if vec > lim:
        return False, f"借页装饰太密（{vec} 个矢量形状，母版同类页上限 {lim:.0f}）"
    a_pt = max([float(cov.get("max_pt") or 0.0)] + [float(s.get("max_pt") or 0.0) for s in a_slides
                                                   if s.get("scene") in ("toc", "section_divider", "closing")])
    d_pt = float(ds.get("max_pt") or 0.0)
    if a_pt > 0 and d_pt > PT_RATIO * max(a_pt, PT_FLOOR):  # a cover title drawn as a picture reads as tiny type
        return False, f"借页大字 {d_pt:.0f}pt，母版封面最大 {a_pt:.0f}pt，字号气质不一致"
    big = int((ds.get("buckets") or {}).get("giant") or 0) >= 2 or d_pt >= 100.0
    brush = _brush_fonts(donor)
    if big and brush and not _brush_fonts(anchor):
        return False, f"借页用书法/手写大字（{brush[0]}），母版没有这类字体"
    return True, ""


def structure_donor_verdict(
    anchor: Mapping[str, Any],
    donor: Mapping[str, Any],
    page: int,
    *,
    scene: str | None = None,
    path: str | Path | None = None,
) -> tuple[bool, str]:
    """``(ok, reason)`` for borrowing page ``page`` of ``donor`` as a TOC / divider / closing (``scene``) of
    ``anchor``. With ``scene``, the pool review comes first: a page it settled as the anchor's own composition is
    never borrowed, a page it settled on one donor template is borrowed only from that template (and trusted: its
    renders were judged); otherwise the measured checks below run, the bank ones included."""
    rev = reviewed_supply(anchor, scene) if scene else None
    if rev == "compose":
        return False, "复核结论：这页用本模板自己的页合成更协调，不借外来页"
    if rev and rev not in str(donor.get("name") or ""):
        return False, f"复核结论：这页只借 {rev}"
    if not rev:
        ok, why = bank_style_verdict(anchor, donor, page)
        if not ok:
            return False, why
    a, d = deck_style(anchor, path=path), deck_style(donor, path=path)
    if not a or not d:
        return True, ""
    veto = (d.get("veto") or {}).get(str(int(page)))
    if veto:
        return False, f"借页复核否决：{veto}"
    pg = (d.get("pages") or {}).get(str(int(page)))
    if not isinstance(pg, list) or len(pg) < 4:
        return True, ""
    lum, hue, chroma, photo = pg[0], pg[1], float(pg[2] or 0.0), float(pg[3] or 0.0)
    if photo > PHOTO_MAX:
        return False, f"借页带照片（占页面 {photo:.0%}）"
    s_a, s_d = _stage(a.get("lum")), _stage(lum)
    if s_a and s_d and s_a != s_d:
        return False, f"借页是{'深' if s_d == 'dark' else '浅'}底设计，母版是{'深' if s_a == 'dark' else '浅'}底"
    p_h, p_c = (hue, chroma) if hue is not None else (d.get("hue"), float(d.get("chroma") or 0.0))
    a_h, a_c = a.get("hue"), float(a.get("chroma") or 0.0)
    if a_h is not None and p_h is not None and a_c >= MIN_CHROMA and p_c >= MIN_CHROMA:
        diff = _hue_diff(a_h, p_h)
        if diff > HUE_TOL:
            return False, f"主色相差 {diff:.0f}°（母版 {a_h:.0f}°，借页 {p_h:.0f}°）"
    extra = imagery_styles(donor) - imagery_styles(anchor)
    if extra:
        names = {"party": "红色党建", "rural": "田园乡村", "heritage": "国潮非遗", "fx": "霓虹光效"}
        return False, "借页意象（" + "、".join(names[t] for t in sorted(extra)) + "）母版没有"
    return True, ""

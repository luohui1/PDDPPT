"""Template health: what a downloaded template gets wrong that the engine cannot repair.

Measured once per deck from its slot contract (``extract_slot_contract``) plus one raw pass over the slide, layout
and master XML (no media decoding, no rendering). Not wired into planning yet.

Only defects the engine cannot fix are scored. Template text (filler, brand names in text boxes, headers, numbering
the spec builder rewrites), structure completeness (``missing_structure_penalty``), photo fit (``photo_fit_delta``)
and donor content photos (hidden by default in the spec) are the engine's job and are not counted again here. Help /
instruction pages never reach the output (``_is_instruction_or_help_slide``), so they are skipped, not penalised.

Signals, all on placeable (non-help) pages:

- ``frames``: empty picture frames the engine cannot fill: a picture-fill mask left without its photo (``Picture 3``,
  ``图片 1-mask``: an opaque shape, not a picture), a flat single-colour image standing in for a photo, or an empty
  ``<p:ph type="pic">``. The engine only replaces real pictures, so these stay blank boxes.
- ``lowres``: low-resolution detailed images the output keeps (backdrops, decorative renders), blurry on screen.
- ``brand``: vendor / studio branding (``亮亮图文``, ``公众号`` ...) baked into a layout or master that the page shows.
  The rewriter only scrubs layout / master text matching ``MASTER_WATERMARK_RE``; brand text in the page's own text
  boxes is rewritten like any template text (and audited as ``donor_text_leak``), so it is not counted.
- ``domain``: domain-locked pages: certificate / patent walls, portrait grids, and maps in scientific decks (no
  scientific scene asks for a map). Usable only when the topic has such material.
- ``divider``: numbered chapter dividers that do not share one style, so a deck with several chapters mixes them.
- ``numbers``: chapter numbers on TOC / divider pages drawn as curves or pictures, which renumbering cannot reach.

Score = 100 minus the capped penalties of ``SIGNAL_WEIGHTS`` (points per unit share, cap). The weights follow how
badly one affected page hurts a generated deck, not a fit to reference decks:

- ``frames`` 100/60: an empty frame makes its page unusable as it stands, so the share of such pages is the expected
  share of broken pages in a generated deck.
- ``brand`` 50/20: a certain leak of someone else's brand, usually small corner or footer text.
- ``lowres`` 40/15: the page still works but looks blurry.
- ``domain`` 25/10: the page is safe only when the topic happens to have certificates / portraits / map data.
- ``divider`` 24/12 per unit of inconsistency (1 - share of numbered dividers in the largest same-style group).
- ``numbers`` 20/20 per share of chapter pages (TOC + numbered dividers) whose numbers are graphics.
"""
from __future__ import annotations

import hashlib
from pathlib import Path
import re
from typing import Any, Iterable, Mapping, Sequence
import zipfile

from lxml import etree as ET

from ..ooxml.package import A_NS, P_NS, R_NS
from ..privacy.sanitizer import CNVPR_VENDOR_RE, MASTER_WATERMARK_RE
from ..rewriter.slot_contract import (
    _CLOSING_PHRASE_RE,
    _TOC_SLIDE_TRIGGER_TOKENS,
    _iter_tree_world,
    _rels_path,
    _resolve_rel,
    _slide_paths_and_size,
    cjk_units,
    is_chapter_number_text,
)

# Bump when a detector or a weight changes: stored health with another ``hv`` is stale.
HEALTH_VERSION = 1

# signal -> (points per unit share, cap)
SIGNAL_WEIGHTS: dict[str, tuple[float, float]] = {
    "frames": (100.0, 60.0),
    "brand": (50.0, 20.0),
    "lowres": (40.0, 15.0),
    "domain": (25.0, 10.0),
    "divider": (24.0, 12.0),
    "numbers": (20.0, 20.0),
}
SIGNALS: tuple[str, ...] = tuple(SIGNAL_WEIGHTS)

SIGNAL_LABELS_ZH: dict[str, str] = {
    "frames": "空图片框",
    "brand": "第三方品牌字样",
    "lowres": "低清图片",
    "domain": "专用版式页",
    "divider": "过渡页样式不统一",
    "numbers": "章节编号是图形",
}
_SIGNAL_EFFECT_ZH: dict[str, str] = {
    "frames": "引擎无法往里填图，成稿会留空框",
    "brand": "写在版式/母版里，改写改不到，成稿会带别家品牌",
    "lowres": "全屏放映发糊",
    "domain": "只适合有证书/人像/地图素材的主题",
    "divider": "多章节时成稿过渡页风格混杂",
    "numbers": "重新编号改不到，章节号会错",
}

_KEPT_PIC_ROLES = frozenset({"backdrop_photo", "donor_backdrop_overlay", "decor_or_icon"})
_VECTOR_MEDIA_RE = re.compile(r"\.(?:emf|wmf|svg)$", re.IGNORECASE)
_LOWRES_DPI = 64.0
_LOWRES_DPI_FULL_BLEED = 40.0
_LOWRES_MIN_AREA = 0.04
_LOWRES_MIN_DETAIL = 4.0  # contract ``grad_vis``: smooth glows and gradients upscale without visible blur
_FULL_BLEED_AREA = 0.6

# Shape names of picture containers: PowerPoint / WPS picture names and iSlide picture-fill masks ("图片 1-mask").
_PIC_NAME_RE = re.compile(r"(picture|\bpic\b|图片|照片|photo|image|\bimg\b|占位|placeholder|-mask\b)", re.IGNORECASE)
_FRAME_MIN_AREA = 0.015
_FRAME_MAX_AREA = 0.5
_FRAME_MIN_SIDE = 30.0
_FLAT_MAX_DETAIL = 0.15
_FLAT_MAX_ALPHA = 0.05

# Outlined ("converted to curves") text keeps the text box's name; a picture of a number is usually named after it.
_TEXTBOX_NAME_RE = re.compile(r"^(?:文本框|文本|text\s*box|textbox|text|标题|副标题|title|subtitle)\s*\d*$", re.IGNORECASE)
_NUMBER_NAME_RE = re.compile(
    r"^(?:(?:part|no\.?|ch)\s*)?0?\d{1,2}(?:\.(?:png|jpe?g|gif|bmp))?$|^[一二三四五六七八九十壹贰叁肆伍]$|数字|序号|编号|number",
    re.IGNORECASE,
)
_CHAPTER_PREFIX_RE = re.compile(
    r"^\s*(?:第\s*[一二三四五六七八九十\d]+\s*(?:部分|章|节|篇)|(?:PART|CHAPTER)\s*0?\d|0?\d{1,2}\s*[.、．]|[一二三四五六七八九十]+\s*、)",
    re.IGNORECASE,
)
_CLOSING_START_RE = re.compile(r"^(?:感谢|谢谢|致谢|敬请|THANK|Q\s*&\s*A)", re.IGNORECASE)

# Domain-locked walls: a grid of same-size photo slots under certificate / patent / team wording. With only the weaker
# wording (专利 / 荣誉 ...) the frames must be document-shaped (portrait), else they are ordinary activity photos.
_CERT_STRONG_RE = re.compile(r"(证书|奖状|荣誉墙|certificate)", re.IGNORECASE)
_CERT_WEAK_RE = re.compile(r"(专利|获奖|荣誉|奖项|资质)")
_WALL_MIN_SIDE = 50.0
_PERSON_RE = re.compile(
    r"(团队成员|核心成员|核心团队|团队介绍|团队简介|主要成员|成员介绍|指导老师|指导教师|导师介绍|导师简介|个人简介|项目负责人"
    r"|申报人|博士生导师|硕士生导师|人物介绍)"
)
_CHROME_ROLES = frozenset({"nav_tab", "footer"})
_MAP_NAME_RE = re.compile(r"(地图|\bmap\b|中国|china|world|世界|省份|province)", re.IGNORECASE)
_MAP_MIN_PATHS = 25


def _box(v: Any) -> list[float]:
    return [float(x or 0.0) for x in (list(v or []) + [0.0, 0.0, 0.0, 0.0])[:4]]


def _overlap_frac(a: Sequence[float], b: Sequence[float]) -> float:
    """Share of ``a``'s area covered by ``b``."""
    ix = max(0.0, min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0]))
    iy = max(0.0, min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1]))
    return (ix * iy) / max(1.0, a[2] * a[3])


def _brand_hits(text: str) -> list[str]:
    hits = {m.group(0).strip() for rx in (MASTER_WATERMARK_RE, CNVPR_VENDOR_RE) for m in rx.finditer(text or "")}
    return sorted(h for h in hits if h)


def _shape_text(el: ET._Element) -> str:
    return "".join(t.text or "" for t in el.iter(f"{{{A_NS}}}t")).strip()


def _shape_name(el: ET._Element) -> str:
    nv = el.find(f".//{{{P_NS}}}cNvPr")
    return (nv.get("name") or "").strip() if nv is not None else ""


def _rel_map(zmap: Mapping[str, bytes], part: str) -> dict[str, tuple[str, str]]:
    """rId -> (relationship type suffix, resolved target part) for the internal relationships of ``part``."""
    blob = zmap.get(_rels_path(part))
    out: dict[str, tuple[str, str]] = {}
    if not blob:
        return out
    try:
        root = ET.fromstring(blob)
    except ET.XMLSyntaxError:
        return out
    for rel in root:
        if rel.get("TargetMode") != "External":
            out[rel.get("Id") or ""] = ((rel.get("Type") or "").rsplit("/", 1)[-1], _resolve_rel(part, rel.get("Target", "")))
    return out


def _first_target(rels: Mapping[str, tuple[str, str]], kind: str) -> str:
    return next((t for k, t in rels.values() if k == kind), "")


def _opaque_fill(el: ET._Element) -> bool:
    """The shape paints an opaque solid area: an explicit ``solidFill`` (alpha >= 50 %) or a theme style fill."""
    sp_pr = el.find(f"{{{P_NS}}}spPr")
    kids = {c.tag.split("}")[-1]: c for c in (sp_pr if sp_pr is not None else []) if isinstance(c.tag, str)}
    if kids.keys() & {"gradFill", "noFill", "pattFill", "blipFill", "grpFill"}:
        return False
    solid = kids.get("solidFill")
    if solid is not None:
        alphas = [int(a.get("val") or 0) for a in solid.iter(f"{{{A_NS}}}alpha") if (a.get("val") or "").isdigit()]
        return not alphas or min(alphas) >= 50000
    fill_ref = el.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef")
    return fill_ref is not None and (fill_ref.get("idx") or "0") != "0"


def _scan_tree(tree: ET._Element | None, sw: float, sh: float, rels: Mapping[str, tuple[str, str]]) -> dict[str, Any]:
    """Raw facts of one slide's shape tree that the slot contract does not record."""
    out: dict[str, Any] = {"frames": [], "ph_pics": 0, "num_graphics": [], "graphics": [], "map_like": False}
    if tree is None:
        return out
    slide_area = max(1.0, sw * sh)
    nodes = list(_iter_tree_world(tree))
    pic_boxes = [
        box for ln, el, box in nodes
        if box[2] > 0 and box[3] > 0
        and (ln == "pic" or (ln == "sp" and el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill") is not None))
    ]
    n_paths = 0
    for ln, el, box in nodes:
        name = _shape_name(el)
        w, h = box[2], box[3]
        area = w * h / slide_area
        if ln == "sp":
            if _shape_text(el) or el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill") is not None:
                continue
            ph = el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
            if ph is not None and ph.get("type") == "pic":
                out["ph_pics"] += 1
                continue
            cust = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}custGeom")
            if cust is not None:
                n_paths += 1
                if 0.0 < area <= 0.15 and h >= 16.0:
                    out["graphics"].append({"box": box, "key": "g:" + hashlib.sha1(ET.tostring(cust)).hexdigest()[:12]})
                    n_sub = len(cust.findall(f".//{{{A_NS}}}moveTo"))
                    if n_sub >= 2 and (_TEXTBOX_NAME_RE.match(name) or _NUMBER_NAME_RE.search(name)):
                        out["num_graphics"].append({"name": name, "box": box})
                continue
            if (
                _PIC_NAME_RE.search(name)
                and _FRAME_MIN_AREA <= area <= _FRAME_MAX_AREA
                and min(w, h) >= _FRAME_MIN_SIDE
                and _opaque_fill(el)
                and not any(_overlap_frac(box, pb) >= 0.5 for pb in pic_boxes)
            ):
                out["frames"].append({"name": name, "box": list(box)})
        elif ln == "pic":
            blip = el.find(f".//{{{A_NS}}}blip")
            rid = blip.get(f"{{{R_NS}}}embed", "") if blip is not None else ""
            media = (rels.get(rid) or ("", ""))[1]
            if 0.0 < area <= 0.15 and h >= 16.0 and media:
                out["graphics"].append({"box": box, "key": "m:" + media})
                if _NUMBER_NAME_RE.search(name):
                    out["num_graphics"].append({"name": name, "box": box})
            if _MAP_NAME_RE.search(name) and area >= 0.08:
                out["map_like"] = True
    names = [nv.get("name") or "" for nv in tree.iter(f"{{{P_NS}}}cNvPr")]
    if n_paths >= _MAP_MIN_PATHS and any(_MAP_NAME_RE.search(n) for n in names):
        out["map_like"] = True
    return out


def _inherited_text(zmap: Mapping[str, bytes], part: str, cache: dict[str, list[str]]) -> list[str]:
    """Rendered non-placeholder text on a layout or master (it shows on every slide that uses it)."""
    if part in cache:
        return cache[part]
    texts: list[str] = []
    try:
        tree = ET.fromstring(zmap[part]).find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree") if part in zmap else None
    except ET.XMLSyntaxError:
        tree = None
    for ln, el, _box in (_iter_tree_world(tree) if tree is not None else []):
        if ln == "sp" and el.find(f".//{{{P_NS}}}nvPr/{{{P_NS}}}ph") is None:
            t = _shape_text(el)
            if t:
                texts.append(t)
    cache[part] = texts
    return texts


def scan_package(pptx_path: str | Path) -> dict[str, Any]:
    """One raw pass over the slide / layout / master XML (media is never read).

    Returns ``{"size": (w, h), "slides": [{"part", "layout", "master", "frames", "ph_pics", "num_graphics",
    "graphics", "map_like", "inherited"}]}`` in presentation order.
    """
    with zipfile.ZipFile(str(pptx_path), "r") as z:
        zmap = {
            n: z.read(n)
            for n in z.namelist()
            if n.endswith((".xml", ".rels"))
            and (n == "ppt/presentation.xml" or n.startswith(("ppt/_rels/", "ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/")))
        }
    parts, (sw, sh) = _slide_paths_and_size(zmap)
    text_cache: dict[str, list[str]] = {}
    shows_master: dict[str, bool] = {}
    slides: list[dict[str, Any]] = []
    for part in parts:
        try:
            root = ET.fromstring(zmap[part])
        except ET.XMLSyntaxError:
            root = None
        rels = _rel_map(zmap, part)
        layout = _first_target(rels, "slideLayout")
        master = _first_target(_rel_map(zmap, layout), "slideMaster") if layout else ""
        inherited: list[str] = []
        if root is not None and root.get("showMasterSp") != "0" and layout:
            inherited.extend(_inherited_text(zmap, layout, text_cache))
            if layout not in shows_master:
                try:
                    shows_master[layout] = ET.fromstring(zmap[layout]).get("showMasterSp") != "0"
                except (KeyError, ET.XMLSyntaxError):
                    shows_master[layout] = True
            if master and shows_master[layout]:
                inherited.extend(_inherited_text(zmap, master, text_cache))
        tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree") if root is not None else None
        facts = _scan_tree(tree, sw, sh, rels)
        facts.update(part=part, layout=layout, master=master, inherited=inherited)
        slides.append(facts)
    return {"size": (sw, sh), "slides": slides}


def _texts(slide: Mapping[str, Any], *, skip_roles: frozenset[str] = frozenset()) -> list[str]:
    return [
        str(x.get("text") or "").strip()
        for x in slide.get("slots") or []
        if str(x.get("text") or "").strip() and x.get("role_hint") not in skip_roles
    ]


def _is_help(texts: list[str]) -> bool:
    from .cool_bank import _is_instruction_or_help_slide  # lazy: cool_bank imports scene_validator

    return _is_instruction_or_help_slide({"texts": texts})


def _is_toc(texts: list[str]) -> bool:
    ups = {re.sub(r"\s+", "", t).upper() for t in texts}
    return bool(ups & _TOC_SLIDE_TRIGGER_TOKENS) or ("目" in ups and "录" in ups)


def _has_text_number(texts: list[str]) -> bool:
    return any(is_chapter_number_text(t) or _CHAPTER_PREFIX_RE.match(t) for t in texts)


def _flat_frames(slide: Mapping[str, Any], sw: float, sh: float) -> list[str]:
    """Flat single-colour pictures standing in for a photo: kept as decoration, never replaced by the engine."""
    slide_area = max(1.0, sw * sh)
    pics = list(slide.get("replaceable_pics") or [])
    backing = {int(i) for p in pics for i in p.get("backing_pic_indices") or []}
    text_boxes = [_box(x.get("box_pt")) for x in slide.get("slots") or [] if str(x.get("text") or "").strip()]
    out: list[str] = []
    for p in pics:
        # An SVG picture counts too: its PNG fallback (what the contract measures) is flat only when the SVG is.
        if p.get("role") != "decor_or_icon" or p.get("is_tiled"):
            continue
        if float(p.get("grad_vis") or 0.0) > _FLAT_MAX_DETAIL or float(p.get("alpha_frac") or 0.0) > _FLAT_MAX_ALPHA:
            continue
        b = _box(p.get("box_pt"))
        area = float(p.get("canvas_area_pt2") or b[2] * b[3]) / slide_area
        if not (_FRAME_MIN_AREA <= area <= _FRAME_MAX_AREA) or min(b[2], b[3]) < _FRAME_MIN_SIDE:
            continue
        if max(b[2], b[3]) > 4.0 * min(b[2], b[3]) or int(p.get("pic_idx", -1)) in backing:
            continue
        if any(q is not p and _overlap_frac(b, _box(q.get("box_pt"))) >= 0.5 for q in pics if q.get("role") == "content_photo"):
            continue
        if any(_overlap_frac(b, tb) >= 0.25 for tb in text_boxes):
            continue  # a card background under text, not a photo frame
        out.append(str(p.get("shape_name") or "pic"))
    return out


def _lowres_dpis(slide: Mapping[str, Any], sw: float, sh: float) -> list[int]:
    """Effective dpi of big detailed kept images below the blur threshold (content photos are replaced or hidden)."""
    slide_area = max(1.0, sw * sh)
    out: list[int] = []
    for p in slide.get("replaceable_pics") or []:
        if p.get("role") not in _KEPT_PIC_ROLES or p.get("has_svg_blip") or p.get("is_tiled"):
            continue
        if _VECTOR_MEDIA_RE.search(str(p.get("media_part") or "")) or float(p.get("grad_vis") or 0.0) < _LOWRES_MIN_DETAIL:
            continue
        px = [float(v or 0) for v in (list(p.get("pixel_size") or []) + [0, 0])[:2]]
        b = _box(p.get("box_pt"))
        share = float(p.get("canvas_area_pt2") or b[2] * b[3]) / slide_area
        if share < _LOWRES_MIN_AREA or min(px) <= 0 or min(b[2], b[3]) <= 0:
            continue
        dpi = min(px[0] / (b[2] / 72.0), px[1] / (b[3] / 72.0))
        if dpi < (_LOWRES_DPI_FULL_BLEED if share >= _FULL_BLEED_AREA else _LOWRES_DPI):
            out.append(int(round(dpi)))
    return out


def _photo_boxes(slide: Mapping[str, Any]) -> list[list[float]]:
    """Boxes of the fillable photo slots (the ``fillable_photo_count`` rule of the planner)."""
    boxes = []
    for p in slide.get("replaceable_pics") or []:
        if p.get("role") != "content_photo" or p.get("has_svg_blip"):
            continue
        if p.get("is_cutout_sticker") or p.get("sub_role") == "brand_or_badge":
            continue
        b = _box(p.get("box_pt"))
        asp = b[2] / b[3] if b[3] > 0 else 0.0
        if asp >= 6.0 or 0.0 < asp <= 1.0 / 6.0:
            continue
        boxes.append(b)
    return boxes


def _largest_grid(boxes: list[list[float]]) -> list[list[float]]:
    """The largest group of photo slots with the same size (+-15 %): a wall or grid of frames."""
    best: list[list[float]] = []
    for a in boxes:
        grp = [b for b in boxes if abs(b[2] - a[2]) <= 0.15 * max(a[2], b[2]) and abs(b[3] - a[3]) <= 0.15 * max(a[3], b[3])]
        if len(grp) > len(best):
            best = grp
    return best


def _domain_kind(slide: Mapping[str, Any], raw: Mapping[str, Any], mode: str | None) -> str | None:
    joined = " ".join(_texts(slide, skip_roles=_CHROME_ROLES))  # nav tabs ("项目团队") name other pages
    grid = [b for b in _largest_grid(_photo_boxes(slide)) if min(b[2], b[3]) >= _WALL_MIN_SIDE]
    if _CERT_STRONG_RE.search(joined) and len(grid) >= 2:
        return "cert_wall"
    if _CERT_WEAK_RE.search(joined) and sum(1 for b in grid if b[3] >= 1.15 * b[2]) >= 3:
        return "cert_wall"
    if _PERSON_RE.search(joined) and sum(1 for b in grid if b[3] >= 1.05 * b[2]) >= 3:
        return "person_grid"
    if mode == "scientific" and raw.get("map_like"):
        return "map"
    return None


def _is_divider_candidate(slide: Mapping[str, Any], p: int, n: int, texts: list[str], size: tuple[float, float]) -> bool:
    """A page laid out like a chapter divider: few short texts, one dominant title / number, no table / chart."""
    from .scene_validator import divider_geometry_ok, fillable_photo_count  # lazy: avoids a cycle at S8 wiring

    if p <= 1 or p >= n or not texts or len(texts) > 6:
        return False
    if slide.get("charts") or slide.get("tables") or fillable_photo_count(dict(slide)) > 1:
        return False
    if _is_toc(texts) or any(_CLOSING_START_RE.match(t) or _CLOSING_PHRASE_RE.search(t) for t in texts):
        return False
    if sum(cjk_units(t) for t in texts) > 130.0:
        return False
    return divider_geometry_ok(dict(slide), size) is True


def _style(slide: Mapping[str, Any], raw: Mapping[str, Any], sw: float, sh: float) -> dict[str, Any]:
    slots = [x for x in slide.get("slots") or [] if str(x.get("text") or "").strip() and float(x.get("max_pt") or 0) > 0]
    main = max(slots, key=lambda x: (float(x.get("max_pt") or 0), _box(x.get("box_pt"))[2] * _box(x.get("box_pt"))[3])) if slots else {}
    b = _box(main.get("box_pt"))
    big = {
        str(p.get("media_part"))
        for p in slide.get("replaceable_pics") or []
        if p.get("media_part") and float(p.get("canvas_area_pt2") or 0.0) >= 0.2 * sw * sh
    }
    return {
        "cx": (b[0] + b[2] / 2.0) / max(1.0, sw),
        "cy": (b[1] + b[3] / 2.0) / max(1.0, sh),
        "pt": float(main.get("max_pt") or 0.0),
        "layout": str(raw.get("layout") or ""),
        "big": big,
    }


def _same_style(a: Mapping[str, Any], b: Mapping[str, Any]) -> bool:
    """Same main title / number spot and size, on the same layout or the same backdrop picture."""
    if abs(a["cx"] - b["cx"]) > 0.1 or abs(a["cy"] - b["cy"]) > 0.1:
        return False
    lo, hi = sorted((a["pt"], b["pt"]))
    if lo <= 0 or hi / lo > 1.35:
        return False
    return a["layout"] == b["layout"] or bool(a["big"] & b["big"]) or (not a["big"] and not b["big"])


def _varying_graphics(
    pages: list[int],
    styles: Mapping[int, Mapping[str, Any]],
    raw_by_p: Mapping[int, Mapping[str, Any]],
    sw: float,
    sh: float,
) -> set[int]:
    """Same-style dividers whose chapter mark is a graphic: one spot holds a different curve / picture on each."""
    flagged: set[int] = set()
    for i, p in enumerate(pages):
        for q in pages[i + 1:]:
            if not _same_style(styles[p], styles[q]):
                continue
            for ga in (raw_by_p.get(p) or {}).get("graphics") or []:
                for gb in (raw_by_p.get(q) or {}).get("graphics") or []:
                    a, b = ga["box"], gb["box"]
                    if (
                        ga["key"] != gb["key"]
                        and min(a[3], b[3]) >= 0.08 * sh
                        and abs((a[0] + a[2] / 2) - (b[0] + b[2] / 2)) <= 0.03 * sw
                        and abs((a[1] + a[3] / 2) - (b[1] + b[3] / 2)) <= 0.03 * sh
                        and abs(a[2] - b[2]) <= 0.25 * max(a[2], b[2])
                        and abs(a[3] - b[3]) <= 0.15 * max(a[3], b[3])
                    ):
                        flagged.update((p, q))
    return flagged


def _pen(signal: str, share: float) -> float:
    per, cap = SIGNAL_WEIGHTS[signal]
    return round(min(cap, per * max(0.0, share)), 1)


def _pages_zh(pages: Iterable[int], limit: int = 8) -> str:
    ps = sorted(set(pages))
    return f"第{'、'.join(str(p) for p in ps[:limit])}{'等' if len(ps) > limit else ''}页"


def compute_template_health(
    pptx_path: str | Path,
    contract: Mapping[str, Any] | None = None,
    *,
    mode: str | None = None,
    explain: bool = False,
) -> dict[str, Any]:
    """Score how far a template is from usable, counting only defects the engine cannot repair.

    ``contract`` is the template's ``extract_slot_contract`` output (extracted here when omitted). ``mode``
    ("flagship_3d" / "scientific") only decides whether map pages are domain-locked: flagship plans request a map
    scene, scientific plans never do. ``explain`` adds ``facts`` (page classes and per-signal details).

    Returns ``{"hv", "score", "pen": {signal: points}, "pages": {"<p>": [signal, ...]}, "reasons": [中文, ...]}``.
    """
    if contract is None:
        from ..rewriter.slot_contract import extract_slot_contract

        contract = extract_slot_contract(pptx_path)
    raw = scan_package(pptx_path)
    sw, sh = (float(v) for v in (list(contract.get("slide_size_pt") or raw["size"]) + [960.0, 540.0])[:2])
    c_slides = sorted(contract.get("slides") or [], key=lambda s: int(s.get("slide") or 0))
    c_by_p = {int(s.get("slide") or 0): s for s in c_slides}
    raw_by_p = {i + 1: r for i, r in enumerate(raw["slides"])}
    n = len(c_slides)

    hits: dict[str, set[int]] = {s: set() for s in SIGNALS}
    details: dict[str, list[str]] = {s: [] for s in SIGNALS}
    placeable: list[int] = []
    candidates: list[int] = []
    tocs: list[int] = []
    for p, sl in c_by_p.items():
        r = raw_by_p.get(p) or {}
        texts = _texts(sl)
        if _is_help(texts):
            continue
        placeable.append(p)
        text_boxes = [_box(x.get("box_pt")) for x in sl.get("slots") or [] if str(x.get("text") or "").strip()]
        frames = [f["name"] for f in r.get("frames") or [] if not any(_overlap_frac(f["box"], tb) >= 0.25 for tb in text_boxes)]
        frames += _flat_frames(sl, sw, sh) + ["ph:pic"] * int(r.get("ph_pics") or 0)
        if frames:
            hits["frames"].add(p)
            details["frames"].append(f"{p}:{','.join(frames)}")
        dpis = _lowres_dpis(sl, sw, sh)
        if dpis:
            hits["lowres"].add(p)
            details["lowres"].append(f"{p}:{min(dpis)}dpi")
        brands = [b for t in r.get("inherited") or [] if not MASTER_WATERMARK_RE.search(t) for b in _brand_hits(t)]
        if brands:
            hits["brand"].add(p)
            details["brand"].extend(b for b in brands if b not in details["brand"])
        if _is_toc(texts):
            tocs.append(p)
            continue
        if _is_divider_candidate(sl, p, n, texts, (sw, sh)):
            candidates.append(p)
            continue
        kind = _domain_kind(sl, r, mode) if p > 1 else None
        if kind:
            hits["domain"].add(p)
            details["domain"].append(f"{p}:{kind}")

    pen: dict[str, float] = {s: 0.0 for s in SIGNALS}
    for s in ("frames", "brand", "lowres", "domain"):
        pen[s] = _pen(s, len(hits[s]) / max(1, len(placeable)))

    # Chapter marks: a text number, a number drawn as a named curve / picture, or a graphic that changes between
    # otherwise identical dividers. Candidates without any mark (slogan / quote pages) are not dividers.
    styles = {p: _style(c_by_p[p], raw_by_p.get(p) or {}, sw, sh) for p in candidates}
    text_marked = {p for p in candidates if _has_text_number(_texts(c_by_p[p]))}
    named = {p for p in candidates if p not in text_marked and (raw_by_p.get(p) or {}).get("num_graphics")}
    rest = [p for p in candidates if p not in text_marked and p not in named]
    varying = _varying_graphics(rest, styles, raw_by_p, sw, sh)
    dividers = sorted(text_marked | named | varying)
    if len(dividers) >= 2:
        groups = [[q for q in dividers if q == p or _same_style(styles[p], styles[q])] for p in dividers]
        best = max(groups, key=len)
        details["divider"].append(f"{len(best)}/{len(dividers)} same style")
        if len(best) < len(dividers):
            hits["divider"] = set(dividers) - set(best)
            pen["divider"] = _pen("divider", 1.0 - len(best) / len(dividers))

    graphic_numbers = named | varying
    for p in tocs:
        if not _has_text_number(_texts(c_by_p[p])) and len((raw_by_p.get(p) or {}).get("num_graphics") or []) >= 2:
            graphic_numbers.add(p)
    if graphic_numbers:
        hits["numbers"] = graphic_numbers
        pen["numbers"] = _pen("numbers", len(graphic_numbers) / max(1, len(set(tocs) | set(dividers))))

    flags: dict[int, set[str]] = {}
    for s, ps in hits.items():
        if pen[s] > 0.0:
            for p in ps:
                flags.setdefault(p, set()).add(s)
    score = round(max(0.0, 100.0 - sum(pen.values())), 1) if placeable else 0.0
    reasons: list[str] = []
    for s in sorted((s for s in SIGNALS if pen[s] > 0.0), key=lambda s: -pen[s]):
        extra = f"（{'、'.join(details['brand'][:3])}）" if s == "brand" else ""
        reasons.append(f"{SIGNAL_LABELS_ZH[s]}：{_pages_zh(hits[s])}{extra}，{_SIGNAL_EFFECT_ZH[s]}（-{pen[s]:g}）")
    if not placeable:
        reasons.append("没有可用页面：全部是使用说明/帮助页")
    out: dict[str, Any] = {
        "hv": HEALTH_VERSION,
        "score": score,
        "pen": pen,
        "pages": {str(p): sorted(flags[p]) for p in sorted(flags)},
        "reasons": reasons,
    }
    if explain:
        out["facts"] = {
            "placeable": len(placeable),
            "skipped_help": [p for p in c_by_p if p not in placeable],
            "tocs": tocs,
            "dividers": dividers,
            "unmarked_divider_like": [p for p in candidates if p not in dividers],
            "details": {k: v for k, v in details.items() if v},
        }
    return out

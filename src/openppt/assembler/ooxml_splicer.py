"""Pure-Python Lossless Cross-Deck OOXML Slide Splicer, Backdrop Materializer, and Reachability GC."""
from __future__ import annotations

import copy
import io
import json
from pathlib import Path
import posixpath
import re
import tempfile
from typing import Any, Optional, Set, Tuple
import zipfile

from lxml import etree as ET
from PIL import Image

from ..ooxml.package import A_NS, P_NS, R_NS, REL_NS
from ..privacy.sanitizer import sanitize_pptx_zmap

CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_TYPE_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
REL_TYPE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
REL_TYPE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
REL_TYPE_NOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
REL_TYPE_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
REL_TYPE_TAGS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags"

CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
AUDIO_VIDEO_EXTS = (".mp3", ".wav", ".m4a", ".wma", ".aac", ".ogg", ".mp4", ".avi", ".wmv", ".mov")
BACKDROP_GRAFT_NAME = "openppt_backdrop_graft"
_PER_SLIDE_EXCLUSIVE_PREFIXES = (
    "ppt/charts/",
    "ppt/embeddings/",
    "ppt/diagrams/",
    "ppt/activeX/",
    "ppt/oleObjects/",
)
_CN_UPPER_DIGITS = {1: "壹", 2: "贰", 3: "叁", 4: "肆", 5: "伍", 6: "陆", 7: "柒", 8: "捌", 9: "玖", 10: "拾"}
_CN_LOWER_DIGITS = {1: "一", 2: "二", 3: "三", 4: "四", 5: "五", 6: "六", 7: "七", 8: "八", 9: "九", 10: "十"}
_DIVIDER_PREFIX_ORD_RE = re.compile(
    r"^(\s*(?:PART|CHAPTER|CH|SECTION|SEC|NO\.?)\s*)(0?\d{1,2})(\s*)$",
    re.IGNORECASE,
)
_DIVIDER_CN_CHAPTER_RE = re.compile(r"^(\s*第)([一二三四五六七八九十百]+)([章节部分篇]\s*)$")

_PRESET_COLOR_RGB: dict[str, Tuple[int, int, int]] = {
    "black": (0, 0, 0),
    "white": (255, 255, 255),
    "navy": (0, 0, 128),
    "darkblue": (0, 0, 139),
    "midnightblue": (25, 25, 112),
    "darkslategray": (47, 79, 79),
    "dimgray": (105, 105, 105),
    "gray": (128, 128, 128),
    "silver": (192, 192, 192),
    "lightgray": (211, 211, 211),
    "whitesmoke": (245, 245, 245),
    "ivory": (255, 255, 240),
}


def _tag_grafted_backdrop_element(el: ET._Element) -> None:
    """Tag grafted backdrop shapes/pictures with `openppt_backdrop_graft` so slot_contract never marks them as content_photo."""
    ln = el.tag.split("}")[-1]
    if ln == "pic":
        nv = el.find(f"{{{P_NS}}}nvPicPr/{{{P_NS}}}cNvPr")
        if nv is not None:
            nv.set("name", BACKDROP_GRAFT_NAME)
    elif ln == "sp":
        nv = el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
        if nv is not None:
            nv.set("name", BACKDROP_GRAFT_NAME)
    for sub_pic in el.findall(f".//{{{P_NS}}}pic"):
        nv = sub_pic.find(f"{{{P_NS}}}nvPicPr/{{{P_NS}}}cNvPr")
        if nv is not None:
            nv.set("name", BACKDROP_GRAFT_NAME)


def _rgb_rel_lum(rgb: Tuple[int, int, int]) -> float:
    r, g, b = rgb[0] / 255.0, rgb[1] / 255.0, rgb[2] / 255.0
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _apply_ooxml_color_mods(rgb: Tuple[int, int, int], clr_el: ET._Element) -> Tuple[Tuple[int, int, int], float]:
    r, g, b = float(rgb[0]), float(rgb[1]), float(rgb[2])
    alpha = 1.0
    for ch in clr_el:
        ln = ch.tag.split("}")[-1]
        val_s = ch.get("val") or ""
        if not val_s.lstrip("-").isdigit():
            continue
        frac = int(val_s) / 100000.0
        if ln == "alpha":
            alpha = max(0.0, min(1.0, frac))
        elif ln == "shade":
            f = max(0.0, min(1.0, frac))
            r, g, b = r * f, g * f, b * f
        elif ln == "tint":
            f = max(0.0, min(1.0, frac))
            r = r * f + 255.0 * (1.0 - f)
            g = g * f + 255.0 * (1.0 - f)
            b = b * f + 255.0 * (1.0 - f)
        elif ln == "lumMod":
            r, g, b = r * frac, g * frac, b * frac
        elif ln == "lumOff":
            off = 255.0 * frac
            r, g, b = r + off, g + off, b + off
    out_rgb = (
        max(0, min(255, int(round(r)))),
        max(0, min(255, int(round(g)))),
        max(0, min(255, int(round(b)))),
    )
    return out_rgb, alpha


def _resolve_color_container(
    container: Optional[ET._Element],
    scheme_rgb: dict[str, Tuple[int, int, int]],
) -> Optional[Tuple[Tuple[int, int, int], float]]:
    if container is None:
        return None
    for ch in container:
        ln = ch.tag.split("}")[-1]
        if ln == "srgbClr":
            hx = (ch.get("val") or "").strip()
            if len(hx) == 6:
                try:
                    base = (int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))
                    return _apply_ooxml_color_mods(base, ch)
                except ValueError:
                    pass
        elif ln == "sysClr":
            hx = (ch.get("lastClr") or "").strip()
            if len(hx) == 6:
                try:
                    base = (int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))
                    return _apply_ooxml_color_mods(base, ch)
                except ValueError:
                    pass
            val = (ch.get("val") or "").lower()
            base = (0, 0, 0) if "text" in val else (255, 255, 255)
            return _apply_ooxml_color_mods(base, ch)
        elif ln == "prstClr":
            val = (ch.get("val") or "").lower()
            if val in _PRESET_COLOR_RGB:
                return _apply_ooxml_color_mods(_PRESET_COLOR_RGB[val], ch)
        elif ln == "schemeClr":
            key = (ch.get("val") or "").strip()
            base = scheme_rgb.get(key)
            if base is not None:
                return _apply_ooxml_color_mods(base, ch)
    return None


def _resolve_slide_chain_and_scheme(
    fmap: dict[str, bytes],
    slide_part: Optional[str],
    *,
    slide_rels_el: Optional[ET._Element] = None,
    layout_override: Optional[str] = None,
) -> Tuple[Optional[str], Optional[str], dict[str, Tuple[int, int, int]]]:
    layout_part = layout_override
    if layout_part is None and slide_part:
        rels_el = slide_rels_el
        if rels_el is None and _rels_path_for(slide_part) in fmap:
            rels_el = ET.fromstring(fmap[_rels_path_for(slide_part)])
        if rels_el is not None:
            for r in rels_el:
                if r.get("Type") == REL_TYPE_LAYOUT:
                    layout_part = _resolve_rel_target(slide_part, r.get("Target", ""))
                    break

    master_part: Optional[str] = None
    if layout_part and _rels_path_for(layout_part) in fmap:
        for r in ET.fromstring(fmap[_rels_path_for(layout_part)]):
            if r.get("Type") == REL_TYPE_MASTER:
                master_part = _resolve_rel_target(layout_part, r.get("Target", ""))
                break

    theme_part: Optional[str] = None
    if master_part and _rels_path_for(master_part) in fmap:
        for r in ET.fromstring(fmap[_rels_path_for(master_part)]):
            if (r.get("Type") or "").endswith("/theme"):
                theme_part = _resolve_rel_target(master_part, r.get("Target", ""))
                break
    if not theme_part:
        theme_cands = sorted(k for k in fmap if k.startswith("ppt/theme/theme") and k.endswith(".xml"))
        theme_part = theme_cands[0] if theme_cands else None

    raw_theme: dict[str, Tuple[int, int, int]] = {
        "dk1": (0, 0, 0),
        "lt1": (255, 255, 255),
        "dk2": (30, 41, 59),
        "lt2": (241, 245, 249),
        "accent1": (37, 99, 235),
    }
    if theme_part and theme_part in fmap:
        try:
            t_root = ET.fromstring(fmap[theme_part])
            cs = t_root.find(f".//{{{A_NS}}}clrScheme")
            if cs is not None:
                for slot_el in cs:
                    sln = slot_el.tag.split("}")[-1]
                    resolved = _resolve_color_container(slot_el, raw_theme)
                    if resolved is not None:
                        raw_theme[sln] = resolved[0]
        except Exception:
            pass

    scheme_rgb = dict(raw_theme)
    clr_map = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
    if master_part and master_part in fmap:
        try:
            m_root = ET.fromstring(fmap[master_part])
            cm = m_root.find(f"{{{P_NS}}}clrMap")
            if cm is not None:
                for k, v in cm.attrib.items():
                    clr_map[k] = v
        except Exception:
            pass
    for alias_k, target_k in clr_map.items():
        if target_k in raw_theme:
            scheme_rgb[alias_k] = raw_theme[target_k]
    scheme_rgb.setdefault("phClr", scheme_rgb.get("accent1", (37, 99, 235)))
    return layout_part, master_part, scheme_rgb


def _raster_blob_lum_alpha(blob: bytes) -> Optional[Tuple[float, float]]:
    try:
        with Image.open(io.BytesIO(blob)) as im:
            rgba = im.convert("RGBA").resize((24, 16), Image.Resampling.BILINEAR)
            px = list(rgba.getdata())
            if not px:
                return None
            tot_a = 0.0
            w_lum = 0.0
            for r, g, b, a in px:
                af = a / 255.0
                tot_a += af
                w_lum += af * (0.2126 * (r / 255.0) + 0.7152 * (g / 255.0) + 0.0722 * (b / 255.0))
            mean_a = tot_a / len(px)
            if tot_a <= 1e-4:
                return (1.0, 0.0)
            return (w_lum / tot_a, mean_a)
    except Exception:
        return None


def _resolve_blip_lum_alpha(
    container: ET._Element,
    owner_part: Optional[str],
    fmap: dict[str, bytes],
    rels_el_override: Optional[ET._Element] = None,
) -> Optional[Tuple[float, float]]:
    blip = container.find(f".//{{{A_NS}}}blip")
    if blip is None or not owner_part:
        return None
    rid = blip.get(f"{{{R_NS}}}embed") or ""
    if not rid:
        return None
    rels_el = rels_el_override
    if rels_el is None and _rels_path_for(owner_part) in fmap:
        rels_el = ET.fromstring(fmap[_rels_path_for(owner_part)])
    if rels_el is None:
        return None
    media_part: Optional[str] = None
    for r in rels_el:
        if r.get("Id") == rid and r.get("TargetMode") != "External":
            media_part = _resolve_rel_target(owner_part, r.get("Target", ""))
            break
    if not media_part or media_part not in fmap:
        return None
    res = _raster_blob_lum_alpha(fmap[media_part])
    if res is None:
        return None
    lum, alpha = res
    amf = blip.find(f"{{{A_NS}}}alphaModFix")
    if amf is not None and (amf.get("amt") or "").isdigit():
        alpha *= max(0.0, min(1.0, int(amf.get("amt", "100000")) / 100000.0))
    return (lum, alpha)


def _fill_container_lum_alpha(
    fill_parent: Optional[ET._Element],
    owner_part: Optional[str],
    fmap: dict[str, bytes],
    scheme_rgb: dict[str, Tuple[int, int, int]],
    rels_el_override: Optional[ET._Element] = None,
) -> Optional[Tuple[float, float]]:
    if fill_parent is None:
        return None
    if fill_parent.find(f"{{{A_NS}}}noFill") is not None:
        return (1.0, 0.0)
    sf = fill_parent.find(f"{{{A_NS}}}solidFill")
    if sf is not None:
        ca = _resolve_color_container(sf, scheme_rgb)
        if ca is not None:
            return (_rgb_rel_lum(ca[0]), ca[1])
    gf = fill_parent.find(f"{{{A_NS}}}gradFill")
    if gf is not None:
        stops = gf.findall(f".//{{{A_NS}}}gs")
        vals = [c for s in stops if (c := _resolve_color_container(s, scheme_rgb)) is not None]
        if vals:
            avg_l = sum(_rgb_rel_lum(c[0]) for c in vals) / len(vals)
            avg_a = sum(c[1] for c in vals) / len(vals)
            return (avg_l, avg_a)
    bf = fill_parent.find(f"{{{A_NS}}}blipFill")
    if bf is None and fill_parent.tag.endswith("}pic"):
        bf = fill_parent.find(f"{{{P_NS}}}blipFill")
    if bf is not None:
        return _resolve_blip_lum_alpha(bf, owner_part, fmap, rels_el_override=rels_el_override)
    return None


def _bg_element_lum_alpha(
    bg_el: ET._Element,
    owner_part: Optional[str],
    fmap: dict[str, bytes],
    scheme_rgb: dict[str, Tuple[int, int, int]],
    rels_el_override: Optional[ET._Element] = None,
) -> Optional[Tuple[float, float]]:
    bg_pr = bg_el.find(f"{{{P_NS}}}bgPr")
    if bg_pr is not None:
        return _fill_container_lum_alpha(bg_pr, owner_part, fmap, scheme_rgb, rels_el_override=rels_el_override)
    bg_ref = bg_el.find(f"{{{P_NS}}}bgRef")
    if bg_ref is not None:
        idx_s = (bg_ref.get("idx") or "0").strip()
        if idx_s in ("0", "1000"):
            return None
        ca = _resolve_color_container(bg_ref, scheme_rgb)
        if ca is not None:
            return (_rgb_rel_lum(ca[0]), ca[1])
    return None


def _shape_element_lum_alpha(
    ch: ET._Element,
    owner_part: Optional[str],
    fmap: dict[str, bytes],
    scheme_rgb: dict[str, Tuple[int, int, int]],
    rels_el_override: Optional[ET._Element] = None,
) -> Optional[Tuple[float, float]]:
    ln = ch.tag.split("}")[-1]
    if ln == "pic":
        bf = ch.find(f"{{{P_NS}}}blipFill")
        if bf is not None:
            return _resolve_blip_lum_alpha(bf, owner_part, fmap, rels_el_override=rels_el_override)
        return None
    if ln == "sp":
        sp_pr = ch.find(f"{{{P_NS}}}spPr")
        res = _fill_container_lum_alpha(sp_pr, owner_part, fmap, scheme_rgb, rels_el_override=rels_el_override)
        if res is not None:
            return res
        fref = ch.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef")
        if fref is not None and (fref.get("idx") or "0") != "0":
            ca = _resolve_color_container(fref, scheme_rgb)
            if ca is not None:
                return (_rgb_rel_lum(ca[0]), ca[1])
    return None


def _extract_full_canvas_backdrops_from_tree(
    sp_tree: Optional[ET._Element],
    sw_emu: int,
    sh_emu: int,
) -> list[ET._Element]:
    out: list[ET._Element] = []
    if sp_tree is None:
        return out
    started_fg = False
    for ch in sp_tree:
        ln = ch.tag.split("}")[-1]
        if ln in ("nvGrpSpPr", "grpSpPr", "extLst"):
            continue
        if ch.find(f".//{{{P_NS}}}ph") is not None:
            continue
        xf = ch.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
        if xf is None:
            xf = ch.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
        if xf is None:
            xf = ch.find(f"{{{P_NS}}}xfrm")
        ext = xf.find(f"{{{A_NS}}}ext") if xf is not None else None
        if ext is None:
            continue
        cx = int(ext.get("cx", "0") or 0)
        cy = int(ext.get("cy", "0") or 0)
        tx = "".join(t.text or "" for t in ch.findall(f".//{{{A_NS}}}t")).strip()
        if not started_fg and ln in ("pic", "sp") and not tx and cx >= sw_emu * 0.85 and cy >= sh_emu * 0.80:
            out.append(ch)
            continue
        if cx > 0 and cy > 0:
            started_fg = True
    return out


def _estimate_slide_stage_luminance(
    fmap: dict[str, bytes],
    sl_root: ET._Element,
    slide_part: str,
    slide_sz: Tuple[int, int],
    *,
    slide_rels_el: Optional[ET._Element] = None,
    layout_override: Optional[str] = None,
) -> float:
    sw, sh = slide_sz
    layout_part, master_part, scheme_rgb = _resolve_slide_chain_and_scheme(
        fmap,
        slide_part,
        slide_rels_el=slide_rels_el,
        layout_override=layout_override,
    )
    lum = 1.0
    c_sld = sl_root.find(f"{{{P_NS}}}cSld")
    sl_bg = c_sld.find(f"{{{P_NS}}}bg") if c_sld is not None else None
    bg_tuple: Optional[Tuple[ET._Element, Optional[str], Optional[ET._Element]]] = None
    if sl_bg is not None:
        bg_tuple = (sl_bg, slide_part, slide_rels_el)
    else:
        for anc in (layout_part, master_part):
            if anc and anc in fmap:
                anc_csld = ET.fromstring(fmap[anc]).find(f"{{{P_NS}}}cSld")
                anc_bg = anc_csld.find(f"{{{P_NS}}}bg") if anc_csld is not None else None
                if anc_bg is not None:
                    bg_tuple = (anc_bg, anc, None)
                    break
    if bg_tuple is not None:
        bg_la = _bg_element_lum_alpha(bg_tuple[0], bg_tuple[1], fmap, scheme_rgb, rels_el_override=bg_tuple[2])
        if bg_la is not None:
            lum = lum * (1.0 - bg_la[1]) + bg_la[0] * bg_la[1]

    show_master_on_sl = (sl_root.get("showMasterSp") or "1").lower() not in ("0", "false")
    if show_master_on_sl:
        lay_root = ET.fromstring(fmap[layout_part]) if (layout_part and layout_part in fmap) else None
        show_master_on_lay = True
        if lay_root is not None:
            show_master_on_lay = (lay_root.get("showMasterSp") or "1").lower() not in ("0", "false")
        if show_master_on_lay and master_part and master_part in fmap:
            m_tree = ET.fromstring(fmap[master_part]).find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            for b_el in _extract_full_canvas_backdrops_from_tree(m_tree, sw, sh):
                la = _shape_element_lum_alpha(b_el, master_part, fmap, scheme_rgb)
                if la is not None:
                    lum = lum * (1.0 - la[1]) + la[0] * la[1]
        if lay_root is not None and layout_part:
            l_tree = lay_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            for b_el in _extract_full_canvas_backdrops_from_tree(l_tree, sw, sh):
                la = _shape_element_lum_alpha(b_el, layout_part, fmap, scheme_rgb)
                if la is not None:
                    lum = lum * (1.0 - la[1]) + la[0] * la[1]

    sl_tree = c_sld.find(f"{{{P_NS}}}spTree") if c_sld is not None else None
    for b_el in _extract_full_canvas_backdrops_from_tree(sl_tree, sw, sh):
        la = _shape_element_lum_alpha(b_el, slide_part, fmap, scheme_rgb, rels_el_override=slide_rels_el)
        if la is not None:
            lum = lum * (1.0 - la[1]) + la[0] * la[1]
    return max(0.0, min(1.0, lum))


def _extract_anchor_dark_stage_bundle(
    anchor_map: dict[str, bytes],
    anchor_slides: list[str],
    anchor_sz: Tuple[int, int],
    clean_layout_path: str,
) -> Tuple[float, Optional[Tuple[ET._Element, str]], list[Tuple[ET._Element, str]]]:
    """Inspect anchor inner slide to determine if anchor is dark-stage and collect its `<p:bg>` + base backdrops."""
    if not anchor_slides:
        return 1.0, None, []
    ref_part = anchor_slides[1] if len(anchor_slides) >= 2 else anchor_slides[0]
    ref_root = ET.fromstring(anchor_map[ref_part])
    ref_lum = _estimate_slide_stage_luminance(anchor_map, ref_root, ref_part, anchor_sz)
    if ref_lum >= 0.35:
        return ref_lum, None, []

    sw, sh = anchor_sz
    layout_part, master_part, scheme_rgb = _resolve_slide_chain_and_scheme(anchor_map, ref_part)
    clean_master_part: Optional[str] = None
    if _rels_path_for(clean_layout_path) in anchor_map:
        for r in ET.fromstring(anchor_map[_rels_path_for(clean_layout_path)]):
            if r.get("Type") == REL_TYPE_MASTER:
                clean_master_part = _resolve_rel_target(clean_layout_path, r.get("Target", ""))
                break

    dark_bg: Optional[Tuple[ET._Element, str]] = None
    for cand_part in (ref_part, layout_part, master_part):
        if cand_part and cand_part in anchor_map:
            csld = ET.fromstring(anchor_map[cand_part]).find(f"{{{P_NS}}}cSld")
            bg_el = csld.find(f"{{{P_NS}}}bg") if csld is not None else None
            if bg_el is not None:
                la = _bg_element_lum_alpha(bg_el, cand_part, anchor_map, scheme_rgb)
                if la is not None and la[1] >= 0.5 and la[0] < 0.35:
                    dark_bg = (copy.deepcopy(bg_el), cand_part)
                break

    backdrops: list[Tuple[ET._Element, str]] = []
    show_m_sl = (ref_root.get("showMasterSp") or "1").lower() not in ("0", "false")
    if show_m_sl:
        lay_root = ET.fromstring(anchor_map[layout_part]) if (layout_part and layout_part in anchor_map) else None
        show_m_lay = (lay_root.get("showMasterSp") or "1").lower() not in ("0", "false") if lay_root is not None else True
        if show_m_lay and master_part and master_part in anchor_map and master_part != clean_master_part:
            m_tree = ET.fromstring(anchor_map[master_part]).find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            for b_el in _extract_full_canvas_backdrops_from_tree(m_tree, sw, sh):
                backdrops.append((copy.deepcopy(b_el), master_part))
        if lay_root is not None and layout_part and layout_part != clean_layout_path:
            l_tree = lay_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            for b_el in _extract_full_canvas_backdrops_from_tree(l_tree, sw, sh):
                backdrops.append((copy.deepcopy(b_el), layout_part))

    ref_tree = ref_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    for b_el in _extract_full_canvas_backdrops_from_tree(ref_tree, sw, sh):
        backdrops.append((copy.deepcopy(b_el), ref_part))

    return ref_lum, dark_bg, backdrops


def _rels_path_for(part_path: str) -> str:
    if part_path == "":
        return "_rels/.rels"
    d = posixpath.dirname(part_path)
    b = posixpath.basename(part_path)
    return f"{d}/_rels/{b}.rels" if d else f"_rels/{b}.rels"


def _resolve_rel_target(owner_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(owner_part), target))


def _read_zip_map(pptx_path: str | Path) -> dict[str, bytes]:
    with zipfile.ZipFile(str(pptx_path), "r") as z:
        return {n: z.read(n) for n in z.namelist() if not n.endswith("/")}


def _ordered_slide_paths(fmap: dict[str, bytes]) -> list[str]:
    pres = ET.fromstring(fmap["ppt/presentation.xml"])
    rels = ET.fromstring(fmap["ppt/_rels/presentation.xml.rels"])
    r2t = {
        r.get("Id"): _resolve_rel_target("ppt/presentation.xml", r.get("Target", ""))
        for r in rels
        if r.get("TargetMode") != "External"
    }
    out: list[str] = []
    sld_lst = pres.find(f"{{{P_NS}}}sldIdLst")
    if sld_lst is not None:
        for el in sld_lst.findall(f"{{{P_NS}}}sldId"):
            rid = el.get(f"{{{R_NS}}}id")
            if rid in r2t and r2t[rid] in fmap:
                out.append(r2t[rid])
    return out


def _get_ct_lookup(fmap: dict[str, bytes]) -> Tuple[dict[str, str], dict[str, str]]:
    ct_root = ET.fromstring(fmap["[Content_Types].xml"])
    defaults: dict[str, str] = {}
    overrides: dict[str, str] = {}
    for el in ct_root:
        ln = el.tag.split("}")[-1]
        if ln == "Default":
            defaults[(el.get("Extension") or "").lower()] = el.get("ContentType") or ""
        elif ln == "Override":
            overrides[(el.get("PartName") or "").lstrip("/")] = el.get("ContentType") or ""
    return defaults, overrides


def optimize_raster_blob(part_name: str, blob: bytes, max_dim: int = 2048) -> bytes:
    """Lossless-format raster cap preserving PNG RGBA alpha while compacting >2048px assets."""
    if len(blob) < 320_000:
        return blob
    low = part_name.lower()
    if not low.endswith((".png", ".jpg", ".jpeg")):
        return blob
    try:
        im = Image.open(io.BytesIO(blob))
        fmt = (im.format or "").upper()
        if fmt not in ("PNG", "JPEG"):
            return blob
        w, h = im.size
        need_resize = max(w, h) > max_dim
        if not need_resize and len(blob) < 1_200_000:
            return blob
        dpi = im.info.get("dpi")
        if need_resize:
            scale = max_dim / float(max(w, h))
            nw, nh = max(1, int(round(w * scale))), max(1, int(round(h * scale)))
            if im.mode in ("P",):
                im = im.convert("RGBA")
            im = im.resize((nw, nh), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        if fmt == "PNG":
            if im.mode not in ("RGB", "RGBA", "L", "LA", "P"):
                im = im.convert("RGBA")
            kw: dict[str, Any] = {"compress_level": 6}
            if dpi:
                kw["dpi"] = dpi
            im.save(buf, format="PNG", **kw)
        else:
            if im.mode != "RGB":
                im = im.convert("RGB")
            kw = {"quality": 89, "optimize": True}
            if dpi:
                kw["dpi"] = dpi
            im.save(buf, format="JPEG", **kw)
        nb = buf.getvalue()
        return nb if len(nb) < len(blob) * 0.90 else blob
    except Exception:
        return blob


def strip_audio_video_and_broken_slide_links(
    files_map: dict[str, bytes],
    kept_slide_parts: Set[str],
    strip_av: bool = True,
    drop_notes: bool = True,
) -> None:
    """Sanitize audio/video rels, timing triggers, and dangling slide-jump links."""
    slide_like = [
        p for p in list(files_map.keys())
        if p.endswith(".xml")
        and p.startswith(("ppt/slides/slide", "ppt/slideLayouts/slideLayout", "ppt/slideMasters/slideMaster"))
    ]
    for sp_path in slide_like:
        if sp_path.startswith("ppt/slides/slide") and sp_path not in kept_slide_parts:
            continue
        rels_p = _rels_path_for(sp_path)
        if rels_p not in files_map:
            continue
        rels_root = ET.fromstring(files_map[rels_p])
        av_rids: Set[str] = set()
        dead_slide_rids: Set[str] = set()
        rels_changed = False

        for rel in list(rels_root):
            if rel.get("TargetMode") == "External":
                continue
            rid = rel.get("Id", "")
            rtype = rel.get("Type", "")
            tgt = _resolve_rel_target(sp_path, rel.get("Target", ""))
            if strip_av and tgt.lower().endswith(AUDIO_VIDEO_EXTS):
                av_rids.add(rid)
                rels_root.remove(rel)
                rels_changed = True
            elif rtype.endswith("/slide") and tgt not in kept_slide_parts:
                dead_slide_rids.add(rid)
                rels_root.remove(rel)
                rels_changed = True
            elif drop_notes and rtype in (REL_TYPE_NOTES, REL_TYPE_COMMENTS, REL_TYPE_TAGS):
                if rtype == REL_TYPE_TAGS:
                    dead_slide_rids.add(rid)
                rels_root.remove(rel)
                rels_changed = True

        if not (rels_changed or av_rids or dead_slide_rids):
            continue
        files_map[rels_p] = ET.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        root = ET.fromstring(files_map[sp_path])
        if av_rids:
            for t_el in list(root.findall(f"{{{P_NS}}}timing")):
                root.remove(t_el)
            sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            if sp_tree is not None:
                for node in list(sp_tree.iter()):
                    for ak, av in list(node.attrib.items()):
                        if av in av_rids:
                            cur = node
                            while cur is not None and cur.getparent() is not sp_tree:
                                cur = cur.getparent()
                            if cur is not None and cur.getparent() is sp_tree:
                                sp_tree.remove(cur)
                            break
        if dead_slide_rids:
            for h_tag in ("hlinkClick", "hlinkHover"):
                for h_el in list(root.findall(f".//{{{A_NS}}}{h_tag}")):
                    if h_el.get(f"{{{R_NS}}}id") in dead_slide_rids and h_el.getparent() is not None:
                        h_el.getparent().remove(h_el)
            for tag_ln in ("tags", "custDataLst"):
                for t_el in list(root.findall(f".//{{{P_NS}}}{tag_ln}")):
                    if tag_ln == "tags":
                        if t_el.get(f"{{{R_NS}}}id") in dead_slide_rids and t_el.getparent() is not None:
                            t_el.getparent().remove(t_el)
                    elif len(t_el) == 0 and t_el.getparent() is not None:
                        t_el.getparent().remove(t_el)
        files_map[sp_path] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def _gc_and_pack_pptx(
    files_map: dict[str, bytes],
    out_pptx: str | Path,
    max_raster_dim: int = 2048,
) -> dict[str, Any]:
    """Run privacy sanitization, BFS reachability garbage collection from `_rels/.rels`, and write compact `.pptx`."""
    sanitize_pptx_zmap(files_map, title="OpenPPT Assembled Scaffold")
    reachable: Set[str] = {"[Content_Types].xml", "_rels/.rels"}
    queue: list[str] = ["_rels/.rels"]
    visited_rels: Set[str] = set()

    while queue:
        rp = queue.pop(0)
        if rp in visited_rels or rp not in files_map:
            continue
        visited_rels.add(rp)
        reachable.add(rp)
        owner = "" if rp == "_rels/.rels" else rp.replace("/_rels/", "/").removesuffix(".rels")
        try:
            r_root = ET.fromstring(files_map[rp])
        except Exception:
            continue
        for rel in r_root:
            if rel.get("TargetMode") == "External":
                continue
            tgt = _resolve_rel_target(owner, rel.get("Target", ""))
            if tgt in files_map and tgt not in reachable:
                reachable.add(tgt)
                child_rels = _rels_path_for(tgt)
                if child_rels in files_map:
                    queue.append(child_rels)

    ct_root = ET.fromstring(files_map["[Content_Types].xml"])
    for ov in list(ct_root.findall(f"{{{CT_NS}}}Override")):
        pn = (ov.get("PartName") or "").lstrip("/")
        if pn not in reachable:
            ct_root.remove(ov)
    out_map: dict[str, bytes] = {}
    for p in sorted(reachable):
        if p == "[Content_Types].xml":
            out_map[p] = ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        elif max_raster_dim > 0 and p.startswith("ppt/media/"):
            out_map[p] = optimize_raster_blob(p, files_map[p], max_dim=max_raster_dim)
        elif p.endswith(".xml") and p.startswith(("ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/")):
            try:
                x_root = ET.fromstring(files_map[p])
                cnvs = x_root.findall(f".//{{{P_NS}}}cNvPr")
                ids_list = [nv.get("id") for nv in cnvs]
                if len(ids_list) != len(set(ids_list)):
                    seen_ids: Set[int] = set()
                    mx_id = max([int(i) for i in ids_list if i and i.isdigit()] or [1])
                    for nv in cnvs:
                        ri = nv.get("id") or ""
                        if ri.isdigit() and int(ri) >= 1 and int(ri) not in seen_ids:
                            seen_ids.add(int(ri))
                        else:
                            mx_id += 1
                            nv.set("id", str(mx_id))
                            seen_ids.add(mx_id)
                    out_map[p] = ET.tostring(x_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
                else:
                    out_map[p] = files_map[p]
            except Exception:
                out_map[p] = files_map[p]
        else:
            out_map[p] = files_map[p]

    out_p = Path(out_pptx)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(str(out_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in out_map.items():
            zout.writestr(k, v)
    return {
        "parts_kept": len(out_map),
        "parts_dropped": max(0, len(files_map) - len(out_map)),
        "size_mb": round(out_p.stat().st_size / (1024 * 1024), 2),
    }


def _pick_cleanest_existing_anchor_layout(
    anchor_map: dict[str, bytes],
    anchor_slides: Optional[list[str]] = None,
) -> str:
    # Identify which slideMaster(s) are actually used by the anchor deck's content slides
    # so donor slides NEVER attach to an unused orphan white default Office slideMaster!
    active_masters: Set[str] = set()
    active_layouts: Set[str] = set()
    slides_to_check = list(anchor_slides or [])
    if len(slides_to_check) > 2:
        slides_to_check = slides_to_check[1:-1] or slides_to_check
    for sp in slides_to_check:
        rp = _rels_path_for(sp)
        if rp not in anchor_map:
            continue
        for r in ET.fromstring(anchor_map[rp]):
            if r.get("Type") == REL_TYPE_LAYOUT:
                lp = _resolve_rel_target(sp, r.get("Target", ""))
                active_layouts.add(lp)
                lrp = _rels_path_for(lp)
                if lrp in anchor_map:
                    for lr in ET.fromstring(anchor_map[lrp]):
                        if lr.get("Type") == REL_TYPE_MASTER:
                            active_masters.add(_resolve_rel_target(lp, lr.get("Target", "")))

    best_path: Optional[str] = None
    best_score = 10**9
    for k, blob in anchor_map.items():
        if k.startswith("ppt/slideLayouts/slideLayout") and k.endswith(".xml"):
            lrp = _rels_path_for(k)
            lay_master = ""
            master_has_theme = False
            if lrp in anchor_map:
                for lr in ET.fromstring(anchor_map[lrp]):
                    if lr.get("Type") == REL_TYPE_MASTER:
                        lay_master = _resolve_rel_target(k, lr.get("Target", ""))
                        break
            if lay_master and lay_master in anchor_map and _rels_path_for(lay_master) in anchor_map:
                for mr in ET.fromstring(anchor_map[_rels_path_for(lay_master)]):
                    if (mr.get("Type") or "").endswith("/theme") and _resolve_rel_target(lay_master, mr.get("Target", "")) in anchor_map:
                        master_has_theme = True
                        break
            root = ET.fromstring(blob)
            ltype = (root.get("type") or "").lower()
            sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            non_ph = 0
            if sp_tree is not None:
                for ch in sp_tree:
                    ln = ch.tag.split("}")[-1]
                    if ln in ("sp", "pic", "grpSp", "graphicFrame") and ch.find(f".//{{{P_NS}}}ph") is None:
                        non_ph += 1
            chain_pen = 0 if (lay_master and master_has_theme) else 20000
            master_pen = 0 if (not active_masters or lay_master in active_masters) else 5000
            active_lay_bonus = -2 if k in active_layouts else 0
            score = chain_pen + master_pen + non_ph * 10 + (0 if ltype == "blank" else 3) + active_lay_bonus
            if score < best_score:
                best_score = score
                best_path = k
    if not best_path:
        raise RuntimeError("No slideLayout found in anchor deck!")
    return best_path


def extract_inherited_bg_or_backdrops(
    donor_map: dict[str, bytes],
    slide_path: str,
) -> Tuple[Optional[ET._Element], Optional[str], list[Tuple[ET._Element, str]]]:
    """Walk `slide -> slideLayout -> slideMaster` to materialize `<p:bg>` or full-canvas backdrops."""
    sl_root = ET.fromstring(donor_map[slide_path])
    cSld = sl_root.find(f"{{{P_NS}}}cSld")
    if cSld is not None and cSld.find(f"{{{P_NS}}}bg") is not None:
        return None, None, []

    layout_part: Optional[str] = None
    master_part: Optional[str] = None
    sl_rels_p = _rels_path_for(slide_path)
    if sl_rels_p in donor_map:
        for r in ET.fromstring(donor_map[sl_rels_p]):
            if r.get("Type") == REL_TYPE_LAYOUT:
                layout_part = _resolve_rel_target(slide_path, r.get("Target", ""))
                break
    if layout_part and _rels_path_for(layout_part) in donor_map:
        for r in ET.fromstring(donor_map[_rels_path_for(layout_part)]):
            if r.get("Type") == REL_TYPE_MASTER:
                master_part = _resolve_rel_target(layout_part, r.get("Target", ""))
                break

    found_bg: Optional[ET._Element] = None
    bg_owner: Optional[str] = None
    for anc in (layout_part, master_part):
        if anc and anc in donor_map:
            anc_root = ET.fromstring(donor_map[anc])
            anc_csld = anc_root.find(f"{{{P_NS}}}cSld")
            if anc_csld is not None:
                bg_el = anc_csld.find(f"{{{P_NS}}}bg")
                if bg_el is not None:
                    found_bg = copy.deepcopy(bg_el)
                    bg_owner = anc
                    break

    pres_d = ET.fromstring(donor_map["ppt/presentation.xml"])
    sz_el = pres_d.find(f"{{{P_NS}}}sldSz")
    sw = int(sz_el.get("cx", "12192000")) if sz_el is not None else 12192000
    sh = int(sz_el.get("cy", "6858000")) if sz_el is not None else 6858000

    def _has_full_canvas_backdrop(sp_tree: Optional[ET._Element]) -> list[ET._Element]:
        res: list[ET._Element] = []
        if sp_tree is None:
            return res
        for ch in sp_tree:
            ln = ch.tag.split("}")[-1]
            if ln not in ("pic", "sp") or ch.find(f".//{{{P_NS}}}ph") is not None:
                continue
            xf = ch.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
            ext = xf.find(f"{{{A_NS}}}ext") if xf is not None else None
            if ext is None:
                continue
            if int(ext.get("cx", "0")) >= sw * 0.88 and int(ext.get("cy", "0")) >= sh * 0.88:
                tx = "".join(t.text or "" for t in ch.findall(f".//{{{A_NS}}}t")).strip()
                if not tx:
                    res.append(copy.deepcopy(ch))
        return res

    slide_sp_tree = cSld.find(f"{{{P_NS}}}spTree") if cSld is not None else None
    backdrops: list[Tuple[ET._Element, str]] = []
    if not _has_full_canvas_backdrop(slide_sp_tree):
        for anc in (master_part, layout_part):
            if anc and anc in donor_map:
                anc_tree = ET.fromstring(donor_map[anc]).find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
                for b_sh in _has_full_canvas_backdrop(anc_tree):
                    backdrops.append((b_sh, anc))

    return found_bg, bg_owner, backdrops


def _sanitize_slide_xml_tree(sl_root: ET._Element) -> None:
    """Remove timing triggers, custDataLst/tags, creationId GUIDs, empty extLst, and duplicate cNvPr shape IDs."""
    for t_el in list(sl_root.findall(f"{{{P_NS}}}timing")):
        sl_root.remove(t_el)
    for tag_ln in ("custDataLst", "tags"):
        for el in list(sl_root.findall(f".//{{{P_NS}}}{tag_ln}")):
            if el.getparent() is not None:
                el.getparent().remove(el)
    creation_guid_uris = (
        "FF2B5EF4-FFF2-40B4-BE49-F238E27FC236",
        "BB962C8B-B14F-4D97-AF65-F5344CB8AC3E",
    )
    for ns_uri in (A_NS, P_NS):
        for ext_lst in list(sl_root.findall(f".//{{{ns_uri}}}extLst")):
            for ext_el in list(ext_lst):
                u_val = ext_el.get("uri") or ""
                if any(g in u_val for g in creation_guid_uris):
                    ext_lst.remove(ext_el)
            if len(ext_lst) == 0 and ext_lst.getparent() is not None:
                ext_lst.getparent().remove(ext_lst)

    seen_cnv_ids: Set[int] = set()
    all_cnv = sl_root.findall(f".//{{{P_NS}}}cNvPr")
    max_cnv_id = max([int(nv.get("id", "1")) for nv in all_cnv if (nv.get("id") or "").isdigit()] or [1])
    for nv in all_cnv:
        raw_id = nv.get("id") or ""
        if raw_id.isdigit() and int(raw_id) >= 1 and int(raw_id) not in seen_cnv_ids:
            seen_cnv_ids.add(int(raw_id))
        else:
            max_cnv_id += 1
            nv.set("id", str(max_cnv_id))
            seen_cnv_ids.add(max_cnv_id)


def _normalize_section_divider_ordinal(
    sl_root: ET._Element,
    ordinal: int,
    slide_sz: Tuple[int, int],
) -> bool:
    """Stamp monotonic chapter ordinal (`01`/`02`/`03` or `1`/`2`/`3`) onto cloned `section_divider` badge shapes."""
    if ordinal < 1:
        return False
    _sw, sh = slide_sz
    changed = False
    for sp in sl_root.findall(f".//{{{P_NS}}}sp"):
        # Skip slide-number placeholders and tiny bottom-edge footer page numbers
        nv_pr = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr")
        ph = nv_pr.find(f"{{{P_NS}}}ph") if nv_pr is not None else None
        if ph is not None and (ph.get("type") or "") in ("sldNum", "ftr", "dt"):
            continue
        xf = sp.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
        off = xf.find(f"{{{A_NS}}}off") if xf is not None else None
        if off is not None and sh > 0 and int(off.get("y", "0") or 0) >= int(sh * 0.88):
            continue

        t_nodes = sp.findall(f".//{{{A_NS}}}t")
        if not t_nodes:
            continue
        raw_txt = "".join(t.text or "" for t in t_nodes)
        stripped = raw_txt.strip()
        if not stripped:
            continue

        new_txt: Optional[str] = None
        if re.fullmatch(r"0[1-9]|1[0-9]", stripped):
            new_txt = f"{ordinal:02d}"
        elif re.fullmatch(r"[1-9]", stripped):
            new_txt = str(ordinal)
        elif (m_pref := _DIVIDER_PREFIX_ORD_RE.fullmatch(raw_txt)) is not None:
            num_tok = m_pref.group(2)
            fmt_num = f"{ordinal:02d}" if (len(num_tok) >= 2 and num_tok.startswith("0")) else str(ordinal)
            new_txt = f"{m_pref.group(1)}{fmt_num}{m_pref.group(3)}"
        elif stripped in set(_CN_UPPER_DIGITS.values()) and ordinal in _CN_UPPER_DIGITS:
            new_txt = _CN_UPPER_DIGITS[ordinal]
        elif (m_cn := _DIVIDER_CN_CHAPTER_RE.fullmatch(raw_txt)) is not None and ordinal in _CN_LOWER_DIGITS:
            new_txt = f"{m_cn.group(1)}{_CN_LOWER_DIGITS[ordinal]}{m_cn.group(3)}"

        if new_txt is not None and new_txt != raw_txt:
            t_nodes[0].text = new_txt
            for extra_t in t_nodes[1:]:
                extra_t.text = ""
            changed = True
    return changed


def _scale_shape_element_if_needed(ch: ET._Element, donor_sz: Tuple[int, int], anchor_sz: Tuple[int, int]) -> None:
    dcx, dcy = donor_sz
    acx, acy = anchor_sz
    if dcx <= 0 or dcy <= 0 or (abs(dcx - acx) < 1000 and abs(dcy - acy) < 1000):
        return
    sx, sy = acx / float(dcx), acy / float(dcy)
    xf = ch.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
    if xf is None:
        xf = ch.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
    if xf is None:
        xf = ch.find(f"{{{P_NS}}}xfrm")
    if xf is None:
        return
    off = xf.find(f"{{{A_NS}}}off")
    ext = xf.find(f"{{{A_NS}}}ext")
    if off is not None:
        off.set("x", str(int(round(int(off.get("x", "0")) * sx))))
        off.set("y", str(int(round(int(off.get("y", "0")) * sy))))
    if ext is not None:
        ext.set("cx", str(max(12700, int(round(int(ext.get("cx", "0")) * sx)))))
        ext.set("cy", str(max(12700, int(round(int(ext.get("cy", "0")) * sy)))))


def _scale_top_level_shapes_if_needed(sl_root: ET._Element, donor_sz: Tuple[int, int], anchor_sz: Tuple[int, int]) -> None:
    dcx, dcy = donor_sz
    acx, acy = anchor_sz
    if dcx <= 0 or dcy <= 0 or (abs(dcx - acx) < 1000 and abs(dcy - acy) < 1000):
        return
    sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if sp_tree is None:
        return
    for ch in sp_tree:
        if ch.tag.split("}")[-1] in ("nvGrpSpPr", "grpSpPr"):
            continue
        _scale_shape_element_if_needed(ch, donor_sz, anchor_sz)


def _clone_part_recursive(
    src_id: str,
    src_map: dict[str, bytes],
    src_def: dict[str, str],
    src_ovr: dict[str, str],
    src_part: str,
    tag_prefix: str,
    dest_map: dict[str, bytes],
    dest_def: dict[str, str],
    dest_ovr: dict[str, str],
    copied_parts: dict[Tuple[str, str], str],
    counter_ref: list[int],
    *,
    passthrough_non_chart: bool = False,
) -> str:
    """Recursively copy a part and its OOXML `.rels` subtree into `dest_map`."""
    is_per_slide_exclusive = src_part.startswith(_PER_SLIDE_EXCLUSIVE_PREFIXES)
    key = (f"{src_id}#{tag_prefix}", src_part) if is_per_slide_exclusive else (src_id, src_part)
    if key in copied_parts:
        return copied_parts[key]
    if src_part not in src_map:
        return src_part
    if passthrough_non_chart and not src_part.startswith("ppt/slides/") and not is_per_slide_exclusive:
        copied_parts[key] = src_part
        return src_part

    dirname = posixpath.dirname(src_part)
    basename = posixpath.basename(src_part)
    while True:
        idx = counter_ref[0]
        counter_ref[0] += 1
        dest_part = f"{dirname}/{tag_prefix}_{idx}_{basename}" if dirname else f"{tag_prefix}_{idx}_{basename}"
        if dest_part not in dest_map:
            break

    copied_parts[key] = dest_part
    dest_map[dest_part] = src_map[src_part]
    ext_low = posixpath.splitext(basename)[1].lstrip(".").lower()
    if src_part in src_ovr:
        dest_ovr[dest_part] = src_ovr[src_part]
    elif ext_low and ext_low in src_def and ext_low not in dest_def:
        dest_def[ext_low] = src_def[ext_low]

    s_rels_p = _rels_path_for(src_part)
    if s_rels_p in src_map:
        r_root = ET.fromstring(src_map[s_rels_p])
        for r_el in list(r_root):
            if r_el.get("TargetMode") == "External":
                continue
            if (r_el.get("Type") or "") in (REL_TYPE_NOTES, REL_TYPE_COMMENTS, REL_TYPE_TAGS):
                r_root.remove(r_el)
                continue
            tgt_part = _resolve_rel_target(src_part, r_el.get("Target", ""))
            mapped_tgt = _clone_part_recursive(
                src_id,
                src_map,
                src_def,
                src_ovr,
                tgt_part,
                tag_prefix,
                dest_map,
                dest_def,
                dest_ovr,
                copied_parts,
                counter_ref,
                passthrough_non_chart=passthrough_non_chart,
            )
            r_el.set("Target", posixpath.relpath(mapped_tgt, posixpath.dirname(dest_part)))
        dest_map[_rels_path_for(dest_part)] = ET.tostring(
            r_root, xml_declaration=True, encoding="UTF-8", standalone="yes"
        )
    return dest_part


def _remap_subtree_rids(
    el_sub: ET._Element,
    owner_part: str,
    owner_slide_part: str,
    src_id: str,
    src_map: dict[str, bytes],
    src_def: dict[str, str],
    src_ovr: dict[str, str],
    tag_prefix: str,
    dest_map: dict[str, bytes],
    dest_def: dict[str, str],
    dest_ovr: dict[str, str],
    sl_rels: ET._Element,
    used_rids: set[str | None],
    copied_parts: dict[Tuple[str, str], str],
    counter_ref: list[int],
    *,
    passthrough_non_chart: bool = False,
) -> None:
    """Remap all `r:embed` / `r:link` / `r:id` attributes inside `el_sub` onto `sl_rels`."""
    owner_rels_p = _rels_path_for(owner_part)
    if owner_rels_p not in src_map:
        return
    o_r2el = {r.get("Id"): r for r in ET.fromstring(src_map[owner_rels_p])}
    rel_base = posixpath.dirname(owner_slide_part)
    for node in el_sub.iter():
        for ak, av in list(node.attrib.items()):
            if ak in (f"{{{R_NS}}}embed", f"{{{R_NS}}}link", f"{{{R_NS}}}id") and av in o_r2el:
                orel = o_r2el[av]
                if orel.get("TargetMode") == "External":
                    continue
                otgt = _resolve_rel_target(owner_part, orel.get("Target", ""))
                mapped = _clone_part_recursive(
                    src_id,
                    src_map,
                    src_def,
                    src_ovr,
                    otgt,
                    tag_prefix,
                    dest_map,
                    dest_def,
                    dest_ovr,
                    copied_parts,
                    counter_ref,
                    passthrough_non_chart=passthrough_non_chart,
                )
                k = 1
                while f"rId{k}" in used_rids:
                    k += 1
                nrid = f"rId{k}"
                used_rids.add(nrid)
                nrel = ET.SubElement(sl_rels, f"{{{REL_NS}}}Relationship")
                nrel.set("Id", nrid)
                nrel.set("Type", orel.get("Type") or "")
                nrel.set("Target", posixpath.relpath(mapped, rel_base))
                node.set(ak, nrid)


def _rebuild_content_types_xml(
    ct_blob: bytes,
    dest_defaults: dict[str, str],
    dest_overrides: dict[str, str],
) -> bytes:
    ct_root = ET.fromstring(ct_blob)
    for el in list(ct_root):
        ln = el.tag.split("}")[-1]
        if ln == "Default" and (el.get("Extension") or "").lower() in dest_defaults:
            ct_root.remove(el)
        elif ln == "Override":
            ct_root.remove(el)
    for ext_k, ct_v in sorted(dest_defaults.items()):
        ET.SubElement(ct_root, f"{{{CT_NS}}}Default", Extension=ext_k, ContentType=ct_v)
    for pn, ct_v in sorted(dest_overrides.items()):
        ET.SubElement(ct_root, f"{{{CT_NS}}}Override", PartName="/" + pn.lstrip("/"), ContentType=ct_v)
    return ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def _slide_size_emu(fmap: dict[str, bytes]) -> Tuple[int, int]:
    pres = ET.fromstring(fmap["ppt/presentation.xml"])
    sz = pres.find(f"{{{P_NS}}}sldSz")
    if sz is None:
        return (12192000, 6858000)
    return (int(sz.get("cx", "12192000")), int(sz.get("cy", "6858000")))


def compose_pure_ooxml(recipe_or_path: dict[str, Any] | str | Path, out_pptx: str | Path | None = None) -> dict[str, Any]:
    """Assemble anchor + borrowed donor slides via pure Python OOXML cloning + BFS GC."""
    if isinstance(recipe_or_path, (str, Path)):
        recipe = json.loads(Path(recipe_or_path).read_text(encoding="utf-8"))
    else:
        recipe = dict(recipe_or_path)

    target_out = str(out_pptx or recipe["out_pptx"])
    anchor_abs = str(Path(recipe["anchor_pptx"]).resolve())
    bg_mode = recipe.get("bg_mode", "donor")
    seq: list[dict[str, Any]] = recipe["sequence"]

    dest_map = _read_zip_map(anchor_abs)
    dest_defaults, dest_overrides = _get_ct_lookup(dest_map)
    anchor_sz = _slide_size_emu(dest_map)

    anchor_orig_map = dict(dest_map)
    anchor_slides = _ordered_slide_paths(anchor_orig_map)

    # Pre-recolor donor slides whose color_family mismatches anchor_color_family when requested
    anchor_fam = recipe.get("anchor_color_family") or recipe.get("resolved_style")
    recolored_srcs: dict[str, str] = {}
    tmp_dir_obj = tempfile.TemporaryDirectory(prefix="openppt_splice_")
    try:
        if recipe.get("recolor_mismatched_donors") and anchor_fam:
            from .full_stack_recolor import ALL_RECOLOR_PRESETS, infer_source_band, recolor_pptx_full_stack
            if anchor_fam in ALL_RECOLOR_PRESETS:
                for item in seq:
                    src_p = str(Path(item["src"]).resolve())
                    if src_p == anchor_abs:
                        continue
                    cf = item.get("color_family")
                    if cf and cf != anchor_fam and src_p not in recolored_srcs:
                        out_tmp = Path(tmp_dir_obj.name) / f"recol_{len(recolored_srcs)}_{Path(src_p).name}"
                        recolor_pptx_full_stack(src_p, out_tmp, to_style=anchor_fam, from_band=infer_source_band(cf))
                        recolored_srcs[src_p] = str(out_tmp)

        for old_sl in list(dest_map.keys()):
            if old_sl.startswith("ppt/slides/slide") and old_sl.endswith(".xml"):
                del dest_map[old_sl]
                dest_overrides.pop(old_sl, None)
            elif old_sl.startswith("ppt/slides/_rels/slide") and old_sl.endswith(".xml.rels"):
                del dest_map[old_sl]

        clean_layout_path = _pick_cleanest_existing_anchor_layout(dest_map, anchor_slides=anchor_slides)
        anchor_ct_def, anchor_ct_ovr = _get_ct_lookup(anchor_orig_map)
        anchor_stage_lum, anchor_dark_bg, anchor_dark_backdrops = _extract_anchor_dark_stage_bundle(
            anchor_orig_map,
            anchor_slides,
            anchor_sz,
            clean_layout_path,
        )
        donor_cache: dict[str, Tuple[dict[str, bytes], list[str], dict[str, str], dict[str, str], Tuple[int, int]]] = {
            anchor_abs: (anchor_orig_map, anchor_slides, anchor_ct_def, anchor_ct_ovr, anchor_sz)
        }
        copied_donor_parts: dict[Tuple[str, str], str] = {}
        part_counter = [1]

        def _copy_donor_part_recursive(
            donor_abs: str,
            donor_map: dict[str, bytes],
            d_def: dict[str, str],
            d_ovr: dict[str, str],
            donor_part: str,
            tag_prefix: str,
        ) -> str:
            return _clone_part_recursive(
                donor_abs,
                donor_map,
                d_def,
                d_ovr,
                donor_part,
                tag_prefix,
                dest_map,
                dest_defaults,
                dest_overrides,
                copied_donor_parts,
                part_counter,
                passthrough_non_chart=(donor_abs == anchor_abs),
            )

        new_slide_paths: list[str] = []
        bg_transplanted = 0
        section_divider_ord = 0

        for out_i, item in enumerate(seq, start=1):
            raw_src = str(Path(item["src"]).resolve())
            src_abs = recolored_srcs.get(raw_src, raw_src)
            pno = int(item["slide"])
            if src_abs not in donor_cache:
                dm = _read_zip_map(src_abs)
                donor_cache[src_abs] = (dm, _ordered_slide_paths(dm), *_get_ct_lookup(dm), _slide_size_emu(dm))
            d_map, d_slides, d_def, d_ovr, d_sz = donor_cache[src_abs]
            if pno < 1 or pno > len(d_slides):
                raise IndexError(f"Slide {pno} out of range 1..{len(d_slides)} in {src_abs}")

            orig_slide_part = d_slides[pno - 1]
            is_anchor = src_abs == anchor_abs
            tag_pref = f"anc{out_i}" if is_anchor else f"dnr{out_i}"

            sl_root = ET.fromstring(d_map[orig_slide_part])
            orig_rels_p = _rels_path_for(orig_slide_part)
            sl_rels = (
                ET.fromstring(d_map[orig_rels_p])
                if orig_rels_p in d_map
                else ET.Element(f"{{{REL_NS}}}Relationships")
            )
            dest_slide_part = f"ppt/slides/slide{out_i}.xml"
            used_rids = {r.get("Id") for r in sl_rels}

            orig_rel_els = list(sl_rels)

            def _alloc_rid() -> str:
                k = 1
                while f"rId{k}" in used_rids:
                    k += 1
                rid_s = f"rId{k}"
                used_rids.add(rid_s)
                return rid_s

            def _import_foreign_rids_from_source(
                el_sub: ET._Element,
                owner_part: str,
                src_id_key: str,
                src_fmap: dict[str, bytes],
                src_ct_def: dict[str, str],
                src_ct_ovr: dict[str, str],
                prefix: str,
            ) -> None:
                owner_rels_p = _rels_path_for(owner_part)
                if owner_rels_p not in src_fmap:
                    return
                o_r2el = {r.get("Id"): r for r in ET.fromstring(src_fmap[owner_rels_p])}
                for node in el_sub.iter():
                    for ak, av in list(node.attrib.items()):
                        if ak in (f"{{{R_NS}}}embed", f"{{{R_NS}}}link", f"{{{R_NS}}}id") and av in o_r2el:
                            orel = o_r2el[av]
                            if orel.get("TargetMode") == "External":
                                continue
                            otgt = _resolve_rel_target(owner_part, orel.get("Target", ""))
                            mapped = _copy_donor_part_recursive(
                                src_id_key,
                                src_fmap,
                                src_ct_def,
                                src_ct_ovr,
                                otgt,
                                prefix,
                            )
                            nrid = _alloc_rid()
                            nrel = ET.SubElement(sl_rels, f"{{{REL_NS}}}Relationship")
                            nrel.set("Id", nrid)
                            nrel.set("Type", orel.get("Type") or "")
                            nrel.set("Target", posixpath.relpath(mapped, "ppt/slides"))
                            node.set(ak, nrid)

            # Remap slide's own relationships first (keep anchor's own valid layout intact; re-parent donors onto clean blank layout!)
            saw_layout_rel = False
            for rel in orig_rel_els:
                if rel.get("TargetMode") == "External":
                    continue
                rtype = rel.get("Type") or ""
                if rtype in (REL_TYPE_NOTES, REL_TYPE_COMMENTS, REL_TYPE_TAGS):
                    sl_rels.remove(rel)
                    continue
                if rtype == REL_TYPE_LAYOUT:
                    if saw_layout_rel:
                        sl_rels.remove(rel)
                        continue
                    saw_layout_rel = True
                    if not is_anchor:
                        rel.set("Target", posixpath.relpath(clean_layout_path, "ppt/slides"))
                    else:
                        tgt = _resolve_rel_target(orig_slide_part, rel.get("Target", ""))
                        lay_ok = False
                        if tgt in dest_map and _rels_path_for(tgt) in dest_map:
                            for lr in ET.fromstring(dest_map[_rels_path_for(tgt)]):
                                if lr.get("Type") == REL_TYPE_MASTER:
                                    mp = _resolve_rel_target(tgt, lr.get("Target", ""))
                                    if mp in dest_map and _rels_path_for(mp) in dest_map:
                                        for mr in ET.fromstring(dest_map[_rels_path_for(mp)]):
                                            if (mr.get("Type") or "").endswith("/theme") and _resolve_rel_target(mp, mr.get("Target", "")) in dest_map:
                                                lay_ok = True
                                                break
                        use_lay = tgt if lay_ok else clean_layout_path
                        rel.set("Target", posixpath.relpath(use_lay, "ppt/slides"))
                    continue
                if rtype.endswith("/slide"):
                    sl_rels.remove(rel)
                    continue
                tgt = _resolve_rel_target(orig_slide_part, rel.get("Target", ""))
                mapped_tgt = _copy_donor_part_recursive(src_abs, d_map, d_def, d_ovr, tgt, tag_pref)
                rel.set("Target", posixpath.relpath(mapped_tgt, "ppt/slides"))
            if not saw_layout_rel:
                l_rid = _alloc_rid()
                l_rel = ET.SubElement(sl_rels, f"{{{REL_NS}}}Relationship")
                l_rel.set("Id", l_rid)
                l_rel.set("Type", REL_TYPE_LAYOUT)
                l_rel.set("Target", posixpath.relpath(clean_layout_path, "ppt/slides"))

            if not is_anchor:
                _scale_top_level_shapes_if_needed(sl_root, d_sz, anchor_sz)
                if bg_mode == "donor":
                    inh_bg, bg_owner, inh_backdrops = extract_inherited_bg_or_backdrops(d_map, orig_slide_part)
                    if inh_bg is not None and bg_owner is not None:
                        _import_foreign_rids_from_source(inh_bg, bg_owner, src_abs, d_map, d_def, d_ovr, tag_pref)
                        cSld = sl_root.find(f"{{{P_NS}}}cSld")
                        if cSld is not None:
                            cSld.insert(0, inh_bg)
                            bg_transplanted += 1
                    if inh_backdrops:
                        sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
                        if sp_tree is not None:
                            ins_pos = 2
                            max_id = max(
                                [int(nv.get("id", "1")) for nv in sp_tree.findall(f".//{{{P_NS}}}cNvPr") if nv.get("id", "").isdigit()] or [10]
                            )
                            for bd_sh, bd_owner in inh_backdrops:
                                _import_foreign_rids_from_source(bd_sh, bd_owner, src_abs, d_map, d_def, d_ovr, tag_pref)
                                for nv in bd_sh.findall(f".//{{{P_NS}}}cNvPr"):
                                    max_id += 1
                                    nv.set("id", str(max_id))
                                _tag_grafted_backdrop_element(bd_sh)
                                _scale_shape_element_if_needed(bd_sh, d_sz, anchor_sz)
                                sp_tree.insert(ins_pos, bd_sh)
                                ins_pos += 1
                            bg_transplanted += 1

                # Dark-stage safety net: if anchor inner stage is dark (<0.35) while spliced donor slide
                # has no dark background of its own (effective luminance >0.55), graft anchor's dark stage!
                if anchor_stage_lum < 0.35:
                    donor_eff_lum = _estimate_slide_stage_luminance(
                        dest_map,
                        sl_root,
                        dest_slide_part,
                        anchor_sz,
                        slide_rels_el=sl_rels,
                        layout_override=clean_layout_path,
                    )
                    if donor_eff_lum > 0.55:
                        cSld = sl_root.find(f"{{{P_NS}}}cSld")
                        sp_tree = cSld.find(f"{{{P_NS}}}spTree") if cSld is not None else None
                        _, _, dest_scheme = _resolve_slide_chain_and_scheme(
                            dest_map,
                            dest_slide_part,
                            slide_rels_el=sl_rels,
                            layout_override=clean_layout_path,
                        )
                        if cSld is not None:
                            old_bg = cSld.find(f"{{{P_NS}}}bg")
                            if old_bg is not None:
                                cSld.remove(old_bg)
                        if sp_tree is not None:
                            for l_bd in list(_extract_full_canvas_backdrops_from_tree(sp_tree, anchor_sz[0], anchor_sz[1])):
                                la = _shape_element_lum_alpha(l_bd, dest_slide_part, dest_map, dest_scheme, rels_el_override=sl_rels)
                                if la is None or (la[0] > 0.55 and la[1] >= 0.4):
                                    sp_tree.remove(l_bd)
                        if (sl_root.get("showMasterSp") or "1").lower() in ("0", "false"):
                            sl_root.attrib.pop("showMasterSp", None)

                        grafted_dark = False
                        if anchor_dark_bg is not None and cSld is not None:
                            bg_clone = copy.deepcopy(anchor_dark_bg[0])
                            _import_foreign_rids_from_source(
                                bg_clone,
                                anchor_dark_bg[1],
                                anchor_abs,
                                anchor_orig_map,
                                anchor_ct_def,
                                anchor_ct_ovr,
                                "anc",
                            )
                            cSld.insert(0, bg_clone)
                            grafted_dark = True
                        if anchor_dark_backdrops and sp_tree is not None:
                            ins_pos = 2
                            max_id = max(
                                [int(nv.get("id", "1")) for nv in sp_tree.findall(f".//{{{P_NS}}}cNvPr") if nv.get("id", "").isdigit()] or [10]
                            )
                            for anc_bd_el, anc_bd_owner in anchor_dark_backdrops:
                                bd_clone = copy.deepcopy(anc_bd_el)
                                _import_foreign_rids_from_source(
                                    bd_clone,
                                    anc_bd_owner,
                                    anchor_abs,
                                    anchor_orig_map,
                                    anchor_ct_def,
                                    anchor_ct_ovr,
                                    "anc",
                                )
                                for nv in bd_clone.findall(f".//{{{P_NS}}}cNvPr"):
                                    max_id += 1
                                    nv.set("id", str(max_id))
                                _tag_grafted_backdrop_element(bd_clone)
                                sp_tree.insert(ins_pos, bd_clone)
                                ins_pos += 1
                            grafted_dark = True

                        post_lum = _estimate_slide_stage_luminance(
                            dest_map,
                            sl_root,
                            dest_slide_part,
                            anchor_sz,
                            slide_rels_el=sl_rels,
                            layout_override=clean_layout_path,
                        )
                        if post_lum > 0.55 and cSld is not None:
                            old_bg = cSld.find(f"{{{P_NS}}}bg")
                            if old_bg is not None:
                                cSld.remove(old_bg)
                            fb_bg = ET.Element(f"{{{P_NS}}}bg")
                            fb_pr = ET.SubElement(fb_bg, f"{{{P_NS}}}bgPr")
                            fb_sf = ET.SubElement(fb_pr, f"{{{A_NS}}}solidFill")
                            ET.SubElement(fb_sf, f"{{{A_NS}}}srgbClr", val="0B1120")
                            ET.SubElement(fb_pr, f"{{{A_NS}}}effectLst")
                            cSld.insert(0, fb_bg)
                            grafted_dark = True
                        if grafted_dark:
                            bg_transplanted += 1

            if str(item.get("target_scene") or "") == "section_divider":
                section_divider_ord += 1
                _normalize_section_divider_ordinal(sl_root, section_divider_ord, anchor_sz)

            _sanitize_slide_xml_tree(sl_root)
            dest_map[dest_slide_part] = ET.tostring(sl_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            dest_map[_rels_path_for(dest_slide_part)] = ET.tostring(sl_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")
            dest_overrides[dest_slide_part] = CT_SLIDE
            new_slide_paths.append(dest_slide_part)

        # Update ppt/presentation.xml <p:sldIdLst> + presentation.xml.rels
        pres_root = ET.fromstring(dest_map["ppt/presentation.xml"])
        pres_rels = ET.fromstring(dest_map["ppt/_rels/presentation.xml.rels"])
        used_p_rids = set()
        for rel in list(pres_rels):
            if rel.get("Type") == REL_TYPE_SLIDE:
                pres_rels.remove(rel)
            else:
                used_p_rids.add(rel.get("Id"))

        sld_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
        if sld_lst is None:
            sld_lst = ET.SubElement(pres_root, f"{{{P_NS}}}sldIdLst")
        for old_el in list(sld_lst):
            sld_lst.remove(old_el)

        pr_idx = 1
        for s_idx, sp_p in enumerate(new_slide_paths):
            while f"rId{pr_idx}" in used_p_rids:
                pr_idx += 1
            prid = f"rId{pr_idx}"
            used_p_rids.add(prid)
            rel_el = ET.SubElement(pres_rels, f"{{{REL_NS}}}Relationship")
            rel_el.set("Id", prid)
            rel_el.set("Type", REL_TYPE_SLIDE)
            rel_el.set("Target", posixpath.relpath(sp_p, "ppt"))
            sid_el = ET.SubElement(sld_lst, f"{{{P_NS}}}sldId")
            sid_el.set("id", str(256 + s_idx))
            sid_el.set(f"{{{R_NS}}}id", prid)

        dest_map["ppt/presentation.xml"] = ET.tostring(pres_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        dest_map["ppt/_rels/presentation.xml.rels"] = ET.tostring(pres_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")

        # Update [Content_Types].xml
        dest_map["[Content_Types].xml"] = _rebuild_content_types_xml(
            dest_map["[Content_Types].xml"], dest_defaults, dest_overrides
        )

        strip_audio_video_and_broken_slide_links(dest_map, set(new_slide_paths), strip_av=True, drop_notes=True)
        gc_stats = _gc_and_pack_pptx(dest_map, target_out, max_raster_dim=2048)

        return {
            "out_pptx": str(Path(target_out).resolve()),
            "slides": len(new_slide_paths),
            "bg_transplanted": bg_transplanted,
            "donors_recolored": len(recolored_srcs),
            **gc_stats,
        }
    finally:
        tmp_dir_obj.cleanup()


def graft_native_chart_or_table(
    target_pptx: str | Path,
    out_pptx: str | Path,
    *,
    target_slide_num: int,
    donor_pptx: str | Path,
    donor_slide_num: int,
    kind: str = "auto",
    frame_index: int = 0,
    target_box_pt: Optional[Tuple[float, float, float, float]] = None,
    replace_existing: bool = False,
) -> dict[str, Any]:
    """Losslessly graft a native `<c:chart>` (+ `.xlsx`) or `<a:tbl>` graphicFrame onto a slide.

    Args:
        target_pptx: Destination deck path.
        out_pptx: Output deck path (may equal `target_pptx`).
        target_slide_num: 1-based target slide index.
        donor_pptx: Source donor deck containing the styled native chart or table.
        donor_slide_num: 1-based donor slide index.
        kind: `'chart'`, `'table'`, or `'auto'` (prefers chart then table).
        frame_index: 0-based index among matching graphicFrames on the donor slide.
        target_box_pt: Optional `(x_pt, y_pt, w_pt, h_pt)` destination box. When omitted, scales
            donor geometry proportionally to match target slide dimensions.
        replace_existing: When True, removes matching existing graphicFrames (or those overlapping
            `target_box_pt`) on the target slide before inserting.
    """
    t_map = _read_zip_map(target_pptx)
    t_slides = _ordered_slide_paths(t_map)
    if target_slide_num < 1 or target_slide_num > len(t_slides):
        raise IndexError(f"target_slide_num {target_slide_num} out of range 1..{len(t_slides)}")
    t_slide_part = t_slides[target_slide_num - 1]
    t_def, t_ovr = _get_ct_lookup(t_map)
    t_sz = _slide_size_emu(t_map)

    d_abs = str(Path(donor_pptx).resolve())
    d_map = _read_zip_map(d_abs)
    d_slides = _ordered_slide_paths(d_map)
    if donor_slide_num < 1 or donor_slide_num > len(d_slides):
        raise IndexError(f"donor_slide_num {donor_slide_num} out of range 1..{len(d_slides)}")
    d_slide_part = d_slides[donor_slide_num - 1]
    d_def, d_ovr = _get_ct_lookup(d_map)
    d_sz = _slide_size_emu(d_map)

    d_root = ET.fromstring(d_map[d_slide_part])
    d_tree = d_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if d_tree is None:
        raise RuntimeError(f"Donor slide {donor_slide_num} has no spTree")

    C_URI = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    T_URI = "http://schemas.openxmlformats.org/drawingml/2006/table"

    def _classify_gf(gf: ET._Element) -> Optional[str]:
        gd = gf.find(f".//{{{A_NS}}}graphicData")
        if gd is None:
            return None
        uri = gd.get("uri") or ""
        if C_URI in uri or gd.find(".//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart") is not None:
            return "chart"
        if T_URI in uri or gd.find(f".//{{{A_NS}}}tbl") is not None:
            return "table"
        return None

    candidates: list[Tuple[str, ET._Element]] = []
    for gf in d_tree.findall(f".//{{{P_NS}}}graphicFrame"):
        g_kind = _classify_gf(gf)
        if g_kind is None:
            continue
        if kind == "auto" or kind == g_kind:
            candidates.append((g_kind, gf))
    if not candidates:
        raise RuntimeError(f"No native '{kind}' graphicFrame found on donor slide {donor_slide_num}")
    if kind == "auto":
        charts = [c for c in candidates if c[0] == "chart"]
        candidates = charts if charts else candidates
    sel_kind, src_gf = candidates[max(0, min(frame_index, len(candidates) - 1))]
    grafted = copy.deepcopy(src_gf)

    # Resolve donor slide -> layout/target proportions or explicit target_box_pt
    EMU_PER_PT = 12700
    xf = grafted.find(f"{{{P_NS}}}xfrm")
    if target_box_pt is not None and xf is not None:
        tx, ty, tw, th = (float(v) for v in target_box_pt)
        off = xf.find(f"{{{A_NS}}}off")
        ext = xf.find(f"{{{A_NS}}}ext")
        old_cx = int(ext.get("cx", "0") or 0) if ext is not None else 0
        new_cx = max(EMU_PER_PT, int(round(tw * EMU_PER_PT)))
        if off is not None:
            off.set("x", str(int(round(tx * EMU_PER_PT))))
            off.set("y", str(int(round(ty * EMU_PER_PT))))
        if ext is not None:
            ext.set("cx", str(new_cx))
            ext.set("cy", str(max(EMU_PER_PT, int(round(th * EMU_PER_PT)))))
        # Proportionally scale table column widths to prevent overflow when grafting <a:tbl>
        tbl = grafted.find(f".//{{{A_NS}}}tbl")
        if tbl is not None and old_cx > 0:
            grid = tbl.find(f"{{{A_NS}}}tblGrid")
            if grid is not None:
                cols = grid.findall(f"{{{A_NS}}}gridCol")
                sum_w = sum(max(1, int(c.get("w", "1"))) for c in cols)
                if sum_w > 0:
                    for ci, col in enumerate(cols):
                        w_val = int(round(int(col.get("w", "1")) * (new_cx / float(sum_w))))
                        col.set("w", str(max(EMU_PER_PT, w_val)))
    else:
        _scale_shape_element_if_needed(grafted, d_sz, t_sz)

    t_root = ET.fromstring(t_map[t_slide_part])
    t_tree = t_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if t_tree is None:
        raise RuntimeError(f"Target slide {target_slide_num} has no spTree")

    if replace_existing:
        for ch in list(t_tree):
            if ch.tag == f"{{{P_NS}}}graphicFrame" and _classify_gf(ch) == sel_kind:
                t_tree.remove(ch)

    t_rels_p = _rels_path_for(t_slide_part)
    t_rels = ET.fromstring(t_map[t_rels_p]) if t_rels_p in t_map else ET.Element(f"{{{REL_NS}}}Relationships")
    used_rids = {r.get("Id") for r in t_rels}
    copied_parts: dict[Tuple[str, str], str] = {}
    counter_ref = [1]
    _remap_subtree_rids(
        grafted,
        d_slide_part,
        t_slide_part,
        d_abs,
        d_map,
        d_def,
        d_ovr,
        f"grf{target_slide_num}",
        t_map,
        t_def,
        t_ovr,
        t_rels,
        used_rids,
        copied_parts,
        counter_ref,
        passthrough_non_chart=False,
    )

    max_id = max(
        [int(nv.get("id", "1")) for nv in t_tree.findall(f".//{{{P_NS}}}cNvPr") if nv.get("id", "").isdigit()] or [10]
    )
    for nv in grafted.findall(f".//{{{P_NS}}}cNvPr"):
        max_id += 1
        nv.set("id", str(max_id))
        if not nv.get("name"):
            nv.set("name", f"Grafted_{sel_kind}_{max_id}")

    t_tree.append(grafted)
    t_map[t_slide_part] = ET.tostring(t_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    t_map[t_rels_p] = ET.tostring(t_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")
    t_map["[Content_Types].xml"] = _rebuild_content_types_xml(t_map["[Content_Types].xml"], t_def, t_ovr)

    gc_stats = _gc_and_pack_pptx(t_map, out_pptx, max_raster_dim=2048)
    return {
        "out_pptx": str(Path(out_pptx).resolve()),
        "target_slide": target_slide_num,
        "donor_slide": donor_slide_num,
        "kind": sel_kind,
        **gc_stats,
    }

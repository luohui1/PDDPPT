"""Cross-Deck Shell, Backdrop & Top Navigation Chrome Harmonizer."""
from __future__ import annotations

import copy
import io
from pathlib import Path
from typing import Any, Optional, Sequence, Tuple

from lxml import etree as ET
from pptx import Presentation
from pptx.oxml.ns import qn

from .ooxml_splicer import (
    BACKDROP_GRAFT_NAME,
    _apply_ooxml_color_mods,
    _raster_blob_lum_alpha,
    _resolve_color_container,
    _rgb_rel_lum,
    _tag_grafted_backdrop_element,
)

EMU_PER_PT = 12700.0
_MID_DOT_CHARS = (chr(0xB7), chr(0x30FB))


def _shape_box_pt(el: ET._Element) -> Optional[Tuple[float, float, float, float]]:
    xf = el.find(f"{qn('p:spPr')}/{qn('a:xfrm')}")
    if xf is None:
        xf = el.find(f"{qn('p:grpSpPr')}/{qn('a:xfrm')}")
    if xf is None:
        xf = el.find(qn("p:xfrm"))
    if xf is None:
        return None
    off = xf.find(qn("a:off"))
    ext = xf.find(qn("a:ext"))
    if off is None or ext is None:
        return None
    return (
        float(off.get("x", 0)) / EMU_PER_PT,
        float(off.get("y", 0)) / EMU_PER_PT,
        float(ext.get("cx", 0)) / EMU_PER_PT,
        float(ext.get("cy", 0)) / EMU_PER_PT,
    )


def _set_shape_box_pt(el: ET._Element, x: float, y: float, w: float, h: float) -> None:
    xf = el.find(f"{qn('p:spPr')}/{qn('a:xfrm')}")
    if xf is None:
        xf = el.find(f"{qn('p:grpSpPr')}/{qn('a:xfrm')}")
    if xf is None:
        return
    off = xf.find(qn("a:off"))
    ext = xf.find(qn("a:ext"))
    if off is not None:
        off.set("x", str(int(round(x * EMU_PER_PT))))
        off.set("y", str(int(round(y * EMU_PER_PT))))
    if ext is not None:
        ext.set("cx", str(max(12700, int(round(w * EMU_PER_PT)))))
        ext.set("cy", str(max(12700, int(round(h * EMU_PER_PT)))))


def _nudge_shape_dy_pt(el: ET._Element, dy_pt: float) -> None:
    xf = el.find(f"{qn('p:spPr')}/{qn('a:xfrm')}")
    if xf is None:
        xf = el.find(f"{qn('p:grpSpPr')}/{qn('a:xfrm')}")
    if xf is None:
        xf = el.find(qn("p:xfrm"))
    if xf is None:
        return
    off = xf.find(qn("a:off"))
    if off is not None:
        off.set("y", str(int(round(float(off.get("y", 0)) + dy_pt * EMU_PER_PT))))


def _max_cnvpr_id(sp_tree: ET._Element) -> int:
    mx = 1
    for nv in sp_tree.findall(".//" + qn("p:cNvPr")):
        try:
            mx = max(mx, int(nv.get("id", "1")))
        except ValueError:
            pass
    return mx


def _build_local_idx(root: ET._Element, prefix: str = "el") -> dict[str, ET._Element]:
    out: dict[str, ET._Element] = {}

    def _walk(parent: ET._Element, cur: str) -> None:
        for i, ch in enumerate(parent):
            tag = ch.tag.split("}")[-1]
            p = f"{cur}.{tag[0]}{i}"
            out[p] = ch
            if tag == "grpSp":
                _walk(ch, p)

    _walk(root, prefix)
    return out


def _ensure_solid_color(rPr: ET._Element, hex_rgb: str) -> None:
    hex_clean = hex_rgb.lstrip("#").upper()
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill"):
        old = rPr.find(qn(tag))
        if old is not None:
            rPr.remove(old)
    sf = ET.Element(qn("a:solidFill"))
    ET.SubElement(sf, qn("a:srgbClr"), val=hex_clean)
    ln = rPr.find(qn("a:ln"))
    pos = list(rPr).index(ln) + 1 if ln is not None else 0
    rPr.insert(pos, sf)


def _set_typeface_safe(rPr: ET._Element, ea_font: str, latin_font: str) -> None:
    for tname in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tname))
        if el is not None:
            rPr.remove(el)
    insert_before = {qn("a:sym"), qn("a:hlinkClick"), qn("a:hlinkMouseOver"), qn("a:rtl"), qn("a:extLst")}
    pos = len(rPr)
    for i, ch in enumerate(rPr):
        if ch.tag in insert_before:
            pos = i
            break
    for off_i, (tn, face) in enumerate((("a:latin", latin_font), ("a:ea", ea_font), ("a:cs", latin_font))):
        el = ET.Element(qn(tn))
        el.set("typeface", face)
        rPr.insert(pos + off_i, el)


def _clone_element_across_slides(
    el: ET._Element,
    src_slide_part: Any,
    dst_slide_part: Any,
    next_id_start: int,
) -> Tuple[ET._Element, int]:
    """Deep-copy OOXML element, remap embedded blips, strip svgBlip/tags, assign fresh shape IDs."""
    cloned = copy.deepcopy(el)
    cur_id = next_id_start
    for nv in cloned.findall(".//" + qn("p:cNvPr")):
        nv.set("id", str(cur_id))
        cur_id += 1

    for ext in list(cloned.findall(".//" + qn("a:ext"))):
        if ext.get("uri") == "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}":
            parent = ext.getparent()
            if parent is not None:
                parent.remove(ext)
                if len(parent) == 0 and parent.getparent() is not None:
                    parent.getparent().remove(parent)

    for bad_tag in ("p:custDataLst", "p:tags", "a:hlinkClick", "a:hlinkHover"):
        for node in list(cloned.findall(".//" + qn(bad_tag))):
            if node.getparent() is not None:
                node.getparent().remove(node)

    for blip in cloned.findall(".//" + qn("a:blip")):
        old_rid = blip.get(qn("r:embed"))
        if old_rid and old_rid in src_slide_part.rels:
            blob = src_slide_part.related_part(old_rid).blob
            try:
                _, new_rid = dst_slide_part.get_or_add_image_part(io.BytesIO(blob))
            except ValueError:  # a format python-pptx cannot add (e.g. WEBP in a vault master): re-encode as PNG
                from PIL import Image  # noqa: PLC0415

                png = io.BytesIO()
                Image.open(io.BytesIO(blob)).save(png, "PNG")
                png.seek(0)
                _, new_rid = dst_slide_part.get_or_add_image_part(png)
            blip.set(qn("r:embed"), new_rid)
        for child_b in list(blip):
            if child_b.tag.endswith("}extLst"):
                for ext_el in list(child_b):
                    if "svgBlip" in ET.tostring(ext_el, encoding="unicode"):
                        child_b.remove(ext_el)
                if len(child_b) == 0:
                    blip.remove(child_b)
    return cloned, cur_id


def auto_detect_anchor_shell(
    anchor_slide: Any,
    sw_pt: float = 960.0,
    sh_pt: float = 540.0,
) -> Tuple[list[ET._Element], Optional[ET._Element]]:
    """Detect bottom-layer full-canvas backdrop elements and top HUD/navigation header group."""
    sp_tree = anchor_slide.shapes._spTree
    backdrop_els: list[ET._Element] = []
    top_chrome_el: Optional[ET._Element] = None
    slide_area = sw_pt * sh_pt
    started_fg = False

    for ch in sp_tree:
        tag = ch.tag.split("}")[-1]
        if tag in ("nvGrpSpPr", "grpSpPr", "extLst"):
            continue
        if ch.find(".//" + qn("p:ph")) is not None:
            continue
        bx = _shape_box_pt(ch)
        tx = "".join(t.text or "" for t in ch.findall(".//" + qn("a:t"))).strip()
        if bx is None:
            continue
        x, y, w, h = bx
        if y + h <= 0 or y >= sh_pt or x + w <= 0 or x >= sw_pt:
            continue
        if top_chrome_el is None and tag == "grpSp" and -15 <= y <= 24 and h <= 68 and w >= sw_pt * 0.50:
            top_chrome_el = ch
            started_fg = True
            continue
        if not started_fg and not tx:
            if tag in ("pic", "sp") and (w * h) >= slide_area * 0.35 and w >= sw_pt * 0.72:
                backdrop_els.append(ch)
                continue
            if (
                tag == "grpSp"
                and w >= sw_pt * 0.90
                and h >= sh_pt * 0.82
                and ch.find(".//" + qn("p:graphicFrame")) is None
            ):
                backdrop_els.append(ch)
                continue
        started_fg = True

    return backdrop_els, top_chrome_el


def _part_scheme_rgb(slide_obj: Any) -> dict[str, Tuple[int, int, int]]:
    raw_theme: dict[str, Tuple[int, int, int]] = {
        "dk1": (0, 0, 0),
        "lt1": (255, 255, 255),
        "dk2": (30, 41, 59),
        "lt2": (241, 245, 249),
        "accent1": (37, 99, 235),
    }
    try:
        master = slide_obj.slide_layout.slide_master
        for rel in master.part.rels.values():
            if not rel.is_external and (rel.reltype or "").endswith("/theme"):
                t_root = ET.fromstring(rel.target_part.blob)
                cs = t_root.find(".//" + qn("a:clrScheme"))
                if cs is not None:
                    for slot_el in cs:
                        sln = slot_el.tag.split("}")[-1]
                        resolved = _resolve_color_container(slot_el, raw_theme)
                        if resolved is not None:
                            raw_theme[sln] = resolved[0]
                break
        clr_map = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
        cm = master._element.find(qn("p:clrMap"))
        if cm is not None:
            for k, v in cm.attrib.items():
                clr_map[k] = v
        scheme_rgb = dict(raw_theme)
        for alias_k, target_k in clr_map.items():
            if target_k in raw_theme:
                scheme_rgb[alias_k] = raw_theme[target_k]
        scheme_rgb.setdefault("phClr", scheme_rgb.get("accent1", (37, 99, 235)))
        return scheme_rgb
    except Exception:
        return {**raw_theme, "bg1": (255, 255, 255), "tx1": (0, 0, 0), "bg2": (241, 245, 249), "tx2": (30, 41, 59)}


def _part_blip_lum_alpha(container: ET._Element, part_obj: Any) -> Optional[Tuple[float, float]]:
    blip = container.find(".//" + qn("a:blip"))
    if blip is None or part_obj is None:
        return None
    rid = blip.get(qn("r:embed")) or ""
    if not rid or rid not in part_obj.rels:
        return None
    try:
        blob = part_obj.related_part(rid).blob
    except Exception:
        return None
    res = _raster_blob_lum_alpha(blob)
    if res is None:
        return None
    lum, alpha = res
    amf = blip.find(qn("a:alphaModFix"))
    if amf is not None and (amf.get("amt") or "").isdigit():
        alpha *= max(0.0, min(1.0, int(amf.get("amt", "100000")) / 100000.0))
    return (lum, alpha)


def _part_fill_lum_alpha(
    fill_parent: Optional[ET._Element],
    part_obj: Any,
    scheme_rgb: dict[str, Tuple[int, int, int]],
) -> Optional[Tuple[float, float]]:
    if fill_parent is None:
        return None
    if fill_parent.find(qn("a:noFill")) is not None:
        return (1.0, 0.0)
    sf = fill_parent.find(qn("a:solidFill"))
    if sf is not None:
        ca = _resolve_color_container(sf, scheme_rgb)
        if ca is not None:
            return (_rgb_rel_lum(ca[0]), ca[1])
    gf = fill_parent.find(qn("a:gradFill"))
    if gf is not None:
        stops = gf.findall(".//" + qn("a:gs"))
        vals = [c for s in stops if (c := _resolve_color_container(s, scheme_rgb)) is not None]
        if vals:
            return (
                sum(_rgb_rel_lum(c[0]) for c in vals) / len(vals),
                sum(c[1] for c in vals) / len(vals),
            )
    bf = fill_parent.find(qn("a:blipFill"))
    if bf is None and fill_parent.tag.endswith("}pic"):
        bf = fill_parent.find(qn("p:blipFill"))
    if bf is not None:
        return _part_blip_lum_alpha(bf, part_obj)
    return None


def _part_bg_lum_alpha(
    bg_el: Optional[ET._Element],
    part_obj: Any,
    scheme_rgb: dict[str, Tuple[int, int, int]],
) -> Optional[Tuple[float, float]]:
    if bg_el is None:
        return None
    bg_pr = bg_el.find(qn("p:bgPr"))
    if bg_pr is not None:
        return _part_fill_lum_alpha(bg_pr, part_obj, scheme_rgb)
    bg_ref = bg_el.find(qn("p:bgRef"))
    if bg_ref is not None:
        idx_s = (bg_ref.get("idx") or "0").strip()
        if idx_s in ("0", "1000"):
            return None
        ca = _resolve_color_container(bg_ref, scheme_rgb)
        if ca is not None:
            return (_rgb_rel_lum(ca[0]), ca[1])
    return None


def _part_shape_lum_alpha(
    ch: ET._Element,
    part_obj: Any,
    scheme_rgb: dict[str, Tuple[int, int, int]],
) -> Optional[Tuple[float, float]]:
    ln = ch.tag.split("}")[-1]
    if ln == "pic":
        bf = ch.find(qn("p:blipFill"))
        return _part_blip_lum_alpha(bf, part_obj) if bf is not None else None
    if ln == "sp":
        res = _part_fill_lum_alpha(ch.find(qn("p:spPr")), part_obj, scheme_rgb)
        if res is not None:
            return res
        fref = ch.find(f"{qn('p:style')}/{qn('a:fillRef')}")
        if fref is not None and (fref.get("idx") or "0") != "0":
            ca = _resolve_color_container(fref, scheme_rgb)
            if ca is not None:
                return (_rgb_rel_lum(ca[0]), ca[1])
    return None


def _full_canvas_backdrops_on_holder(holder: Any, sw_pt: float, sh_pt: float) -> list[ET._Element]:
    bd_els, _ = auto_detect_anchor_shell(holder, sw_pt, sh_pt)
    out: list[ET._Element] = []
    for el in bd_els:
        bx = _shape_box_pt(el)
        if bx and bx[2] >= sw_pt * 0.85 and bx[3] >= sh_pt * 0.80:
            out.append(el)
    return out


def _estimate_pptx_slide_stage_luminance(slide_obj: Any, sw_pt: float = 960.0, sh_pt: float = 540.0) -> float:
    scheme_rgb = _part_scheme_rgb(slide_obj)
    lum = 1.0
    bg_found: Optional[Tuple[ET._Element, Any]] = None
    for holder in (slide_obj, getattr(slide_obj, "slide_layout", None), getattr(getattr(slide_obj, "slide_layout", None), "slide_master", None)):
        if holder is None:
            continue
        csld = holder._element.find(qn("p:cSld"))
        bg_el = csld.find(qn("p:bg")) if csld is not None else None
        if bg_el is not None:
            bg_found = (bg_el, holder.part)
            break
    if bg_found is not None:
        la = _part_bg_lum_alpha(bg_found[0], bg_found[1], scheme_rgb)
        if la is not None:
            lum = lum * (1.0 - la[1]) + la[0] * la[1]

    show_m_sl = (slide_obj._element.get("showMasterSp") or "1").lower() not in ("0", "false")
    if show_m_sl:
        try:
            lay = slide_obj.slide_layout
            show_m_lay = (lay._element.get("showMasterSp") or "1").lower() not in ("0", "false")
            if show_m_lay:
                mas = lay.slide_master
                for b_el in _full_canvas_backdrops_on_holder(mas, sw_pt, sh_pt):
                    la = _part_shape_lum_alpha(b_el, mas.part, scheme_rgb)
                    if la is not None:
                        lum = lum * (1.0 - la[1]) + la[0] * la[1]
            for b_el in _full_canvas_backdrops_on_holder(lay, sw_pt, sh_pt):
                la = _part_shape_lum_alpha(b_el, lay.part, scheme_rgb)
                if la is not None:
                    lum = lum * (1.0 - la[1]) + la[0] * la[1]
        except Exception:
            pass

    for b_el in _full_canvas_backdrops_on_holder(slide_obj, sw_pt, sh_pt):
        la = _part_shape_lum_alpha(b_el, slide_obj.part, scheme_rgb)
        if la is not None:
            lum = lum * (1.0 - la[1]) + la[0] * la[1]
    return max(0.0, min(1.0, lum))


def auto_detect_anchor_header_chrome(
    anchor_slide: Any,
    sw_pt: float = 960.0,
    sh_pt: float = 540.0,
) -> list[ET._Element]:
    """Detect compact top-left section badge/title shapes when full-width top nav chrome is absent."""
    backdrop_els, top_chrome_el = auto_detect_anchor_shell(anchor_slide, sw_pt, sh_pt)
    if top_chrome_el is not None:
        return []
    bd_ids = {id(el) for el in backdrop_els}
    sp_tree = anchor_slide.shapes._spTree
    top_header_els: list[ET._Element] = []
    for ch in sp_tree:
        tag = ch.tag.split("}")[-1]
        if tag in ("nvGrpSpPr", "grpSpPr") or id(ch) in bd_ids:
            continue
        bx = _shape_box_pt(ch)
        if bx is None:
            continue
        x, y, w, h = bx
        if y + h <= 0 or y >= sh_pt or x + w <= 0 or x >= sw_pt:
            continue
        if -15 <= y <= 46 and h <= 64 and x <= sw_pt * 0.65 and x < sw_pt - 240:
            top_header_els.append(ch)
    has_text = any("".join(t.text or "" for t in el.findall(".//" + qn("a:t"))).strip() for el in top_header_els)
    return top_header_els if has_text else []


# A navigation strip has at least this many tab labels besides its title (fewer is a page header).
_MIN_NAV_TABS = 3


def _infer_nav_subpaths(nav_grp: ET._Element, n_tabs: int = 0) -> Tuple[Optional[str], list[str]]:
    """Heuristically identify center title subpath & all ordered tab subpaths inside any nav group."""
    sub_map = _build_local_idx(nav_grp, "nav")
    candidates: list[Tuple[str, float, float, float, str]] = []
    for p, el in sub_map.items():
        if not el.tag.endswith("}sp"):
            continue
        tx = "".join(t.text or "" for t in el.findall(".//" + qn("a:t"))).strip()
        if not tx:
            continue
        bx = _shape_box_pt(el)
        if not bx:
            continue
        r0 = el.find(".//" + qn("a:r"))
        rpr = r0.find(qn("a:rPr")) if r0 is not None else None
        sz = float(rpr.get("sz", "1200")) / 100.0 if rpr is not None and rpr.get("sz") else 12.0
        candidates.append((p.removeprefix("nav."), bx[0], bx[1], sz, tx))

    if not candidates:
        return None, []
    # Main header title tends to have largest font size (or sits top-center widest)
    by_sz = sorted(candidates, key=lambda c: (-c[3], c[2]))
    title_sub = by_sz[0][0]
    rest = [c for c in candidates if c[0] != title_sub]
    rest.sort(key=lambda c: (c[1], c[2]))
    tab_subs = [c[0] for c in rest]
    return title_sub, tab_subs


def _style_nav_bar_group(
    nav_grp: ET._Element,
    section_title: str,
    tabs: Sequence[str],
    active_tab_idx: Optional[int],
    title_subpath: Optional[str] = None,
    tab_subpaths: Sequence[str] = (),
    active_col: str = "FFD966",
    inactive_col: str = "DCEBFF",
    title_font: str = "优设标题黑",
    tab_font: str = "HarmonyOS Sans SC Medium",
) -> None:
    sub_map = _build_local_idx(nav_grp, "nav")
    if not title_subpath or not tab_subpaths:
        inf_title, inf_tabs = _infer_nav_subpaths(nav_grp, len(tabs))
        title_subpath = title_subpath or inf_title
        tab_subpaths = tab_subpaths or inf_tabs

    def _write_sp(sp: Optional[ET._Element], text: str, sz: float, col: Optional[str], fname: str, bold: bool) -> None:
        if sp is None:
            return
        tx_body = sp.find(qn("p:txBody"))
        if tx_body is None:
            return
        ps = tx_body.findall(qn("a:p"))
        if not ps:
            return
        p0 = ps[0]
        pPr = p0.find(qn("a:pPr"))
        if pPr is None:
            pPr = ET.Element(qn("a:pPr"))
            p0.insert(0, pPr)
        pPr.set("algn", "ctr")
        runs = p0.findall(qn("a:r"))
        r0 = runs[0] if runs else ET.SubElement(p0, qn("a:r"))
        for ex in runs[1:]:
            p0.remove(ex)
        rPr = r0.find(qn("a:rPr"))
        if rPr is None:
            rPr = ET.Element(qn("a:rPr"), lang="zh-CN")
            r0.insert(0, rPr)
        rPr.set("sz", str(int(round(sz * 100))))
        rPr.set("b", "1" if bold else "0")
        if col:
            _ensure_solid_color(rPr, col)
        _set_typeface_safe(rPr, fname, fname)
        t_el = r0.find(qn("a:t"))
        if t_el is None:
            t_el = ET.SubElement(r0, qn("a:t"))
        clean_t = text
        for md in _MID_DOT_CHARS:
            clean_t = clean_t.replace(md, " ")
        t_el.text = clean_t
        for extra_p in ps[1:]:
            tx_body.remove(extra_p)

    if title_subpath and section_title:
        _write_sp(sub_map.get(f"nav.{title_subpath}"), section_title, 18.0, "FFFFFF", title_font, True)
    if len(tab_subpaths) < _MIN_NAV_TABS:
        # Two labels beside a badge ('03' + '产品市场分析' + 'CLICK TO ADD TITLE') are a page header, not a tab strip:
        # writing chapter 1 and 2 into them put the same two chapter names on every page. The rewriter fills them.
        return
    for i, sp_key in enumerate(tab_subpaths):
        sp = sub_map.get(f"nav.{sp_key}")
        if sp is None:
            continue
        if i >= len(tabs):
            for t_el in sp.findall(".//" + qn("a:t")):
                t_el.text = ""
            if sp.getparent() is not None:
                sp.getparent().remove(sp)
            continue
        is_act = active_tab_idx is not None and i == active_tab_idx
        _write_sp(
            sp,
            tabs[i],
            14.0 if is_act else 13.0,
            active_col if is_act else inactive_col,
            title_font if is_act else tab_font,
            True,
        )


def auto_build_harmonize_spec(
    pptx_path: str | Path,
    sequence: Sequence[dict[str, Any]],
    chapters: Sequence[str] | None = None,
    *,
    mode: str = "flagship_3d",
) -> dict[str, Any]:
    """Automatically build a shell harmonization spec from an assembled deck + sequence metadata."""
    prs = Presentation(str(pptx_path))
    sw_pt = float(prs.slide_width) / EMU_PER_PT
    sh_pt = float(prs.slide_height) / EMU_PER_PT

    has_explicit_roles = any("source_role" in m for m in sequence)
    anchor_src_0 = ""
    if not has_explicit_roles and sequence and sequence[0].get("src"):
        try:
            anchor_src_0 = str(Path(str(sequence[0]["src"])).resolve())
        except Exception:
            anchor_src_0 = str(sequence[0].get("src") or "")

    def _effective_role(meta: dict[str, Any]) -> str:
        if has_explicit_roles:
            return str(meta.get("source_role") or "anchor")
        if anchor_src_0 and meta.get("src"):
            try:
                cur_src = str(Path(str(meta["src"])).resolve())
            except Exception:
                cur_src = str(meta.get("src") or "")
            if cur_src and cur_src != anchor_src_0:
                return "donor"
        return "anchor"

    # Find best anchor inner body slide that has top navigation chrome or at least backdrop
    anchor_ref = None
    best_score = -1
    for i, meta in enumerate(sequence, start=1):
        if _effective_role(meta) not in ("anchor", "anchor_adapt"):
            continue
        if meta.get("target_scene") in ("cover", "toc", "section_divider", "closing"):
            continue
        sl_cand = prs.slides[i - 1]
        bd, tc = auto_detect_anchor_shell(sl_cand, sw_pt, sh_pt)
        try:
            lay_bd = _full_canvas_backdrops_on_holder(sl_cand.slide_layout, sw_pt, sh_pt)
        except Exception:
            lay_bd = []
        hdr_els = auto_detect_anchor_header_chrome(sl_cand, sw_pt, sh_pt) if tc is None else []
        sc = (10 if tc is not None else (5 if hdr_els else 0)) + len(bd) + len(lay_bd)
        if sc > best_score:
            best_score = sc
            anchor_ref = i
    if anchor_ref is None:
        # Fallback to slide 1 if deck has only cover + donor(s)
        for i, meta in enumerate(sequence, start=1):
            if _effective_role(meta) in ("anchor", "anchor_adapt"):
                anchor_ref = i
                break
    if anchor_ref is None:
        return {"slides": {}}

    is_light = mode == "scientific"
    _, ref_tc = auto_detect_anchor_shell(prs.slides[anchor_ref - 1], sw_pt, sh_pt)
    ref_hdr_els = auto_detect_anchor_header_chrome(prs.slides[anchor_ref - 1], sw_pt, sh_pt) if (mode == "flagship_3d" and ref_tc is None) else []
    need_graft_anchor_header = bool(mode == "flagship_3d" and ref_tc is None and ref_hdr_els)
    active_col = "FFFFFF" if is_light else "FFD966"
    inactive_col = "CBD5E1" if is_light else "DCEBFF"
    tabs = [c.strip()[:6] for c in (chapters or []) if c.strip()][:6] or ["背景", "痛点", "架构", "实测", "规划"]

    def _slide_bg_luminance(slide_obj: Any) -> Optional[float]:
        c_sld = slide_obj._element.find(qn("p:cSld"))
        bg_el = c_sld.find(qn("p:bg")) if c_sld is not None else None
        if bg_el is None:
            return None
        srgb = bg_el.find(".//" + qn("a:srgbClr"))
        hx = (srgb.get("val") or "").strip() if srgb is not None else ""
        if len(hx) != 6:
            return None
        try:
            r, g, b = int(hx[0:2], 16) / 255.0, int(hx[2:4], 16) / 255.0, int(hx[4:6], 16) / 255.0
            return 0.2126 * r + 0.7152 * g + 0.0722 * b
        except ValueError:
            return None

    def _slide_text_is_light(slide_obj: Any) -> Optional[bool]:
        lums: list[float] = []
        for rpr in slide_obj._element.findall(".//" + qn("a:rPr")):
            sf = rpr.find(qn("a:solidFill"))
            if sf is not None:
                clr = sf.find(qn("a:srgbClr"))
                hx = (clr.get("val") or "").strip() if clr is not None else ""
                if len(hx) == 6:
                    try:
                        r, g, b = int(hx[0:2], 16) / 255.0, int(hx[2:4], 16) / 255.0, int(hx[4:6], 16) / 255.0
                        lums.append(0.2126 * r + 0.7152 * g + 0.0722 * b)
                    except ValueError:
                        pass
        if len(lums) < 2:
            return None
        bright = sum(1 for v in lums if v > 0.72)
        dark = sum(1 for v in lums if v < 0.35)
        if bright > len(lums) * 0.5:
            return True
        if dark > len(lums) * 0.5:
            return False
        return None

    ref_slide_obj = prs.slides[anchor_ref - 1]
    ref_bd_els, _ = auto_detect_anchor_shell(ref_slide_obj, sw_pt, sh_pt)
    ref_bg_lum = _slide_bg_luminance(ref_slide_obj)
    ref_stage_lum = _estimate_pptx_slide_stage_luminance(ref_slide_obj, sw_pt, sh_pt)
    ref_is_dark_stage = ref_stage_lum < 0.35
    ref_text_light = _slide_text_is_light(ref_slide_obj)
    if ref_text_light is None:
        ref_text_light = ref_is_dark_stage or (not is_light)

    slides_cfg: dict[int, dict[str, Any]] = {}
    for i, meta in enumerate(sequence, start=1):
        sc_type = meta.get("target_scene", "")
        if sc_type == "cover":
            continue
        sl = prs.slides[i - 1]
        sp_tree = sl.shapes._spTree
        idx_map = _build_local_idx(sp_tree, f"p{i}")
        role = _effective_role(meta)
        sl_text_light = _slide_text_is_light(sl)
        sl_stage_lum = _estimate_pptx_slide_stage_luminance(sl, sw_pt, sh_pt)
        force_dark_stage_rescue = (role == "donor" and ref_is_dark_stage and sl_stage_lum > 0.55)
        polarity_compatible = (sl_text_light is None) or (sl_text_light == ref_text_light)

        if sc_type in ("toc", "section_divider", "closing"):
            don_bd, _ = auto_detect_anchor_shell(sl, sw_pt, sh_pt)
            sl_bg_lum = _slide_bg_luminance(sl)
            is_black_outlier = (
                not is_light
                and sl_bg_lum is not None
                and sl_bg_lum < 0.018
                and len(don_bd) == 0
                and (len(ref_bd_els) > 0 or (ref_bg_lum is not None and ref_bg_lum >= 0.025))
            )
            if (role == "donor" or is_black_outlier) and (polarity_compatible or force_dark_stage_rescue):
                rm_bg_paths: list[str] = []
                for el_rm in don_bd:
                    for k_p, v_el in idx_map.items():
                        if v_el is el_rm:
                            rm_bg_paths.append(k_p)
                if role == "donor":
                    for k_p, v_el in idx_map.items():
                        if "." in k_p and k_p.count(".") == 1 and k_p not in rm_bg_paths:
                            bx = _shape_box_pt(v_el)
                            tx = "".join(t.text or "" for t in v_el.findall(".//" + qn("a:t"))).strip()
                            if bx and not tx and bx[2] >= sw_pt * 0.88 and bx[3] >= 150.0 and (bx[1] >= sh_pt - bx[3] - 8.0 or bx[1] <= 4.0):
                                rm_bg_paths.append(k_p)
                slides_cfg[i] = {
                    "replace_backdrop": True,
                    "graft_top_chrome": False,
                    "graft_anchor_header": False,
                    "graft_sci_header": False,
                    "section_title": "",
                    "active_tab": None,
                    "remove_paths": rm_bg_paths,
                }
            continue

        ch_idx = min(len(tabs) - 1, max(0, (i - 2) * len(tabs) // max(1, len(sequence) - 2)))
        sec_title = meta.get("section_title") or ""

        if role == "donor":
            if not polarity_compatible and not force_dark_stage_rescue:
                continue
            remove_paths: list[str] = []
            don_bd, don_nav = auto_detect_anchor_shell(sl, sw_pt, sh_pt)
            for el_rm in don_bd + ([don_nav] if don_nav is not None else []):
                for k_p, v_el in idx_map.items():
                    if v_el is el_rm:
                        remove_paths.append(k_p)
            # Also mark small legacy donor top-band header text boxes (y <= 52 pt, h <= 50 pt)
            # and in scientific mode, thin top-band horizontal divider rules (h <= 10 pt, y <= 52 pt)
            for k_p, v_el in idx_map.items():
                if "." in k_p and k_p.count(".") == 1 and k_p not in remove_paths:
                    bx = _shape_box_pt(v_el)
                    tx = "".join(t.text or "" for t in v_el.findall(".//" + qn("a:t"))).strip()
                    if bx and tx and -10 <= bx[1] <= 38 and bx[3] <= 48:
                        remove_paths.append(k_p)
                    elif need_graft_anchor_header and bx and -10 <= bx[1] <= 46 and bx[3] <= 56 and bx[0] <= sw_pt * 0.72 and (tx or bx[2] <= sw_pt * 0.65):
                        remove_paths.append(k_p)
                    elif is_light and bx and not tx and -10 <= bx[1] <= 52 and bx[3] <= 10 and bx[2] >= 120:
                        remove_paths.append(k_p)
            # Check whether scientific donor lacks top header & bottom rule
            has_sci_hdr = False
            for k_p, v_el in idx_map.items():
                if k_p in remove_paths:
                    continue
                bx = _shape_box_pt(v_el)
                tx = "".join(t.text or "" for t in v_el.findall(".//" + qn("a:t"))).strip()
                if bx and tx and bx[1] <= 75 and bx[2] >= 120:
                    has_sci_hdr = True
                    break
            slides_cfg[i] = {
                "replace_backdrop": True,
                "graft_top_chrome": (not is_light and ref_tc is not None),
                "graft_anchor_header": need_graft_anchor_header,
                "graft_sci_header": (is_light and not has_sci_hdr),
                "section_title": sec_title,
                "active_tab": ch_idx,
                "remove_paths": remove_paths,
            }
        else:
            slides_cfg[i] = {
                "native_nav_path": "auto",
                "section_title": sec_title,
                "active_tab": ch_idx,
            }

    return {
        "anchor_ref_slide": anchor_ref,
        "tabs": tabs,
        "active_col": active_col,
        "inactive_col": inactive_col,
        "slides": slides_cfg,
    }


def harmonize_assembled_shell(
    pptx_path: str | Path,
    out_pptx: str | Path,
    spec: dict[str, Any],
) -> dict[str, Any]:
    """Unify backdrop + top navigation chrome across an assembled hybrid `.pptx`."""
    prs = Presentation(str(pptx_path))
    sw_pt = float(prs.slide_width) / EMU_PER_PT
    sh_pt = float(prs.slide_height) / EMU_PER_PT
    slides_cfg = spec.get("slides") or {}
    if not slides_cfg:
        if str(pptx_path) != str(out_pptx):
            prs.save(str(out_pptx))
        return {"backdrops_unified": 0, "top_bars_grafted": 0, "native_bars_styled": 0, "shapes_removed": 0}

    ref_idx = int(spec.get("anchor_ref_slide", 2)) - 1
    ref_idx = max(0, min(len(prs.slides) - 1, ref_idx))
    ref_slide = prs.slides[ref_idx]
    ref_tree = ref_slide.shapes._spTree

    if "backdrop_indices" in spec and "top_chrome_index" in spec:
        backdrop_src = [ref_tree[i] for i in spec["backdrop_indices"]]
        top_chrome_src = ref_tree[int(spec["top_chrome_index"])] if spec["top_chrome_index"] is not None else None
    else:
        backdrop_src, top_chrome_src = auto_detect_anchor_shell(ref_slide, sw_pt, sh_pt)
    anchor_header_els = auto_detect_anchor_header_chrome(ref_slide, sw_pt, sh_pt) if top_chrome_src is None else []

    def _replace_hdr_sp_text(sp_el: ET._Element, new_txt: str) -> None:
        clean_txt = new_txt
        for md in _MID_DOT_CHARS:
            clean_txt = clean_txt.replace(md, " ")
        clean_txt = clean_txt.strip()
        tx_body = sp_el.find(qn("p:txBody"))
        if tx_body is None:
            return
        ps = tx_body.findall(qn("a:p"))
        if not ps:
            return
        t_els = ps[0].findall(".//" + qn("a:t"))
        if t_els:
            t_els[0].text = clean_txt
            for extra_t in t_els[1:]:
                extra_t.text = ""
        for extra_p in ps[1:]:
            tx_body.remove(extra_p)

    ref_scheme_rgb = _part_scheme_rgb(ref_slide)
    ref_stage_lum = _estimate_pptx_slide_stage_luminance(ref_slide, sw_pt, sh_pt)
    ref_is_dark_stage = ref_stage_lum < 0.35

    ref_cSld = ref_slide._element.find(qn("p:cSld"))
    ref_bg = ref_cSld.find(qn("p:bg")) if ref_cSld is not None else None
    ref_bg_part: Any = ref_slide.part
    if ref_bg is None:
        try:
            lay_csld = ref_slide.slide_layout._element.find(qn("p:cSld"))
            if lay_csld is not None and lay_csld.find(qn("p:bg")) is not None:
                ref_bg = lay_csld.find(qn("p:bg"))
                ref_bg_part = ref_slide.slide_layout.part
            else:
                mas_csld = ref_slide.slide_layout.slide_master._element.find(qn("p:cSld"))
                if mas_csld is not None and mas_csld.find(qn("p:bg")) is not None:
                    ref_bg = mas_csld.find(qn("p:bg"))
                    ref_bg_part = ref_slide.slide_layout.slide_master.part
        except Exception:
            pass
    ref_bg_la = _part_bg_lum_alpha(ref_bg, ref_bg_part, ref_scheme_rgb) if ref_bg is not None else None

    # Collect full 3-tier anchor backdrop stack (master -> layout -> slide) in painter's order
    ref_layout_obj: Any = None
    ref_master_obj: Any = None
    master_bd_pairs: list[Tuple[ET._Element, Any]] = []
    layout_bd_pairs: list[Tuple[ET._Element, Any]] = []
    slide_bd_pairs: list[Tuple[ET._Element, Any]] = [(bd_el, ref_slide.part) for bd_el in backdrop_src]
    try:
        show_m_ref_sl = (ref_slide._element.get("showMasterSp") or "1").lower() not in ("0", "false")
        ref_layout_obj = ref_slide.slide_layout
        ref_master_obj = ref_layout_obj.slide_master
        if show_m_ref_sl:
            show_m_ref_lay = (ref_layout_obj._element.get("showMasterSp") or "1").lower() not in ("0", "false")
            if show_m_ref_lay:
                for bd_el in _full_canvas_backdrops_on_holder(ref_master_obj, sw_pt, sh_pt):
                    master_bd_pairs.append((bd_el, ref_master_obj.part))
            for bd_el in _full_canvas_backdrops_on_holder(ref_layout_obj, sw_pt, sh_pt):
                layout_bd_pairs.append((bd_el, ref_layout_obj.part))
    except Exception:
        pass
    has_any_anchor_backdrop = bool(ref_bg is not None or master_bd_pairs or layout_bd_pairs or slide_bd_pairs)

    tabs = spec.get("tabs", [])
    title_sub = spec.get("title_subpath")
    tab_subs = spec.get("tab_subpaths", ())
    act_col = spec.get("active_col", "FFD966")
    inact_col = spec.get("inactive_col", "DCEBFF")

    stats = {"backdrops_unified": 0, "top_bars_grafted": 0, "native_bars_styled": 0, "shapes_removed": 0}

    for s_key, s_cfg in slides_cfg.items():
        pno = int(s_key)
        if pno < 1 or pno > len(prs.slides):
            continue
        sl = prs.slides[pno - 1]
        sp_tree = sl.shapes._spTree
        idx_map = _build_local_idx(sp_tree, f"p{pno}")

        for rp_path, box_vals in s_cfg.get("reposition", {}).items():
            target_el = idx_map.get(rp_path)
            if target_el is not None:
                _set_shape_box_pt(target_el, *box_vals[:4])
                if len(box_vals) >= 5 and box_vals[4] == "ctr":
                    for p_el in target_el.findall(".//" + qn("a:p")):
                        pPr = p_el.find(qn("a:pPr")) or ET.SubElement(p_el, qn("a:pPr"))
                        pPr.set("algn", "ctr")
                if len(box_vals) >= 6 and box_vals[5]:
                    for rPr in target_el.findall(".//" + qn("a:rPr")):
                        rPr.set("sz", str(int(round(float(box_vals[5]) * 100))))

        if s_cfg.get("native_nav_path"):
            nat_nav = None
            if s_cfg["native_nav_path"] == "auto":
                _, nat_nav = auto_detect_anchor_shell(sl, sw_pt, sh_pt)
            else:
                nat_nav = idx_map.get(s_cfg["native_nav_path"])
            if nat_nav is not None and (s_cfg.get("section_title") or tabs):
                _style_nav_bar_group(
                    nat_nav,
                    section_title=s_cfg.get("section_title", ""),
                    tabs=tabs,
                    active_tab_idx=s_cfg.get("active_tab"),
                    title_subpath=title_sub,
                    tab_subpaths=tab_subs,
                    active_col=act_col,
                    inactive_col=inact_col,
                )
                stats["native_bars_styled"] += 1

        for rm_p in s_cfg.get("remove_paths", []):
            el = idx_map.get(rm_p)
            if el is not None and el.getparent() is not None:
                el.getparent().remove(el)
                stats["shapes_removed"] += 1

        next_id = _max_cnvpr_id(sp_tree) + 10

        if s_cfg.get("replace_backdrop") and (has_any_anchor_backdrop or ref_is_dark_stage):
            target_bd_pairs: list[Tuple[ET._Element, Any]] = []
            try:
                sl_lay = sl.slide_layout
                sl_mas = sl_lay.slide_master
                sl_shows_master = (sl._element.get("showMasterSp") or "1").lower() not in ("0", "false")
                sl_lay_shows_master = (sl_lay._element.get("showMasterSp") or "1").lower() not in ("0", "false")
            except Exception:
                sl_lay, sl_mas, sl_shows_master, sl_lay_shows_master = None, None, False, False

            if master_bd_pairs and (not sl_shows_master or not sl_lay_shows_master or sl_mas != ref_master_obj):
                target_bd_pairs.extend(master_bd_pairs)
            if layout_bd_pairs and (not sl_shows_master or sl_lay != ref_layout_obj):
                target_bd_pairs.extend(layout_bd_pairs)
            target_bd_pairs.extend(slide_bd_pairs)

            cSld = sl._element.find(qn("p:cSld"))
            if cSld is not None:
                old_bg = cSld.find(qn("p:bg"))
                if ref_bg is not None:
                    ref_bg_is_light = ref_bg_la is not None and ref_bg_la[0] > 0.55
                    if not (ref_is_dark_stage and ref_bg_is_light and not target_bd_pairs):
                        if old_bg is not None:
                            cSld.remove(old_bg)
                        cloned_bg, next_id = _clone_element_across_slides(ref_bg, ref_bg_part, sl.part, next_id)
                        cSld.insert(0, cloned_bg)
                elif ref_is_dark_stage and old_bg is not None:
                    old_la = _part_bg_lum_alpha(old_bg, sl.part, _part_scheme_rgb(sl))
                    if old_la is None or old_la[0] > 0.55:
                        cSld.remove(old_bg)

            ins_pos = 2
            for bd_el, bd_owner_part in target_bd_pairs:
                cloned_bd, next_id = _clone_element_across_slides(bd_el, bd_owner_part, sl.part, next_id)
                _tag_grafted_backdrop_element(cloned_bd)
                sp_tree.insert(ins_pos, cloned_bd)
                ins_pos += 1

            if ref_is_dark_stage and cSld is not None:
                post_sl_lum = _estimate_pptx_slide_stage_luminance(sl, sw_pt, sh_pt)
                if post_sl_lum > 0.55:
                    old_bg = cSld.find(qn("p:bg"))
                    if old_bg is not None:
                        cSld.remove(old_bg)
                    fb_bg = ET.Element(qn("p:bg"))
                    fb_pr = ET.SubElement(fb_bg, qn("p:bgPr"))
                    fb_sf = ET.SubElement(fb_pr, qn("a:solidFill"))
                    ET.SubElement(fb_sf, qn("a:srgbClr"), val="0B1120")
                    ET.SubElement(fb_pr, qn("a:effectLst"))
                    cSld.insert(0, fb_bg)
            stats["backdrops_unified"] += 1

        if s_cfg.get("graft_top_chrome") and top_chrome_src is not None:
            cloned_nav, next_id = _clone_element_across_slides(top_chrome_src, ref_slide.part, sl.part, next_id)
            _style_nav_bar_group(
                cloned_nav,
                section_title=s_cfg.get("section_title", ""),
                tabs=tabs,
                active_tab_idx=s_cfg.get("active_tab"),
                title_subpath=title_sub,
                tab_subpaths=tab_subs,
                active_col=act_col,
                inactive_col=inact_col,
            )
            sp_tree.append(cloned_nav)
            stats["top_bars_grafted"] += 1

        if s_cfg.get("graft_anchor_header") and anchor_header_els:
            cloned_hdrs: list[ET._Element] = []
            text_sps: list[Tuple[ET._Element, float, str]] = []
            for hdr_el in anchor_header_els:
                cloned_h, next_id = _clone_element_across_slides(hdr_el, ref_slide.part, sl.part, next_id)
                cloned_hdrs.append(cloned_h)
                cand_sps = [cloned_h] if cloned_h.tag.endswith("}sp") else cloned_h.findall(".//" + qn("p:sp"))
                for sp_c in cand_sps:
                    tx_c = "".join(t.text or "" for t in sp_c.findall(".//" + qn("a:t"))).strip()
                    if not tx_c:
                        continue
                    bx_c = _shape_box_pt(sp_c)
                    w_c = bx_c[2] if bx_c else 0.0
                    text_sps.append((sp_c, w_c, tx_c))

            ch_idx = s_cfg.get("active_tab")
            badge_txt = tabs[int(ch_idx)] if (tabs and ch_idx is not None and 0 <= int(ch_idx) < len(tabs)) else None
            sec_t = s_cfg.get("section_title") or ""
            narrow_sps = [(sp_c, w_c, tx_c) for (sp_c, w_c, tx_c) in text_sps if w_c <= 220.0]
            num_badge_sp = (
                narrow_sps[0][0]
                if len(narrow_sps) >= 2 and narrow_sps[0][2].isdigit() and len(narrow_sps[0][2]) <= 2
                else None
            )
            badge_updated = False
            title_updated = False
            for sp_c, w_c, tx_c in text_sps:
                if sp_c is num_badge_sp:
                    if ch_idx is not None:
                        _replace_hdr_sp_text(sp_c, f"{int(ch_idx) + 1:02d}")
                    continue
                if not badge_updated and w_c <= 220.0 and len(tx_c) <= 16:
                    if badge_txt:
                        _replace_hdr_sp_text(sp_c, badge_txt)
                    badge_updated = True
                    continue
                if not title_updated and (w_c > 220.0 or badge_updated):
                    if sec_t:
                        _replace_hdr_sp_text(sp_c, sec_t)
                    title_updated = True
            for cloned_h in cloned_hdrs:
                sp_tree.append(cloned_h)
            stats["top_bars_grafted"] += 1

        if s_cfg.get("graft_sci_header"):
            # Graft clean anchor header shapes (top accent/title band + bottom divider rule) onto donor slide
            title_written = False
            for ref_ch in ref_tree:
                tag_r = ref_ch.tag.split("}")[-1]
                if tag_r in ("nvGrpSpPr", "grpSpPr") or ref_ch in backdrop_src:
                    continue
                bx = _shape_box_pt(ref_ch)
                if not bx:
                    continue
                rx, ry, rw, rh = bx
                tx_r = "".join(t.text or "" for t in ref_ch.findall(".//" + qn("a:t"))).strip()
                is_top_hdr = ry <= 65 and rh <= 55 and (not tx_r and rw <= 60 or tx_r and rw >= 140)
                is_bot_rule = ry >= sh_pt - 48 and rh <= 12 and rw >= sw_pt * 0.45 and not tx_r
                if not (is_top_hdr or is_bot_rule):
                    continue
                cloned_el, next_id = _clone_element_across_slides(ref_ch, ref_slide.part, sl.part, next_id)
                if tx_r and is_top_hdr and not title_written:
                    sec_t = s_cfg.get("section_title") or "核心量化验证"
                    for p_el in list(cloned_el.findall(".//" + qn("a:p")))[:1]:
                        t_els = p_el.findall(".//" + qn("a:t"))
                        if t_els:
                            t_els[0].text = sec_t
                            for extra_t in t_els[1:]:
                                extra_t.text = ""
                    title_written = True
                sp_tree.append(cloned_el)
            stats["top_bars_grafted"] += 1

    Path(out_pptx).parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    return stats

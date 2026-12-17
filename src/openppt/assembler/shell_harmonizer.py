"""Cross-Deck Shell, Backdrop & Top Navigation Chrome Harmonizer."""
from __future__ import annotations

import copy
import io
from pathlib import Path
from typing import Any, Optional, Sequence, Tuple

from lxml import etree as ET
from pptx import Presentation
from pptx.oxml.ns import qn

EMU_PER_PT = 12700.0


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
            _, new_rid = dst_slide_part.get_or_add_image_part(io.BytesIO(blob))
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
        if tag in ("nvGrpSpPr", "grpSpPr"):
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
        if not started_fg and not tx and (w * h) >= slide_area * 0.35:
            backdrop_els.append(ch)
            continue
        started_fg = True

    return backdrop_els, top_chrome_el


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
        t_el.text = text.replace("\u00b7", " ").replace("\u30fb", " ")
        for extra_p in ps[1:]:
            tx_body.remove(extra_p)

    if title_subpath and section_title:
        _write_sp(sub_map.get(f"nav.{title_subpath}"), section_title, 18.0, "FFFFFF", title_font, True)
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

    # Find best anchor inner body slide that has top navigation chrome or at least backdrop
    anchor_ref = None
    best_score = -1
    for i, meta in enumerate(sequence, start=1):
        if meta.get("source_role") not in ("anchor", "anchor_adapt"):
            continue
        if meta.get("target_scene") in ("cover", "toc", "section_divider", "closing"):
            continue
        bd, tc = auto_detect_anchor_shell(prs.slides[i - 1], sw_pt, sh_pt)
        hdr_els = auto_detect_anchor_header_chrome(prs.slides[i - 1], sw_pt, sh_pt) if tc is None else []
        sc = (10 if tc is not None else (5 if hdr_els else 0)) + len(bd)
        if sc > best_score:
            best_score = sc
            anchor_ref = i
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
    ref_text_light = _slide_text_is_light(ref_slide_obj)
    if ref_text_light is None:
        ref_text_light = not is_light

    slides_cfg: dict[int, dict[str, Any]] = {}
    for i, meta in enumerate(sequence, start=1):
        sc_type = meta.get("target_scene", "")
        if sc_type == "cover":
            continue
        sl = prs.slides[i - 1]
        sp_tree = sl.shapes._spTree
        idx_map = _build_local_idx(sp_tree, f"p{i}")
        role = meta.get("source_role", "anchor")
        sl_text_light = _slide_text_is_light(sl)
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
            if (role == "donor" or is_black_outlier) and polarity_compatible:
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
            if not polarity_compatible:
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
        clean_txt = new_txt.replace("\u00b7", " ").replace("\u30fb", " ").strip()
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
    backdrop_pairs: list[Tuple[ET._Element, Any]] = [(bd_el, ref_slide.part) for bd_el in backdrop_src]
    if not backdrop_pairs:
        try:
            for anc_obj in (ref_slide.slide_layout, ref_slide.slide_layout.slide_master):
                anc_bd, _ = auto_detect_anchor_shell(anc_obj, sw_pt, sh_pt)
                for bd_el in anc_bd:
                    backdrop_pairs.append((bd_el, anc_obj.part))
        except Exception:
            pass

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

        if s_cfg.get("replace_backdrop") and (ref_bg is not None or backdrop_pairs):
            cSld = sl._element.find(qn("p:cSld"))
            if cSld is not None and ref_bg is not None:
                old_bg = cSld.find(qn("p:bg"))
                if old_bg is not None:
                    cSld.remove(old_bg)
                cloned_bg, next_id = _clone_element_across_slides(ref_bg, ref_bg_part, sl.part, next_id)
                cSld.insert(0, cloned_bg)
            ins_pos = 2
            for bd_el, bd_owner_part in backdrop_pairs:
                cloned_bd, next_id = _clone_element_across_slides(bd_el, bd_owner_part, sl.part, next_id)
                sp_tree.insert(ins_pos, cloned_bd)
                ins_pos += 1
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

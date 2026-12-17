"""Cross-Deck Shell, Backdrop & Top Navigation Chrome Harmonizer."""
from __future__ import annotations

import copy
import io
from pathlib import Path
import re
from typing import Any, Optional, Sequence, Tuple

from lxml import etree as ET
from pptx import Presentation
from pptx.oxml.ns import qn

EMU_PER_PT = 12700.0

_LAYOUT_FORBIDDEN_RE = re.compile(
    r"(点击添加|单击此处|请输入|这里输入|更换文字|添加小标题|添加文本|添加内容|"
    r"文字是您思想的提炼|请在此处输入|半刻不晚|寻创设计|慧灵办公|广西民族大学|"
    r"熊猫办公|摄图网|千图网|千库网|包图网|稻壳儿|优品PPT|第一PPT|"
    r"某某科技|某某大学|某某学院|YOUR\s*LOGO|Lorem\s*ipsum|LOGO\s*HERE|"
    r"[\u4e00-\u9fa5]{2,10}(?:大学(?!生|城|科)|学院|医院|研究所|重点实验室))",
    re.IGNORECASE,
)
_GENERIC_LAYOUT_LABELS = {"contents", "outline", "目录", "提纲", "agenda"}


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


def _iter_world_shapes(
    parent_el: ET._Element,
    tx: float = 0.0,
    ty: float = 0.0,
    sx: float = 1.0,
    sy: float = 1.0,
):
    """Yield `(tag, element, (wx, wy, ww, wh), (tx, ty, sx, sy))` recursively across groups."""
    for ch in parent_el:
        tag = ch.tag.split("}")[-1]
        if tag in ("nvGrpSpPr", "grpSpPr", "extLst"):
            continue
        bx = _shape_box_pt(ch)
        if bx is None:
            world_box = (tx, ty, 0.0, 0.0)
        else:
            world_box = (tx + bx[0] * sx, ty + bx[1] * sy, bx[2] * sx, bx[3] * sy)
        if tag == "grpSp":
            xf = ch.find(f"{qn('p:grpSpPr')}/{qn('a:xfrm')}")
            ch_tx, ch_ty, ch_sx, ch_sy = world_box[0], world_box[1], sx, sy
            if xf is not None:
                ch_off = xf.find(qn("a:chOff"))
                ch_ext = xf.find(qn("a:chExt"))
                ext = xf.find(qn("a:ext"))
                if ext is not None and ch_ext is not None:
                    ew = int(ext.get("cx", "0") or 0)
                    eh = int(ext.get("cy", "0") or 0)
                    cw = int(ch_ext.get("cx", "0") or 0)
                    chh = int(ch_ext.get("cy", "0") or 0)
                    if cw > 0:
                        ch_sx = sx * (ew / float(cw))
                    if chh > 0:
                        ch_sy = sy * (eh / float(chh))
                if ch_off is not None:
                    cx0 = int(ch_off.get("x", "0") or 0) / EMU_PER_PT
                    cy0 = int(ch_off.get("y", "0") or 0) / EMU_PER_PT
                    ch_tx = world_box[0] - cx0 * ch_sx
                    ch_ty = world_box[1] - cy0 * ch_sy
            yield from _iter_world_shapes(ch, tx=ch_tx, ty=ch_ty, sx=ch_sx, sy=ch_sy)
        else:
            yield (tag, ch, world_box, (tx, ty, sx, sy))


def _set_shape_world_box_pt(
    el: ET._Element,
    wx: float,
    wy: float,
    ww: float,
    wh: float,
    xform: Tuple[float, float, float, float] = (0.0, 0.0, 1.0, 1.0),
) -> None:
    tx, ty, sx, sy = xform
    lsx = sx if abs(sx) > 1e-6 else 1.0
    lsy = sy if abs(sy) > 1e-6 else 1.0
    _set_shape_box_pt(el, (wx - tx) / lsx, (wy - ty) / lsy, ww / lsx, wh / lsy)


def _shape_is_placeholder(el: ET._Element) -> bool:
    return el.find(".//" + qn("p:ph")) is not None


def _shape_is_field_only(el: ET._Element) -> bool:
    t_all = [t for t in el.findall(".//" + qn("a:t")) if (t.text or "").strip()]
    if not t_all:
        return False
    txt = "".join(t.text or "" for t in t_all).strip()
    if txt in ("‹#›", "<#>"):
        return True
    fld_t_ids = {id(t) for fld in el.findall(".//" + qn("a:fld")) for t in fld.findall(".//" + qn("a:t"))}
    return all(id(t) in fld_t_ids for t in t_all)


def _prune_dangling_connectors(root: ET._Element) -> None:
    surviving_ids = {nv.get("id") for nv in root.findall(".//" + qn("p:cNvPr")) if nv.get("id")}
    for cxn_tag in (qn("a:stCxn"), qn("a:endCxn")):
        for cxn in list(root.findall(".//" + cxn_tag)):
            if cxn.get("id") not in surviving_ids:
                parent = cxn.getparent()
                if parent is not None:
                    parent.remove(cxn)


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


def _detect_sp_tree_backdrops(
    sp_tree: ET._Element,
    sw_pt: float = 960.0,
    sh_pt: float = 540.0,
    *,
    skip_placeholders: bool = False,
) -> Tuple[list[ET._Element], Optional[ET._Element]]:
    """Detect bottom-layer full-canvas backdrop elements and top HUD/navigation header group."""
    backdrop_els: list[ET._Element] = []
    top_chrome_el: Optional[ET._Element] = None
    slide_area = sw_pt * sh_pt
    started_fg = False

    for ch in sp_tree:
        tag = ch.tag.split("}")[-1]
        if tag in ("nvGrpSpPr", "grpSpPr"):
            continue
        if skip_placeholders and _shape_is_placeholder(ch):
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
        if not started_fg and not tx and (
            (w * h) >= slide_area * 0.74
            or (y <= 48.0 and w >= sw_pt * 0.82 and h >= sh_pt * 0.74)
        ):
            backdrop_els.append(ch)
            continue
        started_fg = True

    return backdrop_els, top_chrome_el


def auto_detect_anchor_shell(
    anchor_slide: Any,
    sw_pt: float = 960.0,
    sh_pt: float = 540.0,
) -> Tuple[list[ET._Element], Optional[ET._Element]]:
    """Detect bottom-layer full-canvas backdrop elements and top HUD/navigation header group."""
    return _detect_sp_tree_backdrops(anchor_slide.shapes._spTree, sw_pt, sh_pt, skip_placeholders=False)


def _extract_inherited_anchor_backdrops(
    ref_slide: Any,
    sw_pt: float = 960.0,
    sh_pt: float = 540.0,
) -> list[Tuple[ET._Element, Any]]:
    """Collect `(backdrop_element, owner_part)` from `ref_slide`, falling back to `slide_layout` / `slide_master`."""
    direct_bd, _ = auto_detect_anchor_shell(ref_slide, sw_pt, sh_pt)
    if direct_bd:
        return [(el, ref_slide.part) for el in direct_bd]

    inherited: list[Tuple[ET._Element, Any]] = []
    lay = getattr(ref_slide, "slide_layout", None)
    mst = getattr(lay, "slide_master", None) if lay is not None else None
    show_master = (
        ref_slide._element.get("showMasterSp") not in ("0", "false")
        and (lay is None or lay._element.get("showMasterSp") not in ("0", "false"))
    )
    if show_master and mst is not None:
        mst_tree = mst._element.find(f"{qn('p:cSld')}/{qn('p:spTree')}")
        if mst_tree is not None:
            m_bd, _ = _detect_sp_tree_backdrops(mst_tree, sw_pt, sh_pt, skip_placeholders=True)
            inherited.extend((el, mst.part) for el in m_bd)
    if lay is not None:
        lay_tree = lay._element.find(f"{qn('p:cSld')}/{qn('p:spTree')}")
        if lay_tree is not None:
            l_bd, _ = _detect_sp_tree_backdrops(lay_tree, sw_pt, sh_pt, skip_placeholders=True)
            inherited.extend((el, lay.part) for el in l_bd)
    return inherited


def _resolve_ref_slide_stage_hex(pptx_path: str | Path, ref_idx: int) -> Optional[str]:
    """Resolve `ref_slide`'s true rendered stage background hex across slide/layout/master + backdrops."""
    try:
        from ..critic.auditor import _slide_bg_hex_with_origin
        from ..ooxml.color_world import _extract_theme_colors
        from ..ooxml.package import Package

        pkg = Package(Path(pptx_path).read_bytes())
        slides = pkg.slides()
        if 0 <= ref_idx < len(slides):
            sp = slides[ref_idx]
            base_tc = _extract_theme_colors(pkg.parts)
            hx_a, _ = _slide_bg_hex_with_origin(pkg, sp, pkg.xml(sp), "808080", theme_colors=base_tc)
            hx_b, _ = _slide_bg_hex_with_origin(pkg, sp, pkg.xml(sp), "7F8182", theme_colors=base_tc)
            if hx_a == hx_b and len(hx_a) == 6:
                return hx_a.upper()
    except Exception:
        pass
    return None


def _build_explicit_solid_bg_el(hex_col: str) -> ET._Element:
    bg_el = ET.Element(qn("p:bg"))
    bg_pr = ET.SubElement(bg_el, qn("p:bgPr"))
    sf = ET.SubElement(bg_pr, qn("a:solidFill"))
    ET.SubElement(sf, qn("a:srgbClr"), val=hex_col.lstrip("#").upper())
    ET.SubElement(bg_pr, qn("a:effectLst"))
    return bg_el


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


def detect_layout_top_nav(
    sp_tree: ET._Element,
    sw_pt: float = 960.0,
    sh_pt: float = 540.0,
) -> Optional[dict[str, Any]]:
    """Detect non-placeholder top-band navigation tab bars (3..10 horizontal tabs) on layouts/masters."""
    if sp_tree is None:
        return None
    tab_cands: list[Tuple[ET._Element, Tuple[float, float, float, float], Tuple[float, float, float, float], str]] = []
    empty_bgs: list[Tuple[ET._Element, Tuple[float, float, float, float], Tuple[float, float, float, float]]] = []
    dividers: list[Tuple[ET._Element, Tuple[float, float, float, float], Tuple[float, float, float, float]]] = []
    max_tab_w = max(260.0, sw_pt * 0.30)

    for tag, el, box, xform in _iter_world_shapes(sp_tree):
        if _shape_is_placeholder(el):
            continue
        x, y, w, h = box
        if w <= 0.0 or h <= 0.0 or y + h <= -5.0 or y >= sh_pt:
            continue
        if not (-15.0 <= y <= 68.0 and h <= 68.0):
            continue
        if tag == "cxnSp":
            if w <= 12.0:
                dividers.append((el, box, xform))
            continue
        if tag != "sp":
            continue
        tx = "".join(t.text or "" for t in el.findall(".//" + qn("a:t"))).strip()
        if tx:
            if _shape_is_field_only(el):
                continue
            if 24.0 <= w <= max_tab_w and 1 <= len(tx) <= 18 and tx.lower() not in _GENERIC_LAYOUT_LABELS:
                tab_cands.append((el, box, xform, tx))
        else:
            if 24.0 <= w <= max(260.0, sw_pt * 0.32):
                empty_bgs.append((el, box, xform))

    if len(tab_cands) < 3:
        return None

    # Cluster into horizontal row bands by y_center
    best_row: list[Tuple[ET._Element, Tuple[float, float, float, float], Tuple[float, float, float, float], str]] = []
    for seed in tab_cands:
        scy = seed[1][1] + seed[1][3] * 0.5
        row = [c for c in tab_cands if abs((c[1][1] + c[1][3] * 0.5) - scy) <= 28.0]
        if len(row) > len(best_row):
            best_row = row

    if not (3 <= len(best_row) <= 10):
        return None

    best_row.sort(key=lambda item: (item[1][0], item[1][1]))
    span = max(item[1][0] + item[1][2] for item in best_row) - min(item[1][0] for item in best_row)
    x_spread = best_row[-1][1][0] - best_row[0][1][0]
    if span < sw_pt * 0.25 or x_spread < sw_pt * 0.20:
        return None

    # Pair each empty background shape (chevron/pill) with its best horizontally matching tab
    paired_bgs: dict[int, list[Tuple[ET._Element, Tuple[float, float, float, float], Tuple[float, float, float, float]]]] = {}
    for bg_el, bg_box, bg_xf in empty_bgs:
        bx, by, bw, bh = bg_box
        b_cx = bx + bw * 0.5
        b_cy = by + bh * 0.5
        best_idx = -1
        best_score = -1.0
        for idx, (_, t_box, _, _) in enumerate(best_row):
            tx0, ty0, tw0, th0 = t_box
            t_cx = tx0 + tw0 * 0.5
            t_cy = ty0 + th0 * 0.5
            if abs(t_cy - b_cy) > 18.0:
                continue
            ov_x = min(bx + bw, tx0 + tw0) - max(bx, tx0)
            if ov_x < min(bw, tw0) * 0.35:
                continue
            score = ov_x - abs(t_cx - b_cx) * 0.25
            if score > best_score:
                best_score = score
                best_idx = idx
        if best_idx >= 0:
            paired_bgs.setdefault(best_idx, []).append((bg_el, bg_box, bg_xf))

    # Filter dividers strictly within the nav row y-band
    row_cy = sum(item[1][1] + item[1][3] * 0.5 for item in best_row) / float(len(best_row))
    row_dividers = [d for d in dividers if abs((d[1][1] + d[1][3] * 0.5) - row_cy) <= 28.0]

    return {
        "tabs": best_row,
        "paired_bgs": paired_bgs,
        "dividers": row_dividers,
    }


def _rewrite_layout_tab_sp(
    sp: ET._Element,
    text: str,
    *,
    tab_w_pt: float,
    font_name: str,
    color_hex: Optional[str] = None,
    bold: Optional[bool] = None,
) -> None:
    clean_txt = text.replace("\u00b7", " ").replace("\u30fb", " ").strip()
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

    cur_sz_str = rPr.get("sz")
    cur_pt = int(cur_sz_str) / 100.0 if cur_sz_str and cur_sz_str.isdigit() else 10.5
    c_len = max(1.0, sum(1.0 if ord(ch) > 127 else 0.55 for ch in clean_txt))
    if c_len * cur_pt > tab_w_pt * 0.90:
        cur_pt = max(8.5, round((tab_w_pt * 0.88) / c_len, 1))
    rPr.set("sz", str(int(round(cur_pt * 100))))

    if bold is not None:
        rPr.set("b", "1" if bold else "0")
    if color_hex is not None:
        _ensure_solid_color(rPr, color_hex)
    _set_typeface_safe(rPr, font_name, font_name)

    t_el = r0.find(qn("a:t"))
    if t_el is None:
        t_el = ET.SubElement(r0, qn("a:t"))
    t_el.text = clean_txt
    for extra_p in ps[1:]:
        tx_body.remove(extra_p)


def harmonize_layout_top_nav_tree(
    root: ET._Element,
    tabs: Sequence[str],
    *,
    sw_pt: float = 960.0,
    sh_pt: float = 540.0,
    active_tab_idx: Optional[int] = None,
    active_col: str = "FFD966",
    inactive_col: Optional[str] = None,
    title_font: str = "优设标题黑",
    tab_font: str = "HarmonyOS Sans SC Medium",
    remove_entire_bar: bool = False,
) -> dict[str, int]:
    """Rewrite or remove a non-placeholder top-nav bar in a `slideLayout` or `slideMaster` XML root."""
    sp_tree = root.find(f"{qn('p:cSld')}/{qn('p:spTree')}")
    if sp_tree is None:
        return {"tabs_rewritten": 0, "surplus_removed": 0}
    nav = detect_layout_top_nav(sp_tree, sw_pt, sh_pt)
    if nav is None:
        return {"tabs_rewritten": 0, "surplus_removed": 0}

    tab_entries = nav["tabs"]
    paired_bgs = nav["paired_bgs"]
    dividers = nav["dividers"]

    def _remove_el(el: ET._Element) -> bool:
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)
            return True
        return False

    removed = 0
    if remove_entire_bar:
        for tab_sp, _, _, _ in tab_entries:
            if _remove_el(tab_sp):
                removed += 1
        for bg_list in paired_bgs.values():
            for bg_el, _, _ in bg_list:
                if _remove_el(bg_el):
                    removed += 1
        for div_el, _, _ in dividers:
            if _remove_el(div_el):
                removed += 1
        for grp in list(sp_tree.findall(".//" + qn("p:grpSp"))):
            has_content = any(
                ch.tag.split("}")[-1] in ("sp", "pic", "grpSp", "graphicFrame")
                for ch in grp
            )
            if not has_content and grp.getparent() is not None:
                grp.getparent().remove(grp)
        _prune_dangling_connectors(root)
        return {"tabs_rewritten": 0, "surplus_removed": removed}

    clean_tabs = [
        str(t).replace("\u00b7", " ").replace("\u30fb", " ").strip()
        for t in (tabs or [])
        if str(t).strip()
    ]
    if not clean_tabs:
        clean_tabs = ["背景", "痛点", "架构", "实测", "规划"]

    orig_n = len(tab_entries)
    keep_n = min(orig_n, len(clean_tabs))

    # Evenly redistribute remaining tabs across the original horizontal span when surplus tabs are dropped
    new_tab_widths: list[float] = [item[1][2] for item in tab_entries]
    if keep_n < orig_n and keep_n >= 2:
        slot_boxes = [
            paired_bgs[i][0][1] if paired_bgs.get(i) else tab_entries[i][1]
            for i in range(orig_n)
        ]
        orig_left = slot_boxes[0][0]
        orig_right = slot_boxes[-1][0] + slot_boxes[-1][2]
        orig_w = sum(b[2] for b in slot_boxes) / float(orig_n)
        orig_step = (slot_boxes[-1][0] - slot_boxes[0][0]) / float(max(1, orig_n - 1))
        if orig_w >= orig_step:
            ov = orig_w - orig_step
            new_step = ((orig_right - orig_left) - ov) / float(keep_n)
            new_slot_w = max(28.0, new_step + ov)
        else:
            gap = max(0.0, orig_step - orig_w)
            new_slot_w = max(28.0, ((orig_right - orig_left) - (keep_n - 1) * gap) / float(keep_n))
            new_step = new_slot_w + gap

        for i in range(keep_n):
            sx_new = orig_left + i * new_step
            tab_sp, t_box, t_xf, _ = tab_entries[i]
            _, ty0, _, th0 = t_box
            if paired_bgs.get(i):
                for bg_el, bg_box, bg_xf in paired_bgs[i]:
                    _set_shape_world_box_pt(bg_el, sx_new, bg_box[1], new_slot_w, bg_box[3], bg_xf)
                tw_new = max(24.0, min(new_slot_w - 8.0, new_slot_w * 0.86))
                tx_new = sx_new + (new_slot_w - tw_new) * 0.5
            else:
                tw_new = new_slot_w
                tx_new = sx_new
            _set_shape_world_box_pt(tab_sp, tx_new, ty0, tw_new, th0, t_xf)
            new_tab_widths[i] = tw_new

    rewritten = 0
    for i in range(keep_n):
        tab_sp = tab_entries[i][0]
        is_act = active_tab_idx is not None and i == active_tab_idx
        col_use: Optional[str] = None
        if active_tab_idx is not None:
            # Preserve light-tab dark text contrast when shape owns a bright fill
            sp_pr = tab_sp.find(qn("p:spPr"))
            sf = sp_pr.find(qn("a:solidFill")) if sp_pr is not None else None
            sc = sf.find(qn("a:schemeClr")) if sf is not None else None
            sr = sf.find(qn("a:srgbClr")) if sf is not None else None
            has_light_tab_bg = (
                (sc is not None and (sc.get("val") or "").lower() in ("bg1", "lt1"))
                or (sr is not None and (sr.get("val") or "").upper() in ("FFFFFF", "F8FAFC"))
            )
            if not has_light_tab_bg:
                col_use = active_col if is_act else inactive_col
        _rewrite_layout_tab_sp(
            tab_sp,
            clean_tabs[i],
            tab_w_pt=new_tab_widths[i],
            font_name=title_font if is_act else tab_font,
            color_hex=col_use,
            bold=True if is_act else None,
        )
        c_nv = tab_sp.find(f"{qn('p:nvSpPr')}/{qn('p:cNvPr')}")
        if c_nv is not None:
            c_nv.set("name", f"openppt_nav_tab_{i}")
            c_nv.set("descr", "openppt_harmonized_nav")
        rewritten += 1

    for i in range(keep_n, orig_n):
        if _remove_el(tab_entries[i][0]):
            removed += 1
        for bg_el, _, _ in paired_bgs.get(i, []):
            if _remove_el(bg_el):
                removed += 1

    if keep_n < orig_n and dividers:
        max_kept_x = orig_left + (keep_n - 1) * new_step + new_slot_w if keep_n >= 2 else (tab_entries[0][1][0] + tab_entries[0][1][2])
        for div_el, div_box, _ in dividers:
            if div_box[0] >= max_kept_x - 4.0 or len(dividers) > max(0, keep_n - 1):
                if _remove_el(div_el):
                    removed += 1

    _prune_dangling_connectors(root)
    return {"tabs_rewritten": rewritten, "surplus_removed": removed}


def scrub_layout_master_donor_chrome(
    root: ET._Element,
    *,
    sw_pt: float = 960.0,
    sh_pt: float = 540.0,
    extra_forbidden: Sequence[str] = (),
    aggressive_corner_hf: bool = True,
) -> int:
    """Remove non-placeholder donor brand, template cue, or corner header/footer text on layouts/masters."""
    sp_tree = root.find(f"{qn('p:cSld')}/{qn('p:spTree')}")
    if sp_tree is None:
        return 0
    extra_toks = [str(x).strip().lower() for x in (extra_forbidden or []) if str(x).strip()]
    removed = 0
    to_remove: list[ET._Element] = []

    for tag, el, box, _ in _iter_world_shapes(sp_tree):
        if tag != "sp" or _shape_is_placeholder(el):
            continue
        c_nv = el.find(f"{qn('p:nvSpPr')}/{qn('p:cNvPr')}")
        if c_nv is not None and (
            c_nv.get("descr") == "openppt_harmonized_nav"
            or (c_nv.get("name") or "").startswith("openppt_nav_tab_")
        ):
            continue
        if _shape_is_field_only(el):
            continue
        txt = "".join(t.text or "" for t in el.findall(".//" + qn("a:t"))).strip()
        if not txt:
            continue

        txt_low = txt.lower()
        is_explicit_bad = bool(_LAYOUT_FORBIDDEN_RE.search(txt)) or any(tok in txt_low for tok in extra_toks)
        x, y, w, h = box
        in_top_corner = -15.0 <= y <= 56.0 and h <= 56.0 and w <= sw_pt * 0.48
        in_bot_footer = y >= sh_pt - 52.0 and h <= 48.0 and w <= sw_pt * 0.60
        is_safe_label = txt_low in _GENERIC_LAYOUT_LABELS or txt.isdigit()
        if is_explicit_bad or (aggressive_corner_hf and (in_top_corner or in_bot_footer) and not is_safe_label):
            to_remove.append(el)

    for el in to_remove:
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)
            removed += 1

    if removed:
        _prune_dangling_connectors(root)
    return removed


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
    is_light = mode == "scientific"
    active_col = "FFFFFF" if is_light else "FFD966"
    inactive_col = "CBD5E1" if is_light else "DCEBFF"
    tabs = [c.strip()[:8] for c in (chapters or []) if c.strip()][:6] or ["背景", "痛点", "架构", "实测", "规划"]

    has_layout_nav_or_text = False
    seen_layouts: set[int] = set()
    for sl in prs.slides:
        lay = sl.slide_layout
        if id(lay) in seen_layouts:
            continue
        seen_layouts.add(id(lay))
        lay_tree = lay._element.find(f"{qn('p:cSld')}/{qn('p:spTree')}")
        if lay_tree is not None and detect_layout_top_nav(lay_tree, sw_pt, sh_pt) is not None:
            has_layout_nav_or_text = True
            break
        for chk_el in (lay._element, lay.slide_master._element):
            chk_tree = chk_el.find(f"{qn('p:cSld')}/{qn('p:spTree')}")
            if chk_tree is None:
                continue
            for sp_n in chk_tree.findall(".//" + qn("p:sp")):
                if not _shape_is_placeholder(sp_n) and not _shape_is_field_only(sp_n):
                    if "".join(t.text or "" for t in sp_n.findall(".//" + qn("a:t"))).strip():
                        has_layout_nav_or_text = True
                        break
            if has_layout_nav_or_text:
                break
        if has_layout_nav_or_text:
            break

    if anchor_ref is None:
        if has_layout_nav_or_text:
            return {
                "tabs": tabs,
                "active_col": active_col,
                "inactive_col": inactive_col,
                "harmonize_layouts": True,
                "slides": {},
            }
        return {"slides": {}}

    _, ref_tc = auto_detect_anchor_shell(prs.slides[anchor_ref - 1], sw_pt, sh_pt)
    ref_hdr_els = auto_detect_anchor_header_chrome(prs.slides[anchor_ref - 1], sw_pt, sh_pt) if (mode == "flagship_3d" and ref_tc is None) else []
    need_graft_anchor_header = bool(mode == "flagship_3d" and ref_tc is None and ref_hdr_els)

    slides_cfg: dict[int, dict[str, Any]] = {}
    for i, meta in enumerate(sequence, start=1):
        sc_type = meta.get("target_scene", "")
        if sc_type in ("cover", "toc", "section_divider", "closing"):
            continue
        sl = prs.slides[i - 1]
        sp_tree = sl.shapes._spTree
        idx_map = _build_local_idx(sp_tree, f"p{i}")
        role = meta.get("source_role", "anchor")
        ch_idx = min(len(tabs) - 1, max(0, (i - 2) * len(tabs) // max(1, len(sequence) - 2)))
        sec_title = meta.get("section_title") or ""

        if role == "donor":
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
                    elif (
                        need_graft_anchor_header
                        and bx
                        and -60 <= bx[1] <= 52
                        and bx[3] <= 135
                        and (bx[1] + bx[3]) <= 98
                        and (bx[2] * bx[3]) < sw_pt * sh_pt * 0.22
                    ):
                        remove_paths.append(k_p)
                    elif is_light and bx and not tx and -10 <= bx[1] <= 52 and bx[3] <= 10 and bx[2] >= 120:
                        remove_paths.append(k_p)
                elif (
                    (need_graft_anchor_header or ref_tc is not None)
                    and k_p.count(".") >= 2
                    and k_p not in remove_paths
                ):
                    top_grp = idx_map.get(".".join(k_p.split(".")[:2]))
                    gbx = _shape_box_pt(top_grp) if top_grp is not None else None
                    bx = _shape_box_pt(v_el)
                    tx = "".join(t.text or "" for t in v_el.findall(".//" + qn("a:t"))).strip()
                    if (
                        v_el.tag.endswith("}sp")
                        and tx
                        and bx
                        and -24 <= bx[1] <= 44
                        and bx[3] <= 56
                        and (gbx is None or (gbx[1] <= 36 and gbx[3] <= 115))
                    ):
                        remove_paths.append(k_p)
                    elif (
                        need_graft_anchor_header
                        and bx
                        and -60 <= bx[1] <= 36
                        and 8 < (bx[1] + bx[3]) <= 88
                        and bx[3] <= 135
                        and bx[2] >= 180
                        and (bx[2] * bx[3]) < sw_pt * sh_pt * 0.16
                    ):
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
        "harmonize_layouts": True,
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
    harmonize_layouts = bool(spec.get("harmonize_layouts", True))
    stats = {
        "backdrops_unified": 0,
        "top_bars_grafted": 0,
        "native_bars_styled": 0,
        "shapes_removed": 0,
        "layout_navs_harmonized": 0,
        "layout_shapes_removed": 0,
    }
    if not slides_cfg and not harmonize_layouts:
        if str(pptx_path) != str(out_pptx):
            prs.save(str(out_pptx))
        return stats

    tabs = spec.get("tabs") or ["背景", "痛点", "架构", "实测", "规划"]
    title_sub = spec.get("title_subpath")
    tab_subs = spec.get("tab_subpaths", ())
    act_col = spec.get("active_col", "FFD966")
    inact_col = spec.get("inactive_col", "DCEBFF")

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

    if slides_cfg:
        ref_idx = int(spec.get("anchor_ref_slide", 2)) - 1
        ref_idx = max(0, min(len(prs.slides) - 1, ref_idx))
        ref_slide = prs.slides[ref_idx]
        ref_tree = ref_slide.shapes._spTree

        if "backdrop_indices" in spec and "top_chrome_index" in spec:
            backdrop_pairs: list[Tuple[ET._Element, Any]] = [
                (ref_tree[i], ref_slide.part) for i in spec["backdrop_indices"]
            ]
            top_chrome_src = ref_tree[int(spec["top_chrome_index"])] if spec["top_chrome_index"] is not None else None
        else:
            _, top_chrome_src = auto_detect_anchor_shell(ref_slide, sw_pt, sh_pt)
            backdrop_pairs = _extract_inherited_anchor_backdrops(ref_slide, sw_pt, sh_pt)
        backdrop_src = [el for el, _ in backdrop_pairs]
        anchor_header_els = auto_detect_anchor_header_chrome(ref_slide, sw_pt, sh_pt) if top_chrome_src is None else []

        ref_cSld = ref_slide._element.find(qn("p:cSld"))
        raw_ref_bg = ref_cSld.find(qn("p:bg")) if ref_cSld is not None else None
        ref_stage_hex = _resolve_ref_slide_stage_hex(pptx_path, ref_idx)
        raw_bg_has_scheme = raw_ref_bg is not None and raw_ref_bg.find(".//" + qn("a:schemeClr")) is not None
        if raw_ref_bg is not None and not raw_bg_has_scheme:
            ref_bg = raw_ref_bg
        elif ref_stage_hex is not None:
            ref_bg = _build_explicit_solid_bg_el(ref_stage_hex)
        else:
            ref_bg = raw_ref_bg
    else:
        ref_slide = prs.slides[0] if prs.slides else None
        ref_tree = None
        backdrop_pairs, top_chrome_src = [], None
        backdrop_src = []
        anchor_header_els = []
        ref_bg = None
        ref_stage_hex = None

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

        has_valid_stage_replacement = bool(backdrop_pairs or ref_bg is not None)
        don_bd_ids: set[int] = set()
        if not has_valid_stage_replacement and s_cfg.get("replace_backdrop"):
            don_bds, _ = auto_detect_anchor_shell(sl, sw_pt, sh_pt)
            don_bd_ids = {id(b) for b in don_bds}

        for rm_p in s_cfg.get("remove_paths", []):
            el = idx_map.get(rm_p)
            if el is not None and id(el) not in don_bd_ids and el.getparent() is not None:
                el.getparent().remove(el)
                stats["shapes_removed"] += 1

        next_id = _max_cnvpr_id(sp_tree) + 10

        if s_cfg.get("replace_backdrop") and has_valid_stage_replacement:
            cSld = sl._element.find(qn("p:cSld"))
            if cSld is not None and ref_bg is not None:
                old_bg = cSld.find(qn("p:bg"))
                if old_bg is not None:
                    cSld.remove(old_bg)
                cloned_bg, next_id = _clone_element_across_slides(ref_bg, ref_slide.part, sl.part, next_id)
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

    if harmonize_layouts:
        slides_cfg_by_no = {int(k): v for k, v in slides_cfg.items()}
        layout_to_slides: dict[int, list[int]] = {}
        unique_layouts: list[Any] = []
        unique_masters: list[Any] = []
        seen_master_ids: set[int] = set()
        for pno, sl in enumerate(prs.slides, start=1):
            lay = sl.slide_layout
            lid = id(lay)
            if lid not in layout_to_slides:
                layout_to_slides[lid] = []
                unique_layouts.append(lay)
            layout_to_slides[lid].append(pno)
            mst = lay.slide_master
            if id(mst) not in seen_master_ids:
                seen_master_ids.add(id(mst))
                unique_masters.append(mst)

        for lay in unique_layouts:
            ref_pnos = layout_to_slides[id(lay)]
            all_have_slide_nav = all(
                auto_detect_anchor_shell(prs.slides[pno - 1], sw_pt, sh_pt)[1] is not None
                for pno in ref_pnos
            )
            act_tabs = {
                slides_cfg_by_no[pno].get("active_tab")
                for pno in ref_pnos
                if pno in slides_cfg_by_no and slides_cfg_by_no[pno].get("active_tab") is not None
            }
            act_idx = next(iter(act_tabs)) if (len(ref_pnos) == 1 and len(act_tabs) == 1) else None
            nav_res = harmonize_layout_top_nav_tree(
                lay._element,
                tabs,
                sw_pt=sw_pt,
                sh_pt=sh_pt,
                active_tab_idx=act_idx,
                active_col=act_col,
                inactive_col=inact_col if act_idx is not None else None,
                remove_entire_bar=all_have_slide_nav,
            )
            if nav_res["tabs_rewritten"] > 0:
                stats["layout_navs_harmonized"] += 1
            stats["layout_shapes_removed"] += nav_res["surplus_removed"]
            stats["layout_shapes_removed"] += scrub_layout_master_donor_chrome(
                lay._element,
                sw_pt=sw_pt,
                sh_pt=sh_pt,
                aggressive_corner_hf=True,
            )

        for mst in unique_masters:
            nav_res_m = harmonize_layout_top_nav_tree(
                mst._element,
                tabs,
                sw_pt=sw_pt,
                sh_pt=sh_pt,
                active_tab_idx=None,
                active_col=act_col,
                inactive_col=None,
                remove_entire_bar=False,
            )
            if nav_res_m["tabs_rewritten"] > 0:
                stats["layout_navs_harmonized"] += 1
            stats["layout_shapes_removed"] += nav_res_m["surplus_removed"]
            stats["layout_shapes_removed"] += scrub_layout_master_donor_chrome(
                mst._element,
                sw_pt=sw_pt,
                sh_pt=sh_pt,
                aggressive_corner_hf=True,
            )

    Path(out_pptx).parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    return stats

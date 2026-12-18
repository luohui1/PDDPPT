"""Post-build OOXML, typography, leak, image-aware contrast, and craft-density critic with surgical repair."""
from __future__ import annotations

from copy import deepcopy
import colorsys
import hashlib
import io
from pathlib import Path
import posixpath
import re
from typing import Any
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..ooxml.motif_reflow import _is_quarter_turn, get_xfrm, read_box_emu
from ..ooxml.package import A_NS, C_NS, EMU, NS, P, P_NS, Package, R, R_NS, local, xml_bytes
from ..ooxml.typography import measure_text
from ..palettes import (
    Palette,
    apply_color_transforms,
    clamp_hex,
    composite_over_hex,
    enforce_text_contrast,
    get_palette,
    wcag_contrast,
)
from ..visuals.visual_constraints import compute_dhash_64, hamming_distance_64
from .visual_qa import _find_rendered_slide_png, _verify_rendered_text_contrast

_MDOTS = (chr(0x00B7), chr(0x30FB))
_ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
_MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
_REL_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
_REL_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
_REL_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
_TOC_BANNER_RE = re.compile(
    r"^(?:目录|汇报目录|汇报提纲|报告提纲|汇报答辩|目录导航|汇报目录与核心脉络总览|CONTENTS?|CATALOG|INDEX|AGENDA)$",
    re.IGNORECASE,
)
_VERTICAL_BODY_MODES = frozenset({"vert", "eaVert", "wordArtVert", "vert270", "mongolianVert", "wordArtVertRtl"})
_ARROW_OR_LINE_PRESETS = frozenset({
    "line",
    "straightConnector1",
    "bentConnector2",
    "bentConnector3",
    "bentConnector4",
    "bentConnector5",
    "curvedConnector2",
    "curvedConnector3",
    "curvedConnector4",
    "curvedConnector5",
    "rightArrow",
    "leftArrow",
    "upArrow",
    "downArrow",
    "leftRightArrow",
    "upDownArrow",
    "bentArrow",
    "uturnArrow",
    "stripedRightArrow",
    "notchedRightArrow",
    "chevron",
})
_CN_NUM_MAP = {
    "一": 1,
    "二": 2,
    "三": 3,
    "四": 4,
    "五": 5,
    "六": 6,
    "七": 7,
    "八": 8,
    "九": 9,
    "十": 10,
    "十一": 11,
    "十二": 12,
}
_PRST_COLOR_HEX: dict[str, str] = {
    "white": "FFFFFF",
    "black": "000000",
    "red": "FF0000",
    "darkred": "8B0000",
    "green": "008000",
    "darkgreen": "006400",
    "blue": "0000FF",
    "darkblue": "00008B",
    "navy": "000080",
    "yellow": "FFFF00",
    "gold": "FFD700",
    "orange": "FFA500",
    "cyan": "00FFFF",
    "aqua": "00FFFF",
    "teal": "008080",
    "magenta": "FF00FF",
    "purple": "800080",
    "maroon": "800000",
    "gray": "808080",
    "grey": "808080",
    "lightgray": "D3D3D3",
    "lightgrey": "D3D3D3",
    "ltgray": "D3D3D3",
    "darkgray": "A9A9A9",
    "darkgrey": "A9A9A9",
    "dkgray": "A9A9A9",
    "silver": "C0C0C0",
}

FORBIDDEN_LEAKS = (
    "点击添加",
    "单击此处",
    "请输入",
    "这里输入",
    "更换文字",
    "添加小标题",
    "文字是您思想的提炼",
    "半刻不晚",
    "寻创设计",
    "慧灵办公",
    "广西民族大学",
    "YOUR LOGO",
    "Lorem ipsum",
    "{{title}}",
    "{{body}}",
    "{{badge}}",
)


def _sample_image_pixel_hex(blob: bytes, norm_x: float = 0.5, norm_y: float = 0.5) -> tuple[str, float] | None:
    try:
        with Image.open(io.BytesIO(blob)) as im:
            rgba = im.convert("RGBA")
            w, h = rgba.size
            if w <= 0 or h <= 0:
                return None
            px = max(0, min(w - 1, round(norm_x * (w - 1))))
            py = max(0, min(h - 1, round(norm_y * (h - 1))))
            # Average 3x3 small patch around sample point to suppress single-pixel noise
            rs, gs, bs, als, cnt = 0, 0, 0, 0, 0
            for dx in (-2, 0, 2):
                for dy in (-2, 0, 2):
                    sx = max(0, min(w - 1, px + dx))
                    sy = max(0, min(h - 1, py + dy))
                    r, g, b, a = rgba.getpixel((sx, sy))
                    rs += r
                    gs += g
                    bs += b
                    als += a
                    cnt += 1
            return f"{round(rs/cnt):02X}{round(gs/cnt):02X}{round(bs/cnt):02X}", (als / (cnt * 255.0))
    except Exception:
        return None


def _slide_bg_hex(pkg: Package, slide_part: str, slide_root: ET._Element, default_bg: str) -> str:
    srgb = slide_root.find("./p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr", NS)
    if srgb is not None and re.fullmatch(r"[0-9A-Fa-f]{6}", srgb.get("val", "")):
        return srgb.get("val", default_bg).upper()
    blip = slide_root.find("./p:cSld/p:bg/p:bgPr/a:blipFill/a:blip", NS)
    if blip is not None:
        rid = blip.get(R + "embed", "")
        rmap = {r["id"]: r["resolved"] for r in pkg.relationships(slide_part) if not r["external"]}
        mp = rmap.get(rid)
        if mp and mp in pkg.parts:
            sampled = _sample_image_pixel_hex(pkg.parts[mp], 0.35, 0.38)
            if sampled is not None and sampled[1] > 0.7:
                return sampled[0]
    return clamp_hex(default_bg)


def _shape_fill_hex(sp_el: ET._Element) -> tuple[str, float] | None:
    sp_pr = sp_el.find("p:spPr", NS)
    if sp_pr is None:
        return None
    sf = sp_pr.find("a:solidFill/a:srgbClr", NS)
    if sf is not None and sf.get("val"):
        return apply_color_transforms(sf.get("val", ""), list(sf))
    stops = sp_pr.findall("a:gradFill/a:gsLst/a:gs", NS)
    if stops:
        eff_stops: list[tuple[str, float]] = []
        for gs in stops:
            sc = gs.find("a:srgbClr", NS)
            if sc is not None and sc.get("val"):
                eff_stops.append(apply_color_transforms(sc.get("val", ""), list(sc)))
        if eff_stops:
            r = round(sum(int(h[0:2], 16) for h, _ in eff_stops) / len(eff_stops))
            g = round(sum(int(h[2:4], 16) for h, _ in eff_stops) / len(eff_stops))
            b = round(sum(int(h[4:6], 16) for h, _ in eff_stops) / len(eff_stops))
            return f"{r:02X}{g:02X}{b:02X}", sum(a for _, a in eff_stops) / len(eff_stops)
    return None


def _backdrop_for_shape(
    pkg: Package,
    slide_part: str,
    tree: ET._Element,
    target_sp: ET._Element,
    stage_bg: str,
    rel_map: dict[str, str],
) -> str:
    """Resolve effective background color underneath ``target_sp`` by scanning z-order (<p:sp> + <p:pic>)."""
    t_box = read_box_emu(target_sp)
    if t_box is None:
        return stage_bg
    tx0, ty0, tw, th = t_box
    tcx, tcy = tx0 + tw * 0.5, ty0 + th * 0.5

    own_fill = _shape_fill_hex(target_sp)
    if own_fill is not None and own_fill[1] >= 0.72:
        return composite_over_hex(own_fill[0], stage_bg, own_fill[1])

    cur_bg = stage_bg
    for node in tree.iter():
        if node is target_sp:
            break
        loc = local(node)
        if loc not in ("sp", "pic"):
            continue
        nb = read_box_emu(node)
        if nb is None:
            continue
        nx0, ny0, nw, nh = nb
        if nx0 <= tcx <= nx0 + nw and ny0 <= tcy <= ny0 + nh:
            if loc == "sp":
                fill = _shape_fill_hex(node)
                if fill is not None and fill[1] >= 0.25:
                    cur_bg = composite_over_hex(fill[0], cur_bg, fill[1])
            else:
                blip = node.find(".//a:blip", NS)
                if blip is not None:
                    mp = rel_map.get(blip.get(R + "embed", ""))
                    if mp and mp in pkg.parts:
                        sampled = _sample_image_pixel_hex(
                            pkg.parts[mp],
                            (tcx - nx0) / max(1.0, nw),
                            (tcy - ny0) / max(1.0, nh),
                        )
                        if sampled is not None and sampled[1] >= 0.70:
                            cur_bg = composite_over_hex(sampled[0], cur_bg, sampled[1])
    if own_fill is not None and own_fill[1] > 0.05:
        cur_bg = composite_over_hex(own_fill[0], cur_bg, own_fill[1])
    return cur_bg


def _rect_inter_area(
    a: tuple[float, float, float, float],
    b: tuple[float, float, float, float],
) -> float:
    ix0 = max(a[0], b[0])
    iy0 = max(a[1], b[1])
    ix1 = min(a[0] + a[2], b[0] + b[2])
    iy1 = min(a[1] + a[3], b[1] + b[3])
    if ix1 <= ix0 or iy1 <= iy0:
        return 0.0
    return (ix1 - ix0) * (iy1 - iy0)


def _hex_luminance(hex_rgb: str) -> float:
    hx = str(hex_rgb or "FFFFFF").lstrip("#")
    if len(hx) != 6:
        return 1.0
    try:
        r, g, b = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
        return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0
    except Exception:
        return 1.0


def _parse_theme_clr_scheme(theme_blob: bytes | None) -> dict[str, str]:
    scheme: dict[str, str] = {"lt1": "FFFFFF", "dk1": "000000", "lt2": "EEECE1", "dk2": "1F497D"}
    if not theme_blob:
        return scheme
    try:
        th = ET.fromstring(theme_blob)
        cs = th.find(f".//{{{A_NS}}}clrScheme")
        if cs is not None:
            for ch in cs:
                nm = ch.tag.split("}")[-1]
                srgb = ch.find(f"{{{A_NS}}}srgbClr")
                sysc = ch.find(f"{{{A_NS}}}sysClr")
                if srgb is not None and srgb.get("val"):
                    scheme[nm] = srgb.get("val", "").upper()
                elif sysc is not None and sysc.get("lastClr"):
                    scheme[nm] = sysc.get("lastClr", "").upper()
    except Exception:
        pass
    return scheme


def _resolve_theme_scheme(zmap: dict[str, bytes]) -> dict[str, str]:
    cmap = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
    for k, blob in sorted(zmap.items()):
        if k.startswith("ppt/slideMasters/slideMaster") and k.endswith(".xml"):
            try:
                mr = ET.fromstring(blob)
                cm = mr.find(f"{{{P_NS}}}clrMap")
                if cm is not None:
                    for ak, av in cm.attrib.items():
                        cmap[ak] = av
                break
            except Exception:
                pass
    theme_blob = next(
        (zmap[k] for k in sorted(zmap) if k.startswith("ppt/theme/theme") and k.endswith(".xml")),
        None,
    )
    scheme = _parse_theme_clr_scheme(theme_blob)
    for k, v in list(cmap.items()):
        if v in scheme:
            scheme[k] = scheme[v]
    scheme.setdefault("bg1", scheme.get("lt1", "FFFFFF"))
    scheme.setdefault("tx1", scheme.get("dk1", "000000"))
    return scheme


def _resolve_slide_scheme(
    zmap: dict[str, bytes],
    *,
    slide_root: ET._Element | None = None,
    lay_root: ET._Element | None = None,
    mas_root: ET._Element | None = None,
    theme_part: str | None = None,
) -> dict[str, str]:
    """Resolve per-slide `<a:clrScheme>` + `<p:clrMap>` + `<p:clrMapOvr>` across multi-master decks."""
    theme_blob = zmap.get(theme_part) if (theme_part and theme_part in zmap) else None
    if theme_blob is None:
        theme_blob = next(
            (zmap[k] for k in sorted(zmap) if k.startswith("ppt/theme/theme") and k.endswith(".xml")),
            None,
        )
    scheme = _parse_theme_clr_scheme(theme_blob)
    cmap = {
        "bg1": "lt1",
        "tx1": "dk1",
        "bg2": "lt2",
        "tx2": "dk2",
        "accent1": "accent1",
        "accent2": "accent2",
        "accent3": "accent3",
        "accent4": "accent4",
        "accent5": "accent5",
        "accent6": "accent6",
        "hlink": "hlink",
        "folHlink": "folHlink",
    }
    if mas_root is not None:
        cm = mas_root.find(f"{{{P_NS}}}clrMap")
        if cm is not None:
            for ak, av in cm.attrib.items():
                cmap[ak] = av
    for ovr_root in (lay_root, slide_root):
        if ovr_root is None:
            continue
        ovr = ovr_root.find(f"{{{P_NS}}}clrMapOvr/{{{A_NS}}}overrideClrMapping")
        if ovr is not None:
            for ak, av in ovr.attrib.items():
                cmap[ak] = av
    for k, v in list(cmap.items()):
        if v in scheme:
            scheme[k] = scheme[v]
    scheme.setdefault("bg1", scheme.get("lt1", "FFFFFF"))
    scheme.setdefault("tx1", scheme.get("dk1", "000000"))
    scheme.setdefault("phClr", scheme.get("accent1", "0B4FA1"))
    return scheme


def _resolve_clr_node(node: ET._Element | None, scheme: dict[str, str]) -> tuple[str, float] | None:
    if node is None:
        return None
    srgb = node.find(f"{{{A_NS}}}srgbClr")
    if srgb is not None and srgb.get("val"):
        return apply_color_transforms(srgb.get("val", "FFFFFF"), list(srgb))
    sc = node.find(f"{{{A_NS}}}schemeClr")
    if sc is not None and sc.get("val"):
        base = scheme.get(sc.get("val", ""))
        if base:
            return apply_color_transforms(base, list(sc))
    sysc = node.find(f"{{{A_NS}}}sysClr")
    if sysc is not None and (sysc.get("lastClr") or sysc.get("val")):
        fallback_sys = "FFFFFF" if "window" in (sysc.get("val") or "").lower() and "text" not in (sysc.get("val") or "").lower() else "000000"
        return apply_color_transforms(sysc.get("lastClr") or fallback_sys, list(sysc))
    pr = node.find(f"{{{A_NS}}}prstClr")
    if pr is not None:
        val = (pr.get("val") or "").lower()
        if val in _PRST_COLOR_HEX:
            return apply_color_transforms(_PRST_COLOR_HEX[val], list(pr))
    return None


def _resolve_fill_container(
    container: ET._Element | None,
    scheme: dict[str, str],
    rmap: dict[str, str],
    zmap: dict[str, bytes],
) -> tuple[str, float, float] | None:
    """Return `(hex_rgb, alpha_0_1, grad_spread)` for solidFill, gradFill, or blipFill."""
    if container is None or container.find(f"{{{A_NS}}}noFill") is not None:
        return None
    sf = container.find(f"{{{A_NS}}}solidFill")
    if sf is not None:
        c = _resolve_clr_node(sf, scheme)
        return (c[0], c[1], 0.0) if c is not None else None
    stops = container.findall(f"{{{A_NS}}}gradFill/{{{A_NS}}}gsLst/{{{A_NS}}}gs")
    if stops:
        effs = [c for gs in stops if (c := _resolve_clr_node(gs, scheme)) is not None]
        if effs:
            r = round(sum(int(h[0:2], 16) for h, _ in effs) / len(effs))
            g = round(sum(int(h[2:4], 16) for h, _ in effs) / len(effs))
            b = round(sum(int(h[4:6], 16) for h, _ in effs) / len(effs))
            lums = [_hex_luminance(h) * 255.0 for h, _ in effs]
            spread = (max(lums, default=0.0) - min(lums, default=0.0)) / 8.0
            return (f"{r:02X}{g:02X}{b:02X}", sum(a for _, a in effs) / len(effs), spread)
    bf = container.find(f"{{{A_NS}}}blipFill/{{{A_NS}}}blip")
    if bf is not None:
        mp = rmap.get(bf.get(f"{{{R_NS}}}embed", ""), "")
        if mp and mp in zmap:
            try:
                with Image.open(io.BytesIO(zmap[mp])) as im:
                    arr = np.asarray(im.convert("RGBA").resize((32, 18)), dtype=np.float32)
                    a_m = float(arr[..., 3].mean() / 255.0)
                    vis = arr[..., 3] >= 32
                    if a_m > 0.1 and vis.any():
                        rm = round(float(arr[..., 0][vis].mean()))
                        gm = round(float(arr[..., 1][vis].mean()))
                        bm = round(float(arr[..., 2][vis].mean()))
                        return (f"{rm:02X}{gm:02X}{bm:02X}", a_m, 0.0)
            except Exception:
                pass
    return None


def _resolve_sp_fill(
    el: ET._Element,
    scheme: dict[str, str],
    rmap: dict[str, str],
    zmap: dict[str, bytes],
) -> tuple[str, float, float] | None:
    c = _resolve_fill_container(el.find(f"{{{P_NS}}}spPr"), scheme, rmap, zmap)
    if c is not None:
        return c
    if el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}noFill") is not None:
        return None
    st = el.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef")
    if st is not None and (st.get("idx") or "0") != "0":
        rc = _resolve_clr_node(st, scheme)
        if rc is not None:
            return (rc[0], rc[1], 0.0)
    return None


def _inspect_svg_flat_white(svg_bytes: bytes) -> float | None:
    """Return mean luminance >= 0.82 if an SVG asset is an empty bright flat box without text/images."""
    try:
        rt = ET.fromstring(svg_bytes)
        for node in rt.iter():
            ln_tag = node.tag.split("}")[-1].lower()
            if ln_tag in ("text", "image") and ("".join(node.itertext()).strip() or node.attrib):
                return None
        fill_tokens: list[str] = []
        for node in rt.iter():
            ln_tag = node.tag.split("}")[-1].lower()
            if ln_tag not in ("rect", "path", "polygon"):
                continue
            op = node.get("fill-opacity") or node.get("opacity")
            if op is not None:
                try:
                    if float(op) < 0.72:
                        continue
                except ValueError:
                    pass
            f_val = (node.get("fill") or "").strip()
            style_val = node.get("style") or ""
            m_st = re.search(r"fill\s*:\s*([^;]+)", style_val, re.IGNORECASE)
            if not f_val and m_st:
                f_val = m_st.group(1).strip()
            if f_val and f_val.lower() != "none":
                fill_tokens.append(f_val)
        for tok in fill_tokens:
            low = tok.lower()
            if low == "white":
                return 1.0
            hx = low.lstrip("#")
            if len(hx) == 3 and re.fullmatch(r"[0-9a-f]{3}", hx):
                hx = "".join(ch * 2 for ch in hx)
            if len(hx) == 6 and re.fullmatch(r"[0-9a-f]{6}", hx):
                lum = _hex_luminance(hx.upper())
                if lum >= 0.82:
                    return lum
    except Exception:
        return None
    return None


def _resolve_text_run_style(
    r_el: ET._Element,
    p_el: ET._Element,
    sp_el: ET._Element,
    lay_root: ET._Element | None,
    mas_root: ET._Element | None,
    scheme: dict[str, str],
) -> tuple[float, tuple[str, float] | None, str | None]:
    """Resolve effective `(font_pt, (fg_hex, alpha), aux_outline_or_glow_hex)` for `<a:r>` or `<a:fld>`."""
    rpr = r_el.find(f"{{{A_NS}}}rPr")
    ppr = p_el.find(f"{{{A_NS}}}pPr")
    lvl = 1
    if ppr is not None and (ppr.get("lvl") or "").isdigit():
        lvl = max(1, min(9, int(ppr.get("lvl", "0")) + 1))

    ph = sp_el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
    ph_type = (ph.get("type") or "") if ph is not None else ""
    ph_idx = (ph.get("idx") or "") if ph is not None else ""

    def _match_ph_sp(anc_root: ET._Element | None) -> ET._Element | None:
        if anc_root is None or ph is None:
            return None
        by_type: ET._Element | None = None
        for cand in anc_root.findall(f".//{{{P_NS}}}sp"):
            cph = cand.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
            if cph is None:
                continue
            if ph_idx and (cph.get("idx") or "") == ph_idx:
                return cand
            ct = cph.get("type") or ""
            if ph_type and (
                ct == ph_type
                or (ph_type == "ctrTitle" and ct == "title")
                or (ph_type == "subTitle" and ct == "body")
            ):
                by_type = by_type or cand
        return by_type

    lay_ph = _match_ph_sp(lay_root)
    mas_ph = _match_ph_sp(mas_root)

    style_nodes: list[ET._Element] = []
    if rpr is not None:
        style_nodes.append(rpr)
    if ppr is not None and ppr.find(f"{{{A_NS}}}defRPr") is not None:
        style_nodes.append(ppr.find(f"{{{A_NS}}}defRPr"))  # type: ignore[arg-type]
    for holder in (sp_el, lay_ph, mas_ph):
        if holder is None:
            continue
        lvl_def = holder.find(f"{{{P_NS}}}txBody/{{{A_NS}}}lstStyle/{{{A_NS}}}lvl{lvl}pPr/{{{A_NS}}}defRPr")
        if lvl_def is not None:
            style_nodes.append(lvl_def)
        p0_def = holder.find(f"{{{P_NS}}}txBody/{{{A_NS}}}p/{{{A_NS}}}pPr/{{{A_NS}}}defRPr")
        if p0_def is not None and holder is not sp_el:
            style_nodes.append(p0_def)
    if mas_root is not None:
        tx_styles = mas_root.find(f"{{{P_NS}}}txStyles")
        if tx_styles is not None:
            st_tag = (
                "titleStyle"
                if ph_type in ("title", "ctrTitle")
                else ("bodyStyle" if (ph_type in ("body", "subTitle") or ph is not None) else "otherStyle")
            )
            ms_def = tx_styles.find(f"{{{P_NS}}}{st_tag}/{{{A_NS}}}lvl{lvl}pPr/{{{A_NS}}}defRPr")
            if ms_def is not None:
                style_nodes.append(ms_def)

    pt: float | None = None
    for sn in style_nodes:
        sz_s = sn.get("sz") or ""
        if sz_s.isdigit() and int(sz_s) > 0:
            pt = int(sz_s) / 100.0
            break
    if pt is None:
        pt = 32.0 if ph_type in ("title", "ctrTitle") else 14.0

    aux_hex: str | None = None
    if rpr is not None:
        ln_sf = rpr.find(f"{{{A_NS}}}ln/{{{A_NS}}}solidFill")
        if ln_sf is not None:
            lc = _resolve_clr_node(ln_sf, scheme)
            if lc is not None and lc[1] >= 0.35:
                aux_hex = lc[0]
        if aux_hex is None:
            for eff_tag in ("glow", "outerShdw"):
                eff_el = rpr.find(f"{{{A_NS}}}effectLst/{{{A_NS}}}{eff_tag}")
                if eff_el is not None:
                    ec = _resolve_clr_node(eff_el, scheme)
                    if ec is not None and ec[1] >= 0.45:
                        aux_hex = ec[0]
                        break

    fg: tuple[str, float] | None = None
    if rpr is not None and rpr.find(f"{{{A_NS}}}noFill") is not None:
        return (pt, (aux_hex, 1.0) if aux_hex else None, aux_hex)

    for sn in style_nodes:
        sf = sn.find(f"{{{A_NS}}}solidFill")
        if sf is not None:
            c = _resolve_clr_node(sf, scheme)
            if c is not None:
                fg = c
                break
        stops = sn.findall(f"{{{A_NS}}}gradFill/{{{A_NS}}}gsLst/{{{A_NS}}}gs")
        if stops:
            effs = [c for gs in stops if (c := _resolve_clr_node(gs, scheme)) is not None]
            if effs:
                r_m = round(sum(int(h[0:2], 16) for h, _ in effs) / len(effs))
                g_m = round(sum(int(h[2:4], 16) for h, _ in effs) / len(effs))
                b_m = round(sum(int(h[4:6], 16) for h, _ in effs) / len(effs))
                fg = (f"{r_m:02X}{g_m:02X}{b_m:02X}", sum(a for _, a in effs) / len(effs))
                break

    if fg is None:
        f_ref = sp_el.find(f"{{{P_NS}}}style/{{{A_NS}}}fontRef")
        if f_ref is not None and (f_ref.get("idx") or "none").lower() != "none":
            fg = _resolve_clr_node(f_ref, scheme)
    if fg is None:
        fg = (scheme.get("tx1", "000000"), 1.0)
    return (pt, fg, aux_hex)


def _compute_aligned_glyph_box(
    sp_el: ET._Element,
    bx: tuple[float, float, float, float],
    txt_all: str,
    est_pt: float,
) -> tuple[float, float, float, float]:
    """Compute aligned glyph bounding box `(gx0, gy0, span_w, gh)` within `bx`."""
    bx0, by0, bw, bh = bx
    ph = sp_el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
    ph_type = (ph.get("type") or "") if ph is not None else ""
    ppr0 = sp_el.find(f".//{{{A_NS}}}p/{{{A_NS}}}pPr")
    algn = (ppr0.get("algn") if ppr0 is not None else None) or ("ctr" if ph_type == "ctrTitle" else "l")

    lines = [ln.strip() for ln in txt_all.splitlines() if ln.strip()] or [txt_all.strip()]
    max_u = max(sum(1.0 if ord(c) > 0x2E80 else 0.56 for c in ln_s) for ln_s in lines)
    span_w = min(bw, max(14.0, max_u * max(10.0, est_pt) * 1.02))
    if algn in ("ctr", "dist"):
        gx0 = bx0 + (bw - span_w) * 0.5
    elif algn == "r":
        gx0 = bx0 + max(0.0, bw - span_w - 2.0)
    else:
        gx0 = bx0 + min(6.0, bw * 0.08)
    gx0 = max(bx0, min(bx0 + max(1.0, bw - 4.0), gx0))
    span_w = max(4.0, min(bx0 + bw - gx0, span_w))

    est_h = min(bh, max(12.0, len(lines) * max(10.0, est_pt) * 1.32))
    bp = sp_el.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr")
    anchor = (bp.get("anchor") if bp is not None else None) or "t"
    if anchor == "ctr":
        gy0 = by0 + (bh - est_h) * 0.5
    elif anchor == "b":
        gy0 = by0 + max(0.0, bh - est_h)
    else:
        gy0 = by0
    return (round(gx0, 1), round(gy0, 1), round(span_w, 1), round(max(4.0, est_h), 1))


def _sample_glyph_local_bgs(
    idx_l: int,
    sp_el: ET._Element,
    bx: tuple[float, float, float, float],
    rm_c: dict[str, str],
    txt_all: str,
    est_pt: float,
    stage_bg: str,
    all_layers: list[tuple[bool, str, ET._Element, tuple[float, float, float, float], dict[str, str]]],
    scheme: dict[str, str],
    zmap: dict[str, bytes],
    thumb_cache: dict[str, np.ndarray | None] | None = None,
) -> list[str]:
    """Sample 5 local background colors along the actual aligned glyph span of ``sp_el``."""
    gx0, _gy0, span_w, _gh = _compute_aligned_glyph_box(sp_el, bx, txt_all, est_pt)
    gy = bx[1] + bx[3] * 0.5

    def _fast_sample_mp(mp_key: str, nx: float, ny: float) -> tuple[str, float] | None:
        if thumb_cache is not None:
            if mp_key not in thumb_cache:
                blob_m = zmap.get(mp_key)
                if not blob_m:
                    thumb_cache[mp_key] = None
                else:
                    try:
                        with Image.open(io.BytesIO(blob_m)) as im_m:
                            tw_m = min(160, max(4, im_m.width))
                            th_m = min(120, max(4, im_m.height))
                            thumb_cache[mp_key] = np.asarray(
                                im_m.convert("RGBA").resize((tw_m, th_m), Image.Resampling.BILINEAR),
                                dtype=np.uint8,
                            )
                    except Exception:
                        thumb_cache[mp_key] = None
            arr_t = thumb_cache.get(mp_key)
            if arr_t is None:
                return None
            th_h, th_w = arr_t.shape[:2]
            ix = max(0, min(th_w - 1, round(nx * (th_w - 1))))
            iy = max(0, min(th_h - 1, round(ny * (th_h - 1))))
            patch = arr_t[max(0, iy - 1) : min(th_h, iy + 2), max(0, ix - 1) : min(th_w, ix + 2)]
            rm_v = round(float(patch[..., 0].mean()))
            gm_v = round(float(patch[..., 1].mean()))
            bm_v = round(float(patch[..., 2].mean()))
            am_v = float(patch[..., 3].mean()) / 255.0
            return f"{rm_v:02X}{gm_v:02X}{bm_v:02X}", am_v
        return _sample_image_pixel_hex(zmap[mp_key], nx, ny)

    own_c = _resolve_sp_fill(sp_el, scheme, rm_c, zmap)
    sampled_bgs: list[str] = []
    for frac in (0.15, 0.32, 0.50, 0.68, 0.85):
        px_pt = gx0 + frac * span_w
        py_pt = gy
        cur_bg = stage_bg
        for _, bln, bel, bbx, brm in all_layers[:idx_l]:
            if not (bbx[0] - 1.5 <= px_pt <= bbx[0] + bbx[2] + 1.5 and bbx[1] - 1.5 <= py_pt <= bbx[1] + bbx[3] + 1.5):
                continue
            if bln == "sp":
                sp_bf = bel.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill/{{{A_NS}}}blip")
                if sp_bf is not None:
                    mp_b = brm.get(sp_bf.get(f"{{{R_NS}}}embed", ""), "")
                    if mp_b and mp_b in zmap:
                        sp_px = _fast_sample_mp(
                            mp_b,
                            (px_pt - bbx[0]) / max(1.0, bbx[2]),
                            (py_pt - bbx[1]) / max(1.0, bbx[3]),
                        )
                        if sp_px is not None and sp_px[1] >= 0.20:
                            amf = sp_bf.find(f"{{{A_NS}}}alphaModFix")
                            amf_mul = (int(amf.get("amt", "100000")) / 100000.0) if (amf is not None and (amf.get("amt") or "").isdigit()) else 1.0
                            cur_bg = composite_over_hex(sp_px[0], cur_bg, sp_px[1] * amf_mul)
                            continue
                bc = _resolve_sp_fill(bel, scheme, brm, zmap)
                if bc and bc[1] >= 0.18:
                    cur_bg = composite_over_hex(bc[0], cur_bg, bc[1])
            elif bln == "pic":
                bf = bel.find(f".//{{{A_NS}}}blip")
                mp = brm.get(bf.get(f"{{{R_NS}}}embed", ""), "") if bf is not None else ""
                if mp and mp in zmap:
                    pic_px = _fast_sample_mp(
                        mp,
                        (px_pt - bbx[0]) / max(1.0, bbx[2]),
                        (py_pt - bbx[1]) / max(1.0, bbx[3]),
                    )
                    if pic_px is not None and pic_px[1] >= 0.20:
                        amf = bf.find(f"{{{A_NS}}}alphaModFix") if bf is not None else None
                        amf_mul = (int(amf.get("amt", "100000")) / 100000.0) if (amf is not None and (amf.get("amt") or "").isdigit()) else 1.0
                        cur_bg = composite_over_hex(pic_px[0], cur_bg, pic_px[1] * amf_mul)
        if own_c and own_c[1] > 0.05:
            cur_bg = composite_over_hex(own_c[0], cur_bg, own_c[1])
        sampled_bgs.append(cur_bg)
    return sampled_bgs


def _is_slide_number_shape(el: ET._Element, bx: tuple[float, float, float, float], sw_pt: float, sh_pt: float) -> bool:
    ph = el.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}nvPr/{{{P_NS}}}ph")
    if ph is not None and (ph.get("type") or "").lower() == "sldnum":
        return True
    for fld in el.findall(f".//{{{A_NS}}}fld"):
        if "slidenum" in (fld.get("type") or "").lower():
            return True
    sz_vals = [
        int(r.get("sz", "0")) / 100.0
        for r in el.findall(f".//{{{A_NS}}}rPr")
        if (r.get("sz") or "").isdigit() and int(r.get("sz", "0")) > 0
    ]
    max_pt = max(sz_vals, default=14.0)
    if max_pt <= 13.0 and (bx[1] >= sh_pt - 54.0 or (bx[0] >= sw_pt - 92.0 and bx[1] <= 46.0)):
        return True
    return False


def _parse_chapter_token(tok: str | None) -> int:
    if not tok:
        return 0
    t = tok.strip()
    if t.isdigit():
        return int(t)
    return _CN_NUM_MAP.get(t, 0)


_STANDALONE_ORD_RE = re.compile(
    r"^(?:0?([1-9]|1[0-9])|(?:PART|CH|CHAPTER|SEC|SECTION|NO\.?)\s*0?([1-9]|1[0-9])"
    r"|第\s*(0?[1-9]|1[0-9]|十[一二]?|[一二三四五六七八九])\s*(?:章|部分|篇|节)"
    r"|(十[一二]?|[一二三四五六七八九]))$",
    re.IGNORECASE,
)
_PREFIX_ORD_TITLE_RE = re.compile(
    r"^(?:(?:PART|CH|CHAPTER|SEC|SECTION|NO\.?)\s*0?([1-9]|1[0-9])(?:[\s.|｜:：、-]+|$)"
    r"|0?([1-9]|1[0-9])(?:\s+|、|\.\s*(?!\d)|[|｜:：-])"
    r"|第\s*(0?[1-9]|1[0-9]|十[一二]?|[一二三四五六七八九])\s*[章部分篇节][\s.|｜:：、-]*"
    r"|(十[一二]?|[一二三四五六七八九])[、.\s])\s*(.*)$",
    re.IGNORECASE,
)
_PURE_ORDINAL_LABEL_RE = re.compile(
    r"^(?:PART|CHAPTER|CH|SECTION|SEC|NO\.?|目录|CONTENTS?|CATALOG|INDEX)?\s*(?:0?[1-9]|1[0-9]|[一二三四五六七八九十]{1,2})?$",
    re.IGNORECASE,
)


def _extract_divider_chapter_num(
    text_shapes: list[tuple[int, ET._Element, tuple[float, float, float, float], str]],
    sh_pt: float,
    sw_pt: float = 960.0,
) -> int | None:
    """Extract chapter integer `1..19` from a `section_divider` slide's standalone badge or header title."""
    best_standalone: tuple[float, int] | None = None
    for _, el, bx, raw_t in text_shapes:
        if bx[1] >= sh_pt - 42.0 or _is_slide_number_shape(el, bx, sw_pt, sh_pt):
            continue
        st = re.sub(r"\s+", " ", raw_t).strip()
        sz_vals = [
            int(r.get("sz", "0")) / 100.0
            for r in el.findall(f".//{{{A_NS}}}rPr")
            if (r.get("sz") or "").isdigit() and int(r.get("sz", "0")) > 0
        ]
        max_pt = max(sz_vals, default=20.0)
        m_num = _STANDALONE_ORD_RE.fullmatch(st)
        if m_num:
            val = _parse_chapter_token(m_num.group(1) or m_num.group(2) or m_num.group(3) or m_num.group(4))
            if val > 0 and (best_standalone is None or max_pt >= best_standalone[0]):
                best_standalone = (max_pt, val)
    if best_standalone is not None:
        return best_standalone[1]

    for _, el, bx, raw_t in sorted(text_shapes, key=lambda x: (x[2][1], x[2][0])):
        if bx[1] >= sh_pt - 42.0 or _is_slide_number_shape(el, bx, sw_pt, sh_pt):
            continue
        st = re.sub(r"\s+", " ", raw_t).strip()
        m_pref = _PREFIX_ORD_TITLE_RE.match(st)
        if m_pref and (m_pref.group(5) or "").strip():
            val = _parse_chapter_token(m_pref.group(1) or m_pref.group(2) or m_pref.group(3) or m_pref.group(4))
            if val > 0:
                return val
    return None


def _clean_chapter_title_text(raw: str) -> str:
    st = re.sub(r"\s+", " ", str(raw or "")).strip()
    m_pref = _PREFIX_ORD_TITLE_RE.match(st)
    if m_pref and (m_pref.group(5) or "").strip():
        st = (m_pref.group(5) or "").strip()
    st = re.sub(r"^[\s.|｜:：、/_-]+|[\s.|｜:：、/_-]+$", "", st)
    return st


def _extract_divider_title_candidates(
    text_shapes: list[tuple[int, ET._Element, tuple[float, float, float, float], str]],
    sh_pt: float,
    sw_pt: float = 960.0,
) -> list[tuple[float, float, str]]:
    """Return `(max_pt, box_w, clean_title)` candidates for a `section_divider` slide."""
    cands: list[tuple[float, float, str]] = []
    for _, el, bx, raw_t in text_shapes:
        if bx[1] >= sh_pt - 45.0 or _is_slide_number_shape(el, bx, sw_pt, sh_pt):
            continue
        st = re.sub(r"\s+", " ", raw_t).strip()
        if not st or _STANDALONE_ORD_RE.fullmatch(st) or _PURE_ORDINAL_LABEL_RE.fullmatch(st):
            continue
        if _TOC_BANNER_RE.match(re.sub(r"\s+", "", st)):
            continue
        cleaned = _clean_chapter_title_text(st)
        if len(re.sub(r"\s+", "", cleaned)) < 2 or _PURE_ORDINAL_LABEL_RE.fullmatch(cleaned):
            continue
        sz_vals = [
            int(r.get("sz", "0")) / 100.0
            for r in el.findall(f".//{{{A_NS}}}rPr")
            if (r.get("sz") or "").isdigit() and int(r.get("sz", "0")) > 0
        ]
        max_pt = max(sz_vals, default=18.0)
        cands.append((max_pt, float(bx[2]), cleaned))
    return cands


def _extract_toc_structured_entries(
    text_shapes: list[tuple[int, ET._Element, tuple[float, float, float, float], str]],
    sh_pt: float,
    sw_pt: float = 960.0,
) -> list[dict[str, Any]]:
    """Extract structured TOC items `{'cx', 'cy', 'num', 'tier', 'title'}` from a `toc` slide."""
    standalone_badges: list[dict[str, Any]] = []
    inline_entries: list[dict[str, Any]] = []
    title_pool: list[tuple[int, tuple[float, float, float, float], float, str]] = []

    for idx_t, (_z, el, bx, raw_t) in enumerate(text_shapes):
        if bx[1] >= sh_pt - 48.0 or _is_slide_number_shape(el, bx, sw_pt, sh_pt):
            continue
        st = re.sub(r"\s+", " ", raw_t).strip()
        compact = re.sub(r"\s+", "", st)
        if not compact or _TOC_BANNER_RE.match(compact) or compact in ("目", "录", "PART", "CHAPTER", "SECTION"):
            continue
        sz_vals = [
            int(r.get("sz", "0")) / 100.0
            for r in el.findall(f".//{{{A_NS}}}rPr")
            if (r.get("sz") or "").isdigit() and int(r.get("sz", "0")) > 0
        ]
        max_pt = max(sz_vals, default=16.0)
        cx = bx[0] + bx[2] * 0.5
        cy = bx[1] + bx[3] * 0.5

        m_stand = _STANDALONE_ORD_RE.fullmatch(st)
        if m_stand:
            raw_tok = m_stand.group(1) or m_stand.group(2) or m_stand.group(3) or m_stand.group(4)
            num_v = _parse_chapter_token(raw_tok)
            if 1 <= num_v <= 15:
                standalone_badges.append({
                    "cx": cx,
                    "cy": cy,
                    "bx": bx,
                    "num": num_v,
                    "tier": "standalone",
                    "title": "",
                })
            continue

        m_pref = _PREFIX_ORD_TITLE_RE.match(st)
        if m_pref and (m_pref.group(5) or "").strip():
            is_cn_tier = bool(m_pref.group(3) and not (m_pref.group(3) or "").isdigit()) or bool(m_pref.group(4))
            raw_tok = m_pref.group(1) or m_pref.group(2) or m_pref.group(3) or m_pref.group(4)
            num_v = _parse_chapter_token(raw_tok)
            tail = _clean_chapter_title_text(m_pref.group(5) or "")
            if 1 <= num_v <= 15 and len(re.sub(r"\s+", "", tail)) >= 2:
                inline_entries.append({
                    "cx": cx,
                    "cy": cy,
                    "bx": bx,
                    "num": num_v,
                    "tier": "cn_inline" if is_cn_tier else "ar_inline",
                    "max_pt": max_pt,
                    "title": tail,
                })
            continue

        if len(compact) >= 2 and not compact.isdigit():
            title_pool.append((idx_t, bx, max_pt, st))

    # Pair standalone ordinal badges with adjacent inline or unnumbered title boxes
    if len(standalone_badges) >= 2:
        used_pool: set[int] = set()
        merged: list[dict[str, Any]] = []
        for b_rec in standalone_badges:
            bx_b = b_rec["bx"]
            matched_title = ""
            # Check if an inline entry with same number sits right next to this badge
            for inl in inline_entries:
                if inl["num"] == b_rec["num"] and abs(inl["cy"] - b_rec["cy"]) <= 38.0 and abs(inl["cx"] - b_rec["cx"]) <= 180.0:
                    matched_title = inl["title"]
                    break
            if not matched_title:
                best_cand: tuple[float, int, str] | None = None
                for idx_p, p_bx, p_pt, p_txt in title_pool:
                    if idx_p in used_pool:
                        continue
                    dx = p_bx[0] - (bx_b[0] + bx_b[2])
                    dy_mid = abs((p_bx[1] + p_bx[3] * 0.5) - b_rec["cy"])
                    dy_below = p_bx[1] - (bx_b[1] + bx_b[3])
                    in_right_slot = -45.0 <= dx <= 240.0 and dy_mid <= 36.0
                    in_below_slot = abs((p_bx[0] + p_bx[2] * 0.5) - b_rec["cx"]) <= 115.0 and -18.0 <= dy_below <= 76.0
                    if not (in_right_slot or in_below_slot):
                        continue
                    # Prefer concise headline boxes over long body blurbs
                    dist_score = (abs(dx) * 0.6 + dy_mid) if in_right_slot else (abs(dy_below) + 25.0)
                    len_pen = 35.0 if len(p_txt) > 22 else 0.0
                    score_p = dist_score + len_pen - min(24.0, p_pt) * 0.8
                    if best_cand is None or score_p < best_cand[0]:
                        best_cand = (score_p, idx_p, _clean_chapter_title_text(p_txt))
                if best_cand is not None:
                    used_pool.add(best_cand[1])
                    matched_title = best_cand[2]
            merged.append({
                "cx": b_rec["cx"],
                "cy": b_rec["cy"],
                "num": b_rec["num"],
                "tier": "standalone",
                "title": matched_title,
            })
        return merged

    if not inline_entries:
        return []

    cn_inlines = [e for e in inline_entries if e["tier"] == "cn_inline"]
    if len(cn_inlines) >= 2:
        return cn_inlines
    return inline_entries


def _chapter_title_similarity(a: str, b: str) -> float:
    na = re.sub(r"[\s\W_]+", "", _clean_chapter_title_text(a), flags=re.UNICODE).lower()
    nb = re.sub(r"[\s\W_]+", "", _clean_chapter_title_text(b), flags=re.UNICODE).lower()
    if len(na) < 2 or len(nb) < 2:
        return 0.0
    if na == nb:
        return 1.0
    if na in nb or nb in na:
        return 0.85 + 0.15 * (min(len(na), len(nb)) / float(max(len(na), len(nb))))
    bg_a = {na[i : i + 2] for i in range(len(na) - 1)}
    bg_b = {nb[i : i + 2] for i in range(len(nb) - 1)}
    bg_dice = (2.0 * len(bg_a & bg_b) / float(len(bg_a) + len(bg_b))) if (bg_a and bg_b) else 0.0
    ch_a, ch_b = set(na), set(nb)
    ch_dice = 2.0 * len(ch_a & ch_b) / float(len(ch_a) + len(ch_b))
    return 0.65 * bg_dice + 0.35 * ch_dice


def audit_slide_visuals(
    pkg_or_path: Package | dict[str, bytes] | str | Path,
    contract: dict[str, Any] | None = None,
    *,
    mode: str = "flagship_3d",
    allow_visual_warnings: bool = False,
) -> dict[str, Any]:
    """Audit slide images inside a `.pptx` / `Package` for `duplicate_lazy_reuse`, `omitted_content_photo`, and blanks."""
    if isinstance(pkg_or_path, Package):
        zmap = dict(pkg_or_path.parts)
    elif isinstance(pkg_or_path, dict):
        zmap = pkg_or_path
    else:
        with zipfile.ZipFile(str(pkg_or_path), "r") as zf:
            zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}

    if "ppt/presentation.xml" not in zmap:
        return {
            "checked_images": 0,
            "visual_issues": 0,
            "hard_visual_issues": 0,
            "errors": [],
            "issues": [],
            "warnings": [],
        }

    from ..rewriter.slot_contract import _iter_tree_world, _rels_path, _resolve_rel, _slide_paths_and_size

    slide_parts, (sw_pt, sh_pt) = _slide_paths_and_size(zmap)
    total_slides = len(slide_parts)
    slide_area = max(1.0, sw_pt * sh_pt)
    is_custom_tpl = bool(isinstance(contract, dict) and contract.get("custom_user_template"))

    engine_skip_prefixes = ("openppt_backdrop", "useremblem", "user_emblem", "hud_", "pedestal_", "chart_", "openppt_chart_", "openppt_s")
    engine_skip_media = ("user_emblem_", "pedestal", "hud_flare", "chflr_", "chhdr_", "chped_", "charr_")

    required_by_slide: dict[int, list[dict[str, Any]]] = {}
    has_contract_slides = bool(isinstance(contract, dict) and contract.get("slides"))
    if has_contract_slides and isinstance(contract, dict):
        for sl in contract.get("slides") or []:
            s_no = int(sl.get("slide", 0))
            for pic in sl.get("replaceable_pics") or []:
                if pic.get("role") == "content_photo" and not pic.get("has_svg_blip"):
                    required_by_slide.setdefault(s_no, []).append(pic)

    live_by_slide: dict[int, list[dict[str, Any]]] = {}
    media_pos_slides: dict[tuple[str, int, int, int, int], set[int]] = {}
    any_openppt_rw = any("openppt_rw_" in k for k in zmap if k.startswith("ppt/media/"))

    for s_no, sp in enumerate(slide_parts, start=1):
        rp = _rels_path(sp)
        rm: dict[str, str] = {}
        if rp in zmap:
            for r in ET.fromstring(zmap[rp]):
                if r.get("TargetMode") != "External":
                    rm[r.get("Id") or ""] = _resolve_rel(sp, r.get("Target", ""))
        rt = ET.fromstring(zmap[sp])
        tr = rt.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if tr is None:
            continue
        p_idx_counter = 0
        for ln, el, bx in _iter_tree_world(tr):
            is_pic = ln == "pic"
            if ln == "sp":
                tx = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                if not tx and el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill/{{{A_NS}}}blip") is not None:
                    is_pic = True
            if not is_pic:
                continue
            cur_p_idx = p_idx_counter
            p_idx_counter += 1
            nv = el.find(f".//{{{P_NS}}}cNvPr")
            nm = (nv.get("name") or "") if nv is not None else ""
            nm_low = nm.lower()
            blip = el.find(f".//{{{A_NS}}}blip")
            if blip is None:
                continue
            has_svg = blip.find(f".//{{{_ASVG_NS}}}svgBlip") is not None
            mp = rm.get(blip.get(f"{{{R_NS}}}embed", ""), "")
            mp_low = mp.lower()
            bf_node = el.find(f"{{{P_NS}}}blipFill")
            if bf_node is None:
                bf_node = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill")
            is_tiled = bf_node is not None and bf_node.find(f"{{{A_NS}}}tile") is not None

            rec = {
                "slide": s_no,
                "live_pic_idx": cur_p_idx,
                "name": nm,
                "name_low": nm_low,
                "media_part": mp,
                "media_low": mp_low,
                "box_pt": bx,
                "has_svg": has_svg,
                "is_tiled": is_tiled,
                "is_rw": "openppt_rw_" in mp_low,
            }
            live_by_slide.setdefault(s_no, []).append(rec)
            if mp:
                pos_key = (mp, round(bx[0] / 8.0), round(bx[1] / 8.0), round(bx[2] / 8.0), round(bx[3] / 8.0))
                media_pos_slides.setdefault(pos_key, set()).add(s_no)

    errors: list[dict[str, Any]] = []
    issues: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    seen_hashes: list[tuple[int, int, int, int]] = []
    checked_images = 0

    def _record_err(err_type: str, s_no: int, p_idx: int, msg: str, extra: dict[str, Any] | None = None) -> None:
        payload = {
            "type": err_type,
            "issue": err_type,
            "slide": s_no,
            "pic_idx": p_idx,
            "message": msg,
            "detail": msg,
            **(extra or {}),
        }
        errors.append(payload)
        issues.append(payload)

    def _boxes_match(a: tuple[float, float, float, float], b: list[float] | tuple[float, ...]) -> bool:
        acx, acy = a[0] + a[2] * 0.5, a[1] + a[3] * 0.5
        bcx, bcy = float(b[0]) + float(b[2]) * 0.5, float(b[1]) + float(b[3]) * 0.5
        if abs(acx - bcx) <= 22.0 and abs(acy - bcy) <= 22.0 and abs(a[2] - float(b[2])) <= 28.0 and abs(a[3] - float(b[3])) <= 28.0:
            return True
        inter = _rect_inter_area(a, (float(b[0]), float(b[1]), float(b[2]), float(b[3])))
        return inter >= 0.55 * max(1.0, min(a[2] * a[3], float(b[2]) * float(b[3])))

    matched_live_for_hash: list[tuple[int, int, dict[str, Any]]] = []
    used_live_keys: set[tuple[int, int]] = set()

    if has_contract_slides:
        for s_no, req_list in sorted(required_by_slide.items()):
            live_list = live_by_slide.get(s_no) or []
            for req_pic in req_list:
                req_idx = int(req_pic.get("pic_idx", 0))
                req_box = req_pic.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
                orig_mp = str(req_pic.get("media_part") or "")
                matched_live: dict[str, Any] | None = None
                for lv in live_list:
                    lkey = (s_no, int(lv["live_pic_idx"]))
                    if lkey in used_live_keys:
                        continue
                    if _boxes_match(lv["box_pt"], req_box):
                        matched_live = lv
                        used_live_keys.add(lkey)
                        break
                if matched_live is None:
                    continue
                if not is_custom_tpl and not matched_live["is_rw"] and orig_mp and matched_live["media_part"] == orig_mp:
                    _record_err(
                        "omitted_content_photo",
                        s_no,
                        req_idx,
                        f"第 {s_no} 页图槽 pic {req_idx} 为必填内容图槽，但既未替换也未隐藏 ({orig_mp})",
                        {"media_part": orig_mp},
                    )
                else:
                    matched_live_for_hash.append((s_no, req_idx, matched_live))

    for s_no, live_list in sorted(live_by_slide.items()):
        for lv in live_list:
            lkey = (s_no, int(lv["live_pic_idx"]))
            if lkey in used_live_keys:
                continue
            mp = lv["media_part"]
            if not mp or mp not in zmap or lv["has_svg"] or lv["is_tiled"]:
                continue
            if lv["name_low"].startswith(engine_skip_prefixes) or any(tok in lv["media_low"] for tok in engine_skip_media):
                continue
            if lv["is_rw"]:
                matched_live_for_hash.append((s_no, int(lv["live_pic_idx"]), lv))
                used_live_keys.add(lkey)
            elif not has_contract_slides and not any_openppt_rw:
                bx = lv["box_pt"]
                w, h = bx[2], bx[3]
                ix0, iy0 = max(0.0, bx[0]), max(0.0, bx[1])
                ix1, iy1 = min(sw_pt, bx[0] + w), min(sh_pt, bx[1] + h)
                c_area = max(0.0, ix1 - ix0) * max(0.0, iy1 - iy0)
                if not (2200.0 <= c_area < 0.58 * slide_area and w < 0.88 * sw_pt and h < 0.82 * sh_pt and min(w, h) >= 34.0):
                    continue
                if bx[1] <= 96.0 and h <= 76.0 and w <= 260.0:
                    continue
                if (bx[1] <= 12.0 or bx[1] + h >= sh_pt - 12.0) and (w / max(1.0, h)) >= 3.8:
                    continue
                pos_key = (mp, round(bx[0] / 8.0), round(bx[1] / 8.0), round(bx[2] / 8.0), round(bx[3] / 8.0))
                if total_slides >= 5 and len(media_pos_slides.get(pos_key, set())) >= max(4, int(total_slides * 0.65)):
                    continue
                matched_live_for_hash.append((s_no, int(lv["live_pic_idx"]), lv))
                used_live_keys.add(lkey)

    for s_no, p_idx, lv in matched_live_for_hash:
        mp = lv["media_part"]
        blob = zmap.get(mp)
        if not blob:
            continue
        checked_images += 1
        try:
            with Image.open(io.BytesIO(blob)) as im:
                im.load()
                w_px, h_px = im.size
                rgba = im.convert("RGBA")
                arr = np.asarray(rgba, dtype=np.float32)
                alpha_frac = float((arr[..., 3] < 240).mean()) if (im.mode in ("RGBA", "LA", "PA") or "transparency" in im.info) else 0.0
                if not lv["is_rw"] and not has_contract_slides and alpha_frac >= 0.35:
                    continue
                gray = np.asarray(im.convert("L"), dtype=np.float32)
                gray_std = float(gray.std())
                grad_vis = float(
                    0.5 * (np.abs(np.diff(gray, axis=1)).mean() + np.abs(np.diff(gray, axis=0)).mean())
                ) if min(w_px, h_px) >= 4 else 0.0

                if (lv["is_rw"] or has_contract_slides) and not is_custom_tpl:
                    if min(w_px, h_px) < 200 or (gray_std < 5.0 and grad_vis < 1.5):
                        _record_err(
                            "low_resolution_or_blank",
                            s_no,
                            p_idx,
                            f"第 {s_no} 页配图 pic {p_idx} 分辨率过低 ({w_px}x{h_px}) 或近似空白",
                            {"media_part": mp, "size_px": [w_px, h_px]},
                        )
                        continue

                if gray_std < 8.0 or grad_vis < 2.2:
                    continue

                dh_full = compute_dhash_64(im)
                if min(w_px, h_px) >= 40:
                    cw0, ch0 = int(w_px * 0.08), int(h_px * 0.08)
                    dh_inner = compute_dhash_64(im.crop((cw0, ch0, w_px - cw0, h_px - ch0)))
                else:
                    dh_inner = dh_full

                for prev_s, prev_p, prev_hf, prev_hi in seen_hashes:
                    if (prev_s, prev_p) == (s_no, p_idx):
                        continue
                    dist = min(hamming_distance_64(dh_full, prev_hf), hamming_distance_64(dh_inner, prev_hi))
                    if dist <= 4:
                        _record_err(
                            "duplicate_lazy_reuse",
                            s_no,
                            p_idx,
                            f"第 {s_no} 页配图 pic {p_idx} 与第 {prev_s} 页 pic {prev_p} 重复复用同一张图片 (dHash={dist})",
                            {
                                "media_part": mp,
                                "duplicate_of": {"slide": prev_s, "pic_idx": prev_p},
                                "hamming_distance": dist,
                            },
                        )
                        break
                seen_hashes.append((s_no, p_idx, dh_full, dh_inner))
        except Exception:
            continue

    return {
        "checked_images": checked_images,
        "visual_issues": len(errors),
        "hard_visual_issues": 0 if allow_visual_warnings else len(errors),
        "errors": errors,
        "issues": issues,
        "warnings": warnings,
    }


def _visual_world_box(el: ET._Element, bx: tuple[float, float, float, float]) -> tuple[float, float, float, float]:
    """Convert raw world `xfrm` box into rendered screen AABB when shape is rotated ~90/270 degrees."""
    xf = get_xfrm(el)
    if xf is not None and _is_quarter_turn(xf.get("rot")):
        cx = bx[0] + bx[2] * 0.5
        cy = bx[1] + bx[3] * 0.5
        return (round(cx - bx[3] * 0.5, 1), round(cy - bx[2] * 0.5, 1), bx[3], bx[2])
    return bx


def inspect_package_visual_risks(
    pkg_or_path: Package | dict[str, bytes] | str | Path,
    *,
    contract: dict[str, Any] | None = None,
    render_dir: str | Path | None = None,
) -> list[dict[str, Any]]:
    """Detect OOXML layout/visual defects missed by basic schema validation.

    Flags:
    - `picture_occludes_text`: opaque foreground `<p:pic>` (`z_pic > z_text`) covering >=30% of a text box.
    - `orphan_empty_frame`: flat white/light empty `<p:pic>` (including SVG-blip frames) or `<p:sp>` on a dark slide.
    - `faint_low_contrast_text`: washed-out light-gray text (`lum >= 0.76`, contrast `< 1.85:1`) on a light slide.
    - `section_number_disorder`: backwards section jumps (`2.1 -> 3.1 -> 2.2`) or displaced duplicate chapter headers (`01 -> 02 -> 02`).
    """
    if isinstance(pkg_or_path, Package):
        zmap = dict(pkg_or_path.parts)
    elif isinstance(pkg_or_path, dict):
        zmap = pkg_or_path
    else:
        with zipfile.ZipFile(str(pkg_or_path), "r") as zf:
            zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}

    if "ppt/presentation.xml" not in zmap:
        return []

    from ..rewriter.slot_contract import _iter_tree_world, _rels_path, _resolve_rel, _slide_paths_and_size

    slide_parts, (sw_pt, sh_pt) = _slide_paths_and_size(zmap)
    total_slides = len(slide_parts)
    slide_area = max(1.0, sw_pt * sh_pt)
    is_custom_tpl = bool(isinstance(contract, dict) and contract.get("custom_user_template"))
    scene_map = {
        int(it["slide"]): str(it.get("target_scene") or "")
        for it in ((contract.get("slide_scenes") if isinstance(contract, dict) else None) or [])
        if isinstance(it, dict) and "slide" in it
    }

    def _part_rels(part_name: str | None) -> tuple[dict[str, str], str | None, str | None, str | None]:
        if not part_name:
            return {}, None, None, None
        rp = _rels_path(part_name)
        if rp not in zmap:
            return {}, None, None, None
        rm: dict[str, str] = {}
        lay, mas, thm = None, None, None
        for r in ET.fromstring(zmap[rp]):
            if r.get("TargetMode") == "External":
                continue
            tgt = _resolve_rel(part_name, r.get("Target", ""))
            rm[r.get("Id") or ""] = tgt
            if r.get("Type") == _REL_LAYOUT:
                lay = tgt
            elif r.get("Type") == _REL_MASTER:
                mas = tgt
            elif r.get("Type") == _REL_THEME:
                thm = tgt
        return rm, lay, mas, thm

    risks: list[dict[str, Any]] = []
    toc_chapters: set[int] = set()
    toc_ordered_titles: list[str] = []
    toc_detected_slide: int | None = None
    sec_records: list[tuple[int, tuple[int, int], bool, str]] = []
    divider_records: list[tuple[int, int]] = []
    divider_title_cands: dict[int, list[tuple[float, float, str]]] = {}
    dense_divider_slides: list[int] = []
    thumb_cache: dict[str, np.ndarray | None] = {}

    for s_no, sp in enumerate(slide_parts, start=1):
        rm_s, lay_p, _, _ = _part_rels(sp)
        rm_l, _, mas_p, _ = _part_rels(lay_p) if lay_p and lay_p in zmap else ({}, None, None, None)
        rm_m, _, _, thm_p = _part_rels(mas_p) if mas_p and mas_p in zmap else ({}, None, None, None)

        rt_m = ET.fromstring(zmap[mas_p]) if (mas_p and mas_p in zmap) else None
        rt_l = ET.fromstring(zmap[lay_p]) if (lay_p and lay_p in zmap) else None
        rt_s = ET.fromstring(zmap[sp])

        scheme = _resolve_slide_scheme(
            zmap,
            slide_root=rt_s,
            lay_root=rt_l,
            mas_root=rt_m,
            theme_part=thm_p,
        )

        bg_chain: list[tuple[str, ET._Element, dict[str, str]]] = []
        if mas_p and rt_m is not None:
            bg_chain.append((mas_p, rt_m, rm_m))
        if lay_p and rt_l is not None:
            bg_chain.append((lay_p, rt_l, rm_l))
        bg_chain.append((sp, rt_s, rm_s))

        # Background trace: #FFFFFF default -> slideMaster <p:bg> -> slideLayout <p:bg> -> slide <p:bg>
        stage_bg = "FFFFFF"
        for _p_c, rt_c, rm_c in bg_chain:
            bg_el = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg")
            if bg_el is not None:
                c = _resolve_fill_container(bg_el.find(f"{{{P_NS}}}bgPr"), scheme, rm_c, zmap)
                if c:
                    stage_bg = composite_over_hex(c[0], stage_bg, c[1])
                bg_ref = bg_el.find(f"{{{P_NS}}}bgRef")
                if bg_ref is not None and (bg_ref.get("idx") or "0") not in ("0", "1000"):
                    cr_bg = _resolve_clr_node(bg_ref, scheme)
                    if cr_bg:
                        stage_bg = composite_over_hex(cr_bg[0], stage_bg, cr_bg[1])

        sl_show_master = (rt_s.get("showMasterSp") or "1").lower() not in ("0", "false")
        lay_show_master = (rt_l.get("showMasterSp") or "1").lower() not in ("0", "false") if rt_l is not None else True

        shape_chain: list[tuple[str, ET._Element, dict[str, str]]] = []
        if mas_p and rt_m is not None and sl_show_master and lay_show_master:
            shape_chain.append((mas_p, rt_m, rm_m))
        if lay_p and rt_l is not None and sl_show_master:
            shape_chain.append((lay_p, rt_l, rm_l))
        shape_chain.append((sp, rt_s, rm_s))

        all_layers: list[tuple[bool, str, ET._Element, tuple[float, float, float, float], dict[str, str]]] = []
        eff_slide_bg = stage_bg
        for p_c, rt_c, rm_c in shape_chain:
            tr = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            if tr is None:
                continue
            is_sl = p_c == sp
            for ln, el, raw_bx in _iter_tree_world(tr):
                if not is_sl and el.find(f".//{{{P_NS}}}ph") is not None:
                    continue
                bx = _visual_world_box(el, raw_bx)
                all_layers.append((is_sl, ln, el, bx, rm_c))
                if bx[2] * bx[3] >= 0.65 * slide_area:
                    tx_chk = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip() if ln == "sp" else ""
                    if not tx_chk:
                        if ln == "sp":
                            c_sp = _resolve_sp_fill(el, scheme, rm_c, zmap)
                            if c_sp and c_sp[1] >= 0.45:
                                eff_slide_bg = composite_over_hex(c_sp[0], eff_slide_bg, c_sp[1])
                        elif ln == "pic":
                            bf = el.find(f".//{{{A_NS}}}blip")
                            mp = rm_c.get(bf.get(f"{{{R_NS}}}embed", ""), "") if bf is not None else ""
                            if mp and mp in zmap:
                                try:
                                    with Image.open(io.BytesIO(zmap[mp])) as im:
                                        arr = np.asarray(im.convert("RGBA").resize((32, 18)), dtype=np.float32)
                                        a_m = float(arr[..., 3].mean() / 255.0)
                                        vis = arr[..., 3] >= 32
                                        if a_m >= 0.45 and vis.any():
                                            rm_v = round(float(arr[..., 0][vis].mean()))
                                            gm_v = round(float(arr[..., 1][vis].mean()))
                                            bm_v = round(float(arr[..., 2][vis].mean()))
                                            eff_slide_bg = composite_over_hex(f"{rm_v:02X}{gm_v:02X}{bm_v:02X}", eff_slide_bg, a_m)
                                except Exception:
                                    pass

        bg_lum = _hex_luminance(eff_slide_bg)

        sp_tree = rt_s.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            continue

        slide_nodes = [(ln, el, _visual_world_box(el, raw_bx)) for ln, el, raw_bx in _iter_tree_world(sp_tree)]
        text_shapes: list[tuple[int, ET._Element, tuple[float, float, float, float], str]] = []
        pic_shapes: list[tuple[int, ET._Element, tuple[float, float, float, float]]] = []
        empty_sp_shapes: list[tuple[int, ET._Element, tuple[float, float, float, float]]] = []
        graphic_boxes: list[tuple[float, float, float, float]] = []
        table_frames: list[tuple[ET._Element, tuple[float, float, float, float]]] = []
        chart_count = 0
        connector_or_arrow_count = 0
        arrow_or_routed_connector_count = 0
        compact_node_count = 0

        for z_idx, (ln, el, bx) in enumerate(slide_nodes):
            if ln == "cxnSp":
                if bx[2] >= 6.0 or bx[3] >= 6.0:
                    connector_or_arrow_count += 1
                    prst_c = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}prstGeom")
                    prst_cnm = (prst_c.get("prst") or "") if prst_c is not None else ""
                    ln_c = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}ln")
                    has_cxn_arrow = False
                    if ln_c is not None:
                        he_c = ln_c.find(f"{{{A_NS}}}headEnd")
                        te_c = ln_c.find(f"{{{A_NS}}}tailEnd")
                        has_cxn_arrow = any(
                            e is not None and (e.get("type") or "none") != "none" for e in (he_c, te_c)
                        )
                    if has_cxn_arrow or (prst_cnm and prst_cnm not in ("line", "straightConnector1")):
                        arrow_or_routed_connector_count += 1
                continue
            if bx[2] <= 2.0 or bx[3] <= 2.0 or bx[0] >= sw_pt - 2.0 or bx[1] >= sh_pt - 2.0:
                continue
            if ln == "sp":
                prst_el = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}prstGeom")
                prst_nm = (prst_el.get("prst") or "") if prst_el is not None else ""
                ln_el = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}ln")
                has_arrow_end = False
                if ln_el is not None:
                    he = ln_el.find(f"{{{A_NS}}}headEnd")
                    te = ln_el.find(f"{{{A_NS}}}tailEnd")
                    has_arrow_end = any(
                        e is not None and (e.get("type") or "none") != "none" for e in (he, te)
                    )
                if prst_nm in _ARROW_OR_LINE_PRESETS or has_arrow_end:
                    connector_or_arrow_count += 1
                    if has_arrow_end or prst_nm not in ("line", "straightConnector1"):
                        arrow_or_routed_connector_count += 1
                if bx[2] <= 280.0 and bx[3] <= 145.0 and (bx[2] * bx[3]) >= 180.0:
                    compact_node_count += 1
                if el.find(f".//{{{_MATH_NS}}}oMath") is not None:
                    compact_node_count += 1
                txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                if txt:
                    text_shapes.append((z_idx, el, bx, txt))
                elif el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill/{{{A_NS}}}blip") is not None:
                    pic_shapes.append((z_idx, el, bx))
                else:
                    empty_sp_shapes.append((z_idx, el, bx))
            elif ln == "pic":
                pic_shapes.append((z_idx, el, bx))
            elif ln == "graphicFrame":
                graphic_boxes.append(bx)
                if el.find(f".//{{{A_NS}}}tbl") is not None:
                    table_frames.append((el, bx))
                if el.find(f".//{{{C_NS}}}chart") is not None and not (bx[2] < 195.0 or bx[3] < 115.0 or s_no == 1):
                    chart_count += 1

        # (a) picture_occludes_text (foreground single/multi-pic AND light-slide textured background pic under unfilled text)
        content_pic_boxes: list[tuple[int, tuple[float, float, float, float]]] = []
        pic_records: list[tuple[int, ET._Element, tuple[float, float, float, float], float, float, str]] = []
        occluded_text_z: set[int] = set()

        for z_pic, pel, pbx in pic_shapes:
            p_area = pbx[2] * pbx[3]
            if p_area < 1500.0:
                continue
            blip = pel.find(f".//{{{A_NS}}}blip")
            if blip is None:
                continue
            amf = blip.find(f"{{{A_NS}}}alphaModFix")
            if amf is not None and (amf.get("amt") or "").isdigit() and int(amf.get("amt", "100000")) < 65000:
                continue
            mp = rm_s.get(blip.get(f"{{{R_NS}}}embed", ""), "")
            alpha_frac = 1.0
            pic_grad = 0.0
            if mp and mp in zmap:
                try:
                    with Image.open(io.BytesIO(zmap[mp])) as im:
                        rgba = im.convert("RGBA").resize((48, 48), Image.Resampling.BILINEAR)
                        arr = np.asarray(rgba, dtype=np.float32)
                        has_alpha = im.mode in ("RGBA", "LA", "PA") or ("transparency" in im.info)
                        alpha_frac = float((arr[..., 3] < 240).mean()) if has_alpha else 0.0
                        lum_p = (0.2126 * arr[..., 0] + 0.7152 * arr[..., 1] + 0.0722 * arr[..., 2])
                        pic_grad = float(0.5 * (np.abs(np.diff(lum_p, axis=1))[:-1, :].mean() + np.abs(np.diff(lum_p, axis=0))[:, :-1].mean()))
                except Exception:
                    alpha_frac = 1.0
            if pic_grad >= 3.5:
                content_pic_boxes.append((z_pic, pbx))
            nv_pr = pel.find(f".//{{{P_NS}}}cNvPr")
            p_name = (nv_pr.get("name") if nv_pr is not None else "") or posixpath.basename(mp)
            pic_records.append((z_pic, pel, pbx, alpha_frac, pic_grad, p_name))

            if alpha_frac < 0.25:
                for z_txt, _tel, tbx, ttxt in text_shapes:
                    if z_txt in occluded_text_z or z_pic <= z_txt or min(tbx[2], tbx[3]) < 14.0:
                        continue
                    t_area = max(1.0, tbx[2] * tbx[3])
                    ov_ratio = _rect_inter_area(pbx, tbx) / t_area
                    len_nonws = len(re.sub(r"\s+", "", ttxt))
                    min_ov = 0.22 if (pic_grad >= 3.5 and len_nonws >= 10) else 0.30
                    if ov_ratio >= min_ov:
                        occluded_text_z.add(z_txt)
                        risks.append({
                            "slide": s_no,
                            "type": "picture_occludes_text",
                            "overlap_ratio": round(ov_ratio, 3),
                            "text": ttxt[:28],
                            "picture": p_name,
                            "box_pt": [round(v, 1) for v in pbx],
                            "detail": (
                                f"第 {s_no} 页上层不透明图片 ({p_name}) 遮盖了下层文本「{ttxt[:18]}」"
                                f" ({ov_ratio * 100:.0f}% 面积被遮挡)"
                            ),
                        })

        for z_txt, _tel, tbx, ttxt in text_shapes:
            if z_txt in occluded_text_z or min(tbx[2], tbx[3]) < 14.0 or len(re.sub(r"\s+", "", ttxt)) < 10:
                continue
            fg_over_pics = [
                (pbx, p_name)
                for z_pic, _pel, pbx, alpha_frac, _pgrad, p_name in pic_records
                if z_pic > z_txt and alpha_frac < 0.25 and _rect_inter_area(pbx, tbx) > 100.0
            ]
            if len(fg_over_pics) >= 2:
                t_area = max(1.0, tbx[2] * tbx[3])
                sum_inter = min(1.0, sum(_rect_inter_area(pbx, tbx) for pbx, _ in fg_over_pics) / t_area)
                if sum_inter >= 0.25:
                    occluded_text_z.add(z_txt)
                    p_names = ", ".join(nm for _, nm in fg_over_pics[:3])
                    risks.append({
                        "slide": s_no,
                        "type": "picture_occludes_text",
                        "overlap_ratio": round(sum_inter, 3),
                        "text": ttxt[:28],
                        "picture": p_names,
                        "box_pt": [round(v, 1) for v in tbx],
                        "detail": (
                            f"第 {s_no} 页多张上层图片 ({p_names}) 联合压盖正文「{ttxt[:18]}」"
                            f" ({sum_inter * 100:.0f}% 面积被遮挡)"
                        ),
                    })

        if bg_lum >= 0.70:
            for z_pic, _pel, pbx, alpha_frac, pic_grad, p_name in pic_records:
                p_area = pbx[2] * pbx[3]
                if not (1500.0 <= p_area < 0.58 * slide_area and pbx[2] < 0.88 * sw_pt and pic_grad >= 3.5 and alpha_frac < 0.50):
                    continue
                for z_txt, tel, tbx, ttxt in text_shapes:
                    if z_txt in occluded_text_z or z_pic >= z_txt or min(tbx[2], tbx[3]) < 14.0:
                        continue
                    if len(re.sub(r"\s+", "", ttxt)) < 10:
                        continue
                    own_fill_t = _resolve_sp_fill(tel, scheme, rm_s, zmap)
                    if own_fill_t is not None and own_fill_t[1] >= 0.25:
                        continue
                    t_area = max(1.0, tbx[2] * tbx[3])
                    inter_pt2 = _rect_inter_area(pbx, tbx)
                    ov_ratio = inter_pt2 / t_area
                    if ov_ratio < 0.22:
                        continue
                    shielded = False
                    for z_sp_m, sel_m, sbx_m in empty_sp_shapes:
                        if z_pic < z_sp_m < z_txt and _rect_inter_area(sbx_m, tbx) >= 0.60 * inter_pt2:
                            mf = _resolve_sp_fill(sel_m, scheme, rm_s, zmap)
                            if mf is not None and mf[1] >= 0.70:
                                shielded = True
                                break
                    if not shielded:
                        occluded_text_z.add(z_txt)
                        risks.append({
                            "slide": s_no,
                            "type": "picture_occludes_text",
                            "overlap_ratio": round(ov_ratio, 3),
                            "text": ttxt[:28],
                            "picture": p_name,
                            "box_pt": [round(v, 1) for v in pbx],
                            "detail": (
                                f"第 {s_no} 页高纹理图片 ({p_name}, grad={pic_grad:.1f}) 与无底色正文框「{ttxt[:18]}」"
                                f" 严重叠压 ({ov_ratio * 100:.0f}% 重叠)"
                            ),
                        })

        # (b) orphan_empty_frame on dark slides
        if bg_lum <= 0.32:
            def _has_interior_content(cand_box: tuple[float, float, float, float], cand_z: int) -> bool:
                c_area = max(1.0, cand_box[2] * cand_box[3])
                for _zt, _te, tbx, _tt in text_shapes:
                    t_area = max(1.0, tbx[2] * tbx[3])
                    tcx, tcy = tbx[0] + tbx[2] * 0.5, tbx[1] + tbx[3] * 0.5
                    if (cand_box[0] <= tcx <= cand_box[0] + cand_box[2] and cand_box[1] <= tcy <= cand_box[1] + cand_box[3]) or (
                        _rect_inter_area(cand_box, tbx) >= 0.15 * min(c_area, t_area)
                    ):
                        return True
                for gbx in graphic_boxes:
                    if _rect_inter_area(cand_box, gbx) >= 0.20 * min(c_area, max(1.0, gbx[2] * gbx[3])):
                        return True
                for zp_c, cpbx in content_pic_boxes:
                    if zp_c != cand_z and _rect_inter_area(cand_box, cpbx) >= 0.25 * c_area:
                        return True
                return False

            for z_pic, pel, pbx in pic_shapes:
                p_area = pbx[2] * pbx[3]
                if not (4000.0 <= p_area < 0.35 * slide_area):
                    continue
                if _has_interior_content(pbx, z_pic):
                    continue
                blip = pel.find(f".//{{{A_NS}}}blip")
                if blip is None:
                    continue
                amf = blip.find(f"{{{A_NS}}}alphaModFix")
                if amf is not None and (amf.get("amt") or "").isdigit() and int(amf.get("amt", "100000")) < 75000:
                    continue
                mp = rm_s.get(blip.get(f"{{{R_NS}}}embed", ""), "")
                svg_el = blip.find(f".//{{{_ASVG_NS}}}svgBlip")
                svg_mp = rm_s.get(svg_el.get(f"{{{R_NS}}}embed", ""), "") if svg_el is not None else ""

                mean_lum: float | None = None
                igrad: float = 99.0
                if mp and mp in zmap:
                    try:
                        with Image.open(io.BytesIO(zmap[mp])) as im:
                            rgba = im.convert("RGBA").resize((48, 48), Image.Resampling.BILINEAR)
                            arr = np.asarray(rgba, dtype=np.float32)
                            in_a = arr[6:-6, 6:-6, 3] / 255.0
                            if float(in_a.mean()) >= 0.72:
                                lum_arr = (0.2126 * arr[..., 0] + 0.7152 * arr[..., 1] + 0.0722 * arr[..., 2]) / 255.0
                                in_l = lum_arr[6:-6, 6:-6]
                                mean_lum = float(in_l.mean())
                                in_255 = in_l * 255.0
                                igrad = float(
                                    0.5
                                    * (
                                        np.abs(np.diff(in_255, axis=1))[:-1, :].mean()
                                        + np.abs(np.diff(in_255, axis=0))[:, :-1].mean()
                                    )
                                )
                    except Exception:
                        mean_lum = None
                if (mean_lum is None or mean_lum < 0.82) and svg_mp and svg_mp in zmap:
                    svg_lum = _inspect_svg_flat_white(zmap[svg_mp])
                    if svg_lum is not None:
                        mean_lum = svg_lum
                        igrad = 0.0

                if mean_lum is not None and mean_lum >= 0.82 and igrad < 2.0:
                    risks.append({
                        "slide": s_no,
                        "type": "orphan_empty_frame",
                        "box_pt": [round(v, 1) for v in pbx],
                        "mean_lum": round(mean_lum, 3),
                        "interior_grad": round(igrad, 2),
                        "detail": (
                            f"第 {s_no} 页深色背景 (lum={bg_lum:.2f}) 上残留空白高亮白框/底板 "
                            f"(area={p_area:.0f}pt2, lum={mean_lum:.2f})"
                        ),
                    })

            for z_sp, sel, sbx in empty_sp_shapes:
                s_area = sbx[2] * sbx[3]
                if not (4000.0 <= s_area < 0.35 * slide_area):
                    continue
                if _has_interior_content(sbx, z_sp):
                    continue
                sp_fill = _resolve_sp_fill(sel, scheme, rm_s, zmap)
                if sp_fill is not None and sp_fill[1] >= 0.72:
                    comp_hex = composite_over_hex(sp_fill[0], eff_slide_bg, sp_fill[1])
                    s_lum = _hex_luminance(comp_hex)
                    if s_lum >= 0.82 and sp_fill[2] < 2.0:
                        risks.append({
                            "slide": s_no,
                            "type": "orphan_empty_frame",
                            "box_pt": [round(v, 1) for v in sbx],
                            "mean_lum": round(s_lum, 3),
                            "interior_grad": round(sp_fill[2], 2),
                            "detail": (
                                f"第 {s_no} 页深色背景 (lum={bg_lum:.2f}) 上存在空白高亮浅色框 "
                                f"(area={s_area:.0f}pt2, lum={s_lum:.2f})"
                            ),
                        })

        # (c) True local background contrast: invisible_large_text (< 1.45:1, sz >= 18pt) & faint_low_contrast_text (< 1.85:1)
        has_chart_or_tbl_sl = bool(table_frames) or chart_count > 0
        sc_hint_sl = scene_map.get(s_no, "")
        is_toc_cand_sl = (
            1 < s_no < total_slides
            and (
                sc_hint_sl == "toc"
                or (
                    not has_chart_or_tbl_sl
                    and any(_TOC_BANNER_RE.match(re.sub(r"\s+", "", t)) for _, _, _, t in text_shapes)
                )
            )
        )

        evaluated_sp_runs: list[
            tuple[tuple[float, float, float, float], tuple[float, float, float, float], str, float, str, str, float]
        ] = []
        has_active_high_contrast_toc_item = False
        for idx_l, (is_sl, ln, el, bx, rm_c) in enumerate(all_layers):
            if not is_sl or ln != "sp":
                continue
            if bx[2] <= 2.0 or bx[3] <= 2.0 or bx[0] >= sw_pt - 2.0 or bx[1] >= sh_pt - 2.0:
                continue
            txt_all = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
            if not txt_all:
                continue

            # Estimate shape font size for glyph span alignment
            raw_szs = [
                int(r.get("sz", "0")) / 100.0
                for r in el.findall(f".//{{{A_NS}}}rPr")
                if (r.get("sz") or "").isdigit() and int(r.get("sz", "0")) > 0
            ]
            est_shape_pt = max(raw_szs) if raw_szs else 16.0
            glyph_bx = _compute_aligned_glyph_box(el, bx, txt_all, est_shape_pt)
            glyph_bgs = _sample_glyph_local_bgs(
                idx_l,
                el,
                bx,
                rm_c,
                txt_all,
                est_shape_pt,
                stage_bg,
                all_layers,
                scheme,
                zmap,
                thumb_cache=thumb_cache,
            )
            sorted_bgs = sorted(glyph_bgs, key=_hex_luminance)
            med_local_bg = sorted_bgs[len(sorted_bgs) // 2]

            best_low_run: tuple[str, float, str, str, float] | None = None
            shape_has_high_cr = False
            for p_el in el.findall(f".//{{{A_NS}}}p"):
                for r_el in p_el:
                    if r_el.tag.split("}")[-1] not in ("r", "fld"):
                        continue
                    rt_txt = "".join(t.text or "" for t in r_el.findall(f"{{{A_NS}}}t")).strip()
                    if not rt_txt:
                        continue
                    pt, fc, aux_hex = _resolve_text_run_style(r_el, p_el, el, rt_l, rt_m, scheme)
                    if pt < 11.0 or fc is None:
                        continue
                    crs: list[float] = []
                    for bg_i in glyph_bgs:
                        fg_i = composite_over_hex(fc[0], bg_i, fc[1])
                        cr_i = wcag_contrast(fg_i, bg_i)
                        if aux_hex is not None:
                            cr_i = max(cr_i, wcag_contrast(aux_hex, bg_i))
                        crs.append(cr_i)
                    crs.sort()
                    med_cr = crs[len(crs) // 2]
                    fg_med = composite_over_hex(fc[0], med_local_bg, fc[1])
                    if med_cr >= 3.5:
                        shape_has_high_cr = True
                    elif med_cr < 1.85:
                        if best_low_run is None or med_cr < best_low_run[4] or (pt >= 18.0 and best_low_run[1] < 18.0):
                            best_low_run = (rt_txt, pt, fg_med, med_local_bg, med_cr)

            if is_toc_cand_sl and shape_has_high_cr and bx[1] >= 80.0 and not _TOC_BANNER_RE.match(re.sub(r"\s+", "", txt_all)):
                has_active_high_contrast_toc_item = True
            if best_low_run is not None:
                evaluated_sp_runs.append((bx, glyph_bx, *best_low_run))

        for bx_r, gbx_r, rt_txt, pt, fg_hex, local_bg, cr in evaluated_sp_runs:
            rendered_chk = _verify_rendered_text_contrast(
                render_dir,
                s_no,
                bx_r,
                (sw_pt, sh_pt),
                fg_hex,
                glyph_box_pt=gbx_r,
            )
            if rendered_chk is not None and float(rendered_chk.get("rendered_wcag", 0.0)) >= 2.8:
                continue

            fg_lum = _hex_luminance(fg_hex)
            loc_bg_lum = _hex_luminance(local_bg)
            is_dimmed_partial_toc_item = (
                is_toc_cand_sl
                and has_active_high_contrast_toc_item
                and bx_r[1] >= 90.0
                and cr >= 1.25
                and loc_bg_lum >= 0.72
                and fg_lum >= 0.76
            )
            if pt >= 18.0 and cr < 1.45 and not is_dimmed_partial_toc_item:
                risks.append({
                    "slide": s_no,
                    "type": "invisible_large_text",
                    "text": rt_txt[:28],
                    "font_pt": round(pt, 1),
                    "fg_hex": fg_hex,
                    "bg_hex": local_bg,
                    "box_pt": [round(v, 1) for v in bx_r],
                    "glyph_box_pt": [round(v, 1) for v in gbx_r],
                    "contrast_ratio": round(cr, 2),
                    "detail": (
                        f"第 {s_no} 页主标题/大字「{rt_txt[:18]}」({pt:.0f}pt) 在局部背景上近乎隐身 "
                        f"(#{fg_hex} on #{local_bg}, 对比度 {cr:.2f}:1 < 1.45:1)"
                    ),
                })
            if loc_bg_lum >= 0.72 and fg_lum >= 0.76 and cr < 1.85:
                risks.append({
                    "slide": s_no,
                    "type": "faint_low_contrast_text",
                    "text": rt_txt[:28],
                    "fg_hex": fg_hex,
                    "bg_hex": local_bg,
                    "box_pt": [round(v, 1) for v in bx_r],
                    "glyph_box_pt": [round(v, 1) for v in gbx_r],
                    "contrast_ratio": round(cr, 2),
                    "detail": (
                        f"第 {s_no} 页浅色背景上文字「{rt_txt[:18]}」灰字过浅 "
                        f"(#{fg_hex}, 对比度 {cr:.2f}:1 < 1.85:1)"
                    ),
                })
            elif loc_bg_lum <= 0.32 and fg_lum <= 0.28 and 1.45 <= cr < 1.85:
                risks.append({
                    "slide": s_no,
                    "type": "faint_low_contrast_text",
                    "text": rt_txt[:28],
                    "fg_hex": fg_hex,
                    "bg_hex": local_bg,
                    "box_pt": [round(v, 1) for v in bx_r],
                    "glyph_box_pt": [round(v, 1) for v in gbx_r],
                    "contrast_ratio": round(cr, 2),
                    "detail": (
                        f"第 {s_no} 页暗色背景上深色文字「{rt_txt[:18]}」难以辨认 "
                        f"(#{fg_hex} on #{local_bg}, 对比度 {cr:.2f}:1 < 1.85:1)"
                    ),
                })

        # (c2) High-saturation dead color placeholder blocks (#00B0F0 / #FFC000) & crushed / 37-col Gantt tables
        for _z_sp, sel, sbx in empty_sp_shapes:
            s_area = sbx[2] * sbx[3]
            if not (4800.0 <= s_area < 0.62 * slide_area and min(sbx[2], sbx[3]) >= 45.0 and sbx[2] < 0.80 * sw_pt):
                continue
            if sbx[0] <= 15.0 and 70.0 <= sbx[2] <= 175.0 and sbx[3] >= 0.62 * sh_pt:
                continue
            if sel.find(f"{{{P_NS}}}spPr/{{{A_NS}}}solidFill") is None:
                continue
            prst_el = sel.find(f"{{{P_NS}}}spPr/{{{A_NS}}}prstGeom")
            prst_val = (prst_el.get("prst") or "rect") if prst_el is not None else ""
            if prst_el is not None and prst_val not in ("rect", "roundRect", "snip1Rect", "snip2SameRect", "round1Rect", "round2SameRect"):
                continue
            if prst_el is None:
                if len(sel.findall(f".//{{{A_NS}}}cubicBezTo")) > 0 or len(sel.findall(f".//{{{A_NS}}}moveTo")) > 2:
                    continue
            sp_f = _resolve_sp_fill(sel, scheme, rm_s, zmap)
            if sp_f is None or sp_f[1] < 0.78:
                continue
            comp_hx = composite_over_hex(sp_f[0], eff_slide_bg, sp_f[1])
            rv = int(comp_hx[0:2], 16) / 255.0
            gv = int(comp_hx[2:4], 16) / 255.0
            bv = int(comp_hx[4:6], 16) / 255.0
            _h_hsv, s_hsv, v_hsv = colorsys.rgb_to_hsv(rv, gv, bv)
            if s_hsv < 0.65 or v_hsv < 0.72:
                continue
            carries_foreground = False
            for _zt, _te, tbx, _tt in text_shapes:
                tcx, tcy = tbx[0] + tbx[2] * 0.5, tbx[1] + tbx[3] * 0.5
                if (sbx[0] <= tcx <= sbx[0] + sbx[2] and sbx[1] <= tcy <= sbx[1] + sbx[3]) or (
                    _rect_inter_area(sbx, tbx) >= 0.10 * min(s_area, max(1.0, tbx[2] * tbx[3]))
                ):
                    carries_foreground = True
                    break
            if carries_foreground:
                continue
            for _zp, _pe, pbx in pic_shapes:
                if (pbx[2] * pbx[3]) >= 400.0 and _rect_inter_area(sbx, pbx) >= 0.12 * min(s_area, max(1.0, pbx[2] * pbx[3])):
                    carries_foreground = True
                    break
            if carries_foreground:
                continue
            for gbx in graphic_boxes:
                if _rect_inter_area(sbx, gbx) >= 0.12 * min(s_area, max(1.0, gbx[2] * gbx[3])):
                    carries_foreground = True
                    break
            if not carries_foreground:
                risks.append({
                    "slide": s_no,
                    "type": "dead_color_block",
                    "fill_hex": comp_hx,
                    "saturation": round(s_hsv, 2),
                    "area_pt2": round(s_area, 0),
                    "box_pt": [round(v, 1) for v in sbx],
                    "detail": (
                        f"第 {s_no} 页残留大面积高饱和纯色死块 (#{comp_hx}, sat={s_hsv:.2f}, area={s_area:.0f}pt2)"
                    ),
                })

        for gf_el, gf_bx in table_frames:
            tbl = gf_el.find(f".//{{{A_NS}}}tbl")
            if tbl is None:
                continue
            grid_cols = tbl.findall(f"{{{A_NS}}}tblGrid/{{{A_NS}}}gridCol")
            raw_ws = [
                max(0.0, int(gc.get("w", "0")) / 12700.0) if (gc.get("w") or "").lstrip("-").isdigit() else 0.0
                for gc in grid_cols
            ]
            rows = tbl.findall(f"{{{A_NS}}}tr")
            n_cols = len(raw_ws) if raw_ws else max((len(tr.findall(f"{{{A_NS}}}tc")) for tr in rows), default=0)
            if n_cols <= 0:
                continue
            if raw_ws:
                sum_raw = sum(raw_ws)
                scale_w = (gf_bx[2] / sum_raw) if (sum_raw > 1.0 and gf_bx[2] > 10.0) else 1.0
                col_ws = [w_c * scale_w for w_c in raw_ws]
            else:
                col_ws = [gf_bx[2] / float(n_cols)] * n_cols

            col_has_text = [False] * n_cols
            crushed_cells: list[tuple[int, float, str]] = []
            for tr in rows:
                tcs = tr.findall(f"{{{A_NS}}}tc")
                has_hm_sibs = any(tc.get("hMerge") in ("1", "true") for tc in tcs) or len(tcs) == n_cols
                c_pos = 0
                for tc in tcs:
                    if c_pos >= n_cols:
                        break
                    gs_s = tc.get("gridSpan") or "1"
                    g_span = max(1, int(gs_s)) if gs_s.isdigit() else 1
                    is_hm = tc.get("hMerge") in ("1", "true")
                    is_vm = tc.get("vMerge") in ("1", "true")
                    c_txt = re.sub(r"\s+", "", "".join(t.text or "" for t in tc.findall(f".//{{{A_NS}}}t")))
                    if not is_hm and not is_vm and c_txt:
                        for k_c in range(c_pos, min(n_cols, c_pos + g_span)):
                            col_has_text[k_c] = True
                        eff_w = sum(col_ws[c_pos : min(n_cols, c_pos + g_span)])
                        if eff_w < 28.0 and len(c_txt) >= 3:
                            crushed_cells.append((c_pos + 1, round(eff_w, 1), c_txt[:12]))
                    c_pos += 1 if has_hm_sibs else g_span

            right_empty = sum(1 for c in range(max(1, n_cols // 4), n_cols) if not col_has_text[c])
            tail_half_empty = n_cols > 12 and all(not col_has_text[c] for c in range(n_cols - (n_cols // 2), n_cols))
            is_gantt_misuse = n_cols > 12 and (tail_half_empty or (right_empty / float(n_cols)) >= 0.50)
            if crushed_cells or is_gantt_misuse:
                if is_gantt_misuse:
                    filled_cnt = sum(1 for v in col_has_text if v)
                    det_tbl = f"第 {s_no} 页表格总列数达 {n_cols} 列（仅 {filled_cnt} 列有数据，右侧超 50% 列为空，疑似误用甘特宽表）"
                else:
                    c_no, c_w, c_sample = crushed_cells[0]
                    det_tbl = f"第 {s_no} 页表格第 {c_no} 列宽仅 {c_w:.1f}pt (<28pt)，将文本「{c_sample}」压成竖条"
                risks.append({
                    "slide": s_no,
                    "type": "crushed_or_gantt_table",
                    "total_cols": n_cols,
                    "filled_cols": sum(1 for v in col_has_text if v),
                    "crushed_count": len(crushed_cells),
                    "detail": det_tbl,
                })

        # (d) Fake section_divider, diagram-as-TOC, divider numbering & inner-slide chapter progression
        sc_hint = scene_map.get(s_no, "")
        mid_pic_cnt = sum(
            1
            for _zp, _pe, pbx in pic_shapes
            if 1200.0 <= (pbx[2] * pbx[3]) < 0.58 * slide_area
            and pbx[2] < 0.88 * sw_pt
            and (0.14 * sh_pt <= (pbx[1] + pbx[3] * 0.5) <= 0.90 * sh_pt)
        )
        body_card_sp_cnt = sum(
            1
            for _zs, sel_c, sbx_c in empty_sp_shapes
            if 2400.0 <= (sbx_c[2] * sbx_c[3]) <= 0.28 * slide_area
            and min(sbx_c[2], sbx_c[3]) >= 28.0
            and _resolve_sp_fill(sel_c, scheme, rm_s, zmap) is not None
        )
        if sc_hint == "section_divider" and not is_custom_tpl:
            is_dense_div = bool(
                table_frames
                or chart_count > 0
                or mid_pic_cnt >= 3
                or len(text_shapes) > 6
                or (len(text_shapes) + mid_pic_cnt + body_card_sp_cnt) >= 9
            )
            if is_dense_div:
                dense_divider_slides.append(s_no)
            if table_frames or chart_count > 0 or mid_pic_cnt >= 3 or len(text_shapes) > 6:
                reasons_fd: list[str] = []
                if table_frames:
                    reasons_fd.append(f"表格={len(table_frames)}")
                if chart_count > 0:
                    reasons_fd.append(f"图表={chart_count}")
                if mid_pic_cnt >= 3:
                    reasons_fd.append(f"中区图片={mid_pic_cnt}")
                if len(text_shapes) > 6:
                    reasons_fd.append(f"文本槽={len(text_shapes)}>6")
                risks.append({
                    "slide": s_no,
                    "type": "fake_section_divider",
                    "visible_slots": len(text_shapes),
                    "detail": f"第 {s_no} 页标注为 section_divider，实为高密度内容页 ({', '.join(reasons_fd)})",
                })
            div_ch = _extract_divider_chapter_num(text_shapes, sh_pt, sw_pt)
            if div_ch is not None:
                divider_records.append((s_no, div_ch))
            divider_title_cands[s_no] = _extract_divider_title_candidates(text_shapes, sh_pt, sw_pt)

        is_toc_target = (sc_hint == "toc") or (
            not scene_map
            and s_no == 2
            and total_slides >= 4
            and (
                any(_TOC_BANNER_RE.match(re.sub(r"\s+", "", t)) or ("目录" in t) for _, _, _, t in text_shapes)
                or len([t for _, _, bx_t, t in text_shapes if bx_t[1] < sh_pt - 48.0 and re.match(r"^0?[1-9](?:\b|\s|[.|、:：-])", t.strip())]) >= 3
            )
        )
        if is_toc_target and not is_custom_tpl:
            has_explicit_toc_banner = any(
                _TOC_BANNER_RE.match(re.sub(r"\s+", "", t)) or ("目录" in t) or ("CATALOG" in t.upper()) or ("CONTENTS" in t.upper())
                for _, _, _, t in text_shapes
            )
            eff_diag_connectors = (
                arrow_or_routed_connector_count
                if (s_no in (2, 3) and has_explicit_toc_banner)
                else connector_or_arrow_count
            )
            if table_frames or chart_count > 0 or (compact_node_count >= 10 and eff_diag_connectors >= 4):
                risks.append({
                    "slide": s_no,
                    "type": "diagram_or_data_as_toc",
                    "compact_nodes": compact_node_count,
                    "connectors": connector_or_arrow_count,
                    "tables": len(table_frames),
                    "charts": chart_count,
                    "detail": (
                        f"第 {s_no} 页目录页误用流程图或数据表版式 "
                        f"(节点框={compact_node_count}, 连接线/箭头={connector_or_arrow_count}, 表格={len(table_frames)}, 图表={chart_count})"
                    ),
                })

        if 1 <= s_no <= total_slides:
            has_chart_or_tbl = bool(table_frames) or chart_count > 0
            is_non_toc_scene = bool(sc_hint and sc_hint != "toc")
            is_toc_like = (
                sc_hint == "toc"
                or (
                    not is_non_toc_scene
                    and toc_detected_slide is None
                    and 1 < s_no <= 3
                    and not has_chart_or_tbl
                    and any(_TOC_BANNER_RE.match(re.sub(r"\s+", "", t)) for _, _, _, t in text_shapes)
                )
            )
            standalone_chapter_badges = [
                int(m_b.group(1))
                for _, el_b, bx_b, t_b in text_shapes
                if (m_b := re.fullmatch(r"0?([1-9])", t_b.strip())) is not None
                and bx_b[1] < sh_pt - 48.0
                and not _is_slide_number_shape(el_b, bx_b, sw_pt, sh_pt)
            ]
            if is_toc_like or (
                not is_non_toc_scene
                and toc_detected_slide is None
                and 1 < s_no <= 3
                and not has_chart_or_tbl
                and len(set(standalone_chapter_badges)) >= 3
                and len(text_shapes) <= 14
            ):
                if toc_detected_slide is None:
                    toc_detected_slide = s_no
                if not has_chart_or_tbl and not (compact_node_count >= 10 and connector_or_arrow_count >= 4):
                    toc_entries = _extract_toc_structured_entries(text_shapes, sh_pt, sw_pt)
                    for te in toc_entries:
                        toc_chapters.add(int(te["num"]))
                    if len(toc_entries) >= 2:
                        row_sorted = sorted(toc_entries, key=lambda item: (round(float(item["cy"]) / 34.0), float(item["cx"])))
                        col_sorted = sorted(
                            toc_entries,
                            key=lambda item: (0 if float(item["cx"]) < sw_pt * 0.48 else 1, float(item["cy"]), float(item["cx"])),
                        )
                        row_nums = [int(item["num"]) for item in row_sorted]
                        col_nums = [int(item["num"]) for item in col_sorted]
                        expected_toc = list(range(1, len(toc_entries) + 1))
                        if not is_custom_tpl and row_nums != expected_toc and col_nums != expected_toc:
                            seq_disp = " -> ".join(f"{n:02d}" for n in row_nums)
                            risks.append({
                                "slide": s_no,
                                "type": "non_monotonic_toc_numbers",
                                "sequence": row_nums,
                                "detail": f"第 {s_no} 页目录章节序号跳号、重复或乱序 ({seq_disp})",
                            })
                        chosen_entries = (
                            col_sorted
                            if col_nums == expected_toc
                            else (row_sorted if row_nums == expected_toc else sorted(toc_entries, key=lambda x: (int(x["num"]), float(x["cy"]), float(x["cx"]))))
                        )
                        if not toc_ordered_titles:
                            toc_ordered_titles = [
                                str(item["title"]).strip()
                                for item in chosen_entries
                                if len(re.sub(r"\s+", "", str(item["title"] or ""))) >= 2
                            ]
                else:
                    for _, el_t, bx_t, t_t in text_shapes:
                        if bx_t[1] >= sh_pt - 48.0 or _is_slide_number_shape(el_t, bx_t, sw_pt, sh_pt):
                            continue
                        st = t_t.strip()
                        m_num = re.match(
                            r"^(?:0?([1-9])(?:\b|\s|[.|、:：-])|(?:Ch(?:apter)?|Part)\s*0?([1-9])\b|第([一二三四五六七八九1-9])[章部节篇]|([一二三四五六七八九])[、.\s])",
                            st,
                            re.IGNORECASE,
                        )
                        if m_num:
                            raw_ch = m_num.group(1) or m_num.group(2) or m_num.group(3) or m_num.group(4)
                            ch_v = _parse_chapter_token(raw_ch)
                            if ch_v > 0:
                                toc_chapters.add(ch_v)
                continue

            if s_no in (1, total_slides) or sc_hint == "section_divider":
                continue

            top_cands = sorted(
                [
                    (round(bx_h[1] / 14.0), bx_h[0], bx_h, t_h.strip())
                    for _, _, bx_h, t_h in text_shapes
                    if bx_h[1] < 85.0 and bx_h[0] < sw_pt * 0.55 and bx_h[1] < sh_pt - 48.0
                ],
                key=lambda item: (item[0], item[1]),
            )
            top_single_digits = {
                int(m_d.group(1))
                for _, _, _, st_d in top_cands
                if (m_d := re.fullmatch(r"0?([1-9])", st_d)) is not None
            }
            for _yb, _xb, _bxh, st in top_cands:
                m_sub = re.match(r"^([1-9])\.([1-9])(?:\b|\s|(?=[一-龥A-Za-z]))", st)
                if m_sub:
                    sec_records.append((s_no, (int(m_sub.group(1)), int(m_sub.group(2))), True, st[:24]))
                    break
                m_ch = re.match(r"^0?([1-9])(?:(?:\s+|、|\.\s*(?!\d)|[|｜:：-])\s*(?=\S)|$)", st)
                if m_ch:
                    if re.fullmatch(r"0?[1-9]", st) and len(top_single_digits) >= 3:
                        continue
                    sec_records.append((s_no, (int(m_ch.group(1)), 0), False, st[:24]))
                    break

    if len(dense_divider_slides) >= 2 and not is_custom_tpl:
        risks.append({
            "slide": dense_divider_slides[0],
            "slides": list(dense_divider_slides),
            "type": "cloned_dense_section_divider",
            "detail": f"多张章节过渡页 {dense_divider_slides} 重复使用高密度内容卡片版式 (>=7 个可见槽位/组件)",
        })

    # Evaluate divider_number_disorder & non_monotonic_divider_numbers across section_divider slides
    divider_disorder_flagged = False
    if len(divider_records) >= 2:
        nums_div = [d_n for _, d_n in divider_records]
        first_div_s = divider_records[0][0]
        eff_toc_s = next((s_k for s_k, sc_v in sorted(scene_map.items()) if sc_v == "toc"), toc_detected_slide or 2)
        has_ch1_before_first = (
            any(s_c < first_div_s and t_c[0] < divider_records[0][1] for s_c, t_c, _, _ in sec_records)
            or (nums_div[0] == 2 and first_div_s > eff_toc_s + 1)
        )
        bad_div_seq = (nums_div[0] > 1 and not has_ch1_before_first) or any(
            nums_div[i] <= nums_div[i - 1] or (nums_div[i] - nums_div[i - 1]) > 1
            for i in range(1, len(nums_div))
        )
        if bad_div_seq:
            seq_str = " -> ".join(str(n) for n in nums_div)
            div_slide_list = [s_d for s_d, _ in divider_records]
            risks.append({
                "slide": divider_records[0][0],
                "slides": div_slide_list,
                "type": "divider_number_disorder",
                "sequence": nums_div,
                "detail": f"章节过渡页大数字编号跳号或乱序 ({seq_str})",
            })
            if not is_custom_tpl:
                risks.append({
                    "slide": divider_records[0][0],
                    "slides": div_slide_list,
                    "type": "non_monotonic_divider_numbers",
                    "sequence": nums_div,
                    "detail": f"章节过渡页序号非单调递增或重复克隆 ({seq_str})",
                })
            divider_disorder_flagged = True

    if not divider_disorder_flagged and divider_records and sec_records:
        for s_div, d_ch in divider_records:
            next_cont = next(((s_c, t_c, sub_c) for s_c, t_c, sub_c, _ in sec_records if s_c > s_div), None)
            if next_cont is not None and d_ch > next_cont[1][0]:
                nxt_lbl = f"{next_cont[1][0]}.{next_cont[1][1]}" if next_cont[2] else str(next_cont[1][0])
                risks.append({
                    "slide": s_div,
                    "type": "divider_number_disorder",
                    "detail": f"第 {s_div} 页过渡页编号 {d_ch} 出现在第 {next_cont[0]} 页章节 {nxt_lbl} 之前",
                })
                if not is_custom_tpl:
                    risks.append({
                        "slide": s_div,
                        "type": "non_monotonic_divider_numbers",
                        "detail": f"第 {s_div} 页过渡页编号 {d_ch} 与后续正文章节 {nxt_lbl} 倒序冲突",
                    })
                break

    # Evaluate Page-Logic & Section-Divider completeness (missing dividers, TOC-divider count & order mismatch, trailing/empty dividers)
    explicit_divider_slides = sorted(
        {s_k for s_k, sc_v in scene_map.items() if sc_v == "section_divider" and 1 <= s_k <= total_slides}
        | {s_d for s_d, _ in divider_records}
    )
    toc_slide_no = next((s_k for s_k, sc_v in sorted(scene_map.items()) if sc_v == "toc"), toc_detected_slide or (2 if toc_chapters else None))

    if explicit_divider_slides and not is_custom_tpl:
        # 1) Consecutive section_divider (`empty_section_divider`) vs trailing section_divider (`orphan_trailing_divider`)
        for idx_ed, s_ed in enumerate(explicit_divider_slides):
            nxt_ed = explicit_divider_slides[idx_ed + 1] if (idx_ed + 1) < len(explicit_divider_slides) else None
            if nxt_ed is not None:
                content_between = [
                    sx
                    for sx in range(s_ed + 1, nxt_ed)
                    if scene_map.get(sx, "") not in ("cover", "toc", "section_divider", "closing")
                ]
                if not content_between:
                    risks.append({
                        "slide": s_ed,
                        "type": "empty_section_divider",
                        "detail": f"第 {s_ed} 页与第 {nxt_ed} 页连续出现章节过渡页，中间无任何正文支撑页",
                    })
            else:
                content_after = [
                    sx
                    for sx in range(s_ed + 1, total_slides + 1)
                    if sx != total_slides and scene_map.get(sx, "") not in ("cover", "toc", "section_divider", "closing")
                ]
                if total_slides >= 4 and not content_after:
                    risks.append({
                        "slide": s_ed,
                        "type": "orphan_trailing_divider",
                        "detail": f"第 {s_ed} 页末尾章节过渡页后直接到达封底或片尾，该章缺少正文内容页",
                    })

        # 2) TOC chapter count vs section_divider count mismatch
        k_toc = max(len(toc_chapters), len(toc_ordered_titles))
        m_div = len(explicit_divider_slides)
        eff_toc_pos = int(toc_slide_no or 2)
        first_div_num = divider_records[0][1] if divider_records else 1
        allow_implicit_ch1 = (
            k_toc == m_div + 1
            and explicit_divider_slides[0] > eff_toc_pos + 1
            and first_div_num == 2
        )
        if len(toc_chapters) >= 2 and m_div != len(toc_chapters) and not allow_implicit_ch1:
            risks.append({
                "slide": int(toc_slide_no or explicit_divider_slides[0]),
                "type": "toc_divider_count_mismatch",
                "toc_count": len(toc_chapters),
                "divider_count": m_div,
                "detail": (
                    f"目录页规划了 {len(toc_chapters)} 个章节 ({sorted(toc_chapters)})，"
                    f"但全片实际仅有 {m_div} 张章节过渡页 (页码 {explicit_divider_slides})，存在丢失过渡页或章节结构不匹配"
                ),
            })

        # 2b) TOC <-> Section Divider chapter title order correspondence audit (`toc_divider_order_mismatch`)
        if not is_custom_tpl and len(toc_ordered_titles) >= 2 and len(explicit_divider_slides) >= 2:
            # Exclude fixed deck header strings that repeat identically across all divider slides
            cand_counts: dict[str, int] = {}
            for s_d in explicit_divider_slides:
                seen_on_s = {c_txt for _, _, c_txt in (divider_title_cands.get(s_d) or [])}
                for c_txt in seen_on_s:
                    cand_counts[c_txt] = cand_counts.get(c_txt, 0) + 1

            div_primary_titles: list[tuple[int, str]] = []
            for s_d in explicit_divider_slides:
                cands_d = divider_title_cands.get(s_d) or []
                non_repeating = [c for c in cands_d if cand_counts.get(c[2], 0) < len(explicit_divider_slides)]
                pool_d = non_repeating if non_repeating else cands_d
                if pool_d:
                    best_d = max(pool_d, key=lambda item: (item[0], item[1], len(item[2])))
                    div_primary_titles.append((s_d, best_d[2]))

            matched_toc_indices: list[tuple[int, int, int, str, str]] = []
            for d_pos, (s_d, d_title) in enumerate(div_primary_titles):
                sims = [(_chapter_title_similarity(d_title, t_title), t_idx) for t_idx, t_title in enumerate(toc_ordered_titles)]
                sims.sort(reverse=True, key=lambda x: x[0])
                best_sim, best_t_idx = sims[0]
                second_sim = sims[1][0] if len(sims) > 1 else 0.0
                if best_sim >= 0.55 and (best_sim - second_sim) >= 0.18:
                    matched_toc_indices.append((d_pos, best_t_idx, s_d, d_title, toc_ordered_titles[best_t_idx]))

            order_inverted = False
            inv_slide = int(toc_slide_no or explicit_divider_slides[0])
            for idx_m in range(1, len(matched_toc_indices)):
                if matched_toc_indices[idx_m][1] <= matched_toc_indices[idx_m - 1][1]:
                    order_inverted = True
                    inv_slide = matched_toc_indices[idx_m][2]
                    break
            if not order_inverted and len(toc_ordered_titles) == len(div_primary_titles):
                for d_pos, best_t_idx, s_d, d_title, _t_matched in matched_toc_indices:
                    if best_t_idx != d_pos and _chapter_title_similarity(d_title, toc_ordered_titles[d_pos]) <= 0.25:
                        order_inverted = True
                        inv_slide = s_d
                        break
            if order_inverted:
                toc_preview = " / ".join(toc_ordered_titles[:5])
                div_preview = " / ".join(dt for _, dt in div_primary_titles[:5])
                risks.append({
                    "slide": inv_slide,
                    "type": "toc_divider_order_mismatch",
                    "toc_titles": toc_ordered_titles,
                    "divider_titles": [dt for _, dt in div_primary_titles],
                    "detail": f"目录章节顺序 ([{toc_preview}]) 与过渡页实际出现顺序 ([{div_preview}]) 发生错位或颠倒",
                })

        # 3) Content X.Y sub-numbered chapter jump missing its preceding section_divider (e.g. 2.2 -> 3.1 with no Chapter 3 divider)
        sub_by_major: dict[int, list[tuple[int, tuple[int, int], str]]] = {}
        for s_c, t_c, sub_c, lbl_c in sec_records:
            if sub_c:
                sub_by_major.setdefault(t_c[0], []).append((s_c, t_c, lbl_c))
        if len(sub_by_major) >= 2:
            div_by_num = {d_n: s_d for s_d, d_n in divider_records}
            sorted_majors = sorted(sub_by_major)
            for idx_mj, maj_n in enumerate(sorted_majors):
                first_s_mj, _first_t_mj, first_lbl = sub_by_major[maj_n][0]
                prev_end_s = sub_by_major[sorted_majors[idx_mj - 1]][-1][0] if idx_mj > 0 else 1
                has_div_in_gap = any(prev_end_s < s_d < first_s_mj for s_d in explicit_divider_slides)
                has_matching_div = maj_n in div_by_num and div_by_num[maj_n] < first_s_mj
                if not has_div_in_gap and not has_matching_div:
                    risks.append({
                        "slide": first_s_mj,
                        "type": "missing_section_divider",
                        "chapter": maj_n,
                        "detail": (
                            f"第 {first_s_mj} 页已进入第 {maj_n} 章 ({first_lbl})，"
                            f"但在第 {prev_end_s} 页与第 {first_s_mj} 页之间丢失了第 {maj_n} 章的章节过渡页 (section_divider)"
                        ),
                    })

    # 4) Slide & narrative sequence order audit (cover/closing/toc placement + domain narrative flow)
    if scene_map and total_slides >= 5 and not is_custom_tpl:
        _tech_core_scenes = {"tech_architecture", "process_workflow", "method_pipeline", "core_advantages"}
        _proof_scenes = {"experimental_results", "experiment_validation", "ablation_study"}
        _comm_scenes = {"market_charts", "business_model", "finance_equity", "financial_plan"}
        ordered_sc = [(s_i, scene_map.get(s_i, "")) for s_i in range(1, total_slides + 1)]
        for s_i, sc_i in ordered_sc:
            if sc_i == "cover" and s_i != 1:
                risks.append({
                    "slide": s_i,
                    "type": "narrative_order_inversion",
                    "structural_sequence_error": True,
                    "detail": f"第 {s_i} 页在非首页位置出现封面场景 (cover)，页面顺序错乱",
                })
            elif sc_i == "closing" and s_i != total_slides:
                risks.append({
                    "slide": s_i,
                    "type": "narrative_order_inversion",
                    "structural_sequence_error": True,
                    "detail": f"第 {s_i} 页在非末页位置提前出现封底致谢页 (closing)，页面顺序错乱",
                })
            elif sc_i == "toc" and (s_i > 3 or any(s_d < s_i for s_d in explicit_divider_slides)):
                risks.append({
                    "slide": s_i,
                    "type": "narrative_order_inversion",
                    "structural_sequence_error": True,
                    "detail": f"第 {s_i} 页目录页 (toc) 出现在第 3 页之后或章节过渡页之后，页面顺序错乱",
                })
            elif sc_i in _comm_scenes and 2 < s_i < total_slides:
                prev_div = max((s_d for s_d in explicit_divider_slides if s_d < s_i), default=1)
                next_div = min((s_d for s_d in explicit_divider_slides if s_d > s_i), default=total_slides)
                before_in_ch = {sc_x for sx, sc_x in ordered_sc if prev_div < sx < s_i}
                after_in_ch = {sc_x for sx, sc_x in ordered_sc if s_i < sx < next_div}
                if (before_in_ch & _tech_core_scenes) and (after_in_ch & _proof_scenes):
                    risks.append({
                        "slide": s_i,
                        "type": "narrative_order_inversion",
                        "detail": (
                            f"第 {s_i} 页市场/商业场景 ({sc_i}) 穿插在同章的技术方法与实验验证之间，"
                            "打断了「技术原理 -> 实验验证 -> 市场商业」或「市场痛点 -> 技术原理 -> 实验验证」的叙事逻辑"
                        ),
                    })
    elif not scene_map and not is_custom_tpl and total_slides >= 5 and toc_detected_slide is not None and (
        toc_detected_slide > 3 or any(s_d < toc_detected_slide for s_d in explicit_divider_slides)
    ):
        risks.append({
            "slide": toc_detected_slide,
            "type": "narrative_order_inversion",
            "structural_sequence_error": True,
            "detail": f"第 {toc_detected_slide} 页目录页位置滞后（出现在第 3 页之后或章节过渡页之后），页面顺序错乱",
        })

    # Evaluate section_number_disorder across collected inner content slides
    if len(sec_records) >= 2:
        seen_chapters = {rec[1][0] for rec in sec_records}
        any_sub = any(rec[2] for rec in sec_records)

        def _fmt_sec(num_t: tuple[int, int], has_sub_flag: bool) -> str:
            return f"{num_t[0]}.{num_t[1]}" if has_sub_flag else f"{num_t[0]:02d}"

        max_seen = sec_records[0][1]
        for idx_r in range(1, len(sec_records)):
            prev_s, prev_t, prev_sub, _prev_lbl = sec_records[idx_r - 1]
            cur_s, cur_t, cur_sub, _cur_lbl = sec_records[idx_r]
            if cur_t < prev_t or cur_t < max_seen:
                ref_t = prev_t if cur_t < prev_t else max_seen
                ref_sub = prev_sub if cur_t < prev_t else any_sub
                risks.append({
                    "slide": cur_s,
                    "type": "section_number_disorder",
                    "previous": _fmt_sec(ref_t, ref_sub),
                    "current": _fmt_sec(cur_t, cur_sub),
                    "detail": (
                        f"第 {cur_s} 页章节编号出现倒序回退 "
                        f"({_fmt_sec(ref_t, ref_sub)} -> {_fmt_sec(cur_t, cur_sub)})"
                    ),
                })
            elif cur_sub and prev_sub and cur_t == prev_t:
                risks.append({
                    "slide": cur_s,
                    "type": "section_number_disorder",
                    "previous": _fmt_sec(prev_t, prev_sub),
                    "current": _fmt_sec(cur_t, cur_sub),
                    "detail": f"第 {prev_s} 页与第 {cur_s} 页重复使用相同子章节号 {_fmt_sec(cur_t, cur_sub)}",
                })
            elif not cur_sub and not prev_sub and cur_t[0] == prev_t[0]:
                missing_toc = sorted(toc_chapters - seen_chapters) if len(toc_chapters) >= 2 else []
                displaced_no_toc = (
                    not any_sub
                    and len(seen_chapters) >= 2
                    and len(sec_records) <= 6
                    and (cur_t[0] + 1) not in seen_chapters
                )
                if missing_toc or displaced_no_toc:
                    miss_note = f"，且目录章节 {missing_toc} 缺失" if missing_toc else ""
                    risks.append({
                        "slide": cur_s,
                        "type": "section_number_disorder",
                        "previous": _fmt_sec(prev_t, False),
                        "current": _fmt_sec(cur_t, False),
                        "detail": (
                            f"第 {cur_s} 页与前页重复章节号 {_fmt_sec(cur_t, False)}（无子编号区分{miss_note}）"
                        ),
                    })
            if cur_t > max_seen:
                max_seen = cur_t

    return risks


def audit_and_repair_package(
    pkg: Package,
    palette: Palette,
    *,
    auto_repair: bool = True,
    contract: dict[str, Any] | None = None,
    render_dir: str | Path | None = None,
) -> tuple[Package, dict]:
    """Run structural, leak, image-aware contrast, overflow, and craft-density critic with repair."""
    updates: dict[str, bytes] = {}
    middle_dots_scrubbed = 0
    contrast_repairs = 0
    overflow_repairs = 0

    slides = pkg.slides()
    slide_reports: list[dict] = []
    leaks_found: list[dict] = []
    contrast_issues: list[dict] = []
    overflow_issues: list[dict] = []

    for s_idx, sp in enumerate(slides, start=1):
        root = deepcopy(pkg.xml(sp))
        tree = root.find("p:cSld/p:spTree", NS)
        stage_bg = _slide_bg_hex(pkg, sp, root, palette.stage_bg)
        rel_map = {r["id"]: r["resolved"] for r in pkg.relationships(sp) if not r["external"]}
        modified = False

        # 1. Scrub any accidental middle-dot characters inside <a:t>
        for t_el in root.findall(".//a:t", NS):
            if t_el.text and any(md in t_el.text for md in _MDOTS):
                if auto_repair:
                    cleaned_t = t_el.text
                    for md in _MDOTS:
                        cleaned_t = cleaned_t.replace(md, " | ")
                    t_el.text = cleaned_t
                    middle_dots_scrubbed += 1
                    modified = True

        # 2. Check leaks
        joined = "".join(t.text or "" for t in root.findall(".//a:t", NS))
        for tok in FORBIDDEN_LEAKS:
            if tok.lower() in joined.lower():
                leaks_found.append({"slide": s_idx, "token": tok})

        # 3. Contrast & Overflow checks per <p:sp>
        if tree is not None:
            from ..rewriter.slot_contract import _iter_tree_world

            world_sp_boxes = {
                el_w: bx_w for ln_w, el_w, bx_w in _iter_tree_world(tree) if ln_w == "sp"
            }
            for sp_node in root.findall(".//p:sp", NS):
                tx = sp_node.find("p:txBody", NS)
                if tx is None:
                    continue
                txt = "\n".join(
                    "".join(t.text or "" for t in p.findall(".//a:t", NS)).strip()
                    for p in tx.findall("a:p", NS)
                ).strip()
                if not txt:
                    continue
                own_fill = _shape_fill_hex(sp_node)
                bg_hex = _backdrop_for_shape(pkg, sp, tree, sp_node, stage_bg, rel_map)
                is_chroma_badge = False
                if own_fill is not None and bg_hex.upper() != palette.card_bg.upper():
                    br, bg_c, bb = int(bg_hex[0:2], 16), int(bg_hex[2:4], 16), int(bg_hex[4:6], 16)
                    is_chroma_badge = (max(br, bg_c, bb) - min(br, bg_c, bb)) >= 60
                if auto_repair:
                    rep_cnt = enforce_text_contrast(
                        sp_node, bg_hex, palette, min_ratio=3.6 if is_chroma_badge else 4.5
                    )
                    if rep_cnt:
                        contrast_repairs += rep_cnt
                        modified = True

                for rpr in tx.findall(".//a:r/a:rPr", NS):
                    sz_raw = rpr.get("sz", "1200")
                    sz_pt = int(sz_raw) / 100.0 if sz_raw.isdigit() else 12.0
                    min_r = (
                        3.0
                        if (sz_pt >= 18.0 or (sz_pt >= 10.5 and rpr.get("b") == "1" and (is_chroma_badge or sz_pt >= 14.0)))
                        else 4.2
                    )
                    srgb = rpr.find("a:solidFill/a:srgbClr", NS)
                    if srgb is not None:
                        eff_fg, alpha = apply_color_transforms(srgb.get("val", palette.text_main), list(srgb))
                        fg_comp = composite_over_hex(eff_fg, bg_hex, alpha)
                    else:
                        gf_stops = rpr.findall("a:gradFill/a:gsLst/a:gs/a:srgbClr", NS)
                        if not gf_stops:
                            continue
                        effs = [apply_color_transforms(el.get("val", palette.text_main), list(el)) for el in gf_stops]
                        r_avg = round(sum(int(h[0:2], 16) for h, _ in effs) / len(effs))
                        g_avg = round(sum(int(h[2:4], 16) for h, _ in effs) / len(effs))
                        b_avg = round(sum(int(h[4:6], 16) for h, _ in effs) / len(effs))
                        fg_comp = f"{r_avg:02X}{g_avg:02X}{b_avg:02X}"
                    ratio = wcag_contrast(fg_comp, bg_hex)
                    if ratio < min_r:
                        w_bx_ci = world_sp_boxes.get(sp_node)
                        if w_bx_ci is not None and render_dir is not None:
                            r_chk_ci = _verify_rendered_text_contrast(
                                render_dir,
                                s_idx,
                                w_bx_ci,
                                (960.0, 540.0),
                                fg_comp,
                            )
                            if r_chk_ci is not None and float(r_chk_ci.get("rendered_wcag", 0.0)) >= 2.8:
                                continue
                        contrast_issues.append({
                            "slide": s_idx,
                            "ratio": round(ratio, 2),
                            "min": min_r,
                            "fg": fg_comp,
                            "bg": bg_hex,
                            **({"box_pt": [round(v, 1) for v in w_bx_ci]} if w_bx_ci is not None else {}),
                        })
                        break

                w_bx = world_sp_boxes.get(sp_node)
                if w_bx is not None:
                    bw_in, bh_in = w_bx[2] / 72.0, w_bx[3] / 72.0
                else:
                    box = read_box_emu(sp_node)
                    bw_in, bh_in = (box[2] / EMU, box[3] / EMU) if box is not None else (0.0, 0.0)

                if bw_in >= 0.35 and bh_in >= 0.22:
                    body_pr = tx.find("a:bodyPr", NS)
                    vert_mode = (body_pr.get("vert") or "horz") if body_pr is not None else "horz"
                    is_quarter_rot = False
                    anc_cur: ET._Element | None = sp_node
                    while anc_cur is not None and anc_cur is not tree:
                        anc_xf = get_xfrm(anc_cur)
                        if anc_xf is not None and _is_quarter_turn(anc_xf.get("rot")):
                            is_quarter_rot = not is_quarter_rot
                        anc_cur = anc_cur.getparent()

                    has_explicit_l = body_pr is not None and (body_pr.get("lIns") or "").lstrip("-").isdigit()
                    has_explicit_r = body_pr is not None and (body_pr.get("rIns") or "").lstrip("-").isdigit()
                    has_explicit_t = body_pr is not None and (body_pr.get("tIns") or "").lstrip("-").isdigit()
                    has_explicit_b = body_pr is not None and (body_pr.get("bIns") or "").lstrip("-").isdigit()

                    rprs = tx.findall(".//a:r/a:rPr", NS)
                    if rprs:
                        def_rprs = tx.findall(".//a:pPr/a:defRPr", NS)
                        def_sz = max(
                            (int(dr.get("sz", "1200")) / 100.0 for dr in def_rprs if (dr.get("sz") or "").isdigit()),
                            default=12.0,
                        )
                        max_sz = max(
                            (int(r.get("sz", "1200")) / 100.0 for r in rprs if (r.get("sz") or "").isdigit()),
                            default=def_sz,
                        )
                        is_vert_flow = (vert_mode in _VERTICAL_BODY_MODES) or is_quarter_rot
                        is_short_display = len(re.sub(r"\s+", "", txt)) <= 4 and max_sz >= 22.0
                        def_lr = 0.02 if (is_short_display or is_vert_flow) else 0.08
                        def_tb = 0.0 if is_vert_flow else (0.02 if is_short_display else 0.05)
                        l_ins = int(body_pr.get("lIns", "0")) / EMU if has_explicit_l else def_lr  # type: ignore[union-attr]
                        r_ins = int(body_pr.get("rIns", "0")) / EMU if has_explicit_r else def_lr  # type: ignore[union-attr]
                        t_ins = int(body_pr.get("tIns", "0")) / EMU if has_explicit_t else def_tb  # type: ignore[union-attr]
                        b_ins = int(body_pr.get("bIns", "0")) / EMU if has_explicit_b else def_tb  # type: ignore[union-attr]
                        iw = max(0.15, bw_in - l_ins - r_ins - (0.0 if (is_short_display or is_vert_flow) else 0.02))
                        ih = max(0.12, bh_in - t_ins - b_ins)

                        if vert_mode in _VERTICAL_BODY_MODES:
                            eff_w_in, eff_h_in = ih * 1.04, iw
                        elif is_quarter_rot:
                            eff_w_in, eff_h_in = max(iw, ih) * 1.04, min(iw, ih)
                        else:
                            eff_w_in, eff_h_in = iw, ih

                        spc_pct_els = tx.findall(".//a:pPr/a:lnSpc/a:spcPct", NS)
                        spc_vals = [int(el_s.get("val", "0")) for el_s in spc_pct_els if (el_s.get("val") or "").isdigit()]
                        if spc_vals and max(spc_vals) <= 112000:
                            eff_leading = max(1.04, round((max(spc_vals) / 100000.0) * 1.06, 3))
                        elif is_short_display or is_vert_flow:
                            eff_leading = 1.08
                        else:
                            eff_leading = 1.24

                        ea = rprs[0].find("a:ea", NS)
                        lat = rprs[0].find("a:latin", NS)
                        ea_face = (ea.get("typeface") or "").strip() if ea is not None else ""
                        lat_face = (lat.get("typeface") or "").strip() if lat is not None else ""
                        is_pure_ascii = all(ord(c) < 128 for c in txt)
                        if is_pure_ascii and lat_face and not lat_face.startswith("+"):
                            fam = lat_face
                        else:
                            fam = ea_face or lat_face or ("Arial" if is_pure_ascii else "Microsoft YaHei")
                        if fam.lower() in ("impact", "arial narrow", "haettenschweiler", "din", "oswald", "anton", "bebas"):
                            fam = "Bahnschrift"
                        is_b = rprs[0].get("b") == "1"
                        m = measure_text(txt, fam, max_sz, eff_w_in, eff_h_in, bold=is_b, margin_in=0.0, leading=eff_leading)
                        if not m["fits"] and auto_repair and max_sz > 9.5:
                            cur = max_sz
                            while cur > 9.5:
                                cur = round(cur - 0.5, 2)
                                m2 = measure_text(txt, fam, cur, eff_w_in, eff_h_in, bold=is_b, margin_in=0.0, leading=eff_leading)
                                if m2["fits"] or cur <= 9.5:
                                    for rr in rprs:
                                        rr.set("sz", str(round(cur * 100)))
                                    overflow_repairs += 1
                                    modified = True
                                    m = m2
                                    break
                        if not m["fits"] and m["overflow_height_in"] > 0.14:
                            overflow_issues.append({
                                "slide": s_idx,
                                "overflow_in": m["overflow_height_in"],
                                "text_preview": txt[:30],
                            })

        if modified:
            updates[sp] = xml_bytes(root)

        sp_cnt = sum(1 for _ in root.iter(P + "sp"))
        cxn_cnt = sum(1 for _ in root.iter(P + "cxnSp"))
        pic_cnt = sum(1 for _ in root.iter(P + "pic"))
        cust_cnt = sum(1 for _ in root.iter("{" + NS["a"] + "}custGeom"))
        grad_cnt = sum(1 for _ in root.iter("{" + NS["a"] + "}gradFill"))
        eff_cnt = sum(1 for _ in root.iter("{" + NS["a"] + "}effectLst"))
        slide_reports.append({
            "slide": s_idx,
            "vector_shapes": sp_cnt + cxn_cnt,
            "pictures": pic_cnt,
            "custGeom": cust_cnt,
            "gradFill": grad_cnt,
            "effectLst": eff_cnt,
        })

    if updates:
        pkg = Package(pkg.write(updates))

    val_errors = pkg.validate()
    middle_dots_left = sum(
        1
        for sp in pkg.slides()
        for t in pkg.xml(sp).findall(".//a:t", NS)
        if t.text and any(md in t.text for md in _MDOTS)
    )
    visual_risks = inspect_package_visual_risks(pkg, contract=contract, render_dir=render_dir)
    vis_audit = (
        audit_slide_visuals(pkg, contract=contract, mode=palette.mode, allow_visual_warnings=False)
        if not auto_repair
        else {"checked_images": 0, "visual_issues": 0, "hard_visual_issues": 0, "errors": [], "issues": [], "warnings": []}
    )
    avg_shapes = round(sum(s["vector_shapes"] for s in slide_reports) / max(1, len(slide_reports)), 1)
    media_parts = len([p for p in pkg.parts if p.startswith("ppt/media/")])
    hard_issues = (
        len(val_errors)
        + len(leaks_found)
        + len(contrast_issues)
        + len(overflow_issues)
        + middle_dots_left
        + int(vis_audit.get("hard_visual_issues", 0))
    )

    report = {
        "slide_count": len(slides),
        "hard_issues": hard_issues,
        "ooxml_validation_errors": val_errors,
        "leaks": leaks_found,
        "middle_dots_remaining": middle_dots_left,
        "contrast_issues": contrast_issues,
        "overflow_issues": overflow_issues,
        "visual_audit": vis_audit,
        "visual_issues": int(vis_audit.get("visual_issues", 0)),
        "layout_warnings": list(visual_risks),
        "visual_risks": list(visual_risks),
        "repairs": {
            "middle_dots_scrubbed": middle_dots_scrubbed,
            "contrast_repairs": contrast_repairs,
            "overflow_repairs": overflow_repairs,
        },
        "craft_metrics": {
            "avg_vector_shapes_per_slide": avg_shapes,
            "media_part_count": media_parts,
            "package_kb": round(len(pkg.source_bytes) / 1024.0, 1),
            "slides": slide_reports,
        },
    }
    return pkg, report


def audit_pptx(
    pptx_path: str | Path | Package,
    *,
    palette: Palette | str | None = None,
    mode: str = "scientific",
    auto_repair: bool = False,
    contract: dict[str, Any] | None = None,
    render_dir: str | Path | None = None,
) -> dict[str, Any]:
    """Run full standalone OOXML + visual-risk audit on a `.pptx` file or `Package`."""
    pkg = pptx_path if isinstance(pptx_path, Package) else Package(Path(pptx_path).read_bytes())
    if isinstance(palette, Palette):
        pal = palette
    else:
        pal_name = ("neon_blue" if mode == "flagship_3d" else "nsfc_navy") if palette in (None, "", "auto") else str(palette)
        pal = get_palette(pal_name, mode=mode)
    _, report = audit_and_repair_package(pkg, pal, auto_repair=auto_repair, contract=contract, render_dir=render_dir)
    return report

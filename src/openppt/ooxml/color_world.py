"""Shared world-coordinate traversal and theme/fill color resolution helpers for OOXML slides."""
from __future__ import annotations

import re
from typing import Any, Optional

from lxml import etree as ET

from ..palettes import apply_color_transforms, clamp_hex
from .package import A_NS, P_NS

EMU_PER_PT = 12700.0


def _xfrm_box_pt(
    el: ET._Element,
    tx: float = 0.0,
    ty: float = 0.0,
    sx: float = 1.0,
    sy: float = 1.0,
) -> tuple[float, float, float, float]:
    tag = el.tag.split("}")[-1]
    if tag == "graphicFrame":
        xf = el.find(f"{{{P_NS}}}xfrm")
    elif tag == "grpSp":
        xf = el.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
    else:
        xf = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
    if xf is None:
        return (round(tx, 1), round(ty, 1), 0.0, 0.0)
    off = xf.find(f"{{{A_NS}}}off")
    ext = xf.find(f"{{{A_NS}}}ext")
    x = int(off.get("x", "0")) / EMU_PER_PT if off is not None else 0.0
    y = int(off.get("y", "0")) / EMU_PER_PT if off is not None else 0.0
    w = int(ext.get("cx", "0")) / EMU_PER_PT if ext is not None else 0.0
    h = int(ext.get("cy", "0")) / EMU_PER_PT if ext is not None else 0.0
    return (round(tx + x * sx, 1), round(ty + y * sy, 1), round(w * sx, 1), round(h * sy, 1))


def _iter_tree_world(
    parent_el: ET._Element,
    tx: float = 0.0,
    ty: float = 0.0,
    sx: float = 1.0,
    sy: float = 1.0,
):
    """Yield `(tag_local, element, (x_pt, y_pt, w_pt, h_pt))` in exact recursive traversal order."""
    for ch in parent_el:
        ln = ch.tag.split("}")[-1]
        if ln in ("nvGrpSpPr", "grpSpPr", "extLst"):
            continue
        box = _xfrm_box_pt(ch, tx=tx, ty=ty, sx=sx, sy=sy)
        if ln == "grpSp":
            xf = ch.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
            ch_tx, ch_ty, ch_sx, ch_sy = box[0], box[1], sx, sy
            if xf is not None:
                ch_off = xf.find(f"{{{A_NS}}}chOff")
                ch_ext = xf.find(f"{{{A_NS}}}chExt")
                ext = xf.find(f"{{{A_NS}}}ext")
                if ext is not None and ch_ext is not None:
                    ew = int(ext.get("cx", "0"))
                    eh = int(ext.get("cy", "0"))
                    cw = int(ch_ext.get("cx", "0"))
                    chh = int(ch_ext.get("cy", "0"))
                    if cw > 0:
                        ch_sx = sx * (ew / float(cw))
                    if chh > 0:
                        ch_sy = sy * (eh / float(chh))
                if ch_off is not None:
                    cx0 = int(ch_off.get("x", "0")) / EMU_PER_PT
                    cy0 = int(ch_off.get("y", "0")) / EMU_PER_PT
                    ch_tx = box[0] - cx0 * ch_sx
                    ch_ty = box[1] - cy0 * ch_sy
            yield from _iter_tree_world(ch, tx=ch_tx, ty=ch_ty, sx=ch_sx, sy=ch_sy)
        else:
            yield (ln, ch, box)


def _extract_theme_colors(zmap: dict[str, bytes]) -> dict[str, str]:
    """Read theme clrScheme RGB values and master clrMap aliases for schemeClr resolution."""
    colors: dict[str, str] = {}
    theme_parts = sorted(n for n in zmap if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
    if theme_parts:
        try:
            t_root = ET.fromstring(zmap[theme_parts[0]])
            scheme = t_root.find(f".//{{{A_NS}}}clrScheme")
            if scheme is not None:
                for ch in scheme:
                    slot_name = ch.tag.split("}")[-1]
                    srgb = ch.find(f"{{{A_NS}}}srgbClr")
                    sys_clr = ch.find(f"{{{A_NS}}}sysClr")
                    raw = (
                        srgb.get("val", "")
                        if srgb is not None
                        else (sys_clr.get("lastClr", "") if sys_clr is not None else "")
                    )
                    if re.fullmatch(r"[0-9A-Fa-f]{6}", raw.strip()):
                        colors[slot_name] = raw.strip().upper()
        except Exception:
            pass

    defaults = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
    master_parts = sorted(n for n in zmap if n.startswith("ppt/slideMasters/slideMaster") and n.endswith(".xml"))
    if master_parts:
        try:
            m_root = ET.fromstring(zmap[master_parts[0]])
            cmap = m_root.find(f".//{{{P_NS}}}clrMap")
            if cmap is not None:
                for alias in list(defaults):
                    mapped = cmap.get(alias)
                    if mapped:
                        defaults[alias] = mapped
        except Exception:
            pass

    for alias, target in defaults.items():
        if target in colors and alias not in colors:
            colors[alias] = colors[target]
    return colors


def _resolve_color_el(clr_container: ET._Element, theme_colors: dict[str, str]) -> Optional[tuple[str, float]]:
    sc = clr_container.find(f"{{{A_NS}}}srgbClr")
    if sc is not None and re.fullmatch(r"[0-9A-Fa-f]{6}", (sc.get("val") or "").strip()):
        return apply_color_transforms(clamp_hex(sc.get("val", "")), list(sc))
    sch = clr_container.find(f"{{{A_NS}}}schemeClr")
    if sch is not None:
        key = (sch.get("val") or "").strip()
        if key in theme_colors:
            return apply_color_transforms(theme_colors[key], list(sch))
    return None


def _extract_shape_fill_info(el: ET._Element, theme_colors: dict[str, str]) -> dict[str, Any]:
    """Inspect `<p:spPr>` and `<p:style>/<a:fillRef>` for gradient/non-flat fills and effective RGB."""
    sp_pr = el.find(f"{{{P_NS}}}spPr")
    has_grad = False
    has_non_flat = False
    fill_hex: Optional[str] = None
    fill_alpha = 0.0
    prst_geom = ""
    explicit_fill_tag = False

    if sp_pr is not None:
        geom = sp_pr.find(f"{{{A_NS}}}prstGeom")
        if geom is not None:
            prst_geom = (geom.get("prst") or "").strip()
        for ftag in ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill"):
            if sp_pr.find(f"{{{A_NS}}}{ftag}") is not None:
                explicit_fill_tag = True
                break
        gf = sp_pr.find(f"{{{A_NS}}}gradFill")
        if gf is not None:
            has_grad = True
            has_non_flat = True
            eff_stops: list[tuple[str, float]] = []
            for gs in gf.findall(f"./{{{A_NS}}}gsLst/{{{A_NS}}}gs"):
                resolved = _resolve_color_el(gs, theme_colors)
                if resolved is not None:
                    eff_stops.append(resolved)
            if eff_stops:
                r = round(sum(int(h[0:2], 16) for h, _ in eff_stops) / len(eff_stops))
                g = round(sum(int(h[2:4], 16) for h, _ in eff_stops) / len(eff_stops))
                b = round(sum(int(h[4:6], 16) for h, _ in eff_stops) / len(eff_stops))
                fill_alpha = sum(a for _, a in eff_stops) / len(eff_stops)
                if fill_alpha >= 0.35:
                    fill_hex = f"{r:02X}{g:02X}{b:02X}"
        else:
            sf = sp_pr.find(f"{{{A_NS}}}solidFill")
            if sf is not None:
                resolved = _resolve_color_el(sf, theme_colors)
                if resolved is not None:
                    fill_alpha = resolved[1]
                    if fill_alpha >= 0.35:
                        fill_hex = resolved[0]
            elif sp_pr.find(f"{{{A_NS}}}blipFill") is not None or sp_pr.find(f"{{{A_NS}}}pattFill") is not None:
                has_non_flat = True

    if not explicit_fill_tag:
        fill_ref = el.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef")
        if fill_ref is not None and (fill_ref.get("idx") or "0") != "0":
            resolved = _resolve_color_el(fill_ref, theme_colors)
            if resolved is not None:
                fill_alpha = resolved[1]
                if fill_alpha >= 0.35:
                    fill_hex = resolved[0]

    return {
        "has_grad_fill": has_grad,
        "has_non_flat_fill": has_non_flat,
        "fill_hex": fill_hex,
        "fill_alpha": fill_alpha,
        "prst_geom": prst_geom,
        "has_own_fill": fill_hex is not None and fill_alpha >= 0.35,
    }

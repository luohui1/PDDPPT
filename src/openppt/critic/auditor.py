"""Post-build OOXML, typography, leak, image-aware contrast, and craft-density critic with surgical repair."""
from __future__ import annotations

from collections import OrderedDict
from copy import deepcopy
import hashlib
import io
import math
from pathlib import Path
import re
import statistics
from typing import Any, Sequence

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..ooxml.motif_reflow import read_box_emu
from ..ooxml.package import EMU, NS, P, Package, R, local, xml_bytes
from ..ooxml.typography import measure_text
from ..palettes import (
    PALETTES,
    Palette,
    apply_color_transforms,
    best_text_on,
    clamp_hex,
    composite_over_hex,
    ensure_distinct_chart_series,
    get_palette,
    harmonious_text_color_on,
    hex_to_oklch,
    mix_hex,
    oklab_distance,
    relative_luminance,
    wcag_contrast,
)
from ..ooxml.color_world import (
    _extract_shape_fill_info,
    _extract_theme_colors,
    _iter_tree_world,
    _resolve_color_el,
)

_MEDIA_SEMANTICS_FN: Any = None


def _analyze_media_semantics(blob: bytes) -> dict[str, Any]:
    """Resolve media semantic classifier lazily after module init to avoid rewriter/critic import cycles."""
    global _MEDIA_SEMANTICS_FN
    if _MEDIA_SEMANTICS_FN is None:
        from ..rewriter.slot_contract import _analyze_media_semantics as _impl

        _MEDIA_SEMANTICS_FN = _impl
    return _MEDIA_SEMANTICS_FN(blob)

C_NS = NS.get("c", "http://schemas.openxmlformats.org/drawingml/2006/chart")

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


_PIXEL_THUMB_CACHE: OrderedDict[tuple[int, bytes], np.ndarray | None] = OrderedDict()
_PIXEL_THUMB_CACHE_MAX = 256


def _get_cached_rgba_thumb(blob: bytes) -> np.ndarray | None:
    if not blob:
        return None
    key = (len(blob), hashlib.sha1(blob).digest())
    if key in _PIXEL_THUMB_CACHE:
        _PIXEL_THUMB_CACHE.move_to_end(key)
        return _PIXEL_THUMB_CACHE[key]
    arr: np.ndarray | None = None
    try:
        with Image.open(io.BytesIO(blob)) as im:
            rgba = im.convert("RGBA")
            w, h = rgba.size
            if w > 0 and h > 0:
                if w > 160 or h > 160:
                    rgba = rgba.resize((min(w, 160), min(h, 160)), Image.Resampling.BILINEAR)
                arr = np.asarray(rgba, dtype=np.uint8)
    except Exception:
        arr = None
    _PIXEL_THUMB_CACHE[key] = arr
    if len(_PIXEL_THUMB_CACHE) > _PIXEL_THUMB_CACHE_MAX:
        _PIXEL_THUMB_CACHE.popitem(last=False)
    return arr


def _sample_image_pixel_hex(blob: bytes, norm_x: float = 0.5, norm_y: float = 0.5) -> tuple[str, float] | None:
    arr = _get_cached_rgba_thumb(blob)
    if arr is None:
        return None
    h, w = arr.shape[:2]
    if w <= 0 or h <= 0:
        return None
    px = max(0, min(w - 1, round(norm_x * (w - 1))))
    py = max(0, min(h - 1, round(norm_y * (h - 1))))
    x0, x1 = max(0, px - 1), min(w, px + 2)
    y0, y1 = max(0, py - 1), min(h, py + 2)
    patch = arr[y0:y1, x0:x1]
    if patch.size == 0:
        return None
    means = patch.mean(axis=(0, 1))
    return f"{round(float(means[0])):02X}{round(float(means[1])):02X}{round(float(means[2])):02X}", float(means[3]) / 255.0


def _resolve_slide_size_pt(pkg: Package) -> tuple[float, float]:
    if "ppt/presentation.xml" in pkg.parts:
        try:
            pres = pkg.xml("ppt/presentation.xml")
            sld_sz = pres.find("p:sldSz", NS)
            if sld_sz is not None:
                cx = int(sld_sz.get("cx", str(round(13.3333 * EMU))))
                cy = int(sld_sz.get("cy", str(round(7.5 * EMU))))
                return (cx / EMU * 72.0, cy / EMU * 72.0)
        except Exception:
            pass
    return (960.0, 540.0)


def _find_slide_layout_part(pkg: Package, slide_part: str) -> str | None:
    for rel in pkg.relationships(slide_part):
        if not rel["external"] and rel["type"].endswith("/slideLayout") and rel["resolved"] in pkg.parts:
            return rel["resolved"]
    return None


def _find_slide_master_part(pkg: Package, layout_part: str | None) -> str | None:
    """Follow `slideLayout` -> `slideMaster` relationship if present."""
    if not layout_part:
        return None
    for rel in pkg.relationships(layout_part):
        if not rel["external"] and rel["type"].endswith("/slideMaster") and rel["resolved"] in pkg.parts:
            return rel["resolved"]
    return None


def _find_theme_part(pkg: Package, master_part: str | None) -> str | None:
    """Follow `slideMaster` -> `theme` relationship, falling back to first theme part."""
    if master_part:
        for rel in pkg.relationships(master_part):
            if not rel["external"] and rel["type"].endswith("/theme") and rel["resolved"] in pkg.parts:
                return rel["resolved"]
    theme_parts = sorted(n for n in pkg.parts if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
    return theme_parts[0] if theme_parts else None


def _find_theme_override_part(pkg: Package, owner_part: str | None) -> str | None:
    if not owner_part:
        return None
    for rel in pkg.relationships(owner_part):
        if not rel["external"] and rel["type"].endswith("/themeOverride") and rel["resolved"] in pkg.parts:
            return rel["resolved"]
    return None


_DEFAULT_CLR_MAP: dict[str, str] = {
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
_CLR_SLOTS: tuple[str, ...] = (
    "dk1",
    "lt1",
    "dk2",
    "lt2",
    "accent1",
    "accent2",
    "accent3",
    "accent4",
    "accent5",
    "accent6",
    "hlink",
    "folHlink",
)
_PRESET_COLORS: dict[str, str] = {
    "black": "000000",
    "white": "FFFFFF",
    "red": "FF0000",
    "dkRed": "8B0000",
    "orange": "FFA500",
    "gold": "FFD700",
    "yellow": "FFFF00",
    "green": "008000",
    "dkGreen": "006400",
    "teal": "008080",
    "cyan": "00FFFF",
    "blue": "0000FF",
    "dkBlue": "00008B",
    "navy": "000080",
    "purple": "800080",
    "gray": "808080",
    "grey": "808080",
    "ltGray": "D3D3D3",
    "dkGray": "A9A9A9",
    "silver": "C0C0C0",
}
_COLOR_CHILD_TAGS = ("srgbClr", "schemeClr", "sysClr", "prstClr")


def _raw_color_base(clr_el: ET._Element, theme_colors: dict[str, str]) -> str | None:
    tag = local(clr_el)
    if tag == "srgbClr":
        raw = (clr_el.get("val") or "").strip()
        return raw.upper() if re.fullmatch(r"[0-9A-Fa-f]{6}", raw) else None
    if tag == "schemeClr":
        key = (clr_el.get("val") or "").strip()
        return theme_colors.get(key)
    if tag == "sysClr":
        raw = (clr_el.get("lastClr") or "").strip()
        if re.fullmatch(r"[0-9A-Fa-f]{6}", raw):
            return raw.upper()
        return "FFFFFF" if "window" in (clr_el.get("val") or "").lower() else "000000"
    if tag == "prstClr":
        return _PRESET_COLORS.get((clr_el.get("val") or "").strip())
    return None


def _resolve_color_with_ph(
    clr_container: ET._Element | None,
    theme_colors: dict[str, str],
    *,
    ph_base: str | None = None,
    ph_transforms: Sequence[ET._Element] | None = None,
) -> tuple[str, float] | None:
    """Resolve `srgbClr` / `schemeClr` (including `phClr`) / `sysClr` / `prstClr` with transforms."""
    if clr_container is None:
        return None
    for tag in _COLOR_CHILD_TAGS:
        el = clr_container.find(f"a:{tag}", NS)
        if el is None:
            continue
        if tag == "schemeClr" and (el.get("val") or "").strip() == "phClr":
            if ph_base is None:
                continue
            transforms = list(ph_transforms or ()) + [c for c in el if isinstance(c.tag, str)]
            return apply_color_transforms(ph_base, transforms)
        base = _raw_color_base(el, theme_colors)
        if base is not None:
            return apply_color_transforms(base, [c for c in el if isinstance(c.tag, str)])
    return None


def _resolve_owner_theme_context(
    pkg: Package,
    owner_part: str,
    fallback_theme_colors: dict[str, str] | None = None,
) -> tuple[dict[str, str], str | None, ET._Element | None]:
    """Resolve `(theme_colors, fmt_owner_part, fmt_scheme_el)` along slide/layout/master -> theme."""
    lay_part: str | None = None
    mst_part: str | None = None
    sld_part: str | None = None
    if owner_part.startswith("ppt/slideMasters/"):
        mst_part = owner_part
    elif owner_part.startswith("ppt/slideLayouts/"):
        lay_part = owner_part
        mst_part = _find_slide_master_part(pkg, lay_part)
    else:
        sld_part = owner_part
        lay_part = _find_slide_layout_part(pkg, owner_part)
        mst_part = _find_slide_master_part(pkg, lay_part)

    theme_part = _find_theme_part(pkg, mst_part)
    colors: dict[str, str] = {}
    fmt_owner: str | None = theme_part
    fmt_scheme: ET._Element | None = None

    if theme_part and theme_part in pkg.parts:
        try:
            t_root = pkg.xml(theme_part)
            scheme = t_root.find("a:themeElements/a:clrScheme", NS)
            if scheme is not None:
                for ch in scheme:
                    slot_name = local(ch)
                    if slot_name not in _CLR_SLOTS:
                        continue
                    c_node = ch[0] if len(ch) else None
                    if c_node is not None:
                        base = _raw_color_base(c_node, {})
                        if base is not None:
                            eff, _ = apply_color_transforms(base, [t for t in c_node if isinstance(t.tag, str)])
                            colors[slot_name] = eff
            fmt_scheme = t_root.find("a:themeElements/a:fmtScheme", NS)
        except Exception:
            pass

    for ov_holder in (mst_part, lay_part, sld_part):
        ov_part = _find_theme_override_part(pkg, ov_holder)
        if not ov_part:
            continue
        try:
            ov_root = pkg.xml(ov_part)
            ov_cs = ov_root.find("a:clrScheme", NS)
            if ov_cs is not None:
                for ch in ov_cs:
                    slot_name = local(ch)
                    if slot_name not in _CLR_SLOTS:
                        continue
                    c_node = ch[0] if len(ch) else None
                    if c_node is not None:
                        base = _raw_color_base(c_node, {})
                        if base is not None:
                            eff, _ = apply_color_transforms(base, [t for t in c_node if isinstance(t.tag, str)])
                            colors[slot_name] = eff
            ov_fmt = ov_root.find("a:fmtScheme", NS)
            if ov_fmt is not None:
                fmt_scheme = ov_fmt
                fmt_owner = ov_part
        except Exception:
            pass

    clr_map = dict(_DEFAULT_CLR_MAP)
    if mst_part and mst_part in pkg.parts:
        try:
            cm = pkg.xml(mst_part).find("p:clrMap", NS)
            if cm is not None:
                for k, v in cm.attrib.items():
                    if k in clr_map and v:
                        clr_map[k] = v
        except Exception:
            pass
    for holder in (lay_part, sld_part):
        if not holder or holder not in pkg.parts:
            continue
        try:
            ovr = pkg.xml(holder).find("p:clrMapOvr", NS)
            if ovr is None:
                continue
            if ovr.find("a:masterClrMapping", NS) is not None and mst_part and mst_part in pkg.parts:
                cm = pkg.xml(mst_part).find("p:clrMap", NS)
                if cm is not None:
                    clr_map = {**_DEFAULT_CLR_MAP, **{k: v for k, v in cm.attrib.items() if k in _DEFAULT_CLR_MAP and v}}
            else:
                custom = ovr.find("a:overrideClrMapping", NS)
                if custom is not None:
                    for k, v in custom.attrib.items():
                        if k in clr_map and v:
                            clr_map[k] = v
        except Exception:
            pass

    for alias, target in clr_map.items():
        if target in colors:
            colors[alias] = colors[target]

    if fallback_theme_colors:
        merged = dict(fallback_theme_colors)
        merged.update(colors)
        colors = merged

    return colors, fmt_owner, fmt_scheme


def _sample_grad_fill_hex(
    gf: ET._Element,
    theme_colors: dict[str, str],
    *,
    u: float = 0.35,
    v: float = 0.38,
    ph_base: str | None = None,
    ph_transforms: Sequence[ET._Element] | None = None,
) -> tuple[str, float, float] | None:
    """Interpolate `<a:gradFill>` at normalized `(u, v)` -> `(hex, alpha, stop_lum_span)`."""
    raw_stops: list[tuple[float, str, float]] = []
    for gs in gf.findall("a:gsLst/a:gs", NS):
        resolved = _resolve_color_with_ph(gs, theme_colors, ph_base=ph_base, ph_transforms=ph_transforms)
        if resolved is None:
            continue
        pos_raw = gs.get("pos", "0")
        pos_val = max(0.0, min(1.0, int(pos_raw) / 100000.0)) if pos_raw.lstrip("-").isdigit() else 0.0
        raw_stops.append((pos_val, resolved[0], float(resolved[1])))
    if not raw_stops:
        return None
    raw_stops.sort(key=lambda item: item[0])
    lums = [relative_luminance(item[1]) for item in raw_stops]
    lum_span = max(lums) - min(lums)
    if len(raw_stops) == 1:
        return (raw_stops[0][1], raw_stops[0][2], 0.0)

    nu = max(0.0, min(1.0, u))
    nv = max(0.0, min(1.0, v))
    lin = gf.find("a:lin", NS)
    path_el = gf.find("a:path", NS)
    if lin is not None:
        ang_raw = lin.get("ang", "0")
        ang_deg = (int(ang_raw) / 60000.0) if ang_raw.lstrip("-").isdigit() else 0.0
        theta = math.radians(ang_deg)
        c_t, s_t = math.cos(theta), math.sin(theta)
        denom = max(1e-6, abs(c_t) + abs(s_t))
        t_pos = max(0.0, min(1.0, 0.5 + ((nu - 0.5) * c_t + (nv - 0.5) * s_t) / denom))
    elif path_el is not None:
        ftr = path_el.find("a:fillToRect", NS)
        if ftr is not None:
            l_f = (int(ftr.get("l", "50000")) / 100000.0) if (ftr.get("l") or "").lstrip("-").isdigit() else 0.5
            t_f = (int(ftr.get("t", "50000")) / 100000.0) if (ftr.get("t") or "").lstrip("-").isdigit() else 0.5
            r_f = (int(ftr.get("r", "50000")) / 100000.0) if (ftr.get("r") or "").lstrip("-").isdigit() else 0.5
            b_f = (int(ftr.get("b", "50000")) / 100000.0) if (ftr.get("b") or "").lstrip("-").isdigit() else 0.5
            cx = max(0.0, min(1.0, 0.5 * (l_f + (1.0 - r_f))))
            cy = max(0.0, min(1.0, 0.5 * (t_f + (1.0 - b_f))))
        else:
            cx, cy = 0.5, 0.5
        if (path_el.get("path") or "").lower() == "circle":
            max_r = max(1e-4, math.hypot(max(cx, 1.0 - cx), max(cy, 1.0 - cy)))
            t_pos = min(1.0, math.hypot(nu - cx, nv - cy) / max_r)
        else:
            dx = max(1e-4, max(cx, 1.0 - cx))
            dy = max(1e-4, max(cy, 1.0 - cy))
            t_pos = min(1.0, max(abs(nu - cx) / dx, abs(nv - cy) / dy))
    else:
        t_pos = nu

    if t_pos <= raw_stops[0][0]:
        return (raw_stops[0][1], raw_stops[0][2], lum_span)
    if t_pos >= raw_stops[-1][0]:
        return (raw_stops[-1][1], raw_stops[-1][2], lum_span)
    for idx in range(len(raw_stops) - 1):
        p0, h0, a0 = raw_stops[idx]
        p1, h1, a1 = raw_stops[idx + 1]
        if p0 <= t_pos <= p1:
            span = p1 - p0
            frac = (t_pos - p0) / span if span > 1e-6 else 0.0
            return (mix_hex(h0, h1, frac), a0 * (1.0 - frac) + a1 * frac, lum_span)
    return (raw_stops[-1][1], raw_stops[-1][2], lum_span)


def _blip_alpha_mod(blip_el: ET._Element) -> float:
    amf = blip_el.find("a:alphaModFix", NS)
    if amf is not None:
        amt = amf.get("amt", "100000")
        if amt.lstrip("-").isdigit():
            return max(0.0, min(1.0, int(amt) / 100000.0))
    return 1.0


def _sample_fill_node_hex(
    pkg: Package,
    owner_part: str | None,
    fill_el: ET._Element,
    theme_colors: dict[str, str],
    *,
    u: float = 0.35,
    v: float = 0.38,
    ph_base: str | None = None,
    ph_transforms: Sequence[ET._Element] | None = None,
) -> tuple[str | None, float, float, str | None]:
    """Evaluate a DrawingML fill tag -> `(hex_or_None, alpha, lum_span, media_part_or_None)`."""
    tag = local(fill_el)
    if tag == "noFill":
        return (None, 0.0, 0.0, None)
    if tag == "solidFill":
        res = _resolve_color_with_ph(fill_el, theme_colors, ph_base=ph_base, ph_transforms=ph_transforms)
        if res is not None:
            return (res[0], float(res[1]), 0.0, None)
        return (None, 0.0, 0.0, None)
    if tag == "gradFill":
        gres = _sample_grad_fill_hex(
            fill_el,
            theme_colors,
            u=u,
            v=v,
            ph_base=ph_base,
            ph_transforms=ph_transforms,
        )
        if gres is not None:
            return (gres[0], gres[1], gres[2], None)
        return (None, 0.0, 0.0, None)
    if tag == "blipFill" and owner_part:
        blip = fill_el.find("a:blip", NS)
        if blip is not None:
            rid = blip.get(R + "embed", "")
            rmap = {r["id"]: r["resolved"] for r in pkg.relationships(owner_part) if not r["external"]}
            mp = rmap.get(rid)
            if mp and mp in pkg.parts:
                sampled = _sample_image_pixel_hex(pkg.parts[mp], u, v)
                if sampled is not None:
                    eff_alpha = sampled[1] * _blip_alpha_mod(blip)
                    return (sampled[0], eff_alpha, 0.0, mp)
        return (None, 0.0, 0.0, None)
    return (None, 0.0, 0.0, None)


def _sample_bg_node_detail(
    pkg: Package,
    owner_part: str,
    root_el: ET._Element,
    theme_colors: dict[str, str] | None = None,
    *,
    u: float = 0.35,
    v: float = 0.38,
) -> tuple[str | None, bool, float, str | None]:
    """Resolve `<p:cSld>/<p:bg>` (`bgPr` or `bgRef`) -> `(hex_or_None, has_bg_node, lum_span, media_part)`."""
    bg_el = root_el.find("./p:cSld/p:bg", NS)
    if bg_el is None:
        return (None, False, 0.0, None)

    eff_tc, fmt_owner, fmt_scheme = _resolve_owner_theme_context(pkg, owner_part, fallback_theme_colors=theme_colors)

    bg_pr = bg_el.find("p:bgPr", NS)
    if bg_pr is not None:
        for ft in ("noFill", "solidFill", "gradFill", "blipFill"):
            fill_node = bg_pr.find(f"a:{ft}", NS)
            if fill_node is None:
                continue
            hx, alpha, lum_span, mp = _sample_fill_node_hex(pkg, owner_part, fill_node, eff_tc, u=u, v=v)
            if hx is not None and (ft != "blipFill" or alpha > 0.7) and (ft == "blipFill" or alpha > 0.05):
                return (hx, True, lum_span, mp)
            return (None, True, lum_span, mp)
        return (None, True, 0.0, None)

    bg_ref = bg_el.find("p:bgRef", NS)
    if bg_ref is not None:
        idx_raw = bg_ref.get("idx", "0")
        idx = int(idx_raw) if idx_raw.lstrip("-").isdigit() else 0
        if idx in (0, 1000):
            return (None, True, 0.0, None)

        ph_base: str | None = None
        ph_transforms: list[ET._Element] = []
        for tag in _COLOR_CHILD_TAGS:
            clr_el = bg_ref.find(f"a:{tag}", NS)
            if clr_el is not None:
                ph_base = _raw_color_base(clr_el, eff_tc)
                ph_transforms = [c for c in clr_el if isinstance(c.tag, str)]
                break
        ref_resolved = _resolve_color_with_ph(bg_ref, eff_tc)
        if ph_base is None and "bg1" in eff_tc:
            ph_base = eff_tc["bg1"]

        style_el: ET._Element | None = None
        if fmt_scheme is not None:
            if idx >= 1001:
                bg_lst = fmt_scheme.find("a:bgFillStyleLst", NS)
                if bg_lst is not None:
                    children = [c for c in bg_lst if isinstance(c.tag, str)]
                    pos = idx - 1001
                    if 0 <= pos < len(children):
                        style_el = children[pos]
            elif 1 <= idx <= 999:
                f_lst = fmt_scheme.find("a:fillStyleLst", NS)
                if f_lst is not None:
                    children = [c for c in f_lst if isinstance(c.tag, str)]
                    pos = idx - 1
                    if 0 <= pos < len(children):
                        style_el = children[pos]

        if style_el is not None:
            hx, alpha, lum_span, mp = _sample_fill_node_hex(
                pkg,
                fmt_owner or owner_part,
                style_el,
                eff_tc,
                u=u,
                v=v,
                ph_base=ph_base,
                ph_transforms=ph_transforms,
            )
            if hx is not None and alpha > 0.05:
                return (hx, True, lum_span, mp)
            if local(style_el) == "noFill":
                return (None, True, 0.0, None)

        if ref_resolved is not None and ref_resolved[1] > 0.05:
            return (ref_resolved[0], True, 0.0, None)
        return (None, True, 0.0, None)

    return (None, True, 0.0, None)


def _sample_bg_node_hex(
    pkg: Package,
    owner_part: str,
    root_el: ET._Element,
    theme_colors: dict[str, str] | None = None,
    *,
    u: float = 0.35,
    v: float = 0.38,
) -> tuple[str | None, bool]:
    """Return `(hex_or_None, has_explicit_bg_node)` from `<p:cSld>/<p:bg>` (`bgPr` or `bgRef`)."""
    hx, has_bg, _, _ = _sample_bg_node_detail(pkg, owner_part, root_el, theme_colors, u=u, v=v)
    return (hx, has_bg)


def _box_covers_stage(
    box: tuple[float, float, float, float],
    sw_pt: float,
    sh_pt: float,
    *,
    full_canvas: bool,
) -> bool:
    x0, y0, w, h = box
    if w <= 0.0 or h <= 0.0:
        return False
    vis_w = max(0.0, min(x0 + w, sw_pt) - max(x0, 0.0))
    vis_h = max(0.0, min(y0 + h, sh_pt) - max(y0, 0.0))
    if full_canvas:
        return (
            x0 <= 0.03 * sw_pt
            and y0 <= 0.03 * sh_pt
            and (x0 + w) >= 0.97 * sw_pt
            and (y0 + h) >= 0.97 * sh_pt
            and vis_w >= 0.96 * sw_pt
            and vis_h >= 0.96 * sh_pt
        )
    return (
        x0 <= 0.15 * sw_pt
        and y0 <= 0.15 * sh_pt
        and vis_w >= 0.65 * sw_pt
        and vis_h >= 0.65 * sh_pt
    )


def _slide_bg_hex_with_origin(
    pkg: Package,
    slide_part: str,
    slide_root: ET._Element,
    default_bg: str,
    theme_colors: dict[str, str] | None = None,
) -> tuple[str, str]:
    """Resolve `(bg_hex, origin)` via `slide -> slideLayout -> slideMaster` `<p:bg>` and full-bleed stack."""
    lay_part = _find_slide_layout_part(pkg, slide_part)
    mst_part = _find_slide_master_part(pkg, lay_part)
    eff_tc, _, _ = _resolve_owner_theme_context(pkg, slide_part, fallback_theme_colors=theme_colors)

    lay_root = pkg.xml(lay_part) if lay_part and lay_part in pkg.parts else None
    mst_root = pkg.xml(mst_part) if mst_part and mst_part in pkg.parts else None

    bg_hx: str | None = None
    bg_source: str | None = None
    bg_origin = "default"
    for src_tag, part_name, r_el in (
        ("slide", slide_part, slide_root),
        ("layout", lay_part, lay_root),
        ("master", mst_part, mst_root),
    ):
        if not part_name or r_el is None:
            continue
        hx, has_bg = _sample_bg_node_hex(pkg, part_name, r_el, eff_tc)
        if has_bg:
            bg_hx = hx
            if hx is not None:
                bg_source = src_tag
                if src_tag == "master":
                    is_ref = r_el.find("./p:cSld/p:bg/p:bgRef", NS) is not None and r_el.find("./p:cSld/p:bg/p:bgPr", NS) is None
                    bg_origin = "master_bgref" if is_ref else "master_bgpr"
                else:
                    bg_origin = f"{src_tag}_bg"
            break

    sw_pt, sh_pt = _resolve_slide_size_pt(pkg)
    sample_x, sample_y = 0.35 * sw_pt, 0.38 * sh_pt
    show_master = (
        slide_root.get("showMasterSp") not in ("0", "false")
        and (lay_root is None or lay_root.get("showMasterSp") not in ("0", "false"))
    )

    layers: list[tuple[str, str, ET._Element]] = []
    if mst_part and mst_root is not None and show_master and bg_source != "slide":
        layers.append(("master", mst_part, mst_root))
    if lay_part and lay_root is not None:
        layers.append(("layout", lay_part, lay_root))
    layers.append(("slide", slide_part, slide_root))

    cur_bg = bg_hx if bg_hx is not None else clamp_hex(default_bg)
    found_bg = bg_hx is not None
    full_canvas_only = bg_hx is not None

    for _, owner_p, owner_root in layers:
        sp_tree = owner_root.find("./p:cSld/p:spTree", NS)
        if sp_tree is None:
            continue
        owner_rmap = {r["id"]: r["resolved"] for r in pkg.relationships(owner_p) if not r["external"]}
        for ln, node, raw_box in _iter_tree_world(sp_tree):
            if ln not in ("sp", "pic"):
                continue
            if node.find(".//p:ph", NS) is not None:
                continue
            box = _rot_adjusted_box_pt(node, raw_box)
            if not _box_covers_stage(box, sw_pt, sh_pt, full_canvas=full_canvas_only):
                continue
            if full_canvas_only:
                txt = "".join(t.text or "" for t in node.findall(".//a:t", NS)).strip()
                if txt:
                    continue
            nx0, ny0, nw, nh = box
            lu = max(0.0, min(1.0, (sample_x - nx0) / max(1.0, nw)))
            lv = max(0.0, min(1.0, (sample_y - ny0) / max(1.0, nh)))

            if ln == "sp":
                fill = _shape_fill_hex(node, eff_tc, u=lu, v=lv)
                if fill is not None and fill[1] >= 0.70:
                    cur_bg = composite_over_hex(fill[0], cur_bg, fill[1]) if found_bg else fill[0]
                    found_bg = True
                    bg_origin = "full_bleed"
                    continue
                sp_blip = node.find("p:spPr/a:blipFill/a:blip", NS)
                if sp_blip is not None:
                    mp = owner_rmap.get(sp_blip.get(R + "embed", ""))
                    if mp and mp in pkg.parts:
                        sampled = _sample_image_pixel_hex(pkg.parts[mp], lu, lv)
                        if sampled is not None:
                            eff_a = sampled[1] * _blip_alpha_mod(sp_blip)
                            if eff_a >= 0.70:
                                cur_bg = composite_over_hex(sampled[0], cur_bg, eff_a) if found_bg else sampled[0]
                                found_bg = True
                                bg_origin = "full_bleed"
            else:
                blip = node.find(".//a:blip", NS)
                if blip is not None:
                    mp = owner_rmap.get(blip.get(R + "embed", ""))
                    if mp and mp in pkg.parts:
                        sampled = _sample_image_pixel_hex(pkg.parts[mp], lu, lv)
                        if sampled is not None:
                            eff_a = sampled[1] * _blip_alpha_mod(blip)
                            if eff_a >= 0.70:
                                cur_bg = composite_over_hex(sampled[0], cur_bg, eff_a) if found_bg else sampled[0]
                                found_bg = True
                                bg_origin = "full_bleed"

    if found_bg:
        return (cur_bg, bg_origin)
    return (clamp_hex(default_bg), "default")


def _slide_bg_hex(
    pkg: Package,
    slide_part: str,
    slide_root: ET._Element,
    default_bg: str,
    theme_colors: dict[str, str] | None = None,
) -> str:
    """Resolve slide background via `slide -> slideLayout -> slideMaster` `<p:bg>` and full-bleed backdrop stack."""
    hx, _ = _slide_bg_hex_with_origin(pkg, slide_part, slide_root, default_bg, theme_colors=theme_colors)
    return hx


def resolve_deck_audit_palette(
    pkg: Package,
    palette_hint: str | Palette | None = None,
    mode_hint: str = "auto",
) -> Palette:
    """Resolve the audit palette by inspecting inherited backgrounds and full-bleed backdrops."""
    if isinstance(palette_hint, Palette):
        return palette_hint
    eff_mode = mode_hint if mode_hint in ("scientific", "flagship_3d") else "scientific"
    if palette_hint is not None:
        raw = str(palette_hint).strip()
        if raw and raw.lower() != "auto":
            return get_palette(raw, mode=eff_mode)

    bg_samples: list[str] = []
    text_lums: list[float] = []
    base_tc = _extract_theme_colors(pkg.parts)

    for sp in pkg.slides()[:6]:
        try:
            root = pkg.xml(sp)
        except Exception:
            continue
        slide_tc, _, _ = _resolve_owner_theme_context(pkg, sp, fallback_theme_colors=base_tc)
        bg_a = _slide_bg_hex(pkg, sp, root, "808080", theme_colors=slide_tc)
        bg_b = _slide_bg_hex(pkg, sp, root, "7F8182", theme_colors=slide_tc)
        if bg_a == bg_b:
            bg_samples.append(bg_a)

        for sf in root.findall(".//a:rPr/a:solidFill", NS)[:24]:
            res = _resolve_color_with_ph(sf, slide_tc)
            if res is not None:
                text_lums.append(relative_luminance(res[0]))

    if bg_samples:
        lums = [relative_luminance(h) for h in bg_samples]
        med_lum = statistics.median(lums)
        mean_lum = sum(lums) / len(lums)
        rep_lum = med_lum if len(bg_samples) >= 3 else mean_lum
        if rep_lum < 0.25:
            dark_cands = [p for p in PALETTES.values() if p.is_dark_stage]
            chromatic_dark = [p for p in dark_cands if hex_to_oklch(p.primary)[1] >= 0.04]
            chromatic_bgs = [h for h in bg_samples if hex_to_oklch(h)[1] > 0.03]
            if chromatic_bgs and (chromatic_dark or dark_cands):
                pool = chromatic_dark or dark_cands
                _, _, h_avg = hex_to_oklch(chromatic_bgs[0])
                return min(
                    pool,
                    key=lambda p: abs(((hex_to_oklch(p.primary)[2] - h_avg + 180.0) % 360.0) - 180.0),
                )
            return get_palette("neon_blue", mode="flagship_3d")
        if mode_hint == "flagship_3d":
            return get_palette("cobalt_executive", mode="flagship_3d")
        return get_palette("nsfc_navy", mode="scientific")

    if text_lums and (sum(text_lums) / len(text_lums)) > 0.52:
        return get_palette("neon_blue", mode="flagship_3d")
    if mode_hint == "flagship_3d":
        return get_palette("cobalt_executive", mode="flagship_3d")
    return get_palette("nsfc_navy", mode="scientific")


def _shape_fill_hex(
    sp_el: ET._Element,
    theme_colors: dict[str, str] | None = None,
    *,
    u: float = 0.5,
    v: float = 0.5,
) -> tuple[str, float] | None:
    sp_pr = sp_el.find("p:spPr", NS)
    tc = theme_colors or {}
    if sp_pr is not None:
        gf = sp_pr.find("a:gradFill", NS)
        if gf is not None:
            gres = _sample_grad_fill_hex(gf, tc, u=u, v=v)
            if gres is not None and gres[1] >= 0.25:
                return (gres[0], float(gres[1]))
            return None
        sf = sp_pr.find("a:solidFill", NS)
        if sf is not None:
            res = _resolve_color_with_ph(sf, tc)
            if res is not None and res[1] >= 0.25:
                return (res[0], float(res[1]))
            return None
        for tag in ("noFill", "blipFill", "pattFill", "grpFill"):
            if sp_pr.find(f"a:{tag}", NS) is not None:
                return None
    if tc:
        info = _extract_shape_fill_info(sp_el, tc)
        if info["fill_hex"] is not None:
            return (info["fill_hex"], float(info["fill_alpha"]))
        return None
    fill_ref = sp_el.find("p:style/a:fillRef", NS)
    if fill_ref is not None and (fill_ref.get("idx") or "0") != "0":
        res = _resolve_color_with_ph(fill_ref, tc)
        if res is not None and res[1] >= 0.25:
            return (res[0], float(res[1]))
    return None


def _shape_grad_lum_span(sp_el: ET._Element, theme_colors: dict[str, str] | None = None) -> float:
    gf = sp_el.find("p:spPr/a:gradFill", NS)
    if gf is None:
        return 0.0
    gres = _sample_grad_fill_hex(gf, theme_colors or {}, u=0.5, v=0.5)
    return gres[2] if gres is not None else 0.0


def _rot_adjusted_box_pt(el: ET._Element, box_pt: tuple[float, float, float, float]) -> tuple[float, float, float, float]:
    """Adjust bounding box when a shape is rotated 90 or 270 degrees around its center."""
    xf = el.find("p:spPr/a:xfrm", NS)
    if xf is None:
        return box_pt
    rot_raw = xf.get("rot")
    if not rot_raw or not rot_raw.lstrip("-").isdigit():
        return box_pt
    rot_mod = int(rot_raw) % 21600000
    if 4500000 <= rot_mod <= 6300000 or 15300000 <= rot_mod <= 17100000:
        x0, y0, w, h = box_pt
        cx, cy = x0 + w * 0.5, y0 + h * 0.5
        return (cx - h * 0.5, cy - w * 0.5, h, w)
    return box_pt


def _collect_layered_world_items(
    pkg: Package,
    slide_part: str,
    slide_root: ET._Element | None,
    tree: ET._Element,
) -> tuple[list[tuple[str, ET._Element, tuple[float, float, float, float]]], dict[int, str], dict[str, dict[str, str]]]:
    """Build bottom-up z-order list across `slideMaster` -> `slideLayout` -> `slide`."""
    items: list[tuple[str, ET._Element, tuple[float, float, float, float]]] = []
    owner_by_id: dict[int, str] = {}
    rel_maps: dict[str, dict[str, str]] = {}

    def _get_rmap(part_name: str) -> dict[str, str]:
        if part_name not in rel_maps:
            rel_maps[part_name] = {r["id"]: r["resolved"] for r in pkg.relationships(part_name) if not r["external"]}
        return rel_maps[part_name]

    _get_rmap(slide_part)
    lay_part = _find_slide_layout_part(pkg, slide_part)
    mst_part = _find_slide_master_part(pkg, lay_part)
    lay_root = pkg.xml(lay_part) if lay_part and lay_part in pkg.parts else None
    mst_root = pkg.xml(mst_part) if mst_part and mst_part in pkg.parts else None

    show_master = (
        (slide_root is None or slide_root.get("showMasterSp") not in ("0", "false"))
        and (lay_root is None or lay_root.get("showMasterSp") not in ("0", "false"))
    )

    for cond, part_name, r_el in (
        (show_master and mst_part is not None and mst_root is not None, mst_part, mst_root),
        (lay_part is not None and lay_root is not None, lay_part, lay_root),
    ):
        if not cond or not part_name or r_el is None:
            continue
        _get_rmap(part_name)
        anc_tree = r_el.find("./p:cSld/p:spTree", NS)
        if anc_tree is None:
            continue
        for ln, node, box in _iter_tree_world(anc_tree):
            if ln not in ("sp", "pic"):
                continue
            if node.find(".//p:ph", NS) is not None:
                continue
            adj = _rot_adjusted_box_pt(node, box)
            items.append((ln, node, adj))
            owner_by_id[id(node)] = part_name

    for ln, node, box in _iter_tree_world(tree):
        if ln in ("sp", "pic", "graphicFrame"):
            adj = _rot_adjusted_box_pt(node, box)
            items.append((ln, node, adj))
            owner_by_id[id(node)] = slide_part

    return items, owner_by_id, rel_maps


def _sample_rendered_png_backdrop(
    png_im: Image.Image,
    box_pt: tuple[float, float, float, float],
    slide_size_pt: tuple[float, float],
    fg_hints: Sequence[str] = (),
) -> str | None:
    """Sample inset border strips inside `box_pt` in rendered PNG away from text and strokes."""
    sw_pt, sh_pt = max(1.0, slide_size_pt[0]), max(1.0, slide_size_pt[1])
    img_w, img_h = png_im.size
    if img_w <= 4 or img_h <= 4:
        return None
    tx0, ty0, tw, th = box_pt
    if tw <= 2.0 or th <= 2.0:
        return None

    x0 = max(0, min(img_w - 2, round(tx0 / sw_pt * img_w)))
    y0 = max(0, min(img_h - 2, round(ty0 / sh_pt * img_h)))
    x1 = max(x0 + 2, min(img_w, round((tx0 + tw) / sw_pt * img_w)))
    y1 = max(y0 + 2, min(img_h, round((ty0 + th) / sh_pt * img_h)))
    bw, bh = x1 - x0, y1 - y0
    mx = max(1, min(8, round(bw * 0.04)))
    my = max(1, min(8, round(bh * 0.06)))
    if x0 + mx >= x1 - mx:
        mx = 0
    if y0 + my >= y1 - my:
        my = 0

    coords: list[tuple[int, int]] = []
    for k in range(9):
        frac = 0.08 + 0.84 * (k / 8.0)
        sx = max(x0 + mx, min(x1 - 1 - mx, round(x0 + bw * frac)))
        sy = max(y0 + my, min(y1 - 1 - my, round(y0 + bh * frac)))
        coords.append((sx, min(img_h - 1, y0 + my)))
        coords.append((sx, max(0, y1 - 1 - my)))
        coords.append((min(img_w - 1, x0 + mx), sy))
        coords.append((max(0, x1 - 1 - mx), sy))

    fg_rgbs = [
        (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
        for h in fg_hints
        if re.fullmatch(r"[0-9A-Fa-f]{6}", h or "")
    ]
    all_px: list[tuple[int, int, int]] = []
    bg_px: list[tuple[int, int, int]] = []
    for px, py in coords:
        r, g, b = png_im.getpixel((px, py))[:3]
        rgb = (r, g, b)
        all_px.append(rgb)
        if not any((abs(r - fr) + abs(g - fg) + abs(b - fb)) <= 45 for fr, fg, fb in fg_rgbs):
            bg_px.append(rgb)

    pool = bg_px if len(bg_px) >= max(4, len(all_px) // 5) else all_px
    if not pool:
        return None
    buckets: dict[tuple[int, int, int], list[tuple[int, int, int]]] = {}
    for rgb in pool:
        key = (rgb[0] // 16, rgb[1] // 16, rgb[2] // 16)
        buckets.setdefault(key, []).append(rgb)
    best_bucket = max(buckets.values(), key=len)
    best_bucket.sort(key=lambda c: 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2])
    mr, mg, mb = best_bucket[len(best_bucket) // 2]
    return f"{mr:02X}{mg:02X}{mb:02X}"


def _backdrop_with_confidence(
    pkg: Package,
    slide_part: str,
    tree: ET._Element,
    target_sp: ET._Element,
    stage_bg: str,
    rel_map: dict[str, str],
    *,
    theme_colors: dict[str, str] | None = None,
    world_items: list[tuple[str, ET._Element, tuple[float, float, float, float]]] | None = None,
    owner_by_node_id: dict[int, str] | None = None,
    rel_maps_by_owner: dict[str, dict[str, str]] | None = None,
    media_sem_cache: dict[str, dict[str, Any]] | None = None,
    rendered_png_im: Image.Image | None = None,
    slide_size_pt: tuple[float, float] | None = None,
    fg_hints: Sequence[str] = (),
    ignore_master_bg: bool = False,
) -> tuple[str, bool]:
    """Resolve effective backdrop hex underneath ``target_sp`` and whether it is visually uncertain."""
    slide_root: ET._Element | None = None
    try:
        slide_root = pkg.xml(slide_part)
    except Exception:
        pass

    if world_items is None:
        items, auto_owners, auto_rmaps = _collect_layered_world_items(pkg, slide_part, slide_root, tree)
    else:
        items = world_items
        auto_owners = owner_by_node_id or {}
        auto_rmaps = rel_maps_by_owner or {slide_part: rel_map}

    eff_tc = theme_colors if theme_colors is not None else _resolve_owner_theme_context(pkg, slide_part)[0]
    sem_cache = media_sem_cache if media_sem_cache is not None else {}

    def _get_media_sem(mp: str) -> dict[str, Any]:
        if mp not in sem_cache:
            if mp.lower().endswith(".svg") or mp not in pkg.parts:
                sem_cache[mp] = {"is_photographic": False, "is_high_edge_variance": False}
            else:
                sem_cache[mp] = _analyze_media_semantics(pkg.parts[mp])
        return sem_cache[mp]

    t_box = next((b for _, n, b in items if n is target_sp), None)
    if t_box is None:
        rb = read_box_emu(target_sp)
        if rb is None:
            return (stage_bg, False)
        t_box = (rb[0] / EMU * 72.0, rb[1] / EMU * 72.0, rb[2] / EMU * 72.0, rb[3] / EMU * 72.0)
    tx0, ty0, tw, th = t_box
    tcx, tcy = tx0 + tw * 0.5, ty0 + th * 0.5
    sw_pt, sh_pt = slide_size_pt or _resolve_slide_size_pt(pkg)

    own_fill = _shape_fill_hex(target_sp, eff_tc, u=0.5, v=0.5)
    own_grad_span = _shape_grad_lum_span(target_sp, eff_tc)
    own_has_grad = target_sp.find("p:spPr/a:gradFill", NS) is not None
    own_blip_el = target_sp.find("p:spPr/a:blipFill/a:blip", NS)

    if own_fill is not None and not own_has_grad and own_fill[1] >= 0.95:
        if rendered_png_im is not None:
            _ = _sample_rendered_png_backdrop(rendered_png_im, t_box, (sw_pt, sh_pt), fg_hints=fg_hints)
        return (own_fill[0], False)

    cur_bg = stage_bg
    bg_uncertain = False

    # 1. Inspect inherited <p:bg> (`slide -> slideLayout -> slideMaster`) at target center
    try:
        lay_p = _find_slide_layout_part(pkg, slide_part)
        mst_p = _find_slide_master_part(pkg, lay_p)
        cand_parts = (slide_part, lay_p) if ignore_master_bg else (slide_part, lay_p, mst_p)
        for cand_p in cand_parts:
            if not cand_p or cand_p not in pkg.parts:
                continue
            cand_root = pkg.xml(cand_p)
            bg_hx, has_bg, bg_lspan, bg_mp = _sample_bg_node_detail(
                pkg,
                cand_p,
                cand_root,
                eff_tc,
                u=max(0.0, min(1.0, tcx / max(1.0, sw_pt))),
                v=max(0.0, min(1.0, tcy / max(1.0, sh_pt))),
            )
            if has_bg:
                if bg_hx is not None:
                    cur_bg = bg_hx
                    if bg_lspan >= 0.36:
                        bg_uncertain = True
                    elif bg_mp and bg_mp in pkg.parts:
                        sem = _get_media_sem(bg_mp)
                        if sem.get("is_photographic") and sem.get("is_high_edge_variance"):
                            bg_uncertain = True
                break
    except Exception:
        pass

    sample_pts = (
        (tcx, tcy),
        (tx0 + tw * 0.25, ty0 + th * 0.25),
        (tx0 + tw * 0.75, ty0 + th * 0.25),
        (tx0 + tw * 0.25, ty0 + th * 0.75),
        (tx0 + tw * 0.75, ty0 + th * 0.75),
    )

    def _eval_blip_layer(
        blip_node: ET._Element,
        owner_p: str,
        nb: tuple[float, float, float, float],
    ) -> None:
        nonlocal cur_bg, bg_uncertain
        nx0, ny0, nw, nh = nb
        rmap_local = auto_rmaps.get(owner_p) or rel_map
        mp = rmap_local.get(blip_node.get(R + "embed", ""))
        if not mp or mp not in pkg.parts:
            return
        alpha_mod = _blip_alpha_mod(blip_node)
        opaque_samples: list[tuple[str, float]] = []
        semi_count = 0
        for px, py in sample_pts:
            if nx0 <= px <= nx0 + nw and ny0 <= py <= ny0 + nh:
                sampled = _sample_image_pixel_hex(
                    pkg.parts[mp],
                    (px - nx0) / max(1.0, nw),
                    (py - ny0) / max(1.0, nh),
                )
                if sampled is not None:
                    raw_a = sampled[1]
                    eff_a = raw_a * alpha_mod
                    if raw_a >= 0.82:
                        opaque_samples.append((sampled[0], eff_a))
                    elif eff_a >= 0.15:
                        semi_count += 1
        # Require >= 4/5 opaque sample points so sparse glow beams do not override cur_bg
        if len(opaque_samples) >= 4:
            opaque_samples.sort(key=lambda item: relative_luminance(item[0]))
            med_hex, med_alpha = opaque_samples[len(opaque_samples) // 2]
            if med_alpha >= 0.25:
                cur_bg = composite_over_hex(med_hex, cur_bg, med_alpha)
                lums = [relative_luminance(h) for h, _ in opaque_samples]
                pic_lspan = max(lums) - min(lums)
                sem = _get_media_sem(mp)
                if med_alpha >= 0.50:
                    if (sem.get("is_photographic") and sem.get("is_high_edge_variance")) or pic_lspan >= 0.36:
                        bg_uncertain = True
                    elif med_alpha >= 0.85:
                        bg_uncertain = False
        elif semi_count >= 2:
            # Semi-transparent lighting / gradient overlay across target box adds backdrop uncertainty
            bg_uncertain = True

    # 2. Scan bottom-up layered shapes & pictures up to target_sp
    for loc, node, nb in items:
        if node is target_sp:
            break
        if loc not in ("sp", "pic"):
            continue
        nx0, ny0, nw, nh = nb
        if nx0 <= tcx <= nx0 + nw and ny0 <= tcy <= ny0 + nh:
            owner_p = auto_owners.get(id(node), slide_part)
            if loc == "sp":
                lu = max(0.0, min(1.0, (tcx - nx0) / max(1.0, nw)))
                lv = max(0.0, min(1.0, (tcy - ny0) / max(1.0, nh)))
                fill = _shape_fill_hex(node, eff_tc, u=lu, v=lv)
                if fill is not None and fill[1] >= 0.25:
                    cur_bg = composite_over_hex(fill[0], cur_bg, fill[1])
                    lspan = _shape_grad_lum_span(node, eff_tc)
                    if lspan >= 0.36 and fill[1] >= 0.35:
                        bg_uncertain = True
                    elif fill[1] >= 0.85:
                        bg_uncertain = False
                else:
                    sp_blip = node.find("p:spPr/a:blipFill/a:blip", NS)
                    if sp_blip is not None:
                        _eval_blip_layer(sp_blip, owner_p, nb)
            else:
                blip = node.find(".//a:blip", NS)
                if blip is not None:
                    _eval_blip_layer(blip, owner_p, nb)

    # 3. Apply target_sp's own fill if present
    if own_fill is not None and own_fill[1] > 0.05:
        cur_bg = composite_over_hex(own_fill[0], cur_bg, own_fill[1])
        if own_has_grad and own_grad_span >= 0.36 and own_fill[1] >= 0.35:
            bg_uncertain = True
        elif own_fill[1] >= 0.85:
            bg_uncertain = False
    elif own_blip_el is not None:
        _eval_blip_layer(own_blip_el, slide_part, t_box)

    # 4. Confirm against rendered PNG if provided
    if rendered_png_im is not None:
        png_hex = _sample_rendered_png_backdrop(rendered_png_im, t_box, (sw_pt, sh_pt), fg_hints=fg_hints)
        if png_hex is not None:
            if bg_uncertain or own_fill is None or own_fill[1] < 0.90:
                cur_bg = png_hex
            bg_uncertain = False

    return (cur_bg, bg_uncertain)


def _backdrop_for_shape(
    pkg: Package,
    slide_part: str,
    tree: ET._Element,
    target_sp: ET._Element,
    stage_bg: str,
    rel_map: dict[str, str],
    *,
    theme_colors: dict[str, str] | None = None,
    world_items: list[tuple[str, ET._Element, tuple[float, float, float, float]]] | None = None,
) -> str:
    """Resolve effective background color underneath ``target_sp`` by scanning world z-order (<p:sp> + <p:pic>)."""
    bg_hex, _ = _backdrop_with_confidence(
        pkg,
        slide_part,
        tree,
        target_sp,
        stage_bg,
        rel_map,
        theme_colors=theme_colors,
        world_items=world_items,
    )
    return bg_hex


_MEDIUM_OR_BOLD_FONT_TOKENS = (
    "medium",
    "bold",
    "semibold",
    "heavy",
    "black",
    "优设标题黑",
    "创客贴金刚体",
    "行楷",
    "手书",
    "opposans b",
    "opposans m",
    "opposans h",
)


def _run_is_bold_or_heavy(rpr: ET._Element) -> bool:
    if rpr.get("b") in ("1", "true"):
        return True
    for tag in ("ea", "latin"):
        el = rpr.find(f"a:{tag}", NS)
        face = (el.get("typeface") or "").strip().lower() if el is not None else ""
        if face and any(tok in face for tok in _MEDIUM_OR_BOLD_FONT_TOKENS):
            return True
    return False


def _min_contrast_for_run(
    rpr: ET._Element,
    sz_pt: float,
    *,
    is_chroma_badge: bool,
    is_dark_stage: bool,
    fg_lum: float,
    for_repair: bool = False,
) -> float:
    is_bold_attr = rpr.get("b") in ("1", "true")
    is_heavy = _run_is_bold_or_heavy(rpr)
    if is_chroma_badge and is_dark_stage and fg_lum >= 0.45 and (is_heavy or sz_pt >= 14.0):
        return 1.80
    if sz_pt >= 18.0 or (sz_pt >= 14.0 and is_bold_attr):
        return 3.0
    if sz_pt >= 10.5 and is_bold_attr and is_chroma_badge:
        return 3.0
    return 4.5 if for_repair else 4.2


_FILL_TAGS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")


def _insert_fill_into_rpr(rpr: ET._Element, fill_el: ET._Element) -> None:
    """Insert a DrawingML fill element in strict ECMA-376 `<a:rPr>` order (right after `<a:ln>`)."""
    for ft in _FILL_TAGS:
        for old in list(rpr.findall(f"a:{ft}", NS)):
            rpr.remove(old)
    ln_tag = "{" + NS["a"] + "}ln"
    pos = 0
    for idx, ch in enumerate(rpr):
        if ch.tag == ln_tag:
            pos = idx + 1
    rpr.insert(pos, fill_el)


def _is_hue_clash_contrast(fg_hex: str, bg_hex: str, ratio: float) -> bool:
    """Detect vibrancy / red-on-mint hue clashes where saturated opponent hues yield fatigue below 6.0 WCAG."""
    if ratio >= 6.0:
        return False
    if relative_luminance(bg_hex) < 0.25 and ratio >= 3.0:
        return False
    _, c_bg, h_bg = hex_to_oklch(bg_hex)
    _, c_fg, h_fg = hex_to_oklch(fg_hex)
    if c_bg < 0.045 or c_fg < 0.095:
        return False
    dh = abs(((h_fg - h_bg + 180.0) % 360.0) - 180.0)
    return dh >= 85.0


def _tint_or_shade_hex(hex_val: str, factor: float) -> str:
    h = clamp_hex(hex_val)
    r, g, b = (int(h[i : i + 2], 16) for i in (0, 2, 4))
    if factor >= 0.0:
        nr = round(r + (255 - r) * factor)
        ng = round(g + (255 - g) * factor)
        nb = round(b + (255 - b) * factor)
    else:
        scale = max(0.0, 1.0 + factor)
        nr, ng, nb = round(r * scale), round(g * scale), round(b * scale)
    return f"{max(0, min(255, nr)):02X}{max(0, min(255, ng)):02X}{max(0, min(255, nb)):02X}"


def _extract_chart_sp_hex(sp_pr: ET._Element | None, theme_colors: dict[str, str], prefer_line: bool) -> str | None:
    if sp_pr is None:
        return None
    if prefer_line:
        ln_sf = sp_pr.find("a:ln/a:solidFill", NS)
        if ln_sf is not None:
            res = _resolve_color_el(ln_sf, theme_colors)
            if res is not None:
                return res[0]
    sf = sp_pr.find("a:solidFill", NS)
    if sf is not None:
        res = _resolve_color_el(sf, theme_colors)
        if res is not None:
            return res[0]
    gf = sp_pr.find("a:gradFill", NS)
    if gf is not None:
        for gs in gf.findall("a:gsLst/a:gs", NS):
            res = _resolve_color_el(gs, theme_colors)
            if res is not None:
                return res[0]
    if not prefer_line:
        ln_sf = sp_pr.find("a:ln/a:solidFill", NS)
        if ln_sf is not None:
            res = _resolve_color_el(ln_sf, theme_colors)
            if res is not None:
                return res[0]
    return None


def _recolor_chart_sp_pr(sp_pr: ET._Element, new_hex: str, prefer_line: bool) -> None:
    nh = clamp_hex(new_hex)
    a_ns = NS["a"]
    if prefer_line:
        ln = sp_pr.find("a:ln", NS)
        if ln is None:
            ln = ET.SubElement(sp_pr, f"{{{a_ns}}}ln", w="25400")
        old_sf = ln.find("a:solidFill", NS)
        if old_sf is not None:
            ln.remove(old_sf)
        sf_new = ET.Element(f"{{{a_ns}}}solidFill")
        ET.SubElement(sf_new, f"{{{a_ns}}}srgbClr", val=nh)
        ln.insert(0, sf_new)
        old_body_sf = sp_pr.find("a:solidFill", NS)
        if old_body_sf is not None:
            old_body_sf.clear()
            ET.SubElement(old_body_sf, f"{{{a_ns}}}srgbClr", val=nh)
        return

    gf = sp_pr.find("a:gradFill", NS)
    if gf is not None:
        gs_lst = gf.find("a:gsLst", NS)
        if gs_lst is not None:
            gs_els = gs_lst.findall("a:gs", NS)
            for idx, gs in enumerate(gs_els):
                for ch in list(gs):
                    gs.remove(ch)
                stop_hex = nh if idx == 0 else _tint_or_shade_hex(nh, -0.22)
                ET.SubElement(gs, f"{{{a_ns}}}srgbClr", val=stop_hex)
            return

    for tag in ("solidFill", "noFill"):
        old = sp_pr.find(f"{{{a_ns}}}{tag}")
        if old is not None:
            sp_pr.remove(old)
    sf_new = ET.Element(f"{{{a_ns}}}solidFill")
    ET.SubElement(sf_new, f"{{{a_ns}}}srgbClr", val=nh)
    insert_idx = 0
    for idx, ch in enumerate(list(sp_pr)):
        if local(ch) in ("xfrm", "prstGeom", "custGeom"):
            insert_idx = idx + 1
    sp_pr.insert(insert_idx, sf_new)


def _series_colors_collapsed(colors: list[str], min_oklab_dist: float = 0.11) -> bool:
    for i in range(len(colors)):
        for j in range(i + 1, len(colors)):
            if oklab_distance(colors[i], colors[j]) < min_oklab_dist:
                return True
    return False


def _audit_and_repair_chart_series_distinction(
    pkg: Package,
    slide_part: str,
    stage_bg: str,
    palette: Palette,
    theme_colors: dict[str, str],
    *,
    auto_repair: bool = True,
) -> tuple[int, dict[str, bytes]]:
    """Inspect `<c:chart>` parts referenced by `slide_part` and recolor collapsed monochrome series."""
    repairs = 0
    chart_updates: dict[str, bytes] = {}
    chart_parts = [
        rel["resolved"]
        for rel in pkg.relationships(slide_part)
        if not rel["external"] and rel["resolved"].startswith("ppt/charts/") and rel["resolved"] in pkg.parts
    ]
    theme_accents = [theme_colors.get(f"accent{i}") for i in range(1, 7) if theme_colors.get(f"accent{i}")]
    line_chart_tags = {"lineChart", "line3DChart", "scatterChart", "radarChart"}
    pie_chart_tags = {"pieChart", "pie3DChart", "doughnutChart", "ofPieChart"}

    for cp in chart_parts:
        try:
            c_root = deepcopy(pkg.xml(cp))
        except Exception:
            continue
        plot_area = c_root.find(f".//{{{C_NS}}}plotArea")
        if plot_area is None:
            continue
        chart_changed = False

        for container in list(plot_area):
            ctag = local(container)
            if not ctag.endswith("Chart"):
                continue
            prefer_line = ctag in line_chart_tags
            ser_els = container.findall(f"{{{C_NS}}}ser")
            if len(ser_els) >= 2:
                extracted: list[str] = []
                for idx, ser in enumerate(ser_els):
                    sp_pr = ser.find(f"{{{C_NS}}}spPr")
                    hx = _extract_chart_sp_hex(sp_pr, theme_colors, prefer_line)
                    if hx is None:
                        fallback_pool = theme_accents or list(palette.chart_series)
                        hx = clamp_hex(fallback_pool[idx % len(fallback_pool)], palette.accent)
                    extracted.append(hx)
                if _series_colors_collapsed(extracted):
                    seed_pool = extracted + list(palette.chart_series)
                    distinct = list(ensure_distinct_chart_series(seed_pool, stage_bg, count=len(ser_els)))
                    if len(distinct) >= len(ser_els):
                        for idx, ser in enumerate(ser_els):
                            sp_pr = ser.find(f"{{{C_NS}}}spPr")
                            if sp_pr is None:
                                sp_pr = ET.SubElement(ser, f"{{{C_NS}}}spPr")
                            if extracted[idx].upper() != distinct[idx].upper() or auto_repair:
                                if auto_repair:
                                    _recolor_chart_sp_pr(sp_pr, distinct[idx], prefer_line)
                                    mk_sp = ser.find(f"{{{C_NS}}}marker/{{{C_NS}}}spPr")
                                    if mk_sp is not None:
                                        _recolor_chart_sp_pr(mk_sp, distinct[idx], False)
                                    repairs += 1
                                    chart_changed = True
            elif len(ser_els) == 1 and ctag in pie_chart_tags:
                dpts = ser_els[0].findall(f"{{{C_NS}}}dPt")
                if len(dpts) >= 2:
                    extracted_dp: list[str] = []
                    for idx, dp in enumerate(dpts):
                        sp_pr = dp.find(f"{{{C_NS}}}spPr")
                        hx = _extract_chart_sp_hex(sp_pr, theme_colors, False)
                        if hx is None:
                            fallback_pool = theme_accents or list(palette.chart_series)
                            hx = clamp_hex(fallback_pool[idx % len(fallback_pool)], palette.accent)
                        extracted_dp.append(hx)
                    if _series_colors_collapsed(extracted_dp) and auto_repair:
                        distinct_dp = list(
                            ensure_distinct_chart_series(
                                extracted_dp + list(palette.chart_series),
                                stage_bg,
                                count=len(dpts),
                            )
                        )
                        if len(distinct_dp) >= len(dpts):
                            for idx, dp in enumerate(dpts):
                                sp_pr = dp.find(f"{{{C_NS}}}spPr")
                                if sp_pr is None:
                                    sp_pr = ET.SubElement(dp, f"{{{C_NS}}}spPr")
                                _recolor_chart_sp_pr(sp_pr, distinct_dp[idx], False)
                                repairs += 1
                                chart_changed = True

        if chart_changed:
            chart_updates[cp] = xml_bytes(c_root)

    return repairs, chart_updates


def _repair_shape_contrast(
    sp_node: ET._Element,
    bg_hex: str,
    palette: Palette,
    *,
    is_chroma_badge: bool,
    is_dark_stage: bool,
    is_single_char: bool,
    theme_colors: dict[str, str] | None,
) -> int:
    """Repair unreadable solid text runs while preserving gradFill, hero glyphs, and dark-stage pill contrast."""
    tx = sp_node.find("p:txBody", NS)
    if tx is None:
        return 0
    bg = clamp_hex(bg_hex, palette.stage_bg)
    cand = best_text_on(bg, light_hex=palette.light, dark_hex=palette.dark)
    cand_is_dark = relative_luminance(cand) < 0.25
    changes = 0

    for rpr in list(tx.findall(".//a:r/a:rPr", NS)) + list(tx.findall(".//a:pPr/a:defRPr", NS)):
        sz_raw = rpr.get("sz", "1400")
        sz_pt = int(sz_raw) / 100.0 if sz_raw.isdigit() else 14.0

        gf_node = rpr.find("a:gradFill", NS)
        if gf_node is not None:
            gs_els = gf_node.findall("a:gsLst/a:gs", NS)
            effs = [c for c in (_resolve_color_el(gs, theme_colors or {}) for gs in gs_els) if c is not None]
            if not effs:
                continue
            max_fg_lum = max(relative_luminance(h) for h, _ in effs)
            min_r = _min_contrast_for_run(
                rpr, sz_pt, is_chroma_badge=is_chroma_badge, is_dark_stage=is_dark_stage, fg_lum=max_fg_lum, for_repair=True
            )
            max_ratio = max(
                wcag_contrast(composite_over_hex(h, bg, a) if a < 0.85 else h, bg)
                for h, a in effs
            )
            if max_ratio >= min_r:
                continue
            # Preserve gradient hero text on dark stages unless it sits on a bright solid chroma badge (<1.8 contrast)
            if cand_is_dark and not (is_chroma_badge and relative_luminance(bg) >= 0.55):
                continue
            sf_new = ET.Element("{" + NS["a"] + "}solidFill")
            ET.SubElement(sf_new, "{" + NS["a"] + "}srgbClr", val=cand)
            _insert_fill_into_rpr(rpr, sf_new)
            changes += 1
            continue

        sf_el = rpr.find("a:solidFill", NS)
        if sf_el is None:
            continue
        srgb = sf_el.find("a:srgbClr", NS)
        resolved = _resolve_color_el(sf_el, theme_colors or {})
        if resolved is None:
            if srgb is None:
                continue
            cur_hex = clamp_hex(srgb.get("val", ""), palette.text_main)
            eff_hex, alpha = apply_color_transforms(cur_hex, list(srgb))
        else:
            eff_hex, alpha = resolved
        fg_comp = composite_over_hex(eff_hex, bg, alpha) if alpha < 0.85 else eff_hex
        min_r = _min_contrast_for_run(
            rpr,
            sz_pt,
            is_chroma_badge=is_chroma_badge,
            is_dark_stage=is_dark_stage,
            fg_lum=relative_luminance(fg_comp),
            for_repair=True,
        )
        cur_ratio = wcag_contrast(fg_comp, bg)
        hue_clash = _is_hue_clash_contrast(fg_comp, bg, cur_ratio)
        if cur_ratio >= min_r and not hue_clash:
            continue
        bg_lum = relative_luminance(bg)
        if not hue_clash and cand_is_dark and is_dark_stage and ((bg_lum < 0.50 and sz_pt >= 24.0) or (is_single_char and not (is_chroma_badge and bg_lum >= 0.55))):
            continue
        fix_cand = harmonious_text_color_on(bg, palette, min_ratio=max(min_r, 4.5)) if hue_clash else cand
        if srgb is not None:
            srgb.set("val", fix_cand)
            for tr in list(srgb):
                if local(tr) != "alpha":
                    srgb.remove(tr)
            if alpha < 0.85 and wcag_contrast(composite_over_hex(fix_cand, bg, alpha), bg) < min_r:
                for tr in list(srgb):
                    if local(tr) == "alpha":
                        srgb.remove(tr)
            _insert_fill_into_rpr(rpr, sf_el)
        else:
            for ch in list(sf_el):
                sf_el.remove(ch)
            ET.SubElement(sf_el, "{" + NS["a"] + "}srgbClr", val=fix_cand)
            _insert_fill_into_rpr(rpr, sf_el)
        changes += 1

    return changes


def _rpr_effective_luminance(
    rpr: ET._Element,
    theme_colors: dict[str, str] | None,
) -> float | None:
    sf_el = rpr.find("a:solidFill", NS)
    if sf_el is not None:
        resolved = _resolve_color_el(sf_el, theme_colors or {})
        if resolved is not None:
            return relative_luminance(resolved[0])
        srgb = sf_el.find("a:srgbClr", NS)
        if srgb is not None and srgb.get("val"):
            eff_hex, _ = apply_color_transforms(clamp_hex(srgb.get("val", "")), list(srgb))
            return relative_luminance(eff_hex)
    gf_el = rpr.find("a:gradFill", NS)
    if gf_el is not None:
        gs_els = gf_el.findall("a:gsLst/a:gs", NS)
        effs = [c for c in (_resolve_color_el(gs, theme_colors or {}) for gs in gs_els) if c is not None]
        if effs:
            return max(relative_luminance(h) for h, _ in effs)
    return None


def _repair_dark_stage_char_cluster_coherence(
    sp_entries: list[dict],
    palette: Palette,
    theme_colors: dict[str, str] | None,
    *,
    auto_repair: bool,
) -> tuple[int, set[int]]:
    """Keep single-char hero rows (>=36pt) on dark stages coherently light when siblings are light."""
    hero_indices: list[int] = []
    for idx, entry in enumerate(sp_entries):
        txt_clean = re.sub(r"\s+", "", entry["txt"])
        if len(txt_clean) != 1 or txt_clean.isdigit() or entry["box_pt"] is None:
            continue
        tx = entry["tx"]
        rprs = list(tx.findall(".//a:r/a:rPr", NS)) + list(tx.findall(".//a:pPr/a:defRPr", NS))
        max_sz = max(
            (int(r.get("sz", "0")) / 100.0 for r in rprs if (r.get("sz") or "").isdigit()),
            default=0.0,
        )
        if max_sz >= 36.0:
            hero_indices.append(idx)

    if len(hero_indices) < 2:
        return 0, set()

    def _adjacent(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> bool:
        ax, ay, aw, ah = a
        bx, by, bw, bh = b
        acx, acy = ax + aw * 0.5, ay + ah * 0.5
        bcx, bcy = bx + bw * 0.5, by + bh * 0.5
        gap_x = max(0.0, max(ax, bx) - min(ax + aw, bx + bw))
        gap_y = max(0.0, max(ay, by) - min(ay + ah, by + bh))
        horiz = abs(acy - bcy) <= max(ah, bh, 48.0) * 1.15 and gap_x <= max(aw, bw, 72.0) * 2.0
        vert = abs(acx - bcx) <= max(aw, bw, 48.0) * 1.15 and gap_y <= max(ah, bh, 72.0) * 2.0
        return horiz or vert

    n = len(hero_indices)
    visited = [False] * n
    repairs = 0
    flagged_dark_indices: set[int] = set()
    light_hex = clamp_hex(palette.light, "FFFFFF")
    tx1_hex = clamp_hex((theme_colors or {}).get("tx1", "000000"), "000000")
    tx1_lum = relative_luminance(tx1_hex)

    for i in range(n):
        if visited[i]:
            continue
        queue = [i]
        visited[i] = True
        comp: list[int] = []
        while queue:
            cur = queue.pop(0)
            comp.append(hero_indices[cur])
            cur_box = sp_entries[hero_indices[cur]]["box_pt"]
            for j in range(n):
                if not visited[j] and _adjacent(cur_box, sp_entries[hero_indices[j]]["box_pt"]):
                    visited[j] = True
                    queue.append(j)
        if len(comp) < 2:
            continue

        comp_lums: list[float] = []
        for s_pos in comp:
            tx = sp_entries[s_pos]["tx"]
            run_rprs = tx.findall(".//a:r/a:rPr", NS)
            def_rprs = tx.findall(".//a:pPr/a:defRPr", NS)
            lums = [l for l in (_rpr_effective_luminance(r, theme_colors) for r in run_rprs) if l is not None]
            if not lums:
                lums = [l for l in (_rpr_effective_luminance(r, theme_colors) for r in def_rprs) if l is not None]
            comp_lums.append(max(lums) if lums else tx1_lum)

        if not any(lum >= 0.55 for lum in comp_lums):
            continue

        for s_pos in comp:
            tx = sp_entries[s_pos]["tx"]
            run_rprs = list(tx.findall(".//a:r/a:rPr", NS))
            def_rprs = list(tx.findall(".//a:pPr/a:defRPr", NS))
            def_lums = [l for l in (_rpr_effective_luminance(r, theme_colors) for r in def_rprs) if l is not None]
            fallback_lum = def_lums[0] if def_lums else tx1_lum
            targets = run_rprs if run_rprs else def_rprs
            for rpr in targets:
                lum = _rpr_effective_luminance(rpr, theme_colors)
                eff_lum = lum if lum is not None else fallback_lum
                if eff_lum < 0.25:
                    if auto_repair:
                        sf_new = ET.Element("{" + NS["a"] + "}solidFill")
                        ET.SubElement(sf_new, "{" + NS["a"] + "}srgbClr", val=light_hex)
                        _insert_fill_into_rpr(rpr, sf_new)
                        repairs += 1
                    else:
                        flagged_dark_indices.add(s_pos)

    return repairs, flagged_dark_indices


def _shape_element_label(el: ET._Element, fallback: str) -> str:
    for nv_tag in ("p:nvSpPr/p:cNvPr", "p:nvPicPr/p:cNvPr", "p:nvGraphicFramePr/p:cNvPr"):
        cnv = el.find(nv_tag, NS)
        if cnv is not None:
            name = (cnv.get("name") or "").strip()
            sid = (cnv.get("id") or "").strip()
            if name and sid:
                return f"{name} (id={sid})"
            if name:
                return name
            if sid:
                return f"id={sid}"
    return fallback


def _collect_shape_fg_hints(tx: ET._Element, theme_colors: dict[str, str]) -> list[str]:
    hints: list[str] = []
    for rpr in list(tx.findall(".//a:r/a:rPr", NS)) + list(tx.findall(".//a:pPr/a:defRPr", NS)):
        sf = rpr.find("a:solidFill", NS)
        res = _resolve_color_with_ph(sf, theme_colors) if sf is not None else None
        if res is not None and res[0] not in hints:
            hints.append(res[0])
    return hints


def _resolve_cell_run_color(
    r_el: ET._Element,
    p_el: ET._Element,
    tx_body: ET._Element,
    theme_colors: dict[str, str],
) -> tuple[str, float, bool]:
    """Resolve `(fg_hex, alpha, is_grad)` for a table cell run, falling back to defRPr and `tx1`."""
    rpr = r_el.find("a:rPr", NS)
    p_def = p_el.find("a:pPr/a:defRPr", NS)
    lst_def = tx_body.find("a:lstStyle/a:lvl1pPr/a:defRPr", NS)
    for cand in (rpr, p_def, lst_def):
        if cand is None:
            continue
        sf = cand.find("a:solidFill", NS)
        if sf is not None:
            res = _resolve_color_with_ph(sf, theme_colors)
            if res is not None:
                return (res[0], float(res[1]), False)
        gf = cand.find("a:gradFill", NS)
        if gf is not None:
            gres = _sample_grad_fill_hex(gf, theme_colors, u=0.5, v=0.5)
            if gres is not None:
                return (gres[0], float(gres[1]), True)
    tx1_hex = clamp_hex(theme_colors.get("tx1", "000000"), "000000")
    return (tx1_hex, 1.0, False)


def _audit_and_repair_tables(
    pkg: Package,
    slide_part: str,
    slide_idx: int,
    root: ET._Element,
    tree: ET._Element,
    stage_bg: str,
    rel_map: dict[str, str],
    theme_colors: dict[str, str],
    *,
    auto_repair: bool,
    world_items: list[tuple[str, ET._Element, tuple[float, float, float, float]]],
    owner_by_node_id: dict[int, str],
    rel_maps_by_owner: dict[str, dict[str, str]],
    media_sem_cache: dict[str, dict[str, Any]],
    rendered_png_im: Image.Image | None,
    slide_size_pt: tuple[float, float],
    contrast_issues: list[dict],
    needs_review_issues: list[dict],
    ignore_master_bg: bool = False,
) -> tuple[int, bool]:
    """Audit `<a:tbl>` cell contrast against `<a:tcPr>` fill or underlying stage/card backdrop."""
    repairs = 0
    modified = False
    a_ns = NS["a"]

    for gf_idx, gf_node in enumerate(root.findall(".//p:graphicFrame", NS)):
        tbl = gf_node.find(".//a:tbl", NS)
        if tbl is None:
            continue
        frame_bg, frame_uncertain = _backdrop_with_confidence(
            pkg,
            slide_part,
            tree,
            gf_node,
            stage_bg,
            rel_map,
            theme_colors=theme_colors,
            world_items=world_items,
            owner_by_node_id=owner_by_node_id,
            rel_maps_by_owner=rel_maps_by_owner,
            media_sem_cache=media_sem_cache,
            rendered_png_im=rendered_png_im,
            slide_size_pt=slide_size_pt,
            ignore_master_bg=ignore_master_bg,
        )
        tbl_label_prefix = _shape_element_label(gf_node, f"table_{gf_idx}")

        for ri, tr in enumerate(tbl.findall("a:tr", NS)):
            for ci, tc in enumerate(tr.findall("a:tc", NS)):
                cell_txt = "".join(t.text or "" for t in tc.findall(".//a:t", NS)).strip()
                if not cell_txt:
                    continue
                tc_pr = tc.find("a:tcPr", NS)
                cell_bg = frame_bg
                cell_uncertain = frame_uncertain
                if tc_pr is not None:
                    sf = tc_pr.find("a:solidFill", NS)
                    gf = tc_pr.find("a:gradFill", NS)
                    if sf is not None:
                        res = _resolve_color_with_ph(sf, theme_colors)
                        if res is not None and res[1] > 0.05:
                            cell_bg = composite_over_hex(res[0], frame_bg, res[1])
                            if res[1] >= 0.85:
                                cell_uncertain = False
                    elif gf is not None:
                        gres = _sample_grad_fill_hex(gf, theme_colors, u=0.5, v=0.5)
                        if gres is not None and gres[1] > 0.05:
                            cell_bg = composite_over_hex(gres[0], frame_bg, gres[1])
                            if gres[2] >= 0.36 and gres[1] >= 0.35:
                                cell_uncertain = True
                            elif gres[1] >= 0.85:
                                cell_uncertain = False

                tx_body = tc.find("a:txBody", NS)
                if tx_body is None:
                    continue
                cell_elem = f"table_r{ri}c{ci}"
                cell_flagged = False
                for p_el in tx_body.findall("a:p", NS):
                    runs = p_el.findall("a:r", NS)
                    for r_el in runs:
                        r_txt = "".join(t.text or "" for t in r_el.findall("a:t", NS)).strip()
                        if not r_txt:
                            continue
                        fg_hex, alpha, _ = _resolve_cell_run_color(r_el, p_el, tx_body, theme_colors)
                        fg_comp = composite_over_hex(fg_hex, cell_bg, alpha) if alpha < 0.85 else fg_hex
                        ratio = wcag_contrast(fg_comp, cell_bg)
                        if ratio < 3.0:
                            if auto_repair and not cell_uncertain:
                                fix_hex = best_text_on(cell_bg, light_hex="F8FAFC", dark_hex="0F172A")
                                rpr = r_el.find("a:rPr", NS)
                                if rpr is None:
                                    rpr = ET.Element(f"{{{a_ns}}}rPr", lang="zh-CN")
                                    r_el.insert(0, rpr)
                                sf_new = ET.Element(f"{{{a_ns}}}solidFill")
                                ET.SubElement(sf_new, f"{{{a_ns}}}srgbClr", val=fix_hex)
                                _insert_fill_into_rpr(rpr, sf_new)
                                repairs += 1
                                modified = True
                            elif not cell_flagged:
                                target_bucket = needs_review_issues if cell_uncertain else contrast_issues
                                target_bucket.append({
                                    "slide": slide_idx,
                                    "element": cell_elem,
                                    "table": tbl_label_prefix,
                                    "ratio": round(ratio, 2),
                                    "min": 3.0,
                                    "fg": fg_comp,
                                    "bg": cell_bg,
                                    "text_preview": cell_txt[:40],
                                    **({"reason": "uncertain_backdrop"} if cell_uncertain else {}),
                                })
                                cell_flagged = True
                                break
                    if cell_flagged:
                        break

    return repairs, modified


def _detect_slide_text_overlaps(s_idx: int, sp_entries: list[dict]) -> list[dict]:
    """Detect colliding non-empty text shapes excluding container+label and shadow duplicates."""
    overlaps: list[dict] = []
    n = len(sp_entries)
    for i in range(n):
        ea = sp_entries[i]
        ba = ea.get("box_pt")
        if ba is None or ba[2] <= 0.0 or ba[3] <= 0.0:
            continue
        ax, ay, aw, ah = ba
        area_a = aw * ah
        norm_a = re.sub(r"\s+", "", ea["txt"])
        for j in range(i + 1, n):
            eb = sp_entries[j]
            bb = eb.get("box_pt")
            if bb is None or bb[2] <= 0.0 or bb[3] <= 0.0:
                continue
            bx, by, bw, bh = bb
            area_b = bw * bh
            ix = max(0.0, min(ax + aw, bx + bw) - max(ax, bx))
            iy = max(0.0, min(ay + ah, by + bh) - max(ay, by))
            inter = ix * iy
            min_area = min(area_a, area_b)
            if min_area <= 0.0 or inter < 0.38 * min_area:
                continue

            if area_a >= area_b:
                big, big_area, small_area = ea, area_a, area_b
            else:
                big, big_area, small_area = eb, area_b, area_a
            big_fill = big.get("own_fill")
            if big_fill is not None and big_fill[1] >= 0.72 and big_area >= 2.2 * small_area:
                continue

            norm_b = re.sub(r"\s+", "", eb["txt"])
            if abs(ax - bx) <= 5.0 and abs(ay - by) <= 5.0 and norm_a == norm_b:
                continue

            overlaps.append({
                "slide": s_idx,
                "element_a": ea.get("element", f"sp_{i}"),
                "element_b": eb.get("element", f"sp_{j}"),
                "overlap_ratio": round(inter / min_area, 3),
                "text_a": ea["txt"][:40],
                "text_b": eb["txt"][:40],
            })
    return overlaps


def _collect_slide_chromatic_signature(
    root: ET._Element,
    slide_area_pt: float,
    theme_colors: dict[str, str],
    node_boxes: dict[int, tuple[float, float, float, float]],
) -> tuple[float | None, float]:
    """Compute dominant weighted OKLCH hue and resultant weight of chromatic fills/borders."""
    sum_cos = 0.0
    sum_sin = 0.0

    def _add_hex(hx: str, weight: float) -> None:
        nonlocal sum_cos, sum_sin
        _, chroma, hue = hex_to_oklch(hx)
        if chroma >= 0.055 and weight > 0.0:
            rad = math.radians(hue)
            sum_cos += weight * math.cos(rad)
            sum_sin += weight * math.sin(rad)

    for sp_node in list(root.findall(".//p:sp", NS)) + list(root.findall(".//p:cxnSp", NS)):
        box = node_boxes.get(id(sp_node))
        area_frac = min(1.0, (box[2] * box[3]) / max(1.0, slide_area_pt)) if box is not None else 0.04
        fill = _shape_fill_hex(sp_node, theme_colors)
        if fill is not None and fill[1] >= 0.35:
            _add_hex(fill[0], 0.25 + 6.0 * area_frac)
        ln_sf = sp_node.find("p:spPr/a:ln/a:solidFill", NS)
        if ln_sf is not None:
            res = _resolve_color_with_ph(ln_sf, theme_colors)
            if res is not None and res[1] >= 0.35:
                _add_hex(res[0], 0.5)

    for tc_pr in root.findall(".//a:tbl//a:tcPr", NS):
        sf = tc_pr.find("a:solidFill", NS)
        res = _resolve_color_with_ph(sf, theme_colors) if sf is not None else None
        if res is not None and res[1] >= 0.35:
            _add_hex(res[0], 0.6)

    weight = math.hypot(sum_cos, sum_sin)
    if weight <= 1e-6:
        return (None, 0.0)
    dom_hue = (math.degrees(math.atan2(sum_sin, sum_cos)) + 360.0) % 360.0
    return (dom_hue, weight)


def _hue_diff_deg(a: float, b: float) -> float:
    return abs(((a - b + 180.0) % 360.0) - 180.0)


def _detect_palette_consistency_issues(slide_styles: list[dict]) -> list[dict]:
    """Detect interior white-page / polarity flips and cross-slide chromatic hue outliers."""
    issues: list[dict] = []
    n_slides = len(slide_styles)
    if n_slides < 4:
        return issues

    body = [s for s in slide_styles if 2 <= s["slide"] <= n_slides - 1]
    if len(body) >= 2:
        dark_all = sum(1 for s in slide_styles if s["stage_lum"] < 0.22)
        dark_body = sum(1 for s in body if s["stage_lum"] < 0.22)
        light_body = sum(1 for s in body if s["stage_lum"] > 0.72)

        if (dark_body / len(body)) >= 0.62 or (dark_all / n_slides) >= 0.65:
            for s in body:
                if s["stage_lum"] > 0.72:
                    issues.append({
                        "slide": s["slide"],
                        "kind": "white_page_or_polarity_outlier",
                        "stage_bg": s["stage_bg"],
                        "stage_lum": round(s["stage_lum"], 3),
                        "expected_polarity": "dark",
                    })
        elif (light_body / len(body)) >= 0.62:
            for s in body:
                if s["stage_lum"] < 0.18:
                    issues.append({
                        "slide": s["slide"],
                        "kind": "white_page_or_polarity_outlier",
                        "stage_bg": s["stage_bg"],
                        "stage_lum": round(s["stage_lum"], 3),
                        "expected_polarity": "light",
                    })

    chroma_body = [s for s in body if s["chromatic_weight"] >= 1.2 and s["dom_hue"] is not None]
    chroma_pool = chroma_body if len(chroma_body) >= 3 else [
        s for s in slide_styles if s["chromatic_weight"] >= 1.2 and s["dom_hue"] is not None
    ]
    if len(chroma_pool) >= 2:
        hues = [float(s["dom_hue"]) for s in chroma_pool]
        deck_hue = min(
            hues,
            key=lambda h_cand: (
                -sum(1 for h in hues if _hue_diff_deg(h, h_cand) <= 40.0),
                sum(_hue_diff_deg(h, h_cand) for h in hues),
            ),
        )
        share = sum(1 for h in hues if _hue_diff_deg(h, deck_hue) <= 40.0) / len(hues)
        if share >= 0.65:
            for s in slide_styles:
                if (
                    s["chromatic_weight"] >= 2.5
                    and s["dom_hue"] is not None
                    and _hue_diff_deg(float(s["dom_hue"]), deck_hue) >= 55.0
                ):
                    issues.append({
                        "slide": s["slide"],
                        "kind": "cross_slide_hue_outlier",
                        "slide_hue": round(float(s["dom_hue"]), 1),
                        "deck_hue": round(deck_hue, 1),
                        "chromatic_weight": round(float(s["chromatic_weight"]), 2),
                    })

    return issues


def _inspect_chart_editability(pkg: Package, slide_part: str, s_idx: int) -> list[dict]:
    """Detect charts with broken or external `<c:externalData>` workbook links."""
    degraded: list[dict] = []
    for rel in pkg.relationships(slide_part):
        if rel["external"] or not rel["resolved"].startswith("ppt/charts/") or rel["resolved"] not in pkg.parts:
            continue
        cp = rel["resolved"]
        try:
            c_root = pkg.xml(cp)
        except Exception:
            continue
        ext_data = c_root.find(f".//{{{C_NS}}}externalData")
        if ext_data is None:
            continue
        rid = ext_data.get(R + "id", "")
        c_rels = {r["id"]: r for r in pkg.relationships(cp)}
        target_rel = c_rels.get(rid)
        if target_rel is None or target_rel["external"] or target_rel["resolved"] not in pkg.parts:
            degraded.append({
                "slide": s_idx,
                "chart": cp,
                "reason": "missing_or_external_workbook",
            })
    return degraded


def _build_agent_guidance(
    *,
    contrast_issues: list[dict],
    needs_review_issues: list[dict],
    overlap_issues: list[dict],
    overflow_issues: list[dict],
    palette_consistency_issues: list[dict],
    density_warnings: list[dict],
    chart_editability_degraded: list[dict],
) -> list[dict]:
    guidance: list[dict] = []

    for item in contrast_issues:
        s_idx = item.get("slide", 0)
        elem = item.get("element") or "text_shape"
        ratio = item.get("ratio", 0.0)
        min_r = item.get("min", 4.5)
        fg = item.get("fg", "")
        bg = item.get("bg", "")
        guidance.append({
            "slide": s_idx,
            "element": elem,
            "issue_type": "contrast_issue",
            "message": f"第{s_idx}页元素 {elem} 对比度不足（{ratio} < {min_r}，前景 #{fg} / 背景 #{bg}）",
            "suggested_action": f"使用 rewrite 为第{s_idx}页 {elem} 覆盖高对比度文字颜色（text_color）或深/浅卡片底色",
        })

    for item in needs_review_issues:
        s_idx = item.get("slide", 0)
        elem = item.get("element") or "text_shape"
        ratio = item.get("ratio", 0.0)
        fg = item.get("fg", "")
        bg = item.get("bg", "")
        guidance.append({
            "slide": s_idx,
            "element": elem,
            "issue_type": "needs_visual_review",
            "message": f"第{s_idx}页元素 {elem} 位于摄影底图、渐变或光效叠层之上（估算背景 #{bg}，前景 #{fg}，估算对比度 {ratio}），未自动覆盖原色",
            "suggested_action": f"请查看 slide_{s_idx:03d}.png 核对实际可读性；如确有遮挡，使用 rewrite 调整文字颜色或加半透明护板",
        })

    for item in overlap_issues:
        s_idx = item.get("slide", 0)
        elem_a = item.get("element_a", "A")
        elem_b = item.get("element_b", "B")
        ov_pct = round(float(item.get("overlap_ratio", 0.0)) * 100)
        guidance.append({
            "slide": s_idx,
            "element": f"{elem_a} / {elem_b}",
            "issue_type": "text_overlap",
            "message": f"第{s_idx}页元素 {elem_a} 与 {elem_b} 存在显著文本重叠（重叠比例 {ov_pct}%）",
            "suggested_action": f"请精简第{s_idx}页对应槽位文案或调整布局坐标，必要时使用 swap-slide 更换更宽松版式",
        })

    for item in overflow_issues:
        s_idx = item.get("slide", 0)
        elem = item.get("element") or "text_box"
        ov_in = item.get("overflow_in", 0.0)
        preview = item.get("text_preview", "")
        guidance.append({
            "slide": s_idx,
            "element": elem,
            "issue_type": "text_overflow",
            "message": f"第{s_idx}页元素 {elem} 内容疑似纵向溢出约 {ov_in} 英寸（预览：{preview}）",
            "suggested_action": f"使用 rewrite 精简第{s_idx}页 {elem} 文案长度或调小字号，或使用 swap-slide 切换更大容积版式",
        })

    for item in palette_consistency_issues:
        s_idx = item.get("slide", 0)
        kind = item.get("kind", "")
        if kind == "white_page_or_polarity_outlier":
            s_bg = item.get("stage_bg", "")
            exp = item.get("expected_polarity", "dark")
            guidance.append({
                "slide": s_idx,
                "element": "slide_background",
                "issue_type": kind,
                "message": f"第{s_idx}页背景 #{s_bg} 与整套演示文稿主流极性（{exp}）不一致，疑似漏改白色母版页",
                "suggested_action": f"请核对 slide_{s_idx:03d}.png，通过 rewrite 统一该页背景极性或使用 swap-slide 替换母版一致的页面",
            })
        elif kind == "cross_slide_hue_outlier":
            s_hue = item.get("slide_hue", 0.0)
            d_hue = item.get("deck_hue", 0.0)
            guidance.append({
                "slide": s_idx,
                "element": "slide_palette",
                "issue_type": kind,
                "message": f"第{s_idx}页主导色相（{s_hue}度）明显偏离全稿主色相（{d_hue}度）",
                "suggested_action": f"使用 rewrite 重新映射第{s_idx}页色系至全稿主色，或通过 swap-slide 替换为同色系模板页",
            })

    for item in density_warnings:
        s_idx = item.get("slide", 0)
        kind = item.get("kind", "")
        if kind == "high_text_density":
            chars = item.get("chars", 0)
            guidance.append({
                "slide": s_idx,
                "element": "slide_text_density",
                "issue_type": kind,
                "message": f"第{s_idx}页总字符数偏高（{chars} 字），可能影响汇报可读性",
                "suggested_action": f"使用 rewrite 将第{s_idx}页长段落提炼为短句要点，或拆分为两页展示",
            })
        elif kind == "high_shape_count":
            cnt = item.get("vector_shapes", 0)
            guidance.append({
                "slide": s_idx,
                "element": "slide_shape_count",
                "issue_type": kind,
                "message": f"第{s_idx}页矢量形状数量较多（{cnt} 个），画面视觉负担偏重",
                "suggested_action": f"使用 rewrite 精简第{s_idx}页装饰元素或通过 swap-slide 切换更简洁版式",
            })

    for item in chart_editability_degraded:
        s_idx = item.get("slide", 0)
        chart_p = item.get("chart", "chart")
        guidance.append({
            "slide": s_idx,
            "element": str(chart_p),
            "issue_type": "chart_editability_degraded",
            "message": f"第{s_idx}页图表 {chart_p} 缺少有效内嵌数据源，Excel 数据编辑能力可能降级",
            "suggested_action": f"使用 rewrite 重新注入结构化 chart 数据源以恢复完整可编辑性",
        })

    return guidance


def audit_and_repair_package(
    pkg: Package,
    palette: Palette | None = None,
    *,
    auto_repair: bool = True,
    auto_repair_overflow: bool = True,
    rendered_png_dir: str | Path | None = None,
    extra_forbidden: Sequence[str] | None = None,
    chart_editability_degraded: Sequence[dict] | None = None,
) -> tuple[Package, dict]:
    """Run structural, leak, image-aware contrast, table, overlap, consistency, and density critic."""
    if palette is None:
        palette = resolve_deck_audit_palette(pkg)

    updates: dict[str, bytes] = {}
    middle_dots_scrubbed = 0
    contrast_repairs = 0
    overflow_repairs = 0
    chart_series_repairs = 0
    donor_media_residue_count = 0

    slides = pkg.slides()
    base_theme_colors = _extract_theme_colors(pkg.parts)
    slide_w_pt, slide_h_pt = _resolve_slide_size_pt(pkg)
    slide_area_pt = max(1.0, slide_w_pt * slide_h_pt)
    png_dir = Path(rendered_png_dir) if rendered_png_dir is not None else None
    png_verified_slides = 0
    media_sem_cache: dict[str, dict[str, Any]] = {}

    forbidden_tokens = list(FORBIDDEN_LEAKS)
    if extra_forbidden:
        for tok in extra_forbidden:
            if tok and tok not in forbidden_tokens:
                forbidden_tokens.append(tok)

    slide_reports: list[dict] = []
    leaks_found: list[dict] = []
    contrast_issues: list[dict] = []
    needs_review_issues: list[dict] = []
    overlap_issues: list[dict] = []
    overflow_issues: list[dict] = []
    density_warnings: list[dict] = []
    slide_styles: list[dict] = []
    degraded_charts: list[dict] = [dict(c) for c in (chart_editability_degraded or ())]
    seen_degraded = {(int(c.get("slide", 0)), str(c.get("chart", ""))) for c in degraded_charts}

    slide_meta: list[tuple[str, ET._Element, dict[str, str], str, str]] = []
    deck_has_non_boilerplate_bg = False
    for sp in slides:
        s_root = deepcopy(pkg.xml(sp))
        s_tc, _, _ = _resolve_owner_theme_context(pkg, sp, fallback_theme_colors=base_theme_colors)
        s_bg, s_origin = _slide_bg_hex_with_origin(pkg, sp, s_root, palette.stage_bg, theme_colors=s_tc)
        if s_origin not in ("default", "master_bgref") or (s_origin == "master_bgref" and s_bg.upper() != "FFFFFF"):
            deck_has_non_boilerplate_bg = True
        slide_meta.append((sp, s_root, s_tc, s_bg, s_origin))

    for s_idx, (sp, root, theme_colors, stage_bg, bg_origin) in enumerate(slide_meta, start=1):
        tree = root.find("p:cSld/p:spTree", NS)
        rel_map = {r["id"]: r["resolved"] for r in pkg.relationships(sp) if not r["external"]}
        modified = False
        ignore_master_bg = False
        if (
            not deck_has_non_boilerplate_bg
            and palette.is_dark_stage
            and bg_origin == "master_bgref"
            and stage_bg.upper() == "FFFFFF"
        ):
            run_lums: list[float] = []
            for sf in root.findall(".//a:rPr/a:solidFill", NS)[:24]:
                res_sf = _resolve_color_with_ph(sf, theme_colors)
                if res_sf is not None:
                    run_lums.append(relative_luminance(res_sf[0]))
            if run_lums and (sum(run_lums) / len(run_lums)) > 0.52:
                stage_bg = clamp_hex(palette.stage_bg)
                ignore_master_bg = True

        rendered_png_im: Image.Image | None = None
        if png_dir is not None:
            png_path = png_dir / f"slide_{s_idx:03d}.png"
            if png_path.is_file():
                try:
                    with Image.open(png_path) as raw_im:
                        rendered_png_im = raw_im.convert("RGB")
                    png_verified_slides += 1
                except Exception:
                    rendered_png_im = None

        ch_rep, ch_upds = _audit_and_repair_chart_series_distinction(
            pkg,
            sp,
            stage_bg,
            palette,
            theme_colors,
            auto_repair=auto_repair,
        )
        chart_series_repairs += ch_rep
        updates.update(ch_upds)

        for deg_item in _inspect_chart_editability(pkg, sp, s_idx):
            key = (deg_item["slide"], deg_item["chart"])
            if key not in seen_degraded:
                seen_degraded.add(key)
                degraded_charts.append(deg_item)

        # Count unaddressed domain_scene_bg on <p:bg> (or inherited layout/master <p:bg>) as non-blocking metric
        lay_p = _find_slide_layout_part(pkg, sp)
        mst_p = _find_slide_master_part(pkg, lay_p)
        bg_mp: str | None = None
        for cand_p in (sp, lay_p, mst_p):
            if not cand_p or cand_p not in pkg.parts:
                continue
            cand_root = root if cand_p == sp else pkg.xml(cand_p)
            bg_node = cand_root.find("./p:cSld/p:bg", NS)
            if bg_node is not None:
                bg_blip = bg_node.find("./p:bgPr/a:blipFill/a:blip", NS)
                if bg_blip is not None:
                    cand_rmap = rel_map if cand_p == sp else {
                        r["id"]: r["resolved"] for r in pkg.relationships(cand_p) if not r["external"]
                    }
                    bg_mp = cand_rmap.get(bg_blip.get(R + "embed", ""))
                break
        if bg_mp and bg_mp in pkg.parts and not bg_mp.lower().endswith(".svg"):
            if bg_mp not in media_sem_cache:
                media_sem_cache[bg_mp] = _analyze_media_semantics(pkg.parts[bg_mp])
            bg_sem = media_sem_cache[bg_mp]
            if bg_sem.get("is_photographic") and bg_sem.get("is_high_edge_variance"):
                donor_media_residue_count += 1

        # 1. Scrub any accidental middle-dot characters inside <a:t>
        for t_el in root.findall(".//a:t", NS):
            if t_el.text and ("\u00b7" in t_el.text or "\u30fb" in t_el.text):
                if auto_repair:
                    t_el.text = t_el.text.replace("\u00b7", " | ").replace("\u30fb", " | ")
                    middle_dots_scrubbed += 1
                    modified = True

        # 2. Check leaks
        joined = "".join(t.text or "" for t in root.findall(".//a:t", NS))
        for tok in forbidden_tokens:
            if tok.lower() in joined.lower():
                leaks_found.append({"slide": s_idx, "token": tok})

        # 3. Contrast, Table, Overlap & Overflow checks
        slide_node_boxes: dict[int, tuple[float, float, float, float]] = {}
        if tree is not None:
            slide_world_items = [
                (ln, node, _rot_adjusted_box_pt(node, box))
                for ln, node, box in _iter_tree_world(tree)
                if ln in ("sp", "pic")
            ]
            slide_node_boxes = {id(node): box for _, node, box in slide_world_items}
            layered_items, owner_by_node_id, rel_maps_by_owner = _collect_layered_world_items(pkg, sp, root, tree)
            is_dark_stage = relative_luminance(stage_bg) < 0.18
            sp_entries: list[dict] = []

            for sp_idx, sp_node in enumerate(root.findall(".//p:sp", NS)):
                tx = sp_node.find("p:txBody", NS)
                if tx is None:
                    continue
                txt = "\n".join(
                    "".join(t.text or "" for t in p.findall(".//a:t", NS)).strip()
                    for p in tx.findall("a:p", NS)
                ).strip()
                if not txt:
                    continue
                elem_label = _shape_element_label(sp_node, f"sp_{sp_idx}")
                own_fill = _shape_fill_hex(sp_node, theme_colors)
                fg_hints = _collect_shape_fg_hints(tx, theme_colors)
                bg_hex, bg_uncertain = _backdrop_with_confidence(
                    pkg,
                    sp,
                    tree,
                    sp_node,
                    stage_bg,
                    rel_map,
                    theme_colors=theme_colors,
                    world_items=layered_items,
                    owner_by_node_id=owner_by_node_id,
                    rel_maps_by_owner=rel_maps_by_owner,
                    media_sem_cache=media_sem_cache,
                    rendered_png_im=rendered_png_im,
                    slide_size_pt=(slide_w_pt, slide_h_pt),
                    fg_hints=fg_hints,
                    ignore_master_bg=ignore_master_bg,
                )
                br, bg_c, bb = int(bg_hex[0:2], 16), int(bg_hex[2:4], 16), int(bg_hex[4:6], 16)
                is_chroma_badge = (
                    (max(br, bg_c, bb) - min(br, bg_c, bb)) >= 60
                    and bg_hex.upper() != palette.card_bg.upper()
                    and (own_fill is not None or bg_hex.upper() != stage_bg.upper())
                )
                is_single_char = len(re.sub(r"\s+", "", txt)) == 1
                if auto_repair and not bg_uncertain:
                    rep_cnt = _repair_shape_contrast(
                        sp_node,
                        bg_hex,
                        palette,
                        is_chroma_badge=is_chroma_badge,
                        is_dark_stage=is_dark_stage,
                        is_single_char=is_single_char,
                        theme_colors=theme_colors,
                    )
                    if rep_cnt:
                        contrast_repairs += rep_cnt
                        modified = True

                box_pt = slide_node_boxes.get(id(sp_node))
                if box_pt is None:
                    rb = read_box_emu(sp_node)
                    if rb is not None:
                        box_pt = (rb[0] / EMU * 72.0, rb[1] / EMU * 72.0, rb[2] / EMU * 72.0, rb[3] / EMU * 72.0)
                sp_entries.append({
                    "sp_node": sp_node,
                    "element": elem_label,
                    "tx": tx,
                    "txt": txt,
                    "box_pt": box_pt,
                    "own_fill": own_fill,
                    "bg_hex": bg_hex,
                    "bg_uncertain": bg_uncertain,
                    "is_chroma_badge": is_chroma_badge,
                    "is_dark_stage": is_dark_stage,
                })

            flagged_cluster_dark: set[int] = set()
            if is_dark_stage and sp_entries:
                cl_repairs, flagged_cluster_dark = _repair_dark_stage_char_cluster_coherence(
                    sp_entries,
                    palette,
                    theme_colors,
                    auto_repair=auto_repair,
                )
                if cl_repairs:
                    contrast_repairs += cl_repairs
                    modified = True

            for entry_idx, entry in enumerate(sp_entries):
                sp_node = entry["sp_node"]
                elem_label = entry["element"]
                tx = entry["tx"]
                txt = entry["txt"]
                bg_hex = entry["bg_hex"]
                bg_uncertain = entry["bg_uncertain"]
                is_chroma_badge = entry["is_chroma_badge"]
                flagged_before = len(contrast_issues)

                for rpr in tx.findall(".//a:r/a:rPr", NS):
                    sz_raw = rpr.get("sz", "1200")
                    sz_pt = int(sz_raw) / 100.0 if sz_raw.isdigit() else 12.0
                    sf_el = rpr.find("a:solidFill", NS)
                    resolved_sf = _resolve_color_with_ph(sf_el, theme_colors) if sf_el is not None else None
                    if resolved_sf is not None:
                        eff_fg, alpha = resolved_sf
                        fg_comp = composite_over_hex(eff_fg, bg_hex, alpha)
                        min_r = _min_contrast_for_run(
                            rpr,
                            sz_pt,
                            is_chroma_badge=is_chroma_badge,
                            is_dark_stage=is_dark_stage,
                            fg_lum=relative_luminance(fg_comp),
                        )
                        ratio = wcag_contrast(fg_comp, bg_hex)
                        hue_clash = _is_hue_clash_contrast(fg_comp, bg_hex, ratio)
                    else:
                        gs_els = rpr.findall("a:gradFill/a:gsLst/a:gs", NS)
                        effs = [c for c in (_resolve_color_with_ph(gs, theme_colors) for gs in gs_els) if c is not None]
                        if not effs:
                            continue
                        stop_pairs = [
                            (wcag_contrast(composite_over_hex(h, bg_hex, a) if a < 0.85 else h, bg_hex), h)
                            for h, a in effs
                        ]
                        ratio, fg_comp = max(stop_pairs, key=lambda item: item[0])
                        hue_clash = False
                        min_r = _min_contrast_for_run(
                            rpr,
                            sz_pt,
                            is_chroma_badge=is_chroma_badge,
                            is_dark_stage=is_dark_stage,
                            fg_lum=max(relative_luminance(h) for h, _ in effs),
                        )
                    if ratio < min_r or hue_clash:
                        if bg_uncertain:
                            needs_review_issues.append({
                                "slide": s_idx,
                                "element": elem_label,
                                "ratio": round(ratio, 2),
                                "min": min_r,
                                "fg": fg_comp,
                                "bg": bg_hex,
                                "reason": "uncertain_backdrop",
                                "text_preview": txt[:40],
                                **({"hue_clash": True} if hue_clash else {}),
                            })
                        else:
                            contrast_issues.append({
                                "slide": s_idx,
                                "element": elem_label,
                                "ratio": round(ratio, 2),
                                "min": min_r,
                                "fg": fg_comp,
                                "bg": bg_hex,
                                "text_preview": txt[:40],
                                **({"hue_clash": True} if hue_clash else {}),
                            })
                        break

                if entry_idx in flagged_cluster_dark and len(contrast_issues) == flagged_before:
                    contrast_issues.append({
                        "slide": s_idx,
                        "element": elem_label,
                        "ratio": 1.0,
                        "min": 3.0,
                        "fg": "dark_cluster_sibling",
                        "bg": bg_hex,
                        "text_preview": txt[:40],
                    })

                box_pt_w = entry.get("box_pt")
                if box_pt_w is not None and box_pt_w[2] >= 28.8 and box_pt_w[3] >= 15.8:
                    bw_in, bh_in = float(box_pt_w[2]) / 72.0, float(box_pt_w[3]) / 72.0
                    body_pr = tx.find("a:bodyPr", NS)
                    is_nowrap = body_pr is not None and body_pr.get("wrap") == "none"
                    has_sp_autofit = body_pr is not None and body_pr.find("a:spAutoFit", NS) is not None
                    l_ins = int(body_pr.get("lIns", "68580")) / EMU if (body_pr is not None and (body_pr.get("lIns") or "").lstrip("-").isdigit()) else 0.08
                    r_ins = int(body_pr.get("rIns", "68580")) / EMU if (body_pr is not None and (body_pr.get("rIns") or "").lstrip("-").isdigit()) else 0.08
                    t_ins = int(body_pr.get("tIns", "45720")) / EMU if (body_pr is not None and (body_pr.get("tIns") or "").lstrip("-").isdigit()) else 0.05
                    b_ins = int(body_pr.get("bIns", "45720")) / EMU if (body_pr is not None and (body_pr.get("bIns") or "").lstrip("-").isdigit()) else 0.05
                    iw = max(0.15, bw_in - l_ins - r_ins - 0.02)
                    ih = max(0.12, bh_in - t_ins - b_ins)

                    rprs = tx.findall(".//a:r/a:rPr", NS)
                    if rprs and not is_nowrap and not has_sp_autofit:
                        max_sz = max(
                            (int(r.get("sz", "1200")) / 100.0 for r in rprs if (r.get("sz") or "").isdigit()),
                            default=12.0,
                        )
                        clean_compact = re.sub(r"\s+", "", txt)
                        is_hero_short = "\n" not in txt and len(clean_compact) <= 4 and max_sz >= 26.0
                        if not is_hero_short:
                            ea = rprs[0].find("a:ea", NS)
                            fam = (ea.get("typeface") if ea is not None else None) or "Microsoft YaHei"
                            is_b = rprs[0].get("b") == "1"
                            eff_lead = 1.12 if ("\n" not in txt and max_sz >= 24.0) else 1.24
                            m = measure_text(txt, fam, max_sz, iw, ih, bold=is_b, margin_in=0.0, leading=eff_lead)
                            min_floor = 9.5
                            if not m["fits"] and auto_repair and auto_repair_overflow and max_sz > min_floor:
                                cur = max_sz
                                while cur > min_floor:
                                    cur = round(cur - 0.5, 2)
                                    m2 = measure_text(txt, fam, cur, iw, ih, bold=is_b, margin_in=0.0, leading=eff_lead)
                                    if m2["fits"] or cur <= min_floor:
                                        ratio_sz = cur / max(1.0, max_sz)
                                        for rr in rprs:
                                            r_orig = int(rr.get("sz")) / 100.0 if (rr.get("sz") or "").isdigit() else max_sz
                                            rr.set("sz", str(round(max(8.5, r_orig * ratio_sz) * 100)))
                                        overflow_repairs += 1
                                        modified = True
                                        m = m2
                                        break
                            if not m["fits"] and m["overflow_height_in"] > 0.18:
                                overflow_issues.append({
                                    "slide": s_idx,
                                    "element": elem_label,
                                    "overflow_in": m["overflow_height_in"],
                                    "text_preview": txt[:30],
                                })

            # Table cell contrast check & safe repair
            tbl_rep, tbl_mod = _audit_and_repair_tables(
                pkg,
                sp,
                s_idx,
                root,
                tree,
                stage_bg,
                rel_map,
                theme_colors,
                auto_repair=auto_repair,
                world_items=layered_items,
                owner_by_node_id=owner_by_node_id,
                rel_maps_by_owner=rel_maps_by_owner,
                media_sem_cache=media_sem_cache,
                rendered_png_im=rendered_png_im,
                slide_size_pt=(slide_w_pt, slide_h_pt),
                contrast_issues=contrast_issues,
                needs_review_issues=needs_review_issues,
                ignore_master_bg=ignore_master_bg,
            )
            contrast_repairs += tbl_rep
            if tbl_mod:
                modified = True

            # Text-on-text overlap detection
            overlap_issues.extend(_detect_slide_text_overlaps(s_idx, sp_entries))

            # Non-blocking visual residue & density metrics
            for ln, node, p_box in slide_world_items:
                if ln != "pic":
                    continue
                if node.find(".//{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip") is not None:
                    continue
                p_blip = node.find(".//a:blip", NS)
                if p_blip is None:
                    continue
                p_mp = rel_map.get(p_blip.get(R + "embed", ""))
                if not p_mp or p_mp not in pkg.parts or p_mp.lower().endswith(".svg"):
                    continue
                if p_mp not in media_sem_cache:
                    media_sem_cache[p_mp] = _analyze_media_semantics(pkg.parts[p_mp])
                p_sem = media_sem_cache[p_mp]
                p_area = float(p_box[2] * p_box[3])
                if p_area >= 0.65 * slide_area_pt:
                    if p_sem.get("is_photographic") and p_sem.get("is_high_edge_variance"):
                        donor_media_residue_count += 1
                elif (
                    p_sem.get("alpha_frac", 0.0) >= 0.15
                    and p_sem.get("is_photographic")
                    and p_sem.get("core_opacity", 0.0) >= 0.16
                    and min(p_box[2], p_box[3]) >= 28.0
                    and p_area >= 900.0
                ):
                    donor_media_residue_count += 1

            total_slide_chars = sum(len(re.sub(r"\s+", "", e["txt"])) for e in sp_entries)
            if total_slide_chars > 650:
                density_warnings.append({
                    "slide": s_idx,
                    "kind": "high_text_density",
                    "chars": total_slide_chars,
                })

        dom_hue, chroma_weight = _collect_slide_chromatic_signature(root, slide_area_pt, theme_colors, slide_node_boxes)
        slide_styles.append({
            "slide": s_idx,
            "stage_bg": stage_bg,
            "stage_lum": relative_luminance(stage_bg),
            "dom_hue": dom_hue,
            "chromatic_weight": chroma_weight,
        })

        if modified:
            updates[sp] = xml_bytes(root)

        sp_cnt = sum(1 for _ in root.iter(P + "sp"))
        cxn_cnt = sum(1 for _ in root.iter(P + "cxnSp"))
        if (sp_cnt + cxn_cnt) > 45:
            density_warnings.append({
                "slide": s_idx,
                "kind": "high_shape_count",
                "vector_shapes": sp_cnt + cxn_cnt,
            })
        pic_cnt = sum(1 for _ in root.iter(P + "pic"))
        cust_cnt = sum(1 for _ in root.iter("{" + NS["a"] + "}custGeom"))
        grad_cnt = sum(1 for _ in root.iter("{" + NS["a"] + "}gradFill"))
        eff_cnt = sum(1 for _ in root.iter("{" + NS["a"] + "}effectLst"))
        slide_reports.append({
            "slide": s_idx,
            "stage_bg": stage_bg,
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
        if t.text and ("\u00b7" in t.text or "\u30fb" in t.text)
    )
    palette_consistency_issues = _detect_palette_consistency_issues(slide_styles)
    polarity_outliers = sum(
        1 for item in palette_consistency_issues if item.get("kind") == "white_page_or_polarity_outlier"
    )
    avg_shapes = round(sum(s["vector_shapes"] for s in slide_reports) / max(1, len(slide_reports)), 1)
    media_parts = len([p for p in pkg.parts if p.startswith("ppt/media/")])
    hard_issues = (
        len(val_errors)
        + len(leaks_found)
        + len(contrast_issues)
        + len(overflow_issues)
        + middle_dots_left
        + polarity_outliers
    )

    has_review_flags = bool(
        needs_review_issues
        or overlap_issues
        or palette_consistency_issues
        or contrast_issues
        or overflow_issues
        or degraded_charts
    )
    has_all_pngs = bool(slides) and png_verified_slides == len(slides)
    if has_review_flags:
        verification_status = "needs_visual_review"
    elif has_all_pngs:
        verification_status = "visual_verified"
    else:
        verification_status = "unverified_visual"

    agent_guidance = _build_agent_guidance(
        contrast_issues=contrast_issues,
        needs_review_issues=needs_review_issues,
        overlap_issues=overlap_issues,
        overflow_issues=overflow_issues,
        palette_consistency_issues=palette_consistency_issues,
        density_warnings=density_warnings,
        chart_editability_degraded=degraded_charts,
    )

    report = {
        "slide_count": len(slides),
        "hard_issues": hard_issues,
        "ooxml_validation_errors": val_errors,
        "leaks": leaks_found,
        "middle_dots_remaining": middle_dots_left,
        "contrast_issues": contrast_issues,
        "overflow_issues": overflow_issues,
        "overlap_issues": overlap_issues,
        "palette_consistency_issues": palette_consistency_issues,
        "needs_review_issues": needs_review_issues,
        "chart_editability_degraded": degraded_charts,
        "verification_status": verification_status,
        "agent_guidance": agent_guidance,
        "donor_media_residue_count": donor_media_residue_count,
        "chart_series_repairs": chart_series_repairs,
        "density_warnings": density_warnings,
        "repairs": {
            "middle_dots_scrubbed": middle_dots_scrubbed,
            "contrast_repairs": contrast_repairs,
            "overflow_repairs": overflow_repairs,
            "chart_series_repairs": chart_series_repairs,
        },
        "craft_metrics": {
            "avg_vector_shapes_per_slide": avg_shapes,
            "media_part_count": media_parts,
            "package_kb": round(len(pkg.source_bytes) / 1024.0, 1),
            "slides": slide_reports,
        },
    }
    return pkg, report

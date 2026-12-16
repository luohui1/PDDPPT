"""4-layer Cosine-Feathered Selective Hue-Band PPTX Recoloring Engine (vectorized float32 HSV)."""
from __future__ import annotations

import colorsys
import io
import math
import os
from pathlib import Path
import posixpath
import re
import shutil
import tempfile
import time
from typing import Any, Optional, Set, Tuple
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..ooxml.package import A, C, NS, local
from ..palettes import clamp_hex, ensure_distinct_chart_series, get_palette, mix_hex

SOURCE_BANDS: dict[str, tuple[float, float, float, float]] = {
    # (h_min, h_max, h_center, feather_deg) — protects warm gold/amber highlights (20..60 deg)
    "blue": (166.0, 276.0, 214.0, 18.0),
    "green": (76.0, 176.0, 138.0, 18.0),
    "violet": (240.0, 330.0, 278.0, 18.0),
    "crimson": (330.0, 382.0, 356.0, 15.0),
    "orange": (10.0, 52.0, 28.0, 14.0),
    "all_cool": (78.0, 315.0, 205.0, 18.0),
    "all_chromatic_keep_gold": (0.0, 360.0, 205.0, 0.0),
}

COOL_TARGET_STYLES: set[str] = {
    "neon_blue",
    "emerald_cyber",
    "cyan_biotech",
    "violet_cyber",
    "nsfc_navy",
    "teal_lab",
    "academic_purple",
    "slate_minimal",
    "cobalt_light",
    "emerald_fresh",
}

ALL_RECOLOR_PRESETS: dict[str, dict[str, Any]] = {
    "neon_blue": {
        "label": "深蓝电光赛博 3D (neon_blue)",
        "target_hue": 214.0,
        "spread": 0.58,
        "sat_scale": 1.02,
        "val_scale": 1.00,
        "dark_desat": 0.0,
    },
    "emerald_cyber": {
        "label": "翠绿双碳电光 3D (emerald_cyber)",
        "target_hue": 154.0,
        "spread": 0.52,
        "sat_scale": 0.94,
        "val_scale": 0.98,
        "dark_desat": 0.18,
        "hi_val_damp": 0.14,
    },
    "cyan_biotech": {
        "label": "深青蓝海洋生科 3D (cyan_biotech)",
        "target_hue": 182.0,
        "spread": 0.50,
        "sat_scale": 0.98,
        "val_scale": 1.00,
        "dark_desat": 0.10,
    },
    "violet_cyber": {
        "label": "蓝紫星际量子 3D (violet_cyber)",
        "target_hue": 268.0,
        "spread": 0.55,
        "sat_scale": 0.92,
        "val_scale": 0.98,
        "dark_desat": 0.15,
    },
    "black_gold": {
        "label": "曜石黑金重工 3D (black_gold)",
        "target_hue": 41.0,
        "spread": 0.24,
        "sat_scale": 0.85,
        "val_scale": 0.96,
        "dark_desat": 0.84,
    },
    "crimson_red": {
        "label": "赤金国赛红旅 3D (crimson_red)",
        "target_hue": 356.0,
        "spread": 0.28,
        "sat_scale": 0.88,
        "val_scale": 0.95,
        "dark_desat": 0.42,
    },
    "nsfc_navy": {
        "label": "科研基金深蓝学术 (nsfc_navy)",
        "target_hue": 216.0,
        "spread": 0.54,
        "sat_scale": 0.96,
        "val_scale": 0.98,
        "dark_desat": 0.05,
    },
    "crimson_award": {
        "label": "科研成果朱红殿堂 (crimson_award)",
        "target_hue": 355.0,
        "spread": 0.30,
        "sat_scale": 0.92,
        "val_scale": 0.96,
        "dark_desat": 0.25,
    },
    "teal_lab": {
        "label": "生科临床青绿 (teal_lab)",
        "target_hue": 176.0,
        "spread": 0.50,
        "sat_scale": 0.94,
        "val_scale": 0.98,
        "dark_desat": 0.10,
    },
    "academic_purple": {
        "label": "前沿交叉研紫 (academic_purple)",
        "target_hue": 266.0,
        "spread": 0.50,
        "sat_scale": 0.90,
        "val_scale": 0.98,
        "dark_desat": 0.12,
    },
    "warm_academic": {
        "label": "暖陶琥珀学术 (warm_academic)",
        "target_hue": 28.0,
        "spread": 0.32,
        "sat_scale": 0.90,
        "val_scale": 0.97,
        "dark_desat": 0.14,
    },
    "slate_minimal": {
        "label": "石墨灰极简期刊 (slate_minimal)",
        "target_hue": 196.0,
        "spread": 0.24,
        "sat_scale": 0.45,
        "val_scale": 0.96,
        "dark_desat": 0.35,
    },
    "cobalt_light": {
        "label": "浅色钴蓝商务 SaaS (cobalt_light)",
        "target_hue": 221.0,
        "secondary_hue": 38.0,
        "spread": 0.42,
        "sat_scale": 0.86,
        "val_scale": 0.99,
        "dark_desat": 0.18,
        "hi_val_damp": 0.10,
        "max_sat": 0.78,
    },
    "emerald_fresh": {
        "label": "浅色清新翠绿生态 (emerald_fresh)",
        "target_hue": 158.0,
        "secondary_hue": 24.0,
        "spread": 0.42,
        "sat_scale": 0.84,
        "val_scale": 0.99,
        "dark_desat": 0.22,
        "hi_val_damp": 0.12,
        "max_sat": 0.76,
    },
    "warm_consumer": {
        "label": "暖调消费人文生活 (warm_consumer)",
        "target_hue": 15.0,
        "secondary_hue": 176.0,
        "spread": 0.34,
        "sat_scale": 0.82,
        "val_scale": 0.98,
        "dark_desat": 0.28,
        "hi_val_damp": 0.10,
        "max_sat": 0.74,
    },
}

_XML_HEX_RE = re.compile(r'(<a:srgbClr\b[^>]*\bval=")([0-9A-Fa-f]{6})(")')
_SVG_HEX_RE = re.compile(r"(#[0-9A-Fa-f]{6})\b")


def _hue_band_weight(h_deg: np.ndarray, h_min: float, h_max: float, feather: float) -> Tuple[np.ndarray, np.ndarray]:
    h_center = 0.5 * (h_min + h_max)
    half_w = 0.5 * (h_max - h_min)
    delta = ((h_deg - h_center + 180.0) % 360.0) - 180.0
    abs_d = np.abs(delta)

    w = np.zeros_like(h_deg, dtype=np.float32)
    inside = abs_d <= half_w
    w[inside] = 1.0
    if feather > 0:
        trans = (~inside) & (abs_d <= half_w + feather)
        t = (abs_d[trans] - half_w) / feather
        w[trans] = 0.5 * (1.0 + np.cos(np.pi * t))
    return w, delta


def transform_rgb_array(rgb_u8: np.ndarray, preset: dict[str, Any], src_band_name: str = "blue") -> np.ndarray:
    h_min, h_max, h_center_band, feather = SOURCE_BANDS[src_band_name]
    target_hue = float(preset["target_hue"])
    secondary_hue = float(preset.get("secondary_hue", (target_hue + 46.0) % 360.0))
    has_explicit_sec = "secondary_hue" in preset
    spread = float(preset.get("spread", 0.55))
    sat_scale = float(preset.get("sat_scale", 1.0))
    val_scale = float(preset.get("val_scale", 1.0))
    dark_desat = float(preset.get("dark_desat", 0.0))
    max_sat = float(preset.get("max_sat", 1.0))

    rgb = rgb_u8.astype(np.float32) / 255.0
    r, g, b = rgb[..., 0], rgb[..., 1], rgb[..., 2]
    maxc = np.maximum(np.maximum(r, g), b)
    minc = np.minimum(np.minimum(r, g), b)
    diff = maxc - minc

    s = np.where(maxc > 1e-6, diff / np.maximum(maxc, 1e-6), 0.0)
    v = maxc
    safe_diff = np.where(diff > 1e-6, diff, 1.0)
    rc = (maxc - r) / safe_diff
    gc = (maxc - g) / safe_diff
    bc = (maxc - b) / safe_diff

    h = np.zeros_like(maxc)
    mask_d = diff > 1e-6
    h = np.where(mask_d & (r == maxc), bc - gc, h)
    h = np.where(mask_d & (g == maxc), 2.0 + rc - bc, h)
    h = np.where(mask_d & (b == maxc), 4.0 + gc - rc, h)
    h = ((h / 6.0) % 1.0) * 360.0

    if src_band_name == "all_chromatic_keep_gold":
        # Protect genuine bright gold highlights/medals around 43..53 deg (feathered 3.5 deg -> 0 outside 39.5..56.5)
        g_abs = np.abs(((h - 48.0 + 180.0) % 360.0) - 180.0)
        g_hue = np.zeros_like(h, dtype=np.float32)
        g_inside = g_abs <= 5.0
        g_hue[g_inside] = 1.0
        g_trans = (~g_inside) & (g_abs <= 8.5)
        g_hue[g_trans] = 0.5 * (1.0 + np.cos(np.pi * (g_abs[g_trans] - 5.0) / 3.5))
        g_val = np.clip((v - 0.76) / 0.10, 0.0, 1.0)
        w_hue = 1.0 - (g_hue * g_val)
        delta = ((h - 205.0 + 180.0) % 360.0) - 180.0
        eff_spread = min(spread, 0.55)
    else:
        w_hue, delta = _hue_band_weight(h, h_min, h_max, feather)
        eff_spread = spread
    w_sat = np.clip((s - 0.05) / 0.14, 0.0, 1.0)
    w = w_hue * w_sat

    # Neutral Surface & Light Card Protection: keep near-white paper/cards crisp rather than tinted wash
    light_card = (v >= 0.85) & (s <= 0.30)
    w_blend = np.where(light_card, w * 0.45, w)

    # Secondary Accent Separation for minority accent band outside primary core cone
    abs_d = np.abs(delta)
    if src_band_name == "all_chromatic_keep_gold":
        sec_w = np.clip((abs_d - 42.0) / 28.0, 0.0, 1.0)
    elif has_explicit_sec:
        sec_w = np.clip((abs_d - 38.0) / 24.0, 0.0, 1.0)
    else:
        sec_w = np.zeros_like(abs_d, dtype=np.float32)

    t_rad = np.radians(target_hue)
    s_rad = np.radians(secondary_hue)
    tx = (1.0 - sec_w) * np.cos(t_rad) + sec_w * np.cos(s_rad)
    ty = (1.0 - sec_w) * np.sin(t_rad) + sec_w * np.sin(s_rad)
    eff_target_hue = np.degrees(np.arctan2(ty, tx)) % 360.0

    spread_damp = 1.0 - 0.72 * sec_w
    new_h = (eff_target_hue + np.clip(delta, -60.0, 60.0) * eff_spread * spread_damp) % 360.0
    h_rad_orig = np.radians(h)
    h_rad_new = np.radians(new_h)
    vx = (1.0 - w_blend) * np.cos(h_rad_orig) + w_blend * np.cos(h_rad_new)
    vy = (1.0 - w_blend) * np.sin(h_rad_orig) + w_blend * np.sin(h_rad_new)
    h_blend = (np.degrees(np.arctan2(vy, vx)) % 360.0) / 360.0

    dark_factor = np.clip((0.55 - v) / 0.45, 0.0, 1.0) * dark_desat
    eff_sat_mult = sat_scale * (1.0 - dark_factor)
    eff_sat_mult = np.where(light_card, eff_sat_mult * 0.35, eff_sat_mult)
    new_s = np.clip(s * ((1.0 - w_blend) + w_blend * eff_sat_mult), 0.0, 1.0)
    if max_sat < 0.999:
        new_s = np.where(w_blend > 1e-6, (1.0 - w_blend) * new_s + w_blend * np.minimum(new_s, max_sat), new_s)
    # Deep Stage Luminance Protection: cap dark background saturation <= 0.30 pre-quantization (keeps 8-bit RGB <= 0.36)
    new_s = np.where((v <= 0.22) & (w_blend > 1e-6), (1.0 - w_blend) * new_s + w_blend * np.minimum(new_s, 0.30), new_s)

    hi_val_damp = float(preset.get("hi_val_damp", 0.0))
    bright_factor = np.clip((v - 0.55) / 0.45, 0.0, 1.0) * hi_val_damp
    eff_val_mult = val_scale * (1.0 - bright_factor)
    new_v = np.clip(v * ((1.0 - w_blend) + w_blend * eff_val_mult), 0.0, 1.0)

    hi = np.floor(h_blend * 6.0).astype(np.int32) % 6
    f = (h_blend * 6.0) - np.floor(h_blend * 6.0)
    p = new_v * (1.0 - new_s)
    q = new_v * (1.0 - f * new_s)
    t = new_v * (1.0 - (1.0 - f) * new_s)

    out_r = np.select([hi == 0, hi == 1, hi == 2, hi == 3, hi == 4, hi == 5], [new_v, q, p, p, t, new_v])
    out_g = np.select([hi == 0, hi == 1, hi == 2, hi == 3, hi == 4, hi == 5], [t, new_v, new_v, q, p, p])
    out_b = np.select([hi == 0, hi == 1, hi == 2, hi == 3, hi == 4, hi == 5], [p, p, t, new_v, new_v, q])
    return np.clip(np.stack([out_r, out_g, out_b], axis=-1) * 255.0 + 0.5, 0, 255).astype(np.uint8)


def transform_hex_color(hex_val: str, preset: dict[str, Any], src_band_name: str = "blue") -> str:
    h_clean = hex_val.strip().lstrip("#").upper()
    if len(h_clean) != 6:
        return hex_val
    r, g, b = int(h_clean[0:2], 16) / 255.0, int(h_clean[2:4], 16) / 255.0, int(h_clean[4:6], 16) / 255.0
    hh, s, v = colorsys.rgb_to_hsv(r, g, b)
    h_deg = hh * 360.0
    if s < 0.06:
        return h_clean
    w_sat = min(1.0, max(0.0, (s - 0.05) / 0.14))
    spread = float(preset.get("spread", 0.55))
    target_hue = float(preset["target_hue"])
    secondary_hue = float(preset.get("secondary_hue", (target_hue + 46.0) % 360.0))
    has_explicit_sec = "secondary_hue" in preset

    if src_band_name == "all_chromatic_keep_gold":
        g_abs = abs(((h_deg - 48.0 + 180.0) % 360.0) - 180.0)
        if g_abs <= 5.0:
            g_hue = 1.0
        elif g_abs <= 8.5:
            g_hue = 0.5 * (1.0 + math.cos(math.pi * (g_abs - 5.0) / 3.5))
        else:
            g_hue = 0.0
        g_val = min(1.0, max(0.0, (v - 0.76) / 0.10))
        w_hue = 1.0 - (g_hue * g_val)
        w = w_hue * w_sat
        delta = ((h_deg - 205.0 + 180.0) % 360.0) - 180.0
        eff_spread = min(spread, 0.55)
    else:
        h_min, h_max, h_center, feather = SOURCE_BANDS[src_band_name]
        delta = ((h_deg - h_center + 180.0) % 360.0) - 180.0
        abs_d = abs(delta)
        half_w = 0.5 * (h_max - h_min)
        if abs_d > half_w + feather:
            return h_clean
        w_hue = 1.0 if abs_d <= half_w else 0.5 * (1.0 + math.cos(math.pi * (abs_d - half_w) / feather))
        w = w_hue * w_sat
        eff_spread = spread

    if w <= 1e-6:
        return h_clean

    light_card = (v >= 0.85) and (s <= 0.30)
    w_blend = w * 0.45 if light_card else w

    abs_d = abs(delta)
    if src_band_name == "all_chromatic_keep_gold":
        sec_w = min(1.0, max(0.0, (abs_d - 42.0) / 28.0))
    elif has_explicit_sec:
        sec_w = min(1.0, max(0.0, (abs_d - 38.0) / 24.0))
    else:
        sec_w = 0.0

    t_rad = math.radians(target_hue)
    s_rad = math.radians(secondary_hue)
    tx = (1.0 - sec_w) * math.cos(t_rad) + sec_w * math.cos(s_rad)
    ty = (1.0 - sec_w) * math.sin(t_rad) + sec_w * math.sin(s_rad)
    eff_target_hue = math.degrees(math.atan2(ty, tx)) % 360.0

    spread_damp = 1.0 - 0.72 * sec_w
    new_h_deg = (eff_target_hue + max(-60.0, min(60.0, delta)) * eff_spread * spread_damp) % 360.0
    h_rad_orig = math.radians(h_deg)
    h_rad_new = math.radians(new_h_deg)
    vx = (1.0 - w_blend) * math.cos(h_rad_orig) + w_blend * math.cos(h_rad_new)
    vy = (1.0 - w_blend) * math.sin(h_rad_orig) + w_blend * math.sin(h_rad_new)
    blend_h_deg = math.degrees(math.atan2(vy, vx)) % 360.0

    dark_factor = max(0.0, min(1.0, (0.55 - v) / 0.45)) * float(preset.get("dark_desat", 0.0))
    eff_sat_mult = float(preset.get("sat_scale", 1.0)) * (1.0 - dark_factor)
    if light_card:
        eff_sat_mult *= 0.35
    new_s = max(0.0, min(1.0, s * ((1.0 - w_blend) + w_blend * eff_sat_mult)))
    max_sat = float(preset.get("max_sat", 1.0))
    if max_sat < 0.999:
        new_s = (1.0 - w_blend) * new_s + w_blend * min(new_s, max_sat)
    if v <= 0.22:
        new_s = (1.0 - w_blend) * new_s + w_blend * min(new_s, 0.30)

    bright_factor = max(0.0, min(1.0, (v - 0.55) / 0.45)) * float(preset.get("hi_val_damp", 0.0))
    new_v = max(0.0, min(1.0, v * ((1.0 - w_blend) + w_blend * float(preset.get("val_scale", 1.0)) * (1.0 - bright_factor))))

    nr, ng, nb = colorsys.hsv_to_rgb(blend_h_deg / 360.0, new_s, new_v)
    return f"{int(round(nr*255)):02X}{int(round(ng*255)):02X}{int(round(nb*255)):02X}"


def recolor_xml_bytes(xml_bytes: bytes, preset: dict[str, Any], src_band_name: str = "blue") -> Tuple[bytes, int]:
    text = xml_bytes.decode("utf-8", errors="ignore")
    changed = 0

    def _repl(m: re.Match[str]) -> str:
        nonlocal changed
        old_h = m.group(2).upper()
        new_h = transform_hex_color(old_h, preset, src_band_name)
        if new_h != old_h:
            changed += 1
        return f"{m.group(1)}{new_h}{m.group(3)}"

    out = _XML_HEX_RE.sub(_repl, text)
    return out.encode("utf-8"), changed


def recolor_media_blob(
    partname: str,
    blob: bytes,
    preset: dict[str, Any],
    src_band_name: str = "blue",
    *,
    xml_band_name: Optional[str] = None,
) -> Tuple[bytes, bool]:
    low = partname.lower()
    if low.endswith(".svg"):
        try:
            txt = blob.decode("utf-8")
            changed = False
            svg_band = xml_band_name or src_band_name

            def _srepl(m: re.Match[str]) -> str:
                nonlocal changed
                oh = m.group(1)[1:].upper()
                nh = transform_hex_color(oh, preset, svg_band)
                if nh != oh:
                    changed = True
                return "#" + nh

            ntxt = _SVG_HEX_RE.sub(_srepl, txt)
            return (ntxt.encode("utf-8"), True) if changed else (blob, False)
        except Exception:
            return blob, False

    if not low.endswith((".png", ".jpg", ".jpeg")):
        return blob, False

    try:
        im = Image.open(io.BytesIO(blob))
        fmt = (im.format or ("PNG" if low.endswith(".png") else "JPEG")).upper()
        dpi = im.info.get("dpi")
        has_alpha = im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info)
        if has_alpha:
            alpha_band = (xml_band_name or src_band_name) if (fmt == "PNG" and len(blob) < 512 * 1024) else src_band_name
            rgba = np.array(im.convert("RGBA"), dtype=np.uint8)
            new_rgb = transform_rgb_array(rgba[..., :3], preset, alpha_band)
            if np.array_equal(new_rgb, rgba[..., :3]):
                return blob, False
            out_rgba = np.concatenate([new_rgb, rgba[..., 3:4]], axis=-1)
            out_im = Image.fromarray(out_rgba)
            buf = io.BytesIO()
            kw: dict[str, Any] = {"compress_level": 6}
            if dpi:
                kw["dpi"] = dpi
            out_im.save(buf, format="PNG", **kw)
            return buf.getvalue(), True

        rgb = np.array(im.convert("RGB"), dtype=np.uint8)
        new_rgb = transform_rgb_array(rgb, preset, src_band_name)
        if np.array_equal(new_rgb, rgb):
            return blob, False
        out_im = Image.fromarray(new_rgb)
        buf = io.BytesIO()
        if fmt == "PNG":
            kw = {"compress_level": 6}
            if dpi:
                kw["dpi"] = dpi
            out_im.save(buf, format="PNG", **kw)
        else:
            kw = {"quality": 92, "optimize": True}
            if dpi:
                kw["dpi"] = dpi
            out_im.save(buf, format="JPEG", **kw)
        return buf.getvalue(), True
    except Exception:
        return blob, False


def infer_source_band(color_family: str | None) -> str:
    fam = (color_family or "").lower()
    if any(k in fam for k in ("emerald", "green", "teal")):
        return "green"
    if any(k in fam for k in ("violet", "purple")):
        return "violet"
    if any(k in fam for k in ("crimson", "red")):
        return "crimson"
    if any(k in fam for k in ("warm_academic", "warm_heritage", "warm_consumer", "orange", "amber", "terracotta")):
        return "orange"
    if "all" in fam:
        return "all_cool"
    return "blue"


def _apply_series_srgb(sp_pr: ET._Element, hex_c: str, *, line_only: bool = False, dark_hex: str = "0F172A") -> int:
    """Assign a distinct series color to a chart `<c:spPr>` element without collapsing gradients."""
    hx = clamp_hex(hex_c)
    changed = 0
    if line_only:
        ln = sp_pr.find("a:ln", NS)
        if ln is None:
            ln = ET.SubElement(sp_pr, A + "ln", w="28575", cap="rnd")
        for tag in ("solidFill", "gradFill", "noFill", "pattFill"):
            old = ln.find("a:" + tag, NS)
            if old is not None:
                ln.remove(old)
        sf = ET.Element(A + "solidFill")
        ET.SubElement(sf, A + "srgbClr", val=hx)
        ln.insert(0, sf)
        return 1

    gf = sp_pr.find("a:gradFill", NS)
    if gf is not None:
        gs_els = gf.findall("a:gsLst/a:gs", NS)
        n_gs = len(gs_els)
        for gi, gs in enumerate(gs_els):
            for tag in ("srgbClr", "schemeClr"):
                old = gs.find("a:" + tag, NS)
                if old is not None:
                    alpha_els = [ch for ch in list(old) if local(ch) == "alpha"]
                    gs.remove(old)
                    if gi == 0 and n_gs >= 2:
                        sc_hex = mix_hex(hx, "FFFFFF", 0.24)
                    elif gi == n_gs - 1 and n_gs >= 2:
                        sc_hex = mix_hex(hx, dark_hex, 0.36)
                    else:
                        sc_hex = hx
                    nc = ET.SubElement(gs, A + "srgbClr", val=sc_hex)
                    for al in alpha_els:
                        nc.append(al)
                    changed += 1
        ln = sp_pr.find("a:ln", NS)
        if ln is not None:
            for sc in ln.findall(".//a:srgbClr", NS):
                sc.set("val", mix_hex(hx, "FFFFFF", 0.30))
                changed += 1
        return max(1, changed)

    sf = sp_pr.find("a:solidFill", NS)
    if sf is None:
        for tag in ("noFill", "pattFill", "schemeClr"):
            old = sp_pr.find("a:" + tag, NS)
            if old is not None:
                sp_pr.remove(old)
        sf = ET.Element(A + "solidFill")
        sp_pr.insert(0, sf)
    else:
        for ch in list(sf):
            sf.remove(ch)
    ET.SubElement(sf, A + "srgbClr", val=hx)
    ln = sp_pr.find("a:ln", NS)
    if ln is not None and ln.find("a:solidFill", NS) is not None:
        lsf = ln.find("a:solidFill", NS)
        for ch in list(lsf):
            lsf.remove(ch)
        ET.SubElement(lsf, A + "srgbClr", val=hx)
    return 1


def _ensure_ser_sppr(ser_el: ET._Element) -> ET._Element:
    sp_pr = ser_el.find("c:spPr", NS)
    if sp_pr is not None:
        return sp_pr
    sp_pr = ET.Element(C + "spPr")
    anchor_tags = {C + "idx", C + "order", C + "tx"}
    pos = 0
    for idx, ch in enumerate(ser_el):
        if ch.tag in anchor_tags:
            pos = idx + 1
    ser_el.insert(pos, sp_pr)
    return sp_pr


def recolor_chart_xml_bytes(
    xml_bytes: bytes,
    preset: dict[str, Any],
    src_band_name: str,
    to_style: str,
) -> Tuple[bytes, int]:
    """Recolor chart XML while protecting multi-series `<c:ser>` distinctness via OKLab separation."""
    try:
        root = ET.fromstring(xml_bytes)
    except Exception:
        return recolor_xml_bytes(xml_bytes, preset, src_band_name)

    ser_nodes = root.findall(f".//{{{NS['c']}}}ser")
    is_circular = any(
        root.find(f".//{{{NS['c']}}}{tag}") is not None
        for tag in ("pieChart", "pie3DChart", "doughnutChart", "ofPieChart")
    )
    if len(ser_nodes) < 2 and not is_circular:
        return recolor_xml_bytes(xml_bytes, preset, src_band_name)

    pal = get_palette(to_style)
    dark_anchor = pal.dark if pal.is_dark_stage else pal.primary
    n_needed = max(6, len(ser_nodes) if not is_circular else 12)
    distinct = ensure_distinct_chart_series(pal.chart_series, pal.card_bg, count=n_needed)
    changed = 0

    if is_circular and ser_nodes:
        ser0 = ser_nodes[0]
        dpts = ser0.findall("c:dPt", NS)
        if dpts:
            for pi, dpt in enumerate(dpts):
                p_hex = distinct[pi % len(distinct)]
                dsp = dpt.find("c:spPr", NS)
                if dsp is None:
                    dsp = ET.SubElement(dpt, C + "spPr")
                changed += _apply_series_srgb(dsp, p_hex, line_only=False, dark_hex=dark_anchor)
        else:
            sp_pr = _ensure_ser_sppr(ser0)
            changed += _apply_series_srgb(sp_pr, distinct[0], line_only=False, dark_hex=dark_anchor)
    else:
        for si, ser in enumerate(ser_nodes):
            s_hex = distinct[si % len(distinct)]
            parent = ser.getparent()
            is_line = parent is not None and local(parent) in ("lineChart", "line3DChart", "scatterChart")
            sp_pr = _ensure_ser_sppr(ser)
            changed += _apply_series_srgb(sp_pr, s_hex, line_only=is_line, dark_hex=dark_anchor)
            mk_sp = ser.find("c:marker/c:spPr", NS)
            if mk_sp is not None:
                changed += _apply_series_srgb(mk_sp, s_hex, line_only=False, dark_hex=dark_anchor)
            for dpt in ser.findall("c:dPt", NS):
                dsp = dpt.find("c:spPr", NS)
                if dsp is not None:
                    changed += _apply_series_srgb(dsp, s_hex, line_only=is_line, dark_hex=dark_anchor)

    # Recolor non-series elements (axes, titles, gridlines, legend) outside <c:ser>
    ser_ids = {id(s) for s in ser_nodes}
    for srgb in root.findall(".//a:srgbClr", NS):
        if any(id(anc) in ser_ids for anc in srgb.iterancestors()):
            continue
        old_h = (srgb.get("val") or "").upper()
        if len(old_h) == 6:
            new_h = transform_hex_color(old_h, preset, src_band_name)
            if new_h != old_h:
                srgb.set("val", new_h)
                changed += 1

    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True), changed


def recolor_pptx_full_stack(
    src_pptx: str | Path,
    out_pptx: str | Path,
    to_style: str = "emerald_cyber",
    from_band: str = "blue",
    only_slides: Optional[Set[int]] = None,
    exclude_media_names: Optional[Set[str]] = None,
) -> dict[str, Any]:
    """Losslessly recolor XML, theme, charts, and media parts across a `.pptx`."""
    if to_style not in ALL_RECOLOR_PRESETS:
        raise ValueError(f"Unknown preset {to_style!r}; valid={list(ALL_RECOLOR_PRESETS)}")
    if from_band not in SOURCE_BANDS:
        raise ValueError(f"Unknown band {from_band!r}; valid={list(SOURCE_BANDS)}")

    t0 = time.time()
    preset = ALL_RECOLOR_PRESETS[to_style]
    xml_band = (
        "all_chromatic_keep_gold"
        if (
            (to_style in COOL_TARGET_STYLES and from_band in ("blue", "green", "violet", "all_cool", "all_chromatic_keep_gold"))
            or from_band == "all_chromatic_keep_gold"
        )
        else from_band
    )
    excl = {x.lower() for x in (exclude_media_names or set())}
    allowed_xml_prefixes = (
        "ppt/theme/",
        "ppt/slides/",
        "ppt/slideLayouts/",
        "ppt/slideMasters/",
        "ppt/charts/",
        "ppt/tableStyles.xml",
    )
    target_media: Optional[Set[str]] = None
    target_charts: Optional[Set[str]] = None

    with zipfile.ZipFile(str(src_pptx), "r") as zin:
        if only_slides is not None:
            used_by_target: Set[str] = set()
            used_by_other: Set[str] = set()
            for name in zin.namelist():
                m = re.match(r"^ppt/slides/_rels/slide(\d+)\.xml\.rels$", name)
                if not m:
                    continue
                s_no = int(m.group(1))
                rel_txt = zin.read(name).decode("utf-8", errors="ignore")
                for tgt in re.findall(r'Target="\.\./([^"]+)"', rel_txt):
                    full_p = "ppt/" + tgt
                    (used_by_target if s_no in only_slides else used_by_other).add(full_p)
            target_media = {p for p in used_by_target if p.startswith("ppt/media/") and p not in used_by_other}
            target_charts = {p for p in used_by_target if p.startswith("ppt/charts/")}

        xml_parts = 0
        xml_colors = 0
        media_recolored = 0
        media_total = 0
        Path(out_pptx).parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(str(out_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                name = item.filename
                data = zin.read(name)
                if name.endswith(".xml") and name.startswith(allowed_xml_prefixes):
                    do_xml = True
                    if only_slides is not None:
                        if name.startswith(("ppt/theme/", "ppt/slideLayouts/", "ppt/slideMasters/")):
                            do_xml = False
                        elif name.startswith("ppt/slides/slide"):
                            sm = re.match(r"^ppt/slides/slide(\d+)\.xml$", name)
                            do_xml = bool(sm and int(sm.group(1)) in only_slides)
                        elif name.startswith("ppt/charts/") and target_charts is not None:
                            do_xml = name in target_charts
                    if do_xml:
                        if name.startswith("ppt/charts/"):
                            new_data, cnt = recolor_chart_xml_bytes(data, preset, xml_band, to_style)
                        else:
                            new_data, cnt = recolor_xml_bytes(data, preset, xml_band)
                        if cnt > 0:
                            xml_parts += 1
                            xml_colors += cnt
                            data = new_data
                elif name.startswith("ppt/media/"):
                    media_total += 1
                    if os.path.basename(name).lower() not in excl and (target_media is None or name in target_media):
                        new_blob, chg = recolor_media_blob(name, data, preset, from_band, xml_band_name=xml_band)
                        if chg:
                            media_recolored += 1
                            data = new_blob
                zout.writestr(item, data)

    return {
        "src_pptx": str(src_pptx),
        "out_pptx": str(out_pptx),
        "from_band": from_band,
        "xml_band": xml_band,
        "to_style": to_style,
        "xml_parts_touched": xml_parts,
        "xml_colors_shifted": xml_colors,
        "media_recolored": media_recolored,
        "media_total": media_total,
        "elapsed_sec": round(time.time() - t0, 2),
        "size_mb": round(Path(out_pptx).stat().st_size / (1024 * 1024), 2),
    }


def _resolve_slide_rel_target(target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join("ppt/slides", target))


def _accumulate_xml_hue_hist(
    xml_bytes: bytes,
    hist: np.ndarray,
    *,
    warm_totals: Optional[list[float]] = None,
) -> None:
    text = xml_bytes.decode("utf-8", errors="ignore")
    for _, hex6, _ in _XML_HEX_RE.findall(text):
        r = int(hex6[0:2], 16) / 255.0
        g = int(hex6[2:4], 16) / 255.0
        b = int(hex6[4:6], 16) / 255.0
        hh, s, v = colorsys.rgb_to_hsv(r, g, b)
        h_deg = hh * 360.0
        if s >= 0.22 and (0.16 <= v <= 0.96 or (v > 0.96 and s >= 0.45)):
            w = s * v * 12.0
            if not (22.0 <= h_deg <= 58.0):
                hist[int(round(h_deg)) % 360] += w
            if warm_totals is not None and not (39.5 < h_deg <= 58.0):
                warm_totals[1] += w
                if s >= 0.25 and (h_deg >= 325.0 or h_deg <= 39.5):
                    warm_totals[0] += w


def _accumulate_media_hue_hist(
    partname: str,
    blob: bytes,
    hist: np.ndarray,
    *,
    warm_totals: Optional[list[float]] = None,
) -> None:
    low = partname.lower()
    if low.endswith(".svg"):
        try:
            txt = blob.decode("utf-8", errors="ignore")
            for hx in _SVG_HEX_RE.findall(txt):
                hex6 = hx[1:]
                r = int(hex6[0:2], 16) / 255.0
                g = int(hex6[2:4], 16) / 255.0
                b = int(hex6[4:6], 16) / 255.0
                hh, s, v = colorsys.rgb_to_hsv(r, g, b)
                h_deg = hh * 360.0
                if s >= 0.22 and (0.16 <= v <= 0.96 or (v > 0.96 and s >= 0.45)):
                    w = s * v * 12.0
                    if v <= 0.96 and not (22.0 <= h_deg <= 58.0):
                        hist[int(round(h_deg)) % 360] += w
                    if warm_totals is not None and not (39.5 < h_deg <= 58.0):
                        warm_totals[1] += w
                        if s >= 0.25 and (h_deg >= 325.0 or h_deg <= 39.5):
                            warm_totals[0] += w
        except Exception:
            pass
        return

    if not low.endswith((".png", ".jpg", ".jpeg")):
        return
    try:
        with Image.open(io.BytesIO(blob)) as im:
            if max(im.size) < 32:
                return
            work = im.copy()
            work.thumbnail((128, 128), Image.Resampling.BILINEAR)
            has_alpha = work.mode in ("RGBA", "LA", "PA") or (work.mode == "P" and "transparency" in work.info)
            if has_alpha:
                rgba = np.array(work.convert("RGBA"), dtype=np.float32)
                rgb = rgba[..., :3] / 255.0
                alpha_ok = rgba[..., 3] >= 32.0
            else:
                rgb = np.array(work.convert("RGB"), dtype=np.float32) / 255.0
                alpha_ok = np.ones(rgb.shape[:2], dtype=bool)
    except Exception:
        return

    r, g, b = rgb[..., 0], rgb[..., 1], rgb[..., 2]
    maxc = np.maximum(np.maximum(r, g), b)
    minc = np.minimum(np.minimum(r, g), b)
    diff = maxc - minc
    s = np.where(maxc > 1e-6, diff / np.maximum(maxc, 1e-6), 0.0)
    v = maxc
    safe_diff = np.where(diff > 1e-6, diff, 1.0)
    rc = (maxc - r) / safe_diff
    gc = (maxc - g) / safe_diff
    bc = (maxc - b) / safe_diff
    h = np.zeros_like(maxc)
    mask_d = diff > 1e-6
    h = np.where(mask_d & (r == maxc), bc - gc, h)
    h = np.where(mask_d & (g == maxc), 2.0 + rc - bc, h)
    h = np.where(mask_d & (b == maxc), 4.0 + gc - rc, h)
    h_deg = ((h / 6.0) % 1.0) * 360.0

    valid = alpha_ok & (s >= 0.22) & (v >= 0.16) & (v <= 0.96) & ~((h_deg >= 22.0) & (h_deg <= 58.0))
    if np.any(valid):
        h_bins = np.mod(np.round(h_deg[valid]).astype(np.int32), 360)
        weights = (s[valid] * v[valid]).astype(np.float64)
        total_w = float(weights.sum())
        if total_w > 1e-6:
            weights = weights * min(1.0, 200.0 / total_w)
            hist += np.bincount(h_bins, weights=weights, minlength=360)

    if warm_totals is not None:
        valid_all = alpha_ok & (s >= 0.22) & (v >= 0.16) & ((v <= 0.96) | (s >= 0.45)) & ~((h_deg > 39.5) & (h_deg <= 58.0))
        if np.any(valid_all):
            w_all = (s[valid_all] * v[valid_all]).astype(np.float64)
            raw_sum = float(w_all.sum())
            if raw_sum > 1e-6:
                scale = min(1.0, 200.0 / raw_sum)
                warm_mask = (s[valid_all] >= 0.25) & ((h_deg[valid_all] >= 325.0) | (h_deg[valid_all] <= 39.5))
                warm_totals[1] += raw_sum * scale
                warm_totals[0] += float(w_all[warm_mask].sum()) * scale


def _weighted_circular_median_deg(hist: np.ndarray) -> Optional[float]:
    if float(hist.sum()) <= 1e-6:
        return None
    degs = np.arange(360, dtype=np.float64)
    diff_mat = np.abs(((degs[:, None] - degs[None, :] + 180.0) % 360.0) - 180.0)
    losses = diff_mat @ hist
    return float(np.argmin(losses))


def align_donor_slides_to_anchor_hue(
    pptx_path: str | Path,
    out_pptx: str | Path,
    sequence: list[dict[str, Any]],
    *,
    min_hue_diff_deg: float = 14.0,
) -> dict[str, Any]:
    """Shift off-hue donor slides, exclusive charts, and exclusive media toward anchor body hue."""
    src_p = Path(pptx_path)
    out_p = Path(out_pptx)

    with zipfile.ZipFile(str(src_p), "r") as zin:
        zip_items = [(item, zin.read(item.filename)) for item in zin.infolist()]
    zmap: dict[str, bytes] = {item.filename: data for item, data in zip_items if not item.is_dir()}

    slide_media: dict[int, set[str]] = {}
    media_to_slides: dict[str, set[int]] = {}
    chart_to_slides: dict[str, set[int]] = {}

    for part_name, blob in zmap.items():
        m = re.match(r"^ppt/slides/_rels/slide(\d+)\.xml\.rels$", part_name)
        if not m:
            continue
        s_no = int(m.group(1))
        try:
            rels_root = ET.fromstring(blob)
        except Exception:
            continue
        for rel in rels_root:
            if rel.get("TargetMode") == "External":
                continue
            tgt = _resolve_slide_rel_target(rel.get("Target", ""))
            if tgt.startswith("ppt/media/"):
                slide_media.setdefault(s_no, set()).add(tgt)
                media_to_slides.setdefault(tgt, set()).add(s_no)
            elif tgt.startswith("ppt/charts/") and tgt.endswith(".xml"):
                chart_to_slides.setdefault(tgt, set()).add(s_no)

    anchor_all_slides: set[int] = set()
    anchor_body_slides: list[int] = []
    donor_slides: list[int] = []

    for slide_idx, entry in enumerate(sequence, start=1):
        role = entry.get("source_role")
        t_scene = entry.get("target_scene", "")
        if role in ("anchor", "anchor_adapt"):
            anchor_all_slides.add(slide_idx)
            if t_scene not in ("cover", "toc", "section_divider", "closing"):
                anchor_body_slides.append(slide_idx)
        elif role == "donor":
            donor_slides.append(slide_idx)

    donor_slide_set = set(donor_slides)
    anchor_hist = np.zeros(360, dtype=np.float64)
    anchor_warm_totals = [0.0, 0.0]
    seen_anchor_media: set[str] = set()
    hue_seed_slides = anchor_body_slides if anchor_body_slides else sorted(anchor_all_slides)
    for s_idx in hue_seed_slides:
        s_part = f"ppt/slides/slide{s_idx}.xml"
        if s_part in zmap:
            _accumulate_xml_hue_hist(zmap[s_part], anchor_hist)
        for m_part in slide_media.get(s_idx, ()):
            if m_part in seen_anchor_media or m_part not in zmap or not m_part.lower().endswith(".svg"):
                continue
            if not (media_to_slides.get(m_part, set()) & donor_slide_set):
                seen_anchor_media.add(m_part)
                _accumulate_media_hue_hist(m_part, zmap[m_part], anchor_hist)

    if float(anchor_hist.sum()) < 10.0:
        for s_idx in hue_seed_slides:
            for m_part in slide_media.get(s_idx, ()):
                if m_part in seen_anchor_media or m_part not in zmap or m_part.lower().endswith(".svg"):
                    continue
                if len(zmap[m_part]) < 600_000 and not (media_to_slides.get(m_part, set()) & donor_slide_set):
                    seen_anchor_media.add(m_part)
                    _accumulate_media_hue_hist(m_part, zmap[m_part], anchor_hist)

    anchor_hue = _weighted_circular_median_deg(anchor_hist)
    if anchor_hue is None:
        for s_idx in sorted(anchor_all_slides):
            s_part = f"ppt/slides/slide{s_idx}.xml"
            if s_part in zmap:
                _accumulate_xml_hue_hist(zmap[s_part], anchor_hist)
            for m_part in slide_media.get(s_idx, ()):
                if m_part in seen_anchor_media or m_part not in zmap:
                    continue
                if len(zmap[m_part]) < 800_000 and not (media_to_slides.get(m_part, set()) & donor_slide_set):
                    seen_anchor_media.add(m_part)
                    _accumulate_media_hue_hist(m_part, zmap[m_part], anchor_hist)
        anchor_hue = _weighted_circular_median_deg(anchor_hist)

    seen_warm_media: set[str] = set()
    dummy_hist = np.zeros(360, dtype=np.float64)
    for s_idx in sorted(anchor_all_slides):
        s_part = f"ppt/slides/slide{s_idx}.xml"
        if s_part in zmap:
            _accumulate_xml_hue_hist(zmap[s_part], dummy_hist, warm_totals=anchor_warm_totals)
        for m_part in slide_media.get(s_idx, ()):
            if m_part in seen_warm_media or m_part not in zmap or not m_part.lower().endswith(".svg"):
                continue
            if not (media_to_slides.get(m_part, set()) & donor_slide_set):
                seen_warm_media.add(m_part)
                _accumulate_media_hue_hist(m_part, zmap[m_part], dummy_hist, warm_totals=anchor_warm_totals)
    if anchor_warm_totals[1] < 10.0:
        for s_idx in sorted(anchor_all_slides):
            for m_part in slide_media.get(s_idx, ()):
                if m_part in seen_warm_media or m_part not in zmap or m_part.lower().endswith(".svg"):
                    continue
                if len(zmap[m_part]) < 600_000 and not (media_to_slides.get(m_part, set()) & donor_slide_set):
                    seen_warm_media.add(m_part)
                    _accumulate_media_hue_hist(m_part, zmap[m_part], dummy_hist, warm_totals=anchor_warm_totals)
    anchor_warm_share = anchor_warm_totals[0] / max(1e-6, anchor_warm_totals[1])

    if anchor_hue is None:
        out_p.parent.mkdir(parents=True, exist_ok=True)
        if src_p.resolve() != out_p.resolve():
            shutil.copy2(str(src_p), str(out_p))
        return {"aligned_slides": [], "anchor_hue": None, "anchor_warm_share": round(anchor_warm_share, 4)}

    is_cool_anchor_without_warm = (72.0 <= anchor_hue <= 318.0) and (anchor_warm_share < 0.08)
    donor_targets: dict[int, tuple[float, float, float]] = {}
    for s_idx in donor_slides:
        d_hist = np.zeros(360, dtype=np.float64)
        d_warm_totals = [0.0, 0.0]
        s_part = f"ppt/slides/slide{s_idx}.xml"
        if s_part in zmap:
            _accumulate_xml_hue_hist(zmap[s_part], d_hist, warm_totals=d_warm_totals)
        raster_cands: list[str] = []
        for m_part in slide_media.get(s_idx, ()):
            if m_part not in zmap:
                continue
            refs = media_to_slides.get(m_part, set())
            if not (refs & anchor_all_slides) and len(zmap[m_part]) < 600_000:
                if m_part.lower().endswith(".svg"):
                    _accumulate_media_hue_hist(m_part, zmap[m_part], d_hist, warm_totals=d_warm_totals)
                else:
                    raster_cands.append(m_part)
        if float(d_hist.sum()) < 10.0:
            for m_part in raster_cands:
                _accumulate_media_hue_hist(m_part, zmap[m_part], d_hist)
        if d_warm_totals[1] < 10.0:
            for m_part in raster_cands:
                _accumulate_media_hue_hist(m_part, zmap[m_part], dummy_hist, warm_totals=d_warm_totals)
        donor_warm_share = d_warm_totals[0] / max(1e-6, d_warm_totals[1])
        cool_clash = is_cool_anchor_without_warm and donor_warm_share >= 0.04
        d_hue = _weighted_circular_median_deg(d_hist)
        if d_hue is None:
            if not cool_clash:
                continue
            d_hue_val = 28.0
            diff = abs(((d_hue_val - anchor_hue + 180.0) % 360.0) - 180.0)
        else:
            d_hue_val = d_hue
            diff = abs(((d_hue - anchor_hue + 180.0) % 360.0) - 180.0)
        if diff >= min_hue_diff_deg or cool_clash:
            donor_targets[s_idx] = (d_hue_val, diff, donor_warm_share)

    aligned_info: list[dict[str, Any]] = []
    if donor_targets:
        preset = {
            "target_hue": anchor_hue,
            "secondary_hue": anchor_hue,
            "spread": 0.52,
            "sat_scale": 0.98,
            "val_scale": 1.0,
            "dark_desat": 0.08,
        }
        donor_xml_band = "all_chromatic_keep_gold" if is_cool_anchor_without_warm else "all_cool"
        aligned_set = set(donor_targets.keys())
        recolored_parts: set[str] = set()

        for s_idx in sorted(aligned_set):
            s_part = f"ppt/slides/slide{s_idx}.xml"
            xml_cnt = 0
            if s_part in zmap and s_part not in recolored_parts:
                new_xml, xml_cnt = recolor_xml_bytes(zmap[s_part], preset, donor_xml_band)
                if xml_cnt > 0:
                    zmap[s_part] = new_xml
                recolored_parts.add(s_part)

            m_cnt = 0
            for m_part in sorted(slide_media.get(s_idx, ())):
                if m_part in recolored_parts or m_part not in zmap:
                    continue
                if media_to_slides.get(m_part) == {s_idx} and len(zmap[m_part]) < 512 * 1024:
                    new_blob, chg = recolor_media_blob(
                        m_part,
                        zmap[m_part],
                        preset,
                        "all_cool",
                        xml_band_name=donor_xml_band,
                    )
                    if chg:
                        zmap[m_part] = new_blob
                        m_cnt += 1
                    recolored_parts.add(m_part)

            d_hue_val, diff, d_warm_share = donor_targets[s_idx]
            aligned_info.append({
                "slide": s_idx,
                "donor_hue": round(d_hue_val, 1),
                "donor_warm_share": round(d_warm_share, 4),
                "target_hue": round(anchor_hue, 1),
                "hue_diff": round(diff, 1),
                "xml_colors_shifted": xml_cnt,
                "media_recolored": m_cnt,
            })

        for c_part, refs in sorted(chart_to_slides.items()):
            if refs and refs.issubset(aligned_set) and c_part in zmap and c_part not in recolored_parts:
                new_c, c_cnt = recolor_xml_bytes(zmap[c_part], preset, donor_xml_band)
                if c_cnt > 0:
                    zmap[c_part] = new_c
                recolored_parts.add(c_part)

    out_p.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".openppt_align_", suffix=".pptx", dir=str(out_p.parent))
    os.close(fd)
    tmp_p = Path(tmp_name)
    try:
        with zipfile.ZipFile(str(tmp_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for item, orig_data in zip_items:
                if item.is_dir():
                    zout.writestr(item, orig_data)
                else:
                    zout.writestr(item, zmap.get(item.filename, orig_data))
        os.replace(str(tmp_p), str(out_p))
    finally:
        if tmp_p.exists():
            tmp_p.unlink(missing_ok=True)

    return {
        "anchor_hue": round(anchor_hue, 1),
        "anchor_warm_share": round(anchor_warm_share, 4),
        "aligned_slides": aligned_info,
    }

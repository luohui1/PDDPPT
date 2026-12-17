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

from ..ooxml.package import A, A_NS, C, C_NS, NS, P_NS, local
from ..palettes import (
    apply_color_transforms,
    clamp_hex,
    ensure_distinct_chart_series,
    get_palette,
    hex_to_oklch,
    mix_hex,
    oklab_distance,
    oklch_to_hex,
    relative_luminance,
)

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


def _extract_sppr_hex(sp_pr: Optional[ET._Element]) -> Optional[str]:
    if sp_pr is None or sp_pr.find("a:noFill", NS) is not None:
        return None
    gf = sp_pr.find("a:gradFill", NS)
    if gf is not None:
        gs_els = gf.findall("a:gsLst/a:gs", NS)
        if gs_els:
            mid = gs_els[len(gs_els) // 2]
            sc = mid.find("a:srgbClr", NS)
            if sc is not None and sc.get("val"):
                return clamp_hex(sc.get("val"))
            for gs in gs_els:
                sc = gs.find("a:srgbClr", NS)
                if sc is not None and sc.get("val"):
                    return clamp_hex(sc.get("val"))
    sf = sp_pr.find("a:solidFill/a:srgbClr", NS)
    if sf is not None and sf.get("val"):
        return clamp_hex(sf.get("val"))
    ln_sf = sp_pr.find("a:ln/a:solidFill/a:srgbClr", NS)
    if ln_sf is not None and ln_sf.get("val"):
        return clamp_hex(ln_sf.get("val"))
    return None


def _is_muted_track_sppr(sp_pr: Optional[ET._Element]) -> bool:
    if sp_pr is None:
        return False
    sf_clr = sp_pr.find("a:solidFill/a:srgbClr", NS)
    if sf_clr is None or not sf_clr.get("val"):
        return False
    val = clamp_hex(sf_clr.get("val"))
    al = sf_clr.find("a:alpha", NS)
    if al is not None:
        try:
            if int(al.get("val") or "100000") <= 28000:
                return True
        except ValueError:
            pass
    return val in {"E2E8F0", "CBD5E1", "F1F5F9"}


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
        eff = sp_pr.find("a:effectLst", NS)
        if eff is not None:
            for esc in eff.findall(".//a:srgbClr", NS):
                if (esc.get("val") or "").upper() != "000000":
                    esc.set("val", hx)
        return 1

    # Preserve intentional transparent masks/spacers (waterfall base, funnel pad, half-gauge mask)
    if sp_pr.find("a:noFill", NS) is not None and sp_pr.find("a:gradFill", NS) is None and sp_pr.find("a:solidFill", NS) is None:
        return 0

    gf = sp_pr.find("a:gradFill", NS)
    if gf is not None:
        is_radial_orb = gf.find("a:path", NS) is not None
        gs_els = gf.findall("a:gsLst/a:gs", NS)
        n_gs = len(gs_els)
        for gi, gs in enumerate(gs_els):
            for tag in ("srgbClr", "schemeClr"):
                old = gs.find("a:" + tag, NS)
                if old is not None:
                    alpha_els = [ch for ch in list(old) if local(ch) == "alpha"]
                    gs.remove(old)
                    if gi == 0 and n_gs >= 2:
                        sc_hex = mix_hex(hx, "FFFFFF", 0.56 if is_radial_orb else 0.14)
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
        eff = sp_pr.find("a:effectLst", NS)
        if eff is not None:
            for esc in eff.findall(".//a:srgbClr", NS):
                if (esc.get("val") or "").upper() != "000000":
                    esc.set("val", hx)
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
    has_multi_dpt = any(len(s.findall("c:dPt", NS)) >= 2 for s in ser_nodes)
    if len(ser_nodes) < 2 and not is_circular and not has_multi_dpt:
        return recolor_xml_bytes(xml_bytes, preset, src_band_name)

    pal = get_palette(to_style)
    dark_anchor = pal.dark if pal.is_dark_stage else pal.primary
    n_needed = max(8, len(ser_nodes) if not is_circular else 12)
    distinct = ensure_distinct_chart_series(pal.chart_series, pal.card_bg, count=n_needed)
    changed = 0

    if is_circular and ser_nodes:
        ser0 = ser_nodes[0]
        dpts = ser0.findall("c:dPt", NS)
        if dpts:
            active_pi = 0
            for dpt in dpts:
                dsp = dpt.find("c:spPr", NS)
                if dsp is not None and dsp.find("a:noFill", NS) is not None:
                    continue
                if _is_muted_track_sppr(dsp):
                    sf_t = dsp.find("a:solidFill", NS)
                    if sf_t is not None:
                        for ch in list(sf_t):
                            sf_t.remove(ch)
                        if pal.is_dark_stage:
                            ET.SubElement(ET.SubElement(sf_t, A + "srgbClr", val="94A3B8"), A + "alpha", val="22000")
                        else:
                            ET.SubElement(sf_t, A + "srgbClr", val="E2E8F0")
                        changed += 1
                    continue
                p_hex = distinct[active_pi % len(distinct)]
                active_pi += 1
                if dsp is None:
                    dsp = ET.SubElement(dpt, C + "spPr")
                changed += _apply_series_srgb(dsp, p_hex, line_only=False, dark_hex=dark_anchor)
        else:
            sp_pr = _ensure_ser_sppr(ser0)
            changed += _apply_series_srgb(sp_pr, distinct[0], line_only=False, dark_hex=dark_anchor)
    else:
        vis_si = 0
        for ser in ser_nodes:
            parent = ser.getparent()
            is_line = parent is not None and local(parent) in ("lineChart", "line3DChart", "scatterChart")
            sp_pr = _ensure_ser_sppr(ser)
            if not is_line and sp_pr.find("a:noFill", NS) is not None and sp_pr.find("a:gradFill", NS) is None and sp_pr.find("a:solidFill", NS) is None:
                continue
            if not is_line and _is_muted_track_sppr(sp_pr):
                sf_t = sp_pr.find("a:solidFill", NS)
                if sf_t is not None:
                    for ch in list(sf_t):
                        sf_t.remove(ch)
                    if pal.is_dark_stage:
                        ET.SubElement(ET.SubElement(sf_t, A + "srgbClr", val="94A3B8"), A + "alpha", val="18000")
                    else:
                        ET.SubElement(sf_t, A + "srgbClr", val="E2E8F0")
                    changed += 1
                continue
            sp3d_el = sp_pr.find("a:sp3d", NS)
            if not is_line and sp3d_el is not None and sp3d_el.get("prstMaterial") == "clear":
                glass_tint = mix_hex(pal.accent, "FFFFFF", 0.45)
                changed += _apply_series_srgb(sp_pr, glass_tint, line_only=False, dark_hex=pal.primary)
                continue

            s_hex = distinct[vis_si % len(distinct)]
            vis_si += 1
            changed += _apply_series_srgb(sp_pr, s_hex, line_only=is_line, dark_hex=dark_anchor)
            mk_sp = ser.find("c:marker/c:spPr", NS)
            if mk_sp is not None:
                changed += _apply_series_srgb(mk_sp, s_hex, line_only=False, dark_hex=dark_anchor)

            dpts = ser.findall("c:dPt", NS)
            if dpts:
                orig_dpt_colors = [_extract_sppr_hex(d.find("c:spPr", NS)) for d in dpts]
                valid_orig = [c for c in orig_dpt_colors if c is not None]
                uniq_groups: list[str] = []
                for c_o in valid_orig:
                    if not any(oklab_distance(c_o, g_c) < 0.08 for g_c in uniq_groups):
                        uniq_groups.append(c_o)

                if len(uniq_groups) >= 3:
                    # Multi-hue per-point series (3D crystal orbs, waterfall total/pos/neg, funnel tiers)
                    for dpt, orig_c in zip(dpts, orig_dpt_colors):
                        dsp = dpt.find("c:spPr", NS)
                        if dsp is None or orig_c is None:
                            continue
                        g_idx = next((gi for gi, gc in enumerate(uniq_groups) if oklab_distance(orig_c, gc) < 0.08), 0)
                        p_hex = distinct[g_idx % len(distinct)]
                        changed += _apply_series_srgb(dsp, p_hex, line_only=is_line, dark_hex=dark_anchor)
                elif len(uniq_groups) == 2:
                    # Peak-spotlight single series (N-1 regular bars + 1 contrasting peak bar)
                    counts = [
                        sum(1 for c_o in valid_orig if oklab_distance(c_o, g_c) < 0.08)
                        for g_c in uniq_groups
                    ]
                    base_g = 0 if counts[0] >= counts[1] else 1
                    contrast_hex = next(
                        (c_d for c_d in (pal.highlight, *distinct[1:], pal.accent) if oklab_distance(c_d, s_hex) >= 0.14),
                        distinct[1 % len(distinct)],
                    )
                    for dpt, orig_c in zip(dpts, orig_dpt_colors):
                        dsp = dpt.find("c:spPr", NS)
                        if dsp is None or orig_c is None:
                            continue
                        is_base_pt = oklab_distance(orig_c, uniq_groups[base_g]) < 0.08
                        p_hex = mix_hex(s_hex, dark_anchor, 0.14) if is_base_pt else contrast_hex
                        changed += _apply_series_srgb(dsp, p_hex, line_only=is_line, dark_hex=dark_anchor)
                else:
                    for dpt in dpts:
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


def _resolve_part_rel_target(owner_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(owner_part), target))


def _rels_part_for(part_name: str) -> str:
    dirname = posixpath.dirname(part_name)
    basename = posixpath.basename(part_name)
    return f"{dirname}/_rels/{basename}.rels" if dirname else f"_rels/{basename}.rels"


def _resolve_slide_theme_context(
    zmap: dict[str, bytes],
    slide_part: str,
) -> tuple[dict[str, str], Optional[str], Optional[str], Optional[str]]:
    """Resolve effective theme color map, layout part, master part, and theme part for a slide."""
    layout_part: Optional[str] = None
    master_part: Optional[str] = None
    theme_part: Optional[str] = None

    sl_rels_p = _rels_part_for(slide_part)
    if sl_rels_p in zmap:
        try:
            for rel in ET.fromstring(zmap[sl_rels_p]):
                if rel.get("TargetMode") != "External" and (rel.get("Type") or "").endswith("/slideLayout"):
                    layout_part = _resolve_part_rel_target(slide_part, rel.get("Target", ""))
                    break
        except Exception:
            pass

    if layout_part:
        lay_rels_p = _rels_part_for(layout_part)
        if lay_rels_p in zmap:
            try:
                for rel in ET.fromstring(zmap[lay_rels_p]):
                    if rel.get("TargetMode") != "External" and (rel.get("Type") or "").endswith("/slideMaster"):
                        master_part = _resolve_part_rel_target(layout_part, rel.get("Target", ""))
                        break
            except Exception:
                pass

    if master_part:
        mst_rels_p = _rels_part_for(master_part)
        if mst_rels_p in zmap:
            try:
                for rel in ET.fromstring(zmap[mst_rels_p]):
                    if rel.get("TargetMode") != "External" and (rel.get("Type") or "").endswith("/theme"):
                        theme_part = _resolve_part_rel_target(master_part, rel.get("Target", ""))
                        break
            except Exception:
                pass

    if not theme_part or theme_part not in zmap:
        theme_cands = sorted(n for n in zmap if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
        theme_part = theme_cands[0] if theme_cands else None

    colors: dict[str, str] = {}
    if theme_part and theme_part in zmap:
        try:
            t_root = ET.fromstring(zmap[theme_part])
            scheme = t_root.find(f".//{{{A_NS}}}clrScheme")
            if scheme is not None:
                for ch in scheme:
                    slot_name = local(ch)
                    srgb = ch.find(f"{{{A_NS}}}srgbClr")
                    sys_clr = ch.find(f"{{{A_NS}}}sysClr")
                    raw = (
                        (srgb.get("val") or "")
                        if srgb is not None
                        else ((sys_clr.get("lastClr") or "") if sys_clr is not None else "")
                    ).strip()
                    if re.fullmatch(r"[0-9A-Fa-f]{6}", raw):
                        colors[slot_name] = raw.upper()
        except Exception:
            pass

    aliases: dict[str, str] = {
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

    def _apply_cmap(el: Optional[ET._Element]) -> None:
        if el is None:
            return
        for key in list(aliases):
            mapped = el.get(key)
            if mapped:
                aliases[key] = mapped

    if master_part and master_part in zmap:
        try:
            m_root = ET.fromstring(zmap[master_part])
            _apply_cmap(m_root.find(f".//{{{P_NS}}}clrMap"))
        except Exception:
            pass
    for part_p in (layout_part, slide_part):
        if part_p and part_p in zmap:
            try:
                p_root = ET.fromstring(zmap[part_p])
                ovr = p_root.find(f".//{{{P_NS}}}clrMapOvr/{{{A_NS}}}overrideClrMapping")
                _apply_cmap(ovr)
            except Exception:
                pass

    resolved: dict[str, str] = dict(colors)
    for alias, target in aliases.items():
        if target in colors:
            resolved[alias] = colors[target]
    return resolved, layout_part, master_part, theme_part


def _iter_effective_xml_colors(
    root: ET._Element,
    theme_colors: Optional[dict[str, str]] = None,
):
    """Yield `(element, eff_hex, weight_scale, is_text)` for visible sRGB, sysClr, and active schemeClr nodes."""
    fill_tags = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")
    sp_override_cache: dict[int, tuple[bool, bool]] = {}

    def _sp_overrides(sp_el: ET._Element) -> tuple[bool, bool]:
        key = id(sp_el)
        if key in sp_override_cache:
            return sp_override_cache[key]
        sp_pr = sp_el.find(f"{{{P_NS}}}spPr")
        has_fill = False
        has_ln = False
        if sp_pr is not None:
            has_fill = any(sp_pr.find(f"{{{A_NS}}}{ft}") is not None for ft in fill_tags)
            ln = sp_pr.find(f"{{{A_NS}}}ln")
            has_ln = ln is not None and any(ln.find(f"{{{A_NS}}}{ft}") is not None for ft in fill_tags)
        sp_override_cache[key] = (has_fill, has_ln)
        return has_fill, has_ln

    for node in root.iter():
        if not isinstance(node.tag, str):
            continue
        ln = local(node)
        if ln not in ("srgbClr", "schemeClr", "sysClr"):
            continue
        par = node.getparent()
        par_ln = local(par) if par is not None and isinstance(par.tag, str) else ""
        if par_ln in ("effectRef", "fontRef"):
            continue

        weight_scale = 1.0
        is_text = False
        ancs = list(node.iterancestors())
        anc_names = [local(a) for a in ancs if isinstance(a.tag, str)]

        if par_ln in ("fillRef", "lnRef"):
            if (par.get("idx") or "0") == "0":
                continue
            sp_anc = next((a for a in ancs if local(a) in ("sp", "cxnSp")), None)
            if sp_anc is not None:
                has_fill, has_ln = _sp_overrides(sp_anc)
                if par_ln == "fillRef" and has_fill:
                    continue
                if par_ln == "lnRef" and has_ln:
                    continue
            if par_ln == "lnRef":
                weight_scale = 0.25
        elif "txBody" in anc_names or any(t in anc_names for t in ("rPr", "defRPr", "endParaRPr", "buClr")):
            is_text = True
            weight_scale = 0.12 if ln == "srgbClr" else 0.45
        elif par_ln == "ln" or "ln" in anc_names[:3]:
            weight_scale = 0.70

        base_hex: Optional[str] = None
        if ln == "srgbClr":
            raw = (node.get("val") or "").strip()
            if re.fullmatch(r"[0-9A-Fa-f]{6}", raw):
                base_hex = raw.upper()
        elif ln == "sysClr":
            raw = (node.get("lastClr") or "").strip()
            if re.fullmatch(r"[0-9A-Fa-f]{6}", raw):
                base_hex = raw.upper()
        elif ln == "schemeClr" and theme_colors:
            slot = (node.get("val") or "").strip()
            if slot in theme_colors:
                base_hex = theme_colors[slot]

        if not base_hex:
            continue
        eff_hex, alpha = apply_color_transforms(base_hex, list(node))
        if alpha < 0.15:
            continue
        yield node, eff_hex, weight_scale, is_text


def _accumulate_xml_hue_hist(
    xml_bytes: bytes,
    hist: np.ndarray,
    *,
    warm_totals: Optional[list[float]] = None,
    theme_colors: Optional[dict[str, str]] = None,
    oklch_hist: Optional[np.ndarray] = None,
    explicit_hist: Optional[np.ndarray] = None,
    skip_text_in_warm: bool = False,
    part_weight: float = 1.0,
) -> None:
    try:
        root = ET.fromstring(xml_bytes)
    except Exception:
        text = xml_bytes.decode("utf-8", errors="ignore")
        for _, hex6, _ in _XML_HEX_RE.findall(text):
            r = int(hex6[0:2], 16) / 255.0
            g = int(hex6[2:4], 16) / 255.0
            b = int(hex6[4:6], 16) / 255.0
            hh, s, v = colorsys.rgb_to_hsv(r, g, b)
            h_deg = hh * 360.0
            if s >= 0.22 and (0.16 <= v <= 0.96 or (v > 0.96 and s >= 0.45)):
                w = s * v * 12.0 * part_weight
                if not (22.0 <= h_deg <= 58.0):
                    hist[int(round(h_deg)) % 360] += w
                    if explicit_hist is not None:
                        explicit_hist[int(round(h_deg)) % 360] += w
                if warm_totals is not None and not (39.5 < h_deg <= 58.0):
                    warm_totals[1] += w
                    if s >= 0.25 and (h_deg >= 325.0 or h_deg <= 39.5):
                        warm_totals[0] += w
        return

    for node, hex6, weight_scale, is_text in _iter_effective_xml_colors(root, theme_colors=theme_colors):
        r = int(hex6[0:2], 16) / 255.0
        g = int(hex6[2:4], 16) / 255.0
        b = int(hex6[4:6], 16) / 255.0
        hh, s, v = colorsys.rgb_to_hsv(r, g, b)
        h_deg = hh * 360.0
        L_ok, C_ok, H_ok = hex_to_oklch(hex6)
        # Skip neutral whites, paper cards, and dark-slate grays while keeping soft chromatic banners.
        if C_ok < 0.042 or L_ok < 0.10 or (L_ok > 0.96 and C_ok < 0.06):
            continue
        if s < 0.14:
            continue
        w = max(0.25, s * max(0.35, v)) * 12.0 * weight_scale * part_weight
        if not (22.0 <= h_deg <= 58.0):
            hist[int(round(h_deg)) % 360] += w
            if oklch_hist is not None:
                oklch_hist[int(round(H_ok)) % 360] += w
            if explicit_hist is not None and local(node) in ("srgbClr", "sysClr"):
                explicit_hist[int(round(h_deg)) % 360] += w
        if warm_totals is not None and not (39.5 < h_deg <= 58.0) and not (skip_text_in_warm and is_text):
            warm_totals[1] += w
            if s >= 0.25 and C_ok >= 0.055 and (h_deg >= 325.0 or h_deg <= 39.5):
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


def _is_alpha_non_photo_media(partname: str, blob: bytes) -> bool:
    low = partname.lower()
    if low.endswith(".svg"):
        return True
    if not low.endswith(".png"):
        return False
    try:
        with Image.open(io.BytesIO(blob)) as im:
            return im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info)
    except Exception:
        return False


def _build_donor_shift_fn(
    anchor_hsv_hue: float,
    anchor_oklch_hue: float,
    off_hue_centers: list[float],
    min_hue_diff_deg: float,
):
    """Build a minimal-intervention OKLCH color shifter preserving neutrals, gold, and unrelated badges."""
    anchor_ok_centers = [hex_to_oklch(oklch_to_hex(0.55, 0.14, anchor_oklch_hue))[2]]
    off_ok_centers: list[float] = []
    for ch in off_hue_centers:
        rr, gg, bb = colorsys.hsv_to_rgb((ch % 360.0) / 360.0, 0.85, 0.72)
        hx = f"{int(round(rr * 255)):02X}{int(round(gg * 255)):02X}{int(round(bb * 255)):02X}"
        off_ok_centers.append(hex_to_oklch(hx)[2])
    target_ok_h = anchor_ok_centers[0]
    min_anchor_gap = max(20.0, min_hue_diff_deg * 0.62)

    def _shift(hex_val: str) -> str:
        h_clean = clamp_hex(hex_val)
        r, g, b = int(h_clean[0:2], 16) / 255.0, int(h_clean[2:4], 16) / 255.0, int(h_clean[4:6], 16) / 255.0
        hh, s, v = colorsys.rgb_to_hsv(r, g, b)
        h_deg = hh * 360.0
        L_ok, C_ok, H_ok = hex_to_oklch(h_clean)

        # Preserve neutral dark/light backgrounds, neutral borders, and dark-slate body text
        if C_ok < 0.042 or s < 0.12 or (L_ok >= 0.94 and C_ok < 0.055) or (L_ok <= 0.28 and C_ok < 0.045):
            return h_clean

        # Protect genuine bright gold medals/highlights around 40..58 deg
        if 39.5 <= h_deg <= 58.0 and v >= 0.72 and s >= 0.45:
            return h_clean

        # Already close to anchor hue -> leave untouched
        anchor_dist = abs(((h_deg - anchor_hsv_hue + 180.0) % 360.0) - 180.0)
        if anchor_dist < min_anchor_gap:
            return h_clean

        # Only shift hues belonging to the donor slide's detected jarring off-hue clusters
        best_center_ok: Optional[float] = None
        best_dist = 999.0
        for ch_hsv, ch_ok in zip(off_hue_centers, off_ok_centers):
            d = abs(((h_deg - ch_hsv + 180.0) % 360.0) - 180.0)
            if d < best_dist:
                best_dist = d
                best_center_ok = ch_ok
        if best_center_ok is None or best_dist > 54.0:
            return h_clean

        blend = 1.0 if best_dist <= 38.0 else 0.5 * (1.0 + math.cos(math.pi * (best_dist - 38.0) / 16.0))
        if blend <= 0.05:
            return h_clean

        delta_ok = ((H_ok - best_center_ok + 180.0) % 360.0) - 180.0
        shifted_h = (target_ok_h + max(-22.0, min(22.0, delta_ok * 0.35))) % 360.0
        if blend < 0.999:
            a_rad = math.radians(H_ok)
            b_rad = math.radians(shifted_h)
            final_h = math.degrees(
                math.atan2((1.0 - blend) * math.sin(a_rad) + blend * math.sin(b_rad),
                           (1.0 - blend) * math.cos(a_rad) + blend * math.cos(b_rad))
            ) % 360.0
        else:
            final_h = shifted_h
        return oklch_to_hex(L_ok, C_ok, final_h)

    return _shift


def _recolor_donor_xml_selective(
    xml_bytes: bytes,
    shift_fn,
    theme_colors: Optional[dict[str, str]],
    *,
    skip_series: bool = False,
) -> tuple[bytes, int]:
    """Recolor jarring off-hue srgbClr/schemeClr in XML while guarding multi-stop gradient contrast & chart series."""
    try:
        root = ET.fromstring(xml_bytes)
    except Exception:
        return xml_bytes, 0

    changed = 0
    ser_ids: set[int] = {id(s) for s in root.findall(f".//{{{C_NS}}}ser")} if skip_series else set()
    fill_tags = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")

    def _in_skip_context(el: ET._Element) -> bool:
        if ser_ids and any(id(a) in ser_ids for a in el.iterancestors()):
            return True
        if local(el) != "schemeClr":
            return False
        par = el.getparent()
        par_ln = local(par) if par is not None and isinstance(par.tag, str) else ""
        if par_ln in ("effectRef", "fontRef"):
            return True
        if par_ln in ("fillRef", "lnRef"):
            if (par.get("idx") or "0") == "0":
                return True
            sp_anc = next((a for a in el.iterancestors() if local(a) in ("sp", "cxnSp")), None)
            if sp_anc is not None:
                sp_pr = sp_anc.find(f"{{{P_NS}}}spPr")
                if sp_pr is not None:
                    if par_ln == "fillRef" and any(sp_pr.find(f"{{{A_NS}}}{ft}") is not None for ft in fill_tags):
                        return True
                    if par_ln == "lnRef":
                        ln_el = sp_pr.find(f"{{{A_NS}}}ln")
                        if ln_el is not None and any(ln_el.find(f"{{{A_NS}}}{ft}") is not None for ft in fill_tags):
                            return True
        return False

    def _resolve_node_candidate(el: ET._Element) -> Optional[tuple[str, str, str]]:
        ln = local(el)
        if ln == "srgbClr":
            raw = (el.get("val") or "").strip()
            if not re.fullmatch(r"[0-9A-Fa-f]{6}", raw):
                return None
            old_h = raw.upper()
            new_h = shift_fn(old_h)
            return (ln, old_h, new_h) if new_h != old_h else None
        if ln == "schemeClr" and theme_colors:
            slot = (el.get("val") or "").strip()
            if slot in ("lt1", "dk1", "bg1", "tx1"):
                return None
            base_h = theme_colors.get(slot)
            if not base_h:
                return None
            eff_h, alpha = apply_color_transforms(base_h, list(el))
            if alpha < 0.15:
                return None
            # Only remap schemeClr when its effective color is actually shifted
            if shift_fn(eff_h) == eff_h:
                return None
            new_base = shift_fn(base_h)
            if new_base == base_h:
                new_base = shift_fn(eff_h)
                if new_base == eff_h:
                    return None
                return ("scheme_eff", base_h, new_base)
            return ("scheme", base_h, new_base)
        return None

    def _apply_node_change(el: ET._Element, kind: str, new_val: str) -> None:
        if kind == "srgbClr":
            el.set("val", new_val)
        elif kind == "scheme":
            el.tag = f"{{{A_NS}}}srgbClr"
            el.set("val", new_val)
        elif kind == "scheme_eff":
            el.tag = f"{{{A_NS}}}srgbClr"
            el.set("val", new_val)
            for ch in list(el):
                if local(ch) != "alpha":
                    el.remove(ch)

    # 1. Handle <a:gradFill> with contrast-inversion protection
    grad_nodes = root.findall(f".//{{{A_NS}}}gradFill")
    grad_child_ids: set[int] = set()
    for gf in grad_nodes:
        if _in_skip_context(gf):
            continue
        gs_els = gf.findall(f"./{{{A_NS}}}gsLst/{{{A_NS}}}gs")
        orig_lums: list[float] = []
        orig_chromas: list[float] = []
        stop_updates: list[tuple[ET._Element, str, str, str]] = []
        for gs in gs_els:
            grad_child_ids.add(id(gs))
            clr = next((ch for ch in gs if isinstance(ch.tag, str) and local(ch) in ("srgbClr", "schemeClr")), None)
            if clr is None:
                continue
            grad_child_ids.add(id(clr))
            ln = local(clr)
            base_h = None
            if ln == "srgbClr":
                raw = (clr.get("val") or "").strip()
                if re.fullmatch(r"[0-9A-Fa-f]{6}", raw):
                    base_h = raw.upper()
            elif ln == "schemeClr" and theme_colors:
                base_h = theme_colors.get((clr.get("val") or "").strip())
            if not base_h:
                continue
            eff_h, _ = apply_color_transforms(base_h, list(clr))
            orig_lums.append(relative_luminance(eff_h))
            orig_chromas.append(hex_to_oklch(eff_h)[1])
            cand = _resolve_node_candidate(clr)
            if cand is not None:
                stop_updates.append((clr, cand[0], eff_h, cand[2]))

        if not stop_updates:
            continue
        # Preserve subtle near-neutral multi-stop gradients
        if orig_chromas and max(orig_chromas) < 0.045:
            continue
        # Verify luminance stop ordering is preserved without inversion or collapse
        if len(orig_lums) >= 2:
            upd_map = {id(clr): (kind, nv) for clr, kind, _, nv in stop_updates}
            new_lums: list[float] = []
            for gs in gs_els:
                clr = next((ch for ch in gs if isinstance(ch.tag, str) and local(ch) in ("srgbClr", "schemeClr")), None)
                if clr is None:
                    continue
                if id(clr) in upd_map:
                    kind, nv = upd_map[id(clr)]
                    if kind == "scheme_eff":
                        new_lums.append(relative_luminance(nv))
                    else:
                        new_h, _ = apply_color_transforms(nv, list(clr))
                        new_lums.append(relative_luminance(new_h))
                else:
                    raw = (clr.get("val") or "").strip() if local(clr) == "srgbClr" else (theme_colors or {}).get((clr.get("val") or "").strip(), "FFFFFF")
                    eff_h, _ = apply_color_transforms(clamp_hex(raw), list(clr))
                    new_lums.append(relative_luminance(eff_h))
            inverted = False
            for i in range(len(orig_lums)):
                for j in range(i + 1, len(orig_lums)):
                    dl_o = orig_lums[i] - orig_lums[j]
                    dl_n = new_lums[i] - new_lums[j]
                    if abs(dl_o) >= 0.04 and (dl_o * dl_n <= 0.0 or abs(dl_n) < 0.35 * abs(dl_o)):
                        inverted = True
                        break
                if inverted:
                    break
            if inverted:
                continue

        for clr, kind, _, nv in stop_updates:
            _apply_node_change(clr, kind, nv)
            changed += 1

    # 2. Handle remaining srgbClr & off-hue schemeClr elements
    for node in list(root.iter()):
        if not isinstance(node.tag, str) or id(node) in grad_child_ids:
            continue
        if local(node) not in ("srgbClr", "schemeClr"):
            continue
        if _in_skip_context(node):
            continue
        cand = _resolve_node_candidate(node)
        if cand is not None:
            _apply_node_change(node, cand[0], cand[2])
            changed += 1

    if changed == 0:
        return xml_bytes, 0
    return ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes"), changed


def align_donor_slides_to_anchor_hue(
    pptx_path: str | Path,
    out_pptx: str | Path,
    sequence: list[dict[str, Any]],
    *,
    min_hue_diff_deg: float = 35.0,
) -> dict[str, Any]:
    """Shift genuine off-hue donor slides, exclusive layouts/themes, and exclusive badges toward anchor hue."""
    src_p = Path(pptx_path)
    out_p = Path(out_pptx)

    with zipfile.ZipFile(str(src_p), "r") as zin:
        zip_items = [(item, zin.read(item.filename)) for item in zin.infolist()]
    zmap: dict[str, bytes] = {item.filename: data for item, data in zip_items if not item.is_dir()}

    slide_media: dict[int, set[str]] = {}
    media_to_slides: dict[str, set[int]] = {}
    chart_to_slides: dict[str, set[int]] = {}
    slide_theme_ctx: dict[int, tuple[dict[str, str], Optional[str], Optional[str], Optional[str]]] = {}
    layout_to_slides: dict[str, set[int]] = {}
    master_to_slides: dict[str, set[int]] = {}
    theme_to_slides: dict[str, set[int]] = {}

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

    for slide_idx in range(1, len(sequence) + 1):
        s_part = f"ppt/slides/slide{slide_idx}.xml"
        if s_part not in zmap:
            continue
        t_cols, lay_p, mst_p, th_p = _resolve_slide_theme_context(zmap, s_part)
        slide_theme_ctx[slide_idx] = (t_cols, lay_p, mst_p, th_p)
        if lay_p:
            layout_to_slides.setdefault(lay_p, set()).add(slide_idx)
        if mst_p:
            master_to_slides.setdefault(mst_p, set()).add(slide_idx)
        if th_p:
            theme_to_slides.setdefault(th_p, set()).add(slide_idx)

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
    anchor_oklch_hist = np.zeros(360, dtype=np.float64)
    anchor_warm_totals = [0.0, 0.0]
    seen_anchor_media: set[str] = set()
    hue_seed_slides = anchor_body_slides if anchor_body_slides else sorted(anchor_all_slides)

    for s_idx in hue_seed_slides:
        s_part = f"ppt/slides/slide{s_idx}.xml"
        t_cols, lay_p, _, _ = slide_theme_ctx.get(s_idx, ({}, None, None, None))
        if s_part in zmap:
            _accumulate_xml_hue_hist(
                zmap[s_part],
                anchor_hist,
                theme_colors=t_cols,
                oklch_hist=anchor_oklch_hist,
            )
        if lay_p and lay_p in zmap and not (layout_to_slides.get(lay_p, set()) & donor_slide_set):
            _accumulate_xml_hue_hist(
                zmap[lay_p],
                anchor_hist,
                theme_colors=t_cols,
                oklch_hist=anchor_oklch_hist,
                part_weight=0.45,
            )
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
            t_cols, lay_p, _, _ = slide_theme_ctx.get(s_idx, ({}, None, None, None))
            if s_part in zmap:
                _accumulate_xml_hue_hist(
                    zmap[s_part],
                    anchor_hist,
                    theme_colors=t_cols,
                    oklch_hist=anchor_oklch_hist,
                )
            if lay_p and lay_p in zmap and not (layout_to_slides.get(lay_p, set()) & donor_slide_set):
                _accumulate_xml_hue_hist(
                    zmap[lay_p],
                    anchor_hist,
                    theme_colors=t_cols,
                    oklch_hist=anchor_oklch_hist,
                    part_weight=0.45,
                )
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
        t_cols, _, _, _ = slide_theme_ctx.get(s_idx, ({}, None, None, None))
        if s_part in zmap:
            _accumulate_xml_hue_hist(
                zmap[s_part],
                dummy_hist,
                warm_totals=anchor_warm_totals,
                theme_colors=t_cols,
                skip_text_in_warm=True,
            )
        for m_part in slide_media.get(s_idx, ()):
            if m_part in seen_warm_media or m_part not in zmap or not m_part.lower().endswith(".svg"):
                continue
            if not (media_to_slides.get(m_part, set()) & donor_slide_set):
                seen_warm_media.add(m_part)
                _accumulate_media_hue_hist(m_part, zmap[m_part], dummy_hist, warm_totals=anchor_warm_totals)
    if anchor_warm_totals[1] < 10.0:
        for s_idx in sorted(anchor_all_slides):
            s_part = f"ppt/slides/slide{s_idx}.xml"
            t_cols, _, _, _ = slide_theme_ctx.get(s_idx, ({}, None, None, None))
            if s_part in zmap:
                _accumulate_xml_hue_hist(
                    zmap[s_part],
                    dummy_hist,
                    warm_totals=anchor_warm_totals,
                    theme_colors=t_cols,
                    skip_text_in_warm=False,
                )
            for m_part in slide_media.get(s_idx, ()):
                if m_part in seen_warm_media or m_part not in zmap or m_part.lower().endswith(".svg"):
                    continue
                if len(zmap[m_part]) < 600_000 and not (media_to_slides.get(m_part, set()) & donor_slide_set):
                    seen_warm_media.add(m_part)
                    _accumulate_media_hue_hist(m_part, zmap[m_part], dummy_hist, warm_totals=anchor_warm_totals)
    anchor_warm_share = anchor_warm_totals[0] / max(1e-6, anchor_warm_totals[1])

    # Measure per-slide dominant chromatic hue for diagnostics
    per_slide_hues: dict[int, Optional[float]] = {}
    slide_hists: dict[int, np.ndarray] = {}
    slide_explicit_hists: dict[int, np.ndarray] = {}
    slide_warm_totals_map: dict[int, list[float]] = {}
    for s_idx in range(1, len(sequence) + 1):
        s_part = f"ppt/slides/slide{s_idx}.xml"
        if s_part not in zmap:
            continue
        t_cols, lay_p, _, _ = slide_theme_ctx.get(s_idx, ({}, None, None, None))
        s_hist = np.zeros(360, dtype=np.float64)
        s_exp_hist = np.zeros(360, dtype=np.float64)
        s_warm_totals = [0.0, 0.0]
        _accumulate_xml_hue_hist(
            zmap[s_part],
            s_hist,
            warm_totals=s_warm_totals,
            theme_colors=t_cols,
            explicit_hist=s_exp_hist,
        )
        if lay_p and lay_p in zmap and (s_idx not in donor_slide_set or not (layout_to_slides.get(lay_p, set()) & anchor_all_slides)):
            _accumulate_xml_hue_hist(
                zmap[lay_p],
                s_hist,
                warm_totals=s_warm_totals,
                theme_colors=t_cols,
                explicit_hist=s_exp_hist,
                part_weight=0.5,
            )
        raster_cands: list[str] = []
        for m_part in slide_media.get(s_idx, ()):
            if m_part not in zmap:
                continue
            refs = media_to_slides.get(m_part, set())
            if (s_idx not in donor_slide_set or not (refs & anchor_all_slides)) and len(zmap[m_part]) < 600_000:
                if m_part.lower().endswith(".svg"):
                    _accumulate_media_hue_hist(m_part, zmap[m_part], s_hist, warm_totals=s_warm_totals)
                    _accumulate_media_hue_hist(m_part, zmap[m_part], s_exp_hist)
                else:
                    raster_cands.append(m_part)
        if float(s_hist.sum()) < 10.0:
            for m_part in raster_cands:
                _accumulate_media_hue_hist(m_part, zmap[m_part], s_hist)
        if s_warm_totals[1] < 10.0:
            for m_part in raster_cands:
                _accumulate_media_hue_hist(m_part, zmap[m_part], dummy_hist, warm_totals=s_warm_totals)
        s_hue = _weighted_circular_median_deg(s_hist)
        per_slide_hues[s_idx] = round(s_hue, 1) if s_hue is not None else None
        slide_hists[s_idx] = s_hist
        slide_explicit_hists[s_idx] = s_exp_hist
        slide_warm_totals_map[s_idx] = s_warm_totals

    if anchor_hue is None:
        out_p.parent.mkdir(parents=True, exist_ok=True)
        if src_p.resolve() != out_p.resolve():
            shutil.copy2(str(src_p), str(out_p))
        return {
            "aligned_slides": [],
            "recolored_slides": [],
            "anchor_hue": None,
            "per_slide_hues": per_slide_hues,
            "anchor_warm_share": round(anchor_warm_share, 4),
            "slide_diagnostics": [],
        }

    anchor_oklch_hue = _weighted_circular_median_deg(anchor_oklch_hist)
    if anchor_oklch_hue is None:
        rr, gg, bb = colorsys.hsv_to_rgb((anchor_hue % 360.0) / 360.0, 0.85, 0.72)
        anchor_oklch_hue = hex_to_oklch(f"{int(round(rr * 255)):02X}{int(round(gg * 255)):02X}{int(round(bb * 255)):02X}")[2]

    is_cool_anchor_without_warm = (72.0 <= anchor_hue <= 318.0) and (anchor_warm_share < 0.08)
    donor_targets: dict[int, tuple[float, float, float, str, list[float]]] = {}
    slide_diagnostics: list[dict[str, Any]] = []
    min_accent_weight = 12.0

    for s_idx in donor_slides:
        d_hist = slide_hists.get(s_idx, np.zeros(360, dtype=np.float64))
        d_exp_hist = slide_explicit_hists.get(s_idx, np.zeros(360, dtype=np.float64))
        d_warm_totals = slide_warm_totals_map.get(s_idx, [0.0, 0.0])
        donor_weight = float(d_hist.sum())
        exp_weight = float(d_exp_hist.sum())
        donor_warm_share = d_warm_totals[0] / max(1e-6, d_warm_totals[1])
        cool_clash = is_cool_anchor_without_warm and donor_warm_share >= 0.04 and d_warm_totals[0] >= 10.0
        d_hue = per_slide_hues.get(s_idx)
        exp_hue = _weighted_circular_median_deg(d_exp_hist)

        if d_hue is None:
            if not cool_clash:
                slide_diagnostics.append({
                    "slide": s_idx,
                    "action": "skipped",
                    "reason": "neutral_or_no_chromatic_accents",
                    "accent_weight": round(donor_weight, 1),
                })
                continue
            d_hue_val = 28.0
            diff = abs(((d_hue_val - anchor_hue + 180.0) % 360.0) - 180.0)
        else:
            d_hue_val = float(d_hue)
            diff = abs(((d_hue_val - anchor_hue + 180.0) % 360.0) - 180.0)

        exp_diff = abs(((float(exp_hue) - anchor_hue + 180.0) % 360.0) - 180.0) if exp_hue is not None else 0.0
        substantial = donor_weight >= min_accent_weight
        exp_clash = (exp_hue is not None) and (exp_diff >= min_hue_diff_deg) and (exp_weight >= min_accent_weight)

        if (diff >= min_hue_diff_deg and substantial) or exp_clash or cool_clash:
            off_centers: list[float] = []
            if diff >= min_hue_diff_deg:
                off_centers.append(d_hue_val)
            if exp_clash and exp_hue is not None:
                if all(abs(((float(exp_hue) - oc + 180.0) % 360.0) - 180.0) > 20.0 for oc in off_centers):
                    off_centers.append(float(exp_hue))
            if cool_clash:
                if all(abs(((25.0 - oc + 180.0) % 360.0) - 180.0) > 20.0 for oc in off_centers):
                    off_centers.append(25.0)
            # Also detect secondary substantial off-hue clusters (>= 30% share and >= min_accent_weight) while preserving small status badges
            for hist_ref, w_ref in ((d_hist, donor_weight), (d_exp_hist, exp_weight)):
                if w_ref <= 1e-6:
                    continue
                for b0 in range(0, 360, 30):
                    bin_w = float(hist_ref[b0 : b0 + 30].sum())
                    if bin_w >= min_accent_weight and (bin_w / w_ref) >= 0.30:
                        bc = (b0 + 15.0) % 360.0
                        if abs(((bc - anchor_hue + 180.0) % 360.0) - 180.0) >= min_hue_diff_deg:
                            if all(abs(((bc - oc + 180.0) % 360.0) - 180.0) > 25.0 for oc in off_centers):
                                off_centers.append(bc)
            if diff >= min_hue_diff_deg and substantial:
                reason = f"hue_clash:{d_hue_val:.1f}->{anchor_hue:.1f}(diff={diff:.1f},w={donor_weight:.1f})"
            elif exp_clash and exp_hue is not None:
                reason = f"explicit_srgb_clash:{float(exp_hue):.1f}->{anchor_hue:.1f}(diff={exp_diff:.1f},w={exp_weight:.1f})"
            else:
                reason = f"warm_clash_on_cool_anchor:warm_share={donor_warm_share:.3f}"
            eff_hue_reported = d_hue_val if diff >= min_hue_diff_deg else (float(exp_hue) if exp_clash and exp_hue is not None else d_hue_val)
            eff_diff_reported = max(diff, exp_diff if exp_clash else 0.0)
            donor_targets[s_idx] = (eff_hue_reported, eff_diff_reported, donor_warm_share, reason, off_centers)
            slide_diagnostics.append({
                "slide": s_idx,
                "action": "recolored",
                "reason": reason,
                "donor_hue": round(eff_hue_reported, 1),
                "hue_diff": round(eff_diff_reported, 1),
                "accent_weight": round(donor_weight, 1),
            })
        else:
            skip_reason = (
                f"within_hue_tolerance:diff={diff:.1f}<{min_hue_diff_deg:.1f}"
                if diff < min_hue_diff_deg
                else f"low_accent_weight:{donor_weight:.1f}<{min_accent_weight:.1f}"
            )
            slide_diagnostics.append({
                "slide": s_idx,
                "action": "skipped",
                "reason": skip_reason,
                "donor_hue": round(d_hue_val, 1),
                "hue_diff": round(diff, 1),
                "accent_weight": round(donor_weight, 1),
            })

    aligned_info: list[dict[str, Any]] = []
    recolored_parts: set[str] = set()
    if donor_targets:
        preset = {
            "target_hue": anchor_hue,
            "secondary_hue": anchor_hue,
            "spread": 0.52,
            "sat_scale": 0.98,
            "val_scale": 1.0,
            "dark_desat": 0.08,
        }
        donor_xml_band = "all_chromatic_keep_gold" if (is_cool_anchor_without_warm or any(t[1] >= min_hue_diff_deg for t in donor_targets.values())) else "all_cool"
        aligned_set = set(donor_targets.keys())

        for s_idx in sorted(aligned_set):
            d_hue_val, diff, d_warm_share, reason, off_centers = donor_targets[s_idx]
            shift_fn = _build_donor_shift_fn(anchor_hue, anchor_oklch_hue, off_centers, min_hue_diff_deg)
            t_cols, lay_p, mst_p, th_p = slide_theme_ctx.get(s_idx, ({}, None, None, None))

            s_part = f"ppt/slides/slide{s_idx}.xml"
            xml_cnt = 0
            if s_part in zmap and s_part not in recolored_parts:
                new_xml, xml_cnt = _recolor_donor_xml_selective(zmap[s_part], shift_fn, t_cols, skip_series=False)
                if xml_cnt > 0:
                    zmap[s_part] = new_xml
                recolored_parts.add(s_part)

            # Recolor donor-exclusive slideLayout / slideMaster / theme parts only when never shared by anchor slides
            for excl_p, owners in ((lay_p, layout_to_slides), (mst_p, master_to_slides), (th_p, theme_to_slides)):
                if not excl_p or excl_p not in zmap or excl_p in recolored_parts:
                    continue
                if owners.get(excl_p, set()).issubset(aligned_set) and not (owners.get(excl_p, set()) & anchor_all_slides):
                    new_ep, ep_cnt = _recolor_donor_xml_selective(zmap[excl_p], shift_fn, t_cols, skip_series=False)
                    if ep_cnt > 0:
                        zmap[excl_p] = new_ep
                        xml_cnt += ep_cnt
                    recolored_parts.add(excl_p)

            m_cnt = 0
            for m_part in sorted(slide_media.get(s_idx, ())):
                if m_part in recolored_parts or m_part not in zmap:
                    continue
                if (
                    media_to_slides.get(m_part) == {s_idx}
                    and len(zmap[m_part]) < 512 * 1024
                    and _is_alpha_non_photo_media(m_part, zmap[m_part])
                ):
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

            aligned_info.append({
                "slide": s_idx,
                "donor_hue": round(d_hue_val, 1),
                "donor_warm_share": round(d_warm_share, 4),
                "target_hue": round(anchor_hue, 1),
                "hue_diff": round(diff, 1),
                "xml_colors_shifted": xml_cnt,
                "media_recolored": m_cnt,
                "trigger_reason": reason,
            })

        for c_part, refs in sorted(chart_to_slides.items()):
            if refs and refs.issubset(aligned_set) and c_part in zmap and c_part not in recolored_parts:
                ref_s = next(iter(refs))
                t_cols = slide_theme_ctx.get(ref_s, ({}, None, None, None))[0]
                _, _, _, _, off_centers = donor_targets[ref_s]
                c_shift_fn = _build_donor_shift_fn(anchor_hue, anchor_oklch_hue, off_centers, min_hue_diff_deg)
                try:
                    c_root = ET.fromstring(zmap[c_part])
                    ser_cnt = len(c_root.findall(f".//{{{C_NS}}}ser"))
                    is_circ = any(
                        c_root.find(f".//{{{C_NS}}}{tag}") is not None
                        for tag in ("pieChart", "pie3DChart", "doughnutChart", "ofPieChart")
                    )
                    # Preserve multi-series / circular chart series colors; shift only single-series or non-series chrome
                    skip_ser = (ser_cnt >= 2) or is_circ
                except Exception:
                    skip_ser = True
                new_c, c_cnt = _recolor_donor_xml_selective(zmap[c_part], c_shift_fn, t_cols, skip_series=skip_ser)
                if c_cnt > 0:
                    zmap[c_part] = new_c
                recolored_parts.add(c_part)

    if not recolored_parts:
        if src_p.resolve() != out_p.resolve():
            out_p.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(str(src_p), str(out_p))
    else:
        _stored_exts = (
            ".png", ".jpg", ".jpeg", ".webp", ".gif",
            ".fntdata", ".odttf", ".ttf", ".otf",
            ".xlsx", ".xlsm", ".mp4", ".mp3",
        )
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
                        ctype = zipfile.ZIP_STORED if item.filename.lower().endswith(_stored_exts) else zipfile.ZIP_DEFLATED
                        zout.writestr(item.filename, zmap.get(item.filename, orig_data), compress_type=ctype)
            os.replace(str(tmp_p), str(out_p))
        finally:
            if tmp_p.exists():
                tmp_p.unlink(missing_ok=True)

    recolored_slides = [int(item["slide"]) for item in aligned_info]
    return {
        "anchor_hue": round(anchor_hue, 1),
        "anchor_warm_share": round(anchor_warm_share, 4),
        "aligned_slides": aligned_info,
        "recolored_slides": recolored_slides,
        "per_slide_hues": per_slide_hues,
        "slide_diagnostics": slide_diagnostics,
    }

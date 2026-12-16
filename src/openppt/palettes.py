"""Perceptual OKLCH design system, WCAG 2.1 contrast guards, and 12 curated palettes."""
from __future__ import annotations

import colorsys
from dataclasses import dataclass
import math
import re
from typing import Literal

from lxml import etree as ET

from .ooxml.package import A, NS, local

StyleMode = Literal["scientific", "flagship_3d"]


def _srgb_to_linear(c: float) -> float:
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def _linear_to_srgb(c: float) -> float:
    c = max(0.0, min(1.0, c))
    return 12.92 * c if c <= 0.0031308 else 1.055 * (c ** (1.0 / 2.4)) - 0.055


def clamp_hex(hex_val: str, fallback: str = "0F3D7A") -> str:
    h = (hex_val or "").strip().lstrip("#").upper()
    return h if re.fullmatch(r"[0-9A-F]{6}", h) else fallback


def hex_to_oklch(hex_val: str) -> tuple[float, float, float]:
    """Convert 6-char hex sRGB into Björn Ottosson OKLCH (L in [0..1], C >= 0, H in [0..360))."""
    h = clamp_hex(hex_val)
    r = _srgb_to_linear(int(h[0:2], 16) / 255.0)
    g = _srgb_to_linear(int(h[2:4], 16) / 255.0)
    b = _srgb_to_linear(int(h[4:6], 16) / 255.0)

    l_ = (0.4122214708 * r + 0.5363325363 * g + 0.0514459929 * b) ** (1.0 / 3.0)
    m_ = (0.2119034982 * r + 0.6806995451 * g + 0.1073969566 * b) ** (1.0 / 3.0)
    s_ = (0.0883024619 * r + 0.2817188376 * g + 0.6299787005 * b) ** (1.0 / 3.0)

    L = 0.2104542553 * l_ + 0.7936177850 * m_ - 0.0040720468 * s_
    a = 1.9779984951 * l_ - 2.4285922050 * m_ + 0.4505937099 * s_
    b_val = 0.0259040371 * l_ + 0.7827717662 * m_ - 0.8086757660 * s_

    C = math.hypot(a, b_val)
    H = (math.degrees(math.atan2(b_val, a)) + 360.0) % 360.0
    return (max(0.0, min(1.0, L)), C, H)


def _oklch_to_linear_rgb(L: float, C: float, H_deg: float) -> tuple[float, float, float]:
    rad = math.radians(H_deg)
    a = C * math.cos(rad)
    b_val = C * math.sin(rad)

    l_ = L + 0.3963377774 * a + 0.2158037573 * b_val
    m_ = L - 0.1055613458 * a - 0.0638541728 * b_val
    s_ = L - 0.0894841775 * a - 1.2914855480 * b_val

    l3, m3, s3 = l_ * l_ * l_, m_ * m_ * m_, s_ * s_ * s_
    r = +4.0767416621 * l3 - 3.3077115913 * m3 + 0.2309699292 * s3
    g = -1.2684380046 * l3 + 2.6097574011 * m3 - 0.3413193965 * s3
    b = -0.0041960863 * l3 - 0.7034186147 * m3 + 1.7076147010 * s3
    return (r, g, b)


def oklch_to_hex(L: float, C: float, H_deg: float) -> str:
    """Convert OKLCH -> sRGB 6-char hex with binary-search chroma gamut clipping."""
    L = max(0.0, min(1.0, L))
    if L <= 1e-4:
        return "000000"
    if L >= 0.9995 or C <= 1e-5:
        v = max(0, min(255, round(_linear_to_srgb(L ** 3) * 255)))
        return f"{v:02X}{v:02X}{v:02X}"

    lo, hi = 0.0, max(0.0, C)
    r, g, b = _oklch_to_linear_rgb(L, hi, H_deg)
    if not (-1e-5 <= r <= 1.00001 and -1e-5 <= g <= 1.00001 and -1e-5 <= b <= 1.00001):
        for _ in range(14):
            mid = 0.5 * (lo + hi)
            mr, mg, mb = _oklch_to_linear_rgb(L, mid, H_deg)
            if -1e-5 <= mr <= 1.00001 and -1e-5 <= mg <= 1.00001 and -1e-5 <= mb <= 1.00001:
                lo = mid
            else:
                hi = mid
        r, g, b = _oklch_to_linear_rgb(L, lo, H_deg)

    return "".join(f"{max(0, min(255, round(_linear_to_srgb(ch) * 255))):02X}" for ch in (r, g, b))


def shift_lightness(hex_val: str, target_l: float, c_scale: float = 1.0) -> str:
    _, c, h = hex_to_oklch(hex_val)
    return oklch_to_hex(target_l, c * c_scale, h)


def mix_hex(hex_a: str, hex_b: str, t: float) -> str:
    t = max(0.0, min(1.0, t))
    ha, hb = clamp_hex(hex_a), clamp_hex(hex_b)
    vals = [
        round(int(ha[i : i + 2], 16) * (1.0 - t) + int(hb[i : i + 2], 16) * t)
        for i in (0, 2, 4)
    ]
    return "".join(f"{max(0, min(255, v)):02X}" for v in vals)


def composite_over_hex(fg_hex: str, bg_hex: str, alpha: float) -> str:
    return mix_hex(bg_hex, fg_hex, alpha)


def relative_luminance(hex_val: str) -> float:
    h = clamp_hex(hex_val)
    r = _srgb_to_linear(int(h[0:2], 16) / 255.0)
    g = _srgb_to_linear(int(h[2:4], 16) / 255.0)
    b = _srgb_to_linear(int(h[4:6], 16) / 255.0)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def wcag_contrast(hex_a: str, hex_b: str) -> float:
    ya, yb = relative_luminance(hex_a), relative_luminance(hex_b)
    hi, lo = (ya, yb) if ya >= yb else (yb, ya)
    return (hi + 0.05) / (lo + 0.05)


def best_text_on(backdrop_hex: str, light_hex: str = "FFFFFF", dark_hex: str = "0F172A") -> str:
    return light_hex if wcag_contrast(light_hex, backdrop_hex) >= wcag_contrast(dark_hex, backdrop_hex) else dark_hex


def apply_color_transforms(base_hex: str, transforms: list[ET._Element]) -> tuple[str, float]:
    """Evaluate ECMA-376 child color transforms -> (effective_rgb_hex, alpha_01)."""
    h_clean = clamp_hex(base_hex)
    r, g, b = (int(h_clean[i : i + 2], 16) / 255.0 for i in (0, 2, 4))
    alpha = 1.0
    for child in transforms:
        if not isinstance(child.tag, str):
            continue
        t = local(child)
        raw = child.get("val")
        val = int(raw) / 100000.0 if (raw is not None and re.fullmatch(r"[+-]?\d+", raw)) else None
        if t == "tint" and val is not None:
            r = 1.0 - (1.0 - r) * val
            g = 1.0 - (1.0 - g) * val
            b = 1.0 - (1.0 - b) * val
        elif t == "shade" and val is not None:
            r, g, b = r * val, g * val, b * val
        elif t in ("lumMod", "lumOff", "lum", "satMod", "satOff", "sat", "hueMod", "hueOff", "hue") and val is not None:
            hh, ll, ss = colorsys.rgb_to_hls(max(0.0, min(1.0, r)), max(0.0, min(1.0, g)), max(0.0, min(1.0, b)))
            if t == "lumMod":
                ll = ll * val
            elif t == "lumOff":
                ll = ll + val
            elif t == "lum":
                ll = val
            elif t == "satMod":
                ss = ss * val
            elif t == "satOff":
                ss = ss + val
            elif t == "sat":
                ss = val
            elif t == "hueMod":
                hh = (hh * val) % 1.0
            elif t == "hueOff":
                hh = (hh + int(raw) / 21600000.0) % 1.0
            elif t == "hue":
                hh = (int(raw) / 21600000.0) % 1.0
            r, g, b = colorsys.hls_to_rgb(hh % 1.0, max(0.0, min(1.0, ll)), max(0.0, min(1.0, ss)))
        elif t == "alpha" and val is not None:
            alpha = max(0.0, min(1.0, val))
        elif t == "alphaMod" and val is not None:
            alpha = max(0.0, min(1.0, alpha * val))
        elif t == "alphaOff" and val is not None:
            alpha = max(0.0, min(1.0, alpha + val))
        elif t == "gray":
            y = 0.2126 * r + 0.7152 * g + 0.0722 * b
            r = g = b = y
        elif t == "inv":
            r, g, b = 1.0 - r, 1.0 - g, 1.0 - b
    return (
        "".join(f"{max(0, min(255, round(ch * 255))):02X}" for ch in (r, g, b)),
        alpha,
    )


@dataclass(frozen=True)
class Palette:
    name: str
    mode: StyleMode
    primary: str
    accent: str
    highlight: str
    dark: str
    light: str
    stage_bg: str
    stage_bg_alt: str
    card_bg: str
    card_border: str
    text_main: str
    text_muted: str
    chart_series: tuple[str, ...]

    @property
    def is_dark_stage(self) -> bool:
        return hex_to_oklch(self.stage_bg)[0] < 0.45

    @property
    def hue_deg(self) -> float:
        return hex_to_oklch(self.primary)[2]


PALETTES: dict[str, Palette] = {
    # --- 6 Scientific / Academic Palettes ---
    "nsfc_navy": Palette(
        name="nsfc_navy",
        mode="scientific",
        primary="0F3D7A",
        accent="0284C7",
        highlight="D97706",
        dark="0F172A",
        light="FFFFFF",
        stage_bg="F8FAFC",
        stage_bg_alt="EEF4FB",
        card_bg="FFFFFF",
        card_border="CBD5E1",
        text_main="0F172A",
        text_muted="475569",
        chart_series=("0F3D7A", "0284C7", "D97706", "0D9488", "64748B"),
    ),
    "academic_emerald": Palette(
        name="academic_emerald",
        mode="scientific",
        primary="14532D",
        accent="0D9488",
        highlight="CA8A04",
        dark="0F2419",
        light="FFFFFF",
        stage_bg="F7FBF9",
        stage_bg_alt="EBF5EF",
        card_bg="FFFFFF",
        card_border="C6DDD1",
        text_main="0F2419",
        text_muted="3F5A4B",
        chart_series=("14532D", "0D9488", "CA8A04", "0284C7", "64748B"),
    ),
    "talent_crimson": Palette(
        name="talent_crimson",
        mode="scientific",
        primary="881337",
        accent="BE123C",
        highlight="B45309",
        dark="1F1218",
        light="FFFFFF",
        stage_bg="FBF8F9",
        stage_bg_alt="F6ECF0",
        card_bg="FFFFFF",
        card_border="E2CBD2",
        text_main="1F1218",
        text_muted="5C434B",
        chart_series=("881337", "BE123C", "B45309", "0F3D7A", "64748B"),
    ),
    "nature_slate": Palette(
        name="nature_slate",
        mode="scientific",
        primary="1E293B",
        accent="2563EB",
        highlight="0891B2",
        dark="0F172A",
        light="FFFFFF",
        stage_bg="F8FAFC",
        stage_bg_alt="EDF2F7",
        card_bg="FFFFFF",
        card_border="CBD5E1",
        text_main="0F172A",
        text_muted="475569",
        chart_series=("1E293B", "2563EB", "0891B2", "D97706", "64748B"),
    ),
    "biomed_teal": Palette(
        name="biomed_teal",
        mode="scientific",
        primary="0F4C5C",
        accent="0EA5E9",
        highlight="E11D48",
        dark="0C232B",
        light="FFFFFF",
        stage_bg="F6FAFB",
        stage_bg_alt="E8F4F8",
        card_bg="FFFFFF",
        card_border="C3DCE3",
        text_main="0C232B",
        text_muted="3E5C66",
        chart_series=("0F4C5C", "0EA5E9", "E11D48", "10B981", "64748B"),
    ),
    "quantum_indigo": Palette(
        name="quantum_indigo",
        mode="scientific",
        primary="312E81",
        accent="4F46E5",
        highlight="0284C7",
        dark="141333",
        light="FFFFFF",
        stage_bg="F8F9FE",
        stage_bg_alt="EEF0FC",
        card_bg="FFFFFF",
        card_border="D2D5F0",
        text_main="141333",
        text_muted="4B4E73",
        chart_series=("312E81", "4F46E5", "0284C7", "D97706", "64748B"),
    ),
    # --- 6 Flagship 3D / Commercial Roadshow Palettes ---
    "neon_blue": Palette(
        name="neon_blue",
        mode="flagship_3d",
        primary="0B4F8A",
        accent="00D4FF",
        highlight="38BDF8",
        dark="040E24",
        light="F8FAFC",
        stage_bg="061229",
        stage_bg_alt="0B2044",
        card_bg="0D2142",
        card_border="1E4C8A",
        text_main="F1F5F9",
        text_muted="94A3B8",
        chart_series=("00D4FF", "34D399", "F59E0B", "A78BFA", "38BDF8"),
    ),
    "emerald_cyber": Palette(
        name="emerald_cyber",
        mode="flagship_3d",
        primary="125E46",
        accent="34D399",
        highlight="FBBF24",
        dark="051410",
        light="F8FAFC",
        stage_bg="071C17",
        stage_bg_alt="0C2D24",
        card_bg="0D2E25",
        card_border="1F6B54",
        text_main="ECFDF5",
        text_muted="9EC7B9",
        chart_series=("34D399", "10B981", "FBBF24", "38BDF8", "94A3B8"),
    ),
    "black_gold": Palette(
        name="black_gold",
        mode="flagship_3d",
        primary="272B38",
        accent="F59E0B",
        highlight="FDE68A",
        dark="0A0C10",
        light="FAF8F2",
        stage_bg="0F1117",
        stage_bg_alt="1B1F2B",
        card_bg="181C26",
        card_border="6B4E16",
        text_main="F8FAFC",
        text_muted="CBD5E1",
        chart_series=("F59E0B", "FBBF24", "38BDF8", "34D399", "94A3B8"),
    ),
    "cyan_biotech": Palette(
        name="cyan_biotech",
        mode="flagship_3d",
        primary="0E7490",
        accent="22D3EE",
        highlight="34D399",
        dark="04141B",
        light="F4FCFE",
        stage_bg="051B24",
        stage_bg_alt="0A2A37",
        card_bg="0B2B38",
        card_border="18627A",
        text_main="ECFEFF",
        text_muted="A5CBD6",
        chart_series=("22D3EE", "34D399", "38BDF8", "FBBF24", "94A3B8"),
    ),
    "violet_cyber": Palette(
        name="violet_cyber",
        mode="flagship_3d",
        primary="4C1D95",
        accent="A78BFA",
        highlight="22D3EE",
        dark="090717",
        light="F8F7FF",
        stage_bg="0D0B21",
        stage_bg_alt="171238",
        card_bg="171336",
        card_border="5B34B0",
        text_main="F5F3FF",
        text_muted="B9B2D8",
        chart_series=("A78BFA", "22D3EE", "F472B6", "FBBF24", "94A3B8"),
    ),
    "cobalt_executive": Palette(
        name="cobalt_executive",
        mode="flagship_3d",
        primary="1D4ED8",
        accent="0EA5E9",
        highlight="F59E0B",
        dark="0F172A",
        light="FFFFFF",
        stage_bg="F4F7FC",
        stage_bg_alt="E6EEF9",
        card_bg="FFFFFF",
        card_border="C7D8F2",
        text_main="0F172A",
        text_muted="475569",
        chart_series=("1D4ED8", "0EA5E9", "F59E0B", "10B981", "64748B"),
    ),
}


def get_palette(name: str | None = None, mode: StyleMode = "scientific") -> Palette:
    if name:
        key = name.strip().lower().replace("-", "_")
        if key in PALETTES:
            return PALETTES[key]
        if re.fullmatch(r"#?[0-9A-Fa-f]{6}", key):
            return derive_custom_palette(key, mode=mode)
    return PALETTES["nsfc_navy"] if mode == "scientific" else PALETTES["neon_blue"]


def derive_custom_palette(primary_hex: str, mode: StyleMode = "scientific", accent_hex: str | None = None) -> Palette:
    pri = clamp_hex(primary_hex, "0F3D7A")
    _, c_p, h_p = hex_to_oklch(pri)
    acc = clamp_hex(accent_hex, oklch_to_hex(0.66 if mode == "flagship_3d" else 0.56, max(0.14, c_p), (h_p + 28) % 360.0))
    if mode == "flagship_3d":
        stage = oklch_to_hex(0.16, min(0.055, c_p * 0.45), h_p)
        stage_alt = oklch_to_hex(0.22, min(0.075, c_p * 0.55), h_p)
        card = oklch_to_hex(0.24, min(0.070, c_p * 0.50), h_p)
        border = oklch_to_hex(0.45, min(0.11, c_p * 0.70), h_p)
        return Palette(
            name=f"custom_3d_{pri.lower()}",
            mode="flagship_3d",
            primary=pri,
            accent=acc,
            highlight=oklch_to_hex(0.78, 0.15, (h_p + 140) % 360.0),
            dark=oklch_to_hex(0.12, 0.04, h_p),
            light="F8FAFC",
            stage_bg=stage,
            stage_bg_alt=stage_alt,
            card_bg=card,
            card_border=border,
            text_main="F1F5F9",
            text_muted="94A3B8",
            chart_series=(acc, pri, oklch_to_hex(0.75, 0.14, (h_p + 145) % 360.0), "F59E0B", "94A3B8"),
        )
    stage = oklch_to_hex(0.985, 0.008, h_p)
    stage_alt = oklch_to_hex(0.955, 0.018, h_p)
    return Palette(
        name=f"custom_sci_{pri.lower()}",
        mode="scientific",
        primary=pri,
        accent=acc,
        highlight="D97706",
        dark="0F172A",
        light="FFFFFF",
        stage_bg=stage,
        stage_bg_alt=stage_alt,
        card_bg="FFFFFF",
        card_border="CBD5E1",
        text_main="0F172A",
        text_muted="475569",
        chart_series=(pri, acc, "D97706", "0D9488", "64748B"),
    )


def recolor_motif_xml(root: ET._Element, palette: Palette) -> ET._Element:
    """Recolor a tokenized or sRGB-materialized Craft Motif subtree to ``palette``."""
    pri_l, pri_c, pri_h = hex_to_oklch(palette.primary)
    acc_l, acc_c, acc_h = hex_to_oklch(palette.accent)
    is_dark = palette.is_dark_stage

    for srgb in root.findall(".//a:srgbClr", NS):
        val = clamp_hex(srgb.get("val", ""))
        token = srgb.get("data-token")
        if token in ("surface", "border", "primary", "accent", "text_main", "text_muted", "light"):
            for ch in list(srgb):
                if local(ch) != "alpha":
                    srgb.remove(ch)
            if token == "surface":
                par = srgb.getparent()
                if par is not None and local(par) == "gs":
                    pos_raw = par.get("pos", "0")
                    pos_i = int(pos_raw) if pos_raw.isdigit() else 0
                    srgb.set("val", mix_hex(palette.card_bg, palette.stage_bg_alt, 0.55) if pos_i >= 50000 else palette.card_bg)
                else:
                    srgb.set("val", palette.card_bg)
            elif token == "border":
                srgb.set("val", palette.card_border)
            elif token == "primary":
                srgb.set("val", palette.primary)
            elif token == "accent":
                srgb.set("val", palette.accent)
            elif token == "text_main":
                srgb.set("val", palette.text_main)
            elif token == "text_muted":
                srgb.set("val", palette.text_muted)
            elif token == "light":
                srgb.set("val", best_text_on(palette.primary, light_hex=palette.light, dark_hex=palette.dark))
            continue

        # Fallback perceptual hue mapping for untokenized explicit sRGB values
        l, c, h = hex_to_oklch(val)
        if c < 0.035:
            # Neutral surface/text: adapt to stage polarity when extreme
            parent_tag = local(srgb.getparent()) if srgb.getparent() is not None else ""
            if is_dark and l > 0.85 and parent_tag in ("solidFill", "gs"):
                anc_tags = {local(a) for a in srgb.iterancestors()}
                if "rPr" not in anc_tags and "defRPr" not in anc_tags:
                    srgb.set("val", palette.card_bg)
            elif not is_dark and l < 0.28 and parent_tag in ("solidFill", "gs"):
                anc_tags = {local(a) for a in srgb.iterancestors()}
                if "rPr" not in anc_tags and "defRPr" not in anc_tags:
                    srgb.set("val", palette.primary)
            continue
        # Chromatic shift toward palette primary/accent hue while preserving relative lightness
        use_accent = abs(((h - acc_h + 180) % 360) - 180) < 42
        target_h = acc_h if use_accent else pri_h
        target_c = max(0.04, min(0.24, (acc_c if use_accent else pri_c) * (0.75 + 0.35 * min(1.0, c / 0.16))))
        srgb.set("val", oklch_to_hex(l, target_c, target_h))
    return root


def enforce_text_contrast(sp_el: ET._Element, backdrop_hex: str, palette: Palette, min_ratio: float = 4.5) -> int:
    """Adjust text run srgbClr lightness if WCAG contrast against ``backdrop_hex`` is below threshold."""
    changes = 0
    bg = clamp_hex(backdrop_hex, palette.stage_bg)
    tx = sp_el.find("p:txBody", NS)
    if tx is None:
        return 0
    for rpr in list(tx.findall(".//a:r/a:rPr", NS)) + list(tx.findall(".//a:pPr/a:defRPr", NS)):
        sz_raw = rpr.get("sz", "1400")
        sz_pt = int(sz_raw) / 100.0 if sz_raw.isdigit() else 14.0
        target_ratio = 3.0 if (sz_pt >= 18.0 or (sz_pt >= 14.0 and rpr.get("b") == "1")) else min_ratio
        srgb = rpr.find("a:solidFill/a:srgbClr", NS)
        if srgb is None:
            gf_stops = rpr.findall("a:gradFill/a:gsLst/a:gs/a:srgbClr", NS)
            if gf_stops:
                eff_list = [apply_color_transforms(clamp_hex(el.get("val", ""), palette.text_main), list(el)) for el in gf_stops]
                avg_r = round(sum(int(h[0:2], 16) for h, _ in eff_list) / len(eff_list))
                avg_g = round(sum(int(h[2:4], 16) for h, _ in eff_list) / len(eff_list))
                avg_b = round(sum(int(h[4:6], 16) for h, _ in eff_list) / len(eff_list))
                avg_hex = f"{avg_r:02X}{avg_g:02X}{avg_b:02X}"
                if wcag_contrast(avg_hex, bg) >= min(target_ratio, 3.0):
                    continue
                gf_node = rpr.find("a:gradFill", NS)
                if gf_node is not None:
                    rpr.remove(gf_node)
                sf_new = ET.SubElement(rpr, "{" + NS["a"] + "}solidFill")
                ET.SubElement(sf_new, "{" + NS["a"] + "}srgbClr", val=best_text_on(bg, light_hex=palette.light, dark_hex=palette.dark))
                changes += 1
            continue
        cur_hex = clamp_hex(srgb.get("val", ""), palette.text_main)
        eff_hex, alpha = apply_color_transforms(cur_hex, list(srgb))
        if alpha < 0.85:
            eff_hex = composite_over_hex(eff_hex, bg, alpha)
        if wcag_contrast(eff_hex, bg) >= target_ratio:
            continue
        cand = best_text_on(bg, light_hex=palette.light, dark_hex=palette.dark)
        srgb.set("val", cand)
        for tr in list(srgb):
            if local(tr) not in ("alpha",):
                srgb.remove(tr)
        changes += 1
    return changes

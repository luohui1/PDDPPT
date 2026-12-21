"""Perceptual OKLCH design system, WCAG 2.1 contrast guards, and curated multi-world palettes."""
from __future__ import annotations

import colorsys
from dataclasses import dataclass
import math
from pathlib import Path
import re
from typing import Any, Literal, Sequence
import zipfile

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


def _hex_to_oklab(hex_val: str) -> tuple[float, float, float]:
    """Convert 6-char hex sRGB into Björn Ottosson OKLab (L in [0..1], a, b)."""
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
    return (max(0.0, min(1.0, L)), a, b_val)


def hex_to_oklch(hex_val: str) -> tuple[float, float, float]:
    """Convert 6-char hex sRGB into Björn Ottosson OKLCH (L in [0..1], C >= 0, H in [0..360))."""
    L, a, b_val = _hex_to_oklab(hex_val)
    C = math.hypot(a, b_val)
    H = (math.degrees(math.atan2(b_val, a)) + 360.0) % 360.0
    return (L, C, H)


def oklab_distance(hex_a: str, hex_b: str) -> float:
    """Compute perceptual Euclidean distance in Björn Ottosson OKLab color space."""
    la, aa, ba = _hex_to_oklab(hex_a)
    lb, ab, bb = _hex_to_oklab(hex_b)
    return math.sqrt((la - lb) ** 2 + (aa - ab) ** 2 + (ba - bb) ** 2)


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


_LIGHT_BG_DISTINCT_POOL: tuple[str, ...] = (
    "1D4ED8",
    "D97706",
    "059669",
    "DC2626",
    "7C3AED",
    "0284C7",
    "DB2777",
    "1E293B",
    "65A30D",
    "EA580C",
    "0F766E",
    "4F46E5",
)

_DARK_BG_DISTINCT_POOL: tuple[str, ...] = (
    "38BDF8",
    "F59E0B",
    "34D399",
    "FB7185",
    "A78BFA",
    "22D3EE",
    "FBBF24",
    "F472B6",
    "60A5FA",
    "2DD4BF",
    "FB923C",
    "CBD5E1",
)


def _tune_series_contrast(hex_val: str, bg_hex: str, min_ratio: float = 2.45) -> str:
    """Adjust OKLCH lightness minimally so a series color clears ``min_ratio`` against ``bg_hex``."""
    c = clamp_hex(hex_val)
    if wcag_contrast(c, bg_hex) >= min_ratio:
        return c
    l_orig, chroma, hue = hex_to_oklch(c)
    is_dark_bg = hex_to_oklch(bg_hex)[0] < 0.50
    best = c
    best_ratio = wcag_contrast(c, bg_hex)
    steps = (
        [l_orig + d * 0.04 for d in range(1, 20)]
        if is_dark_bg
        else [l_orig - d * 0.04 for d in range(1, 20)]
    )
    for l_cand in steps:
        l_clamped = max(0.18, min(0.92, l_cand))
        hx = oklch_to_hex(l_clamped, max(0.05, chroma), hue)
        ratio = wcag_contrast(hx, bg_hex)
        if ratio > best_ratio:
            best = hx
            best_ratio = ratio
        if ratio >= min_ratio:
            return hx
    return best


def ensure_distinct_chart_series(
    colors: Sequence[str],
    bg_hex: str,
    count: int = 6,
) -> tuple[str, ...]:
    """Return ``count`` series hexes with WCAG contrast >= 2.4 against ``bg_hex`` and OKLab distance >= 0.12."""
    if count <= 0:
        return ()
    bg = clamp_hex(bg_hex, "FFFFFF")
    is_dark_bg = hex_to_oklch(bg)[0] < 0.50
    min_dist = 0.12
    min_ratio = 2.4

    raw_pool = [clamp_hex(c) for c in colors if str(c).strip().lstrip("#")]
    fallback_pool = list(_DARK_BG_DISTINCT_POOL if is_dark_bg else _LIGHT_BG_DISTINCT_POOL)

    selected: list[str] = []
    for raw_c in raw_pool + fallback_pool:
        cand = _tune_series_contrast(raw_c, bg, min_ratio=2.45)
        if wcag_contrast(cand, bg) < min_ratio:
            continue
        if all(oklab_distance(cand, prev) >= min_dist for prev in selected):
            selected.append(cand)
            if len(selected) >= count:
                return tuple(selected[:count])

    # Synthesize extra maximally separated OKLCH candidates if count exceeds curated pools
    while len(selected) < count:
        best_cand: str | None = None
        best_min_d = -1.0
        target_l = 0.76 if is_dark_bg else 0.48
        for h_deg in range(0, 360, 15):
            for l_off in (0.0, 0.10, -0.10, 0.18, -0.18):
                cand = oklch_to_hex(max(0.24, min(0.88, target_l + l_off)), 0.14, float(h_deg))
                if wcag_contrast(cand, bg) < min_ratio:
                    continue
                md = min((oklab_distance(cand, prev) for prev in selected), default=1.0)
                if md > best_min_d:
                    best_min_d = md
                    best_cand = cand
        if best_cand is None:
            break
        selected.append(best_cand)
    return tuple(selected[:count])


def harmonious_text_color_on(
    fill_hex: str,
    palette: Palette | None = None,
    *,
    min_ratio: float = 4.5,
) -> str:
    """Choose crisp ink on ``fill_hex`` avoiding red-green or neon-on-pastel chromatic clashes."""
    bg = clamp_hex(fill_hex)
    l_bg, a_bg, b_bg = _hex_to_oklab(bg)
    c_bg = math.hypot(a_bg, b_bg)
    h_bg = (math.degrees(math.atan2(b_bg, a_bg)) + 360.0) % 360.0

    slate_ink = "0F172A"
    white_ink = "FFFFFF"
    c_slate = wcag_contrast(slate_ink, bg)
    c_white = wcag_contrast(white_ink, bg)
    best_neutral = slate_ink if c_slate >= c_white else white_ink

    if palette is None:
        return best_neutral

    # On noticeably tinted or saturated fills (e.g. mint pastel, coral, cyan), select crisp neutral ink
    # directly to prevent red-on-mint or neon-on-pastel vibrancy fatigue.
    if c_bg >= 0.045:
        return best_neutral

    candidates: list[str] = [palette.text_main, palette.dark, palette.light, slate_ink, white_ink]
    best_pick = best_neutral
    best_score = -1e9
    for raw_fg in candidates:
        fg = clamp_hex(raw_fg)
        ratio = wcag_contrast(fg, bg)
        if ratio < min_ratio:
            continue
        l_fg, a_fg, b_fg = _hex_to_oklab(fg)
        c_fg = math.hypot(a_fg, b_fg)
        h_fg = (math.degrees(math.atan2(b_fg, a_fg)) + 360.0) % 360.0

        # Vibrancy / opponent-hue fatigue penalty
        fatigue = 0.0
        if c_bg >= 0.025 and c_fg >= 0.045:
            dh = abs(((h_fg - h_bg + 180.0) % 360.0) - 180.0)
            if dh >= 75.0:
                fatigue += (c_bg * c_fg * 240.0) * (dh / 180.0)
            if a_bg * a_fg < 0 and abs(a_bg - a_fg) >= 0.06:
                fatigue += 8.0
            if l_bg >= 0.65 and c_fg >= 0.075:
                fatigue += 10.0
        elif c_fg >= 0.075 and l_bg >= 0.72:
            fatigue += 6.0

        if fatigue > 0.8:
            continue
        score = ratio - (c_fg * 22.0) - fatigue
        if fg in (slate_ink, white_ink):
            score += 0.35
        if score > best_score:
            best_score = score
            best_pick = fg

    return best_pick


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
    # --- 6 Canonical Scientific / Academic Palettes ---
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
        chart_series=("0F3D7A", "0284C7", "D97706", "0D9488", "7C3AED", "DC2626"),
    ),
    "crimson_award": Palette(
        name="crimson_award",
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
        chart_series=("881337", "D97706", "0284C7", "059669", "7C3AED", "475569"),
    ),
    "teal_lab": Palette(
        name="teal_lab",
        mode="scientific",
        primary="0F5132",
        accent="0D9488",
        highlight="CA8A04",
        dark="0C241C",
        light="FFFFFF",
        stage_bg="F6FBF9",
        stage_bg_alt="E9F5F0",
        card_bg="FFFFFF",
        card_border="C3DFD4",
        text_main="0C241C",
        text_muted="3A5B50",
        chart_series=("0F5132", "0284C7", "D97706", "7C3AED", "DC2626", "1E293B"),
    ),
    "academic_purple": Palette(
        name="academic_purple",
        mode="scientific",
        primary="3B2378",
        accent="6D28D9",
        highlight="0284C7",
        dark="171130",
        light="FFFFFF",
        stage_bg="F9F8FE",
        stage_bg_alt="EFEFFB",
        card_bg="FFFFFF",
        card_border="D4CEF0",
        text_main="171130",
        text_muted="4E4670",
        chart_series=("4338CA", "0284C7", "D97706", "059669", "DB2777", "475569"),
    ),
    "warm_academic": Palette(
        name="warm_academic",
        mode="scientific",
        primary="9A3412",
        accent="D97706",
        highlight="0F766E",
        dark="23140B",
        light="FFFFFF",
        stage_bg="FCF9F5",
        stage_bg_alt="F7EFE4",
        card_bg="FFFFFF",
        card_border="E6D3BF",
        text_main="23140B",
        text_muted="664B38",
        chart_series=("9A3412", "D97706", "0F766E", "1D4ED8", "BE185D", "334155"),
    ),
    "slate_minimal": Palette(
        name="slate_minimal",
        mode="scientific",
        primary="1E293B",
        accent="475569",
        highlight="B45309",
        dark="0F172A",
        light="FFFFFF",
        stage_bg="F8FAFC",
        stage_bg_alt="EDF2F7",
        card_bg="FFFFFF",
        card_border="CBD5E1",
        text_main="0F172A",
        text_muted="475569",
        chart_series=("1E293B", "0284C7", "D97706", "059669", "DC2626", "7C3AED"),
    ),
    # --- Backward-Compatible Scientific Palette Entries ---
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
        chart_series=("14532D", "0284C7", "D97706", "7C3AED", "DC2626", "1E293B"),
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
        chart_series=("881337", "D97706", "0284C7", "059669", "7C3AED", "475569"),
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
        chart_series=("1E293B", "2563EB", "D97706", "059669", "DC2626", "7C3AED"),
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
        chart_series=("0F4C5C", "0284C7", "E11D48", "059669", "D97706", "7C3AED"),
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
        chart_series=("312E81", "0284C7", "D97706", "059669", "DB2777", "475569"),
    ),
    # --- 9 Flagship 3D / Commercial / SaaS / Consumer Palettes ---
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
        chart_series=("00D4FF", "F59E0B", "34D399", "FB7185", "A78BFA", "CBD5E1"),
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
        chart_series=("34D399", "FBBF24", "38BDF8", "FB7185", "A78BFA", "CBD5E1"),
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
        chart_series=("F59E0B", "38BDF8", "34D399", "FB7185", "A78BFA", "E2E8F0"),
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
        chart_series=("22D3EE", "34D399", "FBBF24", "FB7185", "A78BFA", "CBD5E1"),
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
        chart_series=("A78BFA", "22D3EE", "F472B6", "FBBF24", "34D399", "CBD5E1"),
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
        chart_series=("1D4ED8", "0284C7", "D97706", "059669", "DC2626", "7C3AED"),
    ),
    "cobalt_light": Palette(
        name="cobalt_light",
        mode="flagship_3d",
        primary="1D4ED8",
        accent="0284C7",
        highlight="D97706",
        dark="0F172A",
        light="FFFFFF",
        stage_bg="FFFFFF",
        stage_bg_alt="F1F5F9",
        card_bg="FFFFFF",
        card_border="CBD5E1",
        text_main="0F172A",
        text_muted="475569",
        chart_series=("1D4ED8", "0284C7", "D97706", "059669", "DC2626", "7C3AED"),
    ),
    "emerald_fresh": Palette(
        name="emerald_fresh",
        mode="flagship_3d",
        primary="059669",
        accent="0D9488",
        highlight="EA580C",
        dark="0F241D",
        light="FFFFFF",
        stage_bg="F7FAF8",
        stage_bg_alt="EDF7F1",
        card_bg="FFFFFF",
        card_border="C6E3D3",
        text_main="0F241D",
        text_muted="3A5B50",
        chart_series=("059669", "0284C7", "EA580C", "7C3AED", "DB2777", "0F241D"),
    ),
    "warm_consumer": Palette(
        name="warm_consumer",
        mode="flagship_3d",
        primary="D95D39",
        accent="2A7B76",
        highlight="D97706",
        dark="1C1917",
        light="FFFFFF",
        stage_bg="FAF7F2",
        stage_bg_alt="F3ECE1",
        card_bg="FFFFFF",
        card_border="E6D8C7",
        text_main="1C1917",
        text_muted="57534E",
        chart_series=("D95D39", "2A7B76", "1D4ED8", "65A30D", "9333EA", "1C1917"),
    ),
    # --- 10 Researched BigTech Keynote & Modern SaaS Palettes (v0.6) ---
    "apple_keynote_obsidian": Palette(
        name="apple_keynote_obsidian",
        mode="flagship_3d",
        primary="3B82F6",
        accent="7AB4FF",
        highlight="2ECBF5",
        dark="050912",
        light="F5F5F7",
        stage_bg="090F1B",
        stage_bg_alt="121A2A",
        card_bg="162032",
        card_border="29374D",
        text_main="F5F5F7",
        text_muted="A0ABC0",
        chart_series=("2D77DF", "576476", "8993A1", "B7BEC7", "E8EBF1", "2ECBF5"),
    ),
    "apple_titanium_slate": Palette(
        name="apple_titanium_slate",
        mode="flagship_3d",
        primary="A8ADB8",
        accent="6D8DB8",
        highlight="D1A158",
        dark="0A0A0C",
        light="F5F5F7",
        stage_bg="111113",
        stage_bg_alt="1A1A1D",
        card_bg="1F1F23",
        card_border="34343A",
        text_main="F5F5F7",
        text_muted="A1A1AA",
        chart_series=("417CC2", "616368", "909297", "BBBEC2", "E9EBEF", "D1A158"),
    ),
    "linear_obsidian_indigo": Palette(
        name="linear_obsidian_indigo",
        mode="flagship_3d",
        primary="6572DC",
        accent="8C96FF",
        highlight="4AC3FF",
        dark="050608",
        light="F7F8FA",
        stage_bg="08090C",
        stage_bg_alt="101219",
        card_bg="14161F",
        card_border="262A38",
        text_main="F7F8FA",
        text_muted="9CA3B4",
        chart_series=("6572DC", "5A606F", "8C92A0", "B9BEC8", "E5E8EF", "4AC3FF"),
    ),
    "vercel_geist_carbon": Palette(
        name="vercel_geist_carbon",
        mode="flagship_3d",
        primary="D4D4D8",
        accent="60A5FA",
        highlight="3291FF",
        dark="050507",
        light="EDEDED",
        stage_bg="09090B",
        stage_bg_alt="121216",
        card_bg="16161B",
        card_border="2B2B33",
        text_main="EDEDED",
        text_muted="A1A1AA",
        chart_series=("E6E8EA", "B9BBBE", "8A8C90", "5E6164", "3A61B8", "3291FF"),
    ),
    "medtech_ice_cyan_void": Palette(
        name="medtech_ice_cyan_void",
        mode="flagship_3d",
        primary="2CA8E8",
        accent="74C7F0",
        highlight="22D3EE",
        dark="05090E",
        light="F0F6FA",
        stage_bg="090E14",
        stage_bg_alt="101822",
        card_bg="151F2B",
        card_border="26374A",
        text_main="F0F6FA",
        text_muted="96AABF",
        chart_series=("008AC6", "566670", "8998A1", "B8C3C9", "E6ECEF", "22D3EE"),
    ),
    "supabase_infra_graphite": Palette(
        name="supabase_infra_graphite",
        mode="flagship_3d",
        primary="2BB67D",
        accent="70C9A4",
        highlight="3ECF8E",
        dark="060908",
        light="F2F7F5",
        stage_bg="0A0E0D",
        stage_bg_alt="111816",
        card_bg="161F1C",
        card_border="273631",
        text_main="F2F7F5",
        text_muted="99ADA5",
        chart_series=("049182", "596763", "8C9995", "B9C4C0", "E6EDEB", "3ECF8E"),
    ),
    "stripe_indigo_light": Palette(
        name="stripe_indigo_light",
        mode="flagship_3d",
        primary="0A2540",
        accent="2E5894",
        highlight="635BFF",
        dark="0A2540",
        light="FFFFFF",
        stage_bg="F6F9FC",
        stage_bg_alt="ECF2F9",
        card_bg="FFFFFF",
        card_border="D5E0EC",
        text_main="0A2540",
        text_muted="425466",
        chart_series=("0A2540", "005798", "3A434E", "636D77", "8F9AA4", "635BFF"),
    ),
    "figma_config_product": Palette(
        name="figma_config_product",
        mode="flagship_3d",
        primary="1B4D89",
        accent="3B82F6",
        highlight="006EE0",
        dark="1E1E22",
        light="FFFFFF",
        stage_bg="F7F8FA",
        stage_bg_alt="EEF1F6",
        card_bg="FFFFFF",
        card_border="DCE1E8",
        text_main="1E1E22",
        text_muted="525660",
        chart_series=("005087", "12161B", "363B42", "61676E", "90969E", "006EE0"),
    ),
    "yc_pitch_editorial": Palette(
        name="yc_pitch_editorial",
        mode="flagship_3d",
        primary="2C2A27",
        accent="6E685F",
        highlight="BE4E26",
        dark="141413",
        light="FFFFFF",
        stage_bg="FAF9F5",
        stage_bg_alt="F1EDE5",
        card_bg="FFFFFF",
        card_border="DDD7CC",
        text_main="141413",
        text_muted="57524B",
        chart_series=("1D1B18", "403932", "777068", "A19A91", "764B00", "BE4E26"),
    ),
    "coinbase_enterprise_light": Palette(
        name="coinbase_enterprise_light",
        mode="flagship_3d",
        primary="0F3B82",
        accent="2563EB",
        highlight="0052FF",
        dark="0B1324",
        light="FFFFFF",
        stage_bg="F5F7FB",
        stage_bg_alt="E9EEF7",
        card_bg="FFFFFF",
        card_border="CFD9E8",
        text_main="0B1324",
        text_muted="475569",
        chart_series=("0F3B82", "11161E", "49505A", "6E757F", "949CA7", "0052FF"),
    ),
    # --- 8 Researched Management Consulting & Financial Dataviz Palettes (v0.6) ---
    "mckinsey_electric_navy": Palette(
        name="mckinsey_electric_navy",
        mode="flagship_3d",
        primary="051C2C",
        accent="2251FF",
        highlight="C8640A",
        dark="051C2C",
        light="FFFFFF",
        stage_bg="F8FAFC",
        stage_bg_alt="EDF3FA",
        card_bg="FFFFFF",
        card_border="D1DBE6",
        text_main="051C2C",
        text_muted="4A5A6A",
        chart_series=("2251FF", "051C2C", "C8640A", "0087C7", "536578", "8695A4"),
    ),
    "mckinsey_classic_heritage": Palette(
        name="mckinsey_classic_heritage",
        mode="flagship_3d",
        primary="002F6C",
        accent="0065BD",
        highlight="B84A14",
        dark="111827",
        light="FFFFFF",
        stage_bg="FFFFFF",
        stage_bg_alt="F1F5FA",
        card_bg="FFFFFF",
        card_border="CCD7E4",
        text_main="111827",
        text_muted="4B5563",
        chart_series=("0065BD", "002F6C", "B84A14", "0099D8", "4D5D6E", "8D9AA6"),
    ),
    "bcg_forest_jade": Palette(
        name="bcg_forest_jade",
        mode="flagship_3d",
        primary="144622",
        accent="197A56",
        highlight="C4700C",
        dark="132219",
        light="FFFFFF",
        stage_bg="F7FAF8",
        stage_bg_alt="EBF4EE",
        card_bg="FFFFFF",
        card_border="C8DDD0",
        text_main="132219",
        text_muted="43594B",
        chart_series=("197A56", "144622", "C4700C", "29A874", "485866", "86959C"),
    ),
    "bain_executive_crimson": Palette(
        name="bain_executive_crimson",
        mode="flagship_3d",
        primary="1F242D",
        accent="CC0000",
        highlight="CC0000",
        dark="191B1F",
        light="FFFFFF",
        stage_bg="FAFAFB",
        stage_bg_alt="F2F3F5",
        card_bg="FFFFFF",
        card_border="D4D7DD",
        text_main="191B1F",
        text_muted="525866",
        chart_series=("2D4F7C", "CC0000", "1F242D", "007EB0", "B66C00", "8C939B"),
    ),
    "ft_warm_parchment": Palette(
        name="ft_warm_parchment",
        mode="flagship_3d",
        primary="0F5499",
        accent="990F3D",
        highlight="990F3D",
        dark="262A33",
        light="FFFFFF",
        stage_bg="FFF1E5",
        stage_bg_alt="F2DFCE",
        card_bg="FFF9F3",
        card_border="DFCBB9",
        text_main="262A33",
        text_muted="59524C",
        chart_series=("0F5499", "990F3D", "0D7680", "C45D16", "00994D", "8E847A"),
    ),
    "economist_cobalt_coral": Palette(
        name="economist_cobalt_coral",
        mode="flagship_3d",
        primary="006BA2",
        accent="E3120B",
        highlight="E3120B",
        dark="1A1E24",
        light="FFFFFF",
        stage_bg="F6F6F2",
        stage_bg_alt="E9EDF0",
        card_bg="FFFFFF",
        card_border="CFD7DE",
        text_main="1A1E24",
        text_muted="4F5B66",
        chart_series=("006BA2", "E3120B", "219EB5", "C28B12", "825172", "32464E"),
    ),
    "goldman_ice_navy": Palette(
        name="goldman_ice_navy",
        mode="flagship_3d",
        primary="00355F",
        accent="3A70B3",
        highlight="B37714",
        dark="1E2229",
        light="FFFFFF",
        stage_bg="F8FAFC",
        stage_bg_alt="ECF2F8",
        card_bg="FFFFFF",
        card_border="CAD8E6",
        text_main="1E2229",
        text_muted="535863",
        chart_series=("3A70B3", "00355F", "B37714", "7399C6", "4C545A", "0D8D82"),
    ),
    "bloomberg_dark_terminal": Palette(
        name="bloomberg_dark_terminal",
        mode="flagship_3d",
        primary="FB8B1E",
        accent="3B82F6",
        highlight="4AF6C3",
        dark="06080D",
        light="F3F6FA",
        stage_bg="0B0E14",
        stage_bg_alt="121722",
        card_bg="141923",
        card_border="2A3446",
        text_main="F3F6FA",
        text_muted="9AA6B8",
        chart_series=("FB8B1E", "3B82F6", "4AF6C3", "FF524D", "F5C428", "8C9BB0"),
    ),
    # --- 10 Researched Scientific & Academic Journal Palettes (v0.6) ---
    "nature_prussian_slate": Palette(
        name="nature_prussian_slate",
        mode="scientific",
        primary="1E3A6D",
        accent="008270",
        highlight="C2472E",
        dark="0F172A",
        light="FFFFFF",
        stage_bg="F8FAFC",
        stage_bg_alt="EEF3F8",
        card_bg="FFFFFF",
        card_border="CBD5E1",
        text_main="0F172A",
        text_muted="475569",
        chart_series=("1E3A6D", "359CBA", "D1552C", "007769", "754C32", "7C67A1"),
    ),
    "lancet_navy_rose": Palette(
        name="lancet_navy_rose",
        mode="scientific",
        primary="0D3B6E",
        accent="A33B52",
        highlight="007B91",
        dark="111827",
        light="FFFFFF",
        stage_bg="F8F9FB",
        stage_bg_alt="EDF1F6",
        card_bg="FFFFFF",
        card_border="CED5E0",
        text_main="111827",
        text_muted="4B5563",
        chart_series=("0D3B6E", "259AB3", "95031D", "C68420", "6D4B8C", "347A4C"),
    ),
    "science_oxford_ochre": Palette(
        name="science_oxford_ochre",
        mode="scientific",
        primary="143463",
        accent="A66212",
        highlight="007B79",
        dark="111927",
        light="FFFFFF",
        stage_bg="F9FAFB",
        stage_bg_alt="EEF2F7",
        card_bg="FFFFFF",
        card_border="D1D5DB",
        text_main="111927",
        text_muted="4A5568",
        chart_series=("143463", "C68218", "00656E", "A11B14", "7B5299", "5A9056"),
    ),
    "nejm_crimson_warmgray": Palette(
        name="nejm_crimson_warmgray",
        mode="scientific",
        primary="8C1D24",
        accent="185A8C",
        highlight="AA5B10",
        dark="2E2D29",
        light="FFFFFF",
        stage_bg="FAF9F6",
        stage_bg_alt="F2EFEA",
        card_bg="FFFFFF",
        card_border="DCD8D0",
        text_main="2E2D29",
        text_muted="5C5852",
        chart_series=("8C1D24", "245789", "C47D18", "1E784B", "8B69AA", "4D99B0"),
    ),
    "cell_bioteal_sage": Palette(
        name="cell_bioteal_sage",
        mode="scientific",
        primary="144C4E",
        accent="3C7D68",
        highlight="B04648",
        dark="132422",
        light="FFFFFF",
        stage_bg="F7FAF9",
        stage_bg_alt="EBF2F0",
        card_bg="FFFFFF",
        card_border="C9DBD5",
        text_main="132422",
        text_muted="455E5A",
        chart_series=("144C4E", "50896F", "4791D2", "AC413B", "C47F24", "6B558E"),
    ),
    "academic_royal_plum": Palette(
        name="academic_royal_plum",
        mode="scientific",
        primary="4D195E",
        accent="2E4A7D",
        highlight="A85D19",
        dark="171726",
        light="FFFFFF",
        stage_bg="F8F8FB",
        stage_bg_alt="EEEFF6",
        card_bg="FFFFFF",
        card_border="D1D4E0",
        text_main="171726",
        text_muted="4E4F63",
        chart_series=("4D195E", "24568F", "37A480", "C4791C", "B24654", "6C7997"),
    ),
    "eth_minimalist_ink_ice": Palette(
        name="eth_minimalist_ink_ice",
        mode="scientific",
        primary="1E3246",
        accent="215CAF",
        highlight="9C5B12",
        dark="141D26",
        light="FFFFFF",
        stage_bg="F7F9FB",
        stage_bg_alt="ECF1F6",
        card_bg="FFFFFF",
        card_border="CFD8E3",
        text_main="141D26",
        text_muted="4D5B6B",
        chart_series=("1E3246", "215CAF", "0095A4", "B7352D", "BD861A", "506932"),
    ),
    "okabe_ito_universal": Palette(
        name="okabe_ito_universal",
        mode="scientific",
        primary="16406B",
        accent="0072B2",
        highlight="B84700",
        dark="111827",
        light="FFFFFF",
        stage_bg="F8FAFC",
        stage_bg_alt="EFF3F7",
        card_bg="FFFFFF",
        card_border="CBD5E1",
        text_main="111827",
        text_muted="475569",
        chart_series=("16406B", "C78500", "3898CC", "0E7F4A", "B84700", "9B5186"),
    ),
    "paul_tol_muted_editorial": Palette(
        name="paul_tol_muted_editorial",
        mode="scientific",
        primary="263868",
        accent="2E7D6F",
        highlight="942A5B",
        dark="1C1E21",
        light="FFFFFF",
        stage_bg="FAFAF8",
        stage_bg_alt="F1F1EC",
        card_bg="FFFFFF",
        card_border="D5D5CE",
        text_main="1C1E21",
        text_muted="52565C",
        chart_series=("2A2473", "359892", "B4850E", "8A2053", "18723C", "B95B68"),
    ),
    "mit_jama_graphite_cardinal": Palette(
        name="mit_jama_graphite_cardinal",
        mode="scientific",
        primary="2B363B",
        accent="9E2235",
        highlight="A86314",
        dark="141A1D",
        light="FFFFFF",
        stage_bg="F7F8F9",
        stage_bg_alt="ECEFF2",
        card_bg="FFFFFF",
        card_border="CFD5DC",
        text_main="141A1D",
        text_muted="4F5A61",
        chart_series=("2B363B", "9E2235", "C47D1A", "2C7E76", "254F8B", "7F66A1"),
    ),
    # --- 8 Researched Behance Editorial, Biotech, CleanTech & Neo-Chinese Palettes (v0.6) ---
    "biotech_ice_mint": Palette(
        name="biotech_ice_mint",
        mode="flagship_3d",
        primary="0B6E75",
        accent="04877E",
        highlight="C2590A",
        dark="0F1E24",
        light="FFFFFF",
        stage_bg="F4F8F7",
        stage_bg_alt="E7F1EF",
        card_bg="FFFFFF",
        card_border="C8DFDC",
        text_main="0F1E24",
        text_muted="425B63",
        chart_series=("0B6E75", "059669", "2563EB", "C2590A", "7C3AED", "334155"),
    ),
    "genomic_obsidian_cyan": Palette(
        name="genomic_obsidian_cyan",
        mode="flagship_3d",
        primary="22D3EE",
        accent="38BDF8",
        highlight="A78BFA",
        dark="040C10",
        light="EEF6F8",
        stage_bg="07141A",
        stage_bg_alt="0D212A",
        card_bg="0F252F",
        card_border="1D4E5E",
        text_main="EEF6F8",
        text_muted="97B5BF",
        chart_series=("22D3EE", "34D399", "A78BFA", "FBBF24", "FB7185", "CBD5E1"),
    ),
    "esg_botanical_sage": Palette(
        name="esg_botanical_sage",
        mode="flagship_3d",
        primary="1B4D3E",
        accent="2E7D5B",
        highlight="B45309",
        dark="13241D",
        light="FFFFFF",
        stage_bg="F6F8F4",
        stage_bg_alt="E9F0E5",
        card_bg="FFFFFF",
        card_border="CAD8C5",
        text_main="13241D",
        text_muted="445D51",
        chart_series=("1B4D3E", "16A34A", "0284C7", "B45309", "7C3AED", "DB2777"),
    ),
    "cleantech_deep_pine": Palette(
        name="cleantech_deep_pine",
        mode="flagship_3d",
        primary="34D399",
        accent="2DD4BF",
        highlight="FBBF24",
        dark="050D0B",
        light="ECF7F3",
        stage_bg="091512",
        stage_bg_alt="10231D",
        card_bg="122821",
        card_border="235343",
        text_main="ECF7F3",
        text_muted="98BFB2",
        chart_series=("34D399", "FBBF24", "38BDF8", "FB7185", "A78BFA", "CBD5E1"),
    ),
    "editorial_warm_terracotta": Palette(
        name="editorial_warm_terracotta",
        mode="flagship_3d",
        primary="9E4733",
        accent="5B6E5C",
        highlight="A6731E",
        dark="26201C",
        light="FFFDFA",
        stage_bg="F9F5EE",
        stage_bg_alt="EFE7DA",
        card_bg="FFFDFA",
        card_border="DDD0BE",
        text_main="26201C",
        text_muted="5E534B",
        chart_series=("9E4733", "4D7C5B", "C27A0E", "1D4ED8", "7C3AED", "26201C"),
    ),
    "pitch_cobalt_ivory": Palette(
        name="pitch_cobalt_ivory",
        mode="flagship_3d",
        primary="1D4ED8",
        accent="0284C7",
        highlight="C2501B",
        dark="0F172A",
        light="FFFFFF",
        stage_bg="F7F9FC",
        stage_bg_alt="EBF0F8",
        card_bg="FFFFFF",
        card_border="CBD5E1",
        text_main="0F172A",
        text_muted="475569",
        chart_series=("1D4ED8", "0284C7", "C2501B", "059669", "7C3AED", "334155"),
    ),
    "hardware_titanium_gold": Palette(
        name="hardware_titanium_gold",
        mode="flagship_3d",
        primary="D4AF37",
        accent="94A3B8",
        highlight="F59E0B",
        dark="060709",
        light="F4F1EA",
        stage_bg="0B0C0F",
        stage_bg_alt="15171D",
        card_bg="171A21",
        card_border="4B3E23",
        text_main="F4F1EA",
        text_muted="A8ADB8",
        chart_series=("D4AF37", "38BDF8", "34D399", "FB7185", "A78BFA", "CBD5E1"),
    ),
    "neochinese_cinnabar_gold": Palette(
        name="neochinese_cinnabar_gold",
        mode="flagship_3d",
        primary="E25642",
        accent="C8A258",
        highlight="5AA185",
        dark="0A0908",
        light="F3EFE8",
        stage_bg="121110",
        stage_bg_alt="1D1A17",
        card_bg="1F1C19",
        card_border="5E4B2B",
        text_main="F3EFE8",
        text_muted="B6AEA2",
        chart_series=("E25642", "C8A258", "5AA185", "60A5FA", "C084FC", "E2DDD5"),
    ),
}


_PALETTE_ALIASES: dict[str, str] = {
    "talent_crimson": "crimson_award",
    "academic_emerald": "teal_lab",
    "biomed_teal": "teal_lab",
    "quantum_indigo": "academic_purple",
    "science_plum": "academic_purple",
    "nature_slate": "slate_minimal",
    "quantum_cyan": "cyan_biotech",
    "obsidian_gold": "black_gold",
    "void_purple": "violet_cyber",
    "cyber_violet": "violet_cyber",
    # v0.6 shorthand aliases for researched palettes
    "keynote_obsidian": "apple_keynote_obsidian",
    "apple_titanium": "apple_titanium_slate",
    "titanium_slate": "apple_titanium_slate",
    "linear_indigo": "linear_obsidian_indigo",
    "vercel_carbon": "vercel_geist_carbon",
    "medtech_ice_cyan": "medtech_ice_cyan_void",
    "supabase_graphite": "supabase_infra_graphite",
    "stripe_clarity": "stripe_indigo_light",
    "stripe_light": "stripe_indigo_light",
    "figma_product": "figma_config_product",
    "yc_editorial": "yc_pitch_editorial",
    "coinbase_light": "coinbase_enterprise_light",
    "mckinsey_classic": "mckinsey_classic_heritage",
    "bcg_forest_emerald": "bcg_forest_jade",
    "bain_crimson": "bain_executive_crimson",
    "economist_coral": "economist_cobalt_coral",
    "goldman_navy": "goldman_ice_navy",
    "bloomberg_terminal": "bloomberg_dark_terminal",
    "okabe_ito_cvd": "okabe_ito_universal",
    "okabe_ito": "okabe_ito_universal",
    "paul_tol_muted": "paul_tol_muted_editorial",
    "mit_jama_cardinal": "mit_jama_graphite_cardinal",
    "eth_ink_ice": "eth_minimalist_ink_ice",
}


class UnknownPaletteError(ValueError):
    """A palette / style name that no resolver knows (the CLI prints it as a one-line error and exits 1)."""


# Token forms ``get_palette`` accepts besides the named palettes (shown in the unknown-name error).
PALETTE_TOKEN_FORMS: tuple[str, ...] = (
    "auto",
    "#RRGGBB",
    "eva:#RRGGBB",
    "eva_dark:#RRGGBB",
    "eva_light:#RRGGBB",
    "designer:<配色>@dark|light",
)
_SPECIAL_STYLE_KEYS: tuple[str, ...] = ("crimson_red", "warm_heritage")


def available_palette_names(mode: StyleMode | None = None) -> list[str]:
    """Named palettes ``get_palette`` resolves: every built-in key (only ``mode``'s when given), aliases, style keys."""
    keys = [k for k, v in PALETTES.items() if mode is None or v.mode == mode]
    if mode is None:
        keys += [a for a in _PALETTE_ALIASES if a not in PALETTES]
        keys += [k for k in _SPECIAL_STYLE_KEYS if k not in PALETTES]
    return sorted(dict.fromkeys(keys))


def unknown_palette_message(name: str, extra_names: Sequence[str] = ()) -> str:
    """One-line Chinese error naming the bad value, every available palette name and the accepted token forms."""
    names = sorted(dict.fromkeys([*available_palette_names(), *[str(x) for x in extra_names if x]]))
    return (
        f"未知色板 {str(name).strip()!r}。可用色板：{', '.join(names)}；"
        f"也可写 {' / '.join(PALETTE_TOKEN_FORMS)}（策展设计师配色见 openppt palette --list）"
    )


def _resolve_named_palette(name: str, mode: StyleMode) -> Palette | None:
    """The palette ``name`` stands for, or None when it is ``auto`` / unknown (the caller picks the fallback)."""
    raw_clean = name.strip()
    # Eva Design (colors.eva.design) OKLCH system from a seed: eva:#3366FF, eva_3366ff, eva_dark:#7C3AED ...
    m_eva = re.fullmatch(r"eva(?:_(dark|light))?[:_#]+([0-9A-Fa-f]{6})", raw_clean, re.IGNORECASE)
    if m_eva:
        pol: Literal["auto", "dark", "light"] = (m_eva.group(1).lower() if m_eva.group(1) else "auto")  # type: ignore[assignment]
        return generate_eva_pptx_system(m_eva.group(2), mode=mode, polarity=pol).palette
    key = raw_clean.lower().replace("-", "_").replace(" ", "_")
    if key.startswith("designer:"):
        # Designer palette tokens (palette_design): written into the contract when a deck was re-coloured on request.
        from .palette_design import designer_tokens, parse_designer_style

        parsed = parse_designer_style(key)
        if parsed:
            # The caller's mode says which stage this slide sits on (rewrite passes it per slide).
            return designer_tokens(parsed[0], "dark" if mode == "flagship_3d" else "light")
        return None
    if key in ("", "auto"):
        return None
    key = _PALETTE_ALIASES.get(key, key)
    if key in PALETTES:
        return PALETTES[key]
    if key == "crimson_red":
        return (
            derive_custom_palette("991B1B", mode="flagship_3d", accent_hex="F59E0B")
            if mode == "flagship_3d"
            else PALETTES["crimson_award"]
        )
    if key == "warm_heritage":
        return (
            derive_custom_palette("78350F", mode="flagship_3d", accent_hex="FBBF24")
            if mode == "flagship_3d"
            else PALETTES["warm_academic"]
        )
    if re.fullmatch(r"#?[0-9A-Fa-f]{6}", key):
        return derive_custom_palette(key, mode=mode)
    return None


def is_known_palette_name(name: str | None, mode: StyleMode = "scientific") -> bool:
    """True for ``auto`` / empty and every name or token ``get_palette`` resolves without falling back."""
    if not name or not str(name).strip() or str(name).strip().lower() == "auto":
        return True
    return _resolve_named_palette(str(name), mode) is not None


def check_palette_name(name: str | None, mode: StyleMode = "scientific", *, extra_names: Sequence[str] = ()) -> None:
    """Raise :class:`UnknownPaletteError` (listing every available name) unless ``name`` resolves.

    ``extra_names`` are further names the caller accepts (e.g. template style families of the planners).
    """
    if is_known_palette_name(name, mode):
        return
    raw = str(name).strip()
    low = raw.lower().replace("-", "_").replace(" ", "_")
    if raw in extra_names or low in {str(x).lower() for x in extra_names}:
        return
    raise UnknownPaletteError(unknown_palette_message(raw, extra_names))


def get_palette(name: str | None = None, mode: StyleMode = "scientific", *, strict: bool = False) -> Palette:
    """Resolve a palette name / alias / style key / ``#RRGGBB`` / ``eva:#RRGGBB`` / ``designer:<key>@stage`` token.

    ``auto`` / None give the mode's default palette. An unknown name raises :class:`UnknownPaletteError` (which lists
    the available names) when ``strict``; internal callers that pass template style families keep the default.
    """
    if name:
        pal = _resolve_named_palette(str(name), mode)
        if pal is not None:
            return pal
        if strict and str(name).strip().lower() != "auto":
            raise UnknownPaletteError(unknown_palette_message(str(name)))
    return PALETTES["nsfc_navy"] if mode == "scientific" else PALETTES["neon_blue"]


def resolve_palette(name: str | None = None, mode: StyleMode = "scientific", *, strict: bool = False) -> Palette:
    """Resolve any palette name, cool_bank style, alias, or hex seed into a ``Palette``."""
    return get_palette(name, mode=mode, strict=strict)


EVA_SHADE_STEPS: tuple[int, ...] = (100, 200, 300, 400, 500, 600, 700, 800, 900)


def _shortest_hue_delta(target_deg: float, origin_deg: float) -> float:
    return ((target_deg - origin_deg + 540.0) % 360.0) - 180.0


def generate_eva_scale(seed_hex: str) -> dict[int, str]:
    """Generate an Eva Design System (colors.eva.design) 100..900 perceptual OKLCH shade ramp.

    Preserves ``seed_hex`` verbatim at ``500``, enforces strictly monotonic lightness from ``100``
    (soft highlight surface) down to ``900`` (deep shadow ink/stage), tapers chroma smoothly at
    both extremes to prevent neon-pastel fatigue or muddy darks, and applies subtle Bezold-Brucke
    highlight/shadow hue rotation.
    """
    base = clamp_hex(seed_hex, "3366FF")
    l5, c5, h5 = hex_to_oklch(base)
    is_achromatic = c5 < 0.018
    c_ref = c5 if is_achromatic else max(0.085, min(0.24, c5))

    # Strictly monotonic lightness anchors above and below l5
    l1 = max(0.955, min(0.982, l5 + (1.0 - l5) * 0.88))
    l4 = max(l5 + 0.055, min(0.84, l5 + (l1 - l5) * 0.26))
    l2 = l4 + (l1 - l4) * 0.70
    l3 = l4 + (l1 - l4) * 0.36

    l9 = min(0.23, max(0.14, l5 * 0.36))
    l6 = min(l5 - 0.050, max(l9 + 0.16, l5 - (l5 - l9) * 0.25))
    l7 = l9 + (l6 - l9) * 0.66
    l8 = l9 + (l6 - l9) * 0.33

    lightness_map = {
        100: l1,
        200: l2,
        300: l3,
        400: l4,
        500: l5,
        600: l6,
        700: l7,
        800: l8,
        900: l9,
    }
    chroma_mul = {
        100: 0.15,
        200: 0.32,
        300: 0.56,
        400: 0.82,
        500: 1.00,
        600: 0.92,
        700: 0.78,
        800: 0.60,
        900: 0.42,
    }
    # Subtle warm highlight pull (toward 85 deg) and cool shadow pull (toward 265 deg)
    warm_dir = 1.0 if _shortest_hue_delta(85.0, h5) >= 0.0 else -1.0
    cool_dir = 1.0 if _shortest_hue_delta(265.0, h5) >= 0.0 else -1.0
    hue_shift = {
        100: 5.0 * warm_dir,
        200: 3.5 * warm_dir,
        300: 2.0 * warm_dir,
        400: 1.0 * warm_dir,
        500: 0.0,
        600: 1.8 * cool_dir,
        700: 3.6 * cool_dir,
        800: 5.8 * cool_dir,
        900: 8.0 * cool_dir,
    }

    ramp: dict[int, str] = {}
    for step in EVA_SHADE_STEPS:
        if step == 500:
            ramp[500] = base
            continue
        c_step = (c5 * chroma_mul[step]) if is_achromatic else (c_ref * chroma_mul[step])
        h_step = h5 if is_achromatic else ((h5 + hue_shift[step]) % 360.0)
        ramp[step] = oklch_to_hex(lightness_map[step], c_step, h_step)
    return ramp


@dataclass(frozen=True)
class EvaPptxColorSystem:
    """Eva Design System (100..900 primary + semantic scales) mapped to PPTX 60-30-10 presentation roles."""

    brand_hex: str
    mode: StyleMode
    is_dark_stage: bool
    primary: dict[int, str]
    success: dict[int, str]
    info: dict[int, str]
    warning: dict[int, str]
    danger: dict[int, str]
    neutral: dict[int, str]
    role_tokens: dict[str, str]
    ooxml_clr_scheme: dict[str, str]
    palette: Palette

    def to_dict(self) -> dict[str, Any]:
        return {
            "brand_hex": f"#{self.brand_hex}",
            "mode": self.mode,
            "polarity": "dark" if self.is_dark_stage else "light",
            "scales": {
                "primary": {str(k): f"#{v}" for k, v in self.primary.items()},
                "success": {str(k): f"#{v}" for k, v in self.success.items()},
                "info": {str(k): f"#{v}" for k, v in self.info.items()},
                "warning": {str(k): f"#{v}" for k, v in self.warning.items()},
                "danger": {str(k): f"#{v}" for k, v in self.danger.items()},
                "neutral": {str(k): f"#{v}" for k, v in self.neutral.items()},
            },
            "pptx_60_30_10_roles": {k: f"#{v}" for k, v in self.role_tokens.items()},
            "ooxml_theme_clrScheme": {k: f"#{v}" for k, v in self.ooxml_clr_scheme.items()},
            "chart_series": [f"#{c}" for c in self.palette.chart_series],
        }


def generate_eva_pptx_system(
    primary_hex: str,
    *,
    mode: StyleMode = "scientific",
    polarity: Literal["auto", "dark", "light"] = "auto",
    accent_hex: str | None = None,
) -> EvaPptxColorSystem:
    """Build a complete Eva Design System color architecture tailored for PowerPoint (.pptx) decks.

    Applies PPTX 60-30-10 visual hierarchy:
    - 60% Stage & Canvas: tinted low-chroma neutral (prevents full-slide single-hue dye or muddy black-green)
    - 30% Structural Containers, Headers & Borders: primary-700/800 or tinted surface cards
    - 10% Focal KPIs & Multi-Series Charts: perceptually separated primary/info/warning/success/danger steps
    """
    pri_seed = clamp_hex(primary_hex, "0F3D7A" if mode == "scientific" else "2563EB")
    _lp, cp, hp = hex_to_oklch(pri_seed)
    dark_stage = (mode == "flagship_3d") if polarity == "auto" else (polarity == "dark")

    primary_scale = generate_eva_scale(pri_seed)

    # Harmonize semantic 500 seeds toward brand chroma energy + 10% hue affinity
    c_sem_base = 0.62 * max(0.105, min(0.195, cp if cp >= 0.025 else 0.135)) + 0.38 * 0.150

    def _semantic_seed(base_hue: float, target_l: float, chroma_mul: float = 1.0) -> str:
        eff_h = base_hue
        if abs(_shortest_hue_delta(base_hue, hp)) < 24.0 and abs(base_hue - 245.0) < 5.0:
            # Keep Info distinct when Primary is already royal/cobalt blue
            eff_h = 208.0
        pulled_h = (eff_h + 0.10 * _shortest_hue_delta(hp, eff_h)) % 360.0
        return oklch_to_hex(target_l, c_sem_base * chroma_mul, pulled_h)

    info_500 = clamp_hex(accent_hex) if accent_hex else _semantic_seed(245.0, 0.57, 1.00)
    success_500 = _semantic_seed(152.0, 0.59, 0.96)
    warning_500 = _semantic_seed(74.0, 0.74, 1.02)
    danger_500 = _semantic_seed(24.0, 0.58, 1.02)

    info_scale = generate_eva_scale(info_500)
    success_scale = generate_eva_scale(success_500)
    warning_scale = generate_eva_scale(warning_500)
    danger_scale = generate_eva_scale(danger_500)

    # Brand-tinted neutral ramp (prevents cold dead gray or muddy dark green)
    neutral_c = min(0.022, max(0.006, cp * 0.14)) if cp >= 0.02 else 0.004
    neutral_h = hp if cp >= 0.02 else 250.0
    neutral_l_steps = {
        100: 0.985,
        200: 0.958,
        300: 0.905,
        400: 0.810,
        500: 0.660,
        600: 0.510,
        700: 0.360,
        800: 0.245,
        900: 0.155,
    }
    neutral_scale = {
        st: oklch_to_hex(lv, neutral_c * (0.45 if st <= 200 else (1.15 if st >= 800 else 0.85)), neutral_h)
        for st, lv in neutral_l_steps.items()
    }

    if dark_stage:
        stage_bg = oklch_to_hex(0.155, min(0.038, max(0.012, cp * 0.26)), neutral_h)
        stage_bg_alt = oklch_to_hex(0.205, min(0.052, max(0.016, cp * 0.34)), neutral_h)
        card_bg = oklch_to_hex(0.230, min(0.056, max(0.018, cp * 0.36)), neutral_h)
        card_border = primary_scale[600]
        pri_role = primary_scale[500] if hex_to_oklch(primary_scale[500])[0] >= 0.42 else primary_scale[400]
        acc_role = info_scale[400] if accent_hex is None else clamp_hex(accent_hex)
        hi_role = warning_scale[400]
        text_main = neutral_scale[100]
        text_muted = neutral_scale[300]
        dark_ink = oklch_to_hex(0.115, min(0.030, neutral_c), neutral_h)
        light_ink = "F8FAFC"
        chart_seeds = (
            acc_role,
            warning_scale[400],
            success_scale[400],
            danger_scale[400],
            primary_scale[300],
            neutral_scale[300],
        )
        clr_scheme = {
            "dk1": dark_ink,
            "lt1": light_ink,
            "dk2": stage_bg_alt,
            "lt2": neutral_scale[200],
            "accent1": pri_role,
            "accent2": acc_role,
            "accent3": success_scale[400],
            "accent4": warning_scale[400],
            "accent5": danger_scale[400],
            "accent6": primary_scale[300],
            "hlink": info_scale[300],
            "folHlink": primary_scale[400],
        }
    else:
        stage_bg = neutral_scale[100]
        stage_bg_alt = primary_scale[100]
        card_bg = "FFFFFF"
        card_border = primary_scale[200] if cp < 0.08 else neutral_scale[300]
        # Ensure primary heading ink on white slides always clears WCAG 4.5:1
        pri_role = primary_scale[500] if wcag_contrast(primary_scale[500], "FFFFFF") >= 4.5 else (
            primary_scale[600] if wcag_contrast(primary_scale[600], "FFFFFF") >= 4.5 else primary_scale[700]
        )
        acc_role = (
            clamp_hex(accent_hex)
            if accent_hex
            else (info_scale[500] if wcag_contrast(info_scale[500], "FFFFFF") >= 3.2 else info_scale[600])
        )
        hi_role = warning_scale[600]
        text_main = neutral_scale[900]
        text_muted = neutral_scale[700]
        dark_ink = neutral_scale[900]
        light_ink = "FFFFFF"
        chart_seeds = (
            pri_role,
            info_scale[500],
            warning_scale[600],
            success_scale[600],
            danger_scale[500],
            primary_scale[400],
        )
        clr_scheme = {
            "dk1": dark_ink,
            "lt1": "FFFFFF",
            "dk2": primary_scale[800],
            "lt2": primary_scale[100],
            "accent1": pri_role,
            "accent2": acc_role,
            "accent3": success_scale[600],
            "accent4": warning_scale[600],
            "accent5": danger_scale[500],
            "accent6": primary_scale[400],
            "hlink": info_scale[600],
            "folHlink": primary_scale[700],
        }

    chart_tuple = ensure_distinct_chart_series(chart_seeds, card_bg, count=6)
    pal = Palette(
        name=f"eva_{'dark' if dark_stage else 'light'}_{pri_seed.lower()}",
        mode=mode,
        primary=pri_role,
        accent=acc_role,
        highlight=hi_role,
        dark=dark_ink,
        light=light_ink,
        stage_bg=stage_bg,
        stage_bg_alt=stage_bg_alt,
        card_bg=card_bg,
        card_border=card_border,
        text_main=text_main,
        text_muted=text_muted,
        chart_series=chart_tuple,
    )
    roles = {
        "canvas_60_bg": stage_bg,
        "canvas_60_alt": stage_bg_alt,
        "container_30_card": card_bg,
        "container_30_border": card_border,
        "container_30_header": primary_scale[700] if not dark_stage else primary_scale[800],
        "accent_10_primary": pri_role,
        "accent_10_secondary": acc_role,
        "accent_10_highlight": hi_role,
        "semantic_success": success_scale[400 if dark_stage else 600],
        "semantic_info": info_scale[400 if dark_stage else 500],
        "semantic_warning": warning_scale[400 if dark_stage else 600],
        "semantic_danger": danger_scale[400 if dark_stage else 500],
        "text_primary": text_main,
        "text_secondary": text_muted,
    }
    return EvaPptxColorSystem(
        brand_hex=pri_seed,
        mode=mode,
        is_dark_stage=dark_stage,
        primary=primary_scale,
        success=success_scale,
        info=info_scale,
        warning=warning_scale,
        danger=danger_scale,
        neutral=neutral_scale,
        role_tokens=roles,
        ooxml_clr_scheme=clr_scheme,
        palette=pal,
    )


def apply_eva_system_to_theme_xml(theme_root: ET._Element, eva_sys: EvaPptxColorSystem) -> int:
    """Write Eva PPTX ``ooxml_clr_scheme`` slots into ``ppt/theme/themeN.xml`` ``<a:clrScheme>``."""
    clr_scheme = theme_root.find(".//a:themeElements/a:clrScheme", NS)
    if clr_scheme is None:
        return 0
    updated = 0
    a_ns = NS["a"]
    for slot_name, hex_val in eva_sys.ooxml_clr_scheme.items():
        slot_el = clr_scheme.find(f"a:{slot_name}", NS)
        if slot_el is None:
            continue
        for ch in list(slot_el):
            slot_el.remove(ch)
        ET.SubElement(slot_el, f"{{{a_ns}}}srgbClr", val=clamp_hex(hex_val))
        updated += 1
    return updated


def extract_pptx_dominant_brand_hex(pptx_path: str | Path, fallback: str = "0F3D7A") -> str:
    """Extract the dominant chromatic brand hex from a PPTX package's active theme & area-weighted slide/layout vector fills."""
    p = Path(pptx_path)
    if not p.is_file():
        return clamp_hex(fallback)
    weights: dict[str, float] = {}
    try:
        with zipfile.ZipFile(p, "r") as zf:
            names = set(zf.namelist())
            scheme_map: dict[str, str] = {}
            for t_part in sorted(n for n in names if n.startswith("ppt/theme/theme") and n.endswith(".xml"))[:2]:
                t_root = ET.fromstring(zf.read(t_part))
                cs_el = t_root.find(".//a:clrScheme", NS)
                if cs_el is not None:
                    for ch_c in cs_el:
                        slot_nm = ch_c.tag.split("}")[-1]
                        srgb = ch_c.find("a:srgbClr", NS)
                        sys_c = ch_c.find("a:sysClr", NS)
                        raw_v = (
                            srgb.get("val", "")
                            if srgb is not None and srgb.get("val")
                            else (sys_c.get("lastClr", "") if sys_c is not None else "")
                        )
                        if re.fullmatch(r"[0-9A-Fa-f]{6}", raw_v or ""):
                            scheme_map.setdefault(slot_nm, raw_v.upper())
                for slot, bonus in (("accent1", 3.5), ("dk2", 2.8), ("accent2", 2.0)):
                    hx = scheme_map.get(slot, "")
                    if hx:
                        lv, cv, _hv = hex_to_oklch(hx)
                        if cv >= 0.045 and 0.16 <= lv <= 0.86:
                            weights[hx] = weights.get(hx, 0.0) + bonus
            if "bg1" not in scheme_map and "lt1" in scheme_map:
                scheme_map["bg1"] = scheme_map["lt1"]
            if "tx1" not in scheme_map and "dk1" in scheme_map:
                scheme_map["tx1"] = scheme_map["dk1"]
            if "bg2" not in scheme_map and "lt2" in scheme_map:
                scheme_map["bg2"] = scheme_map["lt2"]
            if "tx2" not in scheme_map and "dk2" in scheme_map:
                scheme_map["tx2"] = scheme_map["dk2"]

            scan_parts = (
                sorted(n for n in names if n.startswith("ppt/slideMasters/slideMaster") and n.endswith(".xml"))[:2]
                + sorted(n for n in names if n.startswith("ppt/slideLayouts/slideLayout") and n.endswith(".xml"))[:6]
                + sorted(n for n in names if n.startswith("ppt/slides/slide") and n.endswith(".xml"))[:12]
            )
            p_ns = NS["p"]
            a_ns = NS["a"]
            for s_part in scan_parts:
                s_root = ET.fromstring(zf.read(s_part))
                part_mult = 1.0 if s_part.startswith("ppt/slides/") else 1.5
                for sp in s_root.findall(f".//{{{p_ns}}}sp"):
                    sp_pr = sp.find(f"{{{p_ns}}}spPr")
                    if sp_pr is None:
                        continue
                    ext = sp_pr.find(f"{{{a_ns}}}xfrm/{{{a_ns}}}ext")
                    if ext is not None and (ext.get("cx") or "").isdigit() and (ext.get("cy") or "").isdigit():
                        w_pt = int(ext.get("cx", "0")) / 12700.0
                        h_pt = int(ext.get("cy", "0")) / 12700.0
                        area_pt2 = max(36.0, w_pt * h_pt)
                    else:
                        area_pt2 = 1600.0
                    # Area weight prevents 20 tiny 8x8pt crest sub-paths (#FF0000) from outvoting massive 190x540pt brand banners!
                    area_w = max(0.25, min(26.0, math.sqrt(area_pt2) / 15.0)) * part_mult
                    fill_hexes: list[str] = []
                    for holder_tag in ("solidFill", "gradFill"):
                        for holder in sp_pr.findall(f"{{{a_ns}}}{holder_tag}"):
                            for sr in holder.findall(f".//{{{a_ns}}}srgbClr"):
                                rv = sr.get("val", "")
                                if re.fullmatch(r"[0-9A-Fa-f]{6}", rv):
                                    fill_hexes.append(rv.upper())
                            for sc in holder.findall(f".//{{{a_ns}}}schemeClr"):
                                mapped = scheme_map.get(sc.get("val", ""), "")
                                if mapped:
                                    fill_hexes.append(mapped)
                    if not fill_hexes:
                        f_ref = sp.find(f"{{{p_ns}}}style/{{{a_ns}}}fillRef/{{{a_ns}}}schemeClr")
                        if f_ref is not None:
                            mapped = scheme_map.get(f_ref.get("val", ""), "")
                            if mapped:
                                fill_hexes.append(mapped)
                    for hx in fill_hexes[:2]:
                        lv, cv, _hv = hex_to_oklch(hx)
                        if cv >= 0.048 and 0.16 <= lv <= 0.85:
                            weights[hx] = weights.get(hx, 0.0) + area_w * (0.85 + cv * 2.5)
    except Exception:
        return clamp_hex(fallback)
    if not weights:
        return clamp_hex(fallback)
    return max(weights.items(), key=lambda kv: kv[1])[0]


def derive_custom_palette(primary_hex: str, mode: StyleMode = "scientific", accent_hex: str | None = None) -> Palette:
    """Derive a full presentation ``Palette`` from any brand hex via the Eva-for-PPTX harmonic scale engine."""
    eva = generate_eva_pptx_system(primary_hex, mode=mode, polarity="auto", accent_hex=accent_hex)
    tag = "3d" if mode == "flagship_3d" else "sci"
    p = eva.palette
    return Palette(
        name=f"custom_{tag}_{eva.brand_hex.lower()}",
        mode=p.mode,
        primary=p.primary,
        accent=p.accent,
        highlight=p.highlight,
        dark=p.dark,
        light=p.light,
        stage_bg=p.stage_bg,
        stage_bg_alt=p.stage_bg_alt,
        card_bg=p.card_bg,
        card_border=p.card_border,
        text_main=p.text_main,
        text_muted=p.text_muted,
        chart_series=p.chart_series,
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


def enforce_text_contrast(
    sp_el: ET._Element,
    backdrop_hex: str,
    palette: Palette,
    min_ratio: float = 4.5,
    scheme_hex: dict[str, str] | None = None,
) -> int:
    """Adjust text run srgbClr lightness if WCAG contrast against ``backdrop_hex`` is below threshold.

    ``scheme_hex`` (theme slot -> hex, e.g. accent1..6 of the slide's own theme) lets runs coloured by those theme
    slots be checked too; other theme slots (tx1 / bg1 aliases depend on the master's colour map) are left alone.
    """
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
        sch = rpr.find("a:solidFill/a:schemeClr", NS) if srgb is None else None
        if sch is not None and scheme_hex and sch.get("val") in scheme_hex:
            eff_hex, alpha = apply_color_transforms(scheme_hex[str(sch.get("val"))], list(sch))
            if alpha < 0.85:
                eff_hex = composite_over_hex(eff_hex, bg, alpha)
            if wcag_contrast(eff_hex, bg) < target_ratio:
                sf = sch.getparent()
                sf.remove(sch)
                ET.SubElement(sf, "{" + NS["a"] + "}srgbClr", val=best_text_on(bg, light_hex=palette.light, dark_hex=palette.dark))
                changes += 1
            continue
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

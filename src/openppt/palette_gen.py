"""Eva-style semantic ramps (colors.eva.design): one seed -> primary / success / info / warning / danger + neutral.

Each group has shades 100..900 built in OKLCH. These are *meaning* colours for data (growth, risk, reminder),
exposed as ``get_palette("eva:#RRGGBB")`` tokens and WCAG-checked; deck re-colouring for looks is done by
``palette_design`` (curated palettes and seed schemes that keep a template's own colour relationships).
"""
from __future__ import annotations

from dataclasses import dataclass
import colorsys
from functools import lru_cache
from pathlib import Path
import re
from typing import Any

from .palettes import (
    Palette,
    StyleMode,
    clamp_hex,
    ensure_distinct_chart_series,
    hex_to_oklch,
    oklch_to_hex,
    wcag_contrast,
)

SHADE_STEPS: tuple[int, ...] = (100, 200, 300, 400, 500, 600, 700, 800, 900)
SEMANTIC_GROUPS: tuple[str, ...] = ("primary", "success", "info", "warning", "danger")

# Lightness ramp shared by every group (OKLCH L) and the chroma share each step keeps.
_RAMP_L: dict[int, float] = {100: 0.97, 200: 0.92, 300: 0.85, 400: 0.76, 500: 0.66, 600: 0.57, 700: 0.48, 800: 0.39, 900: 0.30}
_RAMP_C: dict[int, float] = {100: 0.20, 200: 0.38, 300: 0.60, 400: 0.84, 500: 1.00, 600: 0.98, 700: 0.90, 800: 0.78, 900: 0.62}
_NEUTRAL_L: dict[int, float] = {100: 0.985, 200: 0.955, 300: 0.90, 400: 0.80, 500: 0.66, 600: 0.54, 700: 0.42, 800: 0.30, 900: 0.20}

# Canonical semantic hues (OKLCH degrees) and the lightness their 500 step sits at.
_SEMANTIC_HUE: dict[str, float] = {"success": 150.0, "info": 245.0, "warning": 75.0, "danger": 27.0}
_SEMANTIC_L500: dict[str, float] = {"success": 0.66, "info": 0.62, "warning": 0.80, "danger": 0.60}
_HARMONIZE_SHARE = 0.12
_HARMONIZE_MAX_DEG = 12.0
_MIN_SEMANTIC_GAP_DEG = 28.0

_HEX6_RE = re.compile(r"^#?([0-9A-Fa-f]{6})$")
_EVA_NAME_RE = re.compile(r"^eva[:_]#?([0-9a-f]{6})$")


def _hue_dist(a: float, b: float) -> float:
    return abs(((a - b + 180.0) % 360.0) - 180.0)


def _rotate_toward(h: float, target: float, share: float, max_deg: float) -> float:
    delta = ((target - h + 180.0) % 360.0) - 180.0
    step = max(-max_deg, min(max_deg, delta * share))
    return (h + step) % 360.0


def _hsv_hue(hex_val: str) -> float:
    h = clamp_hex(hex_val)
    r, g, b = (int(h[i : i + 2], 16) / 255.0 for i in (0, 2, 4))
    return colorsys.rgb_to_hsv(r, g, b)[0] * 360.0


def normalize_seed(seed: str) -> str:
    m = _HEX6_RE.match(str(seed or "").strip())
    if not m:
        raise ValueError(f"seed must be a 6-digit hex colour like #3366FF, got {seed!r}")
    return m.group(1).upper()


def parse_eva_style(name: str | None) -> str | None:
    """Return the seed hex when ``name`` is an Eva style token (``eva:#3366FF`` / ``eva_3366ff``)."""
    if not name:
        return None
    m = _EVA_NAME_RE.match(str(name).strip().lower().replace("-", "_"))
    return m.group(1).upper() if m else None


def eva_style_name(seed: str) -> str:
    return f"eva:{normalize_seed(seed)}"


@dataclass(frozen=True)
class EvaPalette:
    seed: str
    seed_step: int
    groups: dict[str, dict[int, str]]  # primary/success/info/warning/danger/basic -> {100..900: hex}
    hues: dict[str, float]

    def shade(self, group: str, step: int) -> str:
        return self.groups[group][step]

    def as_dict(self) -> dict[str, Any]:
        return {
            "seed": f"#{self.seed}",
            "seed_step": self.seed_step,
            "groups": {g: {str(k): f"#{v}" for k, v in shades.items()} for g, shades in self.groups.items()},
        }


def _ramp(hue: float, chroma500: float, l500: float | None = None) -> dict[int, str]:
    out: dict[int, str] = {}
    for step in SHADE_STEPS:
        L = _RAMP_L[step]
        if l500 is not None:
            # Re-centre the ramp so step 500 lands on l500 while 100/900 stay put.
            if step < 500:
                t = (500 - step) / 400.0
                L = l500 + (_RAMP_L[100] - l500) * t
            elif step > 500:
                t = (step - 500) / 400.0
                L = l500 + (_RAMP_L[900] - l500) * t
            else:
                L = l500
        out[step] = oklch_to_hex(L, chroma500 * _RAMP_C[step], hue)
    return out


def generate_eva_palette(seed: str) -> EvaPalette:
    """Expand one seed colour into the 5 semantic groups + neutral basic group, shades 100..900."""
    return _generate_cached(normalize_seed(seed))


@lru_cache(maxsize=64)
def _generate_cached(seed_hex: str) -> EvaPalette:
    s_l, s_c, s_h = hex_to_oklch(seed_hex)
    if s_c < 0.03:
        raise ValueError(f"种子色 #{seed_hex} 接近灰色，无法确定色相；请换一个有彩色")
    s_c_eff = max(0.06, s_c)

    # Primary: a mid-tone seed IS step 500 (as on colors.eva.design) and the ramp re-centres on it; a very light
    # or very dark seed keeps its nearest step so 500 stays a mid-tone usable on both light and dark stages.
    if abs(s_l - _RAMP_L[500]) <= 0.12:
        seed_step, l500 = 500, s_l
    else:
        seed_step = min(SHADE_STEPS, key=lambda st: abs(_RAMP_L[st] - s_l))
        l500 = _RAMP_L[500]
    primary = _ramp(s_h, s_c_eff, l500)
    primary[seed_step] = seed_hex

    hues: dict[str, float] = {"primary": s_h}
    semantic_c = min(0.20, max(0.13, s_c))
    groups: dict[str, dict[int, str]] = {"primary": primary}
    for g in ("success", "info", "warning", "danger"):
        h = _rotate_toward(_SEMANTIC_HUE[g], s_h, _HARMONIZE_SHARE, _HARMONIZE_MAX_DEG)
        if _hue_dist(h, s_h) < _MIN_SEMANTIC_GAP_DEG and s_c >= 0.05:
            # Seed already owns this hue: step the semantic colour to its lower-hue neighbour so it never reads as
            # "brand" — blue brand -> azure info, red brand -> crimson danger, gold brand -> orange warning,
            # emerald brand -> leaf-green success. Each lands clear of the other semantic hues.
            h = (s_h - _MIN_SEMANTIC_GAP_DEG) % 360.0
        hues[g] = h
        groups[g] = _ramp(h, semantic_c, _SEMANTIC_L500[g])

    groups["basic"] = {step: oklch_to_hex(_NEUTRAL_L[step], min(0.018, s_c * 0.12), s_h) for step in SHADE_STEPS}
    hues["basic"] = s_h
    return EvaPalette(seed=seed_hex, seed_step=seed_step, groups=groups, hues=hues)


# --------------------------------------------------------------------------------------------------
# Palette tokens for the openppt engine
# --------------------------------------------------------------------------------------------------

def eva_to_openppt_palette(eva: EvaPalette, mode: StyleMode = "scientific") -> Palette:
    """Map Eva shades onto the engine's ``Palette`` roles for a light (scientific) or dark (flagship_3d) stage."""
    return _palette_cached(eva.seed, "flagship_3d" if mode == "flagship_3d" else "scientific")


@lru_cache(maxsize=64)
def _palette_cached(seed_hex: str, mode: str) -> Palette:
    eva = _generate_cached(seed_hex)
    p, b = eva.groups["primary"], eva.groups["basic"]
    if mode == "flagship_3d":
        h = eva.hues["primary"]
        c = hex_to_oklch(p[500])[1]
        stage = oklch_to_hex(0.17, min(0.055, c * 0.45), h)
        card = oklch_to_hex(0.24, min(0.07, c * 0.5), h)
        seeds = (p[400], eva.groups["info"][400], eva.groups["success"][400], eva.groups["warning"][400], eva.groups["danger"][400], p[200])
        return Palette(
            name=f"eva_3d_{eva.seed.lower()}",
            mode="flagship_3d",
            primary=p[500],
            accent=eva.groups["info"][400],
            highlight=eva.groups["warning"][400],
            dark=b[900],
            light=b[100],
            stage_bg=stage,
            stage_bg_alt=oklch_to_hex(0.22, min(0.075, c * 0.55), h),
            card_bg=card,
            card_border=p[700],
            text_main=b[100],
            text_muted=b[400],
            chart_series=ensure_distinct_chart_series(seeds, card, count=6),
        )
    seeds = (p[500], eva.groups["info"][500], eva.groups["success"][600], eva.groups["warning"][600], eva.groups["danger"][500], p[300])
    return Palette(
        name=f"eva_sci_{eva.seed.lower()}",
        mode="scientific",
        primary=p[600],
        accent=eva.groups["info"][600],
        highlight=eva.groups["warning"][600],
        dark=b[900],
        light="FFFFFF",
        stage_bg=b[100],
        stage_bg_alt=p[100],
        card_bg="FFFFFF",
        card_border=b[300],
        text_main=b[900],
        text_muted=b[600],
        chart_series=ensure_distinct_chart_series(seeds, "FFFFFF", count=6),
    )


def contrast_report(eva: EvaPalette, mode: StyleMode = "scientific") -> dict[str, Any]:
    """WCAG ratios of the tokens that carry text or data against the stage they sit on."""
    pal = eva_to_openppt_palette(eva, mode)
    rows: list[dict[str, Any]] = []

    def _row(role: str, fg: str, bg: str, need: float) -> None:
        r = wcag_contrast(fg, bg)
        rows.append({"role": role, "fg": f"#{fg}", "bg": f"#{bg}", "ratio": round(r, 2), "min": need, "ok": r >= need})

    _row("text_main/stage", pal.text_main, pal.stage_bg, 4.5)
    _row("text_main/card", pal.text_main, pal.card_bg, 4.5)
    _row("text_muted/card", pal.text_muted, pal.card_bg, 3.0)
    _row("primary(title)/stage", pal.primary, pal.stage_bg, 3.0)
    for i, c in enumerate(pal.chart_series, start=1):
        _row(f"chart_series_{i}/card", c, pal.card_bg, 2.4)
    for g in SEMANTIC_GROUPS:
        on = eva.groups[g][500]
        best = "FFFFFF" if wcag_contrast("FFFFFF", on) >= wcag_contrast(eva.groups["basic"][900], on) else eva.groups["basic"][900]
        _row(f"label_on_{g}500", best, on, 3.0)
    return {"mode": mode, "checks": rows, "all_ok": all(r["ok"] for r in rows)}


# --------------------------------------------------------------------------------------------------
# Preview swatch
# --------------------------------------------------------------------------------------------------

_SWATCH_FONT_CANDIDATES = (
    "C:/Windows/Fonts/msyh.ttc",
    "C:/Windows/Fonts/arial.ttf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/google-noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
    "/Library/Fonts/Arial Unicode.ttf",
)


def _swatch_font(size: int, candidates: tuple[str, ...] | None = None):
    """First loadable font among Windows / Linux (Noto CJK) / macOS (PingFang) paths, else PIL's default."""
    from PIL import ImageFont

    for cand in candidates or _SWATCH_FONT_CANDIDATES:
        if Path(cand).is_file():
            try:
                return ImageFont.truetype(cand, size)
            except OSError:
                continue
    return ImageFont.load_default()


def render_swatch_png(eva: EvaPalette, out_png: str | Path, *, mode: StyleMode = "scientific") -> Path:
    """Draw the 6 x 9 shade grid plus the dark/light stage tokens and chart series as a PNG swatch."""
    from PIL import Image, ImageDraw, ImageFont

    cell_w, cell_h, label_w, pad = 120, 64, 120, 24
    rows = list(SEMANTIC_GROUPS) + ["basic"]
    pal = eva_to_openppt_palette(eva, mode)
    width = pad * 2 + label_w + cell_w * len(SHADE_STEPS)
    height = pad * 2 + 40 + cell_h * len(rows) + 30 + cell_h + 20
    im = Image.new("RGB", (width, height), "#" + pal.stage_bg)
    dr = ImageDraw.Draw(im)
    font = _swatch_font(15)
    ink = "#" + pal.text_main
    dr.text((pad, pad), f"Eva palette  seed #{eva.seed} (step {eva.seed_step})  |  {mode}", fill=ink, font=font)
    y = pad + 40
    for g in rows:
        dr.text((pad, y + cell_h // 2 - 9), g, fill=ink, font=font)
        for j, st in enumerate(SHADE_STEPS):
            hx = eva.groups[g][st]
            x = pad + label_w + j * cell_w
            dr.rectangle([x, y, x + cell_w - 4, y + cell_h - 4], fill="#" + hx)
            txt_c = "#FFFFFF" if wcag_contrast("FFFFFF", hx) >= wcag_contrast("111111", hx) else "#111111"
            mark = "*" if (g == "primary" and st == eva.seed_step) else ""
            dr.text((x + 8, y + 8), f"{st}{mark}", fill=txt_c, font=font)
            dr.text((x + 8, y + 32), f"#{hx}", fill=txt_c, font=font)
        y += cell_h
    y += 30
    dr.text((pad, y + cell_h // 2 - 9), "charts", fill=ink, font=font)
    for j, hx in enumerate(pal.chart_series):
        x = pad + label_w + j * cell_w
        dr.rectangle([x, y, x + cell_w - 4, y + cell_h - 4], fill="#" + pal.card_bg, outline="#" + pal.card_border)
        dr.rectangle([x + 10, y + 10, x + cell_w - 14, y + cell_h - 14], fill="#" + hx)
    out = Path(out_png)
    out.parent.mkdir(parents=True, exist_ok=True)
    im.save(out)
    return out

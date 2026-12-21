"""High-DPI 2x-supersampled domain artwork, 3D holographic HUD assets, and scientific composite figures."""
from __future__ import annotations

import io
import math
from typing import Any

import numpy as np
from PIL import Image, ImageDraw, ImageFilter, ImageFont

from ..ooxml.typography import resolve_font_path
from ..palettes import Palette, clamp_hex, hex_to_oklch, mix_hex, oklch_to_hex

_VIS_CACHE: dict[tuple, bytes] = {}


def _rgb(hex_val: str) -> tuple[int, int, int]:
    h = clamp_hex(hex_val)
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _rgba(hex_val: str, alpha: int = 255) -> tuple[int, int, int, int]:
    r, g, b = _rgb(hex_val)
    return (r, g, b, max(0, min(255, alpha)))


def _lerp_c(c1: tuple[int, ...], c2: tuple[int, ...], t: float) -> tuple[int, ...]:
    t = max(0.0, min(1.0, t))
    return tuple(round(a + (b - a) * t) for a, b in zip(c1, c2))


# Windows -> Linux (Noto Sans CJK) -> macOS (PingFang); PIL's default font is the last resort.
_SYSTEM_FONT_FALLBACKS = (
    r"C:\Windows\Fonts\msyh.ttc",
    r"C:\Windows\Fonts\arial.ttf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/google-noto-cjk/NotoSansCJK-Regular.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
)
_SYSTEM_FONT_FALLBACKS_BOLD = (
    r"C:\Windows\Fonts\msyhbd.ttc",
    r"C:\Windows\Fonts\arialbd.ttf",
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
    "/usr/share/fonts/google-noto-cjk/NotoSansCJK-Bold.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
)


def _load_pil_font(px: int, bold: bool = True) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = (
        ["HarmonyOS Sans SC Bold", "Source Han Sans CN Bold", "Microsoft YaHei"]
        if bold
        else ["HarmonyOS Sans SC", "Source Han Sans CN", "Microsoft YaHei"]
    )
    for name in candidates:
        p = resolve_font_path(name, bold=bold)
        if p and p.is_file():
            try:
                return ImageFont.truetype(str(p), px)
            except OSError:
                continue
    for sys_p in _SYSTEM_FONT_FALLBACKS_BOLD if bold else _SYSTEM_FONT_FALLBACKS:
        try:
            return ImageFont.truetype(sys_p, px)
        except OSError:
            continue
    return ImageFont.load_default()


def _vertical_grad(w: int, h: int, top: tuple[int, ...], bot: tuple[int, ...]) -> Image.Image:
    mode = "RGBA" if len(top) == 4 else "RGB"
    strip = Image.new(mode, (1, max(1, h)))
    px = strip.load()
    denom = max(1, h - 1)
    for y in range(h):
        px[0, y] = _lerp_c(top, bot, y / denom)
    return strip.resize((w, h), Image.Resampling.BILINEAR)


def _set_bg_grad(canvas: Image.Image, top: tuple[int, ...], bot: tuple[int, ...]) -> None:
    grad = _vertical_grad(canvas.size[0], canvas.size[1], top, bot)
    if canvas.mode != "RGBA":
        canvas.paste(grad.convert(canvas.mode))
    else:
        canvas.alpha_composite(grad)


def _add_radial_glow(canvas: Image.Image, cx: int, cy: int, rad: int, color: str, peak_alpha: int = 135) -> None:
    if rad <= 2:
        return
    ov = Image.new("RGBA", canvas.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(ov)
    r0, g0, b0 = _rgb(color)
    steps = 14
    for i in range(steps, 0, -1):
        frac = i / steps
        rr = max(1, round(rad * frac))
        al = round(peak_alpha * ((1.0 - frac * 0.88) ** 1.7) / 3.4)
        d.ellipse([cx - rr, cy - rr, cx + rr, cy + rr], fill=(r0, g0, b0, min(255, al)))
    ov = ov.filter(ImageFilter.GaussianBlur(max(2, rad // 8)))
    if canvas.mode != "RGBA":
        base = canvas.convert("RGBA")
        base.alpha_composite(ov)
        canvas.paste(base.convert(canvas.mode))
    else:
        canvas.alpha_composite(ov)


def _supersampled_png_or_jpg(
    w: int, h: int, draw_fn: Any, *, rgba: bool = False, scale: int = 2, jpeg: bool = False,
) -> bytes:
    sw, sh = max(2, w * scale), max(2, h * scale)
    if rgba:
        img = Image.new("RGBA", (sw, sh), (0, 0, 0, 0))
        draw = ImageDraw.Draw(img)
    else:
        # RGB canvas with "RGBA" drawer Porter-Duff blends translucent overlays without dropping alpha.
        img = Image.new("RGB", (sw, sh), (255, 255, 255))
        draw = ImageDraw.Draw(img, "RGBA")
    draw_fn(img, draw, sw, sh, scale)
    out = img.resize((w, h), Image.Resampling.LANCZOS)
    bio = io.BytesIO()
    if jpeg and not rgba:
        out.save(bio, format="JPEG", quality=92, optimize=True)
    else:
        out.save(bio, format="PNG", optimize=False)
    return bio.getvalue()


def _iso_prism(
    draw: ImageDraw.ImageDraw, cx: float, cy: float, rx: float, ry: float, hz: float,
    top_rgba: tuple[int, int, int, int], left_rgba: tuple[int, int, int, int],
    right_rgba: tuple[int, int, int, int], edge_rgba: tuple[int, int, int, int], width: int = 2,
) -> None:
    top_pts = [(cx, cy - ry), (cx + rx, cy), (cx, cy + ry), (cx - rx, cy)]
    left_pts = [(cx - rx, cy), (cx, cy + ry), (cx, cy + ry + hz), (cx - rx, cy + hz)]
    right_pts = [(cx, cy + ry), (cx + rx, cy), (cx + rx, cy + hz), (cx, cy + ry + hz)]
    draw.polygon(left_pts, fill=left_rgba)
    draw.polygon(right_pts, fill=right_rgba)
    draw.polygon(top_pts, fill=top_rgba)
    for poly in (left_pts, right_pts, top_pts):
        draw.line(poly + [poly[0]], fill=edge_rgba, width=width)


# ---------------------------------------------------------------------------
# 1. Stage Wallpapers & HUD Overlays (1920x1080 M0 / M4 / M5)
# ---------------------------------------------------------------------------

def render_cyber_stage_wallpaper(palette: Palette, size: tuple[int, int] = (1920, 1080), variant: int = 0) -> bytes:
    """High-DPI 3D perspective horizon grid + volumetric glow cosmic cyber backdrop."""
    ck = ("cyber_v21", palette.stage_bg, palette.primary, palette.accent, size, variant)
    if ck in _VIS_CACHE:
        return _VIS_CACHE[ck]
    top_c = mix_hex(palette.dark, palette.stage_bg, 0.35)
    bot_c = mix_hex(palette.stage_bg, palette.primary, 0.32)

    def _draw(img: Image.Image, draw: ImageDraw.ImageDraw, sw: int, sh: int, sc: int) -> None:
        _set_bg_grad(img, _rgb(top_c), _rgb(bot_c))
        _add_radial_glow(img, int(sw * 0.80), int(sh * 0.16), int(sw * 0.42), palette.accent, peak_alpha=125)
        _add_radial_glow(img, int(sw * 0.18), int(sh * 0.85), int(sw * 0.36), palette.primary, peak_alpha=140)
        if variant == 1:
            _add_radial_glow(img, int(sw * 0.50), int(sh * 0.96), int(sw * 0.48), palette.accent, peak_alpha=95)

        d = ImageDraw.Draw(img, "RGBA")
        # Subtle orthogonal blueprint grid across stage (cleanly blended onto RGB)
        grid_c = _rgba(palette.accent, 16)
        step = 68 * sc
        for gx in range(0, sw, step):
            d.line([(gx, 0), (gx, sh)], fill=grid_c, width=sc)
        for gy in range(0, sh, step):
            d.line([(0, gy), (sw, gy)], fill=grid_c, width=sc)

        # 3D perspective horizon plane in bottom 36% of stage
        hy = int(sh * 0.64)
        vx = int(sw * (0.50 if variant != 2 else 0.72))
        persp_c = _rgba(palette.accent, 48)
        for k in range(-14, 15):
            bx = int(vx + k * (sw * 0.115))
            tx = int(vx + (bx - vx) * 0.18)
            d.line([(tx, hy), (bx, sh)], fill=persp_c, width=max(1, sc))
        for j in range(1, 9):
            frac = (j / 8.0) ** 1.75
            py = int(hy + frac * (sh - hy))
            al = int(20 + 44 * frac)
            d.line([(0, py), (sw, py)], fill=_rgba(palette.highlight, al), width=max(1, sc))

        # Horizon glowing band
        d.line([(0, hy), (sw, hy)], fill=_rgba(palette.accent, 58), width=2 * sc)

    out = _supersampled_png_or_jpg(size[0], size[1], _draw, rgba=False, scale=1, jpeg=True)
    _VIS_CACHE[ck] = out
    return out


def render_holographic_pedestal_rgba(palette: Palette, size: tuple[int, int] = (560, 260), tiers: int = 3) -> bytes:
    """Transparent RGBA glowing 3-tier isometric glass/crystal pedestal + orbital ring (M5 asset)."""
    ck = ("ped", palette.primary, palette.accent, size, tiers)
    if ck in _VIS_CACHE:
        return _VIS_CACHE[ck]
    def _draw(img: Image.Image, draw: ImageDraw.ImageDraw, sw: int, sh: int, sc: int) -> None:
        cx, base_y = sw * 0.5, sh * 0.70
        _add_radial_glow(img, int(cx), int(base_y * 0.90), int(sw * 0.36), palette.accent, peak_alpha=155)
        d = ImageDraw.Draw(img, "RGBA")

        # Floor concentric orbital ellipses
        for mult, al in ((0.44, 70), (0.37, 130), (0.29, 170)):
            rx_r = sw * mult
            ry_r = rx_r * 0.25
            d.ellipse([cx - rx_r, base_y - ry_r * 0.4, cx + rx_r, base_y + ry_r * 1.4], outline=_rgba(palette.accent, al), width=2 * sc)

        # Stacked translucent isometric crystal slabs
        for t in range(tiers):
            frac = 1.0 - t * 0.12
            rx = sw * 0.33 * frac
            ry = rx * 0.28
            hz = 14.0 * sc
            slab_y = base_y - t * (hz * 1.35) - ry * 0.25
            top_c = _rgba(mix_hex(palette.accent, "FFFFFF", 0.18 + t * 0.10), 175 if t == tiers - 1 else 135)
            left_c = _rgba(palette.primary, 210)
            right_c = _rgba(mix_hex(palette.primary, palette.accent, 0.45), 195)
            edge_c = _rgba(mix_hex(palette.accent, "FFFFFF", 0.55), 235)
            _iso_prism(d, cx, slab_y, rx, ry, hz, top_c, left_c, right_c, edge_c, width=max(2, sc))

        # Top glowing upward chevron accents
        arr_y = base_y - tiers * 19 * sc
        for dx in (-sw * 0.27, sw * 0.27):
            for row in range(2):
                ay = arr_y + row * 12 * sc
                d.line([(cx + dx - 10 * sc, ay + 6 * sc), (cx + dx, ay), (cx + dx + 10 * sc, ay + 6 * sc)], fill=_rgba(palette.accent, 210), width=2 * sc)

    out = _supersampled_png_or_jpg(size[0], size[1], _draw, rgba=True, scale=2)
    _VIS_CACHE[ck] = out
    return out


def render_hud_edge_flare_rgba(palette: Palette, size: tuple[int, int] = (640, 48)) -> bytes:
    """Transparent RGBA crisp horizontal optical flare streak for glass HUD borders."""
    ck = ("flare", palette.accent, size)
    if ck in _VIS_CACHE:
        return _VIS_CACHE[ck]
    def _draw(img: Image.Image, draw: ImageDraw.ImageDraw, sw: int, sh: int, sc: int) -> None:
        cy = sh // 2
        _add_radial_glow(img, sw // 2, cy, sw // 3, palette.accent, peak_alpha=180)
        d = ImageDraw.Draw(img, "RGBA")
        rad_x = max(1.0, sw / 3.0)
        for dx in range(-(sw // 3), (sw // 3) + 1, 2 * sc):
            t = max(0.0, 1.0 - abs(dx) / rad_x)
            al = int(245 * (t ** 1.8))
            d.ellipse([sw // 2 + dx - 3 * sc, cy - 2 * sc, sw // 2 + dx + 3 * sc, cy + 2 * sc], fill=_rgba("FFFFFF", al))

    out = _supersampled_png_or_jpg(size[0], size[1], _draw, rgba=True, scale=1)
    _VIS_CACHE[ck] = out
    return out


# ---------------------------------------------------------------------------
# 2. Hero & Card Domain Illustrations (M3 High-DPI Slots)
# ---------------------------------------------------------------------------

def render_3d_hero_illustration(
    palette: Palette, topic: str, subtitle: str = "", size: tuple[int, int] = (1200, 960),
) -> bytes:
    """2x-supersampled topic-adaptive isometric 3D flagship centerpiece illustration."""
    txt = f"{topic} {subtitle}".lower()
    is_chip = any(k in txt for k in ("芯片", "硅光", "光电", "ai", "算力", "cpo", "光互连", "半导体", "photonics", "silicon", "chip"))
    is_bio = any(k in txt for k in ("纳米", "肿瘤", "胶质瘤", "生物", "医疗", "细胞", "nano", "bio", "med", "cell"))

    def _draw(img: Image.Image, draw: ImageDraw.ImageDraw, sw: int, sh: int, sc: int) -> None:
        _set_bg_grad(img, _rgb(mix_hex(palette.dark, palette.primary, 0.25)), _rgb(mix_hex(palette.stage_bg, palette.accent, 0.20)))
        is_portrait = sh >= sw
        cx = sw * 0.50
        cy = sh * (0.58 if is_portrait else 0.54)
        _add_radial_glow(img, int(cx), int(cy), int(sw * 0.48), palette.accent, peak_alpha=185)
        _add_radial_glow(img, int(cx), int(sh * 0.25), int(sw * 0.34), palette.highlight, peak_alpha=135)

        d = ImageDraw.Draw(img, "RGBA")
        # Fine perspective blueprint mesh behind centerpiece
        for k in range(-9, 10):
            d.line([(cx + k * 70 * sc, sh * 0.58), (cx + k * 140 * sc, sh)], fill=_rgba(palette.accent, 42), width=sc)
        for r_idx in range(1, 7):
            yy = sh * 0.60 + (r_idx / 6.0) ** 1.6 * (sh * 0.40)
            d.line([(0, yy), (sw, yy)], fill=_rgba(palette.accent, 36 + r_idx * 9), width=sc)

        # Base concentric telemetry rings
        for rx_m, al in ((0.42, 95), (0.35, 145), (0.28, 200)):
            rx, ry = sw * rx_m, sw * rx_m * 0.33
            d.ellipse([cx - rx, cy + sh * 0.14 - ry, cx + rx, cy + sh * 0.14 + ry], outline=_rgba(palette.accent, al), width=2 * sc)

        if is_bio:
            # 3D multi-shell nanoparticle / molecular core + outer ligand satellites
            rad = sw * 0.24
            for shell_f, col, al in ((1.18, palette.primary, 90), (1.0, palette.accent, 140), (0.72, palette.highlight, 180)):
                sr = rad * shell_f
                d.ellipse([cx - sr, cy - sr, cx + sr, cy + sr], fill=_rgba(col, al), outline=_rgba("FFFFFF", 180), width=2 * sc)
            _add_radial_glow(img, int(cx - rad * 0.25), int(cy - rad * 0.25), int(rad * 0.55), "FFFFFF", peak_alpha=190)
            for ang in range(0, 360, 45):
                ar = math.radians(ang)
                sx, sy = cx + math.cos(ar) * rad * 1.48, cy + math.sin(ar) * rad * 1.15
                d.line([(cx + math.cos(ar) * rad * 0.9, cy + math.sin(ar) * rad * 0.8), (sx, sy)], fill=_rgba(palette.accent, 180), width=3 * sc)
                d.ellipse([sx - 18 * sc, sy - 18 * sc, sx + 18 * sc, sy + 18 * sc], fill=_rgba(palette.highlight, 220), outline=_rgba("FFFFFF", 220), width=2 * sc)
        else:
            # 2.5D Isometric Multi-Die Wafer / Photonic Interposer + Upper Holographic Canopy
            _iso_prism(
                d, cx, cy + 44 * sc, sw * 0.36, sh * 0.18, 36 * sc,
                _rgba(mix_hex(palette.card_bg, palette.primary, 0.55), 235),
                _rgba(palette.primary, 240),
                _rgba(mix_hex(palette.primary, palette.accent, 0.35), 235),
                _rgba(palette.accent, 230), width=2 * sc,
            )
            sub_offsets = [(-0.125, -0.04, palette.accent), (0.125, -0.04, palette.primary), (0.0, 0.04, palette.highlight)]
            die_tops: list[tuple[float, float]] = []
            for dx, dy, col in sub_offsets:
                sx, sy = cx + dx * sw, cy + dy * sh
                _iso_prism(
                    d, sx, sy, sw * 0.105, sh * 0.056, 30 * sc,
                    _rgba(mix_hex(col, "FFFFFF", 0.25), 240),
                    _rgba(palette.primary, 245),
                    _rgba(col, 235),
                    _rgba("FFFFFF", 225), width=2 * sc,
                )
                die_tops.append((sx, sy - sh * 0.03))
            # Glowing high-speed optical waveguide traces radiating to edge ports
            if is_chip:
                for p_idx in range(-4, 5):
                    ox = cx + p_idx * 44 * sc
                    oy = cy + 72 * sc + abs(p_idx) * 14 * sc
                    d.line([(cx, cy + 20 * sc), (ox, oy)], fill=_rgba("FFFFFF", 200), width=2 * sc)
                    d.line([(cx, cy + 20 * sc), (ox, oy)], fill=_rgba(palette.accent, 220), width=4 * sc)
                    d.ellipse([ox - 7 * sc, oy - 7 * sc, ox + 7 * sc, oy + 7 * sc], fill=_rgba(palette.highlight, 255))

            # Rising vertical optical data-beams to upper holographic glass routing plane
            canopy_y = cy - sh * (0.28 if is_portrait else 0.20)
            for sx, sy in die_tops:
                d.line([(sx, sy), (sx, canopy_y + 10 * sc)], fill=_rgba(palette.accent, 145), width=2 * sc)
                d.ellipse([sx - 5 * sc, canopy_y + 5 * sc, sx + 5 * sc, canopy_y + 15 * sc], fill=_rgba("FFFFFF", 220))
            _iso_prism(
                d, cx, canopy_y, sw * 0.25, sh * 0.10, 12 * sc,
                _rgba(palette.accent, 58), _rgba(palette.primary, 82), _rgba(palette.accent, 75),
                _rgba(palette.accent, 210), width=2 * sc,
            )
            # Concentric HUD radar crown rings + corner reticle ticks
            for r_mult, al in ((0.30, 95), (0.22, 165)):
                rx_h, ry_h = sw * r_mult, sh * (r_mult * 0.30)
                d.ellipse([cx - rx_h, canopy_y - ry_h, cx + rx_h, canopy_y + ry_h], outline=_rgba(palette.highlight, al), width=2 * sc)
            if is_portrait:
                top_cy = sh * 0.14
                top_rx = sw * 0.24
                d.arc([cx - top_rx, top_cy - top_rx * 0.42, cx + top_rx, top_cy + top_rx * 0.42], start=195, end=345, fill=_rgba(palette.accent, 160), width=2 * sc)

        # Clean corner HUD reticle brackets
        m = 26 * sc
        arm = 28 * sc
        for cx_b, cy_b, sx_b, sy_b in ((m, m, 1, 1), (sw - m, m, -1, 1), (m, sh - m, 1, -1), (sw - m, sh - m, -1, -1)):
            d.line([(cx_b, cy_b), (cx_b + sx_b * arm, cy_b)], fill=_rgba(palette.accent, 180), width=2 * sc)
            d.line([(cx_b, cy_b), (cx_b, cy_b + sy_b * arm)], fill=_rgba(palette.accent, 180), width=2 * sc)

    return _supersampled_png_or_jpg(size[0], size[1], _draw, rgba=False, scale=2, jpeg=True)


def render_3d_card_vignette(palette: Palette, title: str, body: str, idx: int, size: tuple[int, int] = (680, 380)) -> bytes:
    """High-DPI HUD sub-window visual for 3D Bento / Process / Showcase cards (4 distinct visual modes)."""
    mode_i = idx % 4

    def _draw(img: Image.Image, draw: ImageDraw.ImageDraw, sw: int, sh: int, sc: int) -> None:
        _set_bg_grad(img, _rgb(mix_hex(palette.dark, palette.card_bg, 0.60)), _rgb(mix_hex(palette.primary, palette.stage_bg, 0.50)))
        cx, cy = sw * 0.50, sh * 0.52
        _add_radial_glow(img, int(cx), int(cy), int(sw * 0.36), palette.accent, peak_alpha=155)
        d = ImageDraw.Draw(img, "RGBA")

        for gx in range(0, sw, 42 * sc):
            d.line([(gx, 0), (gx, sh)], fill=_rgba(palette.accent, 22), width=sc)
        for gy in range(0, sh, 42 * sc):
            d.line([(0, gy), (sw, gy)], fill=_rgba(palette.accent, 22), width=sc)

        if mode_i == 0:
            # Isometric multi-module stack
            for layer in range(3):
                _iso_prism(
                    d, cx, cy + (1 - layer) * 38 * sc, sw * (0.26 - layer * 0.03), sh * 0.16, 18 * sc,
                    _rgba(palette.accent if layer == 2 else palette.primary, 190),
                    _rgba(palette.primary, 220),
                    _rgba(mix_hex(palette.primary, palette.accent, 0.5), 220),
                    _rgba("FFFFFF", 200), width=2 * sc,
                )
        elif mode_i == 1:
            # High-precision multi-channel waveform
            pts_a, pts_b = [], []
            for x in range(int(sw * 0.08), int(sw * 0.92), 6 * sc):
                t = (x - sw * 0.08) / (sw * 0.84)
                ya = cy - math.sin(t * math.pi * 4.5) * (sh * 0.25) * math.exp(-((t - 0.52) ** 2) * 5.0)
                yb = cy + 16 * sc - math.cos(t * math.pi * 3.0) * (sh * 0.16)
                pts_a.append((x, ya))
                pts_b.append((x, yb))
            if len(pts_b) > 1:
                d.line(pts_b, fill=_rgba(palette.highlight, 180), width=3 * sc)
            if len(pts_a) > 1:
                d.line(pts_a, fill=_rgba(palette.accent, 240), width=4 * sc)
                d.ellipse([pts_a[len(pts_a)//2][0] - 8 * sc, pts_a[len(pts_a)//2][1] - 8 * sc,
                           pts_a[len(pts_a)//2][0] + 8 * sc, pts_a[len(pts_a)//2][1] + 8 * sc], fill=_rgba("FFFFFF", 245))
        elif mode_i == 2:
            # Concentric radar & vector nodes
            for rr_m in (0.34, 0.23, 0.12):
                rr = sh * rr_m * 1.4
                d.ellipse([cx - rr, cy - rr, cx + rr, cy + rr], outline=_rgba(palette.accent, 130), width=2 * sc)
            for k in range(6):
                a = math.radians(k * 60 + 25)
                px = cx + math.cos(a) * sh * 0.34 * 1.4
                py = cy + math.sin(a) * sh * 0.34 * 1.4
                d.line([(cx, cy), (px, py)], fill=_rgba(palette.accent, 140), width=2 * sc)
                d.ellipse([px - 9 * sc, py - 9 * sc, px + 9 * sc, py + 9 * sc], fill=_rgba(palette.highlight, 235), outline=_rgba("FFFFFF", 220), width=sc)
        else:
            # Dual-bar throughput telemetry gauges
            for b_idx, frac in enumerate((0.42, 0.58, 0.74, 0.92)):
                bx = sw * 0.16 + b_idx * (sw * 0.185)
                bw = sw * 0.10
                bh = sh * 0.58 * frac
                col = palette.accent if b_idx == 3 else mix_hex(palette.primary, palette.accent, 0.25 * b_idx)
                d.rounded_rectangle([bx, sh * 0.80 - bh, bx + bw, sh * 0.80], radius=6 * sc, fill=_rgba(col, 225), outline=_rgba("FFFFFF", 180), width=sc)

        d.line([(0, sh - 2 * sc), (sw, sh - 2 * sc)], fill=_rgba(palette.accent, 180), width=3 * sc)

    return _supersampled_png_or_jpg(size[0], size[1], _draw, rgba=False, scale=2, jpeg=True)


# ---------------------------------------------------------------------------
# 3. Academic Scientific Stage Wallpapers, Banners & Composite Figures
# ---------------------------------------------------------------------------

def render_scientific_stage_wallpaper(palette: Palette, size: tuple[int, int] = (1920, 1080), variant: int = 0) -> bytes:
    """Clean scholarly light paper backdrop with delicate lower-corner watercolor washes & lattice."""
    ck = ("scistg_v21", palette.stage_bg, palette.primary, palette.accent, size, variant)
    if ck in _VIS_CACHE:
        return _VIS_CACHE[ck]
    top_c = palette.stage_bg
    bot_c = mix_hex(palette.stage_bg, palette.stage_bg_alt, 0.85)

    def _draw(img: Image.Image, draw: ImageDraw.ImageDraw, sw: int, sh: int, sc: int) -> None:
        _set_bg_grad(img, _rgb(top_c), _rgb(bot_c))
        _add_radial_glow(img, int(sw * 0.92), int(sh * 0.14), int(sw * 0.36), palette.accent, peak_alpha=30)
        _add_radial_glow(img, int(sw * 0.08), int(sh * 0.88), int(sw * 0.32), palette.primary, peak_alpha=24)

        d = ImageDraw.Draw(img, "RGBA")
        # Gentle subtle corner ribbon in bottom band only (never slicing across headers or tables)
        for k in range(3):
            pts = []
            for x in range(0, sw + 40, 32 * sc):
                y = sh * (0.86 + k * 0.03) + math.sin(x / (sw * 0.32) + k * 0.65) * (22 * sc)
                pts.append((x, y))
            d.line(pts, fill=_rgba(palette.primary, 10), width=2 * sc)

        # Subtle low-alpha hexagonal watermark in bottom corner
        ox, oy = sw * (0.91 if variant == 0 else 0.09), sh * 0.84
        rad = 38 * sc
        for dx_i in (-1, 0, 1):
            for dy_i in (-1, 0, 1):
                hx = ox + dx_i * rad * 1.65 + (rad * 0.82 if dy_i % 2 else 0)
                hy = oy + dy_i * rad * 1.45
                poly = [(hx + math.cos(math.radians(60 * a + 30)) * rad, hy + math.sin(math.radians(60 * a + 30)) * rad) for a in range(6)]
                d.polygon(poly, outline=_rgba(palette.primary, 12), width=sc)

    out = _supersampled_png_or_jpg(size[0], size[1], _draw, rgba=False, scale=1, jpeg=True)
    _VIS_CACHE[ck] = out
    return out


def render_scientific_cover_banner(palette: Palette, size: tuple[int, int] = (1920, 480)) -> bytes:
    """Deep textured academic cover banner matching top NSFC & Science Award decks."""
    ck = ("sciban_v21", palette.primary, palette.accent, size)
    if ck in _VIS_CACHE:
        return _VIS_CACHE[ck]
    c_top = palette.primary
    c_bot = mix_hex(palette.primary, palette.dark, 0.35)

    def _draw(img: Image.Image, draw: ImageDraw.ImageDraw, sw: int, sh: int, sc: int) -> None:
        _set_bg_grad(img, _rgb(c_top), _rgb(c_bot))
        _add_radial_glow(img, int(sw * 0.78), int(sh * 0.40), int(sw * 0.44), palette.accent, peak_alpha=95)
        d = ImageDraw.Draw(img, "RGBA")
        # Soft low-alpha academic grid & subtle geometric constellation (properly alpha-blended)
        for gx in range(0, sw, 72 * sc):
            d.line([(gx, 0), (gx, sh)], fill=_rgba("FFFFFF", 14), width=sc)
        for gy in range(0, sh, 72 * sc):
            d.line([(0, gy), (sw, gy)], fill=_rgba("FFFFFF", 14), width=sc)

        nodes = [(sw * (0.64 + 0.08 * k), sh * (0.24 + ((k * 37) % 52) / 100.0)) for k in range(5)]
        for i in range(len(nodes)):
            for j in range(i + 1, len(nodes)):
                d.line([nodes[i], nodes[j]], fill=_rgba(palette.accent, 42), width=2 * sc)
            nx, ny = nodes[i]
            d.ellipse([nx - 5 * sc, ny - 5 * sc, nx + 5 * sc, ny + 5 * sc], fill=_rgba("FFFFFF", 95))

    out = _supersampled_png_or_jpg(size[0], size[1], _draw, rgba=False, scale=2, jpeg=True)
    _VIS_CACHE[ck] = out
    return out


def render_scientific_composite_figure(
    palette: Palette,
    *,
    title: str = "",
    nodes: list[dict] | None = None,
    series_labels: list[str] | None = None,
    size: tuple[int, int] = (1160, 820),
) -> bytes:
    """Publication-grade 3-panel Nature/NSFC scientific composite figure (Panels A, B, C)."""
    def _draw(img: Image.Image, draw: ImageDraw.ImageDraw, sw: int, sh: int, sc: int) -> None:
        _set_bg_grad(img, _rgb("FFFFFF"), _rgb(mix_hex("FFFFFF", palette.stage_bg_alt, 0.65)))
        d = ImageDraw.Draw(img, "RGBA")
        f_panel = _load_pil_font(26 * sc, bold=True)
        f_lbl = _load_pil_font(15 * sc, bold=True)
        f_sm = _load_pil_font(12 * sc, bold=False)

        pad = 22 * sc
        gap = 18 * sc
        pw_l = int((sw - pad * 2 - gap) * 0.48)
        px_r = pad + pw_l + gap
        pw_r = sw - px_r - pad
        ph_full = sh - pad * 2
        ph_half = int((ph_full - gap) * 0.49)

        # Panel boxes A (left), B (top right), C (bottom right)
        boxes = {
            "A": (pad, pad, pad + pw_l, pad + ph_full),
            "B": (px_r, pad, px_r + pw_r, pad + ph_half),
            "C": (px_r, pad + ph_half + gap, px_r + pw_r, pad + ph_full),
        }
        for key, (x0, y0, x1, y1) in boxes.items():
            d.rounded_rectangle([x0, y0, x1, y1], radius=10 * sc, fill=_rgba("FFFFFF", 252), outline=_rgba(palette.card_border, 255), width=2 * sc)
            d.text((x0 + 14 * sc, y0 + 10 * sc), key, font=f_panel, fill=_rgb(palette.primary))

        # --- Panel A: Core-Shell Transport & Catalysis Schematic ---
        ax0, ay0, ax1, ay1 = boxes["A"]
        acx = (ax0 + ax1) * 0.5
        acy = ay0 + (ay1 - ay0) * 0.50
        rad = min(ax1 - ax0, ay1 - ay0) * 0.30
        d.ellipse([acx - rad * 1.18, acy - rad * 1.18, acx + rad * 1.18, acy + rad * 1.18],
                  fill=_rgba(mix_hex("FFFFFF", palette.accent, 0.14), 255), outline=_rgba(palette.accent, 215), width=3 * sc)
        d.ellipse([acx - rad * 0.85, acy - rad * 0.85, acx + rad * 0.85, acy + rad * 0.85],
                  fill=_rgba(mix_hex("FFFFFF", palette.primary, 0.16), 255), outline=_rgba(palette.primary, 240), width=3 * sc)
        d.ellipse([acx - rad * 0.44, acy - rad * 0.44, acx + rad * 0.44, acy + rad * 0.44],
                  fill=_rgba(palette.primary, 238), outline=_rgba("FFFFFF", 240), width=2 * sc)
        node_lbls = [str(n.get("title") or "")[:9] for n in (nodes or [])][:4] or ["Target Binding", "Catalysis", "ROS Burst", "Remodeling"]
        angles = (-128, -52, 52, 128)
        for idx_n, ang in enumerate(angles):
            ar = math.radians(ang)
            nx = acx + math.cos(ar) * rad * 1.24
            ny = acy + math.sin(ar) * rad * 1.24
            col = palette.accent if idx_n % 2 else palette.highlight
            d.line([(acx + math.cos(ar) * rad * 0.50, acy + math.sin(ar) * rad * 0.50), (nx, ny)], fill=_rgba(col, 220), width=3 * sc)
            d.ellipse([nx - 13 * sc, ny - 13 * sc, nx + 13 * sc, ny + 13 * sc], fill=_rgba(col, 248), outline=_rgba("FFFFFF", 255), width=2 * sc)
            lbl = node_lbls[idx_n] if idx_n < len(node_lbls) else ""
            if lbl:
                tb = d.textbbox((0, 0), lbl, font=f_sm)
                tw = (tb[2] - tb[0]) + 18 * sc
                th = (tb[3] - tb[1]) + 10 * sc
                lx = max(ax0 + 10 * sc, min(ax1 - tw - 10 * sc, nx - tw * 0.5))
                ly = ny - th - 16 * sc if math.sin(ar) < 0 else ny + 16 * sc
                d.rounded_rectangle([lx, ly, lx + tw, ly + th], radius=6 * sc, fill=_rgba(palette.stage_bg_alt, 245), outline=_rgba(palette.card_border, 255), width=max(1, sc))
                d.text((lx + 9 * sc, ly + 4 * sc), lbl, font=f_sm, fill=_rgb(palette.text_main))
        sb_x1, sb_y = ax1 - 24 * sc, ay1 - 26 * sc
        sb_x0 = sb_x1 - 76 * sc
        d.line([(sb_x0, sb_y), (sb_x1, sb_y)], fill=_rgb(palette.dark), width=4 * sc)
        d.text((sb_x0 + 14 * sc, sb_y - 20 * sc), "50 nm", font=f_sm, fill=_rgb(palette.dark))
        d.text((ax0 + 48 * sc, ay0 + 16 * sc), "Core-Shell Transport & Catalysis", font=f_lbl, fill=_rgb(palette.text_main))

        # --- Panel B: High-Resolution Smooth 2D Spatial Efficiency Heatmap + Iso-Contours ---
        bx0, by0, bx1, by1 = boxes["B"]
        d.text((bx0 + 48 * sc, by0 + 15 * sc), "Spatial Efficiency Field (2D)", font=f_lbl, fill=_rgb(palette.text_main))
        hx0, hy0, hx1, hy1 = int(bx0 + 48 * sc), int(by0 + 48 * sc), int(bx1 - 64 * sc), int(by1 - 32 * sc)
        cols_g, rows_g = 64, 36
        c_low = _rgb(mix_hex(palette.primary, "0F172A", 0.35))
        c_mid = _rgb(palette.accent)
        c_hi = _rgb(palette.highlight)
        hm_grid = Image.new("RGB", (cols_g, rows_g))
        hm_px = hm_grid.load()
        for r in range(rows_g):
            for c in range(cols_g):
                u = c / (cols_g - 1)
                v = r / (rows_g - 1)
                val = 0.22 + 0.74 * math.exp(-(((u - 0.68) ** 2) / 0.14 + ((v - 0.48) ** 2) / 0.22))
                hm_px[c, r] = _lerp_c(c_low, c_mid, val * 2.0) if val < 0.5 else _lerp_c(c_mid, c_hi, (val - 0.5) * 2.0)
        hm_smooth = hm_grid.resize((max(4, hx1 - hx0), max(4, hy1 - hy0)), Image.Resampling.BICUBIC)
        img.paste(hm_smooth, (hx0, hy0))
        d = ImageDraw.Draw(img, "RGBA")
        # Subtle Gaussian iso-contour rings around peak (0.68, 0.48)
        pkx, pky = hx0 + (hx1 - hx0) * 0.68, hy0 + (hy1 - hy0) * 0.48
        for rx_c, ry_c, al in ((0.22, 0.26, 150), (0.13, 0.16, 195)):
            erx, ery = (hx1 - hx0) * rx_c, (hy1 - hy0) * ry_c
            d.ellipse([pkx - erx, pky - ery, pkx + erx, pky + ery], outline=_rgba("FFFFFF", al), width=max(1, sc))
        d.rectangle([hx0, hy0, hx1, hy1], outline=_rgb(palette.dark), width=2 * sc)
        # Vertical Colorbar
        cb_x0, cb_x1 = hx1 + 12 * sc, hx1 + 26 * sc
        for py in range(hy0, hy1):
            frac = 1.0 - (py - hy0) / max(1, hy1 - hy0)
            col = _lerp_c(c_low, c_mid, frac * 2.0) if frac < 0.5 else _lerp_c(c_mid, c_hi, (frac - 0.5) * 2.0)
            d.line([(cb_x0, py), (cb_x1, py)], fill=(*col, 255), width=1)
        d.rectangle([cb_x0, hy0, cb_x1, hy1], outline=_rgb(palette.dark), width=sc)
        d.text((cb_x1 + 4 * sc, hy0 - 2 * sc), "1.0", font=f_sm, fill=_rgb(palette.text_muted))
        d.text((cb_x1 + 4 * sc, hy1 - 14 * sc), "0.0", font=f_sm, fill=_rgb(palette.text_muted))

        # --- Panel C: Multi-Series Quantitative Kinetic Bars + Error Bars + p<0.001 ---
        cx0, cy0, cx1, cy1 = boxes["C"]
        d.text((cx0 + 48 * sc, cy0 + 15 * sc), "Quantitative Efficacy (*** p < 0.001)", font=f_lbl, fill=_rgb(palette.text_main))
        gx0, gy0, gx1, gy1 = cx0 + 56 * sc, cy0 + 54 * sc, cx1 - 28 * sc, cy1 - 36 * sc
        d.line([(gx0, gy0), (gx0, gy1), (gx1, gy1)], fill=_rgb(palette.dark), width=2 * sc)
        bars = [
            (series_labels[0][:10] if series_labels and len(series_labels) > 0 else "Ctrl", 0.22, "94A3B8"),
            ("Free Drug", 0.44, palette.accent),
            ("Single", 0.63, palette.primary),
            (series_labels[-1][:10] if series_labels and len(series_labels) > 1 else "Proposed", 0.90, palette.highlight),
        ]
        slot_w = (gx1 - gx0) / len(bars)
        bw = slot_w * 0.52
        for bi, (blbl, frac, bhex) in enumerate(bars):
            bx = gx0 + bi * slot_w + (slot_w - bw) * 0.5
            by = gy1 - (gy1 - gy0) * frac
            d.rectangle([bx, by, bx + bw, gy1], fill=_rgba(bhex, 238), outline=_rgb(palette.dark), width=sc)
            err_h = 10 * sc + bi * 2 * sc
            emid = bx + bw * 0.5
            d.line([(emid, by - err_h), (emid, by + err_h * 0.4)], fill=_rgb(palette.dark), width=2 * sc)
            d.line([(emid - 7 * sc, by - err_h), (emid + 7 * sc, by - err_h)], fill=_rgb(palette.dark), width=2 * sc)
            d.text((bx, gy1 + 5 * sc), blbl, font=f_sm, fill=_rgb(palette.text_muted))
        b0x = gx0 + slot_w * 0.5
        b3x = gx0 + 3.5 * slot_w
        br_y = gy0 + 4 * sc
        d.line([(b0x, br_y + 10 * sc), (b0x, br_y), (b3x, br_y), (b3x, br_y + 10 * sc)], fill=_rgb(palette.primary), width=2 * sc)
        d.text(((b0x + b3x) * 0.5 - 16 * sc, br_y - 16 * sc), "***", font=f_lbl, fill=_rgb(palette.primary))

    return _supersampled_png_or_jpg(size[0], size[1], _draw, rgba=False, scale=2, jpeg=False)


def render_scientific_card_vignette(palette: Palette, title: str, idx: int, size: tuple[int, int] = (620, 300)) -> bytes:
    """Clean crisp scholarly diagram thumbnail for scientific cards (4 distinct biomedical panels)."""
    kind = idx % 4

    def _draw(img: Image.Image, draw: ImageDraw.ImageDraw, sw: int, sh: int, sc: int) -> None:
        _set_bg_grad(img, _rgb("FFFFFF"), _rgb(palette.stage_bg_alt))
        d = ImageDraw.Draw(img, "RGBA")
        # Crisp scientific axis/gridlines at subtle alpha
        for gx in range(int(sw * 0.14), int(sw * 0.90), int(sw * 0.18)):
            d.line([(gx, sh * 0.14), (gx, sh * 0.84)], fill=_rgba(palette.card_border, 90), width=sc)
        for gy in range(int(sh * 0.22), int(sh * 0.82), int(sh * 0.22)):
            d.line([(sw * 0.12, gy), (sw * 0.90, gy)], fill=_rgba(palette.card_border, 90), width=sc)

        if kind == 0:
            # Dual phospholipid bilayer transmembrane transport schematic
            for y_band, fill_c in ((0.22, palette.primary), (0.62, palette.accent)):
                by0, by1 = sh * y_band, sh * (y_band + 0.14)
                d.rounded_rectangle([sw * 0.08, by0, sw * 0.92, by1], radius=8 * sc, fill=_rgba(fill_c, 36), outline=_rgba(fill_c, 165), width=2 * sc)
                for px in range(int(sw * 0.11), int(sw * 0.90), 22 * sc):
                    d.ellipse([px - 5 * sc, by0 - 5 * sc, px + 5 * sc, by0 + 5 * sc], fill=_rgba(fill_c, 190))
                    d.ellipse([px - 5 * sc, by1 - 5 * sc, px + 5 * sc, by1 + 5 * sc], fill=_rgba(fill_c, 190))
            # Carrier trajectory curve passing transmembrane gap
            pts = [(sw * 0.14 + t * sw * 0.72, sh * (0.28 + 0.44 * (0.5 - 0.5 * math.cos(t * math.pi)))) for t in [i / 28.0 for i in range(29)]]
            d.line(pts, fill=_rgba(palette.primary, 240), width=4 * sc)
            mx, my = pts[14]
            d.ellipse([mx - 14 * sc, my - 14 * sc, mx + 14 * sc, my + 14 * sc], fill=_rgba(palette.highlight, 235), outline=_rgba("FFFFFF", 250), width=2 * sc)
            ex, ey = pts[-1]
            d.polygon([(ex + 10 * sc, ey), (ex - 8 * sc, ey - 8 * sc), (ex - 8 * sc, ey + 8 * sc)], fill=_rgba(palette.primary, 240))
        elif kind == 1:
            # Multi-series kinetic uptake curves + shaded +/- SD confidence ribbon
            ts = [i / 28.0 for i in range(29)]
            upper = [(sw * 0.12 + t * sw * 0.76, sh * 0.80 - sh * 0.58 * (1.0 - math.exp(-3.4 * t)) - sh * 0.055 * (0.4 + t)) for t in ts]
            lower = [(sw * 0.12 + t * sw * 0.76, sh * 0.80 - sh * 0.58 * (1.0 - math.exp(-3.4 * t)) + sh * 0.055 * (0.4 + t)) for t in ts]
            d.polygon(upper + list(reversed(lower)), fill=_rgba(palette.primary, 36))
            for col, amp in ((palette.primary, 0.58), (palette.accent, 0.36), (palette.highlight, 0.22)):
                pts = [(sw * 0.12 + t * sw * 0.76, sh * 0.80 - sh * amp * (1.0 - math.exp(-3.4 * t))) for t in ts]
                d.line(pts, fill=_rgba(col, 240), width=3 * sc)
                d.ellipse([pts[-1][0] - 5 * sc, pts[-1][1] - 5 * sc, pts[-1][0] + 5 * sc, pts[-1][1] + 5 * sc], fill=_rgb(col))
            d.line([(sw * 0.12, sh * 0.16), (sw * 0.12, sh * 0.80), (sw * 0.90, sh * 0.80)], fill=_rgb(palette.dark), width=2 * sc)
        elif kind == 2:
            # 4-quadrant flow-cytometry dual population cluster diagram
            qx, qy = sw * 0.14, sh * 0.14
            qw, qh = sw * 0.74, sh * 0.68
            d.line([(qx, qy), (qx, qy + qh), (qx + qw, qy + qh)], fill=_rgb(palette.dark), width=2 * sc)
            d.line([(qx + qw * 0.50, qy), (qx + qw * 0.50, qy + qh)], fill=_rgba(palette.text_muted, 140), width=sc)
            d.line([(qx, qy + qh * 0.50), (qx + qw, qy + qh * 0.50)], fill=_rgba(palette.text_muted, 140), width=sc)
            # Control cluster (bottom-left) & activated population (top-right)
            for k in range(18):
                ang = k * 1.9
                r1 = ((k % 5) + 1) * 9 * sc
                x1 = qx + qw * 0.28 + math.cos(ang) * r1 * 1.1
                y1 = qy + qh * 0.72 + math.sin(ang) * r1 * 0.75
                d.ellipse([x1 - 5 * sc, y1 - 5 * sc, x1 + 5 * sc, y1 + 5 * sc], fill=_rgba("64748B", 180))
                x2 = qx + qw * 0.73 + math.cos(ang + 0.7) * r1 * 1.2
                y2 = qy + qh * 0.28 + math.sin(ang + 0.7) * r1 * 0.85
                d.ellipse([x2 - 6 * sc, y2 - 6 * sc, x2 + 6 * sc, y2 + 6 * sc], fill=_rgba(palette.primary, 215), outline=_rgba("FFFFFF", 220), width=sc)
        else:
            # Catalytic activation-energy diagram (Uncatalyzed high barrier vs Nanozyme low-barrier cascade)
            ts = [i / 36.0 for i in range(37)]
            hi_pts = [(sw * 0.12 + t * sw * 0.76, sh * 0.76 - sh * 0.54 * math.exp(-((t - 0.45) ** 2) / 0.055) - sh * 0.16 * (1 - t)) for t in ts]
            lo_pts = [(sw * 0.12 + t * sw * 0.76, sh * 0.76 - sh * 0.25 * math.exp(-((t - 0.36) ** 2) / 0.04) - sh * 0.18 * math.exp(-((t - 0.68) ** 2) / 0.04) - sh * 0.16 * (1 - t)) for t in ts]
            for j in range(0, len(hi_pts) - 1, 2):
                d.line([hi_pts[j], hi_pts[j + 1]], fill=_rgba("94A3B8", 220), width=3 * sc)
            d.line(lo_pts, fill=_rgba(palette.primary, 245), width=4 * sc)
            pk_hi = min(hi_pts, key=lambda p: p[1])
            pk_lo = min(lo_pts, key=lambda p: p[1])
            d.line([(pk_hi[0], pk_hi[1]), (pk_hi[0], pk_lo[1])], fill=_rgba(palette.highlight, 220), width=2 * sc)
            d.ellipse([pk_lo[0] - 6 * sc, pk_lo[1] - 6 * sc, pk_lo[0] + 6 * sc, pk_lo[1] + 6 * sc], fill=_rgb(palette.accent))
            d.line([(sw * 0.12, sh * 0.16), (sw * 0.12, sh * 0.82), (sw * 0.88, sh * 0.82)], fill=_rgb(palette.dark), width=2 * sc)

    return _supersampled_png_or_jpg(size[0], size[1], _draw, rgba=False, scale=2, jpeg=False)


# ---------------------------------------------------------------------------
# 4. 4x-Supersampled 3D Chart Visual Accessories (Trend Arrow, Stage Pedestal, HUD Header)
# ---------------------------------------------------------------------------

def _horizontal_grad_masked(
    size: tuple[int, int],
    poly_pts: list[tuple[float, float]],
    stops: list[tuple[float, tuple[int, int, int, int]]],
) -> Image.Image:
    """Create a horizontal multi-stop RGBA gradient clipped cleanly to an anti-aliased polygon."""
    w, h = size
    strip = Image.new("RGBA", (max(2, w), 1))
    px = strip.load()
    denom = max(1, w - 1)
    sorted_stops = sorted(stops, key=lambda s: s[0])
    for x in range(w):
        t = x / denom
        if t <= sorted_stops[0][0]:
            px[x, 0] = sorted_stops[0][1]
        elif t >= sorted_stops[-1][0]:
            px[x, 0] = sorted_stops[-1][1]
        else:
            for i in range(len(sorted_stops) - 1):
                t0, c0 = sorted_stops[i]
                t1, c1 = sorted_stops[i + 1]
                if t0 <= t <= t1:
                    lt = (t - t0) / max(1e-6, t1 - t0)
                    px[x, 0] = _lerp_c(c0, c1, lt)
                    break
    grad = strip.resize((w, h), Image.Resampling.BILINEAR)
    mask = Image.new("L", (w, h), 0)
    ImageDraw.Draw(mask).polygon(poly_pts, fill=255)
    out = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    out.paste(grad, (0, 0), mask)
    return out


def _directional_grad_masked(
    size: tuple[int, int],
    poly_pts: list[tuple[float, float]],
    p_start: tuple[float, float],
    p_end: tuple[float, float],
    stops: list[tuple[float, tuple[int, int, int, int]]],
    *,
    mask_polys: list[list[tuple[float, float]]] | None = None,
) -> Image.Image:
    """Create a longitudinal multi-stop RGBA gradient along p_start -> p_end clipped cleanly to anti-aliased polygons."""
    w, h = size
    mask = Image.new("L", (w, h), 0)
    md = ImageDraw.Draw(mask)
    if poly_pts:
        md.polygon(poly_pts, fill=255)
    for mp in mask_polys or ():
        if len(mp) >= 3:
            md.polygon(mp, fill=255)
    bbox = mask.getbbox()
    out = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    if bbox is None:
        return out

    x0, y0, x1, y1 = bbox
    dx = float(p_end[0] - p_start[0])
    dy = float(p_end[1] - p_start[1])
    denom = max(1e-6, dx * dx + dy * dy)
    xs = np.arange(x0, x1, dtype=np.float32)[None, :] - float(p_start[0])
    ys = np.arange(y0, y1, dtype=np.float32)[:, None] - float(p_start[1])
    t = np.clip((xs * dx + ys * dy) / denom, 0.0, 1.0)

    sorted_stops = sorted(stops, key=lambda s: s[0])
    t_pts = np.array([s[0] for s in sorted_stops], dtype=np.float32)
    rgba = np.zeros((y1 - y0, x1 - x0, 4), dtype=np.uint8)
    for ch in range(4):
        c_vals = np.array([s[1][ch] for s in sorted_stops], dtype=np.float32)
        rgba[..., ch] = np.clip(np.interp(t, t_pts, c_vals), 0.0, 255.0).astype(np.uint8)

    patch = Image.fromarray(rgba)
    mask_crop = mask.crop((x0, y0, x1, y1))
    out.paste(patch, (x0, y0), mask_crop)
    return out


def render_3d_trend_arrow_rgba(
    palette: Palette,
    *,
    direction: str = "up",
    size: tuple[int, int] = (960, 420),
    start_norm: tuple[float, float] | None = None,
    end_norm: tuple[float, float] | None = None,
    c1_norm: tuple[float, float] | None = None,
    c2_norm: tuple[float, float] | None = None,
    accent_hex: str | None = None,
) -> bytes:
    """4x-supersampled C4D-style swept-wing beveled cubic-Bezier 3D glass-metallic ribbon arrow (RGBA)."""
    dir_norm = "down" if str(direction).strip().lower() == "down" else "up"
    tip_accent = clamp_hex(accent_hex) if accent_hex else clamp_hex(palette.highlight)
    sn = (round(float(start_norm[0]), 3), round(float(start_norm[1]), 3)) if start_norm is not None else None
    en = (round(float(end_norm[0]), 3), round(float(end_norm[1]), 3)) if end_norm is not None else None
    c1n = (round(float(c1_norm[0]), 3), round(float(c1_norm[1]), 3)) if c1_norm is not None else None
    c2n = (round(float(c2_norm[0]), 3), round(float(c2_norm[1]), 3)) if c2_norm is not None else None
    ck = (
        "trend_arrow_v4",
        palette.primary,
        palette.accent,
        tip_accent,
        palette.dark,
        palette.is_dark_stage,
        dir_norm,
        size,
        sn,
        en,
        c1n,
        c2n,
    )
    if ck in _VIS_CACHE:
        return _VIS_CACHE[ck]

    def _draw(img: Image.Image, draw: ImageDraw.ImageDraw, sw: int, sh: int, sc: int) -> None:
        is_dark = palette.is_dark_stage
        flip_y = dir_norm == "down"
        sc_u = sc * max(0.65, size[0] / 960.0)

        if sn is not None and en is not None:
            p0 = (sn[0] * sw, sn[1] * sh)
            p3 = (en[0] * sw, en[1] * sh)
            if c1n is not None and c2n is not None:
                p1 = (c1n[0] * sw, c1n[1] * sh)
                p2 = (c2n[0] * sw, c2n[1] * sh)
            else:
                p1 = (p0[0] + (p3[0] - p0[0]) * 0.36, p0[1] + (p3[1] - p0[1]) * 0.14)
                p2 = (p0[0] + (p3[0] - p0[0]) * 0.72, p0[1] + (p3[1] - p0[1]) * 0.48)
        else:
            def _pt(nx: float, ny: float) -> tuple[float, float]:
                return (nx * sw, (1.0 - ny if flip_y else ny) * sh)

            p0 = _pt(0.08, 0.84)
            p1 = _pt(0.36, 0.78)
            p2 = _pt(0.62, 0.48)
            p3 = _pt(0.86, 0.22)

        def _bezier(t: float) -> tuple[float, float]:
            u = 1.0 - t
            x = (u ** 3) * p0[0] + 3 * (u ** 2) * t * p1[0] + 3 * u * (t ** 2) * p2[0] + (t ** 3) * p3[0]
            y = (u ** 3) * p0[1] + 3 * (u ** 2) * t * p1[1] + 3 * u * (t ** 2) * p2[1] + (t ** 3) * p3[1]
            return (x, y)

        def _bezier_tan(t: float) -> tuple[float, float]:
            u = 1.0 - t
            dx = 3 * (u ** 2) * (p1[0] - p0[0]) + 6 * u * t * (p2[0] - p1[0]) + 3 * (t ** 2) * (p3[0] - p2[0])
            dy = 3 * (u ** 2) * (p1[1] - p0[1]) + 6 * u * t * (p2[1] - p1[1]) + 3 * (t ** 2) * (p3[1] - p2[1])
            mag = max(1e-6, math.hypot(dx, dy))
            return (dx / mag, dy / mag)

        n_samp = 128
        pts: list[tuple[float, float]] = []
        tans: list[tuple[float, float]] = []
        arc_s: list[float] = [0.0]
        for i in range(n_samp + 1):
            t = i / n_samp
            pt = _bezier(t)
            pts.append(pt)
            tans.append(_bezier_tan(t))
            if i > 0:
                arc_s.append(arc_s[-1] + math.hypot(pt[0] - pts[-2][0], pt[1] - pts[-2][1]))

        total_len = max(1.0, arc_s[-1])
        head_len = min(total_len * 0.27, 74.0 * sc_u)
        wing_span = min(total_len * 0.145, 35.0 * sc_u)
        hw_tail = 2.8 * sc_u
        hw_neck = min(14.5 * sc_u, wing_span * 0.43)

        neck_idx = max(10, n_samp - 18)
        for i in range(10, n_samp):
            if total_len - arc_s[i] <= head_len:
                neck_idx = i
                break

        tip_pt = pts[-1]
        neck_pt = pts[neck_idx]
        dx_h = tip_pt[0] - neck_pt[0]
        dy_h = tip_pt[1] - neck_pt[1]
        mag_h = max(1e-6, math.hypot(dx_h, dy_h))
        tx_e, ty_e = dx_h / mag_h, dy_h / mag_h
        nx_e, ny_e = ty_e, -tx_e
        if ny_e > 0:
            nx_e, ny_e = -nx_e, -ny_e

        top_edge: list[tuple[float, float]] = []
        bot_edge: list[tuple[float, float]] = []
        spec_spine: list[tuple[float, float]] = []
        neck_len = max(1.0, arc_s[neck_idx])
        for i in range(neck_idx + 1):
            u = arc_s[i] / neck_len
            tx_i, ty_i = tans[i]
            nx_i, ny_i = ty_i, -tx_i
            if nx_i * nx_e + ny_i * ny_e < 0:
                nx_i, ny_i = -nx_i, -ny_i
            hw = hw_tail + (hw_neck - hw_tail) * (u ** 1.12)
            cx, cy = pts[i]
            top_edge.append((cx + nx_i * hw, cy + ny_i * hw))
            bot_edge.append((cx - nx_i * hw, cy - ny_i * hw))
            if u >= 0.14:
                spec_spine.append((cx + nx_i * (hw * 0.30), cy + ny_i * (hw * 0.30)))

        # Swept-back falcon arrowhead wings for sharper competition-grade silhouette
        wing_back = head_len * 0.23
        wing_top = (
            neck_pt[0] - tx_e * wing_back + nx_e * wing_span,
            neck_pt[1] - ty_e * wing_back + ny_e * wing_span,
        )
        wing_bot = (
            neck_pt[0] - tx_e * wing_back - nx_e * wing_span,
            neck_pt[1] - ty_e * wing_back - ny_e * wing_span,
        )
        arrow_poly = top_edge + [wing_top, tip_pt, wing_bot] + list(reversed(bot_edge))

        # Soft directional energy aura around crest and arrowhead
        crest_pt = pts[int(neck_idx * 0.65)]
        head_mid = ((neck_pt[0] + tip_pt[0]) * 0.5, (neck_pt[1] + tip_pt[1]) * 0.5)
        _add_radial_glow(img, int(crest_pt[0]), int(crest_pt[1]), int(48 * sc_u), palette.accent, peak_alpha=64 if is_dark else 22)
        _add_radial_glow(img, int(head_mid[0]), int(head_mid[1]), int(60 * sc_u), tip_accent, peak_alpha=122 if is_dark else 42)
        d = ImageDraw.Draw(img, "RGBA")

        c_tail = _rgb(palette.accent)
        c_pearl = _rgb(mix_hex(palette.accent, "FFFFFF", 0.72))
        c_tip = _rgb(mix_hex(tip_accent, "FFFFFF", 0.22) if is_dark else tip_accent)
        c_wall_lo = _rgb(mix_hex(palette.primary, palette.dark, 0.62))
        c_wall_mid = _rgb(mix_hex(palette.accent, palette.dark, 0.45))
        c_wall_hi = _rgb(mix_hex(tip_accent, palette.dark, 0.44))

        # Glowing concentric launch node ring + sleek tapered wake capsules at p0
        r_launch = 7.5 * sc_u
        d.ellipse(
            [p0[0] - r_launch, p0[1] - r_launch, p0[0] + r_launch, p0[1] + r_launch],
            fill=(*c_tail, 65 if is_dark else 45),
            outline=(*c_tail, 175),
            width=max(1, int(1.6 * sc_u)),
        )
        r_core = 3.2 * sc_u
        d.ellipse(
            [p0[0] - r_core, p0[1] - r_core, p0[0] + r_core, p0[1] + r_core],
            fill=(255, 255, 255, 220),
        )
        tx0, ty0 = tans[0]
        nx0, ny0 = ty0, -tx0
        for dist_b, seg_l, whw, al_w in (
            (13.0 * sc_u, 10.5 * sc_u, 2.2 * sc_u, 130),
            (28.0 * sc_u, 8.0 * sc_u, 1.7 * sc_u, 80),
            (40.0 * sc_u, 5.5 * sc_u, 1.2 * sc_u, 40),
        ):
            wx0, wy0 = p0[0] - tx0 * dist_b, p0[1] - ty0 * dist_b
            wx1, wy1 = wx0 - tx0 * seg_l, wy0 - ty0 * seg_l
            cap_poly = [
                (wx0 + nx0 * whw, wy0 + ny0 * whw),
                (wx0 - nx0 * whw, wy0 - ny0 * whw),
                (wx1 - nx0 * whw * 0.65, wy1 - ny0 * whw * 0.65),
                (wx1 + nx0 * whw * 0.65, wy1 + ny0 * whw * 0.65),
            ]
            d.polygon(cap_poly, fill=(*c_tail, al_w if is_dark else max(30, al_w - 30)))

        # Layer 1: Unified seamless 3D extruded thickness wall
        ext_dx = -3.4 * sc_u
        ext_dy = 9.2 * sc_u

        def _shift(pt: tuple[float, float]) -> tuple[float, float]:
            return (pt[0] + ext_dx, pt[1] + ext_dy)

        ext_polys: list[list[tuple[float, float]]] = [[_shift(pt) for pt in arrow_poly]]
        for i in range(len(bot_edge) - 1):
            ext_polys.append([bot_edge[i], bot_edge[i + 1], _shift(bot_edge[i + 1]), _shift(bot_edge[i])])
        for e0, e1 in ((bot_edge[-1], wing_bot), (wing_bot, tip_pt), (wing_top, top_edge[-1])):
            ext_polys.append([e0, e1, _shift(e1), _shift(e0)])

        ext_layer = _directional_grad_masked(
            (sw, sh),
            ext_polys[0],
            p0,
            tip_pt,
            [
                (0.0, (*c_wall_lo, 20)),
                (0.16, (*c_wall_lo, 195)),
                (0.62, (*c_wall_mid, 232)),
                (0.82, (*c_wall_hi, 242)),
                (1.0, (*c_wall_hi, 248)),
            ],
            mask_polys=ext_polys[1:],
        )
        img.alpha_composite(ext_layer)

        # Layer 2: Unified top luminous beveled glass-metallic ribbon + arrowhead (pearl bridge prevents complementary RGB mud)
        top_layer = _directional_grad_masked(
            (sw, sh),
            arrow_poly,
            p0,
            tip_pt,
            [
                (0.0, (*c_tail, 75)),
                (0.16, (*c_tail, 218)),
                (0.54, (*c_tail, 244)),
                (0.72, (*c_pearl, 250)),
                (0.86, (*c_tip, 255)),
                (1.0, _rgb(mix_hex(tip_accent, "FFFFFF", 0.58)) + (255,)),
            ],
        )
        img.alpha_composite(top_layer)

        # Layer 2.5: Split-facet dark/light Shading on Lower Arrowhead Half for True 3D Diamond Head
        lower_facet = [neck_pt, tip_pt, wing_bot, bot_edge[-1]]
        facet_ov = _directional_grad_masked(
            (sw, sh),
            lower_facet,
            neck_pt,
            tip_pt,
            [
                (0.0, (*c_wall_hi, 78)),
                (1.0, (*c_wall_hi, 42)),
            ],
        )
        img.alpha_composite(facet_ov)

        # Layer 3: Specular highlight spine & crisp laser-beveled edges
        rim_ov = Image.new("RGBA", (sw, sh), (0, 0, 0, 0))
        rd = ImageDraw.Draw(rim_ov)
        if len(spec_spine) >= 2:
            spec_curve = spec_spine + [neck_pt, tip_pt]
            for i in range(len(spec_curve) - 1):
                al_sp = round(65 + 140 * (i / max(1, len(spec_curve) - 1)))
                rd.line([spec_curve[i], spec_curve[i + 1]], fill=(255, 255, 255, al_sp), width=max(2, int(2.1 * sc_u)))

        hi_rim = _rgb(mix_hex(tip_accent, "FFFFFF", 0.78))
        start_rim_i = max(1, len(top_edge) // 8)
        for i in range(start_rim_i, len(top_edge) - 1):
            t_r = (i - start_rim_i) / max(1, len(top_edge) - 1 - start_rim_i)
            rd.line([top_edge[i], top_edge[i + 1]], fill=(*hi_rim, round(80 + 165 * t_r)), width=max(2, int(2.3 * sc_u)))
        rd.line([top_edge[-1], wing_top, tip_pt], fill=(255, 255, 255, 245), width=max(2, int(2.6 * sc_u)))
        rd.line([tip_pt, wing_bot, bot_edge[-1]], fill=(*c_tip, 220), width=max(2, int(1.8 * sc_u)))
        img.alpha_composite(rim_ov)
        _add_radial_glow(img, int(tip_pt[0]), int(tip_pt[1]), int(16 * sc_u), "FFFFFF", peak_alpha=150 if is_dark else 70)

    out = _supersampled_png_or_jpg(size[0], size[1], _draw, rgba=True, scale=4)
    _VIS_CACHE[ck] = out
    return out


def render_holo_stage_pedestal_rgba(
    palette: Palette,
    *,
    kind: str = "platform",
    size: tuple[int, int] = (1400, 260),
) -> bytes:
    """3x-supersampled multi-layer isometric holographic stage pedestal ('platform' or 'disc')."""
    kind_norm = "disc" if str(kind).strip().lower() == "disc" else "platform"
    ck = (
        "holo_ped_v3",
        kind_norm,
        palette.primary,
        palette.accent,
        palette.highlight,
        palette.card_bg,
        palette.dark,
        palette.is_dark_stage,
        size,
    )
    if ck in _VIS_CACHE:
        return _VIS_CACHE[ck]

    def _draw(img: Image.Image, draw: ImageDraw.ImageDraw, sw: int, sh: int, sc: int) -> None:
        is_dark = palette.is_dark_stage
        cx = sw * 0.5

        if kind_norm == "disc":
            cy = sh * 0.50
            # Under-disc ambient drop shadow + upward spotlight bloom
            sh_ov = Image.new("RGBA", (sw, sh), (0, 0, 0, 0))
            sd = ImageDraw.Draw(sh_ov)
            rx_s, ry_s = sw * 0.42, sh * 0.34
            sd.ellipse(
                [cx - rx_s, cy - ry_s + 14 * sc, cx + rx_s, cy + ry_s + 14 * sc],
                fill=_rgba(palette.dark, 155 if is_dark else 42),
            )
            sh_ov = sh_ov.filter(ImageFilter.GaussianBlur(max(4, 10 * sc)))
            img.alpha_composite(sh_ov)
            _add_radial_glow(img, int(cx), int(cy), int(sw * 0.38), palette.accent, peak_alpha=155 if is_dark else 52)
            d = ImageDraw.Draw(img, "RGBA")

            # Outer segmented telemetry ring + 24 degree calibration ticks
            rx0, ry0 = sw * 0.46, sh * 0.37
            for st_deg, en_deg in ((12, 78), (102, 168), (192, 258), (282, 348)):
                d.arc(
                    [cx - rx0, cy - ry0, cx + rx0, cy + ry0],
                    start=st_deg,
                    end=en_deg,
                    fill=_rgba(palette.accent, 185 if is_dark else 135),
                    width=max(2, int(2.4 * sc)),
                )
            for k in range(24):
                ar = math.radians(k * 15)
                is_card = (k % 6 == 0)
                r_in = 0.92 if is_card else 0.96
                r_out = 1.05 if is_card else 1.015
                col_t = _rgba(palette.highlight if is_card else palette.accent, 230 if is_card else 135)
                w_t = max(2, int((2.8 if is_card else 1.5) * sc))
                d.line(
                    [
                        (cx + math.cos(ar) * rx0 * r_in, cy + math.sin(ar) * ry0 * r_in),
                        (cx + math.cos(ar) * rx0 * r_out, cy + math.sin(ar) * ry0 * r_out),
                    ],
                    fill=col_t,
                    width=w_t,
                )

            # Extruded 3D thickness rim beneath main disc
            rx1, ry1 = sw * 0.38, sh * 0.30
            ext_y = 11.0 * sc
            d.ellipse(
                [cx - rx1, cy - ry1 + ext_y, cx + rx1, cy + ry1 + ext_y],
                fill=_rgba(mix_hex(palette.primary, palette.dark, 0.45), 225 if is_dark else 115),
                outline=_rgba(palette.primary, 225),
                width=max(2, int(2.4 * sc)),
            )

            # Main smoked-glass reflective projection disc
            disc_fill = _rgba(mix_hex(palette.card_bg, palette.primary, 0.32), 215 if is_dark else 130)
            d.ellipse(
                [cx - rx1, cy - ry1, cx + rx1, cy + ry1],
                fill=disc_fill,
                outline=_rgba(mix_hex(palette.accent, "FFFFFF", 0.48), 240),
                width=max(2, int(3.0 * sc)),
            )

            # Concentric scan rings & floor reflection core composited over smoked-glass disc
            ring_ov = Image.new("RGBA", (sw, sh), (0, 0, 0, 0))
            rg_d = ImageDraw.Draw(ring_ov)
            rx2, ry2 = sw * 0.28, sh * 0.22
            rg_d.ellipse(
                [cx - rx2, cy - ry2, cx + rx2, cy + ry2],
                fill=_rgba(palette.accent, 68 if is_dark else 38),
                outline=_rgba(palette.highlight, 215),
                width=max(2, int(2.1 * sc)),
            )
            rx3, ry3 = sw * 0.16, sh * 0.125
            rg_d.ellipse(
                [cx - rx3, cy - ry3, cx + rx3, cy + ry3],
                fill=_rgba(palette.highlight, 84 if is_dark else 44),
                outline=_rgba("FFFFFF" if is_dark else palette.primary, 195),
                width=max(1, int(1.6 * sc)),
            )
            img.alpha_composite(ring_ov)
            # Soft glowing center projector bloom & front specular highlight arc via alpha_composite
            _add_radial_glow(img, int(cx), int(cy), int(rx2 * 0.85), palette.highlight, peak_alpha=105 if is_dark else 36)
            arc_ov = Image.new("RGBA", (sw, sh), (0, 0, 0, 0))
            ImageDraw.Draw(arc_ov).arc(
                [cx - rx1, cy - ry1, cx + rx1, cy + ry1],
                start=20,
                end=160,
                fill=_rgba("FFFFFF" if is_dark else palette.accent, 235),
                width=max(2, int(2.6 * sc)),
            )
            img.alpha_composite(arc_ov)
            return

        # kind == "platform": Multi-layer isometric smoked-glass holographic stage platform
        haze_h = int(sh * 0.34)
        haze_w = int(sw * 0.84)
        haze_strip = _vertical_grad(
            haze_w,
            max(2, haze_h),
            _rgba(palette.accent, 0),
            _rgba(palette.accent, 64 if is_dark else 22),
        )
        # Smooth horizontal cosine taper so haze never shows rectangular vertical edges
        haze_arr = np.array(haze_strip, dtype=np.float32)
        hx_taper = np.clip(np.sin(np.linspace(0.0, math.pi, haze_w, dtype=np.float32)), 0.0, 1.0)[None, :] ** 0.75
        haze_arr[..., 3] *= hx_taper
        img.alpha_composite(Image.fromarray(np.clip(haze_arr, 0, 255).astype(np.uint8)), (int(sw * 0.08), 0))

        # Under-stage ambient drop shadow
        sh_ov = Image.new("RGBA", (sw, sh), (0, 0, 0, 0))
        sd = ImageDraw.Draw(sh_ov)
        sd.polygon(
            [(sw * 0.035, sh * 0.72), (sw * 0.965, sh * 0.72), (sw * 0.935, sh * 0.93), (sw * 0.065, sh * 0.93)],
            fill=_rgba(palette.dark, 195 if is_dark else 46),
        )
        sh_ov = sh_ov.filter(ImageFilter.GaussianBlur(max(3, 7 * sc)))
        img.alpha_composite(sh_ov)
        _add_radial_glow(img, int(cx), int(sh * 0.56), int(sw * 0.34), palette.accent, peak_alpha=95 if is_dark else 28)
        d = ImageDraw.Draw(img, "RGBA")

        # Recessed sub-tier hardware dock plinth
        sub_poly = [(sw * 0.056, sh * 0.74), (sw * 0.944, sh * 0.74), (sw * 0.926, sh * 0.86), (sw * 0.074, sh * 0.86)]
        d.polygon(
            sub_poly,
            fill=_rgba(mix_hex(palette.dark, palette.primary, 0.25), 232 if is_dark else 75),
            outline=_rgba(palette.primary, 175 if is_dark else 95),
            width=max(1, int(1.6 * sc)),
        )

        # Smoked-glass perspective top deck
        p_tl = (sw * 0.102, sh * 0.16)
        p_tr = (sw * 0.898, sh * 0.16)
        p_br = (sw * 0.968, sh * 0.61)
        p_bl = (sw * 0.032, sh * 0.61)
        deck_poly = [p_tl, p_tr, p_br, p_bl]
        deck_fill = _horizontal_grad_masked(
            (sw, sh),
            deck_poly,
            [
                (0.0, _rgba(mix_hex(palette.dark, palette.primary, 0.42), 225 if is_dark else 115)),
                (0.35, _rgba(mix_hex(palette.card_bg, palette.accent, 0.24), 212 if is_dark else 96)),
                (0.50, _rgba(mix_hex(palette.card_bg, palette.accent, 0.36), 218 if is_dark else 104)),
                (0.65, _rgba(mix_hex(palette.card_bg, palette.accent, 0.24), 212 if is_dark else 96)),
                (1.0, _rgba(mix_hex(palette.dark, palette.primary, 0.42), 225 if is_dark else 115)),
            ],
        )
        img.alpha_composite(deck_fill)

        # Subtle glossy diagonal glass sheen across smoked top surface
        sheen = _directional_grad_masked(
            (sw, sh),
            deck_poly,
            (sw * 0.18, sh * 0.16),
            (sw * 0.62, sh * 0.61),
            [
                (0.0, (255, 255, 255, 0)),
                (0.42, (255, 255, 255, 26 if is_dark else 36)),
                (0.58, (255, 255, 255, 0)),
                (1.0, (255, 255, 255, 0)),
            ],
        )
        img.alpha_composite(sheen)
        # Converging perspective micro-grid lines & rails composited cleanly over smoked glass
        grid_ov = Image.new("RGBA", (sw, sh), (0, 0, 0, 0))
        gd = ImageDraw.Draw(grid_ov)
        grid_rgb = _rgb(palette.accent)
        for k in range(1, 12):
            u = k / 12.0
            bx = p_tl[0] + (p_tr[0] - p_tl[0]) * u
            fx = p_bl[0] + (p_br[0] - p_bl[0]) * u
            gd.line([(bx, p_tl[1]), (fx, p_bl[1])], fill=(*grid_rgb, 112 if is_dark else 72), width=max(1, int(1.5 * sc)))
        for v in (0.20, 0.44, 0.70, 0.88):
            lx = p_tl[0] + (p_bl[0] - p_tl[0]) * v
            rx = p_tr[0] + (p_br[0] - p_tr[0]) * v
            yy = p_tl[1] + (p_bl[1] - p_tl[1]) * v
            gd.line([(lx, yy), (rx, yy)], fill=_rgba(palette.highlight, round((78 + 48 * v) if is_dark else 65)), width=max(1, int(1.4 * sc)))

        # Crisp back & slanted side deck rails
        gd.line([p_tl, p_tr], fill=_rgba(palette.accent, 165 if is_dark else 135), width=max(1, int(1.8 * sc)))
        gd.line([p_bl, p_tl], fill=_rgba(mix_hex(palette.accent, "FFFFFF", 0.35), 220), width=max(2, int(2.2 * sc)))
        gd.line([p_tr, p_br], fill=_rgba(mix_hex(palette.accent, "FFFFFF", 0.35), 220), width=max(2, int(2.2 * sc)))
        img.alpha_composite(grid_ov)

        # Luminous beveled neon front lip
        bev_poly = [p_bl, p_br, (sw * 0.946, sh * 0.745), (sw * 0.054, sh * 0.745)]
        bev_fill = _horizontal_grad_masked(
            (sw, sh),
            bev_poly,
            [
                (0.0, _rgba(palette.primary, 238 if is_dark else 195)),
                (0.5, _rgba(mix_hex(palette.primary, palette.accent, 0.65), 245 if is_dark else 210)),
                (1.0, _rgba(palette.primary, 238 if is_dark else 195)),
            ],
        )
        img.alpha_composite(bev_fill)
        d = ImageDraw.Draw(img, "RGBA")

        d.line([p_bl, p_br], fill=_rgba(mix_hex(palette.accent, "FFFFFF", 0.62), 248), width=max(2, int(3.2 * sc)))
        d.line([(sw * 0.054, sh * 0.745), (sw * 0.946, sh * 0.745)], fill=_rgba(palette.accent, 195), width=max(1, int(1.8 * sc)))

        # Centered optical hotspot flare & corner bracket ticks composited cleanly via separate RGBA overlay
        flare_ov = Image.new("RGBA", (sw, sh), (0, 0, 0, 0))
        fd = ImageDraw.Draw(flare_ov)
        flare_w = int(sw * 0.48)
        for dx in range(-flare_w // 2, flare_w // 2 + 1, 2 * sc):
            t_f = max(0.0, 1.0 - abs(dx) / max(1.0, flare_w * 0.5))
            al_f = round(235 * (t_f ** 2.2))
            if al_f > 2:
                fd.ellipse([cx + dx - 3 * sc, p_bl[1] - 2.2 * sc, cx + dx + 3 * sc, p_bl[1] + 2.2 * sc], fill=(255, 255, 255, al_f))

        # Precision chamfered corner bracket ticks aligned cleanly along outer bevel edges
        fd.line([(p_bl[0], p_bl[1]), (p_bl[0] + 34 * sc, p_bl[1])], fill=(255, 255, 255, 238), width=max(2, int(2.8 * sc)))
        fd.line([(p_bl[0], p_bl[1]), (sw * 0.054, sh * 0.745)], fill=_rgba(palette.highlight, 225), width=max(2, int(2.2 * sc)))
        fd.line([(p_br[0], p_br[1]), (p_br[0] - 34 * sc, p_br[1])], fill=(255, 255, 255, 238), width=max(2, int(2.8 * sc)))
        fd.line([(p_br[0], p_br[1]), (sw * 0.946, sh * 0.745)], fill=_rgba(palette.highlight, 225), width=max(2, int(2.2 * sc)))
        img.alpha_composite(flare_ov)

    out = _supersampled_png_or_jpg(size[0], size[1], _draw, rgba=True, scale=3)
    _VIS_CACHE[ck] = out
    return out


def render_hud_chart_header_rgba(
    palette: Palette,
    *,
    size: tuple[int, int] = (1200, 84),
) -> bytes:
    """4x-supersampled chamfered glowing HUD header ribbon with top/bottom laser lines and corner ticks."""
    ck = ("hud_ch_hdr_v2", palette.primary, palette.accent, palette.highlight, palette.card_bg, palette.stage_bg_alt, palette.is_dark_stage, size)
    if ck in _VIS_CACHE:
        return _VIS_CACHE[ck]

    def _draw(img: Image.Image, draw: ImageDraw.ImageDraw, sw: int, sh: int, sc: int) -> None:
        is_dark = palette.is_dark_stage
        mx, my = 4.0 * sc, 6.0 * sc
        inner_h = sh - 2 * my
        cut = inner_h * 0.32
        poly = [
            (mx + cut, my),
            (sw - mx, my),
            (sw - mx, sh - my - cut),
            (sw - mx - cut, sh - my),
            (mx, sh - my),
            (mx, my + cut),
        ]

        if is_dark:
            stops = [
                (0.0, _rgba(mix_hex(palette.primary, palette.accent, 0.34), 215)),
                (0.42, _rgba(mix_hex(palette.card_bg, palette.primary, 0.45), 192)),
                (1.0, _rgba(mix_hex(palette.card_bg, palette.dark, 0.35), 160)),
            ]
        else:
            stops = [
                (0.0, _rgba(mix_hex(palette.stage_bg_alt, palette.primary, 0.16), 240)),
                (0.55, _rgba(palette.stage_bg_alt, 225)),
                (1.0, _rgba("FFFFFF", 215)),
            ]
        ribbon = _horizontal_grad_masked((sw, sh), poly, stops)
        img.alpha_composite(ribbon)
        d = ImageDraw.Draw(img, "RGBA")

        # Left glowing power bar
        bar_w = 6.0 * sc
        bar_col = palette.highlight if is_dark else palette.primary
        d.polygon(
            [(mx + 2 * sc, my + cut), (mx + 2 * sc + bar_w, my + cut * 0.4), (mx + 2 * sc + bar_w, sh - my - 3 * sc), (mx + 2 * sc, sh - my - 3 * sc)],
            fill=_rgba(bar_col, 240),
        )

        # Top & bottom crisp laser edges
        top_c = mix_hex(palette.accent, "FFFFFF", 0.35) if is_dark else palette.primary
        bot_c = palette.accent if is_dark else palette.card_border
        d.line([(mx + cut, my), (sw - mx, my)], fill=_rgba(top_c, 225 if is_dark else 200), width=max(2, int(2.2 * sc)))
        d.line([(mx, sh - my), (sw - mx - cut, sh - my)], fill=_rgba(bot_c, 195), width=max(1, int(1.6 * sc)))
        d.line([(mx, my + cut), (mx + cut, my)], fill=_rgba(top_c, 235), width=max(2, int(2.2 * sc)))
        d.line([(sw - mx, sh - my - cut), (sw - mx - cut, sh - my)], fill=_rgba(bot_c, 195), width=max(2, int(2.0 * sc)))

        # Optical laser hot spot on top edge around x = 20%
        if is_dark:
            hx = sw * 0.22
            hr = sw * 0.16
            for dx in range(-int(hr), int(hr) + 1, 2 * sc):
                tf = max(0.0, 1.0 - abs(dx) / max(1.0, hr))
                d.ellipse([hx + dx - 2.5 * sc, my - 2 * sc, hx + dx + 2.5 * sc, my + 2 * sc], fill=(255, 255, 255, round(235 * (tf ** 2.0))))

        # Top-right micro HUD brackets & slant ticks
        tick_c = _rgba(palette.highlight if is_dark else palette.accent, 210)
        arm = 16.0 * sc
        d.line([(sw - mx - arm, my), (sw - mx, my), (sw - mx, my + arm)], fill=tick_c, width=max(2, int(2.4 * sc)))
        d.line([(mx, sh - my - arm * 0.7), (mx, sh - my), (mx + arm, sh - my)], fill=tick_c, width=max(2, int(2.4 * sc)))
        for k in range(3):
            tx = sw - mx - (28 + k * 14) * sc
            d.line([(tx, my + 4 * sc), (tx - 6 * sc, my + 12 * sc)], fill=tick_c, width=max(1, int(1.8 * sc)))

    out = _supersampled_png_or_jpg(size[0], size[1], _draw, rgba=True, scale=4)
    _VIS_CACHE[ck] = out
    return out

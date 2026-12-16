"""High-resolution 2x-supersampled fallback studio & publication scientific picture pack generator."""
from __future__ import annotations

import hashlib
from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image, ImageDraw, ImageFilter


def _hex_rgb(h: str) -> tuple[int, int, int]:
    s = h.strip().lstrip("#")
    if len(s) != 6:
        return (56, 189, 248)
    return (int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def _mix_rgb(c1: tuple[int, int, int], c2: tuple[int, int, int], t: float) -> tuple[int, int, int]:
    t = max(0.0, min(1.0, float(t)))
    return (
        int(round(c1[0] * (1.0 - t) + c2[0] * t)),
        int(round(c1[1] * (1.0 - t) + c2[1] * t)),
        int(round(c1[2] * (1.0 - t) + c2[2] * t)),
    )


def _flagship_wafer_hero(out_path: Path, accent_hex: str, secondary_hex: str, seed: int) -> str:
    W, H = 2000, 1300
    rng = np.random.default_rng(seed)
    acc = np.array(_hex_rgb(accent_hex), dtype=np.float32)
    sec = np.array(_hex_rgb(secondary_hex), dtype=np.float32)

    yy, xx = np.mgrid[0:H, 0:W].astype(np.float32)
    nx = (xx - W * 0.52) / (W * 0.5)
    ny = (yy - H * 0.52) / (H * 0.5)
    r2 = nx * nx + ny * ny

    # Deep atmospheric obsidian backdrop with dual studio rim lights
    bg = np.zeros((H, W, 3), dtype=np.float32)
    bg[..., 0] = 6 + 10 * np.exp(-r2 * 1.4)
    bg[..., 1] = 10 + 18 * np.exp(-r2 * 1.1)
    bg[..., 2] = 22 + 34 * np.exp(-r2 * 0.9)
    halo = np.exp(-((nx - 0.1) ** 2 / 0.25 + (ny + 0.05) ** 2 / 0.22))
    bg += halo[..., None] * acc * 0.36
    halo2 = np.exp(-((nx + 0.45) ** 2 / 0.3 + (ny - 0.2) ** 2 / 0.3))
    bg += halo2[..., None] * sec * 0.18

    img = Image.fromarray(np.clip(bg, 0, 255).astype(np.uint8), "RGB").convert("RGBA")
    overlay = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    dr = ImageDraw.Draw(overlay)

    # Isometric glass substrate & stacked photonic interposer layers
    cx, cy = int(W * 0.52), int(H * 0.54)
    for layer_idx, dy_off in enumerate((95, 36, -24)):
        poly = [
            (cx, cy - 260 + dy_off),
            (cx + 520, cy + dy_off),
            (cx, cy + 260 + dy_off),
            (cx - 520, cy + dy_off),
        ]
        fill_col = (*tuple(int(v) for v in _mix_rgb((10, 20, 42), _hex_rgb(accent_hex), 0.14 + 0.1 * layer_idx)), 175)
        edge_col = (*tuple(int(v) for v in _mix_rgb(_hex_rgb(accent_hex), (220, 245, 255), 0.4)), 140 + layer_idx * 35)
        dr.polygon(poly, fill=fill_col, outline=edge_col, width=3)

    # Glowing optical waveguide buses & micro-die core
    for k in range(-6, 7):
        off = k * 34
        c_line = (*_hex_rgb(accent_hex if k % 2 == 0 else secondary_hex), 185)
        dr.line([(cx - 460 + abs(off) * 0.4, cy - 24 + off * 0.5), (cx + 460 - abs(off) * 0.4, cy - 24 - off * 0.5)], fill=c_line, width=3)

    # Central crystalline photonic die + bloom ring
    die = [(cx, cy - 120), (cx + 210, cy - 24), (cx, cy + 72), (cx - 210, cy - 24)]
    dr.polygon(die, fill=(14, 30, 62, 235), outline=(*_hex_rgb(accent_hex), 245), width=4)
    for r_node in range(18):
        px = int(cx + rng.uniform(-340, 340))
        py = int(cy + rng.uniform(-160, 140))
        rad = int(rng.integers(3, 8))
        dr.ellipse((px - rad, py - rad, px + rad, py + rad), fill=(225, 250, 255, 220))

    bloom = overlay.filter(ImageFilter.GaussianBlur(14))
    out = Image.alpha_composite(img, bloom)
    out = Image.alpha_composite(out, overlay).convert("RGB")
    out = out.resize((1200, 780), Image.Resampling.LANCZOS)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out.save(out_path, format="PNG", optimize=True)
    return str(out_path)


def _scientific_nanozyme_mechanism(out_path: Path, accent_hex: str, sec_hex: str, seed: int) -> str:
    W, H = 2000, 1300
    rng = np.random.default_rng(seed)
    acc = _hex_rgb(accent_hex)
    sec = _hex_rgb(sec_hex)

    # Crisp clean lab white-ice canvas for publication clarity
    bg = Image.new("RGBA", (W, H), (247, 250, 255, 255))
    dr = ImageDraw.Draw(bg)

    # Phospholipid bilayer curve separating blood capillary from tumor microenvironment
    y_top, y_bot = 340, 520
    for x in range(80, W - 80, 44):
        phase = np.sin(x / 190.0) * 18.0
        for row_y, dir_sign in ((y_top + phase, 1), (y_bot + phase, -1)):
            # Lipid tails
            dr.line([(x - 6, row_y + dir_sign * 14), (x - 8, row_y + dir_sign * 72)], fill=(180, 200, 225, 220), width=4)
            dr.line([(x + 6, row_y + dir_sign * 14), (x + 8, row_y + dir_sign * 72)], fill=(180, 200, 225, 220), width=4)
            # Hydrophilic phosphate head with highlight
            dr.ellipse((x - 16, row_y - 16, x + 16, row_y + 16), fill=(*acc, 235), outline=(255, 255, 255, 210), width=2)

    # Soft membrane glow zone
    zone = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    zdr = ImageDraw.Draw(zone)
    zdr.rounded_rectangle((110, 620, W - 110, H - 90), radius=42, fill=(*acc, 18), outline=(*acc, 95), width=4)

    # Biomimetic core-shell nanozyme spherical cluster in center-left
    nx, ny = int(W * 0.34), 860
    for rr, col in ((170, (*acc, 35)), (128, (*acc, 110)), (86, (*sec, 195)), (44, (255, 255, 255, 235))):
        zdr.ellipse((nx - rr, ny - rr, nx + rr, ny + rr), fill=col, outline=(*acc, 210), width=3)

    # Smooth catalytic arrows toward lipid peroxidation cascade nodes
    for idx, (tx, ty) in enumerate(((1120, 760), (1440, 870), (1220, 1040))):
        col_s = sec if idx % 2 == 0 else acc
        zdr.line([(nx + 135, ny), (tx - 65, ty)], fill=(*col_s, 175), width=6)
        zdr.ellipse((tx - 58, ty - 58, tx + 58, ty + 58), fill=(*col_s, 48), outline=(*col_s, 230), width=4)
        zdr.ellipse((tx - 24, ty - 24, tx + 24, ty + 24), fill=(*col_s, 220))

    # Cellular vesicle spheres scattered delicately
    for _ in range(28):
        px = int(rng.uniform(160, W - 160))
        py = int(rng.uniform(650, H - 130))
        rad = int(rng.integers(7, 16))
        zdr.ellipse((px - rad, py - rad, px + rad, py + rad), fill=(*sec, 65))

    out = Image.alpha_composite(bg, zone.filter(ImageFilter.GaussianBlur(1)))
    out = Image.alpha_composite(out, zone).convert("RGB").resize((1200, 780), Image.Resampling.LANCZOS)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out.save(out_path, format="PNG", optimize=True)
    return str(out_path)


def _scientific_confocal_grid(out_path: Path, seed: int) -> str:
    """Render a 2x2 realistic multichannel confocal fluorescence microscopy grid (zero garbled text)."""
    W, H = 1600, 1100
    rng = np.random.default_rng(seed)
    cw, ch = 740, 490
    centers = [(rng.uniform(80, cw - 80), rng.uniform(70, ch - 70), rng.uniform(22, 42)) for _ in range(18)]

    yy, xx = np.mgrid[0:ch, 0:cw].astype(np.float32)
    nuclei = np.zeros((ch, cw), dtype=np.float32)
    cyto_g = np.zeros((ch, cw), dtype=np.float32)
    cyto_r = np.zeros((ch, cw), dtype=np.float32)

    for cx, cy, rad in centers:
        d2 = (xx - cx) ** 2 + (yy - cy) ** 2
        nuclei += np.exp(-d2 / (2.0 * (rad * 0.42) ** 2))
        halo_g = np.exp(-d2 / (2.0 * (rad * 0.92) ** 2)) - 0.55 * np.exp(-d2 / (2.0 * (rad * 0.35) ** 2))
        cyto_g += np.clip(halo_g, 0, 1) * rng.uniform(0.65, 1.1)
        halo_r = np.exp(-((xx - cx - 6) ** 2 + (yy - cy + 5) ** 2) / (2.0 * (rad * 0.85) ** 2))
        cyto_r += np.clip(halo_r, 0, 1) * rng.uniform(0.55, 1.0)

    nuclei = np.clip(nuclei, 0, 1.25) / 1.25
    cyto_g = np.clip(cyto_g, 0, 1.25) / 1.25
    cyto_r = np.clip(cyto_r, 0, 1.25) / 1.25

    p_dapi = np.stack([nuclei * 35, nuclei * 135, nuclei * 255], axis=-1)
    p_green = np.stack([cyto_g * 30, cyto_g * 245, cyto_g * 95], axis=-1)
    p_red = np.stack([cyto_r * 250, cyto_r * 55, cyto_r * 70], axis=-1)
    p_merge = np.clip(p_dapi * 0.85 + p_green * 0.85 + p_red * 0.85, 0, 255)

    canvas = Image.new("RGB", (W, H), (245, 248, 252))
    dr = ImageDraw.Draw(canvas)
    positions = [(40, 40, p_dapi), (820, 40, p_green), (40, 570, p_red), (820, 570, p_merge)]
    for x0, y0, arr in positions:
        tile = Image.fromarray(np.clip(arr + 8, 0, 255).astype(np.uint8))
        canvas.paste(tile, (x0, y0))
        dr.rectangle((x0, y0, x0 + cw, y0 + ch), outline=(210, 222, 238), width=3)
        # Scale bar bottom-right of each confocal tile
        dr.line([(x0 + cw - 110, y0 + ch - 26), (x0 + cw - 24, y0 + ch - 26)], fill=(255, 255, 255), width=6)

    canvas = canvas.resize((1200, 825), Image.Resampling.LANCZOS)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    canvas.save(out_path, format="PNG", optimize=True)
    return str(out_path)


def _scientific_kinetic_plot(out_path: Path, accent_hex: str, sec_hex: str) -> str:
    """Render an ultra-clean publication multi-curve kinetic plot on light ground."""
    W, H = 1800, 1200
    acc = _hex_rgb(accent_hex)
    sec = _hex_rgb(sec_hex)
    img = Image.new("RGBA", (W, H), (252, 254, 255, 255))
    dr = ImageDraw.Draw(img)

    # Clean axes grid
    x0, y0, x1, y1 = 170, 110, W - 110, H - 140
    for gx in np.linspace(x0, x1, 6):
        dr.line([(int(gx), y0), (int(gx), y1)], fill=(232, 238, 246, 255), width=2)
    for gy in np.linspace(y0, y1, 5):
        dr.line([(x0, int(gy)), (x1, int(gy))], fill=(232, 238, 246, 255), width=2)
    dr.line([(x0, y0), (x0, y1), (x1, y1)], fill=(35, 55, 85, 255), width=5)

    t = np.linspace(0.0, 1.0, 240)
    # Two clean smooth enzymatic saturation curves with confidence ribbons
    c1 = 0.88 * (1.0 - np.exp(-3.9 * t))
    c2 = 0.42 * (1.0 - np.exp(-2.3 * t))
    e1 = 0.045 * (0.4 + c1)
    e2 = 0.032 * (0.4 + c2)

    def _to_xy(norm_y: np.ndarray) -> list[tuple[int, int]]:
        return [(int(x0 + ti * (x1 - x0)), int(y1 - ny * (y1 - y0))) for ti, ny in zip(t, norm_y)]

    # Shaded error bands
    band1 = _to_xy(np.clip(c1 + e1, 0, 1)) + list(reversed(_to_xy(np.clip(c1 - e1, 0, 1))))
    band2 = _to_xy(np.clip(c2 + e2, 0, 1)) + list(reversed(_to_xy(np.clip(c2 - e2, 0, 1))))
    dr.polygon(band1, fill=(*acc, 45))
    dr.polygon(band2, fill=(*sec, 42))
    dr.line(_to_xy(c1), fill=(*acc, 255), width=8)
    dr.line(_to_xy(c2), fill=(*sec, 255), width=8)

    # Sample markers with crisp error bars every 40 points
    for idx in range(24, len(t), 40):
        for curve, err, col in ((c1, e1, acc), (c2, e2, sec)):
            px = int(x0 + t[idx] * (x1 - x0))
            py = int(y1 - curve[idx] * (y1 - y0))
            ep = int(err[idx] * (y1 - y0))
            dr.line([(px, py - ep), (px, py + ep)], fill=(*col, 220), width=4)
            dr.ellipse((px - 10, py - 10, px + 10, py + 10), fill=(255, 255, 255, 255), outline=(*col, 255), width=4)

    out = img.convert("RGB").resize((1200, 800), Image.Resampling.LANCZOS)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out.save(out_path, format="PNG", optimize=True)
    return str(out_path)


def render_studio_photo_pack(
    out_dir: str | Path,
    topic: str,
    *,
    mode: str = "flagship_3d",
    accent_hex: str = "00D4FF",
    secondary_hex: str = "3B82F6",
) -> dict[str, Any]:
    """Generate clean, text-free 2x-supersampled fallback visuals for replaceable `<p:pic>` canvases."""
    dest = Path(out_dir).resolve()
    dest.mkdir(parents=True, exist_ok=True)
    seed = int.from_bytes(hashlib.sha256(f"{mode}:{topic}".encode("utf-8")).digest()[:4], "little")

    if mode == "scientific":
        hero = _scientific_nanozyme_mechanism(dest / "studio_sci_mechanism.png", accent_hex, secondary_hex, seed)
        confocal = _scientific_confocal_grid(dest / "studio_sci_confocal.png", seed + 7)
        kinetic = _scientific_kinetic_plot(dest / "studio_sci_kinetics.png", accent_hex, secondary_hex)
        return {"hero": hero, "secondary": confocal, "data": kinetic, "all": [hero, confocal, kinetic]}

    hero = _flagship_wafer_hero(dest / "studio_flagship_hero.png", accent_hex, secondary_hex, seed)
    alt = _flagship_wafer_hero(dest / "studio_flagship_arch.png", secondary_hex, accent_hex, seed + 19)
    return {"hero": hero, "secondary": alt, "data": hero, "all": [hero, alt]}

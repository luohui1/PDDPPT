"""Stage-aware image compositing for dark-stage vignettes and luminous HUD chamfer cards."""
from __future__ import annotations

import io
from typing import Any

import numpy as np
from PIL import Image, ImageDraw, ImageFilter


_STAGE_NAVY_RGB = (6.0, 18.0, 34.0)
_REMBG_SESSION: Any = None
_REMBG_UNAVAILABLE = False


def _get_rembg_session() -> Any:
    global _REMBG_SESSION, _REMBG_UNAVAILABLE
    if _REMBG_UNAVAILABLE:
        return None
    if _REMBG_SESSION is not None:
        return _REMBG_SESSION
    try:
        from rembg import new_session
        _REMBG_SESSION = new_session("u2net")
        return _REMBG_SESSION
    except Exception:
        _REMBG_UNAVAILABLE = True
        return None


def _neural_cutout_subject_rgba(
    work: Image.Image,
    stage_bg_rgb: tuple[int, int, int],
) -> tuple[Image.Image | None, bool]:
    """Isolate 3D foreground subject via cached u2net neural segmentation + tight subject auto-zoom."""
    sess = _get_rembg_session()
    if sess is None:
        return None, False
    try:
        from rembg import remove
        src_rgb = work.convert("RGB")
        if max(src_rgb.size) > 1280:
            sc = 1280.0 / float(max(src_rgb.size))
            src_rgb = src_rgb.resize(
                (max(32, round(src_rgb.width * sc)), max(32, round(src_rgb.height * sc))),
                Image.Resampling.LANCZOS,
            )
        cut = remove(src_rgb, session=sess).convert("RGBA")
        arr = np.array(cut, dtype=np.float32)
        alpha = arr[..., 3] / 255.0
        fg_frac = float((alpha >= 0.14).mean())
        # Reject degenerate masks (empty cutout or full-bleed landscape with no isolated subject)
        if fg_frac < 0.035 or fg_frac > 0.89:
            return None, False

        # Decontaminate dark/white studio background spill along semi-transparent boundary fringe
        stage_arr = np.array(stage_bg_rgb, dtype=np.float32)[None, None, :]
        fringe = np.clip((0.92 - alpha) / 0.85, 0.0, 1.0)[..., None] * 0.42
        arr[..., :3] = arr[..., :3] * (1.0 - fringe) + stage_arr * fringe
        # Clean ultra-faint background dust (< 10/255 alpha)
        arr[..., 3] = np.where(arr[..., 3] < 10.0, 0.0, arr[..., 3])
        clean_im = Image.fromarray(np.clip(arr, 0.0, 255.0).astype(np.uint8))

        # Tight bounding-box auto-zoom (+7% breathing margin, capped so top text headers are never grazed)
        hard_mask = Image.fromarray(np.where(arr[..., 3] >= 24.0, 255, 0).astype(np.uint8))
        bbox = hard_mask.getbbox()
        if bbox is not None:
            x0, y0, x1, y1 = bbox
            bw_c, bh_c = max(1, x1 - x0), max(1, y1 - y0)
            pad_x = max(8, round(bw_c * 0.06))
            pad_y_top = max(12, round(bh_c * 0.09))
            pad_y_bot = max(6, round(bh_c * 0.05))
            cx0 = max(0, x0 - pad_x)
            cy0 = max(0, y0 - pad_y_top)
            cx1 = min(clean_im.width, x1 + pad_x)
            cy1 = min(clean_im.height, y1 + pad_y_bot)
            clean_im = clean_im.crop((cx0, cy0, cx1, cy1))
        return clean_im, True
    except Exception:
        return None, False


def _smart_saliency_crop(work: Image.Image, target_ar: float) -> Image.Image:
    """Crop ``work`` to ``target_ar`` by maximizing edge-gradient + chroma saliency energy."""
    iw, ih = work.size
    if iw < 4 or ih < 4 or target_ar <= 0.0:
        return work
    img_ar = iw / float(ih)
    if abs(img_ar - target_ar) <= 0.03:
        return work

    max_dim = max(iw, ih)
    scale = 160.0 / float(max_dim) if max_dim > 160 else 1.0
    dw = max(4, int(round(iw * scale)))
    dh = max(4, int(round(ih * scale)))
    thumb = work.resize((dw, dh), Image.Resampling.BILINEAR)
    if thumb.mode == "RGBA":
        t_arr = np.asarray(thumb, dtype=np.float32)
        rgb = t_arr[..., :3] * (t_arr[..., 3:4] / 255.0)
    else:
        rgb = np.asarray(thumb.convert("RGB"), dtype=np.float32)

    dx = np.zeros((dh, dw), dtype=np.float32)
    dy = np.zeros((dh, dw), dtype=np.float32)
    dx[:, 1:] = np.abs(rgb[:, 1:, :] - rgb[:, :-1, :]).mean(axis=2)
    dy[1:, :] = np.abs(rgb[1:, :, :] - rgb[:-1, :, :]).mean(axis=2)
    grad = dx + dy
    sat = rgb.max(axis=2) - rgb.min(axis=2)

    xs = np.linspace(-1.0, 1.0, dw, dtype=np.float32)
    ys = np.linspace(-1.0, 1.0, dh, dtype=np.float32)
    center_weight = np.exp(-1.2 * (xs[None, :] ** 2 + ys[:, None] ** 2))
    saliency = (grad + 0.35 * sat + 1e-3) * (0.85 + 0.15 * center_weight)

    if img_ar > target_ar:
        crop_w = max(1, min(iw, int(round(ih * target_ar))))
        win_w = max(1, min(dw, int(round(dh * target_ar))))
        if win_w >= dw or crop_w >= iw:
            x0 = max(0, (iw - crop_w) // 2)
            return work.crop((x0, 0, x0 + crop_w, ih))
        col_energy = saliency.sum(axis=0)
        cs = np.concatenate(([0.0], np.cumsum(col_energy)))
        win_sums = cs[win_w:] - cs[:-win_w]
        best_x = int(np.argmax(win_sums))
        frac = best_x / float(max(1, dw - win_w))
        x0 = max(0, min(iw - crop_w, int(round(frac * (iw - crop_w)))))
        return work.crop((x0, 0, x0 + crop_w, ih))

    crop_h = max(1, min(ih, int(round(iw / target_ar))))
    win_h = max(1, min(dh, int(round(dw / target_ar))))
    if win_h >= dh or crop_h >= ih:
        y0 = max(0, (ih - crop_h) // 2)
        return work.crop((0, y0, iw, y0 + crop_h))
    row_energy = saliency.sum(axis=1)
    cs = np.concatenate(([0.0], np.cumsum(row_energy)))
    win_sums = cs[win_h:] - cs[:-win_h]
    best_y = int(np.argmax(win_sums))
    frac = best_y / float(max(1, dh - win_h))
    y0 = max(0, min(ih - crop_h, int(round(frac * (ih - crop_h)))))
    return work.crop((0, y0, iw, y0 + crop_h))


def _harmonize_dark_shadows(
    rgb: np.ndarray,
    accent_rgb: tuple[int, int, int],
    stage_bg_rgb: tuple[int, int, int] = (6, 18, 34),
) -> np.ndarray:
    """Apply gentle 10% shadow/midtone (luma < 70) color grading toward actual slide stage bg + accent tint."""
    luma = 0.2126 * rgb[..., 0] + 0.7152 * rgb[..., 1] + 0.0722 * rgb[..., 2]
    shadow_w = np.clip((70.0 - luma) / 35.0, 0.0, 1.0)[..., None] * 0.12
    acc = np.array(
        [
            max(0.0, min(255.0, float(accent_rgb[0]))),
            max(0.0, min(255.0, float(accent_rgb[1]))),
            max(0.0, min(255.0, float(accent_rgb[2]))),
        ],
        dtype=np.float32,
    )
    stage_base = np.array(
        [
            max(0.0, min(255.0, float(stage_bg_rgb[0]))),
            max(0.0, min(255.0, float(stage_bg_rgb[1]))),
            max(0.0, min(255.0, float(stage_bg_rgb[2]))),
        ],
        dtype=np.float32,
    )
    grade_target = stage_base * 0.86 + acc * 0.14
    return rgb * (1.0 - shadow_w) + grade_target * shadow_w


def _knockout_studio_backdrop_rgba(
    work: Image.Image,
    stage_bg_rgb: tuple[int, int, int],
) -> tuple[np.ndarray, bool]:
    """Remove uniform dark/solid outer studio background connected to image borders via edge-flood matting."""
    rgba_full = np.array(work.convert("RGBA"), dtype=np.float32)
    h_px, w_px = rgba_full.shape[:2]
    if h_px < 40 or w_px < 40:
        return rgba_full, False

    gw = min(240, max(48, w_px // 4))
    gh = min(180, max(48, h_px // 4))
    small_rgb = np.asarray(work.convert("RGB").resize((gw, gh), Image.Resampling.BILINEAR), dtype=np.float32)
    bw_s = max(2, gw // 24)
    bh_s = max(2, gh // 24)
    border_pixels = np.concatenate(
        [
            small_rgb[:bh_s, :].reshape(-1, 3),
            small_rgb[-bh_s:, :].reshape(-1, 3),
            small_rgb[:, :bw_s].reshape(-1, 3),
            small_rgb[:, -bw_s:].reshape(-1, 3),
        ],
        axis=0,
    )
    # Use dark lower-quartile / median border pixels to find studio backdrop color
    b_luma = 0.2126 * border_pixels[:, 0] + 0.7152 * border_pixels[:, 1] + 0.0722 * border_pixels[:, 2]
    dark_pool = border_pixels[b_luma <= np.percentile(b_luma, 65)]
    bg_med = np.median(dark_pool if len(dark_pool) >= 8 else border_pixels, axis=0)
    bg_luma = float(0.2126 * bg_med[0] + 0.7152 * bg_med[1] + 0.0722 * bg_med[2])

    b_dist = np.linalg.norm(border_pixels - bg_med[None, :], axis=1)
    uniform_border_frac = float((b_dist <= 42.0).mean())
    if bg_luma > 92.0 or uniform_border_frac < 0.32:
        return rgba_full, False

    s_dist = np.linalg.norm(small_rgb - bg_med[None, None, :], axis=2)
    s_gx = np.zeros_like(s_dist)
    s_gy = np.zeros_like(s_dist)
    s_gx[:, 1:] = np.abs(small_rgb[:, 1:, :] - small_rgb[:, :-1, :]).mean(axis=2)
    s_gy[1:, :] = np.abs(small_rgb[1:, :, :] - small_rgb[:-1, :, :]).mean(axis=2)
    s_grad = s_gx + s_gy

    passable = (s_dist <= 46.0) & (s_grad <= 18.0)
    reach = np.zeros((gh, gw), dtype=bool)
    reach[0, :] = passable[0, :]
    reach[-1, :] = passable[-1, :]
    reach[:, 0] = passable[:, 0]
    reach[:, -1] = passable[:, -1]

    for _ in range(gw + gh):
        nbr = reach.copy()
        nbr[1:, :] |= reach[:-1, :]
        nbr[:-1, :] |= reach[1:, :]
        nbr[:, 1:] |= reach[:, :-1]
        nbr[:, :-1] |= reach[:, 1:]
        nxt = nbr & passable
        if np.array_equal(nxt, reach):
            break
        reach = nxt

    if float(reach.mean()) < 0.06:
        return rgba_full, False

    # Dilate reachable studio zone by 2 guide cells so soft subject fringes get clean alpha ramps
    reach_dil = reach.copy()
    for _ in range(2):
        nb = reach_dil.copy()
        nb[1:, :] |= reach_dil[:-1, :]
        nb[:-1, :] |= reach_dil[1:, :]
        nb[:, 1:] |= reach_dil[:, :-1]
        nb[:, :-1] |= reach_dil[:, 1:]
        reach_dil = nb

    reach_im = Image.fromarray((reach_dil.astype(np.uint8) * 255), mode="L").resize((w_px, h_px), Image.Resampling.BILINEAR)
    reach_im = reach_im.filter(ImageFilter.GaussianBlur(radius=max(2.0, min(w_px, h_px) * 0.008)))
    reach_w = np.asarray(reach_im, dtype=np.float32) / 255.0

    full_rgb = rgba_full[..., :3]
    f_dist = np.linalg.norm(full_rgb - bg_med[None, None, :], axis=2)
    raw_fg_alpha = np.clip((f_dist - 15.0) / 36.0, 0.0, 1.0)
    matte_alpha = (1.0 - reach_w) + reach_w * raw_fg_alpha

    matte_im = Image.fromarray(np.clip(matte_alpha * 255.0, 0.0, 255.0).astype(np.uint8), mode="L")
    matte_im = matte_im.filter(ImageFilter.GaussianBlur(radius=1.6))
    smooth_a = np.asarray(matte_im, dtype=np.float32) / 255.0

    # Decontaminate studio dark border halo toward actual slide stage color
    stage_arr = np.array(stage_bg_rgb, dtype=np.float32)[None, None, :]
    fringe_w = np.clip(1.0 - smooth_a, 0.0, 1.0)[..., None] * 0.55
    rgba_full[..., :3] = full_rgb * (1.0 - fringe_w) + stage_arr * fringe_w
    rgba_full[..., 3] = rgba_full[..., 3] * smooth_a
    return rgba_full, True


def _slot_max_long_px(orig_long: int, target_pt: float) -> int:
    """Compute slot-aware pixel cap: `min(orig_dim, min(1440, max(640, int(slot_max_pt * 2.2))))`."""
    slot_max_pt = max(1.0, float(target_pt))
    budget = min(1440, max(640, int(slot_max_pt * 2.2)))
    return max(1, min(int(orig_long), budget))


def _downsample_image_for_slot(im: Image.Image, target_pt: float) -> Image.Image:
    orig_long = max(im.width, im.height)
    cap_px = _slot_max_long_px(orig_long, target_pt)
    if orig_long <= cap_px:
        return im
    scale = cap_px / float(orig_long)
    nw = max(1, int(round(im.width * scale)))
    nh = max(1, int(round(im.height * scale)))
    return im.resize((nw, nh), Image.Resampling.LANCZOS)


def _has_meaningful_transparency(im: Image.Image) -> bool:
    """Return True only when at least one pixel has alpha < 252."""
    if im.mode in ("RGBA", "LA"):
        alpha = np.asarray(im.getchannel("A"), dtype=np.uint8)
        return bool((alpha < 252).any())
    if im.mode in ("P", "PA") or "transparency" in im.info:
        rgba = im.convert("RGBA")
        alpha = np.asarray(rgba.getchannel("A"), dtype=np.uint8)
        return bool((alpha < 252).any())
    return False


def _border_opaque_fraction(im: Image.Image) -> float:
    """Return fraction of outer perimeter border pixels that remain opaque (alpha >= 192)."""
    rgba = im.convert("RGBA")
    w_px, h_px = rgba.size
    if w_px < 4 or h_px < 4:
        return 1.0
    alpha = np.asarray(rgba.getchannel("A"), dtype=np.uint8)
    b_w = max(2, min(12, int(round(w_px * 0.03))))
    b_h = max(2, min(12, int(round(h_px * 0.03))))
    border_mask = np.zeros((h_px, w_px), dtype=bool)
    border_mask[:b_h, :] = True
    border_mask[-b_h:, :] = True
    border_mask[:, :b_w] = True
    border_mask[:, -b_w:] = True
    border_alpha = alpha[border_mask]
    if border_alpha.size == 0:
        return 1.0
    return float((border_alpha >= 192).mean())


def _apply_cutout_edge_vignette_feather(
    im: Image.Image,
    *,
    stage_bg_rgb: tuple[int, int, int] = (6, 18, 34),
    accent_rgb: tuple[int, int, int] = (0, 212, 255),
    falloff_frac: float = 0.12,
) -> Image.Image:
    """Apply a smooth rounded/elliptical 10-14% border alpha vignette falloff for un-keyed dark-stage photos."""
    rgba = np.array(im.convert("RGBA"), dtype=np.float32)
    h_px, w_px = rgba.shape[:2]
    if h_px < 8 or w_px < 8:
        return im.convert("RGBA")

    f_clamped = max(0.10, min(0.14, float(falloff_frac)))
    f_half = f_clamped * 2.0  # In normalized half-axis [0..1] coordinates, 0.12 of full span == 0.24 of half-span
    u = np.linspace(0.0, 1.0, w_px, dtype=np.float32)
    v = np.linspace(0.0, 1.0, h_px, dtype=np.float32)
    dx = np.abs(u - 0.5) / 0.5
    dy = np.abs(v - 0.5) / 0.5

    inner_core = max(0.1, 1.0 - f_half)
    qx = np.maximum(0.0, dx[None, :] - inner_core)
    qy = np.maximum(0.0, dy[:, None] - inner_core)
    d_out = np.clip(np.hypot(qx, qy) / max(1e-4, f_half), 0.0, 1.0)
    edge_mask = 0.5 * (1.0 + np.cos(np.pi * d_out))

    rgba[..., :3] = _harmonize_dark_shadows(rgba[..., :3], accent_rgb, stage_bg_rgb=stage_bg_rgb)
    stage_base = np.array(
        [
            max(0.0, min(255.0, float(stage_bg_rgb[0]))),
            max(0.0, min(255.0, float(stage_bg_rgb[1]))),
            max(0.0, min(255.0, float(stage_bg_rgb[2]))),
        ],
        dtype=np.float32,
    )[None, None, :]
    fringe_blend = (1.0 - edge_mask)[..., None] * 0.34
    rgba[..., :3] = rgba[..., :3] * (1.0 - fringe_blend) + stage_base * fringe_blend
    rgba[..., 3] = rgba[..., 3] * edge_mask
    return Image.fromarray(np.clip(rgba, 0.0, 255.0).astype(np.uint8), mode="RGBA")


def _frame_contained_image_subtly(
    im: Image.Image,
    *,
    is_dark_stage: bool,
    accent_rgb: tuple[int, int, int],
) -> Image.Image:
    """Wrap an opaque auto-contained image in clean rounded corners and a subtle hairline frame."""
    base = im.convert("RGBA")
    w_px, h_px = base.size
    if w_px < 24 or h_px < 24:
        return base
    rx = max(4, min(18, int(round(min(w_px, h_px) * 0.035))))
    mask = Image.new("L", (w_px, h_px), 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, w_px - 1, h_px - 1), radius=rx, fill=255)
    arr = np.array(base, dtype=np.uint8)
    arr[..., 3] = np.minimum(arr[..., 3], np.asarray(mask, dtype=np.uint8))
    framed = Image.fromarray(arr)

    border = Image.new("RGBA", (w_px, h_px), (0, 0, 0, 0))
    acc = (
        max(0, min(255, int(accent_rgb[0]))),
        max(0, min(255, int(accent_rgb[1]))),
        max(0, min(255, int(accent_rgb[2]))),
    )
    outline_rgba = (*acc, 118) if is_dark_stage else (148, 163, 184, 150)
    ImageDraw.Draw(border).rounded_rectangle(
        (0, 0, w_px - 1, h_px - 1),
        radius=rx,
        outline=outline_rgba,
        width=1,
    )
    return Image.alpha_composite(framed, border)


def _save_clean(work: Image.Image, has_alpha: bool = False, *, target_pt: float = 960.0) -> tuple[bytes, str]:
    work = _downsample_image_for_slot(work, target_pt)
    need_alpha = _has_meaningful_transparency(work)
    bio = io.BytesIO()
    if need_alpha:
        work.convert("RGBA").save(bio, format="PNG", optimize=True)
        return bio.getvalue(), "png"
    if work.mode in ("RGBA", "LA", "P", "PA"):
        rgba = work.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[3])
        rgb_im = bg
    else:
        rgb_im = work.convert("RGB")
    rgb_im.save(bio, format="JPEG", quality=84, optimize=True)
    return bio.getvalue(), "jpg"


def composite_replacement_image(
    im: Image.Image,
    box_pt: tuple[float, float, float, float],
    slide_size_pt: tuple[float, float] = (960.0, 540.0),
    *,
    blend_mode: str = "auto",
    is_dark_stage: bool = True,
    accent_rgb: tuple[int, int, int] = (0, 212, 255),
    stage_bg_rgb: tuple[int, int, int] = (6, 18, 34),
    has_visible_frame: bool = False,
    is_floating_cutout: bool = False,
    fit_mode: str = "cover",
) -> tuple[bytes, str]:
    """Crop, cap resolution, and blend a replacement image onto a slide stage."""
    has_alpha = _has_meaningful_transparency(im)
    work = im.convert("RGBA") if has_alpha else im.convert("RGB")

    bx, by, bw, bh = float(box_pt[0]), float(box_pt[1]), float(box_pt[2]), float(box_pt[3])
    sw, sh = max(1.0, float(slide_size_pt[0])), max(1.0, float(slide_size_pt[1]))
    target_pt = max(bw, bh) if (bw > 0.0 and bh > 0.0) else max(sw, sh)
    slot_cap_px = float(min(1440, max(640, int(max(1.0, target_pt) * 2.2))))

    eff_blend = (blend_mode or "auto").strip().lower()
    eff_fit = (fit_mode or "cover").strip().lower()
    auto_switched_to_contain = False
    if eff_fit == "cover" and bw > 4.0 and bh > 4.0 and work.width > 4 and work.height > 4:
        slot_ar = bw / bh
        img_ar = work.width / float(work.height)
        ar_mismatch = max(img_ar / max(1e-6, slot_ar), slot_ar / max(1e-6, img_ar))
        if ar_mismatch >= 2.0:
            eff_fit = "contain"
            auto_switched_to_contain = True

    if eff_blend == "ui_device_frame" and bw > 4.0 and bh > 4.0:
        px_scale = min(max(work.width / bw, work.height / bh, 3.0), slot_cap_px / max(bw, bh))
        cw = max(128, round(bw * px_scale))
        ch = max(128, round(bh * px_scale))
        pad = max(10, round(min(cw, ch) * 0.04))
        max_uw = max(32, cw - 2 * pad)
        max_uh = max(32, ch - 2 * pad)
        fit_scale = min(max_uw / max(1, work.width), max_uh / max(1, work.height))
        uw = max(24, round(work.width * fit_scale))
        uh = max(24, round(work.height * fit_scale))
        ui_resized = work.convert("RGBA").resize((uw, uh), Image.Resampling.LANCZOS)

        rx = max(10, min(28, round(min(uw, uh) * 0.045)))
        ui_mask = Image.new("L", (uw, uh), 0)
        ImageDraw.Draw(ui_mask).rounded_rectangle((0, 0, uw - 1, uh - 1), radius=rx, fill=255)
        ui_arr = np.array(ui_resized, dtype=np.uint8)
        ui_arr[..., 3] = np.minimum(ui_arr[..., 3], np.array(ui_mask, dtype=np.uint8))
        ui_rounded = Image.fromarray(ui_arr)

        ox = (cw - uw) // 2
        oy = (ch - uh) // 2
        bezel_pad = max(4, round(min(cw, ch) * 0.015))
        canvas = Image.new("RGBA", (cw, ch), (0, 0, 0, 0))
        draw = ImageDraw.Draw(canvas)
        acc = (
            max(0, min(255, int(accent_rgb[0]))),
            max(0, min(255, int(accent_rgb[1]))),
            max(0, min(255, int(accent_rgb[2]))),
        )
        bezel_fill = (15, 23, 42, 238) if is_dark_stage else (248, 250, 252, 248)
        bezel_outline = (*acc, 165) if is_dark_stage else (148, 163, 184, 210)
        draw.rounded_rectangle(
            (max(0, ox - bezel_pad), max(0, oy - bezel_pad), min(cw - 1, ox + uw + bezel_pad - 1), min(ch - 1, oy + uh + bezel_pad - 1)),
            radius=rx + bezel_pad,
            fill=bezel_fill,
            outline=bezel_outline,
            width=max(2, round(min(cw, ch) * 0.004)),
        )
        canvas.alpha_composite(ui_rounded, (ox, oy))
        return _save_clean(canvas, True, target_pt=target_pt)

    # Priority 1: True Neural Subject Cutout ("把主体彻底分离、零黑底、紧致放大强视觉冲击")
    want_neural_cutout = (
        eff_blend == "cutout"
        or (eff_blend == "auto" and is_floating_cutout and not has_alpha and min(work.size) >= 96)
    )
    if want_neural_cutout and bw > 4.0 and bh > 4.0:
        cut_im, did_neural = _neural_cutout_subject_rgba(work, stage_bg_rgb)
        if did_neural and cut_im is not None:
            if not (eff_blend == "cutout" and is_dark_stage and _border_opaque_fraction(cut_im) > 0.75):
                scale = min(max(cut_im.width / bw, cut_im.height / bh, 3.0), min(1600.0, slot_cap_px) / max(bw, bh))
                size = (max(32, round(bw * scale)), max(32, round(bh * scale)))
                cut_im.thumbnail(size, Image.Resampling.LANCZOS)
                canvas = Image.new("RGBA", size, (0, 0, 0, 0))
                canvas.paste(cut_im, ((size[0] - cut_im.width) // 2, (size[1] - cut_im.height) // 2))
                return _save_clean(canvas, True, target_pt=target_pt)
            work = cut_im
            has_alpha = True

    # Dark-stage explicit cutout safety net: when background removal leaves a rectangular photo (>75% opaque border),
    # apply a smooth rounded/elliptical 12% alpha vignette falloff so harsh rectangle edges never sit on 3D pedestals.
    if eff_blend == "cutout" and is_dark_stage:
        if not has_alpha or _border_opaque_fraction(work) > 0.75:
            ko_rgba, did_ko = _knockout_studio_backdrop_rgba(work, stage_bg_rgb)
            if did_ko:
                work = Image.fromarray(np.clip(ko_rgba, 0.0, 255.0).astype(np.uint8))
                has_alpha = True
        need_pedestal_feather = _border_opaque_fraction(work) > 0.75
        if eff_fit == "contain" and bw > 0 and bh > 0:
            cap_contain_px = float(_slot_max_long_px(max(work.size), target_pt))
            scale = min(max(work.width / bw, work.height / bh), cap_contain_px / max(bw, bh))
            size = (max(1, round(bw * scale)), max(1, round(bh * scale)))
            work.thumbnail(size, Image.Resampling.LANCZOS)
            if need_pedestal_feather:
                work = _apply_cutout_edge_vignette_feather(
                    work,
                    stage_bg_rgb=stage_bg_rgb,
                    accent_rgb=accent_rgb,
                    falloff_frac=0.12,
                )
            canvas = Image.new("RGBA", size, (0, 0, 0, 0))
            canvas.paste(work, ((size[0] - work.width) // 2, (size[1] - work.height) // 2))
            return _save_clean(canvas, True, target_pt=target_pt)
        if bw > 4.0 and bh > 4.0:
            work = _smart_saliency_crop(work, bw / bh)
        work = _downsample_image_for_slot(work, target_pt)
        if need_pedestal_feather:
            work = _apply_cutout_edge_vignette_feather(
                work,
                stage_bg_rgb=stage_bg_rgb,
                accent_rgb=accent_rgb,
                falloff_frac=0.12,
            )
            return _save_clean(work, True, target_pt=target_pt)
        return _save_clean(work, has_alpha, target_pt=target_pt)

    if eff_fit == "contain" and bw > 0 and bh > 0:
        # Preserve the entire UI or diagram, including edge controls.
        # On dark flagship floating cutout slots, knock out uniform dark studio borders first!
        if is_dark_stage and not has_alpha and (is_floating_cutout or not has_visible_frame) and eff_blend != "raw":
            ko_rgba, did_ko = _knockout_studio_backdrop_rgba(work, stage_bg_rgb)
            if did_ko:
                work = Image.fromarray(np.clip(ko_rgba, 0.0, 255.0).astype(np.uint8))
                has_alpha = True
        cap_contain_px = float(_slot_max_long_px(max(work.size), target_pt))
        scale = min(max(work.width / bw, work.height / bh), cap_contain_px / max(bw, bh))
        size = (max(1, round(bw * scale)), max(1, round(bh * scale)))
        work.thumbnail(size, Image.Resampling.LANCZOS)
        if auto_switched_to_contain and eff_blend != "raw":
            if is_dark_stage and is_floating_cutout and _border_opaque_fraction(work) > 0.75:
                work = _apply_cutout_edge_vignette_feather(
                    work,
                    stage_bg_rgb=stage_bg_rgb,
                    accent_rgb=accent_rgb,
                    falloff_frac=0.12,
                )
            elif not has_alpha:
                work = _frame_contained_image_subtly(work, is_dark_stage=is_dark_stage, accent_rgb=accent_rgb)
        canvas = Image.new("RGBA", size, (0, 0, 0, 0))
        canvas.paste(work, ((size[0] - work.width) // 2, (size[1] - work.height) // 2))
        return _save_clean(canvas, True, target_pt=target_pt)

    if eff_fit == "cover" and bw > 4.0 and bh > 4.0:
        work = _smart_saliency_crop(work, bw / bh)

    work = _downsample_image_for_slot(work, target_pt)

    if eff_blend == "raw" or not is_dark_stage or min(work.size) < 32:
        return _save_clean(work, has_alpha, target_pt=target_pt)

    slide_area = sw * sh
    box_area = max(0.0, bw) * max(0.0, bh)

    use_stage_vignette = (
        eff_blend == "stage_vignette"
        or (eff_blend == "auto" and (is_floating_cutout or (box_area >= slide_area * 0.22 and not has_visible_frame)))
    )
    use_hud_card = (
        not use_stage_vignette
        and (
            eff_blend == "hud_chamfer_card"
            or (eff_blend == "auto" and not has_visible_frame and min(bw, bh) >= 48.0)
        )
    )

    if use_stage_vignette:
        if not has_alpha:
            rgba, did_knockout = _knockout_studio_backdrop_rgba(work, stage_bg_rgb)
        else:
            rgba, did_knockout = np.array(work.convert("RGBA"), dtype=np.float32), False
        h_px, w_px = rgba.shape[0], rgba.shape[1]

        fade_left = bx > 18.0
        fade_top = by > 18.0
        fade_right = (bx + bw) < (sw - 18.0)
        fade_bottom = (by + bh) < (sh - 18.0)

        fade_r = 0.12 if did_knockout else 0.22
        fade_x = max(1.0, w_px * fade_r)
        fade_y_top = max(1.0, h_px * fade_r)
        fade_y_bot = max(1.0, h_px * (0.14 if did_knockout else 0.24))

        mx = np.ones((w_px,), dtype=np.float32)
        if fade_left:
            dist_l = np.arange(w_px, dtype=np.float32)
            mx *= 0.5 * (1.0 - np.cos(np.pi * np.clip(dist_l / fade_x, 0.0, 1.0)))
        if fade_right:
            dist_r = (w_px - 1) - np.arange(w_px, dtype=np.float32)
            mx *= 0.5 * (1.0 - np.cos(np.pi * np.clip(dist_r / fade_x, 0.0, 1.0)))

        my = np.ones((h_px,), dtype=np.float32)
        if fade_top:
            dist_t = np.arange(h_px, dtype=np.float32)
            my *= 0.5 * (1.0 - np.cos(np.pi * np.clip(dist_t / fade_y_top, 0.0, 1.0)))
        if fade_bottom:
            dist_b = (h_px - 1) - np.arange(h_px, dtype=np.float32)
            my *= 0.5 * (1.0 - np.cos(np.pi * np.clip(dist_b / fade_y_bot, 0.0, 1.0)))

        edge_mask = my[:, None] * mx[None, :]
        rgba[..., 3] = rgba[..., 3] * edge_mask

        rgba[..., :3] = _harmonize_dark_shadows(rgba[..., :3], accent_rgb, stage_bg_rgb=stage_bg_rgb)
        stage_base = np.array(stage_bg_rgb, dtype=np.float32)
        blend_t = (1.0 - edge_mask)[..., None] * 0.35
        rgba[..., :3] = rgba[..., :3] * (1.0 - blend_t) + stage_base * blend_t

        out_im = Image.fromarray(np.clip(rgba, 0.0, 255.0).astype(np.uint8))
        return _save_clean(out_im, True, target_pt=target_pt)

    if use_hud_card:
        base = work.convert("RGBA")
        w_px, h_px = base.size
        arr = np.array(base, dtype=np.float32)
        arr[..., :3] = _harmonize_dark_shadows(arr[..., :3], accent_rgb, stage_bg_rgb=stage_bg_rgb)

        ys = np.linspace(0.0, 1.0, h_px, dtype=np.float32)
        dark_t = (np.clip((ys - 0.85) / 0.15, 0.0, 1.0) * 0.28)[:, None, None]
        stage_base = np.array(stage_bg_rgb, dtype=np.float32)
        arr[..., :3] = arr[..., :3] * (1.0 - dark_t) + stage_base * dark_t

        radius = max(6, min(48, int(min(w_px, h_px) * 0.045)))
        mask_img = Image.new("L", (w_px, h_px), 0)
        ImageDraw.Draw(mask_img).rounded_rectangle((0, 0, w_px - 1, h_px - 1), radius=radius, fill=255)
        mask_arr = np.array(mask_img, dtype=np.float32) / 255.0
        arr[..., 3] = arr[..., 3] * mask_arr

        card = Image.fromarray(np.clip(arr, 0.0, 255.0).astype(np.uint8))

        acc = (
            max(0, min(255, int(accent_rgb[0]))),
            max(0, min(255, int(accent_rgb[1]))),
            max(0, min(255, int(accent_rgb[2]))),
        )
        border_layer = Image.new("RGBA", (w_px, h_px), (0, 0, 0, 0))
        b_draw = ImageDraw.Draw(border_layer)
        if min(w_px, h_px) >= 320:
            b_draw.rounded_rectangle(
                (1, 1, w_px - 2, h_px - 2),
                radius=max(4, radius - 1),
                outline=(*acc, 135),
                width=2,
            )
        else:
            b_draw.rounded_rectangle(
                (1, 1, w_px - 2, h_px - 2),
                radius=max(4, radius - 1),
                outline=(*acc, 135),
                width=1,
            )
            if min(w_px, h_px) >= 64:
                b_draw.rounded_rectangle(
                    (2, 2, w_px - 3, h_px - 3),
                    radius=max(3, radius - 2),
                    outline=(*acc, 68),
                    width=1,
                )

        card = Image.alpha_composite(card, border_layer)
        c_arr = np.array(card, dtype=np.float32)
        c_arr[..., 3] = c_arr[..., 3] * mask_arr
        out_im = Image.fromarray(np.clip(c_arr, 0.0, 255.0).astype(np.uint8))
        return _save_clean(out_im, True, target_pt=target_pt)

    return _save_clean(work, has_alpha, target_pt=target_pt)

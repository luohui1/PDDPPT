"""Stage-aware image compositing for dark-stage vignettes and luminous HUD chamfer cards."""
from __future__ import annotations

import io

import numpy as np
from PIL import Image, ImageDraw


_STAGE_NAVY_RGB = (6.0, 18.0, 34.0)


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


def _harmonize_dark_shadows(rgb: np.ndarray, accent_rgb: tuple[int, int, int]) -> np.ndarray:
    """Apply gentle 10% shadow/midtone (luma < 70) color grading toward dark stage navy + accent tint."""
    luma = 0.2126 * rgb[..., 0] + 0.7152 * rgb[..., 1] + 0.0722 * rgb[..., 2]
    shadow_w = np.clip((70.0 - luma) / 35.0, 0.0, 1.0)[..., None] * 0.10
    acc = np.array(
        [
            max(0.0, min(255.0, float(accent_rgb[0]))),
            max(0.0, min(255.0, float(accent_rgb[1]))),
            max(0.0, min(255.0, float(accent_rgb[2]))),
        ],
        dtype=np.float32,
    )
    stage_navy = np.array(_STAGE_NAVY_RGB, dtype=np.float32)
    grade_target = stage_navy * 0.86 + acc * 0.14
    return rgb * (1.0 - shadow_w) + grade_target * shadow_w


def _save_clean(work: Image.Image, has_alpha: bool) -> tuple[bytes, str]:
    bio = io.BytesIO()
    if has_alpha:
        work.convert("RGBA").save(bio, format="PNG", optimize=True)
        return bio.getvalue(), "png"
    work.convert("RGB").save(bio, format="JPEG", quality=92, optimize=True)
    return bio.getvalue(), "jpg"


def composite_replacement_image(
    im: Image.Image,
    box_pt: tuple[float, float, float, float],
    slide_size_pt: tuple[float, float] = (960.0, 540.0),
    *,
    blend_mode: str = "auto",
    is_dark_stage: bool = True,
    accent_rgb: tuple[int, int, int] = (0, 212, 255),
    has_visible_frame: bool = False,
    fit_mode: str = "cover",
) -> tuple[bytes, str]:
    """Crop, cap resolution, and blend a replacement image onto a slide stage."""
    has_alpha = im.mode in ("RGBA", "LA", "PA") or ("transparency" in im.info)
    work = im.convert("RGBA") if has_alpha else im.convert("RGB")

    bx, by, bw, bh = float(box_pt[0]), float(box_pt[1]), float(box_pt[2]), float(box_pt[3])
    sw, sh = max(1.0, float(slide_size_pt[0])), max(1.0, float(slide_size_pt[1]))

    if blend_mode == "ui_device_frame" and bw > 4.0 and bh > 4.0:
        px_scale = min(max(work.width / bw, work.height / bh, 3.0), 2048.0 / max(bw, bh))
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
        return _save_clean(canvas, True)

    if fit_mode == "contain" and bw > 0 and bh > 0:
        # Preserve the entire UI, including edge controls. Bound the padded canvas
        # before allocating it, even for a portrait screenshot on a wide slide.
        scale = min(max(work.width / bw, work.height / bh), 2048 / max(bw, bh))
        size = (max(1, round(bw * scale)), max(1, round(bh * scale)))
        work.thumbnail(size, Image.Resampling.LANCZOS)
        canvas = Image.new("RGBA", size)
        canvas.paste(work, ((size[0] - work.width) // 2, (size[1] - work.height) // 2))
        return _save_clean(canvas, True)

    if fit_mode == "cover" and bw > 4.0 and bh > 4.0:
        work = _smart_saliency_crop(work, bw / bh)

    if max(work.size) > 2048:
        scale = 2048.0 / float(max(work.size))
        work = work.resize(
            (max(1, int(round(work.size[0] * scale))), max(1, int(round(work.size[1] * scale)))),
            Image.Resampling.LANCZOS,
        )

    if blend_mode == "raw" or not is_dark_stage or min(work.size) < 32:
        return _save_clean(work, has_alpha)

    slide_area = sw * sh
    box_area = max(0.0, bw) * max(0.0, bh)

    use_stage_vignette = (
        blend_mode == "stage_vignette"
        or (blend_mode == "auto" and box_area >= slide_area * 0.22 and not has_visible_frame)
    )
    use_hud_card = (
        not use_stage_vignette
        and (
            blend_mode == "hud_chamfer_card"
            or (blend_mode == "auto" and not has_visible_frame and min(bw, bh) >= 48.0)
        )
    )

    if use_stage_vignette:
        rgba = np.array(work.convert("RGBA"), dtype=np.float32)
        h_px, w_px = rgba.shape[0], rgba.shape[1]

        fade_left = bx > 18.0
        fade_top = by > 18.0
        fade_right = (bx + bw) < (sw - 18.0)
        fade_bottom = (by + bh) < (sh - 18.0)

        fade_x = max(1.0, w_px * 0.18)
        fade_y_top = max(1.0, h_px * 0.18)
        fade_y_bot = max(1.0, h_px * 0.22)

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

        rgba[..., :3] = _harmonize_dark_shadows(rgba[..., :3], accent_rgb)
        stage_navy = np.array(_STAGE_NAVY_RGB, dtype=np.float32)
        blend_t = (1.0 - edge_mask)[..., None] * 0.35
        rgba[..., :3] = rgba[..., :3] * (1.0 - blend_t) + stage_navy * blend_t

        out_im = Image.fromarray(np.clip(rgba, 0.0, 255.0).astype(np.uint8))
        bio = io.BytesIO()
        out_im.save(bio, format="PNG", optimize=True)
        return bio.getvalue(), "png"

    if use_hud_card:
        base = work.convert("RGBA")
        w_px, h_px = base.size
        arr = np.array(base, dtype=np.float32)
        arr[..., :3] = _harmonize_dark_shadows(arr[..., :3], accent_rgb)

        ys = np.linspace(0.0, 1.0, h_px, dtype=np.float32)
        dark_t = (np.clip((ys - 0.85) / 0.15, 0.0, 1.0) * 0.28)[:, None, None]
        stage_navy = np.array(_STAGE_NAVY_RGB, dtype=np.float32)
        arr[..., :3] = arr[..., :3] * (1.0 - dark_t) + stage_navy * dark_t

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

        bio = io.BytesIO()
        out_im.save(bio, format="PNG", optimize=True)
        return bio.getvalue(), "png"

    return _save_clean(work, has_alpha)

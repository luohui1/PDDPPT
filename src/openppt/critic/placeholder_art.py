"""Grey placeholder art: the flat person silhouette / "picture here" glyph a template (or the vault's de-identification,
which swaps real people for it) leaves where a photo belongs. On a finished page it reads as an unfinished draft."""

from __future__ import annotations

import io

import numpy as np
from PIL import Image


def is_placeholder_art(blob: bytes | None) -> bool:
    """A few flat, unsaturated mid-grey tones (no photo texture), shaped (cut-out or two tones), not a plain block."""
    if not blob:
        return False
    try:
        with Image.open(io.BytesIO(blob)) as im:
            if min(im.size) < 48:
                return False
            arr = np.asarray(im.convert("RGBA").resize((96, 72), Image.Resampling.NEAREST), dtype=np.float32)
    except Exception:  # noqa: BLE001 - unreadable media is no finding
        return False
    vis = arr[..., 3] >= 128
    if vis.mean() < 0.10:
        return False
    rgb = arr[..., :3][vis]
    lum = rgb @ np.array([0.299, 0.587, 0.114], dtype=np.float32)
    ink = lum < 232.0  # white / near-white backing is paper, not the glyph
    if ink.mean() < 0.25:
        return False  # a document scan / certificate: white paper with thin text
    # flat fills, few edges: a page of small text (contract scan) is edge-dense even when it is grey on white
    lum_im = arr[..., :3] @ np.array([0.299, 0.587, 0.114], dtype=np.float32)
    vx = vis[:, 1:] & vis[:, :-1]
    vy = vis[1:, :] & vis[:-1, :]
    edges = int(((np.abs(np.diff(lum_im, axis=1)) > 24.0) & vx).sum() + ((np.abs(np.diff(lum_im, axis=0)) > 24.0) & vy).sum())
    if edges > 0.05 * max(1, int(vx.sum() + vy.sum())):
        return False
    mx, mn = rgb.max(axis=1), rgb.min(axis=1)
    sat = (mx - mn) / np.maximum(mx, 1.0)
    if float(sat[ink].mean()) >= 0.30 or not 85.0 <= float(lum[ink].mean()) <= 225.0:
        return False
    q = (rgb // 20).astype(np.int32)
    keys = q[:, 0] * 4096 + q[:, 1] * 64 + q[:, 2]
    _u, cnt = np.unique(keys, return_counts=True)
    share = np.sort(cnt)[::-1] / float(cnt.sum())
    if share[:3].sum() < 0.92 and share[:4].sum() < 0.955:
        return False  # photo / gradient texture
    cut_out = vis.mean() <= 0.85
    two_tone = int((share >= 0.04).sum()) >= 2
    return bool(cut_out or two_tone)


__all__ = ["is_placeholder_art"]

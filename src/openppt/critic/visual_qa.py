"""Rendered-PNG visual acceptance inspector for catching polarity outliers, blank regions, and cloned dividers."""
from __future__ import annotations

import math
from pathlib import Path
import re
from typing import Any

import numpy as np
from PIL import Image

_SLIDE_PNG_NAME_RE = re.compile(r"^(?:slide|page|s)[_-]?0*([1-9]\d*)\.png$", re.IGNORECASE)
_SKIP_GRID_PREFIXES = ("overview", "compare", "board", "matrix", "wall", "thumb", "contact")
_TRANSITION_SCENES = frozenset({"cover", "toc", "section_divider", "closing"})


def _find_rendered_slide_png(render_dir: str | Path | None, slide_no: int) -> Path | None:
    """Locate rendered PNG for 1-based `slide_no` across common naming conventions.

    Supports `slide_001.png`, `slide_01.png`, `slide-01.png`, `s01.png`, `page_01.png`,
    and unpadded variants (`slide_1.png`, `s1.png`, `page_1.png`).
    """
    if render_dir is None or slide_no < 1:
        return None
    rdir = Path(render_dir)
    if not rdir.is_dir():
        return None

    candidates = (
        f"slide_{slide_no:03d}.png",
        f"slide_{slide_no:02d}.png",
        f"slide_{slide_no}.png",
        f"slide-{slide_no:03d}.png",
        f"slide-{slide_no:02d}.png",
        f"slide-{slide_no}.png",
        f"s{slide_no:03d}.png",
        f"s{slide_no:02d}.png",
        f"s{slide_no}.png",
        f"s_{slide_no:03d}.png",
        f"s_{slide_no:02d}.png",
        f"s-{slide_no:02d}.png",
        f"page_{slide_no:03d}.png",
        f"page_{slide_no:02d}.png",
        f"page_{slide_no}.png",
        f"page-{slide_no:03d}.png",
        f"page-{slide_no:02d}.png",
        f"page-{slide_no}.png",
    )
    for name in candidates:
        cand = rdir / name
        if cand.is_file():
            return cand

    for p in sorted(rdir.glob("*.png")):
        if not p.is_file() or p.name.lower().startswith(_SKIP_GRID_PREFIXES):
            continue
        m = _SLIDE_PNG_NAME_RE.match(p.name)
        if m and int(m.group(1)) == slide_no:
            return p
    return None


def _list_rendered_slide_pngs(render_dir: str | Path) -> list[tuple[int, Path]]:
    """Return sorted `(slide_no, path)` pairs discovered in `render_dir`."""
    rdir = Path(render_dir)
    if not rdir.is_dir():
        return []
    by_slide: dict[int, Path] = {}
    for p in sorted(rdir.glob("*.png")):
        if not p.is_file() or p.name.lower().startswith(_SKIP_GRID_PREFIXES):
            continue
        m = _SLIDE_PNG_NAME_RE.match(p.name)
        if not m:
            continue
        s_no = int(m.group(1))
        if s_no not in by_slide:
            by_slide[s_no] = p
    return sorted(by_slide.items(), key=lambda item: item[0])


def _srgb_array_to_wcag_lum(rgb_arr: np.ndarray) -> np.ndarray:
    """Convert `float32` RGB array (`0..255`) into linearized WCAG 2.0 relative luminance (`0..1`)."""
    norm = np.clip(rgb_arr / 255.0, 0.0, 1.0)
    lin = np.where(norm <= 0.04045, norm / 12.92, np.power((norm + 0.055) / 1.055, 2.4))
    return 0.2126 * lin[..., 0] + 0.7152 * lin[..., 1] + 0.0722 * lin[..., 2]


def _hex_to_wcag_lum(hex_rgb: str) -> float:
    hx = str(hex_rgb or "000000").strip().lstrip("#")
    if len(hx) != 6:
        return 0.0
    try:
        rgb = np.array([[[int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)]]], dtype=np.float32)
        return float(_srgb_array_to_wcag_lum(rgb)[0, 0])
    except Exception:
        return 0.0


def _wcag_from_lums(y1: float, y2: float) -> float:
    hi = max(float(y1), float(y2))
    lo = min(float(y1), float(y2))
    return (hi + 0.05) / (lo + 0.05)


def _verify_rendered_text_contrast(
    render_dir: str | Path | None,
    slide_no: int,
    box_pt: list[float] | tuple[float, ...] | None,
    slide_size_pt: tuple[float, float] = (960.0, 540.0),
    eff_txt_hex: str | None = None,
    *,
    glyph_box_pt: list[float] | tuple[float, ...] | None = None,
) -> dict[str, Any] | None:
    """Measure actual rendered pixel luminance distribution (`p10, p50, p85, p90`) inside a text shape box.

    Returns contrast metrics including `rendered_wcag` so XML `custGeom` bounding-box false alarms
    (e.g., text sitting on the light outer ring of an arc shape whose XML bbox had a dark fill)
    can be suppressed when `rendered_wcag >= 2.8`.
    """
    png_p = _find_rendered_slide_png(render_dir, slide_no)
    target_box = glyph_box_pt if (glyph_box_pt is not None and len(glyph_box_pt) == 4) else box_pt
    if png_p is None or target_box is None or len(target_box) != 4:
        return None

    bx, by, bw, bh = (float(target_box[0]), float(target_box[1]), float(target_box[2]), float(target_box[3]))
    sw_pt = max(1.0, float(slide_size_pt[0] or 960.0))
    sh_pt = max(1.0, float(slide_size_pt[1] or 540.0))
    if bw <= 1.0 or bh <= 1.0:
        return None

    try:
        with Image.open(png_p) as im:
            rgb_im = im.convert("RGB")
            img_w, img_h = rgb_im.size
            if img_w < 16 or img_h < 16:
                return None
            sx = img_w / sw_pt
            sy = img_h / sh_pt
            x0 = max(0, min(img_w - 2, int(math.floor(bx * sx))))
            y0 = max(0, min(img_h - 2, int(math.floor(by * sy))))
            x1 = max(x0 + 2, min(img_w, int(math.ceil((bx + bw) * sx))))
            y1 = max(y0 + 2, min(img_h, int(math.ceil((by + bh) * sy))))

            # Slight perimeter inset to avoid 1-2px outer border strokes spoofing interior contrast
            cw = x1 - x0
            ch = y1 - y0
            if cw >= 16:
                pad_x = max(1, min(6, cw // 14))
                x0 += pad_x
                x1 -= pad_x
            if ch >= 14:
                pad_y = max(1, min(5, ch // 12))
                y0 += pad_y
                y1 -= pad_y

            crop_arr = np.asarray(rgb_im.crop((x0, y0, x1, y1)), dtype=np.float32)
            if crop_arr.size == 0:
                return None
    except Exception:
        return None

    lum_map = _srgb_array_to_wcag_lum(crop_arr)
    flat_lum = lum_map.reshape(-1)
    p10, p40, p50, p60, p85, p90 = (
        float(v) for v in np.percentile(flat_lum, [10, 40, 50, 60, 85, 90])
    )
    p50_rgb = [int(round(float(v))) for v in np.median(crop_arr.reshape(-1, 3), axis=0)]

    cr_candidates: list[float] = []
    if eff_txt_hex:
        y_txt = _hex_to_wcag_lum(eff_txt_hex)
        cr_p50 = _wcag_from_lums(y_txt, p50)
        cr_candidates.append(cr_p50)
        # When bold glyphs cover ~35-48% of a compact box, p60 (for dark text) or p40 (for light text)
        # samples squarely inside the dominant >=40% background cluster while ignoring tiny edge glints.
        bg_cluster_y = p60 if y_txt <= p50 else p40
        cr_bg_cluster = _wcag_from_lums(y_txt, bg_cluster_y)
        if cr_p50 >= 2.1:
            cr_candidates.append(cr_bg_cluster)

    # Also measure actual rendered glyph-vs-background separation inside the crop when background is uniform:
    # dark uniform bg (p50 close to p10) with bright rendered glyphs at p85/p90, or
    # light uniform bg (p50 close to p90) with dark rendered glyphs at p10.
    if _wcag_from_lums(p50, p10) <= 1.48:
        cr_candidates.append(_wcag_from_lums(p90, p50))
    if _wcag_from_lums(p90, p50) <= 1.48:
        cr_candidates.append(_wcag_from_lums(p50, p10))

    rendered_wcag = max(cr_candidates) if cr_candidates else _wcag_from_lums(p90, p10)
    return {
        "slide": slide_no,
        "png": png_p.name,
        "p10_lum": round(p10, 4),
        "p50_lum": round(p50, 4),
        "p85_lum": round(p85, 4),
        "p90_lum": round(p90, 4),
        "p50_hex": f"{p50_rgb[0]:02X}{p50_rgb[1]:02X}{p50_rgb[2]:02X}",
        "internal_p90_p10_wcag": round(_wcag_from_lums(p90, p10), 2),
        "rendered_wcag": round(float(rendered_wcag), 2),
    }


def _extract_anchor_deck_name(
    slide_scenes: list[dict[str, Any]] | None,
    contract: dict[str, Any] | None,
) -> tuple[str, int]:
    """Return `(anchor_deck_name, unique_deck_count)` from `contract` and/or `slide_scenes`."""
    anchor_name = ""
    if isinstance(contract, dict):
        ad = contract.get("anchor_deck")
        if isinstance(ad, dict):
            anchor_name = str(ad.get("name") or "").strip()
        elif isinstance(ad, str):
            anchor_name = ad.strip()

    deck_names: list[str] = []
    for it in slide_scenes or []:
        if not isinstance(it, dict):
            continue
        dn = str(it.get("deck_name") or "").strip()
        if dn:
            deck_names.append(dn)
            if not anchor_name and int(it.get("slide", 0) or 0) == 1:
                anchor_name = dn
    if not anchor_name and deck_names:
        anchor_name = deck_names[0]

    unique_cnt = len(set(deck_names))
    if isinstance(contract, dict) and contract.get("unique_deck_count") is not None:
        unique_cnt = max(unique_cnt, int(contract.get("unique_deck_count") or 0))
    return anchor_name, unique_cnt


def _divider_non_num_similarity_64x36(arr_a: np.ndarray, arr_b: np.ndarray) -> tuple[float, float]:
    """Compute `(cosine_sim, mae_sim)` across `64x36` RGB thumbnails masking out typical chapter-number badge area."""
    mask = np.ones((36, 64), dtype=bool)
    # Mask common large standalone chapter number zone on left/top-left so 01 vs 02 changes don't hide cloned body cards
    mask[4:22, 2:18] = False
    va = arr_a[mask].reshape(-1).astype(np.float64)
    vb = arr_b[mask].reshape(-1).astype(np.float64)
    mae_sim = 1.0 - float(np.abs(va - vb).mean()) / 255.0
    denom = float(np.linalg.norm(va) * np.linalg.norm(vb))
    cos_sim = float(np.dot(va, vb) / denom) if denom > 1e-6 else 1.0
    return (cos_sim, mae_sim)


def cloned_divider_fix(slides: list[int]) -> str:
    """The exact remedy for chapter dividers cloned from one dense content page."""
    cmds = "；".join(
        f"openppt swap-slide <assembled.pptx> --contract <contract.json> --spec-template <spec_template.json> "
        f"--slide {s} --scene section_divider"
        for s in sorted(slides)[:4]
    )
    return (
        f"第 {sorted(slides)} 页过渡页是同一张内容密集的模板页克隆的。逐页换成简洁过渡页：{cmds}；"
        "换不到就重新 assemble：换一个自带原生过渡页的母版，或在大纲里删掉 section_divider 页（章节编号仍按大纲 chapter "
        "由引擎写）。不要手画色块冒充过渡页"
    )


def analyze_rendered_slides(
    render_dir: str | Path,
    *,
    slide_scenes: list[dict[str, Any]] | None = None,
    contract: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Inspect rendered slide PNGs for polarity outliers, blank halves, dead slides, and cloned dense dividers."""
    rdir = Path(render_dir)
    discovered = _list_rendered_slide_pngs(rdir)
    if not discovered:
        return {"rendered_slides": 0, "visual_qa_warnings": [], "flagged_slides": []}

    eff_scenes = slide_scenes
    if eff_scenes is None and isinstance(contract, dict) and isinstance(contract.get("slide_scenes"), list):
        eff_scenes = contract["slide_scenes"]

    scene_meta_by_no: dict[int, dict[str, Any]] = {}
    scene_by_no: dict[int, str] = {}
    for item in eff_scenes or []:
        if isinstance(item, dict) and "slide" in item:
            s_i = int(item["slide"])
            scene_meta_by_no[s_i] = item
            scene_by_no[s_i] = str(item.get("target_scene") or "")

    anchor_deck_name, unique_deck_count = _extract_anchor_deck_name(eff_scenes, contract)
    max_slide_no = max(s_no for s_no, _ in discovered)
    # Structurally light slides per the contract (< 6 text slots + content photos): a divider whose photo panel or
    # textured backdrop makes the render look busy is still a plain divider, and sibling dividers of one design
    # are supposed to look alike.
    struct_light: set[int] = set()
    for sl_c in (contract or {}).get("slides") or [] if isinstance(contract, dict) else []:
        try:
            s_c = int(sl_c.get("slide"))
        except (TypeError, ValueError, AttributeError):
            continue
        n_txt = len(sl_c.get("slots") or [])
        n_pic = sum(1 for p_c in sl_c.get("replaceable_pics") or [] if p_c.get("role") == "content_photo")
        if n_txt + n_pic < 6 and n_pic < 3:
            struct_light.add(s_c)

    lums: list[tuple[int, float]] = []
    full_grads: dict[int, float] = {}
    divider_thumbs_64x36: dict[int, np.ndarray] = {}
    divider_dense_rendered: dict[int, bool] = {}
    per_slide_metrics: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []

    for idx, p in discovered:
        with Image.open(p) as raw_im:
            im = raw_im.convert("RGB")
            # Downsample to 480x270 for deterministic fast spatial energy & luminance analysis
            thumb = im.resize((480, 270), Image.Resampling.BILINEAR)
            thumb64 = np.asarray(im.resize((64, 36), Image.Resampling.BILINEAR), dtype=np.float32)
        arr = np.asarray(thumb, dtype=np.float32)
        lum = (0.2126 * arr[..., 0] + 0.7152 * arr[..., 1] + 0.0722 * arr[..., 2]) / 255.0
        med_lum = float(np.median(lum))
        lums.append((idx, med_lum))

        gx = np.abs(np.diff(lum, axis=1))
        gy = np.abs(np.diff(lum, axis=0))
        grad = 0.5 * (gx[:-1, :] + gy[:, :-1]) * 255.0
        full_grad = float(grad.mean())
        full_grads[idx] = full_grad

        # Body zone (exclude top 18% header & bottom 10% footer)
        y0, y1 = int(270 * 0.18), int(270 * 0.90)
        xl0, xl1 = int(480 * 0.05), int(480 * 0.47)
        xr0, xr1 = int(480 * 0.53), int(480 * 0.95)
        yt_mid = int(270 * 0.54)

        left_grad = float(grad[y0:y1, xl0:xl1].mean())
        right_grad = float(grad[y0:y1, xr0:xr1].mean())
        bottom_grad = float(grad[yt_mid:y1, xl0:xr1].mean())
        body_grad = float(grad[y0:y1, xl0:xr1].mean())
        left_std = float(lum[y0:y1, xl0:xl1].std())
        right_std = float(lum[y0:y1, xr0:xr1].std())

        sc = scene_by_no.get(idx, "cover" if idx == 1 else ("closing" if (idx == max_slide_no and len(discovered) >= 4) else ""))
        if sc == "section_divider":
            divider_thumbs_64x36[idx] = thumb64
            q_tl = float(grad[y0:yt_mid, xl0:xl1].mean())
            q_tr = float(grad[y0:yt_mid, xr0:xr1].mean())
            q_bl = float(grad[yt_mid:y1, xl0:xl1].mean())
            q_br = float(grad[yt_mid:y1, xr0:xr1].mean())
            active_quads = sum(1 for qv in (q_tl, q_tr, q_bl, q_br) if qv >= 2.8)
            edge_occ = float((grad[y0:y1, xl0:xr1] >= 6.0).mean())
            divider_dense_rendered[idx] = bool(
                active_quads >= 3 and body_grad >= 3.6 and edge_occ >= 0.14 and idx not in struct_light
            )

        white_box_frac = 0.0
        if med_lum <= 0.32 and sc != "section_divider":
            yb0, yb1 = int(270 * 0.16), int(270 * 0.96)
            # Connected-component check on 4x4 grid so valid white content cards (containing text/icons inside)
            # are never misclassified as orphan empty white frames from their inter-line padding.
            gh, gw = 268 // 4, 480 // 4
            bright_grid = (lum[: gh * 4, : gw * 4] >= 0.88).reshape(gh, 4, gw, 4).mean(axis=(1, 3)) >= 0.75
            gy0, gy1 = max(0, yb0 // 4), min(gh, (yb1 + 3) // 4)
            visited = np.zeros((gh, gw), dtype=bool)
            grad_full = np.zeros_like(lum)
            grad_full[: grad.shape[0], : grad.shape[1]] = grad
            empty_white_px = 0
            for cy_i in range(gy0, gy1):
                for cx_i in range(1, gw - 1):
                    if not bright_grid[cy_i, cx_i] or visited[cy_i, cx_i]:
                        continue
                    stack = [(cy_i, cx_i)]
                    visited[cy_i, cx_i] = True
                    cells: list[tuple[int, int]] = []
                    while stack:
                        ry_c, rx_c = stack.pop()
                        cells.append((ry_c, rx_c))
                        for ny_c, nx_c in ((ry_c - 1, rx_c), (ry_c + 1, rx_c), (ry_c, rx_c - 1), (ry_c, rx_c + 1)):
                            if gy0 <= ny_c < gy1 and 0 <= nx_c < gw and bright_grid[ny_c, nx_c] and not visited[ny_c, nx_c]:
                                visited[ny_c, nx_c] = True
                                stack.append((ny_c, nx_c))
                    if len(cells) < 110:  # < ~1.35% of slide
                        continue
                    ys_c = [c[0] for c in cells]
                    xs_c = [c[1] for c in cells]
                    min_cy, max_cy = min(ys_c), max(ys_c)
                    min_cx, max_cx = min(xs_c), max(xs_c)
                    if (max_cx - min_cx + 1) >= int(gw * 0.82):
                        continue
                    py0, py1 = min_cy * 4 + 3, (max_cy + 1) * 4 - 3
                    px0, px1 = min_cx * 4 + 3, (max_cx + 1) * 4 - 3
                    box_h_px, box_w_px = py1 - py0, px1 - px0
                    if box_h_px < 28 or box_w_px < 28 or not (0.32 <= (box_w_px / float(box_h_px)) <= 3.8):
                        continue
                    sub_l = lum[py0:py1, px0:px1]
                    sub_g = grad_full[py0:py1, px0:px1]
                    # A true orphan white frame/hole is uniformly white across its interior with <1.6% dark/edge ink.
                    if float((sub_l >= 0.88).mean()) >= 0.84 and float(((sub_l < 0.72) | (sub_g > 4.5)).mean()) <= 0.016:
                        empty_white_px += len(cells) * 16
            white_box_frac = float(empty_white_px) / float(lum.size)
            if white_box_frac >= 0.018:
                warnings.append({
                    "slide": idx,
                    "scene": sc,
                    "type": "rendered_orphan_white_box",
                    "white_area_pct": round(white_box_frac * 100.0, 2),
                    "detail": (
                        f"第 {idx} 页深色背景 (lum={med_lum:.2f}) 上出现刺眼空白白框区域 "
                        f"(占全页 {white_box_frac * 100.0:.1f}%)，疑似隐藏图片后残留底框或空白占图"
                    ),
                    "action": f"请检查 slide_{idx:03d}.png 并清理残留白框或运行 openppt swap-slide --slide {idx}",
                })

        per_slide_metrics.append({
            "slide": idx,
            "scene": sc,
            "median_lum": round(med_lum, 3),
            "body_edge_energy": round(body_grad, 2),
            "left_edge_energy": round(left_grad, 2),
            "right_edge_energy": round(right_grad, 2),
            "bottom_edge_energy": round(bottom_grad, 2),
            "flat_white_box_pct": round(white_box_frac * 100.0, 2),
        })

        is_content_slide = idx not in (1, max_slide_no) and sc not in _TRANSITION_SCENES
        if is_content_slide:
            if body_grad < 0.95:
                warnings.append({
                    "slide": idx,
                    "scene": sc,
                    "type": "rendered_nearly_empty_slide",
                    "detail": f"第 {idx} 页渲染画面主体几乎无文字或图形内容 (edge={body_grad:.2f})，疑似空页或文字隐形",
                    "action": f"请查看 slide_{idx:03d}.png，或运行 openppt swap-slide --slide {idx} 更换母版页",
                })
            elif (left_grad < 0.85 and left_std < 0.032 and right_grad >= 2.2) or (
                right_grad < 0.85 and right_std < 0.032 and left_grad >= 2.2
            ):
                empty_side = "左半区" if left_grad < right_grad else "右半区"
                warnings.append({
                    "slide": idx,
                    "scene": sc,
                    "type": "rendered_half_slide_blank",
                    "detail": f"第 {idx} 页 ({sc or '内容页'}) {empty_side}出现大面积空白无内容区域",
                    "action": f"建议补充{empty_side}配图/卡片内容，或运行 openppt swap-slide --slide {idx} 换用满版结构页",
                })
            elif bottom_grad < 0.72 and body_grad >= 1.6:
                warnings.append({
                    "slide": idx,
                    "scene": sc,
                    "type": "rendered_bottom_half_blank",
                    "detail": f"第 {idx} 页下半幅大面积留空 (bottom_edge={bottom_grad:.2f})",
                    "action": f"请检查 slide_{idx:03d}.png 是否删空了底部卡片/图片，必要时运行 openppt swap-slide --slide {idx}",
                })

    # Detect cloned dense section_divider slides from 64x36 rendered thumbnails
    if len(divider_thumbs_64x36) >= 2:
        div_nos = sorted(divider_thumbs_64x36)
        cloned_pairs: list[tuple[int, int, float]] = []
        for i_a in range(len(div_nos)):
            for i_b in range(i_a + 1, len(div_nos)):
                sa, sb = div_nos[i_a], div_nos[i_b]
                if not (divider_dense_rendered.get(sa) and divider_dense_rendered.get(sb)):
                    continue
                cos_s, mae_s = _divider_non_num_similarity_64x36(divider_thumbs_64x36[sa], divider_thumbs_64x36[sb])
                sim_best = max(cos_s, mae_s)
                if sim_best >= 0.94:
                    cloned_pairs.append((sa, sb, round(sim_best, 3)))
        # Distinct native divider pages of one deck share a designed look (same photo band): no clone.
        prov_by_no = {
            int(r["slide"]): (str(r.get("deck_name") or ""), r.get("orig_p"))
            for r in (eff_scenes or [])
            if isinstance(r, dict) and isinstance(r.get("slide"), int) and r.get("orig_p") is not None
        }
        cloned_pairs = [
            (sa, sb, sim) for sa, sb, sim in cloned_pairs
            if not (
                sa in prov_by_no and sb in prov_by_no
                and prov_by_no[sa][0] == prov_by_no[sb][0] and prov_by_no[sa][1] != prov_by_no[sb][1]
            )
        ]
        if cloned_pairs:
            involved = sorted({s for sa, sb, _ in cloned_pairs for s in (sa, sb)})
            best_sim = max(sim for _, _, sim in cloned_pairs)
            warnings.append({
                "slide": involved[0],
                "slides": involved,
                "scene": "section_divider",
                "type": "cloned_dense_section_divider",
                "pixel_similarity": best_sim,
                "detail": (
                    f"章节过渡页 {involved} 重复克隆同一高密度内容卡片版式 "
                    f"(64x36 渲染像素相似度 {best_sim:.2f} >= 0.94)"
                ),
                "action": cloned_divider_fix(involved),
            })

    # Compare inner slides against content-slide median; exempt unified structural transition slides
    inner_lums = [(s_no, lum_v) for s_no, lum_v in lums if s_no not in (1, max_slide_no)]
    content_lums = [
        (s_no, lum_v)
        for s_no, lum_v in inner_lums
        if scene_by_no.get(s_no, "") not in _TRANSITION_SCENES
    ]
    baseline_lums = content_lums if len(content_lums) >= 3 else (inner_lums if len(inner_lums) >= 3 else lums)
    divider_lums = [lum_v for s_no, lum_v in lums if scene_by_no.get(s_no, "") == "section_divider"]
    dividers_mutually_consistent = (
        len(divider_lums) >= 1 and (max(divider_lums) - min(divider_lums)) <= 0.14
    )

    if len(baseline_lums) >= 3:
        deck_med = float(np.median([v for _, v in baseline_lums]))
        check_lums = inner_lums if len(inner_lums) >= 3 else lums
        if deck_med <= 0.30 or deck_med >= 0.70:
            for s_no, s_lum in check_lums:
                if abs(s_lum - deck_med) < 0.44:
                    continue
                sc_s = scene_by_no.get(s_no, "cover" if s_no == 1 else ("closing" if s_no == max_slide_no else ""))
                if sc_s in _TRANSITION_SCENES:
                    s_meta = scene_meta_by_no.get(s_no) or {}
                    s_deck = str(s_meta.get("deck_name") or "").strip()
                    s_role = str(s_meta.get("source_role") or "").strip()
                    is_single_or_anchor = (
                        (eff_scenes is not None and unique_deck_count <= 1)
                        or (bool(s_deck) and bool(anchor_deck_name) and s_deck == anchor_deck_name)
                        or s_role in ("anchor", "anchor_adapt", "anchor_synth")
                    )
                    is_consistent_div = sc_s == "section_divider" and dividers_mutually_consistent
                    has_legible_edges = full_grads.get(s_no, 0.0) >= 0.35
                    if has_legible_edges and (is_single_or_anchor or is_consistent_div):
                        continue

                kind = "深色整套中混入异常白底页" if (deck_med <= 0.30 and s_lum >= 0.65) else "浅色整套中混入异常深黑页"
                warnings.append({
                    "slide": s_no,
                    "scene": sc_s,
                    "type": "rendered_polarity_outlier",
                    "detail": f"第 {s_no} 页背景明度 ({s_lum:.2f}) 与内容页基准 ({deck_med:.2f}) 严重冲突：{kind}",
                    "action": f"运行 openppt swap-slide --slide {s_no} 替换为同明暗极性的母版页",
                })

    flagged = sorted({int(w["slide"]) for w in warnings if w.get("slide") is not None})
    return {
        "rendered_slides": len(discovered),
        "overview_grid": str((rdir / "overview_grid.png").resolve()) if (rdir / "overview_grid.png").is_file() else None,
        "flagged_slides": flagged,
        "visual_qa_warnings": warnings,
        "metrics": per_slide_metrics,
    }

"""Rendered-PNG visual acceptance inspector for catching bombed/blank/outlier slides after COM/LibreOffice render."""
from __future__ import annotations

from pathlib import Path
from typing import Any

import numpy as np
from PIL import Image


def analyze_rendered_slides(
    render_dir: str | Path,
    *,
    slide_scenes: list[dict[str, Any]] | None = None,
) -> dict[str, Any]:
    """Inspect rendered `slide_001.png .. slide_NNN.png` for polarity outliers, blank halves, and dead slides."""
    rdir = Path(render_dir)
    pngs = sorted(p for p in rdir.glob("slide_*.png") if p.is_file())
    if not pngs:
        return {"rendered_slides": 0, "visual_qa_warnings": [], "flagged_slides": []}

    scene_by_no = {
        int(item["slide"]): str(item.get("target_scene") or "")
        for item in (slide_scenes or [])
        if isinstance(item, dict) and "slide" in item
    }

    lums: list[tuple[int, float]] = []
    per_slide_metrics: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []

    for idx, p in enumerate(pngs, start=1):
        im = Image.open(p).convert("RGB")
        # Downsample to 480x270 for deterministic fast spatial energy & luminance analysis
        thumb = im.resize((480, 270), Image.Resampling.BILINEAR)
        arr = np.asarray(thumb, dtype=np.float32)
        lum = (0.2126 * arr[..., 0] + 0.7152 * arr[..., 1] + 0.0722 * arr[..., 2]) / 255.0
        med_lum = float(np.median(lum))
        lums.append((idx, med_lum))

        gx = np.abs(np.diff(lum, axis=1))
        gy = np.abs(np.diff(lum, axis=0))
        grad = 0.5 * (gx[:-1, :] + gy[:, :-1]) * 255.0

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

        sc = scene_by_no.get(idx, "cover" if idx == 1 else ("closing" if idx == len(pngs) else ""))
        white_box_frac = 0.0
        if med_lum <= 0.32:
            yb0, yb1 = int(270 * 0.18), int(270 * 0.96)
            row_white_frac = (lum >= 0.88).mean(axis=1)
            flat_white_mask = np.zeros_like(lum, dtype=bool)
            for wy in range(yb0, yb1 - 24 + 1, 3):
                if float(row_white_frac[wy : wy + 24].max()) >= 0.82:
                    continue
                for wx in range(6, 480 - 28 - 6 + 1, 3):
                    pl = lum[wy : wy + 24, wx : wx + 28]
                    pg = grad[wy : wy + 23, wx : wx + 27]
                    if (
                        float((pl >= 0.90).mean()) >= 0.94
                        and float(pg.mean()) < 0.8
                        and float((pg > 4.0).mean()) <= 0.01
                    ):
                        flat_white_mask[wy : wy + 24, wx : wx + 28] = True
            white_box_frac = float(flat_white_mask.mean())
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

        is_content_slide = idx not in (1, len(pngs)) and sc not in ("cover", "toc", "closing", "section_divider")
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

    # Compare inner content slides (2..N-1) against inner median so intentional dark-cover/light-body NSFC decks never false-alarm
    inner_lums = [(s_no, lum_v) for s_no, lum_v in lums if s_no not in (1, len(pngs))]
    check_lums = inner_lums if len(inner_lums) >= 3 else lums
    if len(check_lums) >= 3:
        deck_med = float(np.median([v for _, v in check_lums]))
        if deck_med <= 0.30 or deck_med >= 0.70:
            for s_no, s_lum in check_lums:
                if abs(s_lum - deck_med) >= 0.44:
                    kind = "深色整套中混入异常白底页" if (deck_med <= 0.30 and s_lum >= 0.65) else "浅色整套中混入异常深黑页"
                    warnings.append({
                        "slide": s_no,
                        "scene": scene_by_no.get(s_no, ""),
                        "type": "rendered_polarity_outlier",
                        "detail": f"第 {s_no} 页背景明度 ({s_lum:.2f}) 与内容页基准 ({deck_med:.2f}) 严重冲突：{kind}",
                        "action": f"运行 openppt swap-slide --slide {s_no} 替换为同明暗极性的母版页",
                    })

    flagged = sorted({int(w["slide"]) for w in warnings})
    return {
        "rendered_slides": len(pngs),
        "overview_grid": str((rdir / "overview_grid.png").resolve()) if (rdir / "overview_grid.png").is_file() else None,
        "flagged_slides": flagged,
        "visual_qa_warnings": warnings,
        "metrics": per_slide_metrics,
    }

"""Native editable <c:chart> (gradient bars + 3D KPI pedestals) and Three-Line / Matrix <a:tbl> compilers."""
from __future__ import annotations

import io
import math
import re
from typing import Any, Sequence
import zipfile

from lxml import etree as ET

from ..ir import (
    CHART_TYPES_2D,
    ChartSeriesSpec,
    ChartSpec,
    OpenPPTBrief,
    SlideSpec,
    TableSpec,
    UnitSpec,
    _scrub_dots,
    resolve_peak_callout,
    validate_chart_data,
)
from ..ooxml.package import A, C, EMU, NS, P, R, REL, local, xml_bytes
from ..ooxml.primitives import attach_text_body, inject_picture_box, make_shape_sp
from ..ooxml.typography import measure_text, preferred_display_font, substitute_cjk_or_latin_font
from ..palettes import (
    Palette,
    best_text_on,
    clamp_hex,
    ensure_distinct_chart_series,
    harmonious_text_color_on,
    hex_to_oklch,
    mix_hex,
    oklab_distance,
    oklch_to_hex,
    wcag_contrast,
)
from ..visuals.domain_artists import (
    render_3d_trend_arrow_rgba,
    render_holo_stage_pedestal_rgba,
    render_holographic_pedestal_rgba,
    render_hud_chart_header_rgba,
    render_hud_edge_flare_rgba,
)
from .cards_solver import add_takeaway_banner

_XLSX_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_C14_NS = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart"


def _col_letter(idx_1based: int) -> str:
    res = ""
    n = idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


_TIME_TREND_CAT_RE = re.compile(
    r"^(?:"
    r"(?:19|20)\d{2}[Ee年]?|"
    r"Q[1-4](?:\s*['’]?\d{2,4})?|"
    r"FY\d{2,4}|"
    r"M\d{1,2}|"
    r"\d{1,2}月|"
    r"(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)(?:\s*\d{2,4})?|"
    r"W\d{1,2}|"
    r"\d{1,2}:\d{2}|"
    r"T\d+|"
    r"第?\d+[周天月季年轮期步]|"
    r"(?:Day|Week|Month|Step|Epoch|Phase|Round)\s*\d+|"
    r"\d{4}[-/]\d{1,2}(?:[-/]\d{1,2})?"
    r")$",
    re.IGNORECASE,
)


def _categories_look_like_time_trend(categories: Sequence[Any]) -> bool:
    cats = [str(c).strip() for c in categories if str(c).strip()]
    if len(cats) < 3:
        return False
    hits = sum(1 for c in cats if _TIME_TREND_CAT_RE.match(c))
    return hits >= max(2, math.ceil(len(cats) * 0.6))


def resolve_chart_type(chart: ChartSpec, palette: Palette) -> str:
    """Resolve ``chart_type='auto'`` cleanly across scientific, light SaaS, and dark 3D stages."""
    ct = str(chart.chart_type or "auto").strip().lower()
    if ct != "auto":
        return ct
    if palette.mode == "scientific" or not palette.is_dark_stage:
        if _categories_look_like_time_trend(chart.categories):
            return "glow_area_2d"
        if len(chart.series) >= 2:
            return "combo_column_line"
        return "progress_bar_2d"
    return "cylinder_3d"


def _pick_contrasting_accent(
    primary_hex: str,
    palette: Palette,
    series_colors: Sequence[str],
    *,
    min_dist: float = 0.14,
) -> str:
    """Pick a vivid accent/highlight guaranteed to contrast in hue/lightness against ``primary_hex``."""
    base = clamp_hex(primary_hex)
    candidates = [
        clamp_hex(palette.highlight),
        *[clamp_hex(c) for c in series_colors[1:]],
        clamp_hex(palette.accent),
        "F59E0B" if palette.is_dark_stage else "D97706",
    ]
    for cand in candidates:
        if oklab_distance(cand, base) >= min_dist and wcag_contrast(cand, palette.card_bg) >= 2.4:
            return cand
    for cand in candidates:
        if oklab_distance(cand, base) >= 0.10:
            return cand
    return clamp_hex(palette.highlight)


def _hue_abs_diff(h_a: float, h_b: float) -> float:
    return abs(((h_a - h_b + 180.0) % 360.0) - 180.0)


def _is_consulting_tonal_focal_ramp(colors: Sequence[str], bg_hex: str, *, need: int = 6) -> bool:
    """Return True if ``colors[:need]`` already follows the Tonal + Cool-Slate + 1 Focal Accent law."""
    clean = [clamp_hex(c) for c in colors if str(c).strip().lstrip("#")]
    if len(clean) < need:
        return False
    sub = clean[:need]
    bg = clamp_hex(bg_hex, "FFFFFF")
    for i, c in enumerate(sub):
        if wcag_contrast(c, bg) < 2.45:
            return False
        for j in range(i + 1, len(sub)):
            if oklab_distance(c, sub[j]) < 0.118:
                return False

    slates = [c for c in sub if hex_to_oklch(c)[1] < 0.052]
    chromatics = [(c, *hex_to_oklch(c)) for c in sub if hex_to_oklch(c)[1] >= 0.052]
    if not slates:
        return False
    if len(chromatics) <= 2:
        return True
    for _c0, _l0, _ch0, h0 in chromatics:
        outside = sum(1 for _ci, _li, _chi, hi in chromatics if _hue_abs_diff(hi, h0) > 36.0)
        if outside <= 1:
            return True
    return False


def build_consulting_tonal_series_ramp(palette: Palette, count: int = 6) -> list[str]:
    """Build a restrained Consulting Tonal + Cool-Slate + 1 Focal Accent multi-series ramp (zero rainbow confetti)."""
    if count <= 0:
        return []
    bg = clamp_hex(palette.card_bg, "FFFFFF")
    if _is_consulting_tonal_focal_ramp(palette.chart_series, bg, need=max(6, count)):
        return [clamp_hex(c) for c in palette.chart_series[:count]]

    is_dark = hex_to_oklch(bg)[0] < 0.50
    lp, cp, hp = hex_to_oklch(palette.primary)
    la, ca, ha = hex_to_oklch(palette.accent)
    if cp >= 0.035:
        h_tonal = hp
        c_tonal = max(0.110, min(0.175, cp))
    elif ca >= 0.035:
        h_tonal = ha
        c_tonal = max(0.110, min(0.175, ca))
    else:
        h_tonal = 252.0
        c_tonal = 0.130

    if ca >= 0.045 and _hue_abs_diff(ha, h_tonal) <= 32.0:
        h_tonal2 = ha
    else:
        h_tonal2 = (h_tonal - 10.0) % 360.0

    # Select strictly 1 restrained focal accent well-separated (>= 52 deg) from both tonal brand hues
    focal_hex: str | None = None
    for raw_foc in (palette.highlight, palette.accent):
        cand_f = clamp_hex(raw_foc)
        lf, cf, hf = hex_to_oklch(cand_f)
        if cf >= 0.080 and _hue_abs_diff(hf, h_tonal) >= 52.0 and _hue_abs_diff(hf, h_tonal2) >= 48.0:
            target_lf = max(0.73, min(0.82, lf)) if is_dark else max(0.51, min(0.60, lf))
            cand_tuned = oklch_to_hex(target_lf, min(0.175, max(0.125, cf)), hf)
            if wcag_contrast(cand_tuned, bg) < 2.65:
                cand_tuned = oklch_to_hex(0.78 if is_dark else 0.54, min(0.175, max(0.125, cf)), hf)
            if hex_to_oklch(cand_tuned)[1] >= 0.105:
                focal_hex = cand_tuned
                break
    if focal_hex is None:
        if _hue_abs_diff(h_tonal, 58.0) >= 55.0 and _hue_abs_diff(h_tonal2, 58.0) >= 50.0:
            focal_hex = oklch_to_hex(0.76, 0.138, 68.0) if is_dark else oklch_to_hex(0.57, 0.148, 54.0)
        else:
            focal_hex = oklch_to_hex(0.76, 0.138, 224.0) if is_dark else oklch_to_hex(0.55, 0.155, 245.0)

    if _is_consulting_tonal_focal_ramp(palette.chart_series, bg, need=6):
        seed_rungs = [clamp_hex(c) for c in palette.chart_series[:6]]
    elif is_dark:
        seed_rungs = [
            oklch_to_hex(0.73, max(0.138, min(0.175, c_tonal * 1.08)), h_tonal2),
            oklch_to_hex(0.58, max(0.135, min(0.170, c_tonal * 1.05)), h_tonal),
            focal_hex,
            oklch_to_hex(0.54, 0.020, 255.0),
            oklch_to_hex(0.69, 0.016, 255.0),
            oklch_to_hex(0.84, 0.012, 255.0),
            oklch_to_hex(0.96, 0.008, 255.0),
        ]
    else:
        hero_hex = (
            clamp_hex(palette.primary)
            if (0.32 <= lp <= 0.38 and cp >= 0.055 and wcag_contrast(palette.primary, bg) >= 5.0)
            else oklch_to_hex(0.35, max(0.120, min(0.165, c_tonal * 1.05)), h_tonal)
        )
        seed_rungs = [
            hero_hex,
            oklch_to_hex(0.60, max(0.145, min(0.175, c_tonal * 1.15)), h_tonal2),
            focal_hex,
            oklch_to_hex(0.18, 0.014, 252.0),
            oklch_to_hex(0.50, 0.018, 252.0),
            oklch_to_hex(0.69, 0.015, 250.0),
        ]

    # Backup rungs strictly confined to tonal brand steps and cool slates (never rainbow hues)
    extra_rungs = (
        [
            oklch_to_hex(0.85, max(0.095, c_tonal * 0.80), h_tonal2),
            oklch_to_hex(0.63, max(0.130, c_tonal), (h_tonal2 + 12.0) % 360.0),
            oklch_to_hex(0.58, 0.018, 252.0),
            oklch_to_hex(0.74, 0.014, 255.0),
        ]
        if is_dark
        else [
            oklch_to_hex(0.36, max(0.120, c_tonal), h_tonal),
            oklch_to_hex(0.54, max(0.135, c_tonal), (h_tonal2 + 10.0) % 360.0),
            oklch_to_hex(0.45, 0.018, 252.0),
            oklch_to_hex(0.60, 0.016, 250.0),
        ]
    )

    selected: list[str] = []
    for min_d_pass in (0.12, 0.095, 0.070):
        for cand in seed_rungs + extra_rungs:
            if wcag_contrast(cand, bg) < 2.50:
                continue
            if all(oklab_distance(cand, prev) >= min_d_pass for prev in selected):
                selected.append(cand)
                if len(selected) >= count:
                    return selected[:count]
    while len(selected) < count:
        selected.append(seed_rungs[len(selected) % len(seed_rungs)])
    return selected[:count]


def _resolve_series_palette(chart: ChartSpec, palette: Palette, *, count: int | None = None) -> list[str]:
    ct = resolve_chart_type(chart, palette)
    need = count if count is not None else max(
        6,
        len(chart.series),
        len(chart.categories) if ct in (_CIRCULAR_TYPES | {"bubble_2d", "funnel_25d"}) else 6,
    )
    custom = [clamp_hex(c) for c in (chart.colors or []) if str(c).strip().lstrip("#")]
    if custom:
        return list(ensure_distinct_chart_series(custom, palette.card_bg, count=need))
    return build_consulting_tonal_series_ramp(palette, count=need)


def _materialize_chart_series(chart: ChartSpec, palette: Palette | None = None) -> list[ChartSeriesSpec]:
    """Return effective OOXML/Excel series list for 3D and 2.5D chart types."""
    if palette is not None:
        ct = resolve_chart_type(chart, palette)
    else:
        ct = "cylinder_3d" if chart.chart_type == "auto" else chart.chart_type
    if ct in (_CIRCULAR_TYPES | {"waterfall_2d", "progress_bar_2d", "funnel_25d"}):
        return list(chart.series or [])[:1]
    if ct in ("cylinder_target_3d", "butterfly_25d"):
        return list(chart.series or [])[:2]
    return list(chart.series or [])


def _parse_reference_line(chart: ChartSpec) -> tuple[float, str] | None:
    raw = chart.reference_line
    if raw is None or raw is False:
        return None
    if isinstance(raw, (int, float)) and not isinstance(raw, bool):
        fv = float(raw)
        if not math.isfinite(fv):
            return None
        u_s = _scrub_dots(str(chart.unit or "").strip())
        u_tail = u_s if len(u_s) <= 3 else ""
        return (fv, _scrub_dots(f"基准 {fv:g}{u_tail}").strip())
    if isinstance(raw, dict):
        v_raw = raw.get("value")
        if isinstance(v_raw, (int, float)) and not isinstance(v_raw, bool) and math.isfinite(float(v_raw)):
            fv = float(v_raw)
            lbl = _scrub_dots(str(raw.get("label") or f"基准 {fv:g}").strip())
            return (fv, lbl)
    return None


def _plan_chart_workbook_table(chart: ChartSpec, palette: Palette | None = None) -> dict[str, Any]:
    """Plan exact Excel Sheet1 columns and auxiliary series math across all 23 native chart types."""
    ct = resolve_chart_type(chart, palette) if palette is not None else (
        "cylinder_3d" if chart.chart_type == "auto" else str(chart.chart_type)
    )
    cats = [_scrub_dots(str(c)) for c in (chart.categories or [])]
    series = _materialize_chart_series(chart, palette)
    ref_info = _parse_reference_line(chart)

    if ct in _XY_NUMERIC_TYPES:
        max_pts = max([len(s.values) for s in series] + [len(cats), 1])
        row_labels = [cats[i] if i < len(cats) else f"P{i + 1}" for i in range(max_pts)]
        headers = ["样本"]
        col_data: list[list[float]] = []
        xy_meta: list[dict[str, Any]] = []
        col_cursor = 2
        for si, ser in enumerate(series):
            m_len = len(ser.values)
            y_vals = [float(v if v is not None else 0.0) for v in ser.values]
            if len(ser.x_values) >= m_len and all(v is not None for v in ser.x_values[:m_len]):
                x_vals = [float(v) for v in ser.x_values[:m_len]]
            else:
                parsed_cats = []
                ok_num = len(cats) >= m_len
                if ok_num:
                    for c_str in cats[:m_len]:
                        try:
                            parsed_cats.append(float(re.sub(r"[^\d.\-+eE]", "", c_str)))
                        except ValueError:
                            ok_num = False
                            break
                x_vals = parsed_cats if ok_num else [float(k + 1) for k in range(m_len)]

            x_col = _col_letter(col_cursor)
            headers.append(f"{_scrub_dots(ser.name)}_X")
            col_data.append(x_vals)
            col_cursor += 1

            y_col = _col_letter(col_cursor)
            headers.append(_scrub_dots(ser.name))
            col_data.append(y_vals)
            col_cursor += 1

            sz_col = ""
            sz_vals: list[float] = []
            if ct == "bubble_2d":
                if len(ser.sizes) >= m_len and all(v is not None for v in ser.sizes[:m_len]):
                    sz_vals = [max(0.1, float(v)) for v in ser.sizes[:m_len]]
                else:
                    sz_vals = [max(1.0, abs(yv)) for yv in y_vals]
                sz_col = _col_letter(col_cursor)
                headers.append(f"{_scrub_dots(ser.name)}_规模")
                col_data.append(sz_vals)
                col_cursor += 1

            err_col = ""
            err_vals: list[float] = []
            if len(ser.error) >= m_len and any((v or 0.0) > 0 for v in ser.error[:m_len]):
                err_vals = [abs(float(v or 0.0)) for v in ser.error[:m_len]]
                err_col = _col_letter(col_cursor)
                headers.append(f"{_scrub_dots(ser.name)}_误差")
                col_data.append(err_vals)
                col_cursor += 1

            xy_meta.append({
                "si": si,
                "name": _scrub_dots(ser.name),
                "count": m_len,
                "x_col": x_col,
                "y_col": y_col,
                "sz_col": sz_col,
                "err_col": err_col,
                "x_vals": x_vals,
                "y_vals": y_vals,
                "sz_vals": sz_vals,
                "err_vals": err_vals,
            })

        rows: list[list[Any]] = []
        for ri in range(max_pts):
            row: list[Any] = [row_labels[ri]]
            for c_vals in col_data:
                row.append(c_vals[ri] if ri < len(c_vals) else None)
            rows.append(row)
        return {"headers": headers, "rows": rows, "xy_meta": xy_meta}

    if ct == "waterfall_2d":
        ser0 = series[0]
        raw_vals = [float(v if v is not None else 0.0) for v in ser0.values[: len(cats)]]
        tot_set = {0} | {int(idx) for idx in (chart.waterfall_totals or []) if 0 <= int(idx) < len(raw_vals)}
        if not chart.waterfall_totals and len(raw_vals) >= 3:
            last_cat_low = cats[-1].lower()
            looks_like_sum = abs(sum(raw_vals[:-1]) - raw_vals[-1]) <= max(0.15, abs(raw_vals[-1]) * 0.025)
            named_total = any(tok in last_cat_low for tok in ("总", "合计", "终", "净", "ours", "total", "net", "final"))
            if looks_like_sum or (named_total and raw_vals[-1] > max(raw_vals[1:-1] or [0.0])):
                tot_set.add(len(raw_vals) - 1)

        wf_items: list[dict[str, Any]] = []
        running = 0.0
        bases: list[float] = []
        heights: list[float] = []
        for idx_w, v_w in enumerate(raw_vals):
            if idx_w in tot_set:
                b_v = 0.0 if v_w >= 0 else v_w
                h_v = abs(v_w)
                running = v_w
                kind = "total"
                lbl = f"{v_w:g}"
            else:
                if v_w >= 0:
                    b_v = running
                    h_v = v_w
                    kind = "pos"
                    lbl = f"+{v_w:g}"
                else:
                    b_v = running + v_w
                    h_v = abs(v_w)
                    kind = "neg"
                    lbl = f"{v_w:g}"
                running += v_w
            bases.append(round(b_v, 6))
            heights.append(round(h_v, 6))
            wf_items.append({"base": round(b_v, 6), "height": round(h_v, 6), "kind": kind, "label": lbl, "raw": v_w})

        headers = ["类别", "辅助垫底", _scrub_dots(ser0.name)]
        cols = [bases, heights]
        ref_col = ""
        if ref_info is not None:
            ref_col = _col_letter(4)
            headers.append(ref_info[1])
            cols.append([ref_info[0]] * len(cats))
        rows = [[cats[ri]] + [c[ri] for c in cols] for ri in range(len(cats))]
        return {
            "headers": headers,
            "rows": rows,
            "wf_items": wf_items,
            "base_col": "B",
            "val_col": "C",
            "ref_col": ref_col,
            "ref_info": ref_info,
        }

    if ct == "progress_bar_2d":
        ser0 = series[0]
        p_vals = [float(v if v is not None else 0.0) for v in ser0.values[: len(cats)]]
        max_pv = max([max(0.0, v) for v in p_vals] + [1.0])
        track_max = (
            float(chart.target_value)
            if (chart.target_value and chart.target_value >= max_pv)
            else (100.0 if (str(chart.unit or "").strip() == "%" and max_pv <= 100.0) else _infer_nice_y_max(max_pv))
        )
        rem_vals = [round(max(0.0, track_max - max(0.0, v)), 6) for v in p_vals]
        headers = ["类别", _scrub_dots(ser0.name), "轨道余量"]
        rows = [[cats[ri], p_vals[ri], rem_vals[ri]] for ri in range(len(cats))]
        return {
            "headers": headers,
            "rows": rows,
            "val_col": "B",
            "track_col": "C",
            "track_max": track_max,
            "p_vals": p_vals,
        }

    if ct == "cylinder_target_3d":
        ser0 = series[0]
        act_vals = [max(0.0, float(v if v is not None else 0.0)) for v in ser0.values[: len(cats)]]
        max_av = max(act_vals + [1.0])
        if len(series) >= 2:
            ser1 = series[1]
            s1_vals = [
                max(0.0, float(ser1.values[i] if i < len(ser1.values) and ser1.values[i] is not None else 0.0))
                for i in range(len(cats))
            ]
            s1_low = ser1.name.lower()
            if any(k in s1_low for k in ("余量", "差距", "gap", "rem")):
                rem_vals = [round(v, 6) for v in s1_vals]
                tot_targets = [round(a + r, 6) for a, r in zip(act_vals, rem_vals)]
            elif all(t >= a for a, t in zip(act_vals, s1_vals)) and any(t > a for a, t in zip(act_vals, s1_vals)):
                tot_targets = [round(t, 6) for t in s1_vals]
                rem_vals = [round(max(0.0, t - a), 6) for a, t in zip(act_vals, tot_targets)]
            else:
                cap_v = (
                    float(chart.target_value)
                    if (chart.target_value and chart.target_value >= max_av)
                    else (100.0 if (str(chart.unit or "").strip() == "%" and max_av <= 96.0) else _infer_nice_y_max(max_av * 1.22))
                )
                tot_targets = [cap_v] * len(cats)
                rem_vals = [round(max(0.0, cap_v - a), 6) for a in act_vals]
        else:
            cap_v = (
                float(chart.target_value)
                if (chart.target_value and chart.target_value >= max_av)
                else (100.0 if (str(chart.unit or "").strip() == "%" and max_av <= 96.0) else _infer_nice_y_max(max_av * 1.22))
            )
            tot_targets = [cap_v] * len(cats)
            rem_vals = [round(max(0.0, cap_v - a), 6) for a in act_vals]
        headers = ["类别", _scrub_dots(ser0.name), "目标套筒余量"]
        rows = [[cats[ri], act_vals[ri], rem_vals[ri]] for ri in range(len(cats))]
        return {
            "headers": headers,
            "rows": rows,
            "act_vals": act_vals,
            "rem_vals": rem_vals,
            "tot_targets": tot_targets,
        }

    if ct == "gauge_half_25d":
        ser0 = series[0]
        raw_g = [max(0.0, float(v if v is not None else 0.0)) for v in ser0.values[: len(cats)]]
        sum_g = sum(raw_g)
        if len(raw_g) == 1 or (chart.target_value is not None and float(chart.target_value) > sum_g):
            g_ceil = (
                float(chart.target_value)
                if (chart.target_value is not None and float(chart.target_value) >= sum_g)
                else (100.0 if sum_g <= 100.0 else _infer_nice_y_max(sum_g * 1.15))
            )
            rem_g = round(max(0.0, g_ceil - sum_g), 6)
            g_labels = [cats[i] if i < len(cats) else f"区间{i + 1}" for i in range(len(raw_g))] + ["目标余量"]
            upper_vals = [round(v, 6) for v in raw_g] + [rem_g]
            has_muted_track = True
        else:
            g_labels = [cats[i] if i < len(cats) else f"区间{i + 1}" for i in range(len(raw_g))]
            upper_vals = [round(v, 6) for v in raw_g]
            has_muted_track = False
        bottom_mask = round(max(1e-6, sum(upper_vals)), 6)
        all_labels = g_labels + ["下半环遮罩"]
        all_vals = upper_vals + [bottom_mask]
        headers = ["区间", _scrub_dots(ser0.name)]
        rows = [[all_labels[ri], all_vals[ri]] for ri in range(len(all_vals))]
        return {
            "headers": headers,
            "rows": rows,
            "g_labels": all_labels,
            "g_vals": all_vals,
            "upper_vals": upper_vals,
            "upper_count": len(upper_vals),
            "has_muted_track": has_muted_track,
        }

    if ct == "butterfly_25d":
        s_left = series[0]
        if len(series) >= 2:
            s_right = series[1]
            left_abs = [abs(float(v if v is not None else 0.0)) for v in s_left.values[: len(cats)]]
            right_abs = [
                abs(float(s_right.values[i] if i < len(s_right.values) and s_right.values[i] is not None else 0.0))
                for i in range(len(cats))
            ]
            left_name = _scrub_dots(s_left.name)
            right_name = _scrub_dots(s_right.name)
        else:
            right_abs = [abs(float(v if v is not None else 0.0)) for v in s_left.values[: len(cats)]]
            left_abs = [round(v * 0.68, 2) for v in right_abs]
            left_name = "传统基线"
            right_name = _scrub_dots(s_left.name)
        left_neg = [-round(v, 6) for v in left_abs]
        right_pos = [round(v, 6) for v in right_abs]
        raw_w_peak = max(left_abs + right_abs + [1.0]) * 1.18
        w_mag = 10.0 ** math.floor(math.log10(max(1.0, raw_w_peak)))
        wing_step = w_mag
        for mult_w in (0.1, 0.2, 0.25, 0.4, 0.5, 1.0, 2.0, 2.5, 4.0, 5.0, 10.0):
            cand_s = mult_w * w_mag
            if 2 <= math.ceil(raw_w_peak / cand_s) <= 3:
                wing_step = cand_s
                break
        wing_max = float(math.ceil(raw_w_peak / wing_step) * wing_step)
        headers = ["指标", left_name, right_name]
        rows = [[cats[ri], left_neg[ri], right_pos[ri]] for ri in range(len(cats))]
        return {
            "headers": headers,
            "rows": rows,
            "left_neg": left_neg,
            "left_abs": left_abs,
            "right_pos": right_pos,
            "left_name": left_name,
            "right_name": right_name,
            "wing_max": wing_max,
            "wing_step": float(wing_step),
        }

    if ct == "funnel_25d":
        ser0 = series[0]
        f_vals = [max(0.0, float(v if v is not None else 0.0)) for v in ser0.values[: len(cats)]]
        f_max = max(f_vals + [1.0])
        pad_vals = [round((f_max - v) * 0.5, 6) for v in f_vals]
        top_v = f_vals[0] if (f_vals and f_vals[0] > 0) else f_max
        pct_from_top = [round(v / max(1e-9, top_v) * 100.0, 1) for v in f_vals]
        step_rates = [
            round(f_vals[i] / max(1e-9, f_vals[i - 1]) * 100.0, 1) if f_vals[i - 1] > 0 else 0.0
            for i in range(1, len(f_vals))
        ]
        headers = ["阶段", "居中垫底", _scrub_dots(ser0.name)]
        rows = [[cats[ri], pad_vals[ri], f_vals[ri]] for ri in range(len(cats))]
        return {
            "headers": headers,
            "rows": rows,
            "pad_vals": pad_vals,
            "f_vals": f_vals,
            "f_max": f_max,
            "pct_from_top": pct_from_top,
            "step_rates": step_rates,
        }

    headers = ["类别"] + [_scrub_dots(s.name) for s in series]
    cols = [[float(s.values[ri] if s.values[ri] is not None else 0.0) for ri in range(len(cats))] for s in series]
    ser_cols = [_col_letter(2 + si) for si in range(len(series))]
    col_cursor = 2 + len(series)
    err_cols: dict[int, tuple[str, list[float]]] = {}
    for si, ser in enumerate(series):
        if len(ser.error) >= len(cats) and any((v or 0.0) > 0 for v in ser.error[: len(cats)]):
            e_vals = [abs(float(v or 0.0)) for v in ser.error[: len(cats)]]
            e_col = _col_letter(col_cursor)
            headers.append(f"{_scrub_dots(ser.name)}_误差")
            cols.append(e_vals)
            err_cols[si] = (e_col, e_vals)
            col_cursor += 1

    ref_col = ""
    if ref_info is not None and ct in _REF_LINE_TYPES:
        ref_col = _col_letter(col_cursor)
        headers.append(ref_info[1])
        cols.append([ref_info[0]] * len(cats))
        col_cursor += 1

    rows = [[cats[ri]] + [c[ri] for c in cols] for ri in range(len(cats))]
    return {
        "headers": headers,
        "rows": rows,
        "ser_cols": ser_cols,
        "err_cols": err_cols,
        "ref_col": ref_col,
        "ref_info": ref_info,
    }


def _build_chart_xlsx_bytes(chart: ChartSpec, palette: Palette | None = None) -> bytes:
    """Synthesize a valid minimal OOXML `.xlsx` workbook backing any of the 23 native chart types."""
    issues = validate_chart_data(chart)
    if issues:
        raise ValueError("; ".join(item["detail"] for item in issues))

    plan = _plan_chart_workbook_table(chart, palette)
    headers: list[str] = plan["headers"]
    data_rows: list[list[Any]] = plan["rows"]

    rows_xml: list[str] = []
    hdr_cells: list[str] = []
    for ci_1b, h_txt in enumerate(headers, start=1):
        col = _col_letter(ci_1b)
        name_esc = _scrub_dots(str(h_txt)).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        hdr_cells.append(f'<c r="{col}1" t="inlineStr"><is><t>{name_esc}</t></is></c>')
    rows_xml.append(f'<row r="1">{"".join(hdr_cells)}</row>')

    for ri_1b, d_row in enumerate(data_rows, start=2):
        cat_esc = _scrub_dots(str(d_row[0])).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        cells = [f'<c r="A{ri_1b}" t="inlineStr"><is><t>{cat_esc}</t></is></c>']
        for ci_1b in range(2, len(d_row) + 1):
            raw_cell = d_row[ci_1b - 1]
            if raw_cell is None:
                continue
            col = _col_letter(ci_1b)
            cells.append(f'<c r="{col}{ri_1b}"><v>{float(raw_cell)}</v></c>')
        rows_xml.append(f'<row r="{ri_1b}">{"".join(cells)}</row>')

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{_XLSX_NS}"><sheetData>{"".join(rows_xml)}</sheetData></worksheet>'
    ).encode("utf-8")
    ct_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '</Types>'
    ).encode("utf-8")
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    ).encode("utf-8")
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<workbook xmlns="{_XLSX_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>'
        '</workbook>'
    ).encode("utf-8")
    wb_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '</Relationships>'
    ).encode("utf-8")

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
    return buf.getvalue()


_VIEW3D_PRESETS: dict[str, dict[str, str]] = {
    "cylinder_3d": {"rotX": "12", "rotY": "0", "depthPercent": "110", "rAngAx": "1", "perspective": "0"},
    "cylinder_target_3d": {"rotX": "13", "rotY": "0", "depthPercent": "115", "rAngAx": "1", "perspective": "0"},
    "column_3d": {"rotX": "15", "rotY": "20", "depthPercent": "108", "rAngAx": "1", "perspective": "0"},
    "stacked_column_3d": {"rotX": "15", "rotY": "20", "depthPercent": "105", "rAngAx": "1", "perspective": "0"},
    "percent_stacked_column_3d": {"rotX": "15", "rotY": "20", "depthPercent": "105", "rAngAx": "1", "perspective": "0"},
    "cone_3d": {"rotX": "12", "rotY": "0", "depthPercent": "110", "rAngAx": "1", "perspective": "0"},
    "pyramid_3d": {"rotX": "15", "rotY": "20", "depthPercent": "110", "rAngAx": "1", "perspective": "0"},
    "bar_3d": {"rotX": "14", "rotY": "18", "depthPercent": "110", "rAngAx": "1", "perspective": "0"},
    "area_3d": {"rotX": "15", "rotY": "20", "depthPercent": "125", "rAngAx": "1", "perspective": "0"},
    "matrix_3d": {"rotX": "20", "rotY": "28", "depthPercent": "145", "rAngAx": "0", "perspective": "22"},
    "pie_3d": {"rotX": "50", "rotY": "320", "depthPercent": "100", "rAngAx": "0"},
}

VIEW3D_CHART_TYPES: frozenset[str] = frozenset(_VIEW3D_PRESETS.keys())

_BAR3D_SHAPES: dict[str, str] = {
    "cylinder_3d": "cylinder",
    "cylinder_target_3d": "cylinder",
    "column_3d": "box",
    "bar_3d": "box",
    "stacked_column_3d": "box",
    "percent_stacked_column_3d": "box",
    "cone_3d": "cone",
    "pyramid_3d": "pyramid",
    "matrix_3d": "box",
}

_CHART_TYPES_2D: frozenset[str] = frozenset(CHART_TYPES_2D)
_BAR2D_TYPES: frozenset[str] = frozenset()
_HORIZ_BAR_TYPES: frozenset[str] = frozenset({"bar_3d", "progress_bar_2d", "butterfly_25d", "funnel_25d"})
_CIRCULAR_TYPES: frozenset[str] = frozenset({"pie_3d", "doughnut_2d", "doughnut_kpi", "gauge_half_25d"})
# Value axes PowerPoint may scale on its own (positions, not lengths); every other cartesian type starts at zero.
_AUTO_MIN_TYPES: frozenset[str] = frozenset({"radar_2d"})


def _safe_float(v: Any) -> float | None:
    try:
        return None if v is None or isinstance(v, bool) else float(v)
    except (TypeError, ValueError):
        return None
_XY_NUMERIC_TYPES: frozenset[str] = frozenset({"bubble_2d"})
_REF_LINE_TYPES: frozenset[str] = frozenset({
    "glow_area_2d",
    "waterfall_2d",
    "combo_column_line",
})
_LINE2D_MARKERS: tuple[str, ...] = ("circle", "diamond", "square", "triangle")
_TREND_ARROW_TYPES: frozenset[str] = frozenset({
    "cylinder_3d",
    "cylinder_target_3d",
    "column_3d",
    "stacked_column_3d",
    "cone_3d",
    "pyramid_3d",
    "area_3d",
})


def _append_sp3d_lighting_and_bevel(sp_pr: ET._Element, *, chart_type: str = "") -> None:
    """Append 3D shadow, camera/lightRig, and bevel/material in strict ECMA-376 <a:spPr> order."""
    eff = ET.SubElement(sp_pr, A + "effectLst")
    shdw = ET.SubElement(
        eff, A + "outerShdw",
        blurRad="50800", dist="38100", dir="2700000", algn="tl", rotWithShape="0",
    )
    ET.SubElement(ET.SubElement(shdw, A + "prstClr", val="black"), A + "alpha", val="38000")
    s3d = ET.SubElement(sp_pr, A + "scene3d")
    ET.SubElement(s3d, A + "camera", prst="orthographicFront")
    ET.SubElement(s3d, A + "lightRig", rig="threePt", dir="tl")
    ct_norm = str(chart_type or "").strip().lower()
    if ct_norm in ("column_3d", "stacked_column_3d", "percent_stacked_column_3d", "bar_3d"):
        # Opaque crisp plastic material + top-left key light cleanly separates front, top, and right 3D faces
        sp3d = ET.SubElement(sp_pr, A + "sp3d", contourW="0", prstMaterial="plastic")
        ET.SubElement(sp3d, A + "bevelT", w="9525", h="0")
    elif ct_norm == "cylinder_3d":
        sp3d = ET.SubElement(sp_pr, A + "sp3d", contourW="0", prstMaterial="plastic")
        ET.SubElement(sp3d, A + "bevelT", w="19050", h="9525")
    elif ct_norm in ("cone_3d", "pyramid_3d"):
        sp3d = ET.SubElement(sp_pr, A + "sp3d", contourW="0", prstMaterial="plastic")
        ET.SubElement(sp3d, A + "bevelT", w="12700", h="6350")
    elif ct_norm == "area_3d":
        sp3d = ET.SubElement(sp_pr, A + "sp3d", contourW="0", prstMaterial="warmMatte")
        ET.SubElement(sp3d, A + "bevelT", w="12700", h="6350")
    elif ct_norm in _CIRCULAR_TYPES:
        sp3d = ET.SubElement(sp_pr, A + "sp3d", contourW="0", prstMaterial="warmMatte")
        ET.SubElement(sp3d, A + "bevelT", w="25400", h="12700")
    else:
        sp3d = ET.SubElement(sp_pr, A + "sp3d", contourW="0", prstMaterial="plastic")
        ET.SubElement(sp3d, A + "bevelT", w="19050", h="9525")


def _append_view3d_and_surfaces(ch_el: ET._Element, chart_type: str) -> None:
    """Append ECMA-376 <c:view3D> and clean transparent 3D floor/walls strictly before <c:plotArea>."""
    preset = _VIEW3D_PRESETS.get(chart_type)
    if not preset:
        return
    v3d = ET.SubElement(ch_el, C + "view3D")
    for tag in ("rotX", "rotY", "depthPercent", "rAngAx", "perspective"):
        if tag in preset:
            ET.SubElement(v3d, C + tag, val=preset[tag])
    for wall_tag in ("floor", "sideWall", "backWall"):
        wall = ET.SubElement(ch_el, C + wall_tag)
        ET.SubElement(wall, C + "thickness", val="0")
        sp_pr = ET.SubElement(wall, C + "spPr")
        ET.SubElement(sp_pr, A + "noFill")
        ET.SubElement(ET.SubElement(sp_pr, A + "ln"), A + "noFill")


def _append_axis_txpr(parent: ET._Element, font_family: str, sz: str, color_hex: str, *, bold: bool = False) -> None:
    tx = ET.SubElement(parent, C + "txPr")
    ET.SubElement(tx, A + "bodyPr")
    ET.SubElement(tx, A + "lstStyle")
    p = ET.SubElement(tx, A + "p")
    rpr_attrs = {"sz": sz}
    if bold:
        rpr_attrs["b"] = "1"
    rpr = ET.SubElement(ET.SubElement(p, A + "pPr"), A + "defRPr", **rpr_attrs)
    ET.SubElement(ET.SubElement(rpr, A + "solidFill"), A + "srgbClr", val=clamp_hex(color_hex))
    ET.SubElement(rpr, A + "latin", typeface=font_family)
    ET.SubElement(rpr, A + "ea", typeface=font_family)


def _append_circular_dpt_fills(
    ser_el: ET._Element,
    n_cats: int,
    palette: Palette,
    series_colors: list[str],
    *,
    explode_first: bool,
    flat_2d: bool = False,
) -> None:
    """Emit sliced <c:dPt> segments (3D gradient beveled for pie_3d, or flat publication style for doughnut_2d)."""
    base_dark = palette.dark if palette.is_dark_stage else palette.primary
    n_pal = max(1, len(series_colors))
    for pi in range(n_cats):
        dpt = ET.SubElement(ser_el, C + "dPt")
        ET.SubElement(dpt, C + "idx", val=str(pi))
        ET.SubElement(dpt, C + "bubble3D", val="0")
        if explode_first and pi == 0 and not flat_2d:
            ET.SubElement(dpt, C + "explosion", val="14")
        p_hex = clamp_hex(series_colors[pi % n_pal])
        if pi >= n_pal:
            tint_target = "FFFFFF" if (pi // n_pal) % 2 == 1 else palette.primary
            p_hex = mix_hex(p_hex, tint_target, 0.25)
        dsp = ET.SubElement(dpt, C + "spPr")
        if flat_2d:
            ET.SubElement(ET.SubElement(dsp, A + "solidFill"), A + "srgbClr", val=p_hex)
            ET.SubElement(
                ET.SubElement(ET.SubElement(dsp, A + "ln", w="19050"), A + "solidFill"),
                A + "srgbClr",
                val=clamp_hex(palette.card_bg),
            )
        else:
            gf = ET.SubElement(dsp, A + "gradFill", flip="none", rotWithShape="1")
            gsl = ET.SubElement(gf, A + "gsLst")
            gs0 = ET.SubElement(gsl, A + "gs", pos="0")
            ET.SubElement(gs0, A + "srgbClr", val=mix_hex(p_hex, "FFFFFF", 0.34))
            gs1 = ET.SubElement(gsl, A + "gs", pos="100000")
            ET.SubElement(gs1, A + "srgbClr", val=mix_hex(p_hex, base_dark, 0.28))
            ET.SubElement(gf, A + "lin", ang="2700000", scaled="1")
            ET.SubElement(ET.SubElement(ET.SubElement(dsp, A + "ln", w="15240"), A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_bg))
            _append_sp3d_lighting_and_bevel(dsp, chart_type="pie_3d")


def _append_dlbls_txpr(
    dlbls: ET._Element,
    palette: Palette,
    font_family: str,
    *,
    color_hex: str | None = None,
    sz: str = "1150",
) -> None:
    dl_tx = ET.SubElement(dlbls, C + "txPr")
    ET.SubElement(dl_tx, A + "bodyPr")
    ET.SubElement(dl_tx, A + "lstStyle")
    dl_p = ET.SubElement(dl_tx, A + "p")
    dl_rpr = ET.SubElement(ET.SubElement(dl_p, A + "pPr"), A + "defRPr", sz=sz, b="1")
    txt_clr = clamp_hex(color_hex) if color_hex else ("FFFFFF" if palette.is_dark_stage else clamp_hex(palette.text_main))
    ET.SubElement(ET.SubElement(dl_rpr, A + "solidFill"), A + "srgbClr", val=txt_clr)
    ET.SubElement(dl_rpr, A + "latin", typeface=font_family)
    ET.SubElement(dl_rpr, A + "ea", typeface=font_family)


def _append_single_series_bar_dpts(
    ser_el: ET._Element,
    n_cats: int,
    s_hex: str,
    peak_idx: int,
    peak_hex: str,
    palette: Palette,
    chart_type: str,
) -> None:
    """Give single-series 3D bars visual focal hierarchy by highlighting the peak bar with 3D bevels."""
    is_horiz = chart_type in _HORIZ_BAR_TYPES
    no_wire = chart_type in ("cylinder_3d", "cone_3d", "pyramid_3d")
    base_dark = palette.dark if palette.is_dark_stage else palette.primary
    ang = "0" if is_horiz else "5400000"
    for pi in range(n_cats):
        dpt = ET.SubElement(ser_el, C + "dPt")
        ET.SubElement(dpt, C + "idx", val=str(pi))
        ET.SubElement(dpt, C + "invertIfNegative", val="0")
        dsp = ET.SubElement(dpt, C + "spPr")
        c_hex = clamp_hex(peak_hex if pi == peak_idx else mix_hex(s_hex, base_dark, 0.16))
        gf = ET.SubElement(dsp, A + "gradFill", flip="none", rotWithShape="1")
        gsl = ET.SubElement(gf, A + "gsLst")
        top_mix = (0.34 if no_wire else 0.24) if pi == peak_idx else (0.26 if no_wire else 0.20)
        ET.SubElement(ET.SubElement(gsl, A + "gs", pos="0"), A + "srgbClr", val=mix_hex(c_hex, "FFFFFF", top_mix))
        ET.SubElement(ET.SubElement(gsl, A + "gs", pos="44000"), A + "srgbClr", val=c_hex)
        ET.SubElement(ET.SubElement(gsl, A + "gs", pos="100000"), A + "srgbClr", val=mix_hex(c_hex, base_dark, 0.44))
        ET.SubElement(gf, A + "lin", ang=ang, scaled="1")
        if no_wire:
            ET.SubElement(ET.SubElement(dsp, A + "ln"), A + "noFill")
        else:
            ln = ET.SubElement(dsp, A + "ln", w="5080" if pi == peak_idx else "3810")
            ET.SubElement(
                ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=mix_hex(c_hex, "FFFFFF", 0.40)),
                A + "alpha",
                val="42000" if pi == peak_idx else "24000",
            )
        _append_sp3d_lighting_and_bevel(dsp, chart_type=chart_type)


def _append_err_bars_el(
    ser_el: ET._Element,
    err_col: str,
    err_vals: list[float],
    palette: Palette,
    *,
    include_err_dir_y: bool = False,
) -> None:
    """Emit schema-valid ECMA-376 <c:errBars> backed by Sheet1 error column."""
    if not err_col or not err_vals:
        return
    eb = ET.SubElement(ser_el, C + "errBars")
    if include_err_dir_y:
        ET.SubElement(eb, C + "errDir", val="y")
    ET.SubElement(eb, C + "errBarType", val="both")
    ET.SubElement(eb, C + "errValType", val="cust")
    ET.SubElement(eb, C + "noEndCap", val="0")
    n_pts = len(err_vals)
    for side in ("plus", "minus"):
        side_el = ET.SubElement(eb, C + side)
        nr = ET.SubElement(side_el, C + "numRef")
        ET.SubElement(nr, C + "f").text = f"Sheet1!${err_col}$2:${err_col}${n_pts + 1}"
        nc = ET.SubElement(nr, C + "numCache")
        ET.SubElement(nc, C + "formatCode").text = "General"
        ET.SubElement(nc, C + "ptCount", val=str(n_pts))
        for idx_e, ev in enumerate(err_vals):
            ET.SubElement(ET.SubElement(nc, C + "pt", idx=str(idx_e)), C + "v").text = str(float(ev))
    eb_sp = ET.SubElement(eb, C + "spPr")
    eb_clr = "E2E8F0" if palette.is_dark_stage else "334155"
    eb_ln = ET.SubElement(eb_sp, A + "ln", w="15875", cap="flat")
    ET.SubElement(ET.SubElement(eb_ln, A + "solidFill"), A + "srgbClr", val=eb_clr)


def _append_axis_title_el(
    ax_el: ET._Element,
    title_txt: str,
    font_family: str,
    color_hex: str,
    *,
    vertical: bool = False,
    is_mini_box: bool = False,
) -> None:
    clean_t = _scrub_dots(str(title_txt or "").strip())
    if not clean_t or is_mini_box:
        return
    t_el = ET.SubElement(ax_el, C + "title")
    tx = ET.SubElement(t_el, C + "tx")
    rich = ET.SubElement(tx, C + "rich")
    bp_attrs = {"rot": "-5400000", "vert": "horz"} if vertical else {}
    ET.SubElement(rich, A + "bodyPr", **bp_attrs)
    ET.SubElement(rich, A + "lstStyle")
    p = ET.SubElement(rich, A + "p")
    r = ET.SubElement(p, A + "r")
    rpr = ET.SubElement(r, A + "rPr", lang="zh-CN", sz="850", b="1")
    ET.SubElement(ET.SubElement(rpr, A + "solidFill"), A + "srgbClr", val=clamp_hex(color_hex))
    ET.SubElement(rpr, A + "latin", typeface=font_family)
    ET.SubElement(rpr, A + "ea", typeface=font_family)
    ET.SubElement(r, A + "t").text = clean_t
    ET.SubElement(t_el, C + "overlay", val="0")


def _append_num_ref(parent: ET._Element, tag_name: str, col_let: str, vals: Sequence[float], fmt: str = "General") -> None:
    el = ET.SubElement(parent, C + tag_name)
    nr = ET.SubElement(el, C + "numRef")
    n_pts = len(vals)
    ET.SubElement(nr, C + "f").text = f"Sheet1!${col_let}$2:${col_let}${n_pts + 1}"
    nc = ET.SubElement(nr, C + "numCache")
    ET.SubElement(nc, C + "formatCode").text = fmt
    ET.SubElement(nc, C + "ptCount", val=str(n_pts))
    for ci, v in enumerate(vals):
        ET.SubElement(ET.SubElement(nc, C + "pt", idx=str(ci)), C + "v").text = str(float(v))


def _append_cat_str_ref(parent: ET._Element, cats: Sequence[str]) -> None:
    n_cats = len(cats)
    cat_el = ET.SubElement(parent, C + "cat")
    csr = ET.SubElement(cat_el, C + "strRef")
    ET.SubElement(csr, C + "f").text = f"Sheet1!$A$2:$A${n_cats + 1}"
    csc = ET.SubElement(csr, C + "strCache")
    ET.SubElement(csc, C + "ptCount", val=str(n_cats))
    for ci, c_name in enumerate(cats):
        ET.SubElement(ET.SubElement(csc, C + "pt", idx=str(ci)), C + "v").text = _scrub_dots(str(c_name))


def _append_ser_tx_ref(ser_el: ET._Element, col_let: str, name_txt: str) -> None:
    tx = ET.SubElement(ser_el, C + "tx")
    sr = ET.SubElement(tx, C + "strRef")
    ET.SubElement(sr, C + "f").text = f"Sheet1!${col_let}$1"
    sc = ET.SubElement(sr, C + "strCache")
    ET.SubElement(sc, C + "ptCount", val="1")
    ET.SubElement(ET.SubElement(sc, C + "pt", idx="0"), C + "v").text = _scrub_dots(str(name_txt))


def _append_25d_bar_polish(sp_pr: ET._Element, base_hex: str, *, is_dark: bool, is_horiz: bool = False) -> None:
    """Attach soft elevation shadow and subtle crystal micro-bevel onto 2D bar/doughnut <c:spPr>."""
    eff = ET.SubElement(sp_pr, A + "effectLst")
    shdw = ET.SubElement(
        eff,
        A + "outerShdw",
        blurRad="38100",
        dist="19050",
        dir="2700000" if not is_horiz else "5400000",
        algn="tl",
        rotWithShape="0",
    )
    ET.SubElement(
        ET.SubElement(shdw, A + "srgbClr", val="000000" if is_dark else clamp_hex(mix_hex(base_hex, "0F172A", 0.55))),
        A + "alpha",
        val="36000" if is_dark else "22000",
    )
    s3d = ET.SubElement(sp_pr, A + "scene3d")
    ET.SubElement(s3d, A + "camera", prst="orthographicFront")
    ET.SubElement(s3d, A + "lightRig", rig="threePt", dir="tl")
    sp3d = ET.SubElement(sp_pr, A + "sp3d", contourW="0", prstMaterial="plastic")
    ET.SubElement(sp3d, A + "bevelT", w="12700", h="6350")


def _append_line_glow_or_shadow(sp_pr: ET._Element, color_hex: str, *, is_dark: bool) -> None:
    eff = ET.SubElement(sp_pr, A + "effectLst")
    if is_dark:
        glw = ET.SubElement(eff, A + "glow", rad="38100")
        ET.SubElement(ET.SubElement(glw, A + "srgbClr", val=clamp_hex(color_hex)), A + "alpha", val="42000")
    else:
        shdw = ET.SubElement(eff, A + "outerShdw", blurRad="25400", dist="12700", dir="5400000", algn="ctr", rotWithShape="0")
        ET.SubElement(ET.SubElement(shdw, A + "srgbClr", val=clamp_hex(color_hex)), A + "alpha", val="28000")


def _style_chart_series_2d(
    ser_el: ET._Element,
    chart_type: str,
    s_hex: str,
    n_cats: int,
    palette: Palette,
    series_colors: list[str],
    *,
    si: int = 0,
) -> None:
    """Attach high-craft 2.5D crystal bevels, dimensional gradients, and neon line luminescence onto ``ser_el``."""
    sp_pr = ET.SubElement(ser_el, C + "spPr")
    hx = clamp_hex(s_hex)
    is_dark = palette.is_dark_stage
    if chart_type in ("doughnut_2d", "doughnut_kpi"):
        ET.SubElement(sp_pr, A + "noFill")
        ET.SubElement(ET.SubElement(sp_pr, A + "ln"), A + "noFill")
        _append_circular_dpt_fills(
            ser_el,
            n_cats,
            palette,
            series_colors,
            explode_first=False,
            flat_2d=False,
        )
    elif chart_type == "_neon_line":
        ET.SubElement(sp_pr, A + "noFill")
        ln = ET.SubElement(sp_pr, A + "ln", w="31750", cap="rnd")
        ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=hx)
        ET.SubElement(ln, A + "round")
        _append_line_glow_or_shadow(sp_pr, hx, is_dark=is_dark)
        marker = ET.SubElement(ser_el, C + "marker")
        ET.SubElement(marker, C + "symbol", val=_LINE2D_MARKERS[si % len(_LINE2D_MARKERS)])
        ET.SubElement(marker, C + "size", val="7")
        msp = ET.SubElement(marker, C + "spPr")
        ET.SubElement(ET.SubElement(msp, A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_bg))
        mln = ET.SubElement(msp, A + "ln", w="22225")
        ET.SubElement(ET.SubElement(mln, A + "solidFill"), A + "srgbClr", val=hx)
    elif chart_type == "radar_2d":
        sf = ET.SubElement(sp_pr, A + "solidFill")
        ET.SubElement(ET.SubElement(sf, A + "srgbClr", val=hx), A + "alpha", val="30000" if is_dark else "24000")
        ln = ET.SubElement(sp_pr, A + "ln", w="28575", cap="rnd")
        ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=hx)
        ET.SubElement(ln, A + "round")
        _append_line_glow_or_shadow(sp_pr, hx, is_dark=is_dark)
        marker = ET.SubElement(ser_el, C + "marker")
        ET.SubElement(marker, C + "symbol", val="circle")
        ET.SubElement(marker, C + "size", val="7")
        msp = ET.SubElement(marker, C + "spPr")
        ET.SubElement(ET.SubElement(msp, A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_bg))
        mln = ET.SubElement(msp, A + "ln", w="19050")
        ET.SubElement(ET.SubElement(mln, A + "solidFill"), A + "srgbClr", val=hx)
    else:
        # combo_column_line & 2.5D bars: dimensional 3-stop gradient + 2.5D crystal bevel
        is_h_bar = chart_type in ("butterfly_25d", "funnel_25d", "progress_bar_2d")
        gf = ET.SubElement(sp_pr, A + "gradFill", flip="none", rotWithShape="1")
        gsl = ET.SubElement(gf, A + "gsLst")
        top_tint = mix_hex(hx, "FFFFFF", 0.26 if is_dark else 0.18)
        bot_shade = mix_hex(hx, palette.dark if is_dark else "0F172A", 0.38 if is_dark else 0.24)
        if is_h_bar:
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="0"), A + "srgbClr", val=bot_shade)
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="55000"), A + "srgbClr", val=hx)
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="100000"), A + "srgbClr", val=top_tint)
            ET.SubElement(gf, A + "lin", ang="0", scaled="1")
        else:
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="0"), A + "srgbClr", val=top_tint)
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="48000"), A + "srgbClr", val=hx)
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="100000"), A + "srgbClr", val=bot_shade)
            ET.SubElement(gf, A + "lin", ang="5400000", scaled="1")
        ln = ET.SubElement(sp_pr, A + "ln", w="6350")
        ET.SubElement(
            ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=mix_hex(hx, "FFFFFF", 0.38)),
            A + "alpha",
            val="45000" if is_dark else "30000",
        )
        _append_25d_bar_polish(sp_pr, hx, is_dark=is_dark, is_horiz=is_h_bar)
        ET.SubElement(ser_el, C + "invertIfNegative", val="0")


def _style_chart_series(
    ser_el: ET._Element,
    chart_type: str,
    s_hex: str,
    n_cats: int,
    palette: Palette,
    series_colors: list[str],
    *,
    peak_highlight: tuple[int, str] | None = None,
    si: int = 0,
) -> None:
    """Attach ECMA-376 <c:spPr> (fill -> ln -> effectLst -> scene3d -> sp3d) before <c:cat>/<c:val>."""
    if chart_type in _CHART_TYPES_2D or chart_type == "_neon_line":
        _style_chart_series_2d(
            ser_el,
            chart_type,
            s_hex,
            n_cats,
            palette,
            series_colors,
            si=si,
        )
        return
    sp_pr = ET.SubElement(ser_el, C + "spPr")
    base_dark = palette.dark if palette.is_dark_stage else palette.primary
    if chart_type in _CIRCULAR_TYPES:
        ET.SubElement(sp_pr, A + "noFill")
        ET.SubElement(ET.SubElement(sp_pr, A + "ln"), A + "noFill")
        _append_sp3d_lighting_and_bevel(sp_pr, chart_type=chart_type)
        _append_circular_dpt_fills(
            ser_el,
            n_cats,
            palette,
            series_colors,
            explode_first=True,
        )
    elif chart_type == "area_3d":
        gf = ET.SubElement(sp_pr, A + "gradFill", flip="none", rotWithShape="1")
        gsl = ET.SubElement(gf, A + "gsLst")
        gs0 = ET.SubElement(gsl, A + "gs", pos="0")
        ET.SubElement(ET.SubElement(gs0, A + "srgbClr", val=mix_hex(s_hex, "FFFFFF", 0.26)), A + "alpha", val="94000")
        gs1 = ET.SubElement(gsl, A + "gs", pos="46000")
        ET.SubElement(ET.SubElement(gs1, A + "srgbClr", val=s_hex), A + "alpha", val="91000")
        gs2 = ET.SubElement(gsl, A + "gs", pos="100000")
        ET.SubElement(ET.SubElement(gs2, A + "srgbClr", val=mix_hex(s_hex, base_dark, 0.42)), A + "alpha", val="88000")
        ET.SubElement(gf, A + "lin", ang="5400000", scaled="1")
        ln = ET.SubElement(sp_pr, A + "ln", w="7620")
        ET.SubElement(
            ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=mix_hex(s_hex, "FFFFFF", 0.48)),
            A + "alpha",
            val="55000",
        )
        _append_sp3d_lighting_and_bevel(sp_pr, chart_type=chart_type)
    else:
        no_wire = chart_type in ("cylinder_3d", "cylinder_target_3d", "cone_3d", "pyramid_3d")
        gf = ET.SubElement(sp_pr, A + "gradFill", flip="none", rotWithShape="1")
        gsl = ET.SubElement(gf, A + "gsLst")
        gs0 = ET.SubElement(gsl, A + "gs", pos="0")
        ET.SubElement(gs0, A + "srgbClr", val=mix_hex(s_hex, "FFFFFF", 0.28 if no_wire else 0.22))
        gs1 = ET.SubElement(gsl, A + "gs", pos="44000")
        ET.SubElement(gs1, A + "srgbClr", val=s_hex)
        gs2 = ET.SubElement(gsl, A + "gs", pos="100000")
        ET.SubElement(gs2, A + "srgbClr", val=mix_hex(s_hex, base_dark, 0.44))
        ET.SubElement(gf, A + "lin", ang="0" if chart_type == "bar_3d" else "5400000", scaled="1")
        if no_wire:
            ET.SubElement(ET.SubElement(sp_pr, A + "ln"), A + "noFill")
        else:
            ln = ET.SubElement(sp_pr, A + "ln", w="3810")
            ET.SubElement(
                ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=mix_hex(s_hex, "FFFFFF", 0.36)),
                A + "alpha",
                val="24000",
            )
        _append_sp3d_lighting_and_bevel(sp_pr, chart_type=chart_type)
        ET.SubElement(ser_el, C + "invertIfNegative", val="0")
        if peak_highlight is not None:
            _append_single_series_bar_dpts(ser_el, n_cats, s_hex, peak_highlight[0], peak_highlight[1], palette, chart_type)


def _emit_ser_node(
    plot_el: ET._Element,
    si: int,
    ser: ChartSeriesSpec,
    style_ct: str,
    s_hex: str,
    cats: list[str],
    palette: Palette,
    font_family: str,
    series_colors: list[str],
    *,
    shape_ct: str | None = None,
    peak_highlight: tuple[int, str] | None = None,
    col_override: str | None = None,
    ser_idx_override: int | None = None,
    err_info: tuple[str, list[float]] | None = None,
    smooth_line: bool | None = None,
    hide_label_indices: Sequence[int] | None = None,
) -> ET._Element:
    n_cats = len(cats)
    eff_idx = ser_idx_override if ser_idx_override is not None else si
    ser_el = ET.SubElement(plot_el, C + "ser")
    ET.SubElement(ser_el, C + "idx", val=str(eff_idx))
    ET.SubElement(ser_el, C + "order", val=str(eff_idx))
    col_let = col_override or _col_letter(si + 2)
    _append_ser_tx_ref(ser_el, col_let, ser.name)

    _style_chart_series(
        ser_el,
        style_ct,
        s_hex,
        n_cats,
        palette,
        series_colors,
        peak_highlight=peak_highlight,
        si=si,
    )

    if hide_label_indices:
        sdl = ET.SubElement(ser_el, C + "dLbls")
        for h_idx in hide_label_indices:
            dl_h = ET.SubElement(sdl, C + "dLbl")
            ET.SubElement(dl_h, C + "idx", val=str(int(h_idx)))
            ET.SubElement(dl_h, C + "delete", val="1")
        ET.SubElement(sdl, C + "showLegendKey", val="0")
        ET.SubElement(sdl, C + "showVal", val="1")
        ET.SubElement(sdl, C + "showCatName", val="0")
        ET.SubElement(sdl, C + "showSerName", val="0")
        ET.SubElement(sdl, C + "showPercent", val="0")

    if err_info is not None and style_ct in ("combo_column_line", "_neon_line"):
        _append_err_bars_el(
            ser_el,
            err_info[0],
            err_info[1],
            palette,
            include_err_dir_y=(style_ct == "_neon_line"),
        )

    _append_cat_str_ref(ser_el, cats)
    _append_num_ref(ser_el, "val", col_let, [float(ser.values[ci] or 0.0) for ci in range(n_cats)])

    if shape_ct:
        ET.SubElement(ser_el, C + "shape", val=shape_ct)
    elif style_ct == "_neon_line":
        use_sm = True if smooth_line is None else smooth_line
        ET.SubElement(ser_el, C + "smooth", val="1" if use_sm else "0")
    return ser_el


def _append_dlbls_block(
    plot_tag: ET._Element,
    ct: str,
    palette: Palette,
    font_family: str,
    chart: ChartSpec,
    *,
    is_mini_box: bool = False,
) -> None:
    dlbls = ET.SubElement(plot_tag, C + "dLbls")
    if chart.hide_data_labels:
        ET.SubElement(dlbls, C + "delete", val="1")
        return
    if chart.num_fmt:
        ET.SubElement(dlbls, C + "numFmt", formatCode=str(chart.num_fmt), sourceLinked="0")
    is_2d = ct in _CHART_TYPES_2D
    multi_col = (
        ct in _BAR3D_SHAPES
        and ct != "percent_stacked_column_3d"
        and (len(chart.series) > 1 or ct == "stacked_column_3d")
    )
    lbl_clr = harmonious_text_color_on(palette.card_bg, palette, min_ratio=4.5) if is_2d else None
    dlbl_sz = "700" if is_mini_box else ("900" if (is_2d or multi_col) else "1150")
    _append_dlbls_txpr(dlbls, palette, font_family, color_hex=lbl_clr, sz=dlbl_sz)
    compact = chart.compact_labels if chart.compact_labels is not None else (ct in _CIRCULAR_TYPES)
    if ct in _CIRCULAR_TYPES:
        ET.SubElement(dlbls, C + "showLegendKey", val="0")
        ET.SubElement(dlbls, C + "showVal", val="1" if chart.compact_labels is False else "0")
        ET.SubElement(dlbls, C + "showCatName", val="1" if chart.compact_labels is False else "0")
        ET.SubElement(dlbls, C + "showSerName", val="0")
        ET.SubElement(dlbls, C + "showPercent", val="1")
        ET.SubElement(dlbls, C + "showBubbleSize", val="0")
        ET.SubElement(dlbls, C + "showLeaderLines", val="1")
    elif is_2d:
        has_any_err = any(
            len(s.error) >= len(chart.categories) and any((v or 0.0) > 0 for v in s.error[: len(chart.categories)])
            for s in (chart.series or [])
        )
        crowded_2d = len(chart.series) > 3 or len(chart.categories) > 10
        if has_any_err and ct == "combo_column_line" and not crowded_2d:
            for child_tx in list(dlbls.findall(C + "txPr")):
                dlbls.remove(child_tx)
            _append_dlbls_txpr(dlbls, palette, font_family, color_hex="FFFFFF", sz=dlbl_sz)
            ET.SubElement(dlbls, C + "dLblPos", val="inEnd")
        ET.SubElement(dlbls, C + "showLegendKey", val="0")
        ET.SubElement(dlbls, C + "showVal", val="0" if (crowded_2d or compact) else "1")
        ET.SubElement(dlbls, C + "showCatName", val="1" if compact else "0")
        ET.SubElement(dlbls, C + "showSerName", val="0")
        ET.SubElement(dlbls, C + "showPercent", val="0")
    else:
        hide_val = ct in ("area_3d", "percent_stacked_column_3d") or (
            ct == "matrix_3d" and len(chart.series) * len(chart.categories) > 8 and chart.compact_labels is not False
        )
        ET.SubElement(dlbls, C + "showLegendKey", val="0")
        ET.SubElement(dlbls, C + "showVal", val="0" if (hide_val or compact) else "1")
        ET.SubElement(dlbls, C + "showCatName", val="1" if compact else "0")
        ET.SubElement(dlbls, C + "showSerName", val="0")
        ET.SubElement(dlbls, C + "showPercent", val="0")


def _build_chart_xml(
    chart: ChartSpec,
    palette: Palette,
    font_family: str,
    xlsx_rel_id: str,
    *,
    include_internal_title: bool = True,
    chart_box_pt: tuple[float, float, float, float] | None = None,
) -> bytes:
    """Build schema-clean native DrawingML ``<c:chartSpace>`` XML for 9 3D + 6 2D chart types."""
    issues = validate_chart_data(chart)
    if issues:
        raise ValueError("; ".join(item["detail"] for item in issues))

    is_mini_box = bool(
        chart_box_pt is not None and (float(chart_box_pt[2]) < 255.0 or float(chart_box_pt[3]) < 155.0)
    )

    ct = resolve_chart_type(chart, palette)
    is_2d = ct in _CHART_TYPES_2D

    nsmap = {"c": NS["c"], "a": NS["a"], "r": NS["r"]}
    cs = ET.Element(C + "chartSpace", nsmap=nsmap)
    ET.SubElement(cs, C + "date1904", val="0")
    ET.SubElement(cs, C + "lang", val="zh-CN")
    ET.SubElement(cs, C + "roundedCorners", val="0")

    if is_2d:
        ET.SubElement(cs, C + "style", val="2")
    else:
        mc_el = ET.SubElement(cs, f"{{{_MC_NS}}}AlternateContent", nsmap={"mc": _MC_NS})
        mc_choice = ET.SubElement(mc_el, f"{{{_MC_NS}}}Choice", Requires="c14", nsmap={"c14": _C14_NS})
        ET.SubElement(mc_choice, f"{{{_C14_NS}}}style", val="102")
        mc_fb = ET.SubElement(mc_el, f"{{{_MC_NS}}}Fallback")
        ET.SubElement(mc_fb, C + "style", val="2")

    ch_el = ET.SubElement(cs, C + "chart")
    title_raw = _scrub_dots((chart.title or "").strip())
    unit_raw = _scrub_dots((chart.unit or "").strip())
    if include_internal_title and (title_raw or unit_raw):
        if is_mini_box:
            short_t = re.sub(r"\s*[（(][^）)]*[）)]\s*$", "", title_raw).strip()
            if len(short_t) > 10:
                short_t = f"单位: {unit_raw}" if unit_raw else short_t[:10]
            elif unit_raw and unit_raw.lower() not in short_t.lower() and len(short_t) <= 10:
                short_t = f"{short_t} ({unit_raw})"
            t_text = short_t or (f"单位: {unit_raw}" if unit_raw else "核心指标")
        else:
            t_text = title_raw or "核心数据趋势"
            if unit_raw and f"({unit_raw.lower()})" not in t_text.lower() and unit_raw.lower() not in t_text.lower():
                t_text = f"{t_text} ({unit_raw})" if title_raw else f"单位: {unit_raw}"
        t_el = ET.SubElement(ch_el, C + "title")
        tx = ET.SubElement(t_el, C + "tx")
        rich = ET.SubElement(tx, C + "rich")
        ET.SubElement(rich, A + "bodyPr")
        ET.SubElement(rich, A + "lstStyle")
        p = ET.SubElement(rich, A + "p")
        has_top_callout = bool(chart.peak_callout) and not is_mini_box
        if has_top_callout:
            ET.SubElement(p, A + "pPr", algn="l")
        r = ET.SubElement(p, A + "r")
        title_sz = "850" if is_mini_box else ("1150" if has_top_callout else "1300")
        rpr = ET.SubElement(r, A + "rPr", lang="zh-CN", sz=title_sz, b="1")
        t_clr = "FFFFFF" if palette.is_dark_stage else clamp_hex(palette.primary)
        ET.SubElement(ET.SubElement(rpr, A + "solidFill"), A + "srgbClr", val=t_clr)
        ET.SubElement(rpr, A + "latin", typeface=font_family)
        ET.SubElement(rpr, A + "ea", typeface=font_family)
        ET.SubElement(r, A + "t").text = t_text
        t_lay = ET.SubElement(t_el, C + "layout")
        if has_top_callout:
            ml = ET.SubElement(t_lay, C + "manualLayout")
            ET.SubElement(ml, C + "xMode", val="edge")
            ET.SubElement(ml, C + "yMode", val="edge")
            ET.SubElement(ml, C + "x", val="0.025")
            ET.SubElement(ml, C + "y", val="0.025")
        ET.SubElement(t_el, C + "overlay", val="0")
    else:
        ET.SubElement(ch_el, C + "autoTitleDeleted", val="1")

    if not is_2d:
        _append_view3d_and_surfaces(ch_el, ct)

    pa = ET.SubElement(ch_el, C + "plotArea")
    ET.SubElement(pa, C + "layout")
    plan = _plan_chart_workbook_table(chart, palette)
    cats = [_scrub_dots(str(c)) for c in chart.categories]
    series_list = _materialize_chart_series(chart, palette)
    series_colors = _resolve_series_palette(
        chart,
        palette,
        count=max(6, len(cats) if ct in (_CIRCULAR_TYPES | {"bubble_2d"}) else len(series_list)),
    )
    err_cols_map: dict[int, tuple[str, list[float]]] = plan.get("err_cols") or {}
    hidden_legend_indices: list[int] = []
    force_hide_legend = False
    has_secondary_axes = False
    primary_line_tag: ET._Element | None = None
    next_ser_idx = 0

    ax_lbl_clr = mix_hex(palette.text_main, palette.text_muted, 0.25) if palette.is_dark_stage else palette.text_muted
    grid_clr = mix_hex(palette.card_border, palette.card_bg, 0.30 if is_2d else 0.0)

    if ct == "combo_column_line":
        if len(series_list) >= 2:
            sec_indices = [i for i, s in enumerate(series_list) if s.axis == "secondary"]
            if not sec_indices or len(sec_indices) == len(series_list):
                sec_indices = [len(series_list) - 1]
            sec_set = set(sec_indices)
            pri_pairs = [(i, series_list[i]) for i in range(len(series_list)) if i not in sec_set]
            sec_pairs = [(i, series_list[i]) for i in range(len(series_list)) if i in sec_set]
        else:
            pri_pairs = [(0, series_list[0])]
            sec_pairs = []

        bar_tag = ET.SubElement(pa, C + "barChart")
        ET.SubElement(bar_tag, C + "barDir", val="col")
        ET.SubElement(bar_tag, C + "grouping", val="clustered")
        ET.SubElement(bar_tag, C + "varyColors", val="0")
        for orig_i, ser_p in pri_pairs:
            s_hex = clamp_hex(series_colors[orig_i % len(series_colors)])
            _emit_ser_node(
                bar_tag,
                orig_i,
                ser_p,
                "combo_column_line",
                s_hex,
                cats,
                palette,
                font_family,
                series_colors,
                col_override=_col_letter(orig_i + 2),
                ser_idx_override=next_ser_idx,
                err_info=err_cols_map.get(orig_i),
            )
            next_ser_idx += 1
        _append_dlbls_block(bar_tag, "combo_column_line", palette, font_family, chart, is_mini_box=is_mini_box)
        ET.SubElement(bar_tag, C + "gapWidth", val="130")
        ET.SubElement(bar_tag, C + "overlap", val="-15")
        ET.SubElement(bar_tag, C + "axId", val="1001")
        ET.SubElement(bar_tag, C + "axId", val="1002")

        if sec_pairs:
            has_secondary_axes = True
            line_tag = ET.SubElement(pa, C + "lineChart")
            ET.SubElement(line_tag, C + "grouping", val="standard")
            ET.SubElement(line_tag, C + "varyColors", val="0")
            sec_lead_hex = _pick_contrasting_accent(series_colors[0], palette, series_colors)
            for k_sec, (orig_i, ser_s) in enumerate(sec_pairs):
                sec_hex = clamp_hex(
                    sec_lead_hex
                    if k_sec == 0
                    else series_colors[(orig_i + 1) % len(series_colors)]
                )
                _emit_ser_node(
                    line_tag,
                    orig_i,
                    ser_s,
                    "_neon_line",
                    sec_hex,
                    cats,
                    palette,
                    font_family,
                    series_colors,
                    col_override=_col_letter(orig_i + 2),
                    ser_idx_override=next_ser_idx,
                    err_info=err_cols_map.get(orig_i),
                    smooth_line=True,
                )
                next_ser_idx += 1
            dl_sec = ET.SubElement(line_tag, C + "dLbls")
            if chart.hide_data_labels:
                ET.SubElement(dl_sec, C + "delete", val="1")
            else:
                sec_fmt = str(chart.secondary_num_fmt or "").strip()
                if sec_fmt:
                    ET.SubElement(dl_sec, C + "numFmt", formatCode=sec_fmt, sourceLinked="0")
                _append_dlbls_txpr(
                    dl_sec,
                    palette,
                    font_family,
                    color_hex=sec_lead_hex if palette.is_dark_stage else harmonious_text_color_on(palette.card_bg, palette, min_ratio=4.5),
                    sz="700" if is_mini_box else "900",
                )
                ET.SubElement(dl_sec, C + "dLblPos", val="t")
                ET.SubElement(dl_sec, C + "showLegendKey", val="0")
                ET.SubElement(dl_sec, C + "showVal", val="1")
                ET.SubElement(dl_sec, C + "showCatName", val="0")
                ET.SubElement(dl_sec, C + "showSerName", val="0")
                ET.SubElement(dl_sec, C + "showPercent", val="0")
            ET.SubElement(line_tag, C + "marker", val="1")
            ET.SubElement(line_tag, C + "smooth", val="1")
            ET.SubElement(line_tag, C + "axId", val="2001")
            ET.SubElement(line_tag, C + "axId", val="2002")

    elif ct == "glow_area_2d":
        area_tag = ET.SubElement(pa, C + "areaChart")
        ET.SubElement(area_tag, C + "grouping", val="standard")
        ET.SubElement(area_tag, C + "varyColors", val="0")
        for si, ser in enumerate(series_list):
            s_hex = clamp_hex(series_colors[si % len(series_colors)])
            a_ser = ET.SubElement(area_tag, C + "ser")
            ET.SubElement(a_ser, C + "idx", val=str(next_ser_idx))
            ET.SubElement(a_ser, C + "order", val=str(next_ser_idx))
            col_let = _col_letter(si + 2)
            _append_ser_tx_ref(a_ser, col_let, ser.name)
            asp = ET.SubElement(a_ser, C + "spPr")
            gf = ET.SubElement(asp, A + "gradFill", flip="none", rotWithShape="1")
            gsl = ET.SubElement(gf, A + "gsLst")
            gs0 = ET.SubElement(gsl, A + "gs", pos="0")
            ET.SubElement(ET.SubElement(gs0, A + "srgbClr", val=s_hex), A + "alpha", val="50000" if palette.is_dark_stage else "38000")
            gs1 = ET.SubElement(gsl, A + "gs", pos="100000")
            ET.SubElement(ET.SubElement(gs1, A + "srgbClr", val=s_hex), A + "alpha", val="2000")
            ET.SubElement(gf, A + "lin", ang="5400000", scaled="1")
            ET.SubElement(ET.SubElement(asp, A + "ln"), A + "noFill")
            ET.SubElement(ET.SubElement(a_ser, C + "dLbls"), C + "delete", val="1")
            _append_cat_str_ref(a_ser, cats)
            _append_num_ref(a_ser, "val", col_let, [float(ser.values[ci] or 0.0) for ci in range(len(cats))])
            hidden_legend_indices.append(next_ser_idx)
            next_ser_idx += 1
        ET.SubElement(ET.SubElement(area_tag, C + "dLbls"), C + "delete", val="1")
        ET.SubElement(area_tag, C + "axId", val="1001")
        ET.SubElement(area_tag, C + "axId", val="1002")

        line_tag = ET.SubElement(pa, C + "lineChart")
        primary_line_tag = line_tag
        ET.SubElement(line_tag, C + "grouping", val="standard")
        ET.SubElement(line_tag, C + "varyColors", val="0")
        for si, ser in enumerate(series_list):
            s_hex = clamp_hex(series_colors[si % len(series_colors)])
            _emit_ser_node(
                line_tag,
                si,
                ser,
                "_neon_line",
                s_hex,
                cats,
                palette,
                font_family,
                series_colors,
                col_override=_col_letter(si + 2),
                ser_idx_override=next_ser_idx,
                err_info=err_cols_map.get(si),
                smooth_line=False,
            )
            next_ser_idx += 1
        dl_g = ET.SubElement(line_tag, C + "dLbls")
        if chart.hide_data_labels or len(series_list) > 2 or len(cats) > 8:
            ET.SubElement(dl_g, C + "delete", val="1")
        else:
            lbl_clr = None if palette.is_dark_stage else harmonious_text_color_on(palette.card_bg, palette, min_ratio=4.5)
            _append_dlbls_txpr(dl_g, palette, font_family, color_hex=lbl_clr, sz="700" if is_mini_box else "900")
            ET.SubElement(dl_g, C + "dLblPos", val="t")
            ET.SubElement(dl_g, C + "showLegendKey", val="0")
            ET.SubElement(dl_g, C + "showVal", val="1")
            ET.SubElement(dl_g, C + "showCatName", val="0")
            ET.SubElement(dl_g, C + "showSerName", val="0")
            ET.SubElement(dl_g, C + "showPercent", val="0")
        ET.SubElement(line_tag, C + "marker", val="1")
        ET.SubElement(line_tag, C + "smooth", val="0")
        ET.SubElement(line_tag, C + "axId", val="1001")
        ET.SubElement(line_tag, C + "axId", val="1002")

    elif ct == "waterfall_2d":
        force_hide_legend = True
        wf_items: list[dict[str, Any]] = plan["wf_items"]
        bar_tag = ET.SubElement(pa, C + "barChart")
        ET.SubElement(bar_tag, C + "barDir", val="col")
        ET.SubElement(bar_tag, C + "grouping", val="stacked")
        ET.SubElement(bar_tag, C + "varyColors", val="0")

        # Series 0: transparent base floor
        b_ser = ET.SubElement(bar_tag, C + "ser")
        ET.SubElement(b_ser, C + "idx", val="0")
        ET.SubElement(b_ser, C + "order", val="0")
        _append_ser_tx_ref(b_ser, "B", "辅助垫底")
        bsp = ET.SubElement(b_ser, C + "spPr")
        ET.SubElement(bsp, A + "noFill")
        ET.SubElement(ET.SubElement(bsp, A + "ln"), A + "noFill")
        ET.SubElement(b_ser, C + "invertIfNegative", val="0")
        ET.SubElement(ET.SubElement(b_ser, C + "dLbls"), C + "delete", val="1")
        _append_cat_str_ref(b_ser, cats)
        _append_num_ref(b_ser, "val", "B", [float(it["base"]) for it in wf_items])

        # Series 1: colored total / positive / negative delta steps
        v_ser = ET.SubElement(bar_tag, C + "ser")
        ET.SubElement(v_ser, C + "idx", val="1")
        ET.SubElement(v_ser, C + "order", val="1")
        _append_ser_tx_ref(v_ser, "C", series_list[0].name)
        vsp = ET.SubElement(v_ser, C + "spPr")
        ET.SubElement(ET.SubElement(vsp, A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.primary))
        ET.SubElement(ET.SubElement(vsp, A + "ln"), A + "noFill")
        ET.SubElement(v_ser, C + "invertIfNegative", val="0")

        tot_clr = clamp_hex(palette.primary if not palette.is_dark_stage else mix_hex(palette.primary, "38BDF8", 0.35))
        pos_clr = clamp_hex(palette.accent if palette.is_dark_stage else "10B981")
        neg_clr = clamp_hex(palette.highlight if palette.is_dark_stage else "F97316")
        for wi, w_it in enumerate(wf_items):
            dpt = ET.SubElement(v_ser, C + "dPt")
            ET.SubElement(dpt, C + "idx", val=str(wi))
            ET.SubElement(dpt, C + "invertIfNegative", val="0")
            dsp = ET.SubElement(dpt, C + "spPr")
            k_clr = tot_clr if w_it["kind"] == "total" else (pos_clr if w_it["kind"] == "pos" else neg_clr)
            gf = ET.SubElement(dsp, A + "gradFill", flip="none", rotWithShape="1")
            gsl = ET.SubElement(gf, A + "gsLst")
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="0"), A + "srgbClr", val=mix_hex(k_clr, "FFFFFF", 0.24))
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="50000"), A + "srgbClr", val=k_clr)
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="100000"), A + "srgbClr", val=mix_hex(k_clr, "0F172A", 0.28))
            ET.SubElement(gf, A + "lin", ang="5400000", scaled="1")
            ET.SubElement(ET.SubElement(dsp, A + "ln"), A + "noFill")
            _append_25d_bar_polish(dsp, k_clr, is_dark=palette.is_dark_stage, is_horiz=False)

        v_dlbls = ET.SubElement(v_ser, C + "dLbls")
        if chart.hide_data_labels:
            ET.SubElement(v_dlbls, C + "delete", val="1")
        else:
            lbl_fg_default = "FFFFFF"
            for wi, w_it in enumerate(wf_items):
                dl = ET.SubElement(v_dlbls, C + "dLbl")
                ET.SubElement(dl, C + "idx", val=str(wi))
                tx = ET.SubElement(dl, C + "tx")
                rich = ET.SubElement(tx, C + "rich")
                ET.SubElement(rich, A + "bodyPr")
                ET.SubElement(rich, A + "lstStyle")
                p = ET.SubElement(rich, A + "p")
                r = ET.SubElement(p, A + "r")
                rpr = ET.SubElement(r, A + "rPr", lang="zh-CN", sz="700" if is_mini_box else "900", b="1")
                ET.SubElement(ET.SubElement(rpr, A + "solidFill"), A + "srgbClr", val=lbl_fg_default)
                ET.SubElement(rpr, A + "latin", typeface=font_family)
                ET.SubElement(rpr, A + "ea", typeface=font_family)
                ET.SubElement(r, A + "t").text = str(w_it["label"])
                ET.SubElement(dl, C + "dLblPos", val="ctr")
                ET.SubElement(dl, C + "showLegendKey", val="0")
                ET.SubElement(dl, C + "showVal", val="1")
                ET.SubElement(dl, C + "showCatName", val="0")
                ET.SubElement(dl, C + "showSerName", val="0")
                ET.SubElement(dl, C + "showPercent", val="0")
            _append_dlbls_txpr(v_dlbls, palette, font_family, color_hex=lbl_fg_default, sz="700" if is_mini_box else "900")
            ET.SubElement(v_dlbls, C + "dLblPos", val="ctr")
            ET.SubElement(v_dlbls, C + "showLegendKey", val="0")
            ET.SubElement(v_dlbls, C + "showVal", val="1")
            ET.SubElement(v_dlbls, C + "showCatName", val="0")
            ET.SubElement(v_dlbls, C + "showSerName", val="0")
            ET.SubElement(v_dlbls, C + "showPercent", val="0")

        _append_cat_str_ref(v_ser, cats)
        _append_num_ref(v_ser, "val", "C", [float(it["height"]) for it in wf_items])
        next_ser_idx = 2

        ET.SubElement(bar_tag, C + "gapWidth", val="80")
        ET.SubElement(bar_tag, C + "overlap", val="100")
        ET.SubElement(bar_tag, C + "axId", val="1001")
        ET.SubElement(bar_tag, C + "axId", val="1002")

    elif ct == "progress_bar_2d":
        force_hide_legend = True
        p_vals: list[float] = plan["p_vals"]
        track_max: float = float(plan["track_max"])
        rem_vals = [max(0.0, track_max - max(0.0, v)) for v in p_vals]
        bar_tag = ET.SubElement(pa, C + "barChart")
        ET.SubElement(bar_tag, C + "barDir", val="bar")
        ET.SubElement(bar_tag, C + "grouping", val="stacked")
        ET.SubElement(bar_tag, C + "varyColors", val="0")

        # Series 0: active progress fill
        a_ser = ET.SubElement(bar_tag, C + "ser")
        ET.SubElement(a_ser, C + "idx", val="0")
        ET.SubElement(a_ser, C + "order", val="0")
        _append_ser_tx_ref(a_ser, "B", series_list[0].name)
        asp = ET.SubElement(a_ser, C + "spPr")
        base_c = clamp_hex(series_colors[0])
        ET.SubElement(ET.SubElement(asp, A + "solidFill"), A + "srgbClr", val=base_c)
        ET.SubElement(ET.SubElement(asp, A + "ln"), A + "noFill")
        ET.SubElement(a_ser, C + "invertIfNegative", val="0")
        p_peak_i = max(range(len(p_vals)), key=lambda i: p_vals[i]) if p_vals else 0
        p_peak_hex = _pick_contrasting_accent(base_c, palette, series_colors)
        for pi_b in range(len(p_vals)):
            dpt = ET.SubElement(a_ser, C + "dPt")
            ET.SubElement(dpt, C + "idx", val=str(pi_b))
            ET.SubElement(dpt, C + "invertIfNegative", val="0")
            dsp = ET.SubElement(dpt, C + "spPr")
            c_bar = clamp_hex(p_peak_hex if (pi_b == p_peak_i and len(p_vals) >= 2) else base_c)
            gf = ET.SubElement(dsp, A + "gradFill", flip="none", rotWithShape="1")
            gsl = ET.SubElement(gf, A + "gsLst")
            # Shade toward deep dark self-tone rather than complementary blue (prevents muddy amber+blue mixing)
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="0"), A + "srgbClr", val=mix_hex(c_bar, "0F172A", 0.26))
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="55000"), A + "srgbClr", val=c_bar)
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="100000"), A + "srgbClr", val=mix_hex(c_bar, "FFFFFF", 0.24))
            ET.SubElement(gf, A + "lin", ang="0", scaled="1")
            ET.SubElement(ET.SubElement(dsp, A + "ln"), A + "noFill")
            _append_25d_bar_polish(dsp, c_bar, is_dark=palette.is_dark_stage, is_horiz=True)

        p_dl = ET.SubElement(a_ser, C + "dLbls")
        if chart.hide_data_labels:
            ET.SubElement(p_dl, C + "delete", val="1")
        else:
            u_suf = "%" if str(chart.unit or "").strip() == "%" else ""
            for pi_b, pv_b in enumerate(p_vals):
                dl = ET.SubElement(p_dl, C + "dLbl")
                ET.SubElement(dl, C + "idx", val=str(pi_b))
                tx = ET.SubElement(dl, C + "tx")
                rich = ET.SubElement(tx, C + "rich")
                ET.SubElement(rich, A + "bodyPr")
                ET.SubElement(rich, A + "lstStyle")
                p = ET.SubElement(rich, A + "p")
                r = ET.SubElement(p, A + "r")
                rpr = ET.SubElement(r, A + "rPr", lang="zh-CN", sz="750" if is_mini_box else "950", b="1")
                ET.SubElement(ET.SubElement(rpr, A + "solidFill"), A + "srgbClr", val="FFFFFF")
                ET.SubElement(rpr, A + "latin", typeface=font_family)
                ET.SubElement(rpr, A + "ea", typeface=font_family)
                ET.SubElement(r, A + "t").text = f"{pv_b:g}{u_suf}"
                ET.SubElement(dl, C + "dLblPos", val="inEnd")
                ET.SubElement(dl, C + "showLegendKey", val="0")
                ET.SubElement(dl, C + "showVal", val="1")
                ET.SubElement(dl, C + "showCatName", val="0")
                ET.SubElement(dl, C + "showSerName", val="0")
                ET.SubElement(dl, C + "showPercent", val="0")
            _append_dlbls_txpr(p_dl, palette, font_family, color_hex="FFFFFF", sz="750" if is_mini_box else "950")
            ET.SubElement(p_dl, C + "dLblPos", val="inEnd")
            ET.SubElement(p_dl, C + "showLegendKey", val="0")
            ET.SubElement(p_dl, C + "showVal", val="1")
            ET.SubElement(p_dl, C + "showCatName", val="0")
            ET.SubElement(p_dl, C + "showSerName", val="0")
            ET.SubElement(p_dl, C + "showPercent", val="0")
        _append_cat_str_ref(a_ser, cats)
        _append_num_ref(a_ser, "val", "B", p_vals)

        # Series 1: muted background track
        t_ser = ET.SubElement(bar_tag, C + "ser")
        ET.SubElement(t_ser, C + "idx", val="1")
        ET.SubElement(t_ser, C + "order", val="1")
        _append_ser_tx_ref(t_ser, "C", "轨道余量")
        tsp = ET.SubElement(t_ser, C + "spPr")
        tsf = ET.SubElement(tsp, A + "solidFill")
        if palette.is_dark_stage:
            ET.SubElement(ET.SubElement(tsf, A + "srgbClr", val="94A3B8"), A + "alpha", val="18000")
        else:
            ET.SubElement(tsf, A + "srgbClr", val="E2E8F0")
        ET.SubElement(ET.SubElement(tsp, A + "ln"), A + "noFill")
        ET.SubElement(t_ser, C + "invertIfNegative", val="0")
        ET.SubElement(ET.SubElement(t_ser, C + "dLbls"), C + "delete", val="1")
        _append_cat_str_ref(t_ser, cats)
        _append_num_ref(t_ser, "val", "C", rem_vals)
        next_ser_idx = 2

        ET.SubElement(bar_tag, C + "gapWidth", val="105")
        ET.SubElement(bar_tag, C + "overlap", val="100")
        ET.SubElement(bar_tag, C + "axId", val="1001")
        ET.SubElement(bar_tag, C + "axId", val="1002")

    elif ct == "cylinder_target_3d":
        force_hide_legend = True
        act_vals: list[float] = plan["act_vals"]
        rem_vals_t: list[float] = plan["rem_vals"]
        bar_tag = ET.SubElement(pa, C + "bar3DChart")
        ET.SubElement(bar_tag, C + "barDir", val="col")
        ET.SubElement(bar_tag, C + "grouping", val="stacked")
        ET.SubElement(bar_tag, C + "varyColors", val="0")

        # Series 0: luminous solid inner progress 3D cylinder
        s0_hex = clamp_hex(series_colors[0])
        peak_i_t = max(range(len(act_vals)), key=lambda i: act_vals[i]) if act_vals else 0
        peak_h_t = _pick_contrasting_accent(s0_hex, palette, series_colors)
        peak_pair = (peak_i_t, peak_h_t) if (len(act_vals) >= 2 and max(act_vals) > min(act_vals)) else None

        in_ser = ET.SubElement(bar_tag, C + "ser")
        ET.SubElement(in_ser, C + "idx", val="0")
        ET.SubElement(in_ser, C + "order", val="0")
        _append_ser_tx_ref(in_ser, "B", series_list[0].name)
        _style_chart_series(
            in_ser,
            "cylinder_3d",
            s0_hex,
            len(cats),
            palette,
            series_colors,
            peak_highlight=peak_pair,
            si=0,
        )
        in_dl = ET.SubElement(in_ser, C + "dLbls")
        if chart.hide_data_labels:
            ET.SubElement(in_dl, C + "delete", val="1")
        else:
            if chart.num_fmt:
                ET.SubElement(in_dl, C + "numFmt", formatCode=str(chart.num_fmt), sourceLinked="0")
            _append_dlbls_txpr(in_dl, palette, font_family, color_hex="FFFFFF", sz="750" if is_mini_box else "1050")
            ET.SubElement(in_dl, C + "showLegendKey", val="0")
            ET.SubElement(in_dl, C + "showVal", val="1")
            ET.SubElement(in_dl, C + "showCatName", val="0")
            ET.SubElement(in_dl, C + "showSerName", val="0")
            ET.SubElement(in_dl, C + "showPercent", val="0")
        _append_cat_str_ref(in_ser, cats)
        _append_num_ref(in_ser, "val", "B", act_vals)
        ET.SubElement(in_ser, C + "shape", val="cylinder")

        # Series 1: translucent frosted-glass 3D target sleeve cap
        gl_ser = ET.SubElement(bar_tag, C + "ser")
        ET.SubElement(gl_ser, C + "idx", val="1")
        ET.SubElement(gl_ser, C + "order", val="1")
        _append_ser_tx_ref(gl_ser, "C", "目标套筒余量")
        gl_sp = ET.SubElement(gl_ser, C + "spPr")
        gl_gf = ET.SubElement(gl_sp, A + "gradFill", flip="none", rotWithShape="1")
        gl_gsl = ET.SubElement(gl_gf, A + "gsLst")
        glass_hi = mix_hex(palette.accent, "FFFFFF", 0.55)
        glass_mid = mix_hex(palette.primary, palette.accent, 0.45)
        ET.SubElement(ET.SubElement(ET.SubElement(gl_gsl, A + "gs", pos="0"), A + "srgbClr", val=glass_hi), A + "alpha", val="34000" if palette.is_dark_stage else "26000")
        ET.SubElement(ET.SubElement(ET.SubElement(gl_gsl, A + "gs", pos="52000"), A + "srgbClr", val=glass_mid), A + "alpha", val="16000" if palette.is_dark_stage else "14000")
        ET.SubElement(ET.SubElement(ET.SubElement(gl_gsl, A + "gs", pos="100000"), A + "srgbClr", val=glass_hi), A + "alpha", val="28000" if palette.is_dark_stage else "22000")
        ET.SubElement(gl_gf, A + "lin", ang="0", scaled="1")
        gl_ln = ET.SubElement(gl_sp, A + "ln", w="9525")
        ET.SubElement(
            ET.SubElement(ET.SubElement(gl_ln, A + "solidFill"), A + "srgbClr", val=glass_hi),
            A + "alpha",
            val="52000" if palette.is_dark_stage else "38000",
        )
        gl_s3d = ET.SubElement(gl_sp, A + "scene3d")
        ET.SubElement(gl_s3d, A + "camera", prst="orthographicFront")
        ET.SubElement(gl_s3d, A + "lightRig", rig="threePt", dir="tl")
        gl_sp3d = ET.SubElement(gl_sp, A + "sp3d", contourW="0", prstMaterial="clear")
        ET.SubElement(gl_sp3d, A + "bevelT", w="19050", h="9525")
        ET.SubElement(gl_ser, C + "invertIfNegative", val="0")
        ET.SubElement(ET.SubElement(gl_ser, C + "dLbls"), C + "delete", val="1")
        _append_cat_str_ref(gl_ser, cats)
        _append_num_ref(gl_ser, "val", "C", rem_vals_t)
        ET.SubElement(gl_ser, C + "shape", val="cylinder")
        next_ser_idx = 2

        ET.SubElement(ET.SubElement(bar_tag, C + "dLbls"), C + "delete", val="1")
        ET.SubElement(bar_tag, C + "gapWidth", val="112")
        ET.SubElement(bar_tag, C + "gapDepth", val="140")
        ET.SubElement(bar_tag, C + "shape", val="cylinder")
        ET.SubElement(bar_tag, C + "axId", val="1001")
        ET.SubElement(bar_tag, C + "axId", val="1002")

    elif ct == "gauge_half_25d":
        g_labels: list[str] = plan["g_labels"]
        g_vals: list[float] = plan["g_vals"]
        upper_vals: list[float] = plan["upper_vals"]
        upper_count: int = int(plan["upper_count"])
        has_muted_track: bool = bool(plan["has_muted_track"])
        if has_muted_track and upper_count <= 2:
            force_hide_legend = True
        else:
            hidden_legend_indices.append(len(g_vals) - 1)
            if has_muted_track:
                hidden_legend_indices.append(upper_count - 1)

        dn_tag = ET.SubElement(pa, C + "doughnutChart")
        ET.SubElement(dn_tag, C + "varyColors", val="1")
        g_ser = ET.SubElement(dn_tag, C + "ser")
        ET.SubElement(g_ser, C + "idx", val="0")
        ET.SubElement(g_ser, C + "order", val="0")
        _append_ser_tx_ref(g_ser, "B", series_list[0].name)
        g_sp = ET.SubElement(g_ser, C + "spPr")
        ET.SubElement(g_sp, A + "noFill")
        ET.SubElement(ET.SubElement(g_sp, A + "ln"), A + "noFill")

        base_dark = palette.dark if palette.is_dark_stage else palette.primary
        active_upper_n = (upper_count - 1) if has_muted_track else upper_count
        for pi_g in range(len(g_vals)):
            dpt = ET.SubElement(g_ser, C + "dPt")
            ET.SubElement(dpt, C + "idx", val=str(pi_g))
            ET.SubElement(dpt, C + "bubble3D", val="0")
            dsp = ET.SubElement(dpt, C + "spPr")
            if pi_g == len(g_vals) - 1:
                # Bottom 180-degree slice: completely transparent
                ET.SubElement(dsp, A + "noFill")
                ET.SubElement(ET.SubElement(dsp, A + "ln"), A + "noFill")
            elif has_muted_track and pi_g == upper_count - 1:
                # Muted arch remainder track
                tsf = ET.SubElement(dsp, A + "solidFill")
                if palette.is_dark_stage:
                    ET.SubElement(ET.SubElement(tsf, A + "srgbClr", val="94A3B8"), A + "alpha", val="22000")
                else:
                    ET.SubElement(tsf, A + "srgbClr", val="E2E8F0")
                ET.SubElement(ET.SubElement(dsp, A + "ln"), A + "noFill")
            else:
                p_hex = clamp_hex(series_colors[pi_g % len(series_colors)])
                gf = ET.SubElement(dsp, A + "gradFill", flip="none", rotWithShape="1")
                gsl = ET.SubElement(gf, A + "gsLst")
                ET.SubElement(ET.SubElement(gsl, A + "gs", pos="0"), A + "srgbClr", val=mix_hex(p_hex, "FFFFFF", 0.30))
                ET.SubElement(ET.SubElement(gsl, A + "gs", pos="50000"), A + "srgbClr", val=p_hex)
                ET.SubElement(ET.SubElement(gsl, A + "gs", pos="100000"), A + "srgbClr", val=mix_hex(p_hex, base_dark, 0.28))
                ET.SubElement(gf, A + "lin", ang="0", scaled="1")
                if active_upper_n > 1:
                    ET.SubElement(
                        ET.SubElement(ET.SubElement(dsp, A + "ln", w="15240"), A + "solidFill"),
                        A + "srgbClr",
                        val=clamp_hex(palette.card_bg),
                    )
                else:
                    ET.SubElement(ET.SubElement(dsp, A + "ln"), A + "noFill")
                _append_sp3d_lighting_and_bevel(dsp, chart_type="pie_3d")

        g_dl = ET.SubElement(g_ser, C + "dLbls")
        if chart.hide_data_labels or (has_muted_track and active_upper_n <= 1):
            ET.SubElement(g_dl, C + "delete", val="1")
        else:
            sum_up = max(1e-9, sum(upper_vals))
            lbl_fg_g = "FFFFFF" if palette.is_dark_stage else harmonious_text_color_on(palette.card_bg, palette, min_ratio=4.5)
            for pi_g in range(len(g_vals)):
                dl = ET.SubElement(g_dl, C + "dLbl")
                ET.SubElement(dl, C + "idx", val=str(pi_g))
                if pi_g >= active_upper_n:
                    ET.SubElement(dl, C + "delete", val="1")
                    continue
                pct_true = upper_vals[pi_g] / sum_up * 100.0
                tx = ET.SubElement(dl, C + "tx")
                rich = ET.SubElement(tx, C + "rich")
                ET.SubElement(rich, A + "bodyPr")
                ET.SubElement(rich, A + "lstStyle")
                p = ET.SubElement(rich, A + "p")
                r = ET.SubElement(p, A + "r")
                rpr = ET.SubElement(r, A + "rPr", lang="zh-CN", sz="750" if is_mini_box else "900", b="1")
                ET.SubElement(ET.SubElement(rpr, A + "solidFill"), A + "srgbClr", val=lbl_fg_g)
                ET.SubElement(rpr, A + "latin", typeface=font_family)
                ET.SubElement(rpr, A + "ea", typeface=font_family)
                ET.SubElement(r, A + "t").text = f"{round(pct_true)}%"
                ET.SubElement(dl, C + "showLegendKey", val="0")
                ET.SubElement(dl, C + "showVal", val="1")
                ET.SubElement(dl, C + "showCatName", val="0")
                ET.SubElement(dl, C + "showSerName", val="0")
                ET.SubElement(dl, C + "showPercent", val="0")
            _append_dlbls_txpr(g_dl, palette, font_family, color_hex=lbl_fg_g, sz="750" if is_mini_box else "900")
            ET.SubElement(g_dl, C + "showLegendKey", val="0")
            ET.SubElement(g_dl, C + "showVal", val="1")
            ET.SubElement(g_dl, C + "showCatName", val="0")
            ET.SubElement(g_dl, C + "showSerName", val="0")
            ET.SubElement(g_dl, C + "showPercent", val="0")
            ET.SubElement(g_dl, C + "showBubbleSize", val="0")
            ET.SubElement(g_dl, C + "showLeaderLines", val="1")
        _append_cat_str_ref(g_ser, g_labels)
        _append_num_ref(g_ser, "val", "B", g_vals)
        next_ser_idx = 1

        ET.SubElement(ET.SubElement(dn_tag, C + "dLbls"), C + "delete", val="1")
        ET.SubElement(dn_tag, C + "firstSliceAng", val="270")
        ET.SubElement(dn_tag, C + "holeSize", val="70")

    elif ct == "butterfly_25d":
        left_neg: list[float] = plan["left_neg"]
        left_abs: list[float] = plan["left_abs"]
        right_pos: list[float] = plan["right_pos"]
        left_name: str = plan["left_name"]
        right_name: str = plan["right_name"]
        bar_tag = ET.SubElement(pa, C + "barChart")
        ET.SubElement(bar_tag, C + "barDir", val="bar")
        ET.SubElement(bar_tag, C + "grouping", val="stacked")
        ET.SubElement(bar_tag, C + "varyColors", val="0")

        right_clr = clamp_hex(series_colors[0])
        left_clr = _pick_contrasting_accent(right_clr, palette, series_colors)
        u_suf = "%" if str(chart.unit or "").strip() == "%" else ""

        for w_si, (col_l, w_name, raw_w_vals, disp_w_vals, w_clr, is_left) in enumerate((
            ("B", left_name, left_neg, left_abs, left_clr, True),
            ("C", right_name, right_pos, right_pos, right_clr, False),
        )):
            w_ser = ET.SubElement(bar_tag, C + "ser")
            ET.SubElement(w_ser, C + "idx", val=str(w_si))
            ET.SubElement(w_ser, C + "order", val=str(w_si))
            _append_ser_tx_ref(w_ser, col_l, w_name)
            w_sp = ET.SubElement(w_ser, C + "spPr")
            gf = ET.SubElement(w_sp, A + "gradFill", flip="none", rotWithShape="1")
            gsl = ET.SubElement(gf, A + "gsLst")
            hi_c = mix_hex(w_clr, "FFFFFF", 0.24)
            lo_c = mix_hex(w_clr, "0F172A", 0.30)
            if is_left:
                ET.SubElement(ET.SubElement(gsl, A + "gs", pos="0"), A + "srgbClr", val=hi_c)
                ET.SubElement(ET.SubElement(gsl, A + "gs", pos="48000"), A + "srgbClr", val=w_clr)
                ET.SubElement(ET.SubElement(gsl, A + "gs", pos="100000"), A + "srgbClr", val=lo_c)
            else:
                ET.SubElement(ET.SubElement(gsl, A + "gs", pos="0"), A + "srgbClr", val=lo_c)
                ET.SubElement(ET.SubElement(gsl, A + "gs", pos="52000"), A + "srgbClr", val=w_clr)
                ET.SubElement(ET.SubElement(gsl, A + "gs", pos="100000"), A + "srgbClr", val=hi_c)
            ET.SubElement(gf, A + "lin", ang="0", scaled="1")
            ET.SubElement(ET.SubElement(w_sp, A + "ln"), A + "noFill")
            _append_25d_bar_polish(w_sp, w_clr, is_dark=palette.is_dark_stage, is_horiz=True)
            ET.SubElement(w_ser, C + "invertIfNegative", val="0")

            w_dl = ET.SubElement(w_ser, C + "dLbls")
            if chart.hide_data_labels:
                ET.SubElement(w_dl, C + "delete", val="1")
            else:
                for pi_w, dv in enumerate(disp_w_vals):
                    dl = ET.SubElement(w_dl, C + "dLbl")
                    ET.SubElement(dl, C + "idx", val=str(pi_w))
                    tx = ET.SubElement(dl, C + "tx")
                    rich = ET.SubElement(tx, C + "rich")
                    ET.SubElement(rich, A + "bodyPr")
                    ET.SubElement(rich, A + "lstStyle")
                    p = ET.SubElement(rich, A + "p")
                    r = ET.SubElement(p, A + "r")
                    rpr = ET.SubElement(r, A + "rPr", lang="zh-CN", sz="750" if is_mini_box else "900", b="1")
                    ET.SubElement(ET.SubElement(rpr, A + "solidFill"), A + "srgbClr", val="FFFFFF")
                    ET.SubElement(rpr, A + "latin", typeface=font_family)
                    ET.SubElement(rpr, A + "ea", typeface=font_family)
                    ET.SubElement(r, A + "t").text = f"{dv:g}{u_suf}"
                    ET.SubElement(dl, C + "dLblPos", val="inEnd")
                    ET.SubElement(dl, C + "showLegendKey", val="0")
                    ET.SubElement(dl, C + "showVal", val="1")
                    ET.SubElement(dl, C + "showCatName", val="0")
                    ET.SubElement(dl, C + "showSerName", val="0")
                    ET.SubElement(dl, C + "showPercent", val="0")
                _append_dlbls_txpr(w_dl, palette, font_family, color_hex="FFFFFF", sz="750" if is_mini_box else "900")
                ET.SubElement(w_dl, C + "dLblPos", val="inEnd")
                ET.SubElement(w_dl, C + "showLegendKey", val="0")
                ET.SubElement(w_dl, C + "showVal", val="1")
                ET.SubElement(w_dl, C + "showCatName", val="0")
                ET.SubElement(w_dl, C + "showSerName", val="0")
                ET.SubElement(w_dl, C + "showPercent", val="0")
            _append_cat_str_ref(w_ser, cats)
            _append_num_ref(w_ser, "val", col_l, raw_w_vals)
        next_ser_idx = 2

        ET.SubElement(ET.SubElement(bar_tag, C + "dLbls"), C + "delete", val="1")
        ET.SubElement(bar_tag, C + "gapWidth", val="80")
        ET.SubElement(bar_tag, C + "overlap", val="100")
        ET.SubElement(bar_tag, C + "axId", val="1001")
        ET.SubElement(bar_tag, C + "axId", val="1002")

    elif ct == "funnel_25d":
        force_hide_legend = True
        pad_vals: list[float] = plan["pad_vals"]
        f_vals: list[float] = plan["f_vals"]
        pct_from_top: list[float] = plan["pct_from_top"]
        bar_tag = ET.SubElement(pa, C + "barChart")
        ET.SubElement(bar_tag, C + "barDir", val="bar")
        ET.SubElement(bar_tag, C + "grouping", val="stacked")
        ET.SubElement(bar_tag, C + "varyColors", val="0")

        # Series 0: invisible centering left offset
        p_ser = ET.SubElement(bar_tag, C + "ser")
        ET.SubElement(p_ser, C + "idx", val="0")
        ET.SubElement(p_ser, C + "order", val="0")
        _append_ser_tx_ref(p_ser, "B", "居中垫底")
        psp = ET.SubElement(p_ser, C + "spPr")
        ET.SubElement(psp, A + "noFill")
        ET.SubElement(ET.SubElement(psp, A + "ln"), A + "noFill")
        ET.SubElement(p_ser, C + "invertIfNegative", val="0")
        ET.SubElement(ET.SubElement(p_ser, C + "dLbls"), C + "delete", val="1")
        _append_cat_str_ref(p_ser, cats)
        _append_num_ref(p_ser, "val", "B", pad_vals)

        # Series 1: centered symmetric 2.5D crystal funnel tiers
        f_ser = ET.SubElement(bar_tag, C + "ser")
        ET.SubElement(f_ser, C + "idx", val="1")
        ET.SubElement(f_ser, C + "order", val="1")
        _append_ser_tx_ref(f_ser, "C", series_list[0].name)
        fsp = ET.SubElement(f_ser, C + "spPr")
        ET.SubElement(ET.SubElement(fsp, A + "solidFill"), A + "srgbClr", val=clamp_hex(series_colors[0]))
        ET.SubElement(ET.SubElement(fsp, A + "ln"), A + "noFill")
        ET.SubElement(f_ser, C + "invertIfNegative", val="0")

        for pi_f in range(len(f_vals)):
            c_tier = clamp_hex(series_colors[pi_f % len(series_colors)])
            dpt = ET.SubElement(f_ser, C + "dPt")
            ET.SubElement(dpt, C + "idx", val=str(pi_f))
            ET.SubElement(dpt, C + "invertIfNegative", val="0")
            dsp = ET.SubElement(dpt, C + "spPr")
            gf = ET.SubElement(dsp, A + "gradFill", flip="none", rotWithShape="1")
            gsl = ET.SubElement(gf, A + "gsLst")
            # Cylindrical center-specular horizontal shading gives every funnel tier a 3D frustum look
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="0"), A + "srgbClr", val=mix_hex(c_tier, "0F172A", 0.28))
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="50000"), A + "srgbClr", val=mix_hex(c_tier, "FFFFFF", 0.22))
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="100000"), A + "srgbClr", val=mix_hex(c_tier, "0F172A", 0.28))
            ET.SubElement(gf, A + "lin", ang="0", scaled="1")
            ET.SubElement(ET.SubElement(dsp, A + "ln"), A + "noFill")
            _append_25d_bar_polish(dsp, c_tier, is_dark=palette.is_dark_stage, is_horiz=True)

        f_dl = ET.SubElement(f_ser, C + "dLbls")
        if chart.hide_data_labels:
            ET.SubElement(f_dl, C + "delete", val="1")
        else:
            u_short = _scrub_dots(str(chart.unit or "").strip())
            u_tail = u_short if len(u_short) <= 2 else ""
            f_max_lbl = max(f_vals + [1.0])
            for pi_f, fv in enumerate(f_vals):
                is_narrow_tier = (fv / f_max_lbl) < 0.26
                dl = ET.SubElement(f_dl, C + "dLbl")
                ET.SubElement(dl, C + "idx", val=str(pi_f))
                tx = ET.SubElement(dl, C + "tx")
                rich = ET.SubElement(tx, C + "rich")
                ET.SubElement(rich, A + "bodyPr")
                ET.SubElement(rich, A + "lstStyle")
                p = ET.SubElement(rich, A + "p")
                r = ET.SubElement(p, A + "r")
                tier_sz = "720" if is_mini_box else ("800" if is_narrow_tier else "920")
                rpr = ET.SubElement(r, A + "rPr", lang="zh-CN", sz=tier_sz, b="1")
                ET.SubElement(ET.SubElement(rpr, A + "solidFill"), A + "srgbClr", val="FFFFFF")
                ET.SubElement(rpr, A + "latin", typeface=font_family)
                ET.SubElement(rpr, A + "ea", typeface=font_family)
                num_s = f"{int(round(fv)):,}" if abs(fv - round(fv)) < 1e-6 and fv >= 1000 else f"{fv:g}"
                if is_mini_box:
                    lbl_s = f"{num_s}{u_tail}"
                elif is_narrow_tier:
                    lbl_s = f"{num_s} ({pct_from_top[pi_f]:.0f}%)"
                else:
                    lbl_s = f"{num_s}{u_tail} ({pct_from_top[pi_f]:.0f}%)"
                ET.SubElement(r, A + "t").text = lbl_s
                ET.SubElement(dl, C + "dLblPos", val="ctr")
                ET.SubElement(dl, C + "showLegendKey", val="0")
                ET.SubElement(dl, C + "showVal", val="1")
                ET.SubElement(dl, C + "showCatName", val="0")
                ET.SubElement(dl, C + "showSerName", val="0")
                ET.SubElement(dl, C + "showPercent", val="0")
            _append_dlbls_txpr(f_dl, palette, font_family, color_hex="FFFFFF", sz="750" if is_mini_box else "920")
            ET.SubElement(f_dl, C + "dLblPos", val="ctr")
            ET.SubElement(f_dl, C + "showLegendKey", val="0")
            ET.SubElement(f_dl, C + "showVal", val="1")
            ET.SubElement(f_dl, C + "showCatName", val="0")
            ET.SubElement(f_dl, C + "showSerName", val="0")
            ET.SubElement(f_dl, C + "showPercent", val="0")
        _append_cat_str_ref(f_ser, cats)
        _append_num_ref(f_ser, "val", "C", f_vals)
        next_ser_idx = 2

        ET.SubElement(ET.SubElement(bar_tag, C + "dLbls"), C + "delete", val="1")
        ET.SubElement(bar_tag, C + "gapWidth", val="40")
        ET.SubElement(bar_tag, C + "overlap", val="100")
        ET.SubElement(bar_tag, C + "axId", val="1001")
        ET.SubElement(bar_tag, C + "axId", val="1002")

    elif ct in _XY_NUMERIC_TYPES:
        xy_meta_list: list[dict[str, Any]] = plan["xy_meta"]
        if True:
            # bubble_2d (3D Crystal Orb Matrix)
            bb_tag = ET.SubElement(pa, C + "bubbleChart")
            single_bubble_ser = len(xy_meta_list) == 1
            if single_bubble_ser:
                force_hide_legend = True
            ET.SubElement(bb_tag, C + "varyColors", val="1" if single_bubble_ser else "0")
            for si, xm in enumerate(xy_meta_list):
                s_hex = clamp_hex(series_colors[si % len(series_colors)])
                b_el = ET.SubElement(bb_tag, C + "ser")
                ET.SubElement(b_el, C + "idx", val=str(si))
                ET.SubElement(b_el, C + "order", val=str(si))
                _append_ser_tx_ref(b_el, xm["y_col"], xm["name"])
                def _fill_crystal_orb(sp_orb: ET._Element, orb_hex: str) -> None:
                    gf_o = ET.SubElement(sp_orb, A + "gradFill", flip="none", rotWithShape="1")
                    gsl_o = ET.SubElement(gf_o, A + "gsLst")
                    gs0_o = ET.SubElement(gsl_o, A + "gs", pos="0")
                    ET.SubElement(ET.SubElement(gs0_o, A + "srgbClr", val=mix_hex(orb_hex, "FFFFFF", 0.58)), A + "alpha", val="94000")
                    gs1_o = ET.SubElement(gsl_o, A + "gs", pos="52000")
                    ET.SubElement(ET.SubElement(gs1_o, A + "srgbClr", val=orb_hex), A + "alpha", val="88000")
                    gs2_o = ET.SubElement(gsl_o, A + "gs", pos="100000")
                    ET.SubElement(ET.SubElement(gs2_o, A + "srgbClr", val=mix_hex(orb_hex, "091122", 0.42)), A + "alpha", val="90000")
                    pth_o = ET.SubElement(gf_o, A + "path", path="circle")
                    ET.SubElement(pth_o, A + "fillToRect", l="28000", t="24000", r="72000", b="76000")
                    ln_o = ET.SubElement(sp_orb, A + "ln", w="15875")
                    ET.SubElement(ET.SubElement(ET.SubElement(ln_o, A + "solidFill"), A + "srgbClr", val=mix_hex(orb_hex, "FFFFFF", 0.40)), A + "alpha", val="75000")
                    eff_o = ET.SubElement(sp_orb, A + "effectLst")
                    sh_o = ET.SubElement(eff_o, A + "outerShdw", blurRad="44450", dist="19050", dir="5400000", algn="ctr", rotWithShape="0")
                    ET.SubElement(ET.SubElement(sh_o, A + "srgbClr", val=orb_hex if palette.is_dark_stage else "0F172A"), A + "alpha", val="36000" if palette.is_dark_stage else "20000")

                bsp = ET.SubElement(b_el, C + "spPr")
                _fill_crystal_orb(bsp, s_hex)
                ET.SubElement(b_el, C + "invertIfNegative", val="0")
                if single_bubble_ser:
                    for pi_bb in range(int(xm["count"])):
                        c_bb = clamp_hex(series_colors[pi_bb % len(series_colors)])
                        dpt = ET.SubElement(b_el, C + "dPt")
                        ET.SubElement(dpt, C + "idx", val=str(pi_bb))
                        ET.SubElement(dpt, C + "invertIfNegative", val="0")
                        ET.SubElement(dpt, C + "bubble3D", val="1")
                        dsp = ET.SubElement(dpt, C + "spPr")
                        _fill_crystal_orb(dsp, c_bb)
                if single_bubble_ser and not chart.hide_data_labels and len(cats) >= int(xm["count"]):
                    bdl = ET.SubElement(b_el, C + "dLbls")
                    lbl_fg_b = "FFFFFF" if palette.is_dark_stage else harmonious_text_color_on(palette.card_bg, palette, min_ratio=4.5)
                    for pi_bb in range(int(xm["count"])):
                        dl = ET.SubElement(bdl, C + "dLbl")
                        ET.SubElement(dl, C + "idx", val=str(pi_bb))
                        tx = ET.SubElement(dl, C + "tx")
                        rich = ET.SubElement(tx, C + "rich")
                        ET.SubElement(rich, A + "bodyPr")
                        ET.SubElement(rich, A + "lstStyle")
                        p = ET.SubElement(rich, A + "p")
                        r = ET.SubElement(p, A + "r")
                        rpr = ET.SubElement(r, A + "rPr", lang="zh-CN", sz="750" if is_mini_box else "850", b="1")
                        ET.SubElement(ET.SubElement(rpr, A + "solidFill"), A + "srgbClr", val=lbl_fg_b)
                        ET.SubElement(rpr, A + "latin", typeface=font_family)
                        ET.SubElement(rpr, A + "ea", typeface=font_family)
                        ET.SubElement(r, A + "t").text = cats[pi_bb]
                        ET.SubElement(dl, C + "dLblPos", val="t")
                        ET.SubElement(dl, C + "showLegendKey", val="0")
                        ET.SubElement(dl, C + "showVal", val="1")
                        ET.SubElement(dl, C + "showCatName", val="0")
                        ET.SubElement(dl, C + "showSerName", val="0")
                        ET.SubElement(dl, C + "showPercent", val="0")
                        ET.SubElement(dl, C + "showBubbleSize", val="0")
                    _append_dlbls_txpr(bdl, palette, font_family, color_hex=lbl_fg_b, sz="750" if is_mini_box else "850")
                    ET.SubElement(bdl, C + "dLblPos", val="t")
                    ET.SubElement(bdl, C + "showLegendKey", val="0")
                    ET.SubElement(bdl, C + "showVal", val="1")
                    ET.SubElement(bdl, C + "showCatName", val="0")
                    ET.SubElement(bdl, C + "showSerName", val="0")
                    ET.SubElement(bdl, C + "showPercent", val="0")
                    ET.SubElement(bdl, C + "showBubbleSize", val="0")
                _append_num_ref(b_el, "xVal", xm["x_col"], xm["x_vals"])
                _append_num_ref(b_el, "yVal", xm["y_col"], xm["y_vals"])
                _append_num_ref(b_el, "bubbleSize", xm["sz_col"], xm["sz_vals"])
                ET.SubElement(b_el, C + "bubble3D", val="1")
                next_ser_idx += 1
            bdl_root = ET.SubElement(bb_tag, C + "dLbls")
            ET.SubElement(bdl_root, C + "showLegendKey", val="0")
            ET.SubElement(bdl_root, C + "showVal", val="0")
            ET.SubElement(bdl_root, C + "showCatName", val="0")
            ET.SubElement(bdl_root, C + "showSerName", val="0")
            ET.SubElement(bdl_root, C + "showPercent", val="0")
            ET.SubElement(bdl_root, C + "showBubbleSize", val="0")
            ET.SubElement(bb_tag, C + "bubbleScale", val="85")
            ET.SubElement(bb_tag, C + "showNegBubbles", val="0")
            ET.SubElement(bb_tag, C + "axId", val="1001")
            ET.SubElement(bb_tag, C + "axId", val="1002")

    else:
        if ct == "pie_3d":
            plot_tag = ET.SubElement(pa, C + "pie3DChart")
            ET.SubElement(plot_tag, C + "varyColors", val="1")
        elif ct in ("doughnut_2d", "doughnut_kpi"):
            plot_tag = ET.SubElement(pa, C + "doughnutChart")
            ET.SubElement(plot_tag, C + "varyColors", val="1")
        elif ct == "radar_2d":
            plot_tag = ET.SubElement(pa, C + "radarChart")
            ET.SubElement(plot_tag, C + "radarStyle", val="marker")
            ET.SubElement(plot_tag, C + "varyColors", val="0")
        elif ct == "area_3d":
            plot_tag = ET.SubElement(pa, C + "area3DChart")
            ET.SubElement(plot_tag, C + "grouping", val="stacked")
            ET.SubElement(plot_tag, C + "varyColors", val="0")
        else:
            plot_tag = ET.SubElement(pa, C + "bar3DChart")
            ET.SubElement(plot_tag, C + "barDir", val="bar" if ct == "bar_3d" else "col")
            if ct == "percent_stacked_column_3d":
                grp_mode = "percentStacked"
            elif ct == "stacked_column_3d":
                grp_mode = "stacked"
            elif ct == "matrix_3d":
                grp_mode = "standard"
            else:
                grp_mode = "clustered"
            ET.SubElement(plot_tag, C + "grouping", val=grp_mode)
            ET.SubElement(plot_tag, C + "varyColors", val="0")

        single_bar_peak: tuple[int, str] | None = None
        if (
            not is_2d
            and len(series_list) == 1
            and ct in _BAR3D_SHAPES
            and ct not in ("stacked_column_3d", "percent_stacked_column_3d", "matrix_3d")
            and len(cats) >= 2
        ):
            vals_0 = [float(v) for v in series_list[0].values[:len(cats)]]
            if max(vals_0) > min(vals_0):
                p_idx = max(range(len(vals_0)), key=lambda i: vals_0[i])
                p_hex = _pick_contrasting_accent(series_colors[0], palette, series_colors)
                single_bar_peak = (p_idx, p_hex)

        max_stack_tot = 0.0
        if ct == "stacked_column_3d" and series_list and cats:
            stack_tots = [
                sum(max(0.0, float(s_item.values[ci] or 0.0)) for s_item in series_list if ci < len(s_item.values))
                for ci in range(len(cats))
            ]
            max_stack_tot = max(stack_tots + [1.0])

        for si, ser in enumerate(series_list):
            s_hex = clamp_hex(series_colors[si % len(series_colors)])
            thin_hide: list[int] | None = None
            if ct == "stacked_column_3d" and not chart.hide_data_labels and max_stack_tot > 0:
                thin_hide = [
                    ci
                    for ci in range(len(cats))
                    if abs(float(ser.values[ci] or 0.0)) < max_stack_tot * 0.095
                ] or None
            _emit_ser_node(
                plot_tag,
                si,
                ser,
                ct,
                s_hex,
                cats,
                palette,
                font_family,
                series_colors,
                shape_ct=_BAR3D_SHAPES.get(ct) if not is_2d else None,
                peak_highlight=single_bar_peak,
                err_info=err_cols_map.get(si),
                hide_label_indices=thin_hide,
            )
            next_ser_idx += 1

        if ct == "radar_2d":
            ET.SubElement(ET.SubElement(plot_tag, C + "dLbls"), C + "delete", val="1")
        else:
            _append_dlbls_block(plot_tag, ct, palette, font_family, chart, is_mini_box=is_mini_box)

        if ct == "radar_2d":
            ET.SubElement(plot_tag, C + "axId", val="1001")
            ET.SubElement(plot_tag, C + "axId", val="1002")
        elif ct == "doughnut_2d":
            ET.SubElement(plot_tag, C + "firstSliceAng", val="0")
            ET.SubElement(plot_tag, C + "holeSize", val="58")
        elif ct == "doughnut_kpi":
            ET.SubElement(plot_tag, C + "firstSliceAng", val="0")
            ET.SubElement(plot_tag, C + "holeSize", val="68")
        elif ct in _BAR3D_SHAPES:
            gap_w = (
                "105"
                if ct in ("stacked_column_3d", "percent_stacked_column_3d")
                else ("120" if ct == "matrix_3d" else ("125" if len(series_list) == 1 else "115"))
            )
            ET.SubElement(plot_tag, C + "gapWidth", val=gap_w)
            ET.SubElement(plot_tag, C + "gapDepth", val="135" if ct == "matrix_3d" else "150")
            ET.SubElement(plot_tag, C + "shape", val=_BAR3D_SHAPES[ct])
            ET.SubElement(plot_tag, C + "axId", val="1001")
            ET.SubElement(plot_tag, C + "axId", val="1002")
            if ct == "matrix_3d":
                ET.SubElement(plot_tag, C + "axId", val="1003")
        elif ct == "area_3d":
            ET.SubElement(plot_tag, C + "gapDepth", val="150")
            ET.SubElement(plot_tag, C + "axId", val="1001")
            ET.SubElement(plot_tag, C + "axId", val="1002")

    # Coordinate-exact dashed reference / SOTA baseline line (strictly before axis nodes)
    ref_col_let = str(plan.get("ref_col") or "")
    ref_info_t = plan.get("ref_info")
    if ref_col_let and ref_info_t is not None and ct in _REF_LINE_TYPES and len(cats) >= 2:
        ref_val, ref_lbl = float(ref_info_t[0]), str(ref_info_t[1])
        ref_hex = (
            _pick_contrasting_accent(series_colors[0], palette, series_colors)
            if palette.is_dark_stage
            else "E11D48"
        )
        if primary_line_tag is not None:
            ref_line_host = primary_line_tag
            insert_before_dl = ref_line_host.find(C + "dLbls")
        else:
            ref_line_host = ET.SubElement(pa, C + "lineChart")
            ET.SubElement(ref_line_host, C + "grouping", val="standard")
            ET.SubElement(ref_line_host, C + "varyColors", val="0")
            insert_before_dl = None

        r_ser = ET.Element(C + "ser")
        if insert_before_dl is not None:
            ref_line_host.insert(list(ref_line_host).index(insert_before_dl), r_ser)
        else:
            ref_line_host.append(r_ser)
        ET.SubElement(r_ser, C + "idx", val=str(next_ser_idx))
        ET.SubElement(r_ser, C + "order", val=str(next_ser_idx))
        _append_ser_tx_ref(r_ser, ref_col_let, ref_lbl)
        rsp = ET.SubElement(r_ser, C + "spPr")
        ET.SubElement(rsp, A + "noFill")
        rln = ET.SubElement(rsp, A + "ln", w="19050", cap="flat")
        ET.SubElement(ET.SubElement(rln, A + "solidFill"), A + "srgbClr", val=ref_hex)
        ET.SubElement(rln, A + "prstDash", val="dash")
        ET.SubElement(ET.SubElement(r_ser, C + "marker"), C + "symbol", val="none")

        # Pick the category point with maximum vertical clearance; if bars cross the line tightly, show in legend instead
        use_inline_ref_lbl = True
        lbl_pt_idx = len(cats) - 1
        ref_pos = "t"
        if ct in ("waterfall_2d", "combo_column_line") and series_list:
            if ct == "waterfall_2d" and plan.get("wf_items"):
                tops = [float(it["base"]) + float(it["height"]) for it in plan["wf_items"]]
            else:
                tops = [
                    max(float(s.values[ci] or 0.0) for s in series_list if ci < len(s.values))
                    for ci in range(len(cats))
                ]
            lbl_pt_idx = max(range(len(cats)), key=lambda ci: abs(tops[ci] - ref_val))
            ref_pos = "t" if ref_val >= tops[lbl_pt_idx] else "b"

        rdl = ET.SubElement(r_ser, C + "dLbls")
        if not use_inline_ref_lbl:
            ET.SubElement(rdl, C + "delete", val="1")
        else:
            for pi_r in range(len(cats)):
                if pi_r == lbl_pt_idx:
                    continue
                d_hide = ET.SubElement(rdl, C + "dLbl")
                ET.SubElement(d_hide, C + "idx", val=str(pi_r))
                ET.SubElement(d_hide, C + "delete", val="1")
            d_last = ET.SubElement(rdl, C + "dLbl")
            ET.SubElement(d_last, C + "idx", val=str(lbl_pt_idx))
            r_tx = ET.SubElement(d_last, C + "tx")
            r_rich = ET.SubElement(r_tx, C + "rich")
            ET.SubElement(r_rich, A + "bodyPr")
            ET.SubElement(r_rich, A + "lstStyle")
            rp = ET.SubElement(r_rich, A + "p")
            rr = ET.SubElement(rp, A + "r")
            rrpr = ET.SubElement(rr, A + "rPr", lang="zh-CN", sz="750" if is_mini_box else "850", b="1")
            ET.SubElement(ET.SubElement(rrpr, A + "solidFill"), A + "srgbClr", val=ref_hex)
            ET.SubElement(rrpr, A + "latin", typeface=font_family)
            ET.SubElement(rrpr, A + "ea", typeface=font_family)
            ET.SubElement(rr, A + "t").text = ref_lbl
            ET.SubElement(d_last, C + "dLblPos", val=ref_pos)
            ET.SubElement(d_last, C + "showLegendKey", val="0")
            ET.SubElement(d_last, C + "showVal", val="0")
            ET.SubElement(d_last, C + "showCatName", val="0")
            ET.SubElement(d_last, C + "showSerName", val="0")
            ET.SubElement(d_last, C + "showPercent", val="0")
            ET.SubElement(rdl, C + "showLegendKey", val="0")
            ET.SubElement(rdl, C + "showVal", val="0")
            ET.SubElement(rdl, C + "showCatName", val="0")
            ET.SubElement(rdl, C + "showSerName", val="0")
            ET.SubElement(rdl, C + "showPercent", val="0")

        _append_cat_str_ref(r_ser, cats)
        _append_num_ref(r_ser, "val", ref_col_let, [ref_val] * len(cats))
        if primary_line_tag is None:
            ET.SubElement(r_ser, C + "smooth", val="0")
        if primary_line_tag is None:
            ET.SubElement(ET.SubElement(ref_line_host, C + "dLbls"), C + "delete", val="1")
            ET.SubElement(ref_line_host, C + "marker", val="0")
            ET.SubElement(ref_line_host, C + "smooth", val="0")
            ET.SubElement(ref_line_host, C + "axId", val="1001")
            ET.SubElement(ref_line_host, C + "axId", val="1002")
        if use_inline_ref_lbl:
            hidden_legend_indices.append(next_ser_idx)
        next_ser_idx += 1

    # Axis blocks (strictly after all chart blocks in CT_PlotArea)
    if ct in _XY_NUMERIC_TYPES:
        xy_meta_ax: list[dict[str, Any]] = plan["xy_meta"]
        all_x = [x for m in xy_meta_ax for x in m["x_vals"]] or [0.0, 1.0]
        all_y = [y for m in xy_meta_ax for y in m["y_vals"]] or [0.0, 1.0]

        def _nice_bubble_bounds(vals_b: list[float]) -> tuple[float, float]:
            vmin, vmax = min(vals_b), max(vals_b)
            if vmin >= 0.0 and vmin <= vmax * 0.65:
                n_lo = 0.0
            else:
                step_g = max(1.0, 10.0 ** math.floor(math.log10(max(1.0, vmax - vmin))))
                n_lo = math.floor((vmin - (vmax - vmin) * 0.18) / step_g) * step_g
            n_hi = _infer_nice_y_max(vmax * 1.22)
            return n_lo, n_hi

        x_ax = ET.SubElement(pa, C + "valAx")
        ET.SubElement(x_ax, C + "axId", val="1001")
        x_sc = ET.SubElement(x_ax, C + "scaling")
        ET.SubElement(x_sc, C + "orientation", val="minMax")
        if ct == "bubble_2d" and len(all_x) >= 2:
            bx_lo, bx_hi = _nice_bubble_bounds(all_x)
            ET.SubElement(x_sc, C + "max", val=f"{bx_hi:g}")
            ET.SubElement(x_sc, C + "min", val=f"{bx_lo:g}")
        ET.SubElement(x_ax, C + "delete", val="0")
        ET.SubElement(x_ax, C + "axPos", val="b")
        x_mg = ET.SubElement(x_ax, C + "majorGridlines")
        x_ln = ET.SubElement(ET.SubElement(x_mg, C + "spPr"), A + "ln", w="6350")
        ET.SubElement(ET.SubElement(x_ln, A + "solidFill"), A + "srgbClr", val=clamp_hex(grid_clr))
        ET.SubElement(x_ln, A + "prstDash", val="dash")
        _append_axis_title_el(x_ax, chart.x_axis_title, font_family, ax_lbl_clr, vertical=False, is_mini_box=is_mini_box)
        ET.SubElement(x_ax, C + "majorTickMark", val="out")
        ET.SubElement(x_ax, C + "minorTickMark", val="none")
        ET.SubElement(x_ax, C + "tickLblPos", val="nextTo")
        x_sp = ET.SubElement(x_ax, C + "spPr")
        ET.SubElement(ET.SubElement(ET.SubElement(x_sp, A + "ln", w="9525"), A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_border))
        _append_axis_txpr(x_ax, font_family, "700" if is_mini_box else "950", ax_lbl_clr)
        ET.SubElement(x_ax, C + "crossAx", val="1002")
        ET.SubElement(x_ax, C + "crosses", val="autoZero")
        ET.SubElement(x_ax, C + "crossBetween", val="midCat")

        y_ax = ET.SubElement(pa, C + "valAx")
        ET.SubElement(y_ax, C + "axId", val="1002")
        y_sc = ET.SubElement(y_ax, C + "scaling")
        ET.SubElement(y_sc, C + "orientation", val="minMax")
        if ct == "bubble_2d" and len(all_y) >= 2:
            by_lo, by_hi = _nice_bubble_bounds(all_y)
            ET.SubElement(y_sc, C + "max", val=f"{by_hi:g}")
            ET.SubElement(y_sc, C + "min", val=f"{by_lo:g}")
        ET.SubElement(y_ax, C + "delete", val="0")
        ET.SubElement(y_ax, C + "axPos", val="l")
        y_mg = ET.SubElement(y_ax, C + "majorGridlines")
        y_ln = ET.SubElement(ET.SubElement(y_mg, C + "spPr"), A + "ln", w="6350")
        ET.SubElement(ET.SubElement(y_ln, A + "solidFill"), A + "srgbClr", val=clamp_hex(grid_clr))
        ET.SubElement(y_ln, A + "prstDash", val="dash")
        _append_axis_title_el(y_ax, chart.y_axis_title, font_family, ax_lbl_clr, vertical=True, is_mini_box=is_mini_box)
        if chart.num_fmt:
            ET.SubElement(y_ax, C + "numFmt", formatCode=str(chart.num_fmt), sourceLinked="0")
        ET.SubElement(y_ax, C + "majorTickMark", val="none")
        ET.SubElement(y_ax, C + "minorTickMark", val="none")
        ET.SubElement(y_ax, C + "tickLblPos", val="nextTo")
        y_sp = ET.SubElement(y_ax, C + "spPr")
        ET.SubElement(ET.SubElement(y_sp, A + "ln"), A + "noFill")
        _append_axis_txpr(y_ax, font_family, "700" if is_mini_box else "950", ax_lbl_clr)
        ET.SubElement(y_ax, C + "crossAx", val="1001")
        ET.SubElement(y_ax, C + "crosses", val="autoZero")
        ET.SubElement(y_ax, C + "crossBetween", val="midCat")

    elif ct not in _CIRCULAR_TYPES:
        is_horiz = ct in _HORIZ_BAR_TYPES
        cat_ax = ET.SubElement(pa, C + "catAx")
        ET.SubElement(cat_ax, C + "axId", val="1001")
        ET.SubElement(ET.SubElement(cat_ax, C + "scaling"), C + "orientation", val="maxMin" if is_horiz else "minMax")
        ET.SubElement(cat_ax, C + "delete", val="0")
        ET.SubElement(cat_ax, C + "axPos", val="l" if is_horiz else "b")
        if not is_horiz and ct != "radar_2d":
            _append_axis_title_el(cat_ax, chart.x_axis_title, font_family, ax_lbl_clr, vertical=False, is_mini_box=is_mini_box)
        ET.SubElement(
            cat_ax,
            C + "majorTickMark",
            val="out" if (is_2d and ct not in ("radar_2d", "progress_bar_2d", "funnel_25d", "butterfly_25d")) else "none",
        )
        ET.SubElement(cat_ax, C + "minorTickMark", val="none")
        ET.SubElement(cat_ax, C + "tickLblPos", val="low" if ct == "butterfly_25d" else "nextTo")
        ca_sp = ET.SubElement(cat_ax, C + "spPr")
        if ct in ("progress_bar_2d", "funnel_25d"):
            ET.SubElement(ET.SubElement(ca_sp, A + "ln"), A + "noFill")
        else:
            ET.SubElement(ET.SubElement(ET.SubElement(ca_sp, A + "ln", w="12700" if ct == "butterfly_25d" else "9525"), A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_border))
        cat_ax_sz = "700" if is_mini_box else ("1000" if is_2d else "1050")
        _append_axis_txpr(
            cat_ax,
            font_family,
            cat_ax_sz,
            ax_lbl_clr,
            bold=(not is_2d and not is_mini_box) or ct in ("radar_2d", "progress_bar_2d", "butterfly_25d", "funnel_25d"),
        )
        ET.SubElement(cat_ax, C + "crossAx", val="1002")

        val_ax = ET.SubElement(pa, C + "valAx")
        ET.SubElement(val_ax, C + "axId", val="1002")
        v_sc = ET.SubElement(val_ax, C + "scaling")
        ET.SubElement(v_sc, C + "orientation", val="minMax")
        trend_for_headroom = (
            analyze_chart_trend(
                ct,
                cats,
                series_list,
                unit=chart.unit,
                show_trend_arrow=chart.show_trend_arrow,
                overlay_style=chart.overlay_style,
                is_dark=palette.is_dark_stage,
            )
            if (not is_2d and not is_mini_box and chart.show_trend_arrow is not False and chart.overlay_style != "none")
            else None
        )
        if ct == "progress_bar_2d":
            ET.SubElement(v_sc, C + "max", val=str(float(plan["track_max"])))
            ET.SubElement(v_sc, C + "min", val="0")
        elif ct == "funnel_25d":
            f_headroom = 1.24 if (not is_mini_box and chart.overlay_style != "none") else 1.04
            ET.SubElement(v_sc, C + "max", val=f"{float(plan['f_max']) * f_headroom:g}")
            ET.SubElement(v_sc, C + "min", val="0")
        elif ct == "butterfly_25d":
            w_max = float(plan["wing_max"])
            ET.SubElement(v_sc, C + "max", val=f"{w_max:g}")
            ET.SubElement(v_sc, C + "min", val=f"{-w_max:g}")
        elif ct == "cylinder_target_3d":
            tot_t = [float(v) for v in (plan.get("tot_targets") or [100.0])]
            top_t = max(tot_t + [1.0])
            mult_t = 1.38 if trend_for_headroom is not None else 1.12
            ET.SubElement(v_sc, C + "max", val=f"{_infer_nice_y_max(top_t * mult_t):g}")
            ET.SubElement(v_sc, C + "min", val="0")
        elif trend_for_headroom is not None:
            tr_peak = float(trend_for_headroom.get("peak_val") or 0.0)
            if tr_peak > 0.0:
                mult_hr = 1.34 if ct == "bar_3d" else 1.46
                ET.SubElement(v_sc, C + "max", val=f"{_infer_nice_y_max(tr_peak * mult_hr):g}")
                if min(trend_for_headroom.get("vals") or [0.0]) >= 0.0:
                    ET.SubElement(v_sc, C + "min", val="0")
        elif ct == "combo_column_line" and has_secondary_axes:
            pri_per_cat = [
                max(
                    [
                        float(s_o.values[ci] or 0.0) + (float(s_o.error[ci] or 0.0) if ci < len(s_o.error) else 0.0)
                        for i_s, s_o in enumerate(series_list)
                        if s_o.axis != "secondary" and i_s < len(series_list) - 1 and ci < len(s_o.values)
                    ]
                    or [float(series_list[0].values[ci] or 0.0)]
                )
                for ci in range(len(cats))
            ]
            sec_per_cat = [
                min(
                    [
                        float(s_o.values[ci] or 0.0)
                        for i_s, s_o in enumerate(series_list)
                        if (s_o.axis == "secondary" or i_s == len(series_list) - 1) and ci < len(s_o.values)
                    ]
                    or [0.0]
                )
                for ci in range(len(cats))
            ]
            pri_max = max(pri_per_cat + [1.0])
            sec_max_all = max(sec_per_cat + [1.0])
            s2_ceil = _infer_nice_y_max(sec_max_all * 1.12)
            if ("%" in str(chart.secondary_unit or "") or "%" in str(chart.secondary_num_fmt or "")) and 75.0 <= sec_max_all <= 98.0:
                s2_ceil = 100.0
            req_pri_max = pri_max * 1.56
            if min(sec_per_cat + [0.0]) > 0.0 and s2_ceil > 0.0:
                for p_v, s_v in zip(pri_per_cat, sec_per_cat):
                    s_frac = s_v / s2_ceil
                    if s_frac > 0.24:
                        req_pri_max = max(req_pri_max, p_v / max(0.20, s_frac - 0.16))
            if pri_max > 0:
                ET.SubElement(v_sc, C + "max", val=f"{_infer_nice_y_max(req_pri_max):g}")
                ET.SubElement(v_sc, C + "min", val="0")
        elif ct == "waterfall_2d" and plan.get("wf_items"):
            wf_its = plan["wf_items"]
            wf_tops = [float(it["base"]) + float(it["height"]) for it in wf_its]
            wf_deltas = [float(it["height"]) for it in wf_its[1:-1]] if len(wf_its) >= 3 else []
            if min(wf_tops) >= 50.0 and wf_deltas and (max(wf_deltas) / max(1.0, max(wf_tops))) < 0.12:
                wf_floor = math.floor((min(wf_tops) * 0.82) / 10.0) * 10.0
                wf_ceil = math.ceil((max(wf_tops) * 1.06) / 5.0) * 5.0
                ET.SubElement(v_sc, C + "max", val=f"{wf_ceil:g}")
                ET.SubElement(v_sc, C + "min", val=f"{max(0.0, wf_floor):g}")
        if v_sc.find(C + "min") is None and ct not in _AUTO_MIN_TYPES:
            # Columns, bars, cylinders, cones and areas encode values as lengths: the axis starts at zero. PowerPoint's
            # automatic axis lifts the minimum when values sit close together (91.5..97.8 -> 88), which turns a
            # 6-point gain into a bar five times taller.
            all_v = [_safe_float(v) for s_o in series_list for v in (s_o.values or [])]
            all_v = [v for v in all_v if v is not None]
            if all_v and min(all_v) >= 0.0:
                ET.SubElement(v_sc, C + "min", val="0")
        ET.SubElement(val_ax, C + "delete", val="1" if ct in ("progress_bar_2d", "funnel_25d") else "0")
        ET.SubElement(val_ax, C + "axPos", val="b" if is_horiz else "l")
        if ct not in ("progress_bar_2d", "funnel_25d"):
            mg = ET.SubElement(val_ax, C + "majorGridlines")
            mg_ln = ET.SubElement(ET.SubElement(mg, C + "spPr"), A + "ln", w="9525" if ct == "radar_2d" else "6350")
            ET.SubElement(ET.SubElement(mg_ln, A + "solidFill"), A + "srgbClr", val=clamp_hex(grid_clr))
            if ct != "radar_2d":
                ET.SubElement(mg_ln, A + "prstDash", val="dash")
        if not is_horiz and ct != "radar_2d":
            _append_axis_title_el(val_ax, chart.y_axis_title, font_family, ax_lbl_clr, vertical=True, is_mini_box=is_mini_box)
        if ct == "percent_stacked_column_3d":
            ET.SubElement(val_ax, C + "numFmt", formatCode="0%", sourceLinked="0")
        elif ct == "butterfly_25d":
            all_int_bf = all(
                abs(v - round(v)) < 1e-6
                for v in (plan.get("left_abs") or []) + (plan.get("right_pos") or [])
            )
            if chart.num_fmt:
                bf_fmt = str(chart.num_fmt).strip()
            elif str(chart.unit or "").strip() == "%":
                bf_fmt = '0"%";0"%";0"%"' if all_int_bf else '0.0"%";0.0"%";0"%"'
            else:
                bf_fmt = "0;0;0" if all_int_bf else "General;General;0"
            ET.SubElement(val_ax, C + "numFmt", formatCode=bf_fmt, sourceLinked="0")
        elif chart.num_fmt:
            ET.SubElement(val_ax, C + "numFmt", formatCode=str(chart.num_fmt), sourceLinked="0")
        ET.SubElement(val_ax, C + "majorTickMark", val="none")
        ET.SubElement(val_ax, C + "minorTickMark", val="none")
        ET.SubElement(val_ax, C + "tickLblPos", val="none" if ct in ("radar_2d", "progress_bar_2d", "funnel_25d") else "nextTo")
        va_sp = ET.SubElement(val_ax, C + "spPr")
        ET.SubElement(ET.SubElement(va_sp, A + "ln"), A + "noFill")
        val_ax_sz = "700" if is_mini_box else ("950" if is_2d else "1000")
        _append_axis_txpr(val_ax, font_family, val_ax_sz, ax_lbl_clr)
        ET.SubElement(val_ax, C + "crossAx", val="1001")
        ET.SubElement(val_ax, C + "crossBetween", val="midCat" if ct == "glow_area_2d" else "between")
        if ct == "butterfly_25d" and plan.get("wing_step"):
            ET.SubElement(val_ax, C + "majorUnit", val=f"{float(plan['wing_step']):g}")

        if ct == "matrix_3d":
            ser_ax = ET.SubElement(pa, C + "serAx")
            ET.SubElement(ser_ax, C + "axId", val="1003")
            ET.SubElement(ET.SubElement(ser_ax, C + "scaling"), C + "orientation", val="minMax")
            ET.SubElement(ser_ax, C + "delete", val="0")
            ET.SubElement(ser_ax, C + "axPos", val="b")
            ET.SubElement(ser_ax, C + "majorTickMark", val="none")
            ET.SubElement(ser_ax, C + "minorTickMark", val="none")
            ET.SubElement(ser_ax, C + "tickLblPos", val="nextTo")
            sa_sp = ET.SubElement(ser_ax, C + "spPr")
            ET.SubElement(ET.SubElement(sa_sp, A + "ln"), A + "noFill")
            _append_axis_txpr(ser_ax, font_family, "700" if is_mini_box else "950", ax_lbl_clr, bold=not is_mini_box)
            ET.SubElement(ser_ax, C + "crossAx", val="1002")

        if has_secondary_axes:
            cat_ax2 = ET.SubElement(pa, C + "catAx")
            ET.SubElement(cat_ax2, C + "axId", val="2001")
            ET.SubElement(ET.SubElement(cat_ax2, C + "scaling"), C + "orientation", val="minMax")
            ET.SubElement(cat_ax2, C + "delete", val="1")
            ET.SubElement(cat_ax2, C + "axPos", val="b")
            ET.SubElement(cat_ax2, C + "majorTickMark", val="none")
            ET.SubElement(cat_ax2, C + "minorTickMark", val="none")
            ET.SubElement(cat_ax2, C + "tickLblPos", val="nextTo")
            ET.SubElement(cat_ax2, C + "crossAx", val="2002")
            ET.SubElement(cat_ax2, C + "crosses", val="autoZero")

            val_ax2 = ET.SubElement(pa, C + "valAx")
            ET.SubElement(val_ax2, C + "axId", val="2002")
            v2_sc = ET.SubElement(val_ax2, C + "scaling")
            ET.SubElement(v2_sc, C + "orientation", val="minMax")
            sec_vals_all = [
                float(v)
                for i_s, s_o in enumerate(series_list)
                if (s_o.axis == "secondary" or i_s == len(series_list) - 1)
                for v in s_o.values
                if v is not None
            ]
            if sec_vals_all and min(sec_vals_all) >= 0.0 and max(sec_vals_all) > 0.0:
                s2_max = _infer_nice_y_max(max(sec_vals_all) * 1.12)
                if ("%" in str(chart.secondary_unit or "") or "%" in str(chart.secondary_num_fmt or "")) and 75.0 <= max(sec_vals_all) <= 98.0:
                    s2_max = 100.0
                # Pin min=0 so PowerPoint never auto-zooms tight high-value curves down into the primary bars
                ET.SubElement(v2_sc, C + "max", val=f"{s2_max:g}")
                ET.SubElement(v2_sc, C + "min", val="0")
            ET.SubElement(val_ax2, C + "delete", val="0")
            ET.SubElement(val_ax2, C + "axPos", val="r")
            if chart.secondary_unit:
                _append_axis_title_el(
                    val_ax2,
                    chart.secondary_unit,
                    font_family,
                    _pick_contrasting_accent(series_colors[0], palette, series_colors) if palette.is_dark_stage else ax_lbl_clr,
                    vertical=True,
                    is_mini_box=is_mini_box,
                )
            sec_fmt_ax = str(chart.secondary_num_fmt or "").strip()
            if sec_fmt_ax:
                ET.SubElement(val_ax2, C + "numFmt", formatCode=sec_fmt_ax, sourceLinked="0")
            ET.SubElement(val_ax2, C + "majorTickMark", val="none")
            ET.SubElement(val_ax2, C + "minorTickMark", val="none")
            ET.SubElement(val_ax2, C + "tickLblPos", val="nextTo")
            va2_sp = ET.SubElement(val_ax2, C + "spPr")
            ET.SubElement(ET.SubElement(va2_sp, A + "ln"), A + "noFill")
            _append_axis_txpr(
                val_ax2,
                font_family,
                val_ax_sz,
                _pick_contrasting_accent(series_colors[0], palette, series_colors) if palette.is_dark_stage else ax_lbl_clr,
                bold=True,
            )
            ET.SubElement(val_ax2, C + "crossAx", val="2001")
            ET.SubElement(val_ax2, C + "crosses", val="max")
            ET.SubElement(val_ax2, C + "crossBetween", val="between")

    pa_sp = ET.SubElement(pa, C + "spPr")
    ET.SubElement(pa_sp, A + "noFill")
    ET.SubElement(ET.SubElement(pa_sp, A + "ln"), A + "noFill")
    cs_sp = ET.SubElement(cs, C + "spPr")
    ET.SubElement(cs_sp, A + "noFill")
    ET.SubElement(ET.SubElement(cs_sp, A + "ln"), A + "noFill")

    show_legend = (
        not force_hide_legend
        and (not is_mini_box or (len(series_list) > 1 and float(chart_box_pt[3]) >= 132.0))
        and ((len(series_list) > 1) or ct == "butterfly_25d" or (ct in _CIRCULAR_TYPES and not is_mini_box))
    )
    if show_legend:
        leg = ET.SubElement(ch_el, C + "legend")
        ET.SubElement(leg, C + "legendPos", val="b" if ct in _CIRCULAR_TYPES else "t")
        for hid_idx in sorted(set(hidden_legend_indices)):
            le = ET.SubElement(leg, C + "legendEntry")
            ET.SubElement(le, C + "idx", val=str(hid_idx))
            ET.SubElement(le, C + "delete", val="1")
        ET.SubElement(leg, C + "overlay", val="0")
        leg_tx = ET.SubElement(leg, C + "txPr")
        ET.SubElement(leg_tx, A + "bodyPr")
        ET.SubElement(leg_tx, A + "lstStyle")
        leg_rpr = ET.SubElement(ET.SubElement(ET.SubElement(leg_tx, A + "p"), A + "pPr"), A + "defRPr", sz="750" if is_mini_box else "1000", b="1")
        ET.SubElement(ET.SubElement(leg_rpr, A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.text_main))
        ET.SubElement(leg_rpr, A + "latin", typeface=font_family)
        ET.SubElement(leg_rpr, A + "ea", typeface=font_family)

    ET.SubElement(ch_el, C + "plotVisOnly", val="1")
    ext_data = ET.SubElement(cs, C + "externalData", **{R + "id": xlsx_rel_id})
    ET.SubElement(ext_data, C + "autoUpdate", val="0")
    return xml_bytes(cs)


def build_standalone_chart_parts(
    chart_spec: ChartSpec | dict[str, Any],
    palette: Palette,
    font_family: str,
    xlsx_rel_id: str = "rId1",
    *,
    include_internal_title: bool = True,
    chart_box_pt: tuple[float, float, float, float] | None = None,
) -> tuple[bytes, bytes]:
    """Compile a standalone native ``<c:chartSpace>`` XML and backing ``.xlsx`` workbook."""
    issues = validate_chart_data(chart_spec)
    if issues:
        raise ValueError("; ".join(item["detail"] for item in issues))
    spec = ChartSpec.model_validate(chart_spec) if isinstance(chart_spec, dict) else chart_spec
    return (
        _build_chart_xml(
            spec,
            palette,
            font_family,
            xlsx_rel_id,
            include_internal_title=include_internal_title,
            chart_box_pt=chart_box_pt,
        ),
        _build_chart_xlsx_bytes(spec, palette=palette),
    )


def analyze_chart_trend(
    chart_type: str,
    categories: list[Any],
    series: list[Any],
    *,
    unit: str = "",
    show_trend_arrow: bool | str = "auto",
    overlay_style: str = "auto",
    is_dark: bool = True,
) -> dict[str, Any] | None:
    """Evaluate real chart data for 3D trend arrow, vector milestone bridge, peak crown, or TOP 1 rail."""
    ct = "cylinder_3d" if chart_type == "auto" else str(chart_type or "").strip().lower()
    ov_style = str(overlay_style or "auto").strip().lower()
    if show_trend_arrow is False or ov_style == "none":
        return None
    explicit_ov = ov_style in ("ribbon_3d", "cagr_bridge", "peak_crown", "ranking_rail", "funnel_steps")
    if show_trend_arrow == "auto" and not is_dark and not explicit_ov:
        return None
    if not categories or not series:
        return None

    cats = [str(c) for c in categories]
    n_cats = len(cats)
    mat_ser: list[list[float]] = []
    for ser in series:
        vals_raw = getattr(ser, "values", None) if not isinstance(ser, dict) else ser.get("values")
        if not isinstance(vals_raw, (list, tuple)) or len(vals_raw) < n_cats:
            return None
        row: list[float] = []
        for v in vals_raw[:n_cats]:
            if v is None or isinstance(v, bool):
                return None
            row.append(float(v))
        mat_ser.append(row)
    if not mat_ser:
        return None

    if ct == "bar_3d" or ov_style == "ranking_rail":
        if n_cats < 2 or ct not in ("bar_3d", "progress_bar_2d"):
            return None
        vals = [sum(s[i] for s in mat_ser) if len(mat_ser) > 1 else mat_ser[0][i] for i in range(n_cats)]
        peak_idx = max(range(n_cats), key=lambda i: vals[i])
        peak_val = vals[peak_idx]
        if peak_val <= 0:
            return None
        return {
            "kind": "bar_spine",
            "peak_idx": peak_idx,
            "peak_val": peak_val,
            "n_cats": n_cats,
            "cats": cats,
            "vals": vals,
            "pill": "TOP 1",
            "delta_txt": "",
        }

    if ct not in (_TREND_ARROW_TYPES | {"combo_column_line"}) or n_cats < 2:
        return None

    if ct in ("stacked_column_3d", "area_3d"):
        vals = [sum(s[i] for s in mat_ser) for i in range(n_cats)]
    elif ct in ("cylinder_target_3d", "combo_column_line"):
        vals = list(mat_ser[0][:n_cats])
    else:
        vals = [max(s[i] for s in mat_ser) for i in range(n_cats)]

    peak_idx = max(range(n_cats), key=lambda i: vals[i])
    peak_v = vals[peak_idx]
    if peak_v <= 0:
        return None

    if ov_style == "peak_crown":
        u_short = _scrub_dots(unit.strip()) if unit and len(unit.strip()) <= 4 else ""
        pv_str = str(int(round(peak_v))) if abs(peak_v - round(peak_v)) < 1e-6 else f"{peak_v:g}"
        ratio_p = (peak_v / vals[0]) if vals[0] > 0 else 0.0
        gain_tail = f" | ▲{ratio_p:.1f}x" if (ratio_p >= 1.8 and peak_idx > 0) else ""
        return {
            "kind": "peak_crown",
            "peak_idx": peak_idx,
            "peak_val": peak_v,
            "n_cats": n_cats,
            "cats": cats,
            "vals": vals,
            "pill": f"峰值 {pv_str}{u_short}{gain_tail}".strip(),
            "delta_txt": f"▲{ratio_p:.1f}x" if ratio_p >= 1.8 else "",
            "has_multi_series": len(mat_ser) > 1 and ct != "cylinder_target_3d",
        }

    if n_cats < 3:
        return None

    start_v = vals[0]
    end_v = vals[peak_idx] if ov_style == "cagr_bridge" else vals[-1]
    if end_v <= 0 or peak_idx < n_cats // 2:
        return None
    if start_v >= 0:
        if not (end_v > start_v * 1.15):
            return None
    else:
        if not (end_v > start_v + abs(start_v) * 0.15):
            return None

    if start_v > 0:
        ratio = end_v / start_v
        pct = (end_v - start_v) / start_v * 100.0
        pct_txt = f"+{round(pct)}%" if pct >= 10.0 else f"+{pct:.1f}%"
        if ov_style == "cagr_bridge":
            steps_n = max(1, peak_idx)
            cagr = ((end_v / start_v) ** (1.0 / steps_n) - 1.0) * 100.0
            pill = f"跃升 {ratio:.1f}x | +{round(cagr)}%/期" if ratio >= 2.2 else f"累计 {pct_txt}"
        else:
            pill = f"▲ {ratio:.1f}x" if ratio >= 2.0 else f"▲ {pct_txt}"
        delta_txt = pct_txt
    else:
        end_str = str(int(round(end_v))) if abs(end_v - round(end_v)) < 1e-6 else f"{end_v:g}"
        u_short = unit.strip() if unit and len(unit.strip()) <= 4 else ""
        if abs(start_v) < 1e-9:
            pill = f"▲ 0→{end_str}{u_short}".strip()
            delta_txt = ""
        else:
            pill = f"▲ +{end_str}{u_short}".strip()
            delta_txt = f"+{end_str}{u_short}".strip()

    eff_kind = "cagr_bridge" if ov_style == "cagr_bridge" else "up_arrow"
    early_max = max(vals[: max(1, n_cats // 2)])
    return {
        "kind": eff_kind,
        "peak_idx": peak_idx,
        "peak_val": peak_v,
        "n_cats": n_cats,
        "cats": cats,
        "vals": vals,
        "early_max_ratio": early_max / max(1e-9, peak_v),
        "pill": pill,
        "delta_txt": delta_txt,
        "has_multi_series": len(mat_ser) > 1 and ct != "cylinder_target_3d",
    }


def _infer_nice_y_max(max_val: float) -> float:
    """Infer PowerPoint's automatic nice upper axis bound for positive data ranges."""
    if max_val <= 0.0:
        return 1.0
    mag = 10.0 ** math.floor(math.log10(max_val))
    target_step = (max_val / 8.5) * 0.86
    step = mag
    for mult in (0.1, 0.2, 0.25, 0.5, 1.0, 2.0, 2.5, 5.0, 10.0):
        cand = mult * mag
        if cand >= target_step:
            step = cand
            break
    top = math.ceil(max_val / step) * step
    return float(top)


def _boxes_overlap(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> bool:
    return (a[0] < b[2]) and (a[2] > b[0]) and (a[1] < b[3]) and (a[3] > b[1])


def mount_chart_visual_overlays(
    tree: ET._Element,
    s_rels_root: ET._Element,
    media_store: dict[str, bytes],
    nxt: int,
    palette: Palette,
    font_family: str,
    *,
    chart_type: str,
    chart_frame_el: ET._Element,
    gf_box_in: tuple[float, float, float, float],
    container_box_in: tuple[float, float, float, float] | None = None,
    show_pedestal: bool = True,
    trend_info: dict[str, Any] | None = None,
    name_prefix: str = "chart",
    pedestal_name: str | None = None,
    chart_spec: ChartSpec | dict[str, Any] | None = None,
    has_internal_title: bool = False,
) -> int:
    """Mount 3D holographic pedestal, doughnut center KPI, and data-anchored 3D trend arrow / bar spine."""
    ct = "cylinder_3d" if chart_type == "auto" else str(chart_type or "").strip().lower()
    gf_x, gf_y, gf_w, gf_h = gf_box_in
    cont_x, _, cont_w, _ = container_box_in if container_box_in is not None else gf_box_in
    is_dark = palette.is_dark_stage

    c_obj = ChartSpec.model_validate(chart_spec) if isinstance(chart_spec, dict) else chart_spec
    ser_pal = _resolve_series_palette(c_obj, palette) if c_obj is not None else list(palette.chart_series)
    contrast_hex = _pick_contrasting_accent(ser_pal[0], palette, ser_pal)

    if ct in ("doughnut_kpi", "gauge_half_25d") and gf_w >= 1.6 and gf_h >= 1.2:
        kpi_val_txt = ""
        kpi_sub_txt = ""
        if c_obj is not None:
            raw_ck = c_obj.center_kpi
            if isinstance(raw_ck, str) and raw_ck.strip():
                kpi_val_txt = _scrub_dots(raw_ck.strip())
            elif raw_ck is not False and c_obj.series and c_obj.series[0].values:
                vals_d = [max(0.0, float(v or 0.0)) for v in c_obj.series[0].values]
                if ct == "gauge_half_25d" and len(vals_d) == 1:
                    u_g = "%" if str(c_obj.unit or "").strip() == "%" else ""
                    kpi_val_txt = f"{vals_d[0]:g}{u_g}"
                    if not c_obj.center_label and c_obj.categories:
                        kpi_sub_txt = _scrub_dots(str(c_obj.categories[0]))[:10]
                else:
                    tot_d = sum(vals_d)
                    top_i = max(range(len(vals_d)), key=lambda i: vals_d[i])
                    if tot_d > 0:
                        pct_d = vals_d[top_i] / tot_d * 100.0
                        kpi_val_txt = f"{pct_d:.1f}%" if abs(pct_d - round(pct_d)) >= 0.15 else f"{round(pct_d)}%"
                        if not c_obj.center_label and top_i < len(c_obj.categories):
                            kpi_sub_txt = _scrub_dots(str(c_obj.categories[top_i]))[:10]
            if c_obj.center_label:
                kpi_sub_txt = _scrub_dots(c_obj.center_label.strip())[:12]
        if kpi_val_txt:
            if ct == "gauge_half_25d":
                has_g_leg = bool(c_obj is not None and len(c_obj.categories) >= 2 and c_obj.target_value is None)
                ring_cy = gf_y + gf_h * (0.435 if has_g_leg else 0.495)
            else:
                ring_cy = gf_y + gf_h * (0.50 if has_internal_title else 0.445)
            hole_w = round(min(gf_w * 0.42, gf_h * 0.54, 1.72), 3)
            hole_h = round(min(0.72, gf_h * 0.32), 3)
            hx0 = round(gf_x + (gf_w - hole_w) * 0.5, 4)
            hy0 = round(ring_cy - hole_h * 0.5, 4)
            kpi_sp = make_shape_sp(nxt, f"{name_prefix}_center_kpi", hx0, hy0, hole_w, hole_h)
            val_fg = clamp_hex(contrast_hex if (is_dark and ct == "gauge_half_25d") else (palette.accent if is_dark else palette.primary))
            lines_ck = [kpi_val_txt] + ([kpi_sub_txt] if kpi_sub_txt else [])
            attach_text_body(
                kpi_sp,
                lines_ck,
                font_family=font_family,
                font_pt=18.5 if (ct == "gauge_half_25d" and gf_h >= 2.1) else (17.5 if gf_h >= 2.1 else 13.5),
                min_font_pt=10.0,
                bold=True,
                color_hex=val_fg,
                align="ctr",
                anchor="ctr",
                l_ins_in=0.02,
                r_ins_in=0.02,
                t_ins_in=0.01,
                b_ins_in=0.01,
                box_in=(hole_w, hole_h),
                leading=1.08,
                space_after_pt=1.0,
            )
            ps_ck = kpi_sp.findall(".//" + A + "p")
            if len(ps_ck) >= 2:
                for r_sub in ps_ck[1].findall(".//" + A + "rPr"):
                    r_sub.set("sz", "850")
                    r_sub.set("b", "0")
                    sf_sub = r_sub.find(A + "solidFill")
                    if sf_sub is not None:
                        for c_el in list(sf_sub):
                            sf_sub.remove(c_el)
                        ET.SubElement(sf_sub, A + "srgbClr", val=clamp_hex(palette.text_muted))
            tree.append(kpi_sp)
            nxt += 1

            if ct == "gauge_half_25d":
                base_w = round(min(gf_w * 0.56, hole_w * 1.45), 3)
                base_sp = make_shape_sp(
                    nxt,
                    f"{name_prefix}_gauge_baseline",
                    round(gf_x + (gf_w - base_w) * 0.5, 4),
                    round(hy0 + hole_h + 0.02, 4),
                    base_w,
                    0.024,
                    prst="roundRect",
                    corner_radius_in=0.012,
                    grad_stops=[
                        (0, palette.primary, 0.10),
                        (50000, contrast_hex if is_dark else palette.primary, 0.85),
                        (100000, palette.primary, 0.10),
                    ],
                    angle_deg=0.0,
                )
                tree.append(base_sp)
                nxt += 1

    if ct == "funnel_25d" and c_obj is not None and c_obj.overlay_style != "none" and gf_w >= 3.2 and gf_h >= 1.8:
        plan_f = _plan_chart_workbook_table(c_obj, palette)
        step_rates: list[float] = plan_f.get("step_rates") or []
        n_f = len(c_obj.categories)
        if step_rates and 2 <= n_f <= 6:
            plot_top_f = gf_y + 0.08 * gf_h
            plot_bot_f = gf_y + 0.94 * gf_h
            row_step_f = (plot_bot_f - plot_top_f) / n_f
            pw_f = min(1.06, max(0.78, gf_w * 0.19))
            ph_f = min(0.24, row_step_f * 0.46)
            px_f = round(gf_x + gf_w - pw_f - 0.06, 4)
            pill_bg_f = mix_hex(palette.card_bg, contrast_hex if is_dark else palette.primary, 0.16 if is_dark else 0.08)
            pill_fg_f = clamp_hex(contrast_hex if is_dark else palette.primary)
            if wcag_contrast(pill_fg_f, pill_bg_f) < 4.2:
                pill_fg_f = harmonious_text_color_on(pill_bg_f, palette, min_ratio=4.5)
            for si_f, rate_v in enumerate(step_rates):
                mid_y = plot_top_f + (si_f + 1.0) * row_step_f
                py_f = round(mid_y - ph_f * 0.5, 4)
                step_sp = make_shape_sp(
                    nxt,
                    f"{name_prefix}_funnel_step_{si_f}",
                    px_f,
                    py_f,
                    pw_f,
                    ph_f,
                    prst="roundRect",
                    corner_radius_in=0.12,
                    solid_hex=pill_bg_f,
                    solid_alpha=0.95,
                    border_hex=contrast_hex if is_dark else mix_hex(palette.primary, "FFFFFF", 0.35),
                    border_pt=0.9,
                )
                attach_text_body(
                    step_sp,
                    [f"▼ 转化 {rate_v:.0f}%"],
                    font_family=font_family,
                    font_pt=8.2,
                    min_font_pt=7.2,
                    bold=True,
                    color_hex=pill_fg_f,
                    align="ctr",
                    anchor="ctr",
                    l_ins_in=0.04,
                    r_ins_in=0.04,
                    t_ins_in=0.01,
                    b_ins_in=0.01,
                    box_in=(pw_f, ph_f),
                    leading=1.05,
                    space_after_pt=0.0,
                )
                tree.append(step_sp)
                nxt += 1

    def _gf_insert_index() -> int:
        anchor = chart_frame_el
        while anchor.getparent() is not None and anchor.getparent() is not tree:
            anchor = anchor.getparent()
        return list(tree).index(anchor) if anchor.getparent() is tree else len(tree)

    if show_pedestal and is_dark and ct in _VIEW3D_PRESETS and gf_w >= 1.5 and gf_h >= 1.0:
        if ct == "pie_3d":
            ped_png = render_holo_stage_pedestal_rgba(palette, kind="disc", size=(1200, 300))
            ped_w = round(min(gf_w * 0.70, gf_h * 1.48), 3)
            ped_h = round(min(gf_h * 0.24, ped_w * 0.23), 3)
            ped_x = round(gf_x + (gf_w - ped_w) * 0.5, 4)
            ped_y = round(min(gf_y + gf_h * 0.885 - ped_h, gf_y + gf_h * 0.665), 4)
        elif ct in ("bar_3d", "matrix_3d"):
            ped_png = render_holo_stage_pedestal_rgba(palette, kind="platform", size=(1400, 260))
            ped_w = round(gf_w * (0.85 if ct == "matrix_3d" else 0.87), 3)
            ped_h = round(min(0.38 if ct == "matrix_3d" else 0.42, gf_h * (0.080 if ct == "matrix_3d" else 0.090)), 3)
            ped_x = round(gf_x + (gf_w - ped_w) * 0.5 if ct == "matrix_3d" else gf_x + gf_w * 0.10, 4)
            ped_y = round(gf_y + gf_h * (0.900 if ct == "matrix_3d" else 0.885), 4)
        else:
            ped_png = render_holo_stage_pedestal_rgba(palette, kind="platform", size=(1400, 260))
            ped_w = round(gf_w * 0.89, 3)
            ped_h = round(min(0.58, gf_h * 0.115), 3)
            ped_x = round(gf_x + gf_w * 0.08, 4)
            ped_y = round(gf_y + gf_h * 0.810, 4)
        inject_picture_box(
            tree,
            s_rels_root,
            media_store,
            nxt,
            pedestal_name or f"{name_prefix}_pedestal",
            ped_png,
            ped_x,
            ped_y,
            ped_w,
            ped_h,
            prst="rect",
            corner_radius_in=None,
            preserve_rgba=True,
            insert_at=_gf_insert_index(),
            media_prefix="chped",
        )
        nxt += 1

    if not trend_info:
        return nxt

    if trend_info["kind"] in ("up_arrow", "cagr_bridge", "peak_crown") and gf_w >= 2.2 and gf_h >= 1.6:
        vals = [float(v) for v in (trend_info.get("vals") or [])]
        if ct == "cylinder_target_3d" and c_obj is not None:
            plan_ct = _plan_chart_workbook_table(c_obj, palette)
            ceil_vals = [float(v) for v in (plan_ct.get("tot_targets") or vals)]
        else:
            ceil_vals = list(vals)
        n_c = max(2, int(trend_info.get("n_cats", len(vals) or 3)))
        p_i = max(0, min(n_c - 1, int(trend_info.get("peak_idx", n_c - 1))))
        has_leg = bool(trend_info.get("has_multi_series"))
        has_labels = ct not in ("stacked_column_3d", "percent_stacked_column_3d", "area_3d", "cylinder_target_3d")

        # Derive actual plot bounds inside the native chart frame (calibrated to COM 3D projection)
        plot_x0 = gf_x + min(gf_w * 0.17, max(0.74, 0.44 + 0.062 * gf_w))
        plot_x1 = gf_x + gf_w - min(gf_w * 0.10, max(0.28, 0.065 * gf_w))
        plot_w = max(1.2, plot_x1 - plot_x0)
        plot_y_top = gf_y + (0.195 if has_leg else 0.135) * gf_h
        plot_y_bot = gf_y + 0.855 * gf_h
        plot_h = max(1.0, plot_y_bot - plot_y_top)

        y_min = 0.0 if (not ceil_vals or min(ceil_vals) >= 0.0) else -_infer_nice_y_max(abs(min(ceil_vals)))
        hr_mult = 1.38 if ct == "cylinder_target_3d" else (1.42 if ct == "combo_column_line" else 1.46)
        y_max = _infer_nice_y_max((max(ceil_vals) if ceil_vals else 1.0) * hr_mult)
        y_span = max(1e-9, y_max - y_min)

        cat_step = plot_w / n_c
        cat_xs = [plot_x0 + (i + 0.5) * cat_step for i in range(n_c)]
        bar_ys = [
            plot_y_bot - ((max(y_min, ceil_vals[i] if i < len(ceil_vals) else 0.0) - y_min) / y_span) * plot_h
            for i in range(n_c)
        ]
        lbl_clear = 0.44 if has_labels else 0.22
        safe_ys = [max(plot_y_top + 0.06, bar_ys[i] - lbl_clear) for i in range(n_c)]

        if trend_info["kind"] == "cagr_bridge" and p_i >= 1:
            bx0 = round(cat_xs[0], 4)
            bx1 = round(cat_xs[p_i], 4)
            min_safe_y = min(safe_ys[: p_i + 1])
            sky_top_y = gf_y + (0.14 if has_leg else 0.05) * gf_h
            rail_y = round(max(sky_top_y + 0.14, min_safe_y - 0.18), 4)
            start_bot_y = round(max(rail_y + 0.10, min(plot_y_bot - 0.35, safe_ys[0] - 0.04)), 4)
            end_bot_y = round(max(rail_y + 0.10, min(plot_y_bot - 0.35, safe_ys[p_i] - 0.05)), 4)

            # Left launch riser + glowing node dot
            riser_l = make_shape_sp(
                nxt,
                f"{name_prefix}_bridge_riser_l",
                round(bx0 - 0.009, 4),
                rail_y,
                0.018,
                round(max(0.08, start_bot_y - rail_y), 4),
                solid_hex=palette.accent,
                solid_alpha=0.80,
            )
            dot_l = make_shape_sp(
                nxt + 1,
                f"{name_prefix}_bridge_dot_l",
                round(bx0 - 0.042, 4),
                round(start_bot_y - 0.042, 4),
                0.084,
                0.084,
                prst="ellipse",
                solid_hex=palette.accent,
                border_hex="FFFFFF",
                border_pt=0.85,
            )
            # Horizontal gradient sky bridge rail
            rail_sp = make_shape_sp(
                nxt + 2,
                f"{name_prefix}_bridge_rail",
                bx0,
                round(rail_y - 0.010, 4),
                round(max(0.4, bx1 - bx0), 4),
                0.022,
                prst="roundRect",
                corner_radius_in=0.011,
                grad_stops=[
                    (0, palette.accent, 0.88),
                    (55000, mix_hex(palette.accent, contrast_hex, 0.5), 0.95),
                    (100000, contrast_hex, 1.0),
                ],
                angle_deg=0.0,
            )
            # Right target drop stem + downward vector arrowhead
            riser_r = make_shape_sp(
                nxt + 3,
                f"{name_prefix}_bridge_riser_r",
                round(bx1 - 0.010, 4),
                rail_y,
                0.020,
                round(max(0.08, end_bot_y - rail_y - 0.05), 4),
                solid_hex=contrast_hex,
                solid_alpha=0.95,
            )
            head_r = make_shape_sp(
                nxt + 4,
                f"{name_prefix}_bridge_arrow_r",
                round(bx1 - 0.058, 4),
                round(end_bot_y - 0.075, 4),
                0.116,
                0.085,
                prst="triangle",
                solid_hex=contrast_hex,
            )
            xf_hr = head_r.find(P + "spPr/" + A + "xfrm")
            if xf_hr is not None:
                xf_hr.set("rot", "10800000")
            tree.extend([riser_l, dot_l, rail_sp, riser_r, head_r])
            nxt += 5

            pill_txt = str(trend_info.get("pill") or "")
            if pill_txt:
                res_f, _ = substitute_cjk_or_latin_font(font_family)
                mp = measure_text(pill_txt, res_f, 9.8, 3.4, 0.28, bold=True, margin_in=0.0, leading=1.12)
                pw = round(max(1.05, min(2.65, mp["max_width_pt"] / 72.0 + 0.30)), 3)
                ph = 0.27
                px = round(max(gf_x + 0.10, min(gf_x + gf_w - pw - 0.10, (bx0 + bx1 - pw) * 0.5)), 4)
                py = round(max(gf_y + 0.02, rail_y - ph * 0.5), 4)
                p_fg = (
                    contrast_hex
                    if wcag_contrast(contrast_hex, palette.card_bg) >= 4.2
                    else harmonious_text_color_on(palette.card_bg, palette, min_ratio=4.5)
                )
                pill_sp = make_shape_sp(
                    nxt,
                    f"{name_prefix}_bridge_pill",
                    px,
                    py,
                    pw,
                    ph,
                    prst="roundRect",
                    corner_radius_in=0.135,
                    solid_hex=palette.card_bg,
                    solid_alpha=0.96 if is_dark else 0.99,
                    border_hex=contrast_hex,
                    border_pt=1.20,
                    glow_hex=contrast_hex if is_dark else None,
                    glow_rad_pt=5.0,
                    glow_alpha=0.32,
                )
                attach_text_body(
                    pill_sp,
                    [pill_txt],
                    font_family=font_family,
                    font_pt=9.8,
                    min_font_pt=8.2,
                    bold=True,
                    color_hex=p_fg,
                    align="ctr",
                    anchor="ctr",
                    l_ins_in=0.06,
                    r_ins_in=0.06,
                    t_ins_in=0.01,
                    b_ins_in=0.01,
                    box_in=(pw, ph),
                    leading=1.10,
                    space_after_pt=0.0,
                )
                tree.append(pill_sp)
                nxt += 1
            return nxt

        if trend_info["kind"] == "peak_crown":
            cx_p = cat_xs[p_i]
            sky_top_y = gf_y + (0.14 if has_leg else 0.04) * gf_h
            dot_cy = round(max(sky_top_y + 0.42, min(plot_y_bot - 0.42, safe_ys[p_i] - 0.04)), 4)
            ph = 0.27
            pill_txt = str(trend_info.get("pill") or "")
            res_f, _ = substitute_cjk_or_latin_font(font_family)
            mp = measure_text(pill_txt, res_f, 9.8, 3.4, 0.28, bold=True, margin_in=0.0, leading=1.12)
            pw = round(max(1.12, min(2.65, mp["max_width_pt"] / 72.0 + 0.30)), 3)
            px = round(max(gf_x + 0.10, min(gf_x + gf_w - pw - 0.10, cx_p - pw * 0.5)), 4)
            py = round(max(sky_top_y, dot_cy - ph - 0.17), 4)
            stem_top = round(py + ph, 4)
            stem_h = round(max(0.06, dot_cy - stem_top), 4)

            halo_sp = make_shape_sp(
                nxt,
                f"{name_prefix}_crown_halo",
                round(cx_p - 0.085, 4),
                round(dot_cy - 0.085, 4),
                0.17,
                0.17,
                prst="ellipse",
                solid_hex=contrast_hex,
                solid_alpha=0.26,
                border_hex=contrast_hex,
                border_pt=0.8,
                border_alpha=0.70,
            )
            core_sp = make_shape_sp(
                nxt + 1,
                f"{name_prefix}_crown_dot",
                round(cx_p - 0.038, 4),
                round(dot_cy - 0.038, 4),
                0.076,
                0.076,
                prst="ellipse",
                solid_hex=contrast_hex,
                border_hex="FFFFFF",
                border_pt=0.85,
            )
            stem_sp = make_shape_sp(
                nxt + 2,
                f"{name_prefix}_crown_stem",
                round(cx_p - 0.009, 4),
                stem_top,
                0.018,
                stem_h,
                solid_hex=contrast_hex,
                solid_alpha=0.92,
            )
            p_fg = (
                contrast_hex
                if wcag_contrast(contrast_hex, palette.card_bg) >= 4.2
                else harmonious_text_color_on(palette.card_bg, palette, min_ratio=4.5)
            )
            crown_sp = make_shape_sp(
                nxt + 3,
                f"{name_prefix}_crown_pill",
                px,
                py,
                pw,
                ph,
                prst="roundRect",
                corner_radius_in=0.135,
                solid_hex=palette.card_bg,
                solid_alpha=0.96 if is_dark else 0.99,
                border_hex=contrast_hex,
                border_pt=1.25,
                glow_hex=contrast_hex if is_dark else None,
                glow_rad_pt=5.5,
                glow_alpha=0.36,
            )
            attach_text_body(
                crown_sp,
                [pill_txt],
                font_family=font_family,
                font_pt=9.8,
                min_font_pt=8.2,
                bold=True,
                color_hex=p_fg,
                align="ctr",
                anchor="ctr",
                l_ins_in=0.06,
                r_ins_in=0.06,
                t_ins_in=0.01,
                b_ins_in=0.01,
                box_in=(pw, ph),
                leading=1.10,
                space_after_pt=0.0,
            )
            tree.extend([halo_sp, core_sp, stem_sp, crown_sp])
            nxt += 4
            return nxt

        p_i = max(1, p_i)

        ax0 = cat_xs[0] + min(0.14, cat_step * 0.05)
        ax1 = min(plot_x1 - 0.14, max(ax0 + 1.05, cat_xs[p_i] - max(0.18, cat_step * 0.18)))
        ay0 = min(plot_y_bot - 0.52, max(plot_y_top + 0.30, safe_ys[0] - 0.12))
        ay1 = max(plot_y_top + 0.05, min(ay0 - 0.22, safe_ys[p_i] - 0.14))

        mid_idx = max(0, min(len(vals) - 1, p_i // 2))
        is_concave_or_linear = False
        if len(vals) > p_i and p_i >= 2:
            lin_mid = (vals[0] + vals[p_i]) * 0.5
            is_concave_or_linear = vals[mid_idx] > lin_mid * 0.96

        c1x = ax0 + (ax1 - ax0) * 0.34
        c2x = ax0 + (ax1 - ax0) * 0.70
        if is_concave_or_linear:
            c1y = ay0 + (ay1 - ay0) * 0.36
            c2y = ay0 + (ay1 - ay0) * 0.78
        else:
            c1y = ay0 + (ay1 - ay0) * 0.16
            c2y = ay0 + (ay1 - ay0) * 0.50

        def _eval_by(t: float) -> float:
            u = 1.0 - t
            return (u ** 3) * ay0 + 3 * (u ** 2) * t * c1y + 3 * u * (t ** 2) * c2y + (t ** 3) * ay1

        # Guarantee zero collisions with ALL bars (0..p_i inclusive) & their data labels
        for _ in range(16):
            pushed = False
            for ci in range(p_i + 1):
                x_probe = min(ax1, cat_xs[ci] - (cat_step * 0.14 if has_leg and has_labels else 0.0))
                t_i = max(0.0, min(1.0, (x_probe - ax0) / max(1e-6, ax1 - ax0)))
                req_y = safe_ys[ci] - (0.12 if ci == 0 else 0.16)
                cur_y = _eval_by(t_i)
                if cur_y > req_y:
                    delta = cur_y - req_y
                    u = 1.0 - t_i
                    ay0 -= delta * (0.40 + 0.55 * (u ** 2))
                    c1y -= delta * (0.70 if t_i < 0.65 else 0.35)
                    c2y -= delta * (0.35 if t_i < 0.45 else 0.95)
                    if ci >= p_i - 1 and t_i > 0.60:
                        ay1 -= delta * 0.55
                    pushed = True
            if not pushed:
                break

        min_y_allowed = gf_y + (0.13 if has_leg else 0.04) * gf_h
        ay0 = max(min_y_allowed + 0.16, ay0)
        ay1 = max(min_y_allowed, min(ay0 - 0.18, ay1))
        c1y = max(min_y_allowed + 0.03, c1y)
        c2y = max(min_y_allowed, c2y)

        samp_ts = [i / 24.0 for i in range(25)]
        samp_xs = [
            ((1 - t) ** 3) * ax0 + 3 * ((1 - t) ** 2) * t * c1x + 3 * (1 - t) * (t ** 2) * c2x + (t ** 3) * ax1
            for t in samp_ts
        ]
        samp_ys = [_eval_by(t) for t in samp_ts]

        arr_x = round(max(gf_x + 0.12, min(samp_xs) - 0.32), 4)
        arr_r = round(min(gf_x + gf_w - 0.08, max(samp_xs) + 0.22), 4)
        arr_w = round(max(1.3, arr_r - arr_x), 3)
        sky_floor = gf_y + (0.11 * gf_h if has_leg else 0.02)
        arr_y = round(max(sky_floor, min(samp_ys) - 0.24), 4)
        max_arr_b = min(plot_y_bot - 0.36, max(samp_ys) + 0.20)
        arr_b = round(max(arr_y + 0.58, max_arr_b), 4)
        arr_h = round(max(0.58, arr_b - arr_y), 3)

        start_norm = ((ax0 - arr_x) / arr_w, (ay0 - arr_y) / arr_h)
        end_norm = ((ax1 - arr_x) / arr_w, (ay1 - arr_y) / arr_h)
        c1_norm = ((c1x - arr_x) / arr_w, (c1y - arr_y) / arr_h)
        c2_norm = ((c2x - arr_x) / arr_w, (c2y - arr_y) / arr_h)

        px_w = 960
        px_h = max(240, min(680, round(px_w * (arr_h / max(0.5, arr_w)))))
        arr_png = render_3d_trend_arrow_rgba(
            palette,
            direction="up",
            size=(px_w, px_h),
            start_norm=start_norm,
            end_norm=end_norm,
            c1_norm=c1_norm,
            c2_norm=c2_norm,
            accent_hex=contrast_hex,
        )
        inject_picture_box(
            tree,
            s_rels_root,
            media_store,
            nxt,
            f"{name_prefix}_trend_arrow",
            arr_png,
            arr_x,
            arr_y,
            arr_w,
            arr_h,
            prst="rect",
            corner_radius_in=None,
            preserve_rgba=True,
            media_prefix="charr",
        )
        nxt += 1

        pill_txt = str(trend_info.get("pill") or "")
        if pill_txt:
            res_f, _ = substitute_cjk_or_latin_font(font_family)
            mp = measure_text(pill_txt, res_f, 10.5, 3.0, 0.30, bold=True, margin_in=0.0, leading=1.15)
            pw = round(max(0.92, min(2.20, mp["max_width_pt"] / 72.0 + 0.34)), 3)
            ph = 0.29

            x_lo = max(cont_x + 0.08, plot_x0 + 0.08)
            x_hi = max(x_lo, min(cont_x + cont_w - 0.08, plot_x1 - 0.08) - pw)
            y_lo = plot_y_top + 0.04
            y_hi = max(y_lo, plot_y_bot - ph - 0.20)

            bar_boxes = [
                (cat_xs[i] - cat_step * 0.34, safe_ys[i] - 0.02, cat_xs[i] + cat_step * 0.34, plot_y_bot)
                for i in range(n_c)
            ]

            best_px, best_py = x_lo, y_lo
            for cand_t in (0.44, 0.36, 0.54, 0.28):
                u_c = 1.0 - cand_t
                cx_t = (u_c ** 3) * ax0 + 3 * (u_c ** 2) * cand_t * c1x + 3 * u_c * (cand_t ** 2) * c2x + (cand_t ** 3) * ax1
                cy_t = _eval_by(cand_t)
                cand_px = max(x_lo, min(x_hi, cx_t - pw * 0.55))
                cand_py = max(y_lo, min(y_hi, cy_t - ph - 0.22))
                c_box = (cand_px, cand_py, cand_px + pw, cand_py + ph)
                if not any(_boxes_overlap(c_box, bb) for bb in bar_boxes):
                    best_px, best_py = cand_px, cand_py
                    break
                best_px, best_py = cand_px, cand_py

            px = round(best_px, 4)
            py = round(best_py, 4)
            p_fg = (
                contrast_hex
                if wcag_contrast(contrast_hex, palette.card_bg) >= 4.2
                else ("FFFFFF" if is_dark else best_text_on(palette.card_bg, light_hex="FFFFFF", dark_hex=palette.primary))
            )
            pill_sp = make_shape_sp(
                nxt,
                f"{name_prefix}_trend_pill",
                px,
                py,
                pw,
                ph,
                prst="roundRect",
                corner_radius_in=0.145,
                solid_hex=palette.card_bg,
                solid_alpha=0.95 if is_dark else 0.98,
                border_hex=contrast_hex,
                border_pt=1.25,
                border_alpha=0.95,
                glow_hex=contrast_hex if is_dark else None,
                glow_rad_pt=5.5,
                glow_alpha=0.36,
            )
            attach_text_body(
                pill_sp,
                [pill_txt],
                font_family=font_family,
                font_pt=10.5,
                min_font_pt=8.5,
                bold=True,
                color_hex=p_fg,
                align="ctr",
                anchor="ctr",
                l_ins_in=0.06,
                r_ins_in=0.06,
                t_ins_in=0.01,
                b_ins_in=0.01,
                box_in=(pw, ph),
                leading=1.15,
                space_after_pt=0.0,
            )
            tree.append(pill_sp)
            nxt += 1

    elif trend_info["kind"] == "bar_spine" and gf_w >= 2.2 and gf_h >= 1.6:
        vals = [float(v) for v in trend_info["vals"]]
        n_cats = max(2, int(trend_info.get("n_cats", len(vals))))
        peak_idx = int(trend_info["peak_idx"])
        peak_val = float(trend_info["peak_val"])
        plot_top = gf_y + 0.115 * gf_h
        plot_bot = gf_y + 0.925 * gf_h

        # Place glowing ranking rail cleanly in left margin outside category labels
        spine_x = round(max(cont_x + 0.14, gf_x + 0.02), 4)
        spine_y = round(plot_top + 0.03 * gf_h, 4)
        spine_h = round(max(1.0, plot_bot - plot_top - 0.06 * gf_h), 3)
        spine_sp = make_shape_sp(
            nxt,
            f"{name_prefix}_bar_spine",
            spine_x,
            spine_y,
            0.055,
            spine_h,
            prst="roundRect",
            corner_radius_in=0.025,
            grad_stops=[
                (0, palette.highlight, 1.0),
                (50000, palette.accent, 0.95),
                (100000, palette.primary, 0.75),
            ],
            angle_deg=90.0,
            glow_hex=palette.accent if is_dark else None,
            glow_rad_pt=5.0,
            glow_alpha=0.40,
        )
        tree.append(spine_sp)
        nxt += 1

        pw, ph = 0.84, 0.27
        row_step = (plot_bot - plot_top) / n_cats
        peak_y = plot_top + (peak_idx + 0.5) * row_step
        x_lo = max(cont_x + 0.08, gf_x + 0.08)
        x_hi = max(x_lo, min(cont_x + cont_w, gf_x + gf_w) - pw - 0.08)

        plot_x0 = gf_x + min(gf_w * 0.24, 1.48)
        plot_x1 = gf_x + gf_w - 0.42
        # Sync with reserved 1.34x horizontal headroom on bar_3d so TOP 1 sits strictly right of the value label
        x_max_hr = _infer_nice_y_max(peak_val * 1.34)
        bar_end_x = plot_x0 + (peak_val / max(1e-9, x_max_hr)) * max(0.8, plot_x1 - plot_x0)
        val_end_x = bar_end_x + 0.48

        if gf_x + gf_w - val_end_x < pw + 0.06:
            return nxt
        px = round(max(x_lo, min(x_hi, val_end_x + 0.14)), 4)
        py = round(max(gf_y + 0.04, min(gf_y + gf_h - ph - 0.04, peak_y - ph * 0.5)), 4)

        # Delicate horizontal leader connector + terminal jewel dot linking #1 bar label to TOP 1 badge
        lead_x0 = round(val_end_x + 0.01, 4)
        lead_w = round(max(0.0, px - lead_x0 - 0.02), 4)
        if lead_w >= 0.08:
            lead_dot = make_shape_sp(
                nxt,
                f"{name_prefix}_top1_dot",
                round(lead_x0 - 0.032, 4),
                round(py + ph * 0.5 - 0.032, 4),
                0.064,
                0.064,
                prst="ellipse",
                solid_hex=contrast_hex,
            )
            lead_ln = make_shape_sp(
                nxt + 1,
                f"{name_prefix}_top1_leader",
                lead_x0,
                round(py + ph * 0.5 - 0.008, 4),
                lead_w,
                0.016,
                solid_hex=contrast_hex,
                solid_alpha=0.72,
            )
            tree.extend([lead_dot, lead_ln])
            nxt += 2

        top_sp = make_shape_sp(
            nxt,
            f"{name_prefix}_top1_pill",
            px,
            py,
            pw,
            ph,
            prst="roundRect",
            corner_radius_in=0.145,
            solid_hex=palette.card_bg,
            solid_alpha=0.95 if is_dark else 0.98,
            border_hex=contrast_hex,
            border_pt=1.25,
            glow_hex=contrast_hex if is_dark else None,
            glow_rad_pt=5.5,
            glow_alpha=0.40,
        )
        p_fg = (
            contrast_hex
            if wcag_contrast(contrast_hex, palette.card_bg) >= 4.2
            else ("FFFFFF" if is_dark else best_text_on(palette.card_bg, light_hex="FFFFFF", dark_hex=palette.primary))
        )
        attach_text_body(
            top_sp,
            ["TOP 1"],
            font_family=font_family,
            font_pt=10.5,
            min_font_pt=8.5,
            bold=True,
            color_hex=p_fg,
            align="ctr",
            anchor="ctr",
            l_ins_in=0.06,
            r_ins_in=0.06,
            t_ins_in=0.01,
            b_ins_in=0.01,
            box_in=(pw, ph),
            leading=1.15,
            space_after_pt=0.0,
        )
        tree.append(top_sp)
        nxt += 1

    return nxt


def _render_kpi_pedestal_column(
    tree: ET._Element,
    nxt: int,
    kpis: list[UnitSpec],
    x: float,
    y: float,
    w: float,
    h: float,
    palette: Palette,
    font: str,
    mode: str,
    s_rels_root: ET._Element | None,
    new_parts: dict[str, bytes] | None,
    *,
    prefix: str = "kpi",
) -> int:
    """Render a vertical stack of 3D Holographic KPI Pedestals (flagship_3d) or Academic Stat Pods."""
    is_dark = palette.is_dark_stage
    metric_font = preferred_display_font(mode, "metric")
    k_gap = 0.16
    raw_kh = (h - k_gap * max(0, len(kpis) - 1)) / len(kpis)
    kh = min(1.62, raw_kh)
    total_kh = kh * len(kpis) + k_gap * max(0, len(kpis) - 1)
    start_y = y + max(0.0, (h - total_kh) * 0.5)
    has_media = (s_rels_root is not None and new_parts is not None)

    for idx, u in enumerate(kpis):
        ky = start_y + idx * (kh + k_gap)
        val_txt = u.metric or u.badge or u.title

        if is_dark and has_media and s_rels_root is not None and new_parts is not None:
            card = make_shape_sp(
                nxt, f"{prefix}_pod_{idx}", x, ky, w, kh,
                prst="roundRect", corner_radius_in=0.12,
                solid_hex=palette.card_bg, solid_alpha=0.90,
                border_hex=palette.accent if idx == 0 else palette.card_border, border_pt=1.0, border_alpha=0.75,
            )
            tree.append(card)
            nxt += 1
            flare = render_hud_edge_flare_rgba(palette, size=(480, 32))
            inject_picture_box(
                tree, s_rels_root, new_parts, nxt, f"{prefix}_flr_{idx}", flare,
                x + 0.30, ky - 0.045, w - 0.60, 0.09,
                prst="rect", corner_radius_in=None, preserve_rgba=True, media_prefix="kflr",
            )
            nxt += 1

            # Right 3D Holographic Crystal Pedestal + Metallic Big Number, Left Label & Desc
            split_ped = (w >= 3.25)
            ped_w = min(1.82, w * 0.50) if split_ped else min(w - 0.36, 1.80)
            ped_h = min(0.76, kh * 0.48)
            ped_png = render_holographic_pedestal_rgba(palette, size=(480, 220), tiers=3)

            if split_ped:
                px = x + w - ped_w - 0.12
                py = ky + kh - ped_h - 0.08
                inject_picture_box(
                    tree, s_rels_root, new_parts, nxt, f"{prefix}_ped_{idx}", ped_png,
                    px, py, ped_w, ped_h, prst="rect", corner_radius_in=None, preserve_rgba=True, media_prefix="kped",
                )
                v_w = ped_w + 0.16
                v_x = x + w - v_w - 0.06
                v_pt = 20.5 if len(val_txt) >= 8 else 23.5
                v_sp = make_shape_sp(nxt + 1, f"{prefix}_val_{idx}", v_x, max(ky + 0.06, py - 0.54), v_w, 0.56)
                attach_text_body(
                    v_sp, [val_txt], font_family=metric_font, font_pt=v_pt, min_font_pt=13.0, bold=True,
                    color_hex=palette.highlight,
                    grad_text_stops=[(0, "FFFFFF", 1.0), (55000, palette.accent, 1.0), (100000, palette.highlight, 1.0)],
                    text_shadow=True, align="ctr", anchor="ctr", l_ins_in=0.0, r_ins_in=0.0,
                    box_in=(v_w, 0.56),
                )
                lw = max(1.10, v_x - x - 0.20)
                l_sp = make_shape_sp(nxt + 2, f"{prefix}_lbl_{idx}", x + 0.16, ky + 0.12, lw, kh - 0.24)
                lbl_lines = [u.title] + ([u.body] if (u.body and u.body != val_txt) else [])
                attach_text_body(
                    l_sp, lbl_lines, font_family=font, font_pt=11.5, min_font_pt=9.0, bold=False,
                    color_hex=palette.text_main, highlight_hex=palette.accent,
                    anchor="ctr", l_ins_in=0.02, r_ins_in=0.02, box_in=(lw, kh - 0.24),
                )
                tree.extend([v_sp, l_sp])
                nxt += 3
            else:
                px = x + (w - ped_w) * 0.5
                py = ky + kh - ped_h - 0.08
                inject_picture_box(
                    tree, s_rels_root, new_parts, nxt, f"{prefix}_ped_{idx}", ped_png,
                    px, py, ped_w, ped_h, prst="rect", corner_radius_in=None, preserve_rgba=True, media_prefix="kped",
                )
                t_sp = make_shape_sp(nxt + 1, f"{prefix}_t_{idx}", x + 0.12, ky + 0.08, w - 0.24, 0.34)
                attach_text_body(
                    t_sp, [u.title], font_family=font, font_pt=11.5, min_font_pt=9.0, bold=True,
                    color_hex="FFFFFF", align="ctr", anchor="ctr", box_in=(w - 0.24, 0.34),
                )
                v_sp = make_shape_sp(nxt + 2, f"{prefix}_val_{idx}", x + 0.10, ky + 0.40, w - 0.20, max(0.42, py - ky - 0.38))
                attach_text_body(
                    v_sp, [val_txt], font_family=metric_font, font_pt=24.0, min_font_pt=15.0, bold=True,
                    color_hex=palette.highlight,
                    grad_text_stops=[(0, "FFFFFF", 1.0), (55000, palette.accent, 1.0), (100000, palette.highlight, 1.0)],
                    text_shadow=True, align="ctr", anchor="ctr", box_in=(w - 0.20, max(0.42, py - ky - 0.38)),
                )
                tree.extend([t_sp, v_sp])
                nxt += 3
        else:
            k_clr = palette.accent if idx % 2 == 1 else palette.primary
            card = make_shape_sp(
                nxt, f"{prefix}_card_{idx}", x, ky, w, kh,
                prst="roundRect", corner_radius_in=0.12,
                solid_hex=palette.card_bg, solid_alpha=0.98, border_hex=palette.card_border, border_pt=0.95,
                shadow=not is_dark, shadow_alpha=0.12,
            )
            bar = make_shape_sp(nxt + 1, f"{prefix}_bar_{idx}", x, ky + 0.14, 0.07, kh - 0.28, solid_hex=k_clr)
            v_sp = make_shape_sp(nxt + 2, f"{prefix}_val_{idx}", x + 0.18, ky + 0.10, w - 0.28, 0.52)
            attach_text_body(
                v_sp, [val_txt], font_family=metric_font, font_pt=23.0, min_font_pt=15.0, bold=True,
                color_hex=palette.accent if is_dark else palette.primary, anchor="ctr",
                box_in=(w - 0.28, 0.52),
            )
            l_sp = make_shape_sp(nxt + 3, f"{prefix}_lbl_{idx}", x + 0.18, ky + 0.62, w - 0.28, max(0.38, kh - 0.70))
            lbl_lines = [u.title] + ([u.body] if (u.body and u.body != val_txt) else [])
            attach_text_body(
                l_sp, lbl_lines, font_family=font, font_pt=11.0, min_font_pt=9.0,
                color_hex=palette.text_muted, highlight_hex=palette.accent if is_dark else palette.primary,
                anchor="t", box_in=(w - 0.28, max(0.38, kh - 0.70)),
            )
            tree.extend([card, bar, v_sp, l_sp])
            nxt += 4
    return nxt


def build_data_chart_slide(
    tree: ET._Element,
    slide_rels_root: ET._Element,
    ct_root: ET._Element,
    new_parts: dict[str, bytes],
    chart_counter: int,
    spec: SlideSpec,
    brief: OpenPPTBrief,
    palette: Palette,
    viewport_in: tuple[float, float, float, float],
    *,
    start_id: int = 40,
) -> tuple[int, dict]:
    """Mount native gradient-bar <c:chart>+.xlsx beside 3D Holographic KPI Pedestals or Academic Pods."""
    nxt, vp = add_takeaway_banner(tree, start_id, spec.takeaway, viewport_in, palette, brief.font_family)
    vx, vy, vw, vh = vp
    font = brief.font_family
    is_dark = palette.is_dark_stage

    has_kpis = bool(spec.units)
    kpi_w = 3.65 if has_kpis else 0.0
    gap = 0.26 if has_kpis else 0.0
    # In 3D flagship: place Chart left & 3D KPI Pedestals right (matching champ_petro/slide_002); in scientific: KPI left, Chart right
    if is_dark:
        chart_x = vx
        chart_w = vw - kpi_w - gap
        kpi_x = vx + chart_w + gap
    else:
        kpi_x = vx
        chart_x = vx + kpi_w + gap
        chart_w = vw - kpi_w - gap

    if has_kpis:
        nxt = _render_kpi_pedestal_column(
            tree, nxt, spec.units[:3], kpi_x, vy, kpi_w, vh, palette, font, brief.mode,
            slide_rels_root, new_parts, prefix="chart_kpi",
        )

    chart_frame = make_shape_sp(
        nxt, "chart_backdrop", chart_x, vy, chart_w, vh,
        prst="roundRect", corner_radius_in=0.14,
        solid_hex=palette.card_bg, solid_alpha=0.90 if is_dark else 0.98,
        border_hex=palette.accent if is_dark else palette.card_border, border_pt=1.05, border_alpha=0.65 if is_dark else 0.95,
        shadow=not is_dark, shadow_alpha=0.12,
    )
    tree.append(chart_frame)
    nxt += 1

    chart_issues = validate_chart_data(spec.chart)
    if chart_issues:
        err_lines = ["[缺失图表数据]"] + [item["detail"] for item in chart_issues[:4]]
        diag_sp = make_shape_sp(nxt, "chart_missing_diag", chart_x + 0.32, vy + 0.32, chart_w - 0.64, vh - 0.64)
        attach_text_body(
            diag_sp,
            err_lines,
            font_family=font,
            font_pt=13.5,
            min_font_pt=10.5,
            bold=True,
            color_hex=palette.highlight if is_dark else palette.primary,
            align="ctr",
            anchor="ctr",
            box_in=(chart_w - 0.64, vh - 0.64),
        )
        tree.append(diag_sp)
        nxt += 1
        return nxt, {"strategy": "missing_chart_data", "unplaced": chart_issues}

    assert spec.chart is not None
    chart_spec = spec.chart
    eff_ct = resolve_chart_type(chart_spec, palette)
    is_3d_visual = bool(is_dark and eff_ct in _VIEW3D_PRESETS)

    if is_3d_visual:
        flare = render_hud_edge_flare_rgba(palette, size=(640, 36))
        inject_picture_box(
            tree, slide_rels_root, new_parts, nxt, "chart_flare", flare,
            chart_x + 0.6, vy - 0.05, min(4.8, chart_w - 1.2), 0.11,
            prst="rect", corner_radius_in=None, preserve_rgba=True, media_prefix="chflr",
        )
        nxt += 1

    callout_txt = resolve_peak_callout(
        chart_spec.peak_callout,
        chart_spec.categories,
        chart_spec.series,
        chart_spec.unit,
    )
    trend_info = analyze_chart_trend(
        eff_ct,
        chart_spec.categories,
        chart_spec.series,
        unit=chart_spec.unit,
        show_trend_arrow=chart_spec.show_trend_arrow if (is_3d_visual or chart_spec.overlay_style not in ("auto", "none")) else False,
        overlay_style=chart_spec.overlay_style,
        is_dark=is_dark,
    )

    # Header Strip (vy + 0.08, h = 0.50): 3D HUD header on dark 3D charts; clean flat rule header on 2D/light stages
    hdr_x = round(chart_x + 0.16, 4)
    hdr_y = round(vy + 0.08, 4)
    hdr_w = round(chart_w - 0.32, 4)
    hdr_h = 0.50
    if is_3d_visual:
        hdr_png = render_hud_chart_header_rgba(palette, size=(1200, 84))
        inject_picture_box(
            tree, slide_rels_root, new_parts, nxt, "chart_hud_header", hdr_png,
            hdr_x, hdr_y, hdr_w, hdr_h,
            prst="rect", corner_radius_in=None, preserve_rgba=True, media_prefix="chhdr",
        )
        nxt += 1
    else:
        hdr_bar = make_shape_sp(
            nxt, "chart_pub_header_rule", hdr_x, hdr_y + hdr_h - 0.02, hdr_w, 0.02,
            solid_hex=palette.card_border,
        )
        hdr_key = make_shape_sp(
            nxt + 1, "chart_pub_header_accent", hdr_x, hdr_y + 0.09, 0.06, hdr_h - 0.18,
            prst="roundRect", corner_radius_in=0.03, solid_hex=palette.primary if not is_dark else palette.accent,
        )
        tree.extend([hdr_bar, hdr_key])
        nxt += 2

    resolved_f, _ = substitute_cjk_or_latin_font(font)
    right_cursor = hdr_x + hdr_w - 0.12
    if callout_txt:
        m = measure_text(callout_txt, resolved_f, 10.5, 4.2, 0.31, bold=True, margin_in=0.0, leading=1.15)
        badge_w = round(max(1.18, min(min(3.6, hdr_w * 0.40), m["max_width_pt"] / 72.0 + 0.34)), 3)
        badge_h = 0.31
        badge_x = round(right_cursor - badge_w, 4)
        badge_y = round(hdr_y + (hdr_h - badge_h) * 0.5, 4)
        badge_fg = (
            palette.highlight
            if (is_3d_visual and wcag_contrast(palette.highlight, palette.card_bg) >= 4.5)
            else harmonious_text_color_on(palette.card_bg, palette, min_ratio=4.5)
        )
        badge_sp = make_shape_sp(
            nxt, "chart_peak_callout", badge_x, badge_y, badge_w, badge_h,
            prst="roundRect", corner_radius_in=0.16,
            solid_hex=palette.card_bg, solid_alpha=0.95 if is_dark else 0.98,
            border_hex=palette.highlight, border_pt=1.25 if is_3d_visual else 1.0, border_alpha=0.95,
            glow_hex=palette.highlight if is_3d_visual else None, glow_rad_pt=6.0, glow_alpha=0.35,
        )
        attach_text_body(
            badge_sp, [callout_txt], font_family=font, font_pt=10.5, min_font_pt=8.5, bold=True,
            color_hex=badge_fg, align="ctr", anchor="ctr",
            l_ins_in=0.08, r_ins_in=0.08, t_ins_in=0.02, b_ins_in=0.02,
            box_in=(badge_w, badge_h), leading=1.15, space_after_pt=0.0,
        )
        tree.append(badge_sp)
        nxt += 1
        right_cursor = badge_x - 0.10

    delta_txt = str((trend_info or {}).get("delta_txt") or "").strip()
    if delta_txt and (right_cursor - hdr_x) >= 4.20:
        md = measure_text(delta_txt, resolved_f, 10.0, 2.2, 0.29, bold=True, margin_in=0.0, leading=1.15)
        dw = round(max(0.76, min(1.65, md["max_width_pt"] / 72.0 + 0.28)), 3)
        dh = 0.29
        dx = round(right_cursor - dw, 4)
        dy = round(hdr_y + (hdr_h - dh) * 0.5, 4)
        d_fg = (
            palette.accent
            if (is_3d_visual and wcag_contrast(palette.accent, palette.card_bg) >= 4.5)
            else harmonious_text_color_on(palette.card_bg, palette, min_ratio=4.5)
        )
        d_sp = make_shape_sp(
            nxt, "chart_growth_delta", dx, dy, dw, dh,
            prst="roundRect", corner_radius_in=0.145,
            solid_hex=palette.card_bg, solid_alpha=0.92 if is_dark else 0.98,
            border_hex=palette.accent, border_pt=1.05, border_alpha=0.90,
        )
        attach_text_body(
            d_sp, [delta_txt], font_family=font, font_pt=10.0, min_font_pt=8.5, bold=True,
            color_hex=d_fg, align="ctr", anchor="ctr",
            l_ins_in=0.06, r_ins_in=0.06, t_ins_in=0.01, b_ins_in=0.01,
            box_in=(dw, dh), leading=1.15, space_after_pt=0.0,
        )
        tree.append(d_sp)
        nxt += 1
        right_cursor = dx - 0.12

    title_raw = _scrub_dots((chart_spec.title or "").strip())
    unit_raw = _scrub_dots((chart_spec.unit or "").strip())
    hdr_title = title_raw or _scrub_dots((spec.title or "核心数据趋势").strip())
    if unit_raw and f"({unit_raw.lower()})" not in hdr_title.lower() and unit_raw.lower() not in hdr_title.lower():
        hdr_title = f"{hdr_title} ({unit_raw})"
    title_x = round(hdr_x + 0.18, 4)
    title_w = round(max(1.2, right_cursor - title_x - 0.08), 4)
    title_sp = make_shape_sp(nxt, "chart_hud_title", title_x, hdr_y + 0.04, title_w, hdr_h - 0.08)
    attach_text_body(
        title_sp, [hdr_title], font_family=font, font_pt=14.0, min_font_pt=10.0, bold=True,
        color_hex="FFFFFF" if is_dark else clamp_hex(palette.primary),
        highlight_hex=palette.accent if is_3d_visual else None,
        align="l", anchor="ctr", l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.0, b_ins_in=0.0,
        box_in=(title_w, hdr_h - 0.08), leading=1.12, space_after_pt=0.0,
    )
    tree.append(title_sp)
    nxt += 1

    gf_x = round(chart_x + 0.20, 4)
    gf_y = round(vy + 0.66, 4)
    gf_w = round(chart_w - 0.40, 4)
    gf_h = round(max(2.2, vh - (1.02 if eff_ct == "bar_3d" else 0.80)), 4)

    chart_part = f"ppt/charts/chart{chart_counter}.xml"
    chart_rels_part = f"ppt/charts/_rels/chart{chart_counter}.xml.rels"
    xlsx_part = f"ppt/embeddings/Microsoft_Excel_Worksheet{chart_counter}.xlsx"

    chart_xml_bytes, xlsx_bytes = build_standalone_chart_parts(
        chart_spec, palette, font, "rId1", include_internal_title=False,
    )
    new_parts[xlsx_part] = xlsx_bytes
    ch_rels = ET.Element(REL + "Relationships", nsmap={None: NS["rel"]})
    ET.SubElement(
        ch_rels, REL + "Relationship", Id="rId1",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
        Target=f"../embeddings/Microsoft_Excel_Worksheet{chart_counter}.xlsx",
    )
    new_parts[chart_rels_part] = xml_bytes(ch_rels)
    new_parts[chart_part] = chart_xml_bytes

    CT = "{" + NS["ct"] + "}"
    existing_ovr = {e.get("PartName") for e in ct_root if local(e) == "Override"}
    if "/" + chart_part not in existing_ovr:
        ET.SubElement(ct_root, CT + "Override", PartName="/" + chart_part,
                      ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml")

    existing_rids = {e.get("Id") for e in slide_rels_root}
    ch_rid = f"rIdChart{chart_counter}"
    while ch_rid in existing_rids:
        ch_rid += "x"
    ET.SubElement(
        slide_rels_root, REL + "Relationship", Id=ch_rid,
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
        Target=f"../charts/chart{chart_counter}.xml",
    )

    gf = ET.SubElement(tree, P + "graphicFrame")
    nv = ET.SubElement(gf, P + "nvGraphicFramePr")
    ET.SubElement(nv, P + "cNvPr", id=str(nxt), name=f"openppt_chart_{chart_counter}")
    ET.SubElement(nv, P + "cNvGraphicFramePr")
    ET.SubElement(nv, P + "nvPr")
    xf = ET.SubElement(gf, P + "xfrm")
    ET.SubElement(xf, A + "off", x=str(round(gf_x * EMU)), y=str(round(gf_y * EMU)))
    ET.SubElement(xf, A + "ext", cx=str(round(gf_w * EMU)), cy=str(round(gf_h * EMU)))
    gr = ET.SubElement(gf, A + "graphic")
    gd = ET.SubElement(gr, A + "graphicData", uri="http://schemas.openxmlformats.org/drawingml/2006/chart")
    ET.SubElement(gd, C + "chart", **{R + "id": ch_rid})
    nxt += 1

    nxt = mount_chart_visual_overlays(
        tree,
        slide_rels_root,
        new_parts,
        nxt,
        palette,
        font,
        chart_type=eff_ct,
        chart_frame_el=gf,
        gf_box_in=(gf_x, gf_y, gf_w, gf_h),
        container_box_in=(chart_x, vy, chart_w, vh),
        show_pedestal=bool(is_3d_visual and chart_spec.show_pedestal),
        trend_info=trend_info,
        name_prefix="chart",
        chart_spec=chart_spec,
        has_internal_title=False,
    )

    return nxt, {"strategy": "native_chart_xlsx", "chart_part": chart_part, "xlsx_part": xlsx_part}


def _set_cell_borders(
    tc_pr: ET._Element, *,
    top_hex: str | None = None, top_pt: float = 1.0,
    bot_hex: str | None = None, bot_pt: float = 1.0,
    lr_hex: str | None = None, lr_pt: float = 0.5,
) -> None:
    for side, hx, pt in (("lnL", lr_hex, lr_pt), ("lnR", lr_hex, lr_pt), ("lnT", top_hex, top_pt), ("lnB", bot_hex, bot_pt)):
        ln = ET.SubElement(tc_pr, A + side, w=str(round(pt * 12700)), cap="flat", cmpd="sng", algn="ctr")
        if hx:
            ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=clamp_hex(hx))
        else:
            ET.SubElement(ln, A + "noFill")


def build_comparison_table_slide(
    tree: ET._Element,
    spec: SlideSpec,
    brief: OpenPPTBrief,
    palette: Palette,
    viewport_in: tuple[float, float, float, float],
    *,
    start_id: int = 40,
    s_rels_root: ET._Element | None = None,
    new_parts: dict[str, bytes] | None = None,
) -> tuple[int, dict]:
    """Compile Table + Right-Side 3D Holographic KPI Pedestals (flagship_3d) or 3-Line Academic Table."""
    nxt, vp = add_takeaway_banner(tree, start_id, spec.takeaway, viewport_in, palette, brief.font_family)
    vx, vy, vw, vh = vp
    font = brief.font_family
    is_dark = palette.is_dark_stage

    tbl_spec = spec.table or TableSpec(
        style="auto",
        headers=["维度", "传统基线", "本文方案"],
        rows=[["精度", "78%", "94.6%"], ["能耗", "100%", "-45%"]],
        highlight_col=2,
    )
    t_style = tbl_spec.style
    if t_style == "auto":
        t_style = "three_line" if brief.mode == "scientific" else "matrix"

    side_kpis: list[UnitSpec] = list(spec.units[:3])
    if not side_kpis and is_dark and tbl_spec.highlight_col is not None and tbl_spec.rows:
        hi_c = tbl_spec.highlight_col
        derived: list[UnitSpec] = []
        for r in tbl_spec.rows[:4]:
            if 0 < hi_c < len(r):
                val_s = str(r[hi_c]).strip()
                lbl_s = str(r[0]).strip()
                if len(val_s) <= 12:
                    derived.append(UnitSpec(metric=val_s, title=lbl_s[:10]))
        side_kpis = derived[:3]

    if side_kpis:
        side_w = 2.65
        tbl_w = vw - side_w - 0.28
        nxt = _render_kpi_pedestal_column(
            tree, nxt, side_kpis, vx + tbl_w + 0.28, vy, side_w, vh, palette, font, brief.mode,
            s_rels_root, new_parts, prefix="tbl_kpi",
        )
        vw = tbl_w

    all_rows = [tbl_spec.headers] + tbl_spec.rows if tbl_spec.headers else tbl_spec.rows
    if not all_rows:
        return nxt, {"strategy": "empty_table"}
    n_rows = len(all_rows)
    n_cols = max(len(r) for r in all_rows)

    if t_style == "matrix":
        frame = make_shape_sp(
            nxt, "tbl_frame", vx, vy, vw, vh, prst="roundRect", corner_radius_in=0.14,
            solid_hex=palette.card_bg, solid_alpha=0.82 if is_dark else 0.98,
            border_hex=palette.accent if is_dark else palette.card_border, border_pt=1.05,
            shadow=not is_dark,
        )
        tree.append(frame)
        nxt += 1
        if is_dark and s_rels_root is not None and new_parts is not None:
            flare = render_hud_edge_flare_rgba(palette, size=(640, 36))
            inject_picture_box(
                tree, s_rels_root, new_parts, nxt, "tbl_flare", flare,
                vx + 0.6, vy - 0.05, min(4.8, vw - 1.2), 0.11,
                prst="rect", corner_radius_in=None, preserve_rgba=True, media_prefix="tflr",
            )
            nxt += 1
        tx, ty, tw, th = vx + 0.18, vy + 0.18, vw - 0.36, vh - 0.36
    else:
        cap_space = 0.34 if tbl_spec.caption else 0.0
        if cap_space > 0:
            cap_sp = make_shape_sp(nxt, "tbl_caption", vx, vy, vw, cap_space)
            attach_text_body(
                cap_sp, [tbl_spec.caption], font_family=font, font_pt=11.5, min_font_pt=9.5, bold=True,
                color_hex=palette.primary, align="ctr", anchor="ctr", box_in=(vw, cap_space),
            )
            tree.append(cap_sp)
            nxt += 1
        tx, ty, tw, th = vx + 0.06, vy + cap_space + 0.06, vw - 0.12, vh - cap_space - 0.12

    gf = ET.SubElement(tree, P + "graphicFrame")
    nv = ET.SubElement(gf, P + "nvGraphicFramePr")
    ET.SubElement(nv, P + "cNvPr", id=str(nxt), name="openppt_table")
    ET.SubElement(nv, P + "cNvGraphicFramePr")
    ET.SubElement(nv, P + "nvPr")
    xf = ET.SubElement(gf, P + "xfrm")
    ET.SubElement(xf, A + "off", x=str(round(tx * EMU)), y=str(round(ty * EMU)))
    ET.SubElement(xf, A + "ext", cx=str(round(tw * EMU)), cy=str(round(th * EMU)))
    gr = ET.SubElement(gf, A + "graphic")
    gd = ET.SubElement(gr, A + "graphicData", uri="http://schemas.openxmlformats.org/drawingml/2006/table")
    tbl = ET.SubElement(gd, A + "tbl")
    ET.SubElement(tbl, A + "tblPr", firstRow="1", bandRow="1")
    grid = ET.SubElement(tbl, A + "tblGrid")

    first_col_w = min(tw * 0.27, max(tw / n_cols, 1.85))
    other_w = (tw - first_col_w) / max(1, n_cols - 1) if n_cols > 1 else tw
    for ci in range(n_cols):
        ET.SubElement(grid, A + "gridCol", w=str(round((first_col_w if ci == 0 else other_w) * EMU)))

    row_h_emu = round((th / max(1, n_rows)) * EMU)
    hi_col = tbl_spec.highlight_col
    hi_row = tbl_spec.highlight_row
    rule_clr = palette.primary if not is_dark else palette.accent

    for ri, row in enumerate(all_rows):
        tr = ET.SubElement(tbl, A + "tr", h=str(row_h_emu))
        is_hdr = (ri == 0)
        is_last = (ri == n_rows - 1)
        is_hi_row = (hi_row is not None and ri == hi_row)
        for ci in range(n_cols):
            cell_txt = str(row[ci]) if ci < len(row) else ""
            is_hi_col = (hi_col is not None and ci == hi_col)
            tc = ET.SubElement(tr, A + "tc")
            tx_body = ET.SubElement(tc, A + "txBody")
            ET.SubElement(tx_body, A + "bodyPr", wrap="square", lIns="76200", rIns="76200", tIns="38100", bIns="38100", anchor="ctr")
            ET.SubElement(tx_body, A + "lstStyle")
            p = ET.SubElement(tx_body, A + "p")
            ET.SubElement(p, A + "pPr", algn="l" if ci == 0 else "ctr", eaLnBrk="1", hangingPunct="1")

            if t_style == "three_line":
                bg_hex = (
                    mix_hex(palette.stage_bg, palette.primary, 0.10) if is_hdr
                    else (mix_hex(palette.card_bg, palette.accent, 0.12) if (is_hi_row or is_hi_col) else palette.card_bg)
                )
                fg_hex = palette.primary if is_hdr else (palette.primary if (is_hi_row or is_hi_col) else palette.text_main)
                bold_cell = is_hdr or ci == 0 or is_hi_row or is_hi_col
            else:
                if is_hdr:
                    bg_hex = palette.accent if (is_hi_col and is_dark) else palette.primary
                    fg_hex = best_text_on(bg_hex, light_hex="FFFFFF", dark_hex=palette.dark)
                elif is_hi_col or is_hi_row:
                    bg_hex = mix_hex(palette.card_bg, palette.accent if is_dark else palette.primary, 0.22)
                    fg_hex = palette.accent if is_dark else palette.primary
                else:
                    bg_hex = palette.stage_bg_alt if ri % 2 == 0 else palette.card_bg
                    fg_hex = palette.text_main
                bold_cell = is_hdr or ci == 0 or is_hi_col or is_hi_row

            r = ET.SubElement(p, A + "r")
            rpr = ET.SubElement(r, A + "rPr", lang="zh-CN", sz="1200" if is_hdr else "1100", b="1" if bold_cell else "0")
            ET.SubElement(ET.SubElement(rpr, A + "solidFill"), A + "srgbClr", val=clamp_hex(fg_hex))
            ET.SubElement(rpr, A + "latin", typeface=font)
            ET.SubElement(rpr, A + "ea", typeface=font)
            ET.SubElement(r, A + "t").text = cell_txt

            tc_pr = ET.SubElement(tc, A + "tcPr", marL="76200", marR="76200", marT="38100", marB="38100", anchor="ctr")
            if t_style == "three_line":
                _set_cell_borders(
                    tc_pr,
                    top_hex=rule_clr if is_hdr else None, top_pt=1.75 if is_hdr else 0.5,
                    bot_hex=rule_clr if (is_hdr or is_last) else palette.card_border,
                    bot_pt=1.75 if is_last else (1.0 if is_hdr else 0.4),
                    lr_hex=None,
                )
            else:
                _set_cell_borders(
                    tc_pr,
                    top_hex=palette.card_border, top_pt=0.6,
                    bot_hex=palette.card_border, bot_pt=0.6,
                    lr_hex=palette.card_border, lr_pt=0.5,
                )
            ET.SubElement(ET.SubElement(tc_pr, A + "solidFill"), A + "srgbClr", val=clamp_hex(bg_hex))

    nxt += 1
    return nxt, {"strategy": f"native_table_{t_style}", "rows": n_rows, "cols": n_cols, "kpis": len(side_kpis)}


def mount_vector_chart_card(
    tree: ET._Element,
    slide_rels_root: ET._Element,
    ct_root: ET._Element,
    new_parts: dict[str, bytes],
    chart_counter: int,
    chart_spec: ChartSpec | dict[str, Any],
    palette: Palette,
    box_in: tuple[float, float, float, float],
    *,
    font_family: str = "HarmonyOS Sans SC",
    skin: str = "auto",
    subtitle: str = "",
    tag_badge: str = "",
    start_id: int = 100,
) -> int:
    """Mount a self-contained pure-vector DrawingML chart card + native <c:chart> + .xlsx at `box_in`."""
    c_obj = ChartSpec.model_validate(chart_spec) if isinstance(chart_spec, dict) else chart_spec
    eff_ct = resolve_chart_type(c_obj, palette)
    cx, cy, cw, ch = box_in
    is_dark = palette.is_dark_stage
    eff_skin = skin
    if eff_skin == "auto":
        eff_skin = "flagship_dark" if is_dark else ("scientific_pub" if palette.mode == "scientific" else "saas_light")

    nxt = start_id
    # 1. Outer Vector Card Shell
    if eff_skin == "flagship_dark":
        shell = make_shape_sp(
            nxt,
            f"vchart_shell_{chart_counter}",
            cx,
            cy,
            cw,
            ch,
            prst="roundRect",
            corner_radius_in=0.12,
            solid_hex=palette.card_bg,
            solid_alpha=0.92,
            border_hex=palette.accent,
            border_pt=1.0,
            border_alpha=0.58,
        )
        top_beam = make_shape_sp(
            nxt + 1,
            f"vchart_beam_{chart_counter}",
            round(cx + cw * 0.16, 4),
            round(cy + 0.005, 4),
            round(cw * 0.68, 4),
            0.032,
            prst="roundRect",
            corner_radius_in=0.016,
            grad_stops=[
                (0, palette.primary, 0.15),
                (50000, palette.accent, 0.95),
                (100000, palette.primary, 0.15),
            ],
            angle_deg=0.0,
        )
        tree.extend([shell, top_beam])
        nxt += 2
    elif eff_skin == "scientific_pub":
        shell = make_shape_sp(
            nxt,
            f"vchart_shell_{chart_counter}",
            cx,
            cy,
            cw,
            ch,
            prst="rect",
            solid_hex="FFFFFF",
            solid_alpha=1.0,
            border_hex="CBD5E1",
            border_pt=0.85,
        )
        top_rule = make_shape_sp(
            nxt + 1,
            f"vchart_rule_{chart_counter}",
            cx,
            cy,
            cw,
            0.04,
            solid_hex=palette.primary,
        )
        tree.extend([shell, top_rule])
        nxt += 2
    else:
        # saas_light
        shell = make_shape_sp(
            nxt,
            f"vchart_shell_{chart_counter}",
            cx,
            cy,
            cw,
            ch,
            prst="roundRect",
            corner_radius_in=0.11,
            solid_hex="FFFFFF",
            solid_alpha=1.0,
            border_hex="E2E8F0",
            border_pt=0.95,
            shadow=True,
            shadow_alpha=0.09,
        )
        tree.append(shell)
        nxt += 1

    # 2. Vector Header Bar (Accent Key + Title + Right Badge/Callout Pill)
    hdr_x = round(cx + 0.16, 4)
    hdr_y = round(cy + 0.10, 4)
    hdr_w = round(cw - 0.32, 4)
    hdr_h = 0.42 if subtitle else 0.36

    key_bar = make_shape_sp(
        nxt,
        f"vchart_key_{chart_counter}",
        hdr_x,
        round(hdr_y + 0.05, 4),
        0.055,
        round(hdr_h - 0.10, 4),
        prst="roundRect",
        corner_radius_in=0.028,
        solid_hex=palette.accent if is_dark else palette.primary,
    )
    div_rule = make_shape_sp(
        nxt + 1,
        f"vchart_div_{chart_counter}",
        hdr_x,
        round(hdr_y + hdr_h + 0.03, 4),
        hdr_w,
        0.014,
        solid_hex=mix_hex(palette.card_border, palette.card_bg, 0.35),
    )
    tree.extend([key_bar, div_rule])
    nxt += 2

    pill_txt = _scrub_dots(tag_badge.strip()) if tag_badge else resolve_peak_callout(
        c_obj.peak_callout, c_obj.categories, c_obj.series, c_obj.unit
    )
    if not pill_txt and c_obj.unit:
        u_clean = _scrub_dots(c_obj.unit.strip())
        sec_clean = _scrub_dots(c_obj.secondary_unit.strip())
        pill_txt = f"单位: {u_clean} / {sec_clean}" if sec_clean else f"单位: {u_clean}"

    right_x = hdr_x + hdr_w
    if pill_txt:
        res_f, _ = substitute_cjk_or_latin_font(font_family)
        mp = measure_text(pill_txt, res_f, 8.5, 2.4, 0.24, bold=True, margin_in=0.0, leading=1.1)
        pw = round(max(0.74, min(hdr_w * 0.38, mp["max_width_pt"] / 72.0 + 0.24)), 3)
        ph = 0.24
        px = round(right_x - pw, 4)
        py = round(hdr_y + (hdr_h - ph) * 0.5, 4)
        pill_bg = mix_hex(palette.card_bg, palette.accent if is_dark else palette.primary, 0.16 if is_dark else 0.09)
        pill_fg = clamp_hex(palette.accent if is_dark else palette.primary)
        if wcag_contrast(pill_fg, pill_bg) < 4.2:
            pill_fg = harmonious_text_color_on(pill_bg, palette, min_ratio=4.5)
        pill_sp = make_shape_sp(
            nxt,
            f"vchart_pill_{chart_counter}",
            px,
            py,
            pw,
            ph,
            prst="roundRect",
            corner_radius_in=0.12,
            solid_hex=pill_bg,
            solid_alpha=0.96,
            border_hex=palette.accent if is_dark else mix_hex(palette.primary, "FFFFFF", 0.45),
            border_pt=0.85,
        )
        attach_text_body(
            pill_sp,
            [pill_txt],
            font_family=font_family,
            font_pt=8.5,
            min_font_pt=7.5,
            bold=True,
            color_hex=pill_fg,
            align="ctr",
            anchor="ctr",
            l_ins_in=0.05,
            r_ins_in=0.05,
            t_ins_in=0.01,
            b_ins_in=0.01,
            box_in=(pw, ph),
            leading=1.08,
            space_after_pt=0.0,
        )
        tree.append(pill_sp)
        nxt += 1
        right_x = px - 0.08

    tx_x = round(hdr_x + 0.13, 4)
    tx_w = round(max(1.0, right_x - tx_x), 4)
    t_main = _scrub_dots((c_obj.title or "核心指标分析").strip())
    t_lines = [t_main] + ([_scrub_dots(subtitle.strip())] if subtitle.strip() else [])
    t_sp = make_shape_sp(nxt, f"vchart_title_{chart_counter}", tx_x, hdr_y, tx_w, hdr_h)
    attach_text_body(
        t_sp,
        t_lines,
        font_family=font_family,
        font_pt=11.5 if cw < 5.0 else 13.0,
        min_font_pt=9.0,
        bold=True,
        color_hex="FFFFFF" if is_dark else clamp_hex(palette.text_main),
        align="l",
        anchor="ctr",
        l_ins_in=0.01,
        r_ins_in=0.02,
        t_ins_in=0.0,
        b_ins_in=0.0,
        box_in=(tx_w, hdr_h),
        leading=1.10,
        space_after_pt=1.0,
    )
    ps_t = t_sp.findall(".//" + A + "p")
    if len(ps_t) >= 2:
        for r_sub in ps_t[1].findall(".//" + A + "rPr"):
            r_sub.set("sz", "800")
            r_sub.set("b", "0")
            sf_sub = r_sub.find(A + "solidFill")
            if sf_sub is not None:
                for c_el in list(sf_sub):
                    sf_sub.remove(c_el)
                ET.SubElement(sf_sub, A + "srgbClr", val=clamp_hex(palette.text_muted))
    tree.append(t_sp)
    nxt += 1

    # 3. Native <c:chart> + Embedded .xlsx
    is_3d_v = bool(is_dark and eff_ct in _VIEW3D_PRESETS)
    gf_x = round(cx + 0.14, 4)
    gf_y = round(hdr_y + hdr_h + 0.08, 4)
    gf_w = round(cw - 0.28, 4)
    ped_pad = 0.14 if (is_3d_v and c_obj.show_pedestal and eff_ct != "pie_3d") else 0.06
    gf_h = round(max(1.25, (cy + ch) - gf_y - ped_pad), 4)

    chart_part = f"ppt/charts/chart{chart_counter}.xml"
    chart_rels_part = f"ppt/charts/_rels/chart{chart_counter}.xml.rels"
    xlsx_part = f"ppt/embeddings/Microsoft_Excel_Worksheet{chart_counter}.xlsx"

    chart_xml_bytes, xlsx_bytes = build_standalone_chart_parts(
        c_obj,
        palette,
        font_family,
        "rId1",
        include_internal_title=False,
        chart_box_pt=(gf_x * 72.0, gf_y * 72.0, gf_w * 72.0, gf_h * 72.0),
    )
    new_parts[xlsx_part] = xlsx_bytes
    ch_rels = ET.Element(REL + "Relationships", nsmap={None: NS["rel"]})
    ET.SubElement(
        ch_rels,
        REL + "Relationship",
        Id="rId1",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package",
        Target=f"../embeddings/Microsoft_Excel_Worksheet{chart_counter}.xlsx",
    )
    new_parts[chart_rels_part] = xml_bytes(ch_rels)
    new_parts[chart_part] = chart_xml_bytes

    CT = "{" + NS["ct"] + "}"
    existing_ovr = {e.get("PartName") for e in ct_root if local(e) == "Override"}
    if "/" + chart_part not in existing_ovr:
        ET.SubElement(
            ct_root,
            CT + "Override",
            PartName="/" + chart_part,
            ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
        )

    existing_rids = {e.get("Id") for e in slide_rels_root}
    ch_rid = f"rIdChart{chart_counter}"
    while ch_rid in existing_rids:
        ch_rid += "x"
    ET.SubElement(
        slide_rels_root,
        REL + "Relationship",
        Id=ch_rid,
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
        Target=f"../charts/chart{chart_counter}.xml",
    )

    gf = ET.SubElement(tree, P + "graphicFrame")
    nv = ET.SubElement(gf, P + "nvGraphicFramePr")
    ET.SubElement(nv, P + "cNvPr", id=str(nxt), name=f"openppt_chart_{chart_counter}")
    ET.SubElement(nv, P + "cNvGraphicFramePr")
    ET.SubElement(nv, P + "nvPr")
    xf = ET.SubElement(gf, P + "xfrm")
    ET.SubElement(xf, A + "off", x=str(round(gf_x * EMU)), y=str(round(gf_y * EMU)))
    ET.SubElement(xf, A + "ext", cx=str(round(gf_w * EMU)), cy=str(round(gf_h * EMU)))
    gr = ET.SubElement(gf, A + "graphic")
    gd = ET.SubElement(gr, A + "graphicData", uri="http://schemas.openxmlformats.org/drawingml/2006/chart")
    ET.SubElement(gd, C + "chart", **{R + "id": ch_rid})
    nxt += 1

    enable_card_overlay = (
        (is_3d_v and c_obj.show_trend_arrow is True)
        or c_obj.overlay_style in ("ribbon_3d", "cagr_bridge", "peak_crown", "ranking_rail")
    )
    trend_info = analyze_chart_trend(
        eff_ct,
        c_obj.categories,
        c_obj.series,
        unit=c_obj.unit,
        show_trend_arrow=True if enable_card_overlay else False,
        overlay_style=c_obj.overlay_style,
        is_dark=is_dark,
    )
    nxt = mount_chart_visual_overlays(
        tree,
        slide_rels_root,
        new_parts,
        nxt,
        palette,
        font_family,
        chart_type=eff_ct,
        chart_frame_el=gf,
        gf_box_in=(gf_x, gf_y, gf_w, gf_h),
        container_box_in=(cx, cy, cw, ch),
        show_pedestal=bool(is_3d_v and c_obj.show_pedestal),
        trend_info=trend_info,
        name_prefix=f"vchart_{chart_counter}",
        chart_spec=c_obj,
        has_internal_title=False,
    )
    return nxt

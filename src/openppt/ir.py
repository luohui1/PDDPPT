"""Forgiving intermediate representation (OpenPPT-IR) optimized for lightweight subagents."""
from __future__ import annotations

import math
from typing import Any, Literal

from pydantic import BaseModel, Field, model_validator

Archetype = Literal[
    "cover",
    "toc",
    "section",
    "bento_cards",
    "process_flow",
    "roadmap_diagram",
    "evidence_split",
    "versus_comparison",
    "data_chart",
    "comparison_table",
    "timeline",
    "closing",
]

_ARCHETYPE_ALIASES = {
    "hero": "cover",
    "title": "cover",
    "agenda": "toc",
    "contents": "toc",
    "outline": "toc",
    "divider": "section",
    "chapter": "section",
    "cards": "bento_cards",
    "grid": "bento_cards",
    "bento": "bento_cards",
    "parallel_cards": "bento_cards",
    "grid_matrix": "bento_cards",
    "pain_points": "bento_cards",
    "kpi_cards": "bento_cards",
    "process": "process_flow",
    "pipeline": "process_flow",
    "workflow": "process_flow",
    "steps": "process_flow",
    "roadmap": "roadmap_diagram",
    "architecture": "roadmap_diagram",
    "tech_architecture": "roadmap_diagram",
    "tech_roadmap": "roadmap_diagram",
    "split": "evidence_split",
    "diagram": "evidence_split",
    "mechanism": "evidence_split",
    "diagram_callout": "evidence_split",
    "versus": "versus_comparison",
    "compare": "versus_comparison",
    "contrast": "versus_comparison",
    "chart": "data_chart",
    "kpi_chart": "data_chart",
    "metrics_chart": "data_chart",
    "table": "comparison_table",
    "matrix": "comparison_table",
    "milestones": "timeline",
    "schedule": "timeline",
    "plan": "timeline",
    "end": "closing",
    "qa": "closing",
    "thanks": "closing",
}


def _scrub_dots(val: Any) -> Any:
    """Replace middle-dot characters cleanly across nested JSON structures."""
    if isinstance(val, str):
        return (
            val.replace("\u00b7", " | ")
            .replace("\u30fb", " | ")
            .replace("\uff65", " | ")
        )
    if isinstance(val, list):
        return [_scrub_dots(x) for x in val]
    if isinstance(val, dict):
        return {k: _scrub_dots(v) for k, v in val.items()}
    return val


class UnitSpec(BaseModel):
    badge: str = ""
    title: str = ""
    body: str = ""
    bullets: list[str] = Field(default_factory=list)
    tag: str = ""
    metric: str = ""
    screenshot: str = ""

    @model_validator(mode="before")
    @classmethod
    def _coerce_unit(cls, raw: Any) -> Any:
        if isinstance(raw, str):
            return {"title": raw[:20], "body": raw}
        if not isinstance(raw, dict):
            return {"body": str(raw)}
        d = dict(raw)
        if isinstance(d.get("metric"), (int, float)):
            d["metric"] = str(d["metric"])
        if not d.get("title"):
            for k in ("name", "heading", "label", "step", "phase", "year"):
                if d.get(k):
                    d["title"] = str(d[k])
                    break
        if not d.get("badge"):
            for k in ("num", "index", "code", "period", "time", "quarter"):
                if d.get(k):
                    d["badge"] = str(d[k])[:6]
                    break
        if not d.get("body"):
            for k in ("desc", "description", "detail", "summary", "content", "text", "value"):
                if d.get(k):
                    d["body"] = str(d[k])
                    break
        if not d.get("metric") and d.get("value") and d.get("label"):
            d["metric"] = str(d["value"])
            if not d.get("title"):
                d["title"] = str(d["label"])
        b = d.get("bullets")
        if isinstance(b, str):
            d["bullets"] = [x.strip(" -•") for x in b.split("\n") if x.strip()]
        return d


_CHART_TYPE_ALIASES: dict[str, str] = {
    "auto": "auto",
    # --- 9 Volumetric 3D Types ---
    "cylinder": "cylinder_3d",
    "3d_cylinder": "cylinder_3d",
    "cylinder3d": "cylinder_3d",
    "cylinder_3d": "cylinder_3d",
    "column_3d": "column_3d",
    "col3d": "column_3d",
    "3d_column": "column_3d",
    "column": "column_3d",
    "col": "column_3d",
    "clustered_column": "column_3d",
    "bar_3d": "bar_3d",
    "bar3d": "bar_3d",
    "3d_bar": "bar_3d",
    "bar": "bar_3d",
    "horizontal_bar": "bar_3d",
    "clustered_bar": "bar_3d",
    "stacked_column_3d": "stacked_column_3d",
    "stacked_3d": "stacked_column_3d",
    "stacked": "stacked_column_3d",
    "stacked_col": "stacked_column_3d",
    "stacked_column": "stacked_column_3d",
    "stacked_bar": "stacked_column_3d",
    "percent_stacked_column_3d": "percent_stacked_column_3d",
    "percent_stacked_3d": "percent_stacked_column_3d",
    "pct_stacked_3d": "percent_stacked_column_3d",
    "100_stacked_3d": "percent_stacked_column_3d",
    "percent_stacked_column": "percent_stacked_column_3d",
    "percent_stacked": "percent_stacked_column_3d",
    "pct_stacked_column": "percent_stacked_column_3d",
    "100_stacked_column": "percent_stacked_column_3d",
    "cone": "cone_3d",
    "cone_3d": "cone_3d",
    "cone3d": "cone_3d",
    "3d_cone": "cone_3d",
    "pyramid": "pyramid_3d",
    "pyramid_3d": "pyramid_3d",
    "pyramid3d": "pyramid_3d",
    "3d_pyramid": "pyramid_3d",
    "pie_3d": "pie_3d",
    "pie3d": "pie_3d",
    "3d_pie": "pie_3d",
    "pie": "pie_3d",
    "area_3d": "area_3d",
    "area3d": "area_3d",
    "3d_area": "area_3d",
    "area": "area_3d",
    "stacked_area": "area_3d",
    "cylinder_target_3d": "cylinder_target_3d",
    "target_cylinder": "cylinder_target_3d",
    "glass_cylinder_3d": "cylinder_target_3d",
    "sleeve_cylinder_3d": "cylinder_target_3d",
    "target_3d": "cylinder_target_3d",
    "matrix_3d": "matrix_3d",
    "3d_matrix": "matrix_3d",
    "xyz_bar_3d": "matrix_3d",
    "sand_table_3d": "matrix_3d",
    "grid_column_3d": "matrix_3d",
    # --- Legacy flat 2D aliases gracefully upgraded to 3D / 2.5D / kept capsule types ---
    "column_2d": "column_3d",
    "2d_column": "column_3d",
    "col2d": "column_3d",
    "col_2d": "column_3d",
    "column_clustered": "column_3d",
    "clustered_column_2d": "column_3d",
    "bar_2d": "progress_bar_2d",
    "2d_bar": "progress_bar_2d",
    "bar2d": "progress_bar_2d",
    "bar_clustered": "progress_bar_2d",
    "clustered_bar_2d": "progress_bar_2d",
    "line": "glow_area_2d",
    "line_2d": "glow_area_2d",
    "2d_line": "glow_area_2d",
    "line2d": "glow_area_2d",
    "line_markers": "glow_area_2d",
    "stacked_column_2d": "stacked_column_3d",
    "2d_stacked_column": "stacked_column_3d",
    "stacked_2d": "stacked_column_3d",
    "stacked_col_2d": "stacked_column_3d",
    "area_2d": "glow_area_2d",
    "2d_area": "glow_area_2d",
    "area2d": "glow_area_2d",
    "stacked_area_2d": "glow_area_2d",
    "scatter": "bubble_2d",
    "scatter_2d": "bubble_2d",
    "xy_scatter": "bubble_2d",
    "pareto": "bubble_2d",
    # --- 3 Kept Ring / Capsule Types + 8 Luminous 2.5D / 3D-Shaded Types ---
    "doughnut": "doughnut_2d",
    "doughnut_2d": "doughnut_2d",
    "donut": "doughnut_2d",
    "donut_2d": "doughnut_2d",
    "pie_2d": "doughnut_2d",
    "combo": "combo_column_line",
    "combo_2d": "combo_column_line",
    "combo_column_line": "combo_column_line",
    "column_line": "combo_column_line",
    "dual_axis": "combo_column_line",
    "bar_line": "combo_column_line",
    "glow_area": "glow_area_2d",
    "glow_area_2d": "glow_area_2d",
    "area_line": "glow_area_2d",
    "area_spline": "glow_area_2d",
    "neon_area": "glow_area_2d",
    "radar": "radar_2d",
    "radar_2d": "radar_2d",
    "spider": "radar_2d",
    "radar_filled": "radar_2d",
    "waterfall": "waterfall_2d",
    "waterfall_2d": "waterfall_2d",
    "bridge": "waterfall_2d",
    "ablation_waterfall": "waterfall_2d",
    "bubble": "bubble_2d",
    "bubble_2d": "bubble_2d",
    "bubble_3d": "bubble_2d",
    "xy_bubble": "bubble_2d",
    "doughnut_kpi": "doughnut_kpi",
    "donut_kpi": "doughnut_kpi",
    "gauge_ring": "doughnut_kpi",
    "kpi_ring": "doughnut_kpi",
    "ring_kpi": "doughnut_kpi",
    "progress_bar": "progress_bar_2d",
    "progress_bar_2d": "progress_bar_2d",
    "track_bar": "progress_bar_2d",
    "capsule_bar": "progress_bar_2d",
    "gauge_half_25d": "gauge_half_25d",
    "gauge_half": "gauge_half_25d",
    "half_gauge": "gauge_half_25d",
    "semicircle_gauge": "gauge_half_25d",
    "arch_gauge": "gauge_half_25d",
    "gauge_25d": "gauge_half_25d",
    "butterfly_25d": "butterfly_25d",
    "butterfly": "butterfly_25d",
    "tornado": "butterfly_25d",
    "tornado_25d": "butterfly_25d",
    "diverging_bar": "butterfly_25d",
    "mirror_bar": "butterfly_25d",
    "funnel_25d": "funnel_25d",
    "funnel": "funnel_25d",
    "conversion_funnel": "funnel_25d",
    "funnel_3d": "funnel_25d",
}

CHART_TYPE_ALIASES = _CHART_TYPE_ALIASES

CHART_TYPES_3D: tuple[str, ...] = (
    "cylinder_3d",
    "column_3d",
    "bar_3d",
    "stacked_column_3d",
    "percent_stacked_column_3d",
    "cone_3d",
    "pyramid_3d",
    "pie_3d",
    "area_3d",
    "cylinder_target_3d",
    "matrix_3d",
)

CHART_TYPES_2D: tuple[str, ...] = (
    "doughnut_2d",
    "doughnut_kpi",
    "progress_bar_2d",
    "combo_column_line",
    "glow_area_2d",
    "radar_2d",
    "waterfall_2d",
    "bubble_2d",
    "gauge_half_25d",
    "butterfly_25d",
    "funnel_25d",
)

CHART_TYPES_ALL: tuple[str, ...] = CHART_TYPES_3D + CHART_TYPES_2D

_VALID_CHART_TYPES = CHART_TYPES_ALL + ("auto",)


def _is_valid_chart_number(val: Any) -> bool:
    if val is None or isinstance(val, bool):
        return False
    if isinstance(val, (int, float)):
        return math.isfinite(float(val))
    return False


def _coerce_numeric_or_none(val: Any) -> float | None:
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        fv = float(val)
        return fv if math.isfinite(fv) else None
    if isinstance(val, str):
        s = val.strip()
        if not s:
            return None
        try:
            fv = float(s)
            return fv if math.isfinite(fv) else None
        except ValueError:
            return None
    return None


def resolve_peak_callout(
    raw_callout: Any,
    categories: list[Any] | None = None,
    series: list[Any] | None = None,
    unit: str = "",
) -> str:
    """Resolve ``peak_callout`` (`bool | str`) into a clean display label with zero middle dots."""
    if raw_callout is None or raw_callout is False:
        return ""
    if raw_callout is True:
        best_val: float | None = None
        for ser in series or []:
            vals = getattr(ser, "values", None) if not isinstance(ser, dict) else ser.get("values")
            if not isinstance(vals, list):
                continue
            for v in vals:
                fv = _coerce_numeric_or_none(v)
                if fv is not None and (best_val is None or fv > best_val):
                    best_val = fv
        if best_val is None:
            return ""
        num_txt = str(int(round(best_val))) if abs(best_val - round(best_val)) < 1e-9 else f"{best_val:g}"
        u_clean = _scrub_dots(str(unit or "").strip())
        if u_clean and len(u_clean) <= 6:
            return _scrub_dots(f"峰值 {num_txt} {u_clean}").strip()
        return _scrub_dots(f"峰值 {num_txt}").strip()
    return _scrub_dots(str(raw_callout).strip())


def validate_chart_data(chart_input: Any, *, reject_all_zero: bool = False) -> list[dict[str, Any]]:
    """Validate chart categories and series values without fabricating missing data or erasing genuine zeros.

    `reject_all_zero` is for rewrite specs only: spec_template pre-fills every chart with zeros, so a chart whose
    every value is still 0 there is almost always an unfilled placeholder. Engines building charts from a brief
    keep accepting all-zero data (e.g. "0 safety incidents per quarter").
    """
    issues: list[dict[str, Any]] = []
    if chart_input is None:
        return [{"field": "chart", "reason": "missing_chart_spec", "detail": "数据图表页未提供 chart 配置"}]

    if isinstance(chart_input, BaseModel):
        raw_ct = str(getattr(chart_input, "chart_type", "auto") or "auto").strip().lower()
        raw_ct = _CHART_TYPE_ALIASES.get(raw_ct, raw_ct)
        cats = list(getattr(chart_input, "categories", []) or [])
        raw_series = list(getattr(chart_input, "series", []) or [])
    elif isinstance(chart_input, dict):
        if not chart_input:
            return [{"field": "chart", "reason": "missing_chart_spec", "detail": "数据图表页 chart 配置为空"}]
        raw_ct = str(chart_input.get("chart_type") or chart_input.get("type") or "auto").strip().lower().replace("-", "_").replace(" ", "_")
        raw_ct = _CHART_TYPE_ALIASES.get(raw_ct, raw_ct)
        cats = list(chart_input.get("categories") or chart_input.get("labels") or [])
        raw_series = chart_input.get("series")
        if raw_series is None and "values" in chart_input:
            raw_series = [{"name": chart_input.get("title") or "数值", "values": chart_input.get("values")}]
    else:
        return [{"field": "chart", "reason": "invalid_chart_spec", "detail": "图表配置格式无效"}]

    is_xy_type = raw_ct == "bubble_2d"
    if not cats and is_xy_type and isinstance(raw_series, list) and raw_series:
        first_s = raw_series[0]
        first_xv = (
            getattr(first_s, "x_values", None)
            if isinstance(first_s, BaseModel)
            else (first_s.get("x_values") if isinstance(first_s, dict) else None)
        )
        if isinstance(first_xv, (list, tuple)) and first_xv:
            cats = [str(v) for v in first_xv]

    if not cats:
        issues.append({
            "field": "chart.categories",
            "reason": "missing_categories",
            "detail": "图表缺少 categories 分类轴数据",
        })

    norm_series: list[tuple[str, list[Any]]] = []
    if isinstance(raw_series, dict):
        for s_name, s_vals in raw_series.items():
            norm_series.append((str(s_name), list(s_vals) if isinstance(s_vals, (list, tuple)) else []))
    elif isinstance(raw_series, list):
        for idx, item in enumerate(raw_series):
            if isinstance(item, BaseModel):
                s_name = str(getattr(item, "name", f"Series {idx + 1}"))
                s_vals = list(getattr(item, "values", []) or [])
                norm_series.append((s_name, s_vals))
            elif isinstance(item, dict):
                s_name = str(item.get("name") or f"Series {idx + 1}")
                s_raw = item.get("values")
                s_vals = list(s_raw) if isinstance(s_raw, (list, tuple)) else []
                norm_series.append((s_name, s_vals))
            else:
                issues.append({
                    "field": f"chart.series[{idx}]",
                    "reason": "invalid_series_entry",
                    "series_index": idx,
                    "detail": f"序列 [{idx}] 格式无效",
                })
    else:
        norm_series = []

    if not norm_series:
        issues.append({
            "field": "chart.series",
            "reason": "missing_series",
            "detail": "图表缺少 series 数据序列",
        })
        return issues

    n_cats = len(cats)
    for si, (s_name, s_vals) in enumerate(norm_series):
        if not s_vals:
            issues.append({
                "field": f"chart.series[{si}].values",
                "reason": "missing_series_values",
                "series": s_name,
                "series_index": si,
                "missing_categories": [str(c) for c in cats],
                "detail": f"序列 '{s_name}' 未提供数值",
            })
            continue
        if n_cats and not is_xy_type and len(s_vals) != n_cats:
            missing_cats = [str(c) for c in cats[len(s_vals):]] if len(s_vals) < n_cats else []
            issues.append({
                "field": f"chart.series[{si}].values",
                "reason": "series_length_mismatch",
                "series": s_name,
                "series_index": si,
                "expected_len": n_cats,
                "actual_len": len(s_vals),
                "missing_categories": missing_cats,
                "detail": f"序列 '{s_name}' 数值个数({len(s_vals)})与分类个数({n_cats})不一致",
            })
        for vi, raw_v in enumerate(s_vals):
            coerced = _coerce_numeric_or_none(raw_v)
            if coerced is None:
                cat_lbl = str(cats[vi]) if vi < n_cats else f"index {vi}"
                issues.append({
                    "field": f"chart.series[{si}].values[{vi}]",
                    "reason": "missing_data_point",
                    "series": s_name,
                    "series_index": si,
                    "category_index": vi,
                    "category": cat_lbl,
                    "detail": f"序列 '{s_name}' 在分类 '{cat_lbl}' 处缺少有效数值",
                })
    all_vals = [_coerce_numeric_or_none(v) for _n, s_vals in norm_series for v in s_vals]
    if reject_all_zero and all_vals and all(v == 0 for v in all_vals):
        # Single zeros are real data; a chart where every value is 0 is the spec_template placeholder left unfilled.
        issues.append({
            "field": "chart.series",
            "reason": "all_zero_values",
            "detail": "图表全部数值为 0（spec_template 占位值未填）：填入真实数据，或把该图表编号写进本页 hide_charts",
        })
    return issues


class ChartSeriesSpec(BaseModel):
    name: str
    values: list[float | None] = Field(default_factory=list)
    x_values: list[float | None] = Field(default_factory=list)
    sizes: list[float | None] = Field(default_factory=list)
    error: list[float | None] = Field(default_factory=list)
    axis: Literal["primary", "secondary"] | None = None

    @model_validator(mode="before")
    @classmethod
    def _coerce_series(cls, raw: Any) -> Any:
        if not isinstance(raw, dict):
            return raw
        d = dict(raw)
        for key in ("values", "x_values", "sizes", "error"):
            vals = d.get(key)
            if isinstance(vals, (list, tuple)):
                d[key] = [_coerce_numeric_or_none(v) for v in vals]
        if "error" not in d and isinstance(d.get("errors"), (list, tuple)):
            d["error"] = [_coerce_numeric_or_none(v) for v in d["errors"]]
        if "x_values" not in d and isinstance(d.get("x"), (list, tuple)):
            d["x_values"] = [_coerce_numeric_or_none(v) for v in d["x"]]
        if "sizes" not in d and isinstance(d.get("bubble_sizes"), (list, tuple)):
            d["sizes"] = [_coerce_numeric_or_none(v) for v in d["bubble_sizes"]]
        ax = d.get("axis")
        if isinstance(ax, str):
            ax_l = ax.strip().lower()
            d["axis"] = "secondary" if ax_l in ("secondary", "right", "y2", "sec") else "primary"
        return d


class ChartSpec(BaseModel):
    chart_type: Literal[
        "cylinder_3d",
        "column_3d",
        "bar_3d",
        "stacked_column_3d",
        "percent_stacked_column_3d",
        "cone_3d",
        "pyramid_3d",
        "pie_3d",
        "area_3d",
        "cylinder_target_3d",
        "matrix_3d",
        "doughnut_2d",
        "doughnut_kpi",
        "progress_bar_2d",
        "combo_column_line",
        "glow_area_2d",
        "radar_2d",
        "waterfall_2d",
        "bubble_2d",
        "gauge_half_25d",
        "butterfly_25d",
        "funnel_25d",
        "auto",
    ] = "auto"
    title: str = ""
    unit: str = ""
    secondary_unit: str = ""
    categories: list[str] = Field(default_factory=list)
    series: list[ChartSeriesSpec] = Field(default_factory=list)
    peak_callout: str | bool | None = ""
    show_pedestal: bool = True
    show_trend_arrow: bool | Literal["auto"] = "auto"
    overlay_style: Literal[
        "auto",
        "ribbon_3d",
        "cagr_bridge",
        "peak_crown",
        "ranking_rail",
        "funnel_steps",
        "none",
    ] = "auto"
    colors: list[str] = Field(default_factory=list)
    compact_labels: bool | None = None
    hide_data_labels: bool = False
    num_fmt: str = ""
    secondary_num_fmt: str = ""
    reference_line: float | dict[str, Any] | None = None
    target_value: float | None = None
    center_kpi: str | bool | None = ""
    center_label: str = ""
    x_axis_title: str = ""
    y_axis_title: str = ""
    connect_line: bool = False
    waterfall_totals: list[int] = Field(default_factory=list)
    preserve_donor_style: bool = False

    @model_validator(mode="before")
    @classmethod
    def _coerce_chart(cls, raw: Any) -> Any:
        if not isinstance(raw, dict):
            return raw
        d = dict(raw)
        ct = str(d.get("chart_type") or d.get("type") or "auto").strip().lower().replace("-", "_").replace(" ", "_")
        ct = _CHART_TYPE_ALIASES.get(ct, ct)
        d["chart_type"] = ct if ct in _VALID_CHART_TYPES else "auto"
        if "categories" not in d and "labels" in d:
            d["categories"] = d["labels"]
        if not d.get("categories") and ct == "bubble_2d":
            s_raw = d.get("series")
            if isinstance(s_raw, list) and s_raw and isinstance(s_raw[0], dict):
                xv = s_raw[0].get("x_values") or s_raw[0].get("x")
                if isinstance(xv, (list, tuple)) and xv:
                    d["categories"] = [str(v) for v in xv]
        if "series" not in d and "values" in d:
            d["series"] = [{"name": d.get("title") or "数值", "values": d["values"]}]
        pc = d.get("peak_callout")
        if pc is None:
            d["peak_callout"] = ""
        elif isinstance(pc, bool):
            d["peak_callout"] = pc
        else:
            d["peak_callout"] = _scrub_dots(str(pc).strip())
        if "show_pedestal" in d and d["show_pedestal"] is None:
            d["show_pedestal"] = True
        if "show_trend_arrow" in d:
            sta = d["show_trend_arrow"]
            if sta is None:
                d["show_trend_arrow"] = "auto"
            elif isinstance(sta, str):
                sl = sta.strip().lower()
                if sl in ("true", "1", "yes"):
                    d["show_trend_arrow"] = True
                elif sl in ("false", "0", "no"):
                    d["show_trend_arrow"] = False
                else:
                    d["show_trend_arrow"] = "auto"
        return d


class TableSpec(BaseModel):
    style: Literal["auto", "three_line", "matrix"] = "auto"
    headers: list[str] = Field(default_factory=list)
    rows: list[list[str]] = Field(default_factory=list)
    highlight_col: int | None = None
    highlight_row: int | None = None
    caption: str = ""

    @model_validator(mode="before")
    @classmethod
    def _coerce_table(cls, raw: Any) -> Any:
        if not isinstance(raw, dict):
            return raw
        d = dict(raw)
        rows = d.get("rows") or []
        if rows and isinstance(rows[0], dict):
            headers = list(d.get("headers") or rows[0].keys())
            d["headers"] = headers
            d["rows"] = [[str(r.get(h, "")) for h in headers] for r in rows]
        elif rows and not d.get("headers") and len(rows) >= 2:
            d["headers"] = [str(x) for x in rows[0]]
            d["rows"] = [[str(x) for x in r] for r in rows[1:]]
        return d


class RoadmapTierSpec(BaseModel):
    label: str
    nodes: list[UnitSpec] = Field(default_factory=list)


class RoadmapSpec(BaseModel):
    tiers: list[RoadmapTierSpec] = Field(default_factory=list)
    side_pillar: str = ""
    bottom_bar: str = ""

    @model_validator(mode="before")
    @classmethod
    def _coerce_roadmap(cls, raw: Any) -> Any:
        if not isinstance(raw, dict):
            return raw
        d = dict(raw)
        tiers = d.get("tiers") or d.get("layers") or []
        norm_tiers = []
        for idx, t in enumerate(tiers):
            if isinstance(t, dict):
                td = dict(t)
                td["label"] = str(td.get("label") or td.get("name") or td.get("title") or f"阶段 {idx + 1}")
                td["nodes"] = td.get("nodes") or td.get("items") or td.get("modules") or []
                norm_tiers.append(td)
        d["tiers"] = norm_tiers
        return d


class SchematicSpec(BaseModel):
    kind: Literal[
        "layered_stack",
        "cycle_loop",
        "pipeline_mechanism",
        "quadrant_matrix",
        "multi_panel_ab",
        "hub_network",
    ] = "pipeline_mechanism"
    title: str = ""
    caption: str = ""
    center_label: str = ""
    nodes: list[UnitSpec] = Field(default_factory=list)

    @model_validator(mode="before")
    @classmethod
    def _coerce_schematic(cls, raw: Any) -> Any:
        if not isinstance(raw, dict):
            return raw
        d = dict(raw)
        k = str(d.get("kind") or d.get("type") or d.get("schematic_type") or "pipeline_mechanism")
        if k not in ("layered_stack", "cycle_loop", "pipeline_mechanism", "quadrant_matrix", "multi_panel_ab", "hub_network"):
            k = "pipeline_mechanism"
        d["kind"] = k
        if "nodes" not in d:
            d["nodes"] = d.get("items") or d.get("steps") or d.get("panels") or []
        return d


class VersusSideSpec(BaseModel):
    heading: str
    tag: str = ""
    points: list[str] = Field(default_factory=list)
    is_recommended: bool = False


class VersusSpec(BaseModel):
    left: VersusSideSpec
    right: VersusSideSpec


class SlideSpec(BaseModel):
    archetype: Archetype = "bento_cards"
    title: str
    subtitle: str = ""
    kicker: str = ""
    chapter_index: int | None = None
    takeaway: str = ""
    notes: str = ""
    units: list[UnitSpec] = Field(default_factory=list)
    screenshot: str = ""
    chart: ChartSpec | None = None
    table: TableSpec | None = None
    roadmap: RoadmapSpec | None = None
    schematic: SchematicSpec | None = None
    versus: VersusSpec | None = None
    meta: list[dict[str, str]] = Field(default_factory=list)

    @model_validator(mode="before")
    @classmethod
    def _coerce_slide(cls, raw: Any) -> Any:
        if not isinstance(raw, dict):
            return raw
        d = _scrub_dots(dict(raw))
        raw_arch = str(d.get("archetype") or d.get("type") or d.get("role") or d.get("layout") or "bento_cards").strip().lower()
        d["archetype"] = _ARCHETYPE_ALIASES.get(raw_arch, raw_arch if raw_arch in _ARCHETYPE_ALIASES.values() else "bento_cards")
        if not d.get("units"):
            for k in ("items", "cards", "steps", "points", "milestones", "chapters"):
                if d.get(k):
                    d["units"] = d[k]
                    break
        if not d.get("chart") and d.get("chart_spec"):
            d["chart"] = d["chart_spec"]
        if not d.get("table") and d.get("table_spec"):
            d["table"] = d["table_spec"]
        if not d.get("roadmap") and d.get("roadmap_spec"):
            d["roadmap"] = d["roadmap_spec"]
        if not d.get("schematic") and (d.get("schematic_spec") or d.get("diagram")):
            d["schematic"] = d.get("schematic_spec") or d.get("diagram")
        if not d.get("versus") and d.get("left") and d.get("right"):
            d["versus"] = {"left": d["left"], "right": d["right"]}
        if d["archetype"] == "roadmap_diagram" and not d.get("roadmap") and d.get("units"):
            d["roadmap"] = {"tiers": [{"label": "核心层", "nodes": d["units"]}]}
        return d


class OpenPPTBrief(BaseModel):
    topic: str
    subtitle: str = ""
    presenter: str = ""
    institution: str = ""
    mode: Literal["scientific", "flagship_3d"] = "scientific"
    palette: str = ""
    chapters: list[str] = Field(default_factory=list)
    font_family: str = ""
    display_font: str = ""
    slides: list[SlideSpec] = Field(default_factory=list)

    @model_validator(mode="before")
    @classmethod
    def _coerce_brief(cls, raw: Any) -> Any:
        if not isinstance(raw, dict):
            return raw
        d = _scrub_dots(dict(raw))
        if not d.get("slides") and d.get("pages"):
            d["slides"] = d["pages"]
        if not d.get("chapters") and d.get("nav_labels"):
            d["chapters"] = d["nav_labels"]
        raw_mode = str(d.get("mode") or d.get("style") or "scientific").strip().lower()
        if raw_mode in ("3d", "flagship", "flagship_3d", "commercial", "cyber", "roadshow"):
            d["mode"] = "flagship_3d"
        else:
            d["mode"] = "scientific"
        if not d.get("palette"):
            d["palette"] = "nsfc_navy" if d["mode"] == "scientific" else "neon_blue"
        if not d.get("font_family"):
            d["font_family"] = "Source Han Sans CN" if d["mode"] == "scientific" else "Microsoft YaHei"
        if not d.get("display_font"):
            d["display_font"] = "Source Han Serif CN" if d["mode"] == "scientific" else "云峰飞云体"
        return d

"""Fit a template chart to the data written into it (native ``chart_type: auto`` path).

A template chart is drawn for the designer's numbers: ``c:majorUnit 500`` on a 1500..3000 axis, an invisible
"辅助" area series that mirrors the visible line, a plot area that leaves 9% of the frame for 14 pt category labels,
a pie for four regional shares. Written with other numbers the same chart turns into a white bar of 25 stacked tick
labels, a blank plot (the first data series went into the invisible helper), clipped labels, or a pie of model
accuracies. The helpers here keep the template's look and change only what no longer fits:

- ``assign_series_to_template``: spec series go to the visible series first; helper series (transparent fill,
  deleted legend entry, "辅助") mirror the series they mirrored before or go; missing visible series are cloned.
- ``fit_value_axes``: a ``majorUnit`` / ``max`` / ``min`` / ``dispUnits`` / ``logBase`` that does not fit the new
  values is recomputed to a nice scale with as many ticks as the plot height holds (hidden twin axes follow).
- ``fit_category_axis`` / ``ensure_label_room``: category labels wider than their slot are turned 45 degrees (with
  a shorter-label suggestion); a manual plot layout leaves room for the tick labels.
- ``enforce_font_floor``: axis, data-label and legend text at least ~9 pt at slide scale.
- ``data_shape`` / ``template_fits_data`` / ``convert_to_bar``: ``auto`` keeps the template chart only when its
  type suits the data (pie only for parts of a whole, line only for a time series); otherwise it becomes a bar /
  column chart in the template's own colours, fonts and 2D / 3D style. A kept column chart turns into horizontal
  bars (``set_bar_direction``) when the previous data page was columns too.
- ``ensure_series_visible`` (round 4): a line series at least 2.25 pt wide, and series colours that stand out from
  what lies behind the chart (``frame_backdrop``); a faint colour becomes the closest theme accent that passes.
- ``fit_number_format``: a template "0%" format on numbers that are not fractions (2.1 shown as 210%) goes.

Every entry point (``auto_chart_type``, ``assign_series_to_template``, ``fit_native_chart``, ``finish_built_chart``,
``ensure_series_visible``) is guarded: on an unexpected XML shape it puts the chart back as it was, adds a note and
returns, so one odd template chart never breaks a rewrite.
"""
from __future__ import annotations

import colorsys
import copy
import json
import math
import re
from typing import Any, Callable, Optional, Sequence

from lxml import etree as ET

from ..ooxml.package import A_NS, C_NS
from ..palettes import clamp_hex, composite_over_hex, mix_hex, relative_luminance, wcag_contrast

_C = f"{{{C_NS}}}"
_A = f"{{{A_NS}}}"

MIN_CHART_PT = 9.0  # axis / data-label / legend text, at a 960 pt wide slide
GATE_MIN_CHART_PT = 8.0

GROUP_TAGS = (
    "barChart", "bar3DChart", "lineChart", "line3DChart", "areaChart", "area3DChart", "pieChart", "pie3DChart",
    "doughnutChart", "ofPieChart", "radarChart", "scatterChart", "bubbleChart", "stockChart", "surfaceChart",
    "surface3DChart",
)
CIRCULAR_TAGS = ("pieChart", "pie3DChart", "doughnutChart", "ofPieChart")
LINE_TAGS = ("lineChart", "line3DChart", "areaChart", "area3DChart")
BAR_TAGS = ("barChart", "bar3DChart")
_THREE_D = ("bar3DChart", "line3DChart", "area3DChart", "pie3DChart", "surface3DChart")

# 轨道余量 / track: the muted remainder bar the engine adds behind a progress bar (charts_tables progress_bar_2d)
_HELPER_NAME_RE = re.compile(r"辅助|helper|占位|透明|背景|阴影|底座|装饰|轨道余量", re.IGNORECASE)
_DEFAULT_NAME_RE = re.compile(r"^(?:系列|series|区域|类别|category|辅助|列|sheet)\s*\d*$", re.IGNORECASE)


def local(el: ET._Element) -> str:
    return el.tag.split("}")[-1] if isinstance(el.tag, str) else ""


def _ch_em(ch: str) -> float:
    if ord(ch) >= 0x2E80:
        return 1.0
    if ch.isdigit():
        return 0.6
    if ch.isupper():
        return 0.68
    if ch.isalpha():
        return 0.52
    return 0.32 if ch in " .,:;'!|()[]-/" else 0.55


def text_units(s: str) -> float:
    """Width of `s` in em (measured on HarmonyOS Sans renders): CJK 1.0, digits 0.6, capitals 0.68, lower case 0.52."""
    return sum(_ch_em(ch) for ch in str(s or ""))


LABEL_GAP_EM = 0.4  # labels closer than this read as one string (gate review); wider than the slot -> dropped


def _num(v: Any) -> Optional[float]:
    try:
        f = float(str(v).replace(",", "").strip())
    except (TypeError, ValueError):
        return None
    return f if math.isfinite(f) else None


def cache_values(holder: Optional[ET._Element]) -> list[str]:
    if holder is None:
        return []
    pts = []
    for pt in holder.iter(f"{_C}pt"):
        try:
            i = int(pt.get("idx") or 0)
        except ValueError:
            i = 0
        pts.append((i, "".join(v.text or "" for v in pt.findall(f"{_C}v"))))
    return [v for _i, v in sorted(pts, key=lambda x: x[0])]


def ser_values(ser: ET._Element) -> list[float]:
    holder = ser.find(f"{_C}val")
    if holder is None:
        holder = ser.find(f"{_C}yVal")
    return [f for f in (_num(v) for v in cache_values(holder)) if f is not None]


def ser_name(ser: ET._Element) -> str:
    tx = ser.find(f"{_C}tx")
    if tx is None:
        return ""
    vals = cache_values(tx)
    if vals:
        return vals[0]
    v = tx.find(f"{_C}v")
    return (v.text or "") if v is not None else ""


def plot_area(root: ET._Element) -> Optional[ET._Element]:
    return root.find(f".//{_C}plotArea")


def chart_groups(root: ET._Element) -> list[ET._Element]:
    pa = plot_area(root)
    return [g for g in pa if local(g) in GROUP_TAGS] if pa is not None else []


def all_series(root: ET._Element) -> list[tuple[ET._Element, ET._Element]]:
    """(group, ser) in document order (the legend's entry order for non-varyColors charts)."""
    return [(g, s) for g in chart_groups(root) for s in g.findall(f"{_C}ser")]


def _restore(root: ET._Element, snap: ET._Element) -> None:
    for ch in list(root):
        root.remove(ch)
    for ch in list(snap):
        root.append(ch)
    root.attrib.clear()
    root.attrib.update(snap.attrib)
    root.text = snap.text


def _guarded(root: ET._Element, fn: Callable[..., Any], *args: Any, what: str, notes: Optional[list[str]] = None,
             default: Any = None) -> Any:
    """Run ``fn(root, *args)``; on any error put the chart back as it was, note it and return `default` (skip on error,
    like the other round-3 rewriter steps: an odd template chart keeps its template look, the rewrite goes on)."""
    snap = copy.deepcopy(root)
    try:
        return fn(root, *args)
    except Exception as exc:  # noqa: BLE001  (advisory: never break the rewrite)
        _restore(root, snap)
        if notes is not None:
            notes.append(f"图表自动调整（{what}）遇到少见的图表结构已跳过，保留模板原样：{type(exc).__name__}: {exc}"[:220])
        return default


# ------------------------------------------------------------------------------------------------ colours / helpers


def _alphas(el: ET._Element) -> list[float]:
    out = []
    for clr in el:
        if local(clr) in ("srgbClr", "schemeClr", "prstClr", "sysClr", "scrgbClr", "hslClr"):
            a = clr.find(f"{_A}alpha")
            out.append(int(a.get("val") or 100000) / 100000.0 if a is not None else 1.0)
    return out


def _fill_opacity(holder: Optional[ET._Element]) -> Optional[float]:
    """Opacity of the first fill child of `holder` (spPr or ln): 0 for noFill, None when no fill is given."""
    if holder is None:
        return None
    for ch in holder:
        t = local(ch)
        if t == "noFill":
            return 0.0
        if t == "solidFill":
            al = _alphas(ch)
            return max(al) if al else 1.0
        if t == "gradFill":
            al = [a for gs in ch.iter(f"{_A}gs") for a in _alphas(gs)]
            return max(al) if al else 1.0
        if t in ("pattFill", "blipFill", "grpFill"):
            return 1.0
    return None


def series_opacity(group_tag: str, ser: ET._Element) -> float:
    sp = ser.find(f"{_C}spPr")
    ln = sp.find(f"{_A}ln") if sp is not None else None
    fill = _fill_opacity(sp)
    line = _fill_opacity(ln)
    if group_tag in ("lineChart", "line3DChart", "radarChart", "scatterChart", "stockChart"):
        # a line series is its line (automatic line = visible) plus markers
        mk = ser.find(f"{_C}marker")
        mk_sym = mk.find(f"{_C}symbol") if mk is not None else None
        mk_vis = mk is not None and (mk_sym is None or mk_sym.get("val") != "none")
        lv = 1.0 if line is None else line
        return max(lv, 1.0 if mk_vis and lv > 0 else 0.0)
    fv = 1.0 if fill is None else fill
    lv = 0.0 if line is None else line
    return max(fv, lv * 0.6)


def legend_deleted_positions(root: ET._Element) -> set[int]:
    lg = root.find(f".//{_C}legend")
    out: set[int] = set()
    if lg is None:
        return out
    for le in lg.findall(f"{_C}legendEntry"):
        idx, dele = le.find(f"{_C}idx"), le.find(f"{_C}delete")
        if idx is not None and dele is not None and (dele.get("val") or "1") in ("1", "true"):
            try:
                out.add(int(idx.get("val") or -1))
            except ValueError:
                pass
    return out


def series_infos(root: ET._Element) -> list[dict[str, Any]]:
    infos = []
    deleted = legend_deleted_positions(root)
    sers = all_series(root)
    n_shown = len(sers) - len([i for i in range(len(sers)) if i in deleted])
    circular = any(local(g) in CIRCULAR_TAGS for g, _s in sers)
    for pos, (g, s) in enumerate(sers):
        name = ser_name(s)
        op = series_opacity(local(g), s)
        helper = (
            op <= 0.06
            or bool(_HELPER_NAME_RE.search(name))
            or (
                not circular and pos in deleted and n_shown >= 1 and local(g) in ("areaChart", "area3DChart")
                and op <= 0.45 and len(sers) > 1
            )
        )
        infos.append({"group": g, "ser": s, "pos": pos, "name": name, "opacity": op, "helper": helper,
                      "old_vals": ser_values(s)})
    if infos and all(i["helper"] for i in infos):
        for i in infos:
            i["helper"] = False
    return infos


def _first_color(ser: ET._Element) -> Optional[str]:
    for path in (f"{_C}spPr/{_A}solidFill/{_A}srgbClr", f"{_C}spPr/{_A}ln/{_A}solidFill/{_A}srgbClr",
                 f"{_C}spPr/{_A}gradFill//{_A}srgbClr", f"{_C}dPt/{_C}spPr/{_A}solidFill/{_A}srgbClr"):
        el = ser.find(path)
        if el is not None and re.fullmatch(r"[0-9A-Fa-f]{6}", el.get("val") or ""):
            return (el.get("val") or "").upper()
    return None


def _src_fill(ser: ET._Element, k: int = 0) -> Optional[ET._Element]:
    """A copy of the series' own solid fill (srgb or theme colour): body, line, or its k-th data point (pie)."""
    for path in (f"{_C}spPr/{_A}solidFill", f"{_C}spPr/{_A}ln/{_A}solidFill"):
        el = ser.find(path)
        if el is not None and len(el):
            return copy.deepcopy(el)
    dpts = ser.findall(f"{_C}dPt")
    for dp in dpts[k:] + dpts[:k]:
        el = dp.find(f"{_C}spPr/{_A}solidFill")
        if el is not None and len(el):
            return copy.deepcopy(el)
    gs = ser.find(f"{_C}spPr/{_A}gradFill/{_A}gsLst/{_A}gs")
    if gs is not None and len(gs):
        sf = ET.Element(f"{_A}solidFill")
        sf.append(copy.deepcopy(gs[0]))
        return sf
    return None


def color_key(ser: ET._Element) -> Optional[str]:
    """'1F4E79' or 'accent1' for the series' main colour (theme colours count too)."""
    c = _first_color(ser)
    if c:
        return c
    sf = _src_fill(ser)
    if sf is not None and len(sf):
        return sf[0].get("val")
    return None


def _mix(hx: str, other: str, t: float) -> str:
    a = [int(hx[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(other[i:i + 2], 16) for i in (0, 2, 4)]
    return "".join(f"{int(round(x + (y - x) * t)):02X}" for x, y in zip(a, b))


def chart_palette(root: ET._Element) -> list[str]:
    seen: list[str] = []
    for el in root.iter(f"{_A}srgbClr"):
        anc = [local(a) for a in el.iterancestors()]
        if "ser" not in anc or "txPr" in anc:
            continue
        v = (el.get("val") or "").upper()
        if re.fullmatch(r"[0-9A-F]{6}", v) and v not in seen and v not in ("FFFFFF", "000000"):
            seen.append(v)
    return seen


def recolor_series(ser: ET._Element, hx: str) -> None:
    for holder in (ser.find(f"{_C}spPr"), ser.find(f"{_C}marker/{_C}spPr")):
        if holder is None:
            continue
        for el in list(holder.iter(f"{_A}srgbClr", f"{_A}schemeClr", f"{_A}prstClr", f"{_A}sysClr")):
            new = ET.Element(f"{_A}srgbClr", val=hx)
            for mod in el:
                if local(mod) == "alpha":
                    new.append(copy.deepcopy(mod))
            el.getparent().replace(el, new)
    for dpt in list(ser.findall(f"{_C}dPt")):
        ser.remove(dpt)


# --------------------------------------------------------------------------------------------- series visibility

MIN_LINE_PT = 2.25  # line / scatter / radar series at a 960 pt slide (PowerPoint's own default width)
GATE_THIN_LINE_PT = 1.5  # gate: a line thinner than this that is not crisp on the page is a review item
LINE_CONTRAST = 3.0  # WCAG 1.4.11 non-text contrast for lines and markers
GATE_LINE_CONTRAST = 2.5  # gate only: a full-width (>= MIN_LINE_PT) line below this is a review item
# Bars / areas are large marks with their own labels: a dark-to-light tonal ramp on a dark card (r2_saas S08 stacked
# bars at 1.3-1.7:1) is the template's design and stays; only a fill that all but vanishes into the page is changed.
FILL_CONTRAST = 1.25
CRISP_CONTRAST = 4.5  # a thin line this far from the page still reads
_LINEISH = ("lineChart", "line3DChart", "scatterChart", "radarChart", "stockChart")
_ACCENTS = ("accent1", "accent2", "accent3", "accent4", "accent5", "accent6")
_CLR_TAGS = ("srgbClr", "schemeClr", "prstClr", "sysClr", "scrgbClr", "hslClr")


def _resolve_fill(holder: Optional[ET._Element], scheme: dict[str, str]) -> Optional[tuple[str, float]]:
    """(hex, opacity) of the first fill child of `holder` (spPr / ln): opacity 0 for noFill, None when unknown."""
    if holder is None:
        return None
    from ..critic.auditor import _resolve_clr_node  # lazy: critic imports this module

    for ch in holder:
        t = local(ch)
        if t == "noFill":
            return ("000000", 0.0)
        if t == "solidFill":
            return _resolve_clr_node(ch, scheme)
        if t == "gradFill":
            stops = [c for gs in ch.iter(f"{_A}gs") if (c := _resolve_clr_node(gs, scheme))]
            if not stops:
                return None
            rgb = [round(sum(int(h[i:i + 2], 16) for h, _a in stops) / len(stops)) for i in (0, 2, 4)]
            return "".join(f"{v:02X}" for v in rgb), sum(a for _h, a in stops) / len(stops)
        if t in ("pattFill", "blipFill", "grpFill"):
            return None
    return None


def _strongest_fill(holder: Optional[ET._Element], scheme: dict[str, str]) -> Optional[tuple[str, float]]:
    """Like _resolve_fill, but a gradient that fades a bar out (34% -> 0% opacity) is judged by its most opaque stop:
    that end is what shows the bar's length (D124 sample: averaged to 17% it looked invisible, the render is clear)."""
    if holder is None:
        return None
    from ..critic.auditor import _resolve_clr_node  # lazy: critic imports this module

    for ch in holder:
        if local(ch) == "gradFill":
            stops = [c for gs in ch.iter(f"{_A}gs") if (c := _resolve_clr_node(gs, scheme))]
            return max(stops, key=lambda s: s[1]) if stops else None
        if local(ch) in ("noFill", "solidFill", "pattFill", "blipFill", "grpFill"):
            break
    return _resolve_fill(holder, scheme)


def series_mark(group_tag: str, ser: ET._Element, scheme: dict[str, str]) -> Optional[dict[str, Any]]:
    """How the series is drawn: {"kind": "line" | "marker" | "fill", "hex", "alpha", "width_pt"} (width only for
    lines, None = PowerPoint's default); None when the XML leaves the colour to the chart style."""
    sp = ser.find(f"{_C}spPr")
    ln = sp.find(f"{_A}ln") if sp is not None else None

    def _width() -> Optional[float]:
        w = ln.get("w") if ln is not None else None
        return int(w) / 12700.0 if w and w.isdigit() else None

    if group_tag in _LINEISH:
        c = _resolve_fill(ln, scheme)
        if c is not None and c[1] > 0.0:
            return {"kind": "line", "hex": clamp_hex(c[0]), "alpha": c[1], "width_pt": _width()}
        mk = ser.find(f"{_C}marker")
        sym = mk.find(f"{_C}symbol") if mk is not None else None
        if mk is None or (sym is not None and sym.get("val") == "none"):
            return None
        c = _resolve_fill(mk.find(f"{_C}spPr"), scheme)
        if c is None or c[1] <= 0.0:
            return None
        return {"kind": "marker", "hex": clamp_hex(c[0]), "alpha": c[1], "width_pt": None}
    c = _strongest_fill(sp, scheme)
    # per-point overrides (a designer's ramp: 34% -> 54% -> 74% -> 100% opacity) draw the bars too: the most
    # opaque one is what the eye reads the series by
    for dpt in ser.findall(f"{_C}dPt"):
        cd = _strongest_fill(dpt.find(f"{_C}spPr"), scheme)
        if cd is not None and (c is None or cd[1] > c[1]):
            c = cd
    if c is not None and c[1] > 0.06:
        return {"kind": "fill", "hex": clamp_hex(c[0]), "alpha": c[1], "width_pt": None}
    c = _resolve_fill(ln, scheme)  # outline-only bars / areas
    if c is not None and c[1] > 0.0:
        return {"kind": "line", "hex": clamp_hex(c[0]), "alpha": c[1], "width_pt": _width()}
    return None


def chart_own_backdrop(root: ET._Element, bg_hex: str, scheme: dict[str, str]) -> str:
    """What the series are drawn on: the page behind the frame under the chart's own (semi-transparent) fills."""
    bg = clamp_hex(bg_hex, "FFFFFF")
    for sp in (root.find(f"{_C}spPr"), root.find(f".//{_C}plotArea/{_C}spPr")):
        c = _resolve_fill(sp, scheme)
        if c is not None and c[1] > 0.05:
            bg = composite_over_hex(clamp_hex(c[0]), bg, c[1])
    return bg


def series_contrast_report(
    root: ET._Element, bg_hex: str, scheme: dict[str, str], *, slide_w_pt: float = 960.0
) -> list[dict[str, Any]]:
    """Every visible data series with its contrast on the page behind the chart: {"info", "mark", "shown",
    "contrast", "need", "width960", "thin" (rewriter target), "faint" (gate: below need, or thin and not crisp)}."""
    out: list[dict[str, Any]] = []
    bg = chart_own_backdrop(root, bg_hex, scheme)
    k = 960.0 / max(1.0, slide_w_pt)
    for info in series_infos(root):
        if info["helper"]:
            continue
        tag = local(info["group"])
        if tag in CIRCULAR_TAGS or tag in ("surfaceChart", "surface3DChart"):
            continue
        m = series_mark(tag, info["ser"], scheme)
        if m is None:
            continue
        shown = composite_over_hex(m["hex"], bg, m["alpha"])
        need = LINE_CONTRAST if m["kind"] in ("line", "marker") else FILL_CONTRAST
        cr = wcag_contrast(shown, bg)
        w960 = (m["width_pt"] * k) if m["width_pt"] is not None else MIN_LINE_PT
        thin = m["kind"] == "line" and w960 < MIN_LINE_PT - 0.05
        # gate: a line of normal width (>= 2.25 pt) reads down to 2.5:1 (D124 sample, cyan on a blue card at 2.7:1
        # is plainly visible); the rewriter still aims for `need` (3:1) when it recolours
        gate_need = GATE_LINE_CONTRAST if (m["kind"] == "line" and not thin) else need
        faint = cr < gate_need or (m["kind"] == "line" and w960 < GATE_THIN_LINE_PT and cr < CRISP_CONTRAST)
        out.append({"info": info, "mark": m, "shown": shown, "bg": bg, "contrast": cr, "need": need,
                    "width960": w960, "thin": thin, "faint": faint})
    return out


def _hue_gap(a: str, b: str) -> float:
    ha, la, sa = colorsys.rgb_to_hls(*(int(a[i:i + 2], 16) / 255.0 for i in (0, 2, 4)))
    hb, lb, sb = colorsys.rgb_to_hls(*(int(b[i:i + 2], 16) / 255.0 for i in (0, 2, 4)))
    if sa < 0.12 or sb < 0.12:  # a grey has no hue to keep: theme order decides (same pick on every chart)
        return 0.5
    d = abs(ha - hb)
    return min(d, 1.0 - d) + abs(la - lb) * 0.1


def visible_color(
    bg_hex: str, scheme: dict[str, str], need: float, *, prefer: str = "4472C4", avoid: Sequence[str] = ()
) -> str:
    """A colour that stands out from `bg_hex` by `need`: the theme accent closest in hue to `prefer` (the series'
    own colour) that passes and no other series uses, else `prefer` lightened (dark page) / darkened (light page)."""
    bg = clamp_hex(bg_hex, "FFFFFF")
    taken = [clamp_hex(a) for a in avoid]

    def _free(c: str) -> bool:  # not the same as, nor a near twin of, another series' colour
        return not any(max(abs(int(c[i:i + 2], 16) - int(t[i:i + 2], 16)) for i in (0, 2, 4)) < 40 for t in taken)

    cands = []
    for k, a in enumerate(_ACCENTS):
        hx = scheme.get(a)
        if not hx or not re.fullmatch(r"[0-9A-Fa-f]{6}", hx):
            continue
        hx = hx.upper()
        cr = wcag_contrast(hx, bg)
        if _free(hx) and cr >= need:
            cands.append((_hue_gap(hx, clamp_hex(prefer)), k, hx))
    if cands:
        return min(cands)[2]
    toward = "FFFFFF" if wcag_contrast("FFFFFF", bg) >= wcag_contrast("000000", bg) else "000000"
    for t in (0.2, 0.35, 0.5, 0.65, 0.8, 0.9):
        c = mix_hex(prefer, toward, t)
        if wcag_contrast(c, bg) >= need and _free(c):
            return c
    return mix_hex(prefer, toward, 0.9)


def _recolor_holder(holder: Optional[ET._Element], hx: str) -> None:
    if holder is None:
        return
    for el in list(holder.iter(*(f"{_A}{t}" for t in _CLR_TAGS))):
        par = el.getparent()
        if par is None or local(par) not in ("solidFill", "gs"):
            continue
        new = ET.Element(f"{_A}srgbClr", val=hx)
        for mod in el:
            if local(mod) == "alpha":
                new.append(copy.deepcopy(mod))
        par.replace(el, new)


def _set_line_width(ser: ET._Element, emu: int) -> None:
    ln = ser.find(f"{_C}spPr/{_A}ln")
    if ln is not None:
        ln.set("w", str(emu))


def ensure_series_visible(
    root: ET._Element,
    bg_hex: Optional[str],
    scheme: Optional[dict[str, str]] = None,
    *,
    slide_w_pt: float = 960.0,
    keep_colors: bool = False,
    notes: Optional[list[str]] = None,
) -> list[str]:
    """Lines at least ``MIN_LINE_PT`` wide (slide scale); a series colour fainter than ``LINE_CONTRAST`` (lines) /
    ``FILL_CONTRAST`` (bars, areas) on the page behind the chart becomes a theme accent that passes (``keep_colors``:
    the spec chose the colours, only report). Returns what changed."""
    if not bg_hex:
        return []
    return _guarded(root, _ensure_series_visible, bg_hex, dict(scheme or {}), slide_w_pt, keep_colors, notes,
                    what="线条加粗/配色对比", notes=notes, default=[])


def _ensure_series_visible(root: ET._Element, bg_hex: str, scheme: dict[str, str], slide_w_pt: float,
                           keep_colors: bool, notes: Optional[list[str]]) -> list[str]:
    changed: list[str] = []
    rep = series_contrast_report(root, bg_hex, scheme, slide_w_pt=slide_w_pt)
    used = [r["mark"]["hex"] for r in rep]
    min_emu = int(round(MIN_LINE_PT * max(1.0, slide_w_pt) / 960.0 * 12700))
    for n, r in enumerate(rep, start=1):
        ser, mark = r["info"]["ser"], r["mark"]
        if r["thin"]:
            _set_line_width(ser, min_emu)
            changed.append(f"line {n} width")
        if r["contrast"] >= r["need"]:
            continue
        if keep_colors:
            if notes is not None:
                notes.append(
                    f"第 {n} 个系列 #{mark['hex']} 在背景 #{r['bg']} 上对比度只有 {r['contrast']:.1f}（至少 {r['need']:g}），"
                    f"spec 指定了 colors 所以没改：换成 #{visible_color(r['bg'], scheme, r['need'], prefer=mark['hex'], avoid=used)} 这类亮色"
                )
            continue
        new = visible_color(r["bg"], scheme, r["need"], prefer=mark["hex"], avoid=[u for u in used if u != mark["hex"]])
        if mark["kind"] == "fill":
            recolor_series(ser, new)
        else:
            sp = ser.find(f"{_C}spPr")
            _recolor_holder(sp.find(f"{_A}ln") if sp is not None else None, new)
            _recolor_holder(ser.find(f"{_C}marker/{_C}spPr"), new)
        used = [new if u == mark["hex"] else u for u in used]
        changed.append(f"series {n} #{mark['hex']}->#{new}")
        if notes is not None:
            notes.append(
                f"第 {n} 个系列 #{mark['hex']} 在背景 #{r['bg']} 上对比度只有 {r['contrast']:.1f}，改成主题色 #{new}"
                f"（对比度 {wcag_contrast(new, r['bg']):.1f}）；想用别的颜色就在这张图写 \"colors\": [\"#…\"]"
            )
    return changed


def frame_backdrop(
    zmap: dict[str, bytes], slide_part: str, slide_root: ET._Element, frame_el: ET._Element, *, resolver: Any = None
) -> tuple[Optional[str], dict[str, str]]:
    """(hex of what the page shows behind a chart frame, the slide's theme colour slots); the hex is None when the
    frame is not on `slide_root`. Uses the gate's own backdrop resolver (critic/auditor.py), so the rewriter and the
    gate agree on what a chart is drawn on."""
    from ..critic.auditor import _BackdropResolver  # lazy: critic imports this module

    res = resolver or _BackdropResolver(zmap, "FFFFFF")
    ctx = res.slide_ctx(slide_part, slide_root)
    scheme = dict(ctx.get("scheme") or {})
    if id(frame_el) not in ctx["slide_index"]:
        return None, scheme
    return clamp_hex(res.text_backdrop(ctx, frame_el).hex, "FFFFFF"), scheme


# --------------------------------------------------------------------------------------------- number formats


def scales_percent(code: Optional[str]) -> bool:
    """True for a number format that multiplies by 100 ("0%", "0.0%"); a quoted / escaped % ('0"%"') does not."""
    s = re.sub(r'"[^"]*"', "", str(code or ""))
    s = re.sub(r"\\.", "", s)
    return "%" in s


def _shows_source_format(root: ET._Element, group: ET._Element, ser: ET._Element) -> bool:
    """Something prints this series' numbers in their source format: value labels with no format of their own (or a
    source-linked one), or a shown value axis whose format is source-linked."""
    for dl in (ser.find(f"{_C}dLbls"), group.find(f"{_C}dLbls")):
        if dl is None:
            continue
        nodes = [dl] + dl.findall(f"{_C}dLbl")
        for n in nodes:
            sv = n.find(f"{_C}showVal")
            if sv is None or sv.get("val") not in ("1", "true"):
                continue
            nf = n.find(f"{_C}numFmt")
            if nf is None:
                nf = dl.find(f"{_C}numFmt")
            if nf is None or nf.get("sourceLinked") in ("1", "true"):
                return True
    for ax in _axes(root, "valAx"):
        dl_ax = ax.find(f"{_C}delete")
        if dl_ax is not None and dl_ax.get("val") in ("1", "true"):
            continue
        nf = ax.find(f"{_C}numFmt")
        if nf is None or nf.get("sourceLinked") in ("1", "true"):
            return True
    return False


def fit_number_format(root: ET._Element) -> list[str]:
    """A percent format the template set for its fractions shows other numbers x100 (2.1 times -> 210%): axes and
    data labels of series whose values are not fractions go back to General."""
    changed: list[str] = []
    by_ax = axis_values(root)
    for ax in _axes(root, "valAx"):
        aid = ax.find(f"{_C}axId")
        info = by_ax.get(aid.get("val") if aid is not None else "", None)
        nf = ax.find(f"{_C}numFmt")
        if not info or not info["vals"] or info["percent"] or nf is None:
            continue
        if scales_percent(nf.get("formatCode")) and max(abs(v) for v in info["vals"]) > 1.5:
            nf.set("formatCode", "General")
            nf.set("sourceLinked", "0")
            changed.append("axis numFmt")
    for g, s in all_series(root):
        vals = ser_values(s)
        gr = g.find(f"{_C}grouping")
        if not vals or max(abs(v) for v in vals) <= 1.5 or (gr is not None and gr.get("val") == "percentStacked"):
            continue
        for dl in [s.find(f"{_C}dLbls"), g.find(f"{_C}dLbls")]:
            if dl is None:
                continue
            for nf in dl.iter(f"{_C}numFmt"):
                if scales_percent(nf.get("formatCode")):
                    nf.set("formatCode", "General")
                    nf.set("sourceLinked", "0")
                    changed.append("label numFmt")
        # labels without a numFmt of their own (or source-linked) show the value cache's format: D123's line chart
        # kept 「0.00%」 there and printed 168 t/day as 16800.00% (r6_waste S03)
        if _shows_source_format(root, g, s):
            for tag in ("val", "yVal"):
                for fc in s.findall(f"{_C}{tag}/{_C}numRef/{_C}numCache/{_C}formatCode"):
                    if scales_percent(fc.text):
                        fc.text = "General"
                        changed.append("value cache format")
    return changed


# --------------------------------------------------------------------------------------------- series assignment


def _same_values(a: Sequence[float], b: Sequence[float]) -> bool:
    if not a or len(a) != len(b):
        return False
    return all(abs(x - y) <= max(1e-9, 0.02 * max(abs(x), abs(y))) for x, y in zip(a, b))


def is_track(info: dict[str, Any]) -> bool:
    """A progress-bar / gauge track: an opaque helper series ("背景", "底座", "辅助") with one value repeated
    (100/100/100) that draws the empty bar or ring behind the data."""
    v = info["old_vals"]
    return bool(
        info["helper"] and info["opacity"] > 0.06 and v and min(v) > 0
        and max(v) - min(v) <= 1e-9 * max(1.0, abs(max(v)))
    )


def track_value(old: float, values: Sequence[float]) -> float:
    """The track's new full length: unchanged while the data still fits under it (percentages under a 100 track),
    1 for fractions, else the nice axis maximum of the new data."""
    vals = [abs(v) for v in values if v is not None]
    hi = max(vals) if vals else old
    if hi <= 0:
        return old
    if hi <= old and hi >= 0.1 * old:
        return old
    if hi <= 1.0:
        return 1.0
    if hi <= 100.0 and old == 100.0:
        return 100.0
    return pick_scale(0.0, hi, 5, 10)[1]


def _set_cache(holder: Optional[ET._Element], values: Sequence[Any], *, numeric: bool) -> None:
    """Write `values` into the cache of a c:cat / c:val holder (strRef/strCache, numRef/numCache or a literal)."""
    if holder is None:
        return
    cache = None
    for tag in ("numCache", "strCache", "numLit", "strLit"):
        cache = holder.find(f".//{_C}{tag}")
        if cache is not None:
            break
    if cache is None:
        return
    for pt in cache.findall(f"{_C}pt"):
        cache.remove(pt)
    pc = cache.find(f"{_C}ptCount")
    if pc is None:
        pc = ET.Element(f"{_C}ptCount")
        fc = cache.find(f"{_C}formatCode")
        if fc is not None:
            fc.addnext(pc)
        else:
            cache.insert(0, pc)
    pc.set("val", str(len(values)))
    anchor = pc
    for i, v in enumerate(values):
        pt = ET.Element(f"{_C}pt", idx=str(i))
        ET.SubElement(pt, f"{_C}v").text = _fmt(float(v)) if numeric else str(v)
        anchor.addnext(pt)
        anchor = pt


def assign_series_to_template(
    root: ET._Element,
    n_spec: int,
    spec_values: Optional[Sequence[Sequence[Any]]] = None,
    categories: Optional[Sequence[Any]] = None,
) -> tuple[list[tuple[ET._Element, int]], list[tuple[ET._Element, int]], list[str]]:
    """Pick the template series that take the spec's series 0..n_spec-1.

    Returns ``(pairs, mirrors, notes)``: ``pairs`` = (ser, spec index) for the visible series (cloned when the
    template has fewer visible series than the spec), ``mirrors`` = (helper ser, spec index) for helpers that drew
    a copy of a visible series (glow area under a line). A progress-bar / gauge track (``is_track``) stays, rescaled
    to the new data (``spec_values``) and as long as `categories`; other helpers and unused visible series go.
    On an unexpected chart shape the template is left as it was and the series are paired in XML order.
    """
    own: list[str] = []
    got = _guarded(root, _assign_series_to_template, n_spec, spec_values, categories, what="系列分配", notes=own)
    if got is None:
        sers = root.findall(f".//{_C}ser")
        return [(s, k) for k, s in enumerate(sers[:n_spec])], [], own
    return got[0], got[1], got[2] + own


def _prominent_first(
    root: ET._Element, prim: list[dict[str, Any]], n_spec: int, notes: list[str]
) -> list[dict[str, Any]]:
    """A stacked / one-category composition chart (45-智星鸿运 P24: five segments of one cylinder, the dark navy base
    first, the cyan accent third) filled with fewer series: the kept series should be the template's accent colours,
    not the base segment (r8_coffee S05: the 毛利 bars came out #12306C, all but lost on the navy page). The n_spec
    most prominent series (saturation x value) go first, in their template order; others keep theirs."""
    stacked = any(
        (g.get("val") or "") in ("stacked", "percentStacked") for g in root.iter(f"{_C}grouping")
    )
    one_cat = max((len(i.get("old_vals") or []) for i in prim), default=0) <= 1
    if not (stacked or one_cat):
        return prim

    def _prom(info: dict[str, Any]) -> float:
        hx = _first_color(info["ser"])
        if not hx or not re.fullmatch(r"[0-9A-Fa-f]{6}", hx):
            return -1.0
        r, g, b = (int(hx[k:k + 2], 16) / 255.0 for k in (0, 2, 4))
        mx, mn = max(r, g, b), min(r, g, b)
        return (0.0 if mx <= 0 else (mx - mn) / mx) * mx

    scores = [_prom(i) for i in prim]
    if max(scores) < 0:
        return prim
    keep = sorted(sorted(range(len(prim)), key=lambda k: -scores[k])[:n_spec])
    if keep == list(range(n_spec)):
        return prim
    notes.append(
        "模板是分段堆叠/单类别图，系列比模板少：沿用模板里最醒目的颜色（"
        + "、".join(f"#{_first_color(prim[k]['ser'])}" for k in keep) + "），不用底座色"
    )
    for k in keep:  # a per-point override on a one-bar series coloured that bar only: it would now pick out one bar
        for dpt in list(prim[k]["ser"].findall(f"{_C}dPt")):
            prim[k]["ser"].remove(dpt)
    return [prim[k] for k in keep] + [p for k, p in enumerate(prim) if k not in keep]


def _assign_series_to_template(
    root: ET._Element, n_spec: int, spec_values: Optional[Sequence[Sequence[Any]]], categories: Optional[Sequence[Any]]
) -> tuple[list[tuple[ET._Element, int]], list[tuple[ET._Element, int]], list[str]]:
    infos = series_infos(root)
    notes: list[str] = []
    if not infos or n_spec <= 0:
        return [], [], notes
    prim = [i for i in infos if not i["helper"]]
    helpers = [i for i in infos if i["helper"]]
    circular = any(local(i["group"]) in CIRCULAR_TAGS for i in prim)
    # Clone the last visible series for spec series the template has no slot for (never drop data silently).
    if not circular:
        palette = chart_palette(root)
        max_idx = max((int(s.find(f"{_C}idx").get("val") or 0) for _g, s in all_series(root) if s.find(f"{_C}idx") is not None), default=-1)
        max_ord = max((int(s.find(f"{_C}order").get("val") or 0) for _g, s in all_series(root) if s.find(f"{_C}order") is not None), default=-1)
        while len(prim) < n_spec:
            src = prim[-1]
            new = copy.deepcopy(src["ser"])
            max_idx += 1
            max_ord += 1
            for tag, val in (("idx", max_idx), ("order", max_ord)):
                el = new.find(f"{_C}{tag}")
                if el is not None:
                    el.set("val", str(val))
            used = {_first_color(i["ser"]) for i in prim}
            base = _first_color(src["ser"]) or "4472C4"
            pick = next((c for c in palette if c not in used), None)
            if pick is None:
                pick = _mix(base, "FFFFFF", 0.45) if sum(int(base[k:k + 2], 16) for k in (0, 2, 4)) < 420 else _mix(base, "000000", 0.35)
            recolor_series(new, pick)
            src["ser"].addnext(new)
            info = dict(src, ser=new, helper=False, old_vals=[], name="")
            prim.append(info)
            notes.append(f"模板只有 {len(prim) - 1} 个可见系列，第 {len(prim)} 个系列按同样式复制一份（颜色 #{pick}）")
    if not circular and n_spec < len(prim) and len(prim) >= 3:
        prim = _prominent_first(root, prim, n_spec, notes)
    pairs = [(i["ser"], k) for k, i in enumerate(prim[:n_spec])]
    _distinct_colors([i for i in prim[:n_spec]], root, notes)
    for i in prim[n_spec:]:
        par = i["ser"].getparent()
        if par is not None:
            par.remove(i["ser"])
    mirrors: list[tuple[ET._Element, int]] = []
    tracks: list[ET._Element] = []
    flat = [f for vs in (spec_values or []) for f in (_num(v) for v in (vs or [])) if f is not None]
    n_pts = len(categories) if categories else max((len(vs or []) for vs in (spec_values or [])), default=0)
    for h in helpers:
        target = next((k for k, p in enumerate(prim[:n_spec]) if _same_values(h["old_vals"], p["old_vals"])), None)
        if target is None and len(prim) == 1 and n_spec == 1 and local(h["group"]) in ("areaChart", "area3DChart"):
            target = 0
        if target is not None:
            mirrors.append((h["ser"], target))
        elif is_track(h):
            # the empty bar / ring behind a progress bar or gauge: keep the look, stretch it to the new scale
            tracks.append(h["ser"])
            old = h["old_vals"][0]
            if local(h["group"]) not in CIRCULAR_TAGS and n_pts:
                new = track_value(old, flat)
                _set_cache(h["ser"].find(f"{_C}val"), [new] * n_pts, numeric=True)
                if categories:
                    _set_cache(h["ser"].find(f"{_C}cat"), [str(c) for c in categories], numeric=False)
                if new != old:
                    notes.append(f"进度条底轨「{h['name'] or '背景'}」保留，长度 {old:g} 改成 {new:g} 以对齐新数据")
        else:
            par = h["ser"].getparent()
            if par is not None:
                par.remove(h["ser"])
    rebuild_legend_entries(root, {id(s) for s, _k in mirrors} | {id(s) for s in tracks})
    return pairs, mirrors, notes


def _distinct_colors(prim: list[dict[str, Any]], root: ET._Element, notes: list[str]) -> None:
    """Data series of one chart group that the template painted alike (a one-bar-per-series trick, a clone) get
    distinct colours from the chart's own palette, else a lighter / darker step of the same hue."""
    palette = chart_palette(root)
    used: list[str] = []
    for i in prim:
        if local(i["group"]) in CIRCULAR_TAGS:
            continue
        c = _first_color(i["ser"])
        if c is None:
            continue
        if c in used:
            pick = next((p for p in palette if p not in used and p != c), None)
            if pick is None:
                k = len(used)
                pick = _mix(c, "FFFFFF", 0.45) if (sum(int(c[j:j + 2], 16) for j in (0, 2, 4)) < 420) == (k % 2 == 1) else _mix(c, "000000", 0.4)
            recolor_series(i["ser"], pick)
            notes.append(f"第 {len(used) + 1} 个系列和前一个系列同色（模板原样），改成 #{pick} 以便区分")
            c = pick
        used.append(c)


def fit_legend(root: ET._Element, frame_pt: Optional[tuple[float, float]]) -> list[str]:
    """A manually placed legend keeps its place but (1) no longer squeezes an automatic plot area from the side
    (legendPos l/r -> t/b) and (2) grows to hold every entry (else PowerPoint clips the last ones)."""
    lg = root.find(f".//{_C}legend")
    if lg is None or frame_pt is None:
        return []
    ml = lg.find(f"{_C}layout/{_C}manualLayout")
    if ml is None:
        return []
    get = lambda k: _num(ml.find(f"{_C}{k}").get("val")) if ml.find(f"{_C}{k}") is not None else None  # noqa: E731
    x, y, w, h = get("x"), get("y"), get("w"), get("h")
    xm = ml.find(f"{_C}xMode")
    if None in (x, y) or (xm is not None and xm.get("val") == "factor"):
        return []
    changed: list[str] = []
    lp = lg.find(f"{_C}legendPos")
    pos = (lp.get("val") if lp is not None else "r") or "r"
    if pos in ("l", "r") and manual_plot_layout(root) is None and lp is not None:
        lp.set("val", "t" if y < 0.5 else "b")
        pos = lp.get("val")
        changed.append("legendPos")
    if w is None or h is None:
        return changed
    fw, fh = frame_pt
    sers = all_series(root)
    if any(local(g) in CIRCULAR_TAGS for g, _s in sers):
        return changed
    deleted = legend_deleted_positions(root)
    names = [ser_name(s) for k, (_g, s) in enumerate(sers) if k not in deleted]
    if not names:
        return changed
    f_pt = element_font_pt(lg, root)
    entries = [text_units(n) * f_pt + f_pt * 1.6 + 6.0 for n in names]
    if pos in ("t", "b"):
        need_w, need_h = sum(entries), f_pt * 1.5
    else:
        need_w, need_h = max(entries), f_pt * 1.45 * len(names)
    if need_w > w * fw * 1.02:
        new_w = min(0.98, need_w / fw)
        new_x = max(0.01, min(x, 0.99 - new_w))
        ml.find(f"{_C}x").set("val", f"{new_x:.6f}")
        ml.find(f"{_C}w").set("val", f"{new_w:.6f}")
        changed.append("legend w")
        if need_w > 0.98 * fw:
            need_h = f_pt * 1.5 * math.ceil(need_w / (0.98 * fw))
    if need_h > h * fh * 1.05:
        new_h = min(0.4, need_h / fh)
        ml.find(f"{_C}h").set("val", f"{new_h:.6f}")
        changed.append("legend h")
    return changed


def rebuild_legend_entries(root: ET._Element, hidden_ser_ids: set[int]) -> None:
    """Legend entries follow the series as they are now: helpers hidden, every data series shown (the template's
    deleted entries pointed at positions that moved)."""
    lg = root.find(f".//{_C}legend")
    if lg is None:
        return
    sers = all_series(root)
    if any(local(g) in CIRCULAR_TAGS for g, _s in sers):
        return  # a pie legend lists categories, not series
    old = lg.findall(f"{_C}legendEntry")
    shown_txpr = next((le.find(f"{_C}txPr") for le in old if le.find(f"{_C}txPr") is not None and le.find(f"{_C}delete") is None), None)
    for le in old:
        lg.remove(le)
    pos_el = lg.find(f"{_C}legendPos")
    anchor = pos_el
    for k, (_g, s) in enumerate(sers):
        if id(s) in hidden_ser_ids:
            le = ET.Element(f"{_C}legendEntry")
            ET.SubElement(le, f"{_C}idx", val=str(k))
            ET.SubElement(le, f"{_C}delete", val="1")
        elif shown_txpr is not None:
            le = ET.Element(f"{_C}legendEntry")
            ET.SubElement(le, f"{_C}idx", val=str(k))
            le.append(copy.deepcopy(shown_txpr))
        else:
            continue
        if anchor is not None:
            anchor.addnext(le)
        else:
            lg.insert(0, le)
        anchor = le
    shown = [s for _g, s in sers if id(s) not in hidden_ser_ids]
    if len(shown) == 0:
        lg.getparent().remove(lg)


def ensure_series_legend(root: ET._Element) -> list[str]:
    """Two or more data series need a key. A template chart drawn for one series (no legend) that now carries two
    shows bars nobody can tell apart (r7_aicc S10 / S11): add a top legend in the axis text style and lower a manual
    plot area that would run under it. Series named by their own data labels need none."""
    ch = root.find(f"{_C}chart")
    pa = plot_area(root)
    if ch is None or pa is None:
        return []
    infos = series_infos(root)
    if any(local(i["group"]) in CIRCULAR_TAGS for i in infos):
        return []
    shown = [i for i in infos if not i["helper"]]
    if len(shown) < 2:
        return []
    for dl in root.iter(f"{_C}showSerName"):
        if (dl.get("val") or "1") in ("1", "true"):
            return []
    lg = ch.find(f"{_C}legend")
    if lg is not None:
        deleted = legend_deleted_positions(root)
        if any(i["pos"] not in deleted for i in shown):
            return []
        ch.remove(lg)
    lg = ET.Element(f"{_C}legend")
    ET.SubElement(lg, f"{_C}legendPos", val="t")
    for i in infos:
        if i["helper"]:
            le = ET.SubElement(lg, f"{_C}legendEntry")
            ET.SubElement(le, f"{_C}idx", val=str(i["pos"]))
            ET.SubElement(le, f"{_C}delete", val="1")
    ET.SubElement(lg, f"{_C}overlay", val="0")
    txpr = next(
        (ax.find(f"{_C}txPr") for tag in ("catAx", "valAx", "dateAx") for ax in _axes(root, tag)
         if ax.find(f"{_C}txPr") is not None and not is_deleted(ax)),
        None,
    )
    if txpr is not None:
        tp = copy.deepcopy(txpr)
        bp = tp.find(f"{_A}bodyPr")
        if bp is not None:
            for k in ("rot", "vert"):
                bp.attrib.pop(k, None)
        lg.append(tp)
    pa.addnext(lg)
    ml = pa.find(f"{_C}layout/{_C}manualLayout")
    if ml is not None:
        y_el, h_el = ml.find(f"{_C}y"), ml.find(f"{_C}h")
        y, h = (_num(y_el.get("val")) if y_el is not None else None), (_num(h_el.get("val")) if h_el is not None else None)
        if y is not None and h is not None and y < 0.12:
            new_y = 0.12
            y_el.set("val", f"{new_y:.6f}")
            h_el.set("val", f"{max(0.3, h - (new_y - y)):.6f}")
    return ["legend added"]


# ------------------------------------------------------------------------------------------------ geometry / fonts


def _sz_of(holder: Optional[ET._Element]) -> Optional[float]:
    if holder is None:
        return None
    d = holder.find(f".//{_A}defRPr")
    if d is not None and (d.get("sz") or "").isdigit():
        return int(d.get("sz")) / 100.0
    return None


def base_font_pt(root: ET._Element) -> float:
    return _sz_of(root.find(f"{_C}txPr")) or 10.0


def element_font_pt(el: Optional[ET._Element], root: ET._Element) -> float:
    return (_sz_of(el.find(f"{_C}txPr")) if el is not None else None) or base_font_pt(root)


def is_deleted(el: Optional[ET._Element]) -> bool:
    if el is None:
        return True
    d = el.find(f"{_C}delete")
    return d is not None and (d.get("val") or "1") in ("1", "true")


def manual_plot_layout(root: ET._Element) -> Optional[dict[str, float]]:
    ml = root.find(f".//{_C}plotArea/{_C}layout/{_C}manualLayout")
    if ml is None:
        return None
    out: dict[str, float] = {}
    for k in ("x", "y", "w", "h"):
        el = ml.find(f"{_C}{k}")
        if el is not None and _num(el.get("val")) is not None:
            out[k] = float(el.get("val"))
    tgt = ml.find(f"{_C}layoutTarget")
    out["inner"] = 1.0 if (tgt is not None and tgt.get("val") == "inner") else 0.0
    return out if all(k in out for k in ("x", "y", "w", "h")) else None


def _axes(root: ET._Element, tag: str) -> list[ET._Element]:
    pa = plot_area(root)
    return pa.findall(f"{_C}{tag}") if pa is not None else []


def _ax_pos(ax: ET._Element) -> str:
    p = ax.find(f"{_C}axPos")
    return (p.get("val") if p is not None else "l") or "l"


def plot_box_pt(root: ET._Element, frame_w: float, frame_h: float) -> tuple[float, float]:
    """Estimated inner plot width / height in pt."""
    ml = manual_plot_layout(root)
    cat_axes = [a for a in _axes(root, "catAx") + _axes(root, "dateAx") if not is_deleted(a)]
    val_axes = [a for a in _axes(root, "valAx") if not is_deleted(a)]
    if ml is not None and ml.get("inner"):
        return ml["w"] * frame_w, ml["h"] * frame_h
    w, h = frame_w * 0.94, frame_h * 0.92
    if ml is not None:
        w, h = ml["w"] * frame_w, ml["h"] * frame_h
    for ax in cat_axes + val_axes:
        f = element_font_pt(ax, root)
        if _ax_pos(ax) in ("b", "t"):
            h -= f * 1.45 + 4
        else:
            w -= f * 3.2 + 4
        if ax.find(f"{_C}title") is not None:
            if _ax_pos(ax) in ("b", "t"):
                h -= f * 1.4
            else:
                w -= f * 1.4
    if ml is None:
        title = root.find(f"{_C}chart/{_C}title")
        atd = root.find(f"{_C}chart/{_C}autoTitleDeleted")
        if title is not None and not (atd is not None and atd.get("val") in ("1", "true")):
            h -= 22
        lg = root.find(f".//{_C}legend")
        if lg is not None and lg.find(f"{_C}layout/{_C}manualLayout") is None:
            lp = lg.find(f"{_C}legendPos")
            pos = (lp.get("val") if lp is not None else "r") or "r"
            if pos in ("t", "b"):
                h -= element_font_pt(lg, root) * 1.6 + 4
            else:
                w -= frame_w * 0.22
    return max(10.0, w), max(10.0, h)


def enforce_font_floor(root: ET._Element, *, slide_w_pt: float = 960.0, floor_pt: float = MIN_CHART_PT) -> int:
    """Raise axis / data-label / legend text below `floor_pt` (at a 960 pt slide) to the floor. Returns the count."""
    floor_sz = int(math.ceil(floor_pt * max(1.0, slide_w_pt) / 960.0 * 100.0 / 50.0) * 50)
    n = 0
    holders: list[ET._Element] = []
    pa = plot_area(root)
    if pa is not None:
        for ax in pa:
            if local(ax) in ("catAx", "valAx", "dateAx", "serAx") and not is_deleted(ax):
                holders.append(ax.find(f"{_C}txPr"))
        holders += [dl.find(f"{_C}txPr") for dl in pa.iter(f"{_C}dLbls", f"{_C}dLbl") if not is_deleted(dl)]
    lg = root.find(f".//{_C}legend")
    if lg is not None:
        holders.append(lg.find(f"{_C}txPr"))
        holders += [le.find(f"{_C}txPr") for le in lg.findall(f"{_C}legendEntry")]
    holders.append(root.find(f"{_C}txPr"))
    for h in holders:
        if h is None:
            continue
        for d in h.iter(f"{_A}defRPr", f"{_A}rPr"):
            sz = d.get("sz")
            if sz and sz.isdigit() and int(sz) < floor_sz:
                d.set("sz", str(floor_sz))
                n += 1
    return n


# ------------------------------------------------------------------------------------------------ value axes


def nice_step(raw: float) -> float:
    if raw <= 0 or not math.isfinite(raw):
        return 1.0
    mag = 10 ** math.floor(math.log10(raw))
    for m in (1.0, 2.0, 2.5, 5.0, 10.0):
        if m * mag >= raw * 0.999:
            return m * mag
    return 10.0 * mag


def _fmt(v: float) -> str:
    s = f"{v:.10g}"
    return s


def axis_values(root: ET._Element) -> dict[str, dict[str, Any]]:
    """axId -> {"vals": [...], "length": bar/area?, "percent": percentStacked?} from the series plotted on it."""
    out: dict[str, dict[str, Any]] = {}
    for g in chart_groups(root):
        t = local(g)
        if t in CIRCULAR_TAGS:
            continue
        gr = g.find(f"{_C}grouping")
        grouping = (gr.get("val") if gr is not None else "standard") or "standard"
        sers = [ser_values(s) for s in g.findall(f"{_C}ser")]
        sers = [v for v in sers if v]
        if not sers:
            continue
        if grouping == "stacked":
            n = max(len(v) for v in sers)
            pos = [sum(max(0.0, v[i]) for v in sers if i < len(v)) for i in range(n)]
            neg = [sum(min(0.0, v[i]) for v in sers if i < len(v)) for i in range(n)]
            vals = pos + [x for x in neg if x < 0]
        else:
            vals = [x for v in sers for x in v]
        # bars / areas drawn from the baseline need a zero axis; a transparent glow area under a line does not
        drawn_length = t in ("barChart", "bar3DChart", "areaChart", "area3DChart") and any(
            series_opacity(t, s) > 0.06 for s in g.findall(f"{_C}ser")
        )
        for a in g.findall(f"{_C}axId"):
            d = out.setdefault(a.get("val") or "", {"vals": [], "length": False, "percent": False})
            d["vals"].extend(vals)
            d["length"] = d["length"] or drawn_length
            d["percent"] = d["percent"] or grouping == "percentStacked"
    # A visible axis whose own group lost its series (a twin of the helper's axis) shows the same numbers.
    every = [v for d in out.values() for v in d["vals"]]
    if every:
        for ax in _axes(root, "valAx"):
            aid = ax.find(f"{_C}axId")
            key = aid.get("val") if aid is not None else ""
            if key not in out or not out[key]["vals"]:
                out[key] = {"vals": list(every), "length": any(d["length"] for d in out.values()), "percent": False}
    return out


def _scaling_child(sc: ET._Element, tag: str) -> Optional[ET._Element]:
    return sc.find(f"{_C}{tag}")


def _set_scaling(sc: ET._Element, tag: str, val: Optional[float]) -> None:
    old = sc.find(f"{_C}{tag}")
    if val is None:
        if old is not None:
            sc.remove(old)
        return
    if old is None:
        old = ET.Element(f"{_C}{tag}")
        # CT_Scaling order: logBase, orientation, max, min, extLst
        if tag == "max":
            after = sc.find(f"{_C}orientation")
            before = sc.find(f"{_C}min")
        else:
            after = sc.find(f"{_C}max") if sc.find(f"{_C}max") is not None else sc.find(f"{_C}orientation")
            before = None
        if before is not None:
            before.addprevious(old)
        elif after is not None:
            after.addnext(old)
        else:
            ext = sc.find(f"{_C}extLst")
            if ext is not None:
                ext.addprevious(old)
            else:
                sc.append(old)
    old.set("val", _fmt(val))


_VALAX_AFTER_MAJOR = ("minorUnit", "dispUnits", "extLst")


def _set_axis_unit(ax: ET._Element, tag: str, val: Optional[float]) -> None:
    old = ax.find(f"{_C}{tag}")
    if val is None:
        if old is not None:
            ax.remove(old)
        return
    if old is None:
        old = ET.Element(f"{_C}{tag}")
        follow = (_VALAX_AFTER_MAJOR if tag == "majorUnit" else ("dispUnits", "extLst"))
        nxt = next((ch for ch in ax if local(ch) in follow), None)
        if nxt is not None:
            nxt.addprevious(old)
        else:
            ax.append(old)
    old.set("val", _fmt(val))


_DISP_UNITS = {
    "hundreds": 1e2, "thousands": 1e3, "tenThousands": 1e4, "hundredThousands": 1e5, "millions": 1e6,
    "tenMillions": 1e7, "hundredMillions": 1e8, "billions": 1e9, "trillions": 1e12,
}


def axis_scale(ax: ET._Element) -> dict[str, Optional[float]]:
    sc = ax.find(f"{_C}scaling")
    get = lambda el: _num(el.get("val")) if el is not None else None  # noqa: E731
    return {
        "max": get(sc.find(f"{_C}max")) if sc is not None else None,
        "min": get(sc.find(f"{_C}min")) if sc is not None else None,
        "major": get(ax.find(f"{_C}majorUnit")),
        "log": get(sc.find(f"{_C}logBase")) if sc is not None else None,
    }


def max_intervals(span_pt: float, f_pt: float, horizontal: bool) -> int:
    """How many tick intervals an axis of `span_pt` holds with `f_pt` labels (vertical: ~1.6 lines per label)."""
    per = (f_pt * 4.2) if horizontal else (f_pt * 1.6)
    return max(1, min(10, int(span_pt // per)))


def pick_scale(lo: float, hi: float, target: int, max_int: int) -> tuple[float, float, float]:
    """(axis_min, axis_max, majorUnit) on nice steps: at most `max_int` intervals, close to `target`, little
    empty headroom above the data."""
    best: Optional[tuple[float, tuple[float, float, float]]] = None
    rng = max(hi - lo, abs(hi) * 1e-6, 1e-12)
    for t in range(1 if max_int <= 1 else 2, max(1, max_int) + 1):
        step = nice_step(rng / t)
        a_min = math.floor(lo / step + 1e-9) * step
        a_max = math.ceil(hi / step - 1e-9) * step
        if a_max <= a_min:
            a_max = a_min + step
        n_int = int(round((a_max - a_min) / step))
        if n_int > max(1, max_int):
            continue
        fill = (hi - a_min) / (a_max - a_min)
        score = fill - 0.06 * abs(n_int - target)
        if best is None or score > best[0] + 1e-9:
            best = (score, (a_min, a_max, step))
    if best is None:
        step = nice_step(rng)
        return math.floor(lo / step) * step, math.ceil(hi / step) * step or step, step
    return best[1]


def effective_ticks(
    lo: float, hi: float, scale: dict[str, Optional[float]], length: bool, *, office_auto_min: bool = False
) -> Optional[tuple[float, float, int]]:
    """(axis_min, axis_max, number of tick labels) for an axis with an explicit majorUnit, else None.

    ``office_auto_min``: model how PowerPoint draws an axis without a fixed minimum (the gate judges the drawn
    chart); the rewriter leaves it off so a narrow bar range is rescaled from a zero baseline."""
    major = scale.get("major")
    if not major or major <= 0:
        return None
    if scale.get("min") is not None:
        a_min = scale["min"]
    elif office_auto_min and lo > 0 and hi > 0 and (hi - lo) < hi / 6.0:
        # PowerPoint / Excel auto minimum: positive data spanning under 1/6 of its maximum does not start at zero
        # (0.762..0.785 with step 0.01 draws 0.75..0.79, five ticks, not eighty).
        a_min = max(0.0, math.floor((lo - (hi - lo) / 2.0) / major) * major)
    else:
        a_min = 0.0 if (length or lo >= 0) and lo >= 0 else math.floor(lo / major) * major
    a_max = scale["max"] if scale.get("max") is not None else max(a_min + major, math.ceil(hi / major) * major)
    n = int(math.floor((a_max - a_min) / major + 1e-9)) + 1
    return a_min, a_max, n


def _percent_axis_title(ax: ET._Element) -> bool:
    """The value axis is titled as a percentage ("%", "百分比", "占比 (%)")."""
    t = ax.find(f"{_C}title")
    if t is None:
        return False
    txt = "".join(x.text or "" for x in t.iter(f"{_A}t"))
    return bool(re.search(r"%|％|百分", txt))


def fit_value_axes(root: ET._Element, *, frame_pt: Optional[tuple[float, float]] = None) -> list[str]:
    """Recompute value-axis scaling the template fixed for other numbers. Returns what changed."""
    changed: list[str] = []
    by_ax = axis_values(root)
    fw, fh = frame_pt if frame_pt else (360.0, 220.0)
    plot_w, plot_h = plot_box_pt(root, fw, fh)
    recomputed: list[tuple[ET._Element, list[float], tuple[float, float, float]]] = []
    for ax in _axes(root, "valAx"):
        aid_el = ax.find(f"{_C}axId")
        info = by_ax.get(aid_el.get("val") if aid_el is not None else "", None)
        if not info or not info["vals"] or info["percent"]:
            continue
        vals = info["vals"]
        lo, hi = min(vals), max(vals)
        sc = ax.find(f"{_C}scaling")
        if sc is None:
            continue
        # logBase on data with zero / negatives or under one decade
        lb = sc.find(f"{_C}logBase")
        if lb is not None and (lo <= 0 or (hi / max(lo, 1e-12)) < 10):
            sc.remove(lb)
            changed.append("logBase")
        # display units larger than the data ("千" on 0..800)
        du = ax.find(f"{_C}dispUnits")
        if du is not None:
            bu = du.find(f"{_C}builtInUnit")
            cu = du.find(f"{_C}custUnit")
            div = _DISP_UNITS.get(bu.get("val") or "", 0.0) if bu is not None else (_num(cu.get("val")) or 0.0) if cu is not None else 0.0
            if div and max(abs(lo), abs(hi)) < div:
                ax.remove(du)
                changed.append("dispUnits")
        scale = axis_scale(ax)
        horizontal = _ax_pos(ax) in ("b", "t")
        f_pt = element_font_pt(ax, root)
        span_pt = plot_w if horizontal else plot_h
        max_int = max_intervals(span_pt, f_pt, horizontal)
        eff = effective_ticks(lo, hi, scale, info["length"])
        need = False
        if eff is not None:
            a_min, a_max, n_t = eff
            n_int = n_t - 1
            if n_int > max_int or n_int < min(2, max_int) or a_max < hi - 1e-9 or a_min > lo + 1e-9:
                need = True
        if not need and not info["length"] and lo > 0 and lo >= 0.5 * hi:
            # Lines only (a transparent helper area does not count) whose values all sit in the top half: a zero
            # baseline (fixed by the template / fix_value_axis_scaling, or Office's auto minimum) flattens the trend.
            cur_min = scale.get("min")
            if (cur_min is not None and cur_min <= 0) or (cur_min is None and (hi - lo) >= hi / 6.0):
                need = True
        pct_title = _percent_axis_title(ax)
        if not need and pct_title and lo >= 0 and hi <= 100.0 and (scale.get("max") is None or scale["max"] > 100.0):
            # a "%" axis over shares (0..98) must not run to 120 (r7_thesis accuracy chart)
            need = True
        if not need:
            continue
        tpl_int = None
        if scale.get("max") is not None and scale.get("min") is not None and scale.get("major"):
            tpl_int = int(round((scale["max"] - scale["min"]) / scale["major"]))
        target = max(1, min(max_int, tpl_int or 5))
        base_lo = 0.0 if lo >= 0 and (info["length"] or lo < 0.5 * hi) else lo
        if hi <= base_lo:
            hi = base_lo + (abs(base_lo) or 1.0)
        a_min, a_max, step = pick_scale(min(base_lo, lo), hi, target, max_int)
        if pct_title and lo >= 0 and hi <= 100.0 and a_max > 100.0:
            a_max = 100.0
            step = next((st for st in (20.0, 25.0, 10.0, 50.0) if (a_max - a_min) / st <= max_int
                         and abs((a_max - a_min) / st - round((a_max - a_min) / st)) < 1e-9), step)
        _set_scaling(sc, "max", a_max)
        _set_scaling(sc, "min", a_min)
        _set_axis_unit(ax, "majorUnit", step)
        _set_axis_unit(ax, "minorUnit", None)
        recomputed.append((ax, vals, (a_min, a_max, step)))
        changed.append(f"axis {a_min:g}..{a_max:g} step {step:g}")
    # Hidden twin axes (a line on a hidden secondary axis over a helper on the visible one) follow the visible scale.
    if recomputed:
        for ax in _axes(root, "valAx"):
            if not is_deleted(ax) or any(ax is r[0] for r in recomputed):
                continue
            aid_el = ax.find(f"{_C}axId")
            info = by_ax.get(aid_el.get("val") if aid_el is not None else "", None)
            if not info or not info["vals"]:
                continue
            for _vax, _vals, (a_min, a_max, step) in recomputed:
                if a_min <= min(info["vals"]) and max(info["vals"]) <= a_max:
                    sc = ax.find(f"{_C}scaling")
                    if sc is not None:
                        _set_scaling(sc, "max", a_max)
                        _set_scaling(sc, "min", a_min)
                        _set_axis_unit(ax, "majorUnit", step)
                        _set_axis_unit(ax, "minorUnit", None)
                        changed.append("twin axis")
                    break
    return changed


# ------------------------------------------------------------------------------------------------ category axis


def _common_prefix(labels: Sequence[str]) -> str:
    if not labels:
        return ""
    p = labels[0]
    for s in labels[1:]:
        while p and not s.startswith(p):
            p = p[:-1]
    return p


def shorter_labels(labels: Sequence[str], max_units: float) -> list[str]:
    """A suggestion for labels that fit `max_units` em: drop a shared prefix ("2025Q1", "2025Q2" -> "Q1", "Q2"),
    else keep the head of each label."""
    if labels and all(re.match(r"^(?:19|20)\d{2}", s) for s in labels):
        cut = [s[2:] for s in labels]
        if all(text_units(s) <= max_units for s in cut):
            return cut
    pre = _common_prefix(labels)
    def _splits(s: str) -> bool:  # the cut would fall inside an ASCII number or word ("202|5", "Mo|del")
        a, b = pre[-1], s[len(pre)]
        return a.isascii() and b.isascii() and a.isalnum() and b.isalnum() and a.isdigit() == b.isdigit()

    while pre and any(len(s) > len(pre) and _splits(s) for s in labels):
        pre = pre[:-1]
    if len(pre) >= 2 and all(len(s) > len(pre) for s in labels):
        cut = [s[len(pre):] for s in labels]
        if all(text_units(s) <= max_units for s in cut):
            return cut
    out = []
    for s in labels:
        acc = ""
        for ch in s:
            if text_units(acc + ch) > max_units:
                break
            acc += ch
        out.append(acc or s[:1])
    return out


def category_slot(root: ET._Element, n_cats: int, frame_pt: tuple[float, float]) -> Optional[tuple[ET._Element, float, float, bool]]:
    """(catAx, slot width pt, font pt, horizontal axis) for the first visible category axis."""
    for ax in _axes(root, "catAx") + _axes(root, "dateAx"):
        if is_deleted(ax):
            continue
        horizontal = _ax_pos(ax) in ("b", "t")
        pw, ph = plot_box_pt(root, *frame_pt)
        span = pw if horizontal else ph
        return ax, span / max(1, n_cats), element_font_pt(ax, root), horizontal
    return None


def label_rotation(ax: ET._Element) -> int:
    bp = ax.find(f"{_C}txPr/{_A}bodyPr")
    try:
        return int(bp.get("rot") or 0) if bp is not None else 0
    except ValueError:
        return 0


def _axis_txpr(ax: ET._Element) -> ET._Element:
    tx = ax.find(f"{_C}txPr")
    if tx is None:
        tx = ET.Element(f"{_C}txPr")
        ET.SubElement(tx, f"{_A}bodyPr")
        ET.SubElement(tx, f"{_A}lstStyle")
        p = ET.SubElement(tx, f"{_A}p")
        ppr = ET.SubElement(p, f"{_A}pPr")
        ET.SubElement(ppr, f"{_A}defRPr")
        ET.SubElement(p, f"{_A}endParaRPr", lang="zh-CN")
        nxt = next((ch for ch in ax if local(ch) in ("crossAx", "crosses", "crossesAt", "auto", "lblAlgn", "lblOffset")), None)
        if nxt is not None:
            nxt.addprevious(tx)
        else:
            ax.append(tx)
    if tx.find(f"{_A}bodyPr") is None:
        tx.insert(0, ET.Element(f"{_A}bodyPr"))
    if tx.find(f".//{_A}defRPr") is None:
        p = tx.find(f"{_A}p")
        if p is None:
            p = ET.SubElement(tx, f"{_A}p")
        ppr = p.find(f"{_A}pPr")
        if ppr is None:
            ppr = ET.Element(f"{_A}pPr")
            p.insert(0, ppr)
        ET.SubElement(ppr, f"{_A}defRPr")
    return tx


def fit_category_axis(
    root: ET._Element, cats: Sequence[str], *, frame_pt: Optional[tuple[float, float]] = None, slide_w_pt: float = 960.0,
) -> list[str]:
    """Category labels that run into each other: first a smaller type size (never under the floor, at most -25%),
    then, with three or more categories, a 45 degree turn; a note always quotes shorter labels to copy."""
    notes: list[str] = []
    if not cats or frame_pt is None:
        return notes
    got = category_slot(root, len(cats), frame_pt)
    if got is None:
        return notes
    ax, slot, f_pt, horizontal = got
    if not horizontal or label_rotation(ax) != 0:
        return notes
    units = max(text_units(c) for c in cats)
    widest = units * f_pt
    if (units + LABEL_GAP_EM) * f_pt <= slot:
        return notes
    for skip in ("tickLblSkip", "tickMarkSkip"):
        el = ax.find(f"{_C}{skip}")
        if el is not None:
            ax.remove(el)
    floor_pt = MIN_CHART_PT * max(1.0, slide_w_pt) / 960.0
    fit_pt = math.floor(slot / (units + LABEL_GAP_EM) * 2.0) / 2.0
    tx = _axis_txpr(ax)
    if fit_pt >= max(floor_pt, f_pt * 0.75):
        for d in tx.iter(f"{_A}defRPr"):
            d.set("sz", str(int(fit_pt * 100)))
        return notes
    fit_units = max(2.0, slot / max(1.0, f_pt) - LABEL_GAP_EM)
    short = shorter_labels(list(cats), fit_units)
    timeish = sum(1 for c in cats if is_time_label(str(c))) >= max(2, math.ceil(0.75 * len(cats)))
    if timeish and len(cats) >= 5 and local(ax) == "catAx":
        # Periods in order (1月 3月 … 10月): label every k-th, keep every point drawn; turning them 45 degrees
        # would eat the height of a small chart.
        skip = max(2, int(math.ceil((units + LABEL_GAP_EM) * f_pt / max(1.0, slot))))
        _set_tick_skip(ax, skip)
        notes.append(
            f"类别标签最宽约 {widest:.0f}pt，每类只有 {slot:.0f}pt：时间轴已改成每 {skip} 个标一次（数据点都画出）；"
            f"想全部标出就换图框更大的版式或减少期数"
        )
        return notes
    meaningful = all(
        not (s != c and re.fullmatch(r"[\d.\-/]+", s) and not re.fullmatch(r"[\d.\-/]+", str(c)))
        for s, c in zip(short, cats)
    ) and all(len(s) >= min(2, len(str(c))) for s, c in zip(short, cats))  # "春山新芽" -> "春" says nothing
    if len(cats) >= 3:
        bp = tx.find(f"{_A}bodyPr")
        bp.set("rot", "-2700000")
        bp.set("vert", "horz")
        if bp.get("vertOverflow") == "ellipsis":
            bp.set("vertOverflow", "overflow")
        done = "已斜放 45°；想横排就"
    else:
        small = max(floor_pt, f_pt * 0.75)
        if small < f_pt:
            for d in tx.iter(f"{_A}defRPr"):
                d.set("sz", str(int(math.floor(small * 2.0) / 2.0 * 100)))
        done = "字号已降到下限仍放不下，请"
    example = (
        f"例如 \"categories\": {json.dumps(short, ensure_ascii=False)}" if meaningful
        else f"每个不超过 {max(1, int(fit_units))} 个字，或减少类别 / 换图框更大的版式"
    )
    notes.append(f"类别标签最宽约 {widest:.0f}pt，每类只有 {slot:.0f}pt，{done}把 categories 改短，{example}")
    return notes


_CATAX_AFTER_SKIP = ("tickMarkSkip", "noMultiLvlLbl", "extLst")


def _set_tick_skip(ax: ET._Element, skip: int) -> None:
    old = ax.find(f"{_C}tickLblSkip")
    if old is None:
        old = ET.Element(f"{_C}tickLblSkip")
        nxt = next((ch for ch in ax if local(ch) in _CATAX_AFTER_SKIP), None)
        if nxt is not None:
            nxt.addprevious(old)
        else:
            ax.append(old)
    old.set("val", str(int(skip)))


def tick_skip(ax: ET._Element) -> int:
    el = ax.find(f"{_C}tickLblSkip")
    try:
        return max(1, int(el.get("val") or 1)) if el is not None else 1
    except ValueError:
        return 1


def ensure_label_room(root: ET._Element, frame_pt: Optional[tuple[float, float]], sides: str = "bl") -> list[str]:
    """A manual inner plot layout keeps room below ('b') / left of ('l') the plot for the tick labels it shows."""
    if frame_pt is None:
        return []
    ml_el = root.find(f".//{_C}plotArea/{_C}layout/{_C}manualLayout")
    ml = manual_plot_layout(root)
    if ml_el is None or ml is None or not ml.get("inner"):
        return []
    fw, fh = frame_pt
    changed: list[str] = []
    for ax in _axes(root, "catAx") + _axes(root, "dateAx") + _axes(root, "valAx"):
        if is_deleted(ax):
            continue
        tlp = ax.find(f"{_C}tickLblPos")
        if tlp is not None and tlp.get("val") == "none":
            continue
        f_pt = element_font_pt(ax, root)
        pos = _ax_pos(ax)
        if pos == "b" and "b" in sides:
            rot = label_rotation(ax)
            labels = [cache_values(s.find(f"{_C}cat")) for _g, s in all_series(root)]
            longest = max((text_units(c) for c in (labels[0] if labels else [])), default=2.0) * f_pt
            need = (longest * 0.72 + f_pt if rot else f_pt * 1.45) + 3.0
            room = (1.0 - ml["y"] - ml["h"]) * fh
            if room < need:
                new_h = ml["h"] - (need - room) / fh
                if new_h >= 0.45:
                    ml_el.find(f"{_C}h").set("val", f"{new_h:.6f}")
                    ml["h"] = new_h
                    changed.append("plot h")
        elif pos == "l" and local(ax) == "valAx" and "l" in sides:
            sc = axis_scale(ax)
            nf = ax.find(f"{_C}numFmt")
            comma = 1 if (nf is not None and "," in (nf.get("formatCode") or "")) else 0
            longest_num = max(len(_fmt(abs(v))) for v in (sc.get("max") or 0.0, sc.get("min") or 0.0)) + comma
            need = longest_num * 0.52 * f_pt + 4.0 + (f_pt * 1.2 if ax.find(f"{_C}title") is not None else 0.0)
            room = ml["x"] * fw
            if room < need * 0.9:
                delta = (need - room) / fw
                if ml["w"] - delta >= 0.45:
                    ml_el.find(f"{_C}x").set("val", f"{ml['x'] + delta:.6f}")
                    ml_el.find(f"{_C}w").set("val", f"{ml['w'] - delta:.6f}")
                    ml["x"] += delta
                    ml["w"] -= delta
                    changed.append("plot x")
    return changed


# ------------------------------------------------------------------------------------------------ auto chart type

_TIME_RE = re.compile(
    r"^(?:"
    r"(?:19|20)\d{2}(?:年度?)?(?:[EFPeft]|年?[QqHh][1-4]|年?[上下]半年|年?\d{1,2}月(?:份)?|[-/.]\d{1,2}(?:[-/.]\d{1,2})?|E|F)?"
    r"|(?:19|20)?\d{2}[QqHh][1-4]|[QqHh][1-4]|\d{1,2}月(?:份)?|\d{1,2}\s*[-~～—–]\s*\d{1,2}月"
    r"|第?[一二三四1-4]季度|[一二三四]季度|[上下]半年|第\d{1,2}(?:周|月|天|日|年)|\d{1,2}(?:日|号|周)"
    r"|(?:19|20)\d{2}\s*[-~～—–]\s*(?:19|20)?\d{2}[EFef]?"
    r"|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?(?:\s*\d{2,4})?"
    r"|(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*|周[一二三四五六日天]|星期[一二三四五六日天]"
    r"|(?:epoch|step|round|iter)\s*\d+|第\s*\d+\s*(?:轮|期|代|次)"
    r")$",
    re.IGNORECASE,
)


def is_time_label(s: str) -> bool:
    return bool(_TIME_RE.match(str(s or "").strip()))


def data_shape(categories: Sequence[Any], series: Sequence[dict[str, Any]], unit: str = "") -> str:
    """'time' (ordered periods), 'share' (one series of parts adding up to ~100% / 1), 'two_measures' (two series
    of very different size) or 'category' (comparison across named categories)."""
    cats = [str(c).strip() for c in categories or []]
    vals = [[f for f in (_num(v) for v in (s.get("values") or [])) if f is not None] for s in series or []]
    vals = [v for v in vals if v]
    if not vals:
        return "category"
    if cats and len(cats) >= 2 and sum(1 for c in cats if is_time_label(c)) >= max(2, math.ceil(0.75 * len(cats))):
        return "time"
    if len(vals) == 1 and 2 <= len(vals[0]) <= 8 and all(v >= 0 for v in vals[0]):
        tot = sum(vals[0])
        if abs(tot - 100.0) <= 3.0 or abs(tot - 1.0) <= 0.03:
            return "share"
    if len(vals) == 2:
        m0, m1 = max(abs(x) for x in vals[0]), max(abs(x) for x in vals[1])
        if min(m0, m1) > 0 and max(m0, m1) / min(m0, m1) >= 8.0:
            return "two_measures"
    return "category"


def native_kind(root: ET._Element) -> str:
    """'circular' / 'line' / 'bar' / 'other' from the template's visible data series."""
    infos = [i for i in series_infos(root) if not i["helper"]]
    tags = [local(i["group"]) for i in infos] or [local(g) for g in chart_groups(root)]
    if not tags:
        return "other"
    if any(t in BAR_TAGS for t in tags):
        return "bar"
    if all(t in CIRCULAR_TAGS for t in tags):
        return "circular"
    if all(t in LINE_TAGS for t in tags):
        return "line"
    return "other"


def template_fits_data(kind: str, shape: str, n_series: int) -> bool:
    if kind == "circular":
        return shape == "share" and n_series == 1
    if kind == "line":
        return shape in ("time", "two_measures")
    return True


def _new_ax(tag: str, ax_id: str, cross_id: str, pos: str, txpr: Optional[ET._Element], grid_clr: Optional[str]) -> ET._Element:
    ax = ET.Element(f"{_C}{tag}")
    ET.SubElement(ax, f"{_C}axId", val=ax_id)
    sc = ET.SubElement(ax, f"{_C}scaling")
    ET.SubElement(sc, f"{_C}orientation", val="minMax")
    ET.SubElement(ax, f"{_C}delete", val="0")
    ET.SubElement(ax, f"{_C}axPos", val=pos)
    if tag == "valAx" and grid_clr:
        mg = ET.SubElement(ax, f"{_C}majorGridlines")
        sp = ET.SubElement(mg, f"{_C}spPr")
        ln = ET.SubElement(sp, f"{_A}ln", w="6350")
        sf = ET.SubElement(ln, f"{_A}solidFill")
        clr = ET.SubElement(sf, f"{_A}srgbClr", val=grid_clr)
        ET.SubElement(clr, f"{_A}alpha", val="25000")
    ET.SubElement(ax, f"{_C}numFmt", formatCode="General", sourceLinked="1")
    ET.SubElement(ax, f"{_C}majorTickMark", val="none")
    ET.SubElement(ax, f"{_C}minorTickMark", val="none")
    ET.SubElement(ax, f"{_C}tickLblPos", val="nextTo")
    sp = ET.SubElement(ax, f"{_C}spPr")
    ln = ET.SubElement(sp, f"{_A}ln", w="6350")
    if tag == "catAx" and grid_clr:
        sf = ET.SubElement(ln, f"{_A}solidFill")
        clr = ET.SubElement(sf, f"{_A}srgbClr", val=grid_clr)
        ET.SubElement(clr, f"{_A}alpha", val="45000")
    else:
        ET.SubElement(ln, f"{_A}noFill")
    if txpr is not None:
        ax.append(copy.deepcopy(txpr))
    ET.SubElement(ax, f"{_C}crossAx", val=cross_id)
    ET.SubElement(ax, f"{_C}crosses", val="autoZero")
    if tag == "catAx":
        ET.SubElement(ax, f"{_C}auto", val="1")
        ET.SubElement(ax, f"{_C}lblAlgn", val="ctr")
        ET.SubElement(ax, f"{_C}lblOffset", val="100")
        ET.SubElement(ax, f"{_C}noMultiLvlLbl", val="0")
    else:
        ET.SubElement(ax, f"{_C}crossBetween", val="between")
    return ax


def _text_txpr(root: ET._Element, src_group: ET._Element) -> tuple[Optional[ET._Element], Optional[str]]:
    """A txPr for new axes in the template's text colour / font, and that colour (for gridlines)."""
    cand = [dl.find(f"{_C}txPr") for dl in src_group.iter(f"{_C}dLbls")] + [
        ax.find(f"{_C}txPr") for ax in _axes(root, "catAx") + _axes(root, "valAx")
    ] + [root.find(f".//{_C}legend/{_C}txPr"), root.find(f"{_C}txPr")]
    src = next((c for c in cand if c is not None), None)
    clr = None
    if src is not None:
        el = src.find(f".//{_A}defRPr/{_A}solidFill/{_A}srgbClr")
        clr = (el.get("val") or "").upper() if el is not None else None
        src = copy.deepcopy(src)
        bp = src.find(f"{_A}bodyPr")
        if bp is not None:
            for k in list(bp.attrib):
                if k in ("rot", "vert"):
                    del bp.attrib[k]
        d = src.find(f".//{_A}defRPr")
        if d is not None:
            d.set("b", "0")
            if not (d.get("sz") or "").isdigit():
                d.set("sz", "1000")
    return src, clr or "595959"


def convert_to_bar(root: ET._Element, *, horizontal: bool = False) -> bool:
    """Turn the template's pie / doughnut / line / area chart into a clustered bar (horizontal) or column chart in
    its own colours, text style and 2D / 3D look. Returns False when there is nothing to convert."""
    pa = plot_area(root)
    groups = chart_groups(root)
    data = [i for i in series_infos(root) if not i["helper"]]
    if pa is None or not groups or not data:
        return False
    src_group = data[0]["group"]
    src_tag = local(src_group)
    if src_tag in BAR_TAGS:
        return False
    is3d = src_tag in _THREE_D
    circular = src_tag in CIRCULAR_TAGS
    txpr, txt_clr = _text_txpr(root, src_group)
    new = ET.Element(f"{_C}{'bar3DChart' if is3d else 'barChart'}")
    ET.SubElement(new, f"{_C}barDir", val="bar" if horizontal else "col")
    ET.SubElement(new, f"{_C}grouping", val="clustered")
    ET.SubElement(new, f"{_C}varyColors", val="0")
    palette = chart_palette(root)
    fallback_distinct = ("0284C7", "D97706", "0D9488", "7C3AED", "E11D48", "2563EB")
    used_rgbs: list[tuple[int, int, int]] = []

    def _hex_rgb3(hx: str) -> Optional[tuple[int, int, int]]:
        s_h = (hx or "").strip().lstrip("#")
        if len(s_h) == 6 and all(c in "0123456789ABCDEFabcdef" for c in s_h):
            return (int(s_h[0:2], 16), int(s_h[2:4], 16), int(s_h[4:6], 16))
        return None

    def _rgb_too_close(rgb: tuple[int, int, int]) -> bool:
        return any(
            ((rgb[0] - u[0]) ** 2 + (rgb[1] - u[1]) ** 2 + (rgb[2] - u[2]) ** 2) ** 0.5 < 44.0
            for u in used_rgbs
        )

    for k, info in enumerate(data):
        s = info["ser"]
        ns = ET.SubElement(new, f"{_C}ser")
        for tag in ("idx", "order", "tx"):
            el = s.find(f"{_C}{tag}")
            if el is not None:
                ns.append(copy.deepcopy(el))
        sp = ET.SubElement(ns, f"{_C}spPr")
        sf = _src_fill(s, k)
        if sf is None:
            sf = ET.Element(f"{_A}solidFill")
            ET.SubElement(sf, f"{_A}srgbClr", val=(palette[k % len(palette)] if palette else "4472C4"))
        for a in sf.iter(f"{_A}alpha"):
            a.set("val", str(max(int(a.get("val") or 100000), 85000)))
        sr_el = sf.find(f".//{_A}srgbClr")
        cur_rgb = _hex_rgb3(sr_el.get("val", "")) if sr_el is not None else None
        if k >= 1 and cur_rgb is not None and _rgb_too_close(cur_rgb):
            picked_hx: Optional[str] = None
            for cand_hx in list(palette or []) + list(fallback_distinct):
                c_rgb = _hex_rgb3(cand_hx)
                if c_rgb is not None and not _rgb_too_close(c_rgb):
                    picked_hx = cand_hx.strip().lstrip("#").upper()
                    cur_rgb = c_rgb
                    break
            if picked_hx:
                sf = ET.Element(f"{_A}solidFill")
                ET.SubElement(sf, f"{_A}srgbClr", val=picked_hx)
        if cur_rgb is not None:
            used_rgbs.append(cur_rgb)
        sp.append(sf)
        ln = ET.SubElement(sp, f"{_A}ln")
        ET.SubElement(ln, f"{_A}noFill")
        ET.SubElement(ns, f"{_C}invertIfNegative", val="0")
        dl = ET.SubElement(ns, f"{_C}dLbls")
        if txpr is not None:
            dl.append(copy.deepcopy(txpr))
        for tag, val in (("showLegendKey", "0"), ("showVal", "1" if len(data) == 1 else "0"), ("showCatName", "0"),
                         ("showSerName", "0"), ("showPercent", "0"), ("showBubbleSize", "0")):
            ET.SubElement(dl, f"{_C}{tag}", val=val)
        for tag in ("cat", "val"):
            el = s.find(f"{_C}{tag}")
            if el is not None:
                ns.append(copy.deepcopy(el))
        if is3d:
            ET.SubElement(ns, f"{_C}shape", val="box")
    ET.SubElement(new, f"{_C}gapWidth", val="80" if len(data) == 1 else "120")
    if is3d:
        ET.SubElement(new, f"{_C}shape", val="box")
    # axes: reuse the line chart's own, else new ones
    cat_id, val_id = "509001", "509002"
    old_ids = [a.get("val") for a in src_group.findall(f"{_C}axId")]
    if not circular and len(old_ids) >= 2:
        cat_id, val_id = old_ids[0], old_ids[1]
    ET.SubElement(new, f"{_C}axId", val=cat_id)
    ET.SubElement(new, f"{_C}axId", val=val_id)
    if is3d:
        ET.SubElement(new, f"{_C}axId", val="0")
    src_group.addprevious(new)
    for g in groups:
        pa.remove(g)
    keep_ids = {cat_id, val_id}
    for ax in list(pa):
        if local(ax) in ("catAx", "valAx", "dateAx", "serAx"):
            aid = ax.find(f"{_C}axId")
            if aid is None or aid.get("val") not in keep_ids:
                pa.remove(ax)
    def _aid(a: ET._Element) -> Optional[str]:
        el = a.find(f"{_C}axId")
        return el.get("val") if el is not None else None

    cat_ax = next((a for a in pa.findall(f"{_C}catAx") + pa.findall(f"{_C}dateAx") if _aid(a) == cat_id), None)
    val_ax = next((a for a in pa.findall(f"{_C}valAx") if _aid(a) == val_id), None)
    anchor = new
    if cat_ax is None:
        cat_ax = _new_ax("catAx", cat_id, val_id, "b", txpr, txt_clr)
        anchor.addnext(cat_ax)
    anchor = cat_ax
    if val_ax is None:
        val_ax = _new_ax("valAx", val_id, cat_id, "l", txpr, txt_clr)
        anchor.addnext(val_ax)
    for ax, flag in ((cat_ax, "0"), (val_ax, "0")):
        d = ax.find(f"{_C}delete")
        if d is not None:
            d.set("val", flag)
        tlp = ax.find(f"{_C}tickLblPos")
        if tlp is not None and tlp.get("val") == "none":
            tlp.set("val", "nextTo")
    _orient_bar_axes(cat_ax, val_ax, horizontal)
    if circular:
        ml = pa.find(f"{_C}layout")
        if ml is not None:
            for ch in list(ml):
                ml.remove(ch)
    if is3d:
        v3 = root.find(f".//{_C}view3D")
        if v3 is not None:
            for tag, val in (("rotX", "15"), ("rotY", "20"), ("rAngAx", "1")):
                el = v3.find(f"{_C}{tag}")
                if el is None:
                    el = ET.SubElement(v3, f"{_C}{tag}")
                el.set("val", val)
    lg = root.find(f".//{_C}legend")
    if lg is not None and (len(data) == 1 or circular):
        if len(data) == 1:
            lg.getparent().remove(lg)
        else:
            for le in lg.findall(f"{_C}legendEntry"):
                lg.remove(le)
    return True


def _orientation(ax: ET._Element) -> ET._Element:
    """The axis' c:scaling/c:orientation, created when the template left it out (the schema allows that)."""
    sc = ax.find(f"{_C}scaling")
    if sc is None:
        sc = ET.Element(f"{_C}scaling")
        aid = ax.find(f"{_C}axId")
        if aid is not None:
            aid.addnext(sc)
        else:
            ax.insert(0, sc)
    o = sc.find(f"{_C}orientation")
    if o is None:
        o = ET.Element(f"{_C}orientation", val="minMax")
        lb = sc.find(f"{_C}logBase")
        if lb is not None:
            lb.addnext(o)
        else:
            sc.insert(0, o)
    return o


def _set_child(ax: ET._Element, tag: str, val: str) -> None:
    el = ax.find(f"{_C}{tag}")
    if el is not None:
        el.set("val", val)


def _orient_bar_axes(cat_ax: ET._Element, val_ax: ET._Element, horizontal: bool, *, flip_back: bool = False) -> None:
    """Horizontal bars: categories down the left, first one on top (reversed axis, values crossing at its max so
    they stay at the bottom). Columns: categories along the bottom; `flip_back` undoes a reversed category axis."""
    if horizontal:
        _set_child(cat_ax, "axPos", "l")
        _set_child(val_ax, "axPos", "b")
        _orientation(cat_ax).set("val", "maxMin")
        _set_child(val_ax, "crosses", "max")
    else:
        _set_child(cat_ax, "axPos", "b")
        _set_child(val_ax, "axPos", "l")
        if flip_back:
            _orientation(cat_ax).set("val", "minMax")
            _set_child(val_ax, "crosses", "autoZero")


_BAR_LBL_POS = ("ctr", "inEnd", "inBase", "outEnd")


def set_bar_direction(root: ET._Element, horizontal: bool, frame_pt: Optional[tuple[float, float]] = None,
                      n_cats: int = 0) -> bool:
    """Turn a template column chart into horizontal bars (or back) in place, keeping its fills, 3D look, labels and
    plot layout. Only plain bar charts with one category and one value axis; horizontal bars also need a plot tall
    enough for one label line per category. Returns whether it turned."""
    groups = chart_groups(root)
    bars = [g for g in groups if local(g) in BAR_TAGS]
    if not bars or any(local(g) not in BAR_TAGS and g.find(f"{_C}ser") is not None for g in groups):
        return False
    ids = {a.get("val") for g in bars for a in g.findall(f"{_C}axId")}
    cats = [a for a in _axes(root, "catAx") + _axes(root, "dateAx") if (a.find(f"{_C}axId") is not None and a.find(f"{_C}axId").get("val") in ids)]
    vals = [a for a in _axes(root, "valAx") if (a.find(f"{_C}axId") is not None and a.find(f"{_C}axId").get("val") in ids)]
    if len(cats) != 1 or len(vals) != 1:
        return False
    cat_ax, val_ax = cats[0], vals[0]
    if horizontal and frame_pt is not None and n_cats:
        _pw, ph = plot_box_pt(root, *frame_pt)
        if ph / max(1, n_cats) < element_font_pt(cat_ax, root) * 1.6:
            return False
    for g in bars:
        bd = g.find(f"{_C}barDir")
        if bd is None:
            bd = ET.Element(f"{_C}barDir")
            g.insert(0, bd)
        bd.set("val", "bar" if horizontal else "col")
        for pos in g.iter(f"{_C}dLblPos"):
            if pos.get("val") not in _BAR_LBL_POS:
                pos.set("val", "outEnd")
    was_reversed = _orientation(cat_ax).get("val") == "maxMin"
    _orient_bar_axes(cat_ax, val_ax, horizontal, flip_back=was_reversed)
    bp = cat_ax.find(f"{_C}txPr/{_A}bodyPr")
    if bp is not None and horizontal and bp.get("rot"):
        del bp.attrib["rot"]  # turned labels were for a crowded bottom axis
    v3 = root.find(f".//{_C}view3D")
    if v3 is not None and any(local(g) == "bar3DChart" for g in bars):
        for tag, val in (("rotX", "15"), ("rotY", "20"), ("rAngAx", "1")):
            el = v3.find(f"{_C}{tag}")
            if el is not None:
                el.set("val", val)
    return True


def auto_horizontal(categories: Sequence[Any], frame_pt: Optional[tuple[float, float]]) -> bool:
    """Horizontal bars when the labels would not sit side by side under columns."""
    cats = [str(c) for c in categories or []]
    if not cats:
        return False
    widest = max(text_units(c) for c in cats)
    fw = frame_pt[0] if frame_pt else 360.0
    return len(cats) >= 7 or widest * 10.0 + 6 > (fw * 0.8) / len(cats)


# ------------------------------------------------------------------------------------------------ entry points


_KIND_ZH = {"circular": "饼图/环图", "line": "折线/面积图", "bar": "柱状图", "other": "图表"}
_SHAPE_ZH = {"time": "时间序列", "share": "占比（合计约 100%）", "two_measures": "两种量级的指标", "category": "类别对比"}


# Legacy: kinds per caller-chosen key. The rewriter passes its own per-run list (``deck_state``) instead, since an
# id() reused in a long process (the MCP server) would hand one deck's history to the next.
_DECK_KINDS: dict[int, list[str]] = {}


def _deck_kinds(deck_key: Optional[int]) -> list[str]:
    if deck_key is None:
        return []
    if deck_key not in _DECK_KINDS:
        while len(_DECK_KINDS) >= 8:
            _DECK_KINDS.pop(next(iter(_DECK_KINDS)))
        _DECK_KINDS[deck_key] = []
    return _DECK_KINDS[deck_key]


def _kept_kind(root: ET._Element) -> str:
    g = next((i["group"] for i in series_infos(root) if not i["helper"]), None)
    if g is None:
        return "other"
    t = local(g)
    if t in BAR_TAGS:
        bd = g.find(f"{_C}barDir")
        return "bar" if (bd is not None and bd.get("val") == "bar") else "column"
    return {"circular": "pie"}.get(native_kind(root), t)


def _kind_of(e: Any) -> str:
    return e[1] if isinstance(e, tuple) else str(e)


def record_chart_kind(deck_state: Optional[list[Any]], kind: Optional[str], page: Optional[int] = None) -> None:
    """Note a data chart's kind ("column", "bar", "line", "pie", ...) for the column / bar alternation; with `page`
    the charts of one page count as one data page."""
    if deck_state is not None and kind:
        deck_state.append((page, kind) if page is not None else kind)


def _neighbour_kinds(used: Sequence[Any], page: Optional[int]) -> tuple[Optional[str], Optional[str]]:
    """(kind on the previous data page, kind already used on this page): small multiples on one page share one
    direction, alternation is between pages."""
    if page is None:
        return (_kind_of(used[-1]) if used else None), None
    this = next((e[1] for e in used if isinstance(e, tuple) and e[0] == page), None)
    prev = next((_kind_of(e) for e in reversed(used) if not (isinstance(e, tuple) and e[0] == page)), None)
    return prev, this


def auto_chart_type(
    root: ET._Element,
    categories: Sequence[Any],
    series: Sequence[dict[str, Any]],
    frame_pt: Optional[tuple[float, float]],
    notes: Optional[list[str]] = None,
    *,
    deck_key: Optional[int] = None,
    deck_state: Optional[list[Any]] = None,
    page: Optional[int] = None,
) -> Optional[str]:
    """``chart_type: auto``: keep the template chart when its type suits the data, else convert it to bars / columns
    in the template's style. A category comparison alternates columns and horizontal bars across the deck's pages
    (a kept template column chart turns into bars too) so three data pages never come out as the same chart; the
    charts of one `page` keep one direction. `deck_state` is the caller's per-deck list (``record_chart_kind``).
    Without spec categories the template's own categories decide the data shape. Returns the new kind or None when
    the template type stays."""
    used = deck_state if deck_state is not None else _deck_kinds(deck_key)
    own: list[str] = []
    got = _guarded(root, _auto_chart_type, list(categories or []), list(series or []), frame_pt, own, used, page,
                   what="chart_type auto", notes=own)
    if notes is not None:
        notes.extend(own)
    return got


def _auto_chart_type(root: ET._Element, categories: list[Any], series: list[dict[str, Any]],
                     frame_pt: Optional[tuple[float, float]], notes: list[str], used: list[Any],
                     page: Optional[int]) -> Optional[str]:
    if not categories:  # series without categories: the template's own labels stay, so they tell the shape
        data = [i for i in series_infos(root) if not i["helper"]]
        categories = cache_values(data[0]["ser"].find(f"{_C}cat")) if data else []
    kind = native_kind(root)
    shape = data_shape(categories, series)
    n_ser = len([s for s in series if s.get("values")])
    n_cat = len(categories)
    prev, this = _neighbour_kinds(used, page)
    long_labels = auto_horizontal(categories, frame_pt)
    if template_fits_data(kind, shape, n_ser):
        kept = _kept_kind(root)
        want = None
        if kept in ("column", "bar") and shape == "category":
            if this in ("column", "bar"):
                want = this  # same look as the other charts on this page
            elif prev == kept and n_cat <= (10 if kept == "column" else 6):
                want = "bar" if kept == "column" else "column"
        if want and want != kept:
            if want == "column" and long_labels:
                notes.append("chart_type auto：类别名太长放不下竖排柱子，这张横向条形图保留原样")
            elif set_bar_direction(root, want == "bar", frame_pt, n_cat):
                notes.append(
                    f"chart_type auto：这张模板{'柱状图' if kept == 'column' else '横向条形图'}改成"
                    f"{'横向条形图' if want == 'bar' else '柱状图'}（沿用模板配色和样式），"
                    + ("和本页其他图表一致" if this else "免得和上一数据页一模一样")
                )
                kept = want
            else:
                notes.append(
                    f"chart_type auto：这张模板{'柱状图' if kept == 'column' else '横向条形图'}和上一数据页同一种，"
                    f"但图框{'太矮放不下横向条形' if want == 'bar' else '不适合竖排'}，保留原样；想换样式就写显式 chart_type"
                    f"（如 \"progress_bar_2d\"、\"doughnut_2d\"）"
                )
        record_chart_kind(used, kept, page)
        return None
    horizontal = shape == "category" and long_labels
    if shape == "category" and not horizontal:
        if this in ("column", "bar"):
            horizontal = this == "bar"
        elif prev == "column" and n_cat <= 10:
            horizontal = True
    if not convert_to_bar(root, horizontal=horizontal):
        return None
    new_kind = "bar" if horizontal else "column"
    record_chart_kind(used, new_kind, page)
    lg = root.find(f".//{_C}legend")
    if lg is not None and n_ser == 1:  # one series: its name is the chart's subject, the legend only repeats it
        lg.getparent().remove(lg)
    notes.append(
        f"chart_type auto：模板是{_KIND_ZH.get(kind, kind)}，数据是{_SHAPE_ZH.get(shape, shape)}，"
        f"已改成{'横向条形图' if horizontal else '柱状图'}（沿用模板配色和字体）"
    )
    return new_kind


def fit_native_chart(
    root: ET._Element,
    categories: Sequence[str],
    frame_pt: Optional[tuple[float, float]],
    slide_w_pt: float = 960.0,
    notes: Optional[list[str]] = None,
) -> list[str]:
    """Template chart with new data: font floor, value-axis scale, number format, legend, label room."""
    own: list[str] = []
    got = _guarded(root, _fit_native_chart, list(categories or []), frame_pt, slide_w_pt, own,
                   what="坐标轴/图例/字号", notes=own, default=[])
    if notes is not None:
        notes.extend(own)
    return got


def _fit_native_chart(root: ET._Element, categories: list[str], frame_pt: Optional[tuple[float, float]],
                      slide_w_pt: float, notes: list[str]) -> list[str]:
    changed: list[str] = []
    changed += [f"font floor x{n}" for n in [enforce_font_floor(root, slide_w_pt=slide_w_pt)] if n]
    changed += fit_value_axes(root, frame_pt=frame_pt)
    changed += fit_number_format(root)
    changed += ensure_series_legend(root)
    changed += fit_legend(root, frame_pt)
    changed += ensure_label_room(root, frame_pt, sides="l")
    cat_notes = fit_category_axis(root, categories, frame_pt=frame_pt, slide_w_pt=slide_w_pt)
    changed += ensure_label_room(root, frame_pt, sides="b")
    notes.extend(cat_notes)
    return changed


def finish_built_chart(
    chart_bytes: bytes,
    chart_box_pt: Optional[tuple[float, float, float, float]],
    slide_w_pt: float = 960.0,
    categories: Optional[Sequence[str]] = None,
    notes: Optional[list[str]] = None,
    *,
    backdrop_hex: Optional[str] = None,
    theme_colors: Optional[dict[str, str]] = None,
    keep_colors: bool = False,
) -> bytes:
    """Engine-built chart (explicit chart_type): readable text floor, category labels that fit and series that
    stand out from the page (`backdrop_hex`). Returns the original bytes when nothing changed or on any error."""
    try:
        root = ET.fromstring(chart_bytes)
    except ET.XMLSyntaxError:
        return chart_bytes
    before = ET.tostring(root)
    frame = (chart_box_pt[2], chart_box_pt[3]) if chart_box_pt else None

    def _finish(r: ET._Element) -> None:
        enforce_font_floor(r, slide_w_pt=slide_w_pt)
        if notes is not None:
            notes.extend(fit_category_axis(r, list(categories or []), frame_pt=frame, slide_w_pt=slide_w_pt))
        else:
            fit_category_axis(r, list(categories or []), frame_pt=frame, slide_w_pt=slide_w_pt)

    if _guarded(root, lambda r: (_finish(r), True)[1], what="引擎图表字号/类别标签", notes=notes) is None:
        return chart_bytes
    if backdrop_hex:
        ensure_series_visible(root, backdrop_hex, theme_colors, slide_w_pt=slide_w_pt, keep_colors=keep_colors, notes=notes)
    if ET.tostring(root) == before:  # a smaller category font alone is a change too (it gives no note)
        return chart_bytes
    return ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")

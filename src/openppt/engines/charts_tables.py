"""Native editable <c:chart> (gradient bars + 3D KPI pedestals) and Three-Line / Matrix <a:tbl> compilers."""
from __future__ import annotations

import io
import zipfile

from lxml import etree as ET

from ..ir import (
    ChartSeriesSpec,
    ChartSpec,
    OpenPPTBrief,
    SlideSpec,
    TableSpec,
    UnitSpec,
    resolve_peak_callout,
    validate_chart_data,
)
from ..ooxml.package import A, C, EMU, NS, P, R, REL, local, xml_bytes
from ..ooxml.primitives import attach_text_body, inject_picture_box, make_shape_sp
from ..ooxml.typography import measure_text, preferred_display_font, substitute_cjk_or_latin_font
from ..palettes import Palette, best_text_on, clamp_hex, mix_hex, wcag_contrast
from ..visuals.domain_artists import render_holographic_pedestal_rgba, render_hud_edge_flare_rgba
from .cards_solver import add_takeaway_banner

_XLSX_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _col_letter(idx_1based: int) -> str:
    res = ""
    n = idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _resolve_series_palette(chart: ChartSpec, palette: Palette) -> list[str]:
    custom = [clamp_hex(c) for c in (chart.colors or []) if str(c).strip().lstrip("#")]
    return custom if custom else [clamp_hex(c) for c in palette.chart_series]


def _materialize_waterfall_series(chart: ChartSpec) -> tuple[list[ChartSeriesSpec], set[tuple[int, int]], list[int]]:
    """Decompose waterfall deltas into invisible base, positive inflow, and negative outflow stacked series."""
    cats = list(chart.categories or [])
    raw_vals = [float(v) for v in (chart.series[0].values if chart.series else [])]
    has_total = len(raw_vals) >= 2 and any(
        tok in str(cats[-1])
        for tok in ("合计", "总计", "结余", "净额", "净值", "余额", "期末", "Total", "TOTAL", "Net", "Balance")
    )
    bases: list[float] = []
    pos_vals: list[float] = []
    neg_vals: list[float] = []
    suppress_labels: set[tuple[int, int]] = set()
    summary_idxs: list[int] = []

    running = 0.0
    n = len(raw_vals)
    for idx, val in enumerate(raw_vals):
        suppress_labels.add((0, idx))
        if idx == 0:
            if val >= 0.0:
                bases.append(0.0)
                pos_vals.append(val)
                neg_vals.append(0.0)
                suppress_labels.add((2, idx))
            else:
                bases.append(0.0)
                pos_vals.append(0.0)
                neg_vals.append(abs(val))
                suppress_labels.add((1, idx))
            running = val
            summary_idxs.append(idx)
            continue

        if has_total and idx == n - 1:
            summary_idxs.append(idx)
            if val >= 0.0:
                bases.append(0.0)
                pos_vals.append(val)
                neg_vals.append(0.0)
                suppress_labels.add((2, idx))
            else:
                bases.append(0.0)
                pos_vals.append(0.0)
                neg_vals.append(abs(val))
                suppress_labels.add((1, idx))
            continue

        if val >= 0.0:
            bases.append(max(0.0, running))
            pos_vals.append(val)
            neg_vals.append(0.0)
            suppress_labels.add((2, idx))
            running += val
        else:
            next_run = running + val
            bases.append(max(0.0, min(running, next_run)))
            pos_vals.append(0.0)
            neg_vals.append(abs(val))
            suppress_labels.add((1, idx))
            running = next_run

    mat = [
        ChartSeriesSpec(name="隐形基座", values=bases),
        ChartSeriesSpec(name="正向流入", values=pos_vals),
        ChartSeriesSpec(name="负向流出", values=neg_vals),
    ]
    return mat, suppress_labels, summary_idxs


def _materialize_chart_series(chart: ChartSpec) -> tuple[list[ChartSeriesSpec], set[tuple[int, int]], list[int]]:
    """Return effective OOXML/Excel series list plus suppressed label cells and summary bar indices."""
    ct = "column" if chart.chart_type == "auto" else chart.chart_type
    if ct == "waterfall":
        return _materialize_waterfall_series(chart)
    if ct == "combo_column_line":
        raw_ser = list(chart.series or [])
        if len(raw_ser) == 1:
            s0 = raw_ser[0]
            trend = ChartSeriesSpec(name=f"{s0.name}趋势", values=list(s0.values))
            return [s0, trend], set(), []
        return raw_ser, set(), []
    if ct in ("pie_2d", "pie_3d", "doughnut"):
        return list(chart.series or [])[:1], set(), []
    return list(chart.series or []), set(), []


def _build_chart_xlsx_bytes(chart: ChartSpec) -> bytes:
    """Synthesize a valid minimal OOXML `.xlsx` workbook backing a validated native chart."""
    issues = validate_chart_data(chart)
    if issues:
        raise ValueError("; ".join(item["detail"] for item in issues))

    cats = list(chart.categories)
    series, _, _ = _materialize_chart_series(chart)
    rows_xml: list[str] = []
    hdr_cells = ['<c r="A1" t="inlineStr"><is><t>类别</t></is></c>']
    for si, ser in enumerate(series, start=2):
        col = _col_letter(si)
        name_esc = ser.name.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        hdr_cells.append(f'<c r="{col}1" t="inlineStr"><is><t>{name_esc}</t></is></c>')
    rows_xml.append(f'<row r="1">{"".join(hdr_cells)}</row>')

    for ci, cat in enumerate(cats, start=2):
        cat_esc = str(cat).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        cells = [f'<c r="A{ci}" t="inlineStr"><is><t>{cat_esc}</t></is></c>']
        for si, ser in enumerate(series, start=2):
            col = _col_letter(si)
            val = float(ser.values[ci - 2])
            cells.append(f'<c r="{col}{ci}"><v>{val}</v></c>')
        rows_xml.append(f'<row r="{ci}">{"".join(cells)}</row>')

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
    "cylinder_3d": {"rotX": "14", "rotY": "18", "depthPercent": "120", "rAngAx": "0", "perspective": "22"},
    "column_3d": {"rotX": "14", "rotY": "18", "depthPercent": "120", "rAngAx": "0", "perspective": "22"},
    "bar_3d": {"rotX": "12", "rotY": "16", "depthPercent": "115", "rAngAx": "0", "perspective": "20"},
    "stacked_column_3d": {"rotX": "14", "rotY": "18", "depthPercent": "120", "rAngAx": "0", "perspective": "22"},
    "cone_3d": {"rotX": "14", "rotY": "18", "depthPercent": "120", "rAngAx": "0", "perspective": "22"},
    "pie_3d": {"rotX": "30", "rotY": "20", "depthPercent": "115", "rAngAx": "0"},
    "area_3d": {"rotX": "16", "rotY": "22", "depthPercent": "130", "rAngAx": "0", "perspective": "20"},
}

VIEW3D_CHART_TYPES: frozenset[str] = frozenset(_VIEW3D_PRESETS.keys())

_BAR3D_SHAPES: dict[str, str] = {
    "cylinder_3d": "cylinder",
    "column_3d": "box",
    "bar_3d": "box",
    "stacked_column_3d": "box",
    "cone_3d": "cone",
}

_HORIZ_BAR_TYPES: frozenset[str] = frozenset({"bar", "stacked_bar", "bar_3d"})
_STACKED_2D_BAR_TYPES: frozenset[str] = frozenset({"stacked_column", "stacked_bar", "percent_stacked_column"})
_LINE_CHART_TYPES: frozenset[str] = frozenset({"line", "smooth_line"})
_AREA_2D_TYPES: frozenset[str] = frozenset({"area_2d", "stacked_area_2d"})
_CIRCULAR_TYPES: frozenset[str] = frozenset({"pie_2d", "pie_3d", "doughnut"})
_RADAR_TYPES: frozenset[str] = frozenset({"radar", "radar_marker"})


def _append_view3d_and_surfaces(ch_el: ET._Element, chart_type: str, palette: Palette | None = None) -> None:
    """Append ECMA-376 <c:view3D> and sleek 3D floor/transparent walls strictly before <c:plotArea>."""
    preset = _VIEW3D_PRESETS.get(chart_type)
    if not preset:
        return
    v3d = ET.SubElement(ch_el, C + "view3D")
    for tag in ("rotX", "rotY", "depthPercent", "rAngAx", "perspective"):
        if tag in preset:
            ET.SubElement(v3d, C + tag, val=preset[tag])
    for wall_tag in ("floor", "sideWall", "backWall"):
        wall = ET.SubElement(ch_el, C + wall_tag)
        if wall_tag == "floor" and palette is not None:
            ET.SubElement(wall, C + "thickness", val="4")
            sp_pr = ET.SubElement(wall, C + "spPr")
            fl_top = mix_hex(palette.accent, palette.card_bg, 0.55) if palette.is_dark_stage else mix_hex(palette.primary, palette.card_bg, 0.72)
            fl_bot = clamp_hex(palette.card_bg)
            gf = ET.SubElement(sp_pr, A + "gradFill", flip="none", rotWithShape="1")
            gsl = ET.SubElement(gf, A + "gsLst")
            ET.SubElement(ET.SubElement(ET.SubElement(gsl, A + "gs", pos="0"), A + "srgbClr", val=fl_top), A + "alpha", val="46000")
            ET.SubElement(ET.SubElement(ET.SubElement(gsl, A + "gs", pos="100000"), A + "srgbClr", val=fl_bot), A + "alpha", val="18000")
            ET.SubElement(gf, A + "lin", ang="5400000", scaled="1")
            ln = ET.SubElement(sp_pr, A + "ln", w="6350")
            ET.SubElement(ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.accent if palette.is_dark_stage else palette.card_border)), A + "alpha", val="48000")
        else:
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
    is_3d: bool,
    explode_first: bool,
    is_doughnut: bool = False,
) -> None:
    """Emit luminous 2-stop gradient or crisp sliced <c:dPt> segments for pie/pie_3d/doughnut."""
    base_dark = palette.dark if palette.is_dark_stage else palette.primary
    n_pal = max(1, len(series_colors))
    for pi in range(n_cats):
        dpt = ET.SubElement(ser_el, C + "dPt")
        ET.SubElement(dpt, C + "idx", val=str(pi))
        if is_3d:
            ET.SubElement(dpt, C + "bubble3D", val="0")
        if explode_first and pi == 0:
            ET.SubElement(dpt, C + "explosion", val="14" if is_3d else "10")
        p_hex = clamp_hex(series_colors[pi % n_pal])
        if pi >= n_pal:
            tint_target = "FFFFFF" if (pi // n_pal) % 2 == 1 else palette.primary
            p_hex = mix_hex(p_hex, tint_target, 0.25)
        dsp = ET.SubElement(dpt, C + "spPr")
        if is_doughnut:
            gf = ET.SubElement(dsp, A + "gradFill", flip="none", rotWithShape="1")
            gsl = ET.SubElement(gf, A + "gsLst")
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="0"), A + "srgbClr", val=mix_hex(p_hex, "FFFFFF", 0.18))
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="100000"), A + "srgbClr", val=p_hex)
            ET.SubElement(gf, A + "lin", ang="5400000", scaled="1")
            ET.SubElement(ET.SubElement(ET.SubElement(dsp, A + "ln", w="19050"), A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_bg))
        else:
            gf = ET.SubElement(dsp, A + "gradFill", flip="none", rotWithShape="1")
            gsl = ET.SubElement(gf, A + "gsLst")
            gs0 = ET.SubElement(gsl, A + "gs", pos="0")
            ET.SubElement(gs0, A + "srgbClr", val=mix_hex(p_hex, "FFFFFF", 0.34))
            gs1 = ET.SubElement(gsl, A + "gs", pos="100000")
            ET.SubElement(gs1, A + "srgbClr", val=mix_hex(p_hex, base_dark, 0.28))
            ET.SubElement(gf, A + "lin", ang="2700000", scaled="1")
            ET.SubElement(ET.SubElement(ET.SubElement(dsp, A + "ln", w="15240"), A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_bg))


def _append_dlbls_txpr(
    dlbls: ET._Element,
    palette: Palette,
    font_family: str,
    *,
    color_hex: str | None = None,
    sz: str = "950",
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
    """Give single-series 2D/3D bars visual focal hierarchy by highlighting the peak bar."""
    is_horiz = chart_type in _HORIZ_BAR_TYPES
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
        if chart_type in _BAR3D_SHAPES:
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="0"), A + "srgbClr", val=mix_hex(c_hex, "FFFFFF", 0.42 if pi == peak_idx else 0.32))
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="44000"), A + "srgbClr", val=c_hex)
            ET.SubElement(ET.SubElement(ET.SubElement(gsl, A + "gs", pos="100000"), A + "srgbClr", val=mix_hex(c_hex, base_dark, 0.46)), A + "alpha", val="88000")
        else:
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="0"), A + "srgbClr", val=mix_hex(c_hex, "FFFFFF", 0.24 if pi == peak_idx else 0.14))
            ET.SubElement(ET.SubElement(gsl, A + "gs", pos="100000"), A + "srgbClr", val=mix_hex(c_hex, base_dark, 0.40))
        ET.SubElement(gf, A + "lin", ang=ang, scaled="1")
        ln = ET.SubElement(dsp, A + "ln", w="7620" if pi == peak_idx else "5080")
        ET.SubElement(ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=mix_hex(c_hex, "FFFFFF", 0.48)), A + "alpha", val="65000" if pi == peak_idx else "36000")


def _style_chart_series(
    ser_el: ET._Element,
    chart_type: str,
    s_hex: str,
    n_cats: int,
    palette: Palette,
    series_colors: list[str],
    *,
    is_waterfall_base: bool = False,
    summary_idxs: list[int] | None = None,
    peak_highlight: tuple[int, str] | None = None,
) -> None:
    """Attach ECMA-376 <c:spPr> and chart-specific series children before <c:cat>/<c:val>."""
    sp_pr = ET.SubElement(ser_el, C + "spPr")
    if is_waterfall_base:
        ET.SubElement(sp_pr, A + "noFill")
        ET.SubElement(ET.SubElement(sp_pr, A + "ln"), A + "noFill")
        ET.SubElement(ser_el, C + "invertIfNegative", val="0")
        return

    if chart_type in _LINE_CHART_TYPES:
        ln = ET.SubElement(sp_pr, A + "ln", w="34290")
        ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=s_hex)
        if palette.is_dark_stage:
            eff = ET.SubElement(sp_pr, A + "effectLst")
            gl = ET.SubElement(eff, A + "glow", rad="50800")
            ET.SubElement(ET.SubElement(gl, A + "srgbClr", val=s_hex), A + "alpha", val="32000")
        mk = ET.SubElement(ser_el, C + "marker")
        ET.SubElement(mk, C + "symbol", val="circle")
        ET.SubElement(mk, C + "size", val="8")
        m_sp = ET.SubElement(mk, C + "spPr")
        ET.SubElement(ET.SubElement(m_sp, A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_bg))
        m_ln = ET.SubElement(m_sp, A + "ln", w="22225")
        ET.SubElement(ET.SubElement(m_ln, A + "solidFill"), A + "srgbClr", val=s_hex)
    elif chart_type in _CIRCULAR_TYPES:
        ET.SubElement(sp_pr, A + "noFill")
        ET.SubElement(ET.SubElement(sp_pr, A + "ln"), A + "noFill")
        _append_circular_dpt_fills(
            ser_el,
            n_cats,
            palette,
            series_colors,
            is_3d=(chart_type == "pie_3d"),
            explode_first=(chart_type in ("pie_2d", "pie_3d")),
            is_doughnut=(chart_type == "doughnut"),
        )
    elif chart_type in _BAR3D_SHAPES:
        gf = ET.SubElement(sp_pr, A + "gradFill", flip="none", rotWithShape="1")
        gsl = ET.SubElement(gf, A + "gsLst")
        gs0 = ET.SubElement(gsl, A + "gs", pos="0")
        ET.SubElement(gs0, A + "srgbClr", val=mix_hex(s_hex, "FFFFFF", 0.38))
        gs1 = ET.SubElement(gsl, A + "gs", pos="42000")
        ET.SubElement(gs1, A + "srgbClr", val=s_hex)
        gs2 = ET.SubElement(gsl, A + "gs", pos="100000")
        base_c = ET.SubElement(gs2, A + "srgbClr", val=mix_hex(s_hex, palette.dark if palette.is_dark_stage else palette.primary, 0.48))
        ET.SubElement(base_c, A + "alpha", val="86000")
        ET.SubElement(gf, A + "lin", ang="0" if chart_type == "bar_3d" else "5400000", scaled="1")
        ln = ET.SubElement(sp_pr, A + "ln", w="5080")
        ET.SubElement(ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=mix_hex(s_hex, "FFFFFF", 0.45)), A + "alpha", val="38000")
        ET.SubElement(ser_el, C + "invertIfNegative", val="0")
        if peak_highlight is not None:
            _append_single_series_bar_dpts(ser_el, n_cats, s_hex, peak_highlight[0], peak_highlight[1], palette, chart_type)
    elif chart_type == "area_3d":
        gf = ET.SubElement(sp_pr, A + "gradFill", flip="none", rotWithShape="1")
        gsl = ET.SubElement(gf, A + "gsLst")
        gs0 = ET.SubElement(gsl, A + "gs", pos="0")
        ET.SubElement(ET.SubElement(gs0, A + "srgbClr", val=s_hex), A + "alpha", val="82000")
        gs1 = ET.SubElement(gsl, A + "gs", pos="100000")
        ET.SubElement(ET.SubElement(gs1, A + "srgbClr", val=s_hex), A + "alpha", val="36000")
        ET.SubElement(gf, A + "lin", ang="5400000", scaled="1")
        ln = ET.SubElement(sp_pr, A + "ln", w="19050")
        ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=s_hex)
    elif chart_type in _AREA_2D_TYPES:
        gf = ET.SubElement(sp_pr, A + "gradFill", flip="none", rotWithShape="1")
        gsl = ET.SubElement(gf, A + "gsLst")
        gs0 = ET.SubElement(gsl, A + "gs", pos="0")
        ET.SubElement(ET.SubElement(gs0, A + "srgbClr", val=s_hex), A + "alpha", val="68000")
        gs1 = ET.SubElement(gsl, A + "gs", pos="100000")
        ET.SubElement(ET.SubElement(gs1, A + "srgbClr", val=s_hex), A + "alpha", val="14000")
        ET.SubElement(gf, A + "lin", ang="5400000", scaled="1")
        ln = ET.SubElement(sp_pr, A + "ln", w="25400")
        ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=s_hex)
    elif chart_type == "radar_marker":
        sf = ET.SubElement(sp_pr, A + "solidFill")
        ET.SubElement(ET.SubElement(sf, A + "srgbClr", val=s_hex), A + "alpha", val="15000")
        ln = ET.SubElement(sp_pr, A + "ln", w="31750")
        ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=s_hex)
        mk = ET.SubElement(ser_el, C + "marker")
        ET.SubElement(mk, C + "symbol", val="circle")
        ET.SubElement(mk, C + "size", val="7")
        m_sp = ET.SubElement(mk, C + "spPr")
        ET.SubElement(ET.SubElement(m_sp, A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_bg))
        m_ln = ET.SubElement(m_sp, A + "ln", w="22225")
        ET.SubElement(ET.SubElement(m_ln, A + "solidFill"), A + "srgbClr", val=s_hex)
    elif chart_type == "radar":
        sf = ET.SubElement(sp_pr, A + "solidFill")
        ET.SubElement(ET.SubElement(sf, A + "srgbClr", val=s_hex), A + "alpha", val="36000")
        ln = ET.SubElement(sp_pr, A + "ln", w="28575")
        ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=s_hex)
    else:
        gf_b = ET.SubElement(sp_pr, A + "gradFill", flip="none", rotWithShape="1")
        gsl_b = ET.SubElement(gf_b, A + "gsLst")
        gs0 = ET.SubElement(gsl_b, A + "gs", pos="0")
        ET.SubElement(gs0, A + "srgbClr", val=mix_hex(s_hex, "FFFFFF", 0.14))
        gs1 = ET.SubElement(gsl_b, A + "gs", pos="100000")
        ET.SubElement(gs1, A + "srgbClr", val=mix_hex(s_hex, palette.dark if palette.is_dark_stage else palette.primary, 0.42))
        ET.SubElement(gf_b, A + "lin", ang="0" if chart_type in ("bar", "stacked_bar") else "5400000", scaled="1")
        ET.SubElement(ET.SubElement(sp_pr, A + "ln"), A + "noFill")
        ET.SubElement(ser_el, C + "invertIfNegative", val="0")
        if peak_highlight is not None and not summary_idxs:
            _append_single_series_bar_dpts(ser_el, n_cats, s_hex, peak_highlight[0], peak_highlight[1], palette, chart_type)
        if summary_idxs:
            sum_hex = clamp_hex(palette.primary if not palette.is_dark_stage else palette.accent)
            for idx in summary_idxs:
                dpt = ET.SubElement(ser_el, C + "dPt")
                ET.SubElement(dpt, C + "idx", val=str(idx))
                dsp = ET.SubElement(dpt, C + "spPr")
                sgf = ET.SubElement(dsp, A + "gradFill", flip="none", rotWithShape="1")
                sgsl = ET.SubElement(sgf, A + "gsLst")
                ET.SubElement(ET.SubElement(sgsl, A + "gs", pos="0"), A + "srgbClr", val=mix_hex(sum_hex, "FFFFFF", 0.2))
                ET.SubElement(ET.SubElement(sgsl, A + "gs", pos="100000"), A + "srgbClr", val=mix_hex(sum_hex, palette.dark, 0.35))
                ET.SubElement(sgf, A + "lin", ang="5400000", scaled="1")
                ET.SubElement(ET.SubElement(dsp, A + "ln"), A + "noFill")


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
    is_waterfall: bool = False,
    suppress_labels: set[tuple[int, int]] | None = None,
    summary_idxs: list[int] | None = None,
    shape_ct: str | None = None,
    line_dlbl_pos: str | None = None,
    hide_data_labels: bool = False,
    num_fmt: str | None = None,
    peak_highlight: tuple[int, str] | None = None,
) -> None:
    n_cats = len(cats)
    ser_el = ET.SubElement(plot_el, C + "ser")
    ET.SubElement(ser_el, C + "idx", val=str(si))
    ET.SubElement(ser_el, C + "order", val=str(si))
    col_let = _col_letter(si + 2)
    tx = ET.SubElement(ser_el, C + "tx")
    sr = ET.SubElement(tx, C + "strRef")
    ET.SubElement(sr, C + "f").text = f"Sheet1!${col_let}$1"
    sc = ET.SubElement(sr, C + "strCache")
    ET.SubElement(sc, C + "ptCount", val="1")
    ET.SubElement(ET.SubElement(sc, C + "pt", idx="0"), C + "v").text = ser.name

    _style_chart_series(
        ser_el,
        style_ct,
        s_hex,
        n_cats,
        palette,
        series_colors,
        is_waterfall_base=(is_waterfall and si == 0),
        summary_idxs=summary_idxs if (is_waterfall and si == 1) else None,
        peak_highlight=peak_highlight,
    )

    if is_waterfall:
        ser_dlbls = ET.SubElement(ser_el, C + "dLbls")
        if si == 0:
            ET.SubElement(ser_dlbls, C + "delete", val="1")
        else:
            sup_cis = sorted(ci for (s_i, ci) in (suppress_labels or set()) if s_i == si)
            for ci in sup_cis:
                dl = ET.SubElement(ser_dlbls, C + "dLbl")
                ET.SubElement(dl, C + "idx", val=str(ci))
                ET.SubElement(dl, C + "delete", val="1")
            if num_fmt:
                ET.SubElement(ser_dlbls, C + "numFmt", formatCode=str(num_fmt), sourceLinked="0")
            _append_dlbls_txpr(ser_dlbls, palette, font_family, sz="950")
            ET.SubElement(ser_dlbls, C + "dLblPos", val="ctr")
            ET.SubElement(ser_dlbls, C + "showLegendKey", val="0")
            ET.SubElement(ser_dlbls, C + "showVal", val="1")
            ET.SubElement(ser_dlbls, C + "showCatName", val="0")
            ET.SubElement(ser_dlbls, C + "showSerName", val="0")
            ET.SubElement(ser_dlbls, C + "showPercent", val="0")
    elif line_dlbl_pos and not hide_data_labels:
        ser_dlbls = ET.SubElement(ser_el, C + "dLbls")
        if num_fmt:
            ET.SubElement(ser_dlbls, C + "numFmt", formatCode=str(num_fmt), sourceLinked="0")
        lbl_clr = mix_hex(s_hex, "FFFFFF", 0.35) if palette.is_dark_stage else clamp_hex(palette.text_main)
        _append_dlbls_txpr(ser_dlbls, palette, font_family, color_hex=lbl_clr, sz="950")
        ET.SubElement(ser_dlbls, C + "dLblPos", val=line_dlbl_pos)
        ET.SubElement(ser_dlbls, C + "showLegendKey", val="0")
        ET.SubElement(ser_dlbls, C + "showVal", val="1")
        ET.SubElement(ser_dlbls, C + "showCatName", val="0")
        ET.SubElement(ser_dlbls, C + "showSerName", val="0")
        ET.SubElement(ser_dlbls, C + "showPercent", val="0")

    cat_el = ET.SubElement(ser_el, C + "cat")
    csr = ET.SubElement(cat_el, C + "strRef")
    ET.SubElement(csr, C + "f").text = f"Sheet1!$A$2:$A${n_cats + 1}"
    csc = ET.SubElement(csr, C + "strCache")
    ET.SubElement(csc, C + "ptCount", val=str(n_cats))
    for ci, c_name in enumerate(cats):
        ET.SubElement(ET.SubElement(csc, C + "pt", idx=str(ci)), C + "v").text = str(c_name)

    val_el = ET.SubElement(ser_el, C + "val")
    nr = ET.SubElement(val_el, C + "numRef")
    ET.SubElement(nr, C + "f").text = f"Sheet1!${col_let}$2:${col_let}${n_cats + 1}"
    nc = ET.SubElement(nr, C + "numCache")
    ET.SubElement(nc, C + "formatCode").text = "General"
    ET.SubElement(nc, C + "ptCount", val=str(n_cats))
    for ci in range(n_cats):
        v = float(ser.values[ci])
        ET.SubElement(ET.SubElement(nc, C + "pt", idx=str(ci)), C + "v").text = str(v)

    if style_ct in _LINE_CHART_TYPES:
        ET.SubElement(ser_el, C + "smooth", val="1" if style_ct == "smooth_line" else "0")
    elif shape_ct:
        ET.SubElement(ser_el, C + "shape", val=shape_ct)


def _append_dlbls_block(
    plot_tag: ET._Element,
    ct: str,
    palette: Palette,
    font_family: str,
    chart: ChartSpec,
    *,
    force_hide: bool = False,
    dlbl_pos: str | None = None,
) -> None:
    dlbls = ET.SubElement(plot_tag, C + "dLbls")
    if force_hide or chart.hide_data_labels:
        ET.SubElement(dlbls, C + "delete", val="1")
        return
    if chart.num_fmt:
        ET.SubElement(dlbls, C + "numFmt", formatCode=str(chart.num_fmt), sourceLinked="0")
    _append_dlbls_txpr(dlbls, palette, font_family, sz="950")
    if dlbl_pos:
        ET.SubElement(dlbls, C + "dLblPos", val=dlbl_pos)
    compact = chart.compact_labels if chart.compact_labels is not None else (ct in _CIRCULAR_TYPES)
    if ct in ("pie_2d", "pie_3d"):
        ET.SubElement(dlbls, C + "showLegendKey", val="0")
        ET.SubElement(dlbls, C + "showVal", val="1" if chart.compact_labels is False else "0")
        ET.SubElement(dlbls, C + "showCatName", val="1" if chart.compact_labels is False else "0")
        ET.SubElement(dlbls, C + "showSerName", val="0")
        ET.SubElement(dlbls, C + "showPercent", val="1")
        ET.SubElement(dlbls, C + "showBubbleSize", val="0")
        ET.SubElement(dlbls, C + "showLeaderLines", val="1")
    elif ct == "doughnut":
        ET.SubElement(dlbls, C + "showLegendKey", val="0")
        ET.SubElement(dlbls, C + "showVal", val="1" if chart.compact_labels is False else "0")
        ET.SubElement(dlbls, C + "showCatName", val="1" if chart.compact_labels is False else "0")
        ET.SubElement(dlbls, C + "showSerName", val="0")
        ET.SubElement(dlbls, C + "showPercent", val="1")
        ET.SubElement(dlbls, C + "showBubbleSize", val="0")
    else:
        hide_val = ct in ("area_2d", "stacked_area_2d", "area_3d", "radar", "radar_marker", "percent_stacked_column")
        ET.SubElement(dlbls, C + "showLegendKey", val="0")
        ET.SubElement(dlbls, C + "showVal", val="0" if (hide_val or compact) else "1")
        ET.SubElement(dlbls, C + "showCatName", val="1" if compact else "0")
        ET.SubElement(dlbls, C + "showSerName", val="0")
        ET.SubElement(dlbls, C + "showPercent", val="0")


def _build_chart_xml(chart: ChartSpec, palette: Palette, font_family: str, xlsx_rel_id: str) -> bytes:
    """Build schema-clean native DrawingML ``<c:chartSpace>`` XML covering 22 2D/3D/Financial chart types."""
    issues = validate_chart_data(chart)
    if issues:
        raise ValueError("; ".join(item["detail"] for item in issues))

    nsmap = {"c": NS["c"], "a": NS["a"], "r": NS["r"]}
    cs = ET.Element(C + "chartSpace", nsmap=nsmap)
    ET.SubElement(cs, C + "roundedCorners", val="0")

    ch_el = ET.SubElement(cs, C + "chart")
    title_raw = (chart.title or "").strip()
    unit_raw = (chart.unit or "").strip()
    if title_raw or unit_raw:
        t_text = title_raw or "核心数据趋势"
        if unit_raw and f"({unit_raw.lower()})" not in t_text.lower() and unit_raw.lower() not in t_text.lower():
            t_text = f"{t_text} ({unit_raw})" if title_raw else f"单位: {unit_raw}"
        t_el = ET.SubElement(ch_el, C + "title")
        tx = ET.SubElement(t_el, C + "tx")
        rich = ET.SubElement(tx, C + "rich")
        ET.SubElement(rich, A + "bodyPr")
        ET.SubElement(rich, A + "lstStyle")
        p = ET.SubElement(rich, A + "p")
        r = ET.SubElement(p, A + "r")
        rpr = ET.SubElement(r, A + "rPr", lang="zh-CN", sz="1300", b="1")
        ET.SubElement(ET.SubElement(rpr, A + "solidFill"), A + "srgbClr", val="FFFFFF" if palette.is_dark_stage else clamp_hex(palette.primary))
        ET.SubElement(rpr, A + "latin", typeface=font_family)
        ET.SubElement(rpr, A + "ea", typeface=font_family)
        ET.SubElement(r, A + "t").text = t_text
        ET.SubElement(t_el, C + "overlay", val="0")
    else:
        ET.SubElement(ch_el, C + "autoTitleDeleted", val="1")

    ct = "column" if chart.chart_type == "auto" else chart.chart_type
    _append_view3d_and_surfaces(ch_el, ct, palette)

    pa = ET.SubElement(ch_el, C + "plotArea")
    ET.SubElement(pa, C + "layout")
    cats = [str(c) for c in chart.categories]
    series_list, suppress_labels, summary_idxs = _materialize_chart_series(chart)
    series_colors = _resolve_series_palette(chart, palette)

    is_combo = (ct == "combo_column_line")
    line_hex = ""
    if is_combo:
        bar_plot = ET.SubElement(pa, C + "barChart")
        ET.SubElement(bar_plot, C + "barDir", val="col")
        ET.SubElement(bar_plot, C + "grouping", val="clustered")
        ET.SubElement(bar_plot, C + "varyColors", val="0")
        n_bar = max(1, len(series_list) - 1)
        for si in range(n_bar):
            _emit_ser_node(
                bar_plot, si, series_list[si], "column",
                clamp_hex(series_colors[si % len(series_colors)]),
                cats, palette, font_family, series_colors,
            )
        _append_dlbls_block(
            bar_plot, "column", palette, font_family, chart,
            force_hide=(len(series_list) > 2), dlbl_pos="inBase",
        )
        ET.SubElement(bar_plot, C + "gapWidth", val="110")
        ET.SubElement(bar_plot, C + "overlap", val="-15")
        ET.SubElement(bar_plot, C + "axId", val="1001")
        ET.SubElement(bar_plot, C + "axId", val="1002")

        line_idx = len(series_list) - 1
        preferred_amber = "FBBF24" if palette.is_dark_stage else "D97706"
        line_hex = clamp_hex(
            preferred_amber if (line_idx == 1 and not chart.colors)
            else series_colors[line_idx % len(series_colors)]
        )
        line_plot = ET.SubElement(pa, C + "lineChart")
        ET.SubElement(line_plot, C + "grouping", val="standard")
        ET.SubElement(line_plot, C + "varyColors", val="0")
        _emit_ser_node(
            line_plot, line_idx, series_list[line_idx], "smooth_line", line_hex,
            cats, palette, font_family, series_colors,
            line_dlbl_pos="t", hide_data_labels=bool(chart.hide_data_labels), num_fmt=chart.num_fmt,
        )
        _append_dlbls_block(line_plot, "smooth_line", palette, font_family, chart, force_hide=True)
        ET.SubElement(line_plot, C + "axId", val="1003")
        ET.SubElement(line_plot, C + "axId", val="1004")
    else:
        if ct == "doughnut":
            plot_tag = ET.SubElement(pa, C + "doughnutChart")
            ET.SubElement(plot_tag, C + "varyColors", val="1")
        elif ct == "pie_2d":
            plot_tag = ET.SubElement(pa, C + "pieChart")
            ET.SubElement(plot_tag, C + "varyColors", val="1")
        elif ct == "pie_3d":
            plot_tag = ET.SubElement(pa, C + "pie3DChart")
            ET.SubElement(plot_tag, C + "varyColors", val="1")
        elif ct in _LINE_CHART_TYPES:
            plot_tag = ET.SubElement(pa, C + "lineChart")
            ET.SubElement(plot_tag, C + "grouping", val="standard")
            ET.SubElement(plot_tag, C + "varyColors", val="0")
        elif ct in _AREA_2D_TYPES:
            plot_tag = ET.SubElement(pa, C + "areaChart")
            ET.SubElement(plot_tag, C + "grouping", val="stacked" if ct == "stacked_area_2d" else "standard")
            ET.SubElement(plot_tag, C + "varyColors", val="0")
        elif ct in _BAR3D_SHAPES:
            plot_tag = ET.SubElement(pa, C + "bar3DChart")
            ET.SubElement(plot_tag, C + "barDir", val="bar" if ct == "bar_3d" else "col")
            ET.SubElement(plot_tag, C + "grouping", val="stacked" if ct == "stacked_column_3d" else "clustered")
            ET.SubElement(plot_tag, C + "varyColors", val="0")
        elif ct == "area_3d":
            plot_tag = ET.SubElement(pa, C + "area3DChart")
            ET.SubElement(plot_tag, C + "grouping", val="stacked")
            ET.SubElement(plot_tag, C + "varyColors", val="0")
        elif ct in _RADAR_TYPES:
            plot_tag = ET.SubElement(pa, C + "radarChart")
            ET.SubElement(plot_tag, C + "radarStyle", val="marker" if ct == "radar_marker" else "filled")
            ET.SubElement(plot_tag, C + "varyColors", val="0")
        else:
            plot_tag = ET.SubElement(pa, C + "barChart")
            ET.SubElement(plot_tag, C + "barDir", val="bar" if ct in ("bar", "stacked_bar") else "col")
            if ct == "percent_stacked_column":
                grp_mode = "percentStacked"
            elif ct in ("stacked_column", "stacked_bar", "waterfall"):
                grp_mode = "stacked"
            else:
                grp_mode = "clustered"
            ET.SubElement(plot_tag, C + "grouping", val=grp_mode)
            ET.SubElement(plot_tag, C + "varyColors", val="0")

        is_wf = (ct == "waterfall")
        single_bar_peak: tuple[int, str] | None = None
        if (
            len(series_list) == 1
            and not is_wf
            and ct not in ("stacked_column", "stacked_bar", "stacked_column_3d", "percent_stacked_column")
            and (ct in _BAR3D_SHAPES or ct in ("column", "bar"))
            and len(cats) >= 2
        ):
            vals_0 = [float(v) for v in series_list[0].values[:len(cats)]]
            if max(vals_0) > min(vals_0):
                p_idx = max(range(len(vals_0)), key=lambda i: vals_0[i])
                p_hex = clamp_hex(palette.highlight if clamp_hex(palette.highlight) != clamp_hex(series_colors[0]) else (series_colors[1] if len(series_colors) > 1 else palette.accent))
                single_bar_peak = (p_idx, p_hex)

        per_ser_line_pos = ct in _LINE_CHART_TYPES and not chart.hide_data_labels
        for si, ser in enumerate(series_list):
            if is_wf:
                if si == 1:
                    s_hex = "10B981" if palette.is_dark_stage else "059669"
                elif si == 2:
                    s_hex = "FB7185" if palette.is_dark_stage else "E11D48"
                else:
                    s_hex = "000000"
            else:
                s_hex = clamp_hex(series_colors[si % len(series_colors)])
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
                is_waterfall=is_wf,
                suppress_labels=suppress_labels,
                summary_idxs=summary_idxs,
                shape_ct=_BAR3D_SHAPES.get(ct),
                line_dlbl_pos=(("t" if si % 2 == 0 else "b") if per_ser_line_pos else None),
                hide_data_labels=bool(chart.hide_data_labels),
                num_fmt=chart.num_fmt,
                peak_highlight=single_bar_peak,
            )

        plot_dlbl_pos: str | None = None
        if ct == "pie_2d":
            plot_dlbl_pos = "bestFit"
        elif ct in ("column", "bar"):
            plot_dlbl_pos = "outEnd" if len(series_list) == 1 else "inEnd"
        elif ct in ("stacked_column", "stacked_bar"):
            plot_dlbl_pos = "ctr"

        _append_dlbls_block(
            plot_tag, ct, palette, font_family, chart,
            force_hide=(is_wf or per_ser_line_pos),
            dlbl_pos=plot_dlbl_pos,
        )

        if ct == "doughnut":
            ET.SubElement(plot_tag, C + "firstSliceAng", val="0")
            ET.SubElement(plot_tag, C + "holeSize", val="54")
        elif ct == "pie_2d":
            ET.SubElement(plot_tag, C + "firstSliceAng", val="0")
        elif ct != "pie_3d":
            if ct in _STACKED_2D_BAR_TYPES or ct == "waterfall":
                ET.SubElement(plot_tag, C + "gapWidth", val="75" if ct == "waterfall" else "85")
                ET.SubElement(plot_tag, C + "overlap", val="100")
            elif ct in ("column", "bar"):
                ET.SubElement(plot_tag, C + "gapWidth", val="115" if len(series_list) == 1 else "95")
                ET.SubElement(plot_tag, C + "overlap", val="-18")
            elif ct in _BAR3D_SHAPES:
                ET.SubElement(plot_tag, C + "gapWidth", val="125")
                ET.SubElement(plot_tag, C + "gapDepth", val="165")
                ET.SubElement(plot_tag, C + "shape", val=_BAR3D_SHAPES[ct])
            elif ct == "area_3d":
                ET.SubElement(plot_tag, C + "gapDepth", val="150")
            ET.SubElement(plot_tag, C + "axId", val="1001")
            ET.SubElement(plot_tag, C + "axId", val="1002")

    if ct not in _CIRCULAR_TYPES:
        is_horiz = ct in _HORIZ_BAR_TYPES
        cat_ax = ET.SubElement(pa, C + "catAx")
        ET.SubElement(cat_ax, C + "axId", val="1001")
        ET.SubElement(ET.SubElement(cat_ax, C + "scaling"), C + "orientation", val="maxMin" if is_horiz else "minMax")
        ET.SubElement(cat_ax, C + "delete", val="0")
        ET.SubElement(cat_ax, C + "axPos", val="l" if is_horiz else "b")
        if ct in _RADAR_TYPES:
            cmg = ET.SubElement(cat_ax, C + "majorGridlines")
            cmg_ln = ET.SubElement(ET.SubElement(cmg, C + "spPr"), A + "ln", w="6350")
            ET.SubElement(ET.SubElement(cmg_ln, A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_border))
        ET.SubElement(cat_ax, C + "majorTickMark", val="none")
        ET.SubElement(cat_ax, C + "minorTickMark", val="none")
        ET.SubElement(cat_ax, C + "tickLblPos", val="nextTo")
        ca_sp = ET.SubElement(cat_ax, C + "spPr")
        ET.SubElement(ET.SubElement(ET.SubElement(ca_sp, A + "ln", w="9525"), A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_border))
        if ct in _RADAR_TYPES:
            ca_clr = "FFFFFF" if palette.is_dark_stage else clamp_hex(palette.text_main)
            _append_axis_txpr(cat_ax, font_family, "1100", ca_clr, bold=True)
        else:
            _append_axis_txpr(cat_ax, font_family, "1000", palette.text_muted)
        ET.SubElement(cat_ax, C + "crossAx", val="1002")

        val_ax = ET.SubElement(pa, C + "valAx")
        ET.SubElement(val_ax, C + "axId", val="1002")
        ET.SubElement(ET.SubElement(val_ax, C + "scaling"), C + "orientation", val="minMax")
        ET.SubElement(val_ax, C + "delete", val="0")
        ET.SubElement(val_ax, C + "axPos", val="b" if is_horiz else "l")
        mg = ET.SubElement(val_ax, C + "majorGridlines")
        mg_ln = ET.SubElement(ET.SubElement(mg, C + "spPr"), A + "ln", w="6350")
        ET.SubElement(ET.SubElement(mg_ln, A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_border))
        ET.SubElement(mg_ln, A + "prstDash", val="dash")
        if ct == "percent_stacked_column":
            ET.SubElement(val_ax, C + "numFmt", formatCode="0%", sourceLinked="0")
        elif chart.num_fmt:
            ET.SubElement(val_ax, C + "numFmt", formatCode=str(chart.num_fmt), sourceLinked="0")
        ET.SubElement(val_ax, C + "majorTickMark", val="none")
        ET.SubElement(val_ax, C + "minorTickMark", val="none")
        ET.SubElement(val_ax, C + "tickLblPos", val="none" if ct in _RADAR_TYPES else "nextTo")
        va_sp = ET.SubElement(val_ax, C + "spPr")
        ET.SubElement(ET.SubElement(va_sp, A + "ln"), A + "noFill")
        _append_axis_txpr(val_ax, font_family, "950", palette.text_muted)
        ET.SubElement(val_ax, C + "crossAx", val="1001")
        if ct in _BAR3D_SHAPES or ct in ("area_3d", "combo_column_line", "waterfall") or ct in _RADAR_TYPES:
            ET.SubElement(val_ax, C + "crossBetween", val="between")

        if is_combo:
            cat_ax2 = ET.SubElement(pa, C + "catAx")
            ET.SubElement(cat_ax2, C + "axId", val="1003")
            ET.SubElement(ET.SubElement(cat_ax2, C + "scaling"), C + "orientation", val="minMax")
            ET.SubElement(cat_ax2, C + "delete", val="1")
            ET.SubElement(cat_ax2, C + "axPos", val="t")
            ET.SubElement(cat_ax2, C + "majorTickMark", val="none")
            ET.SubElement(cat_ax2, C + "minorTickMark", val="none")
            ET.SubElement(cat_ax2, C + "tickLblPos", val="none")
            ET.SubElement(cat_ax2, C + "crossAx", val="1004")
            ET.SubElement(cat_ax2, C + "crosses", val="autoZero")

            val_ax2 = ET.SubElement(pa, C + "valAx")
            ET.SubElement(val_ax2, C + "axId", val="1004")
            ET.SubElement(ET.SubElement(val_ax2, C + "scaling"), C + "orientation", val="minMax")
            ET.SubElement(val_ax2, C + "delete", val="0")
            ET.SubElement(val_ax2, C + "axPos", val="r")
            ET.SubElement(val_ax2, C + "majorTickMark", val="none")
            ET.SubElement(val_ax2, C + "minorTickMark", val="none")
            ET.SubElement(val_ax2, C + "tickLblPos", val="nextTo")
            va2_sp = ET.SubElement(val_ax2, C + "spPr")
            ET.SubElement(ET.SubElement(va2_sp, A + "ln"), A + "noFill")
            _append_axis_txpr(val_ax2, font_family, "950", line_hex or palette.highlight, bold=True)
            ET.SubElement(val_ax2, C + "crossAx", val="1003")
            ET.SubElement(val_ax2, C + "crosses", val="max")
            ET.SubElement(val_ax2, C + "crossBetween", val="between")

    pa_sp = ET.SubElement(pa, C + "spPr")
    ET.SubElement(pa_sp, A + "noFill")
    ET.SubElement(ET.SubElement(pa_sp, A + "ln"), A + "noFill")
    cs_sp = ET.SubElement(cs, C + "spPr")
    ET.SubElement(cs_sp, A + "noFill")
    ET.SubElement(ET.SubElement(cs_sp, A + "ln"), A + "noFill")

    show_legend = (len(series_list) > 1) or (ct in _CIRCULAR_TYPES)
    if show_legend:
        leg = ET.SubElement(ch_el, C + "legend")
        ET.SubElement(leg, C + "legendPos", val="b" if ct in _CIRCULAR_TYPES else "t")
        if ct == "waterfall":
            le = ET.SubElement(leg, C + "legendEntry")
            ET.SubElement(le, C + "idx", val="0")
            ET.SubElement(le, C + "delete", val="1")
        ET.SubElement(leg, C + "overlay", val="0")
        leg_tx = ET.SubElement(leg, C + "txPr")
        ET.SubElement(leg_tx, A + "bodyPr")
        ET.SubElement(leg_tx, A + "lstStyle")
        leg_rpr = ET.SubElement(ET.SubElement(ET.SubElement(leg_tx, A + "p"), A + "pPr"), A + "defRPr", sz="950")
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
) -> tuple[bytes, bytes]:
    """Compile a standalone native ``<c:chartSpace>`` XML and backing ``.xlsx`` workbook."""
    issues = validate_chart_data(chart_spec)
    if issues:
        raise ValueError("; ".join(item["detail"] for item in issues))
    spec = ChartSpec.model_validate(chart_spec) if isinstance(chart_spec, dict) else chart_spec
    return (
        _build_chart_xml(spec, palette, font_family, xlsx_rel_id),
        _build_chart_xlsx_bytes(spec),
    )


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
    if is_dark:
        flare = render_hud_edge_flare_rgba(palette, size=(640, 36))
        inject_picture_box(
            tree, slide_rels_root, new_parts, nxt, "chart_flare", flare,
            chart_x + 0.6, vy - 0.05, min(4.8, chart_w - 1.2), 0.11,
            prst="rect", corner_radius_in=None, preserve_rgba=True, media_prefix="chflr",
        )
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
    callout_txt = resolve_peak_callout(
        chart_spec.peak_callout,
        chart_spec.categories,
        chart_spec.series,
        chart_spec.unit,
    )
    has_ped_rim = bool(is_dark and chart_spec.show_pedestal and chart_spec.chart_type in _VIEW3D_PRESETS)
    top_pad = 0.44 if callout_txt else 0.14
    bot_pad = 0.22 if has_ped_rim else 0.14

    chart_part = f"ppt/charts/chart{chart_counter}.xml"
    chart_rels_part = f"ppt/charts/_rels/chart{chart_counter}.xml.rels"
    xlsx_part = f"ppt/embeddings/Microsoft_Excel_Worksheet{chart_counter}.xlsx"

    chart_xml_bytes, xlsx_bytes = build_standalone_chart_parts(chart_spec, palette, font, "rId1")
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
    ET.SubElement(xf, A + "off", x=str(round((chart_x + 0.18) * EMU)), y=str(round((vy + top_pad) * EMU)))
    ET.SubElement(xf, A + "ext", cx=str(round((chart_w - 0.36) * EMU)), cy=str(round(max(2.2, vh - top_pad - bot_pad) * EMU)))
    gr = ET.SubElement(gf, A + "graphic")
    gd = ET.SubElement(gr, A + "graphicData", uri="http://schemas.openxmlformats.org/drawingml/2006/chart")
    ET.SubElement(gd, C + "chart", **{R + "id": ch_rid})
    nxt += 1

    if has_ped_rim:
        rim_png = render_hud_edge_flare_rgba(palette, size=(720, 44))
        ped_h = 0.09
        ped_w = round(max(2.4, min(6.2, chart_w - 0.80)), 3)
        ped_x = round(chart_x + (chart_w - ped_w) * 0.5, 4)
        ped_y = round(vy + vh - 0.12, 4)
        inject_picture_box(
            tree, slide_rels_root, new_parts, nxt, "chart_pedestal", rim_png,
            ped_x, ped_y, ped_w, ped_h,
            prst="rect", corner_radius_in=None, preserve_rgba=True, media_prefix="chped",
        )
        nxt += 1

    if callout_txt:
        resolved_f, _ = substitute_cjk_or_latin_font(font)
        m = measure_text(callout_txt, resolved_f, 10.5, 4.2, 0.31, bold=True, margin_in=0.0, leading=1.15)
        badge_w = round(max(1.25, min(min(4.0, chart_w * 0.45), m["max_width_pt"] / 72.0 + 0.36)), 3)
        badge_h = 0.31
        badge_x = round(chart_x + chart_w - badge_w - 0.16, 4)
        badge_y = round(vy + 0.09, 4)
        badge_fg = (
            palette.highlight
            if wcag_contrast(palette.highlight, palette.card_bg) >= 4.5
            else ("FFFFFF" if is_dark else best_text_on(palette.card_bg, light_hex="FFFFFF", dark_hex=palette.primary))
        )
        badge_sp = make_shape_sp(
            nxt, "chart_peak_callout", badge_x, badge_y, badge_w, badge_h,
            prst="roundRect", corner_radius_in=0.17,
            solid_hex=palette.card_bg, solid_alpha=0.95 if is_dark else 0.98,
            border_hex=palette.highlight, border_pt=1.25, border_alpha=0.95,
            glow_hex=palette.highlight if is_dark else None, glow_rad_pt=6.0, glow_alpha=0.35,
        )
        attach_text_body(
            badge_sp, [callout_txt], font_family=font, font_pt=10.5, min_font_pt=8.5, bold=True,
            color_hex=badge_fg, align="ctr", anchor="ctr",
            l_ins_in=0.08, r_ins_in=0.08, t_ins_in=0.02, b_ins_in=0.02,
            box_in=(badge_w, badge_h), leading=1.15, space_after_pt=0.0,
        )
        tree.append(badge_sp)
        nxt += 1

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

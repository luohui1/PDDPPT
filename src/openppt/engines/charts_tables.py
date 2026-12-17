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
    mix_hex,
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
    if palette.mode == "scientific" or (not palette.is_dark_stage and len(chart.series) >= 2):
        return "line_2d" if _categories_look_like_time_trend(chart.categories) else "column_2d"
    return "cylinder_3d"


def _resolve_series_palette(chart: ChartSpec, palette: Palette, *, count: int | None = None) -> list[str]:
    ct = resolve_chart_type(chart, palette)
    need = count if count is not None else max(6, len(chart.series), len(chart.categories) if ct in _CIRCULAR_TYPES else 6)
    custom = [clamp_hex(c) for c in (chart.colors or []) if str(c).strip().lstrip("#")]
    seeds = custom if custom else [clamp_hex(c) for c in palette.chart_series]
    return list(ensure_distinct_chart_series(seeds, palette.card_bg, count=need))


def _materialize_chart_series(chart: ChartSpec, palette: Palette | None = None) -> list[ChartSeriesSpec]:
    """Return effective OOXML/Excel series list for 3D and 2D chart types."""
    if palette is not None:
        ct = resolve_chart_type(chart, palette)
    else:
        ct = "cylinder_3d" if chart.chart_type == "auto" else chart.chart_type
    if ct in _CIRCULAR_TYPES:
        return list(chart.series or [])[:1]
    return list(chart.series or [])


def _build_chart_xlsx_bytes(chart: ChartSpec, palette: Palette | None = None) -> bytes:
    """Synthesize a valid minimal OOXML `.xlsx` workbook backing a validated native chart."""
    issues = validate_chart_data(chart)
    if issues:
        raise ValueError("; ".join(item["detail"] for item in issues))

    cats = list(chart.categories)
    series = _materialize_chart_series(chart, palette)
    rows_xml: list[str] = []
    hdr_cells = ['<c r="A1" t="inlineStr"><is><t>类别</t></is></c>']
    for si, ser in enumerate(series, start=2):
        col = _col_letter(si)
        name_esc = _scrub_dots(ser.name).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        hdr_cells.append(f'<c r="{col}1" t="inlineStr"><is><t>{name_esc}</t></is></c>')
    rows_xml.append(f'<row r="1">{"".join(hdr_cells)}</row>')

    for ci, cat in enumerate(cats, start=2):
        cat_esc = _scrub_dots(str(cat)).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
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
    "cylinder_3d": {"rotX": "12", "rotY": "0", "depthPercent": "110", "rAngAx": "1", "perspective": "0"},
    "column_3d": {"rotX": "15", "rotY": "20", "depthPercent": "108", "rAngAx": "1", "perspective": "0"},
    "stacked_column_3d": {"rotX": "15", "rotY": "20", "depthPercent": "105", "rAngAx": "1", "perspective": "0"},
    "percent_stacked_column_3d": {"rotX": "15", "rotY": "20", "depthPercent": "105", "rAngAx": "1", "perspective": "0"},
    "cone_3d": {"rotX": "12", "rotY": "0", "depthPercent": "110", "rAngAx": "1", "perspective": "0"},
    "pyramid_3d": {"rotX": "15", "rotY": "20", "depthPercent": "110", "rAngAx": "1", "perspective": "0"},
    "bar_3d": {"rotX": "14", "rotY": "18", "depthPercent": "110", "rAngAx": "1", "perspective": "0"},
    "area_3d": {"rotX": "15", "rotY": "20", "depthPercent": "125", "rAngAx": "1", "perspective": "0"},
    "pie_3d": {"rotX": "50", "rotY": "320", "depthPercent": "100", "rAngAx": "0"},
}

VIEW3D_CHART_TYPES: frozenset[str] = frozenset(_VIEW3D_PRESETS.keys())

_BAR3D_SHAPES: dict[str, str] = {
    "cylinder_3d": "cylinder",
    "column_3d": "box",
    "bar_3d": "box",
    "stacked_column_3d": "box",
    "percent_stacked_column_3d": "box",
    "cone_3d": "cone",
    "pyramid_3d": "pyramid",
}

_CHART_TYPES_2D: frozenset[str] = frozenset(CHART_TYPES_2D)
_BAR2D_TYPES: frozenset[str] = frozenset({"column_2d", "bar_2d", "stacked_column_2d"})
_HORIZ_BAR_TYPES: frozenset[str] = frozenset({"bar_3d", "bar_2d"})
_CIRCULAR_TYPES: frozenset[str] = frozenset({"pie_3d", "doughnut_2d"})
_LINE2D_MARKERS: tuple[str, ...] = ("circle", "diamond", "square", "triangle")
_TREND_ARROW_TYPES: frozenset[str] = frozenset({
    "cylinder_3d",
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
        sp3d = ET.SubElement(sp_pr, A + "sp3d", contourW="12700", prstMaterial="warmMatte")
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
    """Attach publication-grade 2D Nature/Economist DrawingML styling onto ``ser_el``."""
    sp_pr = ET.SubElement(ser_el, C + "spPr")
    hx = clamp_hex(s_hex)
    if chart_type == "doughnut_2d":
        ET.SubElement(sp_pr, A + "noFill")
        ET.SubElement(ET.SubElement(sp_pr, A + "ln"), A + "noFill")
        _append_circular_dpt_fills(
            ser_el,
            n_cats,
            palette,
            series_colors,
            explode_first=False,
            flat_2d=True,
        )
    elif chart_type == "line_2d":
        ET.SubElement(sp_pr, A + "noFill")
        ln = ET.SubElement(sp_pr, A + "ln", w="28575", cap="rnd")
        ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=hx)
        ET.SubElement(ln, A + "round")
        marker = ET.SubElement(ser_el, C + "marker")
        ET.SubElement(marker, C + "symbol", val=_LINE2D_MARKERS[si % len(_LINE2D_MARKERS)])
        ET.SubElement(marker, C + "size", val="6")
        msp = ET.SubElement(marker, C + "spPr")
        ET.SubElement(ET.SubElement(msp, A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_bg))
        mln = ET.SubElement(msp, A + "ln", w="19050")
        ET.SubElement(ET.SubElement(mln, A + "solidFill"), A + "srgbClr", val=hx)
    elif chart_type == "area_2d":
        sf = ET.SubElement(sp_pr, A + "solidFill")
        sc = ET.SubElement(sf, A + "srgbClr", val=hx)
        ET.SubElement(sc, A + "alpha", val="36000")
        ln = ET.SubElement(sp_pr, A + "ln", w="25400", cap="rnd")
        ET.SubElement(ET.SubElement(ln, A + "solidFill"), A + "srgbClr", val=hx)
    else:
        # column_2d, bar_2d, stacked_column_2d: crisp flat publication fills
        ET.SubElement(ET.SubElement(sp_pr, A + "solidFill"), A + "srgbClr", val=hx)
        ET.SubElement(ET.SubElement(sp_pr, A + "ln"), A + "noFill")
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
    if chart_type in _CHART_TYPES_2D:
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
        no_wire = chart_type in ("cylinder_3d", "cone_3d", "pyramid_3d")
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
        peak_highlight=peak_highlight,
        si=si,
    )

    cat_el = ET.SubElement(ser_el, C + "cat")
    csr = ET.SubElement(cat_el, C + "strRef")
    ET.SubElement(csr, C + "f").text = f"Sheet1!$A$2:$A${n_cats + 1}"
    csc = ET.SubElement(csr, C + "strCache")
    ET.SubElement(csc, C + "ptCount", val=str(n_cats))
    for ci, c_name in enumerate(cats):
        ET.SubElement(ET.SubElement(csc, C + "pt", idx=str(ci)), C + "v").text = _scrub_dots(str(c_name))

    val_el = ET.SubElement(ser_el, C + "val")
    nr = ET.SubElement(val_el, C + "numRef")
    ET.SubElement(nr, C + "f").text = f"Sheet1!${col_let}$2:${col_let}${n_cats + 1}"
    nc = ET.SubElement(nr, C + "numCache")
    ET.SubElement(nc, C + "formatCode").text = "General"
    ET.SubElement(nc, C + "ptCount", val=str(n_cats))
    for ci in range(n_cats):
        v = float(ser.values[ci])
        ET.SubElement(ET.SubElement(nc, C + "pt", idx=str(ci)), C + "v").text = str(v)

    if shape_ct:
        ET.SubElement(ser_el, C + "shape", val=shape_ct)
    elif style_ct == "line_2d":
        ET.SubElement(ser_el, C + "smooth", val="1")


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
    multi_col = (ct in _BAR3D_SHAPES or ct in _BAR2D_TYPES) and ct not in ("stacked_column_3d", "percent_stacked_column_3d", "stacked_column_2d") and len(chart.series) > 1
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
        crowded_2d = (
            ct in ("stacked_column_2d", "area_2d")
            or len(chart.series) > 3
            or len(chart.categories) > 10
        )
        ET.SubElement(dlbls, C + "showLegendKey", val="0")
        ET.SubElement(dlbls, C + "showVal", val="0" if (crowded_2d or compact) else "1")
        ET.SubElement(dlbls, C + "showCatName", val="1" if compact else "0")
        ET.SubElement(dlbls, C + "showSerName", val="0")
        ET.SubElement(dlbls, C + "showPercent", val="0")
    else:
        hide_val = ct in ("area_3d", "percent_stacked_column_3d")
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
    cats = [_scrub_dots(str(c)) for c in chart.categories]
    series_list = _materialize_chart_series(chart, palette)
    series_colors = _resolve_series_palette(
        chart,
        palette,
        count=max(6, len(cats) if ct in _CIRCULAR_TYPES else len(series_list)),
    )

    if ct == "pie_3d":
        plot_tag = ET.SubElement(pa, C + "pie3DChart")
        ET.SubElement(plot_tag, C + "varyColors", val="1")
    elif ct == "doughnut_2d":
        plot_tag = ET.SubElement(pa, C + "doughnutChart")
        ET.SubElement(plot_tag, C + "varyColors", val="1")
    elif ct == "area_3d":
        plot_tag = ET.SubElement(pa, C + "area3DChart")
        ET.SubElement(plot_tag, C + "grouping", val="stacked")
        ET.SubElement(plot_tag, C + "varyColors", val="0")
    elif ct == "area_2d":
        plot_tag = ET.SubElement(pa, C + "areaChart")
        ET.SubElement(plot_tag, C + "grouping", val="standard")
        ET.SubElement(plot_tag, C + "varyColors", val="0")
    elif ct == "line_2d":
        plot_tag = ET.SubElement(pa, C + "lineChart")
        ET.SubElement(plot_tag, C + "grouping", val="standard")
        ET.SubElement(plot_tag, C + "varyColors", val="0")
    elif ct in _BAR2D_TYPES:
        plot_tag = ET.SubElement(pa, C + "barChart")
        ET.SubElement(plot_tag, C + "barDir", val="bar" if ct == "bar_2d" else "col")
        grp_mode = "stacked" if ct == "stacked_column_2d" else "clustered"
        ET.SubElement(plot_tag, C + "grouping", val=grp_mode)
        ET.SubElement(plot_tag, C + "varyColors", val="0")
    else:
        plot_tag = ET.SubElement(pa, C + "bar3DChart")
        ET.SubElement(plot_tag, C + "barDir", val="bar" if ct == "bar_3d" else "col")
        if ct == "percent_stacked_column_3d":
            grp_mode = "percentStacked"
        elif ct == "stacked_column_3d":
            grp_mode = "stacked"
        else:
            grp_mode = "clustered"
        ET.SubElement(plot_tag, C + "grouping", val=grp_mode)
        ET.SubElement(plot_tag, C + "varyColors", val="0")

    single_bar_peak: tuple[int, str] | None = None
    if (
        not is_2d
        and len(series_list) == 1
        and ct in _BAR3D_SHAPES
        and ct not in ("stacked_column_3d", "percent_stacked_column_3d")
        and len(cats) >= 2
    ):
        vals_0 = [float(v) for v in series_list[0].values[:len(cats)]]
        if max(vals_0) > min(vals_0):
            p_idx = max(range(len(vals_0)), key=lambda i: vals_0[i])
            p_hex = clamp_hex(
                palette.highlight
                if clamp_hex(palette.highlight) != clamp_hex(series_colors[0])
                else (series_colors[1] if len(series_colors) > 1 else palette.accent)
            )
            single_bar_peak = (p_idx, p_hex)

    for si, ser in enumerate(series_list):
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
            shape_ct=_BAR3D_SHAPES.get(ct) if not is_2d else None,
            peak_highlight=single_bar_peak,
        )

    _append_dlbls_block(plot_tag, ct, palette, font_family, chart, is_mini_box=is_mini_box)

    if ct in _BAR2D_TYPES:
        gap_w = "115" if ct == "stacked_column_2d" else ("125" if len(series_list) == 1 else "120")
        ET.SubElement(plot_tag, C + "gapWidth", val=gap_w)
        ET.SubElement(plot_tag, C + "overlap", val="100" if ct == "stacked_column_2d" else "-15")
        ET.SubElement(plot_tag, C + "axId", val="1001")
        ET.SubElement(plot_tag, C + "axId", val="1002")
    elif ct == "line_2d":
        ET.SubElement(plot_tag, C + "marker", val="1")
        ET.SubElement(plot_tag, C + "smooth", val="1")
        ET.SubElement(plot_tag, C + "axId", val="1001")
        ET.SubElement(plot_tag, C + "axId", val="1002")
    elif ct == "area_2d":
        ET.SubElement(plot_tag, C + "axId", val="1001")
        ET.SubElement(plot_tag, C + "axId", val="1002")
    elif ct == "doughnut_2d":
        ET.SubElement(plot_tag, C + "firstSliceAng", val="0")
        ET.SubElement(plot_tag, C + "holeSize", val="58")
    elif ct in _BAR3D_SHAPES:
        gap_w = "105" if ct in ("stacked_column_3d", "percent_stacked_column_3d") else ("125" if len(series_list) == 1 else "115")
        ET.SubElement(plot_tag, C + "gapWidth", val=gap_w)
        ET.SubElement(plot_tag, C + "gapDepth", val="150")
        ET.SubElement(plot_tag, C + "shape", val=_BAR3D_SHAPES[ct])
        ET.SubElement(plot_tag, C + "axId", val="1001")
        ET.SubElement(plot_tag, C + "axId", val="1002")
    elif ct == "area_3d":
        ET.SubElement(plot_tag, C + "gapDepth", val="150")
        ET.SubElement(plot_tag, C + "axId", val="1001")
        ET.SubElement(plot_tag, C + "axId", val="1002")

    if ct not in _CIRCULAR_TYPES:
        is_horiz = ct in _HORIZ_BAR_TYPES
        ax_lbl_clr = mix_hex(palette.text_main, palette.text_muted, 0.25) if palette.is_dark_stage else palette.text_muted
        grid_clr = mix_hex(palette.card_border, palette.card_bg, 0.30 if is_2d else 0.0)
        cat_ax = ET.SubElement(pa, C + "catAx")
        ET.SubElement(cat_ax, C + "axId", val="1001")
        ET.SubElement(ET.SubElement(cat_ax, C + "scaling"), C + "orientation", val="maxMin" if is_horiz else "minMax")
        ET.SubElement(cat_ax, C + "delete", val="0")
        ET.SubElement(cat_ax, C + "axPos", val="l" if is_horiz else "b")
        ET.SubElement(cat_ax, C + "majorTickMark", val="out" if is_2d else "none")
        ET.SubElement(cat_ax, C + "minorTickMark", val="none")
        ET.SubElement(cat_ax, C + "tickLblPos", val="nextTo")
        ca_sp = ET.SubElement(cat_ax, C + "spPr")
        ET.SubElement(ET.SubElement(ET.SubElement(ca_sp, A + "ln", w="9525"), A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.card_border))
        cat_ax_sz = "700" if is_mini_box else ("1000" if is_2d else "1050")
        _append_axis_txpr(cat_ax, font_family, cat_ax_sz, ax_lbl_clr, bold=(not is_2d and not is_mini_box))
        ET.SubElement(cat_ax, C + "crossAx", val="1002")

        val_ax = ET.SubElement(pa, C + "valAx")
        ET.SubElement(val_ax, C + "axId", val="1002")
        ET.SubElement(ET.SubElement(val_ax, C + "scaling"), C + "orientation", val="minMax")
        ET.SubElement(val_ax, C + "delete", val="0")
        ET.SubElement(val_ax, C + "axPos", val="b" if is_horiz else "l")
        mg = ET.SubElement(val_ax, C + "majorGridlines")
        mg_ln = ET.SubElement(ET.SubElement(mg, C + "spPr"), A + "ln", w="6350")
        ET.SubElement(ET.SubElement(mg_ln, A + "solidFill"), A + "srgbClr", val=clamp_hex(grid_clr))
        ET.SubElement(mg_ln, A + "prstDash", val="dash")
        if ct == "percent_stacked_column_3d":
            ET.SubElement(val_ax, C + "numFmt", formatCode="0%", sourceLinked="0")
        elif chart.num_fmt:
            ET.SubElement(val_ax, C + "numFmt", formatCode=str(chart.num_fmt), sourceLinked="0")
        ET.SubElement(val_ax, C + "majorTickMark", val="none")
        ET.SubElement(val_ax, C + "minorTickMark", val="none")
        ET.SubElement(val_ax, C + "tickLblPos", val="nextTo")
        va_sp = ET.SubElement(val_ax, C + "spPr")
        ET.SubElement(ET.SubElement(va_sp, A + "ln"), A + "noFill")
        val_ax_sz = "700" if is_mini_box else ("950" if is_2d else "1000")
        _append_axis_txpr(val_ax, font_family, val_ax_sz, ax_lbl_clr)
        ET.SubElement(val_ax, C + "crossAx", val="1001")
        ET.SubElement(val_ax, C + "crossBetween", val="midCat" if ct in ("line_2d", "area_2d") else "between")

    pa_sp = ET.SubElement(pa, C + "spPr")
    ET.SubElement(pa_sp, A + "noFill")
    ET.SubElement(ET.SubElement(pa_sp, A + "ln"), A + "noFill")
    cs_sp = ET.SubElement(cs, C + "spPr")
    ET.SubElement(cs_sp, A + "noFill")
    ET.SubElement(ET.SubElement(cs_sp, A + "ln"), A + "noFill")

    show_legend = (not is_mini_box or (len(series_list) > 1 and float(chart_box_pt[3]) >= 132.0)) and (
        (len(series_list) > 1) or (ct in _CIRCULAR_TYPES and not is_mini_box)
    )
    if show_legend:
        leg = ET.SubElement(ch_el, C + "legend")
        ET.SubElement(leg, C + "legendPos", val="b" if ct in _CIRCULAR_TYPES else "t")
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
    is_dark: bool = True,
) -> dict[str, Any] | None:
    """Evaluate real chart data for 3D trend arrow / bar_3d TOP 1 pairing (zero fabrication)."""
    ct = "cylinder_3d" if chart_type == "auto" else str(chart_type or "").strip().lower()
    if show_trend_arrow is False:
        return None
    if show_trend_arrow == "auto" and not is_dark:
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

    if ct == "bar_3d":
        if n_cats < 2:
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

    if ct not in _TREND_ARROW_TYPES or n_cats < 3:
        return None

    if ct in ("stacked_column_3d", "area_3d"):
        vals = [sum(s[i] for s in mat_ser) for i in range(n_cats)]
    else:
        vals = [max(s[i] for s in mat_ser) for i in range(n_cats)]

    start_v = vals[0]
    end_v = vals[-1]
    peak_idx = max(range(n_cats), key=lambda i: vals[i])
    peak_v = vals[peak_idx]
    if peak_v <= 0 or end_v <= 0 or peak_idx < n_cats // 2:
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

    early_max = max(vals[: max(1, n_cats // 2)])
    return {
        "kind": "up_arrow",
        "peak_idx": peak_idx,
        "peak_val": peak_v,
        "n_cats": n_cats,
        "cats": cats,
        "vals": vals,
        "early_max_ratio": early_max / max(1e-9, peak_v),
        "pill": pill,
        "delta_txt": delta_txt,
        "has_multi_series": len(mat_ser) > 1,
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
) -> int:
    """Mount 3D holographic pedestal (behind chart) and data-anchored 3D trend arrow / bar spine."""
    ct = "cylinder_3d" if chart_type == "auto" else str(chart_type or "").strip().lower()
    gf_x, gf_y, gf_w, gf_h = gf_box_in
    cont_x, _, cont_w, _ = container_box_in if container_box_in is not None else gf_box_in
    is_dark = palette.is_dark_stage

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
        elif ct == "bar_3d":
            ped_png = render_holo_stage_pedestal_rgba(palette, kind="platform", size=(1400, 260))
            ped_w = round(gf_w * 0.87, 3)
            ped_h = round(min(0.42, gf_h * 0.090), 3)
            ped_x = round(gf_x + gf_w * 0.10, 4)
            ped_y = round(gf_y + gf_h * 0.885, 4)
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

    if trend_info["kind"] == "up_arrow" and gf_w >= 2.2 and gf_h >= 1.6:
        vals = [float(v) for v in (trend_info.get("vals") or [])]
        n_c = max(3, int(trend_info.get("n_cats", len(vals) or 3)))
        p_i = max(1, min(n_c - 1, int(trend_info.get("peak_idx", n_c - 1))))
        has_leg = bool(trend_info.get("has_multi_series"))
        has_labels = ct not in ("stacked_column_3d", "percent_stacked_column_3d", "area_3d")

        # Derive actual plot bounds inside the native chart frame (calibrated to COM 3D projection)
        plot_x0 = gf_x + min(gf_w * 0.17, max(0.74, 0.44 + 0.062 * gf_w))
        plot_x1 = gf_x + gf_w - min(gf_w * 0.10, max(0.28, 0.065 * gf_w))
        plot_w = max(1.2, plot_x1 - plot_x0)
        plot_y_top = gf_y + (0.195 if has_leg else 0.135) * gf_h
        plot_y_bot = gf_y + 0.855 * gf_h
        plot_h = max(1.0, plot_y_bot - plot_y_top)

        y_min = 0.0 if (not vals or min(vals) >= 0.0) else -_infer_nice_y_max(abs(min(vals)))
        y_max = _infer_nice_y_max(max(vals) if vals else 1.0)
        y_span = max(1e-9, y_max - y_min)

        cat_step = plot_w / n_c
        cat_xs = [plot_x0 + (i + 0.5) * cat_step for i in range(n_c)]
        bar_ys = [
            plot_y_bot - ((max(y_min, vals[i] if i < len(vals) else 0.0) - y_min) / y_span) * plot_h
            for i in range(n_c)
        ]
        lbl_clear = 0.48 if has_labels else 0.22
        safe_ys = [max(plot_y_top + 0.02, bar_ys[i] - lbl_clear) for i in range(n_c)]

        ax0 = cat_xs[0] + min(0.16, cat_step * 0.06)
        ax1 = min(plot_x1 - 0.16, max(ax0 + 1.10, cat_xs[p_i] - max(0.32, cat_step * 0.34)))
        ay0 = min(plot_y_bot - 0.42, max(plot_y_top + 0.36, safe_ys[0] - 0.08))
        ay1 = max(plot_y_top - 0.04, min(ay0 - 0.34, bar_ys[p_i] - 0.04))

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
            c1y = ay0 + (ay1 - ay0) * 0.14
            c2y = ay0 + (ay1 - ay0) * 0.46

        def _eval_by(t: float) -> float:
            u = 1.0 - t
            return (u ** 3) * ay0 + 3 * (u ** 2) * t * c1y + 3 * u * (t ** 2) * c2y + (t ** 3) * ay1

        # Guarantee zero collisions with intermediate bars & value labels
        for _ in range(14):
            pushed = False
            for ci in range(p_i):
                x_probe = cat_xs[ci] - (cat_step * 0.16 if has_leg and has_labels else 0.0)
                t_i = max(0.0, min(1.0, (x_probe - ax0) / max(1e-6, ax1 - ax0)))
                req_y = safe_ys[ci] - (0.14 if ci == 0 else 0.20)
                cur_y = _eval_by(t_i)
                if cur_y > req_y:
                    delta = cur_y - req_y
                    u = 1.0 - t_i
                    ay0 -= delta * (0.40 + 0.55 * (u ** 2))
                    c1y -= delta * (0.70 if t_i < 0.65 else 0.35)
                    c2y -= delta * (0.35 if t_i < 0.45 else 0.95)
                    if ci >= p_i - 1 and t_i > 0.65:
                        ay1 -= delta * 0.28
                    pushed = True
            if not pushed:
                break

        min_y_allowed = gf_y + (0.12 if has_leg else 0.06) * gf_h
        ay0 = max(min_y_allowed + 0.18, ay0)
        ay1 = max(min_y_allowed, min(ay0 - 0.24, ay1))
        c1y = max(min_y_allowed + 0.04, c1y)
        c2y = max(min_y_allowed, c2y)

        samp_ts = [i / 24.0 for i in range(25)]
        samp_xs = [
            ((1 - t) ** 3) * ax0 + 3 * ((1 - t) ** 2) * t * c1x + 3 * (1 - t) * (t ** 2) * c2x + (t ** 3) * ax1
            for t in samp_ts
        ]
        samp_ys = [_eval_by(t) for t in samp_ts]

        arr_x = round(max(gf_x + 0.12, min(samp_xs) - 0.40), 4)
        arr_r = round(min(gf_x + gf_w - 0.08, max(samp_xs) + 0.24), 4)
        arr_w = round(max(1.4, arr_r - arr_x), 3)
        sky_floor = gf_y + (0.10 * gf_h if has_leg else 0.02)
        arr_y = round(max(sky_floor, min(samp_ys) - 0.30), 4)
        arr_b = round(min(plot_y_bot - 0.06, max(samp_ys) + 0.28), 4)
        arr_h = round(max(0.95, arr_b - arr_y), 3)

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
                palette.highlight
                if wcag_contrast(palette.highlight, palette.card_bg) >= 4.5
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
                solid_alpha=0.94 if is_dark else 0.98,
                border_hex=palette.highlight,
                border_pt=1.20,
                border_alpha=0.95,
                glow_hex=palette.highlight if is_dark else None,
                glow_rad_pt=5.0,
                glow_alpha=0.35,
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
        plot_x1 = gf_x + gf_w - 0.56
        # Compute tightest plausible axis upper bound so TOP 1 never collides with value labels
        y_max_tight = _infer_nice_y_max(peak_val)
        if peak_val > 0.0:
            mag_b = 10.0 ** math.floor(math.log10(peak_val))
            for mult_b in (0.1, 0.2, 0.25, 0.5, 1.0, 2.0, 2.5, 5.0, 10.0):
                step_b = mult_b * mag_b
                if step_b >= (peak_val / 8.5) * 0.86:
                    y_max_tight = math.ceil(peak_val / step_b) * step_b
                    if peak_val / max(1e-9, y_max_tight) > 0.94:
                        y_max_tight += step_b
                    break
        bar_end_x = plot_x0 + (peak_val / max(1e-9, min(y_max_tight, _infer_nice_y_max(peak_val)))) * max(0.8, plot_x1 - plot_x0)
        val_end_x = bar_end_x + 0.46

        if gf_x + gf_w - val_end_x >= pw + 0.10:
            px = round(max(x_lo, min(x_hi, val_end_x + 0.06)), 4)
        else:
            px = round(max(x_lo, min(x_hi, bar_end_x - pw - 0.16)), 4)
        py = round(max(gf_y + 0.04, min(gf_y + gf_h - ph - 0.04, peak_y - ph * 0.5)), 4)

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
            border_hex=palette.highlight,
            border_pt=1.25,
            glow_hex=palette.highlight if is_dark else None,
            glow_rad_pt=5.5,
            glow_alpha=0.40,
        )
        p_fg = (
            palette.highlight
            if wcag_contrast(palette.highlight, palette.card_bg) >= 4.5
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
        show_trend_arrow=chart_spec.show_trend_arrow if is_3d_visual else False,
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

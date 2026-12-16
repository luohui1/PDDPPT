"""100% editable native PowerPoint OOXML vector diagrams (shapes + connectors + text runs).

Never rasterizes to PNG: builds crisp ``<p:sp>`` shapes, ``<p:cxnSp>`` arrows/connectors,
and ``<a:txBody>`` text blocks adapted to the target ``design_world`` and ``Palette``.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Mapping
from lxml import etree as ET

from openppt.components.visual_cards import (
    resolve_design_world,
    sanitize_middle_dots,
    sanitize_props,
)
from openppt.ooxml.package import NS, local
from openppt.ooxml.primitives import (
    attach_text_body,
    make_connector_cxn,
    make_shape_sp,
)
from openppt.palettes import (
    Palette,
    clamp_hex,
    ensure_distinct_chart_series,
    harmonious_text_color_on,
    mix_hex,
    resolve_palette,
    wcag_contrast,
)

PT_PER_IN = 72.0

NATIVE_DIAGRAM_TYPES: tuple[str, ...] = (
    "native_arch_layers",
    "native_process_flow",
    "native_kpi_bento",
    "native_versus_matrix",
)

_KIND_ALIASES: dict[str, str] = {
    "native_arch_layers": "native_arch_layers",
    "arch_layers": "native_arch_layers",
    "layered_architecture": "native_arch_layers",
    "native_process_flow": "native_process_flow",
    "process_flow": "native_process_flow",
    "workflow_flow": "native_process_flow",
    "native_kpi_bento": "native_kpi_bento",
    "kpi_bento": "native_kpi_bento",
    "bento_grid": "native_kpi_bento",
    "native_versus_matrix": "native_versus_matrix",
    "versus_matrix": "native_versus_matrix",
    "comparison_matrix": "native_versus_matrix",
}


@dataclass(frozen=True)
class _WorldTokens:
    world: str
    is_dark: bool
    canvas_bg: str
    card_bg: str
    card_bg_alt: str
    border: str
    text_main: str
    text_muted: str
    prst: str
    corner_radius_in: float | None
    border_pt: float
    shadow: bool
    connector_width_pt: float
    glow_hex: str | None
    series: tuple[str, ...]
    font_family: str


class _IdAllocator:
    """Monotonic shape ID allocator that avoids collisions with existing slide IDs."""

    def __init__(self, start_id: int = 5000, reserved: set[int] | None = None) -> None:
        self._used: set[int] = set(reserved or ())
        self._cursor = max(100, int(start_id))

    def next_id(self) -> int:
        while self._cursor in self._used:
            self._cursor += 1
        val = self._cursor
        self._used.add(val)
        self._cursor += 1
        return val


def _pt(val: float) -> float:
    return float(val) / PT_PER_IN


def _txt(val: Any, fallback: str = "") -> str:
    cleaned = sanitize_middle_dots(str(val if val is not None else "")).strip()
    return cleaned if cleaned else sanitize_middle_dots(fallback).strip()


def _resolve_kind(kind: str) -> str:
    key = str(kind or "").strip().lower()
    canonical = _KIND_ALIASES.get(key)
    if canonical not in NATIVE_DIAGRAM_TYPES:
        raise ValueError(
            f"Unsupported native diagram kind {kind!r}; expected one of {NATIVE_DIAGRAM_TYPES}"
        )
    return canonical


def _coerce_palette(palette: Palette | str | None) -> Palette:
    if isinstance(palette, Palette):
        return palette
    return resolve_palette(palette)


def _world_tokens(
    palette: Palette,
    design_world: str | None = None,
    font_family: str | None = None,
) -> _WorldTokens:
    world = resolve_design_world(palette.name, palette.mode, design_world)
    is_dark = world == "cyber_3d" or (world not in {"clean_saas", "warm_consumer", "academic_editorial"} and palette.is_dark_stage)

    if world == "cyber_3d":
        canvas_bg = mix_hex(palette.stage_bg, "060C18", 0.22) if palette.is_dark_stage else "0A1324"
        card_bg = clamp_hex(palette.card_bg, "101B31") if palette.is_dark_stage else "111C33"
        card_bg_alt = clamp_hex(palette.stage_bg_alt, "172542") if palette.is_dark_stage else "182644"
        border = mix_hex(palette.primary, "FFFFFF", 0.25)
        prst = "roundRect"
        corner_radius_in: float | None = 0.09
        border_pt = 1.05
        shadow = True
        connector_width_pt = 1.8
        glow_hex: str | None = clamp_hex(palette.primary, "38BDF8")
    elif world == "warm_consumer":
        canvas_bg = clamp_hex(palette.stage_bg, "FAF7F2") if not palette.is_dark_stage else "FAF7F2"
        card_bg = "FFFDF9"
        card_bg_alt = "F3ECE1"
        border = "E5DAC9"
        prst = "roundRect"
        corner_radius_in = 0.13
        border_pt = 0.95
        shadow = False
        connector_width_pt = 1.5
        glow_hex = None
    elif world == "academic_editorial":
        canvas_bg = clamp_hex(palette.stage_bg, "F8FAFC") if not palette.is_dark_stage else "F8FAFC"
        card_bg = "FFFFFF"
        card_bg_alt = "F1F5F9"
        border = "CBD5E1"
        prst = "rect"
        corner_radius_in = None
        border_pt = 0.85
        shadow = False
        connector_width_pt = 1.35
        glow_hex = None
    else:  # clean_saas
        canvas_bg = clamp_hex(palette.stage_bg, "F8FAFC") if not palette.is_dark_stage else "F8FAFC"
        card_bg = "FFFFFF"
        card_bg_alt = "F1F5F9"
        border = "E2E8F0"
        prst = "roundRect"
        corner_radius_in = 0.08
        border_pt = 0.9
        shadow = False
        connector_width_pt = 1.45
        glow_hex = None

    text_main = harmonious_text_color_on(card_bg, palette)
    text_muted = mix_hex(text_main, card_bg, 0.36 if is_dark else 0.38)

    seed_colors = [
        palette.primary,
        palette.accent,
        palette.highlight,
        *palette.chart_series,
    ]
    series = ensure_distinct_chart_series(seed_colors, card_bg, count=6)
    resolved_font = font_family or "Microsoft YaHei"

    return _WorldTokens(
        world=world,
        is_dark=is_dark,
        canvas_bg=canvas_bg,
        card_bg=card_bg,
        card_bg_alt=card_bg_alt,
        border=border,
        text_main=text_main,
        text_muted=text_muted,
        prst=prst,
        corner_radius_in=corner_radius_in,
        border_pt=border_pt,
        shadow=shadow,
        connector_width_pt=connector_width_pt,
        glow_hex=glow_hex,
        series=series,
        font_family=resolved_font,
    )


def _add_text_box(
    ids: _IdAllocator,
    name: str,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    paragraphs: list[str],
    *,
    font_family: str,
    font_pt: float,
    min_font_pt: float,
    bold: bool,
    color_hex: str,
    align: str = "l",
    anchor: str = "t",
    l_ins_in: float = 0.04,
    r_ins_in: float = 0.04,
    t_ins_in: float = 0.02,
    b_ins_in: float = 0.02,
    leading: float = 1.18,
    space_after_pt: float = 2.0,
) -> ET._Element:
    safe_w = max(0.20, w_in)
    safe_h = max(0.14, h_in)
    sp = make_shape_sp(
        ids.next_id(),
        name,
        x_in,
        y_in,
        safe_w,
        safe_h,
        prst="rect",
        solid_hex=None,
        border_hex=None,
        shadow=False,
    )
    cleaned_paras = [_txt(p) for p in paragraphs if _txt(p)] or [""]
    attach_text_body(
        sp,
        cleaned_paras,
        font_family=font_family,
        font_pt=font_pt,
        min_font_pt=min_font_pt,
        bold=bold,
        color_hex=color_hex,
        align=align,
        anchor=anchor,
        l_ins_in=l_ins_in,
        r_ins_in=r_ins_in,
        t_ins_in=t_ins_in,
        b_ins_in=b_ins_in,
        box_in=(safe_w, safe_h),
        leading=leading,
        space_after_pt=space_after_pt,
    )
    return sp


def _add_pill(
    ids: _IdAllocator,
    name: str,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    text: str,
    fill_hex: str,
    palette: Palette,
    tok: _WorldTokens,
    *,
    font_pt: float = 9.5,
    bold: bool = True,
) -> ET._Element:
    pill_prst = "roundRect" if tok.world != "academic_editorial" else "rect"
    pill_r = min(0.14, h_in * 0.45) if pill_prst == "roundRect" else None
    sp = make_shape_sp(
        ids.next_id(),
        name,
        x_in,
        y_in,
        max(0.24, w_in),
        max(0.16, h_in),
        prst=pill_prst,
        corner_radius_in=pill_r,
        solid_hex=fill_hex,
        border_hex=None,
        shadow=False,
    )
    ink = harmonious_text_color_on(fill_hex, palette)
    attach_text_body(
        sp,
        [_txt(text)],
        font_family=tok.font_family,
        font_pt=font_pt,
        min_font_pt=max(7.5, font_pt - 2.0),
        bold=bold,
        color_hex=ink,
        align="ctr",
        anchor="ctr",
        l_ins_in=0.04,
        r_ins_in=0.04,
        t_ins_in=0.01,
        b_ins_in=0.01,
        box_in=(max(0.24, w_in), max(0.16, h_in)),
        leading=1.08,
        space_after_pt=0.0,
    )
    return sp


def _render_header_strip(
    shapes: list[ET._Element],
    ids: _IdAllocator,
    spec: Mapping[str, Any],
    x_in: float,
    y_in: float,
    w_in: float,
    palette: Palette,
    tok: _WorldTokens,
) -> float:
    title = _txt(spec.get("title") or spec.get("heading") or "")
    subtitle = _txt(spec.get("subtitle") or spec.get("caption") or "")
    if not title and not subtitle:
        return 0.0
    hdr_h = 0.42 if (title and subtitle) else 0.28
    canvas_ink = harmonious_text_color_on(tok.canvas_bg, palette)
    accent_bar = make_shape_sp(
        ids.next_id(),
        "DiagramHeaderAccent",
        x_in,
        y_in + 0.03,
        0.06,
        max(0.18, hdr_h - 0.06),
        prst="rect",
        solid_hex=tok.series[0],
        border_hex=None,
    )
    shapes.append(accent_bar)
    if title:
        shapes.append(
            _add_text_box(
                ids,
                "DiagramTitle",
                x_in + 0.12,
                y_in,
                max(0.8, w_in - 0.14),
                0.24,
                [title],
                font_family=tok.font_family,
                font_pt=13.5,
                min_font_pt=10.0,
                bold=True,
                color_hex=canvas_ink,
                anchor="ctr",
                l_ins_in=0.02,
                r_ins_in=0.02,
                t_ins_in=0.0,
                b_ins_in=0.0,
            )
        )
    if subtitle:
        sub_y = y_in + (0.23 if title else 0.0)
        shapes.append(
            _add_text_box(
                ids,
                "DiagramSubtitle",
                x_in + 0.12,
                sub_y,
                max(0.8, w_in - 0.14),
                0.19,
                [subtitle],
                font_family=tok.font_family,
                font_pt=9.5,
                min_font_pt=8.0,
                bold=False,
                color_hex=mix_hex(canvas_ink, tok.canvas_bg, 0.35),
                anchor="t",
                l_ins_in=0.02,
                r_ins_in=0.02,
                t_ins_in=0.0,
                b_ins_in=0.0,
            )
        )
    return hdr_h + 0.10


def _build_arch_layers(
    spec: Mapping[str, Any],
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    palette: Palette,
    tok: _WorldTokens,
    ids: _IdAllocator,
) -> list[ET._Element]:
    shapes: list[ET._Element] = []
    hdr_offset = _render_header_strip(shapes, ids, spec, x_in, y_in, w_in, palette, tok)
    body_y = y_in + hdr_offset
    body_h = max(0.90, h_in - hdr_offset)

    raw_layers = spec.get("layers") or spec.get("tiers") or spec.get("rows") or []
    if not isinstance(raw_layers, list) or not raw_layers:
        raw_layers = [
            {"title": "Experience Layer", "subtitle": "Client Surfaces", "items": ["Executive Studio", "Interactive Charts", "Live Preview"]},
            {"title": "Orchestration Layer", "subtitle": "Adaptive Engines", "items": ["Palette Harmonics", "Chart Compiler", "Native Vectorizer"]},
            {"title": "Foundation Layer", "subtitle": "OOXML Core", "items": ["Package Validator", "Shape Primitives", "Asset Registry"]},
        ]

    layers = raw_layers[:5]
    n = len(layers)
    gap_y = min(0.18, body_h * 0.055) if n > 1 else 0.0
    layer_h = max(0.45, (body_h - gap_y * (n - 1)) / max(1, n))
    layer_ids: list[int] = []

    for idx, raw_layer in enumerate(layers):
        layer = raw_layer if isinstance(raw_layer, Mapping) else {"title": str(raw_layer)}
        ly = body_y + idx * (layer_h + gap_y)
        accent = tok.series[idx % len(tok.series)]
        band_bg = mix_hex(tok.card_bg, accent, 0.08 if not tok.is_dark else 0.14)
        band_id = ids.next_id()
        layer_ids.append(band_id)

        band_sp = make_shape_sp(
            band_id,
            f"ArchLayerBand_{idx + 1}",
            x_in,
            ly,
            w_in,
            layer_h,
            prst=tok.prst,
            corner_radius_in=tok.corner_radius_in,
            solid_hex=band_bg,
            border_hex=mix_hex(tok.border, accent, 0.35),
            border_pt=tok.border_pt,
            shadow=tok.shadow,
            glow_hex=accent if (tok.world == "cyber_3d" and idx == 0) else None,
            glow_rad_pt=5.0,
            glow_alpha=0.18,
        )
        shapes.append(band_sp)

        # Left vertical layer accent bar
        shapes.append(
            make_shape_sp(
                ids.next_id(),
                f"ArchLayerStripe_{idx + 1}",
                x_in + 0.06,
                ly + 0.08,
                0.055,
                max(0.18, layer_h - 0.16),
                prst="rect",
                solid_hex=accent,
                border_hex=None,
            )
        )

        # Left label zone
        label_w = min(2.35, max(1.30, w_in * 0.25))
        l_title = _txt(layer.get("title") or layer.get("name") or layer.get("label"), f"Layer {idx + 1}")
        l_sub = _txt(layer.get("subtitle") or layer.get("desc") or layer.get("summary"), "")
        tag = _txt(layer.get("badge") or layer.get("tag"), f"L{idx + 1}")

        shapes.append(
            _add_pill(
                ids,
                f"ArchLayerTag_{idx + 1}",
                x_in + 0.17,
                ly + 0.10,
                0.52,
                0.22,
                tag,
                accent,
                palette,
                tok,
                font_pt=8.5,
            )
        )
        shapes.append(
            _add_text_box(
                ids,
                f"ArchLayerTitle_{idx + 1}",
                x_in + 0.16,
                ly + 0.36,
                label_w - 0.20,
                max(0.22, layer_h - 0.42),
                [l_title] + ([l_sub] if l_sub else []),
                font_family=tok.font_family,
                font_pt=11.5,
                min_font_pt=8.5,
                bold=True,
                color_hex=harmonious_text_color_on(band_bg, palette),
                anchor="t",
                l_ins_in=0.02,
                r_ins_in=0.02,
                t_ins_in=0.01,
                b_ins_in=0.01,
            )
        )

        # Right-side node chips inside layer
        raw_items = layer.get("items") or layer.get("nodes") or layer.get("chips") or layer.get("modules") or []
        if not isinstance(raw_items, list) or not raw_items:
            raw_items = [l_sub or f"Module {idx + 1}.1", f"Module {idx + 1}.2"]
        nodes = raw_items[:5]
        nodes_x = x_in + label_w + 0.08
        nodes_w = max(0.80, w_in - label_w - 0.20)
        node_gap = min(0.12, nodes_w * 0.03) if len(nodes) > 1 else 0.0
        node_w = max(0.35, (nodes_w - node_gap * (len(nodes) - 1)) / max(1, len(nodes)))
        node_y = ly + min(0.12, layer_h * 0.15)
        node_h = max(0.26, layer_h - 2 * min(0.12, layer_h * 0.15))
        node_bg = mix_hex(tok.card_bg_alt, accent, 0.14 if not tok.is_dark else 0.20)
        node_ink = harmonious_text_color_on(node_bg, palette)

        for n_idx, raw_node in enumerate(nodes):
            if isinstance(raw_node, Mapping):
                n_title = _txt(raw_node.get("title") or raw_node.get("name") or raw_node.get("label"), f"Node {n_idx + 1}")
                n_sub = _txt(raw_node.get("desc") or raw_node.get("detail"), "")
                node_lines = [n_title] + ([n_sub] if n_sub else [])
            else:
                node_lines = [_txt(raw_node, f"Node {n_idx + 1}")]

            nx = nodes_x + n_idx * (node_w + node_gap)
            nsp = make_shape_sp(
                ids.next_id(),
                f"ArchNode_{idx + 1}_{n_idx + 1}",
                nx,
                node_y,
                node_w,
                node_h,
                prst=tok.prst,
                corner_radius_in=min(0.06, tok.corner_radius_in or 0.05) if tok.prst == "roundRect" else None,
                solid_hex=node_bg,
                border_hex=mix_hex(accent, tok.border, 0.40),
                border_pt=0.8,
                shadow=False,
            )
            attach_text_body(
                nsp,
                node_lines,
                font_family=tok.font_family,
                font_pt=10.5,
                min_font_pt=8.0,
                bold=len(node_lines) == 1,
                color_hex=node_ink,
                align="ctr",
                anchor="ctr",
                l_ins_in=0.05,
                r_ins_in=0.05,
                t_ins_in=0.03,
                b_ins_in=0.03,
                box_in=(node_w, node_h),
                leading=1.15,
                space_after_pt=1.5,
            )
            shapes.append(nsp)

    # Vertical connectors linking adjacent layers
    for idx in range(len(layer_ids) - 1):
        ly_top = body_y + idx * (layer_h + gap_y) + layer_h
        conn_x = x_in + w_in * 0.62
        shapes.append(
            make_connector_cxn(
                ids.next_id(),
                f"ArchLayerConnector_{idx + 1}",
                conn_x,
                ly_top,
                0.0,
                max(0.04, gap_y),
                color_hex=tok.series[idx % len(tok.series)],
                width_pt=tok.connector_width_pt,
                arrow_end=True,
                st_id=layer_ids[idx],
                st_idx=2,
                end_id=layer_ids[idx + 1],
                end_idx=0,
            )
        )
    return shapes


def _build_process_flow(
    spec: Mapping[str, Any],
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    palette: Palette,
    tok: _WorldTokens,
    ids: _IdAllocator,
) -> list[ET._Element]:
    shapes: list[ET._Element] = []
    hdr_offset = _render_header_strip(shapes, ids, spec, x_in, y_in, w_in, palette, tok)
    body_y = y_in + hdr_offset
    body_h = max(0.95, h_in - hdr_offset)

    raw_steps = spec.get("steps") or spec.get("stages") or spec.get("nodes") or spec.get("items") or []
    if not isinstance(raw_steps, list) or not raw_steps:
        raw_steps = [
            {"title": "Ingest", "desc": "Parse structured brief and domain constraints", "kpi": "Step 01"},
            {"title": "Harmonize", "desc": "Enforce OKLab palette separation", "kpi": "Step 02"},
            {"title": "Synthesize", "desc": "Emit native OOXML editable primitives", "kpi": "Step 03"},
            {"title": "Validate", "desc": "Verify contrast and package integrity", "kpi": "Step 04"},
        ]

    steps = raw_steps[:6]
    n = len(steps)
    cols = n if n <= 4 else (3 if n <= 6 else 4)
    rows = (n + cols - 1) // cols
    gap_x = min(0.28, w_in * 0.032) if cols > 1 else 0.0
    gap_y = min(0.26, body_h * 0.08) if rows > 1 else 0.0
    card_w = max(0.80, (w_in - gap_x * (cols - 1)) / max(1, cols))
    card_h = max(0.65, (body_h - gap_y * (rows - 1)) / max(1, rows))

    card_ids: list[tuple[int, float, float]] = []
    for idx, raw_step in enumerate(steps):
        step = raw_step if isinstance(raw_step, Mapping) else {"title": str(raw_step)}
        row = idx // cols
        col = idx % cols
        sx = x_in + col * (card_w + gap_x)
        sy = body_y + row * (card_h + gap_y)
        accent = tok.series[idx % len(tok.series)]
        card_id = ids.next_id()
        card_ids.append((card_id, sx, sy))

        shapes.append(
            make_shape_sp(
                card_id,
                f"ProcessStepCard_{idx + 1}",
                sx,
                sy,
                card_w,
                card_h,
                prst=tok.prst,
                corner_radius_in=tok.corner_radius_in,
                solid_hex=tok.card_bg,
                border_hex=tok.border,
                border_pt=tok.border_pt,
                shadow=tok.shadow,
                glow_hex=accent if (tok.world == "cyber_3d" and idx == 0) else None,
                glow_rad_pt=5.0,
                glow_alpha=0.18,
            )
        )

        # Top accent strip
        shapes.append(
            make_shape_sp(
                ids.next_id(),
                f"ProcessStepTopBar_{idx + 1}",
                sx + 0.08,
                sy + 0.05,
                max(0.24, card_w - 0.16),
                0.045,
                prst="rect",
                solid_hex=accent,
                border_hex=None,
            )
        )

        # Step badge pill + optional metric pill
        step_num = _txt(step.get("step") or step.get("num"), f"{idx + 1:02d}")
        shapes.append(
            _add_pill(
                ids,
                f"ProcessStepBadge_{idx + 1}",
                sx + 0.10,
                sy + 0.14,
                0.42,
                0.24,
                step_num,
                accent,
                palette,
                tok,
                font_pt=9.0,
            )
        )

        kpi_txt = _txt(step.get("kpi") or step.get("metric") or step.get("tag"), "")
        if kpi_txt and card_w >= 1.35:
            tag_bg = mix_hex(tok.card_bg_alt, accent, 0.16)
            tag_sp = make_shape_sp(
                ids.next_id(),
                f"ProcessStepTag_{idx + 1}",
                sx + card_w - min(0.92, card_w * 0.45) - 0.10,
                sy + 0.14,
                min(0.92, card_w * 0.45),
                0.24,
                prst=tok.prst,
                corner_radius_in=0.06 if tok.prst == "roundRect" else None,
                solid_hex=tag_bg,
                border_hex=mix_hex(tok.border, accent, 0.35),
                border_pt=0.6,
            )
            attach_text_body(
                tag_sp,
                [kpi_txt],
                font_family=tok.font_family,
                font_pt=8.5,
                min_font_pt=7.0,
                bold=True,
                color_hex=harmonious_text_color_on(tag_bg, palette),
                align="ctr",
                anchor="ctr",
                l_ins_in=0.03,
                r_ins_in=0.03,
                t_ins_in=0.01,
                b_ins_in=0.01,
                box_in=(min(0.92, card_w * 0.45), 0.24),
                leading=1.05,
                space_after_pt=0.0,
            )
            shapes.append(tag_sp)

        s_title = _txt(step.get("title") or step.get("name") or step.get("label"), f"Phase {idx + 1}")
        s_desc = _txt(step.get("desc") or step.get("detail") or step.get("summary"), "")
        title_y = sy + 0.44
        title_h = 0.28 if s_desc else max(0.28, card_h - 0.52)
        shapes.append(
            _add_text_box(
                ids,
                f"ProcessStepTitle_{idx + 1}",
                sx + 0.08,
                title_y,
                max(0.40, card_w - 0.16),
                title_h,
                [s_title],
                font_family=tok.font_family,
                font_pt=12.0,
                min_font_pt=9.0,
                bold=True,
                color_hex=tok.text_main,
                anchor="t",
            )
        )
        if s_desc and card_h >= 0.98:
            shapes.append(
                _add_text_box(
                    ids,
                    f"ProcessStepDesc_{idx + 1}",
                    sx + 0.08,
                    title_y + 0.27,
                    max(0.40, card_w - 0.16),
                    max(0.24, card_h - 0.78),
                    [s_desc],
                    font_family=tok.font_family,
                    font_pt=9.8,
                    min_font_pt=7.8,
                    bold=False,
                    color_hex=tok.text_muted,
                    anchor="t",
                )
            )

    # Connectors between sequential steps (horizontal within row, downward between rows)
    for idx in range(len(card_ids) - 1):
        cid_a, ax, ay = card_ids[idx]
        cid_b, bx, by = card_ids[idx + 1]
        same_row = (idx // cols) == ((idx + 1) // cols)
        accent = tok.series[idx % len(tok.series)]
        if same_row:
            shapes.append(
                make_connector_cxn(
                    ids.next_id(),
                    f"ProcessArrow_{idx + 1}",
                    ax + card_w,
                    ay + card_h * 0.5,
                    max(0.05, bx - (ax + card_w)),
                    0.0,
                    color_hex=accent,
                    width_pt=tok.connector_width_pt,
                    arrow_end=True,
                    st_id=cid_a,
                    st_idx=3,
                    end_id=cid_b,
                    end_idx=1,
                )
            )
        else:
            shapes.append(
                make_connector_cxn(
                    ids.next_id(),
                    f"ProcessRowArrow_{idx + 1}",
                    ax + card_w * 0.5,
                    ay + card_h,
                    0.0,
                    max(0.05, by - (ay + card_h)),
                    color_hex=accent,
                    width_pt=tok.connector_width_pt,
                    arrow_end=True,
                    dash="dash",
                    st_id=cid_a,
                    st_idx=2,
                    end_id=cid_b,
                    end_idx=0,
                )
            )
    return shapes


def _build_kpi_bento(
    spec: Mapping[str, Any],
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    palette: Palette,
    tok: _WorldTokens,
    ids: _IdAllocator,
) -> list[ET._Element]:
    shapes: list[ET._Element] = []
    hdr_offset = _render_header_strip(shapes, ids, spec, x_in, y_in, w_in, palette, tok)
    body_y = y_in + hdr_offset
    body_h = max(0.95, h_in - hdr_offset)

    raw_cards = spec.get("cards") or spec.get("kpis") or spec.get("metrics") or spec.get("items") or []
    if not isinstance(raw_cards, list) or not raw_cards:
        raw_cards = [
            {"label": "Retention Lift", "value": "+34.8%", "delta": "+6.2pp YoY", "desc": "Cohort stability across enterprise accounts"},
            {"label": "Cycle Latency", "value": "118 ms", "delta": "-41% p95", "desc": "Deterministic render path"},
            {"label": "Contrast Pass", "value": "100%", "delta": "WCAG AA+", "desc": "Automated color gate"},
            {"label": "Editability", "value": "Native", "delta": "0 Raster", "desc": "Full XML shape and text fidelity"},
        ]

    cards = raw_cards[:6]
    n = len(cards)
    gap = min(0.16, min(w_in, body_h) * 0.04)

    # Compute bento tile coordinates (x, y, w, h, is_hero)
    rects: list[tuple[float, float, float, float, bool]] = []
    if n == 1:
        rects.append((x_in, body_y, w_in, body_h, True))
    elif n == 2:
        tile_w = (w_in - gap) / 2.0
        rects.append((x_in, body_y, tile_w, body_h, True))
        rects.append((x_in + tile_w + gap, body_y, tile_w, body_h, False))
    elif n == 3:
        hero_w = max(1.2, w_in * 0.44)
        right_w = max(0.9, w_in - hero_w - gap)
        right_h = (body_h - gap) / 2.0
        rects.append((x_in, body_y, hero_w, body_h, True))
        rects.append((x_in + hero_w + gap, body_y, right_w, right_h, False))
        rects.append((x_in + hero_w + gap, body_y + right_h + gap, right_w, right_h, False))
    elif n == 4:
        tile_w = (w_in - gap) / 2.0
        tile_h = (body_h - gap) / 2.0
        for idx in range(4):
            r, c = idx // 2, idx % 2
            rects.append((x_in + c * (tile_w + gap), body_y + r * (tile_h + gap), tile_w, tile_h, idx == 0))
    else:  # 5 or 6 cards: 3 columns x 2 rows (for 5, card 0 spans 2 columns on top row)
        col_w = (w_in - 2 * gap) / 3.0
        row_h = (body_h - gap) / 2.0
        if n == 5:
            rects.append((x_in, body_y, col_w * 2.0 + gap, row_h, True))
            rects.append((x_in + 2.0 * (col_w + gap), body_y, col_w, row_h, False))
            for idx in range(3):
                rects.append((x_in + idx * (col_w + gap), body_y + row_h + gap, col_w, row_h, False))
        else:
            for idx in range(6):
                r, c = idx // 3, idx % 3
                rects.append((x_in + c * (col_w + gap), body_y + r * (row_h + gap), col_w, row_h, idx == 0))

    for idx, (raw_card, (tx, ty, tw, th, is_hero)) in enumerate(zip(cards, rects)):
        card = raw_card if isinstance(raw_card, Mapping) else {"label": str(raw_card), "value": "--"}
        accent = tok.series[idx % len(tok.series)]
        bg = mix_hex(tok.card_bg, accent, 0.10 if is_hero else 0.04) if not tok.is_dark else mix_hex(tok.card_bg, accent, 0.18 if is_hero else 0.08)
        fg_main = harmonious_text_color_on(bg, palette)
        fg_muted = mix_hex(fg_main, bg, 0.36)

        shapes.append(
            make_shape_sp(
                ids.next_id(),
                f"BentoTile_{idx + 1}",
                tx,
                ty,
                tw,
                th,
                prst=tok.prst,
                corner_radius_in=tok.corner_radius_in,
                solid_hex=bg,
                border_hex=mix_hex(tok.border, accent, 0.45 if is_hero else 0.15),
                border_pt=tok.border_pt + (0.3 if is_hero else 0.0),
                shadow=tok.shadow,
                glow_hex=accent if (tok.world == "cyber_3d" and is_hero) else None,
                glow_rad_pt=5.5,
                glow_alpha=0.20,
            )
        )

        # Crisp top accent line inside bento tile
        shapes.append(
            make_shape_sp(
                ids.next_id(),
                f"BentoAccentBar_{idx + 1}",
                tx + 0.09,
                ty + 0.06,
                min(0.65, max(0.25, tw * 0.28)),
                0.045,
                prst="rect",
                solid_hex=accent,
                border_hex=None,
            )
        )

        label_txt = _txt(card.get("label") or card.get("title") or card.get("name"), f"Metric {idx + 1}")
        value_txt = _txt(card.get("value") or card.get("metric") or card.get("kpi"), "100%")
        delta_txt = _txt(card.get("delta") or card.get("badge") or card.get("change"), "")
        desc_txt = _txt(card.get("desc") or card.get("note") or card.get("subtitle"), "")

        delta_w = min(0.95, tw * 0.38) if delta_txt else 0.0
        shapes.append(
            _add_text_box(
                ids,
                f"BentoLabel_{idx + 1}",
                tx + 0.09,
                ty + 0.14,
                max(0.45, tw - 0.20 - delta_w),
                0.24,
                [label_txt],
                font_family=tok.font_family,
                font_pt=10.5,
                min_font_pt=8.0,
                bold=True,
                color_hex=fg_muted,
                anchor="ctr",
            )
        )
        if delta_txt and tw >= 1.35:
            shapes.append(
                _add_pill(
                    ids,
                    f"BentoDelta_{idx + 1}",
                    tx + tw - delta_w - 0.09,
                    ty + 0.13,
                    delta_w,
                    0.22,
                    delta_txt,
                    accent,
                    palette,
                    tok,
                    font_pt=8.2,
                )
            )

        val_y = ty + 0.38
        val_h = min(0.55, max(0.28, th * (0.40 if desc_txt else 0.56)))
        shapes.append(
            _add_text_box(
                ids,
                f"BentoValue_{idx + 1}",
                tx + 0.09,
                val_y,
                max(0.45, tw - 0.18),
                val_h,
                [value_txt],
                font_family=tok.font_family,
                font_pt=24.0 if is_hero else 19.0,
                min_font_pt=13.0,
                bold=True,
                color_hex=fg_main if (is_hero or wcag_contrast(accent, bg) < 4.2) else accent,
                anchor="ctr",
            )
        )
        if desc_txt and th >= 1.05:
            shapes.append(
                _add_text_box(
                    ids,
                    f"BentoDesc_{idx + 1}",
                    tx + 0.09,
                    val_y + val_h + 0.02,
                    max(0.45, tw - 0.18),
                    max(0.20, ty + th - (val_y + val_h + 0.08)),
                    [desc_txt],
                    font_family=tok.font_family,
                    font_pt=9.5,
                    min_font_pt=7.8,
                    bold=False,
                    color_hex=fg_muted,
                    anchor="t",
                )
            )
    return shapes


def _build_versus_matrix(
    spec: Mapping[str, Any],
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    palette: Palette,
    tok: _WorldTokens,
    ids: _IdAllocator,
) -> list[ET._Element]:
    shapes: list[ET._Element] = []
    hdr_offset = _render_header_strip(shapes, ids, spec, x_in, y_in, w_in, palette, tok)
    body_y = y_in + hdr_offset
    body_h = max(0.95, h_in - hdr_offset)

    left_cfg = spec.get("left") if isinstance(spec.get("left"), Mapping) else {}
    right_cfg = spec.get("right") if isinstance(spec.get("right"), Mapping) else {}
    left_title = _txt(spec.get("left_title") or left_cfg.get("title") or left_cfg.get("name"), "Option A")
    right_title = _txt(spec.get("right_title") or right_cfg.get("title") or right_cfg.get("name"), "Option B")
    left_badge = _txt(left_cfg.get("badge") or left_cfg.get("tag"), "Baseline")
    right_badge = _txt(right_cfg.get("badge") or right_cfg.get("tag"), "Recommended")

    raw_rows = spec.get("rows") or spec.get("criteria") or []
    rows: list[tuple[str, str, str]] = []
    if isinstance(raw_rows, list) and raw_rows:
        for r in raw_rows[:5]:
            if isinstance(r, Mapping):
                rows.append((
                    _txt(r.get("criterion") or r.get("label") or r.get("dimension"), "Dimension"),
                    _txt(r.get("left") or r.get("a") or r.get("before"), "-"),
                    _txt(r.get("right") or r.get("b") or r.get("after"), "-"),
                ))
    if not rows:
        left_items = left_cfg.get("items") or left_cfg.get("points") or ["Single-hue template lock", "Static raster graphics", "Manual color tuning"]
        right_items = right_cfg.get("items") or right_cfg.get("points") or ["Perceptual OKLab palette", "Editable native OOXML shapes", "Adaptive light/dark worlds"]
        max_len = min(5, max(len(left_items), len(right_items)))
        for idx in range(max_len):
            l_val = _txt(left_items[idx] if idx < len(left_items) else "-", "-")
            r_val = _txt(right_items[idx] if idx < len(right_items) else "-", "-")
            rows.append((f"Criteria {idx + 1}", l_val, r_val))

    col_gap = min(0.36, w_in * 0.05)
    col_w = max(1.0, (w_in - col_gap) / 2.0)
    left_x = x_in
    right_x = x_in + col_w + col_gap

    left_accent = tok.series[2 % len(tok.series)]
    right_accent = tok.series[0]

    # Left & right column shells
    left_col_id = ids.next_id()
    right_col_id = ids.next_id()
    for cid, cx, cname, caccent, is_rec in (
        (left_col_id, left_x, "VersusLeftColumn", left_accent, False),
        (right_col_id, right_x, "VersusRightColumn", right_accent, True),
    ):
        shapes.append(
            make_shape_sp(
                cid,
                cname,
                cx,
                body_y,
                col_w,
                body_h,
                prst=tok.prst,
                corner_radius_in=tok.corner_radius_in,
                solid_hex=tok.card_bg,
                border_hex=mix_hex(tok.border, caccent, 0.50 if is_rec else 0.20),
                border_pt=tok.border_pt + (0.35 if is_rec else 0.0),
                shadow=tok.shadow,
                glow_hex=caccent if (tok.world == "cyber_3d" and is_rec) else None,
                glow_rad_pt=5.0,
                glow_alpha=0.18,
            )
        )

    # Column headers
    hdr_h = min(0.48, body_h * 0.24)
    for idx, (cx, title_txt, badge_txt, accent) in enumerate(
        (
            (left_x, left_title, left_badge, left_accent),
            (right_x, right_title, right_badge, right_accent),
        )
    ):
        hdr_bg = mix_hex(tok.card_bg_alt, accent, 0.18 if not tok.is_dark else 0.26)
        shapes.append(
            make_shape_sp(
                ids.next_id(),
                f"VersusHeaderBar_{idx + 1}",
                cx + 0.06,
                body_y + 0.06,
                max(0.50, col_w - 0.12),
                hdr_h,
                prst=tok.prst,
                corner_radius_in=min(0.06, tok.corner_radius_in or 0.05) if tok.prst == "roundRect" else None,
                solid_hex=hdr_bg,
                border_hex=None,
            )
        )
        badge_w = min(0.95, col_w * 0.34)
        shapes.append(
            _add_text_box(
                ids,
                f"VersusColTitle_{idx + 1}",
                cx + 0.12,
                body_y + 0.08,
                max(0.40, col_w - badge_w - 0.26),
                hdr_h - 0.04,
                [title_txt],
                font_family=tok.font_family,
                font_pt=12.0,
                min_font_pt=9.0,
                bold=True,
                color_hex=harmonious_text_color_on(hdr_bg, palette),
                anchor="ctr",
            )
        )
        shapes.append(
            _add_pill(
                ids,
                f"VersusColBadge_{idx + 1}",
                cx + col_w - badge_w - 0.12,
                body_y + 0.06 + (hdr_h - 0.22) * 0.5,
                badge_w,
                0.22,
                badge_txt,
                accent,
                palette,
                tok,
                font_pt=8.2,
            )
        )

    # Center VS badge + connector linking left & right columns
    shapes.append(
        make_connector_cxn(
            ids.next_id(),
            "VersusCompareConnector",
            left_x + col_w,
            body_y + body_h * 0.5,
            max(0.04, col_gap),
            0.0,
            color_hex=right_accent,
            width_pt=tok.connector_width_pt,
            arrow_end=True,
            st_id=left_col_id,
            st_idx=3,
            end_id=right_col_id,
            end_idx=1,
        )
    )
    vs_sz = min(0.36, max(0.24, col_gap * 0.95))
    shapes.append(
        _add_pill(
            ids,
            "VersusCenterBadge",
            left_x + col_w + (col_gap - vs_sz) * 0.5,
            body_y + (hdr_h - vs_sz) * 0.5 + 0.06,
            vs_sz,
            0.24,
            "VS",
            right_accent,
            palette,
            tok,
            font_pt=8.5,
        )
    )

    # Comparison row strips inside each column
    rows_top = body_y + hdr_h + 0.14
    rows_avail = max(0.45, body_h - hdr_h - 0.22)
    row_gap = min(0.09, rows_avail * 0.05) if len(rows) > 1 else 0.0
    row_h = max(0.26, (rows_avail - row_gap * (len(rows) - 1)) / max(1, len(rows)))

    for r_idx, (criterion, l_val, r_val) in enumerate(rows):
        ry = rows_top + r_idx * (row_h + row_gap)
        for side_idx, (cx, val_txt, accent) in enumerate(
            ((left_x, l_val, left_accent), (right_x, r_val, right_accent))
        ):
            row_bg = tok.card_bg_alt if r_idx % 2 == 0 else mix_hex(tok.card_bg, accent, 0.06)
            row_sp = make_shape_sp(
                ids.next_id(),
                f"VersusRow_{r_idx + 1}_{side_idx + 1}",
                cx + 0.08,
                ry,
                max(0.45, col_w - 0.16),
                row_h,
                prst=tok.prst,
                corner_radius_in=min(0.05, tok.corner_radius_in or 0.04) if tok.prst == "roundRect" else None,
                solid_hex=row_bg,
                border_hex=mix_hex(tok.border, accent, 0.20),
                border_pt=0.6,
            )
            display = f"{criterion}: {val_txt}" if criterion and not criterion.startswith("Criteria ") else val_txt
            attach_text_body(
                row_sp,
                [_txt(display)],
                font_family=tok.font_family,
                font_pt=10.2,
                min_font_pt=7.8,
                bold=False,
                color_hex=harmonious_text_color_on(row_bg, palette),
                align="l",
                anchor="ctr",
                l_ins_in=0.07,
                r_ins_in=0.06,
                t_ins_in=0.02,
                b_ins_in=0.02,
                box_in=(max(0.45, col_w - 0.16), row_h),
                leading=1.14,
                space_after_pt=0.0,
            )
            shapes.append(row_sp)

    return shapes


def build_native_diagram_xml(
    kind: str,
    spec: Mapping[str, Any] | None,
    box_pt: tuple[float, float, float, float],
    palette: Palette | str | None = None,
    design_world: str | None = None,
    *,
    start_id: int = 5000,
    font_family: str | None = None,
    reserved_ids: set[int] | None = None,
) -> list[ET._Element]:
    """Build editable ``<p:sp>`` and ``<p:cxnSp>`` OOXML elements for a native vector diagram."""
    canonical = _resolve_kind(kind)
    pal = _coerce_palette(palette)
    clean_spec = sanitize_props(dict(spec or {}))
    tok = _world_tokens(pal, design_world=design_world, font_family=font_family)
    ids = _IdAllocator(start_id=start_id, reserved=reserved_ids)

    x_pt, y_pt, w_pt, h_pt = box_pt
    x_in = _pt(x_pt)
    y_in = _pt(y_pt)
    w_in = max(1.60, _pt(w_pt))
    h_in = max(1.10, _pt(h_pt))

    if canonical == "native_arch_layers":
        return _build_arch_layers(clean_spec, x_in, y_in, w_in, h_in, pal, tok, ids)
    if canonical == "native_process_flow":
        return _build_process_flow(clean_spec, x_in, y_in, w_in, h_in, pal, tok, ids)
    if canonical == "native_kpi_bento":
        return _build_kpi_bento(clean_spec, x_in, y_in, w_in, h_in, pal, tok, ids)
    return _build_versus_matrix(clean_spec, x_in, y_in, w_in, h_in, pal, tok, ids)


def _collect_existing_shape_ids(root: ET._Element) -> set[int]:
    used: set[int] = set()
    for el in root.iter():
        if local(el.tag) == "cNvPr":
            raw_id = el.get("id")
            if raw_id and raw_id.isdigit():
                used.add(int(raw_id))
    return used


def inject_native_diagram_into_slide(
    slide_root: ET._Element,
    kind: str,
    spec: Mapping[str, Any] | None,
    box_pt: tuple[float, float, float, float],
    palette: Palette | str | None = None,
    design_world: str | None = None,
    next_id_start: int = 5000,
) -> int:
    """Inject native OOXML vector diagram shapes into ``slide_root``; return shape count added."""
    sp_tree = slide_root if local(slide_root.tag) == "spTree" else slide_root.find("p:cSld/p:spTree", NS)
    if sp_tree is None:
        raise ValueError("slide_root must be a <p:sld> containing <p:cSld>/<p:spTree> or a <p:spTree> element")

    reserved = _collect_existing_shape_ids(slide_root)
    elements = build_native_diagram_xml(
        kind=kind,
        spec=spec,
        box_pt=box_pt,
        palette=palette,
        design_world=design_world,
        start_id=next_id_start,
        reserved_ids=reserved,
    )
    for el in elements:
        sp_tree.append(el)
    return len(elements)

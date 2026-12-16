"""Dual-flagship StageShell chrome, monumental Cover, TOC, Section, and Closing builders (v2)."""
from __future__ import annotations

import math

from lxml import etree as ET

from ..component_bank.shell_miner import apply_stage_shell_to_slide
from ..ir import OpenPPTBrief, SlideSpec, UnitSpec
from ..ooxml.package import NS
from ..ooxml.primitives import (
    attach_text_body,
    inject_picture_box,
    make_custom_polygon_sp,
    make_shape_sp,
)
from ..ooxml.typography import preferred_display_font
from ..palettes import Palette, best_text_on, mix_hex
from ..visuals.domain_artists import (
    render_3d_card_vignette,
    render_3d_hero_illustration,
    render_hud_edge_flare_rgba,
    render_scientific_cover_banner,
)


def _add_hud_flare(
    tree: ET._Element,
    nxt: int,
    s_rels_root: ET._Element | None,
    new_parts: dict[str, bytes] | None,
    palette: Palette,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float = 0.12,
    name: str = "hud_flare",
) -> int:
    if s_rels_root is None or new_parts is None or not palette.is_dark_stage:
        return nxt
    flare = render_hud_edge_flare_rgba(palette, size=(640, 40))
    inject_picture_box(
        tree, s_rels_root, new_parts, nxt, name, flare,
        x_in, y_in, w_in, h_in,
        prst="rect", corner_radius_in=None, border_hex=None,
        preserve_rgba=True, media_prefix="flare",
    )
    return nxt + 1


def _add_3d_hud_accents(tree: ET._Element, nxt_id: int, palette: Palette) -> int:
    """Crisp corner HUD tech brackets and glowing trim lines on top of M0 perspective stage."""
    top_trim = make_shape_sp(
        nxt_id, "hud_top_trim", 0.0, 0.0, 13.333, 0.04,
        grad_stops=[(0, palette.primary, 0.45), (50000, palette.accent, 1.0), (100000, palette.primary, 0.45)],
        angle_deg=0.0,
    )
    notch_l = make_custom_polygon_sp(
        nxt_id + 1, "hud_notch_l", 0.18, 0.14, 0.24, 0.20,
        [(0, 0), (1000, 0), (1000, 180), (180, 180), (180, 1000), (0, 1000)],
        solid_hex=palette.accent, solid_alpha=0.80,
    )
    notch_r = make_custom_polygon_sp(
        nxt_id + 2, "hud_notch_r", 12.91, 7.16, 0.24, 0.20,
        [(820, 0), (1000, 0), (1000, 1000), (0, 1000), (0, 820), (820, 820)],
        solid_hex=palette.accent, solid_alpha=0.80,
    )
    for s in (top_trim, notch_l, notch_r):
        tree.append(s)
    return nxt_id + 3


def _add_sci_corner_brackets(tree: ET._Element, nxt_id: int, palette: Palette) -> int:
    shapes = [
        make_shape_sp(nxt_id, "sci_corner_bl_h", 0.16, 7.35, 0.28, 0.025, solid_hex=palette.primary, solid_alpha=0.45),
        make_shape_sp(nxt_id + 1, "sci_corner_bl_v", 0.16, 7.09, 0.025, 0.28, solid_hex=palette.primary, solid_alpha=0.45),
        make_shape_sp(nxt_id + 2, "sci_corner_br_h", 12.89, 7.35, 0.28, 0.025, solid_hex=palette.accent, solid_alpha=0.55),
        make_shape_sp(nxt_id + 3, "sci_corner_br_v", 13.145, 7.09, 0.025, 0.28, solid_hex=palette.accent, solid_alpha=0.55),
    ]
    for s in shapes:
        tree.append(s)
    return nxt_id + len(shapes)


def build_body_stage_chrome(
    slide_root: ET._Element,
    spec: SlideSpec,
    brief: OpenPPTBrief,
    palette: Palette,
    *,
    page_num: int,
    total_pages: int,
    start_id: int = 10,
    s_rels_root: ET._Element | None = None,
    new_parts: dict[str, bytes] | None = None,
) -> tuple[int, tuple[float, float, float, float]]:
    """Mount real M0 stage backdrop, deep authoritative/3D HUD header ribbon, nav pills, and footer."""
    tree = slide_root.find("p:cSld/p:spTree", NS)
    assert tree is not None
    nxt = start_id
    is_dark = palette.is_dark_stage
    font = brief.font_family
    metric_font = preferred_display_font(brief.mode, "metric")

    if s_rels_root is not None and new_parts is not None:
        apply_stage_shell_to_slide(
            slide_root, s_rels_root, new_parts, palette, mode=brief.mode, role="body", variant=page_num,
        )

    chapters = [c.strip() for c in (brief.chapters or []) if c.strip()][:5]
    active_idx = spec.chapter_index
    n_ch = len(chapters)
    nav_w = min(4.95, n_ch * 1.18 + max(0, n_ch - 1) * 0.08) if chapters else 0.0

    if brief.mode == "flagship_3d":
        nxt = _add_3d_hud_accents(tree, nxt, palette)
        # Translucent dark metallic top HUD ribbon
        hdr_bg = make_shape_sp(
            nxt, "hud_hdr_bar", 0.0, 0.0, 13.333, 0.88,
            grad_stops=[
                (0, palette.dark, 0.88),
                (55000, mix_hex(palette.dark, palette.primary, 0.30), 0.82),
                (100000, palette.dark, 0.88),
            ],
            angle_deg=0.0,
        )
        hdr_rule = make_shape_sp(
            nxt + 1, "hud_hdr_line", 0.0, 0.88, 13.333, 0.025,
            grad_stops=[(0, palette.primary, 0.4), (50000, palette.accent, 1.0), (100000, palette.primary, 0.4)],
            angle_deg=0.0,
        )
        tree.extend([hdr_bg, hdr_rule])
        nxt += 2
        nxt = _add_hud_flare(tree, nxt, s_rels_root, new_parts, palette, 0.55, 0.82, 4.6, 0.12, "hud_hdr_flare")

        # Left chamfered kicker / section emblem tab
        k_lbl = (spec.kicker or (chapters[active_idx] if (chapters and active_idx is not None and 0 <= active_idx < n_ch) else "") or "CORE BRIEF")[:16]
        k_w = min(2.45, max(1.50, sum(1.0 if ord(c) > 127 else 0.78 for c in k_lbl) * 0.16 + 0.56))
        k_tab = make_custom_polygon_sp(
            nxt, "hud_kicker_tab", 0.0, 0.16, k_w, 0.54,
            [(0, 0), (880, 0), (1000, 500), (880, 1000), (0, 1000)],
            grad_stops=[(0, palette.primary, 1.0), (100000, mix_hex(palette.primary, palette.accent, 0.50), 1.0)],
            angle_deg=0.0, glow_hex=palette.accent, glow_rad_pt=5.0, glow_alpha=0.35,
        )
        attach_text_body(
            k_tab, [k_lbl], font_family=font, font_pt=11.0, min_font_pt=8.5, bold=True,
            color_hex="FFFFFF", align="ctr", anchor="ctr", l_ins_in=0.14, r_ins_in=0.22, t_ins_in=0.0, b_ins_in=0.0,
            box_in=(k_w - 0.36, 0.54),
        )
        tree.append(k_tab)
        nxt += 1

        title_x = k_w + 0.18
        title_w = (12.81 - nav_w - 0.25) - title_x if chapters else (12.81 - title_x)
        t_sp = make_shape_sp(nxt, "slide_main_title", title_x, 0.12, max(3.5, title_w), 0.62)
        attach_text_body(
            t_sp, [spec.title], font_family=font, font_pt=20.0, min_font_pt=14.0, bold=True,
            color_hex="FFFFFF", highlight_hex=palette.accent, anchor="ctr",
            l_ins_in=0.02, r_ins_in=0.04, t_ins_in=0.0, b_ins_in=0.0, box_in=(max(3.5, title_w), 0.62),
            text_shadow=True,
        )
        tree.append(t_sp)
        nxt += 1
        nav_y = 0.27
    else:
        nxt = _add_sci_corner_brackets(tree, nxt, palette)
        # Authoritative NSFC / Science Award deep primary top banner ribbon
        hdr_bg = make_shape_sp(
            nxt, "sci_hdr_banner", 0.0, 0.0, 13.333, 0.84,
            grad_stops=[(0, palette.primary, 1.0), (100000, mix_hex(palette.primary, palette.accent, 0.35), 1.0)],
            angle_deg=0.0, shadow=True, shadow_alpha=0.18,
        )
        hdr_trim = make_shape_sp(
            nxt + 1, "sci_hdr_trim", 0.0, 0.84, 13.333, 0.032,
            solid_hex=palette.accent,
        )
        part_num = f"{(active_idx + 1) if active_idx is not None else page_num:02d}"
        badge_circle = make_shape_sp(
            nxt + 2, "sci_hdr_num", 0.44, 0.18, 0.48, 0.48, prst="ellipse", solid_hex="FFFFFF",
        )
        attach_text_body(
            badge_circle, [part_num], font_family=metric_font, font_pt=14.5, min_font_pt=11.0, bold=True,
            color_hex=palette.primary, align="ctr", anchor="ctr", l_ins_in=0.0, r_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0,
            box_in=(0.48, 0.48),
        )
        tree.extend([hdr_bg, hdr_trim, badge_circle])
        nxt += 3

        title_x = 1.04
        title_w = (12.81 - nav_w - 0.25) - title_x if chapters else (12.81 - title_x)
        t_sp = make_shape_sp(nxt, "slide_main_title", title_x, 0.10, max(3.8, title_w), 0.64)
        attach_text_body(
            t_sp, [spec.title], font_family=font, font_pt=20.0, min_font_pt=14.0, bold=True,
            color_hex="FFFFFF", anchor="ctr",
            l_ins_in=0.02, r_ins_in=0.04, t_ins_in=0.0, b_ins_in=0.0, box_in=(max(3.8, title_w), 0.64),
        )
        tree.append(t_sp)
        nxt += 1
        nav_y = 0.26

    # Top-right compact dynamic chapter progress pills inside header ribbon
    if chapters:
        gap_n = 0.08
        pill_w = min(1.18, (nav_w - gap_n * (n_ch - 1)) / n_ch)
        nav_x0 = 12.86 - (n_ch * pill_w + (n_ch - 1) * gap_n)
        for ci, ch_lbl in enumerate(chapters):
            px = nav_x0 + ci * (pill_w + gap_n)
            is_act = (active_idx == ci)
            if brief.mode == "flagship_3d":
                pill = make_shape_sp(
                    nxt, f"nav_pill_{ci}", px, nav_y, pill_w, 0.32,
                    prst="roundRect", corner_radius_in=0.14,
                    solid_hex=palette.accent if is_act else palette.card_bg,
                    solid_alpha=1.0 if is_act else 0.72,
                    border_hex=palette.accent if is_act else palette.card_border,
                    border_pt=0.85,
                    glow_hex=palette.accent if is_act else None, glow_rad_pt=4.5, glow_alpha=0.35,
                )
                fg = palette.dark if is_act else "CBD5E1"
            else:
                pill = make_shape_sp(
                    nxt, f"nav_pill_{ci}", px, nav_y, pill_w, 0.32,
                    prst="roundRect", corner_radius_in=0.14,
                    solid_hex="FFFFFF" if is_act else palette.primary,
                    solid_alpha=0.98 if is_act else 0.45,
                    border_hex="FFFFFF", border_pt=0.75, border_alpha=0.85 if is_act else 0.35,
                )
                fg = palette.primary if is_act else "E2E8F0"
            lbl_s = f"{ci + 1:02d} {ch_lbl[:4]}" if not ch_lbl[:2].isdigit() else ch_lbl[:6]
            attach_text_body(
                pill, [lbl_s], font_family=font, font_pt=8.5, min_font_pt=7.5, bold=is_act,
                color_hex=fg, align="ctr", anchor="ctr", l_ins_in=0.03, r_ins_in=0.03, t_ins_in=0.0, b_ins_in=0.0,
                box_in=(pill_w - 0.06, 0.32),
            )
            tree.append(pill)
            nxt += 1

    # Subtitle or Academic Lead Callout Strip below header (only when subtitle provided cleanly)
    vp_top = 1.04
    if spec.subtitle and spec.archetype not in ("cover", "toc", "section", "closing"):
        if brief.mode == "scientific":
            lead_box = make_shape_sp(
                nxt, "sci_lead_callout", 0.50, 0.98, 12.33, 0.46,
                prst="roundRect", corner_radius_in=0.08,
                solid_hex=palette.stage_bg_alt, border_hex=palette.card_border, border_pt=0.8,
            )
            lead_bar = make_shape_sp(
                nxt + 1, "sci_lead_bar", 0.50, 0.98, 0.08, 0.46, solid_hex=palette.primary,
            )
            lead_txt = make_shape_sp(nxt + 2, "sci_lead_txt", 0.68, 0.99, 12.05, 0.44)
            attach_text_body(
                lead_txt, [spec.subtitle], font_family=font, font_pt=11.5, min_font_pt=9.5, bold=True,
                color_hex=palette.text_main, highlight_hex=palette.primary, anchor="ctr",
                l_ins_in=0.02, r_ins_in=0.04, t_ins_in=0.0, b_ins_in=0.0, box_in=(12.05, 0.44),
            )
            tree.extend([lead_box, lead_bar, lead_txt])
            nxt += 3
            vp_top = 1.54
        else:
            sub_sp = make_shape_sp(nxt, "slide_subtitle", 0.52, 0.96, 12.28, 0.30)
            attach_text_body(
                sub_sp, [spec.subtitle], font_family=font, font_pt=11.0, min_font_pt=9.5,
                color_hex=palette.text_muted, highlight_hex=palette.accent, anchor="ctr",
                l_ins_in=0.0, r_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0, box_in=(12.28, 0.30),
            )
            tree.append(sub_sp)
            nxt += 1
            vp_top = 1.34

    # Footer Progress & Metadata
    ftr_line = make_shape_sp(
        nxt, "slide_ftr_line", 0.50, 7.06, 12.33, 0.015,
        solid_hex=palette.card_border, solid_alpha=0.50,
    )
    tree.append(ftr_line)
    nxt += 1

    left_meta = brief.topic if not brief.presenter else f"{brief.topic}  |  {brief.presenter}"
    ftr_txt = make_shape_sp(nxt, "slide_ftr_text", 0.50, 7.11, 8.8, 0.26)
    attach_text_body(
        ftr_txt, [left_meta[:65]], font_family=font, font_pt=9.0, min_font_pt=8.0,
        color_hex=palette.text_muted, anchor="ctr", l_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0, box_in=(8.8, 0.26),
    )
    tree.append(ftr_txt)
    nxt += 1

    track_w = 1.50
    fill_w = max(0.15, track_w * (page_num / max(1, total_pages)))
    trk_bg = make_shape_sp(
        nxt, "slide_prog_bg", 10.35, 7.21, track_w, 0.06,
        prst="roundRect", corner_radius_in=0.03, solid_hex=palette.card_border, solid_alpha=0.45,
    )
    trk_fg = make_shape_sp(
        nxt + 1, "slide_prog_fg", 10.35, 7.21, fill_w, 0.06,
        prst="roundRect", corner_radius_in=0.03,
        grad_stops=[(0, palette.primary, 1.0), (100000, palette.accent, 1.0)], angle_deg=0.0,
    )
    pg_pill = make_shape_sp(
        nxt + 2, "slide_page_pill", 11.98, 7.11, 0.85, 0.26,
        prst="roundRect", corner_radius_in=0.12,
        solid_hex=palette.card_bg, border_hex=palette.card_border, border_pt=0.75,
    )
    attach_text_body(
        pg_pill, [f"{page_num:02d} / {total_pages:02d}"], font_family=metric_font, font_pt=9.5, min_font_pt=8.0,
        bold=True, color_hex=palette.accent if is_dark else palette.primary, align="ctr", anchor="ctr",
        l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.0, b_ins_in=0.0, box_in=(0.81, 0.26),
    )
    tree.extend([trk_bg, trk_fg, pg_pill])
    nxt += 3

    safe_vp = (0.50, vp_top, 12.33, round(6.98 - vp_top, 3))
    return nxt, safe_vp


def build_cover_slide(
    slide_root: ET._Element,
    spec: SlideSpec,
    brief: OpenPPTBrief,
    palette: Palette,
    *,
    start_id: int = 10,
    s_rels_root: ET._Element | None = None,
    new_parts: dict[str, bytes] | None = None,
) -> int:
    """Build either a monumental 3D Isometric Hero Cover or an Authoritative NSFC/Science Award Cover."""
    tree = slide_root.find("p:cSld/p:spTree", NS)
    assert tree is not None
    nxt = start_id
    is_dark = palette.is_dark_stage
    font = brief.font_family
    hero_font = brief.display_font or preferred_display_font(brief.mode, "hero")

    if s_rels_root is not None and new_parts is not None:
        apply_stage_shell_to_slide(slide_root, s_rels_root, new_parts, palette, mode=brief.mode, role="cover", variant=1)

    meta_items: list[tuple[str, str]] = []
    for m in (spec.meta or []):
        lbl = str(m.get("label") or m.get("title") or "").strip()
        val = str(m.get("value") or m.get("body") or "").strip()
        if lbl or val:
            meta_items.append((lbl, val))
    if not meta_items:
        for u in (spec.units or [])[:3]:
            meta_items.append((u.badge or u.title or "信息", u.body or u.title))
    if not meta_items:
        if brief.presenter:
            meta_items.append(("汇报人", brief.presenter))
        if brief.institution:
            meta_items.append(("依托单位", brief.institution))
        if not meta_items:
            meta_items.append(("报告主题", brief.topic[:20]))
    meta_items = meta_items[:3]

    if brief.mode == "flagship_3d":
        nxt = _add_3d_hud_accents(tree, nxt, palette)
        content_w = 6.75

        # Top kicker HUD glass pill (high contrast over dark radial vignette)
        kicker_txt = (spec.kicker or brief.institution or "FLAGSHIP TECHNICAL ROADSHOW")[:48]
        vis_k = sum(1.0 if ord(ch) > 127 else 0.62 for ch in kicker_txt)
        kw = min(content_w, max(2.9, vis_k * 0.18 + 0.72))
        k_sp = make_shape_sp(
            nxt, "cover_kicker", 0.70, 0.74, kw, 0.42,
            prst="roundRect", corner_radius_in=0.20,
            solid_hex=mix_hex(palette.dark, palette.primary, 0.42), solid_alpha=0.90,
            border_hex=palette.accent, border_pt=1.20,
            glow_hex=palette.accent, glow_rad_pt=6.0, glow_alpha=0.38,
        )
        attach_text_body(
            k_sp, [kicker_txt], font_family=font, font_pt=10.5, min_font_pt=9.0, bold=True,
            color_hex="FFFFFF", align="ctr", anchor="ctr", l_ins_in=0.10, r_ins_in=0.10, t_ins_in=0.0, b_ins_in=0.0,
            box_in=(kw - 0.20, 0.42),
        )
        tree.append(k_sp)
        nxt += 1

        # Monumental Calligraphy / Metallic Gradient Title
        title_txt = spec.title or brief.topic
        use_hero_callig = hero_font if len(title_txt) <= 22 else font
        t_pt = 46.0 if len(title_txt) <= 10 else (38.0 if len(title_txt) <= 18 else 30.0)
        t_sp = make_shape_sp(nxt, "cover_title", 0.68, 1.32, content_w, 2.15)
        attach_text_body(
            t_sp, [title_txt], font_family=use_hero_callig, font_pt=t_pt, min_font_pt=22.0, bold=True,
            color_hex="FFFFFF",
            grad_text_stops=[
                (0, "FFFFFF", 1.0),
                (62000, mix_hex("FFFFFF", palette.accent, 0.32), 1.0),
                (100000, palette.accent, 1.0),
            ],
            grad_text_angle_deg=90.0, text_shadow=True,
            anchor="ctr", l_ins_in=0.0, r_ins_in=0.05, t_ins_in=0.0, b_ins_in=0.0,
            box_in=(content_w, 2.15), leading=1.18,
        )
        tree.append(t_sp)
        nxt += 1

        # Glowing horizon rule + optical flare
        div_sp = make_shape_sp(
            nxt, "cover_divider", 0.70, 3.60, 4.60, 0.04,
            grad_stops=[(0, palette.accent, 1.0), (100000, palette.primary, 0.10)], angle_deg=0.0,
        )
        dia_sp = make_shape_sp(nxt + 1, "cover_dia", 0.70, 3.565, 0.11, 0.11, prst="diamond", solid_hex=palette.accent)
        tree.extend([div_sp, dia_sp])
        nxt += 2
        nxt = _add_hud_flare(tree, nxt, s_rels_root, new_parts, palette, 0.55, 3.54, 4.2, 0.12, "cover_div_flare")

        sub_txt = spec.subtitle or brief.subtitle or brief.topic
        sub_sp = make_shape_sp(nxt, "cover_subtitle", 0.70, 3.78, content_w, 0.90)
        attach_text_body(
            sub_sp, [sub_txt], font_family=font, font_pt=14.5, min_font_pt=11.0, bold=False,
            color_hex=palette.text_muted, highlight_hex=palette.accent, anchor="t",
            l_ins_in=0.0, r_ins_in=0.04, box_in=(content_w, 0.90), leading=1.28,
        )
        tree.append(sub_sp)
        nxt += 1

        # Dual-Tone Horizontal HUD Metadata Strips (left accent pill + translucent glass value strip)
        my0 = 4.96
        row_h = 0.46
        row_gap = 0.14
        for mi, (ml, mv) in enumerate(meta_items):
            ry = my0 + mi * (row_h + row_gap)
            lbl_w = 1.48
            lbl_box = make_shape_sp(
                nxt, f"cover_meta_lbl_bg_{mi}", 0.70, ry, lbl_w, row_h,
                prst="roundRect", corner_radius_in=0.08,
                grad_stops=[(0, palette.primary, 1.0), (100000, palette.accent, 0.95)],
                angle_deg=0.0,
            )
            attach_text_body(
                lbl_box, [ml[:10] or "信息"], font_family=font, font_pt=10.5, min_font_pt=9.0, bold=True,
                color_hex=best_text_on(mix_hex(palette.primary, palette.accent, 0.45), "FFFFFF", palette.dark),
                align="ctr", anchor="ctr", l_ins_in=0.04, r_ins_in=0.04, t_ins_in=0.0, b_ins_in=0.0,
                box_in=(lbl_w - 0.08, row_h),
            )
            val_w = content_w - lbl_w - 0.10
            val_box = make_shape_sp(
                nxt + 1, f"cover_meta_val_bg_{mi}", 0.70 + lbl_w + 0.10, ry, val_w, row_h,
                prst="roundRect", corner_radius_in=0.08,
                solid_hex=palette.card_bg, solid_alpha=0.80,
                border_hex=palette.accent if mi == 1 else palette.card_border, border_pt=0.9, border_alpha=0.75,
            )
            attach_text_body(
                val_box, [mv or ml], font_family=font, font_pt=11.5, min_font_pt=9.5, bold=True,
                color_hex="FFFFFF", highlight_hex=palette.accent, anchor="ctr",
                l_ins_in=0.14, r_ins_in=0.10, t_ins_in=0.0, b_ins_in=0.0, box_in=(val_w - 0.24, row_h),
            )
            tree.extend([lbl_box, val_box])
            nxt += 2

        # Right-Side High-DPI 3D Isometric Hero Showcase Card
        hx, hy, hw, hh = 7.72, 0.72, 5.08, 6.08
        hero_frame = make_shape_sp(
            nxt, "cover_hero_frame", hx, hy, hw, hh,
            prst="roundRect", corner_radius_in=0.20,
            solid_hex=palette.card_bg, solid_alpha=0.45,
            border_hex=palette.accent, border_pt=1.35, border_alpha=0.85,
            glow_hex=palette.accent, glow_rad_pt=10.0, glow_alpha=0.40,
        )
        tree.append(hero_frame)
        nxt += 1
        if s_rels_root is not None and new_parts is not None:
            hero_img = render_3d_hero_illustration(palette, title_txt, sub_txt, size=(1200, 1400))
            inject_picture_box(
                tree, s_rels_root, new_parts, nxt, "cover_hero_img", hero_img,
                hx + 0.10, hy + 0.10, hw - 0.20, hh - 0.20,
                prst="roundRect", corner_radius_in=0.16,
                border_hex=palette.accent, border_pt=0.75, border_alpha=0.50,
                shadow=True, glow_hex=palette.accent, glow_rad_pt=8.0, glow_alpha=0.35,
                media_prefix="hero3d",
            )
            nxt += 1
        nxt = _add_hud_flare(tree, nxt, s_rels_root, new_parts, palette, hx + 0.5, hy - 0.05, hw - 1.0, 0.12, "hero_top_flare")
        nxt = _add_hud_flare(tree, nxt, s_rels_root, new_parts, palette, hx + 0.6, hy + hh - 0.06, hw - 1.2, 0.12, "hero_bot_flare")
        return nxt

    # === SCIENTIFIC COVER: Authentic NSFC Upper Light Stage + Deep Textured Lower Banner ===
    nxt = _add_sci_corner_brackets(tree, nxt, palette)
    top_trim = make_shape_sp(
        nxt, "sci_cov_top_trim", 0.0, 0.0, 13.333, 0.08,
        grad_stops=[(0, palette.primary, 1.0), (100000, palette.accent, 1.0)], angle_deg=0.0,
    )
    tree.append(top_trim)
    nxt += 1

    # Flanked-diamond top kicker
    kicker_txt = (spec.kicker or brief.institution or "国家自然科学基金项目申请汇报")[:44]
    k_sp = make_shape_sp(nxt, "cover_kicker", 2.0, 0.56, 9.333, 0.42)
    attach_text_body(
        k_sp, [kicker_txt], font_family=font, font_pt=14.0, min_font_pt=11.0, bold=True,
        color_hex=palette.primary, align="ctr", anchor="ctr", l_ins_in=0.0, r_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0,
        box_in=(9.333, 0.42),
    )
    fl_l = make_shape_sp(nxt + 1, "sci_cov_line_l", 1.15, 0.76, 1.40, 0.02, solid_hex=palette.accent, solid_alpha=0.70)
    fl_r = make_shape_sp(nxt + 2, "sci_cov_line_r", 10.78, 0.76, 1.40, 0.02, solid_hex=palette.accent, solid_alpha=0.70)
    tree.extend([k_sp, fl_l, fl_r])
    nxt += 3

    # Monumental Centered Serif Academic Title
    title_txt = spec.title or brief.topic
    t_pt = 38.0 if len(title_txt) <= 18 else (32.0 if len(title_txt) <= 28 else 26.0)
    t_sp = make_shape_sp(nxt, "cover_title", 0.95, 1.12, 11.43, 1.98)
    attach_text_body(
        t_sp, [title_txt], font_family=hero_font, font_pt=t_pt, min_font_pt=20.0, bold=True,
        color_hex=palette.primary, align="ctr", anchor="ctr",
        l_ins_in=0.06, r_ins_in=0.06, t_ins_in=0.0, b_ins_in=0.0, box_in=(11.31, 1.98), leading=1.22,
    )
    tree.append(t_sp)
    nxt += 1

    # Subtitle
    sub_txt = spec.subtitle or brief.subtitle or brief.topic
    sub_sp = make_shape_sp(nxt, "cover_subtitle", 1.50, 3.18, 10.33, 0.68)
    attach_text_body(
        sub_sp, [sub_txt], font_family=font, font_pt=14.5, min_font_pt=11.0, bold=False,
        color_hex=palette.text_muted, highlight_hex=palette.primary, align="ctr", anchor="ctr",
        box_in=(10.33, 0.68), leading=1.24,
    )
    tree.append(sub_sp)
    nxt += 1

    # Lower Deep Architectural Textured Banner (y=4.34..7.50)
    banner_trim = make_shape_sp(nxt, "sci_cov_ban_trim", 0.0, 4.30, 13.333, 0.06, solid_hex=palette.accent)
    tree.append(banner_trim)
    nxt += 1
    if s_rels_root is not None and new_parts is not None:
        ban_img = render_scientific_cover_banner(palette, size=(1920, 460))
        inject_picture_box(
            tree, s_rels_root, new_parts, nxt, "sci_cov_banner_img", ban_img,
            0.0, 4.36, 13.333, 3.14,
            prst="rect", corner_radius_in=None, border_hex=None, media_prefix="sciban",
        )
        nxt += 1
    else:
        ban_sp = make_shape_sp(nxt, "sci_cov_banner_fb", 0.0, 4.36, 13.333, 3.14, solid_hex=palette.primary)
        tree.append(ban_sp)
        nxt += 1

    # Straddling Royal Presenter Pill over horizon
    pres_txt = f"汇报人：{brief.presenter}" if brief.presenter else (kicker_txt[:22])
    pw = min(5.4, max(3.4, sum(1.0 if ord(c) > 127 else 0.62 for c in pres_txt) * 0.21 + 1.0))
    pres_pill = make_shape_sp(
        nxt, "sci_cov_pres_pill", (13.333 - pw) * 0.5, 4.06, pw, 0.54,
        prst="roundRect", corner_radius_in=0.27,
        grad_stops=[(0, palette.primary, 1.0), (100000, mix_hex(palette.primary, palette.accent, 0.35), 1.0)],
        border_hex="FFFFFF", border_pt=1.6, shadow=True, shadow_alpha=0.25,
    )
    attach_text_body(
        pres_pill, [pres_txt], font_family=font, font_pt=14.0, min_font_pt=10.5, bold=True,
        color_hex="FFFFFF", align="ctr", anchor="ctr", l_ins_in=0.14, r_ins_in=0.14, t_ins_in=0.0, b_ins_in=0.0,
        box_in=(pw - 0.28, 0.54),
    )
    tree.append(pres_pill)
    nxt += 1

    # 3 Frosted Institutional Cards over Deep Banner
    n_m = len(meta_items)
    m_gap = 0.28
    m_w = min(3.75, (11.6 - m_gap * max(0, n_m - 1)) / max(1, n_m))
    mx0 = (13.333 - (n_m * m_w + max(0, n_m - 1) * m_gap)) * 0.5
    for mi, (ml, mv) in enumerate(meta_items):
        mx = mx0 + mi * (m_w + m_gap)
        card = make_shape_sp(
            nxt, f"cover_meta_card_{mi}", mx, 5.04, m_w, 1.48,
            prst="roundRect", corner_radius_in=0.12,
            solid_hex=mix_hex(palette.primary, palette.dark, 0.45), solid_alpha=0.72,
            border_hex="FFFFFF", border_pt=0.9, border_alpha=0.28,
        )
        lbl_sp = make_shape_sp(nxt + 1, f"cover_meta_lbl_{mi}", mx + 0.16, 5.20, m_w - 0.32, 0.30)
        attach_text_body(
            lbl_sp, [ml or "信息"], font_family=font, font_pt=10.5, min_font_pt=9.0, bold=True,
            color_hex=mix_hex("FFFFFF", palette.accent, 0.38), align="ctr", anchor="ctr",
            l_ins_in=0.0, r_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0, box_in=(m_w - 0.32, 0.30),
        )
        val_sp = make_shape_sp(nxt + 2, f"cover_meta_val_{mi}", mx + 0.16, 5.56, m_w - 0.32, 0.78)
        attach_text_body(
            val_sp, [mv or ml], font_family=font, font_pt=13.5, min_font_pt=10.0, bold=True,
            color_hex="FFFFFF", align="ctr", anchor="ctr", box_in=(m_w - 0.32, 0.78),
        )
        tree.extend([card, lbl_sp, val_sp])
        nxt += 3

    return nxt


def build_toc_slide(
    slide_root: ET._Element,
    spec: SlideSpec,
    brief: OpenPPTBrief,
    palette: Palette,
    *,
    page_num: int,
    total_pages: int,
    start_id: int = 10,
    s_rels_root: ET._Element | None = None,
    new_parts: dict[str, bytes] | None = None,
) -> int:
    """Build either an NSFC Vertical-Pillar + Horizontal Capsules TOC or a 3D Glass HUD Matrix TOC."""
    nxt, vp = build_body_stage_chrome(
        slide_root, spec, brief, palette,
        page_num=page_num, total_pages=total_pages, start_id=start_id,
        s_rels_root=s_rels_root, new_parts=new_parts,
    )
    tree = slide_root.find("p:cSld/p:spTree", NS)
    assert tree is not None
    font = brief.font_family
    metric_font = preferred_display_font(brief.mode, "metric")
    hero_font = brief.display_font or preferred_display_font(brief.mode, "hero")
    is_dark = palette.is_dark_stage

    items = list(spec.units)
    if not items and brief.chapters:
        items = [UnitSpec(badge=f"{i+1:02d}", title=ch, body=f"第{i+1}部分核心研究内容与关键论证") for i, ch in enumerate(brief.chapters)]
    items = items[:6]
    if not items:
        return nxt

    vx, vy, vw, vh = vp
    n = len(items)

    if brief.mode == "scientific":
        # Authentic NSFC / Science Award TOC: Left Vertical Deep Pillar + Right Gradient Chapter Capsules
        pil_w = 2.80
        pil_h = vh - 0.16
        pil_y = vy + 0.08
        if s_rels_root is not None and new_parts is not None:
            ban = render_scientific_cover_banner(palette, size=(600, 1200))
            inject_picture_box(
                tree, s_rels_root, new_parts, nxt, "toc_pillar_bg", ban,
                vx, pil_y, pil_w, pil_h,
                prst="roundRect", corner_radius_in=0.14, border_hex=palette.primary, border_pt=1.0,
                shadow=True, media_prefix="tocpil",
            )
            nxt += 1
        else:
            pbg = make_shape_sp(nxt, "toc_pillar_bg", vx, pil_y, pil_w, pil_h, prst="roundRect", corner_radius_in=0.14, solid_hex=palette.primary, shadow=True)
            tree.append(pbg)
            nxt += 1

        p_txt = make_shape_sp(nxt, "toc_pillar_txt", vx + 0.20, pil_y + 0.65, pil_w - 0.40, pil_h - 1.50)
        attach_text_body(
            p_txt, ["汇", "报", "目", "录"], font_family=hero_font, font_pt=38.0, min_font_pt=26.0, bold=True,
            color_hex="FFFFFF", align="ctr", anchor="ctr", leading=1.18, space_after_pt=6.0,
            box_in=(pil_w - 0.40, pil_h - 1.50),
        )
        sub_c = make_shape_sp(nxt + 1, "toc_pillar_en", vx + 0.20, pil_y + pil_h - 0.80, pil_w - 0.40, 0.44)
        attach_text_body(
            sub_c, ["C O N T E N T S"], font_family=metric_font, font_pt=12.0, min_font_pt=9.5, bold=True,
            color_hex=mix_hex("FFFFFF", palette.accent, 0.45), align="ctr", anchor="ctr",
            box_in=(pil_w - 0.40, 0.44),
        )
        tree.extend([p_txt, sub_c])
        nxt += 2

        rx = vx + pil_w + 0.36
        rw = vw - pil_w - 0.36
        row_gap = 0.22
        rh = min(1.30, (pil_h - row_gap * max(0, n - 1)) / n)
        y_start = pil_y + max(0.0, (pil_h - (n * rh + (n - 1) * row_gap)) * 0.5)

        for idx, u in enumerate(items):
            ry = y_start + idx * (rh + row_gap)
            cap = make_shape_sp(
                nxt, f"toc_row_{idx}", rx, ry, rw, rh,
                prst="roundRect", corner_radius_in=rh * 0.48,
                grad_stops=[(0, "FFFFFF", 0.98), (100000, palette.stage_bg_alt, 0.92)],
                border_hex=palette.primary if idx == 0 else palette.card_border,
                border_pt=1.35 if idx == 0 else 0.85, angle_deg=0.0, shadow=True, shadow_alpha=0.10,
            )
            circ_s = min(0.76, rh - 0.24)
            circ = make_shape_sp(
                nxt + 1, f"toc_idx_{idx}", rx + 0.18, ry + (rh - circ_s) * 0.5, circ_s, circ_s,
                prst="ellipse",
                grad_stops=[(0, palette.primary, 1.0), (100000, mix_hex(palette.primary, palette.accent, 0.45), 1.0)],
                shadow=True, shadow_alpha=0.18,
            )
            attach_text_body(
                circ, [u.badge or f"{idx+1:02d}"], font_family=metric_font, font_pt=18.0, min_font_pt=12.5, bold=True,
                color_hex="FFFFFF", align="ctr", anchor="ctr", l_ins_in=0.0, r_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0,
                box_in=(circ_s, circ_s),
            )
            tx = rx + 0.18 + circ_s + 0.24
            t_w = min(2.75, rw * 0.33)
            tsp = make_shape_sp(nxt + 2, f"toc_title_{idx}", tx, ry + 0.10, t_w, rh - 0.20)
            attach_text_body(
                tsp, [u.title or f"章节 {idx+1}"], font_family=font, font_pt=16.0, min_font_pt=12.0, bold=True,
                color_hex=palette.primary, anchor="ctr", l_ins_in=0.0, r_ins_in=0.04, t_ins_in=0.0, b_ins_in=0.0,
                box_in=(t_w, rh - 0.20),
            )
            vsep = make_shape_sp(
                nxt + 3, f"toc_vsep_{idx}", tx + t_w + 0.08, ry + 0.24, 0.02, rh - 0.48,
                solid_hex=palette.card_border,
            )
            bx = tx + t_w + 0.24
            bw = rw - (bx - rx) - 0.30
            bsp = make_shape_sp(nxt + 4, f"toc_body_{idx}", bx, ry + 0.10, bw, rh - 0.20)
            desc = u.body or (" | ".join(u.bullets[:2]) if u.bullets else "核心问题、方案设计与实证结论")
            attach_text_body(
                bsp, [desc], font_family=font, font_pt=12.0, min_font_pt=9.5,
                color_hex=palette.text_muted, highlight_hex=palette.primary, anchor="ctr",
                l_ins_in=0.0, r_ins_in=0.04, t_ins_in=0.0, b_ins_in=0.0, box_in=(bw, rh - 0.20),
            )
            tree.extend([cap, circ, tsp, vsep, bsp])
            nxt += 5
        return nxt

    # === FLAGSHIP 3D TOC: Translucent Dark Glass HUD Matrix + Mini 3D Vignettes + Specular Flares ===
    cols = 2 if n in (4, 6) else (3 if n == 3 else 2)
    rows = math.ceil(n / cols)
    gap_x, gap_y = 0.30, 0.26
    cw = (vw - gap_x * (cols - 1)) / cols
    ch = min(2.65, (vh - gap_y * (rows - 1) - 0.10) / rows)
    y_start = vy + max(0.05, (vh - (rows * ch + (rows - 1) * gap_y)) * 0.45)

    for idx, u in enumerate(items):
        r, c = idx // cols, idx % cols
        x = vx + c * (cw + gap_x)
        y = y_start + r * (ch + gap_y)
        card = make_shape_sp(
            nxt, f"toc_card_{idx}", x, y, cw, ch,
            prst="roundRect", corner_radius_in=0.14,
            grad_stops=[(0, palette.card_bg, 0.90), (100000, palette.stage_bg_alt, 0.86)],
            border_hex=palette.accent if idx == 0 else palette.card_border,
            border_pt=1.2 if idx == 0 else 0.9, glow_hex=palette.accent if idx == 0 else None, glow_rad_pt=6.0, glow_alpha=0.25,
        )
        badge_sp = make_custom_polygon_sp(
            nxt + 1, f"toc_badge_{idx}", x + 0.18, y + 0.20, 0.72, 0.68,
            [(0, 120), (150, 0), (850, 0), (1000, 120), (1000, 880), (850, 1000), (150, 1000), (0, 880)],
            grad_stops=[(0, palette.primary, 1.0), (100000, palette.accent, 1.0)], angle_deg=135.0,
        )
        attach_text_body(
            badge_sp, [u.badge or f"{idx + 1:02d}"], font_family=metric_font, font_pt=18.0, min_font_pt=13.0, bold=True,
            color_hex=best_text_on(mix_hex(palette.primary, palette.accent, 0.45), "FFFFFF", palette.dark),
            align="ctr", anchor="ctr", l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.0, b_ins_in=0.0, box_in=(0.68, 0.68),
        )
        tree.extend([card, badge_sp])
        nxt += 2
        nxt = _add_hud_flare(tree, nxt, s_rels_root, new_parts, palette, x + 0.35, y - 0.05, cw - 0.70, 0.10, f"toc_flare_{idx}")

        # Reserve right mini 3D vignette when card wide enough (cw >= 4.8)
        has_vig = (s_rels_root is not None and new_parts is not None and cw >= 4.5)
        vig_w = 1.68 if has_vig else 0.0
        tx_x = x + 1.04
        tx_w = cw - 1.24 - (vig_w + 0.16 if has_vig else 0.0)
        t_sp = make_shape_sp(nxt, f"toc_title_{idx}", tx_x, y + 0.18, tx_w, 0.48)
        attach_text_body(
            t_sp, [u.title or f"章节 {idx+1}"], font_family=font, font_pt=16.5, min_font_pt=12.5, bold=True,
            color_hex="FFFFFF", anchor="ctr", l_ins_in=0.0, r_ins_in=0.02, t_ins_in=0.0, b_ins_in=0.0, box_in=(tx_w, 0.48),
        )
        rule_sp = make_shape_sp(nxt + 1, f"toc_rule_{idx}", tx_x, y + 0.70, min(2.0, tx_w * 0.55), 0.03, solid_hex=palette.accent)
        b_sp = make_shape_sp(nxt + 2, f"toc_body_{idx}", tx_x, y + 0.80, tx_w, max(0.50, ch - 0.96))
        desc = u.body or (" | ".join(u.bullets[:2]) if u.bullets else "核心问题、技术方案与实验验证")
        attach_text_body(
            b_sp, [desc], font_family=font, font_pt=11.5, min_font_pt=9.5,
            color_hex=palette.text_muted, highlight_hex=palette.accent, anchor="t",
            l_ins_in=0.0, r_ins_in=0.02, t_ins_in=0.02, b_ins_in=0.02, box_in=(tx_w, max(0.50, ch - 0.96)),
        )
        tree.extend([t_sp, rule_sp, b_sp])
        nxt += 3

        if has_vig:
            vig = render_3d_card_vignette(palette, u.title, desc, idx, size=(520, 380))
            inject_picture_box(
                tree, s_rels_root, new_parts, nxt, f"toc_vig_{idx}", vig,
                x + cw - vig_w - 0.16, y + 0.22, vig_w, ch - 0.44,
                prst="roundRect", corner_radius_in=0.10, border_hex=palette.accent, border_pt=0.8, border_alpha=0.55,
                media_prefix="tocv",
            )
            nxt += 1

    return nxt


def build_section_slide(
    slide_root: ET._Element,
    spec: SlideSpec,
    brief: OpenPPTBrief,
    palette: Palette,
    *,
    page_num: int,
    total_pages: int,
    start_id: int = 10,
    s_rels_root: ET._Element | None = None,
    new_parts: dict[str, bytes] | None = None,
) -> int:
    """Build a dramatic chapter transition stage combining M0/M3 hero graphics and typography."""
    tree = slide_root.find("p:cSld/p:spTree", NS)
    assert tree is not None
    nxt = start_id
    font = brief.font_family
    hero_font = brief.display_font or preferred_display_font(brief.mode, "hero")
    metric_font = preferred_display_font(brief.mode, "metric")
    part_num = f"{(spec.chapter_index or 0) + 1:02d}"

    if s_rels_root is not None and new_parts is not None:
        apply_stage_shell_to_slide(slide_root, s_rels_root, new_parts, palette, mode=brief.mode, role="section", variant=page_num)

    if brief.mode == "flagship_3d":
        nxt = _add_3d_hud_accents(tree, nxt, palette)
        wm_sp = make_shape_sp(nxt, "sec_num_wm", 0.85, 1.05, 3.6, 1.8)
        attach_text_body(
            wm_sp, [part_num], font_family=metric_font, font_pt=86.0, min_font_pt=56.0, bold=True,
            color_hex="FFFFFF",
            grad_text_stops=[(0, "FFFFFF", 1.0), (50000, palette.accent, 0.90), (100000, palette.primary, 0.55)],
            text_shadow=True, anchor="ctr", l_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0,
        )
        pill_txt = spec.kicker or f"PART {part_num}"
        vis_w = sum(1.0 if ord(ch) > 127 else 0.62 for ch in pill_txt)
        pw = min(6.6, max(2.4, vis_w * 0.18 + 0.68))
        pill_sp = make_shape_sp(
            nxt + 1, "sec_pill", 0.90, 2.75, pw, 0.42, prst="roundRect", corner_radius_in=0.20,
            solid_hex=mix_hex(palette.dark, palette.primary, 0.42), solid_alpha=0.90,
            border_hex=palette.accent, border_pt=1.20,
            glow_hex=palette.accent, glow_rad_pt=5.0, glow_alpha=0.35,
        )
        attach_text_body(
            pill_sp, [pill_txt], font_family=font, font_pt=11.0, min_font_pt=9.5, bold=True,
            color_hex="FFFFFF", align="ctr", anchor="ctr", l_ins_in=0.08, r_ins_in=0.08, t_ins_in=0.0, b_ins_in=0.0, box_in=(pw - 0.16, 0.42),
        )
        sec_title = make_shape_sp(nxt + 2, "sec_title", 0.88, 3.30, 7.10, 1.48)
        attach_text_body(
            sec_title, [spec.title], font_family=hero_font, font_pt=38.0, min_font_pt=24.0, bold=True,
            color_hex="FFFFFF",
            grad_text_stops=[(0, "FFFFFF", 1.0), (70000, mix_hex("FFFFFF", palette.accent, 0.35), 1.0), (100000, palette.accent, 1.0)],
            text_shadow=True, anchor="ctr", l_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0, box_in=(7.10, 1.48),
        )
        tree.extend([wm_sp, pill_sp, sec_title])
        nxt += 3

        if spec.subtitle:
            sub_bg = make_shape_sp(
                nxt, "sec_sub_bg", 0.84, 4.88, 7.22, 0.92,
                prst="roundRect", corner_radius_in=0.10,
                solid_hex=palette.dark, solid_alpha=0.76,
                border_hex=palette.accent, border_pt=0.85, border_alpha=0.48,
            )
            sub_sp = make_shape_sp(nxt + 1, "sec_sub", 0.96, 4.90, 6.98, 0.88)
            attach_text_body(
                sub_sp, [spec.subtitle], font_family=font, font_pt=13.0, min_font_pt=10.5,
                color_hex="F1F5F9", highlight_hex=palette.accent, anchor="ctr", l_ins_in=0.02, r_ins_in=0.02,
                box_in=(6.94, 0.88), text_shadow=True,
            )
            tree.extend([sub_bg, sub_sp])
            nxt += 2

        if s_rels_root is not None and new_parts is not None:
            vis = render_3d_hero_illustration(palette, spec.title, spec.subtitle or "", size=(960, 960))
            inject_picture_box(
                tree, s_rels_root, new_parts, nxt, "sec_hero_vis", vis,
                8.25, 1.45, 4.45, 4.60,
                prst="roundRect", corner_radius_in=0.18,
                border_hex=palette.accent, border_pt=1.2, border_alpha=0.75,
                glow_hex=palette.accent, glow_rad_pt=8.0, glow_alpha=0.35, media_prefix="sec3d",
            )
            nxt += 1
        return nxt

    # Scientific Section Divider: Left Architectural Deep Spine + Right Academic Title
    if s_rels_root is not None and new_parts is not None:
        ban = render_scientific_cover_banner(palette, size=(720, 1200))
        inject_picture_box(
            tree, s_rels_root, new_parts, nxt, "sec_sci_left", ban,
            0.0, 0.0, 4.55, 7.50, prst="rect", corner_radius_in=None, media_prefix="scisec",
        )
        nxt += 1
    else:
        lpanel = make_shape_sp(nxt, "sec_sci_left", 0.0, 0.0, 4.55, 7.50, solid_hex=palette.primary)
        tree.append(lpanel)
        nxt += 1

    r_bar = make_shape_sp(nxt, "sec_sci_accent_bar", 4.55, 0.0, 0.12, 7.50, solid_hex=palette.accent)
    wm_sp = make_shape_sp(nxt + 1, "sec_num_wm", 0.70, 2.00, 3.15, 1.80)
    attach_text_body(
        wm_sp, [part_num], font_family=metric_font, font_pt=84.0, min_font_pt=56.0, bold=True,
        color_hex="FFFFFF", align="ctr", anchor="ctr", l_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0, box_in=(3.15, 1.80),
    )
    pill_txt = spec.kicker or f"SECTION {part_num}"
    vis_w = sum(1.0 if ord(ch) > 127 else 0.62 for ch in pill_txt)
    pw = min(3.95, max(2.45, vis_w * 0.16 + 0.56))
    pill_sp = make_shape_sp(
        nxt + 2, "sec_pill", (4.55 - pw) * 0.5, 4.05, pw, 0.44,
        prst="roundRect", corner_radius_in=0.22,
        solid_hex=mix_hex(palette.primary, palette.dark, 0.35), border_hex="FFFFFF", border_pt=1.1,
    )
    attach_text_body(
        pill_sp, [pill_txt], font_family=font, font_pt=11.0, min_font_pt=9.0, bold=True,
        color_hex="FFFFFF", align="ctr", anchor="ctr", l_ins_in=0.06, r_ins_in=0.06, t_ins_in=0.0, b_ins_in=0.0, box_in=(pw - 0.12, 0.44),
    )
    sec_title = make_shape_sp(nxt + 3, "sec_title", 5.20, 2.25, 7.40, 1.55)
    attach_text_body(
        sec_title, [spec.title], font_family=hero_font, font_pt=34.0, min_font_pt=22.0, bold=True,
        color_hex=palette.primary, anchor="ctr", l_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0, box_in=(7.40, 1.55),
    )
    div_sp = make_shape_sp(nxt + 4, "sec_div", 5.20, 3.95, 3.80, 0.04, solid_hex=palette.accent)
    tree.extend([r_bar, wm_sp, pill_sp, sec_title, div_sp])
    nxt += 5
    if spec.subtitle:
        sub_sp = make_shape_sp(nxt, "sec_sub", 5.20, 4.18, 7.20, 1.05)
        attach_text_body(
            sub_sp, [spec.subtitle], font_family=font, font_pt=14.5, min_font_pt=11.0,
            color_hex=palette.text_muted, anchor="t", l_ins_in=0.0, box_in=(7.20, 1.05),
        )
        tree.append(sub_sp)
        nxt += 1
    return nxt


def build_closing_slide(
    slide_root: ET._Element,
    spec: SlideSpec,
    brief: OpenPPTBrief,
    palette: Palette,
    *,
    page_num: int,
    total_pages: int,
    start_id: int = 10,
    s_rels_root: ET._Element | None = None,
    new_parts: dict[str, bytes] | None = None,
) -> int:
    """Build a monumental full-bleed Closing & Q&A slide."""
    tree = slide_root.find("p:cSld/p:spTree", NS)
    assert tree is not None
    nxt = start_id
    font = brief.font_family
    hero_font = brief.display_font or preferred_display_font(brief.mode, "hero")

    if brief.mode == "flagship_3d":
        if s_rels_root is not None and new_parts is not None:
            apply_stage_shell_to_slide(slide_root, s_rels_root, new_parts, palette, mode="flagship_3d", role="closing", variant=page_num)
        nxt = _add_3d_hud_accents(tree, nxt, palette)
        pill_fill = palette.accent
        halo_clr = palette.accent
    else:
        if s_rels_root is not None and new_parts is not None:
            ban = render_scientific_cover_banner(palette, size=(1920, 1080))
            inject_picture_box(
                tree, s_rels_root, new_parts, nxt, "close_sci_bg", ban,
                0.0, 0.0, 13.333, 7.50, prst="rect", corner_radius_in=None, media_prefix="scicls",
            )
            nxt += 1
        else:
            bg = make_shape_sp(nxt, "close_sci_bg", 0.0, 0.0, 13.333, 7.50, solid_hex=palette.primary)
            tree.append(bg)
            nxt += 1
        pill_fill = mix_hex(palette.primary, palette.dark, 0.35)
        halo_clr = "FFFFFF"

    pill_txt = spec.kicker or "THANK YOU  |  Q & A"
    vis_p = sum(1.0 if ord(ch) > 127 else 0.62 for ch in pill_txt)
    pw = min(8.2, max(3.2, vis_p * 0.19 + 0.80))
    pill_sp = make_shape_sp(
        nxt, "close_pill", (13.333 - pw) * 0.5, 1.38, pw, 0.46,
        prst="roundRect", corner_radius_in=0.23,
        solid_hex=pill_fill, border_hex="FFFFFF" if brief.mode == "scientific" else None, border_pt=1.0,
        shadow=True, glow_hex=palette.accent if brief.mode == "flagship_3d" else None, glow_rad_pt=6.0, glow_alpha=0.35,
    )
    attach_text_body(
        pill_sp, [pill_txt], font_family=font, font_pt=11.5, min_font_pt=9.5, bold=True,
        color_hex=best_text_on(pill_fill, light_hex="FFFFFF", dark_hex=palette.dark),
        align="ctr", anchor="ctr", l_ins_in=0.10, r_ins_in=0.10, t_ins_in=0.0, b_ins_in=0.0, box_in=(pw - 0.20, 0.46),
    )
    tree.append(pill_sp)
    nxt += 1

    title_txt = spec.title or "感谢各位专家审阅与指导"
    t_sp = make_shape_sp(nxt, "close_title", 1.0, 2.08, 11.333, 1.45)
    attach_text_body(
        t_sp, [title_txt], font_family=hero_font, font_pt=44.0 if len(title_txt) <= 16 else 36.0,
        min_font_pt=24.0, bold=True, color_hex="FFFFFF",
        grad_text_stops=[(0, "FFFFFF", 1.0), (68000, mix_hex("FFFFFF", palette.accent, 0.30), 1.0), (100000, palette.accent, 1.0)] if brief.mode == "flagship_3d" else None,
        text_shadow=True, align="ctr", anchor="ctr", box_in=(11.333, 1.45),
    )
    tree.append(t_sp)
    nxt += 1

    rule = make_shape_sp(
        nxt, "close_rule", 4.16, 3.66, 5.0, 0.04,
        grad_stops=[(0, halo_clr, 0.1), (50000, halo_clr, 0.95), (100000, halo_clr, 0.1)], angle_deg=0.0,
    )
    dia = make_shape_sp(nxt + 1, "close_dia", 6.60, 3.61, 0.13, 0.13, prst="diamond", solid_hex=halo_clr)
    tree.extend([rule, dia])
    nxt += 2
    nxt = _add_hud_flare(tree, nxt, s_rels_root, new_parts, palette, 4.16, 3.61, 5.0, 0.12, "close_rule_flare")

    sub_txt = spec.subtitle or f"{brief.topic}  |  {brief.presenter or '研究团队'}"
    sub_sp = make_shape_sp(nxt, "close_sub", 1.3, 3.92, 10.733, 0.72)
    attach_text_body(
        sub_sp, [sub_txt], font_family=font, font_pt=14.5, min_font_pt=11.0,
        color_hex="E2E8F0", align="ctr", anchor="ctr", box_in=(10.733, 0.72),
    )
    tree.append(sub_sp)
    nxt += 1

    capsules = list(spec.units)[:3]
    if not capsules:
        capsules = [
            UnitSpec(title="汇报主题", body=brief.topic[:28]),
            UnitSpec(title="汇报团队", body=brief.presenter or brief.institution or "OPENPPT"),
        ]
    n_c = len(capsules)
    cap_w = min(3.75, (11.6 - 0.28 * max(0, n_c - 1)) / n_c) if n_c > 1 else 6.4
    tot_w = n_c * cap_w + max(0, n_c - 1) * 0.28
    cx0 = (13.333 - tot_w) * 0.5
    cy0 = 4.98
    for ci, u in enumerate(capsules):
        cx = cx0 + ci * (cap_w + 0.28)
        cap_bg = make_shape_sp(
            nxt, f"close_cap_{ci}", cx, cy0, cap_w, 1.08,
            prst="roundRect", corner_radius_in=0.14,
            solid_hex=palette.card_bg if brief.mode == "flagship_3d" else mix_hex(palette.primary, palette.dark, 0.45),
            solid_alpha=0.80,
            border_hex=palette.accent if brief.mode == "flagship_3d" else "FFFFFF", border_pt=1.0, border_alpha=0.55 if brief.mode == "flagship_3d" else 0.30,
        )
        cl = u.title or u.badge or "联系信息"
        cv = u.body or (" | ".join(u.bullets[:1]) if u.bullets else "")
        l_sp = make_shape_sp(nxt + 1, f"close_cl_{ci}", cx + 0.14, cy0 + 0.10, cap_w - 0.28, 0.28)
        attach_text_body(
            l_sp, [cl], font_family=font, font_pt=10.0, min_font_pt=8.5, bold=True,
            color_hex=mix_hex("FFFFFF", palette.accent, 0.50), align="ctr", anchor="ctr",
            l_ins_in=0.0, r_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0, box_in=(cap_w - 0.28, 0.28),
        )
        v_sp = make_shape_sp(nxt + 2, f"close_cv_{ci}", cx + 0.12, cy0 + 0.38, cap_w - 0.24, 0.56)
        c_val = cv or cl
        attach_text_body(
            v_sp, [c_val], font_family=font, font_pt=11.5 if len(c_val) > 12 else 13.0, min_font_pt=9.0, bold=True,
            color_hex="FFFFFF", align="ctr", anchor="ctr", l_ins_in=0.02, r_ins_in=0.02, box_in=(cap_w - 0.24, 0.56),
        )
        tree.extend([cap_bg, l_sp, v_sp])
        nxt += 3
        nxt = _add_hud_flare(tree, nxt, s_rels_root, new_parts, palette, cx + 0.35, cy0 - 0.05, cap_w - 0.70, 0.09, f"close_flare_{ci}")

    return nxt

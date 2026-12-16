"""Native vector Roadmap Architecture & Hybrid High-DPI Figure / 3D Schematic compilers."""
from __future__ import annotations

import math

from lxml import etree as ET

from ..ir import OpenPPTBrief, SlideSpec, UnitSpec
from ..ooxml.package import NS
from ..ooxml.primitives import (
    attach_text_body,
    inject_picture_box,
    make_connector_cxn,
    make_custom_polygon_sp,
    make_shape_sp,
)
from ..palettes import Palette, best_text_on, mix_hex
from ..visuals.domain_artists import (
    render_3d_hero_illustration,
    render_hud_edge_flare_rgba,
    render_scientific_composite_figure,
)
from .cards_solver import add_takeaway_banner


def build_roadmap_diagram_slide(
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
    """Compile a multi-tier layered roadmap / system architecture with HUD glass & chevron rails."""
    nxt, vp = add_takeaway_banner(tree, start_id, spec.takeaway, viewport_in, palette, brief.font_family)
    vx, vy, vw, vh = vp
    font = brief.font_family
    is_dark = palette.is_dark_stage
    hl_clr = palette.accent if is_dark else palette.primary

    rm = spec.roadmap
    tiers = list(rm.tiers) if (rm and rm.tiers) else []
    if not tiers:
        from ..ir import RoadmapTierSpec
        tiers = [RoadmapTierSpec(label="核心架构层", nodes=spec.units or [UnitSpec(title=spec.title, body=spec.subtitle)])]
    tiers = tiers[:4]

    has_side = bool(rm and rm.side_pillar)
    has_bottom = bool(rm and rm.bottom_bar)
    side_w = 1.56 if has_side else 0.0
    side_gap = 0.22 if has_side else 0.0
    bot_h = 0.48 if has_bottom else 0.0
    bot_gap = 0.16 if has_bottom else 0.0

    main_w = vw - side_w - side_gap
    main_h = vh - bot_h - bot_gap
    n_tiers = len(tiers)
    tier_gap = 0.16 if n_tiers >= 4 else 0.22
    tier_h = (main_h - tier_gap * max(0, n_tiers - 1)) / n_tiers
    hdr_w = 1.85
    hdr_gap = 0.18
    lane_x = vx + hdr_w + hdr_gap
    lane_w = main_w - hdr_w - hdr_gap

    min_fitted = 99.0
    for ti, tier in enumerate(tiers):
        ty = vy + ti * (tier_h + tier_gap)
        if is_dark:
            t_clr = palette.primary if ti % 2 == 0 else palette.accent
            t_end = mix_hex(t_clr, palette.highlight, 0.25)
        else:
            t_clr = palette.primary if ti % 2 == 0 else mix_hex(palette.primary, palette.accent, 0.58)
            t_end = mix_hex(palette.primary, palette.accent, 0.28) if ti % 2 == 0 else palette.primary

        hdr_id = nxt
        tier_hdr = make_custom_polygon_sp(
            hdr_id, f"rm_tier_hdr_{ti}", vx, ty, hdr_w, tier_h,
            [(0, 0), (880, 0), (1000, 500), (880, 1000), (0, 1000)],
            grad_stops=[(0, t_clr, 1.0), (100000, t_end, 1.0)],
            angle_deg=135.0, shadow=not is_dark,
        )
        t_fg = best_text_on(mix_hex(t_clr, t_end, 0.5), light_hex="FFFFFF", dark_hex=palette.dark)
        attach_text_body(
            tier_hdr, [tier.label], font_family=font, font_pt=13.0, min_font_pt=10.0, bold=True,
            color_hex=t_fg, align="ctr", anchor="ctr", l_ins_in=0.10, r_ins_in=0.18,
            box_in=(hdr_w - 0.28, tier_h),
        )
        lane_bg = make_shape_sp(
            nxt + 1, f"rm_lane_{ti}", lane_x, ty, lane_w, tier_h,
            prst="roundRect", corner_radius_in=0.10,
            solid_hex=mix_hex(palette.stage_bg_alt, palette.card_bg, 0.50),
            solid_alpha=0.82 if is_dark else 0.96,
            border_hex=palette.card_border, border_pt=0.85, border_alpha=0.75,
        )
        tree.extend([tier_hdr, lane_bg])
        nxt += 2

        nodes = (tier.nodes or [UnitSpec(title=tier.label)])[:5]
        nn = len(nodes)
        ngap = 0.16
        pad_x = 0.14
        pad_y = 0.06 if n_tiers >= 4 else 0.09
        nw = (lane_w - pad_x * 2 - ngap * max(0, nn - 1)) / nn
        nh = max(0.56, tier_h - pad_y * 2)

        for ni, nd in enumerate(nodes):
            nx = lane_x + pad_x + ni * (nw + ngap)
            ny = ty + pad_y
            ncard = make_shape_sp(
                nxt, f"rm_node_{ti}_{ni}", nx, ny, nw, nh,
                prst="roundRect", corner_radius_in=0.08,
                solid_hex=palette.card_bg, solid_alpha=0.84 if is_dark else 0.98,
                border_hex=t_clr, border_pt=0.95, border_alpha=0.70,
                shadow=not is_dark, shadow_alpha=0.10,
            )
            ntop = make_shape_sp(
                nxt + 1, f"rm_ntop_{ti}_{ni}", nx + 0.10, ny, nw - 0.20, 0.04, solid_hex=t_clr,
            )
            title_h = min(0.32 if n_tiers >= 4 else 0.38, nh * 0.40)
            ntitle = make_shape_sp(nxt + 2, f"rm_ntitle_{ti}_{ni}", nx + 0.08, ny + 0.05, nw - 0.16, title_h)
            tr = attach_text_body(
                ntitle, [nd.title or f"模块 {ni + 1}"], font_family=font,
                font_pt=11.0 if n_tiers >= 4 else 12.0, min_font_pt=9.0, bold=True,
                color_hex="FFFFFF" if is_dark else palette.primary, align="ctr", anchor="ctr",
                l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.0, b_ins_in=0.0, box_in=(nw - 0.16, title_h),
            )
            tree.extend([ncard, ntop, ntitle])
            nxt += 3
            body_txt = nd.body or (" | ".join(nd.bullets[:2]) if nd.bullets else "")
            if body_txt and nh >= 0.54:
                bh = max(0.24, nh - title_h - 0.09)
                nbody = make_shape_sp(nxt, f"rm_nbody_{ti}_{ni}", nx + 0.08, ny + title_h + 0.06, nw - 0.16, bh)
                br = attach_text_body(
                    nbody, [body_txt], font_family=font,
                    font_pt=9.5 if n_tiers >= 4 else 10.5, min_font_pt=8.5,
                    color_hex=palette.text_muted, highlight_hex=hl_clr, align="ctr", anchor="t",
                    l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.0, b_ins_in=0.02, box_in=(nw - 0.16, bh),
                )
                min_fitted = min(min_fitted, br["fitted_font_pt"])
                tree.append(nbody)
                nxt += 1
            min_fitted = min(min_fitted, tr["fitted_font_pt"])

        if ti < n_tiers - 1:
            for ax_frac in (0.28, 0.72):
                ax = lane_x + lane_w * ax_frac
                arr = make_connector_cxn(
                    nxt, f"rm_tier_arr_{ti}_{int(ax_frac*100)}", ax, ty + tier_h + 0.01, 0.01, tier_gap - 0.02,
                    color_hex=palette.accent if is_dark else palette.primary, width_pt=2.0, arrow_end=True,
                )
                tree.append(arr)
                nxt += 1

    if has_side and rm is not None:
        sx = vx + main_w + side_gap
        p_top = palette.primary
        p_bot = mix_hex(palette.primary, palette.accent, 0.35)
        pillar = make_shape_sp(
            nxt, "rm_side_pillar", sx, vy, side_w, main_h,
            prst="roundRect", corner_radius_in=0.12,
            grad_stops=[(0, p_top, 1.0), (100000, p_bot, 1.0)],
            angle_deg=90.0, shadow=not is_dark,
        )
        p_fg = best_text_on(mix_hex(p_top, p_bot, 0.5), light_hex="FFFFFF", dark_hex=palette.dark)
        attach_text_body(
            pillar, [rm.side_pillar], font_family=font, font_pt=12.0, min_font_pt=9.5, bold=True,
            color_hex=p_fg, align="ctr", anchor="ctr", l_ins_in=0.12, r_ins_in=0.12, box_in=(side_w - 0.24, main_h),
        )
        tree.append(pillar)
        nxt += 1

    if has_bottom and rm is not None:
        by = vy + main_h + bot_gap
        bbar = make_shape_sp(
            nxt, "rm_bottom_bar", vx, by, vw, bot_h,
            prst="roundRect", corner_radius_in=0.10,
            solid_hex=palette.card_bg, solid_alpha=0.84 if is_dark else 0.98,
            border_hex=palette.primary, border_pt=1.1,
        )
        attach_text_body(
            bbar, [rm.bottom_bar], font_family=font, font_pt=11.5, min_font_pt=9.5, bold=True,
            color_hex=palette.text_main, highlight_hex=hl_clr, align="ctr", anchor="ctr",
            box_in=(vw, bot_h),
        )
        tree.append(bbar)
        nxt += 1

    return nxt, {"strategy": "roadmap_diagram", "tiers": n_tiers, "min_font_pt": min_fitted}


def _render_right_evidence_panel(
    tree: ET._Element,
    nxt: int,
    spec: SlideSpec,
    brief: OpenPPTBrief,
    palette: Palette,
    box_in: tuple[float, float, float, float],
    s_rels_root: ET._Element | None,
    new_parts: dict[str, bytes] | None,
) -> int:
    """Render Publication 3-Panel Scientific Figure (scientific) OR Hybrid 3D HUD Architecture Canvas."""
    sx, sy, sw, sh = box_in
    font = brief.font_family
    is_dark = palette.is_dark_stage
    sch = spec.schematic
    sch_title = (sch.title if sch and sch.title else "机制与技术原理示意图")
    nodes = list(sch.nodes) if (sch and sch.nodes) else list(spec.units)
    if not nodes:
        nodes = [
            UnitSpec(badge="A", title="输入特征", body="原始信号采集"),
            UnitSpec(badge="B", title="核心机制", body="协同调控转换"),
            UnitSpec(badge="C", title="目标输出", body="高稳态响应"),
        ]

    frame = make_shape_sp(
        nxt, "sch_frame", sx, sy, sw, sh,
        prst="roundRect", corner_radius_in=0.12,
        solid_hex=palette.card_bg, solid_alpha=0.82 if is_dark else 0.98,
        border_hex=palette.accent if is_dark else palette.card_border, border_pt=1.05,
        shadow=not is_dark, shadow_alpha=0.12,
    )
    hdr_strip = make_shape_sp(
        nxt + 1, "sch_hdr", sx, sy, sw, 0.44,
        prst="round2SameRect", corner_radius_in=0.12,
        solid_hex=mix_hex(palette.card_bg, palette.primary, 0.14 if not is_dark else 0.40),
        border_hex=palette.card_border, border_pt=0.75,
    )
    attach_text_body(
        hdr_strip, [sch_title], font_family=font, font_pt=12.0, min_font_pt=10.0, bold=True,
        color_hex="FFFFFF" if is_dark else palette.primary, align="ctr", anchor="ctr", box_in=(sw, 0.44),
    )
    tree.extend([frame, hdr_strip])
    nxt += 2

    if is_dark and s_rels_root is not None and new_parts is not None:
        flare = render_hud_edge_flare_rgba(palette, size=(560, 36))
        inject_picture_box(
            tree, s_rels_root, new_parts, nxt, "sch_flare", flare,
            sx + 0.5, sy - 0.05, sw - 1.0, 0.11,
            prst="rect", corner_radius_in=None, preserve_rgba=True, media_prefix="sflr",
        )
        nxt += 1

    cap_h = 0.34 if (sch and sch.caption) else 0.0
    if cap_h > 0 and sch is not None:
        cap_sp = make_shape_sp(nxt, "sch_caption", sx + 0.16, sy + sh - cap_h - 0.06, sw - 0.32, cap_h)
        attach_text_body(
            cap_sp, [sch.caption], font_family=font, font_pt=9.5, min_font_pt=8.5,
            color_hex=palette.text_muted, align="ctr", anchor="ctr", box_in=(sw - 0.32, cap_h),
        )
        tree.append(cap_sp)
        nxt += 1

    ix = sx + 0.16
    iy = sy + 0.52
    iw = sw - 0.32
    ih = sh - 0.62 - cap_h

    # Path 1 (Scientific): Publication-Grade 3-Panel Nature/NSFC Composite Figure (A, B, C)
    if brief.mode == "scientific" and s_rels_root is not None and new_parts is not None:
        node_dicts = [{"badge": nd.badge, "title": nd.title, "body": nd.body} for nd in nodes]
        fig_png = render_scientific_composite_figure(
            palette,
            title=sch_title,
            nodes=node_dicts,
            series_labels=["Ctrl", "Optimal"],
            size=(1160, 820),
        )
        inject_picture_box(
            tree, s_rels_root, new_parts, nxt, "sch_composite_fig", fig_png,
            ix, iy, iw, ih,
            prst="roundRect", corner_radius_in=0.08,
            border_hex=palette.card_border, border_pt=0.75, media_prefix="scifig",
        )
        return nxt + 1

    # Path 2 (flagship_3d or offline fallback): Hybrid 3D Architecture Visual Core + Editable Glass HUD Nodes
    kind = sch.kind if sch else "pipeline_mechanism"
    if kind in ("cycle_loop", "hub_network"):
        cx, cy = ix + iw * 0.5, iy + ih * 0.5
        if is_dark and s_rels_root is not None and new_parts is not None:
            core_w, core_h = min(2.35, iw * 0.38), min(1.85, ih * 0.44)
            core_vis = render_3d_hero_illustration(palette, sch_title, sch.center_label if sch else "", size=(720, 560))
            inject_picture_box(
                tree, s_rels_root, new_parts, nxt, "sch_3d_core", core_vis,
                cx - core_w * 0.5, cy - core_h * 0.5, core_w, core_h,
                prst="roundRect", corner_radius_in=0.14,
                border_hex=palette.accent, border_pt=1.2, border_alpha=0.80,
                glow_hex=palette.accent, glow_rad_pt=7.0, glow_alpha=0.40, media_prefix="sch3d",
            )
            c_lbl = (sch.center_label if sch and sch.center_label else "核心调控引擎")
            cl_pill = make_shape_sp(
                nxt + 1, "sch_core_lbl", cx - 1.05, cy + core_h * 0.5 - 0.36, 2.10, 0.32,
                prst="roundRect", corner_radius_in=0.14, solid_hex=palette.dark, solid_alpha=0.88,
                border_hex=palette.accent, border_pt=0.9,
            )
            attach_text_body(
                cl_pill, [c_lbl], font_family=font, font_pt=10.0, min_font_pt=8.5, bold=True,
                color_hex="FFFFFF", align="ctr", anchor="ctr", l_ins_in=0.04, r_ins_in=0.04, t_ins_in=0.0, b_ins_in=0.0,
                box_in=(2.02, 0.32),
            )
            tree.append(cl_pill)
            nxt += 2
        else:
            rx, ry = iw * 0.33, ih * 0.33
            ring = make_shape_sp(
                nxt, "sch_orbit_ring", cx - rx, cy - ry, rx * 2, ry * 2, prst="ellipse",
                solid_hex=palette.primary, solid_alpha=0.04,
                border_hex=palette.accent if is_dark else palette.primary, border_pt=1.5, border_alpha=0.55, dash="dash",
            )
            hub = make_shape_sp(
                nxt + 1, "sch_hub_core", cx - 0.82, cy - 0.55, 1.64, 1.10, prst="hexagon",
                grad_stops=[(0, palette.primary, 1.0), (100000, palette.accent, 1.0)], shadow=True,
            )
            c_lbl = (sch.center_label if sch and sch.center_label else "核心调控机制")
            attach_text_body(
                hub, [c_lbl], font_family=font, font_pt=11.5, min_font_pt=9.5, bold=True,
                color_hex=best_text_on(palette.primary, light_hex="FFFFFF", dark_hex=palette.dark),
                align="ctr", anchor="ctr", box_in=(1.64, 1.10),
            )
            tree.extend([ring, hub])
            nxt += 2

        sat_nodes = nodes[:4]
        nw, nh = min(2.45, (iw - 0.25) * 0.42), 0.92
        corners = [
            (ix + 0.04, iy + 0.06),
            (ix + iw - nw - 0.04, iy + 0.06),
            (ix + iw - nw - 0.04, iy + ih - nh - 0.06),
            (ix + 0.04, iy + ih - nh - 0.06),
        ]
        for i, nd in enumerate(sat_nodes):
            nx, ny = corners[i % len(corners)]
            sat = make_shape_sp(
                nxt, f"sch_sat_{i}", nx, ny, nw, nh, prst="roundRect", corner_radius_in=0.10,
                solid_hex=palette.card_bg, solid_alpha=0.92 if is_dark else 0.98,
                border_hex=palette.accent if i % 2 else palette.primary, border_pt=1.15, shadow=not is_dark,
            )
            lbl = f"{nd.badge or f'{i+1:02d}'} {nd.title}".strip()
            clean_body = nd.body.replace("**", "").strip()
            if len(clean_body) > 26:
                clean_body = clean_body[:25].rstrip() + "..."
            attach_text_body(
                sat, [lbl, clean_body] if clean_body else [lbl],
                font_family=font, font_pt=10.5, min_font_pt=8.5, bold=True,
                color_hex=palette.text_main, highlight_hex=palette.accent if is_dark else palette.primary,
                align="ctr", anchor="ctr", l_ins_in=0.06, r_ins_in=0.06, t_ins_in=0.03, b_ins_in=0.03,
                box_in=(nw - 0.12, nh - 0.06),
            )
            tree.append(sat)
            nxt += 1

        # Add clockwise loop feedback arrows connecting the 4 quadrant satellite nodes
        if len(sat_nodes) == 4:
            arr_clr = palette.accent if is_dark else palette.primary
            c0x, c0y = corners[0]
            c1x, c1y = corners[1]
            c2x, c2y = corners[2]
            c3x, c3y = corners[3]
            gap_h = (c1x - (c0x + nw))
            gap_v = (c2y - (c1y + nh))
            if gap_h >= 0.30:
                # 0 -> 1 top right arrow
                s0 = make_shape_sp(nxt, "sch_loop_s0", c0x + nw + 0.05, c0y + nh * 0.5 - 0.015, gap_h - 0.18, 0.03, solid_hex=arr_clr)
                h0 = make_custom_polygon_sp(nxt + 1, "sch_loop_h0", c1x - 0.14, c0y + nh * 0.5 - 0.06, 0.11, 0.12, [(0, 0), (1000, 500), (0, 1000)], solid_hex=arr_clr)
                # 2 -> 3 bottom left arrow
                s2 = make_shape_sp(nxt + 2, "sch_loop_s2", c3x + nw + 0.13, c2y + nh * 0.5 - 0.015, gap_h - 0.18, 0.03, solid_hex=arr_clr)
                h2 = make_custom_polygon_sp(nxt + 3, "sch_loop_h2", c3x + nw + 0.03, c2y + nh * 0.5 - 0.06, 0.11, 0.12, [(1000, 0), (1000, 1000), (0, 500)], solid_hex=arr_clr)
                tree.extend([s0, h0, s2, h2])
                nxt += 4
            if gap_v >= 0.40:
                # 1 -> 2 right down arrow
                rx_a = c1x + nw * 0.5
                s1 = make_shape_sp(nxt, "sch_loop_s1", rx_a - 0.015, c1y + nh + 0.06, 0.03, gap_v - 0.20, solid_hex=arr_clr)
                h1 = make_custom_polygon_sp(nxt + 1, "sch_loop_h1", rx_a - 0.06, c2y - 0.15, 0.12, 0.11, [(0, 0), (1000, 0), (500, 1000)], solid_hex=arr_clr)
                # 3 -> 0 left up arrow
                lx_a = c0x + nw * 0.5
                s3 = make_shape_sp(nxt + 2, "sch_loop_s3", lx_a - 0.015, c0y + nh + 0.14, 0.03, gap_v - 0.20, solid_hex=arr_clr)
                h3 = make_custom_polygon_sp(nxt + 3, "sch_loop_h3", lx_a - 0.06, c0y + nh + 0.04, 0.12, 0.11, [(500, 0), (1000, 1000), (0, 1000)], solid_hex=arr_clr)
                tree.extend([s1, h1, s3, h3])
                nxt += 4
    elif kind == "layered_stack":
        items = nodes[:5]
        gap = 0.16
        lh = (ih - gap * max(0, len(items) - 1)) / len(items)
        for i, nd in enumerate(items):
            ly = iy + i * (lh + gap)
            c_step = palette.primary if i % 2 == 0 else palette.accent
            slab = make_shape_sp(
                nxt, f"sch_slab_{i}", ix + i * 0.10, ly, iw - i * 0.20, lh,
                prst="roundRect", corner_radius_in=0.08,
                grad_stops=[(0, mix_hex(palette.card_bg, c_step, 0.22), 0.90), (100000, palette.card_bg, 0.88)],
                border_hex=c_step, border_pt=1.0, angle_deg=0.0,
            )
            pill = make_shape_sp(
                nxt + 1, f"sch_slab_b_{i}", ix + i * 0.10 + 0.12, ly + (lh - 0.30) * 0.5, 0.85, 0.30,
                prst="roundRect", corner_radius_in=0.14, solid_hex=c_step,
            )
            attach_text_body(
                pill, [nd.badge or f"L{i+1}"], font_family=font, font_pt=9.5, min_font_pt=8.5, bold=True,
                color_hex=best_text_on(c_step, light_hex="FFFFFF", dark_hex=palette.dark),
                align="ctr", anchor="ctr", l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.0, b_ins_in=0.0,
            )
            txt = make_shape_sp(nxt + 2, f"sch_slab_t_{i}", ix + i * 0.10 + 1.08, ly + 0.04, iw - i * 0.20 - 1.20, lh - 0.08)
            msg = f"{nd.title} — {nd.body}" if nd.body else nd.title
            attach_text_body(
                txt, [msg], font_family=font, font_pt=11.0, min_font_pt=9.0, bold=True,
                color_hex=palette.text_main, anchor="ctr", box_in=(iw - i * 0.20 - 1.20, lh - 0.08),
            )
            tree.extend([slab, pill, txt])
            nxt += 3
    elif kind == "quadrant_matrix":
        items = nodes[:4]
        qw = (iw - 0.20) * 0.5
        qh = (ih - 0.20) * 0.5
        for i, nd in enumerate(items):
            r, c = i // 2, i % 2
            qx = ix + c * (qw + 0.20)
            qy = iy + r * (qh + 0.20)
            is_hi = (i == 0 or i == 3)
            q_clr = palette.accent if is_hi else palette.primary
            qbox = make_shape_sp(
                nxt, f"sch_q_{i}", qx, qy, qw, qh, prst="roundRect", corner_radius_in=0.10,
                solid_hex=mix_hex(palette.card_bg, q_clr, 0.16), solid_alpha=0.88,
                border_hex=q_clr, border_pt=1.0,
            )
            attach_text_body(
                qbox, [nd.title or f"象限 {i+1}", nd.body] if nd.body else [nd.title],
                font_family=font, font_pt=11.0, min_font_pt=9.0, bold=True,
                color_hex=palette.text_main, highlight_hex=palette.accent if is_dark else palette.primary,
                align="ctr", anchor="ctr", box_in=(qw, qh),
            )
            tree.append(qbox)
            nxt += 1
    else:
        items = nodes[:4]
        gap = 0.22
        bh = (ih - gap * max(0, len(items) - 1)) / len(items)
        for i, nd in enumerate(items):
            by = iy + i * (bh + gap)
            c_step = palette.primary if i % 2 == 0 else palette.accent
            box = make_shape_sp(
                nxt, f"sch_pipe_{i}", ix + 0.08, by, iw - 0.16, bh,
                prst="roundRect", corner_radius_in=0.10,
                solid_hex=mix_hex(palette.card_bg, c_step, 0.14), solid_alpha=0.88,
                border_hex=c_step, border_pt=1.1,
            )
            b_pill = make_shape_sp(
                nxt + 1, f"sch_pipe_b_{i}", ix + 0.22, by + (bh - 0.36) * 0.5, 0.56, 0.36,
                prst="roundRect", corner_radius_in=0.16, solid_hex=c_step,
            )
            attach_text_body(
                b_pill, [nd.badge or f"{i+1:02d}"], font_family=font, font_pt=10.5, min_font_pt=8.5, bold=True,
                color_hex=best_text_on(c_step, light_hex="FFFFFF", dark_hex=palette.dark),
                align="ctr", anchor="ctr", l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.0, b_ins_in=0.0,
            )
            txt = make_shape_sp(nxt + 2, f"sch_pipe_t_{i}", ix + 0.90, by + 0.06, iw - 1.16, bh - 0.12)
            lines = [nd.title] + ([nd.body] if nd.body else [])
            attach_text_body(
                txt, lines, font_family=font, font_pt=11.5, min_font_pt=9.0, bold=False,
                color_hex=palette.text_main, highlight_hex=palette.accent if is_dark else palette.primary,
                anchor="ctr", box_in=(iw - 1.16, bh - 0.12),
            )
            tree.extend([box, b_pill, txt])
            nxt += 3
            if i < len(items) - 1:
                arr = make_connector_cxn(
                    nxt, f"sch_pipe_arr_{i}", ix + iw * 0.5, by + bh + 0.01, 0.01, gap - 0.02,
                    color_hex=palette.accent if is_dark else palette.primary, width_pt=1.8, arrow_end=True,
                )
                tree.append(arr)
                nxt += 1

    return nxt


def build_evidence_split_slide(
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
    """Compile Left Evidence Cards + Right High-DPI Publication Composite Figure or 3D Architecture."""
    nxt, vp = add_takeaway_banner(tree, start_id, spec.takeaway, viewport_in, palette, brief.font_family)
    vx, vy, vw, vh = vp
    font = brief.font_family
    is_dark = palette.is_dark_stage
    hl_clr = palette.accent if is_dark else palette.primary

    left_w = vw * 0.43
    gap = 0.26
    right_w = vw - left_w - gap

    units = (spec.units or [UnitSpec(badge="01", title=spec.title, body=spec.subtitle)])[:4]
    u_gap = 0.16
    uh = (vh - u_gap * max(0, len(units) - 1)) / len(units)
    min_fitted = 99.0

    for idx, u in enumerate(units):
        uy = vy + idx * (uh + u_gap)
        c_clr = palette.accent if idx % 2 == 1 else palette.primary
        card = make_shape_sp(
            nxt, f"ev_card_{idx}", vx, uy, left_w, uh,
            prst="roundRect", corner_radius_in=0.10,
            solid_hex=palette.card_bg, solid_alpha=0.90 if is_dark else 0.98,
            border_hex=palette.card_border, border_pt=0.95,
            shadow=not is_dark, shadow_alpha=0.10,
        )
        bar = make_shape_sp(nxt + 1, f"ev_bar_{idx}", vx, uy + 0.14, 0.065, uh - 0.28, solid_hex=c_clr)
        t_sp = make_shape_sp(nxt + 2, f"ev_title_{idx}", vx + 0.18, uy + 0.14, left_w - 0.30, 0.40)
        tr = attach_text_body(
            t_sp, [f"{u.badge or f'{idx+1:02d}'}  {u.title}".strip()], font_family=font,
            font_pt=13.5, min_font_pt=10.5, bold=True,
            color_hex="FFFFFF" if is_dark else palette.primary, anchor="ctr", box_in=(left_w - 0.30, 0.40),
        )
        bh = max(0.35, uh - 0.66)
        b_sp = make_shape_sp(nxt + 3, f"ev_body_{idx}", vx + 0.18, uy + 0.52, left_w - 0.30, bh)
        body_lines = [u.body] if u.body else (u.bullets or [u.title])
        br = attach_text_body(
            b_sp, body_lines, font_family=font, font_pt=11.5, min_font_pt=9.5,
            color_hex=palette.text_muted, highlight_hex=hl_clr, anchor="ctr", box_in=(left_w - 0.30, bh),
        )
        min_fitted = min(min_fitted, tr["fitted_font_pt"], br["fitted_font_pt"])
        tree.extend([card, bar, t_sp, b_sp])
        nxt += 4

    nxt = _render_right_evidence_panel(
        tree, nxt, spec, brief, palette, (vx + left_w + gap, vy, right_w, vh), s_rels_root, new_parts,
    )
    return nxt, {"strategy": "evidence_split_hybrid", "min_font_pt": min_fitted}

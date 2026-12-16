"""High-craft multi-component bento cards, visual showcases, process flow, versus comparison, and timeline."""
from __future__ import annotations

from copy import deepcopy
import math

from lxml import etree as ET

from ..component_bank.motif_bank import instantiate_rich_motif_grid, retrieve_rich_motifs
from ..ir import OpenPPTBrief, SlideSpec, UnitSpec
from ..ooxml.package import NS
from ..ooxml.primitives import (
    attach_text_body,
    inject_picture_box,
    make_custom_polygon_sp,
    make_shape_sp,
)
from ..ooxml.typography import measure_text, preferred_display_font, substitute_cjk_or_latin_font
from ..palettes import Palette, best_text_on, mix_hex
from ..visuals.domain_artists import (
    render_3d_card_vignette,
    render_holographic_pedestal_rgba,
    render_hud_edge_flare_rgba,
    render_scientific_card_vignette,
)


def _unit_body_lines(u: UnitSpec) -> list[str]:
    lines: list[str] = []
    has_bullets = bool(u.bullets)
    if u.body and u.body.strip():
        for ln in u.body.split("\n"):
            s = ln.strip()
            if not s:
                continue
            if has_bullets and not s.startswith(("▪", "•", "- ", "– ")):
                s = f"▪ {s}"
            lines.append(s)
    for b in u.bullets or []:
        b_s = str(b).strip()
        if not b_s:
            continue
        formatted = f"▪ {b_s}" if not b_s.startswith(("▪", "•", "- ", "– ")) else b_s
        if formatted not in lines:
            lines.append(formatted)
    return lines or [u.title or "核心要点"]


def add_takeaway_banner(
    tree: ET._Element,
    nxt_id: int,
    takeaway: str,
    viewport_in: tuple[float, float, float, float],
    palette: Palette,
    font_family: str,
) -> tuple[int, tuple[float, float, float, float]]:
    """Reserve bottom 0.56 in of viewport for a high-contrast synthesis takeaway ribbon."""
    if not takeaway or not takeaway.strip():
        return nxt_id, viewport_in
    vx, vy, vw, vh = viewport_in
    ban_h = 0.48
    ban_y = vy + vh - ban_h
    is_dark = palette.is_dark_stage

    bg = make_shape_sp(
        nxt_id, "takeaway_banner_bg", vx, ban_y, vw, ban_h,
        prst="roundRect", corner_radius_in=0.10,
        grad_stops=[
            (0, mix_hex(palette.card_bg, palette.primary, 0.24 if is_dark else 0.08), 0.86 if is_dark else 0.96),
            (100000, palette.card_bg, 0.82 if is_dark else 0.94),
        ],
        border_hex=palette.accent if is_dark else palette.primary, border_pt=0.90, border_alpha=0.65,
        angle_deg=0.0,
    )
    pill = make_shape_sp(
        nxt_id + 1, "takeaway_pill", vx + 0.12, ban_y + 0.10, 1.08, 0.28,
        prst="roundRect", corner_radius_in=0.14,
        solid_hex=palette.accent if is_dark else palette.primary,
    )
    p_fg = best_text_on(palette.accent if is_dark else palette.primary, light_hex="FFFFFF", dark_hex=palette.dark)
    attach_text_body(
        pill, ["核心结论"], font_family=font_family, font_pt=9.5, min_font_pt=8.5, bold=True,
        color_hex=p_fg, align="ctr", anchor="ctr", l_ins_in=0.04, r_ins_in=0.04, t_ins_in=0.0, b_ins_in=0.0,
        box_in=(1.00, 0.28),
    )
    txt_sp = make_shape_sp(nxt_id + 2, "takeaway_txt", vx + 1.30, ban_y + 0.03, vw - 1.44, ban_h - 0.06)
    attach_text_body(
        txt_sp, [takeaway.strip()], font_family=font_family, font_pt=11.0, min_font_pt=9.5, bold=True,
        color_hex=palette.text_main, highlight_hex=palette.accent if is_dark else palette.primary,
        anchor="ctr", l_ins_in=0.02, r_ins_in=0.04, t_ins_in=0.0, b_ins_in=0.0,
        box_in=(vw - 1.44, ban_h - 0.06),
    )
    tree.extend([bg, pill, txt_sp])
    new_vp = (vx, vy, vw, round(vh - ban_h - 0.12, 3))
    return nxt_id + 3, new_vp


def _mount_card_flare(
    tree: ET._Element,
    nxt: int,
    s_rels_root: ET._Element | None,
    new_parts: dict[str, bytes] | None,
    palette: Palette,
    x: float,
    y: float,
    w: float,
    name: str,
) -> int:
    if s_rels_root is None or new_parts is None or not palette.is_dark_stage:
        return nxt
    flare = render_hud_edge_flare_rgba(palette, size=(520, 36))
    fw = min(w * 0.82, 3.80)
    inject_picture_box(
        tree, s_rels_root, new_parts, nxt, name, flare,
        x + (w - fw) * 0.5, y - 0.055, fw, 0.11,
        prst="rect", corner_radius_in=None, preserve_rgba=True, media_prefix="cflare",
    )
    return nxt + 1


def _estimate_unit_fits(u: UnitSpec, cell_w: float, cell_h: float, font_family: str) -> bool:
    resolved, _ = substitute_cjk_or_latin_font(font_family)
    lines = _unit_body_lines(u)
    plain = "\n".join(ln.replace("**", "") for ln in lines)
    inner_w = max(0.8, cell_w - 0.42)
    avail_h = max(0.5, cell_h - (1.05 if u.metric else 0.72))
    m = measure_text(plain, resolved, 10.5, inner_w, avail_h, margin_in=0.0, leading=1.22)
    return bool(m["fits"])


def split_overflowing_slides(brief: OpenPPTBrief) -> OpenPPTBrief:
    """Automatically split dense or >6-unit slides so lightweight subagents never cause crowding."""
    new_slides: list[SlideSpec] = []
    for sl in brief.slides:
        if sl.archetype == "bento_cards" and len(sl.units) > 6:
            mid = math.ceil(len(sl.units) / 2)
            for part_idx, chunk in enumerate((sl.units[:mid], sl.units[mid:]), start=1):
                new_slides.append(sl.model_copy(update={"title": f"{sl.title} ({part_idx}/2)", "units": chunk}))
        elif sl.archetype in ("process_flow", "timeline") and len(sl.units) > 5:
            mid = math.ceil(len(sl.units) / 2)
            for part_idx, chunk in enumerate((sl.units[:mid], sl.units[mid:]), start=1):
                new_slides.append(sl.model_copy(update={"title": f"{sl.title} ({part_idx}/2)", "units": chunk}))
        elif sl.archetype == "bento_cards" and 4 <= len(sl.units) <= 6:
            cols = 2 if len(sl.units) == 4 else 3
            rows = math.ceil(len(sl.units) / cols)
            cw = (12.33 - 0.24 * (cols - 1)) / cols
            ch = (4.85 - 0.22 * (rows - 1)) / rows
            if any(not _estimate_unit_fits(u, cw, ch, brief.font_family) for u in sl.units):
                mid = math.ceil(len(sl.units) / 2)
                for part_idx, chunk in enumerate((sl.units[:mid], sl.units[mid:]), start=1):
                    new_slides.append(sl.model_copy(update={"title": f"{sl.title} ({part_idx}/2)", "units": chunk}))
            else:
                new_slides.append(sl)
        else:
            new_slides.append(sl)
    return brief.model_copy(update={"slides": new_slides})


def build_bento_cards_slide(
    tree: ET._Element,
    spec: SlideSpec,
    brief: OpenPPTBrief,
    palette: Palette,
    viewport_in: tuple[float, float, float, float],
    *,
    start_id: int = 40,
    used_motif_ids: set[str] | None = None,
    s_rels_root: ET._Element | None = None,
    new_parts: dict[str, bytes] | None = None,
) -> tuple[int, dict]:
    """Compose free-combination visual Bento showcase cards with M5 3D pedestals, HUD flares, and M3 art."""
    nxt, vp = add_takeaway_banner(tree, start_id, spec.takeaway, viewport_in, palette, brief.font_family)
    units = spec.units or [UnitSpec(badge="01", title=spec.title, body=spec.subtitle or spec.title)]
    n = min(6, len(units))
    units = units[:n]
    font = brief.font_family
    metric_font = preferred_display_font(brief.mode, "metric")
    is_dark = palette.is_dark_stage
    hl_clr = palette.accent if is_dark else palette.primary
    has_media_pipe = (s_rels_root is not None and new_parts is not None)

    # Path 1: Try clean harvested multi-asset motif when cards have no custom KPI metric and concise copy
    can_try_motif = (
        has_media_pipe
        and n in (2, 4)
        and not any(u.metric for u in units)
        and all(len(_unit_body_lines(u)) <= 2 and len("".join(_unit_body_lines(u))) <= 85 for u in units)
    )
    if can_try_motif and s_rels_root is not None and new_parts is not None:
        motifs = retrieve_rich_motifs(domain=brief.mode, archetype="bento_cards", limit=2, used_ids=used_motif_ids)
        for meta, proto_xml, blobs in motifs:
            unit_dicts = [
                {
                    "badge": u.badge or f"{i + 1:02d}",
                    "title": u.title,
                    "metric": u.metric,
                    "body": "\n".join(_unit_body_lines(u)),
                }
                for i, u in enumerate(units)
            ]
            def _m3_cb(u_dict: dict, idx_m: int) -> bytes:
                if is_dark:
                    return render_3d_card_vignette(palette, u_dict.get("title", ""), u_dict.get("body", ""), idx_m)
                return render_scientific_card_vignette(palette, u_dict.get("title", ""), idx_m)

            scratch = ET.Element("{http://schemas.openxmlformats.org/presentationml/2006/main}spTree")
            cand_id, rep = instantiate_rich_motif_grid(
                scratch, s_rels_root, new_parts, deepcopy(proto_xml), blobs, unit_dicts, vp, palette,
                gap_in=0.26, font_family=font, min_font_pt=10.5, start_id=nxt, m3_visual_fn=_m3_cb,
            )
            if rep.get("fits"):
                for el in list(scratch):
                    tree.append(el)
                if used_motif_ids is not None:
                    used_motif_ids.add(meta["motif_id"])
                return cand_id, {"strategy": "rich_component_motif", "motif_id": meta["motif_id"], **rep}

    # Path 2: Free Multi-Component Solver (3D Glass Pedestals / Academic Multi-Panel Visual Cards)
    vx, vy, vw, vh = vp
    cols = n if n <= 3 else (2 if n == 4 else 3)
    rows = math.ceil(n / cols)
    gap_x = 0.28 if cols <= 3 else 0.22
    gap_y = 0.24
    cw = (vw - gap_x * max(0, cols - 1)) / cols
    ch = (vh - gap_y * max(0, rows - 1)) / rows

    min_fitted = 99.0
    is_tall_visual_showcase = (has_media_pipe and rows == 1 and ch >= 3.60)
    use_pedestal_pod = (has_media_pipe and is_dark and rows <= 2 and cols == 2 and any(u.metric for u in units))
    use_sci_vignette_pod = (has_media_pipe and not is_dark and rows <= 2 and cols == 2 and ch >= 2.15)

    for idx, u in enumerate(units):
        r_i, c_i = idx // cols, idx % cols
        x = vx + c_i * (cw + gap_x)
        y = vy + r_i * (ch + gap_y)
        is_alt = (idx % 2 == 1)
        accent_c = palette.accent if is_alt else palette.primary

        # 1. Translucent Glass HUD Card (dark mode) OR Shaded Academic Frame (scientific)
        card = make_shape_sp(
            nxt, f"bento_card_{idx}", x, y, cw, ch,
            prst="roundRect", corner_radius_in=0.14,
            grad_stops=[
                (0, palette.card_bg, 0.90 if is_dark else 0.98),
                (100000, mix_hex(palette.card_bg, palette.stage_bg_alt, 0.65), 0.86 if is_dark else 0.96),
            ],
            border_hex=palette.accent if (is_dark and idx == 0) else palette.card_border,
            border_pt=1.15 if is_dark else 0.95,
            border_alpha=0.80 if is_dark else 0.95,
            shadow=not is_dark, shadow_alpha=0.14,
            glow_hex=palette.accent if (is_dark and idx == 0) else None, glow_rad_pt=5.5, glow_alpha=0.25,
            angle_deg=135.0,
        )
        tree.append(card)
        nxt += 1

        # Top header tint strip (scientific) OR specular optical flare (3D flagship)
        if not is_dark:
            hdr_band = make_shape_sp(
                nxt, f"bento_sci_hdr_{idx}", x, y, cw, 0.56,
                prst="round2SameRect", corner_radius_in=0.14,
                solid_hex=mix_hex("FFFFFF", palette.primary, 0.09 if idx % 2 == 0 else 0.06),
                border_hex=palette.card_border, border_pt=0.65,
            )
            tree.append(hdr_band)
            nxt += 1
        top_bar = make_shape_sp(
            nxt, f"bento_top_{idx}", x + 0.16, y, cw - 0.32, 0.05,
            prst="roundRect", corner_radius_in=0.025,
            grad_stops=[(0, accent_c, 1.0), (100000, palette.accent if is_dark else mix_hex(palette.primary, palette.accent, 0.5), 0.95)],
            angle_deg=0.0,
        )
        tree.append(top_bar)
        nxt += 1
        nxt = _mount_card_flare(tree, nxt, s_rels_root, new_parts, palette, x, y, cw, f"bento_flare_{idx}")

        # Badge & Tag Header
        badge_txt = (u.badge or f"{idx + 1:02d}")[:5]
        bw = min(0.86, max(0.54, len(badge_txt) * 0.15 + 0.24))
        badge_top = mix_hex(accent_c, palette.primary, 0.55) if not is_dark else accent_c
        badge_bot = palette.primary if not is_dark else mix_hex(accent_c, palette.primary, 0.40)
        badge_sp = make_custom_polygon_sp(
            nxt, f"bento_badge_{idx}", x + 0.18, y + 0.14, bw, 0.34,
            [(0, 0), (880, 0), (1000, 260), (1000, 1000), (120, 1000), (0, 740)],
            grad_stops=[(0, badge_top, 1.0), (100000, badge_bot, 1.0)], angle_deg=135.0,
        )
        b_fg = best_text_on(mix_hex(badge_top, badge_bot, 0.5), light_hex="FFFFFF", dark_hex=palette.dark)
        attach_text_body(
            badge_sp, [badge_txt], font_family=metric_font, font_pt=11.0, min_font_pt=9.5, bold=True,
            color_hex=b_fg, align="ctr", anchor="ctr", l_ins_in=0.03, r_ins_in=0.03, t_ins_in=0.0, b_ins_in=0.0,
            box_in=(bw, 0.34),
        )
        tree.append(badge_sp)
        nxt += 1

        tw_tag = 0.0
        if u.tag:
            tw_tag = min(cw - bw - 0.55, max(0.92, len(u.tag) * 0.13 + 0.26))
            tag_sp = make_shape_sp(
                nxt, f"bento_tag_{idx}", x + cw - tw_tag - 0.18, y + 0.16, tw_tag, 0.30,
                prst="roundRect", corner_radius_in=0.14,
                solid_hex=mix_hex(palette.card_bg, accent_c, 0.18),
                border_hex=accent_c, border_pt=0.75, border_alpha=0.55,
            )
            attach_text_body(
                tag_sp, [u.tag[:12]], font_family=font, font_pt=9.0, min_font_pt=8.0, bold=True,
                color_hex=palette.accent if is_dark else palette.primary, align="ctr", anchor="ctr",
                l_ins_in=0.04, r_ins_in=0.04, t_ins_in=0.0, b_ins_in=0.0, box_in=(tw_tag - 0.08, 0.30),
            )
            tree.append(tag_sp)
            nxt += 1

        tx_x = x + 0.18 + bw + 0.12
        tx_w = cw - (tx_x - x) - (0.20 if not u.tag else tw_tag + 0.32)
        if tx_w >= 1.50 and len(u.title) <= 15:
            t_sp = make_shape_sp(nxt, f"bento_title_{idx}", tx_x, y + 0.11, tx_w, 0.40)
            tr = attach_text_body(
                t_sp, [u.title or f"模块 {idx+1}"], font_family=font, font_pt=14.5, min_font_pt=11.0, bold=True,
                color_hex="FFFFFF" if is_dark else palette.primary, anchor="ctr",
                l_ins_in=0.0, r_ins_in=0.02, t_ins_in=0.0, b_ins_in=0.0, box_in=(tx_w, 0.40),
            )
            content_y = y + 0.62
        else:
            t_sp = make_shape_sp(nxt, f"bento_title_{idx}", x + 0.18, y + 0.56, cw - 0.36, 0.42)
            tr = attach_text_body(
                t_sp, [u.title or f"模块 {idx+1}"], font_family=font, font_pt=14.5, min_font_pt=11.0, bold=True,
                color_hex="FFFFFF" if is_dark else palette.primary, anchor="ctr",
                l_ins_in=0.0, r_ins_in=0.02, t_ins_in=0.0, b_ins_in=0.0, box_in=(cw - 0.36, 0.42),
            )
            content_y = y + 1.02
        min_fitted = min(min_fitted, tr["fitted_font_pt"])
        tree.append(t_sp)
        nxt += 1

        # === Free Multi-Component Composition Patterns ===
        if use_pedestal_pod and u.metric and s_rels_root is not None and new_parts is not None:
            # 2x2 3D Glass Card + Right Inset Glass Sub-Pod holding Metric & 3D Holographic Pedestal
            pod_w = min(2.15, cw * 0.37)
            body_w = cw - pod_w - 0.44
            div = make_shape_sp(
                nxt, f"bento_div_{idx}", x + 0.18, content_y, body_w, 0.018,
                grad_stops=[(0, accent_c, 0.80), (100000, palette.card_border, 0.15)], angle_deg=0.0,
            )
            b_sp = make_shape_sp(nxt + 1, f"bento_body_{idx}", x + 0.18, content_y + 0.08, body_w, max(0.55, (y + ch) - content_y - 0.22))
            br = attach_text_body(
                b_sp, _unit_body_lines(u), font_family=font, font_pt=11.5, min_font_pt=9.5,
                color_hex=palette.text_muted, highlight_hex=hl_clr, anchor="ctr",
                l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.02, b_ins_in=0.02,
                box_in=(body_w, max(0.55, (y + ch) - content_y - 0.22)), space_after_pt=5.0,
            )
            min_fitted = min(min_fitted, br["fitted_font_pt"])
            tree.extend([div, b_sp])
            nxt += 2

            px = x + cw - pod_w - 0.14
            py_pod = content_y + 0.02
            ph_pod = max(1.15, (y + ch) - py_pod - 0.14)
            sub_pod = make_shape_sp(
                nxt, f"bento_subpod_{idx}", px, py_pod, pod_w, ph_pod,
                prst="roundRect", corner_radius_in=0.10,
                solid_hex=mix_hex(palette.dark, palette.primary, 0.30), solid_alpha=0.58,
                border_hex=accent_c, border_pt=0.75, border_alpha=0.40,
            )
            tree.append(sub_pod)
            nxt += 1

            ped_w = pod_w - 0.18
            ped_h = min(0.86, ph_pod * 0.48)
            ped_y = py_pod + ph_pod - ped_h - 0.08
            ped_png = render_holographic_pedestal_rgba(palette, size=(520, 240), tiers=3)
            inject_picture_box(
                tree, s_rels_root, new_parts, nxt, f"bento_ped_{idx}", ped_png,
                px + (pod_w - ped_w) * 0.5, ped_y, ped_w, ped_h,
                prst="rect", corner_radius_in=None, preserve_rgba=True, media_prefix="ped",
            )
            nxt += 1
            m_h = max(0.46, ped_y - py_pod - 0.04)
            m_sp = make_shape_sp(nxt, f"bento_metric_{idx}", px + 0.04, py_pod + 0.06, pod_w - 0.08, m_h)
            attach_text_body(
                m_sp, [u.metric], font_family=metric_font, font_pt=24.0, min_font_pt=14.0, bold=True,
                color_hex=palette.highlight,
                grad_text_stops=[(0, "FFFFFF", 1.0), (55000, palette.accent, 1.0), (100000, palette.highlight, 1.0)],
                text_shadow=True, align="ctr", anchor="ctr", l_ins_in=0.02, r_ins_in=0.02,
                box_in=(pod_w - 0.12, m_h),
            )
            tree.append(m_sp)
            nxt += 1
        elif use_sci_vignette_pod and s_rels_root is not None and new_parts is not None:
            # 2x2 Scientific Card: KPI + Bullets left, crisp micro scientific figure bottom-right
            if u.metric:
                m_sp = make_shape_sp(nxt, f"bento_metric_{idx}", x + 0.18, content_y, cw - 0.36, 0.46)
                attach_text_body(
                    m_sp, [u.metric], font_family=metric_font, font_pt=22.0, min_font_pt=15.0, bold=True,
                    color_hex=palette.primary, anchor="ctr", l_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0, box_in=(cw - 0.36, 0.46),
                )
                tree.append(m_sp)
                nxt += 1
                content_y += 0.48
            vig_w = min(1.65, cw * 0.31)
            vig_h = min(1.02, max(0.75, (y + ch) - content_y - 0.18))
            body_w = cw - vig_w - 0.46
            b_sp = make_shape_sp(nxt, f"bento_body_{idx}", x + 0.18, content_y + 0.04, body_w, max(0.50, (y + ch) - content_y - 0.14))
            br = attach_text_body(
                b_sp, _unit_body_lines(u), font_family=font, font_pt=11.0, min_font_pt=9.5,
                color_hex=palette.text_muted, highlight_hex=hl_clr, anchor="t",
                l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.02, b_ins_in=0.02,
                box_in=(body_w, max(0.50, (y + ch) - content_y - 0.14)), space_after_pt=4.0,
            )
            min_fitted = min(min_fitted, br["fitted_font_pt"])
            tree.append(b_sp)
            nxt += 1
            vig = render_scientific_card_vignette(palette, u.title, idx, size=(520, 320))
            inject_picture_box(
                tree, s_rels_root, new_parts, nxt, f"bento_scivig_{idx}", vig,
                x + cw - vig_w - 0.16, y + ch - vig_h - 0.12, vig_w, vig_h,
                prst="roundRect", corner_radius_in=0.08, border_hex=palette.card_border, border_pt=0.75,
                media_prefix="scivig",
            )
            nxt += 1
        elif is_tall_visual_showcase and s_rels_root is not None and new_parts is not None:
            # 3-Column Showcase Card with top KPI + bullets + bottom clipped M3 domain illustration!
            if u.metric:
                m_sp = make_shape_sp(nxt, f"bento_metric_{idx}", x + 0.18, content_y, cw - 0.36, 0.54)
                attach_text_body(
                    m_sp, [u.metric], font_family=metric_font, font_pt=26.0, min_font_pt=17.0, bold=True,
                    color_hex=palette.accent if is_dark else palette.primary,
                    grad_text_stops=[(0, "FFFFFF", 1.0), (55000, palette.accent, 1.0), (100000, palette.highlight, 1.0)] if is_dark else None,
                    text_shadow=is_dark, anchor="ctr", l_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0, box_in=(cw - 0.36, 0.54),
                )
                tree.append(m_sp)
                nxt += 1
                content_y += 0.56
            div = make_shape_sp(
                nxt, f"bento_div_{idx}", x + 0.18, content_y, cw - 0.36, 0.018,
                grad_stops=[(0, accent_c, 0.80), (100000, palette.card_border, 0.15)], angle_deg=0.0,
            )
            tree.append(div)
            nxt += 1

            vig_h = min(1.94, max(1.30, ch * 0.41))
            vig_y = y + ch - vig_h - 0.14
            body_y = content_y + 0.08
            body_h = max(0.65, vig_y - body_y - 0.08)
            b_sp = make_shape_sp(nxt, f"bento_body_{idx}", x + 0.15, body_y, cw - 0.30, body_h)
            br = attach_text_body(
                b_sp, _unit_body_lines(u), font_family=font, font_pt=11.0, min_font_pt=9.5,
                color_hex=palette.text_muted, highlight_hex=hl_clr, anchor="ctr",
                l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.02, b_ins_in=0.02,
                box_in=(cw - 0.30, body_h), space_after_pt=5.5,
            )
            min_fitted = min(min_fitted, br["fitted_font_pt"])
            tree.append(b_sp)
            nxt += 1

            vig_bytes = (
                render_3d_card_vignette(palette, u.title, " ".join(_unit_body_lines(u)), idx, size=(720, 380))
                if is_dark
                else render_scientific_card_vignette(palette, u.title, idx, size=(720, 380))
            )
            inject_picture_box(
                tree, s_rels_root, new_parts, nxt, f"bento_vig_{idx}", vig_bytes,
                x + 0.18, vig_y, cw - 0.36, vig_h,
                prst="roundRect", corner_radius_in=0.10,
                border_hex=palette.accent if is_dark else palette.card_border, border_pt=0.85, border_alpha=0.75,
                media_prefix="cvig",
            )
            nxt += 1
        else:
            if u.metric:
                m_sp = make_shape_sp(nxt, f"bento_metric_{idx}", x + 0.18, content_y, cw - 0.36, 0.50)
                attach_text_body(
                    m_sp, [u.metric], font_family=metric_font, font_pt=24.0, min_font_pt=16.0, bold=True,
                    color_hex=palette.accent if is_dark else palette.primary,
                    grad_text_stops=[(0, "FFFFFF", 1.0), (100000, palette.accent, 1.0)] if is_dark else None,
                    anchor="ctr", l_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0, box_in=(cw - 0.36, 0.50),
                )
                tree.append(m_sp)
                nxt += 1
                content_y += 0.52
            div = make_shape_sp(
                nxt, f"bento_div_{idx}", x + 0.18, content_y, cw - 0.36, 0.018,
                grad_stops=[(0, accent_c, 0.75), (100000, palette.card_border, 0.15)], angle_deg=0.0,
            )
            body_y = content_y + 0.08
            body_h = max(0.45, (y + ch) - body_y - 0.12)
            b_sp = make_shape_sp(nxt + 1, f"bento_body_{idx}", x + 0.18, body_y, cw - 0.36, body_h)
            br = attach_text_body(
                b_sp, _unit_body_lines(u), font_family=font, font_pt=11.5, min_font_pt=9.5,
                color_hex=palette.text_muted, highlight_hex=hl_clr, anchor="t",
                l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.02, b_ins_in=0.02,
                box_in=(cw - 0.36, body_h), space_after_pt=4.5,
            )
            min_fitted = min(min_fitted, br["fitted_font_pt"])
            tree.extend([div, b_sp])
            nxt += 2

    return nxt, {"strategy": "multi_component_bento", "cards": n, "min_font_pt": min_fitted}


def build_process_flow_slide(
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
    """Render interlocking chevron progression rail + glass/visual detail cards."""
    nxt, vp = add_takeaway_banner(tree, start_id, spec.takeaway, viewport_in, palette, brief.font_family)
    units = (spec.units or [UnitSpec(badge="STEP 01", title=spec.title, body=spec.subtitle)])[:5]
    n = len(units)
    vx, vy, vw, vh = vp
    font = brief.font_family
    metric_font = preferred_display_font(brief.mode, "metric")
    is_dark = palette.is_dark_stage
    hl_clr = palette.accent if is_dark else palette.primary

    chev_h = 0.62
    chev_y = vy + 0.04
    card_y = chev_y + chev_h + 0.22
    card_h = max(2.2, (vy + vh) - card_y)
    gap = 0.16
    cw = (vw - gap * max(0, n - 1)) / n

    rail = make_shape_sp(
        nxt, "flow_rail_spine", vx + cw * 0.25, chev_y + chev_h * 0.5 - 0.03, vw - cw * 0.5, 0.06,
        solid_hex=palette.primary, solid_alpha=0.28,
    )
    tree.append(rail)
    nxt += 1

    min_fitted = 99.0
    use_vig = (s_rels_root is not None and new_parts is not None and n <= 4 and card_h >= 2.85)
    for idx, u in enumerate(units):
        x = vx + idx * (cw + gap)
        chev_pts = [(0, 0), (880, 0), (1000, 500), (880, 1000), (0, 1000), (120, 500)] if idx > 0 else [(0, 0), (880, 0), (1000, 500), (880, 1000), (0, 1000)]
        if is_dark:
            step_clr = palette.primary if idx % 2 == 0 else palette.accent
            end_clr = mix_hex(step_clr, palette.accent if idx % 2 == 0 else palette.highlight, 0.35)
        else:
            step_clr = palette.primary if idx % 2 == 0 else mix_hex(palette.primary, palette.accent, 0.58)
            end_clr = mix_hex(palette.primary, palette.accent, 0.28) if idx % 2 == 0 else palette.primary
        chev = make_custom_polygon_sp(
            nxt, f"flow_chev_{idx}", x, chev_y, cw, chev_h, chev_pts,
            grad_stops=[(0, step_clr, 1.0), (100000, end_clr, 1.0)],
            angle_deg=0.0, shadow=not is_dark,
        )
        c_fg = best_text_on(mix_hex(step_clr, end_clr, 0.5), light_hex="FFFFFF", dark_hex=palette.dark)
        lbl = f"{u.badge or f'STEP {idx + 1:02d}'}"
        attach_text_body(
            chev, [lbl], font_family=metric_font, font_pt=12.0, min_font_pt=9.5, bold=True,
            color_hex=c_fg, align="ctr", anchor="ctr", l_ins_in=0.14, r_ins_in=0.14, t_ins_in=0.0, b_ins_in=0.0,
            box_in=(cw - 0.28, chev_h),
        )
        nxt += 1
        tree.append(chev)

        card = make_shape_sp(
            nxt, f"flow_card_{idx}", x, card_y, cw, card_h,
            prst="roundRect", corner_radius_in=0.12,
            solid_hex=palette.card_bg, solid_alpha=0.90 if is_dark else 0.98,
            border_hex=palette.accent if (is_dark and idx % 2 == 1) else palette.card_border, border_pt=0.95,
            shadow=not is_dark, shadow_alpha=0.12,
        )
        top_strip = make_shape_sp(
            nxt + 1, f"flow_top_{idx}", x + 0.14, card_y, cw - 0.28, 0.045, solid_hex=step_clr,
        )
        t_sp = make_shape_sp(nxt + 2, f"flow_title_{idx}", x + 0.14, card_y + 0.14, cw - 0.28, 0.44)
        tr = attach_text_body(
            t_sp, [u.title or f"阶段 {idx + 1}"], font_family=font, font_pt=14.0, min_font_pt=11.0, bold=True,
            color_hex="FFFFFF" if is_dark else palette.primary, anchor="ctr",
            l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.0, b_ins_in=0.0, box_in=(cw - 0.28, 0.44),
        )
        min_fitted = min(min_fitted, tr["fitted_font_pt"])
        div = make_shape_sp(
            nxt + 3, f"flow_div_{idx}", x + 0.16, card_y + 0.62, cw - 0.32, 0.015,
            solid_hex=palette.card_border, solid_alpha=0.6,
        )
        tree.extend([card, top_strip, t_sp, div])
        nxt += 4
        nxt = _mount_card_flare(tree, nxt, s_rels_root, new_parts, palette, x, card_y, cw, f"flow_flare_{idx}")

        vig_h = min(1.58, card_h * 0.40) if use_vig else 0.0
        body_h = max(0.70, card_h - 0.84 - (vig_h + 0.14 if use_vig else 0.0))
        b_sp = make_shape_sp(nxt, f"flow_body_{idx}", x + 0.14, card_y + 0.70, cw - 0.28, body_h)
        br = attach_text_body(
            b_sp, _unit_body_lines(u), font_family=font, font_pt=11.0, min_font_pt=9.5,
            color_hex=palette.text_muted, highlight_hex=hl_clr, anchor="ctr",
            l_ins_in=0.02, r_ins_in=0.02, t_ins_in=0.02, b_ins_in=0.02,
            box_in=(cw - 0.28, body_h), space_after_pt=5.0,
        )
        min_fitted = min(min_fitted, br["fitted_font_pt"])
        tree.append(b_sp)
        nxt += 1

        if use_vig and s_rels_root is not None and new_parts is not None:
            vig = (
                render_3d_card_vignette(palette, u.title, " ".join(_unit_body_lines(u)), idx, size=(600, 320))
                if is_dark
                else render_scientific_card_vignette(palette, u.title, idx, size=(600, 320))
            )
            inject_picture_box(
                tree, s_rels_root, new_parts, nxt, f"flow_vig_{idx}", vig,
                x + 0.16, card_y + card_h - vig_h - 0.12, cw - 0.32, vig_h,
                prst="roundRect", corner_radius_in=0.08,
                border_hex=palette.accent if is_dark else palette.card_border, border_pt=0.75,
                media_prefix="flwv",
            )
            nxt += 1

    return nxt, {"strategy": "process_flow", "steps": n, "min_font_pt": min_fitted}


def build_versus_comparison_slide(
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
    """Side-by-side glass/academic contrast confrontation panels with VS emblem & specular flares."""
    nxt, vp = add_takeaway_banner(tree, start_id, spec.takeaway, viewport_in, palette, brief.font_family)
    vx, vy, vw, vh = vp
    font = brief.font_family
    metric_font = preferred_display_font(brief.mode, "metric")
    is_dark = palette.is_dark_stage

    if spec.versus:
        left_side = spec.versus.left
        right_side = spec.versus.right
    else:
        u0 = spec.units[0] if len(spec.units) >= 1 else UnitSpec(title="传统既有方案", bullets=["受限维度待补充"])
        u1 = spec.units[1] if len(spec.units) >= 2 else UnitSpec(title="本方案核心架构", bullets=["关键突破待补充"])
        from ..ir import VersusSideSpec
        left_side = VersusSideSpec(heading=u0.title, tag=u0.badge or "传统瓶颈", points=_unit_body_lines(u0), is_recommended=False)
        right_side = VersusSideSpec(heading=u1.title, tag=u1.badge or "创新方案", points=_unit_body_lines(u1), is_recommended=True)

    panel_gap = 0.70
    pw = (vw - panel_gap) * 0.5
    sides = [(vx, left_side, False), (vx + pw + panel_gap, right_side, True)]

    min_fitted = 99.0
    for idx, (px, side, default_rec) in enumerate(sides):
        rec = side.is_recommended or (default_rec and not sides[0][1].is_recommended)
        top_clr = palette.accent if (rec and is_dark) else (palette.primary if rec else palette.text_muted)
        card = make_shape_sp(
            nxt, f"vs_panel_{idx}", px, vy, pw, vh,
            prst="roundRect", corner_radius_in=0.14,
            solid_hex=palette.card_bg, solid_alpha=0.84 if is_dark else 0.98,
            border_hex=top_clr if rec else palette.card_border, border_pt=1.5 if rec else 0.95,
            shadow=not is_dark, glow_hex=palette.accent if (rec and is_dark) else None, glow_rad_pt=7.0, glow_alpha=0.30,
        )
        hdr = make_shape_sp(
            nxt + 1, f"vs_hdr_{idx}", px, vy, pw, 0.72,
            prst="round2SameRect", corner_radius_in=0.14,
            grad_stops=[(0, top_clr, 1.0), (100000, mix_hex(top_clr, palette.primary, 0.5), 0.96)], angle_deg=0.0,
        )
        h_fg = best_text_on(top_clr, light_hex="FFFFFF", dark_hex=palette.dark)
        hdr_txt = f"{side.tag}  |  {side.heading}" if side.tag else side.heading
        attach_text_body(
            hdr, [hdr_txt], font_family=font, font_pt=15.0, min_font_pt=11.0, bold=True,
            color_hex=h_fg, align="l", anchor="ctr", l_ins_in=0.22, r_ins_in=0.20, t_ins_in=0.0, b_ins_in=0.0,
            box_in=(pw - 0.42, 0.72),
        )
        tree.extend([card, hdr])
        nxt += 2
        if rec:
            nxt = _mount_card_flare(tree, nxt, s_rels_root, new_parts, palette, px, vy, pw, "vs_rec_flare")

        pts = side.points[:5] or ["核心对比要点"]
        pt_gap = 0.14
        avail_h = vh - 0.96
        row_h = (avail_h - pt_gap * max(0, len(pts) - 1)) / len(pts)
        for pi, pt in enumerate(pts):
            ry = vy + 0.86 + pi * (row_h + pt_gap)
            row_bg = make_shape_sp(
                nxt, f"vs_row_{idx}_{pi}", px + 0.18, ry, pw - 0.36, row_h,
                prst="roundRect", corner_radius_in=0.08,
                solid_hex=mix_hex(palette.card_bg, top_clr, 0.12 if rec else 0.06), solid_alpha=0.90,
                border_hex=top_clr if rec else palette.card_border, border_pt=0.65, border_alpha=0.45,
            )
            dot = make_shape_sp(
                nxt + 1, f"vs_dot_{idx}_{pi}", px + 0.30, ry + (row_h - 0.24) * 0.5, 0.24, 0.24,
                prst="ellipse", solid_hex=top_clr,
            )
            attach_text_body(
                dot, ["✓" if rec else "×"], font_family=font, font_pt=10.0, min_font_pt=8.5, bold=True,
                color_hex=h_fg, align="ctr", anchor="ctr", l_ins_in=0.0, r_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0,
            )
            p_sp = make_shape_sp(nxt + 2, f"vs_pt_{idx}_{pi}", px + 0.62, ry + 0.04, pw - 0.90, max(0.35, row_h - 0.08))
            pr = attach_text_body(
                p_sp, [pt], font_family=font, font_pt=12.0, min_font_pt=9.5,
                color_hex=palette.text_main, highlight_hex=palette.accent if is_dark else palette.primary,
                anchor="ctr", l_ins_in=0.02, r_ins_in=0.04, box_in=(pw - 0.90, max(0.35, row_h - 0.08)),
            )
            min_fitted = min(min_fitted, pr["fitted_font_pt"])
            tree.extend([row_bg, dot, p_sp])
            nxt += 3

    vs_cx = vx + pw + panel_gap * 0.5
    vs_cy = vy + vh * 0.5
    vs_hex = make_shape_sp(
        nxt, "vs_center_hex", vs_cx - 0.34, vs_cy - 0.34, 0.68, 0.68, prst="hexagon",
        grad_stops=[(0, palette.primary, 1.0), (100000, palette.accent, 1.0)],
        border_hex=palette.light, border_pt=1.5, shadow=True,
        glow_hex=palette.accent if is_dark else None, glow_rad_pt=8.0, glow_alpha=0.50,
    )
    attach_text_body(
        vs_hex, ["VS"], font_family=metric_font, font_pt=15.0, min_font_pt=11.0, bold=True,
        color_hex=best_text_on(mix_hex(palette.primary, palette.accent, 0.5), light_hex="FFFFFF", dark_hex=palette.dark),
        align="ctr", anchor="ctr", l_ins_in=0.0, r_ins_in=0.0, t_ins_in=0.0, b_ins_in=0.0,
    )
    tree.append(vs_hex)
    nxt += 1
    return nxt, {"strategy": "versus_comparison", "min_font_pt": min_fitted}


def build_timeline_slide(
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
    """Render horizontal progression timeline with 3D holographic milestone pedestals & glass cards."""
    nxt, vp = add_takeaway_banner(tree, start_id, spec.takeaway, viewport_in, palette, brief.font_family)
    units = (spec.units or [UnitSpec(badge="Year 1", title=spec.title, body=spec.subtitle)])[:5]
    n = len(units)
    vx, vy, vw, vh = vp
    font = brief.font_family
    metric_font = preferred_display_font(brief.mode, "metric")
    is_dark = palette.is_dark_stage
    hl_clr = palette.accent if is_dark else palette.primary

    spine_y = vy + 0.96
    spine = make_shape_sp(
        nxt, "tl_spine", vx + 0.25, spine_y, vw - 0.50, 0.08,
        prst="roundRect", corner_radius_in=0.04,
        grad_stops=[(0, palette.primary, 1.0), (100000, palette.accent, 1.0)], angle_deg=0.0,
    )
    tree.append(spine)
    nxt += 1

    gap = 0.24
    cw = (vw - gap * max(0, n - 1)) / n
    card_y = spine_y + 0.44
    card_h = max(2.1, (vy + vh) - card_y)
    min_fitted = 99.0
    use_tl_vig = (s_rels_root is not None and new_parts is not None and n <= 5 and card_h >= 2.60)

    for idx, u in enumerate(units):
        x = vx + idx * (cw + gap)
        cx = x + cw * 0.5
        node_clr = (palette.accent if is_dark else mix_hex(palette.primary, palette.accent, 0.55)) if idx % 2 == 1 else palette.primary
        end_clr = mix_hex(node_clr, palette.highlight, 0.30) if is_dark else palette.primary

        period_txt = (u.badge or f"阶段 {idx + 1}")[:12]
        pw = min(cw - 0.16, max(1.18, len(period_txt) * 0.16 + 0.38))
        p_pill = make_shape_sp(
            nxt, f"tl_period_{idx}", cx - pw * 0.5, vy + 0.14, pw, 0.42,
            prst="roundRect", corner_radius_in=0.18,
            grad_stops=[(0, node_clr, 1.0), (100000, end_clr, 1.0)], shadow=not is_dark,
        )
        attach_text_body(
            p_pill, [period_txt], font_family=metric_font, font_pt=12.0, min_font_pt=9.5, bold=True,
            color_hex=best_text_on(mix_hex(node_clr, end_clr, 0.5), light_hex="FFFFFF", dark_hex=palette.dark),
            align="ctr", anchor="ctr", l_ins_in=0.04, r_ins_in=0.04, t_ins_in=0.0, b_ins_in=0.0, box_in=(pw - 0.08, 0.42),
        )
        stem = make_shape_sp(nxt + 1, f"tl_stem_{idx}", cx - 0.015, vy + 0.56, 0.03, (card_y - vy - 0.56), solid_hex=node_clr)
        dia = make_shape_sp(
            nxt + 2, f"tl_node_{idx}", cx - 0.16, spine_y - 0.12, 0.32, 0.32, prst="diamond",
            solid_hex=palette.card_bg, border_hex=node_clr, border_pt=2.5,
            glow_hex=palette.accent if is_dark else None, glow_rad_pt=6.0, glow_alpha=0.5,
        )
        card = make_shape_sp(
            nxt + 3, f"tl_card_{idx}", x, card_y, cw, card_h,
            prst="roundRect", corner_radius_in=0.12,
            solid_hex=palette.card_bg, solid_alpha=0.90 if is_dark else 0.98,
            border_hex=palette.card_border, border_pt=0.95, shadow=not is_dark,
        )
        top_line = make_shape_sp(nxt + 4, f"tl_top_{idx}", x + 0.14, card_y, cw - 0.28, 0.05, solid_hex=node_clr)
        t_sp = make_shape_sp(nxt + 5, f"tl_title_{idx}", x + 0.14, card_y + 0.14, cw - 0.28, 0.44)
        tr = attach_text_body(
            t_sp, [u.title or f"里程碑 {idx + 1}"], font_family=font, font_pt=14.0, min_font_pt=11.0, bold=True,
            color_hex="FFFFFF" if is_dark else palette.primary, align="ctr", anchor="ctr",
            l_ins_in=0.02, r_ins_in=0.02, box_in=(cw - 0.28, 0.44),
        )
        vig_h = min(1.28, card_h * 0.36) if use_tl_vig else 0.0
        vig_y = card_y + card_h - vig_h - 0.12
        body_h = max(0.65, (vig_y - 0.08 if use_tl_vig else card_y + card_h - 0.12) - (card_y + 0.64))
        b_sp = make_shape_sp(nxt + 6, f"tl_body_{idx}", x + 0.14, card_y + 0.64, cw - 0.28, body_h)
        br = attach_text_body(
            b_sp, _unit_body_lines(u), font_family=font, font_pt=11.0, min_font_pt=9.5,
            color_hex=palette.text_muted, highlight_hex=hl_clr, anchor="ctr",
            l_ins_in=0.02, r_ins_in=0.02, box_in=(cw - 0.28, body_h), space_after_pt=4.5,
        )
        min_fitted = min(min_fitted, tr["fitted_font_pt"], br["fitted_font_pt"])
        tree.extend([p_pill, stem, dia, card, top_line, t_sp, b_sp])
        nxt += 7
        nxt = _mount_card_flare(tree, nxt, s_rels_root, new_parts, palette, x, card_y, cw, f"tl_flare_{idx}")

        if use_tl_vig and s_rels_root is not None and new_parts is not None:
            vig = (
                render_3d_card_vignette(palette, u.title, " ".join(_unit_body_lines(u)), idx, size=(600, 320))
                if is_dark
                else render_scientific_card_vignette(palette, u.title, idx, size=(600, 320))
            )
            inject_picture_box(
                tree, s_rels_root, new_parts, nxt, f"tl_vig_{idx}", vig,
                x + 0.16, vig_y, cw - 0.32, vig_h,
                prst="roundRect", corner_radius_in=0.08,
                border_hex=palette.accent if is_dark else palette.card_border, border_pt=0.75,
                media_prefix="tlvig",
            )
            nxt += 1

    return nxt, {"strategy": "timeline", "phases": n, "min_font_pt": min_fitted}

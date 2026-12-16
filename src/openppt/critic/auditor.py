"""Post-build OOXML, typography, leak, image-aware contrast, and craft-density critic with surgical repair."""
from __future__ import annotations

from copy import deepcopy
import io
import re
from typing import Any

from lxml import etree as ET
from PIL import Image

from ..ooxml.motif_reflow import read_box_emu
from ..ooxml.package import EMU, NS, P, Package, R, local, xml_bytes
from ..ooxml.typography import measure_text
from ..palettes import (
    Palette,
    apply_color_transforms,
    best_text_on,
    clamp_hex,
    composite_over_hex,
    ensure_distinct_chart_series,
    harmonious_text_color_on,
    hex_to_oklch,
    oklab_distance,
    relative_luminance,
    wcag_contrast,
)
from ..ooxml.color_world import (
    _extract_shape_fill_info,
    _extract_theme_colors,
    _iter_tree_world,
    _resolve_color_el,
)

_MEDIA_SEMANTICS_FN: Any = None


def _analyze_media_semantics(blob: bytes) -> dict[str, Any]:
    """Resolve media semantic classifier lazily after module init to avoid rewriter/critic import cycles."""
    global _MEDIA_SEMANTICS_FN
    if _MEDIA_SEMANTICS_FN is None:
        from ..rewriter.slot_contract import _analyze_media_semantics as _impl

        _MEDIA_SEMANTICS_FN = _impl
    return _MEDIA_SEMANTICS_FN(blob)

C_NS = NS.get("c", "http://schemas.openxmlformats.org/drawingml/2006/chart")

FORBIDDEN_LEAKS = (
    "点击添加",
    "单击此处",
    "请输入",
    "这里输入",
    "更换文字",
    "添加小标题",
    "文字是您思想的提炼",
    "半刻不晚",
    "寻创设计",
    "慧灵办公",
    "广西民族大学",
    "YOUR LOGO",
    "Lorem ipsum",
    "{{title}}",
    "{{body}}",
    "{{badge}}",
)


def _sample_image_pixel_hex(blob: bytes, norm_x: float = 0.5, norm_y: float = 0.5) -> tuple[str, float] | None:
    try:
        with Image.open(io.BytesIO(blob)) as im:
            rgba = im.convert("RGBA")
            w, h = rgba.size
            if w <= 0 or h <= 0:
                return None
            px = max(0, min(w - 1, round(norm_x * (w - 1))))
            py = max(0, min(h - 1, round(norm_y * (h - 1))))
            # Average 3x3 small patch around sample point to suppress single-pixel noise
            rs, gs, bs, als, cnt = 0, 0, 0, 0, 0
            for dx in (-2, 0, 2):
                for dy in (-2, 0, 2):
                    sx = max(0, min(w - 1, px + dx))
                    sy = max(0, min(h - 1, py + dy))
                    r, g, b, a = rgba.getpixel((sx, sy))
                    rs += r
                    gs += g
                    bs += b
                    als += a
                    cnt += 1
            return f"{round(rs/cnt):02X}{round(gs/cnt):02X}{round(bs/cnt):02X}", (als / (cnt * 255.0))
    except Exception:
        return None


def _resolve_slide_size_pt(pkg: Package) -> tuple[float, float]:
    if "ppt/presentation.xml" in pkg.parts:
        try:
            pres = pkg.xml("ppt/presentation.xml")
            sld_sz = pres.find("p:sldSz", NS)
            if sld_sz is not None:
                cx = int(sld_sz.get("cx", str(round(13.3333 * EMU))))
                cy = int(sld_sz.get("cy", str(round(7.5 * EMU))))
                return (cx / EMU * 72.0, cy / EMU * 72.0)
        except Exception:
            pass
    return (960.0, 540.0)


def _find_slide_layout_part(pkg: Package, slide_part: str) -> str | None:
    for rel in pkg.relationships(slide_part):
        if not rel["external"] and rel["type"].endswith("/slideLayout") and rel["resolved"] in pkg.parts:
            return rel["resolved"]
    return None


def _sample_bg_node_hex(
    pkg: Package,
    owner_part: str,
    root_el: ET._Element,
    theme_colors: dict[str, str] | None = None,
    *,
    u: float = 0.35,
    v: float = 0.38,
) -> tuple[str | None, bool]:
    """Return (hex_or_None, has_explicit_bg_node) from `<p:cSld>/<p:bg>/<p:bgPr>`."""
    bg_pr = root_el.find("./p:cSld/p:bg/p:bgPr", NS)
    if bg_pr is None:
        return (None, False)
    sf = bg_pr.find("a:solidFill", NS)
    if sf is not None:
        res = _resolve_color_el(sf, theme_colors or {})
        if res is not None:
            return (res[0], True)
        srgb = sf.find("a:srgbClr", NS)
        if srgb is not None and re.fullmatch(r"[0-9A-Fa-f]{6}", srgb.get("val", "")):
            return (srgb.get("val", "").upper(), True)
    gf = bg_pr.find("a:gradFill", NS)
    if gf is not None:
        stops = [
            c[0]
            for gs in gf.findall("a:gsLst/a:gs", NS)
            for c in (_resolve_color_el(gs, theme_colors or {}),)
            if c is not None
        ]
        if stops:
            ar = round(sum(int(h[0:2], 16) for h in stops) / len(stops))
            ag = round(sum(int(h[2:4], 16) for h in stops) / len(stops))
            ab = round(sum(int(h[4:6], 16) for h in stops) / len(stops))
            return (f"{ar:02X}{ag:02X}{ab:02X}", True)
    blip = bg_pr.find("a:blipFill/a:blip", NS)
    if blip is not None:
        rid = blip.get(R + "embed", "")
        rmap = {r["id"]: r["resolved"] for r in pkg.relationships(owner_part) if not r["external"]}
        mp = rmap.get(rid)
        if mp and mp in pkg.parts:
            sampled = _sample_image_pixel_hex(pkg.parts[mp], u, v)
            if sampled is not None and sampled[1] > 0.7:
                return (sampled[0], True)
    return (None, True)


def _slide_bg_hex(
    pkg: Package,
    slide_part: str,
    slide_root: ET._Element,
    default_bg: str,
    theme_colors: dict[str, str] | None = None,
) -> str:
    hx, has_bg = _sample_bg_node_hex(pkg, slide_part, slide_root, theme_colors)
    if hx is not None:
        return hx
    if not has_bg:
        lay_part = _find_slide_layout_part(pkg, slide_part)
        if lay_part is not None:
            try:
                lay_hx, _ = _sample_bg_node_hex(pkg, lay_part, pkg.xml(lay_part), theme_colors)
                if lay_hx is not None:
                    return lay_hx
            except Exception:
                pass
    return clamp_hex(default_bg)


def _shape_fill_hex(
    sp_el: ET._Element,
    theme_colors: dict[str, str] | None = None,
) -> tuple[str, float] | None:
    if theme_colors:
        info = _extract_shape_fill_info(sp_el, theme_colors)
        if info["fill_hex"] is not None:
            return (info["fill_hex"], float(info["fill_alpha"]))
        return None
    sp_pr = sp_el.find("p:spPr", NS)
    if sp_pr is None:
        return None
    sf = sp_pr.find("a:solidFill/a:srgbClr", NS)
    if sf is not None and sf.get("val"):
        return apply_color_transforms(sf.get("val", ""), list(sf))
    stops = sp_pr.findall("a:gradFill/a:gsLst/a:gs", NS)
    if stops:
        eff_stops: list[tuple[str, float]] = []
        for gs in stops:
            sc = gs.find("a:srgbClr", NS)
            if sc is not None and sc.get("val"):
                eff_stops.append(apply_color_transforms(sc.get("val", ""), list(sc)))
        if eff_stops:
            r = round(sum(int(h[0:2], 16) for h, _ in eff_stops) / len(eff_stops))
            g = round(sum(int(h[2:4], 16) for h, _ in eff_stops) / len(eff_stops))
            b = round(sum(int(h[4:6], 16) for h, _ in eff_stops) / len(eff_stops))
            return f"{r:02X}{g:02X}{b:02X}", sum(a for _, a in eff_stops) / len(eff_stops)
    return None


def _rot_adjusted_box_pt(el: ET._Element, box_pt: tuple[float, float, float, float]) -> tuple[float, float, float, float]:
    """Adjust bounding box when a shape is rotated 90 or 270 degrees around its center."""
    xf = el.find("p:spPr/a:xfrm", NS)
    if xf is None:
        return box_pt
    rot_raw = xf.get("rot")
    if not rot_raw or not rot_raw.lstrip("-").isdigit():
        return box_pt
    rot_mod = int(rot_raw) % 21600000
    if 4500000 <= rot_mod <= 6300000 or 15300000 <= rot_mod <= 17100000:
        x0, y0, w, h = box_pt
        cx, cy = x0 + w * 0.5, y0 + h * 0.5
        return (cx - h * 0.5, cy - w * 0.5, h, w)
    return box_pt


def _backdrop_for_shape(
    pkg: Package,
    slide_part: str,
    tree: ET._Element,
    target_sp: ET._Element,
    stage_bg: str,
    rel_map: dict[str, str],
    *,
    theme_colors: dict[str, str] | None = None,
    world_items: list[tuple[str, ET._Element, tuple[float, float, float, float]]] | None = None,
) -> str:
    """Resolve effective background color underneath ``target_sp`` by scanning world z-order (<p:sp> + <p:pic>)."""
    items = world_items if world_items is not None else [
        (ln, node, _rot_adjusted_box_pt(node, box))
        for ln, node, box in _iter_tree_world(tree)
        if ln in ("sp", "pic")
    ]
    t_box = next((b for _, n, b in items if n is target_sp), None)
    if t_box is None:
        rb = read_box_emu(target_sp)
        if rb is None:
            return stage_bg
        t_box = (rb[0] / EMU * 72.0, rb[1] / EMU * 72.0, rb[2] / EMU * 72.0, rb[3] / EMU * 72.0)
    tx0, ty0, tw, th = t_box
    tcx, tcy = tx0 + tw * 0.5, ty0 + th * 0.5

    own_fill = _shape_fill_hex(target_sp, theme_colors)
    if own_fill is not None and own_fill[1] >= 0.72:
        return composite_over_hex(own_fill[0], stage_bg, own_fill[1])

    cur_bg = stage_bg
    try:
        sl_root_bg = pkg.xml(slide_part).find("./p:cSld/p:bg/p:bgPr/a:blipFill/a:blip", NS)
        bg_owner = slide_part
        if sl_root_bg is None and pkg.xml(slide_part).find("./p:cSld/p:bg", NS) is None:
            lay_p = _find_slide_layout_part(pkg, slide_part)
            if lay_p is not None:
                sl_root_bg = pkg.xml(lay_p).find("./p:cSld/p:bg/p:bgPr/a:blipFill/a:blip", NS)
                bg_owner = lay_p
        if sl_root_bg is not None:
            bg_rmap = {r["id"]: r["resolved"] for r in pkg.relationships(bg_owner) if not r["external"]}
            bg_mp = bg_rmap.get(sl_root_bg.get(R + "embed", ""))
            if bg_mp and bg_mp in pkg.parts:
                sw_pt, sh_pt = _resolve_slide_size_pt(pkg)
                sampled_bg = _sample_image_pixel_hex(
                    pkg.parts[bg_mp],
                    max(0.0, min(1.0, tcx / max(1.0, sw_pt))),
                    max(0.0, min(1.0, tcy / max(1.0, sh_pt))),
                )
                if sampled_bg is not None and sampled_bg[1] >= 0.72:
                    cur_bg = sampled_bg[0]
    except Exception:
        pass
    sample_pts = (
        (tcx, tcy),
        (tx0 + tw * 0.25, ty0 + th * 0.25),
        (tx0 + tw * 0.75, ty0 + th * 0.25),
        (tx0 + tw * 0.25, ty0 + th * 0.75),
        (tx0 + tw * 0.75, ty0 + th * 0.75),
    )
    for loc, node, nb in items:
        if node is target_sp:
            break
        if loc not in ("sp", "pic"):
            continue
        nx0, ny0, nw, nh = nb
        if nx0 <= tcx <= nx0 + nw and ny0 <= tcy <= ny0 + nh:
            if loc == "sp":
                fill = _shape_fill_hex(node, theme_colors)
                if fill is not None and fill[1] >= 0.25:
                    cur_bg = composite_over_hex(fill[0], cur_bg, fill[1])
            else:
                blip = node.find(".//a:blip", NS)
                if blip is not None:
                    mp = rel_map.get(blip.get(R + "embed", ""))
                    if mp and mp in pkg.parts:
                        opaque_samples: list[tuple[str, float]] = []
                        for px, py in sample_pts:
                            if nx0 <= px <= nx0 + nw and ny0 <= py <= ny0 + nh:
                                sampled = _sample_image_pixel_hex(
                                    pkg.parts[mp],
                                    (px - nx0) / max(1.0, nw),
                                    (py - ny0) / max(1.0, nh),
                                )
                                if sampled is not None and sampled[1] >= 0.82:
                                    opaque_samples.append(sampled)
                        # Require >= 4/5 opaque sample points so sparse glow beams do not override cur_bg
                        if len(opaque_samples) >= 4:
                            opaque_samples.sort(key=lambda item: relative_luminance(item[0]))
                            med_hex, med_alpha = opaque_samples[len(opaque_samples) // 2]
                            cur_bg = composite_over_hex(med_hex, cur_bg, med_alpha)
    if own_fill is not None and own_fill[1] > 0.05:
        cur_bg = composite_over_hex(own_fill[0], cur_bg, own_fill[1])
    return cur_bg


_MEDIUM_OR_BOLD_FONT_TOKENS = (
    "medium",
    "bold",
    "semibold",
    "heavy",
    "black",
    "优设标题黑",
    "创客贴金刚体",
    "行楷",
    "手书",
    "opposans b",
    "opposans m",
    "opposans h",
)


def _run_is_bold_or_heavy(rpr: ET._Element) -> bool:
    if rpr.get("b") in ("1", "true"):
        return True
    for tag in ("ea", "latin"):
        el = rpr.find(f"a:{tag}", NS)
        face = (el.get("typeface") or "").strip().lower() if el is not None else ""
        if face and any(tok in face for tok in _MEDIUM_OR_BOLD_FONT_TOKENS):
            return True
    return False


def _min_contrast_for_run(
    rpr: ET._Element,
    sz_pt: float,
    *,
    is_chroma_badge: bool,
    is_dark_stage: bool,
    fg_lum: float,
    for_repair: bool = False,
) -> float:
    is_bold_attr = rpr.get("b") in ("1", "true")
    is_heavy = _run_is_bold_or_heavy(rpr)
    if is_chroma_badge and is_dark_stage and fg_lum >= 0.45 and (is_heavy or sz_pt >= 14.0):
        return 1.80
    if sz_pt >= 18.0 or (sz_pt >= 14.0 and is_bold_attr):
        return 3.0
    if sz_pt >= 10.5 and is_bold_attr and is_chroma_badge:
        return 3.0
    return 4.5 if for_repair else 4.2


_FILL_TAGS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")


def _insert_fill_into_rpr(rpr: ET._Element, fill_el: ET._Element) -> None:
    """Insert a DrawingML fill element in strict ECMA-376 `<a:rPr>` order (right after `<a:ln>`)."""
    for ft in _FILL_TAGS:
        for old in list(rpr.findall(f"a:{ft}", NS)):
            rpr.remove(old)
    ln_tag = "{" + NS["a"] + "}ln"
    pos = 0
    for idx, ch in enumerate(rpr):
        if ch.tag == ln_tag:
            pos = idx + 1
    rpr.insert(pos, fill_el)


def _is_hue_clash_contrast(fg_hex: str, bg_hex: str, ratio: float) -> bool:
    """Detect vibrancy / red-on-mint hue clashes where saturated opponent hues yield fatigue below 6.0 WCAG."""
    if ratio >= 6.0:
        return False
    _, c_bg, h_bg = hex_to_oklch(bg_hex)
    _, c_fg, h_fg = hex_to_oklch(fg_hex)
    if c_bg < 0.045 or c_fg < 0.095:
        return False
    dh = abs(((h_fg - h_bg + 180.0) % 360.0) - 180.0)
    return dh >= 85.0


def _tint_or_shade_hex(hex_val: str, factor: float) -> str:
    h = clamp_hex(hex_val)
    r, g, b = (int(h[i : i + 2], 16) for i in (0, 2, 4))
    if factor >= 0.0:
        nr = round(r + (255 - r) * factor)
        ng = round(g + (255 - g) * factor)
        nb = round(b + (255 - b) * factor)
    else:
        scale = max(0.0, 1.0 + factor)
        nr, ng, nb = round(r * scale), round(g * scale), round(b * scale)
    return f"{max(0, min(255, nr)):02X}{max(0, min(255, ng)):02X}{max(0, min(255, nb)):02X}"


def _extract_chart_sp_hex(sp_pr: ET._Element | None, theme_colors: dict[str, str], prefer_line: bool) -> str | None:
    if sp_pr is None:
        return None
    if prefer_line:
        ln_sf = sp_pr.find("a:ln/a:solidFill", NS)
        if ln_sf is not None:
            res = _resolve_color_el(ln_sf, theme_colors)
            if res is not None:
                return res[0]
    sf = sp_pr.find("a:solidFill", NS)
    if sf is not None:
        res = _resolve_color_el(sf, theme_colors)
        if res is not None:
            return res[0]
    gf = sp_pr.find("a:gradFill", NS)
    if gf is not None:
        for gs in gf.findall("a:gsLst/a:gs", NS):
            res = _resolve_color_el(gs, theme_colors)
            if res is not None:
                return res[0]
    if not prefer_line:
        ln_sf = sp_pr.find("a:ln/a:solidFill", NS)
        if ln_sf is not None:
            res = _resolve_color_el(ln_sf, theme_colors)
            if res is not None:
                return res[0]
    return None


def _recolor_chart_sp_pr(sp_pr: ET._Element, new_hex: str, prefer_line: bool) -> None:
    nh = clamp_hex(new_hex)
    a_ns = NS["a"]
    if prefer_line:
        ln = sp_pr.find("a:ln", NS)
        if ln is None:
            ln = ET.SubElement(sp_pr, f"{{{a_ns}}}ln", w="25400")
        old_sf = ln.find("a:solidFill", NS)
        if old_sf is not None:
            ln.remove(old_sf)
        sf_new = ET.Element(f"{{{a_ns}}}solidFill")
        ET.SubElement(sf_new, f"{{{a_ns}}}srgbClr", val=nh)
        ln.insert(0, sf_new)
        old_body_sf = sp_pr.find("a:solidFill", NS)
        if old_body_sf is not None:
            old_body_sf.clear()
            ET.SubElement(old_body_sf, f"{{{a_ns}}}srgbClr", val=nh)
        return

    gf = sp_pr.find("a:gradFill", NS)
    if gf is not None:
        gs_lst = gf.find("a:gsLst", NS)
        if gs_lst is not None:
            gs_els = gs_lst.findall("a:gs", NS)
            for idx, gs in enumerate(gs_els):
                for ch in list(gs):
                    gs.remove(ch)
                stop_hex = nh if idx == 0 else _tint_or_shade_hex(nh, -0.22)
                ET.SubElement(gs, f"{{{a_ns}}}srgbClr", val=stop_hex)
            return

    for tag in ("solidFill", "noFill"):
        old = sp_pr.find(f"{{{a_ns}}}{tag}")
        if old is not None:
            sp_pr.remove(old)
    sf_new = ET.Element(f"{{{a_ns}}}solidFill")
    ET.SubElement(sf_new, f"{{{a_ns}}}srgbClr", val=nh)
    insert_idx = 0
    for idx, ch in enumerate(list(sp_pr)):
        if local(ch) in ("xfrm", "prstGeom", "custGeom"):
            insert_idx = idx + 1
    sp_pr.insert(insert_idx, sf_new)


def _series_colors_collapsed(colors: list[str], min_oklab_dist: float = 0.11) -> bool:
    for i in range(len(colors)):
        for j in range(i + 1, len(colors)):
            if oklab_distance(colors[i], colors[j]) < min_oklab_dist:
                return True
    return False


def _audit_and_repair_chart_series_distinction(
    pkg: Package,
    slide_part: str,
    stage_bg: str,
    palette: Palette,
    theme_colors: dict[str, str],
    *,
    auto_repair: bool = True,
) -> tuple[int, dict[str, bytes]]:
    """Inspect `<c:chart>` parts referenced by `slide_part` and recolor collapsed monochrome series."""
    repairs = 0
    chart_updates: dict[str, bytes] = {}
    chart_parts = [
        rel["resolved"]
        for rel in pkg.relationships(slide_part)
        if not rel["external"] and rel["resolved"].startswith("ppt/charts/") and rel["resolved"] in pkg.parts
    ]
    theme_accents = [theme_colors.get(f"accent{i}") for i in range(1, 7) if theme_colors.get(f"accent{i}")]
    line_chart_tags = {"lineChart", "line3DChart", "scatterChart", "radarChart"}
    pie_chart_tags = {"pieChart", "pie3DChart", "doughnutChart", "ofPieChart"}

    for cp in chart_parts:
        try:
            c_root = deepcopy(pkg.xml(cp))
        except Exception:
            continue
        plot_area = c_root.find(f".//{{{C_NS}}}plotArea")
        if plot_area is None:
            continue
        chart_changed = False

        for container in list(plot_area):
            ctag = local(container)
            if not ctag.endswith("Chart"):
                continue
            prefer_line = ctag in line_chart_tags
            ser_els = container.findall(f"{{{C_NS}}}ser")
            if len(ser_els) >= 2:
                extracted: list[str] = []
                for idx, ser in enumerate(ser_els):
                    sp_pr = ser.find(f"{{{C_NS}}}spPr")
                    hx = _extract_chart_sp_hex(sp_pr, theme_colors, prefer_line)
                    if hx is None:
                        fallback_pool = theme_accents or list(palette.chart_series)
                        hx = clamp_hex(fallback_pool[idx % len(fallback_pool)], palette.accent)
                    extracted.append(hx)
                if _series_colors_collapsed(extracted):
                    seed_pool = extracted + list(palette.chart_series)
                    distinct = list(ensure_distinct_chart_series(seed_pool, stage_bg, count=len(ser_els)))
                    if len(distinct) >= len(ser_els):
                        for idx, ser in enumerate(ser_els):
                            sp_pr = ser.find(f"{{{C_NS}}}spPr")
                            if sp_pr is None:
                                sp_pr = ET.SubElement(ser, f"{{{C_NS}}}spPr")
                            if extracted[idx].upper() != distinct[idx].upper() or auto_repair:
                                if auto_repair:
                                    _recolor_chart_sp_pr(sp_pr, distinct[idx], prefer_line)
                                    mk_sp = ser.find(f"{{{C_NS}}}marker/{{{C_NS}}}spPr")
                                    if mk_sp is not None:
                                        _recolor_chart_sp_pr(mk_sp, distinct[idx], False)
                                    repairs += 1
                                    chart_changed = True
            elif len(ser_els) == 1 and ctag in pie_chart_tags:
                dpts = ser_els[0].findall(f"{{{C_NS}}}dPt")
                if len(dpts) >= 2:
                    extracted_dp: list[str] = []
                    for idx, dp in enumerate(dpts):
                        sp_pr = dp.find(f"{{{C_NS}}}spPr")
                        hx = _extract_chart_sp_hex(sp_pr, theme_colors, False)
                        if hx is None:
                            fallback_pool = theme_accents or list(palette.chart_series)
                            hx = clamp_hex(fallback_pool[idx % len(fallback_pool)], palette.accent)
                        extracted_dp.append(hx)
                    if _series_colors_collapsed(extracted_dp) and auto_repair:
                        distinct_dp = list(
                            ensure_distinct_chart_series(
                                extracted_dp + list(palette.chart_series),
                                stage_bg,
                                count=len(dpts),
                            )
                        )
                        if len(distinct_dp) >= len(dpts):
                            for idx, dp in enumerate(dpts):
                                sp_pr = dp.find(f"{{{C_NS}}}spPr")
                                if sp_pr is None:
                                    sp_pr = ET.SubElement(dp, f"{{{C_NS}}}spPr")
                                _recolor_chart_sp_pr(sp_pr, distinct_dp[idx], False)
                                repairs += 1
                                chart_changed = True

        if chart_changed:
            chart_updates[cp] = xml_bytes(c_root)

    return repairs, chart_updates


def _repair_shape_contrast(
    sp_node: ET._Element,
    bg_hex: str,
    palette: Palette,
    *,
    is_chroma_badge: bool,
    is_dark_stage: bool,
    is_single_char: bool,
    theme_colors: dict[str, str] | None,
) -> int:
    """Repair unreadable solid text runs while preserving gradFill, hero glyphs, and dark-stage pill contrast."""
    tx = sp_node.find("p:txBody", NS)
    if tx is None:
        return 0
    bg = clamp_hex(bg_hex, palette.stage_bg)
    cand = best_text_on(bg, light_hex=palette.light, dark_hex=palette.dark)
    cand_is_dark = relative_luminance(cand) < 0.25
    changes = 0

    for rpr in list(tx.findall(".//a:r/a:rPr", NS)) + list(tx.findall(".//a:pPr/a:defRPr", NS)):
        sz_raw = rpr.get("sz", "1400")
        sz_pt = int(sz_raw) / 100.0 if sz_raw.isdigit() else 14.0

        gf_node = rpr.find("a:gradFill", NS)
        if gf_node is not None:
            gs_els = gf_node.findall("a:gsLst/a:gs", NS)
            effs = [c for c in (_resolve_color_el(gs, theme_colors or {}) for gs in gs_els) if c is not None]
            if not effs:
                continue
            max_fg_lum = max(relative_luminance(h) for h, _ in effs)
            min_r = _min_contrast_for_run(
                rpr, sz_pt, is_chroma_badge=is_chroma_badge, is_dark_stage=is_dark_stage, fg_lum=max_fg_lum, for_repair=True
            )
            max_ratio = max(
                wcag_contrast(composite_over_hex(h, bg, a) if a < 0.85 else h, bg)
                for h, a in effs
            )
            if max_ratio >= min_r:
                continue
            # Preserve gradient hero text on dark stages unless it sits on a bright solid chroma badge (<1.8 contrast)
            if cand_is_dark and not (is_chroma_badge and relative_luminance(bg) >= 0.55):
                continue
            sf_new = ET.Element("{" + NS["a"] + "}solidFill")
            ET.SubElement(sf_new, "{" + NS["a"] + "}srgbClr", val=cand)
            _insert_fill_into_rpr(rpr, sf_new)
            changes += 1
            continue

        sf_el = rpr.find("a:solidFill", NS)
        if sf_el is None:
            continue
        srgb = sf_el.find("a:srgbClr", NS)
        resolved = _resolve_color_el(sf_el, theme_colors or {})
        if resolved is None:
            if srgb is None:
                continue
            cur_hex = clamp_hex(srgb.get("val", ""), palette.text_main)
            eff_hex, alpha = apply_color_transforms(cur_hex, list(srgb))
        else:
            eff_hex, alpha = resolved
        fg_comp = composite_over_hex(eff_hex, bg, alpha) if alpha < 0.85 else eff_hex
        min_r = _min_contrast_for_run(
            rpr,
            sz_pt,
            is_chroma_badge=is_chroma_badge,
            is_dark_stage=is_dark_stage,
            fg_lum=relative_luminance(fg_comp),
            for_repair=True,
        )
        cur_ratio = wcag_contrast(fg_comp, bg)
        hue_clash = _is_hue_clash_contrast(fg_comp, bg, cur_ratio)
        if cur_ratio >= min_r and not hue_clash:
            continue
        bg_lum = relative_luminance(bg)
        if not hue_clash and cand_is_dark and is_dark_stage and ((bg_lum < 0.50 and sz_pt >= 24.0) or (is_single_char and not (is_chroma_badge and bg_lum >= 0.55))):
            continue
        fix_cand = harmonious_text_color_on(bg, palette, min_ratio=max(min_r, 4.5)) if hue_clash else cand
        if srgb is not None:
            srgb.set("val", fix_cand)
            for tr in list(srgb):
                if local(tr) != "alpha":
                    srgb.remove(tr)
            if alpha < 0.85 and wcag_contrast(composite_over_hex(fix_cand, bg, alpha), bg) < min_r:
                for tr in list(srgb):
                    if local(tr) == "alpha":
                        srgb.remove(tr)
            _insert_fill_into_rpr(rpr, sf_el)
        else:
            for ch in list(sf_el):
                sf_el.remove(ch)
            ET.SubElement(sf_el, "{" + NS["a"] + "}srgbClr", val=fix_cand)
            _insert_fill_into_rpr(rpr, sf_el)
        changes += 1

    return changes


def _rpr_effective_luminance(
    rpr: ET._Element,
    theme_colors: dict[str, str] | None,
) -> float | None:
    sf_el = rpr.find("a:solidFill", NS)
    if sf_el is not None:
        resolved = _resolve_color_el(sf_el, theme_colors or {})
        if resolved is not None:
            return relative_luminance(resolved[0])
        srgb = sf_el.find("a:srgbClr", NS)
        if srgb is not None and srgb.get("val"):
            eff_hex, _ = apply_color_transforms(clamp_hex(srgb.get("val", "")), list(srgb))
            return relative_luminance(eff_hex)
    gf_el = rpr.find("a:gradFill", NS)
    if gf_el is not None:
        gs_els = gf_el.findall("a:gsLst/a:gs", NS)
        effs = [c for c in (_resolve_color_el(gs, theme_colors or {}) for gs in gs_els) if c is not None]
        if effs:
            return max(relative_luminance(h) for h, _ in effs)
    return None


def _repair_dark_stage_char_cluster_coherence(
    sp_entries: list[dict],
    palette: Palette,
    theme_colors: dict[str, str] | None,
    *,
    auto_repair: bool,
) -> tuple[int, set[int]]:
    """Keep single-char hero rows (>=36pt) on dark stages coherently light when siblings are light."""
    hero_indices: list[int] = []
    for idx, entry in enumerate(sp_entries):
        txt_clean = re.sub(r"\s+", "", entry["txt"])
        if len(txt_clean) != 1 or txt_clean.isdigit() or entry["box_pt"] is None:
            continue
        tx = entry["tx"]
        rprs = list(tx.findall(".//a:r/a:rPr", NS)) + list(tx.findall(".//a:pPr/a:defRPr", NS))
        max_sz = max(
            (int(r.get("sz", "0")) / 100.0 for r in rprs if (r.get("sz") or "").isdigit()),
            default=0.0,
        )
        if max_sz >= 36.0:
            hero_indices.append(idx)

    if len(hero_indices) < 2:
        return 0, set()

    def _adjacent(a: tuple[float, float, float, float], b: tuple[float, float, float, float]) -> bool:
        ax, ay, aw, ah = a
        bx, by, bw, bh = b
        acx, acy = ax + aw * 0.5, ay + ah * 0.5
        bcx, bcy = bx + bw * 0.5, by + bh * 0.5
        gap_x = max(0.0, max(ax, bx) - min(ax + aw, bx + bw))
        gap_y = max(0.0, max(ay, by) - min(ay + ah, by + bh))
        horiz = abs(acy - bcy) <= max(ah, bh, 48.0) * 1.15 and gap_x <= max(aw, bw, 72.0) * 2.0
        vert = abs(acx - bcx) <= max(aw, bw, 48.0) * 1.15 and gap_y <= max(ah, bh, 72.0) * 2.0
        return horiz or vert

    n = len(hero_indices)
    visited = [False] * n
    repairs = 0
    flagged_dark_indices: set[int] = set()
    light_hex = clamp_hex(palette.light, "FFFFFF")
    tx1_hex = clamp_hex((theme_colors or {}).get("tx1", "000000"), "000000")
    tx1_lum = relative_luminance(tx1_hex)

    for i in range(n):
        if visited[i]:
            continue
        queue = [i]
        visited[i] = True
        comp: list[int] = []
        while queue:
            cur = queue.pop(0)
            comp.append(hero_indices[cur])
            cur_box = sp_entries[hero_indices[cur]]["box_pt"]
            for j in range(n):
                if not visited[j] and _adjacent(cur_box, sp_entries[hero_indices[j]]["box_pt"]):
                    visited[j] = True
                    queue.append(j)
        if len(comp) < 2:
            continue

        comp_lums: list[float] = []
        for s_pos in comp:
            tx = sp_entries[s_pos]["tx"]
            run_rprs = tx.findall(".//a:r/a:rPr", NS)
            def_rprs = tx.findall(".//a:pPr/a:defRPr", NS)
            lums = [l for l in (_rpr_effective_luminance(r, theme_colors) for r in run_rprs) if l is not None]
            if not lums:
                lums = [l for l in (_rpr_effective_luminance(r, theme_colors) for r in def_rprs) if l is not None]
            comp_lums.append(max(lums) if lums else tx1_lum)

        if not any(lum >= 0.55 for lum in comp_lums):
            continue

        for s_pos in comp:
            tx = sp_entries[s_pos]["tx"]
            run_rprs = list(tx.findall(".//a:r/a:rPr", NS))
            def_rprs = list(tx.findall(".//a:pPr/a:defRPr", NS))
            def_lums = [l for l in (_rpr_effective_luminance(r, theme_colors) for r in def_rprs) if l is not None]
            fallback_lum = def_lums[0] if def_lums else tx1_lum
            targets = run_rprs if run_rprs else def_rprs
            for rpr in targets:
                lum = _rpr_effective_luminance(rpr, theme_colors)
                eff_lum = lum if lum is not None else fallback_lum
                if eff_lum < 0.25:
                    if auto_repair:
                        sf_new = ET.Element("{" + NS["a"] + "}solidFill")
                        ET.SubElement(sf_new, "{" + NS["a"] + "}srgbClr", val=light_hex)
                        _insert_fill_into_rpr(rpr, sf_new)
                        repairs += 1
                    else:
                        flagged_dark_indices.add(s_pos)

    return repairs, flagged_dark_indices


def audit_and_repair_package(
    pkg: Package,
    palette: Palette,
    *,
    auto_repair: bool = True,
) -> tuple[Package, dict]:
    """Run structural, leak, image-aware contrast, overflow, and craft-density critic with repair."""
    updates: dict[str, bytes] = {}
    middle_dots_scrubbed = 0
    contrast_repairs = 0
    overflow_repairs = 0
    chart_series_repairs = 0
    donor_media_residue_count = 0

    slides = pkg.slides()
    theme_colors = _extract_theme_colors(pkg.parts)
    slide_w_pt, slide_h_pt = _resolve_slide_size_pt(pkg)
    slide_area_pt = max(1.0, slide_w_pt * slide_h_pt)
    slide_reports: list[dict] = []
    leaks_found: list[dict] = []
    contrast_issues: list[dict] = []
    overflow_issues: list[dict] = []
    density_warnings: list[dict] = []

    for s_idx, sp in enumerate(slides, start=1):
        root = deepcopy(pkg.xml(sp))
        tree = root.find("p:cSld/p:spTree", NS)
        stage_bg = _slide_bg_hex(pkg, sp, root, palette.stage_bg, theme_colors=theme_colors)
        rel_map = {r["id"]: r["resolved"] for r in pkg.relationships(sp) if not r["external"]}
        modified = False

        ch_rep, ch_upds = _audit_and_repair_chart_series_distinction(
            pkg,
            sp,
            stage_bg,
            palette,
            theme_colors,
            auto_repair=auto_repair,
        )
        chart_series_repairs += ch_rep
        updates.update(ch_upds)

        # Count unaddressed domain_scene_bg on <p:bg> (or inherited layout <p:bg>) as non-blocking metric
        bg_blip = root.find("./p:cSld/p:bg/p:bgPr/a:blipFill/a:blip", NS)
        bg_mp = rel_map.get(bg_blip.get(R + "embed", "")) if bg_blip is not None else None
        if bg_mp is None and root.find("./p:cSld/p:bg", NS) is None:
            lay_p = _find_slide_layout_part(pkg, sp)
            if lay_p is not None:
                lay_blip = pkg.xml(lay_p).find("./p:cSld/p:bg/p:bgPr/a:blipFill/a:blip", NS)
                if lay_blip is not None:
                    lay_rmap = {r["id"]: r["resolved"] for r in pkg.relationships(lay_p) if not r["external"]}
                    bg_mp = lay_rmap.get(lay_blip.get(R + "embed", ""))
        if bg_mp and bg_mp in pkg.parts and not bg_mp.lower().endswith(".svg"):
            bg_sem = _analyze_media_semantics(pkg.parts[bg_mp])
            if bg_sem.get("is_photographic") and bg_sem.get("is_high_edge_variance"):
                donor_media_residue_count += 1

        # 1. Scrub any accidental middle-dot characters inside <a:t>
        for t_el in root.findall(".//a:t", NS):
            if t_el.text and ("\u00b7" in t_el.text or "\u30fb" in t_el.text):
                if auto_repair:
                    t_el.text = t_el.text.replace("\u00b7", " | ").replace("\u30fb", " | ")
                    middle_dots_scrubbed += 1
                    modified = True

        # 2. Check leaks
        joined = "".join(t.text or "" for t in root.findall(".//a:t", NS))
        for tok in FORBIDDEN_LEAKS:
            if tok.lower() in joined.lower():
                leaks_found.append({"slide": s_idx, "token": tok})

        # 3. Contrast & Overflow checks per <p:sp>
        if tree is not None:
            world_items = [
                (ln, node, _rot_adjusted_box_pt(node, box))
                for ln, node, box in _iter_tree_world(tree)
                if ln in ("sp", "pic")
            ]
            node_boxes = {id(node): box for _, node, box in world_items}
            is_dark_stage = relative_luminance(stage_bg) < 0.18
            sp_entries: list[dict] = []

            for sp_node in root.findall(".//p:sp", NS):
                tx = sp_node.find("p:txBody", NS)
                if tx is None:
                    continue
                txt = "\n".join(
                    "".join(t.text or "" for t in p.findall(".//a:t", NS)).strip()
                    for p in tx.findall("a:p", NS)
                ).strip()
                if not txt:
                    continue
                own_fill = _shape_fill_hex(sp_node, theme_colors)
                bg_hex = _backdrop_for_shape(
                    pkg,
                    sp,
                    tree,
                    sp_node,
                    stage_bg,
                    rel_map,
                    theme_colors=theme_colors,
                    world_items=world_items,
                )
                br, bg_c, bb = int(bg_hex[0:2], 16), int(bg_hex[2:4], 16), int(bg_hex[4:6], 16)
                is_chroma_badge = (
                    (max(br, bg_c, bb) - min(br, bg_c, bb)) >= 60
                    and bg_hex.upper() != palette.card_bg.upper()
                    and (own_fill is not None or bg_hex.upper() != stage_bg.upper())
                )
                is_single_char = len(re.sub(r"\s+", "", txt)) == 1
                if auto_repair:
                    rep_cnt = _repair_shape_contrast(
                        sp_node,
                        bg_hex,
                        palette,
                        is_chroma_badge=is_chroma_badge,
                        is_dark_stage=is_dark_stage,
                        is_single_char=is_single_char,
                        theme_colors=theme_colors,
                    )
                    if rep_cnt:
                        contrast_repairs += rep_cnt
                        modified = True

                box_pt = node_boxes.get(id(sp_node))
                if box_pt is None:
                    rb = read_box_emu(sp_node)
                    if rb is not None:
                        box_pt = (rb[0] / EMU * 72.0, rb[1] / EMU * 72.0, rb[2] / EMU * 72.0, rb[3] / EMU * 72.0)
                sp_entries.append({
                    "sp_node": sp_node,
                    "tx": tx,
                    "txt": txt,
                    "box_pt": box_pt,
                    "bg_hex": bg_hex,
                    "is_chroma_badge": is_chroma_badge,
                    "is_dark_stage": is_dark_stage,
                })

            flagged_cluster_dark: set[int] = set()
            if is_dark_stage and sp_entries:
                cl_repairs, flagged_cluster_dark = _repair_dark_stage_char_cluster_coherence(
                    sp_entries,
                    palette,
                    theme_colors,
                    auto_repair=auto_repair,
                )
                if cl_repairs:
                    contrast_repairs += cl_repairs
                    modified = True

            for entry_idx, entry in enumerate(sp_entries):
                sp_node = entry["sp_node"]
                tx = entry["tx"]
                txt = entry["txt"]
                bg_hex = entry["bg_hex"]
                is_chroma_badge = entry["is_chroma_badge"]
                flagged_before = len(contrast_issues)

                for rpr in tx.findall(".//a:r/a:rPr", NS):
                    sz_raw = rpr.get("sz", "1200")
                    sz_pt = int(sz_raw) / 100.0 if sz_raw.isdigit() else 12.0
                    sf_el = rpr.find("a:solidFill", NS)
                    resolved_sf = _resolve_color_el(sf_el, theme_colors) if sf_el is not None else None
                    if resolved_sf is not None:
                        eff_fg, alpha = resolved_sf
                        fg_comp = composite_over_hex(eff_fg, bg_hex, alpha)
                        min_r = _min_contrast_for_run(
                            rpr,
                            sz_pt,
                            is_chroma_badge=is_chroma_badge,
                            is_dark_stage=is_dark_stage,
                            fg_lum=relative_luminance(fg_comp),
                        )
                        ratio = wcag_contrast(fg_comp, bg_hex)
                        hue_clash = _is_hue_clash_contrast(fg_comp, bg_hex, ratio)
                    else:
                        gs_els = rpr.findall("a:gradFill/a:gsLst/a:gs", NS)
                        effs = [c for c in (_resolve_color_el(gs, theme_colors) for gs in gs_els) if c is not None]
                        if not effs:
                            continue
                        stop_pairs = [
                            (wcag_contrast(composite_over_hex(h, bg_hex, a) if a < 0.85 else h, bg_hex), h)
                            for h, a in effs
                        ]
                        ratio, fg_comp = max(stop_pairs, key=lambda item: item[0])
                        hue_clash = False
                        min_r = _min_contrast_for_run(
                            rpr,
                            sz_pt,
                            is_chroma_badge=is_chroma_badge,
                            is_dark_stage=is_dark_stage,
                            fg_lum=max(relative_luminance(h) for h, _ in effs),
                        )
                    if ratio < min_r or hue_clash:
                        contrast_issues.append({
                            "slide": s_idx,
                            "ratio": round(ratio, 2),
                            "min": min_r,
                            "fg": fg_comp,
                            "bg": bg_hex,
                            **({"hue_clash": True} if hue_clash else {}),
                        })
                        break

                if entry_idx in flagged_cluster_dark and len(contrast_issues) == flagged_before:
                    contrast_issues.append({
                        "slide": s_idx,
                        "ratio": 1.0,
                        "min": 3.0,
                        "fg": "dark_cluster_sibling",
                        "bg": bg_hex,
                    })

                box = read_box_emu(sp_node)
                if box is not None and box[2] >= 0.4 * EMU and box[3] >= 0.22 * EMU:
                    bw_in, bh_in = box[2] / EMU, box[3] / EMU
                    body_pr = tx.find("a:bodyPr", NS)
                    l_ins = int(body_pr.get("lIns", "68580")) / EMU if (body_pr is not None and (body_pr.get("lIns") or "").lstrip("-").isdigit()) else 0.08
                    r_ins = int(body_pr.get("rIns", "68580")) / EMU if (body_pr is not None and (body_pr.get("rIns") or "").lstrip("-").isdigit()) else 0.08
                    t_ins = int(body_pr.get("tIns", "45720")) / EMU if (body_pr is not None and (body_pr.get("tIns") or "").lstrip("-").isdigit()) else 0.05
                    b_ins = int(body_pr.get("bIns", "45720")) / EMU if (body_pr is not None and (body_pr.get("bIns") or "").lstrip("-").isdigit()) else 0.05
                    iw = max(0.15, bw_in - l_ins - r_ins - 0.02)
                    ih = max(0.12, bh_in - t_ins - b_ins)

                    rprs = tx.findall(".//a:r/a:rPr", NS)
                    if rprs:
                        max_sz = max(
                            (int(r.get("sz", "1200")) / 100.0 for r in rprs if (r.get("sz") or "").isdigit()),
                            default=12.0,
                        )
                        ea = rprs[0].find("a:ea", NS)
                        fam = (ea.get("typeface") if ea is not None else None) or "Microsoft YaHei"
                        is_b = rprs[0].get("b") == "1"
                        eff_lead = 1.08 if ("\n" not in txt and len(txt.strip()) <= 2 and max_sz >= 48.0) else 1.24
                        m = measure_text(txt, fam, max_sz, iw, ih, bold=is_b, margin_in=0.0, leading=eff_lead)
                        if not m["fits"] and auto_repair and max_sz > 9.5:
                            cur = max_sz
                            while cur > 9.5:
                                cur = round(cur - 0.5, 2)
                                m2 = measure_text(txt, fam, cur, iw, ih, bold=is_b, margin_in=0.0, leading=1.24)
                                if m2["fits"] or cur <= 9.5:
                                    for rr in rprs:
                                        rr.set("sz", str(round(cur * 100)))
                                    overflow_repairs += 1
                                    modified = True
                                    m = m2
                                    break
                        if not m["fits"] and m["overflow_height_in"] > 0.14:
                            overflow_issues.append({
                                "slide": s_idx,
                                "overflow_in": m["overflow_height_in"],
                                "text_preview": txt[:30],
                            })

            # Non-blocking visual residue & density metrics
            for ln, node, p_box in world_items:
                if ln != "pic":
                    continue
                if node.find(".//{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip") is not None:
                    continue
                p_blip = node.find(".//a:blip", NS)
                if p_blip is None:
                    continue
                p_mp = rel_map.get(p_blip.get(R + "embed", ""))
                if not p_mp or p_mp not in pkg.parts or p_mp.lower().endswith(".svg"):
                    continue
                p_sem = _analyze_media_semantics(pkg.parts[p_mp])
                p_area = float(p_box[2] * p_box[3])
                if p_area >= 0.65 * slide_area_pt:
                    if p_sem.get("is_photographic") and p_sem.get("is_high_edge_variance"):
                        donor_media_residue_count += 1
                elif (
                    p_sem.get("alpha_frac", 0.0) >= 0.15
                    and p_sem.get("is_photographic")
                    and p_sem.get("core_opacity", 0.0) >= 0.16
                    and min(p_box[2], p_box[3]) >= 28.0
                    and p_area >= 900.0
                ):
                    donor_media_residue_count += 1

            total_slide_chars = sum(len(re.sub(r"\s+", "", e["txt"])) for e in sp_entries)
            if total_slide_chars > 650:
                density_warnings.append({
                    "slide": s_idx,
                    "kind": "high_text_density",
                    "chars": total_slide_chars,
                })

        if modified:
            updates[sp] = xml_bytes(root)

        sp_cnt = sum(1 for _ in root.iter(P + "sp"))
        cxn_cnt = sum(1 for _ in root.iter(P + "cxnSp"))
        if (sp_cnt + cxn_cnt) > 45:
            density_warnings.append({
                "slide": s_idx,
                "kind": "high_shape_count",
                "vector_shapes": sp_cnt + cxn_cnt,
            })
        pic_cnt = sum(1 for _ in root.iter(P + "pic"))
        cust_cnt = sum(1 for _ in root.iter("{" + NS["a"] + "}custGeom"))
        grad_cnt = sum(1 for _ in root.iter("{" + NS["a"] + "}gradFill"))
        eff_cnt = sum(1 for _ in root.iter("{" + NS["a"] + "}effectLst"))
        slide_reports.append({
            "slide": s_idx,
            "vector_shapes": sp_cnt + cxn_cnt,
            "pictures": pic_cnt,
            "custGeom": cust_cnt,
            "gradFill": grad_cnt,
            "effectLst": eff_cnt,
        })

    if updates:
        pkg = Package(pkg.write(updates))

    val_errors = pkg.validate()
    middle_dots_left = sum(
        1
        for sp in pkg.slides()
        for t in pkg.xml(sp).findall(".//a:t", NS)
        if t.text and ("\u00b7" in t.text or "\u30fb" in t.text)
    )
    avg_shapes = round(sum(s["vector_shapes"] for s in slide_reports) / max(1, len(slide_reports)), 1)
    media_parts = len([p for p in pkg.parts if p.startswith("ppt/media/")])
    hard_issues = len(val_errors) + len(leaks_found) + len(contrast_issues) + len(overflow_issues) + middle_dots_left

    report = {
        "slide_count": len(slides),
        "hard_issues": hard_issues,
        "ooxml_validation_errors": val_errors,
        "leaks": leaks_found,
        "middle_dots_remaining": middle_dots_left,
        "contrast_issues": contrast_issues,
        "overflow_issues": overflow_issues,
        "donor_media_residue_count": donor_media_residue_count,
        "chart_series_repairs": chart_series_repairs,
        "density_warnings": density_warnings,
        "repairs": {
            "middle_dots_scrubbed": middle_dots_scrubbed,
            "contrast_repairs": contrast_repairs,
            "overflow_repairs": overflow_repairs,
            "chart_series_repairs": chart_series_repairs,
        },
        "craft_metrics": {
            "avg_vector_shapes_per_slide": avg_shapes,
            "media_part_count": media_parts,
            "package_kb": round(len(pkg.source_bytes) / 1024.0, 1),
            "slides": slide_reports,
        },
    }
    return pkg, report

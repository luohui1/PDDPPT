"""Post-build OOXML, typography, leak, image-aware contrast, and craft-density critic with surgical repair."""
from __future__ import annotations

from copy import deepcopy
import io
import re

from lxml import etree as ET
from PIL import Image

from ..ooxml.motif_reflow import read_box_emu
from ..ooxml.package import EMU, NS, P, Package, R, local, xml_bytes
from ..ooxml.typography import measure_text
from ..palettes import Palette, apply_color_transforms, clamp_hex, composite_over_hex, enforce_text_contrast, wcag_contrast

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


def _slide_bg_hex(pkg: Package, slide_part: str, slide_root: ET._Element, default_bg: str) -> str:
    srgb = slide_root.find("./p:cSld/p:bg/p:bgPr/a:solidFill/a:srgbClr", NS)
    if srgb is not None and re.fullmatch(r"[0-9A-Fa-f]{6}", srgb.get("val", "")):
        return srgb.get("val", default_bg).upper()
    blip = slide_root.find("./p:cSld/p:bg/p:bgPr/a:blipFill/a:blip", NS)
    if blip is not None:
        rid = blip.get(R + "embed", "")
        rmap = {r["id"]: r["resolved"] for r in pkg.relationships(slide_part) if not r["external"]}
        mp = rmap.get(rid)
        if mp and mp in pkg.parts:
            sampled = _sample_image_pixel_hex(pkg.parts[mp], 0.35, 0.38)
            if sampled is not None and sampled[1] > 0.7:
                return sampled[0]
    return clamp_hex(default_bg)


def _shape_fill_hex(sp_el: ET._Element) -> tuple[str, float] | None:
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


def _backdrop_for_shape(
    pkg: Package,
    slide_part: str,
    tree: ET._Element,
    target_sp: ET._Element,
    stage_bg: str,
    rel_map: dict[str, str],
) -> str:
    """Resolve effective background color underneath ``target_sp`` by scanning z-order (<p:sp> + <p:pic>)."""
    t_box = read_box_emu(target_sp)
    if t_box is None:
        return stage_bg
    tx0, ty0, tw, th = t_box
    tcx, tcy = tx0 + tw * 0.5, ty0 + th * 0.5

    own_fill = _shape_fill_hex(target_sp)
    if own_fill is not None and own_fill[1] >= 0.72:
        return composite_over_hex(own_fill[0], stage_bg, own_fill[1])

    cur_bg = stage_bg
    for node in tree.iter():
        if node is target_sp:
            break
        loc = local(node)
        if loc not in ("sp", "pic"):
            continue
        nb = read_box_emu(node)
        if nb is None:
            continue
        nx0, ny0, nw, nh = nb
        if nx0 <= tcx <= nx0 + nw and ny0 <= tcy <= ny0 + nh:
            if loc == "sp":
                fill = _shape_fill_hex(node)
                if fill is not None and fill[1] >= 0.25:
                    cur_bg = composite_over_hex(fill[0], cur_bg, fill[1])
            else:
                blip = node.find(".//a:blip", NS)
                if blip is not None:
                    mp = rel_map.get(blip.get(R + "embed", ""))
                    if mp and mp in pkg.parts:
                        sampled = _sample_image_pixel_hex(
                            pkg.parts[mp],
                            (tcx - nx0) / max(1.0, nw),
                            (tcy - ny0) / max(1.0, nh),
                        )
                        if sampled is not None and sampled[1] >= 0.70:
                            cur_bg = composite_over_hex(sampled[0], cur_bg, sampled[1])
    if own_fill is not None and own_fill[1] > 0.05:
        cur_bg = composite_over_hex(own_fill[0], cur_bg, own_fill[1])
    return cur_bg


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

    slides = pkg.slides()
    slide_reports: list[dict] = []
    leaks_found: list[dict] = []
    contrast_issues: list[dict] = []
    overflow_issues: list[dict] = []

    for s_idx, sp in enumerate(slides, start=1):
        root = deepcopy(pkg.xml(sp))
        tree = root.find("p:cSld/p:spTree", NS)
        stage_bg = _slide_bg_hex(pkg, sp, root, palette.stage_bg)
        rel_map = {r["id"]: r["resolved"] for r in pkg.relationships(sp) if not r["external"]}
        modified = False

        # 1. Scrub any accidental middle-dot characters inside <a:t>
        for t_el in root.findall(".//a:t", NS):
            if t_el.text and ("\u00b7" in t_el.text or "\u00b7" in t_el.text):
                if auto_repair:
                    t_el.text = t_el.text.replace("\u00b7", " | ").replace("\u00b7", " | ")
                    middle_dots_scrubbed += 1
                    modified = True

        # 2. Check leaks
        joined = "".join(t.text or "" for t in root.findall(".//a:t", NS))
        for tok in FORBIDDEN_LEAKS:
            if tok.lower() in joined.lower():
                leaks_found.append({"slide": s_idx, "token": tok})

        # 3. Contrast & Overflow checks per <p:sp>
        if tree is not None:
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
                own_fill = _shape_fill_hex(sp_node)
                bg_hex = _backdrop_for_shape(pkg, sp, tree, sp_node, stage_bg, rel_map)
                is_chroma_badge = False
                if own_fill is not None and bg_hex.upper() != palette.card_bg.upper():
                    br, bg_c, bb = int(bg_hex[0:2], 16), int(bg_hex[2:4], 16), int(bg_hex[4:6], 16)
                    is_chroma_badge = (max(br, bg_c, bb) - min(br, bg_c, bb)) >= 60
                if auto_repair:
                    rep_cnt = enforce_text_contrast(
                        sp_node, bg_hex, palette, min_ratio=3.6 if is_chroma_badge else 4.5
                    )
                    if rep_cnt:
                        contrast_repairs += rep_cnt
                        modified = True

                for rpr in tx.findall(".//a:r/a:rPr", NS):
                    sz_raw = rpr.get("sz", "1200")
                    sz_pt = int(sz_raw) / 100.0 if sz_raw.isdigit() else 12.0
                    min_r = (
                        3.0
                        if (sz_pt >= 18.0 or (sz_pt >= 10.5 and rpr.get("b") == "1" and (is_chroma_badge or sz_pt >= 14.0)))
                        else 4.2
                    )
                    srgb = rpr.find("a:solidFill/a:srgbClr", NS)
                    if srgb is not None:
                        eff_fg, alpha = apply_color_transforms(srgb.get("val", palette.text_main), list(srgb))
                        fg_comp = composite_over_hex(eff_fg, bg_hex, alpha)
                    else:
                        gf_stops = rpr.findall("a:gradFill/a:gsLst/a:gs/a:srgbClr", NS)
                        if not gf_stops:
                            continue
                        effs = [apply_color_transforms(el.get("val", palette.text_main), list(el)) for el in gf_stops]
                        r_avg = round(sum(int(h[0:2], 16) for h, _ in effs) / len(effs))
                        g_avg = round(sum(int(h[2:4], 16) for h, _ in effs) / len(effs))
                        b_avg = round(sum(int(h[4:6], 16) for h, _ in effs) / len(effs))
                        fg_comp = f"{r_avg:02X}{g_avg:02X}{b_avg:02X}"
                    ratio = wcag_contrast(fg_comp, bg_hex)
                    if ratio < min_r:
                        contrast_issues.append({"slide": s_idx, "ratio": round(ratio, 2), "min": min_r, "fg": fg_comp, "bg": bg_hex})
                        break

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
                        max_sz = max(int(r.get("sz", "1200")) / 100.0 for r in rprs if (r.get("sz") or "").isdigit())
                        ea = rprs[0].find("a:ea", NS)
                        fam = (ea.get("typeface") if ea is not None else None) or "Microsoft YaHei"
                        is_b = rprs[0].get("b") == "1"
                        m = measure_text(txt, fam, max_sz, iw, ih, bold=is_b, margin_in=0.0, leading=1.24)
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

        if modified:
            updates[sp] = xml_bytes(root)

        sp_cnt = sum(1 for _ in root.iter(P + "sp"))
        cxn_cnt = sum(1 for _ in root.iter(P + "cxnSp"))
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
        if t.text and ("\u00b7" in t.text or "\u00b7" in t.text)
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
        "repairs": {
            "middle_dots_scrubbed": middle_dots_scrubbed,
            "contrast_repairs": contrast_repairs,
            "overflow_repairs": overflow_repairs,
        },
        "craft_metrics": {
            "avg_vector_shapes_per_slide": avg_shapes,
            "media_part_count": media_parts,
            "package_kb": round(len(pkg.source_bytes) / 1024.0, 1),
            "slides": slide_reports,
        },
    }
    return pkg, report

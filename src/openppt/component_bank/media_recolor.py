"""Deterministic M0-M5 media taxonomy, dual-path OKLCH recoloring, and donor leak sanitizer."""
from __future__ import annotations

from copy import deepcopy
import io
import math
import posixpath
import re

from lxml import etree as ET
from PIL import Image

from ..ooxml.package import EMU, NS, Package, R, digest, local, rels_path, xml_bytes
from ..palettes import Palette, clamp_hex, hex_to_oklch, oklch_to_hex, recolor_motif_xml
from ..privacy.vendor_lexicon import SIGNATURE_LINE_RE, find_vendor_hits

M0_STAGE_BACKGROUND = "M0_stage_background"
M1_BRAND_LOGO = "M1_brand_logo"
M2_ALIEN_CUTOUT = "M2_alien_cutout"
M3_REPLACEABLE_PHOTO_SLOT = "M3_replaceable_photo_slot"
M4_ALPHA_FEATHER_SCRIM = "M4_alpha_feather_scrim"
M5_DECORATIVE_ICON = "M5_decorative_icon_or_frame"

_WALLPAPER_CACHE: dict[tuple[str, str, str, bool], bytes] = {}
_RGBA_CACHE: dict[tuple[str, str, str], bytes] = {}

# Placeholder prompts and donor-specific leftovers; template-vendor marks come from privacy.vendor_lexicon.
_DONOR_LEAKS = (
    "单击此处",
    "点击此处",
    "单击图标",
    "请输入",
    "这里输入",
    "更换文字",
    "广西民族大学",
    "高教主赛道",
    "本科创意组",
    "研究生创意组",
    "2026/",
    "/2026",
    "‹#›",
)


def _signed_hue_deg(h1: float, h2: float) -> float:
    return ((h1 - h2 + 180.0) % 360.0) - 180.0


def element_box_in(el: ET._Element) -> tuple[float, float, float, float] | None:
    """Resolve slide-space bounding box in inches across ancestor groups."""
    box_emu: tuple[float, float, float, float] | None = None
    for route in ("p:spPr/a:xfrm", "p:grpSpPr/a:xfrm", "p:xfrm"):
        xf = el.find(route, NS)
        if xf is not None:
            off, ext = xf.find("a:off", NS), xf.find("a:ext", NS)
            if off is not None and ext is not None:
                try:
                    box_emu = (
                        float(int(off.get("x"))),
                        float(int(off.get("y"))),
                        float(int(ext.get("cx"))),
                        float(int(ext.get("cy"))),
                    )
                except (TypeError, ValueError):
                    return None
                break
    if box_emu is None:
        return None
    xe, ye, we, he = box_emu
    anc = el.getparent()
    while anc is not None:
        if isinstance(anc.tag, str) and local(anc) == "grpSp":
            gxf = anc.find("p:grpSpPr/a:xfrm", NS)
            if gxf is not None:
                goff, gext = gxf.find("a:off", NS), gxf.find("a:ext", NS)
                coff, cext = gxf.find("a:chOff", NS), gxf.find("a:chExt", NS)
                if goff is not None and gext is not None and coff is not None and cext is not None:
                    try:
                        gx, gy = int(goff.get("x")), int(goff.get("y"))
                        gcx, gcy = int(gext.get("cx")), int(gext.get("cy"))
                        cx, cy = int(coff.get("x")), int(coff.get("y"))
                        ccx, ccy = int(cext.get("cx")), int(cext.get("cy"))
                        if ccx > 0 and ccy > 0:
                            sx, sy = gcx / ccx, gcy / ccy
                            xe = gx + (xe - cx) * sx
                            ye = gy + (ye - cy) * sy
                            we *= sx
                            he *= sy
                    except (TypeError, ValueError):
                        pass
        anc = anc.getparent()
    return (xe / EMU, ye / EMU, we / EMU, he / EMU)


def _nv_id_and_name(el: ET._Element) -> tuple[str | None, str]:
    for route in ("p:nvPicPr/p:cNvPr", "p:nvSpPr/p:cNvPr", "p:nvGrpSpPr/p:cNvPr"):
        nv = el.find(route, NS)
        if nv is not None:
            return nv.get("id"), nv.get("name", "")
    return None, ""


def inspect_media_blob(blob: bytes, media_part: str = "") -> dict:
    """Measure alpha distribution, chroma diversity, and hash of an embedded media payload."""
    ext = posixpath.splitext(media_part)[1].lower()
    sha = digest(blob)
    if ext in (".svg", ".emf", ".wmf"):
        return {
            "format": ext.lstrip(".").upper(),
            "has_alpha": True,
            "transparent_frac": 0.5,
            "semi_alpha_frac": 0.1,
            "solid_opaque_frac": 0.4,
            "opaque_center_frac": 0.4,
            "color_bins": 12,
            "is_vector_media": True,
            "sha256": sha,
        }
    try:
        with Image.open(io.BytesIO(blob)) as im:
            fmt = (im.format or ext.lstrip(".") or "BIN").upper()
            has_alpha_mode = im.mode in ("RGBA", "LA", "PA") or (im.mode == "P" and "transparency" in im.info)
            thumb = im.convert("RGBA").resize((48, 48), Image.Resampling.BILINEAR)
    except Exception:
        return {
            "format": ext.lstrip(".").upper(),
            "has_alpha": False,
            "transparent_frac": 0.0,
            "semi_alpha_frac": 0.0,
            "solid_opaque_frac": 1.0,
            "opaque_center_frac": 1.0,
            "color_bins": 128,
            "is_vector_media": False,
            "sha256": sha,
        }

    pixels = list(thumb.getdata())
    n = max(1, len(pixels))
    trans = 0
    semi = 0
    solid = 0
    bins: set[tuple[int, int, int]] = set()
    center_op = 0
    center_tot = 0
    for idx, (r, g, b, a) in enumerate(pixels):
        px, py = idx % 48, idx // 48
        if a < 245:
            trans += 1
        else:
            solid += 1
        if 10 <= a <= 235:
            semi += 1
        if a >= 32:
            bins.add((r // 24, g // 24, b // 24))
        if 14 <= px < 34 and 14 <= py < 34:
            center_tot += 1
            if a >= 180:
                center_op += 1
    has_alpha = has_alpha_mode and (trans / n >= 0.02)
    return {
        "format": fmt,
        "has_alpha": has_alpha,
        "transparent_frac": round(trans / n, 3),
        "semi_alpha_frac": round(semi / n, 3),
        "solid_opaque_frac": round(solid / n, 3),
        "opaque_center_frac": round(center_op / max(1, center_tot), 3),
        "color_bins": len(bins),
        "is_vector_media": False,
        "sha256": sha,
    }


def classify_media_role(
    box_in: tuple[float, float, float, float],
    slide_w_in: float,
    slide_h_in: float,
    stats: dict,
    *,
    is_slide_bg: bool = False,
    shape_name: str = "",
    has_svg_ext: bool = False,
) -> str:
    if is_slide_bg:
        return M0_STAGE_BACKGROUND

    x, y, w, h = box_in
    area_frac = (max(0.0, w) * max(0.0, h)) / max(1e-6, slide_w_in * slide_h_in)
    has_alpha = bool(stats.get("has_alpha"))
    semi_alpha = float(stats.get("semi_alpha_frac", 0.0))
    solid_opaque = float(stats.get("solid_opaque_frac", 1.0))
    trans_frac = float(stats.get("transparent_frac", 0.0))
    color_bins = int(stats.get("color_bins", 64))
    name_low = shape_name.lower()

    if has_svg_ext or stats.get("is_vector_media"):
        if w <= 3.0 and h <= 1.2 and (y <= 1.15 or x >= slide_w_in - 3.4):
            return M1_BRAND_LOGO
        return M5_DECORATIVE_ICON

    if x <= -0.15 and y <= -0.15 and w >= slide_w_in * 0.90 and h >= slide_h_in * 0.90 and not has_alpha:
        return M0_STAGE_BACKGROUND
    if not has_alpha and area_frac >= 0.72 and w >= slide_w_in * 0.85:
        return M0_STAGE_BACKGROUND
    if "logo" in name_low or "校徽" in name_low or "大赛" in name_low:
        return M1_BRAND_LOGO

    in_corner = (y <= 1.10 and (x <= 3.2 or x + w >= slide_w_in - 3.6)) or (
        y >= slide_h_in - 0.95 and (x <= 2.6 or x + w >= slide_w_in - 2.6)
    )
    if in_corner and w <= 3.6 and h <= 1.15:
        return M1_BRAND_LOGO

    # Repeating or corner thin alpha HUD/glow frames
    if has_alpha:
        if (w >= slide_w_in * 0.65 and h <= 1.95 and (y <= 1.85 or y + h >= slide_h_in - 1.65)):
            return M4_ALPHA_FEATHER_SCRIM
        if area_frac >= 0.35 and (semi_alpha >= 0.14 or solid_opaque <= 0.30):
            return M4_ALPHA_FEATHER_SCRIM
        # 3D crystal pedestals, metallic corner rings, HUD card borders
        if color_bins <= 26 or h <= 2.4 or trans_frac >= 0.38:
            return M5_DECORATIVE_ICON
        if area_frac >= 0.075 and w >= 2.2 and h >= 2.0 and float(stats.get("opaque_center_frac", 0.0)) >= 0.50:
            return M2_ALIEN_CUTOUT
        return M5_DECORATIVE_ICON

    if w <= 0.85 and h <= 0.85 and color_bins <= 24:
        return M5_DECORATIVE_ICON
    if area_frac >= 0.032 and w >= 1.25 and h >= 1.05:
        return M3_REPLACEABLE_PHOTO_SLOT
    return M5_DECORATIVE_ICON


def deck_consensus_logo_hashes(pkg: Package) -> set[str]:
    slides = pkg.slides()
    if len(slides) < 3:
        return set()
    sw_e, sh_e = pkg.slide_size_emu()
    sw, sh = sw_e / EMU, sh_e / EMU
    sha_slides: dict[str, set[str]] = {}
    for sp in slides:
        rmap = {r["id"]: r["resolved"] for r in pkg.relationships(sp) if not r["external"]}
        sroot = pkg.xml(sp)
        for pic in sroot.findall(".//p:pic", NS):
            box = element_box_in(pic)
            if not box:
                continue
            bx, by, bw, bh = box
            if bw > 4.2 or bh > 1.8:
                continue
            if not (by <= 1.3 or by >= sh - 1.2 or bx >= sw - 3.8):
                continue
            blip = pic.find(".//a:blip", NS)
            if blip is None:
                continue
            mp = rmap.get(blip.get(R + "embed", ""))
            if mp and mp in pkg.parts:
                sha = digest(pkg.parts[mp])
                sha_slides.setdefault(sha, set()).add(sp)
    thresh = max(3, round(len(slides) * 0.28))
    return {sha for sha, ss in sha_slides.items() if len(ss) >= thresh}


def classify_slide_media(
    pkg: Package,
    slide_part: str,
    *,
    consensus_logo_hashes: set[str] | None = None,
) -> list[dict]:
    sw_e, sh_e = pkg.slide_size_emu()
    sw, sh = sw_e / EMU, sh_e / EMU
    rmap = {r["id"]: r["resolved"] for r in pkg.relationships(slide_part) if not r["external"]}
    sroot = pkg.xml(slide_part)
    logo_hashes = consensus_logo_hashes if consensus_logo_hashes is not None else set()
    items: list[dict] = []

    bg_blip = sroot.find("p:cSld/p:bg//a:blipFill/a:blip", NS)
    if bg_blip is not None:
        rid = bg_blip.get(R + "embed", "")
        mp = rmap.get(rid)
        if mp and mp in pkg.parts:
            st = inspect_media_blob(pkg.parts[mp], mp)
            items.append({
                "role": M0_STAGE_BACKGROUND,
                "element": bg_blip,
                "shape_id": None,
                "media_part": mp,
                "box_in": (0.0, 0.0, sw, sh),
                "stats": st,
            })

    for pic in sroot.findall(".//p:pic", NS):
        sid, sname = _nv_id_and_name(pic)
        box = element_box_in(pic)
        if box is None:
            continue
        blip = pic.find("p:blipFill/a:blip", NS)
        if blip is None:
            continue
        mp = rmap.get(blip.get(R + "embed", ""))
        if not mp or mp not in pkg.parts:
            continue
        st = inspect_media_blob(pkg.parts[mp], mp)
        if st["sha256"] in logo_hashes:
            role = M1_BRAND_LOGO
        else:
            role = classify_media_role(
                box, sw, sh, st,
                is_slide_bg=False, shape_name=sname,
                has_svg_ext=mp.lower().endswith(".svg"),
            )
        items.append({
            "role": role,
            "element": pic,
            "shape_id": sid,
            "name": sname,
            "media_part": mp,
            "box_in": box,
            "stats": st,
        })
    return items


def recolor_opaque_wallpaper_blob(raw_bytes: bytes, palette: Palette) -> bytes | None:
    """Shift chromatic backdrop textures/grids to ``palette`` while preserving luminance detail."""
    key = (digest(raw_bytes)[:16], clamp_hex(palette.primary), clamp_hex(palette.accent), palette.is_dark_stage)
    if key in _WALLPAPER_CACHE:
        return _WALLPAPER_CACHE[key]
    try:
        with Image.open(io.BytesIO(raw_bytes)) as im:
            if im.mode in ("RGBA", "LA", "PA") or "transparency" in im.info:
                return None
            rgb = im.convert("RGB")
    except Exception:
        return None
    w, h = rgb.size
    if w * h == 0:
        return None

    thumb = rgb.resize((min(64, w), min(64, h)), Image.Resampling.BILINEAR)
    pxs = list(thumb.getdata())
    chrom = []
    ls_all = []
    for r, g, b in pxs:
        lv, cv, hv = hex_to_oklch(f"{r:02X}{g:02X}{b:02X}")
        ls_all.append(lv)
        if cv >= 0.032:
            chrom.append((hv, cv))
    if len(chrom) < max(6, int(len(pxs) * 0.04)):
        return None
    ls_all.sort()
    med_l = ls_all[len(ls_all) // 2]
    # Avoid flipping white paper texture into black or dark space wallpaper into pure white
    if palette.is_dark_stage and med_l > 0.62:
        return None
    if not palette.is_dark_stage and med_l < 0.42:
        return None

    best_h, best_sc = 0.0, -1.0
    for probe in range(0, 360, 12):
        sc = sum(c for hv, c in chrom if abs(_signed_hue_deg(hv, float(probe))) <= 38.0)
        if sc > best_sc:
            best_sc, best_h = sc, float(probe)

    _, tp_c, tp_h = hex_to_oklch(palette.primary)
    _, ta_c, ta_h = hex_to_oklch(palette.accent)
    src = rgb.tobytes()
    out = bytearray(len(src))
    lut: dict[int, tuple[int, int, int]] = {}
    for i in range(0, len(src), 3):
        r, g, b = src[i], src[i + 1], src[i + 2]
        ckey = ((r >> 1) << 14) | ((g >> 1) << 7) | (b >> 1)
        mapped = lut.get(ckey)
        if mapped is None:
            pl, pc, ph = hex_to_oklch(f"{r:02X}{g:02X}{b:02X}")
            if pc < 0.022:
                mapped = (r, g, b)
            else:
                use_pri = abs(_signed_hue_deg(ph, best_h)) <= 68.0
                th = tp_h if use_pri else ta_h
                tc_base = tp_c if use_pri else ta_c
                bell = max(0.35, 1.0 - 0.50 * (abs(pl - 0.48) / 0.52) ** 1.3)
                nc = min(pc * 0.92, max(tc_base, 0.075) * bell, 0.145)
                hx = oklch_to_hex(pl, nc, th)
                mapped = (int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))
            lut[ckey] = mapped
        out[i], out[i + 1], out[i + 2] = mapped
    buf = io.BytesIO()
    Image.frombytes("RGB", (w, h), bytes(out)).save(buf, format="JPEG", quality=90)
    res = buf.getvalue()
    _WALLPAPER_CACHE[key] = res
    return res


def recolor_rgba_decoration_blob(raw_bytes: bytes, palette: Palette) -> bytes | None:
    """Shift RGBA 3D pedestals, glass borders, and glow scrims into ``palette`` preserving alpha."""
    key = (digest(raw_bytes)[:16], clamp_hex(palette.primary), clamp_hex(palette.accent))
    if key in _RGBA_CACHE:
        return _RGBA_CACHE[key]
    try:
        with Image.open(io.BytesIO(raw_bytes)) as im:
            if im.mode not in ("RGBA", "LA", "PA") and "transparency" not in im.info:
                return None
            rgba = im.convert("RGBA")
    except Exception:
        return None
    w, h = rgba.size
    if w * h == 0:
        return None

    thumb = rgba.resize((min(48, w), min(48, h)), Image.Resampling.BILINEAR)
    chrom = []
    for r, g, b, a in thumb.getdata():
        if a < 24:
            continue
        _, cv, hv = hex_to_oklch(f"{r:02X}{g:02X}{b:02X}")
        if cv >= 0.045:
            chrom.append((hv, cv))
    if len(chrom) < 6:
        return None

    best_h, best_sc = 0.0, -1.0
    for probe in range(0, 360, 12):
        sc = sum(c for hv, c in chrom if abs(_signed_hue_deg(hv, float(probe))) <= 38.0)
        if sc > best_sc:
            best_sc, best_h = sc, float(probe)

    _, tp_c, tp_h = hex_to_oklch(palette.primary)
    _, ta_c, ta_h = hex_to_oklch(palette.accent)
    src = rgba.tobytes()
    out = bytearray(len(src))
    lut: dict[int, tuple[int, int, int]] = {}
    for i in range(0, len(src), 4):
        r, g, b, a = src[i], src[i + 1], src[i + 2], src[i + 3]
        if a < 6:
            out[i], out[i + 1], out[i + 2], out[i + 3] = 0, 0, 0, a
            continue
        ckey = ((r >> 1) << 14) | ((g >> 1) << 7) | (b >> 1)
        mapped = lut.get(ckey)
        if mapped is None:
            pl, pc, ph = hex_to_oklch(f"{r:02X}{g:02X}{b:02X}")
            if pc < 0.032 or (pl >= 0.88 and pc < 0.055):
                mapped = (r, g, b)
            else:
                use_pri = abs(_signed_hue_deg(ph, best_h)) <= 62.0
                th = tp_h if use_pri else ta_h
                tc = max(0.05, min(0.24, (tp_c if use_pri else ta_c) * min(1.15, pc / 0.14)))
                hx = oklch_to_hex(pl, tc, th)
                mapped = (int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16))
            lut[ckey] = mapped
        out[i], out[i + 1], out[i + 2], out[i + 3] = mapped[0], mapped[1], mapped[2], a
    buf = io.BytesIO()
    Image.frombytes("RGBA", (w, h), bytes(out)).save(buf, format="PNG", optimize=False)
    res = buf.getvalue()
    _RGBA_CACHE[key] = res
    return res


def recolor_xml_subtrees(root: ET._Element, palette: Palette) -> None:
    """Shift explicit srgbClr values across any XML slide/layout/motif root into ``palette``."""
    recolor_motif_xml(root, palette)


def strip_embedded_fonts_and_master_leaks(pkg: Package) -> Package:
    """Remove broken subsetted embedded fonts, timings, and donor watermark/logo leaks on masters/layouts."""
    changes: dict[str, bytes] = {}
    pres_root = deepcopy(pkg.xml("ppt/presentation.xml"))
    pres_dirty = False
    for tag in ("p:embeddedFontLst", "p:modifyVerifier", "p:custDataLst"):
        for el in list(pres_root.findall(tag, NS)):
            pres_root.remove(el)
            pres_dirty = True
    if pres_dirty:
        changes["ppt/presentation.xml"] = xml_bytes(pres_root)

    for part in sorted(pkg.parts):
        if not ((part.startswith("ppt/slideMasters/") or part.startswith("ppt/slideLayouts/")) and part.endswith(".xml")):
            continue
        root = deepcopy(pkg.xml(part))
        dirty = False
        for t_el in list(root.findall("p:timing", NS)):
            root.remove(t_el)
            dirty = True
        for sp in list(root.findall(".//p:sp", NS)):
            txt = "".join(t.text or "" for t in sp.findall(".//a:t", NS))
            if not txt.strip():
                continue
            ph = sp.find("p:nvSpPr/p:nvPr/p:ph", NS)
            ph_type = ph.get("type", "") if ph is not None else ""
            if (
                ph is None
                or ph_type in ("dt", "ftr", "sldNum")
                or any(pat in txt for pat in _DONOR_LEAKS)
                or find_vendor_hits(txt)
                or SIGNATURE_LINE_RE.search(txt)
            ):
                par = sp.getparent()
                if par is not None:
                    par.remove(sp)
                    dirty = True
        if part.startswith("ppt/slideLayouts/"):
            for pic in list(root.findall(".//p:pic", NS)):
                b = element_box_in(pic)
                if b and b[2] < 4.0 and b[3] < 1.5 and (b[1] <= 1.5 or b[1] >= 6.0):
                    par = pic.getparent()
                    if par is not None:
                        par.remove(pic)
                        dirty = True
        if dirty:
            changes[part] = xml_bytes(root)

    return Package(pkg.write(changes)) if changes else pkg

"""Post-build OOXML, typography, leak, image-aware contrast, and craft-density critic with surgical repair."""
from __future__ import annotations

from copy import deepcopy
import io
from pathlib import Path
import posixpath
import re
from typing import Any
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..ooxml.motif_reflow import read_box_emu
from ..ooxml.package import A_NS, C_NS, EMU, NS, P, P_NS, Package, R, R_NS, local, xml_bytes
from ..ooxml.typography import measure_text
from ..palettes import (
    Palette,
    apply_color_transforms,
    clamp_hex,
    composite_over_hex,
    enforce_text_contrast,
    get_palette,
    wcag_contrast,
)

_MDOTS = (chr(0x00B7), chr(0x30FB))
_ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
_REL_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
_REL_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
_TOC_BANNER_RE = re.compile(
    r"^(?:目录|汇报目录|汇报提纲|报告提纲|汇报答辩|目录导航|CONTENTS?|CATALOG|INDEX|AGENDA)$",
    re.IGNORECASE,
)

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


def _rect_inter_area(
    a: tuple[float, float, float, float],
    b: tuple[float, float, float, float],
) -> float:
    ix0 = max(a[0], b[0])
    iy0 = max(a[1], b[1])
    ix1 = min(a[0] + a[2], b[0] + b[2])
    iy1 = min(a[1] + a[3], b[1] + b[3])
    if ix1 <= ix0 or iy1 <= iy0:
        return 0.0
    return (ix1 - ix0) * (iy1 - iy0)


def _hex_luminance(hex_rgb: str) -> float:
    hx = str(hex_rgb or "FFFFFF").lstrip("#")
    if len(hx) != 6:
        return 1.0
    try:
        r, g, b = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
        return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0
    except Exception:
        return 1.0


def _resolve_theme_scheme(zmap: dict[str, bytes]) -> dict[str, str]:
    cmap = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
    for k, blob in zmap.items():
        if k.startswith("ppt/slideMasters/slideMaster") and k.endswith(".xml"):
            try:
                mr = ET.fromstring(blob)
                cm = mr.find(f"{{{P_NS}}}clrMap")
                if cm is not None:
                    for ak, av in cm.attrib.items():
                        cmap[ak] = av
                break
            except Exception:
                pass
    scheme: dict[str, str] = {"lt1": "FFFFFF", "dk1": "000000"}
    for k in sorted(zmap):
        if k.startswith("ppt/theme/theme") and k.endswith(".xml"):
            try:
                th = ET.fromstring(zmap[k])
                cs = th.find(f".//{{{A_NS}}}clrScheme")
                if cs is not None:
                    for ch in cs:
                        nm = ch.tag.split("}")[-1]
                        srgb = ch.find(f"{{{A_NS}}}srgbClr")
                        sysc = ch.find(f"{{{A_NS}}}sysClr")
                        if srgb is not None and srgb.get("val"):
                            scheme[nm] = srgb.get("val", "").upper()
                        elif sysc is not None and sysc.get("lastClr"):
                            scheme[nm] = sysc.get("lastClr", "").upper()
                break
            except Exception:
                pass
    for k, v in list(cmap.items()):
        if v in scheme:
            scheme[k] = scheme[v]
    return scheme


def _resolve_clr_node(node: ET._Element | None, scheme: dict[str, str]) -> tuple[str, float] | None:
    if node is None:
        return None
    srgb = node.find(f"{{{A_NS}}}srgbClr")
    if srgb is not None and srgb.get("val"):
        return apply_color_transforms(srgb.get("val", "FFFFFF"), list(srgb))
    sc = node.find(f"{{{A_NS}}}schemeClr")
    if sc is not None and sc.get("val"):
        base = scheme.get(sc.get("val", ""))
        if base:
            return apply_color_transforms(base, list(sc))
    sysc = node.find(f"{{{A_NS}}}sysClr")
    if sysc is not None and sysc.get("lastClr"):
        return apply_color_transforms(sysc.get("lastClr", "FFFFFF"), list(sysc))
    pr = node.find(f"{{{A_NS}}}prstClr")
    if pr is not None:
        val = (pr.get("val") or "").lower()
        if val == "white":
            return apply_color_transforms("FFFFFF", list(pr))
        if val == "black":
            return apply_color_transforms("000000", list(pr))
    return None


def _resolve_fill_container(
    container: ET._Element | None,
    scheme: dict[str, str],
    rmap: dict[str, str],
    zmap: dict[str, bytes],
) -> tuple[str, float, float] | None:
    """Return `(hex_rgb, alpha_0_1, grad_spread)` for solidFill, gradFill, or blipFill."""
    if container is None or container.find(f"{{{A_NS}}}noFill") is not None:
        return None
    sf = container.find(f"{{{A_NS}}}solidFill")
    if sf is not None:
        c = _resolve_clr_node(sf, scheme)
        return (c[0], c[1], 0.0) if c is not None else None
    stops = container.findall(f"{{{A_NS}}}gradFill/{{{A_NS}}}gsLst/{{{A_NS}}}gs")
    if stops:
        effs = [c for gs in stops if (c := _resolve_clr_node(gs, scheme)) is not None]
        if effs:
            r = round(sum(int(h[0:2], 16) for h, _ in effs) / len(effs))
            g = round(sum(int(h[2:4], 16) for h, _ in effs) / len(effs))
            b = round(sum(int(h[4:6], 16) for h, _ in effs) / len(effs))
            lums = [_hex_luminance(h) * 255.0 for h, _ in effs]
            spread = (max(lums, default=0.0) - min(lums, default=0.0)) / 8.0
            return (f"{r:02X}{g:02X}{b:02X}", sum(a for _, a in effs) / len(effs), spread)
    bf = container.find(f"{{{A_NS}}}blipFill/{{{A_NS}}}blip")
    if bf is not None:
        mp = rmap.get(bf.get(f"{{{R_NS}}}embed", ""), "")
        if mp and mp in zmap:
            try:
                with Image.open(io.BytesIO(zmap[mp])) as im:
                    arr = np.asarray(im.convert("RGBA").resize((32, 18)), dtype=np.float32)
                    a_m = float(arr[..., 3].mean() / 255.0)
                    vis = arr[..., 3] >= 32
                    if a_m > 0.1 and vis.any():
                        rm = round(float(arr[..., 0][vis].mean()))
                        gm = round(float(arr[..., 1][vis].mean()))
                        bm = round(float(arr[..., 2][vis].mean()))
                        return (f"{rm:02X}{gm:02X}{bm:02X}", a_m, 0.0)
            except Exception:
                pass
    return None


def _resolve_sp_fill(
    el: ET._Element,
    scheme: dict[str, str],
    rmap: dict[str, str],
    zmap: dict[str, bytes],
) -> tuple[str, float, float] | None:
    c = _resolve_fill_container(el.find(f"{{{P_NS}}}spPr"), scheme, rmap, zmap)
    if c is not None:
        return c
    if el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}noFill") is not None:
        return None
    st = el.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef")
    if st is not None and (st.get("idx") or "0") != "0":
        rc = _resolve_clr_node(st, scheme)
        if rc is not None:
            return (rc[0], rc[1], 0.0)
    return None


def _inspect_svg_flat_white(svg_bytes: bytes) -> float | None:
    """Return mean luminance >= 0.82 if an SVG asset is an empty bright flat box without text/images."""
    try:
        rt = ET.fromstring(svg_bytes)
        for node in rt.iter():
            ln_tag = node.tag.split("}")[-1].lower()
            if ln_tag in ("text", "image") and ("".join(node.itertext()).strip() or node.attrib):
                return None
        fill_tokens: list[str] = []
        for node in rt.iter():
            ln_tag = node.tag.split("}")[-1].lower()
            if ln_tag not in ("rect", "path", "polygon"):
                continue
            op = node.get("fill-opacity") or node.get("opacity")
            if op is not None:
                try:
                    if float(op) < 0.72:
                        continue
                except ValueError:
                    pass
            f_val = (node.get("fill") or "").strip()
            style_val = node.get("style") or ""
            m_st = re.search(r"fill\s*:\s*([^;]+)", style_val, re.IGNORECASE)
            if not f_val and m_st:
                f_val = m_st.group(1).strip()
            if f_val and f_val.lower() != "none":
                fill_tokens.append(f_val)
        for tok in fill_tokens:
            low = tok.lower()
            if low == "white":
                return 1.0
            hx = low.lstrip("#")
            if len(hx) == 3 and re.fullmatch(r"[0-9a-f]{3}", hx):
                hx = "".join(ch * 2 for ch in hx)
            if len(hx) == 6 and re.fullmatch(r"[0-9a-f]{6}", hx):
                lum = _hex_luminance(hx.upper())
                if lum >= 0.82:
                    return lum
    except Exception:
        return None
    return None


def inspect_package_visual_risks(
    pkg_or_path: Package | dict[str, bytes] | str | Path,
    *,
    contract: dict[str, Any] | None = None,
) -> list[dict[str, Any]]:
    """Detect OOXML layout/visual defects missed by basic schema validation.

    Flags:
    - `picture_occludes_text`: opaque foreground `<p:pic>` (`z_pic > z_text`) covering >=30% of a text box.
    - `orphan_empty_frame`: flat white/light empty `<p:pic>` (including SVG-blip frames) or `<p:sp>` on a dark slide.
    - `faint_low_contrast_text`: washed-out light-gray text (`lum >= 0.76`, contrast `< 1.85:1`) on a light slide.
    - `section_number_disorder`: backwards section jumps (`2.1 -> 3.1 -> 2.2`) or displaced duplicate chapter headers (`01 -> 02 -> 02`).
    """
    if isinstance(pkg_or_path, Package):
        zmap = dict(pkg_or_path.parts)
    elif isinstance(pkg_or_path, dict):
        zmap = pkg_or_path
    else:
        with zipfile.ZipFile(str(pkg_or_path), "r") as zf:
            zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}

    if "ppt/presentation.xml" not in zmap:
        return []

    from ..rewriter.slot_contract import _iter_tree_world, _rels_path, _resolve_rel, _slide_paths_and_size

    slide_parts, (sw_pt, sh_pt) = _slide_paths_and_size(zmap)
    total_slides = len(slide_parts)
    slide_area = max(1.0, sw_pt * sh_pt)
    scheme = _resolve_theme_scheme(zmap)
    scene_map = {
        int(it["slide"]): str(it.get("target_scene") or "")
        for it in ((contract.get("slide_scenes") if isinstance(contract, dict) else None) or [])
        if isinstance(it, dict) and "slide" in it
    }

    def _part_rels(part_name: str | None) -> tuple[dict[str, str], str | None, str | None]:
        if not part_name:
            return {}, None, None
        rp = _rels_path(part_name)
        if rp not in zmap:
            return {}, None, None
        rm: dict[str, str] = {}
        lay, mas = None, None
        for r in ET.fromstring(zmap[rp]):
            if r.get("TargetMode") == "External":
                continue
            tgt = _resolve_rel(part_name, r.get("Target", ""))
            rm[r.get("Id") or ""] = tgt
            if r.get("Type") == _REL_LAYOUT:
                lay = tgt
            elif r.get("Type") == _REL_MASTER:
                mas = tgt
        return rm, lay, mas

    risks: list[dict[str, Any]] = []
    toc_chapters: set[int] = set()
    sec_records: list[tuple[int, tuple[int, int], bool, str]] = []

    for s_no, sp in enumerate(slide_parts, start=1):
        rm_s, lay_p, _ = _part_rels(sp)
        rm_l, _, mas_p = _part_rels(lay_p) if lay_p and lay_p in zmap else ({}, None, None)
        rm_m, _, _ = _part_rels(mas_p) if mas_p and mas_p in zmap else ({}, None, None)

        chain: list[tuple[str, ET._Element, dict[str, str]]] = []
        if mas_p and mas_p in zmap:
            chain.append((mas_p, ET.fromstring(zmap[mas_p]), rm_m))
        if lay_p and lay_p in zmap:
            chain.append((lay_p, ET.fromstring(zmap[lay_p]), rm_l))
        rt_s = ET.fromstring(zmap[sp])
        chain.append((sp, rt_s, rm_s))

        stage_bg = scheme.get("bg1", "FFFFFF")
        for _p_c, rt_c, rm_c in chain:
            bg_el = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg")
            if bg_el is not None:
                c = _resolve_fill_container(bg_el.find(f"{{{P_NS}}}bgPr"), scheme, rm_c, zmap)
                if c:
                    stage_bg = composite_over_hex(c[0], stage_bg, c[1])
                bg_ref = bg_el.find(f"{{{P_NS}}}bgRef")
                if bg_ref is not None:
                    cr_bg = _resolve_clr_node(bg_ref, scheme)
                    if cr_bg:
                        stage_bg = composite_over_hex(cr_bg[0], stage_bg, cr_bg[1])

        all_layers: list[tuple[bool, str, ET._Element, tuple[float, float, float, float], dict[str, str]]] = []
        eff_slide_bg = stage_bg
        for p_c, rt_c, rm_c in chain:
            tr = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            if tr is None:
                continue
            is_sl = p_c == sp
            for ln, el, bx in _iter_tree_world(tr):
                if not is_sl and el.find(f".//{{{P_NS}}}ph") is not None:
                    continue
                all_layers.append((is_sl, ln, el, bx, rm_c))
                if bx[2] * bx[3] >= 0.65 * slide_area:
                    tx_chk = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip() if ln == "sp" else ""
                    if not tx_chk:
                        if ln == "sp":
                            c_sp = _resolve_sp_fill(el, scheme, rm_c, zmap)
                            if c_sp and c_sp[1] >= 0.45:
                                eff_slide_bg = composite_over_hex(c_sp[0], eff_slide_bg, c_sp[1])
                        elif ln == "pic":
                            bf = el.find(f".//{{{A_NS}}}blip")
                            mp = rm_c.get(bf.get(f"{{{R_NS}}}embed", ""), "") if bf is not None else ""
                            if mp and mp in zmap:
                                try:
                                    with Image.open(io.BytesIO(zmap[mp])) as im:
                                        arr = np.asarray(im.convert("RGBA").resize((32, 18)), dtype=np.float32)
                                        a_m = float(arr[..., 3].mean() / 255.0)
                                        vis = arr[..., 3] >= 32
                                        if a_m >= 0.45 and vis.any():
                                            rm_v = round(float(arr[..., 0][vis].mean()))
                                            gm_v = round(float(arr[..., 1][vis].mean()))
                                            bm_v = round(float(arr[..., 2][vis].mean()))
                                            eff_slide_bg = composite_over_hex(f"{rm_v:02X}{gm_v:02X}{bm_v:02X}", eff_slide_bg, a_m)
                                except Exception:
                                    pass

        bg_lum = _hex_luminance(eff_slide_bg)

        sp_tree = rt_s.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            continue

        slide_nodes = list(_iter_tree_world(sp_tree))
        text_shapes: list[tuple[int, ET._Element, tuple[float, float, float, float], str]] = []
        pic_shapes: list[tuple[int, ET._Element, tuple[float, float, float, float]]] = []
        empty_sp_shapes: list[tuple[int, ET._Element, tuple[float, float, float, float]]] = []
        graphic_boxes: list[tuple[float, float, float, float]] = []

        for z_idx, (ln, el, bx) in enumerate(slide_nodes):
            if bx[2] <= 2.0 or bx[3] <= 2.0 or bx[0] >= sw_pt - 2.0 or bx[1] >= sh_pt - 2.0:
                continue
            if ln == "sp":
                txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                if txt:
                    text_shapes.append((z_idx, el, bx, txt))
                elif el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill/{{{A_NS}}}blip") is not None:
                    pic_shapes.append((z_idx, el, bx))
                else:
                    empty_sp_shapes.append((z_idx, el, bx))
            elif ln == "pic":
                pic_shapes.append((z_idx, el, bx))
            elif ln == "graphicFrame":
                graphic_boxes.append(bx)

        # (a) picture_occludes_text
        content_pic_boxes: list[tuple[int, tuple[float, float, float, float]]] = []
        for z_pic, pel, pbx in pic_shapes:
            p_area = pbx[2] * pbx[3]
            if p_area < 1500.0:
                continue
            blip = pel.find(f".//{{{A_NS}}}blip")
            if blip is None:
                continue
            amf = blip.find(f"{{{A_NS}}}alphaModFix")
            if amf is not None and (amf.get("amt") or "").isdigit() and int(amf.get("amt", "100000")) < 75000:
                continue
            mp = rm_s.get(blip.get(f"{{{R_NS}}}embed", ""), "")
            alpha_frac = 1.0
            pic_grad = 0.0
            if mp and mp in zmap:
                try:
                    with Image.open(io.BytesIO(zmap[mp])) as im:
                        rgba = im.convert("RGBA").resize((48, 48), Image.Resampling.BILINEAR)
                        arr = np.asarray(rgba, dtype=np.float32)
                        has_alpha = im.mode in ("RGBA", "LA", "PA") or ("transparency" in im.info)
                        alpha_frac = float((arr[..., 3] < 240).mean()) if has_alpha else 0.0
                        lum_p = (0.2126 * arr[..., 0] + 0.7152 * arr[..., 1] + 0.0722 * arr[..., 2])
                        pic_grad = float(0.5 * (np.abs(np.diff(lum_p, axis=1))[:-1, :].mean() + np.abs(np.diff(lum_p, axis=0))[:, :-1].mean()))
                except Exception:
                    alpha_frac = 1.0
            if pic_grad >= 3.5:
                content_pic_boxes.append((z_pic, pbx))
            if alpha_frac >= 0.25:
                continue
            nv_pr = pel.find(f".//{{{P_NS}}}cNvPr")
            p_name = (nv_pr.get("name") if nv_pr is not None else "") or posixpath.basename(mp)
            for z_txt, _tel, tbx, ttxt in text_shapes:
                if z_pic <= z_txt or min(tbx[2], tbx[3]) < 14.0:
                    continue
                t_area = max(1.0, tbx[2] * tbx[3])
                ov_ratio = _rect_inter_area(pbx, tbx) / t_area
                if ov_ratio >= 0.30:
                    risks.append({
                        "slide": s_no,
                        "type": "picture_occludes_text",
                        "overlap_ratio": round(ov_ratio, 3),
                        "text": ttxt[:28],
                        "picture": p_name,
                        "box_pt": [round(v, 1) for v in pbx],
                        "detail": (
                            f"第 {s_no} 页上层不透明图片 ({p_name}) 遮盖了下层文本「{ttxt[:18]}」"
                            f" ({ov_ratio * 100:.0f}% 面积被遮挡)"
                        ),
                    })

        # (b) orphan_empty_frame on dark slides
        if bg_lum <= 0.32:
            def _has_interior_content(cand_box: tuple[float, float, float, float], cand_z: int) -> bool:
                c_area = max(1.0, cand_box[2] * cand_box[3])
                for _zt, _te, tbx, _tt in text_shapes:
                    t_area = max(1.0, tbx[2] * tbx[3])
                    tcx, tcy = tbx[0] + tbx[2] * 0.5, tbx[1] + tbx[3] * 0.5
                    if (cand_box[0] <= tcx <= cand_box[0] + cand_box[2] and cand_box[1] <= tcy <= cand_box[1] + cand_box[3]) or (
                        _rect_inter_area(cand_box, tbx) >= 0.15 * min(c_area, t_area)
                    ):
                        return True
                for gbx in graphic_boxes:
                    if _rect_inter_area(cand_box, gbx) >= 0.20 * min(c_area, max(1.0, gbx[2] * gbx[3])):
                        return True
                for zp_c, cpbx in content_pic_boxes:
                    if zp_c != cand_z and _rect_inter_area(cand_box, cpbx) >= 0.25 * c_area:
                        return True
                return False

            for z_pic, pel, pbx in pic_shapes:
                p_area = pbx[2] * pbx[3]
                if not (4000.0 <= p_area < 0.35 * slide_area):
                    continue
                if _has_interior_content(pbx, z_pic):
                    continue
                blip = pel.find(f".//{{{A_NS}}}blip")
                if blip is None:
                    continue
                amf = blip.find(f"{{{A_NS}}}alphaModFix")
                if amf is not None and (amf.get("amt") or "").isdigit() and int(amf.get("amt", "100000")) < 75000:
                    continue
                mp = rm_s.get(blip.get(f"{{{R_NS}}}embed", ""), "")
                svg_el = blip.find(f".//{{{_ASVG_NS}}}svgBlip")
                svg_mp = rm_s.get(svg_el.get(f"{{{R_NS}}}embed", ""), "") if svg_el is not None else ""

                mean_lum: float | None = None
                igrad: float = 99.0
                if mp and mp in zmap:
                    try:
                        with Image.open(io.BytesIO(zmap[mp])) as im:
                            rgba = im.convert("RGBA").resize((48, 48), Image.Resampling.BILINEAR)
                            arr = np.asarray(rgba, dtype=np.float32)
                            in_a = arr[6:-6, 6:-6, 3] / 255.0
                            if float(in_a.mean()) >= 0.72:
                                lum_arr = (0.2126 * arr[..., 0] + 0.7152 * arr[..., 1] + 0.0722 * arr[..., 2]) / 255.0
                                in_l = lum_arr[6:-6, 6:-6]
                                mean_lum = float(in_l.mean())
                                in_255 = in_l * 255.0
                                igrad = float(
                                    0.5
                                    * (
                                        np.abs(np.diff(in_255, axis=1))[:-1, :].mean()
                                        + np.abs(np.diff(in_255, axis=0))[:, :-1].mean()
                                    )
                                )
                    except Exception:
                        mean_lum = None
                if (mean_lum is None or mean_lum < 0.82) and svg_mp and svg_mp in zmap:
                    svg_lum = _inspect_svg_flat_white(zmap[svg_mp])
                    if svg_lum is not None:
                        mean_lum = svg_lum
                        igrad = 0.0

                if mean_lum is not None and mean_lum >= 0.82 and igrad < 2.0:
                    risks.append({
                        "slide": s_no,
                        "type": "orphan_empty_frame",
                        "box_pt": [round(v, 1) for v in pbx],
                        "mean_lum": round(mean_lum, 3),
                        "interior_grad": round(igrad, 2),
                        "detail": (
                            f"第 {s_no} 页深色背景 (lum={bg_lum:.2f}) 上残留空白高亮白框/底板 "
                            f"(area={p_area:.0f}pt2, lum={mean_lum:.2f})"
                        ),
                    })

            for z_sp, sel, sbx in empty_sp_shapes:
                s_area = sbx[2] * sbx[3]
                if not (4000.0 <= s_area < 0.35 * slide_area):
                    continue
                if _has_interior_content(sbx, z_sp):
                    continue
                sp_fill = _resolve_sp_fill(sel, scheme, rm_s, zmap)
                if sp_fill is not None and sp_fill[1] >= 0.72:
                    comp_hex = composite_over_hex(sp_fill[0], eff_slide_bg, sp_fill[1])
                    s_lum = _hex_luminance(comp_hex)
                    if s_lum >= 0.82 and sp_fill[2] < 2.0:
                        risks.append({
                            "slide": s_no,
                            "type": "orphan_empty_frame",
                            "box_pt": [round(v, 1) for v in sbx],
                            "mean_lum": round(s_lum, 3),
                            "interior_grad": round(sp_fill[2], 2),
                            "detail": (
                                f"第 {s_no} 页深色背景 (lum={bg_lum:.2f}) 上存在空白高亮浅色框 "
                                f"(area={s_area:.0f}pt2, lum={s_lum:.2f})"
                            ),
                        })

        # (c) faint_low_contrast_text on light slides
        if bg_lum >= 0.82:
            for idx_l, (is_sl, ln, el, bx, rm_c) in enumerate(all_layers):
                if not is_sl or ln != "sp":
                    continue
                if bx[2] <= 2.0 or bx[3] <= 2.0 or bx[0] >= sw_pt - 2.0 or bx[1] >= sh_pt - 2.0:
                    continue
                txt_all = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                if not txt_all:
                    continue

                tcx, tcy = bx[0] + bx[2] * 0.5, bx[1] + bx[3] * 0.5
                local_bg = stage_bg
                has_dark_backing = False
                b_area = max(1.0, bx[2] * bx[3])
                for _, bln, bel, bbx, brm in all_layers[:idx_l]:
                    covers_center = (bbx[0] - 2.0 <= tcx <= bbx[0] + bbx[2] + 2.0) and (bbx[1] - 2.0 <= tcy <= bbx[1] + bbx[3] + 2.0)
                    covers_half = _rect_inter_area(bbx, bx) >= 0.50 * b_area
                    if not (covers_center or covers_half):
                        continue
                    if bln == "sp":
                        bc = _resolve_sp_fill(bel, scheme, brm, zmap)
                        if bc and bc[1] >= 0.25:
                            comp_b = composite_over_hex(bc[0], local_bg, bc[1])
                            if covers_center:
                                local_bg = comp_b
                            elif _hex_luminance(comp_b) < 0.72:
                                has_dark_backing = True
                    elif bln == "pic" and covers_center:
                        bf = bel.find(f".//{{{A_NS}}}blip")
                        mp = brm.get(bf.get(f"{{{R_NS}}}embed", ""), "") if bf is not None else ""
                        if mp and mp in zmap:
                            try:
                                with Image.open(io.BytesIO(zmap[mp])) as im:
                                    rgba = im.convert("RGBA")
                                    px = max(0, min(rgba.width - 1, round(((tcx - bbx[0]) / max(1.0, bbx[2])) * (rgba.width - 1))))
                                    py = max(0, min(rgba.height - 1, round(((tcy - bbx[1]) / max(1.0, bbx[3])) * (rgba.height - 1))))
                                    r_p, g_p, b_p, a_p = rgba.getpixel((px, py))
                                    if a_p >= 90:
                                        local_bg = composite_over_hex(f"{r_p:02X}{g_p:02X}{b_p:02X}", local_bg, a_p / 255.0)
                            except Exception:
                                pass

                own_c = _resolve_sp_fill(el, scheme, rm_c, zmap)
                if own_c and own_c[1] >= 0.25:
                    local_bg = composite_over_hex(own_c[0], local_bg, own_c[1])
                if has_dark_backing or _hex_luminance(local_bg) < 0.72:
                    continue

                flagged_shape = False
                for p_el in el.findall(f".//{{{A_NS}}}p"):
                    if flagged_shape:
                        break
                    def_rpr = p_el.find(f"{{{A_NS}}}pPr/{{{A_NS}}}defRPr")
                    def_pt = int(def_rpr.get("sz", "1400")) / 100.0 if (def_rpr is not None and (def_rpr.get("sz") or "").isdigit()) else 14.0
                    for r_el in p_el:
                        if r_el.tag.split("}")[-1] not in ("r", "fld"):
                            continue
                        rt_txt = "".join(t.text or "" for t in r_el.findall(f"{{{A_NS}}}t")).strip()
                        if not rt_txt:
                            continue
                        rpr = r_el.find(f"{{{A_NS}}}rPr")
                        if rpr is None:
                            continue
                        sz_s = rpr.get("sz") or ""
                        pt = int(sz_s) / 100.0 if sz_s.isdigit() else def_pt
                        if pt < 11.0:
                            continue
                        fc = _resolve_clr_node(rpr.find(f"{{{A_NS}}}solidFill"), scheme)
                        if fc is not None:
                            fg_hex = composite_over_hex(fc[0], local_bg, fc[1])
                            fg_lum = _hex_luminance(fg_hex)
                            cr = wcag_contrast(fg_hex, local_bg)
                            if fg_lum >= 0.76 and cr < 1.85:
                                risks.append({
                                    "slide": s_no,
                                    "type": "faint_low_contrast_text",
                                    "text": rt_txt[:28],
                                    "fg_hex": fg_hex,
                                    "bg_hex": local_bg,
                                    "contrast_ratio": round(cr, 2),
                                    "detail": (
                                        f"第 {s_no} 页浅色背景上文字「{rt_txt[:18]}」灰字过浅 "
                                        f"(#{fg_hex}, 对比度 {cr:.2f}:1 < 1.85:1)"
                                    ),
                                })
                                flagged_shape = True
                                break

        # (d) Collect inner-slide TOC & chapter/section numbers across slides 2..N-1
        if 1 < s_no < total_slides:
            has_chart_or_tbl = rt_s.find(f".//{{{C_NS}}}chart") is not None or rt_s.find(f".//{{{A_NS}}}tbl") is not None
            sc_hint = scene_map.get(s_no, "")
            is_toc_like = (
                sc_hint == "toc"
                or (
                    not has_chart_or_tbl
                    and any(_TOC_BANNER_RE.match(re.sub(r"\s+", "", t)) for _, _, _, t in text_shapes)
                )
            )
            standalone_chapter_badges = [
                int(m_b.group(1))
                for _, _, bx_b, t_b in text_shapes
                if (m_b := re.fullmatch(r"0?([1-9])", t_b.strip())) is not None and bx_b[1] < sh_pt - 48.0
            ]
            if is_toc_like or (not has_chart_or_tbl and len(set(standalone_chapter_badges)) >= 3 and len(text_shapes) <= 14):
                for _, _, bx_t, t_t in text_shapes:
                    if bx_t[1] >= sh_pt - 48.0:
                        continue
                    st = t_t.strip()
                    m_num = re.match(r"^(?:0?([1-9])(?:\b|\s|[.|、:：-])|Ch(?:apter)?\s*0?([1-9])\b)", st, re.IGNORECASE)
                    if m_num:
                        ch_v = int(m_num.group(1) or m_num.group(2))
                        toc_chapters.add(ch_v)
                continue

            if sc_hint == "section_divider":
                continue

            top_cands = sorted(
                [
                    (round(bx_h[1] / 14.0), bx_h[0], bx_h, t_h.strip())
                    for _, _, bx_h, t_h in text_shapes
                    if bx_h[1] < 85.0 and bx_h[0] < sw_pt * 0.55 and bx_h[1] < sh_pt - 48.0
                ],
                key=lambda item: (item[0], item[1]),
            )
            top_single_digits = {
                int(m_d.group(1))
                for _, _, _, st_d in top_cands
                if (m_d := re.fullmatch(r"0?([1-9])", st_d)) is not None
            }
            for _yb, _xb, _bxh, st in top_cands:
                m_sub = re.match(r"^([1-9])\.([1-9])(?:\b|\s|(?=[一-龥A-Za-z]))", st)
                if m_sub:
                    sec_records.append((s_no, (int(m_sub.group(1)), int(m_sub.group(2))), True, st[:24]))
                    break
                m_ch = re.match(r"^0?([1-9])(?:(?:\s+|、|\.\s*(?!\d)|[|｜:：-])\s*(?=\S)|$)", st)
                if m_ch:
                    if re.fullmatch(r"0?[1-9]", st) and len(top_single_digits) >= 3:
                        continue
                    sec_records.append((s_no, (int(m_ch.group(1)), 0), False, st[:24]))
                    break

    # Evaluate section_number_disorder across collected inner content slides
    if len(sec_records) >= 2:
        seen_chapters = {rec[1][0] for rec in sec_records}
        any_sub = any(rec[2] for rec in sec_records)

        def _fmt_sec(num_t: tuple[int, int], has_sub_flag: bool) -> str:
            return f"{num_t[0]}.{num_t[1]}" if has_sub_flag else f"{num_t[0]:02d}"

        max_seen = sec_records[0][1]
        for idx_r in range(1, len(sec_records)):
            prev_s, prev_t, prev_sub, _prev_lbl = sec_records[idx_r - 1]
            cur_s, cur_t, cur_sub, _cur_lbl = sec_records[idx_r]
            if cur_t < prev_t or cur_t < max_seen:
                ref_t = prev_t if cur_t < prev_t else max_seen
                ref_sub = prev_sub if cur_t < prev_t else any_sub
                risks.append({
                    "slide": cur_s,
                    "type": "section_number_disorder",
                    "previous": _fmt_sec(ref_t, ref_sub),
                    "current": _fmt_sec(cur_t, cur_sub),
                    "detail": (
                        f"第 {cur_s} 页章节编号出现倒序回退 "
                        f"({_fmt_sec(ref_t, ref_sub)} -> {_fmt_sec(cur_t, cur_sub)})"
                    ),
                })
            elif cur_sub and prev_sub and cur_t == prev_t:
                risks.append({
                    "slide": cur_s,
                    "type": "section_number_disorder",
                    "previous": _fmt_sec(prev_t, prev_sub),
                    "current": _fmt_sec(cur_t, cur_sub),
                    "detail": f"第 {prev_s} 页与第 {cur_s} 页重复使用相同子章节号 {_fmt_sec(cur_t, cur_sub)}",
                })
            elif not cur_sub and not prev_sub and cur_t[0] == prev_t[0]:
                missing_toc = sorted(toc_chapters - seen_chapters) if len(toc_chapters) >= 2 else []
                displaced_no_toc = (
                    not any_sub
                    and len(seen_chapters) >= 2
                    and len(sec_records) <= 6
                    and (cur_t[0] + 1) not in seen_chapters
                )
                if missing_toc or displaced_no_toc:
                    miss_note = f"，且目录章节 {missing_toc} 缺失" if missing_toc else ""
                    risks.append({
                        "slide": cur_s,
                        "type": "section_number_disorder",
                        "previous": _fmt_sec(prev_t, False),
                        "current": _fmt_sec(cur_t, False),
                        "detail": (
                            f"第 {cur_s} 页与前页重复章节号 {_fmt_sec(cur_t, False)}（无子编号区分{miss_note}）"
                        ),
                    })
            if cur_t > max_seen:
                max_seen = cur_t

    return risks


def audit_and_repair_package(
    pkg: Package,
    palette: Palette,
    *,
    auto_repair: bool = True,
    contract: dict[str, Any] | None = None,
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
            if t_el.text and any(md in t_el.text for md in _MDOTS):
                if auto_repair:
                    cleaned_t = t_el.text
                    for md in _MDOTS:
                        cleaned_t = cleaned_t.replace(md, " | ")
                    t_el.text = cleaned_t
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
                        def_rprs = tx.findall(".//a:pPr/a:defRPr", NS)
                        def_sz = max(
                            (int(dr.get("sz", "1200")) / 100.0 for dr in def_rprs if (dr.get("sz") or "").isdigit()),
                            default=12.0,
                        )
                        max_sz = max(
                            (int(r.get("sz", "1200")) / 100.0 for r in rprs if (r.get("sz") or "").isdigit()),
                            default=def_sz,
                        )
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
        if t.text and any(md in t.text for md in _MDOTS)
    )
    visual_risks = inspect_package_visual_risks(pkg, contract=contract)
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
        "layout_warnings": list(visual_risks),
        "visual_risks": list(visual_risks),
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


def audit_pptx(
    pptx_path: str | Path | Package,
    *,
    palette: Palette | str | None = None,
    mode: str = "scientific",
    auto_repair: bool = False,
    contract: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Run full standalone OOXML + visual-risk audit on a `.pptx` file or `Package`."""
    pkg = pptx_path if isinstance(pptx_path, Package) else Package(Path(pptx_path).read_bytes())
    if isinstance(palette, Palette):
        pal = palette
    else:
        pal_name = ("neon_blue" if mode == "flagship_3d" else "nsfc_navy") if palette in (None, "", "auto") else str(palette)
        pal = get_palette(pal_name, mode=mode)
    _, report = audit_and_repair_package(pkg, pal, auto_repair=auto_repair, contract=contract)
    return report

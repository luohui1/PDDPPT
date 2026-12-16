"""Low-level ECMA-376 OOXML DrawingML shape, connector, rich-text, and OPC package builders."""
from __future__ import annotations

import io
import posixpath
import re

from lxml import etree as ET
from PIL import Image

from .cascade import RPR_ORDER, insert_ordered
from .package import A, CT, EMU, NS, P, Package, R, REL, SLIDE_H_EMU, SLIDE_W_EMU, digest, pack_parts, xml_bytes
from .typography import fit_font_size, substitute_cjk_or_latin_font
from ..palettes import Palette, clamp_hex

_HIGHLIGHT_RE = re.compile(
    r"(\*\*[^*]+\*\*|\d+(?:[.,]\d+)?\s*(?:%|倍|万|亿|亿元|万元|项\+|项|个|年|天|小时|nm|um|μm|mm|cm|m|km|℃|dB|Hz|GHz|THz|Tbps|Gbps|kW|MW|kV|ms|ns|ps|mJ|pJ|fJ|pJ/bit|fJ/bit|A))"
)


def make_shape_sp(
    shape_id: int,
    name: str,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    *,
    prst: str = "rect",
    corner_radius_in: float | None = None,
    cust_geom_el: ET._Element | None = None,
    solid_hex: str | None = None,
    solid_alpha: float = 1.0,
    grad_stops: list[tuple[int, str, float]] | None = None,
    angle_deg: float = 90.0,
    border_hex: str | None = None,
    border_pt: float = 1.0,
    border_alpha: float = 1.0,
    dash: str | None = None,
    shadow: bool = False,
    shadow_alpha: float = 0.22,
    glow_hex: str | None = None,
    glow_rad_pt: float = 8.0,
    glow_alpha: float = 0.45,
    rot_deg: float = 0.0,
) -> ET._Element:
    """Create a schema-ordered native ``<p:sp>`` element."""
    sp = ET.Element(P + "sp")
    nv = ET.SubElement(sp, P + "nvSpPr")
    ET.SubElement(nv, P + "cNvPr", id=str(shape_id), name=name)
    ET.SubElement(nv, P + "cNvSpPr")
    ET.SubElement(nv, P + "nvPr")

    sp_pr = ET.SubElement(sp, P + "spPr")
    xf = ET.SubElement(sp_pr, A + "xfrm")
    if abs(rot_deg) > 0.01:
        xf.set("rot", str(round((rot_deg % 360.0) * 60000)))
    ET.SubElement(xf, A + "off", x=str(round(x_in * EMU)), y=str(round(y_in * EMU)))
    ET.SubElement(xf, A + "ext", cx=str(max(1270, round(w_in * EMU))), cy=str(max(1270, round(h_in * EMU))))

    if cust_geom_el is not None:
        sp_pr.append(cust_geom_el)
    else:
        pg = ET.SubElement(sp_pr, A + "prstGeom", prst=prst)
        av = ET.SubElement(pg, A + "avLst")
        if corner_radius_in is not None and prst in ("roundRect", "round1Rect", "round2SameRect"):
            min_side = max(0.05, min(w_in, h_in))
            adj = max(0, min(50000, round(corner_radius_in / min_side * 100000)))
            if prst == "round2SameRect":
                ET.SubElement(av, A + "gd", name="adj1", fmla=f"val {adj}")
                ET.SubElement(av, A + "gd", name="adj2", fmla="val 0")
            else:
                ET.SubElement(av, A + "gd", name="adj", fmla=f"val {adj}")

    if grad_stops:
        gf = ET.SubElement(sp_pr, A + "gradFill", flip="none", rotWithShape="1")
        gs_lst = ET.SubElement(gf, A + "gsLst")
        for pos, hex_c, alpha in grad_stops:
            gs = ET.SubElement(gs_lst, A + "gs", pos=str(max(0, min(100000, pos))))
            clr = ET.SubElement(gs, A + "srgbClr", val=clamp_hex(hex_c))
            if alpha < 0.999:
                ET.SubElement(clr, A + "alpha", val=str(max(0, min(100000, round(alpha * 100000)))))
        ET.SubElement(gf, A + "lin", ang=str(round((angle_deg % 360.0) * 60000)), scaled="1")
    elif solid_hex:
        sf = ET.SubElement(sp_pr, A + "solidFill")
        clr = ET.SubElement(sf, A + "srgbClr", val=clamp_hex(solid_hex))
        if solid_alpha < 0.999:
            ET.SubElement(clr, A + "alpha", val=str(max(0, min(100000, round(solid_alpha * 100000)))))
    else:
        ET.SubElement(sp_pr, A + "noFill")

    ln = ET.SubElement(sp_pr, A + "ln", w=str(max(3175, round(border_pt * 12700))))
    if border_hex:
        lsf = ET.SubElement(ln, A + "solidFill")
        lclr = ET.SubElement(lsf, A + "srgbClr", val=clamp_hex(border_hex))
        if border_alpha < 0.999:
            ET.SubElement(lclr, A + "alpha", val=str(max(0, min(100000, round(border_alpha * 100000)))))
        if dash:
            ET.SubElement(ln, A + "prstDash", val=dash)
    else:
        ET.SubElement(ln, A + "noFill")

    if shadow or glow_hex:
        eff = ET.SubElement(sp_pr, A + "effectLst")
        if glow_hex:
            gl = ET.SubElement(eff, A + "glow", rad=str(round(glow_rad_pt * 12700)))
            gc = ET.SubElement(gl, A + "srgbClr", val=clamp_hex(glow_hex))
            ET.SubElement(gc, A + "alpha", val=str(max(0, min(100000, round(glow_alpha * 100000)))))
        if shadow:
            sh = ET.SubElement(
                eff,
                A + "outerShdw",
                blurRad=str(round(7 * 12700)),
                dist=str(round(2.5 * 12700)),
                dir="5400000",
                rotWithShape="0",
            )
            sc = ET.SubElement(sh, A + "srgbClr", val="000000")
            ET.SubElement(sc, A + "alpha", val=str(max(0, min(100000, round(shadow_alpha * 100000)))))

    return sp


def make_custom_polygon_sp(
    shape_id: int,
    name: str,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    norm_points: list[tuple[float, float]],
    **kwargs: object,
) -> ET._Element:
    """Create a ``<p:sp>`` backed by an arbitrary normalized ``[0..1000]`` ``<a:custGeom>`` polygon."""
    cg = ET.Element(A + "custGeom")
    ET.SubElement(cg, A + "avLst")
    ET.SubElement(cg, A + "gdLst")
    ET.SubElement(cg, A + "ahLst")
    ET.SubElement(cg, A + "cxnLst")
    ET.SubElement(cg, A + "rect", l="l", t="t", r="r", b="b")
    pl = ET.SubElement(cg, A + "pathLst")
    path = ET.SubElement(pl, A + "path", w="1000", h="1000")
    for idx, (px, py) in enumerate(norm_points):
        cmd = ET.SubElement(path, A + ("moveTo" if idx == 0 else "lnTo"))
        ET.SubElement(cmd, A + "pt", x=str(round(px)), y=str(round(py)))
    ET.SubElement(path, A + "close")
    return make_shape_sp(shape_id, name, x_in, y_in, w_in, h_in, cust_geom_el=cg, **kwargs)  # type: ignore[arg-type]


def make_connector_cxn(
    shape_id: int,
    name: str,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    *,
    color_hex: str,
    width_pt: float = 1.6,
    arrow_end: bool = True,
    dash: str | None = None,
    flip_v: bool = False,
    prst: str = "straightConnector1",
    st_id: int | None = None,
    st_idx: int = 0,
    end_id: int | None = None,
    end_idx: int = 0,
) -> ET._Element:
    """Create a native ``<p:cxnSp>`` connector (optionally bound to start/end shapes)."""
    cxn = ET.Element(P + "cxnSp")
    nv = ET.SubElement(cxn, P + "nvCxnSpPr")
    ET.SubElement(nv, P + "cNvPr", id=str(shape_id), name=name)
    cnv_cxn = ET.SubElement(nv, P + "cNvCxnSpPr")
    if st_id is not None:
        ET.SubElement(cnv_cxn, A + "stCxn", id=str(st_id), idx=str(st_idx))
    if end_id is not None:
        ET.SubElement(cnv_cxn, A + "endCxn", id=str(end_id), idx=str(end_idx))
    ET.SubElement(nv, P + "nvPr")

    sp_pr = ET.SubElement(cxn, P + "spPr")
    xf_attrs = {}
    if flip_v:
        xf_attrs["flipV"] = "1"
    xf = ET.SubElement(sp_pr, A + "xfrm", **xf_attrs)
    ET.SubElement(xf, A + "off", x=str(round(x_in * EMU)), y=str(round(y_in * EMU)))
    ET.SubElement(xf, A + "ext", cx=str(max(1, round(w_in * EMU))), cy=str(max(1, round(h_in * EMU))))
    pg = ET.SubElement(sp_pr, A + "prstGeom", prst=prst)
    ET.SubElement(pg, A + "avLst")
    ln = ET.SubElement(sp_pr, A + "ln", w=str(max(6350, round(width_pt * 12700))))
    sf = ET.SubElement(ln, A + "solidFill")
    ET.SubElement(sf, A + "srgbClr", val=clamp_hex(color_hex))
    if dash:
        ET.SubElement(ln, A + "prstDash", val=dash)
    if arrow_end:
        ET.SubElement(ln, A + "tailEnd", type="triangle", w="med", len="med")
    return cxn


def attach_text_body(
    sp: ET._Element,
    paragraphs: list[str],
    *,
    font_family: str = "Microsoft YaHei",
    font_pt: float = 13.0,
    min_font_pt: float = 10.5,
    bold: bool = False,
    color_hex: str = "0F172A",
    highlight_hex: str | None = None,
    grad_text_stops: list[tuple[int, str, float]] | None = None,
    grad_text_angle_deg: float = 90.0,
    text_shadow: bool = False,
    align: str = "l",
    anchor: str = "t",
    l_ins_in: float = 0.08,
    r_ins_in: float = 0.08,
    t_ins_in: float = 0.05,
    b_ins_in: float = 0.05,
    box_in: tuple[float, float] | None = None,
    leading: float = 1.24,
    space_after_pt: float = 4.0,
    bullet_prefix: str = "",
) -> dict:
    """Attach clean Kinsoku-compliant rich text onto ``sp``, auto-fitting font size inside ``box_in``."""
    old = sp.find("p:txBody", NS)
    if old is not None:
        sp.remove(old)

    tx = ET.SubElement(sp, P + "txBody")
    ET.SubElement(
        tx,
        A + "bodyPr",
        wrap="square",
        lIns=str(round(l_ins_in * EMU)),
        rIns=str(round(r_ins_in * EMU)),
        tIns=str(round(t_ins_in * EMU)),
        bIns=str(round(b_ins_in * EMU)),
        anchor=anchor,
        rtlCol="0",
    )
    ET.SubElement(tx, A + "lstStyle")

    resolved_font, _ = substitute_cjk_or_latin_font(font_family)
    paras = [p for p in paragraphs if p is not None] or [""]
    if bullet_prefix:
        paras = [f"{bullet_prefix}{p}" if p and not p.startswith(bullet_prefix) else p for p in paras]

    fitted_pt = float(font_pt)
    fits = True
    if box_in is not None:
        bw, bh = box_in
        inner_w = max(0.15, bw - l_ins_in - r_ins_in - 0.02)
        inner_h = max(0.12, bh - t_ins_in - b_ins_in)
        plain = "\n".join(p.replace("**", "") for p in paras)
        fitted_pt, met = fit_font_size(
            plain,
            resolved_font,
            start_pt=font_pt,
            min_pt=min_font_pt,
            width_in=inner_w,
            height_in=inner_h,
            bold=bold,
            margin_in=0.0,
            leading=leading,
        )
        fits = bool(met["fits"])

    sz_str = str(round(fitted_pt * 100))
    hl_hex_clean = clamp_hex(highlight_hex) if highlight_hex else None
    base_hex = clamp_hex(color_hex)

    def _split(text: str) -> list[tuple[str, bool]]:
        if "**" in text:
            parts = re.split(r"(\*\*[^*]+\*\*)", text)
            res = []
            for p in parts:
                if not p:
                    continue
                if p.startswith("**") and p.endswith("**") and len(p) > 4:
                    res.append((p[2:-2], True))
                else:
                    res.append((p, False))
            return res or [(text, False)]
        if hl_hex_clean and len(text) > 8:
            pieces = []
            last = 0
            for m in _HIGHLIGHT_RE.finditer(text):
                if m.start() > last:
                    pieces.append((text[last:m.start()], False))
                pieces.append((m.group(0), True))
                last = m.end()
            if pieces:
                if last < len(text):
                    pieces.append((text[last:], False))
                return pieces
        return [(text, False)]

    for idx, ptxt in enumerate(paras):
        p_el = ET.SubElement(tx, A + "p")
        p_pr = ET.SubElement(
            p_el,
            A + "pPr",
            algn=align,
            eaLnBrk="1",
            latinLnBrk="0",
            hangingPunct="1",
        )
        ln_spc = ET.SubElement(p_pr, A + "lnSpc")
        ET.SubElement(ln_spc, A + "spcPct", val=str(round(leading / 1.15 * 100000)))
        if idx < len(paras) - 1 and space_after_pt > 0:
            spc_aft = ET.SubElement(p_pr, A + "spcAft")
            ET.SubElement(spc_aft, A + "spcPts", val=str(round(space_after_pt * 100)))

        for seg_txt, is_hl in _split(ptxt):
            if not seg_txt:
                continue
            r_el = ET.SubElement(p_el, A + "r")
            r_pr = ET.SubElement(r_el, A + "rPr", lang="zh-CN", sz=sz_str)
            if bold or (is_hl and hl_hex_clean):
                r_pr.set("b", "1")
            if grad_text_stops and not (is_hl and hl_hex_clean):
                gf = ET.SubElement(r_pr, A + "gradFill", flip="none", rotWithShape="1")
                gsl = ET.SubElement(gf, A + "gsLst")
                for pos, hx_g, al_g in grad_text_stops:
                    gs = ET.SubElement(gsl, A + "gs", pos=str(max(0, min(100000, pos))))
                    sc = ET.SubElement(gs, A + "srgbClr", val=clamp_hex(hx_g))
                    if al_g < 0.999:
                        ET.SubElement(sc, A + "alpha", val=str(max(0, min(100000, round(al_g * 100000)))))
                ET.SubElement(gf, A + "lin", ang=str(round((grad_text_angle_deg % 360.0) * 60000)), scaled="1")
            else:
                sf = ET.SubElement(r_pr, A + "solidFill")
                ET.SubElement(sf, A + "srgbClr", val=hl_hex_clean if (is_hl and hl_hex_clean) else base_hex)
            if text_shadow:
                eff = ET.SubElement(r_pr, A + "effectLst")
                osh = ET.SubElement(
                    eff,
                    A + "outerShdw",
                    blurRad=str(round(4.5 * 12700)),
                    dist=str(round(1.8 * 12700)),
                    dir="5400000",
                    rotWithShape="0",
                )
                sc_s = ET.SubElement(osh, A + "srgbClr", val="000000")
                ET.SubElement(sc_s, A + "alpha", val="35000")
            insert_ordered(r_pr, ET.Element(A + "latin", typeface=resolved_font), RPR_ORDER)
            insert_ordered(r_pr, ET.Element(A + "ea", typeface=resolved_font), RPR_ORDER)
            insert_ordered(r_pr, ET.Element(A + "cs", typeface=resolved_font), RPR_ORDER)
            t_el = ET.SubElement(r_el, A + "t")
            if seg_txt.startswith(" ") or seg_txt.endswith(" "):
                t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            t_el.text = seg_txt

        end_rpr = ET.SubElement(p_el, A + "endParaRPr", lang="zh-CN", sz=sz_str)
        sf_e = ET.SubElement(end_rpr, A + "solidFill")
        ET.SubElement(sf_e, A + "srgbClr", val=base_hex)
        ET.SubElement(end_rpr, A + "latin", typeface=resolved_font)
        ET.SubElement(end_rpr, A + "ea", typeface=resolved_font)

    return {"fitted_font_pt": fitted_pt, "fits": fits}


def _prepare_cover_crop_image(img_bytes: bytes, w_in: float, h_in: float, preserve_rgba: bool = False) -> tuple[bytes, str]:
    with Image.open(io.BytesIO(img_bytes)) as im:
        has_alpha = preserve_rgba or im.mode in ("RGBA", "LA", "PA") or "transparency" in im.info
        work = im.convert("RGBA" if has_alpha else "RGB")
        iw, ih = work.size
        target_ar = max(0.08, w_in / max(0.05, h_in))
        cur_ar = iw / max(1, ih)
        if not preserve_rgba and abs(cur_ar - target_ar) / target_ar > 0.03:
            if cur_ar > target_ar:
                nw = max(2, round(ih * target_ar))
                x0 = (iw - nw) // 2
                work = work.crop((x0, 0, x0 + nw, ih))
            else:
                nh = max(2, round(iw / target_ar))
                y0 = (ih - nh) // 2
                work = work.crop((0, y0, iw, y0 + nh))
        bio = io.BytesIO()
        if has_alpha:
            work.save(bio, format="PNG", optimize=False)
            return bio.getvalue(), "png"
        work.save(bio, format="JPEG", quality=92, optimize=True)
        return bio.getvalue(), "jpg"


def inject_picture_box(
    sp_tree: ET._Element,
    s_rels_root: ET._Element,
    new_parts: dict[str, bytes],
    shape_id: int,
    name: str,
    img_bytes: bytes,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    *,
    prst: str = "roundRect",
    corner_radius_in: float | None = 0.12,
    border_hex: str | None = None,
    border_pt: float = 0.9,
    border_alpha: float = 0.65,
    shadow: bool = False,
    shadow_alpha: float = 0.25,
    glow_hex: str | None = None,
    glow_rad_pt: float = 8.0,
    glow_alpha: float = 0.35,
    soft_edge_pt: float = 0.0,
    preserve_rgba: bool = False,
    insert_at: int | None = None,
    media_prefix: str = "vis",
) -> ET._Element:
    """Create a cover-cropped schema-ordered ``<p:pic>`` and register its media part."""
    payload, ext = _prepare_cover_crop_image(img_bytes, w_in, h_in, preserve_rgba=preserve_rgba)
    media_part = f"ppt/media/{media_prefix}_{digest(payload)[:12]}.{ext}"
    if media_part not in new_parts:
        new_parts[media_part] = payload

    existing_rids = {el.get("Id") for el in s_rels_root if el.get("Id")}
    r_idx = 1
    while f"rIdPic{r_idx}" in existing_rids:
        r_idx += 1
    rid = f"rIdPic{r_idx}"
    ET.SubElement(
        s_rels_root,
        REL + "Relationship",
        Id=rid,
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target=posixpath.relpath(media_part, "ppt/slides"),
    )

    pic = ET.Element(P + "pic")
    nv = ET.SubElement(pic, P + "nvPicPr")
    ET.SubElement(nv, P + "cNvPr", id=str(shape_id), name=name)
    c_nv_p = ET.SubElement(nv, P + "cNvPicPr")
    ET.SubElement(c_nv_p, A + "picLocks", noChangeAspect="1")
    ET.SubElement(nv, P + "nvPr")

    bf = ET.SubElement(pic, P + "blipFill")
    ET.SubElement(bf, A + "blip", **{R + "embed": rid})
    st = ET.SubElement(bf, A + "stretch")
    ET.SubElement(st, A + "fillRect")

    sp_pr = ET.SubElement(pic, P + "spPr")
    xf = ET.SubElement(sp_pr, A + "xfrm")
    ET.SubElement(xf, A + "off", x=str(round(x_in * EMU)), y=str(round(y_in * EMU)))
    ET.SubElement(xf, A + "ext", cx=str(max(1270, round(w_in * EMU))), cy=str(max(1270, round(h_in * EMU))))
    pg = ET.SubElement(sp_pr, A + "prstGeom", prst=prst)
    av = ET.SubElement(pg, A + "avLst")
    if corner_radius_in is not None and prst in ("roundRect", "round1Rect", "round2SameRect"):
        min_side = max(0.05, min(w_in, h_in))
        adj = max(0, min(50000, round(corner_radius_in / min_side * 100000)))
        if prst == "round2SameRect":
            ET.SubElement(av, A + "gd", name="adj1", fmla=f"val {adj}")
            ET.SubElement(av, A + "gd", name="adj2", fmla="val 0")
        else:
            ET.SubElement(av, A + "gd", name="adj", fmla=f"val {adj}")

    ln = ET.SubElement(sp_pr, A + "ln", w=str(max(3175, round(border_pt * 12700))))
    if border_hex:
        lsf = ET.SubElement(ln, A + "solidFill")
        lc = ET.SubElement(lsf, A + "srgbClr", val=clamp_hex(border_hex))
        if border_alpha < 0.999:
            ET.SubElement(lc, A + "alpha", val=str(max(0, min(100000, round(border_alpha * 100000)))))
    else:
        ET.SubElement(ln, A + "noFill")

    if shadow or glow_hex or soft_edge_pt > 0.2:
        eff = ET.SubElement(sp_pr, A + "effectLst")
        if glow_hex:
            gl = ET.SubElement(eff, A + "glow", rad=str(round(glow_rad_pt * 12700)))
            gc = ET.SubElement(gl, A + "srgbClr", val=clamp_hex(glow_hex))
            ET.SubElement(gc, A + "alpha", val=str(max(0, min(100000, round(glow_alpha * 100000)))))
        if shadow:
            sh = ET.SubElement(
                eff,
                A + "outerShdw",
                blurRad=str(round(8 * 12700)),
                dist=str(round(3 * 12700)),
                dir="5400000",
                rotWithShape="0",
            )
            sc = ET.SubElement(sh, A + "srgbClr", val="000000")
            ET.SubElement(sc, A + "alpha", val=str(max(0, min(100000, round(shadow_alpha * 100000)))))
        if soft_edge_pt > 0.2:
            ET.SubElement(eff, A + "softEdge", rad=str(round(soft_edge_pt * 12700)))

    if insert_at is not None:
        sp_tree.insert(max(0, min(len(sp_tree), insert_at)), pic)
    else:
        sp_tree.append(pic)
    return pic


def create_base_package(palette: Palette, slide_count: int, font_family: str = "Microsoft YaHei") -> Package:
    """Create a clean, minimal 16:9 OPC/PresentationML package with ``slide_count`` blank slides."""
    parts: dict[str, bytes] = {}
    resolved_font, _ = substitute_cjk_or_latin_font(font_family)

    # 1. [Content_Types].xml
    ct = ET.Element(CT + "Types", nsmap={None: NS["ct"]})
    for ext, ctype in (
        ("rels", "application/vnd.openxmlformats-package.relationships+xml"),
        ("xml", "application/xml"),
        ("png", "image/png"),
        ("jpg", "image/jpeg"),
        ("jpeg", "image/jpeg"),
        ("svg", "image/svg+xml"),
        ("xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"),
    ):
        ET.SubElement(ct, CT + "Default", Extension=ext, ContentType=ctype)
    overrides = [
        ("/ppt/presentation.xml", "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"),
        ("/ppt/slideMasters/slideMaster1.xml", "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"),
        ("/ppt/slideLayouts/slideLayout1.xml", "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"),
        ("/ppt/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml"),
        ("/ppt/tableStyles.xml", "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"),
    ]
    for i in range(1, slide_count + 1):
        overrides.append((f"/ppt/slides/slide{i}.xml", "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"))
    for p_name, c_type in overrides:
        ET.SubElement(ct, CT + "Override", PartName=p_name, ContentType=c_type)
    parts["[Content_Types].xml"] = xml_bytes(ct)

    # 2. _rels/.rels
    root_rels = ET.Element(REL + "Relationships", nsmap={None: NS["rel"]})
    ET.SubElement(
        root_rels, REL + "Relationship",
        Id="rId1",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
        Target="ppt/presentation.xml",
    )
    parts["_rels/.rels"] = xml_bytes(root_rels)

    # 3. ppt/theme/theme1.xml
    theme = ET.Element(A + "theme", nsmap={"a": NS["a"]}, name="OpenPPT")
    te = ET.SubElement(theme, A + "themeElements")
    cs = ET.SubElement(te, A + "clrScheme", name="OpenPPT")
    clr_map = {
        "dk1": palette.dark, "lt1": palette.light, "dk2": palette.text_main, "lt2": palette.stage_bg_alt,
        "accent1": palette.primary, "accent2": palette.accent, "accent3": palette.highlight,
        "accent4": palette.chart_series[3] if len(palette.chart_series) > 3 else palette.accent,
        "accent5": palette.chart_series[4] if len(palette.chart_series) > 4 else palette.primary,
        "accent6": palette.card_border, "hlink": palette.accent, "folHlink": palette.primary,
    }
    for slot, hx in clr_map.items():
        ET.SubElement(ET.SubElement(cs, A + slot), A + "srgbClr", val=clamp_hex(hx))
    fs = ET.SubElement(te, A + "fontScheme", name="OpenPPT")
    for tag in ("majorFont", "minorFont"):
        fn = ET.SubElement(fs, A + tag)
        ET.SubElement(fn, A + "latin", typeface=resolved_font)
        ET.SubElement(fn, A + "ea", typeface=resolved_font)
        ET.SubElement(fn, A + "cs", typeface=resolved_font)
    fmt = ET.SubElement(te, A + "fmtScheme", name="OpenPPT")
    f_lst = ET.SubElement(fmt, A + "fillStyleLst")
    for _ in range(3):
        ET.SubElement(ET.SubElement(f_lst, A + "solidFill"), A + "schemeClr", val="phClr")
    l_lst = ET.SubElement(fmt, A + "lnStyleLst")
    for _ in range(3):
        ET.SubElement(ET.SubElement(l_lst, A + "ln", w="9525"), A + "noFill")
    e_lst = ET.SubElement(fmt, A + "effectStyleLst")
    for _ in range(3):
        ET.SubElement(ET.SubElement(e_lst, A + "effectStyle"), A + "effectLst")
    bg_lst = ET.SubElement(fmt, A + "bgFillStyleLst")
    for _ in range(3):
        ET.SubElement(ET.SubElement(bg_lst, A + "solidFill"), A + "schemeClr", val="phClr")
    parts["ppt/theme/theme1.xml"] = xml_bytes(theme)

    # 4. slideMaster1 & slideLayout1
    sm = ET.Element(P + "sldMaster", nsmap={"p": NS["p"], "a": NS["a"], "r": NS["r"]})
    sm_csld = ET.SubElement(sm, P + "cSld")
    sm_bg = ET.SubElement(sm_csld, P + "bg")
    sm_bgpr = ET.SubElement(sm_bg, P + "bgPr")
    ET.SubElement(ET.SubElement(sm_bgpr, A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.stage_bg))
    ET.SubElement(sm_bgpr, A + "effectLst")
    sm_tree = ET.SubElement(sm_csld, P + "spTree")
    nvg = ET.SubElement(sm_tree, P + "nvGrpSpPr")
    ET.SubElement(nvg, P + "cNvPr", id="1", name="")
    ET.SubElement(nvg, P + "cNvGrpSpPr")
    ET.SubElement(nvg, P + "nvPr")
    gsp = ET.SubElement(sm_tree, P + "grpSpPr")
    xf = ET.SubElement(gsp, A + "xfrm")
    ET.SubElement(xf, A + "off", x="0", y="0")
    ET.SubElement(xf, A + "ext", cx="0", cy="0")
    ET.SubElement(xf, A + "chOff", x="0", y="0")
    ET.SubElement(xf, A + "chExt", cx="0", cy="0")
    ET.SubElement(sm, P + "clrMap", bg1="lt1", tx1="dk1", bg2="lt2", tx2="dk2",
                  accent1="accent1", accent2="accent2", accent3="accent3",
                  accent4="accent4", accent5="accent5", accent6="accent6",
                  hlink="hlink", folHlink="folHlink")
    sld_lo_lst = ET.SubElement(sm, P + "sldLayoutIdLst")
    ET.SubElement(sld_lo_lst, P + "sldLayoutId", id="2147483649", **{R + "id": "rId1"})
    tx_styles = ET.SubElement(sm, P + "txStyles")
    for ts_name in ("titleStyle", "bodyStyle", "otherStyle"):
        ts_el = ET.SubElement(tx_styles, P + ts_name)
        lvl1 = ET.SubElement(ts_el, A + "lvl1pPr", algn="l")
        def_rpr = ET.SubElement(lvl1, A + "defRPr", sz="1800")
        ET.SubElement(ET.SubElement(def_rpr, A + "solidFill"), A + "schemeClr", val="tx1")
        ET.SubElement(def_rpr, A + "latin", typeface=resolved_font)
        ET.SubElement(def_rpr, A + "ea", typeface=resolved_font)
    parts["ppt/slideMasters/slideMaster1.xml"] = xml_bytes(sm)

    sm_rels = ET.Element(REL + "Relationships", nsmap={None: NS["rel"]})
    ET.SubElement(sm_rels, REL + "Relationship", Id="rId1",
                  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
                  Target="../slideLayouts/slideLayout1.xml")
    ET.SubElement(sm_rels, REL + "Relationship", Id="rId2",
                  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
                  Target="../theme/theme1.xml")
    parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = xml_bytes(sm_rels)

    sl = ET.Element(P + "sldLayout", nsmap={"p": NS["p"], "a": NS["a"], "r": NS["r"]}, type="blank", preserve="1")
    sl_csld = ET.SubElement(sl, P + "cSld", name="Blank")
    sl_tree = ET.SubElement(sl_csld, P + "spTree")
    nvg2 = ET.SubElement(sl_tree, P + "nvGrpSpPr")
    ET.SubElement(nvg2, P + "cNvPr", id="1", name="")
    ET.SubElement(nvg2, P + "cNvGrpSpPr")
    ET.SubElement(nvg2, P + "nvPr")
    gsp2 = ET.SubElement(sl_tree, P + "grpSpPr")
    xf2 = ET.SubElement(gsp2, A + "xfrm")
    ET.SubElement(xf2, A + "off", x="0", y="0")
    ET.SubElement(xf2, A + "ext", cx="0", cy="0")
    ET.SubElement(xf2, A + "chOff", x="0", y="0")
    ET.SubElement(xf2, A + "chExt", cx="0", cy="0")
    ET.SubElement(ET.SubElement(sl, P + "clrMapOvr"), A + "masterClrMapping")
    parts["ppt/slideLayouts/slideLayout1.xml"] = xml_bytes(sl)

    sl_rels = ET.Element(REL + "Relationships", nsmap={None: NS["rel"]})
    ET.SubElement(sl_rels, REL + "Relationship", Id="rId1",
                  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster",
                  Target="../slideMasters/slideMaster1.xml")
    parts["ppt/slideLayouts/_rels/slideLayout1.xml.rels"] = xml_bytes(sl_rels)

    # 5. presentation.xml & slides
    pres = ET.Element(P + "presentation", nsmap={"p": NS["p"], "a": NS["a"], "r": NS["r"]})
    ET.SubElement(ET.SubElement(pres, P + "sldMasterIdLst"), P + "sldMasterId", id="2147483648", **{R + "id": "rId1"})
    sld_id_lst = ET.SubElement(pres, P + "sldIdLst")
    pres_rels = ET.Element(REL + "Relationships", nsmap={None: NS["rel"]})
    ET.SubElement(pres_rels, REL + "Relationship", Id="rId1",
                  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster",
                  Target="slideMasters/slideMaster1.xml")
    ET.SubElement(pres_rels, REL + "Relationship", Id="rIdTblStyles",
                  Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles",
                  Target="tableStyles.xml")
    parts["ppt/tableStyles.xml"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        b'<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        b'def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>'
    )

    for idx in range(1, slide_count + 1):
        rid = f"rId{idx + 1}"
        ET.SubElement(sld_id_lst, P + "sldId", id=str(255 + idx), **{R + "id": rid})
        ET.SubElement(pres_rels, REL + "Relationship", Id=rid,
                      Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
                      Target=f"slides/slide{idx}.xml")

        sld = ET.Element(P + "sld", nsmap={"p": NS["p"], "a": NS["a"], "r": NS["r"]})
        csld = ET.SubElement(sld, P + "cSld")
        bg = ET.SubElement(csld, P + "bg")
        bgpr = ET.SubElement(bg, P + "bgPr")
        ET.SubElement(ET.SubElement(bgpr, A + "solidFill"), A + "srgbClr", val=clamp_hex(palette.stage_bg))
        ET.SubElement(bgpr, A + "effectLst")
        tr = ET.SubElement(csld, P + "spTree")
        nvg_s = ET.SubElement(tr, P + "nvGrpSpPr")
        ET.SubElement(nvg_s, P + "cNvPr", id="1", name="")
        ET.SubElement(nvg_s, P + "cNvGrpSpPr")
        ET.SubElement(nvg_s, P + "nvPr")
        gsp_s = ET.SubElement(tr, P + "grpSpPr")
        xf_s = ET.SubElement(gsp_s, A + "xfrm")
        ET.SubElement(xf_s, A + "off", x="0", y="0")
        ET.SubElement(xf_s, A + "ext", cx="0", cy="0")
        ET.SubElement(xf_s, A + "chOff", x="0", y="0")
        ET.SubElement(xf_s, A + "chExt", cx="0", cy="0")
        ET.SubElement(ET.SubElement(sld, P + "clrMapOvr"), A + "masterClrMapping")
        parts[f"ppt/slides/slide{idx}.xml"] = xml_bytes(sld)

        srel = ET.Element(REL + "Relationships", nsmap={None: NS["rel"]})
        ET.SubElement(srel, REL + "Relationship", Id="rId1",
                      Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
                      Target="../slideLayouts/slideLayout1.xml")
        parts[f"ppt/slides/_rels/slide{idx}.xml.rels"] = xml_bytes(srel)

    ET.SubElement(pres, P + "sldSz", cx=str(SLIDE_W_EMU), cy=str(SLIDE_H_EMU))
    ET.SubElement(pres, P + "notesSz", cx=str(SLIDE_H_EMU), cy=str(SLIDE_W_EMU))
    parts["ppt/presentation.xml"] = xml_bytes(pres)
    parts["ppt/_rels/presentation.xml.rels"] = xml_bytes(pres_rels)

    return Package(pack_parts(parts))

"""Identity-space group normalization, Pin-and-Stretch aspect-locked reflow, and Kinsoku text binding."""
from __future__ import annotations

from copy import deepcopy
import math
import re

from lxml import etree as ET

from ..errors import OpenPPTError
from ..palettes import Palette, best_text_on, recolor_motif_xml
from .cascade import RPR_ORDER, insert_ordered, sanitize_transferred_subtree, unwrap_alternate_content
from .package import A, EMU, NS, P, local
from .typography import measure_text, substitute_cjk_or_latin_font

_SHAPE_TAGS = {P + k for k in ("sp", "pic", "grpSp", "cxnSp", "graphicFrame")}
_ASPECT_LOCKED_PRESETS = {
    "ellipse", "donut", "blockArc", "arc", "pie", "octagon", "hexagon",
    "pentagon", "diamond", "star4", "star5", "heart", "plus", "teardrop",
}
_CORNER_RADIUS_PRESETS = {
    "roundRect", "snip1Rect", "snip2SameRect", "snip2DiagRect",
    "snipRoundRect", "round1Rect", "round2SameRect", "round2DiagRect",
}
_WINGDINGS_BULLETS = {
    "l": "●", "n": "■", "u": "◆", "v": "❖", "p": "▪",
    "\uf06c": "●", "\uf06e": "■", "\uf075": "◆", "\uf076": "❖",
}
_HIGHLIGHT_TOKEN_RE = re.compile(
    r"(\*\*[^*]+\*\*|\d+(?:[.,]\d+)?\s*(?:%|倍|万|亿|亿元|万元|项\+|项|个|年|天|小时|nm|um|μm|mm|cm|m|km|℃|dB|Hz|GHz|THz|Tbps|Gbps|kW|MW|kV|ms|ns|ps|mJ|pJ|fJ|pJ/bit|fJ/bit|A))"
)
_CALLIGRAPHY_TOKENS = (
    "行楷", "行书", "手书", "春风", "夏行", "新手书", "风雅", "飞云", "镇魂", "尚巍", "三极",
    "毛笔", "楷体", "隶书", "草书", "书法", "Xingkai", "Slidexiaxing", "KaiTi", "MaoKen",
    "Ma Shan Zheng", "ZhiMangXing", "STXingkai", "FZShuTi", "FZXingKai",
)


def is_calligraphy_font(face: str | None) -> bool:
    if not face:
        return False
    low = face.strip().lower()
    return any(tok.lower() in low for tok in _CALLIGRAPHY_TOKENS)


def get_xfrm(el: ET._Element) -> ET._Element | None:
    for route in ("p:spPr/a:xfrm", "p:grpSpPr/a:xfrm", "p:xfrm"):
        found = el.find(route, NS)
        if found is not None:
            return found
    return None


def read_box_emu(el: ET._Element) -> tuple[int, int, int, int] | None:
    xf = get_xfrm(el)
    if xf is None:
        return None
    off, ext = xf.find("a:off", NS), xf.find("a:ext", NS)
    if off is None or ext is None:
        return None
    try:
        return (int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy")))
    except (TypeError, ValueError):
        return None


def write_box_emu(
    el: ET._Element, x: int, y: int, w: int, h: int, *, set_child_identity: bool = False
) -> None:
    xf = get_xfrm(el)
    if xf is None:
        raise OpenPPTError("GEOMETRY_UNRESOLVED", "Shape or group lacks a native a:xfrm")
    off = xf.find("a:off", NS)
    if off is None:
        off = ET.SubElement(xf, A + "off")
    ext = xf.find("a:ext", NS)
    if ext is None:
        ext = ET.SubElement(xf, A + "ext")
    off.set("x", str(int(x)))
    off.set("y", str(int(y)))
    ext.set("cx", str(max(1, int(w))))
    ext.set("cy", str(max(1, int(h))))
    if set_child_identity or local(el) == "grpSp":
        cho = xf.find("a:chOff", NS)
        if cho is None:
            cho = ET.SubElement(xf, A + "chOff")
        che = xf.find("a:chExt", NS)
        if che is None:
            che = ET.SubElement(xf, A + "chExt")
        if set_child_identity:
            cho.set("x", str(int(x)))
            cho.set("y", str(int(y)))
            che.set("cx", str(max(1, int(w))))
            che.set("cy", str(max(1, int(h))))


def _is_quarter_turn(rot_raw: str | None) -> bool:
    if not rot_raw:
        return False
    try:
        deg = (int(rot_raw) % 21600000) / 60000.0
    except ValueError:
        return False
    return (45.0 <= deg <= 135.0) or (225.0 <= deg <= 315.0)


def _scale_text_sizes(el: ET._Element, scale: float) -> None:
    if abs(scale - 1.0) <= 0.03:
        return
    for node in list(el.iter(A + "rPr")) + list(el.iter(A + "defRPr")) + list(el.iter(A + "endParaRPr")):
        sz = node.get("sz")
        if sz and sz.isdigit():
            new_sz = max(900, min(15000, round(int(sz) * scale)))
            node.set("sz", str(new_sz))


def normalize_group_to_identity_space(grp_el: ET._Element) -> ET._Element:
    """Map <p:grpSp> children from local (chOff, chExt) into 1:1 slide-EMU identity space."""
    result = deepcopy(grp_el)
    unwrap_alternate_content(result)

    def _norm(node: ET._Element, inherited_font_scale: float = 1.0) -> None:
        xf = get_xfrm(node)
        if xf is None:
            return
        off, ext = xf.find("a:off", NS), xf.find("a:ext", NS)
        cho, che = xf.find("a:chOff", NS), xf.find("a:chExt", NS)
        if off is None or ext is None:
            return
        gx, gy = int(off.get("x")), int(off.get("y"))
        gw, gh = max(1, int(ext.get("cx"))), max(1, int(ext.get("cy")))
        if cho is None or che is None:
            write_box_emu(node, gx, gy, gw, gh, set_child_identity=True)
            for child in node:
                if local(child) == "grpSp":
                    _norm(child, inherited_font_scale)
            return

        cx0, cy0 = int(cho.get("x")), int(cho.get("y"))
        cw0, ch0 = max(1, int(che.get("cx"))), max(1, int(che.get("cy")))
        sx, sy = gw / cw0, gh / ch0
        already_identity = (cx0 == gx and cy0 == gy and cw0 == gw and ch0 == gh)
        grp_rot = xf.get("rot", "0") != "0" or xf.get("flipH") in ("1", "true") or xf.get("flipV") in ("1", "true")
        font_scale = inherited_font_scale * (1.0 if (already_identity or grp_rot) else math.sqrt(sx * sy))

        if not already_identity and not grp_rot:
            for child in node:
                if not isinstance(child.tag, str) or child.tag not in _SHAPE_TAGS:
                    continue
                c_xf = get_xfrm(child)
                c_box = read_box_emu(child)
                if c_xf is None or c_box is None:
                    continue
                x, y, w, h = c_box
                center_x = gx + (x + w / 2.0 - cx0) * sx
                center_y = gy + (y + h / 2.0 - cy0) * sy
                if _is_quarter_turn(c_xf.get("rot")):
                    nw, nh = max(1, round(w * sy)), max(1, round(h * sx))
                else:
                    nw, nh = max(1, round(w * sx)), max(1, round(h * sy))
                nx, ny = round(center_x - nw / 2.0), round(center_y - nh / 2.0)
                write_box_emu(child, nx, ny, nw, nh, set_child_identity=False)
                if local(child) != "grpSp":
                    _scale_text_sizes(child, font_scale)
            write_box_emu(node, gx, gy, gw, gh, set_child_identity=True)

        for child in node:
            if local(child) == "grpSp":
                _norm(child, font_scale)
            elif already_identity and abs(inherited_font_scale - 1.0) > 0.03 and local(child) == "sp":
                _scale_text_sizes(child, inherited_font_scale)

    _norm(result, 1.0)
    return result


def pack_shapes_as_group(shapes: list[ET._Element], group_id: int, name: str = "MotifGroup") -> ET._Element:
    if not shapes:
        raise OpenPPTError("EMPTY_MOTIF_GROUP", "Cannot pack empty shape list")
    boxes = [read_box_emu(s) for s in shapes]
    valid = [b for b in boxes if b is not None]
    if len(valid) != len(shapes):
        raise OpenPPTError("GEOMETRY_UNRESOLVED", "All shapes packed into a group must have xfrm geometry")

    min_x = min(b[0] for b in valid)
    min_y = min(b[1] for b in valid)
    max_x = max(b[0] + b[2] for b in valid)
    max_y = max(b[1] + b[3] for b in valid)
    w, h = max(1, max_x - min_x), max(1, max_y - min_y)

    grp = ET.Element(P + "grpSp", nsmap={"p": NS["p"], "a": NS["a"], "r": NS["r"]})
    nv = ET.SubElement(grp, P + "nvGrpSpPr")
    ET.SubElement(nv, P + "cNvPr", id=str(group_id), name=name)
    ET.SubElement(nv, P + "cNvGrpSpPr")
    ET.SubElement(nv, P + "nvPr")
    grp_sp_pr = ET.SubElement(grp, P + "grpSpPr")
    xfrm = ET.SubElement(grp_sp_pr, A + "xfrm")
    ET.SubElement(xfrm, A + "off", x=str(min_x), y=str(min_y))
    ET.SubElement(xfrm, A + "ext", cx=str(w), cy=str(h))
    ET.SubElement(xfrm, A + "chOff", x=str(min_x), y=str(min_y))
    ET.SubElement(xfrm, A + "chExt", cx=str(w), cy=str(h))
    for s in shapes:
        grp.append(deepcopy(s))
    return grp


def is_aspect_locked_child(child: ET._Element, parent_w_emu: int, parent_h_emu: int) -> bool:
    k = local(child)
    if k not in ("sp", "pic", "grpSp"):
        return False
    box = read_box_emu(child)
    if box is None:
        return False
    _, _, cw, ch = box
    if k == "grpSp":
        if max(cw, ch) > round(1.15 * EMU) or cw >= parent_w_emu * 0.58:
            return False
        if not (0.78 <= (cw / max(1, ch)) <= 1.28):
            return False
        txt = "".join(t.text or "" for t in child.findall(".//a:t", NS)).strip()
        return len(txt) <= 4
    prst = child.find("p:spPr/a:prstGeom", NS)
    if prst is not None and prst.get("prst") in _ASPECT_LOCKED_PRESETS:
        return True
    if max(cw, ch) > round(1.15 * EMU) or cw >= parent_w_emu * 0.58:
        return False
    if not (0.78 <= (cw / max(1, ch)) <= 1.28):
        return False
    if k == "pic" or child.find("p:spPr/a:custGeom", NS) is not None:
        return True
    txt = "".join(t.text or "" for t in child.findall(".//a:t", NS)).strip()
    return len(txt) <= 4


def _is_identity_group(grp_el: ET._Element) -> bool:
    xf = get_xfrm(grp_el)
    if xf is None:
        return False
    if xf.get("rot", "0") != "0" or xf.get("flipH") in ("1", "true") or xf.get("flipV") in ("1", "true"):
        return False
    off, ext = xf.find("a:off", NS), xf.find("a:ext", NS)
    cho, che = xf.find("a:chOff", NS), xf.find("a:chExt", NS)
    if off is None or ext is None or cho is None or che is None:
        return False
    return (
        off.get("x") == cho.get("x")
        and off.get("y") == cho.get("y")
        and ext.get("cx") == che.get("cx")
        and ext.get("cy") == che.get("cy")
    )


def _uniform_transform_subtree(node: ET._Element, ox: int, oy: int, nx: int, ny: int, scale: float) -> None:
    box = read_box_emu(node)
    if box is None:
        return
    bx, by, bw, bh = box
    tcx = nx + round((bx + bw / 2.0 - ox) * scale)
    tcy = ny + round((by + bh / 2.0 - oy) * scale)
    nbw, nbh = max(1, round(bw * scale)), max(1, round(bh * scale))
    nbx, nby = round(tcx - nbw / 2.0), round(tcy - nbh / 2.0)
    is_grp = local(node) == "grpSp"
    if is_grp and not _is_identity_group(node):
        # Non-identity (rotated/flipped) groups keep their own chOff/chExt child coordinate space intact
        write_box_emu(node, nbx, nby, nbw, nbh, set_child_identity=False)
        return
    write_box_emu(node, nbx, nby, nbw, nbh, set_child_identity=is_grp)
    if is_grp:
        for sub in node:
            if isinstance(sub.tag, str) and sub.tag in _SHAPE_TAGS:
                _uniform_transform_subtree(sub, ox, oy, nx, ny, scale)


def _conserve_corner_radius(child: ET._Element, old_w: int, old_h: int, new_w: int, new_h: int) -> bool:
    prst = child.find("p:spPr/a:prstGeom", NS)
    if prst is None or prst.get("prst") not in _CORNER_RADIUS_PRESETS:
        return False
    av = prst.find("a:avLst", NS)
    if av is None:
        return False
    gds = av.findall("a:gd", NS)
    if not gds:
        return False
    old_min, new_min = max(1, min(old_w, old_h)), max(1, min(new_w, new_h))
    if abs(old_min - new_min) <= 10:
        return False
    updated = False
    for gd in gds:
        m = re.fullmatch(r"val\s+(-?\d+)", (gd.get("fmla") or "").strip())
        if m:
            new_val = max(0, min(50000, round(int(m.group(1)) * old_min / new_min)))
            gd.set("fmla", f"val {new_val}")
            updated = True
    return updated


def _pin_and_stretch_axis(c0: int, c_len: int, g0: int, g_len: int, n0: int, n_len: int) -> tuple[int, int]:
    if c_len >= 0.65 * g_len:
        pad_scale = min(1.0, n_len / max(1, g_len))
        l_pad = round((c0 - g0) * pad_scale)
        r_pad = round(((g0 + g_len) - (c0 + c_len)) * pad_scale)
        return (n0 + l_pad, max(45720, n_len - l_pad - r_pad))
    s = n_len / max(1, g_len)
    return (n0 + round((c0 - g0) * s), max(1, round(c_len * s)))


def _pin_aspect_locked_position(cx: int, cw: int, gx: int, gw: int, nx: int, nw: int, lo_t: float, hi_t: float) -> int:
    rel_c = ((cx + cw / 2.0) - gx) / max(1, gw)
    if rel_c <= lo_t:
        return nx + (cx - gx)
    if rel_c >= hi_t:
        return (nx + nw) - ((gx + gw) - (cx + cw)) - cw
    return round(nx + rel_c * nw - cw / 2.0)


def resize_motif_preserving_aspect(
    grp_el: ET._Element, target_box_emu: tuple[int, int, int, int]
) -> tuple[ET._Element, dict]:
    """Reflow a motif group to ``target_box_emu`` keeping 1:1 badges/icons & rounded corners crisp."""
    result = normalize_group_to_identity_space(grp_el)
    report = {"aspect_locked": 0, "stretched": 0, "corner_radii": 0}

    def _resize(node: ET._Element, tbox: tuple[int, int, int, int]) -> None:
        nx, ny, nw, nh = (int(tbox[0]), int(tbox[1]), max(1, int(tbox[2])), max(1, int(tbox[3])))
        g_box = read_box_emu(node)
        if g_box is None:
            raise OpenPPTError("GEOMETRY_UNRESOLVED", "Motif lacks valid a:xfrm")
        gx, gy, gw, gh = g_box
        gw, gh = max(1, gw), max(1, gh)

        for child in node:
            if not isinstance(child.tag, str) or child.tag not in _SHAPE_TAGS:
                continue
            c_box = read_box_emu(child)
            if c_box is None:
                continue
            cx, cy, cw, ch = c_box
            c_xf = get_xfrm(child)
            if is_aspect_locked_child(child, gw, gh):
                u = min(1.0, (nw * 0.85) / max(1, cw), (nh * 0.85) / max(1, ch))
                ncw, nch = max(1, round(cw * u)), max(1, round(ch * u))
                ncx = _pin_aspect_locked_position(cx, ncw, gx, gw, nx, nw, 0.32, 0.68)
                ncy = _pin_aspect_locked_position(cy, nch, gy, gh, ny, nh, 0.28, 0.72)
                if local(child) == "grpSp":
                    _uniform_transform_subtree(child, cx, cy, ncx, ncy, u)
                else:
                    write_box_emu(child, ncx, ncy, ncw, nch, set_child_identity=False)
                report["aspect_locked"] += 1
            elif local(child) == "grpSp":
                ncx, ncw = _pin_and_stretch_axis(cx, cw, gx, gw, nx, nw)
                ncy, nch = _pin_and_stretch_axis(cy, ch, gy, gh, ny, nh)
                if _is_identity_group(child):
                    _resize(child, (ncx, ncy, ncw, nch))
                else:
                    write_box_emu(child, ncx, ncy, ncw, nch, set_child_identity=False)
            else:
                if c_xf is not None and _is_quarter_turn(c_xf.get("rot")):
                    ncx_s, ncw_s = _pin_and_stretch_axis(cx + (cw - ch) // 2, ch, gx, gw, nx, nw)
                    ncy_s, nch_s = _pin_and_stretch_axis(cy + (ch - cw) // 2, cw, gy, gh, ny, nh)
                    scx, scy = ncx_s + ncw_s / 2.0, ncy_s + nch_s / 2.0
                    ncw, nch = max(1, nch_s), max(1, ncw_s)
                    ncx, ncy = round(scx - ncw / 2.0), round(scy - nch / 2.0)
                else:
                    ncx, ncw = _pin_and_stretch_axis(cx, cw, gx, gw, nx, nw)
                    ncy, nch = _pin_and_stretch_axis(cy, ch, gy, gh, ny, nh)
                write_box_emu(child, ncx, ncy, ncw, nch, set_child_identity=False)
                if _conserve_corner_radius(child, cw, ch, ncw, nch):
                    report["corner_radii"] += 1
                report["stretched"] += 1
        write_box_emu(node, nx, ny, nw, nh, set_child_identity=True)

    _resize(result, target_box_emu)
    return result, report


def _dominant_rpr(tx_body: ET._Element) -> ET._Element:
    best_rpr: ET._Element | None = None
    best_len = -1
    for r in tx_body.findall(".//a:r", NS):
        txt = (r.findtext("a:t", default="", namespaces=NS) or "").strip()
        rpr = r.find("a:rPr", NS)
        if rpr is not None and len(txt) > best_len:
            best_len = len(txt)
            best_rpr = rpr
    if best_rpr is not None:
        return deepcopy(best_rpr)
    for p in tx_body.findall("a:p", NS):
        end_rpr = p.find("a:endParaRPr", NS)
        if end_rpr is not None:
            copied = deepcopy(end_rpr)
            copied.tag = A + "rPr"
            return copied
    rpr = ET.Element(A + "rPr", lang="zh-CN", sz="1400")
    ET.SubElement(rpr, A + "latin", typeface="Microsoft YaHei")
    ET.SubElement(rpr, A + "ea", typeface="Microsoft YaHei")
    return rpr


def classify_card_slots(card_grp: ET._Element) -> dict[str, ET._Element | None]:
    """Identify badge / title / body / extra text shapes inside a card group."""
    candidates = []
    for sp in card_grp.findall(".//p:sp", NS):
        tx = sp.find("p:txBody", NS)
        if tx is None:
            continue
        txt = "".join(t.text or "" for t in tx.findall(".//a:t", NS)).strip()
        if not txt:
            continue
        box = read_box_emu(sp) or (0, 0, 1, 1)
        dom = _dominant_rpr(tx)
        sz = int(dom.get("sz", "1400")) / 100.0 if (dom.get("sz") or "").isdigit() else 14.0
        candidates.append({"sp": sp, "text": txt, "box": box, "sz": sz, "len": len(txt)})

    if not candidates:
        return {"badge": None, "title": None, "body": None, "extra": []}

    remaining = list(candidates)
    badge = None
    badge_cands = [
        c for c in remaining
        if c["text"] == "{{badge}}" or (
            c["len"] <= 4 and (re.fullmatch(r"[0-9A-Za-z①-⑩★◆●]+", c["text"]) or c["sz"] >= 16.0)
        )
    ]
    if badge_cands:
        badge_cands.sort(key=lambda c: (c["box"][1], c["box"][0]))
        badge = badge_cands[0]
        remaining.remove(badge)

    body = next((c for c in remaining if c["text"] == "{{body}}"), None)
    if body is None and remaining:
        body = max(remaining, key=lambda c: (c["len"], c["box"][1]))
    if body is not None:
        remaining.remove(body)

    title = next((c for c in remaining if c["text"] == "{{title}}"), None)
    if title is None and remaining:
        title = min(remaining, key=lambda c: (-c["sz"], c["box"][1]))
    if title is not None:
        remaining.remove(title)

    if body is None and title is not None:
        body, title = title, None

    return {
        "badge": badge["sp"] if badge else None,
        "title": title["sp"] if title else None,
        "body": body["sp"] if body else None,
        "extra": [c["sp"] for c in remaining],
    }


def _split_highlight_segments(text: str, enable_auto: bool) -> list[tuple[str, bool]]:
    if "**" in text:
        parts = re.split(r"(\*\*[^*]+\*\*)", text)
        out = []
        for p in parts:
            if not p:
                continue
            if p.startswith("**") and p.endswith("**") and len(p) > 4:
                out.append((p[2:-2], True))
            else:
                out.append((p, False))
        return out or [(text, False)]
    if enable_auto and len(text) > 8:
        pieces = []
        last = 0
        for m in _HIGHLIGHT_TOKEN_RE.finditer(text):
            if m.start() > last:
                pieces.append((text[last:m.start()], False))
            pieces.append((m.group(0), True))
            last = m.end()
        if pieces:
            if last < len(text):
                pieces.append((text[last:], False))
            return pieces
    return [(text, False)]


def bind_clean_kinsoku_text(
    sp_el: ET._Element,
    paragraphs: list[str],
    *,
    highlight_hex: str | None = None,
    box_in: tuple[float, float] | None = None,
    min_font_pt: float = 10.5,
    forbid_calligraphy: bool = False,
    clean_font_family: str = "Microsoft YaHei",
    force_font_pt: float | None = None,
    force_color_hex: str | None = None,
) -> dict:
    """Write clean Kinsoku paragraphs into ``sp_el`` with metric highlights and real glyph fitting."""
    tx_body = sp_el.find("p:txBody", NS)
    if tx_body is None:
        raise OpenPPTError("NOT_TEXT_NODE", "Shape lacks native p:txBody")
    if not paragraphs:
        paragraphs = [""]

    dom_rpr = _dominant_rpr(tx_body)
    prev_ps = tx_body.findall("a:p", NS)
    template_ppr = deepcopy(prev_ps[0].find("a:pPr", NS)) if (prev_ps and prev_ps[0].find("a:pPr", NS) is not None) else None

    body_pr = tx_body.find("a:bodyPr", NS)
    if body_pr is None:
        body_pr = ET.Element(A + "bodyPr")
        tx_body.insert(0, body_pr)
    for fit_tag in ("a:normAutofit", "a:spAutoFit"):
        for naf in list(body_pr.findall(fit_tag, NS)):
            body_pr.remove(naf)
    raw_l = int(body_pr.get("lIns", "68580")) if (body_pr.get("lIns") or "").lstrip("-").isdigit() else 68580
    if raw_l < 160000:
        body_pr.set("lIns", "68580")
    body_pr.set("rIns", "68580")
    body_pr.set("tIns", "45720")
    body_pr.set("bIns", "45720")
    if sum(len(p.replace("**", "")) for p in paragraphs) > 3:
        body_pr.set("wrap", "square")

    raw_face = None
    for tag in ("ea", "latin", "cs"):
        fn = dom_rpr.find("a:" + tag, NS)
        if fn is not None and fn.get("typeface") and not fn.get("typeface").startswith("+"):
            raw_face = fn.get("typeface")
            break
    family, _ = substitute_cjk_or_latin_font(raw_face or clean_font_family)
    if forbid_calligraphy and is_calligraphy_font(family):
        family, _ = substitute_cjk_or_latin_font(clean_font_family)
        for tag in ("latin", "ea", "cs"):
            fn = dom_rpr.find("a:" + tag, NS)
            if fn is not None:
                fn.set("typeface", family)
            else:
                insert_ordered(dom_rpr, ET.Element(A + tag, typeface=family), RPR_ORDER)

    orig_sz = force_font_pt or (int(dom_rpr.get("sz", "1400")) / 100.0 if (dom_rpr.get("sz") or "").isdigit() else 14.0)
    orig_sz = max(8.0, min(96.0, orig_sz))
    bold = dom_rpr.get("b") in ("1", "true")
    leading = 1.24
    l_ins_emu = int(body_pr.get("lIns", "68580")) if (body_pr.get("lIns") or "").lstrip("-").isdigit() else 68580
    r_ins_emu = int(body_pr.get("rIns", "68580")) if (body_pr.get("rIns") or "").lstrip("-").isdigit() else 68580
    t_ins_emu = int(body_pr.get("tIns", "45720")) if (body_pr.get("tIns") or "").lstrip("-").isdigit() else 45720
    b_ins_emu = int(body_pr.get("bIns", "45720")) if (body_pr.get("bIns") or "").lstrip("-").isdigit() else 45720

    fitted_sz = orig_sz
    fits = True
    if box_in is not None:
        w_in, h_in = box_in
        inner_w = max(0.16, w_in - (l_ins_emu + r_ins_emu) / EMU - 0.03)
        inner_h = max(0.14, h_in - (t_ins_emu + b_ins_emu) / EMU)
        plain_all = "\n".join(p.replace("**", "") for p in paragraphs)
        floor_pt = max(8.0, min(min_font_pt, orig_sz))
        cand = orig_sz
        fits = False
        while cand >= floor_pt - 1e-6:
            m = measure_text(plain_all, family, round(cand, 2), inner_w, inner_h, bold=bold, margin_in=0.0, leading=leading)
            lines = m["lines"]
            heading_wrapped = len(paragraphs) == 1 and len(plain_all) <= 14 and inner_w >= 1.8 and len(lines) > 1
            has_widow = len(lines) >= 2 and len(lines[-1].strip()) <= 1 and len(plain_all) >= 5
            if m["fits"] and not heading_wrapped and not has_widow:
                fitted_sz = round(cand, 2)
                fits = True
                break
            cand -= 0.5
        if not fits:
            fitted_sz = round(floor_pt, 2)

    if force_color_hex:
        for tag in ("solidFill", "noFill", "gradFill"):
            old = dom_rpr.find("a:" + tag, NS)
            if old is not None:
                dom_rpr.remove(old)
        sf = ET.Element(A + "solidFill")
        ET.SubElement(sf, A + "srgbClr", val=force_color_hex.strip().lstrip("#").upper())
        insert_ordered(dom_rpr, sf, RPR_ORDER)

    for old_p in prev_ps:
        tx_body.remove(old_p)

    dom_rpr.set("sz", str(round(fitted_sz * 100)))
    for tag in ("latin", "ea", "cs"):
        if dom_rpr.find("a:" + tag, NS) is None:
            insert_ordered(dom_rpr, ET.Element(A + tag, typeface=family), RPR_ORDER)

    hl_count = 0
    for idx, raw_para in enumerate(paragraphs):
        p_el = ET.SubElement(tx_body, A + "p")
        if idx < len(prev_ps) and prev_ps[idx].find("a:pPr", NS) is not None:
            p_props = deepcopy(prev_ps[idx].find("a:pPr", NS))
        elif template_ppr is not None:
            p_props = deepcopy(template_ppr)
        else:
            p_props = ET.Element(A + "pPr")
        p_props.set("eaLnBrk", "1")
        p_props.set("latinLnBrk", "0")
        p_props.set("hangingPunct", "1")
        bu_font = p_props.find("a:buFont", NS)
        bu_char = p_props.find("a:buChar", NS)
        if bu_font is not None and bu_char is not None and (bu_font.get("typeface") or "").lower().startswith("wingding"):
            mapped = _WINGDINGS_BULLETS.get(bu_char.get("char", ""))
            if mapped:
                bu_char.set("char", mapped)
                bu_font.set("typeface", family)
                for k in ("panose", "pitchFamily", "charset"):
                    bu_font.attrib.pop(k, None)
        p_el.append(p_props)

        for seg_text, is_hl in _split_highlight_segments(raw_para, enable_auto=(highlight_hex is not None)):
            if not seg_text:
                continue
            r_el = ET.SubElement(p_el, A + "r")
            rpr = deepcopy(dom_rpr)
            if is_hl and highlight_hex:
                rpr.set("b", "1")
                for t_rm in ("solidFill", "noFill", "gradFill"):
                    old = rpr.find("a:" + t_rm, NS)
                    if old is not None:
                        rpr.remove(old)
                sf = ET.Element(A + "solidFill")
                ET.SubElement(sf, A + "srgbClr", val=highlight_hex.strip().lstrip("#").upper())
                insert_ordered(rpr, sf, RPR_ORDER)
                hl_count += 1
            r_el.append(rpr)
            t_el = ET.SubElement(r_el, A + "t")
            if seg_text.startswith(" ") or seg_text.endswith(" "):
                t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            t_el.text = seg_text

        end_rpr = deepcopy(dom_rpr)
        end_rpr.tag = A + "endParaRPr"
        p_el.append(end_rpr)

    return {
        "fitted_font_pt": fitted_sz,
        "fits": fits,
        "highlights": hl_count,
    }


def _strip_data_token_attrs(el: ET._Element) -> None:
    for node in el.iter():
        if "data-token" in node.attrib:
            node.attrib.pop("data-token", None)


def instantiate_motif_grid(
    sp_tree: ET._Element,
    prototype_grp: ET._Element,
    units: list[dict],
    viewport_in: tuple[float, float, float, float],
    palette: Palette,
    *,
    columns: int | None = None,
    gap_in: float = 0.24,
    font_family: str = "Microsoft YaHei",
    min_font_pt: float = 10.5,
    start_id: int = 100,
) -> tuple[int, dict]:
    """Reflow and insert ``len(units)`` instances of ``prototype_grp`` into ``sp_tree``."""
    n = len(units)
    if n == 0:
        return start_id, {"fits": True, "min_font_pt": min_font_pt}
    cols = columns or (n if n <= 3 else (2 if n == 4 else 3))
    rows = math.ceil(n / cols)
    vx, vy, vw, vh = viewport_in
    cell_w = (vw - gap_in * max(0, cols - 1)) / cols
    cell_h = (vh - gap_in * max(0, rows - 1)) / rows

    nxt_id = start_id
    min_fitted = 99.0
    all_fit = True
    hl_color = palette.accent if palette.is_dark_stage else palette.primary
    badge_fg = best_text_on(palette.primary, light_hex=palette.light, dark_hex=palette.dark)

    for idx, unit in enumerate(units):
        r_idx = idx // cols
        c_idx = idx % cols
        cx = vx + c_idx * (cell_w + gap_in)
        cy = vy + r_idx * (cell_h + gap_in)
        tbox_emu = (round(cx * EMU), round(cy * EMU), round(cell_w * EMU), round(cell_h * EMU))

        inst = deepcopy(prototype_grp)
        sanitize_transferred_subtree(inst)
        recolor_motif_xml(inst, palette)
        _strip_data_token_attrs(inst)
        inst, _ = resize_motif_preserving_aspect(inst, tbox_emu)

        slots = classify_card_slots(inst)
        badge_txt = str(unit.get("badge") or f"{idx + 1:02d}")[:4]
        title_txt = str(unit.get("title") or "").strip()
        body_raw = unit.get("body")
        bullets = unit.get("bullets") or []
        if isinstance(bullets, list) and bullets:
            body_paras = [str(b).strip() for b in bullets if str(b).strip()]
        elif body_raw:
            body_paras = [ln.strip() for ln in str(body_raw).split("\n") if ln.strip()]
        else:
            body_paras = [""]

        if slots["badge"] is not None:
            bb = read_box_emu(slots["badge"])
            bb_in = (bb[2] / EMU, bb[3] / EMU) if bb else (0.5, 0.4)
            bind_clean_kinsoku_text(
                slots["badge"], [badge_txt], box_in=bb_in, min_font_pt=10.0,
                forbid_calligraphy=True, clean_font_family=font_family, force_color_hex=badge_fg,
            )
        if slots["title"] is not None:
            tb = read_box_emu(slots["title"])
            tb_in = (tb[2] / EMU, tb[3] / EMU) if tb else (cell_w * 0.85, 0.45)
            tr = bind_clean_kinsoku_text(
                slots["title"], [title_txt or f"要点 {idx + 1}"], box_in=tb_in, min_font_pt=12.0,
                forbid_calligraphy=True, clean_font_family=font_family, force_color_hex=palette.text_main,
            )
            min_fitted = min(min_fitted, tr["fitted_font_pt"])
            all_fit = all_fit and tr["fits"]
        if slots["body"] is not None:
            bb = read_box_emu(slots["body"])
            bb_in = (bb[2] / EMU, bb[3] / EMU) if bb else (cell_w * 0.88, cell_h * 0.55)
            br = bind_clean_kinsoku_text(
                slots["body"], body_paras, highlight_hex=hl_color, box_in=bb_in, min_font_pt=min_font_pt,
                forbid_calligraphy=True, clean_font_family=font_family, force_color_hex=palette.text_muted,
            )
            min_fitted = min(min_fitted, br["fitted_font_pt"])
            all_fit = all_fit and br["fits"]
        for ex_sp in slots["extra"]:
            par = ex_sp.getparent()
            if par is not None:
                par.remove(ex_sp)

        for cnv in inst.findall(".//p:cNvPr", NS):
            cnv.set("id", str(nxt_id))
            nxt_id += 1
        sp_tree.append(inst)

    return nxt_id, {"fits": all_fit, "min_font_pt": min_fitted if min_fitted < 99.0 else 13.0}

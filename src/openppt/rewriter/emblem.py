"""Template logos / seals on the cover, TOC and closing pages, and the spec's top-level ``"emblem"`` key.

``"emblem"``: ``"keep"`` (default) leaves the template's logo pictures; ``"hide"`` removes them (with the plain disc
drawn behind a seal); a path to an image replaces each one with that image in the same box. A logo here is what a
school / company crest looks like on a title page: a picture, or a vector group without text (a seal drawn from many
curves), near-square, 20-150 pt, in the upper part of the page or a corner. Body photos, icons in the lower half and
anything carrying text are not logos.
"""
from __future__ import annotations

from typing import Any, Callable, Iterable, Optional, Sequence

from lxml import etree as ET

from ..ooxml.package import A_NS, P_NS

Box = tuple[float, float, float, float]

EMBLEM_KEEP = "keep"
EMBLEM_HIDE = "hide"


def emblem_mode(raw: Any) -> str:
    """'keep' | 'hide' | 'path' for the spec's ``emblem`` value (missing / empty -> 'keep')."""
    val = str(raw or "").strip()
    if not val or val.lower() == EMBLEM_KEEP:
        return EMBLEM_KEEP
    if val.lower() in (EMBLEM_HIDE, "none", "remove", "off"):
        return EMBLEM_HIDE
    return "path"


def _text(el: ET._Element) -> str:
    return "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()


def _is_logo_like_element(el: ET._Element) -> bool:
    ln = el.tag.split("}")[-1]
    if el.find(f".//{{{P_NS}}}ph") is not None or _text(el):
        return False
    if ln == "pic":
        return True
    if ln == "sp":
        return el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill") is not None
    if ln == "grpSp":
        n_curves = len(el.findall(f".//{{{A_NS}}}custGeom"))
        return n_curves >= 6 or el.find(f".//{{{P_NS}}}pic") is not None
    return False


def _logo_box_ok(box: Box, sw: float, sh: float) -> bool:
    x, y, w, h = box
    if not (20.0 <= w <= 150.0 and 20.0 <= h <= 150.0):
        return False
    asp = w / max(1.0, h)
    if not 0.7 <= asp <= 1.43:
        return False
    cx, cy = x + w / 2.0, y + h / 2.0
    upper = cy <= 0.45 * sh
    corner = (cx <= 0.2 * sw or cx >= 0.8 * sw) and (cy <= 0.25 * sh or cy >= 0.8 * sh)
    return upper or corner


def _backing_disc(cands: Iterable[tuple[ET._Element, Box]], logo: Box) -> list[ET._Element]:
    """Plain shapes (no text, no picture) centred on the logo and at most 1.5x its size: the disc behind a seal."""
    lx, ly, lw, lh = logo
    lcx, lcy = lx + lw / 2.0, ly + lh / 2.0
    out: list[ET._Element] = []
    for el, (x, y, w, h) in cands:
        if el.tag.split("}")[-1] != "sp" or _text(el) or el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill") is not None:
            continue
        if not (lw * 0.98 <= w <= lw * 1.5 and lh * 0.98 <= h <= lh * 1.5):
            continue
        if abs((x + w / 2.0) - lcx) <= 0.12 * lw and abs((y + h / 2.0) - lcy) <= 0.12 * lh:
            out.append(el)
    return out


def glow_like(blob: Optional[bytes]) -> bool:
    """A soft light flare / glow sprite: most of its visible pixels are half transparent (a crest is crisp)."""
    if not blob:
        return False
    try:
        import io

        from PIL import Image

        with Image.open(io.BytesIO(blob)) as im:
            if im.mode not in ("RGBA", "LA", "PA") and "transparency" not in im.info:
                return False
            a = im.convert("RGBA").getchannel("A")
            # mild downscale only: a 128 px thumbnail blurs a crisp line-art logo into a 'soft' sprite
            a.thumbnail((512, 512))
            hist = a.histogram()
    except Exception:
        return False
    visible = sum(hist[17:])
    opaque = sum(hist[201:])
    return visible > 0 and opaque / visible < 0.35


def find_template_logos(
    top_level: Sequence[tuple[ET._Element, Box]],
    slide_size_pt: tuple[float, float],
    exclude: Optional[set[int]] = None,
    blob_of: Optional[Callable[[ET._Element], Optional[bytes]]] = None,
) -> list[dict[str, Any]]:
    """Logo-like elements among a page's top-level shapes: [{"el", "box", "backing": [els]}].

    ``top_level``: (element, world box) for each direct child of the page's shape tree; ``exclude``: ids of elements
    the filler already uses (a picture slot it filled); ``blob_of(el)``: a picture's image bytes, used to skip soft
    light flares."""
    sw, sh = slide_size_pt
    exclude = exclude or set()
    out: list[dict[str, Any]] = []
    for el, box in top_level:
        if id(el) in exclude or not _is_logo_like_element(el) or not _logo_box_ok(box, sw, sh):
            continue
        if blob_of is not None and el.tag.split("}")[-1] in ("pic", "sp") and glow_like(blob_of(el)):
            continue
        out.append({"el": el, "box": box, "backing": _backing_disc(top_level, box)})
    return out


_EMU_PER_PT = 12700.0


def top_level_boxes(sp_tree: ET._Element) -> list[tuple[str, ET._Element, Box]]:
    """(tag, element, box in pt) for each direct child of a shape tree (no group transform applies at this level)."""
    out: list[tuple[str, ET._Element, Box]] = []
    for ch in sp_tree:
        if not isinstance(ch.tag, str):
            continue
        ln = ch.tag.split("}")[-1]
        if ln in ("nvGrpSpPr", "grpSpPr", "extLst"):
            continue
        if ln == "grpSp":
            xf = ch.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
        elif ln == "graphicFrame":
            xf = ch.find(f"{{{P_NS}}}xfrm")
        else:
            xf = ch.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
        off = xf.find(f"{{{A_NS}}}off") if xf is not None else None
        ext = xf.find(f"{{{A_NS}}}ext") if xf is not None else None
        if off is None or ext is None:
            continue
        out.append((ln, ch, (
            int(off.get("x", "0") or 0) / _EMU_PER_PT, int(off.get("y", "0") or 0) / _EMU_PER_PT,
            int(ext.get("cx", "0") or 0) / _EMU_PER_PT, int(ext.get("cy", "0") or 0) / _EMU_PER_PT,
        )))
    return out


def _union(a: Box, b: Box) -> Box:
    x0, y0 = min(a[0], b[0]), min(a[1], b[1])
    x1, y1 = max(a[0] + a[2], b[0] + b[2]), max(a[1] + a[3], b[1] + b[3])
    return (x0, y0, x1 - x0, y1 - y0)


def _same_position(a: Box, b: Box) -> bool:
    ix = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    iy = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    if ix <= 0 or iy <= 0:
        return False
    return ix * iy >= 0.3 * min(a[2] * a[3], b[2] * b[3])


def _collapse_to_groups(members: list[ET._Element]) -> list[ET._Element]:
    """Replace the pieces of a group by the group itself when every leaf of that group is a piece (no empty
    group shells left behind)."""
    ids = {id(m) for m in members}
    out: list[ET._Element] = []
    for m in members:
        top = m
        par = m.getparent()
        while par is not None and par.tag.split("}")[-1] == "grpSp":
            leaves = [d for d in par.iter() if isinstance(d.tag, str) and d.tag.split("}")[-1] in ("sp", "pic", "cxnSp", "graphicFrame")]
            if leaves and all(id(d) in ids for d in leaves):
                top = par
                par = par.getparent()
            else:
                break
        if all(top is not o for o in out) and not any(_is_ancestor(o, top) for o in out):
            out = [o for o in out if not _is_ancestor(top, o)]
            out.append(top)
    return out


def _is_ancestor(anc: ET._Element, el: ET._Element) -> bool:
    par = el.getparent()
    while par is not None:
        if par is anc:
            return True
        par = par.getparent()
    return False


def _tick_ring(seal_box: Box, leaves: Sequence[tuple[str, ET._Element, Box]]) -> bool:
    """A dial / hologram ring: the small shapes around the round are mostly straight tick lines, not seal lettering
    (D016's cover platform). Deleting it would strip a designed decoration, so the rewriter leaves it."""
    n_line = n_small = 0
    for ln, el, bx in leaves:
        if ln not in ("sp", "cxnSp") or max(bx[2], bx[3]) > 30.0 or _text(el):
            continue
        if not (seal_box[0] - 2 <= bx[0] and bx[0] + bx[2] <= seal_box[0] + seal_box[2] + 2
                and seal_box[1] - 2 <= bx[1] and bx[1] + bx[3] <= seal_box[1] + seal_box[3] + 2):
            continue
        n_small += 1
        pg = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}prstGeom")
        if ln == "cxnSp" or (pg is not None and str(pg.get("prst") or "") in ("line", "straightConnector1")):
            n_line += 1
    return n_small > 0 and n_line >= 0.5 * n_small


def blob_digest(blob: Optional[bytes]) -> Optional[str]:
    if not blob:
        return None
    import hashlib  # noqa: PLC0415

    return hashlib.sha1(blob).hexdigest()


def running_corner_marks(
    zmap: dict[str, bytes], slide_size_pt: tuple[float, float],
) -> set[str]:
    """Digests of the pictures slide layouts / masters print in a top corner of every page using them: the
    template's running institutional mark ('复旦大学' lockup at the top right of each content page). A cover or
    closing picture with the same image is that institution's logo whatever its size, role or name."""
    sw, sh = slide_size_pt
    out: set[str] = set()
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    for part, blob in list(zmap.items()):
        if not (part.startswith(("ppt/slideLayouts/slideLayout", "ppt/slideMasters/slideMaster")) and part.endswith(".xml")):
            continue
        rels_p = part.rsplit("/", 1)[0] + "/_rels/" + part.rsplit("/", 1)[1] + ".rels"
        try:
            root = ET.fromstring(blob)
            rels = {r.get("Id"): r.get("Target") or "" for r in ET.fromstring(zmap[rels_p])} if rels_p in zmap else {}
        except Exception:  # noqa: BLE001 - an unreadable part only means no mark from it
            continue
        for pic in root.iter(f"{{{P_NS}}}pic"):
            if pic.find(f".//{{{P_NS}}}ph") is not None:
                continue
            off, ext = pic.find(f".//{{{A_NS}}}off"), pic.find(f".//{{{A_NS}}}ext[@cx]")
            blip = pic.find(f".//{{{A_NS}}}blip")
            if off is None or ext is None or blip is None:
                continue
            x, y = int(off.get("x", "0") or 0) / _EMU_PER_PT, int(off.get("y", "0") or 0) / _EMU_PER_PT
            w, h = int(ext.get("cx", "0") or 0) / _EMU_PER_PT, int(ext.get("cy", "0") or 0) / _EMU_PER_PT
            if not (10.0 <= h and 10.0 <= w and w * h <= 0.03 * sw * sh and y <= 0.12 * sh):
                continue
            if not (x <= 0.25 * sw or x + w >= 0.75 * sw):
                continue
            tgt = rels.get(blip.get(f"{{{r_ns}}}embed") or "")
            if not tgt:
                continue
            import posixpath  # noqa: PLC0415

            media = posixpath.normpath(posixpath.join(posixpath.dirname(part), tgt))
            m_blob = zmap.get(media)
            dg = blob_digest(m_blob)
            if dg and not glow_like(m_blob):  # a corner light flare repeats too, but is no mark
                out.add(dg)
    return out


def strip_layout_marks(
    zmap: dict[str, bytes],
    slide_size_pt: tuple[float, float],
    digests: set[str],
    emblem_part: Optional[str] = None,
    emblem_aspect: float = 1.0,
) -> int:
    """Take the template's running logo (``running_corner_marks``) off the slide layouts / masters, or show the
    user's emblem there instead (``emblem_part``). Only logo-shaped pictures (wordmark / crest lockup) go."""
    import posixpath  # noqa: PLC0415

    sw, sh = slide_size_pt
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rel_ns = "http://schemas.openxmlformats.org/package/2006/relationships"
    n = 0
    for part in [k for k in zmap if k.startswith(("ppt/slideLayouts/slideLayout", "ppt/slideMasters/slideMaster")) and k.endswith(".xml")]:
        rels_p = part.rsplit("/", 1)[0] + "/_rels/" + part.rsplit("/", 1)[1] + ".rels"
        try:
            root = ET.fromstring(zmap[part])
            rels_root = ET.fromstring(zmap[rels_p]) if rels_p in zmap else None
        except Exception:  # noqa: BLE001
            continue
        rels = {r.get("Id"): r.get("Target") or "" for r in rels_root} if rels_root is not None else {}
        changed = False
        rels_changed = False

        # 1) Strip top-corner vector-outlined institution/brand wordmarks (<p:sp>/<p:grpSp> with >=15 <a:moveTo> subpaths,
        # e.g. D027 slideLayout7 '非遗保护科学院' vector text) together with any adjacent small crest <p:pic>.
        sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        vec_wordmark_boxes: list[Box] = []
        if sp_tree is not None:
            for ln_v, el_v, bx_v in top_level_boxes(sp_tree):
                if ln_v not in ("sp", "grpSp") or el_v.find(f".//{{{P_NS}}}ph") is not None or _text(el_v):
                    continue
                xv, yv, wv, hv = bx_v
                if not (24.0 <= wv <= 240.0 and 8.0 <= hv <= 64.0 and wv >= 1.8 * hv and yv <= 0.12 * sh):
                    continue
                if not (xv <= 0.25 * sw or xv + wv >= 0.72 * sw):
                    continue
                if len(el_v.findall(f".//{{{A_NS}}}moveTo")) >= 15:
                    vec_wordmark_boxes.append(bx_v)
                    sp_tree.remove(el_v)
                    changed = True
                    n += 1

        # 2) Strip running bitmap corner marks and small crest pictures paired with a vector wordmark
        stamped_vec_emblem = False
        for pic in list(root.iter(f"{{{P_NS}}}pic")):
            if pic.find(f".//{{{P_NS}}}ph") is not None:
                continue
            off, ext = pic.find(f".//{{{A_NS}}}off"), pic.find(f".//{{{A_NS}}}ext[@cx]")
            blip = pic.find(f".//{{{A_NS}}}blip")
            if off is None or ext is None or blip is None:
                continue
            x = int(off.get("x", "0") or 0) / _EMU_PER_PT
            y = int(off.get("y", "0") or 0) / _EMU_PER_PT
            w, h = int(ext.get("cx", "0") or 0) / _EMU_PER_PT, int(ext.get("cy", "0") or 0) / _EMU_PER_PT
            if not (w * h <= 0.04 * sw * sh and y <= 0.12 * sh):
                continue
            tgt = rels.get(blip.get(f"{{{r_ns}}}embed") or "")
            media = posixpath.normpath(posixpath.join(posixpath.dirname(part), tgt)) if tgt else ""
            m_blob = zmap.get(media)
            adj_to_vec = any(
                w <= 76.0
                and h <= 72.0
                and not glow_like(m_blob)
                and abs((y + h * 0.5) - (vy + vh * 0.5)) <= 24.0
                and min(abs((x + w) - vx), abs(x - (vx + vw)), abs((x + w * 0.5) - (vx + vw * 0.5))) <= 36.0
                for vx, vy, vw, vh in vec_wordmark_boxes
            )
            is_running_logo = bool(digests) and blob_digest(m_blob) in digests and (wordmark_like(m_blob) or crest_lockup_like(m_blob))
            if not (is_running_logo or adj_to_vec):
                continue
            if emblem_part and rels_root is not None and (is_running_logo or not stamped_vec_emblem):
                used = {r.get("Id") for r in rels_root}
                k = 1
                while f"rIdEmb{k}" in used:
                    k += 1
                rel = ET.SubElement(rels_root, f"{{{rel_ns}}}Relationship")
                rel.set("Id", f"rIdEmb{k}")
                rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image")
                rel.set("Target", posixpath.relpath(emblem_part, posixpath.dirname(part)))
                blip.set(f"{{{r_ns}}}embed", f"rIdEmb{k}")
                for ch in list(blip):  # the template's recolour / duotone would tint the user's emblem
                    blip.remove(ch)
                x0 = int(off.get("x", "0") or 0)
                cx, cy = int(ext.get("cx", "0") or 0), int(ext.get("cy", "0") or 0)
                if cx / max(1, cy) > emblem_aspect:
                    ncx, ncy = int(cy * emblem_aspect), cy
                else:
                    ncx, ncy = cx, int(cx / max(0.1, emblem_aspect))
                off.set("x", str(x0 + (cx - ncx) // 2))
                off.set("y", str(int(off.get("y", "0") or 0) + (cy - ncy) // 2))
                ext.set("cx", str(ncx))
                ext.set("cy", str(ncy))
                src = pic.find(f".//{{{A_NS}}}srcRect")
                if src is not None:
                    src.getparent().remove(src)
                stamped_vec_emblem = True
                rels_changed = True
            else:
                pic.getparent().remove(pic)
            changed = True
            n += 1
        if changed:
            zmap[part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            if rels_changed and rels_root is not None:
                zmap[rels_p] = ET.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    return n


def wordmark_like(blob: Optional[bytes]) -> bool:
    """A brand wordmark picture: a crisp one-ink cut-out whose visible part is a wide strip of letter strokes
    ('Q青山水务'). Corner leaves and flourishes are many-coloured or not wide; flares are soft."""
    if not blob:
        return False
    try:
        import io  # noqa: PLC0415

        import numpy as np  # noqa: PLC0415
        from PIL import Image  # noqa: PLC0415

        with Image.open(io.BytesIO(blob)) as im:
            if im.mode not in ("RGBA", "LA", "PA", "P") and "transparency" not in im.info:
                return False
            rgba = im.convert("RGBA")
            if rgba.height > 160:
                rgba = rgba.resize((max(1, round(rgba.width * 160 / rgba.height)), 160))
            arr = np.asarray(rgba).astype(np.float32)
    except Exception:  # noqa: BLE001
        return False
    a = arr[..., 3]
    vis = a >= 32
    if not 0.02 <= float(vis.mean()) <= 0.7 or (a[vis] >= 200).mean() < 0.6:
        return False
    if float(arr[..., :3][vis].std(axis=0).max()) > 40.0:
        return False
    ys, xs = np.where(vis)
    sub = vis[ys.min(): ys.max() + 1, xs.min(): xs.max() + 1]
    return sub.shape[1] >= 2.0 * sub.shape[0] and 0.12 <= float(sub.mean()) <= 0.6


def running_slide_marks(
    zmap: dict[str, bytes], slide_size_pt: tuple[float, float], min_slides: int = 3,
) -> set[str]:
    """Digests of a logo picture the slides themselves repeat in one top corner (a template that pastes its brand
    wordmark onto every page instead of the layout): same image on >= ``min_slides`` pages, logo-shaped."""
    import posixpath  # noqa: PLC0415

    sw, sh = slide_size_pt
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    seen: dict[str, set[str]] = {}
    blobs: dict[str, bytes] = {}
    for part, blob in list(zmap.items()):
        if not (part.startswith("ppt/slides/slide") and part.endswith(".xml")):
            continue
        rels_p = part.rsplit("/", 1)[0] + "/_rels/" + part.rsplit("/", 1)[1] + ".rels"
        try:
            root = ET.fromstring(blob)
            rels = {r.get("Id"): r.get("Target") or "" for r in ET.fromstring(zmap[rels_p])} if rels_p in zmap else {}
        except Exception:  # noqa: BLE001
            continue
        sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            continue
        for pic in sp_tree.findall(f"{{{P_NS}}}pic"):  # top level only: a grouped picture is part of a design
            off, ext = pic.find(f".//{{{A_NS}}}off"), pic.find(f".//{{{A_NS}}}ext[@cx]")
            blip = pic.find(f".//{{{A_NS}}}blip")
            if off is None or ext is None or blip is None:
                continue
            x, y = int(off.get("x", "0") or 0) / _EMU_PER_PT, int(off.get("y", "0") or 0) / _EMU_PER_PT
            w, h = int(ext.get("cx", "0") or 0) / _EMU_PER_PT, int(ext.get("cy", "0") or 0) / _EMU_PER_PT
            if not (10.0 <= h and 10.0 <= w and w * h <= 0.04 * sw * sh and y + h <= 0.25 * sh):
                continue
            if not (x <= 0.25 * sw or x + w >= 0.75 * sw):
                continue
            tgt = rels.get(blip.get(f"{{{r_ns}}}embed") or "")
            media = posixpath.normpath(posixpath.join(posixpath.dirname(part), tgt)) if tgt else ""
            m_blob = zmap.get(media)
            dg = blob_digest(m_blob)
            if dg and m_blob:
                seen.setdefault(dg, set()).add(part)
                blobs[dg] = m_blob
    return {
        dg for dg, parts in seen.items()
        if len(parts) >= min_slides and not glow_like(blobs[dg])
        and (wordmark_like(blobs[dg]) or crest_lockup_like(blobs[dg]))
    }


def crest_lockup_like(blob: Optional[bytes]) -> bool:
    """A school / company logo lockup: a crisp one-colour cut-out (reversed-out white, or one ink) whose square end
    holds a round crest (a ring closed all the way round) next to the wordmark. Light flares are soft, photos are
    many-coloured, title art has no ring."""
    if not blob:
        return False
    try:
        import io  # noqa: PLC0415

        import numpy as np  # noqa: PLC0415
        from PIL import Image  # noqa: PLC0415

        with Image.open(io.BytesIO(blob)) as im:
            if im.mode not in ("RGBA", "LA", "PA") and "transparency" not in im.info:
                return False
            rgba = im.convert("RGBA")
            if rgba.height > 120:
                rgba = rgba.resize((max(1, round(rgba.width * 120 / rgba.height)), 120))
            arr = np.asarray(rgba).astype(np.float32)
    except Exception:  # noqa: BLE001
        return False
    a = arr[..., 3]
    vis = a >= 32
    if vis.mean() < 0.03 or vis.mean() > 0.7:
        return False
    if (a[vis] >= 200).mean() < 0.4:  # soft glow, not a crisp cut-out
        return False
    if float(arr[..., :3][vis].std(axis=0).max()) > 28.0:  # many colours: a picture, not a one-ink mark
        return False
    hgt, wid = vis.shape
    if wid < 1.5 * hgt or hgt < 24:
        return False
    yy, xx = np.mgrid[0:hgt, 0:hgt].astype(np.float32)
    band = max(1.5, 0.035 * hgt)
    for flip in (False, True):
        block = vis[:, wid - hgt:][:, ::-1] if flip else vis[:, :hgt]
        for r in np.arange(0.30 * hgt, 0.5 * hgt + 0.01, 0.025 * hgt):
            for cy in np.arange(r - 0.5, hgt - r + 0.5, 3.0):
                for cx in np.arange(r - 0.5, r + 0.15 * hgt, 3.0):
                    d = np.hypot(yy - cy, xx - cx)
                    ring = np.abs(d - r) <= band
                    if not ring.any():
                        continue
                    ang = ((np.degrees(np.arctan2(yy - cy, xx - cx)) + 180.0) // 5.0)[ring & block]
                    if len(np.unique(ang)) < 0.9 * 72:
                        continue
                    inner = block[d < 0.85 * r]
                    if inner.size and 0.04 <= float(inner.mean()) <= 0.75:
                        return True
    return False


def find_logo_marks(
    leaves: Sequence[tuple[str, ET._Element, Box]],
    slide_size_pt: tuple[float, float],
    c_slide: Optional[dict[str, Any]] = None,
    exclude: Optional[set[int]] = None,
    blob_of: Optional[Callable[[ET._Element], Optional[bytes]]] = None,
    running_marks: Optional[set[str]] = None,
) -> list[dict[str, Any]]:
    """Template logos on a cover / TOC / closing page, by the delivery gate's own rule (``template_emblem_kept``).

    A logo is a picture of 0.2-8 % of the page, near square, whose contract role is a logo role or whose shape name
    says logo / 校徽 / emblem …; or a vector seal (a round shape ringed by >= 8 small glyph shapes). Two more cases the
    role misses (S092's '复旦大学' lockup, wide and read as a light overlay): a picture showing the image the layouts
    print in a top corner of every page (``running_marks``, from `running_corner_marks`), and a crisp one-colour
    crest-plus-wordmark lockup (`crest_lockup_like`). A text-less square picture alone is never a logo: TOC icons and
    card pictures stay. Overlapping marks are one logo position.
    Returns [{"box", "els": [leaf elements to remove], "backing": [plain discs behind it]}], one per position.
    ``leaves``: (tag, element, world box) leaf shapes (``_iter_tree_world``); ``exclude``: ids of pictures the filler
    already filled; ``blob_of(el)``: a picture's image bytes."""
    from ..critic.gate_round3 import _LOGO_NAME_RE, _LOGO_ROLES, _seal_clusters

    sw, sh = slide_size_pt
    exclude = exclude or set()
    rp_list = [rp for rp in ((c_slide or {}).get("replaceable_pics") or []) if isinstance(rp, dict)]
    marks: list[dict[str, Any]] = []
    for ln, el, bx in leaves:
        if ln != "pic" or id(el) in exclude:
            continue
        nv = el.find(f".//{{{P_NS}}}cNvPr")
        name = str(nv.get("name") or "") if nv is not None else ""
        if "UserEmblem" in name:
            continue
        if not (0.002 * sw * sh <= bx[2] * bx[3] <= 0.08 * sw * sh):
            continue
        asp = bx[2] / max(1.0, bx[3])
        role = sub_role = ""
        for rp in rp_list:
            b = rp.get("box_pt") or []
            if len(b) == 4:
                ix = min(bx[0] + bx[2], b[0] + b[2]) - max(bx[0], b[0])
                iy = min(bx[1] + bx[3], b[1] + b[3]) - max(bx[1], b[1])
                if ix > 0 and iy > 0 and ix * iy >= 0.6 * bx[2] * bx[3]:
                    role, sub_role = str(rp.get("role") or ""), str(rp.get("sub_role") or "")
                    break
        if 0.7 <= asp <= 1.4 and (role in _LOGO_ROLES or sub_role in _LOGO_ROLES or _LOGO_NAME_RE.search(name)):
            marks.append({"box": tuple(bx), "els": [el]})
            continue
        if blob_of is None or not 0.5 <= asp <= 5.0:
            continue
        blob = blob_of(el)
        if running_marks and blob_digest(blob) in running_marks:
            marks.append({"box": tuple(bx), "els": [el]})
        elif asp >= 1.5 and bx[1] + bx[3] / 2.0 <= 0.5 * sh and crest_lockup_like(blob):
            marks.append({"box": tuple(bx), "els": [el]})
    try:
        seals = _seal_clusters(list(leaves), (sw, sh))
    except Exception:  # pragma: no cover - a malformed shape only means no seal is found
        seals = []
    for sb in seals:
        # the lettering rings the round out to 1.4 r (_seal_clusters): small glyphs past its edge go with it
        # (r5_load TOC kept a faint ring of 'UNIV…' letters once the disc was gone)
        mg = 0.45 * sb[2] / 2.0
        members = [
            el for ln, el, bx in leaves
            if ln in ("sp", "pic") and not _text(el) and id(el) not in exclude
            and (
                (bx[0] >= sb[0] - 2.0 and bx[1] >= sb[1] - 2.0
                 and bx[0] + bx[2] <= sb[0] + sb[2] + 2.0 and bx[1] + bx[3] <= sb[1] + sb[3] + 2.0)
                or (ln == "sp" and max(bx[2], bx[3]) <= min(30.0, 0.25 * sb[2])
                    and bx[0] >= sb[0] - mg and bx[1] >= sb[1] - mg
                    and bx[0] + bx[2] <= sb[0] + sb[2] + mg and bx[1] + bx[3] <= sb[1] + sb[3] + mg)
            )
        ]
        if members and not _tick_ring(sb, leaves):
            marks.append({"box": tuple(sb), "els": _collapse_to_groups(members)})
    merged: list[dict[str, Any]] = []
    for mk in marks:
        for pos in merged:
            if _same_position(pos["box"], mk["box"]):
                pos["box"] = _union(pos["box"], mk["box"])
                pos["els"].extend(e for e in mk["els"] if e not in pos["els"])
                break
        else:
            merged.append({"box": mk["box"], "els": list(mk["els"])})
    pairs = [(el, bx) for _ln, el, bx in leaves]
    for pos in merged:
        pos["backing"] = [b for b in _backing_disc(pairs, pos["box"]) if b not in pos["els"]]
    return merged


class _LivePackage:
    """The two things the gate's world-box helper reads from a package, served from the rewriter's live slide."""

    def __init__(self, parts: dict[str, bytes], part: str, root: ET._Element) -> None:
        self.parts, self._part, self._root = parts, part, root

    def xml(self, part: str) -> ET._Element:
        return self._root if part == self._part else ET.fromstring(self.parts[part])


def world_leaves(parts: dict[str, bytes], part: str, root: ET._Element) -> list[tuple[str, ET._Element, Box]]:
    """Visible leaf shapes of the live slide ``root`` with the boxes the delivery gate sees (flipped groups mirrored,
    placeholders at their inherited boxes), so the rewriter and ``template_emblem_kept`` judge the same shapes."""
    from ..critic.gate_round3 import _world

    return _world(_LivePackage(parts, part, root), part)

"""Pure-Python Lossless Cross-Deck OOXML Slide Splicer, Backdrop Materializer, and Reachability GC."""
from __future__ import annotations

import copy
import io
import json
from pathlib import Path
import posixpath
import tempfile
from typing import Any, Optional, Set, Tuple
import zipfile

from lxml import etree as ET
from PIL import Image

from ..ooxml.package import A_NS, P_NS, R_NS, REL_NS
from ..privacy.sanitizer import sanitize_pptx_zmap

CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_TYPE_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
REL_TYPE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
REL_TYPE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
REL_TYPE_NOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
REL_TYPE_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
REL_TYPE_TAGS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags"

CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
AUDIO_VIDEO_EXTS = (".mp3", ".wav", ".m4a", ".wma", ".aac", ".ogg", ".mp4", ".avi", ".wmv", ".mov")
INCOMPRESSIBLE_ZIP_EXTS = (
    ".png", ".jpg", ".jpeg", ".webp", ".gif",
    ".fntdata", ".odttf", ".ttf", ".otf",
    ".xlsx", ".xlsm", ".mp4", ".mp3", ".wav", ".m4a",
)


def write_pptx_zip(out_pptx: str | Path, out_map: dict[str, bytes]) -> None:
    """Write OOXML package map using ZIP_STORED for binary media/fonts and ZIP_DEFLATED for XML."""
    out_p = Path(out_pptx)
    out_p.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(str(out_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in out_map.items():
            ctype = zipfile.ZIP_STORED if k.lower().endswith(INCOMPRESSIBLE_ZIP_EXTS) else zipfile.ZIP_DEFLATED
            zout.writestr(k, v, compress_type=ctype)


def _rels_path_for(part_path: str) -> str:
    if part_path == "":
        return "_rels/.rels"
    d = posixpath.dirname(part_path)
    b = posixpath.basename(part_path)
    return f"{d}/_rels/{b}.rels" if d else f"_rels/{b}.rels"


def _resolve_rel_target(owner_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(owner_part), target))


def _read_zip_map(pptx_path: str | Path) -> dict[str, bytes]:
    with zipfile.ZipFile(str(pptx_path), "r") as z:
        return {n: z.read(n) for n in z.namelist() if not n.endswith("/")}


def _ordered_slide_paths(fmap: dict[str, bytes]) -> list[str]:
    pres = ET.fromstring(fmap["ppt/presentation.xml"])
    rels = ET.fromstring(fmap["ppt/_rels/presentation.xml.rels"])
    r2t = {
        r.get("Id"): _resolve_rel_target("ppt/presentation.xml", r.get("Target", ""))
        for r in rels
        if r.get("TargetMode") != "External"
    }
    out: list[str] = []
    sld_lst = pres.find(f"{{{P_NS}}}sldIdLst")
    if sld_lst is not None:
        for el in sld_lst.findall(f"{{{P_NS}}}sldId"):
            rid = el.get(f"{{{R_NS}}}id")
            if rid in r2t and r2t[rid] in fmap:
                out.append(r2t[rid])
    return out


def _get_ct_lookup(fmap: dict[str, bytes]) -> Tuple[dict[str, str], dict[str, str]]:
    ct_root = ET.fromstring(fmap["[Content_Types].xml"])
    defaults: dict[str, str] = {}
    overrides: dict[str, str] = {}
    for el in ct_root:
        ln = el.tag.split("}")[-1]
        if ln == "Default":
            defaults[(el.get("Extension") or "").lower()] = el.get("ContentType") or ""
        elif ln == "Override":
            overrides[(el.get("PartName") or "").lstrip("/")] = el.get("ContentType") or ""
    return defaults, overrides


def optimize_raster_blob(part_name: str, blob: bytes, max_dim: int = 2048) -> bytes:
    """Lossless-format raster cap preserving PNG RGBA alpha while compacting >2048px assets."""
    if len(blob) < 320_000:
        return blob
    low = part_name.lower()
    if not low.endswith((".png", ".jpg", ".jpeg")):
        return blob
    try:
        im = Image.open(io.BytesIO(blob))
        fmt = (im.format or "").upper()
        if fmt not in ("PNG", "JPEG"):
            return blob
        w, h = im.size
        need_resize = max(w, h) > max_dim
        if not need_resize and len(blob) < 1_200_000:
            return blob
        dpi = im.info.get("dpi")
        if need_resize:
            scale = max_dim / float(max(w, h))
            nw, nh = max(1, int(round(w * scale))), max(1, int(round(h * scale)))
            if im.mode in ("P",):
                im = im.convert("RGBA")
            im = im.resize((nw, nh), Image.Resampling.LANCZOS)
        buf = io.BytesIO()
        if fmt == "PNG":
            if im.mode not in ("RGB", "RGBA", "L", "LA", "P"):
                im = im.convert("RGBA")
            kw: dict[str, Any] = {"compress_level": 6}
            if dpi:
                kw["dpi"] = dpi
            im.save(buf, format="PNG", **kw)
        else:
            if im.mode != "RGB":
                im = im.convert("RGB")
            kw = {"quality": 89, "optimize": True}
            if dpi:
                kw["dpi"] = dpi
            im.save(buf, format="JPEG", **kw)
        nb = buf.getvalue()
        return nb if len(nb) < len(blob) * 0.90 else blob
    except Exception:
        return blob


def strip_audio_video_and_broken_slide_links(
    files_map: dict[str, bytes],
    kept_slide_parts: Set[str],
    strip_av: bool = True,
    drop_notes: bool = True,
) -> None:
    """Sanitize audio/video rels, timing triggers, and dangling slide-jump links."""
    slide_like = [
        p for p in list(files_map.keys())
        if p.endswith(".xml")
        and p.startswith(("ppt/slides/slide", "ppt/slideLayouts/slideLayout", "ppt/slideMasters/slideMaster"))
    ]
    for sp_path in slide_like:
        if sp_path.startswith("ppt/slides/slide") and sp_path not in kept_slide_parts:
            continue
        rels_p = _rels_path_for(sp_path)
        if rels_p not in files_map:
            continue
        rels_root = ET.fromstring(files_map[rels_p])
        av_rids: Set[str] = set()
        dead_slide_rids: Set[str] = set()
        rels_changed = False

        for rel in list(rels_root):
            if rel.get("TargetMode") == "External":
                continue
            rid = rel.get("Id", "")
            rtype = rel.get("Type", "")
            tgt = _resolve_rel_target(sp_path, rel.get("Target", ""))
            if strip_av and tgt.lower().endswith(AUDIO_VIDEO_EXTS):
                av_rids.add(rid)
                rels_root.remove(rel)
                rels_changed = True
            elif rtype.endswith("/slide") and tgt not in kept_slide_parts:
                dead_slide_rids.add(rid)
                rels_root.remove(rel)
                rels_changed = True
            elif drop_notes and rtype in (REL_TYPE_NOTES, REL_TYPE_COMMENTS, REL_TYPE_TAGS):
                if rtype == REL_TYPE_TAGS:
                    dead_slide_rids.add(rid)
                rels_root.remove(rel)
                rels_changed = True

        if not (rels_changed or av_rids or dead_slide_rids):
            continue
        files_map[rels_p] = ET.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        root = ET.fromstring(files_map[sp_path])
        if av_rids:
            for t_el in list(root.findall(f"{{{P_NS}}}timing")):
                root.remove(t_el)
            sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            if sp_tree is not None:
                for node in list(sp_tree.iter()):
                    for ak, av in list(node.attrib.items()):
                        if av in av_rids:
                            cur = node
                            while cur is not None and cur.getparent() is not sp_tree:
                                cur = cur.getparent()
                            if cur is not None and cur.getparent() is sp_tree:
                                sp_tree.remove(cur)
                            break
        if dead_slide_rids:
            for h_tag in ("hlinkClick", "hlinkHover"):
                for h_el in list(root.findall(f".//{{{A_NS}}}{h_tag}")):
                    if h_el.get(f"{{{R_NS}}}id") in dead_slide_rids and h_el.getparent() is not None:
                        h_el.getparent().remove(h_el)
            for tag_ln in ("tags", "custDataLst"):
                for t_el in list(root.findall(f".//{{{P_NS}}}{tag_ln}")):
                    if tag_ln == "tags":
                        if t_el.get(f"{{{R_NS}}}id") in dead_slide_rids and t_el.getparent() is not None:
                            t_el.getparent().remove(t_el)
                    elif len(t_el) == 0 and t_el.getparent() is not None:
                        t_el.getparent().remove(t_el)
        files_map[sp_path] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def _prune_unreferenced_slide_layouts(files_map: dict[str, bytes]) -> int:
    """Prune slideLayouts not referenced by any slide while keeping >=1 layout per slideMaster."""
    active_layouts: Set[str] = set()
    for p, blob in files_map.items():
        if p.startswith("ppt/slides/_rels/slide") and p.endswith(".xml.rels"):
            owner = p.replace("/_rels/", "/").removesuffix(".rels")
            if owner not in files_map:
                continue
            try:
                r_root = ET.fromstring(blob)
            except Exception:
                continue
            for rel in r_root:
                if rel.get("TargetMode") == "External":
                    continue
                if (rel.get("Type") or "") == REL_TYPE_LAYOUT:
                    active_layouts.add(_resolve_rel_target(owner, rel.get("Target", "")))

    if not active_layouts:
        return 0

    pruned = 0
    for mp in [k for k in list(files_map.keys()) if k.startswith("ppt/slideMasters/slideMaster") and k.endswith(".xml")]:
        m_rels_p = _rels_path_for(mp)
        if m_rels_p not in files_map:
            continue
        try:
            m_root = ET.fromstring(files_map[mp])
            m_rels = ET.fromstring(files_map[m_rels_p])
        except Exception:
            continue

        layout_rels = [
            rel for rel in list(m_rels)
            if rel.get("TargetMode") != "External" and (rel.get("Type") or "") == REL_TYPE_LAYOUT
        ]
        if len(layout_rels) <= 1:
            continue

        kept_rids: Set[str] = set()
        for rel in layout_rels:
            tgt = _resolve_rel_target(mp, rel.get("Target", ""))
            if tgt in active_layouts:
                kept_rids.add(rel.get("Id") or "")
        if not kept_rids:
            kept_rids.add(layout_rels[0].get("Id") or "")

        dropped_rids: Set[str] = set()
        for rel in layout_rels:
            rid = rel.get("Id") or ""
            if rid not in kept_rids:
                m_rels.remove(rel)
                dropped_rids.add(rid)
                pruned += 1

        if dropped_rids:
            lay_lst = m_root.find(f"{{{P_NS}}}sldLayoutIdLst")
            if lay_lst is not None:
                for lid in list(lay_lst):
                    if lid.get(f"{{{R_NS}}}id") in dropped_rids:
                        lay_lst.remove(lid)
            files_map[mp] = ET.tostring(m_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            files_map[m_rels_p] = ET.tostring(m_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")
    return pruned


def _gc_and_pack_pptx(
    files_map: dict[str, bytes],
    out_pptx: str | Path,
    max_raster_dim: int = 2048,
) -> dict[str, Any]:
    """Run layout pruning, privacy sanitization, BFS reachability GC, and write compact `.pptx`."""
    _prune_unreferenced_slide_layouts(files_map)
    sanitize_pptx_zmap(files_map, title="OpenPPT Assembled Scaffold")
    reachable: Set[str] = {"[Content_Types].xml", "_rels/.rels"}
    queue: list[str] = ["_rels/.rels"]
    visited_rels: Set[str] = set()

    while queue:
        rp = queue.pop(0)
        if rp in visited_rels or rp not in files_map:
            continue
        visited_rels.add(rp)
        reachable.add(rp)
        owner = "" if rp == "_rels/.rels" else rp.replace("/_rels/", "/").removesuffix(".rels")
        try:
            r_root = ET.fromstring(files_map[rp])
        except Exception:
            continue
        for rel in r_root:
            if rel.get("TargetMode") == "External":
                continue
            tgt = _resolve_rel_target(owner, rel.get("Target", ""))
            if tgt in files_map and tgt not in reachable:
                reachable.add(tgt)
                child_rels = _rels_path_for(tgt)
                if child_rels in files_map:
                    queue.append(child_rels)

    ct_root = ET.fromstring(files_map["[Content_Types].xml"])
    for ov in list(ct_root.findall(f"{{{CT_NS}}}Override")):
        pn = (ov.get("PartName") or "").lstrip("/")
        if pn not in reachable:
            ct_root.remove(ov)
    out_map: dict[str, bytes] = {}
    for p in sorted(reachable):
        if p == "[Content_Types].xml":
            out_map[p] = ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        elif max_raster_dim > 0 and p.startswith("ppt/media/"):
            out_map[p] = optimize_raster_blob(p, files_map[p], max_dim=max_raster_dim)
        else:
            out_map[p] = files_map[p]

    out_p = Path(out_pptx)
    write_pptx_zip(out_p, out_map)
    return {
        "parts_kept": len(out_map),
        "parts_dropped": max(0, len(files_map) - len(out_map)),
        "size_mb": round(out_p.stat().st_size / (1024 * 1024), 2),
    }


def _pick_cleanest_existing_anchor_layout(anchor_map: dict[str, bytes]) -> str:
    best_path: Optional[str] = None
    best_score = 10**9
    for k, blob in anchor_map.items():
        if k.startswith("ppt/slideLayouts/slideLayout") and k.endswith(".xml"):
            root = ET.fromstring(blob)
            ltype = (root.get("type") or "").lower()
            sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            non_ph = 0
            if sp_tree is not None:
                for ch in sp_tree:
                    ln = ch.tag.split("}")[-1]
                    if ln in ("sp", "pic", "grpSp", "graphicFrame") and ch.find(f".//{{{P_NS}}}ph") is None:
                        non_ph += 1
            score = non_ph * 10 + (0 if ltype == "blank" else 3)
            if score < best_score:
                best_score = score
                best_path = k
    if not best_path:
        raise RuntimeError("No slideLayout found in anchor deck!")
    return best_path


def _resolve_donor_theme_hex_map(
    donor_map: dict[str, bytes],
    slide_path: str,
    layout_part: Optional[str],
    master_part: Optional[str],
) -> dict[str, str]:
    """Build schemeClr alias -> 6-char hex lookup for `slide_path` using donor clrMap + theme."""
    from ..palettes import apply_color_transforms

    theme_part: Optional[str] = None
    if master_part and _rels_path_for(master_part) in donor_map:
        try:
            for r in ET.fromstring(donor_map[_rels_path_for(master_part)]):
                if r.get("TargetMode") != "External" and (r.get("Type") or "").endswith("/theme"):
                    cand = _resolve_rel_target(master_part, r.get("Target", ""))
                    if cand in donor_map:
                        theme_part = cand
                        break
        except Exception:
            pass
    if not theme_part:
        themes = sorted(k for k in donor_map if k.startswith("ppt/theme/theme") and k.endswith(".xml"))
        theme_part = themes[0] if themes else None

    raw_slots: dict[str, str] = {
        "dk1": "000000",
        "lt1": "FFFFFF",
        "dk2": "1F2937",
        "lt2": "E5E7EB",
    }
    if theme_part and theme_part in donor_map:
        try:
            t_root = ET.fromstring(donor_map[theme_part])
            cs = t_root.find(f".//{{{A_NS}}}clrScheme")
            if cs is not None:
                for ch in cs:
                    sname = ch.tag.split("}")[-1]
                    if len(ch) == 0:
                        continue
                    cn = ch[0]
                    cln = cn.tag.split("}")[-1]
                    hx: Optional[str] = None
                    if cln == "srgbClr":
                        hx = (cn.get("val") or "").strip().upper()
                    elif cln == "sysClr":
                        hx = (cn.get("lastClr") or "").strip().upper()
                        if not hx:
                            hx = "FFFFFF" if "window" in (cn.get("val") or "").lower() and "text" not in (cn.get("val") or "").lower() else "000000"
                    if hx and len(hx) == 6:
                        eff, _ = apply_color_transforms(hx, [t for t in cn if isinstance(t.tag, str)])
                        raw_slots[sname] = eff.upper()
        except Exception:
            pass

    clr_map = {
        "bg1": "lt1",
        "tx1": "dk1",
        "bg2": "lt2",
        "tx2": "dk2",
        "accent1": "accent1",
        "accent2": "accent2",
        "accent3": "accent3",
        "accent4": "accent4",
        "accent5": "accent5",
        "accent6": "accent6",
        "hlink": "hlink",
        "folHlink": "folHlink",
    }
    if master_part and master_part in donor_map:
        try:
            cm = ET.fromstring(donor_map[master_part]).find(f"{{{P_NS}}}clrMap")
            if cm is not None:
                for k, v in cm.attrib.items():
                    if k in clr_map and v:
                        clr_map[k] = v
        except Exception:
            pass
    for holder in (layout_part, slide_path):
        if holder and holder in donor_map:
            try:
                ovr = ET.fromstring(donor_map[holder]).find(f"{{{P_NS}}}clrMapOvr/{{{A_NS}}}overrideClrMapping")
                if ovr is not None:
                    for k, v in ovr.attrib.items():
                        if k in clr_map and v:
                            clr_map[k] = v
            except Exception:
                pass

    resolved = dict(raw_slots)
    for alias, target in clr_map.items():
        if target in raw_slots:
            resolved[alias] = raw_slots[target]
    return resolved


def _resolve_scheme_colors_in_bg_el(bg_el: ET._Element, clr_lookup: dict[str, str]) -> ET._Element:
    """Materialize `<a:schemeClr>` inside `<p:bg>` into `<a:srgbClr>` using the donor's own theme."""
    from ..palettes import apply_color_transforms

    bg_ref = bg_el.find(f"{{{P_NS}}}bgRef")
    if bg_ref is not None and bg_el.find(f"{{{P_NS}}}bgPr") is None:
        sc = bg_ref.find(f"{{{A_NS}}}schemeClr")
        sr = bg_ref.find(f"{{{A_NS}}}srgbClr")
        base_hx: Optional[str] = None
        xforms: list[ET._Element] = []
        if sc is not None:
            key = (sc.get("val") or "").strip()
            base_hx = clr_lookup.get(key)
            xforms = [c for c in sc if isinstance(c.tag, str)]
        elif sr is not None:
            base_hx = (sr.get("val") or "").strip().upper()
            xforms = [c for c in sr if isinstance(c.tag, str)]
        if base_hx and len(base_hx) == 6:
            eff_hx, _ = apply_color_transforms(base_hx, xforms)
            new_bg = ET.Element(f"{{{P_NS}}}bg")
            bg_pr = ET.SubElement(new_bg, f"{{{P_NS}}}bgPr")
            sf = ET.SubElement(bg_pr, f"{{{A_NS}}}solidFill")
            ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=eff_hx.upper())
            ET.SubElement(bg_pr, f"{{{A_NS}}}effectLst")
            return new_bg

    for sc in list(bg_el.findall(f".//{{{A_NS}}}schemeClr")):
        key = (sc.get("val") or "").strip()
        if not key or key == "phClr" or key not in clr_lookup:
            continue
        parent = sc.getparent()
        if parent is None:
            continue
        sr_new = ET.Element(f"{{{A_NS}}}srgbClr", val=clr_lookup[key].upper())
        for child in list(sc):
            sr_new.append(copy.deepcopy(child))
        idx = list(parent).index(sc)
        parent.remove(sc)
        parent.insert(idx, sr_new)
    return bg_el


def _extract_inherited_bg_with_clr_map(
    donor_map: dict[str, bytes],
    slide_path: str,
) -> Tuple[Optional[ET._Element], Optional[str], list[Tuple[ET._Element, str]], dict[str, str]]:
    """Walk `slide -> slideLayout -> slideMaster` to materialize `<p:bg>`, backdrops, and donor theme colors."""
    sl_root = ET.fromstring(donor_map[slide_path])
    cSld = sl_root.find(f"{{{P_NS}}}cSld")
    slide_has_own_bg = cSld is not None and cSld.find(f"{{{P_NS}}}bg") is not None

    layout_part: Optional[str] = None
    master_part: Optional[str] = None
    sl_rels_p = _rels_path_for(slide_path)
    if sl_rels_p in donor_map:
        for r in ET.fromstring(donor_map[sl_rels_p]):
            if r.get("Type") == REL_TYPE_LAYOUT:
                layout_part = _resolve_rel_target(slide_path, r.get("Target", ""))
                break
    if layout_part and _rels_path_for(layout_part) in donor_map:
        for r in ET.fromstring(donor_map[_rels_path_for(layout_part)]):
            if r.get("Type") == REL_TYPE_MASTER:
                master_part = _resolve_rel_target(layout_part, r.get("Target", ""))
                break

    clr_lookup = _resolve_donor_theme_hex_map(donor_map, slide_path, layout_part, master_part)

    found_bg: Optional[ET._Element] = None
    bg_owner: Optional[str] = None
    if not slide_has_own_bg:
        for anc in (layout_part, master_part):
            if anc and anc in donor_map:
                anc_root = ET.fromstring(donor_map[anc])
                anc_csld = anc_root.find(f"{{{P_NS}}}cSld")
                if anc_csld is not None:
                    bg_el = anc_csld.find(f"{{{P_NS}}}bg")
                    if bg_el is not None:
                        found_bg = _resolve_scheme_colors_in_bg_el(copy.deepcopy(bg_el), clr_lookup)
                        bg_owner = anc
                        break

    pres_d = ET.fromstring(donor_map["ppt/presentation.xml"])
    sz_el = pres_d.find(f"{{{P_NS}}}sldSz")
    sw = int(sz_el.get("cx", "12192000")) if sz_el is not None else 12192000
    sh = int(sz_el.get("cy", "6858000")) if sz_el is not None else 6858000

    def _has_full_canvas_backdrop(sp_tree: Optional[ET._Element]) -> list[ET._Element]:
        res: list[ET._Element] = []
        if sp_tree is None:
            return res
        for ch in sp_tree:
            ln = ch.tag.split("}")[-1]
            if ln not in ("pic", "sp", "grpSp") or ch.find(f".//{{{P_NS}}}ph") is not None:
                continue
            xf = ch.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm") if ln == "grpSp" else ch.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
            ext = xf.find(f"{{{A_NS}}}ext") if xf is not None else None
            if ext is None:
                continue
            if int(ext.get("cx", "0")) >= sw * 0.85 and int(ext.get("cy", "0")) >= sh * 0.85:
                tx = "".join(t.text or "" for t in ch.findall(f".//{{{A_NS}}}t")).strip()
                if not tx:
                    res.append(copy.deepcopy(ch))
        return res

    slide_sp_tree = cSld.find(f"{{{P_NS}}}spTree") if cSld is not None else None
    backdrops: list[Tuple[ET._Element, str]] = []
    if not _has_full_canvas_backdrop(slide_sp_tree):
        for anc in (master_part, layout_part):
            if anc and anc in donor_map:
                anc_tree = ET.fromstring(donor_map[anc]).find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
                for b_sh in _has_full_canvas_backdrop(anc_tree):
                    backdrops.append((b_sh, anc))

    return found_bg, bg_owner, backdrops, clr_lookup


def extract_inherited_bg_or_backdrops(
    donor_map: dict[str, bytes],
    slide_path: str,
) -> Tuple[Optional[ET._Element], Optional[str], list[Tuple[ET._Element, str]]]:
    """Walk `slide -> slideLayout -> slideMaster` to materialize `<p:bg>` or full-canvas backdrops."""
    found_bg, bg_owner, backdrops, _ = _extract_inherited_bg_with_clr_map(donor_map, slide_path)
    return found_bg, bg_owner, backdrops


def _sanitize_slide_xml_tree(sl_root: ET._Element) -> None:
    """Remove timing triggers, custDataLst/tags, creationId GUIDs, and any resulting empty extLst."""
    for t_el in list(sl_root.findall(f"{{{P_NS}}}timing")):
        sl_root.remove(t_el)
    for tag_ln in ("custDataLst", "tags"):
        for el in list(sl_root.findall(f".//{{{P_NS}}}{tag_ln}")):
            if el.getparent() is not None:
                el.getparent().remove(el)
    for ext_lst in list(sl_root.findall(f".//{{{A_NS}}}extLst")):
        for ext_el in list(ext_lst):
            if "FF2B5EF4-FFF2-40B4-BE49-F238E27FC236" in (ext_el.get("uri") or ""):
                ext_lst.remove(ext_el)
        if len(ext_lst) == 0 and ext_lst.getparent() is not None:
            ext_lst.getparent().remove(ext_lst)


def _scale_shape_element_if_needed(ch: ET._Element, donor_sz: Tuple[int, int], anchor_sz: Tuple[int, int]) -> None:
    dcx, dcy = donor_sz
    acx, acy = anchor_sz
    if dcx <= 0 or dcy <= 0 or (abs(dcx - acx) < 1000 and abs(dcy - acy) < 1000):
        return
    sx, sy = acx / float(dcx), acy / float(dcy)
    xf = ch.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
    if xf is None:
        xf = ch.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
    if xf is None:
        xf = ch.find(f"{{{P_NS}}}xfrm")
    if xf is None:
        return
    off = xf.find(f"{{{A_NS}}}off")
    ext = xf.find(f"{{{A_NS}}}ext")
    if off is not None:
        off.set("x", str(int(round(int(off.get("x", "0")) * sx))))
        off.set("y", str(int(round(int(off.get("y", "0")) * sy))))
    if ext is not None:
        ext.set("cx", str(max(12700, int(round(int(ext.get("cx", "0")) * sx)))))
        ext.set("cy", str(max(12700, int(round(int(ext.get("cy", "0")) * sy)))))


def _scale_top_level_shapes_if_needed(sl_root: ET._Element, donor_sz: Tuple[int, int], anchor_sz: Tuple[int, int]) -> None:
    dcx, dcy = donor_sz
    acx, acy = anchor_sz
    if dcx <= 0 or dcy <= 0 or (abs(dcx - acx) < 1000 and abs(dcy - acy) < 1000):
        return
    sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if sp_tree is None:
        return
    for ch in sp_tree:
        if ch.tag.split("}")[-1] in ("nvGrpSpPr", "grpSpPr"):
            continue
        _scale_shape_element_if_needed(ch, donor_sz, anchor_sz)


def _clone_part_recursive(
    src_id: str,
    src_map: dict[str, bytes],
    src_def: dict[str, str],
    src_ovr: dict[str, str],
    src_part: str,
    tag_prefix: str,
    dest_map: dict[str, bytes],
    dest_def: dict[str, str],
    dest_ovr: dict[str, str],
    copied_parts: dict[Tuple[str, str], str],
    counter_ref: list[int],
    *,
    passthrough_non_chart: bool = False,
) -> str:
    """Recursively copy a part and its OOXML `.rels` subtree into `dest_map`."""
    key = (src_id, src_part)
    if key in copied_parts:
        return copied_parts[key]
    if src_part not in src_map:
        return src_part
    if passthrough_non_chart and not src_part.startswith("ppt/slides/"):
        if not (src_part.startswith("ppt/charts/") or src_part.startswith("ppt/embeddings/")):
            copied_parts[key] = src_part
            return src_part

    dirname = posixpath.dirname(src_part)
    basename = posixpath.basename(src_part)
    while True:
        idx = counter_ref[0]
        counter_ref[0] += 1
        dest_part = f"{dirname}/{tag_prefix}_{idx}_{basename}" if dirname else f"{tag_prefix}_{idx}_{basename}"
        if dest_part not in dest_map:
            break

    copied_parts[key] = dest_part
    dest_map[dest_part] = src_map[src_part]
    ext_low = posixpath.splitext(basename)[1].lstrip(".").lower()
    if src_part in src_ovr:
        dest_ovr[dest_part] = src_ovr[src_part]
    elif ext_low and ext_low in src_def and ext_low not in dest_def:
        dest_def[ext_low] = src_def[ext_low]

    s_rels_p = _rels_path_for(src_part)
    if s_rels_p in src_map:
        r_root = ET.fromstring(src_map[s_rels_p])
        for r_el in list(r_root):
            if r_el.get("TargetMode") == "External":
                continue
            if (r_el.get("Type") or "") in (REL_TYPE_NOTES, REL_TYPE_COMMENTS, REL_TYPE_TAGS):
                r_root.remove(r_el)
                continue
            tgt_part = _resolve_rel_target(src_part, r_el.get("Target", ""))
            mapped_tgt = _clone_part_recursive(
                src_id,
                src_map,
                src_def,
                src_ovr,
                tgt_part,
                tag_prefix,
                dest_map,
                dest_def,
                dest_ovr,
                copied_parts,
                counter_ref,
                passthrough_non_chart=passthrough_non_chart,
            )
            r_el.set("Target", posixpath.relpath(mapped_tgt, posixpath.dirname(dest_part)))
        dest_map[_rels_path_for(dest_part)] = ET.tostring(
            r_root, xml_declaration=True, encoding="UTF-8", standalone="yes"
        )
    return dest_part


def _remap_subtree_rids(
    el_sub: ET._Element,
    owner_part: str,
    owner_slide_part: str,
    src_id: str,
    src_map: dict[str, bytes],
    src_def: dict[str, str],
    src_ovr: dict[str, str],
    tag_prefix: str,
    dest_map: dict[str, bytes],
    dest_def: dict[str, str],
    dest_ovr: dict[str, str],
    sl_rels: ET._Element,
    used_rids: set[str | None],
    copied_parts: dict[Tuple[str, str], str],
    counter_ref: list[int],
    *,
    passthrough_non_chart: bool = False,
) -> None:
    """Remap all `r:embed` / `r:link` / `r:id` attributes inside `el_sub` onto `sl_rels`."""
    owner_rels_p = _rels_path_for(owner_part)
    if owner_rels_p not in src_map:
        return
    o_r2el = {r.get("Id"): r for r in ET.fromstring(src_map[owner_rels_p])}
    rel_base = posixpath.dirname(owner_slide_part)
    for node in el_sub.iter():
        for ak, av in list(node.attrib.items()):
            if ak in (f"{{{R_NS}}}embed", f"{{{R_NS}}}link", f"{{{R_NS}}}id") and av in o_r2el:
                orel = o_r2el[av]
                if orel.get("TargetMode") == "External":
                    continue
                otgt = _resolve_rel_target(owner_part, orel.get("Target", ""))
                mapped = _clone_part_recursive(
                    src_id,
                    src_map,
                    src_def,
                    src_ovr,
                    otgt,
                    tag_prefix,
                    dest_map,
                    dest_def,
                    dest_ovr,
                    copied_parts,
                    counter_ref,
                    passthrough_non_chart=passthrough_non_chart,
                )
                k = 1
                while f"rId{k}" in used_rids:
                    k += 1
                nrid = f"rId{k}"
                used_rids.add(nrid)
                nrel = ET.SubElement(sl_rels, f"{{{REL_NS}}}Relationship")
                nrel.set("Id", nrid)
                nrel.set("Type", orel.get("Type") or "")
                nrel.set("Target", posixpath.relpath(mapped, rel_base))
                node.set(ak, nrid)


def _rebuild_content_types_xml(
    ct_blob: bytes,
    dest_defaults: dict[str, str],
    dest_overrides: dict[str, str],
) -> bytes:
    ct_root = ET.fromstring(ct_blob)
    for el in list(ct_root):
        ln = el.tag.split("}")[-1]
        if ln == "Default" and (el.get("Extension") or "").lower() in dest_defaults:
            ct_root.remove(el)
        elif ln == "Override":
            ct_root.remove(el)
    for ext_k, ct_v in sorted(dest_defaults.items()):
        ET.SubElement(ct_root, f"{{{CT_NS}}}Default", Extension=ext_k, ContentType=ct_v)
    for pn, ct_v in sorted(dest_overrides.items()):
        ET.SubElement(ct_root, f"{{{CT_NS}}}Override", PartName="/" + pn.lstrip("/"), ContentType=ct_v)
    return ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def _slide_size_emu(fmap: dict[str, bytes]) -> Tuple[int, int]:
    pres = ET.fromstring(fmap["ppt/presentation.xml"])
    sz = pres.find(f"{{{P_NS}}}sldSz")
    if sz is None:
        return (12192000, 6858000)
    return (int(sz.get("cx", "12192000")), int(sz.get("cy", "6858000")))


def compose_pure_ooxml(recipe_or_path: dict[str, Any] | str | Path, out_pptx: str | Path | None = None) -> dict[str, Any]:
    """Assemble anchor + borrowed donor slides via pure Python OOXML cloning + BFS GC."""
    if isinstance(recipe_or_path, (str, Path)):
        recipe = json.loads(Path(recipe_or_path).read_text(encoding="utf-8"))
    else:
        recipe = dict(recipe_or_path)

    target_out = str(out_pptx or recipe["out_pptx"])
    anchor_abs = str(Path(recipe["anchor_pptx"]).resolve())
    bg_mode = recipe.get("bg_mode", "donor")
    seq: list[dict[str, Any]] = recipe["sequence"]

    dest_map = _read_zip_map(anchor_abs)
    dest_defaults, dest_overrides = _get_ct_lookup(dest_map)
    anchor_sz = _slide_size_emu(dest_map)

    anchor_orig_map = dict(dest_map)
    anchor_slides = _ordered_slide_paths(anchor_orig_map)

    # Pre-recolor donor slides whose color_family mismatches anchor_color_family when requested
    anchor_fam = recipe.get("anchor_color_family") or recipe.get("resolved_style")
    recolored_srcs: dict[str, str] = {}
    tmp_dir_obj = tempfile.TemporaryDirectory(prefix="openppt_splice_")
    try:
        if recipe.get("recolor_mismatched_donors") and anchor_fam:
            from .full_stack_recolor import ALL_RECOLOR_PRESETS, infer_source_band, recolor_pptx_full_stack
            if anchor_fam in ALL_RECOLOR_PRESETS:
                for item in seq:
                    src_p = str(Path(item["src"]).resolve())
                    if src_p == anchor_abs:
                        continue
                    cf = item.get("color_family")
                    if cf and cf != anchor_fam and src_p not in recolored_srcs:
                        out_tmp = Path(tmp_dir_obj.name) / f"recol_{len(recolored_srcs)}_{Path(src_p).name}"
                        recolor_pptx_full_stack(src_p, out_tmp, to_style=anchor_fam, from_band=infer_source_band(cf))
                        recolored_srcs[src_p] = str(out_tmp)

        for old_sl in list(dest_map.keys()):
            if old_sl.startswith("ppt/slides/slide") and old_sl.endswith(".xml"):
                del dest_map[old_sl]
                dest_overrides.pop(old_sl, None)
            elif old_sl.startswith("ppt/slides/_rels/slide") and old_sl.endswith(".xml.rels"):
                del dest_map[old_sl]

        clean_layout_path = _pick_cleanest_existing_anchor_layout(dest_map)
        donor_cache: dict[str, Tuple[dict[str, bytes], list[str], dict[str, str], dict[str, str], Tuple[int, int]]] = {
            anchor_abs: (anchor_orig_map, anchor_slides, *_get_ct_lookup(anchor_orig_map), anchor_sz)
        }
        copied_donor_parts: dict[Tuple[str, str], str] = {}
        part_counter = [1]

        def _copy_donor_part_recursive(
            donor_abs: str,
            donor_map: dict[str, bytes],
            d_def: dict[str, str],
            d_ovr: dict[str, str],
            donor_part: str,
            tag_prefix: str,
        ) -> str:
            return _clone_part_recursive(
                donor_abs,
                donor_map,
                d_def,
                d_ovr,
                donor_part,
                tag_prefix,
                dest_map,
                dest_defaults,
                dest_overrides,
                copied_donor_parts,
                part_counter,
                passthrough_non_chart=(donor_abs == anchor_abs),
            )

        new_slide_paths: list[str] = []
        bg_transplanted = 0

        for out_i, item in enumerate(seq, start=1):
            raw_src = str(Path(item["src"]).resolve())
            src_abs = recolored_srcs.get(raw_src, raw_src)
            pno = int(item["slide"])
            if src_abs not in donor_cache:
                dm = _read_zip_map(src_abs)
                donor_cache[src_abs] = (dm, _ordered_slide_paths(dm), *_get_ct_lookup(dm), _slide_size_emu(dm))
            d_map, d_slides, d_def, d_ovr, d_sz = donor_cache[src_abs]
            if pno < 1 or pno > len(d_slides):
                raise IndexError(f"Slide {pno} out of range 1..{len(d_slides)} in {src_abs}")

            orig_slide_part = d_slides[pno - 1]
            is_anchor = src_abs == anchor_abs
            tag_pref = "anc" if is_anchor else f"dnr{out_i}"

            sl_root = ET.fromstring(d_map[orig_slide_part])
            orig_rels_p = _rels_path_for(orig_slide_part)
            sl_rels = (
                ET.fromstring(d_map[orig_rels_p])
                if orig_rels_p in d_map
                else ET.Element(f"{{{REL_NS}}}Relationships")
            )
            dest_slide_part = f"ppt/slides/slide{out_i}.xml"
            used_rids = {r.get("Id") for r in sl_rels}

            def _alloc_rid() -> str:
                k = 1
                while f"rId{k}" in used_rids:
                    k += 1
                rid_s = f"rId{k}"
                used_rids.add(rid_s)
                return rid_s

            def _import_foreign_rids_in_subtree(el_sub: ET._Element, owner_part: str) -> None:
                owner_rels_p = _rels_path_for(owner_part)
                if owner_rels_p not in d_map:
                    return
                o_r2el = {r.get("Id"): r for r in ET.fromstring(d_map[owner_rels_p])}
                for node in el_sub.iter():
                    for ak, av in list(node.attrib.items()):
                        if ak in (f"{{{R_NS}}}embed", f"{{{R_NS}}}link", f"{{{R_NS}}}id") and av in o_r2el:
                            orel = o_r2el[av]
                            if orel.get("TargetMode") == "External":
                                continue
                            otgt = _resolve_rel_target(owner_part, orel.get("Target", ""))
                            mapped = _copy_donor_part_recursive(src_abs, d_map, d_def, d_ovr, otgt, tag_pref)
                            nrid = _alloc_rid()
                            nrel = ET.SubElement(sl_rels, f"{{{REL_NS}}}Relationship")
                            nrel.set("Id", nrid)
                            nrel.set("Type", orel.get("Type") or "")
                            nrel.set("Target", posixpath.relpath(mapped, "ppt/slides"))
                            node.set(ak, nrid)

            if not is_anchor:
                _scale_top_level_shapes_if_needed(sl_root, d_sz, anchor_sz)
                if bg_mode == "donor":
                    inh_bg, bg_owner, inh_backdrops, donor_clr_lookup = _extract_inherited_bg_with_clr_map(d_map, orig_slide_part)
                    cSld_cur = sl_root.find(f"{{{P_NS}}}cSld")
                    own_bg = cSld_cur.find(f"{{{P_NS}}}bg") if cSld_cur is not None else None
                    if own_bg is not None and cSld_cur is not None:
                        resolved_own = _resolve_scheme_colors_in_bg_el(own_bg, donor_clr_lookup)
                        if resolved_own is not own_bg:
                            idx_bg = list(cSld_cur).index(own_bg)
                            cSld_cur.remove(own_bg)
                            cSld_cur.insert(idx_bg, resolved_own)
                    elif inh_bg is not None and bg_owner is not None:
                        _import_foreign_rids_in_subtree(inh_bg, bg_owner)
                        if cSld_cur is not None:
                            cSld_cur.insert(0, inh_bg)
                            bg_transplanted += 1
                    if inh_backdrops:
                        sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
                        if sp_tree is not None:
                            ins_pos = 2
                            max_id = max(
                                [int(nv.get("id", "1")) for nv in sp_tree.findall(f".//{{{P_NS}}}cNvPr") if nv.get("id", "").isdigit()] or [10]
                            )
                            for bd_sh, bd_owner in inh_backdrops:
                                _import_foreign_rids_in_subtree(bd_sh, bd_owner)
                                for nv in bd_sh.findall(f".//{{{P_NS}}}cNvPr"):
                                    max_id += 1
                                    nv.set("id", str(max_id))
                                _scale_shape_element_if_needed(bd_sh, d_sz, anchor_sz)
                                sp_tree.insert(ins_pos, bd_sh)
                                ins_pos += 1
                            bg_transplanted += 1

            # Remap slide's own relationships (keep anchor's own layout intact; re-parent donors onto clean blank layout!)
            for rel in list(sl_rels):
                if rel.get("TargetMode") == "External":
                    continue
                rtype = rel.get("Type") or ""
                if rtype in (REL_TYPE_NOTES, REL_TYPE_COMMENTS, REL_TYPE_TAGS):
                    sl_rels.remove(rel)
                    continue
                if rtype == REL_TYPE_LAYOUT:
                    if not is_anchor:
                        rel.set("Target", posixpath.relpath(clean_layout_path, "ppt/slides"))
                    else:
                        tgt = _resolve_rel_target(orig_slide_part, rel.get("Target", ""))
                        rel.set("Target", posixpath.relpath(tgt, "ppt/slides"))
                    continue
                if rtype.endswith("/slide"):
                    sl_rels.remove(rel)
                    continue
                tgt = _resolve_rel_target(orig_slide_part, rel.get("Target", ""))
                mapped_tgt = _copy_donor_part_recursive(src_abs, d_map, d_def, d_ovr, tgt, tag_pref)
                rel.set("Target", posixpath.relpath(mapped_tgt, "ppt/slides"))

            _sanitize_slide_xml_tree(sl_root)
            dest_map[dest_slide_part] = ET.tostring(sl_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            dest_map[_rels_path_for(dest_slide_part)] = ET.tostring(sl_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")
            dest_overrides[dest_slide_part] = CT_SLIDE
            new_slide_paths.append(dest_slide_part)

        # Update ppt/presentation.xml <p:sldIdLst> + presentation.xml.rels
        pres_root = ET.fromstring(dest_map["ppt/presentation.xml"])
        pres_rels = ET.fromstring(dest_map["ppt/_rels/presentation.xml.rels"])
        used_p_rids = set()
        for rel in list(pres_rels):
            if rel.get("Type") == REL_TYPE_SLIDE:
                pres_rels.remove(rel)
            else:
                used_p_rids.add(rel.get("Id"))

        sld_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
        if sld_lst is None:
            sld_lst = ET.SubElement(pres_root, f"{{{P_NS}}}sldIdLst")
        for old_el in list(sld_lst):
            sld_lst.remove(old_el)

        pr_idx = 1
        for s_idx, sp_p in enumerate(new_slide_paths):
            while f"rId{pr_idx}" in used_p_rids:
                pr_idx += 1
            prid = f"rId{pr_idx}"
            used_p_rids.add(prid)
            rel_el = ET.SubElement(pres_rels, f"{{{REL_NS}}}Relationship")
            rel_el.set("Id", prid)
            rel_el.set("Type", REL_TYPE_SLIDE)
            rel_el.set("Target", posixpath.relpath(sp_p, "ppt"))
            sid_el = ET.SubElement(sld_lst, f"{{{P_NS}}}sldId")
            sid_el.set("id", str(256 + s_idx))
            sid_el.set(f"{{{R_NS}}}id", prid)

        dest_map["ppt/presentation.xml"] = ET.tostring(pres_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        dest_map["ppt/_rels/presentation.xml.rels"] = ET.tostring(pres_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")

        # Update [Content_Types].xml
        dest_map["[Content_Types].xml"] = _rebuild_content_types_xml(
            dest_map["[Content_Types].xml"], dest_defaults, dest_overrides
        )

        strip_audio_video_and_broken_slide_links(dest_map, set(new_slide_paths), strip_av=True, drop_notes=True)
        gc_stats = _gc_and_pack_pptx(dest_map, target_out, max_raster_dim=2048)

        distinct_srcs = {str(Path(it["src"]).resolve()) for it in seq if it.get("src")}
        has_donors = any(it.get("source_role") == "donor" for it in seq) or len(distinct_srcs) > 1
        hue_align_stats: Optional[dict[str, Any]] = None
        if recipe.get("align_donor_hues", True) and has_donors:
            from .full_stack_recolor import align_donor_slides_to_anchor_hue
            align_seq = [
                (
                    it
                    if it.get("source_role")
                    else {
                        **it,
                        "source_role": (
                            "anchor"
                            if str(Path(it["src"]).resolve()) == anchor_abs
                            else "donor"
                        ),
                    }
                )
                for it in seq
            ]
            hue_align_stats = align_donor_slides_to_anchor_hue(target_out, target_out, align_seq)

        return {
            "out_pptx": str(Path(target_out).resolve()),
            "slides": len(new_slide_paths),
            "bg_transplanted": bg_transplanted,
            "donors_recolored": len(recolored_srcs),
            "hue_align": hue_align_stats,
            **gc_stats,
        }
    finally:
        tmp_dir_obj.cleanup()


def graft_native_chart_or_table(
    target_pptx: str | Path,
    out_pptx: str | Path,
    *,
    target_slide_num: int,
    donor_pptx: str | Path,
    donor_slide_num: int,
    kind: str = "auto",
    frame_index: int = 0,
    target_box_pt: Optional[Tuple[float, float, float, float]] = None,
    replace_existing: bool = False,
) -> dict[str, Any]:
    """Losslessly graft a native `<c:chart>` (+ `.xlsx`) or `<a:tbl>` graphicFrame onto a slide.

    Args:
        target_pptx: Destination deck path.
        out_pptx: Output deck path (may equal `target_pptx`).
        target_slide_num: 1-based target slide index.
        donor_pptx: Source donor deck containing the styled native chart or table.
        donor_slide_num: 1-based donor slide index.
        kind: `'chart'`, `'table'`, or `'auto'` (prefers chart then table).
        frame_index: 0-based index among matching graphicFrames on the donor slide.
        target_box_pt: Optional `(x_pt, y_pt, w_pt, h_pt)` destination box. When omitted, scales
            donor geometry proportionally to match target slide dimensions.
        replace_existing: When True, removes matching existing graphicFrames (or those overlapping
            `target_box_pt`) on the target slide before inserting.
    """
    t_map = _read_zip_map(target_pptx)
    t_slides = _ordered_slide_paths(t_map)
    if target_slide_num < 1 or target_slide_num > len(t_slides):
        raise IndexError(f"target_slide_num {target_slide_num} out of range 1..{len(t_slides)}")
    t_slide_part = t_slides[target_slide_num - 1]
    t_def, t_ovr = _get_ct_lookup(t_map)
    t_sz = _slide_size_emu(t_map)

    d_abs = str(Path(donor_pptx).resolve())
    d_map = _read_zip_map(d_abs)
    d_slides = _ordered_slide_paths(d_map)
    if donor_slide_num < 1 or donor_slide_num > len(d_slides):
        raise IndexError(f"donor_slide_num {donor_slide_num} out of range 1..{len(d_slides)}")
    d_slide_part = d_slides[donor_slide_num - 1]
    d_def, d_ovr = _get_ct_lookup(d_map)
    d_sz = _slide_size_emu(d_map)

    d_root = ET.fromstring(d_map[d_slide_part])
    d_tree = d_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if d_tree is None:
        raise RuntimeError(f"Donor slide {donor_slide_num} has no spTree")

    C_URI = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    T_URI = "http://schemas.openxmlformats.org/drawingml/2006/table"

    def _classify_gf(gf: ET._Element) -> Optional[str]:
        gd = gf.find(f".//{{{A_NS}}}graphicData")
        if gd is None:
            return None
        uri = gd.get("uri") or ""
        if C_URI in uri or gd.find(".//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart") is not None:
            return "chart"
        if T_URI in uri or gd.find(f".//{{{A_NS}}}tbl") is not None:
            return "table"
        return None

    candidates: list[Tuple[str, ET._Element]] = []
    for gf in d_tree.findall(f".//{{{P_NS}}}graphicFrame"):
        g_kind = _classify_gf(gf)
        if g_kind is None:
            continue
        if kind == "auto" or kind == g_kind:
            candidates.append((g_kind, gf))
    if not candidates:
        raise RuntimeError(f"No native '{kind}' graphicFrame found on donor slide {donor_slide_num}")
    if kind == "auto":
        charts = [c for c in candidates if c[0] == "chart"]
        candidates = charts if charts else candidates
    sel_kind, src_gf = candidates[max(0, min(frame_index, len(candidates) - 1))]
    grafted = copy.deepcopy(src_gf)

    # Resolve donor slide -> layout/target proportions or explicit target_box_pt
    EMU_PER_PT = 12700
    xf = grafted.find(f"{{{P_NS}}}xfrm")
    if target_box_pt is not None and xf is not None:
        tx, ty, tw, th = (float(v) for v in target_box_pt)
        off = xf.find(f"{{{A_NS}}}off")
        ext = xf.find(f"{{{A_NS}}}ext")
        old_cx = int(ext.get("cx", "0") or 0) if ext is not None else 0
        new_cx = max(EMU_PER_PT, int(round(tw * EMU_PER_PT)))
        if off is not None:
            off.set("x", str(int(round(tx * EMU_PER_PT))))
            off.set("y", str(int(round(ty * EMU_PER_PT))))
        if ext is not None:
            ext.set("cx", str(new_cx))
            ext.set("cy", str(max(EMU_PER_PT, int(round(th * EMU_PER_PT)))))
        # Proportionally scale table column widths to prevent overflow when grafting <a:tbl>
        tbl = grafted.find(f".//{{{A_NS}}}tbl")
        if tbl is not None and old_cx > 0:
            grid = tbl.find(f"{{{A_NS}}}tblGrid")
            if grid is not None:
                cols = grid.findall(f"{{{A_NS}}}gridCol")
                sum_w = sum(max(1, int(c.get("w", "1"))) for c in cols)
                if sum_w > 0:
                    for ci, col in enumerate(cols):
                        w_val = int(round(int(col.get("w", "1")) * (new_cx / float(sum_w))))
                        col.set("w", str(max(EMU_PER_PT, w_val)))
    else:
        _scale_shape_element_if_needed(grafted, d_sz, t_sz)

    t_root = ET.fromstring(t_map[t_slide_part])
    t_tree = t_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if t_tree is None:
        raise RuntimeError(f"Target slide {target_slide_num} has no spTree")

    if replace_existing:
        for ch in list(t_tree):
            if ch.tag == f"{{{P_NS}}}graphicFrame" and _classify_gf(ch) == sel_kind:
                t_tree.remove(ch)

    t_rels_p = _rels_path_for(t_slide_part)
    t_rels = ET.fromstring(t_map[t_rels_p]) if t_rels_p in t_map else ET.Element(f"{{{REL_NS}}}Relationships")
    used_rids = {r.get("Id") for r in t_rels}
    copied_parts: dict[Tuple[str, str], str] = {}
    counter_ref = [1]
    _remap_subtree_rids(
        grafted,
        d_slide_part,
        t_slide_part,
        d_abs,
        d_map,
        d_def,
        d_ovr,
        f"grf{target_slide_num}",
        t_map,
        t_def,
        t_ovr,
        t_rels,
        used_rids,
        copied_parts,
        counter_ref,
        passthrough_non_chart=False,
    )

    max_id = max(
        [int(nv.get("id", "1")) for nv in t_tree.findall(f".//{{{P_NS}}}cNvPr") if nv.get("id", "").isdigit()] or [10]
    )
    for nv in grafted.findall(f".//{{{P_NS}}}cNvPr"):
        max_id += 1
        nv.set("id", str(max_id))
        if not nv.get("name"):
            nv.set("name", f"Grafted_{sel_kind}_{max_id}")

    t_tree.append(grafted)
    t_map[t_slide_part] = ET.tostring(t_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    t_map[t_rels_p] = ET.tostring(t_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")
    t_map["[Content_Types].xml"] = _rebuild_content_types_xml(t_map["[Content_Types].xml"], t_def, t_ovr)

    gc_stats = _gc_and_pack_pptx(t_map, out_pptx, max_raster_dim=2048)
    return {
        "out_pptx": str(Path(out_pptx).resolve()),
        "target_slide": target_slide_num,
        "donor_slide": donor_slide_num,
        "kind": sel_kind,
        **gc_stats,
    }

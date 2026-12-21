"""Mine and instantiate multi-asset Craft Motifs (vectors + M5 RGBA 3D props + M3 visual windows)."""
from __future__ import annotations

from copy import deepcopy
import json
from pathlib import Path
import posixpath
import re
import math

from lxml import etree as ET

from ..ooxml.cascade import materialize_element_cascade, sanitize_transferred_subtree
from ..ooxml.motif_reflow import (
    _strip_data_token_attrs,
    bind_clean_kinsoku_text,
    classify_card_slots,
    normalize_group_to_identity_space,
    pack_shapes_as_group,
    read_box_emu,
    resize_motif_preserving_aspect,
)
from ..ooxml.package import A, EMU, NS, P, Package, R, REL, digest, local, xml_bytes
from ..palettes import Palette, best_text_on, hex_to_oklch, recolor_motif_xml
from ..privacy.sanitizer import scrub_cnvpr_tree
from ..privacy.vendor_lexicon import VENDOR_ANYWHERE_RE
from ..vault.credentials import get_cache_root
from .media_recolor import (
    M1_BRAND_LOGO,
    M2_ALIEN_CUTOUT,
    M3_REPLACEABLE_PHOTO_SLOT,
    M4_ALPHA_FEATHER_SCRIM,
    M5_DECORATIVE_ICON,
    classify_slide_media,
    deck_consensus_logo_hashes,
    element_box_in,
    recolor_rgba_decoration_blob,
    strip_embedded_fonts_and_master_leaks,
)
from .shell_miner import extract_stage_shell_bundle

_SHAPE_TAGS = {P + k for k in ("sp", "pic", "grpSp", "cxnSp", "graphicFrame")}
# Placeholder prompts / donor leftovers plus every template-vendor mark (vendor list: privacy.vendor_lexicon only).
_DONOR_WATERMARK_RE = re.compile(
    r"(YOUR\s*LOGO|点击添加|单击此处|请输入|这里输入|文字是您思想的提炼|广西民族大学|" + VENDOR_ANYWHERE_RE.pattern + ")",
    re.IGNORECASE,
)


def _bank_motifs_dir() -> Path:
    d = get_cache_root() / "component_bank" / "motifs"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _texts(el: ET._Element) -> list[str]:
    return [t.text.strip() for t in el.findall(".//a:t", NS) if t.text and t.text.strip()]


def _has_visible_container(sp: ET._Element) -> bool:
    sp_pr = sp.find("p:spPr", NS)
    if sp_pr is None:
        return False
    if sp_pr.find("a:solidFill", NS) is not None or sp_pr.find("a:gradFill", NS) is not None:
        return True
    ln = sp_pr.find("a:ln", NS)
    if ln is not None and ln.find("a:noFill", NS) is None and (
        ln.find("a:solidFill", NS) is not None or ln.find("a:gradFill", NS) is not None
    ):
        return True
    return False


def _congruent(b1: tuple[float, float, float, float], b2: tuple[float, float, float, float], tol: float = 0.16) -> bool:
    _, _, w1, h1 = b1
    _, _, w2, h2 = b2
    if w1 <= 0.25 or h1 <= 0.25 or w2 <= 0.25 or h2 <= 0.25:
        return False
    return abs(w1 - w2) / max(w1, w2) <= tol and abs(h1 - h2) / max(h1, h2) <= tol


def _layout_pattern(boxes: list[tuple[float, float, float, float]]) -> str | None:
    if len(boxes) < 2:
        return None
    ys = [b[1] + b[3] * 0.5 for b in boxes]
    xs = [b[0] + b[2] * 0.5 for b in boxes]
    if max(ys) - min(ys) <= 0.45 and max(xs) - min(xs) >= 1.8:
        return "horizontal_row"
    if max(xs) - min(xs) <= 0.45 and max(ys) - min(ys) >= 1.2:
        return "vertical_stack"
    if len(boxes) >= 4 and len({round(y / 0.6) for y in ys}) >= 2 and len({round(x / 0.8) for x in xs}) >= 2:
        return "grid_matrix"
    return None


def _extract_media_and_scrub_motif(
    pkg: Package,
    slide_part: str,
    raw_grp: ET._Element,
    archetype: str,
    domain: str,
) -> tuple[ET._Element | None, dict[str, bytes], dict]:
    """Normalize a motif bundle keeping safe M5 RGBA 3D props and tagging M3 slots cleanly."""
    # Reject tables, charts, or vertical text boxes
    for node in [raw_grp] + list(raw_grp.iter()):
        if not isinstance(node.tag, str):
            continue
        loc = local(node)
        if loc in ("graphicFrame", "tbl", "chart"):
            return None, {}, {}
        if loc == "bodyPr" and node.get("vert", "horz") != "horz":
            return None, {}, {}

    slide_media_by_sid = {
        m["shape_id"]: m for m in classify_slide_media(pkg, slide_part) if m.get("shape_id")
    }
    rmap = {r["id"]: r["resolved"] for r in pkg.relationships(slide_part) if not r["external"]}

    mat = materialize_element_cascade(pkg, slide_part, raw_grp)
    grp = normalize_group_to_identity_space(mat)
    box = read_box_emu(grp)
    if box is None:
        return None, {}, {}
    gw_in, gh_in = box[2] / EMU, box[3] / EMU
    if gw_in < 1.3 or gh_in < 1.0 or gw_in > 8.2 or gh_in > 6.2:
        return None, {}, {}

    media_blobs: dict[str, bytes] = {}
    kept_m5 = 0
    m3_slots = 0

    for pic in list(grp.findall(".//p:pic", NS)):
        nv = pic.find("p:nvPicPr/p:cNvPr", NS)
        sid = nv.get("id") if nv is not None else None
        blip = pic.find("p:blipFill/a:blip", NS)
        if blip is None:
            if pic.getparent() is not None:
                pic.getparent().remove(pic)
            continue
        rid = blip.get(R + "embed", "")
        mp = rmap.get(rid)
        info = slide_media_by_sid.get(sid) if sid else None
        role = info["role"] if info else M5_DECORATIVE_ICON
        st = info.get("stats", {}) if info else {}
        if role in (M1_BRAND_LOGO, M2_ALIEN_CUTOUT) or not mp or mp not in pkg.parts:
            if pic.getparent() is not None:
                pic.getparent().remove(pic)
            continue
        blob = pkg.parts[mp]
        if len(blob) > 1_200_000 or mp.lower().endswith((".emf", ".wmf")):
            if pic.getparent() is not None:
                pic.getparent().remove(pic)
            continue
        # Drop multi-color complex opaque M5 rasters that are likely baked text
        pic_box = read_box_emu(pic)
        if role == M5_DECORATIVE_ICON and not st.get("has_alpha") and int(st.get("color_bins", 99)) > 20:
            if pic_box and pic_box[2] / EMU > 1.0 and pic_box[3] / EMU > 0.7:
                role = M3_REPLACEABLE_PHOTO_SLOT
        if role == M3_REPLACEABLE_PHOTO_SLOT:
            blip.set("data-slot", "m3_photo")
            blip.attrib.pop(R + "embed", None)
            m3_slots += 1
        else:
            key = f"m5_{digest(blob)[:12]}.png" if st.get("has_alpha") else f"m5_{digest(blob)[:12]}{posixpath.splitext(mp)[1].lower() or '.png'}"
            media_blobs[key] = blob
            blip.set(R + "embed", f"__MEDIA__:{key}")
            kept_m5 += 1

    # Clean stray blipFill inside vector shapes
    for bf in list(grp.findall(".//p:sp//a:blipFill", NS)):
        par = bf.getparent()
        if par is not None:
            par.remove(bf)

    # Strip other r:* attrs except our __MEDIA__ placeholder on blips
    for node in [grp] + list(grp.iter()):
        for k in list(node.attrib):
            if k == R + "embed" and (node.get(k) or "").startswith("__MEDIA__:"):
                continue
            if k.startswith("{" + NS["r"] + "}"):
                node.attrib.pop(k, None)

    joined = " ".join(_texts(grp))
    if _DONOR_WATERMARK_RE.search(joined) and len(joined) < 28:
        return None, {}, {}
    scrub_cnvpr_tree(grp)  # shape names like 公众号：康帅PPT16 must not reach the component bank

    slots = classify_card_slots(grp)
    if slots["title"] is None and slots["body"] is None:
        return None, {}, {}

    def _tokenize(sp_el: ET._Element | None, tok: str) -> int:
        if sp_el is None:
            return 0
        tx = sp_el.find("p:txBody", NS)
        if tx is None:
            return 0
        orig_len = len("".join(t.text or "" for t in tx.findall(".//a:t", NS)).strip())
        ps = tx.findall("a:p", NS)
        if not ps:
            return 0
        first_p = ps[0]
        for ex in ps[1:]:
            tx.remove(ex)
        runs = first_p.findall("a:r", NS)
        if not runs:
            return 0
        first_r = runs[0]
        for ex in runs[1:]:
            first_p.remove(ex)
        t_el = first_r.find("a:t", NS)
        if t_el is None:
            t_el = ET.SubElement(first_r, A + "t")
        t_el.text = tok
        return orig_len

    bcap = _tokenize(slots["badge"], "{{badge}}")
    tcap = _tokenize(slots["title"], "{{title}}")
    pcap = _tokenize(slots["body"], "{{body}}")
    for ex in slots["extra"]:
        if ex.getparent() is not None:
            ex.getparent().remove(ex)

    for tn in grp.findall(".//a:t", NS):
        v = (tn.text or "").strip()
        if v and v not in ("{{badge}}", "{{title}}", "{{body}}"):
            return None, {}, {}

    vis_shapes = sum(1 for sp in grp.findall(".//p:sp", NS) if _has_visible_container(sp)) + kept_m5 + m3_slots
    if vis_shapes < 2 or m3_slots > 1:
        return None, {}, {}

    has_grad = grp.find(".//a:gradFill", NS) is not None
    has_eff = grp.find(".//a:effectLst", NS) is not None
    has_cust = grp.find(".//a:custGeom", NS) is not None
    craft_score = vis_shapes * 2.4 + kept_m5 * 3.8 + m3_slots * 3.5 + (3.5 if has_grad else 0.0) + (3.0 if has_eff else 0.0) + (3.0 if has_cust else 0.0)
    meta = {
        "domain": domain,
        "archetype": archetype,
        "proto_box_in": [round(gw_in, 3), round(gh_in, 3)],
        "aspect": round(gw_in / max(0.1, gh_in), 2),
        "visual_shapes": vis_shapes,
        "kept_m5": kept_m5,
        "m3_slots": m3_slots,
        "has_badge": slots["badge"] is not None,
        "has_title": slots["title"] is not None,
        "has_body": slots["body"] is not None,
        "badge_cap": bcap,
        "title_cap": tcap,
        "body_cap": pcap,
        "craft_score": round(craft_score, 2),
        "media_keys": sorted(media_blobs),
    }
    return grp, media_blobs, meta


def mine_rich_motifs_from_pptx(pptx_path: Path, deck_id: str, domain: str) -> list[tuple[ET._Element, dict[str, bytes], dict]]:
    """Extract multi-asset Craft Motifs (vectors + M5 RGBA props + M3 slots) from one donor PPTX."""
    pkg = strip_embedded_fonts_and_master_leaks(Package(pptx_path.read_bytes()))
    slides = pkg.slides()
    sw_e, sh_e = pkg.slide_size_emu()
    sw, sh = sw_e / EMU, sh_e / EMU
    out: list[tuple[ET._Element, dict[str, bytes], dict]] = []

    target_slides = slides[1:-1] if len(slides) >= 4 else slides
    for s_idx, sp in enumerate(target_slides, start=2):
        sroot = pkg.xml(sp)
        tree = sroot.find("p:cSld/p:spTree", NS)
        if tree is None:
            continue
        top_els = []
        for ch in tree:
            if not isinstance(ch.tag, str) or ch.tag not in _SHAPE_TAGS or local(ch) == "graphicFrame":
                continue
            be = read_box_emu(ch)
            if be is None:
                continue
            bi = (be[0] / EMU, be[1] / EMU, be[2] / EMU, be[3] / EMU)
            if bi[1] + bi[3] <= 1.45 and (bi[2] >= 5.0 or bi[3] <= 0.65):
                continue
            if bi[1] >= sh - 0.90 or bi[2] >= sw * 0.88 and bi[3] >= sh * 0.80:
                continue
            if bi[0] < -0.35 or bi[1] < 0.0 or bi[0] + bi[2] > sw + 0.35 or bi[1] + bi[3] > sh + 0.35:
                continue
            nv = ch.find("p:nvSpPr/p:cNvPr", NS)
            if nv is None:
                nv = ch.find("p:nvGrpSpPr/p:cNvPr", NS)
            if nv is None:
                nv = ch.find("p:nvPicPr/p:cNvPr", NS)
            sid = nv.get("id") if nv is not None else None
            top_els.append((ch, bi, sid))

        # Path 1: Explicit groups K=2..6 (including M5/M3 pics inside!)
        grps = [(ch, b, sid) for (ch, b, sid) in top_els if local(ch) == "grpSp" and len(_texts(ch)) >= 1]
        used_g: set[str] = set()
        for i, (gi, bi, si) in enumerate(grps):
            if si in used_g:
                continue
            cluster = [(gi, bi, si)]
            for gj, bj, sj in grps[i + 1 :]:
                if sj not in used_g and _congruent(bi, bj):
                    cluster.append((gj, bj, sj))
            if 2 <= len(cluster) <= 6:
                pat = _layout_pattern([c[1] for c in cluster])
                if pat:
                    for _, _, su in cluster:
                        if su:
                            used_g.add(su)
                    arch = "process_flow" if pat == "horizontal_row" and len(cluster) >= 4 else "bento_cards"
                    grp_el, blobs, meta = _extract_media_and_scrub_motif(pkg, sp, cluster[0][0], arch, domain)
                    if grp_el is not None:
                        meta.update({"source_deck": deck_id, "page": s_idx, "native_k": len(cluster), "layout_pattern": pat})
                        out.append((grp_el, blobs, meta))

        # Path 2: Shape-Soup containers with attached badges, M5 glass/pedestals, and M3 photo frames
        containers = [
            (ch, b, sid) for (ch, b, sid) in top_els
            if local(ch) in ("sp", "pic") and 1.4 <= b[2] <= 5.8 and 1.0 <= b[3] <= 5.4 and (_has_visible_container(ch) or local(ch) == "pic")
        ]
        used_c: set[str] = set()
        for i, (ci, bi, si) in enumerate(containers):
            if si in used_c or len(_texts(ci)) == 0 and local(ci) == "pic":
                continue
            cluster = [(ci, bi, si)]
            for cj, bj, sj in containers[i + 1 :]:
                if sj not in used_c and _congruent(bi, bj, tol=0.14):
                    cluster.append((cj, bj, sj))
            if not (2 <= len(cluster) <= 6):
                continue
            pat = _layout_pattern([c[1] for c in cluster])
            if not pat:
                continue
            for _, _, su in cluster:
                if su:
                    used_c.add(su)
            c_sids = {c[2] for c in cluster}
            unit0 = [cluster[0][0]]
            cb = cluster[0][1]
            for sib, sb, s_sid in top_els:
                if s_sid in c_sids or sb[2] > bi[2] * 1.40 or sb[3] > bi[3] * 1.40:
                    continue
                scx, scy = sb[0] + sb[2] * 0.5, sb[1] + sb[3] * 0.5
                if cb[0] - 0.14 <= scx <= cb[0] + cb[2] + 0.14 and cb[1] - 0.25 <= scy <= cb[1] + cb[3] + 0.25:
                    unit0.append(sib)
            if len(unit0) < 2 or sum(len(_texts(e)) for e in unit0) < 1:
                continue
            packed = pack_shapes_as_group([deepcopy(e) for e in unit0], group_id=950 + i, name=f"{deck_id}_p{s_idx}")
            arch = "process_flow" if pat == "horizontal_row" and len(cluster) >= 4 else "bento_cards"
            grp_el, blobs, meta = _extract_media_and_scrub_motif(pkg, sp, packed, arch, domain)
            if grp_el is not None:
                meta.update({"source_deck": deck_id, "page": s_idx, "native_k": len(cluster), "layout_pattern": pat})
                out.append((grp_el, blobs, meta))

    return out


def retrieve_rich_motifs(
    domain: str,
    archetype: str = "bento_cards",
    *,
    limit: int = 4,
    used_ids: set[str] | None = None,
) -> list[tuple[dict, ET._Element, dict[str, bytes]]]:
    idx_path = _bank_motifs_dir().parent / "motifs_index.json"
    if not idx_path.is_file():
        return []
    entries = json.loads(idx_path.read_text(encoding="utf-8"))
    used = used_ids or set()
    scored = []
    for e in entries:
        sc = float(e.get("craft_score", 0.0))
        if e.get("domain") == domain:
            sc += 5.0
        if e.get("archetype") == archetype:
            sc += 3.0
        if e.get("kept_m5", 0) > 0:
            sc += 3.0
        if e["motif_id"] in used:
            sc -= 8.0
        scored.append((sc, e))
    scored.sort(key=lambda x: -x[0])

    results: list[tuple[dict, ET._Element, dict[str, bytes]]] = []
    for _, meta in scored[:limit]:
        mdir = _bank_motifs_dir() / meta["motif_id"]
        xml_p = mdir / "group.xml"
        if not xml_p.is_file():
            continue
        blobs: dict[str, bytes] = {}
        for mk in meta.get("media_keys", []):
            mp = mdir / mk
            if mp.is_file():
                blobs[mk] = mp.read_bytes()
        results.append((meta, ET.fromstring(xml_p.read_bytes()), blobs))
    return results


def instantiate_rich_motif_grid(
    sp_tree: ET._Element,
    s_rels_root: ET._Element,
    new_parts: dict[str, bytes],
    prototype_grp: ET._Element,
    media_blobs: dict[str, bytes],
    units: list[dict],
    viewport_in: tuple[float, float, float, float],
    palette: Palette,
    *,
    columns: int | None = None,
    gap_in: float = 0.24,
    font_family: str = "Microsoft YaHei",
    min_font_pt: float = 10.5,
    start_id: int = 120,
    m3_visual_fn: Any = None,
) -> tuple[int, dict]:
    """Instantiate rich multi-asset Craft Motif cards with recolored M5 props and M3 visual slots."""
    n = len(units)
    if n == 0:
        return start_id, {"fits": True, "used_media": 0}
    cols = columns or (n if n <= 3 else (2 if n == 4 else 3))
    rows = math.ceil(n / cols)
    vx, vy, vw, vh = viewport_in
    cell_w = (vw - gap_in * max(0, cols - 1)) / cols
    cell_h = (vh - gap_in * max(0, rows - 1)) / rows

    nxt_id = start_id
    all_fit = True
    used_media = 0
    min_fitted = 99.0
    hl_clr = palette.accent if palette.is_dark_stage else palette.primary
    badge_fg = best_text_on(palette.primary, light_hex=palette.light, dark_hex=palette.dark)

    # Pre-recolor bundled M5 media once per grid
    recolored_m5: dict[str, tuple[str, bytes]] = {}
    for mk, blob in media_blobs.items():
        rec = recolor_rgba_decoration_blob(blob, palette) or blob
        ext = "png" if rec[:4] == b"\x89PNG" else "jpg"
        part = f"ppt/media/mtf5_{digest(rec)[:12]}.{ext}"
        if part not in new_parts:
            new_parts[part] = rec
        recolored_m5[mk] = (part, rec)

    def _register_rel(part_path: str) -> str:
        existing_rids = {el.get("Id") for el in s_rels_root if el.get("Id")}
        r_idx = 1
        while f"rIdMtf{r_idx}" in existing_rids:
            r_idx += 1
        rid = f"rIdMtf{r_idx}"
        ET.SubElement(
            s_rels_root,
            REL + "Relationship",
            Id=rid,
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
            Target=posixpath.relpath(part_path, "ppt/slides"),
        )
        return rid

    for idx, unit in enumerate(units):
        r_idx = idx // cols
        c_idx = idx % cols
        cx = vx + c_idx * (cell_w + gap_in)
        cy = vy + r_idx * (cell_h + gap_in)
        tbox = (round(cx * EMU), round(cy * EMU), round(cell_w * EMU), round(cell_h * EMU))

        inst = deepcopy(prototype_grp)
        sanitize_transferred_subtree(inst)
        recolor_motif_xml(inst, palette)
        _strip_data_token_attrs(inst)

        # Resolve M5 & M3 blips before adding to sp_tree
        for blip in list(inst.findall(".//a:blip", NS)):
            slot = blip.attrib.pop("data-slot", None)
            emb = blip.get(R + "embed", "")
            if slot == "m3_photo" and m3_visual_fn is not None:
                v_blob = m3_visual_fn(unit, idx)
                ext = "png" if v_blob[:4] == b"\x89PNG" else "jpg"
                mp = f"ppt/media/mtf3_{digest(v_blob)[:12]}.{ext}"
                if mp not in new_parts:
                    new_parts[mp] = v_blob
                blip.set(R + "embed", _register_rel(mp))
                used_media += 1
            elif emb.startswith("__MEDIA__:"):
                mk = emb.split(":", 1)[1]
                if mk in recolored_m5:
                    part_p, _ = recolored_m5[mk]
                    blip.set(R + "embed", _register_rel(part_p))
                    used_media += 1
                else:
                    pic = blip.getparent().getparent() if blip.getparent() is not None else None
                    if pic is not None and pic.getparent() is not None:
                        pic.getparent().remove(pic)

        inst, _ = resize_motif_preserving_aspect(inst, tbox)
        slots = classify_card_slots(inst)

        badge_txt = str(unit.get("badge") or f"{idx + 1:02d}")[:4]
        title_txt = str(unit.get("title") or "").strip()
        metric_txt = str(unit.get("metric") or "").strip()
        if metric_txt and title_txt:
            title_txt = f"{title_txt}  {metric_txt}"
        elif metric_txt:
            title_txt = metric_txt

        bullets = unit.get("bullets") or []
        body_raw = unit.get("body")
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
                slots["title"], [title_txt or f"要点 {idx + 1}"], box_in=tb_in, min_font_pt=11.5,
                forbid_calligraphy=True, clean_font_family=font_family, force_color_hex=palette.text_main,
            )
            min_fitted = min(min_fitted, tr["fitted_font_pt"])
            all_fit = all_fit and tr["fits"]
        if slots["body"] is not None:
            bb = read_box_emu(slots["body"])
            bb_in = (bb[2] / EMU, bb[3] / EMU) if bb else (cell_w * 0.88, cell_h * 0.55)
            br = bind_clean_kinsoku_text(
                slots["body"], body_paras, highlight_hex=hl_clr, box_in=bb_in, min_font_pt=min_font_pt,
                forbid_calligraphy=True, clean_font_family=font_family, force_color_hex=palette.text_muted,
            )
            min_fitted = min(min_fitted, br["fitted_font_pt"])
            all_fit = all_fit and br["fits"]
        for ex in slots["extra"]:
            if ex.getparent() is not None:
                ex.getparent().remove(ex)

        for cnv in inst.findall(".//p:cNvPr", NS):
            cnv.set("id", str(nxt_id))
            nxt_id += 1
        scrub_cnvpr_tree(inst)  # motifs banked before the vendor scrub still carry vendor shape names
        sp_tree.append(inst)

    return nxt_id, {"fits": all_fit, "used_media": used_media, "min_font_pt": min_fitted if min_fitted < 99.0 else 12.0}


_EXCLUDED_3D_DONORS = ("d006", "d013", "d135", "d165", "d169")


def build_component_bank() -> dict:
    """Mine StageShells and multi-asset Craft Motifs from all cached HF scientific and MS 3D donors."""
    cache = get_cache_root()
    ms_dir = cache / "ms_cool"
    hf_dir = cache / "hf_scientific" / "templates"

    shells_built: list[dict] = []
    motifs_all: list[tuple[ET._Element, dict[str, bytes], dict]] = []

    if ms_dir.is_dir():
        deck_files = sorted((ms_dir / "decks_full").glob("*.pptx")) if (ms_dir / "decks_full").is_dir() else []
        for idx, p in enumerate(deck_files[:8]):
            low_stem = p.stem.lower()
            sh_meta = extract_stage_shell_bundle(p, f"ms_{low_stem}", "flagship_3d")
            if sh_meta:
                shells_built.append(sh_meta)
            if any(tok in low_stem for tok in _EXCLUDED_3D_DONORS):
                continue
            try:
                motifs_all.extend(mine_rich_motifs_from_pptx(p, f"ms_{low_stem}", "flagship_3d"))
            except Exception:
                pass
        cap_files = sorted((ms_dir / "capsules").rglob("*.pptx")) if (ms_dir / "capsules").is_dir() else []
        for p in cap_files[:35]:
            low_stem = p.stem.lower()
            if any(tok in low_stem for tok in _EXCLUDED_3D_DONORS):
                continue
            try:
                motifs_all.extend(mine_rich_motifs_from_pptx(p, low_stem, "flagship_3d"))
            except Exception:
                pass

    if hf_dir.is_dir():
        hf_files = sorted(hf_dir.rglob("*.pptx"))
        for idx, p in enumerate(hf_files[:16]):
            sh_meta = extract_stage_shell_bundle(p, f"hf_{idx:02d}", "scientific")
            if sh_meta:
                shells_built.append(sh_meta)
            try:
                motifs_all.extend(mine_rich_motifs_from_pptx(p, f"hf_{idx:02d}", "scientific"))
            except Exception:
                pass

    # Save top deduplicated motifs per domain & archetype
    motifs_dir = _bank_motifs_dir()
    for sub in list(motifs_dir.iterdir()):
        if sub.is_dir():
            for f in sub.iterdir():
                f.unlink()
            sub.rmdir()

    motifs_all.sort(key=lambda x: -x[2].get("craft_score", 0.0))
    index_entries: list[dict] = []
    counts: dict[str, int] = {"scientific": 0, "flagship_3d": 0}
    seen_hashes: set[str] = set()
    for grp_el, blobs, meta in motifs_all:
        dom = meta["domain"]
        if not (meta.get("has_title") and meta.get("has_body")):
            continue
        if int(meta.get("title_cap", 0)) < 3 or int(meta.get("body_cap", 0)) < 8:
            continue
        if counts.get(dom, 0) >= 18:
            continue
        raw_xml = xml_bytes(grp_el)
        sig = digest(raw_xml)
        if sig in seen_hashes:
            continue
        seen_hashes.add(sig)
        counts[dom] = counts.get(dom, 0) + 1
        mid = f"{dom[:3]}_{meta['archetype'][:5]}_{counts[dom]:02d}"
        meta["motif_id"] = mid
        mdir = motifs_dir / mid
        mdir.mkdir(parents=True, exist_ok=True)
        (mdir / "group.xml").write_bytes(raw_xml)
        for mk, blob in blobs.items():
            (mdir / mk).write_bytes(blob)
        index_entries.append(meta)

    (motifs_dir.parent / "motifs_index.json").write_text(
        json.dumps(index_entries, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return {
        "shells": len(shells_built),
        "motifs": len(index_entries),
        "by_domain": counts,
    }

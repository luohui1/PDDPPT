"""Distill dual-corpus PPTX templates into copyright-clean pure-vector Craft Motifs and layout priors."""
from __future__ import annotations

from copy import deepcopy
import json
from pathlib import Path
import re

from lxml import etree as ET

from ..ooxml.cascade import (
    materialize_element_cascade,
    sanitize_transferred_subtree,
    unwrap_alternate_content,
)
from ..ooxml.motif_reflow import (
    classify_card_slots,
    normalize_group_to_identity_space,
    pack_shapes_as_group,
    read_box_emu,
)
from ..ooxml.package import EMU, NS, P, Package, digest, local
from ..palettes import hex_to_oklch
from ..privacy.sanitizer import scrub_cnvpr_tree
from ..privacy.vendor_lexicon import VENDOR_ANYWHERE_RE
from ..vault import HFScientificVault, LocalFolderVault, MSCoolVault
from .corpus_analyzer import analyze_pptx_anatomy, summarize_domain_priors

_SHAPE_TAGS = {P + k for k in ("sp", "pic", "grpSp", "cxnSp", "graphicFrame")}
_LIBRARY_DIR = Path(__file__).resolve().parents[1] / "library"

# Placeholder prompts plus every template-vendor mark (vendor list: privacy.vendor_lexicon only).
_DONOR_WATERMARK_RE = re.compile(
    r"(YOUR\s*LOGO|点击添加|单击此处|添加小标题|文字是您思想的提炼|Lorem\s+ipsum|中国像素|" + VENDOR_ANYWHERE_RE.pattern + ")",
    re.IGNORECASE,
)


def _texts(el: ET._Element) -> list[str]:
    return [t.text.strip() for t in el.findall(".//a:t", NS) if t.text and t.text.strip()]


def _is_chrome_box(box: tuple[float, float, float, float], sw: float, sh: float) -> bool:
    x, y, w, h = box
    if w >= sw * 0.88 and h >= sh * 0.82:
        return True
    if y + h <= 1.48 and (w >= 5.0 or h <= 0.65):
        return True
    if y >= sh - 0.90:
        return True
    return False


def _congruent_size(b1: tuple[float, float, float, float], b2: tuple[float, float, float, float], tol: float = 0.16) -> bool:
    _, _, w1, h1 = b1
    _, _, w2, h2 = b2
    if w1 <= 0.2 or h1 <= 0.2 or w2 <= 0.2 or h2 <= 0.2:
        return False
    return abs(w1 - w2) / max(w1, w2) <= tol and abs(h1 - h2) / max(h1, h2) <= tol


def _aligned_row_or_grid(boxes: list[tuple[float, float, float, float]]) -> str | None:
    if len(boxes) < 2:
        return None
    ys = [b[1] + b[3] * 0.5 for b in boxes]
    xs = [b[0] + b[2] * 0.5 for b in boxes]
    if max(ys) - min(ys) <= 0.45 and max(xs) - min(xs) >= 1.8:
        return "horizontal_row"
    if max(xs) - min(xs) <= 0.45 and max(ys) - min(ys) >= 1.2:
        return "vertical_stack"
    distinct_y = len({round(y / 0.6) for y in ys})
    distinct_x = len({round(x / 0.8) for x in xs})
    if len(boxes) >= 4 and distinct_y >= 2 and distinct_x >= 2:
        return "grid_matrix"
    return None


def _has_visible_container_style(sp: ET._Element) -> bool:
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
    if sp.find("p:style/a:fillRef", NS) is not None and sp_pr.find("a:noFill", NS) is None:
        return True
    return False


def _strip_embedded_rasters(el: ET._Element) -> bool:
    """Remove any <p:pic> icons or <a:blipFill> dependencies inside a motif group.

    Returns False if the element itself is a chart/table/vertical-text container that cannot be vectorized.
    """
    for node in [el] + list(el.iter()):
        if not isinstance(node.tag, str):
            continue
        loc = local(node)
        if loc in ("graphicFrame", "tbl", "chart"):
            return False
        if loc == "bodyPr" and node.get("vert", "horz") != "horz":
            return False

    # Remove <p:pic> nodes cleanly (small icons / alien photos)
    for pic in list(el.findall(".//p:pic", NS)):
        par = pic.getparent()
        if par is not None:
            par.remove(pic)

    # Replace any <a:blipFill> on vector shapes with clean tokenized solidFill or remove empty deco shapes
    for bf in list(el.findall(".//a:blipFill", NS)):
        par = bf.getparent()
        if par is None:
            continue
        if local(par) == "spPr":
            idx = list(par).index(bf)
            par.remove(bf)
            if par.find("a:solidFill", NS) is None and par.find("a:gradFill", NS) is None:
                sf = ET.Element("{" + NS["a"] + "}solidFill")
                ET.SubElement(sf, "{" + NS["a"] + "}srgbClr", val="FFFFFF").set("data-token", "surface")
                par.insert(idx, sf)
        else:
            par.remove(bf)

    # Strip any remaining r:* relationship attributes so motif XML is 100% self-contained
    for node in [el] + list(el.iter()):
        for k in list(node.attrib):
            if k.startswith("{" + NS["r"] + "}"):
                node.attrib.pop(k, None)
    return True


def _scrub_and_tokenize_motif(
    mat_grp: ET._Element,
    archetype: str,
    domain: str,
) -> tuple[ET._Element | None, dict]:
    """Sanitize donor text into ``{{badge}}``/``{{title}}``/``{{body}}`` and annotate semantic color tokens."""
    grp = normalize_group_to_identity_space(mat_grp)
    if not _strip_embedded_rasters(grp):
        return None, {}
    box = read_box_emu(grp)
    if box is None:
        return None, {}
    gw_in, gh_in = box[2] / EMU, box[3] / EMU
    if gw_in < 1.2 or gh_in < 0.9 or gw_in > 8.5 or gh_in > 6.2:
        return None, {}

    joined = " ".join(_texts(grp))
    if _DONOR_WATERMARK_RE.search(joined) and len(joined) < 25:
        return None, {}
    scrub_cnvpr_tree(grp)  # vendor shape names / alt text must not reach the motif library

    slots = classify_card_slots(grp)
    if slots["title"] is None and slots["body"] is None:
        return None, {}

    def _replace_slot_placeholder(sp_el: ET._Element | None, token_txt: str) -> int:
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
        for extra_p in ps[1:]:
            tx.remove(extra_p)
        runs = first_p.findall("a:r", NS)
        if not runs:
            return 0
        first_r = runs[0]
        for extra_r in runs[1:]:
            first_p.remove(extra_r)
        t_el = first_r.find("a:t", NS)
        if t_el is None:
            t_el = ET.SubElement(first_r, "{" + NS["a"] + "}t")
        t_el.text = token_txt
        return orig_len

    badge_cap = _replace_slot_placeholder(slots["badge"], "{{badge}}")
    title_cap = _replace_slot_placeholder(slots["title"], "{{title}}")
    body_cap = _replace_slot_placeholder(slots["body"], "{{body}}")
    for ex in slots["extra"]:
        par = ex.getparent()
        if par is not None:
            par.remove(ex)

    # Verify zero leftover raw donor text survives
    kept_tokens = {"{{badge}}", "{{title}}", "{{body}}"}
    for t_node in grp.findall(".//a:t", NS):
        val = (t_node.text or "").strip()
        if val and val not in kept_tokens:
            return None, {}

    # Require title above body when both exist
    if slots["title"] is not None and slots["body"] is not None:
        tb = read_box_emu(slots["title"])
        bb = read_box_emu(slots["body"])
        if tb is not None and bb is not None and tb[1] > bb[1] + 0.35 * EMU:
            return None, {}

    # Tag srgbClr nodes with semantic data-token for clean cross-palette recoloring
    sp_list = grp.findall(".//p:sp", NS)
    vis_shapes = 0
    has_cust_geom = False
    has_grad = False
    has_effect = False
    has_backing_card = False

    for sp_el in sp_list:
        sb = read_box_emu(sp_el)
        if sb is None:
            continue
        sw_in, sh_in = sb[2] / EMU, sb[3] / EMU
        area_frac = (sw_in * sh_in) / max(0.05, gw_in * gh_in)
        sp_pr = sp_el.find("p:spPr", NS)
        if sp_pr is None:
            continue
        if sp_pr.find("a:custGeom", NS) is not None:
            has_cust_geom = True
        if sp_pr.find("a:effectLst", NS) is not None:
            has_effect = True
        if sp_pr.find("a:gradFill", NS) is not None:
            has_grad = True
        if _has_visible_container_style(sp_el):
            vis_shapes += 1
        if area_frac >= 0.48 and _has_visible_container_style(sp_el):
            has_backing_card = True

        # Color role tagging
        is_text_only = sp_el in (slots["title"], slots["body"]) and not _has_visible_container_style(sp_el)
        if sp_el is slots["badge"]:
            for srgb in sp_pr.findall(".//a:srgbClr", NS):
                srgb.set("data-token", "primary")
        elif area_frac >= 0.45:
            for fill_tag in ("a:solidFill", "a:gradFill"):
                for srgb in sp_pr.findall(f"./{fill_tag}//a:srgbClr", NS):
                    l_val, c_val, _ = hex_to_oklch(srgb.get("val", "FFFFFF"))
                    srgb.set("data-token", "surface" if c_val < 0.09 or l_val > 0.78 or l_val < 0.25 else "primary")
            for srgb in sp_pr.findall("./a:ln//a:srgbClr", NS):
                srgb.set("data-token", "border")
        elif not is_text_only:
            # Small decorative bar/badge/divider
            role_tok = "accent" if (sw_in < 0.9 or sh_in < 0.45) else "primary"
            for srgb in sp_pr.findall(".//a:srgbClr", NS):
                srgb.set("data-token", role_tok)

        tx = sp_el.find("p:txBody", NS)
        if tx is not None:
            t_role = "text_muted" if sp_el is slots["body"] else ("text_main" if sp_el is slots["title"] else "light")
            for srgb in tx.findall(".//a:srgbClr", NS):
                srgb.set("data-token", t_role)

    if vis_shapes < 2 or not has_backing_card:
        return None, {}

    craft_score = (
        vis_shapes * 2.5
        + (4.0 if has_cust_geom else 0.0)
        + (3.5 if has_grad else 0.0)
        + (3.0 if has_effect else 0.0)
        + (2.5 if slots["badge"] is not None else 0.0)
        + (2.0 if (slots["title"] is not None and slots["body"] is not None) else 0.0)
    )
    meta = {
        "domain": domain,
        "archetype": archetype,
        "proto_box_in": [round(gw_in, 3), round(gh_in, 3)],
        "aspect": round(gw_in / max(0.1, gh_in), 2),
        "visual_shapes": vis_shapes,
        "has_cust_geom": has_cust_geom,
        "has_grad": has_grad,
        "has_effect": has_effect,
        "has_badge": slots["badge"] is not None,
        "has_title": slots["title"] is not None,
        "has_body": slots["body"] is not None,
        "badge_cap": badge_cap,
        "title_cap": title_cap,
        "body_cap": body_cap,
        "craft_score": round(craft_score, 2),
    }
    return grp, meta


def mine_pure_vector_motifs(pptx_path: Path, deck_id: str, domain: str) -> list[tuple[ET._Element, dict]]:
    """Extract, materialize, sanitize, and score pure-vector Craft Motifs from one `.pptx`."""
    pkg = Package(pptx_path.read_bytes())
    slides = pkg.slides()
    sw_emu, sh_emu = pkg.slide_size_emu()
    sw, sh = sw_emu / EMU, sh_emu / EMU
    candidates: list[tuple[ET._Element, dict]] = []

    target_slides = slides[1:-1] if len(slides) >= 4 else slides
    for s_idx, sp in enumerate(target_slides, start=2):
        sroot = pkg.xml(sp)
        tree = sroot.find("p:cSld/p:spTree", NS)
        if tree is None:
            continue
        top_els = []
        for ch in tree:
            if not isinstance(ch.tag, str) or ch.tag not in _SHAPE_TAGS:
                continue
            if local(ch) in ("pic", "graphicFrame"):
                continue
            b_emu = read_box_emu(ch)
            if b_emu is None:
                continue
            b_in = (b_emu[0] / EMU, b_emu[1] / EMU, b_emu[2] / EMU, b_emu[3] / EMU)
            if _is_chrome_box(b_in, sw, sh):
                continue
            if b_in[0] < -0.3 or b_in[1] < 0.0 or b_in[0] + b_in[2] > sw + 0.3 or b_in[1] + b_in[3] > sh + 0.3:
                continue
            nv = ch.find("p:nvSpPr/p:cNvPr", NS)
            if nv is None:
                nv = ch.find("p:nvGrpSpPr/p:cNvPr", NS)
            sid = nv.get("id") if nv is not None else None
            top_els.append((ch, b_in, sid))

        # Path 1: Explicit <p:grpSp> arrays (K=2..6)
        grp_items = [(ch, b, sid) for (ch, b, sid) in top_els if local(ch) == "grpSp" and len(_texts(ch)) >= 1]
        used_g: set[str] = set()
        for i, (gi, bi, si) in enumerate(grp_items):
            if si in used_g:
                continue
            cluster = [(gi, bi, si)]
            for gj, bj, sj in grp_items[i + 1 :]:
                if sj not in used_g and _congruent_size(bi, bj):
                    cluster.append((gj, bj, sj))
            if 2 <= len(cluster) <= 6:
                layout_kind = _aligned_row_or_grid([c[1] for c in cluster])
                if layout_kind:
                    for _, _, su in cluster:
                        if su:
                            used_g.add(su)
                    arch = "process_flow" if layout_kind == "horizontal_row" and len(cluster) >= 4 else "bento_cards"
                    mat = materialize_element_cascade(pkg, sp, cluster[0][0])
                    clean_grp, meta = _scrub_and_tokenize_motif(mat, arch, domain)
                    if clean_grp is not None:
                        meta.update({"source_deck": deck_id, "page": s_idx, "native_k": len(cluster), "layout_pattern": layout_kind})
                        candidates.append((clean_grp, meta))

        # Path 2: Ungrouped Shape-Soup card clusters (K=2..6)
        containers = [
            (ch, b, sid) for (ch, b, sid) in top_els
            if local(ch) == "sp" and 1.4 <= b[2] <= 5.8 and 1.0 <= b[3] <= 5.2 and _has_visible_container_style(ch)
        ]
        used_c: set[str] = set()
        for i, (ci, bi, si) in enumerate(containers):
            if si in used_c:
                continue
            cluster = [(ci, bi, si)]
            for cj, bj, sj in containers[i + 1 :]:
                if sj not in used_c and _congruent_size(bi, bj, tol=0.12):
                    cluster.append((cj, bj, sj))
            if not (2 <= len(cluster) <= 6):
                continue
            layout_kind = _aligned_row_or_grid([c[1] for c in cluster])
            if not layout_kind:
                continue
            for _, _, su in cluster:
                if su:
                    used_c.add(su)
            c_sids = {c[2] for c in cluster}
            unit0 = [cluster[0][0]]
            cb = cluster[0][1]
            for sib, sb, s_sid in top_els:
                if s_sid in c_sids or sb[2] > bi[2] * 1.45 or sb[3] > bi[3] * 1.45:
                    continue
                scx, scy = sb[0] + sb[2] * 0.5, sb[1] + sb[3] * 0.5
                if cb[0] - 0.12 <= scx <= cb[0] + cb[2] + 0.12 and cb[1] - 0.22 <= scy <= cb[1] + cb[3] + 0.22:
                    unit0.append(sib)
            if len(unit0) < 2 or sum(len(_texts(e)) for e in unit0) < 1:
                continue
            packed = pack_shapes_as_group([deepcopy(e) for e in unit0], group_id=900 + i, name=f"{deck_id}_p{s_idx}")
            mat = materialize_element_cascade(pkg, sp, packed)
            arch = "process_flow" if layout_kind == "horizontal_row" and len(cluster) >= 4 else "bento_cards"
            clean_grp, meta = _scrub_and_tokenize_motif(mat, arch, domain)
            if clean_grp is not None:
                meta.update({"source_deck": deck_id, "page": s_idx, "native_k": len(cluster), "layout_pattern": layout_kind})
                candidates.append((clean_grp, meta))

    return candidates


def run_distillation(
    *,
    hf_limit: int = 16,
    ms_capsule_limit: int = 24,
    ms_deck_limit: int = 3,
    local_dir: Path | None = None,
    output_dir: Path | None = None,
    download_fonts: bool = True,
) -> dict:
    """Download/mount representative decks, compute priors, and save top sanitized pure-vector Craft Motifs."""
    out_dir = output_dir or _LIBRARY_DIR
    motifs_dir = out_dir / "motifs"
    motifs_dir.mkdir(parents=True, exist_ok=True)
    for old in motifs_dir.glob("*.xml"):
        old.unlink()

    sci_records: list[dict] = []
    d3_records: list[dict] = []
    raw_motifs: list[tuple[ET._Element, dict]] = []

    if local_dir is not None:
        lv = LocalFolderVault(local_dir)
        for idx, p in enumerate(lv.list_templates(limit=hf_limit + ms_deck_limit)):
            sci_records.append(analyze_pptx_anatomy(p, "scientific"))
            raw_motifs.extend(mine_pure_vector_motifs(p, f"local_{idx:02d}", "scientific"))
    else:
        if hf_limit > 0:
            hf = HFScientificVault()
            if download_fonts:
                try:
                    hf.fetch_fonts()
                except Exception:
                    pass
            for item in hf.select_representative_templates(limit=hf_limit):
                try:
                    p = hf.fetch_template(item["path"])
                    sci_records.append(analyze_pptx_anatomy(p, "scientific"))
                    raw_motifs.extend(mine_pure_vector_motifs(p, item["code"], "scientific"))
                except Exception:
                    continue

        if ms_capsule_limit > 0 or ms_deck_limit > 0:
            ms = MSCoolVault()
            try:
                ms.fetch_bank()
            except Exception:
                pass
            if ms_capsule_limit > 0:
                for cap in ms.select_representative_capsules(limit=ms_capsule_limit):
                    try:
                        p = ms.fetch_file(cap["path"])
                        d3_records.append(analyze_pptx_anatomy(p, "flagship_3d"))
                        raw_motifs.extend(mine_pure_vector_motifs(p, cap["name"][:-5], "flagship_3d"))
                    except Exception:
                        continue
            if ms_deck_limit > 0:
                for dk in ms.select_compact_full_decks(limit=ms_deck_limit):
                    try:
                        p = ms.fetch_file(dk["path"])
                        d3_records.append(analyze_pptx_anatomy(p, "flagship_3d"))
                        raw_motifs.extend(mine_pure_vector_motifs(p, dk["name"][:-5], "flagship_3d"))
                    except Exception:
                        continue

    # Deduplicate and retain top 36 highest-craft pure-vector motifs balanced across domains
    raw_motifs.sort(key=lambda item: (-item[1]["craft_score"], -int(item[1]["has_badge"]), -item[1]["visual_shapes"]))
    kept: list[dict] = []
    seen_sigs: set[tuple] = set()
    domain_counts = {"scientific": 0, "flagship_3d": 0}

    for grp, meta in raw_motifs:
        sig = (
            meta["domain"],
            meta["archetype"],
            meta["visual_shapes"],
            round(meta["aspect"], 1),
            meta["has_cust_geom"],
        )
        if sig in seen_sigs:
            continue
        if domain_counts[meta["domain"]] >= 20:
            continue
        seen_sigs.add(sig)
        domain_counts[meta["domain"]] += 1

        xml_str = ET.tostring(grp, encoding="unicode")
        m_hash = digest(xml_str.encode("utf-8"))[:10]
        motif_id = f"{meta['domain']}_{meta['archetype']}_{len(kept)+1:02d}_{m_hash}"
        (motifs_dir / f"{motif_id}.xml").write_text(xml_str, encoding="utf-8")

        meta_out = {
            "motif_id": motif_id,
            "xml_file": f"motifs/{motif_id}.xml",
            **meta,
        }
        kept.append(meta_out)
        if len(kept) >= 40:
            break

    priors = {
        "version": "0.1.0",
        "scientific": summarize_domain_priors(sci_records, "scientific"),
        "flagship_3d": summarize_domain_priors(d3_records, "flagship_3d"),
    }
    (out_dir / "priors.json").write_text(json.dumps(priors, ensure_ascii=False, indent=2), encoding="utf-8")
    (out_dir / "motifs_index.json").write_text(json.dumps(kept, ensure_ascii=False, indent=2), encoding="utf-8")
    return {
        "scientific_templates": len(sci_records),
        "flagship_3d_templates": len(d3_records),
        "distilled_motifs": len(kept),
        "domain_counts": domain_counts,
        "priors_path": str(out_dir / "priors.json"),
        "motifs_index_path": str(out_dir / "motifs_index.json"),
    }

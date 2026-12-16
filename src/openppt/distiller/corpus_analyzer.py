"""Empirical OOXML anatomy analyzer producing dual-domain layout and craft priors."""
from __future__ import annotations

from pathlib import Path
import statistics

from lxml import etree as ET

from ..ooxml.motif_reflow import read_box_emu
from ..ooxml.package import EMU, NS, Package, local

_SHAPE_TAGS = {P_TAG := "{" + NS["p"] + "}" + k for k in ("sp", "pic", "grpSp", "cxnSp", "graphicFrame")}


def _percentile(vals: list[float], pct: float) -> float:
    if not vals:
        return 0.0
    s = sorted(vals)
    idx = min(len(s) - 1, max(0, round((len(s) - 1) * pct)))
    return float(s[idx])


def analyze_pptx_anatomy(pptx_path: Path, domain: str) -> dict:
    """Measure per-slide craft density, typography hierarchy, and geometry metrics."""
    pkg = Package(pptx_path.read_bytes())
    slides = pkg.slides()
    sw_emu, sh_emu = pkg.slide_size_emu()
    sw_in, sh_in = sw_emu / EMU, sh_emu / EMU

    slide_stats: list[dict] = []
    heading_pts: list[float] = []
    body_pts: list[float] = []
    header_bottoms: list[float] = []

    for sp in slides:
        root = pkg.xml(sp)
        tree = root.find("p:cSld/p:spTree", NS)
        if tree is None:
            continue
        sp_cnt = sum(1 for _ in tree.iter("{" + NS["p"] + "}sp"))
        grp_cnt = sum(1 for _ in tree.iter("{" + NS["p"] + "}grpSp"))
        pic_cnt = sum(1 for _ in tree.iter("{" + NS["p"] + "}pic"))
        cxn_cnt = sum(1 for _ in tree.iter("{" + NS["p"] + "}cxnSp"))
        cust_cnt = sum(1 for _ in tree.iter("{" + NS["a"] + "}custGeom"))
        grad_cnt = sum(1 for _ in tree.iter("{" + NS["a"] + "}gradFill"))
        eff_cnt = sum(1 for _ in tree.iter("{" + NS["a"] + "}effectLst"))
        tbl_cnt = sum(1 for _ in tree.iter("{" + NS["a"] + "}tbl"))
        chart_cnt = sum(1 for _ in tree.iter("{" + NS["c"] + "}chart"))

        for sp_el in tree.findall(".//p:sp", NS):
            tx = sp_el.find("p:txBody", NS)
            if tx is None:
                continue
            txt = "".join(t.text or "" for t in tx.findall(".//a:t", NS)).strip()
            if not txt:
                continue
            szs = [int(r.get("sz")) / 100.0 for r in tx.findall(".//a:rPr", NS) if (r.get("sz") or "").isdigit()]
            if not szs:
                continue
            max_sz = max(szs)
            box = read_box_emu(sp_el)
            if box is not None:
                bx, by, bw, bh = [v / EMU for v in box]
                if by <= 1.35 and by + bh <= 1.55 and bw >= 2.2 and len(txt) <= 35:
                    header_bottoms.append(round(by + bh, 3))
            if max_sz >= 20.0 and len(txt) <= 32:
                heading_pts.append(max_sz)
            elif 9.5 <= max_sz <= 16.5 and len(txt) >= 12:
                body_pts.append(max_sz)

        slide_stats.append(
            {
                "total_vector_shapes": sp_cnt + cxn_cnt,
                "sp": sp_cnt,
                "grpSp": grp_cnt,
                "pic": pic_cnt,
                "cxnSp": cxn_cnt,
                "custGeom": cust_cnt,
                "gradFill": grad_cnt,
                "effectLst": eff_cnt,
                "tbl": tbl_cnt,
                "chart": chart_cnt,
            }
        )

    return {
        "file": pptx_path.name,
        "domain": domain,
        "slide_count": len(slides),
        "aspect": round(sw_in / max(0.1, sh_in), 3),
        "slides": slide_stats,
        "heading_pts": heading_pts,
        "body_pts": body_pts,
        "header_bottoms": header_bottoms,
    }


def summarize_domain_priors(records: list[dict], domain: str) -> dict:
    """Aggregate empirical distributions across analyzed templates into compiler priors."""
    all_slides = [s for rec in records for s in rec.get("slides", [])]
    all_headings = [p for rec in records for p in rec.get("heading_pts", [])]
    all_bodies = [p for rec in records for p in rec.get("body_pts", [])]
    all_hdr_bots = [h for rec in records for h in rec.get("header_bottoms", [])]

    vec_counts = [float(s["total_vector_shapes"]) for s in all_slides]
    cust_counts = [float(s["custGeom"]) for s in all_slides]
    eff_counts = [float(s["effectLst"]) for s in all_slides]
    grad_counts = [float(s["gradFill"]) for s in all_slides]

    return {
        "domain": domain,
        "templates_analyzed": len(records),
        "slides_analyzed": len(all_slides),
        "vector_shapes_per_slide": {
            "median": round(_percentile(vec_counts, 0.50), 1),
            "p75": round(_percentile(vec_counts, 0.75), 1),
            "target_floor": 28 if domain == "scientific" else 30,
        },
        "cust_geom_per_slide_median": round(_percentile(cust_counts, 0.50), 1),
        "effect_lst_per_slide_median": round(_percentile(eff_counts, 0.50), 1),
        "grad_fill_per_slide_median": round(_percentile(grad_counts, 0.50), 1),
        "heading_pt": {
            "median": round(statistics.median(all_headings), 1) if all_headings else 24.0,
            "recommended_title_pt": 20.0 if domain == "scientific" else 22.0,
        },
        "body_pt": {
            "median": round(statistics.median(all_bodies), 1) if all_bodies else 13.0,
            "recommended_body_pt": 12.5 if domain == "scientific" else 13.0,
            "floor_pt": 10.5,
        },
        "header_bottom_median_in": round(statistics.median(all_hdr_bots), 3) if all_hdr_bots else 1.15,
        "safe_viewport_in": [0.55, 1.38, 12.23, 5.55] if domain == "scientific" else [0.55, 1.40, 12.23, 5.52],
    }

"""Main OpenPPT composer orchestrating IR normalization, layout splitting, multi-component assembly, and critic checks."""
from __future__ import annotations

from copy import deepcopy
import os
from pathlib import Path
from typing import Any

from lxml import etree as ET

from ..critic.auditor import audit_and_repair_package
from ..ir import OpenPPTBrief, SlideSpec
from ..ooxml.package import CT, NS, P, Package, REL, rels_path, xml_bytes
from ..ooxml.primitives import create_base_package
from ..palettes import get_palette
from .cards_solver import (
    build_bento_cards_slide,
    build_process_flow_slide,
    build_timeline_slide,
    build_versus_comparison_slide,
    split_overflowing_slides,
)
from .charts_tables import build_comparison_table_slide, build_data_chart_slide
from .diagrams import build_evidence_split_slide, build_roadmap_diagram_slide
from .stage_shells import (
    build_body_stage_chrome,
    build_closing_slide,
    build_cover_slide,
    build_section_slide,
    build_toc_slide,
)


def _attach_speaker_notes(
    pkg: Package,
    slide_part: str,
    notes_text: str,
    notes_idx: int,
    new_parts: dict[str, bytes],
    slide_rels_root: ET._Element,
    ct_root: ET._Element,
) -> None:
    if not notes_text or not notes_text.strip():
        return
    notes_part = f"ppt/notesSlides/notesSlide{notes_idx}.xml"
    notes_rels_part = f"ppt/notesSlides/_rels/notesSlide{notes_idx}.xml.rels"

    ns = ET.Element(P + "notes", nsmap={"p": NS["p"], "a": NS["a"], "r": NS["r"]})
    csld = ET.SubElement(ns, P + "cSld")
    tree = ET.SubElement(csld, P + "spTree")
    nvg = ET.SubElement(tree, P + "nvGrpSpPr")
    ET.SubElement(nvg, P + "cNvPr", id="1", name="")
    ET.SubElement(nvg, P + "cNvGrpSpPr")
    ET.SubElement(nvg, P + "nvPr")
    gsp = ET.SubElement(tree, P + "grpSpPr")
    ET.SubElement(gsp, "{" + NS["a"] + "}xfrm")

    sp = ET.SubElement(tree, P + "sp")
    nv = ET.SubElement(sp, P + "nvSpPr")
    ET.SubElement(nv, P + "cNvPr", id="2", name="Notes Placeholder")
    ET.SubElement(nv, P + "cNvSpPr")
    ET.SubElement(ET.SubElement(nv, P + "nvPr"), P + "ph", type="body", idx="1")
    ET.SubElement(sp, P + "spPr")
    tx = ET.SubElement(sp, P + "txBody")
    ET.SubElement(tx, "{" + NS["a"] + "}bodyPr")
    ET.SubElement(tx, "{" + NS["a"] + "}lstStyle")
    for line in notes_text.strip().splitlines():
        p = ET.SubElement(tx, "{" + NS["a"] + "}p")
        r = ET.SubElement(p, "{" + NS["a"] + "}r")
        ET.SubElement(r, "{" + NS["a"] + "}rPr", lang="zh-CN")
        ET.SubElement(r, "{" + NS["a"] + "}t").text = line
    new_parts[notes_part] = xml_bytes(ns)

    nr = ET.Element(REL + "Relationships", nsmap={None: NS["rel"]})
    ET.SubElement(
        nr, REL + "Relationship", Id="rId1",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
        Target=f"../slides/{slide_part.rsplit('/', 1)[-1]}",
    )
    new_parts[notes_rels_part] = xml_bytes(nr)

    ET.SubElement(
        slide_rels_root, REL + "Relationship", Id=f"rIdNotes{notes_idx}",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
        Target=f"../notesSlides/notesSlide{notes_idx}.xml",
    )
    ET.SubElement(
        ct_root, CT + "Override", PartName="/" + notes_part,
        ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
    )


def _has_local_pptx(mode: str, cache_dir: str | Path | None = None) -> bool:
    from ..vault.credentials import get_cache_root

    root = Path(cache_dir) if cache_dir else get_cache_root()
    sub_name = "ms_cool" if mode == "flagship_3d" else "hf_scientific"
    sub = root if root.name == sub_name else (root / sub_name)
    return sub.is_dir() and any(sub.rglob("*.pptx"))


def _templates_available(mode: str, cache_dir: str | Path | None = None) -> bool:
    from ..vault.credentials import get_cache_root

    if os.environ.get("OPENPPT_OFFLINE", "").strip() == "1":
        return _has_local_pptx(mode, cache_dir)

    root = Path(cache_dir) if cache_dir else get_cache_root()
    if mode == "flagship_3d":
        ms_root = root if root.name == "ms_cool" else (root / "ms_cool")
        if (ms_root / "catalog" / "cool_slide_bank_v11.json").is_file():
            return True
    else:
        seed_path = Path(__file__).resolve().parents[1] / "library" / "scientific_slide_bank_seed.json"
        if seed_path.is_file() or _has_local_pptx("scientific", cache_dir):
            return True
    return True


def build_deck(
    brief_input: OpenPPTBrief | dict[str, Any],
    out_path: Path | None = None,
    *,
    use_templates: bool = True,
    cache_dir: str | Path | None = None,
) -> tuple[bytes, dict]:
    """Compile an ``OpenPPTBrief`` (or raw dict/JSON) into a verified template-grade editable `.pptx`.

    When ``use_templates=True`` (and the brief represents a multi-slide deck), delegates to the v3
    lossless OOXML template-assembly and in-place rewriting engine (`compile_brief_via_templates`),
    fetching public cloud templates on demand if uncached. Falls back seamlessly to the pure-Python
    vector/motif engine when offline with no cached templates or when ``use_templates=False``.
    """
    brief_dict = (
        brief_input.model_dump() if isinstance(brief_input, OpenPPTBrief) else dict(brief_input)
    )
    eff_mode = str(brief_dict.get("mode") or "scientific")
    if use_templates and len(brief_dict.get("slides") or []) >= 3 and _templates_available(eff_mode, cache_dir):
        from ..rewriter.semantic_autobinder import compile_brief_via_templates

        has_local = _has_local_pptx(eff_mode, cache_dir)
        try:
            return compile_brief_via_templates(
                brief_dict,
                out_path=out_path,
                mode=eff_mode,
                palette=brief_dict.get("palette"),
                cache_dir=cache_dir,
            )
        except Exception:
            if has_local:
                raise

    brief = brief_input if isinstance(brief_input, OpenPPTBrief) else OpenPPTBrief.model_validate(brief_input)
    brief = split_overflowing_slides(brief)
    palette = get_palette(brief.palette, mode=brief.mode)

    total_pages = len(brief.slides)
    pkg = create_base_package(palette, slide_count=total_pages, font_family=brief.font_family)
    ct_root = deepcopy(pkg.xml("[Content_Types].xml"))
    new_parts: dict[str, bytes] = {}
    used_motifs: set[str] = set()
    chart_counter = 1
    notes_counter = 1
    slide_reports: list[dict] = []

    for idx, spec in enumerate(brief.slides):
        page_num = idx + 1
        sp = f"ppt/slides/slide{page_num}.xml"
        srp = rels_path(sp)
        s_root = deepcopy(pkg.xml(sp))
        tree = s_root.find("p:cSld/p:spTree", NS)
        assert tree is not None
        s_rels_root = deepcopy(pkg.xml(srp))

        arch = spec.archetype
        if arch == "cover":
            build_cover_slide(
                s_root, spec, brief, palette, start_id=10, s_rels_root=s_rels_root, new_parts=new_parts,
            )
            rep = {"page": page_num, "archetype": arch, "strategy": f"{brief.mode}_cover"}
        elif arch == "toc":
            build_toc_slide(
                s_root, spec, brief, palette, page_num=page_num, total_pages=total_pages,
                start_id=10, s_rels_root=s_rels_root, new_parts=new_parts,
            )
            rep = {"page": page_num, "archetype": arch, "strategy": f"{brief.mode}_toc"}
        elif arch == "section":
            build_section_slide(
                s_root, spec, brief, palette, page_num=page_num, total_pages=total_pages,
                start_id=10, s_rels_root=s_rels_root, new_parts=new_parts,
            )
            rep = {"page": page_num, "archetype": arch, "strategy": "section_divider"}
        elif arch == "closing":
            build_closing_slide(
                s_root, spec, brief, palette, page_num=page_num, total_pages=total_pages,
                start_id=10, s_rels_root=s_rels_root, new_parts=new_parts,
            )
            rep = {"page": page_num, "archetype": arch, "strategy": "closing_stage"}
        else:
            nxt, vp = build_body_stage_chrome(
                s_root, spec, brief, palette, page_num=page_num, total_pages=total_pages,
                start_id=10, s_rels_root=s_rels_root, new_parts=new_parts,
            )
            if arch == "bento_cards":
                _, s_rep = build_bento_cards_slide(
                    tree, spec, brief, palette, vp, start_id=nxt, used_motif_ids=used_motifs,
                    s_rels_root=s_rels_root, new_parts=new_parts,
                )
            elif arch == "process_flow":
                _, s_rep = build_process_flow_slide(
                    tree, spec, brief, palette, vp, start_id=nxt,
                    s_rels_root=s_rels_root, new_parts=new_parts,
                )
            elif arch == "versus_comparison":
                _, s_rep = build_versus_comparison_slide(
                    tree, spec, brief, palette, vp, start_id=nxt,
                    s_rels_root=s_rels_root, new_parts=new_parts,
                )
            elif arch == "timeline":
                _, s_rep = build_timeline_slide(
                    tree, spec, brief, palette, vp, start_id=nxt,
                    s_rels_root=s_rels_root, new_parts=new_parts,
                )
            elif arch == "roadmap_diagram":
                _, s_rep = build_roadmap_diagram_slide(
                    tree, spec, brief, palette, vp, start_id=nxt,
                    s_rels_root=s_rels_root, new_parts=new_parts,
                )
            elif arch == "evidence_split":
                _, s_rep = build_evidence_split_slide(
                    tree, spec, brief, palette, vp, start_id=nxt,
                    s_rels_root=s_rels_root, new_parts=new_parts,
                )
            elif arch == "data_chart":
                _, s_rep = build_data_chart_slide(
                    tree, s_rels_root, ct_root, new_parts, chart_counter, spec, brief, palette, vp, start_id=nxt,
                )
                if "chart_part" in s_rep:
                    chart_counter += 1
            elif arch == "comparison_table":
                _, s_rep = build_comparison_table_slide(
                    tree, spec, brief, palette, vp, start_id=nxt,
                    s_rels_root=s_rels_root, new_parts=new_parts,
                )
            else:
                _, s_rep = build_bento_cards_slide(
                    tree, spec, brief, palette, vp, start_id=nxt, used_motif_ids=used_motifs,
                    s_rels_root=s_rels_root, new_parts=new_parts,
                )
            rep = {"page": page_num, "archetype": arch, **s_rep}

        if spec.notes:
            _attach_speaker_notes(pkg, sp, spec.notes, notes_counter, new_parts, s_rels_root, ct_root)
            notes_counter += 1

        new_parts[sp] = xml_bytes(s_root)
        new_parts[srp] = xml_bytes(s_rels_root)
        slide_reports.append(rep)

    new_parts["[Content_Types].xml"] = xml_bytes(ct_root)
    built_pkg = Package(pkg.write(new_parts))
    repaired_pkg, audit_report = audit_and_repair_package(built_pkg, palette, auto_repair=True)

    all_unplaced: list[dict[str, Any]] = []
    for s_rep in slide_reports:
        for item in s_rep.get("unplaced") or []:
            all_unplaced.append({"slide": s_rep["page"], **item})
    audit_report["unplaced"] = all_unplaced
    audit_report["hard_issues"] = int(audit_report.get("hard_issues", 0)) + len(all_unplaced)

    if out_path is not None:
        out_p = Path(out_path)
        out_p.parent.mkdir(parents=True, exist_ok=True)
        out_p.write_bytes(repaired_pkg.source_bytes)

    report = {
        "topic": brief.topic,
        "mode": brief.mode,
        "palette": palette.name,
        "slide_count": total_pages,
        "slides": slide_reports,
        "audit": audit_report,
    }
    return repaired_pkg.source_bytes, report

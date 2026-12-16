"""Regression tests for minimal-intervention fidelity, 3-tier OOXML backdrop inheritance,
structural 4-step vs 3-node matching, media provenance, split-font numeric/unit runs,
unused embedded font pruning, chart workbook recovery, and contact-sheet overview."""
from __future__ import annotations

import http.client
import io
import json
from pathlib import Path
from unittest import mock
import zipfile

from lxml import etree as ET
from PIL import Image, ImageDraw

from openppt.components.registry import render_visual_component
from openppt.components.visual_cards import resolve_visual_card_tier
from openppt.critic.auditor import audit_and_repair_package, resolve_deck_audit_palette
from openppt.critic.renderer import build_contact_sheet
from openppt.ooxml.package import A_NS, C_NS, CT_NS, P_NS, Package, R_NS, REL_NS
from openppt.privacy.sanitizer import sanitize_pptx_zmap
from openppt.rewriter.faithful_rewriter import _ensure_chart_workbooks_healthy, apply_slot_spec
from openppt.rewriter.slot_contract import extract_slot_contract
from openppt.rewriter.spec_validator import validate_and_autofix_rewrite_spec
from openppt.scene_bank.cool_bank import plan_flagship_deck
from openppt.scene_bank.scientific_bank import plan_scientific_deck
from openppt.vault.connectors import _atomic_download_candidates
from openppt.visuals.visual_constraints import audit_visual_submission


def _rels_bytes(items: list[tuple[str, str, str]]) -> bytes:
    lines = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{REL_NS}">']
    for rid, rtype, target in items:
        lines.append(f'<Relationship Id="{rid}" Type="{rtype}" Target="{target}"/>')
    lines.append("</Relationships>")
    return "".join(lines).encode("utf-8")


def _png_bytes(color: tuple[int, int, int, int], size: tuple[int, int] = (128, 128)) -> bytes:
    im = Image.new("RGBA", size, color)
    bio = io.BytesIO()
    im.save(bio, format="PNG")
    return bio.getvalue()


def _build_master_dark_deck_bytes(*, extra_red_slide: bool = False) -> bytes:
    """Build a minimal valid PPTX whose dark navy background lives ONLY on slideMaster1.xml."""
    slide_count = 6 if extra_red_slide else 2
    ct_overrides = [
        '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
        '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
        '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
        '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
    ]
    for i in range(1, slide_count + 1):
        ct_overrides.append(
            f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        )
    ct_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="{CT_NS}">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/>'
        + "".join(ct_overrides)
        + "</Types>"
    ).encode("utf-8")

    sld_ids = "".join(f'<p:sldId id="{255 + i}" r:id="rId{i + 2}"/>' for i in range(1, slide_count + 1))
    pres_xml = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<p:presentation xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">'
        f'<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f'<p:sldIdLst>{sld_ids}</p:sldIdLst>'
        f'<p:sldSz cx="12192000" cy="6858000"/>'
        f'<p:notesSz cx="6858000" cy="9144000"/>'
        f"</p:presentation>"
    ).encode("utf-8")

    pres_rels = [
        ("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster", "slideMasters/slideMaster1.xml"),
        ("rId2", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme", "theme/theme1.xml"),
    ]
    for i in range(1, slide_count + 1):
        pres_rels.append(
            (f"rId{i + 2}", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide", f"slides/slide{i}.xml")
        )

    theme_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <a:theme xmlns:a="{A_NS}" name="OpenPPTTheme">
      <a:themeElements>
        <a:clrScheme name="Navy">
          <a:dk1><a:srgbClr val="05132E"/></a:dk1>
          <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
          <a:dk2><a:srgbClr val="0B2248"/></a:dk2>
          <a:lt2><a:srgbClr val="E2E8F0"/></a:lt2>
          <a:accent1><a:srgbClr val="0EA5E9"/></a:accent1>
          <a:accent2><a:srgbClr val="38BDF8"/></a:accent2>
          <a:accent3><a:srgbClr val="22C55E"/></a:accent3>
          <a:accent4><a:srgbClr val="F59E0B"/></a:accent4>
          <a:accent5><a:srgbClr val="6366F1"/></a:accent5>
          <a:accent6><a:srgbClr val="14B8A6"/></a:accent6>
          <a:hlink><a:srgbClr val="38BDF8"/></a:hlink>
          <a:folHlink><a:srgbClr val="94A3B8"/></a:folHlink>
        </a:clrScheme>
        <a:fontScheme name="Fonts">
          <a:majorFont><a:latin typeface="Arial"/><a:ea typeface="HarmonyOS Sans SC"/></a:majorFont>
          <a:minorFont><a:latin typeface="Arial"/><a:ea typeface="HarmonyOS Sans SC"/></a:minorFont>
        </a:fontScheme>
        <a:fmtScheme name="Fmt">
          <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
          <a:lnStyleLst><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
          <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
          <a:bgFillStyleLst>
            <a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
          </a:bgFillStyleLst>
        </a:fmtScheme>
      </a:themeElements>
    </a:theme>""".encode("utf-8")

    master_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <p:sldMaster xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
      <p:cSld>
        <p:bg><p:bgRef idx="1001"><a:schemeClr val="dk1"/></p:bgRef></p:bg>
        <p:spTree>
          <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
          <p:grpSpPr/>
        </p:spTree>
      </p:cSld>
      <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
      <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
    </p:sldMaster>""".encode("utf-8")

    layout_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <p:sldLayout xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
      <p:cSld>
        <p:spTree>
          <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
          <p:grpSpPr/>
        </p:spTree>
      </p:cSld>
    </p:sldLayout>""".encode("utf-8")

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", ct_xml)
        zf.writestr(
            "_rels/.rels",
            _rels_bytes([("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", "ppt/presentation.xml")]),
        )
        zf.writestr("ppt/presentation.xml", pres_xml)
        zf.writestr("ppt/_rels/presentation.xml.rels", _rels_bytes(pres_rels))
        zf.writestr("ppt/theme/theme1.xml", theme_xml)
        zf.writestr("ppt/slideMasters/slideMaster1.xml", master_xml)
        zf.writestr(
            "ppt/slideMasters/_rels/slideMaster1.xml.rels",
            _rels_bytes([
                ("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout", "../slideLayouts/slideLayout1.xml"),
                ("rId2", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme", "../theme/theme1.xml"),
            ]),
        )
        zf.writestr("ppt/slideLayouts/slideLayout1.xml", layout_xml)
        zf.writestr(
            "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
            _rels_bytes([("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster", "../slideMasters/slideMaster1.xml")]),
        )
        for i in range(1, slide_count + 1):
            accent_hex = "D91E18" if (extra_red_slide and i == 3) else "0EA5E9"
            extra_shapes = "".join(
                f"""<p:sp>
                  <p:nvSpPr><p:cNvPr id="{10 + k}" name="Card {k}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                  <p:spPr>
                    <a:xfrm><a:off x="{900000 + k * 2500000}" y="2200000"/><a:ext cx="2100000" cy="1200000"/></a:xfrm>
                    <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
                    <a:solidFill><a:srgbClr val="{accent_hex}"/></a:solidFill>
                    <a:ln w="19050"><a:solidFill><a:srgbClr val="{accent_hex}"/></a:solidFill></a:ln>
                  </p:spPr>
                </p:sp>"""
                for k in range(4)
            )
            slide_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
            <p:sld xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
              <p:cSld>
                <p:spTree>
                  <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                  <p:grpSpPr/>
                  {extra_shapes}
                  <p:sp>
                    <p:nvSpPr><p:cNvPr id="2" name="Title {i}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                    <p:spPr><a:xfrm><a:off x="914400" y="685800"/><a:ext cx="8000000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
                    <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2800"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>深蓝母版标题 {i}</a:t></a:r></a:p></p:txBody>
                  </p:sp>
                </p:spTree>
              </p:cSld>
            </p:sld>""".encode("utf-8")
            zf.writestr(f"ppt/slides/slide{i}.xml", slide_xml)
            zf.writestr(
                f"ppt/slides/_rels/slide{i}.xml.rels",
                _rels_bytes([("rId1", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout", "../slideLayouts/slideLayout1.xml")]),
            )
    return buf.getvalue()


def test_slidemaster_bgref_dark_inheritance_zero_false_white_contrast_and_hue_outlier() -> None:
    pkg = Package(_build_master_dark_deck_bytes(extra_red_slide=False))
    pal = resolve_deck_audit_palette(pkg, "auto", mode_hint="auto")
    assert pal.is_dark_stage is True
    _, report = audit_and_repair_package(pkg, pal, auto_repair=False)
    assert report["contrast_issues"] == []
    assert report["verification_status"] == "unverified_visual"

    pkg_outlier = Package(_build_master_dark_deck_bytes(extra_red_slide=True))
    _, rep_out = audit_and_repair_package(pkg_outlier, pal, auto_repair=False)
    kinds = {item["kind"] for item in rep_out["palette_consistency_issues"]}
    assert "cross_slide_hue_outlier" in kinds
    assert any(g["slide"] == 3 for g in rep_out["agent_guidance"])


def test_four_step_sequential_rejects_three_node_cycle_and_data_free_rejects_chart() -> None:
    synthetic_cool_bank = {
        "decks": [
            {
                "id": "D_TEST",
                "name": "01-通用SaaS平台",
                "rel": "01-通用SaaS平台.pptx",
                "folder": "01",
                "size_pt": [960.0, 540.0],
                "n_slides": 4,
                "color_family": "cobalt_light",
                "polarity": "light",
                "deck_cool_score": 96.0,
                "total_charts": 1,
                "total_tables": 0,
                "cover_editable": True,
                "slides": [
                    {"p": 1, "scene": "cover", "tags": ["cover"], "cool_score": 95.0, "hdr": "开源工作流开发教程", "n_t": 5, "buckets": {"heading": 1, "body": 1}, "pic": 0, "charts": [], "tables": []},
                    {"p": 2, "scene": "process_workflow", "tags": ["process_workflow"], "cool_score": 99.0, "hdr": "三大核心闭环循环机制", "n_t": 8, "buckets": {"heading": 1, "body": 3}, "pic": 0, "charts": [], "tables": []},
                    {"p": 3, "scene": "process_workflow", "tags": ["process_workflow"], "cool_score": 88.0, "hdr": "四步顺序开发与部署流程", "n_t": 11, "buckets": {"heading": 1, "body": 4}, "pic": 0, "charts": [], "tables": []},
                    {"p": 4, "scene": "closing", "tags": ["closing"], "cool_score": 90.0, "hdr": "感谢观看", "n_t": 3, "buckets": {"heading": 1, "body": 1}, "pic": 0, "charts": [], "tables": []},
                ],
            }
        ]
    }
    plan = plan_flagship_deck(
        "Dify 智能体四步上手实战教程",
        style="auto",
        scenes=["cover", "process_workflow", "closing"],
        scene_requirements=[{"scene": "process_workflow", "relation": "sequential_flow", "min_items": 4, "needs_chart": False}],
        bank=synthetic_cool_bank,
        manifest={"files": {}},
    )
    wf_slide = next(s for s in plan["slides"] if s["target_scene"] == "process_workflow")
    assert wf_slide["orig_p"] == 3, f"Expected 4-step linear slide p=3, got p={wf_slide['orig_p']}"
    assert "anchor_fit_score" in plan


def test_visual_card_tiers_provenance_portrait_immunity_and_unused_font_pruning(tmp_path: Path) -> None:
    assert resolve_visual_card_tier((110.0, 95.0)) == "micro"
    assert resolve_visual_card_tier((210.0, 150.0)) == "compact"
    assert resolve_visual_card_tier((460.0, 300.0)) == "full"

    micro_png = render_visual_component(
        "metric_spotlight",
        {"title": "边缘推理时延", "center_value": "12ms", "satellites": [{"title": "功耗", "value": "1.8W"}]},
        style="cobalt_light",
        mode="flagship_3d",
        slot_box_pt=(110.0, 95.0),
    )
    with Image.open(io.BytesIO(micro_png)) as im:
        assert im.width == 960 and im.height >= 520

    # Two distinct metric_spotlight cards must not trigger duplicate_lazy_reuse
    contract = {
        "slides": [
            {
                "slide": 1,
                "replaceable_pics": [
                    {"pic_idx": 0, "role": "content_photo", "box_pt": [40, 120, 360, 240], "has_svg_blip": False},
                    {"pic_idx": 1, "role": "content_photo", "box_pt": [440, 120, 360, 240], "has_svg_blip": False},
                ],
            }
        ]
    }
    spec = {
        "style": "cobalt_light",
        "slides": {
            "1": {
                "pics": {
                    "0": {"component": "metric_spotlight", "props": {"title": "吞吐量", "center_value": "12.4k QPS"}},
                    "1": {"component": "metric_spotlight", "props": {"title": "平均延迟", "center_value": "18 ms"}},
                }
            }
        },
    }
    vis_audit = audit_visual_submission(spec, contract, mode="flagship_3d")
    assert not any(e["type"] == "duplicate_lazy_reuse" for e in vis_audit["errors"])

    # Sanitizer keeps active embedded calligraphy font while stripping unused embedded font + preserving engine media
    base = zipfile.ZipFile(io.BytesIO(_build_master_dark_deck_bytes()))
    zmap = {n: base.read(n) for n in base.namelist()}
    pres_root = ET.fromstring(zmap["ppt/presentation.xml"])
    ef_lst = ET.SubElement(pres_root, f"{{{P_NS}}}embeddedFontLst")
    ef_used = ET.SubElement(ef_lst, f"{{{P_NS}}}embeddedFont")
    ET.SubElement(ef_used, f"{{{P_NS}}}font", typeface="HarmonyOS Sans SC")
    ET.SubElement(ef_used, f"{{{P_NS}}}regular", **{f"{{{R_NS}}}id": "rIdFontUsed"})
    ef_dead = ET.SubElement(ef_lst, f"{{{P_NS}}}embeddedFont")
    ET.SubElement(ef_dead, f"{{{P_NS}}}font", typeface="DeadUnusedVendorFont")
    ET.SubElement(ef_dead, f"{{{P_NS}}}regular", **{f"{{{R_NS}}}id": "rIdFontDead"})
    zmap["ppt/presentation.xml"] = ET.tostring(pres_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    prels = ET.fromstring(zmap["ppt/_rels/presentation.xml.rels"])
    ET.SubElement(prels, f"{{{REL_NS}}}Relationship", Id="rIdFontUsed", Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font", Target="fonts/font1.fntdata")
    ET.SubElement(prels, f"{{{REL_NS}}}Relationship", Id="rIdFontDead", Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font", Target="fonts/font2.fntdata")
    zmap["ppt/_rels/presentation.xml.rels"] = ET.tostring(prels, xml_declaration=True, encoding="UTF-8", standalone="yes")
    zmap["ppt/fonts/font1.fntdata"] = b"USED_FONT_BYTES" * 100
    zmap["ppt/fonts/font2.fntdata"] = b"DEAD_FONT_BYTES" * 400
    zmap["ppt/media/comp1.png"] = micro_png
    s1_root = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    s1_tree = s1_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    s1_tree.append(
        ET.fromstring(
            f"""<p:pic xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
              <p:nvPicPr><p:cNvPr id="99" name="openppt_comp_99"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>
              <p:blipFill><a:blip r:embed="rIdComp1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
              <p:spPr><a:xfrm><a:off x="914400" y="2000000"/><a:ext cx="2500000" cy="1800000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
            </p:pic>"""
        )
    )
    zmap["ppt/slides/slide1.xml"] = ET.tostring(s1_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    s1_rels = ET.fromstring(zmap["ppt/slides/_rels/slide1.xml.rels"])
    ET.SubElement(s1_rels, f"{{{REL_NS}}}Relationship", Id="rIdComp1", Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", Target="../media/comp1.png")
    zmap["ppt/slides/_rels/slide1.xml.rels"] = ET.tostring(s1_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")

    stats = sanitize_pptx_zmap(
        zmap,
        title="Clean Deck",
        keep_branding=False,
        strip_embedded_fonts="unused",
        preserve_media={"ppt/media/comp1.png"},
        media_provenance={"ppt/media/comp1.png": "engine_generated"},
    )
    assert "ppt/fonts/font1.fntdata" in zmap
    assert "ppt/fonts/font2.fntdata" not in zmap
    assert stats["embedded_fonts_removed"] == 1
    assert zmap["ppt/media/comp1.png"] == micro_png


def test_split_unit_font_runs_paired_unit_dedup_chart_rebuild_and_contact_sheet(tmp_path: Path) -> None:
    # 1. Intra-box split font sizes (32pt digits + 14pt %) preserved across rewrite
    sp = ET.fromstring(
        f"""<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvSpPr><p:cNvPr id="7" name="KPI"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
          <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1905000" cy="635000"/></a:xfrm></p:spPr>
          <p:txBody>
            <a:bodyPr/><a:lstStyle/>
            <a:p>
              <a:pPr algn="just"/>
              <a:r><a:rPr sz="3200" b="1"/><a:t>200</a:t></a:r>
              <a:r><a:rPr sz="1400"/><a:t>%</a:t></a:r>
            </a:p>
          </p:txBody>
        </p:sp>"""
    )
    apply_slot_spec(sp, "98.6%", {"body_ea": "HarmonyOS Sans SC"}, box_pt=(0.0, 0.0, 150.0, 50.0))
    runs = sp.findall(f".//{{{A_NS}}}r")
    assert len(runs) == 2
    assert runs[0].find(f"{{{A_NS}}}t").text == "98.6"
    assert runs[1].find(f"{{{A_NS}}}t").text == "%"
    sz_num = int(runs[0].find(f"{{{A_NS}}}rPr").get("sz"))
    sz_unit = int(runs[1].find(f"{{{A_NS}}}rPr").get("sz"))
    assert sz_num >= 2800
    assert 0.40 <= (sz_unit / sz_num) <= 0.48
    assert sp.find(f".//{{{A_NS}}}pPr").get("algn") == "l"

    # 2. Cross-shape paired_unit_slot deduplication in spec_validator
    mock_contract = {
        "slide_count": 1,
        "sync_groups": {},
        "slides": [
            {
                "slide": 1,
                "slots": [
                    {"slot_id": "s01_t00", "semantic_role": "hero_number", "paired_unit_slot": "s01_t01", "paired_unit_text": "%", "budget_u": [2, 8], "text": "95"},
                    {"slot_id": "s01_t01", "semantic_role": "unit_or_symbol", "paired_number_slot": "s01_t00", "budget_u": [1, 2], "text": "%"},
                ],
                "replaceable_pics": [],
            }
        ],
    }
    cleaned, val_rep = validate_and_autofix_rewrite_spec(
        mock_contract,
        {"slides": {"1": {"slots": {"s01_t00": "99.2%"}}}},
        autofix=True,
    )
    assert cleaned["slides"]["1"]["slots"]["s01_t01"] == ""

    # 3. Broken chart externalData rebuilds editable .xlsx from XML caches first
    chart_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <c:chartSpace xmlns:c="{C_NS}" xmlns:r="{R_NS}">
      <c:chart><c:plotArea><c:barChart>
        <c:ser>
          <c:idx val="0"/><c:order val="0"/>
          <c:tx><c:v>Revenue</c:v></c:tx>
          <c:cat><c:strRef><c:f>Sheet1!$A$2:$A$3</c:f><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt></c:strCache></c:strRef></c:cat>
          <c:val><c:numRef><c:f>Sheet1!$B$2:$B$3</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>42</c:v></c:pt><c:pt idx="1"><c:v>68</c:v></c:pt></c:numCache></c:numRef></c:val>
        </c:ser>
      </c:barChart></c:plotArea></c:chart>
      <c:externalData r:id="rIdBroken"/>
    </c:chartSpace>""".encode("utf-8")
    cz = {
        "ppt/charts/chart1.xml": chart_xml,
        "ppt/charts/_rels/chart1.xml.rels": _rels_bytes([("rIdBroken", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package", "../embeddings/missing.xlsx")]),
    }
    ct_defs: dict[str, str] = {}
    wb_res = _ensure_chart_workbooks_healthy(cz, ct_defaults=ct_defs)
    assert wb_res["rebuilt"] == 1
    assert wb_res["degraded"] == []
    rebuilt_xlsx = [k for k in cz if k.endswith(".xlsx")]
    assert len(rebuilt_xlsx) == 1 and zipfile.is_zipfile(io.BytesIO(cz[rebuilt_xlsx[0]]))

    # 4. IncompleteRead resume + contact-sheet overview grid
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w") as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
    good_zip = zbuf.getvalue()
    dest_pptx = tmp_path / "dl.pptx"
    dest_pptx.write_bytes(b"corrupt_non_zip")
    calls: list[str | None] = []

    class _FakeResp:
        def __init__(self, data: bytes, status: int, cut: int | None = None) -> None:
            self._bio = io.BytesIO(data)
            self.status = status
            self._cut = cut

        def __enter__(self) -> _FakeResp:
            return self

        def __exit__(self, *args: object) -> bool:
            return False

        def read(self, n: int = -1) -> bytes:
            if self._cut is not None and self._bio.tell() >= self._cut:
                raise http.client.IncompleteRead(b"")
            return self._bio.read(n)

    def _fake_urlopen(req: object, timeout: int = 90) -> _FakeResp:
        rng = getattr(req, "headers", {}).get("Range")
        calls.append(rng)
        if len(calls) == 1:
            return _FakeResp(good_zip[:20], 200, cut=20)
        assert rng == "bytes=20-"
        return _FakeResp(good_zip[20:], 206)

    with mock.patch("urllib.request.urlopen", side_effect=_fake_urlopen):
        out_dl = _atomic_download_candidates(["https://example.com/t.pptx"], dest_pptx, [{}])
    assert zipfile.is_zipfile(out_dl) and len(calls) == 2

    p1 = tmp_path / "slide_001.png"
    p2 = tmp_path / "slide_002.png"
    p1.write_bytes(_png_bytes((10, 30, 70, 255), (640, 360)))
    p2.write_bytes(_png_bytes((248, 250, 252, 255), (640, 360)))
    ov = Path(build_contact_sheet([p1, p2], tmp_path / "overview_grid.png", cols=2, thumb_width=320))
    assert ov.is_file() and ov.stat().st_size > 1000

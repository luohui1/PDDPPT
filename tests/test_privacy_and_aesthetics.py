"""Tests for 7-layer privacy sanitizer, corner brand detection, catalog scrubber, and vault cleaner."""
from __future__ import annotations

import io
import json
from pathlib import Path
import zipfile

from lxml import etree as ET

from openppt.engines.composer import build_deck
from openppt.ooxml.package import A_NS, CT_NS, P_NS, R_NS, REL_NS, Package
from openppt.privacy import (
    audit_pptx_privacy,
    sanitize_catalog_json,
    sanitize_pptx_file,
    sanitize_vault_directory,
)
from openppt.rewriter.slot_contract import extract_slot_contract

EMU_PER_PT = 12700


def _make_minimal_brief() -> dict:
    return {
        "topic": "高性能光电互连系统研究",
        "subtitle": "面向下一代算力网络的低功耗架构",
        "presenter": "示范团队",
        "institution": "前沿光电实验室",
        "mode": "scientific",
        "palette": "nsfc_navy",
        "chapters": ["背景挑战", "实验验证"],
        "slides": [
            {
                "archetype": "cover",
                "title": "高性能光电互连系统研究",
                "subtitle": "面向算力网络的低功耗协同验证",
                "kicker": "2026 年度技术报告",
            },
            {
                "archetype": "data_chart",
                "chapter_index": 1,
                "kicker": "BENCHMARK",
                "title": "实测吞吐密度与能效对比",
                "takeaway": "综合能效较传统基线显著提升",
                "units": [
                    {"metric": "3.8x", "title": "带宽密度", "body": "实测达到 1.6 Tbps/mm"},
                    {"metric": "2.1 pJ", "title": "单比特功耗", "body": "功耗降低 86%"},
                ],
                "chart": {
                    "chart_type": "column_3d",
                    "title": "吞吐对比",
                    "unit": "Gbps/mm",
                    "categories": ["基线 A", "基线 B", "本方案"],
                    "series": [{"name": "实测值", "values": [280.0, 620.0, 1450.0]}],
                },
            },
        ],
    }


def _inject_xlsx_metadata(xlsx_blob: bytes, *, creator: str, with_comments: bool = False) -> bytes:
    with zipfile.ZipFile(io.BytesIO(xlsx_blob), "r") as zf:
        xmap = {info.filename: zf.read(info.filename) for info in zf.infolist() if not info.is_dir()}

    xmap["docProps/core.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:creator>{creator}</dc:creator>"
        f"<cp:lastModifiedBy>{creator}</cp:lastModifiedBy>"
        "</cp:coreProperties>"
    ).encode("utf-8")
    xmap["docProps/custom.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties">'
        '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="wps_hdid">'
        "<vt:lpwstr xmlns:vt=\"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes\">leak-123</vt:lpwstr>"
        "</property></Properties>"
    ).encode("utf-8")
    if with_comments:
        xmap["xl/comments1.xml"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<authors><author>DonorAuthor</author></authors>'
            "<commentList/></comments>"
        ).encode("utf-8")
        xmap["xl/vbaProject.bin"] = b"FAKE_VBA_BINARY"
        xmap["xl/worksheets/_rels/sheet1.xml.rels"] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" '
            'Target="../comments1.xml"/>'
            "</Relationships>"
        ).encode("utf-8")

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name in sorted(xmap):
            zout.writestr(name, xmap[name])
    return out.getvalue()


def _make_corner_group_xml(shape_id: int, text: str, x_pt: float, y_pt: float, w_pt: float, h_pt: float) -> ET._Element:
    grp = ET.Element(f"{{{P_NS}}}grpSp")
    nv_grp = ET.SubElement(grp, f"{{{P_NS}}}nvGrpSpPr")
    ET.SubElement(nv_grp, f"{{{P_NS}}}cNvPr", id=str(shape_id), name="DonorCornerGroup")
    ET.SubElement(nv_grp, f"{{{P_NS}}}cNvGrpSpPr")
    ET.SubElement(nv_grp, f"{{{P_NS}}}nvPr")
    grp_pr = ET.SubElement(grp, f"{{{P_NS}}}grpSpPr")
    xf = ET.SubElement(grp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(x_pt * EMU_PER_PT)), y=str(int(y_pt * EMU_PER_PT)))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(w_pt * EMU_PER_PT)), cy=str(int(h_pt * EMU_PER_PT)))
    ET.SubElement(xf, f"{{{A_NS}}}chOff", x="0", y="0")
    ET.SubElement(xf, f"{{{A_NS}}}chExt", cx=str(int(w_pt * EMU_PER_PT)), cy=str(int(h_pt * EMU_PER_PT)))

    sp = ET.SubElement(grp, f"{{{P_NS}}}sp")
    nv = ET.SubElement(sp, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(shape_id + 1), name="DonorCornerText")
    ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    sp_pr = ET.SubElement(sp, f"{{{P_NS}}}spPr")
    s_xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(s_xf, f"{{{A_NS}}}off", x="0", y="0")
    ET.SubElement(s_xf, f"{{{A_NS}}}ext", cx=str(int(w_pt * EMU_PER_PT)), cy=str(int(h_pt * EMU_PER_PT)))
    ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", prst="rect")
    tx = ET.SubElement(sp, f"{{{P_NS}}}txBody")
    ET.SubElement(tx, f"{{{A_NS}}}bodyPr")
    ET.SubElement(tx, f"{{{A_NS}}}lstStyle")
    p = ET.SubElement(tx, f"{{{A_NS}}}p")
    r = ET.SubElement(p, f"{{{A_NS}}}r")
    t = ET.SubElement(r, f"{{{A_NS}}}t")
    t.text = text
    return grp


def _make_text_sp_xml(shape_id: int, name: str, text: str, x_pt: float, y_pt: float, w_pt: float, h_pt: float) -> ET._Element:
    sp = ET.Element(f"{{{P_NS}}}sp")
    nv = ET.SubElement(sp, f"{{{P_NS}}}nvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(shape_id), name=name)
    ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr")
    ET.SubElement(nv, f"{{{P_NS}}}nvPr")
    sp_pr = ET.SubElement(sp, f"{{{P_NS}}}spPr")
    xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
    ET.SubElement(xf, f"{{{A_NS}}}off", x=str(int(x_pt * EMU_PER_PT)), y=str(int(y_pt * EMU_PER_PT)))
    ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(int(w_pt * EMU_PER_PT)), cy=str(int(h_pt * EMU_PER_PT)))
    ET.SubElement(sp_pr, f"{{{A_NS}}}prstGeom", prst="rect")
    tx = ET.SubElement(sp, f"{{{P_NS}}}txBody")
    ET.SubElement(tx, f"{{{A_NS}}}bodyPr")
    ET.SubElement(tx, f"{{{A_NS}}}lstStyle")
    p = ET.SubElement(tx, f"{{{A_NS}}}p")
    r = ET.SubElement(p, f"{{{A_NS}}}r")
    t = ET.SubElement(r, f"{{{A_NS}}}t")
    t.text = text
    return sp


def test_privacy_sanitizer_strips_metadata_xlsx_tags_corner_logos_and_orphan_media(tmp_path: Path) -> None:
    base_pptx = tmp_path / "base.pptx"
    raw_bytes, _ = build_deck(_make_minimal_brief(), out_path=base_pptx, use_templates=False)

    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
        zmap = {info.filename: zf.read(info.filename) for info in zf.infolist() if not info.is_dir()}

    # 1. Inject donor docProps/core.xml + docProps/custom.xml
    zmap["docProps/core.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/">'
        "<dc:creator>梁浩</dc:creator>"
        "<cp:lastModifiedBy>c2541</cp:lastModifiedBy>"
        "</cp:coreProperties>"
    ).encode("utf-8")
    zmap["docProps/custom.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties">'
        '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="KSOProductBuildVer">'
        '<vt:lpwstr xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">2052-12.1</vt:lpwstr>'
        "</property></Properties>"
    ).encode("utf-8")

    # 2. Inject embedded .xlsx metadata creator leak into the real linked chart workbook
    xlsx_parts = [p for p in zmap if p.startswith("ppt/embeddings/") and p.endswith(".xlsx")]
    assert xlsx_parts, "Expected at least one embedded .xlsx from data_chart slide"
    zmap[xlsx_parts[0]] = _inject_xlsx_metadata(zmap[xlsx_parts[0]], creator="xiaoying Li")

    # 3. Inject ppt/tags/tag1.xml (fake WPS hdid) + <p:tags r:id="..."/> + top-right corner group on slide1.xml
    zmap["ppt/tags/tag1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:tagLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:tag name="COMMONDATA" val="hdid=fake-wps-tracker-001"/>'
        "</p:tagLst>"
    ).encode("utf-8")
    s1_root = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    s1_rels = ET.fromstring(zmap["ppt/slides/_rels/slide1.xml.rels"])
    tag_rid = "rId99"
    ET.SubElement(
        s1_rels,
        f"{{{REL_NS}}}Relationship",
        Id=tag_rid,
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tags",
        Target="../tags/tag1.xml",
    )
    csld = s1_root.find(f"{{{P_NS}}}cSld")
    assert csld is not None
    sp_tree = csld.find(f"{{{P_NS}}}spTree")
    assert sp_tree is not None
    cust_lst = ET.SubElement(s1_root, f"{{{P_NS}}}custDataLst")
    ET.SubElement(cust_lst, f"{{{P_NS}}}tags", {f"{{{R_NS}}}id": tag_rid})
    sp_tree.append(_make_corner_group_xml(9001, "中国科技学院", 790.0, 8.0, 155.0, 38.0))
    zmap["ppt/slides/slide1.xml"] = ET.tostring(s1_root, encoding="UTF-8", xml_declaration=True, standalone=True)
    zmap["ppt/slides/_rels/slide1.xml.rels"] = ET.tostring(s1_rels, encoding="UTF-8", xml_declaration=True, standalone=True)

    # 4. Inject ppt/notesMasters/notesMaster1.xml and unreferenced ppt/media/portrait_leak.png
    zmap["ppt/notesMasters/notesMaster1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:notesMaster xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        "<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"
        "<p:grpSpPr/></p:spTree></p:cSld></p:notesMaster>"
    ).encode("utf-8")
    zmap["ppt/media/portrait_leak.png"] = b"\x89PNG\r\n\x1a\nFAKE_PORTRAIT_LEAK"

    ct_root = ET.fromstring(zmap["[Content_Types].xml"])
    ET.SubElement(
        ct_root,
        f"{{{CT_NS}}}Override",
        PartName="/ppt/tags/tag1.xml",
        ContentType="application/vnd.openxmlformats-officedocument.presentationml.tags+xml",
    )
    ET.SubElement(
        ct_root,
        f"{{{CT_NS}}}Override",
        PartName="/ppt/notesMasters/notesMaster1.xml",
        ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml",
    )
    zmap["[Content_Types].xml"] = ET.tostring(ct_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    dirty_pptx = tmp_path / "dirty.pptx"
    with zipfile.ZipFile(str(dirty_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, blob in sorted(zmap.items()):
            zout.writestr(name, blob)

    pre_audit = audit_pptx_privacy(dirty_pptx)
    assert pre_audit["privacy_issues"] > 0
    assert any("梁浩" in x or "c2541" in x for x in pre_audit["bad_creators"])
    assert any("xiaoying Li" in x for x in pre_audit["xlsx_bad_creators"])
    assert "ppt/tags/tag1.xml" in pre_audit["tracking_parts"]
    assert "ppt/notesMasters/notesMaster1.xml" in pre_audit["tracking_parts"]
    assert "docProps/custom.xml" in pre_audit["tracking_parts"]
    assert any("中国科技学院" in h for h in pre_audit["pii_hits"])

    clean_out = tmp_path / "clean.pptx"
    stats = sanitize_pptx_file(dirty_pptx, clean_out, title="Clean Technical Deck")
    assert stats["corner_logos_removed"] >= 1
    assert stats["xlsx_scrubbed"] >= 1
    assert stats["orphan_parts_gc"] >= 1

    post_audit = audit_pptx_privacy(clean_out)
    assert post_audit["privacy_issues"] == 0, post_audit

    with zipfile.ZipFile(str(clean_out), "r") as zclean:
        clean_names = set(zclean.namelist())
        assert "ppt/media/portrait_leak.png" not in clean_names
        assert not any(n.startswith("ppt/tags/") for n in clean_names)
        assert not any(n.startswith("ppt/notesMasters/") for n in clean_names)
        assert "docProps/custom.xml" not in clean_names
        assert "中国科技学院" not in zclean.read("ppt/slides/slide1.xml").decode("utf-8")
        assert xlsx_parts[0] in clean_names
        with zipfile.ZipFile(io.BytesIO(zclean.read(xlsx_parts[0])), "r") as xclean:
            core_txt = xclean.read("docProps/core.xml").decode("utf-8")
            assert "xiaoying Li" not in core_txt
            assert "OpenPPT" in core_txt

    assert Package(clean_out.read_bytes()).validate() == []


def test_catalog_json_pii_scrub(tmp_path: Path) -> None:
    sample_catalog = {
        "version": "test_v1",
        "decks": [
            {
                "id": "deck_001",
                "name": "04-传承的脉络",
                "rel": "A113/01-主图款/04-传承的脉络.pptx",
                "vault_path": "vault/04-传承的脉络.pptx",
                "orig_rel": "orig/04-传承的脉络.pptx",
                "slides": [
                    {
                        "p": 1,
                        "hdr": "负责人：张三 电话18604128444 山东大学 \u00b7 核心技术\u30fb突破",
                    },
                    {
                        "p": 2,
                        "hdr": "联系邮箱 demo_user@univ.edu.cn 半刻不晚",
                    },
                ],
            }
        ],
        "capsules": [
            {
                "orig_rel": "orig/cap1.pptx",
                "vault_path": "vault/cap1.pptx",
                "p": 3,
                "hdr": "广西大学 \u00b7 智能系统",
            }
        ],
    }
    json_p = tmp_path / "catalog.json"
    json_p.write_text(json.dumps(sample_catalog, ensure_ascii=False, indent=2), encoding="utf-8")

    res = sanitize_catalog_json(json_p)
    assert res["hdrs_scrubbed"] == 3

    cleaned = json.loads(json_p.read_text(encoding="utf-8"))
    dk = cleaned["decks"][0]
    assert dk["id"] == "deck_001"
    assert dk["name"] == "04-传承的脉络"
    assert dk["rel"] == "A113/01-主图款/04-传承的脉络.pptx"
    assert dk["vault_path"] == "vault/04-传承的脉络.pptx"
    assert dk["orig_rel"] == "orig/04-传承的脉络.pptx"

    hdr1 = dk["slides"][0]["hdr"]
    hdr2 = dk["slides"][1]["hdr"]
    cap_hdr = cleaned["capsules"][0]["hdr"]
    for h in (hdr1, hdr2, cap_hdr):
        assert "18604128444" not in h
        assert "张三" not in h
        assert "山东大学" not in h
        assert "广西大学" not in h
        assert "demo_user@univ.edu.cn" not in h
        assert "半刻不晚" not in h
        assert "\u00b7" not in h
        assert "\u30fb" not in h
    assert "示例姓名" in hdr1
    assert "openpptx 大学" in hdr1
    assert " | " in hdr1
    assert "contact@example.com" in hdr2
    assert cleaned["capsules"][0]["orig_rel"] == "orig/cap1.pptx"
    assert cleaned["capsules"][0]["vault_path"] == "vault/cap1.pptx"


def test_privacy_layer4_layer6_vault_directory_and_slot_contract(tmp_path: Path) -> None:
    base_pptx = tmp_path / "seed.pptx"
    raw_bytes, _ = build_deck(_make_minimal_brief(), out_path=base_pptx, use_templates=False)
    with zipfile.ZipFile(io.BytesIO(raw_bytes), "r") as zf:
        zmap = {info.filename: zf.read(info.filename) for info in zf.infolist() if not info.is_dir()}

    # Master watermark & save date (Layer 4)
    sm_root = ET.fromstring(zmap["ppt/slideMasters/slideMaster1.xml"])
    sm_tree = sm_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sm_tree is not None
    sm_tree.append(_make_text_sp_xml(8801, "MasterWm", "半刻不晚", 20.0, 20.0, 120.0, 24.0))
    sm_tree.append(_make_text_sp_xml(8802, "SaveDate", "2024/11/20", 800.0, 500.0, 110.0, 20.0))
    zmap["ppt/slideMasters/slideMaster1.xml"] = ET.tostring(sm_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    # Slide 1 PII (Layer 6) + corner logo name (Layer 5) + split-run phone
    s1_root = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    s1_tree = s1_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert s1_tree is not None
    s1_tree.append(
        _make_text_sp_xml(
            9101,
            "BodyPII",
            "负责人：李四 手机13812345678 邮箱alice@example.org 身份证11010119900307123X 某某研究所",
            60.0,
            260.0,
            520.0,
            60.0,
        )
    )
    split_sp = _make_text_sp_xml(9102, "SplitPhone", "1391111", 60.0, 340.0, 220.0, 30.0)
    p_el = split_sp.find(f".//{{{A_NS}}}p")
    assert p_el is not None
    r2 = ET.SubElement(p_el, f"{{{A_NS}}}r")
    t2 = ET.SubElement(r2, f"{{{A_NS}}}t")
    t2.text = "2222"
    s1_tree.append(split_sp)
    s1_tree.append(_make_text_sp_xml(9103, "School_Logo_Badge", "YOUR LOGO", 790.0, 10.0, 140.0, 36.0))
    zmap["ppt/slides/slide1.xml"] = ET.tostring(s1_root, encoding="UTF-8", xml_declaration=True, standalone=True)

    # Embedded xlsx with comments + vba + customXml
    xlsx_parts = [p for p in zmap if p.startswith("ppt/embeddings/") and p.endswith(".xlsx")]
    zmap[xlsx_parts[0]] = _inject_xlsx_metadata(zmap[xlsx_parts[0]], creator="DonorUser", with_comments=True)
    zmap["customXml/item1.xml"] = b'<?xml version="1.0" encoding="UTF-8"?><root>tracker</root>'

    vault_in = tmp_path / "vault_in"
    vault_out = tmp_path / "vault_out"
    (vault_in / "sub").mkdir(parents=True)
    dirty_p = vault_in / "sub" / "deck.pptx"
    with zipfile.ZipFile(str(dirty_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name, blob in sorted(zmap.items()):
            zout.writestr(name, blob)

    contract = extract_slot_contract(dirty_p)
    brands = contract["detected_donor_brands"]
    assert any("负责人：李四" in b for b in brands), brands
    assert any("某某研究所" in b for b in brands), brands
    assert any("YOUR LOGO" in b or "logo:" in b for b in brands), brands

    pre_audit = audit_pptx_privacy(dirty_p)
    assert pre_audit["privacy_issues"] > 0
    assert any("13812345678" in h for h in pre_audit["pii_hits"])
    assert any("13911112222" in h for h in pre_audit["pii_hits"])
    assert any("alice@example.org" in h for h in pre_audit["pii_hits"])
    assert any("11010119900307123X" in h for h in pre_audit["pii_hits"])
    assert any("半刻不晚" in h for h in pre_audit["pii_hits"])
    assert "customXml/item1.xml" in pre_audit["tracking_parts"]
    assert any(t.endswith(":xl/comments1.xml") for t in pre_audit["tracking_parts"])
    assert any(t.endswith(":xl/vbaProject.bin") for t in pre_audit["tracking_parts"])

    v_res = sanitize_vault_directory(vault_in, out_folder=vault_out)
    assert v_res["files_processed"] == 1
    clean_p = vault_out / "sub" / "deck.pptx"
    assert clean_p.is_file()

    audit = audit_pptx_privacy(clean_p)
    assert audit["privacy_issues"] == 0, audit
    assert Package(clean_p.read_bytes()).validate() == []

    with zipfile.ZipFile(str(clean_p), "r") as zc:
        assert "customXml/item1.xml" not in zc.namelist()
        sm_txt = zc.read("ppt/slideMasters/slideMaster1.xml").decode("utf-8")
        assert "半刻不晚" not in sm_txt
        assert "2024/11/20" not in sm_txt
        s1_txt = zc.read("ppt/slides/slide1.xml").decode("utf-8")
        assert "李四" not in s1_txt
        assert "13812345678" not in s1_txt
        assert "1391111" not in s1_txt
        assert "11010119900307123X" not in s1_txt
        assert "某某研究所" not in s1_txt
        with zipfile.ZipFile(io.BytesIO(zc.read(xlsx_parts[0])), "r") as xz:
            xnames = set(xz.namelist())
            assert "xl/comments1.xml" not in xnames
            assert "xl/vbaProject.bin" not in xnames
            assert "docProps/custom.xml" not in xnames

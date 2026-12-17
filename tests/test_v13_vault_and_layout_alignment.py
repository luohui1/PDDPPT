"""Regression tests for v13 vault migration, token isolation, banner centering, and clrChange cutouts."""
from __future__ import annotations

import io
import zipfile
from pathlib import Path

from lxml import etree as ET
from PIL import Image, ImageDraw

from openppt.critic.quality_scorer import score_presentation
from openppt.rewriter import build_spec_template, extract_slot_contract
from openppt.rewriter.faithful_rewriter import A_NS, P_NS, apply_slot_spec
from openppt.vault.connectors import MSCoolVault


def test_v13_vault_urls_token_isolation_and_tree_normalization(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.setenv("HF_TOKEN", "hf_test_secret_token")
    monkeypatch.setenv("MODELSCOPE_API_TOKEN", "ms_test_secret_token")

    vault = MSCoolVault(cache_dir=tmp_path / "ms_cool")
    assert vault.hf_repo_id == "Luohui1/pptx-cool-vault-v13"
    assert vault.ms_repo_id == "KongFU0/pptx-cool-vault-v13"

    urls = vault._candidate_urls("manifest_v12.json")
    assert any("huggingface.co/datasets/Luohui1/pptx-cool-vault-v13/resolve/main/manifest_v12.json" in u for u in urls)
    assert any("hf-mirror.com/datasets/Luohui1/pptx-cool-vault-v13/resolve/main/manifest_v12.json" in u for u in urls)
    assert any(
        "modelscope.cn/api/v1/datasets/KongFU0/pptx-cool-vault-v13/repo/files?Revision=master&FilePath=manifest_v12.json"
        in u
        for u in urls
    )
    assert all("pptx-cool-vault-v12" not in u for u in urls)

    # Verify strict per-host token isolation: ModelScope token must never leak to HF or hf-mirror
    for u in urls:
        hdrs = vault._headers_for_url(u)
        flat = " ".join(str(v) for d in hdrs for v in d.values())
        if "modelscope.cn" in u:
            assert "ms_test_secret_token" in flat
            assert "hf_test_secret_token" not in flat
        else:
            assert "ms_test_secret_token" not in flat
            assert "hf_test_secret_token" in flat

    hf_payload = [
        {"path": "decks_full/D001.pptx", "type": "file", "size": 5242880},
        {"path": "decks_full/sub", "type": "directory", "size": 0},
    ]
    ms_payload = {
        "Data": {
            "Files": [
                {"Path": "decks_full/D001.pptx", "Name": "D001.pptx", "Type": "blob", "Size": 5242880},
                {"Path": "decks_full/sub", "Name": "sub", "Type": "tree", "Size": 0},
            ]
        }
    }
    norm_hf = MSCoolVault._normalize_tree_entries(hf_payload)
    norm_ms = MSCoolVault._normalize_tree_entries(ms_payload)
    assert norm_hf == norm_ms
    assert norm_hf[0]["path"] == "decks_full/D001.pptx"
    assert norm_hf[0]["name"] == "D001.pptx"
    assert norm_hf[0]["type"] == "file"
    assert norm_hf[0]["size"] == 5242880
    assert norm_hf[1]["type"] == "directory"


def test_txbox_distributed_banner_preserves_square_wrap_and_centers_short_copy() -> None:
    sp_xml = f"""
    <p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
      <p:nvSpPr><p:cNvPr id="24" name="Banner 23"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
      <p:spPr>
        <a:xfrm><a:off x="1668780" y="5843270"/><a:ext cx="9100820" cy="521970"/></a:xfrm>
        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>
      </p:spPr>
      <p:txBody>
        <a:bodyPr wrap="square" anchor="t"><a:spAutoFit/></a:bodyPr>
        <a:lstStyle/>
        <a:p>
          <a:pPr algn="dist"/>
          <a:r><a:rPr lang="zh-CN" sz="2800"/><a:t>致力于中国环保事业，致力于中国垃圾分类</a:t></a:r>
        </a:p>
      </p:txBody>
    </p:sp>
    """
    sp = ET.fromstring(sp_xml)
    ok = apply_slot_spec(
        sp,
        "毫秒级航线协同全城触达",
        {"display_ea": "Microsoft YaHei", "body_ea": "Microsoft YaHei", "body_bold_ea": "Microsoft YaHei"},
        box_pt=(131.4, 460.1, 716.6, 41.1),
    )
    assert ok is True
    body_pr = sp.find(f"{{{P_NS}}}txBody/{{{A_NS}}}bodyPr")
    p_pr = sp.find(f"{{{P_NS}}}txBody/{{{A_NS}}}p/{{{A_NS}}}pPr")
    assert body_pr is not None and body_pr.get("wrap") == "square"
    assert p_pr is not None and p_pr.get("algn") == "ctr"


def test_clrchange_white_keyed_jpeg_detected_as_cutout_with_tight_fg_box(tmp_path: Path) -> None:
    # Build a synthetic minimal PPTX containing a white-studio JPEG keyed via <a:clrChange> + stray '.' custGeom curve
    im = Image.new("RGB", (200, 300), (255, 255, 255))
    dr = ImageDraw.Draw(im)
    dr.rectangle([40, 140, 160, 250], fill=(20, 90, 180))
    bio = io.BytesIO()
    im.save(bio, format="JPEG", quality=95)
    jpg_bytes = bio.getvalue()

    pptx_p = tmp_path / "clrchange_demo.pptx"
    with zipfile.ZipFile(pptx_p, "w") as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="jpeg" ContentType="image/jpeg"/>'
            '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
            '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
            "</Types>",
        )
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "ppt/presentation.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            f'<p:presentation xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>'
            '<p:sldSz cx="12192000" cy="6858000"/>'
            "</p:presentation>",
        )
        zf.writestr(
            "ppt/_rels/presentation.xml.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>'
            "</Relationships>",
        )
        zf.writestr("ppt/media/image1.jpeg", jpg_bytes)
        zf.writestr(
            "ppt/slides/_rels/slide1.xml.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.jpeg"/>'
            "</Relationships>",
        )
        zf.writestr(
            "ppt/slides/slide1.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            f'<p:sld xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            "<p:cSld><p:spTree>"
            "<p:nvGrpSpPr><p:cNvPr id=\"1\" name=\"\"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>"
            "<p:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"0\" cy=\"0\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"0\" cy=\"0\"/></a:xfrm></p:grpSpPr>"
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Curve 77"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="762000" y="1270000"/><a:ext cx="10160000" cy="5080000"/></a:xfrm>'
            '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst/></a:custGeom></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>.</a:t></a:r></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="3810000" y="900000"/><a:ext cx="3048000" cy="584200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="3200"/><a:t>硬核比</a:t></a:r></a:p></p:txBody></p:sp>'
            '<p:pic><p:nvPicPr><p:cNvPr id="4" name="Cutout 1"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
            '<p:blipFill><a:blip r:embed="rId1">'
            '<a:clrChange><a:clrFrom><a:srgbClr val="FFFFFF"/></a:clrFrom>'
            '<a:clrTo><a:srgbClr val="FFFFFF"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>'
            "</a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill>"
            '<p:spPr><a:xfrm><a:off x="900430" y="2183765"/><a:ext cx="3054985" cy="4852670"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            "</p:pic>"
            "</p:spTree></p:cSld></p:sld>",
        )

    contract = extract_slot_contract(pptx_p)
    pics = contract["slides"][0]["replaceable_pics"]
    assert len(pics) == 1
    assert pics[0]["has_clr_change_key"] is True
    assert pics[0]["alpha_frac"] >= 0.70
    assert "fg_box_pt" in pics[0]
    assert pics[0]["fg_box_pt"][1] > pics[0]["box_pt"][1] + 100.0

    tpl = build_spec_template(contract)
    # Stray '.' on giant custGeom curve omitted from fillable slots
    assert "s01_t00" not in tpl["slides"]["1"]["slots"] or tpl["slides"]["1"]["slots"].get("s01_t00") != "."
    assert tpl["slides"]["1"]["pics"]["0"]["blend"] == "cutout"
    assert tpl["slides"]["1"]["pics"]["0"]["fit"] == "contain"

    sc = score_presentation(pptx_p, contract=contract)
    codes = {it["code"] for dim in sc["dimensions"].values() for it in dim["items"]}
    assert "awkward_truncated_heading" in codes

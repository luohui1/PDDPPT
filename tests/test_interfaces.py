"""Tests for CLI, MCP server, Studio HTTP workbench, and credential hygiene."""
from __future__ import annotations

import json
from pathlib import Path
import threading
import urllib.request
import zipfile

from lxml import etree as ET
import pytest

from openppt.cli import main as cli_main
from openppt.engines.composer import build_deck
from openppt.mcp_server import handle_rpc_request
from openppt.ooxml.package import Package
from openppt.palettes import PALETTES
from openppt.studio import create_studio_server
from openppt.vault.credentials import get_secret


def test_cli_schema_build_and_audit(tmp_path: Path, capsys) -> None:
    assert cli_main(["schema"]) == 0
    captured = json.loads(capsys.readouterr().out)
    assert "scientific_palettes" in captured
    assert "roadmap_diagram" in captured["archetypes"]

    brief_path = tmp_path / "brief.json"
    out_pptx = tmp_path / "out.pptx"
    brief_path.write_text(json.dumps({
        "topic": "CLI测试课题",
        "mode": "scientific",
        "palette": "nsfc_navy",
        "slides": [
            {"archetype": "cover", "title": "CLI测试标题"},
            {"archetype": "bento_cards", "title": "核心结论", "units": [{"title": "指标A", "body": "提升 **40%**"}]},
        ],
    }, ensure_ascii=False), encoding="utf-8")

    assert cli_main(["build", str(brief_path), "-o", str(out_pptx)]) == 0
    build_out = json.loads(capsys.readouterr().out)
    assert build_out["hard_issues"] == 0
    assert out_pptx.is_file()

    assert cli_main(["audit", str(out_pptx)]) == 0
    audit_out = json.loads(capsys.readouterr().out)
    assert audit_out["hard_issues"] == 0


def test_mcp_rpc_roundtrip(tmp_path: Path) -> None:
    init_resp = handle_rpc_request({"jsonrpc": "2.0", "id": 1, "method": "initialize"})
    assert init_resp and init_resp["result"]["serverInfo"]["name"] == "openppt"

    list_resp = handle_rpc_request({"jsonrpc": "2.0", "id": 2, "method": "tools/list"})
    tool_names = [t["name"] for t in list_resp["result"]["tools"]]
    assert len(tool_names) == 22
    assert set(tool_names) == {
        "openppt_schema",
        "openppt_build",
        "openppt_audit",
        "openppt_render",
        "openppt_assemble",
        "openppt_rewrite",
        "openppt_recolor",
        "openppt_component_list",
        "openppt_component_schema",
        "openppt_component_render",
        "openppt_validate_spec",
        "openppt_catalog_search",
        "openppt_register_template",
        "openppt_inspect_template",
        "openppt_plan_recipe",
        "openppt_compose_recipe",
        "openppt_swap_slide",
        "openppt_studio_get_session",
        "openppt_studio_progress",
        "openppt_studio_pull_requests",
        "openppt_studio_push_state",
        "openppt_studio_complete_request",
    }

    comp_resp = handle_rpc_request({
        "jsonrpc": "2.0",
        "id": 20,
        "method": "tools/call",
        "params": {"name": "openppt_component_list", "arguments": {"category": "visual_card"}},
    })
    comp_items = json.loads(comp_resp["result"]["content"][0]["text"])
    assert {c["component_id"] for c in comp_items} >= {
        "ui_dashboard",
        "arch_blueprint",
        "workflow_loop",
        "metric_spotlight",
    }

    out_pptx = tmp_path / "mcp.pptx"
    build_resp = handle_rpc_request({
        "jsonrpc": "2.0",
        "id": 3,
        "method": "tools/call",
        "params": {
            "name": "openppt_build",
            "arguments": {
                "output_path": str(out_pptx),
                "brief": {
                    "topic": "MCP构建测试",
                    "mode": "flagship_3d",
                    "slides": [{"archetype": "cover", "title": "MCP 3D 封面"}],
                },
            },
        },
    })
    payload = json.loads(build_resp["result"]["content"][0]["text"])
    assert payload["audit"]["hard_issues"] == 0
    assert out_pptx.is_file()

    def call(tool_name, **kwargs):
        response = handle_rpc_request({
            "jsonrpc": "2.0", "id": 4, "method": "tools/call",
            "params": {"name": tool_name, "arguments": {"cache_dir": str(tmp_path / "cache"), **kwargs}},
        })
        result = response["result"]
        assert not result.get("isError"), result["content"]
        return json.loads(result["content"][0]["text"])

    registered = call("openppt_register_template", pptx_path=str(out_pptx), name="mcp_demo")
    assert registered["keep_branding"] is True
    deck_id = registered["deck_id"]
    decks = call("openppt_catalog_search", kind="decks", mode="custom")
    assert [d["deck_id"] for d in decks] == [deck_id]
    slides = call("openppt_catalog_search", deck_id=deck_id, scene="cover", limit=1)
    ref = slides[0]["slide_ref"]
    assert ref == f"{deck_id}#p01"
    assert call("openppt_catalog_search", kind="svg", slide_ref=ref)["svg"].startswith("<svg ")

    inspected_contract = tmp_path / "inspect" / "contract.json"
    pinned = tmp_path / "inspect" / "pinned.json"
    inspection = call(
        "openppt_inspect_template", deck_id_or_path=deck_id, keep_branding=False,
        contract_out=str(inspected_contract), recipe_out=str(pinned),
    )
    assert inspection["contract"]["keep_branding"] is False
    assert inspection["contract"] == json.loads(inspected_contract.read_text(encoding="utf-8"))
    assert inspection["recipe_1to1"] == json.loads(pinned.read_text(encoding="utf-8"))
    assert inspection["recipe_1to1"]["slides"][0]["pin"] is True

    planned = tmp_path / "plan.json"
    recipe = call(
        "openppt_plan_recipe", topic="MCP模板", scenes=["cover"], anchor_ref=deck_id,
        chapters=["简介"], output_recipe_path=str(planned),
    )
    assert recipe == json.loads(planned.read_text(encoding="utf-8"))
    assert recipe["slides"][0]["slide_ref"] == ref
    assert recipe["chapters"] == ["简介"]
    composed = tmp_path / "composed.pptx"
    contract = tmp_path / "composed.json"
    summary = call("openppt_compose_recipe", recipe=recipe, output_path=str(composed), contract_path=str(contract))
    assert summary["slide_refs"] == [ref]
    assert contract.is_file()
    swapped = call(
        "openppt_swap_slide", pptx_path=str(composed), slide_number=1,
        new_slide_ref=f"local:{out_pptx}#p01", contract_path=str(contract),
    )
    assert Path(swapped["out_pptx"]) == composed
    assert swapped["swapped_slide"] == 1
    assert Package(composed.read_bytes()).validate() == []


def test_cli_controllable_catalog_plan_compose_swap_and_inspect(tmp_path: Path, capsys) -> None:
    cache = tmp_path / "cache"
    cache_args = ["--cache-dir", str(cache)]

    def run(*args):
        rc = cli_main([str(arg) for arg in args])
        captured = capsys.readouterr()
        assert rc == 0, captured.err
        return json.loads(captured.out)

    # A real local scientific bank lets the original automatic planner run without downloads.
    template = cache / "hf_scientific" / "templates" / "lab_fixture.pptx"
    template.parent.mkdir(parents=True)
    build_deck({
        "topic": "光学实验", "mode": "scientific", "palette": "nsfc_navy",
        "slides": [
            {"archetype": "cover", "title": "光学测试"},
            {"archetype": "data_chart", "title": "实验结果", "chart": {
                "chart_type": "column_3d", "categories": ["A", "B"],
                "series": [{"name": "吞吐量", "values": [12, 23]}],
            }},
            {"archetype": "closing", "title": "谢谢"},
        ],
    }, out_path=template, use_templates=False)
    donor = tmp_path / "local donor.pptx"
    build_deck({
        "topic": "实验对比", "mode": "scientific", "palette": "teal_lab",
        "slides": [{"archetype": "comparison_table", "title": "性能对比", "table": {
            "headers": ["指标", "方案 A", "方案 B"], "rows": [["吞吐量", "12", "23"]],
        }}],
    }, out_path=donor, use_templates=False)

    fonts = run("catalog", "fonts", *cache_args)
    assert any(f["name"] == "Roboto" and "available" in f for f in fonts)
    palettes = run("catalog", "palettes", "--mode", "scientific")
    assert palettes and all(p["mode"] == "scientific" and p["swatches"]["primary"].startswith("#") for p in palettes)
    registered = run("catalog", "add-template", template, "--name", "lab", "--mode", "scientific",
                     "--color-family", "nsfc_navy", *cache_args)
    assert registered["keep_branding"] is True
    deck = registered["deck_id"]
    assert deck == "custom:lab"
    scrubbed = run("catalog", "add-template", donor, "--scrub-branding", *cache_args)
    assert scrubbed["keep_branding"] is False
    decks = run("catalog", "decks", "--mode", "custom", "--query", "lab", "--color-family", "nsfc_navy", *cache_args)
    assert [d["deck_id"] for d in decks] == [deck]
    hits = run("catalog", "slides", "--mode", "custom", "--deck-id", deck, "--has-chart", "--limit", 1, *cache_args)
    chart_ref = hits[0]["slide_ref"]
    assert chart_ref == f"{deck}#p02"
    tables = run("catalog", "slides", "--mode", "custom", "--has-table", "--min-photos", 0, *cache_args)
    assert [s["deck_id"] for s in tables] == [scrubbed["deck_id"]]
    assert cli_main(["catalog", "svg", chart_ref, *cache_args]) == 0
    svg = capsys.readouterr().out.strip()
    assert ET.fromstring(svg.encode()).tag.endswith("}svg") and "3D CHART" in svg
    preview = tmp_path / "preview" / "chart.svg"
    assert cli_main(["catalog", "svg", chart_ref, "-o", str(preview), *cache_args]) == 0
    assert preview.read_text(encoding="utf-8").strip() == svg
    capsys.readouterr()

    inspected = tmp_path / "inspected.json"
    pinned = tmp_path / "pinned.json"
    info = run("inspect", deck, "-o", inspected, "--recipe-out", pinned, *cache_args)
    original = json.loads(inspected.read_text(encoding="utf-8"))
    assert info["slide_count"] == 3 and info["keep_branding"] is True
    assert info["slot_count"] == sum(len(s["slots"]) for s in original["slides"]) > 0
    assert info["theme_colors"] == original["theme_colors"]
    assert info["scenes"] == ["cover", "experimental_results", "closing"]
    assert all(s["pin"] for s in json.loads(pinned.read_text(encoding="utf-8"))["slides"])
    assert run("inspect", donor, "--scrub-branding", *cache_args)["keep_branding"] is False

    plan = tmp_path / "recipe.json"
    run("plan", "--topic", "实验汇报", "--mode", "scientific", "--anchor-ref", deck, "--style", "auto",
        "--scenes", "cover, comparison_table, closing", "--chapters", "背景, 对比", "--candidates", 3, "-o", plan, *cache_args)
    recipe = json.loads(plan.read_text(encoding="utf-8"))
    assert recipe["chapters"] == ["背景", "对比"]
    assert recipe["anchor_ref"] == deck
    assert all(0 < len(s["alternatives"]) <= 3 for s in recipe["slides"])
    recipe["custom_palette"] = {"primary": "#E11D48", "accent": "#F59E0B"}
    recipe["font_profile"]["body_latin"] = "Roboto"
    recipe["slides"][0].update(pin=True, slide_ref=f"{deck}#p01")
    recipe["slides"][1].update(pin=True, slide_ref=f"local:{donor}#p01")
    recipe["slides"][2].update(slide_ref="auto", filters={"deck_id": deck, "scene": "closing"})
    plan.write_text(json.dumps(recipe, ensure_ascii=False), encoding="utf-8")

    pptx = tmp_path / "mixed.pptx"
    contract = tmp_path / "contract.json"
    composed = run("compose", plan, "-o", pptx, "--contract", contract, *cache_args)
    assert composed["pinned_slides"] == [1, 2] and composed["auto_slides"] == [3]
    assert composed["tables_total"] == 1
    assert Package(pptx.read_bytes()).validate() == []
    with zipfile.ZipFile(pptx) as package:
        assert b'E11D48' in package.read("ppt/theme/theme1.xml")
    before = json.loads(contract.read_text(encoding="utf-8"))
    assert before["custom_palette"]["accent"] == "F59E0B"
    assert before["font_profile"]["body_latin"] == "Roboto"
    swapped = tmp_path / "swapped.pptx"
    result = run("swap-slide", pptx, "--slide", 2, "--to", chart_ref, "-o", swapped, "--contract", contract,
                 "--mode", "auto", "--style", "auto", "--chapters", "背景,结果", *cache_args)
    assert result["swapped_slide"] == 2 and result["recolored"] is True
    assert Package(swapped.read_bytes()).validate() == []
    after = json.loads(contract.read_text(encoding="utf-8"))
    assert after["slide_count"] == 3 and after["slide_scenes"][1]["slide_ref"] == chart_ref
    assert after["slides"][1]["charts"] and not after["slides"][1]["tables"]
    for i in (0, 2):
        assert [s["text"] for s in before["slides"][i]["slots"]] == [s["text"] for s in after["slides"][i]["slots"]]

    output = tmp_path / "assembled.pptx"
    assembly_args = ["-o", str(output), "--contract", str(tmp_path / "assembly.json"), *cache_args]
    with pytest.raises(SystemExit) as missing_topic:
        cli_main(["assemble", *assembly_args])
    assert missing_topic.value.code == 2 and "--topic" in capsys.readouterr().err
    one_to_one = run("assemble", "--recipe", pinned, *assembly_args)
    assert one_to_one["pinned_slides"] == [1, 2, 3]
    assert Package(output.read_bytes()).validate() == []
    automatic = run("assemble", "--topic", "实验报告", "--mode", "scientific", "--style", "auto", "--skip-fonts",
                    "--scenes", "cover,closing", "--anchor-query", "lab_fixture", *assembly_args)
    assert automatic["slide_count"] == 2 and "lab_fixture" in automatic["anchor_deck"]
    assert Package(output.read_bytes()).validate() == []


def test_studio_http_endpoints() -> None:
    srv = create_studio_server("127.0.0.1", 0)
    port = srv.server_address[1]
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/info", timeout=5) as r:
            info = json.loads(r.read().decode("utf-8"))
            assert len(info["palettes"]) == len(PALETTES)
            for sci_name in (
                "nsfc_navy",
                "crimson_award",
                "teal_lab",
                "academic_purple",
                "warm_academic",
                "slate_minimal",
            ):
                assert sci_name in info["palettes"]

        req = urllib.request.Request(
            f"http://127.0.0.1:{port}/api/export",
            data=json.dumps({
                "brief": {
                    "topic": "Studio Export Test",
                    "slides": [{"archetype": "cover", "title": "Studio Test"}],
                }
            }).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=10) as r:
            blob = r.read()
            assert blob[:2] == b"PK"
    finally:
        srv.shutdown()
        srv.server_close()


def test_cli_component_validate_and_mask_cleanup(tmp_path: Path, capsys) -> None:
    from openppt.rewriter import extract_slot_contract, rewrite_deck_in_place

    assert cli_main(["component", "list", "--category", "visual_card"]) == 0
    listed = json.loads(capsys.readouterr().out)
    assert len(listed) == 4

    assert cli_main(["component", "schema", "ui_dashboard"]) == 0
    schema = json.loads(capsys.readouterr().out)
    assert schema["component_id"] == "ui_dashboard"

    # Build a dark flagship slide, inject an unreferenced picture slot and a D022-style empty white mask
    brief = {
        "topic": "组件与遮罩回归测试",
        "mode": "flagship_3d",
        "palette": "neon_blue",
        "slides": [
            {"archetype": "cover", "title": "测试封面", "subtitle": "组件替换回归"},
        ],
    }
    raw_pptx = tmp_path / "base.pptx"
    brief_p = tmp_path / "brief.json"
    brief_p.write_text(json.dumps(brief, ensure_ascii=False), encoding="utf-8")
    assert cli_main(["build", str(brief_p), "-o", str(raw_pptx), "--no-templates"]) == 0
    capsys.readouterr()

    # Inject a Picture 17-mask light box + 1 synthetic content_photo pic frame directly into slide1.xml
    from io import BytesIO
    from PIL import Image
    from openppt.ooxml.package import A_NS, P_NS, R_NS, REL_NS

    masked_pptx = tmp_path / "masked.pptx"
    with zipfile.ZipFile(raw_pptx, "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist()}

    sl1 = ET.fromstring(zmap["ppt/slides/slide1.xml"])
    sp_tree = sl1.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree is not None
    mask_sp = ET.fromstring(
        f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">'
        '<p:nvSpPr><p:cNvPr id="991" name="Picture 17-mask"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="900000" y="900000"/><a:ext cx="3600000" cy="2400000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="bg1"/></a:solidFill></p:spPr>'
        '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody>'
        "</p:sp>"
    )
    sp_tree.append(mask_sp)

    # Add a synthetic opaque photo image media + <p:pic>
    img_buf = BytesIO()
    Image.new("RGB", (640, 400), (20, 40, 80)).save(img_buf, format="PNG")
    zmap["ppt/media/donor_slot.png"] = img_buf.getvalue()
    rels1 = ET.fromstring(zmap["ppt/slides/_rels/slide1.xml.rels"])
    ET.SubElement(
        rels1,
        f"{{{REL_NS}}}Relationship",
        Id="rId99",
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target="../media/donor_slot.png",
    )
    pic_el = ET.fromstring(
        f'<p:pic xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">'
        '<p:nvPicPr><p:cNvPr id="992" name="ContentPhoto1"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
        '<p:blipFill><a:blip r:embed="rId99"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        '<p:spPr><a:xfrm><a:off x="6200000" y="1600000"/><a:ext cx="4800000" cy="3000000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
        "</p:pic>"
    )
    sp_tree.append(pic_el)
    zmap["ppt/slides/slide1.xml"] = ET.tostring(sl1, xml_declaration=True, encoding="UTF-8", standalone="yes")
    zmap["ppt/slides/_rels/slide1.xml.rels"] = ET.tostring(rels1, xml_declaration=True, encoding="UTF-8", standalone="yes")
    with zipfile.ZipFile(masked_pptx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)

    contract = extract_slot_contract(masked_pptx)
    contract_p = tmp_path / "contract.json"
    contract_p.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")

    # Fill all slots within budget_u + map synthetic content_photo to ui_dashboard (with middle dot for autofix)
    import math

    slot_map = {}
    for s in contract["slides"][0]["slots"]:
        if s.get("single_char"):
            slot_map[s["slot_id"]] = "星"
        else:
            lo_u, hi_u = s.get("budget_u") or [2.0, 10.0]
            n_ch = max(1, min(int(math.floor(float(hi_u))), int(math.ceil(float(lo_u)))))
            slot_map[s["slot_id"]] = "星枢" * ((n_ch + 1) // 2)
            slot_map[s["slot_id"]] = slot_map[s["slot_id"]][:n_ch]
    content_pics = [
        int(p["pic_idx"])
        for p in contract["slides"][0]["replaceable_pics"]
        if p.get("role") == "content_photo" and not p.get("has_svg_blip")
    ]
    pic_idx = str(content_pics[-1])
    hide_pics = [p for p in content_pics[:-1]]
    spec_obj = {
        "contract": str(contract_p),
        "style": "neon_blue",
        "mode": "flagship_3d",
        "slides": {
            "1": {
                "slots": slot_map,
                "hide_pics": hide_pics,
                "pics": {
                    pic_idx: {
                        "component": "ui_dashboard",
                        "props": {
                            "title": f"星枢 {chr(0x00B7)} 监控看板",
                            "status_badge": "LIVE | 正常",
                        },
                    }
                },
            }
        },
    }
    spec_p = tmp_path / "spec.json"
    spec_p.write_text(json.dumps(spec_obj, ensure_ascii=False, indent=2), encoding="utf-8")
    assert cli_main([
        "validate-spec", str(spec_p), "--contract", str(contract_p), "--mode", "flagship_3d", "--in-place",
    ]) == 0
    val_rep = json.loads(capsys.readouterr().out)
    assert val_rep["valid"] is True
    assert val_rep["autofixes"]["middle_dots_fixed"] == 1

    final_pptx = tmp_path / "final.pptx"
    rw_res = rewrite_deck_in_place(masked_pptx, spec_p, final_pptx)
    assert rw_res["masks_removed"] == 1
    assert rw_res["pics_replaced"] == 1
    assert rw_res["audit"]["hard_issues"] == 0
    assert rw_res["visual_audit"]["visual_issues"] == 0

    with zipfile.ZipFile(final_pptx, "r") as zchk:
        sl1_final = ET.fromstring(zchk.read("ppt/slides/slide1.xml"))
    names_after = {c.get("name") for c in sl1_final.findall(f".//{{{P_NS}}}cNvPr")}
    assert "Picture 17-mask" not in names_after


def test_source_contains_no_tokens() -> None:
    openppt_root = Path(__file__).resolve().parents[1]
    for py_file in openppt_root.rglob("*.py"):
        if py_file.resolve() == Path(__file__).resolve():
            continue
        txt = py_file.read_text(encoding="utf-8", errors="ignore")
        assert ("hf_" + "ZKL") not in txt
        assert ("ms-" + "023c") not in txt
    assert get_secret("NONEXISTENT_OPENPPT_TEST_KEY") is None

"""Tests for v3 cross-deck OOXML assembly, shell harmonization, recoloring, grafting, rewriting, and CLI."""
from __future__ import annotations

import json
from pathlib import Path
import zipfile

import pytest
from PIL import Image

from openppt.assembler import (
    auto_build_harmonize_spec,
    compose_pure_ooxml,
    graft_native_chart_or_table,
    harmonize_assembled_shell,
    recolor_pptx_full_stack,
)
from openppt.cli import main as cli_main
from openppt.engines.composer import _templates_available, build_deck
from openppt.errors import VaultError
from openppt.ooxml.package import Package
from openppt.rewriter import extract_slot_contract, rewrite_deck_in_place
from openppt.scene_bank import (
    materialize_flagship_plan,
    materialize_scientific_plan,
    plan_flagship_deck,
    plan_scientific_deck,
)
from openppt.vault.connectors import HFScientificVault, MSCoolVault, _atomic_download_candidates
from openppt.vault.fonts import verify_font_pack


def _make_sample_vector_decks(tmp_path: Path) -> tuple[Path, Path, Path]:
    """Create two crisp self-contained decks (one with chart, one with table) plus a test PNG."""
    img_p = tmp_path / "sample.png"
    Image.new("RGB", (640, 360), (20, 140, 220)).save(img_p, format="PNG")

    deck_a = tmp_path / "deck_a.pptx"
    deck_b = tmp_path / "deck_b.pptx"

    brief_a = {
        "topic": "光学互连基础研究",
        "mode": "scientific",
        "palette": "nsfc_navy",
        "chapters": ["背景", "方案", "实验", "总结"],
        "slides": [
            {"archetype": "cover", "title": "光学互连基础研究", "subtitle": "测试封面副标题"},
            {
                "archetype": "data_chart",
                "title": "吞吐量对比测试",
                "units": [{"metric": "3.2x", "title": "峰值倍率", "body": "高能效互连通道表现"}],
                "chart": {
                    "chart_type": "column",
                    "title": "Benchmark",
                    "categories": ["A", "B", "C"],
                    "series": [{"name": "Baseline", "values": [10, 20, 30]}, {"name": "Ours", "values": [25, 45, 70]}],
                },
            },
            {"archetype": "closing", "title": "感谢聆听", "subtitle": "欢迎讨论"},
        ],
    }
    brief_b = {
        "topic": "异构系统对照表",
        "mode": "flagship_3d",
        "palette": "neon_blue",
        "chapters": ["痛点", "架构", "对比", "展望"],
        "slides": [
            {"archetype": "cover", "title": "异构系统对照表"},
            {
                "archetype": "comparison_table",
                "title": "核心参数对比",
                "table": {
                    "headers": ["指标", "传统方案", "本方案"],
                    "rows": [["功耗", "15 pJ/bit", "2.1 pJ/bit"], ["时延", "480 ns", "95 ns"]],
                },
            },
        ],
    }
    build_deck(brief_a, out_path=deck_a, use_templates=False)
    build_deck(brief_b, out_path=deck_b, use_templates=False)
    return deck_a, deck_b, img_p


def test_ooxml_splice_harmonize_recolor_graft_and_rewrite(tmp_path: Path) -> None:
    deck_a, deck_b, img_p = _make_sample_vector_decks(tmp_path)
    spliced = tmp_path / "spliced.pptx"
    harmonized = tmp_path / "harmonized.pptx"
    recolored = tmp_path / "recolored.pptx"
    grafted = tmp_path / "grafted.pptx"
    rewritten = tmp_path / "rewritten.pptx"

    res_sp = compose_pure_ooxml(
        {
            "anchor_pptx": str(deck_a),
            "out_pptx": str(spliced),
            "bg_mode": "donor",
            "sequence": [
                {"src": str(deck_a), "slide": 1},
                {"src": str(deck_a), "slide": 2},
                {"src": str(deck_b), "slide": 2},
                {"src": str(deck_a), "slide": 3},
            ],
        },
        spliced,
    )
    assert res_sp["slides"] == 4
    assert spliced.is_file()

    # Harmonize top shell across anchor + borrowed slide
    seq_meta = [
        {"src": str(deck_a), "slide": 1, "target_scene": "cover"},
        {"src": str(deck_a), "slide": 2, "target_scene": "data_chart"},
        {"src": str(deck_b), "slide": 2, "target_scene": "comparison_table"},
        {"src": str(deck_a), "slide": 3, "target_scene": "closing"},
    ]
    h_spec = auto_build_harmonize_spec(spliced, seq_meta, chapters=["背景", "方案", "实验", "总结"])
    harm_res = harmonize_assembled_shell(spliced, harmonized, h_spec)
    assert "backdrops_unified" in harm_res and harmonized.is_file()

    # 4-layer HSV recolor (blue -> emerald_cyber)
    rec_res = recolor_pptx_full_stack(harmonized, recolored, to_style="emerald_cyber", from_band="blue")
    assert rec_res["xml_parts_touched"] >= 1
    assert recolored.is_file()

    # Graft native chart from slide 2 onto slide 4
    grf_res = graft_native_chart_or_table(
        recolored,
        grafted,
        target_slide_num=4,
        donor_pptx=deck_a,
        donor_slide_num=2,
        kind="chart",
        target_box_pt=(80.0, 150.0, 420.0, 260.0),
    )
    assert grf_res["kind"] == "chart"

    contract = extract_slot_contract(grafted)
    assert contract["slide_count"] == 4
    assert len(contract["slides"][1]["charts"]) == 1
    assert len(contract["slides"][2]["tables"]) == 1
    assert len(contract["slides"][3]["charts"]) == 1

    # Find first text slot on slide 1 and first on slide 2 + update chart + table + picture if present
    s1_slot = contract["slides"][0]["slots"][0]["slot_id"]
    s2_slot = contract["slides"][1]["slots"][0]["slot_id"]
    spec: dict = {
        "extra_forbidden": ["光学互连基础研究"],
        "slides": {
            "1": {"slots": {}},
            "2": {
                "slots": {},
                "charts": {
                    "0": {
                        "title": "Throughput Tbps",
                        "categories": ["Q1", "Q2", "Q3"],
                        "series": [{"name": "Legacy", "values": [1.0, 1.4, 1.8]}, {"name": "CPO-3.2T", "values": [2.2, 3.2, 4.8]}],
                    }
                },
            },
            "3": {
                "slots": {},
                "tables": {"0": [["Metric", "Old", "New"], ["Power", "15 pJ/b", "1.9 pJ/b"], ["Delay", "480 ns", "82 ns"]]},
            },
            "4": {"slots": {}},
        },
    }
    for sl_c in contract["slides"]:
        s_str = str(sl_c["slide"])
        sl_slots = spec["slides"][s_str]["slots"]
        for slot in sl_c["slots"]:
            if "光学互连基础研究" in slot["text"] or slot["slot_id"] in (s1_slot, s2_slot):
                sl_slots[slot["slot_id"]] = "硅光共封装 3.2Tbps 引擎"
        content_pics = [p["pic_idx"] for p in sl_c.get("replaceable_pics", []) if p.get("role") == "content_photo" and not p.get("has_svg_blip")]
        if s_str == "2" and content_pics:
            spec["slides"][s_str]["pics"] = {str(content_pics[0]): {"src": str(img_p), "fit": "cover"}}
            if len(content_pics) > 1:
                spec["slides"][s_str]["hide_pics"] = content_pics[1:]
        elif content_pics:
            spec["slides"][s_str]["hide_pics"] = content_pics

    rw_res = rewrite_deck_in_place(grafted, spec, rewritten)
    assert rw_res["audit"]["hard_issues"] == 0, rw_res["audit"]
    assert rw_res["audit"]["unverified_fonts"] == []
    assert rw_res["charts_updated"] == 1
    assert rw_res["tables_updated"] == 1
    with zipfile.ZipFile(str(rewritten), "r") as z:
        xlsx_names = [n for n in z.namelist() if n.endswith(".xlsx")]
        assert len(xlsx_names) >= 1


@pytest.mark.skipif(not _templates_available("flagship_3d"), reason="Flagship cached vault missing")
def test_live_flagship_cli_assemble_rewrite_and_autobinder(tmp_path: Path, capsys) -> None:
    plan = plan_flagship_deck("面向下一代智算中心的 3.2Tbps 硅光共封装光学 CPO 互连系统路演", style="neon_blue", scenes=["cover", "toc", "pain_points", "closing"])
    recipe = materialize_flagship_plan(plan)
    assert len(recipe["sequence"]) == 4

    assembled = tmp_path / "cli_assembled.pptx"
    contract_p = tmp_path / "cli_contract.json"
    spec_p = tmp_path / "cli_rewrite_spec.json"
    final_p = tmp_path / "cli_final.pptx"

    rc = cli_main([
        "assemble",
        "--topic", "3.2Tbps 硅光共封装光学互连",
        "--mode", "flagship_3d",
        "--style", "neon_blue",
        "--scenes", "cover,toc,pain_points,closing",
        "--chapters", "背景痛点,硅光架构,实测对比,未来展望",
        "-o", str(assembled),
        "--contract", str(contract_p),
    ])
    assert rc == 0
    _ = capsys.readouterr()
    assert assembled.is_file() and contract_p.is_file()

    contract = json.loads(contract_p.read_text(encoding="utf-8"))
    slides_rw = {}
    for sl in contract["slides"]:
        s_map = {}
        for idx, slot in enumerate(sl["slots"]):
            s_map[slot["slot_id"]] = "1" if slot["single_char"] else f"智算光联 {sl['slide']}-{idx}"
        hide_p = [p["pic_idx"] for p in sl.get("replaceable_pics", []) if p.get("role") == "content_photo" and not p.get("has_svg_blip")]
        slides_rw[str(sl["slide"])] = {"slots": s_map, "hide_pics": hide_p}
    spec_p.write_text(
        json.dumps({"font_profile": contract.get("font_profile"), "slides": slides_rw}, ensure_ascii=False),
        encoding="utf-8",
    )

    rc_rw = cli_main(["rewrite", str(assembled), "--spec", str(spec_p), "-o", str(final_p)])
    rw_json = json.loads(capsys.readouterr().out)
    # Filler text and no render: the delivery gate may hold the deck on the static title-contrast estimate or on
    # numbering ('1' typed into single-char slots), never on leaks, fonts or broken parts; every hard item says
    # where and how to fix it, and the exit code follows the verdict.
    hard = rw_json["delivery_status"]["hard_list"]
    assert {h["code"] for h in hard} <= {"unreadable_text", "title_prefix_mixed", "toc_number_mismatch", "divider_number_mismatch"}
    assert all(h["fix"] and h["slide"] for h in hard)
    assert rw_json["audit"]["hard_issues"] == len(hard)
    assert rc_rw == (2 if hard else rw_json["delivery_status"]["exit_code"])
    assert rw_json["audit"]["unverified_fonts"] == []
    assert final_p.is_file()
    assert Package(final_p.read_bytes()).validate() == []

    # Verify multi-tier flagship fonts are preserved on Cover & TOC rather than collapsed to Microsoft YaHei
    with zipfile.ZipFile(str(final_p), "r") as zf:
        s1_xml = zf.read("ppt/slides/slide1.xml").decode("utf-8", errors="ignore")
        s2_xml = zf.read("ppt/slides/slide2.xml").decode("utf-8", errors="ignore")
    assert "演示镇魂行楷" in s1_xml or "优设标题黑" in s1_xml
    assert "优设标题黑" in s2_xml


@pytest.mark.skipif(not _templates_available("scientific"), reason="Scientific cached vault missing")
def test_live_scientific_plan_and_autobinder(tmp_path: Path) -> None:
    plan = plan_scientific_deck("胶质母细胞瘤纳米酶靶向治疗研究", palette="nsfc_navy", scenes=["cover", "toc", "experimental_results", "closing"])
    recipe = materialize_scientific_plan(plan)
    assert len(recipe["sequence"]) == 4
    assert "蓝粉" not in plan["anchor_deck"]["name"]

    out_p = tmp_path / "autobound_sci.pptx"
    raw, report = build_deck(
        {
            "topic": "跨血脑屏障纳米酶靶向治疗研究",
            "subtitle": "国家自然科学基金重点项目汇报",
            "mode": "scientific",
            "palette": "nsfc_navy",
            "chapters": ["科学问题", "构建策略", "机制验证", "研究计划"],
            "slides": [
                {"archetype": "cover", "title": "纳米酶靶向调控研究"},
                {"archetype": "toc", "title": "汇报提纲", "units": [{"badge": "01", "title": "立项背景", "body": "突破血脑屏障递送瓶颈"}]},
                {"archetype": "bento_cards", "title": "核心创新", "units": [{"badge": "01", "title": "仿生修饰", "metric": "4.8x", "body": "肿瘤富集率提升"}]},
                {"archetype": "closing", "title": "感谢各位专家审阅"},
            ],
        },
        out_path=out_p,
        use_templates=True,
    )
    assert report.get("engine") == "template_v3"
    assert report["audit"]["hard_issues"] == 0
    assert report["audit"]["unverified_fonts"] == []
    assert Package(raw).validate() == []
    # Removing unused stock photos can shrink the file considerably. Verify the
    # actual exported pages and editable text instead of counting compressed bytes.
    assert raw == out_p.read_bytes()
    pages = extract_slot_contract(out_p)["slides"]
    assert len(pages) == 4
    texts = [[s["text"] for s in page["slots"]] for page in pages]
    assert texts[0].count("纳米酶靶向调控研究") == 1
    assert "国家自然科学基金重点项目汇报" in texts[0]
    assert sum(t.isdigit() for t in texts[1]) <= 1
    for page, expected in zip(texts[1:], [("立项背景", "突破血脑屏障递送瓶颈"),
                                         ("仿生修饰", "肿瘤富集率提升", "4.8x"), ("感谢各位专家审阅",)]):
        for value in expected:
            assert "".join(page).count(value) == 1
    assert not any(pic["role"] == "content_photo" for pic in pages[2]["replaceable_pics"])


def test_zero_token_public_cloud_bootstrap_and_lazy_plan(tmp_path: Path, monkeypatch) -> None:
    monkeypatch.delenv("MODELSCOPE_API_TOKEN", raising=False)
    monkeypatch.delenv("HF_TOKEN", raising=False)
    monkeypatch.setattr("openppt.vault.credentials.load_dotenv_into_env", lambda *a, **kw: None)

    fresh_cache = tmp_path / "fresh_cache"
    ms = MSCoolVault(cache_dir=fresh_cache / "ms_cool")
    assert ms._token is None

    ms_man = ms.fetch_manifest_v12()
    caps = [c for c in (ms_man.get("capsules") or []) if float(c.get("size_kb", 99999.0)) < 900.0 and c.get("vault_path")]
    assert caps
    small_cap = min(caps, key=lambda c: float(c["size_kb"]))
    cap_path = ms.fetch_file(small_cap["vault_path"], timeout=120)
    assert cap_path.is_file() and cap_path.read_bytes()[:2] == b"PK"

    hf = HFScientificVault(cache_dir=fresh_cache / "hf_scientific")
    assert hf._token is None
    hf_man = hf.fetch_manifest()
    assert len(hf_man.get("templates") or []) >= 200

    sci_plan = plan_scientific_deck(
        "零密钥公开云端科研测试",
        palette="nsfc_navy",
        scenes=["cover", "toc", "experimental_results", "closing"],
        cache_dir=fresh_cache,
    )
    # Single-template default: a scene the anchor cannot really provide (e.g. no TOC page) is skipped and reported.
    assert len(sci_plan["slides"]) + len(sci_plan["assembly_policy"]["scene_gaps"]) == 4
    assert sci_plan["assembly_policy"]["unique_decks"] == 1
    downloaded_pptx = list(fresh_cache.rglob("*.pptx"))
    assert downloaded_pptx == [cap_path]


def test_font_pack_sha256_mismatch_and_corrupt_ttf_detection(tmp_path: Path) -> None:
    payload = tmp_path / "payload.bin"
    payload.write_bytes(b"simulated zip payload bytes")
    dest = tmp_path / "downloaded.zip"
    with pytest.raises(VaultError) as exc_info:
        _atomic_download_candidates(
            [payload.as_uri()],
            dest,
            [{}],
            timeout=10,
            expected_sha256="0" * 64,
            retries=1,
        )
    assert exc_info.value.code == "VAULT_CHECKSUM_MISMATCH"
    assert not dest.exists()

    bad_cache = tmp_path / "bad_font_cache"
    fonts_dir = bad_cache / "ms_cool" / "fonts"
    fonts_dir.mkdir(parents=True, exist_ok=True)
    (fonts_dir / "FONTS_MANIFEST.json").write_text(
        json.dumps({
            "version": "test",
            "sha256": "0" * 64,
            "vault_path": "fonts/free_commercial_fonts_v12.zip",
            "fonts": [
                {
                    "file": "YouSheBiaoTiHei.ttf",
                    "pptx_whitelist_name": "优设标题黑",
                    "ttf_family": "YouSheBiaoTiHei",
                    "ttf_style": "Regular",
                    "size_mb": 1.35,
                }
            ],
        }, ensure_ascii=False),
        encoding="utf-8",
    )
    (fonts_dir / "YouSheBiaoTiHei.ttf").write_bytes(b"NOT_A_FONT")

    ver = verify_font_pack(cache_dir=bad_cache, check_all=True)
    assert ver["complete"] is False
    assert ver["verified_vault_count"] == 0
    assert any(item["file"] == "YouSheBiaoTiHei.ttf" for item in ver["missing_or_corrupt"])

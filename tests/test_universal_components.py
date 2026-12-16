"""Tests for OpenPPT Universal Component Registry and 2x-supersampled visual cards."""
from __future__ import annotations

import io
from pathlib import Path
import re

from lxml import etree as ET
import numpy as np
from PIL import Image
import pytest

from openppt.components import (
    get_component_schema,
    instantiate_motif_component,
    list_components,
    render_ui_dashboard,
    render_visual_component,
    sanitize_middle_dots,
    sanitize_props,
)
from openppt.ir import CHART_TYPES_ALL
from openppt.ooxml.package import NS


def _assert_crisp_png(png_bytes: bytes, expected_size: tuple[int, int] = (1600, 1000)) -> Image.Image:
    assert png_bytes[:8] == b"\x89PNG\r\n\x1a\n"
    img = Image.open(io.BytesIO(png_bytes))
    assert img.size == expected_size
    arr = np.asarray(img.convert("RGB"), dtype=np.float32)
    assert float(arr.std()) > 18.0
    assert float(arr.max() - arr.min()) > 120.0
    return img


def test_list_components_covers_all_three_families() -> None:
    all_comps = list_components()
    by_cat: dict[str, list[dict]] = {}
    for item in all_comps:
        by_cat.setdefault(item["category"], []).append(item)

    assert len(by_cat["visual_card"]) == 4
    assert {c["component_id"] for c in by_cat["visual_card"]} == {
        "ui_dashboard",
        "arch_blueprint",
        "workflow_loop",
        "metric_spotlight",
    }

    chart_ids = {c["component_id"] for c in by_cat["chart_3d"]}
    assert chart_ids == set(CHART_TYPES_ALL)

    motifs = by_cat["craft_motif"]
    assert len(motifs) >= 27
    for m in motifs:
        assert m["motif_id"] == m["component_id"]
        assert m["archetype"] in ("bento_cards", "process_flow")
        assert m["mode"] in ("flagship_3d", "scientific")
        assert isinstance(m["card_count"], int) and m["card_count"] >= 2
        assert set(m["budget_u"].keys()) == {"badge", "title", "body"}

    # Category and mode filtering
    sci_motifs = list_components(category="craft_motif", mode="scientific")
    f3d_motifs = list_components(category="craft_motif", mode="flagship_3d")
    assert len(sci_motifs) >= 18
    assert len(f3d_motifs) >= 6
    assert all(m["mode"] == "scientific" for m in sci_motifs)
    assert all(m["mode"] == "flagship_3d" for m in f3d_motifs)
    assert len(list_components(category="visual_card", mode="scientific")) == 4
    assert len(list_components(category="chart_3d", mode="flagship_3d")) == len(CHART_TYPES_ALL)
    assert len(list_components(category="chart_2d")) == 6
    native_diags = list_components(category="native_diagram")
    assert {c["component_id"] for c in native_diags} == {
        "native_arch_layers",
        "native_process_flow",
        "native_kpi_bento",
        "native_versus_matrix",
    }


def test_get_component_schema_and_end_to_end_examples(tmp_path: Path) -> None:
    for cid in ("ui_dashboard", "arch_blueprint", "workflow_loop", "metric_spotlight"):
        entry = get_component_schema(cid)
        assert entry["category"] == "visual_card"
        assert "schema" in entry and "properties" in entry["schema"]
        assert "example" in entry
        out_file = tmp_path / f"{cid}.png"
        png = render_visual_component(
            cid,
            entry["example"],
            style="neon_blue",
            mode="flagship_3d",
            out_path=out_file,
        )
        assert out_file.is_file() and out_file.read_bytes() == png
        _assert_crisp_png(png, (1600, 1000))

    chart_entry = get_component_schema("cylinder_3d")
    assert chart_entry["category"] == "chart_3d"
    assert chart_entry["example"]["chart_type"] == "cylinder_3d"
    for field in ("chart_type", "title", "unit", "categories", "series", "peak_callout", "show_pedestal", "show_trend_arrow"):
        assert field in chart_entry["schema"]["properties"]

    motif_entry = get_component_schema("flagship_3d_bento_cards_01_bb4f5e5470")
    assert motif_entry["category"] == "craft_motif"
    assert motif_entry["budget_u"]["title"] > 0
    res = instantiate_motif_component(
        motif_entry["motif_id"],
        motif_entry["example"]["items"],
        style="cyan_biotech",
        mode="flagship_3d",
    )
    root = ET.fromstring(res["group_xml"].encode("utf-8"))
    assert root.tag.endswith("grpSp")

    with pytest.raises(ValueError, match="Unknown component_id"):
        get_component_schema("nonexistent_component_xyz")
    with pytest.raises(ValueError, match="Valid visual_card IDs"):
        render_visual_component("cylinder_3d", {})


@pytest.mark.parametrize("cid", ["ui_dashboard", "arch_blueprint", "workflow_loop", "metric_spotlight"])
def test_visual_cards_dual_modes_and_custom_palettes(cid: str) -> None:
    example = get_component_schema(cid)["example"]

    png_3d = render_visual_component(cid, example, style="cyan_biotech", mode="flagship_3d")
    _assert_crisp_png(png_3d, (1600, 1000))

    for sci_style in ("crimson_award", "teal_lab"):
        png_sci = render_visual_component(cid, example, style=sci_style, mode="scientific")
        _assert_crisp_png(png_sci, (1600, 1000))

    # Safe fallback when style is "auto" or unfamiliar
    png_auto_3d = render_visual_component(cid, example, style="auto", mode="flagship_3d")
    png_unk_sci = render_visual_component(cid, example, style="unfamiliar_theme_xyz", mode="scientific")
    _assert_crisp_png(png_auto_3d, (1600, 1000))
    _assert_crisp_png(png_unk_sci, (1600, 1000))


def test_ui_dashboard_light_and_dark_surfaces_differ() -> None:
    example = get_component_schema("ui_dashboard")["example"]
    light_png = render_ui_dashboard(example, style="neon_blue", mode="flagship_3d", light_surface=True)
    dark_png = render_ui_dashboard(example, style="neon_blue", mode="flagship_3d", light_surface=False)
    arr_l = np.asarray(Image.open(io.BytesIO(light_png)).convert("RGB"), dtype=np.float32)
    arr_d = np.asarray(Image.open(io.BytesIO(dark_png)).convert("RGB"), dtype=np.float32)
    assert float(arr_l.mean()) > float(arr_d.mean()) + 55.0


def test_dense_cjk_stress_test_all_visual_cards() -> None:
    long_cjk = (
        "面向超大规模多模态基础模型分布式训练与低时延高并发在线推理场景的异构算力调度引擎"
        "与自适应混合精度量化压缩及全链路故障自愈观测协同平台持续演进实践验证分析报告"
    )
    stress_props: dict[str, dict] = {
        "ui_dashboard": {
            "title": long_cjk,
            "status_badge": "LIVE | " + long_cjk[:30],
            "kpis": [
                {"label": long_cjk[:28], "value": "99.985%", "delta": "+24.6%", "progress": 0.94},
                {"label": long_cjk[:28], "value": "1,284,500", "delta": "+18.9%", "progress": 0.87},
                {"label": long_cjk[:28], "value": "8.42 ms", "delta": "-31.5%", "progress": 0.79},
                {"label": long_cjk[:28], "value": "4.62x", "delta": "+15.2%", "progress": 0.91},
            ],
            "chart_title": long_cjk[:44],
            "series_label": long_cjk[:24],
            "points": [
                {"label": f"批次{i}核心指标", "value": 300 + i * 95} for i in range(8)
            ],
            "alerts": [
                {"title": long_cjk[:60], "meta": long_cjk[:36], "status": "正常通过", "level": "ok"},
                {"title": long_cjk[:60], "meta": long_cjk[:36], "status": "边缘预警", "level": "warn"},
                {"title": long_cjk[:60], "meta": long_cjk[:36], "status": "告警收敛", "level": "alert"},
                {"title": long_cjk[:60], "meta": long_cjk[:36], "status": "已验证", "level": "ok"},
            ],
        },
        "arch_blueprint": {
            "title": long_cjk[:46],
            "subtitle": long_cjk[:44],
            "layers": [
                {"name": long_cjk[:24], "nodes": [long_cjk[:26], long_cjk[:26], long_cjk[:26], long_cjk[:26], long_cjk[:26]]},
                {"name": long_cjk[:24], "nodes": [long_cjk[:26], long_cjk[:26], long_cjk[:26], long_cjk[:26]]},
                {"name": long_cjk[:24], "nodes": [long_cjk[:26], long_cjk[:26], long_cjk[:26]]},
            ],
            "side_pillar": {"title": long_cjk[:22], "items": [long_cjk[:24], long_cjk[:24], long_cjk[:24], long_cjk[:24]]},
        },
        "workflow_loop": {
            "title": long_cjk[:46],
            "subtitle": long_cjk[:44],
            "loop_label": long_cjk[:42],
            "steps": [
                {"index": f"0{i}", "title": long_cjk[:22], "detail": long_cjk[:80], "metric": f"99.{i}%"}
                for i in range(1, 6)
            ],
        },
        "metric_spotlight": {
            "title": long_cjk[:46],
            "subtitle": long_cjk[:42],
            "center_badge": "BENCHMARK | " + long_cjk[:14],
            "center_value": "99.94%",
            "center_label": long_cjk[:36],
            "satellites": [
                {"title": long_cjk[:24], "value": "1,480 TOPS", "detail": long_cjk[:64]},
                {"title": long_cjk[:24], "value": "0.35 pJ/bit", "detail": long_cjk[:64]},
                {"title": long_cjk[:24], "value": "1.82 ns", "detail": long_cjk[:64]},
                {"title": long_cjk[:24], "value": "4.85x", "detail": long_cjk[:64]},
            ],
        },
    }

    for cid, props in stress_props.items():
        png = render_visual_component(cid, props, style="cyan_biotech", mode="flagship_3d")
        _assert_crisp_png(png, (1600, 1000))


@pytest.mark.parametrize("cid", ["ui_dashboard", "arch_blueprint", "workflow_loop", "metric_spotlight"])
@pytest.mark.parametrize("target_size", [(1200, 1000), (1920, 1000)])
def test_visual_cards_adaptive_aspect_ratios(cid: str, target_size: tuple[int, int]) -> None:
    example = get_component_schema(cid)["example"]
    png_3d = render_visual_component(cid, example, style="emerald_cyber", mode="flagship_3d", size=target_size)
    _assert_crisp_png(png_3d, target_size)
    png_sci = render_visual_component(cid, example, style="teal_lab", mode="scientific", size=target_size)
    _assert_crisp_png(png_sci, target_size)


@pytest.mark.parametrize("step_count", [3, 4, 5, 6])
def test_workflow_loop_scales_from_three_to_six_steps(step_count: int) -> None:
    base = get_component_schema("workflow_loop")["example"]
    steps = [
        {"index": f"{i:02d}", "title": f"协同阶段 {i}", "detail": "自动化编排评测与反馈闭环演化", "metric": f"9{i}.5%"}
        for i in range(1, step_count + 1)
    ]
    props = {**base, "steps": steps}
    png_1600 = render_visual_component("workflow_loop", props, style="neon_blue", mode="flagship_3d", size=(1600, 1000))
    _assert_crisp_png(png_1600, (1600, 1000))
    png_1200 = render_visual_component("workflow_loop", props, style="crimson_award", mode="scientific", size=(1200, 1000))
    _assert_crisp_png(png_1200, (1200, 1000))


def test_zero_middle_dots_sanitization_and_catalog_cleanliness(monkeypatch: pytest.MonkeyPatch) -> None:
    dot_a = "\u00b7"
    dot_b = "\u30fb"
    assert sanitize_middle_dots(f"智能算力{dot_a}分布式{dot_b}引擎") == "智能算力 | 分布式 | 引擎"

    nested = sanitize_props({
        "title": f"模块A{dot_a}模块B",
        "items": [{"detail": f"阶段一{dot_b}阶段二"}],
    })
    assert dot_a not in str(nested) and dot_b not in str(nested)
    assert nested["title"] == "模块A | 模块B"
    assert nested["items"][0]["detail"] == "阶段一 | 阶段二"

    # Verify all catalog metadata and examples have zero middle dots
    for entry in list_components():
        serialized = repr(entry)
        assert dot_a not in serialized and dot_b not in serialized

    # Verify rendered PNG text draw calls receive zero middle dots even when passed in props
    from openppt.components import visual_cards

    drawn_texts: list[str] = []
    orig_fit_single = visual_cards._fit_single_line
    orig_fit_multi = visual_cards._fit_multiline

    def _spy_single(text: str, *args, **kwargs):
        drawn_texts.append(text)
        return orig_fit_single(text, *args, **kwargs)

    def _spy_multi(text: str, *args, **kwargs):
        drawn_texts.append(text)
        return orig_fit_multi(text, *args, **kwargs)

    monkeypatch.setattr(visual_cards, "_fit_single_line", _spy_single)
    monkeypatch.setattr(visual_cards, "_fit_multiline", _spy_multi)

    dirty_props = {
        "title": f"光子引擎{dot_a}实时控制台{dot_b}概览",
        "status_badge": f"LIVE{dot_a}正常",
        "kpis": [
            {"label": f"指标{dot_a}吞吐", "value": "1200", "delta": "+10%", "progress": 0.8},
            {"label": f"指标{dot_b}延迟", "value": "8 ms", "delta": "-12%", "progress": 0.7},
        ],
        "chart_title": f"趋势{dot_a}监控",
        "series_label": f"序列{dot_b}主线",
        "points": [{"label": f"T1{dot_a}早", "value": 10}, {"label": f"T2{dot_b}晚", "value": 24}],
        "alerts": [{"title": f"事件{dot_a}检查", "meta": f"节点{dot_b}A", "status": "通过", "level": "ok"}],
    }
    png = render_visual_component("ui_dashboard", dirty_props, style="neon_blue", mode="flagship_3d")
    _assert_crisp_png(png, (1600, 1000))
    assert drawn_texts
    for txt in drawn_texts:
        assert dot_a not in txt and dot_b not in txt
    assert any(" | " in txt for txt in drawn_texts)


def test_instantiate_motif_component_all_slot_types_and_recoloring() -> None:
    dot_a = "\u00b7"
    dot_b = "\u30fb"

    # 1. Motif with badge + title + body (flagship_3d)
    res_3d = instantiate_motif_component(
        "flagship_3d_bento_cards_01_bb4f5e5470",
        [
            {"badge": "01", "title": f"高维张量{dot_a}调度", "body": f"自适应并行{dot_b}降低延迟 42%"},
            {"badge": "02", "title": "光互连封装", "body": "片上波导阵列提升带宽密度"},
            {"badge": "03", "title": "边缘推理", "body": "混合精度量化保持 99.6% 精度"},
        ],
        box_in=(0.6, 1.5, 12.1, 5.2),
        style="emerald_cyber",
        mode="flagship_3d",
    )
    assert res_3d["card_count"] == 3
    assert res_3d["style"] == "emerald_cyber"
    assert res_3d["report"]["fits"] is True
    for tok in ("{{badge}}", "{{title}}", "{{body}}", "data-token", dot_a, dot_b):
        assert tok not in res_3d["group_xml"]
    assert " | " in res_3d["group_xml"]

    root = ET.fromstring(res_3d["group_xml"].encode("utf-8"))
    ids = [el.get("id") for el in root.findall(".//p:cNvPr", NS)]
    assert len(ids) == len(set(ids))
    for clr in root.findall(".//a:srgbClr", NS):
        assert re.fullmatch(r"[0-9A-Fa-f]{6}", clr.get("val", ""))

    # 2. Motif with body-only slot (flagship_3d_bento_cards_02_ad3a9acf50)
    res_body_only = instantiate_motif_component(
        "flagship_3d_bento_cards_02_ad3a9acf50",
        [
            {"title": "感知模块", "body": "实时语义提取"},
            {"title": "规划模块", "body": "多步策略搜索"},
        ],
        style="teal_lab",
        mode="scientific",
    )
    assert res_body_only["card_count"] == 2
    assert res_body_only["mode"] == "scientific"
    for tok in ("{{badge}}", "{{title}}", "{{body}}", "data-token"):
        assert tok not in res_body_only["group_xml"]
    assert "感知模块" in res_body_only["group_xml"]

    # 3. Scientific motif with badge + title + body
    res_sci = instantiate_motif_component(
        "scientific_bento_cards_06_2ad87cc158",
        [
            {"badge": "A", "title": "分子动力学", "body": "模拟跨尺度构象演化和能量分布"},
            {"badge": "B", "title": "冷冻电镜重建", "body": "高分辨率三维密度图解析"},
        ],
        style="crimson_award",
        mode="scientific",
    )
    assert res_sci["style"] == "crimson_award"
    for tok in ("{{badge}}", "{{title}}", "{{body}}", "data-token"):
        assert tok not in res_sci["group_xml"]
    ET.fromstring(res_sci["group_xml"].encode("utf-8"))

    with pytest.raises(ValueError, match="Unknown motif_id"):
        instantiate_motif_component("missing_motif_xyz", [{"title": "x", "body": "y"}])

"""Regression tests for the 22-type Pure 3D/2.5D OpenPPT Native Chart Library, companion overlays, cross-color recoloring, and donor style preservation."""
from __future__ import annotations

from copy import deepcopy
import io
from pathlib import Path
import zipfile

from lxml import etree as ET
import pytest

from openppt.assembler.full_stack_recolor import recolor_pptx_full_stack
from openppt.components.registry import list_components
from openppt.engines.charts_tables import build_standalone_chart_parts, mount_vector_chart_card
from openppt.ir import CHART_TYPES_2D, CHART_TYPES_3D, CHART_TYPES_ALL, ChartSpec
from openppt.ooxml.package import NS, Package, local, pack_parts, rels_path, xml_bytes
from openppt.ooxml.primitives import create_base_package
from openppt.palettes import get_palette, oklab_distance
from openppt.rewriter.faithful_rewriter import rewrite_deck_in_place


def test_registry_exposes_all_22_pruned_3d_and_25d_native_chart_types() -> None:
    assert len(CHART_TYPES_3D) == 11
    assert len(CHART_TYPES_2D) == 11
    assert len(CHART_TYPES_ALL) == 22
    # Plain flat 2D report charts must be pruned from catalog, while legacy aliases still upgrade gracefully
    for dropped in ("column_2d", "bar_2d", "line_2d", "stacked_column_2d", "area_2d", "scatter_2d"):
        assert dropped not in CHART_TYPES_ALL
    comps = list_components(category="chart_3d")
    comp_ids = {c["component_id"] for c in comps}
    for ct in (
        "cylinder_target_3d",
        "matrix_3d",
        "gauge_half_25d",
        "butterfly_25d",
        "funnel_25d",
        "combo_column_line",
        "glow_area_2d",
        "radar_2d",
        "waterfall_2d",
        "bubble_2d",
        "doughnut_kpi",
        "progress_bar_2d",
        "doughnut_2d",
    ):
        assert ct in comp_ids


@pytest.mark.parametrize(
    ("chart_payload", "expected_xml_tokens"),
    [
        (
            {
                "chart_type": "cylinder_target_3d",
                "title": "节点达成率",
                "unit": "%",
                "target_value": 100.0,
                "categories": ["战区A", "战区B", "战区C"],
                "series": [{"name": "达成率", "values": [68, 82, 94]}],
            },
            ["<c:bar3DChart>", 'val="cylinder"', 'prstMaterial="clear"', "目标套筒余量"],
        ),
        (
            {
                "chart_type": "matrix_3d",
                "title": "三轴吞吐沙盘",
                "unit": "PFLOPS",
                "categories": ["Q1", "Q2", "Q3", "Q4"],
                "series": [
                    {"name": "推理", "values": [48, 66, 88, 118]},
                    {"name": "训练", "values": [34, 49, 68, 94]},
                    {"name": "仿真", "values": [22, 32, 46, 65]},
                ],
            },
            ["<c:bar3DChart>", '<c:grouping val="standard"/>', "<c:serAx>", 'val="1003"'],
        ),
        (
            {
                "chart_type": "gauge_half_25d",
                "title": "SLA健康度",
                "unit": "%",
                "target_value": 100.0,
                "center_kpi": "92.8%",
                "center_label": "健康指数",
                "categories": ["健康度"],
                "series": [{"name": "SLA", "values": [92.8]}],
            },
            ["<c:doughnutChart>", '<c:firstSliceAng val="270"/>', '<c:holeSize val="70"/>'],
        ),
        (
            {
                "chart_type": "butterfly_25d",
                "title": "双向PK对比",
                "unit": "分",
                "categories": ["吞吐", "时延", "兼容"],
                "series": [
                    {"name": "传统方案", "values": [58, 44, 52]},
                    {"name": "星枢引擎", "values": [96, 94, 98]},
                ],
            },
            ["<c:barChart>", '<c:tickLblPos val="low"/>', 'formatCode="0;0;0"', "<c:majorUnit"],
        ),
        (
            {
                "chart_type": "funnel_25d",
                "title": "转化漏斗",
                "unit": "家",
                "categories": ["触达", "验证", "签约", "增购"],
                "series": [{"name": "客户数", "values": [1200, 744, 410, 238]}],
            },
            ["<c:barChart>", "居中垫底", "1,200家 (100%)", "238 (20%)"],
        ),
        (
            {
                "chart_type": "combo_column_line",
                "title": "规模与增速",
                "unit": "亿元",
                "secondary_unit": "%",
                "secondary_num_fmt": '0"%"',
                "categories": ["2024", "2025", "2026"],
                "series": [
                    {"name": "规模", "values": [45, 68, 96], "error": [2.0, 2.5, 3.0], "axis": "primary"},
                    {"name": "增速", "values": [82, 88, 94], "axis": "secondary"},
                ],
            },
            ["<c:barChart>", "<c:lineChart>", "<c:errBars>", 'val="2002"', '<c:min val="0"/>'],
        ),
        (
            {
                "chart_type": "glow_area_2d",
                "title": "吞吐曲线",
                "categories": ["Q1", "Q2", "Q3", "Q4"],
                "series": [{"name": "QPS", "values": [30, 48, 72, 105]}],
                "reference_line": {"value": 80, "label": "目标 80"},
            },
            ["<c:areaChart>", "<c:lineChart>", "目标 80", 'val="dash"'],
        ),
        (
            {
                "chart_type": "radar_2d",
                "title": "五维对比",
                "categories": ["吞吐", "时延", "稳定性", "成本", "扩展性"],
                "series": [
                    {"name": "本方案", "values": [95, 92, 98, 88, 94]},
                    {"name": "基线", "values": [65, 58, 70, 62, 60]},
                ],
            },
            ["<c:radarChart>", '<c:tickLblPos val="none"/>'],
        ),
        (
            {
                "chart_type": "waterfall_2d",
                "title": "消融增益",
                "categories": ["Baseline", "+模块A", "+模块B", "Ours总计"],
                "series": [{"name": "mAP", "values": [75.0, 6.5, 4.5, 86.0]}],
            },
            ["<c:barChart>", "+6.5", "+4.5", "86"],
        ),
        (
            {
                "chart_type": "bubble_2d",
                "title": "三维气泡",
                "categories": ["A", "B", "C"],
                "series": [
                    {"name": "矩阵", "x_values": [10, 25, 40], "values": [60, 82, 95], "sizes": [20, 45, 80]},
                ],
            },
            ["<c:bubbleChart>", "<c:bubbleSize>", '<c:bubbleScale val="85"/>', 'path="circle"'],
        ),
        (
            {
                "chart_type": "doughnut_kpi",
                "title": "留存结构",
                "center_kpi": "94.6%",
                "center_label": "净留存",
                "categories": ["增购", "续约", "新签"],
                "series": [{"name": "占比", "values": [52, 34, 14]}],
            },
            ["<c:doughnutChart>", '<c:holeSize val="68"/>', 'contourW="0"'],
        ),
        (
            {
                "chart_type": "progress_bar_2d",
                "title": "跑分排行",
                "unit": "%",
                "categories": ["方案A", "方案B", "方案C"],
                "series": [{"name": "得分", "values": [96.5, 84.0, 71.2]}],
            },
            ["<c:barChart>", '<c:barDir val="bar"/>', "轨道余量"],
        ),
    ],
)
def test_expanded_chart_xml_and_xlsx_synthesis(chart_payload: dict, expected_xml_tokens: list[str]) -> None:
    pal = get_palette("neon_blue", mode="flagship_3d") if chart_payload["chart_type"].endswith("_3d") else get_palette("nsfc_navy", mode="scientific")
    c_xml, xlsx_bytes = build_standalone_chart_parts(chart_payload, pal, "HarmonyOS Sans SC")
    xml_str = c_xml.decode("utf-8")
    ET.fromstring(c_xml)
    for tok in expected_xml_tokens:
        assert tok in xml_str, f"Missing {tok} in {chart_payload['chart_type']}"
    with zipfile.ZipFile(io.BytesIO(xlsx_bytes), "r") as zf:
        sheet = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert "<sheetData>" in sheet


def test_companion_overlays_and_cross_color_peak_spotlight_preservation(tmp_path: Path) -> None:
    pal = get_palette("neon_blue", mode="flagship_3d")
    pkg = create_base_package(pal, slide_count=1, font_family="HarmonyOS Sans SC")
    ct_root = deepcopy(pkg.xml("[Content_Types].xml"))
    new_parts: dict[str, bytes] = {}
    sp_path = "ppt/slides/slide1.xml"
    sr_path = rels_path(sp_path)
    s_root = deepcopy(pkg.xml(sp_path))
    tree = s_root.find("p:cSld/p:spTree", NS)
    assert tree is not None
    s_rels = deepcopy(pkg.xml(sr_path))

    nxt = 30
    nxt = mount_vector_chart_card(
        tree,
        s_rels,
        ct_root,
        new_parts,
        1,
        {
            "chart_type": "cone_3d",
            "title": "跨期拱桥测试",
            "unit": "Gbps",
            "categories": ["Gen1", "Gen2", "Gen3", "Gen4"],
            "series": [{"name": "带宽", "values": [56, 112, 224, 448]}],
            "overlay_style": "cagr_bridge",
        },
        pal,
        (0.4, 0.4, 6.0, 3.2),
        start_id=nxt,
    )
    nxt = mount_vector_chart_card(
        tree,
        s_rels,
        ct_root,
        new_parts,
        2,
        {
            "chart_type": "cylinder_target_3d",
            "title": "玻璃套筒皇冠测试",
            "unit": "%",
            "target_value": 100.0,
            "categories": ["A", "B", "C"],
            "series": [{"name": "达成", "values": [65, 80, 94]}],
            "overlay_style": "peak_crown",
        },
        pal,
        (6.8, 0.4, 6.0, 3.2),
        start_id=nxt,
    )
    nxt = mount_vector_chart_card(
        tree,
        s_rels,
        ct_root,
        new_parts,
        3,
        {
            "chart_type": "funnel_25d",
            "title": "漏斗转化阶梯测试",
            "unit": "家",
            "categories": ["触达", "验证", "签约"],
            "series": [{"name": "规模", "values": [1000, 620, 340]}],
            "overlay_style": "funnel_steps",
        },
        pal,
        (0.4, 3.9, 6.0, 3.2),
        start_id=nxt,
    )
    nxt = mount_vector_chart_card(
        tree,
        s_rels,
        ct_root,
        new_parts,
        4,
        {
            "chart_type": "gauge_half_25d",
            "title": "半环遮罩测试",
            "unit": "%",
            "target_value": 100.0,
            "center_kpi": "91.5%",
            "center_label": "健康度",
            "categories": ["SLA"],
            "series": [{"name": "SLA", "values": [91.5]}],
        },
        pal,
        (6.8, 3.9, 6.0, 3.2),
        start_id=nxt,
    )

    new_parts[sp_path] = xml_bytes(s_root)
    new_parts[sr_path] = xml_bytes(s_rels)
    new_parts["[Content_Types].xml"] = xml_bytes(ct_root)
    merged = dict(pkg.parts)
    merged.update(new_parts)
    raw = pack_parts(merged)
    assert Package(raw).validate() == []

    sld_names = {el.get("name", "") for el in s_root.iter() if local(el.tag) == "cNvPr"}
    assert "vchart_1_bridge_rail" in sld_names
    assert "vchart_1_bridge_pill" in sld_names
    assert "vchart_2_crown_pill" in sld_names
    assert "vchart_3_funnel_step_0" in sld_names
    assert "vchart_4_center_kpi" in sld_names
    assert "vchart_4_gauge_baseline" in sld_names

    src_pptx = tmp_path / "src_neon.pptx"
    src_pptx.write_bytes(raw)
    for target_style in ("emerald_cyber", "black_gold", "crimson_red", "violet_cyber"):
        dst_pptx = tmp_path / f"rec_{target_style}.pptx"
        recolor_pptx_full_stack(src_pptx, dst_pptx, to_style=target_style, from_band="blue")
        rec_pkg = Package(dst_pptx.read_bytes())
        assert rec_pkg.validate() == []

        # 1) Peak-spotlight bar on cone_3d must remain distinct from base bars even on black_gold
        ch1 = rec_pkg.xml("ppt/charts/chart1.xml")
        dpt_mids = []
        for dpt in ch1.findall(".//c:dPt", NS):
            gs_list = dpt.findall("c:spPr/a:gradFill/a:gsLst/a:gs/a:srgbClr", NS)
            if gs_list:
                dpt_mids.append(gs_list[len(gs_list) // 2].get("val"))
        assert len(dpt_mids) == 4
        assert oklab_distance(dpt_mids[0], dpt_mids[-1]) >= 0.12, (target_style, dpt_mids)

        # 2) cylinder_target_3d frosted glass sleeve stays prstMaterial="clear" with alpha intact
        ch2_str = rec_pkg.parts["ppt/charts/chart2.xml"].decode("utf-8")
        assert 'prstMaterial="clear"' in ch2_str and "<a:alpha" in ch2_str

        # 3) funnel_25d invisible centering pad & gauge_half_25d bottom mask stay <a:noFill/>
        ch3 = rec_pkg.xml("ppt/charts/chart3.xml")
        ser0_sp = ch3.findall(".//c:ser/c:spPr", NS)[0]
        assert ser0_sp.find("a:noFill", NS) is not None
        ch4 = rec_pkg.xml("ppt/charts/chart4.xml")
        last_dpt_sp = ch4.findall(".//c:dPt/c:spPr", NS)[-1]
        assert last_dpt_sp.find("a:noFill", NS) is not None


def test_vector_chart_card_and_preserve_donor_style(tmp_path: Path) -> None:
    pal = get_palette("cobalt_light", mode="scientific")
    pkg = create_base_package(pal, slide_count=1, font_family="HarmonyOS Sans SC")
    ct_root = deepcopy(pkg.xml("[Content_Types].xml"))
    new_parts: dict[str, bytes] = {}
    sp_path = "ppt/slides/slide1.xml"
    sr_path = rels_path(sp_path)
    s_root = deepcopy(pkg.xml(sp_path))
    tree = s_root.find("p:cSld/p:spTree", NS)
    assert tree is not None
    s_rels = deepcopy(pkg.xml(sr_path))

    mount_vector_chart_card(
        tree,
        s_rels,
        ct_root,
        new_parts,
        1,
        {
            "chart_type": "doughnut_kpi",
            "title": "结构占比",
            "center_kpi": "88.5%",
            "center_label": "核心份额",
            "categories": ["核心", "辅助", "其他"],
            "series": [{"name": "份额", "values": [60, 28.5, 11.5]}],
        },
        pal,
        (0.5, 0.5, 6.0, 3.4),
        skin="saas_light",
    )
    new_parts[sp_path] = xml_bytes(s_root)
    new_parts[sr_path] = xml_bytes(s_rels)
    new_parts["[Content_Types].xml"] = xml_bytes(ct_root)
    merged = dict(pkg.parts)
    merged.update(new_parts)
    raw = pack_parts(merged)
    assert Package(raw).validate() == []

    src_pptx = tmp_path / "donor_ring.pptx"
    out_pptx = tmp_path / "rewritten_ring.pptx"
    src_pptx.write_bytes(raw)

    res = rewrite_deck_in_place(
        src_pptx,
        {
            "mode": "scientific",
            "style": "cobalt_light",
            "slides": {
                "1": {
                    "charts": {
                        "0": {
                            "preserve_donor_style": True,
                            "categories": ["模块一", "模块二", "模块三"],
                            "series": [{"name": "新份额", "values": [70, 20, 10]}],
                        }
                    }
                }
            },
        },
        out_pptx,
    )
    assert res["charts_updated"] == 1
    with zipfile.ZipFile(out_pptx, "r") as zf:
        ch_str = zf.read("ppt/charts/chart1.xml").decode("utf-8")
        assert '<c:holeSize val="68"/>' in ch_str
        assert "模块一" in ch_str
        assert "70.0" in ch_str

"""Offline tests for the 15-palette system, anti-monochrome recolor, dual 3D/2D charts,
world-adaptive visual cards, and 100% editable native OOXML diagrams.
"""

from __future__ import annotations

import colorsys
import io
import os
import sys
from pathlib import Path

from lxml import etree as ET
import numpy as np
from PIL import Image
import pytest

SRC_DIR = Path(__file__).resolve().parents[1] / "src"
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

os.environ.setdefault("OPENPPT_OFFLINE", "1")

from openppt.assembler.full_stack_recolor import (
    ALL_RECOLOR_PRESETS,
    recolor_pptx_full_stack,
    transform_hex_color,
    transform_rgb_array,
)
from openppt.components.native_diagrams import (
    NATIVE_DIAGRAM_TYPES,
    build_native_diagram_xml,
    inject_native_diagram_into_slide,
)
from openppt.components.visual_cards import (
    render_arch_blueprint,
    render_metric_spotlight,
    render_ui_dashboard,
    render_workflow_loop,
    resolve_design_world,
)
from openppt.engines.charts_tables import (
    build_data_chart_slide,
    build_standalone_chart_parts,
    resolve_chart_type,
)
from openppt.engines.composer import build_deck
from openppt.ir import (
    CHART_TYPES_2D,
    CHART_TYPES_3D,
    CHART_TYPES_ALL,
    ChartSpec,
    OpenPPTBrief,
    SlideSpec,
    resolve_peak_callout,
)
from openppt.ooxml.package import CT, NS, Package, local, xml_bytes
from openppt.ooxml.primitives import create_base_package, make_shape_sp
from openppt.palettes import (
    PALETTES,
    ensure_distinct_chart_series,
    harmonious_text_color_on,
    oklab_distance,
    resolve_palette,
    wcag_contrast,
)


def _hex_to_hsv(hex_str: str) -> tuple[float, float, float]:
    h = hex_str.strip().lstrip("#")
    r, g, b = int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0
    return colorsys.rgb_to_hsv(r, g, b)


# ---------------------------------------------------------------------------
# 1. Palettes, OKLab series separation, anti-hue-clash ink
# ---------------------------------------------------------------------------


def test_all_palettes_wcag_and_distinct_chart_series():
    expected_canonical = {
        "nsfc_navy",
        "crimson_award",
        "teal_lab",
        "academic_purple",
        "warm_academic",
        "slate_minimal",
        "academic_emerald",
        "talent_crimson",
        "nature_slate",
        "biomed_teal",
        "quantum_indigo",
        "neon_blue",
        "emerald_cyber",
        "black_gold",
        "cyan_biotech",
        "violet_cyber",
        "cobalt_executive",
        "cobalt_light",
        "emerald_fresh",
        "warm_consumer",
    }
    assert expected_canonical.issubset(set(PALETTES.keys()))

    for name, pal in PALETTES.items():
        assert wcag_contrast(pal.text_main, pal.stage_bg) >= 4.5, name
        assert wcag_contrast(pal.text_main, pal.card_bg) >= 4.5, name
        assert len(pal.chart_series) >= 5, name

        for i in range(5):
            assert wcag_contrast(pal.chart_series[i], pal.card_bg) >= 2.4, (name, i)
            for j in range(i + 1, 5):
                assert oklab_distance(pal.chart_series[i], pal.chart_series[j]) >= 0.12, (name, i, j)

        distinct6 = ensure_distinct_chart_series(pal.chart_series, pal.card_bg, count=6)
        assert len(distinct6) == 6
        for i in range(6):
            assert wcag_contrast(distinct6[i], pal.card_bg) >= 2.4, (name, i)
            for j in range(i + 1, 6):
                assert oklab_distance(distinct6[i], distinct6[j]) >= 0.12, (name, i, j)


def test_light_warm_palettes_and_cool_bank_resolution():
    for style in ("cobalt_light", "emerald_fresh", "warm_consumer"):
        pal = resolve_palette(style)
        assert pal.name == style
        assert pal.mode == "flagship_3d"
        assert pal.is_dark_stage is False
        assert pal.name in ALL_RECOLOR_PRESETS


def test_harmonious_text_color_avoids_clash_on_pastels():
    mint_ink = harmonious_text_color_on("A7F3D0")
    assert wcag_contrast(mint_ink, "A7F3D0") >= 4.5
    _, s_mint, v_mint = _hex_to_hsv(mint_ink)
    assert v_mint < 0.30 and s_mint < 0.70

    blush_ink = harmonious_text_color_on("FCE7F3")
    assert wcag_contrast(blush_ink, "FCE7F3") >= 4.5
    assert _hex_to_hsv(blush_ink)[2] < 0.30

    navy_ink = harmonious_text_color_on("0F172A")
    assert wcag_contrast(navy_ink, "0F172A") >= 4.5
    assert _hex_to_hsv(navy_ink)[2] > 0.85


# ---------------------------------------------------------------------------
# 2. Full-stack recolor anti-monochrome wash & chart series preservation
# ---------------------------------------------------------------------------


def test_transform_protects_neutral_cards_and_deep_stages():
    for preset_name in ("violet_cyber", "emerald_fresh", "cobalt_light", "warm_consumer"):
        preset = ALL_RECOLOR_PRESETS[preset_name]
        # Near-white paper surface stays clean light neutral paper
        paper_hex = transform_hex_color("F8FAFC", preset)
        _, ps, pv = _hex_to_hsv(paper_hex)
        assert pv >= 0.86, (preset_name, paper_hex, pv)
        assert ps <= 0.16, (preset_name, paper_hex, ps)

        # Very dark stage keeps saturation capped <= 0.36
        dark_hex = transform_hex_color("0B1320", preset)
        _, ds, _ = _hex_to_hsv(dark_hex)
        assert ds <= 0.36, (preset_name, dark_hex, ds)

        # Pixel array version respects identical neutral protection
        arr = np.array([[[248, 250, 252], [11, 19, 32]]], dtype=np.uint8)
        out_arr = transform_rgb_array(arr, preset)
        r_p, g_p, b_p = [int(v) for v in out_arr[0, 0]]
        _, arr_ps, arr_pv = colorsys.rgb_to_hsv(r_p / 255.0, g_p / 255.0, b_p / 255.0)
        assert arr_pv >= 0.86 and arr_ps <= 0.16


def test_secondary_hue_prevents_single_hue_collapse():
    preset = ALL_RECOLOR_PRESETS["cobalt_light"]
    primary_out = transform_hex_color("0EA5E9", preset)
    warm_out = transform_hex_color("F59E0B", preset)
    assert oklab_distance(primary_out, warm_out) >= 0.12


def _make_recolor_fixture_pptx() -> bytes:
    pal = resolve_palette("neon_blue")
    pkg = create_base_package(pal, 1)
    slide_path = "ppt/slides/slide1.xml"
    sld_root = pkg.xml(slide_path)
    sp_tree = sld_root.find("p:cSld/p:spTree", NS)
    assert sp_tree is not None

    # Dark stage backdrop + near-white neutral card + lightly tinted card
    sp_tree.append(
        make_shape_sp(10, "StageBg", 0.0, 0.0, 13.333, 7.5, solid_hex="09111E", border_hex=None)
    )
    sp_tree.append(
        make_shape_sp(11, "LightPaperCard", 0.6, 1.0, 4.4, 2.2, solid_hex="F9FAFB", border_hex="E2E8F0")
    )
    sp_tree.append(
        make_shape_sp(12, "SoftTintedCard", 0.6, 3.4, 4.4, 2.2, solid_hex="EDF2FF", border_hex="CBD5E1")
    )

    chart_spec = ChartSpec(
        title="Revenue Cohorts",
        chart_type="column_2d",
        categories=["Q1", "Q2", "Q3", "Q4"],
        series=[
            {"name": "Enterprise", "values": [120, 145, 168, 195]},
            {"name": "MidMarket", "values": [95, 108, 122, 140]},
            {"name": "SelfServe", "values": [62, 74, 88, 102]},
            {"name": "Partner", "values": [40, 48, 55, 67]},
        ],
    )
    slide_spec = SlideSpec(
        layout="chart",
        title="Revenue Cohorts",
        chart=chart_spec,
    )
    brief = OpenPPTBrief(
        topic="Recolor Fixture",
        title="Recolor Fixture",
        style="neon_blue",
        mode="flagship_3d",
        slides=[slide_spec],
    )

    sld_rels = pkg.xml("ppt/slides/_rels/slide1.xml.rels")
    ct_root = pkg.xml("[Content_Types].xml")
    new_parts: dict[str, bytes] = {}
    build_data_chart_slide(
        sp_tree,
        sld_rels,
        ct_root,
        new_parts,
        chart_counter=1,
        spec=slide_spec,
        brief=brief,
        palette=pal,
        viewport_in=(5.2, 1.0, 7.6, 5.2),
        start_id=40,
    )
    new_parts[slide_path] = xml_bytes(sld_root)
    new_parts["ppt/slides/_rels/slide1.xml.rels"] = xml_bytes(sld_rels)
    new_parts["[Content_Types].xml"] = xml_bytes(ct_root)
    return pkg.write(new_parts)


def test_recolor_pptx_preserves_card_neutrality_and_chart_series_distinctness(tmp_path: Path):
    src_bytes = _make_recolor_fixture_pptx()
    assert Package(src_bytes).validate() == []
    src_path = tmp_path / "fixture.pptx"
    src_path.write_bytes(src_bytes)

    for target_style in ("violet_cyber", "emerald_fresh"):
        out_path = tmp_path / f"recolored_{target_style}.pptx"
        stats = recolor_pptx_full_stack(src_path, out_path, to_style=target_style)
        assert stats["xml_parts_touched"] >= 2
        assert stats["xml_colors_shifted"] >= 1

        out_pkg = Package(out_path.read_bytes())
        assert out_pkg.validate() == []

        sld = out_pkg.xml("ppt/slides/slide1.xml")
        card_hexes: dict[str, str] = {}
        for sp in sld.findall(".//p:sp", NS):
            cnv = sp.find("p:nvSpPr/p:cNvPr", NS)
            if cnv is not None and cnv.get("name") in {"LightPaperCard", "SoftTintedCard"}:
                srgb = sp.find("p:spPr/a:solidFill/a:srgbClr", NS)
                if srgb is not None and srgb.get("val"):
                    card_hexes[cnv.get("name")] = srgb.get("val")
        assert len(card_hexes) == 2
        for cname, c_hex in card_hexes.items():
            _, cs, cv = _hex_to_hsv(c_hex)
            assert cv >= 0.85 and cs <= 0.22, (target_style, cname, c_hex, cs, cv)

        chart_xml = out_pkg.xml("ppt/charts/chart1.xml")
        ser_hexes: list[str] = []
        for ser in chart_xml.iter():
            if local(ser.tag) == "ser":
                sp_pr = next((c for c in ser if local(c.tag) == "spPr"), None)
                if sp_pr is None:
                    continue
                srgb = next((el.get("val") for el in sp_pr.iter() if local(el.tag) == "srgbClr" and el.get("val")), None)
                if srgb:
                    ser_hexes.append(srgb)

        assert len(ser_hexes) == 4
        for i in range(4):
            for j in range(i + 1, 4):
                assert oklab_distance(ser_hexes[i], ser_hexes[j]) >= 0.12, (target_style, ser_hexes)


# ---------------------------------------------------------------------------
# 3. Dual Chart Engine (9 3D + 6 Publication 2D)
# ---------------------------------------------------------------------------


def test_chart_type_aliases_and_peak_callout():
    assert len(CHART_TYPES_3D) == 9
    assert len(CHART_TYPES_2D) == 6
    assert len(CHART_TYPES_ALL) == 15

    alias_cases = {
        "line": "line_2d",
        "line_markers": "line_2d",
        "line_2d": "line_2d",
        "column_2d": "column_2d",
        "2d_column": "column_2d",
        "column_clustered": "column_2d",
        "bar_2d": "bar_2d",
        "bar_clustered": "bar_2d",
        "stacked_column_2d": "stacked_column_2d",
        "area_2d": "area_2d",
        "doughnut": "doughnut_2d",
        "doughnut_2d": "doughnut_2d",
        "pie_2d": "doughnut_2d",
        "column_3d": "column_3d",
        "cylinder_3d": "cylinder_3d",
    }
    for raw, expected in alias_cases.items():
        cs = ChartSpec(
            title="Test",
            chart_type=raw,
            categories=["A", "B", "C"],
            series=[{"name": "S1", "values": [10, 20, 15]}],
            peak_callout=True,
        )
        assert cs.chart_type == expected

    txt = resolve_peak_callout(True, ["Q1", "Q2", "Q3"], [{"name": "S1", "values": [12.0, 48.0, 30.0]}])
    assert "48" in txt

    txt_str = resolve_peak_callout("Peak Q3", ["Q1", "Q2", "Q3"], [{"name": "S1", "values": [12.0, 30.0, 48.0]}])
    assert txt_str == "Peak Q3"

    assert resolve_peak_callout(None, ["Q1"], [{"name": "S1", "values": [10.0]}]) == ""


def test_smart_auto_chart_resolution():
    multi_series = [{"name": "A", "values": [1, 2, 3]}, {"name": "B", "values": [2, 3, 4]}]
    trend_cats = ["2022", "2023", "2024"]
    cat_cats = ["Product", "Platform", "Cloud"]

    assert resolve_chart_type(
        ChartSpec(title="Sci", chart_type="auto", categories=trend_cats, series=multi_series),
        resolve_palette("academic_purple"),
    ) == "line_2d"
    assert resolve_chart_type(
        ChartSpec(title="SaaS", chart_type="auto", categories=cat_cats, series=multi_series),
        resolve_palette("cobalt_light"),
    ) == "column_2d"
    assert resolve_chart_type(
        ChartSpec(title="Dark3D", chart_type="auto", categories=cat_cats, series=[multi_series[0]]),
        resolve_palette("neon_blue"),
    ) == "cylinder_3d"


@pytest.mark.parametrize("chart_type", CHART_TYPES_ALL)
def test_all_15_chart_types_compile_valid_ooxml_and_xlsx(chart_type: str):
    pal = resolve_palette("cobalt_light" if chart_type in CHART_TYPES_2D else "neon_blue")
    series = (
        [{"name": "Series A", "values": [42.0, 58.0, 74.0, 66.0]}]
        if chart_type in {"pie_3d", "doughnut_2d"}
        else [
            {"name": "Model V2", "values": [42.0, 58.0, 74.0, 66.0]},
            {"name": "Baseline", "values": [31.0, 39.0, 46.0, 50.0]},
        ]
    )
    cs = ChartSpec(
        title=f"Chart {chart_type}",
        chart_type=chart_type,
        categories=["Q1", "Q2", "Q3", "Q4"],
        series=series,
        peak_callout=True,
        unit="%" if chart_type == "percent_stacked_column_3d" else "pts",
    )
    chart_xml_bytes, xlsx_bytes = build_standalone_chart_parts(cs, pal, "Microsoft YaHei", "rId1")
    assert len(xlsx_bytes) > 500
    root = ET.fromstring(chart_xml_bytes)
    tags = {local(el.tag) for el in root.iter()}

    if chart_type in CHART_TYPES_2D:
        assert "view3D" not in tags
        assert "floor" not in tags
        if chart_type == "line_2d":
            assert "lineChart" in tags
        elif chart_type == "area_2d":
            assert "areaChart" in tags
        elif chart_type == "doughnut_2d":
            assert "doughnutChart" in tags
            hole = next((el for el in root.iter() if local(el.tag) == "holeSize"), None)
            assert hole is not None and hole.get("val") == "58"
        else:
            assert "barChart" in tags
            if chart_type == "stacked_column_2d":
                overlap = next((el for el in root.iter() if local(el.tag) == "overlap"), None)
                assert overlap is not None and overlap.get("val") == "100"
    else:
        assert "view3D" in tags


def test_light_2d_deck_suppresses_cyber_pedestals_and_validates():
    brief = {
        "topic": "Clean SaaS Metrics",
        "title": "Clean SaaS Metrics",
        "style": "cobalt_light",
        "mode": "flagship_3d",
        "slides": [
            {
                "layout": "chart",
                "title": "ARR & NRR Trajectory",
                "chart": {
                    "title": "Quarterly Expansion",
                    "chart_type": "line_2d",
                    "categories": ["Q1", "Q2", "Q3", "Q4"],
                    "series": [
                        {"name": "ARR ($M)", "values": [18.4, 22.1, 27.6, 33.9]},
                        {"name": "Net Retention", "values": [14.2, 16.8, 19.5, 24.0]},
                    ],
                    "peak_callout": True,
                },
            }
        ],
    }
    pptx_bytes, manifest = build_deck(brief, use_templates=False)
    assert manifest["slide_count"] >= 1
    pkg = Package(pptx_bytes)
    assert pkg.validate() == []

    for path in pkg.slides():
        sld = pkg.xml(path)
        names = [el.get("name", "") for el in sld.iter() if local(el.tag) == "cNvPr"]
        assert not any(
            n in {"chart_flare", "chart_hud_header", "chart_pedestal_base", "chart_trend_line"}
            for n in names
        ), names


# ---------------------------------------------------------------------------
# 4. World-adaptive visual cards
# ---------------------------------------------------------------------------


def test_resolve_design_world_and_render_all_worlds():
    assert resolve_design_world("neon_blue", "flagship_3d") == "cyber_3d"
    assert resolve_design_world("cobalt_light", "flagship_3d") == "clean_saas"
    assert resolve_design_world("emerald_fresh", "flagship_3d") == "clean_saas"
    assert resolve_design_world("warm_consumer", "flagship_3d") == "warm_consumer"
    assert resolve_design_world("academic_purple", "scientific") == "academic_editorial"

    world_cases = [
        ("neon_blue", "flagship_3d", "cyber_3d"),
        ("cobalt_light", "flagship_3d", "clean_saas"),
        ("warm_consumer", "flagship_3d", "warm_consumer"),
        ("academic_purple", "scientific", "academic_editorial"),
    ]
    for style, mode, world in world_cases:
        dash_png = render_ui_dashboard(
            {
                "title": "Telemetry Board",
                "subtitle": "Adaptive world smoke check",
                "kpis": [
                    {"label": "Throughput", "value": "4.2k", "delta": "+18%"},
                    {"label": "Accuracy", "value": "99.1%", "delta": "+1.4pp"},
                ],
                "series": [24, 38, 49, 63],
                "labels": ["Q1", "Q2", "Q3", "Q4"],
            },
            style=style,
            mode=mode,
            size=(1600, 1000),
            design_world=world,
        )
        im = Image.open(io.BytesIO(dash_png)).convert("RGB")
        assert im.size == (1600, 1000) or (im.width >= 1600 and im.height >= 1000)
        corner_px = im.getpixel((12, 12))
        luma = 0.2126 * corner_px[0] + 0.7152 * corner_px[1] + 0.0722 * corner_px[2]
        if world == "cyber_3d":
            assert luma <= 70, (world, corner_px)
        else:
            assert luma >= 195, (world, corner_px)

        for fn, props in (
            (
                render_arch_blueprint,
                {
                    "title": "Runtime Architecture",
                    "layers": [
                        {"name": "Input", "items": ["Brief", "Guardrails"]},
                        {"name": "Core", "items": ["Palette", "Charts"]},
                    ],
                },
            ),
            (
                render_workflow_loop,
                {
                    "title": "Delivery Loop",
                    "stages": [
                        {"title": "Plan", "detail": "Parse IR"},
                        {"title": "Render", "detail": "Emit OOXML"},
                        {"title": "Check", "detail": "Validate"},
                    ],
                },
            ),
            (
                render_metric_spotlight,
                {
                    "title": "Headline Gain",
                    "value": "+42.5%",
                    "caption": "Verified on clean SaaS baseline",
                    "satellites": [
                        {"title": "Pass Rate", "value": "100%", "detail": "Automated checks"},
                        {"title": "Latency", "value": "12 ms", "detail": "Median runtime"},
                    ],
                },
            ),
        ):
            out_png = fn(props, style=style, mode=mode, size=(1600, 1000), design_world=world)
            assert out_png[:8] == b"\x89PNG\r\n\x1a\n"


# ---------------------------------------------------------------------------
# 5. Native 100% editable OOXML diagrams
# ---------------------------------------------------------------------------


@pytest.mark.parametrize("kind", NATIVE_DIAGRAM_TYPES)
def test_native_diagrams_editable_ooxml_unique_ids_and_no_middle_dots(kind: str):
    pal = resolve_palette("cobalt_light")
    pkg = create_base_package(pal, 1)
    slide_path = "ppt/slides/slide1.xml"
    sld_root = pkg.xml(slide_path)
    sp_tree = sld_root.find("p:cSld/p:spTree", NS)
    assert sp_tree is not None

    # Pre-seed existing shapes using id=5000 and id=5001 to verify collision avoidance
    sp_tree.append(make_shape_sp(5000, "Existing5000", 0.2, 0.2, 1.0, 0.4, solid_hex="FFFFFF"))
    sp_tree.append(make_shape_sp(5001, "Existing5001", 0.2, 0.8, 1.0, 0.4, solid_hex="FFFFFF"))

    spec = {
        "title": "Cloud\u00b7Native\u30fbVector",
        "subtitle": "Editable OOXML\u00b7Pipeline",
        "layers": [
            {"title": "Control\u00b7Plane", "items": ["Policy", "Router", "Metrics"]},
            {"title": "Data\u30fbPlane", "items": ["Vector\u00b7Shapes", "Connectors"]},
        ],
        "steps": [
            {"title": "Parse\u00b7IR", "desc": "Clean\u30fbschema", "kpi": "S1"},
            {"title": "Solve\u00b7Colors", "desc": "OKLab\u00b7gate", "kpi": "S2"},
            {"title": "Emit\u00b7XML", "desc": "Editable\u00b7runs", "kpi": "S3"},
        ],
        "cards": [
            {"label": "Contrast\u00b7Gate", "value": "100%", "delta": "+12pp"},
            {"label": "Shapes\u30fbEditable", "value": "Native", "delta": "0 PNG"},
            {"label": "Latency", "value": "14 ms", "delta": "-35%"},
        ],
        "left": {"title": "Legacy\u00b7Raster", "items": ["Static\u00b7PNG", "Blurry zoom"]},
        "right": {"title": "Native\u30fbOOXML", "items": ["Editable\u00b7text", "Crisp vector"]},
    }

    added = inject_native_diagram_into_slide(
        sld_root,
        kind,
        spec,
        box_pt=(48.0, 96.0, 864.0, 380.0),
        palette=pal,
        design_world="clean_saas",
        next_id_start=5000,
    )
    assert added >= 6

    all_ids: list[int] = []
    tags: set[str] = set()
    text_chunks: list[str] = []
    for el in sld_root.iter():
        tag = local(el.tag)
        tags.add(tag)
        if tag == "cNvPr" and el.get("id"):
            all_ids.append(int(el.get("id")))
        if tag == "t" and el.text:
            text_chunks.append(el.text)

    assert len(all_ids) == len(set(all_ids)), "Duplicate cNvPr/@id found!"
    assert "sp" in tags
    assert "pic" not in tags, "Native diagrams must not embed raster <p:pic> elements"
    assert "txBody" in tags and len(text_chunks) >= 3
    if kind in {"native_arch_layers", "native_process_flow", "native_versus_matrix"}:
        assert "cxnSp" in tags

    joined_text = "\n".join(text_chunks)
    assert "\u00b7" not in joined_text and "\u30fb" not in joined_text

    direct = build_native_diagram_xml(kind, spec, (48.0, 96.0, 864.0, 380.0), "warm_consumer", "warm_consumer")
    assert len(direct) == added

    updated_bytes = pkg.write({slide_path: xml_bytes(sld_root)})
    assert Package(updated_bytes).validate() == []

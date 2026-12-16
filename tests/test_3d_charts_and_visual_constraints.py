"""Tests for pure 3D native editable charts, donor 2D->3D upgrade, smart saliency crop, and AI visual gates."""
from __future__ import annotations

import json
from pathlib import Path
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image, ImageDraw

from openppt.engines.charts_tables import build_standalone_chart_parts
from openppt.engines.composer import build_deck
from openppt.ir import ChartSpec
from openppt.ooxml.package import C_NS, Package
from openppt.palettes import get_palette
from openppt.rewriter import extract_slot_contract, rewrite_deck_in_place
from openppt.visuals import (
    compile_visual_constraints,
    compute_dhash_64,
    hamming_distance_64,
    verify_visual_assets,
)
from openppt.visuals.visual_compositor import composite_replacement_image


def _make_distinct_scene_image(path: Path, seed: int, *, light_bg: bool = False) -> Path:
    rng = np.random.default_rng(seed)
    bg = 246 if light_bg else 10
    arr = np.full((520, 780, 3), bg, dtype=np.uint8)
    if not light_bg:
        arr[..., 1] = 20
        arr[..., 2] = 36
    im = Image.fromarray(arr)
    dr = ImageDraw.Draw(im)
    for k in range(18):
        x0 = int(rng.integers(40, 620))
        y0 = int(rng.integers(40, 400))
        w = int(rng.integers(40, 140))
        h = int(rng.integers(30, 120))
        col = tuple(int(c) for c in rng.integers(50 if light_bg else 80, 235, size=3))
        if (seed + k) % 2 == 0:
            dr.rectangle((x0, y0, x0 + w, y0 + h), fill=col, outline=(0, 212, 255), width=2)
        else:
            dr.ellipse((x0, y0, x0 + w, y0 + h), fill=col, outline=(245, 158, 11), width=2)
    path.parent.mkdir(parents=True, exist_ok=True)
    im.save(path, format="PNG")
    return path


def test_native_editable_3d_charts_ooxml_valid(tmp_path: Path) -> None:
    brief = {
        "topic": "OpenPPT Native 3D & Radar Chart Suite",
        "mode": "flagship_3d",
        "palette": "neon_blue",
        "chapters": ["Cylinders", "Explosion", "Area", "Radar"],
        "slides": [
            {"archetype": "cover", "title": "Native 3D Chart Suite"},
            {
                "archetype": "data_chart",
                "title": "3D Crystal Cylinders",
                "chart": {
                    "chart_type": "cylinder_3d",
                    "title": "Throughput Growth",
                    "unit": "Tbps",
                    "peak_callout": "+310% 峰值跃升",
                    "categories": ["2023", "2024", "2025", "2026E"],
                    "series": [{"name": "Bandwidth", "values": [1.6, 2.8, 4.2, 6.6]}],
                },
            },
            {
                "archetype": "data_chart",
                "title": "3D Box Columns",
                "chart": {
                    "chart_type": "column_3d",
                    "categories": ["Q1", "Q2", "Q3", "Q4"],
                    "series": [
                        {"name": "Revenue", "values": [120, 210, 340, 490]},
                        {"name": "Profit", "values": [35, 78, 130, 205]},
                    ],
                },
            },
            {
                "archetype": "data_chart",
                "title": "3D Cones",
                "chart": {
                    "chart_type": "cone_3d",
                    "categories": ["A", "B", "C"],
                    "series": [{"name": "Efficiency", "values": [55, 78, 96]}],
                },
            },
            {
                "archetype": "data_chart",
                "title": "Exploding 3D Pie",
                "chart": {
                    "chart_type": "pie_3d",
                    "categories": ["Petrochemical", "Grid", "Tunnel", "Nuclear"],
                    "series": [{"name": "Share", "values": [42, 26, 18, 14]}],
                },
            },
            {
                "archetype": "data_chart",
                "title": "3D Stacked Area Waves",
                "chart": {
                    "chart_type": "area_3d",
                    "categories": ["2024", "2025", "2026", "2027"],
                    "series": [
                        {"name": "Hardware", "values": [18, 36, 62, 95]},
                        {"name": "SaaS", "values": [6, 15, 29, 52]},
                    ],
                },
            },
            {
                "archetype": "data_chart",
                "title": "4-Stage Pyramid 3D",
                "chart": {
                    "chart_type": "pyramid_3d",
                    "categories": ["Phase 1", "Phase 2", "Phase 3", "Phase 4"],
                    "series": [
                        {"name": "Throughput", "values": [42, 88, 165, 290]},
                    ],
                },
            },
        ],
    }

    out_p = tmp_path / "native_3d_suite.pptx"
    pptx_bytes, report = build_deck(brief, out_path=out_p, use_templates=False)
    assert Package(pptx_bytes).validate() == []
    assert report["audit"]["hard_issues"] == 0, report["audit"]

    with zipfile.ZipFile(out_p, "r") as zf:
        chart_xmls = {
            n: ET.fromstring(zf.read(n))
            for n in sorted(zf.namelist())
            if n.startswith("ppt/charts/chart") and n.endswith(".xml")
        }
        xlsx_parts = [n for n in zf.namelist() if n.endswith(".xlsx")]
        assert len(chart_xmls) == 6
        assert len(xlsx_parts) == 6

        blobs = [ET.tostring(r, encoding="unicode") for r in chart_xmls.values()]
        bar3d_roots = [r for r in chart_xmls.values() if r.find(f".//{{{C_NS}}}bar3DChart") is not None]
        assert len(bar3d_roots) == 4
        shapes_found = set()
        for br in bar3d_roots:
            b3 = br.find(f".//{{{C_NS}}}bar3DChart")
            assert b3 is not None
            assert b3.find(f"{{{C_NS}}}overlap") is None
            assert br.find(f".//{{{C_NS}}}view3D") is not None
            sh = b3.find(f"{{{C_NS}}}shape")
            if sh is not None:
                shapes_found.add(sh.get("val"))
        assert shapes_found == {"cylinder", "box", "cone", "pyramid"}

        pie_roots = [r for r in chart_xmls.values() if r.find(f".//{{{C_NS}}}pie3DChart") is not None]
        assert len(pie_roots) == 1
        assert pie_roots[0].find(f".//{{{C_NS}}}explosion") is not None
        assert pie_roots[0].find(f".//{{{C_NS}}}firstSliceAng") is None
        assert pie_roots[0].find(f".//{{{C_NS}}}holeSize") is None

        assert any(r.find(f".//{{{C_NS}}}area3DChart") is not None for r in chart_xmls.values())
        # Verify zero flat 2D charts and upgraded 3D OOXML camera, opaque materials & HUD overlays
        assert not any(f"<{tag}" in b for b in blobs for tag in ("radarChart", "barChart", "lineChart", "areaChart", "pieChart", "doughnutChart"))
        assert all('val="102"' in b for b in blobs)
        assert all("<a:sp3d" in b for b in blobs)
        assert all("\u00b7" not in b and "\u30fb" not in b for b in blobs)

        # Verify calibrated view3D oblique yaw & opaque materials per 3D geometry
        for fname, root_el in chart_xmls.items():
            v3 = root_el.find(f".//{{{C_NS}}}view3D")
            assert v3 is not None, fname
            v3_vals = {el.tag.split("}")[-1]: el.get("val") for el in v3}
            if root_el.find(f".//{{{C_NS}}}area3DChart") is not None:
                assert v3_vals.get("rotY") == "20" and v3_vals.get("rotX") == "15" and v3_vals.get("rAngAx") == "1"
                alphas = [int(el.get("val")) for el in root_el.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/main}gs/{http://schemas.openxmlformats.org/drawingml/2006/main}srgbClr/{http://schemas.openxmlformats.org/drawingml/2006/main}alpha")]
                assert alphas and min(alphas) >= 88000, alphas
                assert "translucentPowder" not in ET.tostring(root_el, encoding="unicode")
            elif (sh_el := root_el.find(f".//{{{C_NS}}}bar3DChart/{{{C_NS}}}shape")) is not None:
                sh_val = sh_el.get("val")
                if sh_val in ("box", "pyramid"):
                    assert 18 <= int(v3_vals["rotY"]) <= 22 and 14 <= int(v3_vals["rotX"]) <= 16
                    assert v3_vals.get("rAngAx") == "1"
                elif sh_val in ("cylinder", "cone"):
                    assert v3_vals.get("rotY") == "0" and v3_vals.get("rAngAx") == "1"
                if sh_val in ("cone", "pyramid"):
                    assert "translucentPowder" not in ET.tostring(root_el, encoding="unicode")

        s2_xml = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert "chart_pedestal" in s2_xml
        assert "chart_hud_header" in s2_xml
        assert "chart_trend_arrow" in s2_xml
        assert "+310%" in s2_xml
        assert "\u00b7" not in s2_xml and "\u30fb" not in s2_xml


def test_inplace_template_chart_upgrade_2d_to_3d(tmp_path: Path) -> None:
    src_pptx = tmp_path / "base_2d.pptx"
    brief = {
        "topic": "In-place 2D to 3D Upgrade Test",
        "mode": "flagship_3d",
        "palette": "neon_blue",
        "slides": [
            {"archetype": "cover", "title": "Base 2D Chart Deck"},
            {
                "archetype": "data_chart",
                "title": "Flat 2D Chart",
                "chart": {
                    "chart_type": "column_3d",
                    "categories": ["A", "B", "C"],
                    "series": [{"name": "Old", "values": [10, 20, 30]}],
                },
            },
        ],
    }
    build_deck(brief, out_path=src_pptx, use_templates=False)

    # Also test chart upgrade when template slide initially has xlsx_part=None
    stripped_pptx = tmp_path / "base_no_xlsx.pptx"
    with zipfile.ZipFile(src_pptx, "r") as zin, zipfile.ZipFile(stripped_pptx, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            if item.filename.endswith(".xlsx"):
                continue
            data = zin.read(item.filename)
            if item.filename == "ppt/charts/_rels/chart1.xml.rels":
                data = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
            zout.writestr(item, data)

    contract = extract_slot_contract(stripped_pptx)
    assert contract["slides"][1]["charts"][0]["xlsx_part"] is None

    rw_out = tmp_path / "upgraded_3d.pptx"
    spec = {
        "mode": "flagship_3d",
        "style": "neon_blue",
        "contract": contract,
        "slides": {
            "1": {"slots": {}, "hide_pics": [1]},
            "2": {
                "slots": {},
                "charts": {
                    "0": {
                        "chart_type": "cylinder_3d",
                        "categories": ["2024", "2025", "2026E"],
                        "series": [{"name": "Growth", "values": [120, 260, 480]}],
                    }
                },
            }
        },
    }
    res = rewrite_deck_in_place(stripped_pptx, spec, rw_out)
    assert res["charts_updated"] == 1
    assert res["audit"]["hard_issues"] == 0, res["audit"]
    assert Package(rw_out.read_bytes()).validate() == []

    with zipfile.ZipFile(rw_out, "r") as zout:
        c_xml = zout.read("ppt/charts/chart1.xml").decode("utf-8")
        assert "<c:bar3DChart" in c_xml
        assert 'val="cylinder"' in c_xml
        assert any(n.endswith(".xlsx") for n in zout.namelist())

    # Smoke test standalone pyramid_3d, percent_stacked_column_3d, and include_internal_title=False directly
    ch_b, xl_b = build_standalone_chart_parts(
        ChartSpec(chart_type="pyramid_3d", categories=["A", "B", "C", "D"], series=[{"name": "Ours", "values": [40, 68, 85, 96]}]),
        get_palette("neon_blue", mode="flagship_3d"),
        "HarmonyOS Sans SC Medium",
        include_internal_title=False,
    )
    assert b"<c:bar3DChart>" in ch_b and b'val="pyramid"' in ch_b and b"<c:title>" not in ch_b and b'<c:autoTitleDeleted val="1"/>' in ch_b and len(xl_b) > 100
    ch_pct, _ = build_standalone_chart_parts(
        ChartSpec(
            chart_type="percent_stacked_column_3d",
            categories=["Q1", "Q2"],
            series=[{"name": "Core", "values": [60, 45]}, {"name": "Add", "values": [40, 55]}],
        ),
        get_palette("neon_blue", mode="flagship_3d"),
        "HarmonyOS Sans SC Medium",
    )
    assert b'val="percentStacked"' in ch_pct and b'formatCode="0%"' in ch_pct


def test_visual_constraints_saliency_crop_and_audit_gates(tmp_path: Path) -> None:
    contract = {
        "resolved_style": "neon_blue",
        "slide_size_pt": [960.0, 540.0],
        "slide_scenes": [{"slide": 5, "target_scene": "tech_architecture"}],
        "slides": [
            {
                "slide": 5,
                "slots": [{"box_pt": [40.0, 40.0, 200.0, 40.0], "text": "System Architecture"}],
                "replaceable_pics": [
                    {"pic_idx": i, "role": "content_photo", "has_svg_blip": False, "box_pt": [60.0 + i * 210.0, 140.0, 180.0, 140.0]}
                    for i in range(4)
                ],
            }
        ],
    }
    prompts = compile_visual_constraints(contract, topic="Industrial Dual-Arm Robot", mode="flagship_3d", style="neon_blue")
    assert len(prompts) == 4
    archetypes = [p["shot_archetype"] for p in prompts]
    assert len(set(archetypes)) == 4
    assert archetypes == [
        "exploded_isometric_cad",
        "fpv_sensor_fusion_hud",
        "macro_actuator_interaction",
        "isometric_digital_twin_swarm",
    ]
    expected_bg = f"#{get_palette('neon_blue', mode='flagship_3d').stage_bg.upper()}"
    for p in prompts:
        assert p["palette_lock"]["backdrop_hex"].upper() == expected_bg
        assert "no white border frame" in p["negative_rules"]

    # Smart saliency crop must preserve bright high-detail cluster placed near right edge (x~680)
    wide_im = Image.new("RGB", (800, 400), (12, 18, 28))
    dr = ImageDraw.Draw(wide_im)
    for k in range(8):
        dr.rectangle((630 + (k % 3) * 40, 80 + (k % 2) * 120, 665 + (k % 3) * 40, 145 + (k % 2) * 120), fill=(0, 220, 255), outline=(255, 210, 60), width=4)
    cropped_blob, ext = composite_replacement_image(
        wide_im,
        (60.0, 120.0, 150.0, 300.0),
        blend_mode="raw",
        is_dark_stage=False,
        fit_mode="cover",
    )
    assert ext == "jpg"
    from io import BytesIO
    cropped_im = Image.open(BytesIO(cropped_blob))
    # Rightmost high-detail cyan cluster stays visible (non-uniform pixels in cropped output)
    assert float(np.asarray(cropped_im.convert("L"), dtype=np.float32).std()) > 22.0

    # Visual audit gate catches lazy duplicate reuse + white-background clash
    img1 = _make_distinct_scene_image(tmp_path / "u1.png", seed=101, light_bg=False)
    img2 = _make_distinct_scene_image(tmp_path / "u2.png", seed=202, light_bg=False)
    white_bg_img = _make_distinct_scene_image(tmp_path / "white_card.png", seed=303, light_bg=True)
    assert hamming_distance_64(compute_dhash_64(Image.open(img1)), compute_dhash_64(Image.open(img1))) == 0

    bad_spec = {
        "slides": {
            "5": {
                "pics": {
                    "0": {"src": str(img1)},
                    "1": {"src": str(img1)},  # lazy copy-paste duplicate
                    "2": {"src": str(white_bg_img)},  # white sticker clash on flagship_3d
                }
            }
        }
    }
    bad_audit = verify_visual_assets(bad_spec, contract, mode="flagship_3d")
    err_types = {e["type"] for e in bad_audit["errors"]}
    assert "duplicate_lazy_reuse" in err_types
    assert "polarity_white_bg_clash" in err_types
    assert bad_audit["visual_issues"] >= 2

    omitted_audit = verify_visual_assets(
        {
            "slides": {
                "5": {
                    "pics": {
                        "0": {"src": str(img1)},
                        "1": {"src": str(img2)},
                    }
                }
            }
        },
        contract,
        mode="flagship_3d",
    )
    assert omitted_audit["omitted_slots_count"] == 2
    assert {e["type"] for e in omitted_audit["errors"]} == {"omitted_content_photo"}

    clean_spec = {
        "slides": {
            "5": {
                "hide_pics": [2, 3],
                "pics": {
                    "0": {"src": str(img1)},
                    "1": {"src": str(img2)},
                },
            }
        }
    }
    ok_audit = verify_visual_assets(clean_spec, contract, mode="flagship_3d")
    assert ok_audit["visual_issues"] == 0, ok_audit
    assert ok_audit["replaced_slots_count"] == 2
    assert ok_audit["hidden_slots_count"] == 2
    assert ok_audit["omitted_slots_count"] == 0


def test_update_chart_in_place_upgrades_legacy_2d_donor_when_chart_type_omitted() -> None:
    """Raw 2D donor XMLs deterministically upgrade to pure 3D even when chart_type is omitted/auto/legacy."""
    from openppt.rewriter.faithful_rewriter import update_chart_in_place

    cases = [
        ("pieChart", "", None, False, b"<c:pie3DChart>"),
        ("doughnutChart", "", "doughnut", True, b"<c:pie3DChart>"),
        ("barChart", '<c:barDir val="bar"/><c:grouping val="clustered"/>', "", False, b'<c:barDir val="bar"/>'),
        ("barChart", '<c:barDir val="col"/><c:grouping val="percentStacked"/>', "auto", True, b'<c:grouping val="percentStacked"/>'),
        ("barChart", '<c:barDir val="col"/><c:grouping val="stacked"/>', "stacked_column", True, b'<c:grouping val="stacked"/>'),
        ("areaChart", '<c:grouping val="stacked"/>', None, True, b"<c:area3DChart>"),
        ("lineChart", "", "line", True, b'<c:shape val="cylinder"/>'),
        ("barChart", '<c:barDir val="col"/><c:grouping val="clustered"/>', None, False, b'<c:shape val="box"/>'),
    ]
    fp = {"body_bold_ea": "HarmonyOS Sans SC Medium"}
    for tag, inner, spec_ct, is_dark, expected_bytes in cases:
        donor_xml = (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">'
            f'<c:chart><c:plotArea><c:{tag}>{inner}</c:{tag}></c:plotArea></c:chart></c:chartSpace>'
        ).encode("utf-8")
        zmap: dict[str, bytes] = {"ppt/charts/chart1.xml": donor_xml}
        spec: dict[str, object] = {
            "categories": ["Q1", "Q2", "Q3"],
            "series": [{"name": "Metric", "values": [20, 45, 70]}],
        }
        if spec_ct is not None:
            spec["chart_type"] = spec_ct
        ok = update_chart_in_place(zmap, "ppt/charts/chart1.xml", None, spec, fp, is_dark_stage=is_dark)
        assert ok is True
        out_xml = zmap["ppt/charts/chart1.xml"]
        assert expected_bytes in out_xml
        for flat in (b"<c:pieChart", b"<c:doughnutChart", b"<c:barChart", b"<c:areaChart", b"<c:lineChart", b"<c:radarChart"):
            assert flat not in out_xml


def test_data_anchored_trend_arrow_and_pedestal_aesthetics(tmp_path: Path) -> None:
    """Data-anchored 3D trend arrow spans actual bar growth range and pedestals render opaque multi-layer RGBA."""
    import io
    from openppt.ooxml.package import A_NS
    from openppt.visuals.domain_artists import render_3d_trend_arrow_rgba, render_holo_stage_pedestal_rgba

    pal = get_palette("neon_blue", mode="flagship_3d")
    arr_png = render_3d_trend_arrow_rgba(
        pal,
        size=(960, 440),
        start_norm=(0.08, 0.85),
        end_norm=(0.90, 0.16),
        c1_norm=(0.36, 0.78),
        c2_norm=(0.68, 0.46),
    )
    arr_im = Image.open(io.BytesIO(arr_png)).convert("RGBA")
    assert arr_im.size == (960, 440)
    assert int(np.asarray(arr_im)[..., 3].max()) == 255

    for kind, expected_size in (("platform", (1400, 260)), ("disc", (1200, 300))):
        ped_im = Image.open(io.BytesIO(render_holo_stage_pedestal_rgba(pal, kind=kind, size=expected_size))).convert("RGBA")
        assert ped_im.size == expected_size
        ped_alpha = np.asarray(ped_im)[..., 3]
        assert int(ped_alpha[expected_size[1] // 2, expected_size[0] // 2]) >= 180

    brief = {
        "topic": "Data-Anchored Trend Arrow Span Test",
        "mode": "flagship_3d",
        "palette": "neon_blue",
        "slides": [
            {"archetype": "cover", "title": "Cover"},
            {
                "archetype": "data_chart",
                "title": "Exponential Zero-to-Peak",
                "chart": {
                    "chart_type": "cylinder_3d",
                    "title": "商业化订阅收入跃升",
                    "unit": "万元",
                    "categories": ["2024", "2025", "2026", "2027E"],
                    "series": [{"name": "收入", "values": [0, 320, 860, 1580]}],
                },
            },
        ],
    }
    raw, rep = build_deck(brief, out_path=tmp_path / "anchored_arrow.pptx", use_templates=False)
    assert rep["audit"]["hard_issues"] == 0
    with zipfile.ZipFile(io.BytesIO(raw), "r") as zf:
        s2 = ET.fromstring(zf.read("ppt/slides/slide2.xml"))
        arrow_h = 0.0
        arrow_y = 0.0
        for cnv in s2.iter():
            if cnv.tag.endswith("cNvPr") and cnv.get("name") == "chart_trend_arrow":
                xf = cnv.getparent().getparent().find(f".//{{{A_NS}}}xfrm")
                assert xf is not None
                arrow_y = int(xf.find(f"{{{A_NS}}}off").get("y")) / 914400.0
                arrow_h = int(xf.find(f"{{{A_NS}}}ext").get("cy")) / 914400.0
        # Data-anchored arc spans from low start bar up to peak summit rather than a narrow sky-only band
        assert arrow_h >= 2.5, f"expected full-span trend arrow >= 2.5 in, got {arrow_h:.2f} in"
        assert arrow_y >= 1.8 and arrow_y + arrow_h <= 6.2

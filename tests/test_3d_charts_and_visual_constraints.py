"""Tests for native editable 3D/radar charts, smart saliency crop, and AI visual constraint gates."""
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


def test_native_editable_3d_and_radar_charts_ooxml_valid(tmp_path: Path) -> None:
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
                "title": "6D SOTA Radar",
                "chart": {
                    "chart_type": "radar",
                    "categories": ["Precision", "Latency", "Safety", "Payload", "Endurance", "Cost"],
                    "series": [
                        {"name": "Legacy", "values": [60, 52, 68, 58, 62, 48]},
                        {"name": "Ours", "values": [95, 92, 98, 90, 88, 94]},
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
        assert len(bar3d_roots) == 3
        shapes_found = set()
        for br in bar3d_roots:
            b3 = br.find(f".//{{{C_NS}}}bar3DChart")
            assert b3 is not None
            assert b3.find(f"{{{C_NS}}}overlap") is None
            assert br.find(f".//{{{C_NS}}}view3D") is not None
            sh = b3.find(f"{{{C_NS}}}shape")
            if sh is not None:
                shapes_found.add(sh.get("val"))
        assert shapes_found == {"cylinder", "box", "cone"}

        pie_roots = [r for r in chart_xmls.values() if r.find(f".//{{{C_NS}}}pie3DChart") is not None]
        assert len(pie_roots) == 1
        assert pie_roots[0].find(f".//{{{C_NS}}}explosion") is not None
        assert pie_roots[0].find(f".//{{{C_NS}}}firstSliceAng") is None
        assert pie_roots[0].find(f".//{{{C_NS}}}holeSize") is None

        assert any(r.find(f".//{{{C_NS}}}area3DChart") is not None for r in chart_xmls.values())
        radar_roots = [r for r in chart_xmls.values() if r.find(f".//{{{C_NS}}}radarChart") is not None]
        assert len(radar_roots) == 1
        rs = radar_roots[0].find(f".//{{{C_NS}}}radarStyle")
        assert rs is not None and rs.get("val") in ("filled", "marker")
        assert any("chart_pedestal" in zf.read("ppt/slides/slide2.xml").decode("utf-8") for _ in [1])
        assert "+310%" in zf.read("ppt/slides/slide2.xml").decode("utf-8")


def test_inplace_template_chart_upgrade_2d_to_3d_and_radar(tmp_path: Path) -> None:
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
                    "chart_type": "column",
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

    # Smoke test standalone radar helper directly
    ch_b, xl_b = build_standalone_chart_parts(
        ChartSpec(chart_type="radar", categories=["A", "B", "C", "D"], series=[{"name": "Ours", "values": [90, 88, 95, 92]}]),
        get_palette("neon_blue", mode="flagship_3d"),
        "HarmonyOS Sans SC Medium",
    )
    assert b"<c:radarChart>" in ch_b and len(xl_b) > 100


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
    # A 4:1 aspect mismatch (2:1 photo into a 1:2 frame) is contained since v0.6.0, never cover-cropped: the whole
    # image is kept on a transparent canvas (PNG).
    contained_blob, contained_ext = composite_replacement_image(
        wide_im,
        (60.0, 120.0, 150.0, 300.0),
        blend_mode="raw",
        is_dark_stage=False,
        fit_mode="cover",
    )
    assert contained_ext == "png" and contained_blob
    # Below a 2x mismatch cover still crops, and the saliency crop keeps the right-edge cluster.
    cropped_blob, ext = composite_replacement_image(
        wide_im,
        (60.0, 120.0, 210.0, 200.0),  # 1.05:1 frame: a centred crop (x 190..610) would miss the x>=630 cluster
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

    kept_audit = verify_visual_assets(
        {"slides": {"5": {"pics": {"0": {"src": str(img1)}, "1": {"src": str(img2)}}, "keep_pics": [2, "3"]}}},
        contract,
        mode="flagship_3d",
    )
    assert kept_audit["omitted_slots_count"] == 0 and len(kept_audit["kept_slots"]) == 2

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

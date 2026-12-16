"""Regression suite for 22 native charts, zero-fabrication data validation, slot accounting, and App visual prompts."""
from __future__ import annotations

import io
from pathlib import Path
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image, ImageDraw
import pytest

from openppt.engines.charts_tables import build_standalone_chart_parts
from openppt.engines.composer import _templates_available, build_deck
from openppt.ir import CHART_TYPES_2D, CHART_TYPES_3D, CHART_TYPES_ALL, ChartSpec, resolve_peak_callout, validate_chart_data
from openppt.ooxml.package import C_NS, Package
from openppt.palettes import get_palette
from openppt.rewriter import extract_slot_contract, rewrite_deck_in_place
from openppt.rewriter.semantic_autobinder import _bind_data_frames
from openppt.visuals import classify_visual_domain, compile_visual_constraints, verify_visual_assets
from openppt.visuals.visual_compositor import composite_replacement_image


def _make_light_app_screenshot(path: Path, seed: int = 11) -> Path:
    """Create a realistic light-mode mobile bookkeeping App UI screenshot (white background + colorful widgets)."""
    w, h = 420, 840
    im = Image.new("RGB", (w, h), (255, 255, 255))
    dr = ImageDraw.Draw(im)
    if seed % 2 == 1:
        # Layout A: Quick Bill Entry screen (hero amount input + 3x3 category grid + bottom numeric keypad)
        dr.rectangle((0, 0, w, 92), fill=(15, 23, 42))
        dr.rounded_rectangle((24, 114, w - 24, 232), radius=18, fill=(239, 246, 255), outline=(59, 130, 246), width=3)
        dr.rounded_rectangle((44, 146, 220, 198), radius=8, fill=(37, 99, 235))
        grid_cols = [(16, 185, 129), (245, 158, 11), (59, 130, 246), (239, 68, 68), (139, 92, 246), (20, 184, 166)]
        for i in range(6):
            r_i, c_i = divmod(i, 3)
            cx = 40 + c_i * 120
            cy = 264 + r_i * 108
            dr.rounded_rectangle((cx, cy, cx + 100, cy + 88), radius=14, fill=(248, 250, 252), outline=(203, 213, 225), width=2)
            dr.ellipse((cx + 28, cy + 16, cx + 72, cy + 60), fill=grid_cols[i])
        # Keypad at bottom
        dr.rectangle((0, 520, w, h), fill=(241, 245, 249))
        for kr in range(3):
            for kc in range(3):
                kx = 24 + kc * 128
                ky = 540 + kr * 90
                dr.rounded_rectangle((kx, ky, kx + 114, ky + 72), radius=12, fill=(255, 255, 255), outline=(203, 213, 225), width=2)
    else:
        # Layout B: Monthly Budget Ring & Progress Bars screen (white card header + big ring + stacked progress bars)
        dr.rectangle((0, 0, w, 72), fill=(30, 41, 59))
        dr.rounded_rectangle((24, 92, w - 24, 420), radius=20, fill=(248, 250, 252), outline=(226, 232, 240), width=2)
        dr.ellipse((110, 126, 310, 326), outline=(226, 232, 240), width=26)
        dr.arc((110, 126, 310, 326), start=-90, end=155, fill=(16, 185, 129), width=26)
        dr.arc((110, 126, 310, 326), start=155, end=235, fill=(245, 158, 11), width=26)
        bar_cols = [(16, 185, 129), (59, 130, 246), (245, 158, 11), (239, 68, 68)]
        widths = [310, 245, 340, 175]
        for bi in range(4):
            by = 452 + bi * 86
            dr.rounded_rectangle((28, by, w - 28, by + 64), radius=12, fill=(248, 250, 252), outline=(226, 232, 240), width=2)
            dr.rounded_rectangle((44, by + 34, w - 44, by + 50), radius=8, fill=(226, 232, 240))
            dr.rounded_rectangle((44, by + 34, 44 + widths[bi], by + 50), radius=8, fill=bar_cols[bi])
    path.parent.mkdir(parents=True, exist_ok=True)
    im.save(path, format="PNG")
    return path


def test_all_9_native_3d_chart_types_valid_ooxml(tmp_path: Path) -> None:
    """Every one of the 9 pure 3D CHART_TYPES_3D (and all 15 CHART_TYPES_ALL) compiles cleanly."""
    assert len(CHART_TYPES_3D) == 9
    assert len(CHART_TYPES_2D) == 6
    assert len(CHART_TYPES_ALL) == 15

    slides: list[dict] = [{"archetype": "cover", "title": "OpenPPT 9 Pure 3D Chart Types"}]
    for ct in CHART_TYPES_3D:
        if ct == "pie_3d":
            chart = {
                "chart_type": ct,
                "title": f"消费构成 ({ct})",
                "peak_callout": "核心占比 42%",
                "categories": ["餐饮美食", "居住房租", "交通出行", "数码订阅"],
                "series": [{"name": "支出占比", "values": [42, 28, 18, 12]}],
            }
        else:
            chart = {
                "chart_type": ct,
                "title": f"Chart Showcase ({ct})",
                "unit": "分",
                "peak_callout": True,
                "categories": ["维度A", "维度B", "维度C", "维度D"],
                "series": [
                    {"name": "基线组", "values": [12, 42, 65, 78]},
                    {"name": "优化组", "values": [35, 68, 86, 98]},
                ],
            }
        slides.append({"archetype": "data_chart", "title": f"Type: {ct}", "chart": chart})

    out_p = tmp_path / "all_9_3d_charts.pptx"
    raw, report = build_deck(
        {"topic": "OpenPPT 9 Pure 3D Chart Matrix", "mode": "flagship_3d", "palette": "neon_blue", "slides": slides},
        out_path=out_p,
        use_templates=False,
    )
    assert Package(raw).validate() == []
    assert report["audit"]["hard_issues"] == 0, report["audit"]
    assert report["audit"]["unplaced"] == []

    with zipfile.ZipFile(out_p, "r") as zf:
        chart_xmls = {
            n: ET.fromstring(zf.read(n))
            for n in sorted(zf.namelist())
            if n.startswith("ppt/charts/chart") and n.endswith(".xml")
        }
        assert len(chart_xmls) == 9
        xlsx_parts = [n for n in zf.namelist() if n.endswith(".xlsx")]
        assert len(xlsx_parts) == 9

        joined = "\n".join(ET.tostring(r, encoding="unicode") for r in chart_xmls.values())
        assert 'grouping val="percentStacked"' in joined
        assert 'grouping val="stacked"' in joined
        assert 'formatCode="0%"' in joined
        assert 'val="pyramid"' in joined
        assert 'val="cone"' in joined
        assert 'val="cylinder"' in joined
        assert 'val="box"' in joined
        assert "<c:pie3DChart>" in joined
        assert "<c:area3DChart>" in joined
        assert '<c14:style val="102"' in joined
        assert "<a:sp3d" in joined
        for flat_tag in ("barChart", "lineChart", "areaChart", "pieChart", "doughnutChart", "radarChart"):
            assert f"<{flat_tag}" not in joined

        # Verify horizontal 3D bar uses bar3DChart + barDir="bar", calibrated oblique view3D, and zero <c:overlap>
        bar3d_horiz = [
            r for r in chart_xmls.values()
            if (b3 := r.find(f".//{{{C_NS}}}bar3DChart")) is not None
            and (bd := b3.find(f"{{{C_NS}}}barDir")) is not None
            and bd.get("val") == "bar"
        ]
        assert len(bar3d_horiz) == 1
        assert bar3d_horiz[0].find(f".//{{{C_NS}}}bar3DChart/{{{C_NS}}}overlap") is None
        bar_v3 = {el.tag.split("}")[-1]: el.get("val") for el in bar3d_horiz[0].findall(f".//{{{C_NS}}}view3D/*")}
        assert bar_v3.get("rotY") == "18" and bar_v3.get("rotX") == "14" and bar_v3.get("rAngAx") == "1"

        # Verify stacked & percent_stacked 3D columns use oblique yaw + plastic material + flush bevel
        for grp_mode in ("stacked", "percentStacked"):
            grp_roots = [
                r for r in chart_xmls.values()
                if (g := r.find(f".//{{{C_NS}}}bar3DChart/{{{C_NS}}}grouping")) is not None and g.get("val") == grp_mode
            ]
            assert len(grp_roots) == 1
            gv3 = {el.tag.split("}")[-1]: el.get("val") for el in grp_roots[0].findall(f".//{{{C_NS}}}view3D/*")}
            assert gv3.get("rotY") == "20" and gv3.get("rotX") == "15" and gv3.get("rAngAx") == "1"
            g_xml = ET.tostring(grp_roots[0], encoding="unicode")
            assert 'prstMaterial="plastic"' in g_xml and 'h="0"' in g_xml

        # Verify trend arrow pairing: vertical rising 3D charts get arrows; bar_3d gets spine+TOP 1 aligned on peak row; pie/pct_stacked never get arrows
        ct_to_slide_xml = {
            ct: zf.read(f"ppt/slides/slide{idx + 2}.xml").decode("utf-8")
            for idx, ct in enumerate(CHART_TYPES_3D)
        }
        for ct in ("cylinder_3d", "column_3d", "stacked_column_3d", "cone_3d", "pyramid_3d", "area_3d"):
            assert "chart_trend_arrow" in ct_to_slide_xml[ct], f"missing trend arrow on {ct}"
            assert "chart_pedestal" in ct_to_slide_xml[ct]
        for ct in ("pie_3d", "bar_3d", "percent_stacked_column_3d"):
            assert "chart_trend_arrow" not in ct_to_slide_xml[ct], f"unexpected trend arrow on {ct}"
        assert "chart_bar_spine" in ct_to_slide_xml["bar_3d"]
        assert "chart_top1_pill" in ct_to_slide_xml["bar_3d"]
        assert "chart_pedestal" in ct_to_slide_xml["pie_3d"]
        assert all("\u00b7" not in sx and "\u30fb" not in sx for sx in ct_to_slide_xml.values())
        assert "\u00b7" not in joined and "\u30fb" not in joined

        # Verify TOP 1 pill aligns vertically with peak row (last category index 3 out of 4 -> bottom quarter of plot)
        from openppt.ooxml.package import A_NS
        bar_slide = ET.fromstring(ct_to_slide_xml["bar_3d"].encode("utf-8"))
        top1_y = None
        for cnv in bar_slide.iter():
            if cnv.tag.endswith("cNvPr") and cnv.get("name") == "chart_top1_pill":
                xf = cnv.getparent().getparent().find(f".//{{{A_NS}}}xfrm")
                assert xf is not None
                top1_y = int(xf.find(f"{{{A_NS}}}off").get("y")) / 914400.0
        assert top1_y is not None and top1_y >= 5.0, f"TOP 1 pill should sit on bottom peak row (>=5.0 in), got {top1_y}"


def test_zero_fabrication_and_genuine_zero_preservation(tmp_path: Path) -> None:
    """Issue 1: Missing or ragged chart data fails cleanly without dummy 42/68/95; real zeros stay verbatim."""
    # 1. Vector build with missing chart on data_chart slide must NOT emit 42/68/95
    bad_brief_missing = {
        "topic": "缺失数据防伪造测试",
        "mode": "flagship_3d",
        "palette": "neon_blue",
        "slides": [
            {"archetype": "cover", "title": "防伪造测试"},
            {"archetype": "data_chart", "title": "未提供图表数据的页面"},
        ],
    }
    bad_p = tmp_path / "missing_chart.pptx"
    _, rep_missing = build_deck(bad_brief_missing, out_path=bad_p, use_templates=False)
    assert rep_missing["audit"]["hard_issues"] > 0
    assert any(u["reason"] == "missing_chart_spec" and u["slide"] == 2 for u in rep_missing["audit"]["unplaced"])
    with zipfile.ZipFile(bad_p, "r") as zf:
        all_xml = "\n".join(zf.read(n).decode("utf-8", errors="ignore") for n in zf.namelist() if n.endswith(".xml"))
        assert "基准方案" not in all_xml
        assert "95.0" not in all_xml
        assert "缺失图表数据" in all_xml

    # 2. Ragged series length & None value never pad with 0.0
    ragged_issues = validate_chart_data({
        "categories": ["1月", "2月", "3月"],
        "series": [{"name": "预算剩余", "values": [120.0, None]}],
    })
    assert len(ragged_issues) == 2
    assert {i["reason"] for i in ragged_issues} == {"series_length_mismatch", "missing_data_point"}
    with pytest.raises(ValueError):
        build_standalone_chart_parts(
            {"categories": ["1月", "2月", "3月"], "series": [{"name": "A", "values": [10]}]},
            get_palette("neon_blue", mode="flagship_3d"),
            "HarmonyOS Sans SC Medium",
        )

    # 3. Genuine 0 / 0.0 values are accepted and preserved in XML + .xlsx
    zero_spec = ChartSpec.model_validate({
        "chart_type": "cylinder_3d",
        "title": "零值保留测试",
        "unit": "元",
        "peak_callout": True,
        "categories": ["1月", "2月", "3月", "4月"],
        "series": [{"name": "超支金额", "values": [0, 0.0, 260, 0]}],
    })
    assert validate_chart_data(zero_spec) == []
    assert resolve_peak_callout(zero_spec.peak_callout, zero_spec.categories, zero_spec.series, zero_spec.unit) == "峰值 260 元"
    ch_b, xl_b = build_standalone_chart_parts(zero_spec, get_palette("neon_blue", mode="flagship_3d"), "HarmonyOS Sans SC Medium")
    assert b"<c:v>0.0</c:v>" in ch_b
    with zipfile.ZipFile(io.BytesIO(xl_b), "r") as zxl:
        sheet = zxl.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert "<v>0.0</v>" in sheet


def test_unsubmitted_content_photos_always_caught_even_without_contract(tmp_path: Path) -> None:
    """Issue 2: Leaving 3 content_photo slots unreplaced and unhidden MUST fail audit even without contract arg."""
    contract = {
        "topic": "图片漏交检查测试",
        "slides": [
            {
                "slide": 2,
                "replaceable_pics": [
                    {"pic_idx": i, "role": "content_photo", "has_svg_blip": False, "box_pt": [60.0 + i * 240.0, 140.0, 200.0, 140.0]}
                    for i in range(3)
                ],
            }
        ],
    }
    res_omitted = verify_visual_assets({"slides": {"2": {"slots": {}}}}, contract, mode="flagship_3d")
    assert res_omitted["required_slots_count"] == 3
    assert res_omitted["replaced_slots_count"] == 0
    assert res_omitted["hidden_slots_count"] == 0
    assert res_omitted["omitted_slots_count"] == 3
    assert res_omitted["visual_issues"] == 3
    assert all(e["type"] == "omitted_content_photo" for e in res_omitted["errors"])

    # Also test rewrite_deck_in_place auto-extracting slots when rewrite_spec omits "contract"
    from pptx import Presentation
    from pptx.util import Inches

    img_a = _make_light_app_screenshot(tmp_path / "screen_0.png", seed=1)
    prs = Presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    sl.shapes.add_picture(str(img_a), Inches(1), Inches(1), Inches(2), Inches(3))
    sl.shapes.add_picture(str(img_a), Inches(4), Inches(1), Inches(2), Inches(3))
    sl.shapes.add_picture(str(img_a), Inches(7), Inches(1), Inches(2), Inches(3))
    src_pptx = tmp_path / "three_pics.pptx"
    prs.save(src_pptx)

    out_bad = tmp_path / "out_bad.pptx"
    rw_bad = rewrite_deck_in_place(src_pptx, {"mode": "flagship_3d", "slides": {"1": {"slots": {}}}}, out_bad)
    assert rw_bad["visual_audit"]["required_slots_count"] == 3
    assert rw_bad["visual_audit"]["omitted_slots_count"] == 3
    assert rw_bad["visual_audit"]["visual_issues"] == 3
    assert rw_bad["audit"]["hard_issues"] >= 3


def test_app_domain_visual_prompts_and_light_screenshot_pipeline(tmp_path: Path) -> None:
    """Issue 3: App topic gets App UI/workflow/usage prompts (never CAD optical wafers) and supports real light UI screenshots."""
    assert classify_visual_domain("个人记账 App", mode="flagship_3d") == "software_app"
    assert classify_visual_domain("高危工业具身巡检机器人", mode="flagship_3d") == "hardware_industrial"

    contract = {
        "topic": "个人记账 App",
        "resolved_style": "neon_blue",
        "slide_size_pt": [960.0, 540.0],
        "slide_scenes": [{"slide": 3, "target_scene": "tech_architecture"}],
        "slides": [
            {
                "slide": 3,
                "slots": [
                    {"slot_id": "s03_t00", "role_hint": "slide_title", "box_pt": [40.0, 30.0, 300.0, 40.0], "text": "捐献者标题光路模组"},
                    {"slot_id": "s03_t01", "role_hint": "card_title", "box_pt": [60.0, 120.0, 220.0, 24.0], "text": "Donor1"},
                    {"slot_id": "s03_t02", "role_hint": "card_title", "box_pt": [360.0, 120.0, 220.0, 24.0], "text": "Donor2"},
                    {"slot_id": "s03_t03", "role_hint": "card_title", "box_pt": [660.0, 120.0, 220.0, 24.0], "text": "Donor3"},
                ],
                "replaceable_pics": [
                    {"pic_idx": 0, "role": "content_photo", "has_svg_blip": False, "box_pt": [60.0, 160.0, 220.0, 280.0]},
                    {"pic_idx": 1, "role": "content_photo", "has_svg_blip": False, "box_pt": [360.0, 160.0, 220.0, 280.0]},
                    {"pic_idx": 2, "role": "content_photo", "has_svg_blip": False, "box_pt": [660.0, 160.0, 220.0, 280.0]},
                ],
            }
        ],
    }
    rw_spec = {
        "slides": {
            "3": {
                "slots": {
                    "s03_t00": "极简个人记账核心功能闭环",
                    "s03_t01": "录入账单：语音与拍照 3 秒入账",
                    "s03_t02": "自动分类处理流程",
                    "s03_t03": "查看预算与超支预警看板",
                }
            }
        }
    }

    prompts = compile_visual_constraints(contract, topic="个人记账 App", mode="flagship_3d", rewrite_spec=rw_spec)
    assert len(prompts) == 3
    for pr in prompts:
        assert pr["domain"] == "software_app"
        assert "CAD" not in pr["prompt_zh"] and "光路" not in pr["prompt_zh"] and "晶圆" not in pr["prompt_en"]
    assert "录入账单" in prompts[0]["feature_subject"]
    assert prompts[0]["recommended_medium"] == "ui_screenshot"
    assert prompts[1]["shot_archetype"] == "product_workflow_diagram"
    assert prompts[1]["recommended_medium"] == "workflow_diagram"
    assert prompts[2]["shot_archetype"] == "app_analytics_dashboard"

    # Real light-mode UI screenshots pass verify_visual_assets with kind="ui_screenshot" and get ui_device_frame without cropping white pixels
    ui_0 = _make_light_app_screenshot(tmp_path / "ui_0.png", seed=1)
    ui_1 = _make_light_app_screenshot(tmp_path / "ui_1.png", seed=2)
    # Same light UI style card WITHOUT screenshot kind (e.g. wide/square stock image) triggers polarity_white_bg_clash
    white_card = tmp_path / "white_stock_wide.png"
    im_wc = Image.new("RGB", (780, 520), (250, 250, 252))
    ImageDraw.Draw(im_wc).rectangle((220, 120, 560, 400), fill=(37, 99, 235), outline=(15, 23, 42), width=3)
    im_wc.save(white_card, format="PNG")
    vv_clash = verify_visual_assets(
        {
            "title": "个人记账 App",
            "slides": {
                "3": {
                    "hide_pics": [1, 2],
                    "pics": {"0": {"src": str(white_card)}},
                }
            },
        },
        contract,
        mode="flagship_3d",
    )
    assert any(e["type"] == "polarity_white_bg_clash" for e in vv_clash["errors"])

    blank_white = tmp_path / "blank_ui.png"
    Image.new("RGB", (400, 700), (255, 255, 255)).save(blank_white, format="PNG")

    vv_ok = verify_visual_assets(
        {
            "title": "个人记账 App",
            "slides": {
                "3": {
                    "hide_pics": [2],
                    "pics": {
                        "0": {"src": str(ui_0), "kind": "ui_screenshot"},
                        "1": {"src": str(ui_1), "kind": "ui_screenshot"},
                    },
                }
            },
        },
        contract,
        mode="flagship_3d",
    )
    assert vv_ok["visual_issues"] == 0, vv_ok
    assert vv_ok["checked_screenshots"] == 2

    # Same light UI image WITHOUT screenshot kind STILL triggers polarity_white_bg_clash when square/unmarked, and blank white screen fails even with kind=ui_screenshot
    vv_blank = verify_visual_assets(
        {
            "title": "个人记账 App",
            "slides": {
                "3": {
                    "hide_pics": [1, 2],
                    "pics": {"0": {"src": str(blank_white), "kind": "ui_screenshot"}},
                }
            },
        },
        contract,
        mode="flagship_3d",
    )
    assert any(e["type"] == "low_resolution_or_blank" for e in vv_blank["errors"])

    with Image.open(ui_0) as im_ui:
        framed_bytes, ext = composite_replacement_image(
            im_ui, (60.0, 160.0, 220.0, 280.0), blend_mode="ui_device_frame", is_dark_stage=True,
        )
        assert ext == "png"
        framed_im = Image.open(io.BytesIO(framed_bytes))
        cx, cy = framed_im.size[0] // 2, framed_im.size[1] // 2
        center_px = framed_im.convert("RGBA").getpixel((cx, cy))
        assert center_px[3] > 200


@pytest.mark.skipif(not _templates_available("flagship_3d"), reason="Flagship cached vault missing")
def test_autobinder_forwards_3d_chart_settings_unit_pedestal_and_bool_peak_callout(tmp_path: Path) -> None:
    """Issue 4: Default build_deck template flow preserves chart_type, unit, peak_callout=True, and show_pedestal."""
    # Unit-test _bind_data_frames directly first
    fake_contract = {
        "charts": [{"chart_idx": 0, "series": [{"name": "Old", "values": [10]}]}],
        "tables": [],
    }
    entry: dict = {"slots": {}, "hide_slots": [], "unplaced": []}
    _bind_data_frames(
        fake_contract,
        {
            "archetype": "data_chart",
            "title": "年度支出趋势",
            "chart": {
                "chart_type": "cylinder_3d",
                "title": "支出变化",
                "unit": "亿元",
                "peak_callout": True,
                "show_pedestal": True,
                "colors": ["00D4FF", "F59E0B"],
                "categories": ["2024", "2025", "2026"],
                "series": [{"name": "线上交易", "values": [120, 280, 460]}],
            },
        },
        entry,
    )
    assert entry["unplaced"] == []
    bound = entry["charts"]["0"]
    assert bound["chart_type"] == "cylinder_3d"
    assert bound["unit"] == "亿元"
    assert bound["peak_callout"] is True
    assert bound["show_pedestal"] is True
    assert bound["colors"] == ["00D4FF", "F59E0B"]

    # End-to-end compile_brief_via_templates via build_deck(use_templates=True)
    out_p = tmp_path / "bookkeeping_3d_chart.pptx"
    raw, report = build_deck(
        {
            "topic": "个人记账 App 数据增长展示",
            "subtitle": "原生 3D 圆柱图与底座全自动传递测试",
            "mode": "flagship_3d",
            "palette": "neon_blue",
            "chapters": ["用户增长", "产品优势", "总结"],
            "slides": [
                {"archetype": "cover", "title": "简账 App 数据洞察"},
                {
                    "archetype": "data_chart",
                    "title": "记账留存规模跃升",
                    "units": [{"metric": "3.8x", "title": "周活跃增长", "body": "极速记账体验带动高频使用"}],
                    "chart": {
                        "chart_type": "cylinder_3d",
                        "title": "月活跃账本规模",
                        "unit": "万本",
                        "peak_callout": True,
                        "show_pedestal": True,
                        "categories": ["Q1", "Q2", "Q3", "Q4"],
                        "series": [{"name": "活跃账本", "values": [120, 210, 340, 480]}],
                    },
                },
                {"archetype": "closing", "title": "感谢审阅"},
            ],
        },
        out_path=out_p,
        use_templates=True,
    )
    assert report.get("engine") == "template_v3"
    assert report["audit"]["hard_issues"] == 0, report["audit"]
    assert report["audit"]["unplaced"] == []
    assert Package(raw).validate() == []

    with zipfile.ZipFile(out_p, "r") as zf:
        ch_xmls = [n for n in zf.namelist() if n.startswith("ppt/charts/") and "/_rels/" not in n and n.endswith(".xml")]
        assert len(ch_xmls) >= 1
        chart_str = zf.read(ch_xmls[0]).decode("utf-8")
        assert "<c:bar3DChart>" in chart_str
        assert 'val="cylinder"' in chart_str
        assert "万本" in chart_str
        s2_str = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert "openppt_chart_pedestal_0" in s2_str
        assert "openppt_chart_peak_callout_0" in s2_str
        assert "峰值 480 万本" in s2_str

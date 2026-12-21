"""Regression tests for OpenPPT v0.5 Track-1:
- Global single-master lock (`max_donors = 0` default + persistent navbar lock + clean master ranking + no p1 closing reuse)
- Strict `section_divider` whitelist + N>=2 identical divider cloning + conflict-free `ooxml_splicer` repeated slide extraction
- Strict `toc`, `comparison_table` (`2 <= cols <= 10`), `market_charts`, and CV/portrait-grid filtering
"""
from __future__ import annotations

import inspect
import io
import json
from pathlib import Path
from typing import Any
import zipfile

from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
import pytest

from openppt.assembler.ooxml_splicer import compose_pure_ooxml
from openppt.cli import main as cli_main
from openppt.ooxml.package import A_NS, P_NS, Package, R_NS
from openppt.rewriter.slot_contract import extract_slot_contract
from openppt.scene_bank.cool_bank import (
    has_persistent_navbar_deck,
    load_cool_bank,
    plan_flagship_deck,
)
from openppt.scene_bank.scene_validator import (
    inspect_pptx_slides_ooxml,
    is_true_section_divider_meta,
    slide_meta_satisfies_scene,
    verify_contract_scene_structures,
)
from openppt.scene_bank.scientific_bank import (
    build_or_load_scientific_bank,
    plan_scientific_deck,
)


def _new_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def _set_bg(slide: Any, hex_rgb: str) -> None:
    csld = slide._element.find(f"{{{P_NS}}}cSld")
    old = csld.find(f"{{{P_NS}}}bg")
    if old is not None:
        csld.remove(old)
    bg = ET.Element(f"{{{P_NS}}}bg")
    bg_pr = ET.SubElement(bg, f"{{{P_NS}}}bgPr")
    sf = ET.SubElement(bg_pr, f"{{{A_NS}}}solidFill")
    ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hex_rgb.lstrip("#").upper())
    ET.SubElement(bg_pr, f"{{{A_NS}}}effectLst")
    csld.insert(0, bg)


def _add_tb(
    slide: Any,
    text: str,
    x_in: float,
    y_in: float,
    w_in: float,
    h_in: float,
    *,
    pt: float = 18.0,
    rgb: tuple[int, int, int] = (20, 30, 50),
) -> Any:
    tb = slide.shapes.add_textbox(Inches(x_in), Inches(y_in), Inches(w_in), Inches(h_in))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(pt)
    run.font.color.rgb = RGBColor(*rgb)
    return tb


def test_default_max_donors_is_zero_across_cli_and_planners() -> None:
    assert inspect.signature(plan_flagship_deck).parameters["max_donors"].default == 0
    assert inspect.signature(plan_scientific_deck).parameters["max_donors"].default == 0


def test_20_case_single_master_lock_clean_anchors_and_no_cover_closing_reuse() -> None:
    dirty_flagship = {
        "18-蓝色-生物科技",
        "39-桥平科技",
        "18-油有所治-Fonts",
        "11-针织大师",
        "11-畅行有方",
        "03-医心匠造",
        "25-绿色简约建设新时代美丽新农村",
    }
    flagship_cases = [
        ("深海无人潜航器与海底电缆智能巡检系统", ["cover", "toc", "section_divider", "pain_points", "tech_architecture", "section_divider", "market_charts", "comparison_table", "closing"]),
        ("智慧农业多光谱无人机病虫害监测与精准施肥", ["cover", "toc", "pain_points", "tech_architecture", "process_workflow", "market_charts", "timeline_roadmap", "closing"]),
        ("工商业液冷储能微电网与虚拟电厂调度平台", ["cover", "toc", "section_divider", "pain_points", "tech_architecture", "market_charts", "section_divider", "comparison_table", "business_model", "closing"]),
        ("L4级矿区无人驾驶重卡集群协同调度系统", ["cover", "toc", "pain_points", "tech_architecture", "comparison_table", "business_model", "timeline_roadmap", "closing"]),
        ("制造业全生命周期碳足迹追踪与绿电交易SaaS", ["cover", "toc", "section_divider", "pain_points", "tech_architecture", "process_workflow", "market_charts", "timeline_roadmap", "closing"]),
        ("基层医院肺结节与脑卒中多模态AI辅助诊断平台", ["cover", "toc", "section_divider", "pain_points", "tech_architecture", "market_charts", "section_divider", "comparison_table", "business_model", "closing"]),
        ("敦煌与丝路壁画大空间XR沉浸式文旅交互剧场", ["cover", "toc", "pain_points", "tech_architecture", "process_workflow", "business_model", "timeline_roadmap", "closing"]),
        ("生鲜冷链全链路相变蓄冷箱与IoT温控预警网络", ["cover", "toc", "section_divider", "pain_points", "tech_architecture", "market_charts", "comparison_table", "timeline_roadmap", "closing"]),
        ("面向听障儿童的AI语音可视化康复与手语互动教学平台", ["cover", "toc", "pain_points", "tech_architecture", "process_workflow", "market_charts", "case_impact", "closing"]),
        ("柔性服装供应链AI验布与小单快反智能排产系统", ["cover", "toc", "section_divider", "pain_points", "tech_architecture", "section_divider", "process_workflow", "market_charts", "section_divider", "comparison_table", "timeline_roadmap", "closing"]),
    ]
    cb = load_cool_bank()
    for topic, sc_list in flagship_cases:
        plan = plan_flagship_deck(topic, scenes=sc_list, bank=cb, manifest={"decks": [], "capsules": []}, record_usage=False)
        deck_names = {s["deck_name"] for s in plan["slides"]}
        assert len(deck_names) == 1, f"Expected single master deck for {topic}, got {deck_names}"
        assert plan["anchor_deck"]["single_master_locked"] is True
        assert plan["anchor_deck"]["name"] not in dirty_flagship
        assert all(s["source_role"] in ("anchor", "anchor_adapt", "anchor_synth") for s in plan["slides"])
        clos = next(s for s in plan["slides"] if s["target_scene"] == "closing")
        assert int(clos["orig_p"]) != 1, f"Cover p1 must never be reused as closing on {plan['anchor_deck']['name']}"
        divs = [s for s in plan["slides"] if s["target_scene"] == "section_divider"]
        if len(divs) >= 2:
            assert len({(s["deck_name"], s["orig_p"]) for s in divs}) == 1

    # Even if dirty decks 18-蓝色-生物科技 or 18-油有所治-Fonts are explicitly queried, closing must NEVER reuse p=1
    for q_dirty in ("18-蓝色-生物科技", "18-油有所治"):
        p_dirty = plan_flagship_deck(
            "测试封底独立性",
            anchor_query=q_dirty,
            scenes=["cover", "pain_points", "tech_architecture", "closing"],
            bank=cb,
            manifest={"decks": [], "capsules": []},
            record_usage=False,
        )
        clos_d = next(s for s in p_dirty["slides"] if s["target_scene"] == "closing")
        assert int(clos_d["orig_p"]) != 1

    sci_cases = [
        ("ViT: An Image is Worth 16x16 Words Transformers for Image Recognition", "crimson_award", ["cover", "toc", "section_divider", "pain_points", "tech_architecture", "section_divider", "experimental_results", "comparison_table", "closing"]),
        ("DDPM: Denoising Diffusion Probabilistic Models", "nsfc_navy", ["cover", "toc", "pain_points", "tech_architecture", "experimental_results", "comparison_table", "case_impact", "closing"]),
        ("ResNet: Deep Residual Learning for Image Recognition", "teal_lab", ["cover", "toc", "section_divider", "pain_points", "tech_architecture", "section_divider", "experimental_results", "comparison_table", "case_impact", "closing"]),
        ("CLIP: Learning Transferable Visual Models From Natural Language Supervision", "academic_purple", ["cover", "toc", "pain_points", "tech_architecture", "experimental_results", "comparison_table", "timeline_roadmap", "closing"]),
        ("LLaMA: Open and Efficient Foundation Language Models", "warm_academic", ["cover", "toc", "section_divider", "pain_points", "tech_architecture", "market_charts", "comparison_table", "case_impact", "closing"]),
        ("InstructGPT: Training language models to follow instructions with human feedback", "nsfc_navy", ["cover", "toc", "pain_points", "tech_architecture", "experimental_results", "comparison_table", "case_impact", "closing"]),
        ("BERT: Pre-training of Deep Bidirectional Transformers", "crimson_award", ["cover", "toc", "section_divider", "pain_points", "tech_architecture", "section_divider", "experimental_results", "comparison_table", "closing"]),
        ("DPO: Direct Preference Optimization", "academic_purple", ["cover", "toc", "pain_points", "tech_architecture", "experimental_results", "comparison_table", "case_impact", "closing"]),
        ("FlashAttention: Fast and Memory-Efficient Exact Attention with IO-Awareness", "teal_lab", ["cover", "toc", "section_divider", "pain_points", "tech_architecture", "section_divider", "experimental_results", "comparison_table", "case_impact", "closing"]),
        ("Mamba: Linear-Time Sequence Modeling with Selective State Spaces", "warm_academic", ["cover", "toc", "section_divider", "pain_points", "tech_architecture", "section_divider", "process_workflow", "comparison_table", "section_divider", "experimental_results", "timeline_roadmap", "closing"]),
    ]
    sb = build_or_load_scientific_bank()
    for topic, pal, sc_list in sci_cases:
        s_plan = plan_scientific_deck(topic, palette=pal, scenes=sc_list, bank=sb, record_usage=False)
        s_decks = {s["deck_name"] for s in s_plan["slides"]}
        assert len(s_decks) == 1, f"Expected single scientific master for {topic}, got {s_decks}"
        assert s_plan["anchor_deck"]["single_master_locked"] is True
        assert all(s["source_role"] in ("anchor", "anchor_adapt", "anchor_synth") for s in s_plan["slides"])
        clos_s = next(s for s in s_plan["slides"] if s["target_scene"] == "closing")
        assert int(clos_s["orig_p"]) != 1
        divs_s = [s for s in s_plan["slides"] if s["target_scene"] == "section_divider"]
        if len(divs_s) >= 2:
            assert len({(s["deck_name"], s["orig_p"]) for s in divs_s}) == 1


def test_persistent_navbar_locks_max_donors_zero_even_when_explicit_donors_requested() -> None:
    sb = build_or_load_scientific_bank()
    for q_nav in ("B-201红色左侧导航栏", "OD3-上导航栏", "【深蓝金】编号01"):
        matched = [d for d in sb["decks"] if q_nav in d["name"]]
        assert matched, f"Expected {q_nav} in scientific bank"
        assert has_persistent_navbar_deck(matched[0]) is True
        plan = plan_scientific_deck(
            "视觉Transformer架构汇报",
            anchor_query=q_nav,
            scenes=["cover", "toc", "section_divider", "pain_points", "comparison_table", "market_charts", "closing"],
            max_donors=3,
            bank=sb,
            record_usage=False,
        )
        assert plan["anchor_deck"]["navbar_locked"] is True
        assert plan["anchor_deck"]["single_master_locked"] is True
        assert len({s["deck_name"] for s in plan["slides"]}) == 1


def test_section_divider_whitelist_rejects_cert_shelves_budget_tables_and_clones_cleanly() -> None:
    # True section_divider passes
    true_sd = {
        "p": 3,
        "scene": "section_divider",
        "hdr": "01 研究背景与科学意义",
        "n_t": 3,
        "u_sum": 28.0,
        "max_pt": 72.0,
        "charts": 0,
        "tables": 0,
        "content_pics": 0,
    }
    assert is_true_section_divider_meta(true_sd, mode="scientific") is True
    assert slide_meta_satisfies_scene(true_sd, "section_divider", mode="scientific") is True

    # 4/8 certificate shelf (Case 11/13/17/19: 红色/绿色-重点项目结题答辩 p14/p15) MUST be rejected
    cert_shelf_p14 = {
        "p": 14,
        "scene": "section_divider",
        "hdr": "03 项目成果展示",
        "all_text": "03 项目成果展示 获得的奖项与荣誉×8",
        "n_t": 4,
        "u_sum": 38.0,
        "max_pt": 28.0,
        "charts": 0,
        "tables": 0,
        "content_pics": 4,
    }
    assert slide_meta_satisfies_scene(cert_shelf_p14, "section_divider", mode="scientific") is False

    # Budget table slide (Case 17/19: p16 04 经费预算) MUST be rejected
    budget_tbl_p16 = {
        "p": 16,
        "scene": "section_divider",
        "hdr": "04 经费预算",
        "n_t": 2,
        "u_sum": 12.0,
        "max_pt": 28.0,
        "charts": 0,
        "tables": 1,
        "content_pics": 0,
    }
    assert slide_meta_satisfies_scene(budget_tbl_p16, "section_divider", mode="scientific") is False

    # Multi-chart or >5 slots or >48 budget or <20pt slides MUST be rejected
    assert slide_meta_satisfies_scene({**true_sd, "charts": 2}, "section_divider", mode="flagship_3d") is False
    assert slide_meta_satisfies_scene({**true_sd, "n_t": 6}, "section_divider", mode="flagship_3d") is False
    assert slide_meta_satisfies_scene({**true_sd, "u_sum": 62.0}, "section_divider", mode="flagship_3d") is False
    assert slide_meta_satisfies_scene({**true_sd, "max_pt": 16.0}, "section_divider", mode="flagship_3d") is False

    # On 红色-重点项目结题答辩 (which has 0 true section dividers, only cert shelves p13-15 & budget tables p16-17),
    # default single-master mode (max_donors=0) must NEVER force-add fake dividers or pick p13/14/15/16/17 — it omits section_divider;
    # and when max_donors=1 is enabled, it borrows 1 canonical real crimson_award designer divider!
    sb = build_or_load_scientific_bank()
    plan_red = plan_scientific_deck(
        "仿生多孔骨修复材料结题汇报",
        anchor_query="红色-重点项目结题答辩",
        scenes=["cover", "toc", "section_divider", "pain_points", "section_divider", "process_workflow", "closing"],
        max_donors=0,
        bank=sb,
        record_usage=False,
    )
    div_ps = [int(s["orig_p"]) for s in plan_red["slides"] if s["target_scene"] == "section_divider"]
    assert div_ps == []
    assert "omitted_unsupported_section_divider" in plan_red["sequence_repairs"]
    assert all(int(s["orig_p"]) not in {9, 13, 14, 15, 16, 17} or s["target_scene"] != "section_divider" for s in plan_red["slides"])

    # Borrowing needs a same-family sibling with a real divider that is not a persistent-navbar deck (v0.5.0 holds
    # those back as divider donors). The local vault decides whether one exists; without it there is nothing to borrow.
    from openppt.scene_bank.cool_bank import _PERSISTENT_NAVBAR_DECK_RE, _is_real_divider_page

    divider_donors = [
        d["name"]
        for d in sb.get("decks") or []
        if d.get("color_family") == "crimson_award"
        and d.get("name") != "红色-重点项目结题答辩"
        and not _PERSISTENT_NAVBAR_DECK_RE.search(f"{d.get('name', '')} {d.get('rel', '')}")
        and any(_is_real_divider_page(sl, mode="scientific") for sl in d.get("slides") or [])
    ]
    if not divider_donors:
        pytest.skip("local vault has no non-navbar crimson_award deck with a real section divider to borrow")

    plan_red_borrow = plan_scientific_deck(
        "仿生多孔骨修复材料结题汇报",
        anchor_query="红色-重点项目结题答辩",
        scenes=["cover", "toc", "section_divider", "pain_points", "section_divider", "process_workflow", "closing"],
        max_donors=1,
        bank=sb,
        record_usage=False,
    )
    div_borrowed = [s for s in plan_red_borrow["slides"] if s["target_scene"] == "section_divider"]
    assert len(div_borrowed) == 2
    assert all(s["source_role"] == "donor" for s in div_borrowed)
    assert all(s["color_family"] == "crimson_award" for s in div_borrowed)
    assert len({(s["deck_name"], int(s["orig_p"])) for s in div_borrowed}) == 1
    assert [int(s["divider_ordinal"]) for s in div_borrowed] == [1, 2]


def test_ooxml_splicer_clones_same_slide_independently_with_monotonic_ordinals(tmp_path: Path) -> None:
    prs = _new_prs()
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _set_bg(s1, "101828")
    _add_tb(s1, "单母版克隆测试封面", 1.0, 2.2, 9.0, 1.2, pt=40, rgb=(255, 255, 255))

    # P2: True section divider with standalone badge '03' (out-of-order in template), image, chart, and p14:creationId
    s2 = prs.slides.add_slide(blank)
    _set_bg(s2, "101828")
    _add_tb(s2, "03", 1.0, 1.8, 2.0, 1.4, pt=72, rgb=(56, 189, 248))
    _add_tb(s2, "核心章节过渡标题", 3.2, 2.1, 7.0, 1.0, pt=36, rgb=(255, 255, 255))
    img_p = tmp_path / "badge.png"
    Image.new("RGBA", (120, 120), (30, 140, 240, 255)).save(img_p)
    s2.shapes.add_picture(str(img_p), Inches(10.5), Inches(2.0), width=Inches(1.2), height=Inches(1.2))
    cd = CategoryChartData()
    cd.categories = ["A", "B"]
    cd.add_series("S1", (12, 24))
    s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(8.5), Inches(4.0), Inches(3.2), Inches(2.2), cd)

    # Inject slide-level <p:extLst> creationId GUID to verify sanitization on cloned slides
    ext_lst = ET.SubElement(s2._element, f"{{{P_NS}}}extLst")
    ext_el = ET.SubElement(ext_lst, f"{{{P_NS}}}ext", uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}")
    p14_cid = ET.SubElement(ext_el, "{http://schemas.microsoft.com/office/powerpoint/2010/main}creationId")
    p14_cid.set("val", "987654321")

    s3 = prs.slides.add_slide(blank)
    _set_bg(s3, "101828")
    _add_tb(s3, "感谢专家指导", 2.0, 2.5, 8.0, 1.2, pt=38, rgb=(255, 255, 255))

    src_pptx = tmp_path / "anchor_src.pptx"
    prs.save(str(src_pptx))

    out_pptx = tmp_path / "cloned_dividers.pptx"
    seq = [
        {"src": str(src_pptx), "slide": 1, "orig_p": 1, "source_role": "anchor", "target_scene": "cover"},
        {"src": str(src_pptx), "slide": 2, "orig_p": 2, "source_role": "anchor", "target_scene": "section_divider"},
        {"src": str(src_pptx), "slide": 2, "orig_p": 2, "source_role": "anchor", "target_scene": "section_divider"},
        {"src": str(src_pptx), "slide": 2, "orig_p": 2, "source_role": "anchor", "target_scene": "section_divider"},
        {"src": str(src_pptx), "slide": 3, "orig_p": 3, "source_role": "anchor", "target_scene": "closing"},
    ]
    compose_pure_ooxml({"anchor_pptx": str(src_pptx), "sequence": seq}, out_pptx)
    assert Package(out_pptx.read_bytes()).validate() == []

    with zipfile.ZipFile(str(out_pptx), "r") as zf:
        names = set(zf.namelist())
        chart_targets: list[str] = []
        ordinals: list[str] = []
        for k in (2, 3, 4):
            sp = f"ppt/slides/slide{k}.xml"
            rp = f"ppt/slides/_rels/slide{k}.xml.rels"
            assert sp in names and rp in names
            s_xml = zf.read(sp)
            assert b"987654321" not in s_xml, "Duplicate p14:creationId GUID must be stripped from cloned slides"
            s_rt = ET.fromstring(s_xml)
            txts = ["".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip() for el in s_rt.findall(f".//{{{P_NS}}}sp")]
            ordinals.append(txts[0])
            r_rt = ET.fromstring(zf.read(rp))
            c_rels = [r.get("Target") for r in r_rt if (r.get("Type") or "").endswith("/chart")]
            assert len(c_rels) == 1
            chart_targets.append(c_rels[0])

        # Each cloned slide MUST point to its own isolated chart XML part (zero shared chart/xlsx conflict!)
        assert len(set(chart_targets)) == 3, f"Cloned slides must not share mutable chart parts: {chart_targets}"
        assert ordinals == ["01", "02", "03"], f"Cloned section dividers must stamp monotonic ordinals, got {ordinals}"


def test_toc_comparison_table_market_charts_and_resume_portrait_whitelists(tmp_path: Path, capsys) -> None:
    # 1. Build synthetic OOXML deck containing:
    #    P1: cover
    #    P2: glaring #FFC000 dead yellow block TOC (Case 08 03-医心匠造 p2)
    #    P3: cxnSp > 4 CRISPR flowchart diagram mislabeled as TOC (Case 20 文献汇报论文答辩 p22)
    #    P4: 37-column Gantt schedule table (Case 15/20 文献汇报论文答辩 p18)
    #    P5: 6-headshot portrait grid + resume keywords (Case 12 S04/S07 & Case 17 S08)
    #    P6: clean 2-column parallel comparison card slide (0 tables, 8 slots, 0 charts)
    #    P7: closing
    prs = _new_prs()
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _set_bg(s1, "FFFFFF")
    _add_tb(s1, "科学智能基准评测汇报", 1.0, 2.2, 9.0, 1.2, pt=40)

    # P2: Glaring #FFC000 empty yellow dead placeholder block covering left half
    s2 = prs.slides.add_slide(blank)
    _set_bg(s2, "102A56")
    yellow_rect = s2.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.3), Inches(5.6), Inches(5.2))
    yellow_rect.fill.solid()
    yellow_rect.fill.fore_color.rgb = RGBColor(0xFF, 0xC0, 0x00)
    _add_tb(s2, "目录", 6.8, 0.8, 3.0, 0.8, pt=32, rgb=(255, 255, 255))
    for i in range(3):
        _add_tb(s2, f"0{i + 1} 章节概览", 6.8, 2.0 + i * 1.1, 4.5, 0.7, pt=20, rgb=(255, 255, 255))

    # P3: Flowchart with 6 connector arrows (<p:cxnSp>) + CRISPR Cas9 tokens
    s3 = prs.slides.add_slide(blank)
    _set_bg(s3, "FFFFFF")
    _add_tb(s3, "2.3.2 研究内容：基于多模态表征的高通量筛选", 0.6, 0.4, 9.0, 0.7, pt=24)
    for i, lbl in enumerate(("SpCas9 蛋白序列", "模板链 DNA", "非模板链 DNA", "前间隔序列")):
        _add_tb(s3, lbl, 0.8 + i * 2.9, 2.4, 2.4, 1.0, pt=16)
    for ci in range(6):
        s3.shapes.add_connector(1, Inches(1.0 + ci * 1.5), Inches(3.8), Inches(2.1 + ci * 1.5), Inches(4.4))

    # P4: 37-column Gantt progress table
    s4 = prs.slides.add_slide(blank)
    _set_bg(s4, "FFFFFF")
    _add_tb(s4, "2.2 工作进度记录", 0.6, 0.4, 6.0, 0.7, pt=24)
    s4.shapes.add_table(6, 37, Inches(0.5), Inches(1.5), Inches(12.2), Inches(4.5))

    # P5: 6 side-by-side portrait headshots + CV bio text
    s5 = prs.slides.add_slide(blank)
    _set_bg(s5, "FFFFFF")
    _add_tb(s5, "1.1 个人简介与教育经历", 0.6, 0.4, 6.0, 0.7, pt=24)
    _add_tb(s5, "照片占位 专家头像 工作经历", 0.6, 1.2, 8.0, 0.6, pt=16)
    avatar_png = tmp_path / "avatar.png"
    Image.new("RGBA", (160, 220), (120, 130, 145, 255)).save(avatar_png)
    for pi in range(6):
        s5.shapes.add_picture(str(avatar_png), Inches(0.7 + pi * 2.0), Inches(2.2), width=Inches(1.15), height=Inches(1.55))
    for pi in range(4):
        _add_tb(s5, f"学术经历条目 {pi + 1}", 0.7 + pi * 3.0, 4.3, 2.6, 0.8, pt=14)

    # P6: Clean dual-column comparison cards (no <a:tbl>)
    s6 = prs.slides.add_slide(blank)
    _set_bg(s6, "FFFFFF")
    _add_tb(s6, "传统基线方案 VS 本文核心方案多维对比", 0.6, 0.4, 9.0, 0.7, pt=24)
    for ci in range(8):
        col_x = 0.8 if ci < 4 else 6.8
        row_y = 1.6 + (ci % 4) * 1.2
        _add_tb(s6, f"对比维度卡片 {ci + 1} 核心指标表现", col_x, row_y, 5.2, 0.9, pt=16)

    # P7: Closing
    s7 = prs.slides.add_slide(blank)
    _set_bg(s7, "102A56")
    _add_tb(s7, "感谢各位专家批评指正", 2.0, 2.6, 9.0, 1.2, pt=38, rgb=(255, 255, 255))

    haz_pptx = tmp_path / "hazard_cases.pptx"
    prs.save(str(haz_pptx))

    ooxml_map = inspect_pptx_slides_ooxml(haz_pptx)
    assert ooxml_map[2]["has_dead_color_block"] is True
    assert ooxml_map[3]["cxn_sp"] == 6
    assert ooxml_map[4]["table_cols"] == [37]
    assert ooxml_map[5]["has_portrait_grid"] is True

    assert slide_meta_satisfies_scene({"p": 2, "scene": "toc", **ooxml_map[2]}, "toc") is False
    assert slide_meta_satisfies_scene({"p": 3, "scene": "toc", **ooxml_map[3]}, "toc", mode="scientific") is False
    assert slide_meta_satisfies_scene({"p": 4, "scene": "comparison_table", "tables": 1, **ooxml_map[4]}, "comparison_table", mode="scientific") is False
    for forbidden_sc in ("tech_architecture", "comparison_table", "experimental_results", "case_impact"):
        assert slide_meta_satisfies_scene({"p": 5, "scene": forbidden_sc, **ooxml_map[5]}, forbidden_sc, mode="scientific") is False

    # market_charts MUST reject 0-chart 4-photo story slides and accept >=1 chart slides
    story_4pic = {"p": 4, "scene": "market_overview", "hdr": "项目成长故事", "n_t": 10, "charts": [], "tables": [], "pic": 4}
    real_chart_sl = {"p": 5, "scene": "market_charts", "hdr": "市场规模预测", "n_t": 6, "charts": [{"type": "bar"}], "tables": [], "pic": 0}
    assert slide_meta_satisfies_scene(story_4pic, "market_charts", mode="flagship_3d") is False
    assert slide_meta_satisfies_scene(real_chart_sl, "market_charts", mode="flagship_3d") is True

    # Verify contract structure auditor catches dead-block TOC, flowchart TOC, 37-col Gantt table, and resume/portrait slide
    contract = extract_slot_contract(haz_pptx)
    contract["slide_scenes"] = [
        {"slide": 1, "target_scene": "cover", "deck_name": "haz", "orig_p": 1},
        {"slide": 2, "target_scene": "toc", "deck_name": "haz", "orig_p": 2},
        {"slide": 3, "target_scene": "toc", "deck_name": "haz", "orig_p": 3},
        {"slide": 4, "target_scene": "comparison_table", "deck_name": "haz", "orig_p": 4},
        {"slide": 5, "target_scene": "tech_architecture", "deck_name": "haz", "orig_p": 5},
        {"slide": 6, "target_scene": "comparison_table", "deck_name": "haz", "orig_p": 6},
        {"slide": 7, "target_scene": "closing", "deck_name": "haz", "orig_p": 7},
    ]
    contract["anchor_deck"] = {"name": "haz", "single_master_locked": True}
    issues = verify_contract_scene_structures(contract)
    reasons = {it["slide"]: it["reason"] for it in issues}
    assert reasons.get(2) == "dead_color_block_in_toc_scene"
    assert reasons.get(3) == "flowchart_or_diagram_in_toc_scene"
    assert reasons.get(4) == "gantt_or_invalid_cols_in_comparison_table"
    assert reasons.get(5) == "resume_or_portrait_wall_in_content_scene"
    # Slide 6 is a clean 8-slot card comparison fallback under single_master_locked -> allowed without error!
    assert 6 not in reasons

    # Verify CLI `openppt assemble` with max_donors=0 on a table-less anchor emits card_comparison_slides hint in scaffold_review
    clean_no_tbl = _new_prs()
    b_cl = clean_no_tbl.slide_layouts[6]
    sc1 = clean_no_tbl.slides.add_slide(b_cl)
    _set_bg(sc1, "16264C")
    _add_tb(sc1, "无原生表格主母版封面", 1.0, 2.2, 8.0, 1.1, pt=40, rgb=(255, 255, 255))
    sc2 = clean_no_tbl.slides.add_slide(b_cl)
    _set_bg(sc2, "FFFFFF")
    _add_tb(sc2, "传统架构 VS 新一代架构双栏对比", 0.7, 0.4, 9.0, 0.7, pt=24)
    for ci in range(8):
        _add_tb(sc2, f"对比卡片项 {ci + 1}", 0.8 if ci < 4 else 6.8, 1.6 + (ci % 4) * 1.1, 5.0, 0.8, pt=16)
    sc3 = clean_no_tbl.slides.add_slide(b_cl)
    _set_bg(sc3, "16264C")
    _add_tb(sc3, "感谢聆听", 2.0, 2.5, 8.0, 1.1, pt=38, rgb=(255, 255, 255))

    no_tbl_tpl = tmp_path / "no_tbl_anchor.pptx"
    clean_no_tbl.save(str(no_tbl_tpl))
    asm_out_p = tmp_path / "no_tbl_assembled.pptx"
    asm_c_p = tmp_path / "no_tbl_contract.json"
    rc = cli_main([
        "assemble",
        "--template", str(no_tbl_tpl),
        "--topic", "双栏卡片对比回退测试",
        "--scenes", "cover,comparison_table,closing",
        "--skip-fonts",
        "-o", str(asm_out_p),
        "--contract", str(asm_c_p),
    ])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out)
    sr = payload["scaffold_review"]
    assert sr["donor_slides"] == []
    assert sr["card_comparison_slides"] == [2]
    assert "<a:tbl>" in sr["review_hint"]

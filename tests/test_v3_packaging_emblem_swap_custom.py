"""End-to-end regression tests for packaging deps, split-char auto-merge, school emblem stamping, scene verification, and custom user PPTX deconstruction."""
from __future__ import annotations

import ast
import sys
import tomllib
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

from openppt.assembler import compose_pure_ooxml
from openppt.rewriter import build_spec_template, extract_slot_contract, rewrite_deck_in_place
from openppt.scene_bank import (
    inspect_custom_template,
    plan_and_materialize_custom_template,
    slide_meta_satisfies_scene,
    verify_contract_scene_structures,
)

REPO_ROOT = Path(__file__).resolve().parents[1]


def test_pyproject_declares_all_eager_third_party_imports() -> None:
    pyproject = tomllib.loads((REPO_ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    core_deps = " ".join(pyproject["project"]["dependencies"]).lower()
    opt_deps = " ".join(
        pkg for grp in (pyproject["project"].get("optional-dependencies") or {}).values() for pkg in grp
    ).lower()

    import_to_pkg = {
        "PIL": "pillow",
        "fitz": "pymupdf",
        "httpx": "httpx",
        "lxml": "lxml",
        "numpy": "numpy",
        "openpyxl": "openpyxl",
        "pptx": "python-pptx",
        "pydantic": "pydantic",
        "rembg": "rembg",
    }

    stdlib = sys.stdlib_module_names
    found: set[str] = set()
    for py_file in (REPO_ROOT / "src" / "openppt").rglob("*.py"):
        tree = ast.parse(py_file.read_text(encoding="utf-8"))
        for node in ast.walk(tree):
            if isinstance(node, ast.Import):
                for alias in node.names:
                    top = alias.name.split(".")[0]
                    if top not in stdlib and top != "openppt":
                        found.add(top)
            elif isinstance(node, ast.ImportFrom) and node.module and node.level == 0:
                top = node.module.split(".")[0]
                if top not in stdlib and top != "openppt":
                    found.add(top)

    assert "httpx" in core_deps, "httpx must be declared in core [project.dependencies]"
    for mod in found:
        pkg_name = import_to_pkg.get(mod, mod.lower())
        if mod == "rembg":
            assert pkg_name in opt_deps
        else:
            assert pkg_name in core_deps, f"Missing eager dependency {pkg_name!r} (for import {mod!r}) in pyproject.toml"


def _make_split_char_and_promo_template(path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # Slide 1: Cover with 4 split single-char calligraphy boxes [智][星][鸿][运] + subtitle
    s1 = prs.slides.add_slide(blank)
    for i, ch in enumerate(["智", "星", "鸿", "运"]):
        tb = s1.shapes.add_textbox(Inches(1.0 + i * 1.15), Inches(2.2), Inches(1.05), Inches(1.2))
        p = tb.text_frame.paragraphs[0]
        r = p.add_run()
        r.text = ch
        r.font.size = Pt(54)
        r.font.bold = True
    sub = s1.shapes.add_textbox(Inches(1.0), Inches(3.8), Inches(6.0), Inches(0.8))
    r_sub = sub.text_frame.paragraphs[0].add_run()
    r_sub.text = "面向城市物流的无人机调度平台"
    r_sub.font.size = Pt(20)

    # Slide 2: TOC with split [目][录] on left + 3 items on right
    s2 = prs.slides.add_slide(blank)
    for i, ch in enumerate(["目", "录"]):
        tb = s2.shapes.add_textbox(Inches(1.2), Inches(2.2 + i * 1.1), Inches(1.0), Inches(1.0))
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = ch
        r.font.size = Pt(44)
    for idx, item in enumerate(["行业痛点分析", "核心调度架构", "实测效能对比"], start=1):
        tb_n = s2.shapes.add_textbox(Inches(4.2), Inches(1.6 + idx * 1.1), Inches(0.7), Inches(0.6))
        tb_n.text_frame.paragraphs[0].add_run().text = f"0{idx}"
        tb_t = s2.shapes.add_textbox(Inches(5.1), Inches(1.6 + idx * 1.1), Inches(5.0), Inches(0.6))
        rt = tb_t.text_frame.paragraphs[0].add_run()
        rt.text = item
        rt.font.size = Pt(18)

    # Slide 3: Content comparison table slide
    s3 = prs.slides.add_slide(blank)
    hdr3 = s3.shapes.add_textbox(Inches(0.8), Inches(0.5), Inches(8.0), Inches(0.7))
    rh3 = hdr3.text_frame.paragraphs[0].add_run()
    rh3.text = "竞品核心性能对比分析"
    rh3.font.size = Pt(24)
    tbl_sh = s3.shapes.add_table(3, 3, Inches(0.8), Inches(1.6), Inches(11.2), Inches(3.8))
    tbl = tbl_sh.table
    rows_data = [
        ["指标维度", "传统人工调度", "低空智能调度"],
        ["响应延迟", "15分钟", "18秒"],
        ["航线准点率", "78.5%", "99.2%"],
    ]
    for r_i, row in enumerate(rows_data):
        for c_i, val in enumerate(row):
            tbl.cell(r_i, c_i).text = val

    # Slide 4: Docer / vendor promo trash page (must be auto-flagged & skipped!)
    s4 = prs.slides.add_slide(blank)
    promo = s4.shapes.add_textbox(Inches(2.0), Inches(2.5), Inches(8.0), Inches(2.0))
    promo.text_frame.paragraphs[0].add_run().text = "稻壳儿模板使用说明与字体版权声明 感谢您的下载"

    # Slide 5: Closing slide
    s5 = prs.slides.add_slide(blank)
    cl = s5.shapes.add_textbox(Inches(2.5), Inches(2.6), Inches(8.0), Inches(1.5))
    rcl = cl.text_frame.paragraphs[0].add_run()
    rcl.text = "感谢各位专家聆听指正"
    rcl.font.size = Pt(48)

    prs.save(str(path))
    return path


def test_custom_template_deconstruct_and_8char_cover_merge_and_emblem(tmp_path: Path) -> None:
    tpl_pptx = _make_split_char_and_promo_template(tmp_path / "user_custom.pptx")
    orig_bytes = tpl_pptx.read_bytes()

    # 1. Inspect custom template -> Slide 4 promo page must be skipped automatically
    prof_dir = tmp_path / "inspected"
    prof = inspect_custom_template(tpl_pptx, out_dir=prof_dir, render_preview=False)
    assert prof["total_slides"] == 5
    assert 4 in prof["skipped_promo_slides"]
    assert prof["usable_slides"] == [1, 2, 3, 5]
    assert (prof_dir / "intro.md").is_file()
    assert (prof_dir / "template_profile.json").is_file()

    # 2. Plan & assemble custom template without modifying user's source file
    plan, recipe = plan_and_materialize_custom_template(tpl_pptx, "低空物流智能调度")
    assembled_p = tmp_path / "assembled.pptx"
    compose_pure_ooxml(recipe, assembled_p)
    assert tpl_pptx.read_bytes() == orig_bytes, "User's original template file must NEVER be modified"

    contract = extract_slot_contract(assembled_p)
    contract["mode"] = "scientific"
    contract["custom_user_template"] = True
    contract["slide_scenes"] = [
        {"slide": int(s["out_slide"]), "target_scene": s["target_scene"], "deck_name": s["deck_name"], "orig_p": int(s["orig_p"])}
        for s in plan["slides"]
    ]
    spec_tpl = build_spec_template(contract)

    # Verify Slide 1 cover collapsed 4 split single-char boxes into ONE merged lead slot,
    # and Slide 2 TOC pre-filled [目], [录], 01, 02, 03 literally!
    s1_slots = spec_tpl["slides"]["1"]["slots"]
    assert len(s1_slots) == 2, f"Expected 1 merged hero title + 1 subtitle on Slide 1, got {s1_slots}"
    lead_sid = next(k for k, v in s1_slots.items() if "合并" in str(v))
    sub_sid = next(k for k in s1_slots if k != lead_sid)

    s2_slots = spec_tpl["slides"]["2"]["slots"]
    assert "目" in s2_slots.values() and "录" in s2_slots.values(), f"TOC [目][录] must be pre-filled literally: {s2_slots}"

    # 3. Rewrite Slide 1 merged 4-box title with an 8-character title "低空物流智能调度" + stamp transparent school emblem!
    emblem_png = tmp_path / "emblem.png"
    em_im = Image.new("RGBA", (240, 240), (0, 0, 0, 0))
    ImageDraw.Draw(em_im).ellipse([20, 20, 220, 220], fill=(120, 20, 140, 255))
    em_im.save(emblem_png)

    spec_tpl["emblem"] = str(emblem_png)
    spec_tpl["slides"]["1"]["slots"][lead_sid] = "低空物流智能调度"
    spec_tpl["slides"]["1"]["slots"][sub_sid] = "城市百架无人机毫秒级协同配送系统"
    for k, v in list(s2_slots.items()):
        if isinstance(v, str) and v.startswith("["):
            s2_slots[k] = "核心架构与效能演进"
    for s_no in ("3", "4"):
        for k, v in list(spec_tpl["slides"][s_no]["slots"].items()):
            if isinstance(v, str) and v.startswith("["):
                spec_tpl["slides"][s_no]["slots"][k] = "低空智能调度实测突破" if s_no == "3" else "感谢各位专家指正"

    final_p = tmp_path / "final.pptx"
    res = rewrite_deck_in_place(assembled_p, {**spec_tpl, "contract": contract}, final_p)
    assert res["audit"]["hard_issues"] == 0, f"Unexpected hard_issues: {res['audit']}"
    assert res["emblems_placed"] >= 1

    # Confirm final Slide 1 contains full 8-char title "低空物流智能调度" and Slide 2 preserves "目" & "录"!
    out_prs = Presentation(str(final_p))
    s1_texts = [sh.text_frame.text.strip() for sh in out_prs.slides[0].shapes if sh.has_text_frame and sh.text_frame.text.strip()]
    assert "低空物流智能调度" in s1_texts, f"8-char title was not merged cleanly: {s1_texts}"
    s2_texts = [sh.text_frame.text.strip() for sh in out_prs.slides[1].shapes if sh.has_text_frame and sh.text_frame.text.strip()]
    assert "目" in s2_texts and "录" in s2_texts, f"TOC [目][录] lost: {s2_texts}"


def test_scene_structure_gate_and_duplicate_chart_audit(tmp_path: Path) -> None:
    # 1. Mislabeled 2-slot cover/divider slide must be rejected for comparison_table
    fake_cover_tagged_as_table = {"p": 8, "scene": "comparison_table", "hdr": "对比分析", "n_t": 2, "charts": 0, "tables": 0, "pics": 0}
    assert not slide_meta_satisfies_scene(fake_cover_tagged_as_table, "comparison_table", mode="flagship_3d")

    real_table_slide = {"p": 8, "scene": "comparison_table", "hdr": "竞品对比", "n_t": 4, "charts": 0, "tables": 1, "pics": 0}
    assert slide_meta_satisfies_scene(real_table_slide, "comparison_table", mode="flagship_3d")

    # 2. Duplicate chart data across two slides must be caught by audit_faithful_pptx
    prs = Presentation()
    blank = prs.slide_layouts[6]
    prs.slides.add_slide(blank).shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1)).text_frame.text = "封面标题"
    for s_title in ("市场规模第一页", "市场规模第二页"):
        sl = prs.slides.add_slide(blank)
        sl.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(6), Inches(0.6)).text_frame.text = s_title
        cd = CategoryChartData()
        cd.categories = ["2024", "2025", "2026"]
        cd.add_series("营收", (12.5, 28.0, 56.0))
        sl.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.5), Inches(7), Inches(4), cd)
    prs.slides.add_slide(blank).shapes.add_textbox(Inches(1), Inches(2), Inches(5), Inches(1)).text_frame.text = "致谢"

    dup_pptx = tmp_path / "dup_charts.pptx"
    prs.save(str(dup_pptx))
    c_dup = extract_slot_contract(dup_pptx)
    c_dup["slide_scenes"] = [
        {"slide": 1, "target_scene": "cover", "deck_name": "t", "orig_p": 1},
        {"slide": 2, "target_scene": "market_charts", "deck_name": "t", "orig_p": 2},
        {"slide": 3, "target_scene": "comparison_table", "deck_name": "t", "orig_p": 3},
        {"slide": 4, "target_scene": "closing", "deck_name": "t", "orig_p": 4},
    ]
    # Slide 3 is tagged comparison_table but has 0 tables and only 1 text slot -> verify_contract_scene_structures catches it!
    struct_iss = verify_contract_scene_structures(c_dup)
    assert any(i["slide"] == 3 and "comparison_table" in i["reason"] for i in struct_iss), f"Expected mismatch on slide 3: {struct_iss}"

    from openppt.rewriter import audit_faithful_pptx

    aud = audit_faithful_pptx(dup_pptx, contract=c_dup)
    assert len(aud["duplicate_charts"]) == 1, f"Expected duplicate chart detection, got: {aud}"
    assert len(aud["scene_mismatches"]) >= 1
    assert aud["hard_issues"] >= 2

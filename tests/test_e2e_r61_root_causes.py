"""Root causes from the v0.6.1 three-topic end-to-end run:

- header labels copied from one template page (or written per page by the template) were synced across chapters;
- a 2-character heading slot could never satisfy the outline title check;
- automatic value axes lifted the minimum (91.5..97.8 drawn from 88) and in-place chart updates kept stale bounds;
- a two-label page header was styled as a nav tab strip (chapter 1 / 2 names on every page);
- chapter-number badges wrapped ('0' over '2');
- plain dividers with a photo panel read as 'cloned dense dividers', with no command to fix them;
- swap-slide handed back a page the slide already had;
- the scaffold was built before the outline was known, so badges kept the template's numbers.
"""
from __future__ import annotations

import json
from pathlib import Path

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
from lxml import etree as ET
import numpy as np
from PIL import Image

from openppt.rewriter.slot_contract import build_spec_template, dissolve_chapter_label_groups


def _slot(sid: str, text: str, box: list[float], pt: float, role: str = "card_title") -> dict:
    return {"slot_id": sid, "text": text, "box_pt": box, "max_pt": pt, "role_hint": role}


def _outline(chapters: list[str], pages: list[tuple[str, int | None]]) -> dict:
    return {
        "chapters": chapters,
        "page_map": {str(i): i for i in range(1, len(pages) + 1)},
        "pages": [{"scene": sc, "title": f"第{i}页", **({"chapter": ch} if ch else {})}
                  for i, (sc, ch) in enumerate(pages, start=1)],
    }


def _label_group(gid: str, text: str, occ: list[tuple[int, str]]) -> dict:
    return {
        "group_id": gid, "kind": "kicker", "order_index": int(gid[-1]), "sample_text": text, "orig_u": 6.0,
        "budget_u": [4.0, 8.0], "toc_slot_id": None,
        "occurrences": [{"slide": s, "slot_id": sid} for s, sid in occ],
    }


# ---- 1. per-page chapter labels are not deck chrome ---------------------------------------------------------------

def _two_chapter_contract(label_a: str, label_b: str, *, same_source: bool) -> dict:
    """cover, toc, content x4 (chapters 1, 1, 2, 2), closing; each content page has a header label at one spot."""
    slides = [{"slide": 1, "slots": [_slot("s01_t00", "封面标题", [200, 200, 560, 60], 40, "cover_title")]},
              {"slide": 2, "slots": [_slot("s02_t00", "目录", [100, 60, 200, 40], 32, "toc_fixed")]}]
    for s in (3, 4, 5, 6):
        txt = label_a if s in (3, 4) else label_b
        slides.append({"slide": s, "slots": [
            _slot(f"s0{s}_t00", txt, [120, 26, 150 if s in (3, 4) else 240, 30], 14, "kicker"),
            _slot(f"s0{s}_t01", "页面标题文字", [120, 70, 400, 40], 26, "content_title"),
            _slot(f"s0{s}_t02", "正文内容示例文字", [120, 140, 500, 200], 14, "card_body"),
            _slot(f"s0{s}_t03", "某大学某学院", [700, 20, 200, 24], 12, "nav"),
        ]})
    slides.append({"slide": 7, "slots": [_slot("s07_t00", "谢谢", [300, 220, 360, 80], 54, "closing_title")]})
    scenes = ["cover", "toc", "pain_points", "tech_architecture", "method_pipeline", "experimental_results",
              "closing"]
    origin = [1, 2, 24, 24, 18, 19, 26] if same_source else [1, 2, 24, 25, 18, 19, 26]
    groups = [
        _label_group("sync_01", label_a, [(3, "s03_t00"), (4, "s04_t00")]),
        _label_group("sync_02", label_b, [(5, "s05_t00"), (6, "s06_t00")]),
        {**_label_group("sync_03", "某大学某学院", [(s, f"s0{s}_t03") for s in (3, 4, 5, 6)]), "kind": "nav"},
    ]
    chapters = ["研究背景", "研究方法"]
    return {
        "mode": "scientific", "slide_size_pt": [960, 540], "slides": slides, "sync_groups": groups,
        "chapters": chapters,
        "slide_scenes": [{"slide": i, "target_scene": sc, "deck_name": "学术答辩静 (10)", "orig_p": op}
                         for i, (sc, op) in enumerate(zip(scenes, origin), start=1)],
        "outline": _outline(chapters, [("cover", None), ("toc", None), ("pain_points", 1),
                                       ("tech_architecture", 1), ("method_pipeline", 2),
                                       ("experimental_results", 2), ("closing", None)]),
    }


def test_labels_copied_from_one_template_page_become_per_page_chapter_labels() -> None:
    # case3: 'BIBLIOGRAPHY' on slides 4 and 6 (both the template's reference page), chapters 1 and 2.
    c = _two_chapter_contract("BIBLIOGRAPHY", "BIBLIOGRAPHY", same_source=False)
    c["sync_groups"] = [
        _label_group("sync_01", "BIBLIOGRAPHY", [(3, "s03_t00"), (5, "s05_t00")]),
        c["sync_groups"][2],
    ]
    c["slide_scenes"][2]["orig_p"] = 24
    c["slide_scenes"][4]["orig_p"] = 24
    tpl = build_spec_template(c)
    assert "sync_01" not in tpl["sync_groups"]
    s3, s5 = tpl["slides"]["3"]["slots"]["s03_t00"], tpl["slides"]["5"]["slots"]["s05_t00"]
    assert "第1章「研究背景」" in s3 and "本页标题的英文译名" in s3
    assert "第2章「研究方法」" in s5 and "本页标题的英文译名" in s5
    # Chrome (the school line on every page) stays one synced value.
    assert "sync_03" in tpl["sync_groups"]


def test_labels_at_one_spot_with_different_template_texts_get_each_page_chapter_name() -> None:
    # case2 (D122): '产品市场分析' on some pages, '资本运作方式' on others, same header row.
    c = _two_chapter_contract("产品市场分析", "资本运作方式", same_source=False)
    tpl = build_spec_template(c)
    assert "sync_01" not in tpl["sync_groups"] and "sync_02" not in tpl["sync_groups"]
    slots = {s: tpl["slides"][str(s)]["slots"][f"s0{s}_t00"] for s in (3, 4, 5, 6)}
    assert slots[3] == slots[4] == "研究背景"
    assert slots[5] == slots[6] == "研究方法"
    assert c["chapter_label_slots"]  # kept for a later rebuild / swap
    assert "sync_03" in tpl["sync_groups"]


def test_one_label_on_pages_of_different_template_pages_stays_synced() -> None:
    groups = [_label_group("sync_01", "PROJECT", [(3, "a"), (4, "b")])]
    lookup = {(3, "a"): _slot("a", "PROJECT", [10, 10, 80, 20], 12), (4, "b"): _slot("b", "PROJECT", [10, 10, 80, 20], 12)}
    scenes = {3: {"deck_name": "D", "orig_p": 5}, 4: {"deck_name": "D", "orig_p": 6}}
    assert dissolve_chapter_label_groups(groups, lookup, scenes) == {}


# ---- 2. a 2-character heading slot -----------------------------------------------------------------------------

def test_two_character_heading_taken_from_the_title_counts_when_the_cap_is_three() -> None:
    from openppt.outline import _title_found

    title = "末端配送的三大痛点"
    assert _title_found(title, "痛点", ["痛点"], 3)
    assert _title_found(title, "配送", ["配送"], 2)
    assert not _title_found(title, "优势", ["优势"], 3)  # not from the title
    assert not _title_found(title, "点痛", ["点痛"], 3)  # out of order
    assert not _title_found(title, "痛点", ["痛点"], 6)  # a 6-char slot holds a real short title


# ---- 3. value axes ---------------------------------------------------------------------------------------------

def test_new_bar_charts_start_their_value_axis_at_zero() -> None:
    from openppt.engines.charts_tables import build_standalone_chart_parts
    from openppt.ir import ChartSpec
    from openppt.palettes import get_palette

    pal = get_palette("neon_blue", mode="flagship_3d")
    for ct in ("bar", "cylinder_3d"):
        xml, _ = build_standalone_chart_parts(
            ChartSpec(chart_type=ct, categories=["A", "B", "C", "D"],
                      series=[{"name": "准确率", "values": [91.5, 94.2, 96.0, 97.8]}]),
            pal, "HarmonyOS Sans SC Medium",
        )
        root = ET.fromstring(xml)
        mins = root.findall(".//{http://schemas.openxmlformats.org/drawingml/2006/chart}valAx//"
                            "{http://schemas.openxmlformats.org/drawingml/2006/chart}min")
        assert mins and all(float(m.get("val")) == 0.0 for m in mins), ct
    radar, _ = build_standalone_chart_parts(
        ChartSpec(chart_type="radar", categories=["A", "B", "C", "D"], series=[{"name": "x", "values": [90, 88, 95, 92]}]),
        pal, "HarmonyOS Sans SC Medium",
    )
    assert b'<c:min val="0"' not in radar


def _chart_root(kind: str, scaling: str) -> ET._Element:
    c = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    return ET.fromstring(
        f'<c:chartSpace xmlns:c="{c}"><c:chart><c:plotArea><c:{kind}/>'
        f'<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/>{scaling}</c:scaling></c:valAx>'
        f'</c:plotArea></c:chart></c:chartSpace>'
    )


def test_in_place_chart_update_drops_template_axis_bounds_that_no_longer_fit() -> None:
    from openppt.rewriter.faithful_rewriter import fix_value_axis_scaling

    c = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
    # Template bounds 0..60 for new values 91.5..97.8: the max would clip every bar.
    root = _chart_root("barChart", '<c:max val="60"/><c:min val="0"/>')
    notes = fix_value_axis_scaling(root, [91.5, 94.2, 97.8])
    sc = root.find(f".//{c}valAx/{c}scaling")
    assert sc.find(f"{c}max") is None and notes
    assert float(sc.find(f"{c}min").get("val")) == 0.0
    # A template min of 80 on a bar chart lifts the bars off the axis: it goes back to 0.
    root = _chart_root("barChart", '<c:min val="80"/>')
    fix_value_axis_scaling(root, [91.5, 97.8])
    assert float(root.find(f".//{c}valAx/{c}scaling/{c}min").get("val")) == 0.0
    # Bounds that still fit stay; scatter charts are left alone.
    root = _chart_root("barChart", '<c:max val="100"/><c:min val="0"/>')
    assert fix_value_axis_scaling(root, [91.5, 97.8]) == []
    root = _chart_root("scatterChart", '<c:min val="80"/>')
    fix_value_axis_scaling(root, [91.5, 97.8])
    assert root.find(f".//{c}valAx/{c}scaling/{c}min").get("val") == "80"


# ---- 4. two header labels are not a tab strip ------------------------------------------------------------------

def test_a_badge_and_two_labels_are_not_restyled_as_nav_tabs() -> None:
    from openppt.assembler.shell_harmonizer import _style_nav_bar_group

    p = "http://schemas.openxmlformats.org/presentationml/2006/main"
    a = "http://schemas.openxmlformats.org/drawingml/2006/main"

    def sp(txt: str) -> str:
        return f'<p:sp><p:txBody><a:bodyPr/><a:p><a:r><a:rPr/><a:t>{txt}</a:t></a:r></a:p></p:txBody></p:sp>'

    grp = ET.fromstring(f'<p:grpSp xmlns:p="{p}" xmlns:a="{a}">{sp("03")}{sp("产品市场分析")}{sp("CLICK TO ADD YOUR TITLE")}</p:grpSp>')
    _style_nav_bar_group(grp, "", ["研究背景", "研究方法", "实验结果"], 0, title_subpath="s0",
                         tab_subpaths=["s1", "s2"])
    texts = ["".join(t.text or "" for t in s.iter(f"{{{a}}}t")) for s in grp]
    assert texts == ["03", "产品市场分析", "CLICK TO ADD YOUR TITLE"]


# ---- 5. number badges never wrap ------------------------------------------------------------------------------

def test_number_badges_get_no_wrap_and_text_boxes_keep_wrapping() -> None:
    from openppt.rewriter.faithful_rewriter import nowrap_number_badges

    p = "http://schemas.openxmlformats.org/presentationml/2006/main"
    a = "http://schemas.openxmlformats.org/drawingml/2006/main"

    def sp(txt: str, extra: str = "") -> str:
        return (f'<p:sp><p:txBody><a:bodyPr anchor="ctr"{extra}/><a:p><a:r><a:t>{txt}</a:t></a:r></a:p>'
                f'</p:txBody></p:sp>')

    vert = ' vert="eaVert"'
    shapes = sp("02") + sp("PART 03") + sp("四") + sp("研究背景与意义") + sp("2024") + sp("05", vert)
    root = ET.fromstring(f'<p:sld xmlns:p="{p}" xmlns:a="{a}"><p:cSld><p:spTree>{shapes}</p:spTree></p:cSld></p:sld>')
    assert nowrap_number_badges(root) == 3
    wraps = [bp.get("wrap") for bp in root.iter(f"{{{a}}}bodyPr")]
    assert wraps == ["none", "none", "none", None, None, None]


# ---- 6. plain dividers that look alike are not cloned dense pages ----------------------------------------------

def _noisy_png(path: Path, seed: int = 7) -> None:
    rng = np.random.default_rng(seed)
    Image.fromarray((rng.random((540, 960, 3)) * 255).astype("uint8")).save(path)


def test_photo_dividers_with_few_slots_are_not_flagged_and_dense_clones_get_swap_commands(tmp_path: Path) -> None:
    from openppt.critic.visual_qa import analyze_rendered_slides

    for i in (1, 2, 3, 4):
        _noisy_png(tmp_path / f"slide_{i:03d}.png", seed=7 if i in (2, 3) else i)
    scenes = [{"slide": 1, "target_scene": "cover"}, {"slide": 2, "target_scene": "section_divider"},
              {"slide": 3, "target_scene": "section_divider"}, {"slide": 4, "target_scene": "closing"}]

    def contract(n_slots: int) -> dict:
        return {"slide_scenes": scenes, "slides": [
            {"slide": s, "slots": [{"slot_id": f"s{s}_{k}"} for k in range(n_slots)]} for s in (1, 2, 3, 4)
        ]}

    light = analyze_rendered_slides(tmp_path, contract=contract(4))
    assert not [w for w in light["visual_qa_warnings"] if w["type"] == "cloned_dense_section_divider"]
    dense = analyze_rendered_slides(tmp_path, contract=contract(9))
    hits = [w for w in dense["visual_qa_warnings"] if w["type"] == "cloned_dense_section_divider"]
    assert hits and "swap-slide" in hits[0]["action"] and "--slide 2" in hits[0]["action"]


# ---- 7. swap-slide never hands back a page the slide already had -----------------------------------------------

def test_swap_history_pairs_read_every_earlier_page_of_the_slide() -> None:
    from openppt.scene_bank.scene_validator import _swap_history_pairs

    c = {"swap_history": {"12": [["D014", 12], ["D014", 5]], "3": [["D014", 3]]}}
    assert _swap_history_pairs(c, 12) == {("D014", 12), ("D014", 5)}
    assert _swap_history_pairs(c, 4) == set() and _swap_history_pairs({}, 12) == set()


# ---- 8. the scaffold is rebuilt once the outline is known ------------------------------------------------------

def test_outline_rebuild_renumbers_header_badges_without_dividers(tmp_path: Path) -> None:
    from openppt.cli import _apply_outline_to_scaffold

    slides = [{"slide": 1, "slots": [_slot("s01_t00", "封面标题", [200, 200, 560, 60], 40, "cover_title")]},
              {"slide": 2, "slots": [_slot("s02_t00", "目录", [100, 60, 200, 40], 32, "toc_fixed")]}]
    tpl_nums = {3: "03", 4: "03", 5: "04", 6: "04"}
    for s, num in tpl_nums.items():
        slides.append({"slide": s, "slots": [
            _slot(f"s0{s}_t00", num, [40, 22, 50, 40], 28, "section_num"),
            _slot(f"s0{s}_t01", "页面标题文字", [100, 26, 300, 36], 24, "content_title"),
            _slot(f"s0{s}_t02", "正文内容示例文字较长一些", [100, 140, 500, 200], 14, "card_body"),
        ]})
    slides.append({"slide": 7, "slots": [_slot("s07_t00", "谢谢", [300, 220, 360, 80], 54, "closing_title")]})
    scenes = ["cover", "toc", "market_charts", "pain_points", "process_workflow", "tech_architecture", "closing"]
    contract = {
        "mode": "flagship_3d", "slide_size_pt": [960, 540], "slides": slides, "sync_groups": [],
        "chapters": ["现状与痛点", "解决方案"],
        "slide_scenes": [{"slide": i, "target_scene": sc, "deck_name": "D122", "orig_p": i}
                         for i, sc in enumerate(scenes, start=1)],
    }
    before = build_spec_template(json.loads(json.dumps(contract)))
    assert before["slides"]["5"]["slots"]["s05_t00"] == "04"  # no chapter per slide yet: template number
    c_path, st_path = tmp_path / "contract.json", tmp_path / "spec_template.json"
    c_path.write_text(json.dumps(contract, ensure_ascii=False), encoding="utf-8")
    st_path.write_text(json.dumps(before, ensure_ascii=False), encoding="utf-8")
    outline = _outline(["现状与痛点", "解决方案"], [("cover", None), ("toc", None), ("market_charts", 1),
                                                   ("pain_points", 1), ("process_workflow", 2),
                                                   ("tech_architecture", 2), ("closing", None)])
    outline["topic"] = "智慧农业"
    (tmp_path / "outline.json").write_text(json.dumps(outline, ensure_ascii=False), encoding="utf-8")
    _c, spec, _fit = _apply_outline_to_scaffold(outline, tmp_path / "outline.json", c_path, st_path)
    got = {s: spec["slides"][str(s)]["slots"][f"s0{s}_t00"] for s in tpl_nums}
    assert got == {3: "01", 4: "01", 5: "02", 6: "02"}
    assert spec["slides"]["3"].get("_outline")  # the outline note is still attached
    assert json.loads(st_path.read_text(encoding="utf-8"))["slides"]["5"]["slots"]["s05_t00"] == "02"


# ---- 9. re-spliced parts keep short names --------------------------------------------------------------------

def test_a_part_copied_again_by_a_swap_does_not_stack_copy_tags() -> None:
    from openppt.assembler.ooxml_splicer import _clone_part_recursive

    src = {"ppt/charts/anc6_1_anc6_1_chart1.xml": b"<c/>", "ppt/charts/chart_anchor2.xml": b"<c/>"}
    dest: dict[str, bytes] = {}
    out = _clone_part_recursive("snap", src, {}, {}, "ppt/charts/anc6_1_anc6_1_chart1.xml", "anc6", dest, {}, {},
                                {}, [1])
    assert out == "ppt/charts/anc6_1_chart1.xml" and out in dest
    other = _clone_part_recursive("snap", src, {}, {}, "ppt/charts/chart_anchor2.xml", "anc7", dest, {}, {}, {}, [2])
    assert other == "ppt/charts/anc7_2_chart_anchor2.xml"

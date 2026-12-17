"""Unit tests for split single-character clusters, distribute/merge plans, XML group promotion, and slot semantic roles."""
from __future__ import annotations

from pathlib import Path
import re

from lxml import etree as ET
from pptx import Presentation
from pptx.util import Pt

from openppt.ooxml.package import A_NS, P_NS

try:
    from openppt.rewriter.char_clusters import (
        EMU_PER_PT,
        detect_char_clusters,
        expand_and_merge_cluster_in_slide_xml,
        resolve_cluster_rewrite_plan,
        set_shape_world_box_pt,
        strip_slot_template_prefix,
    )
    from openppt.rewriter.slot_contract import (
        ROLE_LABELS_ZH,
        _iter_tree_world,
        build_spec_template,
        extract_slot_contract,
    )
except ImportError:
    import sys
    import types

    _rw_pkg = types.ModuleType("openppt.rewriter")
    _rw_pkg.__path__ = [str(Path(__file__).resolve().parents[1] / "src" / "openppt" / "rewriter")]
    sys.modules["openppt.rewriter"] = _rw_pkg
    from openppt.rewriter.char_clusters import (
        EMU_PER_PT,
        detect_char_clusters,
        expand_and_merge_cluster_in_slide_xml,
        resolve_cluster_rewrite_plan,
        set_shape_world_box_pt,
        strip_slot_template_prefix,
    )
    from openppt.rewriter.slot_contract import (
        ROLE_LABELS_ZH,
        _iter_tree_world,
        build_spec_template,
        extract_slot_contract,
    )


def _new_widescreen_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    return prs


def _add_box(slide, x_pt: float, y_pt: float, w_pt: float, h_pt: float, text: str, font_pt: float, *, bold: bool = False):
    shp = slide.shapes.add_textbox(Pt(x_pt), Pt(y_pt), Pt(w_pt), Pt(h_pt))
    tf = shp.text_frame
    tf.text = text
    run = tf.paragraphs[0].runs[0]
    run.font.size = Pt(font_pt)
    run.font.bold = bold
    return shp


def test_cover_4box_split_title_spec_collapse_and_8char_merge(tmp_path: Path) -> None:
    """4-box split cover title [智][星][鸿][运] exposes 1 merged lead slot and merges 8-char title cleanly."""
    prs = _new_widescreen_prs()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    for i, ch in enumerate(["智", "星", "鸿", "运"]):
        _add_box(s1, 60.0 + i * 76.0, 150.0, 70.0, 82.0, ch, 56.0, bold=True)
    _add_box(s1, 60.0, 258.0, 380.0, 34.0, "城市低空经济全域数字底座", 18.0)
    _add_box(s1, 60.0, 322.0, 260.0, 24.0, "汇报团队：智能无人系统实验室", 12.0)

    # Add inner + closing slides so deck has realistic 3-slide structure
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    _add_box(s2, 50.0, 36.0, 320.0, 40.0, "核心架构总览", 24.0, bold=True)
    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    _add_box(s3, 220.0, 200.0, 520.0, 80.0, "感谢聆听", 48.0, bold=True)

    pptx_p = tmp_path / "cover_split.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    sl1 = contract["slides"][0]
    clusters = sl1["char_clusters"]
    assert len(clusters) == 1
    cl = clusters[0]
    assert cl["cluster_kind"] == "merged_title"
    assert cl["combined_text"] == "智星鸿运"
    assert cl["orientation"] == "horizontal"
    assert cl["member_slot_ids"] == ["s01_t00", "s01_t01", "s01_t02", "s01_t03"]
    assert cl["lead_slot_id"] == "s01_t00"
    assert cl["follower_slot_ids"] == ["s01_t01", "s01_t02", "s01_t03"]
    assert cl["recommended_max_chars"] == 10

    # Member slots carry cluster annotations
    by_sid = {s["slot_id"]: s for s in sl1["slots"]}
    assert by_sid["s01_t00"]["is_cluster_lead"] is True
    assert by_sid["s01_t00"]["is_cluster_follower"] is False
    assert by_sid["s01_t00"]["role_hint"] == "cover_title"
    for fid in ("s01_t01", "s01_t02", "s01_t03"):
        assert by_sid[fid]["is_cluster_lead"] is False
        assert by_sid[fid]["is_cluster_follower"] is True
        assert by_sid[fid]["cluster_id"] == cl["cluster_id"]

    # spec_template collapses 4 boxes into 1 lead slot and does NOT place followers in hide_slots
    spec_tpl = build_spec_template(contract)
    s1_tpl = spec_tpl["slides"]["1"]
    s1_slots = s1_tpl["slots"]
    assert "s01_t00" in s1_slots
    for fid in ("s01_t01", "s01_t02", "s01_t03"):
        assert fid not in s1_slots
        assert fid not in (s1_tpl.get("hide_slots") or [])
    assert "[封面主标题-自动合并4字框 | 1行<=10字] 智星鸿运" == s1_slots["s01_t00"]
    assert s1_slots["s01_t04"].startswith("[封面副标题 18pt | 1行<=")
    assert s1_slots["s01_t05"].startswith("[封面团队/元信息 12pt | 1行<=")

    # Resolve rewrite plan for 8-char project title "低空物流智能调度" with right-side 3D hero obstacle
    sp_boxes = {s["slot_id"]: tuple(float(v) for v in s["box_pt"]) for s in sl1["slots"]}
    right_hero_obstacle = [(560.0, 95.0, 340.0, 340.0)]
    hide_ids: set[str] = set()
    plan = resolve_cluster_rewrite_plan(
        clusters,
        {"s01_t00": "低空物流智能调度"},
        hide_ids,
        sp_boxes,
        slide_size_pt=(960.0, 540.0),
        obstacle_boxes=right_hero_obstacle,
    )
    assert plan["repeated_char_errors"] == []
    assert plan["auto_remove_slot_ids"] == {"s01_t01", "s01_t02", "s01_t03"}
    assert "s01_t00" in plan["merged_boxes_pt"]
    mx, my, mw, mh = plan["merged_boxes_pt"]["s01_t00"]
    orig_union_w = cl["union_box_pt"][2]
    assert mx == 60.0  # Preserves left alignment with subtitle
    assert mw > orig_union_w
    assert mx + mw <= 560.0 - 12.0 + 0.1  # Stops cleanly before right 3D hero cutout

    lead_spec = plan["slot_overrides"]["s01_t00"]
    assert isinstance(lead_spec, dict)
    assert lead_spec["t"] == "低空物流智能调度"
    assert 24.0 <= float(lead_spec["sz"]) < 56.0
    assert lead_spec["wrap"] is False
    assert lead_spec["algn"] == "l"


def test_cover_4box_split_title_exact_4char_distributes_per_box(tmp_path: Path) -> None:
    """Exact 4-char title '智航低空' distributes 1 char per original calligraphy box without removing followers."""
    prs = _new_widescreen_prs()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    for i, ch in enumerate(["智", "星", "鸿", "运"]):
        _add_box(s1, 60.0 + i * 76.0, 150.0, 70.0, 82.0, ch, 56.0, bold=True)
    pptx_p = tmp_path / "cover_4char.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    sl1 = contract["slides"][0]
    sp_boxes = {s["slot_id"]: tuple(float(v) for v in s["box_pt"]) for s in sl1["slots"]}
    plan = resolve_cluster_rewrite_plan(
        sl1["char_clusters"],
        {"s01_t00": "智航低空"},
        set(),
        sp_boxes,
    )
    assert plan["repeated_char_errors"] == []
    assert plan["auto_remove_slot_ids"] == set()
    assert plan["merged_boxes_pt"] == {}
    assert plan["slot_overrides"] == {
        "s01_t00": "智",
        "s01_t01": "航",
        "s01_t02": "低",
        "s01_t03": "空",
    }
    assert plan["cluster_actions"][0]["action"] == "distribute"


def test_split_cluster_repeated_identical_chars_flagged() -> None:
    """Filling '空','空','空','空' across 4 boxes or '空','空' on TOC [目][录] flags repeated_char_errors."""
    slots_cover = [
        {"slot_id": f"s01_t0{i}", "box_pt": [80.0 + i * 74.0, 160.0, 68.0, 76.0], "max_pt": 54.0, "text": ch}
        for i, ch in enumerate(["智", "星", "鸿", "运"])
    ]
    clusters = detect_char_clusters(slots_cover, slide_idx=1, total_slides=4, target_scene="cover")
    sp_boxes = {s["slot_id"]: tuple(s["box_pt"]) for s in slots_cover}

    plan_err = resolve_cluster_rewrite_plan(
        clusters,
        {"s01_t00": "空", "s01_t01": "空", "s01_t02": "空", "s01_t03": "空"},
        set(),
        sp_boxes,
    )
    assert len(plan_err["repeated_char_errors"]) == 1
    assert plan_err["repeated_char_errors"][0]["text"] == "空空空空"

    # Distinct single-char explicit per-box fill is respected without error
    plan_ok = resolve_cluster_rewrite_plan(
        clusters,
        {"s01_t00": "低", "s01_t01": "空", "s01_t02": "智", "s01_t03": "航"},
        set(),
        sp_boxes,
    )
    assert plan_ok["repeated_char_errors"] == []
    assert plan_ok["cluster_actions"][0]["action"] == "keep_per_box"

    # TOC [目]+[录] overwritten with "空"+"空" is also caught
    slots_toc = [
        {"slot_id": "s02_t00", "box_pt": [64.0, 170.0, 56.0, 60.0], "max_pt": 44.0, "text": "目"},
        {"slot_id": "s02_t01", "box_pt": [64.0, 240.0, 56.0, 60.0], "max_pt": 44.0, "text": "录"},
    ]
    toc_clusters = detect_char_clusters(slots_toc, slide_idx=2, total_slides=5, target_scene="toc")
    assert len(toc_clusters) == 1
    assert toc_clusters[0]["cluster_kind"] == "fixed_structural"
    toc_plan_err = resolve_cluster_rewrite_plan(
        toc_clusters,
        {"s02_t00": "空", "s02_t01": "空"},
        set(),
        {s["slot_id"]: tuple(s["box_pt"]) for s in slots_toc},
    )
    assert len(toc_plan_err["repeated_char_errors"]) == 1
    assert toc_plan_err["repeated_char_errors"][0]["text"] == "空空"


def test_toc_split_mulu_and_section_nums_prefilled_literally(tmp_path: Path) -> None:
    """TOC [目] + [录] + 'CONTENTS' + '01'..'PART 03' classify as toc_fixed/section_num and pre-fill literally."""
    prs = _new_widescreen_prs()
    # Slide 1: Cover
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    _add_box(s1, 60.0, 160.0, 460.0, 72.0, "智能无人系统总体方案", 44.0, bold=True)

    # Slide 2: TOC with vertical split [目][录], CONTENTS, 01, 02, PART 03, CH4, and chapter titles
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    _add_box(s2, 70.0, 160.0, 58.0, 62.0, "目", 42.0, bold=True)
    _add_box(s2, 70.0, 232.0, 58.0, 62.0, "录", 42.0, bold=True)
    _add_box(s2, 62.0, 308.0, 110.0, 24.0, "CONTENTS", 14.0, bold=True)
    _add_box(s2, 280.0, 130.0, 50.0, 36.0, "01", 22.0, bold=True)
    _add_box(s2, 340.0, 132.0, 220.0, 32.0, "研究背景与行业痛点", 18.0, bold=True)
    _add_box(s2, 280.0, 200.0, 50.0, 36.0, "02", 22.0, bold=True)
    _add_box(s2, 340.0, 202.0, 220.0, 32.0, "关键技术架构设计", 18.0, bold=True)
    _add_box(s2, 260.0, 270.0, 82.0, 32.0, "PART 03", 16.0, bold=True)
    _add_box(s2, 350.0, 270.0, 220.0, 32.0, "核心实验测试验证", 18.0, bold=True)
    _add_box(s2, 280.0, 340.0, 56.0, 32.0, "CH4", 16.0, bold=True)
    _add_box(s2, 350.0, 340.0, 220.0, 32.0, "产业落地与未来展望", 18.0, bold=True)

    # Slide 3: Content slide also containing "01" and "CONTENTS" to verify no cross-slide sync_group pollution
    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    _add_box(s3, 50.0, 34.0, 320.0, 38.0, "研究背景与核心挑战", 24.0, bold=True)
    _add_box(s3, 70.0, 150.0, 50.0, 36.0, "01", 22.0, bold=True)
    _add_box(s3, 130.0, 150.0, 200.0, 28.0, "多源异构感知融合", 16.0, bold=True)
    _add_box(s3, 130.0, 186.0, 260.0, 96.0, "通过毫米波雷达与视觉实时配准构建高精度三维占据栅格地图，显著降低复杂气象盲区。", 12.0)
    _add_box(s3, 520.0, 150.0, 140.0, 48.0, "99.4%", 32.0, bold=True)

    # Slide 4: Closing
    s4 = prs.slides.add_slide(prs.slide_layouts[6])
    _add_box(s4, 200.0, 180.0, 560.0, 190.0, "感谢聆听", 54.0, bold=True)

    pptx_p = tmp_path / "toc_and_roles.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    for forbidden_word in ("目录", "CONTENTS", "感谢", "感谢聆听"):
        assert forbidden_word not in contract["detected_donor_brands"]

    # Verify sync_groups do NOT contain toc_fixed or section_num
    synced_texts = {g["sample_text"] for g in contract["sync_groups"]}
    assert "01" not in synced_texts
    assert "目" not in synced_texts
    assert "录" not in synced_texts
    assert "CONTENTS" not in synced_texts

    sl2 = contract["slides"][1]
    role_by_txt = {s["text"]: s["role_hint"] for s in sl2["slots"]}
    assert role_by_txt["目"] == "toc_fixed"
    assert role_by_txt["录"] == "toc_fixed"
    assert role_by_txt["CONTENTS"] == "toc_fixed"
    assert role_by_txt["01"] == "section_num"
    assert role_by_txt["02"] == "section_num"
    assert role_by_txt["PART 03"] == "section_num"
    assert role_by_txt["CH4"] == "section_num"

    assert len(sl2["char_clusters"]) == 1
    assert sl2["char_clusters"][0]["cluster_kind"] == "fixed_structural"
    assert sl2["char_clusters"][0]["combined_text"] == "目录"
    assert sl2["char_clusters"][0]["orientation"] == "vertical"

    spec_tpl = build_spec_template(contract)
    s2_slots = spec_tpl["slides"]["2"]["slots"]
    sid_by_txt = {s["text"]: s["slot_id"] for s in sl2["slots"]}

    # Fixed structural slots and section numbers are pre-filled literally with NO [...] placeholder
    assert s2_slots[sid_by_txt["目"]] == "目"
    assert s2_slots[sid_by_txt["录"]] == "录"
    assert s2_slots[sid_by_txt["CONTENTS"]] == "CONTENTS"
    assert s2_slots[sid_by_txt["01"]] == "01"
    assert s2_slots[sid_by_txt["02"]] == "02"
    assert s2_slots[sid_by_txt["PART 03"]] == "PART 03"
    assert s2_slots[sid_by_txt["CH4"]] == "CH4"

    # Chapter titles on TOC slide get explicit 目录章节项 role + font size
    ch1_tpl = s2_slots[sid_by_txt["研究背景与行业痛点"]]
    assert ch1_tpl.startswith("[目录章节项 18pt | 1行<=")

    # Inner slide 3 slots get explicit semantic roles + font sizes
    sl3 = contract["slides"][2]
    s3_sid_by_txt = {s["text"]: s["slot_id"] for s in sl3["slots"]}
    s3_slots = spec_tpl["slides"]["3"]["slots"]
    assert s3_slots[s3_sid_by_txt["01"]] == "01"
    assert s3_slots[s3_sid_by_txt["研究背景与核心挑战"]].startswith("[页眉主标题 24pt | 1行<=")
    assert s3_slots[s3_sid_by_txt["多源异构感知融合"]].startswith("[模块小标题 16pt | 1行<=")
    assert re.match(r"^\[正文内容 12pt \| [2-6]行<=\d+字\] ", s3_slots[s3_sid_by_txt["通过毫米波雷达与视觉实时配准构建高精度三维占据栅格地图，显著降低复杂气象盲区。"]])
    assert s3_slots[s3_sid_by_txt["99.4%"]].startswith("[核心数据指标 32pt | 1行<=")


def test_tall_54pt_closing_hero_box_never_gets_multiline_body_budget(tmp_path: Path) -> None:
    """Tall 54pt closing hero box (h_pt > 54 * 2.25) gets 封底致谢主标语 single-line <=8-10字 cap, never multi-line."""
    prs = _new_widescreen_prs()
    for title in ("封面主标题项目", "目录", "核心技术方案"):
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        _add_box(sl, 60.0, 40.0, 360.0, 44.0, title, 28.0, bold=True)

    # Slide 4: Closing slide with a giant tall 54pt box (h=210pt >> 54*2.25=121.5pt) and verbose donor text
    s_close = prs.slides.add_slide(prs.slide_layouts[6])
    _add_box(
        s_close,
        180.0,
        150.0,
        600.0,
        210.0,
        "文字是您思想的提炼请在此处输入总结致谢标语",
        54.0,
        bold=True,
    )
    _add_box(s_close, 280.0, 390.0, 400.0, 32.0, "汇报人：智能系统课题组 | 2026", 16.0)

    pptx_p = tmp_path / "tall_closing.pptx"
    prs.save(pptx_p)

    contract = extract_slot_contract(pptx_p)
    sl4 = contract["slides"][3]
    assert sl4["slots"][0]["role_hint"] == "closing_title"
    assert sl4["slots"][1]["role_hint"] == "closing_subtitle"

    spec_tpl = build_spec_template(contract)
    s4_slots = spec_tpl["slides"]["4"]["slots"]
    hero_prompt = s4_slots["s04_t00"]
    sub_prompt = s4_slots["s04_t01"]

    assert hero_prompt.startswith("[封底致谢主标语 54pt-勿填长正文 | 1行<=")
    m_cap = re.search(r"1行<=(\d+)字\]", hero_prompt)
    assert m_cap is not None, hero_prompt
    cap_val = int(m_cap.group(1))
    assert 8 <= cap_val <= 10
    assert sub_prompt.startswith("[封底愿景/署名 16pt | 1行<=")

    # Verify strip_slot_template_prefix strips the new semantic prefix cleanly
    assert strip_slot_template_prefix(hero_prompt) == "文字是您思想的提炼请在此处输入总结致谢标语"
    assert set(ROLE_LABELS_ZH) >= {
        "cover_title",
        "cover_subtitle",
        "cover_meta",
        "toc_fixed",
        "toc_item",
        "section_num",
        "slide_title",
        "slide_kicker",
        "nav_tab",
        "card_title",
        "card_body",
        "kpi_value",
        "closing_title",
        "closing_subtitle",
        "footer",
    }


def test_set_shape_world_box_pt_direct_and_nested_grpsp_promotion() -> None:
    """Verify set_shape_world_box_pt maps inverse chOff/chExt inside wide grpSp and promotes out of tight grpSp."""
    def _pt(val: float) -> str:
        return str(int(round(val * EMU_PER_PT)))

    sld_xml = f"""
    <p:sld xmlns:p="{P_NS}" xmlns:a="{A_NS}">
      <p:cSld>
        <p:spTree>
          <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
          <p:grpSpPr/>
          <p:sp>
            <p:nvSpPr><p:cNvPr id="2" name="direct"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
            <p:spPr>
              <a:xfrm><a:off x="{_pt(60)}" y="{_pt(120)}"/><a:ext cx="{_pt(80)}" cy="{_pt(70)}"/></a:xfrm>
            </p:spPr>
            <p:txBody><a:bodyPr/><a:p><a:r><a:t>智</a:t></a:r></a:p></p:txBody>
          </p:sp>
          <p:grpSp>
            <p:nvGrpSpPr><p:cNvPr id="10" name="wide_grp"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
            <p:grpSpPr>
              <a:xfrm>
                <a:off x="{_pt(50)}" y="{_pt(100)}"/>
                <a:ext cx="{_pt(600)}" cy="{_pt(200)}"/>
                <a:chOff x="{_pt(100)}" y="{_pt(200)}"/>
                <a:chExt cx="{_pt(1200)}" cy="{_pt(400)}"/>
              </a:xfrm>
            </p:grpSpPr>
            <p:sp>
              <p:nvSpPr><p:cNvPr id="11" name="in_wide"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr>
                <a:xfrm><a:off x="{_pt(140)}" y="{_pt(240)}"/><a:ext cx="{_pt(120)}" cy="{_pt(100)}"/></a:xfrm>
              </p:spPr>
              <p:txBody><a:bodyPr/><a:p><a:r><a:t>星</a:t></a:r></a:p></p:txBody>
            </p:sp>
          </p:grpSp>
          <p:grpSp>
            <p:nvGrpSpPr><p:cNvPr id="20" name="tight_grp"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
            <p:grpSpPr>
              <a:xfrm>
                <a:off x="{_pt(80)}" y="{_pt(320)}"/>
                <a:ext cx="{_pt(160)}" cy="{_pt(80)}"/>
                <a:chOff x="0" y="0"/>
                <a:chExt cx="{_pt(160)}" cy="{_pt(80)}"/>
              </a:xfrm>
            </p:grpSpPr>
            <p:sp>
              <p:nvSpPr><p:cNvPr id="21" name="in_tight"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr>
                <a:xfrm><a:off x="0" y="0"/><a:ext cx="{_pt(72)}" cy="{_pt(80)}"/></a:xfrm>
              </p:spPr>
              <p:txBody><a:bodyPr/><a:p><a:r><a:t>鸿</a:t></a:r></a:p></p:txBody>
            </p:sp>
            <p:sp>
              <p:nvSpPr><p:cNvPr id="22" name="follower_in_tight"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr>
                <a:xfrm><a:off x="{_pt(88)}" y="0"/><a:ext cx="{_pt(72)}" cy="{_pt(80)}"/></a:xfrm>
              </p:spPr>
              <p:txBody><a:bodyPr/><a:p><a:r><a:t>运</a:t></a:r></a:p></p:txBody>
            </p:sp>
          </p:grpSp>
        </p:spTree>
      </p:cSld>
    </p:sld>
    """
    root = ET.fromstring(sld_xml.encode("utf-8"))
    sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree is not None

    by_name = {
        el.find(f".//{{{P_NS}}}cNvPr").get("name"): el
        for _ln, el, _bx in _iter_tree_world(sp_tree)
    }

    # 1. Direct child update
    assert set_shape_world_box_pt(by_name["direct"], (60.0, 120.0, 440.0, 86.0)) is True
    # 2. Child inside wide uniform-scaled group stays in group via exact inverse chOff/chExt mapping
    assert set_shape_world_box_pt(by_name["in_wide"], (90.0, 130.0, 380.0, 74.0)) is True
    assert by_name["in_wide"].getparent().tag.split("}")[-1] == "grpSp"

    # 3. Child inside tight group expanding to 480pt wide promotes to spTree; follower marked for removal
    sp_lookup = {"s01_t00": by_name["in_tight"], "s01_t01": by_name["follower_in_tight"]}
    sp_boxes = {"s01_t00": (80.0, 320.0, 72.0, 80.0), "s01_t01": (168.0, 320.0, 72.0, 80.0)}
    to_rm = expand_and_merge_cluster_in_slide_xml(
        {
            "merged_boxes_pt": {"s01_t00": (80.0, 320.0, 480.0, 88.0)},
            "slot_overrides": {"s01_t00": {"t": "低空物流智能调度\n全域协同引擎", "wrap": True}},
            "auto_remove_slot_ids": {"s01_t01"},
        },
        sp_lookup,
        sp_boxes,
    )
    assert to_rm == [by_name["follower_in_tight"]]
    assert by_name["in_tight"].getparent() is sp_tree
    for el_r in to_rm:
        p_el = el_r.getparent()
        if p_el is not None:
            p_el.remove(el_r)

    world_after = {
        el.find(f".//{{{P_NS}}}cNvPr").get("name"): bx
        for _ln, el, bx in _iter_tree_world(sp_tree)
    }
    assert world_after["direct"] == (60.0, 120.0, 440.0, 86.0)
    assert world_after["in_wide"] == (90.0, 130.0, 380.0, 74.0)
    assert world_after["in_tight"] == (80.0, 320.0, 480.0, 88.0)
    assert "follower_in_tight" not in world_after
    assert by_name["in_tight"].find(f".//{{{A_NS}}}normAutofit") is not None


def test_closing_4box_centered_split_and_intervening_text_guard() -> None:
    """Centered closing [携][手][共][进] expands symmetrically, hides followers on empty lead, and intervening text blocks false clustering."""
    closing_slots = [
        {"slot_id": f"s05_t0{i}", "box_pt": [300.0 + i * 94.0, 210.0, 78.0, 84.0], "max_pt": 52.0, "text": ch}
        for i, ch in enumerate(["携", "手", "共", "进"])
    ]
    clusters = detect_char_clusters(closing_slots, slide_idx=5, total_slides=5, target_scene="closing")
    assert len(clusters) == 1
    cl = clusters[0]
    assert cl["cluster_kind"] == "merged_title"
    assert cl["recommended_max_chars"] == 8

    # Check spec_template prompt on split closing cluster
    spec_tpl = build_spec_template({
        "slide_size_pt": [960.0, 540.0],
        "slide_scenes": [{"slide": 5, "target_scene": "closing"}],
        "slides": [{"slide": 5, "slots": closing_slots, "char_clusters": clusters}],
    })
    assert spec_tpl["slides"]["5"]["slots"] == {
        "s05_t00": "[封底致谢主标语-自动合并4字框-勿填长正文 | 1行<=8字] 携手共进"
    }

    # Centered merge keeps horizontal center around slide_w * 0.5 (480pt)
    sp_boxes = {s["slot_id"]: tuple(s["box_pt"]) for s in closing_slots}
    plan_ctr = resolve_cluster_rewrite_plan(
        clusters,
        {"s05_t00": "感谢各位专家评审指导"},
        set(),
        sp_boxes,
    )
    mx, _my, mw, _mh = plan_ctr["merged_boxes_pt"]["s05_t00"]
    assert abs((mx + mw * 0.5) - 480.0) <= 4.0
    assert plan_ctr["slot_overrides"]["s05_t00"]["algn"] == "ctr"

    # Very long title (>10.5 CJK units) splits into 2 balanced lines with wrap=True
    plan_2line = resolve_cluster_rewrite_plan(
        clusters,
        {"s05_t00": "新一代城市低空物流智能调度协同控制平台"},
        set(),
        sp_boxes,
    )
    ov_2line = plan_2line["slot_overrides"]["s05_t00"]
    assert "\n" in ov_2line["t"]
    assert ov_2line["wrap"] is True

    # Hiding lead slot propagates hide to all follower slots
    hide_set = {"s05_t00"}
    plan_hide = resolve_cluster_rewrite_plan(clusters, {}, hide_set, sp_boxes)
    assert hide_set == {"s05_t00", "s05_t01", "s05_t02", "s05_t03"}
    assert plan_hide["extra_hide_slot_ids"] == {"s05_t01", "s05_t02", "s05_t03"}

    # Separate single-char card badges with a multi-char card title sitting directly between them MUST NOT merge
    inner_card_slots = [
        {"slot_id": "s03_t00", "box_pt": [60.0, 200.0, 44.0, 44.0], "max_pt": 24.0, "text": "快"},
        {"slot_id": "s03_t01", "box_pt": [112.0, 206.0, 80.0, 30.0], "max_pt": 16.0, "text": "毫秒级响应"},
        {"slot_id": "s03_t02", "box_pt": [196.0, 200.0, 44.0, 44.0], "max_pt": 24.0, "text": "稳"},
    ]
    assert detect_char_clusters(inner_card_slots, slide_idx=3, total_slides=5) == []


def test_owned_files_contain_zero_middle_dots() -> None:
    """Hard rule verification: zero middle-dot characters in char_clusters.py, slot_contract.py, and this test file."""
    repo_root = Path(__file__).resolve().parents[1]
    owned = [
        repo_root / "src" / "openppt" / "rewriter" / "char_clusters.py",
        repo_root / "src" / "openppt" / "rewriter" / "slot_contract.py",
        Path(__file__).resolve(),
    ]
    bad_chars = (chr(0xB7), chr(0x30FB))
    for fp in owned:
        raw = fp.read_text(encoding="utf-8")
        for bc in bad_chars:
            assert bc not in raw, f"Forbidden middle dot {hex(ord(bc))} found in {fp}"

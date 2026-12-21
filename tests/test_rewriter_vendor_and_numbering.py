"""Rewriter: vendor-mark leak audit (privacy.vendor_lexicon) and engine-owned content numbering.

- Every vendor mark the template carried into the final deck is a hard leak with page, place, token and a fix line:
  shape text, table cells, chart text, shape names / alt text, layout / master decoration text and names, theme names.
  The same word in text the filler wrote (a real name, a photo credit) is a ``vendor_warnings`` entry, never hard.
- Template brands are forbidden however short when the filler kept them from the template (spec hints echo template
  text); unfilled fields ('<必填：…>', the scrub's 张三 / 示例团队 left as assembled) are ``must_fill_unfilled``.
- `enforce_numbering_in_specs` writes content badges and content-title prefixes from ``spec["numbering"]`` only;
  without it nothing changes, and TOC / divider numbers are never touched.
"""
from __future__ import annotations

import copy
from pathlib import Path
from typing import Any
import zipfile

from lxml import etree as ET
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Pt

from openppt.ooxml.package import A_NS, P_NS
from openppt.rewriter.faithful_rewriter import (
    _scrub_master_watermarks,
    audit_faithful_pptx,
    deck_template_lines,
    enforce_numbering_in_specs,
    rewrite_deck_in_place,
)
from openppt.rewriter.slot_contract import extract_slot_contract


# ---------------------------------------------------------------- deck helpers

def _new_deck() -> Any:
    prs = Presentation()
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    return prs


def _text(slide: Any, text: str, x: float, y: float, w: float, h: float, pt: float) -> Any:
    box = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    box.text_frame.text = text
    for para in box.text_frame.paragraphs:
        for run in para.runs:
            run.font.size = Pt(pt)
    return box


def _texts(path: Path) -> dict[int, list[str]]:
    prs = Presentation(str(path))
    out: dict[int, list[str]] = {}
    for i, s in enumerate(prs.slides, start=1):
        out[i] = [sh.text_frame.text for sh in s.shapes if sh.has_text_frame and sh.text_frame.text.strip()]
    return out


def _patch_zip(path: Path, edits: dict[str, Any]) -> None:
    """Rewrite parts of a saved pptx: ``edits[part] = fn(root) -> None`` (mutates the parsed part)."""
    with zipfile.ZipFile(str(path)) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    for name, fn in edits.items():
        root = ET.fromstring(parts[name])
        fn(root)
        parts[name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    with zipfile.ZipFile(str(path), "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in parts.items():
            z.writestr(n, b)


def _layout_of_slide(path: Path, slide_no: int = 1) -> str:
    with zipfile.ZipFile(str(path)) as z:
        rels = ET.fromstring(z.read(f"ppt/slides/_rels/slide{slide_no}.xml.rels"))
    for r in rels:
        if (r.get("Type") or "").endswith("/slideLayout"):
            return "ppt/slideLayouts/" + r.get("Target").split("/")[-1]
    raise AssertionError("slide has no layout")


def _add_layout_textbox(text: str, name: str = "TextBox 99"):
    def fn(root: ET._Element) -> None:
        tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        sp = ET.SubElement(tree, f"{{{P_NS}}}sp")
        nv = ET.SubElement(sp, f"{{{P_NS}}}nvSpPr")
        ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id="99", name=name)
        ET.SubElement(ET.SubElement(nv, f"{{{P_NS}}}cNvSpPr"), f"{{{A_NS}}}spLocks")
        ET.SubElement(nv, f"{{{P_NS}}}nvPr")
        sp_pr = ET.SubElement(sp, f"{{{P_NS}}}spPr")
        xf = ET.SubElement(sp_pr, f"{{{A_NS}}}xfrm")
        ET.SubElement(xf, f"{{{A_NS}}}off", x="9000000", y="6000000")
        ET.SubElement(xf, f"{{{A_NS}}}ext", cx="2000000", cy="300000")
        tx = ET.SubElement(sp, f"{{{P_NS}}}txBody")
        ET.SubElement(tx, f"{{{A_NS}}}bodyPr")
        p = ET.SubElement(tx, f"{{{A_NS}}}p")
        ET.SubElement(ET.SubElement(p, f"{{{A_NS}}}r"), f"{{{A_NS}}}t").text = text
    return fn


def _leaks(audit: dict[str, Any], where: str | None = None) -> list[dict[str, Any]]:
    return [lk for lk in audit["leaks"] if where is None or lk.get("where") == where]


# ---------------------------------------------------------------- vendor leak audit

def test_vendor_marks_in_text_table_chart_and_names_are_hard_leaks(tmp_path: Path) -> None:
    prs = _new_deck()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    _text(s1, "智能巡检系统研究", 120, 200, 720, 60, 40)
    _text(s1, "主讲人：慧灵", 380, 300, 200, 30, 18)
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    _text(s2, "实验数据", 50, 30, 600, 48, 28)
    tbl = s2.shapes.add_table(2, 2, Pt(60), Pt(120), Pt(400), Pt(80)).table
    tbl.cell(0, 0).text = "指标"
    tbl.cell(0, 1).text = "数值"
    tbl.cell(1, 0).text = "半刻不晚团队"
    tbl.cell(1, 1).text = "12"
    cd = CategoryChartData()
    cd.categories = ["一季度", "大橘PPT"]
    cd.add_series("销量", (1.0, 2.0))
    s2.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(500), Pt(120), Pt(400), Pt(300), cd)
    pic_like = _text(s2, "装饰", 60, 400, 100, 30, 12)
    pic_like.name = "旁门左道出品"
    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    _text(s3, "智慧灵活的调度策略", 50, 30, 600, 48, 28)  # 智慧灵… is an ordinary word, never a vendor
    p = tmp_path / "vendor.pptx"
    prs.save(str(p))

    audit = audit_faithful_pptx(p)
    text = _leaks(audit, "text")
    assert [(lk["slide"], lk["token"]) for lk in text] == [(1, "慧灵")]
    assert "第1页" in text[0]["fix"] and "主讲人：慧灵" in text[0]["fix"]
    table = _leaks(audit, "table")
    assert [(lk["slide"], lk["token"]) for lk in table] == [(2, "半刻不晚")]
    assert "表格" in table[0]["fix"]
    chart = _leaks(audit, "chart")
    assert [(lk["slide"], lk["token"]) for lk in chart] == [(2, "大橘PPT")]
    names = _leaks(audit, "shape_name")
    assert [(lk["slide"], lk["sample"]) for lk in names] == [(2, "旁门左道出品")]
    assert "openppt sanitize" in names[0]["fix"]
    assert all(lk["slide"] != 3 for lk in audit["leaks"])
    assert audit["hard_issues"] >= len(audit["leaks"]) == 4
    # Back-compat: the scorer and CLI read "pattern" and "slide".
    assert all(lk["pattern"] == lk["token"] for lk in audit["leaks"])


def test_layout_master_and_theme_vendor_marks_are_reported(tmp_path: Path) -> None:
    prs = _new_deck()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    _text(s1, "智能巡检系统研究", 120, 200, 720, 60, 40)
    p = tmp_path / "layout.pptx"
    prs.save(str(p))
    lay = _layout_of_slide(p)

    def theme_name(root: ET._Element) -> None:
        root.set("name", "8_51PPT模板网 www.51pptmoban.com")

    _patch_zip(p, {
        lay: _add_layout_textbox("大宇PPT 出品", name="公众号：康帅PPT16"),
        "ppt/theme/theme1.xml": theme_name,
    })
    audit = audit_faithful_pptx(p)
    lt = _leaks(audit, "layout_text")
    assert len(lt) == 1 and lt[0]["slide"] == 1 and lt[0]["part"] == lay and "大宇" in lt[0]["token"]
    assert "第1页用的就是它" in lt[0]["fix"]
    ln = _leaks(audit, "layout_name")
    assert len(ln) == 1 and ln[0]["sample"].startswith("公众号")
    th = _leaks(audit, "theme_name")
    assert len(th) == 1 and th[0]["slide"] is None and "51PPT" in th[0]["sample"]


def test_master_scrub_removes_vendor_signature_decoration(tmp_path: Path) -> None:
    prs = _new_deck()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    _text(s1, "智能巡检系统研究", 120, 200, 720, 60, 40)
    p = tmp_path / "scrub.pptx"
    prs.save(str(p))
    lay = _layout_of_slide(p)
    _patch_zip(p, {lay: _add_layout_textbox("制作PPT就找柒惟")})
    with zipfile.ZipFile(str(p)) as z:
        zmap = {n: z.read(n) for n in z.namelist()}
    before = {n: b for n, b in zmap.items() if n != lay}
    assert _scrub_master_watermarks(zmap) == 1
    assert "制作PPT就找柒惟".encode("utf-8") not in zmap[lay]
    assert all(zmap[n] == b for n, b in before.items())  # placeholders and clean layouts untouched


def test_short_template_brand_is_forbidden_even_when_filler_wrote_it(tmp_path: Path) -> None:
    prs = _new_deck()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    _text(s1, "蓝海科技年度汇报", 120, 200, 720, 60, 40)
    _text(s1, "汇报人：张三", 380, 300, 200, 30, 18)
    src = tmp_path / "brand.pptx"
    prs.save(str(src))
    contract = extract_slot_contract(src)
    contract["detected_donor_brands"] = ["蓝海", "logo:Picture 3"]
    title_id = next(x["slot_id"] for x in contract["slides"][0]["slots"] if x["text"].startswith("蓝海"))
    res = rewrite_deck_in_place(
        src,
        {"contract": contract, "slides": {"1": {"slots": {title_id: "蓝海科技智能巡检年度汇报"}}}},
        tmp_path / "out.pptx",
    )
    toks = [(lk["slide"], lk["token"]) for lk in res["audit"]["leaks"]]
    assert (1, "蓝海") in toks
    assert all(not str(t).startswith("logo:") for _s, t in toks)


def test_template_signature_line_is_forbidden_for_bank_templates_only(tmp_path: Path) -> None:
    # A loose advert phrase is no vendor token by itself; it is forbidden because the bank template carried it.
    prs = _new_deck()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    _text(s1, "版权声明，PPT模板", 120, 200, 720, 60, 40)
    p = tmp_path / "sig.pptx"
    prs.save(str(p))
    contract = {"slides": [{"slide": 1, "slots": [{"slot_id": "s01_t00", "text": "版权声明，PPT模板"}]}]}
    hit = audit_faithful_pptx(p, contract=contract)
    assert [(lk["slide"], lk["token"]) for lk in hit["leaks"]] == [(1, "版权声明，PPT模板")]
    own = audit_faithful_pptx(p, contract={**contract, "custom_user_template": True})
    assert own["leaks"] == []


def test_vendor_and_pattern_hits_are_not_double_counted(tmp_path: Path) -> None:
    prs = _new_deck()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    _text(s1, "欢迎使用慧灵办公模板", 120, 200, 720, 60, 40)
    p = tmp_path / "dup.pptx"
    prs.save(str(p))
    audit = audit_faithful_pptx(p)
    assert len(audit["leaks"]) == 1 and audit["leaks"][0]["token"] == "慧灵"


# ---------------------------------------------------------------- review R2: only template-origin marks are leaks

def _one_slide_deck(path: Path, lines: list[str]) -> Path:
    prs = _new_deck()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    for i, t in enumerate(lines):
        _text(s1, t, 60, 40 + 50 * i, 700, 40, 18)
    prs.save(str(path))
    return path


def _deck_lines(path: Path) -> list[str]:
    with zipfile.ZipFile(str(path)) as z:
        return deck_template_lines({n: z.read(n) for n in z.namelist()})


def test_filler_written_vendor_like_words_are_warnings_never_leaks(tmp_path: Path) -> None:
    tpl = _one_slide_deck(tmp_path / "tpl.pptx", ["公众号：熊猫办公PPT", "本模板由慧灵办公设计", "研究背景"])
    fin = _one_slide_deck(tmp_path / "fin.pptx", [
        "公众号：熊猫办公PPT",  # left as the template had it
        "本模板由慧灵办公设计，内容为课题汇报",  # the filler kept the template's sentence and added to it
        "合作伙伴：熊猫办公",  # the filler's own words
        "汇报人：陈慧灵",  # a real name: not a vendor mark at all
        "图片来源：视觉中国",  # a photo credit
    ])
    audit = audit_faithful_pptx(fin, template_texts=_deck_lines(tpl))
    assert sorted(lk["sample"] for lk in audit["leaks"]) == ["公众号：熊猫办公PPT", "本模板由慧灵办公设计，内容为课题汇报"]
    warns = audit["vendor_warnings"]
    assert [(w["slide"], w["token"], w["sample"]) for w in warns] == [(1, "熊猫办公", "合作伙伴：熊猫办公")]
    assert warns[0]["severity"] == "warning" and "保留" in warns[0]["fix"]
    assert audit["must_fill_unfilled"] == []
    # warnings never count as hard issues and never become layout warnings (no forced review loop)
    without_warn = audit_faithful_pptx(
        _one_slide_deck(tmp_path / "fin2.pptx", ["公众号：熊猫办公PPT", "本模板由慧灵办公设计，内容为课题汇报"]),
        template_texts=_deck_lines(tpl),
    )
    assert audit["hard_issues"] == without_warn["hard_issues"]
    assert not any(w.get("type") == "vendor_like_text" for w in audit["layout_warnings"])
    # without any template text every mark still counts (nothing tells the filler's words apart)
    blind = audit_faithful_pptx(fin)
    assert len(blind["leaks"]) == 3 and blind["vendor_warnings"] == []


def test_template_brand_written_by_the_user_is_a_warning(tmp_path: Path) -> None:
    tpl = _one_slide_deck(tmp_path / "tpl.pptx", ["广西民族大学 2024届毕业答辩", "汇报人：XXX"])
    contract = {"slides": [{"slide": 1, "slots": [{"slot_id": "s01_t00", "text": "广西民族大学 2024届毕业答辩"}]}],
                "detected_donor_brands": ["广西民族大学"]}
    kept = _one_slide_deck(tmp_path / "kept.pptx", ["广西民族大学 2025届毕业答辩", "汇报人：李明"])
    audit = audit_faithful_pptx(kept, contract=contract, extra_forbidden=["广西民族大学"], template_texts=_deck_lines(tpl))
    assert [(lk["slide"], lk["token"]) for lk in audit["leaks"]] == [(1, "广西民族大学")]  # the template's line, kept
    assert audit["leaks"][0]["sample"].startswith("广西民族大学 2025届")
    own = _one_slide_deck(tmp_path / "own.pptx", ["智能巡检系统研究", "毕业院校：广西民族大学"])
    audit = audit_faithful_pptx(own, contract=contract, extra_forbidden=["广西民族大学"], template_texts=_deck_lines(tpl))
    assert audit["leaks"] == []  # the user really studied there
    assert [w["sample"] for w in audit["vendor_warnings"]] == ["毕业院校：广西民族大学"]


def test_rewrite_keeps_users_name_and_credit_deliverable(tmp_path: Path) -> None:
    prs = _new_deck()
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    _text(s1, "智能巡检系统研究", 120, 150, 720, 60, 40)
    _text(s1, "汇报人：XXX", 380, 260, 300, 30, 18)
    _text(s1, "图片说明文字", 380, 320, 300, 30, 14)
    src = tmp_path / "assembled.pptx"
    prs.save(str(src))
    contract = extract_slot_contract(src)
    ids = {x["text"]: x["slot_id"] for x in contract["slides"][0]["slots"]}
    res = rewrite_deck_in_place(
        src,
        {"contract": contract, "slides": {"1": {"slots": {
            ids["智能巡检系统研究"]: "国潮品牌年度复盘", ids["汇报人：XXX"]: "汇报人：陈慧灵",
            ids["图片说明文字"]: "图片来源：视觉中国",
        }}}},
        tmp_path / "out.pptx",
    )
    audit = res["audit"]
    assert audit["leaks"] == [] and audit["must_fill_unfilled"] == []
    assert any("陈慧灵" in t for t in _texts(tmp_path / "out.pptx")[1])


# ---------------------------------------------------------------- review R5 / B7: unfilled fields are hard

def test_must_fill_marker_is_hard_without_spec_or_contract(tmp_path: Path) -> None:
    p = _one_slide_deck(tmp_path / "marker.pptx", ["汇报人：<必填：汇报人>", "研究背景"])
    audit = audit_faithful_pptx(p, extra_forbidden=["<必填："])
    mf = audit["must_fill_unfilled"]
    assert [(m["slide"], m["code"], m["token"]) for m in mf] == [(1, "must_fill_unfilled", "<必填：")]
    assert mf[0]["fix"].startswith("第1页「汇报人：<必填：汇报人>」还没填，换成你的内容")
    assert audit["leaks"] == []  # one defect, one item: not also a template_text_leak
    assert audit["hard_issues"] >= 1


def test_scrubbed_fictional_values_left_unfilled_are_hard(tmp_path: Path) -> None:
    # What the assemble-time scrub leaves in place of a vendor value (review R5: D061 / D014 / D025).
    tpl_lines = ["主讲人：张三", "公司名称：示例团队", "创始人张三带队实地走访下沉乡村基层", "研究背景"]
    src = _one_slide_deck(tmp_path / "assembled.pptx", tpl_lines)
    contract = extract_slot_contract(src)
    ids = {x["text"]: x["slot_id"] for x in contract["slides"][0]["slots"]}
    # the filler fills only the title; one other line keeps the template's 张三 with a rewritten tail
    res = rewrite_deck_in_place(
        src,
        {"contract": contract, "slides": {"1": {"slots": {
            ids["研究背景"]: "我们采访了张三和李四",  # the user's own case names: content
            ids["创始人张三带队实地走访下沉乡村基层"]: "创始人张三带队走访三个县",
        }}}},
        tmp_path / "out.pptx",
    )
    mf = res["audit"]["must_fill_unfilled"]
    assert sorted((m["slide"], m["token"], m["sample"]) for m in mf) == [
        (1, "张三", "主讲人：张三"), (1, "张三", "创始人张三带队走访三个县"), (1, "示例团队", "公司名称：示例团队"),
    ]
    assert all(m["fix"].startswith(f"第1页「{m['sample']}」还没填，换成你的内容") for m in mf)
    assert res["audit"]["hard_issues"] >= 3


def test_fictional_value_outside_every_slot_does_not_block(tmp_path: Path) -> None:
    # A stand-in on a decoration the spec cannot reach has no fix the filler could apply: not a hard item.
    deck = _one_slide_deck(tmp_path / "deco.pptx", ["智能巡检系统研究", "设计：张三"])
    contract = {"slides": [{"slide": 1, "slots": [{"slot_id": "s01_t00", "text": "智能巡检系统研究"}]}]}
    assert audit_faithful_pptx(deck, contract=contract, template_texts=_deck_lines(deck))["must_fill_unfilled"] == []
    # without a contract every template line counts
    mf = audit_faithful_pptx(deck, template_texts=_deck_lines(deck))["must_fill_unfilled"]
    assert [m["sample"] for m in mf] == ["设计：张三"]


# ---------------------------------------------------------------- numbering: synthetic contract

def _slot(sid: str, text: str, box: list[float], pt: float, role: str = "card_body") -> dict[str, Any]:
    return {"slot_id": sid, "text": text, "box_pt": box, "max_pt": pt, "role_hint": role}


def _content_slide(n: int, title: str, badge: str | None = "二") -> dict[str, Any]:
    slots = [_slot(f"s{n:02d}_t01", title, [76.6, 16.5, 241.7, 46.0], 32.0, "slide_title")]
    if badge is not None:
        slots.insert(0, _slot(f"s{n:02d}_t00", badge, [-11.5, 16.4, 113.7, 46.0], 32.0, "single_char"))
    slots.append(_slot(f"s{n:02d}_t02", "正文示例文字，说明本页的研究内容与结论。", [53.3, 111.9, 700.0, 114.4], 18.0))
    return {"slide": n, "slots": slots}


def _contract_with(scenes: list[str], titles: dict[int, str], badge: str | None = "二") -> dict[str, Any]:
    slides: list[dict[str, Any]] = []
    for i, sc in enumerate(scenes, start=1):
        if sc in ("cover", "toc", "section_divider", "closing"):
            slides.append({"slide": i, "slots": [_slot(f"s{i:02d}_t00", "01", [140, 170, 200, 150], 110.0, "section_num"),
                                                 _slot(f"s{i:02d}_t01", "章节标题", [380, 220, 420, 60], 40.0, "slide_title")]})
        else:
            slides.append(_content_slide(i, titles.get(i, "页面标题"), badge))
    return {
        "slide_size_pt": [960.0, 540.0],
        "slides": slides,
        "slide_scenes": [{"slide": i, "target_scene": sc} for i, sc in enumerate(scenes, start=1)],
        "chapters": ["研究背景", "材料设计", "工艺路线", "性能验证", "总结展望"],
    }


SCENES = ["cover", "toc", "section_divider", "pain_points", "section_divider", "data_chart",
          "section_divider", "process_flow", "closing"]
CHAPTERS = {"3": 1, "4": 1, "5": 2, "6": 2, "7": 3, "8": 3}


def test_without_numbering_block_nothing_changes() -> None:
    contract = _contract_with(SCENES, {})
    specs = {4: {"slots": {"s04_t00": "二", "s04_t01": "02.研究背景"}}}
    before = copy.deepcopy(specs)
    assert enforce_numbering_in_specs(specs, None, contract) == []
    assert enforce_numbering_in_specs(specs, {"style": "arabic"}, contract) == []
    assert specs == before


def test_badges_follow_the_chapter_even_when_filler_left_or_omitted_them() -> None:
    contract = _contract_with(SCENES, {4: "个人业绩情况", 6: "个人业绩情况", 8: "个人业绩情况"})
    specs: dict[int, dict[str, Any]] = {
        4: {"slots": {"s04_t00": "二"}},
        6: {"slots": {"s06_t00": {"t": "二", "col": "#FFFFFF"}}},
        8: {"slots": {}},  # filler left the badge out
        3: {"slots": {"s03_t00": "05"}},  # divider number: owned by the spec builder
    }
    changes = enforce_numbering_in_specs(specs, {"style": "cn", "chapter_by_slide": CHAPTERS}, contract)
    assert specs[4]["slots"]["s04_t00"] == "一"
    assert specs[6]["slots"]["s06_t00"] == {"t": "二", "col": "#FFFFFF"}  # chapter 2: already right
    assert specs[8]["slots"]["s08_t00"] == "三"
    assert specs[3]["slots"]["s03_t00"] == "05"
    assert {(c["slide"], c["kind"]) for c in changes} == {(4, "badge"), (8, "badge")}


def test_badge_hidden_by_filler_stays_hidden() -> None:
    contract = _contract_with(SCENES, {})
    specs = {4: {"slots": {"s04_t00": ""}}, 6: {"hide_slots": ["s06_t00"], "slots": {}}}
    enforce_numbering_in_specs(specs, {"chapter_by_slide": CHAPTERS}, contract)
    assert specs[4]["slots"]["s04_t00"] == ""
    assert "s06_t00" not in specs[6]["slots"]


def test_title_prefixes_become_uniform_under_chapter_policy() -> None:
    contract = _contract_with(SCENES, {4: "01.XXXXX", 6: "02.XXXXX", 8: "03.XXXXX"}, badge=None)
    specs = {
        4: {"slots": {"s04_t01": "02.研究现状"}},  # wrong number typed by the filler
        6: {"slots": {"s06_t01": {"t": "材料体系", "sz": 28}}},  # no number
        8: {"slots": {"s08_t01": ["三、工艺参数", "第二行"]}},  # other family naming this chapter, list value
        3: {"slots": {"s03_t01": "研究背景"}},  # divider title: untouched
    }
    numbering = {"style": "arabic", "title_prefix_policy": "chapter", "chapter_by_slide": CHAPTERS, "n_chapters": 5}
    enforce_numbering_in_specs(specs, numbering, contract)
    assert specs[4]["slots"]["s04_t01"] == "01.研究现状"
    assert specs[6]["slots"]["s06_t01"] == {"t": "02.材料体系", "sz": 28}
    assert specs[8]["slots"]["s08_t01"] == ["03.工艺参数", "第二行"]
    assert specs[3]["slots"]["s03_t01"] == "研究背景"


def test_title_numbers_that_are_content_are_never_stripped() -> None:
    # review R4: a number of another kind, or another style with another value, is the filler's content.
    contract = _contract_with(SCENES, {4: "02.活动背景介绍", 6: "02.活动背景介绍", 8: "02.活动背景介绍"}, badge=None)
    specs = {
        4: {"slots": {"s04_t01": "3.8妇女节活动策划"}},  # d.d on a chapter-kind slot: a date
        6: {"slots": {"s06_t01": "一、二、三产业融合发展"}},  # an enumeration
        8: {"slots": {"s08_t01": "五、工艺参数"}},  # other style, value is not this page's chapter (3)
    }
    numbering = {"style": "arabic", "title_prefix_policy": "chapter", "chapter_by_slide": CHAPTERS, "n_chapters": 5}
    enforce_numbering_in_specs(specs, numbering, contract)
    assert specs[4]["slots"]["s04_t01"] == "01.3.8妇女节活动策划"
    assert specs[6]["slots"]["s06_t01"] == "02.一、二、三产业融合发展"
    assert specs[8]["slots"]["s08_t01"] == "03.五、工艺参数"

    for title in ("2.14情人节营销复盘", "3.15晚会舆情分析"):
        specs = {6: {"slots": {"s06_t01": title}}}
        enforce_numbering_in_specs(specs, numbering, contract)
        assert specs[6]["slots"]["s06_t01"] == "02." + title

    # chapter_section deck: a glued d.d must name this very section; a spaced one in the deck's style is a prefix
    scenes = ["cover", "section_divider", "pain_points", "data_chart", "closing"]
    contract2 = _contract_with(scenes, {3: "2.1 XXXX", 4: "2.2 XXXX"}, badge=None)
    specs2 = {3: {"slots": {"s03_t01": "2.14情人节营销复盘"}}, 4: {"slots": {"s04_t01": "2.5 技术路线"}}}
    enforce_numbering_in_specs(
        specs2, {"title_prefix_policy": "chapter_section", "chapter_by_slide": {"2": 2, "3": 2, "4": 2}}, contract2
    )
    assert specs2[3]["slots"]["s03_t01"] == "2.1 2.14情人节营销复盘"
    assert specs2[4]["slots"]["s04_t01"] == "2.2 技术路线"


def test_title_policy_none_strips_template_prefix_and_keeps_quantities() -> None:
    contract = _contract_with(SCENES, {4: "01.XXXXX", 6: "页面标题", 8: "页面标题"}, badge=None)
    specs = {
        4: {"slots": {"s04_t01": "01.研究现状"}},
        6: {"slots": {"s06_t01": "1.5倍性能提升"}},
        8: {"slots": {"s08_t01": "3.5亿用户覆盖"}},
    }
    enforce_numbering_in_specs(specs, {"title_prefix_policy": "none", "chapter_by_slide": CHAPTERS}, contract)
    assert specs[4]["slots"]["s04_t01"] == "研究现状"
    assert specs[6]["slots"]["s06_t01"] == "1.5倍性能提升"
    assert specs[8]["slots"]["s08_t01"] == "3.5亿用户覆盖"


def test_cn_family_and_chapter_section_policies() -> None:
    contract = _contract_with(SCENES, {4: "一、XXXX", 6: "二、XXXX", 8: "三、XXXX"}, badge=None)
    specs = {4: {"slots": {"s04_t01": "研究现状"}}, 6: {"slots": {"s06_t01": "二、材料体系"}}}
    enforce_numbering_in_specs(specs, {"style": "cn", "title_prefix_policy": "chapter", "chapter_by_slide": CHAPTERS},
                               contract)
    assert specs[4]["slots"]["s04_t01"] == "一、研究现状"
    assert specs[6]["slots"]["s06_t01"] == "二、材料体系"

    scenes = ["cover", "section_divider", "pain_points", "data_chart", "closing"]
    contract2 = _contract_with(scenes, {3: "1.1 XXXX", 4: "1.2 XXXX"}, badge=None)
    specs2 = {3: {"slots": {"s03_t01": "研究现状"}}, 4: {"slots": {"s04_t01": "2.1 技术路线"}}}
    enforce_numbering_in_specs(
        specs2, {"title_prefix_policy": "chapter_section", "chapter_by_slide": {"2": 1, "3": 1, "4": 1}}, contract2
    )
    assert specs2[3]["slots"]["s03_t01"] == "1.1 研究现状"
    assert specs2[4]["slots"]["s04_t01"] == "1.2 技术路线"


def test_unfilled_title_is_left_for_the_audit_and_slide_override_wins() -> None:
    contract = _contract_with(SCENES, {4: "01.XXXXX", 6: "02.XXXXX", 8: "03.XXXXX"}, badge=None)
    specs = {4: {"slots": {}}, 6: {"chapter": 3, "slots": {"s06_t01": "材料体系"}}}
    enforce_numbering_in_specs(specs, {"title_prefix_policy": "chapter", "chapter_by_slide": CHAPTERS}, contract)
    assert "s04_t01" not in specs[4]["slots"]
    assert specs[6]["slots"]["s06_t01"] == "03.材料体系"


def test_layered_twin_copy_gets_the_same_title() -> None:
    contract = _contract_with(SCENES, {4: "01.XXXXX", 6: "02.XXXXX", 8: "03.XXXXX"}, badge=None)
    contract["slides"][3]["slots"].append(_slot("s04_t03", "01.XXXXX", [77.6, 17.5, 241.7, 46.0], 32.0, "card_body"))
    contract["sync_groups"] = [{"group_id": "tw1", "kind": "layered_twin",
                                "occurrences": [{"slide": 4, "slot_id": "s04_t01"}, {"slide": 4, "slot_id": "s04_t03"}]}]
    specs = {4: {"slots": {"s04_t01": {"t": "研究现状", "col": "#FFFFFF"}, "s04_t03": "研究现状"}}}
    enforce_numbering_in_specs(specs, {"title_prefix_policy": "chapter", "chapter_by_slide": CHAPTERS}, contract)
    assert specs[4]["slots"]["s04_t01"] == {"t": "01.研究现状", "col": "#FFFFFF"}
    assert specs[4]["slots"]["s04_t03"] == "01.研究现状"


def test_plan_lists_are_used_without_a_contract() -> None:
    specs = {4: {"slots": {"s04_t01": "研究现状"}}}
    numbering = {
        "chapter_by_slide": {"4": 2},
        "title_prefix": "chapter",
        "title_style": {"family": "arabic", "width": 2, "wrap": "{}", "sep": "."},
        "content_titles": {"4": "s04_t01"},
        "badges": [{"slide": 4, "slot_id": "s04_t00", "text": "PART 01"}],
    }
    enforce_numbering_in_specs(specs, numbering, None)
    assert specs[4]["slots"] == {"s04_t01": "02.研究现状", "s04_t00": "PART 02"}


# ---------------------------------------------------------------- numbering: end to end through the rewriter

def test_rewrite_enforces_badges_and_title_prefixes(tmp_path: Path) -> None:
    prs = _new_deck()
    plan = [("cover", None), ("section_divider", None), ("content", "01.XXXXX"), ("section_divider", None),
            ("content", "02.XXXXX"), ("closing", None)]
    for kind, title in plan:
        s = prs.slides.add_slide(prs.slide_layouts[6])
        if kind == "content":
            _text(s, "二", 0, 16, 60, 46, 32)
            _text(s, title, 76, 16, 300, 46, 32)
            _text(s, "正文示例文字，说明本页的研究内容与结论，长度足够模拟真实页面。", 60, 160, 840, 120, 16)
        elif kind == "section_divider":
            _text(s, "01", 140, 170, 200, 150, 110)
            _text(s, "章节标题", 380, 220, 420, 60, 40)
        else:
            _text(s, "智能巡检系统研究" if kind == "cover" else "感谢聆听", 120, 200, 720, 60, 40)
    src = tmp_path / "num.pptx"
    prs.save(str(src))
    scenes = [{"slide": i, "target_scene": sc} for i, sc in
              enumerate(["cover", "section_divider", "pain_points", "section_divider", "data_chart", "closing"], 1)]
    contract = extract_slot_contract(src, slide_scenes=scenes)
    contract["slide_scenes"] = scenes
    sid = {(sl["slide"], x["text"]): x["slot_id"] for sl in contract["slides"] for x in sl["slots"]}
    spec = {
        "contract": contract,
        "numbering": {"style": "arabic", "title_prefix_policy": "chapter", "chapter_by_slide": {"2": 1, "3": 1, "4": 2, "5": 2}},
        "slides": {
            "3": {"slots": {sid[(3, "01.XXXXX")]: "研究现状"}},
            "5": {"slots": {sid[(5, "02.XXXXX")]: "01.材料体系"}},  # wrong number typed by the filler
        },
    }
    res = rewrite_deck_in_place(src, spec, tmp_path / "out.pptx")
    txt = _texts(Path(res["out_pptx"]))
    assert "01.研究现状" in txt[3] and "一" in txt[3] and "二" not in txt[3]
    assert "02.材料体系" in txt[5] and "二" in txt[5]
    assert "02" in txt[4] and "01" not in txt[4]  # v0.6.1 rewriter heals the 2nd divider's copied "01" to "02"
    kinds = {(c["slide"], c["kind"]) for c in res["numbering_enforced"]}
    assert {(3, "badge"), (3, "title_prefix"), (5, "title_prefix")} <= kinds

"""Round 3 (rewriter): nav-bar active tab per chapter, title ghost words, template logos, placeholder pictures."""
from __future__ import annotations

import copy
from pathlib import Path
import zipfile

import openppt.cli  # noqa: F401  (import order: cli before scene_bank)
from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt

from openppt.ooxml.package import A_NS, P_NS
from openppt.rewriter.faithful_rewriter import rewrite_assembled_deck
from openppt.rewriter.ghost_text import mark_fade_ghost_slots, title_room_right
from openppt.rewriter.nav_tabs import find_active_tab, move_active_nav_tab, nav_short_label
from openppt.rewriter.slot_contract import build_spec_template, extract_slot_contract

EMU = 12700
TAB_Y = [67, 159, 251, 343]
TAB_NAMES = ["背景意义", "材料方法", "结果分析", "结论讨论"]
CHAPTERS = ["研究背景与意义", "研究方法", "实验与结果", "结论与展望"]


def _new_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    return prs


def _text(slide, x, y, w, h, txt, size=24, bold=False, rgb=(0x40, 0x40, 0x40), name=None):
    tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    if name:
        tb.name = name
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = txt
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(*rgb)
    return tb


def _nav_deck(path: Path) -> Path:
    """Cover + 4 content pages with a left nav whose highlight (pill, arrow, white bold text) sits on tab 3."""
    prs = _new_prs()
    blank = prs.slide_layouts[6]
    cover = prs.slides.add_slide(blank)
    _text(cover, 100, 200, 760, 80, "番茄叶片病害识别", size=44)
    for n in range(4):
        s = prs.slides.add_slide(blank)
        bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Pt(190), Pt(540))
        bg.name = "NavBg"
        bg.fill.solid()
        bg.fill.fore_color.rgb = RGBColor(0xD0, 0xD8, 0xEC)
        pill = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Pt(35), Pt(246), Pt(120), Pt(46))
        pill.name = "NavPill"
        pill.fill.solid()
        pill.fill.fore_color.rgb = RGBColor(0x2F, 0x4B, 0x7C)
        arrow = s.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Pt(177), Pt(264), Pt(15), Pt(11))
        arrow.name = "NavArrow"
        for i, (y, label) in enumerate(zip(TAB_Y, TAB_NAMES)):
            active = i == 2
            _text(s, 39, y, 111, 36, label, bold=active, rgb=(0xFF, 0xFF, 0xFF) if active else (0x40, 0x40, 0x40),
                  name=f"Tab{i + 1}")
        _text(s, 232, 31, 400, 41, f"内容页标题{n + 1}", size=24, bold=True)
        _text(s, 300, 150, 560, 220, "这里是正文说明文字，用来占位。" * 3, size=14)
    prs.save(str(path))
    return path


def _slide_xml(pptx: Path, n: int) -> ET._Element:
    with zipfile.ZipFile(pptx) as z:
        return ET.fromstring(z.read(f"ppt/slides/slide{n}.xml"))


def _named(root: ET._Element, name: str) -> ET._Element | None:
    for el in root.iter(f"{{{P_NS}}}sp", f"{{{P_NS}}}pic", f"{{{P_NS}}}grpSp"):
        c = el.find(f".//{{{P_NS}}}cNvPr")
        if c is not None and c.get("name") == name:
            return el
    return None


def _center_y(el: ET._Element) -> float:
    off = el.find(f".//{{{A_NS}}}xfrm/{{{A_NS}}}off")
    ext = el.find(f".//{{{A_NS}}}xfrm/{{{A_NS}}}ext")
    return (int(off.get("y")) + int(ext.get("cy")) / 2) / EMU


def _nav_contract(src: Path) -> dict:
    c = extract_slot_contract(src)
    groups = []
    for k, label in enumerate(TAB_NAMES, start=1):
        occs = []
        for sl in c["slides"]:
            for s in sl["slots"]:
                if s.get("text") == label:
                    occs.append({"slide": int(sl["slide"]), "slot_id": s["slot_id"]})
        groups.append({
            "group_id": f"sync_{k:02d}", "kind": "nav", "order_index": k, "nav_index": k, "sample_text": label,
            "orig_u": 4.0, "budget_u": [2.9, 4.2], "count": len(occs), "occurrences": occs,
        })
    c["sync_groups"] = groups
    c["chapters"] = list(CHAPTERS)
    return c


# ---- 1. nav bar -------------------------------------------------------------------------------------------------

def test_nav_short_label_keeps_the_toc_name_or_its_first_phrase() -> None:
    assert nav_short_label("研究方法", 4) == "研究方法"
    assert nav_short_label("研究背景与意义", 4) == "研究背景"
    assert nav_short_label("实验与结果", 4) == "实验结果"
    assert nav_short_label("问题反思与下步计划", 4) == "问题反思"


def test_highlight_moves_to_each_pages_chapter_and_tabs_take_the_toc_names(tmp_path: Path) -> None:
    src = _nav_deck(tmp_path / "nav.pptx")
    contract = _nav_contract(src)
    spec = {
        "contract": contract,
        "sync_groups": {g["group_id"]: g["sample_text"] for g in contract["sync_groups"]},  # template labels left
        "slides": {str(s): {"_chapter_no": s - 1} for s in range(2, 6)},
    }
    out = tmp_path / "out.pptx"
    report = rewrite_assembled_deck(src, spec, out_pptx=out)
    moved = {r["slide"]: r for r in report.get("nav_highlight") or []}
    for s_no in range(2, 6):
        root = _slide_xml(out, s_no)
        k = s_no - 1
        tab = _named(root, f"Tab{k}")
        assert abs(_center_y(_named(root, "NavPill")) - _center_y(tab)) < 1.0, s_no
        assert abs(_center_y(_named(root, "NavArrow")) - _center_y(tab)) < 1.0, s_no
        # the page's own tab is drawn in the active style, the template's old active tab is not
        assert tab.find(f".//{{{A_NS}}}rPr").get("b") == "1"
        if k != 3:
            assert _named(root, "Tab3").find(f".//{{{A_NS}}}rPr").get("b") != "1"
        texts = ["".join(t.text or "" for t in _named(root, f"Tab{i}").iter(f"{{{A_NS}}}t")) for i in range(1, 5)]
        assert texts == ["研究背景", "研究方法", "实验结果", "结论展望"]
    assert moved[4]["how"] == "already_active" and moved[2]["moved"] and moved[5]["moved"]
    assert any("导航第1项还是模板原文" in str(w) for w in report["spec_warnings"])


def test_bullets_beside_every_tab_are_not_a_highlight() -> None:
    def sp(name: str, prst: str, x: float, y: float, w: float, h: float, txt: str = "") -> ET._Element:
        el = ET.fromstring(
            f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}"><p:nvSpPr><p:cNvPr id="1" name="{name}"/><p:cNvSpPr/><p:nvPr/>'
            f'</p:nvSpPr><p:spPr><a:xfrm><a:off x="{int(x * EMU)}" y="{int(y * EMU)}"/><a:ext cx="{int(w * EMU)}" '
            f'cy="{int(h * EMU)}"/></a:xfrm><a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom></p:spPr>'
            f'<p:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="2000"/><a:t>{txt}</a:t></a:r></a:p></p:txBody></p:sp>'
        )
        return el

    tabs = [(i + 1, sp(f"T{i}", "rect", 40, y, 110, 36, n), (40.0, float(y), 110.0, 36.0)) for i, (y, n) in enumerate(zip(TAB_Y, TAB_NAMES))]
    dots = [(sp(f"D{i}", "ellipse", 20, y + 13, 10, 10), (20.0, y + 13.0, 10.0, 10.0)) for i, y in enumerate(TAB_Y)]
    act, markers, how = find_active_tab(tabs, dots)
    assert act is None and not markers
    rec = move_active_nav_tab(tabs, dots, 1, lambda el, dx, dy: None)
    assert rec["moved"] is False


# ---- 2. ghost word behind the cover title ------------------------------------------------------------------------

def _ghost_cover(path: Path, with_picture: bool = False) -> Path:
    prs = _new_prs()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    title = _text(s, 20, 145, 629, 104, "可降解止血明胶", size=80, rgb=(0xFF, 0xFF, 0xFF), name="MainTitle")
    ghost = _text(s, 38, 105, 376, 80, "MING JIAOO", size=60, rgb=(0xFF, 0xFF, 0xFF), name="Ghost")
    rpr = ghost.text_frame.paragraphs[0].runs[0]._r.get_or_add_rPr()
    for f in rpr.findall(f"{{{A_NS}}}solidFill"):
        rpr.remove(f)
    rpr.insert(0, ET.fromstring(
        f'<a:gradFill xmlns:a="{A_NS}"><a:gsLst><a:gs pos="7000"><a:schemeClr val="bg1"/></a:gs>'
        f'<a:gs pos="87000"><a:srgbClr val="0A48B9"><a:alpha val="0"/></a:srgbClr></a:gs></a:gsLst>'
        f'<a:lin ang="5400000" scaled="1"/></a:gradFill>'
    ))
    _text(s, 30, 273, 450, 36, "微观结构优化增强细胞附着的涂层方法", size=24, rgb=(0xFF, 0xFF, 0xFF))
    bg = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Pt(960), Pt(540))
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(0x1E, 0x4F, 0xC8)
    s.shapes._spTree.remove(bg._element)
    s.shapes._spTree.insert(2, bg._element)
    if with_picture:
        img = path.parent / "tpl_pic.png"
        Image.new("RGB", (400, 400), (200, 220, 240)).save(img)
        s.shapes.add_picture(str(img), Pt(560), Pt(90), Pt(360), Pt(360))
    prs.save(str(path))
    _ = title
    return path


def _slot_id(contract: dict, slide: int, text: str) -> str:
    sl = next(x for x in contract["slides"] if int(x["slide"]) == slide)
    return next(s["slot_id"] for s in sl["slots"] if s.get("text") == text)


def test_fading_echo_over_the_title_is_a_ghost_hidden_by_default(tmp_path: Path) -> None:
    src = _ghost_cover(tmp_path / "cover.pptx")
    c = extract_slot_contract(src, slide_scenes=[{"slide": 1, "target_scene": "cover", "deck_name": "t", "orig_p": 1}])
    ghost = next(s for s in c["slides"][0]["slots"] if s["text"] == "MING JIAOO")
    assert ghost.get("fade_ghost") and ghost.get("ghost_of") == _slot_id(c, 1, "可降解止血明胶")
    tpl = build_spec_template(c)
    sl = tpl["slides"]["1"]
    assert ghost["slot_id"] in sl.get("hide_slots", []) and ghost["slot_id"] not in sl["slots"]
    assert "装饰字" in sl.get("_ghost_text", "")


def test_a_title_split_into_the_ghost_folds_back_into_one_title(tmp_path: Path) -> None:
    src = _ghost_cover(tmp_path / "cover.pptx")
    c = extract_slot_contract(src)
    g_sid, t_sid = _slot_id(c, 1, "MING JIAOO"), _slot_id(c, 1, "可降解止血明胶")
    spec = {"slides": {"1": {"slots": {g_sid: "某街道社区", t_sid: "养老服务站"}}}}
    out = tmp_path / "out.pptx"
    report = rewrite_assembled_deck(src, spec, out_pptx=out)
    root = _slide_xml(out, 1)
    assert _named(root, "Ghost") is None
    assert "".join(t.text or "" for t in _named(root, "MainTitle").iter(f"{{{A_NS}}}t")) == "某街道社区养老服务站"
    assert report.get("ghost_text_folded") == [{"slide": 1, "slot": g_sid, "into": t_sid}]
    assert any("叠印" in str(w) for w in report["spec_warnings"])


def test_a_latin_echo_keeps_its_fade(tmp_path: Path) -> None:
    src = _ghost_cover(tmp_path / "cover.pptx")
    c = extract_slot_contract(src)
    g_sid, t_sid = _slot_id(c, 1, "MING JIAOO"), _slot_id(c, 1, "可降解止血明胶")
    out = tmp_path / "out.pptx"
    rewrite_assembled_deck(src, {"slides": {"1": {"slots": {g_sid: "ELDERLY CARE", t_sid: "养老服务站"}}}}, out_pptx=out)
    ghost = _named(_slide_xml(out, 1), "Ghost")
    rpr = ghost.find(f".//{{{A_NS}}}r/{{{A_NS}}}rPr")
    assert rpr.find(f"{{{A_NS}}}gradFill") is not None and rpr.find(f"{{{A_NS}}}solidFill") is None


def test_ghost_marking_needs_a_title_sized_host() -> None:
    slots = [
        {"slot_id": "g", "text": "ECHO", "box_pt": [40, 100, 300, 80], "max_pt": 60, "fade_fill": True},
        {"slot_id": "small", "text": "小字", "box_pt": [40, 120, 300, 40], "max_pt": 12},
    ]
    assert mark_fade_ghost_slots(slots) == []
    slots.append({"slot_id": "t", "text": "标题", "box_pt": [20, 140, 600, 100], "max_pt": 80})
    assert mark_fade_ghost_slots(slots) == ["g"] and slots[0]["ghost_of"] == "t"


def test_title_room_stops_at_a_picture_on_its_right() -> None:
    assert title_room_right((20, 145, 629, 104), [(545, 90, 330, 400)]) == 533
    assert title_room_right((20, 145, 629, 104), [(700, 90, 200, 400)]) is None  # picture clear of the title
    assert title_room_right((20, 145, 629, 104), [(200, 90, 200, 400)]) is None  # would leave too little room


# ---- 4. unfilled picture slot ------------------------------------------------------------------------------------

def test_a_placeholder_picture_is_hidden_never_shipped(tmp_path: Path) -> None:
    src = _ghost_cover(tmp_path / "cover.pptx", with_picture=True)
    with zipfile.ZipFile(src) as z:
        n_before = len(ET.fromstring(z.read("ppt/slides/slide1.xml")).findall(f".//{{{P_NS}}}pic"))
    spec = {"slides": {"1": {"pics": {"0": {"src": "<FILL_IMAGE_PATH_S01_PIC0>"}}}}}
    out = tmp_path / "out.pptx"
    report = rewrite_assembled_deck(src, spec, out_pptx=out)
    assert len(_slide_xml(out, 1).findall(f".//{{{P_NS}}}pic")) == n_before - 1
    w = next(w for w in report["spec_warnings"] if isinstance(w, dict) and w.get("type") == "ignored_unreplaced_pic_placeholder")
    assert w["action"] == "hidden" and "hide_pics" in w["detail"]


# ---- 6. emblem ---------------------------------------------------------------------------------------------------

def _seal_deck(path: Path) -> Path:
    """Cover and closing with a vector seal (8 curves, no text) on a white disc at the top centre."""
    prs = _new_prs()
    for n in range(3):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        if n in (0, 2):
            disc = s.shapes.add_shape(MSO_SHAPE.OVAL, Pt(421), Pt(49), Pt(117), Pt(117))
            disc.name = "SealDisc"
            shapes = []
            # seal lettering: 12 small glyph curves on one radius around the disc centre (the gate's seal rule)
            import math as _m
            for i in range(12):
                a = 2 * _m.pi * i / 12
                gx, gy = 479.5 + 46 * _m.cos(a), 107.5 + 46 * _m.sin(a)
                fb = s.shapes.build_freeform(Pt(gx - 4), Pt(gy - 5))
                fb.add_line_segments([(Pt(gx + 4), Pt(gy - 5)), (Pt(gx), Pt(gy + 5))])
                shapes.append(fb.convert_to_shape())
            grp = s.shapes.add_group_shape(shapes)
            grp.name = "Seal"
            _text(s, 100, 240, 760, 80, "答辩标题" if n == 0 else "感谢聆听", size=44)
        else:
            _text(s, 100, 60, 400, 40, "正文页", size=24)
    prs.save(str(path))
    return path


def test_emblem_hide_removes_the_seal_and_its_disc(tmp_path: Path) -> None:
    src = _seal_deck(tmp_path / "seal.pptx")
    out = tmp_path / "hide.pptx"
    report = rewrite_assembled_deck(src, {"emblem": "hide", "slides": {"1": {"slots": {}}, "3": {"slots": {}}}}, out_pptx=out)
    for n in (1, 3):
        root = _slide_xml(out, n)
        assert _named(root, "Seal") is None and _named(root, "SealDisc") is None
    assert [r["slide"] for r in report["template_logos_hidden"]] == [1, 3]


def test_emblem_keep_is_the_default_and_says_how_to_change_it(tmp_path: Path) -> None:
    src = _seal_deck(tmp_path / "seal.pptx")
    out = tmp_path / "keep.pptx"
    report = rewrite_assembled_deck(src, {"slides": {"1": {"slots": {}}, "3": {"slots": {}}}}, out_pptx=out)
    assert _named(_slide_xml(out, 1), "Seal") is not None
    assert any('"emblem": "hide"' in str(w) for w in report["spec_warnings"])


def test_emblem_path_replaces_the_seal_in_place(tmp_path: Path) -> None:
    src = _seal_deck(tmp_path / "seal.pptx")
    logo = tmp_path / "my_logo.png"
    Image.new("RGBA", (300, 300), (180, 20, 30, 255)).save(logo)
    out = tmp_path / "mine.pptx"
    report = rewrite_assembled_deck(src, {"emblem": str(logo), "slides": {"1": {"slots": {}}, "3": {"slots": {}}}}, out_pptx=out)
    root = _slide_xml(out, 1)
    assert _named(root, "Seal") is None
    stamped = [c for c in root.iter(f"{{{P_NS}}}cNvPr") if (c.get("name") or "").startswith("UserEmblem")]
    assert len(stamped) == 1 and report["emblems_placed"] >= 2
    off = stamped[0].getparent().getparent().find(f".//{{{A_NS}}}off")
    assert abs(int(off.get("y")) / EMU - 70) < 40  # in the seal's box, not a corner
    _ = copy


def test_soft_light_flares_are_not_logos() -> None:
    import io

    from openppt.rewriter.emblem import glow_like

    glow = Image.new("RGBA", (64, 64), (255, 255, 255, 0))
    for r in range(32, 0, -1):
        a = int(255 * (1 - r / 32) ** 2)
        for x in range(32 - r, 32 + r):
            glow.putpixel((x, 32), (255, 255, 255, a))
            glow.putpixel((32, x), (255, 255, 255, a))
    crest = Image.new("RGBA", (64, 64), (0, 0, 0, 0))
    for x in range(8, 56):
        for y in range(8, 56):
            crest.putpixel((x, y), (150, 20, 30, 255))

    def png(im: Image.Image) -> bytes:
        buf = io.BytesIO()
        im.save(buf, format="PNG")
        return buf.getvalue()

    assert glow_like(png(glow)) is True
    assert glow_like(png(crest)) is False
    assert glow_like(png(Image.new("RGB", (32, 32), (10, 10, 10)))) is False

"""Delivery-gate fixes of review round 2.

- The package auditor's vendor / placeholder hits on text the filler wrote follow the faithful audit's origin verdict
  (``vendor_warnings``) in every command: a photo credit or the user's own school is never a hard leak.
- `rewrite` drops a template brand the user's own outline / topic contains, like `score` and `audit`.
- The auditor repairs and reports contrast against one backdrop (a stretched background picture sampled under the
  text), so an engine build passes its own audit.
- The faded entries of a chapter-highlight list are the template's design: never hard, a review item only on a page
  planned as the TOC. A ring's hole and an inherited placeholder fill are not read as exact backdrops.
- Two consecutive numbers ('二、三产业') and a date glued to its text ('3.15晚会') are content, not chapter prefixes.
- With no renderer, a deck held for review gets a next step that does not point at render PNGs.
- A broad ``--anchor-query`` substring does not bring screened-out (淘汰) flagship decks back.
"""
from __future__ import annotations

import contextlib
import copy
import io
import json
from pathlib import Path
import re
from typing import Any
import zipfile

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
from lxml import etree as ET
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
import pytest

import openppt.cli as cli_mod
from openppt.cli import main as cli_main
from openppt.critic.quality_scorer import collect_hard_issues, delivery_verdict, score_presentation
from openppt.errors import OpenPPTError
from openppt.ooxml.package import A_NS, P_NS
from openppt.rewriter.chapter_numbering import NumStyle, normalize_title_prefix
from openppt.rewriter.slot_contract import extract_slot_contract
from openppt.scene_bank import cool_bank

# ---------------------------------------------------------------------------------------------------------- helpers


def _new_prs() -> Any:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    prs.core_properties.author = "OpenPPT"
    prs.core_properties.last_modified_by = "OpenPPT"
    return prs


def _text(slide: Any, text: str, x: float, y: float, pt: float | None, rgb: tuple[int, int, int] | None,
          w: float = 8.0, h: float = 0.6) -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = text
    if pt is not None:
        run.font.size = Pt(pt)
    if rgb is not None:
        run.font.color.rgb = RGBColor(*rgb)
    return tb


def _run_cli(argv: list[str]) -> tuple[int, dict[str, Any]]:
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf), contextlib.redirect_stderr(io.StringIO()):
        rc = cli_main(argv)
    return rc, json.loads(buf.getvalue())


def _score(deck: Path, **kw: Any) -> dict[str, Any]:
    res: dict[str, Any] = {"audit": {"leak_count": 0, "leaks": [], "hard_issues": 0, "layout_warnings": []}}
    score_presentation(deck, rewrite_result=res, mode="scientific", **kw)
    return res


def _hard(res: dict[str, Any], code: str) -> list[dict[str, Any]]:
    return [h for h in res["audit"]["hard_list"] if h["code"] == code]


def _one_slide(path: Path, lines: list[tuple[str, float]]) -> Path:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    prs.core_properties.author = "OpenPPT"
    prs.core_properties.last_modified_by = "OpenPPT"
    s = prs.slides.add_slide(prs.slide_layouts[6])
    for i, (t, pt) in enumerate(lines):
        b = s.shapes.add_textbox(Pt(80), Pt(80 + 70 * i), Pt(720), Pt(50))
        b.text_frame.text = t
        b.text_frame.paragraphs[0].runs[0].font.size = Pt(pt)
    prs.save(str(path))
    return path


# -------------------------------------------------------------------- R2: one origin verdict for the auditor's hits


def test_auditor_hits_on_filler_text_follow_the_faithful_origin_verdict() -> None:
    audit: dict[str, Any] = {
        "leaks": [
            {"slide": 1, "token": "广西民族大学"},  # the auditor's placeholder list (no origin)
            {"slide": 2, "where": "text", "token": "摄图网", "sample": "摄图网 正版授权", "part": "ppt/slides/slide2.xml"},
        ],
        "vendor_leaks": [
            {"slide": 1, "slides": [1], "where": "text", "token": "摄图网", "tokens": ["摄图网"],
             "sample": "图片来源：摄图网", "part": "ppt/slides/slide1.xml"},
            {"slide": 2, "slides": [2], "where": "text", "token": "摄图网", "tokens": ["摄图网"],
             "sample": "摄图网 正版授权", "part": "ppt/slides/slide2.xml"},
            {"slide": 3, "slides": [3], "where": "text", "token": "摄图网", "tokens": ["摄图网"],
             "sample": "图片来源：摄图网", "part": "ppt/slides/slide3.xml"},
        ],
        "vendor_warnings": [  # the filler wrote these on slide 1
            {"slide": 1, "where": "text", "token": "摄图网", "sample": "图片来源：摄图网"},
            {"slide": 1, "where": "text", "token": "广西民族大学", "sample": "毕业院校：广西民族大学"},
        ],
    }
    hard = [h for h in collect_hard_issues(audit) if h["code"] in ("vendor_leak", "template_text_leak")]
    # Slide 1 is the user's text; slide 2 the template's (faithful leak); slide 3 has no origin verdict at all.
    assert sorted(h["slide"] for h in hard) == [2, 3], hard


def test_cli_rewrite_and_audit_do_not_block_the_users_credit_or_school(tmp_path: Path) -> None:
    src = _one_slide(tmp_path / "assembled.pptx", [("智能巡检系统研究", 40), ("汇报人：XXX", 18), ("图片说明文字", 14)])
    c = extract_slot_contract(src)
    contract = tmp_path / "contract.json"
    contract.write_text(json.dumps(c, ensure_ascii=False), encoding="utf-8")
    ids = {x["text"]: x["slot_id"] for x in c["slides"][0]["slots"]}
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps({"contract": str(contract), "slides": {"1": {"slots": {
        ids["智能巡检系统研究"]: "国潮品牌年度复盘", ids["汇报人：XXX"]: "毕业院校：广西民族大学",
        ids["图片说明文字"]: "图片来源：摄图网"}}}}, ensure_ascii=False), encoding="utf-8")
    final = tmp_path / "final.pptx"
    rc, res = _run_cli(["rewrite", str(src), "--spec", str(spec), "-o", str(final)])
    codes = [h["code"] for h in res["delivery_status"]["hard_list"]]
    assert "vendor_leak" not in codes and "template_text_leak" not in codes, res["delivery_status"]["hard_list"]
    assert {w["token"] for w in res["audit"]["vendor_warnings"]} >= {"摄图网"}
    for cmd in ("score", "audit"):
        _rc, out = _run_cli([cmd, str(final), "--contract", str(contract)])
        hl = (out.get("delivery_status") or {}).get("hard_list") or []
        assert not [h for h in hl if h["code"] in ("vendor_leak", "template_text_leak")], (cmd, hl)


# ------------------------------------------------------------------------- B5: rewrite drops the user's own brand


def test_rewrite_keeps_the_users_school_that_the_template_also_carried(tmp_path: Path) -> None:
    src = _one_slide(tmp_path / "assembled.pptx", [("浙江大学 2024届本科毕业答辩", 40), ("汇报人：XXX", 18)])
    c = extract_slot_contract(src)
    c["detected_donor_brands"] = ["浙江大学"]
    c["topic"] = "浙江大学计算机学院 2025届本科毕业答辩"
    contract = tmp_path / "contract.json"
    contract.write_text(json.dumps(c, ensure_ascii=False), encoding="utf-8")
    ids = {x["text"]: x["slot_id"] for x in c["slides"][0]["slots"]}
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps({"contract": str(contract), "slides": {"1": {"slots": {
        ids["浙江大学 2024届本科毕业答辩"]: "浙江大学 2025届本科毕业答辩", ids["汇报人：XXX"]: "汇报人：李明"}}}},
        ensure_ascii=False), encoding="utf-8")
    final = tmp_path / "final.pptx"
    _rc, res = _run_cli(["rewrite", str(src), "--spec", str(spec), "-o", str(final)])
    assert not [h for h in res["audit"]["hard_list"] if h["code"] == "template_text_leak"], res["audit"]["hard_list"]
    _rc2, res2 = _run_cli(["score", str(final), "--contract", str(contract), "--spec", str(spec)])
    assert not [h for h in res2["delivery_status"]["hard_list"] if h["code"] == "template_text_leak"]


# --------------------------------------------------------------- B1: faded highlight entries, rings, placeholders


def _highlight_list(path: Path, *, faded_hex: tuple[int, int, int] = (0xD9, 0xD9, 0xD9)) -> Path:
    """A chapter-highlight page: four 20 pt entries in one column, the current one dark, the others faded."""
    prs = _new_prs()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _text(s, "PART TWO", 5.5, 0.3, 14, (0x1F, 0x29, 0x37), w=2.0)
    for i, (t, col) in enumerate((
        ("研究背景与问题提出", faded_hex), ("研究方法与技术路线", (0x1F, 0x29, 0x37)),
        ("实验结果与分析讨论", faded_hex), ("结论与未来工作展望", faded_hex),
    )):
        _text(s, t, 2.5, 1.6 + 1.1 * i, 20, col, w=8.5)
    prs.save(str(path))
    return path


def test_faded_highlight_entries_are_design_not_hard(tmp_path: Path) -> None:
    deck = _highlight_list(tmp_path / "hl.pptx")
    res = _score(deck)
    assert not _hard(res, "unreadable_text"), res["audit"]["hard_list"]
    faded = [w for w in res["audit"]["layout_warnings"] if w.get("type") == "faint_low_contrast_text"]
    assert faded and all(w.get("dimmed_entry") for w in faded), faded
    st = delivery_verdict(res)
    assert st["state"] == "visual_unverified", st  # no review item either: the template's own highlight design


def test_faded_highlight_entries_on_a_toc_page_stay_review_items(tmp_path: Path) -> None:
    deck = _highlight_list(tmp_path / "toc.pptx")
    res = _score(deck, contract={"slide_scenes": [{"slide": 1, "target_scene": "toc"}]})
    assert not _hard(res, "unreadable_text"), res["audit"]["hard_list"]
    st = delivery_verdict(res)
    assert st["state"] == "visual_review_required" and 1 in st["flagged_slides"], st


def test_a_lone_faint_title_is_still_hard(tmp_path: Path) -> None:
    prs = _new_prs()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _text(s, "研究背景与问题提出", 2.5, 1.6, 20, (0xD9, 0xD9, 0xD9), w=8.5)
    _text(s, "正文说明文字看得清楚", 2.5, 3.6, 14, (0x1F, 0x29, 0x37), w=5.0)
    deck = tmp_path / "lone.pptx"
    prs.save(str(deck))
    unread = _hard(_score(deck), "unreadable_text")
    assert [u["slide"] for u in unread] == [1] and "研究背景" in unread[0]["msg"], unread


@pytest.mark.parametrize("kind", [MSO_SHAPE.DONUT, MSO_SHAPE.FRAME])
def test_number_in_a_ring_hole_is_not_an_exact_backdrop(tmp_path: Path, kind: Any) -> None:
    prs = _new_prs()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    ring = s.shapes.add_shape(kind, Inches(1.5), Inches(2.5), Inches(1.7), Inches(1.7))
    ring.fill.solid()
    ring.fill.fore_color.rgb = RGBColor(0x2F, 0x55, 0x97)
    ring.line.fill.background()
    ring.text_frame.text = "01"
    r = ring.text_frame.paragraphs[0].runs[0]
    r.font.size = Pt(36)
    r.font.color.rgb = RGBColor(0x2F, 0x55, 0x97)
    deck = tmp_path / "ring.pptx"
    prs.save(str(deck))
    res = _score(deck)
    assert not _hard(res, "unreadable_text"), res["audit"]["hard_list"]


def test_placeholder_inherits_the_layout_fill(tmp_path: Path) -> None:
    prs = _new_prs()
    s = prs.slides.add_slide(prs.slide_layouts[5])  # Title Only
    s.shapes.title.text = "研究背景与意义"
    r = s.shapes.title.text_frame.paragraphs[0].runs[0]
    r.font.size = Pt(36)
    r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    deck = tmp_path / "ph.pptx"
    prs.save(str(deck))
    with zipfile.ZipFile(deck) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    rels = parts["ppt/slides/_rels/slide1.xml.rels"].decode("utf-8")
    lay = "ppt/slideLayouts/" + re.search(r"slideLayouts/(slideLayout\d+\.xml)", rels).group(1)
    root = ET.fromstring(parts[lay])
    for sp in root.iter(f"{{{P_NS}}}sp"):
        ph = sp.find(f".//{{{P_NS}}}ph")
        if ph is not None and ph.get("type") == "title":
            sf = ET.SubElement(sp.find(f"{{{P_NS}}}spPr"), f"{{{A_NS}}}solidFill")
            ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val="1F3864")
    parts[lay] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(deck, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in parts.items():
            z.writestr(n, b)
    res = _score(deck)
    assert not _hard(res, "unreadable_text"), res["audit"]["hard_list"]


# --------------------------------------------------------------------------- R4: enumerations and glued dates


_CN = NumStyle("cn", 1, "{}", "、")


@pytest.mark.parametrize("title,k,want", [
    ("二、三产业融合发展", 4, "四、二、三产业融合发展"),
    ("一、二等奖获奖名单", 3, "三、一、二等奖获奖名单"),
    ("一、二审程序对比", 2, "二、一、二审程序对比"),
    ("二、二氧化碳排放", 4, "四、二氧化碳排放"),  # a stale chapter prefix: replaced
    ("三、研究方法", 2, "二、研究方法"),
])
def test_consecutive_numbers_are_an_enumeration_not_a_prefix(title: str, k: int, want: str) -> None:
    got = normalize_title_prefix(title, k, policy="chapter", style=_CN, template_text="一、研究背景", n_chapters=5)
    assert got == want


def test_glued_date_is_never_the_deck_prefix_without_a_section() -> None:
    dd = NumStyle("arabic", 1, "{}", " ")
    got = normalize_title_prefix("3.15晚会舆情分析", 3, policy="chapter", style=dd, template_text="2.1 研究方法",
                                 n_chapters=5)
    assert got.endswith("3.15晚会舆情分析"), got
    assert normalize_title_prefix("3.15晚会舆情分析", 3, j=15, policy="chapter_section", style=dd,
                                  template_text="2.1 研究方法", n_chapters=20) == "3.15 晚会舆情分析"


# ------------------------------------------------------------------------------- B4: review with no renderer


def test_no_renderer_review_state_does_not_point_at_render_pngs(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    prs = _new_prs()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _text(s, "智能巡检系统研究进展", 1.0, 0.6, 32, (0x1F, 0x29, 0x37))
    _text(s, "注：数据来自 2024 年现场测试（灰色脚注）", 1.0, 2.6, 12, (0x99, 0x99, 0x99))
    deck = tmp_path / "in.pptx"
    prs.save(str(deck))
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps({"slides": {}}), encoding="utf-8")

    def no_renderer(*_a: Any, **_k: Any) -> dict[str, Any]:
        raise OpenPPTError("RENDERER_UNAVAILABLE", "no PowerPoint / LibreOffice")

    monkeypatch.setattr(cli_mod, "render_pptx_to_pngs", no_renderer)
    rc = cli_main(["rewrite", str(deck), "--spec", str(spec), "-o", str(tmp_path / "f.pptx"),
                   "--render-dir", str(tmp_path / "renders")])
    st = json.loads(capsys.readouterr().out)["delivery_status"]
    # v0.6.1 rewrite heals the grey footnote's contrast itself, so nothing is flagged: unverified, never "open the PNGs".
    assert rc == 0 and st["state"] == "visual_unverified", st
    assert st["render_error"]["code"] == "RENDERER_UNAVAILABLE"
    assert "没有可用的渲染器" in st["next_step"] and "没经过渲染核验" in st["next_step"], st["next_step"]
    assert "打开渲染图" not in st["next_step"]

    # Flagged pages with no renderer: the review is judged from the audit evidence, not from render PNGs.
    flagged = {"state": "visual_review_required", "flagged_slides": [1], "next_step": "打开渲染图看第 1 页"}
    cli_mod._note_render_error(flagged, {"code": "RENDERER_UNAVAILABLE", "message": "no PowerPoint / LibreOffice"})
    assert "没有渲染图可看" in flagged["next_step"] and "没经过渲染核验" in flagged["next_step"], flagged["next_step"]
    assert "打开渲染图" not in flagged["next_step"]


# ---------------------------------------------------------------------- catalog: substring queries keep the filter


def _deck(name: str, n: int = 12, **kw: Any) -> dict[str, Any]:
    slides = [
        {"p": p, "scene": "cover" if p == 1 else "tech_architecture", "tags": [], "cool_score": 80.0,
         "hdr": "项目封面" if p == 1 else f"技术方案第{p}部分 关键模块与指标", "n_t": 8, "u_sum": 80.0,
         "charts": [], "tables": [], "pic": 2, "vec": 20, "buckets": {}, "sc_big": 0}
        for p in range(1, n + 1)
    ]
    d = {
        "id": f"test-{name}", "rel": f"A113：创新创赛/测试/{name}.pptx", "name": name, "mb": 10.0,
        "size_pt": [960.0, 540.0], "n_slides": n, "color_family": "cyan_biotech", "polarity": "dark",
        "light_text_ratio": 1.0, "deck_cool_score": 90.0, "cover_editable": True, "total_charts": 0,
        "total_tables": 0, "scene_counts": {"cover": 1, "tech_architecture": n - 1}, "slides": slides,
    }
    d.update(kw)
    return d


def _plan(bank: dict[str, Any], tmp_path: Path, **kw: Any) -> dict[str, Any]:
    return cool_bank.plan_flagship_deck(
        "生物医药新药研发平台", scenes=["cover", "tech_architecture", "pain_points", "closing"],
        bank=copy.deepcopy(bank), manifest={"decks": [], "capsules": []}, cache_dir=tmp_path, record_usage=False, **kw,
    )


def test_broad_anchor_query_keeps_screened_out_decks_back(tmp_path: Path) -> None:
    rejected = _deck("49-生物科技模板", 20, deck_cool_score=110.0)  # D003 淘汰, scores higher on purpose
    kept = _deck("18-蓝色-生物科技", 20)  # D004
    bank = {"decks": [rejected, kept]}
    for v in range(3):
        assert _plan(bank, tmp_path, anchor_query="生物科技", variant=v)["anchor_deck"]["name"] == "18-蓝色-生物科技"
    assert _plan(bank, tmp_path, anchor_query="49-生物科技模板")["anchor_deck"]["name"] == "49-生物科技模板"
    # Only the screened-out deck matches the query: it is used rather than failing.
    assert _plan(bank, tmp_path, anchor_query="49-生物")["anchor_deck"]["name"] == "49-生物科技模板"

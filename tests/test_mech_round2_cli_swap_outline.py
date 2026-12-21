"""Round 2 (mechanics): one exit-code contract, swap-slide never hands back a page that fails validate and prefers
pages not rejected elsewhere, outline `figures` for AI-drawn pictures, suggest preview budget, assemble progress,
rewrite warns when the fit shrinks text below the gate floor."""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import openppt.cli as cli  # noqa: F401  (import order: cli before scene_bank)
from openppt.cli import main as cli_main
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Pt
import pytest


# ---- exit codes ------------------------------------------------------------------------------------------------------


def test_exit_code_is_a_function_of_the_state_only() -> None:
    from openppt.cli import EXIT_CODES_HELP, _delivery_exit_code

    codes = {s: _delivery_exit_code({"state": s}) for s in
             ("deliverable", "visual_unverified", "blocked", "below_quality_gate", "visual_review_required")}
    assert codes == {"deliverable": 0, "visual_unverified": 0, "blocked": 2, "below_quality_gate": 4,
                     "visual_review_required": 5}
    assert _delivery_exit_code({"state": "visual_review_required"}, strict=True) == 3
    assert all(str(c) in EXIT_CODES_HELP for c in (0, 1, 2, 3, 4, 5))


def test_process_code_equals_json_code_and_is_said_on_stderr(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    for _ in range(3):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        s.shapes.add_textbox(Pt(60), Pt(30), Pt(600), Pt(50)).text_frame.text = "模板示例标题"
    deck = tmp_path / "deck.pptx"
    prs.save(str(deck))
    rc_sc = cli_main(["score", str(deck), "--mode", "flagship_3d", "--min-score", "9.9"])
    cap = capsys.readouterr()
    ds = json.loads(cap.out)["delivery_status"]
    assert rc_sc == ds["exit_code"] and ds["exit_meaning"]
    if rc_sc:
        assert f"退出码 {rc_sc}" in cap.err and "delivery_status.exit_code" in cap.err
    rc_au = cli_main(["audit", str(deck), "--mode", "flagship_3d"])
    ds_au = json.loads(capsys.readouterr().out)["delivery_status"]
    assert rc_au == ds_au["exit_code"]


# ---- swap-slide: validate and prefer pages not rejected elsewhere ----------------------------------------------------


def _deck(path: Path, broken_slide: int | None = None) -> None:
    prs = Presentation()
    for k in range(1, 3):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        a = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(40), Pt(40), Pt(100), Pt(60))
        b = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(300), Pt(40), Pt(100), Pt(60))
        c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Pt(140), Pt(70), Pt(300), Pt(70))
        c.begin_connect(a, 3)
        c.end_connect(b, 1)
        if k == broken_slide:
            for el in c._element.iter():
                if el.tag.endswith("}stCxn"):
                    el.set("id", "999")  # glued to a shape that is not on the slide
    prs.save(str(path))


def _swap_case(tmp_path: Path, history: dict[str, Any]) -> tuple[Path, Path]:
    deck = tmp_path / "assembled.pptx"
    _deck(deck)
    c_p = tmp_path / "contract.json"
    c_p.write_text(json.dumps({
        "slides": [{"slide": 1}, {"slide": 2}],
        "slide_scenes": [{"slide": 1, "deck_name": "T", "orig_p": 1}, {"slide": 2, "deck_name": "T", "orig_p": 2}],
        "swap_history": history,
    }), encoding="utf-8")
    return deck, c_p


def _fake_once(plan: list[tuple[int, bool]], calls: list[set], deck: Path, c_p: Path):
    """Each call takes the next (orig_p, broken) of `plan`, writes that page into slide 2, records the exclusions."""
    from openppt.scene_bank.scene_validator import NoEligibleSlideError

    def once(_pptx: Any, _contract: Any, *, slide_num: int, extra_excluded: set | None = None, **_kw: Any) -> dict:
        excl = set(extra_excluded or set())
        calls.append(excl)
        free = [p for p in plan if ("T", p[0]) not in excl]
        if not free:
            raise NoEligibleSlideError("no page")
        orig_p, broken = free[0]
        plan.remove(free[0])
        _deck(deck, broken_slide=2 if broken else None)
        c = json.loads(c_p.read_text(encoding="utf-8"))
        c["slide_scenes"][1] = {"slide": 2, "deck_name": "T", "orig_p": orig_p}
        c_p.write_text(json.dumps(c), encoding="utf-8")
        return {"status": "swapped", "slide": slide_num, "new_source": f"T P{orig_p}"}

    return once


def test_swap_rolls_back_a_page_that_fails_validate(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from openppt.scene_bank import scene_validator as sv

    deck, c_p = _swap_case(tmp_path, {"1": [["T", 9]]})
    calls: list[set] = []
    monkeypatch.setattr(sv, "_swap_single_slide_once", _fake_once([(5, True), (6, False)], calls, deck, c_p))
    res = sv.swap_single_slide_in_assembled(deck, c_p, slide_num=2)
    assert res["new_source"] == "T P6"
    assert res["skipped_candidates"] == [{"source": "T P5", "validate_errors": ["MISSING_CONNECTOR_TARGET"]}]
    # Page 9 was swapped out of slide 1: never offered while fresh pages remain; page 5 excluded after it failed.
    assert ("T", 9) in calls[0] and {("T", 9), ("T", 5)} <= calls[1]
    from openppt.ooxml.package import Package

    assert not [e for e in Package(deck.read_bytes()).validate() if e["code"] == "MISSING_CONNECTOR_TARGET"]


def test_swap_gives_up_and_restores_when_every_candidate_fails(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from openppt.scene_bank import scene_validator as sv

    deck, c_p = _swap_case(tmp_path, {})
    before = (deck.read_bytes(), c_p.read_text(encoding="utf-8"))
    calls: list[set] = []
    monkeypatch.setattr(sv, "_swap_single_slide_once", _fake_once([(5, True), (6, True)], calls, deck, c_p))
    with pytest.raises(sv.NoEligibleSlideError) as ei:
        sv.swap_single_slide_in_assembled(deck, c_p, slide_num=2)
    assert "校验不过" in str(ei.value) and "T P5" in str(ei.value)
    assert (deck.read_bytes(), c_p.read_text(encoding="utf-8")) == before


def test_swap_uses_a_page_rejected_elsewhere_only_as_last_resort(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from openppt.scene_bank import scene_validator as sv

    deck, c_p = _swap_case(tmp_path, {"1": [["T", 9]]})
    calls: list[set] = []
    monkeypatch.setattr(sv, "_swap_single_slide_once", _fake_once([(9, False)], calls, deck, c_p))
    res = sv.swap_single_slide_in_assembled(deck, c_p, slide_num=2)
    assert res["new_source"] == "T P9" and "reused_rejected_page_note" in res
    assert ("T", 9) in calls[0] and ("T", 9) not in calls[1]


# ---- outline figures -------------------------------------------------------------------------------------------------


def _png(path: Path) -> Path:
    from PIL import Image

    Image.new("RGB", (1200, 800), (30, 90, 160)).save(path)
    return path


def test_figures_count_as_page_images_and_the_warning_says_how_to_declare(tmp_path: Path) -> None:
    from openppt.outline import _images, check_outline

    fig = _png(tmp_path / "fig_s04.png")
    page = {"scene": "data_chart", "title": "推理仅需12ms", "items": ["a", "b"],
            "figures": [{"src": "fig_s04.png", "from": "大纲本页 data，matplotlib"}]}
    assert _images(page) == ["fig_s04.png"]
    outline = {"topic": "目标检测", "mode": "scientific", "chapters": ["实验"], "pages": [
        {"scene": "cover", "title": "目标检测"}, dict(page, chapter=1)]}
    o_p = tmp_path / "outline.json"
    o_p.write_text(json.dumps(outline, ensure_ascii=False), encoding="utf-8")
    res = check_outline(outline, base_dir=tmp_path)
    assert not [i for i in res if i.get("code") == "image_missing"], res
    assert fig.is_file()


def _two_slide_deck(path: Path) -> Path:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    s1.shapes.add_textbox(Pt(60), Pt(200), Pt(800), Pt(60)).text_frame.text = "目标检测"
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    s2.shapes.add_textbox(Pt(60), Pt(30), Pt(800), Pt(50)).text_frame.text = "推理仅需12ms"
    prs.save(str(path))
    return path


def test_image_not_in_outline_fix_names_figures(tmp_path: Path) -> None:
    from openppt.outline import check_deck_against_outline, embed_outline

    fig = _png(tmp_path / "fig_s02.png")
    deck = _two_slide_deck(tmp_path / "deck.pptx")
    outline = {"topic": "目标检测", "mode": "scientific", "pages": [
        {"scene": "cover", "title": "目标检测"}, {"scene": "data_chart", "title": "推理仅需12ms", "items": ["a", "b"]}]}
    contract: dict[str, Any] = {}
    embed_outline(contract, outline, {1: 1, 2: 2}, tmp_path / "outline.json")
    spec = {"slides": {"2": {"pics": {"0": {"src": str(fig)}}}}}
    issues = check_deck_against_outline(deck, contract["outline"], spec=spec, contract=contract)
    hit = [i for i in issues if i["code"] == "image_not_in_outline"]
    assert hit and '"figures"' in hit[0]["fix"] and str(fig).replace("\\", "\\\\") in hit[0]["fix"]
    # Declared under figures: no warning.
    outline["pages"][1]["figures"] = [{"src": str(fig), "from": "matplotlib"}]
    contract = {}
    embed_outline(contract, outline, {1: 1, 2: 2}, tmp_path / "outline.json")
    issues = check_deck_against_outline(deck, contract["outline"], spec=spec, contract=contract)
    assert not [i for i in issues if i["code"] in ("image_not_in_outline", "image_not_used")]


def test_embedded_outline_keeps_each_figure_once(tmp_path: Path) -> None:
    from openppt.outline import _images, embed_outline

    _png(tmp_path / "a.png")
    _png(tmp_path / "f.png")
    outline = {"topic": "t", "pages": [{"scene": "data_chart", "images": ["a.png"], "figures": ["f.png"]}]}
    contract: dict[str, Any] = {}
    embed_outline(contract, outline, {1: 1}, tmp_path / "outline.json")
    page = contract["outline"]["pages"][0]
    imgs = _images(page)
    assert len(imgs) == 2 and all(Path(p).is_absolute() for p in imgs)


# ---- templates suggest preview budget / templates preview ------------------------------------------------------------


def test_suggest_preview_budget_defers_renders(monkeypatch: pytest.MonkeyPatch) -> None:
    calls: list[bool] = []

    def fake_ensure(c: dict, _cache: Any, *, fetch: bool = True) -> dict:
        calls.append(fetch)
        if c.get("cached"):
            return {"preview": "x.png", "preview_note": ""}
        return {"preview": "new.png" if fetch else None, "preview_note": ""}

    t0 = cli._time.monotonic()
    cached, why = cli._suggest_preview({"code": "S1", "cached": True}, None, fetch=True, budget=0.0, t0=t0,
                                       ensure_preview=fake_ensure)
    assert cached["preview"] == "x.png" and why == ""  # a cached preview is always shown
    prev, why = cli._suggest_preview({"code": "S2"}, None, fetch=True, budget=0.0, t0=t0, ensure_preview=fake_ensure)
    assert prev["preview"] is None and "已用完" in why
    prev, why = cli._suggest_preview({"code": "S3"}, None, fetch=True, budget=10.0, t0=t0, ensure_preview=fake_ensure)
    assert "不够" in why  # a render needs >= 30 s of budget left
    monkeypatch.setattr(cli, "_powerpoint_render_busy", lambda: True)
    prev, why = cli._suggest_preview({"code": "S4"}, None, fetch=True, budget=90.0, t0=t0, ensure_preview=fake_ensure)
    assert "PowerPoint" in why
    # A vault sheet (no render) is still fetched while PowerPoint is busy.
    prev, why = cli._suggest_preview({"code": "D1", "preview": {"path": "a/b.jpg"}}, None, fetch=True, budget=90.0,
                                     t0=t0, ensure_preview=fake_ensure)
    assert prev["preview"] == "new.png" and why == ""


def test_suggest_never_downloads_a_whole_scientific_template(monkeypatch: pytest.MonkeyPatch) -> None:
    """A scientific record names a dataset sheet that may not be uploaded: suggest then renders only a template that is
    already local (a whole template took 11 minutes over a slow link in the round-2 smoke) and defers the rest."""
    calls: list[tuple[bool, bool, bool]] = []

    def fake_ensure(c: dict, _cache: Any, *, fetch: bool = True, download_template: bool = True,
                    render: bool = True) -> dict:
        calls.append((fetch, download_template, render))
        if not fetch:
            return {"preview": None, "preview_note": ""}
        if not c.get("local"):
            return {"preview": None, "template_not_local": True, "preview_note": "模板还没下载到本机"}
        return {"preview": "r.png" if render else None, "needs_render": not render, "preview_note": ""}

    monkeypatch.setattr(cli, "_powerpoint_render_busy", lambda: False)
    t0 = cli._time.monotonic()
    sci = {"code": "S9", "mode": "scientific", "preview": {"path": "previews/sci/S9_sheet.jpg"}}
    prev, why = cli._suggest_preview(sci, None, fetch=True, budget=90.0, t0=t0, ensure_preview=fake_ensure)
    assert prev["preview"] is None and "本机" in why
    assert all(dl is False for f, dl, _r in calls if f)  # never asked to download the template itself
    prev, why = cli._suggest_preview({**sci, "local": True}, None, fetch=True, budget=90.0, t0=t0,
                                     ensure_preview=fake_ensure)
    assert prev["preview"] == "r.png" and why == ""
    monkeypatch.setattr(cli, "_powerpoint_render_busy", lambda: True)
    prev, why = cli._suggest_preview({**sci, "local": True}, None, fetch=True, budget=90.0, t0=t0,
                                     ensure_preview=fake_ensure)
    assert prev["preview"] is None and "PowerPoint" in why


def test_rendered_sheet_without_download_never_fetches_the_template(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from openppt.scene_bank import anchor_pool as ap
    from openppt.vault import connectors

    def boom(*_a: Any, **_k: Any) -> Any:
        raise AssertionError("downloaded a whole template")

    monkeypatch.setattr(connectors.HFScientificVault, "fetch_file", boom)
    entry = {"code": "S999", "mode": "scientific", "rel": "论文答辩/none.pptx"}
    res = ap._rendered_sheet(entry, tmp_path, fetch=True, download_template=False)
    assert res["preview"] is None and res.get("template_not_local")
    res = ap.ensure_preview(entry, tmp_path, fetch=True, download_template=False, render=False)
    assert res["preview"] is None and res.get("template_not_local")


def test_templates_preview_unknown_code(capsys: pytest.CaptureFixture[str]) -> None:
    assert cli_main(["templates", "preview", "ZZ999"]) == 1
    assert "ZZ999" in capsys.readouterr().err


def test_suggest_reports_timing_and_deferred(monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]) -> None:
    from openppt.scene_bank import anchor_pool as ap

    monkeypatch.setattr(ap, "ensure_preview", lambda c, _cd=None, *, fetch=True: {"preview": None, "preview_note": ""})
    rc = cli_main(["templates", "suggest", "--topic", "企业年度营销总结汇报", "--n", "2", "--preview-budget", "0"])
    cap = capsys.readouterr()
    out = json.loads(cap.out)
    assert rc == 0 and "timing" in out
    assert set(out.get("preview_deferred") or []) == {c["code"] for c in out["candidates"]}
    assert all("templates preview" in c["preview_note"] for c in out["candidates"])
    assert "templates suggest：预览 1/" in cap.err


# ---- assemble progress -----------------------------------------------------------------------------------------------


def test_stage_clock_prints_progress_and_timing(capsys: pytest.CaptureFixture[str]) -> None:
    clock = cli._StageClock("assemble", every=0.05)
    clock.begin("plan_and_download_s", "选模板页")
    cli._time.sleep(0.12)
    clock.begin("compose_s", "拼装 3 页")
    t = clock.total()
    err = capsys.readouterr().err
    assert "assemble：选模板页…" in err and "仍在选模板页" in err and "拼装 3 页完成" in err
    assert set(t) == {"plan_and_download_s", "compose_s", "total_s"}
    cli._stop_clocks()


# ---- rewrite: text shrunk below the gate floor -----------------------------------------------------------------------


def test_rewrite_warns_when_the_fit_shrinks_body_text_below_the_gate(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    from openppt.rewriter.slot_contract import extract_slot_contract

    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    for _ in range(3):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        t = s.shapes.add_textbox(Pt(60), Pt(30), Pt(600), Pt(50))
        t.text_frame.text = "市场痛点分析"
        t.text_frame.paragraphs[0].runs[0].font.size = Pt(28)
        b = s.shapes.add_textbox(Pt(60), Pt(200), Pt(300), Pt(60))
        b.text_frame.word_wrap = True
        b.text_frame.text = "示例正文示例正文示例"
        b.text_frame.paragraphs[0].runs[0].font.size = Pt(12)
    deck = tmp_path / "deck.pptx"
    prs.save(str(deck))
    sid = [s["slot_id"] for s in extract_slot_contract(deck)["slides"][1]["slots"] if "示例" in s.get("text", "")][0]
    text = "末端配送成本高企，人工调度依赖经验，天气变化导致航线频繁取消，客户投诉率持续上升"
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps({"slides": {"2": {"slots": {sid: text}}}}, ensure_ascii=False), encoding="utf-8")
    cli_main(["rewrite", str(deck), "--spec", str(spec), "-o", str(tmp_path / "final.pptx")])
    res = json.loads(capsys.readouterr().out)
    warn = [w for w in res["spec_warnings"] if sid in w and "small_body_text" in w]
    assert warn, res["spec_warnings"]
    # The frame holds the sentence at 12pt: the fix keeps the text and sets the size (real text, no placeholder).
    assert '"sz": 12' in warn[0] and text in warn[0]
    rec = [r for r in res["text_below_gate"] if r.get("slot") == sid][0]
    assert rec["pt"] < 11.5 and rec["max_chars"] >= len(text)

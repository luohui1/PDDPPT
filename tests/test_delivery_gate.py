"""Delivery gate: one verdict for rewrite / score / audit, itemised hard issues, exit codes, template control CLI."""
from __future__ import annotations

import json
from pathlib import Path
import shutil
import zipfile
from typing import Any

from lxml import etree as ET
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches, Pt
import pytest

import openppt.cli as cli_mod
from openppt.cli import _delivery_exit_code, _template_health_block, main as cli_main
from openppt.critic.auditor import FORBIDDEN_LEAKS, audit_vendor_marks
from openppt.critic.quality_scorer import collect_hard_issues, delivery_verdict, score_presentation
from openppt.ooxml.package import A_NS, P_NS
from openppt.scene_bank import scene_validator as sv

# ---------------------------------------------------------------------------------------------------- helpers


def _bg(slide: Any, hex_rgb: str) -> None:
    csld = slide._element.find(f"{{{P_NS}}}cSld")
    bg = ET.Element(f"{{{P_NS}}}bg")
    bg_pr = ET.SubElement(bg, f"{{{P_NS}}}bgPr")
    sf = ET.SubElement(bg_pr, f"{{{A_NS}}}solidFill")
    ET.SubElement(sf, f"{{{A_NS}}}srgbClr", val=hex_rgb)
    ET.SubElement(bg_pr, f"{{{A_NS}}}effectLst")
    csld.insert(0, bg)


def _text(slide: Any, text: str, x: float, y: float, w: float, h: float, pt: float, rgb: tuple[int, int, int]) -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(pt)
    run.font.color.rgb = RGBColor(*rgb)
    return tb


def _gate_deck(path: Path) -> Path:
    """S1: 28 pt white title on a white page (unreadable). S2: vendor mark in a table cell and a shape name. S3: clean."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    _bg(s1, "FFFFFF")
    _text(s1, "白字白底的标题", 1.0, 0.6, 8.0, 1.0, 28, (255, 255, 255))
    _text(s1, "正文内容清楚可读", 1.0, 2.4, 8.0, 0.8, 16, (31, 41, 55))
    s2 = prs.slides.add_slide(blank)
    _bg(s2, "FFFFFF")
    _text(s2, "项目团队", 1.0, 0.5, 6.0, 0.8, 24, (20, 40, 90))
    tbl = s2.shapes.add_table(2, 2, Inches(1.0), Inches(2.0), Inches(8.0), Inches(1.6)).table
    for r, row in enumerate([["角色", "姓名"], ["负责人", "半刻不晚"]]):
        for c, val in enumerate(row):
            tbl.cell(r, c).text = val
    deco = _text(s2, "团队介绍", 1.0, 4.4, 4.0, 0.6, 16, (31, 41, 55))
    deco.name = "旁门左道出品"
    s3 = prs.slides.add_slide(blank)
    _bg(s3, "FFFFFF")
    _text(s3, "谢谢聆听", 3.0, 3.0, 6.0, 1.0, 36, (20, 40, 90))
    prs.save(str(path))
    return path


def _codes(items: list[dict[str, Any]]) -> set[tuple[Any, str]]:
    return {(h.get("slide"), str(h.get("code"))) for h in items}


# ---------------------------------------------------------------------------------- contrast reaches res["audit"]


def test_contrast_evidence_and_hard_list_reach_the_rewrite_audit(tmp_path: Path) -> None:
    deck = _gate_deck(tmp_path / "d.pptx")
    res: dict[str, Any] = {"audit": {"leak_count": 0, "leaks": [], "hard_issues": 0, "layout_warnings": []}}
    q = score_presentation(deck, rewrite_result=res, mode="flagship_3d")
    audit = res["audit"]
    assert any(ci["slide"] == 1 for ci in audit["contrast_issues"]), audit.get("contrast_issues")
    unread = [h for h in audit["hard_list"] if h["code"] == "unreadable_text"]
    assert [h["slide"] for h in unread] == [1]
    assert '"col": "1F2937"' in unread[0]["fix"] and "--render-dir" in unread[0]["fix"]
    assert audit["hard_issues"] == len(audit["hard_list"]) == q["hard_issues"]
    assert q["pass_gate"] is False and q["score"] <= 8.5
    status = delivery_verdict(res)
    assert status["state"] == "blocked" and "unreadable_text@S01" in status["blocking_reasons"]


def test_render_clears_a_static_contrast_false_positive(tmp_path: Path) -> None:
    deck = _gate_deck(tmp_path / "d.pptx")
    renders = tmp_path / "renders"
    renders.mkdir()
    for k in (1, 2, 3):
        im = Image.new("RGB", (1920, 1080), (255, 255, 255))
        if k == 1:  # the render shows a dark header band behind the "white" title: readable after all
            dr = ImageDraw.Draw(im)
            dr.rectangle([0, 0, 1920, 260], fill=(16, 24, 48))
            for i in range(7):  # white glyphs of the 28 pt title (box at 72, 43 pt; 2 px per pt)
                dr.rectangle([170 + i * 64, 130, 210 + i * 64, 180], fill=(255, 255, 255))
        im.save(renders / f"slide_{k:03d}.png")
    res: dict[str, Any] = {"audit": {"leak_count": 0, "leaks": [], "hard_issues": 0, "layout_warnings": []}}
    score_presentation(deck, rewrite_result=res, render_dir=renders, mode="flagship_3d")
    title = next(ci for ci in res["audit"]["contrast_issues"] if ci["slide"] == 1 and ci["pt"] >= 18)
    assert title["cleared_by_render"] is True and title["rendered_ratio"] >= 3.0
    assert not [h for h in res["audit"]["hard_list"] if h["code"] == "unreadable_text"]


def test_body_text_contrast_is_review_not_hard() -> None:
    audit = {
        "hard_issues": 0,
        "contrast_issues": [{"slide": 4, "ratio": 2.1, "min": 4.2, "pt": 12.0, "text": "浅灰小字", "bg": "FFFFFF"}],
        "layout_warnings": [],
    }
    status = delivery_verdict({"audit": audit, "rendered_visual_qa": {"rendered_slides": 5}}, render_dir="r")
    assert status["hard_list"] == []
    assert status["state"] == "visual_review_required" and "low_contrast_text@S04" in status["blocking_reasons"]


# ------------------------------------------------------------------------- one verdict for rewrite / score / audit


def test_rewrite_score_and_audit_reach_the_same_verdict(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    from openppt.rewriter.faithful_rewriter import audit_faithful_pptx

    deck = _gate_deck(tmp_path / "d.pptx")

    def fake_rewrite(src: Any, _spec: Any, out: Any) -> dict[str, Any]:
        shutil.copyfile(src, out)
        au = audit_faithful_pptx(out)
        au["visual_issues"] = 0
        return {"audit": au}

    monkeypatch.setattr(cli_mod, "rewrite_deck_in_place", fake_rewrite)
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps({"slides": {}}), encoding="utf-8")
    final = tmp_path / "final.pptx"

    rc_rw = cli_main(["rewrite", str(deck), "--spec", str(spec), "-o", str(final)])
    rw = json.loads(capsys.readouterr().out)
    rc_sc = cli_main(["score", str(final), "--mode", "flagship_3d"])
    sc = json.loads(capsys.readouterr().out)
    rc_au = cli_main(["audit", str(final), "--mode", "flagship_3d"])
    au = json.loads(capsys.readouterr().out)

    verdicts = [rw["delivery_status"], sc["delivery_status"], au["delivery_status"]]
    assert {v["state"] for v in verdicts} == {"blocked"}
    hard = _codes(verdicts[0]["hard_list"])
    assert (1, "unreadable_text") in hard and (2, "vendor_leak") in hard, hard
    assert _codes(verdicts[1]["hard_list"]) == hard == _codes(verdicts[2]["hard_list"])
    assert rw["audit"]["hard_issues"] == sc["hard_issues"] == au["hard_issues"] == len(verdicts[0]["hard_list"])
    for v in verdicts:
        assert all(h["msg"] and h["fix"] for h in v["hard_list"]), v["hard_list"]
    # One exit-code contract: the same verdict gives the same code from rewrite, score and audit.
    assert (rc_rw, rc_sc, rc_au) == (2, 2, 2)
    assert [v["exit_code"] for v in verdicts] == [2, 2, 2]


def test_exit_codes_follow_the_verdict() -> None:
    assert _delivery_exit_code({"state": "blocked"}) == 2
    assert _delivery_exit_code({"state": "blocked"}, strict=True) == 2
    assert _delivery_exit_code({"state": "visual_unverified"}) == 0
    assert _delivery_exit_code({"state": "visual_unverified"}, strict=True) == 3
    assert _delivery_exit_code({"state": "visual_review_required"}) == 5
    assert _delivery_exit_code({"state": "visual_review_required"}, strict=True) == 3
    assert _delivery_exit_code({"state": "below_quality_gate"}) == 4
    assert _delivery_exit_code({"state": "deliverable"}) == 0


# ------------------------------------------------------------------------------------------------ itemisation


def test_numbering_errors_are_hard_with_the_fix_from_the_detail() -> None:
    items = collect_hard_issues({"layout_warnings": [{
        "slide": 2, "type": "toc_number_mismatch", "severity": "error",
        "detail": "第 2 页目录编号有误（按条目顺序为 02、03）；请按条目顺序改为 01–03，每项一个编号",
    }]})
    assert items == [{
        "slide": 2, "code": "toc_number_mismatch",
        "msg": "第 2 页目录编号有误（按条目顺序为 02、03）", "fix": "请按条目顺序改为 01–03，每项一个编号",
    }]


def test_outline_divider_error_and_numbering_audit_yield_one_reason() -> None:
    audit = {"hard_issues": 0, "layout_warnings": [{
        "slide": 4, "type": "divider_number_mismatch", "severity": "error", "detail": "第 4 页过渡页编号不一致；请改为 02",
    }]}
    oc = {"issues": [{
        "level": "error", "page": 4, "slide": 4, "code": "divider_number_wrong",
        "msg": "第4页过渡页章节号写成 03，大纲是第 2 章", "fix": "把过渡页编号改成 02",
    }]}
    status = delivery_verdict({"audit": audit, "outline_check": oc})
    assert [(h["slide"], h["code"]) for h in status["hard_list"]] == [(4, "outline_mismatch")]
    assert "outline_mismatch@S04" in status["blocking_reasons"]
    assert not any(r.startswith("divider_number_mismatch") for r in status["blocking_reasons"])


def test_unexplained_producer_count_is_never_dropped() -> None:
    items = collect_hard_issues({"hard_issues": 2}, base_hard=2)
    assert [(i["code"], i["n"]) for i in items] == [("unclassified_hard_issue", 2)]
    status = delivery_verdict({"audit": {"hard_issues": 2}})
    assert status["state"] == "blocked" and status["hard_issues"] == 1


def test_rewriter_and_auditor_vendor_records_merge() -> None:
    audit = {
        "leaks": [{"slide": 3, "pattern": "慧灵办公", "where": "text", "sample": "：慧灵办公", "fix": "把第3页改掉"}],
        "vendor_leaks": [{"slide": 3, "where": "text", "token": "慧灵", "sample": "：慧灵办公", "part": "ppt/slides/slide3.xml"}],
    }
    items = collect_hard_issues(audit)
    assert [(i["slide"], i["code"], i["fix"]) for i in items] == [(3, "vendor_leak", "把第3页改掉")]


# ---------------------------------------------------------------------------------------- auditor vendor marks


def test_auditor_vendor_marks_cover_tables_layout_text_shape_names_and_theme(tmp_path: Path) -> None:
    assert "半刻不晚" not in FORBIDDEN_LEAKS  # vendor marks come from privacy.vendor_lexicon only
    prs = Presentation()
    layout = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(layout)
    tbl = s1.shapes.add_table(1, 2, Inches(1), Inches(1), Inches(4), Inches(1)).table
    tbl.cell(0, 0).text, tbl.cell(0, 1).text = "负责人", "半刻不晚"
    s1.shapes[0].name = "旁门左道出品"
    s2 = prs.slides.add_slide(layout)
    s2._element.set("showMasterSp", "0")  # hides layout / master graphics on this slide
    raw = tmp_path / "raw.pptx"
    prs.save(str(raw))

    with zipfile.ZipFile(raw) as zf:
        parts = {n: zf.read(n) for n in zf.namelist()}
    lay_name = "ppt/slideLayouts/slideLayout7.xml"
    lay = ET.fromstring(parts[lay_name])
    tree = lay.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    tree.append(ET.fromstring(
        f'<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}"><p:nvSpPr><p:cNvPr id="90" name="logo"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        '<p:spPr/><p:txBody><a:bodyPr/><a:p><a:r><a:t>亮亮图文 出品</a:t></a:r></a:p></p:txBody></p:sp>'
    ))
    parts[lay_name] = ET.tostring(lay, xml_declaration=True, encoding="UTF-8", standalone=True)
    theme = ET.fromstring(parts["ppt/theme/theme1.xml"])
    theme.set("name", "8_51PPT模板网 www.51pptmoban.com")
    parts["ppt/theme/theme1.xml"] = ET.tostring(theme, xml_declaration=True, encoding="UTF-8", standalone=True)
    deck = tmp_path / "deck.pptx"
    with zipfile.ZipFile(deck, "w") as zf:
        for n, b in parts.items():
            zf.writestr(n, b)

    marks = audit_vendor_marks(deck)
    got = {(m["where"], m["slide"]) for m in marks}
    assert ("table", 1) in got and ("shape_name", 1) in got and ("layout_text", 1) in got and ("theme_name", None) in got
    layout_hit = next(m for m in marks if m["where"] == "layout_text")
    assert layout_hit["slides"] == [1]  # slide 2 hides the layout's graphics
    assert all(m["fix"] and m["detail"] for m in marks)
    assert "openppt sanitize" in next(m for m in marks if m["where"] == "theme_name")["fix"]


# ---------------------------------------------------------------------------------------- template control CLI


@pytest.fixture
def fake_template_store(monkeypatch: pytest.MonkeyPatch) -> dict[str, Any]:
    state: dict[str, Any] = {
        "blocklist": {"C 模板": {"reason": "配色怪", "ts": 1}},
        "health": {"a.pptx": {"score": 30.0, "reasons": ["5 页空图框"]}, "b.pptx": {"score": 88.0, "reasons": []}},
        "blocked_calls": [],
    }
    monkeypatch.setattr(sv, "HEALTH_FLOOR", 50.0, raising=False)
    monkeypatch.setattr(sv, "load_template_blocklist", lambda cache_root=None: dict(state["blocklist"]), raising=False)

    # Same contract as the real store: `templates block` resolves the name to the deck and stores its rel with the
    # other names (name / code / what was typed) as aliases; unblock matches any of them.
    def block(key: str, reason: str, *, cache_root: Any = None, aliases: Any = ()) -> None:
        state["blocked_calls"].append((key, reason))
        state["blocklist"][key] = {"reason": reason, "ts": 2, "aliases": list(aliases)}

    def unblock(key: str, *, cache_root: Any = None, aliases: Any = ()) -> bool:
        asked = {key, *aliases}
        hit = [k for k, v in state["blocklist"].items() if asked & {k, *(v.get("aliases") or [])}]
        for k in hit:
            state["blocklist"].pop(k)
        return bool(hit)

    monkeypatch.setattr(sv, "block_template", block, raising=False)
    monkeypatch.setattr(sv, "unblock_template", unblock, raising=False)
    monkeypatch.setattr(sv, "deck_health", lambda rel, cache_root=None: state["health"].get(rel), raising=False)
    monkeypatch.setattr(sv, "apply_chapter_geometry", lambda bank, cache_root=None: None)
    bank = {"decks": [
        {"rel": "a.pptx", "name": "A 模板"}, {"rel": "b.pptx", "name": "B 模板"}, {"rel": "c.pptx", "name": "C 模板"},
    ]}
    monkeypatch.setattr(cli_mod, "load_cool_bank", lambda cache_dir=None: json.loads(json.dumps(bank)))
    monkeypatch.setattr(cli_mod, "build_or_load_scientific_bank", lambda cache_dir=None: {"decks": []})
    monkeypatch.setattr(cli_mod, "_cached_manifest_decks", lambda cache_dir=None: [("flagship_3d", "b.pptx", "D002"), ("scientific", "templates/z.pptx", "S009")])
    return state


def test_templates_health_list_block_unblock(fake_template_store: dict[str, Any], capsys: pytest.CaptureFixture[str]) -> None:
    assert cli_main(["templates", "health"]) == 0
    out = json.loads(capsys.readouterr().out)
    assert [(t["name"], t["health"], bool(t["blocked"])) for t in out["templates"]] == [("A 模板", 30.0, False), ("C 模板", None, True)]
    assert out["templates"][0]["reasons"] == ["5 页空图框"] and out["health_floor"] == 50.0

    assert cli_main(["templates", "list"]) == 0
    assert [t["name"] for t in json.loads(capsys.readouterr().out)["templates"]] == ["B 模板"]
    assert cli_main(["templates", "list", "--all"]) == 0
    assert len(json.loads(capsys.readouterr().out)["templates"]) == 3

    # The name is resolved to the template first: the block is stored under its rel (what the planners match).
    assert cli_main(["templates", "block", "B 模板", "--reason", "页眉错位"]) == 0
    assert fake_template_store["blocked_calls"] == [("b.pptx", "页眉错位")]
    assert json.loads(capsys.readouterr().out)["templates"][0]["code"] == "D002"
    assert cli_main(["templates", "unblock", "b.pptx"]) == 0  # blocked by name, unblocked by rel
    capsys.readouterr()
    assert cli_main(["templates", "block", "D002", "--reason", "页眉错位"]) == 0  # by vault code
    capsys.readouterr()
    assert cli_main(["templates", "unblock", "B 模板"]) == 0
    capsys.readouterr()
    # A template the manifest lists but that is not downloaded yet: blocked by its rel, which its bank entry keeps.
    assert cli_main(["templates", "block", "S009", "--reason", "水印"]) == 0
    assert fake_template_store["blocked_calls"][-1] == ("templates/z.pptx", "水印")
    capsys.readouterr()
    assert cli_main(["templates", "unblock", "不存在"]) == 1
    assert "黑名单里没有" in capsys.readouterr().err


def test_templates_block_refuses_a_name_no_template_has(
    fake_template_store: dict[str, Any], capsys: pytest.CaptureFixture[str]
) -> None:
    """A typo must not leave a blocklist entry that blocks nothing while the command says it worked."""
    assert cli_main(["templates", "block", "B 模版", "--reason", "页眉错位"]) == 1
    err = capsys.readouterr().err
    assert "没有叫「B 模版」的模板" in err and "B 模板" in err  # suggests the close name
    assert fake_template_store["blocked_calls"] == []


def test_blocklist_store_matches_any_name_of_the_template(tmp_path: Path) -> None:
    sv.block_template("ms/decks/b.pptx", "页眉错位", cache_root=tmp_path, aliases=["B 模板", "D002"])
    store = sv.load_template_blocklist(tmp_path)
    assert sv.blocked_entry({"rel": "ms/decks/b.pptx", "name": "B 模板"}, store)
    assert sv.blocked_entry({"rel": "v13/b_renamed.pptx", "name": "B 模板"}, store)  # rel moved, name still blocks
    assert not sv.unblock_template("别的模板", cache_root=tmp_path)
    assert sv.unblock_template("d002", cache_root=tmp_path)  # case-insensitive vault code
    assert sv.load_template_blocklist(tmp_path) == {}
    sv.block_template("B 模板", "旧写法：按名字存", cache_root=tmp_path)
    assert sv.unblock_template("b.pptx", cache_root=tmp_path, aliases=["B 模板"])  # cli passes the deck's names


def test_templates_cli_without_the_storage_api_fails_clearly(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    monkeypatch.delattr(sv, "block_template", raising=False)
    assert cli_main(["templates", "block", "X", "--reason", "r"]) == 1
    assert "升级 openppt" in capsys.readouterr().err


def test_unhealthy_anchor_is_replanned_once(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    health = {"weak.pptx": {"score": 22.0, "reasons": ["4 页空图框"]}, "ok.pptx": {"score": 91.0, "reasons": []}}
    monkeypatch.setattr(sv, "deck_health", lambda rel, cache_root=None: health.get(rel), raising=False)
    monkeypatch.setattr(cli_mod, "_planned_dividers_fail_layout", lambda *a, **k: False)
    calls: list[dict[str, Any]] = []

    def planner(topic: str, **kw: Any) -> dict[str, Any]:
        calls.append(kw)
        rel = "weak.pptx" if len(calls) == 1 else "ok.pptx"
        return {"anchor_deck": {"rel": rel, "name": rel}, "slides": []}

    def materializer(plan: dict[str, Any], cache_dir: Any = None) -> dict[str, Any]:
        return {"anchor_pptx": "x"}

    plan, _ = cli_mod._plan_with_measured_dividers(planner, materializer, "t", {}, None)
    assert plan["anchor_deck"]["rel"] == "ok.pptx" and len(calls) == 2
    assert "健康分 22" in capsys.readouterr().err

    for kwargs, extra in (({"anchor_query": "weak"}, {}), ({}, {"include_unhealthy": True})):
        calls.clear()
        plan, _ = cli_mod._plan_with_measured_dividers(planner, materializer, "t", kwargs, None, **extra)
        assert plan["anchor_deck"]["rel"] == "weak.pptx" and len(calls) == 1


def test_assemble_template_health_block(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(
        sv, "deck_health", lambda rel, cache_root=None: {"score": 42.04, "reasons": ["空图框"]} if rel == "m.pptx" else None,
        raising=False,
    )
    assert _template_health_block({"anchor_deck": {"rel": "m.pptx", "name": "M"}}, False, None) == {
        "anchor": "M", "score": 42.0, "reasons": ["空图框"], "source": "measured",
    }
    assert _template_health_block({"anchor_deck": {"rel": "n.pptx", "name": "N"}}, False, None)["source"] == "unmeasured"
    assert _template_health_block({"anchor_deck": {"name": "mine"}}, True, None)["source"] == "user_template"

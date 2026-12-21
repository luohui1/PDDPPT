"""Delivery-gate fixes of review round 1 (B1-B8, B10).

- Title-size low contrast is hard only when the text and backdrop colours are resolved exactly from the XML (own /
  group / style / theme fills, the background inherited from layout or master); a guessed backdrop (pictures, the
  palette default) is a review item, the same in every mode.
- A render failure in `rewrite --render-dir` still prints the verdict and writes the report.
- `rewrite`, `score` and `audit` judge template words with one list (``critic.forbidden_words``); an unfilled
  ``<必填：…>`` is a hard ``must_fill_unfilled`` item with or without a spec.
- A faint-text warning the render cleared no longer holds the deck at review.
- The scientific bank index is shared with other versions: a newer one is read, never overwritten.
"""
from __future__ import annotations

import json
from pathlib import Path
import shutil
from typing import Any
import zipfile

from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
import pytest

import openppt.cli as cli_mod
from openppt.cli import main as cli_main
from openppt.critic.forbidden_words import MUST_FILL_MARK, forbidden_template_words
from openppt.critic.quality_scorer import collect_hard_issues, delivery_verdict, score_presentation
from openppt.errors import OpenPPTError
from openppt.ooxml.package import A_NS, P_NS

# ---------------------------------------------------------------------------------------------------------- helpers


def _new_prs() -> Any:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    prs.core_properties.author = "OpenPPT"  # python-pptx's own creator would be a privacy_leak
    prs.core_properties.last_modified_by = "OpenPPT"
    return prs


def _own_bg(slide: Any, hex_rgb: str) -> None:
    bg = ET.Element(f"{{{P_NS}}}bg")
    bg_pr = ET.SubElement(bg, f"{{{P_NS}}}bgPr")
    ET.SubElement(ET.SubElement(bg_pr, f"{{{A_NS}}}solidFill"), f"{{{A_NS}}}srgbClr", val=hex_rgb)
    ET.SubElement(bg_pr, f"{{{A_NS}}}effectLst")
    slide._element.find(f"{{{P_NS}}}cSld").insert(0, bg)


def _text(slide: Any, text: str, x: float, y: float, pt: float, rgb: tuple[int, int, int], w: float = 8.0) -> Any:
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(1.0))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(pt)
    run.font.color.rgb = RGBColor(*rgb)
    return tb


def _hard(res: dict[str, Any], code: str) -> list[dict[str, Any]]:
    return [h for h in res["audit"]["hard_list"] if h["code"] == code]


def _score(deck: Path, mode: str = "scientific", **kw: Any) -> dict[str, Any]:
    res: dict[str, Any] = {"audit": {"leak_count": 0, "leaks": [], "hard_issues": 0, "layout_warnings": []}}
    score_presentation(deck, rewrite_result=res, mode=mode, **kw)
    return res


# ------------------------------------------------------------------------------------------ B1 / B2: exact backdrops


def _group_fill_deck(path: Path) -> Path:
    """Gold 28 pt numbers on a navy box whose fill is ``<a:grpFill/>`` (the group's grpSpPr holds 394761)."""
    prs = _new_prs()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _own_bg(s, "F8FAFC")
    grp = s.shapes.add_group_shape()
    box = grp.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(1), Inches(3), Inches(1.2))
    run = box.text_frame.paragraphs[0].add_run()
    run.text = "目录"
    run.font.size = Pt(28)
    run.font.color.rgb = RGBColor(0xD0, 0xB2, 0x96)
    sp_pr = box._element.spPr
    for f in sp_pr.findall(f"{{{A_NS}}}solidFill"):
        sp_pr.remove(f)
    sp_pr.find(f"{{{A_NS}}}prstGeom").addnext(ET.Element(f"{{{A_NS}}}grpFill"))
    grp_pr = grp._element.find(f"{{{P_NS}}}grpSpPr")
    fill = ET.Element(f"{{{A_NS}}}solidFill")
    ET.SubElement(fill, f"{{{A_NS}}}srgbClr", val="394761")
    grp_pr.find(f"{{{A_NS}}}xfrm").addnext(fill)
    prs.save(str(path))
    return path


def test_group_fill_backdrop_is_resolved_not_guessed(tmp_path: Path) -> None:
    res = _score(_group_fill_deck(tmp_path / "g.pptx"))
    assert not _hard(res, "unreadable_text"), res["audit"]["hard_list"]
    assert not [c for c in res["audit"].get("contrast_issues") or [] if c.get("text", "").startswith("目录")]


def test_picture_backdrop_is_review_not_hard(tmp_path: Path) -> None:
    img = tmp_path / "white.png"
    Image.new("RGB", (800, 450), (250, 250, 250)).save(img)
    prs = _new_prs()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _own_bg(s, "FFFFFF")
    s.shapes.add_picture(str(img), Inches(0.5), Inches(0.5), Inches(9), Inches(5))
    _text(s, "图片上的白色标题", 1.0, 1.0, 32, (255, 255, 255))
    deck = tmp_path / "p.pptx"
    prs.save(str(deck))
    res = _score(deck)
    assert not _hard(res, "unreadable_text"), res["audit"]["hard_list"]
    ci = [c for c in res["audit"]["contrast_issues"] if str(c.get("text", "")).startswith("图片上")]
    assert ci and ci[0]["bg_exact"] is False  # still reported, as a review item a render can confirm
    status = delivery_verdict(res)
    assert status["state"] != "blocked"


@pytest.mark.parametrize("mode", ["scientific", "flagship_3d"])
def test_master_background_is_exact_whatever_the_mode(tmp_path: Path, mode: str) -> None:
    """No own <p:bg>: python-pptx's master paints bg1 (white). The verdict must not depend on the palette's guess."""
    prs = _new_prs()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _text(s, "深色标题看得清", 1.0, 0.6, 32, (0x1F, 0x29, 0x37))
    _text(s, "白字白底看不见", 1.0, 3.0, 32, (255, 255, 255))
    deck = tmp_path / "m.pptx"
    prs.save(str(deck))
    res = _score(deck, mode=mode)
    unread = _hard(res, "unreadable_text")
    assert [u["slide"] for u in unread] == [1] and "白字白底" in unread[0]["msg"], unread
    assert '"col": "1F2937"' in unread[0]["fix"]  # dark text on the (exact) white page


# --------------------------------------------------------------------------------------- B4: render failure in rewrite


def _clean_deck(path: Path, extra: str = "") -> Path:
    prs = _new_prs()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _own_bg(s, "FFFFFF")
    _text(s, "低空物流调度系统", 1.0, 0.6, 32, (0x1F, 0x29, 0x37))
    if extra:
        _text(s, extra, 1.0, 2.4, 18, (0x1F, 0x29, 0x37), w=10.0)
    prs.save(str(path))
    return _drop_thumbnail(path)


def _drop_thumbnail(path: Path) -> Path:
    """python-pptx's default package carries docProps/thumbnail.jpeg, a tracking part the privacy audit flags."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist() if n != "docProps/thumbnail.jpeg"}
    rels = ET.fromstring(parts["_rels/.rels"])
    for r in list(rels):
        if r.get("Target", "").endswith("thumbnail.jpeg"):
            rels.remove(r)
    parts["_rels/.rels"] = ET.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in parts.items():
            z.writestr(n, b)
    return path


def _fake_rewrite(monkeypatch: pytest.MonkeyPatch) -> None:
    from openppt.rewriter.faithful_rewriter import audit_faithful_pptx

    def fake_rewrite(src: Any, _spec: Any, out: Any) -> dict[str, Any]:
        shutil.copyfile(src, out)
        au = audit_faithful_pptx(out)
        au["visual_issues"] = 0
        return {"audit": au}

    monkeypatch.setattr(cli_mod, "rewrite_deck_in_place", fake_rewrite)


@pytest.mark.parametrize("code", ["RENDERER_UNAVAILABLE", "RENDER_FAILED"])
def test_rewrite_render_failure_still_prints_the_verdict(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str], code: str
) -> None:
    _fake_rewrite(monkeypatch)

    def no_renderer(*_a: Any, **_k: Any) -> dict[str, Any]:
        raise OpenPPTError(code, "no PowerPoint / LibreOffice")

    monkeypatch.setattr(cli_mod, "render_pptx_to_pngs", no_renderer)
    spec = tmp_path / "spec.json"
    spec.write_text(json.dumps({"slides": {}}), encoding="utf-8")
    renders = tmp_path / "renders"
    renders.mkdir()
    Image.new("RGB", (1920, 1080), (0, 0, 0)).save(renders / "slide_001.png")  # an earlier round's PNG
    report = tmp_path / "rep.json"

    deck = _clean_deck(tmp_path / "ok.pptx")
    rc = cli_main(["rewrite", str(deck), "--spec", str(spec), "-o", str(tmp_path / "f.pptx"),
                   "--render-dir", str(renders), "--report", str(report)])
    out = json.loads(capsys.readouterr().out)
    st = out["delivery_status"]
    assert rc == 0 and st["state"] == "visual_unverified", st
    assert st["render_error"]["code"] == code and out["render_error"]["code"] == code
    # No renderer: deliver and say so. A failed export: close PowerPoint and retry once first.
    assert "没经过渲染核验" in st["next_step"] and ("重跑一次" in st["next_step"]) == (code != "RENDERER_UNAVAILABLE")
    assert json.loads(report.read_text(encoding="utf-8"))["delivery_status"]["state"] == "visual_unverified"

    bad = _clean_deck(tmp_path / "bad.pptx", extra="Lorem ipsum dolor sit amet")
    rc = cli_main(["rewrite", str(bad), "--spec", str(spec), "-o", str(tmp_path / "f2.pptx"),
                   "--render-dir", str(renders), "--report", str(report)])
    st = json.loads(capsys.readouterr().out)["delivery_status"]
    assert rc == 2 and st["state"] == "blocked" and st["hard_list"], st  # the hard list is not hidden by the failure


# ------------------------------------------------------------------------------- B5: one list of template words


def test_forbidden_words_are_one_list_for_every_command() -> None:
    contract = {"detected_donor_brands": ["浙大", "启明星科技", "logo:emblem"], "mode": "scientific"}
    spec = {"extra_forbidden": ["旧品牌", "<必填："], "slides": {"1": {"t": "合作单位：启明星科技"}}}
    words = forbidden_template_words(spec, contract)
    # Short brands and brands the filler wrote into the spec stay forbidden; logo entries are not words.
    assert words == ["旧品牌", MUST_FILL_MARK, "浙大", "启明星科技"]
    # The user's own outline naming the template's school: that word is the user's.
    own = {**contract, "outline": {"topic": "浙大团队的低空物流研究", "pages": [{"title": "浙大团队研究进展"}]}}
    assert "浙大" not in forbidden_template_words(spec, own) and "启明星科技" in forbidden_template_words(spec, own)
    # A custom user template's brands are the user's; no spec still checks the must-fill marker.
    assert forbidden_template_words(None, {**contract, "custom_user_template": True}) == [MUST_FILL_MARK]


def test_score_and_audit_judge_short_and_spec_written_brands(
    tmp_path: Path, capsys: pytest.CaptureFixture[str]
) -> None:
    deck = _clean_deck(tmp_path / "d.pptx", extra="合作单位：启明星科技；浙大团队研究进展")
    c_p, s_p = tmp_path / "contract.json", tmp_path / "spec.json"
    c_p.write_text(json.dumps({"detected_donor_brands": ["浙大", "启明星科技"], "mode": "scientific"}), encoding="utf-8")
    s_p.write_text(json.dumps({"slides": {"1": {"t": "合作单位：启明星科技；浙大团队研究进展"}}}), encoding="utf-8")
    verdicts = []
    for cmd in ("score", "audit"):
        cli_main([cmd, str(deck), "--contract", str(c_p), "--spec", str(s_p)])
        verdicts.append(json.loads(capsys.readouterr().out)["delivery_status"])
    for st in verdicts:
        msgs = " ".join(h["msg"] for h in st["hard_list"] if h["code"] == "template_text_leak")
        assert st["state"] == "blocked" and "浙大" in msgs and "启明星科技" in msgs, st["hard_list"]
    assert [h["code"] for h in verdicts[0]["hard_list"]] == [h["code"] for h in verdicts[1]["hard_list"]]


# ------------------------------------------------------------------------------------ B6: faint text cleared by render


def test_faint_warning_cleared_by_render_does_not_hold_the_deck() -> None:
    lw = {"slide": 2, "type": "faint_low_contrast_text", "pt": 28.0, "text": "章节标题", "box_pt": [60, 40, 300, 50],
          "contrast_ratio": 1.6, "rendered_ratio": 6.1, "cleared_by_render": True}
    res = {
        "audit": {"hard_issues": 0, "leaks": [], "layout_warnings": [lw], "visual_risks": [{**lw, "cleared_by_render": False}]},
        "rendered_visual_qa": {"rendered_slides": 3},
        "quality_score": {"pass_gate": True, "score": 9.0, "min_pass_score": 8.0},
    }
    status = delivery_verdict(res, render_dir="r")
    assert status["state"] == "deliverable", status
    still = {**lw, "cleared_by_render": False, "rendered_ratio": None}
    res["audit"]["layout_warnings"] = [still]
    res["audit"]["visual_risks"] = []
    assert delivery_verdict(res, render_dir="r")["state"] == "visual_review_required"


# ----------------------------------------------------------------------------------------- B7: unfilled must-fill


def test_must_fill_records_become_one_hard_item_per_page() -> None:
    sample = "汇报人：<必填：汇报人>"
    audit = {
        "hard_issues": 3,
        "must_fill_unfilled": [
            {"slide": 1, "code": "must_fill_unfilled", "token": MUST_FILL_MARK, "sample": sample, "fix": "第1页写汇报人"},
            {"slide": 1, "code": "must_fill_unfilled", "token": "张三", "sample": "主讲人：张三", "fix": "第1页写主讲人"},
        ],
        "leaks": [{"slide": 1, "token": MUST_FILL_MARK, "sample": sample}],
    }
    hard = collect_hard_issues(audit)
    assert [(h["slide"], h["code"]) for h in hard] == [(1, "must_fill_unfilled")], hard
    assert "汇报人" in hard[0]["msg"] and "主讲人" in hard[0]["msg"] and hard[0]["fix"]


@pytest.mark.parametrize("cmd", ["score", "audit"])
def test_must_fill_marker_is_hard_without_a_spec(tmp_path: Path, capsys: pytest.CaptureFixture[str], cmd: str) -> None:
    deck = _clean_deck(tmp_path / "d.pptx", extra="汇报人：<必填：汇报人>")
    rc = cli_main([cmd, str(deck), "--mode", "scientific"])
    st = json.loads(capsys.readouterr().out)["delivery_status"]
    assert st["state"] == "blocked" and rc in (2, 4), st
    assert [(h["slide"], h["code"]) for h in st["hard_list"] if "必填" in h["msg"]] == [(1, "must_fill_unfilled")]


# ------------------------------------------------------------------------------- B8: shared scientific bank index


def _bank_root(tmp_path: Path, version: str, total_files: int) -> tuple[Path, Path]:
    """A cache with one real 16:9 template and a shared index of ``version`` that counted ``total_files``."""
    root = tmp_path / "hf_scientific"
    (root / "templates").mkdir(parents=True)
    _clean_deck(root / "templates" / "x.pptx")
    idx = root / "scientific_slide_bank.json"
    idx.write_text(json.dumps({
        "version": version, "total_files": total_files,
        "decks": [{"rel": "templates/x.pptx", "name": "X 模板", "slides": [{"p": 1, "table_cols": 0, "max_pt": 40}]}],
    }, ensure_ascii=False), encoding="utf-8")
    return root, idx


def test_newer_shared_bank_index_is_read_not_rewritten(tmp_path: Path) -> None:
    from openppt.scene_bank.scientific_bank import build_or_load_scientific_bank

    root, idx = _bank_root(tmp_path, "scientific_slide_bank_v5", 1)  # newer than this build (v4)
    before = idx.read_bytes()
    bank = build_or_load_scientific_bank(root)
    assert bank["version"] == "scientific_slide_bank_v5" and any(d["rel"] == "templates/x.pptx" for d in bank["decks"])
    assert idx.read_bytes() == before


def test_stale_newer_index_rescans_into_a_side_file(tmp_path: Path) -> None:
    from openppt.scene_bank.scientific_bank import _SCI_BANK_VERSION, build_or_load_scientific_bank

    root, idx = _bank_root(tmp_path, "scientific_slide_bank_v9", 5)  # newer, but counts other files: stale
    before = idx.read_bytes()
    build_or_load_scientific_bank(root)
    assert idx.read_bytes() == before  # never downgraded
    side = root / f"scientific_slide_bank.{_SCI_BANK_VERSION}.json"
    assert json.loads(side.read_text(encoding="utf-8"))["version"] == _SCI_BANK_VERSION
    build_or_load_scientific_bank(root)  # the side file is this version's index from now on
    assert idx.read_bytes() == before


def test_older_shared_index_is_still_rebuilt_in_place(tmp_path: Path) -> None:
    from openppt.scene_bank.scientific_bank import _SCI_BANK_VERSION, build_or_load_scientific_bank

    root, idx = _bank_root(tmp_path, "scientific_slide_bank_v1", 5)
    build_or_load_scientific_bank(root)
    assert json.loads(idx.read_text(encoding="utf-8"))["version"] == _SCI_BANK_VERSION


# ------------------------------------------------------------------------------- B10: anchor query matching nothing


def test_unmatched_anchor_query_warns_and_keeps_the_health_replan(
    monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    from openppt.scene_bank import scene_validator as sv

    health = {"weak.pptx": {"score": 22.0, "reasons": ["4 页空图框"]}}
    monkeypatch.setattr(sv, "deck_health", lambda rel, cache_root=None: health.get(rel), raising=False)
    monkeypatch.setattr(cli_mod, "_planned_dividers_fail_layout", lambda *a, **k: False)
    calls: list[dict[str, Any]] = []

    def planner(topic: str, **kw: Any) -> dict[str, Any]:
        calls.append(kw)
        rel = "weak.pptx" if len(calls) == 1 else "ok.pptx"
        return {"anchor_deck": {"rel": rel, "name": rel}, "slides": [], "anchor_query_unmatched": kw["anchor_query"]}

    plan, _ = cli_mod._plan_with_measured_dividers(
        planner, lambda plan, cache_dir=None: {}, "t", {"anchor_query": "深蓝金X"}, None,
    )
    err = capsys.readouterr().err
    assert plan["anchor_deck"]["rel"] == "ok.pptx" and len(calls) == 2
    assert err.count("没有匹配到任何模板") == 1 and "健康分 22" in err


# ----------------------------------------------------------------------------------------------- B3: SKILL step 0


def test_skill_version_check_never_installs_from_github() -> None:
    text = (Path(__file__).resolve().parents[1] / "SKILL.md").read_text(encoding="utf-8")
    step0 = text.split("## 0.", 1)[1].split("## 1.", 1)[0]
    assert "pip install" not in step0 and "git+https" not in step0
    assert "bin/openppt_race.py" in step0

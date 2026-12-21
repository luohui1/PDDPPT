"""Outline closed loop through the CLI: `outline new / check`, `assemble --outline` (refusals before planning, plan
arguments, post-assembly fit check + annotation), the `rewrite` / `score` outline checks, `swap-slide` keeping the
outline, and the brief path refusing unknown archetypes. Everything runs offline (planners and heavy steps are
monkeypatched; decks are tiny python-pptx files)."""
from __future__ import annotations

import json
from pathlib import Path
import shutil
from typing import Any

import pytest
from pptx import Presentation
from pptx.util import Inches, Pt

import openppt.cli as cli_mod
from openppt.cli import main as cli_main
from openppt.outline import embed_outline, load_outline


class _Stop(Exception):
    """Raised by a fake planner once it has recorded its arguments."""


def _outline(**over: Any) -> dict[str, Any]:
    o: dict[str, Any] = {
        "topic": "低空物流智能调度系统",
        "mode": "scientific",
        "pages": [
            {"scene": "cover", "title": "低空物流智能调度系统", "subtitle": "汇报人：张三"},
            {
                "scene": "pain_points",
                "title": "调度延迟拖慢末端配送",
                "items": [
                    {"head": "航线冲突", "body": "多机同时起降时排队等待"},
                    {"head": "天气多变", "body": "临时改航缺少统一调度"},
                    {"head": "人工排班", "body": "高峰时段调度员不足"},
                ],
            },
            {
                "scene": "experimental_results",
                "title": "新调度算法把延迟降到一半",
                "data": {
                    "categories": ["基线", "本文"],
                    "series": [{"name": "平均延迟", "values": [12, 6]}],
                    "unit": "分钟",
                    "source": "本文实验",
                },
            },
            {"scene": "closing", "title": "感谢聆听，敬请指正"},
        ],
    }
    o.update(over)
    return o


def _write_outline(path: Path, outline: dict[str, Any]) -> Path:
    path.write_text(json.dumps(outline, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def _text(slide: Any, text: str, y: float, pt: float = 24.0) -> None:
    tb = slide.shapes.add_textbox(Inches(1.0), Inches(y), Inches(8.0), Inches(0.9))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = text
    run.font.size = Pt(pt)


def _deck(path: Path, slides: list[list[str]]) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    for lines in slides:
        s = prs.slides.add_slide(prs.slide_layouts[6])
        for k, line in enumerate(lines):
            _text(s, line, 0.8 + k * 1.1, pt=36 if k == 0 else 18)
    prs.save(str(path))
    return path


def _no_planning(monkeypatch: pytest.MonkeyPatch) -> None:
    def _boom(*_a: Any, **_kw: Any) -> Any:
        raise AssertionError("assembly must be refused before planning")

    for name in ("plan_flagship_deck", "plan_scientific_deck", "plan_and_materialize_custom_template"):
        monkeypatch.setattr(cli_mod, name, _boom)


# ---- outline new / check ---------------------------------------------------------------------------------------

def test_outline_new_writes_skeleton_and_refuses_overwrite(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    out = tmp_path / "work" / "outline.json"
    assert cli_main(["outline", "new", "--genre", "毕业答辩", "--pages", "12", "-o", str(out)]) == 0
    info = json.loads(capsys.readouterr().out)
    sk = json.loads(out.read_text(encoding="utf-8"))
    assert info["pages"] == len(sk["pages"]) == 12
    assert info["genre"] == sk["genre"] == "答辩"
    assert info["mode"] == "scientific"
    assert Path(info["outline"]) == out.resolve()

    # A filled outline must not be clobbered by re-running `new`.
    out.write_text('{"topic": "已填好"}', encoding="utf-8")
    assert cli_main(["outline", "new", "--genre", "路演", "-o", str(out)]) == 1
    assert "已存在" in capsys.readouterr().err
    assert json.loads(out.read_text(encoding="utf-8")) == {"topic": "已填好"}
    assert cli_main(["outline", "new", "--genre", "路演", "--topic", "智慧农业", "-o", str(out), "--force"]) == 0
    capsys.readouterr()
    sk2 = json.loads(out.read_text(encoding="utf-8"))
    assert sk2["mode"] == "flagship_3d" and sk2["topic"] == "智慧农业"


def test_outline_new_unknown_genre_is_one_line_error(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    out = tmp_path / "o.json"
    assert cli_main(["outline", "new", "--genre", "不存在的类型", "-o", str(out)]) == 1
    err = capsys.readouterr().err
    assert "未知文稿类型" in err and "答辩" in err and "Traceback" not in err
    assert not out.exists()


def test_outline_check_exit_codes_and_plan(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    sk = tmp_path / "skeleton.json"
    assert cli_main(["outline", "new", "--genre", "组会", "-o", str(sk)]) == 0
    capsys.readouterr()
    assert cli_main(["outline", "check", str(sk)]) == 1
    res = json.loads(capsys.readouterr().out)
    assert res["ok"] is False and res["errors"] > 0
    assert any(i["code"] == "placeholder_left" for i in res["issues"])
    assert set(res) >= {"ok", "errors", "warnings", "issues", "plan"}

    good = _write_outline(tmp_path / "good.json", _outline())
    assert cli_main(["outline", "check", str(good)]) == 0
    res = json.loads(capsys.readouterr().out)
    assert res["ok"] is True and res["errors"] == 0
    assert res["plan"]["scenes"] == ["cover", "pain_points", "experimental_results", "closing"]
    assert res["plan"]["counts"] == [None, 3, None, None]
    assert res["plan"]["photos"] == [None, 0, 0, None]
    assert res["plan"]["mode"] == "scientific"


def test_outline_check_broken_json_is_one_line_error(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    bad = tmp_path / "bad.json"
    bad.write_text("{\"topic\": ", encoding="utf-8")
    assert cli_main(["outline", "check", str(bad)]) == 1
    err = capsys.readouterr().err
    assert "不是合法 JSON" in err and "Traceback" not in err


# ---- assemble --outline: refusals before any planning ------------------------------------------------------------

@pytest.mark.parametrize(
    "extra",
    [
        ["--scenes", "cover,pain_points,closing"],
        ["--counts", "0,3,0"],
        ["--chapters", "背景,方法"],
        ["--photos", "0,1,0"],
        ["--slides", "1,2,3"],
    ],
)
def test_assemble_outline_refuses_conflicting_flags(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], monkeypatch: pytest.MonkeyPatch, extra: list[str]
) -> None:
    _no_planning(monkeypatch)
    o = _write_outline(tmp_path / "outline.json", _outline())
    rc = cli_main([
        "assemble", "--outline", str(o), *extra, "--skip-fonts",
        "-o", str(tmp_path / "a.pptx"), "--contract", str(tmp_path / "c.json"),
    ])
    assert rc == 1
    err = capsys.readouterr().err
    assert "--outline 不能和" in err and extra[0] in err
    assert not (tmp_path / "a.pptx").exists()


def test_assemble_outline_with_errors_is_refused(
    tmp_path: Path, capsys: pytest.CaptureFixture[str], monkeypatch: pytest.MonkeyPatch
) -> None:
    _no_planning(monkeypatch)
    bad = _outline()
    bad["pages"][1]["title"] = "<一句话结论>"  # unfilled placeholder
    bad["pages"][2].pop("data")  # experimental_results without evidence
    o = _write_outline(tmp_path / "outline.json", bad)
    rc = cli_main([
        "assemble", "--outline", str(o), "--skip-fonts",
        "-o", str(tmp_path / "a.pptx"), "--contract", str(tmp_path / "c.json"),
    ])
    assert rc == 1
    err = capsys.readouterr().err
    assert "没有组装" in err and "[错误]" in err and "占位" in err
    assert not (tmp_path / "a.pptx").exists() and not (tmp_path / "c.json").exists()


def test_assemble_without_topic_or_outline_is_a_usage_error(capsys: pytest.CaptureFixture[str]) -> None:
    with pytest.raises(SystemExit) as exc:
        cli_main(["assemble", "-o", "x.pptx", "--contract", "c.json"])
    assert exc.value.code == 2
    assert "--topic" in capsys.readouterr().err


# ---- assemble: planner arguments ---------------------------------------------------------------------------------

def _capture_planner(monkeypatch: pytest.MonkeyPatch, name: str, with_photos: bool = True) -> dict[str, Any]:
    seen: dict[str, Any] = {}

    if with_photos:
        def fake(topic: str, *, scene_photos: Any = None, **kw: Any) -> Any:
            seen.update(kw, topic=topic, scene_photos=scene_photos)
            raise _Stop()
    else:
        def fake(topic: str, **kw: Any) -> Any:  # an older planner without the parameter
            seen.update(kw, topic=topic)
            raise _Stop()

    monkeypatch.setattr(cli_mod, name, fake)
    return seen


def test_assemble_outline_drives_planner_arguments(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    seen = _capture_planner(monkeypatch, "plan_scientific_deck")
    o = _write_outline(tmp_path / "outline.json", _outline())
    with pytest.raises(_Stop):
        cli_main([
            "assemble", "--outline", str(o), "--skip-fonts", "--cache-dir", str(tmp_path / "cache"),
            "-o", str(tmp_path / "a.pptx"), "--contract", str(tmp_path / "c.json"),
        ])
    assert seen["topic"] == "低空物流智能调度系统"
    assert seen["scenes"] == ["cover", "pain_points", "experimental_results", "closing"]
    assert seen["scene_counts"] == [None, 3, None, None]
    assert seen["scene_photos"] == [None, 0, 0, None]


def test_assemble_outline_mode_wins_and_photos_flag_without_outline(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    seen_sci = _capture_planner(monkeypatch, "plan_scientific_deck")
    o = _write_outline(tmp_path / "outline.json", _outline())
    with pytest.raises(_Stop):
        cli_main([
            "assemble", "--outline", str(o), "--mode", "flagship_3d", "--skip-fonts",
            "--cache-dir", str(tmp_path / "cache"),
            "-o", str(tmp_path / "a.pptx"), "--contract", str(tmp_path / "c.json"),
        ])
    assert seen_sci["scenes"][0] == "cover"
    assert "按大纲用 scientific" in capsys.readouterr().err

    # Without --outline: --photos is parsed like --counts and handed to the planner.
    seen_flag = _capture_planner(monkeypatch, "plan_flagship_deck")
    with pytest.raises(_Stop):
        cli_main([
            "assemble", "--topic", "智慧农业", "--scenes", "cover,pain_points,closing", "--counts", "0,3,0",
            "--photos", "0,2,0", "--skip-fonts", "--cache-dir", str(tmp_path / "cache"),
            "-o", str(tmp_path / "b.pptx"), "--contract", str(tmp_path / "d.json"),
        ])
    assert seen_flag["topic"] == "智慧农业"
    assert seen_flag["scene_counts"] == [0, 3, 0]
    assert seen_flag["scene_photos"] == [0, 2, 0]

    # Without --photos the planner call is exactly as before (no scene_photos keyword).
    seen_old = _capture_planner(monkeypatch, "plan_flagship_deck", with_photos=False)
    with pytest.raises(_Stop):
        cli_main([
            "assemble", "--topic", "智慧农业", "--scenes", "cover,closing", "--skip-fonts",
            "--cache-dir", str(tmp_path / "cache"),
            "-o", str(tmp_path / "e.pptx"), "--contract", str(tmp_path / "f.json"),
        ])
    assert "scene_photos" not in seen_old and seen_old["scenes"] == ["cover", "closing"]


# ---- assemble --outline end to end (fake plan on a tiny local anchor) --------------------------------------------

def _fake_anchor(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    _text(s1, "示例封面标题", 2.0, pt=40)
    s2 = prs.slides.add_slide(blank)
    _text(s2, "示例页面标题", 0.5, pt=28)
    for i in range(3):
        tb = s2.shapes.add_textbox(Inches(0.8 + i * 4.0), Inches(2.5), Inches(3.6), Inches(1.4))
        r = tb.text_frame.paragraphs[0].add_run()
        r.text = f"要点{i + 1}说明文字"
        r.font.size = Pt(16)
    s3 = prs.slides.add_slide(blank)
    _text(s3, "感谢聆听", 2.6, pt=40)
    p = tmp_path / "anchor.pptx"
    prs.save(str(p))
    return p


def test_assemble_outline_end_to_end_fit_annotate_embed(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    anchor = _fake_anchor(tmp_path)
    # The template has no page for the experimental_results page (requested index 3): it is a gap.
    fake_plan = {
        "mode": "scientific",
        "custom_user_template": False,
        "resolved_style": "nsfc_navy",
        "font_profile": {},
        "anchor_deck": {"name": "FakeAnchor", "rel": "FakeAnchor.pptx", "color_family": "nsfc_navy"},
        "assembly_policy": {
            "max_donors": 0,
            "anchor_only": True,
            "scene_gaps": [{"requested_index": 3, "scene": "experimental_results", "reason": "anchor_has_no_fitting_page"}],
        },
        "slides": [
            {"out_slide": 1, "target_scene": "cover", "source_role": "anchor", "deck_name": "FakeAnchor", "orig_p": 1},
            {"out_slide": 2, "target_scene": "pain_points", "source_role": "anchor", "deck_name": "FakeAnchor", "orig_p": 2},
            {"out_slide": 3, "target_scene": "closing", "source_role": "anchor", "deck_name": "FakeAnchor", "orig_p": 3},
        ],
    }
    seq = [
        {"src": str(anchor), "slide": k, "orig_p": k, "source_role": "anchor", "target_scene": sc, "color_family": "nsfc_navy"}
        for k, sc in ((1, "cover"), (2, "pain_points"), (3, "closing"))
    ]
    fake_recipe = {
        "mode": "scientific",
        "resolved_style": "nsfc_navy",
        "font_profile": {},
        "anchor_pptx": str(anchor),
        "anchor_color_family": "nsfc_navy",
        "bg_mode": "donor",
        "strip_timing_audio": True,
        "sequence": seq,
    }
    seen: dict[str, Any] = {}

    def fake_planner(topic: str, *, scene_photos: Any = None, **kw: Any) -> dict[str, Any]:
        seen.update(kw, topic=topic, scene_photos=scene_photos)
        return json.loads(json.dumps(fake_plan))

    monkeypatch.setattr(cli_mod, "plan_scientific_deck", fake_planner)
    monkeypatch.setattr(cli_mod, "materialize_scientific_plan", lambda *_a, **_kw: json.loads(json.dumps(fake_recipe)))
    # One auto-repair swap that edits the spec template on disk: the outline step must start from that file.
    monkeypatch.setattr(
        cli_mod,
        "verify_contract_scene_structures",
        lambda _c: [{"slide": 2, "target_scene": "pain_points", "reason": "test_swap", "basis": "structure"}],
    )

    def fake_swap(_pptx: Any, c_path: Any, *, slide_num: int, spec_template_path: Any = None, **_kw: Any) -> dict[str, Any]:
        st = Path(spec_template_path)
        tpl = json.loads(st.read_text(encoding="utf-8"))
        tpl["slides"][str(slide_num)]["_swapped_marker"] = True
        st.write_text(json.dumps(tpl, ensure_ascii=False), encoding="utf-8")
        return {"previous_source": "FakeAnchor P2", "new_source": "FakeAnchor P2'"}

    monkeypatch.setattr(cli_mod, "swap_single_slide_in_assembled", fake_swap)

    o = _write_outline(tmp_path / "outline.json", _outline())
    out_p, c_p, st_p = tmp_path / "assembled.pptx", tmp_path / "contract.json", tmp_path / "spec_template.json"
    rc = cli_main([
        "assemble", "--outline", str(o), "--skip-fonts", "--cache-dir", str(tmp_path / "cache"),
        "-o", str(out_p), "--contract", str(c_p), "--spec-template", str(st_p),
    ])
    # an outline page without a slide stops assemble with its own exit code (files still written to inspect)
    assert rc == cli_mod.ASSEMBLE_PAGES_DROPPED_EXIT
    cap = capsys.readouterr()
    report = json.loads(cap.out)
    assert report["pages_dropped"]["pages"] == [3] and "停一下" in cap.err
    assert seen["scene_photos"] == [None, 0, 0, None]

    fit = report["outline_fit"]
    assert fit["page_map"] == {"1": 1, "2": 2, "3": None, "4": 3}
    assert fit["ok"] is False and any(i["code"] == "page_dropped" and i["page"] == 3 for i in fit["issues"])
    assert report["outline"] == str(o.resolve())
    assert "大纲对照" in cap.err
    assert report["auto_repaired_slides"] and report["auto_repaired_slides"][0]["slide"] == 2

    contract = json.loads(c_p.read_text(encoding="utf-8"))
    assert contract["topic"] == "低空物流智能调度系统"
    block = contract["outline"]
    assert block["page_map"] == {"1": 1, "2": 2, "3": None, "4": 3}
    assert block["path"] == str(o.resolve())
    assert len(block["pages"]) == 4 and "_base_dir" not in json.dumps(block)

    spec = json.loads(st_p.read_text(encoding="utf-8"))
    s2 = spec["slides"]["2"]
    assert s2.get("_swapped_marker") is True  # re-read after the auto swap, not the stale in-memory copy
    assert s2["_outline"]["page"] == 2 and s2["_outline"]["title"] == "调度延迟拖慢末端配送"
    assert [it["head"] for it in s2["_outline"]["items"]] == ["航线冲突", "天气多变", "人工排班"]
    assert spec["slides"]["3"]["_outline"]["scene"] == "closing"


def test_assemble_without_outline_report_unchanged(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    """The plain --scenes path gets no outline keys in the report or the contract."""
    anchor = _fake_anchor(tmp_path)
    plan = {
        "mode": "scientific", "custom_user_template": False, "resolved_style": "nsfc_navy", "font_profile": {},
        "anchor_deck": {"name": "FakeAnchor", "rel": "FakeAnchor.pptx", "color_family": "nsfc_navy"},
        "slides": [
            {"out_slide": k, "target_scene": sc, "source_role": "anchor", "deck_name": "FakeAnchor", "orig_p": k}
            for k, sc in ((1, "cover"), (2, "pain_points"), (3, "closing"))
        ],
    }
    recipe = {
        "mode": "scientific", "resolved_style": "nsfc_navy", "font_profile": {}, "anchor_pptx": str(anchor),
        "anchor_color_family": "nsfc_navy", "bg_mode": "donor", "strip_timing_audio": True,
        "sequence": [
            {"src": str(anchor), "slide": k, "orig_p": k, "source_role": "anchor", "target_scene": sc, "color_family": "nsfc_navy"}
            for k, sc in ((1, "cover"), (2, "pain_points"), (3, "closing"))
        ],
    }
    monkeypatch.setattr(cli_mod, "plan_scientific_deck", lambda *_a, **_kw: json.loads(json.dumps(plan)))
    monkeypatch.setattr(cli_mod, "materialize_scientific_plan", lambda *_a, **_kw: json.loads(json.dumps(recipe)))
    monkeypatch.setattr(cli_mod, "verify_contract_scene_structures", lambda _c: [])
    c_p = tmp_path / "c.json"
    rc = cli_main([
        "assemble", "--topic", "测试", "--mode", "scientific", "--scenes", "cover,pain_points,closing",
        "--skip-fonts", "--cache-dir", str(tmp_path / "cache"), "-o", str(tmp_path / "a.pptx"), "--contract", str(c_p),
    ])
    assert rc == 0
    report = json.loads(capsys.readouterr().out)
    assert "outline_fit" not in report and "outline" not in report
    contract = json.loads(c_p.read_text(encoding="utf-8"))
    assert "outline" not in contract and contract["topic"] == "测试" and contract["mode"] == "scientific"
    spec = json.loads((tmp_path / "spec_template.json").read_text(encoding="utf-8"))
    assert not any("_outline" in v for v in spec["slides"].values())


# ---- rewrite / score: finished deck vs outline -------------------------------------------------------------------

def _two_page_case(tmp_path: Path, slide2_title: str) -> tuple[Path, Path, Path, Path]:
    """deck (2 slides), outline file, contract with the embedded outline, spec."""
    outline = {
        "topic": "低空物流智能调度系统",
        "mode": "scientific",
        "pages": [
            {"scene": "cover", "title": "低空物流智能调度系统"},
            {"scene": "pain_points", "title": "调度延迟拖慢末端配送", "items": ["航线冲突", "天气多变"]},
        ],
    }
    o_p = _write_outline(tmp_path / "outline.json", outline)
    deck = _deck(tmp_path / "assembled.pptx", [["低空物流智能调度系统"], [slide2_title, "航线冲突", "天气多变"]])
    contract: dict[str, Any] = {"mode": "scientific", "slides": []}
    embed_outline(contract, load_outline(o_p), {1: 1, 2: 2}, o_p)
    c_p = tmp_path / "contract.json"
    c_p.write_text(json.dumps(contract, ensure_ascii=False), encoding="utf-8")
    spec_p = tmp_path / "rewrite_spec.json"
    spec_p.write_text(json.dumps({"slides": {}}, ensure_ascii=False), encoding="utf-8")
    return deck, o_p, c_p, spec_p


def _fake_rewrite_stack(monkeypatch: pytest.MonkeyPatch) -> None:
    def fake_rewrite(src: Any, _spec: Any, out: Any) -> dict[str, Any]:
        shutil.copyfile(src, out)
        return {"audit": {"hard_issues": 0, "layout_warnings": []}}

    monkeypatch.setattr(cli_mod, "rewrite_deck_in_place", fake_rewrite)
    monkeypatch.setattr(cli_mod, "inspect_package_visual_risks", lambda *_a, **_kw: [])
    monkeypatch.setattr(
        cli_mod,
        "score_presentation",
        lambda *_a, **_kw: {"score": 9.2, "pass_gate": True, "gate_threshold": 8.0, "tier_label": "直出级", "repair_actions": []},
    )


def test_rewrite_outline_mismatch_blocks_delivery(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    _fake_rewrite_stack(monkeypatch)
    deck, _o, c_p, spec_p = _two_page_case(tmp_path, "完全无关的模板示例标题")
    rc = cli_main(["rewrite", str(deck), "--spec", str(spec_p), "--contract", str(c_p), "-o", str(tmp_path / "final.pptx")])
    assert rc == 2  # outline errors are hard issues: delivery blocked
    res = json.loads(capsys.readouterr().out)
    oc = res["outline_check"]
    assert oc["ok"] is False and any(i["code"] == "title_not_used" and i["slide"] == 2 for i in oc["issues"])
    lw = [w for w in res["audit"]["layout_warnings"] if w["type"] == "outline_mismatch"]
    assert lw and lw[0]["slide"] == 2 and "调度延迟拖慢末端配送" in lw[0]["detail"]
    assert "outline_mismatch@S02" in res["delivery_status"]["blocking_reasons"]
    assert res["delivery_status"]["deliverable"] is False


def test_rewrite_matching_deck_passes_and_reads_edited_outline(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    _fake_rewrite_stack(monkeypatch)
    deck, o_p, c_p, spec_p = _two_page_case(tmp_path, "调度延迟拖慢末端配送")
    rc = cli_main(["rewrite", str(deck), "--spec", str(spec_p), "--contract", str(c_p), "-o", str(tmp_path / "f1.pptx")])
    assert rc == 0
    res = json.loads(capsys.readouterr().out)
    assert res["outline_check"]["ok"] is True
    assert not any(w["type"] == "outline_mismatch" for w in res["audit"]["layout_warnings"])

    # The outline file was edited after assembly (title shortened, same page count): the edit counts.
    edited = json.loads(o_p.read_text(encoding="utf-8"))
    edited["pages"][1]["title"] = "新算法让配送提速一倍"
    _write_outline(o_p, edited)
    rc = cli_main(["rewrite", str(deck), "--spec", str(spec_p), "--contract", str(c_p), "-o", str(tmp_path / "f2.pptx")])
    res = json.loads(capsys.readouterr().out)
    assert any(i["code"] == "title_not_used" and "新算法让配送提速一倍" in i["msg"] for i in res["outline_check"]["issues"])

    # A restructured outline file (other page count) is not trusted: check against the assembled outline.
    edited["pages"].append({"scene": "closing", "title": "谢谢"})
    _write_outline(o_p, edited)
    cli_main(["rewrite", str(deck), "--spec", str(spec_p), "--contract", str(c_p), "-o", str(tmp_path / "f3.pptx")])
    res = json.loads(capsys.readouterr().out)
    codes = [i["code"] for i in res["outline_check"]["issues"]]
    assert "outline_changed" in codes and "title_not_used" not in codes


def test_rewrite_without_outline_has_no_outline_check(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    _fake_rewrite_stack(monkeypatch)
    deck = _deck(tmp_path / "a.pptx", [["标题"]])
    c_p = tmp_path / "c.json"
    c_p.write_text(json.dumps({"mode": "scientific", "slides": []}), encoding="utf-8")
    spec_p = tmp_path / "s.json"
    spec_p.write_text(json.dumps({"slides": {}}), encoding="utf-8")
    assert cli_main(["rewrite", str(deck), "--spec", str(spec_p), "--contract", str(c_p), "-o", str(tmp_path / "f.pptx")]) == 0
    res = json.loads(capsys.readouterr().out)
    assert "outline_check" not in res


def test_score_outline_gate(tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]) -> None:
    _fake_rewrite_stack(monkeypatch)
    deck, o_p, c_p, _spec = _two_page_case(tmp_path, "完全无关的模板示例标题")

    # Bare outline file, no contract: page N is checked against slide N.
    rc = cli_main(["score", str(deck), "--outline", str(o_p), "--mode", "scientific"])
    assert rc == 2  # outline errors are hard issues: blocked, the same code as rewrite / audit
    res = json.loads(capsys.readouterr().out)
    assert res["pass_gate"] is False and res["outline_check"]["errors"] >= 1
    assert "大纲对照未通过" in res["tier_label"]
    assert any(a.startswith("S02:") for a in res["repair_actions"])

    # Embedded outline from the contract (no --outline).
    rc = cli_main(["score", str(deck), "--contract", str(c_p), "--mode", "scientific"])
    assert rc == 2
    assert json.loads(capsys.readouterr().out)["outline_check"]["errors"] >= 1

    # A deck that shows the outline passes.
    good = _deck(tmp_path / "good.pptx", [["低空物流智能调度系统"], ["调度延迟拖慢末端配送", "航线冲突", "天气多变"]])
    assert cli_main(["score", str(good), "--outline", str(o_p), "--mode", "scientific"]) == 0
    res = json.loads(capsys.readouterr().out)
    assert res["pass_gate"] is True and res["outline_check"]["ok"] is True

    # A missing --outline file is a one-line error.
    assert cli_main(["score", str(good), "--outline", str(tmp_path / "nope.json")]) == 1
    assert "找不到文件" in capsys.readouterr().err


# ---- swap-slide keeps the outline --------------------------------------------------------------------------------

def test_swap_slide_restores_outline_and_annotation(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    deck, o_p, c_p, _spec = _two_page_case(tmp_path, "调度延迟拖慢末端配送")
    st_p = tmp_path / "spec_template.json"
    st_p.write_text(json.dumps({"slides": {"1": {"slots": {}}, "2": {"slots": {}}}}), encoding="utf-8")

    def fake_swap(_pptx: Any, contract_path: Any, *, slide_num: int, spec_template_path: Any = None, **_kw: Any) -> dict[str, Any]:
        # Like the real swap: contract / spec slide rebuilt from the deck, outline and notes gone.
        Path(contract_path).write_text(json.dumps({"mode": "scientific", "slides": []}), encoding="utf-8")
        tpl = json.loads(Path(spec_template_path).read_text(encoding="utf-8"))
        tpl["slides"][str(slide_num)] = {"slots": {"s02_t00": "[页眉主标题 | 1行<=4字] 示例"}}
        Path(spec_template_path).write_text(json.dumps(tpl, ensure_ascii=False), encoding="utf-8")
        return {"ok": True, "new_slide_spec_template": dict(tpl["slides"][str(slide_num)])}

    monkeypatch.setattr(cli_mod, "swap_single_slide_in_assembled", fake_swap)
    rc = cli_main(["swap-slide", str(deck), "--contract", str(c_p), "--slide", "2", "--spec-template", str(st_p)])
    assert rc == 0
    res = json.loads(capsys.readouterr().out)
    contract = json.loads(c_p.read_text(encoding="utf-8"))
    assert contract["outline"]["page_map"] == {"1": 1, "2": 2}
    spec = json.loads(st_p.read_text(encoding="utf-8"))
    assert spec["slides"]["2"]["_outline"]["title"] == "调度延迟拖慢末端配送"
    assert res["new_slide_spec_template"]["_outline"]["page"] == 2
    assert res["outline_fit"]["slide"] == 2
    assert any(i["code"] == "title_over_cap" for i in res["outline_fit"]["issues"])


# ---- brief path: unknown archetypes ------------------------------------------------------------------------------

def test_brief_unknown_archetype_raises_before_planning(monkeypatch: pytest.MonkeyPatch) -> None:
    import openppt.rewriter.semantic_autobinder as sab

    def _boom(*_a: Any, **_kw: Any) -> Any:
        raise AssertionError("must fail before planning")

    monkeypatch.setattr(sab, "plan_scientific_deck", _boom)
    brief = {"topic": "测试", "slides": [{"archetype": "cover", "title": "封面"}, {"archetype": "fancy_grid", "title": "卡片"}]}
    with pytest.raises(ValueError) as exc:
        sab.compile_brief_via_templates(brief)
    msg = str(exc.value)
    assert "第2页" in msg and "fancy_grid" in msg and "bento_cards" in msg and "data_chart" in msg


def test_brief_valid_archetypes_and_aliases_map_as_before(monkeypatch: pytest.MonkeyPatch) -> None:
    import openppt.rewriter.semantic_autobinder as sab

    seen: dict[str, Any] = {}

    def fake_plan(topic: str, **kw: Any) -> Any:
        seen.update(kw)
        raise _Stop()

    monkeypatch.setattr(sab, "plan_scientific_deck", fake_plan)
    brief = {
        "topic": "测试",
        "slides": [
            {"archetype": "cover", "title": "a"},
            {"archetype": "bento_cards", "title": "b"},
            {"archetype": "data_chart", "title": "c"},
            {"title": "no archetype = IR default"},
            {"archetype": "chart", "title": "IR alias"},
            {"archetype": "Comparison_Table", "title": "case"},
            {"archetype": "process", "title": "direct key"},
            {"archetype": "closing", "title": "z"},
        ],
    }
    with pytest.raises(_Stop):
        sab.compile_brief_via_templates(brief)
    assert seen["scenes"] == [
        "cover", "pain_points", "market_charts", "pain_points", "market_charts", "comparison_table",
        "process_workflow", "closing",
    ]


# ---- review fixes ------------------------------------------------------------------------------------------------

@pytest.mark.parametrize("flag", [["--emblem", "EMBLEM"], ["--skip-visual-verify"]])
def test_rewrite_reads_the_specs_contract_path_with_any_flag(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str], flag: list[str]
) -> None:
    """spec_template.json stores the contract as a path: --emblem / --skip-visual-verify must not drop the gate."""
    _fake_rewrite_stack(monkeypatch)
    deck, _o, c_p, spec_p = _two_page_case(tmp_path, "完全无关的模板示例标题")
    spec_p.write_text(json.dumps({"contract": str(c_p), "slides": {}}, ensure_ascii=False), encoding="utf-8")
    argv = [str(tmp_path / "emblem.png") if a == "EMBLEM" else a for a in flag]
    rc = cli_main(["rewrite", str(deck), "--spec", str(spec_p), "-o", str(tmp_path / "final.pptx"), *argv])
    assert rc == 2
    res = json.loads(capsys.readouterr().out)
    assert res["outline_check"]["ok"] is False
    assert "outline_mismatch@S02" in res["delivery_status"]["blocking_reasons"]


def test_rewrite_outline_mismatch_fails_the_quality_gate_like_score(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    _fake_rewrite_stack(monkeypatch)
    deck, _o, c_p, spec_p = _two_page_case(tmp_path, "完全无关的模板示例标题")
    rc = cli_main([
        "rewrite", str(deck), "--spec", str(spec_p), "--contract", str(c_p), "-o", str(tmp_path / "f.pptx"),
        "--min-score", "8",
    ])
    assert rc == 2  # hard (outline) before --min-score
    q = json.loads(capsys.readouterr().out)["quality_score"]
    assert q["pass_gate"] is False and "大纲对照未通过" in q["tier_label"]
    assert any(a.startswith("S02:") for a in q["repair_actions"])


def test_dropped_outline_page_blocks_rewrite_and_score(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    """A page the template could not supply (page_map None) is an outline error at the end, with no slide."""
    _fake_rewrite_stack(monkeypatch)
    outline = _outline(chapters=["背景", "方法"])
    outline["pages"].insert(1, {"scene": "toc"})
    outline["pages"][2]["chapter"] = 1
    outline["pages"][3]["chapter"] = 2
    o_p = _write_outline(tmp_path / "outline.json", outline)
    deck = _deck(tmp_path / "a.pptx", [
        ["低空物流智能调度系统", "汇报人：张三"],
        ["调度延迟拖慢末端配送", "航线冲突", "天气多变", "人工排班"],
        ["新调度算法把延迟降到一半", "基线 12 分钟", "本文 6 分钟"],
        ["感谢聆听，敬请指正"],
    ])
    contract: dict[str, Any] = {"mode": "scientific", "slides": []}
    embed_outline(contract, load_outline(o_p), {1: 1, 2: None, 3: 2, 4: 3, 5: 4}, o_p)
    c_p = tmp_path / "contract.json"
    c_p.write_text(json.dumps(contract, ensure_ascii=False), encoding="utf-8")
    spec_p = tmp_path / "spec.json"
    spec_p.write_text(json.dumps({"slides": {}}), encoding="utf-8")

    rc = cli_main(["rewrite", str(deck), "--spec", str(spec_p), "--contract", str(c_p), "-o", str(tmp_path / "f.pptx")])
    assert rc == 2
    res = json.loads(capsys.readouterr().out)
    assert [(i["code"], i["page"], i["slide"]) for i in res["outline_check"]["issues"]] == [("page_dropped", 2, None)]
    ds = res["delivery_status"]
    assert ds["deliverable"] is False and "outline_mismatch:page_dropped@P02" in ds["blocking_reasons"]
    assert res["quality_score"]["pass_gate"] is False
    assert not any(r.startswith("hard_issues") for r in ds["blocking_reasons"])

    assert cli_main(["score", str(deck), "--contract", str(c_p), "--mode", "scientific"]) == 2  # blocked, as rewrite
    actions = json.loads(capsys.readouterr().out)["repair_actions"]
    assert any(a.startswith("换模板") and "第2页（toc）" in a for a in actions), actions


def test_broken_or_restructured_outline_file_is_not_trusted(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    _fake_rewrite_stack(monkeypatch)
    deck, o_p, c_p, spec_p = _two_page_case(tmp_path, "完全无关的模板示例标题")

    def run() -> dict[str, Any]:
        cli_main(["rewrite", str(deck), "--spec", str(spec_p), "--contract", str(c_p), "-o", str(tmp_path / "f.pptx")])
        return json.loads(capsys.readouterr().out)

    # Emptying the title would silence title_not_used: the file is refused and the assembled outline is used.
    edited = json.loads(o_p.read_text(encoding="utf-8"))
    edited["pages"][1]["title"] = ""
    _write_outline(o_p, edited)
    oc = run()["outline_check"]
    codes = [(i["code"], i["level"]) for i in oc["issues"]]
    assert ("outline_changed", "error") in codes and ("title_not_used", "error") in codes
    changed = next(i for i in oc["issues"] if i["code"] == "outline_changed")
    assert "title_missing" in changed["msg"]

    # Same page count, other page types: the old page map would compare the wrong slides.
    edited["pages"][1] = {"scene": "core_advantages", "title": "三项优势", "items": ["快", "稳"]}
    _write_outline(o_p, edited)
    oc = run()["outline_check"]
    changed = next(i for i in oc["issues"] if i["code"] == "outline_changed")
    assert changed["level"] == "error" and "第2页的页型" in changed["msg"]
    assert any(i["code"] == "title_not_used" and "调度延迟拖慢末端配送" in i["msg"] for i in oc["issues"])


def test_build_unknown_archetype_is_a_one_line_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
) -> None:
    def _boom(*_a: Any, **_kw: Any) -> Any:
        raise AssertionError("must fail before building (and before any engine fallback)")

    monkeypatch.setattr(cli_mod, "build_deck", _boom)
    brief = tmp_path / "brief.json"
    brief.write_text(json.dumps({"topic": "测试", "mode": "scientific", "slides": [
        {"archetype": "cover", "title": "封面"},
        {"archetype": "three_cards", "title": "卡片"},
        {"archetype": "closing", "title": "谢谢"},
    ]}, ensure_ascii=False), encoding="utf-8")
    assert cli_main(["build", str(brief), "-o", str(tmp_path / "o.pptx")]) == 1
    err = capsys.readouterr().err
    assert "第2页" in err and "three_cards" in err and "Traceback" not in err


def test_swap_keeps_outline_and_chapters_in_the_contract(tmp_path: Path) -> None:
    """The real swap (MCP path too) keeps contract["outline"], so a later rewrite still runs the outline gate."""
    from openppt.assembler import compose_pure_ooxml
    from openppt.rewriter import build_spec_template, extract_slot_contract
    from openppt.scene_bank import plan_and_materialize_custom_template, swap_single_slide_in_assembled

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    _text(prs.slides.add_slide(blank), "企业私有模板主标题", 2.2, pt=44)
    s2 = prs.slides.add_slide(blank)
    _text(s2, "核心流程架构", 0.4, pt=24)
    for k in range(4):
        tb = s2.shapes.add_textbox(Inches(0.8 + k * 2.9), Inches(2.2), Inches(2.6), Inches(1.8))
        tb.text_frame.text = f"步骤{k + 1} 闭环节点说明"
    s3 = prs.slides.add_slide(blank)
    _text(s3, "多维指标对比矩阵", 0.4, pt=24)
    tbl = s3.shapes.add_table(3, 3, Inches(0.8), Inches(1.6), Inches(11.0), Inches(3.6)).table
    for c, v in enumerate(("指标", "基线", "本文方案")):
        tbl.cell(0, c).text = v
    _text(prs.slides.add_slide(blank), "感谢各位专家批评指正", 2.6, pt=40)
    tpl = tmp_path / "tpl.pptx"
    prs.save(str(tpl))

    plan, recipe = plan_and_materialize_custom_template(tpl, "测试", scenes=["cover", "process_workflow", "closing"])
    assembled, c_p, st_p = tmp_path / "a.pptx", tmp_path / "c.json", tmp_path / "s.json"
    compose_pure_ooxml(recipe, assembled)
    contract = extract_slot_contract(assembled)
    contract.update({
        "topic": "测试", "mode": plan["mode"], "custom_user_template": True, "resolved_style": plan["resolved_style"],
        "font_profile": plan["font_profile"], "anchor_deck": plan["anchor_deck"],
        "chapters": ["背景", "方法"], "chapter_count": 2,
        "slide_scenes": [
            {"slide": int(s["out_slide"]), "target_scene": s["target_scene"], "deck_name": s["deck_name"], "orig_p": int(s["orig_p"])}
            for s in plan["slides"]
        ],
    })
    outline = {"topic": "测试", "pages": [{"scene": "cover", "title": "测试"}, {"scene": "process_workflow", "title": "流程"},
                                        {"scene": "closing", "title": "谢谢"}]}
    embed_outline(contract, outline, {1: 1, 2: 2, 3: 3}, tmp_path / "outline.json")
    c_p.write_text(json.dumps(contract, ensure_ascii=False), encoding="utf-8")
    st_p.write_text(json.dumps(build_spec_template(contract, contract_path=c_p), ensure_ascii=False), encoding="utf-8")

    res = swap_single_slide_in_assembled(assembled, c_p, slide_num=2, target_scene="comparison_table", spec_template_path=st_p)
    assert res["status"] == "swapped"
    refreshed = json.loads(c_p.read_text(encoding="utf-8"))
    assert refreshed["outline"]["page_map"] == {"1": 1, "2": 2, "3": 3}
    assert refreshed["chapters"] == ["背景", "方法"] and refreshed["chapter_count"] == 2

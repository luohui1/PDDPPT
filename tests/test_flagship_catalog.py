"""Screened flagship catalog (package data ``data/flagship_catalog_v1.json``) wired into template selection.

- The loader finds a record by vault code, deck id, name, file name or rel; the shipped text names no vendor,
  school or person (kept decks ship no free-text reason, 淘汰 decks a short clean one).
- Planners and ``openppt catalog`` hold back 淘汰 decks like unhealthy ones: named (name / rel / code) or
  ``include_unhealthy`` brings them back, and when nothing else fits they are used rather than failing.
- High-confidence records override the bank's TOC / divider / closing labels (``cat_role``); medium ones only show.
- ``openppt templates list`` / ``health`` show verdict, look, topics, one_line and structure per flagship deck.
"""
from __future__ import annotations

import copy
import json
from pathlib import Path
import re
from typing import Any

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
import pytest

from openppt import cli as cli_mod
from openppt.cli import main as cli_main
from openppt.privacy.vendor_lexicon import find_vendor_hits
from openppt.scene_bank import cool_bank, diversity
from openppt.scene_bank import flagship_catalog as fc
from openppt.scene_bank.scene_validator import effective_slide_scene, slide_meta_satisfies_scene

# ---- helpers ------------------------------------------------------------------------------------------------------


def _slides(n: int, overrides: dict[int, dict[str, Any]] | None = None) -> list[dict[str, Any]]:
    out = []
    for p in range(1, n + 1):
        s = {
            "p": p, "scene": "cover" if p == 1 else "tech_architecture", "tags": [], "cool_score": 80.0,
            "hdr": "项目封面" if p == 1 else f"技术方案第{p}部分 关键模块与指标", "n_t": 8, "u_sum": 80.0,
            "charts": [], "tables": [], "pic": 2, "vec": 20, "buckets": {}, "sc_big": 0,
        }
        s.update((overrides or {}).get(p, {}))
        out.append(s)
    return out


def _deck(name: str, n: int, overrides: dict[int, dict[str, Any]] | None = None, **kw: Any) -> dict[str, Any]:
    d = {
        "id": f"test-{name}", "rel": f"A113：创新创赛/测试/{name}.pptx", "name": name, "mb": 10.0,
        "size_pt": [960.0, 540.0], "n_slides": n, "color_family": "cyan_biotech", "polarity": "dark",
        "light_text_ratio": 1.0, "deck_cool_score": 90.0, "cover_editable": True, "total_charts": 0,
        "total_tables": 0, "scene_counts": {"cover": 1, "tech_architecture": n - 1}, "slides": _slides(n, overrides),
    }
    d.update(kw)
    return d


_BIO_TOPIC = "生物医药新药研发平台"
_SCENES = ["cover", "tech_architecture", "pain_points", "closing"]


def _plan(bank: dict[str, Any], tmp_path: Path, **kw: Any) -> dict[str, Any]:
    return cool_bank.plan_flagship_deck(
        _BIO_TOPIC, scenes=_SCENES, bank=copy.deepcopy(bank), manifest={"decks": [], "capsules": []},
        cache_dir=tmp_path, record_usage=False, **kw,
    )


# ---- loader -------------------------------------------------------------------------------------------------------


def test_loader_finds_records_by_code_id_name_and_rel() -> None:
    recs = fc.load_flagship_catalog()
    assert len(recs) == 170 and len({r["code"] for r in recs}) == 170
    verdicts = {v: sum(1 for r in recs if r["verdict"] == v) for v in ("保留", "清洗后保留", "淘汰")}
    assert verdicts == {"保留": 33, "清洗后保留": 118, "淘汰": 19}
    d003 = fc.catalog_entry("D003")
    assert d003 is not None and d003["name"] == "49-生物科技模板" and d003["verdict"] == "淘汰"
    for key in ("d003", d003["id"], "49-生物科技模板", "49-生物科技模板.pptx", "A113：创新创赛/02-蓝色-科技/49-生物科技模板.pptx"):
        assert fc.catalog_entry(key) is d003, key
    assert fc.catalog_entry({"catalog_code": "D003"}) is d003
    assert fc.catalog_entry({"name": "不存在的模板"}) is None and fc.catalog_entry("") is None
    assert fc.load_flagship_catalog(Path("no/such/catalog.json")) == []  # a missing file is an empty catalog


def test_shipped_text_is_clean_and_compact() -> None:
    names_re = re.compile(r"大学|学院|科学院|研究所|半刻|不晚|寻创|演亦|韦意|橙派|金翔龙|袁隆平")
    for r in fc.load_flagship_catalog():
        if r["verdict"] == "淘汰":
            assert 0 < len(r["reason"]) <= 120, r["code"]
        else:
            assert "reason" not in r, r["code"]  # the reviewer's evidence text is not shipped
        for text in (r["one_line"], r.get("reason") or ""):
            assert not find_vendor_hits(text) and not names_re.search(text), (r["code"], text)
        for p in [r["toc"], r["closing"], *r["dividers"], *r["best"]]:
            assert p is None or 1 <= int(p) <= r["n"], r["code"]


def test_listing_fields_and_structure_label() -> None:
    f = fc.catalog_fields({"name": "18-农业农村"})
    assert f["code"] == "D145" and f["verdict"] == "清洗后保留"
    assert f["structure"] == "目录P2·过渡P3/9/15/22·封底P27"
    assert f["look"] == "青·浅底·插画扁平/田园乡村" and "农业/乡村振兴" in f["topics"] and f["one_line"]
    assert "reject_reason" not in f
    bad = fc.catalog_fields({"name": "49-生物科技模板"})
    assert bad["verdict"] == "淘汰" and "D004" in bad["reject_reason"]
    assert bad["structure"] == "无目录·无过渡页·无封底"
    assert fc.catalog_fields({"name": "用户自带模板"}) == {}


def test_topic_labels_match_words_not_fragments() -> None:
    assert {"农业/乡村振兴", "智能制造/硬件"} <= fc.topic_labels("智慧农业无人机植保")
    assert fc.topic_labels("研究成果汇报") == set()  # 成果 is no fruit
    assert fc.topic_labels("AI 赋能") == {"信息科技/AI"}
    assert fc.topic_labels("detail of the chain") == set()  # "ai" inside a word
    bio = {"name": "18-蓝色-生物科技"}
    assert fc.catalog_topic_delta(_BIO_TOPIC, bio) == fc.TOPIC_MATCH_BONUS
    assert fc.catalog_topic_delta("乡村振兴", bio) == 0.0 and fc.catalog_topic_delta("汇报", bio) == 0.0


# ---- structure truth ----------------------------------------------------------------------------------------------


def test_high_confidence_catalog_pages_override_bank_labels() -> None:
    # D145 18-农业农村 (high): TOC P2, dividers P3/9/15/22, closing P27. The bank mislabels all of them.
    deck = _deck("18-农业农村", 27, {
        2: {"scene": "process_workflow", "hdr": "录 目", "n_t": 11},
        3: {"scene": "general_layout", "hdr": "PART ONE", "n_t": 8, "u_sum": 141.9},
        10: {"scene": "closing", "hdr": "社会效益 推广成果", "n_t": 12},
        27: {"scene": "general_layout", "hdr": "", "n_t": 3},
    })
    bank = {"decks": [deck]}
    assert fc.apply_flagship_catalog(bank) == 1
    s = {x["p"]: x for x in deck["slides"]}
    assert deck["catalog_code"] == "D145" and deck["catalog_verdict"] == "清洗后保留"
    assert slide_meta_satisfies_scene(s[2], "toc") and effective_slide_scene(s[2]) == "toc"
    assert slide_meta_satisfies_scene(s[3], "section_divider") and not slide_meta_satisfies_scene(s[3], "pain_points")
    assert slide_meta_satisfies_scene(s[27], "closing")
    # Bank says closing, catalog says content: no closing, and usable as a content page.
    assert not slide_meta_satisfies_scene(s[10], "closing")
    assert effective_slide_scene(s[10]) == "general_layout" and slide_meta_satisfies_scene(s[10], "case_impact")
    assert not slide_meta_satisfies_scene(s[5], "section_divider") and not slide_meta_satisfies_scene(s[5], "toc")
    assert cool_bank._slide_matches_scene(s[27], "closing") > 0 and cool_bank._slide_matches_scene(s[2], "toc") > 0
    s[9]["div_geo_ok"] = False  # measured on the real file as a content page: stays out
    assert not slide_meta_satisfies_scene(s[9], "section_divider")


def test_catalog_denied_closing_is_not_planned_as_closing(tmp_path: Path) -> None:
    # D006 05-东方本草 (high): no closing page; the bank labels its last page (未来规划) closing.
    deck = _deck("05-东方本草", 20, {20: {"scene": "closing", "hdr": "未来规划 打造中医宣传价值体系", "n_t": 6}})
    plan = _plan({"decks": [deck]}, tmp_path, anchor_query="D006")
    closing = [s for s in plan["slides"] if s["target_scene"] == "closing"]
    # v0.6.1: with no real closing anywhere, the closing is synthesised on the anchor's own master (the base page is
    # stripped to a clean stage); the catalog-denied P20 is never planned as a real closing page.
    assert closing and closing[0]["source_role"] in ("anchor_synth", "anchor_adapt")
    assert not (closing[0]["orig_p"] == 20 and closing[0]["source_role"] == "anchor")


def test_medium_confidence_and_mismatched_decks_keep_bank_labels() -> None:
    medium = _deck("40-铁轨雄兵", 25)  # D046, medium confidence: listing only
    other = _deck("18-农业农村", 12)  # same name, different page count: a different file
    bank = {"decks": [medium, other]}
    assert fc.apply_flagship_catalog(bank) == 1
    assert medium["catalog_code"] == "D046" and all("cat_role" not in s for s in medium["slides"])
    assert other["catalog_code"] == "" and all("cat_role" not in s for s in other["slides"])
    assert fc.catalog_fields(other) == {} and not fc.is_catalog_rejected(other)
    medium["name"], medium["id"], medium["rel"] = "改名的模板", "x", "x.pptx"  # banks are cached: stale flags go
    fc.apply_flagship_catalog(bank)
    assert "catalog_verdict" not in medium


# ---- selection ----------------------------------------------------------------------------------------------------


def test_rejected_deck_is_held_back_unless_named(tmp_path: Path) -> None:
    rejected = _deck("49-生物科技模板", 20, deck_cool_score=110.0)  # D003 淘汰, scores higher on purpose
    kept = _deck("18-蓝色-生物科技", 20)  # D004
    bank = {"decks": [rejected, kept]}
    for v in range(3):
        assert _plan(bank, tmp_path, variant=v)["anchor_deck"]["name"] == "18-蓝色-生物科技"
    for q in ("D003", "d003", "49-生物科技模板"):
        a = _plan(bank, tmp_path, anchor_query=q)["anchor_deck"]
        assert a["name"] == "49-生物科技模板" and a["catalog"]["verdict"] == "淘汰" and a["catalog"]["reject_reason"]
    picks = {_plan(bank, tmp_path, include_unhealthy=True, variant=v)["anchor_deck"]["name"] for v in range(4)}
    assert "49-生物科技模板" in picks
    # Nothing else fits: the screened-out deck is used rather than failing (the plan carries the reason).
    only = _plan({"decks": [rejected]}, tmp_path)["anchor_deck"]
    assert only["name"] == "49-生物科技模板" and only["catalog"]["verdict"] == "淘汰"


def test_catalog_hides_rejected_and_shows_labels(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    # D021 29-颐康慧智 (清洗后保留, 12 pages); D004 18-蓝色-生物科技 sits on the v0.6.1 dirty list and is hidden
    # while a clean pool exists, so it cannot show labels here.
    bank = {"decks": [_deck("49-生物科技模板", 20), _deck("29-颐康慧智", 12), _deck("自制模板", 9)]}
    monkeypatch.setattr(cool_bank, "load_cool_bank", lambda cache_dir=None: copy.deepcopy(bank))
    res = cool_bank.recommend_flagship_catalog(_BIO_TOPIC, top_k=10, cache_dir=tmp_path)
    by_name = {c["anchor_query"]: c for c in res["candidates"]}
    assert "49-生物科技模板" not in by_name and res["screened_out"] == 1 and res["how_to_pick"]
    c = by_name["29-颐康慧智"]
    assert c["code"] == "D021" and c["verdict"] == "清洗后保留" and c["structure"] == "无目录·无过渡页·无封底"
    assert c["look"].startswith("蓝·深底") and "生物医药/健康" in c["topics"] and c["one_line"]
    assert "code" not in by_name["自制模板"]  # not in the catalog: no labels
    res_all = cool_bank.recommend_flagship_catalog(_BIO_TOPIC, top_k=10, cache_dir=tmp_path, include_unhealthy=True)
    assert "49-生物科技模板" in {c["anchor_query"] for c in res_all["candidates"]}


def test_topic_match_weighs_the_anchor_draw() -> None:
    # Two equally scored decks: the one whose screened topics match is drawn more often (mild, both stay possible).
    bio, agri = {"name": "18-蓝色-生物科技"}, {"name": "18-农业农村"}
    cands = [(50.0, 3, bio), (50.0, 3, agri)]
    picks = [diversity.select_diverse_anchor(cands, topic=f"生物医药课题{i}")["name"] for i in range(400)]
    share = picks.count("18-蓝色-生物科技") / len(picks)
    assert 0.52 < share < 0.8


# ---- CLI listing --------------------------------------------------------------------------------------------------


@pytest.fixture()
def fake_flagship_bank(monkeypatch: pytest.MonkeyPatch) -> None:
    bank = {"decks": [_deck("49-生物科技模板", 20), _deck("18-农业农村", 27), _deck("自制模板", 9)]}
    monkeypatch.setattr(cli_mod, "load_cool_bank", lambda cache_dir=None: copy.deepcopy(bank))
    monkeypatch.setattr(cli_mod, "build_or_load_scientific_bank", lambda cache_dir=None: {"decks": []})


def test_templates_list_and_health_show_catalog_labels(
    fake_flagship_bank: None, tmp_path: Path, capsys: pytest.CaptureFixture[str],
) -> None:
    assert cli_main(["templates", "list", "--cache-dir", str(tmp_path)]) == 0
    out = json.loads(capsys.readouterr().out)
    rows = {t["name"]: t for t in out["templates"]}
    assert set(rows) == {"18-农业农村", "自制模板"} and out["screened_out"] == 1
    r = rows["18-农业农村"]
    assert (r["code"], r["verdict"], r["structure"]) == ("D145", "清洗后保留", "目录P2·过渡P3/9/15/22·封底P27")
    assert r["look"] and r["topics"] and r["one_line"] and r["usable"]
    assert "verdict" not in rows["自制模板"]

    assert cli_main(["templates", "list", "--all", "--cache-dir", str(tmp_path)]) == 0
    raw = capsys.readouterr().out
    rows = {t["name"]: t for t in json.loads(raw)["templates"]}
    bad = rows["49-生物科技模板"]
    assert bad["verdict"] == "淘汰" and bad["reject_reason"] and bad["usable"] is False
    assert sum(1 for line in raw.splitlines() if line.strip().startswith('{"name"')) == 3  # one line per template

    assert cli_main(["templates", "health", "--cache-dir", str(tmp_path)]) == 0
    shown = [t["name"] for t in json.loads(capsys.readouterr().out)["templates"]]
    assert shown == ["49-生物科技模板"]

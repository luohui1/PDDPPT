"""Template health and blocklist in anchor selection, and deck chrome in the page index.

- The geometry store keeps per-field versions: divider verdicts / page facts readable from v4, photo counts from v5,
  health only with the current health version; recording merges into the entry instead of replacing it.
- The blocklist (``template_blocklist.json`` next to the store) is a user decision: blocked templates are never
  picked or borrowed from, and naming one in ``anchor_query`` fails with the unblock command.
- Measured health below ``HEALTH_FLOOR`` keeps a template out of automatic picks and catalogs; within the top band
  the pick is weighted by health (unmeasured = neutral).
- A side / header navigation repeated on many pages is deck chrome, not a page's parallel items.
"""
from __future__ import annotations

from collections import Counter
import json
from pathlib import Path
import time

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
from pptx import Presentation
from pptx.util import Pt
import pytest

from openppt.errors import VaultError
from openppt.scene_bank import diversity
from openppt.scene_bank import scene_validator as sv
from openppt.scene_bank.template_health import HEALTH_VERSION

# ---- helpers ------------------------------------------------------------------------------------------------------


def _deck(path: Path) -> Path:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    num = s1.shapes.add_textbox(Pt(380), Pt(190), Pt(200), Pt(120))
    num.text_frame.text = "01"
    num.text_frame.paragraphs[0].runs[0].font.size = Pt(96)
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    title = s2.shapes.add_textbox(Pt(40), Pt(30), Pt(300), Pt(44))
    title.text_frame.text = "一、项目背景"
    title.text_frame.paragraphs[0].runs[0].font.size = Pt(30)
    body = s2.shapes.add_textbox(Pt(60), Pt(140), Pt(800), Pt(200))
    body.text_frame.text = "高原电网线路长、环境恶劣，人工巡检效率低且风险高。"
    prs.save(str(path))
    return path


def _sig(path: Path) -> str:
    st = path.stat()
    return f"{st.st_size}-{int(st.st_mtime)}"


def _health(score: float, hv: int = HEALTH_VERSION) -> dict:
    return {"hv": hv, "score": score, "pen": {"frames": 100.0 - score}, "pages": {"3": ["frames"]},
            "reasons": [f"空图片框：第3页，引擎填不了（-{100.0 - score:g}）"]}


def _store(root: Path) -> dict:
    return json.loads((root / sv._GEOMETRY_FILE).read_text(encoding="utf-8"))


def _write_store(root: Path, store: dict) -> None:
    (root / sv._GEOMETRY_FILE).write_text(json.dumps(store, ensure_ascii=False), encoding="utf-8")


# ---- store: health, per-field versions, merge ---------------------------------------------------------------------


def test_floor_and_mode_inference() -> None:
    assert sv.HEALTH_FLOOR == 50.0
    assert sv._GEOMETRY_RULE_VERSION == 6
    assert sv._infer_health_mode("templates/论文答辩汇报/x.pptx", None) == "scientific"
    assert sv._infer_health_mode("A113：创新创赛/02-蓝色-科技/36-矿井.pptx", None) == "flagship_3d"
    assert sv._infer_health_mode("templates/x.pptx", Path("c") / "ms_cool") == "flagship_3d"


def test_record_stores_health_next_to_geometry(tmp_path: Path) -> None:
    deck = _deck(tmp_path / "t.pptx")
    sv.record_template_geometry(deck, "x/t.pptx", cache_root=tmp_path)
    entry = _store(tmp_path)["x/t.pptx"]
    assert entry["v"] == sv._GEOMETRY_RULE_VERSION and entry["div"] and entry["pages"]
    assert entry["health"]["hv"] == HEALTH_VERSION and isinstance(entry["health"]["score"], (int, float))
    assert sv.deck_health("x/t.pptx", cache_root=tmp_path) == entry["health"]
    assert sv.deck_health("x/other.pptx", cache_root=tmp_path) is None


def test_health_survives_a_geometry_version_bump(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    deck = _deck(tmp_path / "t.pptx")
    _write_store(tmp_path, {"x/t.pptx": {"v": 5, "sig": _sig(deck), "div": {"1": True}, "pages": {}, "health": _health(42.0)}})
    calls: list[str] = []
    from openppt.scene_bank import template_health

    monkeypatch.setattr(template_health, "compute_template_health", lambda *a, **k: calls.append("x") or _health(99.0))
    sv.record_template_geometry(deck, "x/t.pptx", cache_root=tmp_path)
    entry = _store(tmp_path)["x/t.pptx"]
    assert entry["v"] == sv._GEOMETRY_RULE_VERSION and "photos" in entry["pages"]["1"]
    assert entry["health"]["score"] == 42.0 and calls == []  # current health is not measured again


def test_stale_health_is_remeasured_without_redoing_geometry(tmp_path: Path) -> None:
    deck = _deck(tmp_path / "t.pptx")
    _write_store(tmp_path, {"x/t.pptx": {"v": sv._GEOMETRY_RULE_VERSION, "sig": _sig(deck), "div": {"1": None, "2": None},
                                         "pages": {}, "health": _health(42.0, hv=HEALTH_VERSION - 1)}})
    assert sv.deck_health("x/t.pptx", cache_root=tmp_path) is None  # stale health version: unmeasured
    assert sv.record_template_geometry(deck, "x/t.pptx", cache_root=tmp_path) == {1: None, 2: None}
    entry = _store(tmp_path)["x/t.pptx"]
    assert entry["div"] == {"1": None, "2": None}  # the current verdicts were kept
    assert entry["health"]["hv"] == HEALTH_VERSION


def test_failed_health_measurement_is_unmeasured_and_not_retried(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from openppt.scene_bank import template_health

    calls: list[int] = []

    def boom(*_a, **_k):
        calls.append(1)
        raise ValueError("unreadable master")

    monkeypatch.setattr(template_health, "compute_template_health", boom)
    deck = _deck(tmp_path / "t.pptx")
    sv.record_template_geometry(deck, "x/t.pptx", cache_root=tmp_path)
    entry = _store(tmp_path)["x/t.pptx"]
    assert entry["div"] and entry["health"]["score"] is None and "unreadable master" in entry["health"]["error"]
    assert sv.deck_health("x/t.pptx", cache_root=tmp_path) is None
    sv.record_template_geometry(deck, "x/t.pptx", cache_root=tmp_path)
    assert calls == [1]
    bank = {"decks": [{"rel": "x/t.pptx", "slides": [{"p": 1}]}]}
    sv.apply_chapter_geometry(bank, tmp_path)
    assert "health" not in bank["decks"][0] and bank["decks"][0]["slides"][0]["div_geo_ok"] is True


def test_broken_mark_keeps_geometry_and_health_and_expires(tmp_path: Path) -> None:
    _write_store(tmp_path, {"d/a.pptx": {"v": 4, "sig": "s", "div": {"2": True}, "pages": {"2": {"items": 3, "charts": 0, "tdims": []}},
                                         "health": _health(81.0)}})
    sv.record_broken_template("d/a.pptx", "BadZipFile: truncated", cache_root=tmp_path)
    entry = _store(tmp_path)["d/a.pptx"]
    assert entry["broken"].startswith("BadZipFile") and entry["div"] == {"2": True} and entry["health"]["score"] == 81.0

    bank = {"decks": [{"rel": "d/a.pptx", "name": "a", "slides": [{"p": 2}]}]}
    sv.apply_chapter_geometry(bank, tmp_path)
    d = bank["decks"][0]
    assert d["broken"] and d["health"] == 81.0 and d["health_reasons"]
    assert "div_geo_ok" not in d["slides"][0]

    store = _store(tmp_path)
    store["d/a.pptx"]["ts"] = round(time.time()) - sv._BROKEN_TTL_S - 10
    _write_store(tmp_path, store)
    sv.apply_chapter_geometry(bank, tmp_path)
    assert "broken" not in d
    assert d["slides"][0]["div_geo_ok"] is True and d["slides"][0]["idx_items"] == 3  # v4 facts readable again


def test_successful_measurement_clears_broken_mark(tmp_path: Path) -> None:
    deck = _deck(tmp_path / "t.pptx")
    _write_store(tmp_path, {"x/t.pptx": {"v": sv._GEOMETRY_RULE_VERSION, "sig": _sig(deck), "div": {"1": True}, "pages": {},
                                         "health": _health(90.0), "broken": "BadZipFile", "ts": round(time.time())}})
    sv.record_template_geometry(deck, "x/t.pptx", cache_root=tmp_path)
    entry = _store(tmp_path)["x/t.pptx"]
    assert "broken" not in entry and "ts" not in entry and entry["health"]["score"] == 90.0


def test_v5_entries_keep_photo_counts_and_health_flags_follow_the_store(tmp_path: Path) -> None:
    _write_store(tmp_path, {
        "d/v5.pptx": {"v": 5, "sig": "s", "div": {"2": False}, "pages": {"2": {"items": 2, "charts": 0, "tdims": [], "photos": 1}},
                      "health": _health(30.0)},
    })
    bank = {"decks": [{"rel": "d/v5.pptx", "name": "v5", "slides": [{"p": 2}]}]}
    sv.apply_chapter_geometry(bank, tmp_path)
    d = bank["decks"][0]
    assert d["slides"][0]["div_geo_ok"] is False and d["slides"][0]["idx_photos"] == 1
    assert d["health"] == 30.0 and sv.is_unhealthy(d)
    assert sv.health_fields(d)["health_source"] == "measured"
    _write_store(tmp_path, {})
    sv.apply_chapter_geometry(bank, tmp_path)  # banks are cached: flags that no longer apply are removed
    assert "health" not in d and not sv.is_unhealthy(d)
    assert sv.health_fields(d) == {"health": None, "health_source": "unmeasured", "health_reasons": []}


# ---- blocklist ----------------------------------------------------------------------------------------------------


def test_blocklist_round_trip_and_matching(tmp_path: Path) -> None:
    sv.block_template("36-矿井", "封面有别家水印", cache_root=tmp_path / "ms_cool")  # sub-root: same file
    assert (tmp_path / sv._BLOCKLIST_FILE).is_file()
    bl = sv.load_template_blocklist(tmp_path)
    assert bl["36-矿井"]["reason"] == "封面有别家水印" and isinstance(bl["36-矿井"]["ts"], int)

    deck = {"rel": "A113：创新创赛/02-蓝色-科技/36-矿井.pptx", "name": "36-矿井", "slides": []}
    other = {"rel": "A113：创新创赛/02-蓝色-科技/37-矿井二.pptx", "name": "37-矿井二", "slides": []}
    bank = {"decks": [deck, other]}
    sv.apply_chapter_geometry(bank, tmp_path)
    assert deck["blocked"] == "封面有别家水印" and deck["blocked_key"] == "36-矿井"
    assert "blocked" not in other

    # A rel key matches by file name too, case-insensitively and with or without .pptx.
    sv.block_template("templates/X/Some-Deck.PPTX", "空图片框", cache_root=tmp_path)
    assert sv.blocked_entry({"rel": "templates/x/some-deck.pptx", "name": "zzz"}, sv.load_template_blocklist(tmp_path))
    assert sv.unblock_template("some-deck", cache_root=tmp_path) is True
    assert sv.unblock_template("36-矿井.pptx", cache_root=tmp_path) is True
    assert sv.unblock_template("36-矿井", cache_root=tmp_path) is False
    assert sv.load_template_blocklist(tmp_path) == {}
    sv.apply_chapter_geometry(bank, tmp_path)
    assert "blocked" not in deck and "blocked_key" not in deck


def test_blocked_anchor_error_names_the_unblock_command() -> None:
    err = sv.blocked_anchor_error({"name": "36-矿井", "blocked": "水印", "blocked_key": "36-矿井"})
    assert isinstance(err, VaultError) and err.code == "TEMPLATE_BLOCKED"
    assert "模板「36-矿井」在黑名单里（原因：水印）" in err.message and 'openppt templates unblock "36-矿井"' in err.message


# ---- weighted pick ------------------------------------------------------------------------------------------------


def test_anchor_pick_is_weighted_by_health() -> None:
    assert diversity.health_weight({}) == diversity.health_weight({"health": diversity.NEUTRAL_HEALTH})
    assert diversity.health_weight({"health": 95}) > diversity.health_weight({"health": 75}) > diversity.health_weight({"health": 55})
    decks = [{"name": f"deck{i}", "health": h} for i, h in enumerate([95.0, 55.0, 55.0, 55.0, None])]
    cands = [(80.0, 3, d) for d in decks]
    picks = Counter(diversity.select_diverse_anchor(cands, topic=f"主题{t}")["name"] for t in range(300))
    assert picks["deck0"] > 2 * max(picks["deck1"], picks["deck2"], picks["deck3"])
    assert picks["deck4"] > max(picks["deck1"], picks["deck2"], picks["deck3"])  # unmeasured: neutral, not penalised
    assert len(picks) >= 4  # every member stays possible
    order = [diversity.select_diverse_anchor(cands, topic="同一主题", variant=v)["name"] for v in range(5)]
    assert sorted(order) == sorted(d["name"] for d in decks)  # consecutive variants: distinct anchors


def test_anchor_pick_without_health_differences_stays_uniform() -> None:
    decks = [{"name": f"deck{i}"} for i in range(5)]
    cands = [(80.0 - i, 3, d) for i, d in enumerate(decks)]
    for t in range(20):
        topic = f"主题{t}"
        want = decks[diversity.topic_hash_int(topic, "anchor") % 5]["name"]
        assert diversity.select_diverse_anchor(cands, topic=topic)["name"] == want
    assert [diversity.select_diverse_anchor(cands, topic="x", variant=v)["name"] for v in range(5)] == [d["name"] for d in decks]


# ---- deck chrome --------------------------------------------------------------------------------------------------

_NAV = ["文献基本信息", "背景与意义", "策略及方法", "实验数据分析", "结论及讨论"]


def _slot(role: str, box: tuple[float, float, float, float], text: str, pt: float | None = 16.0) -> dict:
    return {"role_hint": role, "box_pt": list(box), "text": text, "max_pt": pt}


def _nav_contract(nav_pages: int, total: int = 8) -> dict:
    slides = []
    for k in range(1, total + 1):
        slots = [_slot("card_title", (260 + 220 * i, 200, 180, 30), f"要点{i + 1}", 20.0) for i in range(3)]
        if 2 <= k < 2 + nav_pages:
            slots += [_slot("card_title", (0, 31 + 54 * i, 170, 41), t) for i, t in enumerate(_NAV)]
        slides.append({"slide": k, "slots": slots, "charts": [], "tables": [], "replaceable_pics": []})
    return {"slide_size_pt": [960.0, 540.0], "slides": slides}


def test_side_navigation_is_chrome_not_items() -> None:
    contract = _nav_contract(nav_pages=6)
    page = contract["slides"][2]
    assert sv._parallel_item_count(page["slots"]) == 5  # the nav column wins without deck context
    assert len(sv.deck_chrome_boxes(contract)) == 5
    assert sv.mark_deck_chrome(contract) == 30
    assert sv.measure_page_facts(page)["items"] == 3
    assert sv.measure_page_facts(contract["slides"][0])["items"] == 3  # cards in the middle are never chrome


def test_rare_edge_boxes_are_not_chrome() -> None:
    contract = _nav_contract(nav_pages=2, total=10)  # 2 of 10 slides: below 35 % and below 3 slides
    assert sv.deck_chrome_boxes(contract) == []
    assert sv.mark_deck_chrome(contract) == 0
    assert sv.measure_page_facts(contract["slides"][1])["items"] == 5


def test_recorded_page_index_skips_chrome(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    deck = _deck(tmp_path / "t.pptx")
    from openppt.rewriter import slot_contract

    monkeypatch.setattr(slot_contract, "extract_slot_contract", lambda *_a, **_k: _nav_contract(nav_pages=6))
    sv.record_template_geometry(deck, "x/nav.pptx", cache_root=tmp_path)
    pages = _store(tmp_path)["x/nav.pptx"]["pages"]
    assert {pages[str(k)]["items"] for k in range(1, 9)} == {3}


# ---- planners and catalogs (real cached banks) -------------------------------------------------------------------

_TOPIC = "高原电网巡检机器人关键技术研究"


def _sci_bank() -> dict:
    from openppt.scene_bank.scientific_bank import build_or_load_scientific_bank

    try:
        bank = build_or_load_scientific_bank()
    except Exception as exc:  # pragma: no cover - no cached vault
        pytest.skip(f"scientific bank unavailable: {exc}")
    if len(bank.get("decks") or []) < 5:
        pytest.skip("scientific bank too small")
    return bank


def _mark_unhealthy(rel: str, score: float = 20.0) -> None:
    sv._merge_store_entry(None, rel, {"health": _health(score)})  # cache_root=None: the per-test store copy


def test_scientific_planner_skips_unhealthy_and_blocked_anchors() -> None:
    from openppt.scene_bank.scientific_bank import plan_scientific_deck

    _sci_bank()
    first = plan_scientific_deck(_TOPIC, record_usage=False)["anchor_deck"]
    assert first["health_source"] in ("measured", "unmeasured")
    _mark_unhealthy(first["rel"])
    second = plan_scientific_deck(_TOPIC, record_usage=False)["anchor_deck"]
    assert second["rel"] != first["rel"]
    named = plan_scientific_deck(_TOPIC, anchor_query=first["rel"], record_usage=False)["anchor_deck"]
    assert named["rel"] == first["rel"] and named["health"] == 20.0 and named["health_source"] == "measured"
    assert named["health_reasons"]

    sv.block_template(second["name"], "测试拉黑")
    third = plan_scientific_deck(_TOPIC, record_usage=False)["anchor_deck"]
    assert third["rel"] not in (first["rel"], second["rel"])
    with pytest.raises(VaultError) as ei:
        plan_scientific_deck(_TOPIC, anchor_query=second["rel"], record_usage=False)
    assert ei.value.code == "TEMPLATE_BLOCKED" and f'openppt templates unblock "{second["name"]}"' in ei.value.message
    assert sv.unblock_template(second["name"]) is True
    assert plan_scientific_deck(_TOPIC, anchor_query=second["rel"], record_usage=False)["anchor_deck"]["rel"] == second["rel"]


def test_scientific_planner_unmatched_anchor_query_still_skips_unhealthy() -> None:
    """A query naming no template (a typo) falls back to the best-scored deck: health applies there, since nobody
    chose that deck; the plan says the query matched nothing."""
    from openppt.scene_bank.scientific_bank import plan_scientific_deck

    _sci_bank()
    q = "不存在的模板名ZZZ"
    first = plan_scientific_deck(_TOPIC, anchor_query=q, record_usage=False)
    assert first["anchor_query_unmatched"] == q
    _mark_unhealthy(first["anchor_deck"]["rel"])
    second = plan_scientific_deck(_TOPIC, anchor_query=q, record_usage=False)
    assert second["anchor_deck"]["rel"] != first["anchor_deck"]["rel"] and second["anchor_query_unmatched"] == q
    named = plan_scientific_deck(_TOPIC, anchor_query=first["anchor_deck"]["rel"], record_usage=False)
    assert "anchor_query_unmatched" not in named and named["anchor_deck"]["rel"] == first["anchor_deck"]["rel"]


def test_scientific_planner_falls_back_when_every_template_is_unhealthy() -> None:
    from openppt.scene_bank.scientific_bank import plan_scientific_deck

    bank = _sci_bank()
    store = sv._load_geometry_store(None)
    for d in bank["decks"]:
        entry = dict(store.get(d["rel"]) or {})
        entry["health"] = _health(20.0)
        store[d["rel"]] = entry
    sv._write_json_atomic(sv._geometry_store_path(None), store)
    plan = plan_scientific_deck(_TOPIC, record_usage=False)
    assert plan["anchor_deck"]["health"] == 20.0


def test_scientific_catalog_carries_health_and_filters() -> None:
    from openppt.scene_bank.scientific_bank import recommend_scientific_catalog

    _sci_bank()
    cands = recommend_scientific_catalog(_TOPIC, top_k=200)["candidates"]
    assert cands and all({"health", "health_source", "health_reasons"} <= set(c) for c in cands)
    by_name = {c["anchor_query"]: c for c in cands}
    bank = _sci_bank()
    victim = next(d for d in bank["decks"] if d["name"] in by_name)
    _mark_unhealthy(victim["rel"])
    names = {c["anchor_query"] for c in recommend_scientific_catalog(_TOPIC, top_k=200)["candidates"]}
    assert victim["name"] not in names
    with_unhealthy = {c["anchor_query"]: c for c in recommend_scientific_catalog(_TOPIC, top_k=200, include_unhealthy=True)["candidates"]}
    assert with_unhealthy[victim["name"]]["health"] == 20.0 and with_unhealthy[victim["name"]]["health_source"] == "measured"
    sv.block_template(victim["name"], "测试拉黑")
    names = {c["anchor_query"] for c in recommend_scientific_catalog(_TOPIC, top_k=200, include_unhealthy=True)["candidates"]}
    assert victim["name"] not in names


def test_flagship_planner_and_catalog_respect_the_blocklist() -> None:
    from openppt.scene_bank.cool_bank import _POISON_DECK_TOKENS, plan_flagship_deck, recommend_flagship_catalog

    assert "D007" in _POISON_DECK_TOKENS  # catalog and planner share one list
    try:
        first = plan_flagship_deck(_TOPIC, record_usage=False)["anchor_deck"]
    except Exception as exc:  # pragma: no cover - no cached vault
        pytest.skip(f"flagship bank unavailable: {exc}")
    sv.block_template(first["name"], "测试拉黑")
    assert plan_flagship_deck(_TOPIC, record_usage=False)["anchor_deck"]["rel"] != first["rel"]
    with pytest.raises(VaultError) as ei:
        plan_flagship_deck(_TOPIC, anchor_query=first["rel"], record_usage=False)
    assert ei.value.code == "TEMPLATE_BLOCKED"
    cat = recommend_flagship_catalog(_TOPIC, top_k=300)["candidates"]
    assert cat and all("health_source" in c for c in cat)
    assert first["name"] not in {c["anchor_query"] for c in cat}

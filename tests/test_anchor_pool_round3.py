"""Round-3 pool fixes (r2 decks judged ~6/10): topic fit for care topics (社区养老 got a dental-AI deck first and a
haemostatic-gelatin deck in use), decks whose domain imagery sits in picture slots offered as neutral with those
pictures hidden, one decisive pick in ``templates suggest``, borrowed structure pages held to the anchor's own style
(the pool review first, then decoration density / type size / display face), and the v14 re-judgement of D007 / D060.
Offline: pool, donor and catalog data ship with the package; logic cases use small synthetic records."""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pytest

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
from openppt.rewriter.slot_contract import build_spec_template
from openppt.scene_bank import anchor_pool as ap
from openppt.scene_bank import donor_style as ds

REPO = Path(__file__).resolve().parents[1]
GENERIC_TOPICS = ("年度工作总结", "营销总结", "政务汇报", "项目汇报", "培训课件", "志愿服务", "社区养老年度总结")


@pytest.fixture(autouse=True)
def _no_usage(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OPENPPT_USAGE_FILE", "off")


def _rec(code: str, imagery: list[str], **kw: Any) -> dict[str, Any]:
    base = {"code": code, "mode": "flagship_3d", "cls": "A", "name": f"{code}-测试", "rel": f"x/{code}.pptx",
            "hue": "蓝", "polarity": "浅底", "style": ["简约商务"], "topics": ["通用"], "one_line": "", "reasons": [],
            "fit": {}, "imagery": imagery, "fx": False}
    base.update(kw)
    return base


def _suggest(topic: str, n: int = 4) -> dict[str, Any]:
    pool = ap.load_anchor_pool("flagship_3d")
    return ap.suggest_anchors(topic, "flagship_3d", needs=ap.plan_needs(topic), n=n, pool=pool)


# ---- 1. care topics: 养老 names a service, not a clinic -----------------------------------------------------------

@pytest.mark.parametrize(("topic", "care"), [
    ("社区养老年度总结", True), ("某街道社区养老服务站2026年度工作总结", True), ("居家护理服务汇报", True),
    ("医养结合机构建设方案", False), ("老年慢病管理临床研究", False), ("可降解止血材料创业路演", False),
])
def test_care_only_topics_are_told_from_clinical_ones(topic: str, care: bool) -> None:
    dom = ap.topic_domain(ap.plan_needs(topic))
    assert dom["care"] is care
    if care:
        assert dom["generic"] and ap.HEALTH not in dom["img_labels"]


def test_medical_product_decks_are_no_match_for_a_care_topic() -> None:
    needs = ap.plan_needs("社区养老年度总结")
    for code in ("D150", "D061", "D020", "D075"):  # microscopes, TCM devices, gelatin, dressings ...: imagery stays
        rec = ap.pool_entry(code, "flagship_3d")
        assert rec is not None
        assert ap.imagery_verdict(rec, needs)["state"] == "hold", code
    for code in ("D146", "D118"):  # r4 vault scan: their medical pictures are slide pictures only, hidden at rewrite
        assert ap.imagery_verdict(ap.pool_entry(code, "flagship_3d"), needs)["state"] == "neutralized", code
    res = _suggest("社区养老年度总结", n=6)
    for c in res["candidates"]:
        tags = ap.deck_imagery(c)[0]
        assert "medical" not in tags or c.get("imagery_state") == "neutralized", c["code"]
        if "medical" in tags:
            assert "主题对得上" not in c["why"], c["code"]  # a de-imaged layout, never a topic match
    # The pick is a neutral, care or de-imaged deck, never a medical product deck shown as a topic match.
    pick = ap.pool_entry(res["pick"]["code"], "flagship_3d")
    assert ap.is_neutral(pick) or ap.deck_imagery(pick)[0] == ["care"] or pick.get("imagery_slots")


def test_a_clinical_topic_still_gets_its_medical_decks() -> None:
    d020 = ap.pool_entry("D020", "flagship_3d")
    assert ap.imagery_verdict(d020, ap.plan_needs("可降解止血明胶创业路演"))["state"] == "ok"  # its own subject
    needs = ap.plan_needs("医用止血敷料创新创业路演")
    assert ap.imagery_verdict(d020, needs)["state"] == "ok"
    assert ap._topic_match(d020, needs)[0] == 2


def test_care_imagery_fits_care_and_public_welfare_topics() -> None:
    rec = _rec("Z1", ["care"])
    assert ap.imagery_verdict(rec, ap.plan_needs("社区养老年度总结"))["state"] == "ok"
    assert ap.imagery_verdict(rec, ap.plan_needs("大学生志愿服务总结"))["state"] == "ok"
    assert ap.imagery_verdict(rec, ap.plan_needs("跨境电商SaaS融资路演"))["state"] == "soft"


def test_party_red_ranks_behind_neutral_for_public_topics_that_do_not_name_the_party() -> None:
    pool = [_rec("N1", [], name="N1-通用"), _rec("P1", ["party"], name="P1-红色", topics=["红色/思政"],
                                                 hue="红", style=["红色党建"])]
    ranked = {r["code"]: r for r in ap.rank_anchors("街道政务工作汇报", "flagship_3d", pool=pool, gates=False)}
    assert ranked["N1"]["score"] > ranked["P1"]["score"]
    assert "排在通用模板后面" in ranked["P1"]["why"]
    ranked = {r["code"]: r for r in ap.rank_anchors("社区党建工作汇报", "flagship_3d", pool=pool, gates=False)}
    assert ranked["P1"]["score"] > ranked["N1"]["score"]


def test_domain_affinity_keeps_clinical_decks_off_care_topics() -> None:
    from openppt.scene_bank.cool_bank import _domain_affinity_delta  # noqa: PLC0415

    assert _domain_affinity_delta("社区养老年度总结", {"name": "27-可降解止血明胶"}) <= -18
    assert _domain_affinity_delta("可降解止血材料路演", {"name": "27-可降解止血明胶"}) > -18
    assert _domain_affinity_delta("社区养老年度总结", {"name": "12-让生命带着尊严"}) > -18
    assert _domain_affinity_delta("跨境电商SaaS融资路演", {"name": "12-让生命带着尊严"}) <= -18


# ---- 2. imagery in picture slots: offered as neutral, pictures hidden ----------------------------------------------

def test_slot_imagery_decks_are_neutralized_for_generic_topics_only() -> None:
    rec = _rec("Z2", ["medical"], imagery_slots=True)
    v = ap.imagery_verdict(rec, ap.plan_needs("年度工作总结"))
    assert v["state"] == "neutralized" and "图片位" in v["reason"]
    assert ap.imagery_verdict(rec, ap.plan_needs("医疗器械创新路演"))["state"] == "ok"
    # Baked imagery (party red, fields) and the neon look never come off with the pictures.
    assert ap.imagery_verdict(_rec("Z3", ["rural"], imagery_slots=True), ap.plan_needs("年度工作总结"))["state"] == "hold"
    assert ap.imagery_verdict(_rec("Z4", [], fx=True, imagery_slots=True),
                              ap.plan_needs("年度工作总结"))["state"] == "hold"


def test_neutralized_decks_rank_behind_true_neutral_ones() -> None:
    pool = [_rec("N1", []), _rec("M1", ["medical"], imagery_slots=True, name="M1-医疗", hue="青")]
    ranked = ap.rank_anchors("年度工作总结", "flagship_3d", pool=pool, gates=False)
    assert [r["code"] for r in ranked] == ["N1", "M1"]
    m1 = ranked[1]
    assert m1["neutral_fit"] and m1["imagery_state"] == "neutralized"
    assert "自动隐藏" in ap.imagery_label(m1)


def test_shipped_pool_marks_slot_imagery_decks_and_the_review_agrees() -> None:
    review = json.loads((REPO / "scripts" / "anchor_pool_review.json").read_text(encoding="utf-8"))
    marked = {r["code"] for r in ap.load_anchor_pool("flagship_3d") if r.get("imagery_slots")}
    assert marked == {c for c, v in review.items() if isinstance(v, dict) and v.get("imagery_slots")}
    assert {"D094", "D063", "D047", "D067", "D117", "D118", "D123", "D146"} <= marked  # r4 vault scan
    # A medical look baked into the layout (DNA corner strand, molecule wash) does not come off with the pictures.
    assert not {"D020", "D075"} & marked
    assert all(review[c].get("imagery_slots_rejected") for c in ("D020", "D075"))


@pytest.mark.parametrize("topic", GENERIC_TOPICS)
def test_every_generic_topic_gets_four_clean_fitting_candidates(topic: str) -> None:
    res = _suggest(topic)
    clean = [c for c in res["candidates"] if not c.get("flag") and (c.get("neutral_fit") or c["tier"] >= 1)]
    assert len(clean) >= 4, [(c["code"], c.get("flag")) for c in res["candidates"]]
    assert res["pick"]["code"] == clean[0]["code"]


def _stock_contract(topic: str) -> dict[str, Any]:
    pics = [
        {"pic_idx": 0, "role": "content_photo", "box_pt": [448.0, 0.0, 512.0, 540.0], "aspect": 0.95},
        {"pic_idx": 1, "role": "content_photo", "box_pt": [60.0, 100.0, 80.0, 80.0], "aspect": 1.0},  # an icon
    ]
    name = "03-医心匠造"
    return {
        "mode": "flagship_3d", "slide_size_pt": [960, 540], "sync_groups": [], "topic": topic,
        "anchor_deck": {"name": name, "rel": "x/03-医心匠造.pptx", "catalog": {"code": "D094"}},
        "slide_scenes": [{"slide": 1, "target_scene": "cover", "deck_name": name, "orig_p": 1},
                         {"slide": 2, "target_scene": "pain_points", "deck_name": name, "orig_p": 5},
                         {"slide": 3, "target_scene": "closing", "deck_name": "24-火眼金睛蓝白", "orig_p": 23}],
        "slides": [{"slide": i, "slots": [], "charts": [], "tables": [], "replaceable_pics": [dict(p) for p in pics]}
                   for i in (1, 2, 3)],
    }


def test_spec_template_auto_hides_the_anchors_off_topic_subject_photos() -> None:
    tpl = build_spec_template(_stock_contract("某街道社区养老服务站年度工作总结"))
    for s in ("1", "2"):
        sl = tpl["slides"][s]
        assert sl["_auto_hide_stock_pics"] == [0]  # the big photo; the 80 pt icon stays
        assert "自动隐藏" in sl["pic_guide"]["off_topic_stock_photos"]["note"]
        assert 0 not in (sl.get("hide_pics") or [])  # not a hard hide: a filled pic is kept
    assert "_auto_hide_stock_pics" not in tpl["slides"]["3"]  # another deck's page
    on_topic = build_spec_template(_stock_contract("医疗器械创新产品融资路演"))
    assert all("_auto_hide_stock_pics" not in sl for sl in on_topic["slides"].values() if isinstance(sl, dict))


def test_stock_hide_reason_needs_a_marked_pool_anchor() -> None:
    assert ap.stock_imagery_hide_reason(_stock_contract("年度工作总结"))
    c = _stock_contract("年度工作总结")
    c["anchor_deck"] = {"name": "14-蓝白色医疗", "catalog": {"code": "D150"}}  # medical, but not in picture slots only
    assert ap.stock_imagery_hide_reason(c) is None
    c["custom_user_template"] = True
    assert ap.stock_imagery_hide_reason(c) is None


# ---- 3. one decisive pick ------------------------------------------------------------------------------------------

def test_pick_diverse_prefers_a_clean_same_look_deck_over_a_flagged_new_look() -> None:
    ranked = [_rec("A1", [], name="A1-一"), _rec("A2", [], name="A2-二"),
              {**_rec("F1", [], name="F1-三", hue="绿"), "flag": "意象：x"}]
    chosen, relaxed = ap.pick_diverse(ranked, 2)
    assert [c["code"] for c in chosen] == ["A1", "A2"] and relaxed


def test_decisive_pick_names_one_code_a_reason_and_a_runner_up() -> None:
    cands = [{**_rec("F1", []), "flag": "旧审计：x", "why": "a"},
             {**_rec("C1", []), "why": "通用风格，不带行业意象；A 类：…；5/5 页的标题位偏短（最短只放 2 字）"},
             {**_rec("C2", [], cls="S"), "why": "主题对得上：教育/公益；S 类：…"}]
    pick = ap.decisive_pick(cands)
    assert pick["code"] == "C1" and "通用风格" in pick["reason"] and "标题位偏短" in pick["reason"]
    assert pick["runner_up"]["code"] == "C2" and "caution" not in pick
    only_flagged = ap.decisive_pick([cands[0]])
    assert only_flagged["code"] == "F1" and "质量提示" in only_flagged["caution"]
    assert ap.decisive_pick([]) is None


# ---- 4. borrowed structure pages match the anchor's style ----------------------------------------------------------

def test_pool_review_settles_structure_pages_before_any_borrowing() -> None:
    d020 = {"name": "27-可降解止血明胶", "code": "D020"}
    assert ds.reviewed_supply(d020, "closing") == "compose"
    assert ds.reviewed_supply(d020, "toc") == "compose"
    ok, why = ds.structure_donor_verdict(d020, {"code": "D061", "name": "24-火眼金睛蓝白"}, 23, scene="closing")
    assert not ok and "复核" in why
    borrowed = next(r for r in ap.load_anchor_pool("flagship_3d")
                    if str((r.get("supplied") or {}).get("toc") or "").startswith("借同色系"))
    donor_name = borrowed["supplied"]["toc"].replace("借同色系", "").strip()
    assert ds.reviewed_supply({"code": borrowed["code"]}, "toc") == donor_name
    assert "只借" in ds.structure_donor_verdict({"code": borrowed["code"]}, {"name": "某别的模板"}, 2, scene="toc")[1]
    assert ds.reviewed_supply({"code": "D999"}, "closing") is None  # not a pool deck: measured checks decide


def _slide(p: int, scene: str, vec: int, max_pt: float, giant: int = 0) -> dict[str, Any]:
    return {"p": p, "scene": scene, "vec": vec, "max_pt": max_pt, "buckets": {"giant": giant}}


def test_bank_style_verdict_rejects_busy_shouting_or_brush_pages() -> None:
    anchor = {"fonts": ["微软雅黑", "汉仪雅酷黑 75W"],
              "slides": [_slide(1, "cover", 13, 80.0, 2)] + [_slide(i, "pain_points", 20, 28.0) for i in range(2, 9)]}
    calm = {"fonts": ["思源黑体 CN Bold"], "slides": [_slide(5, "closing", 12, 96.0, 3)]}
    assert ds.bank_style_verdict(anchor, calm, 5) == (True, "")
    busy = {"fonts": ["思源黑体 CN Bold"], "slides": [_slide(23, "closing", 229, 96.0, 3)]}
    assert "装饰太密" in ds.bank_style_verdict(anchor, busy, 23)[1]
    loud = {"fonts": ["思源黑体 CN Bold"], "slides": [_slide(23, "closing", 20, 239.0, 5)]}
    assert "字号" in ds.bank_style_verdict(anchor, loud, 23)[1]
    brush = {"fonts": ["云峰飞云体", "思源黑体 CN Bold"], "slides": [_slide(9, "closing", 10, 100.0, 4)]}
    assert "书法" in ds.bank_style_verdict(anchor, brush, 9)[1]
    assert ds.bank_style_verdict({**anchor, "fonts": ["演示镇魂行楷"]}, brush, 9) == (True, "")
    assert ds.bank_style_verdict({}, busy, 23) == (True, "")  # no bank slides: no verdict


def test_r2_yanglao_closing_donor_is_rejected_by_the_bank_measures() -> None:
    from openppt.cli import _cached_bank  # noqa: PLC0415

    bank = _cached_bank("flagship_3d", None)
    if not bank:
        pytest.skip("no cached flagship slide bank")
    by = {d["name"]: d for d in bank.get("decks") or []}
    anchor, donor = by.get("27-可降解止血明胶"), by.get("24-火眼金睛蓝白")
    if not anchor or not donor:
        pytest.skip("decks not in the cached bank")
    assert not ds.bank_style_verdict(anchor, donor, 23)[0]  # cone + orange balls + 239 pt brush 「致谢」
    assert not ds.structure_donor_verdict(anchor, donor, 23, scene="closing")[0]


# ---- 5. v14 re-judgement ---------------------------------------------------------------------------------------------

def test_d007_and_d060_stay_dirty_after_the_v14_rejudgement() -> None:
    from openppt.scene_bank.cool_bank import _dirty_flagship_deck_penalty  # noqa: PLC0415

    review = json.loads((REPO / "scripts" / "anchor_pool_review.json").read_text(encoding="utf-8"))
    for code, name in (("D007", "04-低碳时代"), ("D060", "39-桥平科技")):
        d = review[code]["dirty"]
        assert d["keep"] is True and "v14" in d["evidence"]
        assert _dirty_flagship_deck_penalty({"name": name, "rel": f"x/{name}.pptx"}) >= 50

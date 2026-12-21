"""Class S, the imagery / neutrality signal, the header-capacity fit and determinism of the anchor pool.
Offline: the pool ships with the package; logic cases use small synthetic pools."""
from __future__ import annotations

import json
from typing import Any

import pytest

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
from openppt.scene_bank import anchor_pool as ap

ROBOT_DECKS = {"D033", "D037", "D083", "D112", "D071"}  # AI robot / hologram / chip stages


@pytest.fixture(autouse=True)
def _no_usage(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OPENPPT_USAGE_FILE", "off")


def _rec(code: str, **kw: Any) -> dict[str, Any]:
    base = {
        "code": code, "mode": "flagship_3d", "cls": "A", "name": f"{code}-测试", "rel": f"x/{code}.pptx", "hue": "蓝",
        "polarity": "浅底", "style": ["简约商务"], "topics": ["通用"], "one_line": "", "reasons": [], "fit": {},
    }
    base.update(kw)
    return base


# ---- class S -----------------------------------------------------------------------------------------------------

def test_pool_ships_class_s_with_supplied_pages_and_counts_match() -> None:
    raw = json.loads(ap.POOL_PATH.read_text(encoding="utf-8"))
    rows = ap.load_anchor_pool("flagship_3d")
    s_rows = [r for r in rows if r["cls"] == "S"]
    assert s_rows, "the pool has no class S deck"
    for r in s_rows:
        assert r["supplied"] and set(r["supplied"]) <= {"toc", "closing", "dividers"}
        assert r["reasons"] and r["preview"]["path"] == f"previews/decks/{r['code']}_sheet.jpg"
    for cls, n in raw["counts"]["flagship_3d"].items():
        assert sum(1 for r in rows if r["cls"] == cls) == n


def test_class_s_ranks_between_a_and_b_and_says_what_was_supplied() -> None:
    pool = [
        _rec("D901", cls="B", reasons=["过渡页省略"]),
        _rec("D902", cls="S", supplied={"closing": "借同色系 D061"}, reasons=["封底借用"]),
        _rec("D903", cls="A"),
    ]
    ranked = ap.rank_anchors("年度工作总结", "flagship_3d", pool=pool, gates=False)
    assert [r["code"] for r in ranked] == ["D903", "D902", "D901"]
    assert "S 类" in ranked[1]["why"] and "封底" in ranked[1]["why"]


def test_class_s_is_no_auto_anchor_when_the_outline_has_dividers() -> None:
    pool = [_rec("D902", cls="S", supplied={"toc": "借同色系 D013"}, reasons=["目录借用"])]
    with_div = ap.plan_needs("年度工作总结", scenes=["cover", "toc", "section_divider", "content", "closing"])
    assert ap.auto_anchor("年度工作总结", "flagship_3d", needs=with_div, pool=pool) is None
    no_div = ap.plan_needs("年度工作总结", scenes=["cover", "toc", "content", "closing"])
    pick = ap.auto_anchor("年度工作总结", "flagship_3d", needs=no_div, pool=pool)
    assert pick is not None and pick["cls"] == "S"


# ---- imagery -----------------------------------------------------------------------------------------------------

def test_classify_imagery_from_catalog_labels() -> None:
    tags, fx = ap.classify_imagery({"style": ["科技光效", "3D立体舞台"], "polarity": "深底", "topics": ["信息科技/AI"]})
    assert tags == ["tech"] and fx
    tags, fx = ap.classify_imagery({"style": ["红色党建", "田园乡村"], "polarity": "浅底", "topics": ["农业/乡村振兴"]})
    assert tags == ["party", "rural"] and not fx
    assert ap.classify_imagery({"style": ["简约商务"], "polarity": "浅底", "topics": ["通用"]}) == ([], False)


def test_imagery_label_is_chinese_for_the_suggest_output() -> None:
    assert ap.imagery_label(_rec("D920", imagery=[], fx=False)) == "通用"
    assert ap.imagery_label(_rec("D921", imagery=["tech"], fx=True, polarity="深底")) == "科技（霓虹光效）"
    assert ap.imagery_label(_rec("D922", imagery=["party", "rural"], fx=False)) == "红色党建、田园农业"
    assert ap.imagery_label(_rec("D923", imagery=["consumer:咖啡,茶"], fx=False)) == "消费品（咖啡、茶）"


def test_every_flagship_record_carries_reviewed_imagery_fields() -> None:
    for r in ap.load_anchor_pool("flagship_3d"):
        assert isinstance(r.get("imagery"), list) and isinstance(r.get("fx"), bool), r["code"]


@pytest.mark.parametrize("topic", ["社区养老服务站年度工作总结", "企业年度营销总结汇报", "年度工作总结", "营销总结"])
def test_generic_and_public_service_topics_never_rank_a_robot_or_neon_deck(topic: str) -> None:
    res = ap.suggest_anchors(topic, "flagship_3d", n=8)
    codes = [c["code"] for c in res["candidates"]]
    assert codes, topic
    assert not set(codes) & ROBOT_DECKS, (topic, codes)
    for c in res["candidates"]:
        tags, fx = ap.deck_imagery(c)
        assert not fx or ap._specific_phrases(topic, c), (topic, c["code"])
        assert "rural" not in tags and "heritage" not in tags, (topic, c["code"], tags)


def test_robot_deck_is_held_for_old_age_care_but_kept_for_ai_topics() -> None:
    hard, _soft = ap.planner_gate_split("社区养老服务站年度工作总结", "flagship_3d")
    held = {r["code"] for r in ap.load_anchor_pool("flagship_3d") if r["rel"] in hard}
    assert {"D033", "D037"} <= held
    hard2, _ = ap.planner_gate_split("AI 医疗机器人创业路演", "flagship_3d")
    held2 = {r["code"] for r in ap.load_anchor_pool("flagship_3d") if r["rel"] in hard2}
    assert not {"D033", "D037"} & held2


def test_rural_imagery_is_held_for_saas_and_allowed_for_agriculture() -> None:
    pool = [_rec("D910", imagery=["rural"], fx=False, topics=["农业/乡村振兴"], style=["田园乡村"]), _rec("D911", imagery=[], fx=False)]
    needs = ap.plan_needs("跨境电商SaaS商业计划书")
    assert ap.imagery_verdict(pool[0], needs)["state"] == "hold"
    assert ap.imagery_verdict(pool[1], needs)["state"] == "neutral"
    assert ap.imagery_verdict(pool[0], ap.plan_needs("智慧农业无人机植保项目路演"))["state"] == "ok"
    assert [r["code"] for r in ap.suggest_anchors("跨境电商SaaS商业计划书", "flagship_3d", pool=pool, n=4)["candidates"]] == ["D911"]


def test_party_red_fits_public_service_topics_only() -> None:
    d = _rec("D912", imagery=["party"], fx=False)
    assert ap.imagery_verdict(d, ap.plan_needs("街道办事处政务工作报告"))["state"] == "ok"
    assert ap.imagery_verdict(d, ap.plan_needs("跨境电商SaaS商业计划书"))["state"] == "hold"


def test_subject_tag_needs_the_topic_to_name_the_subject() -> None:
    d = _rec("D913", imagery=["consumer:咖啡,茶"], fx=False)
    assert ap.imagery_verdict(d, ap.plan_needs("咖啡连锁品牌融资路演"))["state"] == "ok"
    assert ap.imagery_verdict(d, ap.plan_needs("企业年度营销总结"))["state"] == "soft"


def test_neon_look_needs_a_tech_topic_or_a_named_subject() -> None:
    d = _rec("D914", imagery=[], fx=True, polarity="深底")
    assert ap.imagery_verdict(d, ap.plan_needs("年度工作总结"))["state"] == "hold"
    assert ap.imagery_verdict(d, ap.plan_needs("AI 芯片设计创业路演"))["state"] == "ok"


def test_neutral_decks_come_first_for_topics_that_name_no_domain() -> None:
    pool = [
        _rec("D920", cls="A", imagery=[], fx=False),
        _rec("D921", cls="A", imagery=["edu"], fx=False, topics=["教育/公益"]),
        _rec("D922", cls="A", imagery=["industry"], fx=False, topics=["智能制造/硬件"]),
    ]
    ranked = ap.rank_anchors("年度工作总结", "flagship_3d", pool=pool, gates=False)
    assert ranked[0]["code"] == "D920" and ranked[0]["neutral_fit"]
    assert ap.auto_anchor("年度工作总结", "flagship_3d", pool=pool)["code"] == "D920"


# ---- header capacity ---------------------------------------------------------------------------------------------

def test_short_title_slots_rank_behind_sentence_headers() -> None:
    long_h = {"pages": 8, "short": 0, "min_cap": None}
    short_h = {"pages": 8, "short": 7, "min_cap": 3}
    pool = [_rec("D930", heading=short_h), _rec("D931", heading=long_h), _rec("D932")]
    ranked = ap.rank_anchors("年度工作总结", "flagship_3d", pool=pool, gates=False)
    assert [r["code"] for r in ranked] == ["D931", "D932", "D930"]
    assert "标题位偏短" in ranked[2]["why"] and "放得下一句话" in ranked[0]["why"]


# ---- determinism -------------------------------------------------------------------------------------------------

@pytest.mark.parametrize("topic", ["社区养老服务站年度工作总结", "智慧农业无人机植保项目路演", "AI芯片设计创业路演"])
def test_suggest_is_deterministic(topic: str) -> None:
    a = ap.suggest_anchors(topic, "flagship_3d", n=4)
    b = ap.suggest_anchors(topic, "flagship_3d", n=4)
    assert [(c["code"], c["score"]) for c in a["candidates"]] == [(c["code"], c["score"]) for c in b["candidates"]]

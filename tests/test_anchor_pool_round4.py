"""Round-4 pool fixes (r3 judges: D016's dark blue light effects picked for a tea brand and for a street office
reporting to district leaders): a tone per template (formal / warm / tech / academic / business) and a topic plus
audience -> tone mapping the ranking uses and the pick names; more clean generic decks from the vault scan
(``imagery_slots`` / ``tone`` / ``subject_pics`` in the review, mirrored in the pool); D016's tech screenshots and the
templates' fictitious brand marks hidden at rewrite when the topic does not name them; order notes true to the
order; pick carries class / tone / imagery / preview. Offline: pool and review data ship with the package."""
from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pytest

import openppt.cli as cli_mod
from openppt.rewriter.slot_contract import build_spec_template
from openppt.scene_bank import anchor_pool as ap

REPO = Path(__file__).resolve().parents[1]
# The 7 generic topics of round 4 with their audience.
GENERIC = (
    ("某单位2026年度工作总结", "单位领导和全体职工"),
    ("某消费品牌2026年度营销总结", "品牌合作方和经销商"),
    ("区政府2026年重点工作推进情况汇报", "区领导"),
    ("某项目阶段进展汇报", "项目甲方和公司管理层"),
    ("新员工入职培训课件", "新员工"),
    ("社区志愿服务队年度总结", "社区居民和志愿者"),
    ("2026年新品发布会", "消费者和媒体"),
)
TEA = "连锁茶饮品牌山野茶事2026年度市场营销总结"
WASTE = "某街道2026年垃圾分类工作推进情况汇报"


@pytest.fixture(autouse=True)
def _no_usage(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setenv("OPENPPT_USAGE_FILE", "off")


def _suggest(topic: str, audience: str = "", n: int = 4) -> dict[str, Any]:
    pool = ap.load_anchor_pool("flagship_3d")
    return ap.suggest_anchors(topic, "flagship_3d", needs=ap.plan_needs(topic, audience=audience), n=n, pool=pool)


def _rec(code: str, **kw: Any) -> dict[str, Any]:
    base = {"code": code, "mode": "flagship_3d", "cls": "A", "name": f"{code}-测试", "rel": f"x/{code}.pptx",
            "hue": "蓝", "polarity": "浅底", "style": ["简约商务"], "topics": ["通用"], "one_line": "", "reasons": [],
            "fit": {}, "imagery": [], "fx": False}
    base.update(kw)
    return base


# ---- 1. tone -------------------------------------------------------------------------------------------------------

@pytest.mark.parametrize(("topic", "audience", "first", "avoid"), [
    (WASTE, "区领导", "formal", ["tech"]),
    (TEA, "", "warm", ["tech"]),
    ("社区志愿服务队年度总结", "社区居民和志愿者", "warm", ["tech"]),
    ("新员工入职培训课件", "新员工", "business", ["tech"]),
    ("基于 Transformer 的短期电力负荷预测", "答辩委员会", "academic", []),
    ("AI芯片设计创业路演", "", "tech", []),
    ("跨境电商SaaS商业计划书", "", "business", []),  # software: business first, lifts the consumer rule's tech ban
    ("区政府采购SaaS服务情况汇报", "区领导", "formal", ["tech"]),  # ... never the leaders' one
    ("区政府数字化转型工作汇报", "区领导", "formal", []),  # a tech topic (数字化 = 信息科技/AI) bans nothing
])
def test_topic_and_audience_map_to_tones(topic: str, audience: str, first: str, avoid: list[str]) -> None:
    tone = ap.topic_tone(ap.plan_needs(topic, audience=audience))
    assert tone["want"][0] == first, tone
    assert tone["avoid"] == avoid, tone
    assert tone["label"]


def test_audience_comes_from_the_outline_when_not_given() -> None:
    needs = ap.plan_needs("垃圾分类工作推进情况汇报", outline={"audience": "区领导", "pages": []})
    assert needs["audience"] == "区领导"
    assert ap.topic_tone(needs)["want"][0] == "formal"


def test_deck_tone_review_first_then_catalog_labels() -> None:
    assert ap.deck_tone(ap.pool_entry("D016", "flagship_3d")) == ["tech"]
    assert ap.deck_tone(ap.pool_entry("D117", "flagship_3d"))[0] == "formal"
    assert ap.deck_tone(ap.pool_entry("D161", "flagship_3d")) == ["formal"]  # 红色党建
    assert ap.classify_tone(_rec("X", polarity="深底", style=["科技光效"])) == ["tech"]
    assert ap.classify_tone(_rec("X", hue="棕橙")) == ["warm", "business"]
    assert ap.classify_tone(_rec("X", polarity="深底", style=["实景大图"], imagery=["rural"]))[0] == "warm"
    assert ap.classify_tone({"mode": "scientific"}) == ["academic"]
    assert ap.tone_label(ap.pool_entry("D099", "flagship_3d")) == "正式政务、暖色清新"


@pytest.mark.parametrize(("topic", "audience"), [(TEA, ""), (WASTE, "区领导"), *GENERIC])
def test_d016_is_never_the_pick_of_a_non_tech_topic_and_the_pick_names_its_tone(topic: str, audience: str) -> None:
    res = _suggest(topic, audience)
    pick = res["pick"]
    assert pick["code"] != "D016"
    assert "风格是" in pick["reason"]
    assert pick["tone"] and pick["class"] in ("A", "S", "B") and pick["preview"]
    d016 = next(r for r in ap.rank_anchors(topic, "flagship_3d", needs=ap.plan_needs(topic, audience=audience),
                                           soft_flags="rank") if r["code"] == "D016")
    assert d016["tone_fit"] < 0 and "不搭" in d016["why"]


def test_d016_still_leads_tech_topics() -> None:
    ranked = ap.rank_anchors("高校人工智能通识课教学改革汇报", "flagship_3d")
    d016 = next(r for r in ranked if r["code"] == "D016")
    assert d016["tone_fit"] > 0


# ---- 2. supply: four clean fitting candidates per generic topic, matching the tone -----------------------------------

@pytest.mark.parametrize(("topic", "audience"), GENERIC)
def test_every_generic_topic_gets_four_clean_candidates_of_a_fitting_tone(topic: str, audience: str) -> None:
    res = _suggest(topic, audience)
    want = set(ap.topic_tone(ap.plan_needs(topic, audience=audience))["want"])
    clean = [c for c in res["candidates"] if not c.get("flag") and (c.get("neutral_fit") or c["tier"] >= 1)]
    assert len(clean) >= 4, [(c["code"], c.get("flag")) for c in res["candidates"]]
    assert all(set(ap.deck_tone(c)) & want for c in clean), [(c["code"], ap.deck_tone(c)) for c in clean]


def test_tea_brand_gets_the_tea_garden_deck_and_the_review_agrees_with_the_pool() -> None:
    res = _suggest(TEA)
    assert res["pick"]["code"] == "D077" and "暖色清新" in res["pick"]["tone"]
    hard, _soft = ap.planner_gate_split(TEA, "flagship_3d")
    d077 = ap.pool_entry("D077", "flagship_3d")
    assert d077["rel"] not in hard  # its reviewed subject (茶) beats the 乡村振兴 folder name
    held, _ = ap.planner_gate_split("AI 芯片设计创业路演", "flagship_3d")
    assert d077["rel"] in held  # tea gardens on a chip pitch stay out
    review = json.loads((REPO / "scripts" / "anchor_pool_review.json").read_text(encoding="utf-8"))
    for r in ap.load_anchor_pool("flagship_3d"):
        rv = review.get(r["code"]) or {}
        for key in ("tone", "subject_pics"):
            assert r.get(key) == rv.get(key), (r["code"], key)


# ---- 3. template screenshots / brand marks hidden at rewrite --------------------------------------------------------

def _d016_contract(topic: str) -> dict[str, Any]:
    name = "45-智星鸿运"
    pics = [
        {"pic_idx": 0, "role": "decor_or_icon", "box_pt": [500.0, 120.0, 300.0, 200.0], "aspect": 1.5,
         "pixel_size": [1440, 769]},  # a dashboard screenshot
        {"pic_idx": 1, "role": "decor_or_icon", "box_pt": [880.0, 20.0, 40.0, 36.0], "aspect": 1.1,
         "pixel_size": [312, 278]},  # the fictitious company logo
        {"pic_idx": 2, "role": "content_photo", "box_pt": [60.0, 120.0, 300.0, 200.0], "aspect": 1.5,
         "pixel_size": [1000, 667]},  # a plain stock photo: stays
    ]
    return {
        "mode": "flagship_3d", "slide_size_pt": [960, 540], "sync_groups": [], "topic": topic,
        "anchor_deck": {"name": name, "rel": f"x/{name}.pptx", "catalog": {"code": "D016"}},
        "slide_scenes": [{"slide": 1, "target_scene": "pain_points", "deck_name": name, "orig_p": 6}],
        "slides": [{"slide": 1, "slots": [], "charts": [], "tables": [], "replaceable_pics": [dict(p) for p in pics]}],
    }


def test_d016_tech_screenshots_and_logo_hide_for_a_non_tech_topic() -> None:
    plan = ap.stock_imagery_plan(_d016_contract(WASTE))
    assert plan and (1440, 769) in plan["only_px"] and (312, 278) in plan["only_px"] and not plan["big_photos"]
    sl = build_spec_template(_d016_contract(WASTE))["slides"]["1"]
    assert sl["_auto_hide_stock_pics"] == [0, 1]
    # A tech topic keeps the screenshots; the fictitious logo still goes.
    plan = ap.stock_imagery_plan(_d016_contract("AI 芯片设计创业路演"))
    assert plan["only_px"] == frozenset({(312, 278)})
    sl = build_spec_template(_d016_contract("AI 芯片设计创业路演"))["slides"]["1"]
    assert sl["_auto_hide_stock_pics"] == [1]
    # A software pitch names dashboards too, although no catalog tech label (r2_saas regression deck).
    assert ap.stock_imagery_plan(_d016_contract("海链通：跨境电商SaaS平台商业计划书"))["only_px"] == frozenset({(312, 278)})


def test_imagery_slot_deck_hides_big_photos_and_its_brand_mark() -> None:
    c = _d016_contract("新员工入职培训课件")
    c["anchor_deck"] = {"name": "17-净水", "catalog": {"code": "D123"}}
    c["slide_scenes"][0]["deck_name"] = "17-净水"
    plan = ap.stock_imagery_plan(c)
    assert plan["big_photos"] and (724, 435) in plan["only_px"]
    c["topic"] = WASTE  # eco named: the photos stay, the 青山水务 logo goes
    plan = ap.stock_imagery_plan(c)
    assert not plan["big_photos"] and plan["only_px"] == frozenset({(724, 435)})


def test_scientific_deck_without_chart_pages_ranks_lower_for_a_data_outline_when_the_bank_measures_it() -> None:
    def sci(code: str) -> dict[str, Any]:
        return {"code": code, "mode": "scientific", "cls": "A", "name": f"答辩-{code}", "rel": f"t/{code}.pptx",
                "topics": ["毕业答辩"], "fit": {"charts": None, "tables": None, "photo_pages": 0}, "reasons": []}

    pool = [sci("S001"), sci("S002")]
    bank = {"decks": [
        {"rel": "t/S001.pptx", "slides": [{"p": 1, "scene": "cover", "charts": 0, "tables": 0},
                                         {"p": 2, "scene": "general_layout", "charts": 0, "tables": 0}]},
        {"rel": "t/S002.pptx", "slides": [{"p": 1, "scene": "cover", "charts": 0, "tables": 0},
                                         {"p": 2, "scene": "experimental_results", "charts": 2, "tables": 0}]},
    ]}
    outline = {"genre": "答辩", "pages": [{"scene": "cover"}, {"scene": "experimental_results", "data": [1, 2]}]}
    needs = ap.plan_needs("基于 Transformer 的短期电力负荷预测", outline=outline)
    ranked = ap.rank_anchors(needs["topic"], "scientific", needs=needs, pool=pool, bank=bank, gates=False)
    assert [r["code"] for r in ranked] == ["S002", "S001"]
    assert "没有原生图表页" in ranked[1]["why"]
    pick = ap.decisive_pick(ranked)
    assert "没有原生图表页" in pick["runner_up"]["reason"]


# ---- 4. order notes true to the order; pick fields -----------------------------------------------------------------

def test_neutralized_deck_ahead_of_a_neutral_one_does_not_claim_to_rank_behind_it() -> None:
    pool = [
        _rec("N1", hue="蓝", polarity="深底", style=["科技光效"]),  # neutral imagery, tech-flashy
        _rec("M1", imagery=["medical"], imagery_slots=True, name="M1-医疗", hue="棕橙", tone=["warm"]),
    ]
    ranked = ap.rank_anchors(TEA, "flagship_3d", pool=pool, gates=False)
    assert [r["code"] for r in ranked] == ["M1", "N1"]
    assert "后面" not in ranked[0]["why"].split("；")[1] and "N1 前面" in ranked[0]["why"]
    pool[0] = _rec("N1", tone=["warm"])  # a warm neutral deck now leads
    ranked = ap.rank_anchors(TEA, "flagship_3d", pool=pool, gates=False)
    assert [r["code"] for r in ranked] == ["N1", "M1"] and "排在真正通用的模板后面" in ranked[1]["why"]


def test_cli_pick_carries_class_tone_imagery_and_preview(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    rc = cli_mod.main(["templates", "suggest", "--topic", WASTE, "--audience", "区领导", "--n", "4", "--no-preview",
                       "--cache-dir", str(tmp_path / "c")])
    assert rc == 0
    out = json.loads(capsys.readouterr().out)
    pick = out["pick"]
    assert pick["code"] != "D016" and {"class", "tone", "imagery", "preview"} <= set(pick)
    assert pick["preview"]  # the vault path when nothing is cached
    assert out["tone_wanted"]["prefer"][0] == "正式政务" and out["tone_wanted"]["avoid"] == ["科技炫光"]
    assert all(c.get("tone") for c in out["candidates"])
    rc = cli_mod.main(["templates", "suggest", "--topic", "基于 Transformer 的短期电力负荷预测", "--mode", "scientific",
                       "--n", "2", "--no-preview", "--cache-dir", str(tmp_path / "c")])
    pick = json.loads(capsys.readouterr().out)["pick"]
    assert pick["tone"] == "学术素净" and str(pick["preview"]).endswith("_sheet.jpg")

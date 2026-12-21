"""The anchor pool never smuggles a template past the planner's own unnamed-anchor gates (review F1), domain-imagery
decks stay out of tier 2 for topics that do not name their domain (F2), the health re-plan budget survives a dropped
pool pick (F5), a missing pool is said on stderr (F6), and chart userShapes drawings are copied per slide (F4).
Offline: the pool ships with the package, banks are synthetic."""
from __future__ import annotations

import io
import json
import zipfile
from pathlib import Path
from typing import Any

import pytest

import openppt.cli as cli_mod
from openppt.scene_bank import anchor_pool as ap
from openppt.scene_bank.cool_bank import unnamed_anchor_gate as flag_gate
from openppt.scene_bank.cool_bank import unnamed_anchor_topic_gate as topic_gate
from openppt.scene_bank.diversity import normalize_deck_stem
from openppt.scene_bank.scientific_bank import unnamed_anchor_gate as sci_gate
from openppt.vault import connectors


@pytest.fixture(autouse=True)
def _no_network(monkeypatch: pytest.MonkeyPatch) -> None:
    def refuse(*_a: Any, **_kw: Any) -> Any:
        raise AssertionError("network access in an offline test")

    monkeypatch.setattr(connectors.urllib.request, "urlopen", refuse)


def _usage(*names: str) -> dict[str, Any]:
    return {"anchors": [{"stem": normalize_deck_stem(n), "name": n, "ts": float(i)} for i, n in enumerate(names)]}


# ---- F1: the planner's gates apply to the pool ---------------------------------------------------------------------

# Decks the round-2 render review kept on the dirty list (cool_bank._KNOWN_DIRTY_FLAGSHIP_PENALTIES) + a rural deck.
_POISON = ("15-冠维科技", "17-蓝星慧聚", "21-石破天金", "39-桥平科技", "15-柑橘", "16-智慧医疗")


@pytest.mark.parametrize("topic", ["AI 芯片设计创业路演", "AI 芯片", "智慧医疗影像平台", "工业机器人视觉检测"])
def test_auto_pick_and_rotation_never_reach_dirty_or_domain_clashing_decks(topic: str) -> None:
    needs = ap.plan_needs(topic, scenes=["cover", "toc", "pain_points", "closing"])
    hard, soft = ap.planner_gate_split(topic, "flagship_3d")
    used: list[str] = []
    for _ in range(6):
        pick = ap.auto_anchor(topic, "flagship_3d", needs=needs, usage=_usage(*used))
        if pick is None:
            break
        assert not any(tok in pick["name"] for tok in _POISON), pick["name"]
        assert pick["rel"] not in hard and pick["rel"] not in soft, pick["name"]
        stem = {"name": pick["name"], "rel": pick["rel"].rsplit("/", 1)[-1]}
        assert topic_gate(stem, topic) is None and flag_gate(stem, topic) is None
        used.append(pick["name"])
    # Suggest never shows a topic clash; a quality flag is shown, ranked lower, with its reason, so the agent can
    # judge the preview.
    for c in ap.suggest_anchors(topic, "flagship_3d", n=8)["candidates"]:
        assert c["rel"] not in hard, (c["code"], c["name"])
        assert topic_gate({"name": c["name"], "rel": c["rel"].rsplit("/", 1)[-1]}, topic) is None
        if c["rel"] in soft:
            assert c.get("flag") and "质量提示" in c["why"], (c["code"], c["name"])


def test_gate_exclusions_name_the_reason() -> None:
    pool = ap.load_anchor_pool("flagship_3d")
    gated = ap.planner_gate_exclusions("AI 芯片设计创业路演", "flagship_3d", pool)
    by_name = {r["name"]: r["rel"] for r in pool}
    dirty = next(rel for name, rel in by_name.items() if "15-冠维科技" in name)
    assert "脏模板" in gated[dirty]
    rural = next(rel for name, rel in by_name.items() if "05-中国乡村振兴" in name)
    assert "行业意象" in gated[rural]
    # With gates off the ranking still sees them (the planner-independent view used by the pool sweep).
    assert any("15-冠维科技" in r["name"] for r in ap.rank_anchors("AI 芯片设计创业路演", "flagship_3d", gates=False))


def test_bank_measurements_gate_a_pool_record_the_names_do_not() -> None:
    """A mixed light interior / a non-editable cover is only known from the local bank's measured deck."""
    rec = {"code": "D901", "mode": "flagship_3d", "cls": "A", "name": "1-甲", "rel": "x/1.pptx", "hue": "蓝",
           "polarity": "深底", "style": ["科技光效"], "topics": ["信息科技/AI"], "one_line": "", "fit": {}, "reasons": []}
    rec2 = {**rec, "code": "D902", "name": "2-乙", "rel": "x/2.pptx", "hue": "绿"}
    slides = [{"p": i, "hdr": f"标题{i}"} for i in range(1, 10)]
    mixed = {"rel": "x/1.pptx", "name": "1-甲", "color_family": "neon_blue", "polarity": "dark",
             "light_text_ratio": 0.5, "cover_editable": True, "slides": slides}
    clean = {"rel": "x/2.pptx", "name": "2-乙", "color_family": "neon_blue", "polarity": "dark",
             "light_text_ratio": 0.95, "cover_editable": True, "slides": slides}
    bank = {"decks": [mixed, clean]}
    gated = ap.planner_gate_exclusions("AI 平台", "flagship_3d", [rec, rec2], bank)
    assert set(gated) == {"x/1.pptx"} and "明暗混搭" in gated["x/1.pptx"]
    pick = ap.auto_anchor("AI 平台", "flagship_3d", pool=[rec, rec2], bank=bank)
    assert pick is not None and pick["code"] == "D902"
    # Non-editable cover while the bank has editable ones.
    bank2 = {"decks": [dict(mixed, light_text_ratio=0.95, cover_editable=False), clean]}
    assert "封面" in ap.planner_gate_exclusions("AI 平台", "flagship_3d", [rec, rec2], bank2)["x/1.pptx"]


def test_scientific_gates_hold_back_pink_and_dirty_decks() -> None:
    topic = "国家自然科学基金青年项目申请"
    pool = ap.load_anchor_pool("scientific")
    gated = ap.planner_gate_exclusions(topic, "scientific", pool)
    codes = {r["rel"]: r["code"] for r in pool}
    assert {"S053", "S061"} <= {codes[k] for k in gated}
    for c in ap.suggest_anchors(topic, "scientific", n=8)["candidates"]:
        if sci_gate({"name": c["name"], "rel": c["rel"]}, topic) is not None:
            assert c.get("flag"), c["code"]
    # A deck the bank measured dirty (master-title residue on the cover) is held back even with a clean name.
    rec = {"code": "S901", "mode": "scientific", "cls": "A", "name": "毕业论文答辩模板 (99)", "rel": "templates/z/99.pptx",
           "topics": ["毕业答辩"], "one_line": "", "fit": {}, "reasons": []}
    deck = {"rel": "templates/z/99.pptx", "name": "毕业论文答辩模板 (99)",
            "slides": [{"p": 1, "hdr": "单击此处编辑母版标题样式"}, {"p": 2, "hdr": "目录"}]}
    assert ap.planner_gate_exclusions("毕业答辩", "scientific", [rec], {"decks": [deck]})
    assert ap.planner_gate_exclusions("毕业答辩", "scientific", [rec], None) == {}


def test_crested_jingdian_series_ranks_below_like_in_the_planner() -> None:
    base = {"mode": "scientific", "cls": "A", "topics": ["毕业答辩"], "one_line": "", "fit": {}, "reasons": []}
    a = {**base, "code": "S901", "name": "学术答辩静 (3)", "rel": "templates/a.pptx"}
    b = {**base, "code": "S902", "name": "毕业论文答辩模板 (3)", "rel": "templates/b.pptx"}
    ranked = ap.rank_anchors("毕业答辩", "scientific", pool=[a, b])
    assert ranked[0]["code"] == "S902" and "学术答辩静" in ranked[1]["why"]


def test_cli_auto_pick_passes_the_local_bank_to_the_gates(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    topic = "智慧农业无人机植保"
    scenes = ["cover", "toc", "section_divider", "closing"]
    first = cli_mod._auto_anchor_pick(topic, "flagship_3d", scenes, None, None, tmp_path / "c")
    assert first is not None
    rel = first["entry"]["rel"]
    slides = [{"p": i, "hdr": f"标题{i}"} for i in range(1, 10)]
    bank = {"decks": [{"rel": r["rel"], "name": r["name"], "polarity": "dark", "light_text_ratio": 0.95,
                       "cover_editable": True, "slides": slides} for r in ap.load_anchor_pool("flagship_3d")]}
    for d in bank["decks"]:
        if d["rel"] == rel:
            d["light_text_ratio"] = 0.4  # measured mixed light interior
    monkeypatch.setattr(cli_mod, "_cached_bank", lambda mode, cache_dir: bank)
    second = cli_mod._auto_anchor_pick(topic, "flagship_3d", scenes, None, None, tmp_path / "c")
    assert second is not None and second["entry"]["rel"] != rel


def test_suggest_ranks_old_audit_flags_lower_and_auto_pick_skips_them() -> None:
    """The v0.6.1 dirty list predates the vault cleaning: suggest keeps such a deck (lower, reason shown) so the
    business / tech pool is not cut to a handful; the automatic pick still never takes it."""
    base = {"mode": "flagship_3d", "cls": "A", "hue": "蓝", "polarity": "深底", "style": ["科技光效"],
            "topics": ["信息科技/AI"], "one_line": "", "fit": {}, "reasons": []}
    dirty = {**base, "code": "D901", "name": "15-冠维科技", "rel": "x/15-冠维科技.pptx"}
    clean = {**base, "code": "D902", "name": "2-乙", "rel": "x/2.pptx", "hue": "绿"}
    rural = {**base, "code": "D903", "name": "3-乡村振兴", "rel": "x/3-乡村振兴.pptx", "topics": ["农业/乡村振兴"]}
    pool = [dirty, clean, rural]
    hard, soft = ap.planner_gate_split("AI 平台创业路演", "flagship_3d", pool)
    assert set(hard) == {rural["rel"]} and set(soft) == {dirty["rel"]} and "脏模板" in soft[dirty["rel"]]
    res = ap.suggest_anchors("AI 平台创业路演", "flagship_3d", n=4, pool=pool)
    codes = [c["code"] for c in res["candidates"]]
    assert codes == ["D902", "D901"], codes
    assert "质量提示" in res["candidates"][1]["why"] and res["candidates"][1]["flag"].startswith("旧审计：")
    assert ap.auto_anchor("AI 平台创业路演", "flagship_3d", pool=pool)["code"] == "D902"
    assert ap.auto_anchor("AI 平台创业路演", "flagship_3d", pool=[dirty, rural]) is None



def test_measured_flags_say_so_and_an_uneditable_cover_stays_held() -> None:
    """A flag from the local bank's measured deck is labelled 实测, not 旧审计; a non-editable cover cannot be judged
    from a preview, so suggest holds it like the planner does."""
    rec = {"code": "D901", "mode": "flagship_3d", "cls": "A", "name": "1-甲", "rel": "x/1.pptx", "hue": "蓝",
           "polarity": "深底", "style": ["科技光效"], "topics": ["信息科技/AI"], "one_line": "", "fit": {}, "reasons": []}
    rec2 = {**rec, "code": "D902", "name": "2-乙", "rel": "x/2.pptx", "hue": "绿"}
    rec3 = {**rec, "code": "D903", "name": "3-丙", "rel": "x/3.pptx", "hue": "青"}
    slides = [{"p": i, "hdr": f"标题{i}"} for i in range(1, 10)]
    base = {"color_family": "neon_blue", "polarity": "dark", "light_text_ratio": 0.95, "cover_editable": True,
            "slides": slides}
    bank = {"decks": [{**base, "rel": "x/1.pptx", "name": "1-甲", "light_text_ratio": 0.5},
                      {**base, "rel": "x/2.pptx", "name": "2-乙"},
                      {**base, "rel": "x/3.pptx", "name": "3-丙", "cover_editable": False}]}
    hard, soft = ap.planner_gate_split("AI 平台", "flagship_3d", [rec, rec2, rec3], bank)
    assert hard == {"x/3.pptx": "封面文字不可编辑"}
    assert soft["x/1.pptx"].startswith("实测：") and "明暗混搭" in soft["x/1.pptx"]
    codes = [c["code"] for c in ap.suggest_anchors("AI 平台", "flagship_3d", pool=[rec, rec2, rec3], bank=bank)["candidates"]]
    assert codes == ["D902", "D901"]


def test_topic_gate_reads_the_file_name_not_a_mixed_vault_folder() -> None:
    """A tech deck filed under 「绿色-乡村振兴、科技」 is no rural deck; a rural name still is."""
    base = {"mode": "flagship_3d", "cls": "A", "hue": "绿", "polarity": "深底", "style": ["科技光效"],
            "topics": ["信息科技/AI"], "one_line": "", "fit": {}, "reasons": []}
    tech = {**base, "code": "D901", "name": "06-码出未来", "rel": "A/04-绿色-乡村振兴、科技/06-码出未来.pptx"}
    rural = {**base, "code": "D902", "name": "05-中国乡村振兴", "rel": "A/04-绿色-乡村振兴、科技/05-中国乡村振兴.pptx"}
    hard, _soft = ap.planner_gate_split("AI 编程教育平台路演", "flagship_3d", [tech, rural])
    assert set(hard) == {rural["rel"]}


def test_scientific_quality_flags_rank_lower_in_suggest() -> None:
    base = {"mode": "scientific", "cls": "A", "topics": ["毕业答辩"], "one_line": "", "fit": {}, "reasons": []}
    clean = {**base, "code": "S901", "name": "毕业论文答辩模板 (3)", "rel": "templates/b.pptx"}
    dirty = {**base, "code": "S902", "name": "毕业论文答辩模板 (99)", "rel": "templates/z/99.pptx"}
    deck = {"rel": "templates/z/99.pptx", "name": "毕业论文答辩模板 (99)",
            "slides": [{"p": 1, "hdr": "单击此处编辑母版标题样式"}, {"p": 2, "hdr": "目录"}]}
    bank = {"decks": [deck, {"rel": "templates/b.pptx", "name": "毕业论文答辩模板 (3)",
                             "slides": [{"p": 1, "hdr": "论文题目"}, {"p": 2, "hdr": "目录"}]}]}
    hard, soft = ap.planner_gate_split("毕业答辩", "scientific", [clean, dirty], bank)
    assert not hard and set(soft) == {dirty["rel"]} and soft[dirty["rel"]].startswith("实测：")
    res = ap.suggest_anchors("毕业答辩", "scientific", pool=[clean, dirty], bank=bank)["candidates"]
    assert [c["code"] for c in res] == ["S901", "S902"] and res[1]["flag"]
    assert ap.auto_anchor("毕业答辩", "scientific", pool=[clean, dirty], bank=bank)["code"] == "S901"


def test_cli_suggest_shows_quality_flags(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    rc = cli_mod.main(["templates", "suggest", "--topic", "AI 芯片设计创业路演", "--n", "60", "--no-preview",
                       "--cache-dir", str(tmp_path / "c")])
    assert rc == 0
    out = json.loads(capsys.readouterr().out)
    assert "ranked_lower_by_quality_flags" in out["pool"]
    flagged = [c for c in out["candidates"] if c.get("quality_flag")]
    assert flagged and all(c["quality_flag"].startswith(("旧审计：", "实测：", "意象：")) for c in flagged)
    first_flag = next(i for i, c in enumerate(out["candidates"]) if c.get("quality_flag"))
    assert first_flag > 0

# ---- F2: domain imagery decks need their domain named --------------------------------------------------------------

@pytest.mark.parametrize(
    "topic", ["光伏储能电站项目路演", "跨境电商SaaS商业计划书", "咖啡连锁品牌融资路演", "新能源汽车电池回收商业计划",
              "碳中和监测平台", "校园外卖平台创业"],
)
def test_rural_decks_are_not_tier_two_for_business_or_energy_topics(topic: str) -> None:
    ranked = ap.rank_anchors(topic, "flagship_3d", gates=False)
    assert not [r["code"] for r in ranked if r["tier"] == 2 and r["topics"][0] in ap._DOMAIN_TOPICS]
    needs = ap.plan_needs(topic, scenes=["cover", "toc", "section_divider", "closing"])
    used: list[str] = []
    for _ in range(4):
        pick = ap.auto_anchor(topic, "flagship_3d", needs=needs, usage=_usage(*used))
        if pick is None:
            break
        assert pick["topics"][0] not in ap._DOMAIN_TOPICS, (pick["code"], pick["name"])
        used.append(pick["name"])


def test_domain_deck_still_tier_two_when_its_domain_is_named() -> None:
    ranked = ap.rank_anchors("乡村振兴光伏储能项目", "flagship_3d", gates=False)
    assert any(r["tier"] == 2 and r["topics"][0] == "农业/乡村振兴" for r in ranked)


# ---- F5 / F6: CLI fallbacks ----------------------------------------------------------------------------------------

def test_dropped_auto_pick_keeps_the_health_replan_for_the_planner(monkeypatch: pytest.MonkeyPatch) -> None:
    calls: list[Any] = []
    plans = iter(["x/auto.pptx", "x/planner1.pptx", "x/planner2.pptx"])

    def planner(topic: str, **kw: Any) -> dict[str, Any]:
        calls.append(kw.get("anchor_query"))
        rel = next(plans)
        return {"anchor_deck": {"rel": rel, "name": rel}, "slides": []}

    health = {"x/auto.pptx": 20.0, "x/planner1.pptx": 30.0, "x/planner2.pptx": 95.0}
    monkeypatch.setattr(cli_mod, "_planned_dividers_fail_layout", lambda plan, recipe, cache_dir: False)
    monkeypatch.setattr(cli_mod, "_anchor_health", lambda rel, cache_dir: {"score": health[rel], "reasons": []})
    plan, _ = cli_mod._plan_with_measured_dividers(
        planner, lambda plan, cache_dir=None: {}, "t", {"anchor_query": "x/auto.pptx"}, None, auto_anchor=True,
    )
    assert calls == ["x/auto.pptx", None, None]
    assert plan["anchor_deck"]["rel"] == "x/planner2.pptx"


def test_auto_pick_says_when_the_pool_is_missing(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str],
) -> None:
    monkeypatch.setattr(ap, "load_anchor_pool", lambda mode=None, **kw: [])
    assert cli_mod._auto_anchor_pick("智慧农业", "flagship_3d", None, None, None, tmp_path) is None
    assert "母版池" in capsys.readouterr().err

    def boom(*_a: Any, **_kw: Any) -> Any:
        raise RuntimeError("bad pool")

    monkeypatch.setattr(ap, "load_anchor_pool", boom)
    assert cli_mod._auto_anchor_pick("智慧农业", "flagship_3d", None, None, None, tmp_path) is None
    assert "bad pool" in capsys.readouterr().err


# ---- F4: chart userShapes drawings are per-slide parts -------------------------------------------------------------

_RELS = "http://schemas.openxmlformats.org/package/2006/relationships"
_R_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
_R_USER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chartUserShapes"


def _rels(*targets: tuple[str, str]) -> bytes:
    body = "".join(f'<Relationship Id="rId{i}" Type="{t}" Target="{tg}"/>' for i, (t, tg) in enumerate(targets, 1))
    return f'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="{_RELS}">{body}</Relationships>'.encode()


def test_reused_chart_page_gets_its_own_userShapes_drawing() -> None:
    from lxml import etree as ET

    from openppt.assembler.ooxml_splicer import _clone_part_recursive

    src = {
        "ppt/slides/slide1.xml": b"<s/>",
        "ppt/slides/_rels/slide1.xml.rels": _rels((_R_CHART, "../charts/chart1.xml")),
        "ppt/charts/chart1.xml": b"<c/>",
        "ppt/charts/_rels/chart1.xml.rels": _rels((_R_USER, "../drawings/drawing1.xml")),
        "ppt/drawings/drawing1.xml": b"<d/>",
    }
    dest: dict[str, bytes] = {}
    copied: dict[Any, str] = {}
    counter = [1]
    charts = [
        _clone_part_recursive("anchor", src, {}, {}, "ppt/charts/chart1.xml", tag, dest, {}, {}, copied, counter,
                              passthrough_non_chart=True)
        for tag in ("anc2", "anc3")
    ]
    assert charts[0] != charts[1]
    drawings = []
    for ch in charts:
        rels_p = f"{ch.rsplit('/', 1)[0]}/_rels/{ch.rsplit('/', 1)[1]}.rels"
        tgt = ET.fromstring(dest[rels_p])[0].get("Target")
        drawings.append(tgt)
    assert drawings[0] != drawings[1] and all(d.startswith("../drawings/") for d in drawings)


def test_validate_reports_two_charts_sharing_one_drawing(tmp_path: Path) -> None:
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches

    from openppt.ooxml.package import Package

    prs = Presentation()
    for _ in range(2):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        data = CategoryChartData()
        data.categories = ["a", "b"]
        data.add_series("s", (1, 2))
        s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(4), Inches(3), data)
    buf = io.BytesIO()
    prs.save(buf)
    zin = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    charts = sorted(n for n in zin.namelist() if n.startswith("ppt/charts/chart") and n.endswith(".xml"))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as zout:
        for n in zin.namelist():
            data_b = zin.read(n)
            if n == "[Content_Types].xml":
                data_b = data_b.replace(
                    b"</Types>",
                    b'<Override PartName="/ppt/drawings/drawing1.xml" '
                    b'ContentType="application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"/></Types>',
                )
            for ch in charts:
                rels_n = f"ppt/charts/_rels/{ch.rsplit('/', 1)[1]}.rels"
                if n == rels_n:
                    data_b = data_b.replace(
                        b"</Relationships>",
                        f'<Relationship Id="rIdU" Type="{_R_USER}" Target="../drawings/drawing1.xml"/></Relationships>'.encode(),
                    )
            zout.writestr(n, data_b)
        zout.writestr("ppt/drawings/drawing1.xml", b'<?xml version="1.0"?><c:userShapes xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>')
    errs = Package(out.getvalue()).validate()
    assert [e for e in errs if e["code"] == "SHARED_CHART_PART"]
    assert not [e for e in Package(buf.getvalue()).validate() if e["code"] == "SHARED_CHART_PART"]

"""Proven anchor pool and `templates suggest`: pool data, topic match, look diversity, class A first, rotation by the
usage log, outline fit, local exclusions, preview download checks (sha256 / size), S-code resolution and the default
anchor of `assemble`. Everything runs offline: the pool ships with the package, banks and previews come from
``tmp_path`` caches, and planners are monkeypatched where assembly would start."""
from __future__ import annotations

import hashlib
import json
from pathlib import Path
from typing import Any

import pytest

import openppt.cli as cli_mod
from openppt.cli import main as cli_main
from openppt.errors import VaultError
from openppt.scene_bank import anchor_pool as ap
from openppt.scene_bank.diversity import normalize_deck_stem
from openppt.vault import connectors


class _Stop(Exception):
    """Raised by a fake planner once it has recorded its arguments."""


def _usage(*names: str) -> dict[str, Any]:
    """A usage log whose last entry is the most recent anchor."""
    return {"anchors": [{"stem": normalize_deck_stem(n), "name": n, "ts": float(i)} for i, n in enumerate(names)]}


@pytest.fixture(autouse=True)
def _no_network(monkeypatch: pytest.MonkeyPatch) -> None:
    def refuse(*_a: Any, **_kw: Any) -> Any:
        raise AssertionError("network access in an offline test")

    monkeypatch.setattr(connectors.urllib.request, "urlopen", refuse)


# ---- pool data -----------------------------------------------------------------------------------------------------

def test_pool_ships_only_class_a_s_and_b_with_labels_and_checked_previews() -> None:
    raw = json.loads(ap.POOL_PATH.read_text(encoding="utf-8"))
    rows = ap.load_anchor_pool()
    assert rows and len(rows) == len(raw["anchors"])
    assert {r["cls"] for r in rows} == {"A", "S", "B"} and {r["mode"] for r in rows} == set(ap.MODES)
    for mode, by_cls in raw["counts"].items():
        for cls, n in by_cls.items():
            assert sum(1 for r in rows if r["mode"] == mode and r["cls"] == cls) == n
    codes = [r["code"] for r in rows]
    assert len(codes) == len(set(codes))
    for r in rows:
        assert r["rel"] and r["name"] and isinstance(r["fit"], dict) and isinstance(r["reasons"], list)
        prev = r["preview"]
        if r["mode"] == "flagship_3d":
            assert r["code"].startswith("D") and r["hue"] and r["polarity"] and r["style"] and r["topics"]
            assert prev["path"] == f"previews/decks/{r['code']}_sheet.jpg"
        else:
            assert r["code"].startswith("S") and r["rel"].startswith("templates/")
            assert prev["path"] == f"previews/sci/{r['code']}_sheet.jpg"
        assert len(prev["sha256"]) == 64 and int(prev["size"]) > 0
    # B records say why they are not A.
    assert all(r["reasons"] for r in rows if r["cls"] == "B")


def test_pool_entry_and_s_code_resolution() -> None:
    sci = ap.load_anchor_pool("scientific")[0]
    assert ap.pool_entry(sci["code"].lower(), "scientific")["rel"] == sci["rel"]
    assert ap.pool_entry(sci["rel"], "scientific")["code"] == sci["code"]
    assert ap.resolve_anchor_query(sci["code"], "scientific") == sci["rel"]
    # Flagship planners know D-codes themselves; names are passed through.
    assert ap.resolve_anchor_query("D014", "flagship_3d") == "D014"
    assert ap.resolve_anchor_query("某个模板名", "scientific") == "某个模板名"


def test_bank_anchor_query_accepts_a_pre_cleaning_file_name_only_when_unique() -> None:
    entry = {"mode": "scientific", "rel": "templates/合集/毕业答辩 04.pptx"}
    assert ap.bank_anchor_query(entry, {"decks": [{"rel": "templates/合集/毕业答辩 04.pptx"}]}) == entry["rel"]
    stale = {"decks": [{"rel": "templates/合集/【夕觉】毕业答辩 04.pptx"}, {"rel": "templates/合集/毕业答辩 05.pptx"}]}
    assert ap.bank_anchor_query(entry, stale) == "templates/合集/【夕觉】毕业答辩 04.pptx"
    twins = {"decks": [{"rel": "templates/合集/【蓝】毕业答辩 04.pptx"}, {"rel": "templates/合集/【红】毕业答辩 04.pptx"}]}
    assert ap.bank_anchor_query(entry, twins) is None
    assert ap.bank_anchor_query(entry, {"decks": []}) is None


# ---- ranking: topic, class, diversity ------------------------------------------------------------------------------

@pytest.mark.parametrize(
    ("topic", "mode", "label"),
    [
        ("智慧农业无人机植保", "flagship_3d", "农业/乡村振兴"),
        ("乡村振兴汇报", "flagship_3d", "农业/乡村振兴"),
        ("非遗陶瓷文创品牌", "flagship_3d", "文化/非遗/文旅"),
        ("组会文献汇报：扩散模型", "scientific", "组会/文献"),
        ("国家自然科学基金青年项目申请", "scientific", "基金申报"),
    ],
)
def test_suggest_matches_topic_and_keeps_looks_apart(topic: str, mode: str, label: str) -> None:
    res = ap.suggest_anchors(topic, mode, n=4)
    cands = res["candidates"]
    assert len(cands) == 4 and not res["diversity_relaxed"]
    assert label in cands[0]["topics"] and cands[0]["tier"] == 2
    assert len({ap.look_key(c) for c in cands}) == 4
    assert len({ap.design_stem(c) for c in cands}) == 4
    for c in cands:
        assert c["why"] and c["code"] in {r["code"] for r in ap.load_anchor_pool(mode)}


def test_class_a_ranks_before_class_b_within_a_topic_tier() -> None:
    ranked = ap.rank_anchors("智慧农业无人机植保", "flagship_3d")
    top_tier = [r for r in ranked if r["tier"] == 2]
    assert {r["cls"] for r in top_tier} <= {"A", "S", "B"} and {"A", "B"} <= {r["cls"] for r in top_tier}
    # A outranks B inside a tier among decks of the same tone fit (r4: the tone the topic wants moves a deck by up to
    # 36 points); S (engine-supplied pages) sits between and may interleave with either.
    for tone_pts in {r["tone_fit"] for r in top_tier}:
        same = [r for r in top_tier if r["tone_fit"] == tone_pts]
        if not any(r["cls"] == "A" for r in same):
            continue
        last_a = max(i for i, r in enumerate(same) if r["cls"] == "A")
        assert all(r["cls"] != "B" for r in same[: last_a + 1]), [(r["code"], r["cls"]) for r in same]
    assert ap.suggest_anchors("智慧农业无人机植保", "flagship_3d", n=4)["candidates"][0]["cls"] == "A"


def test_unrelated_topic_holds_back_domain_imagery_decks() -> None:
    """A finance topic names no catalog topic: rice-field / party-red / ink decks fall behind tech and business ones."""
    cands = ap.suggest_anchors("金融风控平台", "flagship_3d", n=4)["candidates"]
    assert all(c["topics"][0] not in ap._DOMAIN_TOPICS for c in cands)
    # Only a neutral deck (no domain imagery, no neon stage) may be picked automatically; else the planner decides.
    pick = ap.auto_anchor("金融风控平台", "flagship_3d")
    assert pick is None or ap.deck_imagery(pick) == ([], False), pick


def test_diversity_relaxes_only_when_the_pool_runs_out() -> None:
    pool = [
        {"code": f"D9{i:02d}", "mode": "flagship_3d", "cls": "A", "name": f"{i}-同款", "rel": f"x/{i}.pptx",
         "hue": "蓝", "polarity": "深底", "style": ["科技光效"], "topics": ["信息科技/AI"], "one_line": "", "fit": {},
         "reasons": []}
        for i in range(3)
    ]
    pool.append({**pool[0], "code": "D999", "name": "9-别款", "rel": "x/9.pptx", "hue": "绿", "polarity": "浅底"})
    res = ap.suggest_anchors("AI 平台", "flagship_3d", n=2, pool=pool)
    assert not res["diversity_relaxed"] and {c["hue"] for c in res["candidates"]} == {"蓝", "绿"}
    res3 = ap.suggest_anchors("AI 平台", "flagship_3d", n=3, pool=pool)
    assert res3["diversity_relaxed"] and len(res3["candidates"]) == 3


def test_colour_variants_of_one_design_are_one_design() -> None:
    a = {"name": "B-201红色左侧导航栏组会文献汇报 PPT 模板"}
    b = {"name": "B-201蓝色左侧导航栏组会文献汇报 PPT 模板"}
    c = {"name": "OD3-上导航栏开题答辩PPT模版（中山绿）"}
    d = {"name": "OD3-上导航栏开题答辩PPT模版（北大红）"}
    assert ap.design_stem(a) == ap.design_stem(b) and ap.design_stem(c) == ap.design_stem(d)
    assert ap.design_stem({"name": "学术答辩-01"}) != ap.design_stem({"name": "学术答辩-02"})
    assert ap.design_stem({"name": "毕业论文答辩模板 (11)"}) != ap.design_stem({"name": "毕业论文答辩模板 (12)"})


# ---- rotation ------------------------------------------------------------------------------------------------------

def test_recently_used_anchor_ranks_lower_and_rotation_is_deterministic() -> None:
    topic = "智慧农业无人机植保"
    first = ap.suggest_anchors(topic, "flagship_3d", n=4)["candidates"]
    again = ap.suggest_anchors(topic, "flagship_3d", n=4)["candidates"]
    assert [c["code"] for c in first] == [c["code"] for c in again]
    top = first[0]
    rotated = ap.suggest_anchors(topic, "flagship_3d", n=4, usage=_usage(top["name"]))["candidates"]
    assert rotated[0]["code"] != top["code"]
    hit = next((c for c in rotated if c["code"] == top["code"]), None)
    assert hit is None or (hit["recency"] > 0 and "最近用过" in hit["why"])
    assert [c["code"] for c in rotated] == [
        c["code"] for c in ap.suggest_anchors(topic, "flagship_3d", n=4, usage=_usage(top["name"]))["candidates"]
    ]


@pytest.mark.parametrize(("topic", "mode"), [("智慧农业无人机植保", "flagship_3d"), ("交通流量预测研究答辩", "scientific")])
def test_auto_anchor_rotates_through_class_a_as_the_usage_log_grows(topic: str, mode: str) -> None:
    needs = ap.plan_needs(topic, scenes=["cover", "toc", "section_divider", "pain_points", "closing"])
    used: list[str] = []
    picks = []
    for _ in range(3):
        pick = ap.auto_anchor(topic, mode, needs=needs, usage=_usage(*used))
        assert pick is not None and pick["cls"] == "A"
        picks.append(pick["code"])
        used.append(pick["name"])
    assert len(set(picks)) == 3


def test_sibling_use_costs_half_and_own_use_costs_full() -> None:
    log = _usage("学术答辩静 (1)")
    own = ap.pool_recency_penalty("学术答辩静 (1)", log)
    sib = ap.pool_recency_penalty("学术答辩静 (10)", log)
    assert own == 45.0 and sib == 22.5
    assert ap.pool_recency_penalty("学术答辩-08", log) == 0.0
    assert ap.pool_recency_penalty("学术答辩-08", None) == 0.0


def test_class_b_only_when_the_plan_has_no_dividers() -> None:
    pool = [
        {"code": "D901", "mode": "flagship_3d", "cls": "B", "name": "1-甲", "rel": "x/1.pptx", "hue": "蓝",
         "polarity": "深底", "style": ["科技光效"], "topics": ["信息科技/AI"], "one_line": "AI 芯片", "fit": {},
         "reasons": ["过渡页省略"]},
        {"code": "D902", "mode": "flagship_3d", "cls": "A", "name": "2-乙", "rel": "x/2.pptx", "hue": "绿",
         "polarity": "浅底", "style": ["田园乡村"], "topics": ["农业/乡村振兴"], "one_line": "", "fit": {}, "reasons": []},
    ]
    with_div = ap.plan_needs("AI 芯片", scenes=["cover", "section_divider", "pain_points", "closing"])
    no_div = ap.plan_needs("AI 芯片", scenes=["cover", "pain_points", "closing"])
    assert ap.auto_anchor("AI 芯片", "flagship_3d", needs=with_div, pool=pool) is None
    assert ap.auto_anchor("AI 芯片", "flagship_3d", needs=no_div, pool=pool)["code"] == "D901"


# ---- outline fit and exclusions ------------------------------------------------------------------------------------

def _fit_deck(**fit: Any) -> dict[str, Any]:
    return {"code": "D900", "mode": "flagship_3d", "cls": "A", "fit": fit}


def test_outline_fit_reads_charts_tables_and_photo_frames() -> None:
    outline = {
        "genre": "路演",
        "chapters": ["市场", "产品"],
        "pages": [
            {"scene": "cover", "title": "封面"},
            {"scene": "market_charts", "title": "市场三年翻倍", "data": {"categories": ["a", "b"]}},
            {"scene": "comparison_table", "title": "比竞品快", "table": {"columns": ["x", "y"]}},
            {"scene": "case_impact", "title": "落地案例", "images": ["a.jpg", "b.jpg"]},
            {"scene": "closing"},
        ],
    }
    needs = ap.plan_needs("测试", scenes=[p["scene"] for p in outline["pages"]], photos=[None, 0, 0, 2, None], outline=outline)
    assert (needs["chart_pages"], needs["table_pages"], needs["photo_pages"], needs["images"]) == (1, 1, 1, 2)
    assert "市场三年翻倍" in needs["text"] and needs["genre"] == "路演"
    good, notes_good = ap._fit(_fit_deck(charts=2, tables=1, photo_pages=2), needs)
    bad, notes_bad = ap._fit(_fit_deck(charts=0, tables=0, photo_pages=0), needs)
    assert good > 0 > bad
    assert any("对比表" in n for n in notes_bad) and any("图表" in n for n in notes_bad)
    no_images = ap.plan_needs("测试", scenes=["cover", "pain_points", "closing"], photos=[None, 0, None])
    heavy, notes_heavy = ap._fit(_fit_deck(photo_pages=4), no_images)
    assert heavy < 0 and any("hide_pics" in n for n in notes_heavy)
    unknown, notes_unknown = ap._fit(_fit_deck(charts=None, tables=None, photo_pages=None), needs)
    # never measured: behind a deck that has them, ahead of one known to lack them (r7_thesis S105)
    assert bad < unknown < 0 < good and any("没测过" in n for n in notes_unknown)


def test_excluded_templates_are_never_suggested(tmp_path: Path) -> None:
    top = ap.suggest_anchors("智慧农业无人机植保", "flagship_3d", n=4)["candidates"][0]
    res = ap.suggest_anchors("智慧农业无人机植保", "flagship_3d", n=4, exclude={top["rel"]: "已拉黑：测试"})
    assert top["code"] not in {c["code"] for c in res["candidates"]}
    # Blocklist and measured health come from the cache root.
    from openppt.scene_bank.scene_validator import block_template

    block_template(top["rel"], "含真人照片", cache_root=tmp_path, aliases=[top["code"]])
    (tmp_path / "chapter_page_geometry.json").write_text(
        json.dumps({"x/sick.pptx": {"health": {"score": 30.0}}, "x/broken.pptx": {"broken": "BadZipFile"}}),
        encoding="utf-8",
    )
    pool = [top, {**top, "code": "D998", "rel": "x/sick.pptx"}, {**top, "code": "D997", "rel": "x/broken.pptx"},
            {**top, "code": "D996", "rel": "x/fine.pptx"}]
    excl = ap.local_exclusions(tmp_path, pool)
    assert excl[top["rel"]].startswith("已拉黑") and "健康分 30" in excl["x/sick.pptx"]
    assert excl["x/broken.pptx"] == "模板包打不开" and "x/fine.pptx" not in excl


# ---- previews ------------------------------------------------------------------------------------------------------

def _sheet_entry(data: bytes) -> dict[str, Any]:
    return {
        "code": "D900", "mode": "flagship_3d",
        "preview": {"path": "previews/decks/D900_sheet.jpg", "sha256": hashlib.sha256(data).hexdigest(), "size": len(data)},
    }


def test_cached_preview_with_matching_sha_and_size_needs_no_download(tmp_path: Path) -> None:
    data = b"\xff\xd8 fake jpeg sheet \xff\xd9"
    dest = tmp_path / "ms_cool" / "previews" / "decks" / "D900_sheet.jpg"
    dest.parent.mkdir(parents=True)
    dest.write_bytes(data)
    for fetch in (True, False):
        got = ap.ensure_preview(_sheet_entry(data), tmp_path, fetch=fetch)
        assert got["preview"] == str(dest.resolve()) and got["preview_source"] == "vault_sheet"
    # A cached copy that does not match is not shown without fetching.
    dest.write_bytes(b"tampered")
    got = ap.ensure_preview(_sheet_entry(data), tmp_path, fetch=False)
    assert got["preview"] is None and "还没下载" in got["preview_note"]


def test_preview_download_rejects_wrong_sha_or_size(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    data = b"\xff\xd8 the real sheet \xff\xd9"
    served = tmp_path / "served.jpg"
    monkeypatch.setattr(connectors.time, "sleep", lambda *_a: None)
    monkeypatch.setattr(connectors.MSCoolVault, "_candidate_urls", lambda self, rel: [served.as_uri()])
    import urllib.request as _ur

    real_open = _ur.OpenerDirector.open
    monkeypatch.setattr(connectors.urllib.request, "urlopen", lambda req, timeout=None: real_open(_ur.build_opener(), req, timeout=timeout))

    served.write_bytes(b"\xff\xd8 something else \xff\xd9 padding!")
    got = ap.ensure_preview(_sheet_entry(data), tmp_path, fetch=True)
    assert got["preview"] is None and "VAULT_SIZE_MISMATCH" in got["preview_note"]

    served.write_bytes(bytes(reversed(data)))  # same size, other bytes
    got = ap.ensure_preview(_sheet_entry(data), tmp_path, fetch=True)
    assert got["preview"] is None and "VAULT_CHECKSUM_MISMATCH" in got["preview_note"]
    assert not (tmp_path / "ms_cool" / "previews" / "decks" / "D900_sheet.jpg").exists()

    served.write_bytes(data)
    got = ap.ensure_preview(_sheet_entry(data), tmp_path, fetch=True)
    assert got["preview_source"] == "vault_sheet" and Path(got["preview"]).read_bytes() == data


def test_scientific_preview_without_fetch_says_so(tmp_path: Path) -> None:
    sci = ap.load_anchor_pool("scientific")[0]
    got = ap.ensure_preview(sci, tmp_path, fetch=False)
    assert got["preview"] is None and "渲染" in got["preview_note"]
    sheet = tmp_path / "hf_scientific" / "previews" / f"{sci['code']}_sheet.png"
    sheet.parent.mkdir(parents=True)
    sheet.write_bytes(b"png")
    got = ap.ensure_preview(sci, tmp_path, fetch=False)
    assert got["preview"] == str(sheet.resolve()) and got["preview_source"] == "rendered"


def test_size_check_on_an_already_cached_file(tmp_path: Path) -> None:
    dest = tmp_path / "x.jpg"
    dest.write_bytes(b"12345")
    with pytest.raises(VaultError):
        # Wrong size: the cached copy is dropped and the (refused) network is tried.
        connectors._atomic_download_candidates([], dest, [{}], expected_size=6)
    assert not dest.exists()


# ---- CLI -----------------------------------------------------------------------------------------------------------

def test_cli_suggest_prints_diverse_candidates_with_next_step(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    rc = cli_main(["templates", "suggest", "--topic", "智慧农业无人机植保", "--n", "3", "--no-preview",
                   "--cache-dir", str(tmp_path / "cache")])
    assert rc == 0
    out = json.loads(capsys.readouterr().out)
    assert out["mode"] == "flagship_3d" and len(out["candidates"]) == 3
    held = out["pool"]["held_by_planner_gates"] + out["pool"]["excluded_here"]
    assert out["pool"]["usable"] + held == out["pool"]["A"] + out["pool"]["S"] + out["pool"]["B"]
    first = out["candidates"][0]
    assert first["class"] == "A" and first["labels"] and first["why"] and first["one_line"]
    assert first["preview"] is None and first["preview_note"]
    pick = out["pick"]  # one decisive recommendation the next step names
    assert pick["code"] == first["code"] and pick["reason"] and pick["runner_up"]["code"] != pick["code"]
    assert f"--anchor-query {pick['code']}" in out["next"]
    assert len({c["labels"] for c in out["candidates"]}) == 3


def test_cli_suggest_reads_the_outline(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    o = tmp_path / "outline.json"
    o.write_text(json.dumps({
        "topic": "组会文献汇报：扩散模型", "mode": "scientific", "genre": "组会", "chapters": ["论文概览"],
        "pages": [{"scene": "cover", "title": "扩散模型"}, {"scene": "paper_overview", "title": "去噪即生成"},
                  {"scene": "closing"}],
    }, ensure_ascii=False), encoding="utf-8")
    rc = cli_main(["templates", "suggest", "--outline", str(o), "--no-preview", "--cache-dir", str(tmp_path / "c")])
    assert rc == 0
    out = json.loads(capsys.readouterr().out)
    assert out["mode"] == "scientific" and out["topic"].startswith("组会")
    assert out["outline_needs"]["dividers"] == 0
    assert "组会/文献" in out["candidates"][0]["topics"]
    assert f"--outline {o}" in out["next"]


def test_cli_suggest_needs_a_real_topic(tmp_path: Path, capsys: pytest.CaptureFixture[str]) -> None:
    o = tmp_path / "outline.json"
    o.write_text(json.dumps({"topic": "<主题：一句话写清研究/项目对象>", "pages": []}, ensure_ascii=False), encoding="utf-8")
    assert cli_main(["templates", "suggest", "--outline", str(o), "--no-preview"]) == 1
    assert "缺少主题" in capsys.readouterr().err


# ---- assemble: default anchor from the pool ------------------------------------------------------------------------

def _capture(monkeypatch: pytest.MonkeyPatch, name: str) -> dict[str, Any]:
    seen: dict[str, Any] = {}

    def fake(topic: str, **kw: Any) -> Any:
        seen.update(kw, topic=topic)
        raise _Stop()

    monkeypatch.setattr(cli_mod, name, fake)
    return seen


def _assemble(tmp_path: Path, *extra: str) -> None:
    with pytest.raises(_Stop):
        cli_main(["assemble", *extra, "--skip-fonts", "--cache-dir", str(tmp_path / "cache"),
                  "-o", str(tmp_path / "a.pptx"), "--contract", str(tmp_path / "c.json")])


def test_assemble_without_anchor_query_uses_the_pools_class_a_pick(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    scenes = "cover,toc,section_divider,pain_points,closing"
    seen = _capture(monkeypatch, "plan_flagship_deck")
    _assemble(tmp_path, "--topic", "智慧农业无人机植保", "--scenes", scenes)
    pick = ap.auto_anchor(
        "智慧农业无人机植保", "flagship_3d", needs=ap.plan_needs("智慧农业无人机植保", scenes=scenes.split(",")),
    )
    assert pick is not None and pick["cls"] == "A"
    assert seen["anchor_query"] == pick["rel"]

    for extra in (["--anchor-query", "D045"], ["--style", "neon_blue"], ["--variant", "1"]):
        seen = _capture(monkeypatch, "plan_flagship_deck")
        _assemble(tmp_path, "--topic", "智慧农业无人机植保", "--scenes", scenes, *extra)
        assert seen["anchor_query"] == ("D045" if extra[0] == "--anchor-query" else None)

    seen = _capture(monkeypatch, "plan_flagship_deck")
    _assemble(tmp_path, "--topic", "金融风控平台", "--scenes", scenes)
    fin = ap.auto_anchor("金融风控平台", "flagship_3d", needs=ap.plan_needs("金融风控平台", scenes=scenes.split(",")))
    assert seen["anchor_query"] == (fin["rel"] if fin else None)  # the pool's neutral pick, or the planner decides


def test_assemble_maps_a_scientific_code_to_its_rel(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """A named code whose template the local bank lacks (suggest --no-preview downloads nothing) is downloaded
    before planning, so the planner matches it instead of silently scoring another deck."""
    sci = ap.load_anchor_pool("scientific")[0]
    fetched: list[str] = []

    def fake_fetch(self: Any, rel: str, timeout: int = 0, **_kw: Any) -> Path:
        fetched.append(rel)
        return Path(rel)

    monkeypatch.setattr(connectors.HFScientificVault, "fetch_file", fake_fetch)
    seen = _capture(monkeypatch, "plan_scientific_deck")
    _assemble(tmp_path, "--topic", "交通流量预测", "--mode", "scientific", "--scenes", "cover,closing",
              "--anchor-query", sci["code"])
    assert seen["anchor_query"] == sci["rel"]
    assert fetched == [sci["rel"]]


def test_assemble_stops_on_an_unknown_or_undownloadable_scientific_code(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str],
) -> None:
    seen = _capture(monkeypatch, "plan_scientific_deck")
    args = ["assemble", "--topic", "交通流量预测", "--mode", "scientific", "--scenes", "cover,closing", "--skip-fonts",
            "--cache-dir", str(tmp_path / "cache"), "-o", str(tmp_path / "a.pptx"), "--contract", str(tmp_path / "c.json")]
    assert cli_main([*args, "--anchor-query", "S999"]) == 1
    assert "S999" in capsys.readouterr().err and not seen
    # The offline guard refuses the download: the code is named, so no other deck is planned silently.
    sci = ap.load_anchor_pool("scientific")[0]
    assert cli_main([*args, "--anchor-query", sci["code"]]) == 1
    assert "下载失败" in capsys.readouterr().err and not seen


def test_s_code_outside_the_pool_resolves_through_the_manifest_codes() -> None:
    bank = {"decks": [{"rel": "templates/【高级灰】文献汇报.pptx", "name": "【高级灰】文献汇报"}]}
    codes = {"S004": "templates/【高级灰】文献汇报.pptx"}
    assert ap.resolve_anchor_query("s004", "scientific", bank, codes=codes) == "templates/【高级灰】文献汇报.pptx"
    assert ap.resolve_anchor_query("S004", "scientific", bank) == "S004"  # unknown without the manifest


def test_assemble_rotates_the_default_anchor_with_the_usage_log(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from openppt.scene_bank.diversity import record_plan_usage

    monkeypatch.setenv("OPENPPT_USAGE_FILE", str(tmp_path / "usage.json"))
    picks = []
    for _ in range(3):
        got = cli_mod._auto_anchor_pick("智慧农业无人机植保", "flagship_3d", ["cover", "toc", "section_divider", "closing"],
                                        None, None, tmp_path / "cache")
        assert got is not None
        picks.append(got["entry"]["code"])
        record_plan_usage(got["entry"]["name"], [], cache_dir=tmp_path / "cache")
    assert len(set(picks)) == 3


def test_auto_anchor_falls_back_to_the_planner_when_it_cannot_be_used() -> None:
    calls: list[Any] = []

    def planner(topic: str, **kw: Any) -> dict[str, Any]:
        calls.append(kw.get("anchor_query"))
        if kw.get("anchor_query"):
            raise ValueError("No flagship decks matched")
        return {"anchor_deck": {"rel": "", "name": "planner pick"}, "slides": []}

    plan, _recipe = cli_mod._plan_with_measured_dividers(
        planner, lambda plan, cache_dir=None: {}, "t", {"anchor_query": "x/auto.pptx"}, None, auto_anchor=True,
    )
    assert calls == ["x/auto.pptx", None] and plan["anchor_deck"]["name"] == "planner pick"
    with pytest.raises(ValueError):
        cli_mod._plan_with_measured_dividers(planner, lambda plan, cache_dir=None: {}, "t", {"anchor_query": "named"}, None)


def test_anchor_choice_is_reported_only_when_the_pick_was_used() -> None:
    pick = {"anchor_query": "A/x.pptx", "entry": {"code": "D900", "name": "x", "cls": "A", "why": "w"}}
    block = cli_mod._anchor_choice_block(pick, {"anchor_deck": {"rel": "A\\x.pptx"}}, None, "主题", "flagship_3d")
    assert block["auto"] is True and block["code"] == "D900" and "templates suggest" in block["others"]
    assert cli_mod._anchor_choice_block(pick, {"anchor_deck": {"rel": "B/y.pptx"}}, None, "主题", "flagship_3d") is None
    assert cli_mod._anchor_choice_block(None, {"anchor_deck": {"rel": "A/x.pptx"}}, None, "主题", "flagship_3d") is None

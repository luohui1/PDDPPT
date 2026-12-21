"""Outline closed loop: genre skeletons, outline checks, planner arguments, page -> slide map, template fit
(scaffold) checks, spec / contract annotation and the finished-deck check."""
from __future__ import annotations

import copy
import json
from pathlib import Path
from typing import Any, Callable

import pytest
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

from openppt.outline import (
    GENRES,
    STRUCTURAL_SCENES,
    OutlineError,
    annotate_spec_template,
    check_deck_against_outline,
    check_outline,
    check_scaffold,
    embed_outline,
    known_scenes,
    load_outline,
    map_pages_to_slides,
    normalize_items,
    outline_plan_args,
    outline_skeleton,
    summarize_issues,
    text_units,
)

CHAPTERS = ["研究背景与意义", "研究方法", "实验与结果", "结论与展望"]


def _png(path: Path, size: tuple[int, int] = (1200, 800)) -> Path:
    Image.new("RGB", size, (40, 90, 160)).save(path)
    return path


def _good_outline(base: Path) -> dict:
    _png(base / "fig1.png")
    return {
        "topic": "基于对比学习的小样本医学图像分割研究",
        "mode": "scientific",
        "genre": "答辩",
        "chapters": list(CHAPTERS),
        "pages": [
            {"scene": "cover", "title": "基于对比学习的小样本医学图像分割研究", "subtitle": "汇报人：张三"},
            {"scene": "toc"},
            {"scene": "section_divider", "chapter": 1},
            {
                "scene": "pain_points", "chapter": 1, "title": "现有方法在小样本下精度骤降",
                "items": [
                    {"head": "数据稀缺", "body": "标注成本高，公开数据集不足千例"},
                    {"head": "泛化不足", "body": "跨中心数据分布差异大"},
                    "模型容易过拟合",
                ],
            },
            {
                "scene": "market_charts", "chapter": 1, "title": "医学影像数据量五年翻番",
                "data": {
                    "categories": ["2021", "2022", "2023"],
                    "series": [{"name": "规模", "values": [12, 18, 25]}],
                    "unit": "亿元", "source": "艾瑞2024报告",
                },
            },
            {"scene": "section_divider", "chapter": 2},
            {"scene": "method_pipeline", "chapter": 2, "title": "三步完成小样本分割", "items": ["数据增强", "对比预训练", "微调分割"]},
            {
                "scene": "tech_architecture", "chapter": 2, "title": "双分支编码器融合全局与局部特征",
                "items": [{"head": "全局分支", "body": "Transformer 建模长程依赖"}, {"head": "局部分支", "body": "卷积保留边缘细节"}],
                "images": ["fig1.png"],
            },
            {"scene": "section_divider", "chapter": 3},
            {
                "scene": "experimental_results", "chapter": 3, "title": "Dice 系数显著领先基线",
                "items": [{"head": "Dice 提升", "body": "较基线提升 6.2%"}, {"head": "稳定性", "body": "五折交叉验证方差小"}],
                "data": {
                    "categories": ["基线", "本文"], "series": [{"name": "Dice", "values": [0.82, 0.88]}],
                    "unit": "", "source": "本文实验",
                },
            },
            {
                "scene": "comparison_table", "chapter": 3, "title": "本方法三项指标全面领先",
                "table": {
                    "columns": ["方法", "精度", "速度"],
                    "rows": [["本文", "95%", "30fps"], ["基线", "88%", "12fps"]],
                    "source": "本文实验",
                },
            },
            {"scene": "section_divider", "chapter": 4},
            {"scene": "core_advantages", "chapter": 4, "title": "三项创新支撑临床落地", "items": ["少标注", "高精度", "可迁移"]},
            {
                "scene": "timeline_roadmap", "chapter": 4, "title": "两年内完成临床验证",
                "items": [{"head": "2025年3月", "body": "完成多中心验证"}, {"head": "2025年Q3", "body": "开源代码与模型"}],
            },
            {"scene": "closing", "title": "感谢聆听，敬请指正"},
        ],
    }


def _codes(issues: list[dict], level: str | None = None) -> set[str]:
    return {x["code"] for x in issues if level is None or x["level"] == level}


def _page_idx(outline: dict, scene: str) -> int:
    return next(i for i, p in enumerate(outline["pages"]) if p.get("scene") == scene)


# ---- basics ------------------------------------------------------------------------------------------------------

def test_text_units_and_normalize_items() -> None:
    assert text_units("科研成果") == 4
    assert text_units("AB") == 1.0
    assert text_units("a b") == 1.0
    assert text_units("ＡＢ，") == 3
    page = {"items": ["数据稀缺", {"head": "泛化", "body": "差异大"}, {"head": ""}, "", {"title": "旧写法", "text": "正文"}]}
    assert normalize_items(page) == [
        {"head": "数据稀缺", "body": ""},
        {"head": "泛化", "body": "差异大"},
        {"head": "旧写法", "body": "正文"},
    ]
    assert normalize_items({}) == []


def test_known_scenes_cover_content_structural_and_aliases() -> None:
    ks = known_scenes()
    assert STRUCTURAL_SCENES <= ks
    assert {"pain_points", "method_pipeline", "comparison_table", "roadmap", "financial_plan"} <= ks
    for g in GENRES.values():
        for _name, scenes in g["chapters"]:
            assert set(scenes) <= ks


def test_load_outline_sets_base_dir_and_rejects_bad_files(tmp_path: Path) -> None:
    p = tmp_path / "outline.json"
    p.write_text(json.dumps({"topic": "主题", "pages": []}, ensure_ascii=False), encoding="utf-8")
    ol = load_outline(p)
    assert Path(ol["_base_dir"]) == tmp_path.resolve()
    bad = tmp_path / "bad.json"
    bad.write_text("{\"topic\": ", encoding="utf-8")
    with pytest.raises(OutlineError):
        load_outline(bad)
    lst = tmp_path / "list.json"
    lst.write_text("[1, 2]", encoding="utf-8")
    with pytest.raises(OutlineError):
        load_outline(lst)


def test_summarize_issues() -> None:
    issues = [
        {"level": "error", "page": 1, "slide": None, "code": "x", "msg": "", "fix": ""},
        {"level": "warn", "page": 2, "slide": None, "code": "y", "msg": "", "fix": ""},
        {"level": "warn", "page": 3, "slide": None, "code": "z", "msg": "", "fix": ""},
    ]
    s = summarize_issues(issues)
    assert (s["ok"], s["errors"], s["warnings"], len(s["issues"])) == (False, 1, 2, 3)
    assert summarize_issues([])["ok"] is True


# ---- skeletons ---------------------------------------------------------------------------------------------------

def _fill_skeleton(sk: dict) -> dict:
    """Fill every placeholder the way a careful author would."""
    ol = copy.deepcopy(sk)
    ol["topic"] = "基于对比学习的小样本分割研究"
    for i, p in enumerate(ol["pages"], start=1):
        if p["scene"] == "cover":
            p["title"] = ol["topic"]
            p["subtitle"] = "汇报人：张三"
            continue
        if p["scene"] in STRUCTURAL_SCENES:
            continue
        p["title"] = f"第{i}页结论清楚明确"
        if p["scene"] == "timeline_roadmap":
            p["items"] = [{"head": "2025年3月", "body": "完成验证"}, {"head": "2025年Q4", "body": "完成推广"}]
        else:
            p["items"] = [{"head": "要点一", "body": "说明一"}, {"head": "要点二", "body": "说明二"}, "要点三"]
        if "data" in p:
            p["data"] = {
                "categories": ["2022", "2023", "2024"], "series": [{"name": "规模", "values": [1, 2, 3]}],
                "unit": "亿元", "source": "行业报告",
            }
        if "table" in p:
            p["table"] = {"columns": ["方法", "精度"], "rows": [["本文", "95"], ["基线", "88"]], "source": "本文实验"}
    return ol


@pytest.mark.parametrize("genre", list(GENRES))
def test_skeleton_for_each_genre(genre: str) -> None:
    sk = outline_skeleton(genre)
    spec = GENRES[genre]
    assert sk["mode"] == spec["mode"]
    assert sk["genre"] == genre
    assert sk["chapters"] == [c for c, _ in spec["chapters"]]
    assert isinstance(sk["_guide"], list) and sk["_guide"]
    scenes = [p["scene"] for p in sk["pages"]]
    assert scenes[0] == "cover" and scenes[1] == "toc" and scenes[-1] == "closing"
    assert scenes.count("section_divider") == len(spec["chapters"])
    n_content = sum(len(s) for _, s in spec["chapters"])
    assert len(sk["pages"]) == n_content + 3 + len(spec["chapters"])
    for p in sk["pages"]:
        if p["scene"] in STRUCTURAL_SCENES:
            continue
        assert p["title"] == "<一句话结论>" and p["items"] == [] and isinstance(p["chapter"], int)
        if p["scene"] in ("market_charts", "finance_equity"):
            assert p["data"] == {"categories": [], "series": [], "unit": "", "source": ""}
        if p["scene"] == "comparison_table":
            assert p["table"] == {"columns": [], "rows": [], "source": ""}
    # An unfilled skeleton never passes; a filled one has no errors.
    raw = check_outline(sk)
    assert "placeholder_left" in _codes(raw, "error")
    filled = check_outline(_fill_skeleton(sk))
    assert not [x for x in filled if x["level"] == "error"], filled


def test_skeleton_aliases_unknown_genre_and_mode() -> None:
    assert outline_skeleton("毕业答辩")["genre"] == "答辩"
    assert outline_skeleton("国自然")["genre"] == "基金"
    assert outline_skeleton("项目路演")["mode"] == "flagship_3d"
    assert outline_skeleton("路演", mode="scientific")["mode"] == "scientific"
    sk = outline_skeleton("开题", topic="基于XX的YY研究")
    assert sk["topic"] == "基于XX的YY研究" and sk["pages"][0]["title"] == "基于XX的YY研究"
    with pytest.raises(OutlineError) as ei:
        outline_skeleton("年终总结")
    assert "答辩" in str(ei.value) and "路演" in str(ei.value)
    with pytest.raises(OutlineError):
        outline_skeleton("答辩", mode="3d")


def test_skeleton_pages_target_trims_extends_and_drops_dividers() -> None:
    # 答辩: 9 content pages, 4 chapters, 7 structure pages (16 total by default).
    big = outline_skeleton("答辩", pages=20)
    assert len(big["pages"]) == 20
    assert [p["scene"] for p in big["pages"]].count("section_divider") == 4
    small = outline_skeleton("答辩", pages=12)
    assert len(small["pages"]) == 12
    assert [p["scene"] for p in small["pages"]].count("section_divider") == 4
    per_ch = [sum(1 for p in small["pages"] if p.get("chapter") == c and p["scene"] != "section_divider") for c in range(1, 5)]
    assert min(per_ch) >= 1 and sum(per_ch) == 5
    tiny = outline_skeleton("答辩", pages=8)  # 4 content + 7 structure > 8: dividers go
    scenes = [p["scene"] for p in tiny["pages"]]
    assert len(scenes) == 8 and "section_divider" not in scenes
    assert sorted({p["chapter"] for p in tiny["pages"] if "chapter" in p}) == [1, 2, 3, 4]
    floor = outline_skeleton("答辩", pages=3)  # never below one content page per chapter
    assert len(floor["pages"]) == 7 and "section_divider" not in [p["scene"] for p in floor["pages"]]


# ---- check_outline -----------------------------------------------------------------------------------------------

def test_good_outline_has_no_issues(tmp_path: Path) -> None:
    ol = _good_outline(tmp_path)
    assert check_outline(ol, base_dir=tmp_path) == []
    ol["_base_dir"] = str(tmp_path)
    assert check_outline(ol) == []


def _set(page_scene: str, **kv: Any) -> Callable[[dict], None]:
    def f(ol: dict) -> None:
        ol["pages"][_page_idx(ol, page_scene)].update(kv)
    return f


def _drop_key(page_scene: str, key: str) -> Callable[[dict], None]:
    def f(ol: dict) -> None:
        ol["pages"][_page_idx(ol, page_scene)].pop(key, None)
    return f


def _swap(i: int, j: int) -> Callable[[dict], None]:
    def f(ol: dict) -> None:
        ol["pages"][i], ol["pages"][j] = ol["pages"][j], ol["pages"][i]
    return f


def _set_divider(nth: int, chapter: Any) -> Callable[[dict], None]:
    def f(ol: dict) -> None:
        divs = [p for p in ol["pages"] if p["scene"] == "section_divider"]
        divs[nth]["chapter"] = chapter
    return f


def _top(key: str, value: Any) -> Callable[[dict], None]:
    def f(ol: dict) -> None:
        if value is None:
            ol.pop(key, None)
        else:
            ol[key] = value
    return f


ERROR_CASES: list[tuple[str, Callable[[dict], None]]] = [
    ("topic_missing", _top("topic", None)),
    ("mode_invalid", _top("mode", "3d")),
    ("chapters_invalid", _top("chapters", ["研究背景与意义", "", "实验与结果", "结论与展望"])),
    ("placeholder_left", _set("pain_points", title="<一句话结论>")),
    ("placeholder_left", _set("method_pipeline", items=["待填", "对比预训练", "微调分割"])),
    ("placeholder_left", _set("core_advantages", items=[{"head": "少标注", "body": "<一句话说明>"}, "高精度"])),
    ("scene_unknown", _set("pain_points", scene="pain_point")),
    ("cover_position", _swap(0, 1)),
    ("closing_position", _swap(13, 14)),
    ("toc_without_chapters", _top("chapters", ["只有一章"])),
    ("divider_chapter_invalid", _set_divider(1, 9)),
    ("divider_order", _set_divider(1, 3)),
    ("title_missing", _drop_key("pain_points", "title")),
    ("title_missing", _drop_key("cover", "title")),
    ("chapter_invalid", _set("pain_points", chapter=7)),
    ("chapter_misplaced", _set("pain_points", chapter=2)),
    ("page_empty", _set("core_advantages", items=[])),
    ("data_missing", _drop_key("market_charts", "data")),
    ("data_missing", _set("market_charts", data={"categories": [], "series": [], "unit": "", "source": ""})),
    ("data_invalid", _set("market_charts", data={"categories": ["2021", "2022"], "series": [{"name": "规模", "values": ["12亿", 18]}], "source": "x"})),
    ("data_invalid", _set("market_charts", data={"categories": ["2021", "2022", "2023"], "series": [{"name": "规模", "values": [1, 2]}], "source": "x"})),
    ("evidence_missing", _drop_key("experimental_results", "data")),
    ("table_missing", _drop_key("comparison_table", "table")),
    ("table_invalid", _set("comparison_table", table={"columns": ["方法", "精度"], "rows": [["本文", "95%", "多一格"], ["基线", "88%"]], "source": "x"})),
    ("steps_too_few", _set("method_pipeline", items=[], table={"columns": ["步骤", "说明"], "rows": [["1", "增强"], ["2", "训练"]], "source": "x"})),
    ("image_missing", _set("tech_architecture", images=["no_such.png"])),
    ("chapter_empty", _top("chapters", CHAPTERS + ["附录"])),
    ("divider_count", _top("chapters", CHAPTERS + ["附录"])),
]


@pytest.mark.parametrize("code,mutate", ERROR_CASES, ids=[f"{c}-{i}" for i, (c, _) in enumerate(ERROR_CASES)])
def test_each_error_fires(tmp_path: Path, code: str, mutate: Callable[[dict], None]) -> None:
    ol = _good_outline(tmp_path)
    mutate(ol)
    issues = check_outline(ol, base_dir=tmp_path)
    assert code in _codes(issues, "error"), issues
    for x in issues:
        assert set(x) == {"level", "page", "slide", "code", "msg", "fix"}
        assert x["msg"] and x["fix"]


def test_outline_empty_and_scene_hint() -> None:
    assert _codes(check_outline({})) == {"outline_empty"}
    assert _codes(check_outline({"topic": "x", "pages": []})) == {"outline_empty"}
    assert _codes(check_outline([])) == {"outline_empty"}  # type: ignore[arg-type]
    issues = check_outline({"topic": "x", "mode": "scientific", "pages": [{"scene": "cover", "title": "x"}, {"scene": "pain_point"}]})
    hit = next(x for x in issues if x["code"] == "scene_unknown")
    assert "pain_points" in hit["fix"] and hit["page"] == 2


def test_comparison_signs_are_not_placeholders(tmp_path: Path) -> None:
    ol = _good_outline(tmp_path)
    ol["pages"][_page_idx(ol, "core_advantages")]["items"] = [
        {"head": "显著", "body": "p<0.05，效应量>0.5"}, {"head": "稳健", "body": "误差 < 2 且方差 > 0"}, "可迁移"]
    assert check_outline(ol, base_dir=tmp_path) == []


def test_image_unreadable_and_low_res(tmp_path: Path) -> None:
    ol = _good_outline(tmp_path)
    (tmp_path / "broken.png").write_bytes(b"not an image")
    _png(tmp_path / "small.png", (300, 200))
    ol["pages"][_page_idx(ol, "tech_architecture")]["images"] = ["broken.png", "small.png"]
    issues = check_outline(ol, base_dir=tmp_path)
    assert "image_unreadable" in _codes(issues, "error")
    assert "image_low_res" in _codes(issues, "warn")


WARN_CASES: list[tuple[str, Callable[[dict], None]]] = [
    ("title_long", _set("pain_points", title="现有方法在小样本条件下分割精度骤降且跨中心泛化能力明显不足的问题")),
    ("items_too_few", _set("core_advantages", items=["只有一条"])),
    ("items_too_many", _set("core_advantages", items=[f"要点{k}" for k in range(7)])),
    ("item_head_long", _set("core_advantages", items=["这是一个特别特别特别长的小标题啊", "高精度"])),
    ("item_body_long", _set("core_advantages", items=[{"head": "少标注", "body": "很长的说明" * 13}, "高精度"])),
    ("source_missing", _set("market_charts", data={"categories": ["2021", "2022"], "series": [{"name": "规模", "values": [1, 2]}]})),
    ("source_missing", _set("core_advantages", items=["成本降低 30%", "速度提升 2倍"])),
    ("steps_too_few", _set("method_pipeline", items=["数据增强", "微调分割"])),
    ("timeline_no_time", _set("timeline_roadmap", items=["完成验证", {"head": "2026年", "body": "推广"}])),
    ("chapter_missing", _drop_key("pain_points", "chapter")),
    ("chapter_duplicate", _top("chapters", ["研究背景与意义", "研究方法", "研究方法", "结论与展望"])),
    ("chapter_thin", _set("market_charts", chapter=2, scene="process_workflow", items=["a", "b", "c"])),
    ("closing_missing", lambda ol: ol["pages"].pop()),
    ("toc_late", lambda ol: ol["pages"].insert(4, ol["pages"].pop(1))),
    ("pages_few", lambda ol: ol.update(chapters=[], pages=ol["pages"][:1] + ol["pages"][3:5] + ol["pages"][-1:])),
    ("chapters_many", _top("chapters", CHAPTERS + ["五", "六", "七"])),
]


@pytest.mark.parametrize("code,mutate", WARN_CASES, ids=[f"{c}-{i}" for i, (c, _) in enumerate(WARN_CASES)])
def test_each_warning_fires(tmp_path: Path, code: str, mutate: Callable[[dict], None]) -> None:
    ol = _good_outline(tmp_path)
    mutate(ol)
    issues = check_outline(ol, base_dir=tmp_path)
    assert code in _codes(issues, "warn"), issues


def test_scene_repeat_and_pages_many() -> None:
    pages = [{"scene": "cover", "title": "主题"}]
    pages += [{"scene": "pain_points", "title": f"结论{k}", "items": ["a", "b"]} for k in range(3)]
    pages += [{"scene": "closing", "title": "谢谢"}]
    assert "scene_repeat" in _codes(check_outline({"topic": "主题", "pages": pages}), "warn")
    many = [{"scene": "cover", "title": "主题"}]
    many += [{"scene": sc, "title": f"结论{k}", "items": ["a", "b"]} for k in range(20) for sc in ("pain_points", "core_advantages")]
    many += [{"scene": "closing", "title": "谢谢"}]
    assert "pages_many" in _codes(check_outline({"topic": "主题", "pages": many}), "warn")


def test_issues_sorted_by_page_errors_first(tmp_path: Path) -> None:
    ol = _good_outline(tmp_path)
    p = ol["pages"][_page_idx(ol, "core_advantages")]
    p["items"] = [f"成本降低{k}0%" for k in range(7)]  # warns: items_too_many, source_missing
    p["chapter"] = 9  # error
    issues = check_outline(ol, base_dir=tmp_path)
    keys = [(x["page"] or 0, 0 if x["level"] == "error" else 1) for x in issues]
    assert keys == sorted(keys)
    same_page = [x for x in issues if x["page"] == _page_idx(ol, "core_advantages") + 1]
    assert same_page[0]["level"] == "error" and len(same_page) >= 3


# ---- plan args / map ---------------------------------------------------------------------------------------------

def test_outline_plan_args(tmp_path: Path) -> None:
    ol = _good_outline(tmp_path)
    args = outline_plan_args(ol)
    assert set(args) == {"topic", "mode", "scenes", "counts", "photos", "chapters"}
    assert args["scenes"] == [p["scene"] for p in ol["pages"]]
    assert args["topic"] == ol["topic"] and args["mode"] == "scientific" and args["chapters"] == CHAPTERS
    by_scene = dict(zip(args["scenes"], zip(args["counts"], args["photos"])))
    assert by_scene["cover"] == (None, None) and by_scene["toc"] == (None, None) and by_scene["closing"] == (None, None)
    assert by_scene["pain_points"] == (3, 0)
    assert by_scene["market_charts"] == (None, 0)  # data scene: the chart decides, not an item count
    assert by_scene["comparison_table"] == (None, 0)
    assert by_scene["tech_architecture"] == (2, 1)
    assert by_scene["experimental_results"] == (2, 0)
    ol2 = {"topic": "x", "pages": [{"scene": "cover"}, {"scene": "pain_points", "items": ["只有一条"]}]}
    a2 = outline_plan_args(ol2)
    assert a2["mode"] == "flagship_3d" and a2["counts"] == [None, None] and a2["photos"] == [None, 0]
    assert a2["chapters"] is None


def test_map_pages_to_slides_with_gaps() -> None:
    assert map_pages_to_slides(3, None) == {1: 1, 2: 2, 3: 3}
    gaps = [{"requested_index": 2, "scene": "toc", "reason": "x"}, {"requested_index": 4, "scene": "map"}, {"bad": 1}]
    assert map_pages_to_slides(5, gaps) == {1: 1, 2: None, 3: 2, 4: None, 5: 3}


# ---- check_scaffold ----------------------------------------------------------------------------------------------

def _card(sid: str, x: float, text: str = "示例") -> dict:
    return {"slot_id": sid, "text": text, "box_pt": [x, 200.0, 180.0, 30.0], "max_pt": 18.0, "role_hint": "card_title"}


def _scaffold_case(tmp_path: Path) -> tuple[dict, dict, dict, dict]:
    _png(tmp_path / "fig1.png")
    outline = {
        "topic": "基于对比学习的小样本医学图像分割研究",
        "mode": "scientific",
        "chapters": ["研究背景", "研究方法", "实验验证"],
        "pages": [
            {"scene": "cover", "title": "基于对比学习的小样本医学图像分割研究"},
            {"scene": "toc"},
            {"scene": "pain_points", "chapter": 1, "title": "精度骤降", "items": [
                {"head": "数据稀缺", "body": "标注成本高，公开数据集严重不足"}, {"head": "泛化不足", "body": "差异大"}, "过拟合"]},
            {"scene": "tech_architecture", "chapter": 2, "title": "双分支编码器融合全局特征",
             "items": ["全局分支", "局部分支", "融合模块"], "images": ["fig1.png"]},
            {"scene": "experimental_results", "chapter": 3, "title": "结果领先", "items": ["精度高", "速度快"]},
            {"scene": "market_charts", "chapter": 1, "title": "数据翻番",
             "data": {"categories": ["2021", "2022"], "series": [{"name": "规模", "values": [1, 2]}], "source": "报告"}},
            {"scene": "comparison_table", "chapter": 3, "title": "全面领先",
             "table": {"columns": ["方法", "精度", "速度"], "rows": [["A", "1", "2"], ["B", "3", "4"], ["C", "5", "6"], ["D", "7", "8"]], "source": "实验"}},
            {"scene": "china_or_world_map", "chapter": 3, "title": "覆盖全国", "items": ["华东", "华南"]},
            {"scene": "closing", "title": "感谢聆听"},
        ],
        "_base_dir": str(tmp_path),
    }
    contract = {
        "mode": "scientific",
        "slides": [
            {"slide": 1, "slots": []},
            {"slide": 2, "slots": []},
            {"slide": 3, "slots": [_card(f"s03_c{k}", 60.0 + 200.0 * k) for k in range(4)]},
            {"slide": 4, "slots": [_card(f"s04_c{k}", 60.0 + 200.0 * k) for k in range(2)]},
            {"slide": 5, "slots": [], "charts": [
                {"chart_idx": 0, "chart_part": "ppt/charts/chart1.xml", "categories": ["a", "b"],
                 "series": [{"name": "s", "n_points": 2, "sample_values": ["1", "2"]}], "is_decorative": False},
                {"chart_idx": 1, "chart_part": "ppt/charts/chart2.xml", "categories": [], "series": [], "is_decorative": True},
            ]},
            {"slide": 6, "slots": [], "charts": [], "tables": [{"table_idx": 0, "rows": 4, "cols": 3}]},
            {"slide": 7, "slots": [], "tables": [{"table_idx": 0, "rows": 3, "cols": 3}]},
            {"slide": 8, "slots": []},
        ],
        "assembly_policy": {"scene_gaps": [{"requested_index": 8, "scene": "china_or_world_map", "reason": "anchor_has_no_fitting_page"}]},
    }
    spec = {"slides": {
        "1": {"slots": {"s01_t00": "[封面主标题 40pt | 1行<=10字] 示例标题", "s01_t01": "[封面团队/元信息 14pt | 1行<=8字] 汇报人"}},
        "2": {"slots": {}, "drop_entries": {"keep": ["s02_t01", "s02_t02"], "drop": [], "extra": ["实验验证"], "numbers": {}}},
        "3": {"slots": {
            "s03_t00": "[页眉主标题 48pt | 1行<=4字] 科研成果",
            "s03_t01": "[页眉主标题 18pt | 1行<=6字] 输入正文",
            **{f"s03_b{k}": "[正文内容 14pt | 2行<=10字] 您的文本" for k in range(4)},
        }},
        "4": {"slots": {"s04_t00": "[页眉主标题 32pt | 1行<=6字] 技术路线"}},
        "5": {"slots": {}, "pics": {"0": {"src": "<FILL_IMAGE_PATH_S05_PIC0>"}, "1": {"src": "<FILL_IMAGE_PATH_S05_PIC1>"}}},
        "6": {"slots": {}},
        "7": {"slots": {}},
        "8": {"slots": {}},
    }}
    page_map = map_pages_to_slides(len(outline["pages"]), contract["assembly_policy"]["scene_gaps"])
    return outline, contract, spec, page_map


def test_check_scaffold_flags_template_misfits(tmp_path: Path) -> None:
    outline, contract, spec, page_map = _scaffold_case(tmp_path)
    issues = check_scaffold(outline, contract, spec, page_map)
    got = {(x["code"], x["page"], x["slide"], x["level"]) for x in issues}
    expected = {
        ("title_over_cap", 1, 1, "warn"),
        ("toc_needs_clone", 2, 2, "warn"),
        ("slots_extra", 3, 3, "warn"),
        ("body_over_cap", 3, 3, "warn"),
        ("slots_short", 4, 4, "warn"),
        ("photo_slots_short", 4, 4, "warn"),
        ("title_over_cap", 4, 4, "warn"),
        ("chart_without_data", 5, 5, "error"),
        ("photo_slots_extra", 5, 5, "warn"),
        ("data_without_chart", 6, 6, "warn"),
        ("table_without_content", 6, 6, "warn"),
        ("table_shape", 7, 7, "warn"),
        ("page_dropped", 8, None, "error"),
    }
    assert got == expected, sorted(got ^ expected)
    extra = next(x for x in issues if x["code"] == "slots_extra")
    assert "1" in extra["fix"] and "hide_slots" in extra["fix"]
    pics = next(x for x in issues if x["code"] == "photo_slots_extra")
    assert "hide_pics" in pics["fix"]
    clone = next(x for x in issues if x["code"] == "toc_needs_clone")
    assert "2 项" in clone["msg"] and "3 章" in clone["msg"] and "toc_clone_skipped" in clone["fix"]
    chart = next(x for x in issues if x["code"] == "chart_without_data")
    assert "hide_charts" in chart["fix"] and "hide_slots" not in chart["fix"]
    tbl = next(x for x in issues if x["code"] == "table_without_content")
    assert "hide_tables" in tbl["fix"]
    over = next(x for x in issues if x["code"] == "title_over_cap" and x["page"] == 4)
    assert "不用重新 assemble" in over["fix"] and "改完重新 assemble" not in over["fix"]
    dropped = next(x for x in issues if x["code"] == "page_dropped")
    assert "china_or_world_map" in dropped["msg"] and "--anchor-query" in dropped["fix"]


def test_check_scaffold_quiet_when_template_fits(tmp_path: Path) -> None:
    outline, contract, spec, _pm = _scaffold_case(tmp_path)
    p3 = outline["pages"][2]
    p3["items"] = p3["items"] + ["第四条"]
    p3["items"][0] = {"head": "数据稀缺", "body": "标注成本高"}
    outline["pages"] = outline["pages"][:3] + outline["pages"][-1:]
    page_map = map_pages_to_slides(4, None)
    contract["slides"] = contract["slides"][:3] + [{"slide": 4, "slots": []}]
    spec["slides"]["2"].pop("drop_entries")
    spec["slides"]["1"]["slots"]["s01_t00"] = "[封面主标题 40pt | 2行<=20字] 示例标题"
    spec["slides"]["4"] = {"slots": {}}
    assert check_scaffold(outline, contract, spec, page_map) == []


def test_check_scaffold_warns_on_shifted_page_map_and_accepts_json_keys() -> None:
    outline = {"topic": "x", "pages": [
        {"scene": "cover", "title": "x"},
        {"scene": "core_advantages", "title": "优势", "items": ["a", "b"]},
        {"scene": "pain_points", "title": "痛点", "items": ["a", "b"]},
    ]}
    contract = {"slides": [{"slide": k, "slots": []} for k in (1, 2, 3)], "slide_scenes": [
        {"slide": 1, "target_scene": "cover"},
        {"slide": 2, "target_scene": "tech_architecture"},  # the planner's canonical name for core_advantages
        {"slide": 3, "target_scene": "closing"},
    ]}
    spec = {"slides": {str(k): {"slots": {}} for k in (1, 2, 3)}}
    page_map = {"1": 1, "2": 2, "3": 3}  # as read back from contract.json
    issues = check_scaffold(outline, contract, spec, page_map)
    assert [(x["code"], x["page"], x["slide"]) for x in issues] == [("page_map_mismatch", 3, 3)]


# ---- annotate / embed --------------------------------------------------------------------------------------------

def test_annotate_and_embed_round_trip(tmp_path: Path) -> None:
    ol = _good_outline(tmp_path)
    ol["_base_dir"] = str(tmp_path)
    n = len(ol["pages"])
    gaps = [{"requested_index": 5, "scene": "market_charts"}]
    pm = map_pages_to_slides(n, gaps)
    spec = {"slides": {str(k): {"slots": {}} for k in range(1, n)}}
    annotate_spec_template(spec, ol, pm)
    s4 = spec["slides"]["4"]["_outline"]
    assert s4["page"] == 4 and s4["scene"] == "pain_points" and s4["title"] == ol["pages"][3]["title"]
    assert s4["chapter"] == 1 and s4["chapter_name"] == CHAPTERS[0]
    assert s4["items"][2] == {"head": "模型容易过拟合", "body": ""}
    assert s4["data"] is None and s4["table"] is None and "hide_slots" in s4["fill_rule"]
    # page 5 (market_charts) is a gap: slide 5 now holds page 6, the chapter-2 divider
    assert spec["slides"]["5"]["_outline"]["page"] == 6
    assert spec["slides"]["5"]["_outline"]["chapter_name"] == "研究方法"
    tech = spec["slides"]["7"]["_outline"]
    assert tech["scene"] == "tech_architecture"
    assert tech["images"] == [str((tmp_path / "fig1.png").resolve())] and Path(tech["images"][0]).is_file()
    assert spec["slides"]["2"]["_outline"]["chapters"] == CHAPTERS
    assert spec["slides"]["9"]["_outline"]["data"]["source"] == "本文实验"
    json.dumps(spec, ensure_ascii=False)

    contract: dict = {"mode": "scientific", "slides": []}
    embed_outline(contract, ol, pm, tmp_path / "outline.json")
    blob = json.dumps(contract, ensure_ascii=False)
    assert "_base_dir" not in blob
    block = json.loads(blob)["outline"]
    assert block["path"] == str((tmp_path / "outline.json").resolve())
    assert block["topic"] == ol["topic"] and block["mode"] == "scientific" and block["chapters"] == CHAPTERS
    assert block["page_map"]["5"] is None and block["page_map"]["6"] == 5 and block["page_map"][str(n)] == n - 1
    assert len(block["pages"]) == n
    assert block["pages"][7]["images"] == [str((tmp_path / "fig1.png").resolve())]
    assert ol["pages"][7]["images"] == ["fig1.png"]  # the caller's outline is untouched


# ---- check_deck_against_outline ----------------------------------------------------------------------------------

def _tb(slide: Any, text: str, top: float) -> None:
    slide.shapes.add_textbox(Inches(0.5), Inches(top), Inches(8), Inches(0.6)).text_frame.text = text


def _chart(slide: Any, values: list[float]) -> None:
    cd = CategoryChartData()
    cd.categories = [str(2021 + k) for k in range(len(values))]
    cd.add_series("规模", values)
    slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(2), Inches(6), Inches(4), cd)


def _deck_case(tmp_path: Path) -> tuple[Path, dict, dict, dict]:
    img1 = _png(tmp_path / "fig1.png")
    img2 = _png(tmp_path / "fig2.png")
    chapters = ["研究背景", "研究方法", "实验结果"]
    pages = [
        {"scene": "cover", "title": "基于对比学习的研究"},
        {"scene": "toc"},
        {"scene": "pain_points", "chapter": 1, "title": "现有方法在小样本下精度骤降",
         "items": [{"head": "数据稀缺", "body": "标注成本高"}, {"head": "泛化不足", "body": "差异大"}], "images": [str(img1)]},
        {"scene": "market_charts", "chapter": 1, "title": "数据规模五年翻番",
         "data": {"categories": ["2021", "2022", "2023"], "series": [{"name": "规模", "values": [12, 18, 25]}], "source": "报告"}},
        {"scene": "experimental_results", "chapter": 3, "title": "本方法精度提升显著", "items": ["精度高", "速度快"]},
        {"scene": "tech_architecture", "chapter": 2, "title": "双分支编码器融合全局特征",
         "items": ["全局分支", "局部分支"], "images": [str(img2)]},
        {"scene": "market_charts", "chapter": 3, "title": "成本三年下降一半",
         "data": {"categories": ["2021", "2022", "2023"], "series": [{"name": "成本", "values": [30, 40, 50]}], "source": "报告"}},
        {"scene": "closing", "title": "感谢聆听"},
    ]
    prs = Presentation()
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    _tb(s1, "基于对比学习的研究", 1)
    s2 = prs.slides.add_slide(blank)
    _tb(s2, "目录", 0.5)
    tbl = s2.shapes.add_table(2, 2, Inches(1), Inches(1.5), Inches(6), Inches(1)).table
    tbl.cell(0, 0).text = "01"
    tbl.cell(0, 1).text = "研究背景"
    grp = s2.shapes.add_group_shape()
    grp.shapes.add_textbox(Inches(1), Inches(3), Inches(6), Inches(0.6)).text_frame.text = "02 研究方法"
    s3 = prs.slides.add_slide(blank)
    _tb(s3, "现有方法在小样本下精度骤降", 0.3)
    _tb(s3, "数据稀缺", 2)
    _tb(s3, "泛化不足", 3)
    s4 = prs.slides.add_slide(blank)
    _tb(s4, "规模翻番", 0.3)  # a shortened title still counts
    _chart(s4, [12, 18, 25])
    s5 = prs.slides.add_slide(blank)
    _tb(s5, "本方法精度提升显著", 0.3)
    _tb(s5, "精度高", 1)
    _tb(s5, "速度快", 1.5)
    _chart(s5, [4.3, 4.0, 3.5])  # still the template's sample numbers
    s6 = prs.slides.add_slide(blank)
    _tb(s6, "单击此处输入标题", 0.3)
    s7 = prs.slides.add_slide(blank)
    _tb(s7, "成本三年下降一半", 0.3)
    _chart(s7, [1, 2, 3])
    s8 = prs.slides.add_slide(blank)
    _tb(s8, "感谢聆听", 2)
    out = tmp_path / "deck.pptx"
    prs.save(str(out))

    outline = {"topic": "基于对比学习的研究", "mode": "scientific", "chapters": chapters, "pages": pages}
    contract: dict = {"mode": "scientific", "slides": [
        {"slide": 5, "charts": [{"chart_idx": 0, "chart_part": "ppt/charts/chart_x.xml",
                                 "series": [{"name": "规模", "n_points": 3, "sample_values": ["4.3", "4", "3.5"]}],
                                 "is_decorative": False}]},
    ]}
    embed_outline(contract, outline, map_pages_to_slides(len(pages), None), tmp_path / "outline.json")
    spec = {"slides": {
        "3": {"slots": {}, "pics": {"0": {"src": str(img1)}}},
        "6": {"slots": {}, "pics": {"0": {"src": "<FILL_IMAGE_PATH_S06_PIC0>"}}},
    }}
    return out, outline, contract, spec


def test_check_deck_against_outline(tmp_path: Path) -> None:
    deck, _outline, contract, spec = _deck_case(tmp_path)
    issues = check_deck_against_outline(deck, contract["outline"], spec=spec, contract=contract)
    got = {(x["code"], x["page"], x["slide"], x["level"]) for x in issues}
    expected = {
        ("toc_chapter_missing", 2, 2, "error"),
        ("chart_template_data", 5, 5, "error"),
        ("title_not_used", 6, 6, "error"),
        ("items_not_used", 6, 6, "error"),  # none of the two points is on the slide
        ("image_not_used", 6, 6, "warn"),
        ("chart_data_mismatch", 7, 7, "error"),
    }
    assert got == expected, sorted(got ^ expected)
    stale = next(x for x in issues if x["code"] == "chart_template_data")
    assert "hide_charts" in stale["fix"] and "hide_slots" not in stale["fix"]
    toc = next(x for x in issues if x["code"] == "toc_chapter_missing")
    assert "实验结果" in toc["msg"] and "研究背景" not in toc["msg"] and "研究方法" not in toc["msg"]
    title = next(x for x in issues if x["code"] == "title_not_used")
    assert "双分支编码器融合全局特征" in title["msg"]
    # Without a contract the template sample is unknown, but slide 5's numbers still do not come from the outline;
    # without a spec the image check is skipped.
    bare = check_deck_against_outline(deck, contract["outline"])
    assert _codes(bare) == {
        "toc_chapter_missing", "title_not_used", "items_not_used", "chart_data_mismatch", "chart_without_outline_data",
    }
    assert check_deck_against_outline(deck, {}) == []


def test_check_deck_with_bare_outline_and_divider(tmp_path: Path) -> None:
    prs = Presentation()
    blank = prs.slide_layouts[6]
    for text in ("主题", "第一章 研究背景", "数据稀缺导致精度下降", "02"):
        _tb(prs.slides.add_slide(blank), text, 1)
    deck = tmp_path / "d.pptx"
    prs.save(str(deck))
    bare = {
        "topic": "主题", "chapters": ["研究背景", "研究方法"],
        "pages": [
            {"scene": "cover", "title": "主题"},
            {"scene": "section_divider", "chapter": 1},
            {"scene": "pain_points", "chapter": 1, "title": "数据稀缺导致精度下降", "items": ["数据稀缺", "精度下降"]},
            {"scene": "section_divider", "chapter": 2},
            {"scene": "pain_points", "chapter": 2, "title": "这一页不在幻灯片里"},  # slide 5 does not exist
        ],
    }
    issues = check_deck_against_outline(deck, bare)
    assert [(x["code"], x["page"], x["slide"], x["level"]) for x in issues] == [
        ("divider_chapter_missing", 4, 4, "error"),
        ("divider_number_style", 4, 4, "warn"),  # "第一章" on one divider, "02" on the other
        ("page_dropped", 5, None, "error"),  # an outline page the deck does not have is an error, not skipped
    ]


def test_check_deck_data_without_chart_falls_back_to_slide_text(tmp_path: Path) -> None:
    prs = Presentation()
    blank = prs.slide_layouts[6]
    _tb(prs.slides.add_slide(blank), "数据翻番 2021年12亿 2022年18亿", 1)
    _tb(prs.slides.add_slide(blank), "数据翻番", 1)
    deck = tmp_path / "d.pptx"
    prs.save(str(deck))
    data = {"categories": ["2021", "2022"], "series": [{"name": "规模", "values": [12, 18]}], "source": "报告"}
    bare = {"topic": "x", "pages": [
        {"scene": "market_charts", "title": "数据翻番", "data": data},
        {"scene": "market_charts", "title": "数据翻番", "data": data},
    ]}
    issues = check_deck_against_outline(deck, bare)
    # Numbers written on the page are fine; numbers nowhere on the page drop the outline's data: an error.
    assert [(x["code"], x["level"], x["slide"]) for x in issues] == [("chart_data_mismatch", "error", 2)]
    assert "swap-slide" in issues[0]["fix"]


# ---- review fixes: outline rules ---------------------------------------------------------------------------------

def test_comparison_text_with_angle_brackets_is_not_a_placeholder(tmp_path: Path) -> None:
    ol = _good_outline(tmp_path)
    ol["pages"][_page_idx(ol, "core_advantages")]["items"] = [
        {"head": "推理更快", "body": "推理延迟<传统方案一半，吞吐>2倍"},
        {"head": "收敛可控", "body": "误差<ε时停止，迭代>100次"},
        {"head": "复杂度低", "body": "复杂度<O(n²)，精度>SOTA"},
    ]
    assert _codes(check_outline(ol, base_dir=tmp_path)) <= {"source_missing"}  # "2倍" is a number without source
    # Real placeholders are still caught, also inside a sentence after punctuation.
    ol["pages"][0]["subtitle"] = "汇报人：<姓名>"
    hit = [x for x in check_outline(ol, base_dir=tmp_path) if x["code"] == "placeholder_left"]
    assert hit and "subtitle" in hit[0]["msg"]


def test_chapters_without_page_tags_is_one_clear_error() -> None:
    pages = [{"scene": "cover", "title": "主题"}, {"scene": "toc"}]
    pages += [{"scene": sc, "title": f"结论{k}", "items": ["a", "b"]}
              for k, sc in enumerate(["pain_points", "core_advantages", "tech_architecture", "pain_points"])]
    pages += [{"scene": "closing", "title": "谢谢"}]
    issues = check_outline({"topic": "主题", "chapters": ["背景", "方法"], "pages": pages})
    errs = [x for x in issues if x["level"] == "error"]
    assert [x["code"] for x in errs] == ["chapter_untagged"], errs
    assert "chapter" in errs[0]["fix"]
    # Some pages tagged: the empty-chapter error says how many pages still lack a chapter.
    pages[2]["chapter"] = 1
    issues = check_outline({"topic": "主题", "chapters": ["背景", "方法"], "pages": pages})
    empty = next(x for x in issues if x["code"] == "chapter_empty")
    assert "第2章" in empty["msg"] and "3 页内容页没写 chapter" in empty["msg"]


# ---- review fixes: finished-deck check ---------------------------------------------------------------------------

def _box(slide: Any, text: str | list[str], x: float, y: float, w: float = 3.0, h: float = 0.6, pt: int | None = None) -> None:
    from pptx.util import Pt

    tf = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
    lines = [text] if isinstance(text, str) else text
    for k, line in enumerate(lines):
        para = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
        run = para.add_run()
        run.text = line
        if pt:
            run.font.size = Pt(pt)


def _save(prs: Any, path: Path) -> Path:
    prs.save(str(path))
    return path


def test_split_character_titles_and_vertical_dividers_are_found(tmp_path: Path) -> None:
    prs = Presentation()
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)  # title merged-cluster fill: one character per box
    for k, ch in enumerate("精度骤降"):
        _box(s1, ch, 1.0 + 0.7 * k, 0.3, w=0.6)
    _box(s1, "数据稀缺", 1, 3)
    _box(s1, "泛化不足", 5, 3)
    s2 = prs.slides.add_slide(blank)  # the same boxes written right-to-left in the shape tree
    for k, ch in reversed(list(enumerate("精度骤降"))):
        _box(s2, ch, 1.0 + 0.7 * k, 0.3, w=0.6)
    _box(s2, "数据稀缺 泛化不足", 1, 3)
    s3 = prs.slides.add_slide(blank)  # vertical divider title, one character per paragraph
    _box(s3, list("研究方法"), 1, 1, w=0.8, h=4)
    s4 = prs.slides.add_slide(blank)  # vertical divider title, one character per box
    for k, ch in enumerate("实验结果"):
        _box(s4, ch, 1, 1 + 0.8 * k, w=0.6)
    deck = _save(prs, tmp_path / "split.pptx")
    outline = {"topic": "x", "chapters": ["研究方法", "实验结果"], "pages": [
        {"scene": "pain_points", "title": "精度骤降", "items": ["数据稀缺", "泛化不足"]},
        {"scene": "pain_points", "title": "精度骤降", "items": ["数据稀缺", "泛化不足"]},
        {"scene": "section_divider", "chapter": 1},
        {"scene": "section_divider", "chapter": 2},
    ]}
    assert check_deck_against_outline(deck, outline) == []


def test_title_must_sit_in_a_heading_position(tmp_path: Path) -> None:
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _box(s, "核心技术", 0.5, 0.3, w=6)  # the AI's own heading
    _box(s, "全局分支：编码器提取全局特征", 0.5, 3, w=8)
    _box(s, "局部分支：融合细节纹理", 0.5, 4, w=8)
    deck = _save(prs, tmp_path / "t.pptx")
    outline = {"topic": "x", "pages": [{"scene": "tech_architecture", "title": "双分支编码器融合全局特征",
                                        "items": ["全局分支", "局部分支"]}]}
    assert [x["code"] for x in check_deck_against_outline(deck, outline)] == ["title_not_used"]
    # The full title written anywhere on the page still counts.
    outline["pages"][0]["title"] = "融合细节纹理"
    assert check_deck_against_outline(deck, outline) == []


def test_short_heading_slot_accepts_a_heading_taken_from_the_title(tmp_path: Path) -> None:
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _box(s, "毫秒检测", 0.5, 0.3, w=3, pt=48)
    _box(s, "边缘端推理", 0.5, 3)
    _box(s, "云端汇聚", 4, 3)
    deck = _save(prs, tmp_path / "cap.pptx")
    title = "三层架构实现毫秒级检测"
    outline = {"topic": "x", "pages": [{"scene": "tech_architecture", "title": title, "items": ["边缘端推理", "云端汇聚"]}]}
    small = {"slides": [{"slide": 1, "slots": [{"slot_id": "s01_t00", "role_hint": "slide_title",
                                               "box_pt": [36, 20, 220, 60], "max_pt": 48, "budget_u": [3, 4]}]}]}
    assert check_deck_against_outline(deck, outline, contract=small) == []
    # A heading slot that fits the whole title keeps the check strict.
    large = {"slides": [{"slide": 1, "slots": [{"slot_id": "s01_t00", "role_hint": "slide_title",
                                               "box_pt": [36, 20, 900, 40], "max_pt": 28, "budget_u": [10, 16]}]}]}
    assert [x["code"] for x in check_deck_against_outline(deck, outline, contract=large)] == ["title_not_used"]
    # An unrelated short heading does not pass even in a small slot.
    prs2 = Presentation()
    s2 = prs2.slides.add_slide(prs2.slide_layouts[6])
    _box(s2, "核心壁垒", 0.5, 0.3, w=3, pt=48)
    _box(s2, "边缘端推理 云端汇聚", 0.5, 3, w=6)
    deck2 = _save(prs2, tmp_path / "cap2.pptx")
    assert [x["code"] for x in check_deck_against_outline(deck2, outline, contract=small)] == ["title_not_used"]


def _chart_at(slide: Any, values: list[float], x: float, y: float, w: float, h: float, kind: Any = None) -> None:
    from pptx.util import Pt

    cd = CategoryChartData()
    cd.categories = [str(2021 + k) for k in range(len(values))]
    cd.add_series("规模", values)
    slide.shapes.add_chart(kind or XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(x), Pt(y), Pt(w), Pt(h), cd)


def test_chart_rules_decorative_hidden_extra_and_unsourced(tmp_path: Path) -> None:
    data = {"categories": ["2021", "2022", "2023"], "series": [{"name": "规模", "values": [12, 18, 25]}], "source": "报告"}
    prs = Presentation()
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)  # numbers in the text, only a small decorative ring
    _box(s1, "规模三年翻番", 0.5, 0.3)
    _box(s1, "2021年12亿，2022年18亿，2023年25亿", 0.5, 3, w=8)
    _chart_at(s1, [60, 40], 500, 300, 60, 50, XL_CHART_TYPE.DOUGHNUT)
    s2 = prs.slides.add_slide(blank)  # template chart hidden, numbers only in the text
    _box(s2, "规模三年翻番", 0.5, 0.3)
    _box(s2, "2021年12亿，2022年18亿，2023年25亿", 0.5, 3, w=8)
    s3 = prs.slides.add_slide(blank)  # outline data in chart 1, template sample left in chart 2
    _box(s3, "规模三年翻番", 0.5, 0.3)
    _chart_at(s3, [12, 18, 25], 40, 120, 300, 250)
    _chart_at(s3, [4.3, 2.5, 3.5], 380, 120, 300, 250)
    s4 = prs.slides.add_slide(blank)  # no outline data, invented chart numbers
    _box(s4, "两项指标领先", 0.5, 0.3)
    _box(s4, "精度高 速度快", 0.5, 1.5)
    _chart_at(s4, [7, 3, 9], 40, 150, 400, 250)
    s5 = prs.slides.add_slide(blank)  # no outline data, chart numbers taken from the items
    _box(s5, "两项指标领先", 0.5, 0.3)
    _box(s5, "精度95% 速度30fps", 0.5, 1.5)
    _chart_at(s5, [95, 30], 40, 150, 400, 250)
    deck = _save(prs, tmp_path / "charts.pptx")
    pages = [
        {"scene": "market_charts", "title": "规模三年翻番", "data": data},
        {"scene": "market_charts", "title": "规模三年翻番", "data": data},
        {"scene": "market_charts", "title": "规模三年翻番", "data": data},
        {"scene": "experimental_results", "title": "两项指标领先", "items": ["精度高", "速度快"]},
        {"scene": "experimental_results", "title": "两项指标领先", "items": ["精度95%", "速度30fps"]},
    ]
    contract = {"slides": [
        {"slide": 2, "charts": [{"chart_idx": 0, "chart_part": "ppt/charts/chart99.xml", "is_decorative": False,
                                 "series": [{"name": "s", "sample_values": ["1", "2", "3"]}]}]},
        {"slide": 3, "charts": [{"chart_idx": 1, "chart_part": "ppt/charts/chart98.xml", "is_decorative": False,
                                 "series": [{"name": "s", "sample_values": ["4.3", "2.5", "3.5"]}]}]},
    ]}
    issues = check_deck_against_outline(deck, {"topic": "x", "pages": pages}, contract=contract)
    got = [(x["code"], x["slide"]) for x in issues]
    assert got == [("chart_hidden", 2), ("chart_template_data", 3), ("chart_without_outline_data", 4)], issues
    assert "hide_charts" in next(x for x in issues if x["slide"] == 3)["fix"]


def test_scaffold_warns_about_extra_charts() -> None:
    outline = {"topic": "x", "pages": [{"scene": "market_charts", "title": "规模翻番", "data": {
        "categories": ["a", "b"], "series": [{"name": "s", "values": [1, 2]}], "source": "x"}}]}
    chart = {"categories": ["a"], "series": [], "is_decorative": False}
    contract = {"slides": [{"slide": 1, "slots": [], "charts": [dict(chart, chart_idx=0), dict(chart, chart_idx=1)]}]}
    issues = check_scaffold(outline, contract, {"slides": {"1": {"slots": {}}}}, {1: 1})
    assert [(x["code"], x["level"]) for x in issues] == [("charts_extra", "warn")]
    assert "hide_charts" in issues[0]["fix"] and "1" in issues[0]["fix"]


def test_table_content_must_come_from_the_outline(tmp_path: Path) -> None:
    prs = Presentation()
    for rows in ([["方法", "精度", "速度"], ["本文", "95%", "30fps"], ["基线", "88%", "12fps"]],
                 [["产品", "价格", "服务"], ["A", "100", "好"], ["B", "200", "差"]]):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        _box(s, "本方法三项指标全面领先", 0.5, 0.3, w=8)
        tbl = s.shapes.add_table(3, 3, Inches(1), Inches(2), Inches(6), Inches(2)).table
        for r, row in enumerate(rows):
            for c, val in enumerate(row):
                tbl.cell(r, c).text = val
    deck = _save(prs, tmp_path / "tbl.pptx")
    table = {"columns": ["方法", "精度", "速度"], "rows": [["本文", "95%", "30fps"], ["基线", "88%", "12fps"]], "source": "x"}
    pages = [{"scene": "comparison_table", "title": "本方法三项指标全面领先", "table": table}] * 2
    issues = check_deck_against_outline(deck, {"topic": "x", "pages": pages})
    assert [(x["code"], x["slide"], x["level"]) for x in issues] == [("table_data_mismatch", 2, "error")]
    assert "columns" in issues[0]["fix"]


def test_divider_numbers_must_be_consistent(tmp_path: Path) -> None:
    prs = Presentation()
    blank = prs.slide_layouts[6]
    for texts in ((["01", "研究背景"]), (["研究方法"]), (["05", "实验结果"]), (["第四章", "结论展望"])):
        s = prs.slides.add_slide(blank)
        for k, t in enumerate(texts):
            _box(s, t, 1, 1.5 + k * 1.2)
        _box(s, "7", 9, 7)  # a page number in the footer band is not a chapter mark
    deck = _save(prs, tmp_path / "div.pptx")
    outline = {"topic": "x", "chapters": ["研究背景", "研究方法", "实验结果", "结论展望"],
               "pages": [{"scene": "section_divider", "chapter": k} for k in (1, 2, 3, 4)]}
    issues = check_deck_against_outline(deck, outline)
    got = [(x["code"], x["slide"], x["level"]) for x in issues]
    assert got == [
        ("divider_number_missing", 2, "error"),
        ("divider_number_wrong", 3, "error"),
        ("divider_number_style", 4, "warn"),
    ], issues
    assert "「01」" in issues[0]["msg"] and "swap-slide" in issues[0]["fix"]
    # Chapter names that start with a numeral are not marks; dividers without any mark are consistent.
    prs2 = Presentation()
    for name in ("三维重建", "十大挑战"):
        _box(prs2.slides.add_slide(prs2.slide_layouts[6]), name, 1, 2)
    deck2 = _save(prs2, tmp_path / "div2.pptx")
    outline2 = {"topic": "x", "chapters": ["三维重建", "十大挑战"],
                "pages": [{"scene": "section_divider", "chapter": 1}, {"scene": "section_divider", "chapter": 2}]}
    assert check_deck_against_outline(deck2, outline2) == []


def test_scaffold_flags_dividers_without_a_number_slot() -> None:
    outline = {"topic": "x", "chapters": ["背景", "方法", "结果"],
               "pages": [{"scene": "section_divider", "chapter": k} for k in (1, 2, 3)]}
    contract = {"slides": [
        {"slide": 1, "slots": [{"slot_id": "s01_t00", "text": "01", "role_hint": "section_num"},
                               {"slot_id": "s01_t01", "text": "项目背景", "role_hint": "slide_title"}]},
        {"slide": 2, "slots": [{"slot_id": "s02_t00", "text": "PART 02", "role_hint": "card_title"},
                               {"slot_id": "s02_t01", "text": "技术方案", "role_hint": "slide_title"}]},
        {"slide": 3, "slots": [{"slot_id": "s03_t00", "text": "市场分析", "role_hint": "slide_title"}]},
    ]}
    spec = {"slides": {str(k): {"slots": {}} for k in (1, 2, 3)}}
    issues = check_scaffold(outline, contract, spec, {1: 1, 2: 2, 3: 3})
    assert [(x["code"], x["slide"]) for x in issues] == [("divider_style_mismatch", 3)]
    assert "swap-slide --slide 3" in issues[0]["fix"]


def test_cover_closing_and_dropped_pages(tmp_path: Path) -> None:
    prs = Presentation()
    blank = prs.slide_layouts[6]
    _box(prs.slides.add_slide(blank), "某某大学2023届毕业答辩模板", 1, 2, w=8)
    _box(prs.slides.add_slide(blank), "Thank you", 1, 2)
    deck = _save(prs, tmp_path / "cc.pptx")
    outline = {"topic": "低空物流", "page_map": {"1": 1, "2": None, "3": 2}, "pages": [
        {"scene": "cover", "title": "低空物流智能调度系统", "subtitle": "汇报人：张三"},
        {"scene": "toc"},
        {"scene": "closing", "title": "感谢聆听，敬请指正"},
    ], "chapters": ["a", "b"]}
    got = [(x["code"], x["page"], x["slide"], x["level"]) for x in check_deck_against_outline(deck, outline)]
    assert got == [
        ("title_not_used", 1, 1, "error"),
        ("subtitle_not_used", 1, 1, "warn"),
        ("page_dropped", 2, None, "error"),
        ("closing_title_not_used", 3, 2, "warn"),
    ]


def test_images_in_any_pics_form_and_images_outside_the_outline(tmp_path: Path) -> None:
    img = _png(tmp_path / "fig1.png")
    other = _png(tmp_path / "ai.png")
    prs = Presentation()
    _box(prs.slides.add_slide(prs.slide_layouts[6]), "双分支编码器", 0.5, 0.3)
    deck = _save(prs, tmp_path / "img.pptx")
    outline = {"topic": "x", "pages": [{"scene": "tech_architecture", "title": "双分支编码器", "images": [str(img)]}]}
    for pics_key, value in (("pics", str(img)), ("pictures", {"src": str(img)}), ("pics", {"src": str(img)})):
        spec = {"slides": {"1": {pics_key: {"0": value}}}}
        assert check_deck_against_outline(deck, outline, spec=spec) == [], pics_key
    spec = {"slides": {"1": {"pics": {"0": {"src": str(img)}, "1": str(other), "2": {"src": "<FILL_IMAGE_PATH_S01_PIC2>"}},
                             "hide_pics": []}}}
    issues = check_deck_against_outline(deck, outline, spec=spec)
    assert [(x["code"], x["level"]) for x in issues] == [("image_not_in_outline", "warn")]
    assert "ai.png" in issues[0]["msg"] and "hide_pics" in issues[0]["fix"]
    spec["slides"]["1"]["hide_pics"] = [1]
    assert check_deck_against_outline(deck, outline, spec=spec) == []

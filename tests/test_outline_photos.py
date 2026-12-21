"""Planner photo-slot fit: fillable photo slots per page (same rules as the spec template's ``pics``), the page index
that remembers them, the ranking nudge and its use by both planners."""
from __future__ import annotations

import inspect
import json
import random
from pathlib import Path
from typing import Any

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
from PIL import Image
from pptx import Presentation
from pptx.util import Pt

from openppt.rewriter.slot_contract import build_spec_template
from openppt.scene_bank import scene_validator as sv
from openppt.scene_bank.cool_bank import plan_flagship_deck
from openppt.scene_bank.scene_validator import (
    apply_chapter_geometry,
    fillable_photo_count,
    measure_page_facts,
    photo_fit_delta,
    record_template_geometry,
)
from openppt.scene_bank.scientific_bank import plan_scientific_deck


def _pic(idx: int, role: str = "content_photo", aspect: float | None = 1.5, **kw: Any) -> dict:
    # A 4-column grid of separate frames: the v0.6 spec template hides a frame overlapping a kept one by >= 25 %.
    box = [40 + (idx % 4) * 230, 40 + (idx // 4) * 160, 200, 140]
    p = {"pic_idx": idx, "role": role, "box_pt": box, "area_pt2": 28000.0}
    if aspect is not None:
        p["aspect"] = aspect
    p.update(kw)
    return p


_MIXED_PICS = [
    _pic(0),                                         # framed photo: fillable
    _pic(1, aspect=None),                            # aspect unknown -> treated as 1.0: fillable
    _pic(2, aspect=0.75),                            # portrait photo: fillable
    _pic(3, has_svg_blip=True),                      # SVG icon
    _pic(4, aspect=10.56),                           # banner strip
    _pic(5, aspect=6.0),                             # banner at the limit
    _pic(6, aspect=1.0 / 6.0),                       # vertical strip at the limit
    _pic(7, is_cutout_sticker=True),                 # small sticker: hidden by default
    _pic(8, sub_role="brand_or_badge"),              # partner logo: hidden by default
    _pic(9, role="lighting_overlay"),
    _pic(10, role="decor_or_icon"),
    _pic(11, role="donor_backdrop_overlay"),
]


# ---- fillable photo slots -----------------------------------------------------------------------------------------

def test_fillable_photo_count_keeps_only_real_photo_frames() -> None:
    assert fillable_photo_count({"replaceable_pics": _MIXED_PICS}) == 3
    assert fillable_photo_count({"replaceable_pics": []}) == 0
    assert fillable_photo_count({}) == 0
    assert fillable_photo_count({"replaceable_pics": [_pic(0, aspect=5.9), _pic(1, aspect=0.17)]}) == 2


def test_fillable_photo_count_matches_spec_template_pics() -> None:
    contract = {
        "mode": "scientific",
        "slide_size_pt": [960, 540],
        "sync_groups": [],
        "slide_scenes": [{"slide": 1, "target_scene": "cover"}, {"slide": 2, "target_scene": "pain_points"},
                         {"slide": 3, "target_scene": "closing"}],
        "slides": [
            {"slide": 1, "slots": [], "charts": [], "tables": [], "replaceable_pics": []},
            {"slide": 2, "slots": [], "charts": [], "tables": [], "replaceable_pics": _MIXED_PICS},
            {"slide": 3, "slots": [], "charts": [], "tables": [], "replaceable_pics": []},
        ],
    }
    tpl = build_spec_template(contract)
    pics = tpl["slides"]["2"].get("pics") or {}
    assert len(pics) == fillable_photo_count(contract["slides"][1]) == 3
    assert set(pics) == {"0", "1", "2"}


def test_page_facts_carry_photo_slots() -> None:
    facts = measure_page_facts({"slots": [], "charts": [], "tables": [], "replaceable_pics": _MIXED_PICS})
    assert facts["photos"] == 3
    assert measure_page_facts({"slots": []})["photos"] == 0


# ---- page index ---------------------------------------------------------------------------------------------------

def test_geometry_rule_version_bumped_for_photo_facts() -> None:
    assert sv._GEOMETRY_RULE_VERSION >= 5 and sv._PHOTO_FACTS_MIN_VERSION == 5


def test_index_applies_photo_slots_keeps_v4_facts_and_ignores_older_entries(tmp_path: Path) -> None:
    store = {
        "deck/new.pptx": {"v": sv._GEOMETRY_RULE_VERSION, "sig": "x", "div": {"2": False, "3": None},
                          "pages": {"2": {"items": 3, "charts": 0, "tdims": [], "photos": 2},
                                    "3": {"items": 0, "charts": 1, "tdims": []}}},
        # v4 (before photo counts): divider verdicts and page facts are still valid, there is just no photo count.
        "deck/v4.pptx": {"v": 4, "sig": "x", "div": {"2": True},
                         "pages": {"2": {"items": 3, "charts": 1, "tdims": [[4, 3]]}}},
        "deck/old.pptx": {"v": 3, "sig": "x", "div": {"2": True},
                          "pages": {"2": {"items": 3, "charts": 0, "tdims": [], "photos": 2}}},
    }
    (tmp_path / sv._GEOMETRY_FILE).write_text(json.dumps(store), encoding="utf-8")
    bank = {"decks": [
        {"rel": "deck/new.pptx", "slides": [{"p": 2}, {"p": 3}]},
        {"rel": "deck/v4.pptx", "slides": [{"p": 2}]},
        {"rel": "deck/old.pptx", "slides": [{"p": 2}]},
    ]}
    apply_chapter_geometry(bank, tmp_path)
    s2, s3 = bank["decks"][0]["slides"]
    assert s2["idx_photos"] == 2 and s2["idx_items"] == 3
    assert "idx_photos" not in s3  # facts without a photo count: no opinion
    v4 = bank["decks"][1]["slides"][0]
    assert v4["div_geo_ok"] is True and v4["idx_items"] == 3 and v4["idx_charts"] == 1 and v4["table_dims"] == [[4, 3]]
    assert "idx_photos" not in v4
    old = bank["decks"][2]["slides"][0]
    assert "idx_photos" not in old and "div_geo_ok" not in old and "idx_items" not in old


def test_record_geometry_upgrades_v4_entries(tmp_path: Path) -> None:
    """A v4 entry is readable for planning, but measuring the template again writes the current version."""
    deck = tmp_path / "t.pptx"
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[6])
    prs.save(str(deck))
    st = deck.stat()
    store = {"deck/t.pptx": {"v": 4, "sig": f"{st.st_size}-{int(st.st_mtime)}", "div": {"1": True}, "pages": {}}}
    (tmp_path / sv._GEOMETRY_FILE).write_text(json.dumps(store), encoding="utf-8")
    sv.record_template_geometry(deck, "deck/t.pptx", cache_root=tmp_path)
    saved = json.loads((tmp_path / sv._GEOMETRY_FILE).read_text(encoding="utf-8"))["deck/t.pptx"]
    assert saved["v"] == sv._GEOMETRY_RULE_VERSION and "photos" in saved["pages"]["1"]


def _random_photo(path: Path, size: tuple[int, int]) -> Path:
    rnd = random.Random(7)
    Image.frombytes("RGB", size, bytes(rnd.getrandbits(8) for _ in range(size[0] * size[1] * 3))).save(path)
    return path


def test_recorded_template_geometry_measures_photo_slots(tmp_path: Path) -> None:
    photo = _random_photo(tmp_path / "photo.png", (160, 120))
    banner = tmp_path / "banner.png"
    Image.new("RGB", (800, 75), (30, 80, 160)).save(banner)
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    tb = s1.shapes.add_textbox(Pt(40), Pt(30), Pt(400), Pt(44))
    tb.text_frame.text = "研究方法概述"
    s1.shapes.add_picture(str(photo), Pt(60), Pt(120), Pt(380), Pt(285))
    s1.shapes.add_picture(str(photo), Pt(500), Pt(120), Pt(380), Pt(285))
    s1.shapes.add_picture(str(banner), Pt(0), Pt(470), Pt(960), Pt(70))
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    tb2 = s2.shapes.add_textbox(Pt(60), Pt(140), Pt(800), Pt(200))
    tb2.text_frame.text = "高原电网线路长、环境恶劣，人工巡检效率低且风险高。"
    deck = tmp_path / "t.pptx"
    prs.save(str(deck))

    record_template_geometry(deck, "x/t.pptx", cache_root=tmp_path)
    store = json.loads((tmp_path / sv._GEOMETRY_FILE).read_text(encoding="utf-8"))
    assert store["x/t.pptx"]["v"] == sv._GEOMETRY_RULE_VERSION
    assert store["x/t.pptx"]["pages"]["1"]["photos"] == 2  # the banner strip is no photo slot
    assert store["x/t.pptx"]["pages"]["2"]["photos"] == 0
    bank = {"decks": [{"rel": "x/t.pptx", "slides": [{"p": 1}, {"p": 2}]}]}
    apply_chapter_geometry(bank, tmp_path)
    assert [s["idx_photos"] for s in bank["decks"][0]["slides"]] == [2, 0]


# ---- ranking nudge ------------------------------------------------------------------------------------------------

def test_photo_fit_delta_rules() -> None:
    assert photo_fit_delta({"idx_photos": 2}, None) == 0.0  # no stated image count
    assert photo_fit_delta({}, 2) == 0.0  # page never measured
    assert photo_fit_delta({}, 0) == 0.0
    # no images wanted: -5 per photo slot, floor -12
    assert photo_fit_delta({"idx_photos": 0}, 0) == 0.0
    assert photo_fit_delta({"idx_photos": 1}, 0) == -5.0
    assert photo_fit_delta({"idx_photos": 2}, 0) == -10.0
    assert photo_fit_delta({"idx_photos": 4}, 0) == -12.0
    # images wanted
    assert photo_fit_delta({"idx_photos": 2}, 2) == 6.0
    assert photo_fit_delta({"idx_photos": 1}, 1) == 6.0
    assert photo_fit_delta({"idx_photos": 3}, 2) == -5.0
    assert photo_fit_delta({"idx_photos": 6}, 1) == -12.0
    assert photo_fit_delta({"idx_photos": 1}, 3) == -8.0
    assert photo_fit_delta({"idx_photos": 0}, 2) == -8.0
    assert photo_fit_delta({"idx_photos": 0}, 5) == -12.0


def test_planners_take_scene_photos_after_scene_counts() -> None:
    for fn in (plan_flagship_deck, plan_scientific_deck):
        params = inspect.signature(fn).parameters
        names = list(params)
        assert params["scene_photos"].kind is inspect.Parameter.KEYWORD_ONLY
        assert params["scene_photos"].default is None
        assert names.index("scene_photos") == names.index("scene_counts") + 1


# ---- planners -----------------------------------------------------------------------------------------------------

def _cool_slide(p: int, scene: str, cool: float, **kw: Any) -> dict:
    base = {"p": p, "scene": scene, "cool_score": cool, "hdr": kw.pop("hdr", "行业痛点分析"), "n_t": 8, "u_sum": 60,
            "charts": [], "tables": [], "pic": 0, "vec": 0}
    base.update(kw)
    return base


def _cool_bank() -> dict:
    return {"decks": [{
        "id": "D_PHOTO",
        "name": "88-照片位测试",
        "rel": "decks/88-照片位测试.pptx",
        "mb": 12.0,
        "size_pt": [960.0, 540.0],
        "n_slides": 4,
        "color_family": "cyan_biotech",
        "polarity": "dark",
        "light_text_ratio": 1.0,
        "deck_cool_score": 96.0,
        "cover_editable": True,
        "total_charts": 0,
        "total_tables": 0,
        "unique_scenes": 3,
        "slides": [
            _cool_slide(1, "cover", 88.0, hdr="微脉智感", n_t=4, u_sum=24),
            _cool_slide(2, "pain_points", 82.0),  # ranks first on its own score
            _cool_slide(3, "pain_points", 80.0),
            _cool_slide(4, "closing", 90.0, hdr="感谢聆听", n_t=2, u_sum=10),
        ],
    }]}


def _flagship_pick(tmp_path: Path, photos: list[int | None] | None) -> int:
    plan = plan_flagship_deck(
        "微脉智感芯片汇报",
        style="cyan_biotech",
        scenes=["cover", "pain_points", "closing"],
        scene_photos=photos,
        anchor_query="照片位测试",
        bank=_cool_bank(),
        manifest={"decks": [], "capsules": []},
        cache_dir=tmp_path,
        record_usage=False,
    )
    return next(s["orig_p"] for s in plan["slides"] if s["target_scene"] == "pain_points")


def test_flagship_planner_prefers_page_whose_photo_slots_match(tmp_path: Path) -> None:
    # Photo slots come from the page index, as in a real run: p2 has none, p3 has two.
    store = {"decks/88-照片位测试.pptx": {
        "v": sv._GEOMETRY_RULE_VERSION, "sig": "x", "div": {},
        "pages": {"2": {"items": 0, "charts": 0, "tdims": [], "photos": 0},
                  "3": {"items": 0, "charts": 0, "tdims": [], "photos": 2}},
    }}
    (tmp_path / sv._GEOMETRY_FILE).write_text(json.dumps(store, ensure_ascii=False), encoding="utf-8")
    assert _flagship_pick(tmp_path, None) == 2  # no stated images: ranking unchanged
    assert _flagship_pick(tmp_path, [None, None, None]) == 2
    assert _flagship_pick(tmp_path, [None, 2, None]) == 3  # two figures -> the two-photo page
    assert _flagship_pick(tmp_path, [None, 0, None]) == 2  # no figures -> the photo-free page


def _sci_slide(p: int, scene: str, cool: float, **kw: Any) -> dict:
    base = {"p": p, "scene": scene, "cool_score": cool, "hdr": kw.pop("hdr", "研究问题与挑战"), "n_t": 8, "u_sum": 40,
            "charts": 0, "tables": 0, "pics": 0}
    base.update(kw)
    return base


def _sci_bank(photos_p2: int, photos_p3: int) -> dict:
    return {"decks": [{
        "id": "sci/photo_test.pptx",
        "name": "照片位科研模板",
        "rel": "sci/photo_test.pptx",
        "path": "sci/photo_test.pptx",
        "mb": 3.0,
        "size_pt": [960.0, 540.0],
        "n_slides": 4,
        "color_family": "teal_lab",
        "deck_cool_score": 90.0,
        "cover_editable": True,
        "total_charts": 0,
        "total_tables": 0,
        "unique_scenes": 3,
        "slides": [
            _sci_slide(1, "cover", 85.0, hdr="学位论文答辩", n_t=3),
            _sci_slide(2, "pain_points", 82.0, idx_photos=photos_p2),  # ranks first on its own score
            _sci_slide(3, "pain_points", 80.0, idx_photos=photos_p3),
            _sci_slide(4, "closing", 90.0, hdr="感谢聆听", n_t=2, u_sum=10),
        ],
    }]}


def _sci_pick(tmp_path: Path, bank: dict, photos: list[int | None] | None) -> int:
    plan = plan_scientific_deck(
        "小样本缺陷检测研究",
        palette="teal_lab",
        scenes=["cover", "pain_points", "closing"],
        scene_photos=photos,
        anchor_query="照片位科研模板",
        bank=bank,
        cache_dir=tmp_path,
        record_usage=False,
    )
    return next(s["orig_p"] for s in plan["slides"] if s["target_scene"] == "pain_points")


def test_scientific_planner_prefers_page_whose_photo_slots_match(tmp_path: Path) -> None:
    assert _sci_pick(tmp_path, _sci_bank(0, 1), None) == 2
    assert _sci_pick(tmp_path, _sci_bank(0, 1), [None, 1, None]) == 3  # one figure -> the one-photo page
    assert _sci_pick(tmp_path, _sci_bank(3, 0), [None, 0, None]) == 3  # no figures -> the photo-free page
    assert _sci_pick(tmp_path, _sci_bank(3, 1), [None, 1, None]) == 3  # spare slots cost more than the score gap
    # scene_photos shorter than the scene list: missing entries mean no preference
    assert _sci_pick(tmp_path, _sci_bank(0, 1), [None]) == 2

"""Round 2 (mechanics): swap-slide carry-over keeps hidden positions hidden; placeholder frames without their own
xfrm get the box they inherit from the layout / master (contract, rewriter headline strip, gate geometry)."""
from __future__ import annotations

import json
from pathlib import Path
import zipfile

import openppt.cli  # noqa: F401  (import order: cli before scene_bank)
from pptx import Presentation


# ---- reviewer #5: carry-over and hidden positions --------------------------------------------------------------------


def _tpl(n_pics: int, hide_pics: list[int] | None = None, n_charts: int = 0) -> dict:
    tpl: dict = {
        "slots": {"t00": "[t00 | 1行<=12字] 标题"},
        "_slot_info": {"t00": "title | <=12字"},
        "_title_plan": {"title_slot": "t00", "cap": 12},
        "pics": {str(i): {"src": f"<FILL_IMAGE_PATH_S03_PIC{i}>"} for i in range(n_pics)},
        "pic_guide": {"0": {"occludes_slots": []}},
        "_toc": "目录页说明",
        "_must_fill": "必填说明",
    }
    if hide_pics:
        tpl["hide_pics"] = hide_pics
    if n_charts:
        tpl["charts"] = {str(i): {"categories": ["类别1"], "series": [{"name": "核心指标", "values": [10]}]} for i in range(n_charts)}
    return tpl


def test_carry_over_skips_hidden_placeholder_pics_and_keeps_them_hidden() -> None:
    from openppt.rewriter.slot_semantics import carry_over_slide

    old_tpl = _tpl(3)
    # The filler hid pic 0 (still a placeholder entry, as SKILL ④-8 asks) and gave pics 1 / 2 real images.
    filled = {
        "slots": {"t00": "增长"},
        "pics": {"0": {"src": "<FILL_IMAGE_PATH_S03_PIC0>"}, "1": {"src": "work/a.png"}, "2": {"src": "work/b.png"}},
        "hide_pics": [0],
    }
    new_tpl = _tpl(4, hide_pics=[3])  # pic 3 is a template default (brand badge)
    entry, unplaced = carry_over_slide(filled, old_tpl, new_tpl)
    assert entry["pics"]["0"] == {"src": "work/a.png"} and entry["pics"]["1"] == {"src": "work/b.png"}
    # The placeholder was not carried as an image, nothing is reported as "no picture slot".
    assert not [u for u in unplaced if u["from"] == "pics"]
    # New pic 2 has nothing: the old page hid its empty position, so it stays hidden; default 3 stays hidden.
    assert entry["hide_pics"] == [2, 3]
    assert "pics" in entry["_carried_hidden"]
    # Layout notes of the new page come along.
    assert entry["pic_guide"] == new_tpl["pic_guide"] and entry["_toc"] and entry["_must_fill"]


def test_carry_over_without_hidden_positions_lists_open_pics() -> None:
    from openppt.rewriter.slot_semantics import carry_over_slide

    filled = {"slots": {"t00": "增长"}, "pics": {"0": "work/a.png"}}
    entry, unplaced = carry_over_slide(filled, _tpl(1), _tpl(2))
    assert entry["pics"]["0"] == "work/a.png"
    assert "hide_pics" not in entry and entry["_open_positions"] == ["pics.1"]
    assert unplaced == []


def test_carry_over_charts_skip_hidden_blocks() -> None:
    from openppt.rewriter.slot_semantics import carry_over_slide

    real = {"categories": ["2024", "2025"], "series": [{"name": "营收", "values": [1, 2]}]}
    filled = {"slots": {"t00": "增长"}, "charts": {"0": {"categories": ["类别1"], "series": []}, "1": real}, "hide_charts": [0]}
    entry, unplaced = carry_over_slide(filled, _tpl(0, n_charts=2), _tpl(0, n_charts=2))
    assert entry["charts"]["0"] == real
    assert entry["hide_charts"] == [1]  # the second position has nothing, as on the old page
    assert not [u for u in unplaced if u["from"] == "charts"]


def test_carry_over_into_spec_reports_hidden_and_open(tmp_path: Path) -> None:
    from openppt.rewriter.slot_semantics import carry_over_into_spec

    spec_p = tmp_path / "rewrite_spec.json"
    spec_p.write_text(json.dumps({"slides": {"3": {
        "slots": {"t00": "增长"},
        "pics": {"0": {"src": "<FILL_IMAGE_PATH_S03_PIC0>"}, "1": {"src": "work/a.png"}},
        "hide_pics": [0],
    }}}, ensure_ascii=False), encoding="utf-8")
    rep = carry_over_into_spec(str(spec_p), 3, _tpl(2), _tpl(3, hide_pics=[2]))
    assert rep["ok"] and rep["hidden_carried"] == {"pics": [1]}
    new_entry = json.loads(spec_p.read_text(encoding="utf-8"))["slides"]["3"]
    assert new_entry["pics"]["0"] == {"src": "work/a.png"} and new_entry["hide_pics"] == [1, 2]


# ---- reviewer #10: inherited placeholder geometry --------------------------------------------------------------------


def _inherited_deck(tmp_path: Path) -> Path:
    """python-pptx placeholders carry no xfrm of their own: they sit where the layout's placeholders are."""
    prs = Presentation()  # 720 x 540 pt
    s = prs.slides.add_slide(prs.slide_layouts[1])  # title and content
    s.shapes.title.text = "痛点"
    s.placeholders[1].text_frame.text = "末端配送成本高，调度依赖人工经验，天气变化导致航线频繁取消"
    p = tmp_path / "inh.pptx"
    prs.save(str(p))
    return p


def _zmap(p: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(str(p)) as z:
        return {n: z.read(n) for n in z.namelist() if not n.endswith("/")}


def test_world_boxes_resolve_inherited_placeholder_geometry(tmp_path: Path) -> None:
    from lxml import etree as ET

    from openppt.rewriter.slot_contract import P_NS, _iter_tree_world, placeholder_boxes_for_slide

    zmap = _zmap(_inherited_deck(tmp_path))
    tree = ET.fromstring(zmap["ppt/slides/slide1.xml"]).find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    raw = [b for _ln, _el, b in _iter_tree_world(tree)]
    assert all(b[2] == 0.0 for b in raw)  # the frames have no xfrm of their own
    ph = placeholder_boxes_for_slide(zmap, "ppt/slides/slide1.xml")
    boxes = [b for _ln, _el, b in _iter_tree_world(tree, ph_boxes=ph)]
    title, body = boxes
    assert title[2] > 500 and title[1] < 60 and body[1] > 100 and body[3] > 250


def test_contract_slots_carry_the_inherited_box(tmp_path: Path) -> None:
    from openppt.rewriter.slot_contract import extract_slot_contract

    c = extract_slot_contract(_inherited_deck(tmp_path))
    boxes = [s["box_pt"] for s in c["slides"][0]["slots"]]
    assert boxes and all(b[2] > 0 and b[3] > 0 for b in boxes), boxes


def test_headline_strip_treats_inherited_body_as_obstacle(tmp_path: Path) -> None:
    from lxml import etree as ET

    from openppt.rewriter.headline import find_headline_band
    from openppt.rewriter.slot_contract import P_NS, placeholder_boxes_for_slide

    zmap = _zmap(_inherited_deck(tmp_path))
    tree = ET.fromstring(zmap["ppt/slides/slide1.xml"]).find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    ph = placeholder_boxes_for_slide(zmap, "ppt/slides/slide1.xml")
    # Without the inherited boxes the strip lands over the title / body; with them there is no free band.
    assert find_headline_band(tree, "末端配送成本占比超过三成", (720.0, 540.0)) is not None
    assert find_headline_band(tree, "末端配送成本占比超过三成", (720.0, 540.0), ph_boxes=ph) is None


def test_gate_geometry_uses_inherited_boxes(tmp_path: Path) -> None:
    from openppt.critic.gate_checks import _world_shapes
    from openppt.ooxml.package import Package

    pkg = Package(_inherited_deck(tmp_path).read_bytes())
    boxes = [b for _ln, _el, b in _world_shapes(pkg, "ppt/slides/slide1.xml")]
    assert len(boxes) == 2 and all(b[2] > 0 and b[3] > 0 for b in boxes)
    assert boxes[1][1] > 0.17 * 540  # the body frame is not "in the header"

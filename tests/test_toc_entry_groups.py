"""TOC entry group closure: an entry's nested OOXML groups and its one-off shapes move, drop and clone as one unit."""
from __future__ import annotations

import json
import os
import zipfile
from pathlib import Path

import openppt.cli  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
import pytest
from lxml import etree as ET

from openppt.ooxml.color_world import _iter_tree_world
from openppt.rewriter import toc_entries
from openppt.rewriter.toc_entries import (
    _world_box,
    clone_entry_shapes,
    close_entry_groups,
    entry_decoration_owners,
    plan_toc_fit,
    shift_shapes,
    toc_layout,
)

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
EMU = 12700


class _Slide:
    """A bare spTree built shape by shape; boxes are slide points (groups are identity unless scaled)."""

    def __init__(self) -> None:
        self.tree = ET.Element(f"{{{P_NS}}}spTree", nsmap={"p": P_NS, "a": A_NS})
        self._id = 2
        self.by_name: dict[str, ET._Element] = {}

    def _nv(self, el: ET._Element, tag: str, name: str) -> None:
        nv = ET.SubElement(el, f"{{{P_NS}}}{tag}")
        ET.SubElement(nv, f"{{{P_NS}}}cNvPr", id=str(self._id), name=name)
        self._id += 1
        self.by_name[name] = el

    @staticmethod
    def _xfrm(parent: ET._Element, box, child=None) -> None:
        xf = ET.SubElement(parent, f"{{{A_NS}}}xfrm")
        ET.SubElement(xf, f"{{{A_NS}}}off", x=str(round(box[0] * EMU)), y=str(round(box[1] * EMU)))
        ET.SubElement(xf, f"{{{A_NS}}}ext", cx=str(round(box[2] * EMU)), cy=str(round(box[3] * EMU)))
        if child is not None:
            ET.SubElement(xf, f"{{{A_NS}}}chOff", x=str(round(child[0] * EMU)), y=str(round(child[1] * EMU)))
            ET.SubElement(xf, f"{{{A_NS}}}chExt", cx=str(round(child[2] * EMU)), cy=str(round(child[3] * EMU)))

    def sp(self, parent, name: str, box, text: str | None = None) -> ET._Element:
        el = ET.SubElement(self.tree if parent is None else parent, f"{{{P_NS}}}sp")
        self._nv(el, "nvSpPr", name)
        self._xfrm(ET.SubElement(el, f"{{{P_NS}}}spPr"), box)
        if text is not None:
            body = ET.SubElement(el, f"{{{P_NS}}}txBody")
            ET.SubElement(body, f"{{{A_NS}}}bodyPr")
            run = ET.SubElement(ET.SubElement(body, f"{{{A_NS}}}p"), f"{{{A_NS}}}r")
            ET.SubElement(run, f"{{{A_NS}}}t").text = text
        return el

    def grp(self, parent, name: str, box, child=None) -> ET._Element:
        el = ET.SubElement(self.tree if parent is None else parent, f"{{{P_NS}}}grpSp")
        self._nv(el, "nvGrpSpPr", name)
        self._xfrm(ET.SubElement(el, f"{{{P_NS}}}grpSpPr"), box, child if child is not None else box)
        return el

    def boxes(self) -> dict[ET._Element, tuple[float, float, float, float]]:
        return {el: box for _ln, el, box in _iter_tree_world(self.tree)}

    def inputs(self, titles: list[str], dropped=(), skip=()):
        """(entries, shapes) the way the rewriter hands them over: every other leaf is a candidate shape."""
        bx = self.boxes()
        t_els = [self.by_name[t] for t in titles]
        skip_els = {self.by_name[s] for s in skip}
        entries = [(el, bx[el], i in dropped) for i, el in enumerate(t_els)]
        shapes = [(el, b) for el, b in bx.items() if el not in t_els and el not in skip_els]
        return entries, shapes

    def centre(self, name: str) -> tuple[float, float]:
        b = self.boxes()[self.by_name[name]]
        return b[0] + b[2] / 2.0, b[1] + b[3] / 2.0


def _names(keys) -> set[str]:
    return {k.find(".//{%s}cNvPr" % P_NS).get("name") for k in keys}


def _blue_row(bar_with_first: bool = False) -> _Slide:
    """25-蓝色模板 slide 2: four entries in a row, numbers stacked over titles, concentric discs per entry that are
    NOT identical (121/146, 121/146/138, 146/121, 121/138 pt) and entry 1's group nesting a sub-group."""
    s = _Slide()
    s.sp(None, "heading", (316.8, 31.8, 326.4, 100.4), "目录")
    s.sp(None, "contents", (340.4, 110.1, 279.2, 33.9), "contents")
    discs = [
        [("core0", 121.2), ("ring0", 145.9)],
        [("core1", 121.2), ("ring1", 145.9), ("extra1", 138.4)],
        [("ring2", 145.9), ("core2", 121.2)],
        [("core3", 121.2), ("mid3", 138.4)],
    ]
    for i, members in enumerate(discs):
        cx = 145.1 + 223.8 * i
        g = s.grp(None, f"grp{i}", (cx - 73.0, 214.0, 146.0, 146.0))
        if bar_with_first and i == 0:
            s.sp(g, "pagebar", (20.0, 352.0, 920.0, 8.0))
        parent = g
        for j, (name, d) in enumerate(members):
            if i == 1 and j == 1:  # 组合75 inside 组合73: the ring and the one-off disc
                parent = s.grp(g, "grp1_inner", (cx - 73.0, 214.0, 146.0, 146.0))
            nudge = 1.5 if name == "extra1" else 0.0  # hand-placed, a little off-centre
            s.sp(parent, name, (cx + nudge - d / 2.0, 286.9 - d / 2.0, d, d))
    for i in range(4):
        s.sp(None, f"num{i}", (82.3 + 223.7 * i, 232.2, 129.9, 65.9), f"0{i + 1}")
        s.sp(None, f"title{i}", (69.2 + 225.0 * i, 273.5, 159.3, 42.1), f"条目{i + 1}")
        s.sp(None, f"sub{i}", (67.6 + 225.0 * i, 303.0, 159.3, 20.9), "XXXXX")
    if not bar_with_first:
        s.sp(None, "pagebar", (20.0, 352.0, 920.0, 8.0))
    return s


TITLES = [f"title{i}" for i in range(4)]


def test_owner_function_is_public_and_the_private_name_stays() -> None:
    assert toc_entries._per_entry is entry_decoration_owners
    lay = toc_layout([(60.0 + 224.0 * i, 273.0, 120.0, 30.0) for i in range(3)])
    owned = entry_decoration_owners(lay, [(f"n{i}", (70.0 + 224.0 * i, 230.0, 100.0, 40.0)) for i in range(3)])
    assert sorted((k, i) for k, _b, i in owned) == [("n0", 0), ("n1", 1), ("n2", 2)]


def test_one_off_disc_in_a_nested_group_moves_with_its_entry() -> None:
    s = _blue_row()
    entries, shapes = s.inputs(TITLES, dropped={3})
    lay = toc_layout([b for _k, b, _d in entries])
    # precondition: repetition alone leaves the 25-蓝色模板 inner disc (id 78) without an owner
    assert "extra1" not in _names(k for k, _b, _i in entry_decoration_owners(lay, shapes))
    fit = plan_toc_fit(entries, shapes)
    moved = {_names([k]).pop(): (dx, dy) for k, dx, dy in fit["shifts"]}
    assert "extra1" in moved and moved["extra1"] == moved["ring1"] == moved["core1"]
    assert fit["stats"]["toc_group_split"] == 0
    unit = ("core1", "ring1", "extra1")
    old_c = {n: s.centre(n) for n in unit}
    leaf_x = {n: s.by_name[n].find(f".//{{{A_NS}}}off").get("x") for n in unit}
    grp_x = float(s.by_name["grp1"].find(f".//{{{A_NS}}}off").get("x"))
    assert shift_shapes(fit["shifts"], s.tree) > 0
    # the whole 组合73 moved as one node: its leaves keep their own offsets and stay concentric
    assert {n: s.by_name[n].find(f".//{{{A_NS}}}off").get("x") for n in unit} == leaf_x
    assert abs(float(s.by_name["grp1"].find(f".//{{{A_NS}}}off").get("x")) - grp_x - moved["extra1"][0] * EMU) < 1.0
    assert all(abs(s.centre(n)[0] - old_c[n][0] - moved["extra1"][0]) < 0.2 for n in unit)
    # nothing is left at entry 1's old centre
    assert all(abs(b[0] + b[2] / 2.0 - old_c["ring1"][0]) > 2.0 for b in s.boxes().values())


def test_uneven_concentric_discs_are_all_owned_and_the_dropped_column_goes() -> None:
    s = _blue_row()
    entries, shapes = s.inputs(TITLES, dropped={3})
    fit = plan_toc_fit(entries, shapes)
    removed = _names(fit["remove"])
    shifted = _names(k for k, _dx, _dy in fit["shifts"])
    discs = {"core0", "ring0", "core1", "ring1", "extra1", "ring2", "core2", "core3", "mid3"}
    assert discs <= removed | shifted
    assert {"core3", "mid3", "num3", "sub3"} <= removed
    assert not removed & {"core0", "ring0", "core1", "ring1", "extra1", "ring2", "core2"}


def test_heading_contents_and_page_wide_bar_are_never_claimed() -> None:
    for bar_with_first in (False, True):
        s = _blue_row(bar_with_first)
        for dropped, n_extra in (({3}, 0), (set(), 1)):
            entries, shapes = s.inputs(TITLES, dropped=dropped)
            fit = plan_toc_fit(entries, shapes, n_extra=n_extra, slide_size=(1200.0, 540.0))
            touched = _names(fit["remove"]) | _names(k for k, _dx, _dy in fit["shifts"]) | _names(fit["unit"])
            assert not touched & {"heading", "contents", "pagebar"}, (bar_with_first, dropped, touched)
        if bar_with_first:
            # entry 0's ring group also holds the page-wide bar: it cannot move whole, and the plan says so
            entries, shapes = s.inputs(TITLES, dropped={3})
            fit = plan_toc_fit(entries, shapes)
            assert {"core0", "ring0"} <= _names(k for k, _dx, _dy in fit["shifts"])
            assert fit["stats"]["toc_group_split"] == 1


def test_heading_grouped_with_an_entry_in_a_column_is_not_claimed() -> None:
    s = _Slide()
    top = s.grp(None, "head_grp", (60.0, 40.0, 220.0, 115.0))
    s.sp(top, "heading", (60.0, 40.0, 120.0, 60.0), "目录")
    s.sp(top, "badge0", (240.0, 115.0, 40.0, 40.0))
    s.sp(top, "spine", (180.0, 40.0, 6.0, 460.0))  # a vertical bar along the whole list
    for i in range(5):
        if i:
            s.sp(None, f"badge{i}", (240.0, 115.0 + 60.0 * i, 40.0, 40.0))
        s.sp(None, f"title{i}", (300.0, 120.0 + 60.0 * i, 200.0, 30.0), f"条目{i + 1}")
    entries, shapes = s.inputs([f"title{i}" for i in range(5)], dropped={3, 4})
    fit = plan_toc_fit(entries, shapes)
    assert fit["kind"] == "column"
    touched = _names(fit["remove"]) | _names(k for k, _dx, _dy in fit["shifts"])
    assert "badge0" in touched and not touched & {"heading", "spine"}
    assert fit["stats"]["toc_group_split"] == 1  # badge0 leaves its heading group behind


def test_dropped_entry_one_off_icon_in_its_group_is_removed() -> None:
    s = _Slide()
    for i in range(4):
        x = 60.0 + 224.0 * i
        g = s.grp(None, f"grp{i}", (x - 10.0, 190.0, 150.0, 150.0))
        s.sp(g, f"ring{i}", (x - 10.0, 190.0, 150.0, 150.0))
        d = (16.0, 24.0, 36.0, 54.0)[i]  # each icon unlike the others: no same-size twin
        s.sp(g, f"icon{i}", (x + 30.0 + 7.0 * i, 230.0, d, d))
        s.sp(None, f"title{i}", (x, 273.0, 120.0, 30.0), f"条目{i + 1}")
    entries, shapes = s.inputs(TITLES, dropped={3})
    lay = toc_layout([b for _k, b, _d in entries])
    assert "icon3" not in _names(k for k, _b, _i in entry_decoration_owners(lay, shapes))
    fit = plan_toc_fit(entries, shapes)
    assert _names(fit["remove"]) == {"ring3", "icon3"}
    assert {"icon0", "icon1", "icon2"} <= _names(k for k, _dx, _dy in fit["shifts"])


def test_clone_unit_takes_the_last_entry_whole_group() -> None:
    s = _Slide()
    for i in range(3):
        y = 160.0 + 100.0 * i
        g = s.grp(None, f"grp{i}", (230.0, y - 10.0, 50.0, 50.0))
        s.sp(g, f"badge{i}", (240.0, y - 5.0, 40.0, 40.0))
        inner = s.grp(g, f"inner{i}", (230.0, y - 10.0, 30.0 + 10.0 * i, 30.0 + 10.0 * i))
        s.sp(inner, f"glyph{i}", (230.0, y - 10.0, 12.0 + 9.0 * i, 12.0 + 9.0 * i))  # differs per entry: no twin
        s.sp(None, f"title{i}", (300.0, y, 200.0, 30.0), f"条目{i + 1}")
    entries, shapes = s.inputs([f"title{i}" for i in range(3)])
    fit = plan_toc_fit(entries, shapes, n_extra=1, slide_size=(960.0, 540.0))
    assert len(fit["clones"]) == 1
    assert _names(fit["unit"]) == {"badge2", "glyph2"}
    n_groups = len(s.tree.findall(f"{{{P_NS}}}grpSp"))
    clone = fit["clones"][0]
    leaf_map = clone_entry_shapes(clone["keys"], clone["dx"], clone["dy"], s.tree, s.tree)
    assert s.by_name["glyph2"] in leaf_map
    assert len(s.tree.findall(f"{{{P_NS}}}grpSp")) == n_groups + 1  # the group was copied as one piece


def test_group_with_a_leaf_outside_the_candidates_is_reported_split() -> None:
    s = _blue_row()
    # 组合67 gets a scaled child space (x2) and a card the rewriter does not hand over (e.g. a large fill)
    g0 = s.by_name["grp0"]
    card = s.sp(g0, "card0", (0.0, 0.0, 10.0, 10.0))
    xf = g0.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
    xf.find(f"{{{A_NS}}}chOff").set("x", "0")
    xf.find(f"{{{A_NS}}}chOff").set("y", "0")
    xf.find(f"{{{A_NS}}}chExt").set("cx", str(73 * EMU))
    xf.find(f"{{{A_NS}}}chExt").set("cy", str(73 * EMU))
    for leaf in ("core0", "ring0"):
        off = s.by_name[leaf].find(f".//{{{A_NS}}}off")
        ext = s.by_name[leaf].find(f".//{{{A_NS}}}ext")
        for a, o in (("x", 72.1), ("y", 214.0)):
            off.set(a, str(round((float(off.get(a)) / EMU - o) / 2.0 * EMU)))
        for a in ("cx", "cy"):
            ext.set(a, str(round(float(ext.get(a)) / 2.0)))
    wb = _world_box(card)
    assert wb is not None and abs(wb[0] - 72.1) < 0.1 and abs(wb[2] - 20.0) < 0.1
    assert abs(_world_box(s.by_name["ring0"])[2] - 145.9) < 0.1
    entries, shapes = s.inputs(TITLES, dropped={3}, skip=("card0",))
    fit = plan_toc_fit(entries, shapes)
    assert {"core0", "ring0"} <= _names(k for k, _dx, _dy in fit["shifts"])
    assert "card0" not in _names(k for k, _dx, _dy in fit["shifts"])
    assert fit["stats"]["toc_group_split"] == 1


def test_leaf_without_its_own_position_is_not_claimed() -> None:
    s = _blue_row()
    g1 = s.by_name["grp1"]
    bare = ET.SubElement(g1, f"{{{P_NS}}}sp")
    ET.SubElement(ET.SubElement(bare, f"{{{P_NS}}}nvSpPr"), f"{{{P_NS}}}cNvPr", id="900", name="bare")
    ET.SubElement(bare, f"{{{P_NS}}}spPr")
    entries, shapes = s.inputs(TITLES, dropped={3})
    shapes = [(k, b) for k, b in shapes if k is not bare] + [(bare, (330.0, 260.0, 20.0, 20.0))]
    lay = toc_layout([b for _k, b, _d in entries])
    closed, torn = close_entry_groups(lay, entries, shapes, entry_decoration_owners(lay, shapes))
    claimed = {k for k, _b, _i in closed}
    assert bare not in claimed and s.by_name["extra1"] in claimed
    assert torn == {g1: 1}
    fit = plan_toc_fit(entries, shapes)
    assert all(k is not bare for k, _dx, _dy in fit["shifts"]) and fit["stats"]["toc_group_split"] == 1
    assert shift_shapes(fit["shifts"], s.tree) > 0


def test_string_keys_pass_through_unchanged() -> None:
    lay = toc_layout([(60.0 + 224.0 * i, 273.0, 120.0, 30.0) for i in range(3)])
    shapes = [(f"ring{i}", (50.0 + 224.0 * i, 190.0, 150.0, 150.0)) for i in range(3)]
    shapes.append(("odd", (70.0, 200.0, 9.0, 9.0)))
    owners = entry_decoration_owners(lay, shapes)
    entries = [(f"t{i}", (60.0 + 224.0 * i, 273.0, 120.0, 30.0), False) for i in range(3)]
    closed, torn = close_entry_groups(lay, entries, shapes, owners)
    assert closed == owners and torn == {}


def test_number_also_the_size_of_an_earlier_fragment_still_pairs_with_its_entry() -> None:
    # sci_charts (Z-202) slide 2: a 46x46 emblem fragment comes first; "1" is 37x51 (the fragment's size too) and
    # "2/3/4" are 34x51. "1" must not be stuck in the fragment's family: dropping entry 4 moves it with entry 1.
    entries = [
        ("t1", (474.0, 156.0, 270.0, 42.0), False),
        ("t2", (474.0, 235.0, 270.0, 42.0), False),
        ("t3", (474.0, 314.0, 316.0, 42.0), False),
        ("t4", (474.0, 393.0, 270.0, 42.0), True),
    ]
    shapes = [
        ("frag", (787.0, 23.0, 46.0, 46.0)),
        ("heading", (142.0, 240.0, 148.0, 82.0)),
        ("n1", (436.0, 155.0, 37.0, 51.0)),
        ("n2", (437.0, 235.0, 34.0, 51.0)),
        ("n3", (437.0, 311.0, 34.0, 51.0)),
        ("n4", (437.0, 390.0, 34.0, 51.0)),
    ]
    lay = toc_layout([b for _k, b, _d in entries])
    owners = {k: i for k, _b, i in entry_decoration_owners(lay, shapes)}
    assert owners == {"n1": 0, "n2": 1, "n3": 2, "n4": 3}
    fit = plan_toc_fit(entries, shapes)
    assert fit["remove"] == ["n4"]
    moved = {k: (dx, dy) for k, dx, dy in fit["shifts"]}
    assert set(moved) == {"t1", "t2", "t3", "n1", "n2", "n3"}
    # kept entries spread over the old span: each number moves exactly with its own title
    assert moved["n1"] == moved["t1"] and moved["n2"] == moved["t2"] and moved["n2"][1] > 30.0


# ---- end to end through the rewriter ---------------------------------------------------------------------------------

def _world(xml: bytes) -> dict[str, tuple[float, float, float, float]]:
    root = ET.fromstring(xml)
    tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    out = {}
    for _ln, el, box in _iter_tree_world(tree):
        nv = el.find(f".//{{{P_NS}}}cNvPr")
        out[nv.get("name")] = box
    return out


def test_rewriter_moves_the_nested_group_whole_when_an_entry_is_dropped(tmp_path: Path) -> None:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Pt

    from openppt.rewriter.faithful_rewriter import rewrite_deck_in_place
    from openppt.rewriter.slot_contract import extract_slot_contract

    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    sl = prs.slides.add_slide(prs.slide_layouts[6])

    def oval(shapes, name, cx, d):
        shp = shapes.add_shape(MSO_SHAPE.OVAL, Pt(cx - d / 2.0), Pt(286.9 - d / 2.0), Pt(d), Pt(d))
        shp.name = name

    head = sl.shapes.add_textbox(Pt(316.8), Pt(31.8), Pt(326.4), Pt(100.4))
    head.text_frame.text = "目录"
    head.name = "heading"
    for i in range(4):
        cx = 145.1 + 223.8 * i
        g = sl.shapes.add_group_shape()
        oval(g.shapes, f"core{i}", cx, 121.2)
        if i == 1:
            inner = g.shapes.add_group_shape()
            oval(inner.shapes, "ring1", cx, 145.9)
            oval(inner.shapes, "extra1", cx, 138.4)
        else:
            oval(g.shapes, f"ring{i}", cx, 145.9)
        tb = sl.shapes.add_textbox(Pt(69.2 + 225.0 * i), Pt(273.5), Pt(159.3), Pt(42.1))
        tb.text_frame.text = f"条目{i + 1}"
        tb.name = f"title{i}"
    src = tmp_path / "toc.pptx"
    prs.save(src)
    sid = {s["text"]: s["slot_id"] for s in extract_slot_contract(src)["slides"][0]["slots"]}
    t_ids = [sid[f"条目{i + 1}"] for i in range(4)]
    spec = {"slides": {"1": {
        "slots": {t_ids[0]: "条目1", t_ids[1]: "条目2", t_ids[2]: "条目3"},
        "hide_slots": [t_ids[3]],
        "drop_entries": {"keep": t_ids[:3], "drop": [t_ids[3]]},
    }}}
    before = _world(zipfile.ZipFile(src).read("ppt/slides/slide1.xml"))
    out = tmp_path / "out.pptx"
    rewrite_deck_in_place(src, spec, out)
    after = _world(zipfile.ZipFile(out).read("ppt/slides/slide1.xml"))

    def cx(boxes, name):
        return boxes[name][0] + boxes[name][2] / 2.0

    dx = cx(after, "core1") - cx(before, "core1")
    assert abs(dx - 112.5) < 1.0  # half a pitch: the three kept titles re-centre on the old list centre
    assert abs(cx(after, "extra1") - cx(after, "core1")) < 0.5 and abs(cx(after, "ring1") - cx(after, "core1")) < 0.5
    assert not {"core3", "ring3"} & set(after)
    assert all(abs(cx(after, n) - cx(before, "core1")) > 2.0 for n in after)
    assert after["heading"] == before["heading"]


_FLAG_TOC3 = Path(os.environ.get(
    "OPENPPT_FLAG_TOC3_DIR", r"D:\Flies\claude\s\485506883877\scratchpad\regress2\flag_toc3"
))


@pytest.mark.skipif(not (_FLAG_TOC3 / "assembled.pptx").is_file(), reason="flag_toc3 regression deck not present")
def test_flag_toc3_inner_disc_moves_with_its_ring(tmp_path: Path) -> None:
    from openppt.rewriter.faithful_rewriter import rewrite_deck_in_place

    spec = json.loads((_FLAG_TOC3 / "preview_spec.json").read_text(encoding="utf-8"))
    s2 = spec["slides"]["2"]
    # the spec as S6 will write it: numbers 01/02/03 over the kept titles, the 4th entry dropped
    s2["slots"]["s02_t02"], s2["slots"]["s02_t03"], s2["slots"]["s02_t04"] = "01", "02", "03"
    s2["hide_slots"] = ["s02_t13", "s02_t05", "s02_t12"]
    s2["drop_entries"]["numbers"] = {"s02_t02": 1, "s02_t03": 2, "s02_t04": 3}
    spec["slides"] = {"2": s2}
    out = tmp_path / "flag_toc3.pptx"
    rewrite_deck_in_place(_FLAG_TOC3 / "assembled.pptx", spec, out)

    def by_id(path: Path) -> dict[int, tuple[float, float, float, float]]:
        root = ET.fromstring(zipfile.ZipFile(path).read("ppt/slides/slide2.xml"))
        tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        return {int(el.find(f".//{{{P_NS}}}cNvPr").get("id")): b for _ln, el, b in _iter_tree_world(tree)}

    before, after = by_id(_FLAG_TOC3 / "assembled.pptx"), by_id(out)
    centre = {k: b[0] + b[2] / 2.0 for k, b in after.items()}
    assert all(abs(centre[k] - 479.0) < 0.6 for k in (75, 77, 78))
    assert all(abs(c - 368.9) > 2.0 for c in centre.values())  # nothing left behind at the vacated column
    assert after[95] == before[95] and after[96] == before[96]  # "contents" and "目录" untouched

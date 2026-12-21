"""Round-4 integration: calibration on the vendor templates' own sample pages (tests/fixtures/gate_calibration/
good_tpl_*). A gradient that fades a bar out is judged by its opaque end (D124 sample), a normal-width line reads down
to 2.5:1, the series check is confirmed against the rendered slide when the shape-box resolver saw a swoosh the bars
do not sit on (D070 sample), and a 单位：万元 unit note is a footnote, not body text (D104 sample)."""
from __future__ import annotations

import io
import json
from pathlib import Path
import zipfile

from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Pt

import openppt.cli  # noqa: F401  (import order: cli before scene_bank)
from openppt.ooxml.package import Package
from openppt.rewriter import chart_fit as cf

C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_C = f"{{{C}}}"
_A = f"{{{A}}}"
_FIX = Path(__file__).parent / "fixtures" / "gate_calibration"


def _deck(tmp_path: Path, bg: str, kind=XL_CHART_TYPE.COLUMN_CLUSTERED) -> Path:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = RGBColor.from_string(bg)
    cd = CategoryChartData()
    cd.categories = ["2024", "2025", "2026", "2027"]
    cd.add_series("需求", [50, 55, 61, 68])
    s.shapes.add_chart(kind, Pt(100), Pt(120), Pt(500), Pt(300), cd)
    p = tmp_path / "d.pptx"
    prs.save(str(p))
    return p


def _zmap(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(str(path)) as z:
        return {n: z.read(n) for n in z.namelist() if not n.endswith("/")}


def _zip(zmap: dict[str, bytes]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for k, v in zmap.items():
            z.writestr(k, v)
    return buf.getvalue()


def _chart_part(zmap: dict[str, bytes]) -> str:
    return sorted(n for n in zmap if n.startswith("ppt/charts/chart") and n.endswith(".xml"))[0]


def _set_ser_fill(zmap: dict[str, bytes], fill_xml: str, dpt_alphas: tuple[int, ...] = ()) -> None:
    part = _chart_part(zmap)
    root = ET.fromstring(zmap[part])
    ser = root.find(f".//{_C}ser")
    for old in ser.findall(f"{_C}spPr"):
        ser.remove(old)
    ser.find(f"{_C}tx").addnext(ET.fromstring(f'<c:spPr xmlns:c="{C}" xmlns:a="{A}">{fill_xml}</c:spPr>'))
    anchor = ser.find(f"{_C}invertIfNegative")
    for i, a in enumerate(dpt_alphas, start=1):
        dpt = ET.fromstring(
            f'<c:dPt xmlns:c="{C}" xmlns:a="{A}"><c:idx val="{i}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/>'
            f'<c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="1893FF"><a:alpha val="{a}"/></a:srgbClr></a:gs>'
            f'<a:gs pos="100000"><a:srgbClr val="1893FF"><a:alpha val="0"/></a:srgbClr></a:gs></a:gsLst></a:gradFill></c:spPr></c:dPt>'
        )
        (anchor if anchor is not None else ser.find(f"{_C}spPr")).addnext(dpt)
        anchor = dpt
    zmap[part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def _low(data: bytes, **kw) -> list[dict]:
    from openppt.critic.chart_checks import audit_chart_readability

    return [i for i in audit_chart_readability(Package(data), **kw)["review"] if i["code"] == "chart_series_low_contrast"]


_FADE = (
    '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="1893FF"><a:alpha val="{a}"/></a:srgbClr></a:gs>'
    '<a:gs pos="100000"><a:srgbClr val="1893FF"><a:alpha val="0"/></a:srgbClr></a:gs></a:gsLst></a:gradFill>'
)


def test_faded_gradient_bars_are_judged_by_their_opaque_end(tmp_path: Path) -> None:
    """D124 sample: bars fade from 34% (ramping to 100% per point) to 0% opacity on a blue card; averaged to 17% they
    read as invisible, the render shows them clearly."""
    zmap = _zmap(_deck(tmp_path, "0E63C9"))
    _set_ser_fill(zmap, _FADE.format(a=34000), dpt_alphas=(54000, 74000, 100000))
    assert not _low(_zip(zmap))
    root = ET.fromstring(zmap[_chart_part(zmap)])
    mark = cf.series_mark("barChart", root.find(f".//{_C}ser"), {})
    assert mark["kind"] == "fill" and mark["alpha"] == 1.0


def test_a_truly_faint_fill_is_still_flagged(tmp_path: Path) -> None:
    """The same bars at 8% everywhere (no ramp) do vanish into the card: still a review item."""
    zmap = _zmap(_deck(tmp_path, "0E63C9"))
    _set_ser_fill(zmap, _FADE.format(a=8000))
    assert _low(_zip(zmap))


def test_normal_width_line_reads_down_to_2_5(tmp_path: Path) -> None:
    """A 2.25 pt cyan line on a blue card at ~2.7:1 is plain to see (D124 sample): not flagged; a hairline at the same
    contrast still is."""
    for w_emu, flagged in ((28575, False), (9525, True)):
        zmap = _zmap(_deck(tmp_path, "0E63C9", kind=XL_CHART_TYPE.LINE))
        part = _chart_part(zmap)
        root = ET.fromstring(zmap[part])
        ser = root.find(f".//{_C}lineChart/{_C}ser")
        for old in ser.findall(f"{_C}spPr"):
            ser.remove(old)
        ser.find(f"{_C}tx").addnext(ET.fromstring(
            f'<c:spPr xmlns:c="{C}" xmlns:a="{A}"><a:ln w="{w_emu}"><a:solidFill><a:srgbClr val="19BDFF"/></a:solidFill></a:ln></c:spPr>'
        ))
        zmap[part] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        assert bool(_low(_zip(zmap))) is flagged, w_emu


def test_render_confirms_the_backdrop_before_flagging(tmp_path: Path) -> None:
    """The shape-box resolver says the bars sit on a blue swoosh (#0171C1, bars #0070C0, 1.0:1); the render shows a
    navy page behind the frame -> no item. With a render that really is #0171C1 behind the frame, the item stays."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(960), Pt(540)
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = RGBColor.from_string("00174A")
    from pptx.enum.shapes import MSO_SHAPE

    band = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Pt(0), Pt(0), Pt(960), Pt(540))
    band.fill.solid()
    band.fill.fore_color.rgb = RGBColor.from_string("0171C1")
    band.line.fill.background()
    cd = CategoryChartData()
    cd.categories = ["2028", "2029", "2030"]
    cd.add_series("净收入", [117, 183, 283])
    s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(100), Pt(120), Pt(400), Pt(300), cd)
    p = tmp_path / "sw.pptx"
    prs.save(str(p))
    zmap = _zmap(p)
    _set_ser_fill(zmap, '<a:solidFill><a:srgbClr val="0070C0"/></a:solidFill>')
    data = _zip(zmap)
    assert _low(data), "the resolver alone flags it"
    for bg, flagged in (("00174A", False), ("0171C1", True)):
        rd = tmp_path / f"r_{bg}"
        rd.mkdir()
        im = Image.new("RGB", (960, 540), "#" + bg)
        im.paste(Image.new("RGB", (60, 200), "#0070C0"), (200, 200))  # one bar
        im.save(rd / "slide_001.png")
        assert bool(_low(data, render_dir=rd)) is flagged, bg


def test_unit_note_is_not_small_body_text() -> None:
    from openppt.critic.gate_checks import _SOURCE_NOTE_RE

    assert _SOURCE_NOTE_RE.match("单位：万元") and _SOURCE_NOTE_RE.match("单位:亿元")
    assert not _SOURCE_NOTE_RE.match("单位工作量提升三成")


def test_vendor_sample_pages_d104_d124_are_clean() -> None:
    """D104 (8 pt unit note) and D124 (faded bars, 2.7:1 line) samples pass the whole gate with no item."""
    from openppt.critic.gate_checks import run_gate_checks

    for name in ("good_tpl_d104", "good_tpl_d124"):
        d = _FIX / name
        g = run_gate_checks(
            Package((d / "deck.pptx").read_bytes()),
            contract=json.loads((d / "contract.json").read_text(encoding="utf-8")),
            render_dir=d / "slides_png",
        )
        assert not g["hard"] and not g["review"], (name, [(i["slide"], i["code"]) for i in g["review"] + g["hard"]])


def _hidden_case(tmp_path: Path, n_hidden: int, scene: str = "timeline_roadmap") -> list[dict]:
    from openppt.critic.gate_round4 import audit_hidden_slots

    prs = Presentation()
    for _ in range(3):
        prs.slides.add_slide(prs.slide_layouts[6])
    p = tmp_path / f"h{n_hidden}_{scene}.pptx"
    prs.save(str(p))
    roles = ["card_title"] * 4 + ["single_char"] * 8 + ["card_body"] * 4
    slots = [{"slot_id": f"s02_t{i:02d}", "role_hint": r, "box_pt": [100 + i * 10, 200, 40, 30]} for i, r in enumerate(roles)]
    slots.insert(0, {"slot_id": "s02_tt", "role_hint": "slide_title", "box_pt": [300, 30, 300, 30]})
    contract = {
        "slide_scenes": [
            {"slide": 1, "target_scene": "cover"}, {"slide": 2, "target_scene": scene}, {"slide": 3, "target_scene": "closing"},
        ],
        "slides": [{"slide": 1, "slots": []}, {"slide": 2, "slots": slots}, {"slide": 3, "slots": []}],
    }
    spec = {"slides": {"2": {"slots": {}, "hide_slots": [f"s02_t{i:02d}" for i in range(n_hidden)] + ["s02_tt"]}}}
    return audit_hidden_slots(Package(p.read_bytes()), contract=contract, spec=spec)


def test_page_with_most_content_slots_hidden_is_flagged(tmp_path: Path) -> None:
    """r3_waste P8: 10 of 16 content slots hidden leaves the matrix lines empty -> slots_mostly_hidden with the
    page's swap-slide command; 6 of 16 (a dropped card or two) is fine; transition pages are never judged."""
    hit = _hidden_case(tmp_path, 10)
    assert [i["slide"] for i in hit] == [2] and hit[0]["code"] == "slots_mostly_hidden"
    assert "swap-slide" in hit[0]["fix"] and "--scene timeline_roadmap" in hit[0]["fix"]
    assert not _hidden_case(tmp_path, 6)
    assert not _hidden_case(tmp_path, 12, scene="section_divider")


def test_slots_mostly_hidden_is_scored() -> None:
    from openppt.critic.quality_scorer import _GATE_SCORING

    assert _GATE_SCORING["slots_mostly_hidden"][0] == "scene_structure"


def test_keep_pics_is_a_valid_spec_key() -> None:
    """The gate's "keep_pics" (template picture kept on purpose) must not make rewrite reject the spec."""
    from openppt.rewriter.faithful_rewriter import normalize_rewrite_spec

    spec, _w = normalize_rewrite_spec({"slides": {"2": {"slots": {}, "keep_pics": [1], "headline": "整句结论"}}})
    assert spec["slides"]["2"]["keep_pics"] == [1]


def test_text_wall_fix_does_not_send_details_to_notes() -> None:
    """The spec's "notes" key is accepted but written nowhere: the text-wall fix must not park content there."""
    import inspect

    from openppt.critic import gate_round4

    assert '细节放 \\"notes\\"' not in inspect.getsource(gate_round4.audit_text_wall)

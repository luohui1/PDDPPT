"""Gate round 1, visual side: empty areas from the render (hidden pictures, empty panels, blank pages), the score cap
and the verdict's review_list. Calibration on real renders runs when the sample decks are present."""
from __future__ import annotations

import io
import json
from pathlib import Path
import re
import zipfile
from typing import Any

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt
import pytest

from openppt.critic.gate_checks import detect_empty_areas, run_gate_checks
from openppt.critic.quality_scorer import delivery_verdict, score_presentation
from openppt.ooxml.package import Package

PX = 2.0  # render px per pt (1920 x 1080 for a 960 x 540 pt slide)


# ---------------------------------------------------------------------------------------------------- helpers


def _deck(path: Path, *, panel: bool = True, text_lines: int = 3) -> Path:
    """Cover, one content page (title + optional big filled panel with text in its top part), closing."""
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)
    s1.shapes.add_textbox(Inches(2), Inches(3), Inches(9), Inches(1)).text_frame.text = "封面标题"
    s2 = prs.slides.add_slide(blank)
    tb = s2.shapes.add_textbox(Inches(0.6), Inches(0.3), Inches(8), Inches(0.8))
    r = tb.text_frame.paragraphs[0].add_run()
    r.text, r.font.size = "三项服务覆盖明显提升", Pt(28)
    if panel:
        shp = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.5), Inches(1.8), Inches(10.5), Inches(5.0))
        shp.fill.solid()
        shp.fill.fore_color.rgb = RGBColor(0x86, 0xA4, 0xDA)
        shp.name = "panel"
    body = s2.shapes.add_textbox(Inches(2.0), Inches(2.2), Inches(9.5), Inches(0.5 * text_lines))
    for i in range(text_lines):
        p = body.text_frame.paragraphs[0] if i == 0 else body.text_frame.add_paragraph()
        rr = p.add_run()
        rr.text, rr.font.size = f"第{i + 1}条要点写在卡片里，字号十六磅清楚可读", Pt(16)
    s3 = prs.slides.add_slide(blank)
    s3.shapes.add_textbox(Inches(3), Inches(3), Inches(6), Inches(1)).text_frame.text = "谢谢"
    prs.core_properties.author = ""
    prs.core_properties.last_modified_by = ""
    prs.save(str(path))
    return _strip_thumbnail(path)


def _strip_thumbnail(path: Path) -> Path:
    """python-pptx's default template ships docProps/thumbnail.jpeg, which the privacy audit counts."""
    src = path.read_bytes()
    with zipfile.ZipFile(io.BytesIO(src)) as zin:
        items = [(i, zin.read(i.filename)) for i in zin.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for info, data in items:
            if info.filename == "docProps/thumbnail.jpeg":
                continue
            if info.filename == "_rels/.rels":
                data = re.sub(rb'<Relationship[^>]*thumbnail\.jpeg"[^>]*/>', b"", data)
            zout.writestr(info.filename, data)
    return path


def _glyph_lines(draw: ImageDraw.ImageDraw, x0: float, y0: float, n_lines: int, width_pt: float, pt: float = 16.0,
                 fill: tuple[int, int, int] = (20, 30, 50)) -> None:
    """Draw text-like strokes (one hollow square per character) so the render has glyph edges."""
    for li in range(n_lines):
        y = (y0 + li * pt * 1.6) * PX
        x = x0 * PX
        while x < (x0 + width_pt) * PX:
            s = pt * PX * 0.8
            draw.rectangle([x, y, x + s, y + s], outline=fill, width=3)
            draw.line([x + s * 0.2, y + s * 0.5, x + s * 0.8, y + s * 0.5], fill=fill, width=3)
            x += pt * PX


def _render(dir_: Path, *, panel: bool = True, panel_lines: int = 3) -> Path:
    """slide_001..003.png: slide 2 is white with a title, the panel (filled, bordered) and text in its top part."""
    dir_.mkdir(parents=True, exist_ok=True)
    for n in (1, 3):
        im = Image.new("RGB", (1920, 1080), (255, 255, 255))
        _glyph_lines(ImageDraw.Draw(im), 300, 250, 1, 300, pt=40)
        im.save(dir_ / f"slide_{n:03d}.png")
    im = Image.new("RGB", (1920, 1080), (255, 255, 255))
    d = ImageDraw.Draw(im)
    _glyph_lines(d, 43, 22, 1, 280, pt=28)
    if panel:
        # the deck's panel: (108, 130, 756, 360) pt
        d.rounded_rectangle([108 * PX, 130 * PX, 864 * PX, 490 * PX], radius=12, fill=(134, 164, 218), outline=(60, 90, 150), width=4)
    _glyph_lines(d, 144, 158, panel_lines, 600)
    im.save(dir_ / "slide_002.png")
    return dir_


def _contract(**extra: Any) -> dict[str, Any]:
    return {
        "slide_scenes": [
            {"slide": 1, "target_scene": "cover"},
            {"slide": 2, "target_scene": "pain_points"},
            {"slide": 3, "target_scene": "closing"},
        ],
        **extra,
    }


# ------------------------------------------------------------------------------------------- empty panels / holes


def test_half_empty_panel_is_flagged_with_slide_and_swap_command(tmp_path: Path) -> None:
    pkg = Package(_deck(tmp_path / "d.pptx").read_bytes())
    items, metrics = detect_empty_areas(pkg, _render(tmp_path / "r", panel_lines=3), contract=_contract())
    assert [(i["slide"], i["code"], i["kind"]) for i in items] == [(2, "empty_area", "panel")]
    it = items[0]
    assert "swap-slide" in it["fix"] and "--slide 2 --scene pain_points" in it["fix"]
    assert "槽位" in it["fix"] and it["hole_pct"] >= 10
    assert metrics and metrics[0]["slide"] == 2


def test_filled_panel_passes(tmp_path: Path) -> None:
    pkg = Package(_deck(tmp_path / "d.pptx", text_lines=12).read_bytes())
    items, _m = detect_empty_areas(pkg, _render(tmp_path / "r", panel_lines=12), contract=_contract())
    assert items == []


def test_hidden_content_photo_hole_is_flagged_but_hidden_glow_layer_is_not(tmp_path: Path) -> None:
    pkg = Package(_deck(tmp_path / "d.pptx", panel=False, text_lines=10).read_bytes())
    rd = tmp_path / "r"
    _render(rd, panel=False, panel_lines=10)
    # a big content photo on the right of the assembled page (contract) that the final page no longer has
    hidden = {"slide": 2, "replaceable_pics": [{"pic_idx": 1, "role": "content_photo", "box_pt": [660, 150, 280, 330]}]}
    items, _m = detect_empty_areas(pkg, rd, contract=_contract(slides=[hidden]))
    assert len(items) == 1 and items[0]["kind"] == "vacated"
    assert "pics 里给图位 1" in items[0]["fix"] and "hide_pics" in items[0]["fix"]
    glow = {"slide": 2, "replaceable_pics": [{"pic_idx": 1, "role": "lighting_overlay", "box_pt": [660, 150, 280, 330]}]}
    items2, _m2 = detect_empty_areas(pkg, rd, contract=_contract(slides=[glow]))
    assert items2 == []


def test_transition_pages_are_not_judged_for_emptiness(tmp_path: Path) -> None:
    pkg = Package(_deck(tmp_path / "d.pptx").read_bytes())
    rd = _render(tmp_path / "r", panel_lines=3)
    con = _contract()
    con["slide_scenes"][1]["target_scene"] = "section_divider"
    items, metrics = detect_empty_areas(pkg, rd, contract=con)
    assert items == [] and metrics == []


# ------------------------------------------------------------------------------------- score cap and verdict items


def test_empty_area_caps_score_below_gate_and_verdict_lists_the_fix(tmp_path: Path) -> None:
    deck = _deck(tmp_path / "d.pptx")
    rd = _render(tmp_path / "r", panel_lines=3)
    evidence: dict[str, Any] = {}
    q = score_presentation(deck, audit_report=evidence, contract=_contract(), render_dir=rd)
    assert q["score"] < 8.0 and q["pass_gate"] is False
    assert any(c["cap"] <= 7.5 for c in q["triggered_caps"])
    v = delivery_verdict({"audit": evidence, "quality_score": q, "rendered_visual_qa": {"rendered_slides": 3}}, render_dir=rd)
    assert v["state"] == "visual_review_required"
    assert "empty_area@S02" in v["blocking_reasons"]
    rows = [r for r in v["review_list"] if r["code"] == "empty_area"]
    assert rows and rows[0]["slide"] == 2 and "swap-slide" in rows[0]["fix"]
    assert "review_list" in v["next_step"]


def test_every_review_item_carries_a_fix(tmp_path: Path) -> None:
    res = {
        "audit": {
            "layout_warnings": [{"slide": 4, "type": "picture_occludes_text", "detail": "第 4 页图片压字"}],
            "contrast_issues": [{"slide": 5, "text": "浅灰小字", "ratio": 2.1}],
            "overflow_issues": [{"slide": 6, "text_preview": "很长的一段话"}],
            "hard_list": [],
        },
        "quality_score": {"pass_gate": True, "score": 9.0},
        "rendered_visual_qa": {"rendered_slides": 6},
    }
    v = delivery_verdict(res, render_dir="x")
    assert v["state"] == "visual_review_required"
    assert {r["code"] for r in v["review_list"]} == {"picture_occludes_text", "low_contrast_text", "text_overflow"}
    assert all(r["fix"] for r in v["review_list"])


def test_gate_checks_fail_soft_without_render(tmp_path: Path) -> None:
    pkg = Package(_deck(tmp_path / "d.pptx").read_bytes())
    out = run_gate_checks(pkg, contract=_contract(), render_dir=None)
    assert "empty_area" not in out["metrics"] and not out.get("errors")


# ------------------------------------------------------------------------------- calibration on real sample renders

# tests/fixtures/gate_calibration/<name>: the four calibration decks of round 1, made portable. deck.pptx is the final
# deck with media / fonts / embeddings replaced by 2x2 stand-ins (the gate reads XML only); contract.json and spec.json
# keep the keys the gate reads; slides_png/ holds the content-slide renders at the 480 px width the occupancy grid
# analyses, 256-colour palette (outcomes checked identical to the full-size PowerPoint renders when the fixtures were
# made).
_FIXTURES = Path(__file__).parent / "fixtures" / "gate_calibration"
_CAL = {
    # name: slides that must be flagged (None: no slide may be flagged)
    "good_case1": None,
    # round 3: its two S08 cards hold text in their top half only (the r2 SaaS S06 judge's "卡片下方约一半空白")
    "good_case2": {8},
    "poor_t4": {3, 5, 6, 9},
    "poor_case3": {4, 6},
}


def _fixture(name: str) -> tuple[Package, dict[str, Any], Path, dict[str, Any] | None]:
    d = _FIXTURES / name
    spec_p = d / "spec.json"
    return (
        Package((d / "deck.pptx").read_bytes()),
        json.loads((d / "contract.json").read_text(encoding="utf-8")),
        d / "slides_png",
        json.loads(spec_p.read_text(encoding="utf-8")) if spec_p.is_file() else None,
    )


@pytest.mark.parametrize("name", sorted(_CAL))
def test_empty_area_calibration_on_real_renders(name: str) -> None:
    pkg, contract, rd, _spec = _fixture(name)
    must = _CAL[name]
    items, _m = detect_empty_areas(pkg, rd, contract=contract)
    flagged = {i["slide"] for i in items}
    if must:
        assert must <= flagged, (name, flagged)
    else:
        assert flagged == set(), (name, flagged)

"""Banner / strip content photos: never demanded as images, but listed in pic_guide["decor_banners"] and hideable."""
from __future__ import annotations

import copy
import io
import json
from pathlib import Path
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image
from pptx import Presentation
from pptx.util import Pt
import pytest

from openppt.ooxml.package import P_NS
from openppt.rewriter.faithful_rewriter import rewrite_deck_in_place
from openppt.rewriter.slot_contract import build_spec_template, extract_slot_contract

BANNER_IDX = 0  # 800x96pt horizontal donor banner (aspect ~8.3)
STRIP_IDX = 1  # 56x400pt vertical donor strip (aspect ~0.14)
PHOTO_IDX = 2  # 320x220pt ordinary content photo


def _photo(seed: int, w: int = 280, h: int = 160) -> io.BytesIO:
    rng = np.random.default_rng(seed)
    buf = io.BytesIO()
    Image.fromarray(rng.integers(20, 235, size=(h, w, 3), dtype=np.uint8)).save(buf, format="JPEG", quality=92)
    buf.seek(0)
    return buf


def _textbox(slide, x: float, y: float, w: float, h: float, text: str, size: float) -> None:
    shp = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(w), Pt(h))
    shp.text_frame.text = text
    shp.text_frame.paragraphs[0].runs[0].font.size = Pt(size)


@pytest.fixture()
def banner_deck(tmp_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Pt(960)
    prs.slide_height = Pt(540)
    blank = prs.slide_layouts[6]

    s1 = prs.slides.add_slide(blank)
    _textbox(s1, 60, 180, 500, 70, "研究汇报封面", 44)

    s2 = prs.slides.add_slide(blank)
    _textbox(s2, 60, 30, 300, 42, "研究背景", 28)
    pic = s2.shapes.add_picture(_photo(1, 800, 100), Pt(70), Pt(110), Pt(800), Pt(96))
    pic.name = "DonorBanner"
    pic = s2.shapes.add_picture(_photo(2, 60, 400), Pt(880), Pt(110), Pt(56), Pt(400))
    pic.name = "DonorStrip"
    pic = s2.shapes.add_picture(_photo(3), Pt(80), Pt(240), Pt(320), Pt(220))
    pic.name = "ContentPhoto"
    _textbox(s2, 450, 260, 400, 60, "这里是正文内容说明文字", 16)

    s3 = prs.slides.add_slide(blank)
    _textbox(s3, 240, 210, 480, 80, "感谢聆听", 48)

    out = tmp_path / "banner_deck.pptx"
    prs.save(out)
    return out


def _pic_names(pptx_path: Path, slide_no: int) -> set[str]:
    with zipfile.ZipFile(str(pptx_path), "r") as zf:
        root = ET.fromstring(zf.read(f"ppt/slides/slide{slide_no}.xml"))
    return {
        nv.get("name") or ""
        for pic in root.iter(f"{{{P_NS}}}pic")
        for nv in pic.iter(f"{{{P_NS}}}cNvPr")
    }


def test_banner_and_strip_are_listed_in_decor_banners_not_demanded(banner_deck: Path) -> None:
    contract = extract_slot_contract(banner_deck)
    pics = {p["pic_idx"]: p for p in contract["slides"][1]["replaceable_pics"]}
    # Precondition: all three are content photos; two of them have banner / strip aspect ratios.
    assert [pics[i]["role"] for i in (BANNER_IDX, STRIP_IDX, PHOTO_IDX)] == ["content_photo"] * 3
    assert pics[BANNER_IDX]["aspect"] >= 6.0
    assert 0.0 < pics[STRIP_IDX]["aspect"] <= 1.0 / 6.0

    spec_tpl = build_spec_template(contract)
    sl2 = spec_tpl["slides"]["2"]

    # Only the ordinary photo is a fill slot; banners are not demanded and not hidden by default.
    assert set(sl2["pics"]) == {str(PHOTO_IDX)}
    assert BANNER_IDX not in sl2.get("hide_pics", [])
    assert STRIP_IDX not in sl2.get("hide_pics", [])
    demanded = {(rv["slide"], rv["pic_idx"]) for rv in spec_tpl["required_visuals"]}
    assert (2, BANNER_IDX) not in demanded and (2, STRIP_IDX) not in demanded
    assert (2, PHOTO_IDX) in demanded

    banners = sl2["pic_guide"]["decor_banners"]
    assert set(banners) == {str(BANNER_IDX), str(STRIP_IDX)}
    for idx in (BANNER_IDX, STRIP_IDX):
        note = banners[str(idx)]
        assert note.startswith("横幅装饰图（默认保留，不用填图）")
        assert f"把序号 {idx} 加入 hide_pics" in note

    # Slides without banners carry no decor_banners entry; the template stays JSON-serialisable.
    for s_key in ("1", "3"):
        assert "decor_banners" not in (spec_tpl["slides"][s_key].get("pic_guide") or {})
    json.dumps(spec_tpl, ensure_ascii=False)


def test_banner_already_hidden_by_default_is_not_listed(banner_deck: Path) -> None:
    contract = extract_slot_contract(banner_deck)
    contract = copy.deepcopy(contract)
    # The banner doubles as the ordinary photo's backing frame: it is hidden together with the photo by default,
    # so a "keep by default" note would be wrong.
    for p in contract["slides"][1]["replaceable_pics"]:
        if p["pic_idx"] == PHOTO_IDX:
            p["is_cutout_sticker"] = True
            p["backing_pic_indices"] = [BANNER_IDX]

    sl2 = build_spec_template(contract)["slides"]["2"]
    assert BANNER_IDX in sl2["hide_pics"]
    assert set(sl2["pic_guide"]["decor_banners"]) == {str(STRIP_IDX)}


@pytest.mark.parametrize(
    ("hide", "gone"),
    [
        ([], set()),
        ([BANNER_IDX], {"DonorBanner"}),
        ([BANNER_IDX, STRIP_IDX], {"DonorBanner", "DonorStrip"}),
    ],
)
def test_hide_pics_really_removes_decor_banners_in_rewrite(
    banner_deck: Path, tmp_path: Path, hide: list[int], gone: set[str]
) -> None:
    contract = extract_slot_contract(banner_deck)
    sl2_tpl = build_spec_template(contract)["slides"]["2"]
    # The filler copies the indices from pic_guide["decor_banners"] into hide_pics.
    assert {str(i) for i in hide} <= set(sl2_tpl["pic_guide"]["decor_banners"])

    out = tmp_path / f"out_{'_'.join(map(str, hide)) or 'keep'}.pptx"
    rewrite_deck_in_place(
        banner_deck,
        {"allow_visual_warnings": True, "slides": {"2": {"hide_pics": list(hide)}}},
        out_pptx=out,
    )

    before = _pic_names(banner_deck, 2)
    after = _pic_names(out, 2)
    assert {"DonorBanner", "DonorStrip", "ContentPhoto"} <= before
    assert after.isdisjoint(gone)
    assert (before - gone) <= after
    assert "ContentPhoto" in after

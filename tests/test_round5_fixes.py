"""Round-5 fixes found by the snap5 acceptance decks (r5_tea / r5_waste2 / r5_load)."""

from __future__ import annotations

import io

import numpy as np
from lxml import etree as ET
from PIL import Image, ImageDraw

import openppt.cli  # noqa: F401 - import order: cli before scene_bank
from openppt.critic.placeholder_art import is_placeholder_art
from openppt.rewriter.emblem import blob_digest, strip_layout_marks, wordmark_like
from openppt.rewriter.faithful_rewriter import _shift_shape_world_pt

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _png(im: Image.Image) -> bytes:
    buf = io.BytesIO()
    im.save(buf, format="PNG")
    return buf.getvalue()


def _silhouette() -> bytes:
    im = Image.new("RGBA", (480, 320), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.ellipse((190, 60, 290, 160), fill=(140, 154, 174, 255))
    d.ellipse((130, 180, 350, 420), fill=(140, 154, 174, 255))
    return _png(im)


def test_grey_silhouette_is_placeholder_art() -> None:
    assert is_placeholder_art(_silhouette())


def test_photo_document_and_plain_block_are_not_placeholder_art() -> None:
    rng = np.random.default_rng(0)
    photo = Image.fromarray(rng.integers(0, 255, (240, 320, 3), dtype=np.uint8))
    assert not is_placeholder_art(_png(photo))
    doc = Image.new("RGB", (226, 320), (255, 255, 255))
    d = ImageDraw.Draw(doc)
    for y in range(20, 300, 9):  # lines of small grey text on white paper
        for x in range(14, 210, 6):
            d.rectangle((x, y, x + 3, y + 4), fill=(110, 110, 110))
    assert not is_placeholder_art(_png(doc))
    block = Image.new("RGB", (300, 200), (150, 160, 175))  # one flat grey rectangle: no shape, no placeholder
    assert not is_placeholder_art(_png(block))
    assert not is_placeholder_art(b"")


def _group_with_box(cx: int) -> tuple[ET._Element, ET._Element]:
    grp = ET.fromstring(
        f'<p:grpSp xmlns:p="{P_NS}" xmlns:a="{A_NS}"><p:nvGrpSpPr/><p:grpSpPr><a:xfrm>'
        '<a:off x="0" y="0"/><a:ext cx="1270000" cy="1270000"/>'
        '<a:chOff x="0" y="0"/><a:chExt cx="12700" cy="12700"/></a:xfrm></p:grpSpPr>'
        f'<p:sp><p:spPr><a:xfrm><a:off x="100" y="100"/><a:ext cx="{cx}" cy="{cx}"/></a:xfrm></p:spPr></p:sp>'
        "</p:grpSp>"
    )
    return grp, grp.find(f"{{{P_NS}}}sp")


def test_one_point_floor_is_in_group_child_units() -> None:
    # child units are 100x finer than the slide: a raw 12700 floor would make the badge 100 pt wide
    _grp, sp = _group_with_box(150)
    _shift_shape_world_pt(sp, dw=-0.5)
    ext = sp.find(f".//{{{A_NS}}}ext")
    assert int(ext.get("cx")) <= 200  # stays about 1.5 pt, never jumps to 12700 child units
    assert ext.get("cy") == "150"  # untouched axis keeps its size


def _wordmark() -> bytes:
    im = Image.new("RGBA", (600, 160), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    for i in range(5):  # five glyph blocks of one ink, a wide strip
        x = 20 + i * 115
        d.rectangle((x, 40, x + 20, 120), fill=(30, 110, 60, 255))
        d.rectangle((x, 40, x + 80, 58), fill=(30, 110, 60, 255))
        d.rectangle((x + 60, 70, x + 80, 120), fill=(30, 110, 60, 255))
    return _png(im)


def test_layout_wordmark_is_stripped_on_emblem_hide() -> None:
    blob = _wordmark()
    assert wordmark_like(blob)
    layout = (
        f'<p:sldLayout xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}"><p:cSld><p:spTree>'
        '<p:nvGrpSpPr/><p:grpSpPr/>'
        '<p:pic><p:nvPicPr><p:cNvPr id="5" name="logo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
        '<p:blipFill><a:blip r:embed="rId3"/></p:blipFill>'
        '<p:spPr><a:xfrm><a:off x="9842500" y="203200"/><a:ext cx="1739900" cy="1219200"/></a:xfrm></p:spPr></p:pic>'
        "</p:spTree></p:cSld></p:sldLayout>"
    ).encode()
    rels = (
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
        'Target="../media/image3.png"/></Relationships>'
    ).encode()
    zmap = {
        "ppt/slideLayouts/slideLayout2.xml": layout,
        "ppt/slideLayouts/_rels/slideLayout2.xml.rels": rels,
        "ppt/media/image3.png": blob,
    }
    assert strip_layout_marks(zmap, (960.0, 540.0), {blob_digest(blob)}) == 1
    assert b"<p:pic" not in zmap["ppt/slideLayouts/slideLayout2.xml"]
    # a digest that is not the running mark leaves the layout alone
    zmap["ppt/slideLayouts/slideLayout2.xml"] = layout
    assert strip_layout_marks(zmap, (960.0, 540.0), {"deadbeef"}) == 0

"""PowerPoint refuses two well-formed constructs found in outside-model test decks: an ink block whose part is gone,
and text in a numeric chart cache. Both are healed on the finished package and reported by Package.validate."""
from __future__ import annotations

import io
import zipfile

from lxml import etree as ET

import openppt.cli  # noqa: F401  (import order: avoids the scene_bank circular import)
from openppt.ooxml.package import Package
from openppt.ooxml.pp_blockers import heal_powerpoint_blockers
from openppt.rewriter.faithful_rewriter import _update_chart_cache

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"

INK = (
    f'<mc:AlternateContent xmlns:mc="{MC}" xmlns:p14="{P14}"><mc:Choice Requires="p14">'
    '<p:contentPart p14:bwMode="auto"{rid}><p14:nvContentPartPr><p14:cNvPr id="9" name="墨迹 8"/><p14:cNvContentPartPr/>'
    '<p14:nvPr/></p14:nvContentPartPr><p14:xfrm><a:off x="1" y="1"/><a:ext cx="149" cy="277"/></p14:xfrm></p:contentPart>'
    '</mc:Choice><mc:Fallback xmlns=""><p:pic><p:nvPicPr><p:cNvPr id="9" name="墨迹 8"/></p:nvPicPr><p:blipFill>'
    '<a:blip r:embed="rId3"/></p:blipFill><p:spPr><a:xfrm><a:off x="1" y="1"/><a:ext cx="149" cy="277"/></a:xfrm>'
    '<a:prstGeom prst="rect"/></p:spPr></p:pic></mc:Fallback></mc:AlternateContent>'
)


def _slide(body: str) -> bytes:
    return (
        f'<p:sld xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>'
        f'<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{body}'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="t"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/>'
        '<a:p><a:r><a:t>keep</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:sld>'
    ).encode("utf-8")


RELS = (
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
    'Target="../media/i.png"/>{extra}</Relationships>'
)


def test_dead_ink_block_is_dropped_whole_and_live_ink_is_kept():
    zmap = {
        "ppt/slides/slide1.xml": _slide(INK.format(rid="")),
        "ppt/slides/_rels/slide1.xml.rels": RELS.format(extra="").encode(),
        "ppt/slides/slide2.xml": _slide(INK.format(rid=' r:id="rId9"')),
        "ppt/slides/_rels/slide2.xml.rels": RELS.format(
            extra='<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2011/relationships/inkml" '
            'Target="../ink/ink1.xml"/>'
        ).encode(),
        "ppt/ink/ink1.xml": b"<inkml/>",
        "ppt/media/i.png": b"png",
    }
    out = heal_powerpoint_blockers(zmap)
    assert out["ink_blocks_dropped"] == 1
    s1 = zmap["ppt/slides/slide1.xml"].decode()
    assert "contentPart" not in s1 and "墨迹" not in s1 and "keep" in s1  # fallback picture is not promoted
    assert "contentPart" in zmap["ppt/slides/slide2.xml"].decode()


def _chart(cat_cache: str) -> bytes:
    return (
        f'<c:chartSpace xmlns:c="{C}"><c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:order val="0"/>'
        f'<c:cat><c:numRef><c:f>Sheet1!$A$2:$A$4</c:f><c:numCache><c:formatCode>General</c:formatCode>{cat_cache}'
        '</c:numCache></c:numRef></c:cat><c:val><c:numRef><c:f>Sheet1!$B$2:$B$4</c:f><c:numCache>'
        '<c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt>'
        '<c:pt idx="1"><c:v>abc</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea>'
        "</c:chart></c:chartSpace>"
    ).encode("utf-8")


def test_text_categories_in_a_numeric_cache_become_a_string_cache():
    zmap = {
        "ppt/charts/chart1.xml": _chart(
            '<c:ptCount val="2"/><c:pt idx="0"><c:v>2025E</c:v></c:pt><c:pt idx="1"><c:v>2026E</c:v></c:pt>'
        ),
        "ppt/charts/chart2.xml": _chart(
            '<c:ptCount val="2"/><c:pt idx="0"><c:v>2025</c:v></c:pt><c:pt idx="1"><c:v>2026</c:v></c:pt>'
        ),
    }
    out = heal_powerpoint_blockers(zmap)
    assert out["category_caches_to_text"] == 1
    assert out["text_value_points_dropped"] == 2  # one text value point per chart
    root = ET.fromstring(zmap["ppt/charts/chart1.xml"])
    cat = root.find(f".//{{{C}}}cat")
    assert cat.find(f"{{{C}}}strRef/{{{C}}}strCache") is not None and cat.find(f"{{{C}}}numRef") is None
    assert [v.text for v in cat.iter(f"{{{C}}}v")] == ["2025E", "2026E"]
    assert cat.findtext(f"{{{C}}}strRef/{{{C}}}f") == "Sheet1!$A$2:$A$4"
    numeric = ET.fromstring(zmap["ppt/charts/chart2.xml"]).find(f".//{{{C}}}cat")
    assert numeric.find(f"{{{C}}}numRef") is not None  # all-number years stay numeric


def test_chart_writer_never_puts_text_labels_into_a_numeric_cache():
    root = ET.fromstring(_chart('<c:ptCount val="1"/><c:pt idx="0"><c:v>2024</c:v></c:pt>'))
    cat = root.find(f".//{{{C}}}cat")
    _update_chart_cache(cat, ["2025E", "2026E", "2027E"], is_numeric=False)
    assert cat.find(f"{{{C}}}numRef") is None
    assert [v.text for v in cat.iter(f"{{{C}}}v")] == ["2025E", "2026E", "2027E"]
    cat2 = ET.fromstring(_chart('<c:ptCount val="1"/><c:pt idx="0"><c:v>2024</c:v></c:pt>')).find(f".//{{{C}}}cat")
    _update_chart_cache(cat2, [2025, 2026], is_numeric=False)
    assert cat2.find(f"{{{C}}}numRef") is not None


def _pptx(parts: dict[str, bytes]) -> bytes:
    ct = (
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="png" ContentType="image/png"/></Types>'
    )
    base = {
        "[Content_Types].xml": ct.encode(),
        "ppt/presentation.xml": f'<p:presentation xmlns:p="{P}"/>'.encode(),
    }
    base.update(parts)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for k, v in base.items():
            z.writestr(k, v)
    return buf.getvalue()


def test_validate_reports_both_blockers():
    data = _pptx(
        {
            "ppt/slides/slide1.xml": _slide(INK.format(rid="")),
            "ppt/slides/_rels/slide1.xml.rels": RELS.format(extra="").encode(),
            "ppt/media/i.png": b"png",
            "ppt/charts/chart1.xml": _chart('<c:ptCount val="1"/><c:pt idx="0"><c:v>Q1</c:v></c:pt>'),
        }
    )
    codes = {e["code"] for e in Package(data).validate()}
    assert {"CONTENT_PART_UNBOUND", "CHART_CACHE_NOT_NUMERIC"} <= codes

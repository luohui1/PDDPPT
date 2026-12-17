"""Offline regression tests for donor residue elimination, Craft Motifs, and visual-truth critic."""
from __future__ import annotations

import io
import json
from pathlib import Path
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image, ImageDraw, ImageFilter

from openppt.critic.auditor import audit_and_repair_package
from openppt.ooxml.package import A_NS, C_NS, EMU, NS, P_NS, R_NS, Package
from openppt.palettes import get_palette, oklab_distance
from openppt.rewriter.faithful_rewriter import rewrite_deck_in_place
from openppt.rewriter.slot_contract import extract_slot_contract
from openppt.visuals.visual_constraints import audit_visual_submission, compile_visual_constraints

CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
SLIDE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
LAYOUT_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
MASTER_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
THEME_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
IMAGE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
CHART_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
OFFICEDOC_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"


def _png_bytes(img: Image.Image) -> bytes:
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def _make_highway_scene_png(w: int = 360, h: int = 200) -> bytes:
    """Create a realistic photographic-like highway + city skyline scene PNG."""
    img = Image.new("RGB", (w, h), (10, 18, 32))
    drw = ImageDraw.Draw(img)
    # Twilight sky band + distant hills
    for y in range(h // 2):
        shade = int(12 + (y / max(1, h // 2)) * 34)
        drw.line([(0, y), (w, y)], fill=(shade, shade + 10, shade + 28))
    # City skyline buildings with bright lit windows
    b_colors = [(22, 32, 48), (18, 28, 42), (30, 42, 60), (26, 36, 52)]
    for bx in range(10, w - 20, 28):
        bh = 25 + ((bx * 37) % 55)
        by0 = h // 2 - bh
        drw.rectangle([bx, by0, bx + 22, h // 2], fill=b_colors[(bx // 28) % len(b_colors)])
        for wy in range(by0 + 5, h // 2 - 4, 8):
            for wx in range(bx + 4, bx + 19, 6):
                win_c = (250, 210, 110) if ((wx + wy) % 3) else (120, 220, 250)
                drw.rectangle([wx, wy, wx + 3, wy + 4], fill=win_c)
    # Asphalt highway & green trees along roadside
    drw.polygon([(0, h), (w // 2 - 35, h // 2), (w // 2 + 35, h // 2), (w, h)], fill=(48, 52, 58))
    drw.polygon([(0, h // 2), (w // 2 - 35, h // 2), (0, h)], fill=(28, 72, 44))
    drw.polygon([(w, h // 2), (w // 2 + 35, h // 2), (w, h)], fill=(26, 68, 42))
    # Crisp dashed road lines and red/amber car tail-lights
    for step in range(8):
        t0 = step / 8.0
        t1 = (step + 0.55) / 8.0
        y0 = int(h // 2 + t0 * (h // 2))
        y1 = int(h // 2 + t1 * (h // 2))
        drw.line([(w // 2, y0), (w // 2, y1)], fill=(248, 210, 72), width=3)
    drw.line([(w // 2 - 30, h // 2 + 4), (18, h)], fill=(235, 240, 245), width=2)
    drw.line([(w // 2 + 30, h // 2 + 4), (w - 18, h)], fill=(235, 240, 245), width=2)
    for cx, cy in ((w // 2 - 18, int(h * 0.72)), (w // 2 + 28, int(h * 0.80))):
        drw.rectangle([cx - 8, cy - 4, cx + 8, cy + 4], fill=(215, 42, 48))
        drw.ellipse([cx - 12, cy - 2, cx - 6, cy + 4], fill=(255, 195, 70))
    return _png_bytes(img)


def _make_abstract_stage_bg_png(w: int = 360, h: int = 200) -> bytes:
    """Create a smooth low-edge-variance abstract radial aura stage background PNG."""
    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    nx = (xx - w * 0.65) / (w * 0.45)
    ny = (yy - h * 0.35) / (h * 0.45)
    glow = np.exp(-(nx * nx + ny * ny) * 1.4)
    arr = np.zeros((h, w, 3), dtype=np.uint8)
    arr[..., 0] = np.clip(6 + glow * 26, 0, 255).astype(np.uint8)
    arr[..., 1] = np.clip(14 + glow * 64, 0, 255).astype(np.uint8)
    arr[..., 2] = np.clip(32 + glow * 95, 0, 255).astype(np.uint8)
    return _png_bytes(Image.fromarray(arr))


def _make_smooth_glow_overlay_png(w: int = 180, h: int = 180) -> bytes:
    """Create a soft transparent radial glow flare PNG (lighting_overlay)."""
    yy, xx = np.mgrid[0:h, 0:w].astype(np.float32)
    nx = (xx - w * 0.5) / (w * 0.28)
    ny = (yy - h * 0.5) / (h * 0.28)
    g = np.exp(-(nx * nx + ny * ny))
    rgba = np.zeros((h, w, 4), dtype=np.uint8)
    rgba[..., 0] = np.clip(45 + g * 180, 0, 255).astype(np.uint8)
    rgba[..., 1] = np.clip(180 + g * 70, 0, 255).astype(np.uint8)
    rgba[..., 2] = 255
    rgba[..., 3] = np.clip(g * 190, 0, 255).astype(np.uint8)
    return _png_bytes(Image.fromarray(rgba))


def _make_machine_cutout_png(w: int = 220, h: int = 220) -> bytes:
    """Create a multi-hue industrial machine cutout with transparent margins (cutout_subject_photo)."""
    img = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    drw = ImageDraw.Draw(img)
    # Metallic chassis + green industrial machine housing + hazard bands + mechanical gears
    drw.rounded_rectangle([38, 42, 182, 178], radius=14, fill=(32, 138, 74, 255), outline=(18, 56, 36, 255), width=3)
    drw.rectangle([48, 54, 172, 92], fill=(205, 214, 224, 255))
    drw.rectangle([52, 98, 136, 152], fill=(38, 46, 56, 255))
    drw.ellipse([140, 102, 176, 138], fill=(224, 165, 34, 255), outline=(90, 52, 12, 255), width=2)
    for sx in range(56, 132, 14):
        drw.line([(sx, 102), (sx + 8, 148)], fill=(120, 210, 140, 255), width=3)
        drw.rectangle([sx, 58, sx + 7, 86], fill=(42, 118, 188, 255))
    drw.rectangle([62, 156, 158, 172], fill=(220, 58, 48, 255))
    return _png_bytes(img)


def _make_clean_ui_screenshot_png(w: int = 480, h: int = 300) -> bytes:
    """Create a realistic crisp light-mode SaaS dashboard screenshot PNG."""
    img = Image.new("RGB", (w, h), (248, 250, 252))
    drw = ImageDraw.Draw(img)
    # Dark slate header + sidebar + bright blue cards and chart bars
    drw.rectangle([0, 0, w, 36], fill=(15, 23, 42))
    drw.rectangle([0, 36, 92, h], fill=(241, 245, 249))
    for sy in range(52, 190, 26):
        drw.rounded_rectangle([10, sy, 82, sy + 16], radius=4, fill=(37, 99, 235) if sy == 52 else (203, 213, 225))
    for ci, (cx0, col) in enumerate([(108, (37, 99, 235)), (232, (13, 148, 136)), (356, (217, 119, 6))]):
        drw.rounded_rectangle([cx0, 50, cx0 + 110, 116], radius=6, fill=(255, 255, 255), outline=(203, 213, 225), width=2)
        drw.rectangle([cx0 + 10, 62, cx0 + 54, 74], fill=col)
        drw.rectangle([cx0 + 10, 84, cx0 + 96, 96], fill=(15, 23, 42))
    drw.rounded_rectangle([108, 130, w - 14, h - 16], radius=8, fill=(255, 255, 255), outline=(203, 213, 225), width=2)
    for bi in range(8):
        bx = 128 + bi * 40
        bh = 30 + (bi * 17) % 85
        drw.rectangle([bx, h - 30 - bh, bx + 24, h - 30], fill=(37, 99, 235) if bi % 2 == 0 else (14, 165, 233))
    return _png_bytes(img)


def _sp_xml(
    sp_id: int,
    name: str,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
    text: str,
    *,
    font_pt: float = 16.0,
    color_hex: str = "FFFFFF",
    fill_hex: str | None = None,
    bold: bool = False,
) -> ET._Element:
    x_e = round(x_pt / 72.0 * EMU)
    y_e = round(y_pt / 72.0 * EMU)
    w_e = round(w_pt / 72.0 * EMU)
    h_e = round(h_pt / 72.0 * EMU)
    fill_xml = (
        f'<a:solidFill><a:srgbClr val="{fill_hex}"/></a:solidFill>'
        if fill_hex
        else "<a:noFill/>"
    )
    b_attr = ' b="1"' if bold else ""
    return ET.fromstring(
        f"""<p:sp xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvSpPr>
            <p:cNvPr id="{sp_id}" name="{name}"/>
            <p:cNvSpPr/>
            <p:nvPr/>
          </p:nvSpPr>
          <p:spPr>
            <a:xfrm><a:off x="{x_e}" y="{y_e}"/><a:ext cx="{w_e}" cy="{h_e}"/></a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
            {fill_xml}
          </p:spPr>
          <p:txBody>
            <a:bodyPr wrap="square" rtlCol="0"/>
            <a:lstStyle/>
            <a:p>
              <a:r>
                <a:rPr lang="en-US" sz="{round(font_pt * 100)}"{b_attr}>
                  <a:solidFill><a:srgbClr val="{color_hex}"/></a:solidFill>
                  <a:latin typeface="Calibri"/>
                </a:rPr>
                <a:t>{text}</a:t>
              </a:r>
            </a:p>
          </p:txBody>
        </p:sp>"""
    )


def _pic_xml(
    sp_id: int,
    name: str,
    rid: str,
    x_pt: float,
    y_pt: float,
    w_pt: float,
    h_pt: float,
) -> ET._Element:
    x_e = round(x_pt / 72.0 * EMU)
    y_e = round(y_pt / 72.0 * EMU)
    w_e = round(w_pt / 72.0 * EMU)
    h_e = round(h_pt / 72.0 * EMU)
    return ET.fromstring(
        f"""<p:pic xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
          <p:nvPicPr>
            <p:cNvPr id="{sp_id}" name="{name}"/>
            <p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>
            <p:nvPr/>
          </p:nvPicPr>
          <p:blipFill>
            <a:blip r:embed="{rid}"/>
            <a:stretch><a:fillRect/></a:stretch>
          </p:blipFill>
          <p:spPr>
            <a:xfrm><a:off x="{x_e}" y="{y_e}"/><a:ext cx="{w_e}" cy="{h_e}"/></a:xfrm>
            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          </p:spPr>
        </p:pic>"""
    )


def _chart_frame_xml(sp_id: int, name: str, rid: str, x_pt: float, y_pt: float, w_pt: float, h_pt: float) -> ET._Element:
    x_e = round(x_pt / 72.0 * EMU)
    y_e = round(y_pt / 72.0 * EMU)
    w_e = round(w_pt / 72.0 * EMU)
    h_e = round(h_pt / 72.0 * EMU)
    return ET.fromstring(
        f"""<p:graphicFrame xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}" xmlns:c="{C_NS}">
          <p:nvGraphicFramePr>
            <p:cNvPr id="{sp_id}" name="{name}"/>
            <p:cNvGraphicFramePr/>
            <p:nvPr/>
          </p:nvGraphicFramePr>
          <p:xfrm><a:off x="{x_e}" y="{y_e}"/><a:ext cx="{w_e}" cy="{h_e}"/></p:xfrm>
          <a:graphic>
            <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">
              <c:chart r:id="{rid}"/>
            </a:graphicData>
          </a:graphic>
        </p:graphicFrame>"""
    )


def _collapsed_bar_chart_xml(series_hexes: tuple[str, ...] = ("7C3AED", "7F3CF0", "7634E4")) -> bytes:
    ser_blocks = []
    for idx, hx in enumerate(series_hexes):
        v1 = 18 + idx * 9
        v2 = 34 + idx * 7
        ser_blocks.append(
            f"""<c:ser>
              <c:idx val="{idx}"/>
              <c:order val="{idx}"/>
              <c:tx><c:strRef><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Series {idx + 1}</c:v></c:pt></c:strCache></c:strRef></c:tx>
              <c:spPr>
                <a:solidFill><a:srgbClr val="{hx}"/></a:solidFill>
              </c:spPr>
              <c:cat><c:strRef><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt></c:strCache></c:strRef></c:cat>
              <c:val><c:numRef><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="2"/><c:pt idx="0"><c:v>{v1}</c:v></c:pt><c:pt idx="1"><c:v>{v2}</c:v></c:pt></c:numCache></c:numRef></c:val>
            </c:ser>"""
        )
    xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <c:chartSpace xmlns:c="{C_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
      <c:chart>
        <c:plotArea>
          <c:layout/>
          <c:barChart>
            <c:barDir val="col"/>
            <c:grouping val="clustered"/>
            {"".join(ser_blocks)}
            <c:axId val="1001"/>
            <c:axId val="1002"/>
          </c:barChart>
          <c:catAx>
            <c:axId val="1001"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="1002"/>
          </c:catAx>
          <c:valAx>
            <c:axId val="1002"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1001"/>
          </c:valAx>
        </c:plotArea>
      </c:chart>
    </c:chartSpace>"""
    return xml.encode("utf-8")


def _build_slide_xml(shapes: list[ET._Element], *, bg_rid: str | None = None, solid_bg_hex: str | None = None) -> bytes:
    bg_block = ""
    if bg_rid:
        bg_block = (
            f'<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1">'
            f'<a:blip r:embed="{bg_rid}"/><a:stretch><a:fillRect/></a:stretch>'
            f"</a:blipFill><a:effectLst/></p:bgPr></p:bg>"
        )
    elif solid_bg_hex:
        bg_block = (
            f'<p:bg><p:bgPr><a:solidFill><a:srgbClr val="{solid_bg_hex}"/></a:solidFill>'
            f"<a:effectLst/></p:bgPr></p:bg>"
        )
    root = ET.fromstring(
        f"""<p:sld xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
          <p:cSld>
            {bg_block}
            <p:spTree>
              <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
              <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
            </p:spTree>
          </p:cSld>
          <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
        </p:sld>"""
    )
    sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree is not None
    for el in shapes:
        sp_tree.append(el)
    return ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")


def _rels_xml(entries: list[tuple[str, str, str]]) -> bytes:
    items = "".join(f'<Relationship Id="{rid}" Type="{rtype}" Target="{tgt}"/>' for rid, rtype, tgt in entries)
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{PKG_REL_NS}">{items}</Relationships>'.encode("utf-8")


def _build_synthetic_donor_pptx(
    dest: Path,
    *,
    inherit_layout_domain_bg: bool = False,
    include_chart_and_clash: bool = False,
) -> Path:
    """Create a synthetic multi-slide OOXML donor deck exercising backgrounds, cutouts, flares, charts, and clusters."""
    highway_png = _make_highway_scene_png()
    aurora_png = _make_abstract_stage_bg_png()
    glow_png = _make_smooth_glow_overlay_png()
    machine_png = _make_machine_cutout_png()

    theme_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <a:theme xmlns:a="{A_NS}" name="SyntheticTheme">
      <a:themeElements>
        <a:clrScheme name="Default">
          <a:dk1><a:srgbClr val="0F172A"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
          <a:dk2><a:srgbClr val="1E293B"/></a:dk2><a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>
          <a:accent1><a:srgbClr val="0284C7"/></a:accent1><a:accent2><a:srgbClr val="0D9488"/></a:accent2>
          <a:accent3><a:srgbClr val="D97706"/></a:accent3><a:accent4><a:srgbClr val="7C3AED"/></a:accent4>
          <a:accent5><a:srgbClr val="DC2626"/></a:accent5><a:accent6><a:srgbClr val="475569"/></a:accent6>
          <a:hlink><a:srgbClr val="0284C7"/></a:hlink><a:folHlink><a:srgbClr val="6D28D9"/></a:folHlink>
        </a:clrScheme>
        <a:fontScheme name="Default">
          <a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
          <a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
        </a:fontScheme>
        <a:fmtScheme name="Default">
          <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
          <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
          <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
          <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
        </a:fmtScheme>
      </a:themeElements>
    </a:theme>""".encode("utf-8")

    master_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <p:sldMaster xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
      <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
      <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
      <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
    </p:sldMaster>""".encode("utf-8")

    lay_bg_xml = (
        '<p:bg><p:bgPr><a:blipFill dpi="0" rotWithShape="1"><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>'
        if inherit_layout_domain_bg
        else ""
    )
    layout_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <p:sldLayout xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}" type="blank">
      <p:cSld>{lay_bg_xml}<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>
    </p:sldLayout>""".encode("utf-8")

    sw_e = round(960.0 / 72.0 * EMU)
    sh_e = round(540.0 / 72.0 * EMU)
    pres_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <p:presentation xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
      <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
      <p:sldIdLst>
        <p:sldId id="256" r:id="rId2"/>
        <p:sldId id="257" r:id="rId3"/>
        <p:sldId id="258" r:id="rId4"/>
      </p:sldIdLst>
      <p:sldSz cx="{sw_e}" cy="{sh_e}" type="screen16x9"/>
      <p:notesSz cx="{sh_e}" cy="{sw_e}"/>
    </p:presentation>""".encode("utf-8")

    # Slide 1: Cover with highway domain_scene_bg (or inherited from layout) + smooth glow flare + char_cluster pair
    s1_shapes = [
        _sp_xml(10, "Title", 60, 80, 540, 60, "Intelligent Donor Cover Headline", font_pt=32, color_hex="FFFFFF", bold=True),
        _sp_xml(11, "Subtitle", 60, 150, 520, 42, "Legacy corporate roadmap subtitle", font_pt=16, color_hex="CBD5E1"),
        _sp_xml(12, "CharCluster1", 620, 120, 80, 90, "A", font_pt=48, color_hex="FFFFFF", bold=True),
        _sp_xml(13, "CharCluster2", 710, 120, 80, 90, "B", font_pt=48, color_hex="FFFFFF", bold=True),
        _pic_xml(14, "SmoothGlowOverlay", "rId2", 420, 110, 220, 220),
    ]
    s1_rels = [( "rId1", LAYOUT_REL_TYPE, "../slideLayouts/slideLayout1.xml"), ("rId2", IMAGE_REL_TYPE, "../media/glow1.png")]
    if not inherit_layout_domain_bg:
        s1_rels.append(("rId3", IMAGE_REL_TYPE, "../media/highway1.png"))
        s1_bytes = _build_slide_xml(s1_shapes, bg_rid="rId3")
    else:
        s1_bytes = _build_slide_xml(s1_shapes)

    # Slide 2: Software SaaS content slide with machine cutout + smooth glow overlay + optional chart & clash card
    s2_shapes = [
        _sp_xml(20, "S2Title", 54, 42, 720, 48, "Cloud SaaS Analytics Copilot Platform", font_pt=26, color_hex="F8FAFC", bold=True),
        _sp_xml(21, "S2Desc", 54, 108, 420, 72, "Interactive telemetry dashboard and smart alerting product suite for teams", font_pt=14, color_hex="E2E8F0"),
        _pic_xml(22, "DonorMachineCutout", "rId2", 520, 120, 260, 260),
        _pic_xml(23, "SoftGlowBokeh", "rId3", 480, 90, 210, 210),
    ]
    s2_rels = [
        ("rId1", LAYOUT_REL_TYPE, "../slideLayouts/slideLayout1.xml"),
        ("rId2", IMAGE_REL_TYPE, "../media/machine1.png"),
        ("rId3", IMAGE_REL_TYPE, "../media/glow1.png"),
    ]
    extra_parts: dict[str, bytes] = {}
    extra_ct_overrides = ""
    if include_chart_and_clash:
        s2_shapes.append(_chart_frame_xml(24, "CollapsedChart", "rId4", 54, 195, 420, 270))
        s2_shapes.append(
            _sp_xml(
                25,
                "MintClashCard",
                54,
                475,
                420,
                44,
                "Critical Red Alert on Mint Card",
                font_pt=13,
                color_hex="EF4444",
                fill_hex="A7F3D0",
                bold=True,
            )
        )
        s2_rels.append(("rId4", CHART_REL_TYPE, "../charts/chart1.xml"))
        extra_parts["ppt/charts/chart1.xml"] = _collapsed_bar_chart_xml()
        extra_ct_overrides += '<Override PartName="/ppt/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>'

    s2_bytes = _build_slide_xml(s2_shapes, solid_bg_hex="0A1628")

    # Slide 3: Closing slide with smooth abstract aurora <p:bg> + leftover machine cutout + optional dense box
    s3_shapes = [
        _sp_xml(30, "ClosingTitle", 80, 160, 480, 60, "Thank You For Listening", font_pt=28, color_hex="FFFFFF", bold=True),
        _pic_xml(31, "ClosingCutout", "rId3", 580, 140, 230, 230),
    ]
    if include_chart_and_clash:
        dense_text = " ".join(["Telemetry metric verification string"] * 28)
        s3_shapes.append(_sp_xml(32, "DenseBox", 80, 250, 460, 190, dense_text, font_pt=11, color_hex="E2E8F0"))

    s3_rels = [
        ("rId1", LAYOUT_REL_TYPE, "../slideLayouts/slideLayout1.xml"),
        ("rId2", IMAGE_REL_TYPE, "../media/aurora1.png"),
        ("rId3", IMAGE_REL_TYPE, "../media/machine1.png"),
    ]
    s3_bytes = _build_slide_xml(s3_shapes, bg_rid="rId2")

    ct_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <Types xmlns="{CT_NS}">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      <Default Extension="xml" ContentType="application/xml"/>
      <Default Extension="png" ContentType="image/png"/>
      <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
      <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
      <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
      <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
      <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
      <Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
      <Override PartName="/ppt/slides/slide3.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
      {extra_ct_overrides}
    </Types>""".encode("utf-8")

    lay_rels = [("rId1", MASTER_REL_TYPE, "../slideMasters/slideMaster1.xml")]
    if inherit_layout_domain_bg:
        lay_rels.append(("rId2", IMAGE_REL_TYPE, "../media/highway1.png"))

    parts: dict[str, bytes] = {
        "[Content_Types].xml": ct_xml,
        "_rels/.rels": _rels_xml([("rId1", OFFICEDOC_REL_TYPE, "ppt/presentation.xml")]),
        "ppt/presentation.xml": pres_xml,
        "ppt/_rels/presentation.xml.rels": _rels_xml([
            ("rId1", MASTER_REL_TYPE, "slideMasters/slideMaster1.xml"),
            ("rId2", SLIDE_REL_TYPE, "slides/slide1.xml"),
            ("rId3", SLIDE_REL_TYPE, "slides/slide2.xml"),
            ("rId4", SLIDE_REL_TYPE, "slides/slide3.xml"),
        ]),
        "ppt/theme/theme1.xml": theme_xml,
        "ppt/slideMasters/slideMaster1.xml": master_xml,
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": _rels_xml([
            ("rId1", LAYOUT_REL_TYPE, "../slideLayouts/slideLayout1.xml"),
            ("rId2", THEME_REL_TYPE, "../theme/theme1.xml"),
        ]),
        "ppt/slideLayouts/slideLayout1.xml": layout_xml,
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _rels_xml(lay_rels),
        "ppt/slides/slide1.xml": s1_bytes,
        "ppt/slides/_rels/slide1.xml.rels": _rels_xml(s1_rels),
        "ppt/slides/slide2.xml": s2_bytes,
        "ppt/slides/_rels/slide2.xml.rels": _rels_xml(s2_rels),
        "ppt/slides/slide3.xml": s3_bytes,
        "ppt/slides/_rels/slide3.xml.rels": _rels_xml(s3_rels),
        "ppt/media/highway1.png": highway_png,
        "ppt/media/aurora1.png": aurora_png,
        "ppt/media/glow1.png": glow_png,
        "ppt/media/machine1.png": machine_png,
        **extra_parts,
    }
    dest.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(str(dest), "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for k, v in parts.items():
            zf.writestr(k, v)
    return dest


def test_slot_contract_classifies_domain_bg_and_cutout_vs_smooth_glow(tmp_path: Path) -> None:
    src = _build_synthetic_donor_pptx(tmp_path / "donor.pptx")
    contract = extract_slot_contract(src)

    slides_by_no = {s["slide"]: s for s in contract["slides"]}

    # Slide 1: highway scene in <p:bg> -> domain_scene_bg; smooth flare <p:pic> -> lighting_overlay
    s1_bg = slides_by_no[1]["slide_bg_media"]
    assert s1_bg is not None
    assert s1_bg["kind"] == "domain_scene_bg"
    assert s1_bg["is_domain_photo"] is True
    assert len(slides_by_no[1]["replaceable_pics"]) == 1
    assert slides_by_no[1]["replaceable_pics"][0]["role"] == "lighting_overlay"
    assert slides_by_no[1]["replaceable_pics"][0]["is_donor_subject_risk"] is False

    # Slide 2: green machine cutout -> cutout_subject_photo + in replaceable_pics; bokeh -> lighting_overlay
    s2_pics = {p["pic_idx"]: p for p in slides_by_no[2]["replaceable_pics"]}
    assert s2_pics[0]["role"] == "cutout_subject_photo"
    assert s2_pics[0]["is_donor_subject_risk"] is True
    assert s2_pics[1]["role"] == "lighting_overlay"
    assert "SaaS" in s2_pics[0]["local_context_text"]
    assert s2_pics[0]["slide_communicative_role"] in ("product_showcase", "tech_architecture")

    # Slide 3: smooth aurora <p:bg> -> abstract_stage_bg; cutout stays flagged as donor risk & closing role
    s3_bg = slides_by_no[3]["slide_bg_media"]
    assert s3_bg is not None
    assert s3_bg["kind"] == "abstract_stage_bg"
    assert s3_bg["is_domain_photo"] is False
    assert slides_by_no[3]["replaceable_pics"][0]["role"] == "cutout_subject_photo"
    assert slides_by_no[3]["replaceable_pics"][0]["is_donor_subject_risk"] is True
    assert slides_by_no[3]["replaceable_pics"][0]["slide_communicative_role"] == "closing"


def test_slot_contract_detects_inherited_layout_domain_bg(tmp_path: Path) -> None:
    src = _build_synthetic_donor_pptx(tmp_path / "inherited_bg.pptx", inherit_layout_domain_bg=True)
    contract = extract_slot_contract(src)
    s1_bg = contract["slides"][0]["slide_bg_media"]
    assert s1_bg is not None
    assert s1_bg["kind"] == "domain_scene_bg"
    assert s1_bg["is_domain_photo"] is True


def test_context_driven_visual_constraints_and_audit_completeness(tmp_path: Path) -> None:
    src = _build_synthetic_donor_pptx(tmp_path / "saas_donor.pptx")
    contract = extract_slot_contract(src)

    # Software SaaS prompts avoid CAD boilerplate
    saas_plan = compile_visual_constraints(
        contract,
        topic="Enterprise SaaS Workflow Copilot",
        mode="flagship_3d",
    )
    assert len(saas_plan) >= 2
    assert all(it["project_archetype"] == "software_saas" for it in saas_plan)
    for slot_item in saas_plan:
        low_p = slot_item["prompt_en"].lower()
        assert "cad cutaway" not in low_p
        assert "mechanical exploded" not in low_p

    # Consumer hardware prompts adapt to lifestyle / studio scenes
    hw_plan = compile_visual_constraints(
        contract,
        topic="Smart GPS Pet Collar for Companion Dogs",
        mode="flagship_3d",
    )
    assert len(hw_plan) >= 2
    assert all(it["project_archetype"] == "consumer_hardware" for it in hw_plan)
    assert all("cad cutaway" not in it["prompt_en"].lower() for it in hw_plan)

    # Submitting empty visual map fails completeness checks for unreplaced cutout_subject_photo slots
    empty_audit = audit_visual_submission(
        {"slides": {"1": {"slots": {}}, "2": {"slots": {}}, "3": {"slots": {}}}},
        contract,
        mode="flagship_3d",
    )
    assert empty_audit["checked_images"] == 0
    assert empty_audit["visual_issues"] >= 2
    assert len(empty_audit["unreplaced_donor_residue"]) >= 2

    # Clean light UI screenshot on software_saas passes whitelist + hiding closing cutout satisfies completeness
    ui_png = tmp_path / "clean_ui.png"
    ui_png.write_bytes(_make_clean_ui_screenshot_png())
    clean_audit = audit_visual_submission(
        {
            "slides": {
                "2": {"pics": {"0": {"src": str(ui_png), "kind": "ui_screenshot", "fit": "cover"}}},
                "3": {"hide_pics": [0]},
            }
        },
        contract,
        mode="flagship_3d",
        project_archetype="software_saas",
    )
    assert clean_audit["visual_issues"] == 0
    assert clean_audit["checked_images"] == 1
    assert len(clean_audit["explicitly_hidden_or_neutralized"]) == 1


def test_faithful_rewriter_neutralizes_donor_residue_and_respects_keep_options(tmp_path: Path) -> None:
    src = _build_synthetic_donor_pptx(tmp_path / "donor_rewrite.pptx")
    out_clean = tmp_path / "clean.pptx"

    # Slide 3 intentionally omitted from rewrite_spec["slides"], Slide 2 pic omitted -> auto-neutralized when keep_branding=False
    res_clean = rewrite_deck_in_place(
        src,
        {
            "style": "neon_blue",
            "slides": {
                "1": {"slots": {"s01_t00": "Cloud SaaS Platform", "s01_t01": "Unified Workflow Architecture"}},
                "2": {"slots": {"s02_t00": "Telemetry Engine", "s02_t01": "Live streaming metrics without donor hardware"}},
            },
        },
        out_pptx=out_clean,
    )
    assert res_clean["audit"]["hard_issues"] == 0
    assert res_clean["audit"]["visual_issues"] == 0
    assert Package(out_clean.read_bytes()).validate() == []

    neutralized = res_clean["neutralized_donor_media"]
    kinds = {it["kind"] for it in neutralized}
    assert "cutout_subject_photo" in kinds
    assert "domain_scene_bg" in kinds

    out_contract = extract_slot_contract(out_clean)
    s_by_no = {s["slide"]: s for s in out_contract["slides"]}
    # Highway <p:bg> replaced with gradient (no blipFill), smooth aurora on slide 3 preserved intact
    assert s_by_no[1]["slide_bg_media"] is None
    assert s_by_no[3]["slide_bg_media"] is not None
    assert s_by_no[3]["slide_bg_media"]["kind"] == "abstract_stage_bg"
    # All cutout_subject_photo donor pics are gone; smooth glow overlays remain intact
    for sl_rec in out_contract["slides"]:
        assert not any(p["role"] == "cutout_subject_photo" for p in sl_rec["replaceable_pics"])

    # keep_branding=True preserves both cutouts and domain_scene_bg
    out_kept = tmp_path / "kept.pptx"
    res_kept = rewrite_deck_in_place(
        src,
        {
            "keep_branding": True,
            "allow_visual_warnings": True,
            "slides": {
                "1": {"slots": {"s01_t00": "Preserved Deck"}},
            },
        },
        out_pptx=out_kept,
    )
    assert res_kept["neutralized_donor_media"] == []
    kept_contract = extract_slot_contract(out_kept)
    assert kept_contract["slides"][0]["slide_bg_media"]["kind"] == "domain_scene_bg"
    assert any(p["role"] == "cutout_subject_photo" for p in kept_contract["slides"][1]["replaceable_pics"])

    # keep_pics keeps specific opted-in picture while removing unkept slide 3 cutout
    out_partial_keep = tmp_path / "partial_keep.pptx"
    res_partial = rewrite_deck_in_place(
        src,
        {
            "keep_branding": False,
            "slides": {
                "2": {"keep_pics": [0], "slots": {"s02_t00": "Kept Visual"}},
            },
        },
        out_pptx=out_partial_keep,
    )
    partial_contract = extract_slot_contract(out_partial_keep)
    assert any(p["role"] == "cutout_subject_photo" for p in partial_contract["slides"][1]["replaceable_pics"])
    assert not any(p["role"] == "cutout_subject_photo" for p in partial_contract["slides"][2]["replaceable_pics"])
    assert any(it["slide"] == 3 and it["kind"] == "cutout_subject_photo" for it in res_partial["neutralized_donor_media"])


def test_faithful_rewriter_exposes_unresolved_spec_errors_in_hard_issues(tmp_path: Path) -> None:
    src = _build_synthetic_donor_pptx(tmp_path / "spec_err.pptx", include_chart_and_clash=True)
    out_err = tmp_path / "spec_err_out.pptx"

    # Trigger partial_char_cluster (only s01_t02 written without s01_t03), invalid_override, and missing_data chart
    res = rewrite_deck_in_place(
        src,
        {
            "allow_visual_warnings": True,
            "slides": {
                "1": {
                    "slots": {
                        "s01_t02": {"text": "X"},
                        "s01_t00": {"text": "Bad Color", "col": "NOTHEX"},
                    }
                },
                "2": {
                    "charts": {
                        "0": {"categories": [], "series": []},
                    }
                },
            },
        },
        out_pptx=out_err,
    )
    spec_errs = res["audit"]["spec_validation_errors"]
    err_types = {e["type"] for e in spec_errs}
    assert "partial_char_cluster" in err_types
    assert "invalid_override" in err_types
    assert "missing_data" in err_types
    assert res["audit"]["hard_issues"] >= len(spec_errs) > 0


def test_spec_validator_rejects_deprecated_native_diagrams_and_overlapping_motifs(tmp_path: Path) -> None:
    from openppt.rewriter.spec_validator import validate_and_autofix_rewrite_spec

    src = _build_synthetic_donor_pptx(tmp_path / "cm_guard_src.pptx")
    contract = extract_slot_contract(src)

    # 1. Deprecated synthetic native_diagrams must be rejected explicitly
    _, dep_rep = validate_and_autofix_rewrite_spec(
        contract,
        {
            "slides": {
                "1": {"slots": {"s01_t00": "Title", "s01_t01": "Subtitle", "s01_t02": "A", "s01_t03": "B"}},
                "2": {
                    "slots": {"s02_t00": "Platform", "s02_t01": "Unified control plane"},
                    "native_diagrams": [
                        {"kind": "native_arch_layers", "box_pt": [480, 95, 420, 210], "replace_pic_idxs": [0], "spec": {}}
                    ],
                },
                "3": {"slots": {"s03_t00": "Thank You"}},
            }
        },
        mode="flagship_3d",
    )
    assert not dep_rep["valid"]
    assert any(e.get("type") == "deprecated_synthetic_diagram" for e in dep_rep["errors"])

    # 2. Craft Motif colliding with active text slot (s02_t01 [54, 108, 420, 72]) must fail validation
    _, ov_rep = validate_and_autofix_rewrite_spec(
        contract,
        {
            "slides": {
                "1": {"slots": {"s01_t00": "Title", "s01_t01": "Subtitle", "s01_t02": "A", "s01_t03": "B"}},
                "2": {
                    "slots": {"s02_t00": "Platform", "s02_t01": "Unified control plane"},
                    "craft_motifs": [
                        {
                            "motif_id": "flagship_3d_bento_cards_01_bb4f5e5470",
                            "box_pt": [40.0, 95.0, 440.0, 200.0],
                            "replace_pic_idxs": [0],
                            "items": [{"badge": "01", "title": "Gateway", "body": "Unified routing"}],
                        }
                    ],
                },
                "3": {"slots": {"s03_t00": "Thank You"}},
            }
        },
        mode="flagship_3d",
    )
    assert not ov_rep["valid"]
    assert any(e.get("type") == "motif_overlaps_template_slot" for e in ov_rep["errors"])


def test_faithful_rewriter_craft_motif_injection_replaces_pic_and_validates(tmp_path: Path) -> None:
    src = _build_synthetic_donor_pptx(tmp_path / "cm_src.pptx")
    out_cm = tmp_path / "cm_out.pptx"

    res = rewrite_deck_in_place(
        src,
        {
            "mode": "flagship_3d",
            "style": "cobalt_light",
            "design_world": "clean_saas",
            "slides": {
                "2": {
                    "slots": {"s02_t00": "Template Motif Integration", "s02_t01": "Clean multi-agent pipeline overview"},
                    "craft_motifs": [
                        {
                            "motif_id": "flagship_3d_bento_cards_01_bb4f5e5470",
                            "box_pt": [500.0, 105.0, 410.0, 380.0],
                            "replace_pic_idxs": [0],
                            "items": [
                                {"badge": "01", "title": "Visual Workflow", "body": "Branching DAG orchestration"},
                                {"badge": "02", "title": "Hybrid RAG", "body": "Vector plus lexical rerank"},
                            ],
                        }
                    ],
                },
            },
        },
        out_pptx=out_cm,
    )
    assert res["craft_motifs_inserted"] == 1
    assert res["audit"]["visual_issues"] == 0
    assert res["audit"]["hard_issues"] == 0

    pkg = Package(out_cm.read_bytes())
    assert pkg.validate() == []
    s2_root = pkg.xml("ppt/slides/slide2.xml")
    names = [
        cnv.get("name", "")
        for cnv in s2_root.findall(f".//{{{P_NS}}}cNvPr")
    ]
    assert not any(n == "DonorMachineCutout" for n in names)
    texts = "".join(t.text or "" for t in s2_root.findall(f".//{{{A_NS}}}t"))
    for expected in ("Visual Workflow", "Hybrid RAG", "Branching DAG orchestration"):
        assert expected in texts
    assert len(s2_root.findall(f".//{{{P_NS}}}spTree/{{{P_NS}}}grpSp")) >= 1


def test_auditor_repairs_collapsed_chart_series_hue_clash_and_emits_metrics(tmp_path: Path) -> None:
    src = _build_synthetic_donor_pptx(tmp_path / "critic_src.pptx", include_chart_and_clash=True)
    pkg = Package(src.read_bytes())
    repaired_pkg, report = audit_and_repair_package(pkg, get_palette("nsfc_navy"), auto_repair=True)

    # Collapsed purple chart series repaired to distinct OKLab palette colors
    assert report["chart_series_repairs"] >= 3
    assert report["repairs"]["chart_series_repairs"] == report["chart_series_repairs"]
    chart_root = repaired_pkg.xml("ppt/charts/chart1.xml")
    repaired_hexes = [
        clr.get("val", "")
        for clr in chart_root.findall(f".//{{{C_NS}}}ser/{{{C_NS}}}spPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
    ]
    assert len(repaired_hexes) == 3
    for i in range(len(repaired_hexes)):
        for j in range(i + 1, len(repaired_hexes)):
            assert oklab_distance(repaired_hexes[i], repaired_hexes[j]) >= 0.11

    # Red-on-mint-green clash detected & repaired to neutral slate ink
    assert report["repairs"]["contrast_repairs"] >= 1
    assert report["contrast_issues"] == []
    s2_xml = repaired_pkg.xml("ppt/slides/slide2.xml")
    mint_card = next(
        sp for sp in s2_xml.findall(f".//{{{P_NS}}}sp")
        if (sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr") is not None and sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr").get("name") == "MintClashCard")
    )
    mint_fg = mint_card.find(f".//{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
    assert mint_fg is not None
    assert mint_fg.get("val") == "0F172A"

    # Non-blocking metrics populated cleanly and zero middle dots emitted anywhere
    assert report["donor_media_residue_count"] >= 3
    assert any(w["kind"] == "high_text_density" for w in report["density_warnings"])
    assert report["hard_issues"] == 0
    serialized_report = json.dumps(report, ensure_ascii=False)
    assert "\u00b7" not in serialized_report
    assert "\u30fb" not in serialized_report
    assert repaired_pkg.validate() == []


def test_bleed_footer_wave_classification_and_edge_band_sanitization(tmp_path: Path) -> None:
    src = _build_synthetic_donor_pptx(tmp_path / "edge_band_src.pptx")
    pkg = Package(src.read_bytes())
    s2 = pkg.xml("ppt/slides/slide2.xml")
    sp_tree = s2.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    assert sp_tree is not None

    # Inject a full-width bleeding photographic footer wave (-4.8, 346.7, 968.6, 289.9) and a monochrome transparent wave
    rels_p = "ppt/slides/_rels/slide2.xml.rels"
    rels_root = pkg.xml(rels_p)
    ET.SubElement(rels_root, "Relationship", Id="rId90", Type=IMAGE_REL_TYPE, Target="../media/highway1.png")
    mono_img = Image.new("RGBA", (240, 100), (0, 0, 0, 0))
    drw = ImageDraw.Draw(mono_img)
    drw.polygon([(0, 100), (60, 45), (140, 70), (240, 25), (240, 100)], fill=(37, 99, 235, 255))
    mono_png = _png_bytes(mono_img)
    ET.SubElement(rels_root, "Relationship", Id="rId91", Type=IMAGE_REL_TYPE, Target="../media/mono_wave.png")
    sp_tree.append(_pic_xml(90, "BleedingFooterBand", "rId90", -4.8, 346.7, 968.6, 289.9))
    sp_tree.append(_pic_xml(91, "MonochromeRibbonWave", "rId91", 0.0, 208.7, 960.0, 332.3))

    edge_pptx = tmp_path / "edge_band_case.pptx"
    edge_pptx.write_bytes(
        pkg.write({
            "ppt/slides/slide2.xml": ET.tostring(s2, xml_declaration=True, encoding="UTF-8", standalone="yes"),
            rels_p: ET.tostring(rels_root, xml_declaration=True, encoding="UTF-8", standalone="yes"),
            "ppt/media/mono_wave.png": mono_png,
        })
    )

    contract = extract_slot_contract(edge_pptx)
    s2_pics = contract["slides"][1]["replaceable_pics"]
    band_pic = next(p for p in s2_pics if p["shape_name"] == "BleedingFooterBand")
    mono_pic = next(p for p in s2_pics if p["shape_name"] == "MonochromeRibbonWave")
    assert band_pic["role"] == "backdrop_photo"
    assert band_pic["bg_kind"] == "domain_edge_band_bg"
    assert band_pic["is_domain_scene_bg"] is True
    assert mono_pic["role"] == "lighting_overlay"

    out_edge = tmp_path / "edge_band_out.pptx"
    res = rewrite_deck_in_place(
        edge_pptx,
        {
            "contract": contract,
            "style": "cobalt_light",
            "slides": {"2": {"slots": {"s02_t00": "Clean Edge Handling", "s02_t01": "Preserves background and ribbon"}}},
        },
        out_pptx=out_edge,
    )
    assert res["audit"]["hard_issues"] == 0
    assert any(
        ev.get("slide") == 2 and ev.get("kind") == "domain_edge_band_bg" and ev.get("action") == "removed_edge_band_photo"
        for ev in res["neutralized_donor_media"]
    )
    s2_out = Package(out_edge.read_bytes()).xml("ppt/slides/slide2.xml")
    out_names = [cnv.get("name", "") for cnv in s2_out.findall(f".//{{{P_NS}}}cNvPr")]
    assert "BleedingFooterBand" not in out_names
    assert "MonochromeRibbonWave" in out_names
    bg_solid = s2_out.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg/{{{P_NS}}}bgPr/{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
    assert bg_solid is not None and bg_solid.get("val") == "0A1628"


def test_cool_bank_nav_tab_scene_unlock_and_domain_guard() -> None:
    from openppt.scene_bank.cool_bank import load_cool_bank, plan_flagship_deck

    bank = load_cool_bank()
    plan_dify = plan_flagship_deck(
        "Dify 开源 LLM 应用与 Agent 工作流平台",
        scenes=["cover", "pain_points", "tech_architecture", "comparison_table", "closing"],
        prefer_dark=None,
        bank=bank,
    )
    assert plan_dify["anchor_deck"]["name"] == "15-齿轮AI"
    by_scene = {s["target_scene"]: s for s in plan_dify["slides"]}
    assert by_scene["pain_points"]["deck_name"] == "15-齿轮AI"
    assert by_scene["tech_architecture"]["deck_name"] == "15-齿轮AI"
    assert all("止血明胶" not in s["deck_name"] for s in plan_dify["slides"])


def test_resolve_upgrade_chart_type_preserves_explicit_2d_types() -> None:
    from openppt.rewriter.faithful_rewriter import _resolve_upgrade_chart_type

    pie_donor = (
        f'<c:chartSpace xmlns:c="{C_NS}"><c:chart><c:plotArea>'
        "<c:pie3DChart/></c:plotArea></c:chart></c:chartSpace>"
    ).encode("utf-8")
    for explicit_ct in ("doughnut_2d", "doughnut_kpi", "progress_bar_2d", "glow_area_2d", "combo_column_line", "gauge_half_25d", "butterfly_25d", "funnel_25d"):
        assert _resolve_upgrade_chart_type(explicit_ct, pie_donor, is_dark_stage=False) == explicit_ct
        assert _resolve_upgrade_chart_type(explicit_ct, pie_donor, is_dark_stage=True) == explicit_ct
    assert _resolve_upgrade_chart_type("column_2d", pie_donor, is_dark_stage=False) == "column_3d"
    assert _resolve_upgrade_chart_type("line_2d", pie_donor, is_dark_stage=False) == "glow_area_2d"
    assert _resolve_upgrade_chart_type("bar_2d", pie_donor, is_dark_stage=False) == "progress_bar_2d"
    assert _resolve_upgrade_chart_type("auto", pie_donor, is_dark_stage=False) == "pie_3d"
    assert _resolve_upgrade_chart_type("auto", pie_donor, is_dark_stage=True) == "pie_3d"
    assert _resolve_upgrade_chart_type(None, pie_donor, is_dark_stage=False) == "pie_3d"


def test_master_bgref_polarity_and_palette_surface_adaptation() -> None:
    from openppt.palettes import wcag_contrast
    from openppt.rewriter.faithful_rewriter import _adapt_palette_to_slide_polarity, _detect_slide_dark_stage

    # White nav tabs over light slideMaster bg1 must NOT force slide_is_dark=True
    sl_root = ET.fromstring(
        f"""<p:sld xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:cSld><p:spTree>
            <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
            <p:grpSpPr/>
            <p:sp><p:nvSpPr><p:cNvPr id="2" name="nav"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="381000"/></a:xfrm><a:solidFill><a:srgbClr val="0F5132"/></a:solidFill></p:spPr>
              <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr><a:t>Nav</a:t></a:r></a:p></p:txBody>
            </p:sp>
          </p:spTree></p:cSld>
        </p:sld>"""
    )
    mst_root = ET.fromstring(
        f"""<p:sldMaster xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
            <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree>
          </p:cSld>
        </p:sldMaster>"""
    )
    is_dark = _detect_slide_dark_stage(
        sl_root,
        {},
        (960.0, 540.0),
        theme_colors={"bg1": "FFFFFF", "tx1": "0F172A"},
        master_root=mst_root,
    )
    assert is_dark is False

    adapted = _adapt_palette_to_slide_polarity(get_palette("neon_blue", mode="flagship_3d"), slide_is_dark=False)
    assert adapted.is_dark_stage is False
    assert wcag_contrast(adapted.text_main, adapted.card_bg) >= 4.5


def test_corner_group_crest_strip_and_table_header_cell_fill() -> None:
    from openppt.privacy.sanitizer import _layer5_corner_logos_strip
    from openppt.rewriter.faithful_rewriter import update_table_in_place

    # 1. Grouped top-right transparent PNG crests inside slideLayout are stripped cleanly
    crest_img = Image.new("RGBA", (64, 48), (0, 0, 0, 0))
    ImageDraw.Draw(crest_img).ellipse([16, 8, 48, 40], fill=(12, 118, 210, 255))
    transparent_png = _png_bytes(crest_img)
    layout_xml = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
    <p:sldLayout xmlns:p="{P_NS}" xmlns:a="{A_NS}" xmlns:r="{R_NS}">
      <p:cSld><p:spTree>
        <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
        <p:grpSpPr/>
        <p:grpSp>
          <p:nvGrpSpPr><p:cNvPr id="18" name="组合 18"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
          <p:grpSpPr><a:xfrm><a:off x="{round(785 * 12700)}" y="{round(35 * 12700)}"/><a:ext cx="{round(130 * 12700)}" cy="{round(48 * 12700)}"/><a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm></p:grpSpPr>
          <p:pic><p:nvPicPr><p:cNvPr id="19" name="图片 19"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="50" cy="100"/></a:xfrm></p:spPr></p:pic>
        </p:grpSp>
      </p:spTree></p:cSld>
    </p:sldLayout>""".encode("utf-8")
    pres_xml = f'<p:presentation xmlns:p="{P_NS}"><p:sldSz cx="{round(960 * 12700)}" cy="{round(540 * 12700)}"/></p:presentation>'.encode("utf-8")
    zmap = {
        "ppt/presentation.xml": pres_xml,
        "ppt/slideLayouts/slideLayout1.xml": layout_xml,
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": _rels_xml([("rId1", IMAGE_REL_TYPE, "../media/crest.png")]),
        "ppt/media/crest.png": transparent_png,
    }
    removed, _ = _layer5_corner_logos_strip(zmap)
    assert removed == 1
    assert not ET.fromstring(zmap["ppt/slideLayouts/slideLayout1.xml"]).findall(f".//{{{P_NS}}}grpSp")

    # 2. Uncolored empty table header cell (0,0) inherits sibling header fill instead of white tblStyle ink
    tbl_frame = ET.fromstring(
        f"""<p:graphicFrame xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvGraphicFramePr><p:cNvPr id="9" name="Tbl"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
            <a:tbl>
              <a:tblGrid><a:gridCol w="1800000"/><a:gridCol w="1800000"/></a:tblGrid>
              <a:tr h="370840">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1100"/><a:t>Col0</a:t></a:r></a:p></a:txBody></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1100"><a:solidFill><a:schemeClr val="accent1"/></a:solidFill></a:rPr><a:t>Score</a:t></a:r></a:p></a:txBody></a:tc>
              </a:tr>
            </a:tbl>
          </a:graphicData></a:graphic>
        </p:graphicFrame>"""
    )
    ok = update_table_in_place(tbl_frame, {"cells": [["Model", "DockQ"]]}, {"body_ea": "HarmonyOS Sans SC"})
    assert ok is True
    c0_fill = tbl_frame.find(f".//{{{A_NS}}}tr/{{{A_NS}}}tc[1]//{{{A_NS}}}rPr/{{{A_NS}}}solidFill/{{{A_NS}}}schemeClr")
    assert c0_fill is not None and c0_fill.get("val") == "accent1"

    # 3. Empty (0,0) header cell with lstStyle light fallback inherits sibling <a:gradFill> and bold weight
    grad_tbl = ET.fromstring(
        f"""<p:graphicFrame xmlns:p="{P_NS}" xmlns:a="{A_NS}">
          <p:nvGraphicFramePr><p:cNvPr id="10" name="GradTbl"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
            <a:tbl>
              <a:tblGrid><a:gridCol w="1800000"/><a:gridCol w="1800000"/></a:tblGrid>
              <a:tr h="370840">
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="1800" b="1"><a:solidFill><a:schemeClr val="lt1"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle><a:p><a:pPr algn="ctr"/><a:endParaRPr sz="2000" dirty="0"/></a:p></a:txBody></a:tc>
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2000" b="1"><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="0099F6"/></a:gs><a:gs pos="100000"><a:srgbClr val="0A48B9"/></a:gs></a:gsLst></a:gradFill></a:rPr><a:t>Score</a:t></a:r></a:p></a:txBody></a:tc>
              </a:tr>
            </a:tbl>
          </a:graphicData></a:graphic>
        </p:graphicFrame>"""
    )
    assert update_table_in_place(grad_tbl, {"cells": [["对比维度", "Dify 企业平台"]]}, {"body_ea": "HarmonyOS Sans SC"}) is True
    c0_rpr = grad_tbl.find(f".//{{{A_NS}}}tr/{{{A_NS}}}tc[1]//{{{A_NS}}}r/{{{A_NS}}}rPr")
    assert c0_rpr is not None and c0_rpr.get("b") == "1"
    c0_grad = c0_rpr.find(f"{{{A_NS}}}gradFill//{{{A_NS}}}srgbClr")
    assert c0_grad is not None and c0_grad.get("val") == "0099F6"

"""Assemble-time field-level vendor scrub (privacy.sanitizer) on synthetic decks and, read-only, real cached templates."""
from __future__ import annotations

import io
from pathlib import Path
import re
import zipfile

from lxml import etree as ET
from pptx import Presentation
from pptx.util import Pt
import pytest

from openppt.assembler.ooxml_splicer import _gc_and_pack_pptx
from openppt.privacy.sanitizer import (
    _paragraph_segments,
    sanitize_pptx_zmap,
    scrub_cnvpr_tree,
    scrub_template_vendor_text,
    scrub_vendor_marks_zmap,
)
from openppt.privacy.vendor_lexicon import find_vendor_hits

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _zmap(path_or_bytes) -> dict[str, bytes]:
    src = io.BytesIO(path_or_bytes) if isinstance(path_or_bytes, bytes) else path_or_bytes
    with zipfile.ZipFile(src) as zf:
        return {i.filename: zf.read(i.filename) for i in zf.infolist() if not i.is_dir()}


def _lines(zmap: dict[str, bytes], prefix: str = "ppt/slides/") -> list[str]:
    out = []
    for name, blob in sorted(zmap.items()):
        if name.startswith(prefix) and name.endswith(".xml") and "/_rels/" not in name:
            root = ET.fromstring(blob)
            for p in root.iter(f"{{{A}}}p"):
                for seg in _paragraph_segments(p):
                    out.append("".join(t.text or "" for t in seg))
    return out


def _all_vendor_hits(zmap: dict[str, bytes]) -> list[tuple[str, str, str]]:
    """Every vendor mark left in visible text, shape names / alt text, cSld / theme names, links and docProps."""
    hits = []
    for name, blob in zmap.items():
        if name.endswith(".rels"):
            for rel in ET.fromstring(blob):
                if rel.get("TargetMode") == "External" and find_vendor_hits(rel.get("Target", ""), where="name"):
                    hits.append((name, "link", rel.get("Target", "")))
            continue
        if not name.endswith(".xml"):
            continue
        root = ET.fromstring(blob)
        if name.startswith("docProps/"):
            hits += [(name, "docprops", el.text) for el in root.iter() if el.text and find_vendor_hits(el.text, where="name")]
            continue
        if name.startswith("ppt/theme/"):
            hits += [(name, "theme", el.get("name")) for el in root.iter() if find_vendor_hits(el.get("name", ""), where="name")]
            continue
        if not name.startswith(("ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/", "ppt/diagrams/", "ppt/charts/")):
            continue
        for p in root.iter(f"{{{A}}}p"):
            for seg in _paragraph_segments(p):
                line = "".join(t.text or "" for t in seg)
                if find_vendor_hits(line):
                    hits.append((name, "text", line))
        for el in root.iter():
            ln = el.tag.split("}")[-1] if isinstance(el.tag, str) else ""
            if ln in ("cNvPr", "cSld"):
                for attr in ("name", "descr", "title"):
                    if find_vendor_hits(el.get(attr, ""), where="name"):
                        hits.append((name, f"{ln}.{attr}", el.get(attr)))
    return hits


def _vendor_deck(tmp_path: Path) -> Path:
    """A python-pptx deck carrying the vendor leaks seen in the vault audit."""
    prs = Presentation()
    blank = prs.slide_layouts[6]
    s1 = prs.slides.add_slide(blank)

    def box(slide, text_runs, x, y, name=None):
        tb = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(300), Pt(40))
        para = tb.text_frame.paragraphs[0]
        for i, chunk in enumerate(text_runs):
            run = para.add_run()
            run.text = chunk
            run.font.bold = i == 0
        if name:
            tb.name = name
        return tb

    box(s1, ["半刻不晚团队PPT比赛设计案例"], 300, 200)  # signature line -> cleared, shape hidden
    box(s1, ["负责人：", "半刻不晚"], 300, 260)  # label in run 1, vendor value in run 2
    box(s1, ["汇报人：XXX     工作部门：猪七爷"], 300, 300)
    box(s1, ["可自由编辑、改色、替换。更多说明请详阅使用手册", "亮亮图文旗舰店https://liangliangtuwen.tmall.com"], 300, 340)
    box(s1, ["我们的公众号推广与微信小程序上线"], 300, 380)  # real content, untouched
    logo = box(s1, ["半刻不晚 博士生"], 300, 420, name="公众号：康帅PPT16")
    logo._element.nvSpPr.cNvPr.set("descr", "照片占位｜团队成员头像｜原页：半刻不晚｜请换成用户自己的照片或开源图片")
    two_lines = box(s1, ["制作PPT就找正合韦意"], 300, 460)
    two_lines.text_frame.paragraphs[0].add_line_break()
    two_lines.text_frame.paragraphs[0].add_run().text = "指导老师：不晚PPT"
    link_box = box(s1, ["模板来源"], 300, 500)
    link_box.text_frame.paragraphs[0].runs[0].hyperlink.address = "http://www.51pptmoban.com/"

    s2 = prs.slides.add_slide(blank)
    tbl = s2.shapes.add_table(3, 2, Pt(50), Pt(50), Pt(400), Pt(120)).table
    for (r, c), txt in {
        (0, 0): "姓名", (0, 1): "单位", (1, 0): "慧灵", (1, 1): "XXXXX慧灵大学", (2, 0): "李华", (2, 1): "示范学院",
    }.items():
        tbl.cell(r, c).text = txt
    out = tmp_path / "vendor.pptx"
    prs.core_properties.author = "正合韦意PPT"
    prs.core_properties.title = "www.33ppt.com"
    prs.save(out)

    # theme name / layout name the way the vault ships them
    zm = _zmap(out)
    for name in list(zm):
        if name.startswith("ppt/theme/theme") and name.endswith(".xml"):
            vendor_theme = '8_51PPT模板网 www.51pptmoban.com'.encode()
            zm[name] = re.sub(
                rb'<a:theme ([^>]*?)name="[^"]*"', lambda m: b"<a:theme " + m.group(1) + b'name="' + vendor_theme + b'"',
                zm[name], count=1,
            )
        if name == "ppt/slideLayouts/slideLayout7.xml":
            zm[name] = re.sub(rb'<p:cSld name="[^"]*"', b'<p:cSld name="OfficePLUS"', zm[name], count=1)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for k, v in zm.items():
            zf.writestr(k, v)
    out.write_bytes(buf.getvalue())
    return out


def _shape_by_text(zmap: dict[str, bytes], part: str, needle: str) -> ET._Element | None:
    root = ET.fromstring(zmap[part])
    for sp in root.iter(f"{{{P}}}sp"):
        if needle in "".join(t.text or "" for t in sp.iter(f"{{{A}}}t")):
            return sp
    return None


def test_assemble_scrub_cleans_fields_and_keeps_labels(tmp_path: Path) -> None:
    zm = _zmap(_vendor_deck(tmp_path))
    assert _all_vendor_hits(zm)
    stats = sanitize_pptx_zmap(zm, title="OpenPPT Assembled Scaffold", scrub_vendor_text=True)
    assert _all_vendor_hits(zm) == []

    lines = _lines(zm)
    assert "负责人：张三" in lines
    assert "汇报人：XXX     工作部门：示例团队" in lines
    assert "可自由编辑、改色、替换。更多说明请详阅使用手册" in lines
    assert "我们的公众号推广与微信小程序上线" in lines
    assert "张三 博士生" in lines
    assert "指导老师：张三" in lines  # second line of a <a:br/> paragraph whose first line was a signature
    assert "张三" in lines and "XXXXX示例大学" in lines and "李华" in lines and "示范学院" in lines
    assert not any("半刻不晚" in ln or "PPT比赛" in ln for ln in lines)

    # the label stays in its own (bold) run, only the value run changed
    sp = _shape_by_text(zm, "ppt/slides/slide1.xml", "负责人：")
    runs = [t.text for t in sp.iter(f"{{{A}}}t")]
    assert runs == ["负责人：", "张三"]

    # a shape whose only text was a signature is hidden, not deleted
    root = ET.fromstring(zm["ppt/slides/slide1.xml"])
    hidden = [nv for nv in root.iter(f"{{{P}}}cNvPr") if nv.get("hidden") == "1"]
    assert len(hidden) == 1

    # shape name -> neutral, alt text keeps its clean segments
    names = {nv.get("name"): nv.get("descr") for nv in root.iter(f"{{{P}}}cNvPr")}
    assert not any("康帅" in (n or "") for n in names)
    assert "照片占位｜团队成员头像｜请换成用户自己的照片或开源图片" in names.values()

    # vendor hyperlink removed together with its hlinkClick
    assert not root.findall(f".//{{{A}}}hlinkClick")

    vs = stats["vendor_scrub"]
    assert vs["signature_lines_cleared"] >= 2
    assert vs["label_values_replaced"] >= 3
    assert vs["names_replaced"] >= 2
    assert vs["orgs_replaced"] >= 1
    assert vs["tokens_stripped"] >= 1
    assert vs["shapes_hidden"] == 1
    assert vs["theme_names"] == 1
    assert vs["layout_names"] == 1
    assert vs["hyperlinks_removed"] == 1
    assert vs["cnvpr_scrubbed"] >= 1


def test_default_sanitize_never_touches_text(tmp_path: Path) -> None:
    """Without scrub_vendor_text (the rewrite / sanitize-after-fill path) visible text is left alone."""
    zm = _zmap(_vendor_deck(tmp_path))
    before = _lines(zm)
    stats = sanitize_pptx_zmap(zm, title="x")
    assert _lines(zm) == before
    assert stats["vendor_scrub"]["theme_names"] == 1
    left_kinds = {kind for _p, kind, _v in _all_vendor_hits(zm)}
    assert left_kinds == {"text"}

    zm2 = _zmap(_vendor_deck(tmp_path))
    before2 = _lines(zm2)
    st2 = scrub_vendor_marks_zmap(zm2)
    assert _lines(zm2) == before2
    assert st2["theme_names"] == 1 and st2["hyperlinks_removed"] == 1 and st2["cnvpr_scrubbed"] >= 1


def test_scrub_is_idempotent(tmp_path: Path) -> None:
    zm = _zmap(_vendor_deck(tmp_path))
    scrub_template_vendor_text(zm)
    once = dict(zm)
    again = scrub_template_vendor_text(zm)
    assert all(v == 0 for v in again.values())
    assert zm == once


def test_gc_and_pack_reports_vendor_scrub(tmp_path: Path) -> None:
    zm = _zmap(_vendor_deck(tmp_path))
    out = tmp_path / "packed.pptx"
    st = _gc_and_pack_pptx(zm, out, max_raster_dim=0, scrub_vendor_text=True)
    assert st["vendor_scrub"]["signature_lines_cleared"] >= 2
    packed = _zmap(out)
    assert _all_vendor_hits(packed) == []
    assert "负责人：张三" in _lines(packed)
    Presentation(str(out))  # still opens


def test_motif_group_names_are_scrubbed() -> None:
    grp = ET.fromstring(
        f'<p:grpSp xmlns:p="{P}" xmlns:a="{A}"><p:nvGrpSpPr><p:cNvPr id="4" name="公众号：康帅PPT16"/></p:nvGrpSpPr>'
        f'<p:sp><p:nvSpPr><p:cNvPr id="5" name="矩形 5" descr="E:\\视觉中国稻壳儿采购\\科技风\\5\\2.jpg"/></p:nvSpPr></p:sp>'
        "</p:grpSp>"
    )
    assert scrub_cnvpr_tree(grp) == 2
    nvs = list(grp.iter(f"{{{P}}}cNvPr"))
    assert nvs[0].get("name") == "Shape 4"
    assert nvs[1].get("name") == "矩形 5" and nvs[1].get("descr") is None


def _cache_root() -> Path | None:
    try:
        from openppt.vault.credentials import get_cache_root

        return get_cache_root()
    except Exception:
        return None


@pytest.mark.parametrize(
    ("rel", "expect_lines"),
    [
        ("ms_cool/decks_full/D071.pptx", []),
        ("ms_cool/decks_full/D107.pptx", ["指导老师：张三", "参加大学：示例大学"]),
        ("hf_scientific/templates/副教授职称.pptx", ["：张三", "XXXXX示例大学"]),
    ],
)
def test_real_templates_leave_no_vendor_marks(rel: str, expect_lines: list[str]) -> None:
    root = _cache_root()
    path = root / rel if root else None
    if path is None or not path.is_file():
        pytest.skip(f"cached template not present: {rel}")
    zm = _zmap(path)  # read-only: the scrub runs on an in-memory copy
    assert _all_vendor_hits(zm)
    labels_before = sum(len(re.findall(r"(?:负\s*责\s*人|指导老师|汇\s*报\s*人|申\s*报\s*人)\s*[:：]", ln)) for ln in _lines(zm))
    sanitize_pptx_zmap(zm, title="OpenPPT Assembled Scaffold", scrub_vendor_text=True)
    assert _all_vendor_hits(zm) == []
    lines = _lines(zm)
    for ln in expect_lines:
        assert ln in lines
    labels_after = sum(len(re.findall(r"(?:负\s*责\s*人|指导老师|汇\s*报\s*人|申\s*报\s*人)\s*[:：]", ln)) for ln in lines)
    assert labels_after == labels_before


# ---------------------------------------------------------------- review R1: removing an external link keeps XML valid

C = "http://schemas.openxmlformats.org/drawingml/2006/chart"


def _chart_deck_with_external_workbook(tmp_path: Path, target: str) -> tuple[dict[str, bytes], str, str]:
    """A chart whose data link points at an external workbook (a chart pasted with "link data")."""
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE

    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    cd = CategoryChartData()
    cd.categories = ["a", "b"]
    cd.add_series("s", (1, 2))
    s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(50), Pt(50), Pt(400), Pt(300), cd)
    out = tmp_path / "chart.pptx"
    prs.save(out)
    zm = _zmap(out)
    rp = next(k for k in zm if re.match(r"ppt/charts/_rels/chart\d+\.xml\.rels$", k))
    cp = rp.replace("_rels/", "").removesuffix(".rels")
    rels = ET.fromstring(zm[rp])
    for rel in rels:
        rel.set("Target", target)
        rel.set("TargetMode", "External")
        rel.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject")
    zm[rp] = ET.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone="yes")
    assert ET.fromstring(zm[cp]).find(f".//{{{C}}}externalData") is not None
    return zm, cp, rp


def _dangling_rids(zm: dict[str, bytes], part: str, rels_part: str) -> list[str]:
    ids = {r.get("Id") for r in ET.fromstring(zm[rels_part])} if rels_part in zm else set()
    return [
        v for el in ET.fromstring(zm[part]).iter() for k, v in el.attrib.items() if k.startswith(f"{{{R}}}") and v not in ids
    ]


@pytest.mark.parametrize(
    "target", ["file:///C:\\Users\\Admin\\Desktop\\data.xlsx", "http://www.51pptmoban.com/data.xlsx"]
)
def test_removed_external_workbook_link_takes_its_external_data_along(tmp_path: Path, target: str) -> None:
    zm, cp, rp = _chart_deck_with_external_workbook(tmp_path, target)
    sanitize_pptx_zmap(zm)
    chart = ET.fromstring(zm[cp])
    # c:externalData requires r:id: an element without it makes PowerPoint repair the file
    assert chart.find(f".//{{{C}}}externalData") is None
    assert _dangling_rids(zm, cp, rp) == []
    assert not any(el.attrib.get(f"{{{R}}}id") == "" for el in chart.iter())


def test_vendor_link_scrub_alone_keeps_required_rel_elements_valid(tmp_path: Path) -> None:
    zm, cp, rp = _chart_deck_with_external_workbook(tmp_path, "http://www.51pptmoban.com/data.xlsx")
    stats = scrub_vendor_marks_zmap(zm)
    assert stats["hyperlinks_removed"] == 1
    chart = ET.fromstring(zm[cp])
    assert chart.find(f".//{{{C}}}externalData") is None
    assert _dangling_rids(zm, cp, rp) == []


# ---------------------------------------------------------------- review R3: a user's own --template is not rewritten

def test_custom_user_template_text_is_never_field_scrubbed(tmp_path: Path) -> None:
    from openppt.assembler.ooxml_splicer import compose_pure_ooxml
    from openppt.scene_bank.custom_template import plan_and_materialize_custom_template

    prs = Presentation()
    own = ["汇报人：李慧灵", "XX研究院 版权所有，盗版必究", "项目负责人 | 半刻不晚", "版权所有，倒卖必究"]
    for i in range(3):
        s = prs.slides.add_slide(prs.slide_layouts[5])
        s.shapes.title.text = f"第{i + 1}部分 研究进展"
        for j, t in enumerate(own):
            s.shapes.add_textbox(Pt(60), Pt(150 + 50 * j), Pt(500), Pt(40)).text_frame.text = t
    tpl = tmp_path / "my_template.pptx"
    prs.core_properties.author = "正合韦意PPT"
    prs.save(tpl)

    _plan, recipe = plan_and_materialize_custom_template(tpl, "研究汇报")
    assert recipe.get("custom_user_template") is True
    res = compose_pure_ooxml(recipe, tmp_path / "assembled.pptx")
    zm = _zmap(tmp_path / "assembled.pptx")
    lines = _lines(zm)
    for t in own:
        assert lines.count(t) >= 1, t  # the user's own words, letter for letter
    root = ET.fromstring(zm["ppt/slides/slide1.xml"])
    assert not [nv for nv in root.iter(f"{{{P}}}cNvPr") if nv.get("hidden") == "1"]
    vs = res.get("vendor_scrub") or {}
    assert not vs.get("label_values_replaced") and not vs.get("signature_lines_cleared")
    # metadata is still cleaned
    assert b"\xe6\xad\xa3\xe5\x90\x88\xe9\x9f\xa6\xe6\x84\x8f" not in zm.get("docProps/core.xml", b"")  # 正合韦意

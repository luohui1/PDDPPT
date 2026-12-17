"""Deep 7-layer OOXML/XLSX/metadata/fingerprint privacy sanitizer and auditor."""
from __future__ import annotations

import io
import json
from pathlib import Path
import posixpath
import re
from typing import Any
import zipfile

from lxml import etree as ET
from PIL import Image

from ..ooxml.package import A_NS, CT_NS, P_NS, R_NS, REL_NS

EMU_PER_PT = 12700.0
ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"

CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC_NS = "http://purl.org/dc/elements/1.1/"
DCTERMS_NS = "http://purl.org/dc/terms/"
DCMITYPE_NS = "http://purl.org/dc/dcmitype/"
XSI_NS = "http://www.w3.org/2001/XMLSchema-instance"
APP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"

REL_CORE_PROPS = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
REL_APP_PROPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"
CT_CORE_PROPS = "application/vnd.openxmlformats-package.core-properties+xml"
CT_APP_PROPS = "application/vnd.openxmlformats-officedocument.extended-properties+xml"

PHONE_RE = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")
IDCARD_RE = re.compile(r"(?<!\d)[1-9]\d{5}(?:19|20)\d{2}(?:0[1-9]|1[0-2])(?:0[1-9]|[12]\d|3[01])\d{3}[\dXx](?!\d)")
PERSON_ROLE_RE = re.compile(
    r"((?:项目负责人|负责人|指导老师|指导教师|汇报人|答辩人|申请人|团队成员)[：:]\s*)([\u4e00-\u9fa5]{2,4})(?![\u4e00-\u9fa5])"
)
INSTITUTION_RE = re.compile(r"([\u4e00-\u9fa5]{2,10}(?:大学(?!生|城|科)|学院|医院|研究所|重点实验室))")
CORNER_BRAND_RE = re.compile(
    r"([\u4e00-\u9fa5]{2,10}(?:大学(?!生|城|科)|学院)|zhong\s*guo.*xue\s*yuan|your\s*logo|半刻不晚|寻创设计|智慧树|熊猫办公|千库网|稻壳儿|优品PPT)",
    re.IGNORECASE,
)
DATE_STAMP_RE = re.compile(r"^\s*20\d{2}[/-]\d{1,2}[/-]\d{1,2}\s*$")
MASTER_WATERMARK_RE = re.compile(
    r"(熊猫办公|千库网|千图网|包图网|摄图网|稻壳儿|优品PPT|第一PPT|51ppt|tudou|iban|sheji99|半刻不晚|寻创设计|慧灵办公)",
    re.IGNORECASE,
)
CORNER_LOGO_NAME_RE = re.compile(r"(logo|校徽|学校|badge|watermark|水印)", re.IGNORECASE)
CNVPR_VENDOR_RE = re.compile(
    r"(?:公众号|康帅|稻壳|包图|千图|觅知|淘宝|天猫|小红书|闲鱼|演界|六图|昵图|摄图|半刻不晚|亮亮图文)",
    re.IGNORECASE,
)
_TOP_RIGHT_LOGO_ATTR_RE = re.compile(r"(?:\blogo\b|校徽)", re.IGNORECASE)
CONTEST_BADGE_RE = re.compile(
    r"(?:创新大赛|创业计划竞赛|创新创业大赛|创新发明大赛|挑战杯|互联网\+|中国国际)",
    re.IGNORECASE,
)
_CLOSING_CUE_RE = re.compile(r"(谢谢|感谢|thank|q&a|敬请|汇报完毕|致谢)", re.IGNORECASE)
MIDDLE_DOT_RE = re.compile(r"\s*[\u00b7\u30fb]+\s*")

_TRACKING_REL_SUFFIXES = (
    "/tags",
    "/comments",
    "/commentAuthors",
    "/notesSlide",
    "/notesMaster",
    "/customXml",
    "/custom-properties",
    "/thumbnail",
)

_XLSX_DROP_REL_SUFFIXES = (
    "/comments",
    "/threadedComment",
    "/person",
    "/custom-properties",
    "/thumbnail",
    "/vbaProject",
)

_GC_PRUNE_PREFIXES = (
    "ppt/media/",
    "ppt/embeddings/",
    "ppt/charts/",
    "ppt/diagrams/",
    "ppt/slideLayouts/",
    "ppt/slideMasters/",
    "ppt/theme/",
    "ppt/slides/",
    "ppt/activeX/",
    "ppt/ink/",
)


def _safe_parse_xml(blob: bytes) -> ET._Element:
    parser = ET.XMLParser(
        resolve_entities=False,
        load_dtd=False,
        no_network=True,
        huge_tree=False,
        remove_blank_text=False,
    )
    return ET.fromstring(blob, parser=parser)


def _xml_bytes(root: ET._Element) -> bytes:
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def _resolve_rel(owner_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(owner_part), target))


def _rels_path(part_path: str) -> str:
    if not part_path:
        return "_rels/.rels"
    d = posixpath.dirname(part_path)
    b = posixpath.basename(part_path)
    return f"{d}/_rels/{b}.rels" if d else f"_rels/{b}.rels"


def _owner_of_rels(rels_part: str) -> str:
    if rels_part == "_rels/.rels":
        return ""
    if "/_rels/" in rels_part:
        return rels_part.replace("/_rels/", "/").removesuffix(".rels")
    if rels_part.startswith("_rels/"):
        return rels_part[len("_rels/") :].removesuffix(".rels")
    return ""


def _build_clean_core_xml(title: str) -> bytes:
    root = ET.Element(
        f"{{{CP_NS}}}coreProperties",
        nsmap={
            "cp": CP_NS,
            "dc": DC_NS,
            "dcterms": DCTERMS_NS,
            "dcmitype": DCMITYPE_NS,
            "xsi": XSI_NS,
        },
    )
    t_el = ET.SubElement(root, f"{{{DC_NS}}}title")
    t_el.text = title
    cr_el = ET.SubElement(root, f"{{{DC_NS}}}creator")
    cr_el.text = "OpenPPT"
    lmb_el = ET.SubElement(root, f"{{{CP_NS}}}lastModifiedBy")
    lmb_el.text = "OpenPPT"
    rev_el = ET.SubElement(root, f"{{{CP_NS}}}revision")
    rev_el.text = "1"
    c_dt = ET.SubElement(root, f"{{{DCTERMS_NS}}}created", {f"{{{XSI_NS}}}type": "dcterms:W3CDTF"})
    c_dt.text = "2026-01-01T00:00:00Z"
    m_dt = ET.SubElement(root, f"{{{DCTERMS_NS}}}modified", {f"{{{XSI_NS}}}type": "dcterms:W3CDTF"})
    m_dt.text = "2026-01-01T00:00:00Z"
    return _xml_bytes(root)


def _build_clean_app_xml() -> bytes:
    root = ET.Element(f"{{{APP_NS}}}Properties", nsmap={None: APP_NS, "vt": VT_NS})
    app_el = ET.SubElement(root, f"{{{APP_NS}}}Application")
    app_el.text = "OpenPPT"
    tt_el = ET.SubElement(root, f"{{{APP_NS}}}TotalTime")
    tt_el.text = "0"
    co_el = ET.SubElement(root, f"{{{APP_NS}}}Company")
    co_el.text = ""
    return _xml_bytes(root)


def _next_rid(rels_root: ET._Element) -> str:
    used = {r.get("Id") for r in rels_root if r.get("Id")}
    idx = 1
    while f"rId{idx}" in used:
        idx += 1
    return f"rId{idx}"


def _ensure_override(ct_root: ET._Element, part_name: str, content_type: str) -> None:
    norm = part_name.lstrip("/")
    for ov in ct_root.findall(f"{{{CT_NS}}}Override"):
        if (ov.get("PartName") or "").lstrip("/") == norm:
            ov.set("ContentType", content_type)
            return
    ET.SubElement(ct_root, f"{{{CT_NS}}}Override", PartName=f"/{norm}", ContentType=content_type)


def _remove_overrides(ct_root: ET._Element, dropped_parts: set[str]) -> None:
    norm_dropped = {p.lstrip("/") for p in dropped_parts}
    for ov in list(ct_root.findall(f"{{{CT_NS}}}Override")):
        pn = (ov.get("PartName") or "").lstrip("/")
        if pn in norm_dropped:
            ct_root.remove(ov)


def _local_xfrm_box_pt(el: ET._Element) -> tuple[float, float, float, float] | None:
    tag = el.tag.split("}")[-1]
    if tag == "graphicFrame":
        xf = el.find(f"{{{P_NS}}}xfrm")
    elif tag == "grpSp":
        xf = el.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
    else:
        xf = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
    if xf is None:
        return None
    off = xf.find(f"{{{A_NS}}}off")
    ext = xf.find(f"{{{A_NS}}}ext")
    if off is None or ext is None:
        return None
    x = int(off.get("x", "0") or 0) / EMU_PER_PT
    y = int(off.get("y", "0") or 0) / EMU_PER_PT
    w = int(ext.get("cx", "0") or 0) / EMU_PER_PT
    h = int(ext.get("cy", "0") or 0) / EMU_PER_PT
    if w <= 0.0 or h <= 0.0:
        return None
    return (x, y, w, h)


def _slide_size_pt(zmap: dict[str, bytes]) -> tuple[float, float]:
    if "ppt/presentation.xml" not in zmap:
        return (960.0, 540.0)
    try:
        pres = _safe_parse_xml(zmap["ppt/presentation.xml"])
    except Exception:
        return (960.0, 540.0)
    sz = pres.find(f"{{{P_NS}}}sldSz")
    if sz is None:
        return (960.0, 540.0)
    cx = sz.get("cx", "")
    cy = sz.get("cy", "")
    sw = int(cx) / EMU_PER_PT if cx.isdigit() else 960.0
    sh = int(cy) / EMU_PER_PT if cy.isdigit() else 540.0
    return (sw, sh)


def _collect_element_rids(el: ET._Element) -> set[str]:
    rids: set[str] = set()
    prefix = f"{{{R_NS}}}"
    for node in el.iter():
        for k, v in node.attrib.items():
            if k.startswith(prefix) and v:
                rids.add(v)
    return rids


def _prune_dangling_connectors(root: ET._Element) -> None:
    surviving_ids = {nv.get("id") for nv in root.findall(f".//{{{P_NS}}}cNvPr") if nv.get("id")}
    for tag in ("stCxn", "endCxn"):
        for cxn in list(root.findall(f".//{{{A_NS}}}{tag}")):
            if cxn.get("id") not in surviving_ids:
                parent = cxn.getparent()
                if parent is not None:
                    parent.remove(cxn)


def _prune_rels_for_deleted_elements(
    zmap: dict[str, bytes],
    part_name: str,
    root: ET._Element,
    deleted_rids: set[str],
) -> int:
    if not deleted_rids:
        return 0
    surviving_rids = _collect_element_rids(root)
    orphan_rids = deleted_rids - surviving_rids
    if not orphan_rids:
        return 0
    rp = _rels_path(part_name)
    if rp not in zmap:
        return 0
    rels_root = _safe_parse_xml(zmap[rp])
    removed = 0
    for rel in list(rels_root):
        if rel.get("Id") in orphan_rids:
            rels_root.remove(rel)
            removed += 1
    if removed:
        zmap[rp] = _xml_bytes(rels_root)
    return removed


def _is_tracking_part(part_name: str) -> bool:
    return (
        part_name == "docProps/custom.xml"
        or part_name == "ppt/commentAuthors.xml"
        or part_name.startswith("docProps/thumbnail.")
        or part_name.startswith(
            (
                "ppt/tags/",
                "ppt/comments/",
                "ppt/notesSlides/",
                "ppt/notesMasters/",
                "customXml/",
                "ppt/customXml/",
            )
        )
    )


def _scrub_xlsx_blob(blob: bytes, *, scrub_text: bool = False, keep_branding: bool = False) -> tuple[bytes, bool]:
    with zipfile.ZipFile(io.BytesIO(blob), "r") as zf:
        xmap = {info.filename: zf.read(info.filename) for info in zf.infolist() if not info.is_dir()}

    changed = False
    if "docProps/core.xml" in xmap:
        xmap["docProps/core.xml"] = _build_clean_core_xml("OpenPPT Workbook")
        changed = True
    if "docProps/app.xml" in xmap:
        xmap["docProps/app.xml"] = _build_clean_app_xml()
        changed = True

    dropped: set[str] = set()
    for name in list(xmap):
        low = name.lower()
        if (
            name == "docProps/custom.xml"
            or name.startswith("docProps/thumbnail.")
            or (name.startswith("xl/comments") and low.endswith(".xml"))
            or name.startswith("xl/threadedComments/")
            or name.startswith("xl/persons/")
            or low.endswith("vbaproject.bin")
        ):
            dropped.add(name)
    for name in list(xmap):
        if name.endswith(".rels") and _owner_of_rels(name) in dropped:
            dropped.add(name)
    for name in dropped:
        xmap.pop(name, None)
        changed = True

    for rp in sorted(list(xmap)):
        if not rp.endswith(".rels"):
            continue
        owner = _owner_of_rels(rp)
        rels_root = _safe_parse_xml(xmap[rp])
        rel_changed = False
        for rel in list(rels_root):
            rtype = rel.get("Type", "")
            is_ext = rel.get("TargetMode") == "External"
            drop_rel = any(rtype.endswith(suf) for suf in _XLSX_DROP_REL_SUFFIXES)
            if not drop_rel and not is_ext:
                tgt = _resolve_rel(owner, rel.get("Target", ""))
                if tgt in dropped or tgt not in xmap:
                    drop_rel = True
            if drop_rel:
                rels_root.remove(rel)
                rel_changed = True
        if rel_changed:
            xmap[rp] = _xml_bytes(rels_root)
            changed = True

    if dropped and "[Content_Types].xml" in xmap:
        ct_root = _safe_parse_xml(xmap["[Content_Types].xml"])
        _remove_overrides(ct_root, dropped)
        xmap["[Content_Types].xml"] = _xml_bytes(ct_root)

    if scrub_text:
        for name in list(xmap):
            if not (name == "xl/sharedStrings.xml" or name.startswith("xl/worksheets/") and name.endswith(".xml")):
                continue
            root = _safe_parse_xml(xmap[name])
            for node in root.iter():
                if node.tag.rsplit("}", 1)[-1] in ("si", "is"):
                    _scrub_runs(node.findall(".//{*}t"), keep_branding)
            xmap[name] = _xml_bytes(root)
            changed = True
    if not changed:
        return blob, False

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name in sorted(xmap):
            zout.writestr(name, xmap[name])
    return out.getvalue(), True


_SCHOOL_RE = re.compile(
    r"(?:(?<![a-zA-Z])[XxＸｘ×某]{1,8}|(?:(?!大[ \u3000]*学)[\u4e00-\u9fff][ \u3000]*){2,16}?)[ \u3000]*大[ \u3000]*学(?!生|城|科)"
)
_EN_SCHOOL_RE = re.compile(r"\b(?:[A-Z][A-Za-z-]+\s+){1,5}UNIVERSITY\b|\bUNIVERSITY OF [A-Z][A-Za-z-]+(?: [A-Z][a-z-]+)?\b", re.I)
_SCHOOL_CONTEXT = re.compile(r"^.*(?:毕业于|就读于|任职于|来自|所在学校|毕业院校|就读院校|合作单位|所属单位|依托单位|联合|与|就读|考入)")


def _replace_school(match: re.Match) -> str:
    prefix = _SCHOOL_CONTEXT.match(match.group())
    return (prefix.group() if prefix else "") + "\ue000"


def _scrub_slide_pii_text(text: str, *, keep_branding: bool = False) -> str:
    s = PHONE_RE.sub("00000000000", text)
    s = EMAIL_RE.sub("contact@example.com", s)
    s = IDCARD_RE.sub("000000000000000000", s)
    s = PERSON_ROLE_RE.sub(r"\g<1>示例姓名", s)
    s = re.sub(r"((?:申报人|演讲人|主讲人|汇报者|导师|姓名|联系人|报告人|指导教授)[：:]\s*)[\u4e00-\u9fff]{2,4}(?![\u4e00-\u9fff])", r"\g<1>示例姓名", s)
    if keep_branding:
        return s
    # Protect the replacement from subsequent institution rules and repeated exports.
    s = re.sub(r"openpptx\s*大学", "\ue000", s, flags=re.I)
    s = _SCHOOL_RE.sub(_replace_school, s)
    s = _EN_SCHOOL_RE.sub("\ue000", s)
    s = MASTER_WATERMARK_RE.sub("", s)
    s = CORNER_BRAND_RE.sub("示例单位", s)
    s = INSTITUTION_RE.sub("示范单位", s)
    return s.replace("\ue000", "openpptx 大学")


def _scrub_catalog_hdr_text(text: str) -> str:
    s = _scrub_slide_pii_text(text)
    s = MIDDLE_DOT_RE.sub(" | ", s)
    return s.strip()


def _layer1_docprops_rebirth(zmap: dict[str, bytes], title: str) -> set[str]:
    dropped: set[str] = set()
    for name in list(zmap):
        if name == "docProps/custom.xml" or name.startswith("docProps/thumbnail."):
            zmap.pop(name, None)
            dropped.add(name)
        elif name.endswith(".rels") and _owner_of_rels(name) in dropped:
            zmap.pop(name, None)
            dropped.add(name)

    zmap["docProps/core.xml"] = _build_clean_core_xml(title)
    zmap["docProps/app.xml"] = _build_clean_app_xml()

    if "_rels/.rels" in zmap:
        root_rels = _safe_parse_xml(zmap["_rels/.rels"])
    else:
        root_rels = ET.Element(f"{{{REL_NS}}}Relationships", nsmap={None: REL_NS})

    has_core = False
    has_app = False
    for rel in list(root_rels):
        rtype = rel.get("Type", "")
        is_ext = rel.get("TargetMode") == "External"
        tgt = "" if is_ext else _resolve_rel("", rel.get("Target", ""))
        if rtype.endswith(("/custom-properties", "/thumbnail")) or tgt in dropped:
            root_rels.remove(rel)
            continue
        if rtype == REL_CORE_PROPS or tgt == "docProps/core.xml":
            rel.set("Type", REL_CORE_PROPS)
            rel.set("Target", "docProps/core.xml")
            has_core = True
        elif rtype == REL_APP_PROPS or tgt == "docProps/app.xml":
            rel.set("Type", REL_APP_PROPS)
            rel.set("Target", "docProps/app.xml")
            has_app = True

    if not has_core:
        ET.SubElement(root_rels, f"{{{REL_NS}}}Relationship", Id=_next_rid(root_rels), Type=REL_CORE_PROPS, Target="docProps/core.xml")
    if not has_app:
        ET.SubElement(root_rels, f"{{{REL_NS}}}Relationship", Id=_next_rid(root_rels), Type=REL_APP_PROPS, Target="docProps/app.xml")
    zmap["_rels/.rels"] = _xml_bytes(root_rels)

    if "[Content_Types].xml" in zmap:
        ct_root = _safe_parse_xml(zmap["[Content_Types].xml"])
        _remove_overrides(ct_root, dropped)
        _ensure_override(ct_root, "/docProps/core.xml", CT_CORE_PROPS)
        _ensure_override(ct_root, "/docProps/app.xml", CT_APP_PROPS)
        zmap["[Content_Types].xml"] = _xml_bytes(ct_root)

    return dropped


def _layer3_tracking_purge(zmap: dict[str, bytes]) -> tuple[set[str], int]:
    deleted: set[str] = set()
    for name in list(zmap):
        if _is_tracking_part(name):
            deleted.add(name)
    for name in list(zmap):
        if name.endswith(".rels") and _owner_of_rels(name) in deleted:
            deleted.add(name)
    for name in deleted:
        zmap.pop(name, None)

    rels_pruned = 0
    valid_rids_by_owner: dict[str, set[str]] = {}
    for rp in sorted(list(zmap)):
        if not rp.endswith(".rels"):
            continue
        owner = _owner_of_rels(rp)
        rels_root = _safe_parse_xml(zmap[rp])
        changed = False
        for rel in list(rels_root):
            rtype = rel.get("Type", "")
            is_ext = rel.get("TargetMode") == "External"
            drop_rel = any(rtype.endswith(suf) for suf in _TRACKING_REL_SUFFIXES)
            if not drop_rel and not is_ext:
                tgt = _resolve_rel(owner, rel.get("Target", ""))
                if tgt in deleted or tgt not in zmap:
                    drop_rel = True
            if drop_rel:
                rels_root.remove(rel)
                rels_pruned += 1
                changed = True
        if changed:
            zmap[rp] = _xml_bytes(rels_root)
        valid_rids_by_owner[owner] = {rel.get("Id", "") for rel in rels_root if rel.get("Id")}

    for part_name in sorted(list(zmap)):
        if not (
            part_name == "ppt/presentation.xml"
            or (
                part_name.endswith(".xml")
                and part_name.startswith(("ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/"))
            )
        ):
            continue
        root = _safe_parse_xml(zmap[part_name])
        changed = False
        for tag_name in ("notesMasterIdLst", "custDataLst", "tags"):
            for el in list(root.findall(f".//{{{P_NS}}}{tag_name}")):
                parent = el.getparent()
                if parent is not None:
                    parent.remove(el)
                    changed = True

        valid_rids = valid_rids_by_owner.get(part_name, set())
        r_prefix = f"{{{R_NS}}}"
        for node in list(root.iter()):
            if node.getparent() is None and node is not root:
                continue
            bad_attrs = [k for k, v in node.attrib.items() if k.startswith(r_prefix) and v not in valid_rids]
            if not bad_attrs:
                continue
            local_name = node.tag.split("}")[-1]
            if local_name in ("hlinkClick", "hlinkHover", "tags", "custData", "notesMasterId", "snd", "sndTgt"):
                parent = node.getparent()
                if parent is not None:
                    parent.remove(node)
                    changed = True
            else:
                for ak in bad_attrs:
                    del node.attrib[ak]
                changed = True

        if changed:
            zmap[part_name] = _xml_bytes(root)

    return deleted, rels_pruned


def _layer4_master_layout_clean(zmap: dict[str, bytes]) -> tuple[int, int]:
    removed_shapes = 0
    rels_pruned = 0
    for part_name in sorted(list(zmap)):
        if not (
            (part_name.startswith("ppt/slideMasters/") or part_name.startswith("ppt/slideLayouts/"))
            and part_name.endswith(".xml")
        ):
            continue
        root = _safe_parse_xml(zmap[part_name])
        sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            continue
        changed = False
        deleted_rids: set[str] = set()

        def _is_leak_text(txt: str) -> bool:
            return bool(
                txt
                and (
                    CORNER_BRAND_RE.search(txt)
                    or INSTITUTION_RE.search(txt)
                    or PHONE_RE.search(txt)
                    or EMAIL_RE.search(txt)
                    or MASTER_WATERMARK_RE.search(txt)
                    or DATE_STAMP_RE.match(txt)
                )
            )

        for el in list(sp_tree):
            ln = el.tag.split("}")[-1]
            if ln not in ("sp", "grpSp"):
                continue
            if el.find(f".//{{{P_NS}}}ph") is None:
                txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                if _is_leak_text(txt):
                    deleted_rids |= _collect_element_rids(el)
                    sp_tree.remove(el)
                    removed_shapes += 1
                    changed = True
                    continue
            if ln == "grpSp":
                for sub_sp in list(el.findall(f".//{{{P_NS}}}sp")):
                    if sub_sp.find(f".//{{{P_NS}}}ph") is not None:
                        continue
                    txt = "".join(t.text or "" for t in sub_sp.findall(f".//{{{A_NS}}}t")).strip()
                    if _is_leak_text(txt):
                        parent = sub_sp.getparent()
                        if parent is not None:
                            deleted_rids |= _collect_element_rids(sub_sp)
                            parent.remove(sub_sp)
                            removed_shapes += 1
                            changed = True

        if changed:
            _prune_dangling_connectors(root)
            zmap[part_name] = _xml_bytes(root)
            rels_pruned += _prune_rels_for_deleted_elements(zmap, part_name, root, deleted_rids)

    return removed_shapes, rels_pruned


def _ordered_slide_parts(zmap: dict[str, bytes]) -> list[str]:
    slide_parts = sorted(n for n in zmap if n.startswith("ppt/slides/") and n.endswith(".xml"))
    if "ppt/presentation.xml" not in zmap or "ppt/_rels/presentation.xml.rels" not in zmap:
        return slide_parts
    try:
        pres = _safe_parse_xml(zmap["ppt/presentation.xml"])
        rels = _safe_parse_xml(zmap["ppt/_rels/presentation.xml.rels"])
        r2t = {
            r.get("Id"): _resolve_rel("ppt/presentation.xml", r.get("Target", ""))
            for r in rels
            if r.get("TargetMode") != "External"
        }
        ordered: list[str] = []
        sld_lst = pres.find(f"{{{P_NS}}}sldIdLst")
        if sld_lst is not None:
            for el in sld_lst.findall(f"{{{P_NS}}}sldId"):
                tgt = r2t.get(el.get(f"{{{R_NS}}}id") or "", "")
                if tgt in zmap and tgt not in ordered:
                    ordered.append(tgt)
        for sp in slide_parts:
            if sp not in ordered:
                ordered.append(sp)
        return ordered
    except Exception:
        return slide_parts


def _media_alpha_frac(zmap: dict[str, bytes], media_part: str, cache: dict[str, float]) -> float:
    if not media_part:
        return 0.0
    if media_part in cache:
        return cache[media_part]
    blob = zmap.get(media_part)
    if not blob:
        cache[media_part] = 0.0
        return 0.0
    try:
        with Image.open(io.BytesIO(blob)) as im:
            if im.mode in ("RGBA", "LA") or "transparency" in im.info:
                rgba = im.convert("RGBA")
                tw = min(64, max(1, rgba.width))
                th = min(64, max(1, rgba.height))
                thumb = rgba.resize((tw, th), Image.Resampling.BILINEAR)
                pxs = list(thumb.getdata())
                af = sum(1 for _, _, _, a in pxs if a < 240) / max(1, len(pxs))
                cache[media_part] = round(af, 3)
            else:
                cache[media_part] = 0.0
    except Exception:
        cache[media_part] = 0.0
    return cache[media_part]


_FLARE_SKIP_RE = re.compile(r"(光效|flare|glow|light|蒙版|mask|backdrop)", re.IGNORECASE)


def _layer5_corner_logos_strip(
    zmap: dict[str, bytes],
    *,
    preserve_media: set[str] | None = None,
    media_provenance: dict[str, str] | None = None,
) -> tuple[int, int]:
    sw_pt, _ = _slide_size_pt(zmap)
    ordered_slides = _ordered_slide_parts(zmap)
    cover_closing_parts: set[str] = set()
    if len(ordered_slides) >= 2:
        cover_closing_parts = {ordered_slides[0], ordered_slides[-1]}
    elif len(ordered_slides) == 1 and ordered_slides[0] == "ppt/slides/slide1.xml":
        cover_closing_parts = {ordered_slides[0]}

    preserved = {str(p).lstrip("/") for p in (preserve_media or ()) if p}
    prov_map = {
        str(k).lstrip("/"): str(v).strip().lower()
        for k, v in (media_provenance or {}).items()
        if k and v
    }
    exempt_media = preserved | {
        p for p, pv in prov_map.items() if pv in ("engine_generated", "user_supplied")
    }

    alpha_cache: dict[str, float] = {}
    removed = 0
    rels_pruned = 0
    for part_name in sorted(list(zmap)):
        is_layout_or_master = (
            part_name.startswith(("ppt/slideLayouts/", "ppt/slideMasters/"))
            and part_name.endswith(".xml")
        )
        is_slide = part_name.startswith("ppt/slides/") and part_name.endswith(".xml")
        if not (is_slide or is_layout_or_master):
            continue
        root = _safe_parse_xml(zmap[part_name])
        sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            continue
        rp = _rels_path(part_name)
        rmap: dict[str, str] = {}
        if rp in zmap:
            try:
                for rel in _safe_parse_xml(zmap[rp]):
                    if rel.get("TargetMode") != "External":
                        rmap[rel.get("Id") or ""] = _resolve_rel(part_name, rel.get("Target", ""))
            except Exception:
                rmap = {}

        slide_txt = "".join(t.text or "" for t in sp_tree.findall(f".//{{{A_NS}}}t"))
        is_cover_or_closing = is_slide and (
            (part_name in cover_closing_parts) or bool(_CLOSING_CUE_RE.search(slide_txt))
        )
        changed = False
        deleted_rids: set[str] = set()

        for el in list(sp_tree):
            ln = el.tag.split("}")[-1]
            if ln in ("nvGrpSpPr", "grpSpPr", "extLst"):
                continue
            box = _local_xfrm_box_pt(el)
            if box is None:
                continue
            x, y, w, h = box
            txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
            in_top_right_hdr = x >= sw_pt - 255.0 and y <= 56.0 and h <= 62.0 and w <= 245.0
            in_top_left_hdr = x <= 280.0 and -6.0 <= y <= 62.0 and h <= 68.0 and w <= 460.0
            in_top_right_logo = x >= sw_pt - 210.0 and y <= 46.0 and w <= 195.0 and h <= 54.0
            in_top_right_pic_badge = (
                ln == "pic"
                and x >= sw_pt - 185.0
                and -6.0 <= y <= 56.0
                and 45.0 <= w <= 175.0
                and 14.0 <= h <= 54.0
                and (w / max(1.0, h)) >= 2.0
            )
            in_top_right_crest = (
                ln in ("pic", "grpSp")
                and x >= sw_pt - 225.0
                and -6.0 <= y <= 65.0
                and 16.0 <= w <= 190.0
                and 14.0 <= h <= 85.0
                and not txt
            )
            in_top_left_pic_badge = (
                ln == "pic"
                and x <= 280.0
                and -6.0 <= y <= 62.0
                and 40.0 <= w <= 340.0
                and 12.0 <= h <= 68.0
            )
            in_top_left_svg_crest = (
                ln == "pic"
                and x <= 95.0
                and -6.0 <= y <= 50.0
                and 16.0 <= w <= 90.0
                and 16.0 <= h <= 90.0
                and 0.75 <= (w / max(1.0, h)) <= 1.35
            )
            nv_nodes = el.findall(f".//{{{P_NS}}}cNvPr")
            if any(
                (nv.get(attr) or "").startswith(("openppt_", "nd_"))
                for nv in nv_nodes
                for attr in ("name", "descr", "title")
            ):
                continue
            cnvpr_texts = [
                f"{nv.get('name', '')} {nv.get('descr', '')} {nv.get('title', '')}".strip()
                for nv in nv_nodes
            ]
            has_flare_skip = any(_FLARE_SKIP_RE.search(s) for s in cnvpr_texts)
            has_logo_name = any(CORNER_LOGO_NAME_RE.search(s) for s in cnvpr_texts)
            has_pic_badge_attr = any(
                CNVPR_VENDOR_RE.search(s)
                or CORNER_BRAND_RE.search(s)
                or CONTEST_BADGE_RE.search(s)
                or _TOP_RIGHT_LOGO_ATTR_RE.search(s)
                for s in cnvpr_texts
            )
            has_brand_or_contest_text = bool(
                txt
                and (
                    CORNER_BRAND_RE.search(txt)
                    or INSTITUTION_RE.search(txt)
                    or CONTEST_BADGE_RE.search(txt)
                    or MASTER_WATERMARK_RE.search(txt)
                )
            )
            blips = el.findall(f".//{{{A_NS}}}blip") if ln in ("pic", "grpSp", "sp") else []
            blip = blips[0] if blips else None
            has_svg = any(
                b.find(f".//{{{ASVG_NS}}}svgBlip") is not None
                or any(c.tag.endswith("}svgBlip") for c in b.iter())
                for b in blips
            )
            media_paths = [
                mp
                for mp in (rmap.get(b.get(f"{{{R_NS}}}embed") or "", "") for b in blips)
                if mp
            ]
            if exempt_media and any(mp.lstrip("/") in exempt_media for mp in media_paths):
                continue
            media_path = media_paths[0] if media_paths else ""
            in_small_tl_emblem = (
                bool(blips)
                and x <= 72.0
                and -6.0 <= y <= 54.0
                and 14.0 <= w <= 72.0
                and 14.0 <= h <= 62.0
                and not txt
                and not has_flare_skip
            )
            in_small_tr_emblem = (
                bool(blips)
                and x >= sw_pt - 92.0
                and -6.0 <= y <= 54.0
                and 14.0 <= w <= 84.0
                and 14.0 <= h <= 62.0
                and not txt
                and not has_flare_skip
            )
            drop_el = False
            if (in_top_right_hdr or in_top_left_hdr) and has_brand_or_contest_text:
                drop_el = True
            elif in_top_right_pic_badge and (has_pic_badge_attr or has_logo_name):
                drop_el = True
            elif in_top_right_crest and not has_flare_skip and (is_layout_or_master or is_cover_or_closing) and blips:
                if has_svg or (
                    media_paths
                    and all(0.12 <= _media_alpha_frac(zmap, mp, alpha_cache) <= 0.97 for mp in media_paths)
                ):
                    drop_el = True
            elif in_top_left_svg_crest and not has_flare_skip and has_svg and (is_layout_or_master or is_cover_or_closing):
                drop_el = True
            elif in_top_left_pic_badge and not has_flare_skip:
                if has_pic_badge_attr or has_logo_name:
                    drop_el = True
                elif is_cover_or_closing:
                    if blip is not None and not has_svg:
                        if _media_alpha_frac(zmap, media_path, alpha_cache) >= 0.40:
                            drop_el = True
            elif in_top_right_logo and (has_logo_name or has_brand_or_contest_text):
                drop_el = True

            if not drop_el and (in_small_tl_emblem or in_small_tr_emblem):
                if (
                    has_svg
                    or any(_media_alpha_frac(zmap, mp, alpha_cache) >= 0.08 for mp in media_paths)
                    or (w / max(1.0, h) <= 1.45 and w * h <= 3600.0)
                ):
                    drop_el = True

            if drop_el:
                deleted_rids |= _collect_element_rids(el)
                sp_tree.remove(el)
                removed += 1
                changed = True

        if changed:
            _prune_dangling_connectors(root)
            zmap[part_name] = _xml_bytes(root)
            rels_pruned += _prune_rels_for_deleted_elements(zmap, part_name, root, deleted_rids)

    return removed, rels_pruned


def _has_dirty_cnvpr_val(val: str) -> bool:
    if not val:
        return False
    if CNVPR_VENDOR_RE.search(val) or MASTER_WATERMARK_RE.search(val) or PHONE_RE.search(val) or IDCARD_RE.search(val):
        return True
    for m in EMAIL_RE.finditer(val):
        if m.group(0).strip().lower() != "contact@example.com":
            return True
    return False


def _scrub_cnvpr_watermarks(zmap: dict[str, bytes]) -> int:
    """Scrub Selection Pane vendor/watermark/PII metadata from `<p:cNvPr>` attributes."""
    scrubbed = 0
    for part_name in sorted(list(zmap)):
        if not (
            part_name.endswith(".xml")
            and part_name.startswith(("ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/"))
        ):
            continue
        root = _safe_parse_xml(zmap[part_name])
        changed = False
        for node in root.iter():
            if node.tag.split("}")[-1] != "cNvPr":
                continue
            vals = (node.get("name", ""), node.get("descr", ""), node.get("title", ""))
            if any(_has_dirty_cnvpr_val(v) for v in vals):
                sid = node.get("id") or "1"
                node.set("name", f"Shape {sid}")
                node.attrib.pop("descr", None)
                node.attrib.pop("title", None)
                scrubbed += 1
                changed = True
        if changed:
            zmap[part_name] = _xml_bytes(root)
    return scrubbed


def _scrub_runs(nodes: list[ET._Element], keep_branding: bool) -> int:
    # Retain formatting of untouched text even if a school spans styled runs.
    from difflib import SequenceMatcher

    raw = [node.text or "" for node in nodes]
    before = "".join(raw)
    after = _scrub_slide_pii_text(before, keep_branding=keep_branding)
    if before == after:
        return 0
    spans = [i for i, val in enumerate(raw) for _ in val]
    out = [""] * len(raw)
    for op, a, b, c, d in SequenceMatcher(None, before, after).get_opcodes():
        if op == "equal":
            for j in range(a, b):
                out[spans[j]] += before[j]
        elif op != "delete":
            out[spans[min(a, len(spans)-1)]] += after[c:d]
    changed = 0
    for node, old, new in zip(nodes, raw, out):
        if old != new:
            node.text = new
            changed += 1
    return changed


def _layer6_slide_pii_scrub(zmap: dict[str, bytes], *, keep_branding: bool = False) -> int:
    scrubbed_runs = 0
    for part_name in sorted(list(zmap)):
        if not (part_name.startswith(("ppt/slides/", "ppt/slideMasters/", "ppt/slideLayouts/", "ppt/charts/", "ppt/diagrams/")) and part_name.endswith(".xml")):
            continue
        root = _safe_parse_xml(zmap[part_name])
        changed = 0
        for p_el in root.findall(f".//{{{A_NS}}}p"):
            changed += _scrub_runs(p_el.findall(f".//{{{A_NS}}}t"), keep_branding)
        for nv in root.findall(".//{*}cNvPr") + root.findall(".//{*}cSld"):
            for attr in ("name", "title", "descr"):
                value = nv.get(attr, "")
                clean = _scrub_slide_pii_text(value, keep_branding=keep_branding)
                if value != clean:
                    nv.set(attr, clean)
                    changed += 1
        if part_name.startswith("ppt/charts/"):
            for v in root.findall(".//{*}v"):
                if v.text and not v.text.isnumeric():
                    changed += _scrub_runs([v], keep_branding)
        if changed:
            scrubbed_runs += changed
            zmap[part_name] = _xml_bytes(root)
    return scrubbed_runs


def _layer7_reachability_gc(zmap: dict[str, bytes], prior_deleted: set[str]) -> set[str]:
    reachable: set[str] = {"[Content_Types].xml", "_rels/.rels"}
    queue: list[str] = ["_rels/.rels"] if "_rels/.rels" in zmap else []
    visited_rels: set[str] = set()

    while queue:
        rp = queue.pop(0)
        if rp in visited_rels or rp not in zmap:
            continue
        visited_rels.add(rp)
        reachable.add(rp)
        owner = _owner_of_rels(rp)
        try:
            r_root = _safe_parse_xml(zmap[rp])
        except Exception:
            continue
        for rel in r_root:
            if rel.get("TargetMode") == "External":
                continue
            tgt = _resolve_rel(owner, rel.get("Target", ""))
            if tgt in zmap and tgt not in reachable:
                reachable.add(tgt)
                child_rp = _rels_path(tgt)
                if child_rp in zmap:
                    queue.append(child_rp)

    gc_deleted: set[str] = set()
    for part_name in list(zmap):
        if part_name in reachable:
            continue
        if part_name.startswith(_GC_PRUNE_PREFIXES) or part_name.endswith(".rels"):
            gc_deleted.add(part_name)
            zmap.pop(part_name, None)

    all_deleted = prior_deleted | gc_deleted
    if "[Content_Types].xml" in zmap:
        ct_root = _safe_parse_xml(zmap["[Content_Types].xml"])
        for ov in list(ct_root.findall(f"{{{CT_NS}}}Override")):
            pn = (ov.get("PartName") or "").lstrip("/")
            if pn not in zmap or pn in all_deleted:
                ct_root.remove(ov)
        zmap["[Content_Types].xml"] = _xml_bytes(ct_root)

    return gc_deleted


_FONT_PART_EXTS = (".fntdata", ".odttf", ".ttf", ".otf")
_INCOMPRESSIBLE_EXTS = (
    ".png", ".jpg", ".jpeg", ".webp", ".gif",
    ".fntdata", ".odttf", ".ttf", ".otf",
    ".xlsx", ".xlsm", ".mp4", ".mp3", ".wav", ".m4a",
)

# Standard Microsoft Windows / Office built-in fonts safe to strip from ppt/fonts/ while keeping custom/calligraphy fonts
_STANDARD_STRIPPABLE_OS_EMBEDDED_FONTS: frozenset[str] = frozenset({
    "等线",
    "等线 light",
    "dengxian",
    "dengxian light",
    "微软雅黑",
    "微软雅黑 light",
    "microsoft yahei",
    "microsoft yahei light",
    "microsoft yahei ui",
    "宋体",
    "新宋体",
    "simsun",
    "nsimsun",
    "黑体",
    "simhei",
    "华文细黑",
    "stxihei",
    "楷体",
    "kaiti",
    "仿宋",
    "fangsong",
    "calibri",
    "calibri light",
    "arial",
    "times new roman",
    "consolas",
    "bahnschrift",
    "bahnschrift semibold",
    "georgia",
})


def _normalize_strip_fonts_mode(strip_embedded_fonts: str | bool) -> str:
    if isinstance(strip_embedded_fonts, bool):
        return "all" if strip_embedded_fonts else "none"
    low = str(strip_embedded_fonts or "unused").strip().lower()
    if low in ("none", "false", "0", "off", "keep"):
        return "none"
    if low in ("all", "true", "1", "force"):
        return "all"
    return "unused"


def _collect_referenced_typefaces(zmap: dict[str, bytes]) -> set[str]:
    """Collect typeface names referenced across active slides, their active layouts, charts, and diagrams."""
    used: set[str] = set()
    active_layouts: set[str] = set()
    for p, blob in zmap.items():
        if p.startswith("ppt/slides/_rels/slide") and p.endswith(".xml.rels"):
            owner = _owner_of_rels(p)
            if owner not in zmap:
                continue
            try:
                r_root = _safe_parse_xml(blob)
                for rel in r_root:
                    if rel.get("TargetMode") != "External" and (rel.get("Type") or "").endswith("/slideLayout"):
                        active_layouts.add(_resolve_rel(owner, rel.get("Target", "")))
            except Exception:
                continue

    font_tags = {
        f"{{{A_NS}}}latin",
        f"{{{A_NS}}}ea",
        f"{{{A_NS}}}cs",
        f"{{{A_NS}}}sym",
        f"{{{A_NS}}}buFont",
    }
    has_slides = any(p.startswith("ppt/slides/slide") and p.endswith(".xml") for p in zmap)
    for part_name, blob in zmap.items():
        if not part_name.endswith(".xml"):
            continue
        if part_name.startswith("ppt/slides/"):
            pass
        elif part_name.startswith("ppt/slideLayouts/"):
            if has_slides and active_layouts and part_name not in active_layouts:
                continue
        elif part_name.startswith(("ppt/charts/", "ppt/diagrams/", "ppt/theme/")):
            pass
        elif not has_slides and part_name.startswith("ppt/slideMasters/"):
            pass
        else:
            continue
        try:
            root = _safe_parse_xml(blob)
        except Exception:
            continue
        for el in root.iter():
            if el.tag in font_tags or el.tag.split("}")[-1] in ("latin", "ea", "cs", "sym", "buFont"):
                tf = (el.get("typeface") or "").strip()
                if tf and not tf.startswith("+"):
                    used.add(tf)
    return used


def _prune_font_content_types(zmap: dict[str, bytes], removed_parts: set[str]) -> None:
    if "[Content_Types].xml" not in zmap:
        return
    ct_root = _safe_parse_xml(zmap["[Content_Types].xml"])
    changed = False
    if removed_parts:
        norm_removed = {p.lstrip("/") for p in removed_parts}
        for ov in list(ct_root.findall(f"{{{CT_NS}}}Override")):
            pn = (ov.get("PartName") or "").lstrip("/")
            if pn in norm_removed or (pn.startswith("ppt/fonts/") and pn not in zmap):
                ct_root.remove(ov)
                changed = True
    remaining_exts = {
        posixpath.splitext(p)[1].lstrip(".").lower()
        for p in zmap
        if "." in posixpath.basename(p)
    }
    for df in list(ct_root.findall(f"{{{CT_NS}}}Default")):
        ext = (df.get("Extension") or "").strip().lower()
        if ext in ("fntdata", "odttf") and ext not in remaining_exts:
            ct_root.remove(df)
            changed = True
    if changed:
        zmap["[Content_Types].xml"] = _xml_bytes(ct_root)


def _layer_strip_embedded_fonts(zmap: dict[str, bytes]) -> tuple[int, int]:
    """Unconditionally remove all embedded font parts and references in presentation/rels/Content_Types."""
    removed_count = 0
    freed_bytes = 0
    removed_parts: set[str] = set()
    for name in list(zmap):
        if name.startswith("ppt/fonts/") and name.lower().endswith(_FONT_PART_EXTS):
            blob = zmap.pop(name)
            removed_parts.add(name)
            removed_count += 1
            freed_bytes += len(blob)
        elif name.startswith("ppt/fonts/") and name.endswith(".rels"):
            zmap.pop(name, None)
            removed_parts.add(name)

    if "ppt/presentation.xml" in zmap:
        pres_root = _safe_parse_xml(zmap["ppt/presentation.xml"])
        pres_changed = False
        for lst in list(pres_root.findall(f".//{{{P_NS}}}embeddedFontLst")):
            parent = lst.getparent()
            if parent is not None:
                parent.remove(lst)
                pres_changed = True
        if pres_changed:
            zmap["ppt/presentation.xml"] = _xml_bytes(pres_root)

    if "ppt/_rels/presentation.xml.rels" in zmap:
        rels_root = _safe_parse_xml(zmap["ppt/_rels/presentation.xml.rels"])
        rels_changed = False
        for rel in list(rels_root):
            rtype = (rel.get("Type") or "").rstrip("/")
            is_ext = rel.get("TargetMode") == "External"
            tgt = "" if is_ext else _resolve_rel("ppt/presentation.xml", rel.get("Target", ""))
            if rtype.endswith("/font") or tgt.startswith("ppt/fonts/"):
                rels_root.remove(rel)
                rels_changed = True
        if rels_changed:
            zmap["ppt/_rels/presentation.xml.rels"] = _xml_bytes(rels_root)

    _prune_font_content_types(zmap, removed_parts)
    return removed_count, freed_bytes


def _strip_unused_embedded_fonts(zmap: dict[str, bytes]) -> tuple[int, int]:
    """Remove only embedded fonts whose typeface is unused in remaining slides/layouts/masters/themes."""
    used_typefaces = _collect_referenced_typefaces(zmap)
    used_lower = {tf.lower() for tf in used_typefaces}

    rels_path = "ppt/_rels/presentation.xml.rels"
    rid_to_target: dict[str, str] = {}
    if rels_path in zmap:
        try:
            rels_root = _safe_parse_xml(zmap[rels_path])
            for rel in rels_root:
                if rel.get("TargetMode") != "External" and rel.get("Id"):
                    rid_to_target[rel.get("Id") or ""] = _resolve_rel("ppt/presentation.xml", rel.get("Target", ""))
        except Exception:
            rid_to_target = {}

    kept_rids: set[str] = set()
    kept_font_parts: set[str] = set()
    r_prefix = f"{{{R_NS}}}"

    if "ppt/presentation.xml" in zmap:
        pres_root = _safe_parse_xml(zmap["ppt/presentation.xml"])
        pres_changed = False
        for ef_lst in list(pres_root.findall(f".//{{{P_NS}}}embeddedFontLst")):
            for ef in list(ef_lst.findall(f"{{{P_NS}}}embeddedFont")):
                f_el = ef.find(f"{{{P_NS}}}font")
                tf = (f_el.get("typeface") or "").strip() if f_el is not None else ""
                ef_rids: set[str] = set()
                for child in ef:
                    for ak, av in child.attrib.items():
                        if ak.startswith(r_prefix) and av:
                            ef_rids.add(av)
                tf_low = tf.lower()
                is_used = (
                    bool(tf)
                    and tf_low not in _STANDARD_STRIPPABLE_OS_EMBEDDED_FONTS
                    and (tf in used_typefaces or tf_low in used_lower)
                )
                if is_used:
                    kept_rids |= ef_rids
                    for rid in ef_rids:
                        tgt = rid_to_target.get(rid, "")
                        if tgt:
                            kept_font_parts.add(tgt)
                else:
                    ef_lst.remove(ef)
                    pres_changed = True
            if len(ef_lst) == 0:
                parent = ef_lst.getparent()
                if parent is not None:
                    parent.remove(ef_lst)
                    pres_changed = True
        if pres_changed:
            zmap["ppt/presentation.xml"] = _xml_bytes(pres_root)

    if rels_path in zmap:
        rels_root = _safe_parse_xml(zmap[rels_path])
        rels_changed = False
        for rel in list(rels_root):
            rid = rel.get("Id") or ""
            rtype = (rel.get("Type") or "").rstrip("/")
            is_ext = rel.get("TargetMode") == "External"
            tgt = "" if is_ext else _resolve_rel("ppt/presentation.xml", rel.get("Target", ""))
            if (rtype.endswith("/font") or tgt.startswith("ppt/fonts/")) and rid not in kept_rids:
                rels_root.remove(rel)
                rels_changed = True
        if rels_changed:
            zmap[rels_path] = _xml_bytes(rels_root)

    removed_count = 0
    freed_bytes = 0
    removed_parts: set[str] = set()
    for name in list(zmap):
        if name.startswith("ppt/fonts/") and name.lower().endswith(_FONT_PART_EXTS) and name not in kept_font_parts:
            blob = zmap.pop(name)
            removed_parts.add(name)
            removed_count += 1
            freed_bytes += len(blob)
    for name in list(zmap):
        if name.startswith("ppt/fonts/") and name.endswith(".rels") and _owner_of_rels(name) in removed_parts:
            zmap.pop(name, None)
            removed_parts.add(name)

    _prune_font_content_types(zmap, removed_parts)
    return removed_count, freed_bytes


def sanitize_pptx_zmap(
    zmap: dict[str, bytes],
    *,
    title: str = "OpenPPT Presentation",
    scrub_slide_pii: bool = True,
    strip_corner_logos: bool = True,
    keep_branding: bool = False,
    strip_embedded_fonts: str | bool = "unused",
    preserve_media: set[str] | None = None,
    media_provenance: dict[str, str] | None = None,
) -> dict[str, Any]:
    """Run 7-layer privacy sanitization in place on an OOXML part map."""
    if scrub_slide_pii:
        title = _scrub_slide_pii_text(title, keep_branding=keep_branding)
    deleted_parts = _layer1_docprops_rebirth(zmap, title=title)

    xlsx_scrubbed = 0
    for part_name in sorted(list(zmap)):
        if part_name.startswith("ppt/embeddings/") and part_name.lower().endswith((".xlsx", ".xlsm")):
            new_blob, changed = _scrub_xlsx_blob(zmap[part_name], scrub_text=scrub_slide_pii, keep_branding=keep_branding)
            zmap[part_name] = new_blob
            if changed:
                xlsx_scrubbed += 1

    tracking_deleted, l3_rels = _layer3_tracking_purge(zmap)
    deleted_parts |= tracking_deleted

    image_stats = {}
    if scrub_slide_pii:
        from .portraits import replace_portraits
        image_stats = replace_portraits(
            zmap,
            preserve_media=preserve_media,
            media_provenance=media_provenance,
        )

    if keep_branding:
        master_removed, l4_rels = (0, 0)
        corner_removed, l5_rels = (0, 0)
        cnvpr_scrubbed = 0
    else:
        master_removed, l4_rels = _layer4_master_layout_clean(zmap)
        corner_removed, l5_rels = (
            _layer5_corner_logos_strip(
                zmap,
                preserve_media=preserve_media,
                media_provenance=media_provenance,
            )
            if strip_corner_logos
            else (0, 0)
        )
        cnvpr_scrubbed = _scrub_cnvpr_watermarks(zmap)

    # Detect donor logos and watermarks against the original labels first.
    pii_runs = _layer6_slide_pii_scrub(zmap, keep_branding=keep_branding) if scrub_slide_pii else 0

    font_mode = _normalize_strip_fonts_mode(strip_embedded_fonts)
    parts_before_fonts = set(zmap)
    if font_mode == "all":
        font_removed, font_bytes_freed = _layer_strip_embedded_fonts(zmap)
    elif font_mode == "unused":
        font_removed, font_bytes_freed = _strip_unused_embedded_fonts(zmap)
    else:
        font_removed, font_bytes_freed = (0, 0)
    deleted_parts |= (parts_before_fonts - set(zmap))

    gc_deleted = _layer7_reachability_gc(zmap, deleted_parts)
    deleted_parts |= gc_deleted

    return {
        "keep_branding": keep_branding,
        "docprops_reborn": True,
        "xlsx_scrubbed": xlsx_scrubbed,
        "tracking_parts_deleted": len(tracking_deleted),
        "rels_pruned": l3_rels + l4_rels + l5_rels,
        "master_layout_shapes_removed": master_removed,
        "corner_logos_removed": corner_removed,
        "cnvpr_watermarks_scrubbed": cnvpr_scrubbed,
        "slide_pii_runs_scrubbed": pii_runs,
        "embedded_fonts_mode": font_mode,
        "embedded_fonts_removed": font_removed,
        "embedded_font_bytes_freed": font_bytes_freed,
        **image_stats,
        "orphan_parts_gc": len(gc_deleted),
        "deleted_parts": sorted(deleted_parts),
    }


def sanitize_pptx_file(
    src_pptx: str | Path,
    out_pptx: str | Path | None = None,
    *,
    title: str = "OpenPPT Presentation",
    scrub_slide_pii: bool = True,
    strip_corner_logos: bool = True,
    keep_branding: bool = False,
    strip_embedded_fonts: str | bool = "unused",
    preserve_media: set[str] | None = None,
    media_provenance: dict[str, str] | None = None,
) -> dict[str, Any]:
    """Read a `.pptx` archive, run 7-layer sanitization, and write to `out_pptx` (or in place)."""
    src = Path(src_pptx).resolve()
    dst = Path(out_pptx).resolve() if out_pptx is not None else src
    with zipfile.ZipFile(str(src), "r") as zf:
        zmap = {info.filename: zf.read(info.filename) for info in zf.infolist() if not info.is_dir()}

    stats = sanitize_pptx_zmap(
        zmap,
        title=title,
        scrub_slide_pii=scrub_slide_pii,
        strip_corner_logos=strip_corner_logos,
        keep_branding=keep_branding,
        strip_embedded_fonts=strip_embedded_fonts,
        preserve_media=preserve_media,
        media_provenance=media_provenance,
    )
    dst.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(str(dst), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name in sorted(zmap):
            ctype = zipfile.ZIP_STORED if name.lower().endswith(_INCOMPRESSIBLE_EXTS) else zipfile.ZIP_DEFLATED
            zout.writestr(name, zmap[name], compress_type=ctype)

    return {
        "src_pptx": str(src),
        "out_pptx": str(dst),
        **stats,
    }


def _inspect_core_creators(core_blob: bytes, prefix: str, allowed: set[str]) -> list[str]:
    issues: list[str] = []
    try:
        root = _safe_parse_xml(core_blob)
    except Exception:
        return issues
    for el in root:
        ln = el.tag.split("}")[-1]
        if ln in ("creator", "lastModifiedBy"):
            val = (el.text or "").strip()
            if val and val not in allowed:
                issues.append(f"{prefix}:{ln}={val}")
    return issues


def audit_pptx_privacy(pptx_path: str | Path) -> dict[str, Any]:
    """Audit a `.pptx` package for residual creators, tracking parts, XLSX leaks, and slide/master PII."""
    src = Path(pptx_path).resolve()
    with zipfile.ZipFile(str(src), "r") as zf:
        zmap = {info.filename: zf.read(info.filename) for info in zf.infolist() if not info.is_dir()}

    bad_creators: list[str] = []
    if "docProps/core.xml" in zmap:
        bad_creators.extend(_inspect_core_creators(zmap["docProps/core.xml"], "docProps/core.xml", {"OpenPPT"}))

    xlsx_bad_creators: list[str] = []
    tracking_parts: list[str] = []

    for part_name in sorted(zmap):
        if _is_tracking_part(part_name):
            tracking_parts.append(part_name)
        if part_name.startswith("ppt/embeddings/") and part_name.lower().endswith((".xlsx", ".xlsm")):
            try:
                with zipfile.ZipFile(io.BytesIO(zmap[part_name]), "r") as xzf:
                    for info in xzf.infolist():
                        if info.is_dir():
                            continue
                        iname = info.filename
                        ilow = iname.lower()
                        if iname == "docProps/core.xml":
                            xlsx_bad_creators.extend(
                                _inspect_core_creators(
                                    xzf.read(iname),
                                    f"{part_name}:docProps/core.xml",
                                    {"OpenPPT", "openpyxl"},
                                )
                            )
                        elif (
                            iname == "docProps/custom.xml"
                            or (iname.startswith("xl/comments") and ilow.endswith(".xml"))
                            or iname.startswith(("xl/threadedComments/", "xl/persons/"))
                            or ilow.endswith("vbaproject.bin")
                        ):
                            tracking_parts.append(f"{part_name}:{iname}")
            except zipfile.BadZipFile:
                continue

    pii_hits: list[str] = []
    master_pii_patterns = (
        ("phone", PHONE_RE),
        ("email", EMAIL_RE),
        ("idcard", IDCARD_RE),
        ("corner_brand", CORNER_BRAND_RE),
    )
    slide_global_patterns = (
        ("university", _SCHOOL_RE),
        ("phone", PHONE_RE),
        ("email", EMAIL_RE),
        ("idcard", IDCARD_RE),
        ("master_watermark", MASTER_WATERMARK_RE),
    )
    for part_name in sorted(zmap):
        if not (
            part_name.endswith(".xml")
            and part_name.startswith(("ppt/slides/", "ppt/slideMasters/", "ppt/slideLayouts/"))
        ):
            continue
        try:
            root = _safe_parse_xml(zmap[part_name])
        except Exception:
            continue
        seen_hits: set[tuple[str, str]] = set()
        candidates: list[str] = []
        corner_candidates: list[str] = []
        sw_pt, _ = _slide_size_pt(zmap)
        sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is not None:
            for el in sp_tree:
                el_ln = el.tag.split("}")[-1]
                if el_ln not in ("grpSp", "sp", "pic"):
                    continue
                box = _local_xfrm_box_pt(el)
                if box is not None:
                    gx, gy, gw, gh = box
                    if gy <= 62.0 and gh <= 68.0 and (gx >= sw_pt - 255.0 or (gx <= 280.0 and gw <= 460.0)):
                        g_txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                        if g_txt:
                            corner_candidates.append(g_txt)
        for sp in root.findall(f".//{{{P_NS}}}sp"):
            sp_txt = "".join(t.text or "" for t in sp.findall(f".//{{{A_NS}}}t")).strip()
            if sp_txt:
                candidates.append(sp_txt)
        for p_el in root.findall(f".//{{{A_NS}}}p"):
            p_txt = "".join(t.text or "" for t in p_el.findall(f".//{{{A_NS}}}t")).strip()
            if p_txt:
                candidates.append(p_txt)

        if part_name.startswith(("ppt/slideMasters/", "ppt/slideLayouts/")):
            scan_pairs = [(txt, master_pii_patterns) for txt in candidates]
        else:
            scan_pairs = [(txt, slide_global_patterns) for txt in candidates] + [
                (txt, (("corner_brand", CORNER_BRAND_RE), ("contest_badge", CONTEST_BADGE_RE)))
                for txt in corner_candidates
            ]

        for txt, pat_group in scan_pairs:
            for label, rx in pat_group:
                for m in rx.finditer(txt):
                    hit_val = m.group(0).strip()
                    if label == "email" and hit_val.lower() == "contact@example.com":
                        continue
                    key = (label, hit_val)
                    if key not in seen_hits:
                        seen_hits.add(key)
                        pii_hits.append(f"{part_name}:{label}:{hit_val}")

        cnvpr_patterns = (
            ("cnvpr", CNVPR_VENDOR_RE),
            ("cnvpr", MASTER_WATERMARK_RE),
            ("cnvpr", PHONE_RE),
            ("cnvpr", EMAIL_RE),
            ("cnvpr", IDCARD_RE),
        )
        for node in root.iter():
            if node.tag.split("}")[-1] != "cNvPr":
                continue
            for attr_name in ("name", "descr", "title"):
                aval = (node.get(attr_name) or "").strip()
                if not aval:
                    continue
                for label, rx in cnvpr_patterns:
                    for m in rx.finditer(aval):
                        hit_val = m.group(0).strip()
                        if rx is EMAIL_RE and hit_val.lower() == "contact@example.com":
                            continue
                        key = (label, aval)
                        if key not in seen_hits:
                            seen_hits.add(key)
                            pii_hits.append(f"{part_name}:cnvpr:{aval}")

    total_issues = len(bad_creators) + len(xlsx_bad_creators) + len(tracking_parts) + len(pii_hits)
    return {
        "privacy_issues": total_issues,
        "bad_creators": bad_creators,
        "xlsx_bad_creators": xlsx_bad_creators,
        "tracking_parts": tracking_parts,
        "pii_hits": pii_hits,
    }


def sanitize_catalog_json(json_path: str | Path, out_path: str | Path | None = None) -> dict[str, Any]:
    """Scrub PII, institution names, brands, and middle dots in catalog `hdr` fields while preserving lookup keys."""
    src = Path(json_path).resolve()
    dst = Path(out_path).resolve() if out_path is not None else src
    raw_text = src.read_text(encoding="utf-8")
    data = json.loads(raw_text)

    decks_scanned = 0
    slides_scanned = 0
    hdrs_scrubbed = 0

    for deck in data.get("decks") or []:
        if not isinstance(deck, dict):
            continue
        decks_scanned += 1
        for slide in deck.get("slides") or []:
            if not isinstance(slide, dict):
                continue
            slides_scanned += 1
            if "hdr" in slide and isinstance(slide["hdr"], str):
                old_hdr = slide["hdr"]
                new_hdr = _scrub_catalog_hdr_text(old_hdr)
                if new_hdr != old_hdr:
                    slide["hdr"] = new_hdr
                    hdrs_scrubbed += 1

    for cap in data.get("capsules") or []:
        if not isinstance(cap, dict):
            continue
        if "hdr" in cap and isinstance(cap["hdr"], str):
            old_hdr = cap["hdr"]
            new_hdr = _scrub_catalog_hdr_text(old_hdr)
            if new_hdr != old_hdr:
                cap["hdr"] = new_hdr
                hdrs_scrubbed += 1
        for slide in cap.get("slides") or []:
            if not isinstance(slide, dict):
                continue
            slides_scanned += 1
            if "hdr" in slide and isinstance(slide["hdr"], str):
                old_hdr = slide["hdr"]
                new_hdr = _scrub_catalog_hdr_text(old_hdr)
                if new_hdr != old_hdr:
                    slide["hdr"] = new_hdr
                    hdrs_scrubbed += 1

    is_pretty = "\n" in raw_text[:500]
    if is_pretty:
        dumped = json.dumps(data, ensure_ascii=False, indent=2) + ("\n" if raw_text.endswith("\n") else "")
    else:
        dumped = json.dumps(data, ensure_ascii=False, separators=(",", ":"))
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(dumped, encoding="utf-8")

    return {
        "src_json": str(src),
        "out_json": str(dst),
        "decks_scanned": decks_scanned,
        "slides_scanned": slides_scanned,
        "hdrs_scrubbed": hdrs_scrubbed,
    }


def sanitize_vault_directory(
    folder: str | Path,
    *,
    out_folder: str | Path | None = None,
    recursive: bool = True,
) -> dict[str, Any]:
    """Batch-sanitize every `.pptx` in `folder` with full slide PII and corner logo scrubbing."""
    src_dir = Path(folder).resolve()
    dst_dir = Path(out_folder).resolve() if out_folder is not None else src_dir
    pattern = "**/*.pptx" if recursive else "*.pptx"
    files = sorted(p for p in src_dir.glob(pattern) if p.is_file() and not p.name.startswith("~$"))

    results: list[dict[str, Any]] = []
    for src_p in files:
        rel = src_p.relative_to(src_dir)
        dst_p = dst_dir / rel
        res = sanitize_pptx_file(
            src_p,
            dst_p,
            scrub_slide_pii=True,
            strip_corner_logos=True,
        )
        results.append(res)

    return {
        "folder": str(src_dir),
        "out_folder": str(dst_dir),
        "files_processed": len(results),
        "results": results,
    }

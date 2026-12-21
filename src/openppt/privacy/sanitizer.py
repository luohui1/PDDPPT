"""Deep 7-layer OOXML/XLSX/metadata/fingerprint privacy sanitizer and auditor."""
from __future__ import annotations

import hashlib
import io
import json
from pathlib import Path
import posixpath
import re
from typing import Any
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..ooxml.package import A_NS, CT_NS, P_NS, R_NS, REL_NS
from .vendor_lexicon import (
    SIGNATURE_LINE_RE,
    VENDOR_ANYWHERE_RE,
    VENDOR_META_RE,
    VendorEdit,
    clean_vendor_meta,
    find_vendor_hits,
    vendor_text_edits,
)

EMU_PER_PT = 12700.0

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
    r"((?:项目负责人|负责人|指导老师|指导教师|汇报人|答辩人|申请人|团队成员)[：:\s]*)([\u4e00-\u9fa5]{2,4})"
)
INSTITUTION_RE = re.compile(
    r"((?:中国科学院|中国工程院|中科院)|[\u4e00-\u9fa5]{2,10}(?:大学(?!生|城|科)|学院|医院|研究所|研究院|重点实验室))"
)
# School / academy / logo-prompt corner text plus every template-vendor mark (vendor list: privacy.vendor_lexicon only).
CORNER_BRAND_RE = re.compile(
    r"((?:中国科学院|中国工程院|中科院)|[\u4e00-\u9fa5]{2,10}(?:大学(?!生|城|科)|学院)|zhong\s*guo.*xue\s*yuan|chinese\s*academy\s*of\s*sciences|your\s*logo|您的单位标志|单位标志|请输入\s*logo|添加\s*logo|^\s*logo\s*$|智慧树|"
    + VENDOR_ANYWHERE_RE.pattern
    + ")",
    re.IGNORECASE,
)
CONTEST_OR_UNIV_EMBLEM_RE = re.compile(
    r"(互联网\s*[\+＋]|中国国际[“\"']?互联网|创新创业大赛|大学生创新大赛|创业计划竞赛|挑战杯|创青春|[a-z]{3,20}(?:\s+[a-z]{2,20}){0,3}\s+university\b|\buniversity\s+of\s+[a-z]{3,20})",
    re.IGNORECASE,
)
CORNER_PLACEHOLDER_LOGO_RE = re.compile(
    r"(logo|您的单位|单位标志|校徽|在此放入|某某大学|某某学院|某某科技|公司标志|企业标志|学校标志)",
    re.IGNORECASE,
)
_GRP_LOGO_ALLOW_TEXT_RE = re.compile(
    r"(logo|您的单位|单位标志|校徽|在此放入|中国科学院|中科院|大学(?!生|城|科)|学院|公司|科技|集团|研究院|研究所|医院|实验室|像素答辩|互联网\s*[\+＋]|创新创业大赛|大学生创新大赛|创业计划竞赛|挑战杯|创青春|university)",
    re.IGNORECASE,
)
_SECTION_BADGE_ONLY_RE = re.compile(
    r"^(?:0?[1-9]|1[0-9]|20|PART\s*0?\d{1,2}|(?:CH|CHAPTER|SEC|SECTION|STEP|NO\.?)\s*0?\d{1,2})$",
    re.IGNORECASE,
)
_ENGINE_OWNED_TOKENS: tuple[str, ...] = (
    "user_emblem_main",
    "user_emblem_",
    "useremblem",
    "openppt_",
    "hud_",
    "sci_hdr_",
    "sci_cov_",
    "sci_corner_",
    "bento_",
    "nav_pill_",
    "pedestal_",
    "chflr_",
    "chhdr_",
    "chped_",
    "charr_",
)
_EXEMPT_EMAIL_DOMAINS: frozenset[str] = frozenset({
    "example",
    "example.com",
    "example.org",
    "example.net",
    "test.com",
    "test.org",
    "test.net",
    "yourdomain.com",
    "domain.com",
    "localhost",
})
_EXEMPT_EMAIL_SUFFIXES: tuple[str, ...] = (
    ".example",
    ".example.com",
    ".example.org",
    ".example.net",
    ".test",
    ".invalid",
    ".localhost",
)
DATE_STAMP_RE = re.compile(r"^\s*20\d{2}[/-]\d{1,2}[/-]\d{1,2}\s*$")
# Template-vendor / stock-site marks in text (single source: privacy.vendor_lexicon).
MASTER_WATERMARK_RE = re.compile(VENDOR_ANYWHERE_RE.pattern, re.IGNORECASE)
CORNER_LOGO_NAME_RE = re.compile(r"(logo|校徽|学校|badge|emblem|crest|seal|watermark|水印)", re.IGNORECASE)
# Vendor marks in shape names / alt text / theme & layout names / link targets (privacy.vendor_lexicon).
CNVPR_VENDOR_RE = VENDOR_META_RE
_TOP_RIGHT_LOGO_ATTR_RE = re.compile(r"(?:\blogo\b|校徽)", re.IGNORECASE)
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


def _scrub_xlsx_blob(blob: bytes) -> tuple[bytes, bool]:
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

    if not changed:
        return blob, False

    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name in sorted(xmap):
            zout.writestr(name, xmap[name])
    return out.getvalue(), True


def _is_exempt_placeholder_email(email_str: str, context_text: str = "") -> bool:
    """Return True for RFC-2606 / placeholder dummy email addresses (`*.example`, `example.com/org/net`, `test.com`, `yourdomain.com`)."""
    low = (email_str or "").strip().lower()
    if "@" not in low:
        return False
    if low == "contact@example.com":
        return True
    _local, domain = low.rsplit("@", 1)
    domain = domain.strip(".")
    if not (domain in _EXEMPT_EMAIL_DOMAINS or domain.endswith(_EXEMPT_EMAIL_SUFFIXES)):
        return False
    # If embedded inside a raw multi-PII donor identity block (simultaneous mobile phone + 18-digit ID card), treat as donor PII
    if context_text and PHONE_RE.search(context_text) and IDCARD_RE.search(context_text):
        return False
    return True


def _scrub_slide_pii_text(text: str) -> str:
    s = EMAIL_RE.sub(
        lambda m: m.group(0) if _is_exempt_placeholder_email(m.group(0), text) else "contact@example.com",
        text,
    )
    s = PHONE_RE.sub("00000000000", s)
    s = IDCARD_RE.sub("000000000000000000", s)
    s = PERSON_ROLE_RE.sub(r"\g<1>示例姓名", s)
    s = MASTER_WATERMARK_RE.sub("", s)
    s = CORNER_BRAND_RE.sub("示例单位", s)
    s = INSTITUTION_RE.sub("示范单位", s)
    return s


def _scrub_catalog_hdr_text(text: str) -> str:
    s = EMAIL_RE.sub(
        lambda m: m.group(0) if _is_exempt_placeholder_email(m.group(0), text) else "contact@example.com",
        text,
    )
    s = PHONE_RE.sub("00000000000", s)
    s = IDCARD_RE.sub("000000000000000000", s)
    s = PERSON_ROLE_RE.sub(r"\g<1>示例姓名", s)
    s = INSTITUTION_RE.sub("示范高校", s)
    s = CORNER_BRAND_RE.sub("示例单位", s)
    s = MASTER_WATERMARK_RE.sub("示例单位", s)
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
            if not txt:
                return False
            has_non_exempt_email = any(
                not _is_exempt_placeholder_email(m.group(0), txt)
                for m in EMAIL_RE.finditer(txt)
            )
            return bool(
                CORNER_BRAND_RE.search(txt)
                or INSTITUTION_RE.search(txt)
                or PHONE_RE.search(txt)
                or has_non_exempt_email
                or MASTER_WATERMARK_RE.search(txt)
                or DATE_STAMP_RE.match(txt)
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
    """Return `ppt/slides/*.xml` in presentation order (falling back to numeric filename sort)."""
    all_slides = [
        p
        for p in zmap
        if p.startswith("ppt/slides/") and p.endswith(".xml") and "/_rels/" not in p
    ]
    if not all_slides:
        return []

    ordered: list[str] = []
    seen: set[str] = set()
    if "ppt/presentation.xml" in zmap and "ppt/_rels/presentation.xml.rels" in zmap:
        try:
            pres = _safe_parse_xml(zmap["ppt/presentation.xml"])
            rels = _safe_parse_xml(zmap["ppt/_rels/presentation.xml.rels"])
            r2t = {
                r.get("Id", ""): _resolve_rel("ppt/presentation.xml", r.get("Target", ""))
                for r in rels
                if r.get("TargetMode") != "External"
            }
            sld_lst = pres.find(f"{{{P_NS}}}sldIdLst")
            if sld_lst is not None:
                for el in sld_lst.findall(f"{{{P_NS}}}sldId"):
                    tgt = r2t.get(el.get(f"{{{R_NS}}}id", ""), "")
                    if tgt in zmap and tgt not in seen:
                        ordered.append(tgt)
                        seen.add(tgt)
        except Exception:
            pass

    def _nat_key(p: str) -> tuple[int, str]:
        m = re.search(r"(\d+)\.xml$", p)
        return (int(m.group(1)) if m else 999999, p)

    for p in sorted(all_slides, key=_nat_key):
        if p not in seen:
            ordered.append(p)
            seen.add(p)
    return ordered


def _world_xfrm_box_pt(
    el: ET._Element,
    tx: float = 0.0,
    ty: float = 0.0,
    sx: float = 1.0,
    sy: float = 1.0,
) -> tuple[float, float, float, float] | None:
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
    ww = w * sx
    wh = h * sy
    if ww <= 0.0 or wh <= 0.0:
        return None
    return (tx + x * sx, ty + y * sy, ww, wh)


def _child_group_transform(
    grp_el: ET._Element,
    grp_world_box: tuple[float, float, float, float],
    sx: float,
    sy: float,
) -> tuple[float, float, float, float]:
    xf = grp_el.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
    ch_tx, ch_ty, ch_sx, ch_sy = grp_world_box[0], grp_world_box[1], sx, sy
    if xf is not None:
        ext = xf.find(f"{{{A_NS}}}ext")
        ch_ext = xf.find(f"{{{A_NS}}}chExt")
        ch_off = xf.find(f"{{{A_NS}}}chOff")
        if ext is not None and ch_ext is not None:
            ew = int(ext.get("cx", "0") or 0)
            eh = int(ext.get("cy", "0") or 0)
            cw = int(ch_ext.get("cx", "0") or 0)
            ch_h = int(ch_ext.get("cy", "0") or 0)
            if cw > 0 and ew > 0:
                ch_sx = sx * (ew / float(cw))
            if ch_h > 0 and eh > 0:
                ch_sy = sy * (eh / float(ch_h))
        if ch_off is not None:
            cx0 = int(ch_off.get("x", "0") or 0) / EMU_PER_PT
            cy0 = int(ch_off.get("y", "0") or 0) / EMU_PER_PT
            ch_tx = grp_world_box[0] - cx0 * ch_sx
            ch_ty = grp_world_box[1] - cy0 * ch_sy
    return (ch_tx, ch_ty, ch_sx, ch_sy)


def _max_element_font_pt(el: ET._Element) -> float:
    max_pt = 0.0
    for tag in ("rPr", "defRPr"):
        for rpr in el.findall(f".//{{{A_NS}}}{tag}"):
            sz = rpr.get("sz") or ""
            if sz.isdigit():
                val = int(sz) / 100.0
                if val > max_pt:
                    max_pt = val
    return max_pt


def _is_engine_owned_element(el: ET._Element, media_parts: list[str]) -> bool:
    for mp in media_parts:
        low_mp = mp.lower()
        if any(tok in low_mp for tok in _ENGINE_OWNED_TOKENS):
            return True
    for nv in el.findall(f".//{{{P_NS}}}cNvPr"):
        for attr in ("name", "descr", "title"):
            val = (nv.get(attr) or "").strip().lower()
            if val and any(tok in val for tok in _ENGINE_OWNED_TOKENS):
                return True
    return False


def _extract_element_media_parts(
    el: ET._Element,
    rid_to_media: dict[str, str],
) -> tuple[list[str], bool]:
    """Return `(media_parts, has_tiled_fill)` for `<p:pic>`, `<p:grpSp>` containing pics/blips, or `<p:sp>` blipFill."""
    ln = el.tag.split("}")[-1]
    media_parts: list[str] = []
    has_tiled = False

    if ln == "pic":
        for bf in el.findall(f".//{{{P_NS}}}blipFill") + el.findall(f".//{{{A_NS}}}blipFill"):
            if bf.find(f"{{{A_NS}}}tile") is not None:
                has_tiled = True
        for blip in el.findall(f".//{{{A_NS}}}blip"):
            rid = blip.get(f"{{{R_NS}}}embed", "")
            mp = rid_to_media.get(rid, "")
            if mp:
                media_parts.append(mp)
    elif ln == "sp":
        bf = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill")
        if bf is not None:
            if bf.find(f"{{{A_NS}}}tile") is not None:
                has_tiled = True
            blip = bf.find(f".//{{{A_NS}}}blip")
            rid = blip.get(f"{{{R_NS}}}embed", "") if blip is not None else ""
            mp = rid_to_media.get(rid, "")
            if mp:
                media_parts.append(mp)
    elif ln == "grpSp":
        for pic_child in el.findall(f".//{{{P_NS}}}pic"):
            for bf in pic_child.findall(f".//{{{P_NS}}}blipFill") + pic_child.findall(f".//{{{A_NS}}}blipFill"):
                if bf.find(f"{{{A_NS}}}tile") is not None:
                    has_tiled = True
            for blip in pic_child.findall(f".//{{{A_NS}}}blip"):
                rid = blip.get(f"{{{R_NS}}}embed", "")
                mp = rid_to_media.get(rid, "")
                if mp:
                    media_parts.append(mp)
        for sp_child in el.findall(f".//{{{P_NS}}}sp"):
            bf = sp_child.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill")
            if bf is not None:
                if bf.find(f"{{{A_NS}}}tile") is not None:
                    has_tiled = True
                blip = bf.find(f".//{{{A_NS}}}blip")
                rid = blip.get(f"{{{R_NS}}}embed", "") if blip is not None else ""
                mp = rid_to_media.get(rid, "")
                if mp:
                    media_parts.append(mp)

    return (media_parts, has_tiled)


def _inspect_media_logo_metrics(
    zmap: dict[str, bytes],
    media_part: str,
    cache: dict[str, tuple[str, bool, float, float, bool]],
) -> tuple[str, bool, float, float, bool]:
    """Return `(digest, decoded_ok, alpha_frac, grad_vis, is_vector_emblem)` cached per `media_part`."""
    if media_part in cache:
        return cache[media_part]
    blob = zmap.get(media_part)
    if not blob:
        res = (media_part, False, 0.0, 0.0, False)
        cache[media_part] = res
        return res
    digest = hashlib.sha1(blob).hexdigest()
    low_mp = media_part.lower()
    is_vec = low_mp.endswith((".svg", ".emf", ".wmf"))
    try:
        with Image.open(io.BytesIO(blob)) as im:
            iw, ih = im.size
            rgba = im.convert("RGBA")
            thumb = rgba.resize((min(128, max(2, iw)), min(96, max(2, ih))), Image.Resampling.BILINEAR)
            arr = np.asarray(thumb, dtype=np.float32)
            rgb = arr[..., :3]
            a_ch = arr[..., 3]
            if im.mode in ("RGBA", "LA") or "transparency" in im.info:
                alpha_frac = float((a_ch < 240).mean())
            else:
                alpha_frac = 0.0
            gx = np.abs(np.diff(rgb, axis=1))
            gy = np.abs(np.diff(rgb, axis=0))
            vm_x = (a_ch[:, :-1] >= 40) & (a_ch[:, 1:] >= 40)
            vm_y = (a_ch[:-1, :] >= 40) & (a_ch[1:, :] >= 40)
            grad_vis = float(
                0.5
                * (
                    (gx[vm_x].mean() if vm_x.any() else 0.0)
                    + (gy[vm_y].mean() if vm_y.any() else 0.0)
                )
            )
            res = (digest, True, round(alpha_frac, 3), round(grad_vis, 2), is_vec)
    except Exception:
        res = (digest, False, 0.0, 10.0 if is_vec else 0.0, is_vec)
    cache[media_part] = res
    return res


def _has_explicit_emblem_text(txt: str) -> bool:
    if not txt:
        return False
    return bool(
        CORNER_PLACEHOLDER_LOGO_RE.search(txt)
        or CORNER_BRAND_RE.search(txt)
        or INSTITUTION_RE.search(txt)
        or CONTEST_OR_UNIV_EMBLEM_RE.search(txt)
        or MASTER_WATERMARK_RE.search(txt)
    )


def _is_protected_heading_group(el: ET._Element, txt: str, x: float, sw_pt: float) -> bool:
    """Protect `<p:grpSp>` containing real slide headings or numbered section badges from accidental removal."""
    del x, sw_pt
    stxt = re.sub(r"\s+", "", txt or "")
    if not stxt:
        return False
    if _has_explicit_emblem_text(txt):
        return False
    if _SECTION_BADGE_ONLY_RE.fullmatch(txt.strip()):
        return True
    if _max_element_font_pt(el) >= 20.0:
        return True
    if len(stxt) >= 3 and not (_GRP_LOGO_ALLOW_TEXT_RE.search(txt) or CONTEST_OR_UNIV_EMBLEM_RE.search(txt)):
        return True
    return False


def _collect_non_logo_text_boxes(
    parent_el: ET._Element,
    sw_pt: float,
    dom_order: dict[ET._Element, int],
    tx: float = 0.0,
    ty: float = 0.0,
    sx: float = 1.0,
    sy: float = 1.0,
) -> list[tuple[ET._Element, int, tuple[float, float, float, float]]]:
    out: list[tuple[ET._Element, int, tuple[float, float, float, float]]] = []
    for ch in parent_el:
        ln = ch.tag.split("}")[-1]
        if ln in ("nvGrpSpPr", "grpSpPr", "extLst"):
            continue
        bx = _world_xfrm_box_pt(ch, tx=tx, ty=ty, sx=sx, sy=sy)
        if bx is None:
            continue
        if ln == "grpSp":
            ctx, cty, csx, csy = _child_group_transform(ch, bx, sx, sy)
            out.extend(_collect_non_logo_text_boxes(ch, sw_pt, dom_order, tx=ctx, ty=cty, sx=csx, sy=csy))
        elif ln == "sp":
            txt = "".join(t.text or "" for t in ch.findall(f".//{{{A_NS}}}t")).strip()
            if not txt:
                continue
            if _has_explicit_emblem_text(txt) or _GRP_LOGO_ALLOW_TEXT_RE.search(txt):
                continue
            out.append((ch, dom_order.get(ch, 0), bx))
    return out


def _is_underlay_behind_heading_text(
    el: ET._Element,
    el_dom_idx: int,
    box: tuple[float, float, float, float],
    el_txt: str,
    non_logo_text_boxes: list[tuple[ET._Element, int, tuple[float, float, float, float]]],
) -> bool:
    """Return True only when `el` is a backing plate rendered BEHIND a compact slide title or section badge."""
    if el_txt and _GRP_LOGO_ALLOW_TEXT_RE.search(el_txt):
        return False
    desc_set = set(el.iter())
    x0, y0, w, h = box
    for sp_el, sp_dom_idx, (tx0, ty0, tw, th) in non_logo_text_boxes:
        if sp_el in desc_set:
            continue
        # A backing plate must sit behind (earlier in DOM order than) the text shape it supports
        if el_dom_idx >= sp_dom_idx:
            continue
        if tw > w * 1.6 + 24.0 or th > h * 1.6 + 16.0:
            continue
        ix = min(x0 + w, tx0 + tw) - max(x0, tx0)
        iy = min(y0 + h, ty0 + th) - max(y0, ty0)
        if ix > 2.0 and iy > 2.0:
            inter = ix * iy
            if inter / max(1.0, tw * th) >= 0.40:
                return True
    return False


def _extract_vector_corner_outline_sigs(el: ET._Element) -> list[tuple[str, str, int]]:
    """Extract `<a:custGeom>` outlined-glyph path signatures `(w, h, n_moveTo)` inside a textless corner `<p:grpSp>`."""
    sigs: list[tuple[str, str, int]] = []
    for path_el in el.findall(f".//{{{A_NS}}}custGeom/{{{A_NS}}}pathLst/{{{A_NS}}}path"):
        pw = path_el.get("w") or ""
        ph = path_el.get("h") or ""
        n_mv = len(path_el.findall(f"{{{A_NS}}}moveTo"))
        if pw and ph and n_mv >= 3:
            sigs.append((pw, ph, n_mv))
    return sigs


_BROKEN_ICON_ATTR_RE = re.compile(
    r"(?:无法显示该图片|broken[_\-\s]*image|missing[_\-\s]*image|red[_\-\s]*x\b|image[_\-\s]*not[_\-\s]*found)",
    re.IGNORECASE,
)


def _is_complex_vector_crest_shape(
    el: ET._Element,
    box: tuple[float, float, float, float],
    sw_pt: float,
    sh_pt: float,
    txt: str,
) -> bool:
    """Detect traced multi-path `<a:custGeom>` university seals/emblems in header or bottom corner zones."""
    del sw_pt
    ln = el.tag.split("}")[-1]
    if ln not in ("sp", "grpSp"):
        return False
    if txt and not _has_explicit_emblem_text(txt):
        return False
    _x, y, w, h = box
    if not ((-16.0 <= y < 85.0) or (y > sh_pt - 75.0)):
        return False
    max_dim = max(w, h)
    min_dim = min(w, h)
    if min_dim < 12.0 or not (18.0 <= max_dim <= 95.0):
        return False
    asp = w / max(1.0, h)
    if not (0.72 <= asp <= 1.38):
        return False

    paths = el.findall(f".//{{{A_NS}}}custGeom/{{{A_NS}}}pathLst/{{{A_NS}}}path")
    if not paths:
        return False
    n_paths = len(paths)
    n_moves = sum(len(p.findall(f"{{{A_NS}}}moveTo")) for p in paths)
    n_curves = sum(
        len(p.findall(f"{{{A_NS}}}cubicBezTo")) + len(p.findall(f"{{{A_NS}}}quadBezTo"))
        for p in paths
    )
    return bool(n_paths >= 16 or n_moves >= 16 or n_curves >= 16 or (n_paths + n_curves) >= 16)


def _collect_empty_framed_placeholder_boxes(
    parent_el: ET._Element,
    sw_pt: float,
    sh_pt: float,
    all_text_boxes: list[tuple[float, float, float, float]],
    tx: float = 0.0,
    ty: float = 0.0,
    sx: float = 1.0,
    sy: float = 1.0,
) -> list[tuple[float, float, float, float]]:
    """Collect empty framed `<p:sp>` rectangles (`>= 110x80pt`) hosting no text."""
    slide_area = max(1.0, sw_pt * sh_pt)
    frames: list[tuple[float, float, float, float]] = []
    for ch in parent_el:
        ln = ch.tag.split("}")[-1]
        if ln in ("nvGrpSpPr", "grpSpPr", "extLst"):
            continue
        bx = _world_xfrm_box_pt(ch, tx=tx, ty=ty, sx=sx, sy=sy)
        if bx is None:
            continue
        if ln == "grpSp":
            ctx, cty, csx, csy = _child_group_transform(ch, bx, sx, sy)
            frames.extend(
                _collect_empty_framed_placeholder_boxes(
                    ch, sw_pt, sh_pt, all_text_boxes, tx=ctx, ty=cty, sx=csx, sy=csy
                )
            )
        elif ln == "sp":
            rx, ry, rw, rh = bx
            if rw < 110.0 or rh < 80.0 or (rw * rh) >= 0.55 * slide_area:
                continue
            txt = "".join(t.text or "" for t in ch.findall(f".//{{{A_NS}}}t")).strip()
            if txt:
                continue
            sp_pr = ch.find(f"{{{P_NS}}}spPr")
            if sp_pr is not None and sp_pr.find(f"{{{A_NS}}}blipFill") is not None:
                continue
            ln_el = sp_pr.find(f"{{{A_NS}}}ln") if sp_pr is not None else None
            has_border = bool(ln_el is not None and ln_el.find(f"{{{A_NS}}}noFill") is None)
            if not has_border:
                ln_ref = ch.find(f"{{{P_NS}}}style/{{{A_NS}}}lnRef")
                has_border = bool(ln_ref is not None and (ln_ref.get("idx") or "0") != "0")
            has_fill = bool(
                sp_pr is not None
                and sp_pr.find(f"{{{A_NS}}}noFill") is None
                and (
                    sp_pr.find(f"{{{A_NS}}}solidFill") is not None
                    or sp_pr.find(f"{{{A_NS}}}gradFill") is not None
                    or (
                        ch.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef") is not None
                        and (ch.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef").get("idx") or "0") != "0"
                    )
                )
            )
            if not (has_border or has_fill):
                continue
            hosts_text = False
            f_area = max(1.0, rw * rh)
            for tx0, ty0, tw0, th0 in all_text_boxes:
                tcx, tcy = tx0 + tw0 * 0.5, ty0 + th0 * 0.5
                ix = max(0.0, min(rx + rw, tx0 + tw0) - max(rx, tx0))
                iy = max(0.0, min(ry + rh, ty0 + th0) - max(ry, ty0))
                inter = ix * iy
                if (
                    (rx - 2.0 <= tcx <= rx + rw + 2.0 and ry - 2.0 <= tcy <= ry + rh + 2.0)
                    or inter / max(1.0, tw0 * th0) >= 0.25
                    or inter / f_area >= 0.12
                ):
                    hosts_text = True
                    break
            if not hosts_text:
                frames.append(bx)
    return frames


def _is_broken_or_redx_placeholder_icon(
    box: tuple[float, float, float, float],
    media_parts: list[str],
    zmap: dict[str, bytes],
    empty_frame_boxes: list[tuple[float, float, float, float]],
    cnvpr_texts: list[str],
) -> bool:
    """Detect `< 48x48pt` broken-image / red-X icons or tiny orphan placeholder icons inside empty `>= 110x80pt` frames."""
    x, y, w, h = box
    if not (0.0 < w < 48.0 and 0.0 < h < 48.0):
        return False

    for rx, ry, rw, rh in empty_frame_boxes:
        if x >= rx - 6.0 and y >= ry - 6.0 and (x + w) <= (rx + rw + 6.0) and (y + h) <= (ry + rh + 6.0):
            icx, icy = x + w * 0.5, y + h * 0.5
            fcx, fcy = rx + rw * 0.5, ry + rh * 0.5
            is_centered = abs(icx - fcx) <= max(24.0, rw * 0.18) and abs(icy - fcy) <= max(24.0, rh * 0.18)
            is_top_left = (x - rx) <= 32.0 and (y - ry) <= 32.0
            if is_centered or is_top_left:
                return True

    if any(_BROKEN_ICON_ATTR_RE.search(s) for s in cnvpr_texts if s):
        return True

    asp = w / max(1.0, h)
    if not (0.60 <= asp <= 1.65):
        return False

    for mp in media_parts:
        blob = zmap.get(mp)
        if not blob:
            continue
        try:
            with Image.open(io.BytesIO(blob)) as im:
                rgba = im.convert("RGBA").resize((32, 32), Image.Resampling.BILINEAR)
                arr = np.asarray(rgba, dtype=np.float32)
        except Exception:
            continue
        r_ch, g_ch, b_ch, a_ch = arr[..., 0], arr[..., 1], arr[..., 2], arr[..., 3]
        vis_m = a_ch >= 45.0
        if float(vis_m.mean()) < 0.08:
            continue
        red_m = vis_m & (r_ch >= 160.0) & ((r_ch - g_ch) >= 50.0) & ((r_ch - b_ch) >= 50.0)
        red_vis_frac = float(red_m.sum()) / max(1.0, float(vis_m.sum()))
        if not (0.025 <= red_vis_frac <= 0.72):
            continue
        max_c = np.maximum(np.maximum(r_ch, g_ch), b_ch)
        min_c = np.minimum(np.minimum(r_ch, g_ch), b_ch)
        neutral_or_trans = (~vis_m) | ((max_c - min_c) <= 30.0)
        if float((neutral_or_trans | red_m).mean()) < 0.88:
            continue
        luma = 0.2126 * r_ch + 0.7152 * g_ch + 0.0722 * b_ch
        if float(((~vis_m) | (luma >= 210.0)).mean()) < 0.35:
            continue
        center_has_red = bool(red_m[11:21, 11:21].any())
        quad_hits = sum(
            1
            for qm in (red_m[2:13, 2:13], red_m[2:13, 19:30], red_m[19:30, 2:13], red_m[19:30, 19:30])
            if bool(qm.any())
        )
        if center_has_red and quad_hits >= 3:
            return True
    return False


def _cleanup_empty_parent_groups(parent: ET._Element | None) -> None:
    cur = parent
    while cur is not None and cur.tag.split("}")[-1] == "grpSp":
        has_drawable = any(
            ch.tag.split("}")[-1] not in ("nvGrpSpPr", "grpSpPr", "extLst")
            for ch in cur
        )
        if has_drawable:
            break
        gp = cur.getparent()
        if gp is None:
            break
        gp.remove(cur)
        cur = gp


def _is_faded_circular_seal_watermark(
    el: ET._Element,
    box: tuple[float, float, float, float],
    sw_pt: float,
    sh_pt: float,
    zmap: dict[str, bytes],
    media_parts: list[str],
    has_logo_attr: bool = False,
) -> bool:
    """Detect large semi-transparent or washed-out circular university seal watermarks (e.g. Tsinghua seal on S01/closing)."""
    _x, _y, w, h = box
    if w < 90.0 or h < 90.0 or w > min(650.0, sh_pt * 1.20) or h > min(650.0, sh_pt * 1.20):
        return False
    if (w * h) >= 0.68 * max(1.0, sw_pt * sh_pt):
        return False
    asp = w / max(1.0, h)
    if not (0.72 <= asp <= 1.38):
        return False

    has_blip_fade = False
    for blip in el.findall(f".//{{{A_NS}}}blip"):
        amf = blip.find(f"{{{A_NS}}}alphaModFix")
        if amf is not None and (amf.get("amt") or "").isdigit() and int(amf.get("amt", "100000")) <= 68000:
            has_blip_fade = True
        lum_el = blip.find(f"{{{A_NS}}}lum")
        if lum_el is not None:
            brt_s = (lum_el.get("brt") or "0").lstrip("+")
            if brt_s.lstrip("-").isdigit() and int(brt_s) >= 28000:
                has_blip_fade = True
        if blip.find(f"{{{A_NS}}}duotone") is not None or blip.find(f"{{{A_NS}}}biLevel") is not None:
            has_blip_fade = True

    for mp in media_parts:
        blob = zmap.get(mp)
        if not blob:
            continue
        if mp.lower().endswith((".svg", ".emf", ".wmf")) and (has_blip_fade or has_logo_attr):
            return True
        try:
            with Image.open(io.BytesIO(blob)) as im:
                rgba = im.convert("RGBA").resize((128, 128), Image.Resampling.BILINEAR)
                arr = np.asarray(rgba, dtype=np.float32)
        except Exception:
            continue

        a_ch = arr[..., 3]
        a01 = a_ch[..., None] / 255.0
        comp_rgb = arr[..., :3] * a01 + 255.0 * (1.0 - a01)
        comp_luma = 0.2126 * comp_rgb[..., 0] + 0.7152 * comp_rgb[..., 1] + 0.0722 * comp_rgb[..., 2]

        # Check 4 outer square corners (12x12 out of 128x128) vs circular annular ring (r in [0.52..0.96])
        c_sz = 12
        corners_luma = np.concatenate([
            comp_luma[:c_sz, :c_sz].ravel(),
            comp_luma[:c_sz, -c_sz:].ravel(),
            comp_luma[-c_sz:, :c_sz].ravel(),
            comp_luma[-c_sz:, -c_sz:].ravel(),
        ])
        corners_alpha = np.concatenate([
            a_ch[:c_sz, :c_sz].ravel(),
            a_ch[:c_sz, -c_sz:].ravel(),
            a_ch[-c_sz:, :c_sz].ravel(),
            a_ch[-c_sz:, -c_sz:].ravel(),
        ])
        yy, xx = np.ogrid[:128, :128]
        rr = np.sqrt(((xx - 63.5) / 63.5) ** 2 + ((yy - 63.5) / 63.5) ** 2)
        ring_mask = (rr >= 0.52) & (rr <= 0.96)

        if has_blip_fade:
            corner_empty = float((corners_alpha >= 40.0).mean()) < 0.08 or float((corners_luma < 244.0).mean()) < 0.08
            ring_active = float((a_ch[ring_mask] >= 30.0).mean()) >= 0.04 or float((comp_luma[ring_mask] < 246.0).mean()) >= 0.04
            if corner_empty and ring_active:
                return True

        # Pre-baked pale watermark over white canvas (e.g. faded purple/red/gray Tsinghua seal PNG/JPEG)
        mean_luma = float(comp_luma.mean())
        p05_luma = float(np.percentile(comp_luma, 5))
        ink_frac = float((comp_luma < 249.0).mean())
        corner_ink = float((corners_luma < 245.0).mean())
        ring_ink = float((comp_luma[ring_mask] < 249.0).mean())
        if (
            mean_luma >= 205.0
            and p05_luma >= 132.0
            and 0.025 <= ink_frac <= 0.78
            and corner_ink < 0.06
            and ring_ink >= 0.04
        ):
            return True

        # Semi-transparent RGBA circular seal watermark (Works on both dark and light stages)
        nz_alpha = a_ch[a_ch >= 8.0]
        if (
            len(nz_alpha) >= int(128 * 128 * 0.04)
            and float(nz_alpha.mean()) <= 165.0
            and float((corners_alpha >= 24.0).mean()) < 0.06
            and float((a_ch[ring_mask] >= 16.0).mean()) >= 0.04
        ):
            return True
    return False


def _layer5_corner_logos_strip(zmap: dict[str, bytes]) -> tuple[int, int]:
    sw_pt, sh_pt = _slide_size_pt(zmap)
    removed = 0
    rels_pruned = 0

    ordered_slides = _ordered_slide_parts(zmap)
    master_layout_parts = [
        p
        for p in sorted(zmap)
        if p.endswith(".xml")
        and p.startswith(("ppt/slideMasters/", "ppt/slideLayouts/"))
        and "/_rels/" not in p
    ]
    cover_closing_parts: set[str] = set()
    if ordered_slides:
        cover_closing_parts.add(ordered_slides[0])
        cover_closing_parts.add(ordered_slides[-1])

    all_canvas_parts = master_layout_parts + ordered_slides
    media_metrics_cache: dict[str, tuple[str, bool, float, float, bool]] = {}

    def _in_top_logo_band(x: float, y: float, w: float, h: float) -> bool:
        del x
        return -16.0 <= y <= 96.0 and 12.0 <= w <= 280.0 and 12.0 <= h <= 76.0

    def _in_bottom_logo_band(x: float, y: float, w: float, h: float) -> bool:
        in_bot_strip = (
            (sh_pt - 86.0) <= y <= (sh_pt + 16.0)
            and 14.0 <= w <= 280.0
            and 14.0 <= h <= 76.0
            and (
                x <= 250.0
                or x >= sw_pt - 280.0
                or (sw_pt * 0.32 <= (x + w * 0.5) <= sw_pt * 0.68)
            )
        )
        in_sidebar_crest = (
            x <= 155.0
            and y >= (sh_pt - 168.0)
            and 22.0 <= w <= 118.0
            and 22.0 <= h <= 118.0
            and 0.75 <= (w / max(1.0, h)) <= 1.32
        )
        return in_bot_strip or in_sidebar_crest

    # Pass A: Count repeated top/bottom band raster digests and repeated vector stamps across slides/masters
    corner_digest_slide_counts: dict[str, int] = {}
    corner_digest_on_master: set[str] = set()
    corner_grp_counts: dict[tuple[int, int, int], int] = {}
    corner_outline_sig_counts: dict[tuple[str, str, int], int] = {}

    def _scan_part_tree(
        part_name: str,
        parent_el: ET._Element,
        rid_to_media: dict[str, str],
        dom_order: dict[ET._Element, int],
        non_logo_boxes: list[tuple[ET._Element, int, tuple[float, float, float, float]]],
        seen_digests: set[str],
        seen_grps: set[tuple[int, int, int]],
        seen_outline_sigs: set[tuple[str, str, int]],
        tx: float = 0.0,
        ty: float = 0.0,
        sx: float = 1.0,
        sy: float = 1.0,
    ) -> None:
        is_master_or_layout = part_name.startswith(("ppt/slideMasters/", "ppt/slideLayouts/"))
        for el in parent_el:
            ln = el.tag.split("}")[-1]
            if ln in ("nvGrpSpPr", "grpSpPr", "extLst"):
                continue
            bx = _world_xfrm_box_pt(el, tx=tx, ty=ty, sx=sx, sy=sy)
            if bx is None:
                continue
            px, py, pw, ph = bx
            txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()

            if ln == "grpSp" and (pw > 280.0 or ph > 76.0):
                if not _is_protected_heading_group(el, txt, px, sw_pt):
                    ctx, cty, csx, csy = _child_group_transform(el, bx, sx, sy)
                    _scan_part_tree(
                        part_name, el, rid_to_media, dom_order, non_logo_boxes,
                        seen_digests, seen_grps, seen_outline_sigs,
                        tx=ctx, ty=cty, sx=csx, sy=csy,
                    )
                continue

            if el.find(f".//{{{P_NS}}}ph") is not None:
                continue

            media_parts, has_tiled = _extract_element_media_parts(el, rid_to_media)
            if _is_engine_owned_element(el, media_parts):
                continue

            el_dom_idx = dom_order.get(el, 0)
            in_top = _in_top_logo_band(px, py, pw, ph)
            in_bot = _in_bottom_logo_band(px, py, pw, ph)
            is_tiny_bot_icon = in_bot and not in_top and pw < 28.0 and ph < 28.0
            if (
                (in_top or (in_bot and not is_tiny_bot_icon))
                and media_parts
                and not has_tiled
                and (pw / max(1.0, ph)) <= 6.5
                and not (ln == "grpSp" and _is_protected_heading_group(el, txt, px, sw_pt))
                and not (ln == "sp" and txt and not _has_explicit_emblem_text(txt))
                and not _is_underlay_behind_heading_text(el, el_dom_idx, bx, txt, non_logo_boxes)
            ):
                for mp in media_parts:
                    digest, decoded_ok, alpha_frac, grad_vis, _is_vec = _inspect_media_logo_metrics(
                        zmap, mp, media_metrics_cache
                    )
                    if decoded_ok and grad_vis < 1.2:
                        continue
                    if is_master_or_layout:
                        corner_digest_on_master.add(digest)
                    elif digest not in seen_digests:
                        seen_digests.add(digest)
                        corner_digest_slide_counts[digest] = corner_digest_slide_counts.get(digest, 0) + 1

            # Vector textless top/bottom logo groups (including outlined-curve stamps)
            in_vec_band = (
                ln == "grpSp"
                and not txt
                and not media_parts
                and (in_top or (in_bot and not is_tiny_bot_icon))
                and not _is_underlay_behind_heading_text(el, el_dom_idx, bx, txt, non_logo_boxes)
            )
            if in_vec_band:
                n_sub = len(el.findall(f".//{{{P_NS}}}sp"))
                if n_sub >= 3:
                    g_sig = (int(round(pw)), int(round(ph)), n_sub)
                    if g_sig not in seen_grps:
                        seen_grps.add(g_sig)
                        corner_grp_counts[g_sig] = corner_grp_counts.get(g_sig, 0) + 1
                if n_sub >= 2:
                    for o_sig in set(_extract_vector_corner_outline_sigs(el)):
                        corner_outline_sig_counts[o_sig] = corner_outline_sig_counts.get(o_sig, 0) + 1
                        seen_outline_sigs.add(o_sig)

    for part_name in all_canvas_parts:
        try:
            root_tmp = _safe_parse_xml(zmap[part_name])
        except Exception:
            continue
        sp_tmp = root_tmp.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tmp is None:
            continue
        rels_p = _rels_path(part_name)
        rid_to_media: dict[str, str] = {}
        if rels_p in zmap:
            try:
                for r_el in _safe_parse_xml(zmap[rels_p]):
                    if r_el.get("TargetMode") != "External":
                        rid_to_media[r_el.get("Id", "")] = _resolve_rel(part_name, r_el.get("Target", ""))
            except Exception:
                rid_to_media = {}
        dom_order_tmp = {node: idx for idx, node in enumerate(sp_tmp.iter())}
        non_logo_boxes = _collect_non_logo_text_boxes(sp_tmp, sw_pt, dom_order_tmp)
        _scan_part_tree(
            part_name,
            sp_tmp,
            rid_to_media,
            dom_order_tmp,
            non_logo_boxes,
            seen_digests=set(),
            seen_grps=set(),
            seen_outline_sigs=set(),
        )

    repeated_corner_digests = (
        {d for d, cnt in corner_digest_slide_counts.items() if cnt >= 2}
        | corner_digest_on_master
    )
    repeated_corner_grps = {g for g, cnt in corner_grp_counts.items() if cnt >= 2}
    repeated_outline_sigs = {s for s, cnt in corner_outline_sig_counts.items() if cnt >= 2}

    # Pass B: Remove matched top/bottom placeholder text/groups, raster emblems, vector crests, broken icons, and seal watermarks
    def _strip_in_container(
        part_name: str,
        parent_el: ET._Element,
        rid_to_media: dict[str, str],
        dom_order: dict[ET._Element, int],
        non_logo_boxes: list[tuple[ET._Element, int, tuple[float, float, float, float]]],
        empty_frame_boxes: list[tuple[float, float, float, float]],
        deleted_rids: set[str],
        tx: float = 0.0,
        ty: float = 0.0,
        sx: float = 1.0,
        sy: float = 1.0,
    ) -> int:
        local_removed = 0
        is_master_or_layout = part_name.startswith(("ppt/slideMasters/", "ppt/slideLayouts/"))
        is_cover_or_closing = part_name in cover_closing_parts

        for el in list(parent_el):
            ln = el.tag.split("}")[-1]
            if ln in ("nvGrpSpPr", "grpSpPr", "extLst"):
                continue
            bx = _world_xfrm_box_pt(el, tx=tx, ty=ty, sx=sx, sy=sy)
            if bx is None:
                continue
            x, y, w, h = bx
            txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()

            # Recurse into wide/tall container groups without deleting slide headings inside them
            if ln == "grpSp" and (w > 280.0 or h > 76.0):
                if (
                    not _is_protected_heading_group(el, txt, x, sw_pt)
                    or el.find(f".//{{{A_NS}}}custGeom") is not None
                    or bool(empty_frame_boxes)
                ):
                    ctx, cty, csx, csy = _child_group_transform(el, bx, sx, sy)
                    sub_rm = _strip_in_container(
                        part_name, el, rid_to_media, dom_order, non_logo_boxes, empty_frame_boxes, deleted_rids,
                        tx=ctx, ty=cty, sx=csx, sy=csy,
                    )
                    if sub_rm > 0:
                        local_removed += sub_rm
                        _cleanup_empty_parent_groups(el)
                continue

            has_ph = el.find(f".//{{{P_NS}}}ph") is not None
            media_parts, has_tiled = _extract_element_media_parts(el, rid_to_media)
            if _is_engine_owned_element(el, media_parts):
                continue

            el_dom_idx = dom_order.get(el, 0)
            is_protected_grp = (
                (ln == "grpSp" and _is_protected_heading_group(el, txt, x, sw_pt))
                or (bool(txt) and bool(_SECTION_BADGE_ONLY_RE.fullmatch(txt.strip())))
            )
            cnvpr_texts = [
                f"{nv.get('name', '')} {nv.get('descr', '')} {nv.get('title', '')}".strip()
                for nv in el.findall(f".//{{{P_NS}}}cNvPr")
            ]
            has_logo_name = any(CORNER_LOGO_NAME_RE.search(s) for s in cnvpr_texts)
            has_pic_badge_attr = any(
                CNVPR_VENDOR_RE.search(s)
                or CORNER_BRAND_RE.search(s)
                or CONTEST_OR_UNIV_EMBLEM_RE.search(s)
                or _TOP_RIGHT_LOGO_ATTR_RE.search(s)
                for s in cnvpr_texts
            )
            has_emblem_txt = _has_explicit_emblem_text(txt)
            in_top = _in_top_logo_band(x, y, w, h)
            in_bot = _in_bottom_logo_band(x, y, w, h)
            in_band = in_top or in_bot
            is_tiny_bot_icon = in_bot and not in_top and w < 28.0 and h < 28.0

            drop_el = False

            # (a) Text / Group Placeholder, University, Contest & Brand Logos across full-width top band & bottom band
            has_strict_logo_attr = any(_TOP_RIGHT_LOGO_ATTR_RE.search(s) for s in cnvpr_texts) or has_pic_badge_attr
            if in_band and ln in ("sp", "grpSp") and not is_protected_grp:
                if txt and CORNER_PLACEHOLDER_LOGO_RE.search(txt):
                    drop_el = True
                elif not has_ph and has_emblem_txt:
                    drop_el = True
                elif (
                    not has_ph
                    and (has_strict_logo_attr or (has_logo_name and x >= sw_pt - 240.0))
                    and (not txt or len(re.sub(r"\s+", "", txt)) < 3 or _GRP_LOGO_ALLOW_TEXT_RE.search(txt) or CONTEST_OR_UNIV_EMBLEM_RE.search(txt))
                ):
                    drop_el = True

            # (b) Repeated / Master / Single-Occurrence Cover-Closing Raster & Vector Media Emblems across top & bottom bands
            if (
                not drop_el
                and not has_ph
                and in_band
                and media_parts
                and not has_tiled
                and (w / max(1.0, h)) <= 6.5
                and not is_protected_grp
                and not (ln == "sp" and txt and not has_emblem_txt)
                and not _is_underlay_behind_heading_text(el, el_dom_idx, bx, txt, non_logo_boxes)
            ):
                for mp in media_parts:
                    digest, decoded_ok, alpha_frac, grad_vis, is_vec = _inspect_media_logo_metrics(
                        zmap, mp, media_metrics_cache
                    )
                    if decoded_ok and grad_vis < 1.2 and not (has_logo_name or has_pic_badge_attr or has_emblem_txt):
                        continue
                    if (is_master_or_layout and not is_tiny_bot_icon) or digest in repeated_corner_digests:
                        drop_el = True
                        break
                    if has_pic_badge_attr or has_logo_name or has_emblem_txt:
                        drop_el = True
                        break
                    if is_cover_or_closing and in_top and w >= 14.0 and h >= 14.0 and (
                        (decoded_ok and grad_vis >= 1.2) or is_vec
                    ):
                        drop_el = True
                        break
                    if is_cover_or_closing and in_bot and not is_tiny_bot_icon and w >= 28.0 and h >= 22.0 and (
                        (decoded_ok and grad_vis >= 2.4 and (alpha_frac >= 0.08 or 0.72 <= (w / max(1.0, h)) <= 1.35))
                        or is_vec
                    ):
                        drop_el = True
                        break

            # (c) Vector / Outlined-Curve Emblem Groups in top/bottom bands (repeated OR single-occurrence cover/closing outlined crests)
            if (
                not drop_el
                and not has_ph
                and ln == "grpSp"
                and not txt
                and not media_parts
                and (in_top or (in_bot and not is_tiny_bot_icon))
                and not _is_underlay_behind_heading_text(el, el_dom_idx, bx, txt, non_logo_boxes)
            ):
                n_sub_c = len(el.findall(f".//{{{P_NS}}}sp"))
                if n_sub_c >= 3 and repeated_corner_grps and (
                    (int(round(w)), int(round(h)), n_sub_c) in repeated_corner_grps
                    or any(abs(w - gw) <= 18.0 and abs(h - gh) <= 18.0 and n_sub_c == gn for gw, gh, gn in repeated_corner_grps)
                ):
                    drop_el = True
                elif n_sub_c >= 2 and repeated_outline_sigs:
                    el_sigs = _extract_vector_corner_outline_sigs(el)
                    if any(s in repeated_outline_sigs for s in el_sigs):
                        drop_el = True
                elif (is_cover_or_closing or is_master_or_layout) and in_top:
                    n_cust = len(el.findall(f".//{{{A_NS}}}custGeom"))
                    n_mv_tot = sum(len(p.findall(f"{{{A_NS}}}moveTo")) for p in el.findall(f".//{{{A_NS}}}custGeom/{{{A_NS}}}pathLst/{{{A_NS}}}path"))
                    if n_cust >= 3 or n_mv_tot >= 12:
                        drop_el = True

            # (c-bis) Traced Multi-Path Vector University Seals / Emblems (<p:sp> or <p:grpSp> with >= 16 custGeom subpaths)
            if (
                not drop_el
                and not has_ph
                and ln in ("sp", "grpSp")
                and not is_protected_grp
                and not _is_underlay_behind_heading_text(el, el_dom_idx, bx, txt, non_logo_boxes)
            ):
                if _is_complex_vector_crest_shape(el, bx, sw_pt, sh_pt, txt):
                    drop_el = True
                elif ln == "grpSp" and ((-16.0 <= y < 85.0) or (y > sh_pt - 75.0)) and el.find(f".//{{{A_NS}}}custGeom") is not None:
                    ctx_v, cty_v, csx_v, csy_v = _child_group_transform(el, bx, sx, sy)
                    sub_v = _strip_in_container(
                        part_name, el, rid_to_media, dom_order, non_logo_boxes, empty_frame_boxes, deleted_rids,
                        tx=ctx_v, ty=cty_v, sx=csx_v, sy=csy_v,
                    )
                    if sub_v > 0:
                        local_removed += sub_v
                        _cleanup_empty_parent_groups(el)
                        continue

            # (d) Large Faded / Semi-Transparent Circular University Seal Watermarks on Cover / Closing / Master / Layout
            if (
                not drop_el
                and not has_ph
                and (is_cover_or_closing or is_master_or_layout)
                and media_parts
                and not has_tiled
                and not is_protected_grp
            ):
                if _is_faded_circular_seal_watermark(
                    el,
                    bx,
                    sw_pt,
                    sh_pt,
                    zmap,
                    media_parts,
                    has_logo_attr=(has_logo_name or has_pic_badge_attr),
                ):
                    drop_el = True

            # (e) Tiny Broken-Image / Red-X / Mosaic Placeholder Icons (< 48x48pt) anywhere on the canvas
            if (
                not drop_el
                and not has_ph
                and ln in ("pic", "sp")
                and media_parts
                and not has_tiled
                and not (ln == "sp" and txt)
                and 0.0 < w < 48.0
                and 0.0 < h < 48.0
            ):
                if _is_broken_or_redx_placeholder_icon(bx, media_parts, zmap, empty_frame_boxes, cnvpr_texts):
                    drop_el = True

            if drop_el:
                deleted_rids |= _collect_element_rids(el)
                parent_el.remove(el)
                local_removed += 1

        return local_removed

    for part_name in all_canvas_parts:
        try:
            root = _safe_parse_xml(zmap[part_name])
        except Exception:
            continue
        sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            continue
        rels_p = _rels_path(part_name)
        rid_to_media = {}
        if rels_p in zmap:
            try:
                for r_el in _safe_parse_xml(zmap[rels_p]):
                    if r_el.get("TargetMode") != "External":
                        rid_to_media[r_el.get("Id", "")] = _resolve_rel(part_name, r_el.get("Target", ""))
            except Exception:
                rid_to_media = {}
        dom_order = {node: idx for idx, node in enumerate(sp_tree.iter())}
        non_logo_boxes = _collect_non_logo_text_boxes(sp_tree, sw_pt, dom_order)
        all_slide_text_boxes = [bx_t for _el_t, _dom_t, bx_t in non_logo_boxes]
        empty_frame_boxes = _collect_empty_framed_placeholder_boxes(sp_tree, sw_pt, sh_pt, all_slide_text_boxes)
        deleted_rids: set[str] = set()
        part_removed = _strip_in_container(
            part_name, sp_tree, rid_to_media, dom_order, non_logo_boxes, empty_frame_boxes, deleted_rids
        )
        if part_removed > 0:
            removed += part_removed
            _prune_dangling_connectors(root)
            zmap[part_name] = _xml_bytes(root)
            rels_pruned += _prune_rels_for_deleted_elements(zmap, part_name, root, deleted_rids)

    return removed, rels_pruned


def _has_dirty_cnvpr_val(val: str) -> bool:
    if not val:
        return False
    if CNVPR_VENDOR_RE.search(val) or PHONE_RE.search(val) or IDCARD_RE.search(val):
        return True
    for m in EMAIL_RE.finditer(val):
        if not _is_exempt_placeholder_email(m.group(0), val):
            return True
    return False


# Cheap per-part pre-check on the part's joined text (false positives only cost the per-line pass).
_VENDOR_TEXT_PREFILTER_RE = re.compile(
    VENDOR_ANYWHERE_RE.pattern + "|" + SIGNATURE_LINE_RE.pattern + r"|不晚|睿创设计|素材设计|1982|十一|峭壁|宝玉|[:：]\s*PPT",
    re.IGNORECASE,
)


def scrub_cnvpr_tree(root: ET._Element) -> int:
    """Clean vendor / watermark / PII marks from every `cNvPr` (and hyperlink tooltip) under ``root``.

    A dirty shape name becomes ``Shape <id>``; dirty alt text / title keeps its clean segments
    (``照片占位｜…｜原页：半刻不晚｜…`` -> ``照片占位｜…｜…``) or is dropped. Returns the number of nodes changed.
    """
    scrubbed = 0
    for node in root.iter():
        ln = node.tag.split("}")[-1] if isinstance(node.tag, str) else ""
        if ln in ("hlinkClick", "hlinkHover") and _has_dirty_cnvpr_val(node.get("tooltip", "")):
            node.attrib.pop("tooltip", None)
            scrubbed += 1
            continue
        if ln != "cNvPr":
            continue
        node_dirty = False
        if _has_dirty_cnvpr_val(node.get("name", "")):
            node.set("name", f"Shape {node.get('id') or '1'}")
            node_dirty = True
        for attr in ("descr", "title"):
            val = node.get(attr, "")
            if not _has_dirty_cnvpr_val(val):
                continue
            cleaned = clean_vendor_meta(val)
            if cleaned and not _has_dirty_cnvpr_val(cleaned):
                node.set(attr, cleaned)
            else:
                node.attrib.pop(attr, None)
            node_dirty = True
        scrubbed += int(node_dirty)
    return scrubbed


def _scrub_cnvpr_watermarks(zmap: dict[str, bytes]) -> int:
    """Scrub Selection Pane vendor/watermark/PII metadata from `<p:cNvPr>` attributes (see :func:`scrub_cnvpr_tree`)."""
    scrubbed = 0
    for part_name in sorted(list(zmap)):
        if not (
            part_name.endswith(".xml")
            and part_name.startswith(("ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/"))
        ):
            continue
        root = _safe_parse_xml(zmap[part_name])
        n = scrub_cnvpr_tree(root)
        if n:
            scrubbed += n
            zmap[part_name] = _xml_bytes(root)
    return scrubbed


# ---------------------------------------------------------------------------------------------------------------------
# Template-vendor scrub (privacy.vendor_lexicon is the only vendor list).
#   * scrub_template_vendor_text: FIELD-level text fix of template text. Runs at assemble time, i.e. before the AI fills
#     the deck, so it only ever sees template text; never call it on a filled deck.
#   * _scrub_vendor_metadata / scrub_vendor_marks_zmap: theme / layout / section names and vendor hyperlinks. Never
#     touches visible text, so it is safe on filled decks too.
# ---------------------------------------------------------------------------------------------------------------------

_VENDOR_TEXT_KIND_STAT = {
    "signature": "signature_lines_cleared",
    "label": "label_values_replaced",
    "name": "names_replaced",
    "org": "orgs_replaced",
    "strip": "tokens_stripped",
}


def _paragraph_segments(p_el: ET._Element) -> list[list[ET._Element]]:
    """`<a:t>` nodes of one paragraph, split at `<a:br/>` (each segment is one visual line)."""
    segs: list[list[ET._Element]] = [[]]
    for child in p_el:
        ln = child.tag.split("}")[-1] if isinstance(child.tag, str) else ""
        if ln == "br":
            segs.append([])
        elif ln in ("r", "fld"):
            t_el = child.find(f"{{{A_NS}}}t")
            if t_el is not None:
                segs[-1].append(t_el)
    return [sg for sg in segs if sg]


def _apply_edits_to_runs(t_nodes: list[ET._Element], edits: list[VendorEdit]) -> None:
    """Apply line-level span edits to the runs, keeping each untouched character in its own run (formatting kept);
    a replacement lands in the run holding the first replaced character."""
    texts = [t.text or "" for t in t_nodes]
    owner: list[int] = []
    starts: list[int] = []
    for i, txt in enumerate(texts):
        starts.append(len(owner))
        owner.extend([i] * len(txt))
    out = [""] * len(texts)
    todo = sorted(edits, key=lambda e: e.start)
    k = 0
    idx = 0
    while idx < len(owner):
        if k < len(todo) and todo[k].start <= idx:
            ed = todo[k]
            k += 1
            if ed.end <= idx:
                continue
            out[owner[idx]] += ed.repl
            idx = ed.end
            continue
        run = owner[idx]
        out[run] += texts[run][idx - starts[run]]
        idx += 1
    for t_el, old, new in zip(t_nodes, texts, out):
        if old != new:
            t_el.text = new


def _shape_has_text(sp: ET._Element) -> bool:
    return any((t.text or "").strip() for t in sp.iter(f"{{{A_NS}}}t"))


def scrub_template_vendor_text(zmap: dict[str, bytes], *, scope: str = "all") -> dict[str, int]:
    """Field-level vendor scrub of TEMPLATE text (slide / layout / master runs, table cells, SmartArt, chart text).

    Per visual line (privacy.vendor_lexicon.vendor_text_edits): a line that only advertises a vendor is cleared and its
    shape hidden once it has no text left; ``负责人：半刻不晚`` keeps the label and gets 张三 / 示例大学 / 示例团队;
    ``半刻不晚大学`` -> ``示例大学``; a vendor inside other text is stripped. Assemble-time only (before the AI fills
    the deck) — never run it on user-written text. ``scope``: "slides" (slides, SmartArt, charts), "layouts"
    (layouts, masters) or "all".
    """
    stats = {v: 0 for v in _VENDOR_TEXT_KIND_STAT.values()}
    stats["shapes_hidden"] = 0
    for part_name in sorted(list(zmap)):
        if not part_name.endswith(".xml") or "/_rels/" in part_name:
            continue
        if part_name.startswith(("ppt/slides/", "ppt/diagrams/", "ppt/charts/")):
            ctx = "slide"
            if scope == "layouts":
                continue
        elif part_name.startswith(("ppt/slideLayouts/", "ppt/slideMasters/")):
            ctx = "layout"
            if scope == "slides":
                continue
        else:
            continue
        try:
            root = _safe_parse_xml(zmap[part_name])
        except Exception:
            continue
        if not _VENDOR_TEXT_PREFILTER_RE.search("\n".join(t.text or "" for t in root.iter(f"{{{A_NS}}}t"))):
            continue
        changed = False
        touched_sps: list[ET._Element] = []
        for p_el in list(root.iter(f"{{{A_NS}}}p")):
            for seg in _paragraph_segments(p_el):
                line = "".join(t.text or "" for t in seg)
                edits = vendor_text_edits(line, context=ctx)
                if not edits:
                    continue
                for _pass in range(2):  # a second pass catches a mark exposed by the first edit (rare)
                    _apply_edits_to_runs(seg, edits)
                    for ed in edits:
                        stats[_VENDOR_TEXT_KIND_STAT.get(ed.kind, "tokens_stripped")] += 1
                    edits = vendor_text_edits("".join(t.text or "" for t in seg), context=ctx)
                    if not edits:
                        break
                changed = True
                anc = p_el.getparent()
                while anc is not None and anc.tag != f"{{{P_NS}}}sp":
                    anc = anc.getparent()
                if anc is not None and anc not in touched_sps:
                    touched_sps.append(anc)
        for sp in touched_sps:
            if _shape_has_text(sp):
                continue
            if ctx == "layout" and sp.find(f".//{{{P_NS}}}ph") is not None:
                continue  # an emptied layout placeholder prompt is invisible in the show; keep the placeholder
            nv = sp.find(f"{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
            if nv is not None and nv.get("hidden") != "1":
                nv.set("hidden", "1")
                stats["shapes_hidden"] += 1
        if changed:
            zmap[part_name] = _xml_bytes(root)
    return stats


def _clean_meta_name(val: str, fallback: str) -> str:
    cleaned = clean_vendor_meta(val)
    return cleaned if cleaned and not find_vendor_hits(cleaned, where="name") else fallback


def _scrub_vendor_metadata(zmap: dict[str, bytes]) -> dict[str, int]:
    """Theme / colour / font scheme names, slide-layout-master cSld names, section names and external hyperlinks that
    carry a vendor mark (``8_51PPT模板网 www.51pptmoban.com``, ``OfficePLUS``, ``http://www.51pptmoban.com/``)."""
    stats = {"theme_names": 0, "layout_names": 0, "section_names": 0, "hyperlinks_removed": 0}
    for part_name in sorted(list(zmap)):
        if not part_name.endswith(".xml") or "/_rels/" in part_name:
            continue
        is_theme = part_name.startswith("ppt/theme/")
        is_sld = part_name.startswith(("ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/"))
        if not (is_theme or is_sld or part_name == "ppt/presentation.xml"):
            continue
        if is_sld and not any(
            find_vendor_hits(m.group(1), where="name")
            for m in re.finditer(rb'<p:cSld[^>]*?\sname="([^"]*)"'.decode(), zmap[part_name].decode("utf-8", "ignore"))
        ):
            continue
        try:
            root = _safe_parse_xml(zmap[part_name])
        except Exception:
            continue
        changed = False
        if is_theme:
            for el in root.iter():
                ln = el.tag.split("}")[-1] if isinstance(el.tag, str) else ""
                if ln in ("theme", "themeOverride", "clrScheme", "fontScheme", "fmtScheme") and find_vendor_hits(
                    el.get("name", ""), where="name"
                ):
                    el.set("name", _clean_meta_name(el.get("name", ""), "Office" if ln != "theme" else "Office Theme"))
                    stats["theme_names"] += 1
                    changed = True
        elif is_sld:
            c_sld = root.find(f"{{{P_NS}}}cSld")
            if c_sld is not None and find_vendor_hits(c_sld.get("name", ""), where="name"):
                fallback = "自定义版式" if part_name.startswith("ppt/slideLayouts/") else ""
                new_name = _clean_meta_name(c_sld.get("name", ""), fallback)
                if new_name:
                    c_sld.set("name", new_name)
                else:
                    c_sld.attrib.pop("name", None)
                stats["layout_names"] += 1
                changed = True
        else:
            for el in root.iter():
                if el.get("name") and find_vendor_hits(el.get("name", ""), where="name"):
                    el.set("name", _clean_meta_name(el.get("name", ""), "默认节"))
                    stats["section_names"] += 1
                    changed = True
        if changed:
            zmap[part_name] = _xml_bytes(root)

    for rp in sorted(list(zmap)):
        if not rp.endswith(".rels"):
            continue
        owner = _owner_of_rels(rp)
        try:
            r_root = _safe_parse_xml(zmap[rp])
        except Exception:
            continue
        bad: set[str] = set()
        for rel in list(r_root):
            if rel.get("TargetMode") == "External" and find_vendor_hits(rel.get("Target", ""), where="name"):
                bad.add(rel.get("Id", ""))
                r_root.remove(rel)
        if not bad:
            continue
        zmap[rp] = _xml_bytes(r_root)
        stats["hyperlinks_removed"] += len(bad)
        if owner in zmap and owner.endswith(".xml"):
            try:
                o_root = _safe_parse_xml(zmap[owner])
            except Exception:
                continue
            if _detach_rel_refs(o_root, bad):
                zmap[owner] = _xml_bytes(o_root)
    return stats


# Elements whose relationship attribute is required by the schema (or that mean nothing without their target): when
# that relationship is removed the element goes too, else the part is invalid (c:externalData without r:id makes
# PowerPoint ask to repair the file).
_REL_DEPENDENT_ELEMENTS = frozenset({
    "hlinkClick", "hlinkHover", "hlinkMouseOver",
    "externalData", "videoFile", "audioFile", "quickTimeFile", "wavAudioFile", "snd",
})


def _detach_rel_refs(
    root: ET._Element,
    removed_ids: set[str],
    *,
    extra_elements: frozenset[str] = frozenset(),
    drop_optional_attrs: bool = True,
) -> bool:
    """Drop references to removed relationships from an owner part: elements that need their relationship
    (``_REL_DEPENDENT_ELEMENTS`` plus ``extra_elements``) are removed; any other ``r:*`` attribute naming a removed
    relationship (an optional one such as ``a:blip r:link``) is deleted when ``drop_optional_attrs``."""
    dependent = _REL_DEPENDENT_ELEMENTS | extra_elements
    changed = False
    for node in list(root.iter()):
        if not isinstance(node.tag, str):
            continue
        bad_attrs = [ak for ak, av in node.attrib.items() if ak.startswith(f"{{{R_NS}}}") and av in removed_ids]
        if not bad_attrs:
            continue
        parent = node.getparent()
        if node.tag.split("}")[-1] in dependent and parent is not None:
            parent.remove(node)
            changed = True
        elif drop_optional_attrs:
            for ak in bad_attrs:
                del node.attrib[ak]
            changed = True
    return changed


def scrub_vendor_marks_zmap(zmap: dict[str, bytes]) -> dict[str, int]:
    """Vendor marks outside visible text: shape names / alt text, theme / layout / section names, vendor hyperlinks.

    Never touches slide text, so it is safe on a filled deck (visible template text is cleaned at assemble time by
    :func:`scrub_template_vendor_text`; what the filler left behind is reported by the audit instead)."""
    return {"cnvpr_scrubbed": _scrub_cnvpr_watermarks(zmap), **_scrub_vendor_metadata(zmap)}


def _layer6_slide_pii_scrub(zmap: dict[str, bytes]) -> int:
    scrubbed_runs = 0
    for part_name in sorted(list(zmap)):
        if not (part_name.startswith("ppt/slides/") and part_name.endswith(".xml")):
            continue
        root = _safe_parse_xml(zmap[part_name])
        changed = False
        for p_el in root.findall(f".//{{{A_NS}}}p"):
            t_nodes = p_el.findall(f".//{{{A_NS}}}t")
            if not t_nodes:
                continue
            raw_parts = [t.text or "" for t in t_nodes]
            full_text = "".join(raw_parts)
            new_full = _scrub_slide_pii_text(full_text)
            if new_full == full_text:
                continue
            per_run = [_scrub_slide_pii_text(s) for s in raw_parts]
            if "".join(per_run) == new_full:
                for t_el, new_s in zip(t_nodes, per_run):
                    if (t_el.text or "") != new_s:
                        t_el.text = new_s
                        scrubbed_runs += 1
                        changed = True
            else:
                first_idx = next((idx for idx, val in enumerate(raw_parts) if val), 0)
                for idx, t_el in enumerate(t_nodes):
                    target_val = new_full if idx == first_idx else ""
                    if (t_el.text or "") != target_val:
                        t_el.text = target_val
                        scrubbed_runs += 1
                        changed = True
        if changed:
            zmap[part_name] = _xml_bytes(root)
    return scrubbed_runs


_BULKY_OR_LOCAL_STRIPPABLE_FONTS: frozenset[str] = frozenset({
    "等线", "等线 light", "dengxian", "dengxian light",
    "微软雅黑", "微软雅黑 light", "microsoft yahei", "microsoft yahei light", "microsoft yahei ui",
    "宋体", "新宋体", "simsun", "nsimsun", "黑体", "simhei", "华文细黑", "stxihei",
    "楷体", "kaiti", "仿宋", "fangsong",
    "calibri", "calibri light", "arial", "times new roman", "consolas", "bahnschrift", "bahnschrift semibold",
    "georgia", "roboto", "bebas neue",
    "harmonyos sans sc", "harmonyos sans sc thin", "harmonyos sans sc light",
    "harmonyos sans sc medium", "harmonyos sans sc semibold", "harmonyos sans sc bold", "harmonyos sans sc black",
    "鸿蒙黑体", "鸿蒙黑体 medium", "鸿蒙黑体 bold", "鸿蒙黑体 black",
    "思源黑体 cn", "思源黑体 cn regular", "思源黑体 cn normal", "思源黑体 cn light",
    "思源黑体 cn medium", "思源黑体 cn bold", "思源黑体 cn heavy",
    "source han sans cn", "source han sans cn light", "source han sans cn medium",
    "source han sans cn bold", "source han sans cn heavy",
    "思源宋体 cn", "思源宋体 cn regular", "思源宋体 cn medium", "思源宋体 cn bold", "思源宋体 cn heavy",
    "source han serif cn", "source han serif sc heavy", "noto sans sc", "noto serif sc",
    "alibaba puhuiti", "alibaba puhuiti r", "alibaba puhuiti m",
    "阿里巴巴普惠体", "阿里巴巴普惠体 r", "阿里巴巴普惠体 m", "阿里巴巴普惠体 b", "阿里巴巴普惠体 l",
    "opposans", "opposans r", "opposans m", "opposans b", "opposans h",
    "优设标题黑", "youshebiaotihei", "演示镇魂行楷", "演示夏行楷", "创客贴金刚体", "腾讯体 w7",
})


def _prune_embedded_fonts_in_zmap(zmap: dict[str, bytes]) -> tuple[int, int]:
    """Strip unreferenced and bulky standard/vault `.fntdata` fonts while retaining rare slide-used artistic fonts."""
    slide_typefaces: set[str] = set()
    for part_name, blob in zmap.items():
        if part_name.startswith("ppt/slides/slide") and part_name.endswith(".xml"):
            try:
                s_root = _safe_parse_xml(blob)
                for el in s_root.iter():
                    if el.tag.split("}")[-1] in ("latin", "ea", "cs"):
                        tf = (el.get("typeface") or "").strip()
                        if tf and not tf.startswith("+"):
                            slide_typefaces.add(tf.lower())
            except Exception:
                continue

    rels_path = "ppt/_rels/presentation.xml.rels"
    rid_to_target: dict[str, str] = {}
    if rels_path in zmap:
        try:
            for rel in _safe_parse_xml(zmap[rels_path]):
                if rel.get("TargetMode") != "External" and rel.get("Id"):
                    rid_to_target[rel.get("Id") or ""] = _resolve_rel("ppt/presentation.xml", rel.get("Target", ""))
        except Exception:
            rid_to_target = {}

    kept_rids: set[str] = set()
    kept_parts: set[str] = set()
    r_prefix = f"{{{R_NS}}}"
    if "ppt/presentation.xml" in zmap:
        pres_root = _safe_parse_xml(zmap["ppt/presentation.xml"])
        pres_changed = False
        for ef_lst in list(pres_root.findall(f".//{{{P_NS}}}embeddedFontLst")):
            for ef in list(ef_lst.findall(f"{{{P_NS}}}font/..")) or list(ef_lst):
                f_el = ef.find(f"{{{P_NS}}}font")
                tf_low = ((f_el.get("typeface") or "").strip().lower()) if f_el is not None else ""
                ef_rids = {
                    av
                    for child in ef
                    for ak, av in child.attrib.items()
                    if ak.startswith(r_prefix) and av
                }
                keep = bool(tf_low) and (tf_low in slide_typefaces) and (tf_low not in _BULKY_OR_LOCAL_STRIPPABLE_FONTS)
                if keep:
                    kept_rids |= ef_rids
                    for rid in ef_rids:
                        if rid in rid_to_target:
                            kept_parts.add(rid_to_target[rid])
                else:
                    ef_lst.remove(ef)
                    pres_changed = True
            if len(ef_lst) == 0 and ef_lst.getparent() is not None:
                ef_lst.getparent().remove(ef_lst)
                pres_changed = True
        if pres_changed:
            zmap["ppt/presentation.xml"] = _xml_bytes(pres_root)

    if rels_path in zmap:
        rels_root = _safe_parse_xml(zmap[rels_path])
        rels_changed = False
        for rel in list(rels_root):
            rid = rel.get("Id") or ""
            rtype = (rel.get("Type") or "").rstrip("/")
            tgt = "" if rel.get("TargetMode") == "External" else _resolve_rel("ppt/presentation.xml", rel.get("Target", ""))
            if (rtype.endswith("/font") or tgt.startswith("ppt/fonts/")) and rid not in kept_rids:
                rels_root.remove(rel)
                rels_changed = True
        if rels_changed:
            zmap[rels_path] = _xml_bytes(rels_root)

    removed_cnt = 0
    freed_bytes = 0
    for part_name in list(zmap):
        if part_name.startswith("ppt/fonts/") and part_name not in kept_parts:
            freed_bytes += len(zmap.pop(part_name, b""))
            removed_cnt += 1

    if removed_cnt > 0 and "[Content_Types].xml" in zmap:
        ct_root = _safe_parse_xml(zmap["[Content_Types].xml"])
        has_fnt = any(p.endswith(".fntdata") for p in zmap)
        has_odt = any(p.endswith(".odttf") for p in zmap)
        for ov in list(ct_root.findall(f"{{{CT_NS}}}Override")):
            pn = (ov.get("PartName") or "").lstrip("/")
            if pn.startswith("ppt/fonts/") and pn not in zmap:
                ct_root.remove(ov)
        for df in list(ct_root.findall(f"{{{CT_NS}}}Default")):
            ext = (df.get("Extension") or "").strip().lower()
            if (ext == "fntdata" and not has_fnt) or (ext == "odttf" and not has_odt):
                ct_root.remove(df)
        zmap["[Content_Types].xml"] = _xml_bytes(ct_root)

    return removed_cnt, freed_bytes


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


def _scrub_broken_and_local_path_rels(zmap: dict[str, bytes]) -> int:
    """Purge invalid OPC URIs (file:/C:\\..., ../../Users/...) and dangling internal rels causing 0x808D1001/1003."""
    C_NS_LOC = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    removed_total = 0
    for rp in sorted(list(zmap)):
        if not rp.endswith(".rels"):
            continue
        owner = _owner_of_rels(rp)
        try:
            r_root = _safe_parse_xml(zmap[rp])
        except Exception:
            continue
        bad_rids: set[str] = set()
        for rel in list(r_root):
            rid = rel.get("Id") or ""
            raw_tgt = (rel.get("Target") or "").strip()
            is_ext = rel.get("TargetMode") == "External"
            low_t = raw_tgt.lower()
            if is_ext:
                is_local_leak = (
                    low_t.startswith(("file:", "c:", "d:", "e:", "/users/", "/home/", "\\\\"))
                    or ":\\" in raw_tgt
                    or "/desktop/" in low_t
                    or "\\desktop\\" in low_t
                    or low_t.endswith((".xlsx", ".xlsm", ".xls"))
                )
                if is_local_leak:
                    r_root.remove(rel)
                    bad_rids.add(rid)
                    removed_total += 1
            else:
                resolved = _resolve_rel(owner, raw_tgt) if raw_tgt else ""
                invalid_internal = (
                    not raw_tgt
                    or ":" in raw_tgt
                    or "\\" in raw_tgt
                    or resolved.startswith("..")
                    or resolved not in zmap
                )
                if invalid_internal:
                    r_root.remove(rel)
                    bad_rids.add(rid)
                    removed_total += 1
        if bad_rids:
            zmap[rp] = _xml_bytes(r_root)
            if owner and owner in zmap and owner.endswith(".xml"):
                try:
                    ow_root = _safe_parse_xml(zmap[owner])
                    ow_changed = False
                    for ed in list(ow_root.findall(f".//{{{C_NS_LOC}}}externalData")):
                        if ed.get(f"{{{R_NS}}}id") in bad_rids and ed.getparent() is not None:
                            ed.getparent().remove(ed)
                            ow_changed = True
                    if _detach_rel_refs(ow_root, bad_rids, extra_elements=frozenset({"oleObj"}), drop_optional_attrs=False):
                        ow_changed = True
                    if ow_changed:
                        zmap[owner] = _xml_bytes(ow_root)
                except Exception:
                    pass
    return removed_total


def sanitize_pptx_zmap(
    zmap: dict[str, bytes],
    *,
    title: str = "OpenPPT Presentation",
    scrub_slide_pii: bool = False,
    strip_corner_logos: bool = True,
    scrub_vendor_text: bool = False,
) -> dict[str, Any]:
    """Run 7-layer privacy sanitization in place on an OOXML part map.

    ``scrub_vendor_text=True`` (assemble time only, before the AI fills the deck) also runs the field-level template
    vendor scrub (:func:`scrub_template_vendor_text`); vendor marks in names / theme / links are always cleaned.
    """
    deleted_parts = _layer1_docprops_rebirth(zmap, title=title)

    xlsx_scrubbed = 0
    for part_name in sorted(list(zmap)):
        if part_name.startswith("ppt/embeddings/") and part_name.lower().endswith((".xlsx", ".xlsm")):
            new_blob, changed = _scrub_xlsx_blob(zmap[part_name])
            zmap[part_name] = new_blob
            if changed:
                xlsx_scrubbed += 1

    tracking_deleted, l3_rels = _layer3_tracking_purge(zmap)
    deleted_parts |= tracking_deleted

    # Slide text first, so a corner "负责人：半刻不晚" is fixed in place instead of being dropped as a corner brand.
    vendor_text = scrub_template_vendor_text(zmap, scope="slides") if scrub_vendor_text else {}
    corner_removed, l5_rels = _layer5_corner_logos_strip(zmap) if strip_corner_logos else (0, 0)
    master_removed, l4_rels = _layer4_master_layout_clean(zmap)
    if scrub_vendor_text:
        # Layout / master decorations with vendor text were removed by layer 4; fix what is left (placeholder prompts).
        for k, v in scrub_template_vendor_text(zmap, scope="layouts").items():
            vendor_text[k] = vendor_text.get(k, 0) + v
    cnvpr_scrubbed = _scrub_cnvpr_watermarks(zmap)
    vendor_meta = _scrub_vendor_metadata(zmap)
    pii_runs = _layer6_slide_pii_scrub(zmap) if scrub_slide_pii else 0
    fonts_pruned, font_bytes_freed = _prune_embedded_fonts_in_zmap(zmap)
    broken_rels = _scrub_broken_and_local_path_rels(zmap)

    gc_deleted = _layer7_reachability_gc(zmap, deleted_parts)
    deleted_parts |= gc_deleted

    return {
        "docprops_reborn": True,
        "xlsx_scrubbed": xlsx_scrubbed,
        "tracking_parts_deleted": len(tracking_deleted),
        "rels_pruned": l3_rels + l4_rels + l5_rels + broken_rels,
        "master_layout_shapes_removed": master_removed,
        "corner_logos_removed": corner_removed,
        "cnvpr_watermarks_scrubbed": cnvpr_scrubbed,
        "vendor_scrub": {**vendor_text, **vendor_meta, "cnvpr_scrubbed": cnvpr_scrubbed},
        "slide_pii_runs_scrubbed": pii_runs,
        "embedded_fonts_removed": fonts_pruned,
        "embedded_font_bytes_freed": font_bytes_freed,
        "orphan_parts_gc": len(gc_deleted),
        "deleted_parts": sorted(deleted_parts),
    }


def sanitize_pptx_file(
    src_pptx: str | Path,
    out_pptx: str | Path | None = None,
    *,
    title: str = "OpenPPT Presentation",
    scrub_slide_pii: bool = False,
    strip_corner_logos: bool = True,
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
    )
    dst.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(str(dst), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for name in sorted(zmap):
            zout.writestr(name, zmap[name])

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
        sw_pt, sh_pt = _slide_size_pt(zmap)
        sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is not None:
            for el in sp_tree:
                el_ln = el.tag.split("}")[-1]
                if el_ln not in ("grpSp", "sp", "pic"):
                    continue
                box = _local_xfrm_box_pt(el)
                if box is not None:
                    gx, gy, gw, gh = box
                    in_top_aud = gy <= 96.0 and gh <= 76.0 and gw <= 280.0
                    in_bot_aud = gy >= (sh_pt - 86.0) and gh <= 76.0 and gw <= 280.0 and (gx <= 250.0 or gx >= sw_pt - 280.0)
                    if in_top_aud or in_bot_aud:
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
            scan_pairs = [(txt, master_pii_patterns) for txt in candidates] + [
                (txt, (("corner_brand", CORNER_PLACEHOLDER_LOGO_RE), ("corner_brand", CONTEST_OR_UNIV_EMBLEM_RE)))
                for txt in corner_candidates
            ]
        else:
            scan_pairs = [(txt, slide_global_patterns) for txt in candidates] + [
                (
                    txt,
                    (
                        ("corner_brand", CORNER_BRAND_RE),
                        ("corner_brand", CORNER_PLACEHOLDER_LOGO_RE),
                        ("corner_brand", CONTEST_OR_UNIV_EMBLEM_RE),
                    ),
                )
                for txt in corner_candidates
            ]

        for txt, pat_group in scan_pairs:
            for label, rx in pat_group:
                for m in rx.finditer(txt):
                    hit_val = m.group(0).strip()
                    if label == "email" and _is_exempt_placeholder_email(hit_val, txt):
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
                        if rx is EMAIL_RE and _is_exempt_placeholder_email(hit_val, aval):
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

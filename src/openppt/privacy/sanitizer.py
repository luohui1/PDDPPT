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

from ..ooxml.package import A_NS, CT_NS, P_NS, R_NS, REL_NS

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
INSTITUTION_RE = re.compile(r"([\u4e00-\u9fa5]{2,10}(?:大学(?!生|城|科)|学院|医院|研究所|重点实验室))")
CORNER_BRAND_RE = re.compile(
    r"([\u4e00-\u9fa5]{2,10}(?:大学(?!生|城|科)|学院)|zhong\s*guo.*xue\s*yuan|your\s*logo|您的单位标志|单位标志|请输入\s*logo|添加\s*logo|^\s*logo\s*$|半刻不晚|寻创设计|智慧树|熊猫办公|千库网|稻壳儿|优品PPT)",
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


def _scrub_slide_pii_text(text: str) -> str:
    s = PHONE_RE.sub("00000000000", text)
    s = EMAIL_RE.sub("contact@example.com", s)
    s = IDCARD_RE.sub("000000000000000000", s)
    s = PERSON_ROLE_RE.sub(r"\g<1>示例姓名", s)
    s = MASTER_WATERMARK_RE.sub("", s)
    s = CORNER_BRAND_RE.sub("示例单位", s)
    s = INSTITUTION_RE.sub("示范单位", s)
    return s


def _scrub_catalog_hdr_text(text: str) -> str:
    s = PHONE_RE.sub("00000000000", text)
    s = EMAIL_RE.sub("contact@example.com", s)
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


def _layer5_corner_logos_strip(zmap: dict[str, bytes]) -> tuple[int, int]:
    sw_pt, sh_pt = _slide_size_pt(zmap)
    removed = 0
    rels_pruned = 0

    # Pre-count top-right corner <p:pic> media targets & vector <p:grpSp> emblems repeated across >=3 slides
    corner_media_counts: dict[str, int] = {}
    corner_grp_counts: dict[tuple[int, int, int], int] = {}
    slide_parts = [p for p in sorted(zmap) if p.startswith("ppt/slides/") and p.endswith(".xml")]
    for part_name in slide_parts:
        root_tmp = _safe_parse_xml(zmap[part_name])
        sp_tmp = root_tmp.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tmp is None:
            continue
        rels_p = _rels_path(part_name)
        rid_to_media: dict[str, str] = {}
        if rels_p in zmap:
            for r_el in _safe_parse_xml(zmap[rels_p]):
                rid_to_media[r_el.get("Id", "")] = _resolve_rel(part_name, r_el.get("Target", ""))
        seen_on_slide: set[str] = set()
        seen_grp_on_slide: set[tuple[int, int, int]] = set()
        for el in sp_tmp:
            ln_tmp = el.tag.split("}")[-1]
            bx = _local_xfrm_box_pt(el)
            if bx is None:
                continue
            px, py, pw, ph = bx
            if ln_tmp == "pic" and px >= sw_pt * 0.80 and -8.0 <= py <= sh_pt * 0.16 and 8.0 <= pw <= sw_pt * 0.14 and 8.0 <= ph <= sh_pt * 0.14:
                blip = el.find(f".//{{{A_NS}}}blip")
                rid = blip.get(f"{{{R_NS}}}embed", "") if blip is not None else ""
                m_target = rid_to_media.get(rid, "")
                if m_target and "openppt_rw_" not in m_target and m_target not in seen_on_slide:
                    seen_on_slide.add(m_target)
                    corner_media_counts[m_target] = corner_media_counts.get(m_target, 0) + 1
            elif ln_tmp == "grpSp" and px >= sw_pt * 0.80 and -8.0 <= py <= sh_pt * 0.16 and 12.0 <= pw <= sw_pt * 0.14 and 12.0 <= ph <= sh_pt * 0.14:
                g_txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                n_sub = len(el.findall(f".//{{{P_NS}}}sp"))
                if not g_txt and n_sub >= 3:
                    g_sig = (int(round(pw)), int(round(ph)), n_sub)
                    if g_sig not in seen_grp_on_slide:
                        seen_grp_on_slide.add(g_sig)
                        corner_grp_counts[g_sig] = corner_grp_counts.get(g_sig, 0) + 1
    repeated_corner_media = {m for m, cnt in corner_media_counts.items() if cnt >= 2}
    repeated_corner_grps = {g for g, cnt in corner_grp_counts.items() if cnt >= 2}

    for part_name in slide_parts:
        root = _safe_parse_xml(zmap[part_name])
        sp_tree = root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
        if sp_tree is None:
            continue
        rels_p = _rels_path(part_name)
        rid_to_media = {}
        if rels_p in zmap:
            for r_el in _safe_parse_xml(zmap[rels_p]):
                rid_to_media[r_el.get("Id", "")] = _resolve_rel(part_name, r_el.get("Target", ""))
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
            in_corner_hdr = y <= 56.0 and h <= 62.0 and w <= 245.0 and (x >= sw_pt - 255.0 or x <= 220.0)
            in_top_right_logo = x >= sw_pt - 210.0 and y <= 46.0 and w <= 195.0 and h <= 54.0
            in_top_right_pic_badge = (
                ln == "pic"
                and x >= sw_pt - 185.0
                and -6.0 <= y <= 56.0
                and 45.0 <= w <= 175.0
                and 14.0 <= h <= 54.0
                and (w / max(1.0, h)) >= 2.0
            )
            cnvpr_texts = [
                f"{nv.get('name', '')} {nv.get('descr', '')} {nv.get('title', '')}".strip()
                for nv in el.findall(f".//{{{P_NS}}}cNvPr")
            ]
            has_logo_name = any(CORNER_LOGO_NAME_RE.search(s) for s in cnvpr_texts)
            has_pic_badge_attr = any(
                CNVPR_VENDOR_RE.search(s) or CORNER_BRAND_RE.search(s) or _TOP_RIGHT_LOGO_ATTR_RE.search(s)
                for s in cnvpr_texts
            )
            is_user_injected_pic = False
            if ln == "pic":
                blip_chk = el.find(f".//{{{A_NS}}}blip")
                rid_chk = blip_chk.get(f"{{{R_NS}}}embed", "") if blip_chk is not None else ""
                m_chk = rid_to_media.get(rid_chk, "")
                if "openppt_rw_" in m_chk or "user_emblem_" in m_chk:
                    is_user_injected_pic = True

            is_repeated_corner_stamp = False
            if ln == "pic" and not is_user_injected_pic and x >= sw_pt * 0.80 and -8.0 <= y <= sh_pt * 0.16 and 8.0 <= w <= sw_pt * 0.14 and 8.0 <= h <= sh_pt * 0.14:
                blip_el = el.find(f".//{{{A_NS}}}blip")
                rid_val = blip_el.get(f"{{{R_NS}}}embed", "") if blip_el is not None else ""
                if rid_to_media.get(rid_val, "") in repeated_corner_media:
                    is_repeated_corner_stamp = True
            elif ln == "grpSp" and not txt and repeated_corner_grps:
                n_sub_c = len(el.findall(f".//{{{P_NS}}}sp"))
                if n_sub_c >= 3 and (
                    (int(round(w)), int(round(h)), n_sub_c) in repeated_corner_grps
                    or any(abs(w - gw) <= 18.0 and abs(h - gh) <= 18.0 and n_sub_c == gn for gw, gh, gn in repeated_corner_grps)
                ):
                    is_repeated_corner_stamp = True

            drop_el = False
            is_left_cover_contest = (
                x < sw_pt * 0.50
                and ("创新大赛" in txt or "创业计划竞赛" in txt or "挑战杯" in txt)
            )
            if is_repeated_corner_stamp:
                drop_el = True
            elif in_corner_hdr and txt and not is_left_cover_contest and CORNER_BRAND_RE.search(txt):
                drop_el = True
            elif in_top_right_pic_badge and not is_user_injected_pic and has_pic_badge_attr:
                drop_el = True
            elif in_top_right_logo and not is_user_injected_pic and (
                has_logo_name or (txt and (CORNER_BRAND_RE.search(txt) or INSTITUTION_RE.search(txt)))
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
                    for node in list(ow_root.iter()):
                        for ak, av in list(node.attrib.items()):
                            if ak.startswith(f"{{{R_NS}}}") and av in bad_rids:
                                if node.tag.endswith(("hlinkClick", "hlinkHover", "externalData", "oleObj")) and node.getparent() is not None:
                                    node.getparent().remove(node)
                                    ow_changed = True
                                    break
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
) -> dict[str, Any]:
    """Run 7-layer privacy sanitization in place on an OOXML part map."""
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

    master_removed, l4_rels = _layer4_master_layout_clean(zmap)
    corner_removed, l5_rels = _layer5_corner_logos_strip(zmap) if strip_corner_logos else (0, 0)
    cnvpr_scrubbed = _scrub_cnvpr_watermarks(zmap)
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
                    if gy <= 56.0 and gh <= 62.0 and gw <= 245.0 and (gx >= sw_pt - 255.0 or gx <= 220.0):
                        g_txt = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                        is_left_cover_contest = (
                            gx < sw_pt * 0.50
                            and ("创新大赛" in g_txt or "创业计划竞赛" in g_txt or "挑战杯" in g_txt)
                        )
                        if g_txt and not is_left_cover_contest:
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
                (txt, (("corner_brand", CORNER_BRAND_RE),)) for txt in corner_candidates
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

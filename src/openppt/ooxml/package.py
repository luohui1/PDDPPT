"""Safe bounded OPC/OOXML package reader, validator, and blank deck synthesizer."""
from __future__ import annotations

from dataclasses import dataclass
import hashlib
import io
from pathlib import PurePosixPath
import posixpath
import re
import stat
from urllib.parse import unquote, urlsplit
import zipfile

from lxml import etree as ET

from ..errors import PackageError

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
}
A_NS = NS["a"]
P_NS = NS["p"]
R_NS = NS["r"]
REL_NS = NS["rel"]
CT_NS = NS["ct"]
C_NS = NS["c"]
A = "{" + NS["a"] + "}"
P = "{" + NS["p"] + "}"
R = "{" + NS["r"] + "}"
C = "{" + NS["c"] + "}"
REL = "{" + NS["rel"] + "}"
CT = "{" + NS["ct"] + "}"
RID = R + "id"
SHAPES = {"sp", "pic", "cxnSp", "graphicFrame", "grpSp"}
EMU = 914400
SLIDE_W_IN = 13.333333
SLIDE_H_IN = 7.5
SLIDE_W_EMU = 12192000
SLIDE_H_EMU = 6858000


def digest(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def local(element: ET._Element) -> str:
    return ET.QName(element).localname


def parse_xml(data: bytes) -> ET._Element:
    try:
        parser = ET.XMLParser(
            resolve_entities=False,
            load_dtd=False,
            no_network=True,
            huge_tree=False,
            remove_blank_text=False,
        )
        root = ET.fromstring(data, parser=parser)
        if root.getroottree().docinfo.doctype or any(isinstance(e, ET._Entity) for e in root.iter()):
            raise PackageError("UNSAFE_XML", "DTD/entity-bearing XML is not accepted")
        return root
    except ET.XMLSyntaxError as exc:
        raise PackageError("INVALID_XML", "XML cannot be parsed safely") from exc


def xml_bytes(root: ET._Element) -> bytes:
    return ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def rels_path(part: str) -> str:
    parent, name = posixpath.split(part)
    return posixpath.join(parent, "_rels", name + ".rels") if part else "_rels/.rels"


def owner_of_rels(part: str) -> str:
    if part == "_rels/.rels":
        return ""
    path = PurePosixPath(part)
    return str(path.parent.parent / path.name[:-5]).replace("\\", "/")


def resolve_target(owner: str, target: str) -> str:
    parsed = urlsplit(target)
    if parsed.scheme or parsed.netloc or parsed.query:
        raise PackageError("INVALID_RELATIONSHIP", "Internal relationship is not a package path")
    path = unquote(parsed.path)
    if "\\" in path or "\x00" in path:
        raise PackageError("INVALID_RELATIONSHIP", "Unsafe package path")
    resolved = posixpath.normpath(
        path.lstrip("/") if path.startswith("/") else posixpath.join(posixpath.dirname(owner), path)
    )
    if resolved == ".." or resolved.startswith("../") or resolved == ".":
        raise PackageError("INVALID_RELATIONSHIP", "Relationship escapes package root")
    return resolved


def pack_parts(parts: dict[str, bytes]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts):
            zf.writestr(name, parts[name])
    return out.getvalue()


@dataclass(frozen=True)
class Limits:
    zip_bytes: int = 512 * 1024 * 1024
    entries: int = 20000
    total_bytes: int = 1024 * 1024 * 1024
    part_bytes: int = 256 * 1024 * 1024
    xml_bytes: int = 32 * 1024 * 1024
    ratio: int = 1000


class Package:
    """In-memory OPC/OOXML container supporting safe inspection, updates, and validation."""

    def __init__(self, data: bytes, limits: Limits = Limits()) -> None:
        if len(data) > limits.zip_bytes:
            raise PackageError("PACKAGE_LIMIT", "Compressed package exceeds size limit")
        self.source_bytes = data
        self.sha256 = digest(data)
        self.parts: dict[str, bytes] = {}
        self._roots: dict[str, ET._Element] = {}
        try:
            with zipfile.ZipFile(io.BytesIO(data)) as archive:
                infos = archive.infolist()
                if len(infos) > limits.entries or sum(i.file_size for i in infos) > limits.total_bytes:
                    raise PackageError("PACKAGE_LIMIT", "Too many parts or excessive expanded size")
                seen: set[str] = set()
                for info in infos:
                    name = info.filename
                    if (
                        name in seen
                        or "\\" in name
                        or "\x00" in name
                        or name.startswith("/")
                        or ".." in PurePosixPath(name).parts
                        or re.match(r"^[A-Za-z]:", name)
                    ):
                        raise PackageError("UNSAFE_ZIP_PATH", "Duplicate or unsafe package member")
                    seen.add(name)
                    if info.flag_bits & 1 or stat.S_ISLNK(info.external_attr >> 16):
                        raise PackageError("UNSAFE_ZIP_ENTRY", "Encrypted or symlink ZIP entry")
                    if info.is_dir():
                        continue
                    if info.file_size > limits.part_bytes or info.file_size / max(1, info.compress_size) > limits.ratio:
                        raise PackageError("PACKAGE_LIMIT", "Part exceeds expansion limits")
                    if name.lower().endswith("vbaproject.bin"):
                        raise PackageError("ACTIVE_CONTENT", "Macro projects are not accepted")
                    if name.endswith((".xml", ".rels")) and info.file_size > limits.xml_bytes:
                        raise PackageError("PACKAGE_LIMIT", "XML part exceeds size limit")
                    self.parts[name] = archive.read(info)
        except (zipfile.BadZipFile, RuntimeError, NotImplementedError) as exc:
            raise PackageError("INVALID_PACKAGE", "PPTX is not a supported unencrypted ZIP") from exc
        if "[Content_Types].xml" not in self.parts or "ppt/presentation.xml" not in self.parts:
            raise PackageError("INVALID_PACKAGE", "Presentation and content types are required")
        for name, part in self.parts.items():
            if name.endswith((".xml", ".rels")):
                self._roots[name] = parse_xml(part)
        if ET.QName(self.xml("ppt/presentation.xml")).namespace != NS["p"]:
            raise PackageError("UNSUPPORTED_NAMESPACE", "Only Transitional PresentationML is supported")

    def xml(self, part: str) -> ET._Element:
        if part not in self._roots:
            if part not in self.parts:
                raise PackageError("MISSING_PART", f"Package part does not exist: {part}")
            self._roots[part] = parse_xml(self.parts[part])
        return self._roots[part]

    def relationships(self, part: str) -> list[dict]:
        name = rels_path(part)
        if name not in self.parts:
            return []
        return [
            {
                "id": e.get("Id"),
                "type": e.get("Type", ""),
                "external": e.get("TargetMode") == "External",
                "target": e.get("Target", ""),
                "resolved": None if e.get("TargetMode") == "External" else resolve_target(part, e.get("Target", "")),
            }
            for e in self.xml(name)
        ]

    def related(self, part: str, kind: str) -> str | None:
        candidates = [
            r["resolved"]
            for r in self.relationships(part)
            if not r["external"] and r["type"].rsplit("/", 1)[-1] == kind
        ]
        if len(candidates) > 1:
            raise PackageError("AMBIGUOUS_RELATIONSHIP", f"Multiple '{kind}' relationships on {part}")
        return candidates[0] if candidates else None

    def slides(self) -> list[str]:
        links = {r["id"]: r for r in self.relationships("ppt/presentation.xml")}
        result: list[str] = []
        for el in self.xml("ppt/presentation.xml").findall("p:sldIdLst/p:sldId", NS):
            relation = links.get(el.get(RID))
            if not relation or relation["external"] or not relation["type"].endswith("/slide"):
                raise PackageError("INVALID_SLIDE_REFERENCE", "Slide ID does not reference a native slide")
            result.append(relation["resolved"])
        return result

    def slide_size_emu(self) -> tuple[int, int]:
        sld_sz = self.xml("ppt/presentation.xml").find("p:sldSz", NS)
        if sld_sz is not None:
            cx = sld_sz.get("cx")
            cy = sld_sz.get("cy")
            if cx and cy and cx.isdigit() and cy.isdigit():
                return int(cx), int(cy)
        return SLIDE_W_EMU, SLIDE_H_EMU

    def chain(self, slide: str) -> dict:
        layout = self.related(slide, "slideLayout")
        master = self.related(layout, "slideMaster") if layout else None
        theme = self.related(master, "theme") if master else None
        overrides = [self.related(p, "themeOverride") for p in (master, layout, slide) if p]
        return {
            "slide": slide,
            "layout": layout,
            "master": master,
            "theme": theme,
            "themeOverrides": [p for p in overrides if p],
        }

    def validate(self) -> list[dict]:
        errors: list[dict] = []
        for name in self.parts:
            if not name.endswith(".rels"):
                continue
            seen: set[str] = set()
            for rel in self.relationships(owner_of_rels(name)):
                if not rel["id"] or rel["id"] in seen:
                    errors.append({"code": "DUPLICATE_REL_ID", "part": name})
                seen.add(rel["id"])
                if not rel["external"] and rel["resolved"] not in self.parts:
                    errors.append({"code": "MISSING_REL_TARGET", "part": name, "target": rel["resolved"]})
        # A chart / embedded workbook / SmartArt part may belong to one slide only: PowerPoint refuses to open a
        # package where two slides point at the same chart part.
        chart_owners: dict[str, str] = {}
        for name in self.parts:
            if not re.fullmatch(r"ppt/slides/slide\d+\.xml", name):
                continue
            for rel in self.relationships(name):
                tgt = rel["resolved"]
                if rel["external"] or not tgt.startswith(("ppt/charts/", "ppt/embeddings/", "ppt/diagrams/")):
                    continue
                if tgt in chart_owners and chart_owners[tgt] != name:
                    errors.append({"code": "SHARED_SLIDE_PART", "part": name, "target": tgt, "other": chart_owners[tgt]})
                chart_owners.setdefault(tgt, name)
        # One level down: a chart's userShapes drawing (and its embedded workbook) belongs to that chart only; two
        # chart copies pointing at one drawing are the same sharing bug one level deeper.
        sub_owners: dict[str, str] = {}
        for name in sorted(t for t in chart_owners if t.startswith("ppt/charts/") and t in self.parts):
            for rel in self.relationships(name):
                tgt = rel["resolved"]
                if rel["external"] or not tgt.startswith(("ppt/drawings/", "ppt/embeddings/")):
                    continue
                if tgt in sub_owners and sub_owners[tgt] != name:
                    errors.append({"code": "SHARED_CHART_PART", "part": name, "target": tgt, "other": sub_owners[tgt]})
                sub_owners.setdefault(tgt, name)
        for name, root in self._roots.items():
            if not name.endswith(".xml"):
                continue
            for color in root.findall(".//a:srgbClr", NS):
                if not re.fullmatch(r"[0-9A-Fa-f]{6}", color.get("val", "")):
                    errors.append({"code": "INVALID_RGB_COLOR", "part": name})
            ids = [e.get("id") for e in root.findall(".//p:cNvPr", NS)]
            if len(ids) != len(set(ids)):
                errors.append({"code": "DUPLICATE_SHAPE_ID", "part": name})
            available = {r["id"] for r in self.relationships(name)}
            for el in root.iter():
                for key, value in el.attrib.items():
                    if key.startswith("{" + NS["r"] + "}") and value not in available:
                        errors.append({"code": "UNBOUND_REL_ID", "part": name, "id": value})
            for el in root.findall(".//a:stCxn", NS) + root.findall(".//a:endCxn", NS):
                if el.get("id") not in ids:
                    errors.append({"code": "MISSING_CONNECTOR_TARGET", "part": name})
        from .pp_blockers import find_powerpoint_blockers  # noqa: PLC0415

        def _live(part: str) -> set[str]:
            return {r["id"] for r in self.relationships(part) if r["external"] or r["resolved"] in self.parts}

        errors.extend(find_powerpoint_blockers(list(self._roots), self._roots.get, _live))
        defaults: dict[str, str] = {}
        overrides: dict[str, str] = {}
        for el in self.xml("[Content_Types].xml"):
            if local(el) == "Default":
                defaults[el.get("Extension", "").lower()] = el.get("ContentType", "")
            if local(el) == "Override":
                overrides[unquote(el.get("PartName", "")).lstrip("/")] = el.get("ContentType", "")
        for name in self.parts:
            if name != "[Content_Types].xml" and name not in overrides and name.rsplit(".", 1)[-1].lower() not in defaults:
                errors.append({"code": "MISSING_CONTENT_TYPE", "part": name})
        try:
            for slide in self.slides():
                chain = self.chain(slide)
                if not all(chain.get(k) in self.parts for k in ("slide", "layout", "master", "theme")):
                    errors.append({"code": "INCOMPLETE_DESIGN_CHAIN", "part": slide})
        except PackageError as exc:
            errors.append({"code": exc.code, "message": exc.message})
        return errors

    def write(self, updates: dict[str, bytes], deletes: set[str] | None = None) -> bytes:
        """Return updated PPTX bytes supporting updates, new parts, and deletions."""
        new_parts = dict(self.parts)
        for d in deletes or set():
            new_parts.pop(d, None)
        new_parts.update(updates)
        return pack_parts(new_parts)

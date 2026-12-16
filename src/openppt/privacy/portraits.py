"""Replace identifiable portraits in the media part itself, including reused image fills."""
from __future__ import annotations

from functools import lru_cache
import hashlib
from io import BytesIO
import posixpath
import re
from threading import Lock

from lxml import etree as ET
from PIL import Image, ImageDraw, ImageOps, UnidentifiedImageError

from ..ooxml.package import A_NS, P_NS, R_NS

_ROLE = re.compile(r"头像|证件照|个人照|肖像|人物照|人员照片|个人照片|成员照片|导师照片|大头照|半身照|portrait|avatar|head[ _-]?shot|profile[ _-]?(?:photo|pic)", re.I)
_TEAM = re.compile(r"团队介绍|团队成员|成员介绍|核心团队|指导教师|指导老师|个人简介|个人介绍|导师介绍|项目成员|团队风采|团队简介|创始团队|师资团队|个人简历|个人信息|我们的团队|our team|team members", re.I)
_IMAGE = (".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tiff", ".tif", ".webp")
_LOCK = Lock()
# Cache only digests and decisions; never hold original photographs here.
_decisions: dict[bytes, bool] = {}


@lru_cache(maxsize=1)
def _detector():
    try:
        import cv2
        model = cv2.CascadeClassifier(cv2.data.haarcascades + "haarcascade_frontalface_default.xml")
        return None if model.empty() else model
    except (ImportError, AttributeError, OSError):
        return None


def _has_face(blob: bytes, image: Image.Image) -> bool:
    if min(image.size) < 48 or image.width * image.height > 32_000_000:
        return False
    key = hashlib.sha256(blob).digest()
    with _LOCK:
        if key in _decisions:
            return _decisions[key]
        detector = _detector()
        if detector is None:
            return False
        import numpy as np
        frame = ImageOps.exif_transpose(image).convert("L")
        frame.thumbnail((560, 560))
        faces = detector.detectMultiScale(np.asarray(frame), scaleFactor=1.12, minNeighbors=6, minSize=(25, 25))
        result = len(faces) > 0
        if len(_decisions) >= 3000:
            _decisions.clear()
        _decisions[key] = result
        return result


@lru_cache(maxsize=48)
def _silhouette(fmt: str, aspect: int) -> bytes:
    # Generate a fresh, neutral avatar without source pixels or EXIF.
    w, h = max(160, min(900, aspect * 4)), 400
    unit = min(w, h)
    cx, cy = w / 2, h * .40
    art = Image.new("RGB", (w, h), "#e5ebf2")
    draw = ImageDraw.Draw(art)
    def oval(x, y, rx, ry):
        draw.ellipse((x-rx, y-ry, x+rx, y+ry), fill="#879bb2")
    oval(cx, cy, .166*unit, .181*unit)
    oval(cx, cy+.56*unit, .36*unit, .325*unit)
    out = BytesIO()
    art.save(out, format=fmt, quality=93)
    return out.getvalue()


def replace_portraits(parts: dict[str, bytes]) -> dict:
    marked: set[str] = set()
    uses = []
    for name, raw in list(parts.items()):
        if not name.startswith(("ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/")) or not name.endswith(".xml"):
            continue
        folder, filename = posixpath.split(name)
        rels = parts.get(f"{folder}/_rels/{filename}.rels")
        if not rels:
            continue
        targets = {rel.get("Id"): posixpath.normpath(posixpath.join(folder, rel.get("Target", ""))).lstrip("/")
                   for rel in ET.fromstring(rels) if rel.get("TargetMode") != "External" and rel.get("Type", "").endswith("/image")}
        if not targets:
            continue
        root = ET.fromstring(raw)
        team = bool(_TEAM.search("".join(n.text or "" for n in root.iter(f"{{{A_NS}}}t"))))
        for shape in root.iter(f"{{{P_NS}}}pic", f"{{{P_NS}}}sp"):
            nv = shape.find(f".//{{{P_NS}}}cNvPr")
            if nv is None:
                continue
            labels = " ".join(nv.get(k, "") for k in ("name", "descr", "title"))
            meta = shape.find(f".//{{{A_NS}}}xfrm/{{{A_NS}}}ext")
            w = int(meta.get("cx", 0)) if meta is not None else 0
            h = int(meta.get("cy", 0)) if meta is not None else 0
            portrait_slot = team and 0.48 <= w / max(1, h) <= 1.19 and 380000 <= h <= 5000000
            for blip in shape.iter(f"{{{A_NS}}}blip"):
                target = targets.get(blip.get(f"{{{R_NS}}}embed"))
                if not target or target not in parts:
                    continue
                if _ROLE.search(labels) or _ROLE.search(target) or portrait_slot:
                    marked.add(target)
                uses.append((name, root, shape, nv, target))
    replaced: set[str] = set()
    missed = 0
    fingerprints = {hashlib.sha256(parts[n]).digest() for n in marked}
    for name, blob in list(parts.items()):
        if not name.startswith("ppt/media/") or not name.lower().endswith(_IMAGE):
            continue
        try:
            with Image.open(BytesIO(blob)) as img:
                explicit = name in marked or (fingerprints and hashlib.sha256(blob).digest() in fingerprints)
                if not explicit and not _has_face(blob, img):
                    continue
                parts[name] = _silhouette(img.format or "PNG", round(img.width * 100 / max(1, img.height)))
                replaced.add(name)
        except (UnidentifiedImageError, OSError, ValueError, Image.DecompressionBombError):
            missed += 1
    changed = {}
    for name, root, shape, nv, target in uses:
        if target not in replaced:
            continue
        nv.set("name", f"Avatar {nv.get('id', '')}")
        nv.attrib.pop("descr", None)
        nv.attrib.pop("title", None)
        for crop in list(shape.iter(f"{{{A_NS}}}srcRect")):
            crop.getparent().remove(crop)
        changed[name] = root
    for name, root in changed.items():
        parts[name] = ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
    return {"portraits_replaced": len(replaced), "face_detection_available": _detector() is not None,
            "images_unreadable": missed, "unsupported_portraits": len(marked - replaced)}

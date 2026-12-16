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
_MIN_PORTRAIT_SIDE_EMU = int(58 * 12700)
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
    if min(image.size) < 96 or image.width * image.height > 32_000_000:
        return False
    key = hashlib.sha256(blob).digest()
    with _LOCK:
        if key in _decisions:
            return _decisions[key]
        import numpy as np
        if "A" in image.getbands():
            alpha_arr = np.asarray(image.getchannel("A"), dtype=np.uint8)
            if float((alpha_arr < 40).mean()) >= 0.12:
                if len(_decisions) >= 3000:
                    _decisions.clear()
                _decisions[key] = False
                return False
        rgb_thumb = ImageOps.exif_transpose(image).convert("RGB")
        rgb_thumb.thumbnail((128, 128))
        arr_rgb = np.asarray(rgb_thumb, dtype=np.uint8)
        q = arr_rgb.astype(np.uint16) >> 3
        packed = (q[..., 0] << 10) | (q[..., 1] << 5) | q[..., 2]
        if int(np.unique(packed).size) < 380:
            if len(_decisions) >= 3000:
                _decisions.clear()
            _decisions[key] = False
            return False
        detector = _detector()
        if detector is None:
            return False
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


def _strip_stale_donor_cnvpr_meta(nv: ET._Element) -> bool:
    """Clear stale donor descr/title metadata from a shape without altering its name/id."""
    modified = False
    for attr in ("descr", "title"):
        val = nv.get(attr)
        if val is not None and not val.startswith("openppt_"):
            nv.attrib.pop(attr, None)
            modified = True
    return modified


def replace_portraits(
    parts: dict[str, bytes],
    *,
    preserve_media: set[str] | None = None,
    media_provenance: dict[str, str] | None = None,
) -> dict:
    preserved = {str(p).lstrip("/") for p in (preserve_media or ()) if p}
    prov_map = {
        str(k).lstrip("/"): str(v).strip().lower()
        for k, v in (media_provenance or {}).items()
        if k and v
    }
    engine_media: set[str] = set(preserved) | {
        p for p, pv in prov_map.items() if pv == "engine_generated"
    }
    user_media: set[str] = {
        p for p, pv in prov_map.items() if pv == "user_supplied"
    }
    engine_media -= user_media

    marked: set[str] = set()
    small_only_targets: set[str] = set()
    non_small_targets: set[str] = set()
    uses = []
    changed: dict[str, ET._Element] = {}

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
            nv_name = nv.get("name", "")
            nv_descr = nv.get("descr", "")
            nv_title = nv.get("title", "")
            labels = " ".join((nv_name, nv_descr, nv_title))
            is_user_cnvpr = nv_name.startswith("openppt_user_") or nv_descr.startswith("openppt_user_")
            is_engine_cnvpr = (not is_user_cnvpr) and (
                nv_name.startswith("openppt_") or nv_descr.startswith("openppt_")
            )
            blip_targets = [
                targets.get(blip.get(f"{{{R_NS}}}embed"))
                for blip in shape.iter(f"{{{A_NS}}}blip")
            ]
            valid_targets = [t for t in blip_targets if t and t in parts]

            if is_user_cnvpr:
                user_media.update(valid_targets)
                engine_media.difference_update(valid_targets)
                if _strip_stale_donor_cnvpr_meta(nv):
                    changed[name] = root
                continue
            if is_engine_cnvpr:
                engine_media.update(t for t in valid_targets if t not in user_media)
                continue

            if valid_targets and any(t in user_media for t in valid_targets):
                if _strip_stale_donor_cnvpr_meta(nv):
                    changed[name] = root
                continue
            if valid_targets and all(t in engine_media for t in valid_targets):
                continue

            meta = shape.find(f".//{{{A_NS}}}xfrm/{{{A_NS}}}ext")
            w = int(meta.get("cx", 0)) if meta is not None else 0
            h = int(meta.get("cy", 0)) if meta is not None else 0
            is_small_frame = meta is not None and max(w, h) < _MIN_PORTRAIT_SIDE_EMU
            portrait_slot = team and 0.48 <= w / max(1, h) <= 1.19 and 380000 <= h <= 5000000
            for target in valid_targets:
                if target in engine_media or target in user_media:
                    continue
                if is_small_frame:
                    small_only_targets.add(target)
                    continue
                non_small_targets.add(target)
                if _ROLE.search(labels) or _ROLE.search(target) or portrait_slot:
                    marked.add(target)
                uses.append((name, root, shape, nv, target))

    exempt_all = engine_media | user_media
    marked -= exempt_all
    engine_fingerprints = {hashlib.sha256(parts[n]).digest() for n in engine_media if n in parts}
    user_fingerprints = {hashlib.sha256(parts[n]).digest() for n in user_media if n in parts}
    exempt_fingerprints = engine_fingerprints | user_fingerprints
    if exempt_fingerprints:
        marked = {n for n in marked if n in parts and hashlib.sha256(parts[n]).digest() not in exempt_fingerprints}

    replaced: set[str] = set()
    exempted_engine_seen: set[str] = set()
    exempted_user_seen: set[str] = set()
    missed = 0
    fingerprints = {hashlib.sha256(parts[n]).digest() for n in marked if n in parts}
    for name, blob in list(parts.items()):
        if not name.startswith("ppt/media/") or not name.lower().endswith(_IMAGE):
            continue
        digest = hashlib.sha256(blob).digest()
        if name in user_media or digest in user_fingerprints:
            exempted_user_seen.add(name)
            continue
        if name in engine_media or digest in engine_fingerprints:
            exempted_engine_seen.add(name)
            continue
        if name in small_only_targets and name not in non_small_targets and name not in marked:
            continue
        try:
            with Image.open(BytesIO(blob)) as img:
                explicit = name in marked or (fingerprints and digest in fingerprints)
                if not explicit and not _has_face(blob, img):
                    continue
                parts[name] = _silhouette(img.format or "PNG", round(img.width * 100 / max(1, img.height)))
                replaced.add(name)
        except (UnidentifiedImageError, OSError, ValueError, Image.DecompressionBombError):
            missed += 1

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
    return {
        "portraits_replaced": len(replaced),
        "donor_portraits_replaced": len(replaced),
        "exempted_engine_media": len(exempted_engine_seen),
        "exempted_user_media": len(exempted_user_seen),
        "face_detection_available": _detector() is not None,
        "images_unreadable": missed,
        "unsupported_portraits": len(marked - replaced),
    }

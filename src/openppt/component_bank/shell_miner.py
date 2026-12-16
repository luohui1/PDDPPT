"""Extract clean donor StageShell M0/M4 atmospheres and compose procedural high-craft stages."""
from __future__ import annotations

from copy import deepcopy
import io
import json
from pathlib import Path
import posixpath

from lxml import etree as ET
from PIL import Image

from ..ooxml.cascade import sanitize_transferred_subtree
from ..ooxml.package import A, EMU, NS, P, Package, R, REL, digest, local
from ..palettes import Palette, clamp_hex, hex_to_oklch, mix_hex
from ..vault.credentials import get_cache_root
from ..visuals.domain_artists import (
    render_cyber_stage_wallpaper,
    render_hud_edge_flare_rgba,
    render_scientific_stage_wallpaper,
)
from .media_recolor import (
    M0_STAGE_BACKGROUND,
    classify_slide_media,
    deck_consensus_logo_hashes,
    recolor_opaque_wallpaper_blob,
    strip_embedded_fonts_and_master_leaks,
)

_SHELL_CACHE: dict[tuple[str, str], dict] = {}


def _bank_shells_dir() -> Path:
    d = get_cache_root() / "component_bank" / "shells"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _measure_img_luminance(blob: bytes) -> float | None:
    try:
        with Image.open(io.BytesIO(blob)) as im:
            rgb = im.convert("RGB").resize((24, 14), Image.Resampling.BILINEAR)
            ls = sorted(hex_to_oklch(f"{r:02X}{g:02X}{b:02X}")[0] for r, g, b in rgb.getdata())
            return ls[len(ls) // 2] if ls else None
    except Exception:
        return None


def _extract_bg_blob_for_slide(pkg: Package, slide_part: str) -> bytes | None:
    parts_to_try = [slide_part]
    layout = pkg.related(slide_part, "slideLayout")
    if layout:
        parts_to_try.append(layout)
    master = pkg.related(layout, "slideMaster") if layout else None
    if master:
        parts_to_try.append(master)

    for owner in parts_to_try:
        root = pkg.xml(owner)
        rmap = {r["id"]: r["resolved"] for r in pkg.relationships(owner) if not r["external"]}
        bg_blip = root.find("p:cSld/p:bg//a:blipFill/a:blip", NS)
        if bg_blip is not None:
            mp = rmap.get(bg_blip.get(R + "embed", ""))
            if mp and mp in pkg.parts:
                return pkg.parts[mp]
        for item in classify_slide_media(pkg, owner) if owner == slide_part else []:
            if item["role"] == M0_STAGE_BACKGROUND and item.get("media_part") in pkg.parts:
                blob = pkg.parts[item["media_part"]]
                if len(blob) >= 12000:
                    return blob
    return None


def extract_stage_shell_bundle(pptx_path: Path, shell_id: str, mode: str) -> dict | None:
    """Extract clean M0 stage wallpaper assets for ``cover`` and ``body`` from a donor PPTX."""
    try:
        pkg = strip_embedded_fonts_and_master_leaks(Package(pptx_path.read_bytes()))
    except Exception:
        return None
    slides = pkg.slides()
    if not slides:
        return None

    _ = deck_consensus_logo_hashes(pkg)
    cover_blob = _extract_bg_blob_for_slide(pkg, slides[0])
    body_blob = None
    for cand in slides[2:-1] if len(slides) >= 4 else slides[1:]:
        b = _extract_bg_blob_for_slide(pkg, cand)
        if b is not None:
            body_blob = b
            break
    if body_blob is None:
        body_blob = cover_blob

    if cover_blob is None and body_blob is None:
        return None

    ref_blob = body_blob or cover_blob
    assert ref_blob is not None
    med_l = _measure_img_luminance(ref_blob)
    if med_l is None:
        return None
    want_dark = mode == "flagship_3d"
    if want_dark and med_l > 0.48:
        return None
    if not want_dark and med_l < 0.52:
        return None

    out_dir = _bank_shells_dir() / f"{mode}_{shell_id}"
    out_dir.mkdir(parents=True, exist_ok=True)
    meta = {
        "shell_id": f"{mode}_{shell_id}",
        "mode": mode,
        "source_file": pptx_path.name,
        "median_l": round(med_l, 3),
        "is_dark_stage": med_l < 0.45,
        "has_cover_bg": cover_blob is not None,
        "has_body_bg": body_blob is not None,
    }
    if cover_blob is not None:
        try:
            with Image.open(io.BytesIO(cover_blob)) as im:
                buf = io.BytesIO()
                im.convert("RGB").save(buf, format="JPEG", quality=90, optimize=True)
                (out_dir / "cover_m0.jpg").write_bytes(buf.getvalue())
        except Exception:
            meta["has_cover_bg"] = False
    if body_blob is not None:
        try:
            with Image.open(io.BytesIO(body_blob)) as im:
                buf = io.BytesIO()
                im.convert("RGB").save(buf, format="JPEG", quality=90, optimize=True)
                (out_dir / "body_m0.jpg").write_bytes(buf.getvalue())
        except Exception:
            meta["has_body_bg"] = False

    (out_dir / "meta.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    _SHELL_CACHE.clear()
    return meta


def resolve_stage_wallpaper(palette: Palette, mode: str, role: str = "body", variant: int = 0) -> bytes:
    """Return high-craft M0 1920x1080 JPEG wallpaper recolored to ``palette``."""
    shells_root = get_cache_root() / "component_bank" / "shells"
    if (mode == "flagship_3d" or palette.is_dark_stage) and shells_root.is_dir():
        # Prefer verified perspective cosmic cyber stage donors (e.g. D009) alternating with crisp 3D cyber grids
        candidates = sorted(shells_root.glob("flagship_3d_ms_d009/meta.json"))
        for mp in candidates:
            try:
                meta = json.loads(mp.read_text(encoding="utf-8"))
            except Exception:
                continue
            if bool(meta.get("is_dark_stage")) != palette.is_dark_stage:
                continue
            fname = "cover_m0.jpg" if role in ("cover", "closing", "section") else "body_m0.jpg"
            img_p = mp.parent / fname
            if img_p.is_file() and (variant % 2 == 1 or role == "closing"):
                recolored = recolor_opaque_wallpaper_blob(img_p.read_bytes(), palette)
                if recolored is not None:
                    return recolored

    if mode == "flagship_3d" or palette.is_dark_stage:
        return render_cyber_stage_wallpaper(palette, size=(1920, 1080), variant=variant % 3)
    return render_scientific_stage_wallpaper(palette, size=(1920, 1080), variant=variant % 2)


def apply_stage_shell_to_slide(
    s_root: ET._Element,
    s_rels_root: ET._Element,
    new_parts: dict[str, bytes],
    palette: Palette,
    *,
    mode: str,
    role: str = "body",
    variant: int = 0,
) -> dict:
    """Attach M0 recolored/procedural wallpaper into ``<p:bg>`` of ``s_root``."""
    wallpaper = resolve_stage_wallpaper(palette, mode, role=role, variant=variant)
    media_part = f"ppt/media/stage_{mode}_{role}_{digest(wallpaper)[:10]}.jpg"
    if media_part not in new_parts:
        new_parts[media_part] = wallpaper

    existing_rids = {el.get("Id") for el in s_rels_root if el.get("Id")}
    r_idx = 1
    while f"rIdBg{r_idx}" in existing_rids:
        r_idx += 1
    rid = f"rIdBg{r_idx}"
    ET.SubElement(
        s_rels_root,
        REL + "Relationship",
        Id=rid,
        Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        Target=posixpath.relpath(media_part, "ppt/slides"),
    )

    csld = s_root.find("p:cSld", NS)
    assert csld is not None
    old_bg = csld.find("p:bg", NS)
    if old_bg is not None:
        csld.remove(old_bg)
    bg = ET.Element(P + "bg")
    bg_pr = ET.SubElement(bg, P + "bgPr")
    bf = ET.SubElement(bg_pr, A + "blipFill", dpi="0", rotWithShape="1")
    ET.SubElement(bf, A + "blip", **{R + "embed": rid})
    ET.SubElement(bf, A + "srcRect")
    st = ET.SubElement(bf, A + "stretch")
    ET.SubElement(st, A + "fillRect")
    ET.SubElement(bg_pr, A + "effectLst")
    csld.insert(0, bg)

    # Also measure real backdrop hex at stage center for accurate WCAG enforcement
    try:
        with Image.open(io.BytesIO(wallpaper)) as im:
            rgb = im.convert("RGB").resize((12, 8), Image.Resampling.BILINEAR)
            px = list(rgb.getdata())
            r_m = round(sum(p[0] for p in px) / len(px))
            g_m = round(sum(p[1] for p in px) / len(px))
            b_m = round(sum(p[2] for p in px) / len(px))
            real_stage_hex = f"{r_m:02X}{g_m:02X}{b_m:02X}"
    except Exception:
        real_stage_hex = palette.stage_bg

    return {"stage_hex": real_stage_hex, "media_part": media_part}

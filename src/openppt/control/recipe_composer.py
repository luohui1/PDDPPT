"""Controllable Pin-or-Auto recipe drafting, cross-vault composition, custom Hex/font overrides, and hot-swap."""
from __future__ import annotations

import colorsys
import copy
from dataclasses import asdict, replace
import json
import os
from pathlib import Path
import posixpath
import re
import shutil
import tempfile
from typing import Any
import zipfile

from lxml import etree as ET

from ..assembler.full_stack_recolor import (
    ALL_RECOLOR_PRESETS,
    SOURCE_BANDS,
    _accumulate_xml_hue_hist,
    _weighted_circular_median_deg,
    align_donor_slides_to_anchor_hue,
    infer_source_band,
    recolor_media_blob,
    recolor_pptx_full_stack,
    recolor_xml_bytes,
)
from ..assembler.ooxml_splicer import (
    _ordered_slide_paths,
    _read_zip_map,
    _rebuild_content_types_xml,
    _rels_path_for,
    _resolve_rel_target,
    compose_pure_ooxml,
    strip_audio_video_and_broken_slide_links,
)
from ..assembler.shell_harmonizer import auto_build_harmonize_spec, harmonize_assembled_shell
from ..ooxml.package import A_NS, P_NS, R_NS, REL_NS
from ..palettes import PALETTES, Palette, StyleMode, clamp_hex, derive_custom_palette
from ..privacy.sanitizer import (
    sanitize_pptx_zmap,
    _scrub_slide_pii_text,
)
from ..rewriter.faithful_rewriter import (
    THEME_OR_SYMBOL_FONTS,
    _coerce_font_profile,
    _extract_embedded_fonts,
    _map_font_alias,
    _pick_font_for_run,
    _set_typeface,
    normalize_package_fonts,
)
from ..rewriter.semantic_autobinder import resolve_recolor_from_band
from ..rewriter.slot_contract import extract_slot_contract
from ..scene_bank.cool_bank import (
    DEFAULT_FLAGSHIP_SCENES,
    SCENE_ALIASES,
    SCENE_LABELS_ZH,
    STYLE_FONT_PROFILES,
    infer_flagship_style,
    plan_flagship_deck,
)
from ..scene_bank.scientific_bank import (
    DEFAULT_SCIENTIFIC_SCENES,
    SCIENTIFIC_FONT_PROFILES,
    infer_scientific_style,
    plan_scientific_deck,
)
from ..visuals.visual_constraints import compile_visual_constraints
from .catalog import (
    _aspect_label,
    _collect_all_catalog_entries,
    _infer_custom_slide_scene,
    _load_ms_cool_cached,
    _scrub_mid_dots,
    _slide_counts,
    _strip_vba_macros_from_zmap,
    extract_deck_theme_colors,
    list_catalog_decks,
    resolve_slide_ref,
    search_catalog_slides,
)


def _default_font_profile(mode: str, style: str) -> dict[str, Any]:
    if mode == "scientific":
        return dict(SCIENTIFIC_FONT_PROFILES.get(style, SCIENTIFIC_FONT_PROFILES["nsfc_navy"]))
    return dict(STYLE_FONT_PROFILES.get(style, STYLE_FONT_PROFILES["neon_blue"]))


def _merge_font_profiles(base_fp: dict[str, Any], user_fp: dict[str, Any] | None) -> dict[str, Any]:
    if not user_fp:
        return dict(base_fp)
    raw = dict(user_fp)
    merged = dict(base_fp)
    if "title" in raw and "display_ea" not in raw:
        raw["display_ea"] = raw["title"]
    if "body" in raw and "body_ea" not in raw:
        raw["body_ea"] = raw["body"]
    if "latin" in raw and "body_latin" not in raw:
        raw["body_latin"] = raw["latin"]
    if "num" in raw and "body_latin" not in raw:
        raw["body_latin"] = raw["num"]

    for k, v in raw.items():
        if v is not None:
            merged[k] = _map_font_alias(str(v)) if k != "display_min_pt" else float(v)

    # Cascade shorthand user overrides cleanly so headings and Latin runs follow user intent
    if "display_ea" in raw and "display_latin" not in raw:
        merged["display_latin"] = merged["display_ea"]
    if "body_ea" in raw and "body_bold_ea" not in raw:
        b_ea = str(merged["body_ea"])
        if b_ea == "HarmonyOS Sans SC":
            merged["body_bold_ea"] = "HarmonyOS Sans SC Medium"
        elif b_ea == "OPPOSans R":
            merged["body_bold_ea"] = "OPPOSans M"
        elif b_ea == "Alibaba PuHuiTi R":
            merged["body_bold_ea"] = "Alibaba PuHuiTi M"
        else:
            merged["body_bold_ea"] = b_ea
    if "body_ea" in raw and "heading_ea" not in raw:
        merged["heading_ea"] = merged["body_bold_ea"]
    if "body_latin" in raw and "heading_latin" not in raw:
        merged["heading_latin"] = merged["body_latin"]
    return _coerce_font_profile(merged)


def _is_font_profile_customized(user_fp: dict[str, Any] | None, default_fp: dict[str, Any]) -> bool:
    if not user_fp or not isinstance(user_fp, dict):
        return False
    norm_u = _merge_font_profiles(default_fp, user_fp)
    norm_d = _coerce_font_profile(default_fp)
    compare_keys = (
        "display_ea",
        "display_latin",
        "heading_ea",
        "heading_latin",
        "body_bold_ea",
        "body_ea",
        "body_latin",
        "hero_brush_ea",
    )
    return any(str(norm_u.get(k, "")) != str(norm_d.get(k, "")) for k in compare_keys)


def _apply_font_profile_override(pptx_path: Path, font_profile: dict[str, Any]) -> dict[str, Any]:
    """Update theme fontScheme and explicit run/paragraph typefaces across the `.pptx`."""
    fp = _coerce_font_profile(font_profile)
    with zipfile.ZipFile(str(pptx_path), "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist() if not n.endswith("/")}

    embedded = _extract_embedded_fonts(zmap)
    norm_parts = normalize_package_fonts(zmap, fp, embedded_fonts=embedded)
    run_parts_updated = 0

    for part_name, blob in list(zmap.items()):
        if not part_name.endswith(".xml"):
            continue
        if not part_name.startswith((
            "ppt/slides/slide",
            "ppt/slideLayouts/slideLayout",
            "ppt/slideMasters/slideMaster",
            "ppt/charts/",
        )):
            continue
        root = ET.fromstring(blob)
        touched = False
        for tag_name in ("rPr", "defRPr", "endParaRPr"):
            for rpr in root.findall(f".//{{{A_NS}}}{tag_name}"):
                ea_el = rpr.find(f"{{{A_NS}}}ea")
                lat_el = rpr.find(f"{{{A_NS}}}latin")
                cs_el = rpr.find(f"{{{A_NS}}}cs")
                if ea_el is None and lat_el is None and cs_el is None:
                    continue
                orig_ea = (ea_el.get("typeface") or "").strip() if ea_el is not None else ""
                orig_lat = (lat_el.get("typeface") or "").strip() if lat_el is not None else ""
                orig_any = orig_ea or orig_lat
                if orig_any in THEME_OR_SYMBOL_FONTS:
                    continue
                sz_str = rpr.get("sz")
                pt = int(sz_str) / 100.0 if sz_str and sz_str.isdigit() else 12.0
                is_bold = rpr.get("b") in ("1", "true")
                picked_ea, picked_lat = _pick_font_for_run(pt, is_bold, orig_any, fp)
                if picked_ea != orig_ea or picked_lat != orig_lat:
                    _set_typeface(rpr, picked_ea, picked_lat)
                    touched = True
        if touched:
            zmap[part_name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            run_parts_updated += 1

    tmp_p = pptx_path.with_name(f".{pptx_path.stem}.fonttmp{pptx_path.suffix}")
    try:
        with zipfile.ZipFile(str(tmp_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for k in sorted(zmap):
                zout.writestr(k, zmap[k])
        os.replace(str(tmp_p), str(pptx_path))
    finally:
        if tmp_p.exists():
            tmp_p.unlink(missing_ok=True)
    return {"theme_and_unverified_parts": norm_parts, "run_parts_updated": run_parts_updated}


def _resolve_custom_palette_obj(spec: str | dict[str, Any], *, mode: StyleMode) -> Palette:
    if isinstance(spec, str):
        return derive_custom_palette(spec, mode=mode)
    if isinstance(spec, dict):
        eff_mode: StyleMode = "scientific" if str(spec.get("mode") or mode) == "scientific" else "flagship_3d"
        pri = str(spec.get("primary") or spec.get("primary_hex") or spec.get("hex") or "").strip()
        acc = spec.get("accent") or spec.get("accent_hex")
        acc_s = str(acc).strip() if acc else None
        pal = derive_custom_palette(pri or ("0F3D7A" if eff_mode == "scientific" else "0B4F8A"), mode=eff_mode, accent_hex=acc_s)
        overrides: dict[str, Any] = {}
        for k in ("highlight", "stage_bg", "stage_bg_alt", "card_bg", "card_border", "text_main", "text_muted", "dark", "light"):
            if spec.get(k):
                overrides[k] = clamp_hex(str(spec[k]))
        if isinstance(spec.get("chart_series"), (list, tuple)) and spec["chart_series"]:
            overrides["chart_series"] = tuple(clamp_hex(str(c)) for c in spec["chart_series"])
        if overrides:
            pal = replace(pal, **overrides)
        return pal
    raise ValueError(f"Unsupported custom_palette value: {spec!r}")


def _palette_to_dict(pal: Palette) -> dict[str, Any]:
    d = asdict(pal)
    d["chart_series"] = list(pal.chart_series)
    return d


def _infer_deck_source_band(pptx_path: Path, fallback_fam: str | None = None) -> str:
    import numpy as np

    hist = np.zeros(360, dtype=np.float64)
    try:
        with zipfile.ZipFile(str(pptx_path), "r") as zin:
            for name in zin.namelist():
                if name.endswith(".xml") and name.startswith(("ppt/slides/slide", "ppt/theme/theme")):
                    _accumulate_xml_hue_hist(zin.read(name), hist)
    except Exception:
        pass
    dom_hue = _weighted_circular_median_deg(hist)
    if dom_hue is None:
        return infer_source_band(fallback_fam)
    if 166.0 <= dom_hue <= 265.0:
        return "blue"
    if 76.0 <= dom_hue < 166.0:
        return "green"
    if 265.0 < dom_hue <= 325.0:
        return "violet"
    if dom_hue > 325.0 or dom_hue < 15.0:
        return "crimson"
    if 15.0 <= dom_hue <= 58.0:
        return "orange"
    return "all_cool"


def _set_theme_clr_scheme(zmap: dict[str, bytes], pal: Palette) -> int:
    """Update `<a:clrScheme>` slots inside `ppt/theme/theme*.xml` to exact palette Hex colors."""
    series = list(pal.chart_series) or [pal.primary, pal.accent, pal.highlight]
    slot_map = {
        "dk1": pal.dark if pal.mode == "scientific" else pal.text_main,
        "lt1": pal.light if pal.mode == "scientific" else pal.stage_bg,
        "dk2": pal.primary,
        "lt2": pal.stage_bg_alt,
        "accent1": pal.primary,
        "accent2": pal.accent,
        "accent3": pal.highlight,
        "accent4": clamp_hex(series[min(3, len(series) - 1)]),
        "accent5": clamp_hex(series[min(4, len(series) - 1)]),
        "accent6": clamp_hex(series[min(1, len(series) - 1)]),
    }
    touched = 0
    for part_name, blob in list(zmap.items()):
        if not (part_name.startswith("ppt/theme/theme") and part_name.endswith(".xml")):
            continue
        root = ET.fromstring(blob)
        scheme = root.find(f".//{{{A_NS}}}clrScheme")
        if scheme is None:
            continue
        for slot_name, hex_val in slot_map.items():
            slot_el = scheme.find(f"{{{A_NS}}}{slot_name}")
            if slot_el is None:
                continue
            for ch in list(slot_el):
                slot_el.remove(ch)
            ET.SubElement(slot_el, f"{{{A_NS}}}srgbClr", val=clamp_hex(hex_val))
        zmap[part_name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        touched += 1
    return touched


def _apply_custom_palette_to_pptx(
    src_pptx: Path,
    out_pptx: Path,
    pal: Palette,
    *,
    anchor_fam: str | None = None,
    only_slides: set[int] | None = None,
) -> dict[str, Any]:
    """Recolor XML, media, and theme clrScheme toward a custom OKLCH Palette."""
    pri_hex = clamp_hex(pal.primary)
    r, g, b = int(pri_hex[0:2], 16) / 255.0, int(pri_hex[2:4], 16) / 255.0, int(pri_hex[4:6], 16) / 255.0
    hh, ss, _ = colorsys.rgb_to_hsv(r, g, b)
    target_hue = round(hh * 360.0, 2)
    is_neutral = ss < 0.14
    preset = {
        "target_hue": target_hue,
        "spread": 0.24 if is_neutral else 0.52,
        "sat_scale": 0.35 if is_neutral else 0.96,
        "val_scale": 0.98,
        "dark_desat": 0.45 if is_neutral else 0.08,
    }
    from_band = _infer_deck_source_band(src_pptx, anchor_fam)
    if from_band not in SOURCE_BANDS:
        from_band = "all_cool"

    with zipfile.ZipFile(str(src_pptx), "r") as zin:
        zmap = {n: zin.read(n) for n in zin.namelist() if not n.endswith("/")}

    xml_parts = 0
    xml_colors = 0
    media_recolored = 0
    allowed_xml_prefixes = (
        "ppt/theme/",
        "ppt/slides/",
        "ppt/slideLayouts/",
        "ppt/slideMasters/",
        "ppt/charts/",
        "ppt/tableStyles.xml",
    )
    target_media: set[str] | None = None
    target_charts: set[str] | None = None
    if only_slides is not None:
        used_target: set[str] = set()
        used_other: set[str] = set()
        for name, blob in zmap.items():
            m = re.match(r"^ppt/slides/_rels/slide(\d+)\.xml\.rels$", name)
            if not m:
                continue
            s_no = int(m.group(1))
            rel_txt = blob.decode("utf-8", errors="ignore")
            for tgt in re.findall(r'Target="\.\./([^"]+)"', rel_txt):
                full_p = "ppt/" + tgt
                (used_target if s_no in only_slides else used_other).add(full_p)
        target_media = {p for p in used_target if p.startswith("ppt/media/") and p not in used_other}
        target_charts = {p for p in used_target if p.startswith("ppt/charts/")}

    for name, data in list(zmap.items()):
        if name.endswith(".xml") and name.startswith(allowed_xml_prefixes):
            do_xml = True
            if only_slides is not None:
                if name.startswith(("ppt/theme/", "ppt/slideLayouts/", "ppt/slideMasters/")):
                    do_xml = False
                elif name.startswith("ppt/slides/slide"):
                    sm = re.match(r"^ppt/slides/slide(\d+)\.xml$", name)
                    do_xml = bool(sm and int(sm.group(1)) in only_slides)
                elif name.startswith("ppt/charts/") and target_charts is not None:
                    do_xml = name in target_charts
            if do_xml:
                new_data, cnt = recolor_xml_bytes(data, preset, from_band)
                if cnt > 0:
                    zmap[name] = new_data
                    xml_parts += 1
                    xml_colors += cnt
        elif name.startswith("ppt/media/"):
            if target_media is None or name in target_media:
                new_blob, chg = recolor_media_blob(name, data, preset, from_band)
                if chg:
                    zmap[name] = new_blob
                    media_recolored += 1

    theme_touched = _set_theme_clr_scheme(zmap, pal) if only_slides is None else 0

    tmp_p = out_pptx.with_name(f".{out_pptx.stem}.custpal{out_pptx.suffix}")
    try:
        with zipfile.ZipFile(str(tmp_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for k in sorted(zmap):
                zout.writestr(k, zmap[k])
        os.replace(str(tmp_p), str(out_pptx))
    finally:
        if tmp_p.exists():
            tmp_p.unlink(missing_ok=True)

    return {
        "custom_palette": pal.name,
        "from_band": from_band,
        "target_hue": target_hue,
        "xml_parts_touched": xml_parts,
        "xml_colors_shifted": xml_colors,
        "media_recolored": media_recolored,
        "theme_schemes_updated": theme_touched,
    }


def _compose_single_deck_keep_branding(
    anchor_pptx: Path,
    sequence: list[dict[str, Any]],
    out_pptx: Path,
) -> dict[str, Any]:
    """Slice/reorder slides inside a single user template while preserving all org logos and masters."""
    fmap = _read_zip_map(anchor_pptx)
    orig_slides = _ordered_slide_paths(fmap)
    orig_snapshot = dict(fmap)

    for old_p in list(fmap):
        if old_p.startswith("ppt/slides/slide") and old_p.endswith(".xml"):
            del fmap[old_p]
        elif old_p.startswith("ppt/slides/_rels/slide") and old_p.endswith(".xml.rels"):
            del fmap[old_p]

    ct_root = ET.fromstring(fmap["[Content_Types].xml"])
    CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
    for ov in list(ct_root.findall(f"{{{CT_NS}}}Override")):
        pn = (ov.get("PartName") or "").lstrip("/")
        if pn.startswith("ppt/slides/slide") and pn.endswith(".xml"):
            ct_root.remove(ov)

    new_slide_paths: list[str] = []
    for out_i, item in enumerate(sequence, start=1):
        pno = int(item["slide"])
        if pno < 1 or pno > len(orig_slides):
            raise IndexError(f"Slide {pno} out of range 1..{len(orig_slides)} in {anchor_pptx}")
        src_sp = orig_slides[pno - 1]
        dst_sp = f"ppt/slides/slide{out_i}.xml"
        fmap[dst_sp] = orig_snapshot[src_sp]
        src_rp = _rels_path_for(src_sp)
        dst_rp = _rels_path_for(dst_sp)
        if src_rp in orig_snapshot:
            fmap[dst_rp] = orig_snapshot[src_rp]
        ET.SubElement(
            ct_root,
            f"{{{CT_NS}}}Override",
            PartName="/" + dst_sp,
            ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
        )
        new_slide_paths.append(dst_sp)

    pres_root = ET.fromstring(fmap["ppt/presentation.xml"])
    pres_rels = ET.fromstring(fmap["ppt/_rels/presentation.xml.rels"])
    REL_TYPE_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
    used_p_rids = set()
    for rel in list(pres_rels):
        if rel.get("Type") == REL_TYPE_SLIDE:
            pres_rels.remove(rel)
        else:
            used_p_rids.add(rel.get("Id"))

    sld_lst = pres_root.find(f"{{{P_NS}}}sldIdLst")
    if sld_lst is None:
        sld_lst = ET.SubElement(pres_root, f"{{{P_NS}}}sldIdLst")
    for ch in list(sld_lst):
        sld_lst.remove(ch)

    r_idx = 1
    for s_idx, sp_p in enumerate(new_slide_paths):
        while f"rId{r_idx}" in used_p_rids:
            r_idx += 1
        prid = f"rId{r_idx}"
        used_p_rids.add(prid)
        rel_el = ET.SubElement(pres_rels, f"{{{REL_NS}}}Relationship")
        rel_el.set("Id", prid)
        rel_el.set("Type", REL_TYPE_SLIDE)
        rel_el.set("Target", posixpath.relpath(sp_p, "ppt"))
        sid_el = ET.SubElement(sld_lst, f"{{{P_NS}}}sldId")
        sid_el.set("id", str(256 + s_idx))
        sid_el.set(f"{{{R_NS}}}id", prid)

    fmap["ppt/presentation.xml"] = ET.tostring(pres_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
    fmap["ppt/_rels/presentation.xml.rels"] = ET.tostring(pres_rels, xml_declaration=True, encoding="UTF-8", standalone="yes")
    fmap["[Content_Types].xml"] = ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    strip_audio_video_and_broken_slide_links(fmap, set(new_slide_paths), strip_av=True, drop_notes=True)
    _strip_vba_macros_from_zmap(fmap)
    sanitize_pptx_zmap(fmap, keep_branding=True, scrub_slide_pii=True)

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(str(out_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k in sorted(fmap):
            zout.writestr(k, fmap[k])

    return {
        "out_pptx": str(out_pptx.resolve()),
        "slides": len(new_slide_paths),
        "bg_transplanted": 0,
        "donors_recolored": 0,
        "keep_branding_preserved": True,
    }


def _restore_anchor_branding_if_needed(
    anchor_pptx: Path,
    assembled_pptx: Path,
    sequence: list[dict[str, Any]],
) -> None:
    """Restore anchor master/layout brand shapes after cross-deck splice when keep_branding=True."""
    anc_map = _read_zip_map(anchor_pptx)
    dst_map = _read_zip_map(assembled_pptx)
    changed = False
    for pn, orig_blob in anc_map.items():
        if pn in dst_map and pn.endswith(".xml") and pn.startswith(("ppt/slideMasters/", "ppt/slideLayouts/")):
            if dst_map[pn] != orig_blob:
                # Re-attach original master/layout XML while ensuring all rIds exist in dst_map
                rp = _rels_path_for(pn)
                if rp in anc_map and rp in dst_map:
                    anc_rids = {r.get("Id") for r in ET.fromstring(anc_map[rp])}
                    dst_rids = {r.get("Id") for r in ET.fromstring(dst_map[rp])}
                    if anc_rids.issubset(dst_rids):
                        dst_map[pn] = orig_blob
                        changed = True
    if changed:
        with zipfile.ZipFile(str(assembled_pptx), "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for k in sorted(dst_map):
                zout.writestr(k, dst_map[k])


def inspect_template_deck(
    deck_id_or_path: str | Path,
    *,
    keep_branding: bool = True,
    cache_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Inspect a registered or local `.pptx` template and build a ready-to-edit 1:1 pinned recipe."""
    raw_ref = str(deck_id_or_path)
    info = resolve_slide_ref(raw_ref, fetch_cloud=True, prefer_capsule=False, cache_dir=cache_dir)
    pptx_raw = info.get("pptx_path")
    if not pptx_raw or not Path(pptx_raw).is_file():
        raise FileNotFoundError(f"Template PPTX could not be resolved locally: {deck_id_or_path!r}")

    pptx_p = Path(pptx_raw).resolve()
    zmap = _read_zip_map(pptx_p)
    theme_colors = extract_deck_theme_colors(zmap)
    contract = extract_slot_contract(pptx_p)
    size_pt = list(contract.get("slide_size_pt") or info.get("size_pt") or [960.0, 540.0])
    total_slides = int(contract.get("slide_count") or len(contract.get("slides") or []))

    eff_mode = str(info.get("mode") or ("flagship_3d" if theme_colors.get("is_dark_stage") else "scientific"))
    eff_fam = str(info.get("color_family") or ("neon_blue" if eff_mode == "flagship_3d" else "nsfc_navy"))
    eff_keep = bool(keep_branding)
    deck_name = _scrub_slide_pii_text(_scrub_mid_dots(info.get("deck_name") or pptx_p.stem), keep_branding=eff_keep)
    canonical_base = info["deck_id"] if info["source"] != "local" else f"local:{pptx_p}"
    font_profile = _default_font_profile(eff_mode, eff_fam)

    # Pull scene metadata from catalog entry when available
    scene_by_page: dict[int, str] = {}
    if info["source"] != "local":
        for entry in _collect_all_catalog_entries(include_custom=True, cache_dir=cache_dir):
            if entry["deck_id"] == info["deck_id"]:
                for sl in entry.get("_slides") or []:
                    pno = int(sl.get("p", 0))
                    if pno > 0 and sl.get("scene"):
                        scene_by_page[pno] = str(sl["scene"])
                break

    recipe_slides: list[dict[str, Any]] = []
    slide_scenes: list[dict[str, Any]] = []
    for sl_c in contract.get("slides") or []:
        pno = int(sl_c.get("slide") or 1)
        sc = scene_by_page.get(pno) or _infer_custom_slide_scene(sl_c, total_slides, eff_mode)
        sc_zh = _scrub_mid_dots(SCENE_LABELS_ZH.get(sc, sc))
        sl_ref = f"{canonical_base}#p{pno:02d}"
        pics = sl_c.get("replaceable_pics") or []
        content_pics = [p for p in pics if p.get("role") == "content_photo"]

        slide_scenes.append({
            "slide": pno,
            "target_scene": sc,
            "deck_name": deck_name,
            "orig_p": pno,
            "slide_ref": sl_ref,
        })
        recipe_slides.append({
            "out_slide": pno,
            "target_scene": sc,
            "scene_zh": sc_zh,
            "pin": True,
            "slide_ref": sl_ref,
            "filters": {},
            "component_bindings": {
                "chart_type": "auto",
                "show_trend_arrow": "auto",
                "show_pedestal": (eff_mode == "flagship_3d"),
                "pic_components": [],
            },
            "slots_count": len(sl_c.get("slots") or []),
            "charts_count": len(sl_c.get("charts") or []),
            "tables_count": len(sl_c.get("tables") or []),
            "photos_count": len(content_pics) if content_pics else len(pics),
        })

    contract["topic"] = deck_name
    contract["mode"] = eff_mode
    contract["resolved_style"] = eff_fam
    contract["font_profile"] = font_profile
    contract["theme_colors"] = theme_colors
    contract["keep_branding"] = eff_keep
    contract["slide_scenes"] = slide_scenes
    if eff_keep:
        contract["detected_donor_brands"] = []

    deck_meta = {
        "deck_id": info["deck_id"],
        "source": info["source"],
        "name": deck_name,
        "mode": eff_mode,
        "color_family": eff_fam,
        "slide_count": total_slides,
        "aspect_ratio": _aspect_label(size_pt),
        "size_pt": size_pt,
        "source_path": str(pptx_p),
        "keep_branding": eff_keep,
        "theme_colors": theme_colors,
    }
    recipe_1to1 = {
        "version": "openppt_controllable_recipe_v1",
        "topic": deck_name,
        "mode": eff_mode,
        "style": "auto",
        "resolved_style": eff_fam,
        "anchor_ref": canonical_base,
        "harmonize_shell": False,
        "keep_branding": eff_keep,
        "chapters": None,
        "custom_palette": None,
        "font_profile": font_profile,
        "slides": recipe_slides,
    }
    return {
        "deck": deck_meta,
        "contract": contract,
        "theme_colors": theme_colors,
        "recipe_1to1": recipe_1to1,
    }


def _find_entry_by_ref(ref_str: str, cache_dir: Path | str | None = None) -> dict[str, Any] | None:
    info = resolve_slide_ref(ref_str, fetch_cloud=False, prefer_capsule=False, cache_dir=cache_dir)
    if info.get("unresolved"):
        return None
    for entry in _collect_all_catalog_entries(include_custom=True, cache_dir=cache_dir):
        if entry["deck_id"] == info["deck_id"]:
            return entry
    return None


def _plan_from_custom_or_local_anchor(
    topic: str,
    *,
    anchor_ref: str,
    mode: str,
    style: str,
    scenes: list[str] | None,
    cache_dir: Path | str | None,
) -> dict[str, Any]:
    inspected = inspect_template_deck(anchor_ref, keep_branding=True, cache_dir=cache_dir)
    deck_meta = inspected["deck"]
    eff_mode = mode if mode in ("flagship_3d", "scientific") else deck_meta["mode"]
    eff_style = style if style != "auto" else deck_meta["color_family"]
    req_scenes = list(scenes) if scenes else [s["target_scene"] for s in inspected["recipe_1to1"]["slides"]]
    if not req_scenes:
        req_scenes = list(DEFAULT_FLAGSHIP_SCENES if eff_mode == "flagship_3d" else DEFAULT_SCIENTIFIC_SCENES)

    anchor_slides = inspected["recipe_1to1"]["slides"]
    used_pages: set[int] = set()
    plan_slides: list[dict[str, Any]] = []
    for out_i, sc in enumerate(req_scenes, start=1):
        canon_sc = SCENE_ALIASES.get(sc, sc)
        match = next(
            (s for s in anchor_slides if int(s["out_slide"]) not in used_pages and s["target_scene"] == canon_sc),
            None,
        )
        if match is None:
            match = next((s for s in anchor_slides if int(s["out_slide"]) not in used_pages), None)
        if match is None and anchor_slides:
            match = anchor_slides[(out_i - 1) % len(anchor_slides)]
        orig_p = int(match["out_slide"]) if match else 1
        used_pages.add(orig_p)
        plan_slides.append({
            "out_slide": out_i,
            "target_scene": canon_sc,
            "scene_zh": _scrub_mid_dots(SCENE_LABELS_ZH.get(canon_sc, canon_sc)),
            "source_role": "anchor",
            "deck_name": deck_meta["name"],
            "deck_id": deck_meta["deck_id"],
            "rel": deck_meta["source_path"],
            "color_family": deck_meta["color_family"],
            "orig_p": orig_p,
            "orig_scene": match["target_scene"] if match else canon_sc,
        })

    return {
        "mode": eff_mode,
        "topic": topic,
        "resolved_style": eff_style,
        "font_profile": _default_font_profile(eff_mode, eff_style),
        "anchor_deck": {
            "name": deck_meta["name"],
            "deck_id": deck_meta["deck_id"],
            "rel": deck_meta["source_path"],
            "color_family": deck_meta["color_family"],
            "size_pt": deck_meta["size_pt"],
        },
        "keep_branding": bool(deck_meta.get("keep_branding", True)),
        "slides": plan_slides,
    }


def draft_controllable_recipe(
    topic: str,
    *,
    mode: str = "flagship_3d",
    style: str = "auto",
    scenes: list[str] | None = None,
    chapters: list[str] | None = None,
    anchor_ref: str | None = None,
    candidates_per_slide: int = 4,
    cache_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Draft an editable Pin-or-Auto recipe with smart auto defaults and Top-N candidate alternatives."""
    eff_mode = "scientific" if str(mode).strip().lower() == "scientific" else "flagship_3d"
    cache_p = Path(cache_dir) if cache_dir is not None else None
    keep_branding = False

    anchor_entry = _find_entry_by_ref(anchor_ref, cache_dir) if anchor_ref else None
    if anchor_ref and (anchor_entry is None or anchor_entry["source"] in ("custom", "local")):
        plan = _plan_from_custom_or_local_anchor(
            topic,
            anchor_ref=anchor_ref,
            mode=eff_mode,
            style=style,
            scenes=scenes,
            cache_dir=cache_dir,
        )
        keep_branding = bool(plan.get("keep_branding", True))
    else:
        anchor_query: str | None = None
        if anchor_entry is not None:
            raw_rel = str((anchor_entry.get("_raw") or {}).get("rel") or anchor_entry["name"])
            anchor_query = raw_rel

        if eff_mode == "flagship_3d":
            ms_bank, _, _ = _load_ms_cool_cached(cache_dir)
            if ms_bank is not None or (cache_dir is None and os.environ.get("OPENPPT_OFFLINE", "").strip() != "1"):
                plan = plan_flagship_deck(
                    topic,
                    style=style,
                    scenes=scenes,
                    anchor_query=anchor_query,
                    bank=ms_bank,
                    cache_dir=cache_p,
                )
            else:
                custom_decks = list_catalog_decks(mode="flagship_3d", query=None, include_custom=True, limit=5, cache_dir=cache_dir)
                if custom_decks:
                    plan = _plan_from_custom_or_local_anchor(
                        topic,
                        anchor_ref=custom_decks[0]["deck_id"],
                        mode=eff_mode,
                        style=style,
                        scenes=scenes,
                        cache_dir=cache_dir,
                    )
                    keep_branding = bool(plan.get("keep_branding", True))
                else:
                    plan = plan_scientific_deck(topic, palette=style, scenes=scenes, cache_dir=cache_p)
                    eff_mode = "scientific"
        else:
            plan = plan_scientific_deck(
                topic,
                palette=style,
                scenes=scenes,
                anchor_query=anchor_query,
                cache_dir=cache_p,
            )

    # Map rel -> canonical deck_id across all catalog entries
    all_entries = _collect_all_catalog_entries(include_custom=True, cache_dir=cache_dir)
    deck_id_by_rel: dict[str, str] = {}
    for entry in all_entries:
        raw_rel = str((entry.get("_raw") or {}).get("rel") or entry.get("source_path") or "")
        if raw_rel:
            deck_id_by_rel[raw_rel] = entry["deck_id"]
        deck_id_by_rel[entry["name"]] = entry["deck_id"]

    anchor_deck_info = plan.get("anchor_deck") or {}
    anchor_rel = str(anchor_deck_info.get("rel") or "")
    resolved_anchor_ref = (
        anchor_deck_info.get("deck_id")
        or deck_id_by_rel.get(anchor_rel)
        or deck_id_by_rel.get(str(anchor_deck_info.get("name") or ""))
        or anchor_ref
    )

    resolved_style = str(plan.get("resolved_style") or ("neon_blue" if eff_mode == "flagship_3d" else "nsfc_navy"))
    font_profile = dict(plan.get("font_profile") or _default_font_profile(eff_mode, resolved_style))

    _light_styles = {"cobalt_light", "emerald_fresh", "warm_consumer", "nsfc_navy", "crimson_award", "teal_lab", "academic_purple", "warm_academic", "slate_minimal"}
    _default_pedestal = eff_mode == "flagship_3d" and resolved_style not in _light_styles

    recipe_slides: list[dict[str, Any]] = []
    for item in plan.get("slides") or []:
        out_slide = int(item.get("out_slide", len(recipe_slides) + 1))
        target_scene = str(item.get("target_scene") or "general_layout")
        orig_p = int(item.get("orig_p") or 1)
        item_rel = str(item.get("rel") or "")
        item_deck_id = (
            item.get("deck_id")
            or deck_id_by_rel.get(item_rel)
            or deck_id_by_rel.get(str(item.get("deck_name") or ""))
            or resolved_anchor_ref
            or "unknown:deck"
        )
        primary_ref = f"{item_deck_id}#p{orig_p:02d}"

        cands = search_catalog_slides(
            mode=eff_mode,
            scene=target_scene,
            limit=max(12, candidates_per_slide * 4),
            cache_dir=cache_dir,
        )
        if len(cands) < candidates_per_slide:
            extra = search_catalog_slides(
                mode=eff_mode,
                limit=max(12, candidates_per_slide * 3),
                cache_dir=cache_dir,
            )
            seen_c = {c["slide_ref"] for c in cands}
            for ec in extra:
                if ec["slide_ref"] not in seen_c:
                    cands.append(ec)
                    seen_c.add(ec["slide_ref"])

        alternatives: list[dict[str, Any]] = []
        seen_alts: set[str] = {primary_ref}
        for c in cands:
            sref = str(c["slide_ref"])
            if sref in seen_alts:
                continue
            seen_alts.add(sref)
            alternatives.append(c)
            if len(alternatives) >= max(0, int(candidates_per_slide)):
                break

        recipe_slides.append({
            "out_slide": out_slide,
            "target_scene": target_scene,
            "scene_zh": _scrub_mid_dots(item.get("scene_zh") or SCENE_LABELS_ZH.get(target_scene, target_scene)),
            "pin": False,
            "slide_ref": primary_ref,
            "filters": {},
            "component_bindings": {
                "chart_type": "auto",
                "show_trend_arrow": "auto",
                "show_pedestal": _default_pedestal,
                "pic_components": [],
            },
            "alternatives": alternatives,
        })

    clean_chapters = [_scrub_mid_dots(c) for c in chapters if _scrub_mid_dots(c)] if chapters is not None else None
    return {
        "version": "openppt_controllable_recipe_v1",
        "topic": _scrub_mid_dots(topic),
        "mode": eff_mode,
        "style": style,
        "resolved_style": resolved_style,
        "design_world": plan.get("design_world"),
        "project_archetype": plan.get("project_archetype"),
        "anchor_domain": plan.get("anchor_domain"),
        "anchor_fit_score": plan.get("anchor_fit_score"),
        "anchor_fit_note": plan.get("anchor_fit_note"),
        "preserve_native_palette": bool(plan.get("preserve_native_palette", False)),
        "color_policy": "preserve_native" if (style == "auto" and plan.get("preserve_native_palette")) else "auto",
        "anchor_ref": resolved_anchor_ref,
        "harmonize_shell": True,
        "keep_branding": keep_branding,
        "chapters": clean_chapters,
        "custom_palette": None,
        "font_profile": font_profile,
        "slides": recipe_slides,
    }


def _candidate_matches_filters(cand: dict[str, Any], flt: dict[str, Any]) -> bool:
    if flt.get("has_chart") is not None and bool(cand.get("has_chart")) != bool(flt["has_chart"]):
        return False
    if flt.get("has_table") is not None and bool(cand.get("has_table")) != bool(flt["has_table"]):
        return False
    if flt.get("min_photos") is not None and int(cand.get("photos_count", 0)) < int(flt["min_photos"]):
        return False
    if flt.get("color_family") and str(cand.get("color_family", "")).lower() != str(flt["color_family"]).lower():
        return False
    if flt.get("deck_id") and str(cand.get("deck_id", "")).lower() != str(flt["deck_id"]).lower():
        return False
    return True


def _pick_auto_slide_for_item(
    item: dict[str, Any],
    *,
    eff_mode: str,
    used_refs: set[str],
    cache_dir: Path | str | None,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Select and materialize the best auto-matched candidate slide honoring filters and offline availability."""
    target_scene = str(item.get("target_scene") or "tech_architecture")
    flt = dict(item.get("filters") or {})
    search_mode = flt.get("mode") if flt.get("mode") is not None else eff_mode
    search_scene = flt.get("scene") if flt.get("scene") is not None else target_scene
    is_offline = os.environ.get("OPENPPT_OFFLINE", "").strip() == "1"

    search_tiers: list[tuple[str | None, str | None]] = [(search_mode, search_scene)]
    if search_scene:
        search_tiers.append((search_mode, None))
    if search_mode and flt.get("mode") is None:
        search_tiers.append((None, search_scene))
        if search_scene:
            search_tiers.append((None, None))

    seen_refs: set[str] = set()
    ordered_cands: list[dict[str, Any]] = []
    for t_mode, t_scene in search_tiers:
        batch = search_catalog_slides(
            mode=t_mode,
            scene=t_scene,
            deck_id=flt.get("deck_id"),
            color_family=flt.get("color_family"),
            has_chart=flt.get("has_chart"),
            has_table=flt.get("has_table"),
            min_photos=flt.get("min_photos"),
            query=flt.get("query"),
            limit=50,
            cache_dir=cache_dir,
        )
        # Remove online cache monopoly bias: rank purely by unused ref when online, cached-first only when offline
        batch.sort(
            key=lambda c: (
                0 if (not is_offline or c.get("is_cached")) else 1,
                0 if c["slide_ref"] not in used_refs else 1,
            )
        )
        for c in batch:
            if c["slide_ref"] not in seen_refs:
                seen_refs.add(c["slide_ref"])
                ordered_cands.append(c)

    if not ordered_cands:
        raise ValueError(f"No catalog slide matched auto filters={flt!r} for scene={target_scene!r}")

    ordered_cands.sort(
        key=lambda c: (
            1 if (is_offline and not c.get("is_cached")) else 0,
            0 if c["slide_ref"] not in used_refs else 1,
        )
    )

    for cand in ordered_cands:
        if is_offline and not cand.get("is_cached"):
            continue
        sl_info = resolve_slide_ref(
            cand["slide_ref"],
            fetch_cloud=not is_offline,
            prefer_capsule=True,
            cache_dir=cache_dir,
        )
        pptx_raw = sl_info.get("pptx_path")
        if pptx_raw and Path(pptx_raw).is_file():
            return cand, sl_info

    # Final pass allowing fetch_cloud=True if not strictly offline
    if not is_offline:
        for cand in ordered_cands:
            sl_info = resolve_slide_ref(cand["slide_ref"], fetch_cloud=True, prefer_capsule=True, cache_dir=cache_dir)
            pptx_raw = sl_info.get("pptx_path")
            if pptx_raw and Path(pptx_raw).is_file():
                return cand, sl_info

    raise FileNotFoundError(
        f"No materializable catalog slide matched filters={flt!r} for scene={target_scene!r}"
    )


def compose_from_controllable_recipe(
    recipe_spec: dict[str, Any] | str | Path,
    out_pptx: str | Path,
    *,
    contract_out: str | Path | None = None,
    cache_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Assemble a deck from a 100%-pinned, 100%-auto, or hybrid Pin-or-Auto recipe JSON/dict."""
    if isinstance(recipe_spec, (str, Path)):
        recipe = json.loads(Path(recipe_spec).read_text(encoding="utf-8"))
    else:
        recipe = copy.deepcopy(dict(recipe_spec))

    slides_raw = list(recipe.get("slides") or [])
    if not slides_raw:
        raise ValueError("Recipe must include at least one slide in 'slides'")

    topic = _scrub_mid_dots(str(recipe.get("topic") or "OpenPPT Presentation"))
    raw_mode = str(recipe.get("mode") or "auto").strip().lower()
    style = str(recipe.get("style") or "auto").strip()
    custom_palette_spec = recipe.get("custom_palette")
    harmonize_shell = bool(recipe.get("harmonize_shell", True))
    chapters_raw = recipe.get("chapters")
    chapters = [_scrub_mid_dots(c) for c in chapters_raw if _scrub_mid_dots(c)] if chapters_raw else None
    user_font_profile = recipe.get("font_profile")
    anchor_ref_spec = recipe.get("anchor_ref")

    # Infer mode if "auto"
    if raw_mode in ("flagship_3d", "scientific"):
        eff_mode: StyleMode = raw_mode  # type: ignore[assignment]
    else:
        inferred_m: StyleMode | None = None
        if anchor_ref_spec:
            try:
                ai = resolve_slide_ref(str(anchor_ref_spec), fetch_cloud=False, prefer_capsule=False, cache_dir=cache_dir)
                if ai.get("mode") in ("flagship_3d", "scientific"):
                    inferred_m = ai["mode"]
            except Exception:
                pass
        if inferred_m is None:
            for it in slides_raw:
                sr = str(it.get("slide_ref") or "").strip()
                if sr and sr.lower() != "auto":
                    try:
                        si = resolve_slide_ref(sr, fetch_cloud=False, prefer_capsule=True, cache_dir=cache_dir)
                        if si.get("mode") in ("flagship_3d", "scientific"):
                            inferred_m = si["mode"]
                            break
                    except Exception:
                        pass
        eff_mode = inferred_m or "flagship_3d"

    # Resolve each slide (Pin-or-Auto)
    used_refs: set[str] = set()
    for it in slides_raw:
        sr = str(it.get("slide_ref") or "").strip()
        if sr and sr.lower() != "auto":
            used_refs.add(sr)

    resolved_slides: list[dict[str, Any]] = []
    for idx, item in enumerate(slides_raw, start=1):
        out_slide = int(item.get("out_slide") or idx)
        target_scene = str(item.get("target_scene") or ("cover" if out_slide == 1 else "general_layout"))
        raw_ref = str(item.get("slide_ref") or "").strip()
        is_pinned_flag = bool(item.get("pin", False))
        flt = dict(item.get("filters") or {})

        need_auto = (not raw_ref) or (raw_ref.lower() == "auto")
        if not need_auto and not is_pinned_flag and flt:
            # Re-resolve when unpinned slide carries structural filters it does not satisfy
            cur_hits = search_catalog_slides(deck_id=raw_ref.split("#", 1)[0], limit=100, cache_dir=cache_dir)
            cur_match = next((c for c in cur_hits if c["slide_ref"] == raw_ref), None)
            if cur_match is None or not _candidate_matches_filters(cur_match, flt):
                need_auto = True

        if need_auto:
            picked, sl_info = _pick_auto_slide_for_item(item, eff_mode=eff_mode, used_refs=used_refs, cache_dir=cache_dir)
            chosen_ref = picked["slide_ref"]
            used_refs.add(chosen_ref)
            pin_effective = False
        else:
            chosen_ref = raw_ref
            pin_effective = True
            sl_info = resolve_slide_ref(chosen_ref, fetch_cloud=True, prefer_capsule=True, cache_dir=cache_dir)

        pptx_raw = sl_info.get("pptx_path")
        if not pptx_raw or not Path(pptx_raw).is_file():
            raise FileNotFoundError(f"Could not materialize PPTX for slide_ref={chosen_ref!r}")

        bindings = dict(item.get("component_bindings") or {})
        bindings.setdefault("chart_type", "auto")
        bindings.setdefault("show_trend_arrow", "auto")
        bindings.setdefault("show_pedestal", eff_mode == "flagship_3d")
        bindings.setdefault("pic_components", [])

        resolved_slides.append({
            "out_slide": out_slide,
            "target_scene": target_scene,
            "pin": pin_effective,
            "slide_ref": sl_info["slide_ref"],
            "deck_id": sl_info["deck_id"],
            "deck_name": sl_info["deck_name"],
            "color_family": sl_info["color_family"],
            "pptx_path": str(Path(pptx_raw).resolve()),
            "page": int(sl_info["page"]),
            "orig_p": int(sl_info["orig_p"]),
            "keep_branding": bool(sl_info.get("keep_branding", False)),
            "component_bindings": bindings,
        })

    # Determine anchor deck path
    anchor_pptx_path: Path
    anchor_color_family = ""
    resolved_anchor_ref = str(anchor_ref_spec or resolved_slides[0]["deck_id"])
    anchor_keep_branding = False

    if anchor_ref_spec:
        a_info = resolve_slide_ref(str(anchor_ref_spec), fetch_cloud=True, prefer_capsule=False, cache_dir=cache_dir)
        if a_info.get("pptx_path") and Path(a_info["pptx_path"]).is_file():
            anchor_pptx_path = Path(a_info["pptx_path"]).resolve()
            anchor_color_family = str(a_info.get("color_family") or "")
            resolved_anchor_ref = a_info["deck_id"]
            anchor_keep_branding = bool(a_info.get("keep_branding", False))
        else:
            anchor_pptx_path = Path(resolved_slides[0]["pptx_path"]).resolve()
            anchor_color_family = resolved_slides[0]["color_family"]
            resolved_anchor_ref = resolved_slides[0]["deck_id"]
            anchor_keep_branding = resolved_slides[0]["keep_branding"]
    else:
        # Prefer full deck of slide 1 when cached rather than 1-slide capsule
        s1_deck_info = resolve_slide_ref(resolved_slides[0]["deck_id"], fetch_cloud=False, prefer_capsule=False, cache_dir=cache_dir)
        if s1_deck_info.get("pptx_path") and Path(s1_deck_info["pptx_path"]).is_file():
            anchor_pptx_path = Path(s1_deck_info["pptx_path"]).resolve()
            anchor_color_family = str(s1_deck_info.get("color_family") or resolved_slides[0]["color_family"])
            anchor_keep_branding = bool(s1_deck_info.get("keep_branding", False))
        else:
            anchor_pptx_path = Path(resolved_slides[0]["pptx_path"]).resolve()
            anchor_color_family = resolved_slides[0]["color_family"]
            anchor_keep_branding = resolved_slides[0]["keep_branding"]

    if "keep_branding" in recipe and recipe["keep_branding"] is not None:
        keep_branding = bool(recipe["keep_branding"])
    else:
        keep_branding = bool(anchor_keep_branding and all(s["keep_branding"] for s in resolved_slides))

    sequence: list[dict[str, Any]] = []
    for sl in resolved_slides:
        src_abs = Path(sl["pptx_path"]).resolve()
        is_anc = src_abs == anchor_pptx_path
        sequence.append({
            "src": str(src_abs),
            "slide": int(sl["page"]),
            "orig_p": int(sl["orig_p"]),
            "source_role": "anchor" if is_anc else "donor",
            "target_scene": sl["target_scene"],
            "color_family": sl["color_family"],
            "deck_name": sl["deck_name"],
            "note": f"S{sl['out_slide']:02d} {sl['target_scene']} ({sl['slide_ref']})",
        })

    out_p = Path(out_pptx).resolve()
    out_p.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="openppt_ctrl_") as tmp_dir:
        work_p = Path(tmp_dir) / "assembled_work.pptx"
        all_anchor = all(item["source_role"] == "anchor" for item in sequence)
        if keep_branding and all_anchor:
            comp_stats = _compose_single_deck_keep_branding(anchor_pptx_path, sequence, work_p)
        else:
            comp_stats = compose_pure_ooxml(
                {
                    "mode": eff_mode,
                    "topic": topic,
                    "anchor_pptx": str(anchor_pptx_path),
                    "anchor_color_family": anchor_color_family,
                    "bg_mode": "donor",
                    "strip_timing_audio": True,
                    "sequence": sequence,
                },
                work_p,
            )
            if keep_branding:
                _restore_anchor_branding_if_needed(anchor_pptx_path, work_p, sequence)

        harm_stats: dict[str, Any] | None = None
        if harmonize_shell:
            h_spec = auto_build_harmonize_spec(work_p, sequence, chapters=chapters, mode=eff_mode)
            harm_stats = harmonize_assembled_shell(work_p, work_p, h_spec)

        hue_stats: dict[str, Any] | None = None
        recol_stats: dict[str, Any] | None = None
        custom_palette_out: dict[str, Any] | None = None
        if custom_palette_spec:
            custom_pal = _resolve_custom_palette_obj(custom_palette_spec, mode=eff_mode)
            recol_stats = _apply_custom_palette_to_pptx(work_p, work_p, custom_pal, anchor_fam=anchor_color_family)
            resolved_style = custom_pal.name
            custom_palette_out = _palette_to_dict(custom_pal)
        else:
            if style != "auto":
                resolved_style = style
            elif recipe.get("resolved_style"):
                resolved_style = str(recipe["resolved_style"])
            elif anchor_color_family:
                resolved_style = anchor_color_family
            else:
                resolved_style = (
                    infer_flagship_style(topic, style_hint="auto")
                    if eff_mode == "flagship_3d"
                    else infer_scientific_style(topic, style_hint="auto")
                )

            color_policy = str(recipe.get("color_policy") or "auto").strip().lower()
            preserve_native = (
                color_policy == "preserve_native"
                or (color_policy == "auto" and bool(recipe.get("preserve_native_palette")) and style == "auto")
            )
            # A different preset already recolors the whole deck. Otherwise align
            # donors even when their nominal family matches the anchor's family.
            changing_preset = (
                not preserve_native
                and resolved_style in ALL_RECOLOR_PRESETS
                and resolved_style != anchor_color_family
                and (style != "auto" or (eff_mode == "scientific" and not keep_branding))
            )
            if not changing_preset and any(item["source_role"] == "donor" for item in sequence):
                hue_stats = align_donor_slides_to_anchor_hue(work_p, work_p, sequence)

            from_band = resolve_recolor_from_band(
                resolved_style,
                anchor_color_family if (style != "auto" or eff_mode == "scientific") else None,
                (hue_stats or {}).get("anchor_hue"),
            )
            if (
                not preserve_native
                and style != "auto"
                and from_band is None
                and resolved_style in ALL_RECOLOR_PRESETS
                and anchor_color_family != resolved_style
            ):
                from_band = _infer_deck_source_band(work_p, anchor_color_family)
            if (
                not preserve_native
                and resolved_style in ALL_RECOLOR_PRESETS
                and from_band is not None
                and (eff_mode != "scientific" or anchor_color_family != resolved_style)
                and (style != "auto" or not keep_branding)
            ):
                tmp_recol = Path(tmp_dir) / "recolored.pptx"
                recol_stats = recolor_pptx_full_stack(work_p, tmp_recol, to_style=resolved_style, from_band=from_band)
                tmp_recol.replace(work_p)
                if style != "auto" and resolved_style in PALETTES:
                    z_r = _read_zip_map(work_p)
                    _set_theme_clr_scheme(z_r, PALETTES[resolved_style])
                    with zipfile.ZipFile(str(work_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
                        for k in sorted(z_r):
                            zout.writestr(k, z_r[k])
            elif hue_stats is None and any(item["source_role"] == "donor" for item in sequence):
                hue_stats = align_donor_slides_to_anchor_hue(work_p, work_p, sequence)

        default_fp = _default_font_profile(eff_mode, resolved_style)
        eff_font_profile = _merge_font_profiles(default_fp, user_font_profile if isinstance(user_font_profile, dict) else None)
        font_override_stats: dict[str, Any] | None = None
        if _is_font_profile_customized(user_font_profile if isinstance(user_font_profile, dict) else None, default_fp) or recipe.get("override_fonts"):
            font_override_stats = _apply_font_profile_override(work_p, eff_font_profile)

        shutil.copy2(str(work_p), str(out_p))

    slide_scenes_list = [
        {
            "slide": idx,
            "target_scene": sl["target_scene"],
            "deck_name": sl["deck_name"],
            "orig_p": sl["orig_p"],
            "slide_ref": sl["slide_ref"],
            "pin": sl["pin"],
        }
        for idx, sl in enumerate(resolved_slides, start=1)
    ]
    recipe_bindings = {
        str(idx): {
            "slide": idx,
            "slide_ref": sl["slide_ref"],
            "pin": sl["pin"],
            "target_scene": sl["target_scene"],
            "component_bindings": sl["component_bindings"],
        }
        for idx, sl in enumerate(resolved_slides, start=1)
    }

    contract = extract_slot_contract(out_p, slide_scenes=slide_scenes_list)
    for idx, sl_c in enumerate(contract.get("slides") or [], start=1):
        if str(idx) in recipe_bindings:
            sl_c["component_bindings"] = recipe_bindings[str(idx)]["component_bindings"]
            sl_c["slide_ref"] = recipe_bindings[str(idx)]["slide_ref"]

    contract["topic"] = topic
    contract["mode"] = eff_mode
    contract["font_profile"] = eff_font_profile
    contract["resolved_style"] = resolved_style
    contract["custom_palette"] = custom_palette_out
    contract["anchor_ref"] = resolved_anchor_ref
    contract["keep_branding"] = keep_branding
    contract["slide_scenes"] = slide_scenes_list
    contract["recipe_bindings"] = recipe_bindings
    if keep_branding:
        contract["detected_donor_brands"] = []

    eff_anchor_hue = None if recol_stats is not None else (hue_stats or {}).get("anchor_hue")
    contract["visual_prompts"] = compile_visual_constraints(
        contract,
        topic=topic,
        mode=eff_mode,
        style=resolved_style,
        anchor_hue=eff_anchor_hue,
    )

    contract_written: str | None = None
    if contract_out is not None:
        cp = Path(contract_out).resolve()
        cp.parent.mkdir(parents=True, exist_ok=True)
        cp.write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")
        contract_written = str(cp)

    charts_total = sum(len(sl.get("charts", [])) for sl in contract["slides"])
    tables_total = sum(len(sl.get("tables", [])) for sl in contract["slides"])
    photos_total = sum(
        1
        for sl in contract["slides"]
        for pic in sl.get("replaceable_pics", [])
        if pic.get("role") == "content_photo"
    )

    return {
        "out_pptx": str(out_p),
        "contract_out": contract_written,
        "topic": topic,
        "mode": eff_mode,
        "resolved_style": resolved_style,
        "custom_palette": custom_palette_out,
        "font_profile": eff_font_profile,
        "anchor_ref": resolved_anchor_ref,
        "keep_branding": keep_branding,
        "slide_count": contract["slide_count"],
        "pinned_slides": [idx for idx, sl in enumerate(resolved_slides, start=1) if sl["pin"]],
        "auto_slides": [idx for idx, sl in enumerate(resolved_slides, start=1) if not sl["pin"]],
        "slide_refs": [sl["slide_ref"] for sl in resolved_slides],
        "charts_total": charts_total,
        "tables_total": tables_total,
        "content_photos_total": photos_total,
        "contract": contract,
        "compose": comp_stats,
        "harmonize": harm_stats,
        "hue_align": hue_stats,
        "recolor": recol_stats,
        "font_override": font_override_stats,
    }


def swap_deck_slide(
    assembled_pptx: str | Path,
    slide_number: int,
    new_slide_ref: str,
    *,
    out_pptx: str | Path | None = None,
    contract_out: str | Path | None = None,
    mode: str = "auto",
    style: str = "auto",
    chapters: list[str] | None = None,
    cache_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Hot-swap slide `slide_number` (1-based) in an existing deck with `new_slide_ref` without touching neighbors."""
    src_p = Path(assembled_pptx).resolve()
    if not src_p.is_file():
        raise FileNotFoundError(f"Assembled PPTX not found: {src_p}")
    dest_p = Path(out_pptx).resolve() if out_pptx is not None else src_p
    dest_p.parent.mkdir(parents=True, exist_ok=True)

    src_zmap = _read_zip_map(src_p)
    src_slides = _ordered_slide_paths(src_zmap)
    total_slides = len(src_slides)
    if slide_number < 1 or slide_number > total_slides:
        raise IndexError(f"slide_number {slide_number} out of range 1..{total_slides}")

    existing_contract: dict[str, Any] | None = None
    if contract_out is not None and Path(contract_out).is_file():
        try:
            existing_contract = json.loads(Path(contract_out).read_text(encoding="utf-8"))
        except Exception:
            existing_contract = None

    src_theme = extract_deck_theme_colors(src_zmap)
    if mode in ("flagship_3d", "scientific"):
        eff_mode: StyleMode = mode  # type: ignore[assignment]
    elif existing_contract and existing_contract.get("mode") in ("flagship_3d", "scientific"):
        eff_mode = existing_contract["mode"]
    else:
        eff_mode = "flagship_3d" if src_theme.get("is_dark_stage") else "scientific"

    if style != "auto":
        eff_style = style
    elif existing_contract and existing_contract.get("resolved_style"):
        eff_style = str(existing_contract["resolved_style"])
    else:
        eff_style = "neon_blue" if eff_mode == "flagship_3d" else "nsfc_navy"

    donor_info = resolve_slide_ref(new_slide_ref, fetch_cloud=True, prefer_capsule=True, cache_dir=cache_dir)
    donor_path_raw = donor_info.get("pptx_path")
    if not donor_path_raw or not Path(donor_path_raw).is_file():
        raise FileNotFoundError(f"Could not resolve PPTX for new_slide_ref={new_slide_ref!r}")
    donor_p = Path(donor_path_raw).resolve()

    donor_scene = str((donor_info.get("slide_meta") or {}).get("scene") or (
        "cover" if slide_number == 1 else ("closing" if slide_number == total_slides and total_slides >= 3 else "tech_architecture")
    ))

    sequence: list[dict[str, Any]] = []
    for idx in range(1, total_slides + 1):
        if idx == slide_number:
            sequence.append({
                "src": str(donor_p),
                "slide": int(donor_info["page"]),
                "orig_p": int(donor_info["orig_p"]),
                "source_role": "donor",
                "target_scene": donor_scene,
                "color_family": donor_info.get("color_family"),
                "deck_name": donor_info.get("deck_name"),
                "note": f"Swap S{idx:02d} -> {donor_info['slide_ref']}",
            })
        else:
            sc_guess = "cover" if idx == 1 else ("closing" if idx == total_slides and total_slides >= 3 else "content")
            if existing_contract:
                for sc_it in existing_contract.get("slide_scenes") or []:
                    if int(sc_it.get("slide", 0)) == idx and sc_it.get("target_scene"):
                        sc_guess = str(sc_it["target_scene"])
                        break
            sequence.append({
                "src": str(src_p),
                "slide": idx,
                "orig_p": idx,
                "source_role": "anchor",
                "target_scene": sc_guess,
                "note": f"Keep S{idx:02d}",
            })

    with tempfile.TemporaryDirectory(prefix="openppt_swap_") as tmp_dir:
        work_p = Path(tmp_dir) / "swapped.pptx"
        comp_stats = compose_pure_ooxml(
            {
                "mode": eff_mode,
                "anchor_pptx": str(src_p),
                "bg_mode": "donor",
                "strip_timing_audio": True,
                "sequence": sequence,
            },
            work_p,
        )

        harmonized = False
        h_spec = auto_build_harmonize_spec(work_p, sequence, chapters=chapters, mode=eff_mode)
        swap_cfg = (h_spec.get("slides") or {}).get(slide_number)
        if swap_cfg:
            single_h_spec = {
                **h_spec,
                "harmonize_layouts": False,
                "slides": {slide_number: swap_cfg},
            }
            harmonize_assembled_shell(work_p, work_p, single_h_spec)
            harmonized = True

        recolored = False
        custom_pal_dict = existing_contract.get("custom_palette") if existing_contract else None
        if custom_pal_dict and isinstance(custom_pal_dict, dict):
            c_pal = _resolve_custom_palette_obj(custom_pal_dict, mode=eff_mode)
            _apply_custom_palette_to_pptx(
                work_p,
                work_p,
                c_pal,
                anchor_fam=str(donor_info.get("color_family") or ""),
                only_slides={slide_number},
            )
            recolored = True
        elif eff_style in ALL_RECOLOR_PRESETS:
            donor_fam = str(donor_info.get("color_family") or "")
            if donor_fam != eff_style or style != "auto":
                from_band = infer_source_band(donor_fam) if donor_fam else _infer_deck_source_band(donor_p)
                tmp_rec = Path(tmp_dir) / "swap_recol.pptx"
                recolor_pptx_full_stack(
                    work_p,
                    tmp_rec,
                    to_style=eff_style,
                    from_band=from_band,
                    only_slides={slide_number},
                )
                tmp_rec.replace(work_p)
                recolored = True
        if not recolored:
            align_donor_slides_to_anchor_hue(work_p, work_p, sequence)
            recolored = True

        if existing_contract and isinstance(existing_contract.get("font_profile"), dict):
            default_fp = _default_font_profile(eff_mode, eff_style)
            if _is_font_profile_customized(existing_contract["font_profile"], default_fp):
                _apply_font_profile_override(work_p, existing_contract["font_profile"])

        shutil.copy2(str(work_p), str(dest_p))

    contract_written: str | None = None
    if contract_out is not None:
        slide_scenes_list = list((existing_contract or {}).get("slide_scenes") or [])
        by_s = {int(x["slide"]): dict(x) for x in slide_scenes_list if isinstance(x, dict) and "slide" in x}
        by_s[slide_number] = {
            "slide": slide_number,
            "target_scene": donor_scene,
            "deck_name": donor_info.get("deck_name", ""),
            "orig_p": int(donor_info["orig_p"]),
            "slide_ref": donor_info["slide_ref"],
        }
        updated_scenes = [
            by_s.get(i, {"slide": i, "target_scene": "content", "orig_p": i})
            for i in range(1, total_slides + 1)
        ]
        updated_contract = extract_slot_contract(dest_p, slide_scenes=updated_scenes)
        if existing_contract:
            for k in ("topic", "mode", "font_profile", "resolved_style", "custom_palette", "anchor_ref", "keep_branding"):
                if k in existing_contract:
                    updated_contract[k] = existing_contract[k]
            bindings = dict(existing_contract.get("recipe_bindings") or {})
            bindings[str(slide_number)] = {
                "slide": slide_number,
                "slide_ref": donor_info["slide_ref"],
                "pin": True,
                "target_scene": donor_scene,
                "component_bindings": {
                    "chart_type": "auto",
                    "show_trend_arrow": "auto",
                    "show_pedestal": (eff_mode == "flagship_3d"),
                    "pic_components": [],
                },
            }
            updated_contract["recipe_bindings"] = bindings
        updated_contract["slide_scenes"] = updated_scenes
        updated_contract["visual_prompts"] = compile_visual_constraints(
            updated_contract,
            topic=str(updated_contract.get("topic") or ""),
            mode=eff_mode,
            style=eff_style,
        )
        cp = Path(contract_out).resolve()
        cp.parent.mkdir(parents=True, exist_ok=True)
        cp.write_text(json.dumps(updated_contract, ensure_ascii=False, indent=2), encoding="utf-8")
        contract_written = str(cp)

    return {
        "out_pptx": str(dest_p),
        "swapped_slide": slide_number,
        "new_slide_ref": donor_info["slide_ref"],
        "slide_count": total_slides,
        "mode": eff_mode,
        "resolved_style": eff_style,
        "harmonized": harmonized,
        "recolored": recolored,
        "contract_out": contract_written,
        "compose": comp_stats,
    }

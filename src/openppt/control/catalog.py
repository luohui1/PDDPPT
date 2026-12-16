"""Multi-vault template catalog, BYOT registration, upload security gate, and zero-COM SVG previews."""
from __future__ import annotations

from dataclasses import asdict
import hashlib
import io
import json
import os
from pathlib import Path, PurePosixPath
import posixpath
import re
import stat
from typing import Any
import xml.sax.saxutils as saxutils
import zipfile

from lxml import etree as ET

from ..assembler.full_stack_recolor import ALL_RECOLOR_PRESETS
from ..errors import PackageError
from ..ooxml.color_world import (
    _extract_shape_fill_info,
    _extract_theme_colors,
    _iter_tree_world,
    _resolve_color_el,
)
from ..ooxml.package import A_NS, C_NS, CT_NS, EMU, NS, P_NS, R_NS, REL_NS
from ..palettes import PALETTES, clamp_hex, hex_to_oklch, relative_luminance
from ..privacy.sanitizer import (
    _scrub_slide_pii_text,
    _layer1_docprops_rebirth,
    _layer3_tracking_purge,
    _layer7_reachability_gc,
    _scrub_xlsx_blob,
    sanitize_pptx_zmap,
)
from ..rewriter.slot_contract import (
    _extract_txbody_info,
    _slide_paths_and_size,
    cjk_units,
    extract_slot_contract,
)
from ..scene_bank.cool_bank import (
    SCENE_ALIASES,
    SCENE_LABELS_ZH,
    STYLE_LABELS_ZH,
    _resolve_ms_root,
    _slide_matches_scene,
    load_cool_bank,
)
from ..scene_bank.scientific_bank import (
    _classify_color_family,
    _resolve_hf_root,
    _sci_slide_affinity,
    build_or_load_scientific_bank,
)
from ..vault.connectors import HFScientificVault, MSCoolVault
from ..vault.credentials import get_cache_root
from ..vault.fonts import _get_os_user_fonts_dir, _scan_os_installed_fonts

_MAX_UPLOAD_UNCOMPRESSED_BYTES = 250_000_000
_MAX_ZIP_RATIO = 1000
_EMU_PER_PT = 12700.0
_MID_DOT_A = chr(0x00B7)
_MID_DOT_B = chr(0x30FB)

_SCI_STYLE_LABELS_ZH: dict[str, str] = {
    "nsfc_navy": "国自然深蓝学术",
    "crimson_award": "成果奖朱红学术",
    "teal_lab": "生科临床青绿",
    "academic_purple": "前沿交叉研紫",
    "warm_academic": "暖陶琥珀学术",
    "slate_minimal": "石墨灰极简期刊",
    "academic_emerald": "学术翠绿",
    "talent_crimson": "人才申报朱红",
    "nature_slate": "自然刊灰蓝",
    "biomed_teal": "生物医学青蓝",
    "quantum_indigo": "量子靛紫",
    "cobalt_executive": "钴蓝商务浅色",
}

_CURATED_24_FONTS: tuple[dict[str, Any], ...] = (
    {"file": "YouSheBiaoTiHei.ttf", "pptx_whitelist_name": "优设标题黑", "ttf_family": "YouSheBiaoTiHei", "ttf_style": "Regular", "size_mb": 1.35, "role": "display", "roles": ["display", "heading"], "script": "cjk", "license": "Free Commercial"},
    {"file": "SlideTownsoul-Regular.ttf", "pptx_whitelist_name": "演示镇魂行楷", "ttf_family": "SlideTownsoul", "ttf_style": "Regular", "size_mb": 26.42, "role": "brush", "roles": ["brush", "display"], "script": "cjk", "license": "Free Commercial"},
    {"file": "SlideXiaXingKai-Regular.ttf", "pptx_whitelist_name": "演示夏行楷", "ttf_family": "Slidexiaxing", "ttf_style": "Regular", "size_mb": 9.61, "role": "brush", "roles": ["brush", "display"], "script": "cjk", "license": "Free Commercial"},
    {"file": "CKTKingKong.ttf", "pptx_whitelist_name": "创客贴金刚体", "ttf_family": "CKTKingKong", "ttf_style": "Bold", "size_mb": 3.30, "role": "display", "roles": ["display"], "script": "cjk", "license": "Free Commercial"},
    {"file": "HarmonyOS_SansSC_Regular.ttf", "pptx_whitelist_name": "HarmonyOS Sans SC", "ttf_family": "HarmonyOS Sans SC", "ttf_style": "Regular", "size_mb": 8.09, "role": "body", "roles": ["body"], "script": "cjk", "license": "Huawei HarmonyOS Sans License"},
    {"file": "HarmonyOS_SansSC_Medium.ttf", "pptx_whitelist_name": "HarmonyOS Sans SC Medium", "ttf_family": "HarmonyOS Sans SC", "ttf_style": "Medium", "size_mb": 8.06, "role": "heading", "roles": ["heading", "body"], "script": "cjk", "license": "Huawei HarmonyOS Sans License"},
    {"file": "HarmonyOS_SansSC_Bold.ttf", "pptx_whitelist_name": "HarmonyOS Sans SC Bold", "ttf_family": "HarmonyOS Sans SC", "ttf_style": "Bold", "size_mb": 7.99, "role": "heading", "roles": ["heading", "display"], "script": "cjk", "license": "Huawei HarmonyOS Sans License"},
    {"file": "HarmonyOS_SansSC_Black.ttf", "pptx_whitelist_name": "HarmonyOS Sans SC Black", "ttf_family": "HarmonyOS Sans SC", "ttf_style": "Black", "size_mb": 7.96, "role": "display", "roles": ["display", "heading"], "script": "cjk", "license": "Huawei HarmonyOS Sans License"},
    {"file": "OPPOSans-R.ttf", "pptx_whitelist_name": "OPPOSans R", "ttf_family": "OPPOSans", "ttf_style": "Regular", "size_mb": 9.68, "role": "body", "roles": ["body"], "script": "cjk", "license": "OPPO Sans Free Commercial"},
    {"file": "OPPOSans-M.ttf", "pptx_whitelist_name": "OPPOSans M", "ttf_family": "OPPOSans", "ttf_style": "Medium", "size_mb": 9.61, "role": "heading", "roles": ["heading", "body"], "script": "cjk", "license": "OPPO Sans Free Commercial"},
    {"file": "OPPOSans-B.ttf", "pptx_whitelist_name": "OPPOSans B", "ttf_family": "OPPOSans", "ttf_style": "Bold", "size_mb": 9.44, "role": "heading", "roles": ["heading"], "script": "cjk", "license": "OPPO Sans Free Commercial"},
    {"file": "OPPOSans-H.ttf", "pptx_whitelist_name": "OPPOSans H", "ttf_family": "OPPOSans", "ttf_style": "Heavy", "size_mb": 2.12, "role": "display", "roles": ["display", "heading"], "script": "cjk", "license": "OPPO Sans Free Commercial"},
    {"file": "Alibaba-PuHuiTi-R.ttf", "pptx_whitelist_name": "Alibaba PuHuiTi R", "ttf_family": "Alibaba PuHuiTi", "ttf_style": "Regular", "size_mb": 7.36, "role": "body", "roles": ["body"], "script": "cjk", "license": "Alibaba PuHuiTi Free Commercial"},
    {"file": "Alibaba-PuHuiTi-M.ttf", "pptx_whitelist_name": "Alibaba PuHuiTi M", "ttf_family": "Alibaba PuHuiTi", "ttf_style": "Medium", "size_mb": 7.20, "role": "heading", "roles": ["heading", "body"], "script": "cjk", "license": "Alibaba PuHuiTi Free Commercial"},
    {"file": "Alibaba-PuHuiTi-B.ttf", "pptx_whitelist_name": "阿里巴巴普惠体 B", "ttf_family": "Alibaba PuHuiTi", "ttf_style": "Bold", "size_mb": 7.06, "role": "heading", "roles": ["heading"], "script": "cjk", "license": "Alibaba PuHuiTi Free Commercial"},
    {"file": "NotoSerifSC-Regular.ttf", "pptx_whitelist_name": "Noto Serif SC", "ttf_family": "Noto Serif SC", "ttf_style": "Regular", "size_mb": 14.17, "role": "heading", "roles": ["heading", "body"], "script": "cjk", "license": "SIL Open Font License 1.1"},
    {"file": "NotoSerifSC-Bold.ttf", "pptx_whitelist_name": "Noto Serif SC Bold", "ttf_family": "Noto Serif SC", "ttf_style": "Bold", "size_mb": 14.17, "role": "display", "roles": ["display", "heading"], "script": "cjk", "license": "SIL Open Font License 1.1"},
    {"file": "SourceHanSerifSC-Heavy.ttf", "pptx_whitelist_name": "Source Han Serif SC Heavy", "ttf_family": "Source Han Serif SC", "ttf_style": "Heavy", "size_mb": 2.41, "role": "display", "roles": ["display"], "script": "cjk", "license": "SIL Open Font License 1.1"},
    {"file": "BebasNeue-Regular.ttf", "pptx_whitelist_name": "Bebas Neue", "ttf_family": "Bebas Neue", "ttf_style": "Regular", "size_mb": 0.06, "role": "display", "roles": ["display"], "script": "latin", "license": "SIL Open Font License 1.1"},
    {"file": "Roboto-Regular.ttf", "pptx_whitelist_name": "Roboto", "ttf_family": "Roboto", "ttf_style": "Regular", "size_mb": 0.49, "role": "body", "roles": ["body"], "script": "latin", "license": "Apache License 2.0"},
    {"file": "Roboto-Bold.ttf", "pptx_whitelist_name": "Roboto Bold", "ttf_family": "Roboto", "ttf_style": "Bold", "size_mb": 0.49, "role": "heading", "roles": ["heading"], "script": "latin", "license": "Apache License 2.0"},
    {"file": "SmileySans-Oblique.ttf", "pptx_whitelist_name": "得意黑", "ttf_family": "Smiley Sans", "ttf_style": "Oblique", "size_mb": 2.51, "role": "display", "roles": ["display", "heading"], "script": "cjk", "license": "SIL Open Font License 1.1"},
    {"file": "Carlito-Regular.ttf", "pptx_whitelist_name": "Carlito (Linux metric alias)", "ttf_family": "Carlito", "ttf_style": "Regular", "size_mb": 0.60, "role": "body", "roles": ["body"], "script": "latin", "license": "SIL Open Font License 1.1"},
    {"file": "Caladea-Regular.ttf", "pptx_whitelist_name": "Caladea (Linux Georgia metric alias)", "ttf_family": "Caladea", "ttf_style": "Regular", "size_mb": 0.08, "role": "body", "roles": ["body"], "script": "latin", "license": "Apache License 2.0"},
)


def _scrub_mid_dots(text: str | None) -> str:
    return str(text or "").replace(_MID_DOT_A, " ").replace(_MID_DOT_B, " ").strip()


def _resolve_cache_base(cache_dir: Path | str | None) -> Path:
    if cache_dir is None:
        return get_cache_root()
    return Path(cache_dir)


def _resolve_custom_root(cache_dir: Path | str | None) -> Path:
    if cache_dir is None:
        return get_cache_root() / "custom_vault"
    p = Path(cache_dir)
    if p.name == "custom_vault" or (p / "index.json").is_file():
        return p
    return p / "custom_vault"


def _load_custom_index(cache_dir: Path | str | None = None) -> dict[str, Any]:
    root = _resolve_custom_root(cache_dir)
    idx_p = root / "index.json"
    if idx_p.is_file():
        try:
            data = json.loads(idx_p.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
        except Exception:
            pass
    return {"version": "custom_vault_v1", "decks": []}


def _save_custom_index(index_data: dict[str, Any], cache_dir: Path | str | None = None) -> Path:
    root = _resolve_custom_root(cache_dir)
    root.mkdir(parents=True, exist_ok=True)
    idx_p = root / "index.json"
    idx_p.write_text(json.dumps(index_data, ensure_ascii=False, indent=2), encoding="utf-8")
    return idx_p


def _load_ms_cool_cached(cache_dir: Path | str | None = None) -> tuple[dict[str, Any] | None, dict[str, Any] | None, Path]:
    base = Path(cache_dir) if cache_dir is not None else None
    ms_root = _resolve_ms_root(base)
    bank_p = ms_root / "catalog" / "cool_slide_bank_v11.json"
    man_p = ms_root / "manifest_v12.json"

    bank: dict[str, Any] | None = None
    if bank_p.is_file():
        bank = json.loads(bank_p.read_text(encoding="utf-8"))
    elif cache_dir is None and os.environ.get("OPENPPT_OFFLINE", "").strip() != "1":
        try:
            bank = load_cool_bank(None)
        except Exception:
            bank = None

    manifest: dict[str, Any] | None = None
    if man_p.is_file():
        try:
            manifest = json.loads(man_p.read_text(encoding="utf-8"))
        except Exception:
            manifest = None
    elif cache_dir is None and bank is not None and os.environ.get("OPENPPT_OFFLINE", "").strip() != "1":
        try:
            manifest = load_cool_manifest_safe(ms_root)
        except Exception:
            manifest = None

    return bank, manifest, ms_root


def load_cool_manifest_safe(ms_root: Path) -> dict[str, Any] | None:
    man_p = ms_root / "manifest_v12.json"
    if man_p.is_file():
        return json.loads(man_p.read_text(encoding="utf-8"))
    if os.environ.get("OPENPPT_OFFLINE", "").strip() == "1":
        return None
    try:
        return MSCoolVault(cache_dir=ms_root).fetch_manifest_v12()
    except Exception:
        return None


def _load_sci_cached(cache_dir: Path | str | None = None) -> tuple[dict[str, Any], dict[str, str], Path]:
    base = Path(cache_dir) if cache_dir is not None else None
    hf_root = _resolve_hf_root(base)
    bank = build_or_load_scientific_bank(base, force_rebuild=False, sync_core=False)
    code_by_rel: dict[str, str] = {}
    man_p = hf_root / "manifest_scientific_v24.json"
    if man_p.is_file():
        try:
            man = json.loads(man_p.read_text(encoding="utf-8"))
            # The local bank only has page metadata for scanned documents.
            # Keep remote-only entries discoverable without scanning or downloading them.
            decks = list(bank.get("decks") or [])
            known = {d.get("rel") for d in decks}
            for item in man.get("templates") or []:
                rel = str(item.get("path") or "")
                if not rel or not item.get("code"):
                    continue
                code_by_rel[rel] = str(item["code"])
                parts = PurePosixPath(rel).parts
                if (rel in known or not rel.startswith("templates/") or ".." in parts
                        or ":" in rel or "\\" in rel or not rel.lower().endswith(".pptx")):
                    continue
                size = item.get("size_pt") or []
                if len(size) != 2 or not size[1] or abs(size[0] / size[1] - 16 / 9) > 0.08:
                    continue
                name = str(item.get("name") or Path(rel).stem)
                decks.append({
                    "rel": rel, "path": str(hf_root / rel), "name": name,
                    "n_slides": int(item.get("slides") or 0), "size_pt": size,
                    "color_family": _classify_color_family(name, None), "slides": [],
                })
                known.add(rel)
            bank = {**bank, "decks": decks, "total_decks": len(decks)}
        except Exception:
            pass
    return bank, code_by_rel, hf_root


def _sci_canonical_id(deck: dict[str, Any], code_by_rel: dict[str, str]) -> str:
    rel = str(deck.get("rel") or "")
    if rel in code_by_rel:
        return f"hf_sci:{code_by_rel[rel]}"
    stem = Path(rel or str(deck.get("name") or "sci")).stem
    clean = re.sub(r"[^\w\-\u4e00-\u9fff]+", "_", stem).strip("_")
    if not clean:
        clean = hashlib.sha1(rel.encode("utf-8")).hexdigest()[:8]
    return f"hf_sci:{clean}"


def _aspect_label(size_pt: list[float] | tuple[float, float] | None) -> str:
    if not size_pt or len(size_pt) < 2:
        return "16:9"
    sw, sh = float(size_pt[0]), float(size_pt[1])
    if sh <= 0:
        return "16:9"
    ratio = sw / sh
    if abs(ratio - (16.0 / 9.0)) <= 0.08:
        return "16:9"
    if abs(ratio - (4.0 / 3.0)) <= 0.08:
        return "4:3"
    if abs(ratio - 1.6) <= 0.06:
        return "16:10"
    return f"{ratio:.2f}:1"


def _slide_counts(slide: dict[str, Any]) -> tuple[int, int, int, int]:
    raw_c = slide.get("charts", 0)
    charts_count = len(raw_c) if isinstance(raw_c, list) else int(raw_c or 0)
    raw_t = slide.get("tables", 0)
    tables_count = len(raw_t) if isinstance(raw_t, list) else int(raw_t or 0)
    if slide.get("photos_count") is not None:
        photos_count = int(slide["photos_count"])
    elif slide.get("pics") is not None:
        photos_count = int(slide["pics"])
    else:
        photos_count = int(slide.get("pic") or 0)
    text_slots = int(slide.get("text_slots_est") if slide.get("text_slots_est") is not None else (slide.get("n_t") or 0))
    return charts_count, tables_count, photos_count, text_slots


def _format_slide_summary(scene: str, hdr: str, text_slots: int, charts_c: int, tables_c: int, photos_c: int) -> str:
    clean_hdr = _scrub_mid_dots(hdr)
    parts = [f"[{scene}]"]
    if clean_hdr:
        parts.append(clean_hdr[:42])
    parts.append(f"text={text_slots} charts={charts_c} tables={tables_c} photos={photos_c}")
    return _scrub_mid_dots(" | ".join(parts))


def _collect_all_catalog_entries(
    *,
    include_custom: bool = True,
    cache_dir: Path | str | None = None,
) -> list[dict[str, Any]]:
    entries: list[dict[str, Any]] = []

    if include_custom:
        custom_root = _resolve_custom_root(cache_dir)
        c_idx = _load_custom_index(cache_dir)
        for d in c_idx.get("decks") or []:
            slug = str(d.get("slug") or d.get("deck_id", "").removeprefix("custom:")).strip()
            if not slug:
                continue
            src_p = Path(str(d.get("source_path") or (custom_root / "templates" / f"{slug}.pptx")))
            slides = list(d.get("slides") or [])
            scenes = []
            for s in slides:
                sc = str(s.get("scene") or "general_layout")
                if sc not in scenes:
                    scenes.append(sc)
            entries.append({
                "deck_id": f"custom:{slug}",
                "source": "custom",
                "name": _scrub_mid_dots(d.get("name") or slug),
                "mode": str(d.get("mode") or "scientific"),
                "color_family": str(d.get("color_family") or "nsfc_navy"),
                "slide_count": int(d.get("slide_count") or len(slides)),
                "aspect_ratio": str(d.get("aspect_ratio") or _aspect_label(d.get("size_pt"))),
                "size_pt": list(d.get("size_pt") or [960.0, 540.0]),
                "is_cached": src_p.is_file(),
                "scenes_available": scenes,
                "source_path": str(src_p) if src_p.is_file() else None,
                "keep_branding": bool(d.get("keep_branding", True)),
                "theme_colors": d.get("theme_colors"),
                "_score": 100.0,
                "_raw": d,
                "_slides": slides,
                "_aliases": [f"custom:{slug}", slug, str(d.get("name") or "")],
            })

    ms_bank, ms_man, ms_root = _load_ms_cool_cached(cache_dir)
    if ms_bank:
        man_by_rel = {str(d.get("orig_rel")): d for d in (ms_man or {}).get("decks") or [] if d.get("orig_rel")}
        man_by_id = {str(d.get("id")): d for d in (ms_man or {}).get("decks") or [] if d.get("id")}
        for d in ms_bank.get("decks") or []:
            rel = str(d.get("rel") or "")
            raw_id = str(d.get("id") or "")
            m_info = man_by_rel.get(rel) or man_by_id.get(raw_id) or {}
            code = str(m_info.get("deck_code") or d.get("deck_code") or raw_id or d.get("name") or "")
            deck_id = f"ms_cool:{code}"
            vault_path = m_info.get("vault_path")
            local_p = (ms_root / vault_path) if vault_path else None
            is_cached = bool(local_p and local_p.is_file() and local_p.stat().st_size > 0)
            slides = list(d.get("slides") or [])
            scenes = []
            for s in slides:
                sc = str(s.get("scene") or "general_layout")
                if sc not in scenes:
                    scenes.append(sc)
            entries.append({
                "deck_id": deck_id,
                "source": "ms_cool",
                "name": _scrub_mid_dots(d.get("name") or code),
                "mode": "flagship_3d",
                "color_family": str(d.get("color_family") or "neon_blue"),
                "slide_count": int(d.get("n_slides") or len(slides)),
                "aspect_ratio": _aspect_label(d.get("size_pt")),
                "size_pt": list(d.get("size_pt") or [960.0, 540.0]),
                "is_cached": is_cached,
                "scenes_available": scenes,
                "source_path": str(local_p) if is_cached and local_p else None,
                "_score": float(d.get("deck_cool_score") or 50.0),
                "_raw": d,
                "_manifest_deck": m_info,
                "_slides": slides,
                "_aliases": [deck_id, code, f"ms_cool:{raw_id}", raw_id, rel, f"ms_cool:{rel}", str(d.get("name") or ""), f"ms_cool:{d.get('name', '')}"],
            })

    sci_bank, code_by_rel, _ = _load_sci_cached(cache_dir)
    for d in sci_bank.get("decks") or []:
        rel = str(d.get("rel") or "")
        deck_id = _sci_canonical_id(d, code_by_rel)
        code = deck_id.split(":", 1)[1]
        p_raw = str(d.get("path") or "")
        local_p = Path(p_raw) if p_raw else None
        is_cached = bool(local_p and local_p.is_file() and local_p.stat().st_size > 0)
        slides = list(d.get("slides") or [])
        scenes = []
        for s in slides:
            sc = str(s.get("scene") or "general_layout")
            if sc not in scenes:
                scenes.append(sc)
        entries.append({
            "deck_id": deck_id,
            "source": "hf_sci",
            "name": _scrub_mid_dots(d.get("name") or code),
            "mode": "scientific",
            "color_family": str(d.get("color_family") or "nsfc_navy"),
            "slide_count": int(d.get("n_slides") or len(slides)),
            "aspect_ratio": _aspect_label(d.get("size_pt")),
            "size_pt": list(d.get("size_pt") or [960.0, 540.0]),
            "is_cached": is_cached,
            "scenes_available": scenes,
            "source_path": str(local_p) if is_cached and local_p else None,
            "_score": float(d.get("deck_cool_score") or 50.0),
            "_raw": d,
            "_slides": slides,
            "_aliases": [
                deck_id,
                code,
                rel,
                f"hf_sci:{rel}",
                f"hf_scientific:{rel}",
                str(d.get("name") or ""),
                f"hf_sci:{d.get('name', '')}",
                Path(rel).stem,
                f"hf_sci:{Path(rel).stem}",
            ],
        })

    return entries


def list_catalog_decks(
    *,
    mode: str | None = None,
    color_family: str | None = None,
    query: str | None = None,
    include_custom: bool = True,
    limit: int = 60,
    cache_dir: Path | str | None = None,
) -> list[dict[str, Any]]:
    """Aggregate and filter decks across ms_cool, hf_scientific, and user BYOT custom_vault."""
    all_entries = _collect_all_catalog_entries(include_custom=include_custom, cache_dir=cache_dir)
    q_low = (query or "").strip().lower()
    mode_norm = (mode or "").strip().lower()
    fam_norm = (color_family or "").strip().lower()

    filtered: list[dict[str, Any]] = []
    for item in all_entries:
        if mode_norm and mode_norm != "all" and item["mode"].lower() != mode_norm:
            continue
        if fam_norm and fam_norm != "all" and item["color_family"].lower() != fam_norm:
            continue
        if q_low:
            hay = " ".join([
                item["deck_id"],
                item["name"],
                item["color_family"],
                str((item.get("_raw") or {}).get("rel") or ""),
                " ".join(item["scenes_available"]),
            ]).lower()
            if q_low not in hay:
                continue
        filtered.append(item)

    filtered.sort(
        key=lambda x: (
            0 if x["source"] == "custom" else 1,
            0 if x["is_cached"] else 1,
            -float(x.get("_score", 0.0)),
            x["deck_id"],
        )
    )
    if limit is not None and limit >= 0:
        filtered = filtered[:limit]

    out: list[dict[str, Any]] = []
    for item in filtered:
        row: dict[str, Any] = {
            "deck_id": item["deck_id"],
            "source": item["source"],
            "name": _scrub_slide_pii_text(item["name"], keep_branding=bool(item.get("keep_branding"))),
            "mode": item["mode"],
            "color_family": item["color_family"],
            "slide_count": item["slide_count"],
            "aspect_ratio": item["aspect_ratio"],
            "is_cached": item["is_cached"],
            "scenes_available": item["scenes_available"],
            "source_path": item["source_path"],
        }
        if item["source"] == "custom":
            row["keep_branding"] = item.get("keep_branding", True)
            if item.get("theme_colors"):
                row["theme_colors"] = item["theme_colors"]
        out.append(row)
    return out


def _match_deck_filter(entry: dict[str, Any], deck_filter: str) -> bool:
    key = deck_filter.strip().lower()
    if not key:
        return True
    for alias in entry.get("_aliases") or ():
        if alias and alias.lower() == key:
            return True
    return key == entry["deck_id"].lower()


def search_catalog_slides(
    *,
    mode: str | None = None,
    scene: str | None = None,
    deck_id: str | None = None,
    color_family: str | None = None,
    has_chart: bool | None = None,
    has_table: bool | None = None,
    min_photos: int | None = None,
    query: str | None = None,
    limit: int = 40,
    cache_dir: Path | str | None = None,
) -> list[dict[str, Any]]:
    """Search slide-level candidates across all vaults with rich structural and scene filters."""
    all_entries = _collect_all_catalog_entries(include_custom=True, cache_dir=cache_dir)
    mode_norm = (mode or "").strip().lower()
    fam_norm = (color_family or "").strip().lower()
    raw_scene = (scene or "").strip().lower()
    canon_scene = SCENE_ALIASES.get(raw_scene, raw_scene) if raw_scene and raw_scene != "all" else ""
    q_low = (query or "").strip().lower()
    deck_f = (deck_id or "").strip()

    hits: list[tuple[tuple[int, int, float, str, int], dict[str, Any]]] = []
    for entry in all_entries:
        if mode_norm and mode_norm != "all" and entry["mode"].lower() != mode_norm:
            continue
        if fam_norm and fam_norm != "all" and entry["color_family"].lower() != fam_norm:
            continue
        if deck_f and not _match_deck_filter(entry, deck_f):
            continue

        for sl in entry["_slides"]:
            pno = int(sl.get("p", 0))
            if pno <= 0:
                continue
            sl_scene = str(sl.get("scene") or "general_layout")
            sl_tags = {str(t) for t in (sl.get("tags") or [])}

            scene_rank = 0
            if canon_scene:
                if sl_scene == canon_scene or sl_scene == raw_scene:
                    scene_rank = 2
                elif canon_scene in sl_tags or raw_scene in sl_tags:
                    scene_rank = 1
                else:
                    if entry["source"] == "ms_cool":
                        aff = _slide_matches_scene(sl, canon_scene)
                    else:
                        charts_n, tables_n, _, n_t = _slide_counts(sl)
                        sl_norm = {
                            **sl,
                            "charts": charts_n,
                            "tables": tables_n,
                            "n_t": n_t,
                        }
                        aff = _sci_slide_affinity(sl_norm, canon_scene)
                    if aff <= 0.0:
                        continue
                    scene_rank = 1

            charts_c, tables_c, photos_c, text_slots = _slide_counts(sl)
            has_c = charts_c > 0
            has_t = tables_c > 0
            if has_chart is not None and has_c != bool(has_chart):
                continue
            if has_table is not None and has_t != bool(has_table):
                continue
            if min_photos is not None and photos_c < int(min_photos):
                continue

            slide_ref = f"{entry['deck_id']}#p{pno:02d}"
            hdr = _scrub_slide_pii_text(_scrub_mid_dots(sl.get("hdr") or sl.get("summary") or ""))
            summary = _format_slide_summary(sl_scene, hdr, text_slots, charts_c, tables_c, photos_c)

            if q_low:
                hay = f"{slide_ref} {entry['name']} {sl_scene} {summary} {entry['color_family']}".lower()
                if q_low not in hay:
                    continue

            cool_sc = float(sl.get("cool_score") or 60.0)
            if deck_f:
                sort_key = (0, 0, -float(pno), entry["deck_id"], pno)
                # Flip page sign so explicit deck browse returns pages 1, 2, 3... ascending
                sort_key = (0, 0, float(-100000 + pno), entry["deck_id"], pno)
            else:
                custom_or_cached = 1 if (entry["source"] == "custom" or entry["is_cached"]) else 0
                sort_key = (-scene_rank, -custom_or_cached, -cool_sc, entry["deck_id"], pno)

            row = {
                "slide_ref": slide_ref,
                "deck_id": entry["deck_id"],
                "deck_name": _scrub_slide_pii_text(entry["name"], keep_branding=bool(entry.get("keep_branding"))),
                "page": pno,
                "mode": entry["mode"],
                "scene": sl_scene,
                "color_family": entry["color_family"],
                "is_cached": bool(entry["is_cached"]),
                "has_chart": has_c,
                "has_table": has_t,
                "charts_count": charts_c,
                "tables_count": tables_c,
                "photos_count": photos_c,
                "text_slots_est": text_slots,
                "summary": summary,
            }
            if entry["source"] == "custom":
                row["keep_branding"] = entry.get("keep_branding", True)
            hits.append((sort_key, row))

    hits.sort(key=lambda item: item[0])
    out = [item[1] for item in hits]
    if limit is not None and limit >= 0:
        out = out[:limit]
    return out


def list_catalog_fonts(*, cache_dir: Path | str | None = None) -> list[dict[str, Any]]:
    """Return structured metadata for the 24 curated commercial fonts with availability flags."""
    base = Path(cache_dir) if cache_dir is not None else None
    ms_root = _resolve_ms_root(base)
    fonts_dir = ms_root / "fonts"
    man_path = fonts_dir / "FONTS_MANIFEST.json"

    manifest_by_file: dict[str, dict[str, Any]] = {}
    if man_path.is_file():
        try:
            man_data = json.loads(man_path.read_text(encoding="utf-8"))
            for item in man_data.get("fonts") or []:
                if item.get("file"):
                    manifest_by_file[str(item["file"])] = item
        except Exception:
            pass

    os_by_name, os_by_fam_style = _scan_os_installed_fonts()
    user_fonts = _get_os_user_fonts_dir()

    out: list[dict[str, Any]] = []
    for base_entry in _CURATED_24_FONTS:
        fname = str(base_entry["file"])
        m_entry = manifest_by_file.get(fname, {})
        wl_name = _scrub_mid_dots(m_entry.get("pptx_whitelist_name") or base_entry["pptx_whitelist_name"])
        fam = str(m_entry.get("ttf_family") or base_entry["ttf_family"])
        sty = str(m_entry.get("ttf_style") or base_entry["ttf_style"])
        size_mb = float(m_entry.get("size_mb") or base_entry["size_mb"])
        lic = _scrub_mid_dots(m_entry.get("license") or base_entry["license"])

        vault_fp = fonts_dir / fname
        vault_cached = vault_fp.is_file() and vault_fp.stat().st_size > 10_000
        os_fp = os_by_name.get(fname.lower()) or os_by_fam_style.get((fam.lower(), sty.lower()))
        if os_fp is None and user_fonts is not None:
            cand = user_fonts / fname
            if cand.is_file() and cand.stat().st_size > 10_000:
                os_fp = cand
        os_installed = bool(os_fp and os_fp.is_file() and os_fp.stat().st_size > 10_000)

        out.append({
            "name": wl_name,
            "whitelist_name": wl_name,
            "font_family": fam,
            "style": sty,
            "file": fname,
            "role": base_entry["role"],
            "roles": list(base_entry["roles"]),
            "script": base_entry["script"],
            "license": lic,
            "size_mb": size_mb,
            "vault_cached": vault_cached,
            "os_installed": os_installed,
            "available": bool(vault_cached or os_installed),
        })
    return out


def list_catalog_palettes(*, mode: str | None = None) -> list[dict[str, Any]]:
    """Return all 17 curated palettes with swatches, mode, and custom Hex override schema hint."""
    mode_norm = (mode or "").strip().lower()
    custom_schema = {
        "accepts": ["hex_string", "object"],
        "string_example": "#0EA5E9",
        "object_schema": {
            "primary": "#RRGGBB (required)",
            "accent": "#RRGGBB (optional; derived perceptually in OKLCH when omitted)",
            "highlight": "#RRGGBB (optional)",
            "mode": "flagship_3d | scientific (optional)",
        },
    }
    out: list[dict[str, Any]] = []
    for key, pal in PALETTES.items():
        if mode_norm and mode_norm != "all" and pal.mode.lower() != mode_norm:
            continue
        p_dict = asdict(pal)
        label_zh = STYLE_LABELS_ZH.get(key) or _SCI_STYLE_LABELS_ZH.get(key) or key
        out.append({
            "palette_id": key,
            "name": p_dict["name"],
            "label_zh": _scrub_mid_dots(label_zh),
            "mode": pal.mode,
            "is_dark_stage": pal.is_dark_stage,
            "recolor_preset_supported": key in ALL_RECOLOR_PRESETS,
            "swatches": {
                "primary": f"#{pal.primary}",
                "accent": f"#{pal.accent}",
                "highlight": f"#{pal.highlight}",
                "dark": f"#{pal.dark}",
                "light": f"#{pal.light}",
                "stage_bg": f"#{pal.stage_bg}",
                "stage_bg_alt": f"#{pal.stage_bg_alt}",
                "card_bg": f"#{pal.card_bg}",
                "card_border": f"#{pal.card_border}",
                "text_main": f"#{pal.text_main}",
                "text_muted": f"#{pal.text_muted}",
                "chart_series": [f"#{c}" for c in pal.chart_series],
            },
            "custom_hex_schema": custom_schema,
        })
    return out


def _rels_path_for(part_path: str) -> str:
    if not part_path:
        return "_rels/.rels"
    d = posixpath.dirname(part_path)
    b = posixpath.basename(part_path)
    return f"{d}/_rels/{b}.rels" if d else f"_rels/{b}.rels"


def _resolve_rel_tgt(owner_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(owner_part), target))


def _strip_vba_macros_from_zmap(zmap: dict[str, bytes]) -> list[str]:
    """Remove any VBA macro binaries, relationships, and macro content-type overrides."""
    vba_parts = {
        name
        for name in list(zmap)
        if name.lower().endswith("vbaproject.bin")
        or name.lower().endswith("vbadata.xml")
        or "/vbaproject" in name.lower()
    }
    if not vba_parts:
        # Still normalize macroEnabled presentation ContentType if present
        if "[Content_Types].xml" in zmap:
            ct_bytes = zmap["[Content_Types].xml"]
            if b"macroEnabled" in ct_bytes:
                ct_root = ET.fromstring(ct_bytes)
                for ov in ct_root.findall(f"{{{CT_NS}}}Override"):
                    ct = ov.get("ContentType") or ""
                    if "macroEnabled.main+xml" in ct:
                        ov.set("ContentType", "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml")
                zmap["[Content_Types].xml"] = ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
        return []

    for name in list(zmap):
        if name.endswith(".rels"):
            owner = "" if name == "_rels/.rels" else name.replace("/_rels/", "/").removesuffix(".rels")
            if owner in vba_parts:
                vba_parts.add(name)

    for p in vba_parts:
        zmap.pop(p, None)

    for rp in sorted(list(zmap)):
        if not rp.endswith(".rels"):
            continue
        owner = "" if rp == "_rels/.rels" else rp.replace("/_rels/", "/").removesuffix(".rels")
        try:
            r_root = ET.fromstring(zmap[rp])
        except Exception:
            continue
        changed = False
        for rel in list(r_root):
            rtype = (rel.get("Type") or "").lower()
            is_ext = rel.get("TargetMode") == "External"
            tgt = "" if is_ext else _resolve_rel_tgt(owner, rel.get("Target", ""))
            if "vbaproject" in rtype or tgt in vba_parts:
                r_root.remove(rel)
                changed = True
        if changed:
            zmap[rp] = ET.tostring(r_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    if "[Content_Types].xml" in zmap:
        ct_root = ET.fromstring(zmap["[Content_Types].xml"])
        for ov in list(ct_root.findall(f"{{{CT_NS}}}Override")):
            pn = (ov.get("PartName") or "").lstrip("/")
            ct = ov.get("ContentType") or ""
            if pn in vba_parts or "vbaproject" in ct.lower() or "vbadata" in ct.lower():
                ct_root.remove(ov)
            elif "macroEnabled.main+xml" in ct:
                ov.set("ContentType", "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml")
        zmap["[Content_Types].xml"] = ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8", standalone="yes")

    return sorted(vba_parts)


def _sanitize_zmap_keep_branding(zmap: dict[str, bytes], *, title: str) -> dict[str, Any]:
    """Strip metadata, comments, tracking parts, and VBA macros while preserving user brand logos/masters."""
    stripped_vba = _strip_vba_macros_from_zmap(zmap)
    deleted = _layer1_docprops_rebirth(zmap, title=title)
    xlsx_scrubbed = 0
    for part_name in sorted(list(zmap)):
        if part_name.startswith("ppt/embeddings/") and part_name.lower().endswith((".xlsx", ".xlsm")):
            new_blob, changed = _scrub_xlsx_blob(zmap[part_name])
            zmap[part_name] = new_blob
            if changed:
                xlsx_scrubbed += 1
    tracking_deleted, l3_rels = _layer3_tracking_purge(zmap)
    deleted |= tracking_deleted
    gc_deleted = _layer7_reachability_gc(zmap, deleted)
    return {
        "keep_branding": True,
        "vba_stripped": stripped_vba,
        "docprops_reborn": True,
        "xlsx_scrubbed": xlsx_scrubbed,
        "tracking_parts_deleted": len(tracking_deleted),
        "rels_pruned": l3_rels,
        "orphan_parts_gc": len(gc_deleted),
    }


def extract_deck_theme_colors(zmap: dict[str, bytes]) -> dict[str, Any]:
    """Extract active theme clrScheme and resolved stage backdrop / primary / accent / highlight hex."""
    raw_scheme = _extract_theme_colors(zmap)
    slide_parts, (sw_pt, sh_pt) = _slide_paths_and_size(zmap)
    slide_area = max(1.0, sw_pt * sh_pt)

    bg_hex: str | None = None
    for sp_part in slide_parts[:4]:
        try:
            sl_root = ET.fromstring(zmap[sp_part])
        except Exception:
            continue
        c_sld = sl_root.find(f"{{{P_NS}}}cSld")
        bg_el = c_sld.find(f"{{{P_NS}}}bg") if c_sld is not None else None
        if bg_el is not None:
            bg_pr = bg_el.find(f"{{{P_NS}}}bgPr")
            if bg_pr is not None:
                sf = bg_pr.find(f"{{{A_NS}}}solidFill")
                if sf is not None:
                    res = _resolve_color_el(sf, raw_scheme)
                    if res is not None:
                        bg_hex = res[0]
                        break
                gf = bg_pr.find(f"{{{A_NS}}}gradFill")
                if gf is not None:
                    gs = gf.find(f"./{{{A_NS}}}gsLst/{{{A_NS}}}gs")
                    if gs is not None:
                        res = _resolve_color_el(gs, raw_scheme)
                        if res is not None:
                            bg_hex = res[0]
                            break
        sp_tree = c_sld.find(f"{{{P_NS}}}spTree") if c_sld is not None else None
        if sp_tree is not None:
            for ln, el, box in _iter_tree_world(sp_tree):
                if ln == "sp" and (box[2] * box[3]) >= 0.72 * slide_area:
                    fill = _extract_shape_fill_info(el, raw_scheme)
                    if fill.get("fill_hex"):
                        bg_hex = str(fill["fill_hex"])
                        break
            if bg_hex:
                break

    if bg_hex is None:
        # Check layout/master <p:bg> or fall back to theme bg1 / lt1
        for part_n in sorted(n for n in zmap if n.startswith(("ppt/slideLayouts/", "ppt/slideMasters/")) and n.endswith(".xml"))[:4]:
            try:
                r = ET.fromstring(zmap[part_n])
                bg_pr = r.find(f"./{{{P_NS}}}cSld/{{{P_NS}}}bg/{{{P_NS}}}bgPr")
                if bg_pr is not None:
                    sf = bg_pr.find(f"{{{A_NS}}}solidFill")
                    if sf is not None:
                        res = _resolve_color_el(sf, raw_scheme)
                        if res is not None:
                            bg_hex = res[0]
                            break
            except Exception:
                continue

    text_lums: list[float] = []
    for sp_part in slide_parts[:4]:
        try:
            sl_root = ET.fromstring(zmap[sp_part])
            for rpr in sl_root.findall(f".//{{{A_NS}}}rPr")[:40]:
                sf = rpr.find(f"{{{A_NS}}}solidFill")
                if sf is not None:
                    res = _resolve_color_el(sf, raw_scheme)
                    if res is not None:
                        text_lums.append(relative_luminance(res[0]))
        except Exception:
            continue

    if bg_hex is not None:
        stage_bg = clamp_hex(bg_hex)
        is_dark = relative_luminance(stage_bg) < 0.35
    elif text_lums and (sum(text_lums) / len(text_lums)) > 0.62:
        is_dark = True
        stage_bg = clamp_hex(raw_scheme.get("dk1") or "08142B", "08142B")
    else:
        lt1 = raw_scheme.get("bg1") or raw_scheme.get("lt1") or "FFFFFF"
        is_dark = relative_luminance(lt1) < 0.35
        stage_bg = clamp_hex(lt1, "FFFFFF")

    primary = clamp_hex(raw_scheme.get("accent1") or raw_scheme.get("dk2") or "0F3D7A", "0F3D7A")
    accent = clamp_hex(raw_scheme.get("accent2") or raw_scheme.get("accent1") or "0284C7", "0284C7")
    highlight = clamp_hex(raw_scheme.get("accent3") or raw_scheme.get("accent4") or "D97706", "D97706")

    scheme_formatted = {k: f"#{clamp_hex(v)}" for k, v in raw_scheme.items()}
    return {
        "stage_bg": f"#{stage_bg}",
        "primary": f"#{primary}",
        "accent": f"#{accent}",
        "highlight": f"#{highlight}",
        "is_dark_stage": is_dark,
        "scheme": scheme_formatted,
    }


def _infer_custom_color_family(display_name: str, eff_mode: str, theme_colors: dict[str, Any]) -> str:
    pri = clamp_hex(str(theme_colors.get("primary") or "0F3D7A"))
    if eff_mode == "scientific":
        return _classify_color_family(display_name, pri)
    _, c, h = hex_to_oklch(pri)
    if c <= 0.04:
        return "black_gold"
    if 165.0 <= h < 200.0:
        return "cyan_biotech"
    if 100.0 <= h < 165.0:
        return "emerald_cyber"
    if 245.0 <= h < 320.0:
        return "violet_cyber"
    if h >= 320.0 or h < 25.0:
        return "crimson_red"
    if 25.0 <= h < 80.0:
        return "black_gold"
    return "neon_blue"


def _infer_custom_slide_scene(
    slide_contract: dict[str, Any],
    total_slides: int,
    eff_mode: str,
) -> str:
    pno = int(slide_contract.get("slide") or 1)
    slots = slide_contract.get("slots") or []
    charts = slide_contract.get("charts") or []
    tables = slide_contract.get("tables") or []
    joined = " ".join(str(sl.get("text") or "") for sl in slots)
    low = joined.lower()

    if pno == 1:
        return "cover"
    if pno == total_slides and total_slides >= 3 and (
        any(k in low for k in ("感谢", "谢谢", "thank", "q&a", "致谢", "汇报完毕", "敬请"))
        or len(slots) <= 6
    ):
        return "closing"
    if any(k in low for k in ("目录", "提纲", "contents", "agenda", "outline")) or (
        sum(1 for sl in slots if sl.get("role_hint") == "section_num") >= 3 and not tables
    ):
        return "toc"
    if tables:
        return "comparison_table"
    if charts:
        if eff_mode == "scientific" or any(k in low for k in ("实验", "表征", "测试", "验证", "accuracy", "ablation", "result")):
            return "experimental_results"
        return "market_charts"
    if len(slots) <= 4 and len(joined.strip()) <= 36:
        return "section_divider"
    if any(k in low for k in ("痛点", "瓶颈", "立项依据", "挑战", "背景", "problem", "challenge")):
        return "pain_points"
    if any(k in low for k in ("流程", "工艺", "技术路线", "实验方案", "步骤", "workflow", "pipeline")):
        return "process_workflow"
    if any(k in low for k in ("规划", "里程碑", "路线图", "进度", "年度计划", "timeline", "roadmap")):
        return "timeline_roadmap"
    if any(k in low for k in ("商业", "盈利", "融资", "股权", "财务", "business", "revenue", "finance")):
        return "business_model"
    if any(k in low for k in ("团队", "成员", "导师", "组织", "team")):
        return "team_org"
    if any(k in low for k in ("专利", "论文", "奖项", "研究基础", "patent", "award")):
        return "patents_awards"
    if any(k in low for k in ("架构", "技术", "方案", "原理", "机制", "核心", "architecture", "system")) or len(slots) >= 4:
        return "tech_architecture"
    return "general_layout"


def _make_unique_slug(base_name: str, existing_decks: list[dict[str, Any]], source_origin: str | None = None) -> str:
    clean = re.sub(r"[^\w\-\u4e00-\u9fff]+", "_", _scrub_mid_dots(base_name)).strip("_").lower()
    if not clean:
        clean = "template"
    by_slug = {str(d.get("slug") or ""): d for d in existing_decks}
    if clean not in by_slug:
        return clean
    if source_origin and str(by_slug[clean].get("source_origin") or "") == source_origin:
        return clean
    idx = 2
    while f"{clean}_{idx}" in by_slug:
        idx += 1
    return f"{clean}_{idx}"


def _read_and_validate_pptx_bytes(pptx_bytes: bytes) -> dict[str, bytes]:
    if not isinstance(pptx_bytes, (bytes, bytearray)) or len(pptx_bytes) == 0:
        raise PackageError("INVALID_PACKAGE", "Uploaded PPTX bytes must be non-empty")

    zmap: dict[str, bytes] = {}
    total_uncompressed = 0
    try:
        with zipfile.ZipFile(io.BytesIO(pptx_bytes), "r") as zf:
            infos = zf.infolist()
            for info in infos:
                name = info.filename
                if (
                    "\\" in name
                    or "\x00" in name
                    or name.startswith("/")
                    or ".." in PurePosixPath(name).parts
                    or re.match(r"^[A-Za-z]:", name)
                ):
                    raise PackageError("UNSAFE_ZIP_PATH", f"Unsafe ZIP entry path rejected: {name!r}")
                if info.flag_bits & 1 or stat.S_ISLNK(info.external_attr >> 16):
                    raise PackageError("UNSAFE_ZIP_ENTRY", f"Encrypted or symlink ZIP entry rejected: {name!r}")
                if info.is_dir():
                    continue
                total_uncompressed += int(info.file_size)
                if total_uncompressed > _MAX_UPLOAD_UNCOMPRESSED_BYTES:
                    raise PackageError(
                        "PACKAGE_LIMIT",
                        f"Archive uncompressed size exceeds {_MAX_UPLOAD_UNCOMPRESSED_BYTES} bytes limit",
                    )
                if info.file_size > 1_000_000 and (info.file_size / max(1, info.compress_size)) > _MAX_ZIP_RATIO:
                    raise PackageError("PACKAGE_LIMIT", f"ZIP compression ratio exceeds limit for {name!r}")
                zmap[name] = zf.read(info)
    except PackageError:
        raise
    except (zipfile.BadZipFile, RuntimeError, NotImplementedError, OSError) as exc:
        raise PackageError("INVALID_PACKAGE", f"Invalid PPTX ZIP archive: {exc}") from exc

    if "[Content_Types].xml" not in zmap or "ppt/presentation.xml" not in zmap:
        raise PackageError("INVALID_PACKAGE", "PPTX requires [Content_Types].xml and ppt/presentation.xml")
    return zmap


def _finalize_byot_registration(
    zmap: dict[str, bytes],
    *,
    display_name: str,
    slug: str,
    mode: str,
    color_family: str,
    sanitize: bool,
    keep_branding: bool,
    source_origin: str | None,
    cache_dir: Path | str | None,
) -> dict[str, Any]:
    san_stats: dict[str, Any] = {}
    if sanitize:
        vba = _strip_vba_macros_from_zmap(zmap)
        san_stats = sanitize_pptx_zmap(zmap, title=display_name, keep_branding=keep_branding, scrub_slide_pii=True)
        san_stats["vba_stripped"] = vba
    else:
        _strip_vba_macros_from_zmap(zmap)

    custom_root = _resolve_custom_root(cache_dir)
    tpl_dir = custom_root / "templates"
    tpl_dir.mkdir(parents=True, exist_ok=True)
    dst_p = tpl_dir / f"{slug}.pptx"
    with zipfile.ZipFile(str(dst_p), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for part_name in sorted(zmap):
            zout.writestr(part_name, zmap[part_name])

    theme_colors = extract_deck_theme_colors(zmap)
    eff_mode = mode.strip().lower() if mode and mode.strip().lower() in ("flagship_3d", "scientific") else (
        "flagship_3d" if theme_colors.get("is_dark_stage") else "scientific"
    )
    eff_fam = (
        color_family.strip()
        if color_family and color_family.strip().lower() != "auto"
        else _infer_custom_color_family(display_name, eff_mode, theme_colors)
    )

    contract = extract_slot_contract(dst_p)
    size_pt = list(contract.get("slide_size_pt") or [960.0, 540.0])
    total_slides = int(contract.get("slide_count") or len(contract.get("slides") or []))
    deck_id = f"custom:{slug}"

    slides_meta: list[dict[str, Any]] = []
    slides_public: list[dict[str, Any]] = []
    for sl_c in contract.get("slides") or []:
        pno = int(sl_c.get("slide") or 1)
        scene = _infer_custom_slide_scene(sl_c, total_slides, eff_mode)
        slots = sl_c.get("slots") or []
        charts = sl_c.get("charts") or []
        tables = sl_c.get("tables") or []
        pics = sl_c.get("replaceable_pics") or []
        content_pics = [p for p in pics if p.get("role") == "content_photo"]
        photos_c = len(content_pics) if content_pics else len(pics)
        hdr = _scrub_mid_dots(slots[0]["text"][:42] if slots else "")
        text_slots_c = len(slots)
        charts_c = len(charts)
        tables_c = len(tables)
        slide_ref = f"{deck_id}#p{pno:02d}"
        summary = _format_slide_summary(scene, hdr, text_slots_c, charts_c, tables_c, photos_c)

        slides_meta.append({
            "p": pno,
            "scene": scene,
            "tags": [t for t, cond in (("has_chart", charts_c > 0), ("has_table", tables_c > 0), ("has_pics", photos_c > 0)) if cond],
            "cool_score": round(75.0 + min(15.0, text_slots_c * 1.2) + charts_c * 10.0 + tables_c * 8.0, 1),
            "hdr": hdr,
            "n_t": text_slots_c,
            "charts": charts_c,
            "tables": tables_c,
            "pics": photos_c,
            "photos_count": photos_c,
            "text_slots_est": text_slots_c,
        })
        slides_public.append({
            "slide_ref": slide_ref,
            "page": pno,
            "scene": scene,
            "has_chart": charts_c > 0,
            "has_table": tables_c > 0,
            "charts_count": charts_c,
            "tables_count": tables_c,
            "photos_count": photos_c,
            "text_slots_est": text_slots_c,
            "summary": summary,
        })

    idx_data = _load_custom_index(cache_dir)
    decks_list = [d for d in (idx_data.get("decks") or []) if str(d.get("slug") or "") != slug]
    aspect_ratio = _aspect_label(size_pt)
    deck_record = {
        "deck_id": deck_id,
        "slug": slug,
        "name": display_name,
        "mode": eff_mode,
        "color_family": eff_fam,
        "slide_count": len(slides_meta),
        "aspect_ratio": aspect_ratio,
        "size_pt": size_pt,
        "source_path": str(dst_p),
        "source_origin": source_origin,
        "keep_branding": bool(keep_branding),
        "sanitized": bool(sanitize),
        "theme_colors": theme_colors,
        "slides": slides_meta,
    }
    decks_list.append(deck_record)
    idx_data["version"] = "custom_vault_v1"
    idx_data["decks"] = decks_list
    _save_custom_index(idx_data, cache_dir)

    return {
        "deck_id": deck_id,
        "source": "custom",
        "name": display_name,
        "mode": eff_mode,
        "color_family": eff_fam,
        "slide_count": len(slides_meta),
        "aspect_ratio": aspect_ratio,
        "size_pt": size_pt,
        "source_path": str(dst_p),
        "keep_branding": bool(keep_branding),
        "sanitized": bool(sanitize),
        "sanitization": san_stats,
        "theme_colors": theme_colors,
        "slides": slides_public,
    }


def register_custom_template(
    pptx_path: str | Path,
    *,
    name: str | None = None,
    mode: str = "auto",
    color_family: str = "auto",
    sanitize: bool = True,
    keep_branding: bool = True,
    cache_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Register a user-supplied local `.pptx` template into `<cache_root>/custom_vault`."""
    src_p = Path(pptx_path).resolve()
    if not src_p.is_file():
        raise FileNotFoundError(f"Custom template not found: {src_p}")
    raw_bytes = src_p.read_bytes()
    zmap = _read_and_validate_pptx_bytes(raw_bytes)
    display_name = _scrub_mid_dots(name or src_p.stem) or src_p.stem
    idx_data = _load_custom_index(cache_dir)
    slug = _make_unique_slug(display_name, list(idx_data.get("decks") or []), source_origin=str(src_p))
    return _finalize_byot_registration(
        zmap,
        display_name=display_name,
        slug=slug,
        mode=mode,
        color_family=color_family,
        sanitize=sanitize,
        keep_branding=keep_branding,
        source_origin=str(src_p),
        cache_dir=cache_dir,
    )


def register_uploaded_template_bytes(
    filename: str,
    pptx_bytes: bytes,
    *,
    name: str | None = None,
    mode: str = "auto",
    color_family: str = "auto",
    keep_branding: bool = True,
    cache_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Safely validate, strip VBA macros, sanitize, and register uploaded `.pptx` bytes."""
    zmap = _read_and_validate_pptx_bytes(pptx_bytes)
    fname_clean = Path(str(filename or "uploaded_template.pptx").replace("\\", "/")).name
    display_name = _scrub_mid_dots(name or Path(fname_clean).stem) or "uploaded_template"
    display_name = _scrub_slide_pii_text(display_name, keep_branding=keep_branding) or "uploaded_template"
    idx_data = _load_custom_index(cache_dir)
    slug = _make_unique_slug(display_name, list(idx_data.get("decks") or []), source_origin=None)
    return _finalize_byot_registration(
        zmap,
        display_name=display_name,
        slug=slug,
        mode=mode,
        color_family=color_family,
        sanitize=True,
        keep_branding=keep_branding,
        source_origin=f"upload:{display_name}.pptx",
        cache_dir=cache_dir,
    )


def _parse_slide_ref(slide_ref: str) -> tuple[str | None, str, int | None]:
    """Parse `ms_cool:D048#p01`, `hf_sci:S012#p03`, `custom:slug#p02`, or `local:path#p02`."""
    raw = str(slide_ref or "").strip()
    if not raw:
        raise ValueError("Empty slide_ref")

    page_num: int | None = None
    base = raw
    if "#" in raw:
        cand_base, cand_frag = raw.rsplit("#", 1)
        m_page = re.fullmatch(r"p?(\d+)", cand_frag.strip(), flags=re.IGNORECASE)
        if m_page:
            base = cand_base.strip()
            page_num = max(1, int(m_page.group(1)))

    low = base.lower()
    if low.startswith("local:"):
        return ("local", base[6:].strip(), page_num)
    for prefix, norm_src in (
        ("ms_cool:", "ms_cool"),
        ("hf_sci:", "hf_sci"),
        ("hf_scientific:", "hf_sci"),
        ("custom:", "custom"),
    ):
        if low.startswith(prefix):
            return (norm_src, base[len(prefix):].strip(), page_num)

    # Check Windows drive path or existing local path
    if re.match(r"^[A-Za-z]:[/\\]", base) or Path(base).is_file():
        return ("local", base, page_num)

    return (None, base, page_num)


def resolve_slide_ref(
    slide_ref: str,
    *,
    fetch_cloud: bool = True,
    prefer_capsule: bool = True,
    cache_dir: Path | str | None = None,
) -> dict[str, Any]:
    """Resolve any `slide_ref` or deck ref into local file path (when available) + rich metadata."""
    src_kind, deck_key, parsed_page = _parse_slide_ref(slide_ref)
    page = parsed_page if parsed_page is not None else 1

    if src_kind == "local":
        lp = Path(deck_key).resolve()
        if not lp.is_file():
            raise FileNotFoundError(f"Local PPTX not found for slide_ref {slide_ref!r}: {lp}")
        with zipfile.ZipFile(str(lp), "r") as zf:
            zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}
        slide_parts, size_pt = _slide_paths_and_size(zmap)
        if page > len(slide_parts):
            raise IndexError(f"Slide page {page} out of range 1..{len(slide_parts)} in {lp}")
        tc = extract_deck_theme_colors(zmap)
        eff_mode = "flagship_3d" if tc.get("is_dark_stage") else "scientific"
        return {
            "source": "local",
            "deck_id": f"local:{lp}",
            "slide_ref": f"local:{lp}#p{page:02d}",
            "pptx_path": str(lp),
            "page": page,
            "orig_p": page,
            "mode": eff_mode,
            "color_family": _infer_custom_color_family(lp.stem, eff_mode, tc),
            "deck_name": _scrub_mid_dots(lp.stem),
            "size_pt": list(size_pt),
            "slide_count": len(slide_parts),
            "keep_branding": True,
            "slide_meta": None,
        }

    all_entries = _collect_all_catalog_entries(include_custom=True, cache_dir=cache_dir)
    key_low = deck_key.lower()
    matched_entry: dict[str, Any] | None = None
    for entry in all_entries:
        if src_kind and entry["source"] != src_kind:
            continue
        aliases_low = {a.lower() for a in (entry.get("_aliases") or ()) if a}
        if key_low in aliases_low or (src_kind and f"{src_kind}:{key_low}" in aliases_low):
            matched_entry = entry
            break

    if matched_entry is None:
        if src_kind == "custom":
            raise FileNotFoundError(f"Custom template {deck_key!r} not found in custom_vault")
        return {
            "source": src_kind or "unknown",
            "deck_id": f"{src_kind or 'unknown'}:{deck_key}",
            "slide_ref": f"{src_kind or 'unknown'}:{deck_key}#p{page:02d}",
            "pptx_path": None,
            "page": page,
            "orig_p": page,
            "mode": "scientific" if src_kind == "hf_sci" else "flagship_3d",
            "color_family": "nsfc_navy" if src_kind == "hf_sci" else "neon_blue",
            "deck_name": _scrub_mid_dots(deck_key),
            "size_pt": [960.0, 540.0],
            "slide_count": page,
            "keep_branding": False,
            "slide_meta": None,
            "unresolved": True,
        }

    slides_meta = matched_entry.get("_slides") or []
    slide_meta = next((s for s in slides_meta if int(s.get("p", 0)) == page), None)
    if slides_meta and (page < 1 or page > max(int(s.get("p", 0)) for s in slides_meta)):
        raise IndexError(f"Slide {page} out of range for {matched_entry['deck_id']}")

    resolved_path: str | None = matched_entry.get("source_path")
    resolved_page = page

    if matched_entry["source"] == "ms_cool":
        base_c = Path(cache_dir) if cache_dir is not None else None
        ms_root = _resolve_ms_root(base_c)
        _, ms_man, _ = _load_ms_cool_cached(cache_dir)
        raw_deck = matched_entry.get("_raw") or {}
        rel = str(raw_deck.get("rel") or "")
        m_deck = matched_entry.get("_manifest_deck") or {}
        # Check cached capsule first when prefer_capsule is True (much smaller/faster!)
        cap_hit = None
        if prefer_capsule and ms_man:
            for c in ms_man.get("capsules") or []:
                if c.get("orig_rel") == rel and int(c.get("p", 0)) == page and c.get("vault_path"):
                    cap_hit = c
                    break
        if cap_hit:
            cap_p = ms_root / str(cap_hit["vault_path"])
            if cap_p.is_file() and cap_p.stat().st_size > 0:
                resolved_path = str(cap_p)
                resolved_page = 1
        if resolved_path is None and fetch_cloud and os.environ.get("OPENPPT_OFFLINE", "").strip() != "1":
            vault = MSCoolVault(cache_dir=ms_root)
            if cap_hit and cap_hit.get("vault_path"):
                try:
                    fetched_cap = vault.fetch_file(str(cap_hit["vault_path"]), timeout=90)
                    resolved_path = str(fetched_cap)
                    resolved_page = 1
                except Exception:
                    pass
            if resolved_path is None and m_deck.get("vault_path"):
                try:
                    fetched_deck = vault.fetch_file(str(m_deck["vault_path"]), timeout=240)
                    resolved_path = str(fetched_deck)
                    resolved_page = page
                except Exception:
                    pass
    elif matched_entry["source"] == "hf_sci":
        base_c = Path(cache_dir) if cache_dir is not None else None
        hf_root = _resolve_hf_root(base_c)
        raw_deck = matched_entry.get("_raw") or {}
        rel = str(raw_deck.get("rel") or "")
        if resolved_path is None and rel and fetch_cloud and os.environ.get("OPENPPT_OFFLINE", "").strip() != "1":
            try:
                fetched = HFScientificVault(cache_dir=hf_root).fetch_file(rel, timeout=120)
                resolved_path = str(fetched)
                resolved_page = page
            except Exception:
                pass

    return {
        "source": matched_entry["source"],
        "deck_id": matched_entry["deck_id"],
        "slide_ref": f"{matched_entry['deck_id']}#p{page:02d}",
        "pptx_path": resolved_path,
        "page": resolved_page,
        "orig_p": page,
        "mode": matched_entry["mode"],
        "color_family": matched_entry["color_family"],
        "deck_name": matched_entry["name"],
        "size_pt": matched_entry["size_pt"],
        "slide_count": matched_entry["slide_count"],
        "keep_branding": bool(matched_entry.get("keep_branding", False)),
        "theme_colors": matched_entry.get("theme_colors"),
        "slide_meta": slide_meta,
    }


def _short_svg_label(text: str, max_chars: int = 12) -> str:
    clean = re.sub(r"\s+", " ", _scrub_slide_pii_text(_scrub_mid_dots(text))).strip()
    if len(clean) <= max_chars:
        return clean
    return clean[: max_chars - 2].rstrip() + ".."


def _render_schematic_fallback_svg(info: dict[str, Any], slide_ref: str) -> str:
    meta = info.get("slide_meta") or {}
    mode = str(info.get("mode") or "flagship_3d")
    is_dark = mode == "flagship_3d"
    bg_col = "#071428" if is_dark else "#F8FAFC"
    card_col = "#0E2447" if is_dark else "#FFFFFF"
    border_col = "#2563EB" if is_dark else "#CBD5E1"
    acc_col = "#38BDF8" if is_dark else "#0F3D7A"
    txt_col = "#F1F5F9" if is_dark else "#0F172A"
    muted_col = "#94A3B8" if is_dark else "#475569"

    scene = str(meta.get("scene") or "general_layout")
    hdr = _short_svg_label(str(meta.get("hdr") or info.get("deck_name") or scene), 22)
    charts_c, tables_c, photos_c, text_slots = _slide_counts(meta)
    clean_ref = saxutils.escape(_scrub_mid_dots(slide_ref))

    elems: list[str] = [
        f'<rect x="0" y="0" width="960" height="540" fill="{bg_col}"/>',
        f'<rect x="28" y="24" width="904" height="52" rx="8" fill="{card_col}" stroke="{border_col}" stroke-width="1.5"/>',
        f'<text x="46" y="56" font-family="sans-serif" font-size="18" font-weight="700" fill="{txt_col}">{saxutils.escape(hdr)} [10-24u]</text>',
        f'<text x="914" y="54" text-anchor="end" font-family="monospace" font-size="12" fill="{acc_col}">{clean_ref} | SCHEMATIC</text>',
    ]

    if charts_c > 0:
        elems.append(f'<rect x="36" y="100" width="520" height="390" rx="10" fill="{card_col}" stroke="{acc_col}" stroke-width="1.8" stroke-dasharray="6 4"/>')
        for bi, bh in enumerate((120, 190, 240, 165)):
            bx = 100 + bi * 95
            by = 410 - bh
            elems.append(f'<rect x="{bx}" y="{by}" width="52" height="{bh}" rx="4" fill="{acc_col}" fill-opacity="0.32" stroke="{acc_col}" stroke-width="1.2"/>')
        elems.append(f'<text x="296" y="136" text-anchor="middle" font-family="monospace" font-size="16" font-weight="700" fill="{acc_col}">3D CHART</text>')
        elems.append(f'<rect x="580" y="100" width="344" height="390" rx="10" fill="{card_col}" stroke="{border_col}" stroke-width="1.5"/>')
        elems.append(f'<text x="752" y="140" text-anchor="middle" font-family="sans-serif" font-size="14" fill="{txt_col}">KEY INSIGHTS [8-18u]</text>')
    elif tables_c > 0:
        elems.append(f'<rect x="44" y="104" width="872" height="384" rx="10" fill="{card_col}" stroke="{acc_col}" stroke-width="1.8"/>')
        for r in range(1, 5):
            yy = 104 + r * 76
            elems.append(f'<line x1="44" y1="{yy}" x2="916" y2="{yy}" stroke="{border_col}" stroke-width="1"/>')
        for c in range(1, 4):
            xx = 44 + c * 218
            elems.append(f'<line x1="{xx}" y1="104" x2="{xx}" y2="488" stroke="{border_col}" stroke-width="1"/>')
        elems.append(f'<text x="480" y="148" text-anchor="middle" font-family="monospace" font-size="16" font-weight="700" fill="{acc_col}">TABLE</text>')
    elif scene == "cover":
        elems.append(f'<rect x="64" y="150" width="480" height="190" rx="10" fill="{card_col}" stroke="{acc_col}" stroke-width="1.8"/>')
        elems.append(f'<text x="90" y="220" font-family="sans-serif" font-size="22" font-weight="700" fill="{txt_col}">HERO TITLE [8-20u]</text>')
        elems.append(f'<text x="90" y="264" font-family="sans-serif" font-size="14" fill="{muted_col}">SUBTITLE [12-30u]</text>')
        elems.append(f'<rect x="576" y="130" width="320" height="300" rx="10" fill="{card_col}" stroke="{border_col}" stroke-width="1.5" stroke-dasharray="6 4"/>')
        elems.append(f'<line x1="576" y1="130" x2="896" y2="430" stroke="{border_col}" stroke-width="1"/>')
        elems.append(f'<line x1="896" y1="130" x2="576" y2="430" stroke="{border_col}" stroke-width="1"/>')
        elems.append(f'<text x="736" y="286" text-anchor="middle" font-family="monospace" font-size="16" font-weight="700" fill="{acc_col}">PIC</text>')
    else:
        n_cards = 3 if text_slots >= 6 else 2
        card_w = (880 - (n_cards - 1) * 20) / n_cards
        for ci in range(n_cards):
            cx = 40 + ci * (card_w + 20)
            elems.append(f'<rect x="{cx:.1f}" y="108" width="{card_w:.1f}" height="380" rx="10" fill="{card_col}" stroke="{border_col}" stroke-width="1.5"/>')
            elems.append(f'<text x="{cx + 18:.1f}" y="148" font-family="sans-serif" font-size="14" font-weight="700" fill="{txt_col}">CARD {ci + 1} [6-14u]</text>')
            if ci < photos_c:
                elems.append(f'<rect x="{cx + 18:.1f}" y="170" width="{card_w - 36:.1f}" height="150" rx="6" fill="none" stroke="{acc_col}" stroke-dasharray="5 4"/>')
                elems.append(f'<text x="{cx + card_w * 0.5:.1f}" y="250" text-anchor="middle" font-family="monospace" font-size="13" fill="{acc_col}">PIC</text>')
            elems.append(f'<text x="{cx + 18:.1f}" y="360" font-family="sans-serif" font-size="12" fill="{muted_col}">BODY COPY [16-36u]</text>')

    return (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 540">'
        + "".join(elems)
        + "</svg>"
    )


def render_slide_wireframe_svg(
    slide_ref: str,
    *,
    cache_dir: Path | str | None = None,
    fetch_cloud: bool = True,
) -> str:
    """Zero-COM instant SVG wireframe preview from actual slide XML (or schematic fallback when offline)."""
    info = resolve_slide_ref(slide_ref, fetch_cloud=fetch_cloud, prefer_capsule=True, cache_dir=cache_dir)
    pptx_p = info.get("pptx_path")
    if not pptx_p or not Path(pptx_p).is_file():
        return _render_schematic_fallback_svg(info, slide_ref)

    with zipfile.ZipFile(pptx_p, "r") as zf:
        # Wireframes use slide XML and the theme, never embedded media.
        zmap = {n: zf.read(n) for n in zf.namelist() if n.endswith((".xml", ".rels"))}

    slide_parts, (sw_pt, sh_pt) = _slide_paths_and_size(zmap)
    page_idx = int(info.get("page") or 1)
    if page_idx < 1 or page_idx > len(slide_parts):
        return _render_schematic_fallback_svg(info, slide_ref)

    sp_part = slide_parts[page_idx - 1]
    sl_root = ET.fromstring(zmap[sp_part])
    sp_tree = sl_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if sp_tree is None:
        return _render_schematic_fallback_svg(info, slide_ref)

    theme_info = extract_deck_theme_colors(zmap)
    raw_scheme = _extract_theme_colors(zmap)
    stage_bg = str(theme_info.get("stage_bg") or "#08142B")
    is_dark = bool(theme_info.get("is_dark_stage", True))
    sx = 960.0 / max(1.0, float(sw_pt))
    sy = 540.0 / max(1.0, float(sh_pt))
    slide_area = max(1.0, float(sw_pt) * float(sh_pt))

    default_stroke = "#38BDF8" if is_dark else "#2563EB"
    card_stroke = "#475569" if is_dark else "#CBD5E1"
    card_fill = "#0F223F" if is_dark else "#FFFFFF"
    txt_color = "#F8FAFC" if is_dark else "#0F172A"
    muted_color = "#94A3B8" if is_dark else "#475569"

    svg_nodes: list[str] = [
        f'<rect x="0" y="0" width="960" height="540" fill="{stage_bg}"/>',
    ]

    for ln, el, box in _iter_tree_world(sp_tree):
        bx, by, bw, bh = box
        if bw <= 1.0 or bh <= 1.0:
            continue
        x = round(bx * sx, 1)
        y = round(by * sy, 1)
        w = round(bw * sx, 1)
        h = round(bh * sy, 1)
        if x + w <= 0 or x >= 960 or y + h <= 0 or y >= 540:
            continue

        is_full_backdrop = (bw * bh) >= 0.78 * slide_area
        if ln == "sp":
            fill_info = _extract_shape_fill_info(el, raw_scheme)
            tx_body = el.find(f"{{{P_NS}}}txBody")
            tx_info = _extract_txbody_info(tx_body) if tx_body is not None else {"text": ""}
            raw_txt = _scrub_mid_dots(tx_info.get("text") or "")

            if is_full_backdrop and not raw_txt:
                fhex = fill_info.get("fill_hex")
                if fhex:
                    svg_nodes.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="#{fhex}" fill-opacity="0.72"/>')
                continue

            if not raw_txt:
                fhex = fill_info.get("fill_hex")
                fill_attr = f"#{fhex}" if fhex else card_fill
                f_op = "0.65" if fhex else "0.28"
                svg_nodes.append(
                    f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="4" '
                    f'fill="{fill_attr}" fill-opacity="{f_op}" stroke="{card_stroke}" stroke-width="1"/>'
                )
            else:
                orig_u = cjk_units(raw_txt)
                b_lo = round(max(1.0, orig_u * 0.72), 1)
                b_hi = round(max(1.5, orig_u * 1.06), 1)
                short_lbl = _short_svg_label(raw_txt, 14)
                budget_tag = f"[{b_lo:g}-{b_hi:g}u]"
                label_txt = saxutils.escape(f"{short_lbl} {budget_tag}")
                fhex = fill_info.get("fill_hex")
                box_fill = f"#{fhex}" if fhex else "none"
                box_f_op = "0.45" if fhex else "0"
                svg_nodes.append(
                    f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="3" '
                    f'fill="{box_fill}" fill-opacity="{box_f_op}" stroke="{default_stroke}" stroke-width="1" stroke-dasharray="3 2"/>'
                )
                tx_x = round(min(948.0, max(4.0, x + 4.0)), 1)
                tx_y = round(min(532.0, max(14.0, y + min(h * 0.65, 16.0))), 1)
                fsize = 11 if w >= 90 and h >= 18 else 9
                svg_nodes.append(
                    f'<text x="{tx_x}" y="{tx_y}" font-family="sans-serif" font-size="{fsize}" fill="{txt_color}">{label_txt}</text>'
                )

        elif ln == "pic":
            if is_full_backdrop:
                svg_nodes.append(
                    f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="{card_fill}" fill-opacity="0.18" stroke="{card_stroke}" stroke-width="0.8"/>'
                )
                continue
            svg_nodes.append(
                f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="4" '
                f'fill="{card_fill}" fill-opacity="0.35" stroke="{default_stroke}" stroke-width="1.3" stroke-dasharray="5 3"/>'
            )
            svg_nodes.append(
                f'<line x1="{x}" y1="{y}" x2="{round(x + w, 1)}" y2="{round(y + h, 1)}" stroke="{card_stroke}" stroke-width="0.8" stroke-opacity="0.65"/>'
            )
            svg_nodes.append(
                f'<line x1="{round(x + w, 1)}" y1="{y}" x2="{x}" y2="{round(y + h, 1)}" stroke="{card_stroke}" stroke-width="0.8" stroke-opacity="0.65"/>'
            )
            cx = round(x + w * 0.5, 1)
            cy = round(y + h * 0.5 + 4.0, 1)
            svg_nodes.append(
                f'<text x="{cx}" y="{cy}" text-anchor="middle" font-family="monospace" font-size="11" font-weight="700" fill="{default_stroke}">PIC</text>'
            )

        elif ln == "graphicFrame":
            is_chart = el.find(f".//{{{C_NS}}}chart") is not None
            tbl_el = el.find(f".//{{{A_NS}}}tbl")
            if is_chart:
                svg_nodes.append(
                    f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="6" '
                    f'fill="{card_fill}" fill-opacity="0.65" stroke="{default_stroke}" stroke-width="1.6"/>'
                )
                bar_w = max(8.0, w * 0.14)
                for bi, frac in enumerate((0.35, 0.62, 0.48, 0.78)):
                    bx_i = round(x + w * 0.14 + bi * (w * 0.20), 1)
                    bh_i = round(max(8.0, (h - 28.0) * frac), 1)
                    by_i = round(y + h - 10.0 - bh_i, 1)
                    svg_nodes.append(
                        f'<rect x="{bx_i}" y="{by_i}" width="{bar_w:.1f}" height="{bh_i}" rx="2" fill="{default_stroke}" fill-opacity="0.45"/>'
                    )
                svg_nodes.append(
                    f'<text x="{round(x + w * 0.5, 1)}" y="{round(y + 18.0, 1)}" text-anchor="middle" '
                    f'font-family="monospace" font-size="12" font-weight="700" fill="{default_stroke}">3D CHART</text>'
                )
            elif tbl_el is not None:
                svg_nodes.append(
                    f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="4" '
                    f'fill="{card_fill}" fill-opacity="0.65" stroke="{default_stroke}" stroke-width="1.5"/>'
                )
                rows_n = min(5, max(2, len(tbl_el.findall(f"{{{A_NS}}}tr"))))
                grid = tbl_el.find(f"{{{A_NS}}}tblGrid")
                cols_n = min(5, max(2, len(grid.findall(f"{{{A_NS}}}gridCol")) if grid is not None else 3))
                for ri in range(1, rows_n):
                    ly = round(y + h * (ri / float(rows_n)), 1)
                    svg_nodes.append(f'<line x1="{x}" y1="{ly}" x2="{round(x + w, 1)}" y2="{ly}" stroke="{card_stroke}" stroke-width="0.9"/>')
                for ci in range(1, cols_n):
                    lx = round(x + w * (ci / float(cols_n)), 1)
                    svg_nodes.append(f'<line x1="{lx}" y1="{y}" x2="{lx}" y2="{round(y + h, 1)}" stroke="{card_stroke}" stroke-width="0.9"/>')
                svg_nodes.append(
                    f'<text x="{round(x + w * 0.5, 1)}" y="{round(y + 18.0, 1)}" text-anchor="middle" '
                    f'font-family="monospace" font-size="12" font-weight="700" fill="{default_stroke}">TABLE</text>'
                )

    badge_txt = saxutils.escape(_scrub_mid_dots(f"{info.get('slide_ref') or slide_ref} | {sw_pt:.0f}x{sh_pt:.0f}pt"))
    svg_nodes.append(
        f'<rect x="708" y="6" width="244" height="20" rx="4" fill="{card_fill}" fill-opacity="0.85" stroke="{card_stroke}" stroke-width="0.8"/>'
    )
    svg_nodes.append(
        f'<text x="946" y="20" text-anchor="end" font-family="monospace" font-size="10" fill="{muted_color}">{badge_txt}</text>'
    )

    return (
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 540">'
        + "".join(svg_nodes)
        + "</svg>"
    )

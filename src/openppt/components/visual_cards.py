"""2x-supersampled declarative visual card renderers (Dashboard, Architecture, Workflow, Spotlight)."""
from __future__ import annotations

import io
import math
import os
from pathlib import Path
import re
from typing import Any

import numpy as np
from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

from ..ooxml.typography import resolve_font_path
from ..palettes import (
    Palette,
    best_text_on,
    clamp_hex,
    ensure_distinct_chart_series,
    get_palette,
    harmonious_text_color_on,
    mix_hex,
    wcag_contrast,
)
from ..vault.credentials import get_cache_root

_MIDDLE_DOT_RE = re.compile(r"\s*[\u00b7\u30fb\uff65]\s*")
_CLOSING_KINSOKU = set(",.;:!?)]}\u3001\u3002\uff0c\uff1b\uff1a\uff01\uff1f\uff09\u3011\u300b\u201d\u2019%")
_OPENING_KINSOKU = set("([{\uff08\u3010\u300a\u201c\u2018")
_ASCII_METRIC_RE = re.compile(r"^[0-9A-Za-z+\-.,/%$€¥xX:| ]+$")

_FONT_FILE_CACHE: dict[str, list[Path]] = {}
_PIL_FONT_CACHE: dict[tuple[str, int], ImageFont.FreeTypeFont] = {}
_NOTDEF_BYTES_CACHE: dict[str, bytes] = {}
_GLYPH_SUPPORT_CACHE: dict[tuple[str, str], bool] = {}


def sanitize_middle_dots(text: Any) -> str:
    """Replace any middle-dot separator with a clean ASCII pipe separator."""
    s = "" if text is None else str(text)
    cleaned = _MIDDLE_DOT_RE.sub(" | ", s)
    return re.sub(r" {2,}", " ", cleaned).strip()


def sanitize_props(value: Any) -> Any:
    """Recursively sanitize middle dots across nested dicts and lists."""
    if isinstance(value, str):
        return sanitize_middle_dots(value)
    if isinstance(value, list):
        return [sanitize_props(v) for v in value]
    if isinstance(value, tuple):
        return tuple(sanitize_props(v) for v in value)
    if isinstance(value, dict):
        return {k: sanitize_props(v) for k, v in value.items()}
    return value


def _normalize_mode(mode: str | None) -> str:
    low = str(mode or "flagship_3d").strip().lower()
    if low in ("scientific", "academic", "sci", "light"):
        return "scientific"
    return "flagship_3d"


DESIGN_WORLDS: tuple[str, ...] = (
    "cyber_3d",
    "clean_saas",
    "warm_consumer",
    "academic_editorial",
)

_DESIGN_WORLD_ALIASES: dict[str, str] = {
    "cyber": "cyber_3d",
    "cyber_3d": "cyber_3d",
    "flagship_3d": "cyber_3d",
    "3d": "cyber_3d",
    "dark": "cyber_3d",
    "saas": "clean_saas",
    "clean_saas": "clean_saas",
    "light_saas": "clean_saas",
    "modern_saas": "clean_saas",
    "warm": "warm_consumer",
    "warm_consumer": "warm_consumer",
    "consumer": "warm_consumer",
    "academic": "academic_editorial",
    "academic_editorial": "academic_editorial",
    "editorial": "academic_editorial",
    "scientific": "academic_editorial",
}


def resolve_design_world(
    style: str | None,
    mode: str | None,
    design_world: str | None = None,
) -> str:
    """Resolve visual card world into ``cyber_3d | clean_saas | warm_consumer | academic_editorial``."""
    if design_world:
        dw_key = str(design_world).strip().lower().replace("-", "_").replace(" ", "_")
        if dw_key in _DESIGN_WORLD_ALIASES:
            return _DESIGN_WORLD_ALIASES[dw_key]

    s = (style or "").strip().lower().replace("-", "_").replace(" ", "_")
    norm_mode = _normalize_mode(mode)
    if s == "warm_consumer" or "warm_consumer" in s:
        return "warm_consumer"
    if norm_mode == "scientific":
        return "academic_editorial"
    if s in ("cobalt_light", "emerald_fresh", "cobalt_executive"):
        return "clean_saas"
    if s in ("neon_blue", "emerald_cyber", "black_gold", "cyan_biotech", "violet_cyber", "crimson_red", "warm_heritage"):
        return "cyber_3d"

    pal = get_palette(s or None, mode=norm_mode)
    if pal.mode == "scientific":
        return "academic_editorial"
    if not pal.is_dark_stage:
        return "clean_saas"
    return "cyber_3d"


def _world_card_chrome(world: str) -> dict[str, Any]:
    """Return surface geometry and chrome flags tuned for ``world``."""
    if world == "clean_saas":
        return {
            "radius": 20,
            "border_w": 2,
            "shadow_alpha": 16,
            "use_glow": False,
            "use_hud": False,
            "use_sheen": False,
            "specular_alpha": 0,
            "show_grid": False,
            "top_bar_h": 6,
            "left_bar_w": 8,
        }
    if world == "warm_consumer":
        return {
            "radius": 28,
            "border_w": 2,
            "shadow_alpha": 14,
            "use_glow": False,
            "use_hud": False,
            "use_sheen": False,
            "specular_alpha": 0,
            "show_grid": False,
            "top_bar_h": 7,
            "left_bar_w": 9,
        }
    if world == "academic_editorial":
        return {
            "radius": 10,
            "border_w": 2,
            "shadow_alpha": 0,
            "use_glow": False,
            "use_hud": False,
            "use_sheen": False,
            "specular_alpha": 0,
            "show_grid": False,
            "top_bar_h": 4,
            "left_bar_w": 6,
        }
    return {
        "radius": 22,
        "border_w": 3,
        "shadow_alpha": 0,
        "use_glow": True,
        "use_hud": True,
        "use_sheen": True,
        "specular_alpha": 88,
        "show_grid": True,
        "top_bar_h": 8,
        "left_bar_w": 10,
    }


def _resolve_theme_palette(style: str | None, mode: str | None) -> tuple[Palette, str]:
    norm_mode = _normalize_mode(mode)
    raw_style = (style or "").strip()
    if not raw_style or raw_style.lower() == "auto":
        return get_palette(None, mode=norm_mode), norm_mode
    return get_palette(raw_style, mode=norm_mode), norm_mode


def _rgb(hex_val: str) -> tuple[int, int, int]:
    h = clamp_hex(hex_val)
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _rgba(hex_val: str, alpha: int = 255) -> tuple[int, int, int, int]:
    r, g, b = _rgb(hex_val)
    return (r, g, b, max(0, min(255, int(alpha))))


def _ensure_contrast(
    fg_hex: str,
    bg_hex: str,
    *,
    min_ratio: float = 4.5,
    light_hex: str = "FFFFFF",
    dark_hex: str = "0F172A",
) -> str:
    fg = clamp_hex(fg_hex)
    bg = clamp_hex(bg_hex)
    if wcag_contrast(fg, bg) >= min_ratio:
        return fg
    return best_text_on(bg, light_hex=light_hex, dark_hex=dark_hex)


def _muted_text_on(fg_hex: str, bg_hex: str, *, light_mode: bool) -> str:
    """Ensure muted body/caption ink stays crisp and passes >= 4.6 WCAG contrast."""
    return _ensure_contrast(
        fg_hex,
        bg_hex,
        min_ratio=4.6,
        light_hex="FFFFFF",
        dark_hex="334155" if light_mode else "CBD5E1",
    )


def _ensure_border_separation(
    border_hex: str,
    bg_hex: str,
    accent_hex: str | None = None,
    *,
    light_mode: bool = True,
    min_ratio: float = 1.38,
) -> str:
    """Ensure light/dark card borders maintain visible separation from stage/card backgrounds."""
    cand = clamp_hex(border_hex)
    bg = clamp_hex(bg_hex)
    if not light_mode:
        if wcag_contrast(cand, bg) >= min_ratio:
            return cand
        target = mix_hex(accent_hex or "94A3B8", "94A3B8", 0.50)
        for t in (0.20, 0.35, 0.50, 0.70, 0.85, 1.0):
            mixed = mix_hex(cand, target, t)
            if wcag_contrast(mixed, bg) >= min_ratio:
                return mixed
        return "94A3B8"

    def _ok(hx: str) -> bool:
        return wcag_contrast(hx, bg) >= min_ratio and wcag_contrast(hx, "FFFFFF") >= min_ratio

    if _ok(cand):
        return cand
    anchor = mix_hex(accent_hex or "475569", "475569", 0.65)
    for t in (0.15, 0.25, 0.35, 0.45, 0.60, 0.75, 0.90, 1.0):
        mixed = mix_hex(cand, anchor, t)
        if _ok(mixed):
            return mixed
    return "94A3B8"


def _safe_accent(hex_val: str, bg_hex: str, fallback_hex: str, *, min_ratio: float = 2.6) -> str:
    """Return hex_val if readable against bg_hex, otherwise fall back cleanly."""
    if wcag_contrast(clamp_hex(hex_val), clamp_hex(bg_hex)) >= min_ratio:
        return clamp_hex(hex_val)
    return clamp_hex(fallback_hex)


def _unpack_slot_box_pt(slot_box_pt: tuple[float, ...] | list[float] | None) -> tuple[float, float] | None:
    if slot_box_pt is None:
        return None
    if len(slot_box_pt) >= 4:
        return (max(1.0, float(slot_box_pt[2])), max(1.0, float(slot_box_pt[3])))
    if len(slot_box_pt) >= 2:
        return (max(1.0, float(slot_box_pt[0])), max(1.0, float(slot_box_pt[1])))
    return None


def resolve_visual_card_tier(
    slot_box_pt: tuple[float, float] | None,
    density_tier: str = "auto",
) -> str:
    """Resolve adaptive rendering tier ('micro', 'compact', or 'full') from slot size or override."""
    norm = str(density_tier or "auto").strip().lower()
    if norm in ("micro", "compact", "full"):
        return norm
    box = _unpack_slot_box_pt(slot_box_pt)
    if box is None:
        return "full"
    w_pt, h_pt = box
    if min(w_pt, h_pt) < 120.0 or (w_pt * h_pt) < 26000.0:
        return "micro"
    if min(w_pt, h_pt) < 185.0 or (w_pt * h_pt) < 52000.0:
        return "compact"
    return "full"


def _resolve_card_output_size(
    tier: str,
    size: tuple[int, int] | None,
    slot_box_pt: tuple[float, float] | None,
) -> tuple[int, int]:
    if size is not None:
        return (max(64, int(size[0])), max(64, int(size[1])))
    box = _unpack_slot_box_pt(slot_box_pt)
    if tier == "micro":
        if box is not None:
            w_pt, h_pt = box
            return (960, min(1800, max(520, round(960 * h_pt / max(40.0, w_pt)))))
        return (960, 600)
    if tier == "compact":
        if box is not None:
            w_pt, h_pt = box
            return (1080, min(1800, max(520, round(1080 * h_pt / max(40.0, w_pt)))))
        return (1080, 675)
    return (1600, 1000)


def _resolve_virtual_canvas(tier: str, out_size: tuple[int, int]) -> tuple[int, int, float]:
    """Return (sw, sh, font_mul) for the 2x supersampled virtual drawing surface."""
    scale = 2
    if tier == "compact":
        base_w = 1080
        base_h = min(1600, max(520, round(1080 * out_size[1] / max(1, out_size[0]))))
        return (base_w * scale, base_h * scale, 1.28)
    return (max(200, int(out_size[0]) * scale), max(200, int(out_size[1]) * scale), 1.0)


def _tpx(px: float, mul: float, *, cap: int | None = None) -> int:
    val = int(round(px * mul))
    if cap is not None:
        val = min(cap, val)
    return max(10, val)


def _trim_phrase(text: Any, max_chars: int = 24) -> str:
    s = re.sub(r"\s+", " ", sanitize_middle_dots(text)).strip()
    if not s or len(s) <= max_chars:
        return s
    parts = [p.strip() for p in re.split(r"[|;；。，,、]+", s) if p.strip()]
    if parts and len(parts[0]) <= max_chars:
        acc = parts[0]
        for seg in parts[1:]:
            cand = f"{acc} | {seg}"
            if len(cand) <= max_chars:
                acc = cand
            else:
                break
        if len(acc) >= min(6, max_chars // 2):
            return acc
    cut = s[: max(4, max_chars - 3)].rstrip()
    if " " in cut and cut.isascii():
        sp = cut.rsplit(" ", 1)[0].strip()
        if len(sp) >= 4:
            cut = sp
    return cut + "..."


def _compact_props_for_tier(comp_id: str, props: dict[str, Any]) -> dict[str, Any]:
    """Trim collections to <= 3 items and shorten verbose descriptions for compact tier."""
    cid = str(comp_id or "").strip().split(":", 1)[-1].lower()
    out = dict(props or {})
    if out.get("title"):
        out["title"] = _trim_phrase(out["title"], 26)
    if out.get("subtitle"):
        out["subtitle"] = _trim_phrase(out["subtitle"], 24)

    if cid == "ui_dashboard":
        if out.get("status_badge"):
            out["status_badge"] = _trim_phrase(out["status_badge"], 18)
        if out.get("chart_title"):
            out["chart_title"] = _trim_phrase(out["chart_title"], 20)
        if out.get("alerts_title"):
            out["alerts_title"] = _trim_phrase(out["alerts_title"], 18)
        if isinstance(out.get("kpis"), list):
            trimmed_kpis = []
            for k in out["kpis"][:3]:
                if isinstance(k, dict):
                    nk = dict(k)
                    if nk.get("label"):
                        nk["label"] = _trim_phrase(nk["label"], 14)
                    if nk.get("title"):
                        nk["title"] = _trim_phrase(nk["title"], 14)
                    if nk.get("delta"):
                        nk["delta"] = _trim_phrase(nk["delta"], 10)
                    trimmed_kpis.append(nk)
                else:
                    trimmed_kpis.append(k)
            out["kpis"] = trimmed_kpis
        if isinstance(out.get("points"), list) and len(out["points"]) > 6:
            pts = out["points"]
            idxs = sorted({round(i * (len(pts) - 1) / 5) for i in range(6)})
            out["points"] = [pts[i] for i in idxs]
        if isinstance(out.get("alerts"), list):
            trimmed_alerts = []
            for al in out["alerts"][:3]:
                if isinstance(al, dict):
                    na = dict(al)
                    if na.get("title"):
                        na["title"] = _trim_phrase(na["title"], 24)
                    if na.get("meta"):
                        na["meta"] = _trim_phrase(na["meta"], 16)
                    trimmed_alerts.append(na)
                else:
                    trimmed_alerts.append(_trim_phrase(al, 24))
            out["alerts"] = trimmed_alerts
    elif cid == "arch_blueprint":
        if isinstance(out.get("layers"), list):
            trimmed_layers = []
            for ly in out["layers"][:3]:
                if isinstance(ly, dict):
                    nl = dict(ly)
                    if nl.get("name"):
                        nl["name"] = _trim_phrase(nl["name"], 14)
                    raw_nodes = nl.get("nodes") or nl.get("items") or nl.get("modules")
                    if isinstance(raw_nodes, list):
                        t_nodes = []
                        for nd in raw_nodes[:3]:
                            if isinstance(nd, dict):
                                nnd = dict(nd)
                                for k in ("title", "name", "label"):
                                    if nnd.get(k):
                                        nnd[k] = _trim_phrase(nnd[k], 14)
                                for dk in ("detail", "desc"):
                                    if nnd.get(dk):
                                        nnd[dk] = _trim_phrase(nnd[dk], 16)
                                t_nodes.append(nnd)
                            else:
                                t_nodes.append(_trim_phrase(nd, 14))
                        if "nodes" in nl:
                            nl["nodes"] = t_nodes
                        elif "items" in nl:
                            nl["items"] = t_nodes
                        else:
                            nl["modules"] = t_nodes
                    trimmed_layers.append(nl)
                else:
                    trimmed_layers.append(_trim_phrase(ly, 16))
            out["layers"] = trimmed_layers
        if isinstance(out.get("side_pillar"), dict):
            np_p = dict(out["side_pillar"])
            if np_p.get("title"):
                np_p["title"] = _trim_phrase(np_p["title"], 14)
            if isinstance(np_p.get("items"), list):
                np_p["items"] = [_trim_phrase(it, 16) for it in np_p["items"][:3]]
            out["side_pillar"] = np_p
    elif cid == "workflow_loop":
        if out.get("loop_label"):
            out["loop_label"] = _trim_phrase(out["loop_label"], 24)
        key = "steps" if isinstance(out.get("steps"), list) else ("stages" if isinstance(out.get("stages"), list) else None)
        if key:
            trimmed_steps = []
            for st in out[key][:3]:
                if isinstance(st, dict):
                    ns = dict(st)
                    for tk in ("title", "name"):
                        if ns.get(tk):
                            ns[tk] = _trim_phrase(ns[tk], 14)
                    for dk in ("detail", "desc", "body"):
                        if ns.get(dk):
                            ns[dk] = _trim_phrase(ns[dk], 22)
                    for mk in ("metric", "value"):
                        if ns.get(mk):
                            ns[mk] = _trim_phrase(ns[mk], 14)
                    trimmed_steps.append(ns)
                else:
                    trimmed_steps.append(_trim_phrase(st, 16))
            out["steps"] = trimmed_steps
    elif cid == "metric_spotlight":
        if out.get("center_badge"):
            out["center_badge"] = _trim_phrase(out["center_badge"], 18)
        if out.get("center_label"):
            out["center_label"] = _trim_phrase(out["center_label"], 18)
        if isinstance(out.get("satellites"), list):
            trimmed_sats = []
            for sat in out["satellites"][:3]:
                if isinstance(sat, dict):
                    nsa = dict(sat)
                    for tk in ("title", "label"):
                        if nsa.get(tk):
                            nsa[tk] = _trim_phrase(nsa[tk], 14)
                    for vk in ("value", "metric"):
                        if nsa.get(vk):
                            nsa[vk] = _trim_phrase(nsa[vk], 16)
                    for dk in ("detail", "desc"):
                        if nsa.get(dk):
                            nsa[dk] = _trim_phrase(nsa[dk], 20)
                    trimmed_sats.append(nsa)
                else:
                    trimmed_sats.append(_trim_phrase(sat, 16))
            out["satellites"] = trimmed_sats
    return out


def _extract_hero_summary_for_micro(comp_id: str, props: dict[str, Any]) -> dict[str, Any]:
    """Extract concise eyebrow pill, giant hero metric/label, and <= 2 summary chips for micro cards."""
    cid = str(comp_id or "").strip().split(":", 1)[-1].lower()
    clean = sanitize_props(dict(props or {}))

    eyebrow = ""
    primary_value = ""
    tags: list[str] = []

    def _add_tag(raw: Any, max_len: int = 16) -> None:
        txt = _trim_phrase(raw, max_len)
        if txt and txt not in tags and txt != primary_value and len(tags) < 2:
            tags.append(txt)

    if cid == "metric_spotlight":
        eyebrow = _trim_phrase(clean.get("center_badge") or clean.get("title") or "CORE METRIC", 20)
        primary_value = _trim_phrase(
            clean.get("center_value") or clean.get("value") or "",
            16,
        )
        sats = clean.get("satellites") if isinstance(clean.get("satellites"), list) else []
        if not primary_value and sats and isinstance(sats[0], dict):
            primary_value = _trim_phrase(sats[0].get("value") or sats[0].get("metric") or "", 16)
        if not primary_value:
            primary_value = "99.4%"
        _add_tag(clean.get("center_label") or clean.get("caption") or clean.get("title"), 18)
        for sat in sats:
            if len(tags) >= 2:
                break
            if isinstance(sat, dict):
                st_t = str(sat.get("title") or sat.get("label") or "").strip()
                st_v = str(sat.get("value") or sat.get("metric") or "").strip()
                _add_tag(f"{st_t} {st_v}".strip() if st_t and st_v else (st_v or st_t), 18)
            else:
                _add_tag(sat, 18)
    elif cid == "ui_dashboard":
        kpis = clean.get("kpis") if isinstance(clean.get("kpis"), list) else []
        eyebrow = _trim_phrase(clean.get("title") or clean.get("status_badge") or "LIVE METRIC", 20)
        first_kpi = kpis[0] if kpis and isinstance(kpis[0], dict) else None
        if first_kpi:
            primary_value = _trim_phrase(first_kpi.get("value") or first_kpi.get("metric") or "", 16)
            lbl = str(first_kpi.get("label") or first_kpi.get("title") or first_kpi.get("name") or "").strip()
            delta = str(first_kpi.get("delta") or first_kpi.get("change") or "").strip()
            _add_tag(f"{lbl} {delta}".strip() if lbl else delta, 18)
            if len(kpis) >= 2 and isinstance(kpis[1], dict):
                k2 = kpis[1]
                l2 = str(k2.get("label") or k2.get("title") or k2.get("name") or "").strip()
                v2 = str(k2.get("value") or k2.get("metric") or "").strip()
                _add_tag(f"{l2} {v2}".strip() if l2 and v2 else (v2 or l2), 18)
            elif delta and lbl:
                _add_tag(delta, 14)
        if not primary_value:
            pts = clean.get("points") if isinstance(clean.get("points"), list) else []
            vals = [_coerce_float(p.get("value", 0.0) if isinstance(p, dict) else p, 0.0) for p in pts]
            primary_value = _format_axis_num(max(vals)) if vals else _trim_phrase(clean.get("value") or "99.8%", 16)
            _add_tag(clean.get("chart_title") or clean.get("series_label") or "实时监控", 18)
    elif cid == "arch_blueprint":
        eyebrow = _trim_phrase(clean.get("title") or "ARCHITECTURE", 20)
        layers = clean.get("layers") if isinstance(clean.get("layers"), list) else []
        first_node = ""
        layer_names: list[str] = []
        for ly in layers:
            if isinstance(ly, dict):
                lname = str(ly.get("name") or ly.get("label") or ly.get("title") or "").strip()
                if lname:
                    layer_names.append(lname)
                if not first_node:
                    nds = ly.get("nodes") or ly.get("items") or ly.get("modules") or []
                    if isinstance(nds, list) and nds:
                        nd0 = nds[0]
                        first_node = str(nd0.get("title") or nd0.get("name") or nd0.get("label") or "") if isinstance(nd0, dict) else str(nd0)
            elif not first_node:
                first_node = str(ly)
        primary_value = _trim_phrase(first_node or (layer_names[0] if layer_names else "核心架构"), 14)
        for ln in layer_names:
            _add_tag(ln, 16)
        pillar = clean.get("side_pillar") if isinstance(clean.get("side_pillar"), dict) else None
        if len(tags) < 2 and pillar and pillar.get("title"):
            _add_tag(pillar.get("title"), 16)
    else:  # workflow_loop and general fallback
        eyebrow = _trim_phrase(clean.get("title") or "WORKFLOW LOOP", 20)
        steps = clean.get("steps") if isinstance(clean.get("steps"), list) else (
            clean.get("stages") if isinstance(clean.get("stages"), list) else []
        )
        metrics: list[str] = []
        step_titles: list[str] = []
        for st in steps:
            if isinstance(st, dict):
                mv = str(st.get("metric") or st.get("value") or "").strip()
                tv = str(st.get("title") or st.get("name") or "").strip()
                if mv:
                    metrics.append(mv)
                if tv:
                    step_titles.append(tv)
            else:
                step_titles.append(str(st))
        primary_value = _trim_phrase(
            metrics[0] if metrics else (clean.get("center_value") or clean.get("value") or (step_titles[0] if step_titles else "闭环协同")),
            14,
        )
        for tv in step_titles:
            _add_tag(tv, 16)
        if len(tags) < 2 and clean.get("loop_label"):
            _add_tag(clean.get("loop_label"), 18)

    if not eyebrow:
        eyebrow = "KEY METRIC"
    if not primary_value:
        primary_value = "--"
    return {
        "eyebrow": eyebrow,
        "primary_value": primary_value,
        "tags": tags[:2],
        "light_surface": clean.get("light_surface"),
        "design_world": clean.get("design_world"),
    }


def _render_micro_summary_card(
    comp_id: str,
    props: dict[str, Any],
    palette: Palette,
    size: tuple[int, int],
    *,
    design_world: str | None = None,
    light_surface: bool | None = None,
) -> bytes:
    """Render an ultra-clean high-DPI micro summary card with giant hero typography and <= 2 chips."""
    cid = str(comp_id or "").strip().split(":", 1)[-1].lower()
    summary = _extract_hero_summary_for_micro(cid, props or {})
    world = resolve_design_world(palette.name, palette.mode, design_world or summary.get("design_world"))
    chrome = _world_card_chrome(world)
    if cid == "ui_dashboard":
        if light_surface is not None:
            use_light = bool(light_surface)
        elif summary.get("light_surface") is not None and world == "cyber_3d":
            use_light = bool(summary.get("light_surface"))
        else:
            use_light = (world != "cyber_3d") or (not palette.is_dark_stage)
    else:
        use_light = (world != "cyber_3d") or (not palette.is_dark_stage)
    is_cyber = (world == "cyber_3d") and (not use_light)

    out_w, out_h = max(64, int(size[0])), max(64, int(size[1]))
    base_w = max(960, out_w)
    base_h = max(520, round(base_w * out_h / max(1, out_w)))
    scale = 2
    sw, sh = base_w * scale, base_h * scale
    u = sw / 1920.0  # 1.0 when base_w == 960 (so 2 * u px on canvas == 1px in 960-space)

    canvas = Image.new("RGB", (sw, sh), (255, 255, 255))
    _draw_backdrop(
        canvas,
        palette,
        light_mode=use_light,
        show_grid=chrome["show_grid"],
        radial_center=(sw * 0.50, sh * 0.48) if is_cyber else None,
        design_world=world,
    )

    eff_stage = "F8FAFC" if (use_light and palette.is_dark_stage) else palette.stage_bg
    eff_stage_alt = "EEF2F6" if (use_light and palette.is_dark_stage) else palette.stage_bg_alt
    card_top = "FFFFFF" if use_light else mix_hex(palette.card_bg, palette.stage_bg_alt, 0.28)
    card_bot = (
        "FFFFFF"
        if world == "academic_editorial"
        else (mix_hex("F8FAFC", eff_stage_alt, 0.55) if use_light else mix_hex(palette.card_bg, palette.dark, 0.35))
    )
    pri_c = _safe_accent(palette.primary, card_top, "1D4ED8", min_ratio=3.2) if use_light else palette.accent
    acc_c = _safe_accent(palette.accent, card_top, pri_c, min_ratio=2.8) if use_light else palette.highlight
    raw_bd = "CBD5E1" if (use_light and palette.is_dark_stage) else palette.card_border
    card_bd = _ensure_border_separation(
        raw_bd if is_cyber is False else mix_hex(raw_bd, pri_c, 0.45),
        eff_stage,
        accent_hex=pri_c,
        light_mode=use_light,
        min_ratio=1.38,
    )

    mx = int(sw * 0.045)
    my = int(sh * 0.050)
    cx0, cy0, cx1, cy1 = mx, my, sw - mx, sh - my
    cw = cx1 - cx0
    ch = cy1 - cy0
    _draw_elevated_card(
        canvas,
        (cx0, cy0, cx1, cy1),
        fill_top=_rgba(card_top, 252 if use_light else 238),
        fill_bot=_rgba(card_bot, 252 if use_light else 226),
        border_color=_rgba(card_bd, 235),
        border_w=max(2, chrome["border_w"]),
        radius=max(12, chrome["radius"]),
        shadow_alpha=chrome["shadow_alpha"],
        glow_color=pri_c if is_cyber else None,
        glow_alpha=46,
        top_bar=(_rgba(pri_c, 255), _rgba(acc_c, 255), max(8, round(10 * u))),
        specular_alpha=chrome["specular_alpha"] if is_cyber else 0,
        hud_brackets=(_rgba(pri_c, 125), 18.0 * u) if (is_cyber and chrome["use_hud"]) else None,
        glass_sheen=is_cyber and chrome["use_sheen"],
    )
    draw = ImageDraw.Draw(canvas, "RGBA")
    inner_pad = int(cw * 0.070)
    inner_w = max(120.0, cw - inner_pad * 2)
    center_x = (cx0 + cx1) * 0.5

    # 1. Bold top eyebrow pill (>= 36px in 960-space -> >= 72px on 2x canvas)
    eyebrow_min_px = max(72, round(36 * scale * u))
    eyebrow_start_px = max(eyebrow_min_px, round(44 * scale * u))
    eb_txt, eb_font, _ = _fit_single_line(
        summary["eyebrow"],
        inner_w * 0.92,
        eyebrow_start_px,
        eyebrow_min_px,
        role="bold",
    )
    eb_bg = mix_hex(card_top, pri_c, 0.13 if use_light else 0.28)
    eb_fg = _ensure_contrast(pri_c if use_light else "FFFFFF", eb_bg, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
    eb_bd = _ensure_border_separation(pri_c, eb_bg, light_mode=use_light, min_ratio=1.35)
    eb_h = max(round(58 * scale * u), _text_ink_box(eb_font, eb_txt)[3] - _text_ink_box(eb_font, eb_txt)[1] + 28 * u)
    eb_y = cy0 + int(ch * 0.095)
    eb_box = _draw_pill_badge(
        draw,
        center_x,
        eb_y,
        eb_txt,
        font=eb_font,
        bg_rgba=_rgba(eb_bg, 255),
        fg_rgba=_rgba(eb_fg, 255),
        border_rgba=_rgba(eb_bd, 165),
        pad_x=28 * u,
        height=eb_h,
        align="center",
        dot_rgba=_rgba(acc_c, 255),
    )

    # 2. Up to 2 short bold summary chips at bottom (>= 30px in 960-space -> >= 60px on 2x canvas)
    tags: list[str] = list(summary.get("tags") or [])[:2]
    chip_min_px = max(60, round(30 * scale * u))
    chip_start_px = max(chip_min_px, round(35 * scale * u))
    chip_h = round(50 * scale * u)
    chip_gap = round(20 * u)
    chips_top_y = cy1 - int(ch * 0.10) - chip_h

    if tags:
        # Check whether 2 tags fit side-by-side comfortably at >= 30px; otherwise stack
        fitted_chips: list[tuple[str, Any, float]] = []
        side_budget = (inner_w - chip_gap * max(0, len(tags) - 1)) / len(tags)
        can_side_by_side = True
        for tg in tags:
            tf_txt, tf_font, _ = _fit_single_line(tg, side_budget * 0.90, chip_start_px, chip_min_px, role="bold")
            pw = max(chip_h, (_text_ink_box(tf_font, tf_txt)[2] - _text_ink_box(tf_font, tf_txt)[0]) + 44 * u)
            if pw > side_budget:
                can_side_by_side = False
            fitted_chips.append((tf_txt, tf_font, pw))

        if can_side_by_side or len(tags) == 1 or ch < round(580 * scale * u):
            if not can_side_by_side and len(tags) == 2:
                fitted_chips = []
                for tg in tags:
                    tf_txt, tf_font, _ = _fit_single_line(tg, max(80.0, side_budget - 36 * u), chip_start_px, chip_min_px, role="bold")
                    pw = max(chip_h, (_text_ink_box(tf_font, tf_txt)[2] - _text_ink_box(tf_font, tf_txt)[0]) + 44 * u)
                    fitted_chips.append((tf_txt, tf_font, pw))
            total_cw = sum(c[2] for c in fitted_chips) + chip_gap * max(0, len(fitted_chips) - 1)
            cur_x = center_x - total_cw * 0.5
            for idx, (c_txt, c_font, c_pw) in enumerate(fitted_chips):
                c_clr = pri_c if idx == 0 else acc_c
                c_bg = mix_hex(card_top, c_clr, 0.11 if use_light else 0.24)
                c_fg = _ensure_contrast(
                    ("0F172A" if palette.is_dark_stage else palette.text_main) if use_light else "FFFFFF",
                    c_bg,
                    min_ratio=4.6,
                    light_hex="FFFFFF",
                    dark_hex="0F172A",
                )
                c_bd = _ensure_border_separation(c_clr, c_bg, light_mode=use_light, min_ratio=1.35)
                _draw_pill_badge(
                    draw,
                    cur_x,
                    chips_top_y,
                    c_txt,
                    font=c_font,
                    bg_rgba=_rgba(c_bg, 255),
                    fg_rgba=_rgba(c_fg, 255),
                    border_rgba=_rgba(c_bd, 150),
                    pad_x=22 * u,
                    height=chip_h,
                    align="left",
                )
                cur_x += c_pw + chip_gap
        else:
            stack_gap = round(14 * u)
            row_h = chip_h
            chips_top_y = cy1 - int(ch * 0.08) - (row_h * 2 + stack_gap)
            for idx, tg in enumerate(tags):
                c_txt, c_font, _ = _fit_single_line(tg, inner_w * 0.88, chip_start_px, chip_min_px, role="bold")
                c_clr = pri_c if idx == 0 else acc_c
                c_bg = mix_hex(card_top, c_clr, 0.11 if use_light else 0.24)
                c_fg = _ensure_contrast(
                    ("0F172A" if palette.is_dark_stage else palette.text_main) if use_light else "FFFFFF",
                    c_bg,
                    min_ratio=4.6,
                    light_hex="FFFFFF",
                    dark_hex="0F172A",
                )
                c_bd = _ensure_border_separation(c_clr, c_bg, light_mode=use_light, min_ratio=1.35)
                _draw_pill_badge(
                    draw,
                    center_x,
                    chips_top_y + idx * (row_h + stack_gap),
                    c_txt,
                    font=c_font,
                    bg_rgba=_rgba(c_bg, 255),
                    fg_rgba=_rgba(c_fg, 255),
                    border_rgba=_rgba(c_bd, 150),
                    pad_x=24 * u,
                    height=row_h,
                    align="center",
                )

    # 3. Clean gradient accent bar separating hero value and bottom chips
    bar_w = max(120, int(inner_w * 0.42))
    bar_h = max(6, round(8 * u))
    bar_y = (chips_top_y - round(26 * u) - bar_h) if tags else int(cy1 - ch * 0.14)
    bar_x = int(center_x - bar_w * 0.5)
    bar_grad = _make_linear_gradient(bar_w, bar_h, _rgba(pri_c, 235), _rgba(acc_c, 235), horizontal=True)
    bar_mask = Image.new("L", (bar_w, bar_h), 0)
    ImageDraw.Draw(bar_mask).rounded_rectangle((0, 0, bar_w - 1, bar_h - 1), radius=bar_h // 2, fill=255)
    _apply_mask_and_composite(canvas, bar_grad, bar_mask, dest=(bar_x, bar_y))
    draw = ImageDraw.Draw(canvas, "RGBA")

    # 4. Giant hero metric / primary label (>= 88px in 960-space -> >= 176px on 2x canvas)
    hero_min_px = max(176, round(88 * scale * u))
    hero_start_px = max(hero_min_px, round(132 * scale * u))
    val_txt, val_font, _ = _fit_single_line(
        summary["primary_value"],
        inner_w * 0.94,
        hero_start_px,
        hero_min_px,
        role="metric",
    )
    val_clr_cand = (
        ("0F172A" if palette.is_dark_stage else palette.text_main)
        if use_light
        else "FFFFFF"
    )
    val_clr = _ensure_contrast(val_clr_cand, card_top, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
    hero_top = eb_box[3] + round(14 * u)
    hero_bot = bar_y - round(14 * u)
    hero_cy = (hero_top + hero_bot) * 0.5
    _draw_optical_text(draw, center_x, hero_cy, val_txt, font=val_font, fill=_rgba(val_clr, 255), align="center")

    return _finalize_png(canvas, (out_w, out_h))


# ---------------------------------------------------------------------------
# Font Resolution & CJK-Safe Typography Engine
# ---------------------------------------------------------------------------

def _font_search_dirs() -> list[Path]:
    dirs: list[Path] = []
    seen: set[Path] = set()
    candidates: list[Path] = []
    try:
        cache_root = get_cache_root()
        candidates.extend((cache_root / "ms_cool" / "fonts", cache_root / "hf_scientific" / "fonts"))
    except Exception:
        pass
    pkg_cache = Path(__file__).resolve().parents[4] / ".cache" / "openppt"
    candidates.extend((pkg_cache / "ms_cool" / "fonts", pkg_cache / "hf_scientific" / "fonts"))
    if os.name == "nt":
        local_app = os.environ.get("LOCALAPPDATA", "")
        if local_app:
            candidates.append(Path(local_app) / "Microsoft" / "Windows" / "Fonts")
        windir = os.environ.get("WINDIR") or r"C:\Windows"
        candidates.append(Path(windir) / "Fonts")
    else:
        candidates.extend(
            (Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path.home() / ".local/share/fonts")
        )
    for folder in candidates:
        if folder.is_dir():
            resolved = folder.resolve()
            if resolved not in seen:
                seen.add(resolved)
                dirs.append(resolved)
    return dirs


def _role_font_filenames(role: str) -> tuple[str, ...]:
    if role == "display":
        return (
            "HarmonyOS_SansSC_Bold.ttf",
            "OPPOSans-B.ttf",
            "YouSheBiaoTiHei.ttf",
            "SourceHanSansCN-Bold.otf",
            "Alibaba-PuHuiTi-B.ttf",
            "msyhbd.ttc",
            "msyh.ttc",
            "bahnschrift.ttf",
            "segoeuib.ttf",
            "arialbd.ttf",
        )
    if role == "metric":
        return (
            "HarmonyOS_SansSC_Black.ttf",
            "OPPOSans-H.ttf",
            "HarmonyOS_SansSC_Bold.ttf",
            "OPPOSans-B.ttf",
            "bahnschrift.ttf",
            "BebasNeue-Regular.ttf",
            "Roboto-Bold.ttf",
            "msyhbd.ttc",
            "arialbd.ttf",
        )
    if role == "bold":
        return (
            "HarmonyOS_SansSC_Bold.ttf",
            "OPPOSans-B.ttf",
            "SourceHanSansCN-Bold.otf",
            "Alibaba-PuHuiTi-B.ttf",
            "YouSheBiaoTiHei.ttf",
            "msyhbd.ttc",
            "msyh.ttc",
            "segoeuib.ttf",
            "arialbd.ttf",
        )
    if role == "medium":
        return (
            "HarmonyOS_SansSC_Medium.ttf",
            "OPPOSans-M.ttf",
            "HarmonyOS_SansSC_Regular.ttf",
            "Alibaba-PuHuiTi-M.ttf",
            "SourceHanSansCN-Medium.otf",
            "msyh.ttc",
            "segoeui.ttf",
            "arial.ttf",
        )
    return (
        "HarmonyOS_SansSC_Regular.ttf",
        "OPPOSans-R.ttf",
        "SourceHanSansCN-Regular.otf",
        "Alibaba-PuHuiTi-R.ttf",
        "HarmonyOS_SansSC_Medium.ttf",
        "msyh.ttc",
        "segoeui.ttf",
        "arial.ttf",
    )


def _discover_role_fonts(role: str) -> list[Path]:
    if role in _FONT_FILE_CACHE:
        return _FONT_FILE_CACHE[role]
    dirs = _font_search_dirs()
    names = _role_font_filenames(role)
    found: list[Path] = []
    seen: set[Path] = set()
    for fname in names:
        for folder in dirs:
            cand = folder / fname
            if cand.is_file():
                res = cand.resolve()
                if res not in seen:
                    seen.add(res)
                    found.append(res)
    family_fallbacks = (
        ("HarmonyOS Sans SC", True),
        ("OPPOSans B", True),
        ("Source Han Sans CN", True),
        ("Microsoft YaHei", "bold" in role or role in ("display", "metric")),
        ("Bahnschrift", True),
    )
    for fam, is_b in family_fallbacks:
        p = resolve_font_path(fam, bold=is_b)
        if p and p.is_file():
            res = p.resolve()
            if res not in seen:
                seen.add(res)
                found.append(res)
    _FONT_FILE_CACHE[role] = found
    return found


def _load_font_px(path: Path, px: int) -> ImageFont.FreeTypeFont | None:
    key = (str(path), int(px))
    if key in _PIL_FONT_CACHE:
        return _PIL_FONT_CACHE[key]
    try:
        font = ImageFont.truetype(str(path), size=max(8, int(px)))
        _PIL_FONT_CACHE[key] = font
        return font
    except OSError:
        return None


def _font_supports_text(path: Path, font: ImageFont.FreeTypeFont, text: str) -> bool:
    if not text:
        return True
    p_key = str(path)
    probe = _load_font_px(path, 24)
    if probe is None:
        return False
    notdef_bytes = _NOTDEF_BYTES_CACHE.get(p_key)
    if notdef_bytes is None:
        notdef_bytes = bytes(probe.getmask("\uffff"))
        _NOTDEF_BYTES_CACHE[p_key] = notdef_bytes
    for ch in set(text):
        if ch.isspace():
            continue
        ck = (p_key, ch)
        ok = _GLYPH_SUPPORT_CACHE.get(ck)
        if ok is None:
            ok = bytes(probe.getmask(ch)) != notdef_bytes
            _GLYPH_SUPPORT_CACHE[ck] = ok
        if not ok:
            return False
    return True


def _pick_font(text: str, px: int, role: str = "regular") -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    eff_role = role
    if role == "metric" and text and not _ASCII_METRIC_RE.match(text):
        eff_role = "bold"
    cands = list(_discover_role_fonts(eff_role))
    if eff_role != "bold":
        for p in _discover_role_fonts("bold"):
            if p not in cands:
                cands.append(p)
    first_loaded: ImageFont.FreeTypeFont | None = None
    for p in cands:
        font = _load_font_px(p, px)
        if font is None:
            continue
        if first_loaded is None:
            first_loaded = font
        if _font_supports_text(p, font, text):
            return font
    return first_loaded or ImageFont.load_default()


def _text_w(font: ImageFont.FreeTypeFont | ImageFont.ImageFont, text: str) -> float:
    if not text:
        return 0.0
    try:
        return float(font.getlength(text))
    except Exception:
        bbox = font.getbbox(text)
        return float(bbox[2] - bbox[0])


def _text_ink_box(font: ImageFont.FreeTypeFont | ImageFont.ImageFont, text: str) -> tuple[float, float, float, float]:
    """Return actual ink (left, top, right, bottom) relative to anchor='lt' at (0, 0)."""
    if not text:
        return (0.0, 0.0, 0.0, 0.0)
    try:
        bx0, by0, bx1, by1 = font.getbbox(text, anchor="lt")
        return (float(bx0), float(by0), float(bx1), float(by1))
    except Exception:
        bx0, by0, bx1, by1 = font.getbbox(text)
        return (float(bx0), float(by0), float(bx1), float(by1))


def _draw_optical_text(
    draw: ImageDraw.ImageDraw,
    x: float,
    cy: float,
    text: str,
    *,
    font: ImageFont.FreeTypeFont | ImageFont.ImageFont,
    fill: tuple[int, ...],
    align: str = "left",
) -> None:
    """Draw single-line text optically centered vertically around `cy` using true glyph ink bounds."""
    if not text:
        return
    bx0, by0, bx1, by1 = _text_ink_box(font, text)
    ink_cy = (by0 + by1) * 0.5
    ink_w = max(0.0, bx1 - bx0)
    if align == "center":
        tx = x - (bx0 + bx1) * 0.5
    elif align == "right":
        tx = x - bx1
    else:
        tx = x - bx0
    _ = ink_w
    draw.text((tx, cy - ink_cy), text, font=font, fill=fill, anchor="lt")


def _ellipsize(text: str, font: ImageFont.FreeTypeFont | ImageFont.ImageFont, max_w: float) -> str:
    s = (text or "").strip()
    if not s or _text_w(font, s) <= max_w:
        return s
    ell = "..."
    if _text_w(font, ell) > max_w:
        return ""
    lo, hi = 0, len(s)
    best = ell
    while lo <= hi:
        mid = (lo + hi) // 2
        cand = s[:mid].rstrip() + ell
        if _text_w(font, cand) <= max_w:
            best = cand
            lo = mid + 1
        else:
            hi = mid - 1
    return best


def _wrap_text(text: str, font: ImageFont.FreeTypeFont | ImageFont.ImageFont, max_w: float) -> list[str]:
    clean = sanitize_middle_dots(text)
    if not clean:
        return [""]
    lines: list[str] = []
    for para in clean.split("\n"):
        p = para.strip()
        if not p:
            continue
        cur = ""
        i = 0
        while i < len(p):
            ch = p[i]
            if ch.isascii() and ch.isalnum():
                j = i
                while j < len(p) and (p[j].isascii() and (p[j].isalnum() or p[j] in "._-/+%:")):
                    j += 1
                tok = p[i:j]
                if cur and _text_w(font, cur + tok) <= max_w:
                    cur += tok
                elif not cur and _text_w(font, tok) <= max_w:
                    cur = tok
                elif cur and _text_w(font, tok) <= max_w:
                    lines.append(cur.rstrip())
                    cur = tok
                else:
                    for sub_ch in tok:
                        if cur and _text_w(font, cur + sub_ch) > max_w:
                            lines.append(cur.rstrip())
                            cur = sub_ch
                        else:
                            cur += sub_ch
                i = j
                continue
            if cur and _text_w(font, cur + ch) > max_w:
                if ch in _CLOSING_KINSOKU and len(cur) > 1:
                    lines.append(cur[:-1].rstrip())
                    cur = cur[-1:] + ch
                elif cur[-1:] in _OPENING_KINSOKU and len(cur) > 1:
                    lines.append(cur[:-1].rstrip())
                    cur = cur[-1:] + ch
                else:
                    lines.append(cur.rstrip())
                    cur = "" if ch == " " else ch
            else:
                if cur or ch != " ":
                    cur += ch
            i += 1
        if cur.strip():
            lines.append(cur.rstrip())
    return lines or [""]


def _fit_single_line(
    text: str,
    max_w: float,
    start_px: int,
    min_px: int,
    *,
    role: str = "bold",
) -> tuple[str, ImageFont.FreeTypeFont | ImageFont.ImageFont, int]:
    clean = sanitize_middle_dots(text).replace("\n", " ")
    max_w = max(24.0, float(max_w))
    px = int(start_px)
    while px >= min_px:
        font = _pick_font(clean, px, role=role)
        if _text_w(font, clean) <= max_w:
            return clean, font, px
        px -= 2
    font = _pick_font(clean, min_px, role=role)
    return _ellipsize(clean, font, max_w), font, min_px


def _fit_multiline(
    text: str,
    max_w: float,
    max_h: float,
    start_px: int,
    min_px: int,
    *,
    role: str = "regular",
    line_spacing: float = 1.28,
) -> tuple[list[str], ImageFont.FreeTypeFont | ImageFont.ImageFont, int, float]:
    clean = sanitize_middle_dots(text)
    max_w = max(32.0, float(max_w))
    max_h = max(20.0, float(max_h))
    px = int(start_px)
    while px >= min_px:
        font = _pick_font(clean, px, role=role)
        lines = _wrap_text(clean, font, max_w)
        line_h = px * line_spacing
        if len(lines) * line_h <= max_h and all(_text_w(font, ln) <= max_w + 1.0 for ln in lines):
            if not (len(lines) >= 2 and len(lines[-1].strip()) <= 1 and px - 2 >= min_px):
                return lines, font, px, line_h
        px -= 2
    font = _pick_font(clean, min_px, role=role)
    line_h = min_px * line_spacing
    max_lines = max(1, int(max_h // line_h))
    lines = _wrap_text(clean, font, max_w)
    if len(lines) > max_lines:
        kept = lines[:max_lines]
        tail = " ".join(lines[max_lines - 1 :])
        kept[-1] = _ellipsize(tail, font, max_w)
        lines = kept
    lines = [_ellipsize(ln, font, max_w) if _text_w(font, ln) > max_w else ln for ln in lines]
    return lines, font, min_px, line_h


def _draw_lines(
    draw: ImageDraw.ImageDraw,
    x: float,
    y: float,
    lines: list[str],
    font: ImageFont.FreeTypeFont | ImageFont.ImageFont,
    line_h: float,
    fill: tuple[int, ...],
    *,
    align: str = "left",
    box_w: float = 0.0,
) -> None:
    for idx, ln in enumerate(lines):
        ly = y + idx * line_h
        if align == "center":
            draw.text((x + box_w * 0.5, ly), ln, font=font, fill=fill, anchor="mt")
        elif align == "right":
            draw.text((x + box_w, ly), ln, font=font, fill=fill, anchor="rt")
        else:
            draw.text((x, ly), ln, font=font, fill=fill, anchor="lt")


# ---------------------------------------------------------------------------
# Layered Surfaces, Specular Materiality & Geometric Graphics
# ---------------------------------------------------------------------------

def _make_linear_gradient(
    w: int,
    h: int,
    c_top: tuple[int, int, int, int],
    c_bot: tuple[int, int, int, int],
    *,
    horizontal: bool = False,
) -> Image.Image:
    w, h = max(1, int(w)), max(1, int(h))
    if horizontal:
        t = np.linspace(0.0, 1.0, w, dtype=np.float32)[None, :, None]
        strip = np.array(c_top, dtype=np.float32) * (1.0 - t) + np.array(c_bot, dtype=np.float32) * t
        return Image.fromarray(np.clip(strip, 0, 255).astype(np.uint8)).resize((w, h), Image.Resampling.BILINEAR)
    t = np.linspace(0.0, 1.0, h, dtype=np.float32)[:, None, None]
    strip = np.array(c_top, dtype=np.float32) * (1.0 - t) + np.array(c_bot, dtype=np.float32) * t
    return Image.fromarray(np.clip(strip, 0, 255).astype(np.uint8)).resize((w, h), Image.Resampling.BILINEAR)


def _make_multi_stop_gradient(
    w: int,
    h: int,
    stops: list[tuple[float, tuple[int, int, int, int]]],
    *,
    horizontal: bool = False,
) -> Image.Image:
    """Create a smooth multi-stop RGBA gradient image."""
    w, h = max(1, int(w)), max(1, int(h))
    n = w if horizontal else h
    pos = np.linspace(0.0, 1.0, n, dtype=np.float32)
    stop_t = np.array([s[0] for s in stops], dtype=np.float32)
    channels = []
    for c_i in range(4):
        vals = np.array([s[1][c_i] for s in stops], dtype=np.float32)
        channels.append(np.interp(pos, stop_t, vals))
    strip = np.stack(channels, axis=-1)
    if horizontal:
        arr = strip[None, :, :]
    else:
        arr = strip[:, None, :]
    return Image.fromarray(np.clip(arr, 0, 255).astype(np.uint8)).resize((w, h), Image.Resampling.BILINEAR)


def _apply_mask_and_composite(
    dst: Image.Image,
    src: Image.Image,
    mask: Image.Image,
    dest: tuple[int, int] = (0, 0),
) -> None:
    """Multiply src alpha by anti-aliased mask and Porter-Duff composite onto dst."""
    src_rgba = src.convert("RGBA")
    r, g, b, a = src_rgba.split()
    a = ImageChops.multiply(a, mask)
    masked = Image.merge("RGBA", (r, g, b, a))
    _composite_rgba_patch(dst, masked, dest=dest)


def _composite_rgba_patch(
    dst: Image.Image,
    overlay_rgba: Image.Image,
    dest: tuple[int, int] = (0, 0),
) -> None:
    """Fast bounded Porter-Duff alpha_composite of an RGBA patch onto RGB or RGBA canvas."""
    if dst.mode == "RGBA":
        dst.alpha_composite(overlay_rgba, dest=dest)
        return
    dx, dy = int(dest[0]), int(dest[1])
    ow, oh = overlay_rgba.size
    dw, dh = dst.size
    x0, y0 = max(0, dx), max(0, dy)
    x1, y1 = min(dw, dx + ow), min(dh, dy + oh)
    if x1 <= x0 or y1 <= y0:
        return
    ov_crop = overlay_rgba if (x0 == dx and y0 == dy and x1 == dx + ow and y1 == dy + oh) else overlay_rgba.crop(
        (x0 - dx, y0 - dy, x1 - dx, y1 - dy)
    )
    base_patch = dst.crop((x0, y0, x1, y1)).convert("RGBA")
    merged = Image.alpha_composite(base_patch, ov_crop).convert(dst.mode)
    dst.paste(merged, (x0, y0))


def _draw_radial_glow(
    canvas: Image.Image,
    cx: float,
    cy: float,
    radius: float,
    color_hex: str,
    *,
    peak_alpha: int = 85,
) -> None:
    if radius <= 4 or peak_alpha <= 0:
        return
    w, h = canvas.size
    scale_ds = 4
    dw, dh = max(16, w // scale_ds), max(16, h // scale_ds)
    yy, xx = np.mgrid[0:dh, 0:dw].astype(np.float32)
    dcx, dcy, drad = cx / scale_ds, cy / scale_ds, max(1.0, float(radius) / scale_ds)
    dist2 = ((xx - dcx) ** 2 + (yy - dcy) ** 2) / (drad ** 2)
    mask = np.exp(-dist2 * 2.35)
    r, g, b = _rgb(color_hex)
    arr = np.zeros((dh, dw, 4), dtype=np.uint8)
    arr[..., 0] = r
    arr[..., 1] = g
    arr[..., 2] = b
    arr[..., 3] = np.clip(mask * peak_alpha, 0, 255).astype(np.uint8)
    glow_img = Image.fromarray(arr).resize((w, h), Image.Resampling.BILINEAR)
    _composite_rgba_patch(canvas, glow_img)


def _draw_backdrop(
    canvas: Image.Image,
    palette: Palette,
    *,
    light_mode: bool,
    show_grid: bool = True,
    radial_center: tuple[float, float] | None = None,
    design_world: str | None = None,
) -> None:
    w, h = canvas.size
    world = design_world or ("academic_editorial" if palette.mode == "scientific" else ("clean_saas" if light_mode else "cyber_3d"))
    is_cyber = (world == "cyber_3d") and (not light_mode)
    eff_grid = show_grid and is_cyber

    if world == "academic_editorial":
        grad = _make_multi_stop_gradient(
            w, h,
            [(0.0, _rgba("FFFFFF", 255)), (1.0, _rgba(palette.stage_bg, 255))],
        )
        _composite_rgba_patch(canvas, grad)
    elif world == "clean_saas":
        top_hex = mix_hex("FFFFFF", palette.stage_bg, 0.85)
        bot_hex = mix_hex("F8FAFC", palette.stage_bg_alt, 0.70)
        grad = _make_multi_stop_gradient(
            w, h,
            [(0.0, _rgba(top_hex, 255)), (1.0, _rgba(bot_hex, 255))],
        )
        _composite_rgba_patch(canvas, grad)
    elif world == "warm_consumer":
        top_hex = palette.stage_bg
        bot_hex = palette.stage_bg_alt
        grad = _make_multi_stop_gradient(
            w, h,
            [(0.0, _rgba(top_hex, 255)), (1.0, _rgba(bot_hex, 255))],
        )
        _composite_rgba_patch(canvas, grad)
    elif light_mode:
        top_hex = mix_hex("FFFFFF", palette.stage_bg, 0.72)
        mid_hex = palette.stage_bg
        bot_hex = mix_hex(palette.stage_bg_alt, palette.primary, 0.045)
        grad = _make_multi_stop_gradient(
            w, h,
            [(0.0, _rgba(top_hex, 255)), (0.55, _rgba(mid_hex, 255)), (1.0, _rgba(bot_hex, 255))],
        )
        _composite_rgba_patch(canvas, grad)
    else:
        top_hex = mix_hex(palette.dark, palette.stage_bg, 0.42)
        mid_hex = palette.stage_bg
        bot_hex = mix_hex(palette.stage_bg, palette.stage_bg_alt, 0.88)
        grad = _make_multi_stop_gradient(
            w, h,
            [(0.0, _rgba(top_hex, 255)), (0.48, _rgba(mid_hex, 255)), (1.0, _rgba(bot_hex, 255))],
        )
        _composite_rgba_patch(canvas, grad)
        _draw_radial_glow(canvas, w * 0.82, h * 0.14, w * 0.42, palette.accent, peak_alpha=74)
        _draw_radial_glow(canvas, w * 0.16, h * 0.86, w * 0.40, palette.primary, peak_alpha=88)
        if radial_center is not None:
            _draw_radial_glow(canvas, radial_center[0], radial_center[1], w * 0.36, palette.accent, peak_alpha=96)

    dr = ImageDraw.Draw(canvas, "RGBA")
    if eff_grid:
        step = max(84, round(w * 0.032))
        sub_step = step // 2
        sub_clr = _rgba(palette.accent, 10)
        maj_clr = _rgba(palette.accent, 22)
        tick_clr = _rgba(palette.accent, 52)
        for gx in range(0, w, sub_step):
            is_maj = (gx % step) == 0
            dr.line([(gx, 0), (gx, h)], fill=maj_clr if is_maj else sub_clr, width=2 if is_maj else 1)
        for gy in range(0, h, sub_step):
            is_maj = (gy % step) == 0
            dr.line([(0, gy), (w, gy)], fill=maj_clr if is_maj else sub_clr, width=2 if is_maj else 1)
        tick_r = 5
        for gx in range(step, w, step * 2):
            for gy in range(step, h, step * 2):
                dr.line([(gx - tick_r, gy), (gx + tick_r, gy)], fill=tick_clr, width=2)
                dr.line([(gx, gy - tick_r), (gx, gy + tick_r)], fill=tick_clr, width=2)

    pad_f = int(min(w, h) * 0.016)
    outer_bd = _ensure_border_separation(
        palette.card_border,
        "FFFFFF" if world == "academic_editorial" else palette.stage_bg,
        accent_hex=palette.primary,
        light_mode=True,
        min_ratio=1.38,
    )
    if is_cyber:
        _draw_corner_brackets(dr, (pad_f, pad_f, w - pad_f, h - pad_f), arm=26, stroke=3, color=_rgba(palette.accent, 85))
    elif world == "academic_editorial":
        dr.rounded_rectangle((pad_f, pad_f, w - pad_f, h - pad_f), radius=8, outline=_rgba(outer_bd, 235), width=2)
    elif world == "warm_consumer":
        dr.rounded_rectangle((pad_f, pad_f, w - pad_f, h - pad_f), radius=24, outline=_rgba(outer_bd, 220), width=2)
    else:
        dr.rounded_rectangle((pad_f, pad_f, w - pad_f, h - pad_f), radius=16, outline=_rgba(outer_bd, 220), width=2)


def _draw_corner_brackets(
    draw: ImageDraw.ImageDraw,
    box: tuple[float, float, float, float],
    *,
    arm: float = 18.0,
    stroke: int = 3,
    color: tuple[int, int, int, int],
    inset: float = 0.0,
) -> None:
    x0, y0, x1, y1 = box[0] + inset, box[1] + inset, box[2] - inset, box[3] - inset
    a = min(arm, max(6.0, (x1 - x0) * 0.16), max(6.0, (y1 - y0) * 0.16))
    for cx, cy, dx, dy in (
        (x0, y0, 1, 1),
        (x1, y0, -1, 1),
        (x0, y1, 1, -1),
        (x1, y1, -1, -1),
    ):
        draw.line([(cx, cy), (cx + dx * a, cy)], fill=color, width=stroke)
        draw.line([(cx, cy), (cx, cy + dy * a)], fill=color, width=stroke)


def _draw_elevated_card(
    canvas: Image.Image,
    box: tuple[int, int, int, int],
    *,
    fill_top: tuple[int, int, int, int],
    fill_bot: tuple[int, int, int, int],
    border_color: tuple[int, int, int, int],
    border_w: int = 3,
    radius: int = 24,
    shadow_alpha: int = 34,
    glow_color: str | None = None,
    glow_alpha: int = 48,
    top_bar: tuple[tuple[int, int, int, int], tuple[int, int, int, int], int] | None = None,
    left_bar: tuple[tuple[int, int, int, int], int] | None = None,
    specular_alpha: int = 80,
    hud_brackets: tuple[tuple[int, int, int, int], float] | None = None,
    glass_sheen: bool = False,
) -> None:
    x0, y0, x1, y1 = (int(box[0]), int(box[1]), int(box[2]), int(box[3]))
    bw, bh = max(8, x1 - x0), max(8, y1 - y0)
    pad = 42

    # 1. Ambient shadow or luminous outer glow
    if shadow_alpha > 0 or glow_color:
        ov = Image.new("RGBA", (bw + pad * 2, bh + pad * 2), (0, 0, 0, 0))
        odr = ImageDraw.Draw(ov)
        if glow_color:
            odr.rounded_rectangle(
                (pad - 3, pad - 3, pad + bw + 3, pad + bh + 3),
                radius=radius + 3,
                fill=_rgba(glow_color, glow_alpha),
            )
            ov = ov.filter(ImageFilter.GaussianBlur(17))
        else:
            odr.rounded_rectangle(
                (pad, pad + 8, pad + bw, pad + bh + 8),
                radius=radius,
                fill=(15, 23, 42, shadow_alpha),
            )
            ov = ov.filter(ImageFilter.GaussianBlur(14))
        _composite_rgba_patch(canvas, ov, dest=(x0 - pad, y0 - pad))

    # 2. Card base gradient clipped to rounded-rect mask
    fill_mid = tuple(int(fill_top[i] * 0.45 + fill_bot[i] * 0.55) for i in range(4))
    card_grad = _make_multi_stop_gradient(
        bw, bh, [(0.0, fill_top), (0.45, fill_mid), (1.0, fill_bot)],
    )
    mask = Image.new("L", (bw, bh), 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, bw - 1, bh - 1), radius=radius, fill=255)
    card_img = Image.new("RGBA", (bw, bh), (0, 0, 0, 0))
    _apply_mask_and_composite(card_img, card_grad, mask)

    # 3. Subtle diagonal luminous glass sheen in flagship_3d mode
    if glass_sheen:
        sheen_h = max(12, int(bh * 0.42))
        sheen_grad = _make_multi_stop_gradient(
            bw, sheen_h,
            [(0.0, (255, 255, 255, 24)), (0.55, (255, 255, 255, 8)), (1.0, (255, 255, 255, 0))],
        )
        sheen_mask = mask.crop((0, 0, bw, sheen_h))
        _apply_mask_and_composite(card_img, sheen_grad, sheen_mask)

    # 4. Top / left accent bar clipped cleanly inside card mask
    if top_bar is not None:
        tb_c1, tb_c2, tb_h = top_bar
        tb_h_i = max(2, int(tb_h))
        tb_grad = _make_linear_gradient(bw, tb_h_i, tb_c1, tb_c2, horizontal=True)
        tb_mask = mask.crop((0, 0, bw, min(bh, tb_h_i)))
        _apply_mask_and_composite(card_img, tb_grad.crop((0, 0, bw, min(bh, tb_h_i))), tb_mask)

    if left_bar is not None:
        lb_c, lb_w = left_bar
        lb_w_i = max(2, min(bw, int(lb_w)))
        lb_layer = Image.new("RGBA", (lb_w_i, bh), lb_c)
        lb_mask = mask.crop((0, 0, lb_w_i, bh))
        _apply_mask_and_composite(card_img, lb_layer, lb_mask)

    # 5. Crisp 1px-effective (2px at 2x) top specular rim highlight along inner top edge
    if specular_alpha > 0 and bw > 24 and bh > 20:
        rim_y0 = (top_bar[2] if top_bar is not None else 0) + 1
        if rim_y0 + 3 < bh:
            rim_h = 3
            rim_w = max(8, bw - radius)
            rim_x = radius // 2
            rim_grad = _make_multi_stop_gradient(
                rim_w, rim_h,
                [
                    (0.0, (255, 255, 255, 0)),
                    (0.18, (255, 255, 255, specular_alpha)),
                    (0.50, (255, 255, 255, min(255, int(specular_alpha * 1.35)))),
                    (0.82, (255, 255, 255, specular_alpha)),
                    (1.0, (255, 255, 255, 0)),
                ],
                horizontal=True,
            )
            rim_mask = mask.crop((rim_x, rim_y0, rim_x + rim_w, rim_y0 + rim_h))
            _apply_mask_and_composite(card_img, rim_grad, rim_mask, dest=(rim_x, rim_y0))

    # 6. Anti-aliased border ring computed via outer-inner mask subtraction (smooth corners)
    if border_w > 0 and border_color[3] > 0:
        bw_i = max(1, int(border_w))
        inner_mask = Image.new("L", (bw, bh), 0)
        if bw > bw_i * 2 + 4 and bh > bw_i * 2 + 4:
            ImageDraw.Draw(inner_mask).rounded_rectangle(
                (bw_i, bw_i, bw - 1 - bw_i, bh - 1 - bw_i),
                radius=max(1, radius - bw_i),
                fill=255,
            )
        ring_mask = ImageChops.subtract(mask, inner_mask)
        ring_fill = Image.new("RGBA", (bw, bh), border_color)
        _apply_mask_and_composite(card_img, ring_fill, ring_mask)

    _composite_rgba_patch(canvas, card_img, dest=(x0, y0))

    if hud_brackets is not None:
        br_clr, br_arm = hud_brackets
        dr = ImageDraw.Draw(canvas, "RGBA")
        _draw_corner_brackets(dr, (x0, y0, x1 - 1, y1 - 1), arm=br_arm, stroke=3, color=br_clr, inset=10.0)


def _draw_pill_badge(
    draw: ImageDraw.ImageDraw,
    x: float,
    y: float,
    text: str,
    *,
    font: ImageFont.FreeTypeFont | ImageFont.ImageFont,
    bg_rgba: tuple[int, int, int, int],
    fg_rgba: tuple[int, int, int, int],
    border_rgba: tuple[int, int, int, int] | None = None,
    pad_x: float = 24.0,
    height: float = 48.0,
    align: str = "left",
    dot_rgba: tuple[int, int, int, int] | None = None,
    arrow_dir: str | None = None,
) -> tuple[float, float, float, float]:
    bx0, by0, bx1, by1 = _text_ink_box(font, text)
    ink_w = max(0.0, bx1 - bx0)
    ink_h = max(0.0, by1 - by0)
    eff_h = max(float(height), ink_h + 18.0)

    has_marker = dot_rgba is not None or arrow_dir in ("up", "down")
    marker_space = (eff_h * 0.54) if has_marker else 0.0
    pw = max(eff_h, ink_w + pad_x * 2 + marker_space)
    x0 = x if align == "left" else (x - pw if align == "right" else x - pw * 0.5)
    y0 = y
    x1 = x0 + pw
    y1 = y0 + eff_h
    draw.rounded_rectangle(
        (x0, y0, x1, y1),
        radius=eff_h * 0.5,
        fill=bg_rgba,
        outline=border_rgba,
        width=2 if border_rgba else 0,
    )
    cy = (y0 + y1) * 0.5
    if dot_rgba is not None:
        dr_r = max(5.0, eff_h * 0.13)
        dcx = x0 + pad_x + dr_r * 1.1
        draw.ellipse((dcx - dr_r * 1.85, cy - dr_r * 1.85, dcx + dr_r * 1.85, cy + dr_r * 1.85), fill=(dot_rgba[0], dot_rgba[1], dot_rgba[2], 75))
        draw.ellipse((dcx - dr_r, cy - dr_r, dcx + dr_r, cy + dr_r), fill=dot_rgba)
    elif arrow_dir in ("up", "down"):
        ar_r = max(6.0, eff_h * 0.15)
        acx = x0 + pad_x + ar_r * 0.9
        if arrow_dir == "up":
            pts = [(acx, cy - ar_r * 0.85), (acx - ar_r * 0.95, cy + ar_r * 0.75), (acx + ar_r * 0.95, cy + ar_r * 0.75)]
        else:
            pts = [(acx, cy + ar_r * 0.85), (acx - ar_r * 0.95, cy - ar_r * 0.75), (acx + ar_r * 0.95, cy - ar_r * 0.75)]
        draw.polygon(pts, fill=fg_rgba)

    text_x = x0 + pad_x + marker_space
    if not has_marker and pw == eff_h:
        _draw_optical_text(draw, (x0 + x1) * 0.5, cy, text, font=font, fill=fg_rgba, align="center")
    else:
        _draw_optical_text(draw, text_x, cy, text, font=font, fill=fg_rgba, align="left")
    return (x0, y0, x1, y1)


def _draw_micro_icon(
    draw: ImageDraw.ImageDraw,
    cx: float,
    cy: float,
    radius: float,
    kind: str,
    color: tuple[int, int, int, int],
    *,
    stroke: int = 3,
) -> None:
    """Draw a sharp geometric vector micro-icon centered at (cx, cy)."""
    r = max(8.0, float(radius))
    if kind == "shield":
        pts = [
            (cx, cy - r),
            (cx + r * 0.85, cy - r * 0.55),
            (cx + r * 0.78, cy + r * 0.22),
            (cx, cy + r),
            (cx - r * 0.78, cy + r * 0.22),
            (cx - r * 0.85, cy - r * 0.55),
        ]
        draw.polygon(pts, outline=color, width=stroke)
        draw.line([(cx - r * 0.32, cy + r * 0.02), (cx - r * 0.04, cy + r * 0.34), (cx + r * 0.40, cy - r * 0.24)], fill=color, width=stroke)
    elif kind == "stack":
        for dy in (-r * 0.50, 0.0, r * 0.50):
            draw.rounded_rectangle((cx - r * 0.82, cy + dy - r * 0.16, cx + r * 0.82, cy + dy + r * 0.16), radius=3, outline=color, width=max(2, stroke - 1))
    elif kind == "chip":
        b = r * 0.56
        draw.rounded_rectangle((cx - b, cy - b, cx + b, cy + b), radius=4, outline=color, width=stroke)
        draw.rectangle((cx - b * 0.38, cy - b * 0.38, cx + b * 0.38, cy + b * 0.38), fill=color)
        for off in (-b * 0.45, b * 0.45):
            draw.line([(cx + off, cy - r * 0.95), (cx + off, cy - b)], fill=color, width=max(2, stroke - 1))
            draw.line([(cx + off, cy + b), (cx + off, cy + r * 0.95)], fill=color, width=max(2, stroke - 1))
            draw.line([(cx - r * 0.95, cy + off), (cx - b, cy + off)], fill=color, width=max(2, stroke - 1))
            draw.line([(cx + b, cy + off), (cx + r * 0.95, cy + off)], fill=color, width=max(2, stroke - 1))
    elif kind == "database":
        ew, eh = r * 0.80, r * 0.30
        draw.ellipse((cx - ew, cy - r * 0.72, cx + ew, cy - r * 0.72 + eh * 1.4), outline=color, width=stroke)
        draw.line([(cx - ew, cy - r * 0.50), (cx - ew, cy + r * 0.50)], fill=color, width=stroke)
        draw.line([(cx + ew, cy - r * 0.50), (cx + ew, cy + r * 0.50)], fill=color, width=stroke)
        draw.arc((cx - ew, cy - r * 0.12, cx + ew, cy + r * 0.34), start=0, end=180, fill=color, width=stroke)
        draw.arc((cx - ew, cy + r * 0.34, cx + ew, cy + r * 0.80), start=0, end=180, fill=color, width=stroke)
    elif kind == "pulse":
        draw.rounded_rectangle((cx - r * 0.9, cy - r * 0.75, cx + r * 0.9, cy + r * 0.75), radius=5, outline=color, width=max(2, stroke - 1))
        pts = [
            (cx - r * 0.70, cy + r * 0.08),
            (cx - r * 0.32, cy + r * 0.08),
            (cx - r * 0.12, cy - r * 0.42),
            (cx + r * 0.12, cy + r * 0.44),
            (cx + r * 0.34, cy - r * 0.14),
            (cx + r * 0.70, cy - r * 0.14),
        ]
        draw.line(pts, fill=color, width=stroke)
    else:  # "network"
        nodes = [(cx, cy - r * 0.72), (cx - r * 0.72, cy + r * 0.52), (cx + r * 0.72, cy + r * 0.52)]
        for i in range(3):
            draw.line([nodes[i], nodes[(i + 1) % 3]], fill=color, width=max(2, stroke - 1))
        for nx, ny in nodes:
            draw.ellipse((nx - r * 0.24, ny - r * 0.24, nx + r * 0.24, ny + r * 0.24), fill=color)


def _draw_vector_arrow(
    canvas: Image.Image,
    pts: list[tuple[float, float]],
    color_hex: str,
    *,
    width: int = 4,
    head_len: float = 18.0,
    head_w: float = 12.0,
    glow: bool = True,
    alpha: int = 235,
    start_socket: bool = True,
    end_socket: bool = False,
) -> None:
    """Draw a smooth multi-layer vector polyline ending in a sculpted notched arrowhead."""
    if len(pts) < 2:
        return
    p_prev = pts[-2]
    p_end = pts[-1]
    dx, dy = p_end[0] - p_prev[0], p_end[1] - p_prev[1]
    seg_len = math.hypot(dx, dy)
    if seg_len < 1e-3:
        return
    ux, uy = dx / seg_len, dy / seg_len
    px, py = -uy, ux

    # Shorten shaft so it docks cleanly into the arrowhead notch without poking through
    notch_depth = head_len * 0.72
    shaft_pts = list(pts[:-1]) + [(p_end[0] - ux * notch_depth, p_end[1] - uy * notch_depth)]
    head_poly = [
        (p_end[0], p_end[1]),
        (p_end[0] - ux * head_len + px * head_w, p_end[1] - uy * head_len + py * head_w),
        (p_end[0] - ux * notch_depth, p_end[1] - uy * notch_depth),
        (p_end[0] - ux * head_len - px * head_w, p_end[1] - uy * head_len - py * head_w),
    ]

    if glow:
        xs = [p[0] for p in pts]
        ys = [p[1] for p in pts]
        pad = int(max(24, head_w + 18))
        bx0 = max(0, int(min(xs)) - pad)
        by0 = max(0, int(min(ys)) - pad)
        bx1 = min(canvas.size[0], int(max(xs)) + pad)
        by1 = min(canvas.size[1], int(max(ys)) + pad)
        if bx1 > bx0 and by1 > by0:
            ov = Image.new("RGBA", (bx1 - bx0, by1 - by0), (0, 0, 0, 0))
            odr = ImageDraw.Draw(ov)
            sh_shaft = [(sx - bx0, sy - by0) for sx, sy in shaft_pts]
            sh_head = [(hx - bx0, hy - by0) for hx, hy in head_poly]
            odr.line(sh_shaft, fill=_rgba(color_hex, 95), width=width + 8)
            odr.polygon(sh_head, fill=_rgba(color_hex, 105))
            _composite_rgba_patch(canvas, ov.filter(ImageFilter.GaussianBlur(5)), dest=(bx0, by0))

    dr = ImageDraw.Draw(canvas, "RGBA")
    dr.line(shaft_pts, fill=_rgba(color_hex, alpha), width=width, joint="curve")
    dr.polygon(head_poly, fill=_rgba(color_hex, min(255, alpha + 20)))

    if start_socket:
        sx, sy = pts[0]
        dr.ellipse((sx - 7, sy - 7, sx + 7, sy + 7), fill=_rgba(color_hex, 85))
        dr.ellipse((sx - 4, sy - 4, sx + 4, sy + 4), fill=_rgba(color_hex, 255))
    if end_socket:
        ex, ey = p_end
        dr.ellipse((ex - 7, ey - 7, ex + 7, ey + 7), fill=_rgba(color_hex, 85))


def _cubic_bezier(
    p0: tuple[float, float],
    p1: tuple[float, float],
    p2: tuple[float, float],
    p3: tuple[float, float],
    steps: int = 24,
) -> list[tuple[float, float]]:
    out: list[tuple[float, float]] = []
    for s in range(steps + 1):
        t = s / float(steps)
        mt = 1.0 - t
        x = (mt**3) * p0[0] + 3 * (mt**2) * t * p1[0] + 3 * mt * (t**2) * p2[0] + (t**3) * p3[0]
        y = (mt**3) * p0[1] + 3 * (mt**2) * t * p1[1] + 3 * mt * (t**2) * p2[1] + (t**3) * p3[1]
        out.append((x, y))
    return out


def _catmull_rom_spline(
    pts: list[tuple[float, float]],
    samples_per_seg: int = 24,
    *,
    min_y: float | None = None,
    max_y: float | None = None,
) -> list[tuple[float, float]]:
    if len(pts) <= 2:
        return list(pts)
    padded = [pts[0]] + list(pts) + [pts[-1]]
    out: list[tuple[float, float]] = []
    for i in range(1, len(padded) - 2):
        p0, p1, p2, p3 = padded[i - 1], padded[i], padded[i + 1], padded[i + 2]
        for s in range(samples_per_seg):
            t = s / float(samples_per_seg)
            t2 = t * t
            t3 = t2 * t
            x = 0.5 * (
                (2.0 * p1[0])
                + (-p0[0] + p2[0]) * t
                + (2.0 * p0[0] - 5.0 * p1[0] + 4.0 * p2[0] - p3[0]) * t2
                + (-p0[0] + 3.0 * p1[0] - 3.0 * p2[0] + p3[0]) * t3
            )
            y = 0.5 * (
                (2.0 * p1[1])
                + (-p0[1] + p2[1]) * t
                + (2.0 * p0[1] - 5.0 * p1[1] + 4.0 * p2[1] - p3[1]) * t2
                + (-p0[1] + 3.0 * p1[1] - 3.0 * p2[1] + p3[1]) * t3
            )
            if min_y is not None:
                y = max(min_y, y)
            if max_y is not None:
                y = min(max_y, y)
            out.append((x, y))
    out.append(pts[-1])
    return out


def _draw_dotted_line(
    draw: ImageDraw.ImageDraw,
    x0: float,
    y0: float,
    x1: float,
    y1: float,
    *,
    fill: tuple[int, int, int, int],
    width: int = 2,
    dash: float = 8.0,
    gap: float = 8.0,
) -> None:
    dx, dy = x1 - x0, y1 - y0
    dist = math.hypot(dx, dy)
    if dist < 1.0:
        return
    ux, uy = dx / dist, dy / dist
    cur = 0.0
    step = dash + gap
    while cur < dist:
        end = min(dist, cur + dash)
        draw.line(
            [(x0 + ux * cur, y0 + uy * cur), (x0 + ux * end, y0 + uy * end)],
            fill=fill,
            width=width,
        )
        cur += step


def _draw_header_block(
    canvas: Image.Image,
    draw: ImageDraw.ImageDraw,
    *,
    palette: Palette,
    light_mode: bool,
    sw: int,
    sh: int,
    kicker: str,
    title: str,
    subtitle: str,
    design_world: str | None = None,
    font_mul: float = 1.0,
) -> int:
    pad_x = int(sw * 0.036)
    top_y = int(sh * 0.032)
    hdr_h = int(sh * 0.072)
    hdr_cy = top_y + hdr_h * 0.5
    world = design_world or ("academic_editorial" if light_mode else "cyber_3d")
    is_cyber = (world == "cyber_3d") and (not light_mode)

    accent_clr = palette.primary if light_mode else palette.accent
    kicker_txt = sanitize_middle_dots(kicker).upper()
    k_font = _pick_font(kicker_txt, _tpx(max(19, int(sh * 0.020)), font_mul, cap=42), role="bold")

    beacon_x = pad_x
    if is_cyber:
        _draw_radial_glow(canvas, beacon_x + 4, hdr_cy, 44, palette.accent, peak_alpha=72)
        draw = ImageDraw.Draw(canvas, "RGBA")
    draw.rounded_rectangle(
        (beacon_x, top_y + 8, beacon_x + (6 if world == "academic_editorial" else 8), top_y + hdr_h - 8),
        radius=2 if world == "academic_editorial" else 4,
        fill=_rgba(accent_clr, 255),
    )

    k_x = beacon_x + 22
    eff_stage = "F8FAFC" if (light_mode and palette.is_dark_stage) else palette.stage_bg
    eff_stage_alt = "EEF2F6" if (light_mode and palette.is_dark_stage) else palette.stage_bg_alt
    eff_bd = _ensure_border_separation(
        "CBD5E1" if (light_mode and palette.is_dark_stage) else palette.card_border,
        eff_stage,
        accent_hex=palette.primary,
        light_mode=light_mode,
        min_ratio=1.38,
    )
    pill_bg_hex = mix_hex(eff_stage, accent_clr, 0.11 if light_mode else 0.22)
    pill_bg = _rgba(pill_bg_hex, 245)
    pill_fg = _rgba(_ensure_contrast(accent_clr if light_mode else "FFFFFF", pill_bg_hex, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A"), 255)
    pill_bd = _rgba(accent_clr, 130 if world != "academic_editorial" else 175)
    pb = _draw_pill_badge(
        draw,
        k_x,
        hdr_cy - max(21, int(sh * 0.022)),
        kicker_txt,
        font=k_font,
        bg_rgba=pill_bg,
        fg_rgba=pill_fg,
        border_rgba=pill_bd,
        pad_x=20,
        height=max(42, int(sh * 0.044)),
        dot_rgba=_rgba(accent_clr, 255) if (is_cyber or world == "warm_consumer") else None,
    )

    sub_left_bound = sw - pad_x
    if subtitle:
        sub_avail_cap = sw * 0.34
        s_txt, s_font, _ = _fit_single_line(
            subtitle,
            sub_avail_cap,
            _tpx(max(20, int(sh * 0.021)), font_mul, cap=42),
            _tpx(max(16, int(sh * 0.017)), font_mul, cap=34),
            role="medium",
        )
        if light_mode:
            s_bg = mix_hex("FFFFFF", eff_stage_alt, 0.85)
            s_fg = _muted_text_on(palette.text_muted if not palette.is_dark_stage else "475569", s_bg, light_mode=True)
            sb = _draw_pill_badge(
                draw, sw - pad_x, hdr_cy - 20, s_txt, font=s_font,
                bg_rgba=_rgba(s_bg, 245), fg_rgba=_rgba(s_fg, 255),
                border_rgba=_rgba(eff_bd, 225), pad_x=20, height=40, align="right",
            )
        else:
            s_bg = mix_hex(palette.card_bg, palette.stage_bg, 0.45)
            s_fg = _muted_text_on(palette.text_muted, s_bg, light_mode=False)
            sb = _draw_pill_badge(
                draw, sw - pad_x, hdr_cy - 20, s_txt, font=s_font,
                bg_rgba=_rgba(s_bg, 215), fg_rgba=_rgba(s_fg, 255),
                border_rgba=_rgba(eff_bd, 175), pad_x=20, height=40, align="right",
            )
        sub_left_bound = int(sb[0] - sw * 0.020)

    title_x = int(pb[2] + sw * 0.016)
    title_max_w = max(180.0, sub_left_bound - title_x)
    t_txt, t_font, _ = _fit_single_line(
        title,
        title_max_w,
        _tpx(max(36, int(sh * 0.044)), font_mul, cap=84),
        _tpx(max(24, int(sh * 0.028)), font_mul, cap=56),
        role="display",
    )
    title_color = ("0F172A" if palette.is_dark_stage else palette.dark) if light_mode else "FFFFFF"
    _draw_optical_text(draw, title_x, hdr_cy, t_txt, font=t_font, fill=_rgba(title_color, 255), align="left")

    div_y = top_y + hdr_h + int(sh * 0.014)
    if is_cyber:
        div_grad = _make_multi_stop_gradient(
            sw - pad_x * 2, 4,
            [
                (0.0, _rgba(palette.accent, 235)),
                (0.32, _rgba(palette.accent, 145)),
                (0.75, _rgba(palette.card_border, 85)),
                (1.0, _rgba(palette.card_border, 15)),
            ],
            horizontal=True,
        )
        _composite_rgba_patch(canvas, div_grad, dest=(pad_x, div_y))
        draw = ImageDraw.Draw(canvas, "RGBA")
        draw.ellipse((pad_x - 4, div_y - 2, pad_x + 4, div_y + 6), fill=_rgba(palette.accent, 255))
    elif world == "academic_editorial":
        key_w = int((sw - pad_x * 2) * 0.14)
        draw.rectangle((pad_x, div_y, pad_x + key_w, div_y + 4), fill=_rgba(palette.primary, 235))
        draw.line([(pad_x + key_w + 4, div_y + 2), (sw - pad_x, div_y + 2)], fill=_rgba(eff_bd, 230), width=2)
    else:
        draw.line([(pad_x, div_y + 2), (sw - pad_x, div_y + 2)], fill=_rgba(eff_bd, 230), width=2)
        draw.rounded_rectangle((pad_x, div_y, pad_x + int((sw - pad_x * 2) * 0.10), div_y + 4), radius=2, fill=_rgba(palette.primary, 230))
    return div_y + int(sh * 0.024)


def _finalize_png(canvas: Image.Image, target_size: tuple[int, int]) -> bytes:
    w, h = max(64, int(target_size[0])), max(64, int(target_size[1]))
    out = canvas.convert("RGB").resize((w, h), Image.Resampling.LANCZOS)
    bio = io.BytesIO()
    out.save(bio, format="PNG", optimize=True)
    return bio.getvalue()


def _coerce_float(val: Any, default: float = 0.0) -> float:
    if isinstance(val, (int, float)) and math.isfinite(float(val)):
        return float(val)
    if isinstance(val, str):
        m = re.search(r"-?\d+(?:\.\d+)?", val.replace(",", ""))
        if m:
            try:
                return float(m.group(0))
            except ValueError:
                pass
    return default


def _format_axis_num(val: float) -> str:
    if abs(val) >= 1000:
        if abs(val - round(val)) < 1e-6:
            return f"{val:,.0f}"
        return f"{val:,.1f}"
    if abs(val - round(val)) < 1e-6:
        return str(int(round(val)))
    return f"{val:.1f}"


def _nice_axis_ticks(vmin: float, vmax: float, target_ticks: int = 5) -> tuple[float, float, list[float]]:
    """Compute human-friendly rounded axis bounds and tick values."""
    span = max(1e-6, vmax - vmin)
    raw_lo = max(0.0, vmin - span * 0.16) if vmin >= 0 else vmin - span * 0.16
    raw_hi = vmax + span * 0.22
    raw_span = max(1e-6, raw_hi - raw_lo)
    rough_step = raw_span / max(2, target_ticks - 1)
    mag = 10.0 ** math.floor(math.log10(rough_step))
    norm = rough_step / mag
    for cand in (1.0, 1.5, 2.0, 2.5, 5.0, 10.0):
        if norm <= cand + 1e-9:
            step = cand * mag
            break
    else:
        step = 10.0 * mag
    lo = math.floor(raw_lo / step) * step
    if vmin >= 0 and lo < 0:
        lo = 0.0
    ticks: list[float] = []
    cur = lo
    while cur < raw_hi - step * 0.15 and len(ticks) < 8:
        ticks.append(round(cur, 6))
        cur += step
    ticks.append(round(cur, 6))
    if len(ticks) < 3:
        ticks = [lo, lo + step, lo + step * 2]
    return ticks[0], ticks[-1], ticks


def _harmonized_series_colors(palette: Palette, *, light_mode: bool, bg_hex: str) -> list[str]:
    """Return visually distinct, harmonious series colors checked against bg_hex."""
    base = list(palette.chart_series) or [palette.primary, palette.accent, palette.highlight]
    return list(ensure_distinct_chart_series(base, bg_hex, count=max(5, len(base))))


def _distinct_tier_accents(palette: Palette, *, light_mode: bool, bg_hex: str) -> list[str]:
    """Order harmonized series colors so adjacent architectural tiers have strong hue contrast."""
    colors = _harmonized_series_colors(palette, light_mode=light_mode, bg_hex=bg_hex)
    if len(colors) <= 2:
        return colors
    from ..palettes import hex_to_oklch

    remaining = list(dict.fromkeys(colors))
    ordered = [remaining.pop(0)]
    while remaining:
        prev_h = hex_to_oklch(ordered[-1])[2]
        best_idx = max(
            range(len(remaining)),
            key=lambda i: min(abs(hex_to_oklch(remaining[i])[2] - prev_h), 360.0 - abs(hex_to_oklch(remaining[i])[2] - prev_h)),
        )
        ordered.append(remaining.pop(best_idx))
    return ordered


# ---------------------------------------------------------------------------
# 1. Modern SaaS / HUD UI Dashboard
# ---------------------------------------------------------------------------

def render_ui_dashboard(
    props: dict[str, Any],
    *,
    style: str = "neon_blue",
    mode: str = "flagship_3d",
    size: tuple[int, int] | None = None,
    light_surface: bool | None = None,
    design_world: str | None = None,
    slot_box_pt: tuple[float, float] | None = None,
    density_tier: str = "auto",
) -> bytes:
    """Render a 2x-supersampled SaaS/HUD UI dashboard screenshot PNG."""
    clean = sanitize_props(props or {})
    palette, norm_mode = _resolve_theme_palette(style, mode)
    world = resolve_design_world(style, norm_mode, design_world or clean.get("design_world"))
    chrome = _world_card_chrome(world)
    if light_surface is None:
        raw_ls = clean.get("light_surface")
        if raw_ls is not None and world == "cyber_3d":
            use_light = bool(raw_ls)
        else:
            use_light = (world != "cyber_3d") or (not palette.is_dark_stage)
    else:
        use_light = bool(light_surface)

    tier = resolve_visual_card_tier(slot_box_pt, density_tier)
    out_size = _resolve_card_output_size(tier, size, slot_box_pt)
    if tier == "micro":
        return _render_micro_summary_card(
            "ui_dashboard",
            clean,
            palette,
            out_size,
            design_world=world,
            light_surface=use_light,
        )
    if tier == "compact":
        clean = _compact_props_for_tier("ui_dashboard", clean)

    is_cyber_dark = (world == "cyber_3d") and (not use_light)
    is_sci = (world == "academic_editorial") or (norm_mode == "scientific")

    sw, sh, font_mul = _resolve_virtual_canvas(tier, out_size)
    canvas = Image.new("RGB", (sw, sh), (248, 250, 252))

    if use_light:
        _draw_backdrop(canvas, palette, light_mode=True, show_grid=False, design_world=world if world != "cyber_3d" else "clean_saas")
        eff_stage = "F8FAFC" if palette.is_dark_stage else palette.stage_bg
        eff_stage_alt = "EEF2F6" if palette.is_dark_stage else palette.stage_bg_alt
        shell_top = "FFFFFF"
        shell_bot = mix_hex("F8FAFC", eff_stage_alt, 0.55) if world != "academic_editorial" else "FFFFFF"
        card_top = "FFFFFF"
        card_bot = "F8FAFD" if world == "clean_saas" else (eff_stage if world == "warm_consumer" else "FFFFFF")
        pri_ui = _safe_accent(palette.primary, "FFFFFF", "1D4ED8", min_ratio=3.2)
        acc_ui = _safe_accent(palette.accent, "FFFFFF", pri_ui, min_ratio=2.8)
        raw_bd = "CBD5E1" if palette.is_dark_stage else palette.card_border
        shell_bd = _ensure_border_separation(mix_hex("CBD5E1", raw_bd, 0.45), eff_stage, accent_hex=pri_ui, light_mode=True, min_ratio=1.38)
        card_bd = _ensure_border_separation(raw_bd, eff_stage, accent_hex=pri_ui, light_mode=True, min_ratio=1.38)
        text_main = palette.text_main if not palette.is_dark_stage else "0F172A"
        text_muted = _muted_text_on(palette.text_muted if not palette.is_dark_stage else "475569", card_top, light_mode=True)
        track_bg = mix_hex(card_bd, "FFFFFF", 0.35)
        grid_line = _ensure_border_separation(raw_bd, card_top, accent_hex=pri_ui, light_mode=True, min_ratio=1.35)
        shadow_a = chrome["shadow_alpha"] if world != "cyber_3d" else 18
        glow_c = None
    else:
        _draw_backdrop(canvas, palette, light_mode=False, show_grid=True, design_world="cyber_3d")
        shell_top = mix_hex(palette.dark, palette.stage_bg, 0.65)
        shell_bot = palette.stage_bg
        shell_bd = palette.card_border
        card_top = mix_hex(palette.card_bg, palette.stage_bg_alt, 0.25)
        card_bot = mix_hex(palette.card_bg, palette.dark, 0.35)
        card_bd = palette.card_border
        text_main = palette.text_main
        text_muted = _muted_text_on(palette.text_muted, card_top, light_mode=False)
        track_bg = mix_hex(palette.dark, palette.card_border, 0.48)
        grid_line = mix_hex(palette.card_bg, palette.card_border, 0.72)
        shadow_a = 0
        glow_c = palette.accent
        pri_ui = palette.accent
        acc_ui = palette.highlight

    # Outer application frame
    mx, my = int(sw * 0.025), int(sh * 0.028)
    fx0, fy0, fx1, fy1 = mx, my, sw - mx, sh - my
    fw = fx1 - fx0
    shell_rad = 12 if is_sci else (30 if world == "warm_consumer" else 24)
    _draw_elevated_card(
        canvas, (fx0, fy0, fx1, fy1),
        fill_top=_rgba(shell_top, 252 if use_light else 238),
        fill_bot=_rgba(shell_bot, 252 if use_light else 238),
        border_color=_rgba(shell_bd, 235),
        border_w=2 if use_light else 3,
        radius=shell_rad,
        shadow_alpha=shadow_a,
        glow_color=glow_c,
        glow_alpha=44,
        specular_alpha=110 if is_cyber_dark else 0,
        glass_sheen=is_cyber_dark,
    )

    # Top studio / telemetry chrome header bar
    hdr_h = int(sh * 0.098)
    if use_light and world in ("clean_saas", "warm_consumer", "academic_editorial"):
        hdr_top = "FFFFFF" if world != "warm_consumer" else palette.stage_bg
        hdr_bot = palette.stage_bg_alt if world == "warm_consumer" else ("F8FAFC" if world == "clean_saas" else "FFFFFF")
        hdr_text_rgba = _rgba(text_main, 255)
        hdr_icon_rgba = _rgba(pri_ui, 255)
    elif use_light:
        hdr_top = mix_hex(palette.dark, palette.primary, 0.38)
        hdr_bot = mix_hex(palette.dark, palette.primary, 0.72)
        hdr_text_rgba = (255, 255, 255, 255)
        hdr_icon_rgba = (255, 255, 255, 235)
    else:
        hdr_top = mix_hex(palette.dark, palette.card_bg, 0.72)
        hdr_bot = mix_hex(palette.card_bg, palette.primary, 0.45)
        hdr_text_rgba = (255, 255, 255, 255)
        hdr_icon_rgba = (255, 255, 255, 235)
    hdr_grad = _make_linear_gradient(fw, hdr_h, _rgba(hdr_top, 255), _rgba(hdr_bot, 255), horizontal=True)
    hdr_mask = Image.new("L", (fw, hdr_h), 0)
    ImageDraw.Draw(hdr_mask).rounded_rectangle((0, 0, fw - 1, hdr_h + 36), radius=max(8, shell_rad - 2), fill=255)
    hdr_layer = Image.new("RGBA", (fw, hdr_h), (0, 0, 0, 0))
    _apply_mask_and_composite(hdr_layer, hdr_grad, hdr_mask)
    _composite_rgba_patch(canvas, hdr_layer, dest=(fx0, fy0))

    draw = ImageDraw.Draw(canvas, "RGBA")
    hdr_cy = fy0 + hdr_h * 0.5
    draw.line(
        [(fx0 + 4, fy0 + hdr_h), (fx1 - 4, fy0 + hdr_h)],
        fill=_rgba(palette.accent if is_cyber_dark else palette.card_border, 165 if is_cyber_dark else 220),
        width=2,
    )

    left_anchor_x = fx0 + int(sw * 0.024)
    if is_sci or (use_light and world in ("clean_saas", "warm_consumer")):
        _draw_micro_icon(draw, left_anchor_x + 16, hdr_cy, 15, "pulse", hdr_icon_rgba, stroke=3)
        title_x = left_anchor_x + 50
    else:
        for di, dc in enumerate(("F43F5E", "F59E0B", "10B981")):
            dx = left_anchor_x + di * 28
            draw.ellipse((dx - 10, hdr_cy - 10, dx + 10, hdr_cy + 10), fill=_rgba(dc, 65))
            draw.ellipse((dx - 8, hdr_cy - 8, dx + 8, hdr_cy + 8), fill=_rgba(dc, 240))
            draw.ellipse((dx - 4, hdr_cy - 6, dx + 1, hdr_cy - 2), fill=(255, 255, 255, 110))
        title_x = left_anchor_x + 102

    status_badge = str(clean.get("status_badge") or "LIVE | 系统运行正常")
    sb_txt, sb_font, _ = _fit_single_line(
        status_badge,
        sw * 0.28,
        _tpx(max(20, int(sh * 0.020)), font_mul, cap=40),
        _tpx(15, font_mul, cap=30),
        role="bold",
    )
    if use_light and world in ("clean_saas", "warm_consumer", "academic_editorial"):
        sb_bg = mix_hex("FFFFFF", pri_ui, 0.10)
        sb_fg = harmonious_text_color_on(sb_bg, palette, min_ratio=4.5)
        sb_box = _draw_pill_badge(
            draw, fx1 - int(sw * 0.022), hdr_cy - 24, sb_txt,
            font=sb_font, bg_rgba=_rgba(sb_bg, 255), fg_rgba=_rgba(sb_fg, 255),
            border_rgba=_rgba(pri_ui, 130), pad_x=22, height=48, align="right",
            dot_rgba=_rgba(acc_ui, 255) if world != "academic_editorial" else None,
        )
    else:
        sb_bg = mix_hex(hdr_bot, palette.accent, 0.24)
        sb_box = _draw_pill_badge(
            draw, fx1 - int(sw * 0.022), hdr_cy - 24, sb_txt,
            font=sb_font, bg_rgba=_rgba(sb_bg, 230), fg_rgba=(255, 255, 255, 255),
            border_rgba=_rgba(palette.accent, 185), pad_x=22, height=48, align="right",
            dot_rgba=(52, 211, 153, 255),
        )

    title_str = str(clean.get("title") or "智能运行态势监控台")
    title_max_w = max(200.0, sb_box[0] - title_x - sw * 0.025)
    t_txt, t_font, _ = _fit_single_line(
        title_str,
        title_max_w,
        _tpx(max(32, int(sh * 0.036)), font_mul, cap=72),
        _tpx(20, font_mul, cap=44),
        role="display",
    )
    _draw_optical_text(draw, title_x, hdr_cy, t_txt, font=t_font, fill=hdr_text_rgba, align="left")

    # KPI Strip (2-4 cards) with mini sparklines + aligned delta badges + progress % readout
    raw_kpis = clean.get("kpis") if isinstance(clean.get("kpis"), list) else []
    if not raw_kpis:
        raw_kpis = [
            {"label": "吞吐量", "value": "14,280/s", "delta": "+18.4%", "progress": 0.86},
            {"label": "P99 延迟", "value": "12.6 ms", "delta": "-24.1%", "progress": 0.78},
            {"label": "服务可用率", "value": "99.98%", "delta": "+0.04%", "progress": 0.98},
            {"label": "算力利用率", "value": "82.5%", "delta": "+6.2%", "progress": 0.82},
        ]
    kpis = raw_kpis[:4]
    pad_in = int(sw * 0.020)
    kpi_y0 = fy0 + hdr_h + int(sh * 0.022)
    kpi_h = int(sh * 0.195)
    kpi_gap = int(sw * 0.014)
    n_k = len(kpis)
    kpi_w = (fw - pad_in * 2 - kpi_gap * max(0, n_k - 1)) / max(1, n_k)
    series_colors = _harmonized_series_colors(palette, light_mode=use_light, bg_hex=card_top)

    for idx, k in enumerate(kpis):
        if not isinstance(k, dict):
            k = {"label": f"指标 {idx + 1}", "value": str(k)}
        kx0 = int(fx0 + pad_in + idx * (kpi_w + kpi_gap))
        kx1 = int(kx0 + kpi_w)
        ky1 = kpi_y0 + kpi_h
        accent_k = series_colors[idx % len(series_colors)]
        _draw_elevated_card(
            canvas, (kx0, kpi_y0, kx1, ky1),
            fill_top=_rgba(card_top, 255 if use_light else 232),
            fill_bot=_rgba(card_bot, 255 if use_light else 220),
            border_color=_rgba(card_bd if use_light else mix_hex(card_bd, accent_k, 0.35), 225),
            border_w=2,
            radius=max(10, chrome["radius"] - 2) if use_light else 18,
            shadow_alpha=shadow_a,
            top_bar=(_rgba(accent_k, 240), _rgba(mix_hex(accent_k, pri_ui, 0.5), 240), chrome["top_bar_h"] if use_light else 7),
            specular_alpha=85 if is_cyber_dark else 0,
            hud_brackets=(_rgba(accent_k, 110), 12.0) if is_cyber_dark else None,
            glass_sheen=is_cyber_dark,
        )
        draw = ImageDraw.Draw(canvas, "RGBA")
        inner_pad = int(kpi_w * 0.068)
        lbl = str(k.get("label") or k.get("title") or k.get("name") or f"KPI {idx + 1}")
        val = str(k.get("value") or k.get("metric") or "--")
        delta = str(k.get("delta") or k.get("change") or "").strip()
        prog = _coerce_float(k.get("progress", k.get("ratio", 0.72)), 0.72)
        if prog > 1.0:
            prog = prog / 100.0
        prog = max(0.0, min(1.0, prog))

        top_row_cy = kpi_y0 + int(kpi_h * 0.23)
        delta_w = 0.0
        is_neg_good = any(u in val.lower() for u in ("ms", "ns", "us", "时延", "延迟")) and delta.startswith("-")
        if delta:
            is_warn = any(t in delta.lower() for t in ("warn", "alert", "风险", "告警"))
            is_pos = delta.startswith("+") or is_neg_good
            d_clr = "EF4444" if is_warn else ("10B981" if is_pos else ("F59E0B" if delta.startswith("-") else accent_k))
            d_bg = mix_hex("FFFFFF" if use_light else card_top, d_clr, 0.14 if use_light else 0.26)
            d_fg = _ensure_contrast(d_clr, d_bg, min_ratio=4.3, light_hex="FFFFFF", dark_hex="0F172A")
            d_txt, d_font, _ = _fit_single_line(
                delta,
                kpi_w * 0.42,
                _tpx(max(18, int(sh * 0.018)), font_mul, cap=36),
                _tpx(13, font_mul, cap=24),
                role="bold",
            )
            pill_h = max(34, int(kpi_h * 0.19))
            arrow_dir = "up" if delta.startswith("+") else ("down" if delta.startswith("-") else None)
            db = _draw_pill_badge(
                draw, kx1 - inner_pad, top_row_cy - pill_h * 0.5, d_txt,
                font=d_font, bg_rgba=_rgba(d_bg, 255), fg_rgba=_rgba(d_fg, 255),
                border_rgba=_rgba(d_clr, 85), pad_x=14, height=pill_h, align="right",
                arrow_dir=arrow_dir,
            )
            delta_w = (kx1 - inner_pad) - db[0] + 12

        lbl_max_w = max(60.0, (kx1 - kx0) - inner_pad * 2 - delta_w)
        l_txt, l_font, _ = _fit_single_line(
            lbl,
            lbl_max_w,
            _tpx(max(22, int(sh * 0.022)), font_mul, cap=42),
            _tpx(15, font_mul, cap=28),
            role="medium",
        )
        _draw_optical_text(draw, kx0 + inner_pad, top_row_cy, l_txt, font=l_font, fill=_rgba(text_muted, 245), align="left")

        # Middle row: KPI value on left + compact mini sparkline on right (when card width allows)
        mid_cy = kpi_y0 + int(kpi_h * 0.54)
        spark_w = int(kpi_w * 0.25) if kpi_w >= 460 else 0
        val_max_w = (kx1 - kx0) - inner_pad * 2 - (spark_w + 14 if spark_w else 0)
        v_txt, v_font, _ = _fit_single_line(
            val,
            max(80.0, val_max_w),
            _tpx(max(46, int(sh * 0.052)), font_mul, cap=96),
            _tpx(22, font_mul, cap=42),
            role="metric",
        )
        v_clr = _ensure_contrast(text_main, card_top, min_ratio=4.5, light_hex="FFFFFF", dark_hex="0F172A")
        _draw_optical_text(draw, kx0 + inner_pad, mid_cy, v_txt, font=v_font, fill=_rgba(v_clr, 255), align="left")

        if spark_w > 40:
            raw_spark = k.get("spark") if isinstance(k.get("spark"), list) else None
            if raw_spark and len(raw_spark) >= 3:
                sp_vals = [_coerce_float(sv, 0.5) for sv in raw_spark[:10]]
            else:
                trend_dir = -1.0 if delta.startswith("-") else 1.0
                base_curve = [0.22, 0.34, 0.30, 0.52, 0.64, 0.60, 0.88]
                if trend_dir < 0:
                    base_curve = [1.0 - v for v in base_curve]
                phase = (idx % 3) * 0.06
                sp_vals = [max(0.05, min(0.98, v + phase * (1 if j % 2 else -1))) for j, v in enumerate(base_curve)]
            s_min, s_max = min(sp_vals), max(sp_vals)
            s_span = max(1e-4, s_max - s_min)
            sx0 = kx1 - inner_pad - spark_w
            sy0 = mid_cy - int(kpi_h * 0.14)
            sy1 = mid_cy + int(kpi_h * 0.14)
            sh_p = max(16, sy1 - sy0)
            sp_pts = [
                (sx0 + (j / max(1, len(sp_vals) - 1)) * spark_w, sy1 - ((sv - s_min) / s_span) * sh_p)
                for j, sv in enumerate(sp_vals)
            ]
            sp_smooth = _catmull_rom_spline(sp_pts, samples_per_seg=10, min_y=float(sy0), max_y=float(sy1))
            sp_mask = Image.new("L", (spark_w + 2, sh_p + 2), 0)
            sp_poly = [(px - sx0, py - sy0) for px, py in sp_smooth] + [(spark_w, sh_p), (0, sh_p)]
            ImageDraw.Draw(sp_mask).polygon(sp_poly, fill=255)
            sp_grad = _make_linear_gradient(spark_w + 2, sh_p + 2, _rgba(accent_k, 80), _rgba(accent_k, 5))
            _apply_mask_and_composite(canvas, sp_grad, sp_mask, dest=(sx0, sy0))
            draw = ImageDraw.Draw(canvas, "RGBA")
            draw.line(sp_smooth, fill=_rgba(accent_k, 235), width=3)
            ex, ey = sp_smooth[-1]
            draw.ellipse((ex - 5, ey - 5, ex + 5, ey + 5), fill=_rgba(accent_k, 255), outline=_rgba(card_top, 255), width=2)

        # Bottom progress bar track + right-aligned percentage caption
        pct_str = f"{int(round(prog * 100))}%"
        pct_font = _pick_font(pct_str, _tpx(max(16, int(sh * 0.017)), font_mul, cap=32), role="bold")
        pct_w = _text_w(pct_font, pct_str) + 12
        bar_x0 = kx0 + inner_pad
        bar_x1 = int(kx1 - inner_pad - pct_w)
        bar_cy = kpi_y0 + int(kpi_h * 0.82)
        bar_h = max(12, int(kpi_h * 0.068))
        bar_y0 = int(bar_cy - bar_h * 0.5)
        _draw_optical_text(draw, kx1 - inner_pad, bar_cy, pct_str, font=pct_font, fill=_rgba(text_muted, 235), align="right")

        draw.rounded_rectangle((bar_x0, bar_y0, bar_x1, bar_y0 + bar_h), radius=bar_h // 2, fill=_rgba(track_bg, 255))
        fill_w = max(bar_h, int((bar_x1 - bar_x0) * prog))
        if fill_w > 0:
            fg_bar = _make_linear_gradient(
                fill_w, bar_h,
                _rgba(accent_k, 255),
                _rgba(mix_hex(accent_k, pri_ui, 0.55), 255),
                horizontal=True,
            )
            b_mask = Image.new("L", (fill_w, bar_h), 0)
            ImageDraw.Draw(b_mask).rounded_rectangle((0, 0, fill_w - 1, bar_h - 1), radius=bar_h // 2, fill=255)
            _apply_mask_and_composite(canvas, fg_bar, b_mask, dest=(bar_x0, bar_y0))
            draw = ImageDraw.Draw(canvas, "RGBA")
            tip_x = min(bar_x1 - bar_h // 2, bar_x0 + fill_w - bar_h // 2)
            draw.ellipse((tip_x - 3, bar_cy - 3, tip_x + 3, bar_cy + 3), fill=(255, 255, 255, 210))

    # Row 2 Split: Left Spline Chart Card + Right Event Alerts Timeline
    main_y0 = kpi_y0 + kpi_h + int(sh * 0.022)
    main_y1 = fy1 - int(sh * 0.024)
    main_h = main_y1 - main_y0
    split_gap = int(sw * 0.016)
    left_w = int((fw - pad_in * 2 - split_gap) * 0.605)
    right_w = (fw - pad_in * 2 - split_gap) - left_w
    lx0, lx1 = fx0 + pad_in, fx0 + pad_in + left_w
    rx0, rx1 = lx1 + split_gap, fx1 - pad_in

    # Left Chart Card
    _draw_elevated_card(
        canvas, (lx0, main_y0, lx1, main_y1),
        fill_top=_rgba(card_top, 255 if use_light else 232),
        fill_bot=_rgba(card_bot, 255 if use_light else 220),
        border_color=_rgba(card_bd, 230),
        border_w=2,
        radius=chrome["radius"] if use_light else 22,
        shadow_alpha=shadow_a,
        specular_alpha=85 if is_cyber_dark else 0,
        hud_brackets=(_rgba(pri_ui, 105), 16.0) if is_cyber_dark else None,
        glass_sheen=is_cyber_dark,
    )
    draw = ImageDraw.Draw(canvas, "RGBA")
    c_pad_x = int(left_w * 0.045)
    chart_hdr_cy = main_y0 + int(main_h * 0.088)
    c_title = str(clean.get("chart_title") or "核心时序指标趋势")
    s_label = str(clean.get("series_label") or "综合指数")
    sl_txt, sl_font, _ = _fit_single_line(
        s_label,
        left_w * 0.34,
        _tpx(max(19, int(sh * 0.020)), font_mul, cap=38),
        _tpx(14, font_mul, cap=28),
        role="bold",
    )
    sl_bg = mix_hex(card_top, pri_ui, 0.12 if use_light else 0.22)
    sl_fg = _ensure_contrast(pri_ui, sl_bg, min_ratio=4.3, light_hex="FFFFFF", dark_hex="0F172A")
    sl_box = _draw_pill_badge(
        draw, lx1 - c_pad_x, chart_hdr_cy - 20, sl_txt,
        font=sl_font, bg_rgba=_rgba(sl_bg, 255), fg_rgba=_rgba(sl_fg, 255),
        border_rgba=_rgba(pri_ui, 95), pad_x=20, height=40, align="right", dot_rgba=_rgba(pri_ui, 255),
    )
    ct_max_w = max(140.0, sl_box[0] - (lx0 + c_pad_x) - 22)
    ct_txt, ct_font, _ = _fit_single_line(
        c_title,
        ct_max_w,
        _tpx(max(28, int(sh * 0.029)), font_mul, cap=54),
        _tpx(18, font_mul, cap=34),
        role="bold",
    )
    _draw_optical_text(draw, lx0 + c_pad_x, chart_hdr_cy, ct_txt, font=ct_font, fill=_rgba(text_main, 255), align="left")
    draw.line([(lx0 + c_pad_x, main_y0 + int(main_h * 0.15)), (lx1 - c_pad_x, main_y0 + int(main_h * 0.15))], fill=_rgba(card_bd, 150), width=2)

    # Normalize chart points
    raw_pts = clean.get("points") if isinstance(clean.get("points"), list) else []
    pts_norm: list[tuple[str, float]] = []
    for pi, p in enumerate(raw_pts):
        if isinstance(p, dict):
            pl = str(p.get("label") or p.get("name") or p.get("x") or f"T{pi + 1}")
            pv = _coerce_float(p.get("value", p.get("y", p.get("val", 0.0))), 0.0)
            pts_norm.append((pl, pv))
        elif isinstance(p, (int, float)):
            pts_norm.append((f"P{pi + 1}", float(p)))
    if len(pts_norm) < 2:
        pts_norm = [("09:00", 62.0), ("10:00", 74.0), ("11:00", 71.0), ("12:00", 85.0), ("13:00", 92.0), ("14:00", 88.0), ("15:00", 96.0)]

    vals = [v for _, v in pts_norm]
    y_lo, y_hi, y_ticks = _nice_axis_ticks(min(vals), max(vals), target_ticks=5)

    px0 = lx0 + int(left_w * 0.118)
    px1 = lx1 - c_pad_x - 16
    plot_pad_x = int(left_w * 0.022)
    plot_x0 = px0 + plot_pad_x
    plot_x1 = px1 - plot_pad_x
    py0 = main_y0 + int(main_h * 0.21)
    py1 = main_y1 - int(main_h * 0.125)
    pw_plot = max(80, plot_x1 - plot_x0)
    ph_plot = max(60, py1 - py0)

    # Horizontal dotted gridlines & nice Y-axis labels
    y_font = _pick_font("0123456789.,", _tpx(max(18, int(sh * 0.018)), font_mul, cap=34), role="medium")
    for gi, y_val in enumerate(y_ticks):
        frac = (y_val - y_lo) / max(1e-6, y_hi - y_lo)
        gy = int(py1 - frac * ph_plot)
        if gi == 0:
            draw.line([(px0, gy), (px1, gy)], fill=_rgba(grid_line, 225 if use_light else 175), width=2)
        else:
            _draw_dotted_line(draw, px0, gy, px1, gy, fill=_rgba(grid_line, 195 if use_light else 135), width=2, dash=7, gap=7)
        _draw_optical_text(draw, px0 - 16, gy, _format_axis_num(y_val), font=y_font, fill=_rgba(text_muted, 230), align="right")

    # Map points to plot pixels
    n_p = len(pts_norm)
    xy_pts: list[tuple[float, float]] = []
    for idx, (_, val) in enumerate(pts_norm):
        fx = idx / max(1, n_p - 1)
        fy = (val - y_lo) / max(1e-6, y_hi - y_lo)
        xy_pts.append((plot_x0 + fx * pw_plot, py1 - fy * ph_plot))

    spline_pts = _catmull_rom_spline(xy_pts, samples_per_seg=28, min_y=float(py0), max_y=float(py1))
    # Multi-stop area fill under spline
    area_w = max(8, (px1 - px0) + 4)
    area_h = ph_plot + 2
    area_mask = Image.new("L", (area_w, area_h), 0)
    shifted_poly = [(sx - px0, sy - py0) for sx, sy in spline_pts] + [(plot_x1 - px0, ph_plot), (plot_x0 - px0, ph_plot)]
    ImageDraw.Draw(area_mask).polygon(shifted_poly, fill=255)
    area_grad = _make_multi_stop_gradient(
        area_w, area_h,
        [
            (0.0, _rgba(pri_ui, 118 if use_light else 142)),
            (0.55, _rgba(pri_ui, 42 if use_light else 56)),
            (1.0, _rgba(pri_ui, 4)),
        ],
    )
    _apply_mask_and_composite(canvas, area_grad, area_mask, dest=(px0, py0))

    # Peak vertical drop crosshair line
    peak_idx = max(range(n_p), key=lambda i: pts_norm[i][1])
    pk_x, pk_y = xy_pts[peak_idx]
    draw = ImageDraw.Draw(canvas, "RGBA")
    _draw_dotted_line(draw, pk_x, pk_y + 10, pk_x, py1, fill=_rgba(pri_ui, 155), width=2, dash=6, gap=6)

    # Glow stroke (cyber_3d only) + main crisp spline curve
    if is_cyber_dark:
        glow_ov = Image.new("RGBA", (area_w + 48, ph_plot + 48), (0, 0, 0, 0))
        shifted_glow = [(sx - px0 + 24, sy - py0 + 24) for sx, sy in spline_pts]
        ImageDraw.Draw(glow_ov).line(shifted_glow, fill=_rgba(pri_ui, 108), width=13)
        glow_ov = glow_ov.filter(ImageFilter.GaussianBlur(6))
        _composite_rgba_patch(canvas, glow_ov, dest=(px0 - 24, py0 - 24))

    draw = ImageDraw.Draw(canvas, "RGBA")
    draw.line(spline_pts, fill=_rgba(pri_ui, 255), width=6, joint="curve")

    # Data nodes, X-axis labels, and non-overlapping PEAK callout badge
    x_slot_w = pw_plot / max(1, n_p)
    lbl_step = 1 if n_p <= 9 else math.ceil(n_p / 8)
    for idx, (lbl, val) in enumerate(pts_norm):
        cx_p, cy_p = xy_pts[idx]
        if idx == peak_idx:
            draw.ellipse((cx_p - 19, cy_p - 19, cx_p + 19, cy_p + 19), fill=_rgba(pri_ui, 55))
            draw.ellipse((cx_p - 12, cy_p - 12, cx_p + 12, cy_p + 12), fill=_rgba(card_top, 255), outline=_rgba(pri_ui, 255), width=5)
            draw.ellipse((cx_p - 4, cy_p - 4, cx_p + 4, cy_p + 4), fill=_rgba(pri_ui, 255))
            pk_str = f"PEAK {_format_axis_num(val)}"
            pk_font = _pick_font(pk_str, _tpx(max(18, int(sh * 0.018)), font_mul, cap=34), role="bold")
            pk_w = _text_w(pk_font, pk_str) + 34
            # Anchor callout above peak when room permits, shifted horizontally away from edges
            pk_cx = max(px0 + pk_w * 0.5 + 4, min(px1 - pk_w * 0.5 - 4, cx_p))
            place_below = cy_p - py0 < 62
            pk_top = (cy_p + 26) if place_below else max(py0 - 12, cy_p - 70)
            pk_fg = _ensure_contrast("FFFFFF", pri_ui, min_ratio=4.5, light_hex="FFFFFF", dark_hex="0F172A")
            # Pointer stem to peak marker
            stem_y = pk_top if place_below else (pk_top + 42)
            draw.line([(cx_p, cy_p + (14 if place_below else -14)), (pk_cx, stem_y)], fill=_rgba(pri_ui, 210), width=3)
            _draw_pill_badge(
                draw, pk_cx, pk_top, pk_str, font=pk_font,
                bg_rgba=_rgba(pri_ui, 250), fg_rgba=_rgba(pk_fg, 255),
                border_rgba=_rgba("FFFFFF", 140), pad_x=18, height=42, align="center",
            )
        else:
            draw.ellipse((cx_p - 8, cy_p - 8, cx_p + 8, cy_p + 8), fill=_rgba(card_top, 255), outline=_rgba(pri_ui, 255), width=4)

        if idx % lbl_step == 0 or idx == n_p - 1:
            xl_txt, xl_font, _ = _fit_single_line(
                lbl,
                max(44.0, x_slot_w * 0.92),
                _tpx(max(18, int(sh * 0.018)), font_mul, cap=34),
                _tpx(13, font_mul, cap=24),
                role="medium",
            )
            _draw_optical_text(draw, cx_p, py1 + int(main_h * 0.062), xl_txt, font=xl_font, fill=_rgba(text_muted, 240), align="center")

    # Right Panel: Event Alerts Timeline
    _draw_elevated_card(
        canvas, (rx0, main_y0, rx1, main_y1),
        fill_top=_rgba(card_top, 255 if use_light else 232),
        fill_bot=_rgba(card_bot, 255 if use_light else 220),
        border_color=_rgba(card_bd, 230),
        border_w=2,
        radius=chrome["radius"] if use_light else 22,
        shadow_alpha=shadow_a,
        specular_alpha=85 if is_cyber_dark else 0,
        hud_brackets=(_rgba(acc_ui, 105), 16.0) if is_cyber_dark else None,
        glass_sheen=is_cyber_dark,
    )
    draw = ImageDraw.Draw(canvas, "RGBA")
    r_pad = int(right_w * 0.052)
    raw_alerts = clean.get("alerts") if isinstance(clean.get("alerts"), list) else []
    if not raw_alerts:
        raw_alerts = [
            {"title": "推理集群自动扩缩容完成", "meta": "2 分钟前 | 节点池 A", "status": "正常", "level": "ok"},
            {"title": "多模态特征缓存命中率波动", "meta": "14 分钟前 | 华东节点", "status": "关注", "level": "warn"},
            {"title": "端到端全链路压测通过", "meta": "42 分钟前 | CI/CD 流水线", "status": "已验证", "level": "ok"},
        ]
    alerts = raw_alerts[:5]

    a_hdr_title = str(clean.get("alerts_title") or "实时事件与告警流")
    cnt_txt = f"{len(alerts)} 项"
    cnt_font = _pick_font(cnt_txt, _tpx(max(18, int(sh * 0.019)), font_mul, cap=36), role="bold")
    cnt_bg = mix_hex(card_top, acc_ui, 0.14 if use_light else 0.24)
    cnt_fg = _ensure_contrast(acc_ui, cnt_bg, min_ratio=4.3, light_hex="FFFFFF", dark_hex="0F172A")
    cb = _draw_pill_badge(
        draw, rx1 - r_pad, chart_hdr_cy - 19, cnt_txt,
        font=cnt_font, bg_rgba=_rgba(cnt_bg, 255), fg_rgba=_rgba(cnt_fg, 255),
        border_rgba=_rgba(acc_ui, 95), pad_x=18, height=38, align="right",
    )
    at_max_w = max(120.0, cb[0] - (rx0 + r_pad) - 18)
    at_txt, at_font, _ = _fit_single_line(
        a_hdr_title,
        at_max_w,
        _tpx(max(28, int(sh * 0.029)), font_mul, cap=54),
        _tpx(18, font_mul, cap=34),
        role="bold",
    )
    _draw_optical_text(draw, rx0 + r_pad, chart_hdr_cy, at_txt, font=at_font, fill=_rgba(text_main, 255), align="left")
    draw.line([(rx0 + r_pad, main_y0 + int(main_h * 0.15)), (rx1 - r_pad, main_y0 + int(main_h * 0.15))], fill=_rgba(card_bd, 150), width=2)

    list_y0 = main_y0 + int(main_h * 0.185)
    list_y1 = main_y1 - int(main_h * 0.042)
    n_a = len(alerts)
    row_gap = int(main_h * 0.022)
    avail_list_h = list_y1 - list_y0
    max_row_h = int(main_h * 0.22)
    row_h = min(max_row_h, int((avail_list_h - row_gap * max(0, n_a - 1)) / max(1, n_a)))
    used_list_h = n_a * row_h + max(0, n_a - 1) * row_gap
    list_start_y = list_y0 + max(0, int((avail_list_h - used_list_h) * 0.25))

    if n_a >= 2:
        spine_x = rx0 + r_pad + 18
        draw.line(
            [(spine_x, list_start_y + row_h * 0.5), (spine_x, list_start_y + (n_a - 1) * (row_h + row_gap) + row_h * 0.5)],
            fill=_rgba(card_bd, 210), width=3,
        )

    level_map = {
        "ok": "10B981",
        "success": "10B981",
        "pass": "10B981",
        "warn": "F59E0B",
        "warning": "F59E0B",
        "alert": "EF4444",
        "error": "EF4444",
        "critical": "EF4444",
    }

    for idx, al in enumerate(alerts):
        if not isinstance(al, dict):
            al = {"title": str(al), "meta": "", "status": "INFO", "level": "ok"}
        ry0 = list_start_y + idx * (row_h + row_gap)
        ry1 = ry0 + row_h
        lvl_key = str(al.get("level") or al.get("severity") or al.get("type") or "ok").strip().lower()
        lvl_hex = level_map.get(lvl_key, pri_ui)

        row_bg_top = mix_hex(card_top, lvl_hex, 0.05 if use_light else 0.13)
        row_bg_bot = mix_hex(card_bot, lvl_hex, 0.08 if use_light else 0.16)
        row_bd = _ensure_border_separation(mix_hex(card_bd, lvl_hex, 0.35), card_top, accent_hex=lvl_hex, light_mode=use_light, min_ratio=1.35)
        _draw_elevated_card(
            canvas, (rx0 + r_pad + 42, ry0, rx1 - r_pad, ry1),
            fill_top=_rgba(row_bg_top, 248 if use_light else 225),
            fill_bot=_rgba(row_bg_bot, 248 if use_light else 215),
            border_color=_rgba(row_bd, 195),
            border_w=2,
            radius=15,
            shadow_alpha=0,
            left_bar=(_rgba(lvl_hex, 235), 6),
            specular_alpha=45 if not use_light else 0,
        )
        draw = ImageDraw.Draw(canvas, "RGBA")

        dot_cx = rx0 + r_pad + 18
        dot_cy = (ry0 + ry1) * 0.5
        draw.ellipse((dot_cx - 14, dot_cy - 14, dot_cx + 14, dot_cy + 14), fill=_rgba(lvl_hex, 62))
        draw.ellipse((dot_cx - 8, dot_cy - 8, dot_cx + 8, dot_cy + 8), fill=_rgba(lvl_hex, 255), outline=_rgba(card_top, 255), width=2)

        st_str = str(al.get("status") or al.get("tag") or "正常")
        st_bg = mix_hex(card_top, lvl_hex, 0.16 if use_light else 0.28)
        st_fg = _ensure_contrast(lvl_hex, st_bg, min_ratio=4.3, light_hex="FFFFFF", dark_hex="0F172A")
        st_txt, st_font, _ = _fit_single_line(
            st_str,
            right_w * 0.22,
            _tpx(max(18, int(sh * 0.018)), font_mul, cap=34),
            _tpx(13, font_mul, cap=24),
            role="bold",
        )
        st_box = _draw_pill_badge(
            draw, rx1 - r_pad - 18, dot_cy - 18, st_txt,
            font=st_font, bg_rgba=_rgba(st_bg, 255), fg_rgba=_rgba(st_fg, 255),
            border_rgba=_rgba(lvl_hex, 105), pad_x=16, height=36, align="right",
        )

        tx_left = rx0 + r_pad + 64
        tx_max_w = max(80.0, st_box[0] - tx_left - 16)
        a_title = str(al.get("title") or al.get("message") or al.get("text") or "系统事件")
        a_meta = str(al.get("meta") or al.get("time") or al.get("detail") or "")
        title_h_budget = row_h * (0.54 if a_meta else 0.78)
        tl_lines, tl_font, _, tl_lh = _fit_multiline(
            a_title, tx_max_w, title_h_budget, _tpx(max(22, int(sh * 0.021)), font_mul, cap=40), _tpx(15, font_mul, cap=28), role="bold", line_spacing=1.18,
        )
        if len(tl_lines) > 2:
            tl_lines = tl_lines[:2]
            tl_lines[-1] = _ellipsize(tl_lines[-1], tl_font, tx_max_w)
        total_txt_h = len(tl_lines) * tl_lh + (28 if a_meta else 0)
        start_ty = ry0 + max(10.0, (row_h - total_txt_h) * 0.5)
        tl_clr = _ensure_contrast(text_main, row_bg_top, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
        _draw_lines(draw, tx_left, start_ty, tl_lines, tl_font, tl_lh, _rgba(tl_clr, 255))
        if a_meta:
            m_txt, m_font, _ = _fit_single_line(
                a_meta,
                tx_max_w,
                _tpx(max(18, int(sh * 0.017)), font_mul, cap=32),
                _tpx(13, font_mul, cap=24),
                role="regular",
            )
            m_clr = _muted_text_on(text_muted, row_bg_top, light_mode=use_light)
            draw.text((tx_left, start_ty + len(tl_lines) * tl_lh + 6), m_txt, font=m_font, fill=_rgba(m_clr, 240), anchor="lt")

    return _finalize_png(canvas, out_size)


# ---------------------------------------------------------------------------
# 2. Layered Architecture Blueprint
# ---------------------------------------------------------------------------

def render_arch_blueprint(
    props: dict[str, Any],
    *,
    style: str = "neon_blue",
    mode: str = "flagship_3d",
    size: tuple[int, int] | None = None,
    design_world: str | None = None,
    slot_box_pt: tuple[float, float] | None = None,
    density_tier: str = "auto",
) -> bytes:
    """Render a 2x-supersampled layered technical architecture blueprint PNG."""
    clean = sanitize_props(props or {})
    palette, norm_mode = _resolve_theme_palette(style, mode)
    world = resolve_design_world(style, norm_mode, design_world or clean.get("design_world"))
    chrome = _world_card_chrome(world)
    light_mode = (world != "cyber_3d") or (not palette.is_dark_stage)
    is_cyber = (world == "cyber_3d") and (not light_mode)

    tier = resolve_visual_card_tier(slot_box_pt, density_tier)
    out_size = _resolve_card_output_size(tier, size, slot_box_pt)
    if tier == "micro":
        return _render_micro_summary_card("arch_blueprint", clean, palette, out_size, design_world=world)
    if tier == "compact":
        clean = _compact_props_for_tier("arch_blueprint", clean)

    sw, sh, font_mul = _resolve_virtual_canvas(tier, out_size)
    eff_stage = "F8FAFC" if (light_mode and palette.is_dark_stage) else palette.stage_bg
    eff_stage_alt = "EEF2F6" if (light_mode and palette.is_dark_stage) else palette.stage_bg_alt
    eff_card_bg = "FFFFFF" if (light_mode and palette.is_dark_stage) else palette.card_bg
    eff_text_main = "0F172A" if (light_mode and palette.is_dark_stage) else palette.text_main
    eff_text_muted = "475569" if (light_mode and palette.is_dark_stage) else palette.text_muted
    eff_card_bd = _ensure_border_separation(
        "CBD5E1" if (light_mode and palette.is_dark_stage) else palette.card_border,
        eff_stage,
        accent_hex=palette.primary,
        light_mode=light_mode,
        min_ratio=1.38,
    )

    canvas = Image.new("RGB", (sw, sh), (255, 255, 255))
    _draw_backdrop(canvas, palette, light_mode=light_mode, show_grid=chrome["show_grid"], design_world=world)
    draw = ImageDraw.Draw(canvas, "RGBA")

    content_y0 = _draw_header_block(
        canvas, draw, palette=palette, light_mode=light_mode, sw=sw, sh=sh,
        kicker="ARCHITECTURE",
        title=str(clean.get("title") or "系统分层技术架构蓝图"),
        subtitle=str(clean.get("subtitle") or "解耦编排 | 弹性扩展 | 全链路可观测"),
        design_world=world,
        font_mul=font_mul,
    )

    pad_x = int(sw * 0.036)
    content_y1 = int(sh * 0.945)
    raw_layers = clean.get("layers") if isinstance(clean.get("layers"), list) else []
    if not raw_layers:
        raw_layers = [
            {"name": "应用交互层", "nodes": ["多端门户", "智能编排台", "实时看板"]},
            {"name": "核心服务层", "nodes": ["任务调度器", "向量检索引擎", "流式推理网关", "策略路由"]},
            {"name": "基础设施层", "nodes": ["分布式计算集群", "混合对象存储", "全链路监控总线"]},
        ]
    layers = raw_layers[: (3 if tier == "compact" else 4)]

    pillar = clean.get("side_pillar") if isinstance(clean.get("side_pillar"), dict) else None
    has_pillar = bool(pillar and (pillar.get("title") or pillar.get("items")))

    pillar_w = int(sw * 0.195) if has_pillar else 0
    pillar_gap = int(sw * 0.024) if has_pillar else 0
    layers_x0 = pad_x
    layers_x1 = sw - pad_x - (pillar_w + pillar_gap if has_pillar else 0)
    layers_w = layers_x1 - layers_x0

    n_layers = len(layers)
    arrow_gap = int(sh * 0.052)
    layer_h = int((content_y1 - content_y0 - arrow_gap * max(0, n_layers - 1)) / max(1, n_layers))

    # Build harmonious tier accents with strong adjacent hue separation
    base_accents = _distinct_tier_accents(palette, light_mode=light_mode, bg_hex=eff_card_bg)
    tier_icons = ("network", "chip", "database", "stack")

    layer_boxes: list[tuple[int, int, int, int, str, list[tuple[int, int, int, int]]]] = []
    for li, layer in enumerate(layers):
        if not isinstance(layer, dict):
            layer = {"name": f"Layer {li + 1}", "nodes": [str(layer)]}
        ly0 = content_y0 + li * (layer_h + arrow_gap)
        ly1 = ly0 + layer_h
        raw_acc = base_accents[li % len(base_accents)]
        layer_accent = raw_acc if light_mode else mix_hex(raw_acc, palette.accent, 0.25)

        lane_top = "FFFFFF" if world == "academic_editorial" else (eff_card_bg if light_mode else mix_hex(eff_card_bg, eff_stage_alt, 0.22))
        lane_bot = "FFFFFF" if world == "academic_editorial" else mix_hex(eff_card_bg, eff_stage_alt, 0.58)
        lane_bd_raw = eff_card_bd if world in ("clean_saas", "academic_editorial") else mix_hex(eff_card_bd, layer_accent, 0.28)
        lane_bd = _ensure_border_separation(lane_bd_raw, eff_stage, accent_hex=layer_accent, light_mode=light_mode, min_ratio=1.38)
        _draw_elevated_card(
            canvas, (layers_x0, ly0, layers_x1, ly1),
            fill_top=_rgba(lane_top, 250 if light_mode else 228),
            fill_bot=_rgba(lane_bot, 250 if light_mode else 218),
            border_color=_rgba(lane_bd, 235),
            border_w=chrome["border_w"],
            radius=chrome["radius"],
            shadow_alpha=chrome["shadow_alpha"],
            glow_color=layer_accent if is_cyber else None,
            glow_alpha=32,
            left_bar=(_rgba(layer_accent, 255), chrome["left_bar_w"]),
            specular_alpha=chrome["specular_alpha"] if is_cyber else 0,
            hud_brackets=(_rgba(layer_accent, 115), 14.0) if (is_cyber and chrome["use_hud"]) else None,
            glass_sheen=is_cyber and chrome["use_sheen"],
        )

        # Left Tier Identity Capsule
        tag_w = int(layers_w * 0.172)
        tx0, ty0, tx1, ty1 = layers_x0 + 24, ly0 + 18, layers_x0 + tag_w, ly1 - 18
        tag_bg = mix_hex(eff_card_bg, layer_accent, 0.10 if light_mode else 0.18)
        tag_bd_raw = eff_card_bd if world == "academic_editorial" else mix_hex(eff_card_bd, layer_accent, 0.55)
        tag_bd = _ensure_border_separation(tag_bd_raw, lane_top, accent_hex=layer_accent, light_mode=light_mode, min_ratio=1.35)
        _draw_elevated_card(
            canvas, (tx0, ty0, tx1, ty1),
            fill_top=_rgba(tag_bg, 255),
            fill_bot=_rgba(mix_hex(tag_bg, eff_card_bg, 0.35), 255),
            border_color=_rgba(tag_bd, 220),
            border_w=2,
            radius=max(8, chrome["radius"] - 6),
            shadow_alpha=0,
            specular_alpha=65 if is_cyber else 0,
        )
        draw = ImageDraw.Draw(canvas, "RGBA")
        idx_lbl = f"L{li + 1:02d}"
        idx_font = _pick_font(idx_lbl, _tpx(max(18, int(sh * 0.019)), font_mul, cap=36), role="bold")
        idx_fg = _ensure_contrast("FFFFFF", layer_accent, min_ratio=4.5, light_hex="FFFFFF", dark_hex="0F172A")
        badge_box = _draw_pill_badge(
            draw, (tx0 + tx1) * 0.5, ty0 + 18, idx_lbl, font=idx_font,
            bg_rgba=_rgba(layer_accent, 245), fg_rgba=_rgba(idx_fg, 255),
            pad_x=18, height=34, align="center",
        )
        # Tier micro-icon + name
        icon_r = min(17.0, (ty1 - ty0) * 0.12)
        icon_y = badge_box[3] + icon_r + 12
        _draw_micro_icon(draw, (tx0 + tx1) * 0.5, icon_y, icon_r, tier_icons[li % len(tier_icons)], _rgba(layer_accent, 235), stroke=3)

        l_name = str(layer.get("name") or layer.get("label") or layer.get("title") or f"架构层 {li + 1}")
        name_top = icon_y + icon_r + 10
        name_h = max(32.0, ty1 - name_top - 10)
        ln_lines, ln_font, _, ln_lh = _fit_multiline(
            l_name, (tx1 - tx0) - 22, name_h, _tpx(max(24, int(sh * 0.024)), font_mul, cap=46), _tpx(15, font_mul, cap=28), role="bold", line_spacing=1.20,
        )
        ln_clr = _ensure_contrast(eff_text_main, tag_bg, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
        ln_y = name_top + max(0.0, (name_h - len(ln_lines) * ln_lh) * 0.45)
        _draw_lines(draw, tx0 + 11, ln_y, ln_lines, ln_font, ln_lh, _rgba(ln_clr, 255), align="center", box_w=(tx1 - tx0) - 22)

        # Nodes grid inside right area of lane
        raw_nodes = layer.get("nodes") or layer.get("items") or layer.get("modules") or []
        if not isinstance(raw_nodes, list):
            raw_nodes = [raw_nodes]
        nodes = raw_nodes[: (3 if tier == "compact" else 8)] if raw_nodes else ["核心模块"]
        nx_area0 = tx1 + int(layers_w * 0.020)
        nx_area1 = layers_x1 - int(layers_w * 0.020)
        n_nodes = len(nodes)
        cols = n_nodes if n_nodes <= 4 else math.ceil(n_nodes / 2)
        rows = math.ceil(n_nodes / cols)
        ngap_x = int(layers_w * 0.014)
        ngap_y = int(layer_h * 0.08)
        node_w = (nx_area1 - nx_area0 - ngap_x * max(0, cols - 1)) / max(1, cols)

        # Cap single-row node height so cards feel compact & architectural instead of empty vertical walls
        max_single_node_h = int(layer_h * 0.72)
        raw_node_h = (layer_h - 36 - ngap_y * max(0, rows - 1)) / max(1, rows)
        node_h = min(max_single_node_h, raw_node_h) if rows == 1 else raw_node_h
        total_nodes_h = rows * node_h + max(0, rows - 1) * ngap_y
        nodes_y0 = ly0 + (layer_h - total_nodes_h) * 0.5

        # Subtle horizontal bus wire behind each row of nodes
        for r_i in range(rows):
            bus_y = int(nodes_y0 + r_i * (node_h + ngap_y) + node_h * 0.5)
            draw.line([(nx_area0 + 16, bus_y), (nx_area1 - 16, bus_y)], fill=_rgba(layer_accent, 95), width=3)

        node_rects: list[tuple[int, int, int, int]] = []
        for ni, node in enumerate(nodes):
            r_i, c_i = ni // cols, ni % cols
            nx0 = int(nx_area0 + c_i * (node_w + ngap_x))
            ny0 = int(nodes_y0 + r_i * (node_h + ngap_y))
            nx1 = int(nx0 + node_w)
            ny1 = int(ny0 + node_h)
            node_rects.append((nx0, ny0, nx1, ny1))

            if isinstance(node, dict):
                n_title = str(node.get("title") or node.get("name") or node.get("label") or f"节点 {ni + 1}")
                n_sub = str(node.get("detail") or node.get("desc") or "")
            else:
                n_title = str(node)
                n_sub = ""

            node_top = "FFFFFF" if light_mode else mix_hex(eff_card_bg, palette.dark, 0.38)
            node_bot = ("FFFFFF" if world == "academic_editorial" else mix_hex("F8FAFC", eff_stage_alt, 0.45)) if light_mode else mix_hex(palette.dark, eff_card_bg, 0.55)
            node_bd_raw = eff_card_bd if world in ("clean_saas", "academic_editorial") else mix_hex(eff_card_bd, layer_accent, 0.45)
            node_bd = _ensure_border_separation(node_bd_raw, lane_top, accent_hex=layer_accent, light_mode=light_mode, min_ratio=1.38)
            _draw_elevated_card(
                canvas, (nx0, ny0, nx1, ny1),
                fill_top=_rgba(node_top, 252 if light_mode else 242),
                fill_bot=_rgba(node_bot, 252 if light_mode else 235),
                border_color=_rgba(node_bd, 230),
                border_w=2,
                radius=max(8, chrome["radius"] - 6),
                shadow_alpha=min(14, chrome["shadow_alpha"]) if light_mode else 0,
                top_bar=(_rgba(layer_accent, 235), _rgba(mix_hex(layer_accent, palette.primary, 0.45), 235), chrome["top_bar_h"]),
                specular_alpha=75 if is_cyber else 0,
                glass_sheen=is_cyber and chrome["use_sheen"],
            )
            draw = ImageDraw.Draw(canvas, "RGBA")

            # Micro header strip inside node: tiny module code chip + active status dot
            code_str = f"{li + 1}.{ni + 1}"
            code_font = _pick_font(code_str, _tpx(max(14, int(sh * 0.015)), font_mul, cap=28), role="bold")
            code_bg = mix_hex(node_top, layer_accent, 0.14 if light_mode else 0.25)
            code_fg = harmonious_text_color_on(code_bg, palette, min_ratio=4.6) if light_mode else _ensure_contrast(layer_accent, code_bg, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
            _draw_pill_badge(
                draw, nx0 + 16, ny0 + 16, code_str, font=code_font,
                bg_rgba=_rgba(code_bg, 245), fg_rgba=_rgba(code_fg, 255),
                pad_x=11, height=26, align="left",
            )
            draw.ellipse((nx1 - 28, ny0 + 22, nx1 - 16, ny0 + 34), fill=_rgba(layer_accent, 55))
            draw.ellipse((nx1 - 25, ny0 + 25, nx1 - 19, ny0 + 31), fill=_rgba(layer_accent, 235))

            pad_n = 18
            avail_nw = max(40.0, (nx1 - nx0) - pad_n * 2)
            body_top = ny0 + 46
            avail_nh = max(24.0, ny1 - body_top - 18)
            if n_sub:
                nt_lines, nt_font, _, nt_lh = _fit_multiline(
                    n_title, avail_nw, avail_nh * 0.52, _tpx(max(22, int(sh * 0.022)), font_mul, cap=42), _tpx(14, font_mul, cap=26), role="bold", line_spacing=1.18,
                )
                ns_lines, ns_font, _, ns_lh = _fit_multiline(
                    n_sub, avail_nw, avail_nh * 0.42, _tpx(max(18, int(sh * 0.017)), font_mul, cap=34), _tpx(13, font_mul, cap=24), role="regular", line_spacing=1.18,
                )
                nt_clr = _ensure_contrast(eff_text_main, node_top, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
                ns_clr = _muted_text_on(eff_text_muted, node_top, light_mode=light_mode)
                tot_h = len(nt_lines) * nt_lh + len(ns_lines) * ns_lh + 6
                sy_n = body_top + max(0.0, (avail_nh - tot_h) * 0.45)
                _draw_lines(draw, nx0 + pad_n, sy_n, nt_lines, nt_font, nt_lh, _rgba(nt_clr, 255), align="center", box_w=avail_nw)
                _draw_lines(draw, nx0 + pad_n, sy_n + len(nt_lines) * nt_lh + 6, ns_lines, ns_font, ns_lh, _rgba(ns_clr, 245), align="center", box_w=avail_nw)
            else:
                nt_lines, nt_font, _, nt_lh = _fit_multiline(
                    n_title, avail_nw, avail_nh * 0.78, _tpx(max(24, int(sh * 0.024)), font_mul, cap=46), _tpx(14, font_mul, cap=28), role="bold", line_spacing=1.20,
                )
                nt_clr = _ensure_contrast(eff_text_main, node_top, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
                sy_n = body_top + max(0.0, (avail_nh - len(nt_lines) * nt_lh) * 0.42)
                _draw_lines(draw, nx0 + pad_n, sy_n, nt_lines, nt_font, nt_lh, _rgba(nt_clr, 255), align="center", box_w=avail_nw)
                # Subtle architectural bottom interface accent bar
                bar_cx = (nx0 + nx1) * 0.5
                bar_hw = min(34.0, avail_nw * 0.22)
                draw.rounded_rectangle((bar_cx - bar_hw, ny1 - 14, bar_cx + bar_hw, ny1 - 10), radius=2, fill=_rgba(layer_accent, 145))

        layer_boxes.append((layers_x0, ly0, layers_x1, ly1, layer_accent, node_rects))

    # Inter-layer glowing orthogonal data-bus connectors docked to layer/column midpoints
    for li in range(len(layer_boxes) - 1):
        _, _, _, top_ly1, top_acc, top_nodes = layer_boxes[li]
        _, bot_ly0, _, _, bot_acc, bot_nodes = layer_boxes[li + 1]
        ay0 = top_ly1 + 3
        ay1 = bot_ly0 - 4
        # Pick 3 balanced column anchors derived from actual nodes (left, center, right)
        if top_nodes:
            anchors_x = sorted({
                (top_nodes[0][0] + top_nodes[0][2]) * 0.5,
                (top_nodes[len(top_nodes) // 2][0] + top_nodes[len(top_nodes) // 2][2]) * 0.5,
                (top_nodes[-1][0] + top_nodes[-1][2]) * 0.5,
            })
        else:
            anchors_x = [layers_x0 + layers_w * f for f in (0.35, 0.58, 0.81)]
        conn_clr = mix_hex(top_acc, bot_acc, 0.45)
        for ax in anchors_x:
            _draw_vector_arrow(
                canvas,
                [(ax, ay0), (ax, ay1)],
                conn_clr,
                width=4,
                head_len=16.0,
                head_w=10.0,
                glow=is_cyber,
                alpha=235,
                start_socket=True,
            )

    # Optional Right Governance / Security Side Pillar with horizontal bus taps
    if has_pillar and pillar is not None:
        px0 = layers_x1 + pillar_gap
        px1 = sw - pad_x
        p_acc = palette.accent if not light_mode else palette.primary

        # Horizontal bus taps linking each layer's right edge to the side pillar
        for _, ly0, lx1_b, ly1, l_acc, _ in layer_boxes:
            tap_y = (ly0 + ly1) * 0.5
            _draw_vector_arrow(
                canvas,
                [(lx1_b + 3, tap_y), (px0 - 4, tap_y)],
                l_acc,
                width=3,
                head_len=12.0,
                head_w=8.0,
                glow=is_cyber,
                alpha=215,
                start_socket=True,
            )

        pillar_bd_raw = eff_card_bd if world in ("clean_saas", "academic_editorial") else p_acc
        pillar_bd = _ensure_border_separation(pillar_bd_raw, eff_stage, accent_hex=p_acc, light_mode=light_mode, min_ratio=1.38)
        _draw_elevated_card(
            canvas, (px0, content_y0, px1, content_y1),
            fill_top=_rgba("FFFFFF" if world == "academic_editorial" else mix_hex(eff_card_bg, palette.primary, 0.08 if light_mode else 0.28), 250 if light_mode else 235),
            fill_bot=_rgba(eff_card_bg, 250 if light_mode else 222),
            border_color=_rgba(pillar_bd, 215),
            border_w=chrome["border_w"],
            radius=chrome["radius"],
            shadow_alpha=chrome["shadow_alpha"],
            glow_color=p_acc if is_cyber else None,
            glow_alpha=42,
            top_bar=(_rgba(palette.primary, 255), _rgba(palette.accent, 255), chrome["top_bar_h"]),
            specular_alpha=chrome["specular_alpha"] if is_cyber else 0,
            hud_brackets=(_rgba(p_acc, 130), 16.0) if (is_cyber and chrome["use_hud"]) else None,
            glass_sheen=is_cyber and chrome["use_sheen"],
        )
        draw = ImageDraw.Draw(canvas, "RGBA")
        p_pad = 22
        # Shield emblem above pillar title
        sh_cx = (px0 + px1) * 0.5
        sh_cy = content_y0 + 46
        draw.ellipse((sh_cx - 26, sh_cy - 26, sh_cx + 26, sh_cy + 26), fill=_rgba(p_acc, 32 if light_mode else 52), outline=_rgba(p_acc, 150), width=2)
        _draw_micro_icon(draw, sh_cx, sh_cy, 15, "shield", _rgba(p_acc, 255), stroke=3)

        p_title = str(pillar.get("title") or "全栈支撑体系")
        pt_lines, pt_font, _, pt_lh = _fit_multiline(
            p_title, (px1 - px0) - p_pad * 2, sh * 0.075, _tpx(max(24, int(sh * 0.024)), font_mul, cap=46), _tpx(15, font_mul, cap=28), role="bold", line_spacing=1.18,
        )
        pt_clr = _ensure_contrast(p_acc, eff_card_bg, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
        pt_y = content_y0 + 84
        _draw_lines(draw, px0 + p_pad, pt_y, pt_lines, pt_font, pt_lh, _rgba(pt_clr, 255), align="center", box_w=(px1 - px0) - p_pad * 2)

        div_py = int(pt_y + len(pt_lines) * pt_lh + 12)
        draw.line([(px0 + p_pad, div_py), (px1 - p_pad, div_py)], fill=_rgba(p_acc, 110), width=2)

        raw_p_items = pillar.get("items") if isinstance(pillar.get("items"), list) else []
        p_items = raw_p_items[: (3 if tier == "compact" else 6)] or ["统一鉴权", "审计追踪", "容灾调度"]
        pi_y0 = div_py + 18
        pi_y1 = content_y1 - 24
        pi_gap = 16
        avail_pi_h = max(60, pi_y1 - pi_y0)
        max_item_h = int(sh * 0.13)
        pi_h = min(max_item_h, int((avail_pi_h - pi_gap * max(0, len(p_items) - 1)) / max(1, len(p_items))))
        used_pi_h = len(p_items) * pi_h + max(0, len(p_items) - 1) * pi_gap
        pi_start = pi_y0 + max(0, int((avail_pi_h - used_pi_h) * 0.35))

        for idx, it in enumerate(p_items):
            iy0 = int(pi_start + idx * (pi_h + pi_gap))
            iy1 = int(iy0 + pi_h)
            it_top = "FFFFFF" if light_mode else mix_hex(palette.dark, eff_card_bg, 0.55)
            it_bot = mix_hex("F8FAFC", eff_stage_alt, 0.45) if light_mode else mix_hex(palette.dark, eff_card_bg, 0.35)
            it_bd = _ensure_border_separation(mix_hex(eff_card_bd, p_acc, 0.35), eff_card_bg, accent_hex=p_acc, light_mode=light_mode, min_ratio=1.38)
            _draw_elevated_card(
                canvas, (px0 + p_pad, iy0, px1 - p_pad, iy1),
                fill_top=_rgba(it_top, 248 if light_mode else 235),
                fill_bot=_rgba(it_bot, 248 if light_mode else 225),
                border_color=_rgba(it_bd, 215),
                border_w=2,
                radius=14,
                shadow_alpha=10 if light_mode else 0,
                left_bar=(_rgba(p_acc, 215), 5),
                specular_alpha=45 if not light_mode else 0,
            )
            draw = ImageDraw.Draw(canvas, "RGBA")
            # Crisp circular index badge on left inside pillar item
            g_r = 21
            g_cx = px0 + p_pad + 18 + g_r
            g_cy = (iy0 + iy1) * 0.5
            g_str = f"{idx + 1:02d}"
            g_font = _pick_font(g_str, _tpx(max(15, int(sh * 0.016)), font_mul, cap=30), role="bold")
            g_bg = mix_hex(it_top, p_acc, 0.16 if light_mode else 0.28)
            g_fg = _ensure_contrast(p_acc, g_bg, min_ratio=4.5, light_hex="FFFFFF", dark_hex="0F172A")
            draw.ellipse((g_cx - g_r, g_cy - g_r, g_cx + g_r, g_cy + g_r), fill=_rgba(g_bg, 255), outline=_rgba(p_acc, 140), width=2)
            _draw_optical_text(draw, g_cx, g_cy, g_str, font=g_font, fill=_rgba(g_fg, 255), align="center")

            it_x0 = g_cx + g_r + 16
            it_avail_w = max(60.0, (px1 - p_pad - 14) - it_x0)
            it_lines, it_font, _, it_lh = _fit_multiline(
                str(it), it_avail_w, max(24.0, (iy1 - iy0) - 18),
                _tpx(max(21, int(sh * 0.021)), font_mul, cap=40), _tpx(13, font_mul, cap=24), role="medium", line_spacing=1.18,
            )
            it_clr = _ensure_contrast(eff_text_main, it_top, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
            isy = iy0 + max(6.0, ((iy1 - iy0) - len(it_lines) * it_lh) * 0.5)
            _draw_lines(draw, it_x0, isy, it_lines, it_font, it_lh, _rgba(it_clr, 255), align="left", box_w=it_avail_w)

    return _finalize_png(canvas, out_size)


# ---------------------------------------------------------------------------
# 3. Closed-Loop Workflow Diagram
# ---------------------------------------------------------------------------

def _draw_workflow_stage_card(
    canvas: Image.Image,
    box: tuple[int, int, int, int],
    *,
    st: dict[str, Any],
    idx: int,
    st_accent: str,
    palette: Palette,
    light_mode: bool,
    sh: int,
    design_world: str | None = None,
    font_mul: float = 1.0,
) -> None:
    world = design_world or ("academic_editorial" if light_mode else "cyber_3d")
    chrome = _world_card_chrome(world)
    is_cyber = (world == "cyber_3d") and (not light_mode)
    cx0, card_y0, cx1, card_y1 = box
    card_w = cx1 - cx0
    card_h = card_y1 - card_y0
    eff_stage = "F8FAFC" if (light_mode and palette.is_dark_stage) else palette.stage_bg
    eff_stage_alt = "EEF2F6" if (light_mode and palette.is_dark_stage) else palette.stage_bg_alt
    eff_card_bg = "FFFFFF" if (light_mode and palette.is_dark_stage) else palette.card_bg
    eff_text_main = "0F172A" if (light_mode and palette.is_dark_stage) else palette.text_main
    eff_text_muted = "475569" if (light_mode and palette.is_dark_stage) else palette.text_muted
    eff_card_bd = "CBD5E1" if (light_mode and palette.is_dark_stage) else palette.card_border

    c_top = eff_card_bg
    c_bot = "FFFFFF" if world == "academic_editorial" else mix_hex(eff_card_bg, eff_stage_alt, 0.60)
    raw_bd = st_accent if is_cyber else (eff_card_bd if world in ("clean_saas", "academic_editorial") else mix_hex(eff_card_bd, st_accent, 0.40))
    card_bd = _ensure_border_separation(raw_bd, eff_stage, accent_hex=st_accent, light_mode=light_mode, min_ratio=1.38)
    _draw_elevated_card(
        canvas, (cx0, card_y0, cx1, card_y1),
        fill_top=_rgba(c_top, 252 if light_mode else 238),
        fill_bot=_rgba(c_bot, 252 if light_mode else 224),
        border_color=_rgba(card_bd, 230),
        border_w=chrome["border_w"],
        radius=chrome["radius"],
        shadow_alpha=chrome["shadow_alpha"],
        glow_color=st_accent if is_cyber else None,
        glow_alpha=42,
        top_bar=(_rgba(st_accent, 255), _rgba(mix_hex(st_accent, palette.primary, 0.45), 255), chrome["top_bar_h"]),
        specular_alpha=chrome["specular_alpha"] if is_cyber else 0,
        hud_brackets=(_rgba(st_accent, 110), 14.0) if (is_cyber and chrome["use_hud"]) else None,
        glass_sheen=is_cyber and chrome["use_sheen"],
    )
    draw = ImageDraw.Draw(canvas, "RGBA")
    in_pad = int(max(20, card_w * 0.08))

    # Hero luminous numbered medallion sitting at top rim center/left
    idx_str = str(st.get("index") or st.get("badge") or f"{idx + 1:02d}")[:6]
    med_r = int(min(38, max(28, sh * 0.022)))
    med_cx = cx0 + in_pad + med_r
    med_cy = card_y0 + 54
    if not light_mode:
        draw.ellipse((med_cx - med_r - 8, med_cy - med_r - 8, med_cx + med_r + 8, med_cy + med_r + 8), fill=_rgba(st_accent, 52))
    draw.ellipse((med_cx - med_r, med_cy - med_r, med_cx + med_r, med_cy + med_r), fill=_rgba(st_accent, 250), outline=_rgba("FFFFFF", 180), width=3)
    idx_fg = _ensure_contrast("FFFFFF", st_accent, min_ratio=4.5, light_hex="FFFFFF", dark_hex="0F172A")
    idx_txt, idx_font, _ = _fit_single_line(idx_str, med_r * 1.65, max(22, int(med_r * 0.78)), 14, role="metric")
    _draw_optical_text(draw, med_cx, med_cy, idx_txt, font=idx_font, fill=_rgba(idx_fg, 255), align="center")

    # Small stage tag pill on top-right
    stage_tag = f"STAGE {idx + 1:02d}"
    tg_txt, tg_font, _ = _fit_single_line(
        stage_tag, max(60.0, card_w - in_pad * 2 - med_r * 2 - 16), _tpx(max(16, int(sh * 0.015)), font_mul, cap=30), _tpx(12, font_mul, cap=22), role="bold",
    )
    tg_bg = mix_hex(c_top, st_accent, 0.12 if light_mode else 0.22)
    tg_fg = _ensure_contrast(st_accent, tg_bg, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
    _draw_pill_badge(
        draw, cx1 - in_pad, med_cy - 15, tg_txt, font=tg_font,
        bg_rgba=_rgba(tg_bg, 240), fg_rgba=_rgba(tg_fg, 255),
        border_rgba=_rgba(st_accent, 95), pad_x=14, height=30, align="right",
    )

    s_title = str(st.get("title") or st.get("name") or f"阶段 {idx + 1}")
    s_detail = str(st.get("detail") or st.get("desc") or st.get("body") or "")
    s_metric = str(st.get("metric") or st.get("value") or "").strip()

    title_y = med_cy + med_r + 22
    inner_w = max(48.0, (cx1 - cx0) - in_pad * 2)
    st_lines, st_font, _, st_lh = _fit_multiline(
        s_title, inner_w, card_h * 0.26, _tpx(max(28, int(sh * 0.028)), font_mul, cap=52), _tpx(16, font_mul, cap=30), role="bold", line_spacing=1.20,
    )
    st_clr = _ensure_contrast(eff_text_main, c_top, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
    _draw_lines(draw, cx0 + in_pad, title_y, st_lines, st_font, st_lh, _rgba(st_clr, 255))

    div_y = int(title_y + len(st_lines) * st_lh + 14)
    draw.line([(cx0 + in_pad, div_y), (cx1 - in_pad, div_y)], fill=_rgba(st_accent, 115), width=2)

    metric_h = 54 if card_h >= 420 else 44
    metric_reserve = (metric_h + 26) if s_metric else 18
    detail_area_top = div_y + 16
    detail_area_bot = card_y1 - metric_reserve - 10
    detail_max_h = max(36.0, detail_area_bot - detail_area_top)
    if s_detail:
        sd_lines, sd_font, _, sd_lh = _fit_multiline(
            s_detail, inner_w, detail_max_h, _tpx(max(22, int(sh * 0.022)), font_mul, cap=42), _tpx(14, font_mul, cap=26), role="regular", line_spacing=1.30,
        )
        sd_y = detail_area_top + max(0.0, (detail_max_h - len(sd_lines) * sd_lh) * 0.35)
        sd_clr = _muted_text_on(eff_text_muted, c_top, light_mode=light_mode)
        _draw_lines(draw, cx0 + in_pad, sd_y, sd_lines, sd_font, sd_lh, _rgba(sd_clr, 245))

    if s_metric:
        m_bg = mix_hex(c_top, st_accent, 0.13 if light_mode else 0.24)
        m_y1 = card_y1 - 22
        m_y0 = m_y1 - metric_h
        draw.rounded_rectangle(
            (cx0 + in_pad, m_y0, cx1 - in_pad, m_y1),
            radius=13, fill=_rgba(m_bg, 255), outline=_rgba(st_accent, 155), width=2,
        )
        m_txt, m_font, _ = _fit_single_line(
            s_metric, inner_w - 24, _tpx(max(23, int(sh * 0.023)), font_mul, cap=42), _tpx(14, font_mul, cap=26), role="metric",
        )
        m_fg = _ensure_contrast(st_accent, m_bg, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
        _draw_optical_text(draw, (cx0 + cx1) * 0.5, (m_y0 + m_y1) * 0.5, m_txt, font=m_font, fill=_rgba(m_fg, 255), align="center")


def render_workflow_loop(
    props: dict[str, Any],
    *,
    style: str = "neon_blue",
    mode: str = "flagship_3d",
    size: tuple[int, int] | None = None,
    design_world: str | None = None,
    slot_box_pt: tuple[float, float] | None = None,
    density_tier: str = "auto",
) -> bytes:
    """Render a 2x-supersampled closed-loop workflow stage diagram PNG."""
    clean = sanitize_props(props or {})
    palette, norm_mode = _resolve_theme_palette(style, mode)
    world = resolve_design_world(style, norm_mode, design_world or clean.get("design_world"))
    chrome = _world_card_chrome(world)
    light_mode = (world != "cyber_3d") or (not palette.is_dark_stage)
    is_cyber = (world == "cyber_3d") and (not light_mode)

    tier = resolve_visual_card_tier(slot_box_pt, density_tier)
    out_size = _resolve_card_output_size(tier, size, slot_box_pt)
    if tier == "micro":
        return _render_micro_summary_card("workflow_loop", clean, palette, out_size, design_world=world)
    if tier == "compact":
        clean = _compact_props_for_tier("workflow_loop", clean)

    sw, sh, font_mul = _resolve_virtual_canvas(tier, out_size)
    eff_card_bg = "FFFFFF" if (light_mode and palette.is_dark_stage) else palette.card_bg
    canvas = Image.new("RGB", (sw, sh), (255, 255, 255))
    _draw_backdrop(canvas, palette, light_mode=light_mode, show_grid=chrome["show_grid"], design_world=world)
    draw = ImageDraw.Draw(canvas, "RGBA")

    content_y0 = _draw_header_block(
        canvas, draw, palette=palette, light_mode=light_mode, sw=sw, sh=sh,
        kicker="WORKFLOW LOOP",
        title=str(clean.get("title") or "闭环协同与持续演进工作流"),
        subtitle=str(clean.get("subtitle") or "自动编排 | 指标评估 | 策略闭环回传"),
        design_world=world,
        font_mul=font_mul,
    )

    raw_steps = clean.get("steps") if isinstance(clean.get("steps"), list) else (
        clean.get("stages") if isinstance(clean.get("stages"), list) else []
    )
    if not raw_steps:
        raw_steps = [
            {"index": "01", "title": "多源数据接入", "detail": "异构数据清洗对齐与特征入库", "metric": "99.5% 完整性"},
            {"index": "02", "title": "模型训练编排", "detail": "分布式混合精度加速与超参寻优", "metric": "3.4x 提速"},
            {"index": "03", "title": "自动化评测门禁", "detail": "回归基准测试与安全边界校验", "metric": "0 线上回退"},
            {"index": "04", "title": "灰度发布与观测", "detail": "线上流量反馈实时驱动参数回传", "metric": "12 ms P99"},
        ]
    steps = raw_steps[: (3 if tier == "compact" else 6)]
    n_s = len(steps)
    has_loop_label = "loop_label" not in clean or bool(str(clean.get("loop_label") or "").strip())
    loop_label = str(clean.get("loop_label") or "闭环反馈与策略自适应更新").strip()

    pad_x = int(sw * 0.036)
    acc_series = _harmonized_series_colors(palette, light_mode=light_mode, bg_hex=eff_card_bg)
    arc_clr = palette.accent if not light_mode else palette.primary

    # Use 2-row clockwise orbital circuit for 6 steps or 5 steps on narrower frames
    use_orbital_two_row = (n_s >= 6) or (n_s == 5 and sw < 2800)

    if not use_orbital_two_row:
        # Single-row precision progression + sweeping glowing cubic-Bezier closed-loop return arc
        chev_gap = int(sw * 0.036)
        card_w = (sw - pad_x * 2 - chev_gap * max(0, n_s - 1)) / max(1, n_s)
        avail_h = int(sh * 0.94) - content_y0
        target_card_h = int(min(avail_h * (0.58 if has_loop_label else 0.78), sh * 0.435))
        card_y0 = content_y0 + int((avail_h - target_card_h - (int(sh * 0.21) if has_loop_label else 0)) * 0.42)
        card_y1 = card_y0 + target_card_h

        # Subtle progression rail behind card midpoints
        if n_s >= 2:
            spine_y = int((card_y0 + card_y1) * 0.5)
            draw.line([(pad_x + 40, spine_y), (sw - pad_x - 40, spine_y)], fill=_rgba(arc_clr, 55), width=4)

        card_centers_x: list[float] = []
        for idx, st in enumerate(steps):
            if not isinstance(st, dict):
                st = {"index": f"{idx + 1:02d}", "title": str(st), "detail": "", "metric": ""}
            cx0 = int(pad_x + idx * (card_w + chev_gap))
            cx1 = int(cx0 + card_w)
            card_centers_x.append((cx0 + cx1) * 0.5)
            st_accent = acc_series[idx % len(acc_series)]
            _draw_workflow_stage_card(
                canvas, (cx0, card_y0, cx1, card_y1),
                st=st, idx=idx, st_accent=st_accent,
                palette=palette, light_mode=light_mode, sh=sh,
                design_world=world, font_mul=font_mul,
            )
            if idx < n_s - 1:
                g_x0 = cx1 + 6
                g_x1 = cx1 + chev_gap - 6
                g_mid_y = (card_y0 + card_y1) * 0.5
                _draw_vector_arrow(
                    canvas,
                    [(g_x0, g_mid_y), (g_x1, g_mid_y)],
                    arc_clr,
                    width=5,
                    head_len=20.0,
                    head_w=13.0,
                    glow=is_cyber,
                    alpha=240,
                    start_socket=True,
                )
                draw = ImageDraw.Draw(canvas, "RGBA")

        # Sweeping smooth cubic-Bezier closed-loop return arc below cards
        if has_loop_label and n_s >= 2:
            loop_y = int(min(sh * 0.90, card_y1 + sh * 0.145))
            sx = card_centers_x[-1]
            ex = card_centers_x[0]
            r_curve = min(64.0, (loop_y - card_y1) * 0.58)
            pts_loop: list[tuple[float, float]] = [(sx, card_y1 + 6)]
            pts_loop.extend(_cubic_bezier(
                (sx, card_y1 + 6),
                (sx, loop_y),
                (sx - r_curve * 0.35, loop_y),
                (sx - r_curve, loop_y),
                steps=16,
            ))
            pts_loop.append((ex + r_curve, loop_y))
            pts_loop.extend(_cubic_bezier(
                (ex + r_curve, loop_y),
                (ex + r_curve * 0.35, loop_y),
                (ex, loop_y),
                (ex, card_y1 + 10),
                steps=16,
            ))
            _draw_vector_arrow(
                canvas,
                pts_loop,
                arc_clr,
                width=5,
                head_len=22.0,
                head_w=13.0,
                glow=is_cyber,
                alpha=235,
                start_socket=True,
            )
            draw = ImageDraw.Draw(canvas, "RGBA")
            ll_txt, ll_font, _ = _fit_single_line(
                loop_label, sw * 0.44, _tpx(max(21, int(sh * 0.021)), font_mul, cap=40), _tpx(15, font_mul, cap=28), role="bold",
            )
            ll_bg = mix_hex(eff_card_bg, arc_clr, 0.14 if light_mode else 0.30)
            ll_fg = _ensure_contrast(arc_clr if light_mode else "FFFFFF", ll_bg, min_ratio=4.5, light_hex="FFFFFF", dark_hex="0F172A")
            ll_box = _draw_pill_badge(
                draw, sw * 0.5, loop_y - 26, ll_txt, font=ll_font,
                bg_rgba=_rgba(ll_bg, 255), fg_rgba=_rgba(ll_fg, 255),
                border_rgba=_rgba(arc_clr, 200), pad_x=28, height=52, align="center",
                dot_rgba=_rgba(arc_clr, 255),
            )
            # Place directional flow chevrons strictly in clear open segments outside the pill
            left_open = (ex + r_curve + 18, ll_box[0] - 24)
            right_open = (ll_box[2] + 24, sx - r_curve - 18)
            for seg_a, seg_b in (left_open, right_open):
                if seg_b - seg_a >= 70:
                    ax = (seg_a + seg_b) * 0.5
                    draw.polygon(
                        [(ax - 12, loop_y), (ax + 8, loop_y - 9), (ax + 2, loop_y), (ax + 8, loop_y + 9)],
                        fill=_rgba(arc_clr, 235),
                    )
    else:
        # 2-Row Clockwise Orbital Closed-Loop Circuit with Centered Hub Badge
        top_n = math.ceil(n_s / 2)
        bot_n = n_s - top_n
        side_arc_pad = int(sw * 0.048)
        inner_x0 = pad_x + side_arc_pad
        inner_x1 = sw - pad_x - side_arc_pad
        inner_w = inner_x1 - inner_x0
        chev_gap = int(sw * 0.030)
        cols = max(top_n, bot_n)
        card_w = (inner_w - chev_gap * max(0, cols - 1)) / max(1, cols)

        avail_h = int(sh * 0.945) - content_y0
        mid_chan_h = int(sh * 0.115)
        card_h = int((avail_h - mid_chan_h - int(sh * 0.03)) * 0.5)
        top_y0 = content_y0 + int(sh * 0.015)
        top_y1 = top_y0 + card_h
        bot_y0 = top_y1 + mid_chan_h
        bot_y1 = bot_y0 + card_h

        top_boxes: list[tuple[int, int, int, int]] = []
        top_offset_x = (inner_w - (top_n * card_w + max(0, top_n - 1) * chev_gap)) * 0.5
        for i in range(top_n):
            cx0 = int(inner_x0 + top_offset_x + i * (card_w + chev_gap))
            top_boxes.append((cx0, top_y0, int(cx0 + card_w), top_y1))

        # Bottom row runs right-to-left for clockwise orbital loop
        bot_boxes: list[tuple[int, int, int, int]] = []
        bot_offset_x = (inner_w - (bot_n * card_w + max(0, bot_n - 1) * chev_gap)) * 0.5
        for i in range(bot_n):
            col_rtl = (bot_n - 1) - i
            cx0 = int(inner_x0 + bot_offset_x + col_rtl * (card_w + chev_gap))
            bot_boxes.append((cx0, bot_y0, int(cx0 + card_w), bot_y1))

        all_boxes = top_boxes + bot_boxes
        for idx, (st, box) in enumerate(zip(steps, all_boxes)):
            if not isinstance(st, dict):
                st = {"index": f"{idx + 1:02d}", "title": str(st), "detail": "", "metric": ""}
            st_accent = acc_series[idx % len(acc_series)]
            _draw_workflow_stage_card(
                canvas, box, st=st, idx=idx, st_accent=st_accent,
                palette=palette, light_mode=light_mode, sh=sh,
                design_world=world, font_mul=font_mul,
            )

        # Top row rightward connectors
        for i in range(len(top_boxes) - 1):
            cy_m = (top_y0 + top_y1) * 0.5
            _draw_vector_arrow(
                canvas, [(top_boxes[i][2] + 6, cy_m), (top_boxes[i + 1][0] - 6, cy_m)],
                arc_clr, width=4, head_len=17.0, head_w=11.0, glow=is_cyber, start_socket=True,
            )

        # Bottom row leftward connectors
        for i in range(len(bot_boxes) - 1):
            cy_m = (bot_y0 + bot_y1) * 0.5
            _draw_vector_arrow(
                canvas, [(bot_boxes[i][0] - 6, cy_m), (bot_boxes[i + 1][2] + 6, cy_m)],
                arc_clr, width=4, head_len=17.0, head_w=11.0, glow=is_cyber, start_socket=True,
            )

        # Right orbital U-turn from last top card down to first bottom card
        if top_boxes and bot_boxes:
            tr_box = top_boxes[-1]
            br_box = bot_boxes[0]
            r_x_outer = max(tr_box[2], br_box[2]) + side_arc_pad * 0.72
            _draw_vector_arrow(
                canvas,
                _cubic_bezier(
                    (tr_box[2] + 4, (top_y0 + top_y1) * 0.5),
                    (r_x_outer, (top_y0 + top_y1) * 0.5),
                    (r_x_outer, (bot_y0 + bot_y1) * 0.5),
                    (br_box[2] + 6, (bot_y0 + bot_y1) * 0.5),
                    steps=24,
                ),
                arc_clr, width=5, head_len=19.0, head_w=12.0, glow=is_cyber, start_socket=True,
            )

            # Left orbital U-turn from last bottom card back up to first top card
            bl_box = bot_boxes[-1]
            tl_box = top_boxes[0]
            l_x_outer = min(bl_box[0], tl_box[0]) - side_arc_pad * 0.72
            _draw_vector_arrow(
                canvas,
                _cubic_bezier(
                    (bl_box[0] - 4, (bot_y0 + bot_y1) * 0.5),
                    (l_x_outer, (bot_y0 + bot_y1) * 0.5),
                    (l_x_outer, (top_y0 + top_y1) * 0.5),
                    (tl_box[0] - 6, (top_y0 + top_y1) * 0.5),
                    steps=24,
                ),
                arc_clr, width=5, head_len=19.0, head_w=12.0, glow=is_cyber, start_socket=True,
            )

        # Centered Hub Badge inside middle orbital channel
        hub_text = loop_label if has_loop_label else "CLOSED LOOP FEEDBACK"
        hub_cy = (top_y1 + bot_y0) * 0.5
        draw = ImageDraw.Draw(canvas, "RGBA")
        _draw_dotted_line(draw, inner_x0 + 40, hub_cy, inner_x1 - 40, hub_cy, fill=_rgba(arc_clr, 65), width=2, dash=8, gap=10)
        hl_txt, hl_font, _ = _fit_single_line(
            hub_text, inner_w * 0.68, _tpx(max(21, int(sh * 0.021)), font_mul, cap=40), _tpx(15, font_mul, cap=28), role="bold",
        )
        hl_bg = mix_hex(eff_card_bg, arc_clr, 0.16 if light_mode else 0.32)
        hl_fg = _ensure_contrast(arc_clr if light_mode else "FFFFFF", hl_bg, min_ratio=4.5, light_hex="FFFFFF", dark_hex="0F172A")
        _draw_pill_badge(
            draw, sw * 0.5, hub_cy - 26, hl_txt, font=hl_font,
            bg_rgba=_rgba(hl_bg, 255), fg_rgba=_rgba(hl_fg, 255),
            border_rgba=_rgba(arc_clr, 200), pad_x=28, height=52, align="center",
            dot_rgba=_rgba(arc_clr, 255),
        )

    return _finalize_png(canvas, out_size)


# ---------------------------------------------------------------------------
# 4. Concentric Metric Spotlight Hub
# ---------------------------------------------------------------------------

def render_metric_spotlight(
    props: dict[str, Any],
    *,
    style: str = "neon_blue",
    mode: str = "flagship_3d",
    size: tuple[int, int] | None = None,
    design_world: str | None = None,
    slot_box_pt: tuple[float, float] | None = None,
    density_tier: str = "auto",
) -> bytes:
    """Render a 2x-supersampled radial hub-and-satellite metric spotlight PNG."""
    clean = sanitize_props(props or {})
    palette, norm_mode = _resolve_theme_palette(style, mode)
    world = resolve_design_world(style, norm_mode, design_world or clean.get("design_world"))
    chrome = _world_card_chrome(world)
    light_mode = (world != "cyber_3d") or (not palette.is_dark_stage)
    is_cyber = (world == "cyber_3d") and (not light_mode)

    tier = resolve_visual_card_tier(slot_box_pt, density_tier)
    out_size = _resolve_card_output_size(tier, size, slot_box_pt)
    if tier == "micro":
        return _render_micro_summary_card("metric_spotlight", clean, palette, out_size, design_world=world)
    if tier == "compact":
        clean = _compact_props_for_tier("metric_spotlight", clean)

    sw, sh, font_mul = _resolve_virtual_canvas(tier, out_size)
    eff_stage = "F8FAFC" if (light_mode and palette.is_dark_stage) else palette.stage_bg
    eff_stage_alt = "EEF2F6" if (light_mode and palette.is_dark_stage) else palette.stage_bg_alt
    eff_card_bg = "FFFFFF" if (light_mode and palette.is_dark_stage) else palette.card_bg
    eff_text_main = "0F172A" if (light_mode and palette.is_dark_stage) else palette.text_main
    eff_text_muted = "475569" if (light_mode and palette.is_dark_stage) else palette.text_muted
    eff_card_bd = "CBD5E1" if (light_mode and palette.is_dark_stage) else palette.card_border

    raw_sats = clean.get("satellites") if isinstance(clean.get("satellites"), list) else []
    if not raw_sats:
        raw_sats = [
            {"title": "推理吞吐量", "value": "18,400 req/s", "detail": "动态批处理与流水线并行"},
            {"title": "端到端时延", "value": "8.4 ms", "detail": "核心算子融合降低调度开销"},
            {"title": "显存压缩率", "value": "62.5%", "detail": "混合精度量化保持零精度损失"},
            {"title": "综合能效比", "value": "4.2x", "detail": "单位功耗推理性能显著跃升"},
        ]
    sats = raw_sats[: (3 if tier == "compact" else 6)]
    n_sat = len(sats)

    cx = sw * 0.50
    cy = sh * (0.465 if n_sat == 3 else 0.545)
    canvas = Image.new("RGB", (sw, sh), (255, 255, 255))
    _draw_backdrop(canvas, palette, light_mode=light_mode, show_grid=chrome["show_grid"], radial_center=(cx, cy) if is_cyber else None, design_world=world)
    draw = ImageDraw.Draw(canvas, "RGBA")

    content_y0 = _draw_header_block(
        canvas, draw, palette=palette, light_mode=light_mode, sw=sw, sh=sh,
        kicker="METRIC SPOTLIGHT",
        title=str(clean.get("title") or "核心技术指标全景聚光"),
        subtitle=str(clean.get("subtitle") or "多维关键性能实测对比"),
        design_world=world,
        font_mul=font_mul,
    )

    # Cooperative sizing for any aspect ratio (1200x1000, 1600x1000, 1920x1000)
    margin_x = int(sw * 0.036)
    core_r = int(min(sw * 0.114, sh * 0.165))
    sat_w = int(min(sw * 0.305, (sw - margin_x * 2 - core_r * 2.55) * 0.5))
    sat_h = int(sh * (0.245 if n_sat <= 4 else 0.205))
    top_row_y = max(content_y0 + 18, int(sh * 0.195))
    bot_row_y = int(sh * 0.665)

    # Concentric orbital gauge rings + precision compass ticks
    ring_clr = palette.primary if light_mode else palette.accent
    for mul, alpha, w_ln in ((1.72, 34, 2), (1.42, 65, 3), (1.18, 125, 4)):
        rr = int(core_r * mul)
        draw.ellipse((cx - rr, cy - rr, cx + rr, cy + rr), outline=_rgba(ring_clr, alpha), width=w_ln)

    # Fine 10-degree & 45-degree radial instrumentation ticks
    tick_r_in = int(core_r * 1.38)
    tick_r_out = int(core_r * 1.47)
    for deg in range(0, 360, 10):
        rad = math.radians(deg)
        is_card = (deg % 45 == 0)
        r0 = tick_r_in - (5 if is_card else 0)
        r1 = tick_r_out + (5 if is_card else 0)
        draw.line(
            [(cx + r0 * math.cos(rad), cy + r0 * math.sin(rad)), (cx + r1 * math.cos(rad), cy + r1 * math.sin(rad))],
            fill=_rgba(ring_clr, 150 if is_card else 70),
            width=3 if is_card else 2,
        )

    # Hero swept luminous KPI gauge arc around core
    arc_r = int(core_r * 1.18)
    arc_bbox = (cx - arc_r, cy - arc_r, cx + arc_r, cy + arc_r)
    draw.arc(arc_bbox, start=135, end=405, fill=_rgba(ring_clr, 55), width=10)
    draw.arc(arc_bbox, start=135, end=370, fill=_rgba(palette.accent if not light_mode else palette.primary, 240), width=10)
    end_rad = math.radians(370)
    ep_x, ep_y = cx + arc_r * math.cos(end_rad), cy + arc_r * math.sin(end_rad)
    draw.ellipse((ep_x - 10, ep_y - 10, ep_x + 10, ep_y + 10), fill=_rgba(palette.accent if not light_mode else palette.primary, 95))
    draw.ellipse((ep_x - 5, ep_y - 5, ep_x + 5, ep_y + 5), fill=(255, 255, 255, 255))

    if n_sat == 1:
        sat_boxes = [(int(sw - sat_w - margin_x), int(cy - sat_h * 0.5))]
    elif n_sat == 2:
        sat_boxes = [(margin_x, int(cy - sat_h * 0.5)), (sw - margin_x - sat_w, int(cy - sat_h * 0.5))]
    elif n_sat == 3:
        sat_boxes = [
            (margin_x, top_row_y),
            (sw - margin_x - sat_w, top_row_y),
            (int(cx - sat_w * 0.5), int(sh * 0.725)),
        ]
    elif n_sat == 4:
        sat_boxes = [
            (margin_x, top_row_y),
            (sw - margin_x - sat_w, top_row_y),
            (margin_x, bot_row_y),
            (sw - margin_x - sat_w, bot_row_y),
        ]
    else:
        mid_row_y = int(cy - sat_h * 0.5)
        sat_boxes = [
            (margin_x, max(content_y0 + 12, int(sh * 0.165))),
            (sw - margin_x - sat_w, max(content_y0 + 12, int(sh * 0.165))),
            (margin_x, mid_row_y),
            (sw - margin_x - sat_w, mid_row_y),
            (margin_x, int(sh * 0.725)),
            (sw - margin_x - sat_w, int(sh * 0.725)),
        ]

    acc_series = _harmonized_series_colors(palette, light_mode=light_mode, bg_hex=eff_card_bg)

    # Precision two-segment angled-to-horizontal circuit traces from core ring to satellite cards
    for idx, (sx0, sy0) in enumerate(sat_boxes):
        scx = sx0 + sat_w * 0.5
        scy = sy0 + sat_h * 0.5
        sat_c = acc_series[idx % len(acc_series)]

        if abs(scx - cx) <= sat_w * 0.25:
            # Vertically centered satellite (e.g. bottom center of 3-sat layout)
            ring_pt = (cx, cy + core_r * 1.18)
            dock_pt = (scx, sy0 - 4)
            trace = [ring_pt, dock_pt]
        else:
            is_left = scx < cx
            dock_x = (sx0 + sat_w + 4) if is_left else (sx0 - 4)
            dock_y = scy
            dy_sign = -1.0 if dock_y < cy - 20 else (1.0 if dock_y > cy + 20 else 0.0)
            exit_ang = math.atan2(dock_y - cy, (-1.0 if is_left else 1.0) * core_r * 1.2)
            ring_x = cx + math.cos(exit_ang) * (core_r * 1.18)
            ring_y = cy + math.sin(exit_ang) * (core_r * 1.18)
            if abs(dy_sign) > 0.1:
                elbow_x = ring_x + ((-1.0 if is_left else 1.0) * max(36.0, abs(dock_x - ring_x) * 0.42))
                trace = [(ring_x, ring_y), (elbow_x, dock_y), (dock_x, dock_y)]
            else:
                trace = [(ring_x, ring_y), (dock_x, dock_y)]

        _draw_vector_arrow(
            canvas,
            trace,
            sat_c,
            width=4,
            head_len=14.0,
            head_w=9.0,
            glow=is_cyber,
            alpha=225,
            start_socket=True,
        )

    # Central Volumetric Medallion Disc
    if is_cyber:
        ov_r = core_r + 38
        core_ov = Image.new("RGBA", (ov_r * 2, ov_r * 2), (0, 0, 0, 0))
        cdr = ImageDraw.Draw(core_ov)
        cdr.ellipse((22, 22, ov_r * 2 - 22, ov_r * 2 - 22), fill=_rgba(ring_clr, 112))
        _composite_rgba_patch(canvas, core_ov.filter(ImageFilter.GaussianBlur(14)), dest=(int(cx - ov_r), int(cy - ov_r)))

    core_d = core_r * 2
    c_fill_top = mix_hex(palette.primary, palette.accent, 0.18) if light_mode else mix_hex(palette.primary, palette.accent, 0.30)
    c_fill_mid = palette.primary if light_mode else mix_hex(palette.primary, palette.dark, 0.50)
    c_fill_bot = mix_hex(palette.primary, palette.dark, 0.45) if light_mode else palette.dark
    c_grad = _make_multi_stop_gradient(
        core_d, core_d,
        [(0.0, _rgba(c_fill_top, 255)), (0.5, _rgba(c_fill_mid, 255)), (1.0, _rgba(c_fill_bot, 255))],
    )
    c_mask = Image.new("L", (core_d, core_d), 0)
    ImageDraw.Draw(c_mask).ellipse((0, 0, core_d - 1, core_d - 1), fill=255)
    disc_img = Image.new("RGBA", (core_d, core_d), (0, 0, 0, 0))
    _apply_mask_and_composite(disc_img, c_grad, c_mask)

    # Top glass crescent specular sheen inside central medallion
    sheen_h = int(core_d * 0.44)
    sheen_grad = _make_linear_gradient(core_d, sheen_h, (255, 255, 255, 42 if not light_mode else 30), (255, 255, 255, 0))
    _apply_mask_and_composite(disc_img, sheen_grad, c_mask.crop((0, 0, core_d, sheen_h)))

    # Anti-aliased double rim around medallion
    inner_m = Image.new("L", (core_d, core_d), 0)
    ImageDraw.Draw(inner_m).ellipse((5, 5, core_d - 6, core_d - 6), fill=255)
    rim_m = ImageChops.subtract(c_mask, inner_m)
    rim_clr = _rgba(palette.accent if not light_mode else "FFFFFF", 225)
    _apply_mask_and_composite(disc_img, Image.new("RGBA", (core_d, core_d), rim_clr), rim_m)
    _composite_rgba_patch(canvas, disc_img, dest=(int(cx - core_r), int(cy - core_r)))

    draw = ImageDraw.Draw(canvas, "RGBA")

    # Core Text: Badge (generous padding!), Value, Label
    c_badge = str(clean.get("center_badge") or "CORE METRIC")
    c_val = str(clean.get("center_value") or clean.get("value") or "99.4%")
    c_lbl = str(clean.get("center_label") or clean.get("caption") or "综合核心指标达成率")
    chord_w = core_r * 1.48

    cb_txt, cb_font, _ = _fit_single_line(
        c_badge, chord_w * 0.80, _tpx(max(19, int(sh * 0.019)), font_mul, cap=36), _tpx(13, font_mul, cap=24), role="bold",
    )
    cb_bg = mix_hex(c_fill_top, palette.dark, 0.48)
    cb_h = max(42, int(core_r * 0.14))
    _draw_pill_badge(
        draw, cx, cy - core_r * 0.56, cb_txt, font=cb_font,
        bg_rgba=_rgba(cb_bg, 240), fg_rgba=(255, 255, 255, 255),
        border_rgba=_rgba(palette.accent if not light_mode else "FFFFFF", 160),
        pad_x=22, height=cb_h, align="center",
    )

    cv_txt, cv_font, _ = _fit_single_line(
        c_val, chord_w * 0.94, _tpx(max(64, int(sh * 0.068)), font_mul, cap=112), _tpx(24, font_mul, cap=44), role="metric",
    )
    _draw_optical_text(draw, cx, cy - core_r * 0.04, cv_txt, font=cv_font, fill=(255, 255, 255, 255), align="center")

    # Subtle accent separator line inside core
    sep_hw = core_r * 0.36
    draw.line([(cx - sep_hw, cy + core_r * 0.22), (cx + sep_hw, cy + core_r * 0.22)], fill=_rgba(palette.accent if not light_mode else "FFFFFF", 130), width=2)

    cl_lines, cl_font, _, cl_lh = _fit_multiline(
        c_lbl, chord_w * 0.94, core_r * 0.44, _tpx(max(21, int(min(sh * 0.022, core_r * 0.082))), font_mul, cap=38), _tpx(13, font_mul, cap=24), role="medium", line_spacing=1.18,
    )
    _draw_lines(draw, cx - chord_w * 0.47, cy + core_r * 0.31, cl_lines, cl_font, cl_lh, (236, 246, 255, 245), align="center", box_w=chord_w * 0.94)

    # Render Satellite Evidence Cards
    for idx, sat in enumerate(sats):
        if not isinstance(sat, dict):
            sat = {"title": f"指标 {idx + 1}", "value": str(sat), "detail": ""}
        sx0, sy0 = sat_boxes[idx]
        sx1, sy1 = sx0 + sat_w, sy0 + sat_h
        sat_c = acc_series[idx % len(acc_series)]

        s_top = eff_card_bg
        s_bot = "FFFFFF" if world == "academic_editorial" else mix_hex(eff_card_bg, eff_stage_alt, 0.58)
        s_bd_raw = sat_c if is_cyber else (eff_card_bd if world in ("clean_saas", "academic_editorial") else mix_hex(eff_card_bd, sat_c, 0.38))
        s_bd = _ensure_border_separation(s_bd_raw, eff_stage, accent_hex=sat_c, light_mode=light_mode, min_ratio=1.38)
        _draw_elevated_card(
            canvas, (sx0, sy0, sx1, sy1),
            fill_top=_rgba(s_top, 252 if light_mode else 236),
            fill_bot=_rgba(s_bot, 252 if light_mode else 222),
            border_color=_rgba(s_bd, 230),
            border_w=chrome["border_w"],
            radius=chrome["radius"],
            shadow_alpha=chrome["shadow_alpha"],
            glow_color=sat_c if is_cyber else None,
            glow_alpha=40,
            left_bar=(_rgba(sat_c, 255), chrome["left_bar_w"]),
            specular_alpha=chrome["specular_alpha"] if is_cyber else 0,
            hud_brackets=(_rgba(sat_c, 115), 13.0) if (is_cyber and chrome["use_hud"]) else None,
            glass_sheen=is_cyber and chrome["use_sheen"],
        )
        draw = ImageDraw.Draw(canvas, "RGBA")
        spad = 28
        in_w = max(60.0, sat_w - spad * 2 - 8)
        s_title = str(sat.get("title") or sat.get("label") or f"子指标 {idx + 1}")
        s_val = str(sat.get("value") or sat.get("metric") or "--")
        s_det = str(sat.get("detail") or sat.get("desc") or "")
        s_delta = str(sat.get("delta") or "").strip()

        top_cy = sy0 + int(sat_h * 0.20)
        chip_str = s_delta if s_delta else (chr(65 + idx) if light_mode else f"K{idx + 1:02d}")
        chip_font = _pick_font(chip_str, _tpx(max(16, int(sh * 0.017)), font_mul, cap=32), role="bold")
        chip_bg = mix_hex(s_top, sat_c, 0.14 if light_mode else 0.24)
        chip_fg = harmonious_text_color_on(chip_bg, palette, min_ratio=4.6) if light_mode else _ensure_contrast(sat_c, chip_bg, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
        chip_box = _draw_pill_badge(
            draw, sx1 - spad, top_cy - 16, chip_str, font=chip_font,
            bg_rgba=_rgba(chip_bg, 255), fg_rgba=_rgba(chip_fg, 255),
            border_rgba=_rgba(sat_c, 105), pad_x=14, height=32, align="right",
        )

        st_max_w = max(60.0, chip_box[0] - (sx0 + spad + 8) - 12)
        st_txt, st_font, _ = _fit_single_line(
            s_title, st_max_w, _tpx(max(23, int(sh * 0.023)), font_mul, cap=42), _tpx(15, font_mul, cap=28), role="bold",
        )
        st_clr = _ensure_contrast(eff_text_main, s_top, min_ratio=4.6, light_hex="FFFFFF", dark_hex="0F172A")
        _draw_optical_text(draw, sx0 + spad + 8, top_cy, st_txt, font=st_font, fill=_rgba(st_clr, 255), align="left")

        sv_txt, sv_font, _ = _fit_single_line(
            s_val, in_w, _tpx(max(44, int(sh * 0.048)), font_mul, cap=86), _tpx(22, font_mul, cap=40), role="metric",
        )
        sv_clr = _ensure_contrast(sat_c, s_top, min_ratio=3.6, light_hex="FFFFFF", dark_hex="0F172A")
        _draw_optical_text(draw, sx0 + spad + 8, sy0 + int(sat_h * 0.45), sv_txt, font=sv_font, fill=_rgba(sv_clr, 255), align="left")

        # Subtle accent hairline / evidence divider
        div_sy = sy0 + int(sat_h * 0.61)
        draw.line([(sx0 + spad + 8, div_sy), (sx1 - spad, div_sy)], fill=_rgba(eff_card_bd, 190), width=2)
        draw.line([(sx0 + spad + 8, div_sy), (sx0 + spad + 8 + min(80, in_w * 0.25), div_sy)], fill=_rgba(sat_c, 225), width=3)

        if s_det:
            sd_lines, sd_font, _, sd_lh = _fit_multiline(
                s_det, in_w, sat_h * 0.29, _tpx(max(20, int(sh * 0.020)), font_mul, cap=38), _tpx(13, font_mul, cap=24), role="regular", line_spacing=1.20,
            )
            sd_clr = _muted_text_on(eff_text_muted, s_top, light_mode=light_mode)
            _draw_lines(draw, sx0 + spad + 8, sy0 + int(sat_h * 0.665), sd_lines, sd_font, sd_lh, _rgba(sd_clr, 245))

    return _finalize_png(canvas, out_size)


_CARD_RENDERERS_BY_ID: dict[str, Any] = {
    "ui_dashboard": render_ui_dashboard,
    "arch_blueprint": render_arch_blueprint,
    "workflow_loop": render_workflow_loop,
    "metric_spotlight": render_metric_spotlight,
}


def render_visual_card_png(
    component_id: str,
    props: dict[str, Any],
    *,
    style: str = "neon_blue",
    mode: str = "flagship_3d",
    size: tuple[int, int] | None = None,
    light_surface: bool | None = None,
    design_world: str | None = None,
    slot_box_pt: tuple[float, float] | None = None,
    density_tier: str = "auto",
) -> bytes:
    """Unified adaptive entry point for rendering any visual_card component into PNG bytes."""
    cid = str(component_id or "").strip()
    if cid.startswith("visual_card:"):
        cid = cid.split(":", 1)[1]
    renderer = _CARD_RENDERERS_BY_ID.get(cid)
    if renderer is None:
        valid = ", ".join(sorted(_CARD_RENDERERS_BY_ID))
        raise ValueError(f"Unknown visual_card component_id {component_id!r}. Valid IDs: {valid}")
    kwargs: dict[str, Any] = {
        "style": style,
        "mode": mode,
        "size": size,
        "design_world": design_world,
        "slot_box_pt": slot_box_pt,
        "density_tier": density_tier,
    }
    if cid == "ui_dashboard" and light_surface is not None:
        kwargs["light_surface"] = light_surface
    return renderer(props, **kwargs)

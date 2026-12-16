"""Loader for distilled open-source Craft Motifs and empirical layout priors."""
from __future__ import annotations

import json
from pathlib import Path

from lxml import etree as ET

_LIB_DIR = Path(__file__).resolve().parent


def load_priors() -> dict:
    p = _LIB_DIR / "priors.json"
    if p.is_file():
        return json.loads(p.read_text(encoding="utf-8"))
    return {
        "scientific": {
            "vector_shapes_per_slide": {"median": 32.0, "target_floor": 28},
            "heading_pt": {"recommended_title_pt": 20.0},
            "body_pt": {"recommended_body_pt": 12.5, "floor_pt": 10.5},
            "safe_viewport_in": [0.52, 1.44, 12.29, 5.50],
        },
        "flagship_3d": {
            "vector_shapes_per_slide": {"median": 36.0, "target_floor": 30},
            "heading_pt": {"recommended_title_pt": 22.0},
            "body_pt": {"recommended_body_pt": 13.0, "floor_pt": 10.5},
            "safe_viewport_in": [0.52, 1.44, 12.29, 5.50],
        },
    }


def load_motifs_index() -> list[dict]:
    p = _LIB_DIR / "motifs_index.json"
    if p.is_file():
        return json.loads(p.read_text(encoding="utf-8"))
    return []


def load_motif_xml(xml_rel_path: str) -> ET._Element:
    p = _LIB_DIR / xml_rel_path
    return ET.fromstring(p.read_bytes())


def retrieve_distilled_motifs(
    *,
    domain: str,
    archetype: str,
    limit: int = 4,
    used_ids: set[str] | None = None,
) -> list[tuple[dict, ET._Element]]:
    """Rank and load distilled pure-vector Craft Motifs matching domain and archetype."""
    used = used_ids or set()
    index = load_motifs_index()
    scored: list[tuple[float, dict]] = []
    for item in index:
        xml_p = _LIB_DIR / item.get("xml_file", "")
        if not xml_p.is_file():
            continue
        score = float(item.get("craft_score", 0.0))
        if item.get("domain") == domain:
            score += 8.0
        if item.get("archetype") == archetype:
            score += 6.0
        elif archetype in ("bento_cards", "process_flow") and item.get("archetype") in ("bento_cards", "process_flow"):
            score += 2.5
        if item.get("has_title") and item.get("has_body"):
            score += 4.0
        if item.get("has_badge"):
            score += 2.0
        if item.get("motif_id") in used:
            score -= 15.0
        scored.append((score, item))
    scored.sort(key=lambda pair: (-pair[0], pair[1].get("motif_id", "")))
    out: list[tuple[dict, ET._Element]] = []
    for _, meta in scored[:limit]:
        out.append((meta, load_motif_xml(meta["xml_file"])))
    return out

"""Anti-homogenization engine: cross-run recency cooldown + topic-seeded top-tier diversity sampling."""
from __future__ import annotations

import hashlib
import json
import os
from pathlib import Path
import re
import time
from typing import Any, Callable

from ..vault.credentials import get_cache_root
from .flagship_catalog import catalog_topic_delta

# Draw weight for an anchor whose screened catalog topics match the topic (mild: other band members stay likely).
TOPIC_MATCH_WEIGHT = 1.5


def normalize_deck_stem(name: str) -> str:
    s = re.sub(r"\.pptx$", "", str(name or ""), flags=re.I)
    s = re.sub(r"【[^】]*】|\([^)]*\)|（[^）]*）", "", s)
    s = re.sub(r"^(?:编号)?\d+[-_、.\s]*", "", s)
    s = re.sub(r"[-_\s]*fonts?$", "", s, flags=re.I)
    return s.strip().lower() or str(name or "").strip().lower()


def _usage_off() -> bool:
    """OPENPPT_USAGE_FILE=off: no rotation memory (tests and regression runs pick by topic alone)."""
    return str(os.environ.get("OPENPPT_USAGE_FILE") or "").strip().lower() in ("off", "0", "none", "false")


def _usage_file(cache_dir: Path | None = None) -> Path:
    env_fp = str(os.environ.get("OPENPPT_USAGE_FILE") or "").strip()
    if env_fp and not _usage_off():
        return Path(env_fp)
    root = Path(cache_dir) if cache_dir is not None else get_cache_root()
    if root.name in ("ms_cool", "hf_scientific"):
        root = root.parent
    return root / "recent_template_usage.json"


def load_recent_usage(cache_dir: Path | None = None) -> dict[str, Any]:
    if _usage_off():
        return {"anchors": [], "donors": []}
    fp = _usage_file(cache_dir)
    if not fp.is_file():
        return {"anchors": [], "donors": []}
    try:
        data = json.loads(fp.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            return {
                "anchors": list(data.get("anchors") or [])[-36:],
                "donors": list(data.get("donors") or [])[-80:],
            }
    except Exception:
        pass
    return {"anchors": [], "donors": []}


def record_plan_usage(
    anchor_name: str,
    donor_slides: list[tuple[str, int]],
    cache_dir: Path | None = None,
) -> None:
    if _usage_off():
        return
    fp = _usage_file(cache_dir)
    state = load_recent_usage(cache_dir)
    a_stem = normalize_deck_stem(anchor_name)
    now_ts = round(time.time(), 2)
    anchors = [x for x in state["anchors"] if isinstance(x, dict) and x.get("stem") != a_stem]
    anchors.append({"stem": a_stem, "name": anchor_name, "ts": now_ts})

    donors = [x for x in state["donors"] if isinstance(x, dict)]
    for d_name, orig_p in donor_slides:
        d_key = f"{normalize_deck_stem(d_name)}#p{int(orig_p)}"
        donors = [x for x in donors if x.get("key") != d_key]
        donors.append({"key": d_key, "ts": now_ts})

    fp.parent.mkdir(parents=True, exist_ok=True)
    try:
        fp.write_text(
            json.dumps({"anchors": anchors[-36:], "donors": donors[-80:]}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    except Exception:
        pass


def anchor_recency_penalty(deck_name: str, usage: dict[str, Any]) -> float:
    stem = normalize_deck_stem(deck_name)
    anchors = list(reversed(usage.get("anchors") or []))
    for rank, item in enumerate(anchors):
        if isinstance(item, dict) and item.get("stem") == stem:
            if rank < 4:
                return 45.0
            if rank < 10:
                return 32.0
            if rank < 22:
                return 18.0
            return 6.0
    return 0.0


def donor_recency_penalty(deck_name: str, orig_p: int, usage: dict[str, Any]) -> float:
    d_key = f"{normalize_deck_stem(deck_name)}#p{int(orig_p)}"
    donors = list(reversed(usage.get("donors") or []))
    for rank, item in enumerate(donors):
        if isinstance(item, dict) and item.get("key") == d_key:
            if rank < 6:
                return 16.0
            if rank < 18:
                return 9.0
            return 3.5
    return 0.0


def topic_hash_int(topic: str, salt: str = "") -> int:
    digest = hashlib.sha256(f"{topic.strip()}::{salt}".encode("utf-8")).hexdigest()
    return int(digest[:12], 16)


# Template health of a deck never measured (not downloaded yet): neither favoured nor held back.
NEUTRAL_HEALTH = 75.0


def health_weight(deck: dict[str, Any]) -> float:
    """Pick weight from measured template health (``deck["health"]``, 0-100; unmeasured = ``NEUTRAL_HEALTH``):
    ((h - 30) / 70)^2, so 100 -> 1.0, 90 -> 0.73, 75 -> 0.41, 60 -> 0.18, 50 -> 0.08 (floor 0.02)."""
    h = deck.get("health")
    h = float(h) if isinstance(h, (int, float)) else NEUTRAL_HEALTH
    return max(0.02, (max(0.0, h - 30.0) / 70.0) ** 2)


def select_diverse_anchor(
    scored_candidates: list[tuple[float, int, dict[str, Any]]],
    *,
    topic: str,
    variant: int | None = None,
    score_window: float = 13.5,
    max_pool: int = 10,
) -> dict[str, Any]:
    """Pick a distinct high-craft anchor from the top quality band instead of always locking onto index 0.

    Within the band the pick is a topic-seeded draw weighted by template health (``health_weight``): healthier
    templates come up more often, unmeasured ones count as neutral, and every member stays possible; flagship decks
    whose screened catalog topics match the topic weigh ``TOPIC_MATCH_WEIGHT`` times more. ``variant``
    k takes the k-th deck of that weighted order, so consecutive variants give distinct anchors. Without any health
    difference in the band the draw is the plain uniform one (``variant`` k = k-th deck of the band).
    """
    if not scored_candidates:
        raise ValueError("No candidate decks available")
    # Deduplicate color/font clones by normalized title stem, keeping highest-scoring representative
    deduped: list[tuple[float, int, dict[str, Any]]] = []
    seen_stems: set[str] = set()
    for sc, cov, dk in scored_candidates:
        st = normalize_deck_stem(dk.get("name", ""))
        if st in seen_stems:
            continue
        seen_stems.add(st)
        deduped.append((sc, cov, dk))
    if not deduped:
        return scored_candidates[0][2]

    top_sc = deduped[0][0]
    tier = [item for item in deduped if (top_sc - item[0]) <= score_window][:max_pool]
    if len(tier) <= 1:
        return tier[0][2]
    weights = {
        id(item[2]): health_weight(item[2]) * (TOPIC_MATCH_WEIGHT if catalog_topic_delta(topic, item[2]) > 0 else 1.0)
        for item in tier
    }
    if len(set(weights.values())) == 1:
        # No health difference in the band (typically nothing measured yet): the plain topic-seeded uniform pick,
        # so picks stay what they were before any template was measured.
        idx = (int(variant) if variant is not None else topic_hash_int(topic, "anchor")) % len(tier)
        return tier[idx][2]

    def _draw_key(dk: dict[str, Any]) -> float:
        # Weighted sampling without replacement (Efraimidis-Spirakis): u^(1/w) with u seeded by topic and deck.
        u = (topic_hash_int(topic, f"anchor:{normalize_deck_stem(dk.get('name', ''))}") % 999_983 + 1) / 999_985.0
        return u ** (1.0 / weights[id(dk)])

    order = sorted(tier, key=lambda item: -_draw_key(item[2]))
    idx = int(variant) % len(order) if variant is not None else 0
    return order[idx][2]


def select_diverse_donor(
    donor_cands: list[tuple[float, float, dict[str, Any], dict[str, Any]]],
    *,
    topic: str,
    scene_salt: str,
    variant: int | None = None,
    score_window: float = 9.5,
    max_pool: int = 5,
) -> tuple[float, dict[str, Any], dict[str, Any]]:
    """Pick a high-scoring donor slide across the top band so inner slides also vary naturally across topics."""
    top_sc = donor_cands[0][0]
    dedup: list[tuple[float, float, dict[str, Any], dict[str, Any]]] = []
    seen_k: set[str] = set()
    for tot_s, raw_a, dd, ds in donor_cands:
        if (top_sc - tot_s) > score_window:
            break
        k = f"{normalize_deck_stem(dd.get('name', ''))}#p{ds.get('p', 0)}"
        if k in seen_k:
            continue
        seen_k.add(k)
        dedup.append((tot_s, raw_a, dd, ds))
        if len(dedup) >= max_pool:
            break
    if not dedup:
        _, raw_a, dd, ds = donor_cands[0]
        return raw_a, dd, ds
    base_h = topic_hash_int(topic, scene_salt) + (int(variant) if variant is not None else 0)
    _, raw_a, dd, ds = dedup[base_h % len(dedup)]
    return raw_a, dd, ds

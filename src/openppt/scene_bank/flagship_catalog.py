"""Visually screened catalog of the 170 flagship templates (package data ``data/flagship_catalog_v1.json``).

Every flagship deck was looked at page by page: verdict (保留 / 清洗后保留 / 淘汰), hue, polarity, style and topic
labels, a one-line summary, and where its TOC / chapter-divider / closing pages really are. Records are keyed by
vault code (``D012`` = manifest ``deck_code``), deck id and deck name.

``apply_flagship_catalog`` copies the verdict onto bank decks (planners hold back 淘汰 decks the way they hold back
unhealthy ones) and, for high-confidence records, the true structure role of every page (``cat_role``), which
``scene_validator.effective_slide_scene`` / ``slide_meta_satisfies_scene`` trust over the bank's scene labels.
"""

from __future__ import annotations

import json
import re
from functools import lru_cache
from pathlib import Path
from typing import Any, Mapping

CATALOG_PATH = Path(__file__).resolve().parents[1] / "data" / "flagship_catalog_v1.json"
REJECTED = "淘汰"
STRUCT_ROLES = ("toc", "section_divider", "closing")
# Only high-confidence records override the bank's page roles; the others are shown in listings only.
_STRUCT_OVERRIDE_CONFIDENCE = frozenset({"high"})
TOPIC_MATCH_BONUS = 4.0  # mild: a tie-breaker among similar anchors, never stronger than a domain clash

# Catalog topic label -> words in a topic / outline title that point to it.
_TOPIC_WORDS: dict[str, tuple[str, ...]] = {
    "农业/乡村振兴": ("农", "乡村", "粮", "种植", "养殖", "水产", "渔", "牧", "畜", "果园", "水果", "果树", "蔬",
                   "稻", "麦", "林下", "林业", "植保", "种业"),
    "信息科技/AI": ("AI", "人工智能", "智能", "算法", "大模型", "数据", "软件", "互联网", "数字", "物联网", "芯片",
                 "算力", "云", "区块链", "机器学习", "深度学习", "视觉", "通信", "5G", "网络"),
    "文化/非遗/文旅": ("非遗", "文化", "文旅", "旅游", "传承", "古籍", "古建", "陶", "瓷", "戏曲", "国潮", "汉服",
                   "刺绣", "民族", "历史", "博物", "手工", "竹编", "文创"),
    "智能制造/硬件": ("制造", "机器人", "无人机", "设备", "装备", "硬件", "机械", "工业", "传感", "自动化", "焊",
                  "电机", "3D打印", "巡检", "检测", "芯片"),
    "生物医药/健康": ("医", "药", "健康", "生物", "基因", "蛋白", "细胞", "临床", "病", "康复", "养老", "护理",
                  "疫苗", "诊断"),
    "环保/能源": ("环保", "能源", "碳", "光伏", "风电", "氢", "储能", "电池", "污水", "净水", "污染", "回收", "生态",
              "绿色", "节能", "水环境", "垃圾"),
    "商业/消费": ("商业", "消费", "电商", "品牌", "营销", "零售", "餐饮", "食品", "咖啡", "服装", "茶饮"),
    "教育/公益": ("教育", "教学", "课程", "儿童", "公益", "志愿", "助残", "培训", "留守", "支教", "校园"),
    "红色/思政": ("红色", "党建", "思政", "红旅", "革命", "党史", "爱国"),
}


def _norm(s: Any) -> str:
    s = str(s or "").strip().replace("\\", "/").lower()
    s = s.rsplit("/", 1)[-1]
    return re.sub(r"\.pptx$", "", s)


@lru_cache(maxsize=4)
def _load(path_str: str) -> dict[str, Any]:
    try:
        data = json.loads(Path(path_str).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {"decks": [], "by_key": {}}
    decks = [d for d in (data.get("decks") or []) if isinstance(d, dict) and d.get("code")]
    by_key: dict[str, dict[str, Any]] = {}
    for d in decks:
        for k in (d.get("code"), d.get("id"), d.get("name")):
            nk = _norm(k)
            if nk:
                by_key.setdefault(nk, d)
    return {"version": data.get("version"), "decks": decks, "by_key": by_key}


def load_flagship_catalog(path: str | Path | None = None) -> list[dict[str, Any]]:
    """All catalog records (one per flagship deck, sorted by code). Empty when the data file is missing."""
    return list(_load(str(path or CATALOG_PATH))["decks"])


def catalog_entry(deck_or_key: Mapping[str, Any] | str | None, *, path: str | Path | None = None) -> dict[str, Any] | None:
    """The record for a deck dict (by ``code`` / ``deck_code``, ``id``, ``name``, rel file name) or for a code / id /
    name string; None when the catalog does not list it. A bank deck annotated by ``apply_flagship_catalog`` is
    looked up by its ``catalog_code`` only ("" = same name as a catalog deck but a different file)."""
    by_key = _load(str(path or CATALOG_PATH))["by_key"]
    if isinstance(deck_or_key, Mapping) and "catalog_code" in deck_or_key:
        return by_key.get(_norm(deck_or_key.get("catalog_code"))) if deck_or_key.get("catalog_code") else None
    if isinstance(deck_or_key, Mapping):
        keys = [deck_or_key.get(k) for k in ("code", "deck_code", "id", "name", "rel")]
    else:
        keys = [deck_or_key]
    for k in keys:
        hit = by_key.get(_norm(k))
        if hit is not None:
            return hit
    return None


def is_catalog_rejected(deck: Mapping[str, Any]) -> bool:
    """True when the screening put the deck out (verdict 淘汰): planners skip it unless it is named or
    ``include_unhealthy`` is set."""
    if "catalog_verdict" in deck:
        return deck.get("catalog_verdict") == REJECTED
    ent = catalog_entry(deck)
    return bool(ent and ent.get("verdict") == REJECTED)


def structure_label(entry: Mapping[str, Any]) -> str:
    """``目录P2·过渡P3/9/15·封底P27`` / ``无目录·无过渡页·封底P22``."""
    toc = entry.get("toc")
    divs = [int(p) for p in entry.get("dividers") or []]
    clo = entry.get("closing")
    return "·".join((
        f"目录P{int(toc)}" if toc else "无目录",
        ("过渡P" + "/".join(str(p) for p in divs)) if divs else "无过渡页",
        f"封底P{int(clo)}" if clo else "无封底",
    ))


def catalog_fields(deck: Mapping[str, Any] | None, *, path: str | Path | None = None) -> dict[str, Any]:
    """Compact listing fields (empty dict when the deck is not in the catalog): code, verdict, look (hue·polarity·
    style), topics, one_line, structure, best pages; ``reject_reason`` for 淘汰 decks."""
    ent = catalog_entry(deck, path=path) if deck is not None else None
    if not ent:
        return {}
    out: dict[str, Any] = {
        "code": ent.get("code"),
        "verdict": ent.get("verdict"),
        "look": "·".join(x for x in (ent.get("hue"), ent.get("polarity"), "/".join(ent.get("style") or [])) if x),
        "topics": list(ent.get("topics") or []),
        "one_line": ent.get("one_line") or "",
        "structure": structure_label(ent),
        "best_pages": list(ent.get("best") or []),
    }
    if ent.get("verdict") == REJECTED and ent.get("reason"):
        out["reject_reason"] = ent["reason"]
    return out


def topic_labels(text: str | None) -> set[str]:
    """Catalog topic labels a topic / outline text points to (empty when nothing specific is recognised)."""
    t = str(text or "")
    return {lab for lab, words in _TOPIC_WORDS.items() if any(_has_word(t, w) for w in words)}


def _has_word(text: str, word: str) -> bool:
    if word.isascii():
        # "AI" / "5G" as a word, not inside "detail" / "chain"
        return re.search(rf"(?<![A-Za-z0-9]){re.escape(word)}(?![A-Za-z0-9])", text, re.IGNORECASE) is not None
    return word in text


def catalog_topic_delta(topic: str | None, deck: Mapping[str, Any], *, path: str | Path | None = None) -> float:
    """``TOPIC_MATCH_BONUS`` when the deck's screened topics share a label with the topic, else 0 (no penalty:
    domain clashes are handled by the planners' own affinity rules)."""
    want = topic_labels(topic)
    if not want:
        return 0.0
    ent = catalog_entry(deck, path=path)
    if not ent:
        return 0.0
    return TOPIC_MATCH_BONUS if want & set(ent.get("topics") or []) else 0.0


def page_roles(entry: Mapping[str, Any]) -> dict[int, str]:
    """``{page: role}`` for the catalog's TOC / divider / closing pages (1-based, as in the template)."""
    roles: dict[int, str] = {}
    if entry.get("toc"):
        roles[int(entry["toc"])] = "toc"
    for p in entry.get("dividers") or []:
        roles[int(p)] = "section_divider"
    if entry.get("closing"):
        roles[int(entry["closing"])] = "closing"
    return roles


def apply_flagship_catalog(bank: Mapping[str, Any] | None, *, path: str | Path | None = None) -> int:
    """Annotate bank decks in place; returns how many decks the catalog lists.

    Deck: ``catalog_code``, ``catalog_verdict`` and (淘汰 only) ``catalog_reason``. Pages of high-confidence records:
    ``cat_role`` = "toc" / "section_divider" / "closing" for the catalog's structure pages and "" for every other
    page (the catalog says it is none of these). Idempotent; flags of decks no longer listed are removed."""
    n = 0
    for deck in (bank or {}).get("decks") or []:
        # Looked up by the deck's own names, not by a catalog_code set on an earlier pass (banks are cached).
        ent = catalog_entry({k: deck.get(k) for k in ("code", "deck_code", "id", "name", "rel")}, path=path)
        n_deck = int(deck.get("n_slides") or 0) or len(deck.get("slides") or [])
        mismatch = bool(ent and n_deck and ent.get("n") and n_deck != int(ent["n"]))
        if mismatch or not ent:
            # Not listed, or a different file under a listed name (page numbers would not line up).
            for k in ("catalog_code", "catalog_verdict", "catalog_reason"):
                deck.pop(k, None)
            if mismatch:
                deck["catalog_code"] = ""
            for s in deck.get("slides") or []:
                s.pop("cat_role", None)
            continue
        n += 1
        deck["catalog_code"] = ent.get("code")
        deck["catalog_verdict"] = ent.get("verdict")
        if ent.get("verdict") == REJECTED:
            deck["catalog_reason"] = ent.get("reason") or "筛选淘汰"
        else:
            deck.pop("catalog_reason", None)
        override = ent.get("confidence") in _STRUCT_OVERRIDE_CONFIDENCE
        roles = page_roles(ent) if override else {}
        for s in deck.get("slides") or []:
            if override:
                s["cat_role"] = roles.get(int(s.get("p", 0) or 0), "")
            else:
                s.pop("cat_role", None)
    return n

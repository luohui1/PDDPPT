"""The page each rewrite_spec slide was filled for must be the page the deck has now.

`build_spec_template` stamps every slide with ``"_scene": "<scene> | <template> p<N>"``. A rewrite_spec filled from
one assemble and run against another (the outline gained images and the planner picked other pages, or a slide was
swapped without carrying the spec) writes each slot id into a different page's shapes: wrong boxes, wrong caps,
template text left behind. `spec_page_mismatches` compares the stamps with the contract's ``slide_scenes`` so the
rewrite stops with the exact pages instead.
"""
from __future__ import annotations

import re
from typing import Any

from ..privacy.vendor_lexicon import strip_vendor_tokens

_SCENE_TAG_RE = re.compile(r"^\s*(?P<scene>[^|]*?)\s*\|\s*(?P<deck>.*?)\s*p(?P<page>\d+)\s*$")


def parse_scene_tag(tag: Any) -> dict[str, Any] | None:
    m = _SCENE_TAG_RE.match(str(tag or ""))
    if not m:
        return None
    return {"scene": m.group("scene").strip(), "deck": m.group("deck").strip(), "page": int(m.group("page"))}


def _same_deck(a: str, b: str) -> bool:
    a = re.sub(r"\s+", "", strip_vendor_tokens(a or ""))
    b = re.sub(r"\s+", "", strip_vendor_tokens(b or ""))
    return not a or not b or a in b or b in a


def spec_page_mismatches(spec: dict[str, Any], contract: dict[str, Any] | None) -> list[dict[str, Any]]:
    """Slides whose ``_scene`` stamp names another template page than the contract's ``slide_scenes``."""
    if not isinstance(contract, dict):
        return []
    have: dict[int, dict[str, Any]] = {}
    for it in contract.get("slide_scenes") or []:
        try:
            have[int(it.get("slide"))] = it
        except (TypeError, ValueError, AttributeError):
            continue
    if not have:
        return []
    slides = spec.get("slides") if isinstance(spec, dict) else None
    out: list[dict[str, Any]] = []
    for key, sl in (slides.items() if isinstance(slides, dict) else []):
        if not isinstance(sl, dict) or "_scene" not in sl:
            continue
        try:
            s_no = int(key)
        except (TypeError, ValueError):
            continue
        tag = parse_scene_tag(sl.get("_scene"))
        cur = have.get(s_no)
        if tag is None or cur is None:
            continue
        try:
            cur_p = int(cur.get("orig_p"))
        except (TypeError, ValueError):
            continue
        cur_deck = str(cur.get("deck_name") or "")
        if tag["page"] != cur_p or not _same_deck(tag["deck"], cur_deck):
            out.append({
                "slide": s_no,
                "spec_page": f"{tag['deck']} p{tag['page']}",
                "deck_page": f"{cur_deck} p{cur_p}",
                "scene": str(cur.get("target_scene") or ""),
            })
    return out


def mismatch_message(rows: list[dict[str, Any]]) -> str:
    pages = "；".join(f"第{r['slide']}页按「{r['spec_page']}」填的，现在是「{r['deck_page']}」" for r in rows)
    return (
        f"rewrite_spec 和 assembled.pptx 的页面对不上：{pages}。槽位号会写进别的页的文本框。"
        "原因通常是重新 assemble（大纲加了 images / 改了页型）或 swap-slide 时没带 --spec。"
        "修法：用这次 assemble 输出的 work/spec_template.json 重新填这些页（其余页可照抄），"
        "或对换过的页运行 swap-slide … --spec work/rewrite_spec.json 让引擎搬运；不要改 _scene 硬过"
    )

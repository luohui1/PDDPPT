"""Template words a finished deck must not carry: the one list `rewrite`, `score` and `audit` judge leaks with.

Kept free of heavy imports so the rewriter, the scorer and the CLI can all call it.
"""
from __future__ import annotations

from typing import Any

# The marker the spec builder puts in must-fill slots (same literal as ``rewriter.slot_contract.MUST_FILL_MARK``).
MUST_FILL_MARK = "<必填："


def _strings(obj: Any, out: list[str], depth: int = 0) -> None:
    if depth > 8:
        return
    if isinstance(obj, str):
        out.append(obj)
    elif isinstance(obj, dict):
        for k, v in obj.items():
            if not str(k).startswith("_") and k not in ("path", "images", "page_map"):
                _strings(v, out, depth + 1)
    elif isinstance(obj, (list, tuple)):
        for v in obj:
            _strings(v, out, depth + 1)


def user_content_text(contract: dict[str, Any] | None) -> str:
    """The user's own words as the deck was planned from them: the outline stored in the contract and its topic."""
    if not isinstance(contract, dict):
        return ""
    parts: list[str] = []
    _strings(contract.get("outline"), parts)
    _strings(contract.get("topic"), parts)
    return "\n".join(parts)


def forbidden_template_words(spec: dict[str, Any] | None, contract: dict[str, Any] | None) -> list[str]:
    """Extra leak words for the faithful audit, the same for every command that judges a deck.

    - ``spec["extra_forbidden"]`` (the spec builder lists the template's brands and the must-fill marker there);
    - every brand the template carried (``contract["detected_donor_brands"]``, ``logo:`` entries excluded), however
      short and even when the filler wrote it: spec hints echo template text;
    - the must-fill marker ``<必填：``, always, so an unfilled marker is caught without a spec.

    A word the user's own content contains (the outline in ``contract["outline"]`` or the topic) is the user's, not
    the template's, and is dropped: a user from the template's own school writes its name legitimately. A custom user
    template's brands are the user's own, so they are not forbidden at all.
    """
    spec = spec if isinstance(spec, dict) else {}
    contract = contract if isinstance(contract, dict) else {}
    custom = bool(contract.get("custom_user_template"))
    brands = [
        str(b).strip() for b in contract.get("detected_donor_brands") or []
        if str(b).strip() and not str(b).strip().startswith("logo:")
    ]
    words: list[str] = []
    for w in [str(x).strip() for x in spec.get("extra_forbidden") or []] + ([] if custom else brands):
        if w and w not in words and not (custom and w in brands):
            words.append(w)
    user_text = user_content_text(contract).lower()
    if user_text:
        words = [w for w in words if w == MUST_FILL_MARK or w.lower() not in user_text]
    if MUST_FILL_MARK not in words:
        words.append(MUST_FILL_MARK)
    return words

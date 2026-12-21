"""A one-sentence title written into a short title slot: route it, or say exactly how to fix it.

Many templates give the page header a 4-7 character title slot and put a wider subtitle / kicker line under it. A
filler that writes the outline's 18-character sentence into the short slot gets it silently shrunk to a few points.
`route_long_title` moves the sentence into the page's headline slot (from the spec template's ``_title_plan``) when
that slot is free and a short label for the title slot can be taken from the sentence's first phrase or the chapter
name; otherwise it returns a warning naming the exact edit.
"""
from __future__ import annotations

import re
from typing import Any, Callable, Optional

_PHRASE_SPLIT_RE = re.compile(r"[，,。；;：:！!？?、\s]+")


def text_units(text: str) -> float:
    return sum(1.0 if ord(ch) > 0x2E7F else 0.5 for ch in str(text or "") if not ch.isspace())


def short_title(sentence: str, cap: float, chapter: Optional[str] = None) -> Optional[str]:
    """A label of at most ``cap`` characters: the sentence's first phrase, else the chapter name, else None."""
    first = _PHRASE_SPLIT_RE.split(str(sentence or "").strip())[0].strip() if sentence else ""
    if first and 2.0 <= text_units(first) <= cap + 0.3 and first != str(sentence).strip():
        return first
    ch = str(chapter or "").strip()
    if ch and 2.0 <= text_units(ch) <= cap + 0.3:
        return ch
    return None


def _free(val: Any, text_of: Callable[[Any], Optional[str]], sentence: str) -> bool:
    if val is None:
        return True
    txt = text_of(val)
    if txt is None:
        return False
    txt = txt.strip()
    return not txt or txt.startswith("[") or re.sub(r"\s+", "", txt) == re.sub(r"\s+", "", sentence)


def route_long_title(
    s_idx: int,
    title_plan: dict[str, Any],
    slots: dict[str, Any],
    hidden: set[str],
    text_of: Callable[[Any], Optional[str]],
    with_text: Callable[[Any, str], Any],
    chapter: Optional[str] = None,
    has_headline: bool = False,
) -> Optional[dict[str, Any]]:
    """Fix ``slots`` in place when the title slot holds a sentence far longer than its cap.

    Returns None when nothing is wrong, else ``{"routed": bool, "warning": str, ...}``. A title counts as too long
    when it is more than 1.3x its cap plus one character.
    """
    t_sid = str(title_plan.get("title_slot") or "")
    cap = title_plan.get("title_cap")
    if not t_sid or not cap or t_sid in hidden:
        return None
    sentence = (text_of(slots.get(t_sid)) or "").strip()
    if not sentence or sentence.startswith("[") or text_units(sentence) <= float(cap) * 1.3 + 1.0:
        return None
    n = text_units(sentence)
    h_sid = str(title_plan.get("headline_slot") or "")
    label = short_title(sentence, float(cap), chapter)
    if h_sid and label and _free(slots.get(h_sid), text_of, sentence):
        slots[h_sid] = sentence if slots.get(h_sid) is None or isinstance(slots.get(h_sid), str) else with_text(slots[h_sid], sentence)
        hidden.discard(h_sid)
        slots[t_sid] = with_text(slots[t_sid], label)
        return {
            "routed": True, "slide": s_idx, "title_slot": t_sid, "headline_slot": h_sid, "label": label,
            "warning": (
                f"Slide {s_idx}: {t_sid} 标题位只有 {cap} 字，写了 {n:.0f} 字：整句「{sentence}」已移到 {h_sid}（完整标题位），"
                f"{t_sid} 改成短标题「{label}」。要别的短标题就在 {t_sid} 写 ≤{cap} 字"
            ),
        }
    where = f'整句写进 "{h_sid}"' if h_sid else ('整句写进本页 "headline"' if not has_headline else "整句已在 headline")
    hint = f"（如「{label}」）" if label else ""
    return {
        "routed": False, "slide": s_idx, "title_slot": t_sid,
        "warning": (
            f"Slide {s_idx}: {t_sid} 标题位只有 {cap} 字，写了 {n:.0f} 字「{sentence}」会被缩得很小：把 \"{t_sid}\" 改成 ≤{cap} 字的短标题"
            f"{hint}，{where}；放不下就 swap-slide 换一张标题位更长的页"
        ),
    }


# ------------------------------------------------------------------------------------------- cover art title
# Calligraphy covers (D016 '智星') print the deck's name as 2-4 huge brush characters, with the rest of the title on a
# wider line below. A filler following "<=2字" cut the name ('山野' for 山野茶事, '分类' for 垃圾分类) or wrote the whole
# sentence there. The router puts a whole short name into the art slot and the rest of the title on the line below.

_ART_MIN_PT = 60.0
_ART_MAX_CHARS = 4
_ART_MIN_SCALE = 0.7  # the art characters may shrink to 70 % of the template size, no further
# Generic words that end a name inside a title ('垃圾分类|工作推进情况汇报', '山野茶事|2026年度市场营销总结').
_GENERIC_WORDS = (
    "年度", "季度", "年", "月", "工作", "推进", "情况", "汇报", "总结", "报告", "述职", "答辩", "路演", "项目", "计划",
    "方案", "介绍", "展示", "分析", "研究", "市场", "营销", "经营", "发展", "建设", "管理", "成果", "进展", "规划",
    "策划", "复盘", "回顾", "展望", "专题", "主题", "说明", "演示", "宣讲", "培训", "课件", "暨", "的", "与", "和", "及",
    "基于", "关于", "面向", "针对", "浅谈", "论",
)
_CJK_CHAR_RE = re.compile(r"[㐀-鿿]")
_SEP_STRIP = " \t\u3000·・|｜/、，,：:；;-—_"


def _is_cjk(ch: str) -> bool:
    return bool(_CJK_CHAR_RE.match(ch))


def name_chunks(title: str) -> list[str]:
    """CJK runs of ``title`` cut at digits, Latin, punctuation and generic words: the candidate names.

    '某街道2026年垃圾分类工作推进情况汇报' -> ['某街道', '垃圾分类']; '山野茶事2026年度市场营销总结' -> ['山野茶事']."""
    runs = re.findall(r"[㐀-鿿]+", str(title or ""))
    out: list[str] = []
    for run in runs:
        cur = ""
        i = 0
        while i < len(run):
            hit = next((w for w in _GENERIC_WORDS if run.startswith(w, i)), None)
            if hit is not None:
                if cur:
                    out.append(cur)
                cur = ""
                i += len(hit)
                continue
            cur += run[i]
            i += 1
        if cur:
            out.append(cur)
    return [c for c in out if len(c) >= 2]


def whole_art_name(art: str, title: str, cap: int) -> Optional[str]:
    """The whole name for an art slot of ``cap`` characters, or None when there is none.

    ``art`` already short and a whole chunk (or not from the title at all) -> itself; a fragment of a chunk that fits
    ('分类' of '垃圾分类') -> the chunk; ``art`` too long -> its first chunk that fits."""
    art = re.sub(r"\s+", "", str(art or ""))
    title_n = re.sub(r"\s+", "", str(title or ""))
    if not art:
        return None
    chunks = name_chunks(title_n) if title_n else []
    if len(art) <= cap:
        for ch in chunks:
            if art in ch and art != ch:
                return ch if len(ch) <= cap else art
        return art
    for ch in name_chunks(art):
        if 2 <= len(ch) <= cap and art.startswith(ch):
            return ch
    for ch in chunks:
        if 2 <= len(ch) <= cap and ch in art:
            return ch
    return None


def _remove_once(text: str, piece: str) -> str:
    t = re.sub(r"\s+", "", str(text or ""))
    if piece and piece in t:
        t = t.replace(piece, "", 1)
    t = t.strip(_SEP_STRIP)
    return t[1:] if t.startswith("的") else t


def route_cover_art_title(
    s_idx: int,
    c_slots: list[dict[str, Any]],
    slots: dict[str, Any],
    hidden: set[str],
    text_of: Callable[[Any], Optional[str]],
    with_text: Callable[[Any, str], Any],
    deck_title: Optional[str] = None,
) -> Optional[dict[str, Any]]:
    """Cover art title: a whole short name in the 2-4 character art slot, the rest of the title on the wider title line.

    ``c_slots``: the contract's slot records for the cover; ``slots``: the filler's slot values (fixed in place);
    ``deck_title``: the outline's cover title. Returns None when the page has no art slot or nothing had to move,
    else {"art_slot", "cap", "name", "rest_slot", "rest", "warning", ...}. Never cuts a word: without a whole name
    that fits, the art slot is hidden and the full title goes on the title line."""
    def _cap_of(sl: dict[str, Any]) -> int:
        box = sl.get("box_pt") or [0, 0, 0, 0]
        pt = float(sl.get("max_pt") or 0.0)
        fit = int(float(box[2]) / max(1.0, _ART_MIN_SCALE * pt * 1.02)) if pt else 0
        return max(2, min(_ART_MAX_CHARS, fit))

    titles = [
        sl for sl in c_slots
        if isinstance(sl, dict) and str(sl.get("role_hint") or "") in ("cover_title", "title")
        and not sl.get("is_vertical")
    ]
    art_cands = [
        sl for sl in titles
        if float(sl.get("max_pt") or 0.0) >= _ART_MIN_PT and float(sl.get("orig_u") or 99) <= _ART_MAX_CHARS
    ]
    if not art_cands:
        return None
    art_sl = max(art_cands, key=lambda s: float(s.get("max_pt") or 0.0))
    a_sid = str(art_sl.get("slot_id"))
    if a_sid in hidden:
        return None
    cap = _cap_of(art_sl)
    art_txt = re.sub(r"\s+", "", text_of(slots.get(a_sid)) or "")
    if not art_txt or art_txt.startswith("["):
        return None
    a_box = art_sl.get("box_pt") or [0, 0, 0, 0]
    rest_cands = [
        sl for sl in c_slots
        if isinstance(sl, dict) and sl is not art_sl and str(sl.get("role_hint") or "") in ("cover_title", "cover_subtitle", "title", "subtitle")
        and float((sl.get("budget_u") or [0, 0])[1] or 0) >= 5.0 and float((sl.get("box_pt") or [0, 0])[1]) > float(a_box[1])
    ]
    rest_cands.sort(key=lambda s: (str(s.get("role_hint")) not in ("cover_title", "title"), float((s.get("box_pt") or [0, 0])[1])))
    title = re.sub(r"\s+", "", str(deck_title or ""))
    name = whole_art_name(art_txt, title or art_txt, cap)
    if name == art_txt:
        return None

    def _cur(sl: dict[str, Any]) -> str:
        sid = str(sl.get("slot_id"))
        txt = "" if sid in hidden else re.sub(r"\s+", "", text_of(slots.get(sid)) or "")
        return "" if txt.startswith("[") else txt

    # The line that takes the rest: one already carrying the title (it holds the name or the art text), else the
    # first visible empty line, else the first hidden one. A line with other content of the filler is never taken.
    keys = [k for k in (name, art_txt) if k]
    rest_sl = next((sl for sl in rest_cands if any(k in _cur(sl) for k in keys)), None)
    if rest_sl is None:
        rest_sl = next((sl for sl in rest_cands if str(sl.get("slot_id")) not in hidden and not _cur(sl)), None)
    if rest_sl is None:
        rest_sl = next((sl for sl in rest_cands if str(sl.get("slot_id")) in hidden), None)
    r_sid = str(rest_sl.get("slot_id")) if rest_sl else ""
    rest_txt_cur = _cur(rest_sl) if rest_sl is not None else ""
    moved = ""
    out: dict[str, Any] = {"routed": True, "slide": s_idx, "art_slot": a_sid, "cap": cap, "name": name, "rest_slot": r_sid}
    if name is None:
        # no whole short name: the art slot goes, the full title is written once on the title line
        full = max((art_txt, title, rest_txt_cur), key=len)
        if not r_sid:
            out.update(routed=False, warning=(
                f"Slide {s_idx}: {a_sid} 是 {cap} 个大字的艺术标题位，「{art_txt}」里找不到能整个放下的短名称：在 {a_sid} 写 ≤{cap} 字的"
                f"完整名称（品牌名、项目名），整句标题写进副标题位；不要把一个词拆开"
            ))
            return out
        slots[r_sid] = with_text(slots.get(r_sid), full) if slots.get(r_sid) is not None else full
        hidden.discard(r_sid)
        slots.pop(a_sid, None)
        hidden.add(a_sid)
        out.update(rest=full, warning=(
            f"Slide {s_idx}: {a_sid} 是 {cap} 个大字的艺术标题位，「{art_txt}」里没有能整个放下的短名称：已隐藏 {a_sid}，"
            f"整句标题「{full}」写在 {r_sid}。想要大字就在 {a_sid} 写 ≤{cap} 字的完整名称（品牌名、项目名），其余留在 {r_sid}"
        ))
        return out
    new_val = with_text(slots.get(a_sid), name)
    if isinstance(new_val, dict) and len(name) != len(art_txt):
        new_val.pop("sz", None)  # a size chosen for the old character count would wrap the whole name
    slots[a_sid] = new_val
    if r_sid:
        if rest_txt_cur and (name in rest_txt_cur or art_txt in rest_txt_cur):
            moved = _remove_once(rest_txt_cur, name if name in rest_txt_cur else art_txt)
            if not moved:
                # the line only repeated the name now printed large: it goes, the name is not shown twice
                slots.pop(r_sid, None)
                hidden.add(r_sid)
                out["rest_hidden"] = True
        elif not rest_txt_cur:
            src = title if title and name in title else art_txt
            moved = _remove_once(src, name)
        else:
            moved = ""
        if moved and moved != rest_txt_cur:
            slots[r_sid] = with_text(slots.get(r_sid), moved) if slots.get(r_sid) is not None else moved
            hidden.discard(r_sid)
    out["rest"] = moved
    was = "是半个词" if len(art_txt) < len(name) else "太长"
    out["warning"] = (
        f"Slide {s_idx}: {a_sid} 是 2-{cap} 个大字的艺术标题位，原写「{art_txt}」{was}：已写成完整名称「{name}」"
        + (f"，其余「{moved}」放进 {r_sid}" if moved else "")
        + f"。艺术位只写 ≤{cap} 字的完整名称，不要把一个词拆成两种字号"
    )
    return out

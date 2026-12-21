"""Deck-wide chapter numbering: pure helpers, no I/O.

One module decides which chapter each output slide belongs to and how chapter numbers are written, so the spec
builder, the rewriter and the audit can no longer disagree:

- `chapter_index_by_slide`: chapter k (and section j) for each output slide. It reads the outline first
  (``contract["outline"]`` page_map plus ``pages[*].chapter``), then the positions of the placed chapter dividers,
  and returns None when neither is available. It never splits evenly, because writing numbers from a guess is
  unsafe.
- `classify_number` / `numeral` / `format_number` / `renumber_label`: read a bare number label ('01', '1.', '一',
  '壹', 'PART 01', '第一章', '（一）', '①', 'Ⅱ') as (style, value), and render another value in the same style.
- `split_title_prefix` / `format_title_prefix` / `normalize_title_prefix`: content-title prefixes ('2.3.1 ',
  '02.', '一、', '第一章 ', '01 '), guarded so that quantities ('1.5倍…', '3.5亿…', '0.5mm…', '3 大优势', '5G…')
  are never taken for chapter numbers.
- `title_prefix_plan` / `title_prefix_policy`: one prefix policy per deck. If at least half of the template's
  content titles carry a prefix, the policy is 'chapter' or 'chapter_section'; otherwise it is 'none'.
- `content_title_slot` / `detect_content_badges`: the chapter badge on a content page header (sci_toc5's '二').
- `plan_deck_numbering`: everything above for one contract, as a JSON-safe dict.

This module deliberately imports nothing from cli / slot_contract / faithful_rewriter, so those files only need
thin call sites. User-facing strings (warnings, notes) are Chinese.
"""
from __future__ import annotations

from collections import Counter
from dataclasses import asdict, dataclass
import re
from typing import Any, Iterable, NamedTuple

__all__ = [
    "FAMILIES",
    "STRUCTURAL_SCENES",
    "TITLE_PREFIX_POLICIES",
    "NumStyle",
    "NumberMatch",
    "TitlePrefix",
    "classify_number",
    "numeral",
    "format_number",
    "renumber_label",
    "split_title_prefix",
    "format_title_prefix",
    "normalize_title_prefix",
    "title_prefix_plan",
    "title_prefix_policy",
    "chapter_index_by_slide",
    "content_title_slot",
    "detect_content_badges",
    "plan_deck_numbering",
]

STRUCTURAL_SCENES: frozenset[str] = frozenset({"cover", "toc", "section_divider", "closing"})
TITLE_PREFIX_POLICIES: tuple[str, ...] = ("chapter", "chapter_section", "none")

# ---- numeral families --------------------------------------------------------------------------------------------

_CN = "一二三四五六七八九十"
_CAP = "壹贰叁肆伍陆柒捌玖拾"


def _glyph_run(start: int, n: int) -> str:
    return "".join(chr(start + i) for i in range(n))


# ①..⑳ ㉑..㉟ ㊱..㊿ | ❶..❿ ⓫..⓴ | ➀..➉ | ➊..➓ | Ⅰ..Ⅻ | ⅰ..ⅻ
_GLYPH_FAMILIES: tuple[tuple[str, str], ...] = (
    ("circled", _glyph_run(0x2460, 20) + _glyph_run(0x3251, 15) + _glyph_run(0x32B1, 15)),
    ("circled_neg", _glyph_run(0x2776, 10) + _glyph_run(0x24EB, 10)),
    ("circled_sans", _glyph_run(0x2780, 10)),
    ("circled_sans_neg", _glyph_run(0x278A, 10)),
    ("roman", _glyph_run(0x2160, 12)),
    ("roman_lower", _glyph_run(0x2170, 12)),
)
_GLYPHS: dict[str, str] = dict(_GLYPH_FAMILIES)
_GLYPH_INDEX: dict[str, tuple[str, int]] = {ch: (fam, i + 1) for fam, run in _GLYPH_FAMILIES for i, ch in enumerate(run)}
_GLYPH_CLASS = re.escape("".join(_GLYPH_INDEX))

FAMILIES: tuple[str, ...] = (
    "arabic", "cn", "cn_cap",
    "circled", "circled_neg", "circled_sans", "circled_sans_neg",
    "roman", "roman_lower", "roman_ascii", "roman_ascii_lower",
    "en_word", "en_word_title", "en_word_lower",
)
# English number words count only after PART / CHAPTER / SECTION ('PART ONE', 'Chapter Two').
_EN_WORDS: tuple[str, ...] = (
    "ONE", "TWO", "THREE", "FOUR", "FIVE", "SIX", "SEVEN", "EIGHT", "NINE", "TEN",
    "ELEVEN", "TWELVE", "THIRTEEN", "FOURTEEN", "FIFTEEN", "SIXTEEN", "SEVENTEEN", "EIGHTEEN", "NINETEEN", "TWENTY",
)
_EN_VALUES: dict[str, int] = {w: i + 1 for i, w in enumerate(_EN_WORDS)}
_EN_WRAP_WORDS = ("PART", "CHAPTER", "SECTION")

_ROMAN_VALUES: tuple[tuple[int, str], ...] = (
    (1000, "M"), (900, "CM"), (500, "D"), (400, "CD"), (100, "C"), (90, "XC"),
    (50, "L"), (40, "XL"), (10, "X"), (9, "IX"), (5, "V"), (4, "IV"), (1, "I"),
)
_FULLWIDTH_DIGITS = str.maketrans("０１２３４５６７８９", "0123456789")


def _cn_numeral(k: int, digits: str) -> str:
    ones, ten = digits[:9], digits[9]
    if 1 <= k <= 10:
        return digits[k - 1]
    if 11 <= k <= 19:
        return ten + ones[k - 11]
    t, o = divmod(k, 10)
    return ones[t - 1] + ten + (ones[o - 1] if o else "")


_CN_VALUES: dict[str, int] = {_cn_numeral(k, _CN): k for k in range(1, 100)}
_CAP_VALUES: dict[str, int] = {_cn_numeral(k, _CAP): k for k in range(1, 100)}


def _to_roman(k: int) -> str:
    out = []
    for v, s in _ROMAN_VALUES:
        while k >= v:
            out.append(s)
            k -= v
    return "".join(out)


def _from_roman(tok: str) -> int | None:
    """ASCII roman numeral 1..39 in canonical form; a run of X alone ('X', 'XX', 'XXX') is a placeholder, not 10."""
    if not tok or not (tok.isupper() or tok.islower()):
        return None
    up = tok.upper()
    if set(up) - set("IVX") or set(up) == {"X"}:
        return None
    total, i = 0, 0
    for v, s in _ROMAN_VALUES:
        while up.startswith(s, i):
            total += v
            i += len(s)
    if i != len(up) or not 1 <= total <= 39 or _to_roman(total) != up:
        return None
    return total


def _parse_token(tok: str) -> tuple[str, int, int] | None:
    """(family, value, width) of one numeral token; value is always >= 1."""
    if tok.isascii() and tok.isdigit():
        v = int(tok)
        return ("arabic", v, len(tok)) if v >= 1 else None
    if tok in _CN_VALUES:
        return ("cn", _CN_VALUES[tok], 1)
    if tok in _CAP_VALUES:
        return ("cn_cap", _CAP_VALUES[tok], 1)
    if len(tok) == 1 and tok in _GLYPH_INDEX:
        fam, v = _GLYPH_INDEX[tok]
        return (fam, v, 1)
    v = _from_roman(tok)
    if v:
        return ("roman_ascii" if tok.isupper() else "roman_ascii_lower", v, 1)
    v = _EN_VALUES.get(tok.upper()) if tok.isascii() else None
    if v:
        if tok.isupper():
            return ("en_word", v, 1)
        if tok.istitle():
            return ("en_word_title", v, 1)
        if tok.islower():
            return ("en_word_lower", v, 1)
    return None


def numeral(k: int, family: str, width: int = 1) -> str | None:
    """The numeral for ``k`` in ``family`` ('03', '十二', '贰', '③', 'Ⅳ', 'IX'); None when it cannot be written
    (k < 1, an unknown family, or past the last glyph of a glyph family)."""
    try:
        k = int(k)
    except (TypeError, ValueError):
        return None
    if k < 1:
        return None
    if family == "arabic":
        return str(k).zfill(max(1, int(width or 1)))
    if family in ("cn", "cn_cap"):
        return _cn_numeral(k, _CN if family == "cn" else _CAP) if k <= 99 else None
    if family in ("roman", "roman_lower"):
        if k <= 12:
            return _GLYPHS[family][k - 1]
        r = _to_roman(k)
        return r if family == "roman" else r.lower()
    if family in ("roman_ascii", "roman_ascii_lower"):
        r = _to_roman(k)
        return r if family == "roman_ascii" else r.lower()
    if family in ("en_word", "en_word_title", "en_word_lower"):
        if k > len(_EN_WORDS):
            return None
        w = _EN_WORDS[k - 1]
        return w if family == "en_word" else (w.title() if family == "en_word_title" else w.lower())
    run = _GLYPHS.get(family)
    if run is not None:
        return run[k - 1] if k <= len(run) else None
    return None


@dataclass(frozen=True)
class NumStyle:
    """How a chapter number is written. ``wrap`` holds the numeral as '{}' ('{}', 'PART {}', '第{}章', '（{}）');
    ``sep`` is what follows the wrapped numeral ('', '.', '、', ' ', '：'); ``width`` zero-pads arabic numerals."""

    family: str = "arabic"
    width: int = 1
    wrap: str = "{}"
    sep: str = ""

    def as_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, d: Any) -> "NumStyle | None":
        if isinstance(d, NumStyle):
            return d
        if not isinstance(d, dict) or str(d.get("family") or "") not in FAMILIES:
            return None
        wrap = str(d.get("wrap") or "{}")
        try:
            width = int(d.get("width") or 1)
        except (TypeError, ValueError):
            width = 1
        return cls(str(d["family"]), width, wrap if "{}" in wrap else "{}", str(d.get("sep") or ""))

    def render(self, k: int) -> str | None:
        return format_number(k, self)


class NumberMatch(NamedTuple):
    style: NumStyle
    value: int


def format_number(k: int, style: NumStyle | dict | None) -> str | None:
    """``k`` written in ``style`` (wrap and separator included): 'PART 03', '第三章', '（四）', '05.'."""
    st = NumStyle.from_dict(style) if not isinstance(style, NumStyle) else style
    if st is None:
        return None
    n = numeral(k, st.family, st.width)
    if n is None:
        return None
    return st.wrap.replace("{}", n, 1) + st.sep


# ---- bare number labels ------------------------------------------------------------------------------------------

_TOKEN = rf"(?:\d{{1,2}}|[{_CN}]{{1,3}}|[{_CAP}]{{1,3}}|[{_GLYPH_CLASS}]|[IVXivx]{{1,6}})"
_WORD_TOKEN = rf"(?:{_TOKEN}|[A-Za-z]{{3,9}})"  # after PART / CHAPTER / SECTION only
_SEP_CHARS = ".、．:："
_LABEL_DI_RE = re.compile(rf"^(?P<pre>第 ?)(?P<n>{_TOKEN})(?P<post> ?(?:章|节|部分|篇|部|讲|单元))(?P<sep>[{_SEP_CHARS}]?)$")
_LABEL_WORD_RE = re.compile(
    rf"^(?P<pre>(?:PART|CHAPTER|SECTION|CH|SEC|NO)\.? ?[\-_:：]? ?)(?P<n>{_WORD_TOKEN})(?P<sep>[{_SEP_CHARS}]?)$", re.I
)
_LABEL_PAREN_RE = re.compile(rf"^(?P<pre>[(（] ?)(?P<n>{_TOKEN})(?P<post> ?[)）])$")
_LABEL_BARE_RE = re.compile(rf"^(?P<n>{_TOKEN})(?P<sep>[{_SEP_CHARS})）]?)$")


def _squash(text: Any) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip().translate(_FULLWIDTH_DIGITS)


def _word_numeral_ok(family: str, pre: str) -> bool:
    """ASCII roman numerals and English number words need a gap after the wrap word ('PART II', not 'NOV'), and
    English words only follow PART / CHAPTER / SECTION ('NO ONE' is not a label)."""
    if not (family.startswith("roman_ascii") or family.startswith("en_word")):
        return True
    if pre and pre[-1].isalpha():
        return False
    return not family.startswith("en_word") or re.sub(r"[\s.\-_:：]+", "", pre).upper() in _EN_WRAP_WORDS


def classify_number(text: Any) -> NumberMatch | None:
    """(style, value) of a bare chapter-number label, else None.

    '01' -> arabic width 2; '1.' -> arabic sep '.'; '一' -> cn; '壹' -> cn_cap; 'PART 01' -> arabic width 2 wrap
    'PART {}'; '第二部分' -> cn wrap '第{}部分'; '（一）' -> cn wrap '（{}）'; '①' -> circled; 'Ⅲ' -> roman;
    'PART ONE' -> en_word. ASCII roman numerals count only with a wrap word or a separator ('PART II', 'IV.'), and a
    run of X never does ('XX' is a placeholder). '一流学科', '3D打印', '2024年', '5G', 'NOV' and '00' are not labels.
    """
    t = _squash(text)
    if not t or len(t) > 20:
        return None
    for rx, wrapped in ((_LABEL_DI_RE, True), (_LABEL_WORD_RE, True), (_LABEL_PAREN_RE, True), (_LABEL_BARE_RE, False)):
        m = rx.match(t)
        if not m:
            continue
        parsed = _parse_token(m.group("n"))
        if parsed is None:
            return None
        family, value, width = parsed
        gd = m.groupdict()
        pre, post, sep = gd.get("pre") or "", gd.get("post") or "", gd.get("sep") or ""
        if family.startswith("roman_ascii") and not wrapped and not sep:
            return None  # bare 'II' / 'VI' / 'IV' are words or abbreviations as often as numbers
        if not _word_numeral_ok(family, pre):
            return None  # 'NOV', 'CHI', 'NO ONE'
        return NumberMatch(NumStyle(family, width, f"{pre}{{}}{post}", sep), value)
    return None


def renumber_label(text: Any, k: int) -> str | None:
    """``text`` (a bare number label) rewritten for value ``k`` in its own style, keeping the surrounding
    whitespace ('02' -> '03', 'PART 01' -> 'PART 04', '第一章' -> '第二章'); None if it is not a label or ``k``
    cannot be written in its family."""
    m = classify_number(text)
    if m is None:
        return None
    new = format_number(k, m.style)
    if new is None:
        return None
    s = str(text)
    lead, trail = s[: len(s) - len(s.lstrip())], s[len(s.rstrip()):]
    return lead + new + trail


# ---- content-title prefixes --------------------------------------------------------------------------------------

class TitlePrefix(NamedTuple):
    """A chapter prefix found at the start of a title.

    kind: 'd.d' (value = (k, j) or (k, j, l)), 'chapter' ('一、', '02.', '第一章', 'PART 01', '（一）', '①'; value = k)
    or 'bare' ('01 项目简介'; value = k). ``prefix`` is the exact leading text that was matched (separator and
    following spaces included), ``rest`` the title without it, ``style`` how the chapter number was written.
    """

    kind: str
    value: Any
    rest: str
    prefix: str
    style: NumStyle


_TP_DD_RE = re.compile(r"^(?P<a>\d{1,2})[.．](?P<b>\d{1,2})(?:[.．](?P<c>\d{1,2}))?(?![.．]?\d)(?P<sep>\s*[、:：.．]?\s*)")
_TP_DI_RE = re.compile(rf"^(?P<pre>第\s*)(?P<n>{_TOKEN})(?P<post>\s*(?:章|节|部分|篇|部|讲|单元))(?P<sep>\s*[、.．:：]?\s*)")
_TP_WORD_RE = re.compile(
    rf"^(?P<pre>(?:PART|CHAPTER|SECTION)\s*[.\-_]?\s*)(?P<n>{_WORD_TOKEN})(?P<sep>\s*[.:：\-—、]?\s*)", re.I
)
_TP_PAREN_RE = re.compile(rf"^(?P<pre>[(（]\s*)(?P<n>{_TOKEN})(?P<post>\s*[)）])(?P<sep>\s*)")
_TP_SEP_RE = re.compile(rf"^(?P<n>{_TOKEN})(?P<sep>\s*(?:、|[:：.．](?![0-9]))\s*)")
_TP_GLYPH_RE = re.compile(rf"^(?P<n>[{_GLYPH_CLASS}])(?P<sep>\s*[、.．:：]?\s*)")
_TP_BARE_RE = re.compile(r"^(?P<n>\d{1,2})(?P<sep>\s+)")

# A quantity word right after a number means the number is a value ('1.5倍', '3.5亿', '2 年'), not a chapter.
# Each word maps to the next characters that turn it into an ordinary title word instead ('分析', '成果', '年度').
_MEASURE_WORDS: dict[str, str] = {
    "倍": "", "亿": "", "万": "物", "千": "兆", "百": "科度", "元": "素宇件", "%": "", "％": "", "‰": "", "℃": "",
    "°": "", "度": "量", "年": "度会鉴", "月": "度球", "日": "常志程", "天": "线然文气空津", "周": "期边",
    "小时": "", "秒": "", "分": "析布类工享子区解", "米": "", "克": "隆服", "吨": "", "升": "级温高华", "寸": "",
    "级": "联别", "折": "叠线", "成": "果效本员立都", "岁": "", "版": "本图权块", "代": "码表谢理", "亩": "", "斤": "",
    # phases, types, numbered things and tiers: 'Ⅲ 期', '2 型糖尿病', '1 号线', '四线城市', '二季度'
    "期": "刊待望间末限货盼许", "型": "", "号": "召称角", "线": "上下索路性程条框", "季度": "",
}
# Counters only follow an integer ('3 大优势', '5 个案例'); they are checked for bare prefixes, never after a
# separator ('一、大数据背景' is a title).
_COUNTER_WORDS: dict[str, str] = {
    "大": "数模型学会赛脑厦", "小": "组结型学", "个": "人性体", "项": "目", "点": "云评", "条": "件例",
    "种": "植子类群", "类": "型别脑", "款": "", "步": "骤", "招": "生聘标", "次": "序", "名": "称单", "人": "才工员民群",
    "位": "置", "家": "庭居", "层": "次面级", "批": "次", "组": "织成件", "件": "", "套": "餐", "台": "站账", "张": "",
    "份": "额", "所": "有", "座": "谈", "只": "", "支": "撑持付", "场": "景", "轮": "廓", "方面": "", "要素": "",
    "维": "护度修", "重": "点要大", "阶段": "",
}
_LATIN_UNITS = frozenset({
    "mm", "cm", "km", "m", "nm", "um", "kg", "g", "mg", "t", "s", "ms", "min", "h", "hr", "hz", "khz", "mhz", "ghz",
    "kb", "mb", "gb", "tb", "b", "k", "w", "kw", "mw", "v", "kv", "x", "d", "px", "pt", "dpi", "fps", "bps", "ppm",
    "l", "ml", "nd", "rd", "st", "th", "mph", "kph", "rpm", "kwh", "mah", "wh", "ah", "cc", "lb", "lbs", "oz", "ft",
    "in", "yd", "mi", "gw", "tw", "ev", "kev", "mev", "gev", "db", "pa", "kpa", "mpa", "gpa", "mol", "cm2", "ma",
})
_OPENERS = "“\"'‘《「『【[（("


def _is_cjk(ch: str) -> bool:
    return "\u4e00" <= ch <= "\u9fff" or "\u3400" <= ch <= "\u4dbf" or "\uf900" <= ch <= "\ufaff"


def _starts_with_word(rest: str, words: dict[str, str]) -> bool:
    for w, unless in words.items():
        if rest.startswith(w):
            nxt = rest[len(w): len(w) + 1]
            if not (unless and nxt and nxt in unless):
                return True
    return False


def _title_follows(rest: str, *, spaced: bool, counters: bool) -> bool:
    """True when ``rest`` (the text right after a d.d or bare number and its spacing) starts a title, not a unit."""
    body = rest.lstrip()
    if not body:
        return False
    if _starts_with_word(body, _MEASURE_WORDS) or (counters and _starts_with_word(body, _COUNTER_WORDS)):
        return False
    ch = body[0]
    if _is_cjk(ch) or ch in _OPENERS:
        return True
    if ch.isascii() and ch.isalpha():
        run = re.match(r"[A-Za-z]+", body).group(0)
        if run.lower() in _LATIN_UNITS:
            return False
        return spaced or len(run) > 1
    return False


def _sep_norm(sep: str) -> str:
    return re.sub(r"\s+", " ", sep)


def _parse_title_prefix(text: str, allow_bare: bool) -> TitlePrefix | None:
    """The prefix of ``text`` with only the structural guards (no template / chapter-count checks)."""
    s = str(text or "")
    body = s.lstrip().translate(_FULLWIDTH_DIGITS)
    lead = len(s) - len(body)
    if not body:
        return None

    def done(kind: str, value: Any, end: int, style: NumStyle) -> TitlePrefix | None:
        rest = s[lead + end:]
        if not rest.strip():
            return None
        return TitlePrefix(kind, value, rest, s[: lead + end], style)

    m = _TP_DD_RE.match(body)
    if m:
        a, b, c = int(m.group("a")), int(m.group("b")), m.group("c")
        if not 1 <= b <= 30 or (c is not None and not 1 <= int(c) <= 30) or a < 1:
            return None  # section numbers run 1..30 ('2.0时代', '4.95 …' are values)
        sep = m.group("sep")
        if not sep.strip() and not _title_follows(body[m.end():], spaced=bool(sep), counters=False):
            return None  # no explicit separator: the number must be followed by title text, not a unit
        value = (a, b) if c is None else (a, b, int(c))
        return done("d.d", value, m.end(), NumStyle("arabic", len(m.group("a")), "{}", _sep_norm(sep)))

    for rx in (_TP_DI_RE, _TP_WORD_RE, _TP_PAREN_RE, _TP_SEP_RE, _TP_GLYPH_RE):
        m = rx.match(body)
        if not m:
            continue
        parsed = _parse_token(m.group("n"))
        if parsed is None:
            continue
        family, value, width = parsed
        gd = m.groupdict()
        pre, post, sep = gd.get("pre") or "", gd.get("post") or "", gd.get("sep") or ""
        if not _word_numeral_ok(family, pre):
            continue  # 'PARTI' / 'SECTIONV': no gap between the word and the numeral
        rest = body[m.end():]
        if not rest.strip():
            return None
        if rx is _TP_GLYPH_RE and not sep.strip():
            if not sep and family in ("roman", "roman_lower"):
                return None  # 'Ⅲ期临床', 'Ⅱ型糖尿病': a roman glyph glued to the text names a phase or a type
            if _starts_with_word(rest.lstrip(), _MEASURE_WORDS):
                return None  # 'Ⅲ 期…', '① 号…': no separator and a quantity word, so the number is a value
        if rx is _TP_SEP_RE:
            nxt = re.match(rf"(?P<n>{_TOKEN})\s*", rest)
            nxt_tok = _parse_token(nxt.group("n")) if nxt else None
            if nxt_tok is not None and nxt_tok[0] == family and _starts_with_word(rest[nxt.end():], _MEASURE_WORDS):
                return None  # '三、四线城市', '一、二期工程', '1、2号机组': an enumeration, not a chapter prefix
            if nxt_tok is not None and nxt_tok[0] == family and rest[nxt.end():][:1] in ("、", "，", ",", "/", "／"):
                return None  # '一、二、三产业融合发展', '1、2、3步走': a list of numbers, not a chapter prefix
            if (
                nxt_tok is not None and nxt_tok[0] == family and nxt_tok[1] == value + 1
                and not _starts_with_word(rest[nxt.end():], _COUNTER_WORDS)
            ):
                # '二、三产业融合发展', '一、二等奖获奖名单', '一、二审程序对比': two consecutive numbers name both
                # items of a pair, not a chapter prefix ('二、二氧化碳排放' and '二、三大优势', a count, keep it).
                return None
        if not sep and rx in (_TP_WORD_RE, _TP_GLYPH_RE) and not (_is_cjk(rest[0]) or rest[0] in _OPENERS):
            return None  # no separator and no space: only CJK title text may follow directly ('PART 01研究背景')
        if rx is _TP_WORD_RE and sep and not sep.strip() and not _title_follows(rest, spaced=True, counters=False):
            return None  # 'PART 1 5G…', 'PART 2 3倍…'
        style = NumStyle(family, width, f"{_sep_norm(pre)}{{}}{_sep_norm(post)}", _sep_norm(sep))
        return done("chapter", value, m.end(), style)

    if allow_bare:
        m = _TP_BARE_RE.match(body)
        if m:
            v = int(m.group("n"))
            if v >= 1 and _title_follows(body[m.end():], spaced=True, counters=True):
                return done("bare", v, m.end(), NumStyle("arabic", len(m.group("n")), "{}", " "))
    return None


def _chapter_of(tp: TitlePrefix) -> int:
    return int(tp.value[0]) if tp.kind == "d.d" else int(tp.value)


def split_title_prefix(
    text: Any,
    template_text: str | None = None,
    n_chapters: int | None = None,
    *,
    allow_bare: bool = False,
) -> TitlePrefix | None:
    """Split a chapter prefix off a content title; None when there is none or a guard refuses it.

    Kinds: 'd.d' ('2.3.1 研究内容', '2.2研究内容'), 'chapter' ('一、…', '02.…', '第一章 …', 'PART 01 …', '（一）…',
    '①…'), and 'bare' ('01 项目简介', only with ``allow_bare``, i.e. when the deck numbers chapters with bare
    digits).

    Guards (challenge §2):
    - With ``template_text`` (the template slot's own text), the template slot itself must carry a prefix, or
      nothing is stripped. A bare prefix is accepted only if the template's prefix was bare (or ``allow_bare``).
    - The chapter value must be >= 1 and <= ``n_chapters`` when that is given. There is one exception: a prefix
      identical to the template's own (the filler copied the example) is stripped whatever its value.
    - A d.d or bare number must be followed by whitespace or CJK title text, and never by a quantity word or a unit:
      '1.5倍…', '3.5亿…', '0.5mm…', '3 大优势' and '5G…' are left alone. Section numbers start at 1 ('2.0时代' is
      a value).

    Without ``template_text`` this only parses, which is how template titles are read.
    """
    if text is None:
        return None
    tpl: TitlePrefix | None = None
    if template_text is not None:
        tpl = _parse_title_prefix(template_text, allow_bare)
        if tpl is None:
            return None
        allow_bare = allow_bare or tpl.kind == "bare"
    tp = _parse_title_prefix(str(text), allow_bare)
    if tp is None:
        return None
    if tpl is not None and tp.kind == tpl.kind and tp.value == tpl.value and tp.prefix.strip() == tpl.prefix.strip():
        return tp  # the filler copied the template's own prefix
    if n_chapters is not None:
        try:
            n = int(n_chapters)
        except (TypeError, ValueError):
            n = 0
        if not 1 <= _chapter_of(tp) <= n:
            return None
    return tp


_DEFAULT_CHAPTER_STYLE = NumStyle("arabic", 2, "{}", ".")
_DEFAULT_SECTION_STYLE = NumStyle("arabic", 1, "{}", " ")


def _default_style(mode: str | None) -> NumStyle:
    return NumStyle("cn", 1, "{}", "、") if str(mode or "") == "scientific" else _DEFAULT_CHAPTER_STYLE


def format_title_prefix(
    k: int | None,
    j: int | None = None,
    policy: str = "chapter",
    style: NumStyle | dict | None = None,
) -> str:
    """The prefix to put before a content title of chapter ``k`` (section ``j``) under ``policy``.

    'chapter' renders ``k`` in ``style`` (default '01.'); 'chapter_section' renders '{k}.{j}' plus the style's
    separator (default '1.2 '); 'none', or a page without a chapter, gives ''.
    """
    st = style if isinstance(style, NumStyle) or style is None else NumStyle.from_dict(style)
    try:
        k = int(k) if k is not None else None
    except (TypeError, ValueError):
        k = None
    if policy not in ("chapter", "chapter_section") or not k or k < 1:
        return ""
    if policy == "chapter_section" and j:
        sec = st if st is not None and st.family == "arabic" and st.wrap == "{}" else _DEFAULT_SECTION_STYLE
        return f"{numeral(k, 'arabic', sec.width)}.{int(j)}{sec.sep}"
    st = st or (_DEFAULT_SECTION_STYLE if policy == "chapter_section" else _DEFAULT_CHAPTER_STYLE)
    out = format_number(k, st) or str(k)
    if not st.sep and st.wrap == "{}":
        out += " "
    return out


def _same_prefix_style(a: TitlePrefix, b: TitlePrefix) -> bool:
    """Both prefixes are written the same way ('02.' and '16.'; '1.1 ' and '2.3 '): same kind, numeral family and
    width, wrap and separator. A d.d separator must match exactly, so a glued '2.14情人节' never matches '2.1 '."""
    if a.kind != b.kind:
        return False
    sa, sb = a.style, b.style
    if (sa.family, sa.width, re.sub(r"\s+", "", sa.wrap)) != (sb.family, sb.width, re.sub(r"\s+", "", sb.wrap)):
        return False
    if a.kind == "d.d":
        return len(a.value) == len(b.value) and sa.sep == sb.sep
    return sa.sep.strip() == sb.sep.strip()


def _deck_owned_prefix(tp: TitlePrefix, tpl: TitlePrefix | None, k: int | None, j: int | None) -> bool:
    """True when the filler prefix ``tp`` is the deck's chapter prefix (the engine replaces it), not the filler's
    content: the template's example copied as is; or a prefix of the template prefix's kind (``tpl``) that is written
    in exactly its style, or whose value is this page's chapter ``k`` (a d.d glued to its text, like a date, must name
    this very section ``(k, j)``; with ``j`` unknown it is never the deck's)."""
    if tpl is None:
        return False
    if tp.kind == tpl.kind and tp.value == tpl.value and tp.prefix.strip() == tpl.prefix.strip():
        return True  # the filler copied the template's own prefix
    if tp.kind != tpl.kind:
        return False  # '3.8妇女节' on a '02.' slot is a date, '2.1 研究方法' on a '一、' slot names a section
    if _same_prefix_style(tp, tpl):
        return True  # '02.' on a '01.XXXX' slot: the deck's prefix with a stale number
    if not k:
        return False
    if tp.kind == "d.d":
        if int(tp.value[0]) != int(k):
            return False
        # A d.d glued to its text ('3.15晚会', '3.8妇女节') reads as a date: only this very section (k, j) is the
        # deck's prefix; with the section unknown it is the filler's content.
        return bool(tp.style.sep) or (bool(j) and tuple(tp.value[:2]) == (int(k), int(j)))
    return int(tp.value) == int(k)


def normalize_title_prefix(
    value: Any,
    k: int | None,
    *,
    j: int | None = None,
    policy: str = "none",
    style: NumStyle | dict | None = None,
    template_text: str | None = None,
    n_chapters: int | None = None,
    allow_bare: bool = False,
) -> str:
    """A filler title rewritten to the deck policy: strip a guarded prefix, then prepend the policy's prefix.

    A prefix is stripped only when `split_title_prefix` accepts it against ``template_text`` (the template slot's own
    text; None or '' means the slot had no prefix) AND it is the deck's own chapter prefix (`_deck_owned_prefix`):
    the template's example copied as is, or a prefix of the template prefix's kind that names this page or is written
    in exactly the template prefix's style ('02.' typed on a '01.XXXX' slot). A number of another kind or another
    style with another value is the filler's content and stays: '3.8妇女节活动策划' and '2.14情人节营销复盘' on a
    '02.活动背景介绍' slot, '五、工艺参数' on chapter 3 of a '03.' deck. On a slot without a template prefix, only a
    prefix that already names this very page ('二、' on chapter 2, '2.1 ' on section 2.1) is stripped, so no double
    prefix appears. Content such as '1.5倍性能提升' is never touched: the policy prefix is put in front of it.
    """
    text = str(value if value is not None else "")
    tp = split_title_prefix(text, template_text or "", n_chapters, allow_bare=allow_bare)
    if tp is not None:
        tpl = _parse_title_prefix(template_text or "", allow_bare)
        if not _deck_owned_prefix(tp, tpl, k, j):
            tp = None
    if tp is None and k:
        cand = _parse_title_prefix(text, False)
        if cand is not None and (
            (cand.kind == "chapter" and cand.value == k) or (cand.kind == "d.d" and j and tuple(cand.value[:2]) == (k, j))
        ):
            tp = cand
    base = tp.rest.lstrip() if tp is not None else text
    if policy == "none" or not k:
        return base
    return format_title_prefix(k, j, policy, style) + base


def title_prefix_plan(
    template_titles: Iterable[Any],
    n_chapters: int,
    *,
    explicit: str | None = None,
    allow_bare: bool = False,
    default_style: NumStyle | None = None,
) -> dict[str, Any]:
    """One title-prefix policy for the deck, from the template's content-page titles.

    P = the share of non-empty template titles that carry a prefix. P >= 0.5 gives 'chapter_section' when at least
    half of those prefixes are d.d, else 'chapter'; P < 0.5 gives 'none'. An explicit policy ('chapter',
    'chapter_section' or 'none') always wins; no chapters means 'none'. ``style`` is the majority style of the
    prefixes that match the policy (``default_style`` when there are none).
    """
    titles = [str(t) for t in template_titles if t is not None and str(t).strip()]
    found = [tp for tp in (_parse_title_prefix(t, allow_bare) for t in titles) if tp is not None]
    share = round(len(found) / len(titles), 3) if titles else 0.0
    kinds = Counter(tp.kind for tp in found)
    try:
        n = int(n_chapters or 0)
    except (TypeError, ValueError):
        n = 0
    if explicit in TITLE_PREFIX_POLICIES:
        policy, source = str(explicit), "explicit"
    elif n <= 0 or not titles:
        policy, source = "none", "no_chapters" if n <= 0 else "no_titles"
    elif share >= 0.5:
        policy, source = ("chapter_section" if kinds["d.d"] * 2 >= len(found) else "chapter"), "template"
    else:
        policy, source = "none", "template"
    style: NumStyle | None = None
    if policy != "none":
        want = ("d.d",) if policy == "chapter_section" else ("chapter", "bare")
        styles = Counter(tp.style for tp in found if tp.kind in want)
        if styles:
            style = styles.most_common(1)[0][0]
        else:
            style = _DEFAULT_SECTION_STYLE if policy == "chapter_section" else (default_style or _DEFAULT_CHAPTER_STYLE)
    return {
        "policy": policy,
        "source": source,
        "share": share,
        "n_titles": len(titles),
        "n_prefixed": len(found),
        "kinds": dict(kinds),
        "style": style.as_dict() if style is not None else None,
        "example": format_title_prefix(1, 1, policy, style),
    }


def title_prefix_policy(
    template_titles: Iterable[Any],
    n_chapters: int,
    *,
    explicit: str | None = None,
    allow_bare: bool = False,
) -> str:
    """'chapter', 'chapter_section' or 'none' (see `title_prefix_plan`)."""
    return str(title_prefix_plan(template_titles, n_chapters, explicit=explicit, allow_bare=allow_bare)["policy"])


# ---- chapter of each slide ---------------------------------------------------------------------------------------

def _int(v: Any) -> int | None:
    if isinstance(v, bool):
        return None
    try:
        return int(v)
    except (TypeError, ValueError):
        return None


def _names(raw: Any) -> list[str]:
    if not isinstance(raw, list):
        return []
    return [c.strip() for c in raw if isinstance(c, str) and c.strip()]


def _scene_by_slide(contract: dict) -> dict[int, str]:
    out: dict[int, str] = {}
    for s in contract.get("slides") or []:
        n = _int(s.get("slide")) if isinstance(s, dict) else None
        if n is not None:
            out.setdefault(n, "")
    for s in contract.get("slide_scenes") or []:
        n = _int(s.get("slide")) if isinstance(s, dict) else None
        if n is not None:
            out[n] = str(s.get("target_scene") or "").strip()
    return out


def _expected_chapters(contract: dict) -> int:
    return len(_names(contract.get("chapters"))) or max(0, _int(contract.get("chapter_count")) or 0)


def _outline_chapter_no(value: Any, chapters: list[str]) -> int | None:
    """A page's 'chapter' (1-based number, digit string or chapter name) -> 1..len(chapters), else None."""
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    if isinstance(value, int):
        n = value
    elif isinstance(value, str):
        t = value.strip()
        if t.isdigit():
            n = int(t)
        elif t in chapters:
            n = chapters.index(t) + 1
        else:
            return None
    else:
        return None
    return n if 1 <= n <= len(chapters) else None


def _from_outline(contract: dict, scenes: dict[int, str]) -> tuple[dict[int, int | None], set[int], int] | None:
    ob = contract.get("outline")
    if not isinstance(ob, dict) or not isinstance(ob.get("pages"), list):
        return None
    pages = ob["pages"]
    chapters = _names(ob.get("chapters")) or _names(contract.get("chapters"))
    if not chapters:
        return None
    pm_raw = ob.get("page_map")
    if isinstance(pm_raw, dict) and pm_raw:
        pmap: dict[int, int | None] = {}
        for k, v in pm_raw.items():
            pk = _int(k)
            if pk is not None:
                pmap[pk] = _int(v)
    else:
        pmap = {i: i for i in range(1, len(pages) + 1)}
    by_slide: dict[int, int | None] = {s: None for s in scenes}
    content: set[int] = set()
    cur: int | None = None
    assigned = 0
    for i, page in enumerate(pages, start=1):
        if not isinstance(page, dict):
            continue
        scene = str(page.get("scene") or "").strip()
        ch = _outline_chapter_no(page.get("chapter"), chapters)
        if scene == "section_divider":
            if ch is None and (cur or 0) < len(chapters):
                ch = (cur or 0) + 1
            cur = ch or cur
        elif scene in STRUCTURAL_SCENES:
            ch = None
        elif ch is None:
            ch = cur
        else:
            cur = ch
        slide = pmap.get(i)
        if slide is None:
            continue
        by_slide[slide] = ch
        if scene and scene not in STRUCTURAL_SCENES:
            content.add(slide)
        else:
            content.discard(slide)
        assigned += 1 if ch else 0
    return (by_slide, content, len(chapters)) if assigned else None


def _from_dividers(
    scenes: dict[int, str], n_expected: int, warnings: list[dict[str, str]]
) -> tuple[dict[int, int | None], set[int], int] | None:
    n_div = sum(1 for sc in scenes.values() if sc == "section_divider")
    if not n_div:
        return None
    n = n_expected or n_div
    by_slide: dict[int, int | None] = {}
    content: set[int] = set()
    k = 0
    for s in sorted(scenes):
        sc = scenes[s]
        if sc == "section_divider":
            k += 1
            by_slide[s] = k if k <= n else None
        elif sc in STRUCTURAL_SCENES:
            by_slide[s] = None
        else:
            by_slide[s] = k if 0 < k <= n else None
            content.add(s)
    if n_expected and n_div < n_expected:
        warnings.append({
            "code": "dividers_missing",
            "msg": f"本稿 {n_expected} 章，只放下了 {n_div} 张章节过渡页：按过渡页位置推算的章节号可能错位"
                   f"（缺过渡页的章节，其内容页会被算进前一章）",
            "fix": "用大纲（--outline）固定每页所属章节，或换一个章节过渡页足够的模板",
        })
    elif n_expected and n_div > n_expected:
        warnings.append({
            "code": "dividers_extra",
            "msg": f"章节过渡页有 {n_div} 张，多于本稿的 {n_expected} 章：第 {n_expected + 1} 张起的过渡页及其后内容页没有章节号",
            "fix": "删掉多余的过渡页，或补全章节列表（--chapters）",
        })
    return by_slide, content, n


def _spec_overrides(spec: dict | None) -> dict[int, int]:
    out: dict[int, int] = {}
    slides = spec.get("slides") if isinstance(spec, dict) else None
    if not isinstance(slides, dict):
        return out
    for key, sl in slides.items():
        s, k = _int(key), _int(sl.get("chapter")) if isinstance(sl, dict) else None
        if s is not None and k is not None and k >= 1:
            out[s] = k
    return out


def chapter_index_by_slide(contract: dict | None, spec: dict | None = None) -> dict[str, Any] | None:
    """Chapter k of every output slide, or None when nothing says which chapter a slide is in.

    Sources, first match wins:
    1. 'outline': ``contract["outline"]`` (as embedded by the outline loop). Each page's slide comes from
       ``page_map`` (1:1 when it is missing), and its chapter from ``pages[*].chapter`` (a number or a chapter name).
       A content page without a chapter inherits the chapter of the page before it. Cover, TOC and closing pages
       get None.
    2. 'dividers': walk ``slide_scenes`` in slide order and step k at every section_divider. Pages before the first
       divider and structural pages get None. When fewer dividers were placed than the deck has chapters, a
       'dividers_missing' warning is added, because the positions can then be wrong.
    3. None: no even split. Callers keep template numbers and only audit.

    A spec slide key ``"chapter": k`` (``spec["slides"]["4"]["chapter"]``) overrides the source for that slide.

    Returns {"source", "n_chapters", "by_slide": {slide: k|None}, "section_by_slide": {slide: j|None},
    "warnings": [{"code", "msg", "fix"}], "overridden": [slides]}. j is the 1-based position of a content page
    within its chapter. Slide keys are ints.
    """
    contract = contract if isinstance(contract, dict) else {}
    scenes = _scene_by_slide(contract)
    n_expected = _expected_chapters(contract)
    warnings: list[dict[str, str]] = []
    source: str | None = None
    found = _from_outline(contract, scenes)
    if found is not None:
        source = "outline"
    else:
        found = _from_dividers(scenes, n_expected, warnings)
        if found is not None:
            source = "dividers"
    overrides = _spec_overrides(spec)
    if found is None:
        if not overrides:
            return None
        found = (
            {s: None for s in scenes},
            {s for s, sc in scenes.items() if sc not in STRUCTURAL_SCENES},
            n_expected or max(overrides.values()),
        )
        source = "spec"
    by_slide, content, n = found
    by_slide = dict(by_slide)
    for s, k in overrides.items():
        by_slide[s] = k
        if scenes.get(s, "") not in STRUCTURAL_SCENES:
            content.add(s)
    section_by_slide: dict[int, int | None] = {}
    seen: Counter[int] = Counter()
    for s in sorted(by_slide):
        k = by_slide[s]
        if s in content and k:
            seen[k] += 1
            section_by_slide[s] = seen[k]
        else:
            section_by_slide[s] = None
    return {
        "source": source,
        "n_chapters": int(n),
        "by_slide": by_slide,
        "section_by_slide": section_by_slide,
        "warnings": warnings,
        "overridden": sorted(overrides),
    }


# ---- content-page title and chapter badge ------------------------------------------------------------------------

def _box(slot: dict) -> tuple[float, float, float, float]:
    b = list(slot.get("box_pt") or []) + [0.0, 0.0, 0.0, 0.0]
    try:
        return float(b[0] or 0.0), float(b[1] or 0.0), float(b[2] or 0.0), float(b[3] or 0.0)
    except (TypeError, ValueError):
        return 0.0, 0.0, 0.0, 0.0


def _cx(slot: dict) -> float:
    x, _y, w, _h = _box(slot)
    return x + w / 2


def _cy(slot: dict) -> float:
    _x, y, _w, h = _box(slot)
    return y + h / 2


def _pt(slot: dict) -> float | None:
    try:
        v = float(slot.get("max_pt"))
    except (TypeError, ValueError):
        return None
    return v if v > 0 else None


def _slide_size(contract: dict) -> tuple[float, float]:
    sz = contract.get("slide_size_pt") or [960.0, 540.0]
    try:
        w, h = float(sz[0]), float(sz[1])
    except (TypeError, ValueError, IndexError):
        return 960.0, 540.0
    return (w if w > 0 else 960.0), (h if h > 0 else 540.0)


_NUMERIC_RE = re.compile(r"^[+\-]?\d[\d,，.]*\s*[%％‰]?$")
_NOT_TITLE_ROLES = frozenset({"footer", "nav_tab", "kpi_value", "section_num", "single_char", "toc_fixed"})


def _number_like(text: Any) -> bool:
    t = _squash(text)
    return bool(t) and (classify_number(t) is not None or bool(_NUMERIC_RE.match(t)))


def running_header_box(slides: list) -> tuple[float, float, float, float] | None:
    """The page-title box the deck repeats (one header bar on most content pages, 23-源芯科技: 350,4 261x44): a page
    that also carries a bigger art word lower down still titles itself in that bar (r9_hr S05 / S11 numbered the art
    word 「01.留存率」 and left the bar 「留存分析」 bare)."""
    from collections import Counter

    seen: Counter = Counter()
    for sl in slides:
        keys = set()
        for slot in sl.get("slots") or []:
            if str(slot.get("role_hint") or "") != "slide_title":
                continue
            bx = slot.get("box_pt") or []
            if len(bx) == 4:
                keys.add(tuple(int(round(float(v) / 4.0)) for v in bx))
        seen.update(keys)
    if not seen:
        return None
    top = max(seen.values())
    if top < 3:
        return None
    # nav tabs repeat on every page as well: of the boxes most pages share, the bar is the widest
    key = max((k for k, n in seen.items() if n >= max(3, 0.6 * top)), key=lambda k: (k[2], seen[k]))
    return tuple(float(v) * 4.0 for v in key)  # type: ignore[return-value]


def content_title_slot(slide: dict, slide_w: float = 960.0, slide_h: float = 540.0, header_box: tuple | None = None) -> dict | None:
    """The header title slot of a contract slide.

    This is the slide_title slot in the header band (centre y <= 0.22 * slide height) with the largest point size;
    ties go to the wider box (nav tabs sharing the title's size are narrower). If no slot has that role, it is the
    topmost wide text slot (centre y <= 0.15 * height, width >= 0.2 * slide width). A number label is never the
    title. When the title is a member of a merged_title character cluster, the cluster's lead slot is returned.
    """
    slots = [x for x in (slide or {}).get("slots") or [] if isinstance(x, dict) and str(x.get("text") or "").strip()]

    def ok(x: dict) -> bool:
        return classify_number(x.get("text")) is None

    cands = [x for x in slots if x.get("role_hint") == "slide_title" and ok(x) and _cy(x) <= 0.22 * slide_h]
    best: dict | None = None
    if cands:
        best = max(cands, key=lambda x: (_pt(x) or 0.0, _box(x)[2], -_box(x)[1]))
        if header_box is not None:
            bar = [x for x in cands if sum(abs(a - b) for a, b in zip(_box(x), header_box)) <= 12.0]
            if bar:
                best = bar[0]  # the deck's running header bar, not a bigger art word below it (r9_hr S05)
    else:
        fb = [
            x for x in slots
            if ok(x) and x.get("role_hint") not in _NOT_TITLE_ROLES
            and _cy(x) <= 0.15 * slide_h and _box(x)[2] >= 0.2 * slide_w
        ]
        if fb:
            best = min(fb, key=lambda x: (_box(x)[1], _box(x)[0]))
    if best is None:
        return None
    by_id = {str(x.get("slot_id")): x for x in (slide or {}).get("slots") or [] if isinstance(x, dict)}
    for cl in (slide or {}).get("char_clusters") or []:
        if not isinstance(cl, dict) or str(cl.get("cluster_kind") or "merged_title") != "merged_title":
            continue
        if str(best.get("slot_id")) in {str(m) for m in cl.get("member_slot_ids") or []}:
            lead = by_id.get(str(cl.get("lead_slot_id")))
            return lead if lead is not None else best
    return best


def _similar_size(a: dict, b: dict, tol: float = 0.3) -> bool:
    pa, pb = _pt(a), _pt(b)
    if pa and pb:
        return abs(pa - pb) <= tol * max(pa, pb)
    ha, hb = _box(a)[3], _box(b)[3]
    return ha > 0 and hb > 0 and abs(ha - hb) <= tol * max(ha, hb)


def _in_enumeration(slot: dict, slots: list[dict]) -> bool:
    """Another number of similar size in the same row or column ('01 02 03 04' steps, KPI rows)."""
    for o in slots:
        if o is slot or not _number_like(o.get("text")) or not _similar_size(slot, o):
            continue
        if abs(_cy(o) - _cy(slot)) <= 12 or abs(_cx(o) - _cx(slot)) <= 12:
            return True
    return False


def _badge_position(slot: dict, title: dict | None, slide_h: float) -> str | None:
    bx, by, bw, bh = _box(slot)
    if title is not None:
        tx, ty, tw, th = _box(title)
        gap = tx - (bx + bw)
        if abs(_cy(slot) - _cy(title)) <= 0.5 * max(bh, th) and -0.3 * bw <= gap <= 1.5 * th:
            return "beside_title"
        v_gap = ty - (by + bh)
        h_aligned = abs(bx - tx) <= max(0.5 * th, 12.0) or tx <= _cx(slot) <= tx + tw
        if h_aligned and -0.3 * bh <= v_gap <= th:
            return "above_title"
    if _cy(slot) <= 0.2 * slide_h:
        return "header_band"
    return None


def _badge_size_ok(slot: dict, title: dict | None) -> bool:
    pb, hb = _pt(slot), _box(slot)[3]
    if title is None:
        return (pb or 0.0) >= 16 or (pb is None and hb >= 24)
    pt_t, ht = _pt(title), _box(title)[3]
    return bool((pb and pt_t and pb >= 0.5 * pt_t) or (ht > 0 and hb >= 0.6 * ht))


def detect_content_badges(contract: dict | None, chapter_index: dict | None = None) -> list[dict[str, Any]]:
    """Chapter badges on content-page headers (sci_toc5's round '二' left of the page title).

    A slot on a content page (any scene other than cover/toc/section_divider/closing) is a badge when all of these
    hold:
    - its text is a bare number label (`classify_number`);
    - it is not the title, not a footer, and not part of an enumeration (no other number of similar size, ±30%,
      in its row or column; this rejects '01..04' step rows and KPI values);
    - it sits beside the title, directly above it (a 'PART 02' kicker), or in the header band (centre y <=
      0.2 * slide height);
    - it is at least half the title's point size, or at least 0.6 of its box height.

    Each hit: {"slide", "slot_id", "text", "value", "style", "reason", "title_slot_id", "chapter", "new_text"}.
    ``chapter`` and ``new_text`` (the label for that chapter, in the badge's own style) come from ``chapter_index``
    (`chapter_index_by_slide`) and are None without one.
    """
    contract = contract if isinstance(contract, dict) else {}
    sw, sh = _slide_size(contract)
    scenes = _scene_by_slide(contract)
    by_slide = (chapter_index or {}).get("by_slide") or {}
    out: list[dict[str, Any]] = []
    for sl in contract.get("slides") or []:
        s = _int(sl.get("slide")) if isinstance(sl, dict) else None
        if s is None or scenes.get(s, "") in STRUCTURAL_SCENES:
            continue
        slots = [x for x in sl.get("slots") or [] if isinstance(x, dict)]
        title = content_title_slot(sl, sw, sh)
        for x in slots:
            m = classify_number(x.get("text"))
            if m is None or x is title or x.get("role_hint") == "footer":
                continue
            if _in_enumeration(x, slots):
                continue
            reason = _badge_position(x, title, sh)
            if reason is None or not _badge_size_ok(x, title):
                continue
            k = by_slide.get(s, by_slide.get(str(s)))
            k = _int(k)
            out.append({
                "slide": s,
                "slot_id": x.get("slot_id"),
                "text": x.get("text"),
                "value": m.value,
                "style": m.style.as_dict(),
                "reason": reason,
                "title_slot_id": title.get("slot_id") if title is not None else None,
                "chapter": k,
                "new_text": format_number(k, m.style) if k else None,
            })
    return out


# ---- whole deck --------------------------------------------------------------------------------------------------

def _structural_bare_arabic(contract: dict, scenes: dict[int, str]) -> bool:
    """True when the TOC / divider numbers are mostly bare arabic ('01', '1'), so '01 项目简介' reads as a prefix."""
    styles: Counter[tuple[str, str]] = Counter()
    for sl in contract.get("slides") or []:
        s = _int(sl.get("slide")) if isinstance(sl, dict) else None
        if s is None or scenes.get(s) not in ("toc", "section_divider"):
            continue
        for x in sl.get("slots") or []:
            m = classify_number(x.get("text")) if isinstance(x, dict) else None
            if m is not None:
                styles[(m.style.family, m.style.wrap)] += 1
    if not styles:
        return False
    (family, wrap), _n = styles.most_common(1)[0]
    return family == "arabic" and wrap == "{}"


def _explicit_policy(contract: dict, spec: dict | None, title_prefix: str | None) -> str | None:
    cands: list[Any] = [title_prefix]
    for holder in (spec, contract.get("outline")):
        if isinstance(holder, dict):
            num = holder.get("numbering")
            cands.append(num.get("title_prefix") if isinstance(num, dict) else None)
            cands.append(holder.get("title_prefix"))
    for c in cands:
        if c in TITLE_PREFIX_POLICIES:
            return str(c)
    return None


def plan_deck_numbering(
    contract: dict | None,
    *,
    spec: dict | None = None,
    title_prefix: str | None = None,
) -> dict[str, Any]:
    """The numbering plan of one deck (JSON-safe; slide keys are strings).

    - chapter_by_slide / section_by_slide / source / n_chapters / warnings: from `chapter_index_by_slide`.
    - title_prefix: the deck policy from `title_prefix_plan` over the template titles of the content pages. An
      explicit value wins (``title_prefix`` argument, then ``spec["numbering"]["title_prefix"]``, then the
      outline's). Without a chapter index the policy is always 'none', because a guessed chapter must not be
      written.
    - title_style / title_example: how the prefix is written; content_titles: {slide: title slot id};
      title_prefixes: {slide: {"slot_id", "kind", "prefix", "rest"}} for template titles that carry a prefix
      (the spec builder strips it from its example and reduces the cap by its width).
    - badges: `detect_content_badges` with the chapter index applied.
    - note: one Chinese sentence for the spec / filler.
    """
    contract = contract if isinstance(contract, dict) else {}
    idx = chapter_index_by_slide(contract, spec)
    sw, sh = _slide_size(contract)
    scenes = _scene_by_slide(contract)
    n_chapters = int((idx or {}).get("n_chapters") or _expected_chapters(contract))
    allow_bare = _structural_bare_arabic(contract, scenes)
    titles: dict[int, dict] = {}
    hdr_box = running_header_box([
        sl for sl in contract.get("slides") or []
        if isinstance(sl, dict) and scenes.get(_int(sl.get("slide")) or 0, "") not in STRUCTURAL_SCENES
    ])
    for sl in contract.get("slides") or []:
        s = _int(sl.get("slide")) if isinstance(sl, dict) else None
        if s is None or scenes.get(s, "") in STRUCTURAL_SCENES:
            continue
        t = content_title_slot(sl, sw, sh, header_box=hdr_box)
        if t is not None:
            titles[s] = t
    explicit = _explicit_policy(contract, spec, title_prefix)
    if idx is None:
        tp_plan = title_prefix_plan([], 0, explicit="none")
        tp_plan["source"] = "no_chapter_index"
    else:
        tp_plan = title_prefix_plan(
            [t.get("text") for _s, t in sorted(titles.items())], n_chapters,
            explicit=explicit, allow_bare=allow_bare, default_style=_default_style(contract.get("mode")),
        )
    prefixes: dict[str, dict[str, Any]] = {}
    for s, t in sorted(titles.items()):
        tp = _parse_title_prefix(str(t.get("text") or ""), allow_bare)
        if tp is not None:
            prefixes[str(s)] = {"slot_id": t.get("slot_id"), "kind": tp.kind, "prefix": tp.prefix, "rest": tp.rest}
    policy = tp_plan["policy"]
    if idx is None:
        note = "没有大纲也没有章节过渡页，无法确定每页所属章节：引擎不改写章节编号，只在审计里提示"
    elif policy == "none":
        note = "内容页标题不加章节编号：标题里只写标题本身"
    else:
        note = f"内容页标题的章节编号由引擎统一加（形如「{tp_plan['example']}标题」），填写时只写标题本身，不要自己写编号"
    return {
        "source": (idx or {}).get("source"),
        "n_chapters": n_chapters,
        "chapter_by_slide": {str(s): k for s, k in sorted(((idx or {}).get("by_slide") or {}).items())},
        "section_by_slide": {str(s): j for s, j in sorted(((idx or {}).get("section_by_slide") or {}).items())},
        "warnings": list((idx or {}).get("warnings") or []),
        "title_prefix": policy,
        "title_prefix_source": tp_plan["source"],
        "title_prefix_share": tp_plan["share"],
        "title_style": tp_plan["style"],
        "title_example": tp_plan["example"],
        "allow_bare_prefix": allow_bare,
        "content_titles": {str(s): t.get("slot_id") for s, t in sorted(titles.items())},
        "title_prefixes": prefixes,
        "badges": detect_content_badges(contract, idx),
        "note": note,
    }

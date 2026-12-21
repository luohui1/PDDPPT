"""Designer palettes for PPTX decks.

Three pieces work together:

* ``CURATED`` - a hand-tuned library of palettes (Chinese / Japanese traditional colours, year-colour inspired sets,
  modern tech and Morandi sets). Every palette names its roles (primary / secondary / tertiary / accent) plus the
  neutral it wants for dark backgrounds (``ink``) and light backgrounds (``paper``), and carries mood tags.
* ``generate_scheme`` - rule-based schemes from one seed colour (tonal / vibrant / expressive / fidelity / monochrome),
  modelled on Material-3 dynamic colour but computed in OKLCH.
* ``apply_designer_palette`` - re-colours a template while keeping its own colour relationships: the template's hue
  clusters are found (theme colours weighted by how often they are referenced), the main cluster takes the palette's
  primary, the other clusters take secondary / tertiary / accent, a red emphasis colour is kept, every colour keeps its
  lightness (so contrast stays) and its chroma relative to its cluster, dark backgrounds fall to the palette's
  near-neutral ink and light ones to its paper. Content photos are never touched; designed renders/overlays are
  re-coloured pixel by pixel with the same mapping.

Success / danger style semantic colours are not used for decoration here; ``palette_gen`` keeps them for chart meaning.
"""
from __future__ import annotations

import bisect
import io
import math
import re
import zipfile
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from typing import Any, Iterable, Sequence

import numpy as np

from .palettes import Palette, ensure_distinct_chart_series, hex_to_oklch, oklch_to_hex, wcag_contrast

# --------------------------------------------------------------------------------------------------
# Palette definitions
# --------------------------------------------------------------------------------------------------

ROLES = ("primary", "secondary", "tertiary", "accent")


@dataclass(frozen=True)
class DesignerPalette:
    key: str
    name: str
    tags: tuple[str, ...]
    stage: str  # "dark" | "light" | "both" - where the palette reads best
    primary: str
    secondary: str
    tertiary: str
    accent: str
    ink: str  # neutral family for dark backgrounds
    paper: str  # neutral family for light backgrounds
    source: str = ""
    keep_accent: bool = False  # fidelity schemes keep the template's own accent colour

    def role_hex(self, role: str) -> str:
        return str(getattr(self, role))

    def as_dict(self) -> dict[str, Any]:
        return {
            "key": self.key,
            "name": self.name,
            "tags": list(self.tags),
            "stage": self.stage,
            **{r: f"#{self.role_hex(r)}" for r in ROLES},
            "ink": f"#{self.ink}",
            "paper": f"#{self.paper}",
            "source": self.source,
            "keep_accent": self.keep_accent,
        }


def _p(key, name, tags, stage, primary, secondary, tertiary, accent, ink, paper, source) -> DesignerPalette:
    return DesignerPalette(key, name, tuple(tags.split()), stage, primary, secondary, tertiary, accent, ink, paper, source)


_CURATED_LIST: tuple[DesignerPalette, ...] = (
    # --- Chinese traditional colours ---
    _p("qinghua", "青花瓷", "国风 典雅 学术 文化", "both", "2B4FA2", "6F93CF", "3E7C8C", "C9A25E", "0E1626", "F5F3EE", "中国传统色"),
    _p("zhusha", "朱砂鎏金", "国潮 庄重 喜庆 文化 政务", "both", "B3342B", "7C2420", "3F5F6B", "D6A54A", "1B1311", "F8F2E8", "中国传统色"),
    _p("tianqing", "天青釉", "国风 清雅 医疗 自然", "light", "4F8E8A", "8DB7AF", "5A6F96", "B5794A", "121F1E", "F2F5F1", "中国传统色"),
    _p("dailan", "黛蓝鎏金", "学术 稳重 商务 政务", "both", "2F4A6D", "6F8DAA", "4E7A74", "BE9C5C", "0F1621", "F3F4F6", "中国传统色"),
    _p("zhuqing", "竹青", "自然 国风 环保 农业", "light", "5E8048", "9DB57A", "3D6E73", "C98B3D", "141B12", "F4F5EE", "中国传统色"),
    _p("yanzhi", "胭脂", "人文 典雅 时尚", "light", "9B2F3C", "CC7A82", "3D6470", "C49A55", "1C1215", "F9F2F1", "中国传统色"),
    _p("gongqiang", "宫墙琉璃", "国潮 文化 庄重", "both", "A33A2C", "3F5D78", "6E8C6A", "DDA22A", "1A1312", "F7F0E3", "中国传统色"),
    _p("shuimo", "水墨朱印", "国风 极简 文化", "both", "3A3F45", "8A9096", "5F7A6E", "B23A2B", "101112", "F5F3EE", "中国传统色"),
    # --- Japanese traditional colours ---
    _p("aizome", "藍染", "日系 沉静 学术 科技", "both", "1F5F86", "5B93B0", "7B9A6B", "E0A15E", "0C1820", "F2F5F7", "日本传统色"),
    _p("sakuranezumi", "桜鼠", "日系 柔和 人文 莫兰迪", "light", "A8747C", "7D8C9C", "6F9183", "D3A245", "1B1617", "F8F3F2", "日本传统色"),
    _p("ginnezu", "银鼠朱", "极简 高级灰 工业 硬核", "both", "4B5867", "8E9AA6", "6E8B9E", "D2532F", "111418", "F4F5F6", "日本传统色"),
    # --- year-colour inspired ---
    _p("classic_blue", "经典蓝", "商务 稳重 科技 学术", "both", "1B4F86", "6C9BCB", "3E8E86", "F0B23A", "0B1626", "F4F6F9", "年度色灵感"),
    _p("very_peri", "长春花蓝", "创意 科技 设计", "both", "6466AD", "9C9CD6", "4FA3A0", "EFA45C", "14142A", "F5F5FA", "年度色灵感"),
    _p("viva_magenta", "非凡洋红", "大胆 时尚 创意", "both", "B72A4C", "6A2D5E", "3E7F8C", "F2B65E", "1A0F14", "FAF2F4", "年度色灵感"),
    _p("peach_fuzz", "柔桃", "温暖 柔和 生活 教育", "light", "D4805F", "8E5B53", "4C7D80", "C9A35A", "1E1513", "FBF4EF", "年度色灵感"),
    _p("mocha", "摩卡慕斯", "温暖 高级 生活 莫兰迪", "light", "9E7260", "6B4E43", "7E9C90", "C3A06A", "1A1412", "F7F2EE", "年度色灵感"),
    _p("living_coral", "珊瑚活力", "活力 创业 青春 教育", "both", "E0604F", "2F6F8D", "6A9F6E", "F1BF4C", "161618", "FBF5F2", "年度色灵感"),
    _p("ultra_violet", "紫外光", "科技 创意 未来", "dark", "66509A", "9F86CC", "3FA0A6", "EFB05A", "120F1C", "F6F4FA", "年度色灵感"),
    _p("greenery", "草木新绿", "环保 活力 自然 农业", "light", "6E9A3C", "2F6B5A", "4F86A8", "E1AF3A", "121A12", "F5F7F0", "年度色灵感"),
    # --- modern / tech ---
    _p("aurora", "极光", "科技 未来 创意 发布会", "dark", "19B3A1", "7B53E0", "3B8FE0", "F06FA8", "0B1020", "F3F6FA", "现代配色"),
    _p("deep_tech", "深海科技", "科技 商务 工业 智能", "both", "2F6FEB", "0FB5D4", "7A5AE0", "F2A23A", "08111F", "F3F6FB", "现代配色"),
    _p("graphite_lime", "石墨荧光", "极客 运动 青春 科技", "dark", "9ED13B", "25C6E0", "8A7DF0", "F2762E", "0F1112", "F3F5F2", "现代配色"),
    _p("electric_indigo", "电光靛", "科技 创业 智能 发布会", "dark", "5048E0", "14B4D2", "F2B13A", "F2466A", "0B0C1E", "F4F4FB", "现代配色"),
    _p("midnight_rose", "午夜玫瑰", "时尚 大胆 创意", "dark", "D9468A", "6E3BD0", "2FA6C9", "F7BE3A", "120D18", "FAF3F7", "现代配色"),
    _p("sunset", "落日橘紫", "活力 温暖 创意", "both", "E06A4C", "6B5679", "2F7F8F", "F2A65A", "1A1418", "FBF4F1", "现代配色"),
    _p("forest_gold", "森林鎏金", "自然 稳重 环保 能源", "both", "1F5E49", "5D8A6F", "4A7086", "D3A24A", "0E1713", "F3F5F1", "现代配色"),
    _p("steel_orange", "钢灰橙", "工业 制造 硬核 能源", "both", "3C4B5B", "7C8B9A", "3E8E9E", "F06A22", "0F1317", "F3F4F5", "现代配色"),
    _p("medical_teal", "医疗青", "医疗 健康 科技 学术", "both", "0E7A84", "5FB0B0", "4E6FA8", "EE8A6C", "0B1719", "F1F6F6", "现代配色"),
    _p("mojin", "曜石鎏金", "高端 发布会 奢华 商务", "dark", "C8A15A", "8C6B35", "7A8A99", "E6D3A3", "0E0E10", "F5F1E8", "现代配色"),
    # --- Morandi / soft ---
    _p("nordic_mist", "北欧雾蓝", "莫兰迪 高级灰 柔和 极简", "light", "5E7690", "A2B2C2", "7C9A8C", "C79E78", "151A20", "F4F5F7", "莫兰迪"),
    _p("morandi_sage", "鼠尾草绿", "莫兰迪 自然 柔和 医疗", "light", "6F8F80", "B0C0B3", "8A86A8", "C38D6B", "151A18", "F5F6F3", "莫兰迪"),
    _p("academic_burgundy", "学院酒红", "学术 典雅 高校 人文", "both", "7A2333", "3F5B75", "5E7F67", "B8924A", "160F11", "F7F3F0", "学院配色"),
)

CURATED: dict[str, DesignerPalette] = {p.key: p for p in _CURATED_LIST}

SCHEME_VARIANTS: dict[str, str] = {
    "tonal": "稳重",
    "vibrant": "鲜明",
    "expressive": "大胆",
    "fidelity": "贴近原色",
    "monochrome": "单色",
}

_TOPIC_TAGS: tuple[tuple[str, tuple[str, ...]], ...] = (
    (r"医|药|健康|临床|护理|生物|细胞|基因|肿瘤", ("医疗", "学术")),
    (r"电网|电力|能源|储能|电池|光伏|风电|核", ("能源", "工业", "科技")),
    (r"机器人|制造|工业|装备|机械|汽车|芯片|半导体", ("工业", "硬核", "科技")),
    (r"智能|AI|算法|大模型|数据|算力|无人|低空|自动驾驶", ("科技", "智能", "未来")),
    (r"国风|文化|非遗|传统|历史|博物|文旅|诗|书法", ("国风", "文化", "国潮")),
    (r"论文|研究|课题|基金|答辩|开题|学术|实验|综述", ("学术", "稳重")),
    (r"环保|绿色|碳|农业|生态|乡村|林|水", ("自然", "环保")),
    (r"金融|商业|路演|融资|市场|营销|品牌", ("商务", "稳重")),
    (r"教育|课程|教学|学生|校园|青年", ("教育", "青春")),
    (r"时尚|美妆|设计|艺术|潮", ("时尚", "创意")),
)


# --------------------------------------------------------------------------------------------------
# Small colour helpers
# --------------------------------------------------------------------------------------------------

def _norm_hex(val: str) -> str:
    h = str(val or "").strip().lstrip("#").upper()
    if not re.fullmatch(r"[0-9A-F]{6}", h):
        raise ValueError(f"不是合法的 #RRGGBB 颜色: {val!r}")
    return h


def _hue_diff(a: float, b: float) -> float:
    """Signed shortest difference a - b in degrees, in [-180, 180)."""
    return (a - b + 180.0) % 360.0 - 180.0


def _lch(hex_val: str) -> tuple[float, float, float]:
    return hex_to_oklch(hex_val)


def _hex(L: float, C: float, h: float) -> str:
    return oklch_to_hex(max(0.0, min(1.0, L)), max(0.0, C), h % 360.0)


# --------------------------------------------------------------------------------------------------
# Seed schemes
# --------------------------------------------------------------------------------------------------

def _clamp(x: float, lo: float, hi: float) -> float:
    return max(lo, min(hi, x))


def generate_scheme(seed: str, variant: str = "tonal") -> DesignerPalette:
    """Rule-based palette from one seed colour (Material-3 style variants, computed in OKLCH)."""
    if variant not in SCHEME_VARIANTS:
        raise ValueError(f"未知配色变体 {variant!r}，可选: {', '.join(SCHEME_VARIANTS)}")
    return _scheme_cached(_norm_hex(seed), variant)


@lru_cache(maxsize=128)
def _scheme_cached(seed: str, variant: str) -> DesignerPalette:
    L, C, h = _lch(seed)
    if C < 0.03:
        raise ValueError(f"种子色 #{seed} 接近灰色，无法确定色相；请换一个有彩色，或用 --color-scheme 选策展色板（如 shuimo 水墨朱印、ginnezu 银鼠朱）")
    cool = 180.0 <= h < 330.0
    green = 115.0 <= h < 180.0
    warm_accent = (0.78, 0.12, 80.0)  # antique gold
    if cool:
        accent = warm_accent
    elif green:
        accent = (0.76, 0.12, 65.0)
    else:
        accent = (0.62, 0.08, 205.0)  # teal against a warm seed
    pl = _clamp(L, 0.40, 0.66)
    if variant == "tonal":
        prim = (pl, min(C, 0.13), h)
        sec = (min(0.82, pl + 0.12), max(0.04, prim[1] * 0.42), h + 8.0)
        ter = (0.62, min(0.09, prim[1] * 0.7), h + 60.0)
        acc = accent
        ink, paper = (0.19, 0.018, h), (0.975, 0.006, h)
    elif variant == "vibrant":
        prim = (_clamp(L, 0.48, 0.68), max(C, 0.17), h)
        sec = (min(0.80, prim[0] + 0.06), 0.14, h - 35.0)
        ter = (0.66, 0.13, h + 45.0)
        acc = (0.76, 0.15, h + 180.0)
        ink, paper = (0.17, 0.035, h), (0.975, 0.01, h)
    elif variant == "expressive":
        prim = (_clamp(L, 0.45, 0.66), max(C, 0.15), h)
        sec = (0.62, 0.13, h + 120.0)
        ter = (0.70, 0.11, h - 60.0)
        acc = (0.78, 0.14, h + 200.0)
        ink, paper = (0.18, 0.03, h + 20.0), (0.975, 0.008, h)
    elif variant == "fidelity":
        prim = (L, C, h)
        sec = (min(0.84, L + 0.12), C * 0.6, h - 12.0)
        ter = (min(0.80, L + 0.05), C * 0.7, h + 30.0)
        acc = accent
        ink, paper = (0.18, 0.02, h), (0.975, 0.006, h)
    else:  # monochrome
        prim = (pl, min(C, 0.12), h)
        sec = (min(0.84, pl + 0.14), prim[1] * 0.55, h)
        ter = (max(0.30, pl - 0.10), prim[1] * 0.8, h)
        acc = (0.84, prim[1] * 0.5, h)
        ink, paper = (0.18, 0.015, h), (0.975, 0.005, h)
    cols = [_hex(*x) for x in (prim, sec, ter, acc, ink, paper)]
    if variant == "fidelity":
        cols[0] = seed
    return DesignerPalette(
        key=f"seed-{seed}-{variant}",
        name=f"种子 #{seed} {SCHEME_VARIANTS[variant]}",
        tags=("种子生成", SCHEME_VARIANTS[variant]),
        stage="both",
        primary=cols[0],
        secondary=cols[1],
        tertiary=cols[2],
        accent=cols[3],
        ink=cols[4],
        paper=cols[5],
        source="规则生成",
        keep_accent=variant == "fidelity",
    )


def resolve_designer_palette(name_or_seed: str, variant: str | None = None) -> DesignerPalette:
    """Curated key/name (``qinghua`` / ``青花瓷``), ``seed-RRGGBB-variant`` key, or a ``#RRGGBB`` seed."""
    raw = str(name_or_seed or "").strip()
    if raw in CURATED:
        return CURATED[raw]
    for p in _CURATED_LIST:
        if raw == p.name:
            return p
    m = re.fullmatch(r"seed[-_]([0-9A-Fa-f]{6})[-_]([a-z]+)", raw, re.I)
    if m:
        return generate_scheme(m.group(1), m.group(2).lower())
    low = raw.lower()
    if low in CURATED:
        return CURATED[low]
    if re.fullmatch(r"#?[0-9A-Fa-f]{6}", raw):
        return generate_scheme(raw, variant or "tonal")
    raise ValueError(f"未知配色 {raw!r}；可用 `openppt palette --list` 查看策展色板，或给 #RRGGBB 种子色")


def suggest_palettes(
    *,
    topic: str = "",
    stage: str = "dark",
    n: int = 4,
    exclude_hues: Sequence[float] = (),
    min_hue_gap: float = 40.0,
) -> list[DesignerPalette]:
    """Pick ``n`` curated palettes that suit the stage and topic and differ clearly from each other."""
    want: set[str] = set()
    for pat, tags in _TOPIC_TAGS:
        if re.search(pat, topic or "", re.I):
            want.update(tags)
    scored = []
    for idx, p in enumerate(_CURATED_LIST):
        s = 0.0
        if p.stage == stage:
            s += 2.0
        elif p.stage == "both":
            s += 1.5
        else:
            s -= 3.0
        s += 1.0 * len(want & set(p.tags))
        scored.append((s, -idx, p))
    scored.sort(key=lambda t: (t[0], t[1]), reverse=True)
    chosen: list[DesignerPalette] = []
    used = [float(h) for h in exclude_hues]
    neutral_used = False
    for _s, _i, p in scored:
        L, C, h = _lch(p.primary)
        if C >= 0.06 and any(abs(_hue_diff(h, u)) < min_hue_gap for u in used):
            continue
        if C < 0.06:
            if neutral_used:
                continue  # one grey-led palette is enough in a candidate set
            neutral_used = True
        chosen.append(p)
        if C >= 0.06:
            used.append(h)
        if len(chosen) >= n:
            break
    return chosen


# --------------------------------------------------------------------------------------------------
# Template colour analysis
# --------------------------------------------------------------------------------------------------

_SRGB_RE = re.compile(r'(<a:srgbClr\b[^>]*?\bval=")([0-9A-Fa-f]{6})(")')
_SCHEME_REF_RE = re.compile(r'<a:schemeClr\b[^>]*?\bval="(\w+)"')
_TEXT_SPAN_RE = re.compile(r"<a:(rPr|defRPr|endParaRPr)\b[^>]*?(?:/>|>.*?</a:\1>)", re.DOTALL)
_CLRCHANGE_SPAN_RE = re.compile(r"<a:clrChange\b.*?</a:clrChange>", re.DOTALL)
_CLR_SCHEME_RE = re.compile(r"<a:clrScheme\b[^>]*>(.*?)</a:clrScheme>", re.DOTALL)
_SCHEME_SLOT_RE = re.compile(
    r"<a:(dk1|lt1|dk2|lt2|accent[1-6]|hlink|folHlink)>\s*<a:(srgbClr|sysClr)\b([^>]*)>", re.DOTALL
)
_SCHEME_ALIAS = {"tx1": "dk1", "bg1": "lt1", "tx2": "dk2", "bg2": "lt2"}
_XML_PREFIXES = ("ppt/slides/", "ppt/slideLayouts/", "ppt/slideMasters/", "ppt/charts/", "ppt/theme/", "ppt/tableStyles.xml")
_TEXT_WEIGHT = 0.35
_CHROMA_MIN = 0.035


def _spans(regex: re.Pattern[str], txt: str) -> tuple[list[int], list[int]]:
    starts, ends = [], []
    for m in regex.finditer(txt):
        starts.append(m.start())
        ends.append(m.end())
    return starts, ends


def _inside(pos: int, spans: tuple[list[int], list[int]]) -> bool:
    starts, ends = spans
    i = bisect.bisect_right(starts, pos) - 1
    return i >= 0 and pos < ends[i]


def read_theme_scheme(theme_xml: str) -> dict[str, str]:
    m = _CLR_SCHEME_RE.search(theme_xml)
    if not m:
        return {}
    out: dict[str, str] = {}
    for slot, kind, attrs in _SCHEME_SLOT_RE.findall(m.group(1)):
        key = "lastClr" if kind == "sysClr" else "val"
        mv = re.search(rf'\b{key}="([0-9A-Fa-f]{{6}})"', attrs)
        if mv:
            out[slot] = mv.group(1).upper()
    return out


def _decode(data: bytes) -> str:
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        return data.decode("utf-8", errors="replace")


def _rel_targets(files: dict[str, bytes], part: str) -> list[tuple[str, str]]:
    """(relationship type suffix, resolved target part) for every internal relationship of ``part``."""
    import posixpath

    base, _, leaf = part.rpartition("/")
    rels = files.get(f"{base}/_rels/{leaf}.rels" if base else f"_rels/{leaf}.rels")
    if not rels:
        return []
    out: list[tuple[str, str]] = []
    for rel in re.findall(r"<Relationship\b[^>]*>", _decode(rels)):
        if re.search(r'TargetMode="External"', rel):
            continue
        mt = re.search(r'\bType="([^"]*)"', rel)
        mg = re.search(r'\bTarget="([^"]*)"', rel)
        if not mt or not mg:
            continue
        tgt = mg.group(1)
        full = tgt.lstrip("/") if tgt.startswith("/") else posixpath.normpath(posixpath.join(base, tgt))
        out.append((mt.group(1).rsplit("/", 1)[-1], full))
    return out


def resolve_active_themes(files: dict[str, bytes]) -> dict[str, Any]:
    """Which ``theme*.xml`` parts the slides really use (slide -> slideLayout -> slideMaster -> theme).

    Multi-master templates carry several themes, and only the ones a slide binds to matter; ``theme1.xml`` is often an
    orphan. Returns ``part_theme`` (slide / layout / master part -> theme part), ``slide_counts`` (theme part -> number
    of slides bound to it) and ``active`` (theme parts, most used first).
    """
    master_theme: dict[str, str] = {}
    layout_master: dict[str, str] = {}
    part_theme: dict[str, str] = {}
    counts: dict[str, int] = {}

    def _theme_of_master(master: str) -> str | None:
        if master not in master_theme:
            tgt = next((t for typ, t in _rel_targets(files, master) if typ == "theme" and t in files), None)
            if tgt:
                master_theme[master] = tgt
        return master_theme.get(master)

    for name in sorted(files):
        if not re.fullmatch(r"ppt/slides/slide\d+\.xml", name):
            continue
        layout = next((t for typ, t in _rel_targets(files, name) if typ == "slideLayout"), None)
        if layout is None:
            continue
        master = layout_master.get(layout)
        if master is None:
            master = next((t for typ, t in _rel_targets(files, layout) if typ == "slideMaster"), None)
            if master is not None:
                layout_master[layout] = master
        theme = _theme_of_master(master) if master else None
        if not theme:
            continue
        part_theme[name] = theme
        part_theme.setdefault(layout, theme)
        if master:
            part_theme.setdefault(master, theme)
        counts[theme] = counts.get(theme, 0) + 1
    active = sorted(counts, key=lambda t: (-counts[t], t))
    return {"part_theme": part_theme, "slide_counts": counts, "active": active}


def analyze_template_colors(
    xml_parts: dict[str, str],
    *,
    part_theme: dict[str, str] | None = None,
    active_themes: Sequence[str] | None = None,
) -> dict[str, Any]:
    """Weighted hue clusters of a template plus the role each cluster plays.

    ``xml_parts``: part name -> XML text (slides, layouts, masters, charts, theme). Hard-coded colours count once
    (text-run colours count ``_TEXT_WEIGHT``); theme slots count once per ``schemeClr`` reference to them.
    """
    theme_parts = [n for n in xml_parts if n.startswith("ppt/theme/") and n.endswith(".xml")]
    act = [t for t in (active_themes or []) if t in xml_parts]
    if not act and theme_parts:
        act = [theme_parts[0]]  # legacy / unresolved: the first theme in the package
    schemes = {t: read_theme_scheme(xml_parts[t]) for t in act}
    default_theme = act[0] if act else None
    theme = schemes.get(default_theme, {}) if default_theme else {}
    samples: list[tuple[float, float, float, float]] = []  # L, C, h, weight
    ref_counts: dict[str, float] = {}  # all active themes (reported)
    ref_by_theme: dict[str, dict[str, float]] = {t: {} for t in act}
    for name, txt in xml_parts.items():
        if name.startswith("ppt/theme/"):
            continue
        text_spans = _spans(_TEXT_SPAN_RE, txt)
        key_spans = _spans(_CLRCHANGE_SPAN_RE, txt)
        for m in _SRGB_RE.finditer(txt):
            if _inside(m.start(), key_spans):
                continue
            w = _TEXT_WEIGHT if _inside(m.start(), text_spans) else 1.0
            L, C, h = _lch(m.group(2))
            samples.append((L, C, h, w))
        for m in _SCHEME_REF_RE.finditer(txt):
            slot = _SCHEME_ALIAS.get(m.group(1), m.group(1))
            w = _TEXT_WEIGHT if _inside(m.start(), text_spans) else 1.0
            owner = (part_theme or {}).get(name) or default_theme
            if owner in ref_by_theme:
                ref_by_theme[owner][slot] = ref_by_theme[owner].get(slot, 0.0) + w
                ref_counts[slot] = ref_counts.get(slot, 0.0) + w
    for t_name in act:
        for slot, hx in schemes[t_name].items():
            cnt = ref_by_theme[t_name].get(slot, 0.0)
            if cnt > 0:
                L, C, h = _lch(hx)
                samples.append((L, C, h, cnt))

    chroma = [s for s in samples if s[1] >= _CHROMA_MIN and 0.16 <= s[0] <= 0.96]
    total = sum(s[3] for s in chroma) or 1.0
    clusters: list[dict[str, Any]] = []
    remaining = list(chroma)
    while remaining and len(clusters) < 5:
        bins = [0.0] * 36
        for L, C, h, w in remaining:
            bins[int(h // 10) % 36] += w
        smooth = [bins[i - 1] * 0.5 + bins[i] + bins[(i + 1) % 36] * 0.5 for i in range(36)]
        b = max(range(36), key=lambda i: smooth[i])
        center = b * 10.0 + 5.0
        members = []
        for _ in range(3):
            members = [s for s in remaining if abs(_hue_diff(s[2], center)) <= 28.0]
            if not members:
                break
            sx = sum(s[3] * math.cos(math.radians(s[2])) for s in members)
            sy = sum(s[3] * math.sin(math.radians(s[2])) for s in members)
            center = (math.degrees(math.atan2(sy, sx)) + 360.0) % 360.0
        wsum = sum(s[3] for s in members)
        if not members or wsum / total < 0.03:
            break
        ls = sorted(members, key=lambda s: s[0])
        cs = sorted(members, key=lambda s: s[1])

        def _wmedian(rows: list[tuple[float, float, float, float]], idx: int) -> float:
            acc = 0.0
            for r in rows:
                acc += r[3]
                if acc >= wsum / 2.0:
                    return r[idx]
            return rows[-1][idx]

        clusters.append({
            "h": round(center, 2),
            "l": round(_wmedian(ls, 0), 4),
            "c": round(max(0.04, _wmedian(cs, 1)), 4),
            "share": round(wsum / total, 4),
        })
        ids = {id(s) for s in members}
        remaining = [s for s in remaining if id(s) not in ids]

    # Roles: the cluster holding a heavily referenced chromatic accent1 is the brand; otherwise the heaviest one.
    prim_idx = 0
    acc1 = theme.get("accent1")
    if acc1 and clusters:
        L1, C1, h1 = _lch(acc1)
        acc1_w = ref_by_theme.get(default_theme or "", {}).get("accent1", 0.0)
        if C1 >= _CHROMA_MIN and acc1_w / total >= 0.12:
            prim_idx = min(range(len(clusters)), key=lambda i: abs(_hue_diff(h1, clusters[i]["h"])))
    next_roles = ["secondary", "tertiary"]
    for i, cl in enumerate(clusters):
        h = cl["h"]
        if i == prim_idx:
            cl["role"] = "primary"
        elif (h >= 345.0 or h < 38.0) and cl["c"] >= 0.12:
            cl["role"] = "keep"  # red emphasis stays red
        elif 38.0 <= h < 115.0:
            cl["role"] = "accent"
        elif next_roles:
            cl["role"] = next_roles.pop(0)
        else:
            cl["role"] = "rotate"
    if clusters and prim_idx != 0:
        clusters.insert(0, clusters.pop(prim_idx))
    return {"clusters": clusters, "theme": {k: f"#{v}" for k, v in theme.items()}, "active_themes": act, "theme_refs": {k: round(v, 1) for k, v in ref_counts.items()}}


# --------------------------------------------------------------------------------------------------
# Mapping (shared by vector colours and pixels)
# --------------------------------------------------------------------------------------------------

_M1 = np.array([[0.4122214708, 0.5363325363, 0.0514459929],
                [0.2119034982, 0.6806995451, 0.1073969566],
                [0.0883024619, 0.2817188376, 0.6299787005]])
_M2 = np.array([[0.2104542553, 0.7936177850, -0.0040720468],
                [1.9779984951, -2.4285922050, 0.4505937099],
                [0.0259040371, 0.7827717662, -0.8086757660]])
_M2_INV = np.linalg.inv(_M2)
_M1_INV = np.linalg.inv(_M1)


def _srgb_to_oklab(rgb: np.ndarray) -> np.ndarray:
    """rgb in [0,1], shape (..., 3) -> OKLab (..., 3); keeps the input float dtype."""
    lin = np.where(rgb <= 0.04045, rgb / 12.92, ((rgb + 0.055) / 1.055) ** 2.4)
    lms = np.cbrt(lin @ _M1.T.astype(rgb.dtype))
    return lms @ _M2.T.astype(rgb.dtype)


def _oklab_to_linear(lab: np.ndarray) -> np.ndarray:
    lms = (lab @ _M2_INV.T.astype(lab.dtype)) ** 3
    return lms @ _M1_INV.T.astype(lab.dtype)


def _linear_to_srgb(lin: np.ndarray) -> np.ndarray:
    lin = np.clip(lin, 0.0, 1.0)
    return np.where(lin <= 0.0031308, lin * 12.92, 1.055 * np.power(lin, 1.0 / 2.4) - 0.055)


def _gamut_fit(lab: np.ndarray) -> np.ndarray:
    """Pull out-of-gamut colours toward the L axis (keep L and hue) until they fit sRGB."""
    lin = _oklab_to_linear(lab)
    bad = np.any((lin < -1e-4) | (lin > 1.0001), axis=-1)
    if not np.any(bad):
        return lab
    sub = lab[bad]
    lo = np.zeros(sub.shape[0])
    hi = np.ones(sub.shape[0])
    for _ in range(12):
        mid = (lo + hi) / 2.0
        trial = sub.copy()
        trial[:, 1:] *= mid[:, None]
        tl = _oklab_to_linear(trial)
        ok = np.all((tl >= -1e-4) & (tl <= 1.0001), axis=-1)
        lo = np.where(ok, mid, lo)
        hi = np.where(ok, hi, mid)
    sub = sub.copy()
    sub[:, 1:] *= lo[:, None]
    out = lab.copy()
    out[bad] = sub
    return out


def _smoothstep(e0: float, e1: float, x: np.ndarray) -> np.ndarray:
    t = np.clip((x - e0) / (e1 - e0), 0.0, 1.0)
    return t * t * (3.0 - 2.0 * t)


def _detail_share(arr: np.ndarray, alpha: np.ndarray | None) -> float:
    """Share of (opaque) pixels on a sharp luminance step, measured on a <=256 px thumbnail."""
    from PIL import Image

    im = Image.fromarray(np.ascontiguousarray(arr, dtype=np.uint8)).convert("L")
    im.thumbnail((256, 256))
    g = np.asarray(im, dtype=np.float64) / 255.0
    dx = np.abs(np.diff(g, axis=1))
    if alpha is not None:
        am = Image.fromarray(np.ascontiguousarray(alpha, dtype=np.uint8))
        am.thumbnail((256, 256))
        mask = (np.asarray(am) > 128)[:, 1:]
        if mask.shape != dx.shape or not mask.any():
            mask = np.ones_like(dx, dtype=bool)
    else:
        mask = np.ones_like(dx, dtype=bool)
    return float((dx[mask] > 0.08).mean())


class PaletteMapper:
    """Maps template colours onto a designer palette while keeping the template's colour relationships."""

    def __init__(self, analysis: dict[str, Any], palette: DesignerPalette):
        self.palette = palette
        clusters = list(analysis.get("clusters") or [])
        self.clusters = clusters
        roles = {r: _lch(palette.role_hex(r)) for r in ROLES}
        prim = next((c for c in clusters if c.get("role") == "primary"), None)
        p_ratio = 1.0
        if prim is not None:
            p_ratio = _clamp(roles["primary"][1] / max(prim["c"], 0.04), 0.5, 1.5)
        centers, ref_l, ref_c, tl, tc, th, active = [], [], [], [], [], [], []
        for cl in clusters:
            role = cl.get("role", "rotate")
            if role == "accent" and palette.keep_accent:
                role = "keep"
            centers.append(cl["h"])
            ref_l.append(cl["l"])
            ref_c.append(cl["c"])
            if role in roles:
                L, C, h = roles[role]
            elif role == "rotate" and prim is not None:
                L, C, h = cl["l"], cl["c"] * p_ratio, roles["primary"][2] + _hue_diff(cl["h"], prim["h"])
            else:
                L, C, h = cl["l"], cl["c"], cl["h"]
            tl.append(L)
            tc.append(C)
            th.append(h)
            active.append(0.0 if role == "keep" else 1.0)
        self.centers = np.array(centers, dtype=float)
        self.ref_l = np.array(ref_l, dtype=float)
        self.ref_c = np.array(ref_c, dtype=float)
        self.tgt_l = np.array(tl, dtype=float)
        self.tgt_c = np.array(tc, dtype=float)
        self.tgt_h = np.array(th, dtype=float)
        self.active = np.array(active, dtype=float)
        self.ink = _lch(palette.ink)
        self.paper = _lch(palette.paper)
        self.cache: dict[str, str] = {}

    # -- core -----------------------------------------------------------------------------------
    def map_lab(self, lab: np.ndarray, *, window: tuple[float, float] = (40.0, 62.0)) -> np.ndarray:
        if self.centers.size == 0 or lab.size == 0:
            return lab
        L = lab[:, 0]
        a = lab[:, 1]
        b = lab[:, 2]
        C = np.hypot(a, b)
        H = np.degrees(np.arctan2(b, a)) % 360.0
        d = (H[:, None] - self.centers[None, :] + 180.0) % 360.0 - 180.0
        k = np.argmin(np.abs(d), axis=1)
        dk = d[np.arange(d.shape[0]), k]
        w = (1.0 - _smoothstep(window[0], window[1], np.abs(dk))) * _smoothstep(0.02, 0.05, C) * self.active[k]
        if not np.any(w > 0):
            return lab
        new_h = self.tgt_h[k] + np.clip(dk, -40.0, 40.0) * 0.8
        ratio = np.clip(C / self.ref_c[k], 0.2, 1.8)
        new_c = np.minimum(self.tgt_c[k] * ratio, self.tgt_c[k] * 1.35 + 0.01)
        # Backgrounds up to L~0.44 belong to the stage and take the palette's near-neutral ink (a black-gold palette
        # must not turn a navy stage brown), fully so below L~0.26; light tints above L~0.90 take its paper.
        w_ink = 1.0 - _smoothstep(0.26, 0.44, L)
        w_paper = _smoothstep(0.90, 0.95, L)
        mid = _smoothstep(0.20, 0.35, L) * (1.0 - _smoothstep(0.85, 0.95, L)) * (1.0 - w_ink)
        new_l = L + np.clip(0.35 * (self.tgt_l[k] - self.ref_l[k]), -0.08, 0.08) * mid
        # Gold / yellow / olive hues turn muddy below mid lightness: dark shades of them go toward charcoal.
        yellow = (1.0 - _smoothstep(18.0, 32.0, np.abs((new_h - 85.0 + 180.0) % 360.0 - 180.0)))
        new_c = new_c * (1.0 - yellow * (1.0 - (0.3 + 0.7 * _smoothstep(0.38, 0.62, new_l))))
        rad = np.radians(new_h)
        na = new_c * np.cos(rad)
        nb = new_c * np.sin(rad)
        # Blend toward the surface colour in a/b (Cartesian) space: going from gold toward a cool ink this way
        # desaturates instead of sweeping the hue through red.
        for (sL, sC, sH), wsurf, cap_mul in ((self.ink, w_ink, 1.6), (self.paper, w_paper, 2.0)):
            if not np.any(wsurf > 0):
                continue
            s_c = np.minimum(new_c, sC * cap_mul + 0.004)
            s_rad = math.radians(sH)
            na = na * (1.0 - wsurf) + s_c * math.cos(s_rad) * wsurf
            nb = nb * (1.0 - wsurf) + s_c * math.sin(s_rad) * wsurf
        out = lab.copy()
        out[:, 0] = L + (new_l - L) * w
        out[:, 1] = a + (na - a) * w
        out[:, 2] = b + (nb - b) * w
        return _gamut_fit(out)

    def role_fallback(self, slot: str, hex_val: str) -> str | None:
        """Colour for a non-neutral theme slot that no hue cluster claims (e.g. an orange accent2 in a blue deck).

        The slot takes the palette role it stands for (accent2 -> secondary, ...) keeping its own lightness; ``None``
        when the slot is neutral, sits inside a cluster's hue window (the cluster mapping, including "keep", decides),
        or is a fidelity accent the scheme wants kept. A "keep" cluster only shields a narrow (15 deg) hue band.
        """
        role = _SLOT_ROLE.get(slot)
        if role is None:
            return None
        L, C, h = _lch(hex_val)
        if C < _CHROMA_MIN or not 0.16 <= L <= 0.96:
            return None
        for cl in self.clusters:
            # A "keep" cluster (true red emphasis) shields only its own narrow band; orange next to it is a
            # separate accent slot (e.g. a table header) that must follow the palette.
            reach = 15.0 if (cl.get("role") == "keep") else 62.0
            if abs(_hue_diff(h, cl["h"])) <= reach:
                return None
        if role == "accent" and self.palette.keep_accent:
            return None
        _tL, tC, tH = _lch(self.palette.role_hex(role))
        new = _hex(L, min(C, tC * 1.2 + 0.01), tH)
        return None if new.upper() == hex_val.upper() else new.upper()

    # -- hex colours ------------------------------------------------------------------------------
    def map_hex(self, hex_val: str) -> str:
        key = hex_val.upper()
        hit = self.cache.get(key)
        if hit is not None:
            return hit
        rgb = np.array([[int(key[i:i + 2], 16) / 255.0 for i in (0, 2, 4)]])
        lab = _srgb_to_oklab(rgb)
        out_lab = self.map_lab(lab)
        if np.allclose(out_lab, lab):
            self.cache[key] = key
            return key
        srgb = _linear_to_srgb(_oklab_to_linear(out_lab))[0]
        new = "".join(f"{int(round(float(v) * 255)):02X}" for v in np.clip(srgb, 0.0, 1.0))
        self.cache[key] = new
        return new

    # -- images ----------------------------------------------------------------------------------
    def map_rgb_array(self, arr: np.ndarray) -> np.ndarray:
        """uint8 (H, W, 3) -> uint8 (H, W, 3), processed in row chunks to bound memory."""
        h, w, _ = arr.shape
        out = np.empty_like(arr)
        rows = max(1, 1_500_000 // max(1, w))
        for y0 in range(0, h, rows):
            chunk = arr[y0:y0 + rows].reshape(-1, 3).astype(np.float32) / np.float32(255.0)
            lab = _srgb_to_oklab(chunk)
            new_lab = self.map_lab(lab, window=(30.0, 45.0))
            srgb = _linear_to_srgb(_oklab_to_linear(new_lab))
            out[y0:y0 + rows] = np.clip(np.round(srgb * 255.0), 0, 255).astype(np.uint8).reshape(-1, w, 3)
        return out

    def image_is_brand_render(self, arr: np.ndarray, alpha: np.ndarray | None = None) -> bool:
        """True for designed renders / glows / overlays dominated by the template's own hues (not photos).

        Photos (including AI illustrations with a cool grade) carry fine detail: more than 3% of pixels sit on a sharp
        luminance step. Glows, gradients and stage renders are smooth; tiny icons are allowed regardless.
        """
        if self.centers.size == 0:
            return False
        if max(arr.shape[0], arr.shape[1]) > 128 and _detail_share(arr, alpha) >= 0.03:
            return False
        small = arr.reshape(-1, 3)
        if small.shape[0] > 40000:
            idx = np.linspace(0, small.shape[0] - 1, 40000).astype(int)
            small = small[idx]
        lab = _srgb_to_oklab(small.astype(np.float64) / 255.0)
        L, a, b = lab[:, 0], lab[:, 1], lab[:, 2]
        C = np.hypot(a, b)
        H = np.degrees(np.arctan2(b, a)) % 360.0
        chroma = C > 0.04
        if chroma.mean() < 0.02:
            return False
        act = self.active > 0
        if not np.any(act):
            return False
        d = np.abs((H[chroma][:, None] - self.centers[act][None, :] + 180.0) % 360.0 - 180.0)
        cover = float((d.min(axis=1) <= 35.0).mean())
        skin = float(((H > 35.0) & (H < 75.0) & (C > 0.03) & (C < 0.12) & (L > 0.55) & (L < 0.88)).mean())
        return cover >= 0.75 and skin < 0.05


# --------------------------------------------------------------------------------------------------
# Applying to a PPTX
# --------------------------------------------------------------------------------------------------

# Theme slot -> palette role used when no hue cluster covers the slot's colour.
_SLOT_ROLE = {
    "accent1": "primary", "accent2": "secondary", "accent3": "tertiary", "accent4": "accent",
    "accent5": "primary", "accent6": "secondary", "dk2": "primary",
}


def _write_theme(
    theme_xml: str, mapper: PaletteMapper, name: str, *, active: bool = False
) -> tuple[str, dict[str, str]]:
    m = _CLR_SCHEME_RE.search(theme_xml)
    if not m:
        return theme_xml, {}
    body = m.group(1)
    changed: dict[str, str] = {}

    def _sub(mm: re.Match[str]) -> str:
        slot, kind, attrs = mm.group(1), mm.group(2), mm.group(3)
        if kind != "srgbClr":
            return mm.group(0)
        mv = re.search(r'\bval="([0-9A-Fa-f]{6})"', attrs)
        if not mv:
            return mm.group(0)
        new = mapper.map_hex(mv.group(1))
        if new == mv.group(1).upper() and active:
            new = mapper.role_fallback(slot, mv.group(1)) or new
        if new == mv.group(1).upper():
            return mm.group(0)
        changed[slot] = f"#{new}"
        return mm.group(0).replace(mv.group(0), f'val="{new}"')

    new_body = _SCHEME_SLOT_RE.sub(_sub, body)
    if not changed:
        return theme_xml, {}
    head = re.sub(r'name="[^"]*"', f'name="{name}"', theme_xml[m.start():m.start(1)], count=1)
    return theme_xml[: m.start()] + head + new_body + theme_xml[m.end(1):], changed


_CHART_PART_RE = re.compile(r"^ppt/charts/(?:[\w-]*_)?chart\d+\.xml$")  # chart12.xml, anc_4_chart4.xml
_CHART_GROUP_DEG = 22.0
_CHART_CLUSTER_DEG = 30.0


def _chart_colour_map(txt: str, mapper: PaletteMapper, skip_spans: tuple[list[int], list[int]]) -> dict[str, str]:
    """Series colours of one chart -> palette roles.

    Chart colours are categories, not template structure: a series in the template's main hues follows the deck
    mapping, and the other series (often a stray yellow / pink / green that forms no colour group in the template,
    so the deck mapping leaves it alone) take the palette roles not used yet, in series order, keeping each colour's
    lightness so contrast with the plot background holds. Light / dark stops of one series stay one role.
    """
    pal = mapper.palette
    order: list[str] = []
    for m in _SRGB_RE.finditer(txt):
        hx = m.group(2).upper()
        if not _inside(m.start(), skip_spans) and hx not in order:
            order.append(hx)
    groups: list[dict[str, Any]] = []
    for hx in order:
        L, C, h = _lch(hx)
        if C < 0.04:
            continue
        g = next((g for g in groups if abs(_hue_diff(h, g["h"])) < _CHART_GROUP_DEG), None)
        if g is None:
            g = {"h": h, "members": []}
            groups.append(g)
        g["members"].append((hx, L, C))
    used: set[str] = set()
    free: list[dict[str, Any]] = []
    for g in groups:
        near = [
            cl for cl in mapper.clusters
            if abs(_hue_diff(g["h"], cl["h"])) < _CHART_CLUSTER_DEG and cl.get("role") in ROLES + ("rotate", "keep")
        ]
        if near:
            used.update(str(cl.get("role")) for cl in near)
        else:
            free.append(g)
    out: dict[str, str] = {}
    spare = [r for r in ("accent", "tertiary", "secondary", "primary") if r not in used]
    for g, role in zip(free, spare):
        Lr, Cr, hr = _lch(pal.role_hex(role))
        lg = sum(m[1] for m in g["members"]) / len(g["members"])
        cg = max(m[2] for m in g["members"])
        for hx, L, C in g["members"]:
            new_l = min(0.97, max(0.08, L + max(-0.12, min(0.12, 0.5 * (Lr - lg)))))
            out[hx] = _hex(new_l, Cr * max(0.5, min(1.2, C / max(cg, 1e-6))), hr)
    return out


def _media_roles(src: Path) -> dict[str, set[str]]:
    """media part -> roles it plays on slides (from the slot contract's picture classifier)."""
    roles: dict[str, set[str]] = {}
    try:
        from .rewriter.slot_contract import extract_slot_contract

        contract = extract_slot_contract(src)
    except Exception:  # noqa: BLE001 - analysis is best-effort; unknown pictures fall back to the render test
        return roles
    for sl in contract.get("slides") or []:
        for pic in sl.get("replaceable_pics") or []:
            part = pic.get("media_part")
            if part:
                roles.setdefault(str(part), set()).update({str(pic.get("role") or ""), str(pic.get("sub_role") or "")})
    return roles


def _slide_scope(files: dict[str, bytes], only_slides: set[int]) -> tuple[set[str], set[str]]:
    pres = _decode(files.get("ppt/presentation.xml", b""))
    rels = _decode(files.get("ppt/_rels/presentation.xml.rels", b""))
    rid_target: dict[str, str] = {}
    for rel in re.findall(r"<Relationship\b[^>]*>", rels):
        mi = re.search(r'\bId="([^"]+)"', rel)
        mt = re.search(r'\bTarget="([^"]+)"', rel)
        if mi and mt:
            rid_target[mi.group(1)] = mt.group(1)
    order = [rid_target.get(rid, "") for rid in re.findall(r'<p:sldId\b[^>]*?r:id="([^"]+)"', pres)]
    slide_parts = {
        "ppt/" + order[n - 1].lstrip("/").removeprefix("ppt/") for n in only_slides if 1 <= n <= len(order) and order[n - 1]
    }
    used_by: dict[str, set[str]] = {}
    for name, data in files.items():
        m = re.match(r"^ppt/slides/_rels/(slide\d+\.xml)\.rels$", name)
        if not m:
            continue
        owner = "ppt/slides/" + m.group(1)
        for tgt in re.findall(r'Target="\.\./([^"]+)"', _decode(data)):
            used_by.setdefault("ppt/" + tgt, set()).add(owner)
    exclusive = {p for p, owners in used_by.items() if owners and owners <= slide_parts}
    return slide_parts, exclusive


_PIC_RE = re.compile(r"<p:pic\b.*?</p:pic>", re.DOTALL)
_EMBED_RE = re.compile(r'r:embed="([^"]+)"')
_OFF_RE = re.compile(r'<a:off\b[^>]*\bx="(-?\d+)"[^>]*\by="(-?\d+)"')
_EXT_RE = re.compile(r'<a:ext\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"')
_LOGO_MAX_AREA = 0.08      # a logo / crest covers well under a tenth of the slide
_LOGO_MASTER_MAX_AREA = 0.25
_CORNER_X, _CORNER_Y = 0.22, 0.20


def _protected_logo_media(files: dict[str, bytes]) -> set[str]:
    """Media that look like logos or crests: small pictures in a slide corner, or small pictures on a layout/master.

    The slot contract only classifies pictures placed on slides; master/layout logos and corner crests would otherwise
    go through the brand-render test, which a flat logo in the template's own hue passes.
    """
    pres = _decode(files.get("ppt/presentation.xml", b""))
    msz = re.search(r'<p:sldSz\b[^>]*\bcx="(\d+)"[^>]*\bcy="(\d+)"', pres)
    sw, sh = (int(msz.group(1)), int(msz.group(2))) if msz else (12192000, 6858000)
    placements: dict[str, list[tuple[bool, float, float, float]]] = {}
    for name, data in files.items():
        m = re.match(r"^ppt/(slides|slideLayouts|slideMasters)/(\w+\.xml)$", name)
        if not m:
            continue
        rels = _decode(files.get(f"ppt/{m.group(1)}/_rels/{m.group(2)}.rels", b""))
        rid_media: dict[str, str] = {}
        for rel in re.findall(r"<Relationship\b[^>]*>", rels):
            mi = re.search(r'\bId="([^"]+)"', rel)
            mt = re.search(r'\bTarget="\.\./(media/[^"]+)"', rel)
            if mi and mt:
                rid_media[mi.group(1)] = "ppt/" + mt.group(1)
        on_master = m.group(1) != "slides"
        for pic in _PIC_RE.findall(_decode(data)):
            me, mo, mx = _EMBED_RE.search(pic), _OFF_RE.search(pic), _EXT_RE.search(pic)
            media = rid_media.get(me.group(1)) if me else None
            if not media or not mx:
                continue
            x, y = (int(mo.group(1)), int(mo.group(2))) if mo else (0, 0)
            cx, cy = int(mx.group(1)), int(mx.group(2))
            area = (cx * cy) / float(sw * sh)
            fx, fy = (x + cx / 2.0) / sw, (y + cy / 2.0) / sh
            placements.setdefault(media, []).append((on_master, area, fx, fy))
    protected: set[str] = set()
    for media, pls in placements.items():
        def _logo_like(pl: tuple[bool, float, float, float]) -> bool:
            on_master, area, fx, fy = pl
            if on_master:
                return area <= _LOGO_MASTER_MAX_AREA
            corner = (fx <= _CORNER_X or fx >= 1 - _CORNER_X) and (fy <= _CORNER_Y or fy >= 1 - _CORNER_Y)
            return area <= _LOGO_MAX_AREA and corner
        if all(_logo_like(pl) for pl in pls):
            protected.add(media)
    return protected


# Only colour values: fill/stroke/stop-color attributes and CSS properties. Bare "#hex" may be an id reference.
_SVG_COLOR_RE = re.compile(
    r"((?:fill|stroke|stop-color|flood-color|lighting-color|color)\s*(?:=\s*[\"']|:\s*))#([0-9A-Fa-f]{6}|[0-9A-Fa-f]{3})\b"
)


def _svg_sub(m: re.Match[str], mapper: PaletteMapper) -> str:
    raw = m.group(2)
    full = "".join(c * 2 for c in raw) if len(raw) == 3 else raw
    new = mapper.map_hex(full)
    return m.group(0) if new == full.upper() else m.group(1) + "#" + new


def _recolor_media(name: str, data: bytes, mapper: PaletteMapper, *, force: bool) -> bytes | None:
    try:
        return _recolor_media_unsafe(name, data, mapper, force=force)
    except Exception:  # noqa: BLE001 - a picture that cannot be re-coloured is kept as it was
        return None


def _recolor_media_unsafe(name: str, data: bytes, mapper: PaletteMapper, *, force: bool) -> bytes | None:
    low = name.lower()
    if low.endswith(".svg"):
        txt = _decode(data)
        new = _SVG_COLOR_RE.sub(lambda m: _svg_sub(m, mapper), txt)
        return new.encode("utf-8") if new != txt else None
    if not low.endswith((".png", ".jpg", ".jpeg")):
        return None
    from PIL import Image

    try:
        im = Image.open(io.BytesIO(data))
        im.load()
    except Exception:  # noqa: BLE001 - unreadable media is left as is
        return None
    fmt = (im.format or "").upper()
    if fmt not in ("PNG", "JPEG", "MPO"):
        return None
    if im.mode in ("L", "LA", "1", "I", "F", "CMYK", "I;16"):
        return None
    if im.mode == "P" or (im.mode == "RGB" and "transparency" in im.info):
        im = im.convert("RGBA")  # keeps palette / colour-key transparency as a real alpha channel
    alpha = im.getchannel("A") if im.mode == "RGBA" else None
    arr = np.asarray(im.convert("RGB"))
    if not force and not mapper.image_is_brand_render(arr, None if alpha is None else np.asarray(alpha)):
        return None
    new_arr = mapper.map_rgb_array(arr)
    if np.array_equal(new_arr, arr):
        return None
    out_im = Image.fromarray(np.ascontiguousarray(new_arr, dtype=np.uint8))
    buf = io.BytesIO()
    if fmt in ("JPEG", "MPO"):
        out_im.save(buf, "JPEG", quality=92, optimize=True)
    else:
        if alpha is not None:
            out_im.putalpha(alpha)
        out_im.save(buf, "PNG", compress_level=6)
    return buf.getvalue()


def apply_designer_palette(
    src_pptx: str | Path,
    out_pptx: str | Path,
    palette: DesignerPalette | str,
    *,
    analysis: dict[str, Any] | None = None,
    only_slides: set[int] | None = None,
    recolor_media: bool = True,
) -> dict[str, Any]:
    """Re-colour ``src_pptx`` onto ``palette`` keeping the template's colour relationships.

    ``analysis`` (from an earlier full pass, stored in the contract) keeps the role mapping stable when swap-slide
    brings in a fresh page of the same template; ``only_slides`` (1-based, presentation order) limits the pass to those
    slides and the charts/media only they use.
    """
    pal = resolve_designer_palette(palette) if isinstance(palette, str) else palette
    src_p, out_p = Path(src_pptx), Path(out_pptx)
    with zipfile.ZipFile(src_p, "r") as zin:
        entries = [(it, zin.read(it.filename)) for it in zin.infolist()]
    files = {it.filename: data for it, data in entries}

    scoped: set[str] | None = None
    scoped_assets: set[str] = set()
    if only_slides:
        scoped, scoped_assets = _slide_scope(files, set(only_slides))

    def _in_scope(name: str) -> bool:
        return scoped is None or name in scoped or name in scoped_assets

    binding = resolve_active_themes(files)
    active_set = set(binding["active"])
    if analysis is None:
        xml_parts = {
            n: _decode(d)
            for n, d in files.items()
            if n.endswith(".xml") and n.startswith(_XML_PREFIXES)
            and (scoped is None or n in scoped or n.startswith("ppt/theme/") or n in scoped_assets)
        }
        analysis = analyze_template_colors(
            xml_parts, part_theme=binding["part_theme"], active_themes=binding["active"]
        )
    mapper = PaletteMapper(analysis, pal)
    media_roles = _media_roles(src_p) if recolor_media else {}
    logo_media = _protected_logo_media(files) if recolor_media else set()

    stats = {"xml_parts": 0, "colors_mapped": 0, "theme_parts": 0, "media_recolored": 0, "media_skipped_photos": 0,
             "active_themes_touched": 0}
    theme_changes: dict[str, dict[str, str]] = {}
    out_p.parent.mkdir(parents=True, exist_ok=True)
    tmp_p = out_p.with_name(out_p.stem + ".pal_tmp" + out_p.suffix) if out_p.resolve() == src_p.resolve() else out_p
    with zipfile.ZipFile(tmp_p, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for it, data in entries:
            name = it.filename
            if name.endswith(".xml") and name.startswith(_XML_PREFIXES) and _in_scope(name):
                txt = _decode(data)
                key_spans = _spans(_CLRCHANGE_SPAN_RE, txt)
                changed = 0

                chart_map = _chart_colour_map(txt, mapper, key_spans) if _CHART_PART_RE.match(name) else {}

                def _sub(m: re.Match[str]) -> str:
                    nonlocal changed
                    if _inside(m.start(), key_spans):
                        return m.group(0)
                    old = m.group(2).upper()
                    new = chart_map.get(old) or mapper.map_hex(old)
                    if new != old:
                        changed += 1
                    return m.group(1) + new + m.group(3)

                if name.startswith("ppt/theme/"):
                    txt, ch = _write_theme(txt, mapper, pal.name, active=name in active_set)
                    if ch:
                        theme_changes[name] = ch
                        stats["theme_parts"] += 1
                        if name in active_set:
                            stats["active_themes_touched"] += 1
                        changed += len(ch)
                else:
                    txt = _SRGB_RE.sub(_sub, txt)
                if changed:
                    stats["xml_parts"] += 1
                    stats["colors_mapped"] += changed
                    data = txt.encode("utf-8")
            elif recolor_media and name.startswith("ppt/media/") and _in_scope(name):
                roles = media_roles.get(name, set())
                # Pictures the rewrite step inserted (openppt_rw_*) and content photos are the user's content.
                if (
                    roles & {"content_photo", "brand_or_badge"}
                    or name in logo_media
                    or Path(name).name.startswith("openppt_rw_")
                ):
                    stats["media_skipped_photos"] += 1
                else:
                    new_blob = _recolor_media(name, data, mapper, force=False)
                    if new_blob is not None:
                        data = new_blob
                        stats["media_recolored"] += 1
            zout.writestr(it, data)
    if tmp_p != out_p:
        tmp_p.replace(out_p)
    warnings: list[str] = []
    if active_set and not stats["active_themes_touched"]:
        warnings.append(
            "no theme used by the slides was recoloured (active themes: "
            + ", ".join(sorted(active_set))
            + "); theme-colour slides keep their original colours"
        )
    elif not active_set:
        warnings.append("could not resolve which theme the slides use (slide -> layout -> master -> theme)")
    return {
        "palette": pal.as_dict(),
        "analysis": analysis,
        "active_themes": sorted(active_set),
        "warnings": warnings,
        "only_slides": sorted(only_slides) if only_slides else None,
        "theme_changes": theme_changes,
        **stats,
    }


# --------------------------------------------------------------------------------------------------
# Engine tokens (charts, text, visual prompts) and contract block
# --------------------------------------------------------------------------------------------------

def designer_style_name(pal: DesignerPalette, stage: str) -> str:
    return f"designer:{pal.key}@{'dark' if stage == 'dark' else 'light'}"


def parse_designer_style(name: str | None) -> tuple[DesignerPalette, str] | None:
    m = re.fullmatch(r"designer:([\w-]+)@(dark|light)", str(name or "").strip(), re.I)
    if not m:
        return None
    try:
        return resolve_designer_palette(m.group(1)), m.group(2).lower()
    except ValueError:
        return None


def _fit_contrast(hex_val: str, bg: str, min_ratio: float) -> str:
    if wcag_contrast(hex_val, bg) >= min_ratio:
        return hex_val
    L, C, h = _lch(hex_val)
    dark_bg = _lch(bg)[0] < 0.5
    for i in range(1, 30):
        cand = _hex(L + (0.02 * i if dark_bg else -0.02 * i), C, h)
        if wcag_contrast(cand, bg) >= min_ratio:
            return cand
    return "F8FAFC" if dark_bg else "111827"


def _palette_series(pal: DesignerPalette, bg: str, count: int = 6) -> tuple[str, ...]:
    """Chart series drawn from the palette itself: its four roles, then lighter / darker steps of them.

    Generic fallback hues (a stock blue or red) never enter unless the palette cannot give ``count`` readable,
    separable colours. A role too close to one already chosen is moved in lightness instead of dropped.
    """
    from .palettes import oklab_distance

    dark_bg = _lch(bg)[0] < 0.5
    min_ratio, min_dist = 2.6, 0.11
    picked: list[str] = []

    def _try(hx: str) -> bool:
        L, C, h = _lch(hx)
        for dl in (0.0, 0.12, -0.12, 0.2, -0.2):
            cand = _fit_contrast(_hex(min(0.92, max(0.25, L + dl)), C, h), bg, min_ratio)
            if wcag_contrast(cand, bg) < min_ratio:
                continue
            if all(oklab_distance(cand, prev) >= min_dist for prev in picked):
                picked.append(cand)
                return True
        return False

    roles = [pal.primary, pal.accent, pal.tertiary, pal.secondary]
    for hx in roles:
        if len(picked) < count:
            _try(hx)
    for step in ((0.16, -0.16, 0.28, -0.28) if dark_bg else (-0.16, 0.16, -0.28, 0.28)):
        for hx in roles:  # tints / shades of the palette for longer series
            if len(picked) >= count:
                break
            L, C, h = _lch(hx)
            _try(_hex(min(0.92, max(0.25, L + step)), C * 0.85, h))
    if len(picked) < count:
        # Muted / single-hue palettes: add hues next to the primary at the palette's own chroma, so the extra series
        # stay in the palette's mood instead of a stock saturated blue or red.
        _pL, _pC, p_h = _lch(pal.primary)
        chroma = sorted(_lch(hx)[1] for hx in roles)[len(roles) // 2]
        base_l = 0.72 if dark_bg else 0.52
        for off in (40, -40, 80, -80, 120, -120, 180):
            if len(picked) >= count:
                break
            _try(_hex(base_l, max(0.05, chroma), (p_h + off) % 360.0))
    if len(picked) < count:
        picked = list(ensure_distinct_chart_series(picked, bg, count=count))
    return tuple(picked[:count])


def designer_tokens(pal: DesignerPalette, stage: str) -> Palette:
    return _tokens_cached(pal, "dark" if stage == "dark" else "light")


@lru_cache(maxsize=128)
def _tokens_cached(pal: DesignerPalette, stage: str) -> Palette:
    iL, iC, iH = _lch(pal.ink)
    pL, pC, pH = _lch(pal.paper)
    if stage == "dark":
        bg = _hex(min(iL, 0.19), iC, iH)
        card = _hex(0.26, min(iC * 1.3 + 0.004, 0.05), iH)
        text = _hex(0.97, min(pC, 0.012), pH)
        # Dark stage: brand colours are used for KPI numbers and callouts on cards, so they must read on the card
        # (like a dark theme's lighter "tone 80" primary), not merely on the darker stage.
        return Palette(
            name=designer_style_name(pal, "dark"),
            mode="flagship_3d",
            primary=_fit_contrast(pal.primary, card, 4.5),
            accent=_fit_contrast(pal.secondary, card, 3.0),
            highlight=_fit_contrast(pal.accent, card, 3.0),
            dark=bg,
            light=text,
            stage_bg=bg,
            stage_bg_alt=_hex(0.22, min(iC * 1.2 + 0.004, 0.05), iH),
            card_bg=card,
            card_border=_hex(0.38, min(iC * 1.5 + 0.01, 0.07), iH),
            text_main=text,
            text_muted=_hex(0.78, min(iC + 0.01, 0.03), iH),
            chart_series=_palette_series(pal, card, count=6),
        )
    bg = pal.paper
    return Palette(
        name=designer_style_name(pal, "light"),
        mode="scientific",
        primary=_fit_contrast(pal.primary, bg, 4.5),
        accent=_fit_contrast(pal.secondary, bg, 3.0),
        highlight=_fit_contrast(pal.accent, bg, 3.0),
        dark=_hex(0.22, min(iC + 0.01, 0.03), iH),
        light="FFFFFF",
        stage_bg=bg,
        stage_bg_alt=_hex(0.95, min(pC + 0.006, 0.02), pH),
        card_bg="FFFFFF",
        card_border=_hex(0.87, min(pC + 0.008, 0.025), pH),
        text_main=_hex(0.22, min(iC + 0.01, 0.03), iH),
        text_muted=_hex(0.46, min(iC + 0.01, 0.03), iH),
        chart_series=_palette_series(pal, "FFFFFF", count=6),
    )


def designer_contract_block(stats: dict[str, Any], stage: str) -> dict[str, Any]:
    pal = resolve_designer_palette(stats["palette"]["key"])
    tok = designer_tokens(pal, stage)
    return {
        "style": designer_style_name(pal, stage),
        "stage": stage,
        "palette": stats["palette"],
        "analysis": stats["analysis"],
        "tokens": {
            "primary": f"#{tok.primary}",
            "secondary": f"#{tok.accent}",
            "accent": f"#{tok.highlight}",
            "text_main": f"#{tok.text_main}",
            "chart_series": [f"#{c}" for c in tok.chart_series],
        },
        "usage_hint": "primary=标题/品牌，secondary=次级图形，accent=少量强调（约10%），图表涨跌含义另用红绿",
    }


# --------------------------------------------------------------------------------------------------
# Preview swatches
# --------------------------------------------------------------------------------------------------

def render_palette_strip(pal: DesignerPalette, width: int = 360, height: int = 56):
    """Small PIL image: four role chips plus ink/paper bars, for comparison boards."""
    from PIL import Image, ImageDraw

    im = Image.new("RGB", (width, height), "#" + pal.paper)
    dr = ImageDraw.Draw(im)
    chips = [pal.primary, pal.secondary, pal.tertiary, pal.accent]
    weights = [0.38, 0.24, 0.2, 0.18]
    x = 0
    bar_h = int(height * 0.72)
    for hx, wt in zip(chips, weights):
        w = int(width * wt)
        dr.rectangle([x, 0, x + w, bar_h], fill="#" + hx)
        x += w
    dr.rectangle([0, bar_h, width // 2, height], fill="#" + pal.ink)
    dr.rectangle([width // 2, bar_h, width, height], fill="#" + pal.paper)
    return im


def list_palettes(tags: Iterable[str] = ()) -> list[dict[str, Any]]:
    want = set(tags)
    return [p.as_dict() for p in _CURATED_LIST if not want or want & set(p.tags)]

"""Outline closed loop: one outline file drives page planning, template fit checks, spec annotation and the
final deck check.

An AI filling a deck must not improvise. `outline.json` (topic, mode, chapters, pages with scene / title / items /
images / data / table) is the single source of truth:

1. `outline_skeleton` writes a genre skeleton; `check_outline` refuses unfilled or inconsistent outlines.
2. `outline_plan_args` turns it into planner arguments (scenes, item counts, photo counts, chapters).
3. `check_scaffold` compares the assembled template pages with what each outline page must carry.
4. `annotate_spec_template` / `embed_outline` put each page's content next to its slide in the spec and contract.
5. `check_deck_against_outline` verifies the finished deck really shows the outline.

Issue dicts: {"level": "error"|"warn", "page": int|None, "slide": int|None, "code", "msg", "fix"} with Chinese
msg / fix. Pages are 1-based outline page indices.
"""
from __future__ import annotations

import copy
from collections import Counter
import difflib
from functools import lru_cache
import json
import math
import os
from pathlib import Path
import re
import unicodedata
from typing import Any, Callable

__all__ = [
    "OutlineError",
    "STRUCTURAL_SCENES",
    "known_scenes",
    "GENRES",
    "outline_skeleton",
    "load_outline",
    "normalize_items",
    "text_units",
    "check_outline",
    "outline_plan_args",
    "outline_widget_hints",
    "map_pages_to_slides",
    "check_scaffold",
    "annotate_spec_template",
    "embed_outline",
    "check_deck_against_outline",
    "summarize_issues",
]


class OutlineError(ValueError):
    """A broken outline file or an unusable skeleton request (Chinese message)."""


STRUCTURAL_SCENES: frozenset[str] = frozenset({"cover", "toc", "section_divider", "closing"})

# Scene families (canonical names, after SCENE_ALIASES).
_DATA_SCENES = frozenset({"market_charts", "finance_equity", "financial_plan"})
_FINANCE_SCENES = frozenset({"finance_equity", "financial_plan"})
_EVIDENCE_SCENES = frozenset({"experimental_results", "experiment_validation", "ablation_study"})
_TABLE_SCENES = frozenset({"comparison_table"})
_STEP_SCENES = frozenset({"process_workflow", "method_pipeline"})
_TIME_SCENES = frozenset({"timeline_roadmap", "roadmap_timeline"})

GENRES: dict[str, dict] = {
    "答辩": {
        "mode": "scientific",
        "chapters": [
            ("研究背景与意义", ["pain_points", "paper_overview"]),
            ("研究方法", ["method_pipeline", "tech_architecture"]),
            ("实验与结果", ["experimental_results", "comparison_table", "ablation_study"]),
            ("结论与展望", ["core_advantages", "timeline_roadmap"]),
        ],
    },
    "开题": {
        "mode": "scientific",
        "chapters": [
            ("研究背景与意义", ["pain_points", "paper_overview"]),
            ("研究内容与目标", ["tech_architecture", "core_advantages"]),
            ("研究方法与技术路线", ["method_pipeline", "process_workflow"]),
            ("进度安排与预期成果", ["timeline_roadmap"]),
        ],
    },
    "中期": {
        "mode": "scientific",
        "chapters": [
            ("研究进展概述", ["paper_overview"]),
            ("已完成工作", ["method_pipeline", "experimental_results", "comparison_table"]),
            ("存在问题与解决", ["pain_points"]),
            ("后续计划", ["timeline_roadmap"]),
        ],
    },
    "基金": {
        "mode": "scientific",
        "chapters": [
            ("立项依据", ["pain_points", "paper_overview"]),
            ("研究内容与目标", ["tech_architecture", "core_advantages"]),
            ("研究方案与可行性", ["method_pipeline", "experiment_validation"]),
            ("研究基础与预期成果", ["patents_awards", "timeline_roadmap"]),
        ],
    },
    "组会": {
        "mode": "scientific",
        "chapters": [
            ("论文概览", ["paper_overview"]),
            ("方法详解", ["method_pipeline", "tech_architecture"]),
            ("实验分析", ["experimental_results", "comparison_table", "ablation_study"]),
            ("讨论与启发", ["pain_points"]),
        ],
    },
    "路演": {
        "mode": "flagship_3d",
        "chapters": [
            ("市场与痛点", ["market_overview", "pain_points", "market_charts"]),
            ("产品与技术", ["tech_architecture", "process_workflow", "core_advantages"]),
            ("验证与竞争", ["experimental_results", "comparison_table", "case_impact"]),
            ("商业与团队", ["business_model", "finance_equity", "team_org"]),
        ],
    },
    "述职": {
        "mode": "flagship_3d",
        "chapters": [
            ("工作回顾", ["market_charts", "pain_points"]),
            ("重点成果", ["core_advantages", "case_impact"]),
            ("问题与反思", ["pain_points"]),
            ("下步计划", ["timeline_roadmap", "process_workflow"]),
        ],
    },
}

_GENRE_ALIASES: dict[str, str] = {
    "毕业答辩": "答辩",
    "开题报告": "开题",
    "中期答辩": "中期",
    "中期检查": "中期",
    "基金申请": "基金",
    "国自然": "基金",
    "组会汇报": "组会",
    "文献精读": "组会",
    "项目路演": "路演",
    "路演答辩": "路演",
    "工作汇报": "述职",
    "述职报告": "述职",
}

_MODES = ("flagship_3d", "scientific")

_GUIDE: list[str] = [
    "每页 title 写带因果或量化锚点的一句话硬结论（建议14–22字），严禁只写空泛主题词",
    "items 写 2–5 条高密度要点：{\"head\": 核心抓手(≤15字), \"body\": 三层硬核论据(建议35–60字，写清具体机理/措施+量化指标/基线对照+落点)}；关键页可加 \"takeaway\": \"一句话底层推论\"",
    "图表页 data：至少 2 页异构数据（如多系列趋势 vs 多维对照/构成占比），categories ≥3 个，series 数值个数一致，写 unit 和 source",
    "对比表 table：建议 ≥5 列 × ≥4 行（含传统基线、代表竞品/文献与本方案实测对比），写 source",
    "所有数字都要写 source（来源）；示意数据请在该页标 \"illustrative\": true",
    "10页以上文稿至少 1 页核心机理/系统架构/空间动线页配自绘高清示意图 figures：[{\"src\": \"work/fig_arch.png\", \"from\": \"架构/机理说明\"}]（先画出长边≥1400px初图过检，assemble后再按 figure-style 同色系精绘覆盖）",
    "流程/方法页至少 3–4 步；时间线每条都写明确时间节点与阶段交付指标（如 2025Q3、第一阶段）",
    "12–13页稿建议设 3 章（保证实质内容页≥7页，相邻内容页交错不同 scene）；chapter 从 1 开始",
    "不需要的页直接删除；所有 <…> 占位都必须换成真实内容，填完运行 openppt outline check",
]

_CONTENT_FILL_RULE = (
    "按本页大纲填写：标题用 title，并列位按 items 顺序填，多余位放进 hide_slots，图片用 images，图表用 data，"
    "表格用 table（tables.<i>.cells = [columns] + rows）"
)
_FILL_RULES: dict[str, str] = {
    "cover": "封面：主标题用 title，副标题/汇报人用 subtitle；模板里其他示例文字改成真实信息或放进 hide_slots",
    "toc": "目录：按 chapters 顺序填章节名，多余目录项放进 hide_slots",
    "section_divider": "过渡页：章节号用 chapter，章节标题用 chapter_name",
    "closing": "封底：主标语用 title（没有就保留模板致谢语）",
}

# "<一句话结论>" style placeholders: a whole <…> token, not glued to a word on either side. Comparisons such as
# "p<0.05，效应量>0.5" or "延迟<传统方案一半，吞吐>2倍" are content, not placeholders.
_PLACEHOLDER_RE = re.compile(r"(?<!\w)<(?![\d\s=.+\-])[^<>\n]{1,40}>(?!\w)|待填|TODO", re.IGNORECASE)
_UNIT_NUM_RE = re.compile(r"\d[\d.,]*\s*(?:%|％|倍|万|亿|元|千)")
_TIME_RE = re.compile(
    r"(?:19|20)\d{2}"
    r"|\d{1,2}\s*月|[一二三四五六七八九十]{1,3}月"
    r"|(?<![A-Za-z])[Qq][1-4](?!\d)|(?<![A-Za-z])[Hh][12](?!\d)"
    r"|第\s*[\d一二三四五六七八九十百]+\s*(?:阶段|期|年|季度|个月|月|周|天|步)"
    r"|阶段|季度|\d+\s*(?:年|个月|月|周|天)"
    r"|上半年|下半年|年初|年中|年底|年末|今年|明年|后年|近期|中期|远期|短期|长期"
)
_NUM_RE = re.compile(r"-?\d+(?:\.\d+)?")
_TAG_RE = re.compile(r"^\s*\[([^\]]*)\]")
_IMG_NO_PIXELS = (".svg", ".emf", ".wmf")

_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
_P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
_C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
_R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


# ---- scene vocabulary --------------------------------------------------------------------------------------------

@lru_cache(maxsize=1)
def _bank_refs() -> tuple[frozenset[str], dict[str, str], Callable[[list[dict[str, Any]]], int]]:
    import openppt.rewriter  # noqa: F401  (import order: breaks the scene_bank <-> rewriter cycle)
    from .scene_bank.cool_bank import SCENE_ALIASES
    from .scene_bank.scene_validator import _CONTENT_SCENES, _parallel_item_count

    return frozenset(_CONTENT_SCENES), dict(SCENE_ALIASES), _parallel_item_count


def known_scenes() -> frozenset[str]:
    """Every scene name an outline page may use: content scenes, structural scenes and planner aliases."""
    content, aliases, _ = _bank_refs()
    return frozenset(content | STRUCTURAL_SCENES | set(aliases))


def _canon(scene: str) -> str:
    return _bank_refs()[1].get(scene, scene)


def _mode_scenes(mode: str) -> list[str]:
    out: list[str] = ["cover", "toc", "section_divider", "closing"]
    for g in GENRES.values():
        if g["mode"] != mode:
            continue
        for _name, scs in g["chapters"]:
            for sc in scs:
                if sc not in out:
                    out.append(sc)
    return out


# ---- small helpers -----------------------------------------------------------------------------------------------

def text_units(s: str) -> float:
    """Display width in CJK characters: CJK / fullwidth = 1, any other visible character = 0.5."""
    u = 0.0
    for ch in str(s or ""):
        if ch.isspace() or unicodedata.category(ch)[0] == "C":
            continue
        u += 1.0 if unicodedata.east_asian_width(ch) in ("W", "F") else 0.5
    return u


def _fmt_units(u: float) -> str:
    return str(int(u)) if float(u).is_integer() else f"{u:.1f}"


def _issue(level: str, code: str, msg: str, fix: str, page: int | None = None, slide: int | None = None) -> dict:
    return {"level": level, "page": page, "slide": slide, "code": code, "msg": msg, "fix": fix}


def _sort_issues(issues: list[dict]) -> list[dict]:
    return sorted(issues, key=lambda x: (x.get("page") or 0, 0 if x.get("level") == "error" else 1))


def _truthy(v: Any) -> bool:
    if isinstance(v, str):
        return v.strip().lower() in ("true", "1", "yes", "y", "是")
    return bool(v) and v is not None


def _num(v: Any) -> float | None:
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        f = float(v)
        return f if math.isfinite(f) else None
    if isinstance(v, str):
        t = v.strip().replace(",", "").replace("，", "")
        if not t:
            return None
        try:
            f = float(t)
        except ValueError:
            return None
        return f if math.isfinite(f) else None
    return None


def _str(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return str(v)
    return v.strip() if isinstance(v, str) else ""


def _pages(outline: Any) -> list[Any]:
    if not isinstance(outline, dict):
        return []
    pages = outline.get("pages")
    return pages if isinstance(pages, list) else []


def _page_scene(page: Any) -> str:
    return _str(page.get("scene")) if isinstance(page, dict) else ""


def _is_content(scene: str) -> bool:
    return bool(scene) and scene not in STRUCTURAL_SCENES


def _chapters(outline: Any) -> list[str]:
    raw = outline.get("chapters") if isinstance(outline, dict) else None
    if not isinstance(raw, list):
        return []
    return [c.strip() for c in raw if isinstance(c, str) and c.strip()]


def _chapter_no(value: Any, chapters: list[str]) -> tuple[bool, int | None]:
    """(present, 1-based chapter number or None when present but unusable)."""
    if value is None or (isinstance(value, str) and not value.strip()):
        return False, None
    if isinstance(value, bool):
        return True, None
    if isinstance(value, int):
        n = value
    elif isinstance(value, float) and value.is_integer():
        n = int(value)
    elif isinstance(value, str):
        t = value.strip()
        if t.isdigit():
            n = int(t)
        elif t in chapters:
            n = chapters.index(t) + 1
        else:
            return True, None
    else:
        return True, None
    return True, (n if 1 <= n <= len(chapters) else None)


def _as_list(val: Any) -> list[Any]:
    if val is None:
        return []
    if isinstance(val, str):
        return [val] if val.strip() else []
    return list(val) if isinstance(val, list) else [val]


def _figures(page: Any) -> list[Any]:
    """A page's `figures`: pictures the AI drew itself from the page's data or the user's material (matplotlib
    charts, diagrams, flow charts), as paths or ``{"src": path, "from": "what it was drawn from"}``. They count as the
    page's images everywhere (photo slots, image checks) but are not photos / AI-generated / retrieved images, which
    go into `images` with the user's consent."""
    out: list[Any] = []
    for f in _as_list(page.get("figures") if isinstance(page, dict) else None):
        out.append((f.get("src") or f.get("path")) if isinstance(f, dict) else f)
    return out


def _images(page: Any) -> list[Any]:
    """Every picture the outline gives the page: `images` (photos, supplied / generated / retrieved files) and
    `figures` (drawn by the AI, see `_figures`)."""
    return _as_list(page.get("images") if isinstance(page, dict) else None) + _figures(page)


def _resolve_path(p: str, base_dir: str | Path | None) -> Path:
    """A picture path of the outline: absolute as written, else the first existing of ``<outline dir>/p``,
    ``<case dir>/p`` (the outline dir's parent: 'work/fig.png' written from the case root), ``<cwd>/p``, and
    ``<outline dir>/<p minus a leading outline-dir name>``. None existing -> ``<outline dir>/p`` (reported missing)."""
    path = Path(os.path.expanduser(p.strip()))
    if path.is_absolute():
        return Path(os.path.abspath(path))
    base = Path(base_dir or ".")
    first = Path(os.path.abspath(base / path))
    cands = [first, Path(os.path.abspath(base.parent / path)), Path(os.path.abspath(path))]
    parts = path.parts
    if len(parts) > 1 and parts[0] == Path(os.path.abspath(base)).name:
        cands.append(Path(os.path.abspath(base.joinpath(*parts[1:]))))
    return next((c for c in cands if c.is_file()), first)


def _base_of(outline: Any, base_dir: str | Path | None = None) -> str | Path | None:
    if base_dir is not None:
        return base_dir
    if isinstance(outline, dict):
        if outline.get("_base_dir"):
            return outline["_base_dir"]
        if outline.get("path"):
            return str(Path(str(outline["path"])).parent)
    return None


def _data_empty(data: Any) -> bool:
    if not isinstance(data, dict):
        return True
    cats = data.get("categories")
    series = data.get("series")
    has_cats = isinstance(cats, list) and any(_str(c) for c in cats)
    has_vals = isinstance(series, list) and any(
        isinstance(s, dict) and isinstance(s.get("values"), list) and len(s["values"]) > 0 for s in series
    )
    return not has_cats and not has_vals


def _table_empty(table: Any) -> bool:
    if not isinstance(table, dict):
        return True
    cols = table.get("columns")
    rows = table.get("rows")
    return not (isinstance(cols, list) and cols) and not (isinstance(rows, list) and rows)


def _page_data_blocks(page: Any) -> list[dict]:
    """The page's chart data blocks in order. `data` is one block, or a list of blocks when the slide has several
    charts (block 1 -> the first chart by chart_idx, block 2 -> the second, ...)."""
    d = page.get("data") if isinstance(page, dict) else None
    blocks = d if isinstance(d, list) else [d]
    return [b for b in blocks if not _data_empty(b)]


def _page_data(page: Any) -> dict | None:
    """The first data block (see `_page_data_blocks`), or None."""
    blocks = _page_data_blocks(page)
    return blocks[0] if blocks else None


def _blocks_unit_pct(blocks: list[dict]) -> bool:
    return any("%" in _str(b.get("unit")) or "％" in _str(b.get("unit")) for b in blocks)


def _page_table(page: Any) -> dict | None:
    t = page.get("table") if isinstance(page, dict) else None
    return None if _table_empty(t) else t


def _data_problem(data: dict) -> str | None:
    cats = data.get("categories")
    if not isinstance(cats, list) or len(cats) < 2:
        return "categories 至少要 2 个"
    series = data.get("series")
    if not isinstance(series, list) or not series:
        return "series 至少要 1 组"
    for si, s in enumerate(series, start=1):
        if not isinstance(s, dict) or not isinstance(s.get("values"), list):
            return f"第{si}组 series 没有 values 列表"
        vals = s["values"]
        if any(_num(v) is None for v in vals):
            return f"第{si}组 series 的 values 有非数字（不要带单位或文字）"
        if len(vals) != len(cats):
            return f"第{si}组 series 有 {len(vals)} 个值，categories 有 {len(cats)} 个，个数要一致"
    return None


def _table_problem(table: dict) -> str | None:
    cols = table.get("columns")
    rows = table.get("rows")
    if not isinstance(cols, list) or len(cols) < 2:
        return "columns 至少要 2 列"
    if not isinstance(rows, list) or len(rows) < 2:
        return "rows 至少要 2 行"
    for ri, r in enumerate(rows, start=1):
        if not isinstance(r, list) or len(r) != len(cols):
            n = len(r) if isinstance(r, list) else 0
            return f"第{ri}行有 {n} 格，columns 有 {len(cols)} 列，要一致"
    return None


def _page_label(i: int, scene: str) -> str:
    return f"第{i}页（{scene or '未写 scene'}）"


# ---- items -------------------------------------------------------------------------------------------------------

def normalize_items(page: dict) -> list[dict]:
    """The page's parallel points as [{"head", "body"}]; a plain string is a head. Empty entries are dropped."""
    raw = page.get("items") if isinstance(page, dict) else None
    if raw is None:
        return []
    if isinstance(raw, (str, dict)):
        raw = [raw]
    if not isinstance(raw, list):
        return []
    out: list[dict] = []
    for it in raw:
        if isinstance(it, dict):
            head = _str(it.get("head")) or _str(it.get("title"))
            body = _str(it.get("body")) or _str(it.get("text")) or _str(it.get("desc"))
            metric = _str(it.get("metric"))
            tag = _str(it.get("tag"))
        else:
            head, body, metric, tag = _str(it), "", "", ""
        if head or body:
            entry: dict[str, Any] = {"head": head, "body": body}
            if metric:
                entry["metric"] = metric
            if tag:
                entry["tag"] = tag
            out.append(entry)
    return out


# ---- skeleton ----------------------------------------------------------------------------------------------------

def _resolve_genre(genre: str) -> str:
    g = _str(genre)
    if g in GENRES:
        return g
    if g in _GENRE_ALIASES:
        return _GENRE_ALIASES[g]
    raise OutlineError(f"未知文稿类型「{genre}」：可选 {'、'.join(GENRES)}")


def _placeholder_page(scene: str, chapter: int) -> dict:
    page: dict[str, Any] = {"scene": scene, "chapter": chapter, "title": "<一句话结论>", "items": [], "images": []}
    canon = _canon(scene)
    if canon in _DATA_SCENES or canon in _EVIDENCE_SCENES:
        page["data"] = {"categories": [], "series": [], "unit": "", "source": ""}
    if canon in _TABLE_SCENES:
        page["table"] = {"columns": [], "rows": [], "source": ""}
    return page


def outline_skeleton(
    genre: str,
    *,
    pages: int | None = None,
    mode: str | None = None,
    topic: str | None = None,
) -> dict:
    """A fill-in outline for a genre: cover, toc, per chapter a divider and its content pages, closing.

    `pages` sets the total page count: content pages are trimmed from the chapter holding the most (never below
    one per chapter) or added round-robin by repeating a chapter's scenes; when even one content page per chapter
    plus the structure pages exceeds it, the chapter dividers are dropped.
    """
    name = _resolve_genre(genre)
    spec = GENRES[name]
    eff_mode = _str(mode) or spec["mode"]
    if eff_mode not in _MODES:
        raise OutlineError(f"mode「{mode}」无效：只能是 flagship_3d 或 scientific")
    chapter_names = [c for c, _ in spec["chapters"]]
    base_scenes = [list(s) for _, s in spec["chapters"]]
    chap_scenes = [list(s) for s in base_scenes]
    n_ch = len(chap_scenes)
    use_dividers = True
    if pages is not None:
        try:
            target_total = int(pages)
        except (TypeError, ValueError):
            raise OutlineError(f"页数「{pages}」不是整数") from None
        if target_total < 1:
            raise OutlineError(f"页数「{pages}」必须是正整数")
        n_struct = 3 + n_ch  # cover, toc, closing + one divider per chapter
        if n_ch + n_struct > target_total:
            use_dividers = False
            n_struct = 3
        target = max(n_ch, target_total - n_struct)
        cur = sum(len(s) for s in chap_scenes)
        while cur > target:
            ci = max(range(n_ch), key=lambda k: (len(chap_scenes[k]), -k))
            if len(chap_scenes[ci]) <= 1:
                break
            chap_scenes[ci].pop()
            cur -= 1
        extra = [0] * n_ch
        k = 0
        while cur < target:
            ci = k % n_ch
            base = base_scenes[ci]
            chap_scenes[ci].append(base[extra[ci] % len(base)])
            extra[ci] += 1
            k += 1
            cur += 1

    topic_s = _str(topic)
    out_pages: list[dict] = [
        {"scene": "cover", "title": topic_s or "<主题：一句话写清研究/项目对象>", "subtitle": "<汇报人：姓名｜单位｜日期>"},
        {"scene": "toc"},
    ]
    for ci, scs in enumerate(chap_scenes, start=1):
        if use_dividers:
            out_pages.append({"scene": "section_divider", "chapter": ci})
        for sc in scs:
            out_pages.append(_placeholder_page(sc, ci))
    closing_title = "感谢聆听，敬请指正" if eff_mode == "scientific" else "感谢观看"
    out_pages.append({"scene": "closing", "title": closing_title})
    return {
        "_guide": list(_GUIDE),
        "topic": topic_s or "<主题：一句话写清研究/项目对象>",
        "mode": eff_mode,
        "genre": name,
        "chapters": chapter_names,
        "pages": out_pages,
    }


# ---- loading -----------------------------------------------------------------------------------------------------

def load_outline(path: str | Path) -> dict:
    """Read an outline JSON file; adds the non-persisted key "_base_dir" (the file's folder) for image paths."""
    p = Path(path)
    text = p.read_text(encoding="utf-8-sig")
    try:
        data = json.loads(text)
    except json.JSONDecodeError as exc:
        raise OutlineError(f"大纲文件 {p} 不是合法 JSON（第{exc.lineno}行第{exc.colno}列：{exc.msg}）：修好格式再试") from None
    if not isinstance(data, dict):
        raise OutlineError(f"大纲文件 {p} 顶层必须是对象 {{\"topic\", \"chapters\", \"pages\": [...]}}")
    data["_base_dir"] = str(p.resolve().parent)
    return data


# ---- check_outline -----------------------------------------------------------------------------------------------

def _placeholder_hits(page: dict, items: list[dict]) -> list[str]:
    hits: list[str] = []
    for key in ("title", "subtitle", "takeaway"):
        if _PLACEHOLDER_RE.search(_str(page.get(key))):
            hits.append(key)
    for ii, it in enumerate(items, start=1):
        for key in ("head", "body"):
            if _PLACEHOLDER_RE.search(it[key]):
                hits.append(f"items[{ii}].{key}")
    return hits


def check_outline(outline: dict, *, base_dir: str | Path | None = None) -> list[dict]:
    """Validate an outline before planning: structure, chapters, per-page content and image files."""
    issues: list[dict] = []
    if not isinstance(outline, dict) or not isinstance(outline.get("pages"), list) or not outline["pages"]:
        issues.append(_issue(
            "error", "outline_empty", "大纲没有页面（需要对象，且 pages 是非空列表）",
            "先运行 openppt outline new --genre 答辩 生成骨架，再逐页填写",
        ))
        return issues
    pages: list[Any] = outline["pages"]
    n_pages = len(pages)
    base = _base_of(outline, base_dir)

    if not _str(outline.get("topic")):
        issues.append(_issue("error", "topic_missing", "大纲缺少 topic（主题）", "在顶层写 \"topic\": \"一句话主题\""))
    mode = outline.get("mode")
    eff_mode = "flagship_3d"
    if mode is not None:
        if _str(mode) not in _MODES:
            issues.append(_issue(
                "error", "mode_invalid", f"mode「{mode}」无效", "mode 只能是 flagship_3d（商业/3D）或 scientific（学术）",
            ))
        else:
            eff_mode = _str(mode)
    raw_ch = outline.get("chapters")
    if raw_ch is not None and (
        not isinstance(raw_ch, list) or any(not isinstance(c, str) or not c.strip() for c in raw_ch)
    ):
        issues.append(_issue(
            "error", "chapters_invalid", "chapters 必须是非空字符串列表", "写成 \"chapters\": [\"研究背景\", \"研究方法\", ...]",
        ))
    chapters = _chapters(outline)
    dup = sorted({c for c in chapters if chapters.count(c) > 1}, key=chapters.index)
    if dup:
        issues.append(_issue(
            "warn", "chapter_duplicate", f"章节名重复：{'、'.join(dup)}", "每章用不同的名字，或合并成一章",
        ))
    top_ph = []
    if _PLACEHOLDER_RE.search(_str(outline.get("topic"))):
        top_ph.append("topic")
    top_ph += [f"chapters[{i}]" for i, c in enumerate(chapters, start=1) if _PLACEHOLDER_RE.search(c)]
    if top_ph:
        issues.append(_issue(
            "error", "placeholder_left", f"还有占位没填：{'、'.join(top_ph)}", "把 <…>、待填、TODO 换成真实内容",
        ))

    valid = known_scenes()
    mode_list = _mode_scenes(eff_mode)
    scenes = [_page_scene(p) for p in pages]
    divider_count = sum(1 for s in scenes if s == "section_divider")
    expected_div = 1
    cur_div: int | None = None
    eff_chapter: list[int | None] = [None] * n_pages
    run_scene, run_len = "", 0

    for i, page in enumerate(pages, start=1):
        if not isinstance(page, dict):
            issues.append(_issue(
                "error", "page_invalid", f"第{i}页不是对象", "每页写成 {\"scene\": ..., \"title\": ..., \"items\": [...]}", page=i,
            ))
            run_scene, run_len = "", 0
            continue
        scene = scenes[i - 1]
        lab = _page_label(i, scene)
        items = normalize_items(page)
        n_items = len(items)
        ph = _placeholder_hits(page, items)
        if ph:
            issues.append(_issue(
                "error", "placeholder_left", f"{lab}还有占位没填：{'、'.join(ph)}", "把 <…>、待填、TODO 换成真实内容", page=i,
            ))

        if not scene or scene not in valid:
            close = difflib.get_close_matches(scene, sorted(valid), n=3, cutoff=0.6) if scene else []
            hint = f"是不是想写 {'、'.join(close)}？" if close else ""
            issues.append(_issue(
                "error", "scene_unknown", f"{lab}的 scene「{scene}」不认识" if scene else f"第{i}页缺少 scene",
                f"{hint}可用页型如：{'、'.join(mode_list[:20])}", page=i,
            ))
            run_scene, run_len = "", 0
            continue
        canon = _canon(scene)

        # Sequence of identical content scenes.
        if _is_content(scene):
            run_len = run_len + 1 if scene == run_scene else 1
            run_scene = scene
            if run_len == 3:
                issues.append(_issue(
                    "warn", "scene_repeat", f"第{i - 2}–{i}页连续 3 页都是 {scene}",
                    "换一种页型（如对比、流程、数据页）交错排列，避免版式单调", page=i,
                ))
        else:
            run_scene, run_len = "", 0

        # Structural pages.
        if scene == "cover" and i != 1:
            issues.append(_issue("error", "cover_position", f"封面出现在第{i}页", "cover 只能放在第 1 页", page=i))
        if scene == "cover" and not _str(page.get("title")):
            issues.append(_issue(
                "error", "title_missing", f"{lab}没有 title", "封面写 \"title\": 汇报主题（长主题可把细节放 subtitle）", page=i,
            ))
        if i == 1 and scene != "cover":
            issues.append(_issue(
                "error", "cover_position", f"第1页是 {scene}，不是封面", "第 1 页写 {\"scene\": \"cover\", \"title\": 主题}", page=1,
            ))
        if scene == "closing" and i != n_pages:
            issues.append(_issue("error", "closing_position", f"封底出现在第{i}页，不是最后一页", "closing 只能放在最后一页", page=i))
        if scene == "toc":
            if len(chapters) < 2:
                issues.append(_issue(
                    "error", "toc_without_chapters", f"{lab}是目录页，但 chapters 少于 2 章",
                    "补全 chapters（至少 2 章），或删掉 toc 页", page=i,
                ))
            if i > 3:
                issues.append(_issue("warn", "toc_late", f"目录在第{i}页，太靠后", "目录放在封面之后（第 2 页）", page=i))
        if scene == "section_divider":
            _present, ch_no = _chapter_no(page.get("chapter"), chapters)
            if ch_no is None:
                rng = f"1–{len(chapters)}" if chapters else "（先写 chapters）"
                issues.append(_issue(
                    "error", "divider_chapter_invalid", f"{lab}的 chapter「{page.get('chapter')}」不是有效章节序号",
                    f"写 \"chapter\": 章节序号，范围 {rng}", page=i,
                ))
            else:
                if ch_no != expected_div:
                    issues.append(_issue(
                        "error", "divider_order", f"{lab}是第{ch_no}章过渡页，按顺序这里应是第{expected_div}章",
                        "过渡页按 1、2、3… 依次排列，不跳号、不重复", page=i,
                    ))
                expected_div = ch_no + 1
                cur_div = ch_no
            continue
        if not _is_content(scene):
            continue

        # Content pages.
        title = _str(page.get("title"))
        if not title:
            issues.append(_issue("error", "title_missing", f"{lab}没有 title", "写一句话结论作标题（建议≤20字）", page=i))
        elif text_units(title) > 28:
            issues.append(_issue(
                "warn", "title_long", f"{lab}标题 {_fmt_units(text_units(title))} 字，太长", "一句话结论建议≤20字", page=i,
            ))
        if chapters:
            present, ch_no = _chapter_no(page.get("chapter"), chapters)
            if not present:
                issues.append(_issue(
                    "warn", "chapter_missing", f"{lab}没写 chapter", f"写 \"chapter\": 章节序号（1–{len(chapters)}）", page=i,
                ))
                eff_chapter[i - 1] = cur_div
            elif ch_no is None:
                issues.append(_issue(
                    "error", "chapter_invalid", f"{lab}的 chapter「{page.get('chapter')}」超出范围",
                    f"chapter 写 1–{len(chapters)} 的章节序号", page=i,
                ))
            else:
                eff_chapter[i - 1] = ch_no
                if divider_count and cur_div is not None and ch_no != cur_div:
                    issues.append(_issue(
                        "error", "chapter_misplaced", f"{lab}标为第{ch_no}章，却排在第{cur_div}章过渡页之后",
                        f"改成 \"chapter\": {cur_div}，或把这页移到第{ch_no}章过渡页后面", page=i,
                    ))

        imgs = _images(page)
        data = _page_data(page)
        table = _page_table(page)
        has_evidence = bool(imgs) or data is not None or table is not None
        page_empty = n_items == 0 and not has_evidence
        if page_empty:
            issues.append(_issue(
                "error", "page_empty", f"{lab}没有任何内容（items / images / data / table 都是空的）",
                "写 2–6 条 items，或给出图片 / 数据 / 表格；用不上就删掉这页", page=i,
            ))
        elif n_items == 1 and not has_evidence and canon not in _STEP_SCENES and canon not in _TIME_SCENES:
            # Step / timeline pages get their own, more specific warning below.
            issues.append(_issue("warn", "items_too_few", f"{lab}只有 1 条要点", "补到 2–6 条，或配图片 / 数据", page=i))
        if n_items > 6:
            issues.append(_issue("warn", "items_too_many", f"{lab}有 {n_items} 条要点，一页放不下", "拆成两页（每页 2–6 条）", page=i))
        long_heads = [str(k) for k, it in enumerate(items, start=1) if text_units(it["head"]) > 15]
        if long_heads:
            issues.append(_issue(
                "warn", "item_head_long", f"{lab}第{'、'.join(long_heads)}条小标题超过 15 字",
                "小标题写核心短语（≤15字），机理与量化细节放进 body", page=i,
            ))
        long_bodies = [str(k) for k, it in enumerate(items, start=1) if text_units(it["body"]) > 64]
        if long_bodies:
            issues.append(_issue(
                "warn", "item_body_long", f"{lab}第{'、'.join(long_bodies)}条说明超过 64 字",
                "精简到 64 字（约80–90字符）以内，或拆成两条", page=i,
            ))

        # Data / table validity wherever present (each block when the page lists several, one per chart).
        data_blocks = _page_data_blocks(page)
        for bk, blk in enumerate(data_blocks, start=1):
            prob = _data_problem(blk)
            if prob:
                which = "data" if len(data_blocks) == 1 else f"data 第{bk}组"
                issues.append(_issue("error", "data_invalid", f"{lab}的 {which} 有问题：{prob}", "按 categories + series[{name, values}] 改正", page=i))
        if table is not None:
            prob = _table_problem(table)
            if prob:
                issues.append(_issue("error", "table_invalid", f"{lab}的 table 有问题：{prob}", "按 columns + rows 改正，每行格数与列数一致", page=i))

        # Scene-specific needs.
        if canon in _DATA_SCENES and data is None:
            numeric_items = any(_UNIT_NUM_RE.search(it["head"] + it["body"]) or _NUM_RE.search(it["head"] + it["body"]) for it in items)
            if canon in _FINANCE_SCENES and numeric_items:
                issues.append(_issue(
                    "warn", "data_missing", f"{lab}没有 data，只在要点里写了数字",
                    "图表页最好给 data（categories + series 数字），模板图表才能换成你的数据", page=i,
                ))
            else:
                issues.append(_issue(
                    "error", "data_missing", f"{lab}是图表页，但没有 data",
                    "补 data：categories ≥2 个，series 的 values 全是数字且个数一致，再写 unit 和 source", page=i,
                ))
        if canon in _EVIDENCE_SCENES and not has_evidence and not page_empty:
            issues.append(_issue(
                "error", "evidence_missing", f"{lab}是实验/结果页，但没有数据、表格或图片",
                "补 data（图表）、table（表格）或 images（实验图）之一", page=i,
            ))
        if canon in _TABLE_SCENES and table is None:
            issues.append(_issue(
                "error", "table_missing", f"{lab}是对比表页，但没有 table",
                "补 table：columns ≥2 列、rows ≥2 行，并写 source", page=i,
            ))
        if canon in _STEP_SCENES and n_items < 3:
            if n_items == 0 and not imgs:
                if not page_empty:
                    issues.append(_issue(
                        "error", "steps_too_few", f"{lab}是流程页，但没有步骤", "按顺序写至少 3 个步骤（items）", page=i,
                    ))
            else:
                issues.append(_issue(
                    "warn", "steps_too_few", f"{lab}是流程页，只有 {n_items} 步", "流程页至少写 3 步，或换成别的页型", page=i,
                ))
        if canon in _TIME_SCENES and not page_empty:
            if n_items < 2 and not (n_items == 0 and has_evidence):
                issues.append(_issue(
                    "warn", "timeline_too_few", f"{lab}是时间线，只有 {n_items} 个节点", "时间线至少写 2 个带时间的节点", page=i,
                ))
            no_time = [str(k) for k, it in enumerate(items, start=1) if not _TIME_RE.search(it["head"] + " " + it["body"])]
            if no_time:
                issues.append(_issue(
                    "warn", "timeline_no_time", f"{lab}第{'、'.join(no_time)}条没有时间",
                    "每个节点写上时间（如 2025年、3月、Q2、第一阶段）", page=i,
                ))

        # Sources for numbers.
        illustrative = _truthy(page.get("illustrative")) or any(
            _truthy(b.get("illustrative")) for b in _page_data_blocks(page)
        ) or (isinstance(page.get("table"), dict) and _truthy(page["table"].get("illustrative")))
        if not illustrative:
            src_missing = False
            if any(not _str(b.get("source")) for b in _page_data_blocks(page)) and not _str(page.get("source")):
                src_missing = True
            if table is not None and not (_str(table.get("source")) or _str(page.get("source"))):
                src_missing = True
            page_src = _str(page.get("source")) or (data and _str(data.get("source"))) or (table and _str(table.get("source")))
            if not page_src and any(_UNIT_NUM_RE.search(it["head"] + it["body"]) for it in items):
                src_missing = True
            if src_missing:
                issues.append(_issue(
                    "warn", "source_missing", f"{lab}有数字但没写来源",
                    "写 source（来源），或标 \"illustrative\": true 表示示意", page=i,
                ))

        # Image files.
        for img in imgs:
            if not isinstance(img, str) or not img.strip():
                issues.append(_issue(
                    "error", "image_missing", f"{lab}的 images / figures 里有一项不是文件路径",
                    "images 只写图片文件路径；figures 写路径或 {\"src\": \"路径\", \"from\": \"用什么数据画的\"}", page=i,
                ))
                continue
            path = _resolve_path(img, base)
            if not path.is_file():
                issues.append(_issue(
                    "error", "image_missing", f"{lab}的图片不存在：{img}",
                    "检查路径（相对大纲文件所在目录）；若是自绘图 figures，请先用 matplotlib 画出该高清 PNG（长边≥1200px，组装后再按 figure-style 同色系重绘覆盖）",
                    page=i,
                ))
                continue
            if path.suffix.lower() in _IMG_NO_PIXELS:
                continue
            try:
                from PIL import Image

                with Image.open(path) as im:
                    w, h = im.size
            except Exception:
                issues.append(_issue(
                    "error", "image_unreadable", f"{lab}的图片打不开：{img}", "换成 PNG / JPG 图片", page=i,
                ))
                continue
            if max(w, h) < 800:
                issues.append(_issue(
                    "warn", "image_low_res", f"{lab}的图片分辨率低（{w}×{h}）：{img}",
                    "换长边≥800像素的原图，否则投影会模糊", page=i,
                ))

    if not any(s == "closing" for s in scenes):
        issues.append(_issue("warn", "closing_missing", "大纲没有封底页", "最后加一页 {\"scene\": \"closing\", \"title\": \"感谢聆听\"}"))

    if chapters:
        per_ch = Counter(c for c in eff_chapter if c is not None)
        content_idx = [k for k, s in enumerate(scenes) if _is_content(s) and isinstance(pages[k], dict)]
        untagged = sum(1 for k in content_idx if eff_chapter[k] is None)
        all_untagged = bool(content_idx) and untagged == len(content_idx)
        if all_untagged:
            # No content page says which chapter it belongs to: one clear error instead of "chapter N is empty" x N.
            issues.append(_issue(
                "error", "chapter_untagged", f"写了 {len(chapters)} 章 chapters，但 {untagged} 页内容页都没标 chapter",
                f"给每页内容页写 \"chapter\": 章节序号（1–{len(chapters)}），或加 section_divider 过渡页分章",
            ))
        hint = f"（另有 {untagged} 页内容页没写 chapter，先补上）" if untagged else ""
        for ci, name in enumerate(chapters, start=1):
            if all_untagged:
                break  # chapter sizes are unknown until the pages are tagged
            if per_ch[ci] == 0:
                issues.append(_issue(
                    "error", "chapter_empty", f"第{ci}章「{name}」没有任何内容页{hint}",
                    "给这一章补内容页（chapter 写对序号），或从 chapters 删掉这一章",
                ))
            elif per_ch[ci] == 1:
                issues.append(_issue(
                    "warn", "chapter_thin", f"第{ci}章「{name}」只有 1 页内容", "再补 1 页，或与相邻章节合并",
                ))
        if divider_count and divider_count != len(chapters):
            issues.append(_issue(
                "error", "divider_count", f"有 {divider_count} 个过渡页，但 chapters 有 {len(chapters)} 章",
                "每章一个过渡页，或全部不用过渡页",
            ))
        if len(chapters) > 6:
            issues.append(_issue("warn", "chapters_many", f"有 {len(chapters)} 章，偏多", "合并到 6 章以内，目录才放得下"))
    if n_pages < 5:
        issues.append(_issue("warn", "pages_few", f"只有 {n_pages} 页", "一般汇报至少 5 页（封面、目录、内容、封底）"))
    elif n_pages > 40:
        issues.append(_issue("warn", "pages_many", f"有 {n_pages} 页，偏多", "精简到 40 页以内，或拆成两份"))
    return _sort_issues(issues)


# ---- plan args / page map ----------------------------------------------------------------------------------------

def outline_plan_args(outline: dict) -> dict:
    """Planner arguments: {"topic", "mode", "scenes", "counts", "photos", "chapters"} aligned with outline pages."""
    pages = _pages(outline)
    scenes: list[str] = []
    counts: list[int | None] = []
    photos: list[int | None] = []
    for page in pages:
        scene = _page_scene(page)
        scenes.append(scene)
        if not _is_content(scene):
            counts.append(None)
            photos.append(None)
            continue
        canon = _canon(scene)
        n = len(normalize_items(page))
        counts.append(n if n >= 2 and canon not in _DATA_SCENES and canon not in _TABLE_SCENES else None)
        photos.append(len(_images(page)))
    chapters = _chapters(outline)
    mode = _str(outline.get("mode")) if isinstance(outline, dict) else ""
    return {
        "topic": _str(outline.get("topic")) if isinstance(outline, dict) else "",
        "mode": mode or "flagship_3d",
        "scenes": scenes,
        "counts": counts,
        "photos": photos,
        "chapters": chapters or None,
    }


def outline_widget_hints(outline: dict) -> dict[str, list[int | None]]:
    """Per-page structural widget requirements aligned 1-to-1 with `outline["pages"]` for exact native template slide matching."""
    pages = _pages(outline)
    charts: list[int | None] = []
    tables: list[int | None] = []
    item_counts: list[int | None] = []
    for page in pages:
        scene = _page_scene(page)
        if not _is_content(scene):
            charts.append(None)
            tables.append(None)
            item_counts.append(None)
            continue
        canon = _canon(scene)
        n_ch = len(_page_data_blocks(page))
        charts.append(n_ch if n_ch > 0 else (1 if canon in _DATA_SCENES else 0))
        tables.append(1 if (_page_table(page) is not None or canon in _TABLE_SCENES) else 0)
        n_it = len(normalize_items(page))
        item_counts.append(n_it if n_it >= 2 else None)
    return {"charts": charts, "tables": tables, "item_counts": item_counts}


def map_pages_to_slides(n_pages: int, scene_gaps: list[dict] | None) -> dict[int, int | None]:
    """Outline page -> output slide (both 1-based). Gap pages (requested_index) map to None; the rest stay
    contiguous because the assembler simply skips a page it cannot supply."""
    gaps: set[int] = set()
    for g in scene_gaps or []:
        if not isinstance(g, dict):
            continue
        try:
            gaps.add(int(g.get("requested_index")))
        except (TypeError, ValueError):
            continue
    out: dict[int, int | None] = {}
    k = 0
    for i in range(1, int(n_pages) + 1):
        if i in gaps:
            out[i] = None
        else:
            k += 1
            out[i] = k
    return out


def _norm_map(page_map: dict | None) -> dict[int, int | None]:
    out: dict[int, int | None] = {}
    for k, v in (page_map or {}).items():
        try:
            pk = int(k)
        except (TypeError, ValueError):
            continue
        if v is None:
            out[pk] = None
            continue
        try:
            out[pk] = int(v)
        except (TypeError, ValueError):
            out[pk] = None
    return out


# ---- check_scaffold ----------------------------------------------------------------------------------------------

def _parse_tag(val: Any) -> dict | None:
    """Spec slot tag "[页眉主标题 48pt | 1行<=4字] 示例" -> {"role", "pt", "cap", "caps"}; a list value (one tag per
    paragraph) sums the line caps."""
    if isinstance(val, list):
        parts = [p for p in (_parse_tag(x) for x in val) if p]
        if not parts:
            return None
        return {
            "role": parts[0]["role"], "pt": parts[0]["pt"],
            "cap": sum(p["cap"] for p in parts), "caps": [p["cap"] for p in parts],
        }
    if not isinstance(val, str):
        return None
    m = _TAG_RE.match(val)
    if not m:
        return None
    segs = [s.strip() for s in m.group(1).split("|")]
    head = segs[0] if segs else ""
    rm = re.match(r"[^\s\d\-]+", head)
    pm = re.search(r"(\d+(?:\.\d+)?)\s*pt", head)
    cap = None
    for s in reversed(segs[1:]):
        cm = re.search(r"<=\s*(\d+)\s*字", s)
        if cm:
            cap = int(cm.group(1))
            break
    if cap is None:
        return None
    return {"role": rm.group(0) if rm else "", "pt": float(pm.group(1)) if pm else None, "cap": cap, "caps": [cap]}


def _title_cap(spec_slide: dict, role_label: str) -> int | None:
    cands = [t for t in (_parse_tag(v) for v in (spec_slide.get("slots") or {}).values()) if t and t["role"] == role_label]
    if not cands:
        return None
    max_pt = max((t["pt"] or 0.0) for t in cands)
    main = [t for t in cands if t["pt"] is None or max_pt <= 0.0 or t["pt"] >= 0.75 * max_pt]
    return max(t["cap"] for t in main or cands)


def _body_cap(spec_slide: dict) -> int | None:
    caps: list[int] = []
    for v in (spec_slide.get("slots") or {}).values():
        t = _parse_tag(v)
        if t and t["role"] == "正文内容":
            caps.extend(t["caps"])
    if not caps:
        return None
    cnt = Counter(caps)
    best = max(cnt.values())
    return max(c for c, n in cnt.items() if n == best)


def check_scaffold(
    outline: dict,
    contract: dict,
    spec_tpl: dict,
    page_map: dict[int, int | None],
) -> list[dict]:
    """Template pages vs outline pages: dropped pages, parallel slots, photo slots, charts, tables, text caps."""
    issues: list[dict] = []
    pmap = _norm_map(page_map)
    c_slides: dict[int, dict] = {}
    for s in (contract or {}).get("slides") or []:
        try:
            c_slides[int(s.get("slide"))] = s
        except (TypeError, ValueError):
            continue
    s_slides = (spec_tpl or {}).get("slides") or {}
    planned: dict[int, str] = {}
    for it in (contract or {}).get("slide_scenes") or []:
        try:
            planned[int(it.get("slide"))] = _str(it.get("target_scene"))
        except (TypeError, ValueError, AttributeError):
            continue
    parallel_count = _bank_refs()[2]
    chapters = _chapters(outline)
    dividers: list[tuple[int, int, str, dict]] = []
    for i, page in enumerate(_pages(outline), start=1):
        if not isinstance(page, dict) or i not in pmap:
            continue
        scene = _page_scene(page)
        lab = _page_label(i, scene)
        slide = pmap[i]
        if slide is None:
            issues.append(_issue(
                "error", "page_dropped", f"{lab}：模板没有合适的「{scene}」页，这页被跳过了",
                "换模板（--anchor-query）或改页型", page=i,
            ))
            continue
        c_sl = c_slides.get(slide)
        s_sl = s_slides.get(str(slide)) if isinstance(s_slides, dict) else None
        if c_sl is None and not isinstance(s_sl, dict):
            continue
        c_sl = c_sl or {}
        s_sl = s_sl if isinstance(s_sl, dict) else {}
        where = f"{lab}→第{slide}张幻灯片"
        tgt = planned.get(slide, "")
        if tgt and scene and tgt != scene and _canon(tgt) != _canon(scene):
            # Every later check would compare the wrong pages: say so first.
            issues.append(_issue(
                "warn", "page_map_mismatch", f"{where}：这张幻灯片是按「{tgt}」排的，大纲这页是「{scene}」，页码对应可能错位",
                "用大纲重新 assemble（不要另加 --scenes），或检查 scene_gaps", page=i, slide=slide,
            ))

        if scene == "toc":
            de = s_sl.get("drop_entries")
            extra = de.get("extra") if isinstance(de, dict) else None
            if isinstance(extra, list) and extra:
                n_ch = len(_chapters(outline))
                issues.append(_issue(
                    "warn", "toc_needs_clone",
                    f"{where}：模板目录只有 {max(0, n_ch - len(extra))} 项，大纲有 {n_ch} 章，要复制 {len(extra)} 项补齐",
                    "填好 drop_entries.extra；rewrite 报 toc_clone_skipped（放不下）时合并章节，或 swap-slide 换目录项更多的目录页",
                    page=i, slide=slide,
                ))
            continue
        if scene == "section_divider":
            if slide in c_slides:
                dividers.append((i, slide, lab, c_sl))
            continue
        if scene == "cover":
            title = _str(page.get("title"))
            cap = _title_cap(s_sl, "封面主标题")
            if title and cap and text_units(title) > cap:
                issues.append(_issue(
                    "warn", "title_over_cap", f"{where}：封面标题 {_fmt_units(text_units(title))} 字，标题位最多 {cap} 字",
                    "缩短封面标题（长主题放副标题），或换封面", page=i, slide=slide,
                ))
            continue
        if not _is_content(scene):
            continue

        items = normalize_items(page)
        want = len(items)
        have = int(parallel_count(c_sl.get("slots") or []) or 0)
        if have >= 2 and want >= 2 and have != want:
            if have > want:
                issues.append(_issue(
                    "warn", "slots_extra", f"{where}：模板有 {have} 个并列位，大纲只有 {want} 条",
                    f"多出 {have - want} 个并列位：填完后把多余的放进 hide_slots，或 swap-slide 换一页", page=i, slide=slide,
                ))
            else:
                issues.append(_issue(
                    "warn", "slots_short", f"{where}：模板只有 {have} 个并列位，大纲有 {want} 条",
                    f"少 {want - have} 个位置：合并要点、拆页或换页", page=i, slide=slide,
                ))

        pics = s_sl.get("pics") if isinstance(s_sl.get("pics"), dict) else {}
        n_slots, n_imgs = len(pics), len(_images(page))
        if n_slots > n_imgs:
            idxs = "、".join(sorted(pics, key=lambda x: int(x) if str(x).isdigit() else 0)[n_imgs:])
            issues.append(_issue(
                "warn", "photo_slots_extra", f"{where}：有 {n_slots} 个图片位，大纲只给了 {n_imgs} 张图",
                f"{n_slots - n_imgs} 个图片位没有图：补图或把序号（{idxs}）加入 hide_pics", page=i, slide=slide,
            ))
        elif n_imgs > n_slots:
            issues.append(_issue(
                "warn", "photo_slots_short", f"{where}：只有 {n_slots} 个图片位，大纲给了 {n_imgs} 张图",
                "多的图放不进：换页或删图", page=i, slide=slide,
            ))

        data = _page_data(page)
        n_blocks = len(_page_data_blocks(page))
        real_charts = [ch for ch in c_sl.get("charts") or [] if isinstance(ch, dict) and not ch.get("is_decorative")]
        real_charts.sort(key=lambda ch: int(ch.get("chart_idx", 0) or 0))
        n_ch = len(real_charts)
        if n_ch >= 1 and data is None:
            idxs = "、".join(str(ch.get("chart_idx", k)) for k, ch in enumerate(real_charts))
            issues.append(_issue(
                "error", "chart_without_data", f"{where}：模板页有 {n_ch} 个图表，大纲这页没有 data",
                f"图表数字必须来自大纲：在大纲补 data，或把图表序号（{idxs}）写进本页 hide_charts，或换页",
                page=i, slide=slide,
            ))
        elif data is not None and n_ch == 0:
            issues.append(_issue(
                "warn", "data_without_chart", f"{where}：大纲有 data，模板页没有图表",
                "swap-slide 换一张带图表的页，或把数据写成要点 / 表格（数字必须出现在页面上）", page=i, slide=slide,
            ))
        elif data is not None and n_ch > n_blocks:
            idxs = "、".join(str(ch.get("chart_idx", k)) for k, ch in enumerate(real_charts[n_blocks:], start=n_blocks))
            issues.append(_issue(
                "warn", "charts_extra", f"{where}：模板页有 {n_ch} 个图表，大纲只有 {n_blocks} 组 data",
                f"大纲 data 写成列表、每个图表一组（[{{第1个图表}}, {{第2个图表}}]），或把多的图表（序号 {idxs}）"
                "写进本页 hide_charts，或换页；留着的图表数字也必须来自大纲",
                page=i, slide=slide,
            ))
        elif data is not None and n_blocks > n_ch:
            issues.append(_issue(
                "warn", "data_blocks_extra", f"{where}：大纲给了 {n_blocks} 组 data，模板页只有 {n_ch} 个图表",
                f"swap-slide 换一张有 {n_blocks} 个图表的页，或把多出的那组数字写进正文 / 表格", page=i, slide=slide,
            ))

        table = _page_table(page)
        tpl_tables = [t for t in c_sl.get("tables") or [] if isinstance(t, dict)]
        if table is not None and tpl_tables:
            t_rows = len(table.get("rows") or []) + 1
            t_cols = len(table.get("columns") or [])
            sh_pt = float(((contract or {}).get("slide_size_pt") or [960.0, 540.0])[1])

            def _row_room(t: dict) -> int:
                # rewrite adds rows (copies of the template's own rows) while each stays >= 19pt tall, at most 14.
                bx = t.get("box_pt") or []
                n_t = int(t.get("rows") or 0)
                if len(bx) != 4:
                    return n_t
                return max(n_t, min(14, int((sh_pt - 24.0 - float(bx[1])) // 19.0)))

            fits = [
                t for t in tpl_tables
                if t_rows <= _row_room(t) and t_cols <= int(t.get("cols") or 0)
                and t_rows * 2 >= int(t.get("rows") or 0)
            ]
            if not fits:
                tt = tpl_tables[0]
                issues.append(_issue(
                    "warn", "table_shape",
                    f"{where}：大纲表格 {t_rows}行×{t_cols}列（含表头），模板表格 {tt.get('rows')}行×{tt.get('cols')}列"
                    f"（最多能加到 {_row_room(tt)} 行）",
                    "调整表格行列（多余行列自动裁掉；行不够时自动加行，但每行至少 19pt 高，放不下的行要拆到下一页），或换页",
                    page=i, slide=slide,
                ))
        elif table is None and tpl_tables:
            idxs = "、".join(str(t.get("table_idx", k)) for k, t in enumerate(tpl_tables))
            issues.append(_issue(
                "warn", "table_without_content", f"{where}：模板页有表格，大纲这页没有 table",
                f"在大纲补 table，或把表格序号（{idxs}）写进本页 hide_tables，或换页；否则模板示例表格会留在页面上",
                page=i, slide=slide,
            ))

        title = _str(page.get("title"))
        cap = _title_cap(s_sl, "页眉主标题")
        if title and cap and text_units(title) > cap:
            issues.append(_issue(
                "warn", "title_over_cap", f"{where}：标题 {_fmt_units(text_units(title))} 字，标题位最多 {cap} 字",
                f"标题位写不超过 {cap} 字、取自大纲标题的短标题（按顺序截取关键词）；完整的一句话结论按本页 _title_plan 放："
                "写进 headline_slot，没有 headline_slot 就在 rewrite_spec 本页写 \"headline\": \"完整结论\"（引擎放进页眉下方空白条）；"
                "或缩短大纲标题（页数不变不用重新 assemble，rewrite 会读最新大纲），或换一张标题位更长的页",
                page=i, slide=slide,
            ))

        bcap = _body_cap(s_sl)
        if bcap:
            over = [str(k) for k, it in enumerate(items, start=1) if it["body"] and text_units(it["body"]) > bcap * 1.2]
            if over:
                issues.append(_issue(
                    "warn", "body_over_cap", f"{where}：第{'、'.join(over)}条说明超过正文位容量（约 {bcap} 字）",
                    "精简这些说明，或换正文位更大的页", page=i, slide=slide,
                ))

    # Divider pages of one deck must look alike: some with a chapter-number slot and some without is the
    # "chapter 1 numbered, chapter 3 not" drift. Catch it before any copy is written.
    numbered = {i: _slot_has_chapter_mark(c_sl, chapters) for i, _s, _l, c_sl in dividers}
    if len(dividers) >= 2 and any(numbered.values()) and not all(numbered.values()):
        with_no = "、".join(f"第{s}张" for i, s, _l, _c in dividers if numbered[i])
        for i, slide, lab, _c in dividers:
            if not numbered[i]:
                issues.append(_issue(
                    "warn", "divider_style_mismatch",
                    f"{lab}→第{slide}张幻灯片：这张过渡页没有章节号位，其他过渡页（{with_no}）有",
                    f"swap-slide --slide {slide} --scene section_divider 换一张带章节号的同款过渡页，"
                    "否则成品检查会报 divider_number_missing",
                    page=i, slide=slide,
                ))
    issues.extend(_reused_template_pages(contract, pmap))
    return _sort_issues(issues)


_STRUCTURE_SCENES = frozenset({"cover", "toc", "section_divider", "closing"})


def _reused_template_pages(contract: dict, pmap: dict[int, int | None]) -> list[dict]:
    """Two content slides cut from the same template page (deck + page): the same layout twice in a row of pages.

    Happens when a swap lands on a page another slide already uses (outline images changed the plan, then
    swap-slide picked that page again). Structural pages (cover / TOC / divider / closing) may repeat by design."""
    page_of: dict[int, int] = {s: p for p, s in pmap.items() if s is not None}
    by_src: dict[tuple[str, int], list[int]] = {}
    scene_of: dict[int, str] = {}
    for it in (contract or {}).get("slide_scenes") or []:
        if not isinstance(it, dict) or _str(it.get("target_scene")) in _STRUCTURE_SCENES:
            continue
        try:
            s_no, orig_p = int(it.get("slide")), int(it.get("orig_p"))
        except (TypeError, ValueError):
            continue
        scene_of[s_no] = _str(it.get("target_scene"))
        by_src.setdefault((_str(it.get("deck_name")), orig_p), []).append(s_no)
    out: list[dict] = []
    for (deck, orig_p), slides in sorted(by_src.items(), key=lambda kv: kv[1][0]):
        if len(slides) < 2:
            continue
        first, rest = slides[0], slides[1:]
        for s_no in rest:
            out.append(_issue(
                "warn", "template_page_reused",
                f"第{s_no}张幻灯片和第{first}张用的是同一张模板页（{deck} P{orig_p}），两页版式一模一样",
                f"openppt swap-slide work/assembled.pptx --contract work/contract.json --spec-template "
                f"work/spec_template.json --slide {s_no} --scene {scene_of.get(s_no) or 'general_layout'} "
                f"给第{s_no}张换一张没用过的版式（换完按新的 spec_template 填这页）",
                page=page_of.get(s_no), slide=s_no,
            ))
    return out


# ---- annotate / embed --------------------------------------------------------------------------------------------

def _resolved_images(page: dict, base: str | Path | None) -> list[str]:
    return [str(_resolve_path(p, base)) for p in _images(page) if isinstance(p, str) and p.strip()]


def annotate_spec_template(
    spec_tpl: dict,
    outline: dict,
    page_map: dict[int, int | None],
    *,
    base_dir: str | Path | None = None,
) -> None:
    """Put each outline page next to its slide: spec["slides"][slide]["_outline"] (a note the rewriter ignores)."""
    slides = (spec_tpl or {}).get("slides")
    if not isinstance(slides, dict):
        return
    pmap = _norm_map(page_map)
    base = _base_of(outline, base_dir)
    chapters = _chapters(outline)
    for i, page in enumerate(_pages(outline), start=1):
        if not isinstance(page, dict):
            continue
        slide = pmap.get(i)
        if slide is None or not isinstance(slides.get(str(slide)), dict):
            continue
        scene = _page_scene(page)
        _present, ch_no = _chapter_no(page.get("chapter"), chapters)
        note: dict[str, Any] = {
            "page": i,
            "scene": scene,
            "chapter": ch_no,
            "chapter_name": chapters[ch_no - 1] if ch_no else None,
            "title": _str(page.get("title")),
            "items": normalize_items(page),
            "images": _resolved_images(page, base),
            "data": copy.deepcopy(_page_data(page)),
            "table": copy.deepcopy(_page_table(page)),
            "fill_rule": _FILL_RULES.get(scene, _CONTENT_FILL_RULE),
        }
        if _str(page.get("subtitle")):
            note["subtitle"] = _str(page.get("subtitle"))
        if _str(page.get("takeaway")):
            note["takeaway"] = _str(page.get("takeaway"))
            note["fill_rule"] = note["fill_rule"] + "；底部结论条槽位（如有）填 takeaway"
        blocks = _page_data_blocks(page)
        if len(blocks) > 1:
            # Several charts on one slide: block k goes to the k-th chart (by chart_idx) of the spec's `charts`.
            note["data_blocks"] = copy.deepcopy(blocks)
            ch_keys = sorted((str(k) for k in (slides[str(slide)].get("charts") or {})), key=lambda k: int(k) if k.isdigit() else 0)
            note["chart_data_map"] = {k: n for n, k in enumerate(ch_keys[: len(blocks)], start=1)}
            note["chart_rule"] = (
                "本页大纲有多组 data：charts 里第 k 个图表（按序号从小到大）填 data_blocks 第 k 组；"
                "每组的 title / unit 按 _chart_guide 放（图表自带标题就写进 charts.i.title，否则写进它上方的文字槽）"
            )
        if scene == "toc":
            note["chapters"] = list(chapters)
        slides[str(slide)]["_outline"] = note


def embed_outline(
    contract: dict,
    outline: dict,
    page_map: dict[int, int | None],
    outline_path: str | Path | None,
) -> None:
    """Store the outline (images resolved, JSON-safe) and the page -> slide map in contract["outline"]."""
    base = _base_of(outline) or (Path(outline_path).resolve().parent if outline_path else None)
    pages_out: list[Any] = []
    for page in _pages(outline):
        p = copy.deepcopy(page)
        if isinstance(p, dict) and "images" in p:
            # `images` and `figures` resolved separately (each picture once: `_images` reads both lists).
            p["images"] = [str(_resolve_path(x, base)) for x in _as_list(page.get("images")) if isinstance(x, str) and x.strip()]
        if isinstance(p, dict) and "figures" in p:
            p["figures"] = [
                ({**f, "src": str(_resolve_path(str(f.get("src") or f.get("path")), base))}
                 if isinstance(f, dict) and (f.get("src") or f.get("path")) else
                 (str(_resolve_path(f, base)) if isinstance(f, str) and f.strip() else f))
                for f in _as_list(page.get("figures"))
            ]
        pages_out.append(p)
    pmap = _norm_map(page_map)
    block = {
        "path": str(Path(outline_path).resolve()) if outline_path else None,
        "topic": _str(outline.get("topic")),
        "mode": _str(outline.get("mode")) or _str(contract.get("mode")) or "flagship_3d",
        "genre": _str(outline.get("genre")) or None,
        "chapters": _chapters(outline),
        "page_map": {str(k): v for k, v in sorted(pmap.items())},
        "pages": pages_out,
    }
    contract["outline"] = json.loads(json.dumps(block, ensure_ascii=False, default=str))


# ---- check_deck_against_outline ----------------------------------------------------------------------------------

def _norm_text(s: str) -> str:
    t = unicodedata.normalize("NFKC", str(s or "")).lower()
    return "".join(ch for ch in t if not ch.isspace() and unicodedata.category(ch)[0] not in ("P", "Z", "C"))


def _bigrams(s: str) -> set[str]:
    return {s[k:k + 2] for k in range(len(s) - 1)}


def _is_subsequence(short: str, long: str) -> bool:
    it = iter(long)
    return all(ch in it for ch in short)


def _found(needle: str, hay: str, paras: list[str] | None = None) -> bool:
    """Containment or character-bigram recall >= 0.6 (strings of <= 2 chars: containment only). A slide line that
    is a clearly shortened form of the needle (its characters in order, >= 40 % of it) also counts."""
    n = _norm_text(needle)
    if not n:
        return True
    if n in hay:
        return True
    if len(n) <= 2:
        return False
    nb = _bigrams(n)
    if nb and len(nb & _bigrams(hay)) / len(nb) >= 0.6:
        return True
    need = max(3, math.ceil(0.4 * len(n)))
    return any(len(p) >= need and len(p) < len(n) and _is_subsequence(p, n) for p in paras or [])


def _hidden(el: Any) -> bool:
    for nv in el:
        tag = str(nv.tag)
        if tag.endswith("Pr") and tag.startswith(_P + "nv"):
            c = nv.find(_P + "cNvPr")
            return c is not None and str(c.get("hidden") or "").lower() in ("1", "true")
    return False


_TITLE_PH_TYPES = frozenset({"title", "ctrTitle"})
_CONTENT_TITLE_ROLES = frozenset({"slide_title"})
_COVER_TITLE_ROLES = frozenset({"cover_title", "slide_title", "closing_title"})
_HEADER_BAND = 0.25  # shapes starting in the top quarter of the slide are heading candidates
_FOOTER_BAND = 0.9  # shapes starting below 90 % of the slide height are footers (page numbers, dates)
_EMU_PER_PT = 12700.0
_DECO_CHART_PT = (75.0, 60.0)  # chart frames narrower / lower than this are decoration (slot_contract's rule)

# A chapter mark on a divider: "01", "PART 02", "第三章", "一、研究背景", "壹". The mark is the whole text, or is
# followed by a separator or a chapter name ("一种方法" / "3.5亿" are not marks).
_MARK_RE = re.compile(
    r"^(?P<pre>part|chapter|section|第)?\s*[.:：\-—]?\s*"
    r"(?P<num>\d{1,2}|[一二三四五六七八九十]{1,3}|[壹贰叁肆伍陆柒捌玖拾])"
    r"\s*(?P<post>章|部分|篇|节)?(?P<rest>.*)$",
    re.IGNORECASE | re.DOTALL,
)
_MARK_SEP_RE = re.compile(r"^[\s、.:：|/\-—]+(?!\d)")
_CN_DIGITS = {c: k for k, c in enumerate("一二三四五六七八九", start=1)}
_CN_FORMAL = {c: k for k, c in enumerate("壹贰叁肆伍陆柒捌玖拾", start=1)}


def _mark_int(tok: str) -> int | None:
    if tok.isdigit():
        return int(tok)
    if tok in _CN_FORMAL:
        return _CN_FORMAL[tok]
    if tok == "十":
        return 10
    if len(tok) == 1:
        return _CN_DIGITS.get(tok)
    if len(tok) == 2 and tok[0] == "十":
        d = _CN_DIGITS.get(tok[1])
        return 10 + d if d else None
    if len(tok) in (2, 3) and tok[1] == "十":
        hi = _CN_DIGITS.get(tok[0])
        lo = _CN_DIGITS.get(tok[2]) if len(tok) == 3 else 0
        return hi * 10 + lo if hi and lo is not None else None
    return None


def _chapter_marks(texts: list[str], chapters: list[str]) -> list[tuple[int, str, str]]:
    """Chapter numbers shown in these texts: [(number, style, text)]."""
    names = [n for n in (_norm_text(c) for c in chapters) if n]
    out: list[tuple[int, str, str]] = []
    for raw in texts:
        t = re.sub(r"\s+", " ", str(raw or "")).strip()
        m = _MARK_RE.match(t) if t else None
        if not m:
            continue
        num = m.group("num")
        n = _mark_int(num)
        if not n:
            continue
        full = _norm_text(t)
        if any(full.startswith(c) for c in names):
            continue  # the "number" is the first character of a chapter name ("三维重建方法")
        rest_raw = m.group("rest")
        rest = _norm_text(rest_raw)
        if rest and not _MARK_SEP_RE.match(rest_raw) and not any(_found(c, rest, [rest]) for c in names):
            continue
        kind = "cnf" if num in _CN_FORMAL else ("cn" if not num.isdigit() else ("dd" if len(num) == 2 else "d"))
        out.append((n, f"{(m.group('pre') or '').lower()}|{kind}|{m.group('post') or ''}", t[:16]))
    return out


def _slot_has_chapter_mark(c_slide: dict, chapters: list[str]) -> bool:
    for s in (c_slide or {}).get("slots") or []:
        if not isinstance(s, dict):
            continue
        if s.get("role_hint") == "section_num" or _chapter_marks([str(s.get("text") or "")], chapters):
            return True
    return False


def _slide_size_pt(pkg: Any) -> tuple[float, float]:
    try:
        sz = pkg.xml("ppt/presentation.xml").find(f"{_P}sldSz")
        return float(sz.get("cx")) / _EMU_PER_PT, float(sz.get("cy")) / _EMU_PER_PT
    except Exception:
        return 720.0, 540.0


def _xfrm(el: Any) -> Any:
    if el.tag == _P + "grpSp":
        return el.find(f"{_P}grpSpPr/{_A}xfrm")
    if el.tag == _P + "graphicFrame":
        return el.find(f"{_P}xfrm")
    return el.find(f"{_P}spPr/{_A}xfrm")


def _pt(node: Any, attr: str) -> float:
    try:
        return float(node.get(attr) or 0) / _EMU_PER_PT
    except (TypeError, ValueError):
        return 0.0


def _para_text(p: Any) -> str:
    # Field text (slide number, date) is not content.
    return "".join(t.text or "" for t in p.iter(_A + "t") if t.getparent() is None or t.getparent().tag != _A + "fld")


def _read_slide(pkg: Any, part: str) -> tuple[list[dict], list[dict]]:
    """Visible text shapes [{raw, norm, joined, box, sz, title_ph, cells}] and chart frames [{part, box}] of a
    slide, groups and tables included. Boxes are slide coordinates in pt (None when the position is inherited)."""
    root = pkg.xml(part)
    shapes: list[dict] = []
    frames: list[tuple[str, Any]] = []

    def walk(node: Any, tx: float, ty: float, sx: float, sy: float) -> None:
        for el in node:
            tag = str(el.tag)
            if tag.endswith("}AlternateContent"):
                choice = next((c for c in el if str(c.tag).endswith(("}Choice", "}Fallback"))), None)
                if choice is not None:
                    walk(choice, tx, ty, sx, sy)
                continue
            if not tag.startswith(_P) or _hidden(el):
                continue
            xf = _xfrm(el)
            off = xf.find(_A + "off") if xf is not None else None
            ext = xf.find(_A + "ext") if xf is not None else None
            box = None
            if off is not None and ext is not None:
                box = (tx + _pt(off, "x") * sx, ty + _pt(off, "y") * sy, _pt(ext, "cx") * sx, _pt(ext, "cy") * sy)
            if tag == _P + "grpSp":
                ntx, nty, nsx, nsy = tx, ty, sx, sy
                ch_off = xf.find(_A + "chOff") if xf is not None else None
                ch_ext = xf.find(_A + "chExt") if xf is not None else None
                if box is not None and ch_ext is not None:
                    cw, chh = _pt(ch_ext, "cx"), _pt(ch_ext, "cy")
                    nsx = box[2] / cw if cw > 0 else sx
                    nsy = box[3] / chh if chh > 0 else sy
                    ntx = box[0] - (_pt(ch_off, "x") if ch_off is not None else 0.0) * nsx
                    nty = box[1] - (_pt(ch_off, "y") if ch_off is not None else 0.0) * nsy
                walk(el, ntx, nty, nsx, nsy)
                continue
            for ch in el.iter(_C + "chart"):
                rid = ch.get(_R + "id")
                if rid:
                    frames.append((rid, box))
            raw = [x.strip() for x in (_para_text(p) for p in el.iter(_A + "p")) if x.strip()]
            norm = [q for q in (_norm_text(x) for x in raw) if q]
            if not norm:
                continue
            szs: list[float] = []
            for r in el.iter(_A + "rPr"):
                try:
                    szs.append(float(r.get("sz")) / 100.0)
                except (TypeError, ValueError):
                    pass
            ph = el.find(f"{_P}nvSpPr/{_P}nvPr/{_P}ph")
            cells = [_norm_text("".join(_para_text(p) for p in tc.iter(_A + "p"))) for tc in el.iter(_A + "tc")]
            shapes.append({
                "raw": raw,
                "norm": norm,
                "joined": "".join(norm),
                "box": box,
                "sz": max(szs) if szs else None,
                "title_ph": ph is not None and str(ph.get("type") or "") in _TITLE_PH_TYPES,
                "cells": [c for c in cells if c],
            })

    tree = root.find(f"{_P}cSld/{_P}spTree")
    if tree is not None:
        walk(tree, 0.0, 0.0, 1.0, 1.0)
    rels = {r["id"]: r for r in pkg.relationships(part)}
    charts = [
        {"part": rels[rid]["resolved"], "box": box} for rid, box in frames
        if rid in rels and not rels[rid]["external"] and rels[rid]["resolved"] in pkg.parts
    ]
    return shapes, charts


def _reading_order(shapes: list[dict]) -> list[int]:
    """Shape indices top-to-bottom by rows, left-to-right inside a row (shapes without a box last)."""
    boxed = sorted(
        (k for k, s in enumerate(shapes) if s["box"] is not None),
        key=lambda k: shapes[k]["box"][1] + shapes[k]["box"][3] / 2,
    )
    rows: list[list[int]] = []
    row_cy = row_h = 0.0
    for k in boxed:
        b = shapes[k]["box"]
        cy = b[1] + b[3] / 2
        if rows and abs(cy - row_cy) <= max(4.0, 0.5 * row_h):
            rows[-1].append(k)
        else:
            rows.append([k])
            row_cy, row_h = cy, b[3]
    order = [k for row in rows for k in sorted(row, key=lambda j: shapes[j]["box"][0])]
    return order + [k for k, s in enumerate(shapes) if s["box"] is None]


def _fragment_runs(shapes: list[dict]) -> list[tuple[str, str, frozenset[int]]]:
    """Text split one or two characters per shape (a split-character title, a vertical title): consecutive
    fragments joined, in tree order and in reading order -> [(normalised text, raw text, member shapes)]."""
    out: list[tuple[str, str, frozenset[int]]] = []
    seen: set[tuple[int, ...]] = set()
    for order in (list(range(len(shapes))), _reading_order(shapes)):
        run: list[int] = []
        for k in order + [-1]:
            if k >= 0 and len(shapes[k]["joined"]) <= 2:
                run.append(k)
                continue
            if len(run) >= 2 and tuple(run) not in seen:
                seen.add(tuple(run))
                out.append((
                    "".join(shapes[j]["joined"] for j in run),
                    "".join("".join(shapes[j]["raw"]) for j in run),
                    frozenset(run),
                ))
            run = []
    return out


def _texts(shapes: list[dict], runs: list[tuple[str, str, frozenset[int]]], members: set[int] | None = None) -> list[str]:
    """Normalised match candidates: every paragraph, each multi-paragraph shape joined (one character per line),
    each fragment run. `members` limits them to those shapes."""
    out: list[str] = []
    for k, s in enumerate(shapes):
        if members is not None and k not in members:
            continue
        out.extend(s["norm"])
        if len(s["norm"]) > 1:
            out.append(s["joined"])
    out.extend(t for t, _raw, mem in runs if members is None or mem & members)
    return out


def _raw_texts(shapes: list[dict], runs: list[tuple[str, str, frozenset[int]]], slide_h: float) -> list[str]:
    """Raw texts above the footer band (for chapter marks): paragraphs, joined shapes and fragment runs."""
    keep = {k for k, s in enumerate(shapes) if s["box"] is None or s["box"][1] < _FOOTER_BAND * slide_h}
    out = [r for k in sorted(keep) for r in shapes[k]["raw"]]
    out += ["".join(shapes[k]["raw"]) for k in sorted(keep) if len(shapes[k]["raw"]) > 1]
    out += [raw for _t, raw, mem in runs if mem <= keep]
    return out


def _overlap(a: tuple, b: tuple) -> float:
    w = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    h = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    if w <= 0 or h <= 0:
        return 0.0
    return (w * h) / max(1e-6, min(a[2] * a[3], b[2] * b[3]))


def _title_members(shapes: list[dict], slide_h: float, c_slide: dict, roles: frozenset[str]) -> set[int]:
    """Shapes that can hold the page title: title placeholders, the header band, the largest type, and shapes on
    the contract's title slots."""
    boxes = [
        tuple(float(v) for v in s["box_pt"]) for s in (c_slide or {}).get("slots") or []
        if isinstance(s, dict) and str(s.get("role_hint") or "") in roles and len(s.get("box_pt") or []) == 4
    ]
    max_sz = max((s["sz"] for s in shapes if s["sz"]), default=0.0)
    out: set[int] = set()
    for k, s in enumerate(shapes):
        b = s["box"]
        if (
            s["title_ph"]
            or (b is not None and b[1] < _HEADER_BAND * slide_h)
            or (max_sz and s["sz"] and s["sz"] >= 0.85 * max_sz)
            or (b is not None and any(_overlap(b, tb) >= 0.3 for tb in boxes))
        ):
            out.add(k)
    return out


def _contract_title_cap(c_slide: dict, roles: frozenset[str]) -> int | None:
    """The title slot's character limit as the spec template states it (same rules as its `1行<=N字` tags)."""
    clusters = {
        str(cl.get("lead_slot_id")): cl for cl in (c_slide or {}).get("char_clusters") or []
        if isinstance(cl, dict) and cl.get("cluster_kind") == "merged_title"
    }
    cands: list[tuple[float, int]] = []
    for s in (c_slide or {}).get("slots") or []:
        if not isinstance(s, dict) or s.get("is_cluster_follower") or str(s.get("role_hint") or "") not in roles:
            continue
        try:
            mp = max(9.0, float(s.get("max_pt") or 14.0))
            cl = clusters.get(str(s.get("slot_id")))
            if cl is not None:
                k = len(cl.get("member_slot_ids") or [])
                cands.append((mp, int(cl.get("recommended_max_chars") or max(4, 2 * k))))
                continue
            bx = s.get("box_pt") or [0.0, 0.0, 120.0, 28.0]
            w, h = max(12.0, float(bx[2])), max(10.0, float(bx[3]))
            b_hi = float((s.get("budget_u") or [1.0, 8.0])[1])
        except (TypeError, ValueError, IndexError):
            continue
        phys = max(1, int((w - 6.0) / (mp * 1.06)))
        raw_b = max(1, int(round(b_hi + 0.3)))
        base = max(raw_b, min(phys, 10)) if phys >= 8 else min(raw_b, phys)
        cap = max(1, min(base, phys, 18))
        orig_n = int(round(b_hi / 1.06))
        if phys <= 3 and cap < orig_n <= phys * max(1, min(3, int(h / (mp * 1.05)))):
            cap = min(orig_n, 12)  # a giant title the template wraps keeps its own length
        cands.append((mp, cap))
    if not cands:
        return None
    top = max(m for m, _c in cands)
    return max(c for m, c in cands if m >= 0.75 * top)


def _title_found(title: str, page_hay: str, t_cands: list[str], cap: int | None) -> bool:
    """The page title is on the slide: anywhere verbatim, or in a heading position (fuzzy / shortened). When the
    heading slot is shorter than the outline title, a short heading taken from it (characters in order, or >= 2
    shared character pairs) also counts."""
    n = _norm_text(title)
    if not n or n in page_hay:
        return True
    if t_cands and _found(title, "\n".join(t_cands), t_cands):
        return True
    if cap is not None and len(n) > cap:
        nb = _bigrams(n)
        # A 2-3 character heading slot holds a 2-character phrase at best ('痛点' from '末端配送的三大痛点'): taken
        # from the title in order, it counts.
        min_sub = 2 if cap <= 3 else 3
        for p in t_cands:
            if 2 <= len(p) <= cap + 2 and ((len(p) >= min_sub and _is_subsequence(p, n)) or len(_bigrams(p) & nb) >= 2):
                return True
    return False


def _page_numbers(page: dict) -> list[float]:
    """Every number the outline page states: data values, table cells, item text."""
    nums: list[float | None] = []
    for data in _page_data_blocks(page):
        nums += [_num(v) for s in data.get("series") or [] if isinstance(s, dict) for v in s.get("values") or []]
    table = _page_table(page)
    texts: list[str] = []
    if table is not None:
        texts += [_str(c) for c in table.get("columns") or []]
        texts += [_str(c) for r in table.get("rows") or [] if isinstance(r, list) for c in r]
    texts += [it["head"] + " " + it["body"] for it in normalize_items(page)]
    for t in texts:
        nums += [_num(x) for x in _NUM_RE.findall(t.replace(",", ""))]
    return [f for f in nums if f is not None]


def _share_found(vals: list[float], pool: list[float], pct: bool) -> float:
    return sum(1 for v in vals if _value_found(v, pool, pct)) / len(vals) if vals else 1.0


def _chart_series(pkg: Any, chart_part: str) -> list[list[float]]:
    root = pkg.xml(chart_part)
    out: list[list[float]] = []
    try:  # helper series carry no outline numbers (the engine's 轨道余量 track behind a progress bar is 100 - value)
        from .rewriter.chart_fit import _HELPER_NAME_RE, ser_name
    except Exception:  # noqa: BLE001
        _HELPER_NAME_RE, ser_name = None, None
    for ser in root.iter(_C + "ser"):
        if _HELPER_NAME_RE is not None and _HELPER_NAME_RE.search(ser_name(ser) or ""):
            continue
        vals: list[float] = []
        for tag in ("val", "yVal"):
            for holder in ser.findall(_C + tag):
                for v in holder.iter(_C + "v"):
                    parent = v.getparent()
                    if parent is None or parent.tag != _C + "pt":
                        continue
                    f = _num(v.text)
                    if f is not None:
                        vals.append(f)
        out.append(vals)
    return out


def _close(a: float, b: float) -> bool:
    return abs(a - b) <= max(1e-9, 1e-6 * max(abs(a), abs(b)))


def _value_found(v: float, pool: list[float], pct: bool) -> bool:
    cands = [v, v / 100.0, v * 100.0] if pct else [v]
    return any(_close(c, p) for c in cands for p in pool)


def _sig(vals: list[float]) -> tuple[float, ...]:
    return tuple(round(x, 6) for x in vals[:8])


def check_deck_against_outline(
    pptx_path: str | Path,
    outline_block: dict,
    *,
    spec: dict | None = None,
    contract: dict | None = None,
) -> list[dict]:
    """Finished deck vs outline: every page present, cover / content titles, items, TOC / divider chapter names
    and chapter numbers, chart numbers, tables and images.

    `outline_block` is contract["outline"] (with page_map) or a bare outline (1:1 page -> slide).
    """
    if not outline_block or not _pages(outline_block):
        return []
    from .ooxml.package import Package

    pkg = Package(Path(pptx_path).read_bytes())
    slide_parts = pkg.slides()
    _slide_w, slide_h = _slide_size_pt(pkg)
    pages = _pages(outline_block)
    pm_raw = outline_block.get("page_map")
    pmap = _norm_map(pm_raw) if isinstance(pm_raw, dict) and pm_raw else {i: i for i in range(1, len(pages) + 1)}
    chapters = _chapters(outline_block)
    base = _base_of(outline_block)
    c_slides: dict[int, dict] = {}
    for s in (contract or {}).get("slides") or []:
        try:
            c_slides[int(s.get("slide"))] = s
        except (TypeError, ValueError):
            continue
    s_slides = (spec or {}).get("slides") if isinstance(spec, dict) else None

    issues: list[dict] = []
    dividers: list[dict] = []
    for i, page in enumerate(pages, start=1):
        if not isinstance(page, dict):
            continue
        scene = _page_scene(page)
        lab = _page_label(i, scene)
        slide = pmap.get(i)
        if slide is None:
            issues.append(_issue(
                "error", "page_dropped", f"{lab}在成品里没有对应的幻灯片（组装时模板没有合适的页，被跳过了）",
                "换模板（--anchor-query）或改页型后重新 assemble；这页不要了就从大纲删掉再重新 assemble", page=i,
            ))
            continue
        if not 1 <= slide <= len(slide_parts):
            issues.append(_issue(
                "error", "page_dropped", f"{lab}应在第{slide}张幻灯片，成品只有 {len(slide_parts)} 张",
                "幻灯片被删掉或页码错位：用大纲重新 assemble，或从大纲删掉这页再重新 assemble", page=i,
            ))
            continue
        where = f"{lab}→第{slide}张幻灯片"
        shapes, charts = _read_slide(pkg, slide_parts[slide - 1])
        runs = _fragment_runs(shapes)
        cands = _texts(shapes, runs)
        hay = "\n".join(cands)
        c_sl = c_slides.get(slide) or {}

        if scene == "toc":
            missing = [c for c in chapters if not _found(c, hay, cands)]
            if missing:
                issues.append(_issue(
                    "error", "toc_chapter_missing", f"{where}：目录里找不到章节「{'」「'.join(missing)}」",
                    "目录项按大纲 chapters 顺序填章节名", page=i, slide=slide,
                ))
            continue
        if scene == "section_divider":
            _present, ch_no = _chapter_no(page.get("chapter"), chapters)
            if ch_no and not _found(chapters[ch_no - 1], hay, cands):
                issues.append(_issue(
                    "error", "divider_chapter_missing", f"{where}：过渡页上找不到章节名「{chapters[ch_no - 1]}」",
                    "过渡页标题填大纲里的章节名", page=i, slide=slide,
                ))
            if ch_no:
                dividers.append({
                    "page": i, "slide": slide, "where": where, "ch": ch_no,
                    "marks": _chapter_marks(_raw_texts(shapes, runs, slide_h), chapters),
                })
            continue
        if scene == "cover":
            title = _str(page.get("title"))
            cap = _contract_title_cap(c_sl, _COVER_TITLE_ROLES) or max((len(t) for t, _r, _m in runs), default=None)
            if title and not _title_found(title, hay, cands, cap):
                issues.append(_issue(
                    "error", "title_not_used", f"{where}：封面上找不到大纲标题（大纲标题：{title}）",
                    "封面主标题按大纲 title 填写（放不下就写取自它的短标题，完整主题放副标题）", page=i, slide=slide,
                ))
            sub = _str(page.get("subtitle"))
            if sub and not _found(sub, hay, cands):
                issues.append(_issue(
                    "warn", "subtitle_not_used", f"{where}：封面上找不到大纲 subtitle（{sub}）",
                    "副标题 / 汇报人位按大纲 subtitle 填写", page=i, slide=slide,
                ))
            continue
        if scene == "closing":
            title = _str(page.get("title"))
            if title and not _found(title, hay, cands):
                issues.append(_issue(
                    "warn", "closing_title_not_used", f"{where}：封底上找不到大纲标语（{title}）",
                    "封底主标语按大纲 title 填写", page=i, slide=slide,
                ))
            continue
        if not _is_content(scene):
            continue

        # Title: in a heading position (fuzzy), or verbatim anywhere; body text alone does not count.
        title = _str(page.get("title"))
        members = _title_members(shapes, slide_h, c_sl, _CONTENT_TITLE_ROLES)
        t_cands = _texts(shapes, runs, members)
        cap = _contract_title_cap(c_sl, _CONTENT_TITLE_ROLES)
        if cap is None:
            cap = max((len(t) for t, _r, mem in runs if mem & members), default=None)
        if title and not _title_found(title, hay, t_cands, cap):
            short_rule = (
                f"标题位最多 {cap} 字：写从大纲标题里按原字序取出的 {min(cap, 2) if cap <= 3 else 3}-{cap} 字短语"
                "（不加字、不换序）；完整结论按本页 _title_plan 写进 headline_slot，没有就在 rewrite_spec 本页写 "
                "\"headline\": \"完整结论\"（或写进导语位、缩短大纲标题）；还放不下就 swap-slide"
                if cap is not None and len(_norm_text(title)) > cap
                else "页眉主标题按大纲 title 原文填写"
            )
            issues.append(_issue(
                "error", "title_not_used", f"{where}：页眉标题位找不到大纲标题（大纲标题：{title}）", short_rule,
                page=i, slide=slide,
            ))
        items = normalize_items(page)
        if len(items) >= 2:
            hit = sum(
                1 for it in items
                if (it["head"] and _found(it["head"], hay, cands)) or (it["body"] and _found(it["body"], hay, cands))
            )
            if hit == 0:
                issues.append(_issue(
                    "error", "items_not_used", f"{where}：大纲 {len(items)} 条要点在页面上一条都找不到",
                    "并列位按大纲 items 顺序填写（多余的位放进 hide_slots），不要另写内容", page=i, slide=slide,
                ))
            elif hit < math.ceil(0.5 * len(items)):
                issues.append(_issue(
                    "warn", "items_not_used", f"{where}：大纲 {len(items)} 条要点只在页面上找到 {hit} 条",
                    "并列位按大纲 items 顺序填写", page=i, slide=slide,
                ))

        # Charts: every real (non-decorative) chart shows numbers from this outline page.
        c_charts = [ch for ch in c_sl.get("charts") or [] if isinstance(ch, dict)]
        meta = {str(ch.get("chart_part")): ch for ch in c_charts if ch.get("chart_part")}

        def _deco(ch: dict) -> bool:
            m = meta.get(str(ch["part"]))
            if m is not None:
                return bool(m.get("is_decorative"))
            b = ch["box"]
            return b is not None and (b[2] < _DECO_CHART_PT[0] or b[3] < _DECO_CHART_PT[1])

        series = {ch["part"]: _chart_series(pkg, ch["part"]) for ch in charts if not _deco(ch)}
        deck_parts = {str(ch["part"]) for ch in charts}
        hidden_real = [
            ch for ch in c_charts
            if not ch.get("is_decorative") and ch.get("chart_part") and str(ch["chart_part"]) not in deck_parts
        ]
        tpl_sigs = {
            _sig([f for f in (_num(v) for v in (s.get("sample_values") or [])) if f is not None])
            for ch in c_charts if not ch.get("is_decorative")
            for s in ch.get("series") or [] if isinstance(s, dict)
        }
        tpl_sigs.discard(())

        def _stale(cp: str) -> bool:
            sers = series[cp]
            if not any(sers):
                return False
            if "chart_graft_" in str(cp) and want:
                flat_v = [v for ser in sers for v in ser]
                if flat_v and _share_found(flat_v, want, pct) >= 0.8:
                    return False
            return all(_sig(v) in tpl_sigs for v in sers if v)

        page_nums = _page_numbers(page)
        data_blocks = _page_data_blocks(page)
        pct = _blocks_unit_pct(data_blocks)
        want = [
            f for data in data_blocks for s in data.get("series") or [] if isinstance(s, dict)
            for f in (_num(v) for v in (s.get("values") or [])) if f is not None
        ]
        hide_fix = "按大纲 data 填 charts；不该出现的图表把序号写进本页 hide_charts，或换页"
        if want and series:
            pool = [v for ser in series.values() for vals in ser for v in vals]
            hit = sum(1 for v in want if _value_found(v, pool, pct))
            if hit < 0.6 * len(want):
                issues.append(_issue(
                    "error", "chart_data_mismatch", f"{where}：图表数值与大纲 data 对不上（{hit}/{len(want)} 个找到）",
                    "按大纲 data 填 charts（categories / series values）", page=i, slide=slide,
                ))
            else:
                for k, cp in enumerate(series, start=1):
                    vals = [v for ser in series[cp] for v in ser]
                    if not vals:
                        continue
                    if _stale(cp):
                        issues.append(_issue(
                            "error", "chart_template_data", f"{where}：第{k}个图表还是模板示例数据", hide_fix, page=i, slide=slide,
                        ))
                    elif _share_found(vals, page_nums, True) < 0.6:
                        issues.append(_issue(
                            "error", "chart_extra_data", f"{where}：第{k}个图表的数字不在大纲里", hide_fix, page=i, slide=slide,
                        ))
        elif want and hidden_real:
            issues.append(_issue(
                "error", "chart_hidden", f"{where}：大纲有 data，模板图表却被隐藏了",
                "按大纲 data 填 charts，不要把图表放进 hide_charts；图表类型不合适就 swap-slide 换页", page=i, slide=slide,
            ))
        elif want:
            pool = [f for s in shapes for p in s["raw"] for f in (_num(x) for x in _NUM_RE.findall(p.replace(",", ""))) if f is not None]
            hit = sum(1 for v in want if _value_found(v, pool, pct))
            has_data_figure = bool(page.get("figures")) and len(pics) > 0
            min_hit = 1 if has_data_figure else math.ceil(0.6 * len(want))
            if hit < min_hit:
                issues.append(_issue(
                    "error", "chart_data_mismatch",
                    f"{where}：页面没有图表，大纲 data 的数字也没写在页面上（{hit}/{len(want)} 个找到）",
                    "swap-slide 换带图表的页，或把 data 的数字写进正文 / 表格", page=i, slide=slide,
                ))
        else:
            for k, cp in enumerate(series, start=1):
                vals = [v for ser in series[cp] for v in ser]
                if not vals:
                    continue
                if _stale(cp):
                    issues.append(_issue(
                        "error", "chart_template_data", f"{where}：图表还是模板示例数据",
                        "在大纲给这页补 data 并填进 charts，或把图表序号写进本页 hide_charts，或换页", page=i, slide=slide,
                    ))
                elif not page_nums or _share_found(vals, page_nums, True) < 0.6:
                    issues.append(_issue(
                        "error", "chart_without_outline_data", f"{where}：第{k}个图表的数字不是大纲给的（大纲这页没有 data）",
                        "图表数字必须来自大纲：在大纲补 data 并填进 charts，或把图表序号写进本页 hide_charts，或换页",
                        page=i, slide=slide,
                    ))

        # Table: header and cells from the outline table.
        table = _page_table(page)
        if table is not None:
            raw_cells = list(table.get("columns") or []) + [
                c for r in table.get("rows") or [] if isinstance(r, list) for c in r
            ]
            want_cells = [c for c in (_norm_text(_str(x)) for x in raw_cells) if c]
            if want_cells:
                pool_t = [q for s in shapes for q in s["norm"]] + [c for s in shapes for c in s["cells"]]
                hit = sum(1 for c in want_cells if any((c == q) if len(c) <= 1 else (c in q) for q in pool_t))
                if hit < 0.6 * len(want_cells):
                    issues.append(_issue(
                        "error", "table_data_mismatch",
                        f"{where}：表格内容与大纲 table 对不上（{hit}/{len(want_cells)} 格找到）",
                        "按大纲 table 填 tables 的 cells（第一行 columns，其余每行 rows），或换带表格的页", page=i, slide=slide,
                    ))

        # Images (spec given): outline images used, no images from outside the outline.
        if isinstance(s_slides, dict):
            s_sl = s_slides.get(str(slide))
            s_sl = s_sl if isinstance(s_sl, dict) else {}
            raw_pics = s_sl.get("pics") or s_sl.get("pictures") or {}
            hide_raw = s_sl.get("hide_pics")
            hidden = {str(x) for x in hide_raw} if isinstance(hide_raw, list) else set()
            entries = list(raw_pics.items()) if isinstance(raw_pics, dict) else []
            srcs: list[tuple[str, str]] = []
            for key, v in entries:
                src = _str(v.get("src")) if isinstance(v, dict) else _str(v)
                if str(key) not in hidden and src and not src.startswith("<"):
                    srcs.append((str(key), src))
            want_imgs = _resolved_images(page, base)
            used_full = {os.path.normcase(os.path.abspath(s)) for _k, s in srcs}
            used_base = {os.path.basename(s).lower() for _k, s in srcs}
            unused = [
                p for p in want_imgs
                if os.path.normcase(p) not in used_full and os.path.basename(p).lower() not in used_base
            ]
            if unused:
                issues.append(_issue(
                    "warn", "image_not_used", f"{where}：大纲图片没用上：{'、'.join(os.path.basename(p) for p in unused)}",
                    "把这些图片路径填进本页 pics 的 src", page=i, slide=slide,
                ))
            want_full = {os.path.normcase(p) for p in want_imgs}
            want_base = {os.path.basename(p).lower() for p in want_imgs}
            foreign = [
                (k, s) for k, s in srcs
                if os.path.normcase(os.path.abspath(s)) not in want_full and os.path.basename(s).lower() not in want_base
            ]
            if foreign:
                fig_json = json.dumps(
                    [{"src": s, "from": "<用什么数据/材料画的>"} for _k, s in foreign], ensure_ascii=False
                )
                issues.append(_issue(
                    "warn", "image_not_in_outline",
                    f"{where}：图片位 {'、'.join(k for k, _s in foreign)} 用了大纲以外的图："
                    f"{'、'.join(os.path.basename(s) for _k, s in foreign)}",
                    f"在大纲第 {i} 页声明这些图再重跑：自己画的图（matplotlib 图表、流程图、示意图，用大纲数据或用户材料）"
                    f"写进 \"figures\": {fig_json}；照片、AI 生成或网上检索的图写进 \"images\"（要先经用户同意）；"
                    "不用的图就把序号放进 hide_pics",
                    page=i, slide=slide,
                ))

    # Divider chapter numbers: once one divider shows its number, every divider shows its own, in one style.
    marked = [d for d in dividers if d["marks"]]
    if marked:
        example = marked[0]["marks"][0][2]
        for d in dividers:
            nums = {n for n, _s, _t in d["marks"]}
            if not d["marks"]:
                if len(dividers) >= 2:
                    issues.append(_issue(
                        "error", "divider_number_missing", f"{d['where']}：过渡页没有章节号，其他过渡页有（如「{example}」）",
                        f"章节号位填第{d['ch']}章的编号，写法和其他过渡页一致；模板这页没有编号位就 swap-slide 换一张带编号的同款过渡页",
                        page=d["page"], slide=d["slide"],
                    ))
            elif d["ch"] not in nums:
                issues.append(_issue(
                    "error", "divider_number_wrong",
                    f"{d['where']}：过渡页章节号是「{d['marks'][0][2]}」，按大纲这是第{d['ch']}章",
                    f"改成第{d['ch']}章的编号（与其他过渡页同一写法）", page=d["page"], slide=d["slide"],
                ))
        own = {
            d["page"]: next((m for m in d["marks"] if m[0] == d["ch"]), d["marks"][0]) for d in marked
        }
        styles = Counter(m[1] for m in own.values())
        if len(styles) > 1:
            major = styles.most_common(1)[0][0]
            for d in marked:
                if own[d["page"]][1] != major:
                    issues.append(_issue(
                        "warn", "divider_number_style", f"{d['where']}：章节号写法「{own[d['page']][2]}」和其他过渡页不一样",
                        "全部过渡页用同一种编号写法（如都写 01、02，或都写 第一章、第二章）", page=d["page"], slide=d["slide"],
                    ))
    return _sort_issues(issues)


def summarize_issues(issues: list[dict]) -> dict:
    """{"ok": no errors, "errors": n, "warnings": n, "issues": [...]}."""
    lst = list(issues or [])
    n_err = sum(1 for x in lst if x.get("level") == "error")
    n_warn = sum(1 for x in lst if x.get("level") == "warn")
    return {"ok": n_err == 0, "errors": n_err, "warnings": n_warn, "issues": lst}

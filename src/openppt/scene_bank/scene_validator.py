"""Scene-structure verification & single-slide OOXML hot-swap engine.

Eliminates blind tag-only slide selection ('comparison_table' pulling a cover/divider page)
and enables 1-command single-slide replacement (`openppt swap-slide`) during visual QA.
"""
from __future__ import annotations

from collections import Counter
import io
import json
import math
import os
import time
from pathlib import Path
import re
import shutil
import tempfile
from typing import Any, Sequence
import zipfile
import zlib

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..assembler import (
    align_donor_slides_to_anchor_hue,
    auto_build_harmonize_spec,
    compose_pure_ooxml,
    harmonize_assembled_shell,
)
from ..errors import VaultError
from ..ooxml.package import A_NS, C_NS, P_NS, R_NS
from ..palettes import apply_color_transforms, composite_over_hex, get_palette, wcag_contrast
from ..rewriter.slot_contract import (
    _iter_tree_world,
    _rels_path,
    _resolve_rel,
    _slide_paths_and_size,
    build_spec_template,
    cjk_units,
    extract_slot_contract,
)
from ..visuals import compile_visual_constraints
from .donor_style import structure_donor_verdict
from .flagship_catalog import STRUCT_ROLES as _CATALOG_STRUCT_ROLES, apply_flagship_catalog
_CLOSING_HDR_RE = re.compile(
    r"(?:^(?:感谢|衷心感谢|诚挚感谢|致谢|谢谢|敬请|欢迎(?:各位)?(?:老师|专家)?(?:批评|指导)|汇报完毕|报告完毕|THANK\s*YOU|THANKS|Q\s*&\s*A)"
    r"|(?:感谢聆听|感谢观看|衷心感谢|感谢(?:各位)?(?:专家|老师|评委|领导)|敬请(?:各位)?(?:专家|老师|评委)?(?:批评)?指正|谢谢观看|欢迎各位老师指导))",
    re.IGNORECASE,
)
_CLOSING_DISQUALIFY_HDR_RE = re.compile(
    r"(项目过程成果|论文成果|团队创新成果|经费预算|预算详情|参考文献（|^参考文献$)",
    re.IGNORECASE,
)
_BACK_MATTER_RE = re.compile(
    r"(^\s*(?:\d+(?:\.\d+)*\s*)?(?:参考文献|主要参考文献|引用文献|致\s*谢|REFERENCES?|BIBLIOGRAPHY|ACKNOWLEDG(?:E)?MENTS?)\s*$"
    r"|\[序号\]|主要责任者|文献题名|\[文献类型标识\]|\[J\]\s*[.．]|\[M\]\s*[.．])",
    re.IGNORECASE,
)
_TOC_HDR_RE = re.compile(
    r"^(?:目\s*录|汇报目录|报告目录|目录导航|汇报提纲|报告提纲|提\s*纲|导\s*航|CONTENTS?|CATALOG|OUTLINE|INDEX)\b",
    re.IGNORECASE,
)
_TOC_EXPLICIT_KW_RE = re.compile(
    r"(?:(?:^|[\s|/：:【\[（(])(?:汇报目录|报告目录|目录导航|汇报提纲|报告提纲|章节目录|章节导航|目\s*录|提\s*纲|导\s*航)(?:$|[\s|/：:】\]）)])"
    r"|\b(?:CONTENTS?|CATALOG|OUTLINE|INDEX|TABLE\s+OF\s+CONTENTS)\b)",
    re.IGNORECASE,
)
_NON_TOC_CONTENT_HDR_RE = re.compile(
    r"(^(?:目标客[户群]|目标用户|客户细分|受众类别|融资(?:计划|占比|需求|用途|结构)|股权(?:结构|架构|分配)"
    r"|财务(?:预测|结构|规划)|业绩预测|拟解决的(?:关键)?(?:科学)?问题|立项依据与研究现状|国内外研究现状"
    r"|项目考核指标|考核目标|经费预算|项目成果展示|成果展示|依托单位\s*[：:]|完成单位\s*[：:]|申报单位\s*[：:]|基本信息)$"
    r"|依托单位\s*[：:]|完成单位\s*[：:]|申报单位\s*[：:]"
    r"|^\s*\d+\.\d+\b|^\s*[1-9]\s*[.、]?\s*\S+\s*[┃|])",
    re.IGNORECASE,
)
_NAV_HELP_OR_PROMO_RE = re.compile(
    r"(导航帮助|使用说明|模[板版]说明|操作指南|图标库|版权声明|字体说明|商用授权|模板使用说明|使用指南"
    r"|矢量图标库|替换图片方法|导航版式|复制导航到|批量替换/删除操作步骤|按需(?:使用|添加)\s*[：:]"
    r"|赠送.*图标|备用图标|多种样式概览|单击此处编辑母版标题样式)",
    re.IGNORECASE,
)
_RESUME_OR_AVATAR_RE = re.compile(
    r"(个人简介|个人基本情况|教育经历|工作经历|学习经历|照片占位|专家头像|头像占位"
    r"|导师介绍页面|作者信息页面|长江学者候选人|师资队伍|名师风采)",
    re.IGNORECASE,
)
_CV_YEAR_RANGE_HDR_RE = re.compile(r"^\s*(?:19|20)\d{2}\s*[-—~至]\s*(?:19|20)\d{2}\b")
_HONORIFIC_TITLE_RE = re.compile(r"(院士|教授|副教授|研究员|博士生导师|讲师|主任医师)")
_PSEUDO_DIVIDER_SHOWCASE_RE = re.compile(
    r"(经费预算|预算详情|考核目标|考核完成情况|项目成果展示|成果展示|获得的奖项|荣誉证书"
    r"|授权发明专利|发表文章|知识产权|产品展示|产品性能认证|项目查重|服务成果|真实运用|实地调研)",
    re.IGNORECASE,
)
_PSEUDO_TOC_DIAGRAM_RE = re.compile(
    r"(^\s*\d+\.\d+\s*\S+|CRISPR|Cas9|SpCas9|模板链\s*DNA|非模板链\s*DNA|蛋白序列|前间隔序列"
    r"|质粒文库|磷酸转移酶|研究内容\s*[：:]|实验结果\s*[：:]|技术路线\s*[：:]|参考文献（|多种样式概览)",
    re.IGNORECASE,
)
_GANTT_OR_NON_COMPARISON_TABLE_RE = re.compile(
    r"(工作进度记录|工作进度|进度安排|年度计划|实施计划|时间安排|甘特|日程安排"
    r"|参考文献（|参考文献$|学位论文选题报告|学位论文答辩|毕业答辩PPT模板"
    r"|(?:成果形式|预期成果)\s*[：:]\s*完成所有研究内容)",
    re.IGNORECASE,
)
_RESUME_FORBIDDEN_SCENES = frozenset({
    "tech_architecture",
    "comparison_table",
    "experimental_results",
    "case_impact",
    "pain_points",
    "process_workflow",
    "market_charts",
    "market_overview",
    "china_or_world_map",
    "business_model",
    "finance_equity",
    "timeline_roadmap",
    "general_layout",
    "core_advantages",
    "product_overview",
    "experiment_validation",
    "method_pipeline",
    "paper_overview",
    "ablation_study",
    "roadmap_timeline",
    "financial_plan",
    "case_study",
    "section_divider",
    "toc",
    "closing",
})
_PORTRAIT_GRID_FORBIDDEN_SCENES = frozenset({
    "tech_architecture",
    "comparison_table",
    "experimental_results",
    "case_impact",
    "pain_points",
    "process_workflow",
    "market_charts",
    "market_overview",
    "business_model",
    "finance_equity",
    "timeline_roadmap",
    "method_pipeline",
    "experiment_validation",
    "ablation_study",
    "roadmap_timeline",
    "financial_plan",
    "case_study",
    "section_divider",
    "toc",
    "closing",
})
_FIXED_TOC_TOKENS = frozenset({
    "目",
    "录",
    "目录",
    "汇报目录",
    "报告目录",
    "汇报提纲",
    "报告提纲",
    "提纲",
    "导航",
    "目录导航",
    "CONTENTS",
    "CONTENT",
    "CATALOG",
    "CATALOGUE",
    "OUTLINE",
    "INDEX",
    "AGENDA",
    "目录CONTENT",
    "目录CONTENTS",
})
_CHAPTER_BADGE_ONLY_RE = re.compile(
    r"^(?:0?[1-9]|1[0-2]|PART\s*0?[1-9]|(?:CH|CHAPTER)\s*0?[1-9]|[一二三四五六七八九十]|[壹贰叁肆伍陆柒捌玖拾])$",
    re.IGNORECASE,
)
_WORKFLOW_TIMELINE_SCENES = frozenset({
    "process_workflow",
    "timeline_roadmap",
    "roadmap_timeline",
    "method_pipeline",
})
_DARK_FLAGSHIP_STYLES = frozenset({
    "neon_blue",
    "cyan_biotech",
    "violet_cyber",
    "emerald_cyber",
    "black_gold",
    "crimson_red",
    "warm_heritage",
    "obsidian_gold",
    "quantum_cyan",
    "void_purple",
})
_CONTENT_SCENES = frozenset({
    "pain_points",
    "tech_architecture",
    "process_workflow",
    "market_charts",
    "market_overview",
    "experimental_results",
    "comparison_table",
    "china_or_world_map",
    "business_model",
    "finance_equity",
    "timeline_roadmap",
    "case_impact",
    "patents_awards",
    "team_org",
    "general_layout",
    "core_advantages",
    "product_overview",
    "experiment_validation",
    "method_pipeline",
    "paper_overview",
    "ablation_study",
    "roadmap_timeline",
    "financial_plan",
    "case_study",
    "team_honors",
})

AFFINITY_SCENE_MAP: dict[str, str] = {
    "method_pipeline": "process_workflow",
    "ablation_study": "experimental_results",
    "experiment_validation": "experimental_results",
    "paper_overview": "pain_points",
    "roadmap_timeline": "timeline_roadmap",
    "product_overview": "tech_architecture",
    "case_study": "case_impact",
    "team_honors": "patents_awards",
}


def _count_meta(val: Any) -> int:
    if isinstance(val, (list, tuple, set)):
        return len(val)
    try:
        return int(val or 0)
    except Exception:
        return 0



_NUMBERED_SUBSECTION_RE = re.compile(r"^\s*\d+(?:\.\d+)+")
_TOC_WORD_RE = re.compile(r"(目\s*录|提\s*纲|CONTENTS?|CATALOG|INDEX)", re.IGNORECASE)
_CHAPTER_KICKER_RE = re.compile(
    r"^\s*(?:第\s*[一二三四五六七八九十0-9]+\s*(?:部分|章|节|篇)|PART\s*[0-9IVX]+|0?[1-9](?:\s|[.、/|｜:：\-—–]|$)"
    r"|[一二三四五六七八九十]+\s*[、.]|[壹贰叁肆伍陆柒捌玖拾])",
    re.IGNORECASE,
)
_DIVIDER_MAX_TEXT_UNITS = 70.0
_DIVIDER_MAX_TEXT_UNITS_NUMBERED = 130.0
_FLAGSHIP_DIVIDER_EXTRA_UNITS = 30.0
_MISSING_STRUCTURE_PENALTY = {"toc": 8.0, "section_divider": 10.0}
# Bank scenes that describe content; such a page only counts as a chapter divider with a giant chapter mark.
_CONTENT_LABELS_FOR_DIVIDER = frozenset({
    "pain_points", "market_overview", "tech_architecture", "team_org", "patents_awards", "case_impact",
    "business_model", "comparison_table", "china_or_world_map", "process_workflow", "finance_equity",
    "market_charts", "timeline_roadmap", "product_showcase", "core_advantages",
})
_FLAGSHIP_DIVIDER_MAX_PIC = 12  # flagship `pic` counts decorative renders too; galleries and award walls run higher
_GEOMETRY_FILE = "chapter_page_geometry.json"
# Bump when divider_geometry_ok or the measured page facts change: older remembered entries are re-measured.
# v4: per-page index (parallel item count, real chart containers, table sizes) next to the divider verdicts.
# v5: fillable content-photo slots per page (planner photo fit).
# v6: deck chrome (side / header navigation repeated on many pages) no longer counts as parallel items.
_GEOMETRY_RULE_VERSION = 6
# Per-field versions. Remembered entries stay valid for planning while a re-measurement is pending: divider verdicts
# and page facts from v4 on (v4/v5 may over-count items on decks with a side navigation), photo counts from v5 on.
# Health carries its own version (``hv``, see template_health.HEALTH_VERSION) and is read only when current.
# New measurements are always written as the current version.
_GEOMETRY_MIN_READABLE_VERSION = 4
_PHOTO_FACTS_MIN_VERSION = 5
_BROKEN_TTL_S = 3 * 24 * 3600
# Anchors whose measured template health is below this are not auto-picked (see template_health).
HEALTH_FLOOR = 50.0
_BLOCKLIST_FILE = "template_blocklist.json"
# Deck chrome: a text box at the same spot on at least this share of the deck's slides, inside an edge band.
_CHROME_MIN_SHARE = 0.35
_CHROME_MIN_SLIDES = 3
_CHROME_BAND_X = 0.22
_CHROME_BAND_Y = 0.18


def missing_structure_penalty(deck: dict[str, Any], requested: Sequence[str], mode: str) -> tuple[float, list[str]]:
    """Anchor-ranking penalty for a deck that cannot really provide a requested TOC / chapter divider page.

    With single-template planning such a scene is skipped, so an anchor that has the page should win among
    otherwise similar candidates. (Chart pages are not penalised: scientific decks draw charts as pictures and the
    rewriter inserts native charts, and a chart penalty pushed flagship choices toward decks without a TOC.)
    """
    missing: list[str] = []
    for sc in dict.fromkeys(s for s in requested if s in _MISSING_STRUCTURE_PENALTY):
        if not any(slide_meta_satisfies_scene(s, sc, mode=mode) for s in deck.get("slides") or []):
            missing.append(sc)
    return sum(_MISSING_STRUCTURE_PENALTY[m] for m in missing), missing


def _slide_pic_count(slide_meta: dict[str, Any]) -> int:
    """Content-picture count. The flagship ``pic`` field counts decorative 3D renders too, so it is not used."""
    for key in ("pics", "n_pic"):
        if key in slide_meta:
            return _count_meta(slide_meta.get(key))
    return 0


_CONTENT_TITLE_DASH_RE = re.compile(r"\S\s*(?:——|—|–|--|┃|｜|\|)\s*\S")


class NoEligibleSlideError(LookupError, ValueError):
    """No structurally fitting replacement page exists; the deck is left unchanged."""


def divider_structure_ok(slide_meta: dict[str, Any]) -> bool:
    """A real chapter divider: no table/chart, at most 6 text boxes and little text.

    Template banks label many content pages `section_divider` (budget tables, certificate shelves, paragraphs
    under a chapter kicker); the label alone is never trusted. A page headed by a chapter number (第二部分 / 03 /
    PART 2 / 肆) may carry a placeholder subtitle, so it gets a larger text allowance. The content-photo limit
    applies to the scientific bank's `pics` count only: the flagship `pic` count includes decorative 3D renders.
    """
    if int(slide_meta.get("p", 0) or 0) == 1:
        return False
    if _count_meta(slide_meta.get("tables")) or _count_meta(slide_meta.get("charts")):
        return False
    n_t = _count_meta(slide_meta.get("n_t"))
    if not (1 <= n_t <= 6):
        return False
    hdr = str(slide_meta.get("hdr") or "").strip()
    if _CONTENT_TITLE_DASH_RE.search(hdr) and not _CHAPTER_KICKER_RE.match(hdr):
        # "解决方案——产品展示" is a content page's title (chapter——page topic), not a chapter divider.
        return False
    limit = _DIVIDER_MAX_TEXT_UNITS_NUMBERED if _CHAPTER_KICKER_RE.match(hdr) else _DIVIDER_MAX_TEXT_UNITS
    if "pics" not in slide_meta:
        # Flagship dividers usually pair the Chinese chapter title with an English subtitle, which doubles u_sum.
        limit += _FLAGSHIP_DIVIDER_EXTRA_UNITS
        giant_mark = (
            _count_meta((slide_meta.get("buckets") or {}).get("giant")) >= 1
            or _count_meta(slide_meta.get("sc_big")) >= 1
        )
        if str(slide_meta.get("scene") or "") in _CONTENT_LABELS_FOR_DIVIDER and not giant_mark:
            # "一、项目背景" heading a page of photos: a content page under a chapter header bar, not a divider.
            return False
        if not giant_mark and _count_meta(slide_meta.get("pic")) >= _FLAGSHIP_DIVIDER_MAX_PIC:
            return False  # photo wall / media gallery under a short heading
    u_sum = slide_meta.get("u_sum")
    if u_sum is not None and float(u_sum or 0) > limit:
        return False
    return "pics" not in slide_meta or _count_meta(slide_meta.get("pics")) <= 3


def toc_structure_ok(slide_meta: dict[str, Any]) -> bool:
    """A real table of contents: early in the deck or titled 目录/CONTENTS, 3-20 text boxes, no table/chart/figure page."""
    pno = int(slide_meta.get("p", 0) or 0)
    if pno == 1:
        return False
    if _count_meta(slide_meta.get("tables")) or _count_meta(slide_meta.get("charts")):
        return False
    hdr = str(slide_meta.get("hdr") or "").strip()
    if _NUMBERED_SUBSECTION_RE.match(hdr):
        return False
    n_t = _count_meta(slide_meta.get("n_t"))
    if not (3 <= n_t <= 20):
        return False
    if "pics" in slide_meta and _count_meta(slide_meta.get("pics")) > 3:
        return False
    return pno <= 4 or bool(_TOC_WORD_RE.search(hdr))


def _meta_looks_like_content(slide_meta: dict[str, Any]) -> bool:
    if _count_meta(slide_meta.get("tables")) or _count_meta(slide_meta.get("charts")):
        return True
    if _NUMBERED_SUBSECTION_RE.match(str(slide_meta.get("hdr") or "").strip()):
        return True
    u_sum = slide_meta.get("u_sum")
    return u_sum is not None and float(u_sum or 0) > 90.0


def effective_slide_scene(slide_meta: dict[str, Any]) -> str:
    """Bank scene label corrected by structure.

    Mislabeled TOC/divider pages that are really content (table, chart, numbered sub-section header, paragraph
    text) count as ordinary content pages. A TOC-labeled page that fails the TOC gate but is not content (mid-deck
    chapter TOC repeat, template promo grid) keeps its label so it never lands in a content scene either.

    Pages of a screened flagship deck (``cat_role`` from ``flagship_catalog.apply_flagship_catalog``) take the
    catalog's role: its TOC / divider / closing pages are those scenes, and a page the bank labelled TOC / divider /
    closing that the catalog does not list is a content page.
    """
    orig_sc = str(slide_meta.get("scene") or "")
    cat_role = slide_meta.get("cat_role")
    if isinstance(cat_role, str):
        if cat_role:
            return cat_role
        if orig_sc in _CATALOG_STRUCT_ROLES:
            return "general_layout"
    if orig_sc == "toc" and not toc_structure_ok(slide_meta):
        return "general_layout" if _meta_looks_like_content(slide_meta) else "toc"
    if orig_sc == "section_divider" and not divider_structure_ok(slide_meta):
        return "general_layout" if _meta_looks_like_content(slide_meta) else "section_divider"
    return orig_sc


def divider_geometry_ok(slide: dict[str, Any], slide_size_pt: Sequence[float]) -> bool | None:
    """Judge a chapter-divider candidate from its real layout (a slide record of ``extract_slot_contract``).

    A divider's chapter number or title is the page's main visual: large (>= 36 pt, or >= 28 pt and twice the
    other text) and below the top header band. Content pages headed by a chapter bar ("一、项目背景" at 33 pt in
    the top 15 %) or carrying two or more content photos fail. None when the page gives no usable text geometry
    (inherited sizes/positions), so the caller keeps its metadata verdict.
    """
    sw, sh = (float(v) for v in (list(slide_size_pt) + [960.0, 540.0])[:2])
    photos = [
        p for p in slide.get("replaceable_pics") or []
        if p.get("role") == "content_photo" and float(p.get("area_pt2") or 0.0) >= 0.025 * sw * sh
        # Flagship dividers float 3D hero renders / cutouts; only framed photos mark a content page.
        and not p.get("is_cutout_sticker") and not p.get("is_floating_hero")
    ]
    if len(photos) >= 2:
        return False

    slots = [x for x in slide.get("slots") or [] if str(x.get("text") or "").strip() and _bx(x)[3] > 0.0]
    if not slots:
        return None
    biggest_box = max(slots, key=lambda x: _bx(x)[2] * _bx(x)[3])
    if not float(biggest_box.get("max_pt") or 0.0):
        return None  # the main title inherits its size from the layout: no reliable verdict
    sized = [x for x in slots if float(x.get("max_pt") or 0.0) > 0.0]
    top = max(sized, key=lambda x: float(x.get("max_pt") or 0.0))
    top_pt = float(top.get("max_pt") or 0.0)
    others = sorted(float(x.get("max_pt") or 0.0) for x in sized if x is not top)
    ratio = top_pt / max(1.0, others[len(others) // 2]) if others else 2.0
    bx = [float(v) for v in (top.get("box_pt") or [0, 0, 0, 0])[:4]]
    cy = (bx[1] + bx[3] / 2.0) / max(1.0, sh)
    if cy < 0.18 and top_pt < 60.0:
        return False
    return top_pt >= 36.0 or (top_pt >= 28.0 and ratio >= 2.0 and cy >= 0.2)


def _geometry_store_path(cache_root: Path | None) -> Path | None:
    try:
        if cache_root is None:
            from ..vault.credentials import get_cache_root

            cache_root = get_cache_root()
        root = Path(cache_root)
        if root.name in ("ms_cool", "hf_scientific"):
            root = root.parent  # planners may pass a vault sub-root; the verdicts live once per cache
        return root / _GEOMETRY_FILE
    except Exception:
        return None


# Parsed store per file, reused while the file is unchanged (the store also holds the OOXML page scans and is read
# once per deck while planning).
_GEOMETRY_STORE_MEMO: dict[str, tuple[int, int, dict[str, Any]]] = {}


def _load_geometry_store(cache_root: Path | None) -> dict[str, Any]:
    """The page-measurement store as a fresh top-level dict (entries are shared: copy one before changing it)."""
    path = _geometry_store_path(cache_root)
    if path is None or not path.is_file():
        return {}
    try:
        st = path.stat()
        key = os.path.normcase(str(path))
        hit = _GEOMETRY_STORE_MEMO.get(key)
        if hit is not None and hit[0] == st.st_mtime_ns and hit[1] == st.st_size:
            return dict(hit[2])
        data = json.loads(path.read_text(encoding="utf-8"))
        data = data if isinstance(data, dict) else {}
        _GEOMETRY_STORE_MEMO[key] = (st.st_mtime_ns, st.st_size, data)
        return dict(data)
    except Exception:
        return {}


def _bx(x: dict[str, Any]) -> list[float]:
    return [float(v or 0.0) for v in (list(x.get("box_pt") or []) + [0.0, 0.0, 0.0, 0.0])[:4]]


def _in_edge_band(b: Sequence[float], sw: float, sh: float) -> bool:
    x, y, w, h = b
    return (
        x + w <= _CHROME_BAND_X * sw or x >= (1.0 - _CHROME_BAND_X) * sw
        or y + h <= _CHROME_BAND_Y * sh or y >= (1.0 - _CHROME_BAND_Y) * sh
    )


def _same_spot(a: Sequence[float], b: Sequence[float]) -> bool:
    return abs(a[0] - b[0]) <= 3.0 and abs(a[1] - b[1]) <= 3.0 and abs(a[2] - b[2]) <= 6.0 and abs(a[3] - b[3]) <= 6.0


def deck_chrome_boxes(contract: dict[str, Any]) -> list[tuple[float, float, float, float]]:
    """Boxes of deck chrome: text boxes inside an edge band (left / right 22 %, top / bottom 18 %) that sit at the
    same spot on at least 35 % of the deck's slides (and on 3 or more). A side navigation listing every chapter
    ("文献基本信息 / 背景与意义 / ...") repeats on each content page; it is not a page's cards or list rows."""
    slides = contract.get("slides") or []
    sw, sh = (float(v) for v in (list(contract.get("slide_size_pt") or []) + [960.0, 540.0])[:2])
    reps: list[list[float]] = []
    seen: list[set[int]] = []
    for i, sl in enumerate(slides):
        for x in sl.get("slots") or []:
            b = _bx(x)
            if not str(x.get("text") or "").strip() or b[2] <= 0.0 or b[3] <= 0.0 or not _in_edge_band(b, sw, sh):
                continue
            for j, r in enumerate(reps):
                if _same_spot(b, r):
                    seen[j].add(i)
                    break
            else:
                reps.append(b)
                seen.append({i})
    need = max(_CHROME_MIN_SLIDES, math.ceil(_CHROME_MIN_SHARE * len(slides) - 1e-9))
    return [(r[0], r[1], r[2], r[3]) for r, s in zip(reps, seen) if len(s) >= need]


def mark_deck_chrome(contract: dict[str, Any]) -> int:
    """Flag deck-chrome text slots (``deck_chrome``, see ``deck_chrome_boxes``) in place so per-page measures such
    as ``_parallel_item_count`` skip them. Returns the number of flagged slots. Idempotent."""
    boxes = deck_chrome_boxes(contract)
    n = 0
    for sl in contract.get("slides") or []:
        for x in sl.get("slots") or []:
            if boxes and str(x.get("text") or "").strip() and any(_same_spot(_bx(x), b) for b in boxes):
                x["deck_chrome"] = True
                n += 1
            else:
                x.pop("deck_chrome", None)
    return n


def _parallel_item_count(slots: list[dict[str, Any]]) -> int:
    """Cards / list rows a content page repeats: the largest family of same-role text boxes with the same size and
    type size (an inherited size matches any). Card titles decide; then KPI values, then card bodies. Slots flagged
    as deck chrome (``mark_deck_chrome``: a side / header navigation on every page) are not items."""
    for role in ("card_title", "kpi_value", "card_body"):
        xs = [
            x for x in slots
            if x.get("role_hint") == role and str(x.get("text") or "").strip() and not x.get("deck_chrome")
        ]
        best = 0
        for x in xs:
            bx, px = _bx(x), float(x.get("max_pt") or 0.0)
            n = 0
            for y in xs:
                by, py = _bx(y), float(y.get("max_pt") or 0.0)
                if (
                    abs(by[2] - bx[2]) <= max(6.0, 0.12 * bx[2])
                    and abs(by[3] - bx[3]) <= max(4.0, 0.2 * bx[3])
                    and (px <= 0.0 or py <= 0.0 or abs(py - px) <= 1.0)
                ):
                    n += 1
            best = max(best, n)
        if best >= 2:
            return best
    return 0


def _pic_aspect(p: dict[str, Any]) -> float:
    try:
        return float(p.get("aspect") or 1.0)
    except (TypeError, ValueError):
        return 1.0


def fillable_photo_count(slide: dict[str, Any]) -> int:
    """Photo slots the filler must supply an image for (a slide record of ``extract_slot_contract``).

    Mirrors the per-picture ``pics`` rules of ``build_spec_template``: content photos only, no SVG blips, no banners /
    strips (aspect >= 6 or <= 1/6), no cut-out stickers and no brand / badge logos (those are hidden by default).
    The v0.6 spec template also hides frames that overlap a larger kept one (>= 25 %), edge ribbons, and in
    scientific mode pictures over body text or dense legacy thumbnail grids; those need the whole page, so this
    count is an upper bound there (a ranking nudge and an outline hint, never a hard requirement).
    """
    n = 0
    for p in slide.get("replaceable_pics") or []:
        if p.get("has_svg_blip") or p.get("role") != "content_photo":
            continue
        asp = _pic_aspect(p)
        if asp >= 6.0 or (0.0 < asp <= 1.0 / 6.0):
            continue
        if p.get("is_cutout_sticker") or p.get("sub_role") == "brand_or_badge":
            continue
        n += 1
    return n


def measure_page_facts(slide: dict[str, Any]) -> dict[str, Any]:
    """What a page really holds, from its measured contract: parallel items (cards / list rows), chart containers,
    table sizes and fillable photo slots. Bank metadata only guesses these from labels and counts."""
    return {
        "items": _parallel_item_count(slide.get("slots") or []),
        "charts": len(slide.get("charts") or []),
        "tdims": [[int(t.get("rows") or 0), int(t.get("cols") or 0)] for t in slide.get("tables") or []],
        "photos": fillable_photo_count(slide),
    }


def count_fit_delta(slide_meta: dict[str, Any], want: int | None) -> float:
    """Ranking nudge for a page whose measured parallel items match the content's item count: exact +10, one
    spare slot 0, more spare slots -4 each, too few slots -6 each (an extra item would need squeezing in)."""
    have = slide_meta.get("idx_items")
    if not want or want < 2 or have is None:
        return 0.0
    have = int(have)
    if have < 2:
        return 0.0  # not a card / list layout: no opinion
    if have == want:
        return 10.0
    if have > want:
        return max(-12.0, 4.0 - 4.0 * (have - want))
    return max(-18.0, -6.0 * (want - have))


def photo_fit_delta(slide_meta: dict[str, Any], want: int | None) -> float:
    """Ranking nudge for a page whose measured photo slots match the content's image count.

    No images wanted: -5 per photo slot (an empty frame or a leftover template photo). Images wanted: exact +6,
    each spare slot -5, each missing slot -4 (an image would be dropped); penalties floor at -12. Pages never
    measured (no ``idx_photos``) and pages without a stated image count get no opinion.
    """
    have = slide_meta.get("idx_photos")
    if want is None or have is None:
        return 0.0
    try:
        want, have = int(want), int(have)
    except (TypeError, ValueError):
        return 0.0
    if want < 0:
        return 0.0
    have = max(0, have)
    if want == 0:
        return max(-12.0, -5.0 * have)
    if have == want:
        return 6.0
    if have > want:
        return max(-12.0, -5.0 * (have - want))
    return max(-12.0, -4.0 * (want - have))


def widget_fit_delta(
    slide_meta: dict[str, Any],
    *,
    want_chart: int | None = None,
    want_table: int | None = None,
    want_photo: int | None = None,
    want_items: int | None = None,
) -> float:
    """Strong structural widget & photo/item matching delta for authentic designer slide selection.

    Reserves scarce native `<c:chart>`, `<a:tbl>`, and fillable photo frames for outline pages that
    carry `data`, `table`, or `figures`/`images`, preventing pure card/workflow pages from stealing them.
    """
    delta = 0.0
    have_ch = chart_count(slide_meta)
    have_cmp_tb = comparison_table_count(slide_meta)
    have_any_tb = (
        len(slide_meta["table_dims"])
        if isinstance(slide_meta.get("table_dims"), list)
        else _count_meta(slide_meta.get("tables"))
    )

    if want_chart is not None:
        if want_chart >= 1:
            if have_ch == want_chart:
                delta += 50.0
            elif have_ch > want_chart:
                delta += max(12.0, 42.0 - 12.0 * (have_ch - want_chart))
            elif have_ch >= 1:
                delta += 28.0
            else:
                delta -= 42.0
        else:
            if have_ch >= 1:
                delta -= 48.0 + 8.0 * (have_ch - 1)

    if want_table is not None:
        if want_table >= 1:
            if have_cmp_tb >= 1:
                delta += 54.0
            elif have_any_tb >= 1:
                delta += 12.0
            else:
                delta -= 38.0
        else:
            if have_any_tb >= 1:
                delta -= 46.0

    if want_photo is not None and want_photo >= 0:
        if slide_meta.get("idx_photos") is not None:
            eff_ph: int | None = max(0, int(slide_meta["idx_photos"]))
            already_ph = photo_fit_delta(slide_meta, want_photo)
        elif slide_meta.get("content_pics") is not None:
            eff_ph = max(0, int(slide_meta["content_pics"]))
            already_ph = 0.0
        else:
            eff_ph = None
            already_ph = 0.0
        if eff_ph is not None:
            if want_photo == 0:
                target_ph = -18.0 * min(3, eff_ph)
            elif eff_ph == want_photo:
                target_ph = 36.0
            elif eff_ph > want_photo:
                target_ph = max(-16.0, 18.0 - 12.0 * (eff_ph - want_photo))
            elif eff_ph > 0:
                target_ph = max(-24.0, -10.0 * (want_photo - eff_ph))
            else:
                target_ph = -28.0
            delta += target_ph - already_ph

    if want_items is not None and want_items >= 2:
        have_it = slide_meta.get("idx_items")
        if have_it is not None:
            have_it_i = int(have_it)
            if have_it_i >= 2 and have_it_i == want_items:
                delta += 12.0
        else:
            n_t = _count_meta(slide_meta.get("n_t"))
            if 0 < n_t < want_items * 2:
                delta -= min(24.0, 6.0 * (want_items * 2 - n_t))

    return delta


def _write_json_atomic(path: Path, data: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(f"{path.name}.{os.getpid()}.tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(tmp, path)


def _merge_store_entry(
    cache_root: Path | None, deck_rel: str, fields: dict[str, Any], drop: Sequence[str] = ()
) -> None:
    """Merge ``fields`` into the deck's store entry (other fields survive: a geometry re-measurement keeps the
    health, a broken mark keeps both). Re-read right before writing and replace atomically: parallel sessions
    share this file."""
    path = _geometry_store_path(cache_root)
    if path is None or not deck_rel:
        return
    try:
        store = _load_geometry_store(cache_root)
        entry = dict(store.get(deck_rel)) if isinstance(store.get(deck_rel), dict) else {}
        for k in drop:
            entry.pop(k, None)
        entry.update(fields)
        store[deck_rel] = entry
        _write_json_atomic(path, store)
    except OSError:
        pass


def _current_health_version() -> int:
    from .template_health import HEALTH_VERSION

    return HEALTH_VERSION


def _health_current(h: Any) -> bool:
    """A usable health record: current health version and a score (a failed measurement has no score)."""
    return isinstance(h, dict) and h.get("hv") == _current_health_version() and isinstance(h.get("score"), (int, float))


def _infer_health_mode(deck_rel: str, cache_root: Path | None) -> str:
    """Scientific bank decks live under ``templates/`` of the hf_scientific vault; flagship decks elsewhere."""
    root = Path(cache_root).name if cache_root is not None else ""
    if root == "hf_scientific":
        return "scientific"
    if root != "ms_cool" and str(deck_rel or "").replace("\\", "/").startswith("templates/"):
        return "scientific"
    return "flagship_3d"


def _measure_health(p: Path, contract: dict[str, Any], mode: str) -> dict[str, Any]:
    from .template_health import HEALTH_VERSION, compute_template_health

    try:
        h = compute_template_health(p, contract, mode=mode)
    except Exception as exc:
        # Health is advice for ranking: a template it cannot read is still indexed, counts as unmeasured, and is
        # not retried until the file or the health version changes.
        return {"hv": HEALTH_VERSION, "score": None, "error": f"{type(exc).__name__}: {exc}"[:200]}
    return {k: h[k] for k in ("hv", "score", "pen", "pages", "reasons") if k in h}


def record_template_geometry(
    pptx_path: str | Path, deck_rel: str, *, cache_root: Path | None = None, mode: str | None = None
) -> dict[int, bool | None]:
    """Measure every page of a downloaded template once and remember the divider verdicts by deck.

    Bank metadata cannot see where a heading sits or how big it is; the verdicts let every later plan (anchor
    ranking, page choice, swap-slide) skip pages that only look like dividers in the metadata. The template's
    health (``template_health``: defects the engine cannot repair) is scored once per file and health version and
    stored next to the verdicts (``deck_health``). ``mode`` ("flagship_3d" / "scientific") is inferred from the
    deck path when omitted. A successful measurement clears an earlier broken-package mark.

    The OOXML page scan (``inspect_pptx_slides_ooxml``: table rows / columns, charts, content photos, dead colour
    blocks, TOC highlight, text) is stored for the deck as well, so ``index-pages`` warms every page measurement.
    """
    p = Path(pptx_path)
    st = p.stat()
    sig = f"{st.st_size}-{int(st.st_mtime)}"
    hit = _load_geometry_store(cache_root).get(deck_rel)
    hit = hit if isinstance(hit, dict) else {}
    same_file = hit.get("sig") == sig
    geo_ok = same_file and hit.get("v") == _GEOMETRY_RULE_VERSION and isinstance(hit.get("div"), dict)
    h_old = hit.get("health")
    health_ok = same_file and isinstance(h_old, dict) and h_old.get("hv") == _current_health_version()
    if geo_ok and health_ok:
        if hit.get("broken"):
            _merge_store_entry(cache_root, deck_rel, {}, ("broken", "ts"))  # the package opened fine this time
        _warm_page_scan(p, deck_rel, cache_root)
        return {int(k): v for k, v in hit["div"].items()}
    from ..rewriter.slot_contract import extract_slot_contract

    contract = extract_slot_contract(p)
    fields: dict[str, Any] = {"sig": sig}
    if geo_ok:
        verdicts = {int(k): v for k, v in hit["div"].items()}
    else:
        size = contract.get("slide_size_pt") or [960.0, 540.0]
        verdicts = {int(sl["slide"]): divider_geometry_ok(sl, size) for sl in contract.get("slides") or []}
        mark_deck_chrome(contract)
        fields.update({
            "v": _GEOMETRY_RULE_VERSION,
            "div": {str(k): v for k, v in verdicts.items()},
            "pages": {str(int(sl["slide"])): measure_page_facts(sl) for sl in contract.get("slides") or []},
        })
    if not health_ok:
        fields["health"] = _measure_health(p, contract, mode or _infer_health_mode(deck_rel, cache_root))
    _merge_store_entry(cache_root, deck_rel, fields, ("broken", "ts"))
    _warm_page_scan(p, deck_rel, cache_root)
    return verdicts


def _warm_page_scan(p: Path, deck_rel: str, cache_root: Path | None) -> None:
    """Store the OOXML page scan of a measured template (advice only: a scan failure never stops indexing)."""
    try:
        inspect_pptx_slides_ooxml(p, deck_rel=deck_rel, cache_root=cache_root)
    except Exception:  # noqa: BLE001
        pass


def deck_health(deck_rel: str, *, cache_root: Path | None = None) -> dict[str, Any] | None:
    """The stored health of a measured template (``{"hv", "score", "pen", "pages", "reasons"}``), or None when the
    deck was never measured with the current health version."""
    hit = _load_geometry_store(cache_root).get(str(deck_rel or ""))
    h = hit.get("health") if isinstance(hit, dict) else None
    return dict(h) if _health_current(h) else None


def health_fields(deck: dict[str, Any]) -> dict[str, Any]:
    """Health fields for catalog entries and plans, from ``apply_chapter_geometry``: score or None, source and the
    Chinese reasons (each names the pages and what the engine cannot repair)."""
    h = deck.get("health")
    if isinstance(h, (int, float)):
        return {"health": round(float(h), 1), "health_source": "measured", "health_reasons": list(deck.get("health_reasons") or [])}
    return {"health": None, "health_source": "unmeasured", "health_reasons": []}


def is_unhealthy(deck: dict[str, Any]) -> bool:
    """Measured health below ``HEALTH_FLOOR`` (unmeasured decks are not unhealthy)."""
    h = deck.get("health")
    return isinstance(h, (int, float)) and float(h) < HEALTH_FLOOR


def record_broken_template(deck_rel: str, reason: str, *, cache_root: Path | None = None) -> None:
    """Remember a template whose package failed to open, so planners stop picking it as the anchor. Earlier
    verdicts, page facts and health of the deck are kept."""
    _merge_store_entry(cache_root, deck_rel, {"broken": str(reason)[:200], "ts": round(time.time())})


# ---- template blocklist (user decision: never auto-pick, never borrow from) ----------------------------------------

def _blocklist_path(cache_root: Path | None) -> Path | None:
    # Next to the geometry store, so it follows the same cache root (and the same test isolation).
    gp = _geometry_store_path(cache_root)
    return gp.with_name(_BLOCKLIST_FILE) if gp is not None else None


def _norm_template_key(s: Any) -> str:
    s = str(s or "").strip().replace("\\", "/").lower()
    return re.sub(r"\.pptx$", "", s)


def _key_forms(s: Any) -> set[str]:
    k = _norm_template_key(s)
    return {k, k.rsplit("/", 1)[-1]} - {""}


def load_template_blocklist(cache_root: Path | None = None) -> dict[str, dict[str, Any]]:
    """``{key: {"reason", "ts"}}`` from ``<cache_root>/template_blocklist.json``; key = deck rel or deck name."""
    path = _blocklist_path(cache_root)
    if path is None or not path.is_file():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}
    if not isinstance(data, dict):
        return {}
    return {str(k): (v if isinstance(v, dict) else {"reason": str(v)}) for k, v in data.items() if str(k).strip()}


def template_forms(deck: dict[str, Any]) -> set[str]:
    """Every name a template answers to, normalised: rel, its file name, name, title and vault code (D012 / S003)."""
    forms = _key_forms(deck.get("rel")) | {_norm_template_key(deck.get(f)) for f in ("name", "title", "code")}
    forms.discard("")
    return forms


def match_templates(query: str, decks: Sequence[dict[str, Any]]) -> list[dict[str, Any]]:
    """Decks the query names exactly (one of ``template_forms``; case-insensitive, ``.pptx`` optional)."""
    q = _norm_template_key(query)
    return [d for d in decks if q and q in template_forms(d)] if q else []


def _entry_aliases(entry: Any) -> list[str]:
    raw = entry.get("aliases") if isinstance(entry, dict) else None
    return [str(a) for a in raw if str(a or "").strip()] if isinstance(raw, list) else []


def _entry_forms(key: str, entry: Any) -> set[str]:
    forms = set(_key_forms(key))
    for alias in _entry_aliases(entry):
        forms |= _key_forms(alias)
    forms.discard("")
    return forms


def block_template(
    key: str, reason: str, *, cache_root: Path | None = None, aliases: Sequence[str] = (),
) -> None:
    """Add a template to the blocklist: planners and catalogs never pick or borrow from it.

    ``key`` is the deck rel (or name); ``aliases`` are the other names the user may give it later (name, vault code,
    what was typed), so ``unblock_template`` matches whichever of them is used."""
    key = str(key or "").strip()
    if not key:
        raise ValueError("block_template: empty template name")
    path = _blocklist_path(cache_root)
    if path is None:
        raise OSError("block_template: no cache root")
    data = load_template_blocklist(cache_root)
    norm = _norm_template_key(key)
    data = {k: v for k, v in data.items() if _norm_template_key(k) != norm}
    entry: dict[str, Any] = {"reason": str(reason or "").strip() or "用户拉黑", "ts": round(time.time())}
    names = [str(a).strip() for a in aliases if str(a or "").strip() and _norm_template_key(a) != norm]
    if names:
        entry["aliases"] = list(dict.fromkeys(names))
    data[key] = entry
    _write_json_atomic(path, data)


def unblock_template(key: str, *, cache_root: Path | None = None, aliases: Sequence[str] = ()) -> bool:
    """Remove a template from the blocklist. Matches the stored key, its file name or any alias stored with it
    (case-insensitive, with or without ``.pptx``) against ``key`` and ``aliases`` (the other names of the same
    template), so a template blocked by name unblocks by rel or code and the other way round. True when removed."""
    query = {_norm_template_key(x) for x in [key, *aliases]} - {""}
    path = _blocklist_path(cache_root)
    if not query or path is None:
        return False
    data = load_template_blocklist(cache_root)
    kept = {k: v for k, v in data.items() if not (query & _entry_forms(k, v))}
    if len(kept) == len(data):
        return False
    _write_json_atomic(path, kept)
    return True


def blocked_entry(deck: dict[str, Any], blocklist: dict[str, dict[str, Any]]) -> tuple[str, str] | None:
    """``(key, reason)`` when the deck's rel, file name, name or title equals a blocklist key or one of the names
    stored with it (``aliases``: the deck's name and code when it was blocked)."""
    if not blocklist:
        return None
    forms = _key_forms(deck.get("rel")) | {_norm_template_key(deck.get(f)) for f in ("name", "title")}
    forms.discard("")
    for k, v in blocklist.items():
        if _norm_template_key(k) in forms or forms & {_norm_template_key(a) for a in _entry_aliases(v)}:
            return k, str((v or {}).get("reason") or "用户拉黑")
    return None


def blocked_anchor_error(deck: dict[str, Any]) -> VaultError:
    """The error for an ``anchor_query`` that names only blocked templates (with the unblock command)."""
    name = str(deck.get("name") or deck.get("rel") or "")
    key = str(deck.get("blocked_key") or name)
    reason = str(deck.get("blocked") or "用户拉黑")
    return VaultError(
        "TEMPLATE_BLOCKED",
        f"模板「{name}」在黑名单里（原因：{reason}）：openppt templates unblock \"{key}\" 后再用",
        template=name, reason=reason,
    )


def apply_chapter_geometry(bank: dict[str, Any] | None, cache_root: Path | None = None) -> None:
    """Copy remembered measurements onto the bank: divider verdicts (``div_geo_ok``) and page facts on pages, and
    on decks ``broken`` (package failed to open, 3-day expiry), ``health`` / ``health_reasons`` (measured template
    health, current health version only) and ``blocked`` / ``blocked_key`` (the user's template blocklist).
    Remembered OOXML page scans (``inspect_pptx_slides_ooxml``) are copied onto their pages as well.
    Pages and decks never measured stay unset; flags that no longer apply are removed (banks are cached).
    The screened flagship catalog is applied too (``catalog_verdict`` on decks, ``cat_role`` on pages)."""
    decks = (bank or {}).get("decks") or []
    if not decks:
        return
    try:
        apply_flagship_catalog(bank)
    except Exception:  # noqa: BLE001 - a damaged catalog file must not stop planning
        pass
    store = _load_geometry_store(cache_root)
    blocklist = load_template_blocklist(cache_root)
    now = time.time()
    for deck in decks:
        blk = blocked_entry(deck, blocklist)
        if blk:
            deck["blocked_key"], deck["blocked"] = blk
        else:
            deck.pop("blocked", None)
            deck.pop("blocked_key", None)
        hit = store.get(str(deck.get("rel") or ""))
        hit = hit if isinstance(hit, dict) else {}
        health = hit.get("health")
        if _health_current(health):
            deck["health"] = float(health["score"])
            deck["health_reasons"] = [str(r) for r in health.get("reasons") or []]
        else:
            deck.pop("health", None)
            deck.pop("health_reasons", None)
        if hit.get("broken") and now - float(hit.get("ts") or 0) < _BROKEN_TTL_S:
            # Expires after 3 days: a re-uploaded or re-downloaded package gets another chance.
            deck["broken"] = str(hit.get("broken"))
            continue
        deck.pop("broken", None)
        scan = hit.get("scan") if hit.get("sv") == _OOXML_SCAN_VERSION else None
        if isinstance(scan, dict):
            # The remembered OOXML page scan (``inspect_pptx_slides_ooxml``): the same fields
            # ``enrich_deck_slides_from_ooxml`` adds when the file is at hand.
            for s in deck.get("slides") or []:
                inf = scan.get(str(int(s.get("p", 0) or 0)))
                if isinstance(inf, dict):
                    _merge_scan_into_slide(s, inf)
        v = hit.get("v")
        readable = isinstance(v, int) and v >= _GEOMETRY_MIN_READABLE_VERSION
        div = hit.get("div") if readable else None
        if not isinstance(div, dict):
            continue
        pages = hit.get("pages") if isinstance(hit.get("pages"), dict) else {}
        photos_ok = v >= _PHOTO_FACTS_MIN_VERSION
        for s in deck.get("slides") or []:
            key = str(int(s.get("p", 0) or 0))
            dv = div.get(key)
            if dv is None:
                s.pop("div_geo_ok", None)
            else:
                s["div_geo_ok"] = bool(dv)
            facts = pages.get(key)
            if isinstance(facts, dict):
                # Measured facts replace the bank's guesses: real chart containers and table sizes.
                s["idx_items"] = int(facts.get("items") or 0)
                s["idx_charts"] = int(facts.get("charts") or 0)
                s["table_dims"] = [list(d) for d in facts.get("tdims") or []]
                if photos_ok and "photos" in facts:
                    s["idx_photos"] = int(facts.get("photos") or 0)


def prefer_structure_complete(
    candidates: list[tuple[float, int, dict[str, Any]]],
    requested: Sequence[str],
    mode: str,
    window: float,
) -> list[tuple[float, int, dict[str, Any]]]:
    """When the user asked for a TOC / chapter dividers, keep only anchors that have them, if any such anchor
    scores within ``window`` of the best one (otherwise the ranking penalty alone decides)."""
    wanted = [sc for sc in dict.fromkeys(requested) if sc in _MISSING_STRUCTURE_PENALTY]
    if not wanted or not candidates:
        return candidates
    top = max(c[0] for c in candidates)
    complete = [c for c in candidates if not missing_structure_penalty(c[2], wanted, mode)[1]]
    if complete and (top - max(c[0] for c in complete)) <= window:
        return complete
    return candidates


def chapter_page_alternatives(bank: dict[str, Any] | None, requested: Sequence[str], mode: str, limit: int = 5) -> list[str]:
    """Names of decks that can really provide the requested TOC / divider pages (for the gap message)."""
    wanted = [sc for sc in dict.fromkeys(requested) if sc in _MISSING_STRUCTURE_PENALTY]
    out: list[tuple[float, str]] = []
    for deck in (bank or {}).get("decks") or []:
        if wanted and not missing_structure_penalty(deck, wanted, mode)[1]:
            out.append((float(deck.get("deck_cool_score") or 0.0), str(deck.get("name") or "")))
    out.sort(key=lambda z: -z[0])
    return [n for _s, n in out[:limit]]


def mark_divider_continuations(bank: dict[str, Any] | None, cache_root: Path | None = None) -> None:
    """Flag every page that continues a chapter opened by an earlier divider page of the same deck.

    ``slide_meta_satisfies_scene`` has no deck context; the flag lets every caller (planners, fallbacks, anchor
    re-use, swap-slide) reject such a page as a chapter divider. Idempotent; cached banks are marked once.
    Remembered layout verdicts of downloaded templates (``record_template_geometry``) are applied on every call.
    """
    apply_chapter_geometry(bank, cache_root)
    for deck in (bank or {}).get("decks") or []:
        if deck.get("_divider_continuations_marked"):
            continue
        for s in deck.get("slides") or []:
            if is_divider_continuation(s, deck):
                s["divider_continuation"] = True
        deck["_divider_continuations_marked"] = True


def _deck_has_source_layout(src_pptx: Any, slide_no: int, deck_pptx: Any) -> bool:
    """True when the deck carries the source page's own layout (same master), so the page can keep it as-is."""
    from ..assembler.ooxml_splicer import _ordered_slide_paths, _read_zip_map, _same_template_dest_layout

    try:
        src_map = _read_zip_map(str(src_pptx))
        slides = _ordered_slide_paths(src_map)
        if not 1 <= slide_no <= len(slides):
            return False
        return _same_template_dest_layout(src_map, slides[slide_no - 1], _read_zip_map(str(deck_pptx))) is not None
    except Exception:
        return False


def is_divider_continuation(slide_meta: dict[str, Any], deck: dict[str, Any] | None) -> bool:
    """True when an earlier page of the same deck already opens this chapter (same header), i.e. this is a body page."""
    if not deck:
        return False
    if str(slide_meta.get("sub_role") or "") == "chapter_highlight_divider":
        return False  # the TOC repeated with one chapter highlighted is the chapter's own divider
    hdr = str(slide_meta.get("hdr") or "").strip()
    pno = int(slide_meta.get("p", 0) or 0)
    if len(hdr) < 2:
        return False
    for other in deck.get("slides") or []:
        o_p = int(other.get("p", 0) or 0)
        if not (1 < o_p < pno) or str(other.get("hdr") or "").strip() != hdr:
            continue
        if str(other.get("scene") or "") == "toc" or effective_slide_scene(other) == "toc":
            continue  # pages headed like the TOC are not continuations of a chapter
        kicker = _CHAPTER_KICKER_RE.match(hdr)
        titled_kicker = bool(kicker) and len(re.sub(r"[\W\d_]+", "", hdr[kicker.end():])) >= 2
        if divider_structure_ok(other) or titled_kicker:
            # A numbered chapter title ("03 项目成果展示") already shown on an earlier page means this page sits inside
            # that chapter; it cannot be the chapter's opening divider even if its own metadata looks sparse
            # (bank picture counts miss grouped images such as a certificate shelf). A bare number ("04") is not
            # enough: a body page's biggest text can be the same digit as the real divider's.
            return True
    return False



def analyze_slide_tables_meta(
    tables_val: Any,
    slide_meta: dict[str, Any] | None = None,
) -> tuple[int, bool, bool]:
    """Return `(table_count, has_valid_2_to_10_col_table, has_invalid_col_table)`.

    Strictly enforces `2 <= cols <= 10` and rejects slides carrying `> 10`-column Gantt schedule tables
    or `1`-column list tables whenever column dimensions are available. A valid comparison table also needs
    `>= 3` rows when row counts are known (header + 1 row or a 1x1 layout frame compares nothing), and tables on
    a timeline / schedule page (scene `timeline_roadmap` / `roadmap_timeline`, or a Gantt / work-plan title such
    as 甘特 / 进度 / 实施计划 / 里程碑) never count as comparison tables: an 8-column Gantt chart passes the column
    rule. `has_invalid_col_table` stays a column verdict only.
    """
    n_tb, n_cmp, has_invalid = _evaluate_tables(tables_val, slide_meta or {})
    return n_tb, n_cmp > 0, has_invalid


_TIMELINE_TABLE_SCENES = frozenset({"timeline_roadmap", "roadmap_timeline"})


def _is_schedule_table_page(meta: dict[str, Any]) -> bool:
    """A schedule page (gantt / work plan / milestones) holds coloured bars, not values to compare."""
    if str(meta.get("scene") or "") in _TIMELINE_TABLE_SCENES:
        return True
    hdr = str(meta.get("hdr") or "")
    return bool(hdr and (_SCHEDULE_HDR_RE.search(hdr) or _GANTT_OR_NON_COMPARISON_TABLE_RE.search(hdr)))


def _known_table_dims(tables_val: Any, meta: dict[str, Any]) -> tuple[list[tuple[int | None, int]] | None, int]:
    """``(dims, n_tables)`` with ``dims = [(rows or None, cols), ...]``; ``dims`` is None when no sizes are known.

    Measured sizes win: ``table_dims`` (page index / OOXML scan / scientific bank; an empty list means the page
    was measured without tables), then main's scanned ``table_cols`` (with ``table_rows`` when present), then the
    sizes on the bank's table records (``rows``/``r``, ``cols``/``c``)."""
    td = meta.get("table_dims")
    if isinstance(td, (list, tuple)):
        dims_m: list[tuple[int | None, int]] = []
        for d in td:
            if isinstance(d, (list, tuple)) and len(d) >= 2:
                try:
                    dims_m.append((int(d[0]), int(d[1])))
                except (TypeError, ValueError):
                    continue
        if dims_m or not td:
            return dims_m, len(dims_m)
    explicit_cols = meta.get("table_cols")
    if isinstance(explicit_cols, (list, tuple)) and explicit_cols:
        cols_ints = [int(c or 0) for c in explicit_cols]
        rows = meta.get("table_rows")
        rows_ok = isinstance(rows, (list, tuple)) and len(rows) == len(cols_ints)
        return [(int(rows[i] or 0) if rows_ok else None, c) for i, c in enumerate(cols_ints)], len(cols_ints)
    if isinstance(tables_val, (list, tuple)):
        dims_b: list[tuple[int | None, int]] = []
        for item in tables_val:
            if not isinstance(item, dict):
                continue
            c_val = item.get("cols") if item.get("cols") is not None else item.get("c")
            if c_val is None:
                continue
            r_val = item.get("rows") if item.get("rows") is not None else item.get("r")
            try:
                dims_b.append((int(r_val) if r_val is not None and str(r_val).strip() != "" else None, int(c_val or 0)))
            except (TypeError, ValueError):
                continue
        return (dims_b if dims_b else None), len(tables_val)
    return None, _count_meta(tables_val)


def _evaluate_tables(tables_val: Any, meta: dict[str, Any]) -> tuple[int, int, bool]:
    """``(table_count, comparison_table_count, has_invalid_col_table)`` shared by ``analyze_slide_tables_meta`` and
    ``comparison_table_count``."""
    dims, n_tb = _known_table_dims(tables_val, meta)
    if n_tb <= 0:
        return 0, 0, False
    schedule = _is_schedule_table_page(meta)
    if dims is None:
        max_tc = meta.get("max_table_cols")
        if max_tc is not None:
            mc = int(max_tc or 0)
            if mc > 10 or (mc > 0 and mc < 2):
                return n_tb, 0, True
        return n_tb, (0 if schedule else n_tb), False
    cols = [c for _r, c in dims]
    has_wide = any(c > 10 for c in cols)
    has_invalid = has_wide or not any(2 <= c <= 10 for c in cols)
    if has_wide or schedule:
        return n_tb, 0, has_invalid
    n_cmp = sum(1 for r, c in dims if 2 <= c <= 10 and (r is None or r >= 3))
    return n_tb, n_cmp, has_invalid


def has_parallel_portrait_grid(
    pics_or_boxes: list[Any] | tuple[Any, ...],
    *,
    min_count: int = 4,
) -> bool:
    """Detect `>= 4` side-by-side ID/headshot portrait frames (`w < h`, consistent size, row-aligned)."""
    cands: list[tuple[float, float, float, float]] = []
    for item in pics_or_boxes or ():
        if isinstance(item, dict):
            role = str(item.get("role") or "")
            if role in ("backdrop_photo", "donor_backdrop_overlay", "decor_or_icon"):
                continue
            bx = item.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
        elif isinstance(item, (list, tuple)) and len(item) >= 4:
            bx = item
        else:
            continue
        x, y, w, h = float(bx[0]), float(bx[1]), float(bx[2]), float(bx[3])
        if w < 38.0 or w > 175.0 or h < 48.0 or h > 235.0:
            continue
        ar = w / max(1.0, h)
        if 0.50 <= ar <= 0.95:
            cands.append((x, y, w, h))

    if len(cands) < min_count:
        return False

    for i, (_xi, _yi, wi, hi) in enumerate(cands):
        same_size = [
            cands[j]
            for j in range(len(cands))
            if abs(cands[j][2] - wi) / max(wi, cands[j][2]) <= 0.22
            and abs(cands[j][3] - hi) / max(hi, cands[j][3]) <= 0.22
        ]
        if len(same_size) < min_count:
            continue
        # Require distinct horizontal positions arranged in 1-2 aligned rows
        rows: list[list[tuple[float, float, float, float]]] = []
        for bx_s in sorted(same_size, key=lambda b: (b[1], b[0])):
            placed = False
            for r_grp in rows:
                if abs(bx_s[1] - r_grp[0][1]) <= 20.0:
                    if all(abs(bx_s[0] - prev[0]) >= max(24.0, wi * 0.55) for prev in r_grp):
                        r_grp.append(bx_s)
                    placed = True
                    break
            if not placed:
                rows.append([bx_s])
        aligned_total = sum(len(r_grp) for r_grp in rows if len(r_grp) >= 2)
        if any(len(r_grp) >= min_count for r_grp in rows) or aligned_total >= min_count:
            return True
    return False


def is_resume_or_portrait_slide_meta(slide_meta: dict[str, Any]) -> tuple[bool, bool]:
    """Return `(is_resume_or_avatar, has_portrait_grid)` from slide metadata."""
    hdr = str(slide_meta.get("hdr") or "").strip()
    extra_parts = [hdr]
    for k in ("all_text", "sample_text", "text", "title"):
        v = slide_meta.get(k)
        if isinstance(v, str) and v.strip():
            extra_parts.append(v.strip())
    for list_k in ("preview_texts", "texts"):
        lv = slide_meta.get(list_k)
        if isinstance(lv, (list, tuple)):
            extra_parts.extend(str(x).strip() for x in lv if str(x).strip())
    corpus = " ".join(extra_parts).strip()

    n_t = _count_meta(slide_meta.get("n_t"))
    n_pic = _count_meta(slide_meta.get("pics") if "pics" in slide_meta else slide_meta.get("pic"))
    is_resume = bool(_RESUME_OR_AVATAR_RE.search(corpus))
    if not is_resume and n_t >= 18 and bool(_CV_YEAR_RANGE_HDR_RE.match(hdr)):
        is_resume = True
    if not is_resume and n_pic >= 4 and len(_HONORIFIC_TITLE_RE.findall(corpus)) >= 2:
        is_resume = True

    has_p_grid = bool(slide_meta.get("has_portrait_grid")) or int(slide_meta.get("portrait_grid_count") or 0) >= 4
    if not has_p_grid and isinstance(slide_meta.get("pic_boxes"), (list, tuple)):
        has_p_grid = has_parallel_portrait_grid(slide_meta["pic_boxes"])
    return is_resume, has_p_grid


_CN_CHAPTER_NUM_MAP: dict[str, int] = {
    "一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8,
    "壹": 1, "贰": 2, "叁": 3, "肆": 4, "伍": 5, "陆": 6, "柒": 7, "捌": 8,
}
_PART_OR_BADGE_NUM_RE = re.compile(
    r"(?:\b(?:PART|CHAPTER|CH|SECTION)\s*0?([1-8])\b|(?:^|[\s|/【\[（(])0([1-8])(?![.\d%])"
    r"|第\s*([一二三四五六七八壹贰叁肆伍陆柒捌1-8])\s*[章节部分篇]"
    r"|(?:^|[\s|/])([一二三四五六七八壹贰叁肆伍陆柒捌])\s*[、.．])",
    re.IGNORECASE,
)


def has_monotonic_chapter_list(
    corpus: str,
    slot_texts: Sequence[str] | None = None,
    *,
    min_chapters: int = 3,
) -> bool:
    """Return True when slide text exhibits a clean monotonic chapter list (`01..0K` / `PART 1..K`, `K >= 3`)."""
    found_nums: list[int] = []
    for st in (slot_texts or ()):
        s_clean = str(st or "").strip()
        if not s_clean:
            continue
        if re.fullmatch(r"0?[1-8]", s_clean):
            found_nums.append(int(s_clean))
            continue
        m_lead = re.match(r"^(?:PART\s*)?0?([1-8])(?![.\d%])(?:[\s.、:：\-—/]+\S+|$)", s_clean, flags=re.IGNORECASE)
        if m_lead:
            found_nums.append(int(m_lead.group(1)))
            continue
        m_cn = re.match(r"^(?:第\s*)?([一二三四五六七八壹贰叁肆伍陆柒捌])(?:\s*[章节部分篇]|[、.．\s]\S+)", s_clean)
        if m_cn and m_cn.group(1) in _CN_CHAPTER_NUM_MAP:
            found_nums.append(_CN_CHAPTER_NUM_MAP[m_cn.group(1)])

    for m in _PART_OR_BADGE_NUM_RE.finditer(str(corpus or "")):
        tok = m.group(1) or m.group(2) or m.group(3) or m.group(4) or ""
        if tok.isdigit():
            found_nums.append(int(tok))
        elif tok in _CN_CHAPTER_NUM_MAP:
            found_nums.append(_CN_CHAPTER_NUM_MAP[tok])

    if not found_nums:
        return False
    uniq_sorted = sorted(set(found_nums))
    if not all(req_i in uniq_sorted for req_i in range(1, min_chapters + 1)):
        return False
    first_pos: dict[int, int] = {}
    for idx_pos, val in enumerate(found_nums):
        if val not in first_pos:
            first_pos[val] = idx_pos
    prefix_k = 0
    for k_i in range(1, 9):
        if k_i in first_pos:
            prefix_k = k_i
        else:
            break
    if prefix_k < min_chapters:
        return False
    positions = [first_pos[k_i] for k_i in range(1, min_chapters + 1)]
    return positions == sorted(positions)


def normalize_scene_sequence(
    scenes: Sequence[str],
    *,
    mode: str = "flagship_3d",
) -> tuple[list[str], list[str]]:
    """Deterministically normalize malformed slide scene sequences while keeping total slide count `N` invariant."""
    raw = [str(s or "").strip() or "general_layout" for s in (scenes or ())]
    n_total = len(raw)
    if n_total <= 1:
        return list(raw), []

    fallback_pool = (
        ("pain_points", "tech_architecture", "process_workflow", "experimental_results", "case_impact", "general_layout")
        if mode == "scientific"
        else ("pain_points", "tech_architecture", "process_workflow", "market_charts", "case_impact", "general_layout")
    )

    def _canon(sc_name: str) -> str:
        return sc_name.strip().lower()

    def _pick_replacement_content(existing: Sequence[str], avoid_neighbors: Sequence[str] = ()) -> str:
        avoid_set = {_canon(x) for x in avoid_neighbors if x}
        used_counts: dict[str, int] = {}
        for x in existing:
            cx = _canon(x)
            used_counts[cx] = used_counts.get(cx, 0) + 1
        ranked = sorted(
            fallback_pool,
            key=lambda cand: (1 if cand in avoid_set else 0, used_counts.get(cand, 0), fallback_pool.index(cand)),
        )
        return ranked[0]

    cur = list(raw)
    repairs: list[str] = []

    # 1. Canonicalize `cover` -> index 0, deduplicate extras
    cover_idxs = [i for i, s in enumerate(cur) if _canon(s) == "cover"]
    if cover_idxs:
        first_cov = cover_idxs[0]
        if len(cover_idxs) > 1:
            for extra_i in cover_idxs[1:]:
                neigh = [cur[extra_i - 1] if extra_i > 0 else "", cur[extra_i + 1] if extra_i + 1 < len(cur) else ""]
                cur[extra_i] = _pick_replacement_content(cur, neigh)
            repairs.append("deduplicated_extra_cover")
        if first_cov != 0:
            cov_tok = cur.pop(first_cov)
            cur.insert(0, cov_tok)
            repairs.append("moved_cover_to_start")

    # 2. Canonicalize `closing` -> index N - 1, deduplicate extras
    closing_idxs = [i for i, s in enumerate(cur) if _canon(s) == "closing"]
    if closing_idxs:
        keep_clos = closing_idxs[-1]
        if len(closing_idxs) > 1:
            for extra_i in closing_idxs[:-1]:
                neigh = [cur[extra_i - 1] if extra_i > 0 else "", cur[extra_i + 1] if extra_i + 1 < len(cur) else ""]
                cur[extra_i] = _pick_replacement_content(cur, neigh)
            repairs.append("deduplicated_extra_closing")
            keep_clos = next(i for i, s in enumerate(cur) if _canon(s) == "closing")
        if keep_clos != n_total - 1:
            clos_tok = cur.pop(keep_clos)
            cur.append(clos_tok)
            repairs.append("moved_closing_to_end")

    # 3. Canonicalize `toc` -> index 1 (if cover at 0) else index 0, deduplicate extras
    has_cover = _canon(cur[0]) == "cover"
    has_closing = n_total >= 2 and _canon(cur[-1]) == "closing"
    want_toc = 1 if has_cover else 0
    max_toc_slot = (n_total - 1) if has_closing else n_total
    toc_idxs = [i for i, s in enumerate(cur) if _canon(s) == "toc"]
    if toc_idxs:
        if want_toc >= max_toc_slot:
            for extra_i in toc_idxs:
                cur[extra_i] = _pick_replacement_content(cur)
            repairs.append("converted_unplaceable_toc")
        else:
            if len(toc_idxs) > 1:
                for extra_i in toc_idxs[1:]:
                    neigh = [cur[extra_i - 1] if extra_i > 0 else "", cur[extra_i + 1] if extra_i + 1 < len(cur) else ""]
                    cur[extra_i] = _pick_replacement_content(cur, neigh)
                repairs.append("deduplicated_extra_toc")
            first_toc_now = next(i for i, s in enumerate(cur) if _canon(s) == "toc")
            if first_toc_now != want_toc:
                toc_tok = cur.pop(first_toc_now)
                cur.insert(want_toc, toc_tok)
                repairs.append("moved_toc_after_cover" if has_cover else "moved_toc_to_start")

    # 4. Repair `section_divider` placement inside body slice `[body_start : body_end]`
    has_cover = _canon(cur[0]) == "cover"
    has_closing = n_total >= 2 and _canon(cur[-1]) == "closing"
    body_start = 1 if has_cover else 0
    if body_start < len(cur) and _canon(cur[body_start]) == "toc":
        body_start += 1
    body_end = (n_total - 1) if has_closing else n_total
    body = cur[body_start:body_end]
    m_body = len(body)

    if m_body >= 1 and any(_canon(x) == "section_divider" for x in body):
        max_valid_divs = m_body // 2
        div_positions = [i for i, x in enumerate(body) if _canon(x) == "section_divider"]
        if len(div_positions) > max_valid_divs:
            excess = len(div_positions) - max_valid_divs
            candidates_to_convert: list[int] = []
            for idx_p in reversed(div_positions):
                if idx_p == m_body - 1 or (idx_p > 0 and _canon(body[idx_p - 1]) == "section_divider"):
                    candidates_to_convert.append(idx_p)
            for idx_p in reversed(div_positions):
                if idx_p not in candidates_to_convert:
                    candidates_to_convert.append(idx_p)
            for conv_i in candidates_to_convert[:excess]:
                neigh = [body[conv_i - 1] if conv_i > 0 else "", body[conv_i + 1] if conv_i + 1 < m_body else ""]
                body[conv_i] = _pick_replacement_content(cur, neigh)
            repairs.append("converted_excess_section_divider")

        content_items = [x for x in body if _canon(x) != "section_divider"]
        n_cont = len(content_items)
        if n_cont >= 1:
            div_before = [0] * (n_cont + 1)
            c_cursor = 0
            for item_b in body:
                if _canon(item_b) == "section_divider":
                    div_before[c_cursor] += 1
                else:
                    c_cursor += 1

            if div_before[n_cont] > 0:
                div_before[n_cont - 1] += div_before[n_cont]
                div_before[n_cont] = 0
                repairs.append("swapped_trailing_orphan_section_divider")

            if (
                ("moved_toc_after_cover" in repairs or "moved_toc_to_start" in repairs)
                and div_before[0] == 0
                and any(cnt > 0 for cnt in div_before[1:n_cont])
            ):
                first_div_j = next(j for j in range(1, n_cont) if div_before[j] > 0)
                div_before[first_div_j] -= 1
                div_before[0] += 1
                repairs.append("aligned_first_section_divider_after_toc")

            redistributed = False
            while any(cnt >= 2 for cnt in div_before[:n_cont]):
                src_j = next(j for j in range(n_cont) if div_before[j] >= 2)
                zero_runs: list[tuple[int, int]] = []
                r0: int | None = None
                for k_idx in range(1, n_cont):
                    if div_before[k_idx] == 0:
                        if r0 is None:
                            r0 = k_idx
                    else:
                        if r0 is not None:
                            zero_runs.append((r0, k_idx - 1))
                            r0 = None
                if r0 is not None:
                    zero_runs.append((r0, n_cont - 1))

                after_runs = [zr for zr in zero_runs if zr[0] > src_j]
                before_runs = [zr for zr in zero_runs if zr[1] < src_j]
                overlapping_runs = [zr for zr in zero_runs if zr not in after_runs and zr not in before_runs]

                if after_runs:
                    best_zr = max(after_runs, key=lambda zr: (zr[1] - zr[0] + 1, -zr[0]))
                    chosen_k = best_zr[0] + (best_zr[1] - best_zr[0]) // 2
                elif overlapping_runs:
                    best_zr = max(overlapping_runs, key=lambda zr: zr[1] - zr[0] + 1)
                    chosen_k = best_zr[0] + (best_zr[1] - best_zr[0]) // 2
                elif before_runs:
                    best_zr = max(before_runs, key=lambda zr: (zr[1] - zr[0] + 1, zr[1]))
                    chosen_k = best_zr[0] + (best_zr[1] - best_zr[0]) // 2
                else:
                    chosen_k = 0 if div_before[0] == 0 else next(k for k in range(n_cont) if div_before[k] == 0)

                div_before[src_j] -= 1
                div_before[chosen_k] += 1
                redistributed = True

            if redistributed:
                repairs.append("redistributed_consecutive_section_divider")

            rebuilt_body: list[str] = []
            for j_idx, c_sc in enumerate(content_items):
                for _ in range(div_before[j_idx]):
                    rebuilt_body.append("section_divider")
                rebuilt_body.append(c_sc)
            cur[body_start:body_end] = rebuilt_body

    return cur, repairs


def _catalog_struct_verdict(slide_meta: dict[str, Any], role: str) -> bool | None:
    """Screened flagship deck (``cat_role`` from ``flagship_catalog.apply_flagship_catalog``): the catalog says which
    pages are its TOC / chapter dividers / closing, so it decides those roles. A divider measured on the real file
    as a content page (``div_geo_ok`` False) stays out. None for pages without a catalog role (the rules decide)."""
    cat_role = slide_meta.get("cat_role")
    if not isinstance(cat_role, str):
        return None
    if slide_meta.get("skip") or str(slide_meta.get("scene") or "") in ("template_promo", "instruction_help"):
        return False
    if role == "section_divider" and slide_meta.get("div_geo_ok") is False:
        return False
    return cat_role == role


def is_true_closing_meta(
    slide_meta: dict[str, Any],
    *,
    mode: str = "flagship_3d",
) -> bool:
    """Hard `closing` validator:
    - `p > 1`, `0` charts, `0` tables, `1..5` fillable text slots
    - Rejects 10-20 card achievement grids, patent tables, institution walls, and baked multi-bitmap closing pages
    - Pages of a screened flagship deck follow the catalog (``cat_role``, see ``_catalog_struct_verdict``)
    """
    pno = int(slide_meta.get("p", 0) or 0)
    if pno <= 1:
        return False
    cat = _catalog_struct_verdict(slide_meta, "closing")
    if cat is not None:
        return cat
    orig_sc = str(slide_meta.get("scene") or "")
    if orig_sc in ("cover", "toc", "section_divider", "template_promo", "instruction_help") or bool(slide_meta.get("skip")):
        return False
    if bool(slide_meta.get("has_dead_color_block")):
        return False
    is_resume, has_p_grid = is_resume_or_portrait_slide_meta(slide_meta)
    if is_resume or has_p_grid:
        return False

    n_ch = _count_meta(slide_meta.get("charts"))
    n_tb = _count_meta(slide_meta.get("tables"))
    if n_ch > 0 or n_tb > 0:
        return False

    n_t = _count_meta(slide_meta.get("n_t"))
    fillable_n = int(slide_meta["fillable_slots"]) if slide_meta.get("fillable_slots") is not None else n_t
    hdr = str(slide_meta.get("hdr") or "").strip()
    preview_joined = " ".join(str(x) for x in (slide_meta.get("preview_texts") or []))
    all_txt = str(slide_meta.get("all_text") or "")
    corpus = f"{hdr} {preview_joined} {all_txt}".strip()
    if _NAV_HELP_OR_PROMO_RE.search(corpus) or _PSEUDO_DIVIDER_SHOWCASE_RE.search(corpus) or _CLOSING_DISQUALIFY_HDR_RE.search(corpus):
        return False

    has_thank_marker = bool(_CLOSING_HDR_RE.search(hdr) or _CLOSING_HDR_RE.search(corpus))
    is_sym_closing = bool(slide_meta.get("is_symmetrical_final_closing"))
    is_trusted_closing = orig_sc == "closing" or has_thank_marker or is_sym_closing
    # Reject 0-text / 1-empty-box baked brand slogan bitmaps (e.g. 10-高空外墙清洁无人机 p22 n_t=1 hdr='')
    if fillable_n <= 1 and not corpus:
        return False
    # Allow native designer closing slides with split-char calligraphy titles + metadata pills (slot_contract shields >4 slots automatically),
    # while still rejecting 18-25 slot multi-card achievement grids (e.g. 38-绿之源 20-card wall).
    has_hero_calligraphy = int(slide_meta.get("sc_big") or 0) >= 2 or float(slide_meta.get("max_pt") or 0.0) >= 60.0
    max_closing_slots = 17 if (is_trusted_closing and has_hero_calligraphy) else (7 if is_trusted_closing else 5)
    if not (1 <= fillable_n <= max_closing_slots):
        return False

    u_sum = float(slide_meta.get("u_sum") or 0.0)
    max_closing_u = 230.0 if (has_thank_marker and fillable_n <= 10) else (120.0 if is_trusted_closing else 75.0)
    if u_sum > max_closing_u:
        return False

    if has_thank_marker:
        return True
    if orig_sc != "closing" and not is_sym_closing:
        return False

    has_known_cpics = slide_meta.get("content_pics") is not None
    n_pic = _count_meta(
        slide_meta.get("content_pics")
        if has_known_cpics
        else (slide_meta.get("pics") if "pics" in slide_meta else slide_meta.get("pic"))
    )
    if not corpus and n_pic >= 1:
        return False
    if has_known_cpics:
        return int(slide_meta.get("content_pics") or 0) <= (4 if mode == "scientific" else 6)
    if mode == "scientific":
        return n_pic <= 4
    # In un-enriched flagship catalog metadata, `pic` counts decorative 3D light particles/rings/pedestals (often 10..28)
    return True


def is_true_toc_meta(
    slide_meta: dict[str, Any],
    *,
    mode: str = "flagship_3d",
) -> bool:
    """Hard `toc` validator:
    - `p > 1`, `0` charts, `0` tables, `cxnSp <= 4`
    - Must contain explicit TOC keywords OR a clean monotonic numbered chapter list (`01..0K` / `PART 1..K`, `K >= 3`)
    - Never matches target-customer, financing/equity, problem/pain-point, or university/affiliation pages
    - Rejects partial-highlight / active-chapter TOC slides
    - Pages of a screened flagship deck follow the catalog (``cat_role``, see ``_catalog_struct_verdict``)
    """
    pno = int(slide_meta.get("p", 0) or 0)
    if pno <= 1:
        return False
    cat = _catalog_struct_verdict(slide_meta, "toc")
    if cat is not None:
        return cat
    orig_sc = str(slide_meta.get("scene") or "")
    sub_role = str(slide_meta.get("sub_role") or "")
    if orig_sc in ("cover", "closing", "section_divider", "template_promo", "instruction_help") or bool(slide_meta.get("skip")):
        return False
    if sub_role == "chapter_highlight_divider" or bool(slide_meta.get("is_partial_highlight_toc")) or bool(slide_meta.get("has_dead_color_block")):
        return False

    is_resume, has_p_grid = is_resume_or_portrait_slide_meta(slide_meta)
    if is_resume or has_p_grid:
        return False

    n_ch = _count_meta(slide_meta.get("charts"))
    n_tb = _count_meta(slide_meta.get("tables"))
    if n_ch > 0 or n_tb > 0:
        return False

    hdr = str(slide_meta.get("hdr") or "").strip()
    slot_txts: list[str] = []
    for k_list in ("preview_texts", "texts"):
        lv = slide_meta.get(k_list)
        if isinstance(lv, (list, tuple)):
            slot_txts.extend(str(x).strip() for x in lv if str(x).strip())
    all_txt = str(slide_meta.get("all_text") or "").strip()
    has_full_text = bool(all_txt or slot_txts)
    hdr_corpus = " ".join(part for part in (hdr, " ".join(slot_txts), all_txt) if part).strip()
    has_explicit_hdr_kw = bool(_TOC_HDR_RE.search(hdr) or _TOC_EXPLICIT_KW_RE.search(hdr_corpus))

    # Scientific pathway diagrams on p>=3 have many connectors; authentic p=2 TOCs often use 6..12 horizontal divider lines
    max_cxn = 14 if (pno == 2 and (has_explicit_hdr_kw or (mode != "scientific" and orig_sc == "toc"))) else 4
    if slide_meta.get("cxn_sp") is not None and int(slide_meta.get("cxn_sp") or 0) > max_cxn:
        return False

    if _NAV_HELP_OR_PROMO_RE.search(hdr_corpus):
        return False
    if _PSEUDO_TOC_DIAGRAM_RE.search(hdr) or _PSEUDO_TOC_DIAGRAM_RE.search(hdr_corpus):
        return False
    if _PSEUDO_DIVIDER_SHOWCASE_RE.search(hdr_corpus):
        return False

    if _NON_TOC_CONTENT_HDR_RE.search(hdr) and not has_explicit_hdr_kw:
        return False

    n_t = _count_meta(slide_meta.get("n_t"))
    u_sum = float(slide_meta.get("u_sum") or 0.0)
    n_pic = _count_meta(slide_meta.get("pics") if "pics" in slide_meta else (slide_meta.get("pic") if "pic" in slide_meta else slide_meta.get("n_pic")))
    is_front_explicit_toc = pno in (2, 3) and bool(_TOC_HDR_RE.search(hdr))
    if n_t < 3 or (not is_front_explicit_toc and u_sum > 185.0 and "输入内容" in hdr_corpus) or (u_sum > 145.0 and not has_explicit_hdr_kw):
        return False
    if mode == "scientific" and n_pic >= 8 and not has_explicit_hdr_kw:
        return False
    if mode != "scientific" and n_pic >= 16 and not has_explicit_hdr_kw:
        return False

    has_explicit_kw = has_explicit_hdr_kw
    has_chapters = has_monotonic_chapter_list(hdr_corpus, slot_txts or ([hdr] if hdr else None), min_chapters=3)
    if has_explicit_kw or has_chapters:
        if not has_explicit_hdr_kw and not has_chapters and _NON_TOC_CONTENT_HDR_RE.search(hdr_corpus):
            return False
        return True

    # Authentic designer p=2..3 TOC slides where "目录" is a graphical emblem/icon and text boxes hold 3..6 short chapter titles (e.g. 46-智灾先锋 p2)
    if orig_sc == "toc" and 2 <= pno <= 3 and 4 <= n_t <= 20 and u_sum <= 105.0:
        if not _NON_TOC_CONTENT_HDR_RE.search(hdr):
            short_tokens = [tok for tok in (slot_txts or hdr.split()) if 2 <= len(tok.strip()) <= 12]
            if len(short_tokens) >= 3 or not has_full_text:
                return True
    return False


def is_true_section_divider_meta(
    slide_meta: dict[str, Any],
    *,
    mode: str = "flagship_3d",
) -> bool:
    """Strict `section_divider` whitelist:
    - 0 `<c:chart>`
    - 0 `<a:tbl>`
    - Content photos `<= 1` (never 4/8 certificate shelf or photo wall)
    - Concise fillable text slots: `1..5` slots and total budget `<= 48`
    - Prominent chapter large text / number: `max_pt >= 20pt`
    - Second check on the real layout (page index of ``record_template_geometry``): a page measured as a
      header-bar title / photo page (``div_geo_ok`` False) or continuing a chapter an earlier page already opened
      (``divider_continuation``, see ``mark_divider_continuations``) is no divider; nor is the deck's own TOC page
    - Pages of a screened flagship deck follow the catalog (``cat_role``, see ``_catalog_struct_verdict``)
    - Flagship pages (bank ``pic`` count includes decorative renders): a page labelled with a content scene, or a
      photo wall (``pic`` >= 12), needs a giant chapter mark (``buckets.giant`` / ``sc_big``)
    """
    pno = int(slide_meta.get("p", 0) or 0)
    if pno == 1:  # a meta without a page number (0) is not known to be the cover
        return False
    cat = _catalog_struct_verdict(slide_meta, "section_divider")
    if cat is not None:
        return cat
    orig_sc = str(slide_meta.get("scene") or "")
    if orig_sc in ("cover", "closing", "template_promo", "instruction_help") or bool(slide_meta.get("skip")):
        return False
    if bool(slide_meta.get("has_dead_color_block")):
        return False
    if slide_meta.get("div_geo_ok") is False or slide_meta.get("divider_continuation"):
        return False
    if orig_sc == "toc" and is_true_toc_meta(slide_meta, mode=mode):
        return False  # the deck's main TOC page is not a chapter divider

    hdr = str(slide_meta.get("hdr") or "").strip()
    preview_joined = " ".join(str(x) for x in (slide_meta.get("preview_texts") or []))
    all_txt = str(slide_meta.get("all_text") or "")
    corpus = f"{hdr} {preview_joined} {all_txt}".strip()
    if _NAV_HELP_OR_PROMO_RE.search(corpus) or _CLOSING_HDR_RE.search(hdr) or _PSEUDO_DIVIDER_SHOWCASE_RE.search(corpus):
        return False
    if re.search(r"数据来源|资料来源|图表来源|统计口径", corpus):
        return False
    is_resume, has_p_grid = is_resume_or_portrait_slide_meta(slide_meta)
    if is_resume or has_p_grid:
        return False

    n_ch = _count_meta(slide_meta.get("charts"))
    n_tb = _count_meta(slide_meta.get("tables"))
    if n_ch > 0 or n_tb > 0:
        return False

    giant_mark = (
        _count_meta((slide_meta.get("buckets") or {}).get("giant")) >= 1
        or _count_meta(slide_meta.get("sc_big")) >= 1
    )
    if mode != "scientific" and "pics" not in slide_meta and not giant_mark:
        # Measured on the flagship bank: "一、项目背景" heading a page of photos, or a gallery / award wall under a
        # short heading, is a content page under a chapter header bar, not a divider.
        if orig_sc in _CONTENT_LABELS_FOR_DIVIDER:
            return False
        if _count_meta(slide_meta.get("pic")) >= _FLAGSHIP_DIVIDER_MAX_PIC:
            return False

    if slide_meta.get("fillable_budget_u") is not None:
        budget_u = float(slide_meta["fillable_budget_u"] or 0.0)
    else:
        budget_u = float(slide_meta.get("u_sum") or 0.0)
    max_div_budget = 62.0 if mode == "scientific" else 52.0
    if budget_u > max_div_budget:
        return False

    if slide_meta.get("content_pics") is not None:
        max_cpics = 1 if mode == "scientific" else 2
        if int(slide_meta.get("content_pics") or 0) > max_cpics:
            return False
    else:
        raw_pics = _count_meta(slide_meta.get("pics") if "pics" in slide_meta else slide_meta.get("pic"))
        if mode == "scientific":
            if raw_pics > 3:
                return False
        elif orig_sc != "section_divider" and raw_pics > 5:
            return False

    n_t = _count_meta(slide_meta.get("n_t"))
    has_merged_fillable = slide_meta.get("fillable_slots") is not None
    fillable_n = int(slide_meta["fillable_slots"]) if has_merged_fillable else n_t
    has_split_div_chars = not has_merged_fillable and int(slide_meta.get("sc_big") or 0) >= 2
    max_div_slots = 7 if (mode != "scientific" and has_split_div_chars) else 5
    if not (1 <= fillable_n <= max_div_slots):
        return False

    mpt_val = float(slide_meta.get("max_pt") or 0.0) if slide_meta.get("max_pt") is not None else 0.0
    if slide_meta.get("max_pt") is not None:
        if mode != "scientific" and mpt_val <= 0.0:
            return False
        if mpt_val > 0.0 and mpt_val < 20.0:
            return False

    has_div_ordinal = bool(
        _PART_OR_BADGE_NUM_RE.search(corpus)
        or re.search(r"(?:^|\D)0?[1-8](?:\D|$)|[壹贰叁肆伍陆柒捌]|PART|CHAPTER|SECTION|篇章", corpus, re.IGNORECASE)
    )
    if ("—" in hdr or "--" in hdr) and not has_div_ordinal:
        return False
    if orig_sc != "section_divider" and _NON_TOC_CONTENT_HDR_RE.search(hdr) and not has_div_ordinal:
        return False
    if orig_sc != "section_divider" and not has_div_ordinal and mpt_val < 34.0 and not giant_mark:
        return False

    return True


def slide_meta_satisfies_scene(
    slide_meta: dict[str, Any],
    target_scene: str,
    *,
    mode: str = "flagship_3d",
) -> bool:
    """Hard structural gate preventing mislabeled cover/TOC/divider/closing/Gantt/CV slides from entering mismatched scenes.

    TOC / divider / closing pages must pass the strict validators (``is_true_toc_meta`` /
    ``is_true_section_divider_meta`` / ``is_true_closing_meta``, which follow the flagship catalog where it has a
    say and use the measured page index as a second divider check). Content scenes read the bank label corrected
    by structure and catalog (``effective_slide_scene``); a page the catalog lists as a structure page is never a
    content page.
    """
    pno = int(slide_meta.get("p", 0) or 0)
    raw_sc = str(slide_meta.get("scene") or "")
    orig_sc = effective_slide_scene(slide_meta)
    sub_role = str(slide_meta.get("sub_role") or "")
    hdr = str(slide_meta.get("hdr") or "").strip()
    preview_joined = " ".join(str(x) for x in (slide_meta.get("preview_texts") or []))
    all_txt = str(slide_meta.get("all_text") or "")
    hdr_corpus = f"{hdr} {preview_joined} {all_txt}".strip()
    n_t = _count_meta(slide_meta.get("n_t"))
    n_ch = chart_count(slide_meta)
    n_tb, has_valid_tbl, has_invalid_tbl = analyze_slide_tables_meta(slide_meta.get("tables"), slide_meta)
    n_pic = _count_meta(slide_meta.get("pics") if "pics" in slide_meta else (slide_meta.get("pic") if "pic" in slide_meta else slide_meta.get("n_pic")))
    has_dead_block = bool(slide_meta.get("has_dead_color_block"))
    is_resume, has_p_grid = is_resume_or_portrait_slide_meta(slide_meta)

    if raw_sc in ("template_promo", "instruction_help") or orig_sc in ("template_promo", "instruction_help") or bool(slide_meta.get("skip")):
        return False

    if target_scene == "cover":
        return (pno == 1 or raw_sc == "cover") and not _NAV_HELP_OR_PROMO_RE.search(hdr_corpus)
    if pno == 1:
        return False

    if _NAV_HELP_OR_PROMO_RE.search(hdr_corpus):
        return False

    if target_scene == "closing":
        return is_true_closing_meta(slide_meta, mode=mode)

    if target_scene == "toc":
        return is_true_toc_meta(slide_meta, mode=mode)

    if target_scene == "section_divider":
        return is_true_section_divider_meta(slide_meta, mode=mode)

    if _BACK_MATTER_RE.search(hdr):
        # a reference list / acknowledgements page is back matter, never a content page (r7_thesis: S069 P27
        # 「[序号]主要责任者.文献题名…」 landed as pain_points, P26 「5.4 致谢」 is labelled patents_awards)
        return False
    if isinstance(slide_meta.get("cat_role"), str) and slide_meta.get("cat_role"):
        return False  # the catalog lists this page as the deck's TOC / divider / closing: never a content page
    # The bank's own TOC / divider / closing / cover label keeps a page out of content scenes (v0.6.1), even when its
    # structure says content (a dual-chart page mislabelled TOC): only the screened catalog (cat_role "") frees it.
    catalog_says_content = isinstance(slide_meta.get("cat_role"), str) and not slide_meta.get("cat_role")

    # For ALL content scenes: strictly forbid cover, closing, TOC, promo/help, dead blocks, or 1-2 box section divider pages!
    if (
        orig_sc in ("cover", "closing", "toc", "section_divider", "template_promo", "instruction_help")
        or (not catalog_says_content and raw_sc in ("cover", "closing", "toc", "section_divider"))
        or sub_role == "chapter_highlight_divider"
        or bool(slide_meta.get("is_partial_highlight_toc"))
        or has_dead_block
    ):
        return False
    if _CLOSING_HDR_RE.search(hdr) or _TOC_HDR_RE.search(hdr):
        return False
    if n_t <= 2 and n_ch == 0 and n_tb == 0:
        return False

    if target_scene in _RESUME_FORBIDDEN_SCENES and is_resume:
        return False
    if target_scene in _PORTRAIT_GRID_FORBIDDEN_SCENES and has_p_grid:
        return False

    if target_scene in _WORKFLOW_TIMELINE_SCENES:
        if n_ch >= 2:
            return False
        return n_t >= 4 and n_ch <= 1

    if target_scene == "comparison_table":
        if has_invalid_tbl or _GANTT_OR_NON_COMPARISON_TABLE_RE.search(hdr_corpus):
            return False
        # Guard un-enriched scientific avatar-above-table slides (e.g. 6 headshots + 1 table on 长江学者 p16)
        if mode == "scientific" and slide_meta.get("content_pics") is None and n_pic >= 5:
            return False
        return n_tb >= 1 and has_valid_tbl

    if target_scene == "market_charts":
        return n_ch >= 1

    if target_scene in ("finance_equity", "financial_plan"):
        if has_invalid_tbl:
            return False
        return n_ch >= 1 or (n_tb >= 1 and has_valid_tbl) or n_t >= 6

    if target_scene in ("experimental_results", "experiment_validation", "ablation_study"):
        if has_invalid_tbl:
            return False
        return n_ch >= 1 or (n_tb >= 1 and has_valid_tbl) or (n_pic >= 1 and n_t >= 4) or n_t >= 6

    return n_t >= 4 or (n_t >= 2 and (n_ch + n_tb + n_pic) >= 1)


_NON_CONTENT_SCENES = frozenset({"cover", "closing", "toc", "section_divider", "template_promo", "instruction_help"})


def chart_count(slide_meta: dict[str, Any]) -> int:
    """Chart containers on a page: the measured count when the page was indexed, else the bank's."""
    if slide_meta.get("idx_charts") is not None:
        return int(slide_meta["idx_charts"])
    return _count_meta(slide_meta.get("charts"))


_SCHEDULE_HDR_RE = re.compile(r"甘特|进度|年度计划|实施计划|时间安排|日程|时间节点|里程碑")


def comparison_table_count(slide_meta: dict[str, Any]) -> int:
    """Tables fit to compare things, by the same rule as ``analyze_slide_tables_meta``: 2-10 columns and (when row
    counts are known) >= 3 rows; a page holding a wider Gantt table counts none, and so does a timeline / schedule
    page (gantt / work plan title or timeline scene). Measured / scanned sizes (``table_dims``, ``table_cols``)
    win; then the bank's table sizes; with no sizes at all, the raw table count."""
    return _evaluate_tables(slide_meta.get("tables"), slide_meta)[1]


def reuse_anchor_layout_candidates(
    slides: list[dict[str, Any]],
    target_scene: str,
    *,
    mode: str,
    reuse_counts: dict[int, int],
    is_help: Any = None,
) -> list[dict[str, Any]]:
    """Rank the anchor deck's own pages for re-use once every fitting page is already placed.

    Keeps a deck on its single master instead of borrowing from other templates. Pages that structurally
    satisfy the scene come first, then generic content layouts; the least re-used page wins ties.
    """
    def _help(s: dict[str, Any]) -> bool:
        if s.get("scene") in ("instruction_help", "template_promo") or s.get("skip"):
            return True
        return bool(is_help(s)) if callable(is_help) else False

    pool: list[tuple[int, int, float, dict[str, Any]]] = []
    for s in slides or []:
        if _help(s):
            continue
        pno = int(s.get("p", 0) or 0)
        orig_sc = str(s.get("scene") or "")
        if target_scene == "cover":
            if pno != 1:
                continue
            fits = 1
        elif target_scene == "closing":
            if _count_meta(s.get("tables")) or _count_meta(s.get("charts")):
                continue
            if not (pno == 1 or orig_sc == "closing" or slide_meta_satisfies_scene(s, "closing", mode=mode)):
                continue
            fits = 1 if orig_sc == "closing" else 0
        elif target_scene in ("toc", "section_divider"):
            if pno == 1 or not slide_meta_satisfies_scene(s, target_scene, mode=mode):
                continue
            fits = 1
        else:
            if pno == 1 or orig_sc in _NON_CONTENT_SCENES:
                continue
            fits = 1 if slide_meta_satisfies_scene(s, target_scene, mode=mode) else 0
            if not fits and _count_meta(s.get("n_t")) < 4:
                continue
            # A chart / table scene re-uses a page that really holds a chart / comparison table first.
            if target_scene in ("market_charts", "experimental_results") and chart_count(s):
                fits = 2
            elif target_scene == "comparison_table" and comparison_table_count(s):
                fits = 2
        pool.append((reuse_counts.get(pno, 0), -fits, -float(s.get("cool_score", 0.0) or 0.0), s))
    # Structure fit first, then the least re-used page, then craft score.
    pool.sort(key=lambda z: (z[1], z[0], z[2], int(z[3].get("p", 0) or 0)))
    return [z[3] for z in pool]


def assembly_policy_summary(
    plan_slides: list[dict[str, Any]],
    *,
    max_donors: int,
    requested: int,
) -> dict[str, Any]:
    """Describe how strictly a plan kept to one template, for the contract and the scaffold review."""
    donor_decks = sorted({
        str(ps.get("deck_name") or "")
        for ps in plan_slides
        if ps.get("source_role") == "donor" and ps.get("deck_name")
    })
    seen: dict[tuple[str, int], int] = {}
    for ps in plan_slides:
        key = (str(ps.get("deck_name") or ""), int(ps.get("orig_p") or 0))
        seen[key] = seen.get(key, 0) + 1
    reused = sorted({op for (_dn, op), n in seen.items() if n > 1})
    return {
        "max_donors": int(max_donors),
        "anchor_only": int(max_donors) <= 0,
        "donor_decks": donor_decks,
        "unique_decks": 1 + len(donor_decks),
        "requested_slides": int(requested),
        "planned_slides": len(plan_slides),
        "reused_anchor_layouts": reused,
    }


def align_requested_to_plan(requested_scenes: Sequence[str], plan: dict[str, Any] | None) -> list[int | None]:
    """Brief-mode page-count guard: for every planned slide (``plan["slides"]`` in order), the 0-based index of the
    requested page it serves, or None when no requested page matches.

    Planners may place fewer pages than were requested: a TOC / divider the anchor lacks is skipped
    (``assembly_policy.scene_gaps`` with a 1-based ``requested_index``) or omitted (main's
    ``omitted_unsupported_section_divider``), and TOC / closing may be moved (``normalize_scene_sequence``). Code
    that pairs requested pages (brief slides, outline pages, item / photo counts) with planned slides must go
    through this instead of assuming equal lengths (``zip(..., strict=True)`` crashed on such briefs).
    """
    req = [str(s or "").strip() for s in requested_scenes or ()]
    p = plan if isinstance(plan, dict) else {}
    plan_slides = [s for s in (p.get("slides") or []) if isinstance(s, dict)]
    policy = p.get("assembly_policy") if isinstance(p.get("assembly_policy"), dict) else {}
    gaps: set[int] = set()
    for g in (policy.get("scene_gaps") or p.get("scene_gaps") or []):
        try:
            gaps.add(int(g.get("requested_index")) - 1)
        except (AttributeError, TypeError, ValueError):
            continue
    kept = [i for i in range(len(req)) if i not in gaps]
    try:
        from .cool_bank import SCENE_ALIASES as aliases
    except Exception:  # noqa: BLE001
        aliases = {}

    def _fits(i: int, ps: dict[str, Any]) -> bool:
        tgt = str(ps.get("target_scene") or "")
        r = req[i]
        return tgt in (r, r.lower(), aliases.get(r, r), aliases.get(r.lower(), r))

    if len(kept) == len(plan_slides) and all(_fits(i, ps) for i, ps in zip(kept, plan_slides)):
        return list(kept)
    # Ordered matching: each planned slide takes the next unused requested page of its scene.
    out: list[int | None] = []
    used: set[int] = set()
    cursor = 0
    for ps in plan_slides:
        hit = next((i for i in kept if i >= cursor and i not in used and _fits(i, ps)), None)
        if hit is None:  # moved page (TOC / closing): any unused requested page of that scene
            hit = next((i for i in kept if i not in used and _fits(i, ps)), None)
        if hit is not None:
            used.add(hit)
            cursor = max(cursor, hit + 1)
        out.append(hit)
    return out


def requested_items_for_plan(
    items: Sequence[Any], requested_scenes: Sequence[str], plan: dict[str, Any] | None, *, fill: Any = None
) -> list[Any]:
    """``items`` (one per requested page) re-ordered to the planned slides via ``align_requested_to_plan``; a slide
    no requested page maps to gets ``fill``. The result always has one entry per planned slide."""
    seq = list(items or ())
    return [seq[i] if (i is not None and i < len(seq)) else fill for i in align_requested_to_plan(requested_scenes, plan)]


def verify_contract_scene_structures(contract: dict[str, Any]) -> list[dict[str, Any]]:
    """Inspect real extracted OOXML `contract['slides']` to verify every slide's physical structure fits `target_scene`."""
    slides = contract.get("slides") or []
    total_slides = len(slides)
    slide_scene_meta = {
        int(item["slide"]): item
        for item in (contract.get("slide_scenes") or [])
        if isinstance(item, dict) and "slide" in item
    }
    scene_map = {
        s_k: str(item.get("target_scene") or "")
        for s_k, item in slide_scene_meta.items()
    }
    anchor_meta = contract.get("anchor_deck") or {}
    single_master_locked = bool(anchor_meta.get("single_master_locked"))
    sw_pt, sh_pt = (contract.get("slide_size_pt") or [960.0, 540.0])[:2]

    ooxml_by_slide: dict[int, dict[str, Any]] = {}
    raw_src_pptx = contract.get("source_pptx")
    if isinstance(raw_src_pptx, (str, Path)) and str(raw_src_pptx).strip():
        src_p = Path(raw_src_pptx)
        if src_p.is_file():
            ooxml_by_slide = inspect_pptx_slides_ooxml(src_p)

    issues: list[dict[str, Any]] = []
    for sl in slides:
        s_no = int(sl["slide"])
        sc_item = slide_scene_meta.get(s_no) or {}
        sc = scene_map.get(s_no, "cover" if s_no == 1 else ("closing" if s_no == total_slides else ""))
        orig_p = int(sc_item.get("orig_p") or 0)
        ooxml_s = ooxml_by_slide.get(s_no) or {}

        vis_slots = [
            s for s in (sl.get("slots") or [])
            if (s.get("box_pt") or [0, 0, 0, 0])[0] < sw_pt - 2.0
            and (s.get("box_pt") or [0, 0, 0, 0])[1] < sh_pt - 2.0
        ]
        real_charts = [c for c in (sl.get("charts") or []) if not c.get("is_decorative")]
        real_tables = list(sl.get("tables") or [])
        all_pics = list(sl.get("replaceable_pics") or [])
        content_pics = [p for p in all_pics if p.get("role") == "content_photo"]
        joined_sample = " ".join(str(s.get("text") or "").strip() for s in vis_slots[:6]).strip()
        all_slide_text = " ".join(str(s.get("text") or "").strip() for s in vis_slots).strip()
        if ooxml_s.get("all_text"):
            all_slide_text = f"{all_slide_text} {ooxml_s['all_text']}".strip()

        if sc == "closing":
            if real_tables or real_charts:
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "data_table_or_chart_in_closing_scene",
                    "basis": "structure",
                    "detail": f"第 {s_no} 页目标场景为 closing（封底致谢页），但实际混入了数据表格({len(real_tables)})或图表({len(real_charts)})",
                })
                continue
            anc_n_slides = int(anchor_meta.get("n_slides") or 0)
            is_synth_closing = str(sc_item.get("source_role") or "") == "anchor_synth"
            if not is_synth_closing and orig_p == 1 and total_slides >= 2 and (anc_n_slides == 0 or anc_n_slides > total_slides):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "cover_reused_as_closing_scene",
                    "basis": "layout",
                    "detail": f"第 {s_no} 页封底直接复用了 p1 封面页，违反独立封底规范",
                })
                continue
            clos_followers: set[str] = set()
            for cl in (sl.get("char_clusters") or []):
                if cl.get("cluster_kind") == "merged_title":
                    for fid in (cl.get("follower_slot_ids") or []):
                        clos_followers.add(str(fid))
            clos_fillable = [
                s for s in vis_slots
                if str(s.get("slot_id") or "") not in clos_followers
                and str(s.get("role_hint") or "") not in ("nav_tab", "footer")
            ]
            if len(clos_fillable) > 16 or _PSEUDO_DIVIDER_SHOWCASE_RE.search(all_slide_text) or _CLOSING_DISQUALIFY_HDR_RE.search(joined_sample):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "dense_cards_in_closing_scene",
                    "basis": "layout",
                    "detail": f"第 {s_no} 页封底包含 {len(clos_fillable)} 个可填文本框或成果墙文案（封底不应使用多卡片成果墙）",
                })
                continue

        if sc == "section_divider":
            # Every divider finding is reason "fake_section_divider"; ``kind`` names the check and ``basis`` says
            # how to act: "structure" (table / chart) and "layout" (photo shelf, header-bar title measured on the
            # real page, too many / too small text boxes) are repaired by swap-slide; "pictures" and "text"
            # (assembly-time template text volume) only warn.
            div_issue: dict[str, Any] | None = None
            eff_cpics = max(len(content_pics), int(ooxml_s.get("content_pics") or 0))
            body_chars = len(re.sub(r"\s+", "", all_slide_text))
            if real_charts or real_tables:
                div_issue = {
                    "kind": "table_or_chart_in_section_divider",
                    "basis": "structure",
                    "detail": f"第 {s_no} 页目标场景为 section_divider（章节过渡页），但混入了图表({len(real_charts)})或表格({len(real_tables)})",
                }
            elif eff_cpics > 2 or has_parallel_portrait_grid(all_pics) or bool(ooxml_s.get("has_portrait_grid")):
                div_issue = {
                    "kind": "cert_shelf_or_multi_pic_in_section_divider",
                    "basis": "layout",
                    "detail": f"第 {s_no} 页目标场景为 section_divider，但包含 {eff_cpics} 张内容图/证书架，非章节过渡页",
                }
            if div_issue is None:
                # Highlight-TOC chapter pages (a TOC copy with one entry lit) are judged as TOCs, not by their type
                # sizes. The TOC heading must be a box of its own ("add your content" placeholder text is no TOC).
                has_toc_heading = any(
                    _TOC_WORD_RE.fullmatch(re.sub(r"\s+", "", str(s.get("text") or ""))) for s in vis_slots
                )
                if not has_toc_heading and divider_geometry_ok(sl, (sw_pt, sh_pt)) is False:
                    div_issue = {
                        "kind": "header_bar_layout_in_section_divider",
                        "basis": "layout",
                        "detail": (
                            f"第 {s_no} 页目标场景为 section_divider（章节过渡页），但最大文字是顶部标题栏或字号偏小，"
                            "实测为内容页版式"
                        ),
                    }
            if div_issue is not None:
                issues.append({"slide": s_no, "target_scene": sc, "reason": "fake_section_divider", **div_issue})
                continue
            follower_ids: set[str] = set()
            for cl in (sl.get("char_clusters") or []):
                if cl.get("cluster_kind") == "merged_title":
                    for fid in (cl.get("follower_slot_ids") or []):
                        follower_ids.add(str(fid))
            fillable_slots = [
                s for s in vis_slots
                if str(s.get("slot_id") or "") not in follower_ids
                and str(s.get("role_hint") or "") not in ("nav_tab", "footer", "toc_fixed")
            ]
            fillable_budget = sum(
                float((s.get("budget_u") or [0.0, float(s.get("orig_u") or 0.0)])[1])
                for s in fillable_slots
            )
            max_slot_pt = max([float(s.get("max_pt") or 0.0) for s in vis_slots] or [float(ooxml_s.get("max_pt") or 0.0)])
            # A big-number divider with one description line (D137: 72pt numeral, title, ~40-char blurb) runs past
            # 64 units; so does a template's own divider page the pool lists (source_role anchor).
            native_div = str((slide_scene_meta.get(s_no) or {}).get("source_role") or "") == "anchor"
            budget_cap = 110.0 if (native_div or (len(fillable_slots) <= 4 and max_slot_pt >= 40.0)) else 64.0
            if _PSEUDO_DIVIDER_SHOWCASE_RE.search(all_slide_text) or (
                not (1 <= len(fillable_slots) <= 7)
                or fillable_budget > budget_cap
                or (max_slot_pt > 0.0 and max_slot_pt < 20.0)
            ):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "fake_section_divider",
                    "kind": "pseudo_section_divider",
                    "basis": "layout",
                    "detail": (
                        f"第 {s_no} 页伪章节过渡页：可填槽位={len(fillable_slots)} (需1..7)，"
                        f"总预算={fillable_budget:.1f} (需<={budget_cap:.0f})，最大字号={max_slot_pt:.1f}pt (需>=20pt)"
                    ),
                })
                continue
            photos = len(content_pics) >= 2
            if photos or len(vis_slots) > 14 or body_chars > 130:
                # Two framed photos or a lot of template text: reported, not repaired (the text is the template's
                # placeholder text from assembly time, not what will finally be written).
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "fake_section_divider",
                    "kind": "dense_section_divider",
                    "basis": "pictures" if photos else "text",
                    "detail": (
                        f"第 {s_no} 页目标场景为 section_divider（章节过渡页），但实际像内容页："
                        f"内容图{len(content_pics)}/文字框{len(vis_slots)}/字数{body_chars}"
                    ),
                })
                continue

        if sc == "toc":
            if real_charts or real_tables:
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "fake_toc",
                    "kind": "table_or_chart_in_toc_scene",
                    "basis": "structure",
                    "detail": f"第 {s_no} 页目录页混入了图表({len(real_charts)})或表格({len(real_tables)})，实际是内容/图示页",
                })
                continue
            vis_texts = [str(s.get("text") or "").strip() for s in vis_slots if str(s.get("text") or "").strip()]
            lead_hdr = vis_texts[0] if vis_texts else ""
            joined_no_space = "".join(t for t in vis_texts if len(t) == 1)
            has_toc_kw_live = bool(
                any(_TOC_HDR_RE.search(vt) for vt in vis_texts)
                or _TOC_EXPLICIT_KW_RE.search(all_slide_text)
                or ("目录" in joined_no_space)
            )
            has_toc_ch_live = has_monotonic_chapter_list(all_slide_text, vis_texts, min_chapters=3)
            eff_mode_v = str(contract.get("mode") or "flagship_3d")
            max_cxn_live = 14 if (has_toc_kw_live or (eff_mode_v != "scientific" and orig_p in (2, 3))) else 4
            if int(ooxml_s.get("cxn_sp") or 0) > max_cxn_live or _PSEUDO_TOC_DIAGRAM_RE.search(joined_sample) or _PSEUDO_TOC_DIAGRAM_RE.search(all_slide_text):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "flowchart_or_diagram_in_toc_scene",
                    "basis": "structure",
                    "detail": f"第 {s_no} 页目录页实际为科研流程图/机制图 (cxnSp={ooxml_s.get('cxn_sp', 0)})",
                })
                continue
            if bool(ooxml_s.get("has_dead_color_block")):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "dead_color_block_in_toc_scene",
                    "basis": "layout",
                    "detail": f"第 {s_no} 页目录页含大面积未暴露纯色死块 (#FFC000/#00B0F0)",
                })
                continue
            if bool(ooxml_s.get("is_partial_highlight_toc")):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "partial_highlight_divider_in_toc_scene",
                    "basis": "layout",
                    "detail": f"第 {s_no} 页目录页为单章高亮其余发灰的局部过渡页",
                })
                continue
            is_authentic_p2_short_toc = (
                orig_p in (2, 3)
                and 3 <= len(vis_texts) <= 18
                and sum(cjk_units(vt) for vt in vis_texts) <= 115.0
                and sum(1 for vt in vis_texts if 2 <= len(vt) <= 12) >= 3
                and not _NON_TOC_CONTENT_HDR_RE.search(lead_hdr)
            )
            if (not has_toc_kw_live and not has_toc_ch_live and not is_authentic_p2_short_toc) or (
                _NON_TOC_CONTENT_HDR_RE.search(lead_hdr) and not has_toc_kw_live
            ):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "non_toc_content_in_toc_scene",
                    "basis": "layout",
                    "detail": f"第 {s_no} 页目录页缺少目录标识或有序章节列表，实际内容为正文页 ({joined_sample[:28]})",
                })
                continue
            if len(content_pics) >= 2 or len(vis_slots) > 24:
                # Framed photos or very many text boxes on a TOC: reported, not repaired.
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "fake_toc",
                    "kind": "dense_toc",
                    "basis": "pictures" if len(content_pics) >= 2 else "text",
                    "detail": (
                        f"第 {s_no} 页目标场景为 toc（目录页），但实际像内容/图示页："
                        f"内容图{len(content_pics)}/文字框{len(vis_slots)}"
                    ),
                })
                continue

        if sc in _CONTENT_SCENES or (s_no not in (1, total_slides) and sc not in ("cover", "toc", "closing", "section_divider")):
            if _NAV_HELP_OR_PROMO_RE.search(all_slide_text):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "nav_help_or_promo_in_content_scene",
                    "detail": f"第 {s_no} 页目标场景为 {sc}，但实际抽到了模板导航帮助/使用说明/图标版权页",
                })
                continue
            if _CLOSING_HDR_RE.search(joined_sample) and len(vis_slots) <= 5 and not real_charts and not real_tables:
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "closing_slide_in_content_scene",
                    "detail": f"第 {s_no} 页目标场景为 {sc}，但实际抽到了致谢/封底页 ({joined_sample[:24]})",
                })
                continue
            if _TOC_HDR_RE.search(joined_sample) and not real_charts and not real_tables and len(vis_slots) <= 10:
                # Check if top display word is literally 目录
                lead_txts = [str(s.get("text") or "").strip() for s in vis_slots[:3]]
                if any(t in ("目录", "汇报目录", "CONTENTS", "CONTENT") for t in lead_txts) or "".join(lead_txts[:2]) == "目录":
                    issues.append({
                        "slide": s_no,
                        "target_scene": sc,
                        "reason": "toc_slide_in_content_scene",
                        "detail": f"第 {s_no} 页目标场景为 {sc}，但实际抽到了目录页",
                    })
                    continue
            if len(vis_slots) <= 2 and not real_charts and not real_tables:
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "cover_or_divider_in_content_scene",
                    "detail": f"第 {s_no} 页目标场景为 {sc}，但实际仅有 {len(vis_slots)} 个文字框且无图表/表格（疑似封面或章节过渡页）",
                })
                continue
            has_resume_kw = bool(_RESUME_OR_AVATAR_RE.search(all_slide_text)) or (
                len(vis_slots) >= 18 and bool(_CV_YEAR_RANGE_HDR_RE.match(joined_sample))
            )
            has_p_grid = has_parallel_portrait_grid(all_pics) or bool(ooxml_s.get("has_portrait_grid"))
            if (sc in _RESUME_FORBIDDEN_SCENES and has_resume_kw) or (sc in _PORTRAIT_GRID_FORBIDDEN_SCENES and has_p_grid):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "resume_or_portrait_wall_in_content_scene",
                    "detail": f"第 {s_no} 页目标场景为 {sc}，但命中个人简历/师资头像/多证件照版式",
                })
                continue

        if sc in _WORKFLOW_TIMELINE_SCENES and len(real_charts) >= 2:
            issues.append({
                "slide": s_no,
                "target_scene": sc,
                "reason": "kpi_charts_in_workflow_scene",
                "detail": f"第 {s_no} 页目标场景为 {sc}（有序步骤/时间轴场景），但实际混入了 {len(real_charts)} 张图表的 KPI 多图看板",
            })
        elif sc == "comparison_table":
            _tb_cnt, has_valid_tbl, has_invalid_tbl = analyze_slide_tables_meta(real_tables, ooxml_s)
            if real_tables and has_invalid_tbl:
                cols_desc = [int(t.get("cols") or t.get("c") or 0) for t in real_tables if isinstance(t, dict)] or list(ooxml_s.get("table_cols") or [])
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "gantt_or_invalid_cols_in_comparison_table",
                    "basis": "structure",
                    "detail": (
                        f"第 {s_no} 页 comparison_table 表格列数 {cols_desc} 不在 2..10 合法对比表区间"
                        "（疑似甘特图进度宽表，写入对比数据会被压成单字宽竖条）"
                    ),
                })
            elif real_tables and not has_valid_tbl:
                rows_desc = [int(t.get("rows") or t.get("r") or 0) for t in real_tables if isinstance(t, dict)] or list(ooxml_s.get("table_rows") or [])
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "comparison_table_too_few_rows",
                    "basis": "layout",
                    "detail": f"第 {s_no} 页 comparison_table 表格行数 {rows_desc} 不足 3 行（表头 + 1 行或版式框），无法承载对比",
                })
            elif not real_tables and len(vis_slots) < 7:
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "comparison_table_missing_structure",
                    "detail": f"第 {s_no} 页目标场景为 comparison_table，但无原生表格且文字槽位仅 {len(vis_slots)} 个，无法承载多维对比",
                })
            elif not real_tables and not single_master_locked:
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "comparison_table_missing_native_tbl",
                    "detail": f"第 {s_no} 页目标场景为 comparison_table，但缺少原生 <a:tbl> 表格",
                })
        elif sc == "market_charts" and not real_charts and not (single_master_locked and int(anchor_meta.get("total_charts", 1) or 0) == 0):
            issues.append({
                "slide": s_no,
                "target_scene": sc,
                "reason": "chart_scene_missing_chart",
                "detail": f"第 {s_no} 页目标场景为 market_charts，但未包含原生 <c:chart> 图表",
            })
        elif sc in ("market_charts", "finance_equity", "financial_plan") and not real_charts and not real_tables and len(vis_slots) < 5:
            issues.append({
                "slide": s_no,
                "target_scene": sc,
                "reason": "chart_scene_missing_chart",
                "detail": f"第 {s_no} 页目标场景为 {sc}，但无图表/表格且槽位不足",
            })
        elif sc == "toc" and len(vis_slots) < 3:
            issues.append({
                "slide": s_no,
                "target_scene": sc,
                "reason": "toc_too_sparse",
                "detail": f"第 {s_no} 页目录页仅 {len(vis_slots)} 个槽位，缺少章节条目",
            })
        elif len(vis_slots) == 0 and not real_charts and not real_tables and not content_pics:
            issues.append({
                "slide": s_no,
                "target_scene": sc,
                "reason": "empty_uneditable_slide",
                "detail": f"第 {s_no} 页无任何可编辑文字框、图表或内容图槽位",
            })

    return issues


_REL_TYPE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
_REL_TYPE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"


def _hex_lum(hex_rgb: str) -> float:
    hx = str(hex_rgb or "FFFFFF").lstrip("#")
    if len(hx) != 6:
        return 1.0
    try:
        r, g, b = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
        return (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0
    except Exception:
        return 1.0


def _resolve_scheme_colors(zmap: dict[str, bytes]) -> dict[str, str]:
    cmap = {"bg1": "lt1", "tx1": "dk1", "bg2": "lt2", "tx2": "dk2"}
    for k, blob in zmap.items():
        if k.startswith("ppt/slideMasters/slideMaster") and k.endswith(".xml"):
            try:
                mr = ET.fromstring(blob)
                cm = mr.find(f"{{{P_NS}}}clrMap")
                if cm is not None:
                    for ak, av in cm.attrib.items():
                        cmap[ak] = av
                break
            except Exception:
                pass
    scheme: dict[str, str] = {"lt1": "FFFFFF", "dk1": "000000"}
    for k in sorted(zmap):
        if k.startswith("ppt/theme/theme") and k.endswith(".xml"):
            try:
                th = ET.fromstring(zmap[k])
                cs = th.find(f".//{{{A_NS}}}clrScheme")
                if cs is not None:
                    for ch in cs:
                        nm = ch.tag.split("}")[-1]
                        srgb = ch.find(f"{{{A_NS}}}srgbClr")
                        sysc = ch.find(f"{{{A_NS}}}sysClr")
                        if srgb is not None and srgb.get("val"):
                            scheme[nm] = srgb.get("val", "").upper()
                        elif sysc is not None and sysc.get("lastClr"):
                            scheme[nm] = sysc.get("lastClr", "").upper()
                break
            except Exception:
                pass
    for k, v in list(cmap.items()):
        if v in scheme:
            scheme[k] = scheme[v]
    return scheme


def _resolve_clr_parent(node: ET._Element | None, scheme: dict[str, str]) -> tuple[str, float] | None:
    if node is None:
        return None
    srgb = node.find(f"{{{A_NS}}}srgbClr")
    if srgb is not None and srgb.get("val"):
        return apply_color_transforms(srgb.get("val", "FFFFFF"), list(srgb))
    sc = node.find(f"{{{A_NS}}}schemeClr")
    if sc is not None and sc.get("val"):
        base = scheme.get(sc.get("val", ""))
        if base:
            return apply_color_transforms(base, list(sc))
    sysc = node.find(f"{{{A_NS}}}sysClr")
    if sysc is not None and sysc.get("lastClr"):
        return apply_color_transforms(sysc.get("lastClr", "FFFFFF"), list(sysc))
    pr = node.find(f"{{{A_NS}}}prstClr")
    if pr is not None:
        val = (pr.get("val") or "").lower()
        if val == "white":
            return apply_color_transforms("FFFFFF", list(pr))
        if val == "black":
            return apply_color_transforms("000000", list(pr))
    return None


def _resolve_container_fill(
    container: ET._Element | None,
    scheme: dict[str, str],
    rmap: dict[str, str],
    zmap: dict[str, bytes],
) -> tuple[str, float] | None:
    if container is None or container.find(f"{{{A_NS}}}noFill") is not None:
        return None
    sf = container.find(f"{{{A_NS}}}solidFill")
    if sf is not None:
        return _resolve_clr_parent(sf, scheme)
    stops = container.findall(f"{{{A_NS}}}gradFill/{{{A_NS}}}gsLst/{{{A_NS}}}gs")
    if stops:
        effs = [c for gs in stops if (c := _resolve_clr_parent(gs, scheme)) is not None]
        if effs:
            r = round(sum(int(h[0:2], 16) for h, _ in effs) / len(effs))
            g = round(sum(int(h[2:4], 16) for h, _ in effs) / len(effs))
            b = round(sum(int(h[4:6], 16) for h, _ in effs) / len(effs))
            return (f"{r:02X}{g:02X}{b:02X}", sum(a for _, a in effs) / len(effs))
    bf = container.find(f"{{{A_NS}}}blipFill/{{{A_NS}}}blip")
    if bf is not None:
        mp = rmap.get(bf.get(f"{{{R_NS}}}embed", ""), "")
        if mp and mp in zmap:
            try:
                with Image.open(io.BytesIO(zmap[mp])) as im:
                    arr = np.asarray(im.convert("RGBA").resize((32, 18)), dtype=np.float32)
                    a_m = float(arr[..., 3].mean() / 255.0)
                    vis = arr[..., 3] >= 32
                    if a_m > 0.1 and vis.any():
                        rm = round(float(arr[..., 0][vis].mean()))
                        gm = round(float(arr[..., 1][vis].mean()))
                        bm = round(float(arr[..., 2][vis].mean()))
                        return (f"{rm:02X}{gm:02X}{bm:02X}", a_m)
            except Exception:
                pass
    return None


_OOXML_DECK_INSPECT_CACHE: dict[tuple[str, int, int], dict[int, dict[str, Any]]] = {}
# Bump when the per-page fields of ``inspect_pptx_slides_ooxml`` change: scans remembered on disk are redone.
# v1: main's scan + table rows / dims (``table_rows``, ``table_dims``) and the chart count.
_OOXML_SCAN_VERSION = 1
_SCAN_FIELDS_NOT_STORED = ("pic_boxes",)
# A package that fails to open with one of these is broken (truncated download, bad zip / deflate data).
_BROKEN_PACKAGE_ERRORS = (zipfile.BadZipFile, zlib.error, EOFError, KeyError, NotImplementedError)


def _is_glaring_dead_placeholder_rgb(hex_rgb: str) -> bool:
    """Detect glaring saturated dead placeholder fills such as `#FFC000` (yellow) or `#00B0F0` (bright cyan)."""
    hx = str(hex_rgb or "").lstrip("#").upper()
    if len(hx) != 6:
        return False
    try:
        r, g, b = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
    except ValueError:
        return False
    # Glaring pure yellow / amber placeholder (#FFC000, #FFFF00, #FFB800)
    if r >= 220 and g >= 160 and b <= 36 and (r - b) >= 190:
        return True
    # Glaring bright cyan / sky placeholder (#00B0F0, #00FFFF, #00AEEF)
    if r <= 36 and g >= 145 and b >= 210 and (b - r) >= 185:
        return True
    return False


def _load_stored_scan(deck_rel: str, sig: str, cache_root: Path | None) -> dict[int, dict[str, Any]] | None:
    hit = _load_geometry_store(cache_root).get(deck_rel)
    if not isinstance(hit, dict) or hit.get("scan_sig") != sig or hit.get("sv") != _OOXML_SCAN_VERSION:
        return None
    scan = hit.get("scan")
    if not isinstance(scan, dict):
        return None
    out: dict[int, dict[str, Any]] = {}
    for k, v in scan.items():
        if isinstance(v, dict):
            page = dict(v)
            page.setdefault("pic_boxes", [])
            out[int(k)] = page
    return out


def inspect_pptx_slides_ooxml(
    pptx_path: str | Path,
    *,
    deck_rel: str | None = None,
    cache_root: Path | None = None,
) -> dict[int, dict[str, Any]]:
    """Fast cached OOXML structural scan of every slide in `pptx_path` (the one page scan of the engine).

    Extracts exact `table_cols`, `table_rows` / `table_dims` (`[[rows, cols], ...]`), `charts`, `cxn_sp`,
    `content_pics` (including `<p:sp>/<a:blipFill>`), `has_portrait_grid`, `has_dead_color_block`
    (`#FFC000`/`#00B0F0`), `is_partial_highlight_toc`, `max_pt`, `n_t`, `u_sum` and `all_text`.

    Results are cached in memory by file. With ``deck_rel`` (the deck's vault rel) the scan is also remembered in
    the page-measurement store (``chapter_page_geometry.json`` under ``cache_root``: fields ``scan`` / ``scan_sig``
    / ``sv``, next to the divider verdicts, page facts and health of ``record_template_geometry``), so later runs
    and parallel sessions reuse it; a package that cannot be opened is recorded there as broken
    (``record_broken_template``; only ``record_template_geometry``'s full measurement clears such a mark).
    """
    p = Path(pptx_path).resolve()
    try:
        st = p.stat()
    except OSError:
        return {}
    cache_key = (str(p), int(st.st_mtime_ns), int(st.st_size))
    deck_rel = str(deck_rel or "").strip() or None
    sig = f"{st.st_size}-{int(st.st_mtime)}"
    mem = _OOXML_DECK_INSPECT_CACHE.get(cache_key)
    if mem is not None:
        if deck_rel and mem and _load_stored_scan(deck_rel, sig, cache_root) is None:
            _store_page_scan(deck_rel, sig, mem, cache_root)  # scanned earlier without a deck name
        return mem
    if deck_rel:
        stored = _load_stored_scan(deck_rel, sig, cache_root)
        if stored is not None:
            _OOXML_DECK_INSPECT_CACHE[cache_key] = stored
            return stored

    try:
        with zipfile.ZipFile(str(p), "r") as zf:
            zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}
    except _BROKEN_PACKAGE_ERRORS as exc:
        _OOXML_DECK_INSPECT_CACHE[cache_key] = {}  # same file, same failure: do not re-read or re-record it
        if deck_rel:
            record_broken_template(deck_rel, f"{type(exc).__name__}: {exc}", cache_root=cache_root)
        return {}
    except OSError:
        return {}  # unreadable right now (locked / vanished): not a verdict on the package

    out: dict[int, dict[str, Any]] = {}
    try:
        slide_parts, (sw, sh) = _slide_paths_and_size(zmap)
        slide_area = max(1.0, sw * sh)
        scheme = _resolve_scheme_colors(zmap)

        def _part_rmap(part_name: str | None) -> tuple[dict[str, str], str | None, str | None]:
            if not part_name:
                return {}, None, None
            rp = _rels_path(part_name)
            if rp not in zmap:
                return {}, None, None
            rm: dict[str, str] = {}
            lay, mas = None, None
            for r in ET.fromstring(zmap[rp]):
                if r.get("TargetMode") == "External":
                    continue
                tgt = _resolve_rel(part_name, r.get("Target", ""))
                rm[r.get("Id") or ""] = tgt
                if r.get("Type") == _REL_TYPE_LAYOUT:
                    lay = tgt
                elif r.get("Type") == _REL_TYPE_MASTER:
                    mas = tgt
            return rm, lay, mas

        for pno, sp in enumerate(slide_parts, start=1):
            rm_s, lay_p, _ = _part_rmap(sp)
            rm_l, _, mas_p = _part_rmap(lay_p) if lay_p and lay_p in zmap else ({}, None, None)
            rm_m, _, _ = _part_rmap(mas_p) if mas_p and mas_p in zmap else ({}, None, None)

            rt_s = ET.fromstring(zmap[sp])
            chain: list[tuple[str, ET._Element, dict[str, str]]] = []
            if mas_p and mas_p in zmap:
                chain.append((mas_p, ET.fromstring(zmap[mas_p]), rm_m))
            if lay_p and lay_p in zmap:
                chain.append((lay_p, ET.fromstring(zmap[lay_p]), rm_l))
            chain.append((sp, rt_s, rm_s))

            stage_bg = scheme.get("bg1", "FFFFFF")
            for p_c, rt_c, rm_c in chain:
                bg_el = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg")
                if bg_el is not None:
                    c = _resolve_container_fill(bg_el.find(f"{{{P_NS}}}bgPr"), scheme, rm_c, zmap)
                    if c:
                        stage_bg = composite_over_hex(c[0], stage_bg, c[1])
                    bg_ref = bg_el.find(f"{{{P_NS}}}bgRef")
                    if bg_ref is not None:
                        cr = _resolve_clr_parent(bg_ref, scheme)
                        if cr:
                            stage_bg = composite_over_hex(cr[0], stage_bg, cr[1])
                tr_bg = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
                if tr_bg is not None:
                    is_sl_bg = p_c == sp
                    for ln_bg, el_bg, bx_bg in _iter_tree_world(tr_bg):
                        if not is_sl_bg and el_bg.find(f".//{{{P_NS}}}ph") is not None:
                            continue
                        if bx_bg[2] * bx_bg[3] < 0.65 * slide_area:
                            continue
                        if ln_bg == "sp":
                            if "".join(t.text or "" for t in el_bg.findall(f".//{{{A_NS}}}t")).strip():
                                continue
                            c_sp = _resolve_container_fill(el_bg.find(f"{{{P_NS}}}spPr"), scheme, rm_c, zmap)
                            if c_sp and c_sp[1] >= 0.45:
                                stage_bg = composite_over_hex(c_sp[0], stage_bg, c_sp[1])
                        elif ln_bg == "pic":
                            bf_bg = el_bg.find(f".//{{{A_NS}}}blip")
                            mp_bg = rm_c.get(bf_bg.get(f"{{{R_NS}}}embed", ""), "") if bf_bg is not None else ""
                            if mp_bg and mp_bg in zmap:
                                try:
                                    with Image.open(io.BytesIO(zmap[mp_bg])) as im_bg:
                                        arr_bg = np.asarray(im_bg.convert("RGBA").resize((24, 16)), dtype=np.float32)
                                        am_bg = float(arr_bg[..., 3].mean() / 255.0)
                                        vis_bg = arr_bg[..., 3] >= 32
                                        if am_bg >= 0.45 and vis_bg.any():
                                            rm_v = round(float(arr_bg[..., 0][vis_bg].mean()))
                                            gm_v = round(float(arr_bg[..., 1][vis_bg].mean()))
                                            bm_v = round(float(arr_bg[..., 2][vis_bg].mean()))
                                            stage_bg = composite_over_hex(f"{rm_v:02X}{gm_v:02X}{bm_v:02X}", stage_bg, am_bg)
                                except Exception:
                                    pass

            table_cols: list[int] = []
            table_rows: list[int] = []
            for tbl_el in rt_s.findall(f".//{{{A_NS}}}tbl"):
                cols_n = len(tbl_el.findall(f"{{{A_NS}}}tblGrid/{{{A_NS}}}gridCol"))
                if cols_n <= 0:
                    first_tr = tbl_el.find(f"{{{A_NS}}}tr")
                    cols_n = len(first_tr.findall(f"{{{A_NS}}}tc")) if first_tr is not None else 0
                table_cols.append(cols_n)
                table_rows.append(len(tbl_el.findall(f"{{{A_NS}}}tr")))

            charts_n = len(rt_s.findall(f".//{{{C_NS}}}chart"))
            cxn_n = len(rt_s.findall(f".//{{{P_NS}}}cxnSp"))

            sp_tree = rt_s.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            text_boxes: list[tuple[ET._Element, tuple[float, float, float, float], str]] = []
            pic_boxes: list[tuple[float, float, float, float]] = []
            dead_cand_boxes: list[tuple[float, float, float, float]] = []
            max_pt = 0.0

            if sp_tree is not None:
                for ln, el, bx in _iter_tree_world(sp_tree):
                    x, y, w, h = float(bx[0]), float(bx[1]), float(bx[2]), float(bx[3])
                    area = w * h
                    if x >= sw - 2.0 or y >= sh - 2.0 or (x + w) <= 2.0 or (y + h) <= 2.0:
                        continue
                    if ln == "pic":
                        if 2200.0 <= area < 0.65 * slide_area and min(w, h) >= 34.0:
                            is_decor_cutout = False
                            blip_p = el.find(f".//{{{A_NS}}}blip")
                            rid_p = blip_p.get(f"{{{R_NS}}}embed", "") if blip_p is not None else ""
                            mp_p = rm_s.get(rid_p, "")
                            if mp_p and mp_p in zmap:
                                try:
                                    with Image.open(io.BytesIO(zmap[mp_p])) as im_p:
                                        if im_p.mode in ("RGBA", "LA") or "transparency" in im_p.info:
                                            arr_a = np.asarray(im_p.convert("RGBA").resize((24, 24)), dtype=np.float32)[..., 3]
                                            edge_a = float(
                                                np.concatenate([arr_a[0, :], arr_a[-1, :], arr_a[:, 0], arr_a[:, -1]]).mean()
                                            )
                                            if float(arr_a.mean()) < 210.0 or edge_a < 150.0:
                                                is_decor_cutout = True
                                except Exception:
                                    pass
                            if not is_decor_cutout:
                                pic_boxes.append((x, y, w, h))
                    elif ln == "sp":
                        tx = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                        if tx:
                            text_boxes.append((el, (x, y, w, h), tx))
                            for rpr in el.findall(f".//{{{A_NS}}}rPr"):
                                sz_s = rpr.get("sz") or ""
                                if sz_s.isdigit():
                                    max_pt = max(max_pt, int(sz_s) / 100.0)
                            for d_rpr in el.findall(f".//{{{A_NS}}}defRPr"):
                                sz_s = d_rpr.get("sz") or ""
                                if sz_s.isdigit():
                                    max_pt = max(max_pt, int(sz_s) / 100.0)
                        else:
                            # Shape without text: check <a:blipFill> content frame or glaring solid dead placeholder block
                            if el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}blipFill/{{{A_NS}}}blip") is not None:
                                if 2200.0 <= area < 0.65 * slide_area and min(w, h) >= 34.0:
                                    pic_boxes.append((x, y, w, h))
                            elif 0.045 * slide_area <= area < 0.72 * slide_area and min(w, h) >= 58.0:
                                sf = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}solidFill")
                                fc = _resolve_clr_parent(sf, scheme) if sf is not None else None
                                if fc and fc[1] >= 0.85 and _is_glaring_dead_placeholder_rgb(fc[0]):
                                    dead_cand_boxes.append((x, y, w, h))

            # A glaring yellow/cyan block is a dead placeholder if ZERO text boxes sit inside its interior
            empty_dead_areas: list[float] = []
            for dx, dy, dw, dh in dead_cand_boxes:
                has_inner_text = False
                for _tel, (tx0, ty0, tw0, th0), _tt in text_boxes:
                    tcx, tcy = tx0 + tw0 * 0.5, ty0 + th0 * 0.5
                    if (dx + 4.0) <= tcx <= (dx + dw - 4.0) and (dy + 4.0) <= tcy <= (dy + dh - 4.0):
                        has_inner_text = True
                        break
                if not has_inner_text:
                    empty_dead_areas.append(dw * dh)
            has_dead_block = (
                any(a >= 0.10 * slide_area for a in empty_dead_areas)
                or (len(empty_dead_areas) >= 2 and sum(empty_dead_areas) >= 0.085 * slide_area)
            )

            # Partial-highlight / active-chapter TOC detection across BOTH light and dark stages:
            # catches slides where 1-2 active chapters are bright/high-contrast while items 03..05 are faded/grayed-out.
            is_partial_toc = False
            stage_lum_val = _hex_lum(stage_bg)
            if pno > 1 and charts_n == 0 and not table_cols and 3 <= len(text_boxes) <= 28:
                raw_txts_list = [tt for _, _, tt in text_boxes]
                has_toc_kw = any(
                    re.sub(r"\s+", "", tt).upper() in _FIXED_TOC_TOKENS or bool(_TOC_HDR_RE.match(tt))
                    for tt in raw_txts_list
                )
                badge_cnt = sum(1 for tt in raw_txts_list if _CHAPTER_BADGE_ONLY_RE.fullmatch(tt.strip()))
                has_mono_ch = has_monotonic_chapter_list(" ".join(raw_txts_list), raw_txts_list, min_chapters=3)
                if has_toc_kw or badge_cnt >= 2 or has_mono_ch:
                    # Collect non-text colored pill/card containers to resolve local item background accurately
                    bg_card_fills: list[tuple[tuple[float, float, float, float], str]] = []
                    if sp_tree is not None:
                        for ln_c, el_c, bx_c in _iter_tree_world(sp_tree):
                            if ln_c != "sp":
                                continue
                            if "".join(t.text or "" for t in el_c.findall(f".//{{{A_NS}}}t")).strip():
                                continue
                            area_c = float(bx_c[2]) * float(bx_c[3])
                            if 600.0 <= area_c <= 0.45 * slide_area:
                                fc_card = _resolve_container_fill(el_c.find(f"{{{P_NS}}}spPr"), scheme, rm_s, zmap)
                                if fc_card and fc_card[1] >= 0.20:
                                    eff_card_hex = composite_over_hex(fc_card[0], stage_bg, fc_card[1])
                                    bg_card_fills.append(((float(bx_c[0]), float(bx_c[1]), float(bx_c[2]), float(bx_c[3])), eff_card_hex))

                    active_items = 0
                    faint_items = 0
                    item_contrasts: list[float] = []
                    is_light_stage = stage_lum_val >= 0.55
                    for el_t, bx_t, tt in text_boxes:
                        comp_t = re.sub(r"\s+", "", tt)
                        if comp_t.upper() in _FIXED_TOC_TOKENS or _CHAPTER_BADGE_ONLY_RE.fullmatch(tt.strip()):
                            continue
                        if bx_t[1] >= sh - 45.0 or cjk_units(tt) < 2.0:
                            continue
                        # Skip main header box at very top when explicit TOC header sits elsewhere
                        if bx_t[1] <= 55.0 and bool(_TOC_HDR_RE.match(tt)):
                            continue

                        local_bg = stage_bg
                        tcx, tcy = bx_t[0] + bx_t[2] * 0.5, bx_t[1] + bx_t[3] * 0.5
                        for (cx0, cy0, cw0, ch0), c_hex in bg_card_fills:
                            if (cx0 - 2.0) <= tcx <= (cx0 + cw0 + 2.0) and (cy0 - 2.0) <= tcy <= (cy0 + ch0 + 2.0):
                                local_bg = c_hex
                        own_fill = _resolve_container_fill(el_t.find(f"{{{P_NS}}}spPr"), scheme, rm_s, zmap)
                        has_prominent_pill = False
                        if own_fill and own_fill[1] >= 0.28:
                            local_bg = composite_over_hex(own_fill[0], local_bg, own_fill[1])
                            if is_light_stage and _hex_lum(local_bg) < 0.62:
                                has_prominent_pill = True
                            elif not is_light_stage and wcag_contrast(local_bg, stage_bg) >= 1.8:
                                has_prominent_pill = True

                        fg_raw_hex = scheme.get("tx1", "000000" if is_light_stage else "FFFFFF")
                        fg_alpha = 1.0
                        for r_el in el_t.findall(f".//{{{A_NS}}}r"):
                            if not "".join(t.text or "" for t in r_el.findall(f"{{{A_NS}}}t")).strip():
                                continue
                            rpr = r_el.find(f"{{{A_NS}}}rPr")
                            fc = _resolve_clr_parent(rpr.find(f"{{{A_NS}}}solidFill") if rpr is not None else None, scheme)
                            if fc:
                                fg_raw_hex, fg_alpha = fc[0], float(fc[1])
                                break
                        fg_hex = composite_over_hex(fg_raw_hex, local_bg, fg_alpha)
                        fl = _hex_lum(fg_hex)
                        cr_item = wcag_contrast(fg_hex, local_bg)
                        item_contrasts.append(cr_item)

                        if is_light_stage:
                            if has_prominent_pill:
                                active_items += 1
                            elif fl >= 0.72 or fg_alpha <= 0.55 or cr_item < 2.25:
                                faint_items += 1
                            elif fl < 0.64 and cr_item >= 3.0:
                                active_items += 1
                        else:
                            if fg_alpha <= 0.60 or fl <= 0.36 or cr_item < 2.75:
                                faint_items += 1
                            elif has_prominent_pill or (fl >= 0.55 and cr_item >= 4.2):
                                active_items += 1

                    if 1 <= active_items <= 2 and faint_items >= 2:
                        is_partial_toc = True
                    elif len(item_contrasts) >= 4:
                        hi_c = [c for c in item_contrasts if c >= 4.8]
                        lo_c = [c for c in item_contrasts if c < 2.8]
                        if 1 <= len(hi_c) <= 2 and len(lo_c) >= 2:
                            is_partial_toc = True

            all_text = " ".join(tt for _, _, tt in text_boxes)
            u_sum = round(sum(cjk_units(tt) for _, _, tt in text_boxes), 1)
            out[pno] = {
                "table_cols": table_cols,
                "table_rows": table_rows,
                "table_dims": [[r_n, c_n] for r_n, c_n in zip(table_rows, table_cols)],
                "charts": charts_n,
                "cxn_sp": cxn_n,
                "content_pics": len(pic_boxes),
                "pic_boxes": pic_boxes,
                "has_portrait_grid": has_parallel_portrait_grid(pic_boxes),
                "has_dead_color_block": has_dead_block,
                "is_partial_highlight_toc": is_partial_toc,
                "max_pt": round(max_pt, 1),
                "n_t": len(text_boxes),
                "u_sum": u_sum,
                "all_text": all_text,
            }
    except Exception:
        return {}

    _OOXML_DECK_INSPECT_CACHE[cache_key] = out
    if deck_rel and out:
        _store_page_scan(deck_rel, sig, out, cache_root)
    return out


def _store_page_scan(deck_rel: str, sig: str, scan: dict[int, dict[str, Any]], cache_root: Path | None) -> None:
    stored = {
        str(k): {f: v for f, v in page.items() if f not in _SCAN_FIELDS_NOT_STORED} for k, page in scan.items()
    }
    # A broken mark stays: it may come from a deeper failure (slot contract, assembly) than this zip + XML scan;
    # ``record_template_geometry`` clears it once the full measurement succeeds.
    _merge_store_entry(cache_root, deck_rel, {"scan_sig": sig, "sv": _OOXML_SCAN_VERSION, "scan": stored})


def _merge_scan_into_slide(merged: dict[str, Any], inf: dict[str, Any]) -> None:
    """Copy one page of ``inspect_pptx_slides_ooxml`` onto a bank slide dict (in place). Main's fields are
    overwritten by the scan; measured counts already set by ``apply_chapter_geometry`` (``idx_charts``,
    ``table_dims`` from the slot contract) are kept."""
    for key in ("table_cols", "cxn_sp", "content_pics", "has_portrait_grid", "has_dead_color_block",
                "is_partial_highlight_toc", "all_text"):
        if key in inf:
            merged[key] = inf[key]
    if "table_rows" in inf:
        merged["table_rows"] = inf["table_rows"]
    if inf.get("table_dims") is not None and not isinstance(merged.get("table_dims"), list):
        merged["table_dims"] = [list(d) for d in inf["table_dims"]]
    if inf.get("charts") is not None and merged.get("idx_charts") is None:
        merged["idx_charts"] = int(inf["charts"] or 0)
    if not merged.get("max_pt") and float(inf.get("max_pt") or 0.0) > 0:
        merged["max_pt"] = inf["max_pt"]


def enrich_deck_slides_from_ooxml(
    deck: dict[str, Any],
    pptx_path: str | Path | None = None,
    *,
    cache_root: Path | None = None,
) -> dict[str, Any]:
    """Non-destructively enrich a catalog deck entry's `slides` in-place when its `.pptx` file exists locally.

    The scan is remembered on disk under the deck's ``rel`` (see ``inspect_pptx_slides_ooxml``); ``cache_root``
    selects the store (default: the vault cache root)."""
    cand = Path(pptx_path) if pptx_path else (Path(deck["path"]) if deck.get("path") else None)
    if cand is None or not cand.is_file():
        return deck
    inspected = inspect_pptx_slides_ooxml(cand, deck_rel=str(deck.get("rel") or "") or None, cache_root=cache_root)
    if not inspected:
        return deck
    new_slides: list[dict[str, Any]] = []
    for s in deck.get("slides") or []:
        pno = int(s.get("p", 0) or 0)
        inf = inspected.get(pno)
        if not inf:
            new_slides.append(s)
            continue
        merged = dict(s)
        _merge_scan_into_slide(merged, inf)
        new_slides.append(merged)
    out_deck = dict(deck)
    out_deck["slides"] = new_slides
    return out_deck


def _inspect_pptx_slide_polarity(pptx_path: str | Path, slide_idx: int) -> dict[str, Any]:
    """Inspect actual OOXML stage background luminance and text luminance polarity of 1-based `slide_idx`."""
    try:
        with zipfile.ZipFile(str(pptx_path), "r") as zf:
            zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}
        slide_parts, (sw, sh) = _slide_paths_and_size(zmap)
        if not (1 <= slide_idx <= len(slide_parts)):
            return {"stage_lum": 0.5, "stage_hex": "808080", "light_text_runs": 0, "dark_text_runs": 0}
        sp = slide_parts[slide_idx - 1]
        scheme = _resolve_scheme_colors(zmap)

        def _part_rmap(part_name: str | None) -> tuple[dict[str, str], str | None, str | None]:
            if not part_name:
                return {}, None, None
            rp = _rels_path(part_name)
            if rp not in zmap:
                return {}, None, None
            rm: dict[str, str] = {}
            lay, mas = None, None
            for r in ET.fromstring(zmap[rp]):
                if r.get("TargetMode") == "External":
                    continue
                tgt = _resolve_rel(part_name, r.get("Target", ""))
                rm[r.get("Id") or ""] = tgt
                if r.get("Type") == _REL_TYPE_LAYOUT:
                    lay = tgt
                elif r.get("Type") == _REL_TYPE_MASTER:
                    mas = tgt
            return rm, lay, mas

        rm_s, lay_p, _ = _part_rmap(sp)
        rm_l, _, mas_p = _part_rmap(lay_p) if lay_p and lay_p in zmap else ({}, None, None)
        rm_m, _, _ = _part_rmap(mas_p) if mas_p and mas_p in zmap else ({}, None, None)

        chain: list[tuple[str, ET._Element, dict[str, str]]] = []
        if mas_p and mas_p in zmap:
            chain.append((mas_p, ET.fromstring(zmap[mas_p]), rm_m))
        if lay_p and lay_p in zmap:
            chain.append((lay_p, ET.fromstring(zmap[lay_p]), rm_l))
        rt_s = ET.fromstring(zmap[sp])
        chain.append((sp, rt_s, rm_s))

        stage_hex = scheme.get("bg1", "FFFFFF")
        for _p_c, rt_c, rm_c in chain:
            bg_el = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}bg")
            if bg_el is not None:
                c = _resolve_container_fill(bg_el.find(f"{{{P_NS}}}bgPr"), scheme, rm_c, zmap)
                if c:
                    stage_hex = composite_over_hex(c[0], stage_hex, c[1])
                bg_ref = bg_el.find(f"{{{P_NS}}}bgRef")
                if bg_ref is not None:
                    cr = _resolve_clr_parent(bg_ref, scheme)
                    if cr:
                        stage_hex = composite_over_hex(cr[0], stage_hex, cr[1])

        slide_area = max(1.0, sw * sh)
        for p_c, rt_c, rm_c in chain:
            tr = rt_c.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            if tr is None:
                continue
            is_sl = p_c == sp
            for ln, el, bx in _iter_tree_world(tr):
                if not is_sl and el.find(f".//{{{P_NS}}}ph") is not None:
                    continue
                if bx[2] * bx[3] < 0.60 * slide_area:
                    continue
                if ln == "sp":
                    tx = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                    if tx:
                        continue
                    c = _resolve_container_fill(el.find(f"{{{P_NS}}}spPr"), scheme, rm_c, zmap)
                    if c is None and el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}noFill") is None:
                        st = el.find(f"{{{P_NS}}}style/{{{A_NS}}}fillRef")
                        if st is not None and (st.get("idx") or "0") != "0":
                            c = _resolve_clr_parent(st, scheme)
                    if c and c[1] >= 0.45:
                        stage_hex = composite_over_hex(c[0], stage_hex, c[1])
                elif ln == "pic":
                    bf = el.find(f".//{{{A_NS}}}blip")
                    mp = rm_c.get(bf.get(f"{{{R_NS}}}embed", ""), "") if bf is not None else ""
                    if mp and mp in zmap:
                        try:
                            with Image.open(io.BytesIO(zmap[mp])) as im:
                                arr = np.asarray(im.convert("RGBA").resize((32, 18)), dtype=np.float32)
                                a_m = float(arr[..., 3].mean() / 255.0)
                                vis = arr[..., 3] >= 32
                                if a_m >= 0.45 and vis.any():
                                    rm = round(float(arr[..., 0][vis].mean()))
                                    gm = round(float(arr[..., 1][vis].mean()))
                                    bm = round(float(arr[..., 2][vis].mean()))
                                    stage_hex = composite_over_hex(f"{rm:02X}{gm:02X}{bm:02X}", stage_hex, a_m)
                        except Exception:
                            pass

        light_runs = 0
        dark_runs = 0
        for r_el in rt_s.findall(f".//{{{A_NS}}}r"):
            if not "".join(t.text or "" for t in r_el.findall(f"{{{A_NS}}}t")).strip():
                continue
            rpr = r_el.find(f"{{{A_NS}}}rPr")
            fc = _resolve_clr_parent(rpr.find(f"{{{A_NS}}}solidFill") if rpr is not None else None, scheme)
            if fc and fc[1] >= 0.5:
                rl = _hex_lum(fc[0])
                if rl >= 0.68:
                    light_runs += 1
                elif rl <= 0.35:
                    dark_runs += 1

        return {
            "stage_lum": round(_hex_lum(stage_hex), 3),
            "stage_hex": stage_hex,
            "light_text_runs": light_runs,
            "dark_text_runs": dark_runs,
        }
    except Exception:
        return {"stage_lum": 0.5, "stage_hex": "808080", "light_text_runs": 0, "dark_text_runs": 0}


def _ensure_swapped_slide_stage_polarity(
    pptx_path: Path,
    *,
    slide_num: int,
    want_dark: bool,
    ref_dark_hex: str,
) -> None:
    """Guarantee a swapped slide in a dark deck never renders on an unharmonized white background."""
    if not want_dark:
        return
    pol = _inspect_pptx_slide_polarity(pptx_path, slide_num)
    if pol["stage_lum"] < 0.42:
        return

    with zipfile.ZipFile(str(pptx_path), "r") as zf:
        zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}
    slide_parts, (sw, sh) = _slide_paths_and_size(zmap)
    if not (1 <= slide_num <= len(slide_parts)):
        return
    sp = slide_parts[slide_num - 1]
    scheme = _resolve_scheme_colors(zmap)
    rt = ET.fromstring(zmap[sp])
    csld = rt.find(f"{{{P_NS}}}cSld")
    if csld is None:
        return

    # Remove any full-canvas empty bright white <p:sp> backdrop sitting directly on the swapped slide
    sp_tree = csld.find(f"{{{P_NS}}}spTree")
    slide_area = max(1.0, sw * sh)
    if sp_tree is not None:
        for ln, el, bx in list(_iter_tree_world(sp_tree)):
            if ln == "sp" and bx[2] * bx[3] >= 0.72 * slide_area:
                tx = "".join(t.text or "" for t in el.findall(f".//{{{A_NS}}}t")).strip()
                if not tx:
                    c = _resolve_container_fill(el.find(f"{{{P_NS}}}spPr"), scheme, {}, zmap)
                    if c and _hex_lum(c[0]) >= 0.75 and el.getparent() is not None:
                        el.getparent().remove(el)

    dark_hex = ref_dark_hex.lstrip("#").upper()
    if len(dark_hex) != 6 or _hex_lum(dark_hex) >= 0.35:
        dark_hex = "0B0F1A"

    old_bg = csld.find(f"{{{P_NS}}}bg")
    if old_bg is not None:
        csld.remove(old_bg)
    bg_el = ET.Element(f"{{{P_NS}}}bg")
    bg_pr = ET.SubElement(bg_el, f"{{{P_NS}}}bgPr")
    sf_el = ET.SubElement(bg_pr, f"{{{A_NS}}}solidFill")
    ET.SubElement(sf_el, f"{{{A_NS}}}srgbClr", val=dark_hex)
    ET.SubElement(bg_pr, f"{{{A_NS}}}effectLst")
    csld.insert(0, bg_el)

    zmap[sp] = ET.tostring(rt, xml_declaration=True, encoding="UTF-8", standalone="yes")
    with zipfile.ZipFile(str(pptx_path), "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for k, v in zmap.items():
            zout.writestr(k, v)


def _find_verified_replacement_slide(
    *,
    mode: str,
    target_scene: str,
    resolved_style: str,
    anchor_deck_meta: dict[str, Any],
    excluded_pairs: set[tuple[str, int]],
    donor_query: str | None = None,
    cache_dir: Path | None = None,
    expected_polarity: str | None = None,
    anchor_only: bool = False,
    allow_synth: bool = True,
    want_items: int | None = None,
    want_photo: int | None = None,
    want_chart: int | None = None,
    want_table: int | None = None,
) -> dict[str, Any]:
    """Locate the highest-affinity structurally-verified replacement slide in the same color family & stage polarity.

    `anchor_only=True` (single-template decks) restricts candidates to the anchor deck itself. When nothing fits,
    a single-master deck asking for a TOC / divider / closing falls back to an anchor base page
    (`source_role="anchor_synth"`) only with `allow_synth`; otherwise `NoEligibleSlideError` is raised.
    """
    from .cool_bank import (
        COMPATIBLE_FAMILIES,
        SCENE_ALIASES,
        _effective_deck_polarity,
        _slide_matches_scene,
        load_cool_bank,
        load_cool_manifest,
        _resolve_ms_root,
    )
    from .scientific_bank import (
        _resolve_hf_root,
        _sci_slide_affinity,
        build_or_load_scientific_bank,
    )
    from ..vault.connectors import HFScientificVault, MSCoolVault

    canon_sc = SCENE_ALIASES.get(target_scene, target_scene) if mode == "flagship_3d" else target_scene

    if mode == "flagship_3d":
        ms_root = _resolve_ms_root(cache_dir)
        bank = load_cool_bank(cache_dir)
        mark_divider_continuations(bank, cache_dir)
        manifest = load_cool_manifest(cache_dir)
        cap_lookup = {(c.get("orig_rel"), int(c.get("p", 0))): c for c in (manifest.get("capsules") or [])}
        deck_slim_lookup = {d.get("orig_rel"): d for d in (manifest.get("decks") or [])}
        compat_fams = set(COMPATIBLE_FAMILIES.get(resolved_style, [resolved_style]))
        anchor_rel = str(anchor_deck_meta.get("rel") or "")
        anchor_name = str(anchor_deck_meta.get("name") or "")
        single_master_locked = bool(anchor_deck_meta.get("single_master_locked"))
        anchor_entry = next((d for d in bank.get("decks", []) if d.get("rel") == anchor_rel or d.get("name") == anchor_name), None)
        default_pol = "light" if resolved_style in ("cobalt_light", "emerald_fresh") else "dark"
        target_pol = expected_polarity or (_effective_deck_polarity(anchor_entry) if anchor_entry else default_pol)
        target_sz = tuple(round(x) for x in (anchor_deck_meta.get("size_pt") or [960, 540]))

        scored: list[tuple[float, dict[str, Any], dict[str, Any]]] = []
        for d in bank.get("decks", []):
            if anchor_only and not donor_query and not (
                (anchor_rel and d.get("rel") == anchor_rel) or d.get("name") == anchor_deck_meta.get("name")
            ):
                continue
            if d.get("blocked") and d.get("rel") != anchor_rel and not donor_query:
                continue  # never borrow from a blocked template (the deck's own anchor stays usable)
            if donor_query and donor_query.lower() not in (d.get("name", "") + " " + d.get("rel", "")).lower():
                continue
            if not donor_query and single_master_locked and not (
                (anchor_rel and d.get("rel") == anchor_rel)
                or (anchor_name and d.get("name") == anchor_name)
            ):
                continue  # single-master deck: replacement pages come from the anchor template only
            if not donor_query and not anchor_only:
                # The anchor deck itself (anchor_only) always matches its own family / polarity / size.
                if d.get("color_family") not in compat_fams:
                    continue
                if _effective_deck_polarity(d) != target_pol:
                    continue
                if tuple(round(x) for x in d.get("size_pt", [0, 0])) != target_sz:
                    continue
            same_anchor_b = 14.0 if d.get("rel") == anchor_rel else 0.0
            exact_fam_b = 18.0 if d.get("color_family") == resolved_style else 0.0
            has_cap_deck = d.get("rel")
            foreign_struct = (
                canon_sc in ("toc", "section_divider", "closing") and anchor_entry is not None
                and d.get("rel") != anchor_rel and not donor_query
            )
            for s in d.get("slides", []):
                pno = int(s["p"])
                if (d["name"], pno) in excluded_pairs or (d["rel"], pno) in excluded_pairs:
                    continue
                if not slide_meta_satisfies_scene(s, canon_sc, mode="flagship_3d"):
                    continue
                # A swapped-in TOC / divider / closing from another template obeys the planner's borrowing rule
                # (same colour and stage, same imagery, no photo; donor_style).
                if foreign_struct and not structure_donor_verdict(anchor_entry, d, pno, scene=canon_sc)[0]:
                    continue
                aff = _slide_matches_scene(s, canon_sc)
                if aff <= 0:
                    continue
                if canon_sc == "comparison_table" and not comparison_table_count(s):
                    aff -= 35.0
                if canon_sc in ("market_charts", "experimental_results") and not s.get("charts"):
                    aff -= 28.0
                if canon_sc not in ("cover", "toc", "section_divider", "closing"):
                    aff += (
                        count_fit_delta(s, want_items)
                        + photo_fit_delta(s, want_photo)
                        + widget_fit_delta(
                            s,
                            want_chart=want_chart,
                            want_table=want_table,
                            want_photo=want_photo,
                            want_items=want_items,
                        )
                    )
                cap_b = 6.0 if (has_cap_deck, pno) in cap_lookup else 0.0
                scored.append((aff + same_anchor_b + exact_fam_b + cap_b, d, s))

        if not scored:
            if allow_synth and single_master_locked and canon_sc in ("toc", "section_divider", "closing") and anchor_entry:
                vp_anc = (deck_slim_lookup.get(anchor_entry["rel"]) or {}).get("vault_path")
                if vp_anc:
                    local_anc = MSCoolVault(cache_dir=ms_root).fetch_file(vp_anc, timeout=240)
                    base_p = next(
                        (int(s["p"]) for s in anchor_entry.get("slides", []) if int(s.get("p", 0)) > 1 and not s.get("charts") and not s.get("tables")),
                        min(2, max(1, len(anchor_entry.get("slides", [])))),
                    )
                    return {
                        "src": str(local_anc),
                        "slide": base_p,
                        "orig_p": base_p,
                        "deck_name": anchor_entry["name"],
                        "rel": anchor_entry["rel"],
                        "color_family": anchor_entry["color_family"],
                        "target_scene": canon_sc,
                        "source_role": "anchor_synth",
                    }
            raise NoEligibleSlideError(f"No structurally verified flagship slide found for scene={target_scene!r}, style={resolved_style!r}")
        scored.sort(key=lambda x: -x[0])
        vault = MSCoolVault(cache_dir=ms_root)
        for _sc_val, win_d, win_s in scored:
            pno_w = int(win_s["p"])
            cap_hit = cap_lookup.get((win_d["rel"], pno_w))
            try:
                if cap_hit and cap_hit.get("vault_path"):
                    local_src = vault.fetch_file(cap_hit["vault_path"], timeout=120)
                    src_slide_idx = 1
                else:
                    vp = (deck_slim_lookup.get(win_d["rel"]) or {}).get("vault_path")
                    if not vp:
                        continue
                    local_src = vault.fetch_file(vp, timeout=240)
                    src_slide_idx = pno_w
                pol = _inspect_pptx_slide_polarity(local_src, src_slide_idx)
            except (VaultError, zipfile.BadZipFile, KeyError, OSError, ET.XMLSyntaxError):
                continue  # a broken or unreachable package: try the next candidate
            # Re-check the page on the real file (table columns, content photos, dead colour blocks, TOC highlight).
            live_inf = inspect_pptx_slides_ooxml(local_src).get(src_slide_idx)
            if live_inf and not slide_meta_satisfies_scene({**win_s, **live_inf}, canon_sc, mode="flagship_3d"):
                continue
            if target_pol == "dark":
                if pol["stage_lum"] >= 0.45:
                    continue
                if pol["dark_text_runs"] >= 2 and pol["dark_text_runs"] > pol["light_text_runs"]:
                    continue
            else:
                if canon_sc not in ("cover", "closing") and pol["stage_lum"] <= 0.32:
                    continue

            return {
                "src": str(local_src),
                "slide": src_slide_idx,
                "orig_p": pno_w,
                "deck_name": win_d["name"],
                "rel": win_d["rel"],
                "color_family": win_d["color_family"],
                "target_scene": canon_sc,
                "source_role": "anchor" if win_d["rel"] == anchor_rel else "donor",
            }
        raise NoEligibleSlideError(
            f"No polarity-compatible structurally verified flagship slide found for scene={target_scene!r}, style={resolved_style!r}, polarity={target_pol!r}"
        )

    # Scientific mode
    hf_root = _resolve_hf_root(cache_dir)
    s_bank = build_or_load_scientific_bank(cache_dir)
    mark_divider_continuations(s_bank, cache_dir)
    anchor_rel_s = str(anchor_deck_meta.get("rel") or "")
    anchor_name_s = str(anchor_deck_meta.get("name") or "")
    single_master_locked_s = bool(anchor_deck_meta.get("single_master_locked"))
    scored_s: list[tuple[float, dict[str, Any], dict[str, Any]]] = []
    for d in s_bank.get("decks", []):
        if anchor_only and not donor_query and not (
            (anchor_rel_s and d.get("rel") == anchor_rel_s) or d.get("name") == anchor_deck_meta.get("name")
        ):
            continue
        if d.get("blocked") and d.get("rel") != anchor_rel_s and not donor_query:
            continue  # never borrow from a blocked template (the deck's own anchor stays usable)
        if donor_query and donor_query.lower() not in (d.get("name", "") + " " + d.get("rel", "")).lower():
            continue
        if not donor_query and single_master_locked_s and not (
            (anchor_rel_s and d.get("rel") == anchor_rel_s)
            or (anchor_name_s and d.get("name") == anchor_name_s)
        ):
            continue  # single-master deck: replacement pages come from the anchor template only
        if not donor_query and not anchor_only and d.get("color_family") != resolved_style:
            continue
        d_enriched = enrich_deck_slides_from_ooxml(d)
        same_a_b = 14.0 if d_enriched.get("rel") == anchor_rel_s else 0.0
        for s in d_enriched.get("slides", []):
            pno = int(s["p"])
            if (d_enriched["name"], pno) in excluded_pairs or (d_enriched["rel"], pno) in excluded_pairs:
                continue
            if not slide_meta_satisfies_scene(s, canon_sc, mode="scientific"):
                continue
            aff = _sci_slide_affinity(s, canon_sc, deck=d_enriched)
            if aff <= 0:
                continue
            if canon_sc == "comparison_table" and comparison_table_count(s) < 1:
                aff -= 35.0
            if canon_sc in ("market_charts", "experimental_results") and chart_count(s) < 1:
                aff -= 25.0
            if canon_sc not in ("cover", "toc", "section_divider", "closing"):
                aff += (
                    count_fit_delta(s, want_items)
                    + photo_fit_delta(s, want_photo)
                    + widget_fit_delta(
                        s,
                        want_chart=want_chart,
                        want_table=want_table,
                        want_photo=want_photo,
                        want_items=want_items,
                    )
                )
            scored_s.append((aff + same_a_b, d_enriched, s))

    if not scored_s:
        if allow_synth and single_master_locked_s and canon_sc in ("toc", "section_divider", "closing"):
            anc_s = next(
                (d for d in s_bank.get("decks", []) if (anchor_rel_s and d.get("rel") == anchor_rel_s) or (anchor_name_s and d.get("name") == anchor_name_s)),
                None,
            )
            if anc_s is not None:
                cand_anc = Path(anc_s["path"]) if anc_s.get("path") else (hf_root / Path(anc_s["rel"]))
                if not (cand_anc.is_file() and cand_anc.stat().st_size > 0):
                    cand_anc = HFScientificVault(cache_dir=hf_root).fetch_file(anc_s["rel"], timeout=120)
                base_ps = next(
                    (int(s["p"]) for s in anc_s.get("slides", []) if int(s.get("p", 0)) > 1 and not s.get("charts") and not s.get("tables")),
                    min(2, max(1, len(anc_s.get("slides", [])))),
                )
                return {
                    "src": str(cand_anc),
                    "slide": base_ps,
                    "orig_p": base_ps,
                    "deck_name": anc_s["name"],
                    "rel": anc_s["rel"],
                    "color_family": anc_s["color_family"],
                    "target_scene": canon_sc,
                    "source_role": "anchor_synth",
                }
        raise NoEligibleSlideError(f"No structurally verified scientific slide found for scene={target_scene!r}, palette={resolved_style!r}")
    scored_s.sort(key=lambda x: -x[0])
    sci_want_dark = expected_polarity == "dark"
    for _sc_val, win_d, win_s in scored_s:
        cand_p = Path(win_d["path"]) if win_d.get("path") else (hf_root / Path(win_d["rel"]))
        try:
            if not (cand_p.is_file() and cand_p.stat().st_size > 0):
                cand_p = HFScientificVault(cache_dir=hf_root).fetch_file(win_d["rel"], timeout=120)
            pol = _inspect_pptx_slide_polarity(cand_p, int(win_s["p"]))
        except (VaultError, zipfile.BadZipFile, KeyError, OSError, ET.XMLSyntaxError):
            continue  # a broken or unreachable package: try the next candidate
        live_inf_s = inspect_pptx_slides_ooxml(cand_p).get(int(win_s["p"]))
        if live_inf_s and not slide_meta_satisfies_scene({**win_s, **live_inf_s}, canon_sc, mode="scientific"):
            continue
        if sci_want_dark:
            if pol["stage_lum"] >= 0.45:
                continue
        elif canon_sc not in ("cover", "closing") and pol["stage_lum"] <= 0.32:
            continue
        return {
            "src": str(cand_p),
            "slide": int(win_s["p"]),
            "orig_p": int(win_s["p"]),
            "deck_name": win_d["name"],
            "rel": win_d["rel"],
            "color_family": win_d["color_family"],
            "target_scene": canon_sc,
            "source_role": "anchor" if win_d["rel"] == anchor_rel_s else "donor",
        }
    raise NoEligibleSlideError(f"No polarity-compatible scientific slide found for scene={target_scene!r}, palette={resolved_style!r}")


def _find_custom_template_replacement_slide(
    *,
    anchor_meta: dict[str, Any],
    eff_scene: str,
    resolved_style: str,
    excluded_pairs: set[tuple[str, int]],
) -> dict[str, Any]:
    """Strictly select an unused replacement slide from the user's OWN custom `.pptx` template without touching cloud vaults."""
    from .cool_bank import SCENE_ALIASES
    from .custom_template import inspect_custom_template

    raw_path = str(anchor_meta.get("path") or "").strip()
    if not raw_path:
        raise ValueError("自定义模板 contract 缺少 anchor_deck.path，无法在自有模板内安全换页")
    user_pptx = Path(raw_path).resolve()
    if not user_pptx.is_file():
        raise ValueError(f"自定义模板源文件不存在: {user_pptx}")

    prof = inspect_custom_template(user_pptx, out_dir=None, render_preview=False)
    tpl_name = str(anchor_meta.get("name") or prof.get("template_name") or user_pptx.stem)
    tpl_rel = str(anchor_meta.get("rel") or user_pptx.name)
    canon_eff = SCENE_ALIASES.get(eff_scene, eff_scene)
    inf_mode = str(prof.get("inferred_mode") or "scientific")

    used_pnos: set[int] = set()
    for dn, op in excluded_pairs:
        if dn in (tpl_name, prof.get("template_name"), tpl_rel, user_pptx.name, user_pptx.stem):
            used_pnos.add(int(op))

    scored_custom: list[tuple[float, dict[str, Any]]] = []
    for s in prof.get("slides") or []:
        pno = int(s.get("p", 0) or 0)
        if pno <= 0 or s.get("skip") or s.get("scene") == "template_promo":
            continue
        if pno in used_pnos or (tpl_name, pno) in excluded_pairs or (tpl_rel, pno) in excluded_pairs:
            continue
        satisfies = slide_meta_satisfies_scene(s, eff_scene, mode=inf_mode) or (
            canon_eff != eff_scene and slide_meta_satisfies_scene(s, canon_eff, mode=inf_mode)
        )
        if not satisfies:
            continue
        sc_bonus = 45.0 if s.get("scene") in (eff_scene, canon_eff) else 0.0
        tb_bonus = 35.0 if (canon_eff == "comparison_table" and int(s.get("tables", 0) or 0) >= 1) else 0.0
        ch_bonus = 30.0 if (canon_eff in ("market_charts", "experimental_results", "finance_equity") and int(s.get("charts", 0) or 0) >= 1) else 0.0
        slot_bonus = min(22.0, float(s.get("n_t", 0) or 0) * 1.4)
        scored_custom.append((sc_bonus + tb_bonus + ch_bonus + slot_bonus, s))

    if not scored_custom:
        raise NoEligibleSlideError(
            f"自定义模板 {tpl_name} 中未找到满足场景 '{eff_scene}' 的其他可用候选页（已拒绝跨库混入外部模板）"
        )

    scored_custom.sort(key=lambda item: (-item[0], int(item[1]["p"])))
    win_s = scored_custom[0][1]
    return {
        "src": str(user_pptx),
        "slide": int(win_s["p"]),
        "orig_p": int(win_s["p"]),
        "deck_name": tpl_name,
        "rel": tpl_rel,
        "color_family": resolved_style,
        "target_scene": eff_scene,
        "source_role": "anchor",
    }


def _swap_history_pairs(contract: dict[str, Any], slide_num: int) -> set[tuple[str, int]]:
    """(deck, page) pairs this slide held before earlier swaps (``contract["swap_history"]``)."""
    out: set[tuple[str, int]] = set()
    for item in (contract.get("swap_history") or {}).get(str(slide_num)) or []:
        try:
            out.add((str(item[0]), int(item[1])))
        except (TypeError, ValueError, IndexError):
            continue
    return out


_SWAP_MAX_CANDIDATES = 4  # pages tried before giving up when candidates keep failing Package.validate

# swap-slide --scene X with no fitting page: the nearest content scenes, tried in order on the same template.
# Structural pages (cover / TOC / divider / closing) never fall back to a content page.
_SWAP_NEAR_SCENES: dict[str, tuple[str, ...]] = {
    "pain_points": ("comparison_table", "core_advantages", "tech_architecture", "general_layout"),
    "core_advantages": ("tech_architecture", "case_impact", "general_layout"),
    "advantages": ("tech_architecture", "general_layout"),
    "case_impact": ("core_advantages", "tech_architecture", "general_layout"),
    "comparison_table": ("pain_points", "general_layout"),
    "market_charts": ("experimental_results", "general_layout"),
    "experimental_results": ("market_charts", "general_layout"),
    "timeline_roadmap": ("process_workflow", "general_layout"),
    "process_workflow": ("method_pipeline", "timeline_roadmap", "tech_architecture", "general_layout"),
    "method_pipeline": ("process_workflow", "tech_architecture", "general_layout"),
    "tech_architecture": ("core_advantages", "process_workflow", "general_layout"),
    "team_org": ("core_advantages", "general_layout"),
    "product_showcase": ("tech_architecture", "general_layout"),
}
_SWAP_NO_FALLBACK = frozenset({"cover", "toc", "section_divider", "closing"})


def _swap_fallback_plan(mode: str, target_scene: str, custom: bool) -> list[tuple[str, bool]]:
    """``(scene, allow_sibling_template)`` to try after ``target_scene`` found no page: the nearest scenes on the
    same template, then (scientific decks only) the asked scene on a sibling template of the same palette."""
    if not target_scene or target_scene in _SWAP_NO_FALLBACK:
        return []
    plan = [(s, False) for s in dict.fromkeys(_SWAP_NEAR_SCENES.get(target_scene, ("general_layout",))) if s != target_scene]
    if mode == "scientific" and not custom:
        plan.append((target_scene, True))
    return plan


def _rejected_on_other_slides(contract: dict[str, Any], slide_num: int) -> set[tuple[str, int]]:
    """(deck, page) pairs swapped out of any OTHER slide of this deck: a page rejected on one slide (dense dashboard,
    broken connectors) is the last choice for another, not the first."""
    out: set[tuple[str, int]] = set()
    for key, items in (contract.get("swap_history") or {}).items():
        if str(key) == str(slide_num) or not isinstance(items, list):
            continue
        for item in items:
            try:
                out.add((str(item[0]), int(item[1])))
            except (TypeError, ValueError, IndexError):
                continue
    return out


def _slide_validate_codes(data: bytes, slide_num: int) -> Counter:
    """`Package.validate` error codes on one slide and the parts it owns (rels, charts, media, its layout)."""
    from ..ooxml.package import Package, rels_path  # noqa: PLC0415

    try:
        pkg = Package(data)
        errors = pkg.validate()
        slides = pkg.slides()
    except Exception:  # noqa: BLE001 - an unreadable package is itself a failure
        return Counter({"PACKAGE_UNREADABLE": 1})
    if not 1 <= slide_num <= len(slides):
        return Counter()
    part = slides[slide_num - 1]
    own = {part, rels_path(part)}
    for rel in pkg.relationships(part):
        if not rel["external"] and rel["resolved"]:
            own |= {rel["resolved"], rels_path(rel["resolved"])}
    return Counter(str(e.get("code")) for e in errors if str(e.get("part") or "") in own)


def swap_single_slide_in_assembled(
    assembled_pptx: str | Path,
    contract_path: str | Path,
    *,
    slide_num: int,
    target_scene: str | None = None,
    donor_query: str | None = None,
    spec_template_path: str | Path | None = None,
    cache_dir: Path | None = None,
    extra_excluded: set[tuple[str, int]] | None = None,
    scene_fallback: bool = True,
    allow_sibling: bool = False,
) -> dict[str, Any]:
    """Hot-swap a single slide (1-based `slide_num`) inside `assembled.pptx`, preserving all other slides untouched.

    Candidate order: pages not used in the deck and not swapped out of another slide first (a page this deck already
    rejected elsewhere only when nothing else fits). A candidate whose page adds `Package.validate` errors (a
    connector glued to a missing shape, an unbound relationship ...) is rolled back and the next one tried, so the
    swap never hands back a page PowerPoint may refuse; the result lists such pages in ``skipped_candidates``.

    When ``target_scene`` finds no page, the nearest content scenes are tried on the same template, then (scientific
    decks) the asked scene on a sibling template of the same palette (``_swap_fallback_plan``); the result's
    ``scene_fallback`` says which. ``allow_sibling`` lifts the single-template lock for one try."""
    pptx_p = Path(assembled_pptx).resolve()
    c_p = Path(contract_path).resolve()
    st_p = Path(spec_template_path).resolve() if spec_template_path else (c_p.parent / "spec_template.json")
    try:
        contract0 = json.loads(c_p.read_text(encoding="utf-8"))
        before_bytes = pptx_p.read_bytes()
    except (OSError, ValueError):
        contract0, before_bytes = None, b""
    if not isinstance(contract0, dict) or not before_bytes:
        # Broken / missing input: the single swap raises the documented error.
        return _swap_single_slide_once(
            assembled_pptx, contract_path, slide_num=slide_num, target_scene=target_scene, donor_query=donor_query,
            spec_template_path=spec_template_path, cache_dir=cache_dir, extra_excluded=extra_excluded,
        )
    if scene_fallback and target_scene and not donor_query:
        one = dict(slide_num=slide_num, donor_query=donor_query, spec_template_path=spec_template_path,
                   cache_dir=cache_dir, extra_excluded=extra_excluded, scene_fallback=False)
        try:
            return swap_single_slide_in_assembled(assembled_pptx, contract_path, target_scene=target_scene, **one)
        except NoEligibleSlideError as exc0:
            tried: list[str] = []
            for alt_scene, sib in _swap_fallback_plan(
                str(contract0.get("mode") or "flagship_3d"), str(target_scene), bool(contract0.get("custom_user_template"))
            ):
                try:
                    res_f = swap_single_slide_in_assembled(
                        assembled_pptx, contract_path, target_scene=alt_scene, allow_sibling=sib, **one
                    )
                except NoEligibleSlideError:
                    tried.append(f"{alt_scene}（同色系其他模板）" if sib else alt_scene)
                    continue
                res_f["scene_fallback"] = {
                    "asked": target_scene,
                    "used": alt_scene,
                    "sibling_template": sib,
                    "tried_before": tried,
                    "note": (
                        f"本模板没有合格的 {target_scene} 页，借了同色系模板 {res_f.get('new_source', '')} 的同场景页；"
                        "它的页眉和配图是那套模板的，渲染后看一眼，不协调就删掉这页或换 --scene"
                        if sib else
                        f"本模板没有合格的 {target_scene} 页，换成最接近的 {alt_scene} 版式；按新页的槽位填写"
                    ),
                }
                return res_f
            raise NoEligibleSlideError(
                f"{exc0}；也试了相近版式 {'、'.join(tried) or '（无）'}，都没有合格页"
            ) from exc0
    snap = {p: (p.read_bytes() if p.is_file() else None) for p in (pptx_p, c_p, st_p)}

    def _restore() -> None:
        for p, data in snap.items():
            if data is not None:
                p.write_bytes(data)

    before = _slide_validate_codes(before_bytes, slide_num)
    is_custom_tpl_0 = bool(contract0.get("custom_user_template"))
    before_struct = (
        set()
        if is_custom_tpl_0
        else {
            f"scene_structure:{x.get('reason')}"
            for x in verify_contract_scene_structures(contract0)
            if int(x.get("slide", 0)) == slide_num and x.get("basis") != "text"
        }
    )
    base_excl = set(extra_excluded or set())
    rejected = _rejected_on_other_slides(contract0, slide_num) - base_excl
    prefer_fresh = bool(rejected)
    failed: set[tuple[str, int]] = set()
    skipped: list[dict[str, Any]] = []
    while len(skipped) < _SWAP_MAX_CANDIDATES:
        excl = base_excl | failed | (rejected if prefer_fresh else set())
        try:
            res = _swap_single_slide_once(
                pptx_p, c_p, slide_num=slide_num, target_scene=target_scene, donor_query=donor_query,
                spec_template_path=spec_template_path, cache_dir=cache_dir, extra_excluded=excl,
                allow_sibling=allow_sibling,
            )
        except NoEligibleSlideError as exc:
            _restore()
            if prefer_fresh:
                prefer_fresh = False  # every fresh page is used up: a page rejected on another slide may still fit
                continue
            if skipped:
                raise NoEligibleSlideError(
                    f"{exc}；另有 {len(skipped)} 个候选页换上后校验不过，已撤回："
                    + "；".join(f"{s['source']}（{'、'.join(s['validate_errors'])}）" for s in skipped)
                ) from exc
            raise
        new_codes = _slide_validate_codes(pptx_p.read_bytes(), slide_num) - before
        try:
            new_c = json.loads(c_p.read_text(encoding="utf-8"))
            sc = next(x for x in new_c.get("slide_scenes") or [] if int(x.get("slide", 0)) == slide_num)
            new_pair: tuple[str, int] | None = (str(sc.get("deck_name") or ""), int(sc.get("orig_p") or 0))
            if not is_custom_tpl_0:
                after_struct = {
                    f"scene_structure:{x.get('reason')}"
                    for x in verify_contract_scene_structures(new_c)
                    if int(x.get("slide", 0)) == slide_num and x.get("basis") != "text"
                }
                for s_err in (after_struct - before_struct):
                    new_codes[s_err] += 1
        except (OSError, ValueError, StopIteration):
            new_pair = None
        if not new_codes:
            if skipped:
                res["skipped_candidates"] = skipped
            if new_pair in rejected:
                res["reused_rejected_page_note"] = (
                    "没有别的合格页，用了本套在别的页被换掉过的版式；渲染后看一眼这页"
                )
            return res
        _restore()
        skipped.append({"source": str(res.get("new_source") or ""), "validate_errors": sorted(new_codes)})
        if new_pair is None:
            raise NoEligibleSlideError(f"换上的页校验不过（{'、'.join(sorted(new_codes))}），已撤回")
        failed.add(new_pair)
    raise NoEligibleSlideError(
        f"试了 {len(skipped)} 个候选页，换上后都校验不过，已撤回："
        + "；".join(f"{s['source']}（{'、'.join(s['validate_errors'])}）" for s in skipped)
    )


def _swap_single_slide_once(
    assembled_pptx: str | Path,
    contract_path: str | Path,
    *,
    slide_num: int,
    target_scene: str | None = None,
    donor_query: str | None = None,
    spec_template_path: str | Path | None = None,
    cache_dir: Path | None = None,
    extra_excluded: set[tuple[str, int]] | None = None,
    allow_sibling: bool = False,
) -> dict[str, Any]:
    """One hot-swap of slide `slide_num` (see `swap_single_slide_in_assembled`, which validates and retries)."""
    pptx_p = Path(assembled_pptx).resolve()
    c_p = Path(contract_path).resolve()
    old_contract = json.loads(c_p.read_text(encoding="utf-8"))
    total_slides = len(old_contract.get("slides") or [])
    if not (1 <= slide_num <= total_slides):
        raise ValueError(f"slide_num={slide_num} out of range (1..{total_slides})")

    is_custom_tpl = bool(old_contract.get("custom_user_template"))
    mode = str(old_contract.get("mode") or "flagship_3d")
    topic = str(old_contract.get("topic") or "Presentation")
    resolved_style = str(old_contract.get("resolved_style") or ("nsfc_navy" if mode == "scientific" else "neon_blue"))
    font_profile = old_contract.get("font_profile") or {}
    anchor_meta = old_contract.get("anchor_deck") or {}
    slide_scenes = list(old_contract.get("slide_scenes") or [])

    cur_meta = next((x for x in slide_scenes if int(x.get("slide", 0)) == slide_num), {})
    eff_scene = target_scene or str(cur_meta.get("target_scene") or "general_layout")

    excluded: set[tuple[str, int]] = set(extra_excluded or set()) | _swap_history_pairs(old_contract, slide_num)
    for item in slide_scenes:
        dn = str(item.get("deck_name") or "")
        op = int(item.get("orig_p") or 0)
        if dn and op > 0:
            excluded.add((dn, op))
        if is_custom_tpl and op > 0:
            if anchor_meta.get("name"):
                excluded.add((str(anchor_meta["name"]), op))
            if anchor_meta.get("rel"):
                excluded.add((str(anchor_meta["rel"]), op))

    # Measure current deck stage polarity before swapping so dark flagship decks stay strictly dark
    ref_stage_lums: list[float] = []
    ref_dark_hex = get_palette(resolved_style, mode=mode).stage_bg
    if not is_custom_tpl and pptx_p.is_file():
        ref_indices = [i for i in range(2, total_slides) if i != slide_num] or [i for i in range(1, total_slides + 1) if i != slide_num]
        for r_idx in ref_indices:
            p_inf = _inspect_pptx_slide_polarity(pptx_p, r_idx)
            ref_stage_lums.append(float(p_inf["stage_lum"]))
            if float(p_inf["stage_lum"]) <= 0.32:
                ref_dark_hex = str(p_inf["stage_hex"])
    if ref_stage_lums:
        want_dark_stage = float(np.median(ref_stage_lums)) <= 0.35
    else:
        want_dark_stage = (mode == "flagship_3d" and resolved_style in _DARK_FLAGSHIP_STYLES)

    if is_custom_tpl:
        rep = _find_custom_template_replacement_slide(
            anchor_meta=anchor_meta,
            eff_scene=eff_scene,
            resolved_style=resolved_style,
            excluded_pairs=excluded,
        )
    else:
        policy = old_contract.get("assembly_policy") or {}
        anchor_only = bool(policy.get("anchor_only")) and not donor_query and not allow_sibling
        sw_want_items: int | None = None
        sw_want_photo: int | None = None
        sw_want_chart: int | None = None
        sw_want_table: int | None = None
        ol_blk = old_contract.get("outline")
        if isinstance(ol_blk, dict) and isinstance(ol_blk.get("pages"), list):
            try:
                from ..outline import outline_plan_args, outline_widget_hints

                pm_sw = ol_blk.get("page_map") or {}
                ol_pno = next(
                    (int(k) for k, v in pm_sw.items() if str(k).isdigit() and v == slide_num),
                    slide_num if not pm_sw and 1 <= slide_num <= len(ol_blk["pages"]) else None,
                )
                if ol_pno is not None and 1 <= ol_pno <= len(ol_blk["pages"]):
                    pa_sw = outline_plan_args(ol_blk)
                    wh_sw = outline_widget_hints(ol_blk)
                    sw_want_items = wh_sw["item_counts"][ol_pno - 1]
                    sw_want_photo = pa_sw["photos"][ol_pno - 1]
                    sw_want_chart = wh_sw["charts"][ol_pno - 1]
                    sw_want_table = wh_sw["tables"][ol_pno - 1]
            except Exception:
                pass
        find_kwargs: dict[str, Any] = {
            "mode": mode,
            "target_scene": eff_scene,
            "resolved_style": resolved_style,
            # last-resort fallback: a sibling template of the same palette may lend the page (re-shelled as a
            # donor); the deck's own anchor_deck record keeps its lock
            "anchor_deck_meta": {**anchor_meta, "single_master_locked": False} if allow_sibling else anchor_meta,
            "donor_query": donor_query,
            "cache_dir": cache_dir,
            "expected_polarity": "dark" if want_dark_stage else ("light" if mode == "flagship_3d" else None),
            "anchor_only": anchor_only,
            "want_items": sw_want_items,
            "want_photo": sw_want_photo,
            "want_chart": sw_want_chart,
            "want_table": sw_want_table,
        }
        try:
            # Single-template decks first try re-using a real anchor layout (below) before an anchor base page.
            rep = _find_verified_replacement_slide(excluded_pairs=excluded, allow_synth=not anchor_only, **find_kwargs)
        except NoEligibleSlideError:
            if not anchor_only:
                raise
            # Single-template deck with every fitting anchor page already placed: allow re-using one of
            # the anchor's own layouts (but never the page being replaced) instead of mixing in other decks.
            # ... nor any page this slide already had: a second swap must not hand back the first one.
            cur_pair = (str(cur_meta.get("deck_name") or ""), int(cur_meta.get("orig_p") or 0))
            rep = _find_verified_replacement_slide(
                excluded_pairs={cur_pair} | _swap_history_pairs(old_contract, slide_num) | set(extra_excluded or set()),
                **find_kwargs,
            )
            if rep.get("source_role") != "anchor_synth":
                rep = {**rep, "reused_layout": True}

    pal_block = old_contract.get("designer_palette")
    if not (isinstance(pal_block, dict) and isinstance(pal_block.get("palette"), dict)):
        pal_block = None

    with tempfile.TemporaryDirectory(prefix="openppt_swap_") as td:
        snap_pptx = Path(td) / "prev_assembled.pptx"
        shutil.copy2(pptx_p, snap_pptx)
        mapper = None
        if pal_block is not None and not is_custom_tpl:
            # Re-coloured deck: the incoming page still has template colours. Map it once in a copy of its source
            # file before composing; everything taken from the assembled deck is already mapped and must not be
            # mapped again (the mapping is not idempotent). A page of the anchor template reuses the deck's
            # colour analysis so it lands on the same roles.
            from ..palette_design import PaletteMapper, apply_designer_palette, resolve_designer_palette

            pal_obj = resolve_designer_palette(str(pal_block["palette"]["key"]))
            if pal_block.get("analysis"):
                mapper = PaletteMapper(pal_block["analysis"], pal_obj)
            if Path(rep["src"]).resolve() != Path(pptx_p).resolve():
                same_template = str(rep.get("deck_name") or "") == str((anchor_meta or {}).get("name") or "")
                mapped_src = Path(td) / "incoming_mapped.pptx"
                apply_designer_palette(
                    rep["src"],
                    mapped_src,
                    pal_obj,
                    analysis=pal_block.get("analysis") if same_template else None,
                    only_slides={int(rep["slide"])},
                )
                rep = {**rep, "src": str(mapped_src)}
        seq: list[dict[str, Any]] = []
        for idx in range(1, total_slides + 1):
            if idx == slide_num:
                # For vault swaps from external/capsule files, mark source_role='donor' during shell harmonization
                # so anchor dark backdrop & top chrome are always unified onto the replacement slide.
                # A page of the anchor template taken from the full template file keeps its own header and
                # backdrop; pages from other templates or single-slide capsules are re-shelled as donors.
                from_anchor_file = (
                    rep.get("source_role") == "anchor"
                    and int(rep["slide"]) == int(rep["orig_p"])
                    and _deck_has_source_layout(rep["src"], int(rep["slide"]), snap_pptx)
                )
                eff_role = (
                    rep["source_role"]
                    if (is_custom_tpl or from_anchor_file or rep.get("source_role") == "anchor_synth")
                    else ("donor" if Path(rep["src"]).resolve() != snap_pptx.resolve() else rep["source_role"])
                )
                seq.append({
                    "src": rep["src"],
                    "slide": int(rep["slide"]),
                    "orig_p": int(rep["orig_p"]),
                    "source_role": eff_role,
                    "target_scene": rep["target_scene"],
                    "color_family": rep["color_family"],
                    "note": f"S{idx:02d} {rep['target_scene']} ({rep['deck_name']} P{rep['orig_p']})",
                })
            else:
                prev_sc = next((x for x in slide_scenes if int(x.get("slide", 0)) == idx), {})
                seq.append({
                    "src": str(snap_pptx),
                    "slide": idx,
                    "orig_p": int(prev_sc.get("orig_p") or idx),
                    "source_role": "anchor",
                    "target_scene": str(prev_sc.get("target_scene") or "general_layout"),
                    "color_family": resolved_style,
                    "note": f"S{idx:02d} kept",
                })

        recipe = {
            "mode": mode,
            "custom_user_template": is_custom_tpl,
            "topic": topic,
            "resolved_style": resolved_style,
            "font_profile": font_profile,
            "anchor_pptx": str(snap_pptx),
            "anchor_color_family": anchor_meta.get("color_family") or resolved_style,
            "bg_mode": "donor",
            "strip_timing_audio": True,
            "sequence": seq,
        }
        compose_pure_ooxml(recipe, pptx_p)
        if not is_custom_tpl:
            h_spec = auto_build_harmonize_spec(pptx_p, seq, chapters=None, mode=mode)
            if mapper is not None:
                # Navigation tabs are re-styled on every page with the harmonizer's stock colours; use the colours
                # they were mapped to when the deck was re-coloured.
                for col_key in ("active_col", "inactive_col"):
                    if h_spec.get(col_key):
                        h_spec[col_key] = mapper.map_hex(str(h_spec[col_key]))
            harmonize_assembled_shell(pptx_p, pptx_p, h_spec)
            _ensure_swapped_slide_stage_polarity(
                pptx_p,
                slide_num=slide_num,
                want_dark=want_dark_stage,
                ref_dark_hex=ref_dark_hex,
            )
            # A re-coloured deck has no template hue left to align to; the incoming page was mapped above.
            if pal_block is None and (
                mode == "scientific"
                or (rep["color_family"] and rep["color_family"] != (anchor_meta.get("color_family") or resolved_style))
            ):
                align_donor_slides_to_anchor_hue(pptx_p, pptx_p, seq)

    # Refresh contract & spec_template while preserving deck-level metadata
    new_contract = extract_slot_contract(pptx_p)
    new_contract["topic"] = topic
    new_contract["mode"] = mode
    new_contract["custom_user_template"] = is_custom_tpl
    new_contract["resolved_style"] = resolved_style
    new_contract["font_profile"] = font_profile
    new_contract["anchor_deck"] = anchor_meta
    # Chapters keep the swapped TOC / divider pre-filled; the outline block keeps the `rewrite` outline gate (a swap
    # keeps the page count, so its page map stays valid).
    for keep_key in (
        "assembly_policy", "designer_palette", "palette_style", "chapters", "chapter_count", "outline",
        "chapter_label_slots",
    ):
        if old_contract.get(keep_key) is not None:
            new_contract[keep_key] = old_contract[keep_key]
    hist = {str(k): list(v) for k, v in (old_contract.get("swap_history") or {}).items() if isinstance(v, list)}
    prev_pair = [str(cur_meta.get("deck_name") or ""), int(cur_meta.get("orig_p") or 0)]
    if prev_pair[1] > 0 and prev_pair not in hist.setdefault(str(slide_num), []):
        hist[str(slide_num)].append(prev_pair)
    new_contract["swap_history"] = hist
    anchor_name = str((anchor_meta or {}).get("name") or "")
    if not is_custom_tpl and anchor_name and str(rep.get("deck_name") or "") not in ("", anchor_name):
        # An explicit swap from another template is an opt-in to one borrowed page: record it in the policy so
        # the scorer treats it as accepted mixing rather than a silent one.
        # Only this deck is accepted; later automatic swaps stay on the anchor template.
        pol = dict(new_contract.get("assembly_policy") or {})
        accepted = list(pol.get("accepted_donor_decks") or [])
        if rep["deck_name"] not in accepted:
            accepted.append(rep["deck_name"])
        pol["accepted_donor_decks"] = accepted
        new_contract["assembly_policy"] = pol

    updated_scenes: list[dict[str, Any]] = []
    for idx in range(1, total_slides + 1):
        if idx == slide_num:
            updated_scenes.append({
                "slide": idx,
                "target_scene": rep["target_scene"],
                "deck_name": rep["deck_name"],
                "orig_p": int(rep["orig_p"]),
                "source_role": str(rep.get("source_role") or ""),
            })
        else:
            prev_sc = next((x for x in slide_scenes if int(x.get("slide", 0)) == idx), {"slide": idx, "target_scene": "general_layout", "deck_name": "", "orig_p": idx})
            updated_scenes.append(prev_sc)
    new_contract["slide_scenes"] = updated_scenes
    new_contract["visual_prompts"] = compile_visual_constraints(
        new_contract,
        topic=topic,
        mode=mode,
        style=str(new_contract.get("palette_style") or resolved_style),
        anchor_hue=None,
    )
    c_p.write_text(json.dumps(new_contract, ensure_ascii=False, indent=2), encoding="utf-8")

    st_p = Path(spec_template_path).resolve() if spec_template_path else (c_p.parent / "spec_template.json")
    new_spec_tpl = build_spec_template(new_contract, contract_path=c_p)
    if st_p.is_file():
        try:
            existing_tpl = json.loads(st_p.read_text(encoding="utf-8"))
            existing_slides = existing_tpl.get("slides") or {}
            existing_slides[str(slide_num)] = (new_spec_tpl.get("slides") or {}).get(str(slide_num), {})
            existing_tpl["slides"] = existing_slides
            existing_tpl["sync_groups"] = new_spec_tpl.get("sync_groups", {})
            existing_tpl["required_visuals"] = new_spec_tpl.get("required_visuals", [])
            # numbering.content_titles names this page's title slot: the new page's slot ids differ.
            from ..rewriter.slot_semantics import refresh_numbering_title

            refresh_numbering_title(
                existing_tpl.get("numbering"), slide_num, existing_slides[str(slide_num)], new_spec_tpl.get("numbering")
            )
            st_p.write_text(json.dumps(existing_tpl, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            st_p.write_text(json.dumps(new_spec_tpl, ensure_ascii=False, indent=2), encoding="utf-8")
    else:
        st_p.write_text(json.dumps(new_spec_tpl, ensure_ascii=False, indent=2), encoding="utf-8")

    swapped_slide_tpl = (new_spec_tpl.get("slides") or {}).get(str(slide_num), {})
    swapped_visuals = [rv for rv in (new_spec_tpl.get("required_visuals") or []) if int(rv.get("slide", 0)) == slide_num]
    # Synced slots (nav labels, same-spot twin copies) are filled through rewrite_spec["sync"], not per slide.
    touched = {
        str(g.get("group_id"))
        for g in new_contract.get("sync_groups") or []
        if any(int(o.get("slide", 0) or 0) == slide_num for o in g.get("occurrences") or [])
    }
    swapped_sync = {k: v for k, v in (new_spec_tpl.get("sync_groups") or {}).items() if k in touched}
    reuse_note: dict[str, Any] = {}
    if rep.get("reused_layout"):
        twins = [
            int(sc.get("slide", 0))
            for sc in slide_scenes
            if int(sc.get("slide", 0) or 0) != slide_num
            and str(sc.get("deck_name") or "") == str(rep.get("deck_name") or "")
            and int(sc.get("orig_p") or 0) == int(rep["orig_p"])
        ]
        reuse_note = {
            "reused_layout": True,
            "note": "模板里没有未用过的合格页，复用了本套已有的同一版式" + (f"（与第 {twins} 页相同）" if twins else ""),
        }
    return {
        "status": "swapped",
        "slide": slide_num,
        "target_scene": rep["target_scene"],
        "previous_source": f"{cur_meta.get('deck_name', '')} P{cur_meta.get('orig_p', '')}".strip(),
        "new_source": f"{rep['deck_name']} P{rep['orig_p']}",
        "assembled_pptx": str(pptx_p),
        "contract": str(c_p),
        "spec_template": str(st_p),
        "new_slide_spec_template": swapped_slide_tpl,
        "new_slide_required_visuals": swapped_visuals,
        "new_slide_sync_groups": swapped_sync,
        **reuse_note,
    }

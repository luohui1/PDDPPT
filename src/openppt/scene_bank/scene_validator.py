"""Scene-structure verification & single-slide OOXML hot-swap engine.

Eliminates blind tag-only slide selection ('comparison_table' pulling a cover/divider page)
and enables 1-command single-slide replacement (`openppt swap-slide`) during visual QA.
"""
from __future__ import annotations

import io
import json
from pathlib import Path
import re
import shutil
import tempfile
from typing import Any, Sequence
import zipfile

from lxml import etree as ET
import numpy as np
from PIL import Image

from ..assembler import (
    align_donor_slides_to_anchor_hue,
    auto_build_harmonize_spec,
    compose_pure_ooxml,
    harmonize_assembled_shell,
)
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

_CLOSING_HDR_RE = re.compile(
    r"(?:^(?:感谢|衷心感谢|诚挚感谢|致谢|谢谢|敬请|欢迎(?:各位)?(?:老师|专家)?(?:批评|指导)|汇报完毕|报告完毕|THANK\s*YOU|THANKS|Q\s*&\s*A)"
    r"|(?:感谢聆听|感谢观看|衷心感谢|感谢(?:各位)?(?:专家|老师|评委|领导)|敬请(?:各位)?(?:专家|老师|评委)?(?:批评)?指正|谢谢观看|欢迎各位老师指导))",
    re.IGNORECASE,
)
_CLOSING_DISQUALIFY_HDR_RE = re.compile(
    r"(项目过程成果|论文成果|团队创新成果|经费预算|预算详情|参考文献（|^参考文献$)",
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


def _count_meta(val: Any) -> int:
    if isinstance(val, (list, tuple, set)):
        return len(val)
    try:
        return int(val or 0)
    except Exception:
        return 0


def analyze_slide_tables_meta(
    tables_val: Any,
    slide_meta: dict[str, Any] | None = None,
) -> tuple[int, bool, bool]:
    """Return `(table_count, has_valid_2_to_10_col_table, has_invalid_col_table)`.

    Strictly enforces `2 <= cols <= 10` and rejects slides carrying `> 10`-column Gantt schedule tables
    or `1`-column list tables whenever column dimensions are available.
    """
    meta = slide_meta or {}
    explicit_cols = meta.get("table_cols")
    if isinstance(explicit_cols, (list, tuple)) and explicit_cols:
        cols_ints = [int(c or 0) for c in explicit_cols]
        has_wide = any(c > 10 for c in cols_ints)
        has_valid = (not has_wide) and any(2 <= c <= 10 for c in cols_ints)
        has_invalid = has_wide or not has_valid
        return len(cols_ints), has_valid, has_invalid

    if isinstance(tables_val, (list, tuple)):
        if not tables_val:
            return 0, False, False
        cols_list: list[int] = []
        for item in tables_val:
            if isinstance(item, dict):
                c_val = item.get("cols") if item.get("cols") is not None else item.get("c")
                if c_val is not None:
                    cols_list.append(int(c_val or 0))
        if cols_list:
            has_wide = any(c > 10 for c in cols_list)
            has_valid = (not has_wide) and any(2 <= c <= 10 for c in cols_list)
            has_invalid = has_wide or not has_valid
            return len(tables_val), has_valid, has_invalid
        return len(tables_val), True, False

    n_tb = _count_meta(tables_val)
    if n_tb <= 0:
        return 0, False, False
    max_tc = meta.get("max_table_cols")
    if max_tc is not None:
        mc = int(max_tc or 0)
        if mc > 10 or (mc > 0 and mc < 2):
            return n_tb, False, True
    return n_tb, True, False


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


def is_true_closing_meta(
    slide_meta: dict[str, Any],
    *,
    mode: str = "flagship_3d",
) -> bool:
    """Hard `closing` validator:
    - `p > 1`, `0` charts, `0` tables, `1..5` fillable text slots
    - Rejects 10-20 card achievement grids, patent tables, institution walls, and baked multi-bitmap closing pages
    """
    pno = int(slide_meta.get("p", 0) or 0)
    if pno <= 1:
        return False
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
    """
    pno = int(slide_meta.get("p", 0) or 0)
    if pno <= 1:
        return False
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
    """
    pno = int(slide_meta.get("p", 0) or 0)
    if pno <= 1:
        return False
    orig_sc = str(slide_meta.get("scene") or "")
    if orig_sc in ("cover", "closing", "template_promo", "instruction_help") or bool(slide_meta.get("skip")):
        return False
    if bool(slide_meta.get("has_dead_color_block")):
        return False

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
    if orig_sc != "section_divider" and not has_div_ordinal and mpt_val < 34.0:
        return False

    return True


def slide_meta_satisfies_scene(
    slide_meta: dict[str, Any],
    target_scene: str,
    *,
    mode: str = "flagship_3d",
) -> bool:
    """Hard structural gate preventing mislabeled cover/TOC/divider/closing/Gantt/CV slides from entering mismatched scenes."""
    pno = int(slide_meta.get("p", 0) or 0)
    orig_sc = str(slide_meta.get("scene") or "")
    sub_role = str(slide_meta.get("sub_role") or "")
    hdr = str(slide_meta.get("hdr") or "").strip()
    preview_joined = " ".join(str(x) for x in (slide_meta.get("preview_texts") or []))
    all_txt = str(slide_meta.get("all_text") or "")
    hdr_corpus = f"{hdr} {preview_joined} {all_txt}".strip()
    n_t = _count_meta(slide_meta.get("n_t"))
    n_ch = _count_meta(slide_meta.get("charts"))
    n_tb, has_valid_tbl, has_invalid_tbl = analyze_slide_tables_meta(slide_meta.get("tables"), slide_meta)
    n_pic = _count_meta(slide_meta.get("pics") if "pics" in slide_meta else (slide_meta.get("pic") if "pic" in slide_meta else slide_meta.get("n_pic")))
    u_sum = float(slide_meta.get("u_sum") or 0.0)
    has_dead_block = bool(slide_meta.get("has_dead_color_block"))
    is_resume, has_p_grid = is_resume_or_portrait_slide_meta(slide_meta)

    if orig_sc in ("template_promo", "instruction_help") or bool(slide_meta.get("skip")):
        return False

    if target_scene == "cover":
        return (pno == 1 or orig_sc == "cover") and not _NAV_HELP_OR_PROMO_RE.search(hdr_corpus)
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

    # For ALL content scenes: strictly forbid cover, closing, TOC, promo/help, dead blocks, or 1-2 box section divider pages!
    if (
        orig_sc in ("cover", "closing", "toc", "section_divider", "template_promo", "instruction_help")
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
                    "detail": f"第 {s_no} 页封底包含 {len(clos_fillable)} 个可填文本框或成果墙文案（封底不应使用多卡片成果墙）",
                })
                continue

        if sc == "section_divider":
            if real_charts or real_tables:
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "table_or_chart_in_section_divider",
                    "detail": f"第 {s_no} 页目标场景为 section_divider，但混入了图表({len(real_charts)})或表格({len(real_tables)})",
                })
                continue
            eff_cpics = max(len(content_pics), int(ooxml_s.get("content_pics") or 0))
            if eff_cpics > 2 or has_parallel_portrait_grid(all_pics) or bool(ooxml_s.get("has_portrait_grid")):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "cert_shelf_or_multi_pic_in_section_divider",
                    "detail": f"第 {s_no} 页目标场景为 section_divider，但包含 {eff_cpics} 张内容图/证书架，非章节过渡页",
                })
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
            if _PSEUDO_DIVIDER_SHOWCASE_RE.search(all_slide_text) or (
                not (1 <= len(fillable_slots) <= 7)
                or fillable_budget > 64.0
                or (max_slot_pt > 0.0 and max_slot_pt < 20.0)
            ):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "pseudo_section_divider",
                    "detail": (
                        f"第 {s_no} 页伪章节过渡页：可填槽位={len(fillable_slots)} (需1..6)，"
                        f"总预算={fillable_budget:.1f} (需<=56)，最大字号={max_slot_pt:.1f}pt (需>=20pt)"
                    ),
                })
                continue

        if sc == "toc":
            if real_charts or real_tables:
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "table_or_chart_in_toc_scene",
                    "detail": f"第 {s_no} 页目录页混入了图表({len(real_charts)})或表格({len(real_tables)})",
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
                    "detail": f"第 {s_no} 页目录页实际为科研流程图/机制图 (cxnSp={ooxml_s.get('cxn_sp', 0)})",
                })
                continue
            if bool(ooxml_s.get("has_dead_color_block")):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "dead_color_block_in_toc_scene",
                    "detail": f"第 {s_no} 页目录页含大面积未暴露纯色死块 (#FFC000/#00B0F0)",
                })
                continue
            if bool(ooxml_s.get("is_partial_highlight_toc")):
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "partial_highlight_divider_in_toc_scene",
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
                    "detail": f"第 {s_no} 页目录页缺少目录标识或有序章节列表，实际内容为正文页 ({joined_sample[:28]})",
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
            if real_tables and (has_invalid_tbl or not has_valid_tbl):
                cols_desc = [int(t.get("cols") or t.get("c") or 0) for t in real_tables if isinstance(t, dict)] or list(ooxml_s.get("table_cols") or [])
                issues.append({
                    "slide": s_no,
                    "target_scene": sc,
                    "reason": "gantt_or_invalid_cols_in_comparison_table",
                    "detail": f"第 {s_no} 页 comparison_table 表格列数 {cols_desc} 不在 2..10 合法对比表区间（疑似甘特图进度宽表）",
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


def inspect_pptx_slides_ooxml(pptx_path: str | Path) -> dict[int, dict[str, Any]]:
    """Fast cached OOXML structural scan of every slide in `pptx_path`.

    Extracts exact `table_cols`, `cxn_sp`, `content_pics` (including `<p:sp>/<a:blipFill>`),
    `has_portrait_grid`, `has_dead_color_block` (`#FFC000`/`#00B0F0`), `is_partial_highlight_toc`,
    `max_pt`, and `all_text`.
    """
    p = Path(pptx_path).resolve()
    try:
        st = p.stat()
    except OSError:
        return {}
    cache_key = (str(p), int(st.st_mtime_ns), int(st.st_size))
    if cache_key in _OOXML_DECK_INSPECT_CACHE:
        return _OOXML_DECK_INSPECT_CACHE[cache_key]

    out: dict[int, dict[str, Any]] = {}
    try:
        with zipfile.ZipFile(str(p), "r") as zf:
            zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}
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
            for tbl_el in rt_s.findall(f".//{{{A_NS}}}tbl"):
                cols_n = len(tbl_el.findall(f"{{{A_NS}}}tblGrid/{{{A_NS}}}gridCol"))
                if cols_n <= 0:
                    first_tr = tbl_el.find(f"{{{A_NS}}}tr")
                    cols_n = len(first_tr.findall(f"{{{A_NS}}}tc")) if first_tr is not None else 0
                table_cols.append(cols_n)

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
    return out


def enrich_deck_slides_from_ooxml(deck: dict[str, Any], pptx_path: str | Path | None = None) -> dict[str, Any]:
    """Non-destructively enrich a catalog deck entry's `slides` in-place when its `.pptx` file exists locally."""
    cand = Path(pptx_path) if pptx_path else (Path(deck["path"]) if deck.get("path") else None)
    if cand is None or not cand.is_file():
        return deck
    inspected = inspect_pptx_slides_ooxml(cand)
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
        merged["table_cols"] = inf["table_cols"]
        merged["cxn_sp"] = inf["cxn_sp"]
        merged["content_pics"] = inf["content_pics"]
        merged["has_portrait_grid"] = inf["has_portrait_grid"]
        merged["has_dead_color_block"] = inf["has_dead_color_block"]
        merged["is_partial_highlight_toc"] = inf["is_partial_highlight_toc"]
        merged["all_text"] = inf["all_text"]
        if not merged.get("max_pt") and inf["max_pt"] > 0:
            merged["max_pt"] = inf["max_pt"]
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
) -> dict[str, Any]:
    """Locate the highest-affinity structurally-verified replacement slide in the same color family & stage polarity."""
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
            if donor_query and donor_query.lower() not in (d.get("name", "") + " " + d.get("rel", "")).lower():
                continue
            if not donor_query:
                if single_master_locked and not (
                    (anchor_rel and d.get("rel") == anchor_rel)
                    or (anchor_name and d.get("name") == anchor_name)
                ):
                    continue
                if d.get("color_family") not in compat_fams:
                    continue
                if _effective_deck_polarity(d) != target_pol:
                    continue
                if tuple(round(x) for x in d.get("size_pt", [0, 0])) != target_sz:
                    continue
            same_anchor_b = 14.0 if d.get("rel") == anchor_rel else 0.0
            exact_fam_b = 18.0 if d.get("color_family") == resolved_style else 0.0
            has_cap_deck = d.get("rel")
            for s in d.get("slides", []):
                pno = int(s["p"])
                if (d["name"], pno) in excluded_pairs or (d["rel"], pno) in excluded_pairs:
                    continue
                if not slide_meta_satisfies_scene(s, canon_sc, mode="flagship_3d"):
                    continue
                aff = _slide_matches_scene(s, canon_sc)
                if aff <= 0:
                    continue
                if canon_sc == "comparison_table" and not s.get("tables"):
                    aff -= 35.0
                if canon_sc in ("market_charts", "experimental_results") and not s.get("charts"):
                    aff -= 28.0
                cap_b = 6.0 if (has_cap_deck, pno) in cap_lookup else 0.0
                scored.append((aff + same_anchor_b + exact_fam_b + cap_b, d, s))

        if not scored:
            if single_master_locked and canon_sc in ("toc", "section_divider", "closing") and anchor_entry:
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
            raise ValueError(f"No structurally verified flagship slide found for scene={target_scene!r}, style={resolved_style!r}")
        scored.sort(key=lambda x: -x[0])
        vault = MSCoolVault(cache_dir=ms_root)
        for _sc_val, win_d, win_s in scored:
            pno_w = int(win_s["p"])
            cap_hit = cap_lookup.get((win_d["rel"], pno_w))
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
        raise ValueError(
            f"No polarity-compatible structurally verified flagship slide found for scene={target_scene!r}, style={resolved_style!r}, polarity={target_pol!r}"
        )

    # Scientific mode
    hf_root = _resolve_hf_root(cache_dir)
    s_bank = build_or_load_scientific_bank(cache_dir)
    anchor_rel_s = str(anchor_deck_meta.get("rel") or "")
    anchor_name_s = str(anchor_deck_meta.get("name") or "")
    single_master_locked_s = bool(anchor_deck_meta.get("single_master_locked"))
    scored_s: list[tuple[float, dict[str, Any], dict[str, Any]]] = []
    for d in s_bank.get("decks", []):
        if donor_query and donor_query.lower() not in (d.get("name", "") + " " + d.get("rel", "")).lower():
            continue
        if not donor_query:
            if single_master_locked_s and not (
                (anchor_rel_s and d.get("rel") == anchor_rel_s)
                or (anchor_name_s and d.get("name") == anchor_name_s)
            ):
                continue
            if d.get("color_family") != resolved_style:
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
            if canon_sc == "comparison_table" and int(s.get("tables", 0) or 0) < 1:
                aff -= 35.0
            if canon_sc in ("market_charts", "experimental_results") and int(s.get("charts", 0) or 0) < 1:
                aff -= 25.0
            scored_s.append((aff + same_a_b, d_enriched, s))

    if not scored_s:
        if single_master_locked_s and canon_sc in ("toc", "section_divider", "closing"):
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
        raise ValueError(f"No structurally verified scientific slide found for scene={target_scene!r}, palette={resolved_style!r}")
    scored_s.sort(key=lambda x: -x[0])
    sci_want_dark = expected_polarity == "dark"
    for _sc_val, win_d, win_s in scored_s:
        cand_p = Path(win_d["path"]) if win_d.get("path") else (hf_root / Path(win_d["rel"]))
        if not (cand_p.is_file() and cand_p.stat().st_size > 0):
            cand_p = HFScientificVault(cache_dir=hf_root).fetch_file(win_d["rel"], timeout=120)
        pol = _inspect_pptx_slide_polarity(cand_p, int(win_s["p"]))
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
    raise ValueError(f"No polarity-compatible scientific slide found for scene={target_scene!r}, palette={resolved_style!r}")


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
        raise LookupError(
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
) -> dict[str, Any]:
    """Hot-swap a single slide (1-based `slide_num`) inside `assembled.pptx`, preserving all other slides untouched."""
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

    excluded: set[tuple[str, int]] = set(extra_excluded or set())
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
        rep = _find_verified_replacement_slide(
            mode=mode,
            target_scene=eff_scene,
            resolved_style=resolved_style,
            anchor_deck_meta=anchor_meta,
            excluded_pairs=excluded,
            donor_query=donor_query,
            cache_dir=cache_dir,
            expected_polarity="dark" if want_dark_stage else ("light" if mode == "flagship_3d" else None),
        )

    with tempfile.TemporaryDirectory(prefix="openppt_swap_") as td:
        snap_pptx = Path(td) / "prev_assembled.pptx"
        shutil.copy2(pptx_p, snap_pptx)
        seq: list[dict[str, Any]] = []
        for idx in range(1, total_slides + 1):
            if idx == slide_num:
                # For vault swaps from external/capsule files, mark source_role='donor' during shell harmonization
                # so anchor dark backdrop & top chrome are always unified onto the replacement slide.
                eff_role = (
                    rep["source_role"]
                    if (is_custom_tpl or rep.get("source_role") == "anchor_synth")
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
            harmonize_assembled_shell(pptx_p, pptx_p, h_spec)
            _ensure_swapped_slide_stage_polarity(
                pptx_p,
                slide_num=slide_num,
                want_dark=want_dark_stage,
                ref_dark_hex=ref_dark_hex,
            )
            if mode == "scientific" or (rep["color_family"] and rep["color_family"] != (anchor_meta.get("color_family") or resolved_style)):
                align_donor_slides_to_anchor_hue(pptx_p, pptx_p, seq)

    # Refresh contract & spec_template while preserving deck-level metadata
    new_contract = extract_slot_contract(pptx_p)
    new_contract["topic"] = topic
    new_contract["mode"] = mode
    new_contract["custom_user_template"] = is_custom_tpl
    new_contract["resolved_style"] = resolved_style
    new_contract["font_profile"] = font_profile
    new_contract["anchor_deck"] = anchor_meta

    updated_scenes: list[dict[str, Any]] = []
    for idx in range(1, total_slides + 1):
        if idx == slide_num:
            updated_scenes.append({
                "slide": idx,
                "target_scene": rep["target_scene"],
                "deck_name": rep["deck_name"],
                "orig_p": int(rep["orig_p"]),
            })
        else:
            prev_sc = next((x for x in slide_scenes if int(x.get("slide", 0)) == idx), {"slide": idx, "target_scene": "general_layout", "deck_name": "", "orig_p": idx})
            updated_scenes.append(prev_sc)
    new_contract["slide_scenes"] = updated_scenes
    new_contract["visual_prompts"] = compile_visual_constraints(
        new_contract,
        topic=topic,
        mode=mode,
        style=resolved_style,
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
            st_p.write_text(json.dumps(existing_tpl, ensure_ascii=False, indent=2), encoding="utf-8")
        except Exception:
            st_p.write_text(json.dumps(new_spec_tpl, ensure_ascii=False, indent=2), encoding="utf-8")
    else:
        st_p.write_text(json.dumps(new_spec_tpl, ensure_ascii=False, indent=2), encoding="utf-8")

    swapped_slide_tpl = (new_spec_tpl.get("slides") or {}).get(str(slide_num), {})
    swapped_visuals = [rv for rv in (new_spec_tpl.get("required_visuals") or []) if int(rv.get("slide", 0)) == slide_num]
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
    }

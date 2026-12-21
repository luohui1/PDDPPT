"""201-template HF Scientific PPTX indexer, academic hybrid planner & materializer."""
from __future__ import annotations

import json
from pathlib import Path
import re
from typing import Any, Sequence
import zipfile

from lxml import etree as ET

from ..ooxml.package import EMU, NS
from ..palettes import hex_to_oklch
from ..vault.connectors import HFScientificVault
from ..vault.credentials import get_cache_root
from .cool_bank import (
    SCENE_ALIASES,
    SCENE_LABELS_ZH,
    _BRAND_OR_CONTEST_RESIDUE_RE,
    _CLOSING_THANK_RE,
    _INSTRUCTION_OR_HELP_SLIDE_RE,
    _compute_live_oklch_tacky_penalty,
    _count_slide_items,
    _hint_at,
    _is_clean_closing_slide,
    _is_instruction_or_help_slide,
    _is_real_divider_page,
    align_scene_hints,
    has_persistent_navbar_deck,
    score_card_comparison_fallback,
)
from .diversity import (
    anchor_recency_penalty,
    donor_recency_penalty,
    load_recent_usage,
    normalize_deck_stem,
    record_plan_usage,
    select_diverse_anchor,
    select_diverse_donor,
    topic_hash_int,
)
from .scene_validator import (
    AFFINITY_SCENE_MAP,
    analyze_slide_tables_meta,
    apply_chapter_geometry,
    assembly_policy_summary,
    blocked_anchor_error,
    chart_count,
    comparison_table_count,
    count_fit_delta,
    effective_slide_scene,
    enrich_deck_slides_from_ooxml,
    health_fields,
    is_divider_continuation,
    is_resume_or_portrait_slide_meta,
    is_true_closing_meta,
    is_true_section_divider_meta,
    is_true_toc_meta,
    is_unhealthy,
    mark_divider_continuations,
    missing_structure_penalty,
    normalize_scene_sequence,
    photo_fit_delta,
    prefer_structure_complete,
    reuse_anchor_layout_candidates,
    slide_meta_satisfies_scene,
    widget_fit_delta,
)

DEFAULT_SCIENTIFIC_SCENES = [
    "cover",
    "toc",
    "pain_points",
    "tech_architecture",
    "process_workflow",
    "experimental_results",
    "market_charts",
    "comparison_table",
    "timeline_roadmap",
    "patents_awards",
    "closing",
]

SCIENTIFIC_FONT_PROFILES: dict[str, dict[str, Any]] = {
    "nsfc_navy": {
        "display_ea": "OPPOSans H",
        "display_latin": "Roboto",
        "heading_ea": "HarmonyOS Sans SC Bold",
        "heading_latin": "Roboto",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "Roboto",
        "hero_brush_ea": "OPPOSans H",
        "display_min_pt": 24.0,
    },
    "crimson_award": {
        "display_ea": "Source Han Serif SC Heavy",
        "display_latin": "Georgia",
        "heading_ea": "Noto Serif SC",
        "heading_latin": "Georgia",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "Roboto",
        "hero_brush_ea": "Source Han Serif SC Heavy",
        "display_min_pt": 24.0,
    },
    "teal_lab": {
        "display_ea": "OPPOSans H",
        "display_latin": "Roboto",
        "heading_ea": "OPPOSans B",
        "heading_latin": "Roboto",
        "body_bold_ea": "OPPOSans M",
        "body_ea": "OPPOSans R",
        "body_latin": "Roboto",
        "hero_brush_ea": "OPPOSans H",
        "display_min_pt": 24.0,
    },
    "academic_purple": {
        "display_ea": "Source Han Serif SC Heavy",
        "display_latin": "Georgia",
        "heading_ea": "HarmonyOS Sans SC Bold",
        "heading_latin": "Roboto",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "Roboto",
        "hero_brush_ea": "Source Han Serif SC Heavy",
        "display_min_pt": 24.0,
    },
    "warm_academic": {
        "display_ea": "Source Han Serif SC Heavy",
        "display_latin": "Georgia",
        "heading_ea": "Noto Serif SC",
        "heading_latin": "Georgia",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "Roboto",
        "hero_brush_ea": "Source Han Serif SC Heavy",
        "display_min_pt": 24.0,
    },
    "slate_minimal": {
        "display_ea": "OPPOSans H",
        "display_latin": "Roboto",
        "heading_ea": "HarmonyOS Sans SC Bold",
        "heading_latin": "Roboto",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "Roboto",
        "hero_brush_ea": "OPPOSans H",
        "display_min_pt": 24.0,
    },
}


def infer_scientific_palette(topic: str, style_hint: str = "auto") -> str:
    """Deterministically route scientific presentations across all 6 academic palettes by discipline."""
    if style_hint and style_hint != "auto" and style_hint in SCIENTIFIC_FONT_PROFILES:
        return style_hint
    low = (topic or "").lower()
    if any(k in low for k in ("科技进步奖", "国家重点研发", "重大专项", "成果奖", "结题验收", "国家奖", "党建", "红色", "催化", "电池", "储能", "冶金")):
        return "crimson_award"
    if any(k in low for k in ("生物", "蛋白", "基因", "临床", "医学", "药", "细胞", "生态", "环境", "化学", "农", "海洋", "碳", "alphafold", "protein", "esm", "bio", "med", "chem")):
        return "teal_lab"
    if any(k in low for k in ("大模型", "语言模型", "多模态", "神经网络", "强化学习", "偏好", "扩散", "量子", "光学", "光子", "数学", "脑科学", "天文", "llm", "language model", "dpo", "rlhf", "preference", "diffusion", "transformer", "naturelm", "quantum")):
        return "academic_purple"
    if any(k in low for k in ("gaussian", "splatting", "rendering", "radiance", "渲染", "三维重建", "图形学", "编译器", "操作系统", "体系结构")):
        return "slate_minimal" if (topic_hash_int(low, "sci_gfx") % 2 == 0) else "nsfc_navy"
    if any(k in low for k in ("人文", "历史", "经济", "管理", "社会", "考古", "教育", "心理", "文学", "法学", "moe", "mixture", "混合专家", "材料")):
        return "warm_academic"
    # Spread general engineering/CS topics across nsfc_navy, academic_purple, warm_academic, and crimson_award
    pool = ("nsfc_navy", "nsfc_navy", "academic_purple", "warm_academic", "crimson_award")
    return pool[topic_hash_int(low, "sci_pal") % len(pool)]

_SCI_CORE_TEMPLATES = [
    "templates/自然科学基金科研申报PPT/【蓝色】编号01、国家自然科学基金科研申请汇报答辩PPT模板.pptx",
    "templates/论文答辩汇报/开题答辩PPT/学术答辩合集/Z-202中期答辩ppt/Z-202紫色毕业论文中期答辩通用模板 （红、紫、蓝、绿）01.pptx",
    "templates/国家自然科学申报PPT/7紫色系-国家自然科学项目申请答辩结题汇报PPT.pptx",
    "templates/国家自然科学申报PPT/5绿色系-国家自然科学项目申请答辩结题汇报PPT.pptx",
    "templates/国家自然科学申报PPT/6橙色系-国家自然科学项目申请答辩结题汇报PPT.pptx",
]

_KNOWN_DIRTY_SCIENTIFIC_PENALTIES: tuple[tuple[str, float], ...] = (
    ("学术答辩-08", 72.0),
    ("学术答辩-69", 62.0),
    ("3深蓝白色系", 72.0),
    ("2亮蓝白色系", 68.0),
    ("1深蓝色系", 64.0),
    ("高性能全固态锂电池", 72.0),
    ("青年科学基金项目(等离子体)", 68.0),
    ("等离子体", 64.0),
    ("OD3", 68.0),
    ("基于原子力显微镜", 56.0),
    ("重点项目结题答辩", 54.0),
    ("B-201", 44.0),
)

_AUDITED_SCIENTIFIC_TACKY_PENALTIES: tuple[tuple[str, float], ...] = (
    ("青年科学基金项目(等离子体)", 72.0),
    ("等离子体", 68.0),
    ("2亮蓝白色系", 69.5),
    ("3深蓝白色系", 66.0),
    ("1深蓝色系", 65.5),
    ("高性能全固态锂电池", 64.0),
    ("【蓝粉】", 63.0),
    ("学术答辩-08", 62.0),
    ("重点项目结题答辩", 56.0),
    ("OD3", 54.0),
    ("基于原子力显微镜", 52.0),
)

_SCI_CREST_OR_BOILERPLATE_RE = re.compile(
    r"(依托单位|完成单位|申报单位|XX大学|XX学院|XX系|单击此处编辑母版标题样式|添加学校校徽)",
    re.IGNORECASE,
)


def _classify_color_family(name: str, theme_accent: str | None) -> str:
    nm = name.lower()
    lead = re.split(r"[（(]", nm)[0]
    for probe in (lead, nm):
        if any(k in probe for k in ("灰", "grey", "gray", "slate")):
            return "slate_minimal"
        if any(k in probe for k in ("紫", "purple")):
            return "academic_purple"
        if any(k in probe for k in ("红", "red")):
            return "crimson_award"
        if any(k in probe for k in ("绿", "teal", "green")):
            return "teal_lab"
        if any(k in probe for k in ("橙", "orange", "黄", "金")):
            return "warm_academic"
        if any(k in probe for k in ("蓝", "blue", "深蓝", "浅蓝")):
            return "nsfc_navy"
    if theme_accent:
        _, c, h = hex_to_oklch(theme_accent)
        if c <= 0.03:
            return "slate_minimal"
        if c > 0.04:
            if h < 35 or h >= 330:
                return "crimson_award"
            if 35 <= h < 95:
                return "warm_academic"
            if 145 <= h <= 195:
                return "teal_lab"
            if 265 <= h < 330:
                return "academic_purple"
    return "nsfc_navy"


# v2 (race): table sizes (gantt / reference / layout tables are no comparison tables), divider-vs-TOC by chapter
# numbers. v3 (v0.6.1): table column counts, connector / blip-fill picture counts, max font size. v4: both, so an
# index stores ``table_cols`` + ``cxn_sp`` + ``max_pt`` and ``table_dims`` on every page.
_SCI_BANK_VERSION = "scientific_slide_bank_v4"
_TOC_HEADING_RE = re.compile(r"(?:汇报)?(?:目录|提纲)(?:CONTENTS?)?|CONTENTS?|CATALOG(?:UE)?|OUTLINE|目\s*录", re.I)
_CHAPTER_NUMBER_TOKEN_RE = re.compile(
    r"(?:PART|CHAPTER|SECTION)?\s*0?\d{1,2}|第?[一二三四五六七八九十]{1,3}(?:章|部分|节)?|[壹贰叁肆伍陆柒捌玖拾]", re.I
)


def _classify_scientific_slide(
    pno: int,
    total_slides: int,
    texts: list[str],
    n_charts: int,
    n_tables: int,
    n_pics: int,
    n_vecs: int,
    table_dims: Sequence[tuple[int, int]] | None = None,
    *,
    table_cols: list[int] | None = None,
) -> tuple[str, list[str], float]:
    """Scene label, tags and craft score of one scanned scientific page.

    Table facts come as `table_dims` ((rows, cols) per table, positional) and / or `table_cols` (cols per table,
    keyword); either may be omitted. Divider / TOC branches follow v0.6.1 (no table, no chart, few pictures),
    plus a standalone chapter number marking a sparse page as a divider even under a "目录 CONTENTS" corner label.
    """
    joined = " ".join(texts)
    dims = [(int(r), int(c)) for r, c in (table_dims or [])]
    if table_cols is None and table_dims is not None:
        table_cols = [c for _r, c in dims]
    # Comparison tables: >= 3 rows, 2-8 columns. Gantt schedules (10+ week columns) are timelines; one-column
    # reference lists and 1x1 layout frames are no data tables at all.
    n_cmp = sum(1 for r, c in dims if r >= 3 and 2 <= c <= 8) if dims else n_tables
    is_gantt = any(c >= 10 for _r, c in dims) or any(k in joined for k in ("甘特", "周次", "进度安排"))
    n_numbers = sum(1 for t in texts if _CHAPTER_NUMBER_TOKEN_RE.fullmatch(t.strip()))
    toc_heading = any(_TOC_HEADING_RE.fullmatch(re.sub(r"\s+", "", t)) for t in texts)
    low = joined.lower()
    hdr = texts[0] if texts else ""
    u_sum = sum(len(t) for t in texts)
    tags: list[str] = []
    has_valid_tbl = bool(table_cols) and not any(c > 10 for c in table_cols) and any(2 <= c <= 10 for c in table_cols)
    if table_cols is None:
        has_valid_tbl = n_tables >= 1

    if _INSTRUCTION_OR_HELP_SLIDE_RE.search(joined):
        return "instruction_help", ["instruction_help"], 0.0

    is_toc_hdr = any(k in hdr for k in ("汇报目录", "目录", "提纲")) or any(k in hdr.lower() for k in ("contents", "content", "catalog"))
    is_showcase_or_budget = any(
        k in joined
        for k in ("经费预算", "预算详情", "项目成果展示", "成果展示", "获得的奖项", "授权发明专利", "发表文章", "荣誉证书")
    )

    if pno == 1:
        scene = "cover"
    elif (
        (pno >= max(3, total_slides - 1) or pno == total_slides)
        and n_cmp == 0  # a small layout table for name / date lines is fine on a thanks page
        and n_charts == 0
        and len(texts) <= 10
        and any(k in low for k in ("感谢", "thank", "批评", "指正", "聆听", "汇报完毕", "q&a"))
    ):
        scene = "closing"
    elif (
        # v0.6.1 divider guards: no table, no chart, at most one picture, no showcase / budget page, not p1-p2.
        n_tables == 0
        and n_charts == 0
        and n_pics <= 1
        and not is_showcase_or_budget
        and pno > 2
        and (
            (1 <= len(texts) <= 5 and u_sum <= 60 and re.search(r"(^|[\s/])0?[1-6]([\s/]|$)", joined))
            # One standalone chapter number on a sparse page is a divider, even with a "目录 CONTENTS" corner label.
            or (n_numbers == 1 and len(texts) <= 7 and u_sum <= 90)
        )
    ):
        scene = "section_divider"
    elif (
        n_tables == 0
        and n_charts == 0
        and not re.match(r"^\s*\d+\.\d+", hdr)
        and (
            is_toc_hdr
            or (toc_heading and len(texts) >= 3)  # a "目录" heading box that is not the page's first text box
            or (pno <= 7 and (any(k in joined for k in ("汇报目录", "汇报提纲")) or "contents" in low))
        )
    ):
        scene = "toc"
    elif (
        any(k in joined for k in ("进度", "年度计划", "实施计划", "时间安排", "日程", "里程碑"))
        or (is_gantt and n_tables >= 1)
        or bool(table_cols and any(c > 10 for c in table_cols))
    ):
        scene = "timeline_roadmap"
    elif "参考文献" in joined and n_cmp == 0:
        scene = "general_layout"  # a reference list (often a 1-column table) is no comparison table
    elif (
        (n_tables >= 1 and has_valid_tbl and n_cmp >= 1)
        or (len(texts) >= 8 and n_tables == 0 and any(k in joined for k in ("考核指标", "指标对比", "对比分析")))
    ):
        scene = "comparison_table"
    elif n_charts >= 1:
        scene = "market_charts"
    elif any(k in joined for k in ("研究基础", "前期工作", "已有成果", "论文", "专利", "工作条件", "依托单位", "团队")) or is_showcase_or_budget:
        scene = "patents_awards"
    elif any(k in joined for k in ("实验结果", "实验验证", "表征", "测试", "结果分析", "性能评估", "实验数据")):
        scene = "experimental_results"
    elif any(k in joined for k in ("技术路线", "研究方法", "实验方案", "实验设计", "制备", "工艺流程")):
        scene = "process_workflow"
    elif any(k in joined for k in ("立项依据", "研究背景", "科学意义", "国内外现状", "痛点", "拟解决", "研究需求")):
        scene = "pain_points"
    elif any(k in joined for k in ("研究内容", "研究目标", "科学问题", "核心机制", "关键技术", "假说", "方案框架")):
        scene = "tech_architecture"
    else:
        scene = "general_layout"

    if n_charts >= 1:
        tags.append("has_chart")
        tags.append("market_charts")
    if n_tables >= 1 and has_valid_tbl and n_cmp >= 1 and scene != "timeline_roadmap":
        tags.append("has_table")
        tags.append("comparison_table")
    if n_pics >= 2:
        tags.append("has_pics")

    # Craft score rewards rich editable vector layouts and native visuals; penalizes pure static screenshot pages
    score = 52.0
    score += min(18.0, n_vecs * 0.7)
    score += min(16.0, len(texts) * 1.4)
    score += n_charts * 16.0 + n_tables * 14.0
    if 1 <= n_pics <= 6:
        score += 6.0
    if scene not in ("cover", "section_divider", "closing") and len(texts) < 4:
        score -= 22.0
    if len(texts) >= 6 and u_sum >= 45:
        score += 8.0
    return scene, tags, round(min(100.0, max(10.0, score)), 1)


def _resolve_hf_root(cache_dir: Path | None) -> Path:
    if cache_dir is None:
        return get_cache_root() / "hf_scientific"
    p = Path(cache_dir)
    if p.name == "hf_scientific" or (p / "templates").is_dir() or (p / "scientific_slide_bank.json").is_file():
        return p
    return p / "hf_scientific"


def _load_seed_scientific_bank() -> dict[str, Any]:
    seed_path = Path(__file__).resolve().parents[1] / "library" / "scientific_slide_bank_seed.json"
    if not seed_path.is_file():
        return {"version": "scientific_slide_bank_v1", "total_files": 0, "total_decks": 0, "decks": []}
    return json.loads(seed_path.read_text(encoding="utf-8"))


def _with_runtime_paths(bank: dict[str, Any], root: Path) -> dict[str, Any]:
    decks: list[dict[str, Any]] = []
    for dk in bank.get("decks", []):
        row = dict(dk)
        row["path"] = str(root / Path(row["rel"]))
        decks.append(row)
    return {**bank, "total_decks": len(decks), "decks": decks}


def build_or_load_scientific_bank(
    cache_dir: Path | None = None,
    *,
    force_rebuild: bool = False,
    sync_core: bool = False,
) -> dict[str, Any]:
    """Load portable scientific template catalog and merge any cached local 16:9 `.pptx` scans."""
    root = _resolve_hf_root(cache_dir)
    idx_path = root / "scientific_slide_bank.json"
    if sync_core:
        vault = HFScientificVault(cache_dir=root)
        for rel in _SCI_CORE_TEMPLATES:
            target = root / Path(rel)
            if not target.is_file():
                try:
                    vault.fetch_file(rel, timeout=90)
                except Exception:
                    pass

    seed_bank = _load_seed_scientific_bank()
    seed_decks = [{k: v for k, v in d.items() if k != "path"} for d in seed_bank.get("decks", [])]

    tpl_root = root / "templates"
    pptx_files = sorted(tpl_root.rglob("*.pptx")) if tpl_root.is_dir() else []
    # The index is shared with other openppt versions on this machine: a newer bank version is read as it is (same
    # deck / page fields), never rescanned and overwritten with an older one. When the shared index is newer but
    # stale (templates were added), this version's own scan goes to a side file instead. Older indexes (v1-v3 lack
    # either ``table_dims`` or ``table_cols``) are rescanned and rewritten in place.
    side_path = idx_path.with_name(f"scientific_slide_bank.{_SCI_BANK_VERSION}.json")
    if not force_rebuild:
        for path in (idx_path, side_path):
            cached = _read_bank_index(path)
            if (
                cached is not None
                and cached.get("total_files", 0) == len(pptx_files)
                and _bank_version_no(cached.get("version")) >= _bank_version_no(_SCI_BANK_VERSION)
            ):
                merged_by_rel: dict[str, dict[str, Any]] = {d["rel"]: d for d in seed_decks if d.get("rel")}
                for dk in cached.get("decks", []):
                    if dk.get("rel"):
                        merged_by_rel[dk["rel"]] = {k: v for k, v in dk.items() if k != "path"}
                return _with_runtime_paths(
                    {
                        "version": cached.get("version", "scientific_slide_bank_v1"),
                        "total_files": len(pptx_files),
                        "decks": list(merged_by_rel.values()),
                    },
                    root,
                )

    if not pptx_files and not force_rebuild:
        return _with_runtime_paths(seed_bank, root)

    scanned_decks: list[dict[str, Any]] = []
    for p in pptx_files:
        try:
            with zipfile.ZipFile(p) as zf:
                pres = ET.fromstring(zf.read("ppt/presentation.xml"))
                sz = pres.find("p:sldSz", NS)
                if sz is None:
                    continue
                cx = int(sz.get("cx", "0")) / EMU
                cy = int(sz.get("cy", "0")) / EMU
                # Points (cx*72, cy*72)
                sw_pt, sh_pt = round(cx * 72.0, 1), round(cy * 72.0, 1)
                if cy <= 0 or abs((cx / cy) - (16.0 / 9.0)) > 0.08:
                    continue

                # Read primary theme accent1 hex if available
                theme_hex = None
                theme_names = sorted(n for n in zf.namelist() if n.startswith("ppt/theme/theme") and n.endswith(".xml"))
                if theme_names:
                    t_root = ET.fromstring(zf.read(theme_names[0]))
                    acc1 = t_root.find(".//a:clrScheme/a:accent1/a:srgbClr", NS)
                    if acc1 is not None and acc1.get("val"):
                        theme_hex = acc1.get("val")

                slide_names = sorted(
                    (n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
                    key=lambda s: int(re.search(r"slide(\d+)\.xml", s).group(1)),
                )
                slides_meta: list[dict[str, Any]] = []
                total_charts = 0
                total_tables = 0
                for pno, sp in enumerate(slide_names, start=1):
                    s_root = ET.fromstring(zf.read(sp))
                    pic_els = len(s_root.findall(".//p:pic", NS))
                    shape_blips = sum(
                        1
                        for sh_el in s_root.findall(".//p:sp", NS)
                        if sh_el.find("p:spPr/a:blipFill/a:blip", NS) is not None
                    )
                    pics = pic_els + shape_blips
                    vecs = len(s_root.findall(".//p:sp", NS)) + len(s_root.findall(".//p:grpSp", NS))
                    cxn_sp = len(s_root.findall(".//p:cxnSp", NS))
                    charts = len(s_root.findall(".//c:chart", NS))
                    tbl_els = s_root.findall(".//a:tbl", NS)
                    tables = len(tbl_els)
                    table_dims = [
                        (len(tb.findall("a:tr", NS)), len(tb.findall("a:tblGrid/a:gridCol", NS))) for tb in tbl_els
                    ]
                    table_cols = [c for _r, c in table_dims]
                    total_charts += charts
                    total_tables += tables
                    txts = [
                        "".join(t.text or "" for t in s.findall(".//a:t", NS)).strip()
                        for s in s_root.findall(".//p:sp", NS)
                    ]
                    txts = [t for t in txts if t]
                    max_pt = 0.0
                    for rpr_el in s_root.findall(".//a:rPr", NS):
                        sz_v = rpr_el.get("sz") or ""
                        if sz_v.isdigit():
                            max_pt = max(max_pt, int(sz_v) / 100.0)
                    sc, tags, sc_score = _classify_scientific_slide(
                        pno, len(slide_names), txts, charts, tables, pics, vecs, table_dims, table_cols=table_cols
                    )
                    slides_meta.append({
                        "p": pno,
                        "scene": sc,
                        "tags": tags,
                        "cool_score": sc_score,
                        "hdr": txts[0][:36] if txts else "",
                        "n_t": len(txts),
                        "u_sum": sum(len(t) for t in txts),
                        "max_pt": round(max_pt, 1),
                        "charts": charts,
                        "tables": tables,
                        "table_cols": table_cols,
                        "table_dims": [list(d) for d in table_dims],
                        "cxn_sp": cxn_sp,
                        "pics": pics,
                    })
                rel_p = str(p.relative_to(root)).replace("\\", "/")
                c_fam = _classify_color_family(p.name, theme_hex)
                cov_ok = bool(slides_meta and slides_meta[0]["n_t"] >= 2)
                avg_sc = sum(s["cool_score"] for s in slides_meta) / max(1, len(slides_meta))
                uniq_sc = len({s["scene"] for s in slides_meta})
                deck_score = round(avg_sc + min(15.0, uniq_sc * 1.6) + total_charts * 3.0 + total_tables * 2.5, 1)
                scanned_decks.append({
                    "id": rel_p,
                    "name": p.stem,
                    "rel": rel_p,
                    "mb": round(p.stat().st_size / (1024 * 1024), 2),
                    "size_pt": [sw_pt, sh_pt],
                    "n_slides": len(slides_meta),
                    "color_family": c_fam,
                    "deck_cool_score": deck_score,
                    "cover_editable": cov_ok,
                    "total_charts": total_charts,
                    "total_tables": total_tables,
                    "unique_scenes": uniq_sc,
                    "slides": slides_meta,
                })
        except Exception:
            continue

    merged_by_rel = {d["rel"]: d for d in seed_decks if d.get("rel")}
    for dk in scanned_decks:
        merged_by_rel[dk["rel"]] = dk
    decks_portable = list(merged_by_rel.values())
    bank_portable = {
        "version": _SCI_BANK_VERSION,
        "total_files": len(pptx_files),
        "total_decks": len(decks_portable),
        "decks": decks_portable,
    }
    root.mkdir(parents=True, exist_ok=True)
    shared = _read_bank_index(idx_path)
    newer_shared = shared is not None and _bank_version_no(shared.get("version")) > _bank_version_no(_SCI_BANK_VERSION)
    (side_path if newer_shared else idx_path).write_text(
        json.dumps(bank_portable, ensure_ascii=False, indent=2), encoding="utf-8"
    )
    return _with_runtime_paths(bank_portable, root)


def _bank_version_no(version: Any) -> int:
    """``scientific_slide_bank_v3`` -> 3 (0 when unversioned)."""
    m = re.search(r"_v(\d+)$", str(version or ""))
    return int(m.group(1)) if m else 0


def _read_bank_index(path: Path) -> dict[str, Any] | None:
    if not path.is_file():
        return None
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    return data if isinstance(data, dict) else None


def _is_repeated_chapter_divider_toc(s: dict[str, Any], deck: dict[str, Any] | None) -> bool:
    """Detect partial-highlight chapter divider repeats (e.g. 3+ near-identical TOC-tagged slides at p=2, 5, 12, 15)."""
    if bool(s.get("is_partial_highlight_toc")) or s.get("sub_role") == "chapter_highlight_divider":
        return True
    if not deck:
        return False
    pno = int(s.get("p", 0) or 0)
    s_hdr = str(s.get("hdr") or "").strip()
    generic_toc_hdrs = {"目录", "汇报目录", "目录导航", "提纲", "汇报提纲", "报告提纲", "CONTENT", "CONTENTS", "CATALOG", "INDEX"}
    slides = deck.get("slides") or []
    toc_like = [
        x for x in slides
        if x.get("scene") in ("toc", "section_divider")
        and not _is_instruction_or_help_slide(x)
    ]
    if len(toc_like) < 3:
        return False
    s_nt = _count_slide_items(s.get("n_t"))
    s_us = float(s.get("u_sum", 0) or 0)
    if s_hdr.upper() in generic_toc_hdrs:
        mid_exact = [
            x for x in toc_like
            if int(x.get("p", 0) or 0) != pno
            and int(x.get("p", 0) or 0) > 3
            and str(x.get("hdr") or "").strip().upper() == s_hdr.upper()
            and abs(_count_slide_items(x.get("n_t")) - s_nt) <= 1
        ]
        # Whether pno is 2 (first chapter) or 5/12/15 (later chapters), 3+ identical generic-header TOC slides
        # distributed mid-deck are partial-highlight single-chapter dividers (#D9D9D9 gray siblings).
        if (pno <= 3 and len(mid_exact) >= 2) or (pno > 3 and len(mid_exact) >= 1):
            return True
    siblings = []
    for x in toc_like:
        if x.get("p") == s.get("p"):
            continue
        x_hdr = str(x.get("hdr") or "").strip()
        same_hdr = bool(s_hdr and x_hdr and s_hdr == x_hdr and s_hdr.upper() not in generic_toc_hdrs)
        same_shape = (
            x_hdr.upper() not in generic_toc_hdrs
            and abs(_count_slide_items(x.get("n_t")) - s_nt) <= 1
            and (s_us == 0 or abs(float(x.get("u_sum", 0) or 0) - s_us) <= 14.0)
        )
        if same_hdr or same_shape:
            siblings.append(x)
    has_mid_deck_repeat = any(int(x.get("p", 0) or 0) > 3 for x in siblings) or pno > 3
    return len(siblings) >= 2 and has_mid_deck_repeat


def _sci_slide_affinity(s: dict[str, Any], target_scene: str, deck: dict[str, Any] | None = None) -> float:
    target_scene = SCENE_ALIASES.get(target_scene, target_scene)
    if s.get("scene") == "instruction_help" or _is_instruction_or_help_slide(s):
        return 0.0
    if target_scene == "closing" and not _is_clean_closing_slide(s):
        return 0.0
    if not slide_meta_satisfies_scene(s, target_scene, mode="scientific"):
        return 0.0
    target_scene = AFFINITY_SCENE_MAP.get(target_scene, target_scene)
    if target_scene == "section_divider" and is_divider_continuation(s, deck):
        return 0.0
    sc = effective_slide_scene(s)
    tags = set(s.get("tags", []))
    if sc == "general_layout" and s.get("scene") in ("toc", "section_divider"):
        tags.discard(str(s.get("scene")))
    base = float(s.get("cool_score", 50.0))
    if target_scene == "cover":
        return (base + 30.0) if s["p"] == 1 else 0.0
    if target_scene == "closing":
        if int(s.get("p", 0) or 0) == 1:
            return 0.0
        if not is_true_closing_meta(s, mode="scientific"):
            return 0.0
        return max(5.0, base + 32.0)
    if target_scene == "toc":
        if _is_repeated_chapter_divider_toc(s, deck):
            return 0.0
        if not is_true_toc_meta(s, mode="scientific"):
            return 0.0
        pno = int(s.get("p", 0) or 0)
        hdr_t = str(s.get("hdr") or "").strip()
        toc_score = base + (25.0 if sc == "toc" else 14.0)
        if pno in (2, 3):
            toc_score += 12.0
        elif pno <= 7:
            toc_score += 2.0
        else:
            toc_score -= 30.0
        if any(k in hdr_t.upper() for k in ("目录", "提纲", "CONTENT", "CATALOG")):
            toc_score += 8.0
        return max(5.0, toc_score)
    if target_scene == "section_divider":
        # v0.6.1 validator; a page measured on the template file as a header-bar content page is never a divider.
        if not _is_real_divider_page(s, mode="scientific"):
            return 0.0
        mpt = float(s.get("max_pt", 0.0) or 0.0)
        sc_b = 30.0 if sc == "section_divider" else 18.0
        pt_b = 10.0 if mpt >= 36.0 else 0.0
        return base + sc_b + pt_b
    if target_scene == "comparison_table":
        hdr_s = str(s.get("hdr") or "")
        is_gantt_sched = sc == "timeline_roadmap" or any(k in hdr_s for k in ("进度", "年度计划", "实施计划", "时间安排", "日程"))
        if is_gantt_sched:
            # A schedule's cells are coloured bars, not values: never a comparison table.
            return 0.0
        # v0.6.1 column gate (2-10 cols, no gantt) AND the measured size gate (>= 3 rows, 2-8 cols). Without a real
        # table the planner takes a parallel comparison-card page (v0.6.1 fallback).
        _tb_cnt, has_valid_tbl, has_invalid_tbl = analyze_slide_tables_meta(s.get("tables"), s)
        if has_invalid_tbl or not has_valid_tbl or _tb_cnt < 1 or comparison_table_count(s) < 1:
            return 0.0
        return base + 28.0
    if target_scene == "market_charts":
        # Measured chart containers when indexed, else the bank's count. No chart container: 0 (v0.6.1).
        if chart_count(s) < 1:
            return 0.0
        fig_bonus = 9.0 if 1 <= int(s.get("pics", 0)) <= 3 else 0.0
        return base + 28.0 + fig_bonus
    if target_scene == "experimental_results":
        fig_bonus = 9.0 if 1 <= int(s.get("pics", 0)) <= 3 else 0.0
        if chart_count(s) >= 1:
            return base + 28.0 + fig_bonus
        if sc == target_scene:
            return base + 20.0 + fig_bonus
        if "has_pics" in tags and s.get("n_t", 0) >= 5:
            return base + 18.0 + fig_bonus
        if sc in ("general_layout", "pain_points", "tech_architecture", "process_workflow", "patents_awards") and s.get("n_t", 0) >= 5:
            return base * 0.80
        return 0.0
    fig_b = 8.0 if (target_scene in ("tech_architecture", "process_workflow") and 1 <= int(s.get("pics", 0)) <= 3) else 0.0
    if sc == target_scene:
        return base + 24.0 + fig_b
    if target_scene in tags:
        return base + 14.0 + fig_b
    if target_scene in ("tech_architecture", "process_workflow") and sc in ("tech_architecture", "process_workflow", "general_layout") and s.get("n_t", 0) >= 5:
        return base * 0.85
    if target_scene in ("pain_points", "timeline_roadmap", "patents_awards", "general_layout") and sc in ("general_layout", "pain_points", "tech_architecture", "process_workflow") and s.get("n_t", 0) >= 5:
        return base * 0.82
    return 0.0


def search_scientific_decks(
    bank: dict[str, Any],
    *,
    color_family: str | None = None,
    query: str | None = None,
    top_k: int = 12,
) -> list[dict[str, Any]]:
    rows = []
    for d in bank.get("decks", []):
        if color_family and color_family != "all" and d.get("color_family") != color_family:
            continue
        if query and query.lower() not in (d.get("name", "") + " " + d.get("rel", "")).lower():
            continue
        clean_sc, rest_sc, _ = compute_scientific_restraint_and_cleanliness(d, anchor_query=query)
        d_copy = dict(d)
        d_copy["cleanliness_score"] = clean_sc
        d_copy["restraint_score"] = rest_sc
        rows.append(d_copy)
    rows.sort(
        key=lambda x: (
            0 if (query or float(x.get("cleanliness_score", 80.0)) >= 52.0) else 1,
            -(float(x.get("deck_cool_score", 0.0)) + float(x.get("cleanliness_score", 80.0)) * 0.45 + float(x.get("restraint_score", 80.0)) * 0.25),
            -x.get("unique_scenes", 0),
        )
    )
    return rows[:top_k]


def search_scientific_slides(
    bank: dict[str, Any],
    scene: str,
    *,
    color_family: str | None = None,
    top_k: int = 15,
) -> list[dict[str, Any]]:
    hits = []
    for d_raw in bank.get("decks", []):
        if color_family and color_family != "all" and d_raw.get("color_family") != color_family:
            continue
        d = enrich_deck_slides_from_ooxml(d_raw)
        for s in d.get("slides", []):
            aff = _sci_slide_affinity(s, scene, deck=d)
            if aff > 0:
                hits.append({"score": round(aff, 1), "deck_name": d["name"], "rel": d["rel"], **s})
    hits.sort(key=lambda x: -x["score"])
    return hits[:top_k]


def _dirty_scientific_deck_penalty(deck: dict[str, Any], topic: str = "", anchor_query: str | None = None) -> float:
    nm = f"{deck.get('name', '')} {deck.get('rel', '')}"
    aq_low = (anchor_query or "").strip().lower()
    if aq_low and aq_low in nm.lower():
        return 0.0
    pen = 0.0
    for tok, p_val in _KNOWN_DIRTY_SCIENTIFIC_PENALTIES:
        if tok in nm:
            if aq_low and tok.lower() in aq_low:
                continue
            pen = max(pen, p_val)
    if any(k in nm for k in ("粉", "pink")):
        pen = max(pen, 54.0)
    if "文献汇报论文答辩" in nm and int(deck.get("n_slides", 0) or 0) >= 50:
        pen = max(pen, 46.0)
    if not any(k in (topic or "") for k in ("职称", "候选人", "长江学者", "个人", "晋升", "聘任")):
        if any(k in nm for k in ("长江学者", "副教授职称", "多铁材料")):
            pen = max(pen, 52.0)
    slides = deck.get("slides") or []
    if slides and "单击此处编辑母版标题样式" in str(slides[0].get("hdr") or ""):
        pen += 22.0
    return pen


def compute_scientific_restraint_and_cleanliness(
    deck: dict[str, Any],
    *,
    topic: str = "",
    anchor_query: str | None = None,
) -> tuple[float, float, float]:
    """Return deterministic `(cleanliness_score, restraint_score, effective_dirty_penalty)` in `[0..100]`."""
    nm = f"{deck.get('name', '')} {deck.get('rel', '')}"
    audited_tacky = 0.0
    for tok, t_val in _AUDITED_SCIENTIFIC_TACKY_PENALTIES:
        if tok in nm:
            audited_tacky = max(audited_tacky, t_val)
    tacky_pen = max(audited_tacky, _compute_live_oklch_tacky_penalty(deck))
    restraint_score = round(max(0.0, min(100.0, 92.0 - tacky_pen)), 1)

    intrinsic_dirty = _dirty_scientific_deck_penalty(deck, topic=topic, anchor_query=None)
    eff_dirty = _dirty_scientific_deck_penalty(deck, topic=topic, anchor_query=anchor_query)

    slides = list(deck.get("slides") or [])
    usable = [s for s in slides if not _is_instruction_or_help_slide(s) and s.get("scene") != "instruction_help"]
    interior = [s for s in usable if int(s.get("p", 0) or 0) > 1]

    meta_pen = 0.0
    if "学术答辩静" in nm and "无校徽" not in nm:
        meta_pen += 18.0
    if not bool(deck.get("cover_editable", True)):
        meta_pen += 22.0
    if slides and "单击此处编辑母版标题样式" in str(slides[0].get("hdr") or ""):
        meta_pen += 20.0
    p1_pics = _count_slide_items(slides[0].get("pics") if "pics" in slides[0] else slides[0].get("pic")) if slides else 0
    if p1_pics >= 5 and "无校徽" not in nm:
        meta_pen += min(16.0, (p1_pics - 3) * 3.5)

    if slides:
        avg_pics = sum(_count_slide_items(s.get("pics") if "pics" in s else s.get("pic")) for s in slides) / float(len(slides))
        max_pics = max((_count_slide_items(s.get("pics") if "pics" in s else s.get("pic")) for s in slides), default=0)
        if avg_pics > 3.5 or max_pics >= 14:
            meta_pen += min(20.0, max(0.0, (avg_pics - 3.0) * 4.5) + (6.0 if max_pics >= 14 else 0.0))

    crest_hits = sum(
        1 for s in usable
        if _SCI_CREST_OR_BOILERPLATE_RE.search(str(s.get("hdr") or ""))
        or _BRAND_OR_CONTEST_RESIDUE_RE.search(str(s.get("hdr") or ""))
    )
    explicit_brand = float(deck.get("brand_density", 0.0) or 0.0)
    if crest_hits > 0 or explicit_brand > 0.0:
        meta_pen += min(22.0, crest_hits * 5.5 + explicit_brand * 25.0)

    struct_boost = 0.0
    if "无校徽" in nm:
        struct_boost += 5.0
    if any(is_true_toc_meta(s, mode="scientific") and not _is_repeated_chapter_divider_toc(s, deck) for s in interior):
        struct_boost += 6.0
    if any(is_true_closing_meta(s, mode="scientific") for s in interior):
        struct_boost += 6.0
    if any(is_true_section_divider_meta(s, mode="scientific") for s in interior):
        struct_boost += 5.0
    if restraint_score >= 76.0:
        struct_boost += 5.0

    cleanliness_score = round(
        max(0.0, min(100.0, 82.0 + struct_boost - meta_pen - intrinsic_dirty * 0.72 - tacky_pen * 0.42)),
        1,
    )
    if not anchor_query and cleanliness_score < 58.0:
        eff_dirty = max(eff_dirty, round((60.0 - cleanliness_score) * 1.15, 1))
    return cleanliness_score, restraint_score, eff_dirty


SCI_CLEAN_FLOOR = 52.0
SCI_DIRTY_CEIL = 50.0


def scientific_tint_penalty(deck: dict[str, Any]) -> float:
    """The planner's score penalty for pink-tinted decks (24) and the crested 学术答辩静 series (36)."""
    name = str(deck.get("name") or "")
    if any(k in name for k in ("粉", "pink")):
        return 24.0
    if "学术答辩静" in name and "无校徽" not in name:
        return 36.0
    return 0.0


def unnamed_anchor_gate(deck: dict[str, Any], topic: str, *, editable_cover_pool: bool = False) -> str | None:
    """Why `plan_scientific_deck` would never pick ``deck`` as the anchor of ``topic`` when no template is named
    (dirty / pink penalty >= 50, cleanliness below 52, a non-editable cover while editable ones exist), or None.
    Applied by the automatic anchor pick before ranking; ``templates suggest`` only ranks these lower
    (``anchor_query`` is exempt from these gates). ``deck`` may be a bare pool record (name / rel only)."""
    dirty = _dirty_scientific_deck_penalty(deck, topic=topic)
    if dirty >= SCI_DIRTY_CEIL:
        return f"v0.6.1 脏模板/撞色罚分 {dirty:.0f}"
    clean = compute_scientific_restraint_and_cleanliness(deck, topic=topic)[0]
    if clean < SCI_CLEAN_FLOOR:
        return f"清洁度 {clean:.0f}（低于 {SCI_CLEAN_FLOOR:g}）"
    if editable_cover_pool and not deck.get("cover_editable", True):
        return "封面文字不可编辑"
    return None


def _pick_sci_synth_base_slide(
    anchor: dict[str, Any],
    used_anchor_p: set[int],
) -> dict[str, Any]:
    """Pick a clean same-master interior base slide on a scientific anchor for `source_role='anchor_synth'`."""
    all_slides = list(anchor.get("slides") or [])
    if not all_slides:
        return {"p": 1, "scene": "general_layout", "hdr": "", "n_t": 0, "charts": 0, "tables": 0}
    total_n = len(all_slides)
    showcase_kws = ("成果展示", "经费预算", "专利", "获奖", "发表文章", "考核", "荣誉证书")

    def _is_clean_interior(s: dict[str, Any], *, require_unused: bool) -> bool:
        pno = int(s.get("p", 0) or 0)
        if pno <= 1:
            return False
        if require_unused and pno in used_anchor_p:
            return False
        if _is_instruction_or_help_slide(s) or s.get("scene") in ("cover", "instruction_help"):
            return False
        if bool(s.get("has_dead_color_block")):
            return False
        if _count_slide_items(s.get("charts")) > 0 or _count_slide_items(s.get("tables")) > 0:
            return False
        if any(is_resume_or_portrait_slide_meta(s)):
            return False
        if any(k in str(s.get("hdr") or "") for k in showcase_kws):
            return False
        if int(s.get("content_pics", 0) or 0) > 2:
            return False
        return True

    def _sort_key(s: dict[str, Any]) -> tuple[Any, ...]:
        pic_n = _count_slide_items(s.get("pics") if "pics" in s else s.get("pic"))
        return (
            int(s.get("content_pics", 0) or 0),
            0 if pic_n <= 2 else (1 if pic_n <= 4 else 2),
            0 if int(s.get("p", 0) or 0) not in used_anchor_p else 1,
            _count_slide_items(s.get("n_t")),
            int(s.get("p", 999) or 999),
        )

    unused_clean = [s for s in all_slides if _is_clean_interior(s, require_unused=True)]
    if unused_clean:
        unused_clean.sort(key=_sort_key)
        return unused_clean[0]

    if total_n > 6:
        any_clean = [s for s in all_slides if _is_clean_interior(s, require_unused=False)]
        if any_clean:
            any_clean.sort(key=_sort_key)
            return any_clean[0]
        any_non_help = [
            s for s in all_slides
            if int(s.get("p", 0) or 0) > 1
            and not _is_instruction_or_help_slide(s)
            and s.get("scene") != "instruction_help"
        ]
        if any_non_help:
            any_non_help.sort(key=_sort_key)
            return any_non_help[0]

    clean_p1 = [
        s for s in all_slides
        if int(s.get("p", 0) or 0) == 1
        and not _is_instruction_or_help_slide(s)
        and _count_slide_items(s.get("charts")) == 0
        and _count_slide_items(s.get("tables")) == 0
    ]
    if clean_p1:
        return clean_p1[0]

    fallback_interior = [s for s in all_slides if int(s.get("p", 0) or 0) > 1 and not _is_instruction_or_help_slide(s)]
    if fallback_interior:
        fallback_interior.sort(key=_sort_key)
        return fallback_interior[0]
    return all_slides[0]


def plan_scientific_deck(
    topic: str,
    *,
    palette: str = "nsfc_navy",
    scenes: Sequence[str] | None = None,
    scene_counts: Sequence[int | None] | None = None,
    scene_photos: Sequence[int | None] | None = None,
    scene_charts: Sequence[int | None] | None = None,
    scene_tables: Sequence[int | None] | None = None,
    anchor_query: str | None = None,
    variant: int | None = None,
    max_donors: int = 0,
    bank: dict[str, Any] | None = None,
    cache_dir: Path | None = None,
    record_usage: bool = True,
    include_unhealthy: bool = False,
) -> dict[str, Any]:
    """Select one clean, cohesive academic Anchor deck (v0.6.1 cleanliness / native TOC+closing gates) and plan on it.

    With `max_donors=0` (default) content pages come from the anchor deck; when it runs out of fitting pages its
    own layouts are re-used instead of silently dropping the slide or mixing decks. A missing TOC / closing page
    is borrowed from a same-palette real designer page (else synthesized on the anchor master); a missing chapter
    divider is omitted (``sequence_repairs`` + ``assembly_policy.scene_gaps``) unless `max_donors >= 1`.
    `scene_counts` / `scene_photos` give per requested page the content item / image count.

    Blocked templates (user blocklist) are never used; naming only blocked decks in `anchor_query` raises
    ``VaultError("TEMPLATE_BLOCKED")``. Templates measured below ``HEALTH_FLOOR`` are not auto-picked unless
    `anchor_query` names them or `include_unhealthy` is set (or nothing else fits). An `anchor_query` matching no
    template picks by score with health still applied, and the plan carries ``anchor_query_unmatched``.
    """
    bank = bank or build_or_load_scientific_bank(cache_dir)
    mark_divider_continuations(bank, cache_dir)
    anchor_unmatched = False
    if anchor_query:
        named = [d for d in bank.get("decks", []) if anchor_query.lower() in (d.get("name", "") + " " + d.get("rel", "")).lower()]
        if named and all(d.get("blocked") for d in named):
            raise blocked_anchor_error(named[0])
        # A query naming no template (a typo) picks by score below: health still applies, since nobody chose that deck.
        anchor_unmatched = not named
    skip_unhealthy = not include_unhealthy and (not anchor_query or anchor_unmatched)
    held_unhealthy = 0
    raw_input_scenes = list(scenes) if scenes else list(DEFAULT_SCIENTIFIC_SCENES)
    req_scenes, sequence_repairs = normalize_scene_sequence(raw_input_scenes, mode="scientific")

    def _canonical_sci_scene(sc_tok: str) -> str:
        s_clean = str(sc_tok or "").strip()
        s_low = s_clean.lower()
        if s_low in ("cover", "toc", "section_divider", "closing"):
            return s_low
        return SCENE_ALIASES.get(s_clean, SCENE_ALIASES.get(s_low, s_clean))

    req_canon_set = {_canonical_sci_scene(sc) for sc in req_scenes}
    # Requested page (0-based) each normalized page stands for: per-page hints and scene_gaps follow it.
    req_src = align_scene_hints(raw_input_scenes, req_scenes)
    # Content items per requested page (3 points -> prefer a 3-card page); None / 0 = no preference.
    want_items = [_hint_at(scene_counts, src) for src in req_src]
    # Images per requested page (2 figures -> prefer a page with 2 photo slots, 0 -> a page without); None = no preference.
    want_photos = [_hint_at(scene_photos, src) for src in req_src]
    want_charts = [_hint_at(scene_charts, src) for src in req_src]
    want_tables = [_hint_at(scene_tables, src) for src in req_src]
    n_tbl_req = sum(
        1 for idx_r, sc_r in enumerate(req_scenes)
        if (want_tables[idx_r] or 0) >= 1 or _canonical_sci_scene(sc_r) == "comparison_table"
    )
    n_ch_req = sum(
        1 for idx_r, sc_r in enumerate(req_scenes)
        if (want_charts[idx_r] or 0) >= 1 or _canonical_sci_scene(sc_r) == "market_charts"
    )
    is_auto_pal = not palette or palette == "auto"
    inferred_fam = infer_scientific_palette(topic, style_hint=palette)
    target_fam = inferred_fam
    usage = load_recent_usage(cache_dir)

    has_editable_sci_cover = any(
        bool(d.get("cover_editable", True))
        for d in bank.get("decks", [])
        if is_auto_pal or d.get("color_family") == target_fam
    )
    candidates = []
    for d_raw in bank.get("decks", []):
        if d_raw.get("broken") or d_raw.get("blocked"):
            continue  # its downloaded package failed to open (page index) / the user blocked it
        if skip_unhealthy and is_unhealthy(d_raw):
            held_unhealthy += 1
            continue  # measured template health below the floor (see deck["health_reasons"])
        if not anchor_query and has_editable_sci_cover and not d_raw.get("cover_editable", True):
            continue
        if anchor_query:
            if anchor_query.lower() not in (d_raw.get("name", "") + " " + d_raw.get("rel", "")).lower():
                continue
        elif not is_auto_pal:
            if d_raw.get("color_family") != target_fam:
                continue
        d = enrich_deck_slides_from_ooxml(d_raw)
        usable_d = [s for s in d.get("slides", []) if not _is_instruction_or_help_slide(s) and s.get("scene") != "instruction_help"]
        usable_n = len(usable_d)
        min_rich_s = max(12, len(req_scenes) + 1)
        rich_b = 12.0 if usable_n >= min_rich_s else (4.0 if usable_n >= len(req_scenes) else -28.0)

        has_indep_clos = any(int(s.get("p", 0)) > 1 and _sci_slide_affinity(s, "closing", deck=d) > 0 for s in usable_d)
        clos_b = 18.0 if has_indep_clos else -24.0

        ready_b = 0.0
        if "toc" in req_canon_set:
            ready_b += 18.0 if any(_sci_slide_affinity(s, "toc", deck=d) > 0 for s in usable_d) else -18.0
        if "section_divider" in req_canon_set:
            ready_b += 16.0 if any(_is_real_divider_page(s, mode="scientific") for s in usable_d) else -10.0
        if n_tbl_req >= 1:
            if any(_sci_slide_affinity(s, "comparison_table", deck=d) > 0 for s in usable_d):
                ready_b += 14.0
            else:
                ready_b -= 22.0
        if n_ch_req >= 1:
            deck_ch_n = sum(1 for s in usable_d if int(s.get("p", 0) or 0) > 1 and chart_count(s) >= 1)
            if deck_ch_n >= n_ch_req:
                ready_b += 16.0
            elif deck_ch_n >= 1:
                ready_b += 6.0
            else:
                ready_b -= 16.0

        # Prefer standard 960x540 clean academic decks and penalize photo-heavy clinical/bone-repair or dirty decks
        std_bonus = 10.0 if abs(d["size_pt"][0] - 960.0) <= 4.0 else 0.0
        nsfc_bonus = 8.0 if (
            ("学术答辩静" not in d["name"] or "无校徽" in d["name"])
            and "组会" not in d["name"]
            and any(k in d["name"] for k in ("国家自然", "自然科学", "科学进步", "通用模板", "毕业论文", "开题", "重点研发", "无校徽"))
        ) else 0.0
        core_bonus = 6.0 if (d.get("rel") in _SCI_CORE_TEMPLATES and "组会" not in d["name"]) else 0.0
        fam_bonus = (5.0 if is_auto_pal else 24.0) if d.get("color_family") == inferred_fam else 0.0
        clean_sc, restraint_sc, dirty_pen = compute_scientific_restraint_and_cleanliness(
            d, topic=topic, anchor_query=anchor_query
        )
        light_txt_r = float(d.get("light_text_ratio", 0.0) or 0.0)
        white_canvas_bonus = 14.0 if light_txt_r <= 0.35 else (-24.0 if light_txt_r >= 0.55 else 0.0)
        tint_pen = scientific_tint_penalty(d)
        total_pics_d = sum(int(s.get("pics", 0)) for s in d.get("slides", []))
        avg_pics = total_pics_d / max(1, len(d.get("slides", [])))
        cov_toc_pics = sum(int(s.get("pics", 0)) for s in d.get("slides", [])[:2])
        heavy_pic_pen = max(0.0, (avg_pics - 3.2) * 5.5) + max(0.0, (cov_toc_pics - 4) * 3.0)
        raw_rec = 0.0 if anchor_query else anchor_recency_penalty(d.get("name", ""), usage)
        rec_pen = min(12.0, raw_rec * 0.27)
        used: set[int] = set()
        strong = 0
        for sc_raw in req_scenes:
            sc_c = _canonical_sci_scene(sc_raw)
            if sc_c == "section_divider":
                if any(_is_real_divider_page(s, mode="scientific") for s in usable_d):
                    strong += 1
                continue
            best_s = None
            best_a = 0.0
            for s in usable_d:
                if s["p"] in used:
                    continue
                a = _sci_slide_affinity(s, sc_c, deck=d)
                if a > best_a:
                    best_a = a
                    best_s = s
            if best_s is not None and best_a >= 70.0:
                used.add(best_s["p"])
                strong += 1
        aesthetic_delta = (clean_sc - 70.0) * 0.68 + (restraint_sc - 65.0) * 0.36
        score = (
            min(float(d.get("deck_cool_score", 0.0)), 115.0) * 0.32
            + min(strong, 6) * 2.5
            + fam_bonus
            + std_bonus
            + nsfc_bonus
            + core_bonus
            + rich_b
            + clos_b
            + ready_b
            + white_canvas_bonus
            + aesthetic_delta
            - tint_pen
            - dirty_pen
            - heavy_pic_pen
            - rec_pen
            # Measured-geometry second opinion on TOC / divider pages (ready_b above is the first).
            - missing_structure_penalty(d, [_canonical_sci_scene(x) for x in req_scenes], "scientific")[0]
        )
        candidates.append((round(score, 1), strong, d))

    if not candidates and held_unhealthy and not anchor_unmatched:
        # Every fitting template measured unhealthy: use them rather than fall back to an unrelated deck.
        return plan_scientific_deck(
            topic, palette=palette, scenes=scenes, scene_counts=scene_counts, scene_photos=scene_photos,
            scene_charts=scene_charts, scene_tables=scene_tables,
            anchor_query=anchor_query, variant=variant, max_donors=max_donors, bank=bank, cache_dir=cache_dir,
            record_usage=record_usage, include_unhealthy=True,
        )
    if not candidates:
        pool = [d for d in bank.get("decks", []) if not d.get("blocked") and not d.get("broken")]
        if skip_unhealthy:
            # Best-scored fallback: never a template measured below HEALTH_FLOOR while a healthy one exists.
            pool = [d for d in pool if not is_unhealthy(d)] or pool
        candidates = [
            (d.get("deck_cool_score", 0.0), d.get("unique_scenes", 0), enrich_deck_slides_from_ooxml(d)) for d in pool
        ]
    if not candidates:
        raise ValueError("Scientific template bank is empty; run distillation or provide templates.")
    if not anchor_query or anchor_unmatched:
        # v0.6.1 gates; a query naming no template is no choice either, so the gates still apply.
        clean_sci_gated = [
            item for item in candidates
            if compute_scientific_restraint_and_cleanliness(item[2], topic=topic)[0] >= SCI_CLEAN_FLOOR
            and _dirty_scientific_deck_penalty(item[2], topic=topic) < SCI_DIRTY_CEIL
        ]
        if clean_sci_gated:
            candidates = clean_sci_gated
        need_sci_toc = "toc" in req_canon_set
        need_sci_clos = "closing" in req_canon_set

        def _sci_has_native_toc_and_closing(cand_d: dict[str, Any]) -> bool:
            us_d = [
                s for s in cand_d.get("slides", [])
                if not _is_instruction_or_help_slide(s) and s.get("scene") != "instruction_help"
            ]
            toc_ps = {
                int(s.get("p", 0) or 0)
                for s in us_d
                if int(s.get("p", 0) or 0) > 1 and _sci_slide_affinity(s, "toc", deck=cand_d) > 0
            }
            clos_ps = {
                int(s.get("p", 0) or 0)
                for s in us_d
                if int(s.get("p", 0) or 0) > 1 and _sci_slide_affinity(s, "closing", deck=cand_d) > 0
            }
            eff_need_toc = need_sci_toc and not has_persistent_navbar_deck(cand_d)
            if eff_need_toc and not toc_ps:
                return False
            if need_sci_clos and not clos_ps:
                return False
            if eff_need_toc and need_sci_clos and len(toc_ps | clos_ps) < 2:
                return False
            return True

        complete_sci_gated = [item for item in candidates if _sci_has_native_toc_and_closing(item[2])]
        if complete_sci_gated:
            candidates = complete_sci_gated
    candidates.sort(key=lambda z: (-z[0], -z[1]))
    if (not anchor_query or anchor_unmatched) and not is_auto_pal and not any(k in str(target_fam).lower() for k in ("pink", "rose")):
        # An explicit non-pink palette never rotates onto a pink-tinted deck, whatever the usage-recency state:
        # recency penalties on the top decks could otherwise pull it into the diversity window.
        untinted = [c for c in candidates if not any(k in c[2].get("name", "") for k in ("粉", "pink"))]
        if untinted:
            candidates = untinted
    if anchor_query:
        _, _, anchor = candidates[0]
    else:
        win_s = 14.0 if is_auto_pal else 10.0
        pool_s = 24 if is_auto_pal else 8
        candidates = prefer_structure_complete(
            candidates, [_canonical_sci_scene(x) for x in req_scenes], "scientific", win_s
        )
        anchor = select_diverse_anchor(candidates, topic=topic, variant=variant, score_window=win_s, max_pool=pool_s)
    if is_auto_pal and anchor.get("color_family"):
        target_fam = str(anchor["color_family"])

    def _sci_stem(nm: str) -> str:
        s = re.sub(r"【[^】]*】", "", nm or "")
        s = re.sub(r"\([^)]*\)|（[^）]*）", "", s)
        s = re.sub(r"^\d+[-_.\s]*|(?:深|浅|亮)?[蓝红紫绿橙粉白]+色系[-_.\s]*|编号\d+[、.\s]*", "", s)
        return s.strip().lower()

    anchor_stem = _sci_stem(anchor["name"])
    has_navbar_lock = has_persistent_navbar_deck(anchor)
    anchor_usable_slides = [
        s for s in anchor.get("slides", [])
        if not _is_instruction_or_help_slide(s) and s.get("scene") != "instruction_help"
    ]
    anchor_usable_count = len(anchor_usable_slides)
    anchor_content_count = sum(
        1 for s in anchor_usable_slides if int(s.get("p", 0) or 0) > 1 and s.get("scene") != "closing"
    )
    n_dividers_req = sum(1 for sc_raw in req_scenes if _canonical_sci_scene(sc_raw) == "section_divider")
    unique_slots_needed = sum(1 for sc_raw in req_scenes if _canonical_sci_scene(sc_raw) != "section_divider") + (1 if n_dividers_req > 0 else 0)

    if has_navbar_lock:
        deck_max_donors = 0
    elif max_donors <= 0:
        if (
            anchor_query
            and unique_slots_needed > anchor_usable_count
            and anchor_content_count <= 1
            and len(bank.get("decks", [])) > 1
        ):
            deck_max_donors = 1
        else:
            deck_max_donors = 0
    elif unique_slots_needed > max(1, anchor_usable_count):
        deck_max_donors = max(max_donors, min(3, 1 + (unique_slots_needed - anchor_usable_count + 2) // 3))
    else:
        deck_max_donors = max_donors

    used_anchor_p: set[int] = set()
    anchor_reuse_counts: dict[int, int] = {}
    scene_gaps: list[dict[str, Any]] = []
    plan_slides: list[dict[str, Any]] = []
    donor_decks_used: dict[str, int] = {}

    def _pick_compatible_real_sci_skeleton_donor(target_sc: str) -> tuple[float, dict[str, Any], dict[str, Any]] | None:
        """Borrow a real designer `toc`, `section_divider`, or `closing` slide of matching academic palette instead of hand-crafting."""
        if len(bank.get("decks", [])) <= 1:
            return None
        if has_navbar_lock and target_sc in ("toc", "section_divider"):
            return None
        cands_sk: list[tuple[float, float, dict[str, Any], dict[str, Any]]] = []
        for dd_raw in bank.get("decks", []):
            if dd_raw["id"] == anchor["id"] or dd_raw.get("blocked") or dd_raw.get("broken"):
                continue
            if is_unhealthy(dd_raw):
                continue  # never borrow a structure page from a template held back by its measured health
            if _dirty_scientific_deck_penalty(dd_raw, topic=topic) >= 50.0:
                continue
            if anchor_stem and _sci_stem(dd_raw["name"]) == anchor_stem:
                continue
            if dd_raw.get("color_family") != anchor.get("color_family"):
                continue
            if target_fam == "nsfc_navy" and any(k in dd_raw["name"] for k in ("粉", "pink")):
                continue
            if has_persistent_navbar_deck(dd_raw) and target_sc in ("toc", "section_divider"):
                continue
            dd = enrich_deck_slides_from_ooxml(dd_raw)
            local_b = 22.0 if (dd.get("path") and Path(str(dd["path"])).is_file()) else 0.0
            reuse_b = 14.0 if dd["rel"] in donor_decks_used else 0.0
            same_sz_b = 10.0 if tuple(round(x) for x in dd["size_pt"]) == tuple(round(x) for x in anchor["size_pt"]) else -20.0
            core_b = 14.0 if dd.get("rel") in _SCI_CORE_TEMPLATES else 0.0
            for ds in dd.get("slides", []):
                if _is_instruction_or_help_slide(ds):
                    continue
                da = _sci_slide_affinity(ds, target_sc, deck=dd)
                if da <= 0.0:
                    continue
                if any(ps["rel"] == dd["rel"] and ps["orig_p"] == ds["p"] for ps in plan_slides):
                    continue
                cands_sk.append((da + local_b + reuse_b + same_sz_b + core_b, da, dd, ds))
        if not cands_sk:
            return None
        cands_sk.sort(key=lambda z: -z[0])
        return select_diverse_donor(
            cands_sk,
            topic=topic,
            scene_salt=f"sciskel:{target_sc}",
            variant=variant,
            score_window=8.0,
            max_pool=4,
        )

    # Pre-select a SINGLE canonical section_divider slide on the Anchor deck so all N>=2 chapter dividers
    # clone the exact same layout. When the Anchor lacks a true section_divider:
    # - If `deck_max_donors > 0`, borrow 1 canonical same-palette real designer divider;
    # - Otherwise (`--max-donors 0` default), DO NOT force-add hand-crafted transition boxes — omit `section_divider`!
    canon_divider_slide: dict[str, Any] | None = None
    canon_donor_divider: tuple[float, dict[str, Any], dict[str, Any]] | None = None
    if n_dividers_req >= 1:
        true_divs = [
            s for s in anchor_usable_slides
            if _is_real_divider_page(s, mode="scientific") and not is_divider_continuation(s, anchor)
        ]
        if true_divs:
            true_divs.sort(
                key=lambda s: (
                    0 if s.get("scene") == "section_divider" else 1,
                    0 if re.search(r"(?:^|\D)0?1(?:\D|$)|研究背景|立项|绪论|文献基本", str(s.get("hdr") or "")) else 1,
                    -_sci_slide_affinity(s, "section_divider", deck=anchor),
                    int(s.get("p", 999)),
                )
            )
            canon_divider_slide = true_divs[0]
            only_closing = (
                "closing" in req_canon_set
                and _sci_slide_affinity(canon_divider_slide, "closing", deck=anchor) > 0
                and sum(1 for s in anchor_usable_slides if int(s.get("p", 0)) > 1 and _sci_slide_affinity(s, "closing", deck=anchor) > 0) <= 1
            )
            if not only_closing:
                used_anchor_p.add(int(canon_divider_slide["p"]))
        elif deck_max_donors > 0 and not has_navbar_lock:
            canon_donor_divider = _pick_compatible_real_sci_skeleton_donor("section_divider")

        if canon_divider_slide is None and canon_donor_divider is None:
            if any(_canonical_sci_scene(s_tok) != "section_divider" for s_tok in req_scenes):
                keep_i = [i for i, s_tok in enumerate(req_scenes) if _canonical_sci_scene(s_tok) != "section_divider"]
                for i, s_tok in enumerate(req_scenes):
                    if _canonical_sci_scene(s_tok) == "section_divider":
                        # The outline / page map needs to know this requested page got no slide.
                        scene_gaps.append({
                            "requested_index": (req_src[i] + 1) if req_src[i] is not None else i + 1,
                            "scene": "section_divider",
                            "reason": "anchor_has_no_true_divider",
                        })
                req_scenes = [req_scenes[i] for i in keep_i]
                req_src = [req_src[i] for i in keep_i]
                want_items = [want_items[i] for i in keep_i]
                want_photos = [want_photos[i] for i in keep_i]
                want_charts = [want_charts[i] for i in keep_i]
                want_tables = [want_tables[i] for i in keep_i]
                n_dividers_req = 0
                if "omitted_unsupported_section_divider" not in sequence_repairs:
                    sequence_repairs.append("omitted_unsupported_section_divider")

    toc_chapters_target = n_dividers_req if n_dividers_req >= 2 else 4
    div_ord_by_i: dict[int, int] = {}
    _div_seen = 0
    for _i_d, _sc_d in enumerate(req_scenes):
        if _canonical_sci_scene(_sc_d) == "section_divider":
            _div_seen += 1
            div_ord_by_i[_i_d] = _div_seen

    placed_by_i: dict[int, dict[str, Any]] = {}
    anchor_by_p: dict[int, dict[str, Any]] = {int(s["p"]): s for s in anchor.get("slides", []) if "p" in s}

    def _sci_eff_widgets(idx0: int, sc_c: str) -> tuple[int | None, int | None, int | None, int | None]:
        if sc_c in ("cover", "toc", "section_divider", "closing"):
            return None, None, None, None
        aff_sc = AFFINITY_SCENE_MAP.get(sc_c, sc_c)
        wc = (
            want_charts[idx0]
            if want_charts[idx0] is not None
            else (1 if aff_sc == "market_charts" else (None if aff_sc in ("experimental_results", "finance_equity") else 0))
        )
        wt = (
            want_tables[idx0]
            if want_tables[idx0] is not None
            else (1 if aff_sc == "comparison_table" else (None if aff_sc in ("experimental_results", "finance_equity") else 0))
        )
        return wc, wt, want_photos[idx0], want_items[idx0]

    def _sci_assign_priority(idx0: int) -> tuple[int, int]:
        sc_c = _canonical_sci_scene(req_scenes[idx0])
        aff_sc = AFFINITY_SCENE_MAP.get(sc_c, sc_c)
        wc, wt, wp, wi = _sci_eff_widgets(idx0, sc_c)
        if sc_c in ("cover", "toc", "section_divider", "closing"):
            tier = 0
        elif (wt or 0) >= 1 or aff_sc == "comparison_table":
            tier = 1
        elif (wc or 0) >= 1 or aff_sc == "market_charts":
            tier = 2
        elif (wp or 0) >= 1:
            tier = 3
        elif wc is None and aff_sc in ("experimental_results", "finance_equity"):
            tier = 4
        elif (wi or 0) >= 2:
            tier = 5
        else:
            tier = 6
        return (tier, idx0)

    def _sci_diversity_delta(cand_s: dict[str, Any], idx0: int) -> float:
        c_it = cand_s.get("idx_items")
        c_nt = _count_slide_items(cand_s.get("n_t"))
        c_ch = chart_count(cand_s)
        c_tb = _count_slide_items(cand_s.get("tables"))
        if c_ch > 0 or c_tb > 0:
            return 0.0
        pen_d = 0.0
        for j_idx, ps_j in placed_by_i.items():
            if ps_j.get("target_scene") in ("cover", "toc", "section_divider", "closing"):
                continue
            if ps_j.get("rel") != anchor.get("rel"):
                continue
            other_s = anchor_by_p.get(int(ps_j.get("orig_p") or 0))
            if not other_s or chart_count(other_s) > 0 or _count_slide_items(other_s.get("tables")) > 0:
                continue
            o_it = other_s.get("idx_items")
            o_nt = _count_slide_items(other_s.get("n_t"))
            same_cards = (c_it is not None and o_it is not None and int(c_it) >= 2 and int(c_it) == int(o_it))
            close_nt = abs(c_nt - o_nt) <= 1
            is_adj = abs(j_idx - idx0) <= 2
            if same_cards and close_nt:
                pen_d = min(pen_d, -12.0 if is_adj else -5.0)
            elif is_adj and close_nt and str(cand_s.get("scene") or "") == str(other_s.get("scene") or ""):
                pen_d = min(pen_d, -7.0)
        return pen_d

    for _idx0 in sorted(range(len(req_scenes)), key=_sci_assign_priority):
        _raw_idx = _idx0 + 1
        orig_sc = req_scenes[_idx0]
        out_idx = _raw_idx
        # 1-based index of the caller's requested page this slide stands for (scene_gaps / outline page map).
        req_idx = (req_src[_idx0] + 1) if req_src[_idx0] is not None else _raw_idx
        sc = _canonical_sci_scene(orig_sc)
        if sc == "section_divider":
            div_ord = div_ord_by_i.get(_idx0, 1)
            if canon_divider_slide is not None:
                div_aff = _sci_slide_affinity(canon_divider_slide, "section_divider", deck=anchor) or float(canon_divider_slide.get("cool_score", 65.0))
                placed_by_i[_idx0] = {
                    "out_slide": out_idx,
                    "target_scene": sc,
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, sc)),
                    "source_role": "anchor",
                    "divider_ordinal": div_ord,
                    "deck_name": anchor["name"],
                    "rel": anchor["rel"],
                    "path": anchor.get("path", ""),
                    "color_family": anchor["color_family"],
                    "orig_p": int(canon_divider_slide["p"]),
                    "orig_scene": canon_divider_slide["scene"],
                    "affinity": round(div_aff, 1),
                    "hdr": canon_divider_slide.get("hdr", ""),
                    "n_t": canon_divider_slide.get("n_t", 0),
                    "charts": canon_divider_slide.get("charts", 0),
                    "tables": canon_divider_slide.get("tables", 0),
                    "degraded_minimal_divider": False,
                }
                continue
            if canon_donor_divider is not None:
                da_div, dd_div, ds_div = canon_donor_divider
                donor_decks_used[dd_div["rel"]] = donor_decks_used.get(dd_div["rel"], 0) + 1
                placed_by_i[_idx0] = {
                    "out_slide": out_idx,
                    "target_scene": sc,
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, sc)),
                    "source_role": "donor",
                    "divider_ordinal": div_ord,
                    "deck_name": dd_div["name"],
                    "rel": dd_div["rel"],
                    "path": dd_div.get("path", ""),
                    "color_family": dd_div["color_family"],
                    "orig_p": int(ds_div["p"]),
                    "orig_scene": ds_div["scene"],
                    "affinity": round(da_div, 1),
                    "hdr": ds_div.get("hdr", ""),
                    "n_t": ds_div.get("n_t", 0),
                    "charts": ds_div.get("charts", 0),
                    "tables": ds_div.get("tables", 0),
                    "degraded_minimal_divider": False,
                }
                continue
            scene_gaps.append({"requested_index": req_idx, "scene": sc, "reason": "anchor_has_no_true_divider"})
            continue

        eff_wc, eff_wt, eff_wp, eff_wi = _sci_eff_widgets(_idx0, sc)
        best_a = 0.0
        best_adj_a = -1e9
        best_s = None
        for s in anchor.get("slides", []):
            if s["p"] in used_anchor_p:
                continue
            a = _sci_slide_affinity(s, sc, deck=anchor)
            if a <= 0.0:
                continue
            adj_a = (
                a
                + count_fit_delta(s, eff_wi)
                + photo_fit_delta(s, eff_wp)
                + widget_fit_delta(
                    s,
                    want_chart=eff_wc,
                    want_table=eff_wt,
                    want_photo=eff_wp,
                    want_items=eff_wi,
                )
                + _sci_diversity_delta(s, _idx0)
            )
            if adj_a > best_adj_a:
                best_adj_a = adj_a
                best_a = a
                best_s = s

        want_native_chart = (eff_wc or 0) >= 1 or sc == "market_charts" or (eff_wc is None and sc == "experimental_results")
        want_native_table = (eff_wt or 0) >= 1 or sc == "comparison_table"
        missing_charts = want_native_chart and (best_s is None or chart_count(best_s) == 0)
        missing_tables = want_native_table and (best_s is None or not analyze_slide_tables_meta(best_s.get("tables"), best_s)[1])
        anchor_lacks_struct_widget = missing_charts or missing_tables

        # Anchor-first cohesion: keep anchor slide whenever anchor already satisfies the scene (best_a >= 60.0)
        # and does not lack a required native chart/table widget.
        # Skeleton scenes (`toc`, `section_divider`, `closing`) NEVER borrow foreign donors; they synthesize on the same master!
        need_donor = (
            deck_max_donors > 0
            and sc not in ("cover", "toc", "section_divider", "closing")
            and (
                best_s is None
                or best_a < 60.0
                or anchor_lacks_struct_widget
            )
        )
        eff_max_donors = deck_max_donors
        chosen_donor = None
        if need_donor:
            widget_only_rescue = best_s is not None and best_a >= 60.0 and anchor_lacks_struct_widget

            def _collect_sci_donors(donor_cap: int) -> list[tuple[float, float, dict[str, Any], dict[str, Any]]]:
                out_c: list[tuple[float, float, dict[str, Any], dict[str, Any]]] = []
                for dd_raw in bank.get("decks", []):
                    if dd_raw["id"] == anchor["id"] or dd_raw.get("blocked") or dd_raw.get("broken"):
                        continue
                    if is_unhealthy(dd_raw):
                        continue  # held back by its measured health: never a donor either
                    if _dirty_scientific_deck_penalty(dd_raw, topic=topic) >= 50.0:
                        continue
                    if anchor_stem and _sci_stem(dd_raw["name"]) == anchor_stem:
                        continue
                    if dd_raw.get("color_family") != target_fam:
                        continue
                    if target_fam == "nsfc_navy" and any(k in dd_raw["name"] for k in ("粉", "pink")):
                        continue
                    if dd_raw["rel"] not in donor_decks_used and len(donor_decks_used) >= donor_cap:
                        continue
                    dd = enrich_deck_slides_from_ooxml(dd_raw)
                    reuse_b = 14.0 if dd["rel"] in donor_decks_used else 0.0
                    exact_fam_b = 40.0 if dd.get("color_family") == anchor.get("color_family") else 0.0
                    same_sz_b = 8.0 if tuple(round(x) for x in dd["size_pt"]) == tuple(round(x) for x in anchor["size_pt"]) else 0.0
                    core_d_b = 16.0 if dd.get("rel") in _SCI_CORE_TEMPLATES else 0.0
                    dump_pen = 22.0 if ("学术答辩静" in dd["name"] or dd["name"] in ("学术答辩-69", "学术答辩-08")) else 0.0
                    for ds in dd.get("slides", []):
                        if _is_instruction_or_help_slide(ds):
                            continue
                        if widget_only_rescue:
                            if missing_charts and chart_count(ds) == 0:
                                continue
                            if missing_tables and not analyze_slide_tables_meta(ds.get("tables"), ds)[1]:
                                continue
                        da = _sci_slide_affinity(ds, sc, deck=dd)
                        min_thresh = 60.0 if (best_s is None or best_a < 60.0 or widget_only_rescue) else max(76.0, best_a + 8.0)
                        if da >= 60.0 and da >= min_thresh:
                            if any(ps["rel"] == dd["rel"] and ps["orig_p"] == ds["p"] for ps in placed_by_i.values()):
                                continue
                            d_fit = (
                                count_fit_delta(ds, eff_wi)
                                + photo_fit_delta(ds, eff_wp)
                                + widget_fit_delta(ds, want_chart=eff_wc, want_table=eff_wt, want_photo=eff_wp, want_items=eff_wi)
                            )
                            d_rec_pen = donor_recency_penalty(dd["name"], int(ds["p"]), usage)
                            out_c.append((da + d_fit + reuse_b + exact_fam_b + same_sz_b + core_d_b - dump_pen - d_rec_pen, da, dd, ds))
                return out_c

            cands = _collect_sci_donors(eff_max_donors)
            if cands:
                cands.sort(key=lambda z: -z[0])
                chosen_donor = select_diverse_donor(
                    cands,
                    topic=topic,
                    scene_salt=f"{out_idx}:{sc}",
                    variant=variant,
                    score_window=9.5,
                    max_pool=5,
                )

        if chosen_donor is not None:
            da_raw, dd_win, ds_win = chosen_donor
            donor_decks_used[dd_win["rel"]] = donor_decks_used.get(dd_win["rel"], 0) + 1
            placed_by_i[_idx0] = {
                "out_slide": out_idx,
                "target_scene": sc,
                "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, sc)),
                "source_role": "donor",
                "deck_name": dd_win["name"],
                "rel": dd_win["rel"],
                "path": dd_win["path"],
                "color_family": dd_win["color_family"],
                "orig_p": int(ds_win["p"]),
                "orig_scene": ds_win["scene"],
                "affinity": round(da_raw, 1),
                "hdr": ds_win.get("hdr", ""),
                "n_t": ds_win.get("n_t", 0),
                "charts": ds_win.get("charts", 0),
                "tables": ds_win.get("tables", 0),
            }
        elif best_s is not None:
            used_anchor_p.add(int(best_s["p"]))
            anchor_reuse_counts[int(best_s["p"])] = anchor_reuse_counts.get(int(best_s["p"]), 0) + 1
            placed_by_i[_idx0] = {
                "out_slide": out_idx,
                "target_scene": sc,
                "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, sc)),
                "source_role": "anchor",
                "deck_name": anchor["name"],
                "rel": anchor["rel"],
                "path": anchor["path"],
                "color_family": anchor["color_family"],
                "orig_p": int(best_s["p"]),
                "orig_scene": best_s["scene"],
                "affinity": round(best_a, 1),
                "hdr": best_s.get("hdr", ""),
                "n_t": best_s.get("n_t", 0),
                "charts": best_s.get("charts", 0),
                "tables": best_s.get("tables", 0),
            }
        elif sc in ("toc", "closing"):
            if sc == "toc" and has_navbar_lock and deck_max_donors <= 0 and len(req_scenes) > 2:
                if "omitted_unsupported_toc" not in sequence_repairs:
                    sequence_repairs.append("omitted_unsupported_toc")
                scene_gaps.append({"requested_index": req_idx, "scene": "toc", "reason": "navbar_deck_has_no_toc"})
                continue
            borrowed_skel = _pick_compatible_real_sci_skeleton_donor(sc)
            if borrowed_skel is not None:
                da_sk, dd_sk, ds_sk = borrowed_skel
                donor_decks_used[dd_sk["rel"]] = donor_decks_used.get(dd_sk["rel"], 0) + 1
                placed_by_i[_idx0] = {
                    "out_slide": out_idx,
                    "target_scene": sc,
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, sc)),
                    "source_role": "donor",
                    "deck_name": dd_sk["name"],
                    "rel": dd_sk["rel"],
                    "path": dd_sk.get("path", ""),
                    "color_family": dd_sk["color_family"],
                    "orig_p": int(ds_sk["p"]),
                    "orig_scene": ds_sk["scene"],
                    "affinity": round(da_sk, 1),
                    "hdr": ds_sk.get("hdr", ""),
                    "n_t": ds_sk.get("n_t", 0),
                    "charts": ds_sk.get("charts", 0),
                    "tables": ds_sk.get("tables", 0),
                }
                continue
            synth_base = _pick_sci_synth_base_slide(anchor, used_anchor_p)
            if sc == "toc":
                placed_by_i[_idx0] = {
                    "out_slide": out_idx,
                    "target_scene": "toc",
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH["toc"]),
                    "source_role": "anchor_synth",
                    "synth_scene": "toc",
                    "toc_chapters": toc_chapters_target,
                    "deck_name": anchor["name"],
                    "rel": anchor["rel"],
                    "path": anchor.get("path", ""),
                    "color_family": anchor["color_family"],
                    "orig_p": int(synth_base["p"]),
                    "orig_scene": "toc",
                    "affinity": 88.0,
                    "hdr": "汇报目录 CONTENTS",
                    "n_t": 2 + toc_chapters_target * 2,
                    "charts": 0,
                    "tables": 0,
                }
            else:
                placed_by_i[_idx0] = {
                    "out_slide": out_idx,
                    "target_scene": "closing",
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH["closing"]),
                    "source_role": "anchor_synth",
                    "synth_scene": "closing",
                    "deck_name": anchor["name"],
                    "rel": anchor["rel"],
                    "path": anchor.get("path", ""),
                    "color_family": anchor["color_family"],
                    "orig_p": int(synth_base["p"]),
                    "orig_scene": "closing",
                    "affinity": 88.0,
                    "hdr": "感谢聆听 敬请指正",
                    "n_t": 2,
                    "charts": 0,
                    "tables": 0,
                }
        else:
            is_card_comp_fb_s = False

            def _sci_fb_score(z: dict[str, Any]) -> float:
                return (
                    float(z.get("cool_score", 0.0))
                    + count_fit_delta(z, eff_wi)
                    + photo_fit_delta(z, eff_wp)
                    + widget_fit_delta(z, want_chart=eff_wc, want_table=eff_wt, want_photo=eff_wp, want_items=eff_wi)
                    + _sci_diversity_delta(z, _idx0)
                )

            if sc == "comparison_table":
                # v0.6.1: no real comparison table left on the anchor -> a parallel comparison-card page.
                card_scored_s = [
                    (score_card_comparison_fallback(s, mode="scientific"), s)
                    for s in anchor.get("slides", [])
                    if s["p"] not in used_anchor_p
                ]
                card_scored_s = [(sc_v, s) for sc_v, s in card_scored_s if sc_v > -1e8]
                if card_scored_s:
                    card_scored_s.sort(key=lambda item: -(item[0] + _sci_diversity_delta(item[1], _idx0)))
                    rem = [s for _, s in card_scored_s]
                    is_card_comp_fb_s = True
                else:
                    rem = [
                        s for s in anchor.get("slides", [])
                        if s["p"] not in used_anchor_p
                        and int(s.get("p", 0)) != 1
                        and not _is_instruction_or_help_slide(s)
                        and s.get("scene") not in ("cover", "closing", "section_divider", "toc", "instruction_help")
                        and effective_slide_scene(s) not in ("cover", "closing", "toc", "section_divider")
                        and not any(is_resume_or_portrait_slide_meta(s))
                        and not analyze_slide_tables_meta(s.get("tables"), s)[2]
                    ]
                    rem.sort(key=lambda z: -_sci_fb_score(z))
                    is_card_comp_fb_s = True
            else:
                rem = [
                    s for s in anchor.get("slides", [])
                    if s["p"] not in used_anchor_p
                    and not _is_instruction_or_help_slide(s)
                    and slide_meta_satisfies_scene(s, sc, mode="scientific")
                    and not (sc == "toc" and _is_repeated_chapter_divider_toc(s, anchor))
                    # A content page never consumes the deck's thanks / TOC / divider page (the closing would then
                    # be synthesized); with no content page left, the anchor's own content layout is re-used below.
                    and (sc == "cover" or effective_slide_scene(s) not in ("closing", "toc", "section_divider"))
                ]
                if not rem and sc not in ("cover", "toc", "section_divider"):
                    rem = [
                        s for s in anchor.get("slides", [])
                        if s["p"] not in used_anchor_p
                        and int(s.get("p", 0)) != 1
                        and not _is_instruction_or_help_slide(s)
                        and s.get("scene") not in ("cover", "closing", "section_divider", "toc", "instruction_help")
                        and effective_slide_scene(s) not in ("cover", "closing", "toc", "section_divider")
                        and int(s.get("n_t", 0)) >= 4
                        and not any(is_resume_or_portrait_slide_meta(s))
                    ]
                if not rem and sc not in ("toc", "section_divider"):
                    rem = [
                        s for s in anchor.get("slides", [])
                        if s["p"] not in used_anchor_p
                        and not _is_instruction_or_help_slide(s)
                        and (int(s.get("p", 0)) == 1 if sc == "cover" else int(s.get("p", 0)) != 1)
                        and (sc == "cover" or effective_slide_scene(s) not in ("closing", "toc", "section_divider"))
                    ]
                # Chart scenes take a page with a real chart container when one is left; otherwise the re-use
                # step below brings back an already used chart layout instead of a bare page.
                if want_native_chart and any(chart_count(z) for z in anchor.get("slides", [])):
                    rem = [z for z in rem if chart_count(z)]
                rem.sort(key=lambda z: (
                    0 if _sci_slide_affinity(z, sc, deck=anchor) > 0 else 1,
                    -_sci_fb_score(z),
                ))
            if not rem:
                # Anchor pages exhausted: reuse one of the anchor's own layouts rather than dropping the slide.
                rem = reuse_anchor_layout_candidates(
                    anchor.get("slides", []),
                    sc,
                    mode="scientific",
                    reuse_counts=anchor_reuse_counts,
                    is_help=_is_instruction_or_help_slide,
                )
            if not rem and sc not in ("cover", "toc", "section_divider"):
                # v0.6.1 last resort: any content page of the anchor (least re-used first).
                rem = [
                    s for s in anchor.get("slides", [])
                    if int(s.get("p", 0)) != 1
                    and not _is_instruction_or_help_slide(s)
                    and s.get("scene") not in ("cover", "closing", "toc", "section_divider", "instruction_help")
                    and not any(is_resume_or_portrait_slide_meta(s))
                ]
                rem.sort(key=lambda z: (anchor_reuse_counts.get(int(z["p"]), 0), -_sci_fb_score(z)))
            if rem:
                fb = rem[0]
                anchor_reuse_counts[int(fb["p"])] = anchor_reuse_counts.get(int(fb["p"]), 0) + 1
                if int(fb["p"]) != 1 or sc == "cover":
                    used_anchor_p.add(int(fb["p"]))
                placed_by_i[_idx0] = {
                    "out_slide": out_idx,
                    "target_scene": sc,
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, sc)),
                    "source_role": "anchor_adapt",
                    "deck_name": anchor["name"],
                    "rel": anchor["rel"],
                    "path": anchor.get("path", ""),
                    "color_family": anchor["color_family"],
                    "orig_p": int(fb["p"]),
                    "orig_scene": fb["scene"],
                    "affinity": round(float(fb.get("cool_score", 55.0)), 1),
                    "hdr": fb.get("hdr", ""),
                    "n_t": fb.get("n_t", 0),
                    "charts": fb.get("charts", 0),
                    "tables": fb.get("tables", 0),
                    "card_comparison_fallback": bool(is_card_comp_fb_s and _count_slide_items(fb.get("tables")) == 0),
                }
            else:
                scene_gaps.append({"requested_index": req_idx, "scene": sc, "reason": "anchor_has_no_fitting_page"})

    # Slides skipped for lack of a real TOC/divider page close their gap: keep out_slide & scene_gaps ordered.
    scene_gaps.sort(key=lambda g: int(g.get("requested_index") or 0))
    plan_slides = [placed_by_i[i] for i in range(len(req_scenes)) if i in placed_by_i]
    for pos, ps in enumerate(plan_slides, start=1):
        ps["out_slide"] = pos

    if record_usage:
        donor_used_pairs = [
            (str(ps["deck_name"]), int(ps["orig_p"]))
            for ps in plan_slides
            if ps.get("source_role") == "donor"
        ]
        record_plan_usage(anchor["name"], donor_used_pairs, cache_dir=cache_dir)

    anc_clean_sc, anc_restraint_sc, _ = compute_scientific_restraint_and_cleanliness(
        anchor, topic=topic, anchor_query=anchor_query
    )
    synth_slide_nums = [int(ps["out_slide"]) for ps in plan_slides if ps.get("source_role") == "anchor_synth"]
    return {
        "mode": "scientific",
        "topic": topic,
        "resolved_style": target_fam,
        "style_zh": target_fam,
        "font_profile": SCIENTIFIC_FONT_PROFILES.get(target_fam, SCIENTIFIC_FONT_PROFILES["nsfc_navy"]),
        "cleanliness_score": anc_clean_sc,
        "restraint_score": anc_restraint_sc,
        "sequence_repairs": sequence_repairs,
        "anchor_deck": {
            "name": anchor["name"],
            "rel": anchor["rel"],
            "path": anchor.get("path", ""),
            "color_family": anchor["color_family"],
            "size_pt": anchor["size_pt"],
            "n_slides": anchor.get("n_slides", len(anchor.get("slides", []))),
            "total_charts": anchor.get("total_charts", 0),
            "total_tables": anchor.get("total_tables", 0),
            "deck_cool_score": anchor["deck_cool_score"],
            "cover_editable": anchor.get("cover_editable", True),
            "cleanliness_score": anc_clean_sc,
            "restraint_score": anc_restraint_sc,
            "sequence_repairs": sequence_repairs,
            "synthesized_slides": synth_slide_nums,
            "single_master_locked": deck_max_donors == 0 and not any(ps.get("source_role") == "donor" for ps in plan_slides),
            "navbar_locked": has_navbar_lock,
            "has_true_section_divider": any(_is_real_divider_page(s, mode="scientific") for s in anchor_usable_slides),
            **health_fields(anchor),
        },
        "assembly_policy": {
            **assembly_policy_summary(plan_slides, max_donors=deck_max_donors, requested=len(raw_input_scenes)),
            # requested_index = 1-based position in the caller's original scene list.
            "scene_gaps": sorted(scene_gaps, key=lambda g: int(g.get("requested_index", 0) or 0)),
        },
        "slides": plan_slides,
        **({"anchor_query_unmatched": anchor_query} if anchor_unmatched else {}),
    }


def recommend_scientific_catalog(
    topic: str,
    *,
    palette: str = "auto",
    top_k: int = 10,
    bank: dict[str, Any] | None = None,
    cache_dir: Path | None = None,
    include_unhealthy: bool = False,
) -> dict[str, Any]:
    """Return stratified, cross-palette, non-repeating academic anchor decks across all 6 palettes.

    v0.6.1 cleanliness gate + aesthetic score. Each candidate carries its template health (``health`` 0-100 or
    None, ``health_source`` measured / unmeasured, ``health_reasons``). Blocked templates are left out; so are
    templates measured below ``HEALTH_FLOOR`` unless `include_unhealthy` is set.
    """
    bank = bank or build_or_load_scientific_bank(cache_dir)
    apply_chapter_geometry(bank, cache_dir)
    usage = load_recent_usage(cache_dir)
    is_auto = not palette or palette == "auto"
    primary_fam = infer_scientific_palette(topic, style_hint=palette)

    def _sci_catalog_eligible(d: dict[str, Any]) -> bool:
        if d.get("blocked") or d.get("broken") or (not include_unhealthy and is_unhealthy(d)):
            return False
        return is_auto or str(d.get("color_family") or "nsfc_navy") == primary_fam

    # Clean pool measured only over decks that can be listed at all (a blocked / unhealthy clean deck does not
    # hide the listable ones).
    has_clean_sci_pool = any(
        compute_scientific_restraint_and_cleanliness(d, topic=topic)[0] >= 52.0
        and _dirty_scientific_deck_penalty(d, topic=topic) < 50.0
        for d in bank.get("decks", [])
        if _sci_catalog_eligible(d)
    )

    buckets: dict[str, list[tuple[float, bool, dict[str, Any], float, float]]] = {}
    for d in bank.get("decks", []):
        if not _sci_catalog_eligible(d):
            continue
        fam = str(d.get("color_family") or "nsfc_navy")
        if any(k in d.get("name", "") for k in ("粉", "pink")):
            continue
        clean_sc, restraint_sc, dirty_cat_pen = compute_scientific_restraint_and_cleanliness(d, topic=topic)
        if has_clean_sci_pool and (clean_sc < 52.0 or _dirty_scientific_deck_penalty(d, topic=topic) >= 50.0):
            continue
        rec_pen = anchor_recency_penalty(d.get("name", ""), usage)
        total_pics_d = sum(int(s.get("pics", 0)) for s in d.get("slides", []))
        avg_pics = total_pics_d / max(1, len(d.get("slides", [])))
        heavy_pic_pen = max(0.0, (avg_pics - 3.2) * 5.5)
        fam_b = 4.5 if fam == primary_fam else 0.0
        std_b = 8.0 if abs(d["size_pt"][0] - 960.0) <= 4.0 else 0.0
        # Topic-seeded variety, capped at 4 points so it cannot outweigh real (aesthetic) differences.
        jitter = (topic_hash_int(topic, str(d.get("name", ""))) % 40) / 10.0
        aesth_b = (clean_sc - 70.0) * 0.60 + (restraint_sc - 65.0) * 0.30
        sc = round(
            min(float(d.get("deck_cool_score", 0.0)), 115.0) * 0.35 + fam_b + std_b + aesth_b + jitter - dirty_cat_pen - heavy_pic_pen - rec_pen,
            1,
        )
        buckets.setdefault(fam, []).append((sc, rec_pen > 0, d, clean_sc, restraint_sc))

    for b_list in buckets.values():
        b_list.sort(key=lambda x: -x[0])

    bucket_keys = sorted(buckets.keys(), key=lambda k: (0 if k == primary_fam else 1, topic_hash_int(topic, f"scibkt:{k}")))
    if is_auto and len(bucket_keys) > 1:
        rot = topic_hash_int(topic, "sci_rot") % min(3, len(bucket_keys))
        bucket_keys = bucket_keys[rot:] + bucket_keys[:rot]

    seen_stems: set[str] = set()
    picked: list[dict[str, Any]] = []
    round_idx = 0
    while len(picked) < top_k:
        added = False
        for bk in bucket_keys:
            b_list = buckets[bk]
            while round_idx < len(b_list):
                sc, was_recent, d, clean_sc, restraint_sc = b_list[round_idx]
                st = normalize_deck_stem(d.get("name", ""))
                if st in seen_stems:
                    b_list.pop(round_idx)
                    continue
                seen_stems.add(st)
                sc_set = sorted({s.get("scene", "") for s in (d.get("slides") or []) if s.get("scene")})
                picked.append({
                    "variant": len(picked),
                    "anchor_query": d["name"],
                    "color_family": d["color_family"],
                    "score": sc,
                    "cleanliness_score": clean_sc,
                    "restraint_score": restraint_sc,
                    "recently_used": was_recent,
                    "slides_total": len(d.get("slides") or []),
                    "charts": d.get("total_charts", 0),
                    "tables": d.get("total_tables", 0),
                    "scenes_available": sc_set,
                    **health_fields(d),
                })
                added = True
                break
            if len(picked) >= top_k:
                break
        if not added:
            break
        round_idx += 1

    return {
        "mode": "scientific",
        "topic": topic,
        "recommended_style": primary_fam,
        "available_scenes": list(SCENE_LABELS_ZH.keys()),
        "candidates": picked,
    }


def materialize_scientific_plan(
    plan: dict[str, Any],
    *,
    cache_dir: Path | None = None,
) -> dict[str, Any]:
    """Download needed Anchor & Donor scientific PPTX templates on demand and build an OOXML assembly recipe."""
    root = _resolve_hf_root(cache_dir)
    vault = HFScientificVault(cache_dir=root)

    def _ensure_local_sci_pptx(entry: dict[str, Any]) -> str:
        rel = entry["rel"]
        cand = Path(entry["path"]) if entry.get("path") else (root / Path(rel))
        if cand.is_file() and cand.stat().st_size > 0:
            return str(cand)
        return str(vault.fetch_file(rel, timeout=120))

    anchor_p = _ensure_local_sci_pptx(plan["anchor_deck"])
    seq: list[dict[str, Any]] = []
    for item in plan["slides"]:
        seq_entry: dict[str, Any] = {
            "src": _ensure_local_sci_pptx(item),
            "slide": int(item["orig_p"]),
            "orig_p": int(item["orig_p"]),
            "source_role": item["source_role"],
            "target_scene": item["target_scene"],
            "color_family": item.get("color_family"),
            "note": f"S{item['out_slide']:02d} {item['target_scene']} ({item['deck_name']} P{item['orig_p']})",
        }
        if item.get("toc_chapters") is not None:
            seq_entry["toc_chapters"] = int(item["toc_chapters"])
        if item.get("divider_ordinal") is not None:
            seq_entry["divider_ordinal"] = int(item["divider_ordinal"])
        if plan.get("font_profile"):
            seq_entry["font_profile"] = dict(plan["font_profile"])
        seq.append(seq_entry)
    return {
        "mode": "scientific",
        "topic": plan["topic"],
        "resolved_style": plan["resolved_style"],
        "font_profile": plan["font_profile"],
        "anchor_pptx": anchor_p,
        "anchor_color_family": plan["anchor_deck"].get("color_family"),
        "bg_mode": "donor",
        "strip_timing_audio": True,
        "sequence": seq,
    }

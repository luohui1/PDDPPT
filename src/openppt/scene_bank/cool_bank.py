"""170-deck (3,137-slide / 634-capsule) 3D flagship planner & ModelScope materializer."""
from __future__ import annotations

import json
from pathlib import Path
import re
from typing import Any, Sequence

from ..palettes import hex_to_oklch
from ..vault.connectors import MSCoolVault
from ..vault.credentials import get_cache_root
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
from .donor_style import structure_donor_verdict
from .flagship_catalog import catalog_fields, catalog_topic_delta, is_catalog_rejected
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

# Decks with visual defects the health measure cannot see (review of d8deccf): ranked down unless asked for by name.
# Shared by the planner and the catalog. Since v0.6.1 the same tokens also sit in `_KNOWN_DIRTY_FLAGSHIP_PENALTIES`
# (cleanliness gate), which is what the planner and the catalog apply; this list stays for callers that import it.
_POISON_DECK_TOKENS = ("04-低碳时代", "D007")
_POISON_QUERY_TOKENS = ("04-低碳时代", "低碳", "d007")
_POISON_PEN = 30.0


def align_scene_hints(
    raw_scenes: Sequence[str],
    normalized: Sequence[str],
) -> list[int | None]:
    """Map each page of a normalized scene sequence back to its 0-based index in the caller's request.

    ``normalize_scene_sequence`` may move cover / TOC / closing or turn surplus structure pages into content pages
    (same length). Per-page hints (``scene_counts`` / ``scene_photos``) and ``scene_gaps[].requested_index`` must
    follow the page they were given for: a page kept in place maps to itself, a moved page to the first unused
    request of the same scene, and a page whose scene was replaced to None (no hint)."""
    raw = [str(s or "").strip() for s in raw_scenes]
    norm = [str(s or "").strip() for s in normalized]
    out: list[int | None] = [None] * len(norm)
    taken: set[int] = set()
    for j, sc in enumerate(norm):
        if j < len(raw) and raw[j] == sc:
            out[j] = j
            taken.add(j)
    for j, sc in enumerate(norm):
        if out[j] is not None:
            continue
        for i, rs in enumerate(raw):
            if i not in taken and rs == sc:
                out[j] = i
                taken.add(i)
                break
    return out


def _hint_at(hints: Sequence[int | None] | None, src_idx: int | None) -> int | None:
    if src_idx is None or not hints or src_idx >= len(hints):
        return None
    return list(hints)[src_idx]


def _is_real_divider_page(slide: dict[str, Any], *, mode: str = "flagship_3d") -> bool:
    """A true chapter divider: v0.6.1 metadata validator, with the screened catalog and the measured template
    geometry as a second opinion (a page measured as a header-bar content page, or one that continues a chapter
    opened earlier in the deck, is never the divider; a page the catalog lists as the deck's divider is one)."""
    if slide.get("div_geo_ok") is False or slide.get("divider_continuation"):
        return False
    cat_role = slide.get("cat_role")
    if isinstance(cat_role, str):
        return cat_role == "section_divider"
    return is_true_section_divider_meta(slide, mode=mode)

DEFAULT_FLAGSHIP_SCENES = [
    "cover",
    "toc",
    "market_charts",
    "pain_points",
    "tech_architecture",
    "process_workflow",
    "comparison_table",
    "china_or_world_map",
    "business_model",
    "finance_equity",
    "timeline_roadmap",
    "closing",
]

SCENE_ALIASES: dict[str, str] = {
    "core_advantages": "tech_architecture",
    "advantages": "tech_architecture",
    "product_intro": "tech_architecture",
    "financial_plan": "finance_equity",
    "map_deployment": "china_or_world_map",
    "roadmap": "timeline_roadmap",
    "architecture": "tech_architecture",
    "results": "experimental_results",
}

COMPATIBLE_FAMILIES: dict[str, list[str]] = {
    "neon_blue": ["neon_blue", "cyan_biotech", "deep_space"],
    "cyan_biotech": ["cyan_biotech", "neon_blue"],
    "violet_cyber": ["violet_cyber", "neon_blue", "purple_cyber", "deep_space"],
    "purple_cyber": ["purple_cyber", "violet_cyber", "neon_blue", "deep_space"],
    "deep_space": ["deep_space", "neon_blue", "violet_cyber", "purple_cyber"],
    "emerald_cyber": ["emerald_cyber"],
    "black_gold": ["black_gold", "crimson_gold"],
    "crimson_red": ["crimson_red", "crimson_gold"],
    "crimson_gold": ["crimson_gold", "black_gold", "crimson_red"],
    "warm_heritage": ["warm_heritage", "black_gold"],
    "cobalt_light": ["cobalt_light", "warm_light"],
    "emerald_fresh": ["emerald_fresh"],
    "warm_light": ["warm_light", "cobalt_light"],
}

DARK_3D_FAMILIES: frozenset[str] = frozenset({
    "black_gold",
    "neon_blue",
    "emerald_cyber",
    "cyan_biotech",
    "violet_cyber",
    "crimson_red",
    "crimson_gold",
    "deep_space",
    "purple_cyber",
    "obsidian_gold",
    "quantum_cyan",
    "void_purple",
})

LIGHT_3D_FAMILIES: frozenset[str] = frozenset({
    "cobalt_light",
    "emerald_fresh",
    "warm_light",
    "slate_light",
    "ivory_light",
})

_INSTRUCTION_OR_HELP_SLIDE_RE = re.compile(
    r"(导航帮助|使用说明|模[板版]说明|操作指南|图标素材|图标库|字体说明|版权声明"
    r"|导航版式|复制导航到|导航栏.*(?:教程|修改)|批量替换/删除操作步骤"
    r"|按需(?:使用|添加)\s*[：:]|赠送\s*[：:]?\s*(?:精美)?小?图标|赠送\s*[：:]|备用图标|PPT模[板版]多种样式"
    r"|最常见的编辑问题|(?:WPS|PPT).{0,6}(?:配色|颜色|字体).{0,4}(?:修改)?教程|配色修改教程"
    r"|如何修改.{0,12}(?:元素|颜色|配色|字体|图片)|Q[1-9]\s*[·、：:]\s*(?:如何|怎么|怎样|为什么))",
    re.IGNORECASE,
)

_CLOSING_THANK_RE = re.compile(
    r"^(?:感谢|致谢|谢谢|敬请|欢迎批评|汇报完毕|THANK\s*YOU|THANKS|Q\s*&\s*A)",
    re.IGNORECASE,
)

_PERSISTENT_NAVBAR_DECK_RE = re.compile(
    r"(?:^|[/\\_\-\s])(?:B-201|OD3)(?:[-_\s]|[\u4e00-\u9fff]|$)"
    r"|左侧导航|上导航|顶部导航|导航栏|【深蓝|编号01[、.\s]*国家自然科学",
    re.IGNORECASE,
)

# Templates with a defect still visible in the cleaned vault (v13 renders, re-judged deck by deck in
# scripts/anchor_pool_review.json "dirty"): a real leader or news-anchor photo, template product text on the cover,
# or pages left blurred / mosaicked by de-identification. Contest badges, school crests, stock-model portraits and
# "请输入" placeholders are not defects (brand badges are hidden by default). The other v0.6.1 entries rendered clean.
_KNOWN_DIRTY_FLAGSHIP_PENALTIES: tuple[tuple[str, float], ...] = (
    ("15-冠维科技", 68.0),  # "商业模式 PPT" product badge on cover and closing
    ("17-蓝星慧聚", 72.0),  # mosaicked photos on most pages
    ("36-矿井", 68.0),  # CCTV news-anchor screenshot
    ("16-智慧医疗", 56.0),  # cover reads "高端蓝色医疗风宣传模板"
    ("21-石破天金", 56.0),  # leader photo, mosaicked pages
    ("39-桥平科技", 72.0),  # v14: leader photo gone, real company logo wall + brand mark on every page remain
    ("04-低碳时代", 55.0),  # v14: real government meeting photo (P02), real-name certificates (P19)
    ("D007", 55.0),
    ("11-安心居", 60.0),  # blurred national-leader photo, soldier photo (found in the v0.6.2 sweep)
    ("01-蒲公英教育", 44.0),  # grey silhouette on the cover, blurred photo pages
    ("13-麦谷丰登", 42.0),  # large blurred portrait
)

# Audited OKLCH multi-hue garishness / chroma restraint penalties from vault aesthetic forensics
_AUDITED_FLAGSHIP_TACKY_PENALTIES: tuple[tuple[str, float], ...] = (
    ("36-矿井", 76.5),
    ("09-抗癌奇迹", 71.0),
    ("12-芯片科技", 69.0),
    ("05-驾培智链", 68.5),
    ("25-蓝色模板", 66.5),
    ("01-AI引领", 64.0),
    ("16-智慧医疗", 63.5),
    ("40-铁轨雄兵", 62.0),
    ("21-石破天金", 61.5),
    ("17-蓝星慧聚", 56.0),
    ("38-绿之源", 54.0),
    ("10-高空外墙清洁无人机", 50.0),
    ("34-汇星", 50.0),
    ("15-冠维科技", 48.0),
    ("28-一触即发", 48.0),
)

_OFFICE_DEFAULT_RAINBOW_HEXES: frozenset[str] = frozenset({
    "4472C4",
    "ED7D31",
    "70AD47",
    "FFC000",
    "5B9BD5",
    "0070C0",
    "FF0000",
    "FFFF00",
})

_BRAND_OR_CONTEST_RESIDUE_RE = re.compile(
    r"(互联网\+|挑战杯|创新创业大赛|依托单位|申报单位|完成单位|XX大学|XX学院|参赛团队|某科技|有限公司)",
    re.IGNORECASE,
)


def _compute_live_oklch_tacky_penalty(deck: dict[str, Any]) -> float:
    """Compute OKLCH chroma-restraint penalty from live palette/theme hex metadata when present."""
    explicit_pen = float(deck.get("tacky_penalty", 0.0) or 0.0)
    raw_colors: list[str] = []
    for key in ("accents", "theme_accents", "palette_hexes", "colors"):
        vals = deck.get(key)
        if isinstance(vals, (list, tuple)):
            for item in vals:
                s_val = str(item or "").strip().lstrip("#").upper()
                if re.fullmatch(r"[0-9A-F]{6}", s_val):
                    raw_colors.append(s_val)

    high_c_hues: list[float] = []
    peak_c = 0.0
    office_hits = 0
    seen_hex: set[str] = set()
    for hx in raw_colors:
        if hx in seen_hex:
            continue
        seen_hex.add(hx)
        if hx in _OFFICE_DEFAULT_RAINBOW_HEXES:
            office_hits += 1
        try:
            _l_v, c_v, h_v = hex_to_oklch(f"#{hx}")
        except Exception:
            continue
        peak_c = max(peak_c, float(c_v))
        if float(c_v) > 0.17:
            if all(min(abs(h_v - prev_h), 360.0 - abs(h_v - prev_h)) >= 36.0 for prev_h in high_c_hues):
                high_c_hues.append(float(h_v))

    explicit_fam_cnt = int(deck.get("high_chroma_hue_families", 0) or 0)
    hue_family_cnt = max(len(high_c_hues), explicit_fam_cnt)

    calc_pen = 0.0
    if hue_family_cnt >= 3:
        calc_pen += 34.0 + (hue_family_cnt - 3) * 9.0
    elif hue_family_cnt == 2 and peak_c > 0.21:
        calc_pen += 16.0
    if peak_c > 0.19:
        calc_pen += min(22.0, (peak_c - 0.19) * 180.0)
    elif peak_c > 0.168:
        calc_pen += min(8.0, (peak_c - 0.168) * 120.0)
    if office_hits >= 3:
        calc_pen += 16.0
    return max(explicit_pen, round(calc_pen, 1))


def has_persistent_navbar_deck(deck: dict[str, Any]) -> bool:
    """Detect templates carrying persistent left/top navigation bars that must NEVER cross-splice external slides."""
    ident = f"{deck.get('name', '')} {deck.get('rel', '')}"
    if _PERSISTENT_NAVBAR_DECK_RE.search(ident):
        return True
    slides = [s for s in (deck.get("slides") or []) if int(s.get("p", 0) or 0) > 1]
    if len(slides) >= 6:
        team_cnt = sum(1 for s in slides if s.get("scene") == "team_org")
        if (team_cnt / float(len(slides))) >= 0.55:
            return True
        # Check repeated 2-token navbar tail across >=50% of content slides
        tail_counts: dict[str, int] = {}
        for s in slides:
            toks = [t for t in str(s.get("hdr") or "").split() if len(t) >= 2]
            if len(toks) >= 3:
                tail = " ".join(toks[-2:])
                tail_counts[tail] = tail_counts.get(tail, 0) + 1
        if tail_counts and max(tail_counts.values()) >= max(5, int(len(slides) * 0.55)):
            return True
    return False


def _dirty_flagship_deck_penalty(deck: dict[str, Any], anchor_query: str | None = None) -> float:
    ident = f"{deck.get('name', '')} {deck.get('rel', '')}"
    aq_low = (anchor_query or "").strip().lower()
    pen = 0.0
    for token, p_val in _KNOWN_DIRTY_FLAGSHIP_PENALTIES:
        if token in ident:
            tok_stem = re.sub(r"^\d+[-_.\s]*", "", token).lower()
            if aq_low and (token.lower() in aq_low or (tok_stem and tok_stem in aq_low)):
                continue
            pen = max(pen, p_val)
    return pen


def compute_flagship_restraint_and_cleanliness(
    deck: dict[str, Any],
    *,
    anchor_query: str | None = None,
) -> tuple[float, float, float]:
    """Return deterministic `(cleanliness_score, restraint_score, effective_dirty_penalty)` in `[0..100]`."""
    ident = f"{deck.get('name', '')} {deck.get('rel', '')}"
    audited_tacky = 0.0
    for tok, t_val in _AUDITED_FLAGSHIP_TACKY_PENALTIES:
        if tok in ident:
            audited_tacky = max(audited_tacky, t_val)
    tacky_pen = max(audited_tacky, _compute_live_oklch_tacky_penalty(deck))
    restraint_score = round(max(0.0, min(100.0, 92.0 - tacky_pen)), 1)

    intrinsic_dirty = _dirty_flagship_deck_penalty(deck, anchor_query=None)
    eff_dirty = _dirty_flagship_deck_penalty(deck, anchor_query=anchor_query)

    slides = list(deck.get("slides") or [])
    usable_slides = [s for s in slides if not _is_instruction_or_help_slide(s)]
    usable_n = len(usable_slides)

    meta_pen = 0.0
    if "cover_editable" in deck and not bool(deck.get("cover_editable")):
        meta_pen += 22.0
    p1_s = next((s for s in usable_slides if int(s.get("p", 0) or 0) == 1), None)
    if usable_n >= 8 and (p1_s is None or not str(p1_s.get("hdr") or "").strip()):
        meta_pen += 18.0

    eff_pol = _effective_deck_polarity(deck)
    if eff_pol == "mixed_light":
        meta_pen += 22.0
    elif _is_dark_3d_family(deck.get("color_family")) and float(deck.get("light_text_ratio", 1.0)) < 0.86:
        meta_pen += 12.0

    interior = [s for s in usable_slides if int(s.get("p", 0) or 0) > 1]
    if interior:
        pic_counts = [_count_slide_items(s.get("pics") if "pics" in s else s.get("pic")) for s in interior]
        avg_pic = sum(pic_counts) / float(len(interior))
        heavy_photo_walls = sum(1 for pc in pic_counts if pc >= 10)
        if avg_pic >= 6.5 or max(pic_counts, default=0) >= 18 or heavy_photo_walls >= 3:
            meta_pen += min(20.0, max(0.0, (avg_pic - 5.0) * 3.5) + heavy_photo_walls * 3.0)
        wm_cnt = sum(1 for s in interior if bool(s.get("wm")))
        if wm_cnt > 0:
            meta_pen += min(14.0, wm_cnt * 3.5)
        svg_heavy = sum(1 for s in interior if int(s.get("svg_blip", 0) or 0) >= 4)
        if svg_heavy >= 2:
            meta_pen += min(10.0, svg_heavy * 2.5)
        if usable_n >= 8:
            team_ratio = sum(1 for s in usable_slides if s.get("scene") == "team_org") / float(usable_n)
            if team_ratio >= 0.42:
                meta_pen += 20.0

    brand_hits = sum(1 for s in usable_slides if _BRAND_OR_CONTEST_RESIDUE_RE.search(str(s.get("hdr") or "")))
    explicit_brand = float(deck.get("brand_density", 0.0) or 0.0)
    if brand_hits > 0 or explicit_brand > 0.0:
        meta_pen += min(22.0, brand_hits * 5.0 + explicit_brand * 25.0)

    struct_boost = 0.0
    if any(is_true_toc_meta(s, mode="flagship_3d") for s in interior):
        struct_boost += 6.0
    if any(is_true_closing_meta(s, mode="flagship_3d") for s in interior):
        struct_boost += 6.0
    if any(_is_real_divider_page(s, mode="flagship_3d") for s in interior):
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


def score_card_comparison_fallback(slide: dict[str, Any], *, mode: str = "flagship_3d") -> float:
    """Rank clean 2-column / parallel comparison card slides when single-master anchor has no `2..10`-col `<a:tbl>`."""
    pno = int(slide.get("p", 0) or 0)
    if pno <= 1 or _is_instruction_or_help_slide(slide):
        return -1e9
    orig_sc = str(slide.get("scene") or "")
    if orig_sc in ("cover", "closing", "toc", "section_divider", "template_promo", "instruction_help"):
        return -1e9
    if bool(slide.get("has_dead_color_block")):
        return -1e9
    is_res, has_pg = is_resume_or_portrait_slide_meta(slide)
    if is_res or has_pg or (mode == "flagship_3d" and _is_portrait_or_cert_wall(slide)):
        return -1e9
    _tb_n, _valid_tb, invalid_tb = analyze_slide_tables_meta(slide.get("tables"), slide)
    if invalid_tb:
        return -1e9

    n_t = _count_slide_items(slide.get("n_t"))
    if n_t < 6:
        return -1e9
    n_ch = _count_slide_items(slide.get("charts"))
    n_pic = _count_slide_items(slide.get("pics") if "pics" in slide else slide.get("pic"))
    hdr = str(slide.get("hdr") or "")
    score = float(slide.get("cool_score", 60.0))
    # Strongly prefer chart-free parallel comparison card layouts over multi-chart KPI or timeline layouts
    score += 24.0 if n_ch == 0 else (-22.0 * n_ch)
    if any(k in hdr for k in ("对比", "比较", "VS", "vs", "优势", "差异", "对照", "竞品", "痛点", "方案")):
        score += 22.0
    if orig_sc in ("comparison_table", "pain_points", "core_advantages", "tech_architecture", "general_layout"):
        score += 14.0
    elif orig_sc in ("timeline_roadmap", "roadmap_timeline", "patents_awards", "team_org"):
        score -= 22.0
    if any(k in hdr for k in ("历程", "路线", "规划", "时间", "进度", "不足之处")):
        score -= 16.0
    if 6 <= n_t <= 16:
        score += 12.0 + (4.0 if (n_t % 2 == 0) else 0.0)
    elif n_t > 24:
        score -= 12.0
    if n_pic <= 2:
        score += 8.0
    elif n_pic >= 6:
        score -= 18.0
    return score

SCENE_LABELS_ZH: dict[str, str] = {
    "cover": "封面主视觉",
    "toc": "目录导航",
    "section_divider": "章节过渡",
    "market_charts": "市场图表分析",
    "market_overview": "行业背景概览",
    "pain_points": "行业痛点",
    "tech_architecture": "核心技术与架构",
    "process_workflow": "工艺与闭环流程",
    "experimental_results": "实验验证与数据",
    "comparison_table": "竞品对比矩阵",
    "china_or_world_map": "全国/区域地图",
    "business_model": "商业模式与合作",
    "finance_equity": "财务预测与融资",
    "timeline_roadmap": "历程与未来规划",
    "case_impact": "案例与社会价值",
    "patents_awards": "专利与研究基础",
    "team_org": "团队与导师",
    "closing": "封底致谢/愿景",
    "general_layout": "通用高精内页",
    "core_advantages": "核心优势与技术架构",
    "financial_plan": "财务预测与融资",
    "map_deployment": "全国/区域部署",
}

STYLE_LABELS_ZH: dict[str, str] = {
    "neon_blue": "深蓝霓虹3D赛博",
    "cyan_biotech": "深青蓝3D生物科技",
    "violet_cyber": "蓝紫星际3D科幻",
    "emerald_cyber": "翠绿霓虹3D科技",
    "black_gold": "黑金熔岩3D重工",
    "crimson_red": "朱红国赛/红旅",
    "warm_heritage": "古韵暗金/宣纸非遗",
    "cobalt_light": "浅色钴蓝科技",
    "emerald_fresh": "浅色清新绿生态",
}

STYLE_FONT_PROFILES: dict[str, dict[str, Any]] = {
    "neon_blue": {
        "display_ea": "优设标题黑",
        "display_latin": "优设标题黑",
        "heading_ea": "HarmonyOS Sans SC Medium",
        "heading_latin": "HarmonyOS Sans SC Medium",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "HarmonyOS Sans SC",
        "hero_brush_ea": "演示镇魂行楷",
        "display_min_pt": 28.0,
    },
    "cyan_biotech": {
        "display_ea": "优设标题黑",
        "display_latin": "优设标题黑",
        "heading_ea": "HarmonyOS Sans SC Medium",
        "heading_latin": "HarmonyOS Sans SC Medium",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "HarmonyOS Sans SC",
        "hero_brush_ea": "演示镇魂行楷",
        "display_min_pt": 28.0,
    },
    "violet_cyber": {
        "display_ea": "优设标题黑",
        "display_latin": "优设标题黑",
        "heading_ea": "HarmonyOS Sans SC Medium",
        "heading_latin": "Bahnschrift",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "Bahnschrift",
        "hero_brush_ea": "创客贴金刚体",
        "display_min_pt": 28.0,
    },
    "emerald_cyber": {
        "display_ea": "优设标题黑",
        "display_latin": "优设标题黑",
        "heading_ea": "HarmonyOS Sans SC Medium",
        "heading_latin": "HarmonyOS Sans SC Medium",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "HarmonyOS Sans SC",
        "hero_brush_ea": "演示夏行楷",
        "display_min_pt": 28.0,
    },
    "black_gold": {
        "display_ea": "Noto Serif SC",
        "display_latin": "Noto Serif SC",
        "heading_ea": "Noto Serif SC",
        "heading_latin": "OPPOSans B",
        "body_bold_ea": "OPPOSans B",
        "body_ea": "OPPOSans R",
        "body_latin": "OPPOSans R",
        "hero_brush_ea": "演示镇魂行楷",
        "display_min_pt": 24.0,
    },
    "crimson_red": {
        "display_ea": "Source Han Serif SC Heavy",
        "display_latin": "Noto Serif SC",
        "heading_ea": "Noto Serif SC",
        "heading_latin": "HarmonyOS Sans SC Medium",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "HarmonyOS Sans SC",
        "hero_brush_ea": "演示镇魂行楷",
        "display_min_pt": 26.0,
    },
    "warm_heritage": {
        "display_ea": "Noto Serif SC",
        "display_latin": "Georgia",
        "heading_ea": "Noto Serif SC",
        "heading_latin": "Georgia",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "Georgia",
        "hero_brush_ea": "演示镇魂行楷",
        "display_min_pt": 24.0,
    },
    "cobalt_light": {
        "display_ea": "OPPOSans H",
        "display_latin": "OPPOSans H",
        "heading_ea": "OPPOSans B",
        "heading_latin": "OPPOSans B",
        "body_bold_ea": "OPPOSans M",
        "body_ea": "OPPOSans R",
        "body_latin": "OPPOSans R",
        "hero_brush_ea": "演示夏行楷",
        "display_min_pt": 28.0,
    },
    "emerald_fresh": {
        "display_ea": "OPPOSans H",
        "display_latin": "OPPOSans H",
        "heading_ea": "OPPOSans B",
        "heading_latin": "OPPOSans B",
        "body_bold_ea": "OPPOSans M",
        "body_ea": "OPPOSans R",
        "body_latin": "OPPOSans R",
        "hero_brush_ea": "演示夏行楷",
        "display_min_pt": 28.0,
    },
}

_MAP_PALETTE_TO_STYLE = {
    "neon_blue": "neon_blue",
    "quantum_cyan": "cyan_biotech",
    "emerald_cyber": "emerald_cyber",
    "obsidian_gold": "black_gold",
    "void_purple": "violet_cyber",
    "purple_cyber": "violet_cyber",
    "deep_space": "neon_blue",
    "crimson_gold": "black_gold",
    "warm_light": "cobalt_light",
}


def _resolve_ms_root(cache_dir: Path | None) -> Path:
    if cache_dir is None:
        return get_cache_root() / "ms_cool"
    p = Path(cache_dir)
    if p.name == "ms_cool" or (p / "catalog").is_dir() or (p / "manifest_v12.json").is_file():
        return p
    return p / "ms_cool"


def load_cool_bank(cache_dir: Path | None = None) -> dict[str, Any]:
    """Load `cool_slide_bank_v11.json`, syncing from ModelScope vault only if uncached."""
    root = _resolve_ms_root(cache_dir)
    bank_p = root / "catalog" / "cool_slide_bank_v11.json"
    if bank_p.is_file():
        return json.loads(bank_p.read_text(encoding="utf-8"))
    return MSCoolVault(cache_dir=root).fetch_bank()


def load_cool_manifest(cache_dir: Path | None = None) -> dict[str, Any]:
    """Load `manifest_v12.json`, syncing from ModelScope vault only if uncached."""
    root = _resolve_ms_root(cache_dir)
    man_p = root / "manifest_v12.json"
    if man_p.is_file():
        return json.loads(man_p.read_text(encoding="utf-8"))
    return MSCoolVault(cache_dir=root).fetch_manifest_v12()


def infer_flagship_style(topic: str, style_hint: str | None = "auto", prefer_dark: bool = True) -> str:
    if style_hint and style_hint != "auto":
        if style_hint in _MAP_PALETTE_TO_STYLE:
            return _MAP_PALETTE_TO_STYLE[style_hint]
        if style_hint in STYLE_LABELS_ZH:
            return style_hint
    t = topic.lower()
    if any(k in t for k in ("黑金", "电池", "固态", "锂", "油田", "石油", "石化", "冶金", "储能", "重工", "矿山", "煤矿", "钢铁", "金融")):
        return "black_gold"
    if any(k in t for k in ("生物", "基因", "合成生物", "医疗", "医院", "病理", "临床", "制药", "医药", "脑机", "免疫", "蛋白", "细胞", "海洋", "手术", "支气管", "肺", "穿刺", "内镜", "导管", "临床诊断", "医学诊断", "辅助诊断", "影像", "康复", "外骨骼")):
        return "cyan_biotech" if prefer_dark else "cobalt_light"
    if any(k in t for k in ("星空", "航天", "卫星", "星链", "星间", "深空", "量子", "光子", "硅光", "元宇宙", "星际", "agi")):
        return "violet_cyber"
    if any(k in t for k in ("绿", "氢", "电解", "低碳", "双碳", "碳中和", "环保", "净水", "生态", "农", "林业", "植保", "光伏", "风电", "新能源")):
        return "emerald_cyber" if prefer_dark else "emerald_fresh"
    if any(k in t for k in ("红旅", "红色", "党建", "筑梦", "志愿", "公益", "扶贫", "助残", "急救", "救援", "应急", "消防", "除颤", "aed", "尊严")):
        return "crimson_red"
    if any(k in t for k in ("非遗", "古籍", "古建", "文创", "陶瓷", "瓷", "漆器", "茶", "戏曲", "国潮", "汉服", "中药", "本草", "敦煌", "文旅")):
        return "warm_heritage"
    return "neon_blue" if prefer_dark else "cobalt_light"


def _effective_deck_polarity(deck: dict[str, Any]) -> str:
    """Distinguish true dark-stage decks from mixed light-interior decks mis-tagged in v11 catalog."""
    fam = str(deck.get("color_family") or "").strip().lower()
    if fam in LIGHT_3D_FAMILIES or fam.endswith(("_light", "_fresh")):
        return "light"
    raw_pol = str(deck.get("polarity") or ("light" if (fam in LIGHT_3D_FAMILIES or fam.endswith(("_light", "_fresh"))) else "dark")).lower()
    if raw_pol == "light":
        return "light"
    if deck.get("bg_lum") is not None and float(deck["bg_lum"]) > 0.45:
        return "light"
    if float(deck.get("light_text_ratio", 1.0)) < 0.80:
        return "mixed_light"
    return "dark"


def _is_light_3d_family(fam: str | None) -> bool:
    f = str(fam or "").strip().lower()
    return bool(f) and (f in LIGHT_3D_FAMILIES or f.endswith(("_light", "_fresh")))


def _is_dark_3d_family(fam: str | None) -> bool:
    f = str(fam or "").strip().lower()
    return bool(f) and f in DARK_3D_FAMILIES


def _count_slide_items(val: Any) -> int:
    if isinstance(val, (list, tuple, set)):
        return len(val)
    try:
        return int(val or 0)
    except Exception:
        return 0


def _slide_text_probe(slide: dict[str, Any]) -> str:
    parts: list[str] = []
    for k in ("hdr", "sample_text", "text", "title"):
        v = slide.get(k)
        if isinstance(v, str) and v.strip():
            parts.append(v.strip())
    txts = slide.get("texts")
    if isinstance(txts, (list, tuple)):
        parts.extend(str(x).strip() for x in txts if str(x).strip())
    return " ".join(parts)


def _is_instruction_or_help_slide(slide: dict[str, Any]) -> bool:
    """Reject navigation-tutorial, template-instruction, font-help, copyright, and icon-sheet slides."""
    probe = _slide_text_probe(slide)
    return bool(probe and _INSTRUCTION_OR_HELP_SLIDE_RE.search(probe))


def _is_clean_closing_slide(slide: dict[str, Any]) -> bool:
    """Closing slides must pass hard closing validation (`0` charts, `0` tables, `1..5` slots, clean closing marker)."""
    if _is_instruction_or_help_slide(slide):
        return False
    return is_true_closing_meta(slide, mode="flagship_3d")


def _pick_anchor_synth_base_slide(
    anchor: dict[str, Any],
    used_anchor_p: set[int],
) -> dict[str, Any]:
    """Pick a clean same-master base slide to clone background/layout from for `source_role='anchor_synth'`."""
    all_slides = list(anchor.get("slides") or [])
    if not all_slides:
        return {"p": 1, "scene": "general_layout", "hdr": "", "n_t": 0, "charts": [], "tables": []}
    total_n = len(all_slides)

    def _is_clean_interior(s: dict[str, Any], *, require_unused: bool) -> bool:
        pno = int(s.get("p", 0) or 0)
        if pno <= 1:
            return False
        if require_unused and pno in used_anchor_p:
            return False
        if _is_instruction_or_help_slide(s) or bool(s.get("has_dead_color_block")):
            return False
        if _count_slide_items(s.get("charts")) > 0 or _count_slide_items(s.get("tables")) > 0:
            return False
        if _is_portrait_or_cert_wall(s) or any(is_resume_or_portrait_slide_meta(s)):
            return False
        return True

    def _sort_key(s: dict[str, Any]) -> tuple[Any, ...]:
        return (
            int(s.get("content_pics", 0) or 0),
            0 if _count_slide_items(s.get("pics") if "pics" in s else s.get("pic")) <= 3 else 1,
            0 if str(s.get("scene") or "") not in ("cover", "template_promo") else 1,
            0 if int(s.get("p", 0) or 0) not in used_anchor_p else 1,
            _count_slide_items(s.get("n_t")),
            int(s.get("p", 999) or 999),
        )

    unused_clean = [s for s in all_slides if _is_clean_interior(s, require_unused=True)]
    if unused_clean:
        unused_clean.sort(key=_sort_key)
        return unused_clean[0]

    if total_n > 6:
        any_clean_interior = [s for s in all_slides if _is_clean_interior(s, require_unused=False)]
        if any_clean_interior:
            any_clean_interior.sort(key=_sort_key)
            return any_clean_interior[0]
        any_non_help_interior = [
            s for s in all_slides
            if int(s.get("p", 0) or 0) > 1 and not _is_instruction_or_help_slide(s)
        ]
        if any_non_help_interior:
            any_non_help_interior.sort(key=_sort_key)
            return any_non_help_interior[0]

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


def _donor_passes_polarity_guard(
    anchor_deck: dict[str, Any],
    donor_deck: dict[str, Any],
    donor_slide: dict[str, Any] | None = None,
) -> tuple[bool, float]:
    """Reject light-family/light-stage donor decks when anchor belongs to a dark 3D family (and vice versa)."""
    anc_fam = str(anchor_deck.get("color_family") or "")
    don_fam = str(donor_deck.get("color_family") or "")
    anc_pol = _effective_deck_polarity(anchor_deck)
    don_pol = _effective_deck_polarity(donor_deck)
    anc_is_dark = _is_dark_3d_family(anc_fam) or anc_pol == "dark"
    anc_is_light = _is_light_3d_family(anc_fam) or anc_pol == "light"

    if anc_is_dark:
        if _is_light_3d_family(don_fam) or don_pol != "dark":
            return False, -1000.0
        if donor_slide is not None:
            if str(donor_slide.get("polarity") or "").lower() == "light":
                return False, -1000.0
            if donor_slide.get("bg_lum") is not None and float(donor_slide["bg_lum"]) > 0.45:
                return False, -1000.0
        ltr = float(donor_deck.get("light_text_ratio", 1.0))
        pen = -22.0 if ltr < 0.90 else 0.0
        return True, pen

    if anc_is_light:
        if _is_dark_3d_family(don_fam) or don_pol == "dark":
            return False, -1000.0
    return (don_pol == anc_pol), 0.0


def _is_portrait_or_cert_wall(slide: dict[str, Any]) -> bool:
    if slide.get("scene") == "team_org":
        return True
    hdr = str(slide.get("hdr") or "")
    return any(
        k in hdr
        for k in ("张大大", "海外联培", "项目负责人", "指导老师", "荣誉证书", "获奖者", "团队介绍", "核心成员")
    )


def _domain_affinity_delta(topic: str, deck: dict[str, Any]) -> float:
    """Adjust anchor/donor score for vertical-domain fit and keyword overlap with `topic`."""
    delta = 0.0
    t = str(topic or "")
    ident = f"{deck.get('name', '')} {deck.get('rel', '')}"
    # A party-red government-report deck named 乡村振兴 is a public-service look, not rural imagery: its name does not
    # count against a community / street-office / government-work topic.
    public_topic = any(k in t for k in ("党", "政务", "政府", "社区", "街道", "乡镇", "机关", "基层", "民政", "工作报告"))
    if not public_topic and not any(k in t for k in ("农", "粮", "田", "茶", "果", "林", "植保", "乡村", "种业", "柑橘", "荔枝", "芒果", "泡菜")):
        if any(k in ident for k in ("农域", "农业", "新农科", "乡村", "植保", "绿果", "柑橘", "南橘", "泡菜", "神草", "乡遇", "潮上农起", "兴农", "银花")):
            delta -= 28.0
    # Clinical / medical-product decks need a clinical topic: 养老 / 护理 name a care service (止血明胶 is no 养老 deck).
    if not any(k in t for k in ("医", "牙", "口腔", "药", "临床", "中医", "丹参", "本草", "胃", "血", "手术", "肺", "病理", "创面")):
        if any(k in ident for k in ("牙科", "口腔", "中医", "良药", "丹参", "慈慧", "医疗", "止血", "胃", "医心", "创面")):
            delta -= 24.0
    if not any(k in t for k in ("养老", "康养", "颐康", "适老", "老年", "老人", "敬老", "助老", "护理", "照护", "医", "公益", "志愿", "临终")):
        if any(k in ident for k in ("养老", "颐康", "尊严")):
            delta -= 24.0
    if not any(k in t for k in ("戏剧", "儿童", "教育", "美育", "校园", "戏曲", "舞台", "教学", "课程", "驾培")):
        if any(k in ident for k in ("戏剧", "爱达", "美育", "童", "教育", "蒲公英")):
            delta -= 32.0
    if not any(k in t for k in ("海带", "藻", "海洋生物", "水产", "保鲜", "食品", "咖啡")):
        if any(k in ident for k in ("海带", "藻", "保鲜膜", "咖啡")):
            delta -= 26.0
    if not any(k in t for k in ("非遗", "陶瓷", "瓷", "釉", "古籍", "古建", "文创", "漆器", "敦煌", "国潮", "传承", "薪火", "历史")):
        if any(k in ident for k in ("泼釉", "鎏金", "陶瓷", "古籍", "刺绣", "敦煌", "传承", "传遗", "薪火")):
            delta -= 24.0
    if not any(k in t for k in ("服装", "纺织", "衣", "时尚", "回收", "再生纤维", "针织")):
        if any(k in ident for k in ("衣创", "服装", "纺织", "针织")):
            delta -= 22.0
    if not any(k in t for k in ("生物", "基因", "蛋白", "细胞", "菌", "酶", "合成生物", "海洋", "海底", "深海", "药", "医")):
        if any(k in ident for k in ("生物", "菌", "海底", "潜行者", "药店", "基因")):
            delta -= 24.0
    if not any(k in t for k in ("红旅", "党建", "红色", "思政", "党史", "公益", "志愿", "扶贫", "助残", "尊严", "急救", "救援")):
        if any(k in ident for k in ("红旅", "党建", "筑梦", "扶贫", "助残")):
            delta -= 24.0

    # A deck about the topic's own subject (中医药 on 东方本草, 养老 on VR养老) has real affinity, which also lifts the
    # heritage-on-tech-topic hold: a TCM platform is no tech-stage topic for a TCM deck.
    if any(k in t for k in ("中医", "中药", "本草", "药材")) and any(k in ident for k in ("本草", "中医", "神草", "丹参", "胃芝宝")):
        delta += 12.0
    if any(k in t for k in ("养老", "康养", "适老", "老年")) and any(k in ident for k in ("养老", "颐康", "银龄", "非遗乐器")):
        delta += 12.0

    corpus = f"{deck.get('name', '')} {' '.join(str(s.get('hdr', '')) for s in deck.get('slides', []))}"
    kw_pool = (
        "机器", "具身", "巡检", "抓取", "导航", "双臂", "工业", "智能", "无人",
        "感知", "视觉", "控制", "通信", "卫星", "芯片", "算力", "激光", "雷达",
        "电力", "电网", "电缆", "光纤", "声学", "传感器", "监测",
    )
    hits = sum(1 for kw in kw_pool if kw in t and kw in corpus)
    delta += min(14.0, hits * 3.5)
    return delta


# Unnamed-anchor gates of `plan_flagship_deck` (auto style). Shared with `unnamed_anchor_gate`, so the automatic
# anchor pick holds a pool template to exactly what the planner would hold it to; `templates suggest` holds topic
# clashes and only ranks quality flags lower (`anchor_pool.planner_gate_split`).
FLAGSHIP_CLEAN_FLOOR = 50.0
FLAGSHIP_DIRTY_CEIL = 50.0
FLAGSHIP_DOMAIN_FLOOR = -18.0
_TECH_STAGE_STYLES = ("neon_blue", "cyan_biotech", "violet_cyber", "emerald_cyber", "black_gold")
_HERITAGE_IDENT_TOKENS = (
    "非遗", "陶瓷", "古籍", "刺绣", "本草", "茶", "敦煌", "乡遇", "瓷都", "釉", "匠心", "古韵", "国风", "徽墨", "中医",
    "汉服", "书院", "戏曲",
)


def _heritage_on_tech_topic(deck: dict[str, Any], dom_delta: float, resolved_style: str) -> bool:
    """A heritage / portrait deck for a tech-stage topic it has no domain affinity with (never auto-picked)."""
    if dom_delta > 0.0 or resolved_style not in _TECH_STAGE_STYLES:
        return False
    if deck.get("color_family") == "warm_heritage":
        return True
    low_rel = (str(deck.get("rel", "")) + str(deck.get("name", ""))).lower()
    return any(b in low_rel for b in _HERITAGE_IDENT_TOKENS)


def unnamed_anchor_gate(
    deck: dict[str, Any],
    topic: str,
    *,
    editable_cover_pool: bool = False,
    prefer_dark: bool = True,
) -> str | None:
    """Why `plan_flagship_deck` (auto style, no template named) would never pick ``deck`` as the anchor of
    ``topic``, or None when it passes: the v0.6.1 dirty list (penalty >= 50) or cleanliness below 50, a mixed light
    interior, a vertical domain clashing with the topic (domain delta <= -18), heritage imagery on a tech topic, a
    non-editable cover while editable ones exist (``editable_cover_pool``). The automatic anchor pick and
    ``templates suggest`` apply it (suggest: its topic half, the quality half only ranks lower) before ranking,
    since a template handed to the planner as ``anchor_query`` is
    exempt from these gates. ``deck`` may be a bare pool record (name / rel only): the audited lists still apply."""
    why = unnamed_anchor_quality_gate(deck)
    if why:
        return why
    why = unnamed_anchor_topic_gate(deck, topic, prefer_dark=prefer_dark)
    if why:
        return why
    if editable_cover_pool and "cover_editable" in deck and not deck.get("cover_editable"):
        return "封面文字不可编辑"
    return None


def unnamed_anchor_quality_gate(deck: dict[str, Any]) -> str | None:
    """The quality half of ``unnamed_anchor_gate`` (v0.6.1 dirty list, cleanliness, mixed light interior), or None.
    The audited lists predate the vault cleaning, so ``templates suggest`` ranks these decks lower with the reason
    shown instead of hiding them; the automatic anchor pick still skips them."""
    dirty = _dirty_flagship_deck_penalty(deck)
    if dirty >= FLAGSHIP_DIRTY_CEIL:
        return f"v0.6.1 脏模板清单（罚 {dirty:.0f}）"
    clean = compute_flagship_restraint_and_cleanliness(deck)[0]
    if clean < FLAGSHIP_CLEAN_FLOOR:
        return f"清洁度 {clean:.0f}（低于 {FLAGSHIP_CLEAN_FLOOR:g}）"
    if deck.get("slides") and _effective_deck_polarity(deck) == "mixed_light":
        return "深底模板内页是浅色（明暗混搭）"
    return None


def unnamed_anchor_topic_gate(deck: dict[str, Any], topic: str, *, prefer_dark: bool = True) -> str | None:
    """The topic half of ``unnamed_anchor_gate`` (domain imagery clashing with the topic, heritage imagery on a tech
    topic), or None. These hold for every caller: a rice-field deck is no anchor for a SaaS pitch."""
    dom = _domain_affinity_delta(topic, deck)
    if dom <= FLAGSHIP_DOMAIN_FLOOR:
        return f"模板的行业意象和主题不符（{dom:.0f}）"
    if _heritage_on_tech_topic(deck, dom, infer_flagship_style(topic, style_hint="auto", prefer_dark=prefer_dark)):
        return "非遗/国风意象，不配科技主题"
    return None


def _infer_slide_topology(s: dict[str, Any]) -> str:
    if len(s.get("charts", [])) >= 2:
        return "dual_chart"
    if len(s.get("charts", [])) == 1:
        return "single_chart"
    if s.get("tables"):
        return "table_matrix"
    if "china_or_world_map" in s.get("tags", []):
        return "map_stage"
    if s.get("pic", 0) >= 4 and s.get("n_t", 0) <= 16:
        return "visual_showcase"
    if s.get("n_t", 0) <= 11:
        return "compact_focus"
    if s.get("n_t", 0) >= 18:
        return "dense_card_grid"
    return "balanced_cards"


def _slide_matches_scene(slide: dict[str, Any], target_scene: str) -> float:
    target_scene = SCENE_ALIASES.get(target_scene, target_scene)
    if _is_instruction_or_help_slide(slide):
        return 0.0
    # The screened catalog's own closing / TOC / divider page (``cat_role``) is that page even when the bank's
    # text-box count or portrait label says otherwise.
    catalog_says = bool(target_scene) and slide.get("cat_role") == target_scene
    if target_scene == "closing" and not catalog_says and not _is_clean_closing_slide(slide):
        return 0.0
    if not slide_meta_satisfies_scene(slide, target_scene, mode="flagship_3d"):
        return 0.0
    target_scene = AFFINITY_SCENE_MAP.get(target_scene, target_scene)
    if target_scene not in ("team_org", "patents_awards") and not catalog_says and _is_portrait_or_cert_wall(slide):
        return 0.0
    sc = effective_slide_scene(slide)
    tags = set(slide.get("tags", []))
    if sc == "general_layout" and slide.get("scene") in ("toc", "section_divider"):
        tags.discard(str(slide.get("scene")))
    base = float(slide.get("cool_score", 50.0))
    n_pic = int(slide.get("pic", 0))
    n_vec = int(slide.get("vec", 0))
    hdr_txt = str(slide.get("hdr", ""))
    vec_purity_delta = 0.0
    if target_scene not in ("cover", "closing", "toc", "team_org", "patents_awards", "china_or_world_map"):
        if n_pic <= 6 and n_vec >= 18:
            vec_purity_delta += 11.0
        elif n_pic >= 9 and n_vec <= 12:
            vec_purity_delta -= 22.0
        if target_scene in ("pain_points", "tech_architecture", "process_workflow") and float(slide.get("u_sum", 60.0)) < 48.0 and n_pic >= 3:
            vec_purity_delta -= 18.0
        if target_scene == "process_workflow" and "政策" in hdr_txt:
            vec_purity_delta -= 20.0
    base = max(5.0, base + vec_purity_delta)

    if target_scene == "cover":
        return (base + 30.0) if int(slide.get("p", 0)) == 1 else 0.0
    # A high-confidence screened catalog (``cat_role`` str) decides which pages are the deck's TOC / divider /
    # closing; decks it does not cover use the v0.6.1 hard validators.
    cat_role = slide.get("cat_role")
    catalog_decides = isinstance(cat_role, str)
    if target_scene == "closing":
        if int(slide.get("p", 0) or 0) == 1:
            return 0.0
        ok_clos = catalog_says if catalog_decides else is_true_closing_meta(slide, mode="flagship_3d")
        return (base + 30.0) if ok_clos else 0.0
    if target_scene == "toc":
        ok_toc = catalog_says if catalog_decides else is_true_toc_meta(slide, mode="flagship_3d")
        if not ok_toc:
            return 0.0
        front_b = 10.0 if int(slide.get("p", 99) or 99) in (2, 3) else 0.0
        return base + 25.0 + front_b
    if target_scene == "section_divider":
        if not _is_real_divider_page(slide, mode="flagship_3d"):
            return 0.0
        mpt = float(slide.get("max_pt", 0.0) or 0.0)
        sc_b = 30.0 if sc == "section_divider" else 18.0
        pt_b = 10.0 if mpt >= 40.0 else 0.0
        return base + sc_b + pt_b
    if target_scene == "comparison_table":
        if sc == "finance_equity":
            return 0.0  # a cap-table / pie page is no comparison (the card-comparison fallback takes over)
        # v0.6.1 column gate (2-10 cols, no gantt) AND the measured size gate (>= 3 rows, 2-8 cols, no schedule page).
        # No real table: 0 here, so the planner falls back to a parallel comparison-card page (v0.6.1).
        _tb_cnt, has_valid_tbl, has_invalid_tbl = analyze_slide_tables_meta(slide.get("tables"), slide)
        if has_invalid_tbl or not has_valid_tbl or not comparison_table_count(slide):
            return 0.0
        clean_bonus = 24.0 if any(isinstance(tb, dict) and not tb.get("merged") for tb in (slide.get("tables") or [])) else 10.0
        scene_bonus = 18.0 if sc == "comparison_table" else 6.0
        return base + clean_bonus + scene_bonus
    if target_scene == "china_or_world_map":
        if "china_or_world_map" in tags:
            return base + 26.0 + (6.0 if slide.get("charts") else 0.0)
        return 0.0
    if target_scene == "market_charts":
        # Measured chart containers when the page was indexed (race), else the bank's count; no chart -> 0 so the
        # v0.6.1 fallback (table / few-photo pages first, or a re-used chart layout) decides.
        n_ch = chart_count(slide)
        if n_ch < 1:
            return 0.0
        spark_pen = 16.0 if n_ch >= 4 else 0.0
        if sc == "market_charts":
            return base + 30.0 + min(8.0, n_ch * 4.0) - spark_pen
        if sc not in ("finance_equity",):
            return base + 18.0 - spark_pen
        return base + 10.0 - spark_pen
    if target_scene == "finance_equity":
        if sc == "finance_equity":
            return base + 25.0 + (12.0 if slide.get("charts") else 0.0)
        return 0.0
    if target_scene == "experimental_results":
        n_ch = chart_count(slide)
        spark_pen = 16.0 if n_ch >= 4 else 0.0
        if n_ch:
            return base + 22.0 + min(8.0, n_ch * 4.0) - spark_pen
        if sc in ("case_impact", "patents_awards", "market_charts"):
            return base * 0.80
        if sc in ("general_layout", "tech_architecture", "process_workflow", "pain_points", "market_overview") and slide.get("n_t", 0) >= 6:
            return base * 0.78
        return 0.0
    if sc == target_scene:
        return base + 24.0
    if target_scene in tags:
        return base + 15.0
    if target_scene == "tech_architecture" and sc in ("general_layout", "process_workflow") and slide.get("n_t", 0) >= 6:
        return base * 0.85
    if target_scene == "process_workflow" and sc in ("tech_architecture", "timeline_roadmap", "general_layout") and slide.get("n_t", 0) >= 6:
        return base * 0.84
    if target_scene == "pain_points" and sc in ("market_overview", "general_layout", "tech_architecture") and 6 <= slide.get("n_t", 0) <= 26:
        return base * 0.84
    if target_scene == "business_model" and sc in ("case_impact", "general_layout", "market_overview") and slide.get("n_t", 0) >= 6:
        return base * 0.84
    if target_scene == "timeline_roadmap" and sc in ("process_workflow", "general_layout") and slide.get("n_t", 0) >= 6:
        return base * 0.82
    if target_scene in ("case_impact", "market_overview", "patents_awards", "general_layout") and sc in ("general_layout", "case_impact", "market_overview", "tech_architecture") and slide.get("n_t", 0) >= 6:
        return base * 0.82
    return 0.0


def _slide_warnings(s: dict[str, Any]) -> list[str]:
    w: list[str] = []
    if s.get("svg_blip", 0) > 0:
        w.append(f"svgBlip占位图x{s['svg_blip']}(替换图将自动剥离)")
    if s.get("dup_ov", 0) >= 2:
        w.append(f"重叠双层文本x{s['dup_ov']}(写入将同步sync_groups)")
    if any(c.get("static_dlbl", 0) > 0 for c in s.get("charts", [])):
        w.append("图表含静态dLbl(更新自动清除)")
    if s.get("sc_big", 0) >= 2:
        w.append(f"单字艺术大字x{s['sc_big']}(严格1字填1框并保留gradFill)")
    if s.get("wm"):
        w.append("含原模板预设标识词(rewriter自动替换)")
    return w


def search_flagship_decks(
    bank: dict[str, Any],
    style: str | None = None,
    polarity: str | None = None,
    min_charts: int = 0,
    need_table: bool = False,
    editable_cover: bool = False,
    query: str | None = None,
    top_k: int = 12,
) -> list[dict[str, Any]]:
    res = []
    for d in bank.get("decks", []):
        if style and style != "all" and d.get("color_family") != style:
            continue
        if polarity and d.get("polarity") != polarity:
            continue
        if d.get("total_charts", 0) < min_charts:
            continue
        if need_table and d.get("total_tables", 0) < 1:
            continue
        if editable_cover and not d.get("cover_editable"):
            continue
        if query and query.lower() not in (d.get("rel", "") + " " + d.get("name", "")).lower():
            continue
        clean_sc, rest_sc, _ = compute_flagship_restraint_and_cleanliness(d, anchor_query=query)
        d_copy = dict(d)
        d_copy["cleanliness_score"] = clean_sc
        d_copy["restraint_score"] = rest_sc
        res.append(d_copy)
    res.sort(
        key=lambda x: (
            0 if (query or float(x.get("cleanliness_score", 80.0)) >= 50.0) else 1,
            -(float(x.get("deck_cool_score", 0.0)) + float(x.get("cleanliness_score", 80.0)) * 0.45 + float(x.get("restraint_score", 80.0)) * 0.25),
            -x.get("unique_scenes", 0),
            -x.get("total_charts", 0),
        )
    )
    return res[:top_k]


def search_flagship_slides(
    bank: dict[str, Any],
    scene: str,
    style: str | None = None,
    polarity: str | None = None,
    top_k: int = 15,
) -> list[dict[str, Any]]:
    compat = set(COMPATIBLE_FAMILIES.get(style, [style])) if style and style != "all" else None
    style_is_dark = _is_dark_3d_family(style)
    style_is_light = _is_light_3d_family(style)
    hits: list[dict[str, Any]] = []
    for d in bank.get("decks", []):
        if compat and d.get("color_family") not in compat:
            continue
        eff_pol = _effective_deck_polarity(d)
        if polarity and d.get("polarity") != polarity and eff_pol != polarity:
            continue
        if polarity is None:
            if style_is_dark and (_is_light_3d_family(d.get("color_family")) or eff_pol != "dark"):
                continue
            if style_is_light and (_is_dark_3d_family(d.get("color_family")) or eff_pol == "dark"):
                continue
        same_bonus = 10.0 if (style and d.get("color_family") == style) else 0.0
        for s in d.get("slides", []):
            aff = _slide_matches_scene(s, scene)
            if aff <= 0:
                continue
            pen = max(0, s.get("svg_blip", 0) - 2) * 3.0
            hits.append({
                "score": round(aff + same_bonus - pen, 1),
                "deck_name": d["name"],
                "rel": d["rel"],
                "mb": d["mb"],
                "size_pt": d["size_pt"],
                "color_family": d["color_family"],
                "polarity": d["polarity"],
                "p": s["p"],
                "scene": s["scene"],
                "hdr": s.get("hdr", ""),
                "n_t": s.get("n_t", 0),
                "u_sum": s.get("u_sum", 0),
                "charts": len(s.get("charts", [])),
                "tables": s.get("tables", []),
                "svg_blip": s.get("svg_blip", 0),
                "dup_ov": s.get("dup_ov", 0),
            })
    hits.sort(key=lambda x: -x["score"])
    return hits[:top_k]


def _anchor_query_hits(deck: dict[str, Any], anchor_query: str | None) -> bool:
    """`anchor_query` names this deck: its vault code exactly (D012), or a substring of its rel / name."""
    aq = str(anchor_query or "").strip().lower()
    if not aq:
        return False
    if aq == str(deck.get("catalog_code") or "").lower():
        return True
    return aq in (deck.get("rel", "") + " " + deck.get("name", "")).lower()


def _anchor_query_names(deck: dict[str, Any], anchor_query: str | None) -> bool:
    """`anchor_query` names this very deck: its vault code, its name, its rel or the rel's file name (with or without
    extension), compared whole and case-insensitively. A broad substring ('医疗', '科技') names no particular deck."""
    aq = str(anchor_query or "").strip().lower()
    if not aq:
        return False
    rel = str(deck.get("rel") or "").replace("\\", "/")
    base = rel.rsplit("/", 1)[-1]
    names = {str(deck.get("catalog_code") or ""), str(deck.get("name") or ""), rel, base, base.rsplit(".", 1)[0]}
    return aq in {n.strip().lower() for n in names if n.strip()}


def plan_flagship_deck(
    topic: str,
    *,
    style: str = "auto",
    scenes: Sequence[str] | None = None,
    scene_counts: Sequence[int | None] | None = None,
    scene_photos: Sequence[int | None] | None = None,
    scene_charts: Sequence[int | None] | None = None,
    scene_tables: Sequence[int | None] | None = None,
    mode: str = "hybrid",
    anchor_query: str | None = None,
    variant: int | None = None,
    prefer_dark: bool = True,
    prefer_editable_cover: bool = True,
    max_donors: int = 0,
    bank: dict[str, Any] | None = None,
    manifest: dict[str, Any] | None = None,
    cache_dir: Path | None = None,
    record_usage: bool = True,
    include_unhealthy: bool = False,
) -> dict[str, Any]:
    """Select one clean Anchor deck (v0.6.1 cleanliness / native TOC+closing gates) and plan every page on it.

    With `max_donors=0` (default) content pages come from the anchor deck, re-using its own layouts when it runs
    out of fitting pages, so the whole deck keeps one master, header chrome and navigation bar. A missing TOC /
    closing page is borrowed from a same-family real designer page (else synthesized on the anchor master); a
    missing chapter divider is omitted (recorded in ``sequence_repairs`` and ``assembly_policy.scene_gaps``) unless
    `max_donors >= 1`, which borrows one real divider. `scene_counts` / `scene_photos` give per requested page the
    content item / image count, used to prefer pages with that many cards / photo slots.

    Blocked templates (user blocklist) are never used; naming only blocked decks in `anchor_query` raises
    ``VaultError("TEMPLATE_BLOCKED")``. Templates measured below ``HEALTH_FLOOR`` or screened out by the flagship
    catalog (verdict 淘汰) are not auto-picked unless `anchor_query` names them (name, rel or code such as D012) or
    `include_unhealthy` is set (or nothing else fits). Decks whose screened topics match the topic get a mild bonus.
    """
    bank = bank or load_cool_bank(cache_dir)
    mark_divider_continuations(bank, cache_dir)
    if anchor_query:
        named = [d for d in bank.get("decks", []) if _anchor_query_hits(d, anchor_query)]
        if named and all(d.get("blocked") for d in named):
            raise blocked_anchor_error(named[0])
    # Unhealthy / screened-out (淘汰) decks are held back unless the query names that very deck; a broad substring
    # query falls back to them only when nothing else matches it (the include_unhealthy retry below).
    skip_unhealthy = not include_unhealthy
    held_unhealthy = 0
    try:
        manifest = manifest or load_cool_manifest(cache_dir)
    except Exception:
        manifest = {"decks": [], "capsules": []}

    is_auto_style = not style or style == "auto"
    bank_families = {str(d.get("color_family") or "") for d in bank.get("decks", [])}
    if not is_auto_style and style in bank_families:
        inferred_style = style
    else:
        inferred_style = infer_flagship_style(topic, style_hint=style, prefer_dark=prefer_dark)
    resolved_style = inferred_style
    raw_input_scenes = list(scenes) if scenes else list(DEFAULT_FLAGSHIP_SCENES)
    raw_scenes, sequence_repairs = normalize_scene_sequence(raw_input_scenes, mode="flagship_3d")

    def _canonical_flagship_scene(sc_tok: str) -> str:
        s_clean = str(sc_tok or "").strip()
        s_low = s_clean.lower()
        if s_low in ("cover", "toc", "section_divider", "closing"):
            return s_low
        return SCENE_ALIASES.get(s_clean, SCENE_ALIASES.get(s_low, s_clean))

    req_pairs = [(sc, _canonical_flagship_scene(sc)) for sc in raw_scenes]
    # Requested page (0-based) each normalized page stands for: per-page hints and scene_gaps follow it.
    req_src = align_scene_hints(raw_input_scenes, raw_scenes)
    # Content items per requested page (3 points -> prefer a 3-card page); None / 0 = no preference.
    want_items = [_hint_at(scene_counts, src) for src in req_src]
    # Images per requested page (2 figures -> prefer a page with 2 photo slots, 0 -> a page without); None = no preference.
    want_photos = [_hint_at(scene_photos, src) for src in req_src]
    want_charts = [_hint_at(scene_charts, src) for src in req_src]
    want_tables = [_hint_at(scene_tables, src) for src in req_src]
    n_tbl_req_f = sum(
        1 for idx_r, (_o_r, sc_r) in enumerate(req_pairs)
        if (want_tables[idx_r] or 0) >= 1 or sc_r == "comparison_table"
    )
    n_ch_req_f = sum(
        1 for idx_r, (_o_r, sc_r) in enumerate(req_pairs)
        if (want_charts[idx_r] or 0) >= 1 or sc_r == "market_charts"
    )
    compat_fams = COMPATIBLE_FAMILIES.get(resolved_style, [resolved_style])
    usage = load_recent_usage(cache_dir)

    cap_lookup = {(c.get("orig_rel"), int(c.get("p", 0))): c for c in (manifest.get("capsules") or [])}
    deck_slim_lookup = {d.get("orig_rel"): d for d in (manifest.get("decks") or [])}

    has_editable_cover_pool = any(
        bool(d.get("cover_editable"))
        for d in bank.get("decks", [])
        if is_auto_style or d.get("color_family") in compat_fams
    )

    # Wide-open 170-template pool in auto mode: allow all color families & both dark/clean-light decks,
    # filtering ONLY vertical-domain clashes; lock intra-deck color/polarity cohesion AFTER anchor selection!
    candidates: list[tuple[float, int, dict[str, Any]]] = []
    for d in bank.get("decks", []):
        if d.get("broken") or d.get("blocked"):
            continue  # its downloaded package failed to open (page index) / the user blocked it
        named_deck = _anchor_query_names(d, anchor_query)
        if skip_unhealthy and not named_deck and is_unhealthy(d):
            held_unhealthy += 1
            continue  # measured template health below the floor (see deck["health_reasons"])
        if skip_unhealthy and not named_deck and is_catalog_rejected(d):
            held_unhealthy += 1
            continue  # screened out by the flagship catalog (see deck["catalog_reason"])
        if prefer_editable_cover and not anchor_query and has_editable_cover_pool and not d.get("cover_editable"):
            continue
        eff_pol = _effective_deck_polarity(d)
        dom_delta = _domain_affinity_delta(topic, d)
        if anchor_query:
            if not _anchor_query_hits(d, anchor_query):
                continue
        elif is_auto_style:
            if dom_delta <= FLAGSHIP_DOMAIN_FLOOR:
                continue
            if eff_pol == "mixed_light":
                continue
        else:
            if d.get("color_family") not in compat_fams:
                continue
            if prefer_dark and not _is_light_3d_family(resolved_style) and (eff_pol != "dark" or _is_light_3d_family(d.get("color_family"))):
                continue
            if (not prefer_dark or _is_light_3d_family(resolved_style)) and (eff_pol == "dark" or _is_dark_3d_family(d.get("color_family"))):
                continue

        # Avoid non-tech portrait/heritage templates for tech topics unless explicitly queried
        if not anchor_query and _heritage_on_tech_topic(d, dom_delta, resolved_style):
            continue

        ms_root_cand = _resolve_ms_root(cache_dir)
        cand_vp = (deck_slim_lookup.get(d.get("rel")) or {}).get("vault_path")
        if cand_vp and (ms_root_cand / Path(cand_vp)).is_file():
            d = enrich_deck_slides_from_ooxml(d, ms_root_cand / Path(cand_vp))

        fam_bonus = (5.5 if is_auto_style else 36.0) if d.get("color_family") == inferred_style else 0.0
        usable_slides_d = [s for s in d.get("slides", []) if not _is_instruction_or_help_slide(s)]
        # Tag symmetrical cover-reprise final closing slides (e.g. 10-智能AI p20 repeating p1 cover title with 0 charts/tables)
        if len(usable_slides_d) >= 6:
            p1_cand = usable_slides_d[0]
            plast_cand = usable_slides_d[-1]
            p1_h = re.sub(r"\s+", "", str(p1_cand.get("hdr") or ""))
            pl_h = re.sub(r"\s+", "", str(plast_cand.get("hdr") or ""))
            if (
                int(plast_cand.get("p", 0) or 0) > 1
                and _count_slide_items(plast_cand.get("charts")) == 0
                and _count_slide_items(plast_cand.get("tables")) == 0
                and 2 <= _count_slide_items(plast_cand.get("n_t")) <= 17
                and float(plast_cand.get("u_sum") or 0.0) <= 95.0
                and p1_h
                and len(p1_h) >= 2
                and pl_h == p1_h
            ):
                plast_cand["is_symmetrical_final_closing"] = True
        usable_n_d = len(usable_slides_d)
        min_rich_n = max(12, len(req_pairs) + 1)
        if usable_n_d >= min_rich_n:
            richness_delta = 14.0
        elif usable_n_d >= len(req_pairs):
            richness_delta = 4.0
        elif usable_n_d < max(4, len(req_pairs) - 1):
            richness_delta = -52.0
        else:
            richness_delta = -20.0

        p1_meta = next((s for s in usable_slides_d if int(s.get("p", 0) or 0) == 1), None)
        p1_has_hdr = bool(p1_meta and str(p1_meta.get("hdr") or "").strip())
        cov_bonus = 6.0 if (prefer_editable_cover and d.get("cover_editable")) else 0.0
        if p1_has_hdr:
            cov_bonus += 5.0
        elif usable_n_d >= 8:
            # Empty p1 header on a full deck indicates curve-outlined / raster-baked cover branding
            cov_bonus -= 26.0

        has_indep_closing = any(
            int(s.get("p", 0) or 0) > 1 and _slide_matches_scene(s, "closing") > 0
            for s in usable_slides_d
        )
        closing_delta = 18.0 if has_indep_closing else -24.0

        team_flood_pen = 0.0
        if usable_n_d >= 8:
            team_ratio = sum(1 for s in usable_slides_d if s.get("scene") == "team_org") / float(usable_n_d)
            if team_ratio >= 0.45:
                team_flood_pen = 30.0

        req_canon_set = {sc_c for _, sc_c in req_pairs}
        scene_ready_delta = 0.0
        if "toc" in req_canon_set:
            scene_ready_delta += 22.0 if any(_slide_matches_scene(s, "toc") > 0 for s in usable_slides_d) else -20.0
        if "section_divider" in req_canon_set:
            scene_ready_delta += 24.0 if any(_is_real_divider_page(s, mode="flagship_3d") for s in usable_slides_d) else -12.0
        if n_tbl_req_f >= 1:
            if any(analyze_slide_tables_meta(s.get("tables"), s)[1] for s in usable_slides_d if int(s.get("p", 0) or 0) > 1):
                scene_ready_delta += 14.0
            else:
                scene_ready_delta -= 10.0
        if n_ch_req_f >= 1:
            deck_ch_f = sum(1 for s in usable_slides_d if int(s.get("p", 0) or 0) > 1 and chart_count(s) >= 1)
            if deck_ch_f >= n_ch_req_f:
                scene_ready_delta += 16.0
            elif deck_ch_f >= 1:
                scene_ready_delta += 6.0
            else:
                scene_ready_delta -= 16.0

        m_info = deck_slim_lookup.get(d.get("rel")) or {}
        slim_mb = float(m_info.get("slim_mb", d.get("mb", 60.0)))
        size_pen = 8.0 if slim_mb > 110.0 else (2.0 if slim_mb > 75.0 else 0.0)
        raw_rec = 0.0 if anchor_query else anchor_recency_penalty(d.get("name", ""), usage)
        rec_pen = min(12.5, raw_rec * 0.28)
        # v0.6.1 cleanliness / restraint gate; its dirty list includes the old poison tokens (anchor_query exempts).
        clean_sc, restraint_sc, poison_pen = compute_flagship_restraint_and_cleanliness(d, anchor_query=anchor_query)

        used: set[int] = set()
        strong_cov = 0
        for _, canonical_sc in req_pairs:
            if canonical_sc == "section_divider":
                if any(_is_real_divider_page(s, mode="flagship_3d") for s in usable_slides_d):
                    strong_cov += 1
                continue
            best_s = None
            best_a = 0.0
            for s in usable_slides_d:
                if s["p"] in used:
                    continue
                a = _slide_matches_scene(s, canonical_sc)
                if a > best_a:
                    best_a = a
                    best_s = s
            if best_s is not None and best_a >= 72.0:
                used.add(best_s["p"])
                strong_cov += 1

        aesthetic_delta = (clean_sc - 70.0) * 0.68 + (restraint_sc - 65.0) * 0.36
        # Measured-geometry second opinion on TOC / divider pages (v0.6.1's scene_ready_delta is the first).
        struct_pen, _missing = missing_structure_penalty(d, [c for _, c in req_pairs], "flagship_3d")
        rank_score = (
            min(float(d.get("deck_cool_score", 0.0)), 115.0) * 0.30
            + min(strong_cov, 6) * 2.4
            + fam_bonus
            + cov_bonus
            + richness_delta
            + closing_delta
            + scene_ready_delta
            + dom_delta
            + aesthetic_delta
            + catalog_topic_delta(topic, d)
            - team_flood_pen
            - size_pen
            - poison_pen
            - rec_pen
            - struct_pen
        )
        candidates.append((round(rank_score, 1), strong_cov, d))

    if not candidates and held_unhealthy:
        # Every fitting template measured unhealthy: use them rather than fail (the plan shows the health).
        return plan_flagship_deck(
            topic, style=style, scenes=scenes, scene_counts=scene_counts, scene_photos=scene_photos,
            scene_charts=scene_charts, scene_tables=scene_tables, mode=mode,
            anchor_query=anchor_query, variant=variant, prefer_dark=prefer_dark,
            prefer_editable_cover=prefer_editable_cover, max_donors=max_donors, bank=bank, manifest=manifest,
            cache_dir=cache_dir, record_usage=record_usage, include_unhealthy=True,
        )
    if not candidates:
        raise ValueError(f"No flagship decks matched style={resolved_style!r}, anchor_query={anchor_query!r}")
    if not anchor_query:
        clean_gated = [
            item for item in candidates
            if compute_flagship_restraint_and_cleanliness(item[2])[0] >= FLAGSHIP_CLEAN_FLOOR
            and _dirty_flagship_deck_penalty(item[2]) < FLAGSHIP_DIRTY_CEIL
        ]
        if clean_gated:
            candidates = clean_gated
        req_canon_all = {sc_c for _, sc_c in req_pairs}
        need_toc_gate = "toc" in req_canon_all
        need_clos_gate = "closing" in req_canon_all

        def _flagship_has_native_toc_and_closing(cand_d: dict[str, Any]) -> bool:
            us_d = [s for s in cand_d.get("slides", []) if not _is_instruction_or_help_slide(s)]
            toc_ps = {
                int(s.get("p", 0) or 0)
                for s in us_d
                if int(s.get("p", 0) or 0) > 1 and _slide_matches_scene(s, "toc") > 0
            }
            clos_ps = {
                int(s.get("p", 0) or 0)
                for s in us_d
                if int(s.get("p", 0) or 0) > 1 and _slide_matches_scene(s, "closing") > 0
            }
            eff_need_toc = need_toc_gate and not has_persistent_navbar_deck(cand_d)
            if eff_need_toc and not toc_ps:
                return False
            if need_clos_gate and not clos_ps:
                return False
            if eff_need_toc and need_clos_gate and len(toc_ps | clos_ps) < 2:
                return False
            return True

        complete_gated = [item for item in candidates if _flagship_has_native_toc_and_closing(item[2])]
        if complete_gated:
            candidates = complete_gated
    candidates.sort(key=lambda z: (-z[0], -z[1], -z[2].get("total_charts", 0)))
    if anchor_query:
        _, _, anchor = candidates[0]
    else:
        win_w = 15.0 if is_auto_style else 11.0
        pool_n = 32 if is_auto_style else 12
        candidates = prefer_structure_complete(candidates, [c for _, c in req_pairs], "flagship_3d", win_w)
        anchor = select_diverse_anchor(candidates, topic=topic, variant=variant, score_window=win_w, max_pool=pool_n)

    # Enrich anchor slides from local cached deck .pptx whenever already present on disk
    ms_root_local = _resolve_ms_root(cache_dir)
    anchor_vp_pre = (deck_slim_lookup.get(anchor.get("rel")) or {}).get("vault_path")
    if anchor_vp_pre and (ms_root_local / Path(anchor_vp_pre)).is_file():
        anchor = enrich_deck_slides_from_ooxml(anchor, ms_root_local / Path(anchor_vp_pre))

    if is_auto_style and anchor.get("color_family") in STYLE_LABELS_ZH:
        resolved_style = str(anchor["color_family"])
        compat_fams = COMPATIBLE_FAMILIES.get(resolved_style, [resolved_style])
    has_navbar_lock = has_persistent_navbar_deck(anchor)
    if _effective_deck_polarity(anchor) == "mixed_light" or has_navbar_lock:
        mode = "anchor_only"
    anchor_size = tuple(round(x) for x in anchor["size_pt"])

    def _title_stem(nm: str) -> str:
        s = re.sub(r"\.pptx$", "", nm or "", flags=re.I)
        s = re.sub(r"^\d+[-_.\s]*", "", s)
        s = re.sub(r"[-_\s]*fonts?$", "", s, flags=re.I)
        return s.strip().lower()

    anchor_stem = _title_stem(anchor["name"])
    anchor_usable_slides = [s for s in anchor.get("slides", []) if not _is_instruction_or_help_slide(s)]
    anchor_usable_count = len(anchor_usable_slides)
    anchor_content_count = sum(
        1 for s in anchor_usable_slides if int(s.get("p", 0) or 0) > 1 and s.get("scene") != "closing"
    )
    n_dividers_req = sum(1 for _, sc_c in req_pairs if sc_c == "section_divider")
    unique_slots_needed = sum(1 for _, sc_c in req_pairs if sc_c != "section_divider") + (1 if n_dividers_req > 0 else 0)

    if has_navbar_lock or mode != "hybrid":
        deck_max_donors = 0
    elif max_donors <= 0:
        # Strict single-master lock! Only allow rescue when an explicit anchor_query pins a tiny <=3-slide stub
        # deck with <=1 content slide that physically cannot populate the requested scenes.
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
    prev_topology: str | None = None

    def _pick_compatible_real_skeleton_donor(target_sc: str) -> tuple[float, dict[str, Any], dict[str, Any]] | None:
        """Borrow a real designer `toc`, `section_divider`, or `closing` slide of matching color family & polarity instead of hand-crafting."""
        if len(bank.get("decks", [])) <= 1:
            return None
        if has_navbar_lock and target_sc in ("toc", "section_divider"):
            return None
        cands_sk: list[tuple[float, float, dict[str, Any], dict[str, Any]]] = []
        for dd in bank.get("decks", []):
            if dd["id"] == anchor["id"] or dd.get("blocked") or dd.get("broken"):
                continue
            if is_unhealthy(dd) or is_catalog_rejected(dd):
                continue  # never borrow a structure page from a template held back by health / the catalog
            if _dirty_flagship_deck_penalty(dd) >= 50.0:
                continue
            if anchor_stem and _title_stem(dd["name"]) == anchor_stem:
                continue
            if dd.get("color_family") not in compat_fams:
                continue
            ok_pol, pol_delta = _donor_passes_polarity_guard(anchor, dd)
            if not ok_pol:
                continue
            if tuple(round(x) for x in dd.get("size_pt", [0, 0])) != anchor_size:
                continue
            exact_fam_b = 52.0 if dd.get("color_family") == anchor.get("color_family") else 0.0
            reuse_b = 14.0 if dd["rel"] in donor_decks_used else 0.0
            clean_dd, rest_dd, _ = compute_flagship_restraint_and_cleanliness(dd)
            aes_b = (clean_dd - 70.0) * 0.4 + (rest_dd - 65.0) * 0.25
            for ds in dd.get("slides", []):
                if _is_instruction_or_help_slide(ds):
                    continue
                ok_sp, _ = _donor_passes_polarity_guard(anchor, dd, ds)
                if not ok_sp:
                    continue
                if (
                    target_sc == "section_divider"
                    and ds.get("scene") != "section_divider"
                    and not re.search(
                        r"(?:^|\D)0?[1-8](?:\D|$)|[壹贰叁肆伍陆]|PART|CHAPTER|SECTION|第一|第二|第三",
                        f"{ds.get('hdr', '')} {ds.get('all_text', '')}",
                        re.IGNORECASE,
                    )
                ):
                    continue
                da = _slide_matches_scene(ds, target_sc)
                if da <= 0.0:
                    continue
                if any(ps["rel"] == dd["rel"] and ps["orig_p"] == ds["p"] for ps in plan_slides):
                    continue
                # Same colour, same stage, same imagery and no photo, measured on the vault pages (donor_style);
                # nothing passing = the anchor's own page restyled (anchor_synth) or no divider.
                if not structure_donor_verdict(anchor, dd, int(ds["p"]), scene=target_sc)[0]:
                    continue
                has_cap_b = 6.0 if (dd["rel"], int(ds["p"])) in cap_lookup else 0.0
                cands_sk.append((da + exact_fam_b + reuse_b + aes_b + has_cap_b + pol_delta, da, dd, ds))
        if not cands_sk:
            return None
        cands_sk.sort(key=lambda z: -z[0])
        return select_diverse_donor(
            cands_sk,
            topic=topic,
            scene_salt=f"skel:{target_sc}",
            variant=variant,
            score_window=8.0,
            max_pool=4,
        )

    # Pre-select a SINGLE canonical section_divider slide on the Anchor deck so all N>=2 chapter dividers
    # clone the exact same layout. If the Anchor template was designed WITHOUT transition slides:
    # - When `deck_max_donors > 0` (cross-deck borrowing enabled), borrow 1 canonical same-style real designer divider;
    # - Otherwise (`--max-donors 0` default), DO NOT force-add hand-crafted fake transition boxes — omit `section_divider`!
    canon_divider_slide: dict[str, Any] | None = None
    canon_donor_divider: tuple[float, dict[str, Any], dict[str, Any]] | None = None
    if n_dividers_req >= 1:
        true_divs = [
            s for s in anchor_usable_slides
            if _is_real_divider_page(s, mode="flagship_3d")
        ]
        if true_divs:
            true_divs.sort(
                key=lambda s: (
                    0 if s.get("scene") == "section_divider" else 1,
                    0 if re.search(r"(?:^|\D)0?1(?:\D|$)|壹|第一", str(s.get("hdr") or "")) else 1,
                    -_slide_matches_scene(s, "section_divider"),
                    int(s.get("p", 999)),
                )
            )
            canon_divider_slide = true_divs[0]
            only_closing = (
                "closing" in {sc_c for _, sc_c in req_pairs}
                and _slide_matches_scene(canon_divider_slide, "closing") > 0
                and sum(1 for s in anchor_usable_slides if int(s.get("p", 0)) > 1 and _slide_matches_scene(s, "closing") > 0) <= 1
            )
            if not only_closing:
                used_anchor_p.add(int(canon_divider_slide["p"]))
        elif deck_max_donors > 0 and not has_navbar_lock:
            canon_donor_divider = _pick_compatible_real_skeleton_donor("section_divider")

        if canon_divider_slide is None and canon_donor_divider is None:
            if any(sc_c != "section_divider" for _, sc_c in req_pairs):
                keep_i = [i for i, (_o, c_sc) in enumerate(req_pairs) if c_sc != "section_divider"]
                for i, (_o, c_sc) in enumerate(req_pairs):
                    if c_sc == "section_divider":
                        # The outline / page map needs to know this requested page got no slide.
                        scene_gaps.append({
                            "requested_index": (req_src[i] + 1) if req_src[i] is not None else i + 1,
                            "scene": "section_divider",
                            "reason": "anchor_has_no_true_divider",
                        })
                req_pairs = [req_pairs[i] for i in keep_i]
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
    _div_seen_f = 0
    for _i_df, (_o_df, _c_df) in enumerate(req_pairs):
        if _c_df == "section_divider":
            _div_seen_f += 1
            div_ord_by_i[_i_df] = _div_seen_f

    placed_by_i: dict[int, dict[str, Any]] = {}
    anchor_by_p_f: dict[int, dict[str, Any]] = {int(s["p"]): s for s in anchor.get("slides", []) if "p" in s}

    def _flag_eff_widgets(idx0: int, sc_c: str) -> tuple[int | None, int | None, int | None, int | None]:
        if sc_c in ("cover", "toc", "section_divider", "closing"):
            return None, None, None, None
        aff_sc = AFFINITY_SCENE_MAP.get(sc_c, sc_c)
        wc = (
            want_charts[idx0]
            if want_charts[idx0] is not None
            else (1 if aff_sc == "market_charts" else (None if aff_sc in ("experimental_results", "finance_equity", "china_or_world_map") else 0))
        )
        wt = (
            want_tables[idx0]
            if want_tables[idx0] is not None
            else (1 if aff_sc == "comparison_table" else (None if aff_sc in ("experimental_results", "finance_equity") else 0))
        )
        return wc, wt, want_photos[idx0], want_items[idx0]

    def _flag_assign_priority(idx0: int) -> tuple[int, int]:
        _o_c, sc_c = req_pairs[idx0]
        aff_sc = AFFINITY_SCENE_MAP.get(sc_c, sc_c)
        wc, wt, wp, wi = _flag_eff_widgets(idx0, sc_c)
        if sc_c in ("cover", "toc", "section_divider", "closing"):
            tier = 0
        elif (wt or 0) >= 1 or aff_sc == "comparison_table":
            tier = 1
        elif aff_sc == "china_or_world_map":
            tier = 2
        elif (wc or 0) >= 1 or aff_sc == "market_charts":
            tier = 3
        elif (wp or 0) >= 1:
            tier = 4
        elif wc is None and aff_sc in ("experimental_results", "finance_equity"):
            tier = 5
        elif (wi or 0) >= 2:
            tier = 6
        else:
            tier = 7
        return (tier, idx0)

    def _rhythm_delta_at(cand_slide: dict[str, Any], idx0: int) -> float:
        topo = _infer_slide_topology(cand_slide)
        c_it = cand_slide.get("idx_items")
        c_nt = _count_slide_items(cand_slide.get("n_t"))
        c_ch = chart_count(cand_slide)
        c_tb = _count_slide_items(cand_slide.get("tables"))
        delta_r = 0.0
        neighbor_dense = False
        for j_idx, ps_j in placed_by_i.items():
            if ps_j.get("target_scene") in ("cover", "toc", "section_divider", "closing"):
                continue
            is_adj = abs(j_idx - idx0) <= 2
            if is_adj and ps_j.get("topology") == "dense_card_grid":
                neighbor_dense = True
            if c_ch == 0 and c_tb == 0 and ps_j.get("rel") == anchor.get("rel"):
                other_s = anchor_by_p_f.get(int(ps_j.get("orig_p") or 0))
                if other_s and chart_count(other_s) == 0 and _count_slide_items(other_s.get("tables")) == 0:
                    o_it = other_s.get("idx_items")
                    o_nt = _count_slide_items(other_s.get("n_t"))
                    same_cards = (c_it is not None and o_it is not None and int(c_it) >= 2 and int(c_it) == int(o_it))
                    close_nt = abs(c_nt - o_nt) <= 1
                    if same_cards and close_nt:
                        delta_r = min(delta_r, -12.0 if is_adj else -5.0)
                    elif is_adj and close_nt and str(cand_slide.get("scene") or "") == str(other_s.get("scene") or ""):
                        delta_r = min(delta_r, -7.0)
        if neighbor_dense:
            if topo == "dense_card_grid":
                delta_r -= 15.0
            elif topo in ("visual_showcase", "compact_focus", "single_chart"):
                delta_r += 7.0
        return delta_r

    for _idx0 in sorted(range(len(req_pairs)), key=_flag_assign_priority):
        _raw_idx = _idx0 + 1
        orig_sc, sc = req_pairs[_idx0]
        out_idx = _raw_idx
        # 1-based index of the caller's requested page this slide stands for (scene_gaps / outline page map).
        req_idx = (req_src[_idx0] + 1) if req_src[_idx0] is not None else _raw_idx
        if sc == "section_divider":
            div_ord = div_ord_by_i.get(_idx0, 1)
            if canon_divider_slide is not None:
                div_aff = _slide_matches_scene(canon_divider_slide, "section_divider") or float(canon_divider_slide.get("cool_score", 68.0))
                chosen_topo = _infer_slide_topology(canon_divider_slide)
                div_warns = _slide_warnings(canon_divider_slide)
                if n_dividers_req >= 2:
                    div_warns = list(div_warns) + [f"章节过渡页同版克隆复用 (P{canon_divider_slide['p']})"]
                placed_by_i[_idx0] = {
                    "out_slide": out_idx,
                    "target_scene": sc,
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, orig_sc)),
                    "topology": chosen_topo,
                    "source_role": "anchor",
                    "divider_ordinal": div_ord,
                    "deck_name": anchor["name"],
                    "rel": anchor["rel"],
                    "color_family": anchor["color_family"],
                    "orig_p": int(canon_divider_slide["p"]),
                    "orig_scene": canon_divider_slide["scene"],
                    "affinity": round(div_aff, 1),
                    "hdr": canon_divider_slide.get("hdr", ""),
                    "n_t": canon_divider_slide.get("n_t", 0),
                    "charts": len(canon_divider_slide.get("charts", [])),
                    "tables": len(canon_divider_slide.get("tables", [])),
                    "capsule_path": None,
                    "deck_vault_path": (deck_slim_lookup.get(anchor["rel"]) or {}).get("vault_path"),
                    "degraded_minimal_divider": False,
                    "warnings": div_warns,
                }
                continue
            if canon_donor_divider is not None:
                da_div, dd_div, ds_div = canon_donor_divider
                donor_decks_used[dd_div["rel"]] = donor_decks_used.get(dd_div["rel"], 0) + 1
                cap_div = cap_lookup.get((dd_div["rel"], int(ds_div["p"])))
                chosen_topo = _infer_slide_topology(ds_div)
                placed_by_i[_idx0] = {
                    "out_slide": out_idx,
                    "target_scene": sc,
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, orig_sc)),
                    "topology": chosen_topo,
                    "source_role": "donor",
                    "divider_ordinal": div_ord,
                    "deck_name": dd_div["name"],
                    "rel": dd_div["rel"],
                    "color_family": dd_div["color_family"],
                    "orig_p": int(ds_div["p"]),
                    "orig_scene": ds_div["scene"],
                    "affinity": round(da_div, 1),
                    "hdr": ds_div.get("hdr", ""),
                    "n_t": ds_div.get("n_t", 0),
                    "charts": len(ds_div.get("charts", [])),
                    "tables": len(ds_div.get("tables", [])),
                    "capsule_path": cap_div.get("vault_path") if cap_div else None,
                    "deck_vault_path": (deck_slim_lookup.get(dd_div["rel"]) or {}).get("vault_path"),
                    "degraded_minimal_divider": False,
                    "warnings": list(_slide_warnings(ds_div)) + [f"主母版无过渡页，已借用同色系模板 {dd_div['name']} P{ds_div['p']}"],
                }
                continue
            scene_gaps.append({"requested_index": req_idx, "scene": sc, "reason": "anchor_has_no_true_divider"})
            continue

        eff_wc, eff_wt, eff_wp, eff_wi = _flag_eff_widgets(_idx0, sc)
        best_a = 0.0
        best_adj_a = -1e9
        best_s = None
        for s in anchor.get("slides", []):
            if s["p"] in used_anchor_p:
                continue
            a = _slide_matches_scene(s, sc)
            if a <= 0.0:
                continue
            adj_a = (
                a
                + _rhythm_delta_at(s, _idx0)
                + count_fit_delta(s, eff_wi)
                + photo_fit_delta(s, eff_wp)
                + widget_fit_delta(
                    s,
                    want_chart=eff_wc,
                    want_table=eff_wt,
                    want_photo=eff_wp,
                    want_items=eff_wi,
                )
            )
            if adj_a > best_adj_a:
                best_adj_a = adj_a
                best_a = a
                best_s = s

        want_native_chart_f = (eff_wc or 0) >= 1 or sc == "market_charts" or (eff_wc is None and sc == "experimental_results")
        want_native_table_f = (eff_wt or 0) >= 1 or sc == "comparison_table"
        missing_charts = want_native_chart_f and (best_s is None or not chart_count(best_s))
        missing_tables = want_native_table_f and (best_s is None or not analyze_slide_tables_meta(best_s.get("tables"), best_s)[1])
        missing_map = sc == "china_or_world_map" and (best_s is None or "china_or_world_map" not in best_s.get("tags", []))
        anchor_lacks_struct_widget = missing_charts or missing_tables or missing_map

        # Anchor-first cohesion: keep anchor slide whenever anchor already satisfies the scene (best_a >= 60.0)
        # and does not lack a required native chart/table/map widget.
        # Skeleton scenes (`toc`, `section_divider`, `closing`) NEVER borrow foreign donors; they synthesize on the same master!
        need_donor = (
            mode == "hybrid"
            and deck_max_donors > 0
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
            donor_cands: list[tuple[float, float, dict[str, Any], dict[str, Any]]] = []
            for dd in bank.get("decks", []):
                if dd["id"] == anchor["id"] or dd.get("blocked") or dd.get("broken"):
                    continue
                if is_unhealthy(dd) or is_catalog_rejected(dd):
                    continue  # held back by measured health / the screened catalog: never a donor either
                if _dirty_flagship_deck_penalty(dd) >= 50.0:
                    continue
                if anchor_stem and _title_stem(dd["name"]) == anchor_stem:
                    continue
                if dd.get("color_family") not in compat_fams:
                    continue
                ok_pol, pol_delta = _donor_passes_polarity_guard(anchor, dd)
                if not ok_pol:
                    continue
                if tuple(round(x) for x in dd.get("size_pt", [0, 0])) != anchor_size:
                    continue
                if dd["rel"] not in donor_decks_used and len(donor_decks_used) >= eff_max_donors:
                    continue
                reuse_bonus = 14.0 if dd["rel"] in donor_decks_used else 0.0
                exact_fam_bonus = 40.0 if dd.get("color_family") == anchor.get("color_family") else 0.0
                donor_dom = _domain_affinity_delta(topic, dd) * 0.6
                for ds in dd.get("slides", []):
                    if _is_instruction_or_help_slide(ds):
                        continue
                    if sc not in ("team_org", "patents_awards") and _is_portrait_or_cert_wall(ds):
                        continue
                    ok_s_pol, _ = _donor_passes_polarity_guard(anchor, dd, ds)
                    if not ok_s_pol:
                        continue
                    if widget_only_rescue:
                        if missing_charts and not chart_count(ds):
                            continue
                        if missing_tables and not analyze_slide_tables_meta(ds.get("tables"), ds)[1]:
                            continue
                        if missing_map and "china_or_world_map" not in ds.get("tags", []):
                            continue
                    da = _slide_matches_scene(ds, sc)
                    if da <= 0.0:
                        continue
                    da_adj = (
                        da
                        + _rhythm_delta_at(ds, _idx0)
                        + count_fit_delta(ds, eff_wi)
                        + photo_fit_delta(ds, eff_wp)
                        + widget_fit_delta(ds, want_chart=eff_wc, want_table=eff_wt, want_photo=eff_wp, want_items=eff_wi)
                    )
                    min_thresh = 60.0 if (best_s is None or best_a < 60.0 or widget_only_rescue) else max(80.0, best_adj_a + 10.0)
                    if da >= 60.0 and da_adj >= min_thresh:
                        if any(ps["rel"] == dd["rel"] and ps["orig_p"] == ds["p"] for ps in placed_by_i.values()):
                            continue
                        has_cap_bonus = 5.0 if (dd["rel"], int(ds["p"])) in cap_lookup else 0.0
                        pen = max(0, ds.get("svg_blip", 0) - 2) * 4.0
                        d_rec_pen = donor_recency_penalty(dd["name"], int(ds["p"]), usage)
                        donor_cands.append((
                            da_adj + reuse_bonus + exact_fam_bonus + has_cap_bonus + donor_dom + pol_delta - pen - d_rec_pen,
                            da,
                            dd,
                            ds,
                        ))
            if donor_cands:
                donor_cands.sort(key=lambda z: -z[0])
                chosen_donor = select_diverse_donor(
                    donor_cands,
                    topic=topic,
                    scene_salt=f"{out_idx}:{sc}",
                    variant=variant,
                    score_window=9.5,
                    max_pool=5,
                )

        if chosen_donor is not None:
            da_raw, dd_win, ds_win = chosen_donor
            donor_decks_used[dd_win["rel"]] = donor_decks_used.get(dd_win["rel"], 0) + 1
            cap_hit = cap_lookup.get((dd_win["rel"], int(ds_win["p"])))
            chosen_topo = _infer_slide_topology(ds_win)
            placed_by_i[_idx0] = {
                "out_slide": out_idx,
                "target_scene": sc,
                "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, orig_sc)),
                "topology": chosen_topo,
                "source_role": "donor",
                "deck_name": dd_win["name"],
                "rel": dd_win["rel"],
                "color_family": dd_win["color_family"],
                "orig_p": int(ds_win["p"]),
                "orig_scene": ds_win["scene"],
                "affinity": round(da_raw, 1),
                "hdr": ds_win.get("hdr", ""),
                "n_t": ds_win.get("n_t", 0),
                "charts": len(ds_win.get("charts", [])),
                "tables": len(ds_win.get("tables", [])),
                "capsule_path": cap_hit.get("vault_path") if cap_hit else None,
                "deck_vault_path": (deck_slim_lookup.get(dd_win["rel"]) or {}).get("vault_path"),
                "warnings": _slide_warnings(ds_win),
            }
        elif best_s is not None:
            used_anchor_p.add(int(best_s["p"]))
            anchor_reuse_counts[int(best_s["p"])] = anchor_reuse_counts.get(int(best_s["p"]), 0) + 1
            chosen_topo = _infer_slide_topology(best_s)
            placed_by_i[_idx0] = {
                "out_slide": out_idx,
                "target_scene": sc,
                "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, orig_sc)),
                "topology": chosen_topo,
                "source_role": "anchor",
                "deck_name": anchor["name"],
                "rel": anchor["rel"],
                "color_family": anchor["color_family"],
                "orig_p": int(best_s["p"]),
                "orig_scene": best_s["scene"],
                "affinity": round(best_a, 1),
                "hdr": best_s.get("hdr", ""),
                "n_t": best_s.get("n_t", 0),
                "charts": len(best_s.get("charts", [])),
                "tables": len(best_s.get("tables", [])),
                "capsule_path": None,
                "deck_vault_path": (deck_slim_lookup.get(anchor["rel"]) or {}).get("vault_path"),
                "warnings": _slide_warnings(best_s),
            }
        elif sc in ("toc", "closing"):
            if sc == "toc" and has_navbar_lock and deck_max_donors <= 0 and len(req_pairs) > 2:
                if "omitted_unsupported_toc" not in sequence_repairs:
                    sequence_repairs.append("omitted_unsupported_toc")
                scene_gaps.append({"requested_index": req_idx, "scene": sc, "reason": "navbar_deck_has_no_toc"})
                continue
            borrowed_skel = _pick_compatible_real_skeleton_donor(sc)
            if borrowed_skel is not None:
                da_sk, dd_sk, ds_sk = borrowed_skel
                donor_decks_used[dd_sk["rel"]] = donor_decks_used.get(dd_sk["rel"], 0) + 1
                cap_sk = cap_lookup.get((dd_sk["rel"], int(ds_sk["p"])))
                chosen_topo = _infer_slide_topology(ds_sk)
                placed_by_i[_idx0] = {
                    "out_slide": out_idx,
                    "target_scene": sc,
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, orig_sc)),
                    "topology": chosen_topo,
                    "source_role": "donor",
                    "deck_name": dd_sk["name"],
                    "rel": dd_sk["rel"],
                    "color_family": dd_sk["color_family"],
                    "orig_p": int(ds_sk["p"]),
                    "orig_scene": ds_sk["scene"],
                    "affinity": round(da_sk, 1),
                    "hdr": ds_sk.get("hdr", ""),
                    "n_t": ds_sk.get("n_t", 0),
                    "charts": len(ds_sk.get("charts", [])),
                    "tables": len(ds_sk.get("tables", [])),
                    "capsule_path": cap_sk.get("vault_path") if cap_sk else None,
                    "deck_vault_path": (deck_slim_lookup.get(dd_sk["rel"]) or {}).get("vault_path"),
                    "warnings": list(_slide_warnings(ds_sk)) + [f"主母版无独立{SCENE_LABELS_ZH.get(sc, sc)}，已借用同色系模板 {dd_sk['name']} P{ds_sk['p']}"],
                }
                continue
            synth_base = _pick_anchor_synth_base_slide(anchor, used_anchor_p)
            if sc == "toc":
                placed_by_i[_idx0] = {
                    "out_slide": out_idx,
                    "target_scene": "toc",
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH["toc"]),
                    "topology": "compact_focus",
                    "source_role": "anchor_synth",
                    "synth_scene": "toc",
                    "toc_chapters": toc_chapters_target,
                    "deck_name": anchor["name"],
                    "rel": anchor["rel"],
                    "color_family": anchor["color_family"],
                    "orig_p": int(synth_base["p"]),
                    "orig_scene": "toc",
                    "affinity": 88.0,
                    "hdr": "汇报目录 CONTENTS",
                    "n_t": 2 + toc_chapters_target * 2,
                    "charts": 0,
                    "tables": 0,
                    "capsule_path": None,
                    "deck_vault_path": (deck_slim_lookup.get(anchor["rel"]) or {}).get("vault_path"),
                    "warnings": [f"离线单模板无目录页，已基于P{synth_base['p']}兜底合成目录页"],
                }
            else:
                placed_by_i[_idx0] = {
                    "out_slide": out_idx,
                    "target_scene": "closing",
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH["closing"]),
                    "topology": "compact_focus",
                    "source_role": "anchor_synth",
                    "synth_scene": "closing",
                    "deck_name": anchor["name"],
                    "rel": anchor["rel"],
                    "color_family": anchor["color_family"],
                    "orig_p": int(synth_base["p"]),
                    "orig_scene": "closing",
                    "affinity": 88.0,
                    "hdr": "感谢聆听 敬请指正",
                    "n_t": 2,
                    "charts": 0,
                    "tables": 0,
                    "capsule_path": None,
                    "deck_vault_path": (deck_slim_lookup.get(anchor["rel"]) or {}).get("vault_path"),
                    "warnings": [f"离线单模板无致谢页，已基于P{synth_base['p']}兜底合成封底页"],
                }
        else:
            is_card_comp_fb = False

            def _fb_score(z: dict[str, Any]) -> float:
                return (
                    float(z.get("cool_score", 0.0))
                    + _rhythm_delta_at(z, _idx0)
                    + count_fit_delta(z, eff_wi)
                    + photo_fit_delta(z, eff_wp)
                    + widget_fit_delta(z, want_chart=eff_wc, want_table=eff_wt, want_photo=eff_wp, want_items=eff_wi)
                )

            if sc == "comparison_table":
                # v0.6.1: no 2-10 column native table left -> a parallel comparison-card page of the same master.
                card_scored = [
                    (score_card_comparison_fallback(s, mode="flagship_3d"), s)
                    for s in anchor.get("slides", [])
                    if s["p"] not in used_anchor_p
                    and effective_slide_scene(s) not in ("cover", "closing", "toc", "section_divider")
                ]
                card_scored = [(sc_v, s) for sc_v, s in card_scored if sc_v > -1e8]
                if card_scored:
                    card_scored.sort(key=lambda item: -(item[0] + _rhythm_delta_at(item[1], _idx0)))
                    rem = [s for _, s in card_scored]
                    is_card_comp_fb = True
                else:
                    rem = [
                        s
                        for s in anchor.get("slides", [])
                        if s["p"] not in used_anchor_p
                        and int(s.get("p", 0)) != 1
                        and not _is_instruction_or_help_slide(s)
                        and s.get("scene") not in ("cover", "closing", "section_divider", "toc")
                        and effective_slide_scene(s) not in ("cover", "closing", "section_divider", "toc")
                        and not _is_portrait_or_cert_wall(s)
                        and not analyze_slide_tables_meta(s.get("tables"), s)[2]
                    ]
                    rem.sort(key=lambda z: -_fb_score(z))
                    is_card_comp_fb = True
            else:
                rem = [
                    s
                    for s in anchor.get("slides", [])
                    if s["p"] not in used_anchor_p
                    and not _is_instruction_or_help_slide(s)
                    and slide_meta_satisfies_scene(s, sc, mode="flagship_3d")
                    and not (sc not in ("team_org", "patents_awards") and _is_portrait_or_cert_wall(s))
                    and not (sc != "china_or_world_map" and effective_slide_scene(s) == "china_or_world_map")
                    # A content page never consumes the deck's thanks / TOC / divider page (the closing would then
                    # be synthesized); with no content page left, the anchor's own content layout is re-used below.
                    and (sc == "cover" or effective_slide_scene(s) not in ("closing", "toc", "section_divider"))
                ]
                # A chart scene on an anchor that has chart pages takes a page with a real chart container; with
                # none left unused, the re-use step below brings back one of its chart layouts instead of a bare
                # text page (the chart data would have nowhere to go). On an anchor without any chart page the
                # v0.6.1 fallback order applies (table pages, then pages with <= 2 photos).
                reuse_widget_first = want_native_chart_f and any(
                    chart_count(z) for z in anchor.get("slides", [])
                    if int(z.get("p", 0) or 0) != 1 and not _is_instruction_or_help_slide(z)
                )
                if reuse_widget_first:
                    rem = [z for z in rem if chart_count(z)]
                if not rem and sc != "cover" and not reuse_widget_first:
                    rem = [
                        s
                        for s in anchor.get("slides", [])
                        if s["p"] not in used_anchor_p
                        and int(s.get("p", 0)) != 1
                        and not _is_instruction_or_help_slide(s)
                        and s.get("scene") not in ("cover", "closing", "section_divider", "toc")
                        and effective_slide_scene(s) not in ("cover", "closing", "toc", "section_divider")
                        and int(s.get("n_t", 0)) >= 4
                        and not (sc not in ("team_org", "patents_awards") and _is_portrait_or_cert_wall(s))
                        and not any(is_resume_or_portrait_slide_meta(s))
                    ]
                    if want_native_chart_f:
                        # Avoid 4+ photo story walls when falling back on a 0-chart anchor
                        rem.sort(
                            key=lambda z: (
                                0 if _count_slide_items(z.get("tables")) >= 1 else 1,
                                0 if _count_slide_items(z.get("pic")) <= 2 else 1,
                                -_fb_score(z),
                            )
                        )
                    else:
                        rem.sort(key=lambda z: -_fb_score(z))
                elif rem:
                    rem.sort(key=lambda z: (-chart_count(z) if reuse_widget_first else 0, -_fb_score(z)))
                if not rem and not reuse_widget_first:
                    # Single-master anchor ran out of fitting pages: an unused clean content page rather than the cover
                    rem = [
                        s
                        for s in anchor.get("slides", [])
                        if s["p"] not in used_anchor_p
                        and not _is_instruction_or_help_slide(s)
                        and (int(s.get("p", 0)) == 1 if sc == "cover" else int(s.get("p", 0)) != 1)
                        and (sc == "cover" or effective_slide_scene(s) not in ("closing", "toc", "section_divider"))
                    ]
                    rem.sort(key=lambda z: -_fb_score(z))
            if not rem:
                # Anchor pages exhausted: re-use one of the anchor's own layouts (best structural fit, least re-used
                # first) rather than dropping the slide or mixing in another template.
                rem = [
                    s
                    for s in reuse_anchor_layout_candidates(
                        anchor.get("slides", []),
                        sc,
                        mode="flagship_3d",
                        reuse_counts=anchor_reuse_counts,
                        is_help=_is_instruction_or_help_slide,
                    )
                    if sc in ("team_org", "patents_awards") or not _is_portrait_or_cert_wall(s)
                ]
            if not rem and sc != "cover":
                rem = [
                    s
                    for s in anchor.get("slides", [])
                    if int(s.get("p", 0)) != 1
                    and not _is_instruction_or_help_slide(s)
                    and s.get("scene") not in ("cover", "closing", "toc", "section_divider")
                    and not _is_portrait_or_cert_wall(s)
                ]
                rem.sort(key=lambda z: (anchor_reuse_counts.get(int(z.get("p", 0) or 0), 0), -_fb_score(z)))
            if rem:
                fb = rem[0]
                anchor_reuse_counts[int(fb["p"])] = anchor_reuse_counts.get(int(fb["p"]), 0) + 1
                if int(fb["p"]) != 1 or sc == "cover":
                    used_anchor_p.add(int(fb["p"]))
                chosen_topo = _infer_slide_topology(fb)
                fb_warns = list(_slide_warnings(fb))
                if is_card_comp_fb and not fb.get("tables"):
                    fb_warns.append("主母版无2-10列原生表格，已选用双栏/并列对比卡片页（无<a:tbl>）")
                placed_by_i[_idx0] = {
                    "out_slide": out_idx,
                    "target_scene": sc,
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, orig_sc)),
                    "topology": chosen_topo,
                    "source_role": "anchor_adapt",
                    "deck_name": anchor["name"],
                    "rel": anchor["rel"],
                    "color_family": anchor["color_family"],
                    "orig_p": int(fb["p"]),
                    "orig_scene": fb["scene"],
                    "affinity": round(float(fb.get("cool_score", 60.0)), 1),
                    "hdr": fb.get("hdr", ""),
                    "n_t": fb.get("n_t", 0),
                    "charts": len(fb.get("charts", [])),
                    "tables": len(fb.get("tables", [])),
                    "capsule_path": None,
                    "deck_vault_path": (deck_slim_lookup.get(anchor["rel"]) or {}).get("vault_path"),
                    "card_comparison_fallback": bool(is_card_comp_fb and not fb.get("tables")),
                    "warnings": fb_warns,
                }
            else:
                scene_gaps.append({"requested_index": req_idx, "scene": sc, "reason": "anchor_has_no_fitting_page"})

    scene_gaps.sort(key=lambda g: int(g.get("requested_index") or 0))
    plan_slides = [placed_by_i[i] for i in range(len(req_pairs)) if i in placed_by_i]
    for pos, ps in enumerate(plan_slides, start=1):
        ps["out_slide"] = pos

    if record_usage:
        donor_used_pairs = [
            (str(ps["deck_name"]), int(ps["orig_p"]))
            for ps in plan_slides
            if ps.get("source_role") == "donor"
        ]
        record_plan_usage(anchor["name"], donor_used_pairs, cache_dir=cache_dir)

    anchor_entry = deck_slim_lookup.get(anchor["rel"]) or {}
    anc_clean_sc, anc_restraint_sc, _ = compute_flagship_restraint_and_cleanliness(anchor, anchor_query=anchor_query)
    synth_slide_nums = [int(ps["out_slide"]) for ps in plan_slides if ps.get("source_role") == "anchor_synth"]
    return {
        "mode": "flagship_3d",
        "topic": topic,
        "resolved_style": resolved_style,
        "style_zh": STYLE_LABELS_ZH.get(resolved_style, resolved_style),
        "font_profile": STYLE_FONT_PROFILES.get(resolved_style, STYLE_FONT_PROFILES["neon_blue"]),
        "cleanliness_score": anc_clean_sc,
        "restraint_score": anc_restraint_sc,
        "sequence_repairs": sequence_repairs,
        "anchor_deck": {
            "name": anchor["name"],
            "rel": anchor["rel"],
            "color_family": anchor["color_family"],
            "vault_path": anchor_entry.get("vault_path"),
            "size_pt": anchor["size_pt"],
            "n_slides": anchor.get("n_slides", len(anchor.get("slides", []))),
            "total_charts": anchor.get("total_charts", 0),
            "total_tables": anchor.get("total_tables", 0),
            "deck_cool_score": anchor["deck_cool_score"],
            "cover_editable": anchor["cover_editable"],
            "cleanliness_score": anc_clean_sc,
            "restraint_score": anc_restraint_sc,
            "sequence_repairs": sequence_repairs,
            "synthesized_slides": synth_slide_nums,
            "single_master_locked": deck_max_donors == 0 and not any(ps.get("source_role") == "donor" for ps in plan_slides),
            "navbar_locked": has_navbar_lock,
            "has_true_section_divider": any(_is_real_divider_page(s, mode="flagship_3d") for s in anchor_usable_slides),
            **health_fields(anchor),
            **({"catalog": cat} if (cat := catalog_fields(anchor)) else {}),
        },
        "assembly_policy": {
            **assembly_policy_summary(plan_slides, max_donors=deck_max_donors, requested=len(raw_input_scenes)),
            "scene_gaps": sorted(scene_gaps, key=lambda g: int(g.get("requested_index") or 0)),
        },
        "slides": plan_slides,
    }


def recommend_flagship_catalog(
    topic: str,
    *,
    style: str = "auto",
    top_k: int = 10,
    prefer_dark: bool = True,
    bank: dict[str, Any] | None = None,
    cache_dir: Path | None = None,
    include_unhealthy: bool = False,
) -> dict[str, Any]:
    """Return stratified, cross-style, non-repeating candidate anchor decks across all 170 templates.

    Each candidate carries its v0.6.1 cleanliness / restraint scores, its template health (``health`` 0-100 or
    None, ``health_source`` measured / unmeasured, ``health_reasons``) and its screened catalog labels (code,
    verdict, look, topics, one_line, structure, best_pages). Blocked templates are left out; so are templates
    measured below ``HEALTH_FLOOR`` and templates the catalog screened out (淘汰) unless `include_unhealthy` is set.
    When a clean pool exists, decks below the v0.6.1 cleanliness gate are left out too.
    """
    bank = bank or load_cool_bank(cache_dir)
    apply_chapter_geometry(bank, cache_dir)
    usage = load_recent_usage(cache_dir)
    is_auto = not style or style == "auto"
    primary_style = infer_flagship_style(topic, style_hint=style, prefer_dark=prefer_dark)

    def _catalog_eligible(d: dict[str, Any]) -> bool:
        if d.get("blocked") or d.get("broken"):
            return False
        return include_unhealthy or not (is_unhealthy(d) or is_catalog_rejected(d))

    # Only decks that may be listed at all count toward the clean pool (a screened-out clean deck must not
    # hide the eligible ones).
    has_clean_pool = any(
        compute_flagship_restraint_and_cleanliness(d)[0] >= 50.0 and _dirty_flagship_deck_penalty(d) < 50.0
        for d in bank.get("decks", [])
        if _catalog_eligible(d) and (is_auto or str(d.get("color_family") or "neon_blue") == primary_style)
    )

    buckets: dict[str, list[tuple[float, bool, dict[str, Any], float, float]]] = {}
    held_rejected = 0
    for d in bank.get("decks", []):
        if d.get("blocked") or d.get("broken") or (not include_unhealthy and is_unhealthy(d)):
            continue
        if not include_unhealthy and is_catalog_rejected(d):
            held_rejected += 1
            continue
        eff_pol = _effective_deck_polarity(d)
        if eff_pol == "mixed_light":
            continue
        fam = str(d.get("color_family") or "neon_blue")
        if not is_auto and fam != primary_style:
            continue
        dom = _domain_affinity_delta(topic, d)
        if dom <= -18.0:
            continue
        low_rel = (d.get("rel", "") + d.get("name", "")).lower()
        if dom <= 0.0 and any(b in low_rel for b in ("非遗", "陶瓷", "古籍", "刺绣", "本草", "茶", "敦煌", "乡遇", "瓷都")):
            continue
        clean_sc, restraint_sc, poison_pen = compute_flagship_restraint_and_cleanliness(d)
        if has_clean_pool and (clean_sc < 50.0 or _dirty_flagship_deck_penalty(d) >= 50.0):
            continue
        usable_cat_n = sum(1 for s in d.get("slides", []) if not _is_instruction_or_help_slide(s))
        if usable_cat_n < 10:
            poison_pen += 28.0
        cov_b = 6.0 if d.get("cover_editable") else 0.0
        rec_pen = anchor_recency_penalty(d.get("name", ""), usage)
        fam_b = 4.5 if fam == primary_style else 0.0
        # Topic-seeded variety, capped at 4 points so it cannot outweigh real (cleanliness / topic) differences.
        jitter = (topic_hash_int(topic, str(d.get("name", ""))) % 40) / 10.0
        topic_b = catalog_topic_delta(topic, d)
        aesth_b = (clean_sc - 70.0) * 0.60 + (restraint_sc - 65.0) * 0.30
        sc = round(
            min(float(d.get("deck_cool_score", 0.0)), 115.0) * 0.35
            + fam_b + cov_b + dom + aesth_b + topic_b + jitter - poison_pen - rec_pen,
            1,
        )
        b_key = f"{fam}:{eff_pol}"
        buckets.setdefault(b_key, []).append((sc, rec_pen > 0, d, clean_sc, restraint_sc))

    for b_list in buckets.values():
        b_list.sort(key=lambda x: -x[0])

    # Rotate bucket order by topic hash so variant=0 naturally spans all styles across runs
    bucket_keys = sorted(buckets.keys(), key=lambda k: (0 if k.startswith(primary_style) else 1, topic_hash_int(topic, f"bkt:{k}")))
    if is_auto and len(bucket_keys) > 1:
        rot = topic_hash_int(topic, "bkt_rot") % min(4, len(bucket_keys))
        bucket_keys = bucket_keys[rot:] + bucket_keys[:rot]

    seen_stems: set[str] = set()
    picked: list[dict[str, Any]] = []
    round_idx = 0
    while len(picked) < top_k:
        added_in_round = False
        for bk in bucket_keys:
            b_list = buckets[bk]
            while round_idx < len(b_list):
                sc, was_recent, d, clean_sc, restraint_sc = b_list[round_idx]
                st = normalize_deck_stem(d.get("name", ""))
                if st in seen_stems:
                    b_list.pop(round_idx)
                    continue
                seen_stems.add(st)
                picked.append({
                    "variant": len(picked),
                    "anchor_query": d["name"],
                    "color_family": d["color_family"],
                    "polarity": _effective_deck_polarity(d),
                    "style_zh": STYLE_LABELS_ZH.get(d["color_family"], d["color_family"]),
                    "score": sc,
                    "cleanliness_score": clean_sc,
                    "restraint_score": restraint_sc,
                    "recently_used": was_recent,
                    "slides_total": d.get("n_slides", 0),
                    "charts": d.get("total_charts", 0),
                    "tables": d.get("total_tables", 0),
                    "scenes_available": sorted((d.get("scene_counts") or {}).keys()),
                    **health_fields(d),
                    **catalog_fields(d),
                })
                added_in_round = True
                break
            if len(picked) >= top_k:
                break
        if not added_in_round:
            break
        round_idx += 1

    return {
        "mode": "flagship_3d",
        "topic": topic,
        "recommended_style": primary_style,
        "available_scenes": list(SCENE_LABELS_ZH.keys()),
        "candidates": picked,
        "screened_out": held_rejected,
        "how_to_pick": "按 topics 和 one_line 挑主题相近的；要目录/过渡页就看 structure；"
                       "选中后 assemble --anchor-query \"<anchor_query 或 code>\"",
    }


def materialize_flagship_plan(
    plan: dict[str, Any],
    *,
    cache_dir: Path | None = None,
) -> dict[str, Any]:
    """Download needed Anchor deck & Donor 1-slide capsules from ModelScope vault and return an assembly recipe."""
    root = _resolve_ms_root(cache_dir)
    vault = MSCoolVault(cache_dir=root)
    anchor_vp = plan["anchor_deck"].get("vault_path")
    if not anchor_vp:
        man = load_cool_manifest(root)
        hit = next((d for d in man.get("decks", []) if d.get("orig_rel") == plan["anchor_deck"]["rel"]), None)
        if not hit:
            raise FileNotFoundError(f"Anchor deck missing from ModelScope manifest: {plan['anchor_deck']['rel']}")
        anchor_vp = hit["vault_path"]

    anchor_local = vault.fetch_file(anchor_vp, timeout=240)
    seq: list[dict[str, Any]] = []
    for item in plan["slides"]:
        role = item.get("source_role", "anchor")
        if role in ("anchor", "anchor_adapt", "anchor_synth"):
            seq_entry: dict[str, Any] = {
                "src": str(anchor_local),
                "slide": int(item["orig_p"]),
                "orig_p": int(item["orig_p"]),
                "source_role": role,
                "target_scene": item["target_scene"],
                "color_family": item.get("color_family"),
                "degraded_minimal_divider": bool(item.get("degraded_minimal_divider")),
                "card_comparison_fallback": bool(item.get("card_comparison_fallback")),
                "note": f"S{item['out_slide']:02d} {item['target_scene']}",
            }
            if item.get("toc_chapters") is not None:
                seq_entry["toc_chapters"] = int(item["toc_chapters"])
            if item.get("divider_ordinal") is not None:
                seq_entry["divider_ordinal"] = int(item["divider_ordinal"])
            if plan.get("font_profile"):
                seq_entry["font_profile"] = dict(plan["font_profile"])
            seq.append(seq_entry)
        elif item.get("capsule_path"):
            cap_local = vault.fetch_file(item["capsule_path"], timeout=120)
            seq.append({
                "src": str(cap_local),
                "slide": 1,
                "orig_p": int(item["orig_p"]),
                "source_role": "donor",
                "target_scene": item["target_scene"],
                "color_family": item.get("color_family"),
                "note": f"S{item['out_slide']:02d} {item['target_scene']} ({item['deck_name']} P{item['orig_p']})",
            })
        elif item.get("deck_vault_path"):
            d_local = vault.fetch_file(item["deck_vault_path"], timeout=240)
            seq.append({
                "src": str(d_local),
                "slide": int(item["orig_p"]),
                "orig_p": int(item["orig_p"]),
                "source_role": "donor",
                "target_scene": item["target_scene"],
                "color_family": item.get("color_family"),
                "note": f"S{item['out_slide']:02d} {item['target_scene']} ({item['deck_name']} P{item['orig_p']})",
            })
        else:
            raise FileNotFoundError(f"Donor slide missing capsule and deck path: {item}")

    return {
        "mode": "flagship_3d",
        "topic": plan["topic"],
        "resolved_style": plan["resolved_style"],
        "font_profile": plan["font_profile"],
        "anchor_pptx": str(anchor_local),
        "anchor_color_family": plan["anchor_deck"].get("color_family"),
        "bg_mode": "donor",
        "strip_timing_audio": True,
        "sequence": seq,
    }

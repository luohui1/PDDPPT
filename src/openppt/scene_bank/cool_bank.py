"""170-deck (3,137-slide / 634-capsule) 3D flagship planner & ModelScope materializer."""
from __future__ import annotations

import io
import json
from pathlib import Path
import posixpath
import re
from typing import Any, Sequence
import zipfile

from lxml import etree as ET
from PIL import Image

from ..design_dna import (
    compute_vertical_domain_mismatch,
    extract_deck_design_dna,
    infer_project_design_profile,
    infer_slide_content_relation,
    layout_signature_similarity,
    native_palette_fit,
    slide_relation_compatibility,
)
from ..ooxml.color_world import _iter_tree_world
from ..ooxml.package import A_NS, P_NS, R_NS
from ..vault.connectors import MSCoolVault
from ..vault.credentials import get_cache_root

_ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
_COVER_QUALITY_CACHE: dict[tuple[str, int, int], dict[str, int]] = {}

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
    "neon_blue": ["neon_blue", "cyan_biotech", "violet_cyber"],
    "cyan_biotech": ["cyan_biotech", "neon_blue"],
    "violet_cyber": ["violet_cyber", "neon_blue"],
    "emerald_cyber": ["emerald_cyber"],
    "black_gold": ["black_gold"],
    "crimson_red": ["crimson_red"],
    "warm_heritage": ["warm_heritage", "black_gold"],
    "cobalt_light": ["cobalt_light"],
    "emerald_fresh": ["emerald_fresh"],
    "warm_consumer": ["warm_consumer", "emerald_fresh", "cobalt_light"],
}

_LIGHT_FLAGSHIP_STYLES: frozenset[str] = frozenset({
    "cobalt_light",
    "emerald_fresh",
    "warm_consumer",
})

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
    "warm_consumer": "浅色暖调消费生活",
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
        "display_ea": "Noto Serif SC Bold",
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
    "warm_consumer": {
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
    "cobalt_light": "cobalt_light",
    "emerald_fresh": "emerald_fresh",
    "warm_consumer": "warm_consumer",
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


def infer_flagship_style(
    topic: str,
    style_hint: str | None = "auto",
    prefer_dark: bool | None = True,
    brief_text: str = "",
) -> str:
    if style_hint and style_hint != "auto":
        hint_key = style_hint.strip()
        if hint_key in _MAP_PALETTE_TO_STYLE:
            return _MAP_PALETTE_TO_STYLE[hint_key]
        if hint_key in STYLE_LABELS_ZH:
            return hint_key

    combined = f"{topic or ''} {brief_text or ''}".strip()
    t = combined.lower()
    if any(k in t for k in ("红旅", "红色", "党建", "筑梦", "志愿", "公益", "扶贫", "助残", "急救", "尊严")):
        return "crimson_red"

    profile = infer_project_design_profile(
        topic,
        brief_text=brief_text,
        mode_hint="flagship_3d",
        prefer_dark=None,
    )
    if profile["archetype"] == "cultural_heritage" or any(
        k in t for k in ("非遗", "古籍", "古建", "文创", "陶瓷", "瓷", "漆器", "茶", "戏曲", "国潮", "汉服", "中药", "本草", "敦煌", "文旅")
    ):
        return "warm_heritage"

    # Explicit light override from caller
    if prefer_dark is False:
        light_prof = infer_project_design_profile(
            topic,
            brief_text=brief_text,
            mode_hint="flagship_3d",
            prefer_dark=False,
        )
        cand = light_prof["primary_style"]
        if cand in _LIGHT_FLAGSHIP_STYLES:
            return cand
        if any(k in t for k in ("绿", "低碳", "双碳", "氢能", "碳中和", "环保", "净水", "生态", "农", "植保", "光伏", "风电")):
            return "emerald_fresh"
        return "cobalt_light"

    # Distinguish caller default prefer_dark=True from explicit dark/cyber/industrial intent
    arch = profile["archetype"]
    if arch in ("software_saas", "consumer_hardware"):
        explicit_dark = profile["dark_requested"] or any(
            k in t for k in ("网络安全", "攻防", "暗黑", "暗色", "深色", "赛博", "黑金", "霓虹")
        )
        if not explicit_dark:
            cand = profile["primary_style"]
            return cand if cand in STYLE_LABELS_ZH else ("cobalt_light" if arch == "software_saas" else "warm_consumer")
        return "violet_cyber" if any(k in t for k in ("量子", "星空", "星际")) else "neon_blue"

    if arch == "industrial_deeptech":
        if profile["light_requested"] and not profile["dark_requested"]:
            return "emerald_fresh" if any(k in t for k in ("绿", "低碳", "生态", "环保")) else "cobalt_light"
        cand = profile["primary_style"]
        return cand if cand in STYLE_LABELS_ZH else "neon_blue"

    if arch == "scientific_research":
        if any(k in t for k in ("生物", "基因", "医疗", "蛋白", "细胞", "海洋")):
            return "cyan_biotech"
        return "neon_blue"

    if profile["light_requested"] and not profile["dark_requested"]:
        return "cobalt_light"
    return "neon_blue"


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
    t_low = t.lower()
    ident = f"{deck.get('name', '')} {deck.get('rel', '')}"

    narrow_domain_groups: tuple[tuple[tuple[str, ...], tuple[str, ...]], ...] = (
        (("藻", "蓝藻", "太湖", "净水", "污水", "垃圾", "海底"), ("藻", "蓝藻", "太湖", "净水", "污水", "垃圾", "水处理", "环保", "海洋", "海底")),
        (("矿", "煤"), ("矿", "煤")),
        (("牙", "口腔"), ("牙", "口腔")),
        (("养老", "颐康", "康养"), ("养老", "颐康", "康养", "老年")),
        (("农", "茶", "植保", "海带", "菌"), ("农", "粮", "田", "茶", "果", "林", "植保", "乡村", "种业", "海带", "菌")),
        (("古籍", "非遗"), ("古籍", "非遗", "文物", "文化", "历史")),
        (("中医", "良药", "丹参"), ("中医", "中药", "丹参", "本草")),
    )
    for deck_kws, topic_kws in narrow_domain_groups:
        if any(k in ident for k in deck_kws) and not any(k in t for k in topic_kws):
            delta -= 25.0
            break

    slides = deck.get("slides") or []
    if slides:
        s0 = slides[0]
        sc_big = int(s0.get("sc_big", 0) or 0)
        hdr = str(s0.get("hdr") or "").strip()
        toks = [tok for tok in hdr.split() if tok]
        one_char_only = bool(toks) and len(toks) <= 3 and all(len(tok) == 1 for tok in toks)
        if (1 <= sc_big <= 3) or one_char_only:
            delta -= 10.0

    corpus = f"{deck.get('name', '')} {' '.join(str(s.get('hdr', '')) for s in slides)}".lower()
    kw_pool = (
        "机器", "具身", "巡检", "抓取", "导航", "双臂", "工业", "智能", "无人",
        "感知", "视觉", "控制", "通信", "卫星", "芯片", "算力", "激光", "雷达",
        "冷链", "温控", "医疗", "医药", "疫苗", "物联网", "cloud", "云",
        "平台", "监测", "预警", "数字", "数据", "软件", "应用", "系统", "健康",
        "宠物", "穿戴", "家居", "设备", "产品", "ai", "agent", "驱动", "模型",
    )
    hits = sum(1 for kw in kw_pool if kw in t_low and kw in corpus)
    delta += min(16.0, hits * 4.0)
    if any(k in t_low for k in ("冷链", "温控", "物联网", "云", "平台", "预警", "监测")):
        if any(k in ident.lower() for k in ("智", "云", "网", "数", "医疗", "生物")):
            delta += 4.0

    # Symmetric cross-domain vertical photo mismatch check via Design DNA
    vert_mismatch = compute_vertical_domain_mismatch(t, deck)
    if vert_mismatch > 0.0:
        delta -= round(vert_mismatch * 20.0, 2)
    return delta


def _backdrop_photo_penalty(
    slide: dict[str, Any],
    target_scene: str,
    project_profile: dict[str, Any] | None = None,
) -> float:
    """Penalize heavy unreplaceable backdrop photo walls and portrait dumps."""
    if target_scene not in ("team_org", "patents_awards") and _is_portrait_or_cert_wall(slide):
        return 40.0
    ph_ratio = float(slide.get("ph_ratio") or 0.0)
    pic_cnt = int(slide.get("pic") or 0)
    vec_cnt = int(slide.get("vec") or 0)
    has_bg_photo = bool(slide.get("has_backdrop_photo") or slide.get("backdrop_photo"))
    pen = 0.0
    if has_bg_photo or ph_ratio >= 0.45:
        pen += 14.0
    elif pic_cnt >= 6 and vec_cnt <= 14 and target_scene not in ("case_impact", "china_or_world_map"):
        pen += 10.0
    if project_profile and project_profile.get("archetype") in ("software_saas", "consumer_hardware"):
        if target_scene in ("market_charts", "comparison_table", "tech_architecture", "process_workflow") and pen > 0:
            pen += 6.0
    return pen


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
    if target_scene not in ("team_org", "patents_awards") and _is_portrait_or_cert_wall(slide):
        return 0.0
    sc = slide.get("scene", "")
    tags = set(slide.get("tags", []))
    base = float(slide.get("cool_score", 50.0))

    if target_scene == "cover":
        return (base + 30.0) if int(slide.get("p", 0)) == 1 else 0.0
    if target_scene == "closing":
        return (base + 30.0) if sc == "closing" else 0.0
    if target_scene == "toc":
        return (base + 25.0) if sc == "toc" else 0.0
    if target_scene == "comparison_table":
        if slide.get("tables"):
            clean_bonus = 24.0 if any(not tb.get("merged") for tb in slide["tables"]) else 10.0
            scene_bonus = 18.0 if sc == "comparison_table" else 6.0
            return base + clean_bonus + scene_bonus
        return (base + 12.0) if sc == "comparison_table" else 0.0
    if target_scene == "china_or_world_map":
        if "china_or_world_map" in tags:
            return base + 26.0 + (6.0 if slide.get("charts") else 0.0)
        return 0.0
    if target_scene == "market_charts":
        if sc == "market_charts" and slide.get("charts"):
            return base + 26.0 + min(12.0, len(slide["charts"]) * 4.0)
        if slide.get("charts") and sc not in ("finance_equity",):
            return base + 14.0
        if sc == "market_overview":
            return base + 6.0
        return 0.0
    if target_scene == "finance_equity":
        if sc == "finance_equity":
            return base + 25.0 + (12.0 if slide.get("charts") else 0.0)
        return 0.0
    if target_scene == "experimental_results":
        if slide.get("charts"):
            return base + 22.0 + min(10.0, len(slide["charts"]) * 4.0)
        if sc in ("case_impact", "patents_awards", "market_charts"):
            return base + 14.0
        return 0.0
    if sc == target_scene:
        return base + 24.0
    if target_scene in tags:
        return base + 15.0
    if target_scene == "tech_architecture" and sc in ("general_layout", "process_workflow") and slide.get("n_t", 0) >= 8:
        return base * 0.72
    if target_scene == "process_workflow" and sc in ("tech_architecture", "timeline_roadmap"):
        return base * 0.70
    if target_scene == "pain_points" and sc in ("market_overview", "general_layout") and 6 <= slide.get("n_t", 0) <= 24:
        return base * 0.68
    if target_scene == "business_model" and sc in ("case_impact", "general_layout") and slide.get("n_t", 0) >= 6:
        return base * 0.68
    if target_scene == "timeline_roadmap" and sc == "process_workflow":
        return base * 0.65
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
        w.append("含原模板水印词(rewriter自动清洗)")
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
        res.append(d)
    res.sort(key=lambda x: (-x.get("deck_cool_score", 0.0), -x.get("unique_scenes", 0), -x.get("total_charts", 0)))
    return res[:top_k]


def search_flagship_slides(
    bank: dict[str, Any],
    scene: str,
    style: str | None = None,
    polarity: str | None = None,
    top_k: int = 15,
) -> list[dict[str, Any]]:
    compat = set(COMPATIBLE_FAMILIES.get(style, [style])) if style and style != "all" else None
    hits: list[dict[str, Any]] = []
    for d in bank.get("decks", []):
        if compat and d.get("color_family") not in compat:
            continue
        if polarity and d.get("polarity") != polarity:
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


def _inspect_cached_cover_quality(pptx_path: Path) -> dict[str, int]:
    """Inspect slide 1 (cover) of a cached `.pptx` for editable non-meta slots and raster/vector slogan banners."""
    try:
        st = pptx_path.stat()
    except OSError:
        return {"non_meta_editable_slots": 99, "wide_raster_banners": 0, "wide_custgeom_banners": 0}

    cache_key = (str(pptx_path), st.st_mtime_ns, st.st_size)
    if cache_key in _COVER_QUALITY_CACHE:
        return _COVER_QUALITY_CACHE[cache_key]

    result = {"non_meta_editable_slots": 99, "wide_raster_banners": 0, "wide_custgeom_banners": 0}
    try:
        with zipfile.ZipFile(str(pptx_path), "r") as zf:
            names = set(zf.namelist())
            if "ppt/presentation.xml" not in names or "ppt/_rels/presentation.xml.rels" not in names:
                return result
            pres = ET.fromstring(zf.read("ppt/presentation.xml"))
            rels = ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
            r2t = {
                r.get("Id"): posixpath.normpath(posixpath.join("ppt", r.get("Target", "").lstrip("/")))
                for r in rels
                if r.get("TargetMode") != "External"
            }
            # Fix absolute Targets starting with "/"
            for r in rels:
                tgt_raw = r.get("Target", "")
                if r.get("TargetMode") != "External" and tgt_raw.startswith("/"):
                    r2t[r.get("Id")] = tgt_raw.lstrip("/")

            sz_el = pres.find(f"{{{P_NS}}}sldSz")
            sh = (int(sz_el.get("cy", "6858000")) / 12700.0) if sz_el is not None and (sz_el.get("cy") or "").isdigit() else 540.0
            sld_id = pres.find(f"{{{P_NS}}}sldIdLst/{{{P_NS}}}sldId")
            s1_part = r2t.get(sld_id.get(f"{{{R_NS}}}id") or "", "") if sld_id is not None else ""
            if not s1_part or s1_part not in names:
                return result

            s1_root = ET.fromstring(zf.read(s1_part))
            sp_tree = s1_root.find(f"{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            if sp_tree is None:
                return result

            s1_rels_p = f"{posixpath.dirname(s1_part)}/_rels/{posixpath.basename(s1_part)}.rels"
            r_map: dict[str, str] = {}
            if s1_rels_p in names:
                for rel in ET.fromstring(zf.read(s1_rels_p)):
                    if rel.get("TargetMode") != "External":
                        tgt = rel.get("Target", "")
                        resolved = tgt.lstrip("/") if tgt.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(s1_part), tgt))
                        r_map[rel.get("Id") or ""] = resolved

            non_meta = 0
            wide_raster = 0
            wide_custgeom = 0
            alpha_cache: dict[str, float] = {}
            from ..rewriter.slot_contract import cjk_units

            for ln, el, box in _iter_tree_world(sp_tree):
                x, y, w, h = box
                if ln == "sp":
                    tx_body = el.find(f"{{{P_NS}}}txBody")
                    text = "".join(t.text or "" for t in tx_body.findall(f".//{{{A_NS}}}t")).strip() if tx_body is not None else ""
                    if text:
                        stripped = re.sub(r"\s+", "", text)
                        orig_u = cjk_units(text)
                        is_single_char = len(stripped) == 1 or (bool(re.fullmatch(r"\d{1,2}", stripped)) and orig_u <= 1.2)
                        sizes_pt = [
                            int(rpr.get("sz")) / 100.0
                            for rpr in tx_body.findall(f".//{{{A_NS}}}rPr") + tx_body.findall(f".//{{{A_NS}}}defRPr")
                            if (rpr.get("sz") or "").isdigit()
                        ]
                        pt = max(sizes_pt) if sizes_pt else 12.0
                        is_cover_meta = pt < 14.0 or y >= sh * 0.68
                        if not is_single_char and not is_cover_meta:
                            non_meta += 1
                    else:
                        cg = el.find(f"{{{P_NS}}}spPr/{{{A_NS}}}custGeom")
                        if cg is not None and w >= 200.0 and 18.0 <= h <= 115.0 and 140.0 <= y <= 440.0:
                            seg_cnt = (
                                len(cg.findall(f".//{{{A_NS}}}moveTo"))
                                + len(cg.findall(f".//{{{A_NS}}}lnTo"))
                                + len(cg.findall(f".//{{{A_NS}}}cubicBezTo"))
                            )
                            if seg_cnt >= 15:
                                wide_custgeom += 1
                elif ln == "pic":
                    blip = el.find(f".//{{{A_NS}}}blip")
                    has_svg = blip is not None and blip.find(f".//{{{_ASVG_NS}}}svgBlip") is not None
                    if blip is not None and not has_svg and w >= 260.0 and 24.0 <= h <= 115.0 and 140.0 <= y <= 440.0:
                        mp = r_map.get(blip.get(f"{{{R_NS}}}embed") or "", "")
                        if mp in names:
                            if mp not in alpha_cache:
                                try:
                                    with Image.open(io.BytesIO(zf.read(mp))) as im:
                                        if im.mode in ("RGBA", "LA") or "transparency" in im.info:
                                            rgba = im.convert("RGBA")
                                            thumb = rgba.resize((min(64, max(1, rgba.width)), min(64, max(1, rgba.height))), Image.Resampling.BILINEAR)
                                            pxs = list(thumb.getdata())
                                            alpha_cache[mp] = sum(1 for _, _, _, a in pxs if a < 240) / max(1, len(pxs))
                                        else:
                                            alpha_cache[mp] = 0.0
                                except Exception:
                                    alpha_cache[mp] = 0.0
                            af = alpha_cache[mp]
                            if 0.35 <= af <= 0.99:
                                wide_raster += 1

            result = {
                "non_meta_editable_slots": non_meta,
                "wide_raster_banners": wide_raster,
                "wide_custgeom_banners": wide_custgeom,
            }
    except Exception:
        return result

    _COVER_QUALITY_CACHE[cache_key] = result
    return result


def _score_flagship_deck_candidate(
    d: dict[str, Any],
    *,
    topic: str,
    resolved_style: str,
    project_profile: dict[str, Any],
    compat_fams: Sequence[str],
    req_pairs: Sequence[tuple[str, str]],
    anchor_query: str | None,
    prefer_editable_cover: bool,
    ms_root: Path,
    deck_slim_lookup: dict[str, Any],
) -> tuple[float, int, dict[str, Any]]:
    """Score a flagship deck candidate using Design DNA, scene coverage, and cover quality (no cache bonus)."""
    dna = extract_deck_design_dna(d)
    pref_styles = list(project_profile.get("preferred_styles") or [])
    fam = d.get("color_family")
    if fam == resolved_style:
        fam_bonus = 20.0
    elif len(pref_styles) > 1 and fam == pref_styles[1]:
        fam_bonus = 13.0
    elif fam in compat_fams:
        fam_bonus = 7.0
    else:
        fam_bonus = 0.0

    pref_world = str(project_profile.get("design_world") or "")
    if dna["design_world"] == pref_world:
        world_bonus = 10.0
    elif {dna["design_world"], pref_world} <= {"clean_saas", "warm_consumer"}:
        world_bonus = 3.0
    else:
        world_bonus = -8.0

    harmony_bonus = (float(dna.get("color_harmony_maturity", 0.5)) - 0.5) * 10.0
    cov_bonus = 14.0 if (prefer_editable_cover and d.get("cover_editable")) else 0.0

    sz = d.get("size_pt") or [0.0, 0.0]
    sw, sh = float(sz[0]), float(sz[1])
    if abs(sw - 960.0) <= 4.0 and abs(sh - 540.0) <= 4.0:
        size_bonus = 12.0
    elif sw <= 760.0:
        size_bonus = -8.0
    else:
        size_bonus = 0.0

    m_info = deck_slim_lookup.get(d.get("rel")) or {}
    slim_mb = float(m_info.get("slim_mb", d.get("mb", 60.0)))
    size_pen = 10.0 if slim_mb > 95.0 else (4.0 if slim_mb > 70.0 else 0.0)

    # Check local file ONLY for cover defects (never award a cache bonus)
    cover_quality_pen = 0.0
    cached_vault_p = (ms_root / m_info["vault_path"]) if m_info.get("vault_path") else None
    if cached_vault_p is not None and cached_vault_p.is_file():
        cov_q = _inspect_cached_cover_quality(cached_vault_p)
        if cov_q["non_meta_editable_slots"] <= 1:
            cover_quality_pen += 16.0
        elif cov_q["non_meta_editable_slots"] <= 2:
            cover_quality_pen += 10.0
        if cov_q["wide_raster_banners"] > 0:
            cover_quality_pen += 16.0 * min(2, cov_q["wide_raster_banners"])
        if cov_q["wide_custgeom_banners"] > 0:
            cover_quality_pen += 12.0

    deck_ident = f"{d.get('name', '')} {d.get('rel', '')}"
    poison_pen = 0.0
    if any(p in deck_ident for p in ("04-低碳时代", "D007")):
        aq_low = (anchor_query or "").lower()
        if not any(q in aq_low for q in ("04-低碳时代", "低碳", "d007")):
            poison_pen = 18.0

    used: set[int] = set()
    strong_cov = 0
    for _, canonical_sc in req_pairs:
        best_s = None
        best_a = 0.0
        for s in d.get("slides", []):
            if s["p"] in used:
                continue
            raw_a = _slide_matches_scene(s, canonical_sc)
            if raw_a <= 0.0:
                continue
            rel_a = raw_a + slide_relation_compatibility(s, canonical_sc) * 0.5 - _backdrop_photo_penalty(s, canonical_sc, project_profile) * 0.5
            if rel_a > best_a:
                best_a = rel_a
                best_s = s
        if best_s is not None and best_a >= 72.0:
            used.add(best_s["p"])
            strong_cov += 1

    dom_delta = _domain_affinity_delta(topic, d)
    vert_mismatch = compute_vertical_domain_mismatch(topic, dna)
    slides = d.get("slides") or []
    avg_pics = sum(int(s.get("pic") or 0) for s in slides) / max(1, len(slides))
    photo_risk_pen = vert_mismatch * 32.0
    if project_profile.get("archetype") in ("software_saas", "consumer_hardware"):
        photo_risk_pen += float(dna.get("domain_photo_risk", 0.0)) * 14.0
        if avg_pics >= 8.0:
            photo_risk_pen += min(24.0, (avg_pics - 7.0) * 2.2)

    cov_pts = min(strong_cov, 7) * 6.5 + max(0, strong_cov - 7) * 2.5
    rank_score = (
        d.get("deck_cool_score", 0.0) * 0.65
        + cov_pts
        + fam_bonus
        + world_bonus
        + harmony_bonus
        + cov_bonus
        + size_bonus
        + dom_delta
        - size_pen
        - poison_pen
        - cover_quality_pen
        - photo_risk_pen
    )
    return round(rank_score, 1), strong_cov, dna


def _select_mmr_flagship_anchor(
    band: list[tuple[float, int, dict[str, Any], dict[str, Any]]],
    topic: str,
    project_profile: dict[str, Any],
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Select an anchor within the 12.0-point quality band using MMR layout diversity + media alignment."""
    if len(band) == 1:
        _, _, anchor, anchor_dna = band[0]
        return anchor, anchor_dna

    band_dnas = [item[3] for item in band]
    arch = str(project_profile.get("archetype") or "")
    t_low = (topic or "").lower()

    best_utility = -1e9
    best_pair: tuple[dict[str, Any], dict[str, Any]] = (band[0][2], band[0][3])
    for score, cov, d, dna in band:
        sig = str(dna.get("layout_signature") or "")
        sim_sum = sum(layout_signature_similarity(sig, str(od.get("layout_signature") or "")) for od in band_dnas)
        novelty = max(0.0, 1.0 - sim_sum / max(1, len(band_dnas)))

        slides = d.get("slides") or []
        n_sl = max(1, len(slides))
        avg_pics = sum(int(s.get("pic") or 0) for s in slides) / n_sl
        avg_nt = sum(int(s.get("n_t") or 0) for s in slides) / n_sl
        chart_ratio = min(1.0, float(d.get("total_charts", 0)) / 6.0)
        table_ratio = min(1.0, float(d.get("total_tables", 0)) / 3.0)

        semantic_fit = 0.0
        if arch == "software_saas":
            semantic_fit += 0.35 * table_ratio
            semantic_fit += 0.35 * (1.0 if 4.0 <= avg_nt <= 16.0 else 0.3)
            semantic_fit += 0.30 * max(0.0, 1.0 - float(dna.get("domain_photo_risk", 0.0)))
        elif arch == "consumer_hardware":
            semantic_fit += 0.40 * (1.0 if 1.5 <= avg_pics <= 5.5 else 0.35)
            semantic_fit += 0.35 * max(0.0, 1.0 - float(dna.get("domain_photo_risk", 0.0)))
            semantic_fit += 0.25 * min(1.0, (float(d.get("total_charts", 0)) + float(d.get("total_tables", 0))) / 4.0)
        else:
            semantic_fit += 0.45 * chart_ratio
            semantic_fit += 0.30 * (1.0 if float(d.get("total_effects", 0)) > 0 else 0.4)
            semantic_fit += 0.25 * float(dna.get("color_harmony_maturity", 0.5))

        # Project keyword resonance in headers/title inside the top band
        corpus = f"{d.get('name', '')} {' '.join(str(s.get('hdr', '')) for s in slides[:8])}".lower()
        topic_tokens = [tok for tok in re.findall(r"[a-z0-9]+|[\u4e00-\u9fff]{2,}", t_low) if len(tok) >= 2]
        if topic_tokens:
            tok_hits = sum(1 for tok in topic_tokens[:8] if tok in corpus)
            semantic_fit += min(0.5, tok_hits * 0.15)

        utility = score + 12.0 * novelty + 9.0 * semantic_fit + 0.05 * cov
        if utility > best_utility:
            best_utility = utility
            best_pair = (d, dna)
    return best_pair


def plan_flagship_deck(
    topic: str,
    *,
    style: str = "auto",
    scenes: Sequence[str] | None = None,
    mode: str = "hybrid",
    anchor_query: str | None = None,
    prefer_dark: bool | None = True,
    prefer_editable_cover: bool = True,
    max_donors: int = 3,
    bank: dict[str, Any] | None = None,
    manifest: dict[str, Any] | None = None,
    cache_dir: Path | None = None,
    brief_text: str = "",
) -> dict[str, Any]:
    """Select an Anchor + up to `max_donors` compatible donor decks across 170 3D flagship templates."""
    bank = bank or load_cool_bank(cache_dir)
    try:
        manifest = manifest or load_cool_manifest(cache_dir)
    except Exception:
        manifest = {"decks": [], "capsules": []}

    project_profile = infer_project_design_profile(
        topic,
        brief_text=brief_text,
        mode_hint="flagship_3d",
        prefer_dark=None if prefer_dark is True else prefer_dark,
    )
    resolved_style = infer_flagship_style(
        topic,
        style_hint=style,
        prefer_dark=prefer_dark,
        brief_text=brief_text,
    )
    raw_scenes = list(scenes) if scenes else list(DEFAULT_FLAGSHIP_SCENES)
    req_pairs = [(sc, SCENE_ALIASES.get(sc, sc)) for sc in raw_scenes]
    compat_fams = list(COMPATIBLE_FAMILIES.get(resolved_style, [resolved_style]))
    target_polarity = "light" if (resolved_style in _LIGHT_FLAGSHIP_STYLES or prefer_dark is False) else "dark"

    cap_lookup = {(c.get("orig_rel"), int(c.get("p", 0))): c for c in (manifest.get("capsules") or [])}
    deck_slim_lookup = {d.get("orig_rel"): d for d in (manifest.get("decks") or [])}
    ms_root = _resolve_ms_root(cache_dir)

    def _collect_pool(
        allowed_fams: Sequence[str] | None,
        req_polarity: str | None,
        allow_heritage_in_tech: bool = False,
    ) -> list[dict[str, Any]]:
        pool: list[dict[str, Any]] = []
        for d in bank.get("decks", []):
            if anchor_query:
                if anchor_query.lower() not in (d.get("rel", "") + " " + d.get("name", "")).lower():
                    continue
            else:
                if allowed_fams is not None and d.get("color_family") not in allowed_fams:
                    continue
                if req_polarity is not None and d.get("polarity") != req_polarity:
                    continue
                if not allow_heritage_in_tech and resolved_style in ("neon_blue", "cyan_biotech", "violet_cyber", "emerald_cyber"):
                    low_rel = (d.get("rel", "") + d.get("name", "")).lower()
                    if any(b in low_rel for b in ("非遗", "陶瓷", "古籍", "刺绣", "本草", "茶", "敦煌", "乡遇")):
                        continue
            pool.append(d)
        return pool

    deck_pool = _collect_pool(compat_fams, target_polarity)
    if not deck_pool and not anchor_query:
        widen_fams = (
            ("warm_consumer", "emerald_fresh", "cobalt_light", "warm_heritage", "crimson_red")
            if target_polarity == "light"
            else ("neon_blue", "cyan_biotech", "emerald_cyber", "black_gold", "violet_cyber", "crimson_red", "warm_heritage")
        )
        deck_pool = _collect_pool(widen_fams, target_polarity, allow_heritage_in_tech=True)
    if not deck_pool and not anchor_query:
        deck_pool = _collect_pool(None, target_polarity, allow_heritage_in_tech=True)
    if not deck_pool and not anchor_query:
        deck_pool = _collect_pool(None, None, allow_heritage_in_tech=True)

    candidates: list[tuple[float, int, dict[str, Any], dict[str, Any]]] = []
    for d in deck_pool:
        rank_score, strong_cov, dna = _score_flagship_deck_candidate(
            d,
            topic=topic,
            resolved_style=resolved_style,
            project_profile=project_profile,
            compat_fams=compat_fams,
            req_pairs=req_pairs,
            anchor_query=anchor_query,
            prefer_editable_cover=prefer_editable_cover,
            ms_root=ms_root,
            deck_slim_lookup=deck_slim_lookup,
        )
        candidates.append((rank_score, strong_cov, d, dna))

    if not candidates:
        raise ValueError(f"No flagship decks matched style={resolved_style!r}, anchor_query={anchor_query!r}")
    candidates.sort(key=lambda z: (-z[0], -z[1], -z[2].get("total_charts", 0), str(z[2].get("name", ""))))
    if not anchor_query:
        top_score = candidates[0][0]
        mmr_band = [c for c in candidates if top_score - c[0] <= 16.0]
        anchor, anchor_dna = _select_mmr_flagship_anchor(mmr_band, topic, project_profile)
    else:
        _, _, anchor, anchor_dna = candidates[0]
    anchor_size = (float(anchor["size_pt"][0]), float(anchor["size_pt"][1]))

    def _title_stem(nm: str) -> str:
        s = re.sub(r"\.pptx$", "", nm or "", flags=re.I)
        s = re.sub(r"^\d+[-_.\s]*", "", s)
        s = re.sub(r"[-_\s]*fonts?$", "", s, flags=re.I)
        return s.strip().lower()

    anchor_stem = _title_stem(anchor["name"])
    used_anchor_p: set[int] = set()
    plan_slides: list[dict[str, Any]] = []
    donor_decks_used: dict[str, int] = {}
    prev_topology: str | None = None

    def _rhythm_delta(cand_slide: dict[str, Any]) -> float:
        if prev_topology != "dense_card_grid":
            return 0.0
        topo = _infer_slide_topology(cand_slide)
        if topo == "dense_card_grid":
            return -15.0
        if topo in ("visual_showcase", "compact_focus", "single_chart"):
            return 7.0
        return 0.0

    for idx, (orig_sc, sc) in enumerate(req_pairs, start=1):
        best_a = 0.0
        best_adj_a = -1e9
        best_s = None
        for s in anchor.get("slides", []):
            if s["p"] in used_anchor_p:
                continue
            a = _slide_matches_scene(s, sc)
            if a <= 0.0:
                continue
            rel_delta = slide_relation_compatibility(s, sc)
            bg_pen = _backdrop_photo_penalty(s, sc, project_profile)
            adj_a = a + rel_delta + _rhythm_delta(s) - bg_pen
            if adj_a > best_adj_a:
                best_adj_a = adj_a
                best_a = a
                best_s = s

        need_donor = (
            mode == "hybrid"
            and sc not in ("cover", "closing")
            and (
                best_s is None
                or best_adj_a < 84.0
                or (sc == "comparison_table" and not best_s.get("tables"))
                or (sc in ("market_charts", "experimental_results", "finance_equity") and not best_s.get("charts"))
                or (sc == "china_or_world_map" and "china_or_world_map" not in best_s.get("tags", []))
            )
        )

        chosen_donor = None
        if need_donor:
            donor_cands: list[tuple[float, float, dict[str, Any], dict[str, Any]]] = []
            for dd in bank.get("decks", []):
                if dd["id"] == anchor["id"]:
                    continue
                if anchor_stem and _title_stem(dd["name"]) == anchor_stem:
                    continue
                if dd.get("polarity") != anchor.get("polarity"):
                    continue
                if dd.get("color_family") not in compat_fams and dd.get("color_family") != anchor.get("color_family"):
                    continue
                d_sz = dd.get("size_pt", [0.0, 0.0])
                if abs(float(d_sz[0]) - anchor_size[0]) > 4.0 or abs(float(d_sz[1]) - anchor_size[1]) > 4.0:
                    continue
                if dd["rel"] not in donor_decks_used and len(donor_decks_used) >= max_donors:
                    continue
                dd_ident = f"{dd.get('name', '')} {dd.get('rel', '')}"
                if any(p in dd_ident for p in ("04-低碳时代", "D007")) and not any(q in topic.lower() for q in ("低碳", "碳")):
                    continue
                reuse_bonus = 10.0 if dd["rel"] in donor_decks_used else 0.0
                exact_fam_bonus = 12.0 if dd["color_family"] == anchor["color_family"] else 0.0
                donor_dna = extract_deck_design_dna(dd)
                donor_dom = _domain_affinity_delta(topic, dd) * 0.6 - compute_vertical_domain_mismatch(topic, donor_dna) * 18.0
                for ds in dd.get("slides", []):
                    if sc not in ("team_org", "patents_awards") and _is_portrait_or_cert_wall(ds):
                        continue
                    da = _slide_matches_scene(ds, sc)
                    if da <= 0.0:
                        continue
                    rel_delta = slide_relation_compatibility(ds, sc)
                    bg_pen = _backdrop_photo_penalty(ds, sc, project_profile)
                    da_adj = da + rel_delta + _rhythm_delta(ds) - bg_pen
                    base_cmp = best_adj_a if best_s is not None else 0.0
                    if da_adj >= max(76.0, base_cmp + 4.5):
                        if any(ps["rel"] == dd["rel"] and ps["orig_p"] == ds["p"] for ps in plan_slides):
                            continue
                        has_cap_bonus = 8.0 if (dd["rel"], int(ds["p"])) in cap_lookup else 0.0
                        pen = max(0, ds.get("svg_blip", 0) - 2) * 4.0
                        donor_cands.append((da_adj + reuse_bonus + exact_fam_bonus + has_cap_bonus + donor_dom - pen, da, dd, ds))
            if donor_cands:
                donor_cands.sort(key=lambda z: -z[0])
                _, da_raw, dd_win, ds_win = donor_cands[0]
                chosen_donor = (da_raw, dd_win, ds_win)

        if chosen_donor is not None:
            da_raw, dd_win, ds_win = chosen_donor
            donor_decks_used[dd_win["rel"]] = donor_decks_used.get(dd_win["rel"], 0) + 1
            cap_hit = cap_lookup.get((dd_win["rel"], int(ds_win["p"])))
            chosen_topo = _infer_slide_topology(ds_win)
            prev_topology = chosen_topo
            plan_slides.append({
                "out_slide": idx,
                "target_scene": sc,
                "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, orig_sc)),
                "topology": chosen_topo,
                "content_relation": infer_slide_content_relation(ds_win, target_scene=sc),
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
            })
        elif best_s is not None:
            used_anchor_p.add(int(best_s["p"]))
            chosen_topo = _infer_slide_topology(best_s)
            prev_topology = chosen_topo
            plan_slides.append({
                "out_slide": idx,
                "target_scene": sc,
                "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, orig_sc)),
                "topology": chosen_topo,
                "content_relation": infer_slide_content_relation(best_s, target_scene=sc),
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
            })
        else:
            rem = [
                s
                for s in anchor.get("slides", [])
                if s["p"] not in used_anchor_p
                and not (sc not in ("team_org", "patents_awards") and _is_portrait_or_cert_wall(s))
            ]
            rem.sort(
                key=lambda z: -(
                    float(z.get("cool_score", 0.0))
                    + slide_relation_compatibility(z, sc)
                    + _rhythm_delta(z)
                    - _backdrop_photo_penalty(z, sc, project_profile)
                )
            )
            if rem:
                fb = rem[0]
                used_anchor_p.add(int(fb["p"]))
                chosen_topo = _infer_slide_topology(fb)
                prev_topology = chosen_topo
                plan_slides.append({
                    "out_slide": idx,
                    "target_scene": sc,
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, orig_sc)),
                    "topology": chosen_topo,
                    "content_relation": infer_slide_content_relation(fb, target_scene=sc),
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
                    "warnings": _slide_warnings(fb),
                })

    fit_profile = dict(project_profile)
    fit_profile["preferred_polarity"] = target_polarity
    fit_profile["primary_style"] = resolved_style
    if style and style != "auto":
        fit_profile["preferred_styles"] = [resolved_style]
    elif resolved_style not in (fit_profile.get("preferred_styles") or []):
        fit_profile["preferred_styles"] = [resolved_style] + list(fit_profile.get("preferred_styles") or [])
    preserve_native, preserve_reason = native_palette_fit(anchor_dna, fit_profile)

    anchor_entry = deck_slim_lookup.get(anchor["rel"]) or {}
    return {
        "mode": "flagship_3d",
        "topic": topic,
        "resolved_style": resolved_style,
        "style_zh": STYLE_LABELS_ZH.get(resolved_style, resolved_style),
        "font_profile": STYLE_FONT_PROFILES.get(resolved_style, STYLE_FONT_PROFILES["neon_blue"]),
        "design_dna": anchor_dna,
        "project_archetype": project_profile["archetype"],
        "design_world": project_profile["design_world"],
        "preserve_native_palette": preserve_native,
        "native_palette_reason": preserve_reason,
        "project_design_profile": project_profile,
        "anchor_deck": {
            "name": anchor["name"],
            "rel": anchor["rel"],
            "color_family": anchor["color_family"],
            "vault_path": anchor_entry.get("vault_path"),
            "size_pt": anchor["size_pt"],
            "deck_cool_score": anchor["deck_cool_score"],
            "cover_editable": anchor["cover_editable"],
        },
        "slides": plan_slides,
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
        if role in ("anchor", "anchor_adapt"):
            seq.append({
                "src": str(anchor_local),
                "slide": int(item["orig_p"]),
                "orig_p": int(item["orig_p"]),
                "source_role": role,
                "target_scene": item["target_scene"],
                "color_family": item.get("color_family"),
                "note": f"S{item['out_slide']:02d} {item['target_scene']}",
            })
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

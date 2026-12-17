"""170-deck (3,137-slide / 634-capsule) 3D flagship planner & ModelScope materializer."""
from __future__ import annotations

import json
from pathlib import Path
import re
from typing import Any, Sequence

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
from .scene_validator import slide_meta_satisfies_scene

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
    r"|按需(?:使用|添加)\s*[：:]|赠送\s*[：:]?\s*(?:精美)?小?图标|备用图标|PPT模[板版]多种样式)",
    re.IGNORECASE,
)

_CLOSING_THANK_RE = re.compile(
    r"^(?:感谢|致谢|谢谢|敬请|欢迎批评|汇报完毕|THANK\s*YOU|THANKS|Q\s*&\s*A)",
    re.IGNORECASE,
)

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
    """Closing slides must never carry native tables, charts, or dense (>10 box) content layouts."""
    if _is_instruction_or_help_slide(slide):
        return False
    if _count_slide_items(slide.get("tables")) > 0:
        return False
    if _count_slide_items(slide.get("charts")) > 0:
        return False
    if _count_slide_items(slide.get("n_t")) > 10:
        return False
    return True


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
    if not any(k in t for k in ("农", "粮", "田", "茶", "果", "林", "植保", "乡村", "种业", "柑橘", "荔枝", "芒果", "泡菜")):
        if any(k in ident for k in ("农域", "农业", "新农科", "乡村", "植保", "绿果", "柑橘", "南橘", "泡菜", "神草", "乡遇", "潮上农起", "兴农", "银花")):
            delta -= 28.0
    if not any(k in t for k in ("医", "牙", "口腔", "药", "临床", "养老", "康养", "颐康", "中医", "丹参", "本草", "胃", "血", "手术", "肺", "病理", "创面")):
        if any(k in ident for k in ("牙科", "口腔", "养老", "颐康", "中医", "良药", "丹参", "慈慧", "医疗", "止血", "胃", "医心", "创面")):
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
    if not any(k in t for k in ("红旅", "党建", "红色", "公益", "志愿", "扶贫", "助残", "尊严", "急救", "救援")):
        if any(k in ident for k in ("红旅", "党建", "筑梦", "扶贫", "助残", "尊严")):
            delta -= 24.0

    corpus = f"{deck.get('name', '')} {' '.join(str(s.get('hdr', '')) for s in deck.get('slides', []))}"
    kw_pool = (
        "机器", "具身", "巡检", "抓取", "导航", "双臂", "工业", "智能", "无人",
        "感知", "视觉", "控制", "通信", "卫星", "芯片", "算力", "激光", "雷达",
        "电力", "电网", "电缆", "光纤", "声学", "传感器", "监测",
    )
    hits = sum(1 for kw in kw_pool if kw in t and kw in corpus)
    delta += min(14.0, hits * 3.5)
    return delta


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
    if target_scene == "closing" and not _is_clean_closing_slide(slide):
        return 0.0
    if not slide_meta_satisfies_scene(slide, target_scene, mode="flagship_3d"):
        return 0.0
    if target_scene not in ("team_org", "patents_awards") and _is_portrait_or_cert_wall(slide):
        return 0.0
    sc = slide.get("scene", "")
    tags = set(slide.get("tags", []))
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
    if target_scene == "closing":
        if int(slide.get("p", 0) or 0) == 1:
            return 0.0
        return (base + 30.0) if (sc == "closing" or bool(_CLOSING_THANK_RE.search(hdr_txt))) else 0.0
    if target_scene == "toc":
        return (base + 25.0) if sc == "toc" else 0.0
    if target_scene == "comparison_table":
        if slide.get("tables"):
            clean_bonus = 24.0 if any(not tb.get("merged") for tb in slide["tables"]) else 10.0
            scene_bonus = 18.0 if sc == "comparison_table" else 6.0
            return base + clean_bonus + scene_bonus
        return max(5.0, base - 8.0) if (sc == "comparison_table" and int(slide.get("n_t", 0)) >= 8) else 0.0
    if target_scene == "china_or_world_map":
        if "china_or_world_map" in tags:
            return base + 26.0 + (6.0 if slide.get("charts") else 0.0)
        return 0.0
    if target_scene == "market_charts":
        n_ch = len(slide.get("charts", []))
        spark_pen = 16.0 if n_ch >= 4 else 0.0
        if sc == "market_charts" and n_ch:
            return base + 26.0 + min(8.0, n_ch * 4.0) - spark_pen
        if n_ch and sc not in ("finance_equity",):
            return base + 14.0 - spark_pen
        if sc == "market_overview":
            return base + 6.0
        return 0.0
    if target_scene == "finance_equity":
        if sc == "finance_equity":
            return base + 25.0 + (12.0 if slide.get("charts") else 0.0)
        return 0.0
    if target_scene == "experimental_results":
        n_ch = len(slide.get("charts", []))
        spark_pen = 16.0 if n_ch >= 4 else 0.0
        if n_ch:
            return base + 22.0 + min(8.0, n_ch * 4.0) - spark_pen
        if sc in ("case_impact", "patents_awards", "market_charts"):
            return base + 14.0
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


def plan_flagship_deck(
    topic: str,
    *,
    style: str = "auto",
    scenes: Sequence[str] | None = None,
    mode: str = "hybrid",
    anchor_query: str | None = None,
    variant: int | None = None,
    prefer_dark: bool = True,
    prefer_editable_cover: bool = True,
    max_donors: int = 1,
    bank: dict[str, Any] | None = None,
    manifest: dict[str, Any] | None = None,
    cache_dir: Path | None = None,
    record_usage: bool = True,
) -> dict[str, Any]:
    """Select an Anchor + up to `max_donors` compatible donor decks across 170 3D flagship templates."""
    bank = bank or load_cool_bank(cache_dir)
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
    raw_scenes = list(scenes) if scenes else list(DEFAULT_FLAGSHIP_SCENES)
    req_pairs = [(sc, SCENE_ALIASES.get(sc, sc)) for sc in raw_scenes]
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
        if prefer_editable_cover and not anchor_query and has_editable_cover_pool and not d.get("cover_editable"):
            continue
        eff_pol = _effective_deck_polarity(d)
        dom_delta = _domain_affinity_delta(topic, d)
        if anchor_query:
            if anchor_query.lower() not in (d.get("rel", "") + " " + d.get("name", "")).lower():
                continue
        elif is_auto_style:
            if dom_delta <= -18.0:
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
        low_rel = (d.get("rel", "") + d.get("name", "")).lower()
        if not anchor_query and dom_delta <= 0.0 and resolved_style in ("neon_blue", "cyan_biotech", "violet_cyber", "emerald_cyber", "black_gold"):
            if any(b in low_rel for b in ("非遗", "陶瓷", "古籍", "刺绣", "本草", "茶", "敦煌", "乡遇", "瓷都")):
                continue

        fam_bonus = (5.5 if is_auto_style else 36.0) if d.get("color_family") == inferred_style else 0.0
        cov_bonus = 6.0 if (prefer_editable_cover and d.get("cover_editable")) else 0.0
        m_info = deck_slim_lookup.get(d.get("rel")) or {}
        slim_mb = float(m_info.get("slim_mb", d.get("mb", 60.0)))
        size_pen = 8.0 if slim_mb > 110.0 else (2.0 if slim_mb > 75.0 else 0.0)
        raw_rec = 0.0 if anchor_query else anchor_recency_penalty(d.get("name", ""), usage)
        rec_pen = min(12.5, raw_rec * 0.28)

        deck_ident = f"{d.get('name', '')} {d.get('rel', '')}"
        poison_pen = 0.0
        if any(p in deck_ident for p in ("04-低碳时代", "D007", "45-智星鸿运", "藻类", "06-集蜂智翼")):
            aq_low = (anchor_query or "").lower()
            if not any(q in aq_low for q in ("04-低碳时代", "低碳", "d007", "45-智星鸿运", "智星鸿运", "藻类", "集蜂智翼")):
                poison_pen = 30.0

        used: set[int] = set()
        strong_cov = 0
        for _, canonical_sc in req_pairs:
            best_s = None
            best_a = 0.0
            for s in d.get("slides", []):
                if s["p"] in used:
                    continue
                a = _slide_matches_scene(s, canonical_sc)
                if a > best_a:
                    best_a = a
                    best_s = s
            if best_s is not None and best_a >= 72.0:
                used.add(best_s["p"])
                strong_cov += 1

        rank_score = (
            min(float(d.get("deck_cool_score", 0.0)), 115.0) * 0.30
            + min(strong_cov, 5) * 2.4
            + fam_bonus
            + cov_bonus
            + dom_delta
            - size_pen
            - poison_pen
            - rec_pen
        )
        candidates.append((round(rank_score, 1), strong_cov, d))

    if not candidates:
        raise ValueError(f"No flagship decks matched style={resolved_style!r}, anchor_query={anchor_query!r}")
    candidates.sort(key=lambda z: (-z[0], -z[1], -z[2].get("total_charts", 0)))
    if anchor_query:
        _, _, anchor = candidates[0]
    else:
        win_w = 24.0 if is_auto_style else 14.0
        pool_n = 75 if is_auto_style else 14
        anchor = select_diverse_anchor(candidates, topic=topic, variant=variant, score_window=win_w, max_pool=pool_n)
    if is_auto_style and anchor.get("color_family") in STYLE_LABELS_ZH:
        resolved_style = str(anchor["color_family"])
        compat_fams = COMPATIBLE_FAMILIES.get(resolved_style, [resolved_style])
    if _effective_deck_polarity(anchor) == "mixed_light":
        mode = "anchor_only"
    anchor_size = tuple(round(x) for x in anchor["size_pt"])

    def _title_stem(nm: str) -> str:
        s = re.sub(r"\.pptx$", "", nm or "", flags=re.I)
        s = re.sub(r"^\d+[-_.\s]*", "", s)
        s = re.sub(r"[-_\s]*fonts?$", "", s, flags=re.I)
        return s.strip().lower()

    anchor_stem = _title_stem(anchor["name"])
    anchor_usable_count = sum(1 for s in anchor.get("slides", []) if not _is_instruction_or_help_slide(s))
    if max_donors <= 0 or mode != "hybrid":
        deck_max_donors = 0
    elif len(req_pairs) > max(1, anchor_usable_count):
        deck_max_donors = max(max_donors, min(3, 1 + (len(req_pairs) - anchor_usable_count + 2) // 3))
    else:
        deck_max_donors = max_donors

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
            adj_a = a + _rhythm_delta(s)
            if adj_a > best_adj_a:
                best_adj_a = adj_a
                best_a = a
                best_s = s

        missing_charts = sc in ("market_charts", "experimental_results") and (best_s is None or not best_s.get("charts"))
        missing_tables = sc == "comparison_table" and (best_s is None or not best_s.get("tables"))
        missing_map = sc == "china_or_world_map" and (best_s is None or "china_or_world_map" not in best_s.get("tags", []))
        anchor_lacks_struct_widget = missing_charts or missing_tables or missing_map

        # Anchor-first cohesion: keep anchor slide whenever anchor already satisfies the scene (best_a >= 60.0)
        # and does not lack a required native chart/table/map widget.
        need_donor = (
            mode == "hybrid"
            and deck_max_donors > 0
            and sc != "cover"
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
                if dd["id"] == anchor["id"]:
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
                        if missing_charts and not ds.get("charts"):
                            continue
                        if missing_tables and not ds.get("tables"):
                            continue
                        if missing_map and "china_or_world_map" not in ds.get("tags", []):
                            continue
                    da = _slide_matches_scene(ds, sc)
                    if da <= 0.0:
                        continue
                    da_adj = da + _rhythm_delta(ds)
                    min_thresh = 60.0 if (best_s is None or best_a < 60.0 or widget_only_rescue) else max(80.0, best_adj_a + 10.0)
                    if da >= 60.0 and da_adj >= min_thresh:
                        if any(ps["rel"] == dd["rel"] and ps["orig_p"] == ds["p"] for ps in plan_slides):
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
                    scene_salt=f"{idx}:{sc}",
                    variant=variant,
                    score_window=9.5,
                    max_pool=5,
                )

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
            if sc == "closing":
                # Never pick a table/chart/dense content slide for closing!
                # Prefer a clean minimal/divider slide on anchor, else reuse/adapt the cover shell.
                total_anc = len(anchor.get("slides", []))
                rem = [
                    s
                    for s in anchor.get("slides", [])
                    if s["p"] not in used_anchor_p
                    and int(s.get("p", 0)) != 1
                    and _is_clean_closing_slide(s)
                    and not _is_portrait_or_cert_wall(s)
                    and (
                        s.get("scene") in ("closing", "section_divider")
                        or (int(s.get("p", 0)) == total_anc and _count_slide_items(s.get("n_t")) <= 8)
                    )
                ]
                if not rem:
                    # Reuse/adapt clean cover shell (tables == 0, charts == 0)
                    rem = [
                        s
                        for s in anchor.get("slides", [])
                        if int(s.get("p", 0)) == 1
                        and not _is_instruction_or_help_slide(s)
                        and _count_slide_items(s.get("tables")) == 0
                        and _count_slide_items(s.get("charts")) == 0
                    ]
                if not rem:
                    rem = [
                        s
                        for s in anchor.get("slides", [])
                        if s["p"] not in used_anchor_p
                        and _is_clean_closing_slide(s)
                        and not _is_portrait_or_cert_wall(s)
                    ]
                rem.sort(key=lambda z: (_count_slide_items(z.get("n_t")), -float(z.get("cool_score", 0.0))))
            else:
                rem = [
                    s
                    for s in anchor.get("slides", [])
                    if s["p"] not in used_anchor_p
                    and not _is_instruction_or_help_slide(s)
                    and slide_meta_satisfies_scene(s, sc, mode="flagship_3d")
                    and not (sc not in ("team_org", "patents_awards") and _is_portrait_or_cert_wall(s))
                ]
                if not rem and sc != "cover":
                    rem = [
                        s
                        for s in anchor.get("slides", [])
                        if s["p"] not in used_anchor_p
                        and int(s.get("p", 0)) != 1
                        and not _is_instruction_or_help_slide(s)
                        and s.get("scene") not in ("cover", "closing", "section_divider")
                        and int(s.get("n_t", 0)) >= 4
                        and not (sc not in ("team_org", "patents_awards") and _is_portrait_or_cert_wall(s))
                    ]
                if not rem:
                    rem = [
                        s
                        for s in anchor.get("slides", [])
                        if s["p"] not in used_anchor_p
                        and not _is_instruction_or_help_slide(s)
                        and (int(s.get("p", 0)) == 1 if sc == "cover" else int(s.get("p", 0)) != 1)
                    ]
                rem.sort(key=lambda z: -(float(z.get("cool_score", 0.0)) + _rhythm_delta(z)))
            if rem:
                fb = rem[0]
                if int(fb["p"]) != 1 or sc == "cover":
                    used_anchor_p.add(int(fb["p"]))
                chosen_topo = _infer_slide_topology(fb)
                prev_topology = chosen_topo
                plan_slides.append({
                    "out_slide": idx,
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
                    "warnings": _slide_warnings(fb),
                })

    if record_usage:
        donor_used_pairs = [
            (str(ps["deck_name"]), int(ps["orig_p"]))
            for ps in plan_slides
            if ps.get("source_role") == "donor"
        ]
        record_plan_usage(anchor["name"], donor_used_pairs, cache_dir=cache_dir)

    anchor_entry = deck_slim_lookup.get(anchor["rel"]) or {}
    return {
        "mode": "flagship_3d",
        "topic": topic,
        "resolved_style": resolved_style,
        "style_zh": STYLE_LABELS_ZH.get(resolved_style, resolved_style),
        "font_profile": STYLE_FONT_PROFILES.get(resolved_style, STYLE_FONT_PROFILES["neon_blue"]),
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


def recommend_flagship_catalog(
    topic: str,
    *,
    style: str = "auto",
    top_k: int = 10,
    prefer_dark: bool = True,
    cache_dir: Path | None = None,
) -> dict[str, Any]:
    """Return stratified, cross-style, non-repeating candidate anchor decks across all 170 templates."""
    bank = load_cool_bank(cache_dir)
    usage = load_recent_usage(cache_dir)
    is_auto = not style or style == "auto"
    primary_style = infer_flagship_style(topic, style_hint=style, prefer_dark=prefer_dark)

    buckets: dict[str, list[tuple[float, bool, dict[str, Any]]]] = {}
    for d in bank.get("decks", []):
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
        deck_ident = f"{d.get('name', '')} {d.get('rel', '')}"
        poison_pen = 30.0 if any(p in deck_ident for p in ("04-低碳时代", "D007", "45-智星鸿运", "藻类")) else 0.0
        cov_b = 6.0 if d.get("cover_editable") else 0.0
        rec_pen = anchor_recency_penalty(d.get("name", ""), usage)
        fam_b = 4.5 if fam == primary_style else 0.0
        jitter = (topic_hash_int(topic, str(d.get("name", ""))) % 140) / 10.0
        sc = round(min(float(d.get("deck_cool_score", 0.0)), 115.0) * 0.35 + fam_b + cov_b + dom + jitter - poison_pen - rec_pen, 1)
        b_key = f"{fam}:{eff_pol}"
        buckets.setdefault(b_key, []).append((sc, rec_pen > 0, d))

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
                sc, was_recent, d = b_list[round_idx]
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
                    "recently_used": was_recent,
                    "slides_total": d.get("n_slides", 0),
                    "charts": d.get("total_charts", 0),
                    "tables": d.get("total_tables", 0),
                    "scenes_available": sorted((d.get("scene_counts") or {}).keys()),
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

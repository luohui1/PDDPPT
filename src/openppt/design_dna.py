"""Domain-general Design DNA inference, deck DNA extraction, and slide relation modeling."""
from __future__ import annotations

from dataclasses import asdict, dataclass
import math
from pathlib import Path
import re
from typing import Any
import zipfile

from lxml import etree as ET

from .ooxml.color_world import _extract_shape_fill_info, _extract_theme_colors, _iter_tree_world, _resolve_color_el
from .ooxml.package import A_NS, C_NS, EMU, P_NS
from .palettes import clamp_hex, hex_to_oklch, relative_luminance, wcag_contrast

CANONICAL_ARCHETYPES: tuple[str, ...] = (
    "software_saas",
    "consumer_hardware",
    "industrial_deeptech",
    "scientific_research",
    "cultural_heritage",
)

CANONICAL_DESIGN_WORLDS: tuple[str, ...] = (
    "cyber_3d",
    "clean_saas",
    "warm_consumer",
    "academic_editorial",
    "warm_heritage",
)

CANONICAL_SLIDE_RELATIONS: tuple[str, ...] = (
    "parallel_cards",
    "progressive_flow",
    "causal_split",
    "comparison_matrix",
    "product_showcase",
    "quantitative_chart",
    "timeline_evolution",
    "cover_hero",
    "closing_hero",
)

LIGHT_PALETTE_FAMILIES: frozenset[str] = frozenset({
    "cobalt_light",
    "emerald_fresh",
    "warm_consumer",
    "cobalt_executive",
    "nsfc_navy",
    "crimson_award",
    "teal_lab",
    "academic_purple",
    "warm_academic",
    "slate_minimal",
    "academic_emerald",
    "talent_crimson",
    "nature_slate",
    "biomed_teal",
    "quantum_indigo",
})

SCIENTIFIC_STYLE_FAMILIES: frozenset[str] = frozenset({
    "nsfc_navy",
    "crimson_award",
    "teal_lab",
    "academic_purple",
    "warm_academic",
    "slate_minimal",
})

# Vertical-specific photo/illustration risk clusters (used symmetrically to detect donor risk
# and penalize cross-domain photo leakage rather than overfitting to specific template names).
_VERTICAL_DOMAIN_CLUSTERS: dict[str, tuple[str, ...]] = {
    "agriculture_rural": (
        "农业", "农村", "农田", "农品", "麦谷", "稻谷", "粮仓", "蔬菜", "蔬香",
        "果园", "柑橘", "茶产业", "茶叶", "茶配", "种业", "养殖", "水产", "渔业",
        "畜牧", "黄牛", "虾蟹", "乡村", "乡村振兴", "脱贫", "助农", "植保",
        "甘蔗", "耕地", "丰登", "森林", "亚热带",
    ),
    "medical_clinical": (
        "医药", "医院", "医疗", "临床", "肿瘤", "抗癌", "牙科", "口腔", "口罩",
        "创面", "敷料", "止血", "明胶", "胃芝", "康呼", "药店", "病理", "手术",
        "疫苗", "护理", "康复", "医心", "医学", "制药", "火眼金睛", "眼科", "眼底", "视网膜",
    ),
    "drama_arts": (
        "戏剧", "爱达", "歌剧", "舞台", "剧场", "演艺",
    ),
    "heritage_culture": (
        "非遗", "古籍", "古建", "陶瓷", "瓷都", "瓷韵", "泼釉", "戏曲", "国风",
        "国潮", "汉服", "敦煌", "竹编", "刺绣", "针织", "陶艺", "食醋", "本草",
        "丹参", "中医", "传遗", "遗韵", "民俗", "文化传承", "寻迹",
    ),
    "traffic_mobility": (
        "交通", "驾培", "公路", "高速", "铁轨", "铁路", "桥梁", "桥平", "车流",
        "航运", "物流", "港口", "畅行", "轨道", "伸缩缝",
    ),
    "heavy_industry_mining": (
        "矿山", "矿井", "煤矿", "油田", "石化", "冶金", "水泥", "混凝土", "隧道",
        "穿山", "高压绝缘", "电网", "电缆", "发电机", "焊接", "重工", "厂房",
        "固态电池", "锂电池", "原子力显微镜", "胶合板", "多铁", "等离子体",
    ),
    "ecology_water_env": (
        "蓝藻", "藻必净", "太湖", "净水", "净水器", "污水", "垃圾", "海底清理",
        "海带", "环保", "低碳", "湿地", "林下", "水产养殖", "卤代", "污染",
        "绿之源", "潜水",
    ),
    "education_civic": (
        "党建", "红旅", "扶贫", "养老", "康养", "颐康", "益童", "尊严", "志愿",
        "蒲公英", "乡村教育", "助残",
    ),
    "food_lifestyle_tourism": (
        "泡菜", "咖啡", "食品", "美妆", "服饰", "衣创", "旅游", "旅韵", "文旅",
        "家居", "餐饮", "烘焙",
    ),
}

_ARCHETYPE_KEYWORDS: dict[str, tuple[tuple[str, float], ...]] = {
    "software_saas": (
        ("dify", 4.5), ("saas", 4.0), ("agent", 3.5), ("llm", 3.0), ("workflow", 3.5),
        ("工作流", 3.5), ("开源", 3.0), ("开源平台", 4.0), ("ide", 3.5), ("开发者", 3.5),
        ("开发平台", 3.5), ("管理系统", 3.0), ("管理平台", 2.5), ("记账", 4.0), ("前端", 3.0),
        ("后端", 2.5), ("数据库", 3.0), ("api", 3.0), ("sdk", 3.0), ("mcp", 3.0),
        ("低代码", 3.5), ("无代码", 3.5), ("知识库", 3.0), ("rag", 3.0), ("智能体", 3.5),
        ("app", 3.5), ("小程序", 3.0), ("控制台", 2.5), ("workbench", 3.0), ("软件", 2.5),
        ("云原生", 3.0), ("协同办公", 3.0), ("erp", 3.0), ("crm", 3.0), ("应用开发", 3.5),
    ),
    "consumer_hardware": (
        ("宠物", 4.5), ("项圈", 4.5), ("智能穿戴", 4.0), ("穿戴", 3.0), ("手环", 4.0),
        ("手表", 3.0), ("家居", 3.5), ("智能家居", 4.0), ("消费电子", 4.0), ("母婴", 4.0),
        ("运动", 3.0), ("食品", 3.5), ("美妆", 4.0), ("便携", 3.0), ("伴侣硬件", 4.0),
        ("可穿戴", 3.5), ("耳机", 3.5), ("音箱", 3.0), ("家电", 3.5), ("扫地机", 3.5),
        ("健康手环", 4.0), ("体征监测", 2.0), ("走失预警", 3.0), ("家用", 3.0), ("护肤", 3.5),
        ("日用", 3.0), ("潮玩", 3.5), ("零售", 2.5),
    ),
    "industrial_deeptech": (
        ("电缆", 4.5), ("巡检", 4.0), ("机器人", 3.5), ("无人机", 4.0), ("电网", 4.0),
        ("半导体", 4.0), ("芯片", 3.5), ("冷链", 4.0), ("矿山", 4.0), ("重工", 4.0),
        ("制造", 3.0), ("航天", 4.0), ("卫星", 3.5), ("雷达", 4.0), ("算力基础设施", 4.5),
        ("算力", 3.0), ("智算", 3.0), ("高压", 3.0), ("变电", 3.5), ("储能", 3.0),
        ("固态电池", 3.5), ("锂电", 3.0), ("油田", 4.0), ("石化", 3.5), ("冶金", 3.5),
        ("风电", 3.0), ("光伏", 3.0), ("氢能", 3.0), ("隧道", 3.5), ("装备", 3.0),
        ("传感器", 2.0), ("物联网", 2.5), ("自动驾驶", 3.5), ("激光", 2.5), ("工业", 3.5),
        ("具身", 3.5), ("硅光", 3.5), ("互连", 2.5),
    ),
    "scientific_research": (
        ("论文", 4.0), ("alphafold", 5.0), ("naturelm", 5.0), ("蛋白", 3.5), ("基因", 3.5),
        ("基金", 4.0), ("国自然", 4.5), ("自然科学", 4.0), ("结题", 4.0), ("答辩", 4.0),
        ("开题", 4.0), ("中期", 3.0), ("文献", 4.5), ("组会", 4.5), ("实验室", 3.5),
        ("临床", 3.5), ("队列", 3.0), ("多组学", 4.0), ("表征", 3.5), ("电化学", 3.5),
        ("科研", 4.0), ("学术", 4.0), ("课题", 3.5), ("综述", 3.5), ("科技进步奖", 4.5),
        ("重点研发", 4.0), ("杰青", 4.0), ("优青", 4.0), ("职称", 3.5), ("arxiv", 4.0),
        ("paper", 3.5), ("journal", 3.5), ("benchmark", 2.5), ("研究", 2.0),
    ),
    "cultural_heritage": (
        ("非遗", 4.5), ("古籍", 4.5), ("古建", 4.5), ("陶瓷", 4.0), ("漆器", 4.0),
        ("戏曲", 4.0), ("国潮", 3.5), ("汉服", 4.0), ("敦煌", 4.5), ("文旅", 3.5),
        ("文创", 3.5), ("本草", 3.5), ("茶文化", 3.5), ("传统文化", 4.0),
    ),
}

_DARK_REQUEST_CUES: tuple[str, ...] = (
    "暗色", "深色", "黑金", "赛博", "暗黑", "霓虹", "夜幕", "dark", "cyber", "obsidian", "neon",
)
_LIGHT_REQUEST_CUES: tuple[str, ...] = (
    "浅色", "亮色", "白色", "极简白", "浅灰", "清新", "日光", "light", "white", "clean", "minimal",
)

_SCI_SINGLE_CHAR_EXCLUSIONS: dict[str, tuple[str, ...]] = {
    "法": (
        "算法", "方法", "办法", "语法", "无法", "想法", "看法",
        "做法", "用法", "手法", "乘法", "除法", "加法", "减法", "法拉第",
    ),
    "生": (
        "研究生", "博士生", "硕士生", "本科生", "毕业生", "大学生", "学生", "新生",
        "生成", "产生", "发生", "衍生", "原生", "再生", "生产", "生活",
    ),
    "水": ("水平", "流水", "缩水", "防水", "水泥"),
    "热": ("热点", "热门", "热潮", "热衷"),
}


@dataclass(frozen=True)
class ProjectDesignProfile:
    """Structured project-level Design DNA profile derived from product form, audience, and display world."""

    archetype: str
    design_world: str
    preferred_polarity: str
    preferred_styles: tuple[str, ...]
    primary_style: str
    preferred_chart_style: str
    media_expectation: str
    discipline: str
    genre: str
    dark_requested: bool
    light_requested: bool
    vertical_domains: tuple[str, ...]

    def to_dict(self) -> dict[str, Any]:
        data = asdict(self)
        data["preferred_styles"] = list(self.preferred_styles)
        data["vertical_domains"] = list(self.vertical_domains)
        return data


class DeckDesignDNA(dict):
    """JSON-serializable Design DNA dict providing `native_palette_fit(project_profile)`."""

    def native_palette_fit(self, project_profile: dict[str, Any]) -> tuple[bool, str]:
        return native_palette_fit(self, project_profile)


def _clean_text_with_exclusions(text_low: str, kw: str) -> bool:
    if len(kw) == 1 and kw in _SCI_SINGLE_CHAR_EXCLUSIONS:
        cleaned = text_low
        for ex in _SCI_SINGLE_CHAR_EXCLUSIONS[kw]:
            cleaned = cleaned.replace(ex, " ")
        return kw in cleaned
    return kw in text_low


def _extract_vertical_domains(text: str) -> list[str]:
    low = (text or "").lower()
    hits: list[str] = []
    for cluster, kws in _VERTICAL_DOMAIN_CLUSTERS.items():
        if any(_clean_text_with_exclusions(low, kw) for kw in kws):
            hits.append(cluster)
    return hits


def _infer_scientific_subprofile(text_low: str) -> tuple[str, str, list[str]]:
    """Derive scientific (discipline, genre, preferred_styles) from topic/brief semantics without hashing."""
    is_grant_or_award = any(
        k in text_low
        for k in (
            "基金", "国自然", "自然科学", "重点研发", "科技进步奖", "进步奖",
            "获奖", "杰青", "优青", "人才", "职称", "申报", "结题", "党建",
        )
    )
    is_defense = any(k in text_low for k in ("答辩", "毕业", "开题", "中期", "学位"))
    is_lit_or_paper = any(
        k in text_low
        for k in ("文献", "组会", "综述", "reading", "journal", "paper", "arxiv", "精读")
    ) or ("论文" in text_low and not is_defense)

    biomed_hits = sum(
        1 for k in (
            "alphafold", "蛋白", "基因", "细胞", "生物", "生信", "微生物", "微藻",
            "生态", "临床", "病理", "肿瘤", "免疫", "疫苗", "医药", "制药", "脑",
            "神经", "多组学", "植物", "海洋",
        )
        if k in text_low
    )
    ai_cs_hits = sum(
        1 for k in (
            "naturelm", "大模型", "人工智能", "深度学习", "神经网络", "llm", "transformer",
            "算法", "算力", "计算机", "软件", "机器学习", "视觉", "数学", "统计", "理论",
            "cs", "agent", "foundation model", "基座模型", "自然语言",
        )
        if k in text_low
    )
    energy_mat_hits = sum(
        1 for k in (
            "电池", "固态", "锂", "储能", "能源", "电化学", "材料", "合金",
            "催化", "化工", "化学", "显微镜", "原子", "表征", "机械", "制造",
            "地质", "矿", "热力学",
        )
        if k in text_low
    )
    physics_eng_hits = sum(
        1 for k in ("量子", "光电", "激光", "超导", "太赫兹", "物理", "通信", "无线", "芯片", "等离子", "多铁")
        if k in text_low
    )

    genre = "grant_or_award" if is_grant_or_award else ("paper_or_review" if is_lit_or_paper else ("thesis_defense" if is_defense else "research_report"))

    if is_grant_or_award and any(k in text_low for k in ("进步奖", "奖", "杰青", "优青", "重点研发", "结题", "职称", "人才")):
        return "grants_awards", genre, ["crimson_award", "nsfc_navy"]
    if energy_mat_hits > 0 and energy_mat_hits >= max(biomed_hits, ai_cs_hits):
        return "energy_materials_chem", genre, ["warm_academic", "nsfc_navy"]
    if biomed_hits > 0 and biomed_hits >= ai_cs_hits:
        return "biomed_clinical", genre, ["teal_lab", "nsfc_navy", "slate_minimal"]
    if ai_cs_hits > 0:
        if is_grant_or_award:
            return "ai_cs_math", genre, ["nsfc_navy", "slate_minimal", "academic_purple"]
        return "ai_cs_math", genre, ["slate_minimal", "nsfc_navy", "academic_purple"]
    if physics_eng_hits > 0:
        if is_grant_or_award:
            return "physics_engineering", genre, ["nsfc_navy", "academic_purple"]
        if any(k in text_low for k in ("量子", "光电", "激光", "超导", "脑", "神经")):
            return "physics_engineering", genre, ["academic_purple", "nsfc_navy", "slate_minimal"]
        return "physics_engineering", genre, ["nsfc_navy", "slate_minimal", "academic_purple"]
    if is_grant_or_award:
        return "grants_awards", genre, ["nsfc_navy", "crimson_award"]
    if is_lit_or_paper:
        return "general_research", genre, ["slate_minimal", "nsfc_navy"]
    return "general_research", genre, ["nsfc_navy", "slate_minimal", "teal_lab"]


def infer_project_design_profile(
    topic: str,
    brief_text: str = "",
    mode_hint: str = "auto",
    prefer_dark: bool | None = None,
) -> dict[str, Any]:
    """Infer domain-general Design DNA profile from topic, brief text, mode hint, and polarity preference."""
    raw_topic = str(topic or "").strip()
    raw_brief = str(brief_text or "").strip()
    combined = f"{raw_topic} {raw_brief}".strip()
    low = combined.lower()
    mode_norm = (mode_hint or "auto").strip().lower()

    dark_requested = any(c in low for c in _DARK_REQUEST_CUES)
    light_requested = any(c in low for c in _LIGHT_REQUEST_CUES)

    scores: dict[str, float] = {k: 0.0 for k in CANONICAL_ARCHETYPES}
    for arch, weighted_kws in _ARCHETYPE_KEYWORDS.items():
        for kw, wt in weighted_kws:
            if kw in low:
                scores[arch] += wt

    # Mode guidance without drowning explicit product form evidence
    if mode_norm == "scientific":
        scores["scientific_research"] += 4.5
    elif mode_norm == "flagship_3d" and max(scores.values()) <= 0.0:
        scores["industrial_deeptech"] += 1.0

    # When both consumer wearables and generic health/sensor words appear, keep consumer_hardware strong
    if any(k in low for k in ("宠物", "项圈", "手环", "家居", "母婴", "美妆", "便携")):
        scores["consumer_hardware"] += 2.5

    # Choose winning archetype deterministically
    ordered_archs = (
        "industrial_deeptech",
        "consumer_hardware",
        "software_saas",
        "scientific_research",
        "cultural_heritage",
    )
    archetype = max(ordered_archs, key=lambda a: scores[a])
    if scores[archetype] <= 0.0:
        if mode_norm == "scientific":
            archetype = "scientific_research"
        elif prefer_dark is False or light_requested:
            archetype = "software_saas"
        else:
            archetype = "industrial_deeptech"

    vertical_domains = _extract_vertical_domains(combined)
    discipline = "general"
    genre = "commercial_roadshow" if mode_norm == "flagship_3d" else "general_deck"

    if archetype == "software_saas":
        design_world = "clean_saas"
        wants_dark = (prefer_dark is True) or (dark_requested and not light_requested)
        preferred_polarity = "dark" if wants_dark else "light"
        if wants_dark:
            preferred_styles = ["neon_blue", "violet_cyber", "cobalt_light"]
        else:
            preferred_styles = ["cobalt_light", "neon_blue", "violet_cyber"]
        preferred_chart_style = "clean_2d_or_kpi"
        media_expectation = "product_ui_and_arch"
        discipline = "software_ai_saas"
        genre = "product_launch_or_pitch"

    elif archetype == "consumer_hardware":
        design_world = "warm_consumer"
        wants_dark = (prefer_dark is True) or (dark_requested and not light_requested)
        preferred_polarity = "dark" if wants_dark else "light"
        if wants_dark:
            preferred_styles = ["black_gold", "emerald_cyber", "warm_consumer"]
        else:
            preferred_styles = ["warm_consumer", "emerald_fresh", "cobalt_light"]
        preferred_chart_style = "clean_2d_or_kpi"
        media_expectation = "product_and_lifestyle_scene"
        discipline = "consumer_product"
        genre = "consumer_product_pitch"

    elif archetype == "scientific_research":
        design_world = "academic_editorial"
        preferred_polarity = "dark" if (prefer_dark is True and dark_requested) else "light"
        discipline, genre, preferred_styles = _infer_scientific_subprofile(low)
        preferred_chart_style = "clean_2d_or_kpi"
        media_expectation = "scientific_figures_and_tables"

    elif archetype == "cultural_heritage":
        design_world = "warm_heritage"
        preferred_polarity = "light" if (prefer_dark is False or light_requested) else ("dark" if dark_requested else "light")
        preferred_styles = ["warm_heritage", "crimson_red", "warm_academic"]
        preferred_chart_style = "clean_2d_or_kpi"
        media_expectation = "editorial_culture_scene"
        discipline = "cultural_heritage"
        genre = "cultural_showcase"

    else:
        archetype = "industrial_deeptech"
        design_world = "cyber_3d"
        wants_light = (prefer_dark is False) or (light_requested and not dark_requested)
        preferred_polarity = "light" if wants_light else "dark"
        if wants_light:
            if any(k in low for k in ("绿", "低碳", "双碳", "氢能", "环保", "生态", "光伏", "风电")):
                preferred_styles = ["emerald_fresh", "cobalt_light", "emerald_cyber"]
            else:
                preferred_styles = ["cobalt_light", "emerald_fresh", "neon_blue"]
        else:
            if any(k in low for k in ("黑金", "固态电池", "锂电", "油田", "石油", "石化", "冶金", "储能", "能源", "重工", "矿山", "金融")):
                preferred_styles = ["black_gold", "neon_blue", "emerald_cyber", "cyan_biotech"]
            elif any(k in low for k in ("生物", "基因", "医疗", "医药", "脑机", "免疫", "蛋白", "细胞", "海洋", "冷链", "疫苗")):
                preferred_styles = ["cyan_biotech", "neon_blue", "emerald_cyber", "black_gold"]
            elif any(k in low for k in ("星空", "航天", "卫星", "量子", "元宇宙", "星际", "agi")):
                preferred_styles = ["violet_cyber", "neon_blue", "cyan_biotech", "black_gold"]
            elif any(k in low for k in ("绿", "低碳", "双碳", "氢能", "碳中和", "环保", "净水", "生态", "植保", "光伏", "风电")):
                preferred_styles = ["emerald_cyber", "neon_blue", "cyan_biotech", "black_gold"]
            else:
                preferred_styles = ["neon_blue", "black_gold", "cyan_biotech", "emerald_cyber"]
        preferred_chart_style = "volumetric_3d" if not wants_light else "clean_2d_or_kpi"
        media_expectation = "hardware_engineering_scene"
        discipline = "industrial_engineering"
        genre = "deeptech_roadshow"

    profile = ProjectDesignProfile(
        archetype=archetype,
        design_world=design_world,
        preferred_polarity=preferred_polarity,
        preferred_styles=tuple(preferred_styles),
        primary_style=preferred_styles[0],
        preferred_chart_style=preferred_chart_style,
        media_expectation=media_expectation,
        discipline=discipline,
        genre=genre,
        dark_requested=dark_requested,
        light_requested=light_requested,
        vertical_domains=tuple(vertical_domains),
    )
    return profile.to_dict()


def _count_slide_items(slide: dict[str, Any], key: str) -> int:
    val = slide.get(key, 0)
    if isinstance(val, (list, tuple)):
        return len(val)
    return int(val or 0)


def _slide_pic_count(slide: dict[str, Any]) -> int:
    if slide.get("pic") is not None:
        return int(slide.get("pic") or 0)
    return int(slide.get("pics") or 0)


def infer_slide_content_relation(slide_meta: dict[str, Any], target_scene: str = "") -> str:
    """Classify a slide's structural communicative relation into 9 canonical archetypes."""
    sc = str(slide_meta.get("scene") or "").strip().lower()
    hdr = str(slide_meta.get("hdr") or "").lower()
    tags = {str(t).lower() for t in (slide_meta.get("tags") or [])}
    pno = int(slide_meta.get("p") or 0)
    n_charts = _count_slide_items(slide_meta, "charts")
    n_tables = _count_slide_items(slide_meta, "tables")
    n_pics = _slide_pic_count(slide_meta)
    n_t = int(slide_meta.get("n_t") or 0)
    tgt = str(target_scene or "").strip().lower()

    if sc == "cover" or (pno == 1 and sc in ("", "cover") and tgt in ("", "cover")):
        return "cover_hero"
    if sc == "closing" or any(k in hdr for k in ("感谢", "thank", "致谢", "批评指正", "汇报完毕", "q&a")):
        return "closing_hero"
    if n_charts >= 1 or (sc in ("market_charts", "finance_equity", "experimental_results") and "has_chart" in tags):
        return "quantitative_chart"
    if n_tables >= 1 or sc == "comparison_table" or any(k in hdr for k in ("对比", "竞品", "矩阵", "考核指标", "优劣")):
        return "comparison_matrix"
    if sc == "timeline_roadmap" or any(k in hdr for k in ("历程", "规划", "路线图", "milestone", "roadmap", "里程碑", "年度计划", "实施计划")):
        return "timeline_evolution"
    if sc == "process_workflow" or any(k in hdr for k in ("流程", "闭环", "工艺", "技术路线", "workflow", "pipeline", "制备", "步骤")):
        return "progressive_flow"
    if (
        sc in ("china_or_world_map", "case_impact")
        or ("china_or_world_map" in tags)
        or (n_pics >= 3 and n_t <= 16 and sc not in ("toc", "pain_points", "patents_awards"))
        or any(k in hdr for k in ("产品", "硬件", "界面", "原型", "应用案例", "部署", "showcase", "demo"))
    ):
        return "product_showcase"
    if sc in ("pain_points", "tech_architecture") or any(
        k in hdr for k in ("痛点", "挑战", "立项依据", "原因", "解决", "机制", "架构", "原理", "核心技术")
    ):
        return "causal_split"
    return "parallel_cards"


_SCENE_TO_RELATIONS: dict[str, tuple[str, ...]] = {
    "cover": ("cover_hero",),
    "closing": ("closing_hero",),
    "toc": ("parallel_cards", "progressive_flow"),
    "section_divider": ("parallel_cards",),
    "pain_points": ("causal_split", "parallel_cards", "quantitative_chart"),
    "tech_architecture": ("causal_split", "product_showcase", "progressive_flow"),
    "process_workflow": ("progressive_flow", "timeline_evolution", "causal_split"),
    "market_charts": ("quantitative_chart",),
    "experimental_results": ("quantitative_chart", "comparison_matrix", "product_showcase"),
    "comparison_table": ("comparison_matrix",),
    "finance_equity": ("quantitative_chart", "comparison_matrix"),
    "timeline_roadmap": ("timeline_evolution", "progressive_flow"),
    "business_model": ("parallel_cards", "progressive_flow", "causal_split"),
    "case_impact": ("product_showcase", "parallel_cards", "quantitative_chart"),
    "patents_awards": ("parallel_cards", "product_showcase"),
    "team_org": ("parallel_cards",),
    "china_or_world_map": ("product_showcase", "quantitative_chart"),
    "market_overview": ("parallel_cards", "quantitative_chart", "causal_split"),
    "general_layout": ("parallel_cards", "causal_split", "product_showcase"),
}


def slide_relation_compatibility(slide_meta: dict[str, Any], target_scene: str) -> float:
    """Return compatibility delta (-10..+12) between a candidate slide's relation and `target_scene`."""
    rel = infer_slide_content_relation(slide_meta, target_scene=target_scene)
    allowed = _SCENE_TO_RELATIONS.get(target_scene, ())
    if not allowed:
        return 0.0
    if rel == allowed[0]:
        return 12.0
    if rel in allowed:
        return 5.0
    if target_scene in ("market_charts", "comparison_table", "finance_equity") and rel not in allowed:
        return -10.0
    return -5.0


def _slide_topo_code(slide: dict[str, Any]) -> str:
    n_charts = _count_slide_items(slide, "charts")
    n_tables = _count_slide_items(slide, "tables")
    n_pics = _slide_pic_count(slide)
    n_t = int(slide.get("n_t") or 0)
    tags = set(slide.get("tags") or [])
    if n_charts >= 2:
        return "C2"
    if n_charts == 1:
        return "C1"
    if n_tables >= 1:
        return "TB"
    if "china_or_world_map" in tags:
        return "MP"
    if n_pics >= 4 and n_t <= 16:
        return "VS"
    if n_t <= 11:
        return "CF"
    if n_t >= 18:
        return "DG"
    return "BC"


def _build_layout_signature(slides: list[dict[str, Any]]) -> str:
    n = len(slides)
    size_bucket = "S" if n <= 12 else ("M" if n <= 24 else ("L" if n <= 40 else "XL"))
    if not slides:
        return f"{size_bucket}|N0|EMPTY|D:L"
    step = max(1, math.ceil(n / 10))
    sampled = slides[::step][:10]
    seq = "-".join(_slide_topo_code(s) for s in sampled)
    avg_t = sum(int(s.get("n_t") or 0) for s in slides) / n
    avg_p = sum(_slide_pic_count(s) for s in slides) / n
    density = "H" if (avg_t >= 16 or avg_p >= 6) else ("M" if (avg_t >= 9 or avg_p >= 2.5) else "L")
    return f"{size_bucket}|N{min(99, n)}|{seq}|D:{density}"


def layout_signature_similarity(sig_a: str, sig_b: str) -> float:
    """Normalized structural similarity in [0, 1] between two layout signatures for MMR."""
    if not sig_a or not sig_b:
        return 0.0
    if sig_a == sig_b:
        return 1.0
    parts_a = sig_a.split("|")
    parts_b = sig_b.split("|")
    tokens_a = parts_a[2].split("-") if len(parts_a) >= 3 else []
    tokens_b = parts_b[2].split("-") if len(parts_b) >= 3 else []
    if not tokens_a or not tokens_b:
        return 0.0
    min_len = min(len(tokens_a), len(tokens_b))
    max_len = max(len(tokens_a), len(tokens_b))
    positional_hits = sum(1 for i in range(min_len) if tokens_a[i] == tokens_b[i])
    set_a, set_b = set(tokens_a), set(tokens_b)
    jaccard = len(set_a & set_b) / max(1, len(set_a | set_b))
    size_match = 1.0 if parts_a[0] == parts_b[0] else 0.0
    density_match = 1.0 if parts_a[-1] == parts_b[-1] else 0.0
    return round(0.45 * (positional_hits / max(1, max_len)) + 0.35 * jaccard + 0.10 * size_match + 0.10 * density_match, 3)


def _compute_color_harmony_from_hexes(
    bg_hex: str,
    primary_hex: str,
    accent_hex: str,
    extra_accents: list[str] | None = None,
) -> float:
    bg = clamp_hex(bg_hex, "FFFFFF")
    pri = clamp_hex(primary_hex, "0F3D7A")
    acc = clamp_hex(accent_hex, "0284C7")
    l_bg, _, _ = hex_to_oklch(bg)
    l_p, c_p, h_p = hex_to_oklch(pri)
    l_a, c_a, h_a = hex_to_oklch(acc)

    score = 0.20
    # 1. Background vs primary/accent separation
    contrast_bg_pri = wcag_contrast(bg, pri)
    contrast_bg_acc = wcag_contrast(bg, acc)
    best_contrast = max(contrast_bg_pri, contrast_bg_acc)
    l_diff = max(abs(l_bg - l_p), abs(l_bg - l_a))
    if best_contrast >= 4.5 or l_diff >= 0.35:
        score += 0.32
    elif best_contrast >= 2.5 or l_diff >= 0.20:
        score += 0.20
    else:
        score += 0.05

    # 2. Primary vs accent role distinction
    hue_sep = abs(((h_a - h_p + 180.0) % 360.0) - 180.0)
    if hue_sep >= 20.0 or abs(l_p - l_a) >= 0.16:
        score += 0.24
    elif hue_sep >= 8.0 or abs(c_p - c_a) >= 0.05:
        score += 0.14

    # 3. Restraint / saturation balance (avoid garish single-hue neon overload or rainbow chaos)
    all_hexes = [pri, acc] + [clamp_hex(x) for x in (extra_accents or []) if x]
    chromas = [hex_to_oklch(hx)[1] for hx in all_hexes]
    high_sat_count = sum(1 for c in chromas if c > 0.23)
    moderate_count = sum(1 for c in chromas if 0.03 <= c <= 0.21)
    if high_sat_count == 0 and moderate_count >= 1:
        score += 0.24
    elif high_sat_count <= 1:
        score += 0.16
    else:
        score += 0.04

    # Distinct shrill hues penalty
    vivid_hues = [hex_to_oklch(hx)[2] for hx in all_hexes if hex_to_oklch(hx)[1] > 0.16]
    if len(vivid_hues) >= 4:
        span = max(vivid_hues) - min(vivid_hues)
        if span > 140.0:
            score -= 0.15

    return round(max(0.0, min(1.0, score)), 3)


def _infer_design_world_from_family(color_family: str, polarity: str, deck_name: str = "") -> str:
    fam = (color_family or "").strip().lower()
    if fam in SCIENTIFIC_STYLE_FAMILIES or fam in (
        "academic_emerald", "talent_crimson", "nature_slate", "biomed_teal", "quantum_indigo", "cobalt_executive"
    ):
        return "academic_editorial"
    if fam == "warm_heritage":
        return "warm_heritage"
    if fam in ("warm_consumer", "emerald_fresh"):
        return "warm_consumer"
    if fam == "cobalt_light":
        return "clean_saas"
    if polarity == "light" and any(k in deck_name for k in ("非遗", "古籍", "传遗", "国风", "敦煌")):
        return "warm_heritage"
    if polarity == "light" and fam == "crimson_red":
        return "warm_heritage" if any(k in deck_name for k in ("传承", "国", "非遗", "瓷")) else "warm_consumer"
    return "cyber_3d"


def _extract_deck_vertical_domains(name_rel: str, slide_hdrs: list[str]) -> list[str]:
    """Identify vertical domains from deck identity or repeated (>=2) slide headers."""
    ident_low = (name_rel or "").lower()
    hdr_lows = [(h or "").lower() for h in slide_hdrs if h]
    hits: list[str] = []
    for cluster, kws in _VERTICAL_DOMAIN_CLUSTERS.items():
        if any(_clean_text_with_exclusions(ident_low, kw) for kw in kws):
            hits.append(cluster)
            continue
        hdr_hits = sum(1 for h in hdr_lows if any(_clean_text_with_exclusions(h, kw) for kw in kws))
        if hdr_hits >= 2:
            hits.append(cluster)
    return hits


def _compute_domain_photo_risk(
    name_rel: str,
    slide_hdrs: list[str],
    avg_pics: float,
    avg_ph_ratio: float,
    backdrop_pics: int = 0,
) -> tuple[float, list[str]]:
    domains = _extract_deck_vertical_domains(name_rel, slide_hdrs)
    risk = 0.0
    if len(domains) >= 2:
        risk += 0.58
    elif len(domains) == 1:
        risk += 0.42
    if avg_pics >= 6.0 or avg_ph_ratio >= 0.42 or backdrop_pics >= 3:
        risk += 0.28
    elif avg_pics >= 3.0 or avg_ph_ratio >= 0.22 or backdrop_pics >= 1:
        risk += 0.14
    return round(max(0.0, min(1.0, risk)), 3), domains


def _inspect_pptx_for_dna(pptx_path: Path) -> dict[str, Any]:
    """Read `theme1.xml` + slide fills/elements directly from a `.pptx` package."""
    with zipfile.ZipFile(str(pptx_path), "r") as zf:
        zmap = {n: zf.read(n) for n in zf.namelist() if not n.endswith("/")}

    theme_colors = _extract_theme_colors(zmap)
    slide_parts = sorted(
        (n for n in zmap if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
        key=lambda p: int(re.search(r"slide(\d+)\.xml", p).group(1)),
    )
    sw_pt, sh_pt = 960.0, 540.0
    if "ppt/presentation.xml" in zmap:
        pres = ET.fromstring(zmap["ppt/presentation.xml"])
        sz = pres.find(f"{{{P_NS}}}sldSz")
        if sz is not None:
            cx = int(sz.get("cx", "12192000")) / EMU
            cy = int(sz.get("cy", "6858000")) / EMU
            sw_pt, sh_pt = round(cx * 72.0, 1), round(cy * 72.0, 1)
    slide_area = max(1.0, sw_pt * sh_pt)

    bg_hex: str | None = None
    text_lums: list[float] = []
    fill_hexes: list[str] = []
    slides_meta: list[dict[str, Any]] = []
    backdrop_pics = 0

    for pno, sp_part in enumerate(slide_parts, start=1):
        try:
            sl_root = ET.fromstring(zmap[sp_part])
        except Exception:
            continue
        c_sld = sl_root.find(f"{{{P_NS}}}cSld")
        if bg_hex is None and c_sld is not None:
            bg_pr = c_sld.find(f"{{{P_NS}}}bg/{{{P_NS}}}bgPr")
            if bg_pr is not None:
                sf = bg_pr.find(f"{{{A_NS}}}solidFill")
                if sf is not None:
                    res = _resolve_color_el(sf, theme_colors)
                    if res is not None:
                        bg_hex = res[0]
                if bg_hex is None:
                    gs = bg_pr.find(f"./{{{A_NS}}}gradFill/{{{A_NS}}}gsLst/{{{A_NS}}}gs")
                    if gs is not None:
                        res = _resolve_color_el(gs, theme_colors)
                        if res is not None:
                            bg_hex = res[0]

        sp_tree = c_sld.find(f"{{{P_NS}}}spTree") if c_sld is not None else None
        txts: list[str] = []
        pics = 0
        if sp_tree is not None:
            for ln, el, box in _iter_tree_world(sp_tree):
                area_ratio = (box[2] * box[3]) / slide_area
                if ln == "sp":
                    if pno <= 6 and area_ratio >= 0.70 and bg_hex is None:
                        finfo = _extract_shape_fill_info(el, theme_colors)
                        if finfo.get("fill_hex"):
                            bg_hex = str(finfo["fill_hex"])
                    elif pno <= 6:
                        finfo = _extract_shape_fill_info(el, theme_colors)
                        if finfo.get("fill_hex") and len(fill_hexes) < 24:
                            fill_hexes.append(str(finfo["fill_hex"]))
                    tx_body = el.find(f"{{{P_NS}}}txBody")
                    if tx_body is not None:
                        t_val = "".join(t.text or "" for t in tx_body.findall(f".//{{{A_NS}}}t")).strip()
                        if t_val:
                            txts.append(t_val)
                        if pno <= 6:
                            for rpr in tx_body.findall(f".//{{{A_NS}}}rPr")[:12]:
                                sf = rpr.find(f"{{{A_NS}}}solidFill")
                                if sf is not None:
                                    res = _resolve_color_el(sf, theme_colors)
                                    if res is not None:
                                        text_lums.append(relative_luminance(res[0]))
                elif ln == "pic":
                    pics += 1
                    if area_ratio >= 0.35:
                        backdrop_pics += 1

        charts = len(sl_root.findall(f".//{{{C_NS}}}chart"))
        tables = len(sl_root.findall(f".//{{{A_NS}}}tbl"))
        slides_meta.append({
            "p": pno,
            "scene": "cover" if pno == 1 else ("closing" if pno == len(slide_parts) and any("谢" in t or "thank" in t.lower() for t in txts) else "general_layout"),
            "tags": (["has_chart"] if charts else []) + (["has_table"] if tables else []),
            "hdr": txts[0][:40] if txts else "",
            "n_t": len(txts),
            "charts": charts,
            "tables": tables,
            "pic": pics,
        })

    if bg_hex is None:
        for part_n in sorted(n for n in zmap if n.startswith(("ppt/slideLayouts/", "ppt/slideMasters/")) and n.endswith(".xml"))[:4]:
            try:
                r = ET.fromstring(zmap[part_n])
                bg_pr = r.find(f"./{{{P_NS}}}cSld/{{{P_NS}}}bg/{{{P_NS}}}bgPr")
                if bg_pr is not None:
                    sf = bg_pr.find(f"{{{A_NS}}}solidFill")
                    if sf is not None:
                        res = _resolve_color_el(sf, theme_colors)
                        if res is not None:
                            bg_hex = res[0]
                            break
            except Exception:
                continue

    if bg_hex is not None:
        stage_bg = clamp_hex(bg_hex)
        surface_polarity = "dark" if relative_luminance(stage_bg) < 0.35 else "light"
    elif text_lums and (sum(text_lums) / len(text_lums)) > 0.62:
        surface_polarity = "dark"
        stage_bg = clamp_hex(theme_colors.get("dk1") or "08142B", "08142B")
    else:
        lt1 = theme_colors.get("bg1") or theme_colors.get("lt1") or "FFFFFF"
        surface_polarity = "dark" if relative_luminance(lt1) < 0.35 else "light"
        stage_bg = clamp_hex(lt1, "FFFFFF")

    primary = clamp_hex(theme_colors.get("accent1") or (fill_hexes[0] if fill_hexes else "0F3D7A"), "0F3D7A")
    accent = clamp_hex(theme_colors.get("accent2") or (fill_hexes[1] if len(fill_hexes) > 1 else primary), "0284C7")
    extra_acc = [clamp_hex(theme_colors[k]) for k in ("accent3", "accent4", "accent5") if k in theme_colors]

    _, c_p, h_p = hex_to_oklch(primary)
    stem_name = pptx_path.stem
    corpus = f"{stem_name} {' '.join(s.get('hdr', '') for s in slides_meta[:8])}"
    corpus_low = corpus.lower()

    is_scientific = any(k in corpus_low for k in ("基金", "答辩", "开题", "文献", "学术", "科研", "结题", "实验室"))
    if surface_polarity == "dark":
        if c_p <= 0.045 or (22.0 <= h_p < 76.0):
            color_family = "black_gold"
        elif 165.0 <= h_p < 200.0:
            color_family = "cyan_biotech"
        elif 100.0 <= h_p < 165.0:
            color_family = "emerald_cyber"
        elif 248.0 <= h_p < 325.0:
            color_family = "violet_cyber"
        elif h_p >= 325.0 or h_p < 22.0:
            color_family = "warm_heritage" if any(k in corpus_low for k in ("非遗", "古籍", "陶瓷", "中医")) else "crimson_red"
        else:
            color_family = "neon_blue"
    else:
        if is_scientific:
            if c_p <= 0.04:
                color_family = "slate_minimal"
            elif h_p < 30.0 or h_p >= 332.0:
                color_family = "crimson_award"
            elif 30.0 <= h_p < 95.0:
                color_family = "warm_academic"
            elif 120.0 <= h_p <= 198.0:
                color_family = "teal_lab"
            elif 265.0 <= h_p < 332.0:
                color_family = "academic_purple"
            else:
                color_family = "nsfc_navy"
        elif any(k in corpus_low for k in ("非遗", "古籍", "国潮", "戏曲", "敦煌")):
            color_family = "warm_heritage"
        elif c_p <= 0.04:
            color_family = "cobalt_light"
        elif 22.0 <= h_p < 88.0:
            color_family = "warm_consumer"
        elif 100.0 <= h_p < 175.0:
            color_family = "emerald_fresh"
        elif h_p >= 330.0 or h_p < 22.0:
            color_family = "warm_consumer"
        else:
            color_family = "cobalt_light"

    design_world = _infer_design_world_from_family(color_family, surface_polarity, stem_name)
    avg_pics = sum(int(s.get("pic") or 0) for s in slides_meta) / max(1, len(slides_meta))
    slide_hdrs = [str(s.get("hdr") or "") for s in slides_meta]
    photo_risk, v_domains = _compute_domain_photo_risk(stem_name, slide_hdrs, avg_pics, 0.0, backdrop_pics=backdrop_pics)
    maturity = _compute_color_harmony_from_hexes(stage_bg, primary, accent, extra_acc)
    layout_sig = _build_layout_signature(slides_meta)

    return DeckDesignDNA({
        "surface_polarity": surface_polarity,
        "design_world": design_world,
        "color_family": color_family,
        "layout_signature": layout_sig,
        "domain_photo_risk": photo_risk,
        "color_harmony_maturity": maturity,
        "vertical_domains": v_domains,
        "stage_bg": stage_bg,
        "primary_hex": primary,
        "accent_hex": accent,
    })


def extract_deck_design_dna(deck_meta_or_path: dict[str, Any] | str | Path) -> DeckDesignDNA:
    """Extract normalized Design DNA from a bank metadata dict or `.pptx` file path."""
    if isinstance(deck_meta_or_path, (str, Path)):
        p = Path(deck_meta_or_path)
        if not p.is_file():
            raise FileNotFoundError(f"Deck path not found for Design DNA extraction: {p}")
        return DeckDesignDNA(_inspect_pptx_for_dna(p))

    deck = dict(deck_meta_or_path or {})
    color_family = str(deck.get("color_family") or "neon_blue").strip()
    raw_polarity = str(deck.get("polarity") or "").strip().lower()
    if raw_polarity in ("dark", "light"):
        surface_polarity = raw_polarity
    else:
        surface_polarity = "light" if color_family in LIGHT_PALETTE_FAMILIES else "dark"

    name = str(deck.get("name") or "")
    rel = str(deck.get("rel") or "")
    slides = list(deck.get("slides") or [])
    design_world = _infer_design_world_from_family(color_family, surface_polarity, name)
    layout_sig = _build_layout_signature(slides)

    slide_hdrs = [str(s.get("hdr") or "") for s in slides]
    avg_pics = sum(_slide_pic_count(s) for s in slides) / max(1, len(slides))
    avg_ph_ratio = sum(float(s.get("ph_ratio") or 0.0) for s in slides) / max(1, len(slides))
    photo_risk, v_domains = _compute_domain_photo_risk(f"{name} {rel}", slide_hdrs, avg_pics, avg_ph_ratio)

    accents = [clamp_hex(str(a)) for a in (deck.get("accents") or []) if a]
    stage_bg = "0B1528" if surface_polarity == "dark" else "F8FAFC"
    if accents:
        primary_hex = accents[0]
        accent_hex = accents[1] if len(accents) > 1 else accents[0]
        extra_acc = accents[2:]
        maturity = _compute_color_harmony_from_hexes(stage_bg, primary_hex, accent_hex, extra_acc)
    else:
        # Estimate maturity cleanly when bank metadata omits explicit accent hex list (e.g. scientific seed bank)
        cool_sc = float(deck.get("deck_cool_score") or 75.0)
        maturity = round(max(0.45, min(0.92, 0.52 + (cool_sc - 65.0) * 0.004)), 3)

    return DeckDesignDNA({
        "surface_polarity": surface_polarity,
        "design_world": design_world,
        "color_family": color_family,
        "layout_signature": layout_sig,
        "domain_photo_risk": photo_risk,
        "color_harmony_maturity": maturity,
        "vertical_domains": v_domains,
    })


def native_palette_fit(deck_dna_or_meta: dict[str, Any], project_profile: dict[str, Any]) -> tuple[bool, str]:
    """Return `(fits, reason)` indicating whether the anchor template's native palette should be preserved."""
    dna = (
        deck_dna_or_meta
        if "surface_polarity" in deck_dna_or_meta and "design_world" in deck_dna_or_meta
        else extract_deck_design_dna(deck_dna_or_meta)
    )
    self_pol = str(dna.get("surface_polarity") or "light")
    self_world = str(dna.get("design_world") or "")
    self_fam = str(dna.get("color_family") or "")
    maturity = float(dna.get("color_harmony_maturity") or 0.0)

    pref_pol = str(project_profile.get("preferred_polarity") or self_pol)
    pref_world = str(project_profile.get("design_world") or self_world)
    pref_styles = list(project_profile.get("preferred_styles") or [])
    primary_style = str(project_profile.get("primary_style") or (pref_styles[0] if pref_styles else self_fam))

    if self_pol != pref_pol:
        return False, f"polarity_mismatch:{self_pol}!={pref_pol}"
    if maturity < 0.45:
        return False, f"low_color_harmony_maturity:{maturity:.2f}"
    if self_world != pref_world and not (
        {self_world, pref_world} <= {"clean_saas", "warm_consumer"} and self_fam in pref_styles
    ):
        return False, f"design_world_mismatch:{self_world}!={pref_world}"
    if self_fam == primary_style:
        return True, f"exact_palette_fit:{self_fam}"
    if self_fam in pref_styles and self_world == pref_world:
        return True, f"compatible_palette_in_world:{self_fam}"
    return False, f"palette_shift_needed:{self_fam}->{primary_style}"


def compute_vertical_domain_mismatch(topic: str, deck_dna_or_meta: dict[str, Any]) -> float:
    """Return a [0, 1] penalty score when a deck carries narrow vertical photos absent from `topic`."""
    dna = (
        deck_dna_or_meta
        if "vertical_domains" in deck_dna_or_meta and "domain_photo_risk" in deck_dna_or_meta
        else extract_deck_design_dna(deck_dna_or_meta)
    )
    deck_domains = set(dna.get("vertical_domains") or ())
    if not deck_domains:
        return 0.0
    topic_domains = set(_extract_vertical_domains(topic))
    mismatched = deck_domains - topic_domains
    if not mismatched:
        return 0.0
    risk = float(dna.get("domain_photo_risk") or 0.45)
    overlap_ratio = len(mismatched) / max(1, len(deck_domains))
    return round(min(1.0, (0.55 + 0.45 * risk) * overlap_ratio), 3)

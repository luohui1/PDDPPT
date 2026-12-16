"""Domain- and feature-aware AI visual constraint compiler, UI screenshot validator, and slot audit gate."""
from __future__ import annotations

import json
import math
from pathlib import Path
import re
import tempfile
from typing import Any

import numpy as np
from PIL import Image

from ..palettes import PALETTES, StyleMode, clamp_hex, derive_custom_palette, get_palette, oklch_to_hex

SHOT_ARCHETYPES: dict[str, dict[str, Any]] = {
    # --- Flagship 3D Hardware & Industrial Archetypes ---
    "hero_stage_monument": {
        "mode": "flagship_3d",
        "domain": "hardware_industrial",
        "recommended_medium": "hardware_render",
        "lens_angle": "35mm anamorphic low-angle hero wide shot with dramatic volumetric depth",
        "composition_en": (
            "Monumental sculptural hardware centerpiece suspended above an obsidian reflective deck with "
            "layered translucent holographic rings, brushed titanium chamfers, and atmospheric laser light shafts"
        ),
        "summary_zh": "旗舰级 3D 宏大主视觉雕塑装置，仰拍广角配合全息光环与镜面暗场",
    },
    "macro_hazard_documentary": {
        "mode": "flagship_3d",
        "domain": "hardware_industrial",
        "recommended_medium": "hardware_render",
        "lens_angle": "50mm documentary environmental lens with gritty high-contrast shallow depth of field",
        "composition_en": (
            "Tense real-world industrial operational friction scene revealing thermal stress, mechanical wear, "
            "sensor occlusion, or bottlenecked legacy equipment inside an atmospheric low-key facility"
        ),
        "summary_zh": "工业痛点纪实微距特写，展现真实复杂工况下的磨损、拥堵或热应力瓶颈",
    },
    "exploded_isometric_cad": {
        "mode": "flagship_3d",
        "domain": "hardware_industrial",
        "recommended_medium": "hardware_render",
        "lens_angle": "orthographic 30-degree isometric 3D CAD cutaway with razor-sharp edge focus",
        "composition_en": (
            "Precision exploded isometric hardware assembly separating outer anodized shells, precision optical "
            "wafers, cooling micro-channels, and glowing internal photonic signal buses along clean assembly axes"
        ),
        "summary_zh": "高精度 3D 爆炸等轴测 CAD 剖面图，逐层拆解核心腔体、光路与内部模组",
    },
    "fpv_sensor_fusion_hud": {
        "mode": "flagship_3d",
        "domain": "hardware_industrial",
        "recommended_medium": "hardware_render",
        "lens_angle": "16mm first-person optical sensor perspective with wide rectilinear spatial sweep",
        "composition_en": (
            "First-person perception view looking through calibrated LiDAR point-cloud depth planes, subtle "
            "abstract optical reticle geometry, and clean thermal edge-detection contours over complex terrain"
        ),
        "summary_zh": "第一人称多传感器融合视角，呈现点云深度场与光学感知轮廓",
    },
    "macro_actuator_interaction": {
        "mode": "flagship_3d",
        "domain": "hardware_industrial",
        "recommended_medium": "hardware_render",
        "lens_angle": "100mm macro prime lens at f/2.8 with silky dark background bokeh",
        "composition_en": (
            "Extreme close-up capturing precision actuator contact, micro-machined brass and carbon-fiber "
            "linkages, subtle specular oil sheen, and micro-scale physical engagement under razor lighting"
        ),
        "summary_zh": "百毫米微距特写，聚焦精密执行机构咬合瞬间、微纳加工质感与高光倒角",
    },
    "isometric_digital_twin_swarm": {
        "mode": "flagship_3d",
        "domain": "hardware_industrial",
        "recommended_medium": "hardware_render",
        "lens_angle": "elevated 45-degree aerial isometric architectural projection",
        "composition_en": (
            "Synchronized multi-node autonomous array and digital-twin spatial topology interconnected by "
            "luminous telemetry arcs floating cleanly over a dark gridded command floor"
        ),
        "summary_zh": "45 度俯视等轴测数字孪生集群，展现多节点协同拓扑与光束遥测链路",
    },
    # --- Software / App / SaaS Product Archetypes ---
    "hero_device_showcase": {
        "mode": "flagship_3d",
        "domain": "software_app",
        "recommended_medium": "ui_screenshot",
        "lens_angle": "subtle 18-degree elevated studio product UI showcase angle",
        "composition_en": (
            "Crisp frameless floating smartphone or workspace interface presentation displaying clean modular cards, "
            "clear visual hierarchy, tactile interactive buttons, and soft ambient accent rim glow (real UI capture preferred)"
        ),
        "summary_zh": "产品主屏与核心交互界面展示（推荐使用真实 App 截图，保留清晰界面层级与轻量悬浮光影）",
    },
    "app_ui_feature_screen": {
        "mode": "flagship_3d",
        "domain": "software_app",
        "recommended_medium": "ui_screenshot",
        "lens_angle": "straight-on crisp high-DPI interface frame view",
        "composition_en": (
            "Focused single-feature software interface view highlighting one clear user action flow, "
            "crisp UI controls, readable category chips, and clean state feedback (use real UI screenshot with kind=ui_screenshot when available)"
        ),
        "summary_zh": "单一核心功能界面特写（优先放置真实功能截图或干净 UI 样机，突出具体操作路径与反馈状态）",
    },
    "app_analytics_dashboard": {
        "mode": "flagship_3d",
        "domain": "software_app",
        "recommended_medium": "ui_screenshot",
        "lens_angle": "straight-on modular analytics panel composition",
        "composition_en": (
            "Clean product analytics and budget-tracking dashboard interface card featuring progress rings, "
            "categorical breakdown pills, alert states, and smooth sparkline trends without cluttered chrome"
        ),
        "summary_zh": "数据统计与预算/指标看板界面（展示进度环、分类占比条与实时状态预警组件）",
    },
    "product_workflow_diagram": {
        "mode": "flagship_3d",
        "domain": "software_app",
        "recommended_medium": "workflow_diagram",
        "lens_angle": "orthographic clean architectural node-flow layout",
        "composition_en": (
            "Clean modern isometric or 2.5D translucent glass node-flow diagram illustrating sequential user input, "
            "automated parsing or classification, and structured output state across 3 connected glass cards without heavy machinery"
        ),
        "summary_zh": "产品功能流转示意图（3 节点玻璃态流程图：触发输入 -> 智能处理 -> 结果同步，无机械零件）",
    },
    "contextual_usage_illustration": {
        "mode": "flagship_3d",
        "domain": "software_app",
        "recommended_medium": "scene_illustration",
        "lens_angle": "35mm editorial lifestyle and desk environment photography perspective",
        "composition_en": (
            "Realistic everyday user lifestyle scene showing natural hand-held mobile or desk usage in warm "
            "atmospheric lighting while capturing real-world receipts, budgets, or daily task moments"
        ),
        "summary_zh": "真实生活/日常使用场景插画（呈现用户在不同生活或消费场景中自然使用的氛围画面）",
    },
    # --- Business & Service Archetypes ---
    "business_scenario_editorial": {
        "mode": "flagship_3d",
        "domain": "business_service",
        "recommended_medium": "scene_illustration",
        "lens_angle": "35mm modern commercial editorial wide-medium shot",
        "composition_en": (
            "Clean modern commercial environment and customer engagement scene with translucent data glass cards, "
            "warm human-centric storytelling, and refined architectural depth"
        ),
        "summary_zh": "商业运营与真实服务场景视觉（现代质感空间配合轻量数据卡片，无机械剖面）",
    },
    "service_ecosystem_diagram": {
        "mode": "flagship_3d",
        "domain": "business_service",
        "recommended_medium": "workflow_diagram",
        "lens_angle": "elevated 35-degree isometric layered glass architecture projection",
        "composition_en": (
            "Structured multi-tier service ecosystem visual connecting user touchpoints, cloud decision nodes, "
            "and value-delivery channels via glowing clean connectors"
        ),
        "summary_zh": "多层服务生态与协同链路示意图（清晰展示触点、流程闭环与价值交付）",
    },
    # --- Scientific Light Stage Archetypes ---
    "clean_3d_mechanism_cutaway": {
        "mode": "scientific",
        "domain": "scientific_general",
        "recommended_medium": "scientific_figure",
        "lens_angle": "orthographic studio 3D scientific cutaway with crisp neutral occlusion",
        "composition_en": (
            "Publication-grade 3D structural cross-section showing cleanly separated functional strata, "
            "semi-transparent membrane interfaces, and color-coded directional transport paths without labels"
        ),
        "summary_zh": "学术级纯净白底 3D 机制剖面渲染，清晰展示多层界面与物理传输路径",
    },
    "microscopy_or_signal_evidence": {
        "mode": "scientific",
        "domain": "scientific_general",
        "recommended_medium": "scientific_figure",
        "lens_angle": "high-magnification confocal and electron-microscopy orthographic frame",
        "composition_en": (
            "High-contrast nanoscale surface morphology, crystalline grain boundaries, or false-color "
            "spatial signal intensity map framed cleanly on pure white paper background with zero axis text"
        ),
        "summary_zh": "高对比显微电镜/空间信号场图谱，纯净白底无标注边框",
    },
    "schematic_experimental_rig": {
        "mode": "scientific",
        "domain": "scientific_general",
        "recommended_medium": "scientific_figure",
        "lens_angle": "elevated 35-degree clean laboratory studio bench perspective",
        "composition_en": (
            "Precision laboratory apparatus setup with anti-reflective glass optics, stainless micro-stages, "
            "coherent laser beam path, and calibrated sample chamber isolated cleanly against bright white"
        ),
        "summary_zh": "洁净实验室光学/实验装置立体透视图，呈现精密光路与样品腔结构",
    },
    "multiscale_pathway_render": {
        "mode": "scientific",
        "domain": "scientific_general",
        "recommended_medium": "scientific_figure",
        "lens_angle": "telephoto studio scientific macro render with crisp depth clarity",
        "composition_en": (
            "Multiscale hierarchical render bridging ordered molecular lattice clusters and macro device "
            "architecture floating in clean studio daylight with gentle physical soft shadows"
        ),
        "summary_zh": "多尺度从微观分子晶格到宏观器件的纯净学术 3D 机理渲染",
    },
    # --- Consumer Hardware Archetypes ---
    "consumer_product_studio": {
        "mode": "flagship_3d",
        "domain": "consumer_hardware",
        "recommended_medium": "product_studio_render",
        "lens_angle": "50mm clean commercial product studio prime lens with soft diffused key light",
        "composition_en": (
            "Clean industrial consumer product studio render showcasing ergonomic silhouette, "
            "tactile matte polymer or brushed metal finish, subtle indicator glow, and refined contact shadow"
        ),
        "summary_zh": "消费级硬件棚拍精修产品图，展现亲肤材质细节、工业设计美感与柔和光影",
    },
    "consumer_lifestyle_scene": {
        "mode": "flagship_3d",
        "domain": "consumer_hardware",
        "recommended_medium": "lifestyle_scene",
        "lens_angle": "35mm warm natural lifestyle editorial lens at f/2.0 with shallow depth of field",
        "composition_en": (
            "Authentic everyday consumer usage scene in a warm sunlit home or outdoor setting "
            "showing natural human or pet interaction with the compact wearable or smart device"
        ),
        "summary_zh": "真实居家或户外生活化使用场景画面，展现用户在温暖自然环境中的产品体验",
    },
}

_HARDWARE_SCENE_SEQUENCES: dict[str, tuple[str, ...]] = {
    "cover": (
        "hero_stage_monument",
        "isometric_digital_twin_swarm",
        "exploded_isometric_cad",
        "fpv_sensor_fusion_hud",
        "macro_actuator_interaction",
        "macro_hazard_documentary",
    ),
    "closing": (
        "hero_stage_monument",
        "isometric_digital_twin_swarm",
        "exploded_isometric_cad",
        "macro_actuator_interaction",
        "fpv_sensor_fusion_hud",
        "macro_hazard_documentary",
    ),
    "pain_points": (
        "macro_hazard_documentary",
        "fpv_sensor_fusion_hud",
        "exploded_isometric_cad",
        "macro_actuator_interaction",
        "isometric_digital_twin_swarm",
        "hero_stage_monument",
    ),
    "market_overview": (
        "macro_hazard_documentary",
        "isometric_digital_twin_swarm",
        "fpv_sensor_fusion_hud",
        "macro_actuator_interaction",
        "exploded_isometric_cad",
        "hero_stage_monument",
    ),
    "case_impact": (
        "macro_hazard_documentary",
        "isometric_digital_twin_swarm",
        "macro_actuator_interaction",
        "fpv_sensor_fusion_hud",
        "exploded_isometric_cad",
        "hero_stage_monument",
    ),
    "process_workflow": (
        "macro_actuator_interaction",
        "exploded_isometric_cad",
        "fpv_sensor_fusion_hud",
        "isometric_digital_twin_swarm",
        "macro_hazard_documentary",
        "hero_stage_monument",
    ),
    "timeline_roadmap": (
        "isometric_digital_twin_swarm",
        "exploded_isometric_cad",
        "macro_actuator_interaction",
        "fpv_sensor_fusion_hud",
        "macro_hazard_documentary",
        "hero_stage_monument",
    ),
}

_DEFAULT_HARDWARE_SEQUENCE: tuple[str, ...] = (
    "exploded_isometric_cad",
    "fpv_sensor_fusion_hud",
    "macro_actuator_interaction",
    "isometric_digital_twin_swarm",
    "macro_hazard_documentary",
    "hero_stage_monument",
)

_SOFTWARE_SCENE_SEQUENCES: dict[str, tuple[str, ...]] = {
    "cover": (
        "hero_device_showcase",
        "app_ui_feature_screen",
        "contextual_usage_illustration",
        "product_workflow_diagram",
    ),
    "closing": (
        "hero_device_showcase",
        "contextual_usage_illustration",
        "app_analytics_dashboard",
        "app_ui_feature_screen",
    ),
    "pain_points": (
        "contextual_usage_illustration",
        "app_ui_feature_screen",
        "product_workflow_diagram",
        "app_analytics_dashboard",
    ),
    "process_workflow": (
        "product_workflow_diagram",
        "app_ui_feature_screen",
        "contextual_usage_illustration",
        "app_analytics_dashboard",
    ),
    "market_charts": (
        "app_analytics_dashboard",
        "app_ui_feature_screen",
        "product_workflow_diagram",
        "contextual_usage_illustration",
    ),
    "experimental_results": (
        "app_analytics_dashboard",
        "app_ui_feature_screen",
        "product_workflow_diagram",
        "contextual_usage_illustration",
    ),
    "financial_plan": (
        "app_analytics_dashboard",
        "product_workflow_diagram",
        "app_ui_feature_screen",
        "contextual_usage_illustration",
    ),
}

_DEFAULT_SOFTWARE_SEQUENCE: tuple[str, ...] = (
    "app_ui_feature_screen",
    "product_workflow_diagram",
    "app_analytics_dashboard",
    "contextual_usage_illustration",
)

_BUSINESS_SCENE_SEQUENCES: dict[str, tuple[str, ...]] = {
    "cover": (
        "business_scenario_editorial",
        "service_ecosystem_diagram",
        "app_analytics_dashboard",
        "contextual_usage_illustration",
    ),
    "closing": (
        "business_scenario_editorial",
        "service_ecosystem_diagram",
        "contextual_usage_illustration",
        "app_analytics_dashboard",
    ),
    "pain_points": (
        "contextual_usage_illustration",
        "business_scenario_editorial",
        "service_ecosystem_diagram",
        "app_analytics_dashboard",
    ),
}

_DEFAULT_BUSINESS_SEQUENCE: tuple[str, ...] = (
    "business_scenario_editorial",
    "service_ecosystem_diagram",
    "app_analytics_dashboard",
    "contextual_usage_illustration",
)

_SCIENTIFIC_SCENE_SEQUENCES: dict[str, tuple[str, ...]] = {
    "cover": (
        "multiscale_pathway_render",
        "clean_3d_mechanism_cutaway",
        "schematic_experimental_rig",
        "microscopy_or_signal_evidence",
    ),
    "closing": (
        "multiscale_pathway_render",
        "clean_3d_mechanism_cutaway",
        "schematic_experimental_rig",
        "microscopy_or_signal_evidence",
    ),
    "experimental_results": (
        "microscopy_or_signal_evidence",
        "clean_3d_mechanism_cutaway",
        "schematic_experimental_rig",
        "multiscale_pathway_render",
    ),
    "market_charts": (
        "microscopy_or_signal_evidence",
        "schematic_experimental_rig",
        "clean_3d_mechanism_cutaway",
        "multiscale_pathway_render",
    ),
    "process_workflow": (
        "schematic_experimental_rig",
        "clean_3d_mechanism_cutaway",
        "microscopy_or_signal_evidence",
        "multiscale_pathway_render",
    ),
}

_DEFAULT_SCIENTIFIC_SEQUENCE: tuple[str, ...] = (
    "clean_3d_mechanism_cutaway",
    "microscopy_or_signal_evidence",
    "schematic_experimental_rig",
    "multiscale_pathway_render",
)

_CONSUMER_SCENE_SEQUENCES: dict[str, tuple[str, ...]] = {
    "cover": (
        "consumer_product_studio",
        "consumer_lifestyle_scene",
        "hero_device_showcase",
    ),
    "closing": (
        "consumer_lifestyle_scene",
        "consumer_product_studio",
        "hero_device_showcase",
    ),
    "pain_points": (
        "consumer_lifestyle_scene",
        "consumer_product_studio",
        "app_ui_feature_screen",
    ),
    "tech_architecture": (
        "consumer_product_studio",
        "app_ui_feature_screen",
        "consumer_lifestyle_scene",
    ),
    "process_workflow": (
        "app_ui_feature_screen",
        "consumer_lifestyle_scene",
        "consumer_product_studio",
    ),
}

_DEFAULT_CONSUMER_SEQUENCE: tuple[str, ...] = (
    "consumer_product_studio",
    "consumer_lifestyle_scene",
    "hero_device_showcase",
    "app_ui_feature_screen",
)

_STYLE_ALIASES: dict[str, str] = {
    "crimson_award": "talent_crimson",
    "teal_lab": "biomed_teal",
    "academic_purple": "quantum_indigo",
    "cobalt_light": "neon_blue",
    "emerald_fresh": "emerald_cyber",
}

NEGATIVE_RULES_DEFAULT = (
    "no text, no Chinese characters, no letters, no numbers, no watermarks, "
    "no white border frame, no 4-panel collage grid, no deformed mechanical limbs"
)

NEGATIVE_RULES_APP = (
    "no garbled text, no gibberish characters, no watermarks, no heavy industrial gears, "
    "no CAD optical wafers, no 4-panel collage grid; real UI screenshots are allowed when marked kind=ui_screenshot"
)


def _strip_middle_dots(text: str) -> str:
    return text.replace("\u00b7", " / ").replace("\u30fb", " / ")


_SOFTWARE_KEYWORDS: tuple[str, ...] = (
    "小程序", "记账", "账单", "预算", "收支", "软件", "saas", "客户端", "界面",
    "移动端", "网页", "前端", "后台", "工作台", "助手", "编辑器", "日历", "待办",
    "社交", "电商", "播放器", "浏览器", "笔记", "打卡", "消费追踪", "看板",
    "dashboard", "mobile", "ios", "android", "webapp", "software", "desktop app",
)

_HARDWARE_KEYWORDS: tuple[str, ...] = (
    "机器人", "具身", "防爆", "机械臂", "芯片", "硅光", "晶圆", "光路", "腔体",
    "传感器", "激光", "雷达", "lidar", "无人机", "巡检", "电网", "管廊", "硬件",
    "装备", "流片", "电机", "材料", "制造", "化工", "矿山", "robot", "actuator",
    "wafer", "photonic", "optics", "hardware", "cpo", "tbps",
)

_BIOMED_KEYWORDS: tuple[str, ...] = (
    "细胞", "肿瘤", "纳米酶", "蛋白", "基因", "临床", "病理", "小鼠", "药物",
    "靶向", "免疫", "生物", "医学", "脑屏障", "cell", "tumor", "protein",
    "clinical", "biomed",
)

_BUSINESS_KEYWORDS: tuple[str, ...] = (
    "商业", "品牌", "营销", "零售", "消费", "金融", "理财", "投资", "运营",
    "服务", "教育", "培训", "文旅", "社区", "增长", "供应链", "咨询",
    "commerce", "retail", "brand", "service",
)

_CONSUMER_HARDWARE_KEYWORDS: tuple[str, ...] = (
    "项圈", "宠物", "智能穿戴", "手环", "手表", "耳机", "音箱", "智能家居",
    "便携", "咖啡机", "美容仪", "智能眼镜", "自行车", "滑板车", "消费电子",
    "家用", "卧室", "户外", "pet", "collar", "wearable", "smartwatch",
    "earbuds", "headphone", "speaker", "gadget", "smart home", "consumer",
    "tracker", "lifestyle", "camera",
)

_SCIENTIFIC_KEYWORDS: tuple[str, ...] = (
    "科研", "学术", "论文", "基金", "国家自然", "实验", "表征", "催化",
    "分子", "光谱", "晶体", "脑科学", "机理", "假说", "对照组", "电化学",
    "hypothesis", "assay", "catalysis", "spectroscopy", "microscopy",
    "molecule", "scientific", "research", "experiment", "nsfc",
)


def classify_visual_domain(
    topic: str,
    feature_texts: list[str] | None = None,
    *,
    mode: str = "flagship_3d",
) -> str:
    """Infer semantic visual domain strictly from user topic and user feature copy (never donor templates)."""
    scores: dict[str, int] = {
        "software_app": 0,
        "hardware_industrial": 0,
        "biomed_wetlab": 0,
        "business_service": 0,
    }

    def _score_blob(text: str, weight: int) -> None:
        low = str(text or "").lower()
        if not low:
            return
        if re.search(r"(?<![a-z])apps?(?![a-z])", low):
            scores["software_app"] += 2 * weight
        for kw in _SOFTWARE_KEYWORDS:
            if kw in low:
                scores["software_app"] += weight
        for kw in _HARDWARE_KEYWORDS:
            if kw in low:
                scores["hardware_industrial"] += weight
        for kw in _BIOMED_KEYWORDS:
            if kw in low:
                scores["biomed_wetlab"] += weight
        for kw in _BUSINESS_KEYWORDS:
            if kw in low:
                scores["business_service"] += weight

    _score_blob(topic, 3)
    for ft in feature_texts or []:
        _score_blob(ft, 1)

    if mode == "scientific":
        if scores["software_app"] >= 3 and scores["software_app"] > max(scores["hardware_industrial"], scores["biomed_wetlab"]):
            return "software_app"
        if scores["biomed_wetlab"] > 0 and scores["biomed_wetlab"] >= scores["hardware_industrial"]:
            return "biomed_wetlab"
        return "scientific_general"

    best_dom = max(
        ("software_app", "hardware_industrial", "biomed_wetlab", "business_service"),
        key=lambda d: scores[d],
    )
    if scores[best_dom] == 0:
        return "business_service"
    return best_dom


def infer_project_archetype(
    topic: str,
    feature_texts: list[str] | None = None,
    *,
    mode: str = "flagship_3d",
) -> str:
    """Infer high-level project archetype: software_saas, consumer_hardware, industrial_deeptech, or scientific_research."""
    scores: dict[str, int] = {
        "software_saas": 0,
        "consumer_hardware": 0,
        "industrial_deeptech": 0,
        "scientific_research": 0,
    }

    def _score_text(text: str, weight: int) -> None:
        low = str(text or "").lower()
        if not low:
            return
        if re.search(r"(?<![a-z])apps?(?![a-z])", low):
            scores["software_saas"] += 2 * weight
        for kw in _SOFTWARE_KEYWORDS:
            if kw in low:
                scores["software_saas"] += weight
        for kw in _CONSUMER_HARDWARE_KEYWORDS:
            if kw in low:
                scores["consumer_hardware"] += weight
        for kw in _HARDWARE_KEYWORDS:
            if kw in low:
                scores["industrial_deeptech"] += weight
        for kw in _BIOMED_KEYWORDS:
            if kw in low:
                scores["scientific_research"] += weight
        for kw in _SCIENTIFIC_KEYWORDS:
            if kw in low:
                scores["scientific_research"] += weight

    _score_text(topic, 3)
    for ft in feature_texts or []:
        _score_text(ft, 1)

    if mode == "scientific":
        if scores["software_saas"] >= 3 and scores["software_saas"] > max(
            scores["scientific_research"], scores["industrial_deeptech"]
        ):
            return "software_saas"
        return "scientific_research"

    best = max(
        ("software_saas", "consumer_hardware", "industrial_deeptech", "scientific_research"),
        key=lambda k: scores[k],
    )
    if scores[best] == 0:
        return "software_saas"
    return best


def _resolve_palette_lock(
    *,
    mode: str,
    style: str,
    anchor_hue: float | None,
    contract_style: str = "",
) -> dict[str, str]:
    eff_mode: StyleMode = "scientific" if mode == "scientific" else "flagship_3d"
    raw_style = (style or "").strip().lower().replace("-", "_")
    if eff_mode == "scientific" and raw_style in ("", "auto", "neon_blue"):
        c_sty = contract_style.strip().lower().replace("-", "_")
        raw_style = c_sty if c_sty in PALETTES and PALETTES[c_sty].mode == "scientific" else "nsfc_navy"
    elif eff_mode == "flagship_3d" and raw_style in ("", "auto"):
        c_sty = contract_style.strip().lower().replace("-", "_")
        raw_style = c_sty if c_sty else "neon_blue"

    mapped_style = _STYLE_ALIASES.get(raw_style, raw_style)

    if anchor_hue is not None:
        h_deg = float(anchor_hue) % 360.0
        if eff_mode == "flagship_3d":
            pri = oklch_to_hex(0.46, 0.14, h_deg)
            pal = derive_custom_palette(pri, mode="flagship_3d")
        else:
            pri = oklch_to_hex(0.38, 0.13, h_deg)
            pal = derive_custom_palette(pri, mode="scientific")
        style_name = mapped_style or pal.name
    elif mapped_style == "crimson_red":
        pal = derive_custom_palette("991B1B", mode="flagship_3d", accent_hex="F59E0B")
        style_name = "crimson_red"
    elif mapped_style == "warm_heritage":
        pal = derive_custom_palette("78350F", mode="flagship_3d", accent_hex="FBBF24")
        style_name = "warm_heritage"
    elif mapped_style in PALETTES:
        pal = PALETTES[mapped_style]
        if eff_mode == "flagship_3d" and pal.mode != "flagship_3d" and not pal.is_dark_stage:
            pal = PALETTES["neon_blue"]
        style_name = pal.name
    else:
        pal = PALETTES["nsfc_navy"] if eff_mode == "scientific" else PALETTES["neon_blue"]
        style_name = pal.name

    is_light = eff_mode == "scientific" or not pal.is_dark_stage
    backdrop_hex = clamp_hex(pal.stage_bg)
    primary_hex = clamp_hex(pal.primary)
    accent_hex = clamp_hex(pal.accent)
    highlight_hex = clamp_hex(pal.highlight)
    return {
        "mode": eff_mode,
        "style": style_name,
        "backdrop_hex": f"#{backdrop_hex}",
        "primary_hex": f"#{primary_hex}",
        "accent_hex": f"#{accent_hex}",
        "highlight_hex": f"#{highlight_hex}",
        "rim_light_hex": f"#{accent_hex}",
        "polarity": "light" if is_light else "dark",
    }


def _select_shot_archetype(
    target_scene: str,
    card_seq_idx: int,
    mode: str,
    *,
    domain: str = "hardware_industrial",
    project_archetype: str = "",
    feature_subject: str = "",
) -> str:
    sc = (target_scene or "general_layout").strip().lower()
    eff_arch = project_archetype or (
        "scientific_research"
        if mode == "scientific" and domain != "software_app"
        else ("software_saas" if domain == "software_app" else "industrial_deeptech")
    )
    feat_low = feature_subject.lower()

    if eff_arch == "scientific_research" or (mode == "scientific" and eff_arch != "software_saas"):
        if any(k in feat_low for k in ("显微", "电镜", "荧光", "信号", "图谱", "实验结果", "microscop", "signal", "data", "plot", "assay")):
            return "microscopy_or_signal_evidence"
        if any(k in feat_low for k in ("装置", "光路", "实验台", "rig", "apparatus", "setup", "bench")):
            return "schematic_experimental_rig"
        seq = _SCIENTIFIC_SCENE_SEQUENCES.get(sc, _DEFAULT_SCIENTIFIC_SEQUENCE)
        return seq[card_seq_idx % len(seq)]

    if eff_arch == "software_saas" or domain == "software_app":
        if any(k in feat_low for k in ("流程", "链路", "架构", "步骤", "闭环", "识别", "转换", "画布", "workflow", "pipeline", "canvas", "architecture", "node")) and sc not in ("cover", "closing"):
            return "product_workflow_diagram"
        if any(k in feat_low for k in ("预算", "看板", "报表", "统计", "净值", "余额", "趋势", "分析", "budget", "analytics", "dashboard", "metric")) and sc not in ("cover",):
            return "app_analytics_dashboard"
        if any(k in feat_low for k in ("痛点", "场景", "日常", "消费", "手工", "咖啡", "生活", "办公", "usage", "scenario")) and sc not in ("cover",):
            return "contextual_usage_illustration"
        if any(k in feat_low for k in ("录入", "记账", "首页", "登录", "弹窗", "截图", "界面", "列表", "账单", "screen", "ui", "console")):
            return "app_ui_feature_screen"
        seq = _SOFTWARE_SCENE_SEQUENCES.get(sc, _DEFAULT_SOFTWARE_SEQUENCE)
        return seq[card_seq_idx % len(seq)]

    if eff_arch == "consumer_hardware":
        if any(k in feat_low for k in ("app", "手机", "小程序", "界面", "看板", "配对", "dashboard", "companion", "screen")):
            return "app_ui_feature_screen"
        if any(k in feat_low for k in ("居家", "户外", "宠物", "佩戴", "生活", "日常", "痛点", "场景", "home", "outdoor", "pet", "lifestyle", "usage", "daily")):
            return "consumer_lifestyle_scene"
        if any(k in feat_low for k in ("外观", "材质", "结构", "工业设计", "产品", "硬件", "design", "product", "studio", "shell")):
            return "consumer_product_studio"
        seq = _CONSUMER_SCENE_SEQUENCES.get(sc, _DEFAULT_CONSUMER_SEQUENCE)
        return seq[card_seq_idx % len(seq)]

    if domain == "business_service" and eff_arch != "industrial_deeptech":
        seq = _BUSINESS_SCENE_SEQUENCES.get(sc, _DEFAULT_BUSINESS_SEQUENCE)
        return seq[card_seq_idx % len(seq)]

    seq = _HARDWARE_SCENE_SEQUENCES.get(sc, _DEFAULT_HARDWARE_SEQUENCE)
    return seq[card_seq_idx % len(seq)]


def _recommended_px(bw: float, bh: float) -> list[int]:
    raw_w = max(1.0, bw * 4.0)
    raw_h = max(1.0, bh * 4.0)
    min_side = min(raw_w, raw_h)
    if min_side < 640.0:
        up = 640.0 / min_side
        raw_w *= up
        raw_h *= up
    max_side = max(raw_w, raw_h)
    if max_side > 2048.0:
        down = 2048.0 / max_side
        raw_w *= down
        raw_h *= down
    return [max(64, int(round(raw_w))), max(64, int(round(raw_h)))]


def _resolve_safe_focal_zone(
    box_pt: tuple[float, float, float, float],
    slots: list[dict[str, Any]],
    slide_size_pt: tuple[float, float],
    target_scene: str,
) -> str:
    bx, by, bw, bh = box_pt
    box_cx = bx + bw * 0.5
    sw, _ = slide_size_pt

    overlapping: list[tuple[float, float]] = []
    vert_band: list[tuple[float, float]] = []
    for sl in slots:
        sbox = sl.get("box_pt")
        if not isinstance(sbox, (list, tuple)) or len(sbox) < 4:
            continue
        sx, sy, sw_s, sh_s = float(sbox[0]), float(sbox[1]), float(sbox[2]), float(sbox[3])
        if sw_s <= 0.0 or sh_s <= 0.0:
            continue
        scx = sx + sw_s * 0.5
        ix0 = max(bx, sx)
        iy0 = max(by, sy)
        ix1 = min(bx + bw, sx + sw_s)
        iy1 = min(by + bh, sy + sh_s)
        if ix1 > ix0 and iy1 > iy0:
            overlapping.append((scx, (ix1 - ix0) * (iy1 - iy0)))
        elif min(by + bh, sy + sh_s) > max(by, sy):
            vert_band.append((scx, sw_s * sh_s))

    if overlapping:
        tot = sum(w for _, w in overlapping)
        w_cx = sum(cx * w for cx, w in overlapping) / max(1e-6, tot)
        rel = (w_cx - box_cx) / max(1.0, bw)
        if rel < -0.06:
            return "center-right"
        if rel > 0.06:
            return "center-left"
        return "center"

    if (bw >= sw * 0.34 or target_scene in ("cover", "closing")) and vert_band:
        tot = sum(w for _, w in vert_band)
        w_cx = sum(cx * w for cx, w in vert_band) / max(1e-6, tot)
        rel = (w_cx - box_cx) / max(1.0, bw)
        if rel < -0.12:
            return "center-right"
        if rel > 0.12:
            return "center-left"

    return "center"


def _extract_user_slide_texts(
    *,
    s_no: int,
    slots: list[dict[str, Any]],
    rw_slides: dict[int, dict[str, Any]],
    brief_slides: list[dict[str, Any]],
) -> tuple[dict[str, str], list[dict[str, str]]]:
    """Return user-supplied rewritten slot texts (`{slot_id: text}`) and brief `units` for slide `s_no`."""
    rw_texts: dict[str, str] = {}
    sl_rw = rw_slides.get(s_no)
    if isinstance(sl_rw, dict):
        for sid, val in (sl_rw.get("slots") or {}).items():
            if isinstance(val, dict):
                txt = str(val.get("t") or val.get("text") or "").strip()
            else:
                txt = str(val or "").strip()
            if txt:
                rw_texts[str(sid)] = _strip_middle_dots(txt)

    b_units: list[dict[str, str]] = []
    if 1 <= s_no <= len(brief_slides):
        bs = brief_slides[s_no - 1]
        if isinstance(bs, dict):
            raw_units = next((bs.get(k) for k in ("units", "cards", "items", "steps") if bs.get(k)), [])
            for item in raw_units or []:
                if isinstance(item, dict):
                    b_units.append({
                        "title": _strip_middle_dots(str(item.get("title") or item.get("name") or "")),
                        "body": _strip_middle_dots(str(item.get("body") or item.get("desc") or "")),
                    })
                elif isinstance(item, str):
                    b_units.append({"title": _strip_middle_dots(item), "body": ""})
    return rw_texts, b_units


_GENERIC_DONOR_NOISE_RE = re.compile(
    r"(在此输入|点击添加|单击此处|请输入|这里输入|更换文字|添加小标题|Lorem ipsum|Donor\d+)",
    re.IGNORECASE,
)


def _resolve_slot_feature_subject(
    *,
    topic: str,
    domain: str,
    project_archetype: str = "",
    target_scene: str,
    card_seq_idx: int,
    total_cards: int,
    box_pt: tuple[float, float, float, float],
    slots: list[dict[str, Any]],
    rw_texts: dict[str, str],
    brief_units: list[dict[str, str]],
    local_context_text: str = "",
) -> str:
    """Resolve what functional subject this picture slot represents before choosing archetype/medium."""
    bx, by, bw, bh = box_pt
    pcx, pcy = bx + bw * 0.5, by + bh * 0.5

    if rw_texts:
        aligned: list[tuple[float, str, str]] = []
        fallback_all: list[tuple[float, str, str]] = []
        for sl in slots:
            sid = str(sl.get("slot_id") or "")
            if sid not in rw_texts:
                continue
            role = str(sl.get("role_hint") or "")
            if role in ("nav_tab", "footer", "slide_kicker"):
                continue
            sbox = sl.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
            sx, sy, sw_s, sh_s = float(sbox[0]), float(sbox[1]), float(sbox[2]), float(sbox[3])
            scx = sx + sw_s * 0.5
            scy = sy + sh_s * 0.5
            dist = math.hypot(scx - pcx, scy - pcy)
            fallback_all.append((dist, role, rw_texts[sid]))
            if role == "slide_title":
                continue
            horiz_overlap = min(bx + bw, sx + sw_s) - max(bx, sx)
            if horiz_overlap >= -24.0 or abs(scx - pcx) <= max(bw * 0.65, 95.0):
                aligned.append((dist, role, rw_texts[sid]))

        aligned.sort(key=lambda item: item[0])
        fallback_all.sort(key=lambda item: item[0])
        pool = aligned if aligned else fallback_all
        card_parts: list[str] = []
        picked_title = False
        picked_body = False
        for _, role, txt in pool:
            if role in ("card_title", "cover_title", "closing_title"):
                if not picked_title:
                    card_parts.append(txt)
                    picked_title = True
            elif role in ("card_body", "cover_subtitle", "closing_subtitle", "kpi_value"):
                if not picked_body:
                    card_parts.append(txt)
                    picked_body = True
            elif not card_parts:
                card_parts.append(txt)
            if picked_title and picked_body:
                break
        if not card_parts and fallback_all:
            card_parts = [fallback_all[0][2]]
        if card_parts:
            return _strip_middle_dots(" / ".join(card_parts))

    if card_seq_idx < len(brief_units):
        u = brief_units[card_seq_idx]
        parts = [p for p in (u.get("title"), u.get("body")) if p]
        if parts:
            return _strip_middle_dots(" / ".join(parts))

    clean_local = _strip_middle_dots(str(local_context_text or "").strip())
    if clean_local and not _GENERIC_DONOR_NOISE_RE.search(clean_local):
        return clean_local

    clean_topic = _strip_middle_dots(topic.strip()) or "当前主题"
    if project_archetype == "consumer_hardware":
        pool_ch = (
            "核心产品工业设计外观与材质细节展示",
            "真实家庭或户外环境中的自然使用场景",
            "配套移动端应用实时监测与交互界面",
        )
        return f"{clean_topic} | {pool_ch[card_seq_idx % len(pool_ch)]}"

    if domain == "software_app" or project_archetype == "software_saas":
        roles_by_scene = {
            "cover": ("核心首页与产品主视觉展示",),
            "pain_points": (
                "传统手动操作繁琐的低效痛点场景",
                "多端信息分散难以实时核对的困扰画面",
                "缺少自动提醒与统计反馈的典型使用难题",
            ),
            "process_workflow": (
                "用户操作输入到智能识别与结果输出的流程图",
                "核心高频交互页面实操截图展示",
                "真实生活场景下的移动端快速操作画面",
            ),
            "market_charts": ("核心指标看板与分类占比分析界面",),
            "experimental_results": ("实时预算监控与状态预警看板界面",),
            "closing": ("产品全端协同总览与行动召唤展示",),
        }
        pool = roles_by_scene.get(
            target_scene,
            (
                "第一核心高频功能界面特写（实操入口与即时状态反馈）",
                "智能处理流转与数据协同流程图",
                "统计看板与关键指标可视化界面",
                "真实使用环境下的自然交互场景图",
            ),
        )
        return f"{clean_topic} | {pool[card_seq_idx % len(pool)]}"

    if domain == "business_service":
        pool = (
            "核心服务场景与客户价值体验呈现",
            "端到端业务流转与运营协作示意图",
            "关键经营看板与转化追踪视图",
            "一线团队或客户真实使用情境",
        )
        return f"{clean_topic} | {pool[card_seq_idx % len(pool)]}"

    if domain in ("biomed_wetlab", "scientific_general"):
        return f"{clean_topic} | 科研机理与实验证据视图 #{card_seq_idx + 1}"

    return f"{clean_topic} | 核心工程系统与技术视角 #{card_seq_idx + 1}"


def _build_prompt_en(
    *,
    topic: str,
    feature_subject: str,
    shot_archetype: str,
    palette_lock: dict[str, str],
    safe_focal_zone: str,
    aspect_ratio: float,
) -> str:
    arch = SHOT_ARCHETYPES[shot_archetype]
    is_sci = palette_lock["mode"] == "scientific"

    raw_subj = _strip_middle_dots((feature_subject or topic).strip())
    words = raw_subj.split()
    if len(words) > 16:
        raw_subj = " ".join(words[:16])
    subject = raw_subj if raw_subj else "modern product workflow"

    if safe_focal_zone == "center-right":
        focal_desc = "Anchor the hero subject in the center-right zone while keeping the left side uncluttered for slide text."
    elif safe_focal_zone == "center-left":
        focal_desc = "Anchor the hero subject in the center-left zone while keeping the right side uncluttered for slide text."
    else:
        focal_desc = "Center the primary subject cleanly inside the frame with balanced breathing room around the outer perimeter."

    med = arch.get("recommended_medium", "hardware_render")
    is_light_pol = palette_lock.get("polarity") == "light"
    if is_sci:
        medium_desc = "studio scientific 3D visualization" if med == "scientific_figure" else "clean light-stage product UI visual"
        lighting = (
            f"Pure clean white studio backdrop ({palette_lock['backdrop_hex']}) with soft high-key diffused "
            f"illumination, crisp ambient occlusion, and refined technical accents in {palette_lock['primary_hex']} "
            f"and {palette_lock['accent_hex']}."
        )
    elif med == "ui_screenshot":
        medium_desc = "high-clarity digital product UI showcase or real application screen capture"
        lighting = (
            f"Crisp frameless product viewport harmonized with stage backdrop ({palette_lock['backdrop_hex']}), "
            f"clean subtle bezel accent in {palette_lock['accent_hex']}, and razor-sharp interface contrast (if supplying a real "
            f"light-mode or dark-mode app screenshot, set kind='ui_screenshot' in rewrite_spec)."
        )
    elif med == "workflow_diagram":
        medium_desc = "modern translucent 2.5D product workflow architecture or node canvas visual"
        lighting = (
            f"Stage backdrop ({palette_lock['backdrop_hex']}) with structured glass/vector nodes, crisp directional flow connectors "
            f"in {palette_lock['accent_hex']}, and highlighted milestone states in {palette_lock['highlight_hex']}."
        )
    elif med == "product_studio_render":
        medium_desc = "clean industrial consumer product studio render"
        lighting = (
            f"Clean studio backdrop calibrated to {palette_lock['backdrop_hex']} with soft diffused key light, "
            f"accurate material texture, and subtle accent trim in {palette_lock['accent_hex']}."
        )
    elif med == "lifestyle_scene":
        medium_desc = "authentic consumer lifestyle usage photography"
        lighting = (
            f"Warm natural daylight or inviting home/outdoor atmosphere harmonized with {palette_lock['backdrop_hex']} "
            f"and subtle environmental accents in {palette_lock['accent_hex']}."
        )
    elif med == "scene_illustration":
        medium_desc = "realistic editorial lifestyle and contextual product photography"
        lighting = (
            f"{'Clean natural studio' if is_light_pol else 'Low-key atmospheric'} lighting calibrated to match "
            f"{palette_lock['backdrop_hex']} stage depth, with natural tones and subtle glow in {palette_lock['accent_hex']}."
        )
    else:
        medium_desc = "cinematic industrial 3D flagship render"
        lighting = (
            f"Seamless deep stage backdrop ({palette_lock['backdrop_hex']}) with sculpted volumetric "
            f"rim light in {palette_lock['rim_light_hex']}, specular highlights in {palette_lock['highlight_hex']}, "
            f"and recessed structural shadow tone in {palette_lock['primary_hex']}."
        )

    prompt = (
        f"High-resolution {medium_desc} depicting {subject}. "
        f"{arch['composition_en']}. "
        f"Optics and perspective: {arch['lens_angle']}. "
        f"Lighting and palette lock: {lighting} "
        f"Focal layout: {focal_desc} "
        f"Deliver edge-to-edge borderless framing matching a {aspect_ratio:.2f}:1 ratio, sharp detail, "
        f"and zero garbled typography."
    )
    return _strip_middle_dots(prompt)


def _build_prompt_zh(
    *,
    topic: str,
    feature_subject: str,
    shot_archetype: str,
    palette_lock: dict[str, str],
    safe_focal_zone: str,
) -> str:
    arch = SHOT_ARCHETYPES[shot_archetype]
    clean_subj = _strip_middle_dots((feature_subject or topic).strip()) or "核心功能视觉呈现"
    zone_zh = {
        "center-right": "主体构图偏中右，左侧保留干净负空间用于排版文字",
        "center-left": "主体构图偏中左，右侧保留干净负空间用于排版文字",
        "center": "核心主体居中呈现，四周保留适当呼吸余量",
    }.get(safe_focal_zone, "核心主体居中呈现")
    if palette_lock["mode"] == "scientific":
        bg_zh = f"纯净学术白底 ({palette_lock['backdrop_hex']})，配 {palette_lock['primary_hex']} 与 {palette_lock['accent_hex']} 学术配色"
    elif arch.get("recommended_medium") == "ui_screenshot":
        bg_zh = (
            f"深邃舞台配色 ({palette_lock['backdrop_hex']}) 承载高清 UI 界面（真实白底/深色 App 截图可标注 kind=ui_screenshot 自动加圆角设备框融合）"
        )
    else:
        bg_zh = f"深邃暗场背景 ({palette_lock['backdrop_hex']})，配 {palette_lock['rim_light_hex']} 轮廓光与 {palette_lock['highlight_hex']} 锐利高光"
    return _strip_middle_dots(
        f"功能内容「{clean_subj}」：{arch['summary_zh']}；{bg_zh}；{zone_zh}；无水痕、无拼图分格、无乱码字符。"
    )


def _load_json_or_dict(val: dict[str, Any] | str | Path | None) -> dict[str, Any] | None:
    if val is None:
        return None
    if isinstance(val, (str, Path)):
        return json.loads(Path(val).read_text(encoding="utf-8"))
    return val


def compile_visual_constraints(
    contract: dict[str, Any],
    *,
    topic: str = "",
    mode: str = "flagship_3d",
    style: str = "neon_blue",
    anchor_hue: float | None = None,
    rewrite_spec: dict[str, Any] | str | Path | None = None,
    brief: dict[str, Any] | str | Path | None = None,
) -> list[dict[str, Any]]:
    """Compile domain- and feature-aware per-slot AI visual briefs and pixel constraints."""
    eff_mode: StyleMode = "scientific" if mode == "scientific" else "flagship_3d"
    rw_obj = _load_json_or_dict(rewrite_spec) or {}
    br_obj = _load_json_or_dict(brief) or {}
    eff_topic = (topic or str(br_obj.get("topic") or contract.get("topic") or "")).strip()

    rw_slides: dict[int, dict[str, Any]] = {}
    raw_rw_sl = rw_obj.get("slides")
    if isinstance(raw_rw_sl, dict):
        for k, v in raw_rw_sl.items():
            if isinstance(v, dict):
                rw_slides[int(k)] = v
    elif isinstance(raw_rw_sl, list):
        for item in raw_rw_sl:
            if isinstance(item, dict) and "slide" in item:
                rw_slides[int(item["slide"])] = item
    brief_slides = list(br_obj.get("slides") or [])

    feature_texts: list[str] = []
    for sl_rw in rw_slides.values():
        for v in (sl_rw.get("slots") or {}).values():
            feature_texts.append(str(v.get("t") or v.get("text") or "") if isinstance(v, dict) else str(v or ""))
    for bsl in brief_slides:
        if isinstance(bsl, dict):
            feature_texts.append(str(bsl.get("title") or ""))
            for u in (bsl.get("units") or []):
                if isinstance(u, dict):
                    feature_texts.append(f"{u.get('title', '')} {u.get('body', '')}")

    domain = classify_visual_domain(eff_topic, feature_texts, mode=eff_mode)
    project_archetype = infer_project_archetype(eff_topic, feature_texts, mode=eff_mode)

    palette_lock = _resolve_palette_lock(
        mode=eff_mode,
        style=style,
        anchor_hue=anchor_hue,
        contract_style=str(contract.get("resolved_style") or ""),
    )

    sw_raw, sh_raw = contract.get("slide_size_pt") or [960.0, 540.0]
    slide_size_pt = (max(1.0, float(sw_raw)), max(1.0, float(sh_raw)))
    slide_area = slide_size_pt[0] * slide_size_pt[1]

    scene_by_slide: dict[int, str] = {}
    for item in contract.get("slide_scenes") or []:
        if isinstance(item, dict) and "slide" in item:
            scene_by_slide[int(item["slide"])] = str(item.get("target_scene") or "")

    constraints: list[dict[str, Any]] = []
    for slide_rec in contract.get("slides") or []:
        s_no = int(slide_rec.get("slide", 0))
        target_scene = (
            scene_by_slide.get(s_no)
            or str(slide_rec.get("target_scene") or "")
            or str(slide_rec.get("slide_communicative_role") or "")
            or ("cover" if s_no == 1 else "general_layout")
        )
        slots = slide_rec.get("slots") or []
        rw_texts, brief_units = _extract_user_slide_texts(
            s_no=s_no,
            slots=slots,
            rw_slides=rw_slides,
            brief_slides=brief_slides,
        )

        candidates = [
            pic
            for pic in (slide_rec.get("replaceable_pics") or [])
            if pic.get("role") in ("content_photo", "cutout_subject_photo") and not pic.get("has_svg_blip")
        ]
        if not candidates:
            continue

        largest_area = max(
            (
                float((p.get("box_pt") or [0, 0, 0, 0])[2]) * float((p.get("box_pt") or [0, 0, 0, 0])[3])
                for p in candidates
            ),
            default=0.0,
        )

        for card_seq_idx, pic in enumerate(candidates):
            raw_box = pic.get("box_pt") or [0.0, 0.0, 240.0, 180.0]
            bx = float(raw_box[0])
            by = float(raw_box[1])
            bw = max(1.0, float(raw_box[2]))
            bh = max(1.0, float(raw_box[3]))
            box_pt = (bx, by, bw, bh)
            box_area = bw * bh

            local_context_text = str(pic.get("local_context_text") or "").strip()
            slide_comm_role = str(pic.get("slide_communicative_role") or target_scene).strip().lower()
            aspect_ratio = round(bw / bh, 3)
            rec_px = _recommended_px(bw, bh)
            feature_subject = _resolve_slot_feature_subject(
                topic=eff_topic,
                domain=domain,
                project_archetype=project_archetype,
                target_scene=slide_comm_role,
                card_seq_idx=card_seq_idx,
                total_cards=len(candidates),
                box_pt=box_pt,
                slots=slots,
                rw_texts=rw_texts,
                brief_units=brief_units,
                local_context_text=local_context_text,
            )
            has_ctx = bool(rw_texts or brief_units or (local_context_text and not _GENERIC_DONOR_NOISE_RE.search(local_context_text)))
            shot_archetype = _select_shot_archetype(
                slide_comm_role,
                card_seq_idx,
                eff_mode,
                domain=domain,
                project_archetype=project_archetype,
                feature_subject=feature_subject if has_ctx else "",
            )
            arch_meta = SHOT_ARCHETYPES[shot_archetype]
            rec_medium = str(arch_meta.get("recommended_medium") or "hardware_render")
            safe_focal_zone = _resolve_safe_focal_zone(box_pt, slots, slide_size_pt, slide_comm_role)

            if eff_mode == "scientific":
                blend_mode = "raw"
            elif rec_medium == "ui_screenshot":
                blend_mode = "ui_device_frame"
            elif (
                box_area >= slide_area * 0.22
                or (slide_comm_role in ("cover", "closing") and (box_area >= largest_area * 0.98 or box_area >= slide_area * 0.14))
            ):
                blend_mode = "stage_vignette"
            else:
                blend_mode = "hud_chamfer_card"

            prompt_en = _build_prompt_en(
                topic=eff_topic,
                feature_subject=feature_subject,
                shot_archetype=shot_archetype,
                palette_lock=palette_lock,
                safe_focal_zone=safe_focal_zone,
                aspect_ratio=aspect_ratio,
            )
            prompt_zh = _build_prompt_zh(
                topic=eff_topic,
                feature_subject=feature_subject,
                shot_archetype=shot_archetype,
                palette_lock=palette_lock,
                safe_focal_zone=safe_focal_zone,
            )

            neg_rules = (
                NEGATIVE_RULES_APP
                if (project_archetype in ("software_saas", "consumer_hardware") or domain in ("software_app", "business_service"))
                else NEGATIVE_RULES_DEFAULT
            )

            constraints.append({
                "slide": s_no,
                "pic_idx": int(pic.get("pic_idx", card_seq_idx)),
                "role": str(pic.get("role") or "content_photo"),
                "is_donor_subject_risk": bool(pic.get("is_donor_subject_risk")),
                "target_scene": target_scene,
                "slide_communicative_role": slide_comm_role,
                "local_context_text": local_context_text,
                "domain": domain,
                "project_archetype": project_archetype,
                "feature_subject": feature_subject,
                "recommended_medium": rec_medium,
                "shot_archetype": shot_archetype,
                "box_pt": [round(bx, 1), round(by, 1), round(bw, 1), round(bh, 1)],
                "aspect_ratio": aspect_ratio,
                "recommended_size_px": rec_px,
                "safe_focal_zone": safe_focal_zone,
                "palette_lock": dict(palette_lock),
                "blend_mode": blend_mode,
                "prompt_en": prompt_en,
                "prompt_zh": prompt_zh,
                "negative_rules": neg_rules,
            })

    return constraints


def compute_dhash_64(im: Image.Image) -> int:
    """Compute a 64-bit horizontal gradient difference hash (dHash) over a 9x8 grayscale thumbnail."""
    gray = im.convert("L").resize((9, 8), Image.Resampling.LANCZOS)
    arr = np.asarray(gray, dtype=np.int16)
    diff = arr[:, 1:] > arr[:, :-1]
    h = 0
    for bit in diff.reshape(-1):
        h = (h << 1) | int(bool(bit))
    return h


def compute_center_dhash_64(im: Image.Image, crop_frac: float = 0.70) -> int:
    """Compute a 64-bit dHash over the center crop (default 70% width x 70% height)."""
    w, h = im.size
    if w < 16 or h < 16:
        return compute_dhash_64(im)
    cw = max(9, int(round(w * crop_frac)))
    ch = max(8, int(round(h * crop_frac)))
    x0 = max(0, (w - cw) // 2)
    y0 = max(0, (h - ch) // 2)
    cropped = im.crop((x0, y0, min(w, x0 + cw), min(h, y0 + ch)))
    return compute_dhash_64(cropped)


def hamming_distance_64(a: int, b: int) -> int:
    """Return Hamming bit distance between two 64-bit integer perceptual hashes."""
    return ((int(a) ^ int(b)) & 0xFFFFFFFFFFFFFFFF).bit_count()


def audit_visual_submission(
    rewrite_spec: dict[str, Any] | str | Path,
    contract: dict[str, Any] | str | Path | None = None,
    *,
    mode: str = "flagship_3d",
    project_archetype: str | None = None,
    neutralized_pics: set[tuple[int, int]] | None = None,
) -> dict[str, Any]:
    """Audit all required content_photo and cutout_subject_photo slots across slides."""
    with tempfile.TemporaryDirectory(prefix="openppt_vv_") as tmp_dir:
        return _verify_visual_assets_with_tmp(
            rewrite_spec,
            contract,
            mode=mode,
            comp_tmp_dir=Path(tmp_dir),
            project_archetype=project_archetype,
            neutralized_pics=neutralized_pics,
        )


def verify_visual_assets(
    rewrite_spec: dict[str, Any] | str | Path,
    contract: dict[str, Any] | str | Path | None = None,
    *,
    mode: str = "flagship_3d",
    project_archetype: str | None = None,
    neutralized_pics: set[tuple[int, int]] | None = None,
) -> dict[str, Any]:
    """Audit all required content_photo & cutout_subject_photo slots (omissions, residue, polarity & UI screenshots)."""
    return audit_visual_submission(
        rewrite_spec,
        contract,
        mode=mode,
        project_archetype=project_archetype,
        neutralized_pics=neutralized_pics,
    )


def _verify_visual_assets_with_tmp(
    rewrite_spec: dict[str, Any] | str | Path,
    contract: dict[str, Any] | str | Path | None,
    *,
    mode: str,
    comp_tmp_dir: Path,
    project_archetype: str | None = None,
    neutralized_pics: set[tuple[int, int]] | None = None,
) -> dict[str, Any]:
    spec = _load_json_or_dict(rewrite_spec) or {}
    c_data = _load_json_or_dict(contract)
    eff_mode = "scientific" if mode == "scientific" else "flagship_3d"
    neutralized_set = set(neutralized_pics or set())

    contract_pic_ar: dict[tuple[int, int], float] = {}
    contract_pic_box: dict[tuple[int, int], tuple[float, float]] = {}
    required_map: dict[tuple[int, int], dict[str, Any]] = {}
    c_topic = ""
    if isinstance(c_data, dict):
        c_topic = str(c_data.get("topic") or "")
        for sl in c_data.get("slides") or []:
            s_no = int(sl.get("slide", 0))
            for pic in sl.get("replaceable_pics") or []:
                p_idx = int(pic.get("pic_idx", -1))
                box = pic.get("box_pt") or [0.0, 0.0, 0.0, 0.0]
                bw, bh = float(box[2]), float(box[3])
                if p_idx >= 0 and bw > 0.0 and bh > 0.0:
                    contract_pic_ar[(s_no, p_idx)] = bw / bh
                    contract_pic_box[(s_no, p_idx)] = (bw, bh)
                if p_idx >= 0 and pic.get("role") in ("content_photo", "cutout_subject_photo") and not pic.get("has_svg_blip"):
                    required_map[(s_no, p_idx)] = pic

    spec_topic = str(spec.get("title") or c_topic or "").strip()
    feature_texts: list[str] = []
    raw_slides = spec.get("slides", {})
    slide_entry_map: dict[int, dict[str, Any]] = {}
    if isinstance(raw_slides, dict):
        for sk, sv in raw_slides.items():
            if isinstance(sv, dict):
                slide_entry_map[int(sk)] = sv
                for v in (sv.get("slots") or {}).values():
                    feature_texts.append(str(v.get("t") or v.get("text") or "") if isinstance(v, dict) else str(v or ""))
    elif isinstance(raw_slides, list):
        for item in raw_slides:
            if isinstance(item, dict) and "slide" in item:
                slide_entry_map[int(item["slide"])] = item
                for v in (item.get("slots") or {}).values():
                    feature_texts.append(str(v.get("t") or v.get("text") or "") if isinstance(v, dict) else str(v or ""))

    eff_archetype = project_archetype or infer_project_archetype(spec_topic, feature_texts, mode=eff_mode)
    is_app_domain = (
        eff_archetype == "software_saas"
        or classify_visual_domain(spec_topic, feature_texts, mode=eff_mode) in ("software_app", "business_service")
    )
    style_hint = str(spec.get("style") or (c_data.get("resolved_style") if isinstance(c_data, dict) else "") or "")
    resolved_pal = get_palette(style_hint or ("nsfc_navy" if eff_mode == "scientific" else "neon_blue"), mode=eff_mode)
    is_light_stage = (
        eff_mode == "scientific"
        or str(spec.get("stage_polarity") or "").strip().lower() == "light"
        or (bool(style_hint) and not resolved_pal.is_dark_stage)
    )

    errors: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    replaced_slots: list[dict[str, Any]] = []
    hidden_slots: list[dict[str, Any]] = []
    omitted_slots: list[dict[str, Any]] = []
    checked_images = 0
    checked_screenshots = 0
    seen_entries: list[dict[str, Any]] = []

    def _audit_submitted_pic(s_no: int, pic_idx: int, pv: Any) -> None:
        nonlocal checked_images, checked_screenshots
        src_raw = str(pv.get("src") or "").strip() if isinstance(pv, dict) else str(pv or "").strip()
        explicit_kind = (
            str(pv.get("kind") or pv.get("asset_kind") or "").strip().lower()
            if isinstance(pv, dict)
            else ""
        )
        fit_mode = str(pv.get("fit") or "cover").strip().lower() if isinstance(pv, dict) else "cover"
        comp_raw = str(pv.get("component") or "").strip() if isinstance(pv, dict) else ""
        comp_sig: tuple[str, str] | None = None
        if comp_raw:
            comp_short = comp_raw.split(":", 1)[-1].strip().lower()
            props_val = dict(pv.get("props") or {}) if isinstance(pv, dict) and isinstance(pv.get("props"), dict) else {}
            canonical_props_sig = json.dumps(
                props_val,
                sort_keys=True,
                ensure_ascii=False,
                separators=(",", ":"),
                default=str,
            )
            comp_sig = (comp_short, canonical_props_sig)
        if not src_raw and comp_raw:
            try:
                from ..components.registry import render_visual_component

                slot_ar = contract_pic_ar.get((s_no, pic_idx), 1.6)
                target_w = max(960, min(2000, int(round(1000 * slot_ar))))
                comp_style = str(
                    spec.get("style")
                    or (c_data.get("resolved_style") if isinstance(c_data, dict) else None)
                    or ("nsfc_navy" if eff_mode == "scientific" else "neon_blue")
                )
                comp_short = comp_raw.split(":", 1)[-1].lower()
                props_val = dict(pv.get("props") or {}) if isinstance(pv.get("props"), dict) else {}
                comp_png = comp_tmp_dir / f"vv_s{s_no:02d}_p{pic_idx:02d}_{comp_short}.png"
                render_visual_component(
                    comp_raw,
                    props_val,
                    style=comp_style,
                    mode=eff_mode,
                    out_path=comp_png,
                    size=(target_w, 1000),
                    slot_box_pt=contract_pic_box.get((s_no, pic_idx)),
                )
                src_raw = str(comp_png)
                if not explicit_kind and comp_short == "ui_dashboard":
                    raw_ls = props_val.get("light_surface")
                    if raw_ls is None or bool(raw_ls):
                        explicit_kind = "ui_screenshot"
            except Exception as exc:
                errors.append({
                    "type": "invalid_visual_component",
                    "slide": s_no,
                    "pic_idx": pic_idx,
                    "component": comp_raw,
                    "message": f"Failed to render declarative component {comp_raw!r}: {exc}",
                })
                return
        checked_images += 1
        img_path = Path(src_raw) if src_raw else None
        if img_path is None or not img_path.is_file():
            errors.append({
                "type": "missing_file",
                "slide": s_no,
                "pic_idx": pic_idx,
                "src": src_raw,
                "message": f"Image file does not exist: {src_raw!r}",
            })
            return

        try:
            with Image.open(img_path) as im:
                im.load()
                w_px, h_px = im.size
                gray_arr = np.asarray(im.convert("L"), dtype=np.float32)
                gray_std = float(gray_arr.std())
                edge_mean = float(
                    np.abs(gray_arr[:, 1:] - gray_arr[:, :-1]).mean()
                    + np.abs(gray_arr[1:, :] - gray_arr[:-1, :]).mean()
                ) if min(w_px, h_px) >= 4 else 0.0

                stem_low = img_path.stem.lower()
                is_ui_screenshot = (
                    explicit_kind in ("ui_screenshot", "screenshot", "app_ui", "web_ui", "dashboard")
                    or any(tok in stem_low for tok in ("screenshot", "ui_screen", "app_ui", "dashboard", "界面截图"))
                    or (
                        eff_archetype == "software_saas"
                        and min(w_px, h_px) >= 240
                        and (
                            (h_px / max(1.0, float(w_px))) >= 1.48
                            or (edge_mean >= 3.5 and gray_std >= 18.0)
                        )
                    )
                    or (is_app_domain and (h_px / max(1.0, float(w_px))) >= 1.48 and min(w_px, h_px) >= 240)
                )

                if is_ui_screenshot:
                    checked_screenshots += 1
                    if min(w_px, h_px) < 200 or (gray_std < 5.0 and edge_mean < 1.5):
                        errors.append({
                            "type": "low_resolution_or_blank",
                            "slide": s_no,
                            "pic_idx": pic_idx,
                            "src": src_raw,
                            "kind": "ui_screenshot",
                            "size_px": [w_px, h_px],
                            "gray_std": round(gray_std, 2),
                            "message": (
                                f"UI screenshot resolution {w_px}x{h_px} or visual structure std {gray_std:.2f} "
                                f"below minimum threshold (min_dim>=200, non-blank UI details)."
                            ),
                        })
                elif min(w_px, h_px) < 320 or gray_std < 8.0:
                    errors.append({
                        "type": "low_resolution_or_blank",
                        "slide": s_no,
                        "pic_idx": pic_idx,
                        "src": src_raw,
                        "size_px": [w_px, h_px],
                        "gray_std": round(gray_std, 2),
                        "message": (
                            f"Image resolution {w_px}x{h_px} or contrast std {gray_std:.2f} "
                            f"below minimum threshold (min_dim>=320, std>=8.0)."
                        ),
                    })

                dhash = compute_dhash_64(im)
                center_dhash = compute_center_dhash_64(im, 0.70)
                for prev in seen_entries:
                    prev_s = prev["slide"]
                    prev_p = prev["pic_idx"]
                    if (prev_s, prev_p) == (s_no, pic_idx):
                        continue
                    prev_comp_sig = prev["comp_sig"]
                    dist = hamming_distance_64(dhash, prev["dhash"])
                    center_dist = hamming_distance_64(center_dhash, prev["center_dhash"])
                    if comp_sig is not None and prev_comp_sig is not None:
                        is_dup = comp_sig == prev_comp_sig
                    else:
                        is_dup = dist <= 4 and center_dist <= 5
                    if is_dup:
                        errors.append({
                            "type": "duplicate_lazy_reuse",
                            "slide": s_no,
                            "pic_idx": pic_idx,
                            "src": src_raw,
                            "duplicate_of": {"slide": prev_s, "pic_idx": prev_p},
                            "hamming_distance": dist,
                            "center_hamming_distance": center_dist,
                            "message": (
                                f"Image is perceptually identical (dHash distance {dist}, center distance {center_dist}) "
                                f"to slide {prev_s} pic {prev_p}."
                            ),
                        })
                        break
                seen_entries.append({
                    "slide": s_no,
                    "pic_idx": pic_idx,
                    "dhash": dhash,
                    "center_dhash": center_dhash,
                    "comp_sig": comp_sig,
                })

                if not is_ui_screenshot:
                    rgba = np.asarray(im.convert("RGBA"), dtype=np.uint8)
                    if not is_light_stage:
                        bh_px = max(1, int(round(h_px * 0.10)))
                        bw_px = max(1, int(round(w_px * 0.10)))
                        border_mask = np.zeros((h_px, w_px), dtype=bool)
                        border_mask[:bh_px, :] = True
                        border_mask[-bh_px:, :] = True
                        border_mask[:, :bw_px] = True
                        border_mask[:, -bw_px:] = True
                        border_px = rgba[border_mask]
                        opaque_border = border_px[border_px[:, 3] >= 200]
                        if len(opaque_border) > 0:
                            white_frac = float(
                                (
                                    (opaque_border[:, 0] > 232)
                                    & (opaque_border[:, 1] > 232)
                                    & (opaque_border[:, 2] > 232)
                                ).mean()
                            )
                            if white_frac > 0.55:
                                errors.append({
                                    "type": "polarity_white_bg_clash",
                                    "slide": s_no,
                                    "pic_idx": pic_idx,
                                    "src": src_raw,
                                    "white_border_frac": round(white_frac, 3),
                                    "message": (
                                        f"White sticker border ({white_frac:.1%} opaque border > 232) "
                                        f"clashes with flagship_3d dark stage (use dark backdrop or mark UI captures with kind='ui_screenshot')."
                                    ),
                                })
                    else:
                        opaque_all = rgba[rgba[..., 3] >= 200]
                        px_rgb = opaque_all[:, :3] if len(opaque_all) > 0 else rgba[..., :3].reshape(-1, 3)
                        dark_frac = float((px_rgb.max(axis=1) < 28).mean())
                        if dark_frac > 0.72:
                            errors.append({
                                "type": "polarity_dark_bg_clash",
                                "slide": s_no,
                                "pic_idx": pic_idx,
                                "src": src_raw,
                                "dark_pixel_frac": round(dark_frac, 3),
                                "message": (
                                    f"Dark background ({dark_frac:.1%} pixels < 28) "
                                    f"clashes with scientific light stage."
                                ),
                            })

                if (s_no, pic_idx) in contract_pic_ar and not (is_ui_screenshot or fit_mode == "contain"):
                    slot_ar = contract_pic_ar[(s_no, pic_idx)]
                    img_ar = w_px / max(1.0, float(h_px))
                    rel_diff = abs(img_ar - slot_ar) / max(0.1, slot_ar)
                    if rel_diff > 0.65:
                        warnings.append({
                            "type": "aspect_ratio_mismatch",
                            "slide": s_no,
                            "pic_idx": pic_idx,
                            "image_ar": round(img_ar, 3),
                            "slot_ar": round(slot_ar, 3),
                            "message": f"Image aspect {img_ar:.2f} differs strongly from slot aspect {slot_ar:.2f}.",
                        })
        except Exception as exc:
            errors.append({
                "type": "low_resolution_or_blank",
                "slide": s_no,
                "pic_idx": pic_idx,
                "src": src_raw,
                "message": f"Failed to decode image: {exc}",
            })

    visited_keys: set[tuple[int, int]] = set()
    for s_no, p_idx in sorted(required_map):
        visited_keys.add((s_no, p_idx))
        pic_meta = required_map[(s_no, p_idx)]
        pic_role = str(pic_meta.get("role") or "content_photo")
        sl_spec = slide_entry_map.get(s_no) or {}
        hide_pics = {int(x) for x in (sl_spec.get("hide_pics") or [])}
        keep_pics = {int(x) for x in (sl_spec.get("keep_pics") or [])}
        motif_displaced: set[int] = set()
        for cm in (sl_spec.get("craft_motifs") or []):
            if isinstance(cm, dict):
                for rpi in (cm.get("replace_pic_idxs") or []):
                    try:
                        motif_displaced.add(int(rpi))
                    except (TypeError, ValueError):
                        pass
        pics_raw = sl_spec.get("pics") or {}
        pics_norm = {int(k): v for k, v in pics_raw.items()} if isinstance(pics_raw, dict) else {}

        if p_idx in hide_pics:
            hidden_slots.append({"slide": s_no, "pic_idx": p_idx, "role": pic_role, "reason": "hide_pics"})
            continue
        if p_idx in motif_displaced:
            hidden_slots.append({"slide": s_no, "pic_idx": p_idx, "role": pic_role, "reason": "replaced_by_craft_motif"})
            continue
        if (s_no, p_idx) in neutralized_set:
            hidden_slots.append({"slide": s_no, "pic_idx": p_idx, "role": pic_role, "reason": "neutralized_donor_residue"})
            continue
        if p_idx in keep_pics:
            hidden_slots.append({"slide": s_no, "pic_idx": p_idx, "role": pic_role, "reason": "explicitly_kept"})
            continue
        if p_idx in pics_norm:
            pv = pics_norm[p_idx]
            if isinstance(pv, dict) and pv.get("hide"):
                hidden_slots.append({"slide": s_no, "pic_idx": p_idx, "role": pic_role, "reason": "pic_hide"})
                continue
            replaced_slots.append({"slide": s_no, "pic_idx": p_idx, "role": pic_role})
            _audit_submitted_pic(s_no, p_idx, pv)
        else:
            omitted_slots.append({"slide": s_no, "pic_idx": p_idx, "role": pic_role})
            if pic_role == "cutout_subject_photo":
                errors.append({
                    "type": "unreplaced_donor_residue",
                    "slide": s_no,
                    "pic_idx": p_idx,
                    "role": pic_role,
                    "message": (
                        f"Slide {s_no} pic {p_idx} is a cutout_subject_photo donor residue that was neither "
                        f"replaced in pics, hidden in hide_pics, nor neutralized."
                    ),
                })
            else:
                errors.append({
                    "type": "omitted_content_photo",
                    "slide": s_no,
                    "pic_idx": p_idx,
                    "role": pic_role,
                    "message": (
                        f"Slide {s_no} pic {p_idx} is a required content_photo slot that was neither "
                        f"replaced in pics nor declared in hide_pics."
                    ),
                })

    for s_no in sorted(slide_entry_map):
        sl_spec = slide_entry_map[s_no]
        hide_pics = {int(x) for x in (sl_spec.get("hide_pics") or [])}
        pics_raw = sl_spec.get("pics") or {}
        if not isinstance(pics_raw, dict):
            continue
        for pk, pv in sorted(pics_raw.items(), key=lambda kv: int(kv[0])):
            pic_idx = int(pk)
            if (s_no, pic_idx) in visited_keys:
                continue
            visited_keys.add((s_no, pic_idx))
            if pic_idx in hide_pics or (isinstance(pv, dict) and pv.get("hide")):
                hidden_slots.append({"slide": s_no, "pic_idx": pic_idx, "role": "custom", "reason": "hide_pics"})
                continue
            replaced_slots.append({"slide": s_no, "pic_idx": pic_idx, "role": "custom"})
            _audit_submitted_pic(s_no, pic_idx, pv)

    return {
        "project_archetype": eff_archetype,
        "checked_images": checked_images,
        "checked_screenshots": checked_screenshots,
        "required_slots_count": len(required_map),
        "replaced_slots_count": len(replaced_slots),
        "hidden_slots_count": len(hidden_slots),
        "omitted_slots_count": len(omitted_slots),
        "replaced": replaced_slots,
        "explicitly_hidden_or_neutralized": hidden_slots,
        "unreplaced_donor_residue": omitted_slots,
        "replaced_slots": replaced_slots,
        "hidden_slots": hidden_slots,
        "omitted_slots": omitted_slots,
        "visual_issues": len(errors),
        "errors": errors,
        "warnings": warnings,
    }

"""Unified OpenPPT Component Registry covering visual cards, 3D charts, and Craft Motifs."""
from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from typing import Any, Callable

from lxml import etree as ET

from ..library.loader import load_motif_xml, load_motifs_index
from ..ooxml.motif_reflow import instantiate_motif_grid, pack_shapes_as_group
from ..ooxml.package import P
from ..ooxml.typography import substitute_cjk_or_latin_font
from ..palettes import get_palette
from .visual_cards import (
    render_arch_blueprint,
    render_metric_spotlight,
    render_ui_dashboard,
    render_workflow_loop,
    sanitize_middle_dots,
    sanitize_props,
)

_FALLBACK_CHART_TYPES: tuple[str, ...] = (
    "cylinder_3d",
    "column_3d",
    "bar_3d",
    "stacked_column_3d",
    "percent_stacked_column_3d",
    "cone_3d",
    "pyramid_3d",
    "pie_3d",
    "area_3d",
)

_VISUAL_RENDERERS: dict[str, Callable[..., bytes]] = {
    "ui_dashboard": render_ui_dashboard,
    "arch_blueprint": render_arch_blueprint,
    "workflow_loop": render_workflow_loop,
    "metric_spotlight": render_metric_spotlight,
}

_CHART_DISPLAY_NAMES: dict[str, tuple[str, str]] = {
    "cylinder_3d": ("3D 圆柱柱状图 (Cylinder 3D)", "Volumetric 3D cylinder column chart with optional pedestal and peak callout."),
    "column_3d": ("3D 棱柱柱状图 (Column 3D)", "Clustered 3D column chart for multi-series quantitative comparison."),
    "bar_3d": ("3D 横向条形图 (Bar 3D)", "Horizontal 3D bar chart suited for ranked benchmarks and long category labels."),
    "stacked_column_3d": ("3D 堆叠柱状图 (Stacked Column 3D)", "3D stacked column chart showing part-to-whole totals across categories."),
    "percent_stacked_column_3d": ("3D 百分比堆叠柱状图 (100% Stacked Column 3D)", "100% normalized 3D stacked column chart comparing share proportions."),
    "cone_3d": ("3D 圆锥柱状图 (Cone 3D)", "Tapering 3D cone chart emphasizing peak breakthroughs and milestone growth."),
    "pyramid_3d": ("3D 金字塔柱状图 (Pyramid 3D)", "Faceted 3D pyramid chart highlighting hierarchical scaling across tiers."),
    "pie_3d": ("3D 立体饼图 (Pie 3D)", "Single-series 3D tilted pie chart visualizing composition shares."),
    "area_3d": ("3D 立体面积图 (Area 3D)", "Layered 3D ribbon area chart depicting continuous trend evolution."),
    "column_2d": ("出版级 2D 分组柱状图 (Column 2D)", "Crisp 2D grouped column chart suited for scientific benchmarks and clean SaaS decks."),
    "bar_2d": ("出版级 2D 横向条形图 (Bar 2D)", "Clean 2D horizontal bar chart for precise category rankings and exact comparisons."),
    "line_2d": ("出版级 2D 折线标记图 (Line 2D)", "High-precision 2D line chart with markers and distinct series colors for temporal or ablation trends."),
    "stacked_column_2d": ("出版级 2D 堆叠柱状图 (Stacked Column 2D)", "Clean 2D 100%-overlap stacked column chart for composition breakdown."),
    "area_2d": ("出版级 2D 趋势面积图 (Area 2D)", "Clean 2D layered area chart for trajectory comparison without 3D distortion."),
    "doughnut_2d": ("出版级 2D 环形占比图 (Doughnut 2D)", "Minimalist 2D doughnut chart for crisp proportional summaries on light or SaaS slides."),
}


def _normalize_mode(mode: str | None) -> str:
    low = str(mode or "flagship_3d").strip().lower()
    if low in ("scientific", "academic", "sci", "light"):
        return "scientific"
    return "flagship_3d"


def _get_chart_types_all() -> tuple[str, ...]:
    try:
        from ..ir import CHART_TYPES_ALL

        if CHART_TYPES_ALL:
            return tuple(str(ct) for ct in CHART_TYPES_ALL)
    except Exception:
        pass
    return _FALLBACK_CHART_TYPES


def _visual_card_catalog() -> list[dict[str, Any]]:
    return [
        {
            "component_id": "ui_dashboard",
            "category": "visual_card",
            "name": "智能监测 UI 仪表盘 (UI Dashboard)",
            "description": "High-resolution SaaS/HUD application dashboard featuring KPI strip, smooth Catmull-Rom spline area chart, and real-time event timeline.",
            "supported_modes": ["flagship_3d", "scientific"],
            "default_size": [1600, 1000],
            "schema": {
                "type": "object",
                "properties": {
                    "title": {"type": "string", "description": "Top application header title"},
                    "status_badge": {"type": "string", "description": "Live status pill in top-right header"},
                    "light_surface": {"type": "boolean", "default": True, "description": "True for clean SaaS light UI surface; False for dark HUD"},
                    "kpis": {
                        "type": "array",
                        "minItems": 2,
                        "maxItems": 4,
                        "items": {
                            "type": "object",
                            "properties": {
                                "label": {"type": "string"},
                                "value": {"type": "string"},
                                "delta": {"type": "string"},
                                "progress": {"type": "number", "minimum": 0.0, "maximum": 1.0},
                            },
                            "required": ["label", "value"],
                        },
                    },
                    "chart_title": {"type": "string"},
                    "series_label": {"type": "string"},
                    "points": {
                        "type": "array",
                        "minItems": 2,
                        "items": {
                            "type": "object",
                            "properties": {
                                "label": {"type": "string"},
                                "value": {"type": "number"},
                            },
                            "required": ["label", "value"],
                        },
                    },
                    "alerts_title": {"type": "string"},
                    "alerts": {
                        "type": "array",
                        "minItems": 1,
                        "maxItems": 5,
                        "items": {
                            "type": "object",
                            "properties": {
                                "title": {"type": "string"},
                                "meta": {"type": "string"},
                                "status": {"type": "string"},
                                "level": {"type": "string", "enum": ["ok", "warn", "alert"]},
                            },
                            "required": ["title"],
                        },
                    },
                },
                "required": ["title", "kpis", "points"],
                "additionalProperties": True,
            },
            "example": {
                "title": "智能算力调度与质检控制台",
                "status_badge": "LIVE | 节点健康度 99.8%",
                "light_surface": True,
                "kpis": [
                    {"label": "日均推理请求", "value": "142.8 万", "delta": "+21.4%", "progress": 0.88},
                    {"label": "端到端 P99 延迟", "value": "11.4 ms", "delta": "-18.2%", "progress": 0.82},
                    {"label": "模型一次通过率", "value": "99.42%", "delta": "+1.6%", "progress": 0.99},
                    {"label": "集群算力利用率", "value": "84.6%", "delta": "+6.8%", "progress": 0.85},
                ],
                "chart_title": "多模态推理吞吐趋势监控",
                "series_label": "QPS 实时峰值",
                "points": [
                    {"label": "08:00", "value": 420},
                    {"label": "10:00", "value": 680},
                    {"label": "12:00", "value": 615},
                    {"label": "14:00", "value": 890},
                    {"label": "16:00", "value": 1040},
                    {"label": "18:00", "value": 965},
                    {"label": "20:00", "value": 1180},
                ],
                "alerts": [
                    {"title": "TensorRT 引擎自动完成算子融合优化", "meta": "3 分钟前 | 华东集群 A", "status": "已生效", "level": "ok"},
                    {"title": "边缘网关 04 批次队列出现轻微积压", "meta": "12 分钟前 | 华南节点", "status": "预警", "level": "warn"},
                    {"title": "全链路一致性回归评测全部通过", "meta": "35 分钟前 | 评测流水线", "status": "通过", "level": "ok"},
                    {"title": "冷备份节点切换演练时延超阈值告警", "meta": "1 小时前 | 容灾演练", "status": "已处理", "level": "alert"},
                ],
            },
        },
        {
            "component_id": "arch_blueprint",
            "category": "visual_card",
            "name": "分层系统架构蓝图 (Architecture Blueprint)",
            "description": "Layered horizontal swimlane architecture diagram with data-bus arrows and optional vertical governance side pillar.",
            "supported_modes": ["flagship_3d", "scientific"],
            "default_size": [1600, 1000],
            "schema": {
                "type": "object",
                "properties": {
                    "title": {"type": "string"},
                    "subtitle": {"type": "string"},
                    "layers": {
                        "type": "array",
                        "minItems": 2,
                        "maxItems": 4,
                        "items": {
                            "type": "object",
                            "properties": {
                                "name": {"type": "string"},
                                "nodes": {
                                    "type": "array",
                                    "items": {"type": "string"},
                                },
                            },
                            "required": ["name", "nodes"],
                        },
                    },
                    "side_pillar": {
                        "type": "object",
                        "properties": {
                            "title": {"type": "string"},
                            "items": {"type": "array", "items": {"type": "string"}},
                        },
                    },
                },
                "required": ["title", "layers"],
                "additionalProperties": True,
            },
            "example": {
                "title": "新一代大模型智能体平台总体架构",
                "subtitle": "分层解耦 | 高并发编排 | 全链路可观测",
                "layers": [
                    {"name": "应用交互层", "nodes": ["多端工作台", "可视化编排画布", "API 开放网关", "审计看板"]},
                    {"name": "核心引擎层", "nodes": ["任务规划路由", "多模态工具总线", "长短时记忆库", "策略沙盒"]},
                    {"name": "算力底座层", "nodes": ["异构 GPU 集群", "分布式 KV 缓存", "向量检索引擎"]},
                ],
                "side_pillar": {
                    "title": "安全与治理底座",
                    "items": ["零信任权限校验", "合规内容过滤", "全链路 Trace 追踪", "弹性故障自愈"],
                },
            },
        },
        {
            "component_id": "workflow_loop",
            "category": "visual_card",
            "name": "闭环协同工作流图 (Workflow Loop)",
            "description": "Horizontal progression workflow stages linked by directional chevrons and a closed-loop return feedback arc.",
            "supported_modes": ["flagship_3d", "scientific"],
            "default_size": [1600, 1000],
            "schema": {
                "type": "object",
                "properties": {
                    "title": {"type": "string"},
                    "subtitle": {"type": "string"},
                    "loop_label": {"type": "string"},
                    "steps": {
                        "type": "array",
                        "minItems": 3,
                        "maxItems": 5,
                        "items": {
                            "type": "object",
                            "properties": {
                                "index": {"type": "string"},
                                "title": {"type": "string"},
                                "detail": {"type": "string"},
                                "metric": {"type": "string"},
                            },
                            "required": ["title", "detail"],
                        },
                    },
                },
                "required": ["title", "steps"],
                "additionalProperties": True,
            },
            "example": {
                "title": "数据驱动的算法持续迭代闭环",
                "subtitle": "自动化采集 | 基准评测 | 线上反馈回流",
                "loop_label": "线上长尾难例自动回流驱动模型周级自进化",
                "steps": [
                    {"index": "01", "title": "多模态数据治理", "detail": "自动化去重清洗、异常样本过滤与语义标注对齐", "metric": "99.6% 纯度"},
                    {"index": "02", "title": "分布式微调训练", "detail": "混合精度并行加速与低秩自适应参数高效微调", "metric": "3.8x 提速"},
                    {"index": "03", "title": "多维基准门禁", "detail": "自动化回归评测、幻觉率检测与安全边界校验", "metric": "98.2% 达标"},
                    {"index": "04", "title": "灰度发布与监控", "detail": "渐进式流量切分与实时指标异常自动回滚保护", "metric": "0 线上故障"},
                ],
            },
        },
        {
            "component_id": "metric_spotlight",
            "category": "visual_card",
            "name": "核心指标聚光辐射图 (Metric Spotlight)",
            "description": "Concentric glowing hub-and-satellite visual spotlight linking a core benchmark to 3-4 orbital performance cards.",
            "supported_modes": ["flagship_3d", "scientific"],
            "default_size": [1600, 1000],
            "schema": {
                "type": "object",
                "properties": {
                    "title": {"type": "string"},
                    "subtitle": {"type": "string"},
                    "center_badge": {"type": "string"},
                    "center_value": {"type": "string"},
                    "center_label": {"type": "string"},
                    "satellites": {
                        "type": "array",
                        "minItems": 2,
                        "maxItems": 6,
                        "items": {
                            "type": "object",
                            "properties": {
                                "title": {"type": "string"},
                                "value": {"type": "string"},
                                "detail": {"type": "string"},
                            },
                            "required": ["title", "value"],
                        },
                    },
                },
                "required": ["title", "center_value", "satellites"],
                "additionalProperties": True,
            },
            "example": {
                "title": "新一代光子计算芯片实测核心指标",
                "subtitle": "系统级实测吞吐与能效对比",
                "center_badge": "BENCHMARK CORE",
                "center_value": "4.6x",
                "center_label": "端到端综合能效跃升",
                "satellites": [
                    {"title": "峰值算力吞吐", "value": "1,280 TOPS", "detail": "多波长并行矩阵乘累加实测结果"},
                    {"title": "单比特能耗", "value": "0.38 pJ/bit", "detail": "较传统电互联方案功耗下降 74%"},
                    {"title": "片内传输时延", "value": "1.9 ns", "detail": "全光波导直连消除跨时钟域等待"},
                    {"title": "推理精度保持", "value": "99.7%", "detail": "在标准视觉与语言基准上无损收敛"},
                ],
            },
        },
    ]


def _chart_3d_schema() -> dict[str, Any]:
    chart_types = list(_get_chart_types_all())
    return {
        "type": "object",
        "properties": {
            "chart_type": {"type": "string", "enum": chart_types},
            "title": {"type": "string", "description": "Chart header title"},
            "unit": {"type": "string", "description": "Axis measurement unit (e.g. %, ms, Tbps)"},
            "categories": {"type": "array", "minItems": 1, "items": {"type": "string"}},
            "series": {
                "type": "array",
                "minItems": 1,
                "items": {
                    "type": "object",
                    "properties": {
                        "name": {"type": "string"},
                        "values": {"type": "array", "items": {"type": "number"}},
                    },
                    "required": ["name", "values"],
                },
            },
            "peak_callout": {
                "oneOf": [{"type": "boolean"}, {"type": "string"}],
                "default": True,
                "description": "True auto-formats max value; string overrides badge text",
            },
            "show_pedestal": {"type": "boolean", "default": True},
            "show_trend_arrow": {
                "oneOf": [{"type": "boolean"}, {"type": "string", "enum": ["auto"]}],
                "default": "auto",
            },
        },
        "required": ["chart_type", "categories", "series"],
        "additionalProperties": True,
    }


def _chart_3d_example(chart_type: str) -> dict[str, Any]:
    if chart_type in ("pie_3d", "doughnut_2d"):
        return {
            "chart_type": chart_type,
            "title": "核心业务算力资源占比分布",
            "unit": "%",
            "categories": ["推理服务", "预训练集群", "多模态检索", "仿真验证"],
            "series": [{"name": "资源占比", "values": [42.0, 28.0, 18.0, 12.0]}],
            "peak_callout": True,
            "show_pedestal": not chart_type.endswith("_2d"),
            "show_trend_arrow": False,
        }
    if chart_type in ("stacked_column_3d", "percent_stacked_column_3d", "area_3d", "stacked_column_2d", "area_2d"):
        return {
            "chart_type": chart_type,
            "title": "各季度系统吞吐构成演进对比",
            "unit": "Gbps",
            "categories": ["Q1", "Q2", "Q3", "Q4"],
            "series": [
                {"name": "核心计算引擎", "values": [32.0, 48.0, 64.0, 82.0]},
                {"name": "边缘协同节点", "values": [18.0, 24.0, 31.0, 44.0]},
            ],
            "peak_callout": True,
            "show_pedestal": not chart_type.endswith("_2d"),
            "show_trend_arrow": False if chart_type.endswith("_2d") else "auto",
        }
    return {
        "chart_type": chart_type,
        "title": "核心性能指标代际跃升实测",
        "unit": "TOPS",
        "categories": ["V1.0 基线", "V2.0 优化", "V3.0 并行", "V4.0 旗舰"],
        "series": [
            {"name": "实测性能", "values": [120.0, 245.0, 410.0, 680.0]},
            {"name": "行业均值", "values": [95.0, 150.0, 210.0, 290.0]},
        ],
        "peak_callout": True,
        "show_pedestal": not chart_type.endswith("_2d"),
        "show_trend_arrow": False if chart_type.endswith("_2d") else "auto",
    }


def _chart_3d_catalog() -> list[dict[str, Any]]:
    schema = _chart_3d_schema()
    out: list[dict[str, Any]] = []
    for ct in _get_chart_types_all():
        is_2d = ct.endswith("_2d")
        disp_name, desc = _CHART_DISPLAY_NAMES.get(
            ct, (f"图表 ({ct})", f"Native editable OOXML chart component ({ct}).")
        )
        out.append(
            {
                "component_id": ct,
                "category": "chart_3d",
                "dimension": "2d" if is_2d else "3d",
                "name": sanitize_middle_dots(disp_name),
                "description": sanitize_middle_dots(desc),
                "supported_modes": ["flagship_3d", "scientific"],
                "schema": deepcopy(schema),
                "example": _chart_3d_example(ct),
            }
        )
    return out


def _native_diagram_catalog() -> list[dict[str, Any]]:
    base_props = {
        "title": {"type": "string"},
        "subtitle": {"type": "string"},
        "design_world": {
            "type": "string",
            "enum": ["cyber_3d", "clean_saas", "warm_consumer", "academic_editorial"],
        },
    }
    return [
        {
            "component_id": "native_arch_layers",
            "category": "native_diagram",
            "name": "原生可编辑分层架构图 (Native OOXML Architecture Layers)",
            "description": "100% editable native PowerPoint <p:sp> + <p:cxnSp> layered system architecture diagram (zero PNG rasterization).",
            "supported_modes": ["flagship_3d", "scientific"],
            "schema": {
                "type": "object",
                "properties": {
                    **base_props,
                    "layers": {
                        "type": "array",
                        "minItems": 2,
                        "maxItems": 4,
                        "items": {
                            "type": "object",
                            "properties": {
                                "name": {"type": "string"},
                                "nodes": {"type": "array", "items": {"type": "string"}},
                            },
                            "required": ["name", "nodes"],
                        },
                    },
                },
                "required": ["layers"],
                "additionalProperties": True,
            },
            "example": {
                "title": "Dify 开源智能体应用平台分层架构",
                "layers": [
                    {"name": "交互与编排层", "nodes": ["可视化 Workflow 画布", "Prompt IDE", "对话体验前端"]},
                    {"name": "模型与工具引擎层", "nodes": ["多模型路由网关", "RAG 混合检索", "MCP 工具沙盒"]},
                    {"name": "可观测与部署底座", "nodes": ["LLMOps 全链路追踪", "私有化 Docker 部署"]},
                ],
            },
        },
        {
            "component_id": "native_process_flow",
            "category": "native_diagram",
            "name": "原生可编辑协同流程图 (Native OOXML Process Flow)",
            "description": "100% editable native PowerPoint multi-stage workflow with directional connectors and stage badges.",
            "supported_modes": ["flagship_3d", "scientific"],
            "schema": {
                "type": "object",
                "properties": {
                    **base_props,
                    "loop_label": {"type": "string"},
                    "steps": {
                        "type": "array",
                        "minItems": 3,
                        "maxItems": 5,
                        "items": {
                            "type": "object",
                            "properties": {
                                "index": {"type": "string"},
                                "title": {"type": "string"},
                                "detail": {"type": "string"},
                                "metric": {"type": "string"},
                            },
                            "required": ["title", "detail"],
                        },
                    },
                },
                "required": ["steps"],
                "additionalProperties": True,
            },
            "example": {
                "title": "多模态结构预测与实验验证工作流",
                "loop_label": "实验结构回流微调模型参数",
                "steps": [
                    {"index": "01", "title": "序列与MSA编码", "detail": "输入蛋白氨基酸与配体拓扑特征"},
                    {"index": "02", "title": "扩散结构生成", "detail": "Pairformer 表征后迭代去噪采样"},
                    {"index": "03", "title": "置信度排序", "detail": "结合 pLDDT 与 PAE 筛选最优构象", "metric": "92.4 pLDDT"},
                ],
            },
        },
        {
            "component_id": "native_kpi_bento",
            "category": "native_diagram",
            "name": "原生可编辑指标 Bento 卡片组 (Native OOXML KPI Bento)",
            "description": "100% editable native PowerPoint structured KPI grid with metric numbers, deltas, and detail copy.",
            "supported_modes": ["flagship_3d", "scientific"],
            "schema": {
                "type": "object",
                "properties": {
                    **base_props,
                    "items": {
                        "type": "array",
                        "minItems": 2,
                        "maxItems": 6,
                        "items": {
                            "type": "object",
                            "properties": {
                                "badge": {"type": "string"},
                                "metric": {"type": "string"},
                                "title": {"type": "string"},
                                "detail": {"type": "string"},
                            },
                            "required": ["title", "metric"],
                        },
                    },
                },
                "required": ["items"],
                "additionalProperties": True,
            },
            "example": {
                "title": "宠物智能健康项圈核心传感指标",
                "items": [
                    {"badge": "01", "metric": "±1 bpm", "title": "毫米波心率精度", "detail": "无感穿透毛发监测静息心率"},
                    {"badge": "02", "metric": "14 天", "title": "典型工况续航", "detail": "低功耗 BLE + GPS 自适应采样"},
                    {"badge": "03", "metric": "18 g", "title": "亲肤超轻机身", "detail": "医用级液态硅胶防水IP68"},
                ],
            },
        },
        {
            "component_id": "native_versus_matrix",
            "category": "native_diagram",
            "name": "原生可编辑双向对照图 (Native OOXML Versus Comparison)",
            "description": "100% editable native PowerPoint two-column vs-comparison layout with baseline vs proposed rows.",
            "supported_modes": ["flagship_3d", "scientific"],
            "schema": {
                "type": "object",
                "properties": {
                    **base_props,
                    "left_title": {"type": "string"},
                    "right_title": {"type": "string"},
                    "rows": {
                        "type": "array",
                        "minItems": 2,
                        "items": {
                            "type": "object",
                            "properties": {
                                "criterion": {"type": "string"},
                                "left": {"type": "string"},
                                "right": {"type": "string"},
                            },
                        },
                    },
                },
                "required": ["rows"],
                "additionalProperties": True,
            },
            "example": {
                "title": "传统人工巡检 vs 多模态具身机器人巡检",
                "left_title": "传统人工巡检",
                "right_title": "多模态巡检机器人",
                "rows": [
                    {"criterion": "覆盖频次", "left": "每周 1 次人工排查", "right": "7x24 小时高频自动巡航"},
                    {"criterion": "局放识别", "left": "经验听诊易漏检", "right": "声学成像+红外融合 98.4%"},
                ],
            },
        },
    ]


def _motif_schema() -> dict[str, Any]:
    return {
        "type": "object",
        "properties": {
            "motif_id": {"type": "string"},
            "items": {
                "type": "array",
                "minItems": 1,
                "maxItems": 6,
                "items": {
                    "type": "object",
                    "properties": {
                        "badge": {"type": "string"},
                        "title": {"type": "string"},
                        "body": {"type": "string"},
                        "bullets": {"type": "array", "items": {"type": "string"}},
                        "metric": {"type": "string"},
                    },
                },
            },
            "box_in": {
                "type": "array",
                "minItems": 4,
                "maxItems": 4,
                "items": {"type": "number"},
                "description": "Target viewport [x_in, y_in, w_in, h_in]",
            },
            "style": {"type": "string"},
            "mode": {"type": "string", "enum": ["flagship_3d", "scientific"]},
        },
        "required": ["items"],
        "additionalProperties": True,
    }


def _craft_motif_catalog() -> list[dict[str, Any]]:
    entries = load_motifs_index()
    schema = _motif_schema()
    out: list[dict[str, Any]] = []
    for raw in entries:
        mid = str(raw.get("motif_id") or "")
        if not mid:
            continue
        domain = _normalize_mode(raw.get("domain", "scientific"))
        arch = str(raw.get("archetype") or "bento_cards")
        card_count = int(raw.get("native_k") or 3)
        budget_u = {
            "badge": int(raw.get("badge_cap") or 0),
            "title": int(raw.get("title_cap") or 0),
            "body": int(raw.get("body_cap") or 0),
        }
        has_badge = bool(raw.get("has_badge"))
        has_title = bool(raw.get("has_title"))
        has_body = bool(raw.get("has_body"))

        ex_n = max(2, min(4, card_count))
        ex_items = []
        for idx in range(ex_n):
            item: dict[str, Any] = {}
            if has_badge:
                item["badge"] = f"{idx + 1:02d}"
            if has_title:
                item["title"] = f"核心模块 {idx + 1}"
            if has_body or not has_title:
                item["body"] = f"模块化矢量单元 {idx + 1} 关键要点说明"
            ex_items.append(item)

        out.append(
            {
                "component_id": mid,
                "motif_id": mid,
                "category": "craft_motif",
                "name": f"OOXML Craft Motif | {arch} ({domain})",
                "description": sanitize_middle_dots(
                    f"Distilled tokenized OOXML <p:grpSp> motif ({domain} | {arch}, {raw.get('layout_pattern', 'row')})."
                ),
                "archetype": arch,
                "mode": domain,
                "supported_modes": ["flagship_3d", "scientific"],
                "card_count": card_count,
                "budget_u": budget_u,
                "slots": {
                    "has_badge": has_badge,
                    "has_title": has_title,
                    "has_body": has_body,
                },
                "proto_box_in": list(raw.get("proto_box_in") or [3.6, 2.5]),
                "layout_pattern": str(raw.get("layout_pattern") or "horizontal_row"),
                "craft_score": float(raw.get("craft_score") or 0.0),
                "xml_file": str(raw.get("xml_file") or f"motifs/{mid}.xml"),
                "schema": deepcopy(schema),
                "example": {
                    "motif_id": mid,
                    "items": ex_items,
                },
            }
        )
    return out


def _build_all_components() -> list[dict[str, Any]]:
    return _visual_card_catalog() + _chart_3d_catalog() + _native_diagram_catalog() + _craft_motif_catalog()


def _normalize_category(category: str | None) -> str | None:
    if category is None or not str(category).strip():
        return None
    low = str(category).strip().lower().replace("-", "_")
    aliases = {
        "visual_card": "visual_card",
        "visual_cards": "visual_card",
        "visual": "visual_card",
        "card": "visual_card",
        "cards": "visual_card",
        "chart_3d": "chart_3d",
        "charts_3d": "chart_3d",
        "chart_2d": "chart_2d",
        "charts_2d": "chart_2d",
        "chart": "chart_3d",
        "charts": "chart_3d",
        "native_diagram": "native_diagram",
        "native_diagrams": "native_diagram",
        "diagram": "native_diagram",
        "diagrams": "native_diagram",
        "craft_motif": "craft_motif",
        "craft_motifs": "craft_motif",
        "motif": "craft_motif",
        "motifs": "craft_motif",
    }
    return aliases.get(low, low)


def list_components(
    category: str | None = None,
    mode: str | None = None,
) -> list[dict[str, Any]]:
    """List registered OpenPPT components across visual cards, 2D/3D charts, native diagrams, and Craft Motifs."""
    norm_cat = _normalize_category(category)
    norm_mode = _normalize_mode(mode) if (mode is not None and str(mode).strip()) else None

    results: list[dict[str, Any]] = []
    for item in _build_all_components():
        if norm_cat == "chart_2d":
            if item.get("category") != "chart_3d" or item.get("dimension") != "2d":
                continue
        elif norm_cat is not None and item["category"] != norm_cat:
            continue
        if norm_mode is not None:
            if item["category"] == "craft_motif":
                if item.get("mode") != norm_mode:
                    continue
            elif norm_mode not in item.get("supported_modes", []):
                continue
        results.append(deepcopy(item))
    return results


def get_component_schema(component_id: str) -> dict[str, Any]:
    """Return full schema, metadata, and copy-ready example props for a registered component."""
    cid = str(component_id or "").strip()
    all_items = _build_all_components()
    by_id = {item["component_id"]: item for item in all_items}

    if cid in by_id:
        return deepcopy(by_id[cid])
    if ":" in cid:
        _, tail = cid.split(":", 1)
        if tail in by_id:
            return deepcopy(by_id[tail])
    low_map = {k.lower(): v for k, v in by_id.items()}
    if cid.lower() in low_map:
        return deepcopy(low_map[cid.lower()])

    valid_ids = [item["component_id"] for item in all_items]
    raise ValueError(
        f"Unknown component_id {component_id!r}. Valid IDs ({len(valid_ids)}): {', '.join(valid_ids)}"
    )


def render_visual_component(
    component_id: str,
    props: dict[str, Any],
    *,
    style: str = "neon_blue",
    mode: str = "flagship_3d",
    out_path: Path | str | None = None,
    size: tuple[int, int] = (1600, 1000),
) -> bytes:
    """Render a declarative visual card component into crisp 2x-supersampled PNG bytes."""
    cid = str(component_id or "").strip()
    if cid.startswith("visual_card:"):
        cid = cid.split(":", 1)[1]
    renderer = _VISUAL_RENDERERS.get(cid)
    if renderer is None:
        valid_vis = ", ".join(sorted(_VISUAL_RENDERERS))
        raise ValueError(
            f"Unknown or non-visual_card component_id {component_id!r}. "
            f"Valid visual_card IDs: {valid_vis}"
        )

    clean_props = sanitize_props(dict(props or {}))
    png_bytes = renderer(clean_props, style=style, mode=mode, size=size)
    if out_path is not None:
        dest = Path(out_path)
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_bytes(png_bytes)
    return png_bytes


def instantiate_motif_component(
    motif_id: str,
    items: list[dict[str, Any]],
    *,
    box_in: tuple[float, float, float, float] | None = None,
    style: str = "neon_blue",
    mode: str = "flagship_3d",
    columns: int | None = None,
    gap_in: float = 0.24,
    font_family: str | None = None,
    start_id: int = 100,
) -> dict[str, Any]:
    """Instantiate a distilled OOXML Craft Motif `<p:grpSp>` with slot binding and palette recoloring."""
    mid = str(motif_id or "").strip()
    if mid.startswith("craft_motif:"):
        mid = mid.split(":", 1)[1]
    catalog = {m["motif_id"]: m for m in _craft_motif_catalog()}
    meta = catalog.get(mid)
    if meta is None:
        valid_motifs = ", ".join(sorted(catalog))
        raise ValueError(
            f"Unknown motif_id {motif_id!r}. Valid motif IDs ({len(catalog)}): {valid_motifs}"
        )

    norm_mode = _normalize_mode(mode)
    raw_style = (style or "").strip()
    palette = get_palette(None if (not raw_style or raw_style.lower() == "auto") else raw_style, mode=norm_mode)

    clean_items = sanitize_props(list(items or []))
    if not clean_items:
        clean_items = list(meta["example"]["items"])

    has_title = bool(meta["slots"]["has_title"])
    norm_units: list[dict[str, Any]] = []
    for idx, raw_it in enumerate(clean_items):
        if isinstance(raw_it, dict):
            u = dict(raw_it)
        else:
            u = {"title": f"要点 {idx + 1}", "body": str(raw_it)}
        badge = sanitize_middle_dots(u.get("badge") or u.get("index") or f"{idx + 1:02d}")
        title = sanitize_middle_dots(u.get("title") or u.get("name") or "")
        body = sanitize_middle_dots(u.get("body") or u.get("detail") or u.get("desc") or "")
        metric = sanitize_middle_dots(u.get("metric") or u.get("value") or "")
        bullets = [sanitize_middle_dots(b) for b in (u.get("bullets") or []) if sanitize_middle_dots(b)]
        if not has_title and title:
            if body:
                body = f"{title} | {body}" if title not in body else body
            elif bullets:
                bullets = [f"{title} | {bullets[0]}"] + bullets[1:]
            else:
                body = title
        norm_units.append(
            {
                "badge": badge,
                "title": title,
                "body": body,
                "bullets": bullets,
                "metric": metric,
            }
        )

    viewport = tuple(float(v) for v in (box_in if box_in is not None else (0.52, 1.44, 12.29, 5.50)))
    if len(viewport) != 4:
        raise ValueError(f"box_in must be a 4-tuple (x, y, w, h), got {box_in!r}")

    proto_grp = load_motif_xml(meta["xml_file"])
    if font_family:
        resolved_font, _ = substitute_cjk_or_latin_font(font_family)
    else:
        preferred = "Source Han Sans CN" if norm_mode == "scientific" else "HarmonyOS Sans SC"
        resolved_font, _ = substitute_cjk_or_latin_font(preferred)

    sp_tree = ET.Element(P + "spTree")
    card_start_id = start_id + 1 if len(norm_units) > 1 else start_id
    next_id, report = instantiate_motif_grid(
        sp_tree,
        deepcopy(proto_grp),
        norm_units,
        (viewport[0], viewport[1], viewport[2], viewport[3]),
        palette,
        columns=columns,
        gap_in=gap_in,
        font_family=resolved_font,
        start_id=card_start_id,
    )

    groups = list(sp_tree)
    groups_xml = [ET.tostring(g, encoding="unicode") for g in groups]
    if len(groups) == 1:
        root_grp = groups[0]
    else:
        root_grp = pack_shapes_as_group(groups, group_id=start_id, name=mid)

    group_xml = ET.tostring(root_grp, encoding="unicode")
    for ch_dot in ("\u00b7", "\u30fb", "\uff65"):
        if ch_dot in group_xml:
            group_xml = group_xml.replace(ch_dot, " | ")
    groups_xml = [
        gx.replace("\u00b7", " | ").replace("\u30fb", " | ").replace("\uff65", " | ")
        for gx in groups_xml
    ]

    return {
        "motif_id": mid,
        "category": "craft_motif",
        "archetype": meta["archetype"],
        "mode": norm_mode,
        "style": palette.name,
        "card_count": len(norm_units),
        "native_card_count": meta["card_count"],
        "box_in": [round(v, 4) for v in viewport],
        "budget_u": deepcopy(meta["budget_u"]),
        "group_xml": group_xml,
        "groups_xml": groups_xml,
        "report": {
            **report,
            "next_id": next_id,
            "shape_count": len(root_grp.findall(".//p:sp", {"p": "http://schemas.openxmlformats.org/presentationml/2006/main"})),
        },
        "metadata": deepcopy(meta),
    }

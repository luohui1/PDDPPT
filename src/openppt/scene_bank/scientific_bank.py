"""201-template HF Scientific PPTX indexer, academic hybrid planner & materializer."""
from __future__ import annotations

import json
from pathlib import Path
import re
from typing import Any, Sequence
import zipfile

from lxml import etree as ET

from ..design_dna import (
    compute_vertical_domain_mismatch,
    extract_deck_design_dna,
    infer_project_design_profile,
    infer_slide_content_relation,
    layout_signature_similarity,
    native_palette_fit,
    slide_relation_compatibility,
)
from ..ooxml.package import EMU, NS
from ..palettes import hex_to_oklch
from ..vault.connectors import HFScientificVault
from ..vault.credentials import get_cache_root
from .cool_bank import (
    SCENE_ALIASES,
    SCENE_LABELS_ZH,
    _donor_hue_compatibility_delta,
    _narrow_donor_domain_penalty,
    _normalize_scene_requirements,
    _structural_requirement_delta,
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
        "display_ea": "Noto Serif SC Bold",
        "display_latin": "Georgia",
        "heading_ea": "Noto Serif SC",
        "heading_latin": "Georgia",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "Roboto",
        "hero_brush_ea": "Noto Serif SC Bold",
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
        "display_ea": "Noto Serif SC Bold",
        "display_latin": "Georgia",
        "heading_ea": "HarmonyOS Sans SC Bold",
        "heading_latin": "Roboto",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "Roboto",
        "hero_brush_ea": "Noto Serif SC Bold",
        "display_min_pt": 24.0,
    },
    "warm_academic": {
        "display_ea": "OPPOSans H",
        "display_latin": "Roboto",
        "heading_ea": "OPPOSans B",
        "heading_latin": "Roboto",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "Roboto",
        "hero_brush_ea": "OPPOSans H",
        "display_min_pt": 24.0,
    },
    "slate_minimal": {
        "display_ea": "Noto Serif SC Bold",
        "display_latin": "Georgia",
        "heading_ea": "HarmonyOS Sans SC Bold",
        "heading_latin": "Roboto",
        "body_bold_ea": "HarmonyOS Sans SC Medium",
        "body_ea": "HarmonyOS Sans SC",
        "body_latin": "Roboto",
        "hero_brush_ea": "Noto Serif SC Bold",
        "display_min_pt": 24.0,
    },
}

SCIENTIFIC_COLOR_FAMILIES: tuple[str, ...] = (
    "crimson_award",
    "teal_lab",
    "academic_purple",
    "warm_academic",
    "slate_minimal",
    "nsfc_navy",
)

_SCIENTIFIC_STYLE_ALIASES: dict[str, str] = {
    "nsfc_navy": "nsfc_navy",
    "blue": "nsfc_navy",
    "navy": "nsfc_navy",
    "neon_blue": "nsfc_navy",
    "cobalt_executive": "nsfc_navy",
    "crimson_award": "crimson_award",
    "talent_crimson": "crimson_award",
    "crimson": "crimson_award",
    "red": "crimson_award",
    "crimson_red": "crimson_award",
    "teal_lab": "teal_lab",
    "academic_emerald": "teal_lab",
    "biomed_teal": "teal_lab",
    "emerald": "teal_lab",
    "teal": "teal_lab",
    "green": "teal_lab",
    "emerald_cyber": "teal_lab",
    "cyan_biotech": "teal_lab",
    "academic_purple": "academic_purple",
    "quantum_indigo": "academic_purple",
    "science_plum": "academic_purple",
    "purple": "academic_purple",
    "violet": "academic_purple",
    "indigo": "academic_purple",
    "violet_cyber": "academic_purple",
    "warm_academic": "warm_academic",
    "warm": "warm_academic",
    "orange": "warm_academic",
    "amber": "warm_academic",
    "gold": "warm_academic",
    "black_gold": "warm_academic",
    "slate_minimal": "slate_minimal",
    "nature_slate": "slate_minimal",
    "slate": "slate_minimal",
    "gray": "slate_minimal",
    "grey": "slate_minimal",
    "minimal": "slate_minimal",
}

_SCIENTIFIC_DOMAIN_KEYWORDS: tuple[tuple[str, tuple[str, ...]], ...] = (
    (
        "crimson_award",
        (
            "奖", "结题", "重点研发", "临床", "肿瘤", "医", "药", "疫苗",
            "社科", "经济", "法", "教育", "人才", "杰青", "优青", "职称", "党建",
        ),
    ),
    (
        "teal_lab",
        (
            "生", "农", "林", "生态", "环境", "绿", "低碳", "植物",
            "细胞", "基因", "蛋白", "水", "海洋", "催化", "青年",
        ),
    ),
    (
        "academic_purple",
        (
            "人工智能", "大模型", "算法", "深度学习", "视觉", "芯片",
            "量子", "光电", "激光", "超导", "物理", "脑", "神经",
        ),
    ),
    (
        "warm_academic",
        (
            "电池", "固态", "锂", "储能", "能源", "显微镜", "原子",
            "表征", "机械", "制造", "材料", "合金", "地质", "矿", "化工", "热",
        ),
    ),
    (
        "slate_minimal",
        ("文献", "组会", "综述", "数学", "统计", "理论", "reading", "journal"),
    ),
)

_SINGLE_CHAR_EXCLUSIONS: dict[str, tuple[str, ...]] = {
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


def infer_scientific_style(
    topic: str,
    style_hint: str | None = "auto",
    brief_text: str = "",
) -> str:
    """Resolve canonical scientific style family from an explicit hint/alias or reasoned Design DNA."""
    hint = (style_hint or "").strip().lower().replace("-", "_")
    if hint and hint != "auto":
        if hint in _SCIENTIFIC_STYLE_ALIASES:
            return _SCIENTIFIC_STYLE_ALIASES[hint]
        if hint in SCIENTIFIC_COLOR_FAMILIES:
            return hint

    combined = f"{topic or ''} {brief_text or ''}".strip()
    t_low = combined.lower()

    # Preserve accurate award / key-R&D / clinical-tumor / social-science grant cues
    award_or_clinical_kws = (
        "奖", "结题", "重点研发", "临床", "肿瘤",
        "社科", "经济", "法", "教育", "人才", "杰青", "优青", "职称", "党建",
    )
    for kw in award_or_clinical_kws:
        if len(kw) == 1 and kw in _SINGLE_CHAR_EXCLUSIONS:
            cleaned = t_low
            for ex in _SINGLE_CHAR_EXCLUSIONS[kw]:
                cleaned = cleaned.replace(ex, " ")
            if kw in cleaned:
                return "crimson_award"
        elif kw in t_low:
            return "crimson_award"

    profile = infer_project_design_profile(
        topic,
        brief_text=brief_text,
        mode_hint="scientific",
        prefer_dark=False,
    )
    for cand in profile.get("preferred_styles") or ():
        if cand in SCIENTIFIC_COLOR_FAMILIES:
            return cand
    return "nsfc_navy"

_SCI_CORE_TEMPLATES = [
    "templates/国家自然科学申报PPT/3深蓝白色系-国家自然科学项目申请答辩结题汇报PPT.pptx",
    "templates/自然科学基金科研申报PPT/【蓝色】编号01、国家自然科学基金科研申请汇报答辩PPT模板.pptx",
    "templates/论文答辩汇报/开题答辩PPT/学术答辩合集/学术精选静态 31套/学术答辩静 (3).pptx",
    "templates/【高级灰】文献汇报.pptx",
    "templates/论文答辩汇报/开题答辩PPT/学术答辩合集/学术精选静态 31套/学术答辩静 (32).pptx",
    "templates/国家自然科学申报PPT/5绿色系-国家自然科学项目申请答辩结题汇报PPT.pptx",
    "templates/联合基金(亚热带岩性森林 绿色）.pptx",
    "templates/文献汇报ppt1/B-201绿色左侧导航栏组会文献汇报 PPT 模板.pptx",
    "templates/自然科学基金科研申报PPT/【深蓝橙】编号01、国家自然科学基金科研申请汇报答辩PPT模板.pptx",
    "templates/科研报告ppt-原子显微镜/基于原子力显微镜 -橙色.pptx",
    "templates/重点项目结题答辩PPT/红色-重点项目结题答辩.pptx",
    "templates/国家自然科学申报PPT/6红色系-国家自然科学项目申请答辩结题汇报PPT.pptx",
    "templates/重点项目结题答辩PPT/紫色-重点项目结题答辩.pptx",
    "templates/国家自然科学申报PPT/7紫色系-国家自然科学项目申请答辩结题汇报PPT.pptx",
]


def _classify_color_family(name: str, theme_accent: str | None) -> str:
    # Strip multi-color parenthetical variant lists like "(红、紫、蓝、绿)" before matching color cues.
    nm = re.sub(r"[（(][^）)]*[、,，][^）)]*[）)]", "", (name or "").lower())
    if any(k in nm for k in ("高级灰", "灰", "黑白", "极简", "slate", "gray", "grey")):
        return "slate_minimal"
    if any(k in nm for k in ("橙", "orange", "琥珀", "amber", "深蓝金", "金色", "金黄", "(金)", "（金）")):
        return "warm_academic"
    if any(k in nm for k in ("红", "red")):
        return "crimson_award"
    if any(k in nm for k in ("紫", "purple")):
        return "academic_purple"
    if any(k in nm for k in ("绿", "teal", "green")):
        return "teal_lab"
    if any(k in nm for k in ("蓝", "blue", "深蓝", "浅蓝")):
        return "nsfc_navy"
    if theme_accent:
        _, c, h = hex_to_oklch(theme_accent)
        if c <= 0.04:
            return "slate_minimal"
        if h < 34 or h >= 332:
            return "crimson_award"
        if 34 <= h < 100:
            return "warm_academic"
        if 120 <= h <= 198:
            return "teal_lab"
        if 268 <= h < 332:
            return "academic_purple"
    return "nsfc_navy"


def _classify_scientific_slide(
    pno: int,
    total_slides: int,
    texts: list[str],
    n_charts: int,
    n_tables: int,
    n_pics: int,
    n_vecs: int,
) -> tuple[str, list[str], float]:
    joined = " ".join(texts)
    low = joined.lower()
    hdr = texts[0] if texts else ""
    u_sum = sum(len(t) for t in texts)
    tags: list[str] = []

    if pno == 1:
        scene = "cover"
    elif (pno >= max(3, total_slides - 1) or pno == total_slides) and any(
        k in low for k in ("感谢", "thank", "批评", "指正", "聆听", "汇报完毕", "q&a")
    ):
        scene = "closing"
    elif any(k in joined for k in ("汇报目录", "目录", "提纲")) or "contents" in low:
        scene = "toc"
    elif len(texts) <= 6 and re.search(r"(^|[\s/])0?[1-6]([\s/]|$)", joined) and u_sum <= 80:
        scene = "section_divider"
    elif n_tables >= 1 or any(k in joined for k in ("考核指标", "指标对比", "对比分析", "预期目标", "经费预算")):
        scene = "comparison_table"
    elif n_charts >= 1:
        scene = "market_charts"
    elif any(k in joined for k in ("研究基础", "前期工作", "已有成果", "论文", "专利", "工作条件", "依托单位", "团队")):
        scene = "patents_awards"
    elif any(k in joined for k in ("进度", "年度计划", "实施计划", "时间安排", "日程", "里程碑")):
        scene = "timeline_roadmap"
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
    if n_tables >= 1:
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
    if idx_path.is_file() and not force_rebuild:
        cached = json.loads(idx_path.read_text(encoding="utf-8"))
        if cached.get("version") == "scientific_slide_bank_v2" and cached.get("total_files", 0) == len(pptx_files):
            merged_by_rel: dict[str, dict[str, Any]] = {d["rel"]: d for d in seed_decks if d.get("rel")}
            for dk in cached.get("decks", []):
                if dk.get("rel"):
                    merged_by_rel[dk["rel"]] = {k: v for k, v in dk.items() if k != "path"}
            return _with_runtime_paths(
                {
                    "version": cached.get("version", "scientific_slide_bank_v2"),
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
                    pics = len(s_root.findall(".//p:pic", NS))
                    vecs = len(s_root.findall(".//p:sp", NS)) + len(s_root.findall(".//p:grpSp", NS))
                    charts = len(s_root.findall(".//c:chart", NS))
                    tables = len(s_root.findall(".//a:tbl", NS))
                    total_charts += charts
                    total_tables += tables
                    txts = [
                        "".join(t.text or "" for t in s.findall(".//a:t", NS)).strip()
                        for s in s_root.findall(".//p:sp", NS)
                    ]
                    txts = [t for t in txts if t]
                    sc, tags, sc_score = _classify_scientific_slide(pno, len(slide_names), txts, charts, tables, pics, vecs)
                    hdr_clean = re.sub(r"\s*[\u00b7\u30fb]\s*", " ", txts[0][:36]).strip() if txts else ""
                    slides_meta.append({
                        "p": pno,
                        "scene": sc,
                        "tags": tags,
                        "cool_score": sc_score,
                        "hdr": hdr_clean,
                        "n_t": len(txts),
                        "u_sum": sum(len(t) for t in txts),
                        "charts": charts,
                        "tables": tables,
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
        "version": "scientific_slide_bank_v2",
        "total_files": len(pptx_files),
        "total_decks": len(decks_portable),
        "decks": decks_portable,
    }
    root.mkdir(parents=True, exist_ok=True)
    idx_path.write_text(json.dumps(bank_portable, ensure_ascii=False, indent=2), encoding="utf-8")
    return _with_runtime_paths(bank_portable, root)


def _sci_slide_affinity(s: dict[str, Any], target_scene: str) -> float:
    sc = s["scene"]
    tags = set(s.get("tags", []))
    base = float(s.get("cool_score", 50.0))
    if target_scene == "cover":
        return (base + 30.0) if s["p"] == 1 else 0.0
    if target_scene == "closing":
        return (base + 30.0) if sc == "closing" else 0.0
    if target_scene == "toc":
        return (base + 25.0) if sc == "toc" else 0.0
    if target_scene == "comparison_table":
        if s.get("tables", 0) >= 1:
            return base + 28.0
        return (base + 12.0) if sc == "comparison_table" else 0.0
    if target_scene in ("market_charts", "experimental_results"):
        if s.get("charts", 0) >= 1:
            return base + 28.0
        if sc == target_scene:
            return base + 20.0
        if target_scene == "experimental_results" and "has_pics" in tags and s.get("n_t", 0) >= 5:
            return base + 12.0
        return 0.0
    if sc == target_scene:
        return base + 24.0
    if target_scene in tags:
        return base + 14.0
    if target_scene in ("tech_architecture", "process_workflow") and sc in ("tech_architecture", "process_workflow", "general_layout") and s.get("n_t", 0) >= 5:
        return base * 0.78
    if target_scene in ("pain_points", "timeline_roadmap", "patents_awards") and sc == "general_layout" and s.get("n_t", 0) >= 6:
        return base * 0.72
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
        rows.append(d)
    rows.sort(key=lambda x: (-x.get("deck_cool_score", 0.0), -x.get("unique_scenes", 0)))
    return rows[:top_k]


def search_scientific_slides(
    bank: dict[str, Any],
    scene: str,
    *,
    color_family: str | None = None,
    top_k: int = 15,
) -> list[dict[str, Any]]:
    hits = []
    for d in bank.get("decks", []):
        if color_family and color_family != "all" and d.get("color_family") != color_family:
            continue
        for s in d.get("slides", []):
            aff = _sci_slide_affinity(s, scene)
            if aff > 0:
                hits.append({"score": round(aff, 1), "deck_name": d["name"], "rel": d["rel"], **s})
    hits.sort(key=lambda x: -x["score"])
    return hits[:top_k]


def _scientific_scenario_bonus(topic: str, deck: dict[str, Any]) -> float:
    """Compute scenario and domain affinity bonus between `topic` and scientific template `deck`."""
    t = (topic or "").lower()
    ident = f"{deck.get('name', '')} {deck.get('rel', '')}".lower()
    bonus = 0.0

    is_thesis = any(k in t for k in ("论文答辩", "毕业", "学位", "硕士", "博士", "开题"))
    is_lit = any(k in t for k in ("文献", "组会", "paper", "journal"))
    is_title = any(k in t for k in ("职称", "教授", "副教授"))
    is_talent = any(k in t for k in ("人才", "优青", "杰青", "长江"))
    is_award = any(k in t for k in ("奖", "进步奖"))
    is_closing = "结题" in t
    is_grant = any(k in t for k in ("基金", "国自然", "自然科学", "重点研发")) or ("申报" in t and not (is_award or is_title or is_talent))

    if is_thesis:
        if any(k in ident for k in ("论文答辩", "毕业", "开题答辩", "中期答辩", "学术答辩")):
            bonus += 28.0
        elif "答辩" in ident:
            bonus += 6.0
    if is_lit:
        if any(k in ident for k in ("文献汇报", "组会")):
            bonus += 28.0
        elif "文献" in ident:
            bonus += 16.0
    if is_title and any(k in ident for k in ("职称", "教授", "副教授")):
        bonus += 32.0
    if is_talent:
        if any(k in ident for k in ("人才申报", "长江", "人才")):
            bonus += 32.0
        elif any(k in ident for k in ("青年项目", "青年科学")):
            bonus += 12.0
    if is_award:
        if any(k in ident for k in ("进步奖", "获奖")):
            bonus += 36.0
        elif "奖" in ident:
            bonus += 20.0
    if is_closing:
        if any(k in ident for k in ("重点项目结题", "结题答辩")):
            bonus += 28.0
        elif "结题" in ident:
            bonus += 14.0
    if is_grant:
        if any(k in ident for k in ("国家自然", "自然科学", "青年项目", "青年科学", "重点研发", "联合基金", "种子基金")):
            bonus += 22.0
        elif any(k in ident for k in ("基金", "申报")):
            bonus += 10.0

    # Avoid letting bulky 58-slide thesis/reading-group decks dominate general project/clinical topics
    if not (is_thesis or is_lit):
        if any(k in ident for k in ("文献汇报", "中期答辩", "论文答辩")):
            bonus -= 18.0

    domain_kws = ("电池", "固态", "锂", "显微镜", "原子", "表征", "神经", "森林", "生态", "太赫兹", "等离子", "多铁")
    dom_hits = sum(1 for kw in domain_kws if kw in t and kw in ident)
    bonus += min(20.0, dom_hits * 10.0)
    return bonus


def _fetch_uncached_manifest_templates(
    root: Path,
    *,
    target_fam: str | None = None,
    anchor_query: str | None = None,
    existing_rels: set[str] | None = None,
    limit: int = 2,
) -> list[Path]:
    """Fetch matching compact 16:9 templates from `manifest_scientific_v24.json` when bank lacks a match."""
    man_path = root / "manifest_scientific_v24.json"
    vault = HFScientificVault(cache_dir=root)
    try:
        manifest = json.loads(man_path.read_text(encoding="utf-8")) if man_path.is_file() else vault.fetch_manifest()
    except Exception:
        return []

    seen = set(existing_rels or ())
    matches: list[dict[str, Any]] = []
    aq_low = (anchor_query or "").lower()
    for item in manifest.get("templates") or []:
        rel = str(item.get("path") or "")
        if not rel or rel in seen:
            continue
        sz = item.get("size_pt") or [0.0, 0.0]
        if len(sz) < 2 or abs(float(sz[0]) - 960.0) > 6.0 or abs(float(sz[1]) - 540.0) > 6.0:
            continue
        if float(item.get("slim_mb", 99.0)) > 24.0:
            continue
        ident = f"{item.get('name', '')} {rel}".lower()
        if aq_low:
            if aq_low not in ident:
                continue
        elif target_fam and _classify_color_family(item.get("name", ""), None) != target_fam:
            continue
        matches.append(item)

    matches.sort(key=lambda x: (-min(30, int(x.get("slides", 0))), float(x.get("slim_mb", 99.0))))
    fetched: list[Path] = []
    for item in matches[:limit]:
        try:
            fetched.append(vault.fetch_file(item["path"], timeout=120))
        except Exception:
            continue
    return fetched


def _select_mmr_scientific_anchor(
    band: list[tuple[float, int, dict[str, Any], dict[str, Any]]],
    topic: str,
    project_profile: dict[str, Any],
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Select an academic anchor within the 10.0-point MMR band to prevent identical 58-slide cloning."""
    if len(band) == 1:
        return band[0][2], band[0][3]

    band_dnas = [item[3] for item in band]
    t_low = (topic or "").lower()
    genre = str(project_profile.get("genre") or "")
    topic_tokens = [tok for tok in re.findall(r"[a-z0-9]+|[\u4e00-\u9fff]{2,}", t_low) if len(tok) >= 2]

    best_utility = -1e9
    best_pair: tuple[dict[str, Any], dict[str, Any]] = (band[0][2], band[0][3])
    for score, strong, d, dna in band:
        sig = str(dna.get("layout_signature") or "")
        sim_sum = sum(layout_signature_similarity(sig, str(od.get("layout_signature") or "")) for od in band_dnas)
        novelty = max(0.0, 1.0 - sim_sum / max(1, len(band_dnas)))

        n_sl = int(d.get("n_slides") or len(d.get("slides") or []))
        compact_fit = 1.0 if 14 <= n_sl <= 38 else (0.55 if n_sl < 14 else 0.15)
        data_fit = min(1.0, (float(d.get("total_charts", 0)) * 0.25 + float(d.get("total_tables", 0)) * 0.15))
        semantic_fit = 0.45 * compact_fit + 0.35 * data_fit + 0.20 * float(dna.get("color_harmony_maturity", 0.6))
        if genre == "paper_or_review":
            semantic_fit += 0.20 if d.get("total_charts", 0) >= 1 else 0.0

        corpus = f"{d.get('name', '')} {' '.join(str(s.get('hdr', '')) for s in (d.get('slides') or [])[:8])}".lower()
        if topic_tokens:
            hits = sum(1 for tok in topic_tokens[:8] if tok in corpus)
            semantic_fit += min(0.45, hits * 0.15)

        utility = score + 7.0 * novelty + 6.0 * semantic_fit + 0.05 * strong
        if utility > best_utility:
            best_utility = utility
            best_pair = (d, dna)
    return best_pair


def plan_scientific_deck(
    topic: str,
    *,
    palette: str = "auto",
    style: str | None = None,
    scenes: Sequence[str | dict[str, Any]] | None = None,
    scene_requirements: Sequence[dict[str, Any]] | None = None,
    anchor_query: str | None = None,
    max_donors: int = 3,
    bank: dict[str, Any] | None = None,
    cache_dir: Path | None = None,
    brief_text: str = "",
) -> dict[str, Any]:
    """Select cohesive academic Anchor + compatible donor slides across cached HF scientific templates."""
    bank_supplied = bank is not None
    bank = bank or build_or_load_scientific_bank(cache_dir)
    req_specs = _normalize_scene_requirements(
        scenes,
        scene_requirements,
        topic=topic,
        brief_text=brief_text,
        default_scenes=DEFAULT_SCIENTIFIC_SCENES,
        aliases=SCENE_ALIASES,
    )
    req_scenes = [str(r["scene"]) for r in req_specs]
    req_orig_scenes = [str(r["orig_scene"]) for r in req_specs]
    raw_style_hint = style if style is not None else palette
    project_profile = infer_project_design_profile(
        topic,
        brief_text=brief_text,
        mode_hint="scientific",
        prefer_dark=False,
    )
    target_fam = infer_scientific_style(topic, style_hint=raw_style_hint, brief_text=brief_text)
    t_low = (topic or "").lower()
    is_thesis = any(k in t_low for k in ("论文答辩", "毕业", "学位", "硕士", "博士"))
    wants_data_charts = any(
        (r.get("needs_chart") is True or r.get("has_real_data") is True)
        or (
            r.get("needs_chart") is not False
            and r.get("has_real_data") is not False
            and (
                r["orig_scene"] in ("data_benchmark", "kpi_metrics")
                or r["scene"] in ("data_benchmark", "kpi_metrics", "market_charts", "experimental_results")
            )
        )
        for r in req_specs
    )

    def _compute_deck_fit_info(
        d: dict[str, Any],
        dna: dict[str, Any],
        strong: int,
        avg_pics_per_slide: float,
        is_mega_kit: bool,
        vertical_mismatch: float,
    ) -> tuple[float, str, str]:
        doms = dna.get("vertical_domains") or []
        anchor_dom = str(dna.get("vertical_domain") or (doms[0] if doms else "general_academic"))
        fit_cov = min(1.0, strong / max(1, min(len(req_specs), 7))) * 58.0
        fit_dom = (1.0 - vertical_mismatch) * 22.0
        fit_chart = 12.0 if (int(d.get("total_charts", 0)) >= 1 or not wants_data_charts) else 0.0
        fit_clean = 8.0 if (not is_mega_kit and avg_pics_per_slide < 2.8) else (3.0 if not is_mega_kit else 0.0)
        if avg_pics_per_slide >= 2.2 and int(d.get("total_charts", 0)) == 0 and wants_data_charts:
            fit_clean -= 10.0
        fit_score = round(max(0.0, min(100.0, fit_cov + fit_dom + fit_chart + fit_clean)), 1)
        fit_note = (
            f"domain={anchor_dom}; fit={fit_score}/100; "
            f"cov={strong}/{len(req_specs)}; charts={int(d.get('total_charts', 0))}; "
            f"avg_pics={avg_pics_per_slide:.1f}; vert_mismatch={vertical_mismatch:.2f}"
        )
        return fit_score, anchor_dom, fit_note

    def _score_candidates(
        src_bank: dict[str, Any],
        allowed_fams: Sequence[str] | None = None,
        recolor_pen: float = 0.0,
    ) -> list[tuple[float, int, dict[str, Any], dict[str, Any]]]:
        out: list[tuple[float, int, dict[str, Any], dict[str, Any]]] = []
        for d in src_bank.get("decks", []):
            if anchor_query:
                if anchor_query.lower() not in (d.get("name", "") + " " + d.get("rel", "")).lower():
                    continue
            else:
                if allowed_fams is not None and d.get("color_family") not in allowed_fams:
                    continue
            dna = extract_deck_design_dna(d)
            sz = d.get("size_pt") or [0.0, 0.0]
            std_bonus = 12.0 if abs(float(sz[0]) - 960.0) <= 4.0 else -8.0
            scen_bonus = _scientific_scenario_bonus(topic, d)
            tint_pen = 22.0 if (target_fam == "nsfc_navy" and any(k in d["name"] for k in ("粉", "pink"))) else 0.0
            slides_list = d.get("slides") or []
            n_sl = int(d.get("n_slides") or len(slides_list))
            total_content_pics = sum(
                int(s.get("pics") if s.get("pics") is not None else (s.get("pic") or 0))
                for s in slides_list
            )
            avg_pics_per_slide = total_content_pics / max(1, n_sl)
            kit_markers = sum(
                1 for s in slides_list[:12]
                if any(m in str(s.get("hdr") or "") for m in ("按需添加", "按需使用"))
            )
            is_mega_kit = (n_sl >= 45) or (kit_markers >= 2 and int(d.get("total_charts", 0)) == 0)
            bulky_pen = 28.0 if (is_mega_kit and not is_thesis) else 0.0
            vertical_mismatch = compute_vertical_domain_mismatch(topic, dna)
            photo_burden_pen = 0.0
            if (
                avg_pics_per_slide >= 2.2
                and int(d.get("total_charts", 0)) == 0
                and (
                    any(sc in ("data_benchmark", "kpi_metrics") for sc in req_orig_scenes + req_scenes)
                    or (scen_bonus < 25.0 and wants_data_charts)
                )
            ):
                photo_burden_pen += 22.0
            if vertical_mismatch >= 0.55 and scen_bonus < 25.0:
                photo_burden_pen += 38.0
            vert_pen = 0.0 if (scen_bonus >= 25.0 or vertical_mismatch >= 0.55) else (vertical_mismatch * 24.0)
            fam_bonus = 12.0 if d.get("color_family") == target_fam else 0.0
            chart_bonus = 10.0 if int(d.get("total_charts", 0)) >= 2 else (6.0 if int(d.get("total_charts", 0)) == 1 else 0.0)

            used: set[int] = set()
            strong = 0
            for req in req_specs:
                sc = str(req["scene"])
                best_s = None
                best_a = 0.0
                for s in slides_list:
                    if s["p"] in used:
                        continue
                    raw_a = _sci_slide_affinity(s, sc)
                    if raw_a <= 0.0:
                        continue
                    a = raw_a + slide_relation_compatibility(s, sc) * 0.4 + _structural_requirement_delta(s, req)
                    if a > best_a:
                        best_a = a
                        best_s = s
                if best_s is not None and best_a >= 70.0:
                    used.add(best_s["p"])
                    strong += 1

            fit_sc, fit_dom, fit_nt = _compute_deck_fit_info(
                d, dna, strong, avg_pics_per_slide, is_mega_kit, vertical_mismatch
            )
            dna["_fit_meta"] = (fit_sc, fit_dom, fit_nt, vertical_mismatch)

            capped_cool = min(115.0, float(d.get("deck_cool_score", 0.0)))
            score = (
                capped_cool * 0.55
                + strong * 7.5
                + std_bonus
                + scen_bonus
                + fam_bonus
                + chart_bonus
                - tint_pen
                - bulky_pen
                - vert_pen
                - photo_burden_pen
                - recolor_pen
            )
            out.append((round(score, 1), strong, d, dna))
        return out

    candidates = _score_candidates(bank, allowed_fams=[target_fam])
    if not candidates and not bank_supplied:
        root = _resolve_hf_root(cache_dir)
        existing_rels = {str(d.get("rel") or "") for d in bank.get("decks", [])}
        fetched = _fetch_uncached_manifest_templates(
            root,
            target_fam=None if anchor_query else target_fam,
            anchor_query=anchor_query,
            existing_rels=existing_rels,
            limit=2,
        )
        if fetched:
            bank = build_or_load_scientific_bank(cache_dir, force_rebuild=True)
            candidates = _score_candidates(bank, allowed_fams=[target_fam])

    _narrow_sci_fams = ("academic_purple", "crimson_award", "teal_lab", "warm_academic")
    if not anchor_query and target_fam in _narrow_sci_fams:
        need_general_fb = not candidates
        if candidates:
            best_native = max(candidates, key=lambda z: (z[0], z[1]))
            best_fit_sc, _, _, best_mm = best_native[3].get("_fit_meta", (0.0, "general_academic", "", 1.0))
            if best_mm >= 0.45 or best_fit_sc < 62.0:
                need_general_fb = True
        if need_general_fb:
            fb_cands = _score_candidates(bank, allowed_fams=["nsfc_navy", "slate_minimal"], recolor_pen=4.0)
            seen_ids = {c[2]["id"] for c in candidates}
            for fc in fb_cands:
                if fc[2]["id"] not in seen_ids:
                    candidates.append(fc)
                    seen_ids.add(fc[2]["id"])

    if not candidates and not anchor_query:
        fallback_fams = [f for f in (project_profile.get("preferred_styles") or []) if f != target_fam]
        if fallback_fams:
            candidates = _score_candidates(bank, allowed_fams=fallback_fams, recolor_pen=4.0)
    if not candidates:
        candidates = _score_candidates(bank, allowed_fams=None)
    if not candidates:
        raise ValueError("Scientific template bank is empty; run distillation or provide templates.")
    candidates.sort(key=lambda z: (-z[0], -z[1], -z[2].get("deck_cool_score", 0.0), str(z[2].get("name", ""))))
    if not anchor_query:
        top_score = candidates[0][0]
        mmr_band = [c for c in candidates if top_score - c[0] <= 10.0]
        anchor, anchor_dna = _select_mmr_scientific_anchor(mmr_band, topic, project_profile)
    else:
        _, _, anchor, anchor_dna = candidates[0]

    fit_meta = anchor_dna.pop("_fit_meta", None)
    for _, _, _, cand_dna in candidates:
        cand_dna.pop("_fit_meta", None)
    if fit_meta is not None:
        anchor_fit_score, anchor_domain, anchor_fit_note, _ = fit_meta
    else:
        anchor_doms = anchor_dna.get("vertical_domains") or []
        anchor_domain = str(anchor_dna.get("vertical_domain") or (anchor_doms[0] if anchor_doms else "general_academic"))
        anchor_fit_score = 70.0
        anchor_fit_note = f"domain={anchor_domain}; fit={anchor_fit_score}/100"

    def _sci_stem(nm: str) -> str:
        s = re.sub(r"【[^】]*】", "", nm or "")
        s = re.sub(r"\([^)]*\)|（[^）]*）", "", s)
        s = re.sub(r"^\d+[-_.\s]*|(?:深|浅|亮)?[蓝红紫绿橙粉白]+色系[-_.\s]*|编号\d+[、.\s]*", "", s)
        return s.strip().lower()

    anchor_stem = _sci_stem(anchor["name"])
    allowed_donor_fams = {anchor.get("color_family"), target_fam}

    used_anchor_p: set[int] = set()
    plan_slides: list[dict[str, Any]] = []
    donor_decks_used: dict[str, int] = {}

    for idx, req in enumerate(req_specs, start=1):
        sc = str(req["scene"])
        req_needs_chart = req.get("needs_chart")
        req_has_data = req.get("has_real_data")
        eff_no_chart = (req_needs_chart is False) or (req_has_data is False)
        wants_chart = (req_needs_chart is True or req_has_data is True) or (
            not eff_no_chart and sc in ("market_charts", "experimental_results")
        )
        rel_lookup_sc = "market_overview" if (eff_no_chart and sc in ("market_charts", "experimental_results", "finance_equity")) else sc
        best_a = 0.0
        best_adj_a = -1e9
        best_struct_d = 0.0
        best_s = None
        for s in anchor.get("slides", []):
            if s["p"] in used_anchor_p:
                continue
            a = _sci_slide_affinity(s, sc)
            if a <= 0.0 and eff_no_chart and sc in ("market_charts", "experimental_results", "finance_equity") and s.get("charts", 0) == 0:
                if s.get("scene") in ("general_layout", "market_overview", "pain_points", "comparison_table"):
                    a = float(s.get("cool_score", 50.0)) + 18.0
            if a <= 0.0:
                continue
            rel_b = slide_relation_compatibility(s, rel_lookup_sc) * 0.5
            if eff_no_chart and sc in ("market_charts", "experimental_results", "finance_equity"):
                rel_b = max(0.0, rel_b)
            struct_d = _structural_requirement_delta(s, req)
            adj_a = a + rel_b + struct_d
            if adj_a > best_adj_a:
                best_adj_a = adj_a
                best_struct_d = struct_d
                best_a = a
                best_s = s

        need_donor = sc not in ("cover", "toc", "closing") and (
            best_s is None
            or best_a < 76.0
            or best_struct_d <= -20.0
            or (wants_chart and best_s.get("charts", 0) == 0)
            or (sc == "comparison_table" and best_s.get("tables", 0) == 0)
        )
        chosen_donor = None
        if need_donor:
            cands: list[tuple[float, float, dict[str, Any], dict[str, Any]]] = []
            for dd in bank.get("decks", []):
                if dd["id"] == anchor["id"]:
                    continue
                if anchor_stem and _sci_stem(dd["name"]) == anchor_stem:
                    continue
                if dd.get("color_family") not in allowed_donor_fams:
                    continue
                if target_fam == "nsfc_navy" and any(k in dd["name"] for k in ("粉", "pink")):
                    continue
                if dd["rel"] not in donor_decks_used and len(donor_decks_used) >= max_donors:
                    continue
                reuse_b = 10.0 if dd["rel"] in donor_decks_used else 0.0
                hue_compat_b = _donor_hue_compatibility_delta(anchor, dd)
                d_sz = dd.get("size_pt") or [0.0, 0.0]
                a_sz = anchor.get("size_pt") or [0.0, 0.0]
                same_sz_b = 8.0 if (abs(float(d_sz[0]) - float(a_sz[0])) <= 4.0 and abs(float(d_sz[1]) - float(a_sz[1])) <= 4.0) else 0.0
                donor_vert_mm = compute_vertical_domain_mismatch(topic, dd)
                donor_vert_pen = donor_vert_mm * 24.0
                for ds in dd.get("slides", []):
                    narrow_pen = _narrow_donor_domain_penalty(topic, dd, ds, target_scene=sc)
                    if narrow_pen >= 35.0 and donor_vert_mm >= 0.45:
                        continue
                    da = _sci_slide_affinity(ds, sc)
                    if da <= 0.0 and eff_no_chart and sc in ("market_charts", "experimental_results", "finance_equity") and ds.get("charts", 0) == 0:
                        if ds.get("scene") in ("general_layout", "market_overview", "pain_points", "comparison_table"):
                            da = float(ds.get("cool_score", 50.0)) + 18.0
                    if da <= 0.0:
                        continue
                    rel_b = slide_relation_compatibility(ds, rel_lookup_sc) * 0.5
                    if eff_no_chart and sc in ("market_charts", "experimental_results", "finance_equity"):
                        rel_b = max(0.0, rel_b)
                    struct_d = _structural_requirement_delta(ds, req)
                    da_eff = da + rel_b + struct_d - donor_vert_pen - narrow_pen
                    base_cmp = best_adj_a if (best_s is not None and best_struct_d > -20.0) else 0.0
                    if da_eff >= max(76.0, base_cmp + 8.0):
                        if any(ps["rel"] == dd["rel"] and ps["orig_p"] == ds["p"] for ps in plan_slides):
                            continue
                        cands.append((da_eff + reuse_b + hue_compat_b + same_sz_b, da, dd, ds))
            if cands:
                cands.sort(key=lambda z: -z[0])
                _, da_raw, dd_win, ds_win = cands[0]
                chosen_donor = (da_raw, dd_win, ds_win)

        if chosen_donor is not None:
            da_raw, dd_win, ds_win = chosen_donor
            donor_decks_used[dd_win["rel"]] = donor_decks_used.get(dd_win["rel"], 0) + 1
            plan_slides.append({
                "out_slide": idx,
                "target_scene": sc,
                "scene_zh": SCENE_LABELS_ZH.get(sc, sc),
                "content_relation": infer_slide_content_relation(ds_win, target_scene=sc),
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
            })
        elif best_s is not None:
            used_anchor_p.add(int(best_s["p"]))
            plan_slides.append({
                "out_slide": idx,
                "target_scene": sc,
                "scene_zh": SCENE_LABELS_ZH.get(sc, sc),
                "content_relation": infer_slide_content_relation(best_s, target_scene=sc),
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
            })
        else:
            rem = [s for s in anchor.get("slides", []) if s["p"] not in used_anchor_p and s["p"] != 1]
            rem.sort(
                key=lambda z: -(
                    float(z.get("cool_score", 0.0))
                    + slide_relation_compatibility(z, sc)
                    + _structural_requirement_delta(z, req)
                )
            )
            if rem:
                fb = rem[0]
                used_anchor_p.add(int(fb["p"]))
                plan_slides.append({
                    "out_slide": idx,
                    "target_scene": sc,
                    "scene_zh": SCENE_LABELS_ZH.get(sc, sc),
                    "content_relation": infer_slide_content_relation(fb, target_scene=sc),
                    "source_role": "anchor_adapt",
                    "deck_name": anchor["name"],
                    "rel": anchor["rel"],
                    "path": anchor["path"],
                    "color_family": anchor["color_family"],
                    "orig_p": int(fb["p"]),
                    "orig_scene": fb["scene"],
                    "affinity": round(float(fb.get("cool_score", 55.0)), 1),
                    "hdr": fb.get("hdr", ""),
                    "n_t": fb.get("n_t", 0),
                    "charts": fb.get("charts", 0),
                    "tables": fb.get("tables", 0),
                })

    fit_profile = {
        **project_profile,
        "design_world": "academic_editorial",
        "preferred_polarity": "light",
        "primary_style": target_fam,
        "preferred_styles": [target_fam],
    }
    preserve_native, preserve_reason = native_palette_fit(anchor_dna, fit_profile)

    return {
        "mode": "scientific",
        "topic": topic,
        "resolved_style": target_fam,
        "style_zh": target_fam,
        "font_profile": SCIENTIFIC_FONT_PROFILES.get(target_fam, SCIENTIFIC_FONT_PROFILES["nsfc_navy"]),
        "design_dna": anchor_dna,
        "anchor_domain": anchor_domain,
        "anchor_fit_score": anchor_fit_score,
        "anchor_fit_note": anchor_fit_note,
        "design_world": "academic_editorial",
        "project_archetype": project_profile["archetype"],
        "preserve_native_palette": preserve_native,
        "native_palette_reason": preserve_reason,
        "project_design_profile": project_profile,
        "anchor_deck": {
            "name": anchor["name"],
            "rel": anchor["rel"],
            "path": anchor["path"],
            "color_family": anchor["color_family"],
            "size_pt": anchor["size_pt"],
            "deck_cool_score": anchor["deck_cool_score"],
            "cover_editable": anchor["cover_editable"],
        },
        "slides": plan_slides,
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
    seq = [
        {
            "src": _ensure_local_sci_pptx(item),
            "slide": int(item["orig_p"]),
            "orig_p": int(item["orig_p"]),
            "source_role": item["source_role"],
            "target_scene": item["target_scene"],
            "color_family": item.get("color_family"),
            "note": f"S{item['out_slide']:02d} {item['target_scene']} ({item['deck_name']} P{item['orig_p']})",
        }
        for item in plan["slides"]
    ]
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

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
    _CLOSING_THANK_RE,
    _INSTRUCTION_OR_HELP_SLIDE_RE,
    _count_slide_items,
    _is_clean_closing_slide,
    _is_instruction_or_help_slide,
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
from .scene_validator import slide_meta_satisfies_scene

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
    "templates/国家自然科学申报PPT/3深蓝白色系-国家自然科学项目申请答辩结题汇报PPT.pptx",
    "templates/国家自然科学申报PPT/1深蓝色系-国家自然科学项目申请答辩结题汇报PPT.pptx",
    "templates/国家自然科学申报PPT/2亮蓝白色系-国家自然科学项目申请答辩结题汇报PPT.pptx",
    "templates/自然科学基金科研申报PPT/【蓝色】编号01、国家自然科学基金科研申请汇报答辩PPT模板.pptx",
    "templates/广东科学进步奖-高性能全固态锂电池/高性能全固态锂电池(蓝）.pptx",
    "templates/科研报告ppt-原子显微镜/基于原子力显微镜 -浅蓝色.pptx",
    "templates/重点项目结题答辩PPT/红色-重点项目结题答辩.pptx",
    "templates/论文答辩汇报/开题答辩PPT/学术答辩合集/Z-202中期答辩ppt/Z-202紫色毕业论文中期答辩通用模板 （红、紫、蓝、绿）01.pptx",
    "templates/国家自然科学申报PPT/7紫色系-国家自然科学项目申请答辩结题汇报PPT.pptx",
]


def _classify_color_family(name: str, theme_accent: str | None) -> str:
    nm = name.lower()
    if any(k in nm for k in ("红", "red")):
        return "crimson_award"
    if any(k in nm for k in ("紫", "purple")):
        return "academic_purple"
    if any(k in nm for k in ("绿", "teal", "green")):
        return "teal_lab"
    if any(k in nm for k in ("橙", "orange", "黄")):
        return "warm_academic"
    if any(k in nm for k in ("蓝", "blue", "深蓝", "浅蓝")):
        return "nsfc_navy"
    if theme_accent:
        _, c, h = hex_to_oklch(theme_accent)
        if c > 0.04:
            if h < 35 or h >= 330:
                return "crimson_award"
            if 145 <= h <= 195:
                return "teal_lab"
            if 265 <= h < 330:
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

    if _INSTRUCTION_OR_HELP_SLIDE_RE.search(joined):
        return "instruction_help", ["instruction_help"], 0.0

    if pno == 1:
        scene = "cover"
    elif (
        (pno >= max(3, total_slides - 1) or pno == total_slides)
        and n_tables == 0
        and n_charts == 0
        and len(texts) <= 10
        and any(k in low for k in ("感谢", "thank", "批评", "指正", "聆听", "汇报完毕", "q&a"))
    ):
        scene = "closing"
    elif any(k in joined for k in ("汇报目录", "目录", "提纲")) or "contents" in low:
        scene = "toc"
    elif len(texts) <= 6 and re.search(r"(^|[\s/])0?[1-6]([\s/]|$)", joined) and u_sum <= 80:
        scene = "section_divider"
    elif n_tables >= 1 or (len(texts) >= 8 and any(k in joined for k in ("考核指标", "指标对比", "对比分析", "预期目标", "经费预算"))):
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
    if n_tables >= 1 and scene != "timeline_roadmap":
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
        if cached.get("total_files", 0) == len(pptx_files):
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
                    slides_meta.append({
                        "p": pno,
                        "scene": sc,
                        "tags": tags,
                        "cool_score": sc_score,
                        "hdr": txts[0][:36] if txts else "",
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
        "version": "scientific_slide_bank_v1",
        "total_files": len(pptx_files),
        "total_decks": len(decks_portable),
        "decks": decks_portable,
    }
    root.mkdir(parents=True, exist_ok=True)
    idx_path.write_text(json.dumps(bank_portable, ensure_ascii=False, indent=2), encoding="utf-8")
    return _with_runtime_paths(bank_portable, root)


def _is_repeated_chapter_divider_toc(s: dict[str, Any], deck: dict[str, Any] | None) -> bool:
    """Detect partial-highlight chapter divider repeats (e.g. 3+ near-identical TOC-tagged slides at p=2, 6, 11, 16)."""
    if not deck:
        return False
    pno = int(s.get("p", 0) or 0)
    s_hdr = str(s.get("hdr") or "").strip()
    generic_toc_hdrs = {"目录", "汇报目录", "目录导航", "提纲", "汇报提纲", "CONTENT", "CONTENTS", "CATALOG", "INDEX"}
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
    if pno in (2, 3) and s_hdr.upper() in generic_toc_hdrs:
        mid_exact = [
            x for x in toc_like
            if int(x.get("p", 0) or 0) > 3
            and str(x.get("hdr") or "").strip().upper() == s_hdr.upper()
            and abs(_count_slide_items(x.get("n_t")) - s_nt) <= 1
        ]
        return len(mid_exact) >= 2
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
    sc = s["scene"]
    tags = set(s.get("tags", []))
    base = float(s.get("cool_score", 50.0))
    if target_scene == "cover":
        return (base + 30.0) if s["p"] == 1 else 0.0
    if target_scene == "closing":
        if int(s.get("p", 0) or 0) == 1:
            return 0.0
        hdr_c = str(s.get("hdr") or "")
        nt_c = _count_slide_items(s.get("n_t"))
        us_c = float(s.get("u_sum", 0) or 0)
        # Reject multi-header/institution-wall pseudo-closing pages (>=8 boxes with >=85 chars) that duplicate closing_title
        if nt_c > 8 or (nt_c >= 7 and us_c >= 85.0):
            return 0.0
        if sc == "closing" or bool(_CLOSING_THANK_RE.search(hdr_c)):
            # Clean closing slides have 1-5 slots; 6-10 slot metadata/author walls score <60 so hybrid mode upgrades them
            if nt_c <= 5 and us_c <= 65.0:
                return max(5.0, base + 32.0)
            return min(58.0, max(10.0, base * 0.62))
        return 0.0
    if target_scene == "toc":
        if sc != "toc" and not slide_meta_satisfies_scene(s, "toc", mode="scientific"):
            return 0.0
        pno = int(s.get("p", 0) or 0)
        hdr_t = str(s.get("hdr") or "").strip()
        toc_score = base + (25.0 if sc == "toc" else 14.0)
        if pno in (2, 3):
            toc_score += 12.0
        elif pno > 3:
            toc_score -= 30.0
        if any(k in hdr_t.upper() for k in ("目录", "提纲", "CONTENT", "CATALOG")):
            toc_score += 8.0
        if _is_repeated_chapter_divider_toc(s, deck):
            toc_score -= 48.0
        return max(5.0, toc_score)
    if target_scene == "comparison_table":
        hdr_s = str(s.get("hdr") or "")
        is_gantt_sched = sc == "timeline_roadmap" or any(k in hdr_s for k in ("进度", "年度计划", "实施计划", "时间安排", "日程"))
        if _count_slide_items(s.get("tables")) >= 1:
            return (base * 0.45) if is_gantt_sched else (base + 28.0)
        return max(5.0, base - 8.0) if (sc == "comparison_table" and not is_gantt_sched and int(s.get("n_t", 0)) >= 8) else 0.0
    if target_scene in ("market_charts", "experimental_results"):
        fig_bonus = 9.0 if 1 <= int(s.get("pics", 0)) <= 3 else 0.0
        if _count_slide_items(s.get("charts")) >= 1:
            return base + 28.0 + fig_bonus
        if sc == target_scene:
            return base + 20.0 + fig_bonus
        if target_scene == "experimental_results" and "has_pics" in tags and s.get("n_t", 0) >= 5:
            return base + 18.0 + fig_bonus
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
            aff = _sci_slide_affinity(s, scene, deck=d)
            if aff > 0:
                hits.append({"score": round(aff, 1), "deck_name": d["name"], "rel": d["rel"], **s})
    hits.sort(key=lambda x: -x["score"])
    return hits[:top_k]


def plan_scientific_deck(
    topic: str,
    *,
    palette: str = "nsfc_navy",
    scenes: Sequence[str] | None = None,
    anchor_query: str | None = None,
    variant: int | None = None,
    max_donors: int = 1,
    bank: dict[str, Any] | None = None,
    cache_dir: Path | None = None,
    record_usage: bool = True,
) -> dict[str, Any]:
    """Select cohesive academic Anchor + compatible donor slides across cached HF scientific templates."""
    bank = bank or build_or_load_scientific_bank(cache_dir)
    req_scenes = list(scenes) if scenes else list(DEFAULT_SCIENTIFIC_SCENES)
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
    for d in bank.get("decks", []):
        if not anchor_query and has_editable_sci_cover and not d.get("cover_editable", True):
            continue
        if anchor_query:
            if anchor_query.lower() not in (d.get("name", "") + " " + d.get("rel", "")).lower():
                continue
        elif not is_auto_pal:
            if d.get("color_family") != target_fam:
                continue
        # Prefer standard 960x540 clean academic decks and penalize photo-heavy clinical/bone-repair decks
        std_bonus = 10.0 if abs(d["size_pt"][0] - 960.0) <= 4.0 else 0.0
        nsfc_bonus = 8.0 if (
            "学术答辩静" not in d["name"]
            and "组会" not in d["name"]
            and any(k in d["name"] for k in ("国家自然", "自然科学", "科学进步", "通用模板", "毕业论文", "开题", "重点研发"))
        ) else 0.0
        core_bonus = 6.0 if (d.get("rel") in _SCI_CORE_TEMPLATES and "组会" not in d["name"]) else 0.0
        fam_bonus = (5.0 if is_auto_pal else 24.0) if d.get("color_family") == inferred_fam else 0.0
        tint_pen = 16.0 if any(k in d["name"] for k in ("粉", "pink")) else (18.0 if "学术答辩静" in d["name"] else 0.0)
        total_pics_d = sum(int(s.get("pics", 0)) for s in d.get("slides", []))
        avg_pics = total_pics_d / max(1, len(d.get("slides", [])))
        cov_toc_pics = sum(int(s.get("pics", 0)) for s in d.get("slides", [])[:2])
        heavy_pic_pen = max(0.0, (avg_pics - 3.2) * 5.5) + max(0.0, (cov_toc_pics - 4) * 3.0)
        raw_rec = 0.0 if anchor_query else anchor_recency_penalty(d.get("name", ""), usage)
        rec_pen = min(12.0, raw_rec * 0.27)
        used: set[int] = set()
        strong = 0
        for sc in req_scenes:
            best_s = None
            best_a = 0.0
            for s in d.get("slides", []):
                if s["p"] in used:
                    continue
                a = _sci_slide_affinity(s, sc, deck=d)
                if a > best_a:
                    best_a = a
                    best_s = s
            if best_s is not None and best_a >= 70.0:
                used.add(best_s["p"])
                strong += 1
        score = (
            min(float(d.get("deck_cool_score", 0.0)), 115.0) * 0.32
            + min(strong, 5) * 2.5
            + fam_bonus
            + std_bonus
            + nsfc_bonus
            + core_bonus
            - tint_pen
            - heavy_pic_pen
            - rec_pen
        )
        candidates.append((round(score, 1), strong, d))

    if not candidates:
        candidates = [(d.get("deck_cool_score", 0.0), d.get("unique_scenes", 0), d) for d in bank.get("decks", [])]
    if not candidates:
        raise ValueError("Scientific template bank is empty; run distillation or provide templates.")
    candidates.sort(key=lambda z: (-z[0], -z[1]))
    if anchor_query:
        _, _, anchor = candidates[0]
    else:
        win_s = 22.0 if is_auto_pal else 15.0
        pool_s = 45 if is_auto_pal else 12
        anchor = select_diverse_anchor(candidates, topic=topic, variant=variant, score_window=win_s, max_pool=pool_s)
    if is_auto_pal and anchor.get("color_family"):
        target_fam = str(anchor["color_family"])

    def _sci_stem(nm: str) -> str:
        s = re.sub(r"【[^】]*】", "", nm or "")
        s = re.sub(r"\([^)]*\)|（[^）]*）", "", s)
        s = re.sub(r"^\d+[-_.\s]*|(?:深|浅|亮)?[蓝红紫绿橙粉白]+色系[-_.\s]*|编号\d+[、.\s]*", "", s)
        return s.strip().lower()

    anchor_stem = _sci_stem(anchor["name"])
    anchor_usable_count = sum(1 for s in anchor.get("slides", []) if not _is_instruction_or_help_slide(s))
    if max_donors <= 0:
        deck_max_donors = 0
    elif len(req_scenes) > max(1, anchor_usable_count):
        deck_max_donors = max(max_donors, min(3, 1 + (len(req_scenes) - anchor_usable_count + 2) // 3))
    else:
        deck_max_donors = max_donors

    used_anchor_p: set[int] = set()
    plan_slides: list[dict[str, Any]] = []
    donor_decks_used: dict[str, int] = {}

    for idx, orig_sc in enumerate(req_scenes, start=1):
        sc = SCENE_ALIASES.get(orig_sc, orig_sc)
        best_a = 0.0
        best_s = None
        for s in anchor.get("slides", []):
            if s["p"] in used_anchor_p:
                continue
            a = _sci_slide_affinity(s, sc, deck=anchor)
            if a > best_a:
                best_a = a
                best_s = s

        missing_charts = sc in ("market_charts", "experimental_results") and (best_s is None or _count_slide_items(best_s.get("charts")) == 0)
        missing_tables = sc == "comparison_table" and (best_s is None or _count_slide_items(best_s.get("tables")) == 0)
        anchor_lacks_struct_widget = missing_charts or missing_tables

        # Anchor-first cohesion: keep anchor slide whenever anchor already satisfies the scene (best_a >= 60.0)
        # and does not lack a required native chart/table widget.
        need_donor = (
            deck_max_donors > 0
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

            def _collect_sci_donors(donor_cap: int) -> list[tuple[float, float, dict[str, Any], dict[str, Any]]]:
                out_c: list[tuple[float, float, dict[str, Any], dict[str, Any]]] = []
                for dd in bank.get("decks", []):
                    if dd["id"] == anchor["id"]:
                        continue
                    if anchor_stem and _sci_stem(dd["name"]) == anchor_stem:
                        continue
                    if dd.get("color_family") != target_fam:
                        continue
                    if target_fam == "nsfc_navy" and any(k in dd["name"] for k in ("粉", "pink")):
                        continue
                    if dd["rel"] not in donor_decks_used and len(donor_decks_used) >= donor_cap:
                        continue
                    reuse_b = 14.0 if dd["rel"] in donor_decks_used else 0.0
                    exact_fam_b = 40.0 if dd.get("color_family") == anchor.get("color_family") else 0.0
                    same_sz_b = 8.0 if tuple(round(x) for x in dd["size_pt"]) == tuple(round(x) for x in anchor["size_pt"]) else 0.0
                    core_d_b = 16.0 if dd.get("rel") in _SCI_CORE_TEMPLATES else 0.0
                    dump_pen = 22.0 if ("学术答辩静" in dd["name"] or dd["name"] in ("学术答辩-69", "学术答辩-08")) else 0.0
                    for ds in dd.get("slides", []):
                        if _is_instruction_or_help_slide(ds):
                            continue
                        if widget_only_rescue:
                            if missing_charts and _count_slide_items(ds.get("charts")) == 0:
                                continue
                            if missing_tables and _count_slide_items(ds.get("tables")) == 0:
                                continue
                        da = _sci_slide_affinity(ds, sc, deck=dd)
                        min_thresh = 60.0 if (best_s is None or best_a < 60.0 or widget_only_rescue) else max(76.0, best_a + 8.0)
                        if da >= 60.0 and da >= min_thresh:
                            if any(ps["rel"] == dd["rel"] and ps["orig_p"] == ds["p"] for ps in plan_slides):
                                continue
                            d_rec_pen = donor_recency_penalty(dd["name"], int(ds["p"]), usage)
                            out_c.append((da + reuse_b + exact_fam_b + same_sz_b + core_d_b - dump_pen - d_rec_pen, da, dd, ds))
                return out_c

            cands = _collect_sci_donors(eff_max_donors)
            if not cands and sc == "closing" and (best_s is None or best_a < 60.0) and eff_max_donors > 0:
                cands = _collect_sci_donors(eff_max_donors + 1)
            if cands:
                cands.sort(key=lambda z: -z[0])
                chosen_donor = select_diverse_donor(
                    cands,
                    topic=topic,
                    scene_salt=f"{idx}:{sc}",
                    variant=variant,
                    score_window=9.5,
                    max_pool=5,
                )

        if chosen_donor is not None:
            da_raw, dd_win, ds_win = chosen_donor
            donor_decks_used[dd_win["rel"]] = donor_decks_used.get(dd_win["rel"], 0) + 1
            plan_slides.append({
                "out_slide": idx,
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
            })
        elif best_s is not None:
            used_anchor_p.add(int(best_s["p"]))
            plan_slides.append({
                "out_slide": idx,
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
            })
        else:
            if sc == "closing":
                total_anc = len(anchor.get("slides", []))
                rem = [
                    s
                    for s in anchor.get("slides", [])
                    if s["p"] not in used_anchor_p
                    and int(s.get("p", 0)) != 1
                    and _is_clean_closing_slide(s)
                    and (
                        s.get("scene") in ("closing", "section_divider")
                        or (int(s.get("p", 0)) == total_anc and _count_slide_items(s.get("n_t")) <= 8)
                    )
                ]
                if not rem:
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
                        if s["p"] not in used_anchor_p and _is_clean_closing_slide(s)
                    ]
                rem.sort(key=lambda z: (_count_slide_items(z.get("n_t")), -float(z.get("cool_score", 0.0))))
            else:
                rem = [
                    s for s in anchor.get("slides", [])
                    if s["p"] not in used_anchor_p
                    and not _is_instruction_or_help_slide(s)
                    and slide_meta_satisfies_scene(s, sc, mode="scientific")
                ]
                if not rem and sc != "cover":
                    rem = [
                        s for s in anchor.get("slides", [])
                        if s["p"] not in used_anchor_p
                        and int(s.get("p", 0)) != 1
                        and not _is_instruction_or_help_slide(s)
                        and s.get("scene") not in ("cover", "closing", "section_divider")
                        and int(s.get("n_t", 0)) >= 4
                    ]
                if not rem:
                    rem = [
                        s for s in anchor.get("slides", [])
                        if s["p"] not in used_anchor_p
                        and not _is_instruction_or_help_slide(s)
                        and (int(s.get("p", 0)) == 1 if sc == "cover" else int(s.get("p", 0)) != 1)
                    ]
                rem.sort(key=lambda z: -float(z.get("cool_score", 0.0)))
            if rem:
                fb = rem[0]
                if int(fb["p"]) != 1 or sc == "cover":
                    used_anchor_p.add(int(fb["p"]))
                plan_slides.append({
                    "out_slide": idx,
                    "target_scene": sc,
                    "scene_zh": SCENE_LABELS_ZH.get(orig_sc, SCENE_LABELS_ZH.get(sc, sc)),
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

    if record_usage:
        donor_used_pairs = [
            (str(ps["deck_name"]), int(ps["orig_p"]))
            for ps in plan_slides
            if ps.get("source_role") == "donor"
        ]
        record_plan_usage(anchor["name"], donor_used_pairs, cache_dir=cache_dir)

    return {
        "mode": "scientific",
        "topic": topic,
        "resolved_style": target_fam,
        "style_zh": target_fam,
        "font_profile": SCIENTIFIC_FONT_PROFILES.get(target_fam, SCIENTIFIC_FONT_PROFILES["nsfc_navy"]),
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


def recommend_scientific_catalog(
    topic: str,
    *,
    palette: str = "auto",
    top_k: int = 10,
    cache_dir: Path | None = None,
) -> dict[str, Any]:
    """Return stratified, cross-palette, non-repeating academic anchor decks across all 6 palettes."""
    bank = build_or_load_scientific_bank(cache_dir)
    usage = load_recent_usage(cache_dir)
    is_auto = not palette or palette == "auto"
    primary_fam = infer_scientific_palette(topic, style_hint=palette)

    buckets: dict[str, list[tuple[float, bool, dict[str, Any]]]] = {}
    for d in bank.get("decks", []):
        fam = str(d.get("color_family") or "nsfc_navy")
        if not is_auto and fam != primary_fam:
            continue
        if any(k in d.get("name", "") for k in ("粉", "pink")):
            continue
        rec_pen = anchor_recency_penalty(d.get("name", ""), usage)
        total_pics_d = sum(int(s.get("pics", 0)) for s in d.get("slides", []))
        avg_pics = total_pics_d / max(1, len(d.get("slides", [])))
        heavy_pic_pen = max(0.0, (avg_pics - 3.2) * 5.5)
        fam_b = 4.5 if fam == primary_fam else 0.0
        std_b = 8.0 if abs(d["size_pt"][0] - 960.0) <= 4.0 else 0.0
        jitter = (topic_hash_int(topic, str(d.get("name", ""))) % 130) / 10.0
        sc = round(min(float(d.get("deck_cool_score", 0.0)), 115.0) * 0.35 + fam_b + std_b + jitter - heavy_pic_pen - rec_pen, 1)
        buckets.setdefault(fam, []).append((sc, rec_pen > 0, d))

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
                sc, was_recent, d = b_list[round_idx]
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
                    "recently_used": was_recent,
                    "slides_total": len(d.get("slides") or []),
                    "charts": d.get("total_charts", 0),
                    "tables": d.get("total_tables", 0),
                    "scenes_available": sc_set,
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

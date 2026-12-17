"""Custom user-uploaded PPTX template deconstructor & non-destructive slide selector.

Allows any user or enterprise `.pptx` template to be inspected (`openppt inspect-template`)
and assembled (`openppt assemble --template user.pptx [--slides 1,3,5,8 | --scenes ...]`)
into a 1-pass `contract.json` + `spec_template.json` without modifying the original file.
"""
from __future__ import annotations

import json
from pathlib import Path
import re
from typing import Any, Sequence
import zipfile

from lxml import etree as ET

from ..critic.renderer import render_pptx_to_pngs
from ..ooxml.package import A_NS, C_NS, EMU, NS, P_NS
from ..rewriter.slot_contract import extract_slot_contract
from .cool_bank import SCENE_ALIASES, SCENE_LABELS_ZH
from .scene_validator import slide_meta_satisfies_scene

_PROMO_OR_TRASH_RE = re.compile(
    r"(稻壳儿|docer|觅元素|包图网|千图网|摄图网|演界网|第一ppt|优品ppt|变色龙|islide|"
    r"字体说明|字体版权|版权声明|商用授权|模板使用说明|使用指南|感谢您的下载|感谢下载|"
    r"更多模板|海量素材|矢量图标库|可编辑图标|常用图标|替换图片方法)",
    re.IGNORECASE,
)
_CLOSING_RE = re.compile(
    r"(感谢聆听|感谢观看|感谢您的|敬请批评|批评指正|谢谢大家|汇报完毕|thank\s*you|thanks\s*for|q\s*&\s*a)",
    re.IGNORECASE,
)
_TOC_RE = re.compile(r"^(?:目录|汇报目录|汇报提纲|contents?|agenda|catalog|index)\b", re.IGNORECASE)


def _infer_custom_slide_scene(
    *,
    pno: int,
    total_slides: int,
    slots: list[dict[str, Any]],
    n_charts: int,
    n_tables: int,
    n_content_pics: int,
    n_vec_shapes: int,
) -> tuple[str, bool, str]:
    """Return `(inferred_scene, is_promo_or_skip, layout_summary)` for a slide in a user-provided `.pptx`."""
    texts = [str(s.get("text") or "").strip() for s in slots if str(s.get("text") or "").strip()]
    joined = " ".join(texts)
    low = joined.lower()
    total_chars = sum(len(re.sub(r"\s+", "", t)) for t in texts)
    lead_hdr = texts[0] if texts else ""

    # 1. Quarantine vendor promo / copyright / icon-dump pages
    if _PROMO_OR_TRASH_RE.search(joined):
        return ("template_promo", True, "模板宣传/版权/使用说明页 (自动跳过)")
    if pno > 1 and len(texts) <= 2 and total_chars <= 14 and n_vec_shapes >= 28 and n_charts == 0 and n_tables == 0 and n_content_pics == 0:
        return ("template_promo", True, f"矢量图标素材库页 ({n_vec_shapes} 个图形，自动跳过)")
    if len(texts) == 0 and n_charts == 0 and n_tables == 0 and n_content_pics == 0:
        return ("template_promo", True, "纯背景/无槽位空白页 (自动跳过)")

    # 2. Cover / Closing / TOC / Section Divider
    if pno == 1:
        return ("cover", False, f"封面主视觉 ({len(slots)} 文本槽 + {n_content_pics} 配图位)")

    if (pno >= max(3, total_slides - 2) or len(texts) <= 5) and _CLOSING_RE.search(joined) and n_charts == 0 and n_tables == 0:
        return ("closing", False, f"封底致谢页 ({len(slots)} 文本槽)")

    if (_TOC_RE.search(lead_hdr) or any(_TOC_RE.match(t) for t in texts[:3])) and n_charts == 0 and n_tables == 0 and len(slots) >= 3:
        return ("toc", False, f"目录导航页 ({len(slots)} 文本槽)")

    max_pt = max((float(s.get("max_pt") or 12.0) for s in slots), default=12.0)
    if len(slots) <= 3 and total_chars <= 36 and n_charts == 0 and n_tables == 0 and n_content_pics <= 1 and (
        max_pt >= 24.0 or bool(re.search(r"\b(?:0[1-9]|PART\s*\d|第[一二三四五六]部分|CHAPTER)\b", joined, re.IGNORECASE))
    ):
        return ("section_divider", False, f"章节过渡扉页 ({len(slots)} 文本槽)")

    # 3. Structural data & content scenes
    parts_desc: list[str] = [f"{len(slots)} 文本槽"]
    if n_charts:
        parts_desc.append(f"{n_charts} 原生图表")
    if n_tables:
        parts_desc.append(f"{n_tables} 原生表格")
    if n_content_pics:
        parts_desc.append(f"{n_content_pics} 内容图位")
    struct_desc = " + ".join(parts_desc)

    if n_tables >= 1:
        return ("comparison_table", False, f"原生表格/对比矩阵页 ({struct_desc})")
    if n_charts >= 1:
        if any(k in low for k in ("实验", "评测", "精度", "准确率", "benchmark", "ablation")):
            return ("experimental_results", False, f"实验图表分析页 ({struct_desc})")
        return ("market_charts", False, f"数据图表看板页 ({struct_desc})")
    if any(k in joined for k in ("历程", "路线", "规划", "里程碑", "进度", "阶段", "timeline", "roadmap")) or (
        len(re.findall(r"20\d{2}", joined)) >= 3
    ):
        return ("timeline_roadmap", False, f"时间轴/里程碑路线页 ({struct_desc})")
    if any(k in joined for k in ("痛点", "背景", "现状", "挑战", "问题", "需求")):
        return ("pain_points", False, f"痛点/背景拆解页 ({struct_desc})")
    if any(k in joined for k in ("流程", "步骤", "闭环", "链路", "方法", "工艺")):
        return ("process_workflow", False, f"流程/步骤闭环页 ({struct_desc})")
    if any(k in joined for k in ("架构", "核心技术", "原理", "框架", "模块", "系统", "方案")):
        return ("tech_architecture", False, f"技术架构/方案模块页 ({struct_desc})")
    if any(k in joined for k in ("商业", "盈利", "合作", "生态", "客户", "市场")):
        return ("business_model", False, f"商业模式/生态矩阵页 ({struct_desc})")
    if any(k in joined for k in ("团队", "成员", "顾问", "导师", "核心人员")):
        return ("team_org", False, f"团队与成员介绍页 ({struct_desc})")

    if n_content_pics >= 2:
        return ("case_impact", False, f"图文并茂案例展示页 ({struct_desc})")
    if len(slots) >= 8:
        return ("tech_architecture", False, f"多卡片高密度结构页 ({struct_desc})")
    return ("general_layout", False, f"通用图文内容页 ({struct_desc})")


def _detect_template_font_and_polarity(pptx_path: Path, contract: dict[str, Any]) -> tuple[dict[str, Any], str]:
    """Infer native font profile and dark/light stage polarity directly from user's `.pptx`."""
    font_counts: dict[str, int] = {}
    display_fonts: dict[str, int] = {}
    light_text_hits = 0
    dark_text_hits = 0

    for sl in contract.get("slides") or []:
        for slot in sl.get("slots") or []:
            mp = float(slot.get("max_pt") or 12.0)
            for fn in slot.get("fonts") or []:
                f_clean = str(fn).strip()
                if f_clean and not f_clean.startswith("+"):
                    font_counts[f_clean] = font_counts.get(f_clean, 0) + 1
                    if mp >= 22.0:
                        display_fonts[f_clean] = display_fonts.get(f_clean, 0) + 1
            for col in slot.get("colors") or []:
                c_hex = str(col).lstrip("#")
                if len(c_hex) == 6:
                    try:
                        r, g, b = int(c_hex[0:2], 16), int(c_hex[2:4], 16), int(c_hex[4:6], 16)
                        lum = (0.2126 * r + 0.7152 * g + 0.0722 * b) / 255.0
                        if lum >= 0.72:
                            light_text_hits += 1
                        elif lum <= 0.35:
                            dark_text_hits += 1
                    except Exception:
                        pass

    body_font = max(font_counts.items(), key=lambda kv: kv[1])[0] if font_counts else "HarmonyOS Sans SC"
    disp_font = max(display_fonts.items(), key=lambda kv: kv[1])[0] if display_fonts else body_font
    polarity = "dark" if light_text_hits > max(3, int(dark_text_hits * 1.15)) else "light"
    profile = {
        "display_ea": disp_font,
        "display_latin": disp_font,
        "heading_ea": disp_font,
        "heading_latin": disp_font,
        "body_bold_ea": body_font,
        "body_ea": body_font,
        "body_latin": body_font,
        "hero_brush_ea": disp_font,
        "display_min_pt": 24.0,
    }
    return profile, polarity


def inspect_custom_template(
    template_pptx: str | Path,
    out_dir: str | Path | None = None,
    *,
    render_preview: bool = False,
) -> dict[str, Any]:
    """Deconstruct a user-uploaded `.pptx` template into `template_profile.json`, `intro.md`, and optional PNG previews."""
    src_p = Path(template_pptx).resolve()
    if not src_p.is_file():
        raise FileNotFoundError(f"User template not found: {src_p}")

    contract = extract_slot_contract(src_p)
    sw_pt, sh_pt = (contract.get("slide_size_pt") or [960.0, 540.0])[:2]

    vec_counts: dict[int, int] = {}
    with zipfile.ZipFile(src_p, "r") as zf:
        slide_xmls = sorted(
            (n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
            key=lambda s: int(re.search(r"slide(\d+)\.xml", s).group(1)),
        )
        for idx, s_name in enumerate(slide_xmls, start=1):
            rt = ET.fromstring(zf.read(s_name))
            vec_counts[idx] = len(rt.findall(".//p:sp", NS)) + len(rt.findall(".//p:grpSp", NS))

    font_profile, polarity = _detect_template_font_and_polarity(src_p, contract)
    slides_raw = contract.get("slides") or []
    total_slides = len(slides_raw)

    slide_catalog: list[dict[str, Any]] = []
    usable_slides: list[int] = []
    skipped_promo_slides: list[int] = []

    for sl in slides_raw:
        pno = int(sl["slide"])
        vis_slots = [
            s for s in (sl.get("slots") or [])
            if (s.get("box_pt") or [0, 0, 0, 0])[0] < sw_pt - 2.0
            and (s.get("box_pt") or [0, 0, 0, 0])[1] < sh_pt - 2.0
        ]
        real_charts = [c for c in (sl.get("charts") or []) if not c.get("is_decorative")]
        real_tables = list(sl.get("tables") or [])
        content_pics = [p for p in (sl.get("replaceable_pics") or []) if p.get("role") == "content_photo"]

        sc_inf, is_skip, summary_zh = _infer_custom_slide_scene(
            pno=pno,
            total_slides=total_slides,
            slots=vis_slots,
            n_charts=len(real_charts),
            n_tables=len(real_tables),
            n_content_pics=len(content_pics),
            n_vec_shapes=vec_counts.get(pno, 0),
        )
        if is_skip:
            skipped_promo_slides.append(pno)
        else:
            usable_slides.append(pno)

        sample_txts = [
            str(s.get("text") or "").replace("\n", " ").strip()[:28]
            for s in vis_slots[:4]
            if str(s.get("text") or "").strip()
        ]
        u_sum = round(sum(float(s.get("orig_u") or 0.0) for s in vis_slots), 1)
        slide_catalog.append({
            "p": pno,
            "scene": sc_inf,
            "scene_zh": SCENE_LABELS_ZH.get(sc_inf, "宣传/说明页(跳过)" if is_skip else sc_inf),
            "skip": is_skip,
            "layout_summary": summary_zh,
            "n_t": len(vis_slots),
            "u_sum": u_sum,
            "charts": len(real_charts),
            "tables": len(real_tables),
            "pics": len(content_pics),
            "char_clusters": len(sl.get("char_clusters") or []),
            "hdr": sample_txts[0] if sample_txts else "",
            "preview_texts": sample_txts,
        })

    profile_out: dict[str, Any] = {
        "template_name": src_p.stem,
        "template_path": str(src_p),
        "slide_size_pt": [sw_pt, sh_pt],
        "polarity": polarity,
        "inferred_mode": "flagship_3d" if polarity == "dark" else "scientific",
        "font_profile": font_profile,
        "total_slides": total_slides,
        "usable_slides": usable_slides,
        "skipped_promo_slides": skipped_promo_slides,
        "slides": slide_catalog,
    }

    if out_dir is not None:
        od = Path(out_dir).resolve()
        od.mkdir(parents=True, exist_ok=True)
        (od / "template_profile.json").write_text(json.dumps(profile_out, ensure_ascii=False, indent=2), encoding="utf-8")
        (od / "contract_full.json").write_text(json.dumps(contract, ensure_ascii=False, indent=2), encoding="utf-8")

        md_lines = [
            f"# 自定义模板拆解报告：{src_p.name}",
            "",
            f"- **画布尺寸**：`{sw_pt:.0f} x {sh_pt:.0f} pt` | **明暗极性**：`{polarity}` | **主字体**：`{font_profile['display_ea']}` / `{font_profile['body_ea']}`",
            f"- **总页数**：`{total_slides}` 页（可用版式 `{len(usable_slides)}` 页，自动跳过宣传/图标页 `{skipped_promo_slides}`）",
            "",
            "## 逐页版式与承载能力清单",
            "",
            "| 页码 | 状态 | 识别场景 (`scene`) | 版式结构摘要 | 原文标题/示例 |",
            "|---:|:---:|:---|:---|:---|",
        ]
        for item in slide_catalog:
            st = "跳过" if item["skip"] else "可用"
            prev = " / ".join(item["preview_texts"][:2]) or "-"
            md_lines.append(
                f"| P{item['p']:02d} | {st} | `{item['scene']}` ({item['scene_zh']}) | {item['layout_summary']} | {prev} |"
            )
        md_lines.extend([
            "",
            "## 一键按需选页组装命令示例",
            "",
            "```bash",
            f'openppt assemble --template "{src_p}" --topic "你的汇报主题" --slides {",".join(str(p) for p in usable_slides[:8])} -o work/assembled.pptx --contract work/contract.json --spec-template work/spec_template.json',
            "```",
            "",
        ])
        (od / "intro.md").write_text("\n".join(md_lines), encoding="utf-8")
        profile_out["intro_md"] = str(od / "intro.md")
        profile_out["profile_json"] = str(od / "template_profile.json")

        if render_preview:
            r_dir = od / "renders"
            r_res = render_pptx_to_pngs(src_p, r_dir)
            profile_out["render"] = r_res
            if (r_dir / "overview_grid.png").is_file():
                profile_out["preview_grid"] = str((r_dir / "overview_grid.png").resolve())

    return profile_out


def plan_and_materialize_custom_template(
    template_pptx: str | Path,
    topic: str,
    *,
    slides: Sequence[int] | None = None,
    scenes: Sequence[str] | None = None,
) -> tuple[dict[str, Any], dict[str, Any]]:
    """Build `(plan, recipe)` from a user-provided `.pptx` template without modifying the source file."""
    prof = inspect_custom_template(template_pptx, out_dir=None, render_preview=False)
    src_p = Path(prof["template_path"])
    usable = [s for s in prof["slides"] if not s["skip"]]
    if not usable:
        raise ValueError(f"Custom template {src_p.name} has no editable non-promo slides.")

    by_p = {int(s["p"]): s for s in prof["slides"]}
    picked_entries: list[tuple[str, dict[str, Any]]] = []

    if slides:
        for pno in slides:
            if pno not in by_p:
                raise ValueError(f"Requested slide {pno} out of range (1..{prof['total_slides']}) in {src_p.name}")
            s_meta = by_p[pno]
            sc_tag = "general_layout" if s_meta["scene"] == "template_promo" else str(s_meta["scene"])
            picked_entries.append((sc_tag, s_meta))
    elif scenes:
        used_p: set[int] = set()
        for raw_sc in scenes:
            canon_sc = SCENE_ALIASES.get(raw_sc, raw_sc)
            best_s = None
            best_score = -1e9
            for s in usable:
                pno = int(s["p"])
                if not slide_meta_satisfies_scene(s, canon_sc, mode=prof["inferred_mode"]):
                    continue
                sc_bonus = 40.0 if s["scene"] == canon_sc else 0.0
                tb_bonus = 35.0 if (canon_sc == "comparison_table" and s["tables"] >= 1) else 0.0
                ch_bonus = 30.0 if (canon_sc in ("market_charts", "experimental_results") and s["charts"] >= 1) else 0.0
                reuse_pen = 55.0 if pno in used_p else 0.0
                score = sc_bonus + tb_bonus + ch_bonus + min(22.0, s["n_t"] * 1.4) - reuse_pen
                if score > best_score:
                    best_score = score
                    best_s = s
            if best_s is None:
                # Relaxed content fallback within user's own template (still excluding cover/closing/TOC/promo)
                pool = [
                    s for s in usable
                    if int(s["p"]) != 1
                    and s["scene"] not in ("cover", "toc", "closing", "section_divider")
                    and s["n_t"] >= 3
                ] or usable
                pool_unused = [s for s in pool if int(s["p"]) not in used_p] or pool
                best_s = max(pool_unused, key=lambda x: x["n_t"] + x["charts"] * 4 + x["tables"] * 4)
            used_p.add(int(best_s["p"]))
            picked_entries.append((canon_sc, best_s))
    else:
        # Default: keep all non-promo slides in the user template's natural narrative order!
        for s in usable:
            picked_entries.append((str(s["scene"]), s))

    plan_slides: list[dict[str, Any]] = []
    seq: list[dict[str, Any]] = []
    eff_style = "neon_blue" if prof["polarity"] == "dark" else "nsfc_navy"

    for out_idx, (target_sc, s_meta) in enumerate(picked_entries, start=1):
        pno = int(s_meta["p"])
        plan_slides.append({
            "out_slide": out_idx,
            "target_scene": target_sc,
            "scene_zh": SCENE_LABELS_ZH.get(target_sc, target_sc),
            "source_role": "anchor",
            "deck_name": prof["template_name"],
            "rel": src_p.name,
            "path": str(src_p),
            "color_family": eff_style,
            "orig_p": pno,
            "orig_scene": s_meta["scene"],
            "affinity": 100.0,
            "hdr": s_meta.get("hdr", ""),
            "n_t": s_meta.get("n_t", 0),
            "charts": s_meta.get("charts", 0),
            "tables": s_meta.get("tables", 0),
        })
        seq.append({
            "src": str(src_p),
            "slide": pno,
            "orig_p": pno,
            "source_role": "anchor",
            "target_scene": target_sc,
            "color_family": eff_style,
            "note": f"S{out_idx:02d} {target_sc} (Custom {src_p.name} P{pno})",
        })

    plan = {
        "mode": prof["inferred_mode"],
        "custom_user_template": True,
        "topic": topic,
        "resolved_style": eff_style,
        "font_profile": prof["font_profile"],
        "anchor_deck": {
            "name": prof["template_name"],
            "rel": src_p.name,
            "path": str(src_p),
            "color_family": eff_style,
            "size_pt": prof["slide_size_pt"],
            "deck_cool_score": 100.0,
            "cover_editable": True,
        },
        "slides": plan_slides,
    }
    recipe = {
        "mode": prof["inferred_mode"],
        "custom_user_template": True,
        "topic": topic,
        "resolved_style": eff_style,
        "font_profile": prof["font_profile"],
        "anchor_pptx": str(src_p),
        "anchor_color_family": eff_style,
        "bg_mode": "donor",
        "strip_timing_audio": True,
        "sequence": seq,
    }
    return plan, recipe

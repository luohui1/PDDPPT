"""Fixed-topic regression board: assemble -> layout-preview rewrite -> render -> one contact sheet per run.

Every case pins its anchor template (``anchor``) and template rotation memory is off, so two runs differ only by
code changes. Unfilled slots keep the template's own words (a layout preview); chapters drive the TOC/dividers.

    PYTHONPATH=src python scripts/regress_board.py --out <dir> [--only flag_grid,sci_toc5] [--no-render]

Writes ``<out>/<case>/`` (assembled.pptx, preview.pptx, png/, assemble.json, rewrite.json) and
``<out>/board.png`` (one row per case) plus ``<out>/summary.json``. PowerPoint COM rendering is serial and slow:
run this in the background.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
from pathlib import Path

os.environ.setdefault("OPENPPT_USAGE_FILE", "off")
for _k in ("OMP_NUM_THREADS", "MKL_NUM_THREADS", "OPENBLAS_NUM_THREADS"):
    os.environ.setdefault(_k, "1")

CASES: list[dict] = [
    {
        "id": "sci_toc3", "mode": "scientific", "anchor": "重点研发项目申报答辩",
        "topic": "基于扩散模型的医学影像分割方法研究",
        "scenes": "cover,toc,section_divider,pain_points,section_divider,tech_architecture,section_divider,"
                  "experimental_results,comparison_table,closing",
        "chapters": "研究背景,方法设计,实验验证",
    },
    {
        "id": "sci_toc5", "mode": "scientific", "anchor": "副教授职称",
        "topic": "钙钛矿光伏组件稳定性提升研究",
        "scenes": "cover,toc,section_divider,pain_points,section_divider,tech_architecture,section_divider,"
                  "process_workflow,section_divider,experimental_results,section_divider,timeline_roadmap,closing",
        "chapters": "研究背景,材料设计,工艺路线,性能验证,总结展望",
    },
    {
        "id": "sci_charts", "mode": "scientific", "anchor": "Z-202绿色毕业论文中期答辩",
        "topic": "智慧农业无人机植保市场分析",
        "scenes": "cover,toc,market_charts,comparison_table,experimental_results,closing",
        "chapters": "市场现状,竞品对比,应用成效",
    },
    {
        "id": "flag_toc3", "mode": "flagship_3d", "anchor": "25-蓝色模板",
        "topic": "高原电网智能巡检机器人",
        "scenes": "cover,toc,section_divider,pain_points,section_divider,tech_architecture,section_divider,"
                  "business_model,closing",
        "chapters": "行业痛点,核心技术,商业落地",
        "counts": "0,0,0,3,0,4,0,3,0",
    },
    {
        "id": "flag_charts", "mode": "flagship_3d", "anchor": "15-冠维科技",
        "topic": "低空物流智能调度系统",
        "scenes": "cover,toc,market_charts,comparison_table,tech_architecture,closing",
        "chapters": "市场机会,方案对比,系统架构",
    },
]


def _strip(v):
    if isinstance(v, str):
        return re.sub(r"^\[[^\]]*\]\s*", "", v)
    if isinstance(v, list):
        return [_strip(x) for x in v]
    return v


def _preview_spec(tpl: dict) -> dict:
    """Spec that keeps template words in unfilled slots: a layout preview of what the pipeline produced."""
    for k in list(tpl.get("sync_groups") or {}):
        tpl["sync_groups"][k] = _strip(tpl["sync_groups"][k])
    for sl in (tpl.get("slides") or {}).values():
        sl["slots"] = {a: _strip(b) for a, b in (sl.get("slots") or {}).items()}
        de = sl.get("drop_entries")
        if isinstance(de, dict) and de.get("extra"):
            de["extra"] = [_strip(x) for x in de["extra"]]
        for key in ("pics", "pic_guide", "hide_pics", "charts", "tables"):
            sl.pop(key, None)
    tpl["required_visuals"] = []
    return tpl


def _run_case(case: dict, out: Path, render: bool) -> dict:
    from openppt.cli import main as cli_main

    d = out / case["id"]
    d.mkdir(parents=True, exist_ok=True)
    row: dict = {"id": case["id"], "mode": case["mode"]}
    t0 = time.time()
    argv = [
        "assemble", "--mode", case["mode"], "--topic", case["topic"], "--scenes", case["scenes"],
        "--chapters", case["chapters"], "--anchor-query", case["anchor"],
        "-o", str(d / "assembled.pptx"), "--contract", str(d / "contract.json"),
        "--spec-template", str(d / "spec_template.json"),
    ]
    if case.get("counts"):
        argv += ["--counts", case["counts"]]
    row["assemble_exit"] = _capture(cli_main, argv, d / "assemble.json")
    if row["assemble_exit"] != 0 or not (d / "spec_template.json").is_file():
        return row
    spec = _preview_spec(json.loads((d / "spec_template.json").read_text(encoding="utf-8")))
    (d / "preview_spec.json").write_text(json.dumps(spec, ensure_ascii=False, indent=1), encoding="utf-8")
    argv = [
        "rewrite", str(d / "assembled.pptx"), "--spec", str(d / "preview_spec.json"),
        "--contract", str(d / "contract.json"), "-o", str(d / "preview.pptx"), "--report", str(d / "report.json"),
    ]
    if render:
        argv += ["--render-dir", str(d / "png")]
    row["rewrite_exit"] = _capture(cli_main, argv, d / "rewrite.json")
    try:
        asm = json.loads((d / "assemble.json").read_text(encoding="utf-8"))
        row["anchor"] = asm.get("anchor_deck")
        cp = asm.get("chapter_pages") or {}
        row["chapter_pages"] = {"requested": cp.get("requested"), "placed": cp.get("placed"), "warning": cp.get("warning")}
        rw = json.loads((d / "rewrite.json").read_text(encoding="utf-8"))
        q = rw.get("quality_score") or {}
        row["score"] = q.get("score")
        row["hard_issues"] = (rw.get("audit") or {}).get("hard_issues")
        row["blocking"] = (rw.get("delivery_status") or {}).get("blocking_reasons")
        row["toc"] = {k: rw.get(k) for k in ("toc_entry_shapes_removed", "toc_entries_cloned", "toc_entry_shapes_moved")}
    except (OSError, ValueError):
        pass
    row["seconds"] = round(time.time() - t0, 1)
    return row


def _capture(fn, argv: list[str], out_json: Path) -> int:
    import contextlib
    import io

    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        try:
            code = int(fn(argv))
        except SystemExit as exc:
            code = int(exc.code or 0)
    out_json.write_text(buf.getvalue(), encoding="utf-8")
    return code


def _board(out: Path, rows: list[dict]) -> None:
    from PIL import Image, ImageDraw, ImageFont

    tile_w, tile_h, per_row = 384, 216, 8
    lines: list[tuple[str, list[Path]]] = []
    for r in rows:
        pngs = sorted((out / r["id"] / "png").glob("slide_*.png"))
        if pngs:
            lines.append((f"{r['id']}  {r.get('anchor') or ''}  score={r.get('score')}", pngs))
    if not lines:
        return
    n_rows = sum(-(-len(p) // per_row) for _l, p in lines)
    sheet = Image.new("RGB", (per_row * (tile_w + 8) + 8, n_rows * (tile_h + 8) + len(lines) * 34 + 8), (18, 22, 30))
    dr = ImageDraw.Draw(sheet)
    try:
        font = ImageFont.truetype("C:/Windows/Fonts/msyhbd.ttc", 22)
    except OSError:
        font = ImageFont.load_default()
    y = 8
    for label, pngs in lines:
        dr.text((10, y), label, fill=(255, 220, 0), font=font)
        y += 34
        for i, p in enumerate(pngs):
            if i and i % per_row == 0:
                y += tile_h + 8
            sheet.paste(Image.open(p).convert("RGB").resize((tile_w, tile_h)), (8 + (i % per_row) * (tile_w + 8), y))
        y += tile_h + 8
    sheet.save(out / "board.png")


def main() -> int:
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--out", required=True)
    ap.add_argument("--only", default=None, help="Comma-separated case ids")
    ap.add_argument("--no-render", action="store_true")
    args = ap.parse_args()
    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    only = {x.strip() for x in (args.only or "").split(",") if x.strip()}
    rows = []
    for case in CASES:
        if only and case["id"] not in only:
            continue
        rows.append(_run_case(case, out, render=not args.no_render))
        print(json.dumps(rows[-1], ensure_ascii=False), flush=True)
    (out / "summary.json").write_text(json.dumps(rows, ensure_ascii=False, indent=1), encoding="utf-8")
    if not args.no_render:
        _board(out, rows)
    return 0 if all(r.get("assemble_exit") == 0 and r.get("rewrite_exit") in (0, 4) for r in rows) else 1


if __name__ == "__main__":
    sys.exit(main())

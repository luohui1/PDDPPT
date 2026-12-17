---
name: openppt
description: One-pass high-fidelity 3D flagship, real-paper academic, or custom-user-template .pptx generation with anti-homogenization catalog browsing, automatic split-char title merging, semantic slot roles, school emblem auto-fetching, custom PPTX deconstruction, single-slide hot-swap, and mandatory rendered visual acceptance.
---

# PDDPPT (OpenPPT Engine) High-Fidelity Execution Guide

> **⚠️ 非商业使用声明（禁止商用）**：本 Skill 及其关联的云端 PPT 模板库**仅供个人学习与学术科研使用**，**严禁用于任何商业用途**（含商业销售演示、付费代做、企业营利性提案、收费 SaaS/API 封装及任何二次分发等）。模板视觉版权归原作者所有，完整限制条款见 [`NOTICE.md`](./NOTICE.md)。

NEVER compute raw XML coordinates or draw flat synthetic boxes from scratch when real designer templates or a user's `.pptx` template are available. Follow this closed-loop workflow to preserve 100% of native designer colors, 3D lighting, calligraphy, and editable OOXML objects with **zero bombed pages, zero blank voids, and mandatory final visual verification**.

## Core Iron Rules

1. **Academic Presentations (`--mode scientific`) — Ask Affiliation & School Emblem First**:
   - When the user asks for an academic/scientific presentation (组会文献汇报、论文精读、开题/中期/毕业答辩、国自然/基金申报) in interactive chat and **has not specified** their university/institute or whether they want a school emblem:
     - **Ask briefly before assembling**: *"请问本次学术汇报所属的高校/科研机构是哪里？是否需要在封面/页角放置校徽？（需要的话我会自动为您检索高清透明校徽；不需要则生成无校徽纯净通用版）"*
     - **If they want a school emblem**: Run `openppt fetch-emblem "<学校或机构名>" -o <workdir>/emblem.png` and pass `--emblem <workdir>/emblem.png` to `openppt rewrite`.
     - **If they prefer no emblem (or in non-interactive automated runs)**: Omit `--emblem` so all donor university crests are automatically scrubbed.
   - For published papers, ALWAYS run `openppt paper-figs <arxiv_id_or_pdf> -o <workdir>/paper_figs` first to extract real 300-DPI paper figures (`fig_01.png..`), captions, and benchmark metrics (`paper_digest.json`).

2. **Three Template Modes — Cloud 3D Flagship, Cloud Scientific, or User's Own `.pptx`**:
   - **Mode A & B (Built-in 170 Flagship 3D + 201 Scientific Vaults)**:
     - Always run `openppt catalog --topic "..." --mode flagship_3d|scientific --top-k 8` first (`<0.3s`) to browse stratified, recency-cooled candidates across all 9+6 color families. Never default blindly to the same blue template!
     - Keep `--style auto` on `openppt assemble` so native designer colors and multi-master backgrounds stay 100% intact.
   - **Mode C (User Provides Their Own `.pptx` Template)**:
     - **NEVER modify the user's original `.pptx` file!**
     - First deconstruct & render previews of the user's template:
       `openppt inspect-template "<user.pptx>" -o <workdir>/tpl_profile --render`
     - Read `<workdir>/tpl_profile/intro.md` and inspect `<workdir>/tpl_profile/renders/overview_grid.png` (vendor promo / Docer copyright / icon-dump pages are automatically marked `跳过`).
     - Assemble non-destructively by explicit slide numbers (repeating a favorite layout slide like `4,4` is supported!) or by scenes:
       `openppt assemble --template "<user.pptx>" --topic "..." --slides 1,2,4,7,11 -o <workdir>/assembled.pptx --contract <workdir>/contract.json --spec-template <workdir>/spec_template.json`

3. **Respect Semantic Slot Roles & Automatic Split-Character Title Merging (`杜绝“空空空空”与封底大字爆版`)**:
   - Every slot in `spec_template.json` carries an explicit semantic role and font-size budget, such as:
     - `"[封面主标题-自动合并4字框 | 1行<=10字] 智星鸿运"`
     - `"[封底致谢主标语 52pt-勿填长正文 | 1行<=8字] 感谢您的观看"`
     - `"[页眉主标题 24pt | 1行<=16字] ..."` / `"[模块小标题 16pt | 1行<=10字] ..."` / `"[正文内容 12pt | 3行<=42字] ..."`
   - **Auto-Merged Split-Char Titles**: When a template splits its calligraphy cover/closing title into 3-6 single-char boxes, `spec_template.json` automatically collapses them into **ONE merged lead slot**. Write your full natural title (e.g. 4 chars `"智航低空"` OR 8-10 chars `"低空物流智能调度"`) directly into that single lead slot — the engine distributes `K` chars 1-per-box OR merges & expands the union bounding box automatically! **NEVER fill repeated single characters (`"空"`, `"空"`, `"空"`, `"空"`).**
   - **Pre-Filled Fixed TOC & Numbering Tokens**: Literal values without `[...]` brackets in `spec_template.json` (such as `"目"`, `"录"`, `"CONTENTS"`, `"01"`, `"02"`) are fixed navigation tokens — **leave them as-is** so `"目录"` never turns into `"空空"`.
   - **Display vs Body Separation**: Never stuff long body sentences into `>=28pt` display or `封底致谢主标语` slots; strip the `[...]` prefix when writing your final copy.

4. **Zero Middle Dots**:
   - NEVER output middle-dot characters (U+00B7 or U+30FB) anywhere in `rewrite_spec.json`. Use `" | "` or `" / "` instead.

5. **Visual Sourcing (`required_visuals`) & Expressive 3D/2.5D Charts**:
   - Fill every `"required_visuals"` entry with real topic visuals:
     - `"layer_role": "paper_figure"` -> extracted `paper_figs/fig_*.png` (`"fit": "contain"`).
     - `"layer_role": "floating_cutout"` -> centered 3D product/subject on a clean uniform solid studio backdrop (`#1E293B` or `#E2E8F0`, **never pitch-black smoke**); `u2net` neural cutout automatically isolates the subject onto the 3D stage.
     - `"layer_role": "framed_card"` -> luminous AI illustration or `openppt fetch-images --query "..." --dark-stage -o <workdir>/assets`.
   - Match `"chart_type"` and `"overlay_style"` to data semantics (`cylinder_3d` + `"cagr_bridge"`, `cylinder_target_3d`, `butterfly_25d`, `funnel_25d`, `waterfall_2d`, `gauge_half_25d`, `combo_column_line`, `radar_2d`, `doughnut_kpi`) and **never duplicate identical chart series data across two charts**.

6. **Mandatory Final Visual Acceptance & 1-Command Single-Slide Hot-Swap (`最后一道视觉验收 — 必看渲染图、炸页必换`)**:
   - **`"hard_issues": 0` alone is NOT final acceptance!** Always pass `--render-dir <workdir>/renders` to `openppt rewrite` (run PowerPoint COM serially on Windows, never concurrent).
   - **Visually inspect `<workdir>/renders/overview_grid.png`** (plus any `slide_00X.png` listed in `rendered_visual_qa.flagged_slides` or `audit.layout_warnings`) with your file-reading/vision tool!
   - Check every slide for:
     1. **Wrong slide structure** (e.g., a cover/divider/table-less page pulled for a comparison or data page);
     2. **Blank half-slide or hollow voids**;
     3. **Text crowding, clipping, or low contrast**;
     4. **Leftover donor imagery or redundant charts**.
   - **Hot-Swap Any Flawed Slide in 1 Second (`openppt swap-slide`)**:
     If Slide `K` has a bad layout, blank void, or crowding, do NOT rebuild the whole deck — swap ONLY Slide `K`:
     ```bash
     openppt swap-slide <workdir>/assembled.pptx \
       --contract <workdir>/contract.json \
       --slide K \
       --scene <target_scene> \
       --spec-template <workdir>/spec_template.json
     ```
     Update Slide `K` in `rewrite_spec.json` from the returned `new_slide_spec_template`, re-run `openppt rewrite ... --render-dir <workdir>/renders`, and re-check `overview_grid.png` before delivering!

---

## Standard Closed-Loop Workflow

```bash
# 0. (Academic only) Ask user school/emblem preference; fetch emblem & paper figures if needed
openppt fetch-emblem "清华大学" -o work/emblem.png
openppt paper-figs 2501.12948 -o work/paper_figs

# 1A. Browse diverse cloud templates (OR 1B: openppt inspect-template user.pptx -o work/tpl --render)
openppt catalog --topic "低空物流智能调度系统" --mode flagship_3d --top-k 8

# 2. Assemble chosen template (auto-verifies OOXML scene structures & emits role-annotated spec_template.json)
openppt assemble \
  --topic "低空物流智能调度系统" \
  --mode flagship_3d \
  --style auto \
  --anchor-query "<chosen_deck_from_catalog>" \
  --scenes cover,toc,pain_points,tech_architecture,market_charts,comparison_table,closing \
  -o work/assembled.pptx \
  --contract work/contract.json \
  --spec-template work/spec_template.json
# (For user custom template: openppt assemble --template user.pptx --topic "..." --slides 1,2,4,7,11 -o work/assembled.pptx --contract work/contract.json --spec-template work/spec_template.json)

# 3. Fill spec_template.json -> rewrite_spec.json, rewrite in place, and render 1080p visual QA grid
openppt rewrite work/assembled.pptx \
  --spec work/rewrite_spec.json \
  --contract work/contract.json \
  --render-dir work/renders \
  -o work/final.pptx
# (Add --emblem work/emblem.png when user requested a university/institute emblem)

# 4. MANDATORY: View work/renders/overview_grid.png! If Slide K is sparse/crowded/mismatched, hot-swap Slide K:
openppt swap-slide work/assembled.pptx --contract work/contract.json --slide K --scene comparison_table --spec-template work/spec_template.json
# Update Slide K in rewrite_spec.json and re-run Step 3 to confirm 100% visual perfection!
```

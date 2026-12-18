---
name: openppt
description: One-pass high-fidelity 3D flagship, real-paper academic, or custom-user-template .pptx generation with anti-homogenization catalog browsing, automatic split-char title merging, semantic slot roles, school emblem auto-fetching, custom PPTX deconstruction, single-slide hot-swap, and mandatory rendered visual acceptance.
---

# PDDPPT (OpenPPT Engine) High-Fidelity Execution Guide

> **使用范围说明**：本工具关联的公开云端母版与展示字体仅限个人学习与非营利学术科研使用，请勿用于商业用途（详见 [`LICENSE`](./LICENSE)）。

NEVER compute raw XML coordinates or draw flat synthetic boxes from scratch when real designer templates or a user's `.pptx` template are available. Follow this closed-loop workflow to preserve 100% of native designer colors, 3D lighting, calligraphy, and editable OOXML objects with **complete layout integrity, zero blank voids, and mandatory final visual verification**.

## Core Iron Rules

1. **Page-Count Inquiry & Slide-by-Slide Outline Planning First (`先确认页数并规划逐页大纲，避免一律压缩成 7-8 页`)**:
   - **Why**: Real presentations rarely fit in 7-8 crammed slides; stuffing an entire paper or roadshow into 7 slides causes overcrowded cards and skipped sections. `openppt assemble` natively supports **10, 15, 20, 25+ non-repeating slides** (repeating scene tags like `tech_architecture,process_workflow,tech_architecture` automatically selects distinct slides, and `section_divider` cleanly separates chapters).
   - **When the user has NOT specified a slide count in interactive chat**:
     - **Ask in ONE concise pre-assembly message** (if `--mode scientific`, combine the university/school-emblem question into this same message so you only ask once!):
       1. Offer clear page-scale tiers matched to their material:
          - **精简快报（6-8 页）**：3-5 分钟概念速览
          - **标准路演 / 组会精读（12-16 页，推荐）**：10-15 分钟正式汇报，每页聚焦一个论点或实验模块
          - **完整国赛 / 基金申请 / 学位答辩（18-25 页）**：按 4-5 大章节穿插 `section_divider` 分章过渡页，完整展开背景、架构、多组实验/消融、对比矩阵、商业/经费与路线图
       2. Present a draft **Slide-by-Slide Outline (`P01..PNN`：页码 | 页面核心主题 | 拟用 `--scenes` 场景或用户模板页号)** for confirmation or adjustment before running `openppt assemble`.
   - **When the user says "直接生成 / 全自动 / 不用问我" (or in non-interactive batch runs) without a slide count**:
     - **Scale slide count dynamically by content richness (NEVER default blindly to 7-8 slides!)**:
       - Concise pitch / single concept -> **10-12 slides**;
       - Full research paper (`arXiv` / local PDF) or multi-module project doc -> **14-20 slides** (split motivation, overall framework, core sub-modules, main benchmark table, ablation charts, qualitative cases, and roadmap onto dedicated slides, inserting `section_divider` slides between chapters when `>= 14` slides).

2. **Academic Presentations (`--mode scientific`) — Ask Affiliation & School Emblem Together with Outline**:
   - When the user asks for an academic/scientific presentation (组会文献汇报、论文精读、开题/中期/毕业答辩、国自然/基金申报) in interactive chat and **has not specified** their university/institute or whether they want a school emblem:
     - **Combine with Rule #1's outline confirmation**: *"另外请问本次汇报所属的高校/科研机构是哪里？是否需要在封面/页角放置校徽？（需要的话我会自动检索高清透明校徽；不需要则生成无校徽纯净版）"*
     - **If they want a school emblem**: Run `openppt fetch-emblem "<学校或机构名>" -o <workdir>/emblem.png` and pass `--emblem <workdir>/emblem.png` to `openppt rewrite`.
     - **If they prefer no emblem (or in non-interactive automated runs)**: Omit `--emblem` for a clean emblem-free layout.
   - For published papers, ALWAYS run `openppt paper-figs <arxiv_id_or_pdf> -o <workdir>/paper_figs` first to extract real 300-DPI paper figures (`fig_01.png..`), captions, and benchmark metrics (`paper_digest.json`).

3. **Three Template Modes, Default Single-Master Lock (`--max-donors 0`), & Optional Eva Brand Color Tuner**:
   - **Mode A & B (Built-in 170 Flagship 3D + 201 Scientific Vaults)**:
     - Always run `openppt catalog --topic "..." --mode flagship_3d|scientific --top-k 8` first (`<0.3s`). Pick an Anchor master with rich page coverage (`18-26` slides) so the whole presentation stays in **ONE unified designer visual language**.
     - `openppt assemble` defaults to **`--max-donors 0`** (100% pure single-master cohesion: if the chosen Anchor master natively has chapter dividers, requesting 2-3 `section_divider` slides clones that native divider cleanly with sequential `01 -> 02 -> 03` numbering; if the Anchor master was designed **without** transition pages—such as top-navbar or `一、/二、/三、` banner templates—`openppt assemble` automatically omits `section_divider` rather than fabricating synthetic boxes!). Pass `--max-donors 1` ONLY when you intentionally want to borrow 1 same-color-family, same-polarity real designer transition/chart/table slide not present in the Anchor master.
     - **Aesthetic & Color Restraint (`选版与配色克制铁律：拒绝高饱和杂色母版与彩虹图表`)**:
       - When choosing an Anchor master from `catalog` / rendered thumbnails, prefer **low-clutter, single-hue-temperature, low-to-medium saturation masters** with clean negative space; avoid gaudy templates that mix 3+ clashing bright hues (e.g., bright orange + pink-purple + neon blue on busy sci-fi wallpaper, or glaring full-bleed `#0070C0` blocks).
       - **Eva-for-PPTX Color Harmony (`colors.eva.design` 100..900 OKLCH Tuner)**: Keep `--style auto` by default (preserves native designer artwork untouched). When the user requests a specific brand hex (e.g. `#1E3A5F`), run `openppt palette --brand "#1E3A5F" --mode flagship_3d|scientific` or set `"style": "eva:#1E3A5F"` in `rewrite_spec.json`.
   - **Mode C (User Provides Their Own `.pptx` Template)**:
     - **NEVER modify the user's original `.pptx` file!**
     - First deconstruct & render previews of the user's template:
       `openppt inspect-template "<user.pptx>" -o <workdir>/tpl_profile --render`
     - Read `<workdir>/tpl_profile/intro.md` and inspect `<workdir>/tpl_profile/renders/overview_grid.png` (appendix / copyright / icon-library pages are automatically marked `跳过`).
     - Assemble non-destructively by explicit slide numbers (repeating a favorite layout slide like `4,4` is supported!) or by scenes:
       `openppt assemble --template "<user.pptx>" --topic "..." --slides 1,2,4,7,11 -o <workdir>/assembled.pptx --contract <workdir>/contract.json --spec-template <workdir>/spec_template.json`
   - **MANDATORY Post-Assemble Pre-Flight Check (`选版组装后必做一次合适度与风格统一初检`)**:
     - Right after `openppt assemble` (BEFORE spending time writing `rewrite_spec.json`), inspect the returned `scaffold_review` (`donor_slides` + `per_slide_structure`) and run `openppt render <workdir>/assembled.pptx -o <workdir>/scaffold_renders` to view `<workdir>/scaffold_renders/overview_grid.png`:
       1. **Style Unity (`整套风格是否统一`)**: Does every slide share a consistent background brightness, header chrome, and color mood? If any borrowed `donor` slide feels visually jarring or out-of-place, immediately replace it with an unused slide from the Anchor master (`openppt swap-slide ... --donor-query "<anchor_deck_name>"`) or re-assemble with `--max-donors 0`!
       2. **Structure-to-Content Fit (`槽位结构是否装得下你的内容`)**: Does a 4-step workflow slide actually have 4 node groups (not 3)? Does a data/comparison slide actually carry the chart/table you planned? Does a slide demand 4 photos when you have none? Swap any ill-fitting slide via `openppt swap-slide` right now BEFORE authoring `rewrite_spec.json`!

4. **Respect Semantic Slot Roles & Automatic Split-Character Title Merging (`杜绝“空空空空”与封底大字爆版`)**:
   - Every slot in `spec_template.json` carries an explicit semantic role and font-size budget, such as:
     - `"[封面主标题-自动合并4字框 | 1行<=10字] 智星鸿运"`
     - `"[封底致谢主标语 52pt-勿填长正文 | 1行<=8字] 感谢您的观看"`
     - `"[页眉主标题 24pt | 1行<=16字] ..."` / `"[模块小标题 16pt | 1行<=10字] ..."` / `"[正文内容 12pt | 3行<=42字] ..."`
   - **Auto-Merged Split-Char Titles**: When a template splits its calligraphy cover/closing title into 3-6 single-char boxes, `spec_template.json` automatically collapses them into **ONE merged lead slot**. Write your full natural title (e.g. 4 chars `"智航低空"` OR 8-10 chars `"低空物流智能调度"`) directly into that single lead slot — the engine distributes `K` chars 1-per-box OR merges & expands the union bounding box automatically! **NEVER fill repeated single characters (`"空"`, `"空"`, `"空"`, `"空"`).**
   - **Pre-Filled Fixed TOC & Numbering Tokens**: Literal values without `[...]` brackets in `spec_template.json` (such as `"目"`, `"录"`, `"CONTENTS"`, `"01"`, `"02"`, `"一"`, `"二"`) are fixed navigation tokens — **leave them as-is** so `"目录"` never turns into `"空空"`.
   - **Chapter-Divider & Narrative Logic 1:1 Alignment (`严禁目录与过渡页脱节、跳号或顺序颠倒`)**:
     - **Canonical Slide Sequence**: Structure `--scenes` as `cover` (第1页) -> `toc` (第2页) -> [若母版自带过渡页或开启 `--max-donors 1` 借用：每章开头放 `section_divider`] -> 各章内容页... -> `closing` (末页). If the chosen template uses a persistent chapter navbar or inline `一、/二、/三、` section banners instead of standalone transition slides, do NOT force-insert `section_divider` slides (and `openppt assemble --max-donors 0` automatically drops unsupported `section_divider` tags to keep 100% native designer aesthetics). Never put `toc` after content slides, never place two `section_divider` slides back-to-back without content slides between them, and never place an empty `section_divider` right before `closing`.
     - **Edit `spec_template.json` In-Place & Preserve Pre-Trimmed `hide_slots` / `hide_pics`**: Always copy and fill `spec_template.json` directly into `rewrite_spec.json` rather than inventing new JSON field names. Keep the pre-populated `hide_slots` and `hide_pics` arrays intact (the engine automatically hides excess TOC rows beyond your `K` `section_divider` chapters and shields redundant closing cards), and fill chapter titles in strict `1..K` order following `[第k章目录项-对应第S页过渡页]` and `[第k章过渡页主标题-须与目录第k项一致]`.
     - **Coherent Narrative Order**: Follow a natural logical progression — either `痛点与市场背景 -> 技术架构与流程 -> 实验验证与竞品对比 -> 商业落地与规划` OR `行业痛点 -> 技术架构与流程 -> 实验验证与竞品对比 -> 市场空间与商业模式`. **NEVER** sandwich a `market_charts` / `business_model` slide in the middle between `process_workflow` (technical method) and `experimental_results` (validation)!
   - **Full-Contrast `toc` vs Chapter `section_divider` & Monotonic Numbering**: Never use a partial-highlight transition slide (where only `01` is bright and `02..05` are faint washed-out gray) as a standalone `toc` slide — swap it to a full-contrast `toc` or omit `toc`. Keep chapter/section numbers (`01 -> 02 -> 03` or `1.1 -> 2.1 -> 3.1`) strictly monotonic across slides, with every `toc` chapter title matching its corresponding `section_divider` title 1-to-1.
   - **Display vs Body Separation & Natural 4-Char Headings (`严禁生硬截断三字残词`)**: Never stuff long body sentences into `>=28pt` display or `封底致谢主标语` slots; for `3-4字` heading slots, write natural complete 4-character phrases (`"硬核对标"`, `"核心壁垒"`, `"全域部署"`), **never** chop words into awkward 3-char fragments like `"硬核比"`; strip the `[...]` prefix when writing your final copy.

5. **Zero Middle Dots**:
   - NEVER output middle-dot characters (U+00B7 or U+30FB) anywhere in `rewrite_spec.json`. Use `" | "` or `" / "` instead.

6. **Visual Sourcing (`required_visuals`) & Expressive 3D/2.5D Charts**:
   - Fill every `"required_visuals"` entry with real topic visuals:
     - `"layer_role": "paper_figure"` -> extracted `paper_figs/fig_*.png` (`"fit": "contain"`).
     - `"layer_role": "floating_cutout"` -> centered 3D product/subject on a clean uniform solid studio backdrop (`#1E293B` or `#E2E8F0`, **never pitch-black smoke**); `u2net` neural cutout automatically isolates the subject onto the 3D stage. **Keep `"blend": "cutout"` and `"fit": "contain"` whenever pre-filled in `spec_template.json` — never change a cutout slot to `"fit": "cover"`** (which would paste a rectangular box over 3D pedestals or cards).
     - `"layer_role": "framed_card"` -> luminous AI illustration or `openppt fetch-images --query "..." --dark-stage -o <workdir>/assets`. **Lock image background color to the slide**: on white academic slides, prompt `pure solid #FFFFFF white background, zero gray card border`; on dark 3D slides, match the exact slide navy/slate hex (or use `floating_cutout` transparent isolation) so images never look like mismatched dark-green or gray patches.
   - **Sibling Card Groups & Partner Badges**: When a slide has aligned sibling image slots (`sibling_group_id`), replace or hide ALL siblings consistently (never replace only the middle card and leave unreplaced placeholder images on the sides). For placeholder logo badges (`brand_or_badge`), add them to `hide_pics` unless replacing with real user partner logos.
   - **Z-Order Over-Text Warning**: If a picture carries a `z_order_note` warning that it originally sat above text slots, either hide it (`hide_pics`), supply a clean cutout, or verify after rewrite that the engine's auto-demotion kept foreground text 100% legible.
   - **Chart Color & Style Restraint**: When a template slide already contains a clean native tonal chart, update its `categories` and `series` data in place without forcing unnecessary 3D pedestals (`"show_pedestal": false`) or rainbow multi-color series; keep multi-series charts in a unified tonal/analogous family with at most 1 focal highlight series, and **never duplicate identical chart series data across two charts**.

7. **Mandatory Final Visual Acceptance, 10.0-Point Quality Gate (`>= 8.0`) & Single-Slide Hot-Swap (`低于 8.0 分严禁交付，必须按扣分项返修`)**:
   - **`"hard_issues": 0` alone is NOT final acceptance!** Always pass `--render-dir <workdir>/renders` to `openppt rewrite` (run PowerPoint COM serially on Windows, never concurrent) and check BOTH `delivery_status.state` and **`quality_score`** (`10.0` 分制五维评分器 + 三条一票封顶红线):
     - **五大扣分维度（基准 10.0 分）**：
       1. **内容替换完整度（上限 `-3.5`）**：默认占位文本未替换 `-1.5/处`；非用户指定的跨页徽标未处理 `-1.5`；必填配图/尾页标题未替换 `-1.0/页`。
       2. **极性与对比度（上限 `-2.0`）**：暗场混入纯白底页面（或亮场混入黑底）`-1.5/页`；局部背景低对比不可读 `-0.4/页`。
       3. **排版与防撞（上限 `-2.0`）**：图片遮挡正文/图表轴重叠 `-0.5/处`；对比表高亮产品列被清空 `-1.5`；艺术字合字乱序 `-0.5/处`；孤字换行/溢出 `-0.2/处`。
       4. **场景与结构匹配（上限 `-1.5`）**：场景错位（对比表缺表格、尾页误用数据表、流程页节点数不匹配）`-0.6/页`；删图后遗留空白底框或大面积留白 `-0.4/页`；页眉不一致/章节跳号 `-0.3/处`。
       5. **视觉与数据质感（上限 `-1.0`）**：配图变形/低清/重复复用 `-0.3/处`；图表系列重复或未更新 `-0.5/处`；非高精图集单文件体积 `>30 MB` `-0.2`。
     - **三条封顶红线**：
       - **封顶 `6.5` 分**：整块默认占位图文未替换、暗场纯白底突兀页、对比表核心列空白、图片遮挡正文或遗留大片高饱和空白色块；
       - **封顶 `7.5` 分**：存在非用户指定的跨页旧徽标；
       - **封顶 `8.5` 分**：`hard_issues > 0`。
     - **强制交付门禁（`score >= 8.0` 才允许交付）**：
       - **`9.0-10.0`（直出级）** / **`8.0-8.9`（准交付级）**：视觉复核确认无误后可交付；
       - **`< 8.0`（`7.0-7.9` 需返工级 / `< 7.0` 不及格）**：**严禁直接交付给用户！** 必须逐条执行 `quality_score.repair_actions`（用 `swap-slide` 换掉问题页、补入 `hide_pics` 或修正槽位），重跑 `openppt rewrite ... --render-dir` 直至 `quality_score.score >= 8.0`！
   - **Visually inspect `<workdir>/renders/overview_grid.png`** (plus every `slide_00X.png` listed in `delivery_status.flagged_slides`, `rendered_visual_qa.flagged_slides`, or `audit.layout_warnings`) with your file-reading/vision tool!
   - Check every slide for:
     1. **Wrong slide structure** (e.g., a cover/divider/table-less page pulled for a comparison or data page);
     2. **Blank half-slide voids, left/right column vertical asymmetry, or off-center banner headlines**;
     3. **Text crowding, clipping, low contrast, or unnatural chopped headings**;
     4. **Unreplaced placeholder imagery or redundant charts**.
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

## Multi-Scale `--scenes` Planning Blueprints

Choose and tailor `--scenes` to match the user's confirmed page count and narrative chapters (repeating a content scene tag automatically pulls distinct non-repeating slides):

- **标准路演 14 页范式（`flagship_3d`，3 大章节配齐 3 张 `section_divider`）**:
  `cover,toc,section_divider,market_overview,pain_points,section_divider,tech_architecture,process_workflow,core_advantages,section_divider,experimental_results,comparison_table,business_model,closing`
- **完整国赛路演 20 页范式（`flagship_3d`）**:
  `cover,toc,section_divider,market_overview,pain_points,market_charts,section_divider,tech_architecture,process_workflow,core_advantages,experimental_results,comparison_table,section_divider,case_impact,business_model,finance_equity,section_divider,patents_awards,team_org,closing`
- **学术论文精读 / 基金答辩 15 页范式（`scientific`）**:
  `cover,toc,section_divider,pain_points,paper_overview,section_divider,method_pipeline,tech_architecture,core_advantages,section_divider,experiment_validation,ablation_study,comparison_table,timeline_roadmap,closing`

## Standard Closed-Loop Workflow

```bash
# 00. Mandatory CLI Version Self-Check: ensure installed openppt Python package >= 0.6.1 (100% native designer TOC/closing + auto-omit/borrow unsupported section_divider without synthetic dark boxes + full-range WCAG heal + 36 elite palettes + 2-way calibrated scorer)!
# (Updating SKILL.md alone does NOT update Python site-packages; if openppt < 0.6.1, upgrade the package first:)
python -c "import openppt; v=tuple(int(x) for x in openppt.__version__.split('.')[:3]); assert v>=(0,6,1)" >/dev/null 2>&1 || pip install -U --force-reinstall "openppt[vault,render] @ git+https://github.com/luohui1/PDDPPT.git"

# 0. Confirm target page count & slide-by-slide outline with user (+ school/emblem if academic); extract paper figs if needed
openppt fetch-emblem "清华大学" -o work/emblem.png
openppt paper-figs 2501.12948 -o work/paper_figs
# (Optional) Preview or apply an Eva Design 100..900 perceptual PPTX palette from a brand hex or existing deck:
# openppt palette --brand "#3366FF" --mode flagship_3d

# 1A. Browse diverse cloud templates (OR 1B: openppt inspect-template user.pptx -o work/tpl --render)
openppt catalog --topic "低空物流智能调度系统" --mode flagship_3d --top-k 8

# 2. Assemble chosen template (--max-donors 0 is the default for 100% pure single-template visual unity!)
openppt assemble \
  --topic "低空物流智能调度系统" \
  --mode flagship_3d \
  --style auto \
  --anchor-query "<chosen_deck_from_catalog>" \
  --scenes cover,toc,section_divider,market_overview,pain_points,section_divider,tech_architecture,process_workflow,core_advantages,section_divider,experimental_results,comparison_table,business_model,closing \
  -o work/assembled.pptx \
  --contract work/contract.json \
  --spec-template work/spec_template.json
# (For user custom template: openppt assemble --template user.pptx --topic "..." --slides 1,2,3,4,4,6,7,9,11,12,14,16 -o work/assembled.pptx --contract work/contract.json --spec-template work/spec_template.json)

# 2.5 Pre-Flight Scaffold Check: Inspect scaffold_review + render assembled.pptx overview BEFORE writing copy!
openppt render work/assembled.pptx -o work/scaffold_renders
# View work/scaffold_renders/overview_grid.png: if any slide has jarring donor style or mismatched node count, swap it first:
# openppt swap-slide work/assembled.pptx --contract work/contract.json --slide K --donor-query "<chosen_deck_from_catalog>" --spec-template work/spec_template.json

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

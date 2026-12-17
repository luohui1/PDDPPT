---
name: pddpptx
description: One-pass high-fidelity 3D flagship or real-paper academic .pptx generation from real designer template vaults with automatic spec_template.json, real paper figure extraction, external image sourcing, and AI image generation guidance.
---

# PDDPPTX (OpenPPT Clean Branch) 1-Pass Agent Execution Guide

NEVER compute raw XML coordinates or slap synthetic boxes over real designer templates. Follow this **1-Pass (`一轮直出`) workflow** to preserve 100% of the template's native designer colors, 3D glass HUD, calligraphy, and visual richness with **ZERO large blank panels (`无大面积空白`)**.

## Core Iron Rules for 1-Pass High-Fidelity Output
1. **Preserve Native Template Colors (`--style auto`)**: Always prefer `--style auto` so `openppt assemble` picks a native designer template in its original color scheme without destructive recoloring.
2. **Zero Middle Dots**: NEVER output middle-dot characters (U+00B7 or U+30FB) anywhere. Use `" | "` or `" / "` instead.
3. **Fill `spec_template.json` Directly (Never Leave Large Blank Visual Panels!)**:
   - `openppt assemble` writes **`spec_template.json`** (~200 lines) pre-wired with `font_profile`, `contract`, `extra_forbidden`, `required_visuals`, `sync_groups`, all `slot_id`s in visual reading order, default `hide_slots` (off-canvas/table/chart-interior ghost boxes), and default `hide_pics` (ONLY small donor stickers, competition watermarks, and donor school crests).
   - Replace every `"[N行<=M字] ..."` text stub (or multi-paragraph list `["[第1行<=M字] ...", "[第2行<=K字] ..."]`) strictly within its character cap and strip the `[...]` prefix! Fill symmetric sibling cards/pills evenly. For `[单字<=1字]`, write strictly 1 character (`"智"`, `"核"`, `"1"`).
4. **Mandatory Visual Sourcing for `"required_visuals"` (`pics`) — Zero Giant Blank Voids**:
   - Every entry in `spec_template.json["required_visuals"]` corresponds to a hero or card `"pics"` slot (`"<FILL_IMAGE_PATH_...>"`). **Fill these visual slots with real topic images instead of blindly hiding them!** Choose the matching source:
     - **A. Real Academic Papers (`--mode scientific`)**: ALWAYS report real published papers! Run `openppt paper-figs <arxiv_id_or_pdf> -o path/to/paper_figs` first to extract `paper_digest.json` + 300-DPI cropped figures (`fig_01.png`, `fig_02.png`, ...), and insert the paper's actual architecture diagram, method pipeline, and qualitative figures into `"pics"` with `"fit": "contain"` (never crop paper figures!).
     - **B. AI Image Generation (when `image-generator` / Nano Banana / DALL-E is available)**: Generate unique high-resolution visuals matching each `required_visuals` entry's `ai_image_prompt`, `aspect_ratio`, and dark/light stage polarity (for `flagship_3d`, always render on a deep dark navy/obsidian tech background `#071426`, never a white sticker border!).
     - **C. External Open-Access Photography (`openppt fetch-images`)**: Run `openppt fetch-images --query "<english keywords>" --limit 6 --dark-stage -o path/to/assets` to fetch real high-resolution open-access photography from Wikimedia Commons (pass `--dark-stage` for `flagship_3d`!).
     - **D. User Screenshots**: Pass `{"src": "path/to/screen.png", "kind": "ui_screenshot"}`.
     - *(Only if a single slide has more photo slots than distinct visuals available, e.g. 4 photo slots when 2 figures exist, may you move surplus `pic_idx`s to `"hide_pics"` — the engine will auto-reflow card text, and every submitted image must be distinct!)*
5. **Charts & Tables**:
   - Replace every chart stub with real verified `categories` and `series` (never leave donor numbers or invent fake numbers). Keep `"title": ""` whenever `spec_template.json` pre-set `"title": ""` (meaning a slide header slot above the chart already displays the title).
   - Replace every table stub's `"cells"` and keep `"trim_rows": true` (auto-trims both surplus donor rows AND surplus donor columns).

---

## Step 0 (Academic Papers Only): Extract Real Paper Figures, Captions & Tables

When presenting an academic paper (arXiv ID like `2305.18290`, PDF URL, or local `.pdf`), extract its real 300-DPI figures and digest first:

```bash
openppt paper-figs 2305.18290 -o path/to/paper_figs
```
Read `path/to/paper_figs/paper_digest.json` (and inspect extracted `fig_01.png`..`fig_NN.png`) so every slide's copy, benchmark tables, charts, and inserted figures come 100% faithfully from the real paper!

---

## Step 1: Assemble Native Template Scaffold & Auto-Generate `spec_template.json`

```bash
openppt assemble \
  --topic "Your presentation topic" \
  --mode flagship_3d \
  --style auto \
  --scenes cover,toc,pain_points,tech_architecture,process_workflow,market_charts,comparison_table,closing \
  --chapters "痛点洞察,核心架构,闭环流程,实测验证" \
  -o path/to/assembled.pptx \
  --contract path/to/contract.json \
  --spec-template path/to/spec_template.json
```

- **`--mode flagship_3d`** styles: `auto` (recommended), `neon_blue`, `emerald_cyber`, `cyan_biotech`, `violet_cyber`, `black_gold`, `crimson_red`, `cobalt_light`, `emerald_fresh`.
- **`--mode scientific`** styles: `auto` (auto-routes across disciplines: `nsfc_navy`, `teal_lab`, `academic_purple`, `crimson_award`, `warm_academic`, `slate_minimal`).

---

## Step 2: Source Visuals for `"required_visuals"`, Fill `spec_template.json` -> `rewrite_spec.json`, & Rewrite

1. Read `path/to/spec_template.json`.
2. Prepare distinct visuals for `"required_visuals"` (via `paper-figs` figures from Step 0, parallel `image-generator` calls using `ai_image_prompt`, or `openppt fetch-images --query "<english topic keywords>" --dark-stage -o path/to/assets`).
3. Replace all `sync_groups`, `slots`, `charts`, `tables`, and `pics` paths in **one single pass**, save `path/to/rewrite_spec.json`, and run:

```bash
openppt rewrite path/to/assembled.pptx --spec path/to/rewrite_spec.json --contract path/to/contract.json -o path/to/final.pptx
```
Confirm `"hard_issues": 0` in the output JSON.

---

## Step 3: Render `overview_grid.png` & Verify Delivery

```bash
openppt render path/to/final.pptx -o path/to/renders
```
Open `path/to/renders/overview_grid.png` (serially on Windows, never concurrent) to confirm native colors, filled visual panels, crisp paper figures/charts/tables, and zero overlaps.

---

## 22 Native Editable 3D / 2.5D Charts & 5 Non-Occluding Sky Overlays
- **11 Volumetric 3D Charts**: `cylinder_3d`, `cylinder_target_3d` (`target_value`), `column_3d`, `bar_3d`, `matrix_3d`, `stacked_column_3d`, `percent_stacked_column_3d`, `cone_3d`, `pyramid_3d`, `pie_3d`, `area_3d`.
- **11 Volumetric 2.5D & Ring/Capsule Charts**: `gauge_half_25d` (`center_kpi`), `butterfly_25d`, `funnel_25d`, `glow_area_2d` (`reference_line`), `combo_column_line`, `waterfall_2d`, `bubble_2d`, `radar_2d`, `doughnut_kpi`, `progress_bar_2d`, `doughnut_2d`.
- **Companion Overlays (`overlay_style`)**: `"ribbon_3d"`, `"cagr_bridge"`, `"peak_crown"`, `"ranking_rail"`, `"funnel_steps"`, or `"none"`.

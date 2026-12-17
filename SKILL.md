---
name: pddpptx
description: One-pass high-fidelity 3D flagship or academic scientific .pptx generation from real designer template vaults via pre-wired spec_template.json and lossless in-place OOXML rewriting.
---

# PDDPPTX (OpenPPT Clean Branch) 1-Pass Agent Execution Guide

NEVER compute raw XML coordinates or slap synthetic boxes over real designer templates. Follow this **3-step 1-Pass (`一轮直出`) workflow** (`openppt assemble` -> fill `spec_template.json` & `openppt rewrite` -> `openppt render` visual check) to preserve 100% of the template's native designer colors, 3D glass HUD, calligraphy, and layout balance on the very first pass.

## Core Iron Rules for 1-Pass High-Fidelity Output
1. **Preserve Native Template Colors (`--style auto`)**: Always prefer `--style auto` so `openppt assemble` picks a native designer template in its original color scheme without destructive recoloring.
2. **Zero Middle Dots**: NEVER output middle-dot characters (U+00B7 or U+30FB) anywhere. Use `" | "` or `" / "` instead.
3. **Fill `spec_template.json` Directly (Do NOT Parse 5,000-Line `contract.json` From Scratch)**:
   - `openppt assemble` automatically writes **`spec_template.json`** (~180 lines) pre-wired with `font_profile`, `contract`, `extra_forbidden`, `sync_groups`, all `slot_id`s in top-to-bottom / left-to-right visual reading order, default `hide_slots` (off-canvas/table-interior ghost cells), default `hide_pics` (all donor `content_photo` & cutout stickers), and chart/table stubs!
   - Read `spec_template.json`, **replace every `"[N行<=M字] 原模板文案"` value with concise, real topic copy strictly within `<=M字`** (strip the `[...]` prefix!), and save as `rewrite_spec.json`.
   - Fill symmetric sibling cards/pills/steps evenly (never fill 1 card pill and hide the other 2!). If a slide has more list items than your content (e.g. 8 TOC slots for 6 chapters), move the surplus `slot_id`s into that slide's `"hide_slots"` (the engine automatically removes orphan empty capsules and bullet icons).
   - For `[单字<=1字]` badges, write strictly 1 character (`"智"`, `"核"`, `"1"`). Split number+unit KPI boxes (`32pt` number + `14pt` `%`) automatically keep their dual font-size ratio.
4. **Zero Donor Photo Leaks (Pre-Wired `hide_pics`)**:
   - `spec_template.json` pre-places all donor `content_photo` / cutout sticker / crest `pic_idx`s into `"hide_pics"` by default (when interior card photos are hidden without replacement, the engine automatically reflows and vertically centers card text so cards never sit blank).
   - ONLY if the user provided real screenshots/photos (or you generated high-resolution topic visuals), move those specific `pic_idx`s from `"hide_pics"` into `"pics": {"<pic_idx>": "path/to/img.png"}` (or `{"src": "...", "kind": "ui_screenshot"}`). NEVER hide `"lighting_overlay"`, `"decor_or_icon"`, or `"backdrop_photo"`.
5. **Charts & Tables**:
   - Replace every chart stub in `spec_template.json` with real topic-coherent `categories` and `series` (never leave donor numbers or fabricate fake data). Keep `"title": ""` whenever `spec_template.json` pre-set `"title": ""` (meaning a slide text slot above the chart already serves as the header).
   - Replace every table stub's `"cells"` with your clean 2D matrix and keep `"trim_rows": true` (automatically trims both surplus donor rows AND surplus donor columns while rescaling widths).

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

- **`--mode flagship_3d`** styles: `auto` (recommended, preserves native designer palette), `neon_blue`, `emerald_cyber`, `cyan_biotech`, `violet_cyber`, `black_gold`, `crimson_red`, `cobalt_light`, `emerald_fresh`.
- **`--mode scientific`** styles: `auto` (auto-routes across disciplines: `nsfc_navy`, `teal_lab`, `academic_purple`, `crimson_award`, `warm_academic`, `slate_minimal`).
- **Scenes (`--scenes`)**: `cover`, `toc`, `pain_points`, `market_charts`, `tech_architecture`, `process_workflow`, `experimental_results`, `core_advantages`, `comparison_table`, `timeline_roadmap`, `patents_awards`, `financial_plan`, `map_deployment`, `closing`.

---

## Step 2: Fill `spec_template.json` -> `rewrite_spec.json` & Run `openppt rewrite`

Read `path/to/spec_template.json`, replace every `sync_groups` value, every slide's `slots` text (respecting `[1行<=M字]` / `[N行<=M字]`), `charts`, and `tables` in **one single pass**, write `path/to/rewrite_spec.json`, and run:

```bash
openppt rewrite path/to/assembled.pptx --spec path/to/rewrite_spec.json --contract path/to/contract.json -o path/to/final.pptx
```
Confirm `"hard_issues": 0` in the JSON output (automatically slims 60MB+ unused donor embedded fonts down to ~8-14MB while preserving active brush calligraphy fonts, and verifies zero leaks, zero middle dots, and 100% `content_photo` accounting).

---

## Step 3: Render `overview_grid.png` & Confirm 1-Pass Delivery

```bash
openppt render path/to/final.pptx -o path/to/renders
```
Open `path/to/renders/overview_grid.png` (serially on Windows, never run two `openppt render` commands concurrently) to visually confirm crisp contrast, native colors, and zero overlaps before delivering `final.pptx`.

---

## 22 Native Editable 3D / 2.5D Charts & 5 Non-Occluding Sky Overlays

Any `"chart_type"` in `"charts"` compiles genuine OOXML `<c:chart>` + embedded `.xlsx` workbooks:
- **11 Volumetric 3D Charts**: `cylinder_3d`, `cylinder_target_3d` (`target_value`), `column_3d`, `bar_3d`, `matrix_3d`, `stacked_column_3d`, `percent_stacked_column_3d`, `cone_3d`, `pyramid_3d`, `pie_3d`, `area_3d`.
- **11 Volumetric 2.5D & Ring/Capsule Charts**: `gauge_half_25d` (`center_kpi`), `butterfly_25d`, `funnel_25d`, `glow_area_2d` (`reference_line`), `combo_column_line`, `waterfall_2d`, `bubble_2d`, `radar_2d`, `doughnut_kpi`, `progress_bar_2d`, `doughnut_2d`.
- **Companion Overlays (`overlay_style`)**: `"ribbon_3d"`, `"cagr_bridge"`, `"peak_crown"`, `"ranking_rail"`, `"funnel_steps"`, or `"none"`.

## Offline Vector Fallback
```bash
openppt build brief.json -o final.pptx --no-templates
```

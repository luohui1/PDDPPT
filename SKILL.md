---
name: openppt
description: One-pass high-fidelity 3D flagship or real-paper academic .pptx generation from 170+ flagship and 201+ scientific designer templates with anti-homogenization catalog browsing, bespoke scene choreography, automatic spec_template.json, real paper figure extraction, and u2net neural subject cutout.
---

# PDDPPTX (OpenPPT Clean Branch) 1-Pass Creative Execution Guide

NEVER compute raw XML coordinates or slap synthetic boxes over real designer templates. Follow this **1-Pass (`一轮直出`) workflow** to unleash the full 170-flagship + 201-scientific template bank without homogenization, preserving 100% of each template's native designer colors, 3D glass HUD, calligraphy, and visual richness with **ZERO large blank panels (`无大面积空白`)**.

## Core Iron Rules for 1-Pass High-Fidelity & Diverse Output
1. **Eliminate Template Homogenization (`openppt catalog` + Full 170-Flagship & 201-Scientific Vault)**:
   - **NEVER blindly pick index 0 or reuse the same 3-4 blue templates across projects!** Always run `openppt catalog --topic "..." --mode ... --top-k 10` first (`<0.3s`) to inspect 10 stratified candidates spanning **6+ distinct color families and both dark 3D & crisp light 3D polarities**.
   - Actively exercise creative design judgment: choose the candidate `--anchor-query "<deck_name>"` whose aesthetic temperament (`emerald_cyber`, `neon_blue`, `cyan_biotech`, `black_gold`, `crimson_red`, `warm_heritage`, `cobalt_light`, `emerald_fresh`, or `nsfc_navy`, `academic_purple`, `teal_lab`, `crimson_award`, `warm_academic`, `slate_minimal`) and chart/table structure give your specific project a fresh, distinctive identity, and compose a **bespoke `--scenes` sequence** from the 18 scenes (`cover`, `toc`, `section_divider`, `pain_points`, `market_overview`, `market_charts`, `tech_architecture`, `process_workflow`, `experimental_results`, `comparison_table`, `china_or_world_map`, `business_model`, `finance_equity`, `timeline_roadmap`, `case_impact`, `patents_awards`, `team_org`, `closing`).
2. **Preserve Native Designer Colors (`--style auto`)**: Always keep `--style auto` so `openppt assemble` preserves the chosen template's native designer palette (`black_gold`, `cyan_biotech`, `emerald_cyber`, `violet_cyber`, `crimson_red`, `neon_blue`, `warm_heritage`, or `nsfc_navy`, `academic_purple`, `teal_lab`, `crimson_award`, `warm_academic`, `slate_minimal`) without destructive recoloring.
3. **Zero Middle Dots**: NEVER output middle-dot characters (U+00B7 or U+30FB) anywhere. Use `" | "` or `" / "` instead.
4. **Fill `spec_template.json` Directly (Never Leave Large Blank Visual Panels!)**:
   - `openppt assemble` writes **`spec_template.json`** pre-wired with `font_profile`, `contract`, `extra_forbidden`, `required_visuals`, `sync_groups`, all `slot_id`s in visual reading order, default `hide_slots`, and default `hide_pics` (ONLY small donor stickers, competition watermarks, and donor school crests).
   - Replace every `"[N行<=M字] ..."` text stub (or multi-paragraph list `["[第1行<=M字] ...", "[第2行<=K字] ..."]`) strictly within its character cap and strip the `[...]` prefix! Fill symmetric sibling cards/pills evenly. For `[单字<=1字]`, write strictly 1 character (`"智"`, `"核"`, `"1"`).
5. **Mandatory Visual Sourcing for `"required_visuals"` (`pics`) — Zero Giant Blank Voids**:
   - Fill every `"required_visuals"` slot with real topic visuals instead of blindly hiding them:
     - **A. Real Academic Papers (`--mode scientific`)**: ALWAYS report real published papers! Run `openppt paper-figs <arxiv_id_or_pdf> -o path/to/paper_figs` first to extract `paper_digest.json` + 300-DPI cropped figures (`fig_01.png`..`fig_NN.png`), and insert the paper's actual architecture, pipeline, and result figures into `"pics"` with `"fit": "contain"`.
     - **B. AI Image Generation (`image-generator` / Nano Banana / DALL-E) — Respect `"layer_role"` for True 3D Layer Impact!**:
       - When `"layer_role": "floating_cutout"` (cover/TOC/closing hero or 3D pedestal slots, pre-wired with `"blend": "cutout"` and `"fit": "contain"`): generate a **complete, centered, uncropped 3D hero object occupying ~80% of the frame on a clean uniform solid studio backdrop (`#1E293B` or `#E2E8F0`) — NEVER a pitch-black smoky void (`严禁黑黢黢死黑背景`)**! During `openppt rewrite`, the engine's `u2net` neural cutout automatically strips the background 100% and zooms the isolated 3D subject directly onto the template's glowing 3D pedestal/stage!
       - When `"layer_role": "framed_card"` (interior rectangular cards): use luminous volumetric lighting, crisp rim highlights, and rich color depth — never dead pitch-black boxes. Keep `"blend": "cutout"` whenever `spec_template.json` pre-set it!
     - **C. External Open-Access Photography (`openppt fetch-images`)**: Run `openppt fetch-images --query "<english keywords>" --limit 6 --dark-stage -o path/to/assets` (pass `--dark-stage` for `flagship_3d`).
     - **D. User Screenshots**: Pass `{"src": "path/to/screen.png", "kind": "ui_screenshot"}`.
     - *(Only if a single slide has more photo slots than distinct visuals available may you move surplus `pic_idx`s to `"hide_pics"` — every submitted image must be distinct!)*
6. **Expressive Charts & Clean Tables**:
   - Match `"chart_type"` and `"overlay_style"` to data semantics instead of defaulting every chart to basic bars: growth/CAGR -> `cylinder_3d` + `"cagr_bridge"`; benchmark target -> `cylinder_target_3d` (`target_value`); head-to-head metrics -> `butterfly_25d` or `radar_2d`; conversion stages -> `funnel_25d`; cost/margin decomposition -> `waterfall_2d`; KPI share -> `doughnut_kpi` or `gauge_half_25d` (`center_kpi`); multi-metric trend -> `combo_column_line` or `glow_area_2d`. Keep `"title": ""` whenever `spec_template.json` pre-set `"title": ""`.
   - Replace every table stub's `"cells"` with verified numbers and keep `"trim_rows": true`.

---

## Step 0: Browse Diverse Candidate Templates (`openppt catalog`) & Extract Paper Figures (Scientific)

1. **(Academic Papers Only)** Extract real 300-DPI figures, captions, and tables from arXiv ID, PDF URL, or local PDF:
```bash
openppt paper-figs 2305.18290 -o path/to/paper_figs
```
2. **(All Modes — Mandatory)** Inspect 8 diverse, recency-cooled candidate templates and all 18 scenes:
```bash
openppt catalog --topic "Your presentation topic" --mode flagship_3d --style auto --top-k 8
```
Pick the best-fitting fresh `anchor_query` from `candidates` and design a custom `--scenes` arc matching your narrative!

---

## Step 1: Assemble Chosen Template & Auto-Generate `spec_template.json`

```bash
openppt assemble \
  --topic "Your presentation topic" \
  --mode flagship_3d \
  --style auto \
  --anchor-query "<chosen_deck_name_from_catalog>" \
  --scenes "<your_bespoke_comma_separated_scenes>" \
  --chapters "<chapter_1,chapter_2,chapter_3,chapter_4>" \
  -o path/to/assembled.pptx \
  --contract path/to/contract.json \
  --spec-template path/to/spec_template.json
```

---

## Step 2: Source Visuals for `"required_visuals"`, Fill `spec_template.json` -> `rewrite_spec.json`, & Rewrite

1. Read `path/to/spec_template.json`.
2. Prepare distinct visuals for `"required_visuals"` (`paper-figs`, parallel `image-generator`, or `openppt fetch-images --dark-stage`).
3. Replace all `sync_groups`, `slots`, `charts` (with expressive `chart_type` / `overlay_style`), `tables`, and `pics` in **one single pass**, save `path/to/rewrite_spec.json`, and run:

```bash
openppt rewrite path/to/assembled.pptx --spec path/to/rewrite_spec.json --contract path/to/contract.json -o path/to/final.pptx
```
Confirm `"hard_issues": 0`.

---

## Step 3: Render `overview_grid.png` & Verify Delivery

```bash
openppt render path/to/final.pptx -o path/to/renders
```
Inspect `path/to/renders/overview_grid.png` (run serially on Windows, never concurrent) to verify native designer colors, filled visual panels, crisp figures/charts/tables, and zero overlaps.

---

## 22 Native Editable 3D / 2.5D Charts & 5 Non-Occluding Sky Overlays
- **11 Volumetric 3D Charts**: `cylinder_3d`, `cylinder_target_3d` (`target_value`), `column_3d`, `bar_3d`, `matrix_3d`, `stacked_column_3d`, `percent_stacked_column_3d`, `cone_3d`, `pyramid_3d`, `pie_3d`, `area_3d`.
- **11 Volumetric 2.5D & Ring/Capsule Charts**: `gauge_half_25d` (`center_kpi`), `butterfly_25d`, `funnel_25d`, `glow_area_2d` (`reference_line`), `combo_column_line`, `waterfall_2d`, `bubble_2d`, `radar_2d`, `doughnut_kpi`, `progress_bar_2d`, `doughnut_2d`.
- **Companion Overlays (`overlay_style`)**: `"ribbon_3d"`, `"cagr_bridge"`, `"peak_crown"`, `"ranking_rail"`, `"funnel_steps"`, or `"none"`.

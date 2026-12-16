---
name: openppt
description: Assemble cross-deck 3D flagship or academic scientific .pptx decks from real template vaults and rewrite every text slot, native chart, table, and photo cleanly in place.
---

# OpenPPT Agent Execution Guide (Template Assembly + In-Place Rewriting)

NEVER compute XML coordinates or build decks from scratch with basic geometric shapes when real templates exist. Follow this **2-step deterministic workflow** using the CLI commands (`openppt assemble` then `openppt rewrite`).

## Hard Rules (Always Enforce)
1. **Zero Middle Dots**: NEVER output middle-dot characters (U+00B7 or U+30FB) anywhere. Use `" | "` or `" / "` instead.
2. **100% Slot Coverage (Zero Template Leaks)**: Every single `slot_id` in `contract.json` MUST be mapped in `rewrite_spec.json` (either under `"slots"`, `"hide_slots"`, or `"sync_groups"`). Leave ZERO donor text, company names, universities, or placeholder filler (`点击添加`, `Lorem ipsum`, `寻创设计`, `半刻不晚`, `广西民族大学`).
3. **List Donor Keywords in `extra_forbidden`**: Inspect `contract.json` for donor project brands, universities, presenter names, and cities, then add them into `"extra_forbidden": [...]` inside `rewrite_spec.json`. `openppt rewrite` fails cleanly if any forbidden word survives.
4. **Budget Compliance (`budget_u: [min_u, max_u]`)**: Write Chinese/English text whose length stays inside `budget_u` (`1 CJK char = 1.0u`, `1 ASCII char = 0.55u`). Never paste a 40-char paragraph into a 6-char `card_title` slot!
5. **`single_char: true` Slots**: Keep strictly 1 character (e.g. `"智"`, `"痛"`, `"核"`) or 1 to 2 digits (`"01"`, `"1"`). NEVER put phrases into a `single_char` slot.
6. **Do NOT run PowerPoint COM (`openppt render`) concurrently** with another render process.

---

## Step 1: Assemble Cross-Deck Scaffold & Extract `contract.json`

Both public cloud template vaults (`KongFU0/pptx-cool-vault-v12` on ModelScope and `Luohui1/scientific-pptx-templates` on Hugging Face with `hf-mirror.com` failover) and `openppt fonts --sync --verify` (with automatic SHA-256, binary font-header, and OS registration verification; also auto-healed on first `openppt assemble`) work automatically with zero API tokens.

Run:
```bash
openppt assemble \
  --topic "Your concise presentation topic" \
  --mode flagship_3d \
  --style neon_blue \
  --scenes cover,toc,pain_points,market_charts,tech_architecture,process_workflow,core_advantages,comparison_table,financial_plan,closing \
  --chapters "章节一,章节二,章节三,章节四" \
  -o path/to/assembled.pptx \
  --contract path/to/contract.json
```

### Supported Modes & Styles
- **`--mode flagship_3d`** (Dark 3D HUD / Commercial Roadshow / Competition Finals):
  - Styles: `auto` (recommended), `neon_blue`, `emerald_cyber`, `cyan_biotech`, `violet_cyber`, `black_gold`, `crimson_red`
- **`--mode scientific`** (Academic Defense / NSFC Grant / Biomedical Paper Report):
  - Styles: `nsfc_navy` (recommended), `crimson_award`, `teal_lab`, `academic_purple`

### Available Scene Names (`--scenes`)
`cover`, `toc`, `pain_points`, `market_charts`, `tech_architecture`, `process_workflow`, `experimental_results`, `core_advantages`, `comparison_table`, `timeline_roadmap`, `patents_awards`, `financial_plan`, `map_deployment`, `closing`

---

## Step 2: Inspect `contract.json` & Write `rewrite_spec.json`

Read `contract.json` carefully before writing copy. Notice these key fields:
- **`font_profile`**: Copy `contract["font_profile"]` into `rewrite_spec.json`.
- **`sync_groups`**: Repeating cross-slide navigation tabs or section badges. Pass `"contract": "path/to/contract.json"` and `"sync_groups": {"sync_01": "01 核心痛点", ...}` so every repeated header/nav tab updates together cleanly.
- **`slides[].slide_scenes`**: Tells you the chosen `target_scene` and donor source for each slide.
- **`slides[].slots[]`**: Every slot has `slot_id`, `role_hint`, `single_char`, `budget_u`, and original `text`.
- **`slides[].charts[]`**: Native `<c:chart>` elements backed by real `.xlsx` data. Rewrite BOTH categories and series values, keeping length synchronized and preserving real `0` values (missing/ragged series fail audit instead of silently padding `0` or fake numbers). You may specify any of the **22 native chart types** plus `"unit"`, `"peak_callout"` (`true` for auto-computed real peak OR a custom string), `"show_pedestal"` (`true` / `false`), `"colors"`, and `"num_fmt"`.
- **`slides[].tables[]` & `table_overlay_hints[]`**: Native `<a:tbl>` matrices. Use `"tables": {"0": {"cells": [[...]], "trim_rows": 5}}` to trim surplus donor rows and prevent table overflow; pass `"col": "FFFFFF"` inside a cell spec or table dict if dark text sits on a dark row. Check `table_overlay_hints`: if text slots overlap a table (`overlapping_slots`), update them consistently OR put them in `hide_slots` if redundant!
- **`slides[].replaceable_pics[]` & `visual_prompts[]`**: Images are tagged by `role`:
  - `content_photo`: Opaque donor photos, screenshots, university logos, or banners (`has_svg_blip: false`). **Every `content_photo` slot MUST be accounted for**: replace it via `"pics": {"<pic_idx>": {"src": "abs/or/rel/photo.png", ...}}` OR explicitly hide it in `"hide_pics": [<pic_idx>, ...]`. Unsubmitted slots fail with `omitted_content_photo`.
  - Real App/Web UI screenshots: pass `"kind": "ui_screenshot"` inside `"pics"` (`{"src": "app_screen.png", "kind": "ui_screenshot"}`). OpenPPT bypasses white-border clash rejection, validates UI sharpness/resolution cleanly, and wraps light or dark screenshots inside a crisp rounded device frame (`blend_mode="ui_device_frame"`).
  - `visual_prompts`: Domain- and feature-aware visual briefs (`domain`, `feature_subject`, `recommended_medium`, `shot_archetype`, `recommended_size_px`, `safe_focal_zone`, `palette_lock`, `blend_mode`, `prompt_en`, `prompt_zh`, `negative_rules`).
  - `lighting_overlay` / `decor_or_icon` / `backdrop_photo`: Keep untouched so 3D glow beams and glass chrome stay sharp.

### Exact `rewrite_spec.json` Format
Copy `contract["font_profile"]` directly into `"font_profile"` (it provides multi-tier fonts: `display_ea`, `hero_brush_ea`, `heading_ea`, `body_bold_ea`, `body_ea`, `body_latin`). You can also override per-slot `"font_ea"` / `"font_latin"` when needed (e.g. `"演示镇魂行楷"` or `"优设标题黑"`).
```json
{
  "font_profile": {
    "display_ea": "优设标题黑",
    "display_latin": "优设标题黑",
    "heading_ea": "HarmonyOS Sans SC Medium",
    "heading_latin": "HarmonyOS Sans SC Medium",
    "body_bold_ea": "HarmonyOS Sans SC Medium",
    "body_ea": "HarmonyOS Sans SC",
    "body_latin": "HarmonyOS Sans SC",
    "hero_brush_ea": "演示镇魂行楷",
    "display_min_pt": 28.0
  },
  "contract": "path/to/contract.json",
  "extra_forbidden": ["DonorBrand", "DonorUniversity"],
  "sync_groups": {
    "sync_01": "01 背景痛点",
    "sync_02": "02 技术架构"
  },
  "slides": {
    "1": {
      "slots": {
        "s01_t00": "Main Cover Title",
        "s01_t01": "Concise Cover Subtitle",
        "s01_t02": "Presenter | Institution | 2026"
      },
      "pics": {
        "2": {"src": "path/to/hero_visual.png", "fit": "cover", "blend": "stage_vignette"}
      }
    },
    "4": {
      "slots": {
        "s04_t00": "Market Growth Trajectory",
        "s04_t01": "98.5%"
      },
      "charts": {
        "0": {
          "chart_type": "cylinder_3d",
          "title": "Throughput Comparison (Tbps)",
          "categories": ["2024", "2025", "2026", "2027"],
          "series": [
            {"name": "Legacy Pluggable", "values": [0.8, 1.2, 1.6, 1.6]},
            {"name": "Our 3.2T CPO", "values": [1.6, 2.4, 3.2, 6.4]}
          ]
        }
      }
    },
    "8": {
      "slots": {
        "s08_t00": "SOTA Benchmark Matrix"
      },
      "tables": {
        "0": [
          ["Metric", "Traditional", "Ours", "Gain"],
          ["Energy (pJ/bit)", "15.2", "2.1", "-86%"]
        ]
      },
      "hide_pics": [1]
    }
  }
}
```

### Run Rewrite & Verify `hard_issues: 0` & `visual_issues: 0`
```bash
openppt rewrite path/to/assembled.pptx --spec path/to/rewrite_spec.json -o path/to/final.pptx
```
Inspect `"audit": {"hard_issues": 0, "leak_count": 0, "middle_dots": 0}` and verify `"visual_issues": 0` in the visual asset audit gate.
Only render PNGs sequentially (`openppt render final.pptx -o render_dir`) if requested for visual inspection.

---

## Mandatory AI Visual Constraint & Anti-Laziness Rules

Before running `openppt rewrite`, inspect `contract["visual_prompts"]` (compiled via `compile_visual_constraints`) for every replaceable `content_photo` slot:
1. **100% Slot Accounting (`replaced + hidden == required`)**: Every `content_photo` slot (`has_svg_blip: false`) in the presentation MUST be either replaced in `pics` or explicitly listed in `hide_pics`. Unsubmitted slots fail `verify_visual_assets` and `openppt rewrite` with `omitted_content_photo`.
2. **Feature-First Visual Subject & Medium**: Visual prompts automatically classify the topic/features (`software_app`, `business_service`, `hardware_industrial`, `biomed_wetlab`, `scientific_general`) and match `recommended_medium` (`ui_screenshot`, `workflow_diagram`, `scene_illustration`, `hardware_render`, `scientific_figure`). You can also pass `rewrite_spec` or `brief` to `compile_visual_constraints` so prompts target each card's concrete feature.
3. **Generate One Distinct Asset Per Slot & Never Copy-Paste**: Produce a unique asset per `(slide, pic_idx)`. Perceptually near-identical crops across two slots (`hamming_distance_64 <= 4`) fail with `duplicate_lazy_reuse`.
4. **Stage Polarity & UI Screenshot Support**:
   - Regular generated artwork in `flagship_3d` mode uses dark backdrops (`polarity_white_bg_clash` rejects white-bordered stock stickers); `scientific` artwork uses clean light/white backdrops (`polarity_dark_bg_clash` rejects dark squares).
   - **Real Software/App UI Screenshots**: When submitting genuine light-mode or dark-mode product UI screenshots, set `"kind": "ui_screenshot"`. They are checked via a dedicated resolution/sharpness gate (still catching blank images and duplicate reuse), exempt from white-border rejection, and automatically framed without cropping via `ui_device_frame`.

---

## 22 Native Editable 2D / 3D / Financial Charts (`rewrite_spec.json` & `brief.json`)

Both `rewrite_spec.json` (`slides[s].charts[idx]`) and `brief.json` (`slides[s].chart`) compile native OOXML `<c:chart>` parts backed by `.xlsx` workbooks with strict zero-fabrication validation:
- **3D Flagship Charts**: `cylinder_3d`, `column_3d`, `bar_3d` (horizontal 3D bar), `stacked_column_3d`, `cone_3d`, `pie_3d`, `area_3d`
- **2D Business & Financial Charts**: `column`, `bar`, `stacked_column`, `stacked_bar`, `percent_stacked_column`, `line`, `smooth_line`, `area_2d`, `stacked_area_2d`, `pie_2d`, `doughnut`, `combo_column_line` (columns + trendline in one `.xlsx`), `waterfall` (inflow/outflow bridge)
- **Multi-Axis Radar Charts**: `radar` (filled polygon), `radar_marker` (stroke + node markers)
- **Callout & Pedestal Options**:
  - `"peak_callout"`: accepts `true` (auto-formats the real series maximum, e.g. `"峰值 6.4 Tbps"`), `false`, OR a custom label string such as `"+310% 峰值跃升"`.
  - `"show_pedestal"`: `true` mounts 3D holographic KPI pedestals beneath 3D charts on dark stage slides.
  - **Strict Data Integrity**: Never omit categories or supply ragged/null values; genuine `0` values are preserved, while missing data fails loudly instead of fabricating fallback numbers.

```json
{
  "archetype": "data_chart",
  "title": "月度收支与预算结余洞察",
  "chart": {
    "chart_type": "waterfall",
    "title": "个人月度现金流拆解",
    "unit": "元",
    "peak_callout": true,
    "show_pedestal": true,
    "categories": ["税后薪资", "房租水电", "餐饮交通", "兼职收入", "本月结余"],
    "series": [{"name": "现金流变动", "values": [18500, -4800, -3200, 2400, 12900]}]
  }
}
```

---

## Fallback One-Shot Vector Mode
If operating completely offline with zero cached template vaults:
```bash
openppt build brief.json -o final.pptx --no-templates
```

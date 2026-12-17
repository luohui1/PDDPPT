---
name: pddpptx
description: Assemble cohesive 3D flagship or academic scientific .pptx decks from real template vaults and rewrite every text slot, native 3D/2.5D chart, table, and visual asset cleanly in place.
---

# PDDPPTX (OpenPPT Clean Branch) Agent Execution Guide

NEVER compute raw XML coordinates or slap synthetic boxes over real designer templates. Follow this **3-step deterministic workflow** (`openppt assemble` -> `openppt rewrite` -> `openppt render` visual verification) to preserve 100% of the template's 3D glass HUD, metallic gradient typography, and layout balance.

## Core Iron Rules (Always Enforce)
1. **Zero Middle Dots**: NEVER output middle-dot characters (U+00B7 or U+30FB) anywhere. Use `" | "` or `" / "` instead.
2. **100% Slot Accounting & Symmetric Filling**:
   - Every `slot_id` in `contract.json` MUST be mapped in `rewrite_spec.json` (under `"slots"`, `"hide_slots"`, or `"sync_groups"`). Add donor brands, universities, and presenter names into `"extra_forbidden": [...]`.
   - `slots` on each slide are sorted in visual reading order (`box_pt` top-to-bottom, left-to-right). When a slide has `N` symmetric cards, pills, or process steps, fill ALL `N` sibling headers and descriptions evenly — NEVER fill 1 card pill and hide the other 2!
   - When hiding surplus slots (e.g. 6 chapters in a 7-item TOC), list the unused `slot_id`s in `"hide_slots"` (the engine automatically removes orphan empty capsules and bullet icons).
3. **1:1 Equal-Length Copy (`budget_u: [min_u, max_u]`)**: Keep text concise inside `budget_u` (`1 CJK char = 1.0u`, `1 ASCII char = 0.55u`) without manually shifting coordinates (`dx/dy`). For `single_char: true` badges, write strictly 1 character (`"智"`, `"核"`) or 1-2 digits (`"01"`). Split number+unit KPI boxes (e.g. `32pt` number + `14pt` `%`) automatically preserve their dual font-size ratio.
4. **100% `content_photo` Accounting (Zero Donor Photo Leaks)**:
   - Every `replaceable_pics` entry with `"role": "content_photo"` in `contract.json` MUST be accounted for on its slide — either replaced via `"pics": {"<pic_idx>": "path/to/img.png"}` (use `{"src": "...", "kind": "ui_screenshot"}` for real software UI) OR hidden via `"hide_pics": [<pic_idx>]`. Omitting a `content_photo` fails the audit (`omitted_content_photo`).
   - Always list `"is_cutout_sticker": true` donor mascots/trophies and any unreplaced `content_photo` frames in `"hide_pics"` (when interior card photos are hidden without replacement, the engine automatically reflows and vertically centers the card text so cards never sit half-empty).
   - NEVER hide `"lighting_overlay"`, `"decor_or_icon"`, or `"backdrop_photo"` shapes.
5. **Charts & Tables**:
   - Rewrite every non-decorative chart (`"is_decorative": false`) on a slide with real topic-coherent `categories` and `series` (never leave main charts showing donor numbers, and never fabricate placeholder numbers). If the slide already has a text slot directly above a chart box acting as the chart title, keep `"title": ""` on that chart to avoid overlapping text.
   - Always pass `"tables": {"0": {"cells": [[...]], "trim_rows": true}}` — `trim_rows: true` automatically trims both surplus donor rows AND surplus donor columns while rescaling column widths cleanly.
6. **Preserve Native Designer Colors & Mandatory Visual Check**:
   - Prefer `--style auto` so `openppt assemble` picks a native template in its original designer color scheme without destructive full-stack recoloring.
   - Always run `openppt render final.pptx -o render_dir` (serially on Windows, never concurrent) and visually inspect `overview_grid.png` before delivering.

---

## Step 1: Assemble Cohesive Template Scaffold & Extract `contract.json`

Both public cloud vaults (`KongFU0/pptx-cool-vault-v12` on ModelScope and `Luohui1/scientific-pptx-templates` on Hugging Face) and the 24-font pack sync automatically without API keys.

```bash
openppt assemble \
  --topic "Your presentation topic" \
  --mode flagship_3d \
  --style auto \
  --scenes cover,toc,pain_points,tech_architecture,process_workflow,market_charts,comparison_table,closing \
  --chapters "痛点洞察,核心架构,数据验证,方案对比" \
  -o path/to/assembled.pptx \
  --contract path/to/contract.json
```

- **`--mode flagship_3d`** styles: `auto` (recommended), `neon_blue`, `emerald_cyber`, `cyan_biotech`, `violet_cyber`, `black_gold`, `crimson_red`, `cobalt_light`, `emerald_fresh`.
- **`--mode scientific`** styles: `auto` (auto-routes across disciplines, never blue-only), `nsfc_navy`, `crimson_award`, `teal_lab`, `academic_purple`, `warm_academic`, `slate_minimal`.
- **Scenes (`--scenes`)**: `cover`, `toc`, `pain_points`, `market_charts`, `tech_architecture`, `process_workflow`, `experimental_results`, `core_advantages`, `comparison_table`, `timeline_roadmap`, `patents_awards`, `financial_plan`, `map_deployment`, `closing`.

---

## Step 2: Inspect `contract.json` & Run `openppt rewrite`

Copy `contract["font_profile"]` into `rewrite_spec.json`, map `sync_groups` for cross-slide nav tabs, check `table_overlay_hints` (hide or sync overlapping text slots), and supply real verified data for charts/tables (never fabricate numbers; missing data fails validation).

```json
{
  "font_profile": {
    "display_ea": "优设标题黑",
    "display_latin": "Bahnschrift",
    "heading_ea": "HarmonyOS Sans SC Bold",
    "heading_latin": "Bahnschrift",
    "body_bold_ea": "HarmonyOS Sans SC Medium",
    "body_ea": "HarmonyOS Sans SC",
    "body_latin": "Roboto",
    "hero_brush_ea": "演示镇魂行楷",
    "display_min_pt": 28.0
  },
  "contract": "path/to/contract.json",
  "extra_forbidden": ["DonorBrand", "某某大学"],
  "sync_groups": {
    "sync_01": "01 痛点洞察",
    "sync_02": "02 核心架构"
  },
  "slides": {
    "1": {
      "slots": {
        "s01_t00": "主标题名称",
        "s01_t01": "一句话核心定位副标题",
        "s01_t02": "汇报团队 | 2026"
      }
    },
    "6": {
      "slots": { "s06_t00": "核心吞吐与达成率量化验证" },
      "charts": {
        "0": {
          "chart_type": "cylinder_3d",
          "title": "千台集群峰值吞吐跃升",
          "unit": "万箱/时",
          "categories": ["2024", "2025", "2026E", "2027E"],
          "series": [{"name": "单仓吞吐", "values": [1.8, 2.7, 3.9, 5.2]}],
          "show_pedestal": true,
          "show_trend_arrow": true,
          "overlay_style": "ribbon_3d"
        }
      }
    },
    "7": {
      "slots": { "s07_t00": "主流方案关键指标横向对比" },
      "tables": {
        "0": {
          "trim_rows": true,
          "cells": [
            ["对比维度", "传统方案", "本方案", "净增益"],
            ["重规划时延", "960 ms", "61 ms", "-93.6%"]
          ]
        }
      },
      "hide_pics": [1]
    }
  }
}
```

Run rewrite (automatically prunes 60MB+ bulky unused embedded donor fonts down to ~8-16MB while preserving active calligraphy fonts, and audits leaks, middle dots, and visual assets):
```bash
openppt rewrite path/to/assembled.pptx --spec path/to/rewrite_spec.json --contract path/to/contract.json -o path/to/final.pptx
```

---

## Step 3: Render `overview_grid.png` & Visually Verify

```bash
openppt render path/to/final.pptx -o path/to/render_dir
```
Open `path/to/render_dir/overview_grid.png` (and any slide PNG that looks crowded) to confirm crisp contrast, zero donor sticker leaks, zero untrimmed donor table rows, and zero element overlaps before delivering `final.pptx`.

---

## 22 Native Editable 3D / 2.5D Charts & 5 Non-Occluding Sky Overlays

All charts compile genuine OOXML `<c:chart>` + embedded `.xlsx` workbooks with full cross-color (`openppt recolor`) support:
- **11 Volumetric 3D Flagship Charts**: `cylinder_3d`, `cylinder_target_3d` (`target_value` frosted glass target sleeve + neon inner bar), `column_3d`, `bar_3d` (horizontal 3D ranking bars), `matrix_3d` (true X-Y-Z `<c:serAx>` 3D matrix), `stacked_column_3d`, `percent_stacked_column_3d`, `cone_3d`, `pyramid_3d`, `pie_3d`, `area_3d`.
- **8 Volumetric 2.5D Charts + 3 Ring/Capsule Charts**: `gauge_half_25d` (180-degree semi-ring arch + `center_kpi`), `butterfly_25d` (symmetric bi-directional PK wings), `funnel_25d` (3D conical conversion tiers), `glow_area_2d` (with optional `reference_line`), `combo_column_line` (dual-axis non-overlapping solver + `error` SD bars), `waterfall_2d`, `bubble_2d` (3D radial crystal spheres via `x_values` + `sizes`), `radar_2d`, plus `doughnut_kpi`, `progress_bar_2d`, `doughnut_2d`.
- **5 Non-Occluding Companion Overlays (`overlay_style`)**: `"ribbon_3d"` (4x falcon-wing 3D glass arrow), `"cagr_bridge"` (vector milestone sky-arch), `"peak_crown"` (vector peak spotlight leader), `"ranking_rail"` (glowing spine + `TOP 1` leader badge), `"funnel_steps"` (tier conversion badges), or `"none"`.

## Offline Vector Fallback
When operating completely offline with zero cached template vaults:
```bash
openppt build brief.json -o final.pptx --no-templates
```

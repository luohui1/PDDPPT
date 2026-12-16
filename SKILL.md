---
name: openppt
description: Assemble cross-deck 3D flagship or academic scientific .pptx decks from real template vaults and rewrite every text slot, native chart, table, and photo cleanly in place.
---

# OpenPPT Agent Execution Guide (Template Assembly + In-Place Rewriting)

Use real templates when available. Choose Automatic Mode for a topic alone, Full User-Controlled Mode for layout choices or approval, and Track 3 for a supplied template. Each track produces a scaffold and contract for validation and rewrite.

## Hard Rules (Always Enforce)
1. **Zero Middle Dots**: NEVER output middle-dot characters (U+00B7 or U+30FB) anywhere. Use `" | "` or `" / "` instead.
2. **100% Slot Coverage (Zero Template Leaks)**: Every single `slot_id` in `contract.json` MUST be mapped in `rewrite_spec.json` (either under `"slots"`, `"hide_slots"`, or `"sync_groups"`). Leave ZERO donor text, company names, universities, or placeholder filler (`点击添加`, `Lorem ipsum`, `寻创设计`, `半刻不晚`, `广西民族大学`).
3. **List Donor Keywords in `extra_forbidden`**: Inspect `contract.json` for donor project brands, universities, presenter names, and cities, then add them into `"extra_forbidden": [...]` inside `rewrite_spec.json`. `openppt rewrite` fails cleanly if any forbidden word survives.
4. **Budget Compliance (`budget_u: [min_u, max_u]`)**: Write Chinese/English text whose length stays inside `budget_u` (`1 CJK char = 1.0u`, `1 ASCII char = 0.55u`). Never paste a 40-char paragraph into a 6-char `card_title` slot!
5. **`single_char: true` Slots**: Keep strictly 1 character (e.g. `"智"`, `"痛"`, `"核"`) or 1 to 2 digits (`"01"`, `"1"`). NEVER put phrases into a `single_char` slot.
6. **Do NOT run PowerPoint COM (`openppt render`) concurrently** with another render process.

---

## Track 1 | One-Step Automatic Mode

Use `openppt assemble` with `--style auto` by default. Write `rewrite_spec.json` from the generated contract, then run `openppt validate-spec` and `openppt rewrite` as shown below.

Both public cloud template vaults (`KongFU0/pptx-cool-vault-v12` on ModelScope and `Luohui1/scientific-pptx-templates` on Hugging Face with `hf-mirror.com` failover) and `openppt fonts --sync --verify` (with automatic SHA-256, binary font-header, and OS registration verification; also auto-healed on first `openppt assemble`) work automatically with zero API tokens.

Run:
```bash
openppt assemble \
  --topic "Your concise presentation topic" \
  --mode flagship_3d \
  --style auto \
  --scenes cover,toc,pain_points,market_charts,tech_architecture,process_workflow,core_advantages,comparison_table,financial_plan,closing \
  --chapters "章节一,章节二,章节三,章节四" \
  -o path/to/assembled.pptx \
  --contract path/to/contract.json
```

### Supported Modes & Styles
- **`--mode flagship_3d`** (Commercial Roadshow, Competition Finals, Software SaaS, Consumer & Industrial Hardware):
  - `style: "auto"` (recommended) uses **Design DNA** routing to match your product archetype and preserve high-maturity native designer palettes (`color_policy: "auto"`):
    - Dark Engineering / Cyber 3D: `neon_blue`, `emerald_cyber`, `cyan_biotech`, `violet_cyber`, `black_gold`, `crimson_red`
    - Light SaaS / Clean Consumer Hardware: `cobalt_light`, `emerald_fresh`, `warm_consumer`
- **`--mode scientific`** (Academic Defense / NSFC Grant / Biomedical & Engineering Papers):
  - `style: "auto"` routes deterministically by discipline and presentation genre (never random title hashing): `nsfc_navy`, `crimson_award`, `teal_lab`, `academic_purple`, `warm_academic`, `slate_minimal`

### Available Scene Names (`--scenes`)
`cover`, `toc`, `pain_points`, `market_charts`, `tech_architecture`, `process_workflow`, `experimental_results`, `core_advantages`, `comparison_table`, `timeline_roadmap`, `patents_awards`, `financial_plan`, `map_deployment`, `closing`

---

## Track 2 | Full User-Controlled Mode

Offer the three-pane `openppt studio` workbench for visual selection, outline editing and style controls. For a repeatable CLI workflow, browse the catalog and draft a recipe. Replace example references with actual search results.

When the user asks to edit a Studio document or process its comments, stay in the current conversation. Use the session in the Studio URL (`?session=ID`, default `active`). Read `openppt studio-inbox --session ID` and `openppt studio-session --session ID`. Check the selected page (zero-based), focused object, pinned layouts and locked text before editing. Return the revised deck with `openppt studio-reply --session ID --request-id REQUEST --pptx FILE --reply "Changes made"`. For an unsolicited-by-the-queue revision explicitly requested in this conversation, use `openppt studio-push --session ID --pptx FILE`. Studio will offer that revision for review. No second model or API credentials are needed.

During Studio work, report real milestones with `openppt studio-progress --session ID --actor NAME --message "Updating the chart" --page 3 --x 0.65 --y 0.42` or `openppt_studio_progress` (MCP). Use one-based page numbers here and normalized coordinates from the top left. Omit both coordinates when there is no specific target. The indicator expires after 30 seconds or on a revision change. If only file exchange is available, return an editable PPTX in the same conversation for manual import.
Keep deck creation automatic. Do not require a Studio visit, agent choice or progress confirmation. For a linked Studio session, use your actual client name as `--actor` (MCP `actor`) consistently for progress, push and reply. Concurrent participants report independently. If two instances share a client, give them stable distinct names such as `Codex / layout` and `Codex / charts`. Clear only your own status with an empty message. Do not invent activity for other clients.

```bash
openppt catalog decks --mode flagship_3d
openppt catalog slides --scene market_charts --has-chart --limit 3
openppt catalog svg "ms_cool:D048#p01" -o preview.svg
openppt catalog palettes --mode flagship_3d
openppt catalog fonts
openppt plan --topic "Optical interconnects" --style auto --scenes cover,market_charts,closing --candidates 3 -o recipe.json
```

**Agent Interactive Proposal Mode.** When the user asks to confirm before generation, present the Top-3 distinct layout picks for the requested scene. Include each `slide_ref`, SVG preview and reason it fits, palette swatches with Hex values, and chart or visual card choices. If there are fewer matches, show the available picks. Wait for the user's choice before composing a deck.

1. In `recipe.json`, pin approved pages with `"pin": true` and a concrete `slide_ref` from the catalog or `alternatives`. To request a fresh match, set `"pin": false` and `"slide_ref": "auto"` with optional `filters` such as `{"has_chart": true}`. A concrete reference can still be used when unpinned.
2. Set top-level `custom_palette` to `"#0EA5E9"` or `{"primary": "#0F3D7A", "accent": "#0EA5E9"}`. Use available font names for `font_profile.display_ea`, `body_ea` and `body_latin`.
3. Use `openppt component list --category chart_3d`, `openppt component list --category chart_2d`, `openppt component list --category visual_card`, and `openppt component list --category native_diagram` to choose among 9 pure 3D charts, 6 publication-grade 2D charts, 4 adaptive visual cards, and 4 100%-editable native OOXML diagrams. Save choices in `component_bindings` or map directly to `pics`, `charts`, and `native_diagrams` in `rewrite_spec.json`.

```bash
openppt compose recipe.json -o assembled.pptx --contract contract.json
# Optional 1-based replacement. Omitting -o updates the input file in place.
openppt swap-slide assembled.pptx --slide 1 --to "ms_cool:D048#p01" -o revised.pptx --contract contract.json
```

`openppt assemble --recipe recipe.json -o assembled.pptx --contract contract.json` is equivalent to composing with a contract. It needs no topic. Pass the current contract to `swap-slide` so the replacement inherits the palette. Use the updated contract and deck for validation and rewrite.

## Track 3 | User-Uploaded PPTX Template Processing

Register the user's `.pptx` or use Studio's browser upload (`POST /api/vault/upload`). Keep school or company logos with `keep_branding: true` (default). For third-party cleanup, use `--scrub-branding` on registration and inspection or set `keep_branding` to `false` on upload. Inspection records the policy without modifying the source. Use the returned deck ID or inspect a local path directly.

```bash
openppt catalog add-template school.pptx --name school --keep-branding
openppt inspect custom:school -o original.json --recipe-out school.json
openppt compose school.json -o assembled.pptx --contract contract.json
```

For a **1:1 rewrite**, keep the inspected recipe's pinned pages and `harmonize_shell: false`. To upgrade native 2D charts, map each data chart to a 3D type with its verified categories and series during rewrite. For a **hybrid deck**, retain the user's `anchor_ref` and pin selected cloud slides or `local:another.pptx#p02`. With `style: auto`, flagship mode aligns donor hues to the anchor. Set `custom_palette` from `theme_colors` to apply specific colors throughout the deck. Check that approved branding survives and remove unwanted donor content.

## All tracks | Inspect `contract.json` and write `rewrite_spec.json`

Read `contract.json` carefully before writing copy. Notice these key fields:
- **`font_profile`**: Copy `contract["font_profile"]` into `rewrite_spec.json`.
- **`sync_groups`**: Repeating cross-slide navigation tabs or section badges. Pass `"contract": "path/to/contract.json"` and `"sync_groups": {"sync_01": "01 核心痛点", ...}` so every repeated header/nav tab updates together cleanly.
- **`slide_scenes[]`** lists the chosen `target_scene` and donor source for each slide.
- **`slides[].slots[]`**: Every slot has `slot_id`, `role_hint`, `single_char`, `budget_u`, `has_grad_fill`, `preserve_style_recommended`, `agent_hint`, and original `text`. **Pass plain text strings** (`"s01_t00": "Title"`). Do **NOT** invent manual `"col"` or `"sz"` overrides when `preserve_style_recommended: true` or `has_grad_fill: true` — keep donor gradients, high-contrast palettes, and scale hierarchy intact.
- **`slides[].char_clusters[]` & `kv_pairs[]`**: `char_clusters` groups split single-char display boxes; fill every box with a cohesive N-char abbreviation or hide trailing boxes via `hide_slots` (never slice a brand word mid-name). `kv_pairs` marks adjacent cover/closing metadata labels and values.
- **`slides[].charts[]`**: Native `<c:chart>` elements backed by real `.xlsx` data. If `is_decorative: true` (or on `toc` / `cover` slides), do **NOT** overwrite with business data (omit or add chart index to `hide_charts`). For data charts, rewrite BOTH categories and series values, keeping length synchronized and preserving real `0` values, with any of the **9 pure 3D volumetric chart types** (`"auto"` resolves to `"cylinder_3d"`), plus `"unit"`, `"peak_callout"`, `"show_pedestal"`, `"show_trend_arrow"`, `"colors"`, and `"num_fmt"`.
- **`slides[].tables[]` & `table_overlay_hints[]`**: Native `<a:tbl>` matrices. Use `"tables": {"0": {"cells": [[...]], "trim_rows": 5}}` to trim surplus donor rows and prevent table overflow. Check `table_overlay_hints`: if text slots overlap a table (`overlapping_slots`), update them consistently OR put them in `hide_slots` if redundant!
- **`slides[].replaceable_pics[]`, `slide_bg_media`, `suspect_donor_overlays[]` & `visual_prompts[]`**: Images are tagged by `role`:
  - `content_photo` and `cutout_subject_photo`: Opaque donor photos, logos, banners, or extracted subject cutouts (`is_donor_subject_risk: true`). Every required picture slot MUST be replaced via `"component"` / `"src"`, displaced via `"native_diagrams"`, or explicitly listed in `"hide_pics"`. When `sanitize_donor_residue` is active (default when `keep_branding` is false), unreplaced `cutout_subject_photo` shapes and mismatched `domain_scene_bg` photographic backdrops (such as highway, city, or unrelated machinery photos) are automatically neutralized into stage gradients.
  - **Adaptive Declarative Visual Cards (`visual_card`)**: `ui_dashboard`, `arch_blueprint`, `workflow_loop`, `metric_spotlight` adapt automatically across `cyber_3d`, `clean_saas`, `warm_consumer`, and `academic_editorial` worlds (stripping neon glow and dark grids on light SaaS / consumer / scientific slides).
  - **100% Editable Native OOXML Diagrams (`slides[].native_diagrams[]`)**: Pass a list of `{"kind": "native_arch_layers" | "native_process_flow" | "native_kpi_bento" | "native_versus_matrix", "box_pt": [x, y, w, h], "replace_pic_idxs": [0], "spec": {...}}` to inject native editable PowerPoint shapes and `<p:cxnSp>` connectors instead of flattened rasters.
  - Real App/Web UI screenshots: pass `"kind": "ui_screenshot"` inside `"pics"` (`{"src": "app_screen.png", "kind": "ui_screenshot"}`) or pass `data:image/png;base64,...` data URIs.
  - `visual_prompts`: Context-driven visual briefs derived from local surrounding slide text and project archetype (`software_saas`, `consumer_hardware`, `industrial_deeptech`, `scientific_research`).
  - `lighting_overlay` / `decor_or_icon` / abstract `backdrop_photo`: Keep untouched so genuine stage glow beams and vector chrome stay sharp.

### Exact `rewrite_spec.json` Format
Copy `contract["font_profile"]` directly into `"font_profile"` (it provides multi-tier fonts: `display_ea`, `hero_brush_ea`, `heading_ea`, `body_bold_ea`, `body_ea`, `body_latin`). Leave `"slots"` as plain strings (`"s01_t00": "Main Title"`) and declare visual components via `"component"` + `"props"` in `"pics"`:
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
        "2": {
          "component": "ui_dashboard",
          "props": {
            "title": "星枢温控监测看板",
            "status_badge": "LIVE | 正常",
            "kpis": [
              {"label": "采样精度", "value": "±0.1℃", "delta": "合规"},
              {"label": "响应时效", "value": "1.5s", "delta": "毫秒级"}
            ],
            "trend": {
              "title": "终端接入规模 (万台)",
              "labels": ["2023", "2024", "2025", "2026E"],
              "values": [0, 18, 65, 142]
            },
            "events": [
              {"time": "10:02", "text": "冷库 A 区冷链巡检正常", "level": "ok"}
            ]
          }
        }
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

### Pre-Flight Validate, Rewrite & Verify `hard_issues: 0`
```bash
openppt component list --category visual_card
openppt validate-spec path/to/rewrite_spec.json --contract path/to/contract.json --in-place
openppt rewrite path/to/assembled.pptx --spec path/to/rewrite_spec.json --contract path/to/contract.json -o path/to/final.pptx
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

## 15 Native Editable Charts (9 Volumetric 3D + 6 Publication 2D)

Both `rewrite_spec.json` (`slides[s].charts[idx]`) and `brief.json` (`slides[s].chart`) compile native OOXML `<c:chart>` parts backed by `.xlsx` workbooks with strict zero-fabrication validation and OKLab-enforced pairwise color distinction (`"auto"` chooses `"line_2d"` / `"column_2d"` on scientific & light multi-series slides, and `"cylinder_3d"` on dark flagship 3D decks):
- **9 Volumetric 3D Flagship Charts (`chart_3d`)**: `cylinder_3d`, `column_3d`, `bar_3d` (horizontal 3D bar with glowing left spine and TOP 1 pill), `stacked_column_3d`, `percent_stacked_column_3d`, `cone_3d`, `pyramid_3d`, `pie_3d`, `area_3d`
- **6 Publication-Grade 2D Statistical Charts (`chart_2d`)**: `column_2d`, `bar_2d`, `line_2d`, `stacked_column_2d`, `area_2d`, `doughnut_2d` (crisp markers/hairlines, zero 3D glowing pedestals or cyber flares)
- **Callout, Pedestal & Trend Arrow Options**:
  - `"peak_callout"`: accepts `true` (auto-formats the real series maximum, e.g. `"峰值 6.4 Tbps"`), `false`, OR a custom label string such as `"+310% 峰值跃升"`.
  - `"show_pedestal"`: `true` mounts 3D holographic stage platforms beneath 3D charts on dark stage slides (automatically disabled on 2D charts and light academic/SaaS surfaces).
  - `"show_trend_arrow"`: `"auto"` (default in vector builder; defaults to `false` on donor template slides unless explicitly `true`), `true`, or `false` pairs rising vertical 3D charts (`cylinder_3d`, `column_3d`, `stacked_column_3d`, `cone_3d`, `pyramid_3d`, `area_3d`) with a sweeping 3D growth arrow and growth pill.
  - **Strict Data Integrity**: Never omit categories or supply ragged/null values; genuine `0` values are preserved, while missing data fails loudly instead of fabricating fallback numbers.

---

## Agent-Coupled Studio Session Bridge (Zero API Key)

OpenPPT shares a live persistent session (`<cache_dir>/studio_sessions/active/`) over CLI and MCP so Agents can inspect user-pinned recipes, respect `locked_slots`, fulfill queued requests, and push live PPTX decks without configuring any external LLM API key:
```bash
openppt studio-session --session active
openppt studio-inbox --session active
openppt studio-push --session active --pptx final.pptx --message "已生成并同步成稿"
openppt assemble --topic "..." --sync-studio -o assembled.pptx --contract contract.json
```
MCP tools exposed (`openppt mcp`): `openppt_studio_get_session`, `openppt_studio_pull_requests`, `openppt_studio_push_state`, `openppt_studio_complete_request`.

```json
{
  "archetype": "data_chart",
  "title": "年度订阅规模与增长洞察",
  "chart": {
    "chart_type": "cylinder_3d",
    "title": "商业化订阅净收入跃升",
    "unit": "万元",
    "peak_callout": true,
    "show_pedestal": true,
    "show_trend_arrow": "auto",
    "categories": ["2024", "2025", "2026", "2027E"],
    "series": [{"name": "订阅净收入", "values": [180, 420, 860, 1580]}]
  }
}
```

---

## Fallback One-Shot Vector Mode
If operating completely offline with zero cached template vaults:
```bash
openppt build brief.json -o final.pptx --no-templates
```

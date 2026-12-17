---
name: openppt
description: Assemble cross-deck 3D flagship or academic scientific .pptx decks from real template vaults and rewrite every text slot, native chart, table, and photo cleanly in place.
---

# OpenPPT Agent Execution Guide (Template Assembly + In-Place Rewriting)

## 最高优先级设计原则 (Top Design Principles)
1. **目标与关系优先**：先确定每页传达目标与内容关系（对比、因果、流程、层级、定量趋势），再选版式；绝不为凑页数或套版式而硬塞内容。
2. **模板元素全量处置**：原模板所有文本、图表与装饰都必须显式处理，允许通过 `hide_slots` / `hide_shapes` / `hide_pics` 隐藏或删除无关装饰。
3. **可读性高于样式保留**：页面真实可读性、字号层级与 WCAG 对比度永远优先于原模板样式保留；引擎自动采样局部背景保护对比度，必要时放弃冲突装饰。
4. **严禁虚构凑数**：严禁为填满槽位而编造指标、趋势数值或补充无意义套话；结构化表达每一页的核心信息与槽位关系。
5. **结构不匹配即换页**：当模板结构无法承载真实内容（例如 4 步流程撞上 3 节点模板、21 个照片槽无真图可放）时，主动用 `openppt swap-slide` 换页或改用原生组件重构。
6. **视觉闭环交付**：最终交付前必须生成并检查实际视觉预览图（`overview_grid.png` + 问题页大图），绝不仅凭程序返回 `hard_issues: 0` 判定合格，并在交付时明确汇报视觉校验状态（`visual_verified` / `needs_visual_review` / `unverified_visual`）。

Use real templates when available. Choose Automatic Mode for a topic alone, Full User-Controlled Mode for layout choices or approval, and Track 3 for a supplied template. Engine internals (OOXML patching, hue alignment, local backdrop sampling, split-font numeric/unit runs, workbook recovery, `overview_grid.png` generation, and Chinese `agent_guidance`) are handled automatically.

## Hard Rules (Always Enforce)
1. **Zero Middle Dots**: NEVER output middle-dot characters (U+00B7 or U+30FB) anywhere. Use `" | "` or `" / "` instead.
2. **100% Slot Coverage (Zero Template Leaks)**: Every single `slot_id` in `contract.json` MUST be mapped in `rewrite_spec.json` (either under `"slots"`, `"hide_slots"` / `"hide_shapes"`, or `"sync_groups"`). Leave ZERO donor text, company names, universities, or placeholder filler (`点击添加`, `Lorem ipsum`, `寻创设计`, `半刻不晚`, `广西民族大学`).
3. **List Donor Keywords in `extra_forbidden`**: Inspect `contract.json` for donor project brands, universities, presenter names, and cities, then add them into `"extra_forbidden": [...]` inside `rewrite_spec.json`. `openppt rewrite` fails cleanly if any forbidden word survives.
4. **Budget & Anti-Fluff Rule (`budget_u: [min_u, max_u]`)**: Stay <= `max_u` (`1 CJK char = 1.0u`, `1 ASCII char = 0.55u`) so text never overflows. **Never pad filler words just to hit `min_u`** - concise copy below `min_u` or hiding surplus slots via `hide_slots` / `""` is always preferred over verbose fluff.
5. **`single_char: true` Slots & Cover Hero Clusters**: Keep single-char badge slots to 1 character (`"痛"`, `"核"`) or 1 to 2 digits (`"01"`, `"1"`). However, when a cover/section hero title is split into N `char_clusters` boxes (e.g. 2 boxes `"智"` `"星"`) and your project title has a different character count (e.g. 4 chars `"星枢智仓"`), merge the hero zone by widening the first box via `"box_pt": [x, y, w, h]` + `"sz"` + `"algn": "ctr"` and placing the extra single-char boxes in `hide_slots`.
6. **Elastic Typography & Spatial Layout Reflow**: Never treat a template as a rigid fill-in-the-blank form. Use each slot's `box_pt`, `free_right_pt`, `free_bottom_pt`, and `companion_pics` to actively adapt layout when text length or item count differs from the donor:
   - **Expand before shrinking**: If a heading, TOC line, or card label has open right space (`free_right_pt > 24`), pass `{"t": "...", "dw": 120}` (or `"box_pt": [x, y, w, h]`) to keep a crisp single-line font size instead of wrapping or shrinking.
   - **Rebalance sparse cards & prune orphan icons**: When filling only 2 to 3 items in a 5-row container, hide unused slots AND their orphan `companion_pics` (`hide_pics`), shift/expand kept slots (`dy`, `dh`, `dw`), and bump `"sz"` / `"line_pct": 132` so the panel feels balanced rather than half-empty.
   - **Maintain 5-tier font hierarchy**: Hero title (`52-84pt` display/brush `font_ea`), page title (`22-28pt` bold), KPI numbers (`26-44pt` `Bahnschrift SemiBold` / `优设标题黑` preserving `split_unit_runs`), card title (`16-19pt` bold), body (`13-14.5pt` regular); `chapter_pill` top 4-char banners take concise chapter names only.
7. **Serial PowerPoint COM Rendering**: Do NOT run `openppt render` (PowerPoint COM) concurrently with another render process on Windows.

## 7-Stage Closed-Loop Workflow

1. **理解需求与结构声明**：明确主题、模式（`flagship_3d` / `scientific`）及每页的对象数量、逻辑关系（如 4 步顺序推进 `sequential_flow` vs 闭环 `cyclic_loop` vs 双栏对比 `comparison_matrix`）、配图数与是否有真实数据（无真实数据时声明 `"needs_chart": false`）。
2. **最小干预选页**：执行 `openppt assemble`（可传 `--scene-requirements` 精准筛掉节点数不符或无数据强塞图表的模板）；优先选用原生色系相容模板，核查 `anchor_fit_score`，不匹配即 `openppt swap-slide` 换页。
3. **真实内容回填与大胆删减**：基于 `contract.json` 的 `semantic_role`、`split_unit_runs`（保留如 32pt 数字 + 14pt `%` 同框字号层级）、`paired_unit_slot` 填写精炼文案，用 `hide_slots` / `hide_pics` 删减多余元素；运行 `openppt validate-spec ... --in-place` 查看中文 `agent_guidance`。
4. **重写与自动预览**：运行 `openppt rewrite`（优先从缓存重建可编辑 `.xlsx`，仅清理未引用的孤立嵌入字体以保护书法标题，按素材来源区分原模板/引擎组件/用户配图）；串行运行 `openppt render final.pptx -o render_dir` 自动生成整套 `overview_grid.png` 缩略图与风险页高清图。
5. **统一审计与看图定位**：支持视觉的 Agent 直接查看 `overview_grid.png` 与风险页大图，并运行 `openppt audit final.pptx --rendered-dir render_dir`；不支持视觉的 Agent 读取统一审计输出的中文 `agent_guidance`、`needs_review_issues` 与 `chart_editability_degraded`。
6. **溯源与定向修复**：若某页异常，用 `--trace-stages-dir` 定位破坏阶段或按 `agent_guidance` 微调文案/配色，结构不合直接 `swap-slide` 换页。
7. **诚实交付**：交付可编辑 `.pptx` 与预览图，如实标明 `verification_status`（`visual_verified` | `needs_visual_review` | `unverified_visual`）及任何 `chart_editability_degraded` 提示。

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
  --scenes cover,pain_points,process_workflow,comparison_table,closing \
  --scene-requirements '[{"scene":"process_workflow","relation":"sequential_flow","min_items":4,"needs_chart":false}]' \
  --chapters "章节一,章节二,章节三" \
  -o path/to/assembled.pptx \
  --contract path/to/contract.json
```
Use `--scene-requirements` (JSON string or file path) whenever a slide has specific structural constraints (`min_items`, `max_items`, `relation`: `"sequential_flow"` | `"cyclic_loop"` | `"comparison_matrix"` | `"causal_split"`, `needs_chart: true/false`, `has_real_data: true/false`, `min_pics`, `max_pics`) so a 4-step workflow never lands on a 3-node loop and data-free topics never force fake charts.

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
Studio is a live preview of the current Agent’s work. Keep generation automatic and report your own real actions with a consistent client name in `--actor` (MCP `actor`). Use the same session ID throughout. Never ask the viewer to advance, confirm a step, or choose another Agent.

When generating a new deck for a linked Studio session, send the selected template pages and meaningful intermediate PPTX snapshots via `openppt studio-push --session ID --actor NAME --pptx FILE --recipe RECIPE.json` or `openppt_studio_push_state`. Set the intermediate recipe’s top-level `studio_preview` to `true`, preserving the topic and actual `slides[].slide_ref` values. After each push, report the page and action using `studio-progress` so the preview follows the work. Avoid placeholder snapshots if source material is private. Never replace an existing user draft for a preview. Push the validated final file with the same recipe and `studio_preview` explicitly set to `false` to release the download. For a file-only client, deliver the completed PPTX directly.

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
3. Use `openppt component list --category chart_3d`, `openppt component list --category chart_2d`, `openppt component list --category visual_card`, and `openppt component list --category craft_motif` to choose among 9 pure 3D charts, 6 publication-grade 2D charts, 4 adaptive visual cards, and real template-distilled OOXML Craft Motifs. Save choices in `component_bindings` or map directly to `pics`, `charts`, and `craft_motifs` in `rewrite_spec.json`.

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
- **`sync_groups`**: Repeating cross-slide navigation tabs or small running chrome (`font_pt <= 13.5`; body `page_header` titles are never merged). Pass `"contract": "path/to/contract.json"` and `"sync_groups": {"sync_01": "01 核心痛点", ...}` so nav tabs update together cleanly.
- **`slide_scenes[]`** lists the chosen `target_scene` and donor source for each slide.
- **`slides[].slots[]`**: Every slot carries `slot_id`, `box_pt`, `free_right_pt`, `free_bottom_pt`, optional `companion_pics`, `role_hint` (`chapter_pill`, `slide_title`, `card_title`, `card_body`, `kpi_value`, etc.), `semantic_role`, `single_char`, `budget_u`, `max_pt`, `fonts`, `has_grad_fill`, `preserve_style_recommended`, optional `paired_unit_slot` / `split_unit_runs`, and original `text`. Pass a plain string when donor geometry fits, or pass a layout-adapted object `{"t": "...", "dw": 90, "dy": 12, "sz": 18, "font_ea": "优设标题黑", "algn": "l", "line_pct": 132}` (or `"box_pt": [x, y, w, h]`, group-scale aware) whenever content length or item count changes. Keep donor gradients by avoiding `"col"` overrides on `has_grad_fill: true` unless contrast fails.
- **`slides[].char_clusters[]` & `kv_pairs[]`**: `char_clusters` groups split single-char display boxes; fill every box with a cohesive N-char abbreviation or hide trailing boxes via `hide_slots` (never slice a brand word mid-name). `kv_pairs` marks adjacent cover/closing metadata labels and values.
- **`slides[].charts[]`**: Native `<c:chart>` elements backed by real `.xlsx` data. If `is_decorative: true` (or on `toc` / `cover` slides), do **NOT** overwrite with business data (omit or add chart index to `hide_charts`). For data charts, rewrite BOTH categories and series values, keeping length synchronized and preserving real `0` values, with any of the **9 pure 3D volumetric chart types** (`"auto"` resolves to `"cylinder_3d"`), plus `"unit"`, `"peak_callout"`, `"show_pedestal"`, `"show_trend_arrow"`, `"colors"`, and `"num_fmt"`.
- **`slides[].tables[]` & `table_overlay_hints[]`**: Native `<a:tbl>` matrices. Use `"tables": {"0": {"cells": [[...]], "trim_rows": 5}}` to trim surplus donor rows and prevent table overflow. Check `table_overlay_hints`: if text slots overlap a table (`overlapping_slots`), update them consistently OR put them in `hide_slots` if redundant!
- **`slides[].replaceable_pics[]`, `slide_bg_media`, `suspect_donor_overlays[]` & `visual_prompts[]`**: Images are tagged by `role`:
  - `content_photo` and `cutout_subject_photo`: Opaque donor photos, logos, banners, or extracted subject cutouts (`is_donor_subject_risk: true`). Every required picture slot MUST be replaced via `"component"` / `"src"`, displaced via `"craft_motifs"` in a free picture zone, or explicitly listed in `"hide_pics"`. When `sanitize_donor_residue` is active (default when `keep_branding` is false), unreplaced `cutout_subject_photo` shapes, photographic lower/edge band textures (`domain_edge_band_bg`), and mismatched `domain_scene_bg` photographic backdrops are automatically neutralized.
  - **Adaptive Declarative Visual Cards (`visual_card`)**: `ui_dashboard`, `arch_blueprint`, `workflow_loop`, `metric_spotlight` adapt automatically across `cyber_3d`, `clean_saas`, `warm_consumer`, and `academic_editorial` worlds (stripping neon glow and dark grids on light SaaS / consumer / scientific slides).
  - **Real Template-Distilled OOXML Craft Motifs (`slides[].craft_motifs[]`)**: Never slap synthetic flat boxes onto existing designer cards or footer ribbons (`slides[].native_diagrams` is rejected). When replacing an isolated non-overlapping picture zone with editable multi-card vector geometry, pass `{"motif_id": "flagship_3d_bento_cards_...", "box_pt": [x, y, w, h], "replace_pic_idxs": [0], "items": [{"badge": "01", "title": "...", "body": "..."}]}` to instantiate real designer `<p:grpSp>` components distilled from the template bank (validated against overlap with active template slots).
  - Real App/Web UI screenshots: pass `"kind": "ui_screenshot"` inside `"pics"` (`{"src": "app_screen.png", "kind": "ui_screenshot"}`) or pass `data:image/png;base64,...` data URIs.
  - `visual_prompts`: Context-driven visual briefs derived from local surrounding slide text and project archetype (`software_saas`, `consumer_hardware`, `industrial_deeptech`, `scientific_research`).
  - `lighting_overlay` / `decor_or_icon` / abstract `backdrop_photo`: Keep untouched so genuine stage glow beams and vector chrome stay sharp.

### Exact `rewrite_spec.json` Format
Copy `contract["font_profile"]` directly into `"font_profile"` (it provides multi-tier fonts: `display_ea`, `hero_brush_ea`, `heading_ea`, `body_bold_ea`, `body_ea`, `body_latin`). Pass plain strings for slots whose geometry already fits, or pass `{ "t": "...", "dw": ..., "dy": ..., "sz": ..., "font_ea": ... }` / `"box_pt"` when adapting layout and hierarchy, and declare visual components via `"component"` + `"props"` in `"pics"`:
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

### Closed-Loop Validate, Rewrite, Render & Inspect
```bash
openppt component list --category visual_card
openppt validate-spec path/to/rewrite_spec.json --contract path/to/contract.json --in-place
openppt rewrite path/to/assembled.pptx --spec path/to/rewrite_spec.json --contract path/to/contract.json -o path/to/final.pptx
openppt render path/to/final.pptx -o path/to/render_dir
openppt audit path/to/final.pptx --rendered-dir path/to/render_dir
```
1. Inspect `validate-spec` output (`agent_guidance` and `warnings` such as `small_slot_dense_component`, `slide_density_high`, `low_contrast_col`) and fix before rewriting.
2. Inspect `rewrite` output: `"audit": {"hard_issues": 0, "leak_count": 0, "middle_dots": 0, "visual_issues": 0}` and verify `chart_editability_degraded` is empty (broken donor `.xlsx` workbooks are rebuilt from XML caches first). Unused donor `.fntdata` fonts are pruned by default (`strip_embedded_fonts: "unused"` while keeping active fonts; pass `"keep_embedded_fonts": true` to retain all).
3. Run `openppt render` serially on Windows to generate `overview_grid.png` + per-slide PNGs. Inspect `overview_grid.png` first and zoom into any problem slide; in text-only environments without image vision, inspect `agent_guidance` + `visual_audit` and report `needs_visual_review` / `unverified_visual` explicitly instead of claiming `visual_verified`.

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

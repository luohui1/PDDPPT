# OpenPPT

**OpenPPT** is a dual-mode (**3D Commercial / Competition Flagship** and **Academic Scientific**) native editable `.pptx` assembly and in-place rewriting engine + **AI Agent Skill** (`SKILL.md`).

Instead of drawing toy boxes from scratch, OpenPPT cross-assembles real designer slides in pure OOXML (`openppt assemble`), harmonizes navigation chrome and master backdrops, runs 4-layer HSV recoloring across themes, vectors, charts, and textures (`openppt recolor`), extracts exact geometric and CJK text-width budgets (`contract.json`), and rewrites every text slot, native `.xlsx`-backed `<c:chart>`, `<a:tbl>` matrix, and image strictly in place (`openppt rewrite`).

## Key Capabilities

- **Design DNA & Anti-Homogenization Retrieval (`design_dna.py`)**: Matches product form and audience across distinct visual worlds (`software_saas` -> `clean_saas`, `consumer_hardware` -> `warm_consumer`, `industrial_deeptech` -> `cyber_3d`, `scientific_research` -> reasoned `academic_editorial` without title hashing), removes cache monopoly bias, diversifies selections with MMR, and preserves mature native designer palettes when `color_policy="auto"`.
- **Role-Balanced Recoloring & 15 Native Editable Charts (`chart_3d` + `chart_2d`)**: Supports 9 volumetric 3D flagship charts (`cylinder_3d`, `column_3d`, `bar_3d`, `stacked_column_3d`, `percent_stacked_column_3d`, `cone_3d`, `pyramid_3d`, `pie_3d`, `area_3d`) plus 6 publication-grade 2D statistical/scientific charts (`column_2d`, `bar_2d`, `line_2d`, `stacked_column_2d`, `area_2d`, `doughnut_2d`) with OKLab pairwise series separation, surface neutrality protection against monochrome washes, and embedded `.xlsx` validation.
- **Adaptive Components & 100% Editable Native OOXML Diagrams (`native_diagrams.py`)**: Visual cards (`ui_dashboard`, `arch_blueprint`, `workflow_loop`, `metric_spotlight`) adapt surface contrast across `cyber_3d`, `clean_saas`, `warm_consumer`, and `academic_editorial`, while `native_arch_layers`, `native_process_flow`, `native_kpi_bento`, and `native_versus_matrix` inject native editable shapes and connectors directly into slides.
- **Donor Asset Residue Neutralization & Visual-Truth Auditing**: Detects and cleans unrelated donor cutout photos and photographic road/city/factory backgrounds (`cutout_subject_photo` & `domain_scene_bg`), includes `validate-spec` errors directly inside `hard_issues`, and repairs monochrome chart series or hue-clash contrast failures.
- **Zero-Leak Privacy Sanitization**: Built-in `openppt sanitize` scrubs creator metadata, tracking parts, watermarks, hidden PII runs, and orphan zip parts automatically.

## Zero-Token Public Cloud Vaults

Both cloud template vaults are **100% public** and work out-of-the-box with **zero API tokens** or `.env` configuration (downloaded artifacts are cached locally under `.cache/openppt/` on demand):

- **3D Flagship Vault (ModelScope)**: `KongFU0/pptx-cool-vault-v12` (170 full 3D decks, 3,137 slides, 634 atomic 1-slide capsules, and 24 free commercial fonts)
- **Academic Scientific Vault (Hugging Face + automatic `hf-mirror.com` failover)**: `Luohui1/scientific-pptx-templates` (201 scientific / NSFC / award templates)

## Installation

### Python Engine & CLI

Install directly from GitHub:

```bash
pip install "openppt[vault,render] @ git+https://github.com/luohui1/openppt.git"
```

Or clone and install in editable mode:

```bash
git clone https://github.com/luohui1/openppt.git
cd openppt
pip install -e ".[vault,render]"
```

### AI Agent Skill (`SKILL.md`)

Install with the Skills CLI or clone directly into your global `~/.agents/skills/openppt` folder:

```bash
npx skills add luohui1/openppt
# or manually:
git clone https://github.com/luohui1/openppt.git ~/.agents/skills/openppt
```

## Quick start | Choose a workflow

### Track 1 | One-Step Automatic Mode

Give OpenPPT a topic and use `--style auto` to select layouts and colors. The first command builds an editable scaffold and lists its slots in `contract.json`. Write `rewrite_spec.json` from that contract using the [agent guide](SKILL.md), validate it and review the corrections before rewriting. You can also run `openppt fonts --sync --verify` to install and check the font pack.

```bash
openppt assemble --topic "Optical interconnects" --mode scientific --style auto -o assembled.pptx --contract contract.json
openppt validate-spec rewrite_spec.json --contract contract.json --in-place
openppt rewrite assembled.pptx --spec rewrite_spec.json --contract contract.json -o final.pptx
```

### Track 2 | Full User-Controlled Mode

Run `openppt studio` and open http://127.0.0.1:8788 to browse layouts, arrange the slide outline and edit styling in a three-pane workbench. For a reusable JSON recipe, start with the CLI. Copy the actual `slide_ref` returned by your search into the preview and swap commands. The references below are examples.

```bash
openppt catalog decks --mode flagship_3d
openppt catalog slides --scene market_charts --has-chart --limit 3
openppt catalog svg "ms_cool:D048#p01" -o preview.svg
openppt catalog palettes --mode flagship_3d
openppt catalog fonts
openppt plan --topic "Optical interconnects" --scenes cover,market_charts,closing --candidates 3 -o recipe.json
```

**Agent Interactive Proposal Mode.** When the user requests approval before generation, show the Top-3 layout picks with SVG previews, palette swatches with Hex values and chart or visual card choices. Wait for their selection before composing.

Edit `recipe.json` to record the choices.

- On a slide, set `"pin": true` and copy a `slide_ref` from the catalog or `alternatives`. For automatic selection set `"pin": false`, `"slide_ref": "auto"` and optional `"filters": {"has_chart": true}`.
- At the top level set `"custom_palette": {"primary": "#0F3D7A", "accent": "#0EA5E9"}` or supply one Hex string. Edit `font_profile` fields such as `display_ea`, `body_ea` and `body_latin` using available fonts.
- Choose from 15 native charts (`chart_3d` / `chart_2d`), 4 adaptive visual cards (`visual_card`), and 4 native editable OOXML diagrams (`native_diagram`) via `openppt component list`. Record `component_bindings` per slide and supply verified data or `native_diagrams` specs when rewriting.

```bash
openppt compose recipe.json -o assembled.pptx --contract contract.json
# Optional replacement at a 1-based slide position
openppt swap-slide assembled.pptx --slide 1 --to "ms_cool:D048#p01" -o revised.pptx --contract contract.json
```

`openppt assemble --recipe recipe.json -o assembled.pptx --contract contract.json` also works without `--topic`. Omitting `-o` on `swap-slide` changes the input deck in place. Pass the existing contract to carry colors forward and refresh the slots. Use the latest deck and contract for Track 1's validation and rewrite steps.

### Track 3 | User-Uploaded PPTX Template Processing

Register a local `.pptx` or upload it in Studio through `POST /api/vault/upload`. Registration stores a cleaned copy and returns a deck ID. Use that ID in place of `custom:school` below. Inspection also accepts a local path directly.

```bash
openppt catalog add-template "school template.pptx" --name school --keep-branding
openppt catalog decks --mode custom
openppt inspect custom:school -o original.json --recipe-out school.json
openppt compose school.json -o assembled.pptx --contract contract.json
```

- **Branding.** `keep_branding` defaults to `true` for school or company logos. For third-party cleanup, use `--scrub-branding` at registration and inspection, or disable branding on upload. Inspection records the choice in the contract and recipe and leaves the source file untouched.
- **1:1 rewrite.** Keep the original page order and pins. Use the composed contract to rewrite text and upgrade selected native 2D charts to editable 3D charts with verified categories and values.
- **Hybrid deck.** Keep the template as `anchor_ref` and replace selected references with cloud catalog picks or `local:other.pptx#p02`. Use `style: auto` for automatic theme matching. Flagship mode aligns donor hues to the anchor. Set `custom_palette` for exact brand colors across the deck.

## CLI & Server Interfaces

- `openppt assemble`: Plan and splice cross-deck templates (`--mode flagship_3d | scientific`, with topic-aware multi-color academic palette routing across 6 families), harmonize shell chrome, recolor, and extract `contract.json`
- `openppt component`: Inspect schemas (`list` / `schema`) or render style-adaptive declarative visual cards (`ui_dashboard`, `arch_blueprint`, `workflow_loop`, `metric_spotlight`), 15 native 2D/3D charts, 4 editable native OOXML diagrams (`native_arch_layers`, `native_process_flow`, `native_kpi_bento`, `native_versus_matrix`), and Craft Motifs
- `openppt validate-spec`: Pre-flight validate `rewrite_spec.json` against `contract.json`, auto-scrubbing middle dots, unsafe style overrides, and decorative charts before rewrite (strictly integrated into `rewrite` `hard_issues`)
- `openppt rewrite`: Rewrite text slots, charts (`.xlsx` + XML), tables, native diagrams, visual cards, and photos in place while neutralizing unreplaced donor cutout/background residue
- `openppt sanitize`: Scrub PII, creator properties, watermark tags, and orphaned package parts
- `openppt recolor`: Run 4-layer HSV palette recoloring with surface neutrality and multi-series chart protection on an existing `.pptx`
- `openppt build`: One-shot compiler (`OpenPPTBrief` JSON -> template assembly, with pure-vector offline fallback when `--no-templates` or offline without cache)
- `openppt fonts`: Download (`--sync`), SHA-256 verify + SFNT/FreeType binary audit (`--verify`), and register all 24 free commercial fonts cross-platform (Windows HKCU/GDI, macOS User Fonts, Linux `~/.local/share/fonts` + `fc-cache`)
- `openppt studio-session` / `studio-inbox` / `studio-push` / `studio-reply` (`--sync-studio` on `assemble`/`compose`/`rewrite`/`swap-slide`): Zero-API-key Agent-to-Studio live session bridge
- `openppt audit` / `openppt render` / `openppt schema` / `openppt mcp` / `openppt studio`

The stdio server (`openppt mcp`) exposes 20 tools across catalog/recipe control (`openppt_catalog_search`, `openppt_register_template`, `openppt_inspect_template`, `openppt_plan_recipe`, `openppt_compose_recipe`, `openppt_swap_slide`), generation/auditing, and live Studio session bridge (`openppt_studio_get_session`, `openppt_studio_pull_requests`, `openppt_studio_push_state`, `openppt_studio_complete_request`).

## License

MIT License. See [LICENSE](LICENSE).

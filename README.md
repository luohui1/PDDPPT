# OpenPPT

**OpenPPT** is a dual-mode (**3D Commercial / Competition Flagship** and **Real-Paper Academic Scientific**) native editable `.pptx` assembly and 1-pass in-place rewriting engine + **AI Agent Skill** (`SKILL.md`).

Instead of drawing toy boxes from scratch or destructively recoloring designer templates, OpenPPT browses and cross-assembles real designer templates in pure OOXML (`openppt catalog` + `openppt assemble --style auto`), preserves 100% of native designer palettes and multi-master backgrounds, auto-generates a 1-pass `spec_template.json`, extracts real 300-DPI figures from arXiv / PDF papers (`openppt paper-figs`), runs `u2net` neural foreground subject cutouts on floating 3D hero visuals, and rewrites every text slot, native `.xlsx`-backed 3D/2.5D `<c:chart>`, `<a:tbl>` matrix, and visual layer strictly in place (`openppt rewrite`).

## Key Capabilities

- **Anti-Homogenization & Full Vault Diversity (`openppt catalog`)**: Stratified multi-style candidate browsing + cross-run stem recency cooldown unlocks all 170 flagship templates (9 dark & light 3D color families) and 201 scientific templates (6 academic palettes) without repetitive template lock-in.
- **1-Pass High-Fidelity Rewriting (`spec_template.json`)**: Pre-wires visual reading-order slots, CJK width caps, `sync_groups`, table auto-trim/unmerge/rebalance, and `required_visuals` with `"layer_role"` (`floating_cutout` vs `framed_card` vs `paper_figure`).
- **3-Layer Visual & Neural Cutout Engine**: Automatically strips stacked donor scene photo overlays (`donor_backdrop_overlay`), optically blurs single-layer donor street/photo backdrops in their native palette, and runs `u2net` (`rembg`) neural foreground segmentation + tight auto-zoom on floating 3D hero/pedestal visuals.
- **Real Academic Paper Figure & External Image Sourcing**: `openppt paper-figs <arxiv_id_or_pdf>` extracts 300-DPI cropped paper figures, captions, and benchmark tables; `openppt fetch-images` fetches high-res open-access photography from Wikimedia Commons.
- **22 Native Editable 3D / 2.5D Charts & 5 Sky Overlays**: Includes `cylinder_3d`, `cylinder_target_3d`, `column_3d`, `bar_3d`, `matrix_3d`, `stacked_column_3d`, `percent_stacked_column_3d`, `cone_3d`, `pyramid_3d`, `pie_3d`, `area_3d`, `gauge_half_25d`, `butterfly_25d`, `funnel_25d`, `glow_area_2d`, `combo_column_line`, `waterfall_2d`, `bubble_2d`, `radar_2d`, `doughnut_kpi`, `progress_bar_2d`, and `doughnut_2d` with `ribbon_3d`, `cagr_bridge`, `peak_crown`, `ranking_rail`, and `funnel_steps`.
- **Zero-Leak Privacy Sanitization**: Built-in 7-layer `openppt sanitize` scrubs creator metadata, broken/local `.rels`, repeated corner emblems, competition watermarks, university crests, and orphan zip parts.

## Zero-Token Public Cloud Vaults

Both cloud template vaults are **100% public** and work out-of-the-box with **zero API tokens** (cached locally under `.cache/openppt/` on demand):

- **3D Flagship Vault (ModelScope)**: `KongFU0/pptx-cool-vault-v12` (170 full 3D decks, 3,137 slides, 634 atomic 1-slide capsules, and 24 free commercial fonts)
- **Academic Scientific Vault (Hugging Face + automatic `hf-mirror.com` failover)**: `Luohui1/scientific-pptx-templates` (201 scientific / NSFC / thesis / award templates)

## Installation

### Python Engine & CLI

Install directly from GitHub (includes `PyMuPDF` for `paper-figs` and `rembg` + `onnxruntime` for `u2net` neural subject cutout):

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

## 1-Pass Quick Start

```bash
# Optional once: sync & register all 24 free commercial display/calligraphy fonts
openppt fonts --sync --verify

# (Academic papers only) Extract 300-DPI figures, captions & tables from arXiv ID or PDF
openppt paper-figs 2501.12948 -o paper_figs/

# 1. Browse 10 diverse candidate templates & all 18 scenes (<0.3s)
openppt catalog --topic "Your presentation topic" --mode flagship_3d --top-k 10

# 2. Assemble chosen template in native designer colors & auto-generate spec_template.json
openppt assemble \
  --topic "Your presentation topic" \
  --mode flagship_3d \
  --style auto \
  --anchor-query "<chosen_deck_from_catalog>" \
  --scenes cover,pain_points,tech_architecture,market_charts,comparison_table,closing \
  -o assembled.pptx \
  --contract contract.json \
  --spec-template spec_template.json

# 3. Fill spec_template.json -> rewrite_spec.json and rewrite in 1 pass (hard_issues == 0)
openppt rewrite assembled.pptx --spec rewrite_spec.json --contract contract.json -o final.pptx

# 4. Render 1920x1080 PNG slides & overview_grid.png via PowerPoint COM (sequential)
openppt render final.pptx -o renders/
```

## CLI & Server Interfaces

- `openppt catalog`: Browse stratified, recency-cooled candidate templates and all 18 scene types
- `openppt paper-figs`: Extract 300-DPI cropped figures, captions, and `paper_digest.json` from an arXiv ID, PDF URL, or local `.pdf`
- `openppt fetch-images`: Fetch open-access high-res visuals from Wikimedia Commons (`--dark-stage` supported)
- `openppt assemble`: Splice cross-deck templates (`--mode flagship_3d | scientific`), preserve native colors (`--style auto`), and output `contract.json` + `spec_template.json`
- `openppt rewrite`: Rewrite text slots, 3D/2.5D charts (`.xlsx` + XML), tables, and neural-cutout/layered visuals in place with full delivery audit
- `openppt sanitize` / `openppt recolor` / `openppt build` / `openppt fonts` / `openppt audit` / `openppt render` / `openppt schema` / `openppt mcp`

## License

MIT License. See [LICENSE](LICENSE).

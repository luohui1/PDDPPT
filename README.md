# OpenPPT

**OpenPPT** is a dual-mode (**3D Commercial / Competition Flagship** and **Academic Scientific**) native editable `.pptx` assembly and in-place rewriting engine + **AI Agent Skill** (`SKILL.md`).

Instead of drawing toy boxes from scratch, OpenPPT cross-assembles real designer slides in pure OOXML (`openppt assemble`), harmonizes navigation chrome and master backdrops, runs 4-layer HSV recoloring across themes, vectors, charts, and textures (`openppt recolor`), extracts exact geometric and CJK text-width budgets (`contract.json`), and rewrites every text slot, native `.xlsx`-backed `<c:chart>`, `<a:tbl>` matrix, and image strictly in place (`openppt rewrite`).

## Key Capabilities

- **Cross-Deck OOXML Assembly**: Plan and splice multi-deck templates cleanly across scenes while harmonizing slide masters, nav headers, and palettes.
- **22 Native Editable 2D / 3D / Financial Charts**: Includes `waterfall`, `combo_column_line`, `cylinder_3d`, `column_3d`, `bar_3d`, `stacked_column_3d`, `cone_3d`, `pie_3d`, `area_3d`, `percent_stacked_column`, `smooth_line`, `doughnut`, `radar_marker`, and more, driven by real `.xlsx` workbooks with strict validation (no silent zero-padding or fake fallback values).
- **Domain- and Feature-First Visual Constraints**: Classifies project domains and slot functions to generate domain-appropriate visual prompts, tracks every `content_photo` slot (`replaced`, `hidden`, `omitted`), and wraps `kind="ui_screenshot"` assets inside device frames.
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

## Quick Start

```bash
# Download, SHA-256 verify, extract, register, and audit all 24 free commercial fonts
openppt fonts --sync --verify

# 1. Cross-assemble scaffold and extract slot contract
openppt assemble --topic "Your concise presentation topic" --mode flagship_3d --style neon_blue -o assembled.pptx --contract contract.json

# 2. Rewrite text slots, native charts, tables, and images in place & audit (hard_issues == 0)
openppt rewrite assembled.pptx --spec rewrite_spec.json -o final.pptx --contract contract.json

# 3. Render 1920x1080 PNG slides via PowerPoint COM (sequential)
openppt render final.pptx -o renders/
```

## CLI & Server Interfaces

- `openppt assemble`: Plan and splice cross-deck templates (`--mode flagship_3d | scientific`), harmonize shell chrome, recolor, and extract `contract.json`
- `openppt rewrite`: Rewrite text slots, charts (`.xlsx` + XML), tables, and photos in place with leak, middle-dot, visual-slot, and font verification
- `openppt sanitize`: Scrub PII, creator properties, watermark tags, and orphaned package parts
- `openppt recolor`: Run 4-layer HSV palette recoloring on an existing `.pptx`
- `openppt build`: One-shot compiler (`OpenPPTBrief` JSON -> template assembly, with pure-vector offline fallback when `--no-templates` or offline without cache)
- `openppt fonts`: Download (`--sync`), SHA-256 verify + SFNT/FreeType binary audit (`--verify`), and register all 24 free commercial fonts cross-platform (Windows HKCU/GDI, macOS User Fonts, Linux `~/.local/share/fonts` + `fc-cache`)
- `openppt audit` / `openppt render` / `openppt schema` / `openppt mcp` / `openppt studio`

## License

MIT License. See [LICENSE](LICENSE).

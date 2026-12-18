<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/logo-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/assets/logo-light.png">
  <img alt="PDDPPT Logo" src="docs/assets/logo-light.png" width="380">
</picture>

### Native Editable PowerPoint (`.pptx`) Generation Engine & Skill for AI Agents

[![Python 3.11+](https://img.shields.io/badge/Python-3.11%2B-1E40AF?style=flat&logo=python&logoColor=white)](pyproject.toml)
[![Native OOXML](https://img.shields.io/badge/Format-Native%20Editable%20PPTX-0F766E?style=flat)](#features)
[![3D Charts 22](https://img.shields.io/badge/Native%20Charts-22%203D%2F2.5D-C2410C?style=flat)](#charts)
[![Agent Ready](https://img.shields.io/badge/Interfaces-CLI%20%7C%20Skill%20%7C%20MCP-6D28D9?style=flat)](#agent-skill)
[![Non-Commercial](https://img.shields.io/badge/License-Academic%20%26%20Study%20Only-B91C1C?style=flat)](#license)
[![LINUX DO](https://img.shields.io/badge/Community-LINUX%20DO-0F172A?style=flat)](https://linux.do/)

**[简体中文](README.md)** | **English**

[Gallery](#gallery) |
[Features](#features) |
[Install](#install) |
[Agent Setup](#agent-skill) |
[CLI Usage](#cli) |
[License](#license) |
[Star History](#star-history) |
[Friendly Links](#links)

</div>

---

> **Usage Notice**: The engine source code is open source under the MIT License; associated public template and display font collections are **for personal study and non-commercial academic research only** (see [License & Usage Policy](#license)). Both `pddppt` and `openppt` CLI commands are available after installation.

## Overview

**PDDPPT** enables AI coding and research agents (Claude Code, Codex, Cursor, Gemini, Antigravity, etc.) to produce **well-structured, visually cohesive, 100% native editable `.pptx` presentations** in PowerPoint, Keynote, and WPS — instead of flat toy boxes or uneditable static screenshots.

<a id="features"></a>

## Key Features

- **100% Native Editable Objects**: Every text box, table, and `.xlsx`-backed 3D / 2.5D chart is compiled as standard OOXML so you can edit text, data, and styles directly in PowerPoint.
- **Roadshow & Academic Modes + Custom `.pptx` Support**: Built-in support for 3D pitch decks (`flagship_3d`) and academic seminars (`scientific`), plus non-destructive layout analysis and slide generation from your own local `.pptx` templates (`--template`).
- **Paper Figure Extraction & Subject Cutouts**: Extract 300-DPI figures and captions directly from an `arXiv` ID or local PDF (`paper-figs`), isolate foreground product visuals cleanly onto slides, and optionally place university emblems for academic talks.
- **Native Design Cohesion & Eva Color Tuner**: Preserves single-template visual consistency and designer palettes by default, with an OKLCH perceptual color tuner (`openppt palette`, inspired by `colors.eva.design`) that derives `100..900` scales and chart palettes from any brand hex.
- **Rendered Visual Preview & Single-Slide Swap**: Exports `1920x1080` slide previews and an overview grid for agent visual QA, with instant single-slide layout replacement via `swap-slide`.

---

<a id="gallery"></a>

## Gallery

### 1. 3D Pitch & Roadshow Presentations (`flagship_3d`)

<div align="center">
  <img src="docs/assets/showcase_flagship.jpg" alt="3D Roadshow Presentation Examples" width="100%">
</div>

### 2. Academic Literature Seminars & Defenses (`scientific`)

<div align="center">
  <img src="docs/assets/showcase_academic.jpg" alt="Academic Paper Presentation Examples" width="100%">
</div>

### 3. Native `.xlsx`-Backed 3D & 2.5D Chart Suite

<div align="center">
  <img src="docs/assets/showcase_charts.jpg" alt="22 Native Editable 3D and 2.5D Charts" width="100%">
</div>

---

<a id="install"></a>

## Quick Install

Requires **Python `>= 3.11`** on Windows, macOS, or Linux (preview rendering uses PowerPoint on Windows or LibreOffice on Linux).

```bash
pip install -U "openppt[vault,render] @ git+https://github.com/luohui1/PDDPPT.git"
```

Editable local install:

```bash
git clone https://github.com/luohui1/PDDPPT.git
cd PDDPPT
pip install -e ".[vault,render]"
```

Optional display font sync for local study previews:

```bash
openppt fonts --sync --verify
```

---

<a id="agent-skill"></a>

## AI Agent Setup & Prompts

[`SKILL.md`](SKILL.md) guides agents through outline confirmation, template assembly, chart/figure binding, and rendered visual verification.

### 1. Install Skill

```bash
npx skills add luohui1/PDDPPT
```

Or clone directly into your agent's global skills directory:

```bash
# Codex / Cursor / Antigravity
git clone https://github.com/luohui1/PDDPPT.git ~/.agents/skills/pddppt

# Claude Code
git clone https://github.com/luohui1/PDDPPT.git ~/.claude/skills/pddppt
```

### 2. MCP Server Config (Optional)

```json
{
  "mcpServers": {
    "pddppt": {
      "command": "openppt",
      "args": ["mcp"]
    }
  }
}
```

### 3. Example Prompts

- **Project Pitch / Roadshow**
```text
Use the PDDPPT (openppt) skill to create a native editable PPTX presentation for [YOUR TOPIC OR LOCAL DOC PATH].
Confirm my target slide count (e.g., 14-18 slides) and slide-by-slide outline first, use native Excel-backed charts and comparison tables for key metrics, and inspect the rendered overview preview before delivering.
```

- **arXiv / Local PDF Paper Seminar**
```text
Use the PDDPPT (openppt) skill to build a ~15-slide academic seminar PPTX for [arXiv:2501.12948 or local PDF] (affiliation: [University Name, or "no emblem"]).
Extract original figures and real experimental results from the paper across dedicated sections, and verify layout clarity via rendered previews.
```

- **Use My Own Local `.pptx` Template**
```text
Use the PDDPPT (openppt) skill to inspect my local template [D:/path/to/template.pptx] without modifying the original file, and generate a new PPTX on [2026 R&D Progress & Roadmap]. Show me the available layouts and slide plan first.
```

---

<a id="cli"></a>

## CLI Quick Reference

```bash
# 1. Browse matching template candidates
openppt catalog --topic "Autonomous Inspection Robotics" --mode flagship_3d --top-k 8

# 2. Assemble a unified single-template scaffold and spec template
openppt assemble \
  --topic "Autonomous Inspection Robotics" \
  --mode flagship_3d \
  --anchor-query "<chosen_template>" \
  --scenes cover,toc,section_divider,pain_points,tech_architecture,section_divider,market_charts,comparison_table,closing \
  -o work/assembled.pptx \
  --contract work/contract.json \
  --spec-template work/spec_template.json

# 3. Compile text, native charts, tables, and visuals with rendered QA
openppt rewrite work/assembled.pptx \
  --spec work/rewrite_spec.json \
  --contract work/contract.json \
  --render-dir work/renders \
  -o work/final.pptx
```

| Command | Description |
| :--- | :--- |
| `openppt catalog` | Browse template candidates by topic and mode (`flagship_3d` / `scientific`) |
| `openppt inspect-template` | Analyze a user's local `.pptx` template layouts and render previews |
| `openppt assemble` | Build a unified slide scaffold, `contract.json`, and `spec_template.json` |
| `openppt rewrite` | Write copy, native `.xlsx` charts, tables, and visuals in place |
| `openppt swap-slide` | Replace a single slide's layout in an assembled deck |
| `openppt paper-figs` | Extract 300-DPI figures and captions from an `arXiv` ID or local PDF |
| `openppt fetch-emblem` | Fetch a transparent PNG university or institute emblem |
| `openppt palette` | Generate OKLCH `100..900` PPTX color scales (`colors.eva.design`) from a brand hex |
| `openppt render` / `score` | Render `1920x1080` slide previews / run layout quality checks |

<a id="charts"></a>

Includes **22 native editable chart types** (`cylinder_3d`, `cylinder_target_3d`, `column_3d`, `bar_3d`, `matrix_3d`, `stacked_column_3d`, `cone_3d`, `pyramid_3d`, `pie_3d`, `area_3d`, `gauge_half_25d`, `butterfly_25d`, `funnel_25d`, `combo_column_line`, `waterfall_2d`, `radar_2d`, `doughnut_kpi`, and more), each backed by an embedded `.xlsx` workbook.

---

<a id="license"></a>

## License & Usage Policy

- **Engine Source Code** (`src/`, `tests/`): Open source under the [MIT License](LICENSE).
- **Public Templates & Display Fonts**: Indexed from public collections (`Luohui1/pptx-cool-vault-v13` and `Luohui1/scientific-pptx-templates`), copyright remains with their respective creators — **strictly for personal study, coursework, and non-commercial academic research only (no commercial use, paid services, or paid SaaS bundling)**.
- **User-Provided Local Templates** (`--template`): Processed 100% locally offline with zero uploads. Rights holders requesting index removal may open an issue at [GitHub Issues](https://github.com/luohui1/PDDPPT/issues).

---

<a id="star-history"></a>

## Star History

<div align="center">
  <a href="https://www.star-history.com/#luohui1/PDDPPT&Date">
    <picture>
      <source media="(prefers-color-scheme: dark)" srcset="https://api.star-history.com/svg?repos=luohui1/PDDPPT&type=Date&theme=dark" />
      <source media="(prefers-color-scheme: light)" srcset="https://api.star-history.com/svg?repos=luohui1/PDDPPT&type=Date" />
      <img alt="Star History Chart" src="https://api.star-history.com/svg?repos=luohui1/PDDPPT&type=Date" width="88%" />
    </picture>
  </a>
</div>

---

<a id="links"></a>

## Friendly Links

- **[LINUX DO](https://linux.do/)** — Technology & AI developer community (`https://linux.do/`)

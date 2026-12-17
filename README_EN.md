<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/logo-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/assets/logo-light.png">
  <img alt="PDDPPT Logo" src="docs/assets/logo-light.png" width="390">
</picture>

### Corpus-Distilled Native Editable `.pptx` Assembly, Neural Visual Layering & 1-Pass Rewriting Engine for AI Agents

[![Python 3.11+](https://img.shields.io/badge/Python-3.11%2B-2563EB?style=flat-square&logo=python&logoColor=white)](pyproject.toml)
[![Non-Commercial Only](https://img.shields.io/badge/Usage-Non--Commercial%20Only-DC2626?style=flat-square)](NOTICE.md)
[![Code License](https://img.shields.io/badge/Engine%20Code-MIT%20(Templates%20Restricted)-0D9488?style=flat-square)](LICENSE)
[![Designer Vaults](https://img.shields.io/badge/Designer%20Templates-371%2B%20(Zero%20Token)-7C3AED?style=flat-square)](#charts-and-vaults)
[![Native 3D Charts](https://img.shields.io/badge/Native%20.xlsx%20Charts-22%203D%2F2.5D%20Types-EA580C?style=flat-square)](#charts-and-vaults)
[![Agent Skill & MCP](https://img.shields.io/badge/Agent%20Ready-SKILL.md%20%7C%20CLI%20%7C%20MCP-059669?style=flat-square)](#agent-skill)

**[简体中文](README.md)** | **English**

[Visual Gallery](#gallery) |
[Why PDDPPT](#why-pddppt) |
[Architecture](#architecture) |
[Quick Install](#install) |
[Agent Setup](#agent-skill) |
[1-Pass Workflows](#workflows) |
[Charts & Vaults](#charts-and-vaults) |
[Copyright & Non-Commercial Notice](#license-and-notice)

</div>

---

> [!WARNING]
> **Non-Commercial Use Only**: This repository and all associated cloud PPTX templates, slide capsules, and display fonts are provided **strictly for personal study and non-commercial academic research**. **Commercial use of any kind** (including commercial presentations, sales/client proposals, paid slide-making services, internal corporate use in for-profit entities, template resale/redistribution, or bundling into paid SaaS / APIs / plugins) is **strictly prohibited**. Copyright of third-party template designs remains with their original authors — see [`NOTICE.md`](NOTICE.md) for full terms.

*Note: Installing from `luohui1/PDDPPT` registers both **`pddppt`** and **`openppt`** as equivalent CLI entry points (retaining the internal Python module name `openppt` for backward compatibility).*

## 📖 Overview

Most AI presentation tools either **draw flat toy boxes from scratch** (lacking visual hierarchy), **export static HTML/Markdown snapshots** (uneditable inside PowerPoint), or **destructively recolor templates** (causing white-slide leaks, leftover donor photos, and repetitive blue decks).

**PDDPPT** brings human flagship presentation craft to AI Agents through **real designer template cross-assembly + 100% native color preservation + 3-layer `u2net` neural foreground compositing + in-place OOXML / `.xlsx` rewriting**:

- **Dual Flagship Modes**: Covers both **3D Commercial / Competition Roadshows** (`170` 3D decks, `3,137` slides) and **Real-Paper Academic Seminars & Grant Defenses** (`201` scientific decks + 300-DPI `arXiv`/PDF figure extraction).
- **100% Native Editable in PowerPoint**: Every text frame, `<a:tbl>` matrix, `.xlsx`-backed 3D/2.5D `<c:chart>`, and transparent foreground cutout is a genuine OOXML object ready for instant editing in Microsoft PowerPoint, Keynote, or WPS.
- **1-Pass Agent Ergonomics**: `openppt assemble` automatically emits a pre-wired `spec_template.json` ordered by visual reading position with CJK width budgets and explicit visual `layer_role` tags, enabling any tool-using LLM Agent to deliver publication-grade slides in a single pass.

---

<a id="gallery"></a>

## 🎨 Real PowerPoint COM Gallery

> Every slide below was generated in **1 pass** by an AI Agent using `PDDPPT (openppt)` and rendered directly at `1920x1080` via desktop Microsoft PowerPoint COM without manual touch-ups.

### 1. 3D Commercial & Competition Flagship Line (`--mode flagship_3d`)
Spans **9 dark and light 3D color families** (Cyan-Navy, Emerald Cyber, Crimson-Gold, Black-Gold, Ice-Blue Light 3D, Deep-Space Navy, etc.), automatically strips stacked donor scene overlays, and runs `u2net` neural foreground cutouts so product visuals float cleanly above 3D pedestals:

<div align="center">
  <img src="docs/assets/showcase_flagship.jpg" alt="PDDPPT 3D Flagship Showcase" width="100%">
</div>

### 2. Real-Paper Academic & Scientific Line (`--mode scientific`)
`openppt paper-figs` parses any arXiv ID or local PDF to extract **300-DPI cropped figures, captions, and benchmark metrics**, binds them into 6 academic color systems (NSFC Navy, Crimson Award, Nature Emerald, Slate Minimal, Academic Purple), and strips leftover university crests:

<div align="center">
  <img src="docs/assets/showcase_academic.jpg" alt="PDDPPT Academic Real-Paper Showcase" width="100%">
</div>

### 3. 22 Native `.xlsx`-Backed 3D / 2.5D Charts & Non-Occluding Sky Overlays
Includes **22 native OOXML chart types + 5 sky vector overlays** (CAGR jump bridges, 3D gradient ribbon arrows, peak crown callouts, TOP1 ranking rails, and funnel conversion steps), all backed by live embedded Excel workbooks:

<div align="center">
  <img src="docs/assets/showcase_charts.jpg" alt="PDDPPT 22 Native Editable 3D and 2.5D Charts" width="100%">
</div>

---

<a id="why-pddppt"></a>

## ✨ Why PDDPPT?

| Dimension | Scratch-LLM Box Builders | Markdown / HTML Slides | Closed SaaS Generators | **PDDPPT (`openppt`)** |
| :--- | :--- | :--- | :--- | :--- |
| **Visual Craft Ceiling** | Flat rectangles & basic shapes | Web-like layout, weak stage depth | Small fixed set of web skins | **371+ real designer competition & scientific decks spliced in pure OOXML** |
| **Native `.pptx` Editability** | Fragmented shapes, no master hierarchy | Uneditable after PDF/PNG export | Locked layouts or rasterized charts | **100% native text runs, `<a:tbl>` tables & embedded `.xlsx` 3D charts** |
| **Visual Layering & Cutouts** | Opaque square images block 3D stages | Flat rectangular embeds only | Leaks donor cars/streets/logos | **3-layer backdrop separation + `u2net` neural cutouts + optical bokeh blur** |
| **Anti-Homogenization** | Converges to repetitive blue boxes | Static CSS themes | Frequent template collisions | **Stratified `catalog` across 9+6 color families + cross-run recency cooldown** |
| **Real Paper Figure Pipeline** | Hallucinates fake diagrams & numbers | Manual screenshot copy-paste | Cannot parse PDF figures | **`paper-figs` extracts 300-DPI arXiv/PDF figures, captions & tables** |
| **Privacy & Donor Hygiene** | N/A | N/A | Often leaks school crests & watermarks | **7-layer `sanitize` strips crests, corner logos, broken `.rels` & PII** |
| **Openness & Token Cost** | Tied to proprietary LLM APIs | Frontend coding required | Pay-per-deck cloud upload | **Open Source (Non-Commercial) / Zero-Token vaults / Runs locally with any Agent** |

---

<a id="architecture"></a>

## 🏗️ Architecture & 1-Pass Pipeline

```mermaid
flowchart LR
    A["Input: Topic / arXiv ID / Local PDF"] --> B["Discovery & Assets: catalog + paper-figs / fetch-images"]
    B --> C["Pure-OOXML Cross-Deck Assembler: assemble --style auto"]
    C --> D["1-Pass Contract: contract.json + spec_template.json"]
    D --> E["Agent Authoring: Slot Copy + Real Metrics + Visual Paths"]
    E --> F["In-Place Compiler: u2net Neural Cutout + .xlsx 3D Charts + Auto-Tables"]
    F --> G["7-Layer Privacy Sanitizer & Delivery Audit: rewrite & sanitize"]
    G --> H["Deliverable: 100% Native Editable .pptx + 1080p Overview Grid"]
```

---

<a id="install"></a>

## 🚀 Quick Installation

### Prerequisites
- **Python**: `>= 3.11`
- **OS Support**:
  - **Windows / macOS / Linux**: Full pure-Python OOXML assembly, cloud vault caching, `paper-figs` PDF extraction, `u2net` neural subject cutout, `.xlsx` 3D chart compilation, in-place rewriting, and 7-layer sanitization (**no Microsoft Office installation required**).
  - **Slide Rendering (`openppt render`)**: Uses native PowerPoint COM on Windows for pixel-accurate `1920x1080` PNGs + `overview_grid.png`, with LibreOffice + PyMuPDF fallback on Linux.

### Option 1: Install Directly from GitHub (Recommended)

Installs the core engine together with cloud vault downloaders (`vault`), 300-DPI PDF extraction (`PyMuPDF`), and `u2net` neural foreground cutout (`rembg` + `onnxruntime`):

```bash
pip install -U "openppt[vault,render] @ git+https://github.com/luohui1/PDDPPT.git"
```

### Option 2: Editable Source Clone

```bash
git clone https://github.com/luohui1/PDDPPT.git
cd PDDPPT
pip install -e ".[vault,render]"
```

### Optional One-Time Font Pack Sync (24 Display & Calligraphy Fonts for Personal Study)

```bash
openppt fonts --sync --verify
```

---

<a id="agent-skill"></a>

## 🤖 AI Agent Skill & MCP Integration

The repository root includes [`SKILL.md`](SKILL.md), engineered for 1-pass high-craft output across Claude Code, Codex, Cursor, Windsurf, Cline, Gemini CLI, and Antigravity.

### 1. Install the Agent Skill

```bash
npx skills add luohui1/PDDPPT
```

Or clone directly into your agent's global skills folder:

```bash
# Codex / Cursor / Antigravity global skills path
git clone https://github.com/luohui1/PDDPPT.git ~/.agents/skills/pddppt

# Claude Code skills path
git clone https://github.com/luohui1/PDDPPT.git ~/.claude/skills/pddppt
```

### 2. Run as an MCP Server (`openppt mcp`)

Add the stdio server to your MCP client config to expose `openppt_assemble`, `openppt_rewrite`, `openppt_build`, `openppt_render`, `openppt_audit`, `openppt_recolor`, `openppt_sanitize`, `openppt_fonts`, and `openppt_schema`:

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

---

<a id="workflows"></a>

## ⚡ 1-Pass CLI Workflows

### Workflow A: 3D Commercial / Competition Flagship Deck (`flagship_3d`)

```bash
# 1. Browse 10 stratified, non-repeating candidate templates & all 18 scenes (< 0.3s)
openppt catalog \
  --topic "20-DoF Visuotactile Bionic Dexterous Hand Assembly Platform" \
  --mode flagship_3d \
  --top-k 10

# 2. Assemble chosen template in native designer colors (--style auto) & emit spec_template.json
openppt assemble \
  --topic "20-DoF Visuotactile Bionic Dexterous Hand Assembly Platform" \
  --mode flagship_3d \
  --style auto \
  --anchor-query "11-畅行有方" \
  --scenes cover,pain_points,tech_architecture,market_charts,comparison_table,business_model,closing \
  -o work/assembled.pptx \
  --contract work/contract.json \
  --spec-template work/spec_template.json

# 3. Populate role-annotated spec_template.json -> rewrite_spec.json, compile, and run rendered visual QA
openppt rewrite work/assembled.pptx \
  --spec work/rewrite_spec.json \
  --contract work/contract.json \
  --render-dir work/renders/ \
  -o work/final_roadshow.pptx

# 4. Closed-loop Visual QA: inspect work/renders/overview_grid.png; hot-swap any flawed slide in 1 second:
openppt swap-slide work/assembled.pptx --contract work/contract.json --slide 5 --scene comparison_table --spec-template work/spec_template.json
```

### Workflow B: Real arXiv / Local PDF Academic Paper Seminar & University Emblem (`scientific`)

```bash
# 1. Extract 300-DPI cropped figures, captions & paper_digest.json from arXiv ID or local PDF
openppt paper-figs 2501.12948 -o work/paper_figs/

# (Optional) Auto-fetch an official transparent RGBA university/institute emblem when requested by user
openppt fetch-emblem "Tsinghua University" -o work/emblem.png

# 2. Browse diverse scientific templates across 6 academic color palettes
openppt catalog \
  --topic "DeepSeek-R1: Incentivizing Reasoning Capability in LLMs via Reinforcement Learning" \
  --mode scientific \
  --top-k 8

# 3. Assemble scientific scaffold & role-annotated spec_template.json
openppt assemble \
  --topic "DeepSeek-R1 Paper Seminar" \
  --mode scientific \
  --style auto \
  --anchor-query "红色-无校徽版-组会文献汇报" \
  --scenes cover,toc,pain_points,method_pipeline,experiment_validation,paper_overview,core_advantages,closing \
  -o work/paper_assembled.pptx \
  --contract work/paper_contract.json \
  --spec-template work/paper_spec_template.json

# 4. Bind extracted paper_figs/fig_*.png & real paper metrics, stamp school emblem (or omit --emblem for crest-free deck)
openppt rewrite work/paper_assembled.pptx \
  --spec work/paper_rewrite_spec.json \
  --contract work/paper_contract.json \
  --emblem work/emblem.png \
  --render-dir work/paper_renders/ \
  -o work/DeepSeek_R1_Seminar.pptx
```

### Workflow C: User-Provided Custom `.pptx` Template Deconstruction & Assembly (Non-Destructive)

Deconstruct any enterprise or personal `.pptx` template without manual scripting — automatically quarantines vendor/copyright/icon-dump slides, merges split single-character cover calligraphy boxes, and preserves your template's native logos and master styles:

```bash
# 1. Deconstruct user's .pptx template into intro.md, template_profile.json & rendered overview_grid.png
openppt inspect-template my_company_template.pptx -o work/tpl_profile/ --render

# 2. Assemble non-destructively by slide numbers (reusing favorite layouts like 4,4 is supported!) or by --scenes
openppt assemble \
  --template my_company_template.pptx \
  --topic "2026 Annual Product Strategy" \
  --slides 1,2,4,4,7,9,12 \
  -o work/custom_assembled.pptx \
  --contract work/custom_contract.json \
  --spec-template work/custom_spec_template.json

# 3. Rewrite in place and render 1080p visual QA grid
openppt rewrite work/custom_assembled.pptx \
  --spec work/custom_rewrite_spec.json \
  --contract work/custom_contract.json \
  --render-dir work/custom_renders/ \
  -o work/2026_Strategy_Final.pptx
```

---

<a id="charts-and-vaults"></a>

## 📊 22 Native Editable 3D / 2.5D Charts

| Tier | Supported `chart_type` Identifiers | Typical Analytical Use Cases |
| :--- | :--- | :--- |
| **11 Pure 3D Volumetric Charts** | `cylinder_3d` / `cylinder_target_3d` / `column_3d` / `bar_3d` / `matrix_3d` / `stacked_column_3d` / `percent_stacked_column_3d` / `cone_3d` / `pyramid_3d` / `pie_3d` / `area_3d` | Revenue growth, target-vs-actual glass sleeves, generational leaps, 3D X-Y-Z matrices, market share |
| **8 2.5D Illuminated Charts** | `gauge_half_25d` / `butterfly_25d` / `funnel_25d` / `glow_area_2d` / `combo_column_line` / `waterfall_2d` / `bubble_2d` / `radar_2d` | SLA health gauges, head-to-head butterfly PK, conversion funnels, dual-axis growth, cost-reduction waterfalls, 5-axis radar |
| **3 Curated High-Density Charts** | `doughnut_kpi` / `progress_bar_2d` / `doughnut_2d` | Net-dollar-retention ring KPIs, benchmark pass-rate rails, corpus distribution |
| **5 Non-Occluding Sky Overlays (`sky_overlay`)** | `ribbon_3d` / `cagr_bridge` / `peak_crown` / `ranking_rail` / `funnel_steps` | Floating 3D gradient trend arrows, CAGR jump bridges, peak crown badges, TOP1 gold rails |

---

## ☁️ Zero-Token Public Cloud Vaults & Font Pack (Non-Commercial Research Only)

Both cloud template vaults are publicly accessible and cached on demand under `.cache/openppt/` with **zero API keys required (strictly restricted to personal study and non-commercial academic research)**:

- **3D Flagship Vault (ModelScope)**: `KongFU0/pptx-cool-vault-v12` — `170` full 3D competition/roadshow templates (`3,137` slides), `634` single-slide capsules, and `24` display/calligraphy fonts.
- **Academic Scientific Vault (Hugging Face + automatic `hf-mirror.com` failover)**: `Luohui1/scientific-pptx-templates` — `201` scientific, NSFC grant, literature seminar, and thesis defense templates.

---

<a id="license-and-notice"></a>

## ⚠️ Copyright & Non-Commercial License Notice

- **No Ownership of Third-Party Templates**: This repository does **not** hold copyright or commercial licensing rights to third-party PPTX template visual designs. Copyright remains with the original template authors.
- **Strictly Prohibited Commercial Use & Redistribution**: All cloud-indexed templates and assets are **for personal study and non-commercial academic research only**. Any commercial use, paid service delivery, corporate commercial use, resale, secondary redistribution, or paid SaaS/API bundling is strictly prohibited. For commercial workflows, use only your own legally licensed custom `.pptx` templates via `--template`.
- **Code vs. Assets**: Original Python engine code and CLI scripts in this repository are released under the MIT License ([`LICENSE`](LICENSE), code only), while all template assets are governed by [`NOTICE.md`](NOTICE.md).

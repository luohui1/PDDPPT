<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/logo-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/assets/logo-light.png">
  <img alt="PDDPPT Logo" src="docs/assets/logo-light.png" width="390">
</picture>

### Corpus-Distilled Native Editable `.pptx` Assembly, Neural Visual Layering & 1-Pass Rewriting Engine for AI Agents

[![Python 3.11+](https://img.shields.io/badge/Python-3.11%2B-1E40AF?style=flat&logo=python&logoColor=white)](pyproject.toml)
[![Templates 371+](https://img.shields.io/badge/Templates-371%2B-6D28D9?style=flat)](#charts-and-vaults)
[![3D Charts 22](https://img.shields.io/badge/3D%2F2.5D%20Charts-22-C2410C?style=flat)](#charts-and-vaults)
[![Agent Ready](https://img.shields.io/badge/Interfaces-CLI%20%7C%20Skill%20%7C%20MCP-0F766E?style=flat)](#agent-skill)
[![Non-Commercial](https://img.shields.io/badge/Usage-Academic%20%26%20Study%20Only-B91C1C?style=flat)](#copyright-policy)

**[简体中文](README.md)** | **English**

[Gallery](#gallery) |
[Why PDDPPT](#why-pddppt) |
[Architecture](#architecture) |
[Install](#install) |
[Agent Setup](#agent-skill) |
[Workflows](#workflows) |
[Charts & Vaults](#charts-and-vaults) |
[Usage Policy](#copyright-policy) |
[Star History](#star-history)

</div>

---

> **Usage Notice**: The core OOXML & 3D chart engine is open source, while all cloud-indexed templates and display fonts are **restricted strictly to personal study and non-commercial academic research — commercial use is prohibited** (see [Tiered License & Usage Policy](#copyright-policy)). Both `pddppt` and `openppt` CLI commands are registered upon installation.

## 📖 Overview

Most AI presentation tools either **draw flat toy boxes from scratch** (lacking visual hierarchy), **export static HTML/Markdown snapshots** (uneditable inside PowerPoint), or **destructively recolor templates** (causing white-slide leaks, leftover donor photos, and repetitive blue decks).

**PDDPPT** brings human flagship presentation craft to AI Agents through **real designer template cross-assembly + 100% native color preservation + 3-layer `u2net` neural foreground compositing + in-place OOXML / `.xlsx` rewriting**:

- **Dual Flagship Modes**: Covers both **3D Commercial / Competition Roadshows** (`170` 3D decks, `3,137` slides) and **Real-Paper Academic Seminars & Grant Defenses** (`201` scientific decks + 300-DPI `arXiv`/PDF figure extraction).
- **100% Native Editable in PowerPoint**: Every text frame, `<a:tbl>` matrix, `.xlsx`-backed 3D/2.5D `<c:chart>`, and transparent foreground cutout is a genuine OOXML object ready for instant editing in Microsoft PowerPoint, Keynote, or WPS.
- **Contract-Driven Compilation & Closed-Loop Visual QA**: `openppt assemble` emits a pre-wired `spec_template.json` ordered by visual reading position with CJK width budgets, sibling component groups, and visual `layer_role` tags; paired with `rewrite --render-dir` visual inspection and 1-second `swap-slide` hot-swaps, tool- and vision-capable LLM Agents deliver reliable slides without manual XML guesswork.

---

<a id="gallery"></a>

## 🎨 Real PowerPoint COM Gallery

> Every slide below was compiled by an AI Agent using `PDDPPT (openppt)` with rendered visual QA and exported directly at `1920x1080` via desktop Microsoft PowerPoint COM without manual touch-ups.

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
| **Privacy & Donor Hygiene** | N/A | N/A | Often leaks school crests & watermarks | **7-layer `sanitize` (metadata, text, corner logos/crests) + rendered visual QA** |
| **Openness & Licensing** | Tied to proprietary LLM APIs | Frontend coding required | Pay-per-deck cloud upload | **MIT Engine Source (Cloud Templates Non-Commercial) / Zero-Token local CLI** |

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
pip install -U --force-reinstall "openppt[vault,render] @ git+https://github.com/luohui1/PDDPPT.git"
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

### 3. Copy-Paste Agent Prompt Templates

Click the top-right copy button on any block below, replace `[...]` with your topic or file path, and send it straight to Claude Code, Codex, Cursor, or Antigravity:

- **1) Zero-Config First-Time Bootstrap (Auto-Install Skill + Plan Page Count & Outline First)**

```text
Please install and load the presentation skill from https://github.com/luohui1/PDDPPT (pip install "openppt[vault,render]" and read SKILL.md in full).
I want to create a 100% native editable PowerPoint (.pptx) deck for: [INSERT YOUR TOPIC OR LOCAL .md / .docx / .pdf PATH].
1. First ask me for my preferred slide count tier (e.g., 12-16 slides standard or 18-24 slides full defense) and propose a slide-by-slide chapter & scene outline before assembling;
2. Browse stratified template families via catalog and preserve the designer's native palette (--style auto), compiling real metrics into embedded-.xlsx 3D/2.5D charts and native OOXML tables;
3. Render the 1080p overview_grid.png and visually inspect every slide — hot-swap any sparse, overcrowded, or mismatched slide via swap-slide before delivering the final .pptx.
```

- **2) 3D Hard-Tech / Startup Pitch & Competition Roadshow (14-20 Slides Full Deck)**

```text
Use the PDDPPT (openppt) skill to build a [15]-slide (or confirm the slide count and slide-by-slide outline with me first) 3D flagship pitch deck for "[NeuroGuide — Flexible Magnetic-Navigation Bronchoscopic Surgical Robot]".
Requirements:
1. Plan a well-paced multi-chapter structure (including section dividers, pain points, system architecture, workflow, clinical benchmarks, competitor matrix, business model, IP & team) with one focused idea per slide rather than cramming everything into 7-8 slides;
2. Select a non-repeating 3D template via catalog (--style auto) and place transparent foreground product cutouts over the 3D glowing pedestals;
3. Use native .xlsx-backed 3D volumetric charts and comparison tables for quantitative validation;
4. Render overview_grid.png for closed-loop visual QA and deliver both the editable .pptx and preview grid.
```

- **3) Real `arXiv` / Local PDF Academic Seminar & Grant Defense (14-18 Slides + 300-DPI Figures + Crest)**

```text
Use the PDDPPT (openppt) skill to create a [15]-slide academic seminar presentation for paper [arXiv:2501.12948 (or local .pdf path)] (propose the slide-by-slide outline for my confirmation first, or expand automatically across all paper sections).
Presenter affiliation: [Tsinghua University (or "none" for a clean crest-free deck)].
Requirements:
1. Extract 300-DPI original paper architecture diagrams, curves, and captions via paper-figs, and fetch our official transparent university emblem via fetch-emblem (while stripping all leftover donor school logos);
2. Select a clean academic master from catalog --mode scientific and dedicate separate slides to motivation, method pipeline, core algorithms, main benchmark tables, and ablation studies without fabricating numbers;
3. Render 1080p previews to verify visual balance, monotonic section numbering, and readability before delivering the final editable .pptx.
```

- **4) Deconstruct & Reuse My Own Local `.pptx` Template (100% Non-Destructive)**

```text
Use the PDDPPT (openppt) skill to deconstruct my local template "[D:/templates/my_organization_template.pptx]" without modifying the original file, and build a new presentation on "[2026 Core R&D Milestones & Product Roadmap]".
Requirements:
1. Run inspect-template (skipping vendor promo / copyright / icon-dump pages), show me the available layout inventory, and confirm my target slide count (e.g., 12-18 slides) and slide-by-slide layout plan first;
2. Preserve my template's native logos and master palette, reuse strong content layouts across slides as needed, and automatically merge split single-character cover title boxes;
3. Rewrite in place and render overview_grid.png for final visual QA before delivering the finished .pptx.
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
  --scenes cover,toc,market_overview,pain_points,section_divider,tech_architecture,process_workflow,core_advantages,section_divider,experimental_results,comparison_table,market_charts,business_model,closing \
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
  --scenes cover,toc,section_divider,pain_points,paper_overview,section_divider,method_pipeline,tech_architecture,core_advantages,section_divider,experiment_validation,ablation_study,comparison_table,timeline_roadmap,closing \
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
  --slides 1,2,3,4,4,6,7,8,9,11,12,14,16 \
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

- **3D Flagship Vault (Hugging Face + `hf-mirror.com` + ModelScope fallback)**: `Luohui1/pptx-cool-vault-v13` (fallback `KongFU0/pptx-cool-vault-v13`) — `170` full 3D competition/roadshow templates (`3,137` slides), `634` single-slide capsules, and `24` display/calligraphy fonts.
- **Academic Scientific Vault (Hugging Face + automatic `hf-mirror.com` failover)**: `Luohui1/scientific-pptx-templates` — `201` scientific, NSFC grant, literature seminar, and thesis defense templates.

---

<a id="copyright-policy"></a>

## 📜 Tiered License & Non-Commercial Usage Policy

| Scope | Ownership | Permitted Use | Restrictions |
| :--- | :--- | :--- | :--- |
| **Original Engine Source & Schema** (`src/` / `tests/`) | PDDPPT Contributors ([LICENSE](LICENSE) Part A) | Personal study, academic research, and local code modification | Preserve copyright & license notice |
| **Cloud-Indexed Templates & Display Fonts** (`371+` decks) | Original designers & font rights holders ([LICENSE](LICENSE) Part B) | **Personal study, coursework, university seminars & non-profit research only** | **Strictly no commercial use**, paid services, resale, redistribution, or paid SaaS / API bundling |
| **User-Owned Local Templates** (`--template`) | User or user's organization | Governed by the user's own template license | Deconstructed 100% locally offline; zero upload |

> Rights holders wishing to remove any public index reference may open an issue at [GitHub Issues](https://github.com/luohui1/PDDPPT/issues) for prompt removal.

---

<a id="star-history"></a>

## ⭐ Star History

<div align="center">
  <a href="https://www.star-history.com/#luohui1/PDDPPT&Date">
    <picture>
      <source media="(prefers-color-scheme: dark)" srcset="https://api.star-history.com/svg?repos=luohui1/PDDPPT&type=Date&theme=dark" />
      <source media="(prefers-color-scheme: light)" srcset="https://api.star-history.com/svg?repos=luohui1/PDDPPT&type=Date" />
      <img alt="Star History Chart" src="https://api.star-history.com/svg?repos=luohui1/PDDPPT&type=Date" width="88%" />
    </picture>
  </a>
</div>

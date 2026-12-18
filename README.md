<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/logo-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/assets/logo-light.png">
  <img alt="PDDPPT Logo" src="docs/assets/logo-light.png" width="380">
</picture>

### 面向 AI Agent 的原生可编辑 PowerPoint (`.pptx`) 生成引擎与技能工具

[![Python 3.11+](https://img.shields.io/badge/Python-3.11%2B-1E40AF?style=flat&logo=python&logoColor=white)](pyproject.toml)
[![Native OOXML](https://img.shields.io/badge/格式-原生可编辑%20PPTX-0F766E?style=flat)](#features)
[![3D Charts 22](https://img.shields.io/badge/原生图表-22%20款%203D%2F2.5D-C2410C?style=flat)](#charts)
[![Agent Ready](https://img.shields.io/badge/接入-CLI%20%7C%20Skill%20%7C%20MCP-6D28D9?style=flat)](#agent-skill)
[![Non-Commercial](https://img.shields.io/badge/许可-仅限学习科研%20(非商用)-B91C1C?style=flat)](#license)
[![LINUX DO](https://img.shields.io/badge/友链-LINUX%20DO-0F172A?style=flat)](https://linux.do/)

**简体中文** | **[English](README_EN.md)**

[效果展示](#gallery) |
[核心特性](#features) |
[快速安装](#install) |
[Agent 接入](#agent-skill) |
[CLI 用法](#cli) |
[使用说明](#license) |
[Star History](#star-history) |
[友情链接](#links)

</div>

---

> **使用说明**：本项目引擎代码采用 MIT 协议开源；关联的公开学习模板与字体资源**仅限个人学习与非营利学术科研交流，请勿用于商业用途**（详见文末[许可说明](#license)）。安装后可使用 `pddppt` 或 `openppt` 命令。

## 简介

**PDDPPT** 让 Claude Code、Codex、Cursor、Gemini、Antigravity 等 AI 助手能够直接生成**版式完整、配色协调、在 PowerPoint / WPS 中 100% 原生可编辑**的 `.pptx` 演示文稿，告别简陋的纯色方框拼凑与无法修改的静态截图。

<a id="features"></a>

## 核心特性

- **原生对象可编辑**：输出的文本框、数据表格、内嵌 `.xlsx` 工作簿的 22 款 3D / 2.5D 图表均为标准 OOXML 对象，打开即可二次编辑。
- **路演与学术双场景 + 自有模板解析**：覆盖立体路演汇报（`flagship_3d`）与学术组会 / 答辩（`scientific`），同时支持直接读取用户本地 `.pptx` 模板的版式结构生成新稿（不修改原模板文件）。
- **论文插图提取与前景主体合成**：支持从 `arXiv` 编号或本地 PDF 自动提取 300-DPI 论文插图与图注；支持产品或主体图像自动前景抠图融入版面，学术场景可按需配置院校徽标。
- **原生配色保留与 Eva 智能调色**：默认保持整套模板统一的原生设计配色；同时内置基于 `colors.eva.design`（OKLCH 色彩空间）的 `openppt palette` 调色器，可由单一品牌色生成 `100..900` 阶色板与图表配色。
- **渲染预览与单页微调闭环**：支持调用本地 PowerPoint / LibreOffice 导出总览预览图供 AI 视觉复核，不满意的单页可通过 `swap-slide` 快速替换版式。

---

<a id="gallery"></a>

## 效果展示

### 1. 立体商业与项目路演（`flagship_3d`）

<div align="center">
  <img src="docs/assets/showcase_flagship.jpg" alt="立体项目路演生成示例" width="100%">
</div>

### 2. 学术文献汇报与科研答辩（`scientific`）

<div align="center">
  <img src="docs/assets/showcase_academic.jpg" alt="学术论文汇报生成示例" width="100%">
</div>

### 3. 内嵌 Excel 数据的原生 3D / 2.5D 图表库

<div align="center">
  <img src="docs/assets/showcase_charts.jpg" alt="22款原生可编辑图表展示" width="100%">
</div>

---

<a id="install"></a>

## 快速安装

环境要求：**Python `>= 3.11`**（Windows / macOS / Linux 均可运行生成，Windows 下渲染预览自动调用本地 PowerPoint，Linux 下支持 LibreOffice 回退）。

```bash
# 从 GitHub 一键安装（含云端资源拉取、PDF 插图提取与前景抠图支持）
pip install -U "openppt[vault,render] @ git+https://github.com/luohui1/PDDPPT.git"
```

源码本地开发安装：

```bash
git clone https://github.com/luohui1/PDDPPT.git
cd PDDPPT
pip install -e ".[vault,render]"
```

可选：同步配套展示字体（仅限本地学习预览，避免特殊标题字回退为默认黑体）：

```bash
openppt fonts --sync --verify
```

---

<a id="agent-skill"></a>

## AI Agent 接入与提示词示例

仓库根目录提供 [`SKILL.md`](SKILL.md)，安装后 AI 助手即可按「确认大纲与页数 -> 选版组装 -> 图表文案写入 -> 渲染预览复核」流程自动完成制作。

### 1. 安装 Skill

```bash
npx skills add luohui1/PDDPPT
```

或直接克隆到对应客户端的全局技能目录：

```bash
# Codex / Cursor / Antigravity
git clone https://github.com/luohui1/PDDPPT.git ~/.agents/skills/pddppt

# Claude Code
git clone https://github.com/luohui1/PDDPPT.git ~/.claude/skills/pddppt
```

### 2. 配置 MCP Server（可选）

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

### 3. 常用提示词

- **项目汇报 / 比赛路演**
```text
请使用 PDDPPT (openppt) 技能，围绕【在此填写你的项目主题或本地资料路径】制作一套原生可编辑的 PPTX。
请先根据资料内容和我确认目标页数（例如 14-18 页）与逐页大纲；核心数据页使用内嵌 Excel 的原生图表与对比表格，完成后生成总览预览图检查排版效果再交付。
```

- **arXiv / 本地 PDF 论文精读汇报**
```text
请使用 PDDPPT (openppt) 技能，为论文【arXiv:2501.12948 或本地 PDF 路径】制作一套约 15 页的学术组会汇报 PPTX（汇报单位：【填写学校名，或写“不放校徽”】）。
请提取论文中的高清原图与真实实验数据分章节展开，完成后渲染预览图确认版面清晰整洁。
```

- **使用自己的本地 `.pptx` 模板生成新稿**
```text
请使用 PDDPPT (openppt) 技能解析我的本地模板【D:/path/to/template.pptx】（不要修改原模板文件），围绕【2026 年度研发进展与规划】生成一套新 PPTX。先向我展示模板可用版式与选页安排，确认后完成内容生成与预览检查。
```

---

<a id="cli"></a>

## CLI 常用命令

```bash
# 1. 检索匹配的模板候选与可用页面场景
openppt catalog --topic "智能巡检机器人系统" --mode flagship_3d --top-k 8

# 2. 按选定模板与章节结构生成草稿包与填写模板（默认锁定同一套模板保持风格统一）
openppt assemble \
  --topic "智能巡检机器人系统" \
  --mode flagship_3d \
  --anchor-query "<候选模板名>" \
  --scenes cover,toc,section_divider,pain_points,tech_architecture,section_divider,market_charts,comparison_table,closing \
  -o work/assembled.pptx \
  --contract work/contract.json \
  --spec-template work/spec_template.json

# 3. 写入文案、图表数据与配图并输出渲染预览
openppt rewrite work/assembled.pptx \
  --spec work/rewrite_spec.json \
  --contract work/contract.json \
  --render-dir work/renders \
  -o work/final.pptx
```

| 子命令 | 说明 |
| :--- | :--- |
| `openppt catalog` | 按主题与模式（`flagship_3d` / `scientific`）浏览候选模板 |
| `openppt inspect-template` | 解析用户本地 `.pptx` 模板的逐页版式结构并生成预览 |
| `openppt assemble` | 按场景序列或指定页号生成组装稿、`contract.json` 与 `spec_template.json` |
| `openppt rewrite` | 原位写入文本、原生图表、表格与图片，并可选导出预览图与质量评分 |
| `openppt swap-slide` | 对组装稿中的指定单页快速替换版式并刷新填写契约 |
| `openppt paper-figs` | 从 `arXiv` 编号或本地 PDF 提取 300-DPI 论文插图与图注摘要 |
| `openppt fetch-emblem` | 按学校或科研机构名称获取透明底徽标 PNG |
| `openppt palette` | 基于 `colors.eva.design` (OKLCH) 由品牌色推导 `100..900` PPTX 色板与主题色 |
| `openppt render` / `score` | 渲染 `1920x1080` 页面预览总览图 / 运行版面质量评分检查 |

<a id="charts"></a>

内置 **22 款原生可编辑图表**：涵盖 `cylinder_3d`、`cylinder_target_3d`、`column_3d`、`bar_3d`、`matrix_3d`、`stacked_column_3d`、`cone_3d`、`pyramid_3d`、`pie_3d`、`area_3d`、`gauge_half_25d`、`butterfly_25d`、`funnel_25d`、`combo_column_line`、`waterfall_2d`、`radar_2d`、`doughnut_kpi` 等，均附带内嵌 `.xlsx` 数据源。

---

<a id="license"></a>

## 许可与非商用声明

- **引擎源码**（`src/`、`tests/`）：基于 [MIT License](LICENSE) 开源。
- **公开模板与展示字体资源**：来自公开分享索引（`Luohui1/pptx-cool-vault-v13` 与 `Luohui1/scientific-pptx-templates`），著作权归原作者所有，**仅限个人学习、课堂作业与非营利学术科研交流，严禁任何商业用途、付费代做或打包进收费服务**。
- **用户自有本地模板**（`--template`）：全程在用户本地离线解析处理，不会上传任何文件。如有相关权利人需移除公开索引条目，请通过 [GitHub Issues](https://github.com/luohui1/PDDPPT/issues) 联系我们及时处理。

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

## 友情链接

- **[LINUX DO](https://linux.do/)** — 新的理想型技术与 AI 交流社区（真诚、友善、团结、专业，共建你我引以为荣之社区）

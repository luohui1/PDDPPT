<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/assets/logo-dark.png">
  <source media="(prefers-color-scheme: light)" srcset="docs/assets/logo-light.png">
  <img alt="PDDPPT Logo" src="docs/assets/logo-light.png" width="390">
</picture>

### 基于 371+ 套真实设计师母版、神经网络分层合成与原生 OOXML 无损改写的 AI 演示文稿引擎

[![Python 3.11+](https://img.shields.io/badge/Python-3.11%2B-1E40AF?style=flat&logo=python&logoColor=white)](pyproject.toml)
[![Templates 371+](https://img.shields.io/badge/母版库-371%2B%20套-6D28D9?style=flat)](#charts-and-vaults)
[![3D Charts 22](https://img.shields.io/badge/原生%203D%20图表-22%20款-C2410C?style=flat)](#charts-and-vaults)
[![Agent Ready](https://img.shields.io/badge/接入方式-CLI%20%7C%20Skill%20%7C%20MCP-0F766E?style=flat)](#agent-skill)
[![Non-Commercial](https://img.shields.io/badge/使用许可-仅限学习科研%20(非商用)-B91C1C?style=flat)](#copyright-policy)

**简体中文** | **[English](README_EN.md)**

[实拍画廊](#gallery) |
[核心优势](#why-pddppt) |
[引擎架构](#architecture) |
[快速安装](#install) |
[Agent 接入](#agent-skill) |
[实战指南](#workflows) |
[图表与母版库](#charts-and-vaults) |
[使用许可](#copyright-policy) |
[Star 趋势](#star-history)

</div>

---

> **使用须知**：本项目自研 OOXML 排版与三维图表引擎代码开源；所关联的公开母版与展示字体资源**仅限个人学习与学术科研交流，严禁用于任何商业用途**（详见文末[分层授权与禁商说明](#copyright-policy)）。安装后同时提供 `pddppt` 与 `openppt` 两个等价 CLI 命令。

## 📖 项目简介

大多数 AI 生成 PPT 方案要么**由大模型从零画简单方框**（审美单薄、毫无层次），要么**把网页/Markdown 截成死图**（进 PowerPoint 无法编辑），要么**暴力改色覆盖模板**（导致白页混入、供体配图穿帮、千篇一律同质化）。

**PDDPPT** 采用人类顶尖设计师真实的作图范式——**「真实高水平母版检索跨套拼装 + 原生配色与光影零损继承 + 三层视觉神经网络抠图合成 + 原生 OOXML / `.xlsx` 原位编译」**：

- **双旗舰引擎覆盖全场景**：同时支持 **3D 商业路演 / 创新创业国赛旗舰线**（170 套、3,137 页高阶立体母版）与 **真实论文 / 国自然 / 硕博答辩学术旗舰线**（201 套科研母版 + `arXiv`/PDF 300-DPI 原图直提）。
- **100% PowerPoint 原生可编辑**：产出的每一页文字框、`<a:tbl>` 数据表、内嵌 `.xlsx` 工作簿的 22 款 3D / 2.5D `<c:chart>` 图表与分层透明配图均为标准 OOXML 原生对象，双击即可在 Office / WPS 中二次精修。
- **契约驱动编译 + 渲染看图闭环**：组装阶段自动导出按视觉阅读序排列、带字宽上限与组件关联角色的 `spec_template.json`；结合 `rewrite --render-dir` 渲染 `1080p` 总览图自动质检与 `swap-slide` 单页秒级热替换，让支持工具调用与视觉复核的 AI Agent（Claude Code、Codex、Cursor、Gemini、Antigravity 等）稳定闭环交付高水准成品。

---

<a id="gallery"></a>

## 🎨 实拍成品画廊

> 以下全部页面均由 AI Agent 调用 `PDDPPT (openppt)` 编译生成 `.pptx` 并完成渲染质检后，经桌面版 Microsoft PowerPoint COM 引擎 1920x1080 直出，未经人工二次排版修图。

### 1. 3D 商业路演与竞赛旗舰线（`--mode flagship_3d`）
覆盖科技青蓝、翡翠赛博、赤金国潮、黑金旗舰、冰蓝浅色立体、深空星链等 **9 大明暗色系**；自动剥离供体底层杂乱场景图，并通过内置 `u2net` 神经网络将 AI 生成的产品主体抠图悬浮于 3D 发光底座之上：

<div align="center">
  <img src="docs/assets/showcase_flagship.jpg" alt="PDDPPT 3D 商业与竞赛旗舰实拍" width="100%">
</div>

### 2. 真实 arXiv / PDF 学术文献与答辩旗舰线（`--mode scientific`）
内置 `openppt paper-figs` 自动解析 arXiv 编号或本地论文 PDF，提取 **300-DPI 矢量级裁剪原图、图注与实验指标**，精准回填至国自然深蓝、学术绯红、Nature 青绿、高级灰等 6 大科研体系，并自动清除供体模板残留的高校校徽与角标：

<div align="center">
  <img src="docs/assets/showcase_academic.jpg" alt="PDDPPT 真实学术论文汇报实拍" width="100%">
</div>

### 3. 原生 `.xlsx` 驱动的 3D / 2.5D 图表与非遮挡天际组件库
自研 **22 种原生 OOXML 图表编译器 + 5 类天际导引矢量组件**（CAGR 跃升拱桥、3D 渐变流光箭头、峰值皇冠引线、TOP 排名导轨、漏斗转化率阶梯），全部绑定真实内嵌 Excel 数据表并支持跨色系无损换肤：

<div align="center">
  <img src="docs/assets/showcase_charts.jpg" alt="PDDPPT 22款原生可编辑3D与2.5D图表全家福" width="100%">
</div>

---

<a id="why-pddppt"></a>

## ✨ 为什么选择 PDDPPT？

| 核心维度 | 从零手绘框线型 AI PPT | Markdown / HTML 幻灯片 | 闭源商业 SaaS PPT | **PDDPPT (`openppt`)** |
| :--- | :--- | :--- | :--- | :--- |
| **视觉审美上限** | 玩具级色块与单调矩形 | 网页排版感重，缺乏舞台张力 | 固定少量套壳网页皮肤 | **371+ 套人类设计师真实获奖与科研母版无损拼装** |
| **PowerPoint 可编辑性** | 形状碎裂，缺少母版层级 | 导出 PDF/图片后不可编辑 | 常锁定版式或图表转死图 | **100% 原生文本框、`<a:tbl>` 表格与内嵌 `.xlsx` 图表** |
| **主视觉与图层质感** | 方形底图生硬遮挡光效底座 | 仅支持普通矩形贴图 | 常残留原模板汽车/风景底图 | **三层背景分离 + `u2net` 神经抠图 + 实景自动光学虚化** |
| **多轮生成防同质化** | 极易收敛为蓝底白框 | 固定 CSS 主题 | 同行业高频撞模板 | **`catalog` 9+6 色系分层轮转采样 + 跨轮次冷却防撞衫** |
| **学术论文原图联动** | 编造虚假架构图与虚构数字 | 需手动截图粘贴 | 无法解析 PDF 论文原图 | **`paper-figs` 一键提取 arXiv/PDF 300-DPI 原图与三线表** |
| **隐私与供体残留清洗** | 无母版概念 | 无 | 经常残留原校徽与赛事水印 | **7 层 `sanitize` 脱敏（元数据/文本/角标校徽）+ 渲染看图复核** |
| **生态开放与使用许可** | 强绑定特定大模型 API | 需手写前端代码 | 按次收费，文档需上传云端 | **引擎源码 MIT 开源（云端母版仅限学习科研禁商）/ 零 Token 本地运行** |

### 六大底层工程突破

1. **反同质化色系轮转选版（`openppt catalog`）**：将 170 套 3D 母版按 9 大深浅色系分层建库、201 套科研母版按 6 大学术色系建库，结合跨会话近期使用冷却权重（Recency Cooldown），彻底杜绝 AI 反复锁定同一套蓝色模板。
2. **原生设计师配色与多母版继承保真**：`--style auto` 默认 100% 保留设计师调校的渐变、金属描边与局部强调色；跨多 `slideMaster` 抽页拼装时自动追溯主内容页活跃母版背景，彻底消除“深色套系混入白底供体页”。
3. **三层视觉解耦与 `u2net` 神经网络主体抠图**：
   - 自动识别并剥离供体叠层场景大图（`donor_backdrop_overlay`），同时精准保护半透明流光丝带与金属胶囊条；
   - 对单层实景摄影底图（`z=0`）按原色相执行高斯光学虚化，退化为纯净舞台景深背景；
   - 对悬浮/封面/底座主视觉槽位（`layer_role: "floating_cutout"`）自动运行 `rembg (u2net)` 显著主体分割、边缘去溢色与紧凑视口放大。
4. **原生 `.xlsx` 内嵌 3D / 2.5D 图表与自适应表格重排**：所有三维圆柱、圆锥、金字塔、三维矩阵、2.5D 蝴蝶对比图与半环仪表盘均同步写入 `<c:chart>` XML 与内嵌 `.xlsx` 工作簿；表格改写支持自动解除合并单元格、按实际行列无损裁边与列宽重平衡。
5. **真实论文 300-DPI 图表直提（`openppt paper-figs`）**：直接输入 `2501.12948` 等 arXiv ID、PDF 链接或本地 PDF，自动定位矢量绘图簇与内嵌图像，关联 `Figure N / 图 N` 图注并导出高清 PNG 与 `paper_digest.json`。
6. **七层隐私与角标脱敏（`openppt sanitize`）**：自动清洗 `docProps/core.xml` 作者机构、本地绝对路径 `.rels`、跨页重复机构角标、高校校徽、竞赛文本水印、批注与悬空媒体包，并配合渲染质检拦截复杂内嵌供体配图。

---

<a id="architecture"></a>

## 🏗️ 引擎工作流与架构

```mermaid
flowchart LR
    A["输入源: 路演主题 / arXiv ID / 本地 PDF"] --> B["选版与素材层: catalog 色系轮转 + paper-figs / fetch-images"]
    B --> C["纯 OOXML 跨套组装器: assemble --style auto"]
    C --> D["一轮契约生成: contract.json + spec_template.json"]
    D --> E["Agent 创作填充: 文案槽位 + 真实数据 + 配图路径"]
    E --> F["原位编译引擎: u2net 神经抠图 + .xlsx 3D 图表 + 表格自适应"]
    F --> G["7 层隐私校徽脱敏与零硬伤审计: rewrite & sanitize"]
    G --> H["交付成品: 100% 原生可编辑 .pptx + 1080p 实拍总览图"]
```

---

<a id="install"></a>

## 🚀 快速安装

### 环境要求
- **Python**：`>= 3.11`
- **操作系统**：
  - **Windows / macOS / Linux 全平台**：完整支持母版云端拉取、跨套 OOXML 拼装、`paper-figs` 论文原图提取、`u2net` 神经网络抠图、`.xlsx` 三维图表编译、原位改写与隐私脱敏（**无需安装 Microsoft Office**）。
  - **高清实拍渲染（`openppt render`）**：Windows 下自动调用本地 PowerPoint COM 直出 `1920x1080` PNG 与 `overview_grid.png`；Linux 下支持 LibreOffice + PyMuPDF 渲染回退。

### 方式一：一行命令从 GitHub 直装（推荐）

包含云端母版拉取（`vault`）、论文 PDF 提取（`PyMuPDF`）与 `u2net` 神经网络前景抠图（`rembg` + `onnxruntime`）全套能力：

```bash
pip install -U --force-reinstall "openppt[vault,render] @ git+https://github.com/luohui1/PDDPPT.git"
```

### 方式二：克隆源码开发安装

```bash
git clone https://github.com/luohui1/PDDPPT.git
cd PDDPPT
pip install -e ".[vault,render]"
```

### （可选，首次执行一次）同步 24 款展示与书法字体（仅限个人学习渲染）

为确保 3D 国赛封面苍劲毛笔书法字与高阶科技标题字在本地渲染时不退化为系统默认黑体，首次安装后建议执行一次字体同步与 SHA-256 完整性校验：

```bash
openppt fonts --sync --verify
```

---

<a id="agent-skill"></a>

## 🤖 AI Agent Skill 与 MCP 接入

**PDDPPT** 仓库根目录内置了专为大模型一轮直出打磨的 [`SKILL.md`](SKILL.md)。安装后，你的 AI 编程助手即可获得完整的选版、论文拆图、生图抠图、3D 图表编译与视觉质检能力。

### 1. 一键安装 Agent Skill

使用通用 Skills CLI 一键挂载（支持 Claude Code、Codex、Cursor、Windsurf、Cline 等）：

```bash
npx skills add luohui1/PDDPPT
```

或按你使用的客户端克隆至对应的全局 Skill 目录：

```bash
# Codex / Cursor / Antigravity 全局通用目录
git clone https://github.com/luohui1/PDDPPT.git ~/.agents/skills/pddppt

# Claude Code 专属目录
git clone https://github.com/luohui1/PDDPPT.git ~/.claude/skills/pddppt
```

### 2. 挂载为标准 MCP Server（`openppt mcp`）

在支持 MCP（Model Context Protocol）的客户端配置文件中加入以下 `stdio` 服务，即可直接暴露 `openppt_assemble`、`openppt_rewrite`、`openppt_build`、`openppt_render`、`openppt_audit`、`openppt_sanitize` 等 9 个原生工具：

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

### 3. 一键复制的 Agent 提示词模板

点击代码块右上角即可一键复制，替换 `【...】` 中的主题或路径后直接发给 Claude Code、Codex、Cursor 或 Antigravity：

- **① 首次零配置懒人指令（自动安装 + 先规划页数大纲再出稿）**

```text
请帮我安装并使用 https://github.com/luohui1/PDDPPT 这个 PPT 技能（pip 安装 openppt[vault,render] 并完整阅读仓库里的 SKILL.md 规范）。
接下来我想围绕【在此填入你的项目主题，或粘贴本地 .md / .docx / .pdf 资料路径】制作一套 PowerPoint 原生可编辑的演示文稿：
1. 请先结合我的资料体量，询问我期望的页数档位（如 12-16 页标准版或 18-24 页深度版）并给出一份《逐页章节与版式规划大纲》，确认后再开始组装；
2. 从多样化色系中挑选最契合题材的高水准母版（保留设计师原生配色，不要千篇一律只选同款深蓝模板），核心数据使用内嵌 .xlsx 的原生 3D/2.5D 图表与原生表格；
3. 生成后务必渲染 1080p 缩略总览图亲自做视觉质检，若发现某页留白、拥挤或版式不搭，使用单页热替换重排，确认零版面瑕疵后交付最终 .pptx。
```

- **② 3D 硬科技 / 创新创业大赛路演（14-20 页完整路演 + 立体底座抠图 + 原生三维图表）**

```text
请调用 PDDPPT (openppt) 技能，为《【微脉智影——经自然腔道柔性磁导航肺结节手术机器人】》制作一套 【15】 页（或先与我确认页数与逐页大纲）的 3D 旗舰竞赛路演 PPTX。
要求：
1. 先规划包含分章过渡页的逐页结构（行业痛点、核心架构、导航流程、临床实测数据、多维竞品对比、商业模式、专利团队等），一页聚焦一个核心模块，避免把所有内容硬塞进七八页；
2. 用 catalog 挑选契合赛道气质且不撞衫的 3D 母版（--style auto 完整保留设计师原生光影与配色），主视觉采用透明前景主体抠图悬浮在 3D 发光底座上；
3. 商业化与临床验证页分别使用内嵌 .xlsx 的原生 3D 体积图表与多维对比矩阵表；
4. 导出前渲染 overview_grid.png 完成逐页视觉自检（无遮挡、无空框、无单字框错位），交付最终可编辑 .pptx 与预览总览图。
```

- **③ 真实 `arXiv` / 本地 PDF 学术论文组会与答辩（14-18 页深度精读 + 300-DPI 原图 + 自动校徽）**

```text
请调用 PDDPPT (openppt) 技能，深度汇报论文【arXiv:2501.12948（或填入本地论文 .pdf 路径）】。
汇报人单位：【清华大学（若无需校徽可改为“无校徽纯净版”）】，目标页数：【15】页（请先列出逐页章节大纲供我确认，或按论文完整章节自动展开）。
要求：
1. 先提取论文 300-DPI 高清架构图、关键曲线原图与图注，并自动拉取汇报单位的官方高清透明校徽（同时彻底清除原模板自带的其他学校角标）；
2. 在 scientific 科研母版库中挑选一套层次分明的学术母版，按研究背景、核心方法拆解、多组主实验对比、消融分析与总结展望分章展开，严禁虚构实验指标；
3. 完成后渲染全套预览图进行视觉检查，确认图文排版均衡、章节编号连续、表格清晰可读后输出最终 .pptx。
```

- **④ 用我自己的本地 `.pptx` 模板自动拆解并生成新汇报（零破坏原模板）**

```text
请调用 PDDPPT (openppt) 技能，拆解我本地的专属模板【D:/templates/我的单位或企业模板.pptx】（严禁修改原模板文件），并围绕【2026 年度核心研发进展与下一阶段规划（或本地资料路径）】制作新 PPTX。
要求：
1. 先对我的模板执行 inspect-template 结构拆解（自动跳过末尾版权声明、宣传页或图标堆积页），向我展示可用版式并确认本次汇报的目标页数（如 12-18 页）与逐页选页方案；
2. 完整保留我模板原有的机构 Logo 与母版配色，按内容逻辑组合并按需复用优秀内页版式，自动识别合并封面拆分单字框；
3. 完成原位改写后渲染 1080p 预览总览图做最终视觉核验，确保每一页版式饱满协调后交付成品 .pptx。
```

---

<a id="workflows"></a>

## ⚡ 一轮直出 CLI 实战指南

### 场景 A：3D 商业路演与竞赛旗舰（`flagship_3d`）

```bash
# Step 1: 极速浏览 10 套跨色系高适配候选母版与 18 类语义场景 (< 0.3s)
openppt catalog \
  --topic "灵犀触觉——20自由度视触觉融合灵巧手装配系统" \
  --mode flagship_3d \
  --top-k 10

# Step 2: 锁定心仪母版跨套无损拼装 (--style auto 100% 保留原厂设计师配色)，自动生成 spec_template.json
openppt assemble \
  --topic "灵犀触觉——20自由度视触觉融合灵巧手装配系统" \
  --mode flagship_3d \
  --style auto \
  --anchor-query "11-畅行有方" \
  --scenes cover,toc,market_overview,pain_points,section_divider,tech_architecture,process_workflow,core_advantages,section_divider,experimental_results,comparison_table,market_charts,business_model,closing \
  -o work/assembled.pptx \
  --contract work/contract.json \
  --spec-template work/spec_template.json

# Step 3: 基于 spec_template.json 填好文案、三维图表数据与配图路径 -> rewrite_spec.json，一轮原位编译
openppt rewrite work/assembled.pptx \
  --spec work/rewrite_spec.json \
  --contract work/contract.json \
  -o work/final_roadshow.pptx \
  --report work/audit_report.json \
  --render-dir work/renders/

# Step 4: 视觉验收闭环 — 查看 work/renders/overview_grid.png，若某页版式不满意可单页秒级热替换：
openppt swap-slide work/assembled.pptx --contract work/contract.json --slide 5 --scene comparison_table --spec-template work/spec_template.json
```

### 场景 B：真实 arXiv / 本地 PDF 学术文献汇报与高校校徽直配（`scientific`）

```bash
# Step 1: 从 arXiv ID 或本地 PDF 一键提取 300-DPI 裁剪原图、图注与全文摘要结构
openppt paper-figs 2501.12948 -o work/paper_figs/

# (可选) 若用户需要添加所属高校/机构校徽，一键自动拉取官方矢量转高清透明 PNG
openppt fetch-emblem "清华大学" -o work/emblem.png

# Step 2: 浏览 6 大学术色系候选母版（国自然深蓝 / 学术绯红 / Nature 青绿 / 高级灰 / 学术紫 / 清华紫）
openppt catalog \
  --topic "DeepSeek-R1 纯强化学习推理涌现与四阶段训练流水线精读" \
  --mode scientific \
  --top-k 8

# Step 3: 组装学术母版并生成带全量语义角色标注的 spec_template.json
openppt assemble \
  --topic "DeepSeek-R1 推理强化学习论文精读" \
  --mode scientific \
  --style auto \
  --anchor-query "红色-无校徽版-组会文献汇报" \
  --scenes cover,toc,section_divider,pain_points,paper_overview,section_divider,method_pipeline,tech_architecture,core_advantages,section_divider,experiment_validation,ablation_study,comparison_table,timeline_roadmap,closing \
  -o work/paper_assembled.pptx \
  --contract work/paper_contract.json \
  --spec-template work/paper_spec_template.json

# Step 4: 将 paper_figs/fig_*.png 与论文真实实验表填入 spec 后原位编译（未传 --emblem 时自动剥离供体校徽）
openppt rewrite work/paper_assembled.pptx \
  --spec work/paper_rewrite_spec.json \
  --contract work/paper_contract.json \
  --emblem work/emblem.png \
  --render-dir work/paper_renders/ \
  -o work/DeepSeek_R1_Seminar.pptx
```

### 场景 C：用户自带企业 / 高校 `.pptx` 模板自动拆解与组装（非破坏性）

无需手写任何探查脚本，一键自动识别每页角色、跳过“稻壳儿/版权声明/图标库”废页、合并封面拆分单字框，并完整保留用户自有模板的企业/学校角标与原生配色：

```bash
# Step 1: 自动拆解用户上传的 .pptx 模板，生成逐页结构报告 intro.md、template_profile.json 与缩略总览图
openppt inspect-template my_company_template.pptx -o work/tpl_profile/ --render

# Step 2: 按需选页（支持按页码 --slides 自由组合与复用版式，或按 --scenes 自动匹配；绝不修改用户原文件）
openppt assemble \
  --template my_company_template.pptx \
  --topic "2026 年度核心产品战略规划" \
  --slides 1,2,3,4,4,6,7,8,9,11,12,14,16 \
  -o work/custom_assembled.pptx \
  --contract work/custom_contract.json \
  --spec-template work/custom_spec_template.json

# Step 3: 填充带语义角色与单字框自动合并提示的 spec_template.json，原位编译并生成渲染验收总览
openppt rewrite work/custom_assembled.pptx \
  --spec work/custom_rewrite_spec.json \
  --contract work/custom_contract.json \
  --render-dir work/custom_renders/ \
  -o work/2026_Strategy_Final.pptx
```

---

<a id="charts-and-vaults"></a>

## 📊 原生可编辑 3D / 2.5D 图表矩阵

在 `rewrite_spec.json` 的 `charts` 字段或离线 `brief.json` 中，可直接声明以下 **22 种内嵌 `.xlsx` 的原生图表类型** 与 **5 类天际导引矢量组件**：

| 图表层级 | 支持的 `chart_type` 标识符 | 典型适用数据场景 |
| :--- | :--- | :--- |
| **11 款纯正 3D 体积图表** | `cylinder_3d` / `cylinder_target_3d` / `column_3d` / `bar_3d` / `matrix_3d` / `stacked_column_3d` / `percent_stacked_column_3d` / `cone_3d` / `pyramid_3d` / `pie_3d` / `area_3d` | 核心营收增长、目标达成率套筒对比、跨代际算力/带宽跃迁、三维多维沙盘、市场份额构成 |
| **8 款 2.5D 立体高光图表** | `gauge_half_25d` / `butterfly_25d` / `funnel_25d` / `glow_area_2d` / `combo_column_line` / `waterfall_2d` / `bubble_2d` / `radar_2d` | SLA 健康度半环仪表、新旧架构双向 PK 蝴蝶图、商业转化漏斗、规模与增速双轴图、降本路径瀑布拆解、五维能力雷达 |
| **3 款高密度精选图表** | `doughnut_kpi` / `progress_bar_2d` / `doughnut_2d` | 中心大字净留存环形 KPI、大模型基准通过率跑道条、语料/样本分布占比 |
| **5 类非遮挡天际组件 (`sky_overlay`)** | `ribbon_3d` / `cagr_bridge` / `peak_crown` / `ranking_rail` / `funnel_steps` | 悬浮于柱顶上方的 3D 渐变趋势流光箭头、CAGR 复合增长跨期拱桥、峰值皇冠徽章、TOP1 金牌导轨 |

---

## ☁️ 零 Token 云端母版与配套展示字体库（仅供非商业学习研究）

本项目直连两大公开免鉴权云端资产库，按需拉取并缓存在本地 `.cache/openppt/`，**无需申请任何 API Key 或 Token（所有模板与字体仅供个人学习与学术科研，严禁商用）**：

| 资产库 | 托管平台与仓库标识 | 规模与内容明细 | 网络高可用保障 |
| :--- | :--- | :--- | :--- |
| **3D 竞赛与路演母版库** | Hugging Face `Luohui1/pptx-cool-vault-v13`（含 `hf-mirror` 镜像 + ModelScope `KongFU0/pptx-cool-vault-v13` 国内兜底） | **170 套**完整 3D 母版（3,137 页）、**634 个**单页原子组件胶囊、9 大明暗色系语义索引 | HF 主源 + 镜像 + 魔搭三源免令牌自动切换，带 SHA 断点缓存复用 |
| **学术科研与答辩母版库** | Hugging Face `Luohui1/scientific-pptx-templates` | **201 套**国自然申报、组会文献精读、开题/毕业答辩、学术评奖母版 | 内置 `huggingface.co` 与 `hf-mirror.com` 自动双活故障切换 |
| **配套展示与书法字体包** | Hugging Face `Luohui1/pptx-cool-vault-v13` (`fonts/`) | **24 款**毛笔书法字、几何科技标题字与无衬线正文字体（仅限个人学习与科研预览） | `openppt fonts --sync --verify` 自动校验 TTF/OTF 头与系统注册 |

---

## 🛠️ CLI 全指令速查表

| 子命令 | 核心用途 |
| :--- | :--- |
| `openppt catalog` | 按色系分层轮转与近期冷却机制，检索不撞衫的候选母版及 18 类可用场景 |
| `openppt inspect-template` | 自动拆解用户上传的 `.pptx` 模板，识别逐页角色、跳过宣传废页并输出 `intro.md` 与预览图 |
| `openppt paper-figs` | 从 arXiv 编号、PDF URL 或本地 `.pdf` 提取 300-DPI 论文原图、图注与 `paper_digest.json` |
| `openppt fetch-emblem` | 自动检索国内外高校与科研机构官方矢量/高清校徽并转为透明底 RGBA PNG |
| `openppt fetch-images` | 从 Wikimedia Commons 检索高分辨率开放版权实景摄影图（支持 `--dark-stage` 暗场适配） |
| `openppt assemble` | 支持云端跨套拼装或 `--template` 用户自定义模板选页，内置 OOXML 抽页结构强校验与自动纠偏 |
| `openppt swap-slide` | 视觉验收阶段单页秒级热替换：仅替换指定页并局部刷新 `contract.json` 与 `spec_template.json` |
| `openppt rewrite` | 原位编译单字框合并标题、文本槽、`.xlsx` 3D 图表、表格、校徽与抠图配图，支持 `--render-dir` 视觉质检 |
| `openppt render` | 调用 PowerPoint COM（或 LibreOffice 回退）串行渲染 `1920x1080` 单页图与 `overview_grid.png` |
| `openppt sanitize` | 对单文件或整个模板目录执行 7 层隐私、作者信息、重复机构角标与高校校徽清洗 |
| `openppt recolor` | 显式将现有 `.pptx` 跨色系无损换肤至指定主题预设（如 `emerald_cyber`、`black_gold`、`crimson_red`） |
| `openppt fonts` | 下载、校验并向当前操作系统注册 24 款展示与书法字体（仅限非商业学习渲染） |
| `openppt build` | 纯离线无模板向量构建模式：直接将结构化 `brief.json` 编译为原生 `.pptx` |
| `openppt audit` / `visual-verify` | 独立执行版面对比度、溢出、配图分辨率、感知哈希判重与隐私泄漏检查 |
| `openppt mcp` / `schema` | 启动标准 `stdio` MCP Server 或导出完整 `OpenPPTBrief` JSON Schema |

---

## 📁 仓库目录结构

```text
PDDPPT/
├── SKILL.md                      # AI Agent 一轮高水准直出核心技能规范
├── LICENSE                       # 引擎源码 MIT 许可与第三方母版非商用条款
├── pyproject.toml                # Python 包构建与可选依赖定义 (vault / render / cutout)
├── docs/assets/                  # 明暗自适应 PDDPPT Logo 与 PowerPoint COM 实拍成品展板
├── src/openppt/
│   ├── cli.py                    # openppt 全功能命令行入口
│   ├── mcp_server.py             # 标准 Model Context Protocol (stdio) 服务端
│   ├── scene_bank/               # 170+201 双母版库检索、色系分层轮转与防同质化冷却引擎
│   ├── assembler/                # 纯 OOXML 跨套拼页、多母版背景继承与四层色彩空间转换
│   ├── rewriter/                 # 视觉序契约提取、1-Pass spec_template 生成与原位无损改写器
│   ├── visuals/                  # 三层背景分离、u2net 神经网络抠图、arXiv 论文拆图与图源检索
│   ├── engines/                  # 22 款原生 .xlsx 3D/2.5D 图表与 5 类天际导引矢量组件编译器
│   ├── privacy/                  # 7 层元数据、悬空关系、赛事水印与高校校徽脱敏引擎
│   ├── vault/                    # ModelScope / HuggingFace 零 Token 云端缓存与 24 款字体同步
│   └── critic/                   # 交付质量审计器与 PowerPoint COM / LibreOffice 渲染器
└── tests/                        # 单元测试与端到端回归测试集
```

---

<a id="copyright-policy"></a>

## 📜 分层授权与非商业使用说明

本项目采用**「原创引擎代码开源 + 第三方视觉母版严格禁商」**的分层授权机制，具体边界如下：

| 资产与模块范围 | 权利归属 | 允许使用场景 | 明确禁止事项 |
| :--- | :--- | :--- | :--- |
| **原创引擎源码与 Schema** (`src/` / `tests/`) | PDDPPT 贡献者 ([LICENSE](LICENSE) Part A) | 个人学习、学术研究、算法复现与本地技术改造 | 移除版权与许可声明 |
| **云端索引母版库与展示字体** (`371+` 套公开母版) | 各模板原设计师 / 字体权利人 ([LICENSE](LICENSE) Part B) | **仅限个人学习、课堂作业、高校组会与非营利科研交流** | **严禁一切商业用途**（含商业销售提案、付费代做、转售分发、打包进收费 SaaS / API / 商业插件） |
| **用户自有本地母版** (`--template` 传入) | 用户或其所属机构自有授权 | 依用户自身持有的正版授权范围使用 | 引擎全程纯本地离线拆解，不收集或上传任何用户模板 |

> 如相关模板或字体的权利人希望移除公开索引条目，请通过 [GitHub Issues](https://github.com/luohui1/PDDPPT/issues) 告知，我们将在第一时间核实并下架处理。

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

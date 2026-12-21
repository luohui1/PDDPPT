---
name: openppt
description: 用真实设计师模板做 .pptx（旗舰 3D 路演 / 学术科研 / 用户自带模板）：先写大纲，引擎从验证过的模板里直接推荐一套（pick），按大纲拼页，默认保留模板原色（可出配色候选给用户挑），AI 按槽位字数上限填写 spec，再按检查结果和渲染图逐页返修，待改项没清零就不交付。Use for any request to make a PPT / .pptx deck（答辩、开题、中期、基金、组会、路演、述职、工作总结）。
---

# openppt：让 AI 自己做出好 PPT

> 使用范围：关联的公开云端母版与展示字体仅限个人学习与非营利学术科研使用，请勿商用（见 [`LICENSE`](./LICENSE)）。

分工：**你写内容、做审美决定；引擎做机械活**（选模板页、清理 XML、拼页、统一编号、导航高亮、图表坐标轴、清掉模板商标记）；检查器逐条告诉你第几页、错在哪、怎么改（`fix`）。`delivery_status.state` 不是 `deliverable` 就不交付（唯一例外：本机渲染不出图，见 ⑤）。不要自己算 XML 坐标、画平面方框代替模板页。下文工作目录统一用 `work/`。

## 0. 版本自检（每次先跑）

```
openppt templates preview --help
```
- 打印出以 `usage:` 开头、写着 `templates preview` 和 `code` 参数的帮助才往下做（旧版会报 `invalid choice`）。skill 目录里自带引擎（如 `bin/openppt_race.py`）时，所有命令都用 `python "<skill 目录>/bin/<启动脚本>" <子命令>` 跑，不用系统里的 `openppt`；引擎输出（`fix`、`next`、`next_step`、`action`）里写的 `openppt <子命令> …` 也换成这个启动命令再跑。
- 本文命令在 Git Bash 和 PowerShell 里写法相同：每条命令写成一行（不用 `\` 或反引号续行），路径和带逗号的参数加双引号，原样照抄，只把 `<…>` 占位换成实际值。
- 没打印出帮助：**不要 pip 安装、升级或 `--force-reinstall`**（会改动用户的 Python 环境）。停下来告诉用户"当前 openppt 太旧，请在虚拟环境里装新版 openppt skill 包"，不要照本文硬跑。

## 1. 五步流程

### ① 写大纲（唯一事实来源，先做强内容架构再组装）
- 用户没说页数就问一次：精简 6-8 / 标准 12-16（推荐）/ 完整 18-25 页。学术类同时问学校、要不要校徽。全自动时：商业/文旅路演 **12-13 页（设 3 章）**，学术/硬科技汇报 **13-15 页（设 3-4 章）**。
```
openppt outline new --genre 路演 --pages 13 --topic "低空物流智能调度系统" -o "work/outline.json"
openppt outline check "work/outline.json"
```
- `outline check` 输出 `"ok": true` 才往下；每条 error 按它的 `fix` 改。`--genre`：答辩 / 开题 / 中期 / 基金 / 组会 / 路演 / 述职；`--mode flagship_3d|scientific` 可覆盖默认。
- **高密度内容与反同质化四大铁律（直接决定成品水准，严禁偷懒）**：
  1. **黄金章节比（拒绝半本水页）**：12–13 页稿把 `chapters` 精炼为 **3 章**（封面 + 目录 + 3 张过渡页 + **7–8 页高信息量实质内容页** + 封底，实质内容页占比 ≥60%）；若设 4 章则总页数至少 **14–16 页**（每章至少 2–3 页干货，绝不允许 12 页里塞 7 页过渡结构页、只剩 5 页单薄内容）。
  2. **版式节奏交错（相邻内容页绝不雷同）**：全稿内容页必须交错编排不同 `scene` 与条目数（2/3/4 条交替），例如：`pain_points`（3大症结剖析）→ `tech_architecture`（分层架构/空间布局 + 自绘专业示意图 `figures`）→ `method_pipeline`（4步闭环工艺/机制推演）→ `experimental_results`（多系列演进/双维实测原生图表 `data`）→ `comparison_table`（5-6行×5-6列多维矩阵对比表 `table`）→ `market_charts` 或 `ablation_study`（第二张异构原生图表 `data`，如多维横向对照或合计100%结构占比）→ `timeline_roadmap`（4阶段里程碑与量化交付目标）。严禁连续多页都写 3 条纯文字卡片！
  3. **三层硬核论据密度（拒绝口号式空话）**：
     - 每页 `title` 写**带因果机制或核心量化结论的判断句**（14–22 字，如 `"双连续复合电解质将室温电导率推升至0.86 mS/cm"`，严禁只写 `"技术优势"`、`"实验分析"` 等空洞目录词）。
     - 每条要点写 `{"head": "4-10字核心抓手", "body": "35-58字（含数字/英文约55-85字符）三层硬核论据"}`：**`body` 必须同时写出「① 具体机理/工艺/业务动作 + ② 量化指标/基线对照/增幅或边界条件 + ③ 实际效能落点」**（例如学术：`"引入15 wt% LLZTO纳米骨架锚定TFSI-阴离子，将PEO结晶度由62%压降至24%，25°C离子电导率达0.86 mS/cm（较纯PEO基线提升10.8倍）"`；文旅商业：`"沿380米临河水街布设6处宋韵非遗活态工坊与夜航花船码头，将晚间19-22点客流驻留时长由45分钟拉长至2.4小时，夜游二次消费占比提至58%"`）。严禁写 `"大幅提升系统稳定性与商业价值"` 这类空洞套话！关键论证页可加 `"takeaway": "一句话底层推论或战略启示（22-36字）"`。
  4. **三大视觉证据满配（异构原生图表 + 多维矩阵表 + 自绘专业机理/架构图）**：
     - **原生图表（`data`）**：至少 **2 页不同数据形态**（如 1 页 5-6 节点双系列增长/演进曲线或组合柱线 + 1 页 4-5 维度性能对照或合计 100% 的构成占比），绝不两页画同款单系列柱图；
     - **原生对比表（`table`）**：至少 **1 页 5–6 列 × 4–6 行真实多维对比矩阵**（含传统基线、2–3 个代表竞品/文献方案与本方案具体指标及提升幅度）；
     - **自绘专业机理/系统架构/空间动线示意图（`figures`）**：10 页以上文稿**必须至少在 1 页核心架构/机理/空间规划页**配高水准 `matplotlib` 专业示意图（写 `"figures": [{"src": "work/fig_arch.png", "from": "分层架构与数据流/多相界面机理/空间分区动线"}]`）。**实操顺序**：写大纲时先用 `matplotlib` 预绘一张 `1600×1000` 初版 PNG 存到该路径（让 `outline check` 校验文件存在，并让 `assemble --outline` 精准锁定母版里带原生图位的图文分栏版式）；第 ④ 步 `assemble` 生成 `contract.json` 后，立即运行 `openppt figure-style --contract "work/contract.json" --slide <页码> --py` 获取精确图位宽高与模板同色系调色板，精绘**多模块分层框图/双向流向箭头/多子图机理剖面/空间动线分区图**（信息饱满、字号清晰、严禁只画三个简陋空方框）覆盖同一路径！
- **常规柱状、条形、折线、面积、占比数据和对比表一律写进大纲的 `data` 和 `table`（不要画成静态 matplotlib PNG，也严禁手搓平面方框代替母版页）**：`assemble --outline` 会按稀缺组件优先级把母版里的原生图表页、原生表格页和原生配图页精准分配给对应大纲页，100% 保留人类设计师原作版式与视觉质感。
- 数字没有真实文献/报告来源的页标 `"illustrative": true`（并在页脚来源小字注明「行业测算/示意」）；`chapter` 从 1 开始。
- 页序：封面 → 目录 → [每章开头一张过渡页] → 各章内容 → 封底。两张过渡页之间必须有 ≥2 页实质内容页。
- 交互对话中：把大纲列成表（页码 | scene | 标题 | 要点数 | 图/数据/表）给用户确认后再组装。
- 学术：要校徽就运行 `openppt fetch-emblem "清华大学" -o "work/emblem.png"`。汇报论文时先运行 `openppt paper-figs "2501.12948" -o "work/paper_figs"` 提取原图，再把路径写进 `images`。

### ② 选模板（直接用 pick）
```
openppt templates suggest --outline "work/outline.json" --audience "区领导" --n 4
```
- `--audience` 写听众（区领导 / 投资人 / 消费者 / 新员工 / 评审专家），也可以写在大纲顶层 `audience`；它决定模板风格（tone：正式政务 / 暖色清新 / 科技炫光 / 学术素净 / 简约商务）。输出的 `tone_wanted.prefer` 是合适的风格，`avoid` 是要避开的（给领导、政务、茶饮、培训汇报都避开科技炫光）。还没大纲就把 `--outline "work/outline.json"` 换成 `--topic "<主题>"`（学术再加 `--mode scientific`）。命令可能要 1-5 分钟（stderr 每个候选一行进度），调用方超时至少给 400 秒。
- **输出里的 `pick` 就是推荐结果：直接用 `pick.code` 去 assemble，不用逐张翻预览图。** `pick` 和 `pick.runner_up` 都带 `code`、`name`、`class`、`tone`、`imagery`、`preview`（预览图路径）和 `reason`（写明风格为什么合适）。告诉用户选了哪套（编号、名字、风格、`reason`）和备选 `runner_up`。只有用户要换风格，或打开 `pick.preview` 一眼就不合适时，才改用 `runner_up` 或其余 `candidates`；都不合适就 `--n 8` 多看几套，或 `openppt templates list --mode flagship_3d` 看全部。大纲有 `data` 或 `table` 时，`templates suggest --outline` 已优先把带原生图表页、原生对比表页的模板排在前面（看 `why` 里的图表页/对比表页张数）；若用户点名指定某套无原生图表/对比表页的特定母版，对比页直接用该母版原生多栏对比卡片页填写，数据页可加 `--max-donors 1` 借同色系母版原生图表页，或改用 `figure-style` 绘同色系嵌入式统计图放入该母版原生图位，绝不脱离母版手搓简陋方框。
- 候选字段：`class`（A：目录、过渡页、封底都是母版原生；S：缺的由引擎用本模板页补齐或借同色系页；B：其余）、`tone`、`labels`（色系·深浅底·风格）、`imagery`（行业意象；`通用` = 不带行业意象）、`why`、`preview`、`quality_flag`。排序先看主题和风格贴合度，同一档里 A 优先。`imagery` 写「通用（X配图都在图片位，没给图时引擎自动隐藏）」的：行业照片、科技大屏截图、虚构品牌标会被自动隐藏，想保留画面就在 `pics` 里填自己的图。
- 养老、护理这类照护主题不会推荐医疗产品模板；红色党建模板只在主题点名党建时排前面。不要为了好看用 `--anchor-query` 改选意象不符的模板（养老、政务、年度总结不选科技舞台或田园农业）；贴合的候选不足时如实告诉用户。
- 组装后的渲染图里模板样图出现真人照片（尤其领导人肖像）、目录错乱、改不掉的水印：拉黑这套再换（名字写编号如 D012，或 `templates list --all` 里的 name）：`openppt templates block "<编号>" --reason "含真人照片"`（恢复用 `templates unblock`）。
- 用户自带模板：先运行 `openppt inspect-template "user.pptx" -o "work/tpl" --render`，看 `work/tpl/intro.md` 和 `work/tpl/renders/overview_grid.png`；assemble 时加 `--template "user.pptx"`（不改原文件；可用 `--slides "1,2,4,4,7"` 按页号选）。
- 整套只用一个模板（默认 `--max-donors 0`）。母版没有过渡页时，引擎先试借一张同色系真过渡页（其余页不变才借）；借不到时 assemble 在 stderr 打印「停一下」、结果里写 `pages_dropped`，**退出码 3**。这时不要往下填，三选一：换一套有原生过渡页的模板（A 类）重新 assemble；加 `--max-donors 1`；或从大纲删掉这些页再 assemble。库里带真过渡页的浅底模板几乎都是乡村振兴类：suggest 的 `why` 写着「没有原生过渡页」而你要用这套时，**assemble 之前**就把大纲里的 `section_divider` 页删掉（章节靠目录和标题编号 `numbering` 体现），省掉一次失败的 assemble。模板复核结论是「母版页合成」的，缺的目录 / 封底一律用本模板自己的页合成。
- 下载模板时引擎自动挑最快的镜像，先在 stderr 播报大小和预计时间，大文件分段下载，坏缓存会自动重下。超时报 `VAULT_DOWNLOAD_DEADLINE`（默认 300 秒）时重跑同一命令；网络慢时把环境变量 `OPENPPT_DOWNLOAD_DEADLINE` 设成 900 再跑。

### ③ 配色（默认保留模板原色）
- 用户没提换色就跳过本步。用户要换色：先出色卡 PNG 给用户挑：
```
openppt palette --suggest --topic "低空物流智能调度系统" --stage dark --count 4 --swatch "work/palettes.png"
openppt palette --seed "#1E6FD9" --variant all --swatch "work/palettes.png"
```
  第二条用于品牌色或校色。`--stage`：学术模板 `light`，深色旗舰 `dark`。用户选定后 assemble 加 `--color-scheme <key>`。先看效果：`openppt palette --apply "work/assembled.pptx" --name <key> -o "work/try.pptx"`，再 `openppt render "work/try.pptx" -o "work/try_png"`。严格品牌色阶：rewrite_spec 顶层写 `"style": "eva:#1E3A5F"`。色板名写错会报错并列出可用名，照着改。

### ④ 组装 + 填写
```
openppt assemble --outline "work/outline.json" --anchor-query <code> -o "work/assembled.pptx" --contract "work/contract.json" --spec-template "work/spec_template.json"
openppt render "work/assembled.pptx" -o "work/scaffold"
openppt render "work/assembled.pptx" -o "work/slotmap" --slot-ids
```
- `<code>` 是 ② 的 `pick.code`；按需再加 `--color-scheme <key>`、`--template "user.pptx"`、`--max-donors 1`。assemble 在 stderr 每 30 秒打一行心跳（下载模板可能要几分钟），调用方超时至少给 600 秒，不要中途杀掉。
- 自己画图（大纲 `figures`）必须先拿图位样式，对每个放 matplotlib 图的页运行：
```
openppt figure-style --contract "work/contract.json" --slide <页码> --py
```
  把打印的 rcParams 代码块原样贴在画图脚本最前面（已按图位尺寸设好 figsize、dpi、≥14pt 坐标轴字、模板主题色、文字色、透明背景、相框留边）；遵守它给的上限（纵轴刻度、横轴类别、系列数），数据更多就拆图或 swap-slide 换大图位的页。保存时不加 `bbox_inches="tight"`，覆盖大纲 `figures` 里的同一路径，spec 写 `"pics": {"<i>": {"src": "<该路径>", "fit": "contain"}}`。不加 `--py` 输出 JSON（每个图位的 `pic` 序号、`palette`、`frame_insets_pt`、`advice`）。
- 写文案前先看 `work/scaffold/overview_grid.png`；填 spec 时逐页对照 `work/slotmap` 的槽位编号图：黄框是文字槽（「槽位id 角色<=字数 卡k」），灰色带 × 是默认隐藏，蓝色 sync 是跨页同步槽，橙 `pic i` 图位，绿 `chart i` 图表，紫 `table i` 表格。
- 先看输出的 `scaffold_review` 和 `outline_fit`：`page_dropped` → 换模板或改这页 scene；`slots_extra` → 多出的槽放进 `hide_slots`；`slots_short` → 合并要点、拆页或 swap-slide；`photo_slots_extra` → 补图或放进 `hide_pics`；`chart_without_data` → 大纲补 `data` 或放进 `hide_charts`；`toc_needs_clone` → 填 `drop_entries.extra`；`divider_style_mismatch`、`template_page_reused` → 运行它 `fix` 里的 swap-slide 命令。
- 风格突兀、结构装不下内容的页，写文案前就换掉（直接改 assembled.pptx、contract、spec_template，返回 `new_slide_spec_template`）：
```
openppt swap-slide "work/assembled.pptx" --contract "work/contract.json" --slide <页码> --scene comparison_table --spec-template "work/spec_template.json"
```
- swap-slide 不换回用过的版式；校验不过的候选自动撤回换下一个，全部不行报错（exit 3）、原稿不变。`--scene` 在本模板找不到时自动试相近场景，学术模板再试同色系兄弟模板的同场景页，输出里的 `scene_fallback` 说明换成了什么（借来的页带那套的页眉，渲染后看一眼）；`numbering.content_titles` 会自动改成新页的标题槽。已经开始填 `rewrite_spec.json` 后再换页，加 `--spec "work/rewrite_spec.json"`：已填内容按角色搬到新页，`carry_over.unplaced` 是放不下的，`carry_over.still_to_fill` 是还要补写或隐藏的槽。同一页换两次都不合适就换模板。
- 把 `spec_template.json` 复制成 `rewrite_spec.json` 再填，所有顶层键（`numbering`、`sync_groups`、预填的 `hide_slots` / `hide_pics` 等）都保留，不自创字段名。每页以 `_` 开头的键是只读说明，原样留着、不要改：`_outline` 本页大纲；`_slot_info` 每槽一行「角色 | <=字数 | 卡k | 配 对应槽」；`_cards` 按阅读顺序列出卡片槽；`_title_plan` 标题位用法；`_chart_guide` 图表 title / unit 写在哪；`_ghost_text` 标题背后的渐隐装饰字；`_scene` 本页对应的模板页。角色：title 标题、subtitle 导语、heading 卡片小标题、body 正文、number 数字、label 小标签、chart_label 图上标注（数字或 2-6 字）、caption 图注；nav、footer、meta、fixed 不用填。每页遵守以下 10 条：
  1. 每个槽位初始都是模板原文：改成本稿内容，或写 `""` 并放进 `hide_slots`。原文留着会被判为残留。
  2. `<必填：…>`（`must_fill` / 顶层 `must_fill_sync`）是模板署名或样例人名：写本稿信息（汇报人、单位），或隐藏。
  3. **先读每个槽位 `[...]` 里的字数上限**（如 `1行<=8字`），写完去掉 `[...]` 前缀。母版标题位普遍只放 4-9 字，这是常态：标题位写从大纲标题按原字序取的完整词（4 字槽写「核心壁垒」，不截成残词），完整的一句话结论写进 `_title_plan.headline_slot`；没有 headline_slot 就在本页加 `"headline": "完整结论"`。标题写长了或写了 `headline`，引擎先放进本页空着的 headline / 导语 / 副标题位；都放不下时 `spec_warnings` 给出可照抄的改法（某正文槽首行写法 / swap-slide 命令 / 删掉 headline），照做。整句标题写进主标题槽，不要拆一半到 `_ghost_text` 点名的装饰字槽（那个槽默认隐藏）。
  4. **标题不要手写章节编号**（`01.`、`一、`），引擎按 `numbering` 自动加。目录条目、过渡页章节名、导航栏页签已按大纲预填（导航高亮由引擎按本页 `chapter` 自动移到本章），不要改；`目录`、`CONTENTS`、`01` 这类不带 `[...]` 的预填值原样保留。
  5. 过渡页副标题、英文小字里还带模板名或模板原主题（如「XX 答辩模板」「BUSINESS REPORT」）的，改写成本章内容或写 `""` 隐藏。英文小字只写对应中文的英文翻译，不会译就隐藏。
  6. 拆字标题（多个单字框合成一个主槽）只在主槽写完整短语。封面 2-4 字的大号艺术标题位只写一个能单独成立的完整短名称（品牌名、项目名，如「山野茶事」「垃圾分类」），绝不拆词；其余标题引擎自动移到下方标题行或副标题行。
  7. 要点按大纲顺序写进并列槽位：第 k 条写进 `_cards` 的第 k 张卡，head 和 body 写进同一张卡的一对槽（「配」指向的槽）。卡片比要点多：把多出那张卡的槽（标题、正文、编号）**全部**放进 `hide_slots`，引擎删掉这张卡的边框、图标，剩下的卡重新居中；只藏一半会留下空卡。卡片不够就合并要点或 swap-slide。一页的内容位藏掉一大半（`slots_mostly_hidden`）就换页。**严禁在卡片正文槽里只写一两句短空话留下半张白板（`empty_area`）：每个 `body` 槽必须把大纲的三层硬核论据（具体机理/动作 + 量化指标/基线对照 + 效能落点）写满到该槽 `[...<=N字]` 上限的 75%–95%**；页面底部有独立结论条槽位（或大纲有 `takeaway`）时把一句精炼底层推论填进去。
  8. 图片：`pics.<i>.src` 写大纲里的真实图片路径；填不了的图位放进 `hide_pics`（还留着 `<FILL_…>` 占位的图位引擎会自动隐藏并给 warning）。同组兄弟图位（`sibling_group_id`）一起换或一起隐藏；文字排在图旁边的页没有图就 swap-slide，不要藏图留半页空白；占位徽标（`brand_or_badge`）没有用户的真 logo 就隐藏。模板的科技大屏截图、虚构品牌标在没填图时自动隐藏；隐藏后留了空洞就按 review_list 用 swap-slide 换页。故意保留某张模板图就在本页写 `"keep_pics": [<i>]`（只给检查器看）。
  9. 校徽：rewrite_spec 顶层写 `"emblem": "work/emblem.png"`（用户校徽 / 单位标志，每个 logo 位置换一枚）；没有就写 `"emblem": "hide"`（去掉模板自带的校徽、印章和学校 / 公司字标组合，封面、封底一起）。不写等于 `"keep"`：只有用户自己的模板、标志就是用户单位的才保留。`rewrite --emblem` 会写进 spec 顶层，`score` 也收 `--emblem`。配图预填了 `"blend": "cutout"` 或 `"fit": "contain"` 的不要改；生成配图时锁定背景色与页面底色一致。
  10. 数字：`charts.<i>` 填大纲的 `data`（不留 0、不留模板样例数），`tables.<i>` 填大纲的 `table`；不需要的放进 `hide_charts` / `hide_tables`。全文不用中间点「·」。
     - 写法：`"charts": {"0": {"chart_type": "auto", "unit": "亿元", "categories": ["Q1", "Q2"], "series": [{"name": "营收", "values": [1.7, 2.1]}]}}`，键名照 spec_template 预填的写。
     - `chart_type` 不写（等于 `"auto"`）：模板图表只在类型适合数据时保留（饼图 / 环图只用于合计约 100% 的占比，折线只用于时间序列），否则引擎按模板配色重画成柱状或条形并写进 `spec_warnings`。auto 的数据页在柱 / 条之间交替（保留的模板柱图也算），同一页的几个图保持同一方向。写了 `chart_type` 的图引擎不改：4 页都写同一种会得到 `chart_monotony` 建议。
     - 坐标轴步长、范围、单位、图例和模板的辅助系列由引擎按你的数字重配；要显示的系列全写上并各写 `name`（不会被丢）。线宽至少 2.25pt；系列颜色在图背后的底色上太淡时换成看得清的主题色（`spec_warnings` 写明新颜色），想自己定就写 `"colors": ["#…"]`（照用，只提示）。模板的百分比格式用在非小数数据上会改回常规。`spec_warnings` 建议更短的类别名时照抄它给的 `"categories": [...]`。图表标题不写「示例」「示意」，数据性质写进页脚来源小字。
     - 图表的 title / unit 按本页 `_chart_guide` 写。一页两个图表：大纲 `data` 写成列表，第 k 组对应第 k 个图表；只写了一组，多出的放进 `hide_charts`。
     - 表格行数多于模板时 rewrite 复制模板数据行加行（最多 14 行）；还放不下，照 `spec_warnings` 拆到下一页。
- `sync_groups`（导航、页脚、页眉标签）每组只写一次，引擎复制到每一处。要改文字颜色就写 `{"t": "文字", "col": "FFFFFF"}`。

### ⑤ 检查与修改循环（不清零不交付）
```
openppt rewrite "work/assembled.pptx" --spec "work/rewrite_spec.json" --contract "work/contract.json" --render-dir "work/renders" -o "work/final.pptx"
```
- `rewrite` **没有 `--mode` 参数**（模式取自 contract）。`--emblem` 与顶层 `"emblem"` 同义。报 `SPEC_PAGE_MISMATCH`（exit 1）：某页 spec 是按别的模板页填的，用这次 assemble 的 spec_template 重填那页，或对换过的页运行 swap-slide 加 `--spec`；不要手改 `_scene`。
- 先看 `spec_warnings`：写着「写进去后只有 X pt…」的照它加 `"sz"` 或缩到字数上限（结果顶层的 `text_below_gate` 列出全部这类条目）；导航、校徽、图表改型的说明看一眼即可。
- 再读 `delivery_status`（`hard_list`、`review_list`、`advice_list` 都在 `delivery_status` 字段下面）：rewrite / score / audit 的退出码等于 `delivery_status.exit_code`（有的 shell 把非 0 退出码一律显示成 1，以 JSON 为准）。`quality_score.score` 只有在 `delivery_status.review_list` 为空时才可能到 9.0 以上；还有任何一条待改项就封顶 8.9；一半左右的页都有待改项时封顶 6 上下。`delivery_status.advice_list` 是建议项（如 `chart_monotony`），不挡交付。rewrite 在 stderr 打印每一步用时，评分那步最久，调用方超时至少给 600 秒。
- `blocked`（exit 2）：逐条读 `delivery_status.hard_list`（`slide` / `code` / `msg` / `fix`），**只按 `fix` 改对应那一页**，然后从 `assembled.pptx` 重跑 rewrite。
- `visual_review_required`（exit 5）：逐条读 `delivery_status.review_list`，按每条 `fix` 改（写明了槽位、spec 键或完整的 swap-slide 命令），改完重跑，再打开这些页的 `work/renders/slide_00K.png` 确认改好了。低对比页（`low_contrast_text` / `unreadable_text`）一定打开渲染图亲眼看。
- `below_quality_gate`（exit 4）：按 `quality_score.repair_actions` 修改，直到 `quality_score.score ≥ 8.0`。
- `visual_unverified`（exit 0）：没渲染成功（需要 PowerPoint 或 LibreOffice）。有 `render_error` 时按 `next_step` 做：渲染器出错就关掉 PowerPoint 重跑一次；本机没有渲染器就照样交付，但告诉用户成品没经过渲染核验。LibreOffice 叠字是缺展示字体：先 `openppt fonts --sync`。
- `deliverable`：再看一遍 `work/renders/overview_grid.png` 逐页确认：页面结构对不对；有没有半页空白、空卡片、左右栏高低不齐；文字拥挤、截断、对比度低、被线条压住；模板样图、旧校徽没换掉，或图表看不清、千篇一律。
- 只改文字：改 spec 后直接重跑 rewrite。增减页或改 scene：重新 assemble。同一个问题改了两轮还在：swap-slide 换页，或换模板；不要靠删用户内容、改 contract 绕过检查。
- 单独复核成品：`openppt score "work/final.pptx" --contract "work/contract.json" --spec "work/rewrite_spec.json" --render-dir "work/renders"`（学术稿加 `--mode scientific`；校徽设定不在 spec 里时加 `--emblem hide` 或校徽路径）。`openppt audit` 也收 `--contract` / `--spec`。

## 2. 审美要点
- 颜色克制：默认用模板原色；要换色就整套换。只用一个强调色，只给关键数字或结论，每页 1-2 处；红绿只表达图表含义。
- 对比度：正文 ≥4.5:1，18pt 以上标题 ≥3:1；深底浅字，浅底深字。
- 文字密度：每页 2-6 条要点，每条 ≤60 字且不超过槽位上限；放不下就拆页，不缩字号硬塞。卡片写满，不留半张空卡。
- 一页只讲一个结论：标题（或 headline）直接写结论，要点、图片和数据都为它服务。
- 图表：一页一种读法，相邻数据页换着用柱、条、环、面积图；图上文字投影能看清；不在标题里写「示例」。
- 图片只用和内容相关的真实图片（长边 ≥800px），不拉伸、不重复；没有合适的图就隐藏图位，不留模板样图。
- 全稿统一：页眉、导航、背景明暗一致；目录页、封底用母版原生页；页眉章节标签和导航名都用目录里的章名。
- 数据可信：每个数字有来源；示意数据在页脚来源小字注明「示意」，不写进标题。

## 3. 常见报错 → 怎么改（每条都先照它的 `fix` 做）

| code | 意思 | 怎么改 |
|---|---|---|
| `outline_mismatch@Sxx`（`:page_dropped@Pnn`） | 成品和大纲对不上：标题、要点、图表或表格没进页，某页被丢掉 | 按 `fix` 改 spec 那一页；page_dropped 就 swap-slide 或换模板重新组装 |
| `toc_number_mismatch` / `divider_number_mismatch` / `title_prefix_mixed` | 目录、过渡页、标题前缀的章号不一致 | 恢复 spec 预填的编号和 `_chapter` 值，删掉手写章号，交给 `numbering` |
| `toc_chapter_not_in_body`（硬，挂在目录页） | 目录某章在正文里找不到 | 往 `fix` 列出的 nav_tab 槽写章名；或 `numbering` 写 `"title_prefix": "chapter"`；或大纲补过渡页后重新 assemble（加 `--max-donors 1`） |
| `vendor_leak` / `template_text_leak` | 模板商标记 / 原模板文字残留 | 改写该槽位或写 `""` 并放进 `hide_slots`；版式、形状名里的：`openppt sanitize "work/final.pptx"` 后复核，还在就 swap-slide |
| `must_fill_unfilled` | 还有没填的 `<必填：…>` | 写本稿信息（同步组改 `sync_groups`），用不上就隐藏 |
| `unreadable_text` / `low_contrast_text` / `text_overflow` | 对比度低 / 文字溢出 | 打开渲染图：看不清就写 `{"t": "…", "col": "FFFFFF"}`（深底）或 `"1F2937"`（浅底）；文字缩到上限内或拆页 |
| `small_body_text` / `small_title_text` / `small_table_text` | 正文 <11.5pt、标题 <16pt、表格 <10.5pt | 照 `fix` 原样写 `"sz"`（"t" 不变就只加字号）；给了字数或行数上限就先缩到上限内；标题放不下就把结论写进 headline，还放不下拆页 |
| `empty_area@Sxx` | 版面半空：隐藏图位留洞、卡片只写了上半截、大块空白 | 按 `fix` 给图位放图，或把它点名的槽写满（有字数上限）；没有内容就运行 `fix` 里的 swap-slide 换紧凑版式 |
| `omitted_content_photo` / `image_not_in_outline` / `image_not_used` | 图位还是模板样图 / pics 和大纲的图对不上 | 填真实图片或放进 `hide_pics`；大纲补 `figures` / `images` |
| `chart_axis_unreadable` / `chart_data_invisible` | 刻度标签叠在一起（真叠字才是硬项，挤但读得出是待改）/ 数据画在透明系列里，图上一片空白 | 用当前引擎重跑 rewrite；这张图不在 spec 里就在 `charts.<i>` 填大纲 `data`，不要就放进 `hide_charts` |
| `chart_axis_range` / `chart_legend_unfilled` / `chart_category_crowded` / `chart_font_small` | 轴范围不合数据 / 图例有没填的模板系列 / 类别标签挤 / 图上字 <8pt | 照 `fix`：检查数值单位、给每个系列写 `name`、照抄它给的较短 `"categories"`，重跑；`chart_font_small` 运行 `fix` 里的 swap-slide 换大图位 |
| `chart_series_low_contrast` / `chart_number_format` | 系列颜色和背后底色太近或线太细 / 模板百分比格式把 2.1 显示成 210% | 在 `charts.<i>` 填大纲 `data` 后用当前引擎重跑 rewrite（自动修）；颜色想自己定就照 `fix` 写 `"colors"` |
| `chart_too_small` | 一页多图隐藏了一部分，只剩一张小图 | 运行 `fix` 里的 swap-slide 换单张大图的版式，或把其余图表位填上真实数据（不要隐藏） |
| `chart_monotony`（建议项） | 3 页以上图表同类型同配色 | 在 `advice_list`，不挡交付；有余力就按 `fix` 给点名的页改 `chart_type`（如 `progress_bar_2d`、`bar_3d`、`doughnut_2d`），或删掉 `chart_type` 交给 auto |
| `chart_data_error` / `duplicate_chart_data` / `chart_category_mismatch` | 图表全是 0、两页数据相同、类别和大纲对不上 | `charts.<i>` 填大纲 `data`，类别照 `fix` 写 `"categories"` |
| `sample_marker_visible` | 标题或图表标题里有「示例」「示意」「sample」，或残留 `<FILL_…>` | 照 `fix` 写去掉字样的标题；数据性质写进页脚来源小字 |
| `template_emblem_kept` | 封面 / 目录 / 封底留着模板自带的校徽、印章、学校字标 | 顶层写 `"emblem": "<校徽PNG路径>"`，没有就写 `"emblem": "hide"`；已写了还报就照 `fix` 隐藏那个图位或 swap-slide |
| `template_sample_image_kept` | 设备样机里还是模板截图，或屏幕图藏了、空外框还在 | 给 `pics.<i>.src` 换自己的图，或把截图和外框一起放进 `hide_pics`；故意保留写 `"keep_pics": [<i>]` |
| `title_truncated` | 封面大字只显示半个词，或标题中间被删词 | 大字槽写一个能单独成立的整词，其余写第二个标题槽，完整题目放副标题，不拆词 |
| `text_wall` | 整页密排小字，没有图、表、卡片分层 | 每页 3-5 条要点、每条 ≤30 字，细节拆到下一页（大纲加页）；或运行 `fix` 里的 swap-slide 换卡片版式 |
| `table_font_mixed` / `parallel_size_mixed` / `text_spread` | 表格个别格子、并列条目里某一条被单独缩小 / 两端对齐把字拉散 | 把被缩小的格子、条目写短到和同组一样长，不要逐个写 `sz`；长数字串、英文串前加 `\n` |
| `toc_order_mismatch` | 目录章序和正文章序对不上 | 目录条目按大纲章序写，或调整大纲页序后重新 assemble |
| `slots_mostly_hidden` | 一页的内容位大半被隐藏，表格线、步骤框空架子还在 | 运行 `fix` 里的 swap-slide 换内容位和要点数相近的版式，或把要点写进这些槽位 |
| `ghosted_text` / `shape_crosses_text` | 两段字叠成重影 / 装饰线、弧线穿过文字 | 照 `fix`：一个槽放进 `hide_slots`、另一个写完整，或两段都缩短；去掉本页 `"headline"`；不行就 swap-slide |
| `header_not_in_toc` / `nav_toc_mismatch` / `nav_active_mismatch` | 页眉章节标签不是目录章名 / 导航名和目录不一致 / 导航高亮不是本页所属章 | 照 `fix` 把 `slots.<sid>` 写成目录章名（导航槽在 `sync_groups` 写一次）；高亮错位就核对大纲这页的 `chapter` 后重跑 |
| `toc_sparse` | 目录项只占半页 | 运行 `fix` 里的 swap-slide 换目录页，或调整章数对上模板的目录位 |
| `donor_style_clash` | 借来的页（多是封底）字体、配色和本套不搭 | 运行 `fix` 里的 swap-slide 换本套的页，或删掉这页重新 assemble |
| `scene_mismatch` / `hollow_slide` / `cloned_dense_section_divider` | 页面结构和内容对不上 / 整页空 / 过渡页是密集页克隆 | 运行 `fix` 或 `action` 里的 swap-slide 命令；换不到就换模板 |
| `split_title_chars` / `middle_dot` | 拆字标题逐框填字 / 文字里有「·」 | 只在主槽写完整短语；「·」改成「｜」 |

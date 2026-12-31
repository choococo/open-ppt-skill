---
name: open-ppt
description: 100% 本地化、零 Node.js、零外部 API 依赖的原生可编辑 PowerPoint (.pptx) 生成、美化、复刻、预览与质检工作流。适用于制作 PPT、演示文稿、方案汇报、发布会、架构图、信息图、海报，或编辑/美化/转换 .pptx/.pptd 文件（Create, edit, replicate, preview, validate, and export native editable PowerPoint presentations locally）。默认同时交付自包含的 PPTD v2 工程目录（.pptd + pages/ + media/）与本地导出的可编辑 .pptx（支持淡入或平滑切换）。
license: MIT
compatibility: Python 3.9+ (python-pptx, PyYAML, Pillow, matplotlib). 100% offline capable, zero Node.js required; LibreOffice optional for slide image QA.
metadata:
  version: "0.1.0"
  tags:
    - ppt
    - pptx
    - presentation
    - slides
    - pptd
    - local-first
---

# OpenPPT — 纯 Python 本地演示文稿 Skill

`open-ppt` 是一套 **100% 本地运行、零 Node.js、零外部 API 依赖** 的 AI 演示文稿工程化工作流，由 PPTD v2（YAML/JSON 中间件）、内置纯 Python 可视化编辑器（`openppt serve`）、确定性 Lv.1 设计规范检查器（`openppt validate --design`）与原生 OOXML PPTX 导出引擎（`openppt export`）组成。

**默认交付物（除非用户明确只要 PPTD）：**
1. 自包含的 PPTD v2 工程目录（`<deck>.pptd` + `pages/*.page` + `media/*`）；
2. 本地通过 `openppt export` 导出的原生可编辑 `.pptx` 文件；
3. 全页缩略图总览图 `overview.jpg`（本机有 LibreOffice 时由 `openppt images` 或 `openppt score --render` 自动生成并放到工程目录顶层，便于一眼审阅全稿排版与视觉节奏）。

## 调用方式
若已安装到 `PATH`，直接运行 `openppt ...`；否则调用内置免安装入口：
```bash
python3 <skill_dir>/scripts/run_openppt.py <command> [args...]
```

## 标准工作流

### Step 0：检查本地运行环境
仅需 **Python 3.9+**（`python-pptx`、`PyYAML`、`Pillow`、`matplotlib`）——无需 Node.js、无需浏览器内核、无需任何云端 API Key。若本机安装了 LibreOffice（`soffice`），可用于 `openppt images` 渲染缩略图做视觉质检。

### Step 1：按需读取设计路由与核心规范（避免长会话上下文膨胀）
先完整阅读用户提供的原始资料，再按任务复杂度**按需**读取，**严禁动笔前一次性通读全部 7 份规范文档**：
- **极速路径（常规新稿 / ≥6 页批量生成，首选）**：只需读 `reference/pptd-quickref.md`（含 `DeckBuilder` 预制组件签名）+ `reference/visual-composition.md`（含场景选用路由表）即可动笔；
- **客户方案 / B2B 验收稿**：再加读 `reference/solution-deck-guide.md`；
- **美化旧 PPT / 深度精修**：再加读 `reference/design-director-review.md` 与 `reference/design-principles.md`；
- **终审认证评分**：按需读 `reference/scoring-rubric.md`；
- 其他按需参考：`reference/slide-design-router.md`、`reference/narrative-frameworks.md`、`reference/aesthetic-systems.md`、`reference/visual-assets-and-templates.md`。

### Step 2：视觉宪法（`spec_lock`）、分镜规划与脚手架
1. **先锁 10 行轻量 `spec_lock`（动笔前定调，保证全稿高度统一）**：在分镜开头先写清 4 件事：① 选用主题（从 31 套 `$token` 主题选 1 套，如 `swiss-ikb` / `consulting-clean` / `editorial-ink`）；② 视觉 DNA（如“深色封面 + 暖白内页、发丝线分隔替代盒子墙”）；③ **语义色分工**（`$primary` 只标核心引擎/主焦、绿标 PASS/增长、红标 FAIL/风险，严禁彩虹乱配色）；④ 统一配图画风 `deck_rendering`（若有生图，全稿共用同一媒介与 HEX 色锚）。
2. 为每页写一句分镜：“先看 [具体证据]，再 [判断或决定什么]”。阅读任务变化时必须切换构图，严禁整套稿子用同一模板套到底。
3. **≥ 6 页新稿/重构稿强制单脚本批量生成（提速 3–5×）**：**严禁逐页串行手写 20–30 个 `.page` YAML 文件**；改为编写 **1 份 `build_deck.py`**（调用 `openppt.layout.DeckBuilder` 与预制组件 `add_before_after_split` / `add_feature_detail_split` / `add_architecture_layers` / `add_hero_plus_side_thumbs` / `add_gallery_3col` / `add_wireframe` / `add_swiss_*` / `SOL-01..06`），一次执行 `python3 build_deck.py` 毫秒级生成全部页面，彻底避免手算坐标错位与 20+ 轮写文件延迟。仅 1–5 页微调或基于模板起步时使用：
   ```bash
   openppt init --template consulting-clean --output /abs/path/my-deck --title "演示标题"
   ```
4. 若为**优化或美化已有 `.pptx`**，先反向导入，并明确区分**保真美化模式**（锁定原文一字不改）vs **全案重构模式**（默认：去 AI 味、重构版式）：
   ```bash
   openppt import-pptx /abs/path/source.pptx --output /abs/path/my-deck
   ```
5. **人工协同底线（Human-in-the-loop）**：如果用户已在 OpenPPT Studio 中手动改过页面，后续 AI 修改前必须先从磁盘重新读取最新的 `.pptd`、`pages/*.page` 与 `.pptd-studio/ai-requests.json`，**严禁直接覆盖用户手改过的页面**。

### Step 3：高质感页面编写（反 AI 味与保真红线）
- **五层拆解（守 1 · 求 2 · 目标 3）**：先将每页内容拆解为 `role: title | viewpoint | label | body | note`。
- **3 秒眯眼焦点测试（1 主焦 + N 退让）**：任意一页离屏眯眼看，3 秒内必须能锁定 **1 个唯一视觉焦点**（反白 `$primary` 主焦块、48–72pt 核心数字、高对比主图表或全出血主视觉），其余模块主动退让为 `$surface` / `$muted`。页标题 → 模块标题 → 正文 → 脚注必须拉开字号、颜色与修饰层级。底部 `Takeaway Bar` 整稿 **≤ 30%**（绝不连续超过 2 页），每 3–4 页浅底内容页穿插 1 页深色/`$primary` 反白强调页或过渡页。
- **杜绝卡片墙、模板复读、跨页素材复读与 AI 套话**：带框卡片页 **≤ 25%**，产品全景与系统架构优先有向流向图或开放构图（严禁 30 个等大圆角盒平铺无箭头）；**严禁连续两页以上使用等宽三栏/四栏/宫格排版**；**同一张截图全稿最多出现 1 次**，同一组卖点数字只在 1 页主战场展开，**同页严禁图表与表格 100% 重复同一组数据**；页眉右上角胶囊按需使用（无状态区分时不强塞，避免与眉标重复）；严禁卡片顶部 3–6px / 左侧 4–6px 彩色粗条、无意义发光渐变与重阴影，以及与产品无关的占位图库照。删掉空泛四字套话，**严禁标题、副标题、底栏三处复读同一结论**。单文本框内避免用 Unicode `•` 混排中英文首字（防 LibreOffice 字体回退导致圆点与行距错乱），优先用独立条目、`— ` 或编号。
- **数据与业务规则零篡改护栏**：原文中的**数字、目标值、时间节点与公司规定**一个字不许擅自篡改或编造；基于原文做的**衍生计算**（如同比百分点、合并占比）必须在 `notes` 或交付说明里**附上算式**；AI 新增的**业务建议或规则**严禁冒充既定事实写进正文，必须单独发给用户确认或显式标注 `[建议项]`。
- **全语义 `$token` 主题化**：统一定义 `theme.colors`（`bg`、`surface`、`surface2`、`primarySoft`、`border`、`text`、`muted`、`primary`、`accent`）并以 `$token` 引用，确保 Studio 23 套浅/深色主题一键换肤无暗色隐身。
- **信号优先图标、原生真表真图、原型线框与复合积木**：
  - **信号优先矢量图标（Signal-Only）**：仅在需要快速视觉辨认（状态、动作、类别映射）时使用离线 FA7 图标（`elementType: icon` / `sb.add_icon([x, y, 18, 18], "fas:...")`），全稿统一实心或线框风格；**文字已清楚时主动留白，绝不堆无信息价值的装饰图标与无意义英文/拼音**。
  - **真表格 / 真图表红线（禁形状拼假表）**：凡属明细对照、矩阵评估或 ≥ 3 组数值对比，一律使用原生 OOXML `elementType: table` 或 `elementType: chart`（`bar`、`line`、`pie`/`doughnut`、`area`、`radar`、`waterfall`、`funnel`、`sankey`），**严禁用 `shape + text` 拼假表格或假图表**；优先呈现同比/目标/占比变化等**防追问对比视角**，而非重复孤立总额。
  - **双轨配图与零配置批量采集（`openppt fetch-image`）**：封面与 2–3 个关键章节页需要视觉图时，优先用内置零配置命令 `openppt fetch-image --batch queries.json -o media/` 并行采集免版权高清图（自动走 `Pexels → Openverse → Wikimedia Commons`，过滤商业可用协议并记录 `media/image_sources.json`）；概念插画/封面可用宿主生图工具按统一 `deck_rendering` + HEX 材质锚定 + 40% 标题安静区生成；**搜不到/无网络立刻放弃绝不硬凑**，自动降级为内置本地素材包（2,163 枚离线 FA7 矢量图标 `add_icon`、3 套纯 `$token` SVG 底纹、`add_wireframe` 原型线框）或 **瑞士风无框发丝线版式**。原始产品截图可用 `openppt frame` 纯 Python 无损装裱。
  - **多图排版与 5 类纯 `$token` 抽象线框**：结合真实截图或免版权图使用 `add_hero_plus_side_thumbs`（左 1 大 + 右 2 小）、`add_gallery_3col`（3 列顶图画廊）、`add_portfolio_4col`、`add_list_plus_collage`、`add_showcase_1plus4`；缺真实截图时用 5 类纯 `$token` 线框（`add_wireframe("saas-window" | "mobile-frame" | "terminal-cli" | "audit-report" | "split-diff")`）替代空盒子。
  - **丰富复合业务组件与双栏对比**：打破单调等宽双栏，按内容组合选用 `add_before_after_split`（痛点旧态→指标跃迁胶囊→方案新态）、`add_feature_detail_split`（左 34% 深色锚点柱 + 右 66% 无框发丝线要点）、`add_architecture_layers`（3–4 层横向架构分层+向下箭头）、瑞士风无框发丝线（`add_swiss_cover` / `add_swiss_statement` / `add_swiss_kpi_tower` / `add_swiss_duo_hairline` / `add_swiss_wide_hero` / `add_swiss_split_closing`）与客户方案 `SOL-01..06`（状态胶囊支持 `tone="auto"` 自动红 FAIL / 绿 PASS 语义色 + 柔和阴影 `shadow=True`）。
  - **程序化布局引擎（`openppt.layout`）**：高密页优先使用 `DeckBuilder` / `SlideBuilder`（`add_chrome`、`add_scrim_hero`、`add_frosted_panel`、`add_icon`、`add_chart`、`add_table`、`add_wireframe`、`add_check_matrix`、`add_evidence_verdict_split`、`add_pass_fail_case`、`add_cross_material_flow`、`add_audit_result_sample`、`add_portfolio_4col`、`add_list_plus_collage`、`add_showcase_1plus4`、`add_flow_5step`、`add_layered_arch`、`add_kpi_band`、`add_stacked_roadmap`、`add_takeaway_bar`）配合纯 `$token` SVG 纹理（`grid-subtle`、`corner-glow`、`editorial-frame`），减少手工算坐标出错。
  - **客户方案类演示稿强制前置流程（见 `reference/solution-deck-guide.md`）**：写分镜前先基于真实代码/文档建立**业务检查项清单**（标注 `已实现 / 脱敏模拟 / 建议项 / 待确认`）；每项检查交代「对象、材料、核验点、结果/证据」，重点案例展示「通过 vs 未通过、判定依据、缺失材料与补证建议」；关键实体（IP、时间戳、规则阈值）必须上屏不得只写进 `notes`；实景照片仅限封面/场景引入/过渡，严禁多页重复“半页照片 + 两段短文”。

### Step 4 & 5：一键构建（校验 + 评分 + 导出 + 增量渲染 `overview.jpg` + Studio 预览）
**优先使用 `openppt build` 单次流水线**（1 次 `validate` → 1 次 `score` → 1 次正式 `.pptx` 导出 → 1 次页级增量渲染并输出顶层 `overview.jpg` → 自动后台拉起/热切换 Studio，彻底省去重复导出与全量重渲染）：
```bash
# B2B 产品介绍 / 方案 / 评审 / 独立阅读稿默认 --genre report（仅现场演讲用 keynote，轻量汇报用 consulting）
openppt build /abs/path/my-deck --genre report --rubric v3 --transition fade --serve
```
（如需 PowerPoint 平滑切换可传 `--transition morph`；如需高精 150 DPI 渲染可加 `--hq`；如需单独重跑评分/视觉打分合算可调用 `openppt score ... --visual ... --strict-delivery`。）

- **极速视觉质检（杜绝主会话看图 TTFT 雪崩）**：
  - **≥ 10 页长稿严禁在主会话逐页读取全部 PNG**；主会话先读 `score-report.md` 机审报告与 **1 张 `<工程目录>/overview.jpg`**，仅针对报错/告警页抽查单页 PNG；如需对全部页面逐页做 100 分制视觉打分，**必须委托独立只读子代理看图并返回纯文本分数与 Top 5 修复页码**。
  - 默认单评快速闭环；仅在用户明确要求「认证/终审」时启用 `--visual-a/--visual-b/--visual-c` 双评仲裁与普通页双方案试排。
- **硬性交付门禁（`validate 100/100` ≠ 可交付）**：交付前必须核对 `score-report.md` 顶部的 **`交付判定`**：只有同时满足 `卫生门禁 PASS` + `客户方案内容检查 S0–S10 无 FAIL` + `已完成看图视觉打分（非待看图）`，才可作为正式成稿交付（可用 `--strict-delivery` 强制拦截）；若仍存在未解决的 `S9`/`S10`/`A2.3` 或未完成视觉评分，**必须在交付回复顶部显式标为 `⚠️【待复核稿】`** 并逐项列出未解决页码。
- **B2B 阅读稿体裁与增量复跑**：`A2.2` 与 `A2.3` 必须 `PASS`；定向修改 1–2 页后再次运行 `openppt build`，引擎会自动命中页级 SHA-1 增量缓存，仅重渲染变动页（约 3 秒完成）。
- **交付默认动作**：交付回复中必须同时给出 **PPTD 目录、`.pptx`、`overview.jpg` 全页总览图绝对路径链接** 以及可点击的 `http://127.0.0.1:55173/` 实时预览链接（无 LibreOffice 时说明跳过渲染并提示用 Studio 缩略图栏总览）。

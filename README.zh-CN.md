# open-ppt-skill（`openppt`）

[English](README.md) | [简体中文](README.zh-CN.md) | [**在线体验 OpenPPT Studio**](https://choococo.github.io/open-ppt-skill/)

[![Live Studio](https://img.shields.io/badge/%E5%9C%A8%E7%BA%BF%E4%BD%93%E9%AA%8C-OpenPPT%20Studio-0F172A.svg)](https://choococo.github.io/open-ppt-skill/)
[![Python 3.9+](https://img.shields.io/badge/python-3.9%2B-3776AB.svg)](#快速上手)
[![Zero Node.js](https://img.shields.io/badge/runtime-零%20Node.js-10B981.svg)](#功能亮点)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-open--ppt-6366F1.svg)](#1-作为智能体-skill-安装使用)

**OpenPPT 是一套 100% 纯 Python 本地演示文稿工程化工具，集成 Agent Skill、CLI 命令行、门控质检引擎与可视化工作台。** 让智能体生成 PPTD v2 工程，在 OpenPPT Studio 中实时换肤与微调，经卫生门禁与内容质量检查把关后，导出 100% 原生可编辑的 PowerPoint（`.pptx`）文件；也支持反向导入现有 `.pptx` 进行结构化美化与重构。

全链路仅需 **Python 3.9+ 与 4 个轻量纯 Python 依赖**（`python-pptx`、`PyYAML`、`Pillow`、`matplotlib`），零 Node.js、零 Playwright、零云端 API 密钥即可离线运行。

## 功能亮点

| 能力维度 | OpenPPT 提供的能力 |
| :--- | :--- |
| **31 套语义 `$token` 主题** | 内置 **4 套瑞士国际主义**（`swiss-ikb` 克莱因蓝、`swiss-safety-orange` 安全橙、`swiss-lemon` 电光柠檬黄、`swiss-lime-ink` 青柠墨，支持 `accentInk`/`accentOn` 对比度安全拆分）、**4 套电子杂志×电子墨水**（`editorial-ink`、`editorial-indigo`、`editorial-forest`、`editorial-kraft`）以及 23 套商务/科技/深色发布会主题，Studio 一键无损换肤。 |
| **丰富的业务组件、多图与线框库** | 6 套登记客户方案版式（`SOL-01`–`SOL-06`）、6 套 **瑞士风无框发丝线版式**（`add_swiss_cover` / `add_swiss_statement` / `add_swiss_kpi_tower` / `add_swiss_duo_hairline` / `add_swiss_wide_hero` / `add_swiss_split_closing`）、5 套复合业务与多图排版（`add_before_after_split` / `add_feature_detail_split` / `add_architecture_layers` / `add_hero_plus_side_thumbs` / `add_gallery_3col`）、**5 类纯 `$token` 原型线框**（`saas-window` / `mobile-frame` / `terminal-cli` / `audit-report` / `split-diff`）、红/绿语义状态胶囊（`tone="auto"`）与柔和阴影。 |
| **纯 Python 无损截图装裱（`openppt frame`）** | 用 Pillow 将任意比例的产品/终端截图无损装裱进统一画幅（`21:9`/`16:10`/`16:9`/`4:3`/`1:1`），支持瑞士零阴影低饱和点阵底纹与电子杂志暖纸颗粒，100% 像素保真不重画文字。 |
| **纯门控评分与交付拦截（`openppt score`）** | **20 项卫生门禁**（像素级底图对比度、并集留白、抖动、重叠）+ **`S0–S10` 客户方案内容检查**（按实际画面识别全稿阅读节奏 `S9`、案例证据→结论视觉关联 `S10`、检查项覆盖闭环 `S8`）+ **v2/v3 双评 100 分制** + 统一 `DELIVERABLE` / `PENDING_REVIEW` / `BLOCKED` 交付判定（`--strict-delivery`），彻底杜绝“布局 100 分但内容失败仍交付”。 |
| **本地可视化工作台（`openppt serve`）** | 纯 Python 本地编辑器，支持系统原生文件夹选择框、磁吸对齐、多选对齐、内联改字改表、快照回滚、AI 改写队列；`--daemon` 后台运行并在端口已占用时自动热切换挂载到新生成工程。 |
| **2,163 枚离线矢量图标与原生 PPTX** | 内置 Font Awesome 7 矢量路径库（原生 OOXML `a:custGeom` 导出），原生 PowerPoint 表格、可编辑数据图表以及 `fade` / `morph` 切换效果。 |

## 核心架构与工作流

![OpenPPT 系统架构图](docs/images/architecture.png)

```text
PPTD 工程
├── deck.pptd           页面顺序、画布尺寸与语义 $token 主题
├── pages/*.page        逐页文字、图片、图表、表格、线框与矢量图标
├── media/              本地素材（实拍图、装裱截图、标注示意图）
└── solution-plan.yaml  可选 B2B 检查项台账、使用场景与逐页配图计划
```

`openppt init` 创建工程或 `openppt import-pptx` 导入旧稿；用 `openppt frame` 无损装裱截图、`openppt validate --design` 静态体检、`openppt score --genre report --rubric v3 --strict-delivery` 门控质检、`openppt export` 导出原生 PPTX，最后用 `openppt serve --dir ./my-deck --daemon --open` 后台拉起（或热切换）Studio 实时预览。

需要嵌入其他应用时，可通过 [Studio 适配器](src/openppt/studio/adapter.js) 使用 `?embed=1` 模式，并显式指定宿主页面的 `allowedOrigin`。

## 效果演示

### 瑞士国际主义无框排版样张（`swiss-ikb`，`boxedCardPages = 0%`，Lv.1 `100/100`）

6 页端到端实测样张：全出血克莱因蓝封面、40pt 大字反轻宣言、比例柱 KPI 竖塔、发丝线对切双栏、零阴影 `openppt frame` 装裱 21:9 宽图以及 50/50 墨黑×纯白对切收尾：

![瑞士国际主义 6 页样张总览](docs/images/swiss-international-showcase.jpg)

### OpenPPT Studio — 在线预览与本地可视化工作台

> **在线零安装体验：** [https://choococo.github.io/open-ppt-skill/](https://choococo.github.io/open-ppt-skill/)
> 打开网页即可直接体验 **31 套 `$token` 主题全局换肤**、**2,163 枚矢量图标检索插入**、**8 套官方 MIT 模板**，也支持直接用浏览器打开你电脑本地的 `.pptd` 项目文件夹进行在线预览、换肤与微调。

| Studio 核心能力 | 具体功能说明 | 在线版 (GitHub Pages) | 本地版 (`openppt serve`) |
| :--- | :--- | :---: | :---: |
| **31 套主题配色与 4 种风格配方** | 一键全局无损换肤（按 **蓝色商务 10 / 深色发布 7 / 极简暖调 14** 分类，覆盖瑞士国际主义、杂志墨水、咨询蓝、深色发布会等），支持切换 **锐利紧凑 / 柔和平衡 / 大圆角 / 胶囊通透** 4 种视觉风格配方。 | ✅ | ✅ |
| **2,163 枚矢量图标与素材面板** | 右侧「素材」抽屉内置 **2,163 枚 Font Awesome 7 离线矢量图标**（支持中英文同义词检索与实心/线框/品牌筛选）、可编辑原生 OOXML 数据图表、形状、表格、图片与文本框一键插入。 | ✅ | ✅ |
| **16 套一键插入复合组件与多图线框** | 右侧「素材」面板预置 **8 套复合业务组件**（双栏对比、Q1–Q4 时间轴、4 列方案卡、5 层架构图含右侧治理柱、5 步闭环流程链、4 格指标带、阶梯路线图、底部结论条）+ **8 套多图排版与线框骨架**（1 大 2 小 Hero 拼图、2×2 画廊、3 列杂志画廊、错落拼贴、清单+拼贴、1 主 4 缩、SaaS 仪表盘窗口线框、移动端 App 线框），全部绑定 `$token` 语义色，随 31 套主题实时自动换肤。 | ✅ | ✅ |
| **所见即所得画布与全屏放映** | 磁吸对齐拖拽缩放、`Shift` 多选批量对齐、双击正文与表格单元格内联改字、撤销/重做以及一键全屏幻灯片放映。 | ✅ | ✅ |
| **8 套内置模板 & 直开本地目录** | 一键切换 **8 套官方 MIT 精品模板**；支持通过浏览器 File System Access API 直接打开并读写本地 `.pptd` 文件夹。 | ✅ | ✅ |
| **属性 / 素材 / 质检 / 源码四维抽屉** | 右侧四标签面板，支持坐标/字号/配色精准调节、素材库、设计质检及底层 PPTD YAML 源码查看。 | ✅（属性 / 素材 / 源码） | ✅（全量含设计质检） |
| **SSE 热刷新、快照与原生 `.pptx` 导出** | 系统原生目录选择框、AI 改稿毫秒级 SSE 热刷新、版本快照回滚、AI 圈选批注队列、`--daemon` 自动热切换项目以及一键导出原生可编辑 `.pptx`。 | — | ✅ |

| 浅色咨询蓝主题（默认工作台） | 深色 Bento 主题与实时换肤 |
| :---: | :---: |
| ![OpenPPT Studio 浅色界面](docs/images/studio-light.png) | ![OpenPPT Studio 深色界面](docs/images/studio-dark-theme.png) |

### 端到端导出 10 页演示文稿总览（原生可编辑 PPTX）

以下由 10 页 PPTD v2 项目经 `openppt export --transition morph` 确定性导出后渲染：

![10 页导出效果总览](docs/images/deck-overview.jpg)

### 内置模板导出效果

以下页面来自内置模板，使用 OpenPPT 导出 PPTX 后由 LibreOffice 渲染。数值仅用于演示版式。

| [指标与原生表格](templates/consulting-clean/pages/03_table_kpi.page) | [趋势分析与原生折线图](templates/editorial-warm/pages/02_editorial_trend.page) |
| --- | --- |
| ![关键指标和产品线表格](docs/images/kpi-table.png) | ![多系列折线图和结论](docs/images/editorial-warm.png) |
| [瀑布图与业务解读](templates/consulting-clean/pages/02_chart_insight.page) | [双轴组合图](templates/dark-keynote/pages/02_dark_chart.page) |
| ![现金流瀑布图和右侧解读](docs/images/consulting-clean.png) | ![深色背景的柱线组合图](docs/images/dark-keynote.png) |

**图表编辑方式**　支持 13 类图表。柱状、折线、面积、饼图（含环形）、雷达、散点、气泡这 7 类在常规单轴配置下导出为原生图表，数据可在 PowerPoint 中编辑。瀑布图、双轴组合图等复杂图表导出为高清图片，源数据保留在 PPTD 中。

---

## 快速上手

### 1. 作为智能体 Skill 安装使用

```bash
# 最快方式：一行安装 Agent Skill + Python 引擎
npx skills add choococo/open-ppt-skill --skill open-ppt
pip install git+https://github.com/choococo/open-ppt-skill.git

# 或通过 npx 一键初始化（自动创建独立 Python 虚拟环境并软链 Agent Skill）
npx github:choococo/open-ppt-skill setup
```

同时根目录已内置 `.claude-plugin/marketplace.json`，支持 Claude Code Plugin Marketplace 直接接入。

### 2. 作为独立 CLI 与本地可视化工作台使用

```bash
pip install -e .

# 1. 从 8 套 MIT 精品模板初始化项目
openppt init --list-templates
openppt init -t consulting-clean -o ./my-deck --title "产品架构与规划汇报"

# 2. 零配置免版权搜图（默认 Openverse/Wikimedia，配 PEXELS_API_KEY 自动优先 Pexels，支持 --batch 并发）
openppt fetch-image "modern data center corridor blue light" -o ./my-deck/media/cover.jpg

# 3. 纯 Python 无损装裱原始截图（支持 21:9 / 16:10 / 16:9 / 4:3 / 1:1）
openppt frame ./raw-ui.png -o ./my-deck/media/ui.png --ratio 21:9 --style swiss-ikb

# 4. 一键单次流水线：校验 + 评分 + 导出 .pptx + 页级增量渲染 overview.jpg + 后台拉起 Studio
openppt build ./my-deck --genre report --rubric v3 --transition fade --serve

# 5. 也可按需拆步运行
openppt validate ./my-deck --design
openppt score ./my-deck --genre report --rubric v3 --render -o ./my-deck/score-report.md
openppt export ./my-deck -o ./my-deck/deck.pptx --transition fade --force
openppt serve --dir ./my-deck --port 55173 --daemon --open
openppt import-pptx ./existing.pptx -o ./imported-deck
```

---

## 内置开源资产

- **8 套开箱即用模板**（`templates/`）：`consulting-clean`、`dark-keynote`、`editorial-warm`、`academic-metropolis`、`bento-saas`、`catppuccin-dev`、`swiss-minimal`、`tech-architecture`。
- **31 套行业与风格配色**（`src/openppt/engine/assets/palettes.json`）：4 套瑞士国际主义（克莱因蓝、安全橙、电光柠檬黄、青柠墨）、4 套电子杂志×电子墨水（墨水经典、靛蓝瓷、森墨、牛皮纸），以及 23 套咨询蓝、科技靛蓝、深碳发布会、Catppuccin、Nord、Rosé Pine、ESG 绿等配色。
- **2,163 枚离线 Font Awesome 7 矢量图标**（`src/openppt/engine/assets/fa_icons.json.gz`）：以原生 OOXML `a:custGeom` 矢量写入 PPTX，放大不糊且可在 PowerPoint 内直接改色。

---

## 安全性与纯本地隐私保障

- **100% 本地离线运行**：核心导出（支持 `openppt export --offline`）、静态质检、截图装裱与 Studio 编辑器均在本地 Python 环境完成，不上传业务内容、无需任何云端 API Key。
- **SSRF 防护**：远程图片下载强制仅允许 `http`/`https` 协议，自动解析并拦截 `localhost`、回环地址、私有内网段及云元数据地址（`169.254.169.254`）。
- **Studio 本地服务加固**：默认仅监听 `127.0.0.1`，所有 `POST`/`DELETE` 接口均校验 `Sec-Fetch-Site` 与 `Origin` 防跨站 CSRF，静态资源严格防路径穿越，前端富文本经 XSS 清洗，`?embed=1` 嵌入模式强校验显式 `allowedOrigin`。
- **安全解析与执行**：统一使用 `yaml.safe_load` 与参数化子进程调用，全仓零 `eval`、`exec` 与 `shell=True`。

---

## 参考项目与致谢

本项目在以下优秀开源项目与社区规范的基础上整合、重写、对比验证与扩展而成（完整第三方协议声明见 [NOTICE](NOTICE)）：

- **[Binaryify/open-kimi-ppt-skill](https://github.com/Binaryify/open-kimi-ppt-skill)**（MIT）— 原始 PPTD v2 格式规范、PPT Skill 工作流与早期可视化编辑器灵感来源。
- **[yanyintingyou/pptd-to-pptx](https://github.com/yanyintingyou/pptd-to-pptx)**（MIT）— 核心确定性 PPTD v2 ↔ PPTX 转换引擎、原生 OOXML 图表构建与反向 PPTX 解析器。
- **[op7418/guizang-ppt-skill](https://github.com/op7418/guizang-ppt-skill)**（MIT）— 瑞士国际主义与电子杂志双视觉体系、`accentInk`/`accentOn` 语义对比度拆分、版式登记纪律与 CleanShot 式截图装裱思路参考。
- **[hugohe3/ppt-master](https://github.com/hugohe3/ppt-master)**（MIT）— 原生 DrawingML 视觉质感（语义红/绿状态胶囊、柔和卡片阴影）与严格导出质检门禁的横向实测对标参考。
- **[Font Awesome 7 Free Icons](https://fontawesome.com/)**（CC BY 4.0）— 离线矢量图标路径库（`fa_icons.json.gz`）。
- **配色与设计方法论参考** — [Catppuccin](https://github.com/catppuccin/catppuccin)（MIT）、[Nord](https://www.nordtheme.com/)（MIT）、[Rosé Pine](https://rosepinetheme.com/)（MIT）、[Flexoki](https://stephango.com/flexoki)（MIT）、[Metropolis Beamer](https://github.com/matze/mtheme)（CC BY-SA 4.0）。

## 开源协议与署名

OpenPPT 基于 [MIT License](LICENSE) 开源。第三方项目、素材来源、署名和各自的许可信息见 [NOTICE](NOTICE)。

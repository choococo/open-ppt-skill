# open-ppt-skill（`openppt`）

[English](README.md) | [简体中文](README.zh-CN.md)

[![Python 3.9+](https://img.shields.io/badge/python-3.9%2B-3776AB.svg)](#快速上手)
[![Zero Node.js](https://img.shields.io/badge/runtime-零%20Node.js-10B981.svg)](#功能亮点)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-open--ppt-6366F1.svg)](#1-作为智能体-skill-安装使用)

**OpenPPT 是一套本地演示文稿工具，包含 Agent Skill、Python CLI 和可视化编辑器。** 让智能体生成 PPTD v2 工程，在 OpenPPT Studio 中修改页面，再导出可继续编辑的 PowerPoint 文件。也可以从现有 PPTX 导入，复用内容和布局。

本地编辑、校验和导出只需 Python 环境，Studio 用浏览器打开。安装完成后，使用本地素材即可离线工作，无需 Node.js 或云端 API 密钥。

## 功能亮点

| 任务 | OpenPPT 能做什么 |
| --- | --- |
| 规划图文页 | [设计路由](skills/open-ppt/reference/slide-design-router.md)按阅读任务选择版式。[图文组合指南](skills/open-ppt/reference/visual-composition.md)说明如何取舍内容、组织多图、分配空间和试排验收。 |
| 快速搭建页面 | 从 8 套模板起步。在 Studio 的「素材」面板插入 KPI 三联、三步流程、双栏对比或时间轴，也可以先插入多图占位布局。 |
| 统一主题与图标 | 用 23 套配色切换引用主题变量的元素。2,163 枚离线矢量图标支持中英文检索、实心／线框／品牌筛选和分页浏览。 |
| 局部修改与回退 | 拖拽吸附、Shift 多选对齐、双击编辑文字和表格单元格。保存快照后可回退，也可把选中元素的修改意见交给智能体。 |
| 导出前检查 | `openppt validate --design` 检查结构、素材路径、留白、对齐和文字对比度，支持对本地位图裁切后的文字区域采样。可选用 LibreOffice 渲染逐页预览。 |
| 交付可编辑文件 | 保留 PPTD 工程和 PPTX。文字、形状、表格、矢量图标及支持的原生图表可在 PowerPoint 中继续修改。支持淡入淡出、平滑切换和无动画。 |

## 效果演示

### OpenPPT Studio

支持磁吸对齐拖拽缩放、`Shift` 多选批量对齐、双击正文与表格单元格内联改字、方向键翻页、版本快照回滚、AI 圈选改写队列以及 23 套主题实时换肤：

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

**图表编辑方式**　支持 13 类图表。柱状、折线、面积、饼图（含环形）、雷达、散点、气泡这 7 类在常规单轴配置下导出为原生图表，数据可在 PowerPoint 中编辑。瀑布图、双轴组合图等复杂图表导出为高清图片，数据保留在 PPTD 中。

## 核心架构与工作流

![OpenPPT 系统架构图](docs/images/architecture.png)

```text
PPTD 工程
├── deck.pptd       页面顺序、画布尺寸与主题
├── pages/*.page    逐页文字、图片、图表、表格和图标
└── media/          本地素材
```

`openppt init` 创建工程，或用 `openppt import-pptx` 导入已有文稿。通过 `openppt serve` 在本地编辑，运行 `openppt validate --design` 检查，最后用 `openppt export` 导出。

需要嵌入其他应用时，可通过 [Studio 适配器](src/openppt/studio/adapter.js)使用 `?embed=1` 模式，并显式指定宿主页面的 `allowedOrigin`。

---

## 快速上手

### 1. 作为智能体 Skill 安装使用

```bash
# 在仓库的上级目录运行。若已克隆仓库，跳过 git clone
git clone https://github.com/<你的GitHub用户名>/open-ppt-skill.git
pip install -e ./open-ppt-skill

# 方式 A：通过 skills CLI 安装
npx skills add ./open-ppt-skill

# 方式 B：软链到智能体 skills 目录，和方式 A 二选一
mkdir -p ~/.agents/skills
ln -s "$(pwd)/open-ppt-skill/skills/open-ppt" ~/.agents/skills/open-ppt
```

同时根目录已内置 `.claude-plugin/marketplace.json`，支持 Claude Code Plugin Marketplace 直接接入。

### 2. 作为独立 CLI 与本地可视化工作台使用

```bash
pip install -e .

# 1. 从 8 套 MIT 精品模板初始化项目
openppt init --list-templates
openppt init -t consulting-clean -o ./my-deck --title "产品架构与规划汇报"

# 2. 静态校验 + 文字对比度 + Lv.1 设计规范体检
openppt validate ./my-deck --design

# 3. 启动本地可视化预览与编辑工作台
openppt serve --dir ./my-deck --open

# 4. 导出原生可编辑 PPTX（支持 fade / morph / none）
openppt export ./my-deck -o ./my-deck/deck.pptx --transition morph --force

# 5. 可选：反向解析现有 .pptx 模板，或用 LibreOffice 渲染全页质检图
openppt import-pptx ./existing.pptx -o ./imported-deck
openppt images ./my-deck -o ./my-deck/.qa-images --force
```

---

## 内置开源资产

- **8 套开箱即用模板**（`templates/`）：`consulting-clean`、`dark-keynote`、`editorial-warm`、`academic-metropolis`、`bento-saas`、`catppuccin-dev`、`swiss-minimal`、`tech-architecture`。
- **23 套行业配色**（`src/openppt/engine/assets/palettes.json`）：咨询蓝、科技靛蓝、深蓝杂志、编辑暖纸、铂金冷白、深碳发布会、黑金实验、Catppuccin、Nord、Rosé Pine、瑞士红黑、森林 ESG 绿等。
- **2,163 枚离线 Font Awesome 7 矢量图标**（`src/openppt/engine/assets/fa_icons.json.gz`）：以原生 OOXML `a:custGeom` 矢量写入 PPTX，放大不糊且可在 PowerPoint 内直接改色。

---

## 参考项目与致谢

本项目在以下优秀开源项目与社区规范的基础上整合、重写与扩展而成（完整开源协议声明见 [NOTICE](NOTICE)）：

- **[Binaryify/open-kimi-ppt-skill](https://github.com/Binaryify/open-kimi-ppt-skill)**（MIT）— 原始 PPTD v2 格式规范、PPT Skill 工作流与早期可视化编辑器灵感来源。
- **[yanyintingyou/pptd-to-pptx](https://github.com/yanyintingyou/pptd-to-pptx)**（MIT）— 核心确定性 PPTD v2 ↔ PPTX 转换引擎、原生 OOXML 图表构建与反向 PPTX 解析器。
- **[Font Awesome 7 Free Icons](https://fontawesome.com/)**（CC BY 4.0）— 离线矢量图标路径库（`fa_icons.json.gz`）。
- **配色与设计方法论参考** — [Catppuccin](https://github.com/catppuccin/catppuccin)（MIT）、[Nord](https://www.nordtheme.com/)（MIT）、[Rosé Pine](https://rosepinetheme.com/)（MIT）、[Flexoki](https://stephango.com/flexoki)（MIT）、[Metropolis Beamer](https://github.com/matze/mtheme)（CC BY-SA 4.0）。

## 开源协议与署名

OpenPPT 基于 [MIT License](LICENSE) 开源。第三方项目、素材来源、署名和各自的许可信息见 [NOTICE](NOTICE)。

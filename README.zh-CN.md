# open-ppt-skill（`openppt`）

[English](README.md) | [简体中文](README.zh-CN.md)

[![Python 3.9+](https://img.shields.io/badge/python-3.9%2B-3776AB.svg)](#快速上手)
[![Zero Node.js](https://img.shields.io/badge/runtime-零%20Node.js-10B981.svg)](#为什么选择-open-ppt-skill)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-open--ppt-6366F1.svg)](#1-作为智能体-skill-安装使用)

**100% 纯本地、零 Node.js 运行时、零外部云接口依赖的 AI 演示文稿引擎与标准 Agent Skill。**
通过 AI 对话生成结构化 **PPTD v2** 文稿 → 在内置纯 Python **OpenPPT Studio** 中可视化拖拽微调与 23 套换肤 → 通过确定性 **Lv.1 设计规范体检** → 一键导出 **100% 原生可编辑 `.pptx`**（支持 `fade` 淡入淡出与 PowerPoint `morph` 平滑切换）。

---

## 效果演示

### OpenPPT Studio — 纯 Python 本地可视化工作台与 23 套 WCAG AA 换肤
支持磁吸对齐拖拽缩放、`Shift` 多选批量对齐、双击正文与表格单元格内联改字、方向键翻页、版本快照回滚、AI 圈选改写队列以及 `$token` 主题感知 SVG 实时变色：

| 浅色咨询蓝主题（默认工作台） | 深色 Bento 主题与实时换肤 |
| :---: | :---: |
| ![OpenPPT Studio 浅色界面](docs/images/studio-light.png) | ![OpenPPT Studio 深色界面](docs/images/studio-dark-theme.png) |

### 端到端导出 10 页演示文稿总览（原生可编辑 PPTX）
以下由 10 页 PPTD v2 项目经 `openppt export --transition morph` 确定性导出后渲染：

![10 页导出效果总览](docs/images/deck-overview.jpg)

---

## 核心架构与工作流

![OpenPPT 系统架构图](docs/images/architecture.png)

```text
AI 智能体（skills/open-ppt）
        │  产出结构化 YAML/JSON 幻灯片 + 语义 $theme 变量
        ▼
project/
├── deck.pptd           （清单、画布尺寸、语义主题色 theme.colors）
├── pages/*.page        （逐页元素、五层语义角色、原生图表、表格、矢量图标）
└── media/*             （本地图片与主题感知 .svg 视觉底图）
        │
        ├──▶ openppt validate --design   （语法 + WCAG 对比度 + Lv.1 设计规范体检）
        ├──▶ openppt serve --open        （纯 Python 启动本地 OpenPPT Studio）
        └──▶ openppt export --transition morph  ──▶  deck.pptx（原生可编辑）
```

---

## 为什么选择 `open-ppt-skill`？

- **纯 Python 3.9+，彻底零 Node.js 依赖**：单仓仅约 `3.5 MB`，无需安装 Node.js / npm，无需下载 Chromium，无需任何第三方账号或逆向接口。
- **一库两用 = Agent Skill + Python CLI + 本地 Studio**：内置标准 `skills/open-ppt/SKILL.md`，开箱兼容 Antigravity、Claude Code、ZCode、Codex、Cursor 等智能体。
- **内置反 AI 味设计体系**：集成 `slide-design-router.md`（页型与架构设计总控表、五层语义拆解、3 大零卡片全景架构原型、`≥ 11.5pt` 可读字号红线）+ **8 套 MIT 模板** + **23 套 WCAG AA 配色** + **2,163 枚离线 FA7 矢量图标** + **13 类原生 OOXML 图表**。
- **支持类 WorkBuddy Web 平台安全嵌入（`?embed=1`）**：前端抽离 `src/openppt/studio/adapter.js`（`LocalHttpAdapter` + 强制 `allowedOrigin` 白名单的 `PostMessageAdapter`），可托管于独立静态子域并通过沙箱 `iframe` 接入多租户 Web 平台，配合后端 `--offline` 防 SSRF 无状态导出 Worker 形成完整闭环。

---

## 快速上手

### 1. 作为智能体 Skill 安装使用

```bash
# 方式 A：推送至 GitHub 后通过标准 skills CLI 安装
npx skills add <你的GitHub用户名>/open-ppt-skill
pip install -r open-ppt-skill/requirements.txt   # 或：pip install openppt

# 方式 B：本地克隆并软链到智能体 skills 目录
git clone https://github.com/<你的GitHub用户名>/open-ppt-skill.git
pip install -r open-ppt-skill/requirements.txt
ln -s "$(pwd)/open-ppt-skill/skills/open-ppt" ~/.agents/skills/open-ppt
```

同时根目录已内置 `.claude-plugin/marketplace.json`，支持 Claude Code Plugin Marketplace 直接接入。

### 2. 作为独立 CLI 与本地可视化工作台使用

```bash
pip install -r requirements.txt
pip install -e .

# 1. 从 8 套 MIT 精品模板初始化项目
openppt init --list-templates
openppt init -t consulting-clean -o ./my-deck --title "产品架构与规划汇报"

# 2. 静态校验 + WCAG 对比度 + Lv.1 设计规范体检
openppt validate ./my-deck --design

# 3. 启动纯 Python 本地可视化预览与编辑工作台
openppt serve --dir ./my-deck --open

# 4. 导出原生可编辑 PPTX（支持 fade / morph / none）
openppt export ./my-deck -o ./my-deck/deck.pptx --transition morph --force

# 5. 可选：反向解析现有 .pptx 模板，或用 LibreOffice 渲染全页质检图
openppt import-pptx ./existing.pptx -o ./imported-deck
openppt images ./my-deck -o ./my-deck/.qa-images --force
```

---

## 内置开源资产

- **8 套 MIT 开箱即用模板**（`templates/`）：`consulting-clean`、`dark-keynote`、`editorial-warm`、`academic-metropolis`、`bento-saas`、`catppuccin-dev`、`swiss-minimal`、`tech-architecture`。
- **23 套 WCAG AA 行业配色**（`src/openppt/engine/assets/palettes.json`）：咨询蓝、科技靛蓝、深蓝杂志、编辑暖纸、铂金冷白、深碳发布会、黑金实验、Catppuccin、Nord、Rosé Pine、瑞士红黑、森林 ESG 绿等。
- **2,163 枚离线 Font Awesome 7 矢量图标**（`src/openppt/engine/assets/fa_icons.json.gz`）：以原生 OOXML `a:custGeom` 矢量写入 PPTX，放大不糊且可在 PowerPoint 内直接改色。

---

## 参考项目与致谢

本项目在以下优秀开源项目与社区规范的基础上整合、重写与扩展而成（完整开源协议声明见 [NOTICE](NOTICE)）：

- **[Binaryify/open-kimi-ppt-skill](https://github.com/Binaryify/open-kimi-ppt-skill)**（MIT）— 原始 PPTD v2 格式规范、PPT Skill 工作流与早期可视化编辑器灵感来源。
- **[yanyintingyou/pptd-to-pptx](https://github.com/yanyintingyou/pptd-to-pptx)**（MIT）— 核心确定性 PPTD v2 ↔ PPTX 转换引擎、原生 OOXML 图表构建与反向 PPTX 解析器。
- **[Font Awesome 7 Free Icons](https://fontawesome.com/)**（CC BY 4.0）— 离线矢量图标路径库（`fa_icons.json.gz`）。
- **配色与设计方法论参考** — [Catppuccin](https://github.com/catppuccin/catppuccin)（MIT）、[Nord](https://www.nordtheme.com/)（MIT）、[Rosé Pine](https://rosepinetheme.com/)（MIT）、[Flexoki](https://stephango.com/flexoki)（MIT）、[Metropolis Beamer](https://github.com/matze/mtheme)（CC BY-SA 4.0）。

## 开源协议

本项目基于 [MIT License](LICENSE) 开源。

# open-ppt-skill（`openppt` · 纯本地零 Node.js AI 演示文稿引擎与 Skill）

**100% 纯本地、零 Node.js 运行时、零外部云接口依赖**的 AI 演示文稿生成、可视化编辑与原生 PPTX 导出工具，**单仓同时作为标准 Agent Skill（`skills/open-ppt/`）与 Python CLI 工具包（`openppt`）使用**。

## 核心特性

- **纯 Python 3.9+，零 Node.js 依赖**：只需安装 Python 依赖即可运行 `init` / `serve` / `validate` / `export` / `import-pptx` / `images` 全链路。
- **开箱即用 Agent Skill**：完整内置 `skills/open-ppt/SKILL.md` 与 `reference/` 设计路由规范，可直接接入 Antigravity、Claude Code、ZCode、Codex 等任意智能体。
- **内置 OpenPPT Studio 可视化工作台**：支持画布拖拽微调、Shift 多选对齐、表格单元格双击改字、键盘上下键翻页、20 套 WCAG AA 主题一键换肤、主题感知 `.svg` 实时变色、版本快照与回滚、AI 圈选改写队列及 SSE 热刷新。
- **支持 Web AI 平台安全嵌入（`?embed=1`）**：前端内置 `studio/adapter.js`（`LocalHttpAdapter` + 强制 `allowedOrigin` 白名单的 `PostMessageAdapter`），可直接托管于独立静态子域并通过沙箱 `iframe` 接入类 WorkBuddy Web 平台。
- **确定性原生可编辑 PPTX 导出**：支持 `fade` / `morph` 平滑切换、13 类原生图表、2,163 枚离线矢量图标、Lv.1 设计规范体检以及防 SSRF 的 `--offline` 无头导出模式。

## 作为智能体 Skill 安装使用

```bash
# 方式 1：推送至 GitHub 后通过标准 skills CLI 安装
npx skills add <your-github-user>/open-ppt-skill

# 方式 2：本地克隆并软链到智能体 skills 目录
git clone https://github.com/<your-github-user>/open-ppt-skill.git
pip install -r open-ppt-skill/requirements.txt
ln -s "$(pwd)/open-ppt-skill/skills/open-ppt" ~/.agents/skills/open-ppt
```

## 作为独立 CLI 与本地 Studio 使用

```bash
pip install -r requirements.txt
pip install -e .

# 1. 从 8 套 MIT 精品模板初始化项目
openppt init --list-templates
openppt init -t consulting-clean -o ./my-deck --title "产品架构汇报"

# 2. 静态校验 + WCAG 对比度 + Lv.1 设计规范体检
openppt validate ./my-deck --design

# 3. 启动纯 Python 本地可视化预览与编辑工作台
openppt serve --dir ./my-deck --open

# 4. 导出原生可编辑 PPTX
openppt export ./my-deck -o ./my-deck/deck.pptx --transition morph --force
```

## 开源协议与致谢

本项目基于 [MIT License](LICENSE) 开源，完整上游项目与素材署名见 [NOTICE](NOTICE)。

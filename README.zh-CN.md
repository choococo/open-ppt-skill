# LocalDeck（纯本地零 Node.js AI 演示文稿引擎）

**100% 纯本地、零 Node.js 运行时、零外部云接口依赖**的 AI 演示文稿生成、可视化编辑与原生 PPTX 导出工具，内置统一 Agent Skill（`skills/localdeck/`）。

## 核心特性

- **纯 Python 3.9+，零 Node.js 依赖**：只需安装 Python 依赖即可运行 `init` / `serve` / `validate` / `export` / `import-pptx` / `images` 全链路。
- **内置 LocalDeck Studio 可视化工作台**：支持画布拖拽微调、20 套 WCAG AA 主题一键换肤、主题感知 `.svg` 实时变色、版本快照与回滚、AI 圈选改写队列（`.pptd-studio/ai-requests.json`）及 SSE 热刷新。
- **支持 Web AI 平台安全嵌入（`?embed=1`）**：前端抽离 `studio/adapter.js`（`LocalHttpAdapter` + 强制 `allowedOrigin` 白名单的 `PostMessageAdapter`），可直接托管于独立静态子域并通过沙箱 `iframe` 接入类 WorkBuddy / Kimi 平台。
- **确定性原生可编辑 PPTX 导出**：支持 `fade` / `morph` 平滑切换、13 类原生图表、2,163 枚离线矢量图标、Lv.1 设计规范体检以及防 SSRF 的 `--offline` 无头导出模式。

## 快速上手

```bash
pip install -r requirements.txt
pip install -e .

# 1. 从 8 套 MIT 精品模板初始化项目
localdeck init --list-templates
localdeck init -t consulting-clean -o ./my-deck --title "产品架构汇报"

# 2. 静态校验 + WCAG 对比度 + Lv.1 设计规范体检
localdeck validate ./my-deck --design

# 3. 启动纯 Python 本地可视化预览与编辑工作台
localdeck serve --dir ./my-deck --open

# 4. 导出原生可编辑 PPTX
localdeck export ./my-deck -o ./my-deck/deck.pptx --transition morph --force
```

## 安装为智能体 Skill

```bash
ln -s "$(pwd)/skills/localdeck" ~/.agents/skills/localdeck
```

## 开源协议与致谢

本项目基于 [MIT License](LICENSE) 开源，完整上游项目与素材署名见 [NOTICE](NOTICE)。

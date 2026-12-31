# PPTD v2 Quick Reference (≤ 150 Lines)

Use this cheatsheet for 90% of slides. Only open the full `reference/pptd.md` when authoring advanced statistical charts (sankey/heatmap/boxplot/combo) or custom SVG paths.

## 1. Project Structure & Manifest (`deck.pptd`)
```yaml
version: v2
title: "Deck Title"
size: [960, 540]          # Standard 16:9 canvas (safe zone x: 48..912, y: 40..496)
theme:
  colors:                 # Always use semantic $tokens so Studio theme-switching works
    bg: "#FFFFFF"
    surface: "#F5F7FA"
    border: "#DEE0E3"
    text: "#1F2329"
    muted: "#646A73"
    primary: "#3370FF"
    accent: "#00B6B6"
  textStyles:             # Five-layer semantic hierarchy (Lv.1 Design Standard)
    layerTitle:     { fontSize: 11, bold: true, color: "$primary", fontFamily: { latin: "Arial", ea: "微软雅黑" } }
    layerViewpoint: { fontSize: 22, bold: true, color: "$text", lineHeight: 1.25, fontFamily: { latin: "Arial", ea: "微软雅黑" } }
    layerLabel:     { fontSize: 15.5, bold: true, color: "$text", fontFamily: { latin: "Arial", ea: "微软雅黑" } }
    layerBody:      { fontSize: 12.5, color: "$muted", lineHeight: 1.5, fontFamily: { latin: "Arial", ea: "微软雅黑" } }
    layerNote:      { fontSize: 9.5, color: "$muted", fontFamily: { latin: "Arial", ea: "微软雅黑" } }
pages:
  - pages/01_cover.page
```

## 2. Page Skeleton (`pages/01_cover.page`)
```yaml
pageType: content         # cover | content
background:
  type: solid             # solid | gradient | image
  color: "$bg"
notes: "Concise speaker notes written into PPTX notes pane."
elements: []
```

## 3. Core Elements (Every Element Needs `elementId`, `elementType`, `bounds: [x, y, w, h]`)

### Text (`elementType: text`)
```yaml
- elementId: t1
  elementType: text
  bounds: [48, 40, 864, 42]
  content:
    style: "$title"       # optional $textStyle
    fontSize: 22
    bold: true
    color: "$text"
    align: [left, top]    # [left|center|right, top|middle|bottom]
    lineHeight: 1.4
    fontFamily: { latin: "Arial", ea: "微软雅黑" }
    text: '<p>主结论标题 <span style="color:$primary;font-weight:700;">关键亮点</span></p>'
```
- Rich HTML allowed tags: `<p>`, `<span>`, `<strong>`, `<em>`, `<br/>`, `<ul>`, `<ol>`, `<li>`, `<a>`, `<sup>`, `<sub>`.
- Inline `style` colors MUST use `$token` (e.g. `color:$text`, `color:$primary`) — never hardcode `#111827` on themeable decks!

### Shape (`elementType: shape`)
```yaml
- elementId: s1
  elementType: shape
  shapeName: roundRect    # rect | roundRect | ellipse | triangle | rightArrow | chevron | custom
  adjustments: [8000]     # OOXML 0..100000 scale (8000 ≈ 8% corner radius; 50000 = pill)
  bounds: [48, 112, 400, 180]
  fill: { type: solid, color: "$surface" }          # or { type: gradient, angle: 135, stops: [...] }
  border: { style: solid, width: 1, color: "$border" }
```

### Line (`elementType: line`)
```yaml
- elementId: l1
  elementType: line
  bounds: [48, 92, 864, 1]
  stroke: { color: "$border", width: 1 }            # optional dash: dashed, endArrow: triangle
```

### Image & Theme-Aware SVG Diagrams (`elementType: image`)
```yaml
- elementId: img1
  elementType: image
  bounds: [48, 108, 864, 380]
  src: "media/diagrams/architecture.svg"            # .svg supports live $token theme substitution in Studio & ppd2pptx!
  fit: { mode: contain }                            # cover (photos) | contain (UI screenshots / SVG panoramas)
```
- **Theme-aware diagrams**: Author an `.svg` in `media/diagrams/` using `$bg`, `$surface`, `$border`, `$text`, `$muted`, `$primary`, `$accent` colors. OpenPPT Studio recolors it live across 31 palettes. For PPTX export, install `rsvg-convert` to rasterize SVGs at 2× resolution.
- **Transitions**: `export_pptx.py` supports `--transition fade` (default), `--transition morph` (smooth OOXML PowerPoint Morph with fade fallback), or `--transition none`.
- **Lv.1 Design Linter**: `validate_pptd.py --design` computes whitespace ratio, area-weighted visual balance, 2–5px edge alignment jitter, boxed-card page ratio, and a 0–100 Lv.1 Design Score.

### Offline Vector Icon (`elementType: icon` — 2,163 Font Awesome 7.x Free Icons)
```yaml
- elementId: ic1
  elementType: icon
  iconName: "fas:shield-halved"                     # fas:* | far:* | fab:*
  bounds: [64, 136, 24, 24]
  fill: { type: solid, color: "$primary" }
```

### Table (`elementType: table`)
```yaml
- elementId: tbl1
  elementType: table
  bounds: [48, 116, 864, 320]
  columnWidths: [0.28, 0.24, 0.24, 0.24]
  rowHeights: [0.22, 0.26, 0.26, 0.26]
  style:
    firstRowStyle: { fill: { type: solid, color: "$primary" }, textStyle: { color: "$bg", bold: true } }
    bodyStyles: [{ fill: { type: solid, color: "$bg" } }, { fill: { type: solid, color: "$surface" } }]
  rows:
    - [{ text: "维度" }, { text: "旧方案" }, { text: "新方案" }, { text: "收益" }]
    - [{ text: "导出速度" }, { text: "14.8 s" }, { text: "1.9 s" }, { text: "-87%", color: "$primary" }]
```

### Native Chart (`elementType: chart`)
- **Always put `type` inside `series[0]`** (`bar` | `line` | `area` | `pie` | `scatter` | `radar` | `funnel` | `waterfall` | `sankey`).
- Doughnut = `type: pie` + `innerRadius: 0.52`.
```yaml
- elementId: ch1
  elementType: chart
  bounds: [48, 116, 512, 348]
  title: "导出耗时对比（秒）"
  data:
    cols: ["方案", "耗时"]
    rows: [["云端逆向", 14.8], ["本地引擎", 1.9]]
  series:
    - type: bar
      encode: { x: "方案", y: "耗时" }
      fill: "$primary"
      dataLabels: { show: true }
```

---

### `openppt.layout` 预制复合组件、多图排版与 5 类纯 `$token` 线框速查（优先直接调用，禁止手画重复卡片墙）

```python
from openppt.layout import DeckBuilder
deck = DeckBuilder(title="示例演示", palette="swiss-ikb")  # 支持全部 31 套主题
s = deck.add_slide("02_demo.page")
```

#### 1. 复合业务组件（取代单调等宽双栏与盒子墙）
- **痛点旧态 → 跃迁胶囊 → 方案新态**：`s.add_before_after_split(before_title, before_points, after_title, after_points, transitions=None, top=108, h=352)`
  ```python
  s.add_before_after_split(
      before_title="传统人工核验", before_points=["逐页翻找 PDF", "口径依赖个人经验"],
      after_title="智能体自动核验", after_points=["结构化抽取字段", "证据直连审核结论"],
      transitions=["耗时 -85%", "漏检归零", "全链路可溯"],
  )
  ```
- **左 34% 深色锚点柱 + 右 66% 无框发丝线要点**：`s.add_feature_detail_split(anchor_kicker, anchor_headline, anchor_body, details=[(title, desc), ...], anchor_icon="fas:shield-halved", top=108, h=356)`
  ```python
  s.add_feature_detail_split(
      anchor_kicker="CORE ENGINE", anchor_headline="零依赖确定性导出",
      anchor_body="纯 Python 内核直接写出原生 OOXML，无需 Node.js 与无头浏览器。",
      details=[("原生表格与图表", "数据在 PowerPoint 内直接可改"), ("像素级对比度体检", "导出前拦截低对比度文字")],
      anchor_icon="fas:layer-group",
  )
  ```
- **3–4 层横向架构分层（含向下箭头）**：`s.add_architecture_layers(layers=[{"name", "desc", "modules": [(title, sub), ...]}, ...], top=108, h=356)`
  ```python
  s.add_architecture_layers([
      {"name": "交互层", "desc": "人机协同", "modules": [("OpenPPT Studio", "31 套主题实时换肤"), ("CLI 工作流", "init / score / export")]},
      {"name": "引擎层", "desc": "确定性内核", "modules": [("DeckBuilder", "高阶版式积木"), ("v3 评分门禁", "卫生 + S0-S10 检查")]},
      {"name": "资产层", "desc": "离线本地", "modules": [("2,163 矢量图标", "原生 custGeom"), ("8 套 MIT 模板", "语义 $token 绑定")]},
  ])
  ```

#### 2. 多图排版与画廊（有真实截图/实拍图时优先按图数选用）
- **1 大 2 小 Hero 拼图**（左 60% 主图 + 右 40% 两张细节图）：`s.add_hero_plus_side_thumbs(hero_src, hero_title, hero_caption, thumbs=[(src, title, caption), ...], top=104, h=368)`
- **3 列杂志画廊**（顶图 + kicker + 标题 + 说明 + 底部指标）：`s.add_gallery_3col(items=[{"src", "kicker", "title", "body", "meta"}, ...], top=104, h=368)`
- **4 列顶图方案卡**（含底部键值对）：`s.add_portfolio_4col(items=[{"src", "icon", "kicker", "title", "desc", "kv"}, ...], highlight_index=0, top=114, h=316)`
- **左编号清单 + 右 1 大 2 小拼贴**：`s.add_list_plus_collage(rows=[{"icon", "title", "status", "active", "desc"}, ...], hero={"src", "title"}, details=[{"src", "title"}, ...], top=116, h=312)`
- **1 主屏 + 4 缩略图**：`s.add_showcase_1plus4(main_item={"src", "title", "subtitle"}, thumbs=[{"src", "title"}, ...], top=112, h=318)`

#### 3. 5 类纯 `$token` 原型线框（缺真实软件截图时替代空框占位）
- `s.add_wireframe(kind="saas-window", bounds=[48, 114, 420, 316])`
- 可选 `kind`：`saas-window`（SaaS 仪表盘窗口）、`mobile-frame`（移动端 App 框）、`terminal-cli`（CLI 终端输出框）、`audit-report`（审核报告局部框）、`split-diff`（左右对比 Diff 框）。
- 全部线框自动绑定 `$bg / $surface / $primary / $text / $border`，切换 31 套主题实时变色。

#### 4. 瑞士国际主义无框发丝线版式（0% 卡片墙，高节奏切换必备）
- `add_swiss_cover(...)` · `add_swiss_statement(...)` · `add_swiss_kpi_tower(...)` · `add_swiss_duo_hairline(...)` · `add_swiss_wide_hero(..., image_fit="contain")` · `add_swiss_split_closing(...)`
- 语义红/绿/琥珀状态胶囊：`s.add_badge(bounds, "PASS · 已通过", filled=True, tone="auto")`（支持 `auto | primary | success | danger | warning | neutral`）。

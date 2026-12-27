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
- **Website-grade architecture panoramas**: Author a clean `.svg` in `media/diagrams/` using `$bg`, `$surface`, `$border`, `$text`, `$muted`, `$primary`, `$accent` colors. LocalDeck Studio recolors it live across all 20 themes, and `ppd2pptx.py` auto-rasterizes it at crisp Retina resolution!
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

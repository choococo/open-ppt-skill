# Visual Assets, Template-First Scaffolding & Typography Playbook

This playbook closes the visual gap between plain text-box decks and keynote-grade presentations. Follow it whenever creating a new deck from scratch or upgrading an existing one.

## 1. Template-First Workflow (Never Start from Blank Coordinates)

Instead of inventing raw layout grids from zero, pick one of the **8 verified MIT starter templates** bundled with the local `pptd-to-pptx` engine and scaffold from it first:

```bash
# List available local templates
openppt init --list-templates

# Clone a starter template as your clean $token foundation
openppt init \
  --template bento-saas \
  --output /abs/path/my-deck \
  --title "Q4 产品路线图与商业化进展"
```

| Template ID | Best Scenario | Theme Polarity | Visual Character |
| :--- | :--- | :--- | :--- |
| `consulting-clean` | Strategic reports, executive readouts, board decks | Light | McKinsey navy + action-title + 60/40 chart & takeaway |
| `dark-keynote` | Product launches, AI demos, investor keynotes | Dark | Deep carbon slate + sky-blue & amber spotlight |
| `tech-architecture` | System architecture, platform intros, R&D reviews | Light | Clean engineering indigo + layered diagrams + vector icons |
| `bento-saas` | Series A/B pitch decks, SaaS product overviews | Light | Asymmetric Bento Grid cards + big KPI callouts + icons |
| `editorial-warm` | Research whitepapers, investment memos, brand stories | Warm Light | Financial Times warm paper + terracotta & deep teal |
| `academic-metropolis` | Thesis defenses, ML/research talks, benchmarks | Light | Metropolis slate-orange + clean math formulas + 3-line tables |
| `catppuccin-dev` | Engineering talks, open-source sharing, tooling demos | Soft Dark | Catppuccin Mocha + pastel syntax-inspired accents |
| `swiss-minimal` | Brand guidelines, manifestos, bold executive statements | High-Contrast Light | International Typographic Style + asymmetric red-black grid |

> Every template uses semantic `$token` colors (`$bg`, `$surface`, `$border`, `$text`, `$muted`, `$primary`, `$accent`) so users can switch all 8 themes live inside OpenPPT Studio with zero broken elements.

## 2. Visual Anchors & High-Impact Image Strategy

The single biggest visual differentiator between an average AI slide deck and a studio-grade presentation is **visual pacing and imagery**.

### Rule of Visual Rhythm（硬性视觉节拍）
- **严禁连续超过 2 页纯文字页**（不含封面/过渡/封底）。
- **每 8–12 页必须包含**：**1 张封面 Hero 视觉**（`01.page` 全出血/半出血视觉或高密度矢量焦点）+ **1–2 张章节/功能视觉图**（真实截图、业务实拍或定制生成图）。
- 量化数据页与架构页必须使用原生图表（`bar`/`line`/`pie`/`doughnut`/`area`/`radar`/`waterfall`/`funnel`/`sankey`）或有向分层图，严禁把数字堆成纯项目符号。

### Image Channel Ladder（配图通道阶梯 · 逐页探测、写明所选通道）
动笔前先逐页探测可用配图通道，并在页面 `notes` 中写明本页选用的通道编号（`①–④`）；按以下优先级从高到低执行：
1. **① 用户/产品真实截图（软件类 Deck 强制）**：凡涉及 SaaS、系统平台、CLI、Studio 或后台界面，必须优先采集/裁剪真实截图（存 `media/`），严禁用空框或无关概念图替代。
2. **② 宿主生图工具（`image-generator` / Nano Banana / 任何可用生图 skill）**：**封面与核心章节页必须生成定制视觉图**；生图提示词强制约束：**无文字/无水印、预留约 40% 干净标题区、主色调贴合当前主题 `$primary` / `$bg`**。
3. **③ 联网免版权实拍图（Unsplash / Pexels）**：宿主可联网且非软件界面页时，下载与业务强相关的免版权实拍图存至 `media/`，并在页脚或 `notes` 记录图片来源；**严禁使用泛科技玻璃幕墙、握手、发光大脑等无关图库占位照**。
4. **④ 纯 `$token` 原生矢量焦点构图（兜底硬底线）**：当 ①–③ 全部不可用时，必须使用纯 `$token` 矢量图形构建焦点构图（中心枢纽图、等轴测分层、有向流水线、抽象原型线框），**图形区域必须占主内容区 ≥ 25%** —— **纯文字 + 大片留白按设计缺陷处理，不算极简风格**。

### Multi-Image Layout Quota（多图排版硬指标）
- **每份 ≥ 10 页的 Deck 至少包含 2 个多图排版页**（单页图片元素 ≥ 2 且非装饰底图），优先使用 `L15` 顶图卡组合（`add_portfolio_4col`）、`L16` 左清单 + 1 大 2 小（`add_list_plus_collage`）、`L17` 1 主屏 + 4 缩略（`add_showcase_1plus4`）；"单图 + 侧栏洞察"页型不得超过截图类页面总数的 60%。
- **照片 / 氛围图多图页**（L15 顶图卡、Hero 1 大 2 小、3 列画廊）：图片统一 `fit: cover` 裁切比例，缝隙恒定 `12–16px`，每格配 kicker + 标题 + 说明 + 键值行，禁止裸图无图注。
- **UI 截图多图页只做「导览页」**：960 画布上等宽小格里放整屏截图，文字必然缩到不可读——必须**按关键操作区裁切**（去侧栏、聚焦表单/选项区，单格内容源宽 ≤ 1700px），标题与副标题显式声明「关键操作区导览」，完整界面用后续单页大图逐项演示；裁切用 PIL 预裁成独立 `media/` 导数文件（同源截图的裁切导出不算跨页复读）。
- 落选图片与裁切导数文件一并保留在 `media/`，交付说明中记录每页配图通道（①–④）。

混合多图与图注排版规范详见 [visual composition](visual-composition.md)。

### Image Composition Rules
1. **Save all images locally in `media/`** and reference them as `media/<filename>` so both OpenPPT Studio and `ppd2pptx.py --offline` stay 100% self-contained.
2. **Never stretch images.** Use `fit: { mode: "contain" }` when the full frame matters. Use `fit: { mode: "cover" }` when the edges can be trimmed. For detail views, set `crop` first and check the visible region after fitting.
3. **Mandatory Readability Scrim over Full-Bleed Photos:** Whenever placing text on top of a photo background, place a translucent gradient shape immediately behind the text (e.g., left-to-right `linear` gradient from `#0B0F19D8` at `pos: 0` to `#0B0F1933` at `pos: 1`) so contrast stays **≥ 4.5:1** across the entire text region.
4. **Never bake text or page numbers into background images.** Keep backgrounds pure imagery or pure `$bg` vector geometry so text stays 100% editable in PowerPoint and theme-switchable in OpenPPT Studio.

## 3. Offline Vector Icon Library (2,163 Font Awesome 7.x Icons)

Use `elementType: icon` with `iconName` and `fill: { type: "solid", color: "$primary" }` — **never use emoji (`🚀`, `🔥`, `✨`) as icons** in formal slides. Both OpenPPT Studio (SVG canvas) and `ppd2pptx.py` (native OOXML custom vector shape) render these losslessly:

- **AI & Tech**: `fas:microchip`, `fas:bolt`, `fas:cloud`, `fas:database`, `fas:server`, `fas:code`, `fas:diagram-project`, `fas:layer-group`, `fas:gears`, `fas:terminal`
- **Security & Trust**: `fas:shield-halved`, `fas:lock`, `fas:key`, `fas:eye`, `fas:fingerprint`, `fas:user-shield`, `fas:circle-check`
- **Business & Metrics**: `fas:chart-line`, `fas:chart-pie`, `fas:bullseye`, `fas:rocket`, `fas:trophy`, `fas:gauge-high`, `fas:coins`, `fas:globe`
- **Team & Workflow**: `fas:users`, `fas:sitemap`, `fas:arrows-rotate`, `fas:clock`, `fas:list-check`, `fas:lightbulb`, `fas:compass`

> Tip: Put icons inside a subtle `$surface` rounded badge (`40×40` or `48×48` shape behind a `20×20` or `22×22` centered icon) for clean visual hierarchy.

## 4. Modern Typography Policy

- **Default Heading & Body Font (Chinese / Bilingual)**: Use modern geometric/humanist sans-serif (`微软雅黑` or `思源黑体` / `PingFang SC`) paired with `Arial` or `Inter` for Latin text and KPI numbers:
  ```yaml
  fontFamily:
    latin: "Arial"
    ea: "微软雅黑"
  ```
- **Avoid `宋体` (SimSun) for modern tech, SaaS, product, or business decks.** Reserve serif fonts strictly for editorial pull-quotes (`editorial-warm`) or academic papers (`academic-metropolis`) where classic print character is intentional.
- **Maintain clear scale contrast**: Cover title `34–44pt` bold, slide action title `20–24pt` bold, KPI callout number `36–48pt` bold, card heading `14–16pt` bold, body `11.5–13pt` regular (`lineHeight: 1.45–1.6`), caption/source `9.5–10.5pt` `$muted`.

## 5. Mandatory Visual Self-Correction Loop

Before declaring any presentation finished:
1. Run `openppt validate <project> --design` → fix **all errors** and inspect contrast/bounds warnings.
2. When LibreOffice is installed, run `openppt images <project> --output <project>/.qa-images --force` and inspect `overview.jpg` visually.
3. Ask on every page: *Can readers find the focal point? Are related visuals and captions grouped clearly? Is any text cramped or wrapping awkwardly?* Fix weak pages in `.page` files, then export the final `.pptx`.

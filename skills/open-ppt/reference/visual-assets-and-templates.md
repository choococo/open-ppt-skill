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

### Image Channel Ladder（配图通道阶梯 · 联网找图优先 → 无网自动降级本地素材包）
动笔前先逐页探测可用配图通道，并在页面 `notes`（或 `solutionMeta.imageSpecs`）中写明本页选用的通道编号（`①–④`）；按以下优先级从高到低执行：
1. **① 真实业务证据与产品截图（软件 / 方案类 Deck 强制优先）**：凡涉及 SaaS、系统平台、CLI、Studio 或验收证据，必须优先采集/裁剪脱敏真实截图、报告局部或原生表格（存 `media/`），严禁用空框、无关概念图或仿真伪造截图替代。
2. **② 联网找图 / 宿主生图（封面、章节过渡与场景引入优先）**：
   - **可联网时优先网络检索高清免版权实拍/插图**（Unsplash / Pexels / Wikimedia Commons 等，与业务主题强相关）下载存至 `media/`，并在页脚或 `notes` 记录图片来源与用途；
   - **或调用宿主生图工具**（`image-generator` / Nano Banana / 任何可用生图 skill）生成无文字/无水印、预留 40% 干净标题区、配色贴合 `$primary` / `$bg` 的定制 Hero 图；
   - **严禁使用泛科技玻璃幕墙、握手、发光大脑等无关图库占位照**，且实景照不得挤占正文核验逻辑区。
3. **③ 无网 / 联网受限自动降级：OpenPPT 内置本地素材包（100% 离线零依赖）**：
   - 当宿主机无网络、外链不可达或生图工具不可用时，**自动无缝切换至本地内置素材包**，严禁留空白占位框：
     - **2,163 枚离线 Font Awesome 7 矢量图标库**（`elementType: icon` / `sb.add_icon([x, y, 20, 20], "fas:...")`，内置于 `engine/assets/fa_icons.json.gz`，无损缩放且自动绑定 `$primary`/`$accent` 主题色）；
     - **3 套纯 `$token` 本地 SVG 质感底纹**（`grid-subtle.svg`、`corner-glow.svg`、`editorial-frame.svg`，内置于 `engine/assets/textures/`）；
     - **8 套本地 MIT 模板预设与纯 `$token` 矢量构图积木**（`add_wireframe` 原型线框、`add_chart` 原生图表、`add_flow_5step` / `add_cross_material_flow` 有向流程图、`add_layered_arch` 分层架构、`SOL-01`–`SOL-06` 业务组件）。
4. **④ 纯 `$token` 原生矢量焦点硬底线**：无论在线还是离线，图形/视觉锚点区域须占主内容区 ≥ 25% —— **纯文字 + 大片留白按设计缺陷处理，不算极简风格**。

### 零配置批量搜图 CLI（`openppt fetch-image`）与统一画风生图模板
- **纪实 / 场景 / 地标 / 人物（严禁 AI 伪造）→ 用内置 CLI 批量并发检索免版权图**：
  ```bash
  # 单张检索（零配置默认走 Openverse / Wikimedia Commons；配置 PEXELS_API_KEY 自动优先 Pexels）
  openppt fetch-image "modern data center corridor blue light" -o /abs/path/my-deck/media/cover.jpg
  # 批量并发检索（1 次命令并行抓取封面+章节图，自动记录协议与来源到 media/image_sources.json）
  openppt fetch-image --batch /abs/path/my-deck/queries.json -o /abs/path/my-deck/media/
  ```
  - 协议护栏：仅接受 `CC0 / Public Domain / Pexels / CC BY / CC BY-SA`，自动拦截 `NC / ND / All Rights Reserved` 及非公网 SSRF URL。
- **概念插画 / 艺术封面 / 3D 等轴测 → 宿主生图统一画风公式（借鉴 `ppt-master` `Image_Generator`）**：
  - 整套 PPT 锁死 **1 种画风媒介**（`deck_rendering`，如 `3D isometric matte clay`、`architectural gouache on warm paper`、`minimalist frosted glass geometry`），每张图的提示词必须写一段连贯自然语言（禁止标签堆砌）：
    1. **媒介与色锚**：用具体材质描述（拉丝金属/暖白宣纸/哑光磨砂），把本稿 `$bg / $primary / $accent` HEX 作为材质色指导；
    2. **主体与视角**：交代单一明确主焦点与光影方向；
    3. **画幅与安静区**：明确 `composed as 1280x720 wide hero, leave left 42% clean quiet space for native title typography`；
    4. **硬约束**：`NO text, letters, numbers, labels, or watermarks anywhere. HEX codes are color guidance only.`

### 联网搜图提示词公式与「搜不到就不用」底线
为封面、章节过渡或概念页联网检索免版权实拍/插图时，使用以下 **4 段式检索词公式**，**最多尝试 2 次精准检索**：
```text
<具体业务实体/场景> + <主色调/光影> + <构图方向(minimal / wide / dark background)> + unsplash OR pexels
```
- **示例查询词**：
  - 网络安全/运维：`dark blue server room data center corridor minimal unsplash`
  - AI/SaaS 产品：`minimalist architectural light geometry dark slate abstract unsplash`
  - 金融/投研：`modern financial district architectural facade dusk minimal pexels`
  - 制造/工业：`automated robotics factory floor clean lighting wide unsplash`
- **验收与放弃红线（宁缺毋滥）**：
  1. 必须满足：横向构图（宽 ≥ 1200px）、无水印/无内置大字、与业务主题强相关；**严禁选用握手、发光大脑、浮夸蓝光键盘等土味占位图**。
  2. **搜不到 / 无网络 / 下载失败就立刻停止，绝不硬塞无关图片**：直接切换为 **瑞士风无框发丝线排版**（`add_swiss_statement` / `add_swiss_kpi_tower` / `add_swiss_wide_hero(None, ...)`）或 **本地内置素材包**（2,163 枚离线 FA7 矢量图标 `add_icon` + 3 套纯 `$token` SVG 纹理 + 原生图表/流程图）。
  3. **真实截图统一装裱**：对产品/系统真实截图，优先用纯 Python 工具 `openppt frame raw.png -o media/framed.png --ratio 16:10 --style swiss-grid` 统一比例与底纹（100% 保真不重画文字）。

### 瑞士国际主义 & 电子杂志风格预设（借鉴 Guizang 视觉体系）
除商务蓝/深碳发布会外，内置 **8 套高辨识度 `$token` 主题**（Studio 可一键切换）与 **4 个无圆角卡片墙的发丝线布局积木**：
- **瑞士国际主义（适合产品发布、事实分析、方法论）**：`swiss-ikb`（克莱因蓝 `#002FA7`）、`swiss-safety-orange`（安全橙 `#D93800`）、`swiss-lemon`（柠檬墨）、`swiss-lime-ink`（青柠墨）。
- **电子杂志 × 电子墨水（适合观点分享、白皮书、叙事汇报）**：`editorial-ink`（暖米白+纯墨黑）、`editorial-indigo`（靛蓝瓷）、`editorial-forest`（森墨）、`editorial-kraft`（牛皮纸）。
- **无框发丝线积木（降 `boxedCardPages` 利器）**：`add_swiss_statement()`（大字宣言）、`add_swiss_kpi_tower()`（发丝线 KPI 竖塔）、`add_swiss_duo_hairline()`（50/50 发丝线对切）、`add_swiss_wide_hero()`（21:9 宽图 + 三栏发丝线，无图自动退化为纯色大字横幅）。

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

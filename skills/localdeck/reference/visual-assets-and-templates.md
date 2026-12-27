# Visual Assets, Template-First Scaffolding & Typography Playbook

This playbook closes the visual gap between plain text-box decks and keynote-grade presentations. Follow it whenever creating a new deck from scratch or upgrading an existing one.

## 1. Template-First Workflow (Never Start from Blank Coordinates)

Instead of inventing raw layout grids from zero, pick one of the **8 verified MIT starter templates** bundled with the local `pptd-to-pptx` engine and scaffold from it first:

```bash
# List available local templates
python3 ~/.agents/skills/open-kimi-ppt/scripts/init_from_template.py --list

# Clone a starter template as your clean $token foundation
python3 ~/.agents/skills/open-kimi-ppt/scripts/init_from_template.py \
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

> Every template uses semantic `$token` colors (`$bg`, `$surface`, `$border`, `$text`, `$muted`, `$primary`, `$accent`) so users can switch all 8 themes live inside LocalDeck Studio with zero broken elements.

## 2. Visual Anchors & High-Impact Image Strategy

The single biggest visual differentiator between an average AI slide deck and a studio-grade presentation is **visual pacing and imagery**.

### Rule of Visual Rhythm
- **No more than 2 consecutive text-only slides.**
- Every **8–12 slide deck** should include:
  - **1 Hero Visual** on the Cover (`01.page`) — either a custom 16:9 editorial/3D/photographic image with a dark/light readability scrim OR a crisp asymmetric architectural Bento/vector focal panel.
  - **1–2 Section / Feature Visuals** — real product screenshots (when presenting software/hardware), generated 16:9 atmospheric imagery (when host agent provides an image generator such as `image-generator` / Nano Banana), or full-width visual callouts.
  - **Data Charts & Layered Diagrams** on quantitative/architecture pages (using PPTD v2 native `chart` types: `bar`, `line`, `pie`/`doughnut`, `area`, `radar`, `waterfall`, `funnel`, `sankey`) rather than dumping numbers into bullet lists.
  - **Offline Vector Icons** (`elementType: icon`) on feature cards, process steps, and capability grids.

### Image Composition Rules
1. **Save all images locally in `media/`** and reference them as `media/<filename>` so both LocalDeck Studio and `ppd2pptx.py --offline` stay 100% self-contained.
2. **Never stretch images.** Always use `fit: { mode: "cover" }` for photographic panels/backgrounds and `fit: { mode: "contain" }` for logos or UI screenshots with subtle `border: { color: "$border", width: 1 }`.
3. **Mandatory Readability Scrim over Full-Bleed Photos:** Whenever placing text on top of a photo background, place a translucent gradient shape immediately behind the text (e.g., left-to-right `linear` gradient from `#0B0F19D8` at `pos: 0` to `#0B0F1933` at `pos: 1`) so contrast stays **≥ 4.5:1** across the entire text region.
4. **Never bake text or page numbers into background images.** Keep backgrounds pure imagery or pure `$bg` vector geometry so text stays 100% editable in PowerPoint and theme-switchable in LocalDeck Studio.

## 3. Offline Vector Icon Library (2,163 Font Awesome 7.x Icons)

Use `elementType: icon` with `iconName` and `fill: { type: "solid", color: "$primary" }` — **never use emoji (`🚀`, `🔥`, `✨`) as icons** in formal slides. Both LocalDeck Studio (SVG canvas) and `ppd2pptx.py` (native OOXML custom vector shape) render these losslessly:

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
1. Run `export_pptx.py <deck.pptd> --validate-only` → fix **all errors** and inspect contrast/bounds warnings.
2. When LibreOffice is installed, run `export_images.py <deck.pptd> --output <project>/.qa-images --force` and inspect `overview.jpg` visually.
3. Ask on every page: *Does this page have a clear visual focal point? Is whitespace ≥ 30%? Is any text cramped or wrapping awkwardly?* Fix weak pages in `.page` files, then export the final `.pptx`.

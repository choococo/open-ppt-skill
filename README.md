# open-ppt-skill (`openppt`)

[English](README.md) | [简体中文](README.zh-CN.md) | [**Live OpenPPT Studio**](https://choococo.github.io/open-ppt-skill/)

[![Live Studio](https://img.shields.io/badge/Live%20Studio-GitHub%20Pages-0F172A.svg)](https://choococo.github.io/open-ppt-skill/)
[![Python 3.9+](https://img.shields.io/badge/python-3.9%2B-3776AB.svg)](#quick-start)
[![Zero Node.js](https://img.shields.io/badge/runtime-zero%20Node.js-10B981.svg)](#highlights)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-open--ppt-6366F1.svg)](#1-use-as-an-agent-skill)

**OpenPPT combines an Agent Skill, a pure-Python CLI, a strict quality/delivery gate, and a local visual editor for natively editable presentations.** Generate a PPTD v2 project with an AI agent, refine it live in OpenPPT Studio (with 31 semantic `$token` themes), validate layout & content rigor, and export a 100% editable PowerPoint (`.pptx`) file. You can also reverse-import any existing `.pptx` to redesign or beautify it.

Everything runs on **Python 3.9+ with only 4 lightweight core dependencies** (`python-pptx`, `PyYAML`, `Pillow`, `matplotlib`) — zero Node.js, zero Playwright, and zero cloud API keys required.

## Highlights

| Capability | What OpenPPT Offers |
| --- | --- |
| **31 Semantic `$token` Themes** | Includes **4 Swiss International** palettes (`swiss-ikb`, `swiss-safety-orange`, `swiss-lemon`, `swiss-lime-ink` with `accentInk`/`accentOn` contrast splitting), **4 Editorial Ink** palettes (`editorial-ink`, `editorial-indigo`, `editorial-forest`, `editorial-kraft`), and 23 consulting/tech/dark themes — all live-switchable in OpenPPT Studio. |
| **Composable Layout & Wireframe Library** | 6 registered B2B solution layouts (`SOL-01`–`SOL-06`), 6 frameless **Swiss International hairline layouts** (`add_swiss_cover`, `add_swiss_statement`, `add_swiss_kpi_tower`, `add_swiss_duo_hairline`, `add_swiss_wide_hero`, `add_swiss_split_closing`), 5 composite/multi-image builders (`add_before_after_split`, `add_feature_detail_split`, `add_architecture_layers`, `add_hero_plus_side_thumbs`, `add_gallery_3col`), **5 pure-`$token` wireframes** (`saas-window`, `mobile-frame`, `terminal-cli`, `audit-report`, `split-diff`), semantic red/green status pills (`tone="auto"`), and subtle shadows. |
| **Pure-Python Screenshot Framing (`openppt frame`)** | Losslessly frames raw UI/terminal screenshots onto ratio-locked canvases (`21:9`, `16:10`, `16:9`, `4:3`, `1:1`) with quiet Swiss dot-matrix (zero shadow by default) or procedural Editorial paper grain — never redraws or distorts text. |
| **Pure-Gate Scoring & Delivery Gate (`openppt score`)** | **20-item Hygiene Gate** (`A1.1`–`A4.6`, pixel-level WCAG contrast on cropped photos, union whitespace, jitter, overlap) + **`S0–S10` B2B Content Audit** (actual-screen reading rhythm `S9`, case evidence→verdict link `S10`, check-item coverage `S8`) + **v2/v3 dual-judge 100-pt rubric** + unified `DELIVERABLE` / `PENDING_REVIEW` / `BLOCKED` gate (`--strict-delivery`). |
| **Local Visual Studio (`openppt serve`)** | Pure-Python local workbench with native OS folder picker, snap-to-grid dragging, `Shift` multi-select alignment, inline text/table editing, snapshot rollback, AI revision queue, and `--daemon` background auto-reuse (seamlessly hot-switches to newly generated decks on port `55173`). |
| **2,163 Offline Vector Icons & Native PPTX** | Bundled Font Awesome 7 vector icons exported as native OOXML `a:custGeom`, real PowerPoint tables, editable native charts, and `fade` / `morph` slide transitions. |

## Architecture & Workflow

![OpenPPT Architecture Diagram](docs/images/architecture.png)

```text
PPTD project
├── deck.pptd           Slide order, canvas size and semantic $token theme
├── pages/*.page        Text, images, charts, tables, wireframes and vector icons
├── media/              Local assets (photos, framed screenshots, mock schematics)
└── solution-plan.yaml  Optional B2B checklist, scene mode & per-slide image plan
```

Create a project with `openppt init` or import a deck with `openppt import-pptx`. Frame screenshots with `openppt frame`, validate with `openppt validate --design`, audit with `openppt score --genre report --rubric v3 --strict-delivery`, export with `openppt export`, and preview live with `openppt serve --dir ./my-deck --daemon --open`.

To embed Studio in another app, use the [Studio adapter](src/openppt/studio/adapter.js) with `?embed=1` and an explicit host `allowedOrigin`.

## Visual Showcase

### Swiss International Frameless Showcase (`swiss-ikb`, 0% Card-Wall, 100/100 Lv.1 Score)

6-slide showcase demonstrating full-bleed Klein Blue cover, 40pt inverse-weight statement, proportional KPI tower, hairline duo split, zero-shadow `openppt frame` 21:9 Studio screenshot, and 50/50 Ink-vs-Paper split closing:

![Swiss International 6-Slide Showcase](docs/images/swiss-international-showcase.jpg)

### OpenPPT Studio — Live Web & Local Workbench

> **Try it online (zero install):** [https://choococo.github.io/open-ppt-skill/](https://choococo.github.io/open-ppt-skill/)
> Open directly in your browser to explore all **31 `$token` themes**, search **2,163 vector icons**, test **8 built-in MIT templates**, or open any local `.pptd` folder via the Browser File System API.

| Studio Feature | What You Can Do | Online (GitHub Pages) | Local (`openppt serve`) |
| --- | --- | :---: | :---: |
| **Live Theme & Style Recoloring** | One-click global recoloring across **31 semantic `$token` palettes** (10 Business Blue, 7 Dark Keynote, 14 Minimal/Swiss/Editorial) + **4 surface style presets** (Sharp Compact, Soft Balanced, Large Radius, Glass Pill). | ✅ | ✅ |
| **2,163 Vector Icons & Asset Drawer** | Search and insert **2,163 Font Awesome 7 vector icons** (Chinese/English synonyms + Solid / Regular / Brands filters), native editable OOXML charts, shapes, tables, images, and text blocks. | ✅ | ✅ |
| **16 One-Click Composable Blocks & Multi-Image Wireframes** | Right-side **Assets** drawer ships with **8 composite business blocks** (Frameless Dual Compare, Q1–Q4 Timeline, 4-Col Solution Cards, 5-Layer Architecture with Governance Column, 5-Step Flow Loop, 4-KPI Hairline Strip, Stepped Roadmap, Bottom Takeaway Bar) + **8 multi-image & wireframe grids** (1 Large + 2 Small Hero Collage, 2×2 Gallery, 3-Col Magazine Gallery, Staggered Collage, List + Collage, 1 Hero + 4 Thumbs, SaaS Dashboard Wireframe, Mobile App Frame) — all `$token`-bound for instant recoloring. | ✅ | ✅ |
| **WYSIWYG Canvas & Presentation** | Snap-to-grid dragging & resizing, `Shift` multi-select alignment, double-click inline text & table editing, undo/redo, and full-screen slideshow presentation mode. | ✅ | ✅ |
| **Open Local `.pptd` & 8 Templates** | Switch between **8 built-in MIT templates** or open a local `.pptd` project folder directly in Chromium-based browsers (read & write back via File System Access API). | ✅ | ✅ |
| **Inspector, QA & YAML Source** | 4-tab right drawer (**Properties / Assets / QA / Source**) for fine-grained coordinates, color tokens, and direct PPTD YAML inspection. | ✅ (Props / Assets / Source) | ✅ (Full + Design QA) |
| **SSE Live Reload & Native `.pptx` Export** | Native OS folder picker, instant SSE hot-reload when an AI agent edits slides, revision snapshots, AI revision notes queue, `--daemon` workspace hot-switch, and 1-click native `.pptx` export. | — | ✅ |

| Light Consulting Blue (Default) | Dark Bento Theme & Live Recoloring |
| :---: | :---: |
| ![OpenPPT Studio Light Mode](docs/images/studio-light.png) | ![OpenPPT Studio Dark Mode](docs/images/studio-dark-theme.png) |

### End-to-End 10-Slide Export Overview

Exported locally with `openppt export --transition morph` and rendered to slide thumbnails:

![10-Slide Export Overview](docs/images/deck-overview.jpg)

### Slides Exported from Built-in Templates

These slides were exported to PPTX with OpenPPT and rendered in LibreOffice. The figures are illustrative.

| [KPIs and a native table](templates/consulting-clean/pages/03_table_kpi.page) | [Trend analysis with a native line chart](templates/editorial-warm/pages/02_editorial_trend.page) |
| --- | --- |
| ![Key metrics and product table](docs/images/kpi-table.png) | ![Multi-series line chart and takeaway](docs/images/editorial-warm.png) |
| [Waterfall chart with commentary](templates/consulting-clean/pages/02_chart_insight.page) | [Dual-axis combination chart](templates/dark-keynote/pages/02_dark_chart.page) |
| ![Cash flow waterfall chart with commentary](docs/images/consulting-clean.png) | ![Dark bar and line combination chart](docs/images/dark-keynote.png) |

**Chart editing.** OpenPPT supports 13 chart types. Standard single-axis bar, line, area, pie (including doughnut), radar, scatter and bubble charts export as native PowerPoint charts with editable data. Waterfall charts, dual-axis combinations and other complex charts export as high-resolution images while keeping their source data in PPTD.

---

## Quick Start

### 1. Use as an Agent Skill

```bash
# Fastest: Install the Agent Skill directly from GitHub
npx skills add choococo/open-ppt-skill --skill open-ppt
pip install git+https://github.com/choococo/open-ppt-skill.git

# Or one-command Node wrapper setup (bootstraps isolated Python venv + links Agent Skill)
npx github:choococo/open-ppt-skill setup
```

Claude Code Marketplace manifest is also included at `.claude-plugin/marketplace.json`.

### 2. Use as a Standalone CLI & Local Studio

```bash
pip install -e .

# 1. Scaffold from one of the 8 MIT starter templates
openppt init --list-templates
openppt init -t consulting-clean -o ./my-deck --title "Q4 Product Strategy"

# 2. Fetch open-licensed stock/public images in parallel (zero-config Openverse/Wikimedia; optional Pexels)
openppt fetch-image "modern data center corridor blue light" -o ./my-deck/media/cover.jpg

# 3. Losslessly frame raw screenshots (21:9 | 16:10 | 16:9 | 4:3 | 1:1)
openppt frame ./raw-ui.png -o ./my-deck/media/ui.png --ratio 21:9 --style swiss-ikb

# 4. Single-pass build: validate + score + export .pptx + incremental overview.jpg + launch Studio
openppt build ./my-deck --genre report --rubric v3 --transition fade --serve

# 5. Individual commands (when running steps separately)
openppt validate ./my-deck --design
openppt score ./my-deck --genre report --rubric v3 --render -o ./my-deck/score-report.md
openppt export ./my-deck -o ./my-deck/strategy.pptx --transition fade --force
openppt serve --dir ./my-deck --port 55173 --daemon --open
openppt import-pptx ./existing.pptx -o ./imported-deck
```

---

## Built-in Assets

- **8 Starter Templates** (`templates/`): `consulting-clean`, `dark-keynote`, `editorial-warm`, `academic-metropolis`, `bento-saas`, `catppuccin-dev`, `swiss-minimal`, `tech-architecture`.
- **31 Color Palettes** (`src/openppt/engine/assets/palettes.json`): 4 Swiss International (`swiss-ikb`, `swiss-safety-orange`, `swiss-lemon`, `swiss-lime-ink`), 4 Editorial Ink (`editorial-ink`, `editorial-indigo`, `editorial-forest`, `editorial-kraft`), plus 23 Consulting Blue, Tech/SaaS, Dark Keynote, Catppuccin, Nord, Rosé Pine, and ESG palettes.
- **2,163 Offline Vector Icons** (`src/openppt/engine/assets/fa_icons.json.gz`): Exported as native OOXML `a:custGeom` shapes (lossless scaling & recolorable in PowerPoint).

---

## Security & Local-First Guarantees

- **100% Local & Offline-Capable**: Core export (`openppt export --offline`), validation, screenshot framing, and Studio run locally on Python with zero cloud API keys or telemetry.
- **SSRF Protection**: Remote image downloads in `ppd2pptx` enforce `http`/`https`-only schemes and block loopback, localhost, RFC 1918 private networks, and cloud metadata IPs (`169.254.169.254`).
- **Studio Localhost Hardening**: Binds to `127.0.0.1` by default, enforces `Sec-Fetch-Site` + `Origin` CSRF checks on all mutating `POST`/`DELETE` endpoints, confines static assets via `.resolve()`, sanitizes rich HTML against XSS, and requires explicit `allowedOrigin` in `?embed=1` mode.
- **Safe Parsing & Execution**: Uses `yaml.safe_load` and parameterized subprocess calls only (zero `eval`, `exec`, or `shell=True`).

---

## References & Acknowledgements

`open-ppt-skill` builds upon, benchmarks against, and integrates ideas from the following open-source projects (full third-party attributions in [NOTICE](NOTICE)):

- **[Binaryify/open-kimi-ppt-skill](https://github.com/Binaryify/open-kimi-ppt-skill)** (MIT) — Original PPTD v2 format specification, presentation skill workflow, and initial editor inspiration.
- **[yanyintingyou/pptd-to-pptx](https://github.com/yanyintingyou/pptd-to-pptx)** (MIT) — Core deterministic PPTD v2 ↔ PPTX conversion engine, native OOXML chart builder, and reverse PPTX importer.
- **[op7418/guizang-ppt-skill](https://github.com/op7418/guizang-ppt-skill)** (MIT) — Inspiration for the Swiss International & Editorial Ink dual visual systems, `accentInk`/`accentOn` semantic contrast token splitting, layout registration discipline, and CleanShot-style screenshot framing.
- **[hugohe3/ppt-master](https://github.com/hugohe3/ppt-master)** (MIT) — Benchmark reference for native DrawingML visual polish (semantic status badges, card depth shadows, and strict export quality gates).
- **[Font Awesome 7 Free Icons](https://fontawesome.com/)** (CC BY 4.0) — Offline vector icon path database bundled in `fa_icons.json.gz`.
- **Design & Palette Inspirations** — [Catppuccin](https://github.com/catppuccin/catppuccin) (MIT), [Nord](https://www.nordtheme.com/) (MIT), [Rosé Pine](https://rosepinetheme.com/) (MIT), [Flexoki](https://stephango.com/flexoki) (MIT), and [Metropolis Beamer](https://github.com/matze/mtheme) (CC BY-SA 4.0).

## License

OpenPPT is released under the [MIT License](LICENSE). See [NOTICE](NOTICE) for full third-party credits.

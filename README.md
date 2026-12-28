# open-ppt-skill (`openppt`)

[English](README.md) | [简体中文](README.zh-CN.md)

[![Python 3.9+](https://img.shields.io/badge/python-3.9%2B-3776AB.svg)](#quick-start)
[![Zero Node.js](https://img.shields.io/badge/runtime-zero%20Node.js-10B981.svg)](#highlights)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-open--ppt-6366F1.svg)](#1-use-as-an-agent-skill)

**OpenPPT combines an Agent Skill, a Python CLI and a local visual editor for presentations.** Generate a PPTD v2 project with an agent, refine it in OpenPPT Studio and export an editable PowerPoint file. You can also import an existing PPTX to reuse its content and layout.

The local editor, validator and exporter run on Python. Studio opens in your browser. Once installed, you can work offline with local assets without Node.js or cloud API keys.

## Highlights

| Task | What OpenPPT offers |
| --- | --- |
| Plan a slide | The [design router](skills/open-ppt/reference/slide-design-router.md) maps audience tasks to layouts. The [visual composition guide](skills/open-ppt/reference/visual-composition.md) covers content selection, image grouping, space allocation and layout review. |
| Build a page | Start with one of 8 templates. Insert a KPI trio, a three-step process, a two-column comparison, a timeline or a grid of image placeholders from the Assets panel. |
| Coordinate colors and icons | Switch between 23 palettes for elements that use theme tokens. Search 2,163 offline vector icons in English or Chinese, filter by solid, regular or brand styles, and browse results by page. |
| Refine and revise | Snap elements into place, Shift-select to align multiple objects, and double-click text or table cells to edit. Save and restore snapshots or leave revision notes for an agent on selected elements. |
| Check before export | `openppt validate --design` checks structure, asset paths, whitespace, alignment and text contrast. It samples the area under text on cropped local raster images. LibreOffice can render slide previews. |
| Deliver editable files | Keep both the PPTD project and the PPTX. Edit text, shapes, tables, vector icons and supported native charts in PowerPoint. Choose fade, morph or no transitions. |

## Visual showcase

### OpenPPT Studio

Local editing workbench with snap-to-grid dragging, `Shift` multi-select alignment, inline text and table editing, snapshot rollback, AI request queue, and live theme switching across 23 palettes:

| Light Consulting Blue (Default) | Dark Bento Theme & Live Recoloring |
| :---: | :---: |
| ![OpenPPT Studio Light Mode](docs/images/studio-light.png) | ![OpenPPT Studio Dark Mode](docs/images/studio-dark-theme.png) |

### End-to-End 10-Slide Export Overview

Exported locally with `openppt export --transition morph` and rendered to slide thumbnails:

![10-Slide Export Overview](docs/images/deck-overview.jpg)

### Slides exported from built-in templates

These slides were exported to PPTX with OpenPPT and rendered in LibreOffice. The figures are illustrative.

| [KPIs and a native table](templates/consulting-clean/pages/03_table_kpi.page) | [Trend analysis with a native line chart](templates/editorial-warm/pages/02_editorial_trend.page) |
| --- | --- |
| ![Key metrics and product table](docs/images/kpi-table.png) | ![Multi-series line chart and takeaway](docs/images/editorial-warm.png) |
| [Waterfall chart with commentary](templates/consulting-clean/pages/02_chart_insight.page) | [Dual-axis combination chart](templates/dark-keynote/pages/02_dark_chart.page) |
| ![Cash flow waterfall chart with commentary](docs/images/consulting-clean.png) | ![Dark bar and line combination chart](docs/images/dark-keynote.png) |

**Chart editing.** OpenPPT supports 13 chart types. Standard single-axis bar, line, area, pie (including doughnut), radar, scatter and bubble charts export as native PowerPoint charts with editable data. Waterfall charts, dual-axis combinations and other complex charts export as high-resolution images. Their source data stays in PPTD.

## Architecture & Workflow

![OpenPPT Architecture Diagram](docs/images/architecture.png)

```text
PPTD project
├── deck.pptd       Slide order, canvas size and theme
├── pages/*.page    Text, images, charts, tables and icons for each slide
└── media/          Local assets
```

Create a project with `openppt init` or import a deck with `openppt import-pptx`. Edit locally with `openppt serve`, run `openppt validate --design` and export with `openppt export`.

To embed Studio in another app, use the [Studio adapter](src/openppt/studio/adapter.js) with `?embed=1` and an explicit host `allowedOrigin`.

---

## Quick Start

### 1. Use as an Agent Skill

```bash
# Run from the parent directory. Skip git clone if you already have the repository.
git clone https://github.com/<your-github-user>/open-ppt-skill.git
pip install -e ./open-ppt-skill

# Option A: Install via the skills CLI
npx skills add ./open-ppt-skill

# Option B: Symlink into your agent's skills directory instead
mkdir -p ~/.agents/skills
ln -s "$(pwd)/open-ppt-skill/skills/open-ppt" ~/.agents/skills/open-ppt
```

Claude Code Marketplace manifest is also included at `.claude-plugin/marketplace.json`.

### 2. Use as a Standalone CLI & Local Studio

```bash
pip install -e .

# 1. Scaffold from one of the 8 MIT starter templates
openppt init --list-templates
openppt init -t consulting-clean -o ./my-deck --title "Q4 Product Strategy"

# 2. Validate syntax, text contrast, and Lv.1 design score
openppt validate ./my-deck --design

# 3. Preview & visually edit in the local OpenPPT Studio
openppt serve --dir ./my-deck --open

# 4. Export native editable PPTX (fade | morph | none)
openppt export ./my-deck -o ./my-deck/strategy.pptx --transition morph --force

# 5. Optional: reverse-import an existing .pptx or render QA thumbnails via LibreOffice
openppt import-pptx ./existing.pptx -o ./imported-deck
openppt images ./my-deck -o ./my-deck/.qa-images --force
```

---

## Built-in Assets

- **8 Starter Templates** (`templates/`): `consulting-clean`, `dark-keynote`, `editorial-warm`, `academic-metropolis`, `bento-saas`, `catppuccin-dev`, `swiss-minimal`, `tech-architecture`.
- **23 Color Palettes** (`src/openppt/engine/assets/palettes.json`): Consulting Blues, Tech/SaaS, Editorial Warm, Dark Keynotes, Black & Gold, Platinum Minimal, Navy Editorial, Catppuccin, Nord, Rosé Pine, Swiss Minimal, ESG Green.
- **2,163 Offline Vector Icons** (`src/openppt/engine/assets/fa_icons.json.gz`): Exported as native OOXML `a:custGeom` shapes (lossless scaling & recolorable in PowerPoint).

---

## References & Acknowledgements

`open-ppt-skill` builds upon and unifies ideas from the following open-source projects (full attribution in [NOTICE](NOTICE)):

- **[Binaryify/open-kimi-ppt-skill](https://github.com/Binaryify/open-kimi-ppt-skill)** (MIT) — Original PPTD v2 format specification, presentation skill workflow, and initial editor inspiration.
- **[yanyintingyou/pptd-to-pptx](https://github.com/yanyintingyou/pptd-to-pptx)** (MIT) — Core deterministic PPTD v2 ↔ PPTX conversion engine, native OOXML chart builder, and reverse PPTX importer.
- **[Font Awesome 7 Free Icons](https://fontawesome.com/)** (CC BY 4.0) — Offline vector icon path database bundled in `fa_icons.json.gz`.
- **Design & Palette Inspirations** — [Catppuccin](https://github.com/catppuccin/catppuccin) (MIT), [Nord](https://www.nordtheme.com/) (MIT), [Rosé Pine](https://rosepinetheme.com/) (MIT), [Flexoki](https://stephango.com/flexoki) (MIT), and [Metropolis Beamer](https://github.com/matze/mtheme) (CC BY-SA 4.0).

## License

OpenPPT is released under the [MIT License](LICENSE). See [NOTICE](NOTICE) for full third-party credits.

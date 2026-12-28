# open-ppt-skill (`openppt`)

[English](README.md) | [简体中文](README.zh-CN.md)

[![Python 3.9+](https://img.shields.io/badge/python-3.9%2B-3776AB.svg)](#quick-start)
[![Zero Node.js](https://img.shields.io/badge/runtime-zero%20Node.js-10B981.svg)](#why-open-ppt-skill)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Agent Skill](https://img.shields.io/badge/Agent%20Skill-open--ppt-6366F1.svg)](#use-as-an-agent-skill)

**A 100% pure-local, zero-Node.js AI presentation engine & Agent Skill.**
Turn AI conversations into structured **PPTD v2** slide projects, visually fine-tune them in the built-in pure-Python **OpenPPT Studio**, lint typography/whitespace/contrast with the deterministic **Lv.1 Design Linter**, and export **100% native editable `.pptx`** files (with `fade` or PowerPoint `morph` transitions) — completely offline, with zero external API keys or browser binaries.

---

## Visual Showcase

### OpenPPT Studio — Pure-Python Local Visual Editor & 23 WCAG AA Themes
Drag & resize elements with magnetic snap guides, Shift multi-select alignment, double-click inline text & table cell editing, arrow-key slide navigation, revision snapshots & rollback, and live `$token` SVG theme switching:

| Light Consulting Theme | Dark Bento Theme & Live Palette Switcher |
| :---: | :---: |
| ![OpenPPT Studio Light](docs/images/studio-light.png) | ![OpenPPT Studio Dark](docs/images/studio-dark-theme.png) |

### End-to-End Generated Deck Overview (Native Editable PPTX)
Rendered directly from a 10-slide PPTD v2 deck exported via `openppt export --transition morph`:

![Generated 10-Slide Deck Overview](docs/images/deck-overview.jpg)

---

## Architecture & Workflow

![OpenPPT System Architecture](docs/images/architecture.png)

```text
AI Agent (skills/open-ppt)
        │  Generates structured YAML/JSON slides + $theme tokens
        ▼
project/
├── deck.pptd           (manifest, canvas size, semantic theme.colors)
├── pages/*.page        (per-slide elements, 5-layer roles, charts, tables, icons)
└── media/*             (local images & $token-themeable .svg backdrops)
        │
        ├──▶ openppt validate --design   (Schema + WCAG AA + Lv.1 Design Linter)
        ├──▶ openppt serve --open        (Pure-Python OpenPPT Studio on 127.0.0.1)
        └──▶ openppt export --transition morph  ──▶  deck.pptx (100% native editable)
```

---

## Why `open-ppt-skill`?

- **Pure Python 3.9+, Zero Node.js**: One lightweight repository (`~3.5 MB`) replaces dual Python + Node stacks. No Chromium downloads, no cloud accounts, no reverse-engineered APIs.
- **One Repo = Agent Skill + Python CLI + Visual Studio**: Works out of the box with Antigravity, Claude Code, ZCode, Codex, and Cursor via `skills/open-ppt/SKILL.md`.
- **Built-in Anti-Slop Design System**: Ships with `slide-design-router.md` (content-to-slide routing, 5-layer typography decomposition, 3 zero-card architecture archetypes, `≥ 11.5pt` readability floor) + **8 MIT starter templates** + **23 WCAG AA palettes** + **2,163 offline Font Awesome 7 vector icons** + **13 native OOXML chart types**.
- **Web AI Platform Embed Ready (`?embed=1`)**: `src/openppt/studio/adapter.js` cleanly separates `LocalHttpAdapter` and `PostMessageAdapter` (strict `allowedOrigin` allowlist, zero `*` wildcards) so multi-tenant Web AI platforms can embed OpenPPT Studio safely inside a sandboxed `iframe` paired with stateless `--offline` PPTX export workers.

---

## Quick Start

### 1. Use as an Agent Skill

```bash
# Option A: Install via skills CLI (once published on GitHub)
npx skills add <your-github-user>/open-ppt-skill
pip install -r open-ppt-skill/requirements.txt   # or: pip install openppt

# Option B: Clone locally and symlink into your agent's skills directory
git clone https://github.com/<your-github-user>/open-ppt-skill.git
pip install -r open-ppt-skill/requirements.txt
ln -s "$(pwd)/open-ppt-skill/skills/open-ppt" ~/.agents/skills/open-ppt
```

Claude Code Marketplace manifest is also included at `.claude-plugin/marketplace.json`.

### 2. Use as a Standalone CLI & Local Studio

```bash
pip install -r requirements.txt
pip install -e .

# 1. Scaffold from one of the 8 MIT starter templates
openppt init --list-templates
openppt init -t consulting-clean -o ./my-deck --title "Q4 Product Strategy"

# 2. Validate syntax, WCAG contrast, and Lv.1 design score
openppt validate ./my-deck --design

# 3. Preview & visually edit in the pure-Python OpenPPT Studio
openppt serve --dir ./my-deck --open

# 4. Export native editable PPTX (fade | morph | none)
openppt export ./my-deck -o ./my-deck/strategy.pptx --transition morph --force

# 5. Optional: reverse-import an existing .pptx or render QA thumbnails via LibreOffice
openppt import-pptx ./existing.pptx -o ./imported-deck
openppt images ./my-deck -o ./my-deck/.qa-images --force
```

---

## Built-in Assets

- **8 MIT Starter Templates** (`templates/`): `consulting-clean`, `dark-keynote`, `editorial-warm`, `academic-metropolis`, `bento-saas`, `catppuccin-dev`, `swiss-minimal`, `tech-architecture`.
- **23 WCAG AA Color Palettes** (`src/openppt/engine/assets/palettes.json`): Consulting Blues, Tech/SaaS, Editorial Warm, Dark Keynotes, Black & Gold, Platinum Minimal, Navy Editorial, Catppuccin, Nord, Rosé Pine, Swiss Minimal, ESG Green.
- **2,163 Offline Vector Icons** (`src/openppt/engine/assets/fa_icons.json.gz`): Exported as native OOXML `a:custGeom` shapes (lossless scaling & recolorable in PowerPoint).

---

## References & Acknowledgements

`open-ppt-skill` builds upon and unifies ideas from the following outstanding open-source projects (see [NOTICE](NOTICE) for full attribution details):

- **[Binaryify/open-kimi-ppt-skill](https://github.com/Binaryify/open-kimi-ppt-skill)** (MIT) — Original PPTD v2 format specification, presentation skill workflow, and initial editor inspiration.
- **[yanyintingyou/pptd-to-pptx](https://github.com/yanyintingyou/pptd-to-pptx)** (MIT) — Core deterministic PPTD v2 ↔ PPTX conversion engine, native OOXML chart builder, and reverse PPTX importer.
- **[Font Awesome 7 Free Icons](https://fontawesome.com/)** (CC BY 4.0) — Offline vector icon path database bundled in `fa_icons.json.gz`.
- **Design & Palette Inspirations** — [Catppuccin](https://github.com/catppuccin/catppuccin) (MIT), [Nord](https://www.nordtheme.com/) (MIT), [Rosé Pine](https://rosepinetheme.com/) (MIT), [Flexoki](https://stephango.com/flexoki) (MIT), and [Metropolis Beamer](https://github.com/matze/mtheme) (CC BY-SA 4.0).

## License

Released under the [MIT License](LICENSE).

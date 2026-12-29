---
name: open-ppt
description: Create, edit, replicate, preview, validate, and export native editable PowerPoint (.pptx) presentations 100% locally with zero Node.js or external API dependencies. Use whenever the user asks to make a PPT, slide deck, pitch deck, keynote, architecture presentation, infographic, poster, or edit/convert a .pptx/.pptd file (做PPT、生成演示文稿、美化PPT). Default deliverables are BOTH a self-contained PPTD v2 project folder (.pptd + pages/ + media/) and a locally exported editable .pptx (fade or morph transitions).
license: MIT
compatibility: Python 3.9+ (python-pptx, PyYAML, Pillow, matplotlib). 100% offline capable, zero Node.js required; LibreOffice optional for slide image QA.
metadata:
  version: "0.1.0"
  tags:
    - ppt
    - pptx
    - presentation
    - slides
    - pptd
    - local-first
---

# OpenPPT — Pure-Python Local Presentation Skill

`open-ppt` is a **100% local, zero-Node.js, zero-external-API** AI presentation workflow powered by the PPTD v2 YAML/JSON intermediate DSL, an embedded pure-Python visual Studio (`openppt serve`), a deterministic Lv.1 Design Linter (`openppt validate --design`), and a native OOXML PPTX engine (`openppt export`).

**Default deliverables (unless the user explicitly asks for PPTD-only):**
1. A self-contained PPTD v2 project directory (`<deck>.pptd` + `pages/*.page` + `media/*`);
2. The matching native editable `.pptx` exported locally via `openppt export`.

## Invocation Helper
Use `openppt ...` if installed in `PATH`, or invoke the bundled zero-install runner directly:
```bash
python3 <skill_dir>/scripts/run_openppt.py <command> [args...]
```

## Workflow

### Step 0: Check local prerequisites
Only **Python 3.9+** (`python-pptx`, `PyYAML`, `Pillow`, `matplotlib`) is required — no Node.js, no browser binary, and no cloud API keys. LibreOffice (`soffice`) is optional for `openppt images` visual QA.

### Step 1: Read the design router & quick reference
Read all user-supplied files plus:
- `reference/slide-design-router.md` (**master decision table**: content-to-slide routing, native-vector-first & `≥11.5pt` readability floor, product/functional/system architecture distinction, hybrid "Textless 3D `$token` SVG Backdrop + Native Editable Text" pattern, table/chart selection, media sourcing, and copy contract);
- `reference/pptd-quickref.md` (fast ≤150-line syntax cheatsheet; read full `reference/pptd.md` only when needed);
- `reference/visual-composition.md` for pages that combine images with explanations, compare multiple visuals, or arrange evidence, diagrams and text in several regions. Use it before choosing coordinates. Apply `reference/design-principles.md` for reading density and type sizes.
- `reference/narrative-frameworks.md` for commercial storytelling (SCQA opening, Pyramid Principle MECE breakdown, Question-Proof data comparisons, Evidence-to-Claim mapping), upfront 2–3 style-direction discovery on major decks, and full-bleed photo scrim / frosted glass overlays (`add_scrim_hero`, `add_frosted_panel`).
- `reference/design-director-review.md` when beautifying an existing `.pptx` or polishing an executive/high-stakes draft: run a read-only **5-question Design Director audit** first, then execute surgical rewrites under the Zero-Mutation Data Guardrail.
- Supporting references as needed: `reference/aesthetic-systems.md`, `reference/section-blueprints.md`, `reference/design-principles.md`, `reference/color-system.md`, `reference/visual-assets-and-templates.md`, `reference/slides_categories.md`.

### Step 2: Plan & scaffold from a verified template
1. Pick **1 Aesthetic System** (`A1–A6`). Before choosing each layout (`L1–L14`), write one sentence in the working storyboard: “First notice [specific evidence], then [decide or do what].” For mixed layouts, identify what each image shows, which conditions must stay visible, and where its explanation belongs. Allocate space around the hardest detail to read. For comparisons, keep the scale, caption baseline and key reference points aligned. Change the layout when the reading task changes.
2. Scaffold from the closest of the 8 MIT starter templates:
   ```bash
   openppt init --template consulting-clean --output /abs/path/my-deck --title "Deck Title"
   ```
3. If editing or beautifying an existing `.pptx`, reverse-import it first, then choose the explicit mode: **Fidelity Beautify** (preserve verbatim copy/numbers, redesign hierarchy & native objects) vs. **Full Refactor** (default: tighten AI-slop copy, restructure information architecture, and redesign visuals):
   ```bash
   openppt import-pptx /abs/path/source.pptx --output /abs/path/my-deck
   ```
4. **Human-in-the-loop rule**: if the user already edited the deck in OpenPPT Studio, always re-read the latest `.pptd`, `pages/*.page`, and `.pptd-studio/ai-requests.json` from disk before making follow-up AI revisions.

### Step 3: Author high-craft slides (Anti-Slop Redlines)
- **5-Layer Decomposition ("守 1 · 求 2 · 目标 3")**: structure content into `role: title | viewpoint | label | body | note`.
- **3-Second Focal Test & Restraint ("1 Hero + N Quiet")**: every slide must pass a 3-second squint test with **one clear visual focal point** (an inverted `$primary` hero block/step, a 48–72pt focal metric, a high-contrast chart, or a full-bleed scrim visual) while secondary blocks stay quiet (`$surface` / `$muted`). Use distinct size, color, and micro-decoration tiers across Page Title → Card Title → Body → Metadata. Cap bottom `Takeaway Bar` to **`≤ 30%`** of slides (never >2 consecutive pages), and insert at least 1 dark/`$primary`-inverted focal or divider slide every 3–4 content pages.
- **No card walls, template repetition, or AI-slop copy**: keep boxed-card slides `≤ 25%` of the deck, never repeat consecutive 3-col/4-col/grid layouts ("the same template filled 5 times"), and ban gaudy card top (3–6px) or left vertical (4–6px) accent stripes, unnecessary glows/gradients, and heavy drop shadows. Strip hollow 4-character buzzwords ("赋能/抓手/压舱石/双引擎") and **never repeat the same claim 3 times** across Title + Subtitle + Bottom Takeaway Bar. Restrained 1–2px structural rules (grid lines, editorial hairlines, cover anchor rules, table dividers) are encouraged to establish clear hierarchy.
- **Data & Rule Zero-Mutation Guardrail**: never alter user-supplied numbers, targets, dates, or business rules/policies. Any derived calculation (e.g., YoY delta or combined share) must include its explicit formula in `notes` or the delivery summary; any AI-proposed new action or policy must be presented separately or tagged `[建议项]`, never silently written as established fact.
- **Theme tokens everywhere**: define semantic `theme.colors` (`bg`, `surface`, `surface2`, `primarySoft`, `border`, `text`, `muted`, `primary`, `accent`) and reference them as `$token` so all 23 Studio palettes recolor cleanly.
- **Signal-Only Icons, Native Tables/Charts, Wireframes & Composite Blocks**:
  - **Signal-Only Vector Icons** (`elementType: icon` / `sb.add_icon([x, y, 18, 18], "fas:...")`): use icons **only when they add scanning value** (recurring categories, states, or actions). Keep one style (`fas` or `far`), map recurring concepts consistently, and **omit decorative icons and gratuitous English/pinyin filler** when the text is already clear.
  - **Native Editable Tables & Charts (No Box-Fakeups)**: whenever a slide has structured comparisons or 3+ data points/trends/shares, render real OOXML `elementType: table` or `elementType: chart` (`bar`, `line`, `pie`/`doughnut`, `area`, `radar`, `waterfall`, `funnel`, `sankey`) — **never fake tables or charts with `shape` + `text` boxes**. Prefer comparison views (YoY, actual vs. target, share shift) over isolated vanity totals.
  - **Multi-Photo Grids & Abstract Wireframes**: combine real product screenshots or royalty-free web photos (`fit: cover/contain`, saved locally in `media/`) using `L15` (4-col portfolio), `L16` (list + 1-big-2-small collage), `L17` (1 main + 4 thumbs), or `L18` (5-step flow + multi-view). When real UI screenshots are unavailable, insert pure-`$token` abstract UI wireframes (`sb.add_wireframe("saas-window" | "mobile-frame")`) instead of empty boxes.
  - **Page Chrome Matrix**: follow the tabular Page Chrome rules in `reference/design-principles.md` (Cover / TOC / Divider / Focal / Presentation Content / Executive Content / Closing) so headers, badges, rules, takeaway bars, and footers stay consistent across the entire deck.
- **Programmatic Layout Builder (`openppt.layout`) for dense slides**: for multi-element slides (e.g., 4-col portfolio cards, 5-layer architectures with right governance pillar, 5-step flows, 1-big-2-small collages, stacked roadmaps), prefer `DeckBuilder` / `SlideBuilder` in `openppt.layout` (`add_chrome`, `add_icon`, `add_chart`, `add_table`, `add_wireframe`, `add_portfolio_4col`, `add_list_plus_collage`, `add_showcase_1plus4`, `add_flow_5step`, `add_layered_arch`, `add_kpi_band`, `add_stacked_roadmap`, `add_takeaway_bar`) plus pure-`$token` SVG textures (`grid-subtle`, `corner-glow`, `editorial-frame`) rather than hand-typing 80+ raw coordinates. **Never** overwrite a `.page` file that the user already edited in OpenPPT Studio.

### Step 4: Validate & visual QA
```bash
openppt validate /abs/path/my-deck --design
```
For new decks and full redesigns, select one ordinary slide where layout affects understanding. Follow the trial and review steps in `reference/visual-composition.md`. Compare two layouts with the same copy, images and type sizes. Record which helps the audience complete the task and why, then check an independent ordinary slide. Keep trials separate from the delivery pages. For local edits, review the affected page and its neighbors.

Fix all `error` issues and review `LowTextContrast`, `LowWhitespace`, and `EdgeJitter` warnings. For photo overlays, inspect the actual crop and the brightest areas under the text. Move the text or add a local editable gradient if needed, then review the render.
When LibreOffice (`soffice`) is available, render slide thumbnails for visual inspection:
```bash
openppt images /abs/path/my-deck --output /abs/path/my-deck/.qa-images --force
```

### Step 5: Export PPTX & offer pure-local Studio preview
```bash
openppt export /abs/path/my-deck --output /abs/path/my-deck/deck.pptx --transition fade --force
```
(`--transition morph` enables PowerPoint smooth Morph `<p159:morph/>` with `<p:fade/>` fallback.)

Deliver clickable absolute links to the project folder and `.pptx`, and mention the zero-Node interactive editor:
```bash
openppt serve --dir /abs/path/my-deck --open
```

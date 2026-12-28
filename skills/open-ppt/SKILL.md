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
- Supporting references as needed: `reference/aesthetic-systems.md`, `reference/section-blueprints.md`, `reference/design-principles.md`, `reference/color-system.md`, `reference/visual-assets-and-templates.md`, `reference/slides_categories.md`.

### Step 2: Plan & scaffold from a verified template
1. Pick **1 Aesthetic System** (`A1–A6`) and assign distinct layout IDs (`L1–L14`) per slide before writing `.page` files.
2. Scaffold from the closest of the 8 MIT starter templates:
   ```bash
   openppt init --template consulting-clean --output /abs/path/my-deck --title "Deck Title"
   ```
3. If editing an existing `.pptx`, reverse-import it first:
   ```bash
   openppt import-pptx /abs/path/source.pptx --output /abs/path/my-deck
   ```
4. **Human-in-the-loop rule**: if the user already edited the deck in OpenPPT Studio, always re-read the latest `.pptd`, `pages/*.page`, and `.pptd-studio/ai-requests.json` from disk before making follow-up AI revisions.

### Step 3: Author high-craft slides (Anti-Slop Redlines)
- **5-Layer Decomposition ("守 1 · 求 2 · 目标 3")**: structure content into `role: title | viewpoint | label | body | note`.
- **No card walls or AI-slop stripes**: boxed-card slides `≤ 25%` of deck; zero card top (3–6px) or left vertical (4–6px) accent stripes; never use rows of boxed cards for product panoramas or system architectures (use 2.5D Isometric Stack / Hub-and-Spoke Bezier Flow / Open Typographic Blueprint).
- **Theme tokens everywhere**: define semantic `theme.colors` (`bg`, `surface`, `border`, `text`, `muted`, `primary`, `accent`) and reference them as `$token` so all 23 Studio palettes recolor cleanly.

### Step 4: Validate & visual QA
```bash
openppt validate /abs/path/my-deck --design
```
Fix all `error` issues and review `LowTextContrast`, `LowWhitespace`, and `EdgeJitter` warnings.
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

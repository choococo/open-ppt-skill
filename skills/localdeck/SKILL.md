---
name: localdeck
description: Create, edit, replicate, preview, validate, and export presentations 100% locally with zero Node.js or external API dependencies. Default deliverables are BOTH (1) a self-contained PPTD v2 project folder (.pptd + pages/ + media/) and (2) a locally exported native editable .pptx (fade or morph transitions). Use for any presentation, PowerPoint, PPT/PPTX, slide deck, PPTD, infographic, or poster task.
---

# LocalDeck — Pure-Python Local Presentation Skill

`localdeck` is a **100% local, zero-Node.js, zero-Kimi** AI presentation workflow powered by the PPTD v2 YAML intermediate DSL, an embedded pure-Python visual Studio (`localdeck serve`), a deterministic Lv.1 Design Linter (`localdeck validate --design`), and a native OOXML PPTX engine (`localdeck export`).

**Default deliverables (unless the user explicitly asks for PPTD-only):**
1. A self-contained PPTD v2 project directory (`<deck>.pptd` + `pages/*.page` + `media/*`);
2. The matching native editable `.pptx` exported locally via `localdeck export`.

## Invocation Helper
Use `localdeck ...` if installed in `PATH`, or invoke the bundled zero-install runner directly:
```bash
python3 <skill_dir>/scripts/run_localdeck.py <command> [args...]
```

## Workflow

### Step 0: Check local prerequisites
Only **Python 3.9+** (`python-pptx`, `PyYAML`, `Pillow`, `matplotlib`) is required — no Node.js, no browser binary, and no cloud API keys. LibreOffice (`soffice`) is optional for `localdeck images` visual QA.

### Step 1: Read the design router & quick reference
Read all user-supplied files plus:
- `reference/slide-design-router.md` (**master decision table**: content-to-slide routing, native-vector-first & `≥11.5pt` readability floor, product/functional/system architecture distinction, hybrid "Textless 3D `$token` SVG Backdrop + Native Editable Text" pattern, table/chart selection, media sourcing, and copy contract);
- `reference/pptd-quickref.md` (fast ≤150-line syntax cheatsheet; read full `reference/pptd.md` only when needed);
- Supporting references as needed: `reference/aesthetic-systems.md`, `reference/section-blueprints.md`, `reference/design-principles.md`, `reference/color-system.md`, `reference/visual-assets-and-templates.md`, `reference/slides_categories.md`.

### Step 2: Plan & scaffold from a verified template
1. Pick **1 Aesthetic System** (`A1–A6`) and assign distinct layout IDs (`L1–L14`) per slide before writing `.page` files.
2. Scaffold from the closest of the 8 MIT starter templates:
   ```bash
   localdeck init --template consulting-clean --output /abs/path/my-deck --title "Deck Title"
   ```
3. If editing an existing `.pptx`, reverse-import it first:
   ```bash
   localdeck import-pptx /abs/path/source.pptx --output /abs/path/my-deck
   ```
4. **Human-in-the-loop rule**: if the user already edited the deck in LocalDeck Studio, always re-read the latest `.pptd`, `pages/*.page`, and `.pptd-studio/ai-requests.json` from disk before making follow-up AI revisions.

### Step 3: Author high-craft slides (Anti-Slop Redlines)
- **5-Layer Decomposition ("守 1 · 求 2 · 目标 3")**: structure content into `role: title | viewpoint | label | body | note`.
- **No card walls or AI-slop stripes**: boxed-card slides `≤ 25%` of deck; zero card top (3–6px) or left vertical (4–6px) accent stripes; never use rows of boxed cards for product panoramas or system architectures (use 2.5D Isometric Stack / Hub-and-Spoke Bezier Flow / Open Typographic Blueprint).
- **Theme tokens everywhere**: define semantic `theme.colors` (`bg`, `surface`, `border`, `text`, `muted`, `primary`, `accent`) and reference them as `$token` so all 20 Studio palettes recolor cleanly.

### Step 4: Validate & visual QA
```bash
localdeck validate /abs/path/my-deck --design
```
Fix all `error` issues and review `LowTextContrast`, `LowWhitespace`, and `EdgeJitter` warnings.
When LibreOffice (`soffice`) is available, render slide thumbnails for visual inspection:
```bash
localdeck images /abs/path/my-deck --output /abs/path/my-deck/.qa-images --force
```

### Step 5: Export PPTX & offer pure-local Studio preview
```bash
localdeck export /abs/path/my-deck --output /abs/path/my-deck/deck.pptx --transition fade --force
```
(`--transition morph` enables PowerPoint smooth Morph `<p159:morph/>` with `<p:fade/>` fallback.)

Deliver clickable absolute links to the project folder and `.pptx`, and mention the zero-Node interactive editor:
```bash
localdeck serve --dir /abs/path/my-deck --open
```

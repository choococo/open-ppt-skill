# LocalDeck

**100% pure-local, zero-Node.js AI presentation engine** — combining a declarative PPTD v2 YAML DSL, an interactive browser Studio (`localdeck serve`), a deterministic Lv.1 Design Linter, 20 WCAG AA palettes, 2,163 offline Font Awesome 7 vector icons, 13 native OOXML charts, and a unified Agent Skill (`skills/localdeck/`).

## Highlights

- **Pure Python 3.9+, Zero Node.js**: Install once with `pip install -e .` (or `pip install -r requirements.txt`) and run `localdeck serve`, `validate`, `export`, `import-pptx`, and `images` completely offline.
- **Interactive LocalDeck Studio**: Visual drag/resize canvas, 20 one-click WCAG AA themes, live `$token`-recolored SVG diagrams, revision snapshots & rollback, AI annotation queue (`.pptd-studio/ai-requests.json`), and SSE hot-reload.
- **Web Platform Embed Ready (`?embed=1`)**: Ships with `studio/adapter.js` (`LocalHttpAdapter` + `PostMessageAdapter` with strict `allowedOrigin` enforcement) so multi-tenant Web AI platforms can embed the canvas securely in a sandboxed iframe.
- **Deterministic Native PPTX Export**: Supports `fade` and PowerPoint `morph` transitions, 5-layer typography roles, hybrid textless 3D SVG backdrops + native editable text, and `--offline` SSRF-safe export mode.

## Quick Start

```bash
pip install -r requirements.txt
pip install -e .

# 1. Initialize from one of the 8 MIT starter templates
localdeck init --list-templates
localdeck init -t consulting-clean -o ./my-deck --title "Q4 Product Strategy"

# 2. Validate syntax, WCAG contrast, and Lv.1 design score
localdeck validate ./my-deck --design

# 3. Preview & visually edit in the pure-Python Studio
localdeck serve --dir ./my-deck --open

# 4. Export native editable PPTX
localdeck export ./my-deck -o ./my-deck/strategy.pptx --transition morph --force
```

## Agent Skill Installation

Symlink `skills/localdeck` into your coding agent's skills directory (Antigravity, ZCode, Claude Code, Codex):

```bash
ln -s "$(pwd)/skills/localdeck" ~/.agents/skills/localdeck
```

## License & Attributions

Released under the [MIT License](LICENSE). See [NOTICE](NOTICE) for upstream open-source attributions (`Binaryify/open-kimi-ppt-skill`, `yanyintingyou/pptd-to-pptx`, Font Awesome 7 Free Icons CC BY 4.0).

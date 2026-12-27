# open-ppt-skill (`openppt`)

**100% pure-local, zero-Node.js AI presentation engine & Agent Skill** — combining a declarative PPTD v2 YAML/JSON DSL, an interactive browser Studio (`openppt serve`), a deterministic Lv.1 Design Linter, 20 WCAG AA palettes, 2,163 offline Font Awesome 7 vector icons, 13 native OOXML charts, and a standard Agent Skill (`skills/open-ppt/`).

## Highlights

- **Pure Python 3.9+, Zero Node.js**: Install once with `pip install -e .` (or `pip install -r requirements.txt`) and run `openppt serve`, `validate`, `export`, `import-pptx`, and `images` completely offline.
- **One Repo = Agent Skill + Python CLI + Visual Studio**: Works directly as a standard Agent Skill for Antigravity, Claude Code, ZCode, Codex, and Cursor (`skills/open-ppt/SKILL.md`).
- **Interactive OpenPPT Studio**: Drag/resize canvas, Shift multi-select alignment, inline table cell editing, arrow-key slide navigation, 20 one-click WCAG AA themes, live `$token`-recolored SVG diagrams, revision snapshots & rollback, AI annotation queue (`.pptd-studio/ai-requests.json`), and SSE hot-reload.
- **Web Platform Embed Ready (`?embed=1`)**: Ships with `studio/adapter.js` (`LocalHttpAdapter` + `PostMessageAdapter` with strict `allowedOrigin` enforcement) so multi-tenant Web AI platforms can embed the canvas securely in a sandboxed iframe.
- **Deterministic Native PPTX Export**: Supports `fade` and PowerPoint `morph` transitions, 5-layer typography roles, hybrid textless 3D SVG backdrops + native editable text, and `--offline` SSRF-safe export mode.

## Use as an Agent Skill

```bash
# Option 1: Install directly via skills CLI (after publishing to GitHub)
npx skills add <your-github-user>/open-ppt-skill

# Option 2: Clone locally and symlink into your agent's skills directory
git clone https://github.com/<your-github-user>/open-ppt-skill.git
pip install -r open-ppt-skill/requirements.txt
ln -s "$(pwd)/open-ppt-skill/skills/open-ppt" ~/.agents/skills/open-ppt
```

## Use as a Standalone CLI & Studio

```bash
pip install -r requirements.txt
pip install -e .

# 1. Initialize from one of the 8 MIT starter templates
openppt init --list-templates
openppt init -t consulting-clean -o ./my-deck --title "Q4 Product Strategy"

# 2. Validate syntax, WCAG contrast, and Lv.1 design score
openppt validate ./my-deck --design

# 3. Preview & visually edit in the pure-Python OpenPPT Studio
openppt serve --dir ./my-deck --open

# 4. Export native editable PPTX
openppt export ./my-deck -o ./my-deck/strategy.pptx --transition morph --force
```

## License & Attributions

Released under the [MIT License](LICENSE). See [NOTICE](NOTICE) for upstream open-source attributions (`Binaryify/open-kimi-ppt-skill`, `yanyintingyou/pptd-to-pptx`, Font Awesome 7 Free Icons CC BY 4.0).

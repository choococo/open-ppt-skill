#!/usr/bin/env python3
"""Build static GitHub Pages bundle for OpenPPT Studio (pure stdlib, zero external deps)."""

from __future__ import annotations

import argparse
import ast
import gzip
import hashlib
import json
import re
import shutil
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent
STUDIO_DIR = REPO_ROOT / "src" / "openppt" / "studio"
ASSETS_DIR = REPO_ROOT / "src" / "openppt" / "engine" / "assets"
TEMPLATES_DIR = REPO_ROOT / "templates"
DOCS_IMAGES_DIR = REPO_ROOT / "docs" / "images"

_ICON_NAME_RE = re.compile(r"^\s*(?:iconName|icon):\s*[\"']?([a-zA-Z0-9_:-]+)[\"']?\s*$", re.MULTILINE)
_PAGE_LINE_RE = re.compile(r"^\s*-\s+([^\s#]+)\s*$", re.MULTILINE)
_TITLE_RE = re.compile(r"^\s*title:\s*[\"']?(.+?)[\"']?\s*$", re.MULTILINE)


def _load_palettes() -> list[dict[str, Any]]:
    palettes_path = ASSETS_DIR / "palettes.json"
    if not palettes_path.is_file():
        return []
    parsed = json.loads(palettes_path.read_text(encoding="utf-8"))
    themes = parsed.get("themes") or {}
    return [
        {
            "id": tid,
            "cat": item.get("category") or ("dark" if item.get("mode") == "dark" else "editorial"),
            "name": item.get("name") or tid,
            "desc": item.get("scenario") or "",
            "mode": item.get("mode") or "light",
            "colors": item.get("colors") or {},
        }
        for tid, item in themes.items()
    ]


def _extract_title(manifest_text: str, fallback: str) -> str:
    m = _TITLE_RE.search(manifest_text)
    if not m:
        return fallback
    return m.group(1).strip().strip('"').strip("'") or fallback


def _extract_pages(manifest_text: str) -> list[str]:
    in_pages = False
    pages: list[str] = []
    for line in manifest_text.splitlines():
        stripped = line.strip()
        if not stripped or stripped.startswith("#"):
            continue
        if stripped.startswith("pages:"):
            in_pages = True
            continue
        if in_pages:
            if not line.startswith((" ", "\t", "-")):
                break
            m = _PAGE_LINE_RE.match(line)
            if m:
                pages.append(m.group(1).strip().strip('"').strip("'"))
    return pages


def _load_templates() -> list[dict[str, Any]]:
    if not TEMPLATES_DIR.is_dir():
        return []
    out: list[dict[str, Any]] = []
    for entry in sorted(TEMPLATES_DIR.iterdir(), key=lambda p: p.name):
        if not entry.is_dir():
            continue
        manifests = sorted(entry.glob("*.pptd"))
        if not manifests:
            continue
        manifest_file = manifests[0]
        manifest_text = manifest_file.read_text(encoding="utf-8")
        title = _extract_title(manifest_text, entry.name)
        pages = []
        for rel in _extract_pages(manifest_text):
            page_path = entry / rel
            if page_path.is_file():
                pages.append({"path": rel, "content": page_path.read_text(encoding="utf-8")})
        out.append(
            {
                "id": entry.name,
                "title": title,
                "deck": {
                    "name": entry.name,
                    "title": title,
                    "subtitle": f"templates/{entry.name} · 官方 MIT 模板（在线预览）",
                    "manifestPath": manifest_file.name,
                    "manifestContent": manifest_text,
                    "pages": pages,
                    "revision": 1,
                },
            }
        )
    return out


def _build_showcase_deck() -> dict[str, Any]:
    manifest = """version: v2
title: "OpenPPT Studio — 在线交互体验"
size: [960, 540]
theme:
  colors:
    bg: "#FFFFFF"
    card: "#F8FAFC"
    surface: "#F8FAFC"
    border: "#E2E8F0"
    text: "#0F172A"
    muted: "#64748B"
    primary: "#1D4ED8"
    accent: "#0EA5E9"
    accentOn: "#FFFFFF"
pages:
  - pages/01_cover.page
  - pages/02_metrics.page
  - pages/03_workflow.page
  - pages/04_studio_preview.page
  - pages/05_quickstart.page
"""
    p1 = """pageType: cover
background:
  type: solid
  color: $bg
notes: "欢迎体验 OpenPPT Studio 在线版！支持实时切换 31 套主题、双击编辑文本、全屏放映及直接打开本地 PPTD 文件夹。"
elements:
  - elementId: bar-top
    elementType: shape
    shapeName: rect
    bounds: [0, 0, 960, 8]
    fill: {type: solid, color: "$primary"}
  - elementId: eyebrow
    elementType: text
    bounds: [64, 84, 520, 26]
    content:
      text: "OPENPPT STUDIO  ·  LIVE INTERACTIVE PREVIEW"
      fontSize: 11
      bold: true
      color: $primary
  - elementId: title
    elementType: text
    bounds: [64, 124, 780, 120]
    content:
      text: "100% 本地化的原生可编辑 PPTX 引擎"
      fontSize: 40
      bold: true
      color: $text
      lineHeight: 1.2
  - elementId: subtitle
    elementType: text
    bounds: [64, 252, 720, 64]
    content:
      text: "纯 Python 单仓 · 零 Node.js 运行时 · 零外部云 API 依赖。现在即可点击下方「换肤」切换 31 套主题，或双击画布文字直接体验编辑。"
      fontSize: 15
      color: $muted
      lineHeight: 1.55
  - elementId: rule
    elementType: shape
    shapeName: rect
    bounds: [64, 348, 832, 1.5]
    fill: {type: solid, color: "$border"}
  - elementId: badge1-bg
    elementType: shape
    shapeName: roundRect
    adjustments: [18000]
    bounds: [64, 376, 194, 40]
    fill: {type: solid, color: "$surface"}
    border: {style: solid, width: 1, color: "$border"}
  - elementId: badge1-ic
    elementType: icon
    iconName: "fas:palette"
    bounds: [78, 388, 16, 16]
    fill: {type: solid, color: "$primary"}
  - elementId: badge1-tx
    elementType: text
    bounds: [102, 386, 146, 22]
    content:
      text: "31 套 $token 主题"
      fontSize: 12
      bold: true
      color: $text
  - elementId: badge2-bg
    elementType: shape
    shapeName: roundRect
    adjustments: [18000]
    bounds: [274, 376, 210, 40]
    fill: {type: solid, color: "$surface"}
    border: {style: solid, width: 1, color: "$border"}
  - elementId: badge2-ic
    elementType: icon
    iconName: "fas:icons"
    bounds: [288, 388, 16, 16]
    fill: {type: solid, color: "$primary"}
  - elementId: badge2-tx
    elementType: text
    bounds: [312, 386, 162, 22]
    content:
      text: "2,163 离线矢量图标"
      fontSize: 12
      bold: true
      color: $text
  - elementId: badge3-bg
    elementType: shape
    shapeName: roundRect
    adjustments: [18000]
    bounds: [500, 376, 220, 40]
    fill: {type: solid, color: "$surface"}
    border: {style: solid, width: 1, color: "$border"}
  - elementId: badge3-ic
    elementType: icon
    iconName: "fas:file-powerpoint"
    bounds: [514, 388, 16, 16]
    fill: {type: solid, color: "$primary"}
  - elementId: badge3-tx
    elementType: text
    bounds: [538, 386, 174, 22]
    content:
      text: "100% 原生 OOXML 导出"
      fontSize: 12
      bold: true
      color: $text
  - elementId: hint
    elementType: text
    bounds: [64, 462, 832, 24]
    content:
      text: "提示：点击左上角「打开 PPTD 文件夹」可试玩 8 套官方 MIT 模板，或用浏览器直接打开你本地的 .pptd 项目目录"
      fontSize: 11.5
      color: $muted
"""
    p2 = """pageType: content
background:
  type: solid
  color: $bg
notes: "OpenPPT 的核心工程指标：极简依赖、完整主题与图标资产、以及严格的质量门控。"
elements:
  - elementId: tag
    elementType: text
    bounds: [56, 36, 320, 20]
    content:
      text: "01 · CORE CAPABILITIES"
      fontSize: 10
      bold: true
      color: $primary
  - elementId: h1
    elementType: text
    bounds: [56, 62, 848, 42]
    content:
      text: "极简纯 Python 内核，开箱即用的设计资产与质检门控"
      fontSize: 24
      bold: true
      color: $text
  - elementId: divider
    elementType: shape
    shapeName: rect
    bounds: [56, 114, 848, 1]
    fill: {type: solid, color: "$border"}
  - elementId: m1-line
    elementType: shape
    shapeName: rect
    bounds: [56, 148, 192, 3]
    fill: {type: solid, color: "$primary"}
  - elementId: m1-num
    elementType: text
    bounds: [56, 166, 192, 56]
    content:
      text: "4"
      fontSize: 44
      bold: true
      color: $primary
  - elementId: m1-label
    elementType: text
    bounds: [56, 228, 192, 24]
    content:
      text: "仅 4 个核心 Python 包"
      fontSize: 13
      bold: true
      color: $text
  - elementId: m1-desc
    elementType: text
    bounds: [56, 256, 192, 84]
    content:
      text: "python-pptx / PyYAML / Pillow / matplotlib，零 Node.js 与无头浏览器。"
      fontSize: 11.5
      color: $muted
      lineHeight: 1.5
  - elementId: m2-line
    elementType: shape
    shapeName: rect
    bounds: [274, 148, 192, 3]
    fill: {type: solid, color: "$accent"}
  - elementId: m2-num
    elementType: text
    bounds: [274, 166, 192, 56]
    content:
      text: "31"
      fontSize: 44
      bold: true
      color: $text
  - elementId: m2-label
    elementType: text
    bounds: [274, 228, 192, 24]
    content:
      text: "套 $token 语义主题"
      fontSize: 13
      bold: true
      color: $text
  - elementId: m2-desc
    elementType: text
    bounds: [274, 256, 192, 84]
    content:
      text: "覆盖瑞士国际主义、编辑杂志风、咨询浅色、科技暗黑与柔和莫兰迪。"
      fontSize: 11.5
      color: $muted
      lineHeight: 1.5
  - elementId: m3-line
    elementType: shape
    shapeName: rect
    bounds: [492, 148, 192, 3]
    fill: {type: solid, color: "$text"}
  - elementId: m3-num
    elementType: text
    bounds: [492, 166, 192, 56]
    content:
      text: "2,163"
      fontSize: 44
      bold: true
      color: $text
  - elementId: m3-label
    elementType: text
    bounds: [492, 228, 192, 24]
    content:
      text: "枚离线 Font Awesome 7"
      fontSize: 13
      bold: true
      color: $text
  - elementId: m3-desc
    elementType: text
    bounds: [492, 256, 192, 84]
    content:
      text: "支持中英双语检索与自动着色，离线断网环境依然清晰锐利。"
      fontSize: 11.5
      color: $muted
      lineHeight: 1.5
  - elementId: m4-line
    elementType: shape
    shapeName: rect
    bounds: [710, 148, 194, 3]
    fill: {type: solid, color: "$primary"}
  - elementId: m4-num
    elementType: text
    bounds: [710, 166, 194, 56]
    content:
      text: "100%"
      fontSize: 44
      bold: true
      color: $primary
  - elementId: m4-label
    elementType: text
    bounds: [710, 228, 194, 24]
    content:
      text: "原生可编辑 OOXML"
      fontSize: 13
      bold: true
      color: $text
  - elementId: m4-desc
    elementType: text
    bounds: [710, 256, 194, 84]
    content:
      text: "文字、原生表格、原生图表与形状全可二次编辑，拒绝整页贴图。"
      fontSize: 11.5
      color: $muted
      lineHeight: 1.5
  - elementId: footer-box
    elementType: shape
    shapeName: roundRect
    adjustments: [10000]
    bounds: [56, 384, 848, 86]
    fill: {type: solid, color: "$surface"}
    border: {style: solid, width: 1, color: "$border"}
  - elementId: footer-title
    elementType: text
    bounds: [78, 400, 800, 22]
    content:
      text: "实时体验一键换肤：点击底部悬浮栏的「换肤」图标，观察本页 31 套配色即时响应"
      fontSize: 13
      bold: true
      color: $text
  - elementId: footer-sub
    elementType: text
    bounds: [78, 428, 800, 24]
    content:
      text: "所有页面元素绑定 $bg / $surface / $primary / $accent / $text 语义变量，无需手动逐个改色。"
      fontSize: 11.5
      color: $muted
"""
    p3 = """pageType: content
background:
  type: solid
  color: $bg
notes: "OpenPPT 完整闭环：结构化工程 -> 确定性校验与评分 -> Studio 实时预览 -> 原生 PPTX 导出。"
elements:
  - elementId: tag
    elementType: text
    bounds: [56, 36, 320, 20]
    content:
      text: "02 · END-TO-END WORKFLOW"
      fontSize: 10
      bold: true
      color: $primary
  - elementId: h1
    elementType: text
    bounds: [56, 62, 848, 42]
    content:
      text: "从 AI 生成到客户交付：三步确定性工程闭环"
      fontSize: 24
      bold: true
      color: $text
  - elementId: s1-box
    elementType: shape
    shapeName: roundRect
    adjustments: [10000]
    bounds: [56, 136, 256, 316]
    fill: {type: solid, color: "$surface"}
    border: {style: solid, width: 1, color: "$border"}
  - elementId: s1-icon
    elementType: icon
    iconName: "fas:layer-group"
    bounds: [80, 162, 28, 28]
    fill: {type: solid, color: "$primary"}
  - elementId: s1-title
    elementType: text
    bounds: [80, 204, 208, 28]
    content:
      text: "01 · 结构化生成"
      fontSize: 16
      bold: true
      color: $text
  - elementId: s1-body
    elementType: text
    bounds: [80, 242, 208, 180]
    content:
      text: "通过 DeckBuilder Python API 或 YAML 生成自包含 PPTD v2 工程。支持 SOL-01~06 客户方案版式、瑞士网格与 5 套纯 $token 线框图。"
      fontSize: 12.5
      color: $muted
      lineHeight: 1.6
  - elementId: arr1
    elementType: icon
    iconName: "fas:arrow-right"
    bounds: [326, 280, 24, 24]
    fill: {type: solid, color: "$primary"}
  - elementId: s2-box
    elementType: shape
    shapeName: roundRect
    adjustments: [10000]
    bounds: [364, 136, 256, 316]
    fill: {type: solid, color: "$surface"}
    border: {style: solid, width: 1, color: "$border"}
  - elementId: s2-icon
    elementType: icon
    iconName: "fas:shield-halved"
    bounds: [388, 162, 28, 28]
    fill: {type: solid, color: "$primary"}
  - elementId: s2-title
    elementType: text
    bounds: [388, 204, 208, 28]
    content:
      text: "02 · 质量与节奏门控"
      fontSize: 16
      bold: true
      color: $text
  - elementId: s2-body
    elementType: text
    bounds: [388, 242, 208, 180]
    content:
      text: "openppt score v3 双轨评分：像素级对比度体检、重叠/越界检测、S0~S10 方案深度与全稿阅读节奏检查，未达标自动阻断交付。"
      fontSize: 12.5
      color: $muted
      lineHeight: 1.6
  - elementId: arr2
    elementType: icon
    iconName: "fas:arrow-right"
    bounds: [634, 280, 24, 24]
    fill: {type: solid, color: "$primary"}
  - elementId: s3-box
    elementType: shape
    shapeName: roundRect
    adjustments: [10000]
    bounds: [672, 136, 232, 316]
    fill: {type: solid, color: "$surface"}
    border: {style: solid, width: 1, color: "$border"}
  - elementId: s3-icon
    elementType: icon
    iconName: "fas:file-powerpoint"
    bounds: [696, 162, 28, 28]
    fill: {type: solid, color: "$primary"}
  - elementId: s3-title
    elementType: text
    bounds: [696, 204, 184, 28]
    content:
      text: "03 · Studio 与导出"
      fontSize: 16
      bold: true
      color: $text
  - elementId: s3-body
    elementType: text
    bounds: [696, 242, 184, 180]
    content:
      text: "在本地 Studio 中所见即所得微调文字、对齐与主题，一键导出原生可编辑 .pptx，兼容 PowerPoint / WPS / Keynote。"
      fontSize: 12.5
      color: $muted
      lineHeight: 1.6
"""
    p4 = """pageType: content
background:
  type: solid
  color: $bg
notes: "展示 OpenPPT Studio 真实桌面工作台界面。"
elements:
  - elementId: tag
    elementType: text
    bounds: [56, 36, 320, 20]
    content:
      text: "03 · VISUAL WORKBENCH"
      fontSize: 10
      bold: true
      color: $primary
  - elementId: h1
    elementType: text
    bounds: [56, 62, 848, 42]
    content:
      text: "OpenPPT Studio：所见即所得的本地演示文稿工作台"
      fontSize: 24
      bold: true
      color: $text
  - elementId: left-t1
    elementType: text
    bounds: [56, 132, 290, 26]
    content:
      text: "实时 SSE 热刷新"
      fontSize: 15
      bold: true
      color: $text
  - elementId: left-d1
    elementType: text
    bounds: [56, 162, 290, 62]
    content:
      text: "AI Agent 修改 .page 文件后，浏览器画布毫秒级同步，并自动切换至最新项目目录。"
      fontSize: 12
      color: $muted
      lineHeight: 1.55
  - elementId: left-t2
    elementType: text
    bounds: [56, 246, 290, 26]
    content:
      text: "版本快照与 AI 批注"
      fontSize: 15
      bold: true
      color: $text
  - elementId: left-d2
    elementType: text
    bounds: [56, 276, 290, 62]
    content:
      text: "在画布上给指定页留批注、回滚任意历史快照，让人机协同改稿过程完全可追踪。"
      fontSize: 12
      color: $muted
      lineHeight: 1.55
  - elementId: left-t3
    elementType: text
    bounds: [56, 360, 290, 26]
    content:
      text: "零构建单页静态应用"
      fontSize: 15
      bold: true
      color: $text
  - elementId: left-d3
    elementType: text
    bounds: [56, 390, 290, 62]
    content:
      text: "既可随 openppt serve 本地运行，也可直接部署到 GitHub Pages 在线体验。"
      fontSize: 12
      color: $muted
      lineHeight: 1.55
  - elementId: preview-frame
    elementType: shape
    shapeName: roundRect
    adjustments: [8000]
    bounds: [372, 126, 532, 344]
    fill: {type: solid, color: "$surface"}
    border: {style: solid, width: 1.5, color: "$border"}
  - elementId: preview-img
    elementType: image
    bounds: [382, 136, 512, 324]
    src: "studio-light.png"
    fit: {mode: contain}
"""
    p5 = """pageType: closing
background:
  type: solid
  color: $primary
notes: "一行命令安装并启动本地完整版 OpenPPT Studio，解锁原生 PPTX 导出与质检。"
elements:
  - elementId: eyebrow
    elementType: text
    bounds: [64, 92, 460, 24]
    content:
      text: "GET STARTED LOCALLY"
      fontSize: 11
      bold: true
      color: $accentOn
  - elementId: title
    elementType: text
    bounds: [64, 132, 820, 96]
    content:
      text: "一行命令启动本地完整工作台"
      fontSize: 38
      bold: true
      color: $accentOn
  - elementId: cmd-box
    elementType: shape
    shapeName: roundRect
    adjustments: [10000]
    bounds: [64, 246, 832, 118]
    fill: {type: solid, color: "#0F172A"}
    border: {style: solid, width: 1, color: "#334155"}
  - elementId: cmd-text
    elementType: text
    bounds: [88, 266, 784, 80]
    content:
      text: |
        <p>$ npx github:choococo/open-ppt-skill setup</p>
        <p>$ npx github:choococo/open-ppt-skill serve --daemon</p>
      fontSize: 15
      bold: true
      color: "#F8FAFC"
      lineHeight: 1.7
  - elementId: repo
    elementType: text
    bounds: [64, 412, 832, 28]
    content:
      text: "GitHub: https://github.com/choococo/open-ppt-skill  ·  MIT License"
      fontSize: 13
      color: $accentOn
"""
    return {
        "name": "openppt-live-demo",
        "title": "OpenPPT Studio — 在线交互体验",
        "subtitle": "GitHub Pages 在线预览 · 本地运行 openppt serve 解锁原生 PPTX 导出",
        "manifestPath": "demo.pptd",
        "manifestContent": manifest,
        "staticMediaBase": "./static-data/media/",
        "pages": [
            {"path": "pages/01_cover.page", "content": p1},
            {"path": "pages/02_metrics.page", "content": p2},
            {"path": "pages/03_workflow.page", "content": p3},
            {"path": "pages/04_studio_preview.page", "content": p4},
            {"path": "pages/05_quickstart.page", "content": p5},
        ],
        "revision": 1,
    }


def _collect_referenced_icons(decks: list[dict[str, Any]]) -> set[str]:
    names: set[str] = set()
    for deck in decks:
        for page in deck.get("pages") or []:
            for match in _ICON_NAME_RE.finditer(page.get("content") or ""):
                names.add(match.group(1).strip())
    return names


def _resolve_icons(names: set[str]) -> dict[str, dict[str, Any]]:
    if not names:
        return {}
    glyphs_path = ASSETS_DIR / "fa_icons.json.gz"
    if not glyphs_path.is_file():
        return {}
    with gzip.open(glyphs_path, "rt", encoding="utf-8") as fh:
        db = json.load(fh)
    icons_map = db.get("icons") if isinstance(db, dict) else None
    aliases = db.get("aliases") if isinstance(db, dict) else {}
    if not isinstance(icons_map, dict):
        return {}

    resolved: dict[str, dict[str, Any]] = {}
    for raw in sorted(names):
        candidates = [raw]
        if ":" not in raw:
            candidates.extend([f"fas:{raw}", f"far:{raw}", f"fab:{raw}"])
        else:
            _, short = raw.split(":", 1)
            candidates.append(short)
        chosen = None
        for cand in candidates:
            target = aliases.get(cand, cand) if isinstance(aliases, dict) else cand
            entry = icons_map.get(target)
            if isinstance(entry, list) and len(entry) >= 3:
                chosen = entry
                break
        if chosen:
            w, h, path_d = chosen[0], chosen[1], chosen[2]
            resolved[raw] = {"name": raw, "viewBox": [int(w), int(h)], "path": str(path_d)}
    return resolved


def _load_workspace_icon_metadata() -> tuple[dict[str, list[str]], list[str]]:
    """Extract ICON_ZH_SYNONYMS and FEATURED_ICONS from workspace.py using stdlib ast."""
    ws_path = REPO_ROOT / "src" / "openppt" / "workspace.py"
    if not ws_path.is_file():
        return {}, []
    tree = ast.parse(ws_path.read_text(encoding="utf-8"))
    zh_synonyms: dict[str, list[str]] = {}
    featured: list[str] = []
    for node in tree.body:
        name = None
        value = None
        if isinstance(node, ast.AnnAssign) and isinstance(node.target, ast.Name):
            name, value = node.target.id, node.value
        elif isinstance(node, ast.Assign) and len(node.targets) == 1 and isinstance(node.targets[0], ast.Name):
            name, value = node.targets[0].id, node.value
        if name == "ICON_ZH_SYNONYMS" and value is not None:
            raw = ast.literal_eval(value)
            zh_synonyms = {str(k): [str(v) for v in vals] for k, vals in raw.items()}
        elif name == "FEATURED_ICONS" and value is not None:
            raw = ast.literal_eval(value)
            featured = [str(v) for v in raw]
    return zh_synonyms, featured


def build_site(out_dir: Path) -> None:
    if out_dir.exists():
        shutil.rmtree(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    # 1. Copy pure-static Studio frontend files (with cache-busting query hashes in index.html)
    for src_file in sorted(STUDIO_DIR.iterdir()):
        if src_file.is_file():
            shutil.copy2(src_file, out_dir / src_file.name)
    index_out = out_dir / "index.html"
    if index_out.is_file():
        app_hash = hashlib.sha256((out_dir / "app.js").read_bytes()).hexdigest()[:8]
        css_hash = hashlib.sha256((out_dir / "styles.css").read_bytes()).hexdigest()[:8]
        html = index_out.read_text(encoding="utf-8")
        html = html.replace('href="./styles.css"', f'href="./styles.css?v={css_hash}"')
        html = html.replace('src="./app.js"', f'src="./app.js?v={app_hash}"')
        index_out.write_text(html, encoding="utf-8")

    # 2. Copy public media used by the live showcase deck
    static_data_dir = out_dir / "static-data"
    media_dir = static_data_dir / "media"
    media_dir.mkdir(parents=True, exist_ok=True)
    studio_img = DOCS_IMAGES_DIR / "studio-light.png"
    if studio_img.is_file():
        shutil.copy2(studio_img, media_dir / "studio-light.png")

    # 3. Build static-data/bundle.json
    themes = _load_palettes()
    templates = _load_templates()
    default_deck = _build_showcase_deck()
    all_decks = [default_deck, *[t["deck"] for t in templates]]
    icons = _resolve_icons(_collect_referenced_icons(all_decks))

    bundle = {
        "themes": themes,
        "icons": icons,
        "defaultDeck": default_deck,
        "templates": templates,
        "examples": [
            {
                "id": "openppt-live-demo",
                "title": "OpenPPT Studio 在线交互体验 (5 页)",
                "deck": default_deck,
            }
        ],
    }
    (static_data_dir / "bundle.json").write_text(
        json.dumps(bundle, ensure_ascii=False, separators=(",", ":")),
        encoding="utf-8",
    )

    # 3b. Export full 2,163-icon catalog as lazy-loaded static JSON (gzipped by GitHub Pages)
    glyphs_path = ASSETS_DIR / "fa_icons.json.gz"
    total_catalog_icons = 0
    if glyphs_path.is_file():
        with gzip.open(glyphs_path, "rt", encoding="utf-8") as fh:
            full_db = json.load(fh)
        zh_synonyms, featured_icons = _load_workspace_icon_metadata()
        full_db["zhSynonyms"] = zh_synonyms
        full_db["featured"] = featured_icons
        total_catalog_icons = len(full_db.get("icons") or {})
        (static_data_dir / "icons.json").write_text(
            json.dumps(full_db, ensure_ascii=False, separators=(",", ":")),
            encoding="utf-8",
        )

    # 4. Disable Jekyll processing on GitHub Pages
    (out_dir / ".nojekyll").write_text("", encoding="utf-8")

    print(
        f"Built OpenPPT Studio static site at {out_dir} "
        f"({len(themes)} themes, {len(templates)} templates, "
        f"{len(icons)} preloaded icons, {total_catalog_icons} catalog icons)"
    )


def main() -> int:
    parser = argparse.ArgumentParser(description="Build OpenPPT Studio static site for GitHub Pages")
    parser.add_argument("--out", default="_site", help="Output directory (default: _site)")
    args = parser.parse_args()
    build_site(Path(args.out).resolve())
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

"""Pure-Python deterministic PPTD v2 & PPTX scoring engine and Markdown reporter.

Design goals:
- Works fairly on BOTH OpenPPT PPTD v2 projects and arbitrary external `.pptx` files
  (auto-importing `.pptx` into a temporary directory under the hood).
- Uses a strict, realistic calibration: passing lint yields ~80-84 (A-), NOT 98/100;
  pure static scoring caps at 89 (A) so S-tier (90+) requires visual Director confirmation.
- Rewards genuine visual craft (image-text integration, layout diversity across slides,
  3-second typographic hierarchy) while penalizing real defects (overlaps, low body contrast,
  card walls, duplicated content screenshots, hollow cards, AI buzzwords).
"""

from __future__ import annotations

import json
import re
import tempfile
from collections import Counter
from pathlib import Path
from typing import Any

import yaml

from openppt.engine import pptx2pptd, validate_pptd

AI_BUZZWORDS = (
    "压舱石",
    "第二曲线",
    "双引擎",
    "生态闭环",
    "全面赋能",
    "深度赋能",
    "核心抓手",
    "全链路赋能",
    "携手共创辉煌",
)

HEX_COLOR_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")
LATIN_START_RE = re.compile(r"^[A-Za-z0-9$]")
CJK_START_RE = re.compile(r"^[\u4e00-\u9fff]")


def _load_structured(path: Path) -> Any:
    text = path.read_text(encoding="utf-8")
    try:
        return json.loads(text)
    except json.JSONDecodeError:
        return yaml.safe_load(text)


def _hex_luma(hex_str: str | None) -> float | None:
    if not hex_str or not HEX_COLOR_RE.match(hex_str.strip()):
        return None
    hx = hex_str.strip().lstrip("#")
    r, g, b = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
    return 0.299 * r + 0.587 * g + 0.114 * b


def _resolve_color(val: str | None, theme_colors: dict[str, Any]) -> str | None:
    if not val or not isinstance(val, str):
        return None
    s = val.strip()
    if s.startswith("$"):
        resolved = theme_colors.get(s[1:])
        return str(resolved) if isinstance(resolved, str) else None
    return s


def _grade(score: float, has_blocker: bool = False) -> tuple[str, str]:
    if has_blocker or score < 60:
        return "D", "阻断返工（存在 P0 红线或严重排版问题）"
    if score >= 90:
        return "S", "发布级（需含视觉总监复核确认）"
    if score >= 80:
        return "A", "商业交付级（达到专业商业汇报标准）"
    if score >= 70:
        return "B", "可用进阶级（结构清晰，局部可继续打磨）"
    return "C", "明显 AI 味（存在模板化/留白失衡/素材复读，不建议直接演示）"


def _estimate_text_height(text: str, width: float, font_size: float, line_height: float) -> float:
    if not text.strip():
        return 0.0
    chars_per_line = max(1.0, width / max(6.0, font_size * 0.92))
    total_lines = 0
    for ln in text.split("\n"):
        total_lines += max(1, int((len(ln) + chars_per_line - 1) // chars_per_line))
    return total_lines * font_size * line_height


def _has_mixed_bullet_risk(text: str) -> bool:
    lines = [ln.strip() for ln in text.split("\n") if ln.strip().startswith("•")]
    if len(lines) < 2:
        return False
    has_cjk = any(CJK_START_RE.match(ln[1:].strip()) for ln in lines)
    has_latin = any(LATIN_START_RE.match(ln[1:].strip()) for ln in lines)
    return has_cjk and has_latin


def _detect_slop_stripe(el: dict[str, Any]) -> bool:
    if el.get("elementType") != "shape":
        return False
    b = el.get("bounds")
    if not isinstance(b, list) or len(b) != 4:
        return False
    x, y, w, h = [float(v) for v in b]
    if x <= 54 and y <= 56 and w <= 5 and h <= 36:
        return False
    if h <= 4 and w <= 80:
        return False
    if 3.0 <= h <= 6.5 and w >= 120.0 and y >= 95.0:
        return True
    if 3.0 <= w <= 6.5 and h >= 80.0 and y >= 95.0:
        return True
    return False


def _collect_hardcoded_colors(obj: Any) -> int:
    count = 0
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k == "color" and isinstance(v, str) and HEX_COLOR_RE.match(v.strip()):
                count += 1
            elif isinstance(v, (dict, list)):
                count += _collect_hardcoded_colors(v)
    elif isinstance(obj, list):
        for item in obj:
            count += _collect_hardcoded_colors(item)
    return count


def _layout_signature(
    *,
    has_image: bool,
    has_chart: bool,
    has_table: bool,
    n_cards: int,
    n_cols: int,
    is_dark: bool,
    ptype: str,
) -> str:
    """Coarse structural fingerprint for measuring cross-slide layout diversity."""
    if ptype in ("cover", "divider", "section", "closing"):
        return f"special:{ptype}"
    media = "img" if has_image else "noimg"
    data = "chart" if has_chart else ("table" if has_table else "text")
    cards = "0c" if n_cards == 0 else ("1-2c" if n_cards <= 2 else ("3-4c" if n_cards <= 4 else "5+c"))
    tone = "dark" if is_dark else "light"
    return f"{media}|{data}|{cards}|col{min(4, n_cols)}|{tone}"


def score_deck(
    src: str | Path,
    *,
    density: str = "executive",
) -> dict[str, Any]:
    """Score a PPTD v2 project OR an external `.pptx` file directly."""
    p = Path(src).expanduser().resolve()
    if p.is_file() and p.suffix.lower() == ".pptx":
        with tempfile.TemporaryDirectory(prefix="openppt_score_") as tmp:
            pptd_dir = Path(tmp) / "imported"
            pptx2pptd.convert_pptx_to_pptd(str(p), str(pptd_dir))
            result = _score_pptd_project(
                pptd_dir,
                density=density,
                is_imported_pptx=True,
                display_title=p.stem,
                display_source=str(p),
            )
            return result
    return _score_pptd_project(p, density=density, is_imported_pptx=False)


def _score_pptd_project(
    src_path: Path,
    *,
    density: str = "executive",
    is_imported_pptx: bool = False,
    display_title: str | None = None,
    display_source: str | None = None,
) -> dict[str, Any]:
    if src_path.is_file() and src_path.suffix.lower() == ".pptd":
        manifest_path = src_path
    elif src_path.is_dir():
        cands = sorted(src_path.glob("*.pptd"))
        if not cands:
            raise FileNotFoundError(f"No .pptd manifest found in {src_path}")
        manifest_path = cands[0]
    else:
        raise FileNotFoundError(f"Invalid PPTD path: {src_path}")

    root = manifest_path.parent
    manifest = _load_structured(manifest_path) or {}
    title = display_title or str(manifest.get("title") or manifest_path.stem)
    size = manifest.get("size") or [960, 540]
    W, H = float(size[0]), float(size[1])
    theme_colors = (manifest.get("theme") or {}).get("colors") or {}
    page_refs = manifest.get("pages") or []

    val_report = validate_pptd.validate(manifest_path)
    issues = val_report.get("issues") or []
    design_audit = val_report.get("designAudit") or {}
    suggestions = design_audit.get("suggestions") or []

    issues_by_page: dict[str, list[dict[str, Any]]] = {}
    for iss in issues:
        loc = str(iss.get("location") or "")
        page_key = loc.split(":")[0] if ":" in loc else loc
        issues_by_page.setdefault(page_key, []).append(iss)

    sugs_by_page: dict[str, list[dict[str, Any]]] = {}
    for sug in suggestions:
        loc = str(sug.get("location") or "")
        sugs_by_page.setdefault(loc, []).append(sug)

    # First pass across all pages
    content_image_usage: Counter[str] = Counter()
    page_infos: list[dict[str, Any]] = []
    dark_pages = 0
    takeaway_pages = 0
    total_hardcoded_colors = 0
    total_slop_stripes = 0
    total_buzzwords = 0
    total_bullet_risks = 0
    total_hollow_cards = 0
    dead_image_pages = 0
    notes_present = 0
    rich_visual_pages = 0
    strong_hierarchy_pages = 0
    layout_sigs: list[str] = []
    severe_contrast_issues = 0

    for idx, ref in enumerate(page_refs, start=1):
        rel = str(ref.get("path") if isinstance(ref, dict) else ref)
        page_path = (root / rel).resolve()
        page_data = _load_structured(page_path) if page_path.is_file() else {}
        if not isinstance(page_data, dict):
            page_data = {}

        ptype = str(page_data.get("pageType") or "content")
        bg = page_data.get("background") or {}
        bg_raw = str(bg.get("color") or "$bg") if isinstance(bg, dict) else "$bg"
        bg_hex = _resolve_color(bg_raw, theme_colors)
        bg_luma = _hex_luma(bg_hex)
        is_dark_page = (bg_raw == "$primary") or (bg_luma is not None and bg_luma < 115.0)
        if is_dark_page:
            dark_pages += 1

        notes_txt = str(page_data.get("notes") or "").strip()
        has_notes = len(notes_txt) >= 8
        if has_notes:
            notes_present += 1

        els = page_data.get("elements") or []
        shapes: list[tuple[str, float, float, float, float, dict[str, Any]]] = []
        texts: list[tuple[str, float, float, float, float, float, float, str, dict[str, Any]]] = []
        images: list[tuple[str, float, float, float, float, str]] = []
        content_images: list[str] = []
        occ_boxes: list[tuple[float, float, float, float]] = []
        distinct_fills: set[str] = set()
        col_x_buckets: set[int] = set()

        has_chart = False
        has_table = False
        has_takeaway = False
        has_focal_signal = is_dark_page
        slop_stripes = 0
        hardcoded_on_page = 0
        buzz_hits: list[str] = []
        bullet_risk = False
        body_fonts: list[float] = []
        max_font = 0.0
        has_title_text = False
        out_of_margin = 0
        n_cards = 0

        for el in els:
            if not isinstance(el, dict):
                continue
            et = el.get("elementType")
            b = el.get("bounds")
            if not isinstance(b, list) or len(b) != 4:
                continue
            x, y, w, h = [float(v) for v in b]
            is_full_bg = w >= W * 0.90 and h >= H * 0.90

            if not is_full_bg and et in ("text", "shape", "image", "table", "chart", "icon"):
                occ_boxes.append((x, y, x + max(0.0, w), y + max(0.0, h)))

            if not is_full_bg and et in ("text", "table", "chart") and y < H - 46:
                if x < 28 or (x + w) > (W - 28):
                    out_of_margin += 1

            if _detect_slop_stripe(el):
                slop_stripes += 1

            if et != "image":
                hardcoded_on_page += _collect_hardcoded_colors(el)

            if et == "table":
                has_table = True
                has_focal_signal = True
            elif et == "chart":
                has_chart = True
                has_focal_signal = True

            if et == "shape":
                fill = el.get("fill") or {}
                fcol = fill.get("color") if isinstance(fill, dict) else None
                if isinstance(fcol, str):
                    distinct_fills.add(fcol)
                if fcol == "$primary" and w >= 80 and h >= 50:
                    has_focal_signal = True
                if y >= H - 96 and h <= 46 and w >= W * 0.80:
                    has_takeaway = True
                if not is_full_bg:
                    shapes.append((str(el.get("elementId") or ""), x, y, w, h, el))
                    if w >= 120 and h >= 80 and y >= 85:
                        n_cards += 1
                        col_x_buckets.add(round(x / 180))

            elif et == "image":
                src_img = str((el.get("content") or {}).get("src") or el.get("src") or "")
                images.append((str(el.get("elementId") or ""), x, y, w, h, src_img))
                # Exclude small header/footer logos & full-slide background textures from duplicate-screenshot audit
                is_logo_or_chrome = (max(w, h) <= 135) or (y + h <= 92) or (y >= H - 62)
                if src_img and not src_img.endswith(".svg") and not is_full_bg and not is_logo_or_chrome:
                    content_image_usage[src_img] += 1
                    content_images.append(src_img)
                    col_x_buckets.add(round(x / 180))
                if is_full_bg or (w >= W * 0.30 and h >= H * 0.25):
                    has_focal_signal = True

            elif et == "text":
                c = el.get("content") or {}
                txt = str(c.get("text") or "")
                fs = float(c.get("fontSize") or 12.0)
                lh = float(c.get("lineHeight") or 1.35)
                role = str(el.get("role") or "")
                max_font = max(max_font, fs)
                if fs >= 26.0:
                    has_focal_signal = True
                if role == "title" or (fs >= 18.0 and y <= 145):
                    if len(txt.strip()) >= 4:
                        has_title_text = True
                # Only count substantive body text in content zone (exclude header kickers, footers, tiny badges)
                in_content_zone = 82.0 <= y <= (H - 54.0)
                if role not in ("note", "label", "title") and in_content_zone and len(txt.strip()) >= 16:
                    body_fonts.append(fs)
                if _has_mixed_bullet_risk(txt):
                    bullet_risk = True
                for bw in AI_BUZZWORDS:
                    if bw in txt:
                        buzz_hits.append(bw)
                est_h = _estimate_text_height(txt, w, fs, lh)
                texts.append((str(el.get("elementId") or ""), x, y, w, h, fs, est_h, txt, el))

        if has_takeaway:
            takeaway_pages += 1

        # Rich visual craft signal: combines images/charts/tables OR multi-step surface elevation (>=3 distinct fills + structured layout)
        has_rich_visual = (
            bool(content_images)
            or has_chart
            or has_table
            or (len(distinct_fills) >= 3 and len(shapes) >= 6)
        )
        if has_rich_visual:
            rich_visual_pages += 1

        # 3-second typographic hierarchy: strong title-to-body ratio (>= 1.65x) + focal signal
        median_body = sorted(body_fonts)[len(body_fonts) // 2] if body_fonts else 12.0
        min_body = min(body_fonts) if body_fonts else 12.0
        has_strong_hierarchy = has_focal_signal and (max_font / max(8.0, median_body) >= 1.65)
        if has_strong_hierarchy:
            strong_hierarchy_pages += 1

        sig = _layout_signature(
            has_image=bool(content_images),
            has_chart=has_chart,
            has_table=has_table,
            n_cards=n_cards,
            n_cols=max(1, len(col_x_buckets)),
            is_dark=is_dark_page,
            ptype=ptype,
        )
        layout_sigs.append(sig)

        is_dead_image = (
            ptype == "content"
            and len(images) >= 1
            and any(w >= W * 0.75 and h >= H * 0.65 and not src_i.endswith(".svg") for _, _, _, w, h, src_i in images)
            and len(texts) <= 3
        )
        if is_dead_image:
            dead_image_pages += 1

        hollow_cards = 0
        for _, sx, sy, sw, sh, _ in shapes:
            if sh < 100 or sw < 120 or sy < 90:
                continue
            inside = sorted(
                [t for t in texts if t[1] >= sx - 2 and t[1] + t[3] <= sx + sw + 2 and t[2] >= sy - 2 and t[2] + t[4] <= sy + sh + 4],
                key=lambda t: t[2],
            )
            if len(inside) < 2:
                continue
            for a, b_ in zip(inside, inside[1:]):
                if b_[2] - (a[2] + a[6]) > 56:
                    hollow_cards += 1
                    break

        # True union whitespace on a 48x27 grid
        gw, gh = 48, 27
        covered = 0
        for gy_i in range(gh):
            cy = (gy_i + 0.5) / gh * H
            for gx_i in range(gw):
                cx = (gx_i + 0.5) / gw * W
                if any(bx0 <= cx <= bx1 and by0 <= cy <= by1 for bx0, by0, bx1, by1 in occ_boxes):
                    covered += 1
        ws_ratio = max(0.0, min(1.0, 1.0 - covered / (gw * gh)))

        # Check severe contrast issues (only substantive content/title text, not tiny dark-mode footnotes)
        p_issues = issues_by_page.get(rel) or []
        p_contrast_severe = 0
        for iss in p_issues:
            if iss.get("code") == "LowTextContrast":
                msg = str(iss.get("message") or "")
                m_ratio = re.search(r"\((\d+\.\d+):1\)", msg)
                ratio_val = float(m_ratio.group(1)) if m_ratio else 3.0
                if ratio_val < 2.8:
                    p_contrast_severe += 1
        severe_contrast_issues += p_contrast_severe

        total_hardcoded_colors += hardcoded_on_page
        total_slop_stripes += slop_stripes
        total_buzzwords += len(buzz_hits)
        total_bullet_risks += int(bullet_risk)
        total_hollow_cards += hollow_cards

        page_infos.append(
            {
                "index": idx,
                "rel": rel,
                "pageType": ptype,
                "whitespace": ws_ratio,
                "isDark": is_dark_page,
                "hasNotes": has_notes,
                "hasTitle": has_title_text,
                "hasFocal": has_focal_signal,
                "hasRichVisual": has_rich_visual,
                "hasStrongHierarchy": has_strong_hierarchy,
                "hasChartOrTable": has_chart or has_table,
                "outOfMargin": out_of_margin,
                "slopStripes": slop_stripes,
                "hardcodedColors": hardcoded_on_page,
                "buzzwords": buzz_hits,
                "bulletRisk": bullet_risk,
                "hollowCards": hollow_cards,
                "minBodyFont": min_body,
                "maxFont": max_font,
                "isDeadImage": is_dead_image,
                "contentImages": content_images,
                "severeContrast": p_contrast_severe,
            }
        )

    n_pages = max(1, len(page_infos))
    dup_images = {k: v for k, v in content_image_usage.items() if v > 1}
    dup_image_excess = sum(v - 1 for v in dup_images.values())

    err_cnt = int(val_report.get("errors") or 0)
    warn_cnt = int(val_report.get("warnings") or 0)
    contrast_warns = sum(1 for i in issues if i.get("code") == "LowTextContrast")
    overlap_cnt = sum(1 for s in suggestions if s.get("code") in ("TextOverlap", "LineTextOverlap"))
    jitter_cnt = sum(1 for s in suggestions if s.get("code") == "EdgeJitter")
    boxed_ratio = float(design_audit.get("boxedCardPageRatio") or 0.0)
    avg_ws = sum(p["whitespace"] for p in page_infos) / n_pages
    unique_sig_ratio = len(set(layout_sigs)) / n_pages
    rich_visual_ratio = rich_visual_pages / n_pages
    strong_hier_ratio = strong_hierarchy_pages / n_pages

    # --- P0 Blockers (strict, zero false positives on subtle metadata) ---
    blockers: list[str] = []
    if dead_image_pages > 0:
        blockers.append(f"B2 死图冒充原生：检测到 {dead_image_pages} 页内容页疑似整页静态图")
    if err_cnt > 0 or overlap_cnt > 0:
        blockers.append(f"B3 结构错误或严重遮挡：errors={err_cnt}, overlaps={overlap_cnt}")
    if severe_contrast_issues > 0:
        blockers.append(f"B4 严重低对比度：检测到 {severe_contrast_issues} 处 <2.8:1 不可读文字")

    # --- 8 Calibrated Dimensions (Max = 100, static-only overall capped at 89) ---
    dims: list[dict[str, Any]] = []

    # D1: Engineering Compliance & Native Editability (12)
    d1 = 12.0
    d1_notes: list[str] = []
    if err_cnt:
        d1 -= min(8.0, err_cnt * 3.5)
        d1_notes.append(f"校验错误 {err_cnt} 处")
    if dead_image_pages:
        d1 -= min(6.0, dead_image_pages * 4.0)
        d1_notes.append(f"死图内容页 {dead_image_pages} 页")
    if not is_imported_pptx and total_hardcoded_colors > n_pages * 2:
        d1 -= min(2.5, (total_hardcoded_colors - n_pages * 2) * 0.2)
        d1_notes.append(f"硬编码色值偏多（{total_hardcoded_colors} 处，建议优先 $token）")
    dims.append({"id": "D1", "name": "工程合规与原生可编辑性", "max": 12.0, "score": round(max(0.0, d1), 1), "notes": "；".join(d1_notes) or "0 错误，原生可编辑结构合规"})

    # D2: Margins, Whitespace & Card Vertical Density (13)
    d2 = 12.0  # strict baseline (max 13 requires zero flaws & balanced whitespace)
    d2_notes: list[str] = []
    ws_lo, ws_hi = (0.32, 0.60) if density == "presentation" else (0.20, 0.52)
    if ws_lo <= avg_ws <= ws_hi and total_hollow_cards == 0:
        d2 = 13.0
    elif avg_ws < ws_lo:
        d2 -= min(5.0, (ws_lo - avg_ws) * 30.0)
        d2_notes.append(f"平均留白偏低（{avg_ws * 100:.1f}%）")
    margin_hits = sum(p["outOfMargin"] for p in page_infos)
    if margin_hits:
        d2 -= min(4.0, margin_hits * 1.2)
        d2_notes.append(f"安全边距越界 {margin_hits} 处")
    if total_hollow_cards:
        d2 -= min(3.5, total_hollow_cards * 0.8)
        d2_notes.append(f"卡内底部空洞 {total_hollow_cards} 处")
    dims.append({"id": "D2", "name": "安全边距、留白与卡内密度", "max": 13.0, "score": round(max(0.0, d2), 1), "notes": "；".join(d2_notes) or f"平均留白 {avg_ws * 100:.1f}%，边距与卡内密度均衡"})

    # D3: Alignment & Anti-Overlap (12)
    d3 = 12.0
    d3_notes: list[str] = []
    if overlap_cnt:
        d3 -= min(8.0, overlap_cnt * 4.0)
        d3_notes.append(f"文本/线条重叠 {overlap_cnt} 处")
    if jitter_cnt:
        d3 -= min(4.0, jitter_cnt * 0.8)
        d3_notes.append(f"轻微左边缘抖动 {jitter_cnt} 页")
    dims.append({"id": "D3", "name": "对齐精度与零遮挡", "max": 12.0, "score": round(max(0.0, d3), 1), "notes": "；".join(d3_notes) or "零重叠、栅格对齐整齐"})

    # D4: Typography Scale & Readability (10)
    d4 = 9.0
    d4_notes: list[str] = []
    small_body_pages = sum(1 for p in page_infos if p["minBodyFont"] < 10.0)
    if small_body_pages:
        d4 -= min(4.0, (small_body_pages / n_pages) * 5.0)
        d4_notes.append(f"{small_body_pages} 页正文低于 10pt")
    if total_bullet_risks:
        d4 -= min(2.5, total_bullet_risks * 1.2)
        d4_notes.append(f"{total_bullet_risks} 页跨字库 • 混排抖动")
    if strong_hier_ratio >= 0.85 and small_body_pages == 0 and total_bullet_risks == 0:
        d4 = 10.0
    dims.append({"id": "D4", "name": "字号阶梯与可读性", "max": 10.0, "score": round(max(0.0, d4), 1), "notes": "；".join(d4_notes) or f"字号阶梯清晰（{strong_hierarchy_pages}/{n_pages} 页强层级）"})

    # D5: Visual Craft, Image-Text Integration & 3s Focal Hierarchy (18) — rewards real richness!
    d5 = 10.0 + 4.0 * min(1.0, rich_visual_ratio / 0.80) + 4.0 * min(1.0, strong_hier_ratio / 0.85)
    d5_notes: list[str] = []
    if contrast_warns:
        d5 -= min(4.5, (contrast_warns / n_pages) * 3.0)
        d5_notes.append(f"对比度偏紧 {contrast_warns} 处")
    if n_pages >= 6 and dark_pages == 0:
        d5 -= 2.0
        d5_notes.append("全套缺少深色/反白节奏页")
    if rich_visual_ratio < 0.65:
        d5_notes.append(f"图文/复杂视觉页占比偏低（{rich_visual_pages}/{n_pages}）")
    dims.append({"id": "D5", "name": "图文融合、3 秒焦点与视觉质感", "max": 18.0, "score": round(max(0.0, min(18.0, d5)), 1), "notes": "；".join(d5_notes) or f"图文/视觉融合 {rich_visual_pages}/{n_pages} 页，深色页 {dark_pages} 页"})

    # D6: Layout Diversity & Anti-AI-Slop Restraint (15)
    d6 = 10.0 + 5.0 * min(1.0, unique_sig_ratio / 0.55)
    d6_notes: list[str] = []
    card_cap = 0.30 if density == "presentation" else 0.50
    if boxed_ratio > card_cap:
        d6 -= min(4.5, (boxed_ratio - card_cap) * 12.0)
        d6_notes.append(f"带框卡片页占比偏高（{boxed_ratio * 100:.0f}%，建议 ≤ {card_cap * 100:.0f}%）")
    if total_slop_stripes:
        d6 -= min(3.0, (total_slop_stripes / n_pages) * 3.0)
        d6_notes.append(f"装饰彩条 {total_slop_stripes} 处")
    if takeaway_pages / n_pages > 0.35:
        d6 -= min(2.5, (takeaway_pages / n_pages - 0.35) * 6.0)
        d6_notes.append(f"底部结论条过多（{takeaway_pages}/{n_pages}）")
    dims.append({"id": "D6", "name": "版式多样度与反 AI 味克制", "max": 15.0, "score": round(max(0.0, min(15.0, d6)), 1), "notes": "；".join(d6_notes) or f"构图多样性 {len(set(layout_sigs))} 类，无明显模板堆砌"})

    # D7: Cross-Slide Asset Deduplication & Copy Purity (10)
    d7 = 10.0
    d7_notes: list[str] = []
    if dup_image_excess:
        d7 -= min(5.0, dup_image_excess * 1.5)
        d7_notes.append(f"跨页复用正文配图 {dup_image_excess} 次")
    if total_buzzwords:
        d7 -= min(4.0, total_buzzwords * 1.5)
        d7_notes.append(f"AI 套话 {total_buzzwords} 处")
    dims.append({"id": "D7", "name": "素材去重与文案纯净度", "max": 10.0, "score": round(max(0.0, d7), 1), "notes": "；".join(d7_notes) or "正文配图零复读，零 AI 套话"})

    # D8: Narrative Titles & Speaker Notes (10: 7 pts Action Titles + 3 pts Notes)
    d8 = 10.0
    d8_notes: list[str] = []
    missing_titles = sum(1 for p in page_infos if not p["hasTitle"] and p["pageType"] == "content")
    if missing_titles:
        d8 -= min(5.0, (missing_titles / n_pages) * 12.0)
        d8_notes.append(f"{missing_titles} 页缺少明确结论标题")
    notes_ratio = notes_present / n_pages
    if notes_ratio < 0.8:
        d8 -= round((1.0 - notes_ratio) * 3.0, 1)
        d8_notes.append(f"演讲备注覆盖 {notes_present}/{n_pages}（建议补充）")
    dims.append({"id": "D8", "name": "叙事标题与演讲备注", "max": 10.0, "score": round(max(0.0, d8), 1), "notes": "；".join(d8_notes) or f"结论标题完整，讲稿覆盖 {notes_present}/{n_pages}"})

    # --- Per-Slide Scores (Realistic curve: base 80 + up to +9 craft bonuses - penalties; static cap 89) ---
    slide_scores: list[dict[str, Any]] = []
    for pinfo in page_infos:
        rel = pinfo["rel"]
        ps = 80.0
        pnotes: list[str] = []

        # Earned craft bonuses (max +9 -> static ceiling 89; S-tier 90+ requires visual confirmation)
        if pinfo["hasRichVisual"]:
            ps += 3.5
        if pinfo["hasStrongHierarchy"]:
            ps += 3.0
        if pinfo["hasNotes"]:
            ps += 1.5
        if 0.22 <= pinfo["whitespace"] <= 0.52 or pinfo["pageType"] in ("cover", "divider", "closing"):
            ps += 1.0

        p_issues = issues_by_page.get(rel) or []
        p_errs = sum(1 for i in p_issues if i.get("level") == "error")
        p_contrast = sum(1 for i in p_issues if i.get("code") == "LowTextContrast")
        p_sugs = sugs_by_page.get(rel) or []
        p_overlap = sum(1 for s in p_sugs if s.get("code") in ("TextOverlap", "LineTextOverlap"))
        p_jitter = sum(1 for s in p_sugs if s.get("code") == "EdgeJitter")

        if p_errs:
            ps -= min(25.0, p_errs * 12.0)
            pnotes.append(f"校验错误×{p_errs}")
        if pinfo["severeContrast"]:
            ps -= min(18.0, pinfo["severeContrast"] * 9.0)
            pnotes.append(f"严重低对比度×{pinfo['severeContrast']}")
        elif p_contrast:
            ps -= min(6.0, p_contrast * 3.0)
            pnotes.append(f"对比度偏紧×{p_contrast}")
        if p_overlap:
            ps -= min(22.0, p_overlap * 11.0)
            pnotes.append(f"重叠×{p_overlap}")
        if p_jitter:
            ps -= 3.5
            pnotes.append("轻微边缘抖动")
        if pinfo["isDeadImage"]:
            ps -= 30.0
            pnotes.append("疑似整页死图")
        if pinfo["outOfMargin"]:
            ps -= min(10.0, pinfo["outOfMargin"] * 3.5)
            pnotes.append(f"越界×{pinfo['outOfMargin']}")
        if pinfo["hollowCards"]:
            ps -= min(8.0, pinfo["hollowCards"] * 3.0)
            pnotes.append(f"卡内空洞×{pinfo['hollowCards']}")
        if pinfo["slopStripes"]:
            ps -= min(8.0, pinfo["slopStripes"] * 3.0)
            pnotes.append(f"彩条装饰×{pinfo['slopStripes']}")
        if pinfo["bulletRisk"]:
            ps -= 6.0
            pnotes.append("跨字库圆点混排")
        if pinfo["buzzwords"]:
            ps -= min(8.0, len(pinfo["buzzwords"]) * 4.0)
            pnotes.append("AI套话:" + "/".join(sorted(set(pinfo["buzzwords"]))))
        if pinfo["minBodyFont"] < 10.0:
            ps -= 5.0
            pnotes.append(f"正文偏小({pinfo['minBodyFont']:.1f}pt)")
        if not pinfo["hasFocal"]:
            ps -= 4.0
            pnotes.append("主焦点偏弱")
        p_dups = [im for im in pinfo["contentImages"] if dup_images.get(im, 0) > 1]
        if p_dups:
            ps -= 5.0
            pnotes.append("复用正文图")

        ps = round(max(0.0, min(89.0, ps)), 1)
        pgrade, _ = _grade(ps, has_blocker=(p_errs > 0 or p_overlap > 0 or pinfo["severeContrast"] > 0 or pinfo["isDeadImage"]))
        slide_scores.append(
            {
                "page": f"P{pinfo['index']:02d}",
                "rel": rel,
                "pageType": pinfo["pageType"],
                "whitespace": round(pinfo["whitespace"] * 100.0, 1),
                "score": ps,
                "grade": pgrade,
                "notes": "；".join(pnotes) or "静态达标（待视觉复核冲 S）",
            }
        )

    raw_total = round(sum(d["score"] for d in dims), 1)
    # Static-only cap at 89.0 (A): S-tier (90+) requires visual Director confirmation
    total_score = min(89.0, raw_total)
    avg_slide_score = round(sum(s["score"] for s in slide_scores) / max(1, len(slide_scores)), 1)
    overall_grade, verdict = _grade(total_score, has_blocker=bool(blockers))

    return {
        "title": title,
        "manifest": display_source or str(manifest_path),
        "sourceType": "pptx" if is_imported_pptx else "pptd",
        "density": density,
        "pages": len(slide_scores),
        "totalScore": total_score,
        "rawTotalScore": raw_total,
        "avgSlideScore": avg_slide_score,
        "grade": overall_grade,
        "verdict": verdict,
        "blockers": blockers,
        "dimensions": dims,
        "slides": slide_scores,
        "summary": {
            "errors": err_cnt,
            "warnings": warn_cnt,
            "avgWhitespacePct": round(avg_ws * 100.0, 1),
            "boxedCardPagesPct": round(boxed_ratio * 100.0, 1),
            "darkFocalPages": dark_pages,
            "richVisualPages": f"{rich_visual_pages}/{n_pages}",
            "layoutPatterns": len(set(layout_sigs)),
            "notesCoverage": f"{notes_present}/{n_pages}",
        },
    }


def format_markdown_report(result: dict[str, Any], *, include_rubric: bool = False) -> str:
    """Render the calibrated scoring result as a clean Markdown report with tables."""
    s = result["summary"]
    lines: list[str] = [
        f"# PPT 质量评分报告：{result['title']}",
        "",
        f"- **静态机审总评**：**{result['totalScore']:.1f} / 100**（等级：**{result['grade']}** — {result['verdict']}；*纯机审封顶 89 分，冲 S 级需叠加视觉总监盲评*）",
        f"- **逐页均分**：`{result['avgSlideScore']:.1f} / 100`（共 `{result['pages']}` 页，来源：`{result['sourceType']}`，密度档位：`{result['density']}`）",
        f"- **核心指标**：`errors={s['errors']}` · 平均留白 `{s['avgWhitespacePct']}%` · 图文融合 `{s['richVisualPages']}` · 版式构图 `{s['layoutPatterns']}` 类 · 深色页 `{s['darkFocalPages']}` 页 · 讲稿 `{s['notesCoverage']}`",
    ]
    if result["blockers"]:
        lines.append(f"- **P0 一票否决项（需立即修复）**：{'；'.join(result['blockers'])}")
    else:
        lines.append("- **P0 一票否决项**：无触发 ✅")

    lines.extend(
        [
            "",
            "## 一、分项评分表（共 8 项 · 满分 100 分，机审封顶 89）",
            "",
            "| 编号 | 评分维度 | 满分 | 得分 | 达成率 | 扣分明细与改进建议 |",
            "| :---: | :--- | :---: | :---: | :---: | :--- |",
        ]
    )
    for d in result["dimensions"]:
        pct = d["score"] / max(1.0, d["max"]) * 100.0
        lines.append(f"| {d['id']} | {d['name']} | {d['max']:.0f} | **{d['score']:.1f}** | {pct:.0f}% | {d['notes']} |")
    lines.append(f"| **合计** | **整套 PPT 机审综合评分** | **100** | **{result['totalScore']:.1f}** | **{result['totalScore']:.0f}%** | **等级：{result['grade']}** |")

    lines.extend(
        [
            "",
            "## 二、逐页评分表（每页 100 分制，机审封顶 89）",
            "",
            "| 页码 | 页面文件 | 页型 | 留白率 | 得分 (/100) | 等级 | 扣分点与建议 |",
            "| :---: | :--- | :---: | :---: | :---: | :---: | :--- |",
        ]
    )
    for sl in result["slides"]:
        lines.append(
            f"| {sl['page']} | `{sl['rel']}` | {sl['pageType']} | {sl['whitespace']:.1f}% | **{sl['score']:.1f}** | {sl['grade']} | {sl['notes']} |"
        )
    lines.append(
        f"| **均值** | **全稿 {result['pages']} 页平均** | — | {s['avgWhitespacePct']:.1f}% | **{result['avgSlideScore']:.1f}** | {result['grade']} | 最终整稿总评：**{result['totalScore']:.1f} / 100（{result['grade']}）** |"
    )

    if include_rubric:
        lines.extend(
            [
                "",
                "## 三、设计总监视觉盲评表（冲 S 级必复核，满分 40 分）",
                "",
                "| 维度 | 满分 | 评分 | 复核要点 |",
                "| :--- | :---: | :---: | :--- |",
                "| 3 秒眯眼焦点与明暗节奏 | 10 | _待填_ | 离屏 2 米 3 秒内是否一眼锁定唯一视觉焦点；深浅节奏是否自然 |",
                "| 素材精准度与裁切质感 | 10 | _待填_ | 截图无腰斩截字、无残缺标点、无无关图库占位照 |",
                "| 去 AI 味文案与防追问视角 | 10 | _待填_ | 结论标题是否锐利、有无三段复读、数据是否含同比/目标对照 |",
                "| 叙事逻辑与数据零篡改 | 10 | _待填_ | SCQA/MECE 自洽；原文数字/目标/规则零篡改，衍生计算附算式 |",
            ]
        )

    return "\n".join(lines) + "\n"

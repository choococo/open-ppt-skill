"""Pure-Python deterministic PPTD v2 scoring engine and Markdown report generator.

Outputs:
1. Dimension-level rubric table (8 dimensions, 100 points total);
2. Per-slide score table (P01..PN, each 0..100 with whitespace & deductions);
3. Overall deck score, grade (S/A/B/C/D), P0 blocker status, and delivery verdict.
"""

from __future__ import annotations

import json
import re
from collections import Counter
from pathlib import Path
from typing import Any

import yaml

from openppt.engine import validate_pptd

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


def _grade(score: float, has_blocker: bool = False) -> tuple[str, str]:
    if has_blocker or score < 60:
        return "D", "阻断返工（存在 P0 红线或严重排版问题）"
    if score >= 90:
        return "S", "发布级（可直接对外发布或作为标杆样稿）"
    if score >= 80:
        return "A", "商业交付级（达到专业商业汇报标准，可直接交付）"
    if score >= 70:
        return "B", "可用草稿级（秩序合格，建议按扣分项跑一轮精修）"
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
    """Detect Unicode '•' lines mixing CJK-led and Latin/digit-led items in one box."""
    lines = [ln.strip() for ln in text.split("\n") if ln.strip().startswith("•")]
    if len(lines) < 2:
        return False
    has_cjk = False
    has_latin = False
    for ln in lines:
        rest = ln[1:].strip()
        if CJK_START_RE.match(rest):
            has_cjk = True
        elif LATIN_START_RE.match(rest):
            has_latin = True
    return has_cjk and has_latin


def _detect_slop_stripe(el: dict[str, Any]) -> bool:
    """Detect gaudy 3-6px card top or left vertical accent bars (excluding title bar)."""
    if el.get("elementType") != "shape":
        return False
    b = el.get("bounds")
    if not isinstance(b, list) or len(b) != 4:
        return False
    x, y, w, h = [float(v) for v in b]
    # Ignore standard header title anchor bar (x<=52, y<=52, w<=5, h<=36) or cover underline (y>=190, h<=4, w<=80)
    if x <= 54 and y <= 56 and w <= 5 and h <= 36:
        return False
    if h <= 4 and w <= 80:
        return False
    # Thin horizontal bar across card top (h in 3..6, w >= 120) or tall vertical bar on card left (w in 3..6, h >= 80)
    if 3.0 <= h <= 6.5 and w >= 120.0 and y >= 95.0:
        return True
    if 3.0 <= w <= 6.5 and h >= 80.0 and y >= 95.0:
        return True
    return False


def _collect_hardcoded_colors(obj: Any) -> int:
    """Count literal #RRGGBB color values in element fills/text (excluding semantic $tokens)."""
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


def score_deck(
    src: str | Path,
    *,
    density: str = "executive",
) -> dict[str, Any]:
    """Compute deterministic 100-point rubric + per-slide scores for a PPTD v2 deck."""
    p = Path(src).expanduser().resolve()
    if p.is_file() and p.suffix.lower() == ".pptd":
        manifest_path = p
    elif p.is_dir():
        cands = sorted(p.glob("*.pptd"))
        if not cands:
            raise FileNotFoundError(f"No .pptd manifest found in {p}")
        manifest_path = cands[0]
    else:
        raise FileNotFoundError(f"Invalid PPTD path: {src}")

    root = manifest_path.parent
    manifest = _load_structured(manifest_path) or {}
    title = str(manifest.get("title") or manifest_path.stem)
    size = manifest.get("size") or [960, 540]
    W, H = float(size[0]), float(size[1])
    page_refs = manifest.get("pages") or []

    val_report = validate_pptd.validate(manifest_path)
    issues = val_report.get("issues") or []
    design_audit = val_report.get("designAudit") or {}
    suggestions = design_audit.get("suggestions") or []

    # Index issues & suggestions by relative page path
    issues_by_page: dict[str, list[dict[str, Any]]] = {}
    for iss in issues:
        loc = str(iss.get("location") or "")
        page_key = loc.split(":")[0] if ":" in loc else loc
        issues_by_page.setdefault(page_key, []).append(iss)

    sugs_by_page: dict[str, list[dict[str, Any]]] = {}
    for sug in suggestions:
        loc = str(sug.get("location") or "")
        sugs_by_page.setdefault(loc, []).append(sug)

    # First pass across all pages to gather raw telemetry
    image_usage: Counter[str] = Counter()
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
    native_data_objects = 0

    for idx, ref in enumerate(page_refs, start=1):
        rel = str(ref.get("path") if isinstance(ref, dict) else ref)
        page_path = (root / rel).resolve()
        page_data = _load_structured(page_path) if page_path.is_file() else {}
        if not isinstance(page_data, dict):
            page_data = {}

        ptype = str(page_data.get("pageType") or "content")
        bg = page_data.get("background") or {}
        bg_color = str(bg.get("color") or "$bg") if isinstance(bg, dict) else "$bg"
        is_dark_focal = bg_color == "$primary" or ptype in ("divider", "section")
        if is_dark_focal:
            dark_pages += 1

        notes_txt = str(page_data.get("notes") or "").strip()
        has_notes = len(notes_txt) >= 8
        if has_notes:
            notes_present += 1

        els = page_data.get("elements") or []
        shapes: list[tuple[str, float, float, float, float, dict[str, Any]]] = []
        texts: list[tuple[str, float, float, float, float, float, float, str, dict[str, Any]]] = []
        images: list[tuple[str, float, float, float, float, str]] = []
        has_chart_or_table = False
        has_takeaway = False
        has_focal_signal = is_dark_focal
        slop_stripes = 0
        hardcoded_on_page = 0
        buzz_hits: list[str] = []
        bullet_risk = False
        min_body_font = 99.0
        max_font = 0.0
        has_title_text = False
        out_of_margin = 0
        occ_boxes: list[tuple[float, float, float, float]] = []

        for el in els:
            if not isinstance(el, dict):
                continue
            et = el.get("elementType")
            b = el.get("bounds")
            if not isinstance(b, list) or len(b) != 4:
                continue
            x, y, w, h = [float(v) for v in b]
            is_full_bg = w >= W * 0.92 and h >= H * 0.92

            if not is_full_bg and et in ("text", "shape", "image", "table", "chart", "icon"):
                occ_boxes.append((x, y, x + max(0.0, w), y + max(0.0, h)))

            # Safe margin check (allow tiny 2px tolerance; skip full-bleed backdrops and bottom page footer)
            if not is_full_bg and et in ("text", "table", "chart") and y < H - 46:
                if x < 34 or (x + w) > (W - 34):
                    out_of_margin += 1

            if _detect_slop_stripe(el):
                slop_stripes += 1

            if et != "image":
                hardcoded_on_page += _collect_hardcoded_colors(el)

            if et in ("table", "chart"):
                has_chart_or_table = True
                has_focal_signal = True
                native_data_objects += 1

            if et == "shape":
                fill = el.get("fill") or {}
                fcol = fill.get("color") if isinstance(fill, dict) else None
                if fcol == "$primary" and w >= 80 and h >= 50:
                    has_focal_signal = True
                if y >= H - 96 and h <= 46 and w >= W * 0.80:
                    has_takeaway = True
                if not is_full_bg:
                    shapes.append((str(el.get("elementId") or ""), x, y, w, h, el))

            elif et == "image":
                src_img = str((el.get("content") or {}).get("src") or el.get("src") or "")
                images.append((str(el.get("elementId") or ""), x, y, w, h, src_img))
                if src_img and not src_img.endswith(".svg") and not is_full_bg:
                    image_usage[src_img] += 1
                if is_full_bg:
                    has_focal_signal = True

            elif et == "text":
                c = el.get("content") or {}
                txt = str(c.get("text") or "")
                fs = float(c.get("fontSize") or 12.0)
                lh = float(c.get("lineHeight") or 1.35)
                role = str(el.get("role") or "")
                max_font = max(max_font, fs)
                if fs >= 28.0:
                    has_focal_signal = True
                if role == "title" or (fs >= 19.0 and y <= 140):
                    if len(txt.strip()) >= 4:
                        has_title_text = True
                if role not in ("note", "label") and y < H - 46 and fs < min_body_font and len(txt.strip()) >= 8:
                    min_body_font = fs
                if _has_mixed_bullet_risk(txt):
                    bullet_risk = True
                for bw in AI_BUZZWORDS:
                    if bw in txt:
                        buzz_hits.append(bw)
                est_h = _estimate_text_height(txt, w, fs, lh)
                texts.append((str(el.get("elementId") or ""), x, y, w, h, fs, est_h, txt, el))

        if has_takeaway:
            takeaway_pages += 1

        # Dead-image slide check (content slide with large raster image and almost no native text)
        is_dead_image = (
            ptype == "content"
            and len(images) >= 1
            and any(w >= W * 0.75 and h >= H * 0.65 and not src_i.endswith(".svg") for _, _, _, w, h, src_i in images)
            and len(texts) <= 3
        )
        if is_dead_image:
            dead_image_pages += 1

        # Hollow card gap check (> 48px empty interior gap between stacked text inside a card)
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

        # True union whitespace on a 48x27 grid (avoids double-counting text inside cards)
        gw, gh = 48, 27
        covered = 0
        for gy_i in range(gh):
            cy = (gy_i + 0.5) / gh * H
            for gx_i in range(gw):
                cx = (gx_i + 0.5) / gw * W
                if any(bx0 <= cx <= bx1 and by0 <= cy <= by1 for bx0, by0, bx1, by1 in occ_boxes):
                    covered += 1
        ws_ratio = max(0.0, min(1.0, 1.0 - covered / (gw * gh)))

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
                "isDark": is_dark_focal,
                "hasNotes": has_notes,
                "hasTitle": has_title_text,
                "hasFocal": has_focal_signal,
                "hasChartOrTable": has_chart_or_table,
                "outOfMargin": out_of_margin,
                "slopStripes": slop_stripes,
                "hardcodedColors": hardcoded_on_page,
                "buzzwords": buzz_hits,
                "bulletRisk": bullet_risk,
                "hollowCards": hollow_cards,
                "minBodyFont": min_body_font if min_body_font < 99.0 else 12.0,
                "maxFont": max_font,
                "isDeadImage": is_dead_image,
                "images": [src_i for _, _, _, _, _, src_i in images if src_i and not src_i.endswith(".svg")],
            }
        )

    n_pages = max(1, len(page_infos))
    dup_images = {k: v for k, v in image_usage.items() if v > 1}
    dup_image_excess = sum(v - 1 for v in dup_images.values())

    # Count validator findings
    err_cnt = int(val_report.get("errors") or 0)
    warn_cnt = int(val_report.get("warnings") or 0)
    contrast_warns = sum(1 for i in issues if i.get("code") == "LowTextContrast")
    overlap_cnt = sum(1 for s in suggestions if s.get("code") in ("TextOverlap", "LineTextOverlap"))
    jitter_cnt = sum(1 for s in suggestions if s.get("code") == "EdgeJitter")
    boxed_ratio = float(design_audit.get("boxedCardPageRatio") or 0.0)
    avg_ws = float(design_audit.get("avgWhitespace") or (sum(p["whitespace"] for p in page_infos) / n_pages))

    # --- P0 Blockers ---
    blockers: list[str] = []
    if dead_image_pages > 0:
        blockers.append(f"B2 死图冒充原生：检测到 {dead_image_pages} 页内容页疑似整页静态图")
    if err_cnt > 0 or overlap_cnt > 0:
        blockers.append(f"B3 结构错误或严重遮挡：errors={err_cnt}, overlaps={overlap_cnt}")
    if contrast_warns > 0:
        blockers.append(f"B4 低对比度告警：检测到 {contrast_warns} 处 LowTextContrast")

    # --- 8 Dimensions (Total = 100 pts) ---
    dims: list[dict[str, Any]] = []

    # D1: Engineering Compliance & Native Editability (15)
    d1 = 15.0
    d1_notes: list[str] = []
    if err_cnt:
        d1 -= min(10.0, err_cnt * 4.0)
        d1_notes.append(f"校验错误 {err_cnt} 处")
    if warn_cnt:
        d1 -= min(4.0, warn_cnt * 1.5)
        d1_notes.append(f"校验警告 {warn_cnt} 处")
    if dead_image_pages:
        d1 -= min(8.0, dead_image_pages * 5.0)
        d1_notes.append(f"死图内容页 {dead_image_pages} 页")
    if total_hardcoded_colors > n_pages * 2:
        pen = min(4.0, (total_hardcoded_colors - n_pages * 2) * 0.25)
        d1 -= pen
        d1_notes.append(f"硬编码色值偏多（{total_hardcoded_colors} 处，建议优先 $token）")
    dims.append({"id": "D1", "name": "工程合规与原生可编辑性", "max": 15.0, "score": round(max(0.0, d1), 1), "notes": "；".join(d1_notes) or "0 错 0 警，原生可编辑对象合规"})

    # D2: Margins, Whitespace & Card Vertical Density (15)
    d2 = 15.0
    d2_notes: list[str] = []
    ws_lo, ws_hi = (0.32, 0.62) if density == "presentation" else (0.22, 0.55)
    if avg_ws < ws_lo:
        d2 -= min(6.0, (ws_lo - avg_ws) * 35.0)
        d2_notes.append(f"平均留白偏低（{avg_ws * 100:.1f}%，目标 ≥ {ws_lo * 100:.0f}%）")
    elif avg_ws > ws_hi:
        d2 -= min(3.0, (avg_ws - ws_hi) * 20.0)
        d2_notes.append(f"平均留白偏空（{avg_ws * 100:.1f}%）")
    margin_hits = sum(p["outOfMargin"] for p in page_infos)
    if margin_hits:
        d2 -= min(5.0, margin_hits * 1.5)
        d2_notes.append(f"安全边距越界 {margin_hits} 处")
    if total_hollow_cards:
        d2 -= min(4.0, total_hollow_cards * 1.0)
        d2_notes.append(f"卡内底部空洞 {total_hollow_cards} 处")
    dims.append({"id": "D2", "name": "安全边距、留白与卡内密度", "max": 15.0, "score": round(max(0.0, d2), 1), "notes": "；".join(d2_notes) or f"平均留白 {avg_ws * 100:.1f}%，边距与卡内密度均衡"})

    # D3: Alignment & Anti-Overlap (15)
    d3 = 15.0
    d3_notes: list[str] = []
    if overlap_cnt:
        d3 -= min(10.0, overlap_cnt * 5.0)
        d3_notes.append(f"文本/线条重叠 {overlap_cnt} 处")
    if jitter_cnt:
        d3 -= min(4.5, jitter_cnt * 1.0)
        d3_notes.append(f"轻微左边缘抖动 {jitter_cnt} 页")
    dims.append({"id": "D3", "name": "对齐精度与零遮挡", "max": 15.0, "score": round(max(0.0, d3), 1), "notes": "；".join(d3_notes) or "零重叠、栅格对齐整齐"})

    # D4: Typography Scale & Readability (10)
    d4 = 10.0
    d4_notes: list[str] = []
    small_font_pages = sum(1 for p in page_infos if p["minBodyFont"] < 10.5)
    if small_font_pages:
        d4 -= min(5.0, small_font_pages * 2.0)
        d4_notes.append(f"{small_font_pages} 页正文低于 10.5pt")
    flat_scale_pages = sum(1 for p in page_infos if p["maxFont"] < 18.0 and p["pageType"] == "content")
    if flat_scale_pages:
        d4 -= min(3.0, flat_scale_pages * 1.0)
        d4_notes.append(f"{flat_scale_pages} 页缺少明显标题字号阶梯")
    if total_bullet_risks:
        d4 -= min(3.0, total_bullet_risks * 1.5)
        d4_notes.append(f"{total_bullet_risks} 页存在跨字库 • 混排抖动风险")
    dims.append({"id": "D4", "name": "字号阶梯与可读性", "max": 10.0, "score": round(max(0.0, d4), 1), "notes": "；".join(d4_notes) or "4 级字号阶梯清晰，无蚂蚁字与圆点混排"})

    # D5: Contrast, 3-Second Focal Hierarchy & Pacing (15)
    d5 = 15.0
    d5_notes: list[str] = []
    if contrast_warns:
        d5 -= min(8.0, contrast_warns * 3.0)
        d5_notes.append(f"像素对比度告警 {contrast_warns} 处")
    no_focal_pages = sum(1 for p in page_infos if not p["hasFocal"])
    if no_focal_pages:
        d5 -= min(4.0, no_focal_pages * 1.0)
        d5_notes.append(f"{no_focal_pages} 页缺少显著视觉主焦点")
    if n_pages >= 6 and dark_pages == 0:
        d5 -= 3.0
        d5_notes.append("全套缺少深色/反白节奏呼吸页")
    dims.append({"id": "D5", "name": "对比度、3 秒焦点与明暗节奏", "max": 15.0, "score": round(max(0.0, d5), 1), "notes": "；".join(d5_notes) or f"对比度 0 警，含 {dark_pages} 页深色/反白节奏页"})

    # D6: Layout Diversity & Anti-AI-Slop Restraint (10)
    d6 = 10.0
    d6_notes: list[str] = []
    card_cap = 0.35 if density == "presentation" else 0.65
    if boxed_ratio > card_cap:
        d6 -= min(4.0, (boxed_ratio - card_cap) * 10.0)
        d6_notes.append(f"带框卡片页偏高（{boxed_ratio * 100:.0f}%）")
    if total_slop_stripes:
        d6 -= min(4.0, total_slop_stripes * 1.0)
        d6_notes.append(f"检测到 AI 粗彩条装饰 {total_slop_stripes} 处")
    if takeaway_pages / n_pages > 0.35:
        d6 -= 2.0
        d6_notes.append(f"底部结论条占比偏高（{takeaway_pages}/{n_pages}）")
    dims.append({"id": "D6", "name": "版式多样度与反 AI 味克制", "max": 10.0, "score": round(max(0.0, d6), 1), "notes": "；".join(d6_notes) or f"零粗彩条，结论条克制（{takeaway_pages}/{n_pages} 页）"})

    # D7: Cross-Slide Deduplication & Copy Purity (10)
    d7 = 10.0
    d7_notes: list[str] = []
    if dup_image_excess:
        d7 -= min(6.0, dup_image_excess * 2.5)
        d7_notes.append(f"跨页重复使用同一截图 {dup_image_excess} 次（{', '.join(dup_images.keys())}）")
    if total_buzzwords:
        d7 -= min(4.0, total_buzzwords * 1.5)
        d7_notes.append(f"检测到 AI 套话 {total_buzzwords} 处")
    dims.append({"id": "D7", "name": "素材去重与文案纯净度", "max": 10.0, "score": round(max(0.0, d7), 1), "notes": "；".join(d7_notes) or "跨页零重复截图，零 AI 套话"})

    # D8: Narrative Structure & Speaker Notes Coverage (10)
    d8 = 10.0
    d8_notes: list[str] = []
    missing_titles = sum(1 for p in page_infos if not p["hasTitle"] and p["pageType"] == "content")
    if missing_titles:
        d8 -= min(5.0, missing_titles * 1.5)
        d8_notes.append(f"{missing_titles} 页缺少明确结论标题")
    notes_ratio = notes_present / n_pages
    if notes_ratio < 0.8:
        d8 -= min(5.0, (1.0 - notes_ratio) * 6.0)
        d8_notes.append(f"演讲备注覆盖率偏低（{notes_present}/{n_pages}）")
    dims.append({"id": "D8", "name": "叙事结构与演讲备注完备度", "max": 10.0, "score": round(max(0.0, d8), 1), "notes": "；".join(d8_notes) or f"结论标题完整，演讲备注覆盖 {notes_present}/{n_pages} 页"})

    # --- Per-Slide Scores (each 0..100) ---
    slide_scores: list[dict[str, Any]] = []
    for pinfo in page_infos:
        rel = pinfo["rel"]
        ps = 100.0
        pnotes: list[str] = []

        p_issues = issues_by_page.get(rel) or []
        p_errs = sum(1 for i in p_issues if i.get("level") == "error")
        p_warns = sum(1 for i in p_issues if i.get("level") == "warning")
        p_contrast = sum(1 for i in p_issues if i.get("code") == "LowTextContrast")
        p_sugs = sugs_by_page.get(rel) or []
        p_overlap = sum(1 for s in p_sugs if s.get("code") in ("TextOverlap", "LineTextOverlap"))
        p_jitter = sum(1 for s in p_sugs if s.get("code") == "EdgeJitter")

        if p_errs:
            ps -= min(30.0, p_errs * 15.0)
            pnotes.append(f"校验错误×{p_errs}")
        if p_contrast:
            ps -= min(20.0, p_contrast * 10.0)
            pnotes.append(f"低对比度×{p_contrast}")
        elif p_warns:
            ps -= min(10.0, p_warns * 5.0)
            pnotes.append(f"警告×{p_warns}")
        if p_overlap:
            ps -= min(25.0, p_overlap * 12.0)
            pnotes.append(f"重叠×{p_overlap}")
        if p_jitter:
            ps -= 4.0
            pnotes.append("轻微边缘抖动")
        if pinfo["isDeadImage"]:
            ps -= 35.0
            pnotes.append("疑似整页死图")
        if pinfo["outOfMargin"]:
            ps -= min(12.0, pinfo["outOfMargin"] * 4.0)
            pnotes.append(f"越界×{pinfo['outOfMargin']}")
        if pinfo["hollowCards"]:
            ps -= min(10.0, pinfo["hollowCards"] * 4.0)
            pnotes.append(f"卡内空洞×{pinfo['hollowCards']}")
        if pinfo["slopStripes"]:
            ps -= min(10.0, pinfo["slopStripes"] * 5.0)
            pnotes.append(f"粗彩条×{pinfo['slopStripes']}")
        if pinfo["bulletRisk"]:
            ps -= 8.0
            pnotes.append("跨字库圆点混排")
        if pinfo["buzzwords"]:
            ps -= min(10.0, len(pinfo["buzzwords"]) * 5.0)
            pnotes.append("AI套话:" + "/".join(sorted(set(pinfo["buzzwords"]))))
        if pinfo["minBodyFont"] < 10.5:
            ps -= 8.0
            pnotes.append(f"正文字偏小({pinfo['minBodyFont']:.1f}pt)")
        if not pinfo["hasFocal"]:
            ps -= 5.0
            pnotes.append("主焦点偏弱")
        if not pinfo["hasNotes"]:
            ps -= 4.0
            pnotes.append("缺演讲备注")
        p_dups = [im for im in pinfo["images"] if dup_images.get(im, 0) > 1]
        if p_dups:
            ps -= 6.0
            pnotes.append("复用截图")

        ps = round(max(0.0, ps), 1)
        pgrade, _ = _grade(ps, has_blocker=(p_errs > 0 or p_overlap > 0 or p_contrast > 0 or pinfo["isDeadImage"]))
        slide_scores.append(
            {
                "page": f"P{pinfo['index']:02d}",
                "rel": rel,
                "pageType": pinfo["pageType"],
                "whitespace": round(pinfo["whitespace"] * 100.0, 1),
                "score": ps,
                "grade": pgrade,
                "notes": "；".join(pnotes) or "无扣分 ✅",
            }
        )

    total_score = round(sum(d["score"] for d in dims), 1)
    avg_slide_score = round(sum(s["score"] for s in slide_scores) / max(1, len(slide_scores)), 1)
    overall_grade, verdict = _grade(total_score, has_blocker=bool(blockers))

    return {
        "title": title,
        "manifest": str(manifest_path),
        "density": density,
        "pages": len(slide_scores),
        "totalScore": total_score,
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
            "nativeDataObjects": native_data_objects,
            "notesCoverage": f"{notes_present}/{n_pages}",
        },
    }


def format_markdown_report(result: dict[str, Any], *, include_rubric: bool = False) -> str:
    """Render the scoring result as a clean Markdown report with tables."""
    s = result["summary"]
    lines: list[str] = [
        f"# PPT 质量评分报告：{result['title']}",
        "",
        f"- **最终总评**：**{result['totalScore']:.1f} / 100**（等级：**{result['grade']}** — {result['verdict']}）",
        f"- **逐页均分**：`{result['avgSlideScore']:.1f} / 100`（共 `{result['pages']}` 页，密度档位：`{result['density']}`）",
        f"- **工程体检**：`errors={s['errors']}` · `warnings={s['warnings']}` · 平均留白 `{s['avgWhitespacePct']}%` · 深色节奏页 `{s['darkFocalPages']}` 页 · 讲稿覆盖 `{s['notesCoverage']}`",
    ]
    if result["blockers"]:
        lines.append(f"- **P0 一票否决项（需立即修复）**：{'；'.join(result['blockers'])}")
    else:
        lines.append("- **P0 一票否决项**：无触发 ✅")

    lines.extend(
        [
            "",
            "## 一、分项评分表（共 8 项 · 满分 100 分）",
            "",
            "| 编号 | 评分维度 | 满分 | 得分 | 达成率 | 扣分明细与改进建议 |",
            "| :---: | :--- | :---: | :---: | :---: | :--- |",
        ]
    )
    for d in result["dimensions"]:
        pct = d["score"] / max(1.0, d["max"]) * 100.0
        lines.append(f"| {d['id']} | {d['name']} | {d['max']:.0f} | **{d['score']:.1f}** | {pct:.0f}% | {d['notes']} |")
    lines.append(f"| **合计** | **整套 PPT 确定性综合评分** | **100** | **{result['totalScore']:.1f}** | **{result['totalScore']:.0f}%** | **等级：{result['grade']}** |")

    lines.extend(
        [
            "",
            "## 二、逐页评分表（每页 100 分制）",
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
                "## 三、设计总监视觉盲评表（可选 B 档复核，满分 40 分）",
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

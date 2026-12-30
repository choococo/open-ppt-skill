"""Pure-Python transparent PPTD v2 & PPTX scoring engine (40 Engineering + 60 Visual = 100).

Design principles:
- Transparency first: every check item, measured metric, and exact deduction rule is
  printed directly in the Markdown tables so humans immediately see HOW scores were derived.
- Honest separation of concerns:
  - Tier A (40 pts): deterministic engineering hygiene computed by Python (`openppt score`).
  - Tier B (60 pts): visual aesthetics & complex layout, MUST be scored from rendered images
    by a human or multimodal Design Director (`--visual B1=...,B2=...,B3=...,B4=...,B5=...`).
  - Without Tier B visual scores, `openppt score` reports ONLY Tier A (`XX / 40`) and NEVER
    auto-awards an inflated 100-point A/S overall grade.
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

VISUAL_DIMENSIONS: tuple[dict[str, Any], ...] = (
    {
        "id": "B1",
        "name": "3 秒眯眼焦点与视觉张力",
        "max": 15.0,
        "criteria": "离屏 2 米 3 秒锁定唯一主焦点；标题/模块/正文/脚注层级拉开；深浅明暗节奏自然",
    },
    {
        "id": "B2",
        "name": "图文融合与配图裁切质感",
        "max": 15.0,
        "criteria": "配图与业务强相关（零无关占位照）；截图清晰无腰斩残字；图注紧贴且画布融合度高",
    },
    {
        "id": "B3",
        "name": "复杂排版与跨页构图多样度",
        "max": 12.0,
        "criteria": "架构/流程具流向与层次（非盒子墙）；跨页构图随任务变化；带框卡片克制不堆砌",
    },
    {
        "id": "B4",
        "name": "去 AI 味文案与防追问数据视角",
        "max": 10.0,
        "criteria": "标题即结论（Action Title）；无三段复读与套话；数据含同比/目标对照、无表图 100% 重复",
    },
    {
        "id": "B5",
        "name": "品牌统一性与叙事逻辑闭环",
        "max": 8.0,
        "criteria": "全套字体/圆角/色板/页眉页脚统一；SCQA/MECE 自洽且图文一致；原文数据规则零篡改",
    },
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


def _overall_grade(score_100: float, has_blocker: bool = False) -> tuple[str, str]:
    if has_blocker or score_100 < 60:
        return "D", "阻断返工（触发 P0 红线或总分 < 60）"
    if score_100 >= 90:
        return "S", "发布级（工程零硬伤且视觉达高端发布水准）"
    if score_100 >= 80:
        return "A", "商业交付级（工程规整、视觉在线，可直接商业交付）"
    if score_100 >= 70:
        return "B", "可用进阶级（工程或视觉有一项短板，建议定向打磨）"
    return "C", "明显 AI 味（模板化或排版问题突出，不建议直接演示）"


def _eng_status(eng_score: float, has_blocker: bool = False) -> str:
    if has_blocker or eng_score < 24:
        return "不通过（触发 P0 或 <24/40）"
    if eng_score >= 35:
        return "优秀（工程规整）"
    if eng_score >= 30:
        return "合格（有轻微工程瑕疵）"
    return "偏弱（建议先修工程短板）"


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


def parse_visual_scores(spec: str | dict[str, float] | None) -> dict[str, float] | None:
    """Parse `--visual B1=12,B2=11,B3=9,B4=8,B5=7` or a dict into validated visual scores."""
    if not spec:
        return None
    raw: dict[str, float] = {}
    if isinstance(spec, dict):
        for k, v in spec.items():
            raw[str(k).strip().upper()] = float(v)
    else:
        for part in str(spec).split(","):
            part = part.strip()
            if not part or "=" not in part:
                continue
            k, v = part.split("=", 1)
            raw[k.strip().upper()] = float(v.strip())
    if not raw:
        return None
    validated: dict[str, float] = {}
    for meta in VISUAL_DIMENSIONS:
        dim_id = meta["id"]
        if dim_id not in raw:
            raise ValueError(f"Missing visual dimension '{dim_id}' (expected all of B1..B5)")
        val = raw[dim_id]
        if val < 0 or val > meta["max"]:
            raise ValueError(f"Visual score for {dim_id} must be within 0..{meta['max']} (got {val})")
        validated[dim_id] = round(val, 1)
    return validated


def score_deck(
    src: str | Path,
    *,
    density: str = "executive",
    visual_scores: str | dict[str, float] | None = None,
) -> dict[str, Any]:
    """Score a PPTD v2 project OR an external `.pptx` file directly under the 40+60 rubric."""
    parsed_visual = parse_visual_scores(visual_scores)
    p = Path(src).expanduser().resolve()
    if p.is_file() and p.suffix.lower() == ".pptx":
        with tempfile.TemporaryDirectory(prefix="openppt_score_") as tmp:
            pptd_dir = Path(tmp) / "imported"
            pptx2pptd.convert_pptx_to_pptd(str(p), str(pptd_dir))
            return _score_pptd_project(
                pptd_dir,
                density=density,
                is_imported_pptx=True,
                display_title=p.stem,
                display_source=str(p),
                visual_scores=parsed_visual,
            )
    return _score_pptd_project(
        p,
        density=density,
        is_imported_pptx=False,
        visual_scores=parsed_visual,
    )


def _score_pptd_project(
    src_path: Path,
    *,
    density: str = "executive",
    is_imported_pptx: bool = False,
    display_title: str | None = None,
    display_source: str | None = None,
    visual_scores: dict[str, float] | None = None,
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

    content_image_usage: Counter[str] = Counter()
    page_infos: list[dict[str, Any]] = []
    dark_pages = 0
    total_hardcoded_colors = 0
    total_buzzwords = 0
    total_bullet_risks = 0
    total_hollow_cards = 0
    dead_image_pages = 0
    notes_present = 0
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
        shapes: list[tuple[str, float, float, float, float]] = []
        texts: list[tuple[str, float, float, float, float, float, float, str]] = []
        images: list[tuple[str, float, float, float, float, str]] = []
        content_images: list[str] = []
        occ_boxes: list[tuple[float, float, float, float]] = []

        hardcoded_on_page = 0
        buzz_hits: list[str] = []
        bullet_risk = False
        body_fonts: list[float] = []
        out_of_margin = 0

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

            if et != "image":
                hardcoded_on_page += _collect_hardcoded_colors(el)

            if et == "shape" and not is_full_bg:
                shapes.append((str(el.get("elementId") or ""), x, y, w, h))
            elif et == "image":
                src_img = str((el.get("content") or {}).get("src") or el.get("src") or "")
                images.append((str(el.get("elementId") or ""), x, y, w, h, src_img))
                is_logo_or_chrome = (max(w, h) <= 135) or (y + h <= 92) or (y >= H - 62)
                if src_img and not src_img.endswith(".svg") and not is_full_bg and not is_logo_or_chrome:
                    content_image_usage[src_img] += 1
                    content_images.append(src_img)
            elif et == "text":
                c = el.get("content") or {}
                txt = str(c.get("text") or "")
                fs = float(c.get("fontSize") or 12.0)
                lh = float(c.get("lineHeight") or 1.35)
                role = str(el.get("role") or "")
                in_content_zone = 82.0 <= y <= (H - 54.0)
                if role not in ("note", "label", "title") and in_content_zone and len(txt.strip()) >= 16:
                    body_fonts.append(fs)
                if _has_mixed_bullet_risk(txt):
                    bullet_risk = True
                for bw in AI_BUZZWORDS:
                    if bw in txt:
                        buzz_hits.append(bw)
                est_h = _estimate_text_height(txt, w, fs, lh)
                texts.append((str(el.get("elementId") or ""), x, y, w, h, fs, est_h, txt))

        is_dead_image = (
            ptype == "content"
            and len(images) >= 1
            and any(w >= W * 0.75 and h >= H * 0.65 and not src_i.endswith(".svg") for _, _, _, w, h, src_i in images)
            and len(texts) <= 3
        )
        if is_dead_image:
            dead_image_pages += 1

        hollow_cards = 0
        for _, sx, sy, sw, sh in shapes:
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

        gw, gh = 48, 27
        covered = 0
        for gy_i in range(gh):
            cy = (gy_i + 0.5) / gh * H
            for gx_i in range(gw):
                cx = (gx_i + 0.5) / gw * W
                if any(bx0 <= cx <= bx1 and by0 <= cy <= by1 for bx0, by0, bx1, by1 in occ_boxes):
                    covered += 1
        ws_ratio = max(0.0, min(1.0, 1.0 - covered / (gw * gh)))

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
                "outOfMargin": out_of_margin,
                "buzzwords": buzz_hits,
                "bulletRisk": bullet_risk,
                "hollowCards": hollow_cards,
                "minBodyFont": min(body_fonts) if body_fonts else 12.0,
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
    avg_ws = sum(p["whitespace"] for p in page_infos) / n_pages

    # --- P0 Blockers ---
    blockers: list[str] = []
    if dead_image_pages > 0:
        blockers.append(f"B2 整页死图：{dead_image_pages} 页内容页疑似整页静态图")
    if err_cnt > 0 or overlap_cnt > 0:
        blockers.append(f"B3 结构错误或遮挡：errors={err_cnt}, overlaps={overlap_cnt}")
    if severe_contrast_issues > 0:
        blockers.append(f"B4 严重低对比度：{severe_contrast_issues} 处 <2.8:1 不可读文字")

    # --- Tier A: 5 Engineering Hygiene Dimensions (Total = 40 pts, 100% transparent formulas) ---
    eng_dims: list[dict[str, Any]] = []

    # A1: Engineering Compliance & Native Editability (10)
    a1 = 10.0
    a1_ded: list[str] = []
    if err_cnt:
        pen = min(6.0, err_cnt * 3.0)
        a1 -= pen
        a1_ded.append(f"校验错误 {err_cnt} 处 (-{pen:.1f})")
    if dead_image_pages:
        pen = min(6.0, dead_image_pages * 4.0)
        a1 -= pen
        a1_ded.append(f"死图内容页 {dead_image_pages} 页 (-{pen:.1f})")
    if not is_imported_pptx and total_hardcoded_colors > n_pages * 2:
        pen = round(min(2.0, (total_hardcoded_colors - n_pages * 2) * 0.2), 1)
        a1 -= pen
        a1_ded.append(f"PPTD 硬编码色值 {total_hardcoded_colors} 处 (-{pen:.1f})")
    eng_dims.append(
        {
            "id": "A1",
            "name": "工程合规与原生可编辑",
            "max": 10.0,
            "score": round(max(0.0, a1), 1),
            "criteria": "Schema/路径/图标 0 错；无整页死图；PPTD 全语义 $token（外部 PPTX 免扣）",
            "basis": "；".join(a1_ded) or "0 错误、0 死图，原生可编辑结构合规",
        }
    )

    # A2: Safe Margins, Whitespace & Card Density (8)
    a2 = 8.0
    a2_ded: list[str] = []
    ws_lo, ws_hi = (0.32, 0.60) if density == "presentation" else (0.20, 0.52)
    if avg_ws < ws_lo:
        pen = round(min(3.0, (ws_lo - avg_ws) * 25.0), 1)
        a2 -= pen
        a2_ded.append(f"平均留白 {avg_ws * 100:.1f}% < {ws_lo * 100:.0f}% (-{pen:.1f})")
    elif avg_ws > ws_hi:
        pen = round(min(2.0, (avg_ws - ws_hi) * 15.0), 1)
        a2 -= pen
        a2_ded.append(f"平均留白 {avg_ws * 100:.1f}% > {ws_hi * 100:.0f}% (-{pen:.1f})")
    margin_hits = sum(p["outOfMargin"] for p in page_infos)
    if margin_hits:
        pen = round(min(3.0, margin_hits * 1.0), 1)
        a2 -= pen
        a2_ded.append(f"边距越界 {margin_hits} 处 (-{pen:.1f})")
    if total_hollow_cards:
        pen = round(min(2.5, total_hollow_cards * 0.6), 1)
        a2 -= pen
        a2_ded.append(f"卡内空洞(>56px) {total_hollow_cards} 处 (-{pen:.1f})")
    eng_dims.append(
        {
            "id": "A2",
            "name": "安全边距、留白与卡内密度",
            "max": 8.0,
            "score": round(max(0.0, a2), 1),
            "criteria": f"左右安全边距 ≥28px；平均并集留白 {ws_lo * 100:.0f}–{ws_hi * 100:.0f}%；无 >56px 卡内空洞",
            "basis": "；".join(a2_ded) or f"平均留白 {avg_ws * 100:.1f}%，0 越界、0 空洞",
        }
    )

    # A3: Alignment & Anti-Overlap (8)
    a3 = 8.0
    a3_ded: list[str] = []
    if overlap_cnt:
        pen = round(min(6.0, overlap_cnt * 3.0), 1)
        a3 -= pen
        a3_ded.append(f"文本/线条重叠 {overlap_cnt} 处 (-{pen:.1f})")
    if jitter_cnt:
        pen = round(min(2.5, jitter_cnt * 0.5), 1)
        a3 -= pen
        a3_ded.append(f"左边缘轻微抖动 {jitter_cnt} 页 (-{pen:.1f})")
    eng_dims.append(
        {
            "id": "A3",
            "name": "对齐精度与零遮挡",
            "max": 8.0,
            "score": round(max(0.0, a3), 1),
            "criteria": "零 TextOverlap / LineTextOverlap；零同列 2–5px EdgeJitter 边缘抖动",
            "basis": "；".join(a3_ded) or "0 重叠、0 边缘抖动",
        }
    )

    # A4: Font Floor & Bullet Safety (7)
    a4 = 7.0
    a4_ded: list[str] = []
    small_body_pages = sum(1 for p in page_infos if p["minBodyFont"] < 10.0)
    if small_body_pages:
        pen = round(min(4.0, (small_body_pages / n_pages) * 5.0), 1)
        a4 -= pen
        a4_ded.append(f"{small_body_pages}/{n_pages} 页正文 <10pt (-{pen:.1f})")
    if total_bullet_risks:
        pen = round(min(3.0, total_bullet_risks * 1.2), 1)
        a4 -= pen
        a4_ded.append(f"{total_bullet_risks} 页 • 中英混排抖动风险 (-{pen:.1f})")
    eng_dims.append(
        {
            "id": "A4",
            "name": "字号底线与符号安全",
            "max": 7.0,
            "score": round(max(0.0, a4), 1),
            "criteria": "内容区长正文(≥16字) ≥10pt（排除页眉/注脚）；无单框 • 混排中英文首字",
            "basis": "；".join(a4_ded) or "全部正文 ≥10pt，无圆点混排风险",
        }
    )

    # A5: Contrast, Deduplication, Copy Purity & Notes (7)
    a5 = 7.0
    a5_ded: list[str] = []
    if contrast_warns:
        pen = round(min(2.5, (contrast_warns / n_pages) * 2.5), 1)
        a5 -= pen
        a5_ded.append(f"对比度偏紧 {contrast_warns} 处 (-{pen:.1f})")
    if dup_image_excess:
        pen = round(min(2.0, dup_image_excess * 0.8), 1)
        a5 -= pen
        a5_ded.append(f"正文配图跨页复读 {dup_image_excess} 次 (-{pen:.1f})")
    if total_buzzwords:
        pen = round(min(2.0, total_buzzwords * 1.0), 1)
        a5 -= pen
        a5_ded.append(f"AI 套话 {total_buzzwords} 处 (-{pen:.1f})")
    notes_ratio = notes_present / n_pages
    if notes_ratio < 0.8:
        pen = round((1.0 - notes_ratio) * 1.0, 1)
        a5 -= pen
        a5_ded.append(f"讲稿覆盖 {notes_present}/{n_pages} (-{pen:.1f})")
    eng_dims.append(
        {
            "id": "A5",
            "name": "对比度、去重与基础规范",
            "max": 7.0,
            "score": round(max(0.0, a5), 1),
            "criteria": "像素对比度 0 警；正文图零跨页复读（排除页眉 LOGO）；零 AI 套话；讲稿覆盖",
            "basis": "；".join(a5_ded) or f"0 对比度告警、0 复读图、0 套话，讲稿 {notes_present}/{n_pages}",
        }
    )

    eng_total = round(sum(d["score"] for d in eng_dims), 1)

    # --- Per-Slide Engineering Hygiene Scores (each 0..40) ---
    slide_scores: list[dict[str, Any]] = []
    for pinfo in page_infos:
        rel = pinfo["rel"]
        ps = 40.0
        pnotes: list[str] = []

        p_issues = issues_by_page.get(rel) or []
        p_errs = sum(1 for i in p_issues if i.get("level") == "error")
        p_contrast = sum(1 for i in p_issues if i.get("code") == "LowTextContrast")
        p_sugs = sugs_by_page.get(rel) or []
        p_overlap = sum(1 for s in p_sugs if s.get("code") in ("TextOverlap", "LineTextOverlap"))
        p_jitter = sum(1 for s in p_sugs if s.get("code") == "EdgeJitter")

        if p_errs:
            pen = min(12.0, p_errs * 6.0)
            ps -= pen
            pnotes.append(f"校验错误×{p_errs}(-{pen:.0f})")
        if pinfo["severeContrast"]:
            pen = min(10.0, pinfo["severeContrast"] * 5.0)
            ps -= pen
            pnotes.append(f"严重低对比×{pinfo['severeContrast']}(-{pen:.0f})")
        elif p_contrast:
            pen = min(3.0, p_contrast * 1.5)
            ps -= pen
            pnotes.append(f"对比度偏紧×{p_contrast}(-{pen:.1f})")
        if p_overlap:
            pen = min(10.0, p_overlap * 5.0)
            ps -= pen
            pnotes.append(f"重叠×{p_overlap}(-{pen:.0f})")
        if p_jitter:
            ps -= 1.5
            pnotes.append("边缘抖动(-1.5)")
        if pinfo["isDeadImage"]:
            ps -= 16.0
            pnotes.append("疑似死图(-16)")
        if pinfo["outOfMargin"]:
            pen = min(4.0, pinfo["outOfMargin"] * 1.5)
            ps -= pen
            pnotes.append(f"越界×{pinfo['outOfMargin']}(-{pen:.1f})")
        if pinfo["hollowCards"]:
            pen = min(3.0, pinfo["hollowCards"] * 1.5)
            ps -= pen
            pnotes.append(f"卡内空洞×{pinfo['hollowCards']}(-{pen:.1f})")
        if pinfo["bulletRisk"]:
            ps -= 2.5
            pnotes.append("圆点混排(-2.5)")
        if pinfo["buzzwords"]:
            pen = min(4.0, len(pinfo["buzzwords"]) * 2.0)
            ps -= pen
            pnotes.append(f"AI套话(-{pen:.0f})")
        if pinfo["minBodyFont"] < 10.0:
            ps -= 3.0
            pnotes.append(f"正文偏小 {pinfo['minBodyFont']:.1f}pt(-3)")
        p_dups = [im for im in pinfo["contentImages"] if dup_images.get(im, 0) > 1]
        if p_dups:
            ps -= 2.0
            pnotes.append("复用正文图(-2)")
        if not pinfo["hasNotes"]:
            ps -= 1.0
            pnotes.append("无备注(-1)")

        ps = round(max(0.0, ps), 1)
        slide_scores.append(
            {
                "page": f"P{pinfo['index']:02d}",
                "rel": rel,
                "pageType": pinfo["pageType"],
                "whitespace": round(pinfo["whitespace"] * 100.0, 1),
                "engScore": ps,
                "notes": "；".join(pnotes) or "0 扣分 ✅",
            }
        )

    avg_slide_eng = round(sum(s["engScore"] for s in slide_scores) / max(1, len(slide_scores)), 1)

    # --- Tier B (60 pts) & Final 100-pt Merge (only when visual scores provided!) ---
    vis_dims: list[dict[str, Any]] = []
    vis_total: float | None = None
    final_total: float | None = None
    overall_grade: str | None = None
    verdict: str

    if visual_scores:
        for meta in VISUAL_DIMENSIONS:
            sc = visual_scores[meta["id"]]
            vis_dims.append({**meta, "score": sc})
        vis_total = round(sum(d["score"] for d in vis_dims), 1)
        final_total = round(eng_total + vis_total, 1)
        overall_grade, verdict = _overall_grade(final_total, has_blocker=bool(blockers))
    else:
        for meta in VISUAL_DIMENSIONS:
            vis_dims.append({**meta, "score": None})
        verdict = f"仅完成 A 档机审（{_eng_status(eng_total, bool(blockers))}）；待 B 档看图盲评后合算 100 分总评"

    return {
        "title": title,
        "manifest": display_source or str(manifest_path),
        "sourceType": "pptx" if is_imported_pptx else "pptd",
        "density": density,
        "pages": len(slide_scores),
        "engScore": eng_total,
        "engMax": 40.0,
        "avgSlideEngScore": avg_slide_eng,
        "visualScore": vis_total,
        "visualMax": 60.0,
        "totalScore": final_total,
        "grade": overall_grade,
        "verdict": verdict,
        "blockers": blockers,
        "engineeringDimensions": eng_dims,
        "visualDimensions": vis_dims,
        "slides": slide_scores,
        "summary": {
            "errors": err_cnt,
            "warnings": warn_cnt,
            "avgWhitespacePct": round(avg_ws * 100.0, 1),
            "darkFocalPages": dark_pages,
            "notesCoverage": f"{notes_present}/{n_pages}",
        },
    }


def format_markdown_report(result: dict[str, Any], *, include_rubric: bool = True) -> str:
    """Render the transparent 40+60 scoring report with full criteria & deduction tables."""
    s = result["summary"]
    lines: list[str] = [
        f"# PPT 质量评分报告：{result['title']}",
        "",
        "> **评分依据**：公开细则见 `skills/open-ppt/reference/scoring-rubric.md`（**A 档工程卫生 40 分机审 + B 档视觉审美 60 分看图盲评 = 100 分**；纯机审绝不越权发 100 分总评或 S/A 等级）。",
        "",
    ]
    if result["totalScore"] is not None:
        lines.append(
            f"- **最终总评（A+B）**：**{result['totalScore']:.1f} / 100**（等级：**{result['grade']}** — {result['verdict']}）"
        )
        lines.append(
            f"- **双轨拆解**：A 档工程卫生 `{result['engScore']:.1f} / 40` ＋ B 档视觉审美 `{result['visualScore']:.1f} / 60`"
        )
    else:
        lines.append(
            f"- **A 档工程卫生分（自动机审）**：**{result['engScore']:.1f} / 40**（逐页工程均分 `{result['avgSlideEngScore']:.1f} / 40`）"
        )
        lines.append(f"- **最终 100 分总评**：**待 B 档看图盲评合算**（{result['verdict']}）")

    lines.append(
        f"- **基础体检**：共 `{result['pages']}` 页（`{result['sourceType']}`，`{result['density']}` 档） · `errors={s['errors']}` · 平均留白 `{s['avgWhitespacePct']}%` · 深色页 `{s['darkFocalPages']}` 页 · 讲稿 `{s['notesCoverage']}`"
    )
    if result["blockers"]:
        lines.append(f"- **P0 一票否决项（阻断）**：{'；'.join(result['blockers'])}")
    else:
        lines.append("- **P0 一票否决项**：无触发 ✅")

    lines.extend(
        [
            "",
            "## 一、A 档：工程卫生分项表（满分 40 分 · 自动机审）",
            "",
            "| 编号 | 评分维度 | 具体检查项（评分依据） | 满分 | 得分 | 实测结果与扣分明细 |",
            "| :---: | :--- | :--- | :---: | :---: | :--- |",
        ]
    )
    for d in result["engineeringDimensions"]:
        lines.append(
            f"| {d['id']} | {d['name']} | {d['criteria']} | {d['max']:.0f} | **{d['score']:.1f}** | {d['basis']} |"
        )
    lines.append(
        f"| **A 合计** | **工程卫生总分** | — | **40** | **{result['engScore']:.1f}** | 占最终总评 40% |"
    )

    if include_rubric or result["visualScore"] is not None:
        lines.extend(
            [
                "",
                "## 二、B 档：视觉审美与复杂排版表（满分 60 分 · 必须看渲染图盲评）",
                "",
                "| 编号 | 评分维度 | 具体检查项（评分依据） | 满分 | 得分 |",
                "| :---: | :--- | :--- | :---: | :---: |",
            ]
        )
        for vd in result["visualDimensions"]:
            sc_txt = f"**{vd['score']:.1f}**" if vd["score"] is not None else "_待看图打分_"
            lines.append(f"| {vd['id']} | {vd['name']} | {vd['criteria']} | {vd['max']:.0f} | {sc_txt} |")
        vis_tot_txt = f"**{result['visualScore']:.1f}**" if result["visualScore"] is not None else "_待合算_"
        lines.append(f"| **B 合计** | **视觉审美总分** | — | **60** | {vis_tot_txt} |")

    lines.extend(
        [
            "",
            "## 三、逐页工程卫生评分表（每页满分 40 分）",
            "",
            "| 页码 | 页面文件 | 页型 | 并集留白 | 工程分 (/40) | 实测扣分依据 |",
            "| :---: | :--- | :---: | :---: | :---: | :--- |",
        ]
    )
    for sl in result["slides"]:
        lines.append(
            f"| {sl['page']} | `{sl['rel']}` | {sl['pageType']} | {sl['whitespace']:.1f}% | **{sl['engScore']:.1f}** | {sl['notes']} |"
        )
    lines.append(
        f"| **均值** | **全稿 {result['pages']} 页平均** | — | {s['avgWhitespacePct']:.1f}% | **{result['avgSlideEngScore']:.1f}** | A 档总计 `{result['engScore']:.1f} / 40` |"
    )

    return "\n".join(lines) + "\n"

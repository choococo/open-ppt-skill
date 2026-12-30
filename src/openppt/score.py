"""Pure-Python 32-item PPTD v2 & PPTX scoring engine (20 Auto / 45 pts + 12 Visual / 55 pts = 100).

- 6 Dimensions · 32 Atomic Checks + 4 P0 Blockers + Advisory section:
  - D1–D4 (A1.1..A4.6): 20 deterministic Auto checks (45 pts) — universal across PPTD & external PPTX.
  - D5–D6 (V5.1..V6.6): 12 multimodal Visual checks (55 pts) — scored from rendered slide images.
  - Advisory: PPTD-specific tips ($token purity, speaker notes coverage, takeaway bar ratio)
    that do NOT unfairly penalize external .pptx decks.
- Auto-Only mode outputs XX/45 + Provisional grade capped at B (never auto-awards A/S without visual review).
- Full Visual mode (`--visual V5.1=...,...` or JSON file) computes the certified 100-pt score & S/A/B/C/D grade.
"""

from __future__ import annotations

import json
import re
import tempfile
from collections import Counter
from pathlib import Path
from typing import Any

import yaml
from PIL import Image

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

CODE_FONTS = {"menlo", "consolas", "monaco", "courier new", "courier", "jetbrains mono", "fira code", "sf mono"}

VISUAL_CHECKS: tuple[dict[str, Any], ...] = (
    {"id": "V5.1", "dim": "D5", "name": "3 秒眯眼唯一主焦点与视觉张力", "max": 6.0, "criteria": "离屏 2 米 3 秒锁定主焦点且具商业视觉冲击力（工整偏素封顶 4.2）"},
    {"id": "V5.2", "dim": "D5", "name": "色彩层级（1 主焦 + N 退让）", "max": 5.0, "criteria": "明度对比克制高级、多阶表面层次丰富，无彩虹爆色"},
    {"id": "V5.3", "dim": "D5", "name": "配图业务强相关与素材丰富度", "max": 5.0, "criteria": "丰富业务实景/硬件/大屏/真实案例图，无无关图库占位照"},
    {"id": "V5.4", "dim": "D5", "name": "截图清晰度与零腰斩截字", "max": 5.0, "criteria": "截图锐利可读，无文字/卡片腰斩、无残缺标点、无蚂蚁字"},
    {"id": "V5.5", "dim": "D5", "name": "图注亲密性与画布融合", "max": 4.0, "criteria": "图注紧贴所属图片，底图/大屏与画布自然融合无生硬硬边"},
    {"id": "V5.6", "dim": "D5", "name": "复杂排版与架构/流程有向层次", "max": 5.0, "criteria": "多区域复杂图文混排、流向层次高级（常规基础排布封顶 3.5）"},
    {"id": "V6.1", "dim": "D6", "name": "Action Title 结论力", "max": 4.0, "criteria": "标题即精准判断句，而非“背景介绍/产品功能”类空洞名词"},
    {"id": "V6.2", "dim": "D6", "name": "跨页构图多样度与排版丰富度", "max": 4.0, "criteria": "多样复杂构图（全景/多图拼贴/流程/对照/实证），不重复套模板"},
    {"id": "V6.3", "dim": "D6", "name": "防追问数据对照与零表图复读", "max": 5.0, "criteria": "数据页给同比/ROI/目标参数对照，同页无图表+3行表 100% 重复"},
    {"id": "V6.4", "dim": "D6", "name": "专业表格与克制配色图表", "max": 4.0, "criteria": "去竖线专业表格、克制配色图表、信息密度扎实"},
    {"id": "V6.5", "dim": "D6", "name": "品牌视觉一致性", "max": 2.0, "criteria": "全套字体、圆角、色板、页眉页脚规范统一，具备品牌辨识度"},
    {"id": "V6.6", "dim": "D6", "name": "内容全面度、业务深度与逻辑闭环", "max": 6.0, "criteria": "方案/架构/实证/案例/落地完整全面（概览型浅稿封顶 4.2），数据零篡改"},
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
        return "B", "可用进阶级（结构合格，工程或视觉仍有提升空间）"
    return "C", "明显 AI 味（模板化或排版问题突出，不建议直接演示）"


def _provisional_grade(auto_score: float, has_blocker: bool = False) -> tuple[str, str]:
    """Auto-Only provisional grade (hard-capped at B; A/S requires Visual confirmation)."""
    if has_blocker or auto_score < 25.0:
        return "D (暂定)", "工程卫生未过线或触发 P0 红线"
    pct = auto_score / 45.0
    if pct >= 0.72:
        return "B (暂定封顶)", "工程机审达标，待视觉盲评解锁 A / S 正式等级"
    return "C (暂定)", "工程卫生存在多项扣分，建议先修再视觉评审"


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


def _char_overlap_ratio(a: str, b: str) -> float:
    sa = {ch for ch in re.sub(r"\s+|[，。！？、：；,.!?:;“”\"'（）()·\-]", "", a)}
    sb = {ch for ch in re.sub(r"\s+|[，。！？、：；,.!?:;“”\"'（）()·\-]", "", b)}
    if len(sa) < 6 or len(sb) < 6:
        return 0.0
    return len(sa & sb) / min(len(sa), len(sb))


def parse_visual_scores(spec: str | dict[str, float] | None) -> dict[str, float] | None:
    """Parse `--visual V5.1=5,V5.2=4.5,...` (12 atomic checks) or JSON file/dict."""
    if not spec:
        return None
    raw: dict[str, float] = {}
    if isinstance(spec, dict):
        for k, v in spec.items():
            raw[str(k).strip().upper()] = float(v)
    else:
        s = str(spec).strip()
        if s.endswith(".json") and Path(s).is_file():
            data = json.loads(Path(s).read_text(encoding="utf-8"))
            for k, v in data.items():
                raw[str(k).strip().upper()] = float(v)
        else:
            for part in s.split(","):
                part = part.strip()
                if not part or "=" not in part:
                    continue
                k, v = part.split("=", 1)
                raw[k.strip().upper()] = float(v.strip())
    if not raw:
        return None
    validated: dict[str, float] = {}
    for meta in VISUAL_CHECKS:
        cid = meta["id"]
        if cid not in raw:
            raise ValueError(f"Missing visual check '{cid}' (expected all 12 items V5.1..V6.6)")
        val = raw[cid]
        if val < 0 or val > meta["max"]:
            raise ValueError(f"Visual score for {cid} must be within 0..{meta['max']} (got {val})")
        validated[cid] = round(val, 1)
    return validated


def score_deck(
    src: str | Path,
    *,
    density: str = "executive",
    visual_scores: str | dict[str, float] | None = None,
) -> dict[str, Any]:
    """Score a PPTD v2 project OR an external `.pptx` file directly under the 32-item rubric."""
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
    primary_fonts: set[str] = set()
    page_infos: list[dict[str, Any]] = []
    dark_pages = 0
    takeaway_pages = 0
    total_hardcoded_colors = 0
    total_buzzwords = 0
    total_title_takeaway_dups = 0
    total_bullet_risks = 0
    total_hollow_cards = 0
    total_empty_sky = 0
    total_fake_table_pages = 0
    total_centered_body_pages = 0
    total_stretched_images = 0
    chrome_violations = 0
    dead_image_pages = 0
    notes_present = 0
    severe_contrast_issues = 0
    card_wall_flags: list[str] = []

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
        small_grid_rects: list[tuple[float, float, float, float]] = []
        has_native_table = False
        has_connector_lines = False
        has_takeaway = False
        takeaway_text = ""
        title_text = ""
        hardcoded_on_page = 0
        buzz_hits: list[str] = []
        bullet_risk = False
        body_fonts: list[float] = []
        max_font = 0.0
        out_of_margin = 0
        centered_body = False
        stretched_imgs = 0
        n_content_cards = 0
        content_top_ys: list[float] = []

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
                if y >= 92 and y < H - 55:
                    content_top_ys.append(y)

            if not is_full_bg and et in ("text", "table", "chart") and y < H - 46:
                if x < 28 or (x + w) > (W - 28):
                    out_of_margin += 1

            if et != "image":
                hardcoded_on_page += _collect_hardcoded_colors(el)

            if et == "table":
                has_native_table = True
            elif et == "line":
                has_connector_lines = True

            if et == "shape" and not is_full_bg:
                shapes.append((str(el.get("elementId") or ""), x, y, w, h))
                if y >= H - 96 and h <= 46 and w >= W * 0.80:
                    has_takeaway = True
                if 30 <= w <= 260 and 18 <= h <= 44 and y >= 95:
                    small_grid_rects.append((x, y, w, h))
                if w >= 120 and h >= 80 and y >= 90:
                    n_content_cards += 1

            elif et == "image":
                c = el.get("content") or {}
                src_img = str(c.get("src") or el.get("src") or "")
                fit_raw = c.get("fit") if c.get("fit") is not None else el.get("fit")
                if isinstance(fit_raw, dict):
                    fit_mode = str(fit_raw.get("mode") or "").lower()
                else:
                    fit_mode = str(fit_raw or "").lower()
                images.append((str(el.get("elementId") or ""), x, y, w, h, src_img))
                is_logo_or_chrome = (max(w, h) <= 135) or (y + h <= 92) or (y >= H - 62)
                if src_img and not src_img.endswith(".svg") and not is_full_bg and not is_logo_or_chrome:
                    content_image_usage[src_img] += 1
                    content_images.append(src_img)
                # Symmetric aspect-ratio stretch check for BOTH pptd & pptx (fit dict/str already parsed above)
                if src_img and not src_img.endswith(".svg") and fit_mode not in ("contain", "cover") and w > 40 and h > 40:
                    img_path = (root / src_img).resolve()
                    if img_path.is_file():
                        try:
                            with Image.open(img_path) as im:
                                iw, ih = im.size
                            if iw > 0 and ih > 0:
                                nat_r = iw / ih
                                box_r = w / h
                                dist = max(nat_r / box_r, box_r / nat_r)
                                if dist > 1.38:
                                    stretched_imgs += 1
                        except OSError:
                            pass

            elif et == "text":
                c = el.get("content") or {}
                txt = str(c.get("text") or "")
                fs = float(c.get("fontSize") or 12.0)
                lh = float(c.get("lineHeight") or 1.35)
                role = str(el.get("role") or "")
                align = c.get("align") or ["left", "top"]
                h_align = str(align[0]).lower() if isinstance(align, list) and align else "left"
                ff = c.get("fontFamily")
                if isinstance(ff, dict):
                    for fk in ("ea", "latin"):
                        fv = str(ff.get(fk) or "").strip()
                        if fv and fv.lower() not in CODE_FONTS:
                            primary_fonts.add(fv)
                elif isinstance(ff, str) and ff.strip() and ff.strip().lower() not in CODE_FONTS:
                    primary_fonts.add(ff.strip())

                max_font = max(max_font, fs)
                if (role == "title" or fs >= 20.0 or (fs >= 18.0 and y <= 145)) and len(txt.strip()) >= 3 and not title_text:
                    title_text = txt.strip()
                if y >= H - 96 and h <= 46 and w >= W * 0.65:
                    takeaway_text = txt.strip()
                in_content_zone = 82.0 <= y <= (H - 54.0)
                if role not in ("note", "label", "title") and in_content_zone and len(txt.strip()) >= 16:
                    body_fonts.append(fs)
                    # True multiline check using box height >= fontSize*lineHeight*1.9 (never misflags single-line h=16-24px bars)
                    line_slots = h / max(1.0, fs * lh)
                    explicit_lines = len([ln for ln in txt.strip().split("\n") if ln.strip()])
                    is_multiline_para = (explicit_lines >= 2) or (line_slots >= 1.9 and len(txt.strip()) >= 40)
                    if ptype == "content" and h_align == "center" and is_multiline_para and w >= 320:
                        centered_body = True
                if _has_mixed_bullet_risk(txt):
                    bullet_risk = True
                for bw in AI_BUZZWORDS:
                    if bw in txt:
                        buzz_hits.append(bw)
                est_h = _estimate_text_height(txt, w, fs, lh)
                texts.append((str(el.get("elementId") or ""), x, y, w, h, fs, est_h, txt))

        if has_takeaway:
            takeaway_pages += 1

        # Fake table detection: dense >=3x3 uniform-cell grid with no native table & no connector lines
        is_fake_table = False
        if (not has_native_table) and (not has_connector_lines) and len(small_grid_rects) >= 9:
            row_ys = sorted({round(ry / 10) for _, ry, _, _ in small_grid_rects})
            col_xs = sorted({round(rx / 15) for rx, _, _, _ in small_grid_rects})
            ws = [rw for _, _, rw, _ in small_grid_rects]
            hs = [rh for _, _, _, rh in small_grid_rects]
            uniform_h = (max(hs) - min(hs)) <= 6.0
            uniform_w = (max(ws) - min(ws)) <= 40.0
            if len(row_ys) >= 3 and len(col_xs) >= 3 and uniform_h and uniform_w and len(small_grid_rects) >= len(row_ys) * len(col_xs) * 0.75:
                is_fake_table = True
        if is_fake_table:
            total_fake_table_pages += 1

        # Page Chrome compliance
        chrome_bad = (ptype == "cover" and has_takeaway) or (ptype == "content" and not title_text)
        if chrome_bad:
            chrome_violations += 1

        # Title vs bottom takeaway near-duplicate check
        title_takeaway_dup = bool(title_text and takeaway_text and _char_overlap_ratio(title_text, takeaway_text) >= 0.68)
        if title_takeaway_dup:
            total_title_takeaway_dups += 1

        # Empty sky check (>90px gap below header line y=86 on content slides)
        empty_sky = ptype == "content" and bool(content_top_ys) and (min(content_top_ys) - 86.0 > 90.0)
        if empty_sky:
            total_empty_sky += 1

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

        median_body = sorted(body_fonts)[len(body_fonts) // 2] if body_fonts else 12.0
        min_body = min(body_fonts) if body_fonts else 12.0
        hier_ratio = max_font / max(8.0, median_body)
        card_wall_flags.append(f"cards:{min(4, n_content_cards)}|img:{int(bool(content_images))}|tbl:{int(has_native_table)}")

        total_hardcoded_colors += hardcoded_on_page
        total_buzzwords += len(buzz_hits)
        total_bullet_risks += int(bullet_risk)
        total_hollow_cards += hollow_cards
        total_centered_body_pages += int(centered_body)
        total_stretched_images += stretched_imgs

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
                "titleTakeawayDup": title_takeaway_dup,
                "bulletRisk": bullet_risk,
                "hollowCards": hollow_cards,
                "emptySky": empty_sky,
                "minBodyFont": min_body,
                "hierRatio": hier_ratio,
                "centeredBody": centered_body,
                "stretchedImgs": stretched_imgs,
                "isFakeTable": is_fake_table,
                "chromeBad": chrome_bad,
                "isDeadImage": is_dead_image,
                "contentImages": content_images,
                "severeContrast": p_contrast_severe,
            }
        )

    n_pages = max(1, len(page_infos))
    dup_images = {k: v for k, v in content_image_usage.items() if v > 1}
    dup_image_excess = sum(v - 1 for v in dup_images.values())

    # Count max consecutive isomorphic multi-card pages (same layout signature with >=3 cards)
    max_consec_cards = 0
    cur_consec = 0
    prev_sig = ""
    for sig in card_wall_flags:
        is_multi = sig.startswith(("cards:3", "cards:4"))
        if is_multi and sig == prev_sig:
            cur_consec += 1
        elif is_multi:
            cur_consec = 1
        else:
            cur_consec = 0
        prev_sig = sig
        max_consec_cards = max(max_consec_cards, cur_consec)

    err_cnt = int(val_report.get("errors") or 0)
    warn_cnt = int(val_report.get("warnings") or 0)
    # Deduplicate LowTextContrast by (fg_hex, ratio_bucket) so one template footer color isn't penalized 19x
    contrast_sigs: set[str] = set()
    contrast_raw_cnt = 0
    for iss in issues:
        if iss.get("code") == "LowTextContrast":
            contrast_raw_cnt += 1
            msg = str(iss.get("message") or "")
            m_hex = re.search(r"#[0-9A-Fa-f]{6}", msg)
            m_rat = re.search(r"\((\d+\.\d+):1\)", msg)
            contrast_sigs.add(f"{m_hex.group(0) if m_hex else 'unk'}@{m_rat.group(1) if m_rat else '0'}")
    contrast_unique = len(contrast_sigs)
    overlap_cnt = sum(1 for s in suggestions if s.get("code") in ("TextOverlap", "LineTextOverlap"))
    jitter_cnt = sum(1 for s in suggestions if s.get("code") == "EdgeJitter")
    boxed_ratio = float(design_audit.get("boxedCardPageRatio") or 0.0)
    avg_ws = sum(p["whitespace"] for p in page_infos) / n_pages
    margin_hits = sum(p["outOfMargin"] for p in page_infos)

    # --- 4 P0 Blockers ---
    blockers: list[str] = []
    if dead_image_pages > 0:
        blockers.append(f"P0-2 整页死图：{dead_image_pages} 页内容页疑似整页静态图")
    if err_cnt > 0 or overlap_cnt > 0:
        blockers.append(f"P0-3 结构错误或严重遮挡：errors={err_cnt}, overlaps={overlap_cnt}")
    if severe_contrast_issues > 0:
        blockers.append(f"P0-4 严重低对比度：{severe_contrast_issues} 处 <2.8:1 不可读文字")

    # --- 20 Atomic Auto Checks (D1..D4 = 45.0 pts; round to 0.1 so displayed column sums exactly!) ---
    def _chk(cid: str, dim: str, name: str, max_pt: float, pen: float, basis: str) -> dict[str, Any]:
        sc = round(max(0.0, max_pt - pen), 1)
        status = "PASS" if sc >= max_pt - 1e-6 else ("PARTIAL" if sc >= max_pt * 0.5 else "FAIL")
        return {"id": cid, "dim": dim, "name": name, "max": max_pt, "score": sc, "status": status, "basis": basis}

    auto_checks: list[dict[str, Any]] = []

    # D1: Structure & Native Engineering (10.0)
    auto_checks.append(_chk("A1.1", "D1", "Schema / 路径 / 图标合规", 3.0, min(3.0, err_cnt * 1.5), f"errors={err_cnt}" if err_cnt else "0 错误"))
    auto_checks.append(_chk("A1.2", "D1", "非死图原生可编辑", 3.0, min(3.0, dead_image_pages * 2.0), f"疑似死图 {dead_image_pages} 页" if dead_image_pages else "100% 原生可编辑"))
    auto_checks.append(_chk("A1.3", "D1", "真表格/真图表（反形状拼假表）", 2.5, min(2.5, total_fake_table_pages * 1.2), f"疑似假表 {total_fake_table_pages} 页" if total_fake_table_pages else "无形状拼假表"))
    n_fonts = len(primary_fonts)
    auto_checks.append(_chk("A1.4", "D1", "全稿字体族克制（≤2 种）", 1.5, min(1.5, max(0, n_fonts - 2) * 0.5), f"使用 {n_fonts} 种主字体（{', '.join(sorted(primary_fonts)[:3])}）"))

    # D2: Layout Safety & Space (12.0) — rate-normalized by page count so 28p decks aren't penalized 2.5x harder
    auto_checks.append(_chk("A2.1", "D2", "左右安全边距（≥28px）", 2.5, min(2.5, (margin_hits / n_pages) * 2.5), f"越界 {margin_hits} 处" if margin_hits else "全部在安全区内"))
    ws_lo, ws_hi = (0.32, 0.60) if density == "presentation" else (0.20, 0.52)
    ws_pen = min(2.5, (ws_lo - avg_ws) * 20.0) if avg_ws < ws_lo else (min(1.5, (avg_ws - ws_hi) * 12.0) if avg_ws > ws_hi else 0.0)
    auto_checks.append(_chk("A2.2", "D2", f"分档并集留白率（{ws_lo * 100:.0f}–{ws_hi * 100:.0f}%）", 2.5, ws_pen, f"实测平均留白 {avg_ws * 100:.1f}%"))
    void_hits = total_hollow_cards + total_empty_sky
    auto_checks.append(_chk("A2.3", "D2", "无卡内空洞与上半区空天", 2.0, min(2.0, (void_hits / n_pages) * 2.5), f"空洞 {total_hollow_cards} 处 / 空天 {total_empty_sky} 页" if void_hits else "纵深空间均衡"))
    auto_checks.append(_chk("A2.4", "D2", "文本与线条零重叠", 3.0, min(3.0, overlap_cnt * 1.5), f"重叠 {overlap_cnt} 处" if overlap_cnt else "0 重叠"))
    auto_checks.append(_chk("A2.5", "D2", "同列对齐精度（零 EdgeJitter）", 2.0, min(2.0, (jitter_cnt / n_pages) * 2.5), f"{jitter_cnt}/{n_pages} 页存在 2–5px 轻微抖动" if jitter_cnt else "对齐精准"))

    # D3: Typography Hierarchy & Ergonomics (11.0) — density-aware font floor (executive >=9.0pt, presentation >=10.5pt)
    font_floor = 10.5 if density == "presentation" else 9.0
    small_body_pages = sum(1 for p in page_infos if p["minBodyFont"] < font_floor)
    auto_checks.append(_chk("A3.1", "D3", f"分档正文字号底线（≥{font_floor:.1f}pt）", 3.0, min(3.0, (small_body_pages / n_pages) * 4.0), f"{small_body_pages}/{n_pages} 页正文 <{font_floor:.1f}pt" if small_body_pages else f"全部长正文 ≥{font_floor:.1f}pt"))
    content_pages = [p for p in page_infos if p["pageType"] == "content"]
    good_hier = sum(1 for p in content_pages if p["hierRatio"] >= 1.25)
    hier_rate = good_hier / max(1, len(content_pages))
    auto_checks.append(_chk("A3.2", "D3", "4 级字号阶梯比（≥1.25×）", 2.0, 0.0 if hier_rate >= 0.9 else min(2.0, (0.9 - hier_rate) * 5.0), f"{good_hier}/{max(1, len(content_pages))} 页达标"))
    auto_checks.append(_chk("A3.3", "D3", "正文与多行列表左对齐", 2.0, min(2.0, total_centered_body_pages * 0.5), f"{total_centered_body_pages} 页长正文居中" if total_centered_body_pages else "长正文均左对齐"))
    auto_checks.append(_chk("A3.4", "D3", "无 • 跨字库混排抖动", 1.5, min(1.5, total_bullet_risks * 0.75), f"{total_bullet_risks} 页存在 • 中英混排" if total_bullet_risks else "无混排风险"))
    auto_checks.append(_chk("A3.5", "D3", "像素对比度达标", 2.5, min(2.5, contrast_unique * 0.4), f"{contrast_unique} 组色阶对比度偏紧（去重前 {contrast_raw_cnt} 处）" if contrast_unique else "0 对比度告警"))

    # D4: Anti-Template & Media Hygiene (12.0)
    auto_checks.append(_chk("A4.1", "D4", "Page Chrome 页型外壳合规", 2.0, min(2.0, chrome_violations * 0.5), f"{chrome_violations} 页缺标题或封面外壳违规" if chrome_violations else "页型外壳规范"))
    if n_pages >= 6 and dark_pages == 0:
        pacing_pen, pacing_txt = 1.5, "全浅色无深浅呼吸节奏"
    elif n_pages >= 6 and dark_pages == n_pages:
        pacing_pen, pacing_txt = 0.5, f"全深色（{dark_pages}/{n_pages} 页，缺少浅色/亮色呼吸变化）"
    else:
        pacing_pen, pacing_txt = 0.0, f"含 {dark_pages}/{n_pages} 页深色页，明暗有节奏"
    auto_checks.append(_chk("A4.2", "D4", "深浅/焦点页节奏", 2.0, pacing_pen, pacing_txt))
    card_cap = 0.35 if density == "presentation" else 0.55
    card_pen = min(1.5, max(0.0, boxed_ratio - card_cap) * 5.0) + (1.0 if max_consec_cards >= 3 else 0.0)
    auto_checks.append(_chk("A4.3", "D4", "卡片占比与禁连页同构墙", 2.5, min(2.5, card_pen), f"卡片页 {boxed_ratio * 100:.0f}%，最长连续多卡 {max_consec_cards} 页"))
    auto_checks.append(_chk("A4.4", "D4", "图片原始纵横比零拉伸", 2.0, min(2.0, total_stretched_images * 0.5), f"{total_stretched_images} 张图片比例失真" if total_stretched_images else "全部图片比例正常"))
    auto_checks.append(_chk("A4.5", "D4", "正文配图零跨页复读", 1.5, min(1.5, (dup_image_excess / n_pages) * 3.0), f"正文配图复读 {dup_image_excess} 次" if dup_image_excess else "无正文配图复读"))
    copy_hits = total_buzzwords + total_title_takeaway_dups
    auto_checks.append(_chk("A4.6", "D4", "零 AI 套话与标题/底栏复读", 2.0, min(2.0, copy_hits * 0.6), f"AI套话 {total_buzzwords} 处 / 标题底栏复读 {total_title_takeaway_dups} 页" if copy_hits else "文案纯净无套话"))

    # Group D1..D4 dimension totals
    dim_meta = [
        ("D1", "结构与原生工程", 10.0, "Auto"),
        ("D2", "版面安全与空间", 12.0, "Auto"),
        ("D3", "排版层级与工效", 11.0, "Auto"),
        ("D4", "反模板与素材合规", 12.0, "Auto"),
    ]
    dim_summary: list[dict[str, Any]] = []
    for did, dname, dmax, dmode in dim_meta:
        dsc = round(sum(c["score"] for c in auto_checks if c["dim"] == did), 1)
        dim_summary.append({"id": did, "name": dname, "max": dmax, "score": dsc, "mode": dmode})

    auto_total = round(sum(c["score"] for c in auto_checks), 1)

    # --- Per-Slide Engineering Scores (each 0..45) ---
    slide_scores: list[dict[str, Any]] = []
    for pinfo in page_infos:
        rel = pinfo["rel"]
        ps = 45.0
        pnotes: list[str] = []
        p_issues = issues_by_page.get(rel) or []
        p_errs = sum(1 for i in p_issues if i.get("level") == "error")
        p_contrast = sum(1 for i in p_issues if i.get("code") == "LowTextContrast")
        p_sugs = sugs_by_page.get(rel) or []
        p_overlap = sum(1 for s in p_sugs if s.get("code") in ("TextOverlap", "LineTextOverlap"))
        p_jitter = sum(1 for s in p_sugs if s.get("code") == "EdgeJitter")

        if p_errs:
            ps -= min(12.0, p_errs * 6.0)
            pnotes.append(f"错误×{p_errs}")
        if pinfo["severeContrast"]:
            ps -= min(10.0, pinfo["severeContrast"] * 5.0)
            pnotes.append(f"严重低对比×{pinfo['severeContrast']}")
        elif p_contrast:
            ps -= min(3.0, p_contrast * 1.5)
            pnotes.append(f"对比度偏紧×{p_contrast}")
        if p_overlap:
            ps -= min(10.0, p_overlap * 5.0)
            pnotes.append(f"重叠×{p_overlap}")
        if p_jitter:
            ps -= 1.5
            pnotes.append("轻微抖动")
        if pinfo["isDeadImage"]:
            ps -= 18.0
            pnotes.append("疑似死图")
        if pinfo["isFakeTable"]:
            ps -= 4.0
            pnotes.append("疑似假表")
        if pinfo["outOfMargin"]:
            ps -= min(4.0, pinfo["outOfMargin"] * 1.5)
            pnotes.append(f"越界×{pinfo['outOfMargin']}")
        if pinfo["hollowCards"]:
            ps -= min(3.0, pinfo["hollowCards"] * 1.5)
            pnotes.append(f"卡内空洞×{pinfo['hollowCards']}")
        if pinfo["emptySky"]:
            ps -= 2.0
            pnotes.append("上半区空天")
        if pinfo["minBodyFont"] < font_floor:
            ps -= 3.0
            pnotes.append(f"正文偏小({pinfo['minBodyFont']:.1f}pt)")
        if pinfo["centeredBody"]:
            ps -= 2.0
            pnotes.append("长正文居中")
        if pinfo["bulletRisk"]:
            ps -= 2.5
            pnotes.append("•混排风险")
        if pinfo["stretchedImgs"]:
            ps -= min(4.0, pinfo["stretchedImgs"] * 2.0)
            pnotes.append(f"图片拉伸×{pinfo['stretchedImgs']}")
        if pinfo["buzzwords"]:
            ps -= min(4.0, len(pinfo["buzzwords"]) * 2.0)
            pnotes.append("AI套话")
        if pinfo["titleTakeawayDup"]:
            ps -= 2.0
            pnotes.append("标题底栏复读")
        p_dups = [im for im in pinfo["contentImages"] if dup_images.get(im, 0) > 1]
        if p_dups:
            ps -= 2.0
            pnotes.append("复用正文图")

        ps = round(max(0.0, ps), 1)
        slide_scores.append(
            {
                "page": f"P{pinfo['index']:02d}",
                "rel": rel,
                "pageType": pinfo["pageType"],
                "whitespace": round(pinfo["whitespace"] * 100.0, 1),
                "autoScore": ps,
                "notes": "；".join(pnotes) or "0 扣分 ✅",
            }
        )

    avg_slide_auto = round(sum(s["autoScore"] for s in slide_scores) / max(1, len(slide_scores)), 1)

    # --- 12 Atomic Visual Checks (D5..D6 = 55.0 pts) ---
    visual_items: list[dict[str, Any]] = []
    visual_total: float | None = None
    final_total: float | None = None

    if visual_scores:
        for meta in VISUAL_CHECKS:
            visual_items.append({**meta, "score": visual_scores[meta["id"]]})
        d5_sc = round(sum(v["score"] for v in visual_items if v["dim"] == "D5"), 1)
        d6_sc = round(sum(v["score"] for v in visual_items if v["dim"] == "D6"), 1)
        dim_summary.append({"id": "D5", "name": "视觉张力与图文融合", "max": 30.0, "score": d5_sc, "mode": "Visual"})
        dim_summary.append({"id": "D6", "name": "叙事说服与品牌质感", "max": 25.0, "score": d6_sc, "mode": "Visual"})
        visual_total = round(d5_sc + d6_sc, 1)
        final_total = round(auto_total + visual_total, 1)
        grade, verdict = _overall_grade(final_total, has_blocker=bool(blockers))
        is_certified = True
    else:
        for meta in VISUAL_CHECKS:
            visual_items.append({**meta, "score": None})
        dim_summary.append({"id": "D5", "name": "视觉张力与图文融合", "max": 30.0, "score": None, "mode": "Visual"})
        dim_summary.append({"id": "D6", "name": "叙事说服与品牌质感", "max": 25.0, "score": None, "mode": "Visual"})
        grade, verdict = _provisional_grade(auto_total, has_blocker=bool(blockers))
        is_certified = False

    # Advisory (PPTD-specific / non-blocking engineering recommendations, excluded from cross-tool 100 pts)
    advisories: list[str] = [
        f"演讲备注（notes）覆盖度：`{notes_present}/{n_pages}` 页",
        f"底部结论条占比：`{takeaway_pages}/{n_pages}` 页（建议 ≤ 30%）",
    ]
    if not is_imported_pptx:
        advisories.append(f"PPTD `$token` 主题纯度：检测到 `{total_hardcoded_colors}` 处硬编码色值（越少换肤越稳）")

    return {
        "title": title,
        "manifest": display_source or str(manifest_path),
        "sourceType": "pptx" if is_imported_pptx else "pptd",
        "density": density,
        "pages": len(slide_scores),
        "certified": is_certified,
        "autoScore": auto_total,
        "autoMax": 45.0,
        "avgSlideAutoScore": avg_slide_auto,
        "visualScore": visual_total,
        "visualMax": 55.0,
        "totalScore": final_total,
        "grade": grade,
        "verdict": verdict,
        "blockers": blockers,
        "dimensions": dim_summary,
        "autoChecks": auto_checks,
        "visualChecks": visual_items,
        "slides": slide_scores,
        "advisories": advisories,
        "summary": {
            "errors": err_cnt,
            "warnings": warn_cnt,
            "avgWhitespacePct": round(avg_ws * 100.0, 1),
            "darkFocalPages": dark_pages,
            "notesCoverage": f"{notes_present}/{n_pages}",
        },
    }


def format_markdown_report(
    result: dict[str, Any],
    *,
    include_rubric: bool = True,
    render_dir: str | None = None,
) -> str:
    """Render the full 6-dimension / 32-item Markdown score report."""
    s = result["summary"]
    lines: list[str] = [
        f"# PPT 质量评分报告：{result['title']}",
        "",
        "> **评分依据**：公开 32 条原子细则见 `skills/open-ppt/reference/scoring-rubric.md`（**D1–D4 机审 20 项 / 45 分 + D5–D6 视觉 12 项 / 55 分 = 100 分**）。",
        "",
    ]
    if result["certified"] and result["totalScore"] is not None:
        lines.append(
            f"- **最终认证总评**：**{result['totalScore']:.1f} / 100**（等级：**{result['grade']}** — {result['verdict']}）"
        )
        lines.append(
            f"- **双轨构成**：机审工程分 `{result['autoScore']:.1f} / 45`（{result['autoScore'] / 45 * 100:.0f}%） ＋ 视觉审美分 `{result['visualScore']:.1f} / 55`（{result['visualScore'] / 55 * 100:.0f}%）"
        )
    else:
        lines.append(
            f"- **机审工程分（20 项 Auto）**：**{result['autoScore']:.1f} / 45**（达成率 `{result['autoScore'] / 45 * 100:.0f}%`，逐页均分 `{result['avgSlideAutoScore']:.1f} / 45`）"
        )
        lines.append(f"- **当前状态**：**{result['grade']}** — {result['verdict']}")

    lines.append(
        f"- **基础体检**：共 `{result['pages']}` 页（`{result['sourceType']}`，`{result['density']}` 档） · `errors={s['errors']}` · 平均留白 `{s['avgWhitespacePct']}%` · 深色页 `{s['darkFocalPages']}` 页"
    )
    if render_dir:
        lines.append(f"- **渲染图目录**：`{render_dir}`")
    if result["blockers"]:
        lines.append(f"- **P0 一票否决项（阻断）**：{'；'.join(result['blockers'])}")
    else:
        lines.append("- **P0 一票否决项**：无触发 ✅")

    # Dimension summary table
    lines.extend(
        [
            "",
            "## 一、6 大维度总览表（45 Auto + 55 Visual = 100 分）",
            "",
            "| 维度 | 名称 | 评审方式 | 满分 | 得分 | 达成率 |",
            "| :---: | :--- | :---: | :---: | :---: | :---: |",
        ]
    )
    for d in result["dimensions"]:
        if d["score"] is not None:
            pct = f"{d['score'] / d['max'] * 100:.0f}%"
            sc_s = f"**{d['score']:.1f}**"
        else:
            pct = "待看图"
            sc_s = "_待看图_"
        lines.append(f"| {d['id']} | {d['name']} | {d['mode']} | {d['max']:.0f} | {sc_s} | {pct} |")
    if result["certified"] and result["totalScore"] is not None:
        lines.append(f"| **合计** | **最终认证总评** | **Auto+Visual** | **100** | **{result['totalScore']:.1f}** | **{result['totalScore']:.0f}%（{result['grade']}）** |")
    else:
        lines.append(f"| **阶段合计** | **机审工程分（待补 D5–D6）** | **Auto-Only** | **45** | **{result['autoScore']:.1f}** | **{result['autoScore'] / 45 * 100:.0f}%（{result['grade']}）** |")

    # 20 Auto atomic checks
    lines.extend(
        [
            "",
            "## 二、D1–D4 自动机审明细表（20 条原子检查项 · 满分 45 分）",
            "",
            "| ID | 维度 | 检查项 | 满分 | 得分 | 状态 | 实测依据与扣分明细 |",
            "| :---: | :---: | :--- | :---: | :---: | :---: | :--- |",
        ]
    )
    for c in result["autoChecks"]:
        lines.append(
            f"| `{c['id']}` | {c['dim']} | {c['name']} | {c['max']:.1f} | **{c['score']:.1f}** | {c['status']} | {c['basis']} |"
        )

    # 12 Visual atomic checks
    if include_rubric or result["visualScore"] is not None:
        lines.extend(
            [
                "",
                "## 三、D5–D6 视觉审美盲评表（12 条原子检查项 · 满分 55 分）",
                "",
                "| ID | 维度 | 检查项 | 评审依据 | 满分 | 得分 |",
                "| :---: | :---: | :--- | :--- | :---: | :---: |",
            ]
        )
        for v in result["visualChecks"]:
            sc_s = f"**{v['score']:.1f}**" if v["score"] is not None else "_待看图_"
            lines.append(f"| `{v['id']}` | {v['dim']} | {v['name']} | {v['criteria']} | {v['max']:.1f} | {sc_s} |")
        cap_thresholds = {"V5.1": 4.2, "V5.6": 3.5, "V6.2": 2.8, "V6.6": 4.2}
        over_cap = [
            f"{v['id']}={v['score']:.1f}>{cap_thresholds[v['id']]}"
            for v in result["visualChecks"]
            if v["id"] in cap_thresholds and v["score"] is not None and v["score"] > cap_thresholds[v["id"]]
        ]
        if over_cap:
            lines.append("")
            lines.append(f"> **70% 防注水核验提示**：{', '.join(over_cap)} 超出基础卡片/概览风 70% 封顶线，请确认稿件确具复杂多区域图文与完整业务闭环。")

    # Per-slide table
    lines.extend(
        [
            "",
            "## 四、逐页工程卫生评分表（每页满分 45 分）",
            "",
            "| 页码 | 页面文件 | 页型 | 并集留白 | 工程分 (/45) | 实测扣分点 |",
            "| :---: | :--- | :---: | :---: | :---: | :--- |",
        ]
    )
    for sl in result["slides"]:
        lines.append(
            f"| {sl['page']} | `{sl['rel']}` | {sl['pageType']} | {sl['whitespace']:.1f}% | **{sl['autoScore']:.1f}** | {sl['notes']} |"
        )
    lines.append(
        f"| **均值** | **全稿 {result['pages']} 页平均** | — | {s['avgWhitespacePct']:.1f}% | **{result['avgSlideAutoScore']:.1f}** | 机审汇总 `{result['autoScore']:.1f} / 45` |"
    )

    # Advisory section
    lines.extend(["", "## 五、工程附加建议（Advisory · 不计入跨工具 100 分）", ""])
    for adv in result["advisories"]:
        lines.append(f"- {adv}")

    return "\n".join(lines) + "\n"

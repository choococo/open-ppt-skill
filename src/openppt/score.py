"""OpenPPT Scoring Engine (v2.1): Pure Hygiene Gate + Auto-Verified Genre + 100-pt Evidence Dual-Judge.

Architecture:
- Layer 1 — Pure Hygiene Gate (20 atomic Auto checks, 45 internal pts -> 0..100% hygienePct):
  Hygiene is a PURE GATE (zero point deduction from quality), controlling grade eligibility only:
  - Hard deterministic P0 blockers ONLY: P0-2 (dead raster slide), P0-3 (schema errors / overlaps).
  - R0-1 (<2.8:1 sampled contrast) triggers a Mandatory Visual Review Gate (not a blind D blocker).
  - P0-1 (data/rule fidelity) explicitly reports `N/A` unless `--source-checked` is verified.
  - Gate Capping: >=85% PASS (no cap; S-grade also requires >=90% hygiene & no quality item <60%),
    70-84% WARN (grade capped at B), 50-69% WARN (grade capped at C), <50% or hard P0 -> BLOCK (D).
- Layer 2 — Quality Score (12 Visual/Content checks = 100 pts, strict 0.5-point step):
  - Genre-parameterized (`--genre auto | keynote | consulting | report`) with `infer_genre()`
    telemetry verification to detect self-reported genre/density gaming.
  - Supports single-judge (`--visual`) and dual-judge (`--visual-a` + `--visual-b`) with
    optional page-level evidence (`V5.1=8.5@P01:强主焦` or JSON `{score, evidence}`) and
    automatic >15% per-item divergence arbitration flags.
  - Without visual scores (Auto-Only), outputs Hygiene Gate + Provisional cap at B (never A/S).
"""

from __future__ import annotations

import json
import re
import statistics
import tempfile
from collections import Counter
from pathlib import Path
from typing import Any

import yaml
from PIL import Image

from openppt.engine import pptx2pptd, validate_pptd
from openppt.layout import SOLUTION_LAYOUT_REGISTRY

DEFAULT_AI_BUZZWORDS: tuple[str, ...] = (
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


def load_buzzwords(custom_path: str | Path | None = None) -> tuple[str, ...]:
    """Load AI buzzwords from external YAML config (with built-in fallback)."""
    cfg_path = Path(custom_path).expanduser().resolve() if custom_path else (Path(__file__).parent / "config" / "buzzwords.yaml")
    if not cfg_path.is_file():
        return DEFAULT_AI_BUZZWORDS
    data = yaml.safe_load(cfg_path.read_text(encoding="utf-8"))
    words: list[str] = []
    if isinstance(data, list):
        words.extend(str(w).strip() for w in data if str(w).strip())
    elif isinstance(data, dict):
        if isinstance(data.get("buzzwords"), list):
            words.extend(str(w).strip() for w in data["buzzwords"] if str(w).strip())
        cats = data.get("categories")
        if isinstance(cats, dict):
            for items in cats.values():
                if isinstance(items, list):
                    words.extend(str(w).strip() for w in items if str(w).strip())
    deduped = tuple(dict.fromkeys(words))
    return deduped or DEFAULT_AI_BUZZWORDS


AI_BUZZWORDS = load_buzzwords()

CODE_FONTS = {"menlo", "consolas", "monaco", "courier new", "courier", "jetbrains mono", "fira code", "sf mono"}

GENRE_PROFILES: dict[str, dict[str, Any]] = {
    "keynote": {
        "label": "发布会/演讲极简风 (keynote)",
        "ws_lo": 0.35,
        "ws_hi": 0.68,
        "font_floor": 12.0,
        "card_cap": 0.25,
        "takeaway_cap": 0.10,
        "max_textboxes": 18,
        "strictness": 3,
    },
    "teaching": {
        "label": "教学/培训课件 (teaching)",
        "ws_lo": 0.28,
        "ws_hi": 0.58,
        "font_floor": 11.0,
        "card_cap": 0.40,
        "takeaway_cap": 0.40,
        "max_textboxes": 35,
        "strictness": 2.5,
    },
    "consulting": {
        "label": "商业咨询/产品介绍 (consulting)",
        "ws_lo": 0.24,
        "ws_hi": 0.55,
        "font_floor": 10.5,
        "card_cap": 0.45,
        "takeaway_cap": 0.35,
        "max_textboxes": 35,
        "strictness": 2,
    },
    "report": {
        "label": "政企全案/高密方案书 (report)",
        "ws_lo": 0.18,
        "ws_hi": 0.48,
        "font_floor": 9.0,
        "card_cap": 0.55,
        "takeaway_cap": 0.80,
        "max_textboxes": 55,
        "strictness": 1,
    },
}

# v2 Track: 12 Visual & Content Quality Checks summing to 100.0 (D5 = 52, D6 = 48), strict 0.5 step
QUALITY_CHECKS_V2: tuple[dict[str, Any], ...] = (
    {"id": "V5.1", "dim": "D5", "name": "3 秒眯眼唯一主焦点与视觉张力", "max": 10.0, "fix": 0.75, "criteria": "离屏 2 米 3 秒锁定主焦点且具商业视觉冲击力（契合所选体裁）"},
    {"id": "V5.2", "dim": "D5", "name": "色彩层级与明暗节奏", "max": 9.0, "fix": 0.75, "criteria": "明度对比克制高级、1 主焦+N 退让层次清楚，无彩虹爆色"},
    {"id": "V5.3", "dim": "D5", "name": "配图业务契合度与素材质感", "max": 9.0, "fix": 0.85, "criteria": "配图与业务强相关、质感统一，零无关图库占位照"},
    {"id": "V5.4", "dim": "D5", "name": "截图清晰度与零腰斩截字", "max": 9.0, "fix": 0.95, "criteria": "截图锐利可读，无文字/卡片腰斩、无残缺标点、无蚂蚁字"},
    {"id": "V5.5", "dim": "D5", "name": "图注亲密性与画布融合度", "max": 7.0, "fix": 0.90, "criteria": "图注紧贴所属图片，底图/大屏与画布自然融合无生硬硬边"},
    {"id": "V5.6", "dim": "D5", "name": "复杂排版与架构/流程有向层次", "max": 8.0, "fix": 0.75, "criteria": "架构与流程具明确流向与层次，非无方向盒子墙"},
    {"id": "V6.1", "dim": "D6", "name": "Action Title 结论力", "max": 8.0, "fix": 0.95, "criteria": "标题即精准判断句，而非“背景介绍/产品功能”类空洞名词"},
    {"id": "V6.2", "dim": "D6", "name": "跨页构图多样度", "max": 8.0, "fix": 0.75, "criteria": "随阅读任务动态切换构图，不“同一张模板填 N 次”"},
    {"id": "V6.3", "dim": "D6", "name": "防追问数据对照与零表图复读", "max": 9.0, "fix": 0.85, "criteria": "数据页给同比/目标/ROI 对照，同页无图表+小表 100% 重复"},
    {"id": "V6.4", "dim": "D6", "name": "专业表格与克制配色图表", "max": 7.0, "fix": 0.85, "criteria": "去竖线专业表格、克制配色图表、信息清晰可读"},
    {"id": "V6.5", "dim": "D6", "name": "品牌视觉一致性", "max": 6.0, "fix": 0.70, "criteria": "全套字体、圆角、色板、页眉页脚规范统一，具备品牌辨识度"},
    {"id": "V6.6", "dim": "D6", "name": "体裁适配度、内容深度与逻辑闭环", "max": 10.0, "fix": 0.65, "criteria": "符合所选体裁定位，SCQA/MECE 自洽、图文一致、论据扎实"},
)

# v3 Track: Anti-inflation 11-item Quality Rubric (A Narrative 45 + B Visual 55 = 100.0, zero C-layer inflation)
QUALITY_CHECKS_V3: tuple[dict[str, Any], ...] = (
    {"id": "A1", "dim": "A·叙事", "name": "问题定义与开场张力", "max": 7.0, "fix": 0.75, "criteria": "前 3 页清晰交代受众为何现在关注该议题，建立开场钩子"},
    {"id": "A2", "dim": "A·叙事", "name": "跨页逻辑链与结构闭环", "max": 10.0, "fix": 0.65, "criteria": "连续 3 页前页结论自然构成后页前提，SCQA/MECE 自洽"},
    {"id": "A3", "dim": "A·叙事", "name": "Action Title 结论力", "max": 8.0, "fix": 0.95, "criteria": "只读标题即可复述全篇摘要，杜绝空洞名词标签"},
    {"id": "A4", "dim": "A·叙事", "name": "证据链与防追问对照", "max": 10.0, "fix": 0.85, "criteria": "观点有同比/基线/ROI 对照、口径可回溯，零表图复读"},
    {"id": "A5", "dim": "A·叙事", "name": "行动闭环与交付完备", "max": 10.0, "fix": 0.70, "criteria": "结尾明确回答“所以呢”（下一步/决策点/里程碑），契合受众诉求"},
    {"id": "B1", "dim": "B·视觉", "name": "单页唯一主焦点与视觉张力", "max": 10.0, "fix": 0.75, "criteria": "3 秒眯眼测试锁定唯一主焦点，1 主焦 + N 退让层次清楚"},
    {"id": "B2", "dim": "B·视觉", "name": "图表选型正确性与数据-像素比", "max": 10.0, "fix": 0.85, "criteria": "图型匹配数据关系、三线表克制、架构/流程有向无盒子墙"},
    {"id": "B3", "dim": "B·视觉", "name": "构图多样度与配图业务质感", "max": 10.0, "fix": 0.80, "criteria": "按体裁灵活切换构图、配图强相关且零无关图库占位照"},
    {"id": "B4", "dim": "B·视觉", "name": "色彩克制与明暗呼吸节奏", "max": 9.0, "fix": 0.75, "criteria": "色板克制高级、深浅页具呼吸变化，无刺眼反差或彩虹色"},
    {"id": "B5", "dim": "B·视觉", "name": "排版工效、截图清晰度与图注融合", "max": 10.0, "fix": 0.95, "criteria": "截图锐利无腰斩/蚂蚁字，图注紧贴且底图与画布自然融合"},
    {"id": "B6", "dim": "B·视觉", "name": "品牌一致性与视觉辨识度", "max": 6.0, "fix": 0.70, "criteria": "字体、圆角、色板、页眉页脚规范统一且具品牌质感"},
)

QUALITY_CHECKS = QUALITY_CHECKS_V2
RUBRIC_MAP: dict[str, tuple[dict[str, Any], ...]] = {"v2": QUALITY_CHECKS_V2, "v3": QUALITY_CHECKS_V3}

HYGIENE_FIXABILITY: dict[str, float] = {
    "A1.1": 1.0, "A1.2": 0.7, "A1.3": 0.75, "A1.4": 0.95,
    "A2.1": 0.9, "A2.2": 0.7, "A2.3": 0.8, "A2.4": 0.95, "A2.5": 0.9,
    "A3.1": 0.85, "A3.2": 0.8, "A3.3": 1.0, "A3.4": 1.0, "A3.5": 0.9,
    "A4.1": 0.85, "A4.2": 0.75, "A4.3": 0.7, "A4.4": 1.0, "A4.5": 0.9, "A4.6": 1.0,
}

PAGE_REF_RE = re.compile(r"(?:P\d+|第\s*\d+\s*页|\d+\s*页|全稿)", re.IGNORECASE)
PAGE_NUM_EXTRACT_RE = re.compile(r"(?:P(\d+)|第\s*(\d+)\s*页)", re.IGNORECASE)
IPV4_RE = re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b")
TIME_RE = re.compile(r"\b(?:[01]?\d|2[0-3]):[0-5]\d\b")

VERIFY_CUE_WORDS = ("核验", "判定", "通过", "未通过", "缺失", "依据", "规则", "字段", "材料", "结果", "阈值", "补证", "复核", "必检", "差集", "覆盖", "拦截")
DISCLOSURE_CUE_WORDS = ("脱敏", "模拟", "示例", "演示", "样例", "示意", "虚拟", "假设")
CASE_CUE_WORDS = ("案例", "样例", "实测", "审核意见", "某业务", "某系统", "配送平台")
VISUAL_COMP_LABELS: dict[str, str] = {
    "table": "表格",
    "two_column_text": "双栏文字",
    "evidence_screenshot": "证据截图",
    "flow_diagram": "流程图",
    "result_sample": "结果样例",
    "chart_visual": "图表页",
    "card_grid": "多卡/全景",
    "other": "综合版式",
}
VISUAL_COMP_REPLACEMENTS: dict[str, str] = {
    "table": "将其中一页转为「证据截图（SOL-03 附脱敏局部图）」「流程图（SOL-05 跨材料核验）」或「双栏对照（SOL-04）」",
    "two_column_text": "将其中一页转为「证据截图（SOL-03 附标注图）」「原生表格（SOL-02）」或「结果样例（SOL-06）」",
    "evidence_screenshot": "穿插「流程图（SOL-05）」「检查项表格（SOL-02）」或「结果样例（SOL-06）」打破连续大图",
    "flow_diagram": "穿插「证据截图（SOL-03）」「检查项表格（SOL-02）」或「结果样例（SOL-06）」",
    "result_sample": "合并同类样例或穿插「流程图（SOL-05）」「证据截图（SOL-03）」",
    "card_grid": "将其中一页改为「原生表格（SOL-02）」「图表页」或「流程图（SOL-05）」",
}
CAUSAL_ARROW_CHARS = ("→", "➔", "➜", "⟹", "⇒")


def _classify_visual_composition(
    *,
    has_native_table: bool,
    has_chart: bool,
    max_img_area_ratio: float,
    flow_arrow_count: int,
    has_result_sample_geo: bool,
    has_two_col_geo: bool,
    n_content_cards: int,
) -> str:
    """Classify a slide's actual rendered visual composition from its geometry and elements."""
    if has_result_sample_geo:
        return "result_sample"
    if has_chart:
        return "chart_visual"
    if max_img_area_ratio >= 0.11 and not has_native_table:
        return "evidence_screenshot"
    if has_native_table:
        return "table"
    if flow_arrow_count >= 2:
        return "flow_diagram"
    if has_two_col_geo:
        return "two_column_text"
    if n_content_cards >= 3:
        return "card_grid"
    return "other"


def _weighted_cjk_len(text: str) -> float:
    total = 0.0
    for ch in text:
        if "\u4e00" <= ch <= "\u9fff" or ch in "，。！？、：；（）【】《》“”":
            total += 1.0
        else:
            total += 0.55
    return total


HTML_TAG_RE = re.compile(r"<[^>]+>")
VERIFY_DATA_CUE_WORDS = ("判定", "通过", "未通过", "缺失", "差集", "字段", "规则", "阈值", "必须", "为空", "一致", "清零", "补证", "覆盖", "拦截", "脱敏", "加密", "合规率", "取优", "校验")


def _strip_html(text: str) -> str:
    return HTML_TAG_RE.sub("", text).strip()


def _detect_orphan_title_wrap(text: str, width: float, font_size: float) -> str | None:
    """Detect 1-2 CJK-character orphan tail wrap on bold slide titles."""
    clean = _strip_html(text)
    if font_size < 18.0 or width <= 0 or not clean:
        return None
    # Bold CJK glyph advance in PowerPoint/LibreOffice is ~1.0x fontSize in px
    cpl = max(5.0, width / max(10.0, font_size * 1.0))
    for ln in [s.strip() for s in clean.split("\n") if s.strip()]:
        wlen = _weighted_cjk_len(ln)
        if wlen > cpl + 0.35:
            rem = wlen % cpl
            if 0.0 < rem <= 2.5:
                tail = ln[-3:] if len(ln) >= 3 else ln
                return f"「{tail}」"
    return None


def _extract_table_info(el: dict[str, Any], W: float, H: float) -> dict[str, Any]:
    b = el.get("bounds") or [0, 0, 0, 0]
    w, h = float(b[2]), float(b[3])
    content = el.get("content") or {}
    rows = content.get("rows") or el.get("rows") or []
    n_rows = len(rows)
    n_cols = max((len(r) for r in rows if isinstance(r, list)), default=0)
    cell_texts: list[str] = []
    data_texts: list[str] = []
    min_fs = 12.0
    cramped = False
    row_h_avg = h / max(1, n_rows)
    col_w_avg = w / max(1, n_cols)
    for r_idx, r in enumerate(rows):
        if not isinstance(r, list):
            continue
        for cell in r:
            if isinstance(cell, dict):
                txt = _strip_html(str(cell.get("text") or ""))
                fs = float(cell.get("fontSize") or 10.5)
            else:
                txt = _strip_html(str(cell or ""))
                fs = 10.5
            if txt:
                cell_texts.append(txt)
                if r_idx > 0:
                    data_texts.append(txt)
                min_fs = min(min_fs, fs)
                est_h = _estimate_text_height(txt, max(30.0, col_w_avg - 10.0), fs, 1.25)
                if est_h > row_h_avg * 1.45 and len(txt) >= 24:
                    cramped = True
    joined = " ".join(cell_texts)
    data_joined = " ".join(data_texts)
    return {
        "n_rows": n_rows,
        "data_rows": max(0, n_rows - 1),
        "n_cols": n_cols,
        "area_ratio": (w * h) / max(1.0, W * H),
        "text": joined,
        "data_text": data_joined,
        "chars": len(re.sub(r"\s+", "", joined)),
        "min_fs": min_fs,
        "cramped": cramped or (min_fs < 8.5),
    }


def _evaluate_solution_quality(
    page_infos: list[dict[str, Any]],
    effective_genre: str,
    *,
    declared_genre: str = "consulting",
    plan_data: dict[str, Any] | None = None,
) -> dict[str, Any]:
    """Evaluate B2B customer-solution content quality (S0-S8) + coverage table, separate from visual hygiene."""
    if declared_genre == "keynote" or (declared_genre == "auto" and effective_genre == "keynote"):
        return {
            "enabled": False,
            "exempt": True,
            "exemptReason": "演讲简报体裁（keynote）豁免方案型高密内容检查",
            "summaryStatus": "EXEMPT",
            "checks": [],
            "coverageTable": [],
        }

    content_pages = [p for p in page_infos if p["pageType"] == "content"]
    s0_pages: list[str] = []
    s0_details: list[str] = []
    s1_pages: list[str] = []
    s2_pages: list[str] = []
    s3_pages: list[str] = []
    s4_pages: list[str] = []
    s5_pages: list[str] = []
    s6_pages: list[str] = []
    s7_pages: list[str] = []
    s7_details: list[str] = []
    s5_details: list[str] = []
    s6_details: list[str] = []
    s10_pages: list[str] = []
    s10_details: list[str] = []
    rhythm_trace: list[dict[str, str]] = []

    for p in content_pages:
        pg = f"P{p['index']:02d}"
        vis_text = p["visibleText"]
        vis_chars = p["visibleChars"]
        notes_txt = p["notesText"]
        smeta = p.get("solutionMeta") or {}
        vcomp = str(p.get("visualComposition") or "other")
        rhythm_trace.append({"page": pg, "composition": vcomp, "label": VISUAL_COMP_LABELS.get(vcomp, vcomp)})

        # S0: Registered layout required-slots completeness
        lid = str(smeta.get("layoutId") or "").strip().upper()
        if lid and lid in SOLUTION_LAYOUT_REGISTRY:
            req_slots = list(SOLUTION_LAYOUT_REGISTRY[lid].get("requiredSlots") or [])
            filled_slots = set(smeta.get("filledSlots") or [])
            missing_slots = [sl for sl in req_slots if sl not in filled_slots]
            if missing_slots:
                s0_pages.append(pg)
                s0_details.append(f"{pg}({lid} 缺必填槽位: {', '.join(missing_slots)})")

        # S1: Check items listed by name only OR remediation-only without verification points/results
        data_corpus = " ".join(tb.get("data_text", "") for tb in p["tableInfos"]) if p["tableInfos"] else vis_text
        has_verify_cues = sum(1 for kw in VERIFY_DATA_CUE_WORDS if kw in data_corpus) >= 2
        has_advice_only_table = any(
            tb["data_rows"] >= 2
            and ("建议" in tb["text"] or "复核" in tb["text"])
            and not any(k in tb["data_text"] for k in ("核验", "规则", "判定", "协议", "差集", "阈值", "必须", "字段", "合规率", "取优", "拦截"))
            for tb in p["tableInfos"]
        )
        if (p["hasCheckNameList"] and not has_verify_cues) or has_advice_only_table:
            s1_pages.append(pg)

        # S2: Repeated half-page photo + short text layout
        if p["maxImgAreaRatio"] >= 0.32 and vis_chars < 130 and not p["hasNativeTable"] and not p["hasChart"]:
            s2_pages.append(pg)

        # S3: Large image (>=35% canvas) not serving business explanation (deterministic screen + semantic review)
        if p["maxImgAreaRatio"] >= 0.35 and vis_chars < 130 and not p["hasNativeTable"] and not p["hasChart"]:
            s3_pages.append(pg)

        # S4: Conclusion/case lacks structured evidence or mock/desensitized disclosure
        has_case_cue = bool(IPV4_RE.search(vis_text)) or any(kw in vis_text for kw in CASE_CUE_WORDS)
        has_disclosure = any(kw in vis_text for kw in DISCLOSURE_CUE_WORDS)
        is_verdict_page = any(kw in vis_text for kw in ("未通过", "通过", "审核结论", "案例"))
        if has_case_cue and is_verdict_page and (not has_disclosure):
            s4_pages.append(pg)

        # S5: Key business details only in speaker notes, not visible for standalone reading
        notes_ips = set(IPV4_RE.findall(notes_txt)) - set(IPV4_RE.findall(vis_text))
        notes_times = set(TIME_RE.findall(notes_txt)) - set(TIME_RE.findall(vis_text))
        notes_heavier = len(notes_txt) >= 50 and vis_chars < 100 and (len(notes_txt) >= vis_chars * 0.65)
        if notes_ips or notes_times or notes_heavier:
            s5_pages.append(pg)
            reasons = []
            if notes_ips:
                reasons.append(f"IP({','.join(sorted(notes_ips)[:2])})仅在备注")
            if notes_times:
                reasons.append(f"时间({','.join(sorted(notes_times)[:2])})仅在备注")
            if notes_heavier and not reasons:
                reasons.append(f"备注{len(notes_txt)}字/正文仅{vis_chars}字")
            s5_details.append(f"{pg}({'、'.join(reasons)})")

        # S6: Sparse large table (<=2 data rows occupying >=32% canvas while page body is thin)
        for tb in p["tableInfos"]:
            if tb["data_rows"] <= 2 and tb["area_ratio"] >= 0.32 and vis_chars < 130:
                s6_pages.append(pg)
                s6_details.append(f"{pg}({tb['data_rows']}数据行占{tb['area_ratio'] * 100:.0f}%画布)")
                break

        # S7: Orphan CJK title wrap / body overflow / cramped unreadable table
        p_s7: list[str] = []
        if p["orphanTitleTail"]:
            p_s7.append(f"标题孤字换行{p['orphanTitleTail']}")
        if p["bodyOverflowCount"] > 0:
            p_s7.append(f"正文估算溢出×{p['bodyOverflowCount']}")
        if any(tb["cramped"] for tb in p["tableInfos"]):
            p_s7.append("表格过密或字号<8.5pt")
        if p_s7:
            s7_pages.append(pg)
            s7_details.append(f"{pg}({'、'.join(p_s7)})")

        # S10: Case-slide recognizable evidence & visual evidence->verdict relation
        title_kicker = str(p.get("titleText") or "")
        is_case_page = (
            lid in ("SOL-03", "SOL-04", "SOL-06")
            or any(kw in title_kicker for kw in ("案例", "CASE", "样例", "审核意见单", "审核结果样例"))
            or (bool(IPV4_RE.search(vis_text)) and is_verdict_page)
        )
        if is_case_page:
            has_recognizable_ev = (
                p["maxImgAreaRatio"] >= 0.11
                or p["hasNativeTable"]
                or (has_disclosure and (bool(IPV4_RE.search(vis_text)) or sum(1 for kw in ("截图", "报告", "字段", "清单", "协议", "ZIP", "日志", "包", "系统") if kw in vis_text) >= 2))
            )
            has_verdict_zone = any(kw in vis_text for kw in ("FAIL", "PASS", "未通过", "通过", "需补扫", "判定依据", "审核结论", "阻断"))
            has_visual_rel = bool(p.get("hasVerdictConnector")) and has_verdict_zone
            c_reasons: list[str] = []
            if not has_recognizable_ev:
                c_reasons.append("缺可辨认原始证据或明确标注的模拟材料")
            if not has_visual_rel:
                c_reasons.append("画面缺少「证据→结论」视觉关联指引（箭头/连线/因果映射）")
            if c_reasons:
                s10_pages.append(pg)
                s10_details.append(f"{pg}({'；'.join(c_reasons)})")

    # S9: Deck-wide reading rhythm — detect consecutive identical actual visual compositions
    rhythm_runs: list[tuple[str, list[str]]] = []
    rhythm_pages: list[str] = []
    rhythm_details: list[str] = []
    rhythm_suggestions: list[str] = []
    if rhythm_trace:
        run_comp = rhythm_trace[0]["composition"]
        run_pgs = [rhythm_trace[0]["page"]]
        for entry in rhythm_trace[1:]:
            if entry["composition"] == run_comp and run_comp != "other":
                run_pgs.append(entry["page"])
            else:
                if len(run_pgs) >= 2:
                    rhythm_runs.append((run_comp, list(run_pgs)))
                run_comp = entry["composition"]
                run_pgs = [entry["page"]]
        if len(run_pgs) >= 2 and run_comp != "other":
            rhythm_runs.append((run_comp, list(run_pgs)))
    for comp_key, rpgs in rhythm_runs:
        lbl = VISUAL_COMP_LABELS.get(comp_key, comp_key)
        rhythm_pages.extend(rpgs)
        rhythm_details.append(f"{rpgs[0]}–{rpgs[-1]}连续{len(rpgs)}页「{lbl}」")
        rep = VISUAL_COMP_REPLACEMENTS.get(comp_key, "切换为图表/流程/证据截图/原生表格中的其他构图")
        rhythm_suggestions.append(f"{rpgs[1]}：{rep}")

    # Also detect single-composition dominance (>35% when >=6 content slides) and A-B-A-B-A mechanical alternation
    rhythm_dominance: list[str] = []
    if len(rhythm_trace) >= 6:
        comp_buckets: dict[str, list[str]] = {}
        for entry in rhythm_trace:
            ck = entry["composition"]
            if ck != "other":
                comp_buckets.setdefault(ck, []).append(entry["page"])
        for ck, cpgs in comp_buckets.items():
            share = len(cpgs) / len(rhythm_trace)
            if share > 0.35 and len(cpgs) >= 4:
                lbl = VISUAL_COMP_LABELS.get(ck, ck)
                rhythm_dominance.append(f"「{lbl}」占正文 {len(cpgs)}/{len(rhythm_trace)} 页({share * 100:.0f}% > 35%：{','.join(cpgs)})")
                for pg in cpgs:
                    if pg not in rhythm_pages:
                        rhythm_pages.append(pg)
                rep = VISUAL_COMP_REPLACEMENTS.get(ck, "穿插其他构图")
                rhythm_suggestions.append(f"削减「{lbl}」占比：{rep}")

    rhythm_abab: list[str] = []
    if len(rhythm_trace) >= 5:
        i = 0
        while i <= len(rhythm_trace) - 5:
            c0 = rhythm_trace[i]["composition"]
            c1 = rhythm_trace[i + 1]["composition"]
            if c0 != c1 and c0 != "other" and c1 != "other":
                j = i + 2
                while j < len(rhythm_trace) and rhythm_trace[j]["composition"] == (c0 if (j - i) % 2 == 0 else c1):
                    j += 1
                if j - i >= 5:
                    span_pgs = [rhythm_trace[k]["page"] for k in range(i, j)]
                    l0 = VISUAL_COMP_LABELS.get(c0, c0)
                    l1 = VISUAL_COMP_LABELS.get(c1, c1)
                    rhythm_abab.append(f"{span_pgs[0]}–{span_pgs[-1]}出现「{l0}↔{l1}」机械交替({j - i}页)")
                    for pg in span_pgs:
                        if pg not in rhythm_pages:
                            rhythm_pages.append(pg)
                    rhythm_suggestions.append(f"{span_pgs[2]}：改为深色强调/图表/证据截图/流程图打破「{l0}↔{l1}」交替")
                    i = j
                    continue
            i += 1
    rhythm_details.extend(rhythm_dominance)
    rhythm_details.extend(rhythm_abab)

    def _s_chk(
        cid: str,
        name: str,
        mode: str,
        pages: list[str],
        fail_threshold: int,
        reason_ok: str,
        reason_bad: str,
        suggestion: str,
    ) -> dict[str, Any]:
        if not pages:
            st = "PASS"
            rsn = reason_ok
        elif len(pages) >= fail_threshold:
            st = "FAIL"
            rsn = reason_bad
        else:
            st = "WARN"
            rsn = reason_bad
        return {
            "id": cid,
            "name": name,
            "mode": mode,
            "status": st,
            "pages": pages,
            "reason": rsn,
            "suggestion": suggestion if pages else "保持当前规范",
        }

    # Planned check-item coverage table (from solution-plan.yaml if present)
    coverage_table: list[dict[str, Any]] = []
    uncovered_items: list[str] = []
    planned_items = list((plan_data or {}).get("checklist") or [])
    for item in planned_items:
        if not isinstance(item, dict):
            continue
        code = str(item.get("code") or "").strip()
        name = str(item.get("name") or "").strip()
        status_tag = str(item.get("status") or "已实现").strip()
        matched_pages: list[str] = []
        for p in content_pages:
            pg = f"P{p['index']:02d}"
            smeta = p.get("solutionMeta") or {}
            ci_list = [str(x) for x in (smeta.get("checkItems") or [])]
            if (code and (code in ci_list or code in p["visibleText"])) or (name and name in p["visibleText"]):
                matched_pages.append(pg)
        is_covered = bool(matched_pages)
        if not is_covered and status_tag != "待确认":
            uncovered_items.append(f"{code} {name}".strip())
        coverage_table.append(
            {
                "code": code,
                "name": name,
                "status": status_tag,
                "pages": matched_pages,
                "materials": str(item.get("materials") or "—"),
                "verifyPoints": str(item.get("verifyPoints") or "—"),
                "output": str(item.get("output") or "—"),
                "covered": is_covered,
            }
        )

    checks = [
        _s_chk(
            "S0",
            "登记版式必填槽位完备性",
            "确定性规则",
            s0_pages,
            1,
            "已登记 SOL-01..SOL-06 版式页均满足必填内容槽位",
            f"{len(s0_pages)} 页存在登记版式缺槽位：{'; '.join(s0_details)}",
            "补充缺失的必填内容槽位，或切换更匹配的 SOL 版式/拆分为两页",
        ),
        _s_chk(
            "S1",
            "检查项覆盖深度（禁仅列名称或仅写建议）",
            "确定性初筛 + 语义复核",
            s1_pages,
            1,
            "各检查项页均包含核验点、材料或交付结果说明",
            f"{', '.join(s1_pages)} 仅列出检查项名称或补证建议，缺少具体核验点与判定结果",
            "改用 SOL-02 add_check_matrix() 补齐「检查对象、所需材料、具体核验点、输出结果」",
        ),
        _s_chk(
            "S2",
            "反重复「半页照片+短文」模板",
            "确定性规则",
            s2_pages if len(s2_pages) >= 2 else [],
            3,
            "未出现多页重复半页照片+短文空壳",
            f"{len(s2_pages)} 页（{', '.join(s2_pages)}）重复半页大图(≥32%)配短文(<130字)",
            "正文页改用检查项矩阵、证据/结论双栏、通过/未通过案例或跨材料流程版式，实景照仅留封面/过渡",
        ),
        _s_chk(
            "S3",
            "大面积图片业务说明相关性",
            "确定性初筛 + 语义复核",
            s3_pages,
            2,
            "正文页未发现大面积无业务说明装饰图",
            f"{len(s3_pages)} 页（{', '.join(s3_pages)}）图片占画布 ≥35% 且正文偏薄，疑似装饰图挤占业务区（需人工/模型确认业务相关性）",
            "替换为脱敏截图/报告局部/流程示意图，或缩小移除装饰照释放空间给核验逻辑与证据",
        ),
        _s_chk(
            "S4",
            "结论证据与模拟案例口径标注",
            "确定性初筛 + 语义复核",
            s4_pages,
            1,
            "案例与结论页均已显式标明脱敏/模拟口径或具备证据支撑",
            f"{', '.join(s4_pages)} 含具体案例/判定结论但未在可见区标注「脱敏/模拟/示例」性质",
            "在案例页眉或底部显式标注「脱敏模拟样例」，并用 add_pass_fail_case() / add_audit_result_sample() 补齐判定依据",
        ),
        _s_chk(
            "S5",
            "独立阅读完备性（禁关键信息藏备注）",
            "确定性规则",
            s5_pages,
            2,
            "关键业务实体与说明均已上屏，客户可独立阅读",
            f"{len(s5_pages)} 页存在信息倒挂：{'; '.join(s5_details)}",
            "将 IP、时间戳、核验维度与缺失项直接放入页面正文/表格/证据卡，备注仅留讲演衔接",
        ),
        _s_chk(
            "S6",
            "表格信息密度（禁稀疏大表格）",
            "确定性规则",
            s6_pages,
            2,
            "原生表格行数与占用面积匹配",
            f"{len(s6_pages)} 页出现稀疏大表：{'; '.join(s6_details)}",
            "使用 add_check_matrix() 自适应行高，或在 2–3 行简表下方补充案例对比/判定依据/补证建议模块",
        ),
        _s_chk(
            "S7",
            "标题孤字换行、正文溢出与表格可读性",
            "确定性规则",
            s7_pages,
            2,
            "标题换行紧凑、无明显正文溢出或过密表格",
            f"{len(s7_pages)} 页存在排版可读性隐患：{'; '.join(s7_details)}",
            "精简标题字数或加宽标题框消除 1–2 字孤行；压缩超长单元格或拆分页面避免溢出",
        ),
    ]
    if planned_items:
        checks.append(
            _s_chk(
                "S8",
                "计划检查项正文覆盖闭环",
                "确定性规则",
                uncovered_items,
                1,
                f"计划清单中全部 {len(planned_items)} 项检查项均已在正文页落地覆盖",
                f"计划清单中有 {len(uncovered_items)} 项缺少对应正文页：{', '.join(uncovered_items)}",
                "为遗漏的已实现检查项补充对应 SOL-02 检查项详解页或在清单中明确标为「待确认」",
            )
        )
    s9_status = "PASS"
    if any(len(rpgs) >= 3 for _, rpgs in rhythm_runs) or len(rhythm_runs) >= 2 or len(rhythm_dominance) >= 1 or len(rhythm_abab) >= 1:
        s9_status = "FAIL"
    elif rhythm_runs:
        s9_status = "WARN"
    checks.append(
        {
            "id": "S9",
            "name": "全稿阅读节奏与构图轮换（按实际画面识别）",
            "mode": "确定性规则",
            "status": s9_status,
            "pages": rhythm_pages,
            "reason": "全稿正文页构图轮换自然，无连续相同构图、单一构图占比过高或机械交替" if not rhythm_details else f"阅读节奏失衡：{'; '.join(rhythm_details)}",
            "suggestion": "保持当前节奏" if not rhythm_details else "；".join(rhythm_suggestions[:3]),
        }
    )
    checks.append(
        _s_chk(
            "S10",
            "案例页原始证据与「证据→结论」视觉关联",
            "确定性初筛 + 语义复核",
            s10_pages,
            1,
            "案例页均展示可辨认证据/模拟材料，并在画面上呈现「证据→结论」关联",
            f"{len(s10_pages)} 个案例页不达标：{'; '.join(s10_details)}",
            "在案例页放入脱敏局部截图/结构化证据表或明确标注的模拟材料，并用有向箭头或因果映射连接证据区与判定结论区",
        )
    )

    if any(c["status"] == "FAIL" for c in checks):
        summary_status = "FAIL"
    elif any(c["status"] == "WARN" for c in checks):
        summary_status = "WARN"
    else:
        summary_status = "PASS"
    return {
        "enabled": True,
        "exempt": False,
        "exemptReason": None,
        "summaryStatus": summary_status,
        "checks": checks,
        "coverageTable": coverage_table,
        "readingRhythm": rhythm_trace,
    }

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


def _round_half(val: float) -> float:
    return round(val * 2.0) / 2.0


GRADE_ORDER = {"S": 4, "A": 3, "B": 2, "C": 1, "D": 0}
GRADE_VERDICTS = {
    "S": "发布级（工程卫生 ≥90%、无短板且视觉叙事达标杆水准）",
    "A": "商业交付级（工程过门禁、视觉与内容均在线）",
    "B": "可用进阶级（结构合格，局部视觉或卫生仍有提升空间）",
    "C": "明显 AI 味或卫生偏弱（模板化/工程瑕疵突出，不建议直接演示）",
    "D": "阻断返工（未过卫生门禁、触硬红线或质量分 < 60）",
}


def _overall_grade(
    score_100: float,
    *,
    gate_cap: str | None = None,
    hygiene_pct: float = 100.0,
    min_item_ratio: float = 1.0,
) -> tuple[str, str, str | None]:
    if gate_cap == "D" or score_100 < 60.0:
        return "D", GRADE_VERDICTS["D"], ("卫生门禁 BLOCK" if gate_cap == "D" else None)
    if score_100 >= 90.0:
        raw_grade = "S"
    elif score_100 >= 80.0:
        raw_grade = "A"
    elif score_100 >= 70.0:
        raw_grade = "B"
    else:
        raw_grade = "C"

    cap_reason: str | None = None
    final_grade = raw_grade
    if raw_grade == "S" and (hygiene_pct < 90.0 or min_item_ratio < 0.60):
        final_grade = "A"
        reasons = []
        if hygiene_pct < 90.0:
            reasons.append(f"卫生 {hygiene_pct:.0f}% < 90%")
        if min_item_ratio < 0.60:
            reasons.append(f"存在单项达成率 {min_item_ratio * 100:.0f}% < 60%")
        cap_reason = f"S 级门槛未满（{'、'.join(reasons)}），降档为 A"

    if gate_cap in ("B", "C") and GRADE_ORDER[final_grade] > GRADE_ORDER[gate_cap]:
        final_grade = gate_cap
        cap_reason = f"卫生门禁 {hygiene_pct:.0f}% 封顶 {gate_cap} 级"

    return final_grade, GRADE_VERDICTS[final_grade], cap_reason


def _provisional_grade(
    gate_status: str,
    gate_cap: str | None = None,
    *,
    pending_arbitration: bool = False,
) -> tuple[str, str]:
    if gate_status == "BLOCK":
        return "D (暂定阻断)", "未通过卫生门禁或触发确定性 P0 红线"
    if pending_arbitration:
        if gate_cap == "C":
            return "C (暂定封顶·待仲裁)", "双评分歧未仲裁（且卫生门禁封顶 C），补录 `--visual-c` 后出正式认证"
        return "B (暂定封顶·待仲裁)", "双评分歧未仲裁，补录 `--visual-c` 后出正式认证"
    if gate_status == "PASS":
        return "B (暂定封顶)", "卫生门禁 PASS，待 100 分质量视觉评审解锁 A / S 正式等级"
    if gate_cap == "C":
        return "C (暂定封顶)", "卫生门禁偏低（50–69%），封顶 C 级，建议先修工程瑕疵"
    return "B (暂定封顶)", "卫生门禁 WARN（70–84%），最高封顶 B 级，建议修复工程瑕疵后再审"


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


def _ingest_visual_raw(spec: str | dict[str, Any] | None) -> tuple[dict[str, float], dict[str, str]]:
    raw_scores: dict[str, float] = {}
    evidences: dict[str, str] = {}
    if not spec:
        return raw_scores, evidences

    def _ingest_kv(k_raw: str, v_raw: Any) -> None:
        key = str(k_raw).strip().upper()
        if isinstance(v_raw, dict):
            raw_scores[key] = float(v_raw["score"])
            ev = str(v_raw.get("evidence") or "").strip()
            if ev:
                evidences[key] = ev
        else:
            sv = str(v_raw).strip()
            if "@" in sv:
                num_s, ev = sv.split("@", 1)
                raw_scores[key] = float(num_s.strip())
                if ev.strip():
                    evidences[key] = ev.strip()
            else:
                raw_scores[key] = float(sv)

    if isinstance(spec, dict):
        for k, v in spec.items():
            _ingest_kv(k, v)
    else:
        s = str(spec).strip()
        if s.endswith(".json") and Path(s).is_file():
            data = json.loads(Path(s).read_text(encoding="utf-8"))
            for k, v in data.items():
                _ingest_kv(k, v)
        else:
            for part in re.split(r",(?=\s*(?:V\d\.\d|[AB]\d)\s*=)", s, flags=re.IGNORECASE):
                part = part.strip()
                if not part or "=" not in part:
                    continue
                k, v = part.split("=", 1)
                _ingest_kv(k, v)
    return raw_scores, evidences


def detect_rubric_version(raw_keys: set[str], requested: str | None = None) -> str:
    if requested and requested.strip().lower() in RUBRIC_MAP:
        return requested.strip().lower()
    if any(k.startswith(("A", "B")) and len(k) == 2 for k in raw_keys):
        return "v3"
    return "v2"


def parse_visual_spec(
    spec: str | dict[str, Any] | None,
    *,
    rubric: str = "v2",
    partial: bool = False,
    strict_evidence: bool = False,
) -> tuple[dict[str, float] | None, dict[str, str]]:
    """Parse 100-pt quality scores (v2: V5.1..V6.6; v3: A1..A5, B1..B6) + optional page evidence."""
    if not spec:
        return None, {}
    raw_scores, evidences = _ingest_visual_raw(spec)
    if not raw_scores:
        return None, {}
    checks = RUBRIC_MAP.get(rubric, QUALITY_CHECKS_V2)
    meta_by_id = {m["id"]: m for m in checks}
    validated: dict[str, float] = {}

    iter_metas = [meta_by_id[k] for k in raw_scores if k in meta_by_id] if partial else list(checks)
    if partial and not iter_metas:
        raise ValueError(f"No valid {rubric} check IDs found in partial spec")

    for meta in iter_metas:
        cid = meta["id"]
        if cid not in raw_scores:
            raise ValueError(f"Missing visual check '{cid}' (expected {rubric} items: {', '.join(m['id'] for m in checks)})")
        val = raw_scores[cid]
        if val < 0 or val > meta["max"]:
            raise ValueError(f"Score for {cid} must be within 0..{meta['max']} (got {val})")
        if abs(val * 2.0 - round(val * 2.0)) > 1e-6:
            raise ValueError(f"Score for {cid} must use 0.5-point steps (got {val})")
        if strict_evidence and (val / meta["max"] < 0.70):
            ev = evidences.get(cid, "")
            if not ev or not PAGE_REF_RE.search(ev):
                raise ValueError(
                    f"Strict evidence required for low-scoring item {cid} ({val}/{meta['max']}): "
                    "attach page citation like `@P03:reason` or `@全稿:reason`"
                )
        validated[cid] = _round_half(val)
    return validated, evidences


def parse_visual_scores(spec: str | dict[str, Any] | None, *, rubric: str = "v2") -> dict[str, float] | None:
    """Backwards-compatible wrapper returning validated quality scores (0.5 step)."""
    scores, _ = parse_visual_spec(spec, rubric=rubric)
    return scores


def infer_genre(avg_ws: float, median_body_font: float, n_pages: int) -> str:
    """Infer actual deck genre from whitespace, median body font, and slide count."""
    if avg_ws >= 0.42 and median_body_font >= 12.0 and n_pages <= 16:
        return "keynote"
    if n_pages >= 16 or (avg_ws <= 0.28 and median_body_font <= 10.5):
        return "report"
    return "consulting"


infer_density = infer_genre


def resolve_genre(genre: str | None = None, density: str | None = None) -> str:
    if genre:
        g = genre.strip().lower()
        if g == "auto":
            return "auto"
        if g not in GENRE_PROFILES:
            raise ValueError(f"Unknown genre '{genre}' (expected auto | keynote | teaching | consulting | report)")
        return g
    if density == "presentation":
        return "keynote"
    if density == "executive":
        return "report"
    return "consulting"


def score_deck(
    src: str | Path,
    *,
    genre: str | None = None,
    density: str | None = None,
    rubric: str | None = None,
    visual_scores: str | dict[str, Any] | None = None,
    visual_scores_b: str | dict[str, Any] | None = None,
    visual_scores_c: str | dict[str, Any] | None = None,
    strict_evidence: bool = False,
    buzzwords_path: str | Path | None = None,
    plan_path: str | Path | None = None,
    source_checked: bool = False,
) -> dict[str, Any]:
    """Score a PPTD v2 project OR an external `.pptx` file under Pure Gate + Genre + Dual-Track 100-pt Quality."""
    resolved_genre = resolve_genre(genre, density)
    raw_a, _ = _ingest_visual_raw(visual_scores)
    raw_b, _ = _ingest_visual_raw(visual_scores_b)
    resolved_rubric = detect_rubric_version(set(raw_a.keys()) | set(raw_b.keys()), rubric)

    va, ev_a = parse_visual_spec(visual_scores, rubric=resolved_rubric, strict_evidence=strict_evidence)
    vb, ev_b = parse_visual_spec(visual_scores_b, rubric=resolved_rubric, strict_evidence=strict_evidence)
    vc, ev_c = parse_visual_spec(visual_scores_c, rubric=resolved_rubric, partial=True, strict_evidence=False)
    if vb is not None and va is None:
        va, vb = vb, None
        ev_a, ev_b = ev_b, {}

    buzzwords = load_buzzwords(buzzwords_path) if buzzwords_path else AI_BUZZWORDS

    p = Path(src).expanduser().resolve()
    if p.is_file() and p.suffix.lower() == ".pptx":
        with tempfile.TemporaryDirectory(prefix="openppt_score_") as tmp:
            pptd_dir = Path(tmp) / "imported"
            pptx2pptd.convert_pptx_to_pptd(str(p), str(pptd_dir))
            return _score_pptd_project(
                pptd_dir,
                genre=resolved_genre,
                rubric=resolved_rubric,
                is_imported_pptx=True,
                display_title=p.stem,
                display_source=str(p),
                visual_a=va,
                visual_b=vb,
                visual_c=vc,
                evidence_a=ev_a,
                evidence_b=ev_b,
                evidence_c=ev_c,
                strict_evidence=strict_evidence,
                buzzwords=buzzwords,
                plan_path=plan_path,
                source_checked=source_checked,
            )
    return _score_pptd_project(
        p,
        genre=resolved_genre,
        rubric=resolved_rubric,
        is_imported_pptx=False,
        visual_a=va,
        visual_b=vb,
        visual_c=vc,
        evidence_a=ev_a,
        evidence_b=ev_b,
        evidence_c=ev_c,
        strict_evidence=strict_evidence,
        buzzwords=buzzwords,
        plan_path=plan_path,
        source_checked=source_checked,
    )


def _score_pptd_project(
    src_path: Path,
    *,
    genre: str = "consulting",
    rubric: str = "v2",
    is_imported_pptx: bool = False,
    display_title: str | None = None,
    display_source: str | None = None,
    visual_a: dict[str, float] | None = None,
    visual_b: dict[str, float] | None = None,
    visual_c: dict[str, float] | None = None,
    evidence_a: dict[str, str] | None = None,
    evidence_b: dict[str, str] | None = None,
    evidence_c: dict[str, str] | None = None,
    strict_evidence: bool = False,
    buzzwords: tuple[str, ...] = AI_BUZZWORDS,
    plan_path: str | Path | None = None,
    source_checked: bool = False,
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

    declared_genre = genre
    ev_a = evidence_a or {}
    ev_b = evidence_b or {}
    ev_c = evidence_c or {}
    active_checks = RUBRIC_MAP.get(rubric, QUALITY_CHECKS_V2)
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

    ws_by_page: dict[str, float] = {}
    for dp in design_audit.get("pages") or []:
        if isinstance(dp, dict) and dp.get("page") and dp.get("whitespace") is not None:
            ws_by_page[str(dp["page"])] = float(dp["whitespace"])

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
        has_chart = False
        has_connector_lines = False
        flow_arrow_count = 0
        has_takeaway = False
        takeaway_text = ""
        title_text = ""
        orphan_title_tail: str | None = None
        body_overflow_count = 0
        table_infos: list[dict[str, Any]] = []
        visible_text_parts: list[str] = []
        max_img_area_ratio = 0.0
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
                tinfo = _extract_table_info(el, W, H)
                table_infos.append(tinfo)
                if tinfo["text"]:
                    visible_text_parts.append(tinfo["text"])
            elif et == "chart":
                has_chart = True
            elif et == "line":
                has_connector_lines = True
                if 85.0 <= y <= H - 46.0 and (el.get("endArrow") or el.get("arrowEnd") or el.get("startArrow") or (el.get("border") or {}).get("endArrow")):
                    flow_arrow_count += 1
            if et == "shape" and not is_full_bg and 85.0 <= y <= H - 46.0:
                if str(el.get("shapeName") or "") in ("rightArrow", "downArrow", "chevron", "bentArrow", "leftRightArrow"):
                    flow_arrow_count += 1

            if et == "shape" and not is_full_bg:
                shapes.append((str(el.get("elementId") or ""), x, y, w, h))
                sh_txt = _strip_html(str((el.get("content") or {}).get("text") or ""))
                if sh_txt and y < H - 46:
                    visible_text_parts.append(sh_txt)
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
                fit_mode = str(fit_raw.get("mode") or "").lower() if isinstance(fit_raw, dict) else str(fit_raw or "").lower()
                images.append((str(el.get("elementId") or ""), x, y, w, h, src_img))
                if src_img and not src_img.endswith(".svg") and not is_full_bg:
                    max_img_area_ratio = max(max_img_area_ratio, (w * h) / max(1.0, W * H))
                is_logo_or_chrome = (max(w, h) <= 135) or (y + h <= 92) or (y >= H - 62)
                if src_img and not src_img.endswith(".svg") and not is_full_bg and not is_logo_or_chrome:
                    content_image_usage[src_img] += 1
                    content_images.append(src_img)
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
                clean_txt = _strip_html(txt)
                if y < H - 46 and clean_txt:
                    visible_text_parts.append(clean_txt)
                if (role == "title" or fs >= 20.0 or (fs >= 18.0 and y <= 145)) and len(clean_txt) >= 3 and not title_text:
                    title_text = clean_txt
                    orphan_title_tail = _detect_orphan_title_wrap(title_text, w, fs)
                if y >= H - 96 and h <= 46 and w >= W * 0.65:
                    takeaway_text = txt.strip()
                in_content_zone = 82.0 <= y <= (H - 54.0)
                if role not in ("note", "label", "title", "caption") and in_content_zone and len(txt.strip()) >= 16:
                    body_fonts.append(fs)
                    line_slots = h / max(1.0, fs * lh)
                    explicit_lines = len([ln for ln in txt.strip().split("\n") if ln.strip()])
                    is_multiline_para = (explicit_lines >= 2) or (line_slots >= 1.9 and len(txt.strip()) >= 40)
                    if ptype == "content" and h_align == "center" and is_multiline_para and w >= 320:
                        centered_body = True
                if _has_mixed_bullet_risk(txt):
                    bullet_risk = True
                for bw in buzzwords:
                    if bw in txt:
                        buzz_hits.append(bw)
                est_h = _estimate_text_height(txt, w, fs, lh)
                if role != "title" and in_content_zone and len(txt.strip()) >= 28 and est_h > max(24.0, h) * 1.28:
                    body_overflow_count += 1
                texts.append((str(el.get("elementId") or ""), x, y, w, h, fs, est_h, txt))

        if has_takeaway:
            takeaway_pages += 1

        is_fake_table = False
        if (not has_native_table) and (not has_connector_lines) and len(small_grid_rects) >= 9:
            row_ys = sorted({round(ry / 10) for _, ry, _, _ in small_grid_rects})
            col_xs = sorted({round(rx / 15) for rx, _, _, _ in small_grid_rects})
            ws = [rw for _, _, rw, _ in small_grid_rects]
            hs = [rh for _, _, _, rh in small_grid_rects]
            if len(row_ys) >= 3 and len(col_xs) >= 3 and (max(hs) - min(hs)) <= 6.0 and (max(ws) - min(ws)) <= 40.0 and len(small_grid_rects) >= len(row_ys) * len(col_xs) * 0.75:
                is_fake_table = True
        if is_fake_table:
            total_fake_table_pages += 1

        chrome_bad = (ptype == "cover" and has_takeaway) or (ptype == "content" and not title_text)
        if chrome_bad:
            chrome_violations += 1

        title_takeaway_dup = bool(title_text and takeaway_text and _char_overlap_ratio(title_text, takeaway_text) >= 0.68)
        if title_takeaway_dup:
            total_title_takeaway_dups += 1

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

        if rel in ws_by_page:
            ws_ratio = max(0.0, min(1.0, ws_by_page[rel]))
        else:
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

        vis_joined = " ".join(visible_text_parts)
        vis_chars = len(re.sub(r"\s+", "", vis_joined))
        has_check_name_list = (
            any(tb["data_rows"] >= 4 and (tb["chars"] / max(1, tb["data_rows"])) <= 45 for tb in table_infos)
            or (sum(1 for t in texts if 4 <= len(t[7].strip()) <= 20 and t[2] >= 95) >= 6)
        )
        # Actual rendered visual-composition geometry detection
        wide_top_banners = [s for s in shapes if s[3] >= W * 0.80 and 88.0 <= s[2] <= 170.0 and 40.0 <= s[4] <= 90.0]
        three_col_cards = [s for s in shapes if 200.0 <= s[3] <= 360.0 and s[4] >= 140.0 and s[2] >= 150.0]
        has_result_sample_geo = (
            (bool(wide_top_banners) and len(three_col_cards) >= 3)
            or (isinstance(page_data.get("solutionMeta"), dict) and str((page_data.get("solutionMeta") or {}).get("layoutId") or "").upper() == "SOL-06")
        )
        left_panels = [s for s in shapes if s[3] >= W * 0.34 and s[4] >= 160.0 and s[2] >= 85.0 and (s[1] + s[3] / 2.0) < W * 0.48]
        right_panels = [s for s in shapes if s[3] >= W * 0.34 and s[4] >= 160.0 and s[2] >= 85.0 and (s[1] + s[3] / 2.0) > W * 0.52]
        has_two_col_geo = bool(left_panels and right_panels)
        visual_comp = _classify_visual_composition(
            has_native_table=has_native_table,
            has_chart=has_chart,
            max_img_area_ratio=max_img_area_ratio,
            flow_arrow_count=flow_arrow_count,
            has_result_sample_geo=has_result_sample_geo,
            has_two_col_geo=has_two_col_geo,
            n_content_cards=n_content_cards,
        )
        has_verdict_connector = (flow_arrow_count >= 1) or any(ch in vis_joined for ch in CAUSAL_ARROW_CHARS)

        page_infos.append(
            {
                "index": idx,
                "rel": rel,
                "pageType": ptype,
                "whitespace": ws_ratio,
                "isDark": is_dark_page,
                "hasNotes": has_notes,
                "notesText": notes_txt,
                "visibleText": vis_joined,
                "visibleChars": vis_chars,
                "maxImgAreaRatio": max_img_area_ratio,
                "hasNativeTable": has_native_table,
                "hasChart": has_chart,
                "tableInfos": table_infos,
                "orphanTitleTail": orphan_title_tail,
                "titleText": title_text,
                "bodyOverflowCount": body_overflow_count,
                "hasCheckNameList": has_check_name_list,
                "visualComposition": visual_comp,
                "hasVerdictConnector": has_verdict_connector,
                "solutionMeta": page_data.get("solutionMeta") if isinstance(page_data.get("solutionMeta"), dict) else {},
                "outOfMargin": out_of_margin,
                "buzzwords": buzz_hits,
                "titleTakeawayDup": title_takeaway_dup,
                "bulletRisk": bullet_risk,
                "hollowCards": hollow_cards,
                "emptySky": empty_sky,
                "minBodyFont": min_body,
                "medianBodyFont": median_body,
                "textCount": len(texts),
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
    contrast_sigs: set[str] = set()
    contrast_raw_cnt = 0
    for iss in issues:
        if iss.get("code") == "LowTextContrast":
            contrast_raw_cnt += 1
            msg = str(iss.get("message") or "")
            m_hex = re.search(r"#[0-9A-Fa-f]{6}", msg)
            m_rat = re.search(r"\((\d+\.\d+):1\)", msg)
            rat_bucket = f"{float(m_rat.group(1)):.1f}" if m_rat else "0.0"
            contrast_sigs.add(f"{m_hex.group(0) if m_hex else 'unk'}@{rat_bucket}")
    contrast_unique = len(contrast_sigs)

    overlap_cnt = sum(1 for s in suggestions if s.get("code") in ("TextOverlap", "LineTextOverlap"))
    jitter_cnt = sum(1 for s in suggestions if s.get("code") == "EdgeJitter")
    boxed_ratio = float(design_audit.get("boxedCardPageRatio") or 0.0)
    avg_ws = sum(p["whitespace"] for p in page_infos) / n_pages
    margin_hits = sum(p["outOfMargin"] for p in page_infos)
    all_medians = sorted(p["medianBodyFont"] for p in page_infos)
    deck_median_font = all_medians[len(all_medians) // 2] if all_medians else 12.0
    inferred_genre = infer_genre(avg_ws, deck_median_font, n_pages)
    anti_gaming_triggered = False
    if declared_genre == "auto":
        effective_genre = inferred_genre
    elif GENRE_PROFILES[declared_genre]["strictness"] < GENRE_PROFILES[inferred_genre]["strictness"]:
        # One-way anti-gaming guard: prevent claiming a looser genre (e.g. report) on a sparse/short deck
        effective_genre = inferred_genre
        anti_gaming_triggered = True
    else:
        effective_genre = declared_genre
    profile = GENRE_PROFILES[effective_genre]
    genre_mismatch = (declared_genre != "auto") and (declared_genre != inferred_genre)
    genre_audit = {
        "declared": declared_genre,
        "inferred": inferred_genre,
        "effective": effective_genre,
        "mismatch": genre_mismatch,
        "antiGamingTriggered": anti_gaming_triggered,
        "telemetry": f"留白 {avg_ws * 100:.1f}% · 正文中位字号 {deck_median_font:.1f}pt · {n_pages} 页",
    }

    # --- Hard Deterministic P0 Blockers + Review Gates ---
    blockers: list[str] = []
    review_gates: list[str] = []
    if dead_image_pages > 0:
        blockers.append(f"P0-2 整页死图：{dead_image_pages} 页内容页疑似整页静态图")
    if err_cnt > 0 or overlap_cnt > 0:
        blockers.append(f"P0-3 结构错误或严重遮挡：errors={err_cnt}, overlaps={overlap_cnt}")
    if severe_contrast_issues > 0:
        review_gates.append(f"R0-1 采样低对比度复核：检测到 {severe_contrast_issues} 处估算 <2.8:1，需看渲染图人工确认")
    p0_1_status = "已核验（原文一致 ✅）" if source_checked else "N/A（未提供原文对照，无法自动核验）"

    # --- 20 Deterministic Hygiene Gate Checks (45 pts internal hygiene gauge) ---
    def _chk(cid: str, dim: str, name: str, max_pt: float, pen: float, basis: str) -> dict[str, Any]:
        sc = round(max(0.0, max_pt - pen), 1)
        status = "PASS" if sc >= max_pt - 1e-6 else ("PARTIAL" if sc >= max_pt * 0.5 else "FAIL")
        return {"id": cid, "dim": dim, "name": name, "max": max_pt, "score": sc, "status": status, "basis": basis}

    ws_lo, ws_hi = float(profile["ws_lo"]), float(profile["ws_hi"])
    font_floor = float(profile["font_floor"])
    card_cap = float(profile["card_cap"])
    takeaway_cap = float(profile["takeaway_cap"])
    max_textboxes = int(profile["max_textboxes"])
    overloaded_pages = [p for p in page_infos if p["pageType"] == "content" and p["textCount"] > max_textboxes]

    auto_checks: list[dict[str, Any]] = []
    auto_checks.append(_chk("A1.1", "D1", "Schema / 路径 / 图标合规", 3.0, min(3.0, err_cnt * 1.5), f"errors={err_cnt}" if err_cnt else "0 错误"))
    auto_checks.append(_chk("A1.2", "D1", "非死图原生可编辑", 3.0, min(3.0, dead_image_pages * 2.0), f"疑似死图 {dead_image_pages} 页" if dead_image_pages else "100% 原生可编辑"))
    auto_checks.append(_chk("A1.3", "D1", "真表格/真图表（反形状拼假表）", 2.5, min(2.5, total_fake_table_pages * 1.2), f"疑似假表 {total_fake_table_pages} 页" if total_fake_table_pages else "无形状拼假表"))
    n_fonts = len(primary_fonts)
    auto_checks.append(_chk("A1.4", "D1", "全稿字体族克制（≤2 种）", 1.5, min(1.5, max(0, n_fonts - 2) * 0.5), f"使用 {n_fonts} 种主字体（{', '.join(sorted(primary_fonts)[:3])}）"))

    auto_checks.append(_chk("A2.1", "D2", "左右安全边距（≥28px）", 2.5, min(2.5, (margin_hits / n_pages) * 2.5), f"越界 {margin_hits} 处" if margin_hits else "全部在安全区内"))
    ws_pen = min(2.5, (ws_lo - avg_ws) * 20.0) if avg_ws < ws_lo else (min(1.5, (avg_ws - ws_hi) * 12.0) if avg_ws > ws_hi else 0.0)
    auto_checks.append(_chk("A2.2", "D2", f"体裁并集留白率（{ws_lo * 100:.0f}–{ws_hi * 100:.0f}%）", 2.5, ws_pen, f"实测平均留白 {avg_ws * 100:.1f}%"))
    void_hits = total_hollow_cards + total_empty_sky
    auto_checks.append(_chk("A2.3", "D2", "无卡内空洞与上半区空天", 2.0, min(2.0, (void_hits / n_pages) * 2.5), f"空洞 {total_hollow_cards} 处 / 空天 {total_empty_sky} 页" if void_hits else "纵深空间均衡"))
    auto_checks.append(_chk("A2.4", "D2", "文本与线条零重叠", 3.0, min(3.0, overlap_cnt * 1.5), f"重叠 {overlap_cnt} 处" if overlap_cnt else "0 重叠"))
    auto_checks.append(_chk("A2.5", "D2", "同列对齐精度（零 EdgeJitter）", 2.0, min(2.0, (jitter_cnt / n_pages) * 2.5), f"{jitter_cnt}/{n_pages} 页存在 2–5px 轻微抖动" if jitter_cnt else "对齐精准"))

    small_body_pages = sum(1 for p in page_infos if p["minBodyFont"] < font_floor)
    auto_checks.append(_chk("A3.1", "D3", f"体裁正文字号底线（≥{font_floor:.1f}pt）", 3.0, min(3.0, (small_body_pages / n_pages) * 4.0), f"{small_body_pages}/{n_pages} 页正文 <{font_floor:.1f}pt" if small_body_pages else f"全部长正文 ≥{font_floor:.1f}pt"))
    content_pages = [p for p in page_infos if p["pageType"] == "content"]
    good_hier = sum(1 for p in content_pages if p["hierRatio"] >= 1.25)
    hier_rate = good_hier / max(1, len(content_pages))
    auto_checks.append(_chk("A3.2", "D3", "4 级字号阶梯比（≥1.25×）", 2.0, 0.0 if hier_rate >= 0.9 else min(2.0, (0.9 - hier_rate) * 5.0), f"{good_hier}/{max(1, len(content_pages))} 页达标"))
    auto_checks.append(_chk("A3.3", "D3", "多行长正文左对齐", 2.0, min(2.0, total_centered_body_pages * 0.5), f"{total_centered_body_pages} 页多行正文居中" if total_centered_body_pages else "多行正文均左对齐"))
    auto_checks.append(_chk("A3.4", "D3", "无 • 跨字库混排抖动", 1.5, min(1.5, total_bullet_risks * 0.75), f"{total_bullet_risks} 页存在 • 中英混排" if total_bullet_risks else "无混排风险"))
    auto_checks.append(_chk("A3.5", "D3", "像素对比度达标", 2.5, min(2.5, contrast_unique * 0.4), f"{contrast_unique} 组色阶对比度偏紧（去重前 {contrast_raw_cnt} 处）" if contrast_unique else "0 对比度告警"))

    takeaway_ratio = takeaway_pages / n_pages
    chrome_pen = min(2.0, chrome_violations * 0.5 + (0.5 if takeaway_ratio > takeaway_cap else 0.0))
    chrome_txt = []
    if chrome_violations:
        chrome_txt.append(f"{chrome_violations} 页外壳违规")
    if takeaway_ratio > takeaway_cap:
        chrome_txt.append(f"底栏占比 {takeaway_pages}/{n_pages} 超 {effective_genre} 建议({takeaway_cap * 100:.0f}%)")
    auto_checks.append(_chk("A4.1", "D4", "Page Chrome 与体裁底栏规范", 2.0, chrome_pen, "；".join(chrome_txt) or "页型外壳与底栏占比规范"))

    if n_pages >= 6 and dark_pages == 0:
        pacing_pen, pacing_txt = 1.5, "全浅色无深浅呼吸节奏"
    elif n_pages >= 6 and dark_pages == n_pages:
        pacing_pen, pacing_txt = 0.5, f"全深色（{dark_pages}/{n_pages} 页，缺少亮色呼吸变化）"
    else:
        pacing_pen, pacing_txt = 0.0, f"含 {dark_pages}/{n_pages} 页深色页，明暗有节奏"
    auto_checks.append(_chk("A4.2", "D4", "深浅/焦点页节奏", 2.0, pacing_pen, pacing_txt))

    card_pen = min(1.5, max(0.0, boxed_ratio - card_cap) * 5.0) + (1.0 if max_consec_cards >= 3 else 0.0)
    auto_checks.append(_chk("A4.3", "D4", f"卡片占比(≤{card_cap * 100:.0f}%)与禁连页同构", 2.5, min(2.5, card_pen), f"卡片页 {boxed_ratio * 100:.0f}%，最长连续同构多卡 {max_consec_cards} 页"))
    auto_checks.append(_chk("A4.4", "D4", "图片原始纵横比零拉伸", 2.0, min(2.0, total_stretched_images * 0.5), f"{total_stretched_images} 张图片比例失真" if total_stretched_images else "全部图片比例正常"))
    auto_checks.append(_chk("A4.5", "D4", "正文配图零跨页复读", 1.5, min(1.5, (dup_image_excess / n_pages) * 3.0), f"正文配图复读 {dup_image_excess} 次" if dup_image_excess else "无正文配图复读"))
    copy_hits = total_buzzwords + total_title_takeaway_dups
    auto_checks.append(_chk("A4.6", "D4", "常见套话与标题/底栏复读初筛", 2.0, min(2.0, copy_hits * 0.6), f"套话 {total_buzzwords} 处 / 标题底栏复读 {total_title_takeaway_dups} 页" if copy_hits else "未检出明显套话或复读"))

    hygiene_score = round(sum(c["score"] for c in auto_checks), 1)
    hygiene_pct = round(hygiene_score / 45.0 * 100.0, 1)

    # Pure Hygiene Gate Capping (zero deduction from quality score)
    if blockers or hygiene_pct < 50.0:
        gate_status = "BLOCK"
        gate_cap: str | None = "D"
    elif hygiene_pct < 70.0:
        gate_status = "WARN"
        gate_cap = "C"
    elif hygiene_pct < 85.0:
        gate_status = "WARN"
        gate_cap = "B"
    else:
        gate_status = "PASS"
        gate_cap = None

    # --- Per-Slide Hygiene Deduction Breakdown (0..45) ---
    slide_scores: list[dict[str, Any]] = []
    seen_content_images: set[str] = set()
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
            ps -= min(6.0, pinfo["severeContrast"] * 3.0)
            pnotes.append(f"对比度复核×{pinfo['severeContrast']}")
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
            pnotes.append("多行正文居中")
        if pinfo["bulletRisk"]:
            ps -= 2.5
            pnotes.append("•混排风险")
        if pinfo["stretchedImgs"]:
            ps -= min(4.0, pinfo["stretchedImgs"] * 2.0)
            pnotes.append(f"图片拉伸×{pinfo['stretchedImgs']}")
        if pinfo["buzzwords"]:
            ps -= min(4.0, len(pinfo["buzzwords"]) * 2.0)
            pnotes.append("套话")
        if pinfo["titleTakeawayDup"]:
            ps -= 2.0
            pnotes.append("标题底栏复读")
        if pinfo["pageType"] == "content" and pinfo["textCount"] > max_textboxes:
            ps -= 2.5
            pnotes.append(f"单页过载({pinfo['textCount']}框>{max_textboxes})")
        p_dups = [im for im in pinfo["contentImages"] if im in seen_content_images]
        seen_content_images.update(pinfo["contentImages"])
        if p_dups:
            ps -= 2.0
            pnotes.append("复用正文图")

        slide_scores.append(
            {
                "page": f"P{pinfo['index']:02d}",
                "rel": rel,
                "pageType": pinfo["pageType"],
                "whitespace": round(pinfo["whitespace"] * 100.0, 1),
                "hygieneScore": round(max(0.0, ps), 1),
                "notes": "；".join(pnotes) or "0 扣分 ✅",
            }
        )

    avg_slide_hygiene = round(sum(s["hygieneScore"] for s in slide_scores) / max(1, len(slide_scores)), 1)

    # --- Evidence Page-Existence Check (P2-1) ---
    invalid_page_refs: list[str] = []
    for judge_lbl, ev_map in (("A", ev_a), ("B", ev_b), ("C", ev_c)):
        for cid, ev_txt in ev_map.items():
            for m_pg in PAGE_NUM_EXTRACT_RE.finditer(ev_txt):
                pg_num = int(m_pg.group(1) or m_pg.group(2))
                if pg_num < 1 or pg_num > n_pages:
                    invalid_page_refs.append(f"{judge_lbl}:{cid} 引用 {m_pg.group(0)} 超出 1..{n_pages}")
    if invalid_page_refs and strict_evidence:
        raise ValueError(f"Invalid page reference in evidence: {'; '.join(invalid_page_refs)}")

    # --- Layer 2: 100-pt Quality Score (Dual-Track v2/v3 + Mandatory Dual-Trigger Arbitration) ---
    quality_items: list[dict[str, Any]] = []
    arbitration_flags: list[str] = []
    quality_total: float | None = None
    final_total: float | None = None
    cap_reason: str | None = None
    dual_judge = visual_a is not None and visual_b is not None
    evidence_count = 0

    if visual_a is not None:
        min_item_ratio = 1.0
        total_a = round(sum(visual_a[m["id"]] for m in active_checks), 1)
        total_b = round(sum(visual_b[m["id"]] for m in active_checks), 1) if visual_b is not None else None
        total_diff_triggered = bool(total_b is not None and abs(total_a - total_b) > 6.0)
        any_item_resolved_by_c = False
        per_item_unresolved = False

        for meta in active_checks:
            cid = meta["id"]
            sa = visual_a[cid]
            eva = ev_a.get(cid, "")
            if visual_b is not None:
                sb = visual_b[cid]
                evb = ev_b.get(cid, "")
                diff_abs = abs(sa - sb)
                diff_pct = diff_abs / meta["max"]
                needs_arb = (diff_pct > 0.15) and (diff_abs >= 1.5)
                sc_c = visual_c.get(cid) if visual_c else None
                evc = ev_c.get(cid, "")
                if sc_c is not None and (needs_arb or total_diff_triggered):
                    merged_sc = _round_half(float(statistics.median([sa, sb, sc_c])))
                    resolved_by_c = True
                    any_item_resolved_by_c = True
                else:
                    merged_sc = _round_half((sa + sb) / 2.0)
                    resolved_by_c = False
                if needs_arb and not resolved_by_c:
                    per_item_unresolved = True
                    arbitration_flags.append(f"{cid} 分歧 {diff_pct * 100:.0f}% (评委A={sa}, 评委B={sb})")
                ev_parts = []
                if eva:
                    ev_parts.append(f"A: {eva}")
                if evb:
                    ev_parts.append(f"B: {evb}")
                if resolved_by_c:
                    ev_parts.append(f"C仲裁={sc_c}" + (f"({evc})" if evc else ""))
                ev_joined = " ｜ ".join(ev_parts)
                if ev_joined:
                    evidence_count += 1
                min_item_ratio = min(min_item_ratio, merged_sc / meta["max"])
                quality_items.append(
                    {
                        **meta,
                        "scoreA": sa,
                        "scoreB": sb,
                        "scoreC": sc_c if resolved_by_c else None,
                        "score": merged_sc,
                        "arbitrate": needs_arb and not resolved_by_c,
                        "resolvedByC": resolved_by_c,
                        "evidence": ev_joined,
                    }
                )
            else:
                if eva:
                    evidence_count += 1
                min_item_ratio = min(min_item_ratio, sa / meta["max"])
                quality_items.append(
                    {**meta, "scoreA": sa, "scoreB": None, "scoreC": None, "score": sa, "arbitrate": False, "resolvedByC": False, "evidence": eva}
                )

        if total_diff_triggered and (per_item_unresolved or not any_item_resolved_by_c):
            arbitration_flags.insert(0, f"总分差 {abs(total_a - total_b):.1f} 分 > 6.0 (评委A={total_a}, 评委B={total_b})")

        quality_total = round(sum(item["score"] for item in quality_items), 1)
        if arbitration_flags:
            final_total = None
            grade, verdict = _provisional_grade(gate_status, gate_cap, pending_arbitration=True)
            is_certified = False
        else:
            final_total = quality_total
            grade, verdict, cap_reason = _overall_grade(
                final_total,
                gate_cap=gate_cap,
                hygiene_pct=hygiene_pct,
                min_item_ratio=min_item_ratio,
            )
            is_certified = True
    else:
        for meta in active_checks:
            quality_items.append(
                {**meta, "scoreA": None, "scoreB": None, "scoreC": None, "score": None, "arbitrate": False, "resolvedByC": False, "evidence": ""}
            )
        grade, verdict = _provisional_grade(gate_status, gate_cap)
        is_certified = False

    plan_data: dict[str, Any] | None = None
    resolved_plan = Path(plan_path).expanduser().resolve() if plan_path else (root / "solution-plan.yaml")
    if resolved_plan.is_file():
        loaded_plan = _load_structured(resolved_plan)
        if isinstance(loaded_plan, dict):
            plan_data = loaded_plan

    solution_quality = _evaluate_solution_quality(
        page_infos,
        effective_genre,
        declared_genre=declared_genre,
        plan_data=plan_data,
    )

    # --- Top 5 Priority Fix List (ranked by impact * fixability; surfaces S0-S10 FAIL/WARN first!) ---
    fix_candidates: list[dict[str, Any]] = []
    if solution_quality.get("enabled"):
        for sc in solution_quality.get("checks") or []:
            if sc["status"] in ("FAIL", "WARN"):
                gap_val = 5.0 if sc["status"] == "FAIL" else 2.0
                fx = 0.90
                fix_candidates.append(
                    {
                        "source": "内容质量(S)",
                        "id": sc["id"],
                        "name": sc["name"],
                        "gap": gap_val,
                        "fixability": fx,
                        "priority": round(gap_val * fx * 2.5, 2),
                        "detail": f"{sc['reason']} -> {sc['suggestion']}",
                    }
                )
    for c in auto_checks:
        gap = round(c["max"] - c["score"], 1)
        if gap > 0.0:
            fx = HYGIENE_FIXABILITY.get(c["id"], 0.8)
            fix_candidates.append(
                {
                    "source": "卫生门禁",
                    "id": c["id"],
                    "name": c["name"],
                    "gap": gap,
                    "fixability": fx,
                    "priority": round(gap * fx * 2.2, 2),
                    "detail": c["basis"],
                }
            )
    if quality_total is not None:
        for q in quality_items:
            if q["score"] is not None:
                gap = round(q["max"] - q["score"], 1)
                if gap >= 1.0:
                    fx = float(q.get("fix") or 0.8)
                    fix_candidates.append(
                        {
                            "source": f"质量分({rubric})",
                            "id": q["id"],
                            "name": q["name"],
                            "gap": gap,
                            "fixability": fx,
                            "priority": round(gap * fx, 2),
                            "detail": q.get("evidence") or q["criteria"],
                        }
                    )
    fix_candidates.sort(key=lambda x: (-x["priority"], -x["gap"], x["id"]))
    top_fixes = fix_candidates[:5]

    advisories: list[str] = [f"演讲备注（notes）覆盖度：`{notes_present}/{n_pages}` 页"]
    if not is_imported_pptx:
        advisories.append(f"PPTD `$token` 主题纯度：检测到 `{total_hardcoded_colors}` 处硬编码色值")
    if overloaded_pages:
        ov_pages = "、".join(f"P{p['index']:02d}({p['textCount']}框)" for p in overloaded_pages[:5])
        advisories.append(f"单页文本框过载预警（`{effective_genre}` 建议 ≤{max_textboxes} 框）：{ov_pages}")
    if invalid_page_refs:
        advisories.append(f"页码证据越界告警（共 {n_pages} 页）：{'; '.join(invalid_page_refs)}")
    if is_certified and evidence_count == 0:
        advisories.append("本次人工视觉分未附页码依据（建议用 `V5.1=8@P01:理由` 或 JSON `{score, evidence}` 增强可复核性）")

    # Unified delivery gate: prevent "validate 100 + content FAIL + 待看图" from appearing shippable
    sq_status = str(solution_quality.get("summaryStatus") or "EXEMPT")
    delivery_blockers: list[str] = []
    if gate_status == "BLOCK" or err_cnt > 0:
        delivery_blockers.append(f"卫生门禁阻断或存在 {err_cnt} 个错误")
    if sq_status == "FAIL":
        failed_s = [c["id"] for c in (solution_quality.get("checks") or []) if c["status"] == "FAIL"]
        delivery_blockers.append(f"客户方案内容检查 FAIL（{', '.join(failed_s)}）")
    if not is_certified:
        delivery_blockers.append("视觉质量分尚未完成（待看图或待仲裁）")
    if gate_status == "BLOCK" or err_cnt > 0:
        delivery_status = "BLOCKED"
    elif delivery_blockers:
        delivery_status = "PENDING_REVIEW"
    else:
        delivery_status = "DELIVERABLE"
    scene_mode = str((plan_data or {}).get("scene") or "standalone-report")

    return {
        "title": title,
        "manifest": display_source or str(manifest_path),
        "sourceType": "pptx" if is_imported_pptx else "pptd",
        "sceneMode": scene_mode,
        "rubric": rubric,
        "genre": effective_genre,
        "genreLabel": profile["label"],
        "genreAudit": genre_audit,
        "pages": len(slide_scores),
        "certified": is_certified,
        "deliveryStatus": delivery_status,
        "deliveryBlockers": delivery_blockers,
        "dualJudge": dual_judge,
        "evidenceCount": evidence_count,
        "gateStatus": gate_status,
        "gateCap": gate_cap,
        "capReason": cap_reason,
        "hygieneScore": hygiene_score,
        "hygieneMax": 45.0,
        "hygienePct": hygiene_pct,
        "avgSlideHygiene": avg_slide_hygiene,
        "qualityScore": quality_total,
        "totalScore": final_total,
        "grade": grade,
        "verdict": verdict,
        "blockers": blockers,
        "reviewGates": review_gates,
        "p0_1Status": p0_1_status,
        "arbitrationFlags": arbitration_flags,
        "topFixes": top_fixes,
        "solutionQuality": solution_quality,
        "autoChecks": auto_checks,
        "qualityChecks": quality_items,
        "slides": slide_scores,
        "advisories": advisories,
        "summary": {
            "errors": err_cnt,
            "warnings": warn_cnt,
            "avgWhitespacePct": round(avg_ws * 100.0, 1),
            "darkFocalPages": dark_pages,
            "overloadedPages": len(overloaded_pages),
            "notesCoverage": f"{notes_present}/{n_pages}",
        },
    }


def format_markdown_report(
    result: dict[str, Any],
    *,
    include_rubric: bool = True,
    render_dir: str | None = None,
) -> str:
    """Render the Pure Gate + Auto-Verified Genre + 100-pt Evidence Dual-Judge Markdown report."""
    s = result["summary"]
    ga = result.get("genreAudit") or {}
    n_q_header = len(result["qualityChecks"])
    d_status = result.get("deliveryStatus") or "PENDING_REVIEW"
    d_blockers = result.get("deliveryBlockers") or []
    d_badge = "✅ DELIVERABLE（可正式交付）" if d_status == "DELIVERABLE" else (
        "⛔ BLOCKED（阻断交付）" if d_status == "BLOCKED" else "⚠️ PENDING_REVIEW（待复核稿 · 不可直接作终稿）"
    )
    lines: list[str] = [
        f"# PPT 质量评分报告：{result['title']}",
        "",
        f"> **OpenPPT 纯门控评测体系**（`skills/open-ppt/reference/scoring-rubric.md`）：20 项机审作**零扣分卫生门禁（≥85% 不封顶 / 70–84% 封顶 B / 50–69% 封顶 C / <50% 阻断 D）**；{n_q_header} 项质量分直接采用 **100 分制（0.5 步进，支持页码证据与双评仲裁）**；按体裁 `{result['genreLabel']}` 独立定标。",
        "",
        f"- **交付判定**：**{d_badge}**" + (f"（未解决项：{'；'.join(d_blockers)}）" if d_blockers else ""),
        f"- **使用场景**：`{result.get('sceneMode', 'standalone-report')}`",
    ]
    if result["certified"] and result["totalScore"] is not None:
        judge_tag = "双评均分" if result["dualJudge"] else "单评（建议双评防噪声）"
        lines.append(
            f"- **评测三元组**：**等级 `{result['grade']}`** ｜ **质量分 `{result['totalScore']:.1f} / 100`**（{judge_tag}） ｜ **卫生门禁 `{result['hygienePct']:.0f}% ({result['gateStatus']})`**"
        )
        lines.append(f"- **综合定级**：{result['verdict']}")
        if result.get("capReason"):
            lines.append(f"- **封顶/降档条款**：⚠️ {result['capReason']}")
    elif result.get("arbitrationFlags") and result.get("qualityScore") is not None:
        lines.append(
            f"- **评测三元组**：**`{result['grade']}`** ｜ **暂定均分 `{result['qualityScore']:.1f} / 100`（未认证）** ｜ **卫生门禁 `{result['hygienePct']:.0f}% ({result['gateStatus']})`**"
        )
        lines.append("- **仲裁阻断**：⚠️ 双评分歧未仲裁，补录 `--visual-c` 后出正式认证")
    else:
        lines.append(
            f"- **评测三元组**：**`{result['grade']}`** ｜ **质量分 `_待看图_ / 100`** ｜ **卫生门禁 `{result['hygienePct']:.0f}% ({result['gateStatus']})`**"
        )
        lines.append(f"- **当前状态**：{result['verdict']}")

    lines.append(
        f"- **卫生门禁（Gate）**：**`{result['gateStatus']}`**（20 项达成 `{result['hygieneScore']:.1f} / 45`，`{result['hygienePct']:.0f}%`，逐页均分 `{result['avgSlideHygiene']:.1f} / 45`，封顶：`{result.get('gateCap') or '无封顶'}`）"
    )
    lines.append(
        f"- **基础体检**：共 `{result['pages']}` 页（`{result['sourceType']}`，体裁 `{result['genre']}`） · `errors={s['errors']}` · 并集留白 `{s['avgWhitespacePct']}%` · 深色页 `{s['darkFocalPages']}` 页"
    )
    if ga.get("antiGamingTriggered"):
        lines.append(
            f"- **防宽松作弊锁已触发**：🔒 声明体裁 `{ga['declared']}` 比实测遥测（{ga['telemetry']}）更宽松，已自动收紧至 `{ga['effective']}` 定标"
        )
    elif ga.get("mismatch"):
        lines.append(
            f"- **体裁自动校验提示**：⚠️ 声明体裁为 `{ga['declared']}`，但实测遥测（{ga['telemetry']}）更符合 `{ga['inferred']}`，请确认体裁选择是否合理"
        )
    elif ga.get("declared") == "auto":
        lines.append(f"- **体裁自动判定**：已依据实测遥测（{ga['telemetry']}）自动匹配为 `{ga['effective']}`")

    lines.append(f"- **评分轨道**：`--rubric {result.get('rubric', 'v2')}`")
    lines.append(f"- **P0-1 数据与规则零篡改**：{result['p0_1Status']}")
    lines.append(
        f"- **确定性 P0 红线（P0-2/P0-3）**：{'；'.join(result['blockers']) if result['blockers'] else '无触发 ✅'}"
    )
    if result["reviewGates"]:
        lines.append(f"- **强制人工复核项（非自动判 D）**：{'；'.join(result['reviewGates'])}")
    if result["arbitrationFlags"]:
        lines.append(f"- **双评仲裁告警（总分差 >6 或单项 >15% 且 ≥1.5 分 ⚠️）**：{'；'.join(result['arbitrationFlags'])}")
    if render_dir:
        lines.append(f"- **渲染图目录**：`{render_dir}`")

    # Priority Top 5 Fix List
    top_fixes = result.get("topFixes") or []
    if top_fixes:
        lines.extend(
            [
                "",
                "## 优先修复清单（Top 5 · 按「分差 × 可修复性」排序）",
                "",
                "| 排序 | 来源 | 检查项 | 失分 | 可修复性 | 优先级 | 建议抓手与依据 |",
                "| :---: | :---: | :--- | :---: | :---: | :---: | :--- |",
            ]
        )
        for rank, fx in enumerate(top_fixes, start=1):
            lines.append(
                f"| **#{rank}** | {fx['source']} | `{fx['id']}` {fx['name']} | -{fx['gap']:.1f} | {fx['fixability']:.2f} | **{fx['priority']:.1f}** | {fx['detail']} |"
            )

    # Section 1: 100-pt Quality Score Table
    has_evidence = bool(result.get("evidenceCount"))
    rubric_tag = result.get("rubric", "v2")
    n_q = len(result["qualityChecks"])
    if include_rubric or result["qualityScore"] is not None:
        lines.extend(
            [
                "",
                f"## 一、质量评分表（`{rubric_tag}` 轨道 · {n_q} 项 · 满分 100 分 · 0.5 步进）",
                "",
            ]
        )
        if result["dualJudge"]:
            if has_evidence:
                lines.extend(
                    [
                        "| ID | 维度 | 质量检查项 | 满分 | 评委 A | 评委 B | 均分/仲裁 | 状态 | 页码证据 / 评审依据 |",
                        "| :---: | :---: | :--- | :---: | :---: | :---: | :---: | :---: | :--- |",
                    ]
                )
                for q in result["qualityChecks"]:
                    arb = "⚖️ C已仲裁" if q.get("resolvedByC") else ("⚠️ 需仲裁" if q["arbitrate"] else "✅")
                    ev_txt = q.get("evidence") or "—"
                    lines.append(f"| `{q['id']}` | {q['dim']} | {q['name']} | {q['max']:.0f} | {q['scoreA']:.1f} | {q['scoreB']:.1f} | **{q['score']:.1f}** | {arb} | {ev_txt} |")
            else:
                lines.extend(
                    [
                        "| ID | 维度 | 质量检查项 | 满分 | 评委 A | 评委 B | 均分/仲裁 | 状态 |",
                        "| :---: | :---: | :--- | :---: | :---: | :---: | :---: | :---: |",
                    ]
                )
                for q in result["qualityChecks"]:
                    arb = "⚖️ C已仲裁" if q.get("resolvedByC") else ("⚠️ 需仲裁" if q["arbitrate"] else "✅")
                    lines.append(f"| `{q['id']}` | {q['dim']} | {q['name']} | {q['max']:.0f} | {q['scoreA']:.1f} | {q['scoreB']:.1f} | **{q['score']:.1f}** | {arb} |")
        else:
            if has_evidence:
                lines.extend(
                    [
                        "| ID | 维度 | 质量检查项 | 满分 | 得分 | 页码证据 / 评审依据 |",
                        "| :---: | :---: | :--- | :---: | :---: | :--- |",
                    ]
                )
                for q in result["qualityChecks"]:
                    sc_s = f"**{q['score']:.1f}**" if q["score"] is not None else "_待看图_"
                    ev_txt = q.get("evidence") or "—"
                    lines.append(f"| `{q['id']}` | {q['dim']} | {q['name']} | {q['max']:.0f} | {sc_s} | {ev_txt} |")
            else:
                lines.extend(
                    [
                        "| ID | 维度 | 质量检查项 | 评审锚点（契合体裁） | 满分 | 得分 |",
                        "| :---: | :---: | :--- | :--- | :---: | :---: |",
                    ]
                )
                for q in result["qualityChecks"]:
                    sc_s = f"**{q['score']:.1f}**" if q["score"] is not None else "_待看图_"
                    lines.append(f"| `{q['id']}` | {q['dim']} | {q['name']} | {q['criteria']} | {q['max']:.0f} | {sc_s} |")

        if result["certified"] and result["totalScore"] is not None:
            if result["dualJudge"]:
                if has_evidence:
                    lines.append(f"| **总计** | — | **纯质量均分（卫生仅作封顶不扣分）** | **100** | — | — | **{result['totalScore']:.1f}** | **{result['grade']}** | 门禁 `{result['gateStatus']}` ({result['hygienePct']:.0f}%) |")
                else:
                    lines.append(f"| **总计** | — | **纯质量均分（卫生仅作封顶不扣分）** | **100** | — | — | **{result['totalScore']:.1f}** | **{result['grade']}** |")
            else:
                if has_evidence:
                    lines.append(f"| **总计** | — | **纯质量总分（卫生仅作封顶不扣分）** | **100** | **{result['totalScore']:.1f}（{result['grade']}）** | 门禁 `{result['gateStatus']}` ({result['hygienePct']:.0f}%) |")
                else:
                    lines.append(f"| **总计** | — | **纯质量总分（卫生仅作封顶不扣分）** | — | **100** | **{result['totalScore']:.1f}（{result['grade']}）** |")

    # Section: Solution-Mode Content Quality Checks (separate from visual hygiene)
    sq = result.get("solutionQuality") or {}
    if sq.get("exempt"):
        lines.extend(
            [
                "",
                "## 客户方案内容质量检查（与视觉卫生独立展示）",
                "",
                f"- **状态**：`EXEMPT`（{sq.get('exemptReason')}）",
            ]
        )
    elif sq.get("enabled"):
        lines.extend(
            [
                "",
                f"## 客户方案内容质量检查（S0–S10 · 与视觉卫生独立展示，当前 `{sq.get('summaryStatus')}`）",
                "",
                "| ID | 检查项 | 判定性质 | 状态 | 命中页码/项 | 触发原因 | 修改建议 |",
                "| :---: | :--- | :---: | :---: | :--- | :--- | :--- |",
            ]
        )
        for sc in sq.get("checks") or []:
            pgs = ", ".join(sc["pages"]) if sc["pages"] else "—"
            lines.append(
                f"| `{sc['id']}` | {sc['name']} | {sc['mode']} | **{sc['status']}** | {pgs} | {sc['reason']} | {sc['suggestion']} |"
            )
        rhythm_list = sq.get("readingRhythm") or []
        if rhythm_list:
            seq_str = " → ".join(f"{r['page']}({r['label']})" for r in rhythm_list)
            lines.extend(["", f"- **实际画面阅读节奏序列**：{seq_str}"])
        cov_rows = sq.get("coverageTable") or []
        if cov_rows:
            lines.extend(
                [
                    "",
                    "### 检查项覆盖表（基于 `solution-plan.yaml`）",
                    "",
                    "| 编码 | 检查项 | 状态 | 对应页码 | 输入材料 | 具体核验点 | 输出结果 |",
                    "| :---: | :--- | :---: | :---: | :--- | :--- | :--- |",
                ]
            )
            for cr in cov_rows:
                pgs_s = ", ".join(cr["pages"]) if cr["pages"] else ("—" if cr["status"] == "待确认" else "⚠️ 缺失")
                lines.append(
                    f"| `{cr['code']}` | {cr['name']} | {cr['status']} | {pgs_s} | {cr['materials']} | {cr['verifyPoints']} | {cr['output']} |"
                )

    # Section 2: 20-item Hygiene Gate Table
    lines.extend(
        [
            "",
            f"## 二、卫生门禁明细表（20 项 Auto · 零扣分纯封顶，当前 `{result['gateStatus']}` {result['hygienePct']:.0f}%）",
            "",
            "| ID | 维度 | 检查项 | 满分 | 得分 | 状态 | 实测依据与扣分明细 |",
            "| :---: | :---: | :--- | :---: | :---: | :---: | :--- |",
        ]
    )
    for c in result["autoChecks"]:
        lines.append(f"| `{c['id']}` | {c['dim']} | {c['name']} | {c['max']:.1f} | **{c['score']:.1f}** | {c['status']} | {c['basis']} |")

    # Section 3: Per-Slide Hygiene Breakdown
    lines.extend(
        [
            "",
            "## 三、逐页卫生扣分清单（每页 45 分制）",
            "",
            "| 页码 | 页面文件 | 页型 | 并集留白 | 卫生分 (/45) | 实测扣分点 |",
            "| :---: | :--- | :---: | :---: | :---: | :--- |",
        ]
    )
    for sl in result["slides"]:
        lines.append(f"| {sl['page']} | `{sl['rel']}` | {sl['pageType']} | {sl['whitespace']:.1f}% | **{sl['hygieneScore']:.1f}** | {sl['notes']} |")
    lines.append(
        f"| **均值** | **全稿 {result['pages']} 页平均** | — | {s['avgWhitespacePct']:.1f}% | **{result['avgSlideHygiene']:.1f}** | 门禁状态：`{result['gateStatus']}`（封顶：`{result.get('gateCap') or '无'}`） |"
    )

    lines.extend(["", "## 四、工程附加建议（Advisory · 不计入总分）", ""])
    for adv in result["advisories"]:
        lines.append(f"- {adv}")

    return "\n".join(lines) + "\n"

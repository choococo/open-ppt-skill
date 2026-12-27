"""
PPTD v2 静态校验器（供智能体生成后自检或 CI 校验）。

用法：
  python scripts/validate_pptd.py <PPTD工程目录或.pptd文件> [--json]
"""

import argparse
import json
import os
import re
import sys
from pathlib import Path

import yaml

_SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)
import pptd_icon  # noqa: E402

VALID_ELEMENT_TYPES = {"text", "shape", "line", "image", "icon", "table", "chart"}
VALID_CHART_TYPES = {
    "bar",
    "line",
    "area",
    "scatter",
    "bubble",
    "candlestick",
    "pie",
    "radar",
    "waterfall",
    "heatmap",
    "treemap",
    "sunburst",
    "sankey",
}
HEX_COLOR_RE = re.compile(r"^#([0-9A-Fa-f]{3}|[0-9A-Fa-f]{4}|[0-9A-Fa-f]{6}|[0-9A-Fa-f]{8})$")


def _locate_manifest(src_path):
    p = Path(src_path).expanduser().resolve()
    if p.is_file() and p.suffix.lower() == ".pptd":
        return p.parent, p
    if p.is_dir():
        manifests = sorted(f for f in p.iterdir() if f.is_file() and f.suffix.lower() == ".pptd")
        if len(manifests) == 1:
            return p, manifests[0]
        if len(manifests) > 1:
            raise ValueError("发现多个 .pptd 文件，请显式传入目标文件路径")
        raise FileNotFoundError("目录中未找到 .pptd 清单文件")
    raise FileNotFoundError(f"输入路径不存在: {src_path}")


def _hex6(val, colors):
    if not val or not isinstance(val, str):
        return None
    s = val.strip()
    if s.startswith("$"):
        s = str(colors.get(s[1:]) or "").strip()
    h = s.lstrip("#")
    if len(h) == 3 and re.fullmatch(r"[0-9A-Fa-f]{3}", h):
        return "".join(ch * 2 for ch in h).upper()
    if len(h) in (6, 8) and re.fullmatch(r"[0-9A-Fa-f]+", h):
        return h[:6].upper()
    return None


def _rel_luminance(hex6):
    def _lin(c):
        v = c / 255.0
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4

    r, g, b = int(hex6[0:2], 16), int(hex6[2:4], 16), int(hex6[4:6], 16)
    return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)


def contrast_ratio(fg_hex6, bg_hex6):
    """计算 WCAG 2.1 对比度（范围 1.0 ~ 21.0）。"""
    l1 = _rel_luminance(fg_hex6)
    l2 = _rel_luminance(bg_hex6)
    hi, lo = (l1, l2) if l1 >= l2 else (l2, l1)
    return (hi + 0.05) / (lo + 0.05)


def _check_color(val, colors, loc, errors):
    if val is None or not isinstance(val, str):
        return
    s = val.strip()
    if not s or s.lower() in ("none", "transparent"):
        return
    if s.startswith("$"):
        if s[1:] not in colors:
            errors.append(
                {"level": "error", "location": loc, "code": "UnknownColorToken", "message": f"未定义的主题颜色 {s}"}
            )
    elif not HEX_COLOR_RE.match(s) and not re.match(r"^rgba?\(", s, re.I):
        errors.append(
            {"level": "warning", "location": loc, "code": "InvalidColorFormat", "message": f"疑似无效颜色值 {s!r}"}
        )


def _check_sankey_dag(srcs, tgts, loc, issues):
    adj = {}
    nodes = set()
    for u, v in zip(srcs, tgts):
        adj.setdefault(str(u), []).append(str(v))
        nodes.add(str(u))
        nodes.add(str(v))
    state = {}  # 0=unvisited, 1=visiting, 2=done

    def dfs(u):
        state[u] = 1
        for v in adj.get(u, []):
            st = state.get(v, 0)
            if st == 1:
                return True
            if st == 0 and dfs(v):
                return True
        state[u] = 2
        return False

    for n in nodes:
        if state.get(n, 0) == 0 and dfs(n):
            issues.append(
                {
                    "level": "error",
                    "location": loc,
                    "code": "CyclicGraphError",
                    "message": "sankey 存在环路（必须为有向无环图 DAG）",
                }
            )
            return


def _validate_chart(el, loc, colors, issues):
    data = el.get("data") or {}
    series = el.get("series") or []
    if not series:
        issues.append({"level": "error", "location": loc, "code": "EmptySeries", "message": "chart.series 不能为空"})
        return

    cols = data.get("cols")
    rows = data.get("rows")
    col_set = set()
    if cols is not None:
        if not isinstance(cols, list) or not cols:
            issues.append(
                {
                    "level": "error",
                    "location": loc,
                    "code": "EmptyColumnError",
                    "message": "chart.data.cols 必须为非空列表",
                }
            )
        else:
            seen = set()
            for c in cols:
                cs = str(c)
                if not cs.strip():
                    issues.append(
                        {
                            "level": "error",
                            "location": loc,
                            "code": "EmptyColumnError",
                            "message": "chart.data.cols 包含空列名",
                        }
                    )
                if cs in seen:
                    issues.append(
                        {
                            "level": "error",
                            "location": loc,
                            "code": "DuplicateColumnError",
                            "message": f"重复列名 {cs!r}",
                        }
                    )
                seen.add(cs)
            col_set = seen
            if isinstance(rows, list):
                for ri, row in enumerate(rows):
                    if not isinstance(row, list) or len(row) != len(cols):
                        issues.append(
                            {
                                "level": "error",
                                "location": f"{loc}.rows[{ri}]",
                                "code": "RowLengthError",
                                "message": "行长度与 cols 不一致",
                            }
                        )

    stack_by_type = {}
    for si, s in enumerate(series):
        if not isinstance(s, dict):
            continue
        stype = str(s.get("type") or "").lower()
        if stype not in VALID_CHART_TYPES:
            issues.append(
                {
                    "level": "error",
                    "location": f"{loc}.series[{si}]",
                    "code": "UnknownChartType",
                    "message": f"不支持的图表类型 {stype!r}",
                }
            )
            continue
        if s.get("stack"):
            prev = stack_by_type.get(stype)
            if prev and prev != s["stack"]:
                issues.append(
                    {
                        "level": "error",
                        "location": f"{loc}.series[{si}]",
                        "code": "StackModeMismatchError",
                        "message": "同类型 series 的 stack 模式冲突",
                    }
                )
            stack_by_type[stype] = s["stack"]
        enc = s.get("encode")
        if isinstance(enc, dict) and col_set:
            for ch, cname in enc.items():
                if cname is not None and str(cname) not in col_set:
                    issues.append(
                        {
                            "level": "error",
                            "location": f"{loc}.series[{si}].encode.{ch}",
                            "code": "UnknownColumnError",
                            "message": f"列名 {cname!r} 不在 data.cols 中",
                        }
                    )
        if (
            stype == "sankey"
            and isinstance(enc, dict)
            and col_set
            and isinstance(rows, list)
            and enc.get("source") in col_set
            and enc.get("target") in col_set
        ):
            ci_s = cols.index(enc["source"])
            ci_t = cols.index(enc["target"])
            _check_sankey_dag(
                [r[ci_s] for r in rows if len(r) > ci_s], [r[ci_t] for r in rows if len(r) > ci_t], loc, issues
            )
        if isinstance(s.get("fill"), str):
            _check_color(s["fill"], colors, f"{loc}.series[{si}].fill", issues)
        if isinstance(s.get("lineColor"), str):
            _check_color(s["lineColor"], colors, f"{loc}.series[{si}].lineColor", issues)


def _is_backdrop_image(el, canvas_w, canvas_h):
    """Return True for explicit or large SVG hybrid backdrops that sit under native text."""
    if el.get("elementType") != "image":
        return False
    if el.get("isBackdrop") is True or str(el.get("role") or "").lower() == "backdrop":
        return True
    src = str(el.get("src") or "").lower()
    b = el.get("bounds")
    if (
        src.endswith(".svg")
        and isinstance(b, list)
        and len(b) == 4
        and all(isinstance(v, (int, float)) for v in b)
    ):
        area = max(0.0, float(b[2])) * max(0.0, float(b[3]))
        if area >= max(1.0, canvas_w * canvas_h) * 0.45:
            return True
    return False


def _compute_design_audit(page_records, canvas_w, canvas_h):
    """Deterministic Lv.1 Design Linter: whitespace, balance, edge-alignment jitter, and card-grid ratio."""
    canvas_area = max(1.0, canvas_w * canvas_h)
    suggestions = []
    page_metrics = []
    boxed_card_pages = 0
    content_pages = 0

    for rec in page_records:
        rel = rec["rel"]
        is_cover = rec["pageType"] == "cover"
        boxes = rec["boxes"]  # list of (x, y, w, h, et, has_card_box)
        if not is_cover:
            content_pages += 1

        # 1. Approximate foreground coverage (grid-sampled 48x27 for fast accurate union area!)
        gx, gy = 48, 27
        covered = 0
        wx_sum = 0.0
        wy_sum = 0.0
        w_sum = 0.0
        for bx, by, bw, bh, _et, _ in boxes:
            # Skip full-bleed background decorations (>= 85% canvas) from foreground density
            area = max(0.0, bw) * max(0.0, bh)
            if area >= canvas_area * 0.85 or area <= 0:
                continue
            cx = bx + bw / 2.0
            cy = by + bh / 2.0
            wx_sum += cx * area
            wy_sum += cy * area
            w_sum += area

        fg_boxes = [
            (bx, by, bw, bh)
            for bx, by, bw, bh, _, _ in boxes
            if 0 < bw * bh < canvas_area * 0.85
        ]
        for ix in range(gx):
            px = (ix + 0.5) * (canvas_w / gx)
            for iy in range(gy):
                py = (iy + 0.5) * (canvas_h / gy)
                if any(bx <= px <= bx + bw and by <= py <= by + bh for bx, by, bw, bh in fg_boxes):
                    covered += 1
        whitespace = round(max(0.0, 1.0 - covered / (gx * gy)), 3)

        # 2. Area-weighted visual balance offset from center (-0.5..+0.5)
        dx = round(((wx_sum / w_sum) - canvas_w / 2.0) / canvas_w, 3) if w_sum > 0 else 0.0
        dy = round(((wy_sum / w_sum) - canvas_h / 2.0) / canvas_h, 3) if w_sum > 0 else 0.0

        # 3. Near-misalignment edge jitter detection (2..5px difference on left edges of major blocks)
        left_edges = sorted(
            round(bx, 1) for bx, by, bw, bh, et, _ in boxes if bw >= 60 and bh >= 20 and et != "line"
        )
        near_jitter = 0
        for i in range(len(left_edges) - 1):
            diff = left_edges[i + 1] - left_edges[i]
            if 1.5 <= diff <= 5.5:
                near_jitter += 1

        # 4. Boxed card count on content slides (medium shapes with fill/border)
        card_boxes = sum(1 for _, _, bw, bh, _, is_card in boxes if is_card and 90 <= bw <= 480 and 60 <= bh <= 340)
        if not is_cover and card_boxes >= 3:
            boxed_card_pages += 1

        page_metrics.append(
            {
                "page": rel,
                "whitespace": whitespace,
                "balanceOffsetX": dx,
                "balanceOffsetY": dy,
                "nearMisalignments": near_jitter,
                "cardCount": card_boxes,
            }
        )

        if not is_cover and whitespace < 0.22:
            suggestions.append(
                {
                    "location": rel,
                    "code": "LowWhitespace",
                    "message": f"留白率偏低 ({whitespace * 100:.0f}%，建议 ≥ 30%)，建议精简文案或拆分页面",
                }
            )
        if near_jitter >= 2:
            suggestions.append(
                {
                    "location": rel,
                    "code": "EdgeJitter",
                    "message": f"检测到 {near_jitter} 处左边缘存在 2–5px 轻微错位，建议统一基线对齐",
                }
            )

    avg_ws = round(sum(m["whitespace"] for m in page_metrics) / len(page_metrics), 3) if page_metrics else 1.0
    card_ratio = round(boxed_card_pages / content_pages, 3) if content_pages else 0.0
    if content_pages >= 4 and card_ratio > 0.35:
        suggestions.append(
            {
                "location": "deck",
                "code": "CardOveruse",
                "message": f"带框多卡片页占比偏高 ({card_ratio * 100:.0f}%，建议 ≤ 25%)，建议穿插细线列表、单数字聚光灯或 50/50 对切页",
            }
        )

    # Composite Lv.1 Design Score (0..100)
    penalty = min(40, len(suggestions) * 8)
    if avg_ws < 0.25:
        penalty += 10
    score = max(40, 100 - penalty)
    return {
        "score": score,
        "avgWhitespace": avg_ws,
        "boxedCardPageRatio": card_ratio,
        "suggestions": suggestions,
        "pages": page_metrics,
    }


def validate(src_path):
    issues = []
    try:
        base_dir, manifest_path = _locate_manifest(src_path)
    except Exception as exc:
        return {
            "ok": False,
            "manifest": None,
            "pagesChecked": 0,
            "errors": 1,
            "warnings": 0,
            "issues": [{"level": "error", "location": str(src_path), "code": "ManifestNotFound", "message": str(exc)}],
        }

    try:
        pptd = yaml.safe_load(manifest_path.read_text(encoding="utf-8"))
    except Exception as exc:
        return {
            "ok": False,
            "manifest": str(manifest_path),
            "pagesChecked": 0,
            "errors": 1,
            "warnings": 0,
            "issues": [
                {"level": "error", "location": str(manifest_path), "code": "YamlParseError", "message": str(exc)}
            ],
        }

    if not isinstance(pptd, dict):
        issues.append(
            {
                "level": "error",
                "location": manifest_path.name,
                "code": "InvalidManifest",
                "message": "清单根节点必须为映射对象",
            }
        )
        return {
            "ok": False,
            "manifest": str(manifest_path),
            "pagesChecked": 0,
            "errors": 1,
            "warnings": 0,
            "issues": issues,
        }

    size = pptd.get("size") or [960, 540]
    if not (isinstance(size, list) and len(size) == 2 and all(isinstance(v, (int, float)) and v > 0 for v in size)):
        issues.append(
            {
                "level": "error",
                "location": manifest_path.name,
                "code": "InvalidSize",
                "message": "size 必须为两个正数 [w, h]",
            }
        )
        W, H = 960.0, 540.0
    else:
        W, H = float(size[0]), float(size[1])

    theme = pptd.get("theme") or {}
    colors = theme.get("colors") or {}
    text_styles = theme.get("textStyles") or {}
    table_styles = theme.get("tableStyles") or {}

    pages = pptd.get("pages") or []
    if not isinstance(pages, list) or not pages:
        issues.append(
            {"level": "error", "location": manifest_path.name, "code": "EmptyPages", "message": "pages 列表不能为空"}
        )

    base_real = base_dir.resolve()
    checked = 0
    page_records = []
    for rel in pages:
        page_path = (base_dir / str(rel)).resolve()
        try:
            page_path.relative_to(base_real)
        except ValueError:
            issues.append(
                {
                    "level": "error",
                    "location": str(rel),
                    "code": "PathEscape",
                    "message": "页面路径超出项目根目录",
                }
            )
            continue
        if not page_path.is_file():
            issues.append({"level": "error", "location": str(rel), "code": "PageNotFound", "message": "页面文件不存在"})
            continue
        try:
            page = yaml.safe_load(page_path.read_text(encoding="utf-8"))
        except Exception as exc:
            issues.append({"level": "error", "location": str(rel), "code": "YamlParseError", "message": str(exc)})
            continue
        checked += 1
        if not isinstance(page, dict):
            issues.append(
                {"level": "error", "location": str(rel), "code": "InvalidPage", "message": "页面根节点必须为映射对象"}
            )
            continue

        bg = page.get("background") or {}
        page_bg_hex6 = None
        if isinstance(bg, dict):
            if bg.get("type") == "image" and bg.get("src"):
                src = str(bg["src"])
                if not re.match(r"^(https?://|data:)", src, re.I) and not (base_dir / src).is_file():
                    issues.append(
                        {
                            "level": "error",
                            "location": f"{rel}.background.src",
                            "code": "MediaNotFound",
                            "message": f"背景图不存在: {src}",
                        }
                    )
            elif bg.get("color"):
                _check_color(bg["color"], colors, f"{rel}.background.color", issues)
                page_bg_hex6 = _hex6(bg["color"], colors)
        if page_bg_hex6 is None and (not isinstance(bg, dict) or bg.get("type", "solid") == "solid"):
            page_bg_hex6 = "FFFFFF"

        seen_ids = set()
        solid_shapes = []
        backdrop_regions = []
        page_boxes = []
        for idx, el in enumerate(page.get("elements") or []):
            eid = el.get("elementId") or f"#{idx}"
            loc = f"{rel}::{eid}"
            if el.get("elementId"):
                if el["elementId"] in seen_ids:
                    issues.append(
                        {
                            "level": "error",
                            "location": loc,
                            "code": "DuplicateElementId",
                            "message": "同一页面存在重复 elementId",
                        }
                    )
                seen_ids.add(el["elementId"])

            et = el.get("elementType")
            if et not in VALID_ELEMENT_TYPES:
                issues.append(
                    {
                        "level": "error",
                        "location": loc,
                        "code": "UnknownElementType",
                        "message": f"不支持的 elementType: {et!r}",
                    }
                )
                continue

            b = el.get("bounds")
            if not (isinstance(b, list) and len(b) == 4 and all(isinstance(v, (int, float)) for v in b)):
                issues.append(
                    {
                        "level": "error",
                        "location": loc,
                        "code": "InvalidBounds",
                        "message": "bounds 必须为 [x, y, w, h] 四个数字",
                    }
                )
            else:
                bx, by, bw, bh = [float(v) for v in b]
                if bw < 0 or bh < 0:
                    issues.append(
                        {"level": "error", "location": loc, "code": "NegativeBounds", "message": "bounds 宽高不能为负"}
                    )
                if bx < -5 or by < -5 or bx + bw > W + 5 or by + bh > H + 5:
                    issues.append(
                        {
                            "level": "warning",
                            "location": loc,
                            "code": "OutOfCanvas",
                            "message": f"元素坐标超出画布 [{W:.0f}, {H:.0f}]: {b}",
                        }
                    )

            if et == "text":
                c = el.get("content") or {}
                builtin_layers = {"layerTitle", "layerViewpoint", "layerLabel", "layerBody", "layerNote"}
                if (
                    c.get("style")
                    and isinstance(c["style"], str)
                    and c["style"].startswith("$")
                    and c["style"][1:] not in text_styles
                    and c["style"][1:] not in builtin_layers
                ):
                    issues.append(
                        {
                            "level": "error",
                            "location": loc,
                            "code": "UnknownTextStyle",
                            "message": f"未定义文本样式 {c['style']}",
                        }
                    )
                _check_color(c.get("color"), colors, loc + ".color", issues)
                if page_bg_hex6 and c.get("color") and not el.get("fill"):
                    fg6 = _hex6(c.get("color"), colors)
                    if fg6:
                        eff_bg = page_bg_hex6
                        in_solid = False
                        in_backdrop = False
                        if isinstance(b, list) and len(b) == 4 and all(isinstance(v, (int, float)) for v in b):
                            cx = float(b[0]) + float(b[2]) / 2.0
                            cy = float(b[1]) + float(b[3]) / 2.0
                            for sx, sy, sw, sh, shex in reversed(solid_shapes):
                                if sx <= cx <= sx + sw and sy <= cy <= sy + sh:
                                    eff_bg = shex
                                    in_solid = True
                                    break
                            if not in_solid:
                                in_backdrop = any(
                                    bx <= cx <= bx + bw and by <= cy <= by + bh
                                    for bx, by, bw, bh in backdrop_regions
                                )
                        ratio = contrast_ratio(fg6, eff_bg)
                        if ratio < 2.2 and not in_backdrop:
                            issues.append(
                                {
                                    "level": "warning",
                                    "location": loc + ".color",
                                    "code": "LowTextContrast",
                                    "message": f"文字 #{fg6} 与背景 #{eff_bg} 对比度偏低 ({ratio:.2f}:1)，如无卡片底衬可能难以辨认",
                                }
                            )
                # Also inspect inline HTML style="color:..." tokens/hexes against effective background
                raw_txt = str(c.get("text") or "")
                if page_bg_hex6 and "color:" in raw_txt.lower() and not el.get("fill"):
                    eff_bg = page_bg_hex6
                    in_solid = False
                    in_backdrop = False
                    if isinstance(b, list) and len(b) == 4 and all(isinstance(v, (int, float)) for v in b):
                        cx = float(b[0]) + float(b[2]) / 2.0
                        cy = float(b[1]) + float(b[3]) / 2.0
                        for sx, sy, sw, sh, shex in reversed(solid_shapes):
                            if sx <= cx <= sx + sw and sy <= cy <= sy + sh:
                                eff_bg = shex
                                in_solid = True
                                break
                        if not in_solid:
                            in_backdrop = any(
                                bx <= cx <= bx + bw and by <= cy <= by + bh
                                for bx, by, bw, bh in backdrop_regions
                            )
                    if not in_backdrop:
                        for m_col in re.finditer(
                            r"color\s*:\s*(#[0-9A-Fa-f]{3,8}|\$[A-Za-z_][A-Za-z0-9_-]*)", raw_txt
                        ):
                            inline_val = m_col.group(1)
                            inline_fg6 = _hex6(inline_val, colors)
                            if inline_fg6:
                                inline_ratio = contrast_ratio(inline_fg6, eff_bg)
                                if inline_ratio < 2.2:
                                    issues.append(
                                        {
                                            "level": "warning",
                                            "location": loc + ".text",
                                            "code": "LowTextContrast",
                                            "message": f"富文本内联色 {inline_val} (#{inline_fg6}) 与背景 #{eff_bg} 对比度偏低 ({inline_ratio:.2f}:1)",
                                        }
                                    )
            elif et == "image":
                src = str(el.get("src") or "")
                if not src:
                    issues.append(
                        {"level": "error", "location": loc, "code": "MissingImageSrc", "message": "image 缺少 src"}
                    )
                elif not re.match(r"^(https?://|data:)", src, re.I) and not (base_dir / src).is_file():
                    issues.append(
                        {"level": "error", "location": loc, "code": "MediaNotFound", "message": f"图片不存在: {src}"}
                    )
            elif et == "icon":
                iname = el.get("iconName")
                if not iname or pptd_icon.resolve_icon(iname) is None:
                    issues.append(
                        {
                            "level": "warning",
                            "location": loc,
                            "code": "UnknownIcon",
                            "message": f"离线图标库未收录 {iname!r}，转换时将使用占位圆",
                        }
                    )
            elif et == "table":
                st = el.get("style")
                if isinstance(st, str) and st.startswith("$") and st[1:] not in table_styles:
                    issues.append(
                        {
                            "level": "warning",
                            "location": loc,
                            "code": "UnknownTableStyle",
                            "message": f"未定义表格样式 {st}",
                        }
                    )
                for key in ("columnWidths", "rowHeights"):
                    arr = el.get(key)
                    if isinstance(arr, list) and arr:
                        s_val = sum(float(v) for v in arr)
                        if abs(s_val - 1.0) > 0.05:
                            issues.append(
                                {
                                    "level": "warning",
                                    "location": loc + "." + key,
                                    "code": "RatioSumMismatch",
                                    "message": f"{key} 之和为 {s_val:.3f}（建议为 1.0）",
                                }
                            )
            elif et == "chart":
                _validate_chart(el, loc, colors, issues)

            fill = el.get("fill")
            is_card_box = False
            if isinstance(fill, dict):
                if fill.get("type") == "solid":
                    _check_color(fill.get("color"), colors, loc + ".fill.color", issues)
                    if (
                        et == "shape"
                        and float(fill.get("opacity", 1.0)) >= 0.65
                        and isinstance(b, list)
                        and len(b) == 4
                        and all(isinstance(v, (int, float)) for v in b)
                    ):
                        shex = _hex6(fill.get("color"), colors)
                        if shex:
                            solid_shapes.append((float(b[0]), float(b[1]), float(b[2]), float(b[3]), shex))
                        if el.get("border") or (shex and page_bg_hex6 and shex != page_bg_hex6):
                            is_card_box = True
                elif fill.get("type") == "gradient":
                    for si, st in enumerate(fill.get("stops") or []):
                        _check_color(st.get("color"), colors, f"{loc}.fill.stops[{si}]", issues)
                    if et == "shape":
                        is_card_box = True
            if isinstance(b, list) and len(b) == 4 and all(isinstance(v, (int, float)) for v in b):
                if _is_backdrop_image(el, W, H):
                    backdrop_regions.append((float(b[0]), float(b[1]), float(b[2]), float(b[3])))
                else:
                    page_boxes.append((float(b[0]), float(b[1]), float(b[2]), float(b[3]), et, is_card_box))

        page_records.append(
            {
                "rel": str(rel),
                "pageType": str(page.get("pageType") or "content"),
                "boxes": page_boxes,
            }
        )

    err_cnt = sum(1 for x in issues if x["level"] == "error")
    warn_cnt = sum(1 for x in issues if x["level"] == "warning")
    design_audit = _compute_design_audit(page_records, W, H)
    return {
        "ok": err_cnt == 0,
        "manifest": str(manifest_path),
        "pagesChecked": checked,
        "errors": err_cnt,
        "warnings": warn_cnt,
        "issues": issues,
        "designAudit": design_audit,
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description="Validate a PPTD v2 project before PPTX conversion.")
    parser.add_argument("src", help="PPTD project directory or .pptd file path")
    parser.add_argument("--json", action="store_true", dest="as_json", help="Output structured JSON report")
    parser.add_argument("--design", action="store_true", help="Print Lv.1 Design Linter summary in text mode")
    args = parser.parse_args(argv)
    report = validate(args.src)
    if args.as_json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        status = "PASS" if report["ok"] else "FAIL"
        da = report.get("designAudit") or {}
        print(
            f"[{status}] {report['manifest']} ({report['pagesChecked']} pages, {report['errors']} errors, {report['warnings']} warnings, Lv.1 design={da.get('score', '-')}/100)"
        )
        for item in report["issues"]:
            print("  [{}] {} ({}): {}".format(item["level"].upper(), item["location"], item["code"], item["message"]))
        if args.design and da:
            print(
                f"  [DESIGN] avgWhitespace={da['avgWhitespace'] * 100:.1f}%, boxedCardPages={da['boxedCardPageRatio'] * 100:.1f}%"
            )
            for sug in da.get("suggestions") or []:
                print("  [SUGGESTION] {} ({}): {}".format(sug["location"], sug["code"], sug["message"]))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())

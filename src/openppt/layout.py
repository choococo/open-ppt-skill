"""Composable, theme-agnostic PPTD v2 layout builder (pure Python stdlib).

Generates standard `.pptd` + `pages/*.page` files using semantic `$token` colors
so slides open cleanly in OpenPPT Studio, switch across all 23 palettes, pass
`openppt validate --design`, and export deterministically to native `.pptx`.
"""

from __future__ import annotations

import json
import shutil
from pathlib import Path
from typing import Any

ASSETS_DIR = Path(__file__).resolve().parent / "engine" / "assets"
PALETTES_PATH = ASSETS_DIR / "palettes.json"
TEXTURES_DIR = ASSETS_DIR / "textures"

DEFAULT_FONT: dict[str, str] = {"latin": "Arial", "ea": "Hiragino Sans GB"}


def load_palette(theme_id: str) -> dict[str, Any]:
    """Load a curated theme entry from palettes.json by ID."""
    data = json.loads(PALETTES_PATH.read_text(encoding="utf-8"))
    themes = data.get("themes", {})
    if theme_id not in themes:
        avail = ", ".join(sorted(themes))
        raise ValueError(f"Unknown theme '{theme_id}'. Available: {avail}")
    return themes[theme_id]


def list_textures() -> list[str]:
    """Return available built-in pure-$token SVG background texture names."""
    if not TEXTURES_DIR.is_dir():
        return []
    return sorted(p.stem for p in TEXTURES_DIR.glob("*.svg"))


# Registered 6 customer-solution layouts (inspired by Swiss-grid layout registry)
SOLUTION_LAYOUT_REGISTRY: dict[str, dict[str, Any]] = {
    "SOL-01": {
        "id": "SOL-01",
        "name": "能力全景",
        "builder": "add_capability_panorama",
        "requiredSlots": ["stage_groups", "customer_questions"],
        "bestFor": "开篇/能力总览：展示业务环节、对应智能体与解决的客户问题",
        "imagePolicy": "优先纯 $token 矢量构图或原生图表，禁用装饰性半页实景照",
        "capacity": "3–5 个业务环节，正文 160–280 字",
    },
    "SOL-02": {
        "id": "SOL-02",
        "name": "检查项详解",
        "builder": "add_check_matrix",
        "requiredSlots": ["materials", "verify_points", "output"],
        "bestFor": "检查项矩阵：交代检查对象、输入材料、具体核验点与输出结果",
        "imagePolicy": "原生 PowerPoint 表格 + 底部要点条，不插无关实景图",
        "capacity": "2–5 个检查项，行高按行数自适应",
    },
    "SOL-03": {
        "id": "SOL-03",
        "name": "证据与结论",
        "builder": "add_evidence_verdict_split",
        "requiredSlots": ["evidence_excerpt", "key_fields", "verdict_basis", "audit_opinion"],
        "bestFor": "左栏材料摘录与关键字段，右栏判定依据、审核意见与补证建议",
        "imagePolicy": "可附脱敏截图或报告局部（≤35% 且带标注），禁止仿真伪造客户截图",
        "capacity": "3–4 组证据字段 + 2–3 条核验发现 + 1 条补证建议",
    },
    "SOL-04": {
        "id": "SOL-04",
        "name": "通过与未通过对照",
        "builder": "add_pass_fail_case",
        "requiredSlots": ["fail_case", "pass_case", "verdict_diff"],
        "bestFor": "同一检查条件下的两组材料对比与判定差异说明",
        "imagePolicy": "双栏结构化对比卡片，显式标明模拟/脱敏口径",
        "capacity": "左右各 3–4 组键值（材料/提取信息/判定依据/整改输出）",
    },
    "SOL-05": {
        "id": "SOL-05",
        "name": "跨材料核验",
        "builder": "add_cross_material_flow",
        "requiredSlots": ["material_links", "diff_check", "followup_action"],
        "bestFor": "两份及以上材料的关联字段、差异比对与复核流转",
        "imagePolicy": "3–4 阶段有向流程卡片 + 底部约束/指标带",
        "capacity": "3–4 阶段，每阶段 30–65 字 + 产物标签",
    },
    "SOL-06": {
        "id": "SOL-06",
        "name": "审核结果样例",
        "builder": "add_audit_result_sample",
        "requiredSlots": ["target_object", "verdict", "reason", "missing_materials", "remediation"],
        "bestFor": "还原后端真实审核输出单（对象、结论、原因、缺失材料与补证建议）",
        "imagePolicy": "结构化审核单，显式标明脱敏模拟输出",
        "capacity": "3–4 项元数据 + 3 栏明细（各 2–4 条）",
    },
}


class SlideBuilder:
    """Programmatic builder for a single `.page` file (960x540 baseline)."""

    def __init__(
        self,
        filename: str,
        *,
        page_type: str = "content",
        bg: str = "$bg",
        notes: str = "",
        size: tuple[int, int] = (960, 540),
        default_font: dict[str, str] | None = None,
    ) -> None:
        self.filename = filename
        self.page_type = page_type
        self.bg = bg
        self.notes = notes
        self.size = size
        self.default_font = dict(default_font or DEFAULT_FONT)
        self.elements: list[dict[str, Any]] = []
        self.solution_meta: dict[str, Any] = {}
        self._seq = 0
        self._textures: set[str] = set()

    def set_solution_meta(
        self,
        *,
        layout_id: str | None = None,
        customer_question: str | None = None,
        check_items: list[str] | None = None,
        image_specs: list[dict[str, Any]] | None = None,
        filled_slots: list[str] | None = None,
    ) -> SlideBuilder:
        """Attach backwards-compatible optional solution-mode metadata to this slide."""
        if layout_id:
            self.solution_meta["layoutId"] = layout_id
        if customer_question:
            self.solution_meta["customerQuestion"] = customer_question
        if check_items is not None:
            self.solution_meta["checkItems"] = list(check_items)
        if image_specs is not None:
            self.solution_meta["imageSpecs"] = list(image_specs)
        if filled_slots is not None:
            existing = set(self.solution_meta.get("filledSlots") or [])
            existing.update(filled_slots)
            self.solution_meta["filledSlots"] = sorted(existing)
        return self

    def _uid(self, prefix: str) -> str:
        self._seq += 1
        return f"{prefix}_{self._seq}"

    def _font(self, font: dict[str, str] | str | None = None) -> dict[str, str] | str:
        return font if font is not None else dict(self.default_font)

    def add_texture(self, name: str) -> SlideBuilder:
        """Insert a built-in pure-$token SVG texture as a full-bleed backdrop."""
        tex_path = TEXTURES_DIR / f"{name}.svg"
        if not tex_path.is_file():
            raise ValueError(f"Unknown texture '{name}'. Available: {', '.join(list_textures())}")
        self._textures.add(name)
        self.elements.insert(
            0,
            {
                "elementId": self._uid("bg_tex"),
                "elementType": "image",
                "isBackdrop": True,
                "src": f"media/textures/{name}.svg",
                "bounds": [0, 0, self.size[0], self.size[1]],
                "fit": {"mode": "fill"},
            },
        )
        return self

    def add_text(
        self,
        bounds: list[float],
        text: str,
        *,
        font_size: float = 12,
        color: str = "$text",
        bold: bool = False,
        align: list[str] | None = None,
        line_height: float = 1.35,
        role: str | None = None,
        font: dict[str, str] | str | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        el: dict[str, Any] = {
            "elementId": element_id or self._uid("txt"),
            "elementType": "text",
            "bounds": list(bounds),
            "content": {
                "text": text,
                "fontSize": font_size,
                "color": color,
                "bold": bold,
                "align": align or ["left", "top"],
                "lineHeight": line_height,
                "fontFamily": self._font(font),
            },
        }
        if role:
            el["role"] = role
        self.elements.append(el)
        return el

    def add_shape(
        self,
        bounds: list[float],
        *,
        shape_name: str = "roundRect",
        fill: str | None = "$surface",
        border_color: str | None = "$border",
        border_width: float = 1.0,
        adjustments: list[int] | None = None,
        opacity: float | None = None,
        shadow: bool | dict[str, Any] = False,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        el: dict[str, Any] = {
            "elementId": element_id or self._uid("shp"),
            "elementType": "shape",
            "shapeName": shape_name,
            "bounds": list(bounds),
        }
        if shape_name == "roundRect":
            el["adjustments"] = adjustments if adjustments is not None else [5000]
        if fill is not None:
            el["fill"] = {"type": "solid", "color": fill}
        if border_color is not None and border_width > 0:
            el["border"] = {"style": "solid", "color": border_color, "width": border_width}
        if opacity is not None:
            el["opacity"] = opacity
        if shadow:
            el["shadow"] = shadow if isinstance(shadow, dict) else {"blur": 8, "offset": [0, 3], "color": "#0F172A1A"}
        self.elements.append(el)
        return el

    def add_line(
        self,
        bounds: list[float],
        *,
        color: str = "$border",
        width: float = 1.0,
        end_arrow: str | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        el: dict[str, Any] = {
            "elementId": element_id or self._uid("ln"),
            "elementType": "line",
            "bounds": list(bounds),
            "stroke": {"color": color, "width": width},
        }
        if end_arrow:
            el["endArrow"] = end_arrow
        self.elements.append(el)
        return el

    def add_image(
        self,
        bounds: list[float],
        src: str,
        *,
        fit: str = "contain",
        border_color: str | None = "$border",
        border_width: float = 0.75,
        is_backdrop: bool = False,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        el: dict[str, Any] = {
            "elementId": element_id or self._uid("img"),
            "elementType": "image",
            "src": src,
            "bounds": list(bounds),
            "fit": {"mode": fit},
        }
        if border_color and border_width > 0:
            el["border"] = {"style": "solid", "color": border_color, "width": border_width}
        if is_backdrop:
            el["isBackdrop"] = True
        self.elements.append(el)
        return el

    def add_icon(
        self,
        bounds: list[float],
        icon_name: str,
        *,
        color: str = "$primary",
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Insert a native offline Font Awesome 7 vector icon (a:custGeom)."""
        el: dict[str, Any] = {
            "elementId": element_id or self._uid("ico"),
            "elementType": "icon",
            "iconName": icon_name,
            "bounds": list(bounds),
            "fill": {"type": "solid", "color": color},
        }
        self.elements.append(el)
        return el

    def add_chart(
        self,
        bounds: list[float],
        *,
        title: str = "",
        cols: list[str],
        rows: list[list[Any]],
        series: list[dict[str, Any]],
        legend: dict[str, Any] | None = None,
        y_axis: dict[str, Any] | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Insert a native OOXML chart (7 standard types editable in PowerPoint)."""
        el: dict[str, Any] = {
            "elementId": element_id or self._uid("cht"),
            "elementType": "chart",
            "bounds": list(bounds),
            "data": {"cols": list(cols), "rows": [list(r) for r in rows]},
            "series": list(series),
        }
        if title:
            el["title"] = title
        if legend:
            el["legend"] = dict(legend)
        if y_axis:
            el["yAxis"] = dict(y_axis)
        self.elements.append(el)
        return el

    def add_table(
        self,
        bounds: list[float],
        rows: list[list[dict[str, Any] | str]],
        *,
        column_widths: list[float] | None = None,
        row_heights: list[float] | None = None,
        element_id: str | None = None,
    ) -> dict[str, Any]:
        """Insert a native editable table; normalizes string cell `fill` into solid dicts."""
        norm_rows: list[list[dict[str, Any]]] = []
        for row in rows:
            norm_row: list[dict[str, Any]] = []
            for cell in row:
                c = {"text": cell} if isinstance(cell, str) else dict(cell)
                if isinstance(c.get("fill"), str):
                    c["fill"] = {"type": "solid", "color": c["fill"]}
                norm_row.append(c)
            norm_rows.append(norm_row)
        el: dict[str, Any] = {
            "elementId": element_id or self._uid("tbl"),
            "elementType": "table",
            "bounds": list(bounds),
            "rows": norm_rows,
        }
        if column_widths:
            el["columnWidths"] = list(column_widths)
        if row_heights:
            el["rowHeights"] = list(row_heights)
        self.elements.append(el)
        return el

    def add_wireframe(self, kind: str = "saas-window", bounds: list[float] | None = None) -> SlideBuilder:
        """Insert a pure-$token abstract UI wireframe (`saas-window`, `mobile-frame`, `terminal-cli`, `audit-report`, `split-diff`)."""
        if kind == "mobile-frame":
            fx, fy, fw, fh = bounds or [640, 114, 224, 326]
            self.add_shape([fx, fy, fw, fh], shape_name="roundRect", adjustments=[12000], fill="$bg", border_color="$text", border_width=1.8)
            self.add_shape([fx + fw * 0.34, fy + 10, fw * 0.32, 7], shape_name="roundRect", adjustments=[50000], fill="$border", border_color=None)
            self.add_shape([fx + 14, fy + 30, fw - 28, fh * 0.25], shape_name="roundRect", adjustments=[8000], fill="$primary", border_color=None)
            self.add_text([fx + 22, fy + 40, fw - 44, 36], "核心状态总览\n99.4% 健康度", font_size=11, color="$bg", bold=True, line_height=1.3)
            self.add_shape([fx + 14, fy + 42 + fh * 0.25, fw - 28, fh * 0.22], shape_name="roundRect", adjustments=[8000], fill="$surface", border_color="$border", border_width=1.0)
            self.add_shape([fx + 14, fy + 54 + fh * 0.47, fw - 28, fh * 0.22], shape_name="roundRect", adjustments=[8000], fill="$surface2", border_color="$border", border_width=1.0)
            return self
        if kind == "terminal-cli":
            tx, ty, tw, th = bounds or [48, 114, 420, 300]
            self.add_shape([tx, ty, tw, th], shape_name="roundRect", adjustments=[5000], fill="$text", border_color="$border", border_width=1.0, shadow=True)
            self.add_shape([tx + 1, ty + 1, tw - 2, 26], shape_name="rect", fill="$primary", border_color=None)
            self.add_text([tx + 14, ty + 5, tw - 28, 16], "● ● ●   terminal · audit-cli --verify", font_size=9.5, color="$bg", role="note")
            self.add_text(
                [tx + 16, ty + 40, tw - 32, th - 54],
                "$ openppt validate ./deck --design\n[PASS] pages=15 errors=0 warnings=0\n$ openppt score ./deck --strict-delivery\n[OK] Gate=93% PASS | S0-S10=PASS\n[OK] Status=DELIVERABLE",
                font_size=10.5,
                color="$primarySoft",
                line_height=1.55,
                role="body",
            )
            return self
        if kind == "audit-report":
            rx, ry, rw, rh = bounds or [48, 114, 410, 316]
            self.add_shape([rx, ry, rw, rh], shape_name="roundRect", adjustments=[4000], fill="$bg", border_color="$border", border_width=1.2, shadow=True)
            self.add_shape([rx + 1, ry + 1, rw - 2, 36], shape_name="rect", fill="$primary", border_color=None)
            self.add_text([rx + 16, ry + 9, rw - 32, 20], "合规审核报告局部示意（纯 $token 线框）", font_size=11, color="$bg", bold=True, role="label")
            self.add_shape([rx + 16, ry + 50, rw - 32, min(62, max(32, rh * 0.24))], shape_name="roundRect", adjustments=[3500], fill="$surface", border_color="$border")
            self.add_text([rx + 26, ry + 56, rw - 52, min(48, max(24, rh * 0.20))], "已命中条款：协议校验通过、组织职责完备\n关键字段：system_name / ip_list / risk_data", font_size=10, color="$text", line_height=1.35, role="body")
            mid_y = ry + 58 + min(62, max(32, rh * 0.24))
            mid_h = min(74, max(36, (ry + rh - 14) - mid_y))
            self.add_shape([rx + 16, mid_y, rw - 32, mid_h], shape_name="roundRect", adjustments=[3500], fill="$primarySoft", border_color="$primary", border_width=1.2)
            self.add_text([rx + 26, mid_y + 8, rw - 52, max(22, mid_h - 14)], "重点核验标注区：缺失项与补证建议高亮定位\n状态：输出结构化 reason 与缺失资产清单", font_size=10, color="$primary", bold=True, line_height=1.35, role="body")
            bot_y = mid_y + mid_h + 10
            if (ry + rh - 14) - bot_y >= 34:
                bot_h = (ry + rh - 14) - bot_y
                self.add_shape([rx + 16, bot_y, rw - 32, bot_h], shape_name="roundRect", adjustments=[3500], fill="$surface2", border_color="$border")
                self.add_text([rx + 26, bot_y + 8, rw - 52, max(20, bot_h - 14)], "底部签审与时间戳归档区（可替换为真实报告局部）", font_size=9.5, color="$muted", role="note")
            return self
        if kind == "split-diff":
            dx, dy, dw, dh = bounds or [48, 114, 864, 290]
            half = (dw - 16) / 2
            self.add_shape([dx, dy, half, dh], shape_name="roundRect", adjustments=[4000], fill="$surface", border_color="$border", border_width=1.0)
            self.add_text([dx + 14, dy + 10, half - 28, 20], "- 变更前 / 问题配置（BEFORE）", font_size=11, color="#DC2626", bold=True, role="label")
            self.add_line([dx + 14, dy + 36, half - 28, 0], color="$border", width=0.75)
            self.add_text([dx + 14, dy + 46, half - 28, dh - 60], "- protocol: CAS_LEGACY\n- target_url: https://198.51.100.99/old\n- missing_ips: ['203.0.113.3']\n- status: fail", font_size=10.5, color="$text", line_height=1.55, role="body")
            self.add_shape([dx + half + 16, dy, half, dh], shape_name="roundRect", adjustments=[4000], fill="$primarySoft", border_color="$primary", border_width=1.2)
            self.add_text([dx + half + 30, dy + 10, half - 28, 20], "+ 整改后 / 合规配置（AFTER）", font_size=11, color="#15803D", bold=True, role="label")
            self.add_line([dx + half + 30, dy + 36, half - 28, 0], color="$border", width=0.75)
            self.add_text([dx + half + 30, dy + 46, half - 28, dh - 60], "+ protocol: 网管协议 (4A_PROXY)\n+ target_url: https://198.51.100.25:8443/csmp\n+ missing_ips: []\n+ status: success", font_size=10.5, color="$text", line_height=1.55, role="body")
            return self
        wx, wy, ww, wh = bounds or [430, 114, 482, 322]
        bar_h = 26
        side_w = round(ww * 0.22)
        bx = wx + side_w + 12
        bw = ww - side_w - 24
        kw = (bw - 10) / 2
        self.add_shape([wx, wy, ww, wh], shape_name="roundRect", adjustments=[5000], fill="$bg", border_color="$border", border_width=1.2)
        self.add_shape([wx + 1, wy + 1, ww - 2, bar_h], shape_name="rect", fill="$surface", border_color=None)
        self.add_text([wx + 14, wy + 5, ww - 28, 16], "● ● ●   app.product.local / dashboard", font_size=9.5, color="$muted", align=["left", "middle"], role="note")
        self.add_shape([wx + 1, wy + bar_h + 1, side_w, wh - bar_h - 2], shape_name="rect", fill="$surface", border_color=None)
        self.add_shape([wx + 10, wy + bar_h + 16, side_w - 20, 16], shape_name="roundRect", adjustments=[12000], fill="$primary", border_color=None)
        self.add_shape([wx + 10, wy + bar_h + 42, side_w - 28, 12], shape_name="roundRect", adjustments=[12000], fill="$border", border_color=None)
        self.add_shape([wx + 10, wy + bar_h + 62, side_w - 24, 12], shape_name="roundRect", adjustments=[12000], fill="$border", border_color=None)
        self.add_shape([bx, wy + bar_h + 14, kw, 58], shape_name="roundRect", adjustments=[6000], fill="$primarySoft", border_color="$border", border_width=0.75)
        self.add_text([bx + 10, wy + bar_h + 22, kw - 20, 42], "核心吞吐\n128.4k / s", font_size=11.5, color="$primary", bold=True, line_height=1.3)
        self.add_shape([bx + kw + 10, wy + bar_h + 14, kw, 58], shape_name="roundRect", adjustments=[6000], fill="$surface", border_color="$border", border_width=0.75)
        self.add_text([bx + kw + 20, wy + bar_h + 22, kw - 20, 42], "可用率 SLA\n99.98%", font_size=11.5, color="$accent", bold=True, line_height=1.3)
        self.add_shape([bx, wy + bar_h + 84, bw, wh - bar_h - 98], shape_name="roundRect", adjustments=[6000], fill="$surface2", border_color="$border", border_width=0.75)
        self.add_text([bx + 12, wy + bar_h + 96, bw - 24, 22], "抽象产品主视图区域（可替换为图表或关键业务流程）", font_size=10, color="$muted", role="note")
        return self

    def add_scrim_hero(
        self,
        src: str,
        *,
        direction: str = "left",
        color: str = "$bg",
        opacity_start: float = 0.96,
        opacity_mid: float = 0.84,
        mid_pos: float = 0.46,
        end_pos: float = 0.78,
    ) -> SlideBuilder:
        """Full-bleed cover photo + seamless $token gradient scrim for readable overlay text."""
        w, h = self.size
        angle_map = {"left": 0, "top": 90, "right": 180, "bottom": 270}
        angle = angle_map.get(direction, 0)
        self.add_image([0, 0, w, h], src, fit="cover", border_color=None, border_width=0, is_backdrop=True)
        self.elements.append(
            {
                "elementId": self._uid("scrim"),
                "elementType": "shape",
                "shapeName": "rect",
                "bounds": [0, 0, w, h],
                "fill": {
                    "type": "gradient",
                    "gradientType": "linear",
                    "angle": angle,
                    "stops": [
                        {"position": 0.0, "color": color, "opacity": opacity_start},
                        {"position": mid_pos, "color": color, "opacity": opacity_mid},
                        {"position": end_pos, "color": color, "opacity": 0.12},
                        {"position": 1.0, "color": color, "opacity": 0.0},
                    ],
                },
            }
        )
        return self

    def add_frosted_panel(
        self,
        bounds: list[float],
        *,
        fill: str = "$bg",
        fill_opacity: float = 0.86,
        blur: int = 12,
        border_color: str | None = "$border",
        border_width: float = 1.0,
        adjustments: list[int] | None = None,
    ) -> dict[str, Any]:
        """Translucent glass panel over full-bleed photos (live blur in Studio, alpha fill in PPTX)."""
        el: dict[str, Any] = {
            "elementId": self._uid("glass"),
            "elementType": "shape",
            "shapeName": "roundRect",
            "adjustments": adjustments if adjustments is not None else [6000],
            "bounds": list(bounds),
            "fill": {"type": "solid", "color": fill, "opacity": fill_opacity},
            "backdropBlur": blur,
        }
        if border_color and border_width > 0:
            el["border"] = {"style": "solid", "color": border_color, "width": border_width}
        self.elements.append(el)
        return el

    def add_badge(
        self,
        bounds: list[float],
        text: str,
        *,
        filled: bool = False,
        tone: str = "default",
        font_size: float = 9.5,
    ) -> SlideBuilder:
        resolved_tone = tone
        if resolved_tone == "auto":
            up = text.upper()
            if any(k in up for k in ("FAIL", "BLOCK", "ERROR", "未通过", "阻断", "缺扫", "缺 ", "缺失", "不合规", "需补扫")):
                resolved_tone = "danger"
            elif any(k in up for k in ("PASS", "SUCCESS", "OK", "通过", "达标", "合规")):
                resolved_tone = "success"
            elif any(k in up for k in ("WARN", "待确认", "模拟", "脱敏")):
                resolved_tone = "warning"
            else:
                resolved_tone = "default"
        if resolved_tone == "danger":
            bg_c = "#DC2626" if filled else "#FEE2E2"
            bd_c = "#DC2626"
            fg_c = "#FFFFFF" if filled else "#B91C1C"
        elif resolved_tone == "success":
            bg_c = "#15803D" if filled else "#DCFCE7"
            bd_c = "#15803D"
            fg_c = "#FFFFFF" if filled else "#166534"
        elif resolved_tone == "warning":
            bg_c = "#D97706" if filled else "#FEF3C7"
            bd_c = "#D97706"
            fg_c = "#FFFFFF" if filled else "#92400E"
        else:
            bg_c = "$primary" if filled else "$surface"
            bd_c = "$primary"
            fg_c = "$bg" if filled else "$primary"
        self.add_shape(
            bounds,
            shape_name="roundRect",
            adjustments=[50000],
            fill=bg_c,
            border_color=bd_c,
            border_width=1.0,
        )
        self.add_text(
            bounds,
            text,
            font_size=font_size,
            color=fg_c,
            bold=True,
            align=["center", "middle"],
            line_height=1.1,
            role="note",
        )
        return self

    def add_chrome(
        self,
        *,
        kicker: str = "",
        title: str = "",
        subtitle: str = "",
        badge: str = "",
        footer_left: str = "",
        page_num: str = "",
        show_rule: bool = True,
        show_title_bar: bool = False,
    ) -> SlideBuilder:
        """Stamp the standardized Page Chrome (header, badge, rule, footer)."""
        w = self.size[0]
        title_x = 48
        if show_title_bar and title:
            self.add_shape([48, 46, 4, 24], shape_name="rect", fill="$primary", border_color=None)
            title_x = 60
        if kicker:
            self.add_text([48, 22, 620, 18], kicker, font_size=10, color="$primary", bold=True, role="note")
        if title:
            title_w = (w - title_x - 168) if badge else (w - title_x - 48)
            self.add_text([title_x, 42, title_w, 34], title, font_size=21, color="$text", bold=True, line_height=1.2, role="title")
        if badge:
            self.add_badge([w - 156, 46, 108, 24], badge, filled=False, font_size=10)
        if subtitle:
            self.add_text([48, 76, w - 96, 20], subtitle, font_size=11.5, color="$muted", role="viewpoint")
        if show_rule:
            rule_y = 98 if subtitle else 86
            self.add_line([48, rule_y, w - 96, 0], color="$border", width=1.0)
        if footer_left:
            self.add_text([48, 505, 620, 18], footer_left, font_size=9.5, color="$muted", role="note")
        if page_num:
            self.add_text([w - 148, 505, 100, 18], page_num, font_size=9.5, color="$muted", align=["right", "top"], role="note")
        return self

    def add_photo_slot(
        self,
        bounds: list[float],
        *,
        title: str = "图位占位",
        subtitle: str = "",
        src: str | None = None,
        fit: str = "contain",
        surface: str = "$surface",
    ) -> SlideBuilder:
        if src:
            self.add_image(bounds, src, fit=fit, border_color="$border", border_width=0.75)
            return self
        x, y, w, h = bounds
        self.add_shape(bounds, shape_name="roundRect", adjustments=[5000], fill=surface, border_color="$border", border_width=1.0)
        self.add_text([x + 12, y + h / 2 - 16, w - 24, 20], title, font_size=11.5, color="$text", bold=True, align=["center", "middle"])
        if subtitle:
            self.add_text([x + 12, y + h / 2 + 6, w - 24, 16], subtitle, font_size=10, color="$muted", align=["center", "middle"])
        return self

    def add_takeaway_bar(self, text: str, *, label: str = "核心结论", y: float = 452) -> SlideBuilder:
        self.add_shape([48, y, 864, 38], shape_name="roundRect", adjustments=[4000], fill="$surface", border_color="$border", border_width=1.0)
        self.add_text([64, y, 84, 38], label, font_size=11.5, color="$primary", bold=True, align=["left", "middle"], role="label")
        self.add_line([146, y + 10, 0, 18], color="$border", width=1.0)
        self.add_text([162, y, 734, 38], text, font_size=11.5, color="$text", align=["left", "middle"], role="viewpoint")
        return self

    def add_kpi_band(self, metrics: list[tuple[str, str]], *, y: float = 366, h: float = 72) -> SlideBuilder:
        if not metrics:
            return self
        n = len(metrics)
        col_w = 864 / n
        self.add_shape([48, y, 864, h], shape_name="roundRect", adjustments=[5000], fill="$surface", border_color="$border", border_width=1.0)
        for i, (val, lbl) in enumerate(metrics):
            x = 48 + i * col_w
            if i > 0:
                self.add_line([x, y + 14, 0, h - 28], color="$border", width=1.0)
            self.add_text([x + 10, y + 10, col_w - 20, 32], val, font_size=22, color="$primary" if i == 0 else "$text", bold=True, align=["center", "middle"])
            self.add_text([x + 10, y + 44, col_w - 20, 20], lbl, font_size=10.5, color="$muted", align=["center", "middle"], role="note")
        return self

    def add_portfolio_4col(
        self,
        items: list[dict[str, Any]],
        *,
        top: float = 114,
        h: float = 316,
        highlight_index: int | None = None,
    ) -> SlideBuilder:
        """L15: 4-column image-top portfolio cards with structured key-value footer."""
        count = min(4, len(items))
        gap = 16
        col_w = (864 - gap * (count - 1)) / max(1, count)
        img_h = round(h * 0.44)
        for i, item in enumerate(items[:count]):
            x = 48 + i * (col_w + gap)
            hi = highlight_index is not None and i == highlight_index
            self.add_shape(
                [x, top, col_w, h],
                shape_name="roundRect",
                adjustments=[5000],
                fill="$primarySoft" if hi else "$surface",
                border_color="$primary" if hi else "$border",
                border_width=1.4 if hi else 1.0,
            )
            if item.get("src"):
                self.add_image([x + 6, top + 6, col_w - 12, img_h - 6], item["src"], fit=item.get("fit", "contain"), border_color="$border", border_width=0.75)
            else:
                self.add_shape([x + 6, top + 6, col_w - 12, img_h - 6], shape_name="rect", fill="$surface2", border_color="$border", border_width=0.75)
                self.add_text([x + 10, top + 44, col_w - 20, 24], item.get("placeholder", f"16:9 图位 0{i + 1}"), font_size=10.5, color="$muted", align=["center", "middle"])
            if item.get("icon"):
                self.add_icon([x + 14, top + img_h + 10, 15, 15], item["icon"], color="$primary")
                if item.get("kicker"):
                    self.add_text([x + 35, top + img_h + 10, col_w - 49, 16], item["kicker"], font_size=9.5, color="$primary", bold=True, role="note")
            elif item.get("kicker"):
                self.add_text([x + 14, top + img_h + 10, col_w - 28, 16], item["kicker"], font_size=9.5, color="$primary", bold=True, role="note")
            self.add_text([x + 14, top + img_h + 30, col_w - 28, 22], item.get("title", ""), font_size=14, color="$text", bold=True, role="label")
            self.add_text([x + 14, top + img_h + 56, col_w - 28, 52], item.get("desc", ""), font_size=11.5, color="$muted", line_height=1.45, role="body")
            if item.get("kv"):
                self.add_line([x + 14, top + h - 56, col_w - 28, 0], color="$border", width=1.0)
                self.add_text([x + 14, top + h - 48, col_w - 28, 40], item["kv"], font_size=10.5, color="$muted", line_height=1.48, role="note")
        return self

    def add_list_plus_collage(
        self,
        rows: list[dict[str, Any]],
        *,
        hero: dict[str, Any] | None = None,
        details: list[dict[str, Any]] | None = None,
        top: float = 116,
        h: float = 312,
    ) -> SlideBuilder:
        """L16: Left numbered capability list with status pills + right 1-big-2-small collage."""
        left_w = 384
        gap = 14
        n = max(1, len(rows))
        row_h = (h - gap * (n - 1)) / n
        for i, row in enumerate(rows):
            ry = top + i * (row_h + gap)
            self.add_shape([48, ry, left_w, row_h], shape_name="roundRect", adjustments=[5000], fill="$surface", border_color="$border", border_width=1.0)
            if row.get("icon"):
                self.add_icon([62, ry + 15, 16, 16], row["icon"], color="$primary")
            else:
                self.add_text([62, ry + 14, 34, 22], row.get("num", f"0{i + 1}"), font_size=13, color="$primary", bold=True)
            self.add_text([94, ry + 12, 236, 24], row.get("title", ""), font_size=13.5, color="$text", bold=True, role="label")
            if row.get("status"):
                active = bool(row.get("active", True))
                self.add_shape([356, ry + 14, 62, 20], shape_name="roundRect", adjustments=[50000], fill="$primary" if active else "$surface2", border_color=None if active else "$border", border_width=0 if active else 0.75)
                self.add_text([356, ry + 14, 62, 20], row["status"], font_size=9.5, color="$bg" if active else "$text", bold=True, align=["center", "middle"])
            self.add_text([94, ry + 44, 322, max(24, row_h - 52)], row.get("desc", ""), font_size=11.5, color="$muted", line_height=1.4, role="body")

        right_x = 452
        right_w = 460
        hero_h = round(h * 0.60)
        sub_y = top + hero_h + 12
        sub_h = h - hero_h - 12
        sub_w = (right_w - 16) / 2
        hero_cfg = hero or {}
        self.add_photo_slot([right_x, top, right_w, hero_h], title=hero_cfg.get("title", "主实证图位"), subtitle=hero_cfg.get("subtitle", ""), src=hero_cfg.get("src"), fit=hero_cfg.get("fit", "contain"))
        dets = details or [{}, {}]
        for di in range(2):
            dcfg = dets[di] if di < len(dets) else {}
            dx = right_x + di * (sub_w + 16)
            self.add_photo_slot([dx, sub_y, sub_w, sub_h], title=dcfg.get("title", f"细节图 0{di + 1}"), subtitle=dcfg.get("subtitle", ""), src=dcfg.get("src"), fit=dcfg.get("fit", "contain"), surface="$surface2")
        return self

    def add_showcase_1plus4(
        self,
        main_item: dict[str, Any],
        thumbs: list[dict[str, Any]],
        *,
        top: float = 112,
        h: float = 318,
    ) -> SlideBuilder:
        """L17: Large primary showcase on top + 4 equal thumbnail frames below."""
        main_h = round(h * 0.66)
        thumb_y = top + main_h + 14
        thumb_h = h - main_h - 14
        self.add_photo_slot([48, top, 864, main_h], title=main_item.get("title", "主画面展示区"), subtitle=main_item.get("subtitle", ""), src=main_item.get("src"), fit=main_item.get("fit", "contain"))
        count = min(4, max(1, len(thumbs)))
        gap = 12
        tw = (864 - gap * (count - 1)) / count
        for i, th in enumerate(thumbs[:count]):
            tx = 48 + i * (tw + gap)
            self.add_photo_slot([tx, thumb_y, tw, thumb_h], title=th.get("title", f"视图 0{i + 1}"), subtitle=th.get("subtitle", ""), src=th.get("src"), fit=th.get("fit", "contain"), surface="$surface2")
        return self

    def add_flow_5step(
        self,
        steps: list[dict[str, str]],
        *,
        top: float = 118,
        h: float = 84,
        focal_index: int | None = None,
    ) -> SlideBuilder:
        """L18 top band: 5 linked horizontal flow steps (optional single inverted focal step)."""
        count = min(5, max(1, len(steps)))
        gap = 21
        step_w = (864 - gap * (count - 1)) / count
        for i, st in enumerate(steps[:count]):
            x = 48 + i * (step_w + gap)
            is_focal = focal_index is not None and i == focal_index
            is_edge = focal_index is None and i in (0, count - 1)
            fill_c = "$primary" if is_focal else ("$primarySoft" if is_edge else "$surface")
            border_c = "$primary" if (is_focal or is_edge) else "$border"
            num_c = "$bg" if is_focal else "$primary"
            title_c = "$bg" if is_focal else "$text"
            desc_c = "$bg" if is_focal else "$muted"
            self.add_shape([x, top, step_w, h], shape_name="roundRect", adjustments=[6000], fill=fill_c, border_color=border_c, border_width=1.2 if is_focal else 1.0)
            if st.get("icon"):
                self.add_icon([x + 12, top + 10, 15, 15], st["icon"], color=num_c)
                self.add_text([x + 32, top + 10, 36, 16], st.get("num", f"0{i + 1}"), font_size=10.5, color=num_c, bold=True)
            else:
                self.add_text([x + 12, top + 10, 36, 16], st.get("num", f"0{i + 1}"), font_size=10.5, color=num_c, bold=True)
            self.add_text([x + 12, top + 30, step_w - 24, 22], st.get("title", ""), font_size=13.5, color=title_c, bold=True, role="label")
            self.add_text([x + 12, top + 55, step_w - 24, 20], st.get("desc", ""), font_size=10.5, color=desc_c, role="note")
            if i < count - 1:
                self.add_line([x + step_w + 3, top + h / 2, gap - 6, 0], color="$primary", width=1.5, end_arrow="triangle")
        return self

    def add_layered_arch(
        self,
        layers: list[tuple[str, list[str]]],
        *,
        highlight_row: int = 1,
        side_title: str = "安全与运维",
        side_items: list[str] | None = None,
        bottom_bars: tuple[str, str] | None = None,
        top: float = 112,
    ) -> SlideBuilder:
        """L19: 5-layer directed horizontal architecture + full-height right cross-cutting column."""
        layer_h = 48
        layer_gap = 14
        spine_w = 112
        n_layers = len(layers[:5])
        for ri, (lbl, chips) in enumerate(layers[:5]):
            y = top + ri * (layer_h + layer_gap)
            is_hi = ri == highlight_row
            self.add_shape([48, y, spine_w, layer_h], shape_name="roundRect", adjustments=[5000], fill="$primary" if is_hi else "$surface", border_color="$primary" if is_hi else "$border", border_width=1.2 if is_hi else 1.0)
            self.add_text([54, y, spine_w - 12, layer_h], lbl, font_size=11.5, color="$bg" if is_hi else "$text", bold=True, align=["center", "middle"])
            # Single clean horizontal band with hairline vertical dividers (avoids 30-box clutter)
            band_x, band_w = 170, 598
            self.add_shape([band_x, y, band_w, layer_h], shape_name="roundRect", adjustments=[4000], fill="$primarySoft" if is_hi else "$surface", border_color="$primary" if is_hi else "$border", border_width=1.0 if is_hi else 0.75)
            n_chips = max(1, len(chips))
            cell_w = band_w / n_chips
            for ci, ctxt in enumerate(chips):
                cx = band_x + ci * cell_w
                if ci > 0:
                    self.add_line([cx, y + 11, 0, layer_h - 22], color="$border", width=0.75)
                self.add_text([cx + 6, y, cell_w - 12, layer_h], ctxt, font_size=11.5, color="$primary" if is_hi else "$text", bold=is_hi, align=["center", "middle"])
            if ri < n_layers - 1:
                self.add_line([48 + spine_w / 2, y + layer_h + 1, 0, layer_gap - 3], color="$primary", width=1.4, end_arrow="triangle")

        side_h = n_layers * layer_h + max(0, n_layers - 1) * layer_gap
        self.add_shape([784, top, 128, side_h], shape_name="roundRect", adjustments=[5000], fill="$primarySoft", border_color="$primary", border_width=1.2)
        self.add_text([792, top + 12, 112, 22], side_title, font_size=12, color="$primary", bold=True, align=["center", "middle"])
        s_items = side_items or ["权限审计", "加密传输", "监控告警", "容灾备份", "合规管理"]
        n_side = max(1, len(s_items[:5]))
        side_step = (side_h - 46) / n_side
        for gi, gtxt in enumerate(s_items[:5]):
            gy = top + 40 + gi * side_step
            if gi > 0:
                self.add_line([798, gy, 100, 0], color="$border", width=0.75)
            self.add_text([792, gy + 2, 112, side_step - 4], gtxt, font_size=11, color="$text", align=["center", "middle"])

        if bottom_bars:
            by = top + side_h + 14
            for bi, btxt in enumerate(bottom_bars[:2]):
                bx = 48 + bi * 440
                self.add_shape([bx, by, 424, 34], shape_name="roundRect", adjustments=[4000], fill="$surface", border_color="$border", border_width=0.75)
                self.add_text([bx + 14, by, 396, 34], btxt, font_size=11, color="$muted", align=["left", "middle"], role="note")
        return self

    def add_stacked_roadmap(
        self,
        summary: str,
        segments: list[tuple[float, str]],
        steps: list[dict[str, str]],
        *,
        top: float = 114,
        inverted: bool = False,
    ) -> SlideBuilder:
        """L21: Horizontal stacked progress bar + timeline rail + balanced stage cards."""
        self.add_text([48, top, 864, 22], summary, font_size=12, color="$bg" if inverted else "$text", bold=True)
        bar_y = top + 30
        bar_h = 26
        total_ratio = sum(max(0.0, r) for r, _ in segments) or 1.0
        cur_x = 48.0
        for ratio, col in segments:
            seg_w = 864.0 * (max(0.0, ratio) / total_ratio)
            self.add_shape([round(cur_x), bar_y, max(4, round(seg_w)), bar_h], shape_name="rect", fill=col, border_color=None)
            cur_x += seg_w

        count = min(5, max(1, len(steps)))
        gap = 16
        step_w = (864 - gap * (count - 1)) / count
        # Subtle timeline milestone rail right below the progress bar (segmented between dots, zero overlap)
        rail_y = bar_y + bar_h + 26
        for i in range(count):
            cx = 48 + i * (step_w + gap) + step_w / 2
            if i < count - 1:
                next_cx = 48 + (i + 1) * (step_w + gap) + step_w / 2
                self.add_line([cx + 12, rail_y + 11, next_cx - cx - 24, 0], color="#3B6998" if inverted else "$border", width=1.5)
            is_last = i == count - 1
            dot_fill = "$accent" if (inverted and is_last) else ("#BAE6FD" if inverted else ("$primary" if is_last else "$surface"))
            dot_txt = "$bg" if is_last else "$primary"
            self.add_shape([cx - 11, rail_y, 22, 22], shape_name="ellipse", fill=dot_fill, border_color=None if inverted else "$primary", border_width=0 if inverted else 1.0)
            self.add_text([cx - 11, rail_y, 22, 22], f"0{i + 1}", font_size=9.5, color=dot_txt, bold=True, align=["center", "middle"])

        bottom_y = 424
        # Tight, uniform cards with subtle 6px step rise (max 24px delta -> zero hollow voids!)
        step_delta = 6
        max_h = bottom_y - (rail_y + 38)
        base_h = max(164, max_h - step_delta * (count - 1))
        for i, st in enumerate(steps[:count]):
            x = 48 + i * (step_w + gap)
            col_h = base_h + i * step_delta
            y = bottom_y - col_h
            cx = x + step_w / 2
            # Vertical connector stem linking milestone dot directly to card top
            if y - (rail_y + 22) > 4:
                self.add_line([cx, rail_y + 22, 0, y - (rail_y + 22)], color="#3B6998" if inverted else "$border", width=1.2)
            is_last = i == count - 1
            if inverted:
                fill_c = "$primarySoft" if is_last else "$bg"
                border_c = "$accent" if is_last else "$border"
                phase_c = "$primary"
                title_c = "$primary" if is_last else "$text"
                desc_c = "$text" if is_last else "$muted"
            else:
                fill_c = "$primary" if is_last else "$surface"
                border_c = "$primary" if is_last else "$border"
                phase_c = "$bg" if is_last else "$primary"
                title_c = "$bg" if is_last else "$text"
                desc_c = "$bg" if is_last else "$muted"
            self.add_shape(
                [x, y, step_w, col_h],
                shape_name="roundRect",
                adjustments=[5000],
                fill=fill_c,
                border_color=border_c,
                border_width=1.8 if is_last else 1.0,
            )
            self.add_text([x + 14, y + 14, step_w - 28, 18], st.get("phase", f"阶段 0{i + 1}"), font_size=10, color=phase_c, bold=True)
            self.add_text([x + 14, y + 36, step_w - 28, 24], st.get("title", ""), font_size=14, color=title_c, bold=True, role="label")
            tag = st.get("tag")
            lines = [ln.strip() for ln in str(st.get("desc", "")).split("\n") if ln.strip()]
            if len(lines) > 1:
                for li, ln in enumerate(lines[:3]):
                    self.add_text([x + 14, y + 66 + li * 22, step_w - 28, 20], ln, font_size=11.5, color=desc_c, line_height=1.25, role="body")
            else:
                desc_h = col_h - (108 if tag else 76)
                self.add_text([x + 14, y + 66, step_w - 28, max(54, desc_h)], st.get("desc", ""), font_size=11.5, color=desc_c, line_height=1.5, role="body")
            if tag:
                self.add_line([x + 14, y + col_h - 36, step_w - 28, 0], color="$accent" if (inverted and is_last) else ("$bg" if is_last else "$border"), width=0.75)
                self.add_text([x + 14, y + col_h - 28, step_w - 28, 20], tag, font_size=10, color=phase_c, bold=True, role="note")
        return self

    def add_capability_panorama(
        self,
        stages: list[dict[str, str]],
        *,
        summary: str = "",
        summary_label: str = "覆盖结论",
        top: float = 104,
        h: float = 326,
    ) -> SlideBuilder:
        """SOL-01: Capability panorama mapping business stages -> agents -> customer questions."""
        n = max(2, min(5, len(stages)))
        gap = 12.0
        row_h = (h - gap * (n - 1)) / n
        for i, st in enumerate(stages[:n]):
            yy = top + i * (row_h + gap)
            is_hi = i == 0
            self.add_shape([48, yy, 188, row_h], shape_name="roundRect", adjustments=[3500], fill="$primary" if is_hi else "$primarySoft", border_color="$primary", border_width=1.0)
            self.add_text([60, yy + 10, 164, 18], st.get("code", f"0{i + 1}"), font_size=9.5, color="$primarySoft" if is_hi else "$primary", bold=True, role="note")
            self.add_text([60, yy + 28, 164, max(24.0, row_h - 34.0)], st.get("stage", ""), font_size=12, color="$bg" if is_hi else "$primary", bold=True, line_height=1.25, role="label")
            self.add_shape([248, yy, 326, row_h], shape_name="roundRect", adjustments=[3500], fill="$surface", border_color="$border")
            self.add_text([262, yy + 8, 298, 18], "已启用智能体能力", font_size=9.5, color="$muted", bold=True, role="note")
            self.add_text([262, yy + 26, 298, max(26.0, row_h - 32.0)], st.get("agents", ""), font_size=10.5, color="$text", line_height=1.32, role="body")
            self.add_shape([586, yy, 326, row_h], shape_name="roundRect", adjustments=[3500], fill="$bg", border_color="$border")
            self.add_text([600, yy + 8, 298, 18], "解决的客户核心问题", font_size=9.5, color="$primary", bold=True, role="note")
            self.add_text([600, yy + 26, 298, max(26.0, row_h - 32.0)], st.get("question", ""), font_size=10.5, color="$text", line_height=1.32, role="body")

        filled = ["stage_groups"]
        if any(st.get("question") for st in stages[:n]):
            filled.append("customer_questions")
        self.set_solution_meta(layout_id="SOL-01", filled_slots=filled)
        if summary:
            self.add_takeaway_bar(summary, label=summary_label, y=min(446.0, top + h + 14.0))
        return self

    def add_check_matrix(
        self,
        headers: list[str],
        rows: list[list[str]],
        *,
        column_widths: list[float] | None = None,
        top: float = 104,
        max_height: float = 326,
        highlight_col: int | None = None,
        summary: str = "",
        summary_label: str = "核验要点",
    ) -> SlideBuilder:
        """Native PowerPoint check-item matrix with row-adaptive height (avoids sparse stretched tables)."""
        n_cols = max(1, len(headers))
        row_h = min(78.0, max(38.0, (max_height - 34.0) / max(1, len(rows))))
        table_h = min(max_height, 34.0 + len(rows) * row_h)
        hdr_ratio = round(34.0 / table_h, 4)
        body_ratio = round((1.0 - hdr_ratio) / max(1, len(rows)), 4)
        row_heights = [hdr_ratio] + [body_ratio] * len(rows)
        col_ws = column_widths or [round(1.0 / n_cols, 4)] * n_cols

        table_rows: list[list[dict[str, Any]]] = [
            [{"text": h, "bold": True, "fill": "$primary", "color": "$bg", "fontSize": 10.5} for h in headers]
        ]
        for r_idx, row in enumerate(rows):
            bg_c = "$surface" if r_idx % 2 == 1 else "$bg"
            styled: list[dict[str, Any]] = []
            for c_idx, cell in enumerate(row[:n_cols]):
                is_hi = highlight_col is not None and c_idx == highlight_col
                styled.append(
                    {
                        "text": str(cell),
                        "bold": c_idx == 0 or is_hi,
                        "fill": "$primarySoft" if is_hi else bg_c,
                        "color": "$primary" if is_hi else "$text",
                        "fontSize": 10.0,
                    }
                )
            table_rows.append(styled)

        self.add_table([48, top, 864, round(table_h, 1)], table_rows, column_widths=col_ws, row_heights=row_heights)
        hdr_joined = " ".join(headers)
        slots_filled: list[str] = []
        if any(k in hdr_joined for k in ("材料", "模版", "输入", "对象", "检查项")):
            slots_filled.append("materials")
        if any(k in hdr_joined for k in ("核验", "逻辑", "解析", "规则", "实现")):
            slots_filled.append("verify_points")
        if any(k in hdr_joined for k in ("判定", "输出", "结果", "建议", "状态", "边界")):
            slots_filled.append("output")
        self.set_solution_meta(layout_id="SOL-02", filled_slots=slots_filled)
        if summary:
            bar_y = min(444.0, top + table_h + 14.0)
            self.add_takeaway_bar(summary, label=summary_label, y=bar_y)
        return self

    def add_evidence_verdict_split(
        self,
        *,
        left_title: str,
        evidence_items: list[tuple[str, str]],
        right_title: str,
        verdict_badge: str,
        findings: list[tuple[str, str]],
        remediation: str,
        disclosure: str = "脱敏模拟样例",
        evidence_image: str | None = None,
        evidence_image_caption: str = "",
        top: float = 104,
        h: float = 368,
    ) -> SlideBuilder:
        """Left raw material/evidence excerpt (optional annotated image) + directional arrow + right verdict & remediation."""
        left_w, gap, right_w = 408.0, 22.0, 434.0
        lx, rx = 48.0, 48.0 + left_w + gap

        self.add_shape([lx, top, left_w, h], shape_name="roundRect", adjustments=[4000], fill="$surface", border_color="$border")
        self.add_text([lx + 16, top + 14, left_w - 130, 22], left_title, font_size=13, color="$primary", bold=True, role="label")
        if disclosure:
            self.add_badge([lx + left_w - 114, top + 12, 98, 22], disclosure, filled=False)
        self.add_line([lx + 16, top + 44, left_w - 32, 0], color="$border", width=0.75)

        ev_start_y = top + 54.0
        if evidence_image:
            img_h = min(176.0, h * 0.48)
            self.add_image([lx + 16, ev_start_y, left_w - 32, img_h], evidence_image, fit="contain")
            ev_start_y += img_h + 4.0
            if evidence_image_caption:
                self.add_text([lx + 16, ev_start_y, left_w - 32, 18], evidence_image_caption, font_size=9.5, color="$muted", role="caption")
                ev_start_y += 22.0

        n_ev = max(1, len(evidence_items))
        avail_ev_h = max(48.0, (top + h - 10.0) - ev_start_y)
        ev_slot = min(76.0, avail_ev_h / n_ev)
        for i, (k, v) in enumerate(evidence_items):
            yy = ev_start_y + i * ev_slot
            self.add_shape([lx + 16, yy, left_w - 32, max(36.0, ev_slot - 6.0)], shape_name="roundRect", adjustments=[3500], fill="$bg", border_color="$border")
            self.add_text([lx + 26, yy + 5, left_w - 52, 17], k, font_size=10.5, color="$primary", bold=True, role="label")
            self.add_text([lx + 26, yy + 22, left_w - 52, max(20.0, ev_slot - 28.0)], v, font_size=10.0 if evidence_image else 10.5, color="$text", line_height=1.28 if evidence_image else 1.32, role="body")

        # Directional connector visually linking Left Evidence -> Right Verdict
        self.add_line([lx + left_w + 3.0, top + h / 2.0, gap - 6.0, 0], color="$primary", width=1.8, end_arrow=True)

        self.add_shape([rx, top, right_w, h], shape_name="roundRect", adjustments=[4000], fill="$bg", border_color="$primary", border_width=1.2, shadow=True)
        self.add_text([rx + 16, top + 14, right_w - 136, 22], right_title, font_size=13, color="$text", bold=True, role="label")
        self.add_badge([rx + right_w - 118, top + 12, 102, 22], verdict_badge, filled=True, tone="auto")
        self.add_line([rx + 16, top + 44, right_w - 32, 0], color="$border", width=0.75)

        rem_h = 88.0
        n_f = max(1, len(findings))
        f_slot = min(68.0, (h - 62.0 - rem_h) / n_f)
        for i, (fk, fv) in enumerate(findings):
            yy = top + 52.0 + i * f_slot
            self.add_text([rx + 16, yy, right_w - 32, 18], fk, font_size=10.5, color="$primary", bold=True, role="label")
            self.add_text([rx + 16, yy + 18, right_w - 32, max(24.0, f_slot - 22.0)], fv, font_size=10.5, color="$text", line_height=1.32, role="body")

        rem_y = top + h - rem_h - 10.0
        self.add_shape([rx + 16, rem_y, right_w - 32, rem_h], shape_name="roundRect", adjustments=[4000], fill="$primarySoft", border_color="$primary", border_width=0.75)
        self.add_text([rx + 28, rem_y + 8, right_w - 56, 18], "复核与补证建议", font_size=10.5, color="$primary", bold=True, role="label")
        self.add_text([rx + 28, rem_y + 27, right_w - 56, rem_h - 33.0], remediation, font_size=10.5, color="$text", line_height=1.32, role="body")
        slots_filled = []
        if evidence_items or evidence_image:
            slots_filled.extend(["evidence_excerpt", "key_fields"])
        if findings:
            slots_filled.append("verdict_basis")
        if verdict_badge and remediation:
            slots_filled.append("audit_opinion")
        self.set_solution_meta(layout_id="SOL-03", filled_slots=slots_filled)
        return self

    def add_pass_fail_case(
        self,
        *,
        case_meta: str,
        fail_block: dict[str, Any],
        pass_block: dict[str, Any],
        top: float = 102,
        h: float = 374,
    ) -> SlideBuilder:
        """Side-by-side FAIL vs PASS business case showing materials, findings, basis, and remediation."""
        self.add_shape([48, top, 864, 34], shape_name="roundRect", adjustments=[4000], fill="$surface", border_color="$border")
        self.add_text([62, top + 7, 836, 20], case_meta, font_size=10.5, color="$primary", bold=True, role="label")

        card_y = top + 44.0
        card_h = h - 44.0
        col_w, gap = 422.0, 20.0
        specs = [
            (48.0, fail_block, "$surface", "$accent", False),
            (48.0 + col_w + gap, pass_block, "$primarySoft", "$primary", True),
        ]
        for cx, blk, fill_c, accent_c, is_pass in specs:
            self.add_shape([cx, card_y, col_w, card_h], shape_name="roundRect", adjustments=[4000], fill=fill_c, border_color=accent_c, border_width=1.2, shadow=True)
            self.add_text([cx + 16, card_y + 12, col_w - 122, 22], blk.get("title", "通过样例" if is_pass else "未通过样例"), font_size=13, color=accent_c, bold=True, role="label")
            self.add_badge([cx + col_w - 104, card_y + 10, 88, 22], blk.get("status", "PASS" if is_pass else "FAIL"), filled=True, tone="auto")
            self.add_line([cx + 16, card_y + 42, col_w - 32, 0], color="$border", width=0.75)

            rows = blk.get("rows") or []
            n_r = max(1, len(rows))
            slot = (card_h - 54.0) / n_r
            for ri, (rk, rv) in enumerate(rows):
                ry = card_y + 48.0 + ri * slot
                self.add_text([cx + 16, ry, col_w - 32, 18], rk, font_size=10.5, color=accent_c, bold=True, role="label")
                self.add_text([cx + 16, ry + 18, col_w - 32, max(24.0, slot - 22.0)], rv, font_size=10.5, color="$text", line_height=1.32, role="body")
        # Directional arrow visually connecting FAIL (before) -> PASS (after)
        self.add_line([48.0 + col_w + 3.0, card_y + card_h / 2.0, gap - 6.0, 0], color="$primary", width=1.8, end_arrow=True)
        slots_filled = []
        if fail_block.get("rows"):
            slots_filled.append("fail_case")
        if pass_block.get("rows"):
            slots_filled.append("pass_case")
        if fail_block.get("rows") and pass_block.get("rows"):
            slots_filled.append("verdict_diff")
        self.set_solution_meta(layout_id="SOL-04", filled_slots=slots_filled)
        return self

    def add_cross_material_flow(
        self,
        stages: list[dict[str, str]],
        *,
        bottom_note: str = "",
        top: float = 112,
        h: float = 248,
    ) -> SlideBuilder:
        """3-to-4 stage cross-material verification pipeline with directional connectors."""
        n = max(2, min(4, len(stages)))
        gap = 22.0
        card_w = (864.0 - gap * (n - 1)) / n
        for i, st in enumerate(stages[:n]):
            cx = 48.0 + i * (card_w + gap)
            is_hi = i == (n - 2)
            self.add_shape(
                [cx, top, card_w, h],
                shape_name="roundRect",
                adjustments=[4500],
                fill="$primarySoft" if is_hi else "$surface",
                border_color="$primary" if is_hi else "$border",
                border_width=1.4 if is_hi else 1.0,
            )
            self.add_badge([cx + 14, top + 14, 72, 22], st.get("step", f"STEP 0{i + 1}"), filled=is_hi)
            self.add_text([cx + 14, top + 44, card_w - 28, 24], st.get("title", ""), font_size=13, color="$primary" if is_hi else "$text", bold=True, role="label")
            self.add_line([cx + 14, top + 74, card_w - 28, 0], color="$border", width=0.75)
            self.add_text([cx + 14, top + 84, card_w - 28, h - 134.0], st.get("body", ""), font_size=10.5, color="$text", line_height=1.42, role="body")
            if st.get("output"):
                self.add_shape([cx + 14, top + h - 42.0, card_w - 28, 30.0], shape_name="roundRect", adjustments=[3500], fill="$bg", border_color="$border")
                self.add_text([cx + 22, top + h - 36.0, card_w - 44, 18.0], st["output"], font_size=9.5, color="$primary", bold=True, role="note")
            if i < n - 1:
                ay = top + h / 2.0
                self.add_line([cx + card_w + 3.0, ay, gap - 6.0, 0], color="$primary", width=1.6, end_arrow=True)
        if bottom_note:
            self.add_takeaway_bar(bottom_note, label="流转结论", y=min(444.0, top + h + 20.0))
        slots_filled = ["material_links"]
        if len(stages) >= 3:
            slots_filled.append("diff_check")
        if bottom_note or any(st.get("output") for st in stages[:n]):
            slots_filled.append("followup_action")
        self.set_solution_meta(layout_id="SOL-05", filled_slots=slots_filled)
        return self

    def add_audit_result_sample(
        self,
        *,
        header_meta: list[tuple[str, str]],
        status_label: str,
        findings: list[str],
        missing_items: list[str],
        next_actions: list[str],
        disclosure: str = "脱敏模拟输出",
        top: float = 104,
        h: float = 316,
    ) -> SlideBuilder:
        """Structured audit-result deliverable card (check_code, status, findings, missing items, next actions)."""
        self.add_shape([48, top, 864, 56], shape_name="roundRect", adjustments=[3500], fill="$primary", border_color="$primary")
        n_meta = max(1, len(header_meta))
        m_w = 680.0 / n_meta
        for i, (mk, mv) in enumerate(header_meta):
            mx = 64.0 + i * m_w
            self.add_text([mx, top + 8, m_w - 10, 16], mk, font_size=9.5, color="$primarySoft", role="note")
            self.add_text([mx, top + 26, m_w - 10, 22], mv, font_size=12, color="$bg", bold=True, role="label")
        self.add_badge([760, top + 16, 136, 24], status_label, filled=False)

        body_y = top + 68.0
        body_h = h - 98.0
        cols = [
            (48.0, 326.0, "智能体核验发现（reason）", findings, "$bg", "$primary"),
            (390.0, 250.0, "缺失材料 / 缺扫资产", missing_items, "$surface", "$accent"),
            (656.0, 256.0, "整改与复核建议", next_actions, "$primarySoft", "$primary"),
        ]
        for cx, cw, ctitle, items, fill_c, accent_c in cols:
            self.add_shape([cx, body_y, cw, body_h], shape_name="roundRect", adjustments=[4000], fill=fill_c, border_color="$border")
            self.add_text([cx + 14, body_y + 12, cw - 28, 22], ctitle, font_size=12, color=accent_c, bold=True, role="label")
            self.add_line([cx + 14, body_y + 40, cw - 28, 0], color="$border", width=0.75)
            body_text = "\n".join(f"{idx + 1}. {it}" for idx, it in enumerate(items))
            self.add_text([cx + 14, body_y + 48, cw - 28, body_h - 58.0], body_text, font_size=10.5, color="$text", line_height=1.45, role="body")
        # Directional arrows linking findings -> missing items -> remediation actions
        self.add_line([48.0 + 326.0 + 2.0, body_y + body_h / 2.0, 12.0, 0], color="$primary", width=1.6, end_arrow=True)
        self.add_line([390.0 + 250.0 + 2.0, body_y + body_h / 2.0, 12.0, 0], color="$primary", width=1.6, end_arrow=True)

        self.add_text([48, top + h - 22, 864, 18], f"口径声明：{disclosure}（数据结构严格对齐后端 AlgorithmResult Schema，具体业务值已脱敏处理）", font_size=9.5, color="$muted", role="note")
        slots_filled = []
        if header_meta:
            slots_filled.append("target_object")
        if status_label:
            slots_filled.append("verdict")
        if findings:
            slots_filled.append("reason")
        if missing_items:
            slots_filled.append("missing_materials")
        if next_actions:
            slots_filled.append("remediation")
        self.set_solution_meta(layout_id="SOL-06", filled_slots=slots_filled)
        return self

    # --- Swiss International Frameless Hairline Layouts (zero rounded card walls) ---

    def add_swiss_cover(
        self,
        title: str,
        *,
        kicker: str = "",
        subtitle: str = "",
        meta_left: str = "",
        meta_right: str = "",
    ) -> SlideBuilder:
        """Full-bleed $primary Swiss International cover (S01) with monumental inverted typography & bottom metadata strip."""
        self.bg = "$primary"
        self.page_type = "cover"
        self.add_line([48, 52, 864, 0], color="$bg", width=1.2)
        if kicker:
            self.add_text([48, 66, 620, 22], kicker, font_size=10.5, color="$bg", bold=True, role="label")
        self.add_text([48, 126, 840, 178], title, font_size=44, color="$bg", bold=False, line_height=1.18, role="title")
        if subtitle:
            self.add_text([48, 326, 640, 68], subtitle, font_size=14, color="$primarySoft", line_height=1.48, role="body")
        self.add_line([48, 456, 864, 0], color="$bg", width=0.75)
        if meta_left:
            self.add_text([48, 470, 520, 22], meta_left, font_size=10.5, color="$bg", bold=True, role="note")
        if meta_right:
            self.add_text([580, 470, 332, 22], meta_right, font_size=10.5, color="$primarySoft", align=["right", "top"], role="note")
        return self

    def add_swiss_split_closing(
        self,
        manifesto: str,
        *,
        kicker: str = "CLOSING MANIFESTO",
        right_title: str = "下一步行动",
        right_items: list[tuple[str, str]],
        footnote: str = "",
    ) -> SlideBuilder:
        """50/50 Ink-vs-Paper Swiss split closing slide (S09) with stark tonal contrast and hairline action ledger."""
        self.page_type = "closing"
        self.bg = "$bg"
        # Left 50% dark ink canvas
        self.add_shape([0, 0, 480, 540], shape_name="rect", fill="$text", border_color=None)
        self.add_line([48, 56, 384, 0], color="$bg", width=1.2)
        self.add_text([48, 70, 384, 20], kicker, font_size=10, color="$bg", bold=True, role="label")
        self.add_text([48, 132, 384, 230], manifesto, font_size=34, color="$bg", bold=False, line_height=1.24, role="title")
        if footnote:
            self.add_text([48, 468, 384, 24], footnote, font_size=10, color="$surface2", role="note")
        # Right 50% crisp paper canvas
        rx, rw = 528.0, 384.0
        self.add_line([rx, 56, rw, 0], color="$primary", width=2.0)
        self.add_text([rx, 72, rw, 26], right_title, font_size=14, color="$primary", bold=True, role="label")
        n_it = max(1, len(right_items))
        slot = 340.0 / n_it
        for i, (rk, rv) in enumerate(right_items):
            ry = 122.0 + i * slot
            self.add_text([rx, ry, rw, 20], f"0{i + 1}  {rk}", font_size=12, color="$text", bold=True, role="label")
            self.add_text([rx, ry + 24.0, rw, max(28.0, slot - 36.0)], rv, font_size=11, color="$muted", line_height=1.42, role="body")
            if i < n_it - 1:
                self.add_line([rx, ry + slot - 8.0, rw, 0], color="$border", width=0.75)
        return self

    def add_swiss_statement(
        self,
        statement: str,
        *,
        kicker: str = "",
        subtext: str = "",
        footnote: str = "",
        accent_tag: str = "",
        top: float = 112,
    ) -> SlideBuilder:
        """Swiss International frameless big-type statement slide (inverse weight: 40pt regular statement + bold 10pt kicker)."""
        self.add_line([48, top, 864, 0], color="$primary", width=2.0)
        cur_y = top + 16.0
        if kicker or accent_tag:
            if kicker:
                self.add_text([48, cur_y, 620, 20], kicker, font_size=10.5, color="$primary", bold=True, role="label")
            if accent_tag:
                self.add_text([680, cur_y, 232, 20], accent_tag, font_size=10.5, color="$muted", bold=True, align=["right", "top"], role="label")
            cur_y += 32.0
        self.add_text([48, cur_y, 864, 192], statement, font_size=40, color="$text", bold=False, line_height=1.22, role="title")
        div_y = cur_y + 206.0
        self.add_line([48, div_y, 864, 0], color="$border", width=0.75)
        if subtext:
            self.add_text([48, div_y + 16.0, 560, 84], subtext, font_size=12.5, color="$muted", line_height=1.5, role="body")
        if footnote:
            self.add_text([636, div_y + 16.0, 276, 84], footnote, font_size=10.5, color="$primary", bold=True, line_height=1.45, align=["right", "top"], role="note")
        return self

    def add_swiss_kpi_tower(
        self,
        items: list[tuple[str, str, str]],
        *,
        bar_weights: list[float] | None = None,
        footnote: str = "",
        top: float = 114,
        h: float = 322,
    ) -> SlideBuilder:
        """Swiss International frameless hairline KPI columns with optional proportional accent bar heights (S06)."""
        n = max(2, min(4, len(items)))
        gap = 28.0
        col_w = (864.0 - gap * (n - 1)) / n
        weights = bar_weights or [1.0 - i * 0.22 for i in range(n)]
        for i, (num, lbl, desc) in enumerate(items[:n]):
            cx = 48.0 + i * (col_w + gap)
            bar_h = max(4.0, min(14.0, 14.0 * max(0.25, float(weights[i] if i < len(weights) else 0.5))))
            self.add_shape([cx, top, col_w, bar_h], shape_name="rect", fill="$primary" if i == 0 else "$text", border_color=None)
            self.add_text([cx, top + bar_h + 12.0, col_w, 18], f"0{i + 1}", font_size=10, color="$muted", bold=True, role="note")
            self.add_text([cx, top + bar_h + 36.0, col_w, 66], num, font_size=44 if n <= 3 else 36, color="$primary" if i == 0 else "$text", bold=False, role="label")
            self.add_text([cx, top + bar_h + 110.0, col_w, 26], lbl, font_size=13, color="$text", bold=True, role="label")
            self.add_line([cx, top + bar_h + 142.0, col_w, 0], color="$border", width=0.75)
            self.add_text([cx, top + bar_h + 154.0, col_w, h - bar_h - 160.0], desc, font_size=11, color="$muted", line_height=1.46, role="body")
            if i < n - 1:
                self.add_line([cx + col_w + gap / 2.0, top + 12.0, 0, h - 24.0], color="$border", width=0.75)
        if footnote:
            self.add_line([48, top + h + 10.0, 864, 0], color="$border", width=0.75)
            self.add_text([48, top + h + 20.0, 864, 22], footnote, font_size=10, color="$muted", role="note")
        return self

    def add_swiss_duo_hairline(
        self,
        *,
        left_label: str,
        left_title: str,
        left_items: list[tuple[str, str]],
        right_label: str,
        right_title: str,
        right_items: list[tuple[str, str]],
        top: float = 112,
        h: float = 352,
    ) -> SlideBuilder:
        """Swiss International 50/50 frameless hairline comparison (zero gray boxes)."""
        col_w, gap = 412.0, 40.0
        lx, rx = 48.0, 48.0 + col_w + gap
        self.add_line([48.0 + col_w + gap / 2.0, top, 0, h], color="$border", width=0.75)
        for cx, lbl, title, items, accent in [
            (lx, left_label, left_title, left_items, "$muted"),
            (rx, right_label, right_title, right_items, "$primary"),
        ]:
            self.add_line([cx, top, col_w, 0], color=accent, width=2.0)
            self.add_text([cx, top + 12.0, col_w, 18], lbl, font_size=10, color=accent, bold=True, role="label")
            self.add_text([cx, top + 32.0, col_w, 28], title, font_size=16, color="$text", bold=True, role="label")
            self.add_line([cx, top + 68.0, col_w, 0], color="$border", width=0.75)
            n_it = max(1, len(items))
            slot = (h - 78.0) / n_it
            for ri, (rk, rv) in enumerate(items):
                ry = top + 78.0 + ri * slot
                self.add_text([cx, ry, col_w, 18], rk, font_size=11, color="$primary" if accent == "$primary" else "$text", bold=True, role="label")
                self.add_text([cx, ry + 20.0, col_w, max(24.0, slot - 28.0)], rv, font_size=10.5, color="$muted", line_height=1.38, role="body")
                if ri < n_it - 1:
                    self.add_line([cx, ry + slot - 6.0, col_w, 0], color="$border", width=0.5)
        return self

    def add_swiss_wide_hero(
        self,
        image_src: str | None,
        *,
        columns: list[tuple[str, str]],
        image_caption: str = "",
        fallback_banner: str = "",
        image_fit: str = "contain",
        top: float = 104,
    ) -> SlideBuilder:
        """Swiss 21:9 wide hero visual + 3 frameless hairline takeaway columns below (falls back cleanly if no image)."""
        hero_h = 204.0
        if image_src:
            self.add_image([48, top, 864, hero_h], image_src, fit=image_fit, border_color="$border", border_width=0.75)
            if image_caption:
                self.add_text([48, top + hero_h + 4.0, 864, 16], image_caption, font_size=9.5, color="$muted", role="caption")
        else:
            self.add_shape([48, top, 864, hero_h], shape_name="rect", fill="$primary", border_color=None)
            self.add_text([72, top + 58.0, 816, 80], fallback_banner or "核心视觉锚点（无图时纯色排版兜底）", font_size=26, color="$bg", bold=True, line_height=1.3, role="title")

        col_top = top + hero_h + (28.0 if image_caption and image_src else 20.0)
        n = max(2, min(3, len(columns)))
        gap = 28.0
        col_w = (864.0 - gap * (n - 1)) / n
        for i, (ct, cb) in enumerate(columns[:n]):
            cx = 48.0 + i * (col_w + gap)
            self.add_line([cx, col_top, col_w, 0], color="$primary" if i == 0 else "$border", width=1.6 if i == 0 else 0.75)
            self.add_text([cx, col_top + 10.0, col_w, 22], ct, font_size=12.5, color="$text", bold=True, role="label")
            self.add_text([cx, col_top + 36.0, col_w, 108.0], cb, font_size=10.5, color="$muted", line_height=1.42, role="body")
        return self

    # --- Rich Composable Business, Multi-Image & Architecture Builders ---

    def add_before_after_split(
        self,
        *,
        before_title: str,
        before_points: list[str],
        after_title: str,
        after_points: list[str],
        transitions: list[str] | None = None,
        top: float = 108,
        h: float = 352,
    ) -> SlideBuilder:
        """Asymmetric Before -> Center Transition Pills -> After transformation split."""
        side_w, mid_w, gap = 334.0, 168.0, 14.0
        lx = 48.0
        mx = lx + side_w + gap
        rx = mx + mid_w + gap

        self.add_shape([lx, top, side_w, h], shape_name="roundRect", adjustments=[4000], fill="$surface", border_color="$border", border_width=1.0)
        self.add_badge([lx + 16, top + 14, 92, 22], "BEFORE · 现状", filled=False, tone="danger")
        self.add_text([lx + 16, top + 46, side_w - 32, 24], before_title, font_size=14, color="$text", bold=True, role="label")
        self.add_line([lx + 16, top + 76, side_w - 32, 0], color="$border", width=0.75)
        self.add_text([lx + 16, top + 88, side_w - 32, h - 102], "\n\n".join(f"— {pt}" for pt in before_points), font_size=11, color="$muted", line_height=1.44, role="body")

        self.add_shape([rx, top, side_w, h], shape_name="roundRect", adjustments=[4000], fill="$primarySoft", border_color="$primary", border_width=1.4, shadow=True)
        self.add_badge([rx + 16, top + 14, 92, 22], "AFTER · 升级", filled=True, tone="success")
        self.add_text([rx + 16, top + 46, side_w - 32, 24], after_title, font_size=14, color="$primary", bold=True, role="label")
        self.add_line([rx + 16, top + 76, side_w - 32, 0], color="$primary", width=0.75)
        self.add_text([rx + 16, top + 88, side_w - 32, h - 102], "\n\n".join(f"— {pt}" for pt in after_points), font_size=11, color="$text", line_height=1.44, role="body")

        pills = transitions or ["效率跃迁", "质量闭环", "零漏检"]
        n_p = max(1, min(4, len(pills)))
        slot = h / (n_p + 1)
        for i, lbl in enumerate(pills[:n_p]):
            py = top + slot * (i + 1) - 16.0
            self.add_line([mx - 10.0, py + 16.0, 12.0, 0], color="$primary", width=1.4)
            self.add_badge([mx, py, mid_w, 32], f"{lbl} →", filled=True, font_size=10.5)
            self.add_line([mx + mid_w, py + 16.0, 12.0, 0], color="$primary", width=1.4, end_arrow=True)
        return self

    def add_feature_detail_split(
        self,
        *,
        anchor_kicker: str,
        anchor_headline: str,
        anchor_body: str,
        details: list[tuple[str, str]],
        anchor_icon: str | None = None,
        top: float = 108,
        h: float = 356,
    ) -> SlideBuilder:
        """Asymmetric 1:2 split — left dark $primary anchor pillar (34%) + right frameless hairline detail list (66%)."""
        left_w, gap = 300.0, 32.0
        rx, right_w = 48.0 + left_w + gap, 864.0 - left_w - gap

        self.add_shape([48, top, left_w, h], shape_name="roundRect", adjustments=[4000], fill="$primary", border_color="$primary", shadow=True)
        cy = top + 20.0
        if anchor_icon:
            self.add_icon([66, cy, 22, 22], anchor_icon, color="$primarySoft")
            cy += 34.0
        self.add_text([66, cy, left_w - 36, 18], anchor_kicker, font_size=10, color="$primarySoft", bold=True, role="label")
        self.add_text([66, cy + 24.0, left_w - 36, 92], anchor_headline, font_size=24, color="$bg", bold=True, line_height=1.24, role="label")
        self.add_line([66, cy + 124.0, left_w - 36, 0], color="$primarySoft", width=0.75)
        self.add_text([66, cy + 138.0, left_w - 36, max(60.0, (top + h) - (cy + 150.0))], anchor_body, font_size=11.5, color="$primarySoft", line_height=1.48, role="body")

        n_d = max(1, len(details))
        slot = h / n_d
        for i, (dk, dv) in enumerate(details):
            ry = top + i * slot
            self.add_line([rx, ry, right_w, 0], color="$primary" if i == 0 else "$border", width=1.6 if i == 0 else 0.75)
            self.add_text([rx, ry + 10.0, 34, 22], f"0{i + 1}", font_size=11, color="$primary", bold=True, role="note")
            self.add_text([rx + 36, ry + 8.0, right_w - 36, 22], dk, font_size=13, color="$text", bold=True, role="label")
            self.add_text([rx + 36, ry + 34.0, right_w - 36, max(28.0, slot - 42.0)], dv, font_size=11, color="$muted", line_height=1.42, role="body")
        return self

    def add_architecture_layers(
        self,
        layers: list[dict[str, Any]],
        *,
        top: float = 108,
        h: float = 356,
    ) -> SlideBuilder:
        """3-to-4 horizontal architecture layers (left dark tier label + right module blocks + downward connectors)."""
        n = max(2, min(4, len(layers)))
        gap = 18.0
        row_h = (h - gap * (n - 1)) / n
        label_w = 176.0
        mod_area_x = 48.0 + label_w + 14.0
        mod_area_w = 864.0 - label_w - 14.0
        for i, lyr in enumerate(layers[:n]):
            ry = top + i * (row_h + gap)
            self.add_shape([48, ry, label_w, row_h], shape_name="roundRect", adjustments=[3500], fill="$primary" if i == 0 else "$text", border_color=None)
            self.add_text([60, ry + 10, label_w - 24, 22], str(lyr.get("name") or f"Layer {i + 1}"), font_size=12.5, color="$bg", bold=True, role="label")
            if lyr.get("desc"):
                self.add_text([60, ry + 34, label_w - 24, row_h - 42], str(lyr["desc"]), font_size=9.8, color="$primarySoft", line_height=1.3, role="note")
            mods = list(lyr.get("modules") or [])
            nm = max(1, len(mods))
            mgap = 12.0
            mw = (mod_area_w - mgap * (nm - 1)) / nm
            for j, m in enumerate(mods):
                mx = mod_area_x + j * (mw + mgap)
                m_title = m[0] if isinstance(m, (list, tuple)) else str(m)
                m_sub = m[1] if isinstance(m, (list, tuple)) and len(m) > 1 else ""
                self.add_shape([mx, ry, mw, row_h], shape_name="roundRect", adjustments=[3500], fill="$primarySoft" if i == 0 else "$surface", border_color="$primary" if i == 0 else "$border")
                self.add_text([mx + 12, ry + 10, mw - 24, 22], m_title, font_size=11.5, color="$primary" if i == 0 else "$text", bold=True, role="label")
                if m_sub:
                    self.add_text([mx + 12, ry + 34, mw - 24, row_h - 42], m_sub, font_size=10, color="$muted", line_height=1.32, role="body")
            if i < n - 1:
                self.add_line([48.0 + label_w / 2.0, ry + row_h + 2.0, 0, gap - 4.0], color="$primary", width=1.6, end_arrow=True)
        return self

    def add_hero_plus_side_thumbs(
        self,
        *,
        hero_src: str,
        hero_title: str,
        hero_caption: str,
        thumbs: list[tuple[str, str, str]],
        top: float = 104,
        h: float = 368,
    ) -> SlideBuilder:
        """Multi-image layout: left 60% hero visual + caption, right 40% stacked detail thumbnails."""
        left_w, gap = 524.0, 20.0
        rx, right_w = 48.0 + left_w + gap, 864.0 - left_w - gap

        self.add_shape([48, top, left_w, h], shape_name="roundRect", adjustments=[4000], fill="$surface", border_color="$border", shadow=True)
        self.add_image([60, top + 12, left_w - 24, h - 86], hero_src, fit="cover", border_color="$border", border_width=0.75)
        self.add_text([60, top + h - 66, left_w - 24, 22], hero_title, font_size=13, color="$primary", bold=True, role="label")
        self.add_text([60, top + h - 42, left_w - 24, 34], hero_caption, font_size=10.5, color="$muted", line_height=1.35, role="caption")

        n_t = max(1, min(2, len(thumbs)))
        tgap = 14.0
        th = (h - tgap * (n_t - 1)) / n_t
        for i, (tsrc, ttitle, tcap) in enumerate(thumbs[:n_t]):
            ty = top + i * (th + tgap)
            self.add_shape([rx, ty, right_w, th], shape_name="roundRect", adjustments=[4000], fill="$bg", border_color="$border")
            self.add_image([rx + 10, ty + 10, right_w - 20, th - 64], tsrc, fit="cover", border_color="$border", border_width=0.5)
            self.add_text([rx + 10, ty + th - 48, right_w - 20, 20], ttitle, font_size=11.5, color="$text", bold=True, role="label")
            self.add_text([rx + 10, ty + th - 26, right_w - 20, 20], tcap, font_size=9.8, color="$muted", role="caption")
        return self

    def add_gallery_3col(
        self,
        items: list[dict[str, str]],
        *,
        top: float = 104,
        h: float = 368,
    ) -> SlideBuilder:
        """Multi-image 3-column showcase gallery: 16:10 top photo + kicker + title + description + bottom metric."""
        n = max(2, min(3, len(items)))
        gap = 18.0
        col_w = (864.0 - gap * (n - 1)) / n
        img_h = round(col_w * 0.56)
        for i, it in enumerate(items[:n]):
            cx = 48.0 + i * (col_w + gap)
            self.add_shape([cx, top, col_w, h], shape_name="roundRect", adjustments=[4000], fill="$bg", border_color="$border", shadow=True)
            if it.get("src"):
                self.add_image([cx + 10, top + 10, col_w - 20, img_h], it["src"], fit="cover", border_color="$border", border_width=0.5)
            y_cur = top + img_h + 20.0
            if it.get("kicker"):
                self.add_text([cx + 14, y_cur, col_w - 28, 16], it["kicker"], font_size=9.5, color="$primary", bold=True, role="label")
                y_cur += 18.0
            self.add_text([cx + 14, y_cur, col_w - 28, 22], it.get("title", ""), font_size=13, color="$text", bold=True, role="label")
            self.add_text([cx + 14, y_cur + 26.0, col_w - 28, max(36.0, (top + h - 40.0) - (y_cur + 26.0))], it.get("body", ""), font_size=10.5, color="$muted", line_height=1.4, role="body")
            if it.get("meta"):
                self.add_line([cx + 14, top + h - 34.0, col_w - 28, 0], color="$border", width=0.5)
                self.add_text([cx + 14, top + h - 26.0, col_w - 28, 18], it["meta"], font_size=10, color="$primary", bold=True, role="note")
        return self

    def to_dict(self) -> dict[str, Any]:
        out: dict[str, Any] = {
            "pageType": self.page_type,
            "background": {"type": "solid", "color": self.bg},
            "elements": self.elements,
        }
        if self.notes:
            out["notes"] = self.notes
        if self.solution_meta:
            out["solutionMeta"] = self.solution_meta
        return out


class DeckBuilder:
    """High-level builder that outputs a standard PPTD v2 project folder."""

    def __init__(
        self,
        title: str,
        *,
        theme: str = "mckinsey-navy",
        size: tuple[int, int] = (960, 540),
        default_font: dict[str, str] | None = None,
    ) -> None:
        self.title = title
        self.theme_id = theme
        self.palette = load_palette(theme)
        self.size = size
        self.default_font = dict(default_font or DEFAULT_FONT)
        self.slides: list[SlideBuilder] = []

    def add_slide(
        self,
        filename: str,
        *,
        page_type: str = "content",
        bg: str = "$bg",
        notes: str = "",
        texture: str | None = None,
    ) -> SlideBuilder:
        if not filename.startswith("pages/"):
            filename = f"pages/{filename}"
        if not filename.endswith(".page"):
            filename = f"{filename}.page"
        sb = SlideBuilder(
            filename,
            page_type=page_type,
            bg=bg,
            notes=notes,
            size=self.size,
            default_font=self.default_font,
        )
        if texture:
            sb.add_texture(texture)
        self.slides.append(sb)
        return sb

    def save(self, out_dir: str | Path, manifest_name: str = "deck.pptd") -> Path:
        root = Path(out_dir)
        (root / "pages").mkdir(parents=True, exist_ok=True)
        used_textures: set[str] = set()
        page_paths: list[str] = []
        for sb in self.slides:
            used_textures.update(sb._textures)
            page_paths.append(sb.filename)
            target = root / sb.filename
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_text(json.dumps(sb.to_dict(), ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

        if used_textures:
            tex_dest = root / "media" / "textures"
            tex_dest.mkdir(parents=True, exist_ok=True)
            for name in sorted(used_textures):
                shutil.copy2(TEXTURES_DIR / f"{name}.svg", tex_dest / f"{name}.svg")

        manifest = {
            "version": "v2",
            "title": self.title,
            "size": list(self.size),
            "theme": {"colors": dict(self.palette["colors"])},
            "pages": page_paths,
        }
        manifest_path = root / manifest_name
        manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        return manifest_path

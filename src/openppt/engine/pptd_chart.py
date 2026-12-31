"""
PPTD v2 Chart 渲染引擎（现代咨询极简美学版）。

设计规范（参考 McKinsey / AntV G2 / Modern Slate）：
- 去图表垃圾：默认隐藏上/右/左边框线与刻度短线，仅保留极浅底轴与极浅横向虚线网格
- 明暗背景自适应：自动检测所在页面背景亮度，深色背景自动切换浅色文字与暗灰网格
- 现代低饱和克制配色：优先使用主题色，其次使用现代低饱和数据色板
- 完整覆盖 PPTD v2 全部 13 种 series 类型 + 水平柱状图 + 双轴组合图：
  - 原生可编辑 PPTX 图表：bar / line / area / pie(doughnut) / radar / scatter / bubble
  - 300dpi 透明高清图：waterfall / heatmap / treemap / sunburst / sankey / candlestick+MA / stream area / combo
"""

import colorsys
import contextlib
import math

from pptx.chart.data import BubbleChartData, CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_MARK
from pptx.oxml.ns import qn
from pptx.util import Pt

# 现代咨询 / Tailwind Slate 协调低饱和数据色板
DEFAULT_PALETTE = [
    "#2563EB",  # Deep Royal Blue
    "#0EA5E9",  # Sky Cyan
    "#10B981",  # Emerald Teal
    "#F59E0B",  # Warm Amber
    "#6366F1",  # Indigo
    "#64748B",  # Cool Slate
    "#EC4899",  # Muted Rose
    "#14B8A6",  # Mint Teal
]

LEGEND_POS_MAP = {
    "top": XL_LEGEND_POSITION.TOP,
    "bottom": XL_LEGEND_POSITION.BOTTOM,
    "left": XL_LEGEND_POSITION.LEFT,
    "right": XL_LEGEND_POSITION.RIGHT,
}

MARKER_MAP = {
    "circle": XL_MARKER_STYLE.CIRCLE,
    "rect": XL_MARKER_STYLE.SQUARE,
    "diamond": XL_MARKER_STYLE.DIAMOND,
    "triangle": XL_MARKER_STYLE.TRIANGLE,
}

LEGEND_DEFAULT_TRUE = {"bar", "line", "area", "scatter", "bubble", "candlestick", "pie", "radar"}


def _to_float(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    try:
        return float(str(val).strip())
    except (ValueError, TypeError):
        return None


def _hex_luminance(hex6):
    h = (hex6 or "FFFFFF").lstrip("#")
    if len(h) < 6:
        return 1.0
    r, g, b = int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def _is_dark_bg(bg_hex):
    return _hex_luminance(bg_hex) < 0.42


def _style_tokens(bg_hex):
    """根据当前页背景明暗，生成一整套现代极简图表色彩令牌。"""
    if _is_dark_bg(bg_hex):
        return {
            "dark": True,
            "title": "#F8FAFC",
            "text": "#E2E8F0",
            "muted": "#94A3B8",
            "axis": "#334155",
            "grid": "#1E293B",
            "sep": "#" + (bg_hex or "0F172A").lstrip("#")[:6],
            "label_on_bar": "#F8FAFC",
        }
    return {
        "dark": False,
        "title": "#0F172A",
        "text": "#334155",
        "muted": "#64748B",
        "axis": "#CBD5E1",
        "grid": "#E2E8F0",
        "sep": "#FFFFFF",
        "label_on_bar": "#1E293B",
    }


def _resolve_hex(color_spec, theme, fallback="#2563EB", parse_color_fn=None):
    if isinstance(color_spec, dict) and color_spec.get("type") == "gradient":
        stops = color_spec.get("stops") or []
        if stops:
            color_spec = stops[0].get("color")
    if isinstance(color_spec, str) and parse_color_fn is not None:
        rgb, alpha = parse_color_fn(color_spec, theme)
        if rgb:
            return "#" + rgb, alpha
    if isinstance(fallback, str) and parse_color_fn is not None:
        rgb, alpha = parse_color_fn(fallback, theme)
        if rgb:
            return "#" + rgb, alpha
    return "#2563EB", 1.0


def _theme_palette(theme, parse_color_fn):
    pal = []
    for k in ("primary", "accent", "secondary", "success", "warning", "danger"):
        c = theme.color("$" + k, required=False)
        if c:
            hx, _ = _resolve_hex(c, theme, parse_color_fn=parse_color_fn)
            if hx not in pal:
                pal.append(hx)
    for c in DEFAULT_PALETTE:
        if c not in pal:
            pal.append(c)
    return pal


def _merge_series_defaults(series_list, defaults):
    defaults = defaults or {}
    out = []
    for s in series_list:
        if not isinstance(s, dict):
            continue
        stype = (s.get("type") or "bar").lower()
        base = dict(defaults.get(stype) or {})
        merged = dict(base)
        merged.update(s)
        merged["type"] = stype
        out.append(merged)
    return out


def _extract_table(el):
    data = el.get("data") or {}
    if "cols" in data and "rows" in data:
        cols = [str(c) for c in (data.get("cols") or [])]
        rows = data.get("rows") or []
        col_idx = {c: i for i, c in enumerate(cols)}
        return cols, rows, col_idx

    cats = data.get("categories") or el.get("categories") or []
    slist = el.get("series") or data.get("series") or []
    cols = ["__cat__"]
    for idx, s in enumerate(slist):
        cols.append(str(s.get("name") or f"s{idx}"))
    n = (
        len(cats)
        if cats
        else max(
            (len(s.get("values") or s.get("data") or []) for s in slist if isinstance(s, dict)),
            default=0,
        )
    )
    rows = []
    for r in range(n):
        row = [cats[r] if r < len(cats) else str(r + 1)]
        for s in slist:
            vals = (s.get("values") if "values" in s else s.get("data")) or []
            row.append(vals[r] if r < len(vals) else None)
        rows.append(row)
    col_idx = {c: i for i, c in enumerate(cols)}
    return cols, rows, col_idx


def _col_values(rows, col_idx, col_name, data_filter=None):
    if col_name not in col_idx:
        return []
    ci = col_idx[col_name]
    f_idx = None
    f_val = None
    if isinstance(data_filter, dict) and data_filter.get("col") in col_idx:
        f_idx = col_idx[data_filter["col"]]
        f_val = data_filter.get("value")
    out = []
    for r in rows:
        if f_idx is not None and (f_idx >= len(r) or r[f_idx] != f_val):
            continue
        out.append(r[ci] if ci < len(r) else None)
    return out


def _infer_axis_type(vals):
    for v in vals:
        if v is None:
            continue
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return "value"
        if isinstance(v, str) and _to_float(v) is None:
            return "category"
    return "category"


def _is_horizontal_bar(el, series, rows, col_idx):
    y_ax = el.get("yAxis")
    x_ax = el.get("xAxis")
    if isinstance(y_ax, dict) and y_ax.get("type") == "category":
        return True
    if isinstance(x_ax, dict) and x_ax.get("type") == "category":
        return False
    enc = series[0].get("encode") or {}
    ycol = enc.get("y")
    xcol = enc.get("x")
    if ycol and xcol and ycol in col_idx and xcol in col_idx:
        yt = _infer_axis_type(_col_values(rows, col_idx, ycol))
        xt = _infer_axis_type(_col_values(rows, col_idx, xcol))
        if yt == "category" and xt == "value":
            return True
    return False


def _legend_config(el, primary_type):
    leg = el.get("legend")
    default_show = primary_type in LEGEND_DEFAULT_TRUE
    if leg is None:
        return default_show, "bottom", {}
    if isinstance(leg, bool):
        return leg, "bottom", {}
    if isinstance(leg, dict):
        return bool(leg.get("show", default_show)), (leg.get("position") or "bottom").lower(), leg
    return default_show, "bottom", {}


def _chart_font_name(el, theme):
    fam = el.get("fontFamily") or theme.defaultFont
    if isinstance(fam, dict):
        return fam.get("ea") or fam.get("latin") or "微软雅黑"
    if isinstance(fam, str) and fam.strip():
        return fam.split(",")[0].strip().strip("\"'")
    return "微软雅黑"


def _clean_chart_space_border(chart, helpers):
    """去掉 PowerPoint 默认给 chartSpace 加的灰色细框线与底色。"""
    cs = chart._chartSpace
    spPr = cs.find(qn("c:spPr"))
    if spPr is None:
        spPr = helpers["OxmlElement"]("c:spPr", ns=helpers["nsdecls"]("c", "a"))
        cs.append(spPr)
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:ln"):
        for old in spPr.findall(qn(tag)):
            spPr.remove(old)
    spPr.append(helpers["OxmlElement"]("a:noFill"))
    ln = helpers["OxmlElement"]("a:ln")
    ln.append(helpers["OxmlElement"]("a:noFill"))
    spPr.append(ln)


def _apply_native_common(chart, el, primary_type, theme, tokens, helpers):
    parse_color = helpers["parse_color"]
    font_name = _chart_font_name(el, theme)
    _clean_chart_space_border(chart, helpers)

    # Title：现代咨询风标题（12.5pt 加粗，清晰深色/浅色）
    title_cfg = el.get("title")
    if title_cfg:
        chart.has_title = True
        ttxt = title_cfg if isinstance(title_cfg, str) else title_cfg.get("text", "")
        chart.chart_title.text_frame.text = str(ttxt)
        if chart.chart_title.text_frame.paragraphs:
            p = chart.chart_title.text_frame.paragraphs[0]
            p.font.name = font_name
            p.font.bold = True
            tfs = float(title_cfg.get("fontSize", 12.5)) if isinstance(title_cfg, dict) else 12.5
            p.font.size = Pt(tfs)
            tcol = title_cfg.get("color") if isinstance(title_cfg, dict) else None
            hx, _ = _resolve_hex(tcol, theme, tokens["title"], parse_color)
            p.font.color.rgb = RGBColor.from_string(hx.lstrip("#"))
    else:
        chart.has_title = False

    # Legend：精简柔和图例（9pt，无边框）
    show_leg, pos_leg, leg_cfg = _legend_config(el, primary_type)
    chart.has_legend = bool(show_leg)
    if show_leg and chart.legend is not None:
        chart.legend.position = LEGEND_POS_MAP.get(pos_leg, XL_LEGEND_POSITION.BOTTOM)
        chart.legend.include_in_layout = False
        chart.legend.font.name = font_name
        chart.legend.font.size = Pt(float(leg_cfg.get("fontSize", 9)))
        hx, _ = _resolve_hex(leg_cfg.get("color"), theme, tokens["muted"], parse_color)
        chart.legend.font.color.rgb = RGBColor.from_string(hx.lstrip("#"))


def _style_axis_modern(axis, cfg, is_value_axis, theme, tokens, font_name, helpers):
    """默认对坐标轴做咨询极简美化：去刻度短线、隐藏值轴竖线、淡化网格线。"""
    if axis is None:
        return
    if isinstance(cfg, list):
        cfg = cfg[0] if cfg else {}
    cfg = cfg if isinstance(cfg, dict) else {}
    parse_color = helpers["parse_color"]

    if cfg.get("show") is False:
        axis.visible = False
        return

    axis.major_tick_mark = XL_TICK_MARK.NONE
    axis.minor_tick_mark = XL_TICK_MARK.NONE

    if cfg.get("min") is not None and hasattr(axis, "minimum_scale"):
        axis.minimum_scale = float(cfg["min"])
    if cfg.get("max") is not None and hasattr(axis, "maximum_scale"):
        axis.maximum_scale = float(cfg["max"])

    # 轴线：值轴默认隐藏，分类轴保留 0.75pt 浅灰底线
    ax_line = cfg.get("axisLine")
    if ax_line is False or (ax_line is None and is_value_axis):
        axis.format.line.fill.background()
    else:
        al_col = ax_line.get("color") if isinstance(ax_line, dict) else None
        hx, _ = _resolve_hex(al_col, theme, tokens["axis"], parse_color)
        axis.format.line.color.rgb = RGBColor.from_string(hx.lstrip("#"))
        axis.format.line.width = Pt(float(ax_line.get("width", 0.75)) if isinstance(ax_line, dict) else 0.75)

    # 网格线：仅值轴保留极浅 0.5pt 横向网格，分类轴默认关闭
    gl = cfg.get("gridLine")
    if gl is False or (gl is None and not is_value_axis):
        axis.has_major_gridlines = False
    else:
        axis.has_major_gridlines = True
        gl_col = gl.get("color") if isinstance(gl, dict) else None
        hx, _ = _resolve_hex(gl_col, theme, tokens["grid"], parse_color)
        axis.major_gridlines.format.line.color.rgb = RGBColor.from_string(hx.lstrip("#"))
        axis.major_gridlines.format.line.width = Pt(float(gl.get("width", 0.5)) if isinstance(gl, dict) else 0.5)

    # 刻度标签：柔和灰 9pt
    lbl = cfg.get("label")
    if lbl is False:
        axis.tick_labels.font.size = Pt(1)
    else:
        lbl_d = lbl if isinstance(lbl, dict) else {}
        axis.tick_labels.font.name = font_name
        axis.tick_labels.font.size = Pt(float(lbl_d.get("fontSize", 9)))
        hx, _ = _resolve_hex(lbl_d.get("color"), theme, tokens["muted"], parse_color)
        axis.tick_labels.font.color.rgb = RGBColor.from_string(hx.lstrip("#"))
        if lbl_d.get("numberFormat"):
            axis.tick_labels.number_format = str(lbl_d["numberFormat"])

    if cfg.get("title"):
        axis.has_title = True
        tcfg = cfg["title"]
        axis.axis_title.text_frame.text = str(tcfg if isinstance(tcfg, str) else tcfg.get("text", ""))
        if axis.axis_title.text_frame.paragraphs:
            p = axis.axis_title.text_frame.paragraphs[0]
            p.font.name = font_name
            p.font.size = Pt(9.5)
            p.font.color.rgb = RGBColor.from_string(tokens["muted"].lstrip("#"))


def _apply_data_labels(plot_or_series, dl_cfg, theme, tokens, font_name, helpers, is_pie=False):
    if not isinstance(dl_cfg, dict) or not dl_cfg.get("show"):
        return
    parse_color = helpers["parse_color"]
    plot_or_series.has_data_labels = True
    dl = plot_or_series.data_labels
    content = (dl_cfg.get("content") or "value").lower()
    if is_pie:
        dl.show_value = content == "value"
        dl.show_percentage = content == "percentage"
        dl.show_category_name = content == "category"
    else:
        dl.show_value = content == "value"
        dl.show_category_name = content == "category"
    if dl_cfg.get("numberFormat"):
        dl.number_format = str(dl_cfg["numberFormat"])
    dl.font.name = font_name
    dl.font.size = Pt(float(dl_cfg.get("fontSize", 8.5)))
    hx, _ = _resolve_hex(dl_cfg.get("color"), theme, tokens["label_on_bar"], parse_color)
    dl.font.color.rgb = RGBColor.from_string(hx.lstrip("#"))


def _render_native_chart(slide, el, series, cols, rows, col_idx, theme, ctx, tokens, helpers):
    E = helpers["E"]
    parse_color = helpers["parse_color"]
    palette = _theme_palette(theme, parse_color)
    font_name = _chart_font_name(el, theme)
    x, y, w, h = el["bounds"]
    stype = series[0]["type"]
    global_dl = el.get("dataLabels")

    # 1. PIE / DOUGHNUT
    if stype == "pie":
        s = series[0]
        enc = s.get("encode") or {}
        cat_col = enc.get("category") or cols[0]
        val_col = enc.get("value") or (cols[1] if len(cols) > 1 else cols[0])
        cats = [str(v) if v is not None else "" for v in _col_values(rows, col_idx, cat_col)]
        vals = [_to_float(v) or 0.0 for v in _col_values(rows, col_idx, val_col)]
        inner = float(s.get("innerRadius", 0) or 0)
        xl_type = XL_CHART_TYPE.DOUGHNUT if inner > 0 else XL_CHART_TYPE.PIE

        cd = CategoryChartData()
        cd.categories = cats
        cd.add_series(str(s.get("name") or val_col), vals)
        gf = slide.shapes.add_chart(xl_type, E(x), E(y), E(w), E(h), cd)
        chart = gf.chart
        _apply_native_common(chart, el, "pie", theme, tokens, helpers)

        plot = chart.plots[0]
        if inner > 0:
            hole = max(15, min(85, int(round(inner * 100))))
            dchart = plot._element
            old = dchart.find(qn("c:holeSize"))
            if old is not None:
                dchart.remove(old)
            hs = helpers["OxmlElement"]("c:holeSize", ns=helpers["nsdecls"]("c"))
            hs.set("val", str(hole))
            dchart.append(hs)

        fills = s.get("fill")
        if isinstance(fills, list) and fills:
            slice_colors = [_resolve_hex(c, theme, parse_color_fn=parse_color)[0] for c in fills]
        elif fills:
            slice_colors = [_resolve_hex(fills, theme, parse_color_fn=parse_color)[0]]
        else:
            slice_colors = palette

        sep_rgb = RGBColor.from_string(tokens["sep"].lstrip("#"))
        for idx, pt in enumerate(chart.series[0].points):
            hx = slice_colors[idx % len(slice_colors)]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = RGBColor.from_string(hx.lstrip("#"))
            pt.format.line.color.rgb = sep_rgb
            pt.format.line.width = Pt(1.5)

        _apply_data_labels(plot, s.get("dataLabels") or global_dl, theme, tokens, font_name, helpers, is_pie=True)
        dl_cfg = s.get("dataLabels") or global_dl
        if isinstance(dl_cfg, dict) and dl_cfg.get("show") and not dl_cfg.get("color"):
            dl_size = Pt(float(dl_cfg.get("fontSize", 9.5)))
            plot.data_labels.font.size = dl_size
            plot.data_labels.font.bold = True
            for idx, pt in enumerate(chart.series[0].points):
                hx = slice_colors[idx % len(slice_colors)].lstrip("#")
                r, g, b = int(hx[0:2], 16), int(hx[2:4], 16), int(hx[4:6], 16)
                luma = 0.299 * r + 0.587 * g + 0.114 * b
                pt_dl = pt.data_label
                pt_dl.font.name = font_name
                pt_dl.font.size = dl_size
                pt_dl.font.bold = True
                pt_dl.font.color.rgb = (
                    RGBColor(0xFF, 0xFF, 0xFF)
                    if luma < 145
                    else RGBColor.from_string(tokens["text"].lstrip("#"))
                )
        return gf

    # 2. SCATTER
    if stype == "scatter":
        xd = XyChartData()
        for s in series:
            enc = s.get("encode") or {}
            xcol = enc.get("x") or cols[0]
            ycol = enc.get("y") or (cols[1] if len(cols) > 1 else cols[0])
            xvs = _col_values(rows, col_idx, xcol, s.get("dataFilter"))
            yvs = _col_values(rows, col_idx, ycol, s.get("dataFilter"))
            ser = xd.add_series(str(s.get("name") or ycol))
            for xv, yv in zip(xvs, yvs):
                fx, fy = _to_float(xv), _to_float(yv)
                if fx is not None and fy is not None:
                    ser.add_data_point(fx, fy)
        gf = slide.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER, E(x), E(y), E(w), E(h), xd)
        chart = gf.chart
        _apply_native_common(chart, el, "scatter", theme, tokens, helpers)
        sep_rgb = RGBColor.from_string(tokens["sep"].lstrip("#"))
        for idx, (s, cser) in enumerate(zip(series, chart.series)):
            mk = s.get("marker") if isinstance(s.get("marker"), dict) else {}
            hx, _ = _resolve_hex(mk.get("fill") or s.get("fill"), theme, palette[idx % len(palette)], parse_color)
            cser.marker.style = MARKER_MAP.get((mk.get("shape") or "circle").lower(), XL_MARKER_STYLE.CIRCLE)
            cser.marker.size = max(5, min(48, int(round(float(mk.get("size", 8))))))
            cser.marker.format.fill.solid()
            cser.marker.format.fill.fore_color.rgb = RGBColor.from_string(hx.lstrip("#"))
            cser.marker.format.line.color.rgb = sep_rgb
            cser.marker.format.line.width = Pt(1.0)
            _apply_data_labels(cser, s.get("dataLabels") or global_dl, theme, tokens, font_name, helpers)
        _style_axis_modern(chart.category_axis, el.get("xAxis"), False, theme, tokens, font_name, helpers)
        _style_axis_modern(chart.value_axis, el.get("yAxis"), True, theme, tokens, font_name, helpers)
        return gf

    # 3. BUBBLE
    if stype == "bubble":
        bd = BubbleChartData()
        for s in series:
            enc = s.get("encode") or {}
            xcol = enc.get("x") or cols[0]
            ycol = enc.get("y") or cols[1]
            scol = enc.get("size") or cols[2]
            xvs = _col_values(rows, col_idx, xcol, s.get("dataFilter"))
            yvs = _col_values(rows, col_idx, ycol, s.get("dataFilter"))
            svs = _col_values(rows, col_idx, scol, s.get("dataFilter"))
            ser = bd.add_series(str(s.get("name") or ycol))
            for xv, yv, sv in zip(xvs, yvs, svs):
                fx, fy, fs = _to_float(xv), _to_float(yv), _to_float(sv)
                if fx is not None and fy is not None and fs is not None:
                    ser.add_data_point(fx, fy, max(0.0, fs))
        gf = slide.shapes.add_chart(XL_CHART_TYPE.BUBBLE, E(x), E(y), E(w), E(h), bd)
        chart = gf.chart
        _apply_native_common(chart, el, "bubble", theme, tokens, helpers)
        sep_rgb = RGBColor.from_string(tokens["sep"].lstrip("#"))
        for idx, (s, cser) in enumerate(zip(series, chart.series)):
            hx, _ = _resolve_hex(s.get("fill"), theme, palette[idx % len(palette)], parse_color)
            cser.format.fill.solid()
            cser.format.fill.fore_color.rgb = RGBColor.from_string(hx.lstrip("#"))
            cser.format.line.color.rgb = sep_rgb
            cser.format.line.width = Pt(1.0)
            _apply_data_labels(cser, s.get("dataLabels") or global_dl, theme, tokens, font_name, helpers)
        _style_axis_modern(chart.category_axis, el.get("xAxis"), False, theme, tokens, font_name, helpers)
        _style_axis_modern(chart.value_axis, el.get("yAxis"), True, theme, tokens, font_name, helpers)
        return gf

    # 4. BAR / LINE / AREA / RADAR
    horiz = stype == "bar" and _is_horizontal_bar(el, series, rows, col_idx)
    enc0 = series[0].get("encode") or {}
    if stype == "radar":
        cat_col = enc0.get("category") or cols[0]
    elif horiz:
        cat_col = enc0.get("y") or cols[0]
    else:
        cat_col = enc0.get("x") or cols[0]

    cats = [str(v) if v is not None else "" for v in _col_values(rows, col_idx, cat_col)]
    cd = CategoryChartData()
    cd.categories = cats

    for idx, s in enumerate(series):
        enc = s.get("encode") or {}
        if horiz:
            val_col = enc.get("x") or (cols[idx + 1] if idx + 1 < len(cols) else cols[-1])
        else:
            val_col = enc.get("y") or (cols[idx + 1] if idx + 1 < len(cols) else cols[-1])
        raw_vals = _col_values(rows, col_idx, val_col)
        cd.add_series(str(s.get("name") or val_col), [_to_float(v) for v in raw_vals])

    stack_mode = None
    for s in series:
        if s.get("stack"):
            stack_mode = str(s["stack"]).lower()
            break

    if stype == "bar":
        if horiz:
            xl_type = (
                XL_CHART_TYPE.BAR_STACKED_100
                if stack_mode == "percent"
                else XL_CHART_TYPE.BAR_STACKED
                if stack_mode == "value"
                else XL_CHART_TYPE.BAR_CLUSTERED
            )
        else:
            xl_type = (
                XL_CHART_TYPE.COLUMN_STACKED_100
                if stack_mode == "percent"
                else XL_CHART_TYPE.COLUMN_STACKED
                if stack_mode == "value"
                else XL_CHART_TYPE.COLUMN_CLUSTERED
            )
    elif stype == "line":
        any_marker = any(s.get("marker") not in (False, None) for s in series)
        xl_type = XL_CHART_TYPE.LINE_MARKERS if any_marker else XL_CHART_TYPE.LINE
    elif stype == "area":
        xl_type = (
            XL_CHART_TYPE.AREA_STACKED_100
            if stack_mode == "percent"
            else XL_CHART_TYPE.AREA_STACKED
            if stack_mode == "value"
            else XL_CHART_TYPE.AREA
        )
    elif stype == "radar":
        xl_type = XL_CHART_TYPE.RADAR_FILLED
    else:
        xl_type = XL_CHART_TYPE.COLUMN_CLUSTERED

    gf = slide.shapes.add_chart(xl_type, E(x), E(y), E(w), E(h), cd)
    chart = gf.chart
    _apply_native_common(chart, el, stype, theme, tokens, helpers)

    plot = chart.plots[0]
    if stype == "bar":
        plot.gap_width = 95
        if len(series) > 1 and not stack_mode:
            plot.overlap = -18

    for idx, (s, cser) in enumerate(zip(series, chart.series)):
        default_hx = palette[idx % len(palette)]
        if stype == "bar":
            hx, _ = _resolve_hex(s.get("fill"), theme, default_hx, parse_color)
            cser.format.fill.solid()
            cser.format.fill.fore_color.rgb = RGBColor.from_string(hx.lstrip("#"))
            cser.format.line.fill.background()
        elif stype == "line":
            hx, _ = _resolve_hex(s.get("lineColor") or s.get("fill"), theme, default_hx, parse_color)
            cser.format.line.color.rgb = RGBColor.from_string(hx.lstrip("#"))
            cser.format.line.width = Pt(float(s.get("width", 2.25)))
            cser.smooth = bool(s.get("smooth", False))
            if s.get("marker") is False:
                cser.marker.style = XL_MARKER_STYLE.NONE
        elif stype in ("area", "radar"):
            hx_area, _ = _resolve_hex(
                s.get("areaColor") or s.get("lineColor") or s.get("fill"), theme, default_hx, parse_color
            )
            cser.format.fill.solid()
            cser.format.fill.fore_color.rgb = RGBColor.from_string(hx_area.lstrip("#"))
            hx_ln, _ = _resolve_hex(s.get("lineColor") or hx_area, theme, default_hx, parse_color)
            cser.format.line.color.rgb = RGBColor.from_string(hx_ln.lstrip("#"))
            cser.format.line.width = Pt(float(s.get("width", 1.75)))
        _apply_data_labels(cser, s.get("dataLabels") or global_dl, theme, tokens, font_name, helpers)

    if stype == "radar":
        spoke = el.get("spokeAxis")
        _style_axis_modern(chart.category_axis, {}, False, theme, tokens, font_name, helpers)
        _style_axis_modern(
            chart.value_axis, spoke if isinstance(spoke, dict) else {}, True, theme, tokens, font_name, helpers
        )
    else:
        if horiz:
            _style_axis_modern(chart.category_axis, el.get("yAxis"), False, theme, tokens, font_name, helpers)
            _style_axis_modern(chart.value_axis, el.get("xAxis"), True, theme, tokens, font_name, helpers)
        else:
            _style_axis_modern(chart.category_axis, el.get("xAxis"), False, theme, tokens, font_name, helpers)
            _style_axis_modern(chart.value_axis, el.get("yAxis"), True, theme, tokens, font_name, helpers)

    return gf


# ---------------------------------------------------------------- Matplotlib 现代极简高清渲染


_MPL_LOADED_FONTS: set[str] = set()


def _setup_mpl_fonts(helpers):
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import font_manager

    rm_path, rm_name, _, _ = helpers["detect_fonts"]()
    if rm_path and rm_path not in _MPL_LOADED_FONTS:
        with contextlib.suppress(Exception):
            font_manager.fontManager.addfont(rm_path)
            _MPL_LOADED_FONTS.add(rm_path)
    if rm_name:
        plt.rcParams["font.sans-serif"] = [rm_name, "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    return plt


def _apply_mpl_minimal_axes(ax, tokens, show_y_grid=True):
    """咨询级极简坐标轴：去上/右/左黑框，仅留浅灰底线与极淡横向虚线网格。"""
    for sp in ("top", "right", "left"):
        ax.spines[sp].set_visible(False)
    ax.spines["bottom"].set_color(tokens["axis"])
    ax.spines["bottom"].set_linewidth(0.9)
    ax.tick_params(axis="both", length=0, pad=6, colors=tokens["muted"], labelsize=8.5)
    if show_y_grid:
        ax.set_axisbelow(True)
        ax.grid(axis="y", color=tokens["grid"], linestyle="--", linewidth=0.65, alpha=0.85)
    else:
        ax.grid(False)


def _hsl_darken(hex_color, steps):
    h = hex_color.lstrip("#")
    r, g, b = int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0
    hh, ll, ss = colorsys.rgb_to_hls(r, g, b)
    ll = max(0.12, ll - 0.10 * steps)
    nr, ng, nb = colorsys.hls_to_rgb(hh, ll, ss)
    return f"#{int(nr * 255):02X}{int(ng * 255):02X}{int(nb * 255):02X}"


def _squarify_rects(items, x, y, w, h):
    items = [(lbl, val, col) for lbl, val, col in items if val > 0]
    if not items or w <= 0 or h <= 0:
        return []
    if len(items) == 1:
        return [(x, y, w, h, items[0][0], items[0][1], items[0][2])]
    total = sum(v for _, v, _ in items)
    acc = 0.0
    split = 1
    for i, (_, v, _) in enumerate(items[:-1], 1):
        acc += v
        split = i
        if acc >= total / 2.0:
            break
    left = items[:split]
    right = items[split:]
    ratio = sum(v for _, v, _ in left) / total
    if w >= h:
        return _squarify_rects(left, x, y, w * ratio, h) + _squarify_rects(
            right, x + w * ratio, y, w * (1.0 - ratio), h
        )
    return _squarify_rects(left, x, y + h * (1.0 - ratio), w, h * ratio) + _squarify_rects(
        right, x, y, w, h * (1.0 - ratio)
    )


def _render_matplotlib_chart(slide, el, series, cols, rows, col_idx, theme, ctx, tokens, helpers):
    plt = _setup_mpl_fonts(helpers)
    import matplotlib.patches as mpatches
    from matplotlib.colors import LinearSegmentedColormap

    parse_color = helpers["parse_color"]
    palette = _theme_palette(theme, parse_color)
    x, y, w, h = el["bounds"]
    dpi = 200
    fig, ax = plt.subplots(figsize=(max(2.2, w / 72.0), max(1.6, h / 72.0)), dpi=dpi)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)

    title_cfg = el.get("title")
    if title_cfg:
        ttxt = title_cfg if isinstance(title_cfg, str) else title_cfg.get("text", "")
        tfs = float(title_cfg.get("fontSize", 11.5)) if isinstance(title_cfg, dict) else 11.5
        tcol = _resolve_hex(
            title_cfg.get("color") if isinstance(title_cfg, dict) else None, theme, tokens["title"], parse_color
        )[0]
        ax.set_title(str(ttxt), fontsize=tfs, color=tcol, pad=12, fontweight="bold", loc="left")

    types = {s["type"] for s in series}
    s0 = series[0]

    # A. WATERFALL（咨询报告级瀑布图：含水平虚线连接 + 符号标注）
    if types == {"waterfall"}:
        _apply_mpl_minimal_axes(ax, tokens, show_y_grid=True)
        enc = s0.get("encode") or {}
        xs = [str(v) for v in _col_values(rows, col_idx, enc["x"])]
        ys = [_to_float(v) or 0.0 for v in _col_values(rows, col_idx, enc["y"])]
        tot_col = enc.get("isTotal")
        tots = _col_values(rows, col_idx, tot_col) if tot_col else [False] * len(ys)

        c_tot = _resolve_hex((s0.get("totalBars") or {}).get("fill"), theme, "#1E3A8A", parse_color)[0]
        c_inc = _resolve_hex((s0.get("increaseBars") or {}).get("fill"), theme, "#10B981", parse_color)[0]
        c_dec = _resolve_hex((s0.get("decreaseBars") or {}).get("fill"), theme, "#EF4444", parse_color)[0]

        bottoms, heights, colors, tops = [], [], [], []
        running = 0.0
        for val, is_t in zip(ys, tots):
            if is_t is True:
                bottoms.append(0.0)
                heights.append(val)
                colors.append(c_tot)
                running = val
                tops.append(val)
            else:
                if val >= 0:
                    bottoms.append(running)
                    heights.append(val)
                    colors.append(c_inc)
                else:
                    bottoms.append(running + val)
                    heights.append(abs(val))
                    colors.append(c_dec)
                running += val
                tops.append(running)

        bw = 0.54
        bars = ax.bar(range(len(xs)), heights, bottom=bottoms, color=colors, width=bw, edgecolor="none", zorder=3)
        # 柱间水平桥接虚线
        for i in range(len(xs) - 1):
            ax.plot(
                [i + bw / 2.0, i + 1 - bw / 2.0],
                [tops[i], tops[i]],
                color=tokens["axis"],
                linestyle=":",
                linewidth=0.9,
                zorder=2,
            )

        ax.set_xticks(range(len(xs)))
        ax.set_xticklabels(xs, fontsize=8.5, color=tokens["text"])
        ymax = max((b + hh for b, hh in zip(bottoms, heights)), default=1.0)
        ax.set_ylim(0, ymax * 1.16)
        if (s0.get("dataLabels") or el.get("dataLabels") or {}).get("show"):
            for b, val, is_t in zip(bars, ys, tots):
                lbl = (f"{val:g}") if is_t is True else (f"{val:+g}")
                ax.text(
                    b.get_x() + b.get_width() / 2.0,
                    b.get_y() + b.get_height() + ymax * 0.025,
                    lbl,
                    ha="center",
                    va="bottom",
                    fontsize=8.5,
                    fontweight="bold",
                    color=tokens["text"],
                )

    # B. HEATMAP（留白分隔单元格 + 自动明暗对比字色 + 无框色条）
    elif types == {"heatmap"}:
        import numpy as np

        enc = s0.get("encode") or {}
        xvals = _col_values(rows, col_idx, enc["x"])
        yvals = _col_values(rows, col_idx, enc["y"])
        vvals = _col_values(rows, col_idx, enc["value"])
        ux = list(dict.fromkeys(str(v) for v in xvals))
        uy = list(dict.fromkeys(str(v) for v in yvals))
        mat = np.full((len(uy), len(ux)), np.nan)
        for xv, yv, vv in zip(xvals, yvals, vvals):
            fv = _to_float(vv)
            if fv is not None:
                mat[uy.index(str(yv)), ux.index(str(xv))] = fv
        scheme = s0.get("colorScheme") or ["#F1F5F9", "#2563EB"]
        cmap_cols = [_resolve_hex(c, theme, parse_color_fn=parse_color)[0] for c in scheme]
        cmap = LinearSegmentedColormap.from_list("pptd_hm", cmap_cols)
        dom = (s0.get("colorScale") or {}).get("domain")
        vmin, vmax = (dom[0], dom[1]) if dom and len(dom) == 2 else (float(np.nanmin(mat)), float(np.nanmax(mat)))
        im = ax.imshow(mat, cmap=cmap, aspect="auto", vmin=vmin, vmax=vmax)
        for sp in ax.spines.values():
            sp.set_visible(False)
        ax.set_xticks(range(len(ux)))
        ax.set_xticklabels(ux, fontsize=8.5, color=tokens["text"])
        ax.set_yticks(range(len(uy)))
        ax.set_yticklabels(uy, fontsize=8.5, color=tokens["text"])
        ax.set_xticks(np.arange(-0.5, len(ux), 1), minor=True)
        ax.set_yticks(np.arange(-0.5, len(uy), 1), minor=True)
        ax.grid(which="minor", color=tokens["sep"], linestyle="-", linewidth=2.2)
        ax.tick_params(which="both", length=0, pad=6)
        if s0.get("colorbar") is not False:
            cbar = fig.colorbar(im, ax=ax, fraction=0.042, pad=0.04)
            cbar.outline.set_visible(False)
            cbar.ax.tick_params(length=0, labelsize=8, colors=tokens["muted"])
        if (s0.get("dataLabels") or el.get("dataLabels") or {}).get("show"):
            mid = (vmin + vmax) / 2.0
            for r in range(len(uy)):
                for c in range(len(ux)):
                    if not math.isnan(mat[r, c]):
                        tc = "#FFFFFF" if mat[r, c] > mid else "#0F172A"
                        ax.text(
                            c, r, f"{mat[r, c]:g}", ha="center", va="center", fontsize=8.5, fontweight="bold", color=tc
                        )

    # C. TREEMAP（宽白缝隙 + 清晰层级文字）
    elif types == {"treemap"}:
        enc = s0.get("encode") or {}
        cats = _col_values(rows, col_idx, enc["category"])
        vals = [_to_float(v) or 0.0 for v in _col_values(rows, col_idx, enc["value"])]
        pcol = enc.get("parent")
        pars = _col_values(rows, col_idx, pcol) if pcol else [None] * len(cats)
        children = {}
        for c, v, p in zip(cats, vals, pars):
            children.setdefault(p, []).append((str(c), v))
        fills = s0.get("fill")
        base_cols = (
            [_resolve_hex(c[0] if isinstance(c, list) else c, theme, parse_color_fn=parse_color)[0] for c in fills]
            if isinstance(fills, list) and fills
            else ([_resolve_hex(fills, theme, parse_color_fn=parse_color)[0]] if fills else palette)
        )
        leaf_items = []
        root_color = {}
        roots = [n for n, _ in children.get(None, [])]
        for idx, rn in enumerate(roots):
            root_color[rn] = base_cols[idx % len(base_cols)]
        for idx, (c, v, p) in enumerate(zip(cats, vals, pars)):
            name = str(c)
            if name in children and children[name]:
                continue
            col = root_color.get(str(p), root_color.get(name, base_cols[idx % len(base_cols)]))
            if p is not None:
                col = _hsl_darken(col, 1)
            leaf_items.append((name, v, col))
        rects = _squarify_rects(leaf_items, 0.0, 0.0, 100.0, 100.0)
        for rx, ry, rw, rh, label, val, col in rects:
            pad_g = 0.8
            ax.add_patch(
                mpatches.FancyBboxPatch(
                    (rx + pad_g, ry + pad_g),
                    max(0.5, rw - pad_g * 2),
                    max(0.5, rh - pad_g * 2),
                    boxstyle="round,pad=0,rounding_size=1.8",
                    facecolor=col,
                    edgecolor="none",
                )
            )
            tc = "#FFFFFF" if _hex_luminance(col) < 0.6 else "#0F172A"
            ax.text(
                rx + rw / 2.0,
                ry + rh / 2.0,
                f"{label}\n{val:g}",
                ha="center",
                va="center",
                color=tc,
                fontsize=9,
                fontweight="bold",
            )
        ax.set_xlim(0, 100)
        ax.set_ylim(0, 100)
        ax.axis("off")

    # D. SUNBURST
    elif types == {"sunburst"}:
        enc = s0.get("encode") or {}
        cats = _col_values(rows, col_idx, enc["category"])
        vals = [_to_float(v) or 0.0 for v in _col_values(rows, col_idx, enc["value"])]
        pcol = enc.get("parent")
        pars = _col_values(rows, col_idx, pcol) if pcol else [None] * len(cats)
        fills = s0.get("fill")
        base_cols = (
            [_resolve_hex(c, theme, parse_color_fn=parse_color)[0] for c in fills]
            if isinstance(fills, list) and fills
            else palette
        )
        roots = [(str(c), v) for c, v, p in zip(cats, vals, pars) if p in (None, "")]
        kids = [(str(c), v, str(p)) for c, v, p in zip(cats, vals, pars) if p not in (None, "")]
        if roots:
            ax.pie(
                [v for _, v in roots],
                labels=[n for n, _ in roots] if not kids else None,
                radius=0.64 if kids else 0.96,
                colors=[base_cols[i % len(base_cols)] for i in range(len(roots))],
                wedgeprops={"width": 0.34 if kids else 0.50, "edgecolor": tokens["sep"], "linewidth": 2.0},
                textprops={"fontsize": 8.5, "color": tokens["text"]},
                startangle=90,
                counterclock=False,
            )
        if kids:
            root_idx = {n: i for i, (n, _) in enumerate(roots)}
            ax.pie(
                [v for _, v, _ in kids],
                labels=[n for n, _, _ in kids],
                radius=0.98,
                colors=[
                    _hsl_darken(base_cols[root_idx.get(p, i) % len(base_cols)], 1) for i, (_, _, p) in enumerate(kids)
                ],
                wedgeprops={"width": 0.30, "edgecolor": tokens["sep"], "linewidth": 2.0},
                textprops={"fontsize": 8.5, "color": tokens["text"]},
                startangle=90,
                counterclock=False,
            )
        ax.set_aspect("equal")

    # E. SANKEY（纤细圆角节点条 + 柔和贝塞尔流带）
    elif types == {"sankey"}:
        from matplotlib.path import Path as MplPath

        enc = s0.get("encode") or {}
        srcs = [str(v) for v in _col_values(rows, col_idx, enc["source"])]
        tgts = [str(v) for v in _col_values(rows, col_idx, enc["target"])]
        flws = [_to_float(v) or 0.0 for v in _col_values(rows, col_idx, enc["flow"])]
        nodes = list(dict.fromkeys(srcs + tgts))
        indeg = {n: 0 for n in nodes}
        adj = {n: [] for n in nodes}
        for u, v, f in zip(srcs, tgts, flws):
            adj[u].append((v, f))
            indeg[v] = indeg.get(v, 0) + 1
        layer = {n: 0 for n in nodes}
        q = [n for n in nodes if indeg[n] == 0] or [nodes[0]]
        visited = set()
        while q:
            u = q.pop(0)
            if u in visited:
                continue
            visited.add(u)
            for v, _ in adj[u]:
                layer[v] = max(layer[v], layer[u] + 1)
                q.append(v)
        max_l = max(layer.values()) if layer else 0
        by_layer = {}
        for n in nodes:
            by_layer.setdefault(layer[n], []).append(n)
        node_val = {}
        for n in nodes:
            out_s = sum(f for u, f in zip(srcs, flws) if u == n)
            in_s = sum(f for v, f in zip(tgts, flws) if v == n)
            node_val[n] = max(out_s, in_s, 1.0)
        fills = s0.get("fill")
        node_colors = {}
        for idx, n in enumerate(nodes):
            if isinstance(fills, dict) and n in fills:
                node_colors[n] = _resolve_hex(fills[n], theme, palette[idx % len(palette)], parse_color)[0]
            elif isinstance(fills, list) and fills:
                node_colors[n] = _resolve_hex(fills[idx % len(fills)], theme, palette[idx % len(palette)], parse_color)[
                    0
                ]
            else:
                node_colors[n] = palette[idx % len(palette)]

        pos = {}
        nw = 0.032
        for l_idx, l_nodes in by_layer.items():
            lx = (l_idx / float(max(1, max_l))) * (1.0 - nw)
            tot = sum(node_val[n] for n in l_nodes)
            gap = 0.055
            avail = max(0.2, 1.0 - gap * (len(l_nodes) - 1))
            cy = 1.0
            for n in l_nodes:
                nh = avail * (node_val[n] / tot)
                pos[n] = (lx, cy - nh, nh)
                ax.add_patch(
                    mpatches.FancyBboxPatch(
                        (lx, cy - nh),
                        nw,
                        nh,
                        boxstyle="round,pad=0,rounding_size=0.008",
                        facecolor=node_colors[n],
                        edgecolor="none",
                        zorder=4,
                    )
                )
                ha = "left" if l_idx < max_l else "right"
                tx = lx + nw + 0.015 if l_idx < max_l else lx - 0.015
                ax.text(
                    tx,
                    cy - nh / 2.0,
                    f"{n}  {node_val[n]:g}",
                    va="center",
                    ha=ha,
                    fontsize=8.5,
                    fontweight="bold",
                    color=tokens["text"],
                    zorder=5,
                )
                cy -= nh + gap
        out_off = {n: 0.0 for n in nodes}
        in_off = {n: 0.0 for n in nodes}
        for u, v, f in zip(srcs, tgts, flws):
            ux, uy, uh = pos[u]
            vx, vy, vh = pos[v]
            hu = uh * (f / node_val[u])
            hv = vh * (f / node_val[v])
            y0_top = uy + uh - out_off[u]
            y0_bot = y0_top - hu
            out_off[u] += hu
            y1_top = vy + vh - in_off[v]
            y1_bot = y1_top - hv
            in_off[v] += hv
            x0, x1 = ux + nw, vx
            xm = (x0 + x1) / 2.0
            verts = [
                (x0, y0_top),
                (xm, y0_top),
                (xm, y1_top),
                (x1, y1_top),
                (x1, y1_bot),
                (xm, y1_bot),
                (xm, y0_bot),
                (x0, y0_bot),
                (x0, y0_top),
            ]
            codes = [
                MplPath.MOVETO,
                MplPath.CURVE4,
                MplPath.CURVE4,
                MplPath.CURVE4,
                MplPath.LINETO,
                MplPath.CURVE4,
                MplPath.CURVE4,
                MplPath.CURVE4,
                MplPath.CLOSEPOLY,
            ]
            ax.add_patch(
                mpatches.PathPatch(
                    MplPath(verts, codes), facecolor=node_colors[u], edgecolor="none", alpha=0.30, zorder=2
                )
            )
        ax.set_xlim(-0.02, 1.06)
        ax.set_ylim(-0.02, 1.02)
        ax.axis("off")

    # F. STREAM AREA
    elif types == {"area"} and any(s.get("stack") == "stream" for s in series):
        _apply_mpl_minimal_axes(ax, tokens, show_y_grid=True)
        enc0 = s0.get("encode") or {}
        xs = [str(v) for v in _col_values(rows, col_idx, enc0["x"])]
        ys_mat, labels, cols_hex = [], [], []
        for idx, s in enumerate(series):
            enc = s.get("encode") or {}
            ys_mat.append([_to_float(v) or 0.0 for v in _col_values(rows, col_idx, enc["y"])])
            labels.append(str(s.get("name") or enc["y"]))
            cols_hex.append(
                _resolve_hex(s.get("areaColor") or s.get("lineColor"), theme, palette[idx % len(palette)], parse_color)[
                    0
                ]
            )
        ax.stackplot(range(len(xs)), *ys_mat, labels=labels, colors=cols_hex, baseline="wiggle", alpha=0.82)
        ax.set_xticks(range(len(xs)))
        ax.set_xticklabels(xs, fontsize=8.5, color=tokens["text"])
        ax.legend(
            loc="upper center",
            bbox_to_anchor=(0.5, -0.14),
            ncol=len(labels),
            frameon=False,
            fontsize=8.5,
            labelcolor=tokens["muted"],
        )

    # G. COMBO / CANDLESTICK / DUAL-AXIS
    else:
        import numpy as np

        _apply_mpl_minimal_axes(ax, tokens, show_y_grid=True)
        enc0 = s0.get("encode") or {}
        xcol = enc0.get("x") or cols[0]
        xs = [str(v) for v in _col_values(rows, col_idx, xcol)]
        xidx = np.arange(len(xs))
        ax2 = None
        has_dual = any(int(s.get("yAxisIndex", 0) or 0) > 0 for s in series)
        if has_dual:
            ax2 = ax.twinx()
            for sp in ("top", "left", "bottom", "right"):
                ax2.spines[sp].set_visible(False)
            ax2.tick_params(axis="y", length=0, pad=6, colors=tokens["muted"], labelsize=8.5)

        bar_series = [s for s in series if s["type"] == "bar"]
        n_bars = max(1, len(bar_series))
        bar_i = 0

        for idx, s in enumerate(series):
            target_ax = ax2 if (ax2 is not None and int(s.get("yAxisIndex", 0) or 0) > 0) else ax
            st = s["type"]
            enc = s.get("encode") or {}
            default_hx = palette[idx % len(palette)]
            if st == "candlestick":
                opens = [_to_float(v) for v in _col_values(rows, col_idx, enc["open"])] if "open" in enc else None
                highs = [_to_float(v) for v in _col_values(rows, col_idx, enc["high"])]
                lows = [_to_float(v) for v in _col_values(rows, col_idx, enc["low"])]
                closes = [_to_float(v) for v in _col_values(rows, col_idx, enc["close"])]
                c_up = _resolve_hex((s.get("upBars") or {}).get("fill"), theme, "#E11D48", parse_color)[0]
                c_dn = _resolve_hex((s.get("downBars") or {}).get("fill"), theme, "#0D9488", parse_color)[0]
                for i in range(len(xs)):
                    hi, lo, cl = highs[i], lows[i], closes[i]
                    if hi is None or lo is None or cl is None:
                        continue
                    op = opens[i] if opens else cl
                    col = c_up if (op is not None and cl > op) else c_dn
                    target_ax.vlines(i, lo, hi, color=col, linewidth=1.3, zorder=3)
                    if opens and op is not None:
                        b0 = min(op, cl)
                        bh = max(abs(cl - op), (hi - lo) * 0.02)
                        target_ax.add_patch(
                            mpatches.Rectangle((i - 0.24, b0), 0.48, bh, facecolor=col, edgecolor=col, zorder=4)
                        )
            elif st == "bar":
                vals = [_to_float(v) or 0.0 for v in _col_values(rows, col_idx, enc["y"])]
                hx = _resolve_hex(s.get("fill"), theme, default_hx, parse_color)[0]
                bw = float(el.get("barWidth", 0.52)) / n_bars
                offset = (bar_i - (n_bars - 1) / 2.0) * bw
                bar_i += 1
                target_ax.bar(
                    xidx + offset,
                    vals,
                    width=bw * 0.90,
                    color=hx,
                    edgecolor="none",
                    zorder=3,
                    label=str(s.get("name") or enc["y"]),
                )
            elif st == "line":
                vals = [_to_float(v) for v in _col_values(rows, col_idx, enc["y"])]
                hx = _resolve_hex(s.get("lineColor") or s.get("fill"), theme, default_hx, parse_color)[0]
                ls = {"dash": "--", "dot": ":"}.get(s.get("lineStyle"), "-")
                mk = None if s.get("marker") is False else "o"
                target_ax.plot(
                    xidx,
                    vals,
                    color=hx,
                    linewidth=float(s.get("width", 2.2)),
                    linestyle=ls,
                    marker=mk,
                    markersize=5,
                    markerfacecolor=tokens["sep"],
                    markeredgewidth=2.0,
                    markeredgecolor=hx,
                    zorder=5,
                    label=str(s.get("name") or enc["y"]),
                )
                if target_ax is ax2:
                    ax2.tick_params(axis="y", colors=hx)
            elif st == "area":
                vals = [_to_float(v) or 0.0 for v in _col_values(rows, col_idx, enc["y"])]
                hx = _resolve_hex(s.get("areaColor") or s.get("lineColor"), theme, default_hx, parse_color)[0]
                target_ax.fill_between(xidx, vals, color=hx, alpha=0.25, zorder=2)
                target_ax.plot(xidx, vals, color=hx, linewidth=1.8, zorder=4, label=str(s.get("name") or enc["y"]))

        ax.set_xticks(xidx)
        ax.set_xticklabels(xs, fontsize=8.5, color=tokens["text"])
        h1, l1 = ax.get_legend_handles_labels()
        h2, l2 = ax2.get_legend_handles_labels() if ax2 is not None else ([], [])
        if l1 or l2:
            ax.legend(
                h1 + h2,
                l1 + l2,
                loc="upper center",
                bbox_to_anchor=(0.5, -0.14),
                ncol=max(1, len(l1 + l2)),
                frameon=False,
                fontsize=8.5,
                labelcolor=tokens["muted"],
            )

    fig.tight_layout(pad=1.0)
    out_png = ctx.next_formula_path("chart_" + str(el.get("elementId") or "c"))
    fig.savefig(out_png, transparent=True, dpi=dpi, bbox_inches="tight", pad_inches=0.06)
    plt.close(fig)

    E = helpers["E"]
    pic = slide.shapes.add_picture(out_png, E(x), E(y), E(w), E(h))
    if el.get("elementId"):
        pic.name = str(el["elementId"])
    return pic


def add_chart(slide, el, theme, ctx, helpers, bg_hex="FFFFFF"):
    cols, rows, col_idx = _extract_table(el)
    raw_series = el.get("series") or (el.get("data") or {}).get("series") or []
    if not raw_series:
        ctx.warn("chart {} has empty series; skipped".format(el.get("elementId")))
        return None
    series = _merge_series_defaults(raw_series, el.get("seriesDefaults"))
    types = {s["type"] for s in series}
    has_dual_axis = any(int(s.get("yAxisIndex", 0) or 0) > 0 or int(s.get("xAxisIndex", 0) or 0) > 0 for s in series)
    is_stream = types == {"area"} and any(s.get("stack") == "stream" for s in series)
    native_types = {"bar", "line", "area", "pie", "radar", "scatter", "bubble"}
    tokens = _style_tokens(bg_hex)

    if len(types) == 1 and next(iter(types)) in native_types and not has_dual_axis and not is_stream:
        gf = _render_native_chart(slide, el, series, cols, rows, col_idx, theme, ctx, tokens, helpers)
    else:
        gf = _render_matplotlib_chart(slide, el, series, cols, rows, col_idx, theme, ctx, tokens, helpers)

    if gf is not None and el.get("elementId"):
        gf.name = str(el["elementId"])
    return gf

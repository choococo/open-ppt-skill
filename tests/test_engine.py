import base64
import io
import re
import sys
import zipfile
from pathlib import Path

import pytest
import yaml
from lxml import etree
from PIL import Image
from pptx import Presentation

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "src" / "openppt" / "engine"))
import ppd2pptx  # noqa: E402
import pptx2pptd  # noqa: E402
import validate_pptd  # noqa: E402

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


def _make_png(path: Path, size=(200, 100), color=(40, 120, 220)):
    path.parent.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", size, color).save(path, format="PNG")


def _png_data_uri(size=(40, 40), color=(200, 50, 50)):
    buf = io.BytesIO()
    Image.new("RGB", size, color).save(buf, format="PNG")
    return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode("ascii")


def _verify_zip_and_transitions(pptx_path: Path, expected_slides: int, expect_fade: bool = True):
    with zipfile.ZipFile(pptx_path) as zf:
        assert zf.testzip() is None
        slides = sorted(n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n))
        assert len(slides) == expected_slides
        for s in slides:
            root = etree.fromstring(zf.read(s))
            children = [etree.QName(c).localname for c in root]
            if expect_fade:
                assert "transition" in children
                t_idx = children.index("transition")
                assert children.index("cSld") < t_idx
                if "clrMapOvr" in children:
                    assert children.index("clrMapOvr") < t_idx
                for after in ("timing", "extLst"):
                    if after in children:
                        assert t_idx < children.index(after)
                assert root.find(f"{{{P_NS}}}transition/{{{P_NS}}}fade") is not None
            else:
                assert "transition" not in children


def test_color_parsing_and_alpha():
    theme = ppd2pptx.Theme({"theme": {"colors": {"primary": "#7227C8", "w85": "#FFFFFFD9"}}})
    assert ppd2pptx.parse_color("$primary", theme) == ("7227C8", 1.0)
    rgb, alpha = ppd2pptx.parse_color("$w85", theme)
    assert rgb == "FFFFFF"
    assert abs(alpha - (0xD9 / 255.0)) < 1e-4
    rgb2, alpha2 = ppd2pptx.parse_color("rgba(16, 32, 48, 0.5)", theme)
    assert rgb2 == "102030"
    assert abs(alpha2 - 0.5) < 1e-4


def test_full_v2_features_text_table_svg_arc_icons_notes(tmp_path: Path):
    deck = tmp_path / "deck"
    (deck / "pages").mkdir(parents=True)
    _make_png(deck / "media" / "bg.png", (320, 180), (20, 30, 50))
    _make_png(deck / "media" / "photo.png", (300, 150), (180, 90, 40))

    manifest = {
        "version": "v2",
        "title": "Feature Matrix",
        "size": [960, 540],
        "theme": {
            "colors": {
                "primary": "#2563EB",
                "accent": "#F59E0B",
                "text": "#1F2937",
                "muted": "#FFFFFF99",
            },
            "textStyles": {"heading": {"fontSize": 32, "color": "$primary", "bold": True, "fontFamily": "微软雅黑"}},
            "tableStyles": {
                "default": {
                    "cellStyle": {"fontSize": 11, "color": "$text"},
                    "firstRowStyle": {"fill": {"type": "solid", "color": "$primary"}, "color": "#FFFFFF", "bold": True},
                    "lastRowStyle": {"fill": {"type": "solid", "color": "#E5E7EB"}, "bold": True},
                    "firstColumnStyle": {"bold": True},
                    "lastColumnStyle": {"color": "$accent"},
                    "bodyStyles": [
                        {"fill": {"type": "solid", "color": "#F8FAFC"}},
                        {"fill": {"type": "solid", "color": "#FFFFFF"}},
                    ],
                    "rowOverColumn": True,
                },
                "threeLine": {"cellStyle": {"fontSize": 12}},
            },
        },
        "pages": ["pages/01.page", "pages/02.page"],
    }
    (deck / "demo.pptd").write_text(yaml.safe_dump(manifest, allow_unicode=True), encoding="utf-8")

    page1 = {
        "pageType": "cover",
        "notes": "这是第1页演讲者备注",
        "background": {"type": "image", "src": "media/bg.png", "fit": {"mode": "cover"}},
        "elements": [
            {
                "elementId": "grad-mask",
                "elementType": "shape",
                "shapeName": "roundRect",
                "adjustments": [15000],
                "bounds": [40, 40, 880, 460],
                "rotation": 1,
                "fill": {
                    "type": "gradient",
                    "gradientType": "linear",
                    "angle": 90,
                    "stops": [
                        {"position": 0, "color": "#000000CC"},
                        {"position": 1, "color": "#00000033"},
                    ],
                },
                "border": {"style": "dash", "width": 1.5, "color": "#FFFFFF80"},
                "shadow": {"blur": 8, "color": "#00000055", "offset": [0, 4]},
            },
            {
                "elementId": "hero-grad-text",
                "elementType": "text",
                "bounds": [70, 60, 480, 72],
                "content": {
                    "fontSize": 48,
                    "bold": True,
                    "gradient": {
                        "type": "gradient",
                        "gradientType": "linear",
                        "angle": 0,
                        "stops": [
                            {"position": 0, "color": "$primary"},
                            {"position": 1, "color": "$accent"},
                        ],
                    },
                    "shadow": {"blur": 6, "color": "#00000066", "offset": [0, 3]},
                    "text": "FUTURE 2026",
                },
            },
            {
                "elementId": "vert-text",
                "elementType": "text",
                "bounds": [850, 70, 40, 260],
                "content": {
                    "fontSize": 20,
                    "color": "#FFFFFF",
                    "textDirection": "vertical",
                    "text": "竖排标题示例",
                },
            },
            {
                "elementId": "rich-title",
                "elementType": "text",
                "bounds": [70, 145, 580, 110],
                "content": {
                    "style": "$heading",
                    "text": (
                        '<p><span style="font-size:28px; font-weight:700; color:#FFFFFF;">大数字</span>'
                        '<span style="font-size:14px; color:$muted;">单位</span> '
                        "<em>斜体</em><u>下划线</u><s>删除</s>H<sub>2</sub>O x<sup>2</sup> "
                        '<a href="https://example.com">官网</a></p>'
                        "<ul><li>要点一</li><li>要点二</li></ul>"
                    ),
                },
            },
            {
                "elementId": "smooth-multi-line",
                "elementType": "line",
                "bounds": [70, 270, 360, 70],
                "viewBox": [360, 70],
                "points": "0,50 70,10 150,60 230,15 300,55 360,20",
                "curve": "smooth",
                "arrow": [None, "stealth"],
                "border": {"style": "solid", "width": 2, "color": "$accent"},
            },
            {
                "elementId": "hollow-ring",
                "elementType": "shape",
                "shapeName": "custom",
                "viewBox": [1000, 1000],
                "path": "M500,0 A500,500 0 1 1 499,0 Z M499,200 A300,300 0 1 0 500,200 Z",
                "bounds": [70, 355, 110, 110],
                "fill": {"type": "solid", "color": "$accent"},
            },
            {
                "elementId": "fa-bulb",
                "elementType": "icon",
                "iconName": "fas:lightbulb",
                "bounds": [210, 370, 56, 56],
                "fill": {"type": "solid", "color": "#F59E0B"},
            },
            {
                "elementId": "fa-shield",
                "elementType": "icon",
                "iconName": "fas:shield-halved",
                "bounds": [285, 370, 56, 56],
                "fill": {"type": "solid", "color": "#2563EB"},
            },
            {
                "elementId": "fa-github",
                "elementType": "icon",
                "iconName": "fab:github",
                "bounds": [360, 370, 56, 56],
                "fill": {"type": "solid", "color": "#FFFFFF"},
            },
            {
                "elementId": "avatar",
                "elementType": "image",
                "bounds": [540, 280, 140, 140],
                "src": "media/photo.png",
                "fit": {"mode": "cover"},
                "cropShape": {"shapeName": "ellipse"},
                "opacity": 0.9,
            },
            {
                "elementId": "inline-img",
                "elementType": "image",
                "bounds": [700, 300, 90, 90],
                "src": _png_data_uri(),
                "fit": {"mode": "fill"},
            },
        ],
    }

    page2 = {
        "pageType": "content",
        "background": {
            "type": "gradient",
            "gradientType": "radial",
            "stops": [
                {"position": 0, "color": "#FFFFFF"},
                {"position": 1, "color": "#ECEAF5"},
            ],
        },
        "elements": [
            {
                "elementId": "tbl-v2-style",
                "elementType": "table",
                "bounds": [40, 40, 420, 220],
                "columnWidths": [0.4, 0.3, 0.3],
                "rowHeights": [0.25, 0.25, 0.25, 0.25],
                "style": "$default",
                "rows": [
                    [{"text": "指标"}, {"text": "合并头", "colSpan": 2}],
                    [{"content": {"text": "准确率"}}, {"text": "98.5%"}, {"text": "99.2%"}],
                    [{"text": "延迟"}, {"text": "12ms"}, {"text": "8ms"}],
                    [{"text": "总计"}, {"text": "优"}, {"text": "达标"}],
                ],
            },
            {
                "elementId": "tbl-threeline",
                "elementType": "table",
                "bounds": [500, 40, 420, 220],
                "columnWidths": [0.5, 0.5],
                "rowHeights": [0.5, 0.5],
                "style": "$threeLine",
                "rows": [
                    [{"text": "模型"}, {"text": "得分"}],
                    [{"text": "A \\(x_1^2\\)"}, {"text": "95.0"}],
                ],
            },
        ],
    }

    (deck / "pages" / "01.page").write_text(yaml.safe_dump(page1, allow_unicode=True), encoding="utf-8")
    (deck / "pages" / "02.page").write_text(yaml.safe_dump(page2, allow_unicode=True), encoding="utf-8")

    # 静态校验器必须通过
    rep = validate_pptd.validate(str(deck))
    assert rep["ok"] is True, rep

    out_pptx = tmp_path / "out.pptx"
    stats, warnings = ppd2pptx.build(str(deck), str(out_pptx), transition="fade")
    assert len(stats) == 2
    assert warnings == []  # 离线矢量图标全部命中，0 警告
    _verify_zip_and_transitions(out_pptx, expected_slides=2, expect_fade=True)

    prs = Presentation(str(out_pptx))
    assert prs.slides[0].notes_slide.notes_text_frame.text == "这是第1页演讲者备注"

    with zipfile.ZipFile(out_pptx) as zf:
        s1_xml = zf.read("ppt/slides/slide1.xml").decode("utf-8")
        assert "blipFill" in s1_xml
        assert "gradFill" in s1_xml
        assert 'vert="eaVert"' in s1_xml
        assert "cubicBezTo" in s1_xml  # SVG A 圆弧与多点平滑曲线均转为三次贝塞尔
        assert "outerShdw" in s1_xml
        assert "hlinkClick" in s1_xml
        assert "buChar" in s1_xml

        s2_xml = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert 'path="circle"' in s2_xml
        assert "gridSpan" in s2_xml
        assert "2563EB" in s2_xml  # firstRowStyle 生效
        assert "F8FAFC" in s2_xml  # bodyStyles 交替行生效
        assert "E5E7EB" in s2_xml  # lastRowStyle 生效


def test_all_13_pptd_v2_chart_types_and_combo(tmp_path: Path):
    """覆盖 PPTD v2 规范的全部 13 种图表类型 + 水平柱状图 + 双轴组合图。"""
    deck = tmp_path / "charts_deck"
    (deck / "pages").mkdir(parents=True)

    chart_elements = [
        # 1. Stacked Bar
        {
            "elementId": "c_bar",
            "elementType": "chart",
            "bounds": [30, 30, 440, 230],
            "title": "堆叠柱状图",
            "data": {"cols": ["quarter", "rev", "cost"], "rows": [["Q1", 120, 80], ["Q2", 150, 90], ["Q3", 180, 110]]},
            "seriesDefaults": {"bar": {"stack": "value"}},
            "series": [
                {"type": "bar", "encode": {"x": "quarter", "y": "rev"}, "name": "收入", "fill": "$primary"},
                {"type": "bar", "encode": {"x": "quarter", "y": "cost"}, "name": "成本", "fill": "$accent"},
            ],
        },
        # 2. Horizontal Bar
        {
            "elementId": "c_hbar",
            "elementType": "chart",
            "bounds": [490, 30, 440, 230],
            "title": "水平柱状图",
            "data": {"cols": ["dept", "hc"], "rows": [["研发", 120], ["产品", 45], ["运营", 60]]},
            "series": [
                {"type": "bar", "encode": {"x": "hc", "y": "dept"}, "fill": "$primary", "dataLabels": {"show": True}}
            ],
        },
        # 3. Line
        {
            "elementId": "c_line",
            "elementType": "chart",
            "bounds": [30, 280, 440, 230],
            "title": "多系列折线",
            "data": {
                "cols": ["m", "actual", "target"],
                "rows": [["Jan", 72, 65], ["Feb", 85, 70], ["Mar", None, 78], ["Apr", 92, 82]],
            },
            "yAxis": {"min": 0, "max": 100},
            "series": [
                {
                    "type": "line",
                    "encode": {"x": "m", "y": "actual"},
                    "name": "实际",
                    "lineColor": "#5470C6",
                    "smooth": True,
                },
                {
                    "type": "line",
                    "encode": {"x": "m", "y": "target"},
                    "name": "目标",
                    "lineColor": "#EE6666",
                    "marker": False,
                },
            ],
        },
        # 4. Pie / Doughnut
        {
            "elementId": "c_pie",
            "elementType": "chart",
            "bounds": [490, 280, 440, 230],
            "title": "环形图",
            "data": {"cols": ["cat", "val"], "rows": [["A", 40], ["B", 35], ["C", 25]]},
            "series": [
                {
                    "type": "pie",
                    "encode": {"category": "cat", "value": "val"},
                    "innerRadius": 0.45,
                    "fill": ["#5470C6", "#91CC75", "#FAC858"],
                    "dataLabels": {"show": True, "content": "percentage"},
                }
            ],
        },
        # 5. Area (stream)
        {
            "elementId": "c_area",
            "elementType": "chart",
            "bounds": [30, 30, 440, 230],
            "title": "河流面积图",
            "data": {"cols": ["w", "web", "app"], "rows": [["W1", 200, 120], ["W2", 240, 160], ["W3", 280, 220]]},
            "seriesDefaults": {"area": {"stack": "stream"}},
            "series": [
                {"type": "area", "encode": {"x": "w", "y": "web"}, "name": "Web", "areaColor": "#5470C6"},
                {"type": "area", "encode": {"x": "w", "y": "app"}, "name": "App", "areaColor": "#91CC75"},
            ],
        },
        # 6. Scatter
        {
            "elementId": "c_scatter",
            "elementType": "chart",
            "bounds": [490, 30, 440, 230],
            "title": "散点图",
            "data": {"cols": ["x", "y"], "rows": [[10, 20], [20, 35], [30, 28], [40, 50]]},
            "series": [{"type": "scatter", "encode": {"x": "x", "y": "y"}, "name": "样本", "fill": "$primary"}],
        },
        # 7. Bubble
        {
            "elementId": "c_bubble",
            "elementType": "chart",
            "bounds": [30, 280, 440, 230],
            "title": "气泡图",
            "data": {"cols": ["age", "inc", "pop"], "rows": [[22, 8, 120], [30, 18, 350], [45, 35, 180]]},
            "series": [
                {"type": "bubble", "encode": {"x": "age", "y": "inc", "size": "pop"}, "name": "人群", "fill": "$accent"}
            ],
        },
        # 8. Radar
        {
            "elementId": "c_radar",
            "elementType": "chart",
            "bounds": [490, 280, 440, 230],
            "title": "雷达图",
            "data": {
                "cols": ["dim", "s1", "s2"],
                "rows": [["速度", 80, 70], ["精度", 90, 85], ["稳定", 85, 92], ["成本", 75, 68]],
            },
            "spokeAxis": {"min": 0, "max": 100},
            "series": [
                {"type": "radar", "encode": {"category": "dim", "y": "s1"}, "name": "方案A", "lineColor": "#5470C6"},
                {"type": "radar", "encode": {"category": "dim", "y": "s2"}, "name": "方案B", "lineColor": "#91CC75"},
            ],
        },
        # 9. Candlestick + MA line combo
        {
            "elementId": "c_candle",
            "elementType": "chart",
            "bounds": [30, 30, 440, 230],
            "title": "K线+均线",
            "data": {
                "cols": ["d", "o", "h", "l", "c", "ma"],
                "rows": [
                    ["D1", 100, 110, 95, 108, None],
                    ["D2", 108, 115, 105, 112, 110],
                    ["D3", 112, 118, 106, 109, 110.5],
                ],
            },
            "series": [
                {"type": "candlestick", "encode": {"x": "d", "open": "o", "high": "h", "low": "l", "close": "c"}},
                {"type": "line", "encode": {"x": "d", "y": "ma"}, "name": "MA", "lineColor": "#FAC858"},
            ],
        },
        # 10. Waterfall
        {
            "elementId": "c_waterfall",
            "elementType": "chart",
            "bounds": [490, 30, 440, 230],
            "title": "现金流瀑布图",
            "data": {
                "cols": ["p", "v", "t"],
                "rows": [["期初", 500, True], ["营收", 300, None], ["支出", -180, None], ["期末", 620, True]],
            },
            "series": [
                {"type": "waterfall", "encode": {"x": "p", "y": "v", "isTotal": "t"}, "dataLabels": {"show": True}}
            ],
        },
        # 11. Heatmap
        {
            "elementId": "c_heatmap",
            "elementType": "chart",
            "bounds": [30, 280, 440, 230],
            "title": "热力图",
            "data": {
                "cols": ["h", "d", "v"],
                "rows": [["00", "Mon", 5], ["00", "Tue", 12], ["12", "Mon", 45], ["12", "Tue", 30]],
            },
            "series": [
                {
                    "type": "heatmap",
                    "encode": {"x": "h", "y": "d", "value": "v"},
                    "colorScheme": ["#FFFFFF", "#5470C6"],
                    "dataLabels": {"show": True},
                }
            ],
        },
        # 12. Treemap
        {
            "elementId": "c_treemap",
            "elementType": "chart",
            "bounds": [490, 280, 440, 230],
            "title": "矩形树图",
            "data": {
                "cols": ["dept", "par", "val"],
                "rows": [["研发", None, 1000], ["前端", "研发", 400], ["后端", "研发", 600], ["销售", None, 800]],
            },
            "series": [
                {
                    "type": "treemap",
                    "encode": {"category": "dept", "value": "val", "parent": "par"},
                    "fill": ["#5470C6", "#91CC75"],
                }
            ],
        },
        # 13. Sunburst + Sankey + Combo dual-axis on page 4
        {
            "elementId": "c_sunburst",
            "elementType": "chart",
            "bounds": [30, 30, 300, 230],
            "title": "旭日图",
            "data": {"cols": ["n", "p", "v"], "rows": [["产品", None, 100], ["ToB", "产品", 60], ["ToC", "产品", 40]]},
            "series": [{"type": "sunburst", "encode": {"category": "n", "value": "v", "parent": "p"}}],
        },
        {
            "elementId": "c_sankey",
            "elementType": "chart",
            "bounds": [350, 30, 580, 230],
            "title": "桑基转化图",
            "data": {
                "cols": ["s", "t", "f"],
                "rows": [
                    ["广告", "落地页", 1000],
                    ["搜索", "落地页", 400],
                    ["落地页", "注册", 500],
                    ["落地页", "流失", 900],
                ],
            },
            "series": [{"type": "sankey", "encode": {"source": "s", "target": "t", "flow": "f"}}],
        },
        {
            "elementId": "c_combo",
            "elementType": "chart",
            "bounds": [30, 280, 900, 230],
            "title": "双轴组合图",
            "data": {
                "cols": ["m", "sales", "rate"],
                "rows": [["Jan", 120, 0.10], ["Feb", 150, 0.25], ["Mar", 180, 0.20]],
            },
            "yAxis": [{"title": "销售额"}, {"title": "增速"}],
            "series": [
                {"type": "bar", "encode": {"x": "m", "y": "sales"}, "name": "销售额", "fill": "$primary"},
                {
                    "type": "line",
                    "encode": {"x": "m", "y": "rate"},
                    "name": "增速",
                    "yAxisIndex": 1,
                    "lineColor": "$accent",
                },
            ],
        },
    ]

    chunks = [chart_elements[0:4], chart_elements[4:8], chart_elements[8:12], chart_elements[12:15]]
    pages = []
    for idx, ch in enumerate(chunks, 1):
        rel = f"pages/{idx:02d}.page"
        pages.append(rel)
        (deck / rel).write_text(
            yaml.safe_dump({"background": {"type": "solid", "color": "#FFFFFF"}, "elements": ch}, allow_unicode=True),
            encoding="utf-8",
        )

    manifest = {
        "version": "v2",
        "title": "All 13 Charts",
        "size": [960, 540],
        "theme": {"colors": {"primary": "#2563EB", "accent": "#F59E0B"}},
        "pages": pages,
    }
    (deck / "charts.pptd").write_text(yaml.safe_dump(manifest, allow_unicode=True), encoding="utf-8")

    rep = validate_pptd.validate(str(deck))
    assert rep["ok"] is True, rep

    out = tmp_path / "charts.pptx"
    stats, warnings = ppd2pptx.build(str(deck), str(out), transition="fade")
    assert len(stats) == 4
    assert warnings == []
    _verify_zip_and_transitions(out, expected_slides=4, expect_fade=True)


def test_validator_catches_errors(tmp_path: Path):
    deck = tmp_path / "bad"
    (deck / "pages").mkdir(parents=True)
    (deck / "bad.pptd").write_text(
        yaml.safe_dump({"version": "v2", "size": [960, 540], "theme": {"colors": {}}, "pages": ["pages/01.page"]}),
        encoding="utf-8",
    )
    (deck / "pages" / "01.page").write_text(
        yaml.safe_dump(
            {
                "elements": [
                    {
                        "elementId": "t1",
                        "elementType": "text",
                        "bounds": [0, 0, 100, 40],
                        "content": {"color": "$missing", "text": "x"},
                    },
                    {"elementId": "img1", "elementType": "image", "bounds": [0, 0, 100, 40], "src": "media/nope.png"},
                    {
                        "elementId": "sk1",
                        "elementType": "chart",
                        "bounds": [0, 0, 200, 200],
                        "data": {"cols": ["s", "t", "f"], "rows": [["A", "B", 10], ["B", "A", 5]]},
                        "series": [{"type": "sankey", "encode": {"source": "s", "target": "t", "flow": "f"}}],
                    },
                ]
            }
        ),
        encoding="utf-8",
    )
    rep = validate_pptd.validate(str(deck))
    codes = {i["code"] for i in rep["issues"]}
    assert rep["ok"] is False
    assert "UnknownColorToken" in codes
    assert "MediaNotFound" in codes
    assert "CyclicGraphError" in codes


@pytest.mark.parametrize(
    "tpl_name,expected_slides",
    [
        ("consulting-clean", 3),
        ("dark-keynote", 2),
        ("tech-architecture", 2),
        ("editorial-warm", 2),
        ("academic-metropolis", 2),
        ("bento-saas", 2),
        ("catppuccin-dev", 2),
        ("swiss-minimal", 2),
    ],
)
def test_builtin_templates_and_pptx2pptd_roundtrip(tmp_path: Path, tpl_name: str, expected_slides: int):
    tpl_dir = ROOT / "templates" / tpl_name
    rep = validate_pptd.validate(str(tpl_dir))
    assert rep["ok"] is True, rep

    pptx_out = tmp_path / f"{tpl_name}.pptx"
    stats, warnings = ppd2pptx.build(str(tpl_dir), str(pptx_out), transition="fade")
    assert len(stats) == expected_slides
    assert warnings == []
    _verify_zip_and_transitions(pptx_out, expected_slides=expected_slides, expect_fade=True)

    # 反向提取为 PPTD 再验证并二次导出，确认闭环无报错
    extracted_dir = tmp_path / f"{tpl_name}_extracted"
    mpath, npages, _ = pptx2pptd.convert_pptx_to_pptd(str(pptx_out), str(extracted_dir))
    assert npages == expected_slides
    rep2 = validate_pptd.validate(mpath)
    assert rep2["ok"] is True, rep2
    pptx_out2 = tmp_path / f"{tpl_name}_roundtrip.pptx"
    stats2, _ = ppd2pptx.build(mpath, str(pptx_out2), transition="fade")
    assert len(stats2) == expected_slides


def test_real_decks_regression(tmp_path: Path):
    """Opt-in regression against external local PPTD decks (via OPENPPT_EXTRA_DECKS=dir1:dir2)."""
    import os

    raw = os.environ.get("OPENPPT_EXTRA_DECKS", "").strip()
    if not raw:
        pytest.skip("Set OPENPPT_EXTRA_DECKS to run external deck regressions")
    for index, item in enumerate(raw.split(os.pathsep)):
        deck_dir = Path(item).expanduser()
        assert item and deck_dir.is_dir(), f"Invalid OPENPPT_EXTRA_DECKS directory: {item!r}"
        rep = validate_pptd.validate(str(deck_dir))
        assert rep["ok"] is True, rep
        expected_slides = rep["pagesChecked"]
        assert expected_slides > 0, deck_dir
        out = tmp_path / f"{index}-{deck_dir.name}.pptx"
        stats, warnings = ppd2pptx.build(str(deck_dir), str(out), transition="fade")
        assert len(stats) == expected_slides, deck_dir
        assert warnings == []
        _verify_zip_and_transitions(out, expected_slides=expected_slides, expect_fade=True)


def test_validator_respects_underlying_card_contrast_and_blocks_path_escape(tmp_path: Path):
    deck = tmp_path / "contrast_deck"
    (deck / "pages").mkdir(parents=True)
    (deck / "deck.pptd").write_text(
        yaml.safe_dump(
            {
                "version": "v2",
                "size": [720, 405],
                "theme": {"colors": {"bg": "#FFFFFF", "primary": "#7227C8"}},
                "pages": ["pages/01.page"],
            }
        ),
        encoding="utf-8",
    )
    (deck / "pages" / "01.page").write_text(
        yaml.safe_dump(
            {
                "pageType": "content",
                "background": {"type": "solid", "color": "$bg"},
                "elements": [
                    {
                        "elementId": "badge_bg",
                        "elementType": "shape",
                        "shapeName": "rect",
                        "bounds": [40, 100, 120, 48],
                        "fill": {"type": "solid", "color": "$primary"},
                    },
                    {
                        "elementId": "badge_txt",
                        "elementType": "text",
                        "bounds": [48, 112, 104, 24],
                        "content": {"text": "内容接入", "fontSize": 16, "color": "$bg"},
                    },
                    {
                        "elementId": "bad_txt",
                        "elementType": "text",
                        "bounds": [300, 112, 120, 24],
                        "content": {"text": "隐形文字", "fontSize": 16, "color": "#FFFFFF"},
                    },
                    {
                        "elementId": "bad_inline_txt",
                        "elementType": "text",
                        "bounds": [300, 180, 180, 24],
                        "content": {
                            "text": '<p><strong style="color:#FFFFFF">内联隐形字</strong></p>',
                            "fontSize": 14,
                            "color": "$primary",
                        },
                    },
                ],
            }
        ),
        encoding="utf-8",
    )

    rep = validate_pptd.validate(str(deck))
    assert rep["ok"] is True
    low_contrast_locs = [i["location"] for i in rep["issues"] if i["code"] == "LowTextContrast"]
    assert "pages/01.page::badge_txt.color" not in low_contrast_locs
    assert "pages/01.page::bad_txt.color" in low_contrast_locs
    assert "pages/01.page::bad_inline_txt.text" in low_contrast_locs

    # Path escape in manifest pages must fail validation and build()
    (deck / "deck.pptd").write_text(
        yaml.safe_dump({"version": "v2", "size": [720, 405], "pages": ["../escape.page"]}),
        encoding="utf-8",
    )
    rep_esc = validate_pptd.validate(str(deck))
    assert rep_esc["ok"] is False
    assert any(i["code"] == "PathEscape" for i in rep_esc["issues"])
    with pytest.raises(ValueError, match="escapes project directory"):
        ppd2pptx.build(str(deck), str(tmp_path / "escape.pptx"))


def test_build_offline_mode_skips_remote_images(tmp_path: Path):
    deck = tmp_path / "offline_deck"
    (deck / "pages").mkdir(parents=True)
    (deck / "deck.pptd").write_text(
        yaml.safe_dump({"version": "v2", "size": [720, 405], "pages": ["pages/01.page"]}),
        encoding="utf-8",
    )
    (deck / "pages" / "01.page").write_text(
        yaml.safe_dump(
            {
                "pageType": "content",
                "elements": [
                    {
                        "elementId": "remote_img",
                        "elementType": "image",
                        "bounds": [40, 40, 200, 120],
                        "src": "https://example.invalid/pic.png",
                    }
                ],
            }
        ),
        encoding="utf-8",
    )
    out = tmp_path / "offline.pptx"
    stats, warnings = ppd2pptx.build(str(deck), str(out), offline=True)
    assert len(stats) == 1
    assert any("offline mode: skipped remote image" in w for w in warnings)


def test_themed_svg_rasterization_morph_transition_five_layer_roles_and_design_audit(tmp_path: Path):
    deck = tmp_path / "advanced_deck"
    (deck / "pages").mkdir(parents=True)
    (deck / "media").mkdir(parents=True)
    (deck / "media" / "diagram.svg").write_text(
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 320 120" width="320" height="120">'
        '<rect width="320" height="120" rx="8" fill="$surface" stroke="$border"/>'
        '<rect x="16" y="16" width="100" height="88" rx="6" fill="$primary"/>'
        '<text x="140" y="68" font-size="18" fill="$text">Theme SVG</text>'
        "</svg>",
        encoding="utf-8",
    )
    (deck / "deck.pptd").write_text(
        yaml.safe_dump(
            {
                "version": "v2",
                "size": [960, 540],
                "theme": {
                    "colors": {
                        "bg": "#0B0F19",
                        "surface": "#131A2B",
                        "border": "#23304A",
                        "text": "#F8FAFC",
                        "muted": "#94A3B8",
                        "primary": "#38BDF8",
                        "accent": "#F59E0B",
                    }
                },
                "pages": ["pages/01.page", "pages/02.page"],
            }
        ),
        encoding="utf-8",
    )
    (deck / "pages" / "01.page").write_text(
        yaml.safe_dump(
            {
                "pageType": "content",
                "background": {"type": "solid", "color": "$bg"},
                "elements": [
                    {
                        "elementId": "!!hero_title",
                        "elementType": "text",
                        "role": "title",
                        "bounds": [48, 28, 700, 38],
                        "content": {"text": "五层语义角色 + 主题感知 SVG"},
                    },
                    {
                        "elementId": "vp",
                        "elementType": "text",
                        "bounds": [48, 72, 680, 26],
                        "content": {"text": "观点层自动继承主色", "style": "$layerViewpoint"},
                    },
                    {
                        "elementId": "svg_diag",
                        "elementType": "image",
                        "bounds": [48, 120, 640, 240],
                        "src": "media/diagram.svg",
                        "fit": {"mode": "contain"},
                    },
                    {
                        "elementId": "jitter_note",
                        "elementType": "text",
                        "role": "note",
                        "bounds": [51, 492, 400, 24],
                        "content": {"text": "故意偏移 3px 触发对齐抖动体检"},
                    },
                ],
            }
        ),
        encoding="utf-8",
    )
    (deck / "pages" / "02.page").write_text(
        yaml.safe_dump(
            {
                "pageType": "content",
                "background": {"type": "solid", "color": "$bg"},
                "elements": [
                    {
                        "elementId": "!!hero_title",
                        "elementType": "text",
                        "role": "title",
                        "bounds": [48, 28, 700, 38],
                        "content": {"text": "Morph 第二页同名对象"},
                    }
                ],
            }
        ),
        encoding="utf-8",
    )

    rep = validate_pptd.validate(str(deck))
    assert rep["ok"] is True
    assert "designAudit" in rep
    audit = rep["designAudit"]
    assert 0 <= audit["score"] <= 100
    assert len(audit["pages"]) == 2
    assert audit["pages"][0]["nearMisalignments"] >= 1

    out = tmp_path / "morph.pptx"
    stats, _warnings = ppd2pptx.build(str(deck), str(out), transition="morph")
    assert len(stats) == 2
    with zipfile.ZipFile(out) as zf:
        assert zf.testzip() is None
        s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
        s2 = zf.read("ppt/slides/slide2.xml").decode("utf-8")
        assert "morph" in s1 and "morph" in s2
        assert "p:fade" in s1  # fallback inside mc:AlternateContent
        assert 'name="!!hero_title"' in s1 and 'name="!!hero_title"' in s2
        # Verify themed SVG was rasterized into PNG media inside PPTX (if rsvg-convert present)
        media_files = [n for n in zf.namelist() if n.startswith("ppt/media/")]
        assert any(n.endswith(".png") for n in media_files)


def test_flat_shape_clears_default_shadow_and_line_infers_bounds_and_stroke(tmp_path: Path):
    deck = tmp_path / "line_shadow_deck"
    (deck / "pages").mkdir(parents=True)
    (deck / "deck.pptd").write_text(
        yaml.safe_dump(
            {
                "version": "v2",
                "size": [960, 540],
                "theme": {"colors": {"bg": "#FFFFFF", "surface": "#F8FAFC", "border": "#CBD5E1"}},
                "pages": ["pages/01.page"],
            }
        ),
        encoding="utf-8",
    )
    (deck / "pages" / "01.page").write_text(
        yaml.safe_dump(
            {
                "pageType": "content",
                "background": {"type": "solid", "color": "$bg"},
                "elements": [
                    {
                        "elementId": "flat_card",
                        "elementType": "shape",
                        "shapeName": "roundRect",
                        "bounds": [48, 100, 300, 120],
                        "fill": {"type": "solid", "color": "$surface", "opacity": 0.06},
                    },
                    {
                        "elementId": "hairline_h",
                        "elementType": "line",
                        "bounds": [48, 86, 864, 1],
                        "stroke": {"color": "$border", "width": 1},
                    },
                    {
                        "elementId": "hairline_v",
                        "elementType": "line",
                        "bounds": [480, 120, 1, 300],
                        "stroke": {"color": "$border", "width": 1.5},
                        "endArrow": "triangle",
                    },
                ],
            }
        ),
        encoding="utf-8",
    )
    out = tmp_path / "clean.pptx"
    ppd2pptx.build(str(deck), str(out))
    with zipfile.ZipFile(out) as zf:
        s1 = zf.read("ppt/slides/slide1.xml").decode("utf-8")
        # Flat shapes must zero out Office default effectRef idx="2" and preserve fill.opacity
        assert 'effectRef idx="2"' not in s1
        assert 'effectRef idx="0"' in s1
        assert 'a:alpha val="6000"' in s1
        # Horizontal & vertical lines must use full bounds (864pt = 10972800 EMU, not 1px dot!) and $border color
        assert "CBD5E1" in s1
        assert 'cx="10972800"' in s1
        assert 'cy="3810000"' in s1
        assert 'tailEnd type="triangle"' in s1

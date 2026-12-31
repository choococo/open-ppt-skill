"""Tests for openppt.layout DeckBuilder, elevation tokens, and SVG textures."""

from __future__ import annotations

import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

from openppt import cli  # noqa: E402
from openppt.engine.validate_pptd import validate  # noqa: E402
from openppt.layout import PALETTES_PATH, DeckBuilder, list_textures, load_palette  # noqa: E402


def test_all_23_palettes_have_elevation_tokens():
    data = json.loads(PALETTES_PATH.read_text(encoding="utf-8"))
    themes = data["themes"]
    assert len(themes) >= 31
    for tid, entry in themes.items():
        colors = entry["colors"]
        assert "surface2" in colors, f"{tid} missing surface2"
        assert "primarySoft" in colors, f"{tid} missing primarySoft"
        assert colors["surface2"].startswith("#")
        assert colors["primarySoft"].startswith("#")


def test_builtin_textures_use_theme_tokens():
    names = list_textures()
    assert {"grid-subtle", "corner-glow", "editorial-frame"}.issubset(set(names))
    assert load_palette("mckinsey-navy")["mode"] == "light"
    assert load_palette("black-gold-luxury")["mode"] == "dark"


def test_deck_builder_roundtrip_light_and_dark(tmp_path):
    for theme_id in ("mckinsey-navy", "black-gold-luxury"):
        deck = DeckBuilder(f"Builder Test ({theme_id})", theme=theme_id)

        s1 = deck.add_slide("01_portfolio.page", texture="grid-subtle")
        s1.add_chrome(
            kicker="01 · PORTFOLIO",
            title="四列带顶图方案卡测试",
            badge="方案档",
            footer_left="OpenPPT Builder Test",
            page_num="01 / 03",
        )
        s1.add_portfolio_4col(
            [
                {"icon": "fas:cubes", "kicker": "M1", "title": "方案 A", "desc": "高频场景一体化。", "kv": "状态：已上线"},
                {"icon": "fas:palette", "kicker": "M2", "title": "方案 B", "desc": "跨系统协同联动。", "kv": "状态：试点中"},
                {"icon": "fas:shield-halved", "kicker": "M3", "title": "方案 C", "desc": "趋势监测与预警。", "kv": "状态：已上线"},
                {"icon": "fas:code", "kicker": "M4", "title": "方案 D", "desc": "行业按需扩展。", "kv": "状态：按需交付"},
            ]
        )
        s1.add_takeaway_bar("全语义变量驱动，切主题自动适配。")

        s2 = deck.add_slide("02_arch.page", texture="corner-glow")
        s2.add_chrome(kicker="02 · ARCH", title="五层架构与治理柱", page_num="02 / 04")
        s2.add_layered_arch(
            [
                ("应用层", ["看板", "工作台", "移动端", "API"]),
                ("能力层", ["算法", "规则", "编排", "指标"]),
                ("平台层", ["权限", "消息", "事件", "审计"]),
                ("接入层", ["网关", "协议", "同步", "队列"]),
                ("底座层", ["计算", "存储", "数据库", "容器"]),
            ],
            bottom_bars=("部署：私有化 / 混合云", "对接：统一认证 / 开放接口"),
        )
        s2.add_takeaway_bar("全部为原生可编辑图形，导出 PPTX 可继续改字。")

        s3 = deck.add_slide("03_roadmap.page", texture="editorial-frame")
        s3.add_chrome(kicker="03 · ROADMAP", title="进度条与阶梯路线图", page_num="03 / 04")
        s3.add_stacked_roadmap(
            "总体进展：已完成 56% · 进行中 24% · 待启动 20%",
            [(0.56, "$primary"), (0.24, "$accent"), (0.20, "$border")],
            [
                {"phase": "阶段 01", "title": "盘点", "desc": "明确目标"},
                {"phase": "阶段 02", "title": "接入", "desc": "打通数据"},
                {"phase": "阶段 03", "title": "试点", "desc": "验证效果"},
                {"phase": "阶段 04", "title": "复制", "desc": "横向推广"},
                {"phase": "阶段 05", "title": "运营", "desc": "持续复盘"},
            ],
        )

        s4 = deck.add_slide("04_chart_wf.page", texture="grid-subtle")
        s4.add_chrome(kicker="04 · CHART & WIREFRAME", title="原生图表、表格与线框验证", page_num="04 / 04")
        s4.add_chart(
            [48, 114, 380, 200],
            title="风格分布",
            cols=["style", "cnt"],
            rows=[["实心", 1422], ["品牌", 572], ["线框", 169]],
            series=[{"type": "pie", "innerRadius": 0.5, "encode": {"x": "style", "y": "cnt"}}],
        )
        s4.add_table(
            [48, 330, 380, 96],
            rows=[
                [{"text": "风格", "fill": "$primary", "color": "$bg", "bold": True}, {"text": "数量", "fill": "$primary", "color": "$bg", "bold": True}],
                [{"text": "实心", "fill": "$primarySoft", "color": "$text"}, {"text": "1,422", "fill": "$surface", "color": "$text"}],
            ],
        )
        s4.add_wireframe("saas-window", bounds=[456, 114, 456, 312])

        s5 = deck.add_slide("05_scrim_glass.page", page_type="cover")
        s5.add_scrim_hero("media/textures/corner-glow.svg", direction="left")
        s5.add_frosted_panel([48, 360, 380, 108])
        s5.add_text([64, 376, 348, 26], "全图渐变与磨砂面板测试", font_size=15, color="$text", bold=True)

        out_dir = tmp_path / theme_id
        manifest = deck.save(out_dir)
        assert manifest.is_file()
        assert (out_dir / "media" / "textures" / "grid-subtle.svg").is_file()

        report = validate(str(manifest))
        assert report["errors"] == 0, report["issues"]
        assert report["warnings"] == 0, report["issues"]

        pptx_out = out_dir / "out.pptx"
        rc = cli.main(["export", str(out_dir), "-o", str(pptx_out), "--transition", "fade", "--offline", "--force"])
        assert rc == 0
        assert pptx_out.is_file() and pptx_out.stat().st_size > 10_000

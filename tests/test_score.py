"""Unit tests for the 32-item (45 Auto + 55 Visual) OpenPPT scoring engine and CLI."""

from __future__ import annotations

import json
from pathlib import Path

from openppt import cli
from openppt.layout import DeckBuilder
from openppt.score import format_markdown_report, score_deck


def test_score_deck_32_items_auto_and_visual_merge(tmp_path: Path) -> None:
    deck_dir = tmp_path / "sample-deck"
    deck = DeckBuilder("评分测试样稿", theme="mckinsey-navy")

    s1 = deck.add_slide("01_cover.page", page_type="cover", notes="这是封面页的完整演讲备注内容。")
    s1.add_text([48, 120, 520, 72], "OpenPPT 评分引擎测试", font_size=38, color="$text", bold=True, role="title")
    s1.add_text([48, 210, 480, 48], "验证 20 条机审原子项与 12 条视觉原子项合算", font_size=14, color="$muted", role="body")

    s2 = deck.add_slide("02_content.page", notes="第二页展示原生表格与清晰的视觉焦点。")
    s2.add_chrome(kicker="01 · DATA", title="原生表格对比验证得分逻辑", footer_left="测试", page_num="02 / 02", show_title_bar=True)
    s2.add_table(
        [48, 114, 864, 240],
        column_widths=[0.3, 0.35, 0.35],
        row_heights=[0.25, 0.25, 0.25, 0.25],
        rows=[
            [{"text": "维度", "bold": True, "fill": "$primary", "color": "$bg"}, {"text": "基线", "bold": True, "fill": "$primary", "color": "$bg"}, {"text": "方案", "bold": True, "fill": "$primary", "color": "$bg"}],
            [{"text": "离线安全", "color": "$text"}, {"text": "依赖云端", "color": "$muted"}, {"text": "100% 本地", "bold": True, "fill": "$primarySoft", "color": "$primary"}],
            [{"text": "编辑能力", "color": "$text"}, {"text": "静态图", "color": "$muted"}, {"text": "原生对象", "bold": True, "fill": "$primarySoft", "color": "$primary"}],
            [{"text": "换肤能力", "color": "$text"}, {"text": "手动改色", "color": "$muted"}, {"text": "全 $token", "bold": True, "fill": "$primarySoft", "color": "$primary"}],
        ],
    )
    deck.save(deck_dir, manifest_name="sample.pptd")

    # Auto-only: 20 checks = 45 pts, provisional cap at B
    res = score_deck(deck_dir)
    assert res["pages"] == 2
    assert len(res["autoChecks"]) == 20
    assert len(res["visualChecks"]) == 12
    assert sum(c["max"] for c in res["autoChecks"]) == 45.0
    assert sum(v["max"] for v in res["visualChecks"]) == 55.0
    assert res["autoScore"] >= 40.0
    assert res["certified"] is False
    assert res["totalScore"] is None
    assert "B" in res["grade"]
    assert not res["blockers"]

    md = format_markdown_report(res)
    assert "## 一、6 大维度总览表" in md
    assert "## 二、D1–D4 自动机审明细表（20 条原子检查项" in md
    assert "## 三、D5–D6 视觉审美盲评表（12 条原子检查项" in md
    assert "## 四、逐页工程卫生评分表" in md
    assert "| `A1.1` |" in md and "| `V5.1` |" in md

    # Merge 12 Visual checks -> certified 100-pt score
    vis_spec = "V5.1=5,V5.2=4.5,V5.3=4.5,V5.4=4.5,V5.5=3.5,V5.6=4.5,V6.1=3.5,V6.2=3.5,V6.3=4,V6.4=3.5,V6.5=2,V6.6=5"
    merged = score_deck(deck_dir, visual_scores=vis_spec)
    assert merged["certified"] is True
    assert merged["visualScore"] == 48.0
    assert merged["totalScore"] == round(merged["autoScore"] + 48.0, 1)
    assert merged["grade"] in ("S", "A")


def test_score_cli_penalties_and_visual_flag(tmp_path: Path) -> None:
    deck_dir = tmp_path / "slop-deck"
    deck = DeckBuilder("反面测试样稿", theme="mckinsey-navy")
    s1 = deck.add_slide("01_bad.page")
    s1.add_text([48, 42, 700, 36], "全面赋能打造生态闭环", font_size=22, color="$text", bold=True, role="title")
    s1.add_text([48, 120, 600, 120], "• 中文要点一\n• API 英文要点二\n• 核心抓手压舱石", font_size=12, color="$text", role="body")
    deck.save(deck_dir, manifest_name="slop.pptd")

    md_out = tmp_path / "report.md"
    rc = cli.main(["score", str(deck_dir), "--output", str(md_out)])
    assert rc == 0
    content = md_out.read_text(encoding="utf-8")
    assert "AI套话" in content
    assert "混排" in content

    json_out = tmp_path / "report.json"
    vis_low = "V5.1=2,V5.2=2,V5.3=2,V5.4=2,V5.5=2,V5.6=2,V6.1=2,V6.2=2,V6.3=2,V6.4=2,V6.5=1.5,V6.6=2"
    rc2 = cli.main(["score", str(deck_dir), "--visual", vis_low, "--json", "--output", str(json_out), "--min-score", "80"])
    assert rc2 == 1
    parsed = json.loads(json_out.read_text(encoding="utf-8"))
    assert parsed["certified"] is True
    assert parsed["visualScore"] == 23.5
    assert parsed["totalScore"] < 80.0


def test_score_regression_fit_dict_fake_table_and_single_line_center(tmp_path: Path) -> None:
    from PIL import Image

    deck_dir = tmp_path / "reg-deck"
    media_dir = deck_dir / "media"
    media_dir.mkdir(parents=True, exist_ok=True)
    # Create a wide 400x100 (4:1) raster image
    Image.new("RGB", (400, 100), (30, 60, 120)).save(media_dir / "wide.png")

    deck = DeckBuilder("回归测试", theme="mckinsey-navy")
    # Slide 1: cover fit dict should NOT be flagged as stretched; single-line centered bar should NOT be flagged
    s1 = deck.add_slide("01_ok.page", notes="正常页")
    s1.add_text([48, 42, 700, 34], "回归验证封面与单行居中结论条", font_size=22, color="$text", bold=True, role="title")
    s1.add_image([48, 110, 200, 200], "media/wide.png", fit="cover")
    s1.add_text([48, 440, 852, 22], "这是一条宽度很宽但高度只有 22px 的单行居中结论条，不应被误判为多行长正文居中排版。", font_size=11, color="$text", align=["center", "middle"])

    # Slide 2: true stretched image (fit omitted -> unset) + true 3x3 uniform fake table + true multiline centered body
    s2 = deck.add_slide("02_bad.page", notes="真实缺陷页")
    s2.add_text([48, 42, 700, 34], "真实缺陷检出验证", font_size=22, color="$text", bold=True, role="title")
    s2.elements.append({"elementId": "img_stretch", "elementType": "image", "bounds": [700, 110, 120, 200], "content": {"src": "media/wide.png"}})
    for r in range(3):
        for c in range(3):
            s2.add_shape([48 + c * 150, 120 + r * 36, 140, 30], shape_name="rect", fill="$surface", border_color="$border")
    s2.add_text([48, 280, 500, 80], "第一行居中长正文内容用于测试多行居中检测\n第二行居中长正文内容用于确认真正多行段落仍被扣分", font_size=12, color="$text", align=["center", "top"])
    deck.save(deck_dir, manifest_name="reg.pptd")

    res = score_deck(deck_dir)
    chk = {c["id"]: c for c in res["autoChecks"]}
    # Slide 1's cover image is skipped, Slide 2's unset-fit 4:1->0.6:1 image is caught (1 stretched)
    assert chk["A4.4"]["score"] < 2.0 and "1 张" in chk["A4.4"]["basis"]
    # Slide 2's 3x3 uniform grid is caught as fake table
    assert chk["A1.3"]["score"] < 2.5 and "1 页" in chk["A1.3"]["basis"]
    # Only Slide 2 (multiline), NOT Slide 1 (single-line h=22px), is caught by A3.3
    assert chk["A3.3"]["score"] == 1.5 and "1 页" in chk["A3.3"]["basis"]


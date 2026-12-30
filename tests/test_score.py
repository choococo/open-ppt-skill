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
    vis_spec = "V5.1=5,V5.2=4.5,V5.3=4.5,V5.4=4.5,V5.5=3.5,V5.6=4.5,V6.1=4.5,V6.2=3.5,V6.3=4,V6.4=3.5,V6.5=3,V6.6=3.5"
    merged = score_deck(deck_dir, visual_scores=vis_spec)
    assert merged["certified"] is True
    assert merged["visualScore"] == 48.5
    assert merged["totalScore"] == round(merged["autoScore"] + 48.5, 1)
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

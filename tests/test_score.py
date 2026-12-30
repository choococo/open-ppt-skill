"""Unit tests for the pure-Python OpenPPT 100-point scoring engine and CLI."""

from __future__ import annotations

import json
from pathlib import Path

from openppt import cli
from openppt.layout import DeckBuilder
from openppt.score import format_markdown_report, score_deck


def test_score_deck_generates_dimension_and_slide_tables(tmp_path: Path) -> None:
    deck_dir = tmp_path / "sample-deck"
    deck = DeckBuilder("评分测试样稿", theme="mckinsey-navy")

    s1 = deck.add_slide("01_cover.page", page_type="cover", notes="这是封面页的完整演讲备注内容。")
    s1.add_text([48, 120, 520, 72], "OpenPPT 评分引擎测试", font_size=38, color="$text", bold=True, role="title")
    s1.add_text([48, 210, 480, 48], "验证分项评分表、逐页评分表与整稿总评输出", font_size=14, color="$muted", role="body")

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

    res = score_deck(deck_dir)
    assert res["pages"] == 2
    assert len(res["dimensions"]) == 8
    assert sum(d["max"] for d in res["dimensions"]) == 100.0
    assert len(res["slides"]) == 2
    assert 80.0 <= res["totalScore"] <= 89.0
    assert res["grade"] == "A"
    assert not res["blockers"]

    md = format_markdown_report(res, include_rubric=True)
    assert "## 一、分项评分表" in md
    assert "## 二、逐页评分表" in md
    assert "## 三、设计总监视觉盲评表" in md
    assert "| P01 |" in md and "| P02 |" in md


def test_score_cli_markdown_and_json_and_penalties(tmp_path: Path) -> None:
    deck_dir = tmp_path / "slop-deck"
    deck = DeckBuilder("反面测试样稿", theme="mckinsey-navy")
    # Trigger buzzwords + mixed bullet risk + missing notes
    s1 = deck.add_slide("01_bad.page")
    s1.add_text([48, 42, 700, 36], "全面赋能打造生态闭环", font_size=22, color="$text", bold=True, role="title")
    s1.add_text([48, 120, 600, 120], "• 中文要点一\n• API 英文要点二\n• 核心抓手压舱石", font_size=12, color="$text", role="body")
    deck.save(deck_dir, manifest_name="slop.pptd")

    md_out = tmp_path / "report.md"
    rc = cli.main(["score", str(deck_dir), "--output", str(md_out), "--rubric"])
    assert rc == 0
    assert md_out.is_file()
    content = md_out.read_text(encoding="utf-8")
    assert "AI 套话" in content or "AI套话" in content
    assert "跨字库" in content

    json_out = tmp_path / "report.json"
    rc2 = cli.main(["score", str(deck_dir), "--json", "--output", str(json_out), "--min-score", "95"])
    assert rc2 == 1
    parsed = json.loads(json_out.read_text(encoding="utf-8"))
    assert parsed["totalScore"] < 95.0

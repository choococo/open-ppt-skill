"""Unit tests for the transparent 40+60 OpenPPT scoring engine and CLI."""

from __future__ import annotations

import json
from pathlib import Path

from openppt import cli
from openppt.layout import DeckBuilder
from openppt.score import format_markdown_report, score_deck


def test_score_deck_40_engineering_and_60_visual_merge(tmp_path: Path) -> None:
    deck_dir = tmp_path / "sample-deck"
    deck = DeckBuilder("评分测试样稿", theme="mckinsey-navy")

    s1 = deck.add_slide("01_cover.page", page_type="cover", notes="这是封面页的完整演讲备注内容。")
    s1.add_text([48, 120, 520, 72], "OpenPPT 评分引擎测试", font_size=38, color="$text", bold=True, role="title")
    s1.add_text([48, 210, 480, 48], "验证透明检查项表格、A 档 40 分与 B 档 60 分合算", font_size=14, color="$muted", role="body")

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

    # Static-only: only A-tier (40 pts), never auto-awards 100-pt S/A grade
    res = score_deck(deck_dir)
    assert res["pages"] == 2
    assert len(res["engineeringDimensions"]) == 5
    assert sum(d["max"] for d in res["engineeringDimensions"]) == 40.0
    assert res["engScore"] >= 36.0
    assert res["visualScore"] is None
    assert res["totalScore"] is None
    assert res["grade"] is None
    assert not res["blockers"]

    md = format_markdown_report(res)
    assert "具体检查项（评分依据）" in md
    assert "## 一、A 档：工程卫生分项表" in md
    assert "## 二、B 档：视觉审美与复杂排版表" in md
    assert "## 三、逐页工程卫生评分表" in md
    assert "| P01 |" in md and "| P02 |" in md

    # Merge B-tier visual scores -> true 100-pt total + grade
    merged = score_deck(deck_dir, visual_scores="B1=12,B2=11,B3=9,B4=8,B5=7")
    assert merged["visualScore"] == 47.0
    assert merged["totalScore"] == round(merged["engScore"] + 47.0, 1)
    assert merged["grade"] == "A"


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
    assert "AI 套话" in content or "AI套话" in content
    assert "混排" in content

    json_out = tmp_path / "report.json"
    rc2 = cli.main(
        [
            "score",
            str(deck_dir),
            "--visual",
            "B1=8,B2=8,B3=6,B4=5,B5=5",
            "--json",
            "--output",
            str(json_out),
            "--min-score",
            "80",
        ]
    )
    assert rc2 == 1
    parsed = json.loads(json_out.read_text(encoding="utf-8"))
    assert parsed["visualScore"] == 32.0
    assert parsed["totalScore"] < 80.0

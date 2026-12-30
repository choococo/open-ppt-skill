"""Unit tests for OpenPPT v2 Scoring Engine (Hygiene Gate + Genre + 100-pt Dual-Judge)."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from openppt import cli
from openppt.layout import DeckBuilder
from openppt.score import format_markdown_report, parse_visual_scores, score_deck


def test_v2_gate_genre_and_dual_judge_arbitration(tmp_path: Path) -> None:
    deck_dir = tmp_path / "sample-deck"
    deck = DeckBuilder("v2 评测测试样稿", theme="mckinsey-navy")

    s1 = deck.add_slide("01_cover.page", page_type="cover", notes="封面演讲备注。")
    s1.add_text([48, 120, 520, 72], "OpenPPT v2 门控评分测试", font_size=38, color="$text", bold=True, role="title")
    s1.add_text([48, 210, 480, 48], "验证卫生门禁、体裁参数与双评仲裁", font_size=14, color="$muted", role="body")

    s2 = deck.add_slide("02_content.page", notes="第二页展示原生表格。")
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

    # Auto-only: Gate PASS, provisional B cap, P0-1 explicitly N/A (not fake ✅)
    res = score_deck(deck_dir, genre="consulting")
    assert res["gateStatus"] == "PASS"
    assert res["certified"] is False
    assert res["totalScore"] is None
    assert "B" in res["grade"]
    assert "N/A" in res["p0_1Status"]

    # Reject non-0.5-step fake precision (e.g. 7.3)
    with pytest.raises(ValueError, match="0.5"):
        parse_visual_scores("V5.1=7.3,V5.2=7,V5.3=7,V5.4=7,V5.5=5,V5.6=6,V6.1=6,V6.2=6,V6.3=7,V6.4=5,V6.5=5,V6.6=7")

    # Dual-judge merge with >15% divergence on V5.1 (9.0 vs 6.0 -> 30% > 15%)
    va = "V5.1=9,V5.2=7.5,V5.3=7.5,V5.4=8,V5.5=6,V5.6=6.5,V6.1=7,V6.2=6.5,V6.3=7.5,V6.4=6,V6.5=5,V6.6=8"
    vb = "V5.1=6,V5.2=7.5,V5.3=7.5,V5.4=8,V5.5=6,V5.6=6.5,V6.1=7,V6.2=6.5,V6.3=7.5,V6.4=6,V6.5=5,V6.6=8"
    merged = score_deck(deck_dir, genre="consulting", visual_scores=va, visual_scores_b=vb, source_checked=True)
    assert merged["certified"] is True
    assert merged["dualJudge"] is True
    assert any("V5.1" in f for f in merged["arbitrationFlags"])
    assert merged["totalScore"] == round(merged["qualityScore"] - merged["hygienePenalty"], 1)
    assert "已核验" in merged["p0_1Status"]

    md = format_markdown_report(merged)
    assert "需仲裁" in md
    assert "评委 A" in md and "评委 B" in md


def test_v2_cli_and_regression_fit_fake_table_and_multiline(tmp_path: Path) -> None:
    from PIL import Image

    deck_dir = tmp_path / "reg-deck"
    media_dir = deck_dir / "media"
    media_dir.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", (400, 100), (30, 60, 120)).save(media_dir / "wide.png")

    deck = DeckBuilder("回归测试", theme="mckinsey-navy")
    s1 = deck.add_slide("01_ok.page", notes="正常页")
    s1.add_text([48, 42, 700, 34], "回归验证封面与单行居中结论条", font_size=22, color="$text", bold=True, role="title")
    s1.add_image([48, 110, 200, 200], "media/wide.png", fit="cover")
    s1.add_text([48, 440, 852, 22], "这是一条宽度很宽但高度只有 22px 的单行居中结论条，不应被误判为多行长正文居中排版。", font_size=11, color="$text", align=["center", "middle"])

    s2 = deck.add_slide("02_bad.page", notes="真实缺陷页")
    s2.add_text([48, 42, 700, 34], "真实缺陷检出验证", font_size=22, color="$text", bold=True, role="title")
    s2.elements.append({"elementId": "img_stretch", "elementType": "image", "bounds": [700, 110, 120, 200], "content": {"src": "media/wide.png"}})
    for r in range(3):
        for c in range(3):
            s2.add_shape([48 + c * 150, 120 + r * 36, 140, 30], shape_name="rect", fill="$surface", border_color="$border")
    s2.add_text([48, 280, 500, 80], "第一行居中长正文内容用于测试多行居中检测\n第二行居中长正文内容用于确认真正多行段落仍被扣分", font_size=12, color="$text", align=["center", "top"])
    deck.save(deck_dir, manifest_name="reg.pptd")

    json_out = tmp_path / "reg.json"
    vis = "V5.1=7,V5.2=7,V5.3=7,V5.4=7,V5.5=5,V5.6=6,V6.1=6,V6.2=6,V6.3=7,V6.4=5,V6.5=5,V6.6=7"
    rc = cli.main(["score", str(deck_dir), "--genre", "consulting", "--visual", vis, "--json", "--output", str(json_out), "--min-score", "80"])
    assert rc == 1
    parsed = json.loads(json_out.read_text(encoding="utf-8"))
    chk = {c["id"]: c for c in parsed["autoChecks"]}
    assert chk["A4.4"]["score"] < 2.0 and "1 张" in chk["A4.4"]["basis"]
    assert chk["A1.3"]["score"] < 2.5 and "1 页" in chk["A1.3"]["basis"]
    assert chk["A3.3"]["score"] == 1.5 and "1 页" in chk["A3.3"]["basis"]

"""Unit tests for OpenPPT Pure Hygiene Gate + Auto-Genre + 100-pt Evidence Dual-Judge Engine."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from openppt import cli
from openppt.layout import DeckBuilder
from openppt.score import (
    _overall_grade,
    format_markdown_report,
    infer_density,
    infer_genre,
    load_buzzwords,
    parse_visual_scores,
    parse_visual_spec,
    score_deck,
)


def test_pure_gate_evidence_and_dual_judge_arbitration(tmp_path: Path) -> None:
    deck_dir = tmp_path / "sample-deck"
    deck = DeckBuilder("v2.1 评测测试样稿", theme="mckinsey-navy")

    s1 = deck.add_slide("01_cover.page", page_type="cover", notes="封面演讲备注。")
    s1.add_text([48, 120, 520, 72], "OpenPPT 纯门控评分测试", font_size=38, color="$text", bold=True, role="title")
    s1.add_text([48, 210, 480, 48], "验证零扣分门禁、体裁反作弊与页码证据双评仲裁", font_size=14, color="$muted", role="body")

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

    # Auto-only: Gate PASS, provisional B cap, P0-1 explicitly N/A
    res = score_deck(deck_dir, genre="consulting")
    assert res["gateStatus"] == "PASS"
    assert res["gateCap"] is None
    assert res["certified"] is False
    assert res["totalScore"] is None
    assert "B" in res["grade"]
    assert "N/A" in res["p0_1Status"]

    # Reject non-0.5-step fake precision (e.g. 7.3)
    with pytest.raises(ValueError, match="0.5"):
        parse_visual_scores("V5.1=7.3,V5.2=7,V5.3=7,V5.4=7,V5.5=5,V5.6=6,V6.1=6,V6.2=6,V6.3=7,V6.4=5,V6.5=5,V6.6=7")

    # Evidence-annotated dual-judge merge with >15% divergence on V5.1 (9.0 vs 6.0)
    va = "V5.1=9@P01:主焦突出,V5.2=7.5@色板克制,V5.3=7.5,V5.4=8,V5.5=6,V5.6=6.5,V6.1=7,V6.2=6.5,V6.3=7.5,V6.4=6,V6.5=5,V6.6=8"
    vb_json = tmp_path / "judge_b.json"
    vb_json.write_text(
        json.dumps(
            {
                "V5.1": {"score": 6.0, "evidence": "P02:表格焦点略平"},
                "V5.2": 7.5,
                "V5.3": 7.5,
                "V5.4": 8.0,
                "V5.5": 6.0,
                "V5.6": 6.5,
                "V6.1": 7.0,
                "V6.2": 6.5,
                "V6.3": 7.5,
                "V6.4": 6.0,
                "V6.5": 5.0,
                "V6.6": 8.0,
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    sc_b, ev_b = parse_visual_spec(str(vb_json))
    assert sc_b is not None and sc_b["V5.1"] == 6.0 and "P02" in ev_b["V5.1"]

    merged = score_deck(deck_dir, genre="auto", visual_scores=va, visual_scores_b=str(vb_json), source_checked=True)
    # P2-2: unresolved arbitration blocks formal certification until Judge C resolves it
    assert merged["certified"] is False
    assert merged["dualJudge"] is True
    assert merged["evidenceCount"] >= 2
    assert any("V5.1" in f for f in merged["arbitrationFlags"])
    assert "待仲裁" in merged["grade"]
    assert "已核验" in merged["p0_1Status"]

    md = format_markdown_report(merged)
    assert "需仲裁" in md and "补录 `--visual-c`" in md
    assert "评委 A" in md and "评委 B" in md
    assert "页码证据" in md and "P01:主焦突出" in md and "P02:表格焦点略平" in md

    resolved = score_deck(deck_dir, genre="auto", visual_scores=va, visual_scores_b=str(vb_json), visual_scores_c="V5.1=8", source_checked=True)
    assert resolved["certified"] is True
    assert resolved["totalScore"] == resolved["qualityScore"]


def test_pure_gate_capping_and_genre_inference() -> None:
    # Pure gate capping: WARN (70-84%) caps grade at B even if quality is 88
    g_b, _, reason_b = _overall_grade(88.0, gate_cap="B", hygiene_pct=78.0, min_item_ratio=0.8)
    assert g_b == "B" and reason_b is not None and "封顶 B" in reason_b

    # S-tier guard: >=90 quality but hygiene < 90% or item < 60% downgrades to A
    g_s_hyg, _, reason_h = _overall_grade(92.0, gate_cap=None, hygiene_pct=86.0, min_item_ratio=0.8)
    assert g_s_hyg == "A" and reason_h is not None and "90%" in reason_h

    g_s_item, _, reason_i = _overall_grade(92.0, gate_cap=None, hygiene_pct=95.0, min_item_ratio=0.55)
    assert g_s_item == "A" and reason_i is not None and "60%" in reason_i

    g_s_ok, _, reason_ok = _overall_grade(92.0, gate_cap=None, hygiene_pct=95.0, min_item_ratio=0.75)
    assert g_s_ok == "S" and reason_ok is None

    # infer_genre telemetry
    assert infer_genre(0.50, 14.0, 10) == "keynote"
    assert infer_genre(0.32, 11.0, 11) == "consulting"
    assert infer_genre(0.25, 9.5, 24) == "report"


def test_cli_and_regression_fit_fake_table_and_multiline(tmp_path: Path) -> None:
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


def test_regression_pptx_stretch_contrast_dedup_and_all_dark(tmp_path: Path) -> None:
    # 1. Real .pptx stretched image (400x100 image placed in 1.5in x 3.0in box -> ratio distortion > 1.38x)
    img_path = tmp_path / "banner.png"
    Image.new("RGB", (400, 100), (20, 80, 160)).save(img_path)
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(str(img_path), Inches(1.0), Inches(1.5), width=Inches(1.5), height=Inches(3.0))
    pptx_path = tmp_path / "stretched.pptx"
    prs.save(str(pptx_path))

    res_pptx = score_deck(pptx_path, genre="consulting")
    chk_pptx = {c["id"]: c for c in res_pptx["autoChecks"]}
    assert chk_pptx["A4.4"]["score"] < 2.0 and "1 张" in chk_pptx["A4.4"]["basis"]

    # 2. Same-signature LowTextContrast dedup across 3 slides + A4.2 all-dark 6-slide deck
    dark_dir = tmp_path / "all-dark"
    deck = DeckBuilder("全深色与对比度去重回归", theme="tokyo-night")
    for idx in range(1, 7):
        s = deck.add_slide(f"{idx:02d}_dark.page", notes=f"第 {idx} 页")
        s.add_text([48, 36, 700, 34], f"第 {idx} 页深色标题测试", font_size=22, color="$text", bold=True, role="title")
        # Low-contrast text with identical hex on dark bg on slides 1-3 -> should dedup to 1 signature (-0.4)
        if idx <= 3:
            s.add_text([48, 120, 520, 32], "同色阶低对比度页脚文字测试样例", font_size=12, color="#3A4252", role="body")
        else:
            s.add_text([48, 120, 520, 32], "正常高对比度正文内容用于测试全深色节奏", font_size=12, color="$text", role="body")
    deck.save(dark_dir, manifest_name="dark.pptd")

    res_dark = score_deck(dark_dir, genre="consulting")
    chk_dark = {c["id"]: c for c in res_dark["autoChecks"]}
    assert chk_dark["A4.2"]["score"] == 1.5 and chk_dark["A4.2"]["status"] == "PARTIAL"
    assert chk_dark["A3.5"]["score"] == 2.1 and "1 组" in chk_dark["A3.5"]["basis"]


def test_phase2_dual_track_v3_arbitration_anti_gaming_buzzwords_and_top_fixes(tmp_path: Path) -> None:
    # 1. Externalized buzzwords.yaml + custom override
    default_bw = load_buzzwords()
    assert "压舱石" in default_bw and "全面赋能" in default_bw
    custom_bw = tmp_path / "custom_bw.yaml"
    custom_bw.write_text("buzzwords:\n  - 宇宙级颠覆\n", encoding="utf-8")
    assert load_buzzwords(custom_bw) == ("宇宙级颠覆",)

    # 2. Sparse short deck claiming looser `report` genre triggers one-way anti-gaming guard
    deck_dir = tmp_path / "phase2-deck"
    deck = DeckBuilder("Phase2 双轨验证", theme="mckinsey-navy")
    s1 = deck.add_slide("01_cover.page", page_type="cover", notes="封面")
    s1.add_text([48, 120, 500, 60], "简洁发布会封面", font_size=36, color="$text", bold=True, role="title")
    s2 = deck.add_slide("02_body.page", notes="正文")
    s2.add_text([48, 42, 600, 34], "宇宙级颠覆式增长结论", font_size=22, color="$text", bold=True, role="title")
    s2.add_text([48, 120, 500, 36], "大字号高留白正文内容，验证单向防宽松作弊锁与自定义套话词表。", font_size=14, color="$text", role="body")
    deck.save(deck_dir, manifest_name="p2.pptd")

    assert infer_density(0.50, 14.0, 2) == "keynote"
    res_ag = score_deck(deck_dir, genre="report", buzzwords_path=custom_bw)
    assert res_ag["genreAudit"]["antiGamingTriggered"] is True
    assert res_ag["genre"] == "keynote"
    chk_ag = {c["id"]: c for c in res_ag["autoChecks"]}
    assert chk_ag["A4.6"]["score"] < 2.0 and "套话 1 处" in chk_ag["A4.6"]["basis"]

    # 3. Dual-track v3 (A1..A5 + B1..B6 = 100) + strict-evidence + dual-trigger arbitration + Judge C partial median
    va_v3 = "A1=6,A2=8,A3=7,A4=6@P02:缺同比对照,A5=8,B1=8.5,B2=8,B3=7.5,B4=8,B5=7.5,B6=5.5"
    vb_v3 = "A1=6,A2=8,A3=7,A4=9@P02:口径严谨,A5=8,B1=8.5,B2=8,B3=7.5,B4=8,B5=7.5,B6=5.5"
    # Strict evidence rejects low-scoring A4 (6/10 < 70%) when page citation is missing
    with pytest.raises(ValueError, match="Strict evidence"):
        parse_visual_spec(va_v3.replace("@P02:缺同比对照", ""), rubric="v3", strict_evidence=True)

    # Without Judge C, A4 (6 vs 9 -> 30% > 15% and diff 3 >= 1.5) triggers arbitration
    res_v3_arb = score_deck(deck_dir, genre="teaching", rubric="v3", visual_scores=va_v3, visual_scores_b=vb_v3, strict_evidence=True)
    assert res_v3_arb["rubric"] == "v3"
    assert len(res_v3_arb["qualityChecks"]) == 11
    assert any("A4" in f for f in res_v3_arb["arbitrationFlags"])
    assert len(res_v3_arb["topFixes"]) >= 1

    # With partial Judge C (A4=8.0), median([6.0, 9.0, 8.0]) = 8.0 resolves A4 arbitration!
    res_v3_c = score_deck(deck_dir, genre="teaching", visual_scores=va_v3, visual_scores_b=vb_v3, visual_scores_c="A4=8@P02:折中认可")
    assert res_v3_c["rubric"] == "v3"  # auto-detected from A1..B6 keys
    a4_item = next(q for q in res_v3_c["qualityChecks"] if q["id"] == "A4")
    assert a4_item["score"] == 8.0 and a4_item["resolvedByC"] is True and a4_item["arbitrate"] is False
    assert not any("A4" in f for f in res_v3_c["arbitrationFlags"])

    md = format_markdown_report(res_v3_c)
    assert "优先修复清单" in md and "C已仲裁" in md and "--rubric v3" in md
    assert "11 项质量分" in md and "12 项质量分" not in md


def test_r2_srcrect_stretch_page_existence_mandatory_arbitration_and_tails(tmp_path: Path) -> None:
    from openppt.score import GENRE_PROFILES

    # P2-3(2): teaching strictness (2.5) > consulting (2)
    assert GENRE_PROFILES["teaching"]["strictness"] > GENRE_PROFILES["consulting"]["strictness"]

    # P1-1: .pptx picture with srcRect crop that is still stretched -> fill -> caught by A4.4;
    # vs srcRect crop matching box ratio (dist ~ 1.0) -> cover -> PASS
    img_path = tmp_path / "wide400x100.png"
    Image.new("RGB", (400, 100), (40, 90, 150)).save(img_path)

    prs_bad = Presentation()
    prs_bad.slide_width, prs_bad.slide_height = Inches(13.333), Inches(7.5)
    s_bad = prs_bad.slides.add_slide(prs_bad.slide_layouts[6])
    pic_bad = s_bad.shapes.add_picture(str(img_path), Inches(1.0), Inches(1.0), width=Inches(1.0), height=Inches(2.0))
    pic_bad.crop_left = 0.25
    pic_bad.crop_right = 0.25  # visible 200x100 (ratio 2.0) in 1x2 box (ratio 0.5) -> dist 4.0 -> stretched!
    pptx_bad = tmp_path / "crop_stretched.pptx"
    prs_bad.save(str(pptx_bad))
    res_bad = score_deck(pptx_bad, genre="consulting")
    chk_bad = {c["id"]: c for c in res_bad["autoChecks"]}
    assert chk_bad["A4.4"]["score"] < 2.0 and "1 张" in chk_bad["A4.4"]["basis"]

    prs_ok = Presentation()
    prs_ok.slide_width, prs_ok.slide_height = Inches(13.333), Inches(7.5)
    s_ok = prs_ok.slides.add_slide(prs_ok.slide_layouts[6])
    pic_ok = s_ok.shapes.add_picture(str(img_path), Inches(1.0), Inches(1.0), width=Inches(2.0), height=Inches(2.0))
    pic_ok.crop_left = 0.375
    pic_ok.crop_right = 0.375  # visible 100x100 (ratio 1.0) in 2x2 box (ratio 1.0) -> dist 1.0 -> cover!
    pptx_ok = tmp_path / "crop_proportional.pptx"
    prs_ok.save(str(pptx_ok))
    res_ok = score_deck(pptx_ok, genre="consulting")
    chk_ok = {c["id"]: c for c in res_ok["autoChecks"]}
    assert chk_ok["A4.4"]["score"] == 2.0

    # P2-1 + P2-2 + P2-3(4) on a 2-slide deck with duplicated content image
    deck_dir = tmp_path / "r2-deck"
    media_dir = deck_dir / "media"
    media_dir.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", (300, 200), (60, 120, 180)).save(media_dir / "dup.png")
    deck = DeckBuilder("R2 回归验证", theme="mckinsey-navy")
    s1 = deck.add_slide("01_first.page", notes="第一页")
    s1.add_text([48, 42, 600, 34], "第一页首用配图不应标复用", font_size=22, color="$text", bold=True, role="title")
    s1.add_image([48, 120, 300, 200], "media/dup.png", fit="cover")
    s2 = deck.add_slide("02_second.page", notes="第二页")
    s2.add_text([48, 42, 600, 34], "第二页二次复用配图应标复用", font_size=22, color="$text", bold=True, role="title")
    s2.add_image([48, 120, 300, 200], "media/dup.png", fit="cover")
    deck.save(deck_dir, manifest_name="r2.pptd")

    # P2-3(4): first-use exemption
    res_dup = score_deck(deck_dir, genre="consulting")
    assert "复用正文图" not in res_dup["slides"][0]["notes"]
    assert "复用正文图" in res_dup["slides"][1]["notes"]

    # P2-1: fabricated P99 rejected under --strict-evidence, warned otherwise
    va_fab = "A1=5@P99:编造页码,A2=8,A3=7,A4=8,A5=8,B1=8,B2=8,B3=8,B4=7,B5=8,B6=5"
    with pytest.raises(ValueError, match="P99"):
        score_deck(deck_dir, genre="consulting", rubric="v3", visual_scores=va_fab, strict_evidence=True)
    res_warn = score_deck(deck_dir, genre="consulting", rubric="v3", visual_scores=va_fab, strict_evidence=False)
    assert any("P99" in a for a in res_warn["advisories"])

    # P2-2: total diff > 6 (without per-item >15%) -> certified=False; resolved with partial Judge C -> certified=True
    va_hi = "A1=6@P01:好,A2=8.5,A3=7,A4=8.5,A5=8.5,B1=8,B2=8,B3=8,B4=7.5,B5=8,B6=5.5"  # 83.5
    vb_lo = "A1=5@第2页:一般,A2=7.5,A3=6,A4=7.5,A5=7.5,B1=7,B2=7,B3=7,B4=6.5,B5=7,B6=4.5"  # 72.5 (diff 11 > 6)
    res_unres = score_deck(deck_dir, genre="consulting", rubric="v3", visual_scores=va_hi, visual_scores_b=vb_lo, strict_evidence=True)
    assert res_unres["certified"] is False and "待仲裁" in res_unres["grade"]
    res_fixed = score_deck(deck_dir, genre="consulting", rubric="v3", visual_scores=va_hi, visual_scores_b=vb_lo, visual_scores_c="B5=7.5@P02:折中", strict_evidence=True)
    assert res_fixed["certified"] is True and res_fixed["totalScore"] is not None



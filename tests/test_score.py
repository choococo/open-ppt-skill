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


def test_solution_quality_s1_to_s7_and_business_layouts(tmp_path: Path) -> None:
    # 1. Construct a thin baseline-like deck reproducing all 7 defects (S1..S7)
    bad_dir = tmp_path / "thin-solution"
    media_dir = bad_dir / "media"
    media_dir.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", (420, 540), (60, 80, 110)).save(media_dir / "photo.png")

    bad = DeckBuilder("薄弱方案回归样例", theme="mckinsey-navy")
    # P01 cover (exempt from S2/S3)
    c1 = bad.add_slide("01_cover.page", page_type="cover", notes="封面备注")
    c1.add_text([48, 120, 420, 60], "安全验收方案", font_size=36, color="$text", bold=True, role="title")
    c1.add_image([540, 0, 420, 540], "media/photo.png", fit="cover")

    # P02: half-page photo + short text + orphan CJK title wrap + IP hidden in notes (S2, S3, S5, S7)
    c2 = bad.add_slide("02_photo1.page", notes="示例主机 192.0.2.10 与 192.0.2.11 在 10:15 发现异常，但正文未写出。")
    c2.add_text([48, 54, 448, 96], "配送平台明天上线，材料齐了吗？", font_size=32, color="$text", bold=True, role="title")
    c2.add_text([48, 200, 400, 80], "核对接入清单与基本材料。", font_size=13, color="$text", role="body")
    c2.add_image([540, 0, 420, 540], "media/photo.png", fit="cover")

    # P03: second half-page photo + short text + case verdict without mock disclosure (S2, S3, S4)
    c3 = bad.add_slide("03_photo2.page", notes="备注")
    c3.add_text([48, 54, 448, 96], "审核案例结论未通过", font_size=26, color="$text", bold=True, role="title")
    c3.add_text([48, 200, 400, 80], "案例中主机 10.1.1.8 检查未通过。", font_size=13, color="$text", role="body")
    c3.add_image([540, 0, 420, 540], "media/photo.png", fit="cover")

    # P04: names-only check table (S1)
    c4 = bad.add_slide("04_names.page", notes="目录")
    c4.add_chrome(kicker="LIST", title="全部检查项总览", footer_left="测试", page_num="04 / 05")
    c4.add_table(
        [48, 120, 864, 260],
        rows=[
            ["分组", "检查项"],
            ["资产", "IP资产录入"],
            ["接入", "4A代填登录"],
            ["账号", "账号自动冻结"],
            ["日志", "关键操作日志"],
            ["检测", "漏洞扫描"],
        ],
    )

    # P05: sparse 2-data-row table stretched to 294px (S6)
    c5 = bad.add_slide("05_sparse.page", notes="稀疏表")
    c5.add_chrome(kicker="TABLE", title="简表占满整页", footer_left="测试", page_num="05 / 05")
    c5.add_table([54, 182, 852, 294], rows=[["项", "说明", "状态"], ["基线", "合规", "通过"], ["漏扫", "达标", "通过"]])
    bad.save(bad_dir, manifest_name="bad.pptd")

    res_bad = score_deck(bad_dir, genre="consulting")
    sq = res_bad["solutionQuality"]
    assert sq["enabled"] is True and sq["summaryStatus"] in ("WARN", "FAIL")
    smap = {c["id"]: c for c in sq["checks"]}
    assert "P04" in smap["S1"]["pages"]
    assert "P02" in smap["S2"]["pages"] and "P03" in smap["S2"]["pages"]
    assert "P02" in smap["S3"]["pages"]
    assert "P03" in smap["S4"]["pages"]
    assert "P02" in smap["S5"]["pages"]
    assert "P05" in smap["S6"]["pages"]
    assert "P02" in smap["S7"]["pages"]

    # Keynote genre must be exempt from solution-mode checks
    res_keynote = score_deck(bad_dir, genre="keynote")
    assert res_keynote["solutionQuality"]["exempt"] is True

    # 2. Verify all 5 new business layout builders produce clean, valid PPTD pages passing S1..S7
    good_dir = tmp_path / "good-solution"
    good = DeckBuilder("高密客户方案样稿", theme="mckinsey-navy")
    g1 = good.add_slide("01_matrix.page", notes="检查项矩阵")
    g1.add_chrome(kicker="01 · MATRIX", title="四项核心检查均明确材料、核验点与判定结果", footer_left="方案", page_num="01 / 05")
    g1.add_check_matrix(
        ["检查项", "所需材料", "具体核验点", "判定结果"],
        [
            ["IP 资产", "1-15 张平台截图", "识别平台标识并提取 IP 与清单求差集", "missing_ips 为空即通过"],
            ["4A 代填", "应用属性与访问截图", "核验单点协议=网管协议且系统名/URL一致", "双校验通过即 success"],
            ["前台日志", "日志查询与明细截图", "跨图汇聚时间、账号、来源 IP 三要素", "三要素齐全即通过"],
            ["漏洞扫描", "JS/HTML 报告 ZIP", "多包按 IP 取优合并并核验高中危=0", "无漏扫且高中危=0 通过"],
        ],
        column_widths=[0.16, 0.24, 0.34, 0.26],
        summary="14 项能力均采用原生结构化输出，明确缺失材料与复核依据。",
    )
    g2 = good.add_slide("02_ev.page", notes="证据与结论")
    g2.add_chrome(kicker="02 · EVIDENCE", title="4A 代填核验通过视觉与程序双重比对拦截错配", footer_left="方案", page_num="02 / 05")
    g2.add_evidence_verdict_split(
        left_title="客户提交材料（脱敏模拟）",
        evidence_items=[("系统标识", "客户服务平台 / 198.51.100.25"), ("截图提取", "单点协议=CAS协议，地址=198.51.100.99")],
        right_title="智能体审核结论",
        verdict_badge="FAIL",
        findings=[("核验点 1", "单点协议非网管协议"), ("核验点 2", "系统名与地址均不匹配")],
        remediation="更正 4A 协议配置并补传含基础属性与访问信息的完整截图。",
    )
    g3 = good.add_slide("03_flow.page", notes="跨材料流程")
    g3.add_chrome(kicker="03 · FLOW", title="多包复测自动按主机取优并兜底资产漏扫", footer_left="方案", page_num="03 / 05")
    g3.add_cross_material_flow(
        [
            {"step": "STEP 01", "title": "安全解压校验", "body": "防炸弹与格式探测", "output": "识别 JS/HTML"},
            {"step": "STEP 02", "title": "逐包解析提取", "body": "提取超/高/中/低危数", "output": "scan_ips_info"},
            {"step": "STEP 03", "title": "按 IP 取优合并", "body": "复测覆盖初扫记录", "output": "risk_data 汇总"},
            {"step": "STEP 04", "title": "差集判定交付", "body": "比对 ip_list 定位漏扫", "output": "AlgorithmResult"},
        ],
        bottom_note="复测无需整网重扫，支持多 ZIP 自动合并并隔离不适配模版。",
    )
    g4 = good.add_slide("04_pf.page", notes="通过与未通过对比")
    g4.add_chrome(kicker="04 · CASE", title="前台日志审计通过跨图汇聚精准定位缺失字段", footer_left="方案", page_num="04 / 05")
    g4.add_pass_fail_case(
        case_meta="脱敏模拟案例 · 8.6.3 前台日志（POST /log-manager/frontend-log/by-file）",
        fail_block={"title": "未通过样例", "status": "FAIL", "rows": [("提交材料", "2 张截图仅含时间与账号"), ("判定依据", "缺来源 IP 检索或字段列")]},
        pass_block={"title": "整改后通过样例", "status": "PASS", "rows": [("提交材料", "补齐来源 IP 列与筛选栏"), ("判定依据", "时间/账号/IP 三要素齐全")]},
    )
    g5 = good.add_slide("05_result.page", notes="审核结果样例")
    g5.add_chrome(kicker="05 · SAMPLE", title="结构化审核单直接驱动客户补证与复测闭环", footer_left="方案", page_num="05 / 05")
    g5.add_audit_result_sample(
        header_meta=[("检查项编码", "8.9.3 漏洞扫描"), ("接口状态", "status: fail"), ("复测取优", "2/3 主机达标")],
        status_label="需补扫复测",
        findings=["203.0.113.1 复测后高中危清零", "203.0.113.2 扫描无高中危漏洞"],
        missing_items=["缺扫资产：203.0.113.3"],
        next_actions=["仅对缺失主机补扫并上传补充 ZIP"],
    )
    good.save(good_dir, manifest_name="good.pptd")

    res_good = score_deck(good_dir, genre="consulting")
    assert res_good["summary"]["errors"] == 0
    assert res_good["solutionQuality"]["summaryStatus"] == "PASS"
    md_good = format_markdown_report(res_good)
    assert "客户方案内容质量检查" in md_good


def test_solution_layout_registry_s0_slots_and_s8_coverage_plan(tmp_path: Path) -> None:
    import yaml
    from openppt.layout import SOLUTION_LAYOUT_REGISTRY

    assert set(SOLUTION_LAYOUT_REGISTRY.keys()) == {"SOL-01", "SOL-02", "SOL-03", "SOL-04", "SOL-05", "SOL-06"}

    deck_dir = tmp_path / "plan-deck"
    deck = DeckBuilder("版式登记与覆盖表测试", theme="mckinsey-navy")
    # Slide 1: SOL-01 capability panorama (valid)
    p1 = deck.add_slide("01_panorama.page", notes="能力全景")
    p1.add_chrome(kicker="01 · PANORAMA", title="四大环节全面覆盖客户上线验收问题", footer_left="测试", page_num="01 / 02")
    p1.add_capability_panorama(
        [
            {"code": "01", "stage": "资产与接入", "agents": "8.1.1 IP 资产 · 8.4.4 4A 代填", "question": "确认纳管主机与单点协议合规"},
            {"code": "02", "stage": "日志与检测", "agents": "8.6.3 前台日志 · 8.9.3 漏洞扫描", "question": "确认可追溯三要素与高中危清零"},
        ],
        summary="全部 4 项核心能力均已映射到客户验收环节。",
    )
    p1.set_solution_meta(check_items=["8.1.1", "8.4.4"])

    # Slide 2: intentionally declare SOL-02 with missing required slot `verify_points` + advice-only table
    p2 = deck.add_slide("02_incomplete.page", notes="不完整页")
    p2.add_chrome(kicker="02 · CHECK", title="访问控制检查项复核建议", footer_left="测试", page_num="02 / 02")
    p2.add_table(
        [48, 110, 864, 150],
        rows=[
            ["智能体", "现有材料", "复核建议"],
            ["4A 代填登录", "首页截图", "补充登录过程截图"],
            ["账号自动冻结", "冻结列表", "补充策略截图"],
        ],
    )
    p2.set_solution_meta(layout_id="SOL-02", filled_slots=["materials", "output"], check_items=["8.4.4"])
    deck.save(deck_dir, manifest_name="plan.pptd")

    # Plan lists 8.1.1, 8.4.4 (covered) and 8.9.3 (uncovered!)
    plan_file = deck_dir / "solution-plan.yaml"
    plan_file.write_text(
        yaml.safe_dump(
            {
                "checklist": [
                    {"code": "8.1.1", "name": "IP 资产录入", "status": "已实现", "materials": "1-15张截图", "verifyPoints": "IP差集", "output": "missing_ips"},
                    {"code": "8.4.4", "name": "4A 代填登录", "status": "已实现", "materials": "4A配置截图", "verifyPoints": "网管协议+地址比对", "output": "status"},
                    {"code": "8.8.5", "name": "数据安全应急预案", "status": "已实现", "materials": "Word预案", "verifyPoints": "前4核心维度必过", "output": "缺失维度清单"},
                ]
            },
            allow_unicode=True,
        ),
        encoding="utf-8",
    )

    res = score_deck(deck_dir, genre="report")
    smap = {c["id"]: c for c in res["solutionQuality"]["checks"]}
    assert "P02" in smap["S0"]["pages"]  # missing verify_points slot on SOL-02
    assert "P02" in smap["S1"]["pages"]  # advice-only table without verify points
    assert smap["S8"]["status"] == "FAIL" and any("8.8.5" in x for x in smap["S8"]["pages"])
    md = format_markdown_report(res)
    assert "检查项覆盖表" in md and "8.8.5" in md


def test_reading_rhythm_s9_and_case_evidence_relation_s10(tmp_path: Path) -> None:
    """Verify S9 detects consecutive visual compositions by actual screen elements and S10 checks case evidence->verdict links."""
    deck_dir = tmp_path / "rhythm-case-deck"
    deck = DeckBuilder("阅读节奏与案例证据校验测试", theme="mckinsey-navy")

    # P01 & P02: two consecutive native tables (no solutionMeta!) -> must trigger S9
    for idx in (1, 2):
        s = deck.add_slide(f"0{idx}_tbl.page", notes=f"连续表格页 {idx}")
        s.add_chrome(kicker=f"0{idx} · TABLE", title=f"连续检查项明细表格第{idx}页", footer_left="测试", page_num=f"0{idx} / 03")
        s.add_table(
            [48, 110, 864, 240],
            rows=[
                ["检查项", "所需材料", "核验点", "判定结果"],
                ["8.1.1 IP 资产", "平台截图", "识别平台标识并求 IP 差集", "missing_ips 为空即通过"],
                ["8.4.4 4A 代填", "4A 配置截图", "单点协议=网管协议且 URL 一致", "双校验通过即 success"],
                ["8.6.3 前台日志", "日志查询截图", "跨图汇聚时间/账号/来源IP", "三要素齐全即通过"],
            ],
        )

    # P03: Case slide with verdict but NO recognizable evidence/disclosure and NO visual connector -> must trigger S10
    p3 = deck.add_slide("03_weak_case.page", notes="弱案例页")
    p3.add_chrome(kicker="03 · CASE", title="案例一：登录异常复核未通过", footer_left="测试", page_num="03 / 03")
    p3.add_shape([48, 112, 410, 300], shape_name="roundRect", fill="$surface", border_color="$border")
    p3.add_text([64, 130, 378, 120], "背景：客户提交了常规验收材料，整体情况一般。", font_size=12, color="$text", role="body")
    p3.add_shape([486, 112, 426, 300], shape_name="roundRect", fill="$bg", border_color="$primary")
    p3.add_text([502, 130, 394, 120], "审核结论：未通过，请重新检查并完善相关说明。", font_size=12, color="$text", role="body")

    deck.save(deck_dir, manifest_name="rhythm.pptd")
    res = score_deck(deck_dir, genre="report")
    smap = {c["id"]: c for c in res["solutionQuality"]["checks"]}
    assert smap["S9"]["status"] in ("WARN", "FAIL")
    assert "P01" in smap["S9"]["pages"] and "P02" in smap["S9"]["pages"]
    assert "表格" in smap["S9"]["reason"] and "P02" in smap["S9"]["suggestion"]
    assert smap["S10"]["status"] == "FAIL" and "P03" in smap["S10"]["pages"]
    assert "证据→结论" in smap["S10"]["reason"]
    md = format_markdown_report(res)
    assert "实际画面阅读节奏序列" in md

    # Verify S9 also catches A-B-A-B-A alternation & single-composition dominance (>35%)
    abab_dir = tmp_path / "abab-deck"
    abab = DeckBuilder("机械交替测试", theme="mckinsey-navy")
    for idx in range(1, 7):
        s = abab.add_slide(f"0{idx}_p.page", notes=f"页 {idx}")
        s.add_chrome(kicker=f"0{idx}", title=f"第{idx}页常规内容展示", footer_left="测试", page_num=f"0{idx} / 06")
        if idx % 2 == 1:
            s.add_table([48, 110, 864, 240], rows=[["项", "材料", "核验", "结果"], ["A", "截图", "核验点", "通过"], ["B", "文档", "核验点", "通过"], ["C", "ZIP", "核验点", "通过"]])
        else:
            s.add_shape([48, 112, 410, 300], shape_name="roundRect", fill="$surface", border_color="$border")
            s.add_shape([486, 112, 426, 300], shape_name="roundRect", fill="$bg", border_color="$border")
            s.add_text([64, 130, 378, 80], "左栏详细说明核验点与材料要求，确保独立阅读完整清晰。", font_size=11.5, color="$text", role="body")
            s.add_text([502, 130, 394, 80], "右栏详细说明判定结果与补证建议，确保独立阅读完整清晰。", font_size=11.5, color="$text", role="body")
    abab.save(abab_dir, manifest_name="abab.pptd")
    res_abab = score_deck(abab_dir, genre="report")
    s9_abab = {c["id"]: c for c in res_abab["solutionQuality"]["checks"]}["S9"]
    assert s9_abab["status"] == "FAIL" and ("机械交替" in s9_abab["reason"] or "占比" in s9_abab["reason"])


def test_swiss_editorial_themes_hairline_layouts_and_framer(tmp_path: Path) -> None:
    """Verify 8 new Swiss/Editorial themes, 4 frameless hairline layouts, and pure-Python screenshot framer."""
    import json
    from PIL import Image
    from openppt.engine import validate_pptd
    from openppt.framer import frame_screenshot

    palettes_file = Path(__file__).resolve().parents[1] / "src" / "openppt" / "engine" / "assets" / "palettes.json"
    palettes = json.loads(palettes_file.read_text(encoding="utf-8"))["themes"]
    for tid in ("swiss-ikb", "swiss-safety-orange", "swiss-lemon", "swiss-lime-ink", "editorial-ink", "editorial-indigo", "editorial-forest", "editorial-kraft"):
        assert tid in palettes, f"Missing theme: {tid}"
    assert palettes["swiss-lemon"]["colors"]["accent"] == "#FFD500"
    assert palettes["swiss-lemon"]["colors"]["accentInk"] == "#7A5F00"
    assert palettes["swiss-lemon"]["colors"]["accentOn"] == "#0A0A0A"

    raw_img = tmp_path / "raw_ui.png"
    Image.new("RGB", (800, 500), "#1E3A8A").save(raw_img)
    framed = frame_screenshot(raw_img, tmp_path / "framed_21x9.png", ratio="21:9", style="swiss-ikb", alignment="top-left")
    framed_ed = frame_screenshot(raw_img, tmp_path / "framed_ed.png", ratio="16:10", style="editorial-paper")
    with Image.open(framed) as im:
        assert im.size == (1680, 720)
    with Image.open(framed_ed) as im2:
        assert im2.size == (1600, 1000)

    deck_dir = tmp_path / "swiss-deck"
    deck = DeckBuilder("瑞士国际主义无框样张", theme="swiss-ikb")
    (deck_dir / "media").mkdir(parents=True, exist_ok=True)
    frame_screenshot(raw_img, deck_dir / "media" / "hero.png", ratio="21:9", style="swiss-grid")

    s0 = deck.add_slide("00_cover.page", notes="全出血克莱因蓝封面")
    s0.add_swiss_cover("瑞士国际主义\n原生 PPTX 样张", kicker="SWISS INTERNATIONAL · IKB #002FA7", subtitle="全出血高饱和锚点色封面 + 零圆角发丝线排版。", meta_left="OpenPPT v2", meta_right="100% 纯 Python")

    s1 = deck.add_slide("01_statement.page", notes="瑞士风大字宣言")
    s1.add_chrome(kicker="01 · STATEMENT", title="瑞士国际主义核心原则", footer_left="Swiss IKB", page_num="01 / 04")
    s1.add_swiss_statement(
        "少即是多：用 1 条发丝线、1 个高饱和锚点色和极致字号对比取代满屏灰框卡片。",
        kicker="SWISS INTERNATIONAL STYLE",
        accent_tag="IKB #002FA7",
        subtext="直击事实、数据与逻辑，零装饰性圆角卡片，天然压低视觉噪音。",
        footnote="OpenPPT · 瑞士克莱因蓝预设\n100% 原生可编辑 OOXML",
    )

    s2 = deck.add_slide("02_kpi.page", notes="瑞士风 KPI 竖塔")
    s2.add_chrome(kicker="02 · KPI TOWER", title="零圆角框的发丝线指标竖塔", footer_left="Swiss IKB", page_num="02 / 04")
    s2.add_swiss_kpi_tower(
        [
            ("0%", "圆角卡片占比", "彻底告别千篇一律的圆角灰框卡片墙，靠网格与发丝线建立呼吸感。"),
            ("31 套", "内置语义主题", "新增瑞士风 4 套与电子杂志风 4 套，OpenPPT Studio 一键实时换肤。"),
            ("21:9", "无损截图装裱", "纯 Python Pillow 程序化装裱原图，保真不重画文字且画幅统一。"),
        ],
        footnote="数据来源：open-ppt-skill 现网源码统计",
    )

    s3 = deck.add_slide("03_duo.page", notes="瑞士风发丝线双栏")
    s3.add_chrome(kicker="03 · DUO HAIRLINE", title="传统圆角卡片 vs 瑞士发丝线排版对比", footer_left="Swiss IKB", page_num="03 / 04")
    s3.add_swiss_duo_hairline(
        left_label="BEFORE · 传统 AI 卡片墙",
        left_title="满屏圆角灰框与装饰底栏",
        left_items=[
            ("视觉噪音高", "每页 4–6 个灰框嵌套，视线无主次焦点"),
            ("构图高度趋同", "表格与双栏卡片机械交替，缺乏呼吸感"),
        ],
        right_label="AFTER · 瑞士国际主义",
        right_title="发丝线网格 + 单一克莱因蓝锚点",
        right_items=[
            ("3 秒锁定主焦点", "40pt 锚点色大字 + 1.5px 顶线一秒抓住视线"),
            ("零边框负担", "用留白与细线分组，信息密度与高级感兼得"),
        ],
    )

    s4 = deck.add_slide("04_hero.page", notes="21:9 宽图主视觉")
    s4.add_chrome(kicker="04 · WIDE HERO", title="21:9 宽幅装裱主图与底部三栏发丝线论述", footer_left="Swiss IKB", page_num="04 / 04")
    s4.add_swiss_wide_hero(
        "media/hero.png",
        image_caption="图注：openppt frame 纯 Python 装裱输出（21:9 swiss-grid，100% 像素保真）",
        columns=[
            ("01 保真不重画", "程序化等比缩放 + 主题底纹 + 柔和阴影，界面文字零失真。"),
            ("02 搜不到就不用", "最多联网检索 2 次免版权图，无图时自动退化为纯色大字横幅。"),
            ("03 原生可编辑", "导出 100% 原生 PPTX 矢量线条与文本框，PowerPoint 随时可改。"),
        ],
    )

    s5 = deck.add_slide("05_closing.page", notes="50/50 黑白对切收尾")
    s5.add_swiss_split_closing(
        "少一分装饰框，\n多十分信息秩序。",
        right_items=[("一键换肤", "Studio 内置 31 套语义主题实时预览"), ("无损装裱", "openppt frame 纯 Python 保持文字锐利")],
        footnote="OpenPPT · 100% 本地纯 Python",
    )

    manifest = deck.save(deck_dir, manifest_name="swiss.pptd")
    val = validate_pptd.validate(manifest)
    assert val["errors"] == 0
    assert val["designAudit"]["boxedCardPageRatio"] == 0.0


def test_delivery_gate_blocks_content_fail_and_uncompleted_visual(tmp_path: Path) -> None:
    """Reproduce 'validate 100 + hygiene PASS + content FAIL + 待看图' and verify deliveryStatus=PENDING_REVIEW."""
    deck_dir = tmp_path / "gate-repro"
    deck = DeckBuilder("交付门禁复现测试", theme="mckinsey-navy")
    for idx in (1, 2, 3):
        s = deck.add_slide(f"0{idx}_t.page", notes=f"连续表 {idx}")
        s.add_chrome(kicker=f"0{idx}", title=f"第{idx}页检查项明细", footer_left="测试", page_num=f"0{idx} / 03")
        s.add_table(
            [48, 110, 864, 240],
            rows=[
                ["检查项", "材料", "核验点", "结果"],
                ["8.1.1", "截图", "IP 差集比对", "missing_ips 为空即过"],
                ["8.4.4", "4A截图", "网管协议+地址匹配", "双校验通过即过"],
                ["8.6.3", "日志截图", "时间/账号/IP三要素", "齐全即过"],
            ],
        )
    deck.save(deck_dir, manifest_name="repro.pptd")
    res = score_deck(deck_dir, genre="report")
    assert res["gateStatus"] == "PASS"
    assert res["solutionQuality"]["summaryStatus"] == "FAIL"
    assert res["deliveryStatus"] == "PENDING_REVIEW"
    assert any("内容检查 FAIL" in b for b in res["deliveryBlockers"])
    assert any("视觉质量分" in b for b in res["deliveryBlockers"])
    assert any(pf["id"] == "S9" for pf in res["topFixes"])
    md = format_markdown_report(res)
    assert "PENDING_REVIEW" in md


def test_rich_composable_builders_wireframes_and_semantic_badges(tmp_path: Path) -> None:
    """Verify 5 wireframe modes, 5 new composite/multi-image builders, shadow, and auto danger/success badges."""
    from PIL import Image
    from openppt.engine import validate_pptd

    deck_dir = tmp_path / "rich-builders"
    (deck_dir / "media").mkdir(parents=True, exist_ok=True)
    for fn in ("hero.png", "t1.png", "t2.png"):
        Image.new("RGB", (640, 400), "#1E3A8A").save(deck_dir / "media" / fn)

    deck = DeckBuilder("丰富组件与多图线框测试", theme="mckinsey-navy")

    s1 = deck.add_slide("01_before_after.page", notes="痛点到升级对比")
    s1.add_chrome(kicker="01", title="痛点现状到智能核验升级对比", footer_left="测试", page_num="01 / 06")
    s1.add_before_after_split(
        before_title="人工逐张翻图核验",
        before_points=["耗时且易遗漏漏扫 IP", "无统一结构化审核意见单"],
        after_title="智能体异步自动核验",
        after_points=["程序硬校验 IP 差集零漏扫", "自动输出 AlgorithmResult 审核单"],
        transitions=["IP 差集兜底", "多包按 IP 取优"],
    )

    s2 = deck.add_slide("02_feature_detail.page", notes="非对称 1:2 特性详情")
    s2.add_chrome(kicker="02", title="非对称锚点柱与无框发丝线要点", footer_left="测试", page_num="02 / 06")
    s2.add_feature_detail_split(
        anchor_kicker="CORE ENGINE",
        anchor_headline="14 项能力\n100% 源码实证",
        anchor_body="所有规则与字段均直接对齐现网代码。",
        anchor_icon="fas:shield-halved",
        details=[("图片类 7 项", "并发多模态抽取 + 程序地址比对"), ("文档类 3 项", "分章抽证 + 核心维度硬门槛"), ("扫描包 4 项", "多 ZIP 按 IP 取优合并")],
    )

    s3 = deck.add_slide("03_arch_layers.page", notes="三层架构分层图")
    s3.add_chrome(kicker="03", title="三层异步核验平台架构图", footer_left="测试", page_num="03 / 06")
    s3.add_architecture_layers([
        {"name": "接入网关层", "desc": "上传安全校验", "modules": [("图片验真", "OpenCV/5MB"), ("ZIP 防炸弹", "≤500MB/嵌套≤2")]},
        {"name": "智能核验层", "desc": "规则+语义双引擎", "modules": [("多模态抽取", "4A/日志/脱敏"), ("报告解析", "JS/HTML 模版"), ("程序硬校验", "IP 差集与取优")]},
        {"name": "交付归档层", "desc": "统一异步接口", "modules": [("HTTP 202", "task_id 队列"), ("审核意见单", "AlgorithmResult")]},
    ])

    s4 = deck.add_slide("04_hero_thumbs.page", notes="左1大右2小多图排版")
    s4.add_chrome(kicker="04", title="左主屏右双细节的多图导览排版", footer_left="测试", page_num="04 / 06")
    s4.add_hero_plus_side_thumbs(
        hero_src="media/hero.png",
        hero_title="主界面全局视图",
        hero_caption="支持 31 套语义主题实时换肤与一键导出",
        thumbs=[("media/t1.png", "细节一 · 标注图", "红绿高亮定位缺失项"), ("media/t2.png", "细节二 · 审核单", "结构化补证动作")],
    )

    s5 = deck.add_slide("05_gallery.page", notes="3列顶图展示画廊")
    s5.add_chrome(kicker="05", title="三列顶图展示画廊多图构图", footer_left="测试", page_num="05 / 06")
    s5.add_gallery_3col([
        {"src": "media/hero.png", "kicker": "CASE 01", "title": "访问控制", "body": "协议与地址双校验拦截错配。", "meta": "8.4.4 · 已实现"},
        {"src": "media/t1.png", "kicker": "CASE 02", "title": "日志追溯", "body": "跨图汇聚时间/账号/来源 IP。", "meta": "8.6.3 · 已实现"},
        {"src": "media/t2.png", "kicker": "CASE 03", "title": "漏洞扫描", "body": "多包取优合并并兜底漏扫。", "meta": "8.9.3 · 已实现"},
    ])

    s6 = deck.add_slide("06_wireframes.page", notes="3种新增纯token线框")
    s6.add_chrome(kicker="06", title="终端、报告与配置对比纯 $token 线框", footer_left="测试", page_num="06 / 06")
    s6.add_wireframe("terminal-cli", [48, 108, 416, 174])
    s6.add_wireframe("audit-report", [496, 108, 416, 174])
    s6.add_wireframe("split-diff", [48, 296, 864, 176])

    manifest = deck.save(deck_dir, manifest_name="rich.pptd")
    val = validate_pptd.validate(manifest)
    assert val["errors"] == 0


def test_ssrf_guard_blocks_private_and_loopback_urls() -> None:
    """Verify ppd2pptx SSRF guard blocks file://, localhost, loopback, and cloud metadata IPs."""
    from openppt.engine.ppd2pptx import BuildContext

    ctx = BuildContext.__new__(BuildContext)
    for bad_url in (
        "file:///etc/passwd",
        "http://127.0.0.1:55173/api/health",
        "http://localhost/admin",
        "http://169.254.169.254/latest/meta-data/",
        "http://10.0.0.1/internal.png",
        "http://192.168.1.1/router.png",
    ):
        assert ctx._is_safe_public_url(bad_url) is False











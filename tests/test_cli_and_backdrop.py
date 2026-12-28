"""Tests for unified CLI commands and validate_pptd hybrid SVG backdrop handling."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

from PIL import Image

from openppt import cli
from openppt.engine import validate_pptd


def test_cli_init_validate_export_import_roundtrip(tmp_path: Path, capsys):
    deck_dir = tmp_path / "my_deck"
    rc = cli.main(["init", "-t", "consulting-clean", "-o", str(deck_dir), "--title", "Smoke Deck", "--json"])
    assert rc == 0
    init_out = json.loads(capsys.readouterr().out)
    assert init_out["ok"] is True

    rc = cli.main(["validate", str(deck_dir), "--design", "--json"])
    assert rc == 0
    val_out = json.loads(capsys.readouterr().out)
    assert val_out["ok"] is True
    assert val_out["designAudit"]["score"] >= 80

    pptx_path = tmp_path / "smoke.pptx"
    rc = cli.main(
        ["export", str(deck_dir), "-o", str(pptx_path), "--transition", "morph", "--offline", "--force", "--json"]
    )
    assert rc == 0
    exp_out = json.loads(capsys.readouterr().out)
    assert exp_out["ok"] is True and pptx_path.is_file() and pptx_path.stat().st_size > 1000

    reimport_dir = tmp_path / "reimported"
    rc = cli.main(["import-pptx", str(pptx_path), "-o", str(reimport_dir)])
    assert rc == 0
    assert list(reimport_dir.glob("*.pptd"))


def test_skill_zero_install_runner_works_without_node(tmp_path: Path):
    runner = Path(__file__).resolve().parents[1] / "skills" / "open-ppt" / "scripts" / "run_openppt.py"
    env = {"PATH": "/usr/bin:/bin"}
    proc = subprocess.run(
        [sys.executable, str(runner), "init", "--list-templates", "--json"],
        capture_output=True,
        text=True,
        env=env,
        check=True,
    )
    data = json.loads(proc.stdout)
    assert "consulting-clean" in data["templates"]
    assert len(data["templates"]) >= 8


def test_validate_pptd_hybrid_svg_backdrop_no_false_positives(tmp_path: Path):
    """Large textless SVG backdrop under native white text must NOT trigger LowWhitespace or LowTextContrast."""
    media = tmp_path / "media"
    pages = tmp_path / "pages"
    media.mkdir()
    pages.mkdir()

    (media / "backdrop_3d.svg").write_text(
        '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 960 408">'
        '<rect x="40" y="40" width="880" height="328" rx="16" fill="$primary"/></svg>',
        encoding="utf-8",
    )
    (tmp_path / "deck.pptd").write_text(
        """title: "Hybrid Backdrop Test"
canvas:
  width: 960
  height: 540
theme:
  colors:
    bg: "#FFFFFF"
    text: "#0F172A"
    primary: "#1E3A8A"
pages:
  - pages/01.page
""",
        encoding="utf-8",
    )
    (pages / "01.page").write_text(
        """pageType: content
background:
  type: solid
  color: $bg
elements:
  - elementId: title
    elementType: text
    bounds: [48, 28, 600, 40]
    content:
      text: "Product Panorama"
      fontSize: 24
      color: $text
  - elementId: bg_svg
    elementType: image
    isBackdrop: true
    bounds: [0, 86, 960, 408]
    src: media/backdrop_3d.svg
  - elementId: overlay_label
    elementType: text
    bounds: [120, 180, 320, 36]
    content:
      text: "Native Editable White Label"
      fontSize: 14
      color: $bg
""",
        encoding="utf-8",
    )

    report = validate_pptd.validate(tmp_path / "deck.pptd")
    assert report["ok"] is True
    codes = [i["code"] for i in report["issues"]]
    assert "LowTextContrast" not in codes
    audit_codes = [s["code"] for s in report["designAudit"]["suggestions"]]
    assert "LowWhitespace" not in audit_codes


def test_photo_contrast_uses_visible_region_and_layer_order(tmp_path: Path):
    (tmp_path / "deck.pptd").write_text(
        'size: [100, 100]\ntheme: {colors: {label: "#FFFFFF"}}\npages: [01.page]\n', encoding="utf-8"
    )
    photo = Image.new("RGB", (200, 100), "black")
    photo.paste("white", (100, 0, 200, 100))
    photo.save(tmp_path / "photo.png")
    image = {"elementType": "image", "src": "photo.png", "bounds": [0, 0, 100, 100], "isBackdrop": True}
    label = {"elementType": "text", "content": {"text": "Label", "color": "$label", "fontSize": 14}}
    dark = dict(label, elementId="dark", bounds=[5, 40, 30, 20])
    light = dict(label, elementId="light", bounds=[65, 40, 30, 20])
    card = {"elementType": "shape", "bounds": [60, 30, 40, 40], "fill": {"type": "solid", "color": "#000"}}

    def warnings(elements, background=None):
        page = {"background": background, "elements": elements}
        (tmp_path / "01.page").write_text(json.dumps(page), encoding="utf-8")
        report = validate_pptd.validate(tmp_path)
        assert report["ok"]
        return [i["location"] for i in report["issues"] if i["code"] == "LowTextContrast"]

    assert warnings([image, dark, light]) == ["01.page::light.color"]
    assert warnings([image, dark, card, light]) == []
    assert warnings([dark, light], {"type": "image", "src": "photo.png", "crop": {"left": 0.5}}) == [
        "01.page::dark.color", "01.page::light.color"
    ]
    contain = dict(image, fit={"mode": "contain"})
    assert warnings([contain, dict(dark, bounds=[5, 5, 30, 10])]) == ["01.page::dark.color"]
    assert warnings([dict(image, fit={"mode": "fill"}, crop={"right": 0.5}), light]) == []

"""Regression tests for openppt build single-pass pipeline, incremental page hashing, and fetch-image guards."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from openppt import cli
from openppt.fetcher import _download_and_save, classify_license


def test_classify_license_tiers_and_blocks():
    assert classify_license("CC0 1.0") == "no-attribution"
    assert classify_license("Public Domain") == "no-attribution"
    assert classify_license("Pexels License") == "no-attribution"
    assert classify_license("CC BY 4.0") == "attribution-required"
    assert classify_license("by-sa") == "attribution-required"
    # Commercial/derivative restrictions must be rejected
    assert classify_license("CC BY-NC 4.0") is None
    assert classify_license("CC BY-ND 4.0") is None
    assert classify_license("All Rights Reserved") is None
    assert classify_license("") is None


def test_fetcher_blocks_ssrf_urls(tmp_path: Path):
    dest = tmp_path / "evil.jpg"
    with pytest.raises(ValueError, match="Blocked unsafe image URL"):
        _download_and_save("http://127.0.0.1:8080/secret.jpg", dest)
    with pytest.raises(ValueError, match="Blocked unsafe image URL"):
        _download_and_save("http://169.254.169.254/latest/meta-data/", dest)
    with pytest.raises(ValueError, match="Blocked unsafe image URL"):
        _download_and_save("file:///etc/passwd", dest)


def test_openppt_build_single_pass_and_page_hash_stability(tmp_path: Path, capsys):
    deck_dir = tmp_path / "demo-build"
    assert cli.main(["init", "-t", "consulting-clean", "-o", str(deck_dir), "--title", "Build Test"]) == 0
    capsys.readouterr()

    rc = cli.main(["build", str(deck_dir), "--no-render", "--json"])
    assert rc == 0
    captured = json.loads(capsys.readouterr().out)
    assert captured["ok"] is True
    assert captured["slides"] == 3
    assert Path(captured["pptx"]).is_file()
    assert Path(captured["report"]).is_file()

    manifest = Path(captured["manifest"])
    g1, h1 = cli._compute_page_hashes(manifest)
    g2, h2 = cli._compute_page_hashes(manifest)
    assert g1 == g2
    assert h1 == h2

    # Modifying page 2 should only change page 2's hash
    p2 = deck_dir / h1[1][0]
    p2.write_text(p2.read_text(encoding="utf-8") + "\n# changed\n", encoding="utf-8")
    g3, h3 = cli._compute_page_hashes(manifest)
    assert g3 == g1
    assert h3[0][1] == h1[0][1]
    assert h3[1][1] != h1[1][1]
    assert h3[2][1] == h1[2][1]

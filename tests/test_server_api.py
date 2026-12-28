"""Integration tests for the pure-Python OpenPPT Studio HTTP server and workspace APIs."""

from __future__ import annotations

import base64
import io
import json
import os
import shutil
import threading
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any

import pytest
from PIL import Image

from openppt.server import create_studio_server
from openppt.workspace import get_templates_dir


def _http_json(
    url: str,
    *,
    method: str = "GET",
    body: dict[str, Any] | None = None,
    headers: dict[str, str] | None = None,
) -> tuple[int, dict[str, Any]]:
    data = json.dumps(body).encode("utf-8") if body is not None else None
    req_headers = {"Content-Type": "application/json"} if data is not None else {}
    if headers:
        req_headers.update(headers)
    req = urllib.request.Request(url, data=data, headers=req_headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=15) as resp:
            return resp.status, json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as err:
        raw = err.read().decode("utf-8")
        try:
            parsed = json.loads(raw)
        except ValueError:
            parsed = {"raw": raw}
        return err.code, parsed


@pytest.fixture()
def studio_env(tmp_path: Path):
    deck_dir = tmp_path / "demo_deck"
    shutil.copytree(get_templates_dir() / "consulting-clean", deck_dir)
    server = create_studio_server(host="127.0.0.1", port=0, workspace_dir=deck_dir)
    port = server.server_address[1]
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    try:
        yield f"http://127.0.0.1:{port}", deck_dir, server
    finally:
        server.shutdown()
        server.server_close()
        thread.join(timeout=3)


def test_studio_static_health_palettes_icons_and_examples(studio_env):
    base, _, _ = studio_env

    # Static index.html & adapter.js
    with urllib.request.urlopen(f"{base}/", timeout=10) as resp:
        assert resp.status == 200
        assert "text/html" in resp.headers["Content-Type"]
    with urllib.request.urlopen(f"{base}/adapter.js", timeout=10) as resp:
        assert resp.status == 200
        assert "PostMessageAdapter" in resp.read().decode("utf-8")

    # Health, palettes, examples, icons
    code, health = _http_json(f"{base}/api/health")
    assert code == 200 and health["ok"] is True and health["runtime"] == "python"

    code, pal = _http_json(f"{base}/api/palettes")
    assert code == 200 and len(pal["themes"]) >= 20

    code, ex = _http_json(f"{base}/api/examples")
    assert code == 200 and len(ex["templates"]) >= 8

    code, icons = _http_json(f"{base}/api/icons/resolve?names=fas:bolt,fas:shield-halved")
    assert code == 200
    assert icons["icons"]["fas:bolt"]["path"]
    assert icons["icons"]["fas:shield-halved"]["path"]

    code, search = _http_json(f"{base}/api/icons/search?q=cloud&limit=5")
    assert code == 200 and len(search["results"]) > 0
    assert search["total"] >= len(search["results"])

    # Bilingual Chinese synonym search + style filter + pagination
    code, zh_search = _http_json(f"{base}/api/icons/search?q=%E4%BA%91&limit=10")
    assert code == 200 and zh_search["total"] > 0
    assert any("cloud" in item["name"] for item in zh_search["results"])

    code, page1 = _http_json(f"{base}/api/icons/search?q=&style=far&limit=10&offset=0")
    code2, page2 = _http_json(f"{base}/api/icons/search?q=&style=far&limit=10&offset=10")
    assert code == 200 and code2 == 200
    assert page1["hasMore"] is True
    assert all(item["name"].startswith("far:") for item in page1["results"])
    assert page1["results"][0]["name"] != page2["results"][0]["name"]


def test_icon_search_ranks_exact_names_and_industry_terms(studio_env):
    base, _, _ = studio_env

    def search(**params):
        code, page = _http_json(f"{base}/api/icons/search?{urllib.parse.urlencode(params)}")
        assert code == 200
        return [item["name"] for item in page["results"]]

    for query, expected in {
        "消防": "fas:fire-extinguisher",
        "消防联动": "fas:fire-extinguisher",
        "监控": "fas:video",
        "告警": "fas:bell",
        "安全": "fas:shield",
        "云平台": "fas:cloud",
        "cloud": "fas:cloud",
        "AI": "fas:microchip",
    }.items():
        assert search(q=query)[0] == expected, query

    charts = search(q="图表", limit=60)
    assert charts[-1] == "fab:uncharted"
    assert search(q="图表", limit=5) + search(q="图表", offset=5, limit=60) == charts
    assert search(q="告警", style="far")[0] == "far:bell"
    assert search(q="cloud", style="fab")[0] == "fab:cloudflare"


def test_workspace_save_snapshot_restore_ai_notes_upload_and_export(studio_env):
    base, deck_dir, _ = studio_env

    # Read open workspace
    code, ws = _http_json(f"{base}/api/workspace")
    assert code == 200 and ws["open"] is True
    orig_count = len(ws["deck"]["pages"])
    assert orig_count >= 2

    # Create snapshot before mutation
    code, snap_res = _http_json(
        f"{base}/api/workspace/revisions",
        method="POST",
        body={"note": "before edit"},
    )
    assert code == 200 and snap_res["snapshot"]["id"]
    rev_id = snap_res["snapshot"]["id"]

    # Save a new page & update manifest
    new_manifest = ws["deck"]["manifestContent"].rstrip() + "\n  - pages/99_temp.page\n"
    code, save_res = _http_json(
        f"{base}/api/workspace/save",
        method="POST",
        body={
            "manifestContent": new_manifest,
            "pages": [{"path": "pages/99_temp.page", "content": "pageType: content\nelements: []\n"}],
        },
    )
    assert code == 200 and save_res["ok"] is True
    assert (deck_dir / "pages" / "99_temp.page").is_file()

    # Restore snapshot and verify newly added page is cleaned up
    code, rest = _http_json(f"{base}/api/workspace/revisions/{rev_id}/restore", method="POST", body={})
    assert code == 200 and rest["ok"] is True
    assert len(rest["deck"]["pages"]) == orig_count
    assert not (deck_dir / "pages" / "99_temp.page").exists()

    # AI notes CRUD
    code, note_res = _http_json(
        f"{base}/api/workspace/ai-notes",
        method="POST",
        body={"pagePath": "pages/01_cover.page", "instruction": "Make title punchier"},
    )
    assert code == 200 and len(note_res["notes"]) == 1
    note_id = note_res["note"]["id"]
    code, del_res = _http_json(f"{base}/api/workspace/ai-notes/{note_id}", method="DELETE")
    assert code == 200 and len(del_res["notes"]) == 0

    # Upload media & fetch it back
    buf = io.BytesIO()
    Image.new("RGB", (32, 32), (10, 80, 200)).save(buf, format="PNG")
    b64 = base64.b64encode(buf.getvalue()).decode("ascii")
    code, up = _http_json(
        f"{base}/api/workspace/upload",
        method="POST",
        body={"filename": "badge.png", "dataBase64": b64},
    )
    assert code == 200 and up["ok"] is True
    with urllib.request.urlopen(f"{base}/api/workspace/media/media/badge.png", timeout=10) as resp:
        assert resp.status == 200 and resp.headers["Content-Type"] == "image/png"

    # Validate & export morph PPTX & download
    code, val = _http_json(f"{base}/api/workspace/validate", method="POST", body={})
    assert code == 200 and val["ok"] is True and "designAudit" in val

    code, exp = _http_json(
        f"{base}/api/workspace/export",
        method="POST",
        body={"transition": "morph", "outputName": "out_test.pptx", "offline": True},
    )
    assert code == 200 and exp["ok"] is True and exp["sizeBytes"] > 1000
    with urllib.request.urlopen(f"{base}{exp['downloadUrl']}", timeout=10) as resp:
        assert resp.status == 200
        assert resp.read(2) == b"PK"


def test_csrf_and_symlink_security_guards(studio_env, tmp_path: Path):
    base, deck_dir, _ = studio_env

    # Cross-origin POST must be blocked with 403
    code, err = _http_json(
        f"{base}/api/workspace/validate",
        method="POST",
        body={},
        headers={"Origin": "https://evil.example.com"},
    )
    assert code == 403 and "forbidden" in err["error"].lower()

    code, err = _http_json(
        f"{base}/api/workspace/validate",
        method="POST",
        body={},
        headers={"Sec-Fetch-Site": "cross-site"},
    )
    assert code == 403

    # Symlink escape inside workspace must be rejected
    secret_file = tmp_path / "outside_secret.png"
    secret_file.write_bytes(b"SECRET")
    media_dir = deck_dir / "media"
    media_dir.mkdir(exist_ok=True)
    os.symlink(secret_file, media_dir / "escape.png")
    code, err = _http_json(f"{base}/api/workspace/media/media/escape.png")
    assert code == 400 and "escapes" in err["error"].lower()


def test_open_json_manifest_workspace(studio_env, tmp_path: Path):
    base, _, _ = studio_env
    json_deck = tmp_path / "json_deck"
    (json_deck / "pages").mkdir(parents=True)
    (json_deck / "deck.pptd").write_text(
        json.dumps(
            {
                "version": "v2",
                "title": "JSON Manifest Deck",
                "size": [960, 540],
                "pages": ["pages/01.page"],
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    (json_deck / "pages" / "01.page").write_text('{"pageType": "cover", "elements": []}', encoding="utf-8")

    code, res = _http_json(f"{base}/api/workspace/open", method="POST", body={"dir": str(json_deck)})
    assert code == 200 and res["open"] is True
    assert res["deck"]["title"] == "JSON Manifest Deck"
    assert len(res["deck"]["pages"]) == 1

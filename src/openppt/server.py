"""Pure-Python ThreadingHTTPServer for OpenPPT Studio (zero Node.js)."""

from __future__ import annotations

import json
import os
import queue
import re
import shutil
import subprocess
import sys
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, quote, unquote, urlparse

from openppt.workspace import WorkspaceManager, get_package_dir

CONTENT_TYPES: dict[str, str] = {
    ".css": "text/css; charset=utf-8",
    ".html": "text/html; charset=utf-8",
    ".js": "application/javascript; charset=utf-8",
    ".mjs": "application/javascript; charset=utf-8",
    ".json": "application/json; charset=utf-8",
    ".svg": "image/svg+xml",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".gif": "image/gif",
    ".webp": "image/webp",
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
}

MAX_JSON_BYTES = 25 * 1024 * 1024


def _pick_local_directory(initial_dir: Path | None = None) -> tuple[str | None, str | None]:
    """Open a native OS folder picker dialog on the local machine.

    Returns `(selected_path, error_message)`. When the user cancels, returns `(None, None)`.
    """
    init_str = str(initial_dir) if (initial_dir and initial_dir.is_dir()) else ""
    try:
        if sys.platform == "darwin":
            osa = shutil.which("osascript") or "/usr/bin/osascript"
            if init_str:
                escaped = init_str.replace("\\", "\\\\").replace('"', '\\"')
                script = f'POSIX path of (choose folder with prompt "选择本地 PPTD 项目文件夹" default location POSIX file "{escaped}")'
            else:
                script = 'POSIX path of (choose folder with prompt "选择本地 PPTD 项目文件夹")'
            proc = subprocess.run([osa, "-e", script], capture_output=True, text=True, timeout=180, check=False)
            if proc.returncode == 0 and proc.stdout.strip():
                return proc.stdout.strip().rstrip("/"), None
            if "-128" in (proc.stderr or "") or "User canceled" in (proc.stderr or ""):
                return None, None
            return None, (proc.stderr.strip() or "无法打开系统文件夹选择器")

        if sys.platform == "win32":
            ps_escaped = init_str.replace("'", "''")
            ps_script = (
                "Add-Type -AssemblyName System.Windows.Forms; "
                "$d = New-Object System.Windows.Forms.FolderBrowserDialog; "
                "$d.Description = '选择本地 PPTD 项目文件夹'; "
                + (f"$d.SelectedPath = '{ps_escaped}'; " if init_str else "")
                + "if ($d.ShowDialog() -eq 'OK') { Write-Output $d.SelectedPath }"
            )
            proc = subprocess.run(["powershell", "-NoProfile", "-Command", ps_script], capture_output=True, text=True, timeout=180, check=False)
            out = proc.stdout.strip()
            return (out, None) if out else (None, None)

        if shutil.which("zenity"):
            cmd = ["zenity", "--file-selection", "--directory", "--title=选择本地 PPTD 项目文件夹"]
            if init_str:
                cmd.append(f"--filename={init_str}/")
            proc = subprocess.run(cmd, capture_output=True, text=True, timeout=180, check=False)
            out = proc.stdout.strip()
            return (out, None) if proc.returncode == 0 and out else (None, None)

        if shutil.which("kdialog"):
            proc = subprocess.run(["kdialog", "--getexistingdirectory", init_str or str(Path.home())], capture_output=True, text=True, timeout=180, check=False)
            out = proc.stdout.strip()
            return (out, None) if proc.returncode == 0 and out else (None, None)

        return None, "当前环境不支持系统原生文件夹选择器，请手动粘贴绝对路径或使用方式二"
    except subprocess.TimeoutExpired:
        return None, "文件夹选择已超时，请重试"
    except Exception as exc:
        return None, f"打开系统文件夹选择器失败：{exc}"


def is_trusted_local_mutation(headers: Any) -> bool:
    """Block cross-origin CSRF POST/DELETE requests to localhost."""
    sec_fetch_site = headers.get("Sec-Fetch-Site")
    if sec_fetch_site and sec_fetch_site not in ("same-origin", "none"):
        return False
    origin = headers.get("Origin")
    if origin:
        parsed = urlparse(origin)
        is_local = parsed.scheme == "http" and parsed.hostname in ("127.0.0.1", "localhost", "::1")
        if not is_local:
            return False
        req_host = headers.get("Host")
        if req_host and parsed.netloc != req_host:
            return False
    return True


class OpenPPTHTTPServer(ThreadingHTTPServer):
    allow_reuse_address = True
    daemon_threads = True

    def __init__(
        self,
        server_address: tuple[str, int],
        handler_cls: type[BaseHTTPRequestHandler],
        *,
        studio_dir: Path,
        workspace: WorkspaceManager,
    ) -> None:
        super().__init__(server_address, handler_cls)
        self.studio_dir = studio_dir.resolve()
        self.studio_real_dir = Path(os.path.realpath(self.studio_dir))
        self.workspace = workspace

    def handle_error(self, request: Any, client_address: Any) -> None:
        import sys

        _, exc, _ = sys.exc_info()
        if isinstance(exc, (ConnectionResetError, BrokenPipeError, TimeoutError)):
            return
        super().handle_error(request, client_address)

    def server_close(self) -> None:
        self.workspace.close()
        super().server_close()


class OpenPPTRequestHandler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, format: str, *args: Any) -> None:  # noqa: A002
        # Keep stdout/stderr clean during CLI & tests
        return

    @property
    def srv(self) -> OpenPPTHTTPServer:
        return self.server  # type: ignore[return-value]

    def _send_text(self, status: int, message: str) -> None:
        data = message.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(data)

    def _send_json(self, status: int, payload: dict[str, Any]) -> None:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(data)

    def _stream_file(self, file_path: Path, extra_headers: dict[str, str] | None = None) -> None:
        if not file_path.is_file():
            self._send_text(404, "Not Found")
            return
        try:
            data = file_path.read_bytes()
        except OSError:
            self._send_text(404, "Not Found")
            return
        ctype = CONTENT_TYPES.get(file_path.suffix.lower(), "application/octet-stream")
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Content-Type-Options", "nosniff")
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(data)

    def _read_json_body(self) -> dict[str, Any]:
        ctype = str(self.headers.get("Content-Type") or "").lower()
        if ctype and "application/json" not in ctype:
            raise ValueError("Content-Type must be application/json")
        length_raw = self.headers.get("Content-Length")
        length = int(length_raw) if length_raw and length_raw.isdigit() else 0
        if length > MAX_JSON_BYTES:
            raise ValueError("Request body exceeds size limit")
        raw = self.rfile.read(length).decode("utf-8").strip() if length > 0 else ""
        if not raw:
            return {}
        try:
            parsed = json.loads(raw)
        except ValueError as exc:
            raise ValueError("Invalid JSON request body") from exc
        if not isinstance(parsed, dict):
            raise ValueError("JSON request body must be an object")
        return parsed

    def _handle_sse(self) -> None:
        ws = self.srv.workspace
        self.send_response(200)
        self.send_header("Content-Type", "text/event-stream; charset=utf-8")
        self.send_header("Cache-Control", "no-cache, no-transform")
        self.send_header("Connection", "keep-alive")
        self.end_headers()

        hello = f"event: connected\ndata: {json.dumps(ws.status_summary(), ensure_ascii=False)}\n\n"
        self.wfile.write(hello.encode("utf-8"))
        self.wfile.flush()

        q = ws.add_sse_client()
        try:
            while True:
                try:
                    msg = q.get(timeout=15.0)
                except queue.Empty:
                    self.wfile.write(b": keepalive\n\n")
                    self.wfile.flush()
                    continue
                if msg is None:
                    break
                self.wfile.write(msg.encode("utf-8"))
                self.wfile.flush()
        except (BrokenPipeError, ConnectionResetError, OSError):
            pass
        finally:
            ws.remove_sse_client(q)

    def _dispatch(self) -> None:
        parsed = urlparse(self.path)
        pathname = unquote(parsed.path)
        query = parse_qs(parsed.query)
        ws = self.srv.workspace

        if pathname.startswith("/api/"):
            if self.command not in ("GET", "HEAD") and not is_trusted_local_mutation(self.headers):
                self._send_json(403, {"error": "Cross-origin mutation requests are forbidden"})
                return
            try:
                if self.command == "GET" and pathname == "/api/health":
                    self._send_json(200, ws.status_summary())
                    return
                if self.command == "GET" and pathname == "/api/palettes":
                    self._send_json(200, {"ok": True, "themes": ws.list_palettes()})
                    return
                if self.command == "GET" and pathname == "/api/examples":
                    self._send_json(200, {"examples": ws.list_examples(), "templates": ws.list_templates()})
                    return
                if self.command == "GET" and pathname == "/api/icons/resolve":
                    names: list[str] = []
                    for v in query.get("name", []):
                        if v.strip():
                            names.append(v.strip())
                    for v in query.get("names", []):
                        for part in v.split(","):
                            if part.strip():
                                names.append(part.strip())
                    self._send_json(200, {"ok": True, "icons": ws.resolve_icons_batch(names)})
                    return
                if self.command == "GET" and pathname == "/api/icons/search":
                    q_str = (query.get("q") or [""])[0]
                    limit_raw = (query.get("limit") or ["24"])[0]
                    offset_raw = (query.get("offset") or ["0"])[0]
                    style_str = (query.get("style") or [""])[0]
                    limit = int(limit_raw) if limit_raw.isdigit() else 24
                    offset = int(offset_raw) if offset_raw.isdigit() else 0
                    page = ws.search_icons_page(q_str, limit, offset, style_str)
                    self._send_json(200, {"ok": True, **page})
                    return
                if self.command == "GET" and pathname in ("/api/events", "/api/workspace/events"):
                    self._handle_sse()
                    return
                if self.command == "GET" and pathname == "/api/workspace":
                    deck = ws.read_deck()
                    self._send_json(200, {"open": bool(deck), "deck": deck})
                    return
                if self.command == "POST" and pathname == "/api/workspace/pick-dir":
                    init_dir = ws.root_dir.parent if getattr(ws, "root_dir", None) else Path.home()
                    picked, err = _pick_local_directory(init_dir)
                    if err:
                        self._send_json(501, {"error": err})
                        return
                    self._send_json(200, {"dir": picked, "cancelled": picked is None})
                    return
                if self.command == "POST" and pathname == "/api/workspace/open":
                    body = self._read_json_body()
                    if not body.get("dir"):
                        self._send_json(400, {"error": "Missing required field: dir"})
                        return
                    deck = ws.open_directory(body["dir"])
                    self._send_json(200, {"open": True, "deck": deck})
                    return
                if self.command == "POST" and pathname == "/api/workspace/save":
                    body = self._read_json_body()
                    self._send_json(200, ws.save_changes(body))
                    return
                if self.command == "POST" and pathname == "/api/workspace/upload":
                    body = self._read_json_body()
                    res = ws.upload_media(str(body.get("filename") or ""), str(body.get("dataBase64") or ""))
                    self._send_json(200, res)
                    return
                if self.command == "GET" and pathname == "/api/workspace/revisions":
                    self._send_json(200, {"revisions": ws.list_revisions()})
                    return
                if self.command == "POST" and pathname == "/api/workspace/revisions":
                    body = self._read_json_body()
                    snap = ws.create_snapshot(
                        str(body.get("note") or ""),
                        confirmed=bool(body.get("confirmed", False)),
                    )
                    self._send_json(200, {"snapshot": snap, "revisions": ws.list_revisions()})
                    return
                m_restore = re.match(r"^/api/workspace/revisions/([^/]+)/restore$", pathname)
                if self.command == "POST" and m_restore:
                    deck = ws.restore_revision(m_restore.group(1))
                    self._send_json(200, {"ok": True, "deck": deck})
                    return
                if self.command == "POST" and pathname == "/api/workspace/validate":
                    self._send_json(200, ws.validate_deck())
                    return
                if self.command == "POST" and pathname == "/api/workspace/export":
                    body = self._read_json_body()
                    self._send_json(200, ws.export_pptx(body))
                    return
                if self.command in ("GET", "HEAD") and pathname == "/api/workspace/export/download":
                    file_name = (query.get("file") or [""])[0]
                    clean, full = ws.resolve_export_file(file_name)
                    self._stream_file(
                        full,
                        {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(clean)}"},
                    )
                    return
                if self.command in ("GET", "HEAD") and pathname.startswith("/api/workspace/media/"):
                    rel_media = pathname[len("/api/workspace/media/") :]
                    _, full = ws.resolve_media_file(rel_media)
                    self._stream_file(full)
                    return
                if self.command == "GET" and pathname == "/api/workspace/ai-notes":
                    self._send_json(200, {"notes": ws.list_ai_notes()})
                    return
                if self.command == "POST" and pathname == "/api/workspace/ai-notes":
                    body = self._read_json_body()
                    note = ws.add_ai_note(body)
                    self._send_json(200, {"note": note, "notes": ws.list_ai_notes()})
                    return
                m_del_note = re.match(r"^/api/workspace/ai-notes/([^/]+)$", pathname)
                if self.command == "DELETE" and m_del_note:
                    notes = ws.delete_ai_note(m_del_note.group(1))
                    self._send_json(200, {"notes": notes})
                    return
                self._send_json(404, {"error": f"Unknown API route: {pathname}"})
                return
            except Exception as exc:  # noqa: BLE001
                self._send_json(400, {"error": str(exc)})
                return

        # --- Static Studio UI Assets ---
        if self.command not in ("GET", "HEAD"):
            self._send_text(405, "Method Not Allowed")
            return

        if pathname.endswith("/"):
            pathname += "index.html"
        rel_static = pathname.lstrip("/")
        target = (self.srv.studio_dir / rel_static).resolve()
        studio_real_str = str(self.srv.studio_real_dir)
        target_real = os.path.realpath(target)
        if target_real != studio_real_str and not target_real.startswith(studio_real_str + os.sep):
            self._send_text(403, "Forbidden")
            return
        self._stream_file(target)

    def do_GET(self) -> None:
        self._dispatch()

    def do_HEAD(self) -> None:
        self._dispatch()

    def do_POST(self) -> None:
        self._dispatch()

    def do_DELETE(self) -> None:
        self._dispatch()


def create_studio_server(
    *,
    host: str = "127.0.0.1",
    port: int = 55173,
    workspace_dir: str | Path | None = None,
    studio_dir: str | Path | None = None,
) -> OpenPPTHTTPServer:
    resolved_studio = Path(studio_dir).resolve() if studio_dir else (get_package_dir() / "studio").resolve()
    workspace = WorkspaceManager(workspace_dir=workspace_dir)
    return OpenPPTHTTPServer(
        (host, int(port)),
        OpenPPTRequestHandler,
        studio_dir=resolved_studio,
        workspace=workspace,
    )

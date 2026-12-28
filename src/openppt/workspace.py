"""Pure-Python OpenPPT workspace manager (zero Node.js runtime)."""

from __future__ import annotations

import base64
import json
import os
import posixpath
import queue
import re
import shutil
import threading
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import yaml

from openppt.engine import ppd2pptx, pptd_icon, validate_pptd

STUDIO_DIR = ".pptd-studio"
MEDIA_EXTENSIONS = {".png", ".jpg", ".jpeg", ".gif", ".svg", ".webp"}
MAX_UPLOAD_BYTES = 20 * 1024 * 1024
FEATURED_ICONS = [
    "fas:bolt",
    "fas:shield-halved",
    "fas:chart-line",
    "fas:layer-group",
    "fas:rocket",
    "fas:microchip",
    "fas:cloud",
    "fas:users",
    "fas:bullseye",
    "fas:circle-check",
    "fas:lock",
    "fas:database",
    "fas:diagram-project",
    "fas:gauge-high",
    "fas:globe",
    "fas:sparkles",
    "fas:lightbulb",
    "fas:wand-magic-sparkles",
]


ICON_ZH_SYNONYMS: dict[str, tuple[str, ...]] = {
    "云": ("cloud",),
    "云端": ("cloud",),
    "云平台": ("cloud", "server"),
    "图表": ("chart", "gauge"),
    "柱状": ("chart-column", "chart-bar"),
    "折线": ("chart-line",),
    "饼图": ("chart-pie",),
    "数据": ("database", "chart", "table"),
    "数据库": ("database", "server"),
    "服务器": ("server", "microchip"),
    "芯片": ("microchip", "cpu"),
    "安全": ("shield", "lock"),
    "消防": ("fire-extinguisher", "house-fire", "fire"),
    "监控": ("video", "camera", "eye"),
    "告警": ("bell", "triangle-exclamation", "exclamation"),
    "盾牌": ("shield",),
    "锁": ("lock", "key"),
    "钥匙": ("key",),
    "用户": ("user", "users"),
    "团队": ("users", "people"),
    "人物": ("user", "person"),
    "火箭": ("rocket",),
    "增长": ("arrow-trend-up", "chart-line"),
    "下降": ("arrow-trend-down",),
    "闪电": ("bolt", "zap"),
    "性能": ("gauge", "bolt"),
    "灯泡": ("lightbulb",),
    "创意": ("lightbulb", "sparkles", "wand"),
    "魔法": ("wand", "sparkles"),
    "星星": ("star", "sparkles"),
    "ai": ("microchip", "robot", "sparkles", "brain"),
    "智能": ("brain", "robot", "sparkles", "microchip"),
    "机器人": ("robot",),
    "大脑": ("brain",),
    "箭头": ("arrow",),
    "流程": ("diagram", "sitemap", "route"),
    "架构": ("layer-group", "sitemap", "diagram"),
    "层级": ("layer-group",),
    "网络": ("network", "globe", "wifi"),
    "地球": ("globe", "earth"),
    "全球": ("globe",),
    "目标": ("bullseye", "crosshairs"),
    "勾": ("check",),
    "完成": ("circle-check", "check"),
    "警告": ("triangle-exclamation", "exclamation"),
    "错误": ("circle-xmark", "xmark"),
    "时间": ("clock", "hourglass"),
    "日历": ("calendar",),
    "日程": ("calendar",),
    "设置": ("gear", "sliders"),
    "齿轮": ("gear",),
    "代码": ("code", "terminal"),
    "终端": ("terminal",),
    "文件": ("file", "folder"),
    "文档": ("file-lines", "book"),
    "书": ("book",),
    "搜索": ("magnifying-glass", "search"),
    "消息": ("comment", "message"),
    "邮件": ("envelope",),
    "电话": ("phone",),
    "手机": ("mobile",),
    "电脑": ("laptop", "desktop"),
    "图片": ("image",),
    "相机": ("camera",),
    "视频": ("video", "film"),
    "钱": ("dollar", "coins", "wallet"),
    "金额": ("coins", "dollar", "sack"),
    "成本": ("coins", "wallet"),
    "奖杯": ("trophy", "award"),
    "勋章": ("award", "medal"),
    "心": ("heart",),
    "火": ("fire",),
    "环保": ("leaf", "seedling"),
    "能源": ("bolt", "solar", "leaf"),
    "定位": ("location", "map"),
    "链接": ("link",),
    "下载": ("download",),
    "上传": ("upload",),
    "刷新": ("rotate", "arrows-rotate"),
    "编辑": ("pen", "pencil"),
    "删除": ("trash",),
    "标签": ("tag", "tags"),
    "眼睛": ("eye",),
    "首页": ("house", "home"),
}


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).isoformat().replace("+00:00", "Z")


def normalize_relative_path(value: str) -> str:
    raw = str(value or "").replace("\\", "/").strip()
    if not raw:
        raise ValueError("Path must not be empty")
    if raw.startswith("/") or re.match(r"^[A-Za-z]:/", raw):
        raise ValueError(f"Absolute path is not allowed: {value}")
    norm = posixpath.normpath(raw)
    if norm in (".", "..") or norm.startswith("../"):
        raise ValueError(f"Path escapes workspace root: {value}")
    return norm


def extract_page_paths(manifest_text: str) -> list[str]:
    """Extract ordered page relative paths from JSON or YAML .pptd manifest."""
    trimmed = str(manifest_text or "").strip()
    if not trimmed:
        return []
    # JSON is valid YAML 1.2, so yaml.safe_load handles both JSON and YAML manifests cleanly.
    try:
        parsed = yaml.safe_load(trimmed)
        if isinstance(parsed, dict) and isinstance(parsed.get("pages"), list):
            return [normalize_relative_path(str(p)) for p in parsed["pages"] if str(p or "").strip()]
    except yaml.YAMLError:
        pass

    paths: list[str] = []
    in_pages = False
    for raw_line in trimmed.splitlines():
        trimmed_line = raw_line.strip()
        if not trimmed_line or trimmed_line.startswith("#"):
            continue
        if re.match(r"^pages\s*:", trimmed_line):
            in_pages = True
            continue
        if in_pages:
            if not raw_line.startswith((" ", "\t", "-")):
                in_pages = False
                continue
            m = re.match(r"^\s*-\s+(.+?)\s*$", raw_line)
            if m:
                val = m.group(1).strip()
                if (val.startswith('"') and val.endswith('"')) or (val.startswith("'") and val.endswith("'")):
                    val = val[1:-1]
                val = re.sub(r"\s+#.*$", "", val).strip()
                if val:
                    paths.append(normalize_relative_path(val))
    return paths


def title_from_manifest(manifest_text: str, fallback: str) -> str:
    trimmed = str(manifest_text or "").strip()
    if trimmed:
        try:
            parsed = yaml.safe_load(trimmed)
            if isinstance(parsed, dict) and parsed.get("title"):
                return str(parsed["title"]).strip() or fallback
        except yaml.YAMLError:
            pass
    for raw_line in trimmed.splitlines():
        m = re.match(r"^\s*title\s*:\s*(.+?)\s*$", raw_line)
        if m:
            val = m.group(1).strip()
            if (val.startswith('"') and val.endswith('"')) or (val.startswith("'") and val.endswith("'")):
                val = val[1:-1]
            if val:
                return val
    return fallback


def assert_writable_change_path(base_prefix: str, requested_path: str) -> str:
    joined = f"{base_prefix}/{requested_path}" if base_prefix else requested_path
    norm = normalize_relative_path(joined)
    if not (norm.lower().endswith(".page") or norm.lower().endswith(".pptd")):
        raise ValueError(f"Only .page or .pptd files may be modified via save: {requested_path}")
    return norm


def find_manifest_in_dir(root_dir: Path) -> str | None:
    top_level: list[str] = []
    nested: list[str] = []

    def walk(current: Path, depth: int) -> None:
        try:
            entries = list(current.iterdir())
        except OSError:
            return
        for entry in entries:
            if entry.name in (STUDIO_DIR, "node_modules", ".git", "__pycache__"):
                continue
            if entry.is_dir():
                if depth < 3:
                    walk(entry, depth + 1)
            elif entry.is_file() and entry.name.lower().endswith(".pptd"):
                rel = entry.relative_to(root_dir).as_posix()
                if depth == 0:
                    top_level.append(rel)
                else:
                    nested.append(rel)

    walk(root_dir, 0)
    top_level.sort()
    nested.sort()
    if top_level:
        return top_level[0]
    if nested:
        return nested[0]
    return None


def list_media_relative(root_dir: Path) -> list[str]:
    results: list[str] = []

    def walk(current: Path, depth: int) -> None:
        try:
            entries = list(current.iterdir())
        except OSError:
            return
        for entry in entries:
            if entry.name.startswith(".") or entry.name in ("node_modules", "__pycache__"):
                continue
            if entry.is_dir():
                if depth < 4:
                    walk(entry, depth + 1)
            elif entry.is_file() and entry.suffix.lower() in MEDIA_EXTENSIONS:
                results.append(entry.relative_to(root_dir).as_posix())

    walk(root_dir, 0)
    return sorted(results)


def get_package_dir() -> Path:
    return Path(__file__).resolve().parent


def get_templates_dir() -> Path:
    pkg_dir = get_package_dir()
    for cand in (pkg_dir.parents[1] / "templates", pkg_dir / "templates"):
        if cand.is_dir():
            return cand
    return pkg_dir.parents[1] / "templates"


def get_assets_dir() -> Path:
    return get_package_dir() / "engine" / "assets"


class WorkspaceManager:
    """Manages an open local PPTD workspace, revisions, AI notes, SSE updates, and in-process engine calls."""

    def __init__(self, workspace_dir: str | Path | None = None) -> None:
        self.workspace_dir: Path | None = None
        self.workspace_real_dir: Path | None = None
        self.manifest_rel_path: str | None = None
        self.revision: int = 1
        self._lock = threading.RLock()
        self._sse_clients: set[queue.Queue[str | None]] = set()
        self._suppress_watch_until: float = 0.0
        self._stop_event = threading.Event()
        self._watch_thread: threading.Thread | None = None
        self._last_mtimes: dict[str, float] = {}

        if workspace_dir:
            self.open_directory(workspace_dir)

    def _studio_dir(self) -> Path:
        if not self.workspace_dir:
            raise ValueError("No workspace is currently open")
        return self.workspace_dir / STUDIO_DIR

    def _state_path(self) -> Path:
        return self._studio_dir() / "state.json"

    def _revisions_dir(self) -> Path:
        return self._studio_dir() / "revisions"

    def _ai_requests_path(self) -> Path:
        return self._studio_dir() / "ai-requests.json"

    def _load_state(self) -> None:
        state_path = self._state_path()
        if state_path.is_file():
            try:
                parsed = json.loads(state_path.read_text(encoding="utf-8"))
                rev = parsed.get("revision")
                if isinstance(rev, int) and rev >= 1:
                    self.revision = rev
                    return
            except (OSError, ValueError):
                pass
        self.revision = 1

    def _persist_state(self) -> None:
        self._studio_dir().mkdir(parents=True, exist_ok=True)
        self._state_path().write_text(
            json.dumps({"revision": self.revision, "updatedAt": _utc_now_iso()}, indent=2),
            encoding="utf-8",
        )

    def _snapshot_mtimes(self) -> dict[str, float]:
        if not self.workspace_dir or not self.manifest_rel_path:
            return {}
        mtimes: dict[str, float] = {}
        try:
            manifest_full = self.safe_resolve(self.manifest_rel_path)[1]
            if manifest_full.is_file():
                mtimes[self.manifest_rel_path] = manifest_full.stat().st_mtime
            base_dir = manifest_full.parent
            pages_dir = base_dir / "pages"
            if pages_dir.is_dir():
                for p in pages_dir.iterdir():
                    if p.is_file() and not p.name.startswith("."):
                        mtimes[f"pages/{p.name}"] = p.stat().st_mtime
        except OSError:
            pass
        return mtimes

    def _start_watcher(self) -> None:
        self._stop_watcher()
        if not self.workspace_dir:
            return
        self._stop_event.clear()
        self._last_mtimes = self._snapshot_mtimes()

        def poll_loop() -> None:
            while not self._stop_event.wait(0.5):
                if time.time() < self._suppress_watch_until:
                    self._last_mtimes = self._snapshot_mtimes()
                    continue
                current = self._snapshot_mtimes()
                if current != self._last_mtimes:
                    changed_files = [
                        k for k in set(current) | set(self._last_mtimes) if current.get(k) != self._last_mtimes.get(k)
                    ]
                    self._last_mtimes = current
                    self.broadcast(
                        "deck-changed",
                        {
                            "revision": self.revision,
                            "source": "external",
                            "file": changed_files[0] if changed_files else None,
                            "timestamp": _utc_now_iso(),
                        },
                    )

        self._watch_thread = threading.Thread(target=poll_loop, daemon=True, name="openppt-watcher")
        self._watch_thread.start()

    def _stop_watcher(self) -> None:
        self._stop_event.set()
        if self._watch_thread and self._watch_thread.is_alive():
            self._watch_thread.join(timeout=1.0)
        self._watch_thread = None

    def add_sse_client(self) -> queue.Queue[str | None]:
        q: queue.Queue[str | None] = queue.Queue(maxsize=64)
        with self._lock:
            self._sse_clients.add(q)
        return q

    def remove_sse_client(self, q: queue.Queue[str | None]) -> None:
        with self._lock:
            self._sse_clients.discard(q)

    def broadcast(self, event_name: str, payload: dict[str, Any]) -> None:
        msg = f"event: {event_name}\ndata: {json.dumps(payload, ensure_ascii=False)}\n\n"
        with self._lock:
            dead: list[queue.Queue[str | None]] = []
            for q in self._sse_clients:
                try:
                    q.put_nowait(msg)
                except queue.Full:
                    dead.append(q)
            for q in dead:
                self._sse_clients.discard(q)

    def safe_resolve(self, rel_path: str) -> tuple[str, Path]:
        if not self.workspace_dir:
            raise ValueError("No workspace is currently open")
        normalized = normalize_relative_path(rel_path)
        full = (self.workspace_dir / normalized).resolve(strict=False)
        root_str = str(self.workspace_dir)
        if str(full) != root_str and not str(full).startswith(root_str + os.sep):
            raise ValueError(f"Path escapes workspace root: {rel_path}")

        real_root = self.workspace_real_dir or Path(os.path.realpath(self.workspace_dir))
        real_root_str = str(real_root)
        probe = full
        while not probe.exists():
            parent = probe.parent
            if parent == probe:
                break
            probe = parent
        if probe.exists():
            real_probe = os.path.realpath(probe)
            if real_probe != real_root_str and not real_probe.startswith(real_root_str + os.sep):
                raise ValueError(f"Path escapes workspace via symlink: {rel_path}")
        return normalized, full

    def open_directory(self, target_dir: str | Path) -> dict[str, Any]:
        resolved = Path(str(target_dir)).expanduser().resolve()
        if not resolved.is_dir():
            raise ValueError(f"PPTD directory does not exist: {resolved}")
        manifest_rel = find_manifest_in_dir(resolved)
        if not manifest_rel:
            raise ValueError(f"No .pptd manifest found inside: {resolved}")

        with self._lock:
            self.workspace_dir = resolved
            self.workspace_real_dir = Path(os.path.realpath(resolved))
            self.manifest_rel_path = manifest_rel
            self._load_state()
            self._start_watcher()
            deck = self.read_deck()
            assert deck is not None

        self.broadcast(
            "workspace-opened",
            {"root": str(self.workspace_dir), "title": deck["title"], "revision": self.revision},
        )
        return deck

    def read_deck(self) -> dict[str, Any] | None:
        if not self.workspace_dir or not self.manifest_rel_path:
            return None
        _, manifest_full = self.safe_resolve(self.manifest_rel_path)
        if not manifest_full.is_file():
            raise ValueError(f"Manifest missing: {self.manifest_rel_path}")
        manifest_content = manifest_full.read_text(encoding="utf-8")
        manifest_dir = posixpath.dirname(self.manifest_rel_path)
        base_prefix = "" if manifest_dir in ("", ".") else manifest_dir
        raw_page_paths = extract_page_paths(manifest_content)

        pages: list[dict[str, Any]] = []
        for entry in raw_page_paths:
            joined = f"{base_prefix}/{entry}" if base_prefix else entry
            normalized, full = self.safe_resolve(joined)
            if not full.is_file():
                raise ValueError(f"Missing page file: {normalized}")
            pages.append(
                {
                    "path": entry,
                    "resolvedPath": normalized,
                    "content": full.read_text(encoding="utf-8"),
                }
            )

        return {
            "mode": "workspace",
            "root": str(self.workspace_dir),
            "name": self.workspace_dir.name,
            "title": title_from_manifest(manifest_content, self.workspace_dir.name),
            "manifestPath": self.manifest_rel_path,
            "manifestContent": manifest_content,
            "pages": pages,
            "mediaFiles": list_media_relative(self.workspace_dir),
            "revision": self.revision,
            "revisions": self.list_revisions(),
            "aiNotes": self.list_ai_notes(),
        }

    def save_changes(self, payload: dict[str, Any]) -> dict[str, Any]:
        if not self.workspace_dir or not self.manifest_rel_path:
            raise ValueError("No workspace is currently open")

        manifest_content = payload.get("manifestContent")
        pages = payload.get("pages") or []
        deleted_pages = payload.get("deletedPages") or []
        create_snap = bool(payload.get("createSnapshot", False))
        snapshot_note = str(payload.get("snapshotNote") or "")

        manifest_dir = posixpath.dirname(self.manifest_rel_path)
        base_prefix = "" if manifest_dir in ("", ".") else manifest_dir

        with self._lock:
            self._suppress_watch_until = time.time() + 1.0
            if isinstance(manifest_content, str):
                _, full = self.safe_resolve(self.manifest_rel_path)
                full.write_text(manifest_content, encoding="utf-8")

            for page in pages:
                if not isinstance(page, dict):
                    continue
                p_path = page.get("path")
                p_content = page.get("content")
                if not isinstance(p_path, str) or not isinstance(p_content, str):
                    continue
                checked_rel = assert_writable_change_path(base_prefix, p_path)
                _, full = self.safe_resolve(checked_rel)
                full.parent.mkdir(parents=True, exist_ok=True)
                full.write_text(p_content, encoding="utf-8")

            for del_path in deleted_pages:
                if not isinstance(del_path, str):
                    continue
                checked_rel = assert_writable_change_path(base_prefix, del_path)
                _, full = self.safe_resolve(checked_rel)
                if full.is_file():
                    full.unlink()

            self.revision += 1
            self._persist_state()
            self._last_mtimes = self._snapshot_mtimes()

            snapshot = None
            if create_snap:
                snapshot = self.create_snapshot(snapshot_note or f"Revision v{self.revision}")

        self.broadcast(
            "deck-saved",
            {"revision": self.revision, "snapshot": snapshot, "timestamp": _utc_now_iso()},
        )
        return {
            "ok": True,
            "revision": self.revision,
            "snapshot": snapshot,
            "revisions": self.list_revisions(),
        }

    def create_snapshot(self, note: str = "", *, confirmed: bool = False) -> dict[str, Any]:
        deck = self.read_deck()
        if not deck:
            raise ValueError("No workspace is currently open")

        ts_b36 = format(int(time.time() * 1000), "x")
        rev_id = f"rev-{self.revision:03d}-{ts_b36}"
        rev_dir = self._revisions_dir() / rev_id
        rev_dir.mkdir(parents=True, exist_ok=True)

        manifest_dest = rev_dir / deck["manifestPath"]
        manifest_dest.parent.mkdir(parents=True, exist_ok=True)
        manifest_dest.write_text(deck["manifestContent"], encoding="utf-8")

        for page in deck["pages"]:
            dest = rev_dir / page["resolvedPath"]
            dest.parent.mkdir(parents=True, exist_ok=True)
            dest.write_text(page["content"], encoding="utf-8")

        meta = {
            "id": rev_id,
            "revision": self.revision,
            "title": deck["title"],
            "pageCount": len(deck["pages"]),
            "note": note or ("Confirmed for PPTX export" if confirmed else f"Snapshot v{self.revision}"),
            "confirmed": confirmed,
            "createdAt": _utc_now_iso(),
        }
        (rev_dir / "meta.json").write_text(json.dumps(meta, indent=2, ensure_ascii=False), encoding="utf-8")
        return meta

    def list_revisions(self) -> list[dict[str, Any]]:
        if not self.workspace_dir:
            return []
        rev_root = self._revisions_dir()
        if not rev_root.is_dir():
            return []
        items: list[dict[str, Any]] = []
        for entry in rev_root.iterdir():
            if not entry.is_dir():
                continue
            meta_path = entry / "meta.json"
            if not meta_path.is_file():
                continue
            try:
                items.append(json.loads(meta_path.read_text(encoding="utf-8")))
            except (OSError, ValueError):
                pass
        items.sort(key=lambda item: str(item.get("createdAt") or ""), reverse=True)
        return items

    def restore_revision(self, rev_id: str) -> dict[str, Any]:
        if not self.workspace_dir or not self.manifest_rel_path:
            raise ValueError("No workspace is currently open")
        if not re.match(r"^[a-zA-Z0-9_-]+$", rev_id):
            raise ValueError(f"Invalid revision ID: {rev_id}")
        rev_dir = self._revisions_dir() / rev_id
        if not (rev_dir / "meta.json").is_file():
            raise ValueError(f"Revision not found: {rev_id}")

        with self._lock:
            self._suppress_watch_until = time.time() + 1.0
            manifest_dir = posixpath.dirname(self.manifest_rel_path)
            base_prefix = "" if manifest_dir in ("", ".") else manifest_dir
            old_deck = self.read_deck()

            manifest_src = rev_dir / self.manifest_rel_path
            if not manifest_src.is_file():
                raise ValueError(f"Snapshot manifest missing: {rev_id}")
            snap_manifest_text = manifest_src.read_text(encoding="utf-8")
            snap_page_entries = extract_page_paths(snap_manifest_text)
            snap_resolved_pages = {
                self.safe_resolve(f"{base_prefix}/{entry}" if base_prefix else entry)[0]
                for entry in snap_page_entries
            }

            if old_deck:
                for old_page in old_deck["pages"]:
                    if old_page["resolvedPath"] not in snap_resolved_pages:
                        _, full = self.safe_resolve(old_page["resolvedPath"])
                        if full.is_file():
                            full.unlink()

            _, manifest_full = self.safe_resolve(self.manifest_rel_path)
            shutil.copy2(manifest_src, manifest_full)

            for rel_resolved in snap_resolved_pages:
                page_src = rev_dir / rel_resolved
                if page_src.is_file():
                    _, page_dest = self.safe_resolve(rel_resolved)
                    page_dest.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copy2(page_src, page_dest)

            self.revision += 1
            self._persist_state()
            self._last_mtimes = self._snapshot_mtimes()
            deck = self.read_deck()
            assert deck is not None

        self.broadcast(
            "deck-changed",
            {
                "revision": self.revision,
                "source": "restore",
                "restoredFrom": rev_id,
                "timestamp": _utc_now_iso(),
            },
        )
        return deck

    def validate_deck(self) -> dict[str, Any]:
        if not self.workspace_dir or not self.manifest_rel_path:
            raise ValueError("No workspace is currently open")
        _, manifest_full = self.safe_resolve(self.manifest_rel_path)
        return validate_pptd.validate(manifest_full)

    def export_pptx(self, payload: dict[str, Any]) -> dict[str, Any]:
        if not self.workspace_dir or not self.manifest_rel_path:
            raise ValueError("No workspace is currently open")
        raw_trans = str(payload.get("transition") or "fade")
        safe_transition = raw_trans if raw_trans in ("fade", "morph", "none") else "fade"
        output_name = str(payload.get("outputName") or "").strip()
        take_snapshot = bool(payload.get("snapshot", True))
        snapshot_note = str(payload.get("snapshotNote") or "")
        offline = bool(payload.get("offline", False))

        _, manifest_full = self.safe_resolve(self.manifest_rel_path)
        default_name = f"{manifest_full.stem}.pptx"
        if output_name:
            base = os.path.basename(output_name)
            clean_name = re.sub(r"\.pptx$", "", base, flags=re.I) + ".pptx"
        else:
            clean_name = default_name
        output_full = (self.workspace_dir / clean_name).resolve()

        confirmed_snapshot = None
        if take_snapshot:
            labels = {"fade": "淡入淡出", "morph": "平滑切换", "none": "无切换"}
            confirmed_snapshot = self.create_snapshot(
                snapshot_note or f"导出存档（{labels[safe_transition]}）",
                confirmed=True,
            )

        validation = validate_pptd.validate(manifest_full)
        ppd2pptx.build(
            str(manifest_full),
            str(output_full),
            transition=safe_transition,
            offline=offline,
        )

        size_bytes = output_full.stat().st_size if output_full.is_file() else 0
        deck = self.read_deck() or {}
        slide_count = len(deck.get("pages") or [])
        from urllib.parse import quote

        return {
            "ok": True,
            "output": str(output_full),
            "fileName": clean_name,
            "slides": slide_count,
            "bytes": size_bytes,
            "sizeBytes": size_bytes,
            "transition": safe_transition,
            "validation": validation,
            "downloadUrl": f"/api/workspace/export/download?file={quote(clean_name)}",
            "revision": self.revision,
            "snapshot": confirmed_snapshot,
        }

    def resolve_export_file(self, file_name: str | None) -> tuple[str, Path]:
        if not self.workspace_dir:
            raise ValueError("No workspace is currently open")
        clean = os.path.basename(str(file_name or ""))
        if not clean.lower().endswith(".pptx"):
            raise ValueError("Only .pptx export files can be downloaded")
        full = (self.workspace_dir / clean).resolve()
        if not full.is_file():
            raise ValueError(f"Exported file not found: {clean}")
        return clean, full

    def resolve_media_file(self, rel_path: str) -> tuple[str, Path]:
        normalized, full = self.safe_resolve(rel_path)
        if not full.is_file():
            raise ValueError(f"Media file not found: {normalized}")
        return normalized, full

    def upload_media(self, filename: str, data_base64: str) -> dict[str, Any]:
        if not self.workspace_dir or not self.manifest_rel_path:
            raise ValueError("No workspace is currently open")
        clean = os.path.basename(str(filename or "")).strip()
        if not clean:
            raise ValueError("Missing filename")
        ext = Path(clean).suffix.lower()
        if ext not in MEDIA_EXTENSIONS:
            raise ValueError(f"Unsupported media extension: {ext}")
        raw_b64 = str(data_base64 or "")
        if "," in raw_b64 and raw_b64.startswith("data:"):
            raw_b64 = raw_b64.split(",", 1)[1]
        try:
            raw = base64.b64decode(raw_b64, validate=True)
        except ValueError as exc:
            raise ValueError("Invalid base64 media payload") from exc
        if len(raw) > MAX_UPLOAD_BYTES:
            raise ValueError("Uploaded media exceeds 20 MB limit")

        manifest_dir = posixpath.dirname(self.manifest_rel_path)
        base_prefix = "" if manifest_dir in ("", ".") else manifest_dir
        rel = f"{base_prefix}/media/{clean}" if base_prefix else f"media/{clean}"
        normalized, full = self.safe_resolve(rel)
        full.parent.mkdir(parents=True, exist_ok=True)
        full.write_bytes(raw)
        return {"ok": True, "path": f"media/{clean}", "resolvedPath": normalized, "sizeBytes": len(raw)}

    def list_ai_notes(self) -> list[dict[str, Any]]:
        if not self.workspace_dir:
            return []
        fp = self._ai_requests_path()
        if not fp.is_file():
            return []
        try:
            parsed = json.loads(fp.read_text(encoding="utf-8"))
            return parsed if isinstance(parsed, list) else []
        except (OSError, ValueError):
            return []

    def add_ai_note(self, payload: dict[str, Any]) -> dict[str, Any]:
        if not self.workspace_dir:
            raise ValueError("No workspace is currently open")
        instruction = str(payload.get("instruction") or "").strip()
        if not instruction:
            raise ValueError("Instruction must not be empty")
        self._studio_dir().mkdir(parents=True, exist_ok=True)
        notes = self.list_ai_notes()
        item = {
            "id": f"note-{format(int(time.time() * 1000), 'x')}",
            "pagePath": str(payload.get("pagePath") or ""),
            "elementIndex": payload.get("elementIndex"),
            "elementSummary": str(payload.get("elementSummary") or ""),
            "instruction": instruction,
            "revision": self.revision,
            "status": "pending",
            "createdAt": _utc_now_iso(),
        }
        notes.insert(0, item)
        self._ai_requests_path().write_text(json.dumps(notes, indent=2, ensure_ascii=False), encoding="utf-8")
        return item

    def delete_ai_note(self, note_id: str) -> list[dict[str, Any]]:
        if not self.workspace_dir:
            raise ValueError("No workspace is currently open")
        nxt = [item for item in self.list_ai_notes() if item.get("id") != note_id]
        self._studio_dir().mkdir(parents=True, exist_ok=True)
        self._ai_requests_path().write_text(json.dumps(nxt, indent=2, ensure_ascii=False), encoding="utf-8")
        return nxt

    def resolve_icon(self, icon_name: str) -> dict[str, Any] | None:
        if not icon_name or not isinstance(icon_name, str):
            return None
        resolved = pptd_icon.resolve_icon(icon_name)
        if not resolved:
            return None
        w, h, path_d = resolved
        return {"name": icon_name.strip(), "viewBox": [int(w), int(h)], "path": str(path_d)}

    def resolve_icons_batch(self, names: list[str]) -> dict[str, dict[str, Any] | None]:
        out: dict[str, dict[str, Any] | None] = {}
        for raw in names:
            key = str(raw or "").strip()
            if key:
                out[key] = self.resolve_icon(key)
        return out

    def _expand_icon_terms(self, query: str) -> list[str]:
        q = str(query or "").strip().lower()
        if not q:
            return []
        terms: list[str] = [q]
        if q in ICON_ZH_SYNONYMS:
            terms.extend(ICON_ZH_SYNONYMS[q])
        else:
            for zh, en_list in ICON_ZH_SYNONYMS.items():
                if len(zh) >= 2 and zh in q:
                    terms.extend(en_list)
        seen: set[str] = set()
        out: list[str] = []
        for t in terms:
            if t and t not in seen:
                seen.add(t)
                out.append(t)
        return out

    def search_icons_page(
        self,
        query: str = "",
        limit: int = 24,
        offset: int = 0,
        style: str = "",
    ) -> dict[str, Any]:
        icons, _ = pptd_icon._load_icon_db()
        max_items = max(1, min(120, int(limit or 24)))
        start = max(0, int(offset or 0))
        norm_style = str(style or "").strip().lower()
        if norm_style not in ("fas", "far", "fab"):
            norm_style = ""

        terms = self._expand_icon_terms(query)
        matched_keys: list[str] = []

        for key in icons:
            if norm_style and not key.startswith(f"{norm_style}:"):
                continue
            if not terms or any(term in key for term in terms):
                matched_keys.append(key)

        if terms:
            term_order = {term: index for index, term in enumerate(terms)}

            def rank(key: str) -> tuple[bool, int, int, bool, str]:
                style_name, _, name = key.partition(":")
                # Prefer exact names in synonym order, then prefixes and other substrings.
                exact = term_order.get(key, term_order.get(name))
                if exact is not None:
                    return style_name == "fab", 0, exact, style_name == "far", key
                prefix = any(name.startswith(term) for term in terms)
                return style_name == "fab", 1 if prefix else 2, 0, style_name == "far", key

            matched_keys.sort(key=rank)
        else:
            featured = {name: index for index, name in enumerate(FEATURED_ICONS)}
            matched_keys.sort(key=lambda key: (featured.get(key, len(featured)), key))

        total = len(matched_keys)
        page_keys = matched_keys[start : start + max_items]
        results = []
        for key in page_keys:
            entry = icons.get(key)
            if isinstance(entry, list) and len(entry) >= 3:
                results.append({"name": key, "viewBox": [int(entry[0]), int(entry[1])], "path": str(entry[2])})
        return {
            "results": results,
            "total": total,
            "offset": start,
            "hasMore": (start + len(results)) < total,
        }

    def search_icons(self, query: str = "", limit: int = 24) -> list[dict[str, Any]]:
        return self.search_icons_page(query=query, limit=limit, offset=0)["results"]

    def list_palettes(self) -> list[dict[str, Any]]:
        palettes_path = get_assets_dir() / "palettes.json"
        if not palettes_path.is_file():
            return []
        try:
            parsed = json.loads(palettes_path.read_text(encoding="utf-8"))
            themes = parsed.get("themes") or {}
            return [
                {
                    "id": tid,
                    "cat": item.get("category") or ("dark" if item.get("mode") == "dark" else "editorial"),
                    "name": item.get("name") or tid,
                    "desc": item.get("scenario") or "",
                    "mode": item.get("mode") or "light",
                    "colors": item.get("colors") or {},
                }
                for tid, item in themes.items()
            ]
        except (OSError, ValueError):
            return []

    def list_templates(self) -> list[dict[str, Any]]:
        tpl_root = get_templates_dir()
        if not tpl_root.is_dir():
            return []
        out: list[dict[str, Any]] = []
        for entry in sorted(tpl_root.iterdir(), key=lambda p: p.name):
            if not entry.is_dir():
                continue
            manifest_rel = find_manifest_in_dir(entry)
            if not manifest_rel:
                continue
            title = entry.name
            try:
                title = title_from_manifest((entry / manifest_rel).read_text(encoding="utf-8"), entry.name)
            except OSError:
                pass
            out.append({"id": entry.name, "title": title, "dir": str(entry), "manifestPath": manifest_rel})
        return out

    def list_examples(self) -> list[dict[str, Any]]:
        return self.list_templates()

    def status_summary(self) -> dict[str, Any]:
        return {
            "ok": True,
            "mode": "local",
            "runtime": "python",
            "engineAvailable": True,
            "workspace": (
                {
                    "root": str(self.workspace_dir),
                    "name": self.workspace_dir.name,
                    "manifestPath": self.manifest_rel_path,
                    "revision": self.revision,
                }
                if self.workspace_dir
                else None
            ),
        }

    def close(self) -> None:
        self._stop_watcher()
        with self._lock:
            for q in self._sse_clients:
                try:
                    q.put_nowait(None)
                except queue.Full:
                    pass
            self._sse_clients.clear()

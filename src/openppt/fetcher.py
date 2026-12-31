"""Zero-config, license-checked stock/public image fetcher for OpenPPT (pure Python stdlib + Pillow)."""

from __future__ import annotations

import io
import ipaddress
import json
import os
import re
import socket
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Any

from PIL import Image

USER_AGENT = "OpenPPT-Fetcher/0.2 (+https://github.com/choococo/open-ppt-skill)"
MAX_IMAGE_BYTES = 15 * 1024 * 1024


def _is_safe_public_url(url: str) -> bool:
    """Allow only http(s) public hosts; block loopback, private, link-local, and metadata IPs."""
    parsed = urllib.parse.urlparse(str(url or "").strip())
    if parsed.scheme not in ("http", "https"):
        return False
    host = (parsed.hostname or "").strip().lower()
    if not host or host == "localhost" or host.endswith(".local"):
        return False
    try:
        infos = socket.getaddrinfo(host, parsed.port or (443 if parsed.scheme == "https" else 80), type=socket.SOCK_STREAM)
    except OSError:
        return False
    for _, _, _, _, sockaddr in infos:
        ip = ipaddress.ip_address(sockaddr[0])
        if ip.is_private or ip.is_loopback or ip.is_link_local or ip.is_multicast or ip.is_reserved or ip.is_unspecified:
            return False
    return True

ALLOWED_LICENSES = {
    "cc0",
    "pdm",
    "public-domain",
    "public domain",
    "pexels",
    "by",
    "cc-by",
    "cc by",
    "by-sa",
    "cc-by-sa",
    "cc by-sa",
}


def classify_license(raw_license: str) -> str | None:
    """Return 'no-attribution' | 'attribution-required' | None (rejected)."""
    norm = re.sub(r"[\s_]+", " ", str(raw_license or "").strip().lower())
    if not norm:
        return None
    if any(bad in norm for bad in ("nc", "nd", "all rights reserved", "copyrighted", "restricted")):
        return None
    if any(k in norm for k in ("cc0", "public domain", "pdm", "pexels", "pixabay", "zero")):
        return "no-attribution"
    if any(k in norm for k in ("cc by", "cc-by", "by-sa", "attribution")) or norm in ("by", "by-sa"):
        return "attribution-required"
    return None


def _http_get_json(url: str, headers: dict[str, str] | None = None, timeout: int = 12) -> Any:
    if not _is_safe_public_url(url):
        raise ValueError(f"Blocked unsafe URL: {url}")
    req_headers = {"User-Agent": USER_AGENT, "Accept": "application/json"}
    if headers:
        req_headers.update(headers)
    req = urllib.request.Request(url, headers=req_headers)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def _search_pexels(query: str, *, orientation: str = "landscape", limit: int = 5) -> list[dict[str, Any]]:
    api_key = os.environ.get("PEXELS_API_KEY", "").strip()
    if not api_key:
        return []
    params = urllib.parse.urlencode({"query": query, "per_page": str(limit), "orientation": orientation})
    data = _http_get_json(f"https://api.pexels.com/v1/search?{params}", headers={"Authorization": api_key})
    out: list[dict[str, Any]] = []
    for photo in data.get("photos") or []:
        src = photo.get("src") or {}
        img_url = src.get("large2x") or src.get("large") or src.get("original")
        if not img_url:
            continue
        out.append(
            {
                "provider": "pexels",
                "url": img_url,
                "source_url": photo.get("url") or img_url,
                "title": photo.get("alt") or query,
                "author": photo.get("photographer") or "Pexels",
                "license": "Pexels License",
                "license_tier": "no-attribution",
                "width": int(photo.get("width") or 0),
                "height": int(photo.get("height") or 0),
            }
        )
    return out


def _search_openverse(query: str, *, orientation: str = "landscape", limit: int = 6) -> list[dict[str, Any]]:
    aspect = "wide" if orientation == "landscape" else ("tall" if orientation == "portrait" else "square")
    params = urllib.parse.urlencode(
        {
            "q": query,
            "page_size": str(limit),
            "license_type": "commercial",
            "aspect_ratio": aspect,
            "mature": "false",
        }
    )
    data = _http_get_json(f"https://api.openverse.org/v1/images/?{params}")
    out: list[dict[str, Any]] = []
    for item in data.get("results") or []:
        tier = classify_license(item.get("license") or "")
        img_url = item.get("url") or ""
        if not tier or not img_url:
            continue
        out.append(
            {
                "provider": "openverse",
                "url": img_url,
                "source_url": item.get("foreign_landing_url") or img_url,
                "title": item.get("title") or query,
                "author": item.get("creator") or item.get("source") or "Openverse",
                "license": str(item.get("license") or "").upper(),
                "license_tier": tier,
                "width": int(item.get("width") or 0),
                "height": int(item.get("height") or 0),
            }
        )
    return out


def _search_wikimedia(query: str, *, orientation: str = "landscape", limit: int = 6) -> list[dict[str, Any]]:
    params = urllib.parse.urlencode(
        {
            "action": "query",
            "format": "json",
            "generator": "search",
            "gsrnamespace": "6",
            "gsrsearch": f"{query} filetype:bitmap",
            "gsrlimit": str(limit),
            "prop": "imageinfo",
            "iiprop": "url|size|extmetadata",
            "iiurlwidth": "1600",
        }
    )
    data = _http_get_json(f"https://commons.wikimedia.org/w/api.php?{params}")
    pages = (data.get("query") or {}).get("pages") or {}
    out: list[dict[str, Any]] = []
    for page in pages.values():
        infos = page.get("imageinfo") or []
        if not infos:
            continue
        info = infos[0]
        meta = info.get("extmetadata") or {}
        lic_short = (meta.get("LicenseShortName") or {}).get("value") or ""
        tier = classify_license(lic_short)
        if not tier:
            continue
        w = int(info.get("width") or 0)
        h = int(info.get("height") or 0)
        if w < 640 or h < 360:
            continue
        if orientation == "landscape" and h > w:
            continue
        if orientation == "portrait" and w > h:
            continue
        img_url = info.get("thumburl") or info.get("url") or ""
        if not img_url:
            continue
        artist_raw = (meta.get("Artist") or {}).get("value") or "Wikimedia Commons"
        artist_clean = re.sub(r"<[^>]+>", "", str(artist_raw)).strip()[:80]
        out.append(
            {
                "provider": "wikimedia",
                "url": img_url,
                "source_url": info.get("descriptionurl") or img_url,
                "title": str(page.get("title") or query).replace("File:", ""),
                "author": artist_clean or "Wikimedia Commons",
                "license": lic_short,
                "license_tier": tier,
                "width": w,
                "height": h,
            }
        )
    return out


def search_candidates(
    query: str,
    *,
    providers: list[str] | None = None,
    orientation: str = "landscape",
    limit: int = 5,
) -> list[dict[str, Any]]:
    chain = providers or ["pexels", "openverse", "wikimedia"]
    dispatch = {
        "pexels": _search_pexels,
        "openverse": _search_openverse,
        "wikimedia": _search_wikimedia,
    }
    for prov in chain:
        fn = dispatch.get(prov)
        if not fn:
            continue
        try:
            hits = fn(query, orientation=orientation, limit=limit)
            if hits:
                return hits
        except Exception:
            continue
    return []


def _download_and_save(url: str, dest_path: Path, timeout: int = 15) -> tuple[int, int]:
    if not _is_safe_public_url(url):
        raise ValueError(f"Blocked unsafe image URL: {url}")
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read(MAX_IMAGE_BYTES + 1)
    if len(raw) > MAX_IMAGE_BYTES:
        raise ValueError("Image exceeds 15 MB size limit")
    with Image.open(io.BytesIO(raw)) as im:
        im.load()
        w, h = im.size
        dest_path.parent.mkdir(parents=True, exist_ok=True)
        ext = dest_path.suffix.lower()
        if ext in (".jpg", ".jpeg"):
            im.convert("RGB").save(dest_path, format="JPEG", quality=90)
        elif ext == ".png":
            im.convert("RGBA").save(dest_path, format="PNG")
        else:
            im.convert("RGB").save(dest_path, format="JPEG", quality=90)
    return w, h


def _record_provenance(manifest_path: Path, entry: dict[str, Any]) -> None:
    existing: dict[str, Any] = {"sources": []}
    if manifest_path.is_file():
        try:
            loaded = json.loads(manifest_path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict) and isinstance(loaded.get("sources"), list):
                existing = loaded
        except (OSError, ValueError):
            pass
    sources = [s for s in existing["sources"] if s.get("file") != entry.get("file")]
    sources.append(entry)
    existing["sources"] = sources
    manifest_path.parent.mkdir(parents=True, exist_ok=True)
    manifest_path.write_text(json.dumps(existing, ensure_ascii=False, indent=2), encoding="utf-8")


def fetch_image(
    query: str,
    output_path: str | Path,
    *,
    providers: list[str] | None = None,
    orientation: str = "landscape",
    sources_file: str | Path | None = None,
) -> dict[str, Any]:
    dest = Path(output_path).expanduser().resolve()
    candidates = search_candidates(query, providers=providers, orientation=orientation, limit=6)
    last_err: str | None = None
    for cand in candidates:
        try:
            w, h = _download_and_save(cand["url"], dest)
            record = {
                "ok": True,
                "query": query,
                "file": dest.name,
                "path": str(dest),
                "width": w,
                "height": h,
                "provider": cand["provider"],
                "author": cand["author"],
                "license": cand["license"],
                "license_tier": cand["license_tier"],
                "source_url": cand["source_url"],
            }
            prov_path = Path(sources_file).expanduser().resolve() if sources_file else (dest.parent / "image_sources.json")
            _record_provenance(prov_path, record)
            return record
        except Exception as exc:
            last_err = str(exc)
            continue
    return {
        "ok": False,
        "query": query,
        "path": str(dest),
        "error": last_err or "No eligible open-licensed image found; fall back to offline icons/wireframes/Swiss layout.",
    }


def fetch_batch(
    items: list[dict[str, Any]],
    out_dir: str | Path,
    *,
    providers: list[str] | None = None,
    max_workers: int = 4,
) -> list[dict[str, Any]]:
    base = Path(out_dir).expanduser().resolve()
    base.mkdir(parents=True, exist_ok=True)
    sources_path = base / "image_sources.json"
    results: list[dict[str, Any]] = []

    def _run_one(item: dict[str, Any]) -> dict[str, Any]:
        q = str(item.get("query") or "").strip()
        fname = str(item.get("file") or item.get("filename") or "image.jpg").strip()
        ori = str(item.get("orientation") or "landscape").strip()
        return fetch_image(q, base / fname, providers=providers, orientation=ori, sources_file=sources_path)

    with ThreadPoolExecutor(max_workers=max(1, min(max_workers, len(items) or 1))) as pool:
        futs = [pool.submit(_run_one, it) for it in items]
        for fut in as_completed(futs):
            results.append(fut.result())
    return results

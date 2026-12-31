"""Unified pure-Python CLI for OpenPPT (init | build | serve | validate | score | export | import-pptx | images | frame | fetch-image)."""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import webbrowser
from pathlib import Path
from typing import Any

import yaml

from openppt.engine import ppd2pptx, pptx2pptd, validate_pptd
from openppt.fetcher import fetch_batch, fetch_image
from openppt.framer import frame_screenshot
from openppt.score import format_markdown_report, score_deck
from openppt.server import create_studio_server
from openppt.workspace import find_manifest_in_dir, get_templates_dir


def _resolve_manifest(src: str | Path) -> Path:
    p = Path(src).expanduser().resolve()
    if p.is_file() and p.suffix.lower() == ".pptd":
        return p
    if p.is_dir():
        rel = find_manifest_in_dir(p)
        if rel:
            return (p / rel).resolve()
    raise FileNotFoundError(f"No .pptd manifest found at: {src}")


def _cmd_init(args: argparse.Namespace) -> int:
    tpl_root = get_templates_dir()
    if args.list_templates or not args.template:
        items = []
        if tpl_root.is_dir():
            for entry in sorted(tpl_root.iterdir(), key=lambda x: x.name):
                if entry.is_dir() and find_manifest_in_dir(entry):
                    items.append(entry.name)
        if args.as_json:
            print(json.dumps({"templates": items}, ensure_ascii=False, indent=2))
        else:
            print("Available templates:")
            for name in items:
                print(f"  - {name}")
        return 0

    src_dir = tpl_root / args.template
    if not src_dir.is_dir():
        print(f"Error: template not found: {args.template}", file=sys.stderr)
        return 2
    if not args.output:
        print("Error: --output is required when initializing a template", file=sys.stderr)
        return 2

    out_dir = Path(args.output).expanduser().resolve()
    if out_dir.exists() and any(out_dir.iterdir()):
        if not args.force:
            print(f"Error: output directory is not empty (use --force to overwrite): {out_dir}", file=sys.stderr)
            return 2
        shutil.rmtree(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    shutil.copytree(src_dir, out_dir, dirs_exist_ok=True)

    manifest_rel = find_manifest_in_dir(out_dir)
    manifest_path = (out_dir / manifest_rel) if manifest_rel else None
    if manifest_path and args.title:
        text = manifest_path.read_text(encoding="utf-8")
        if re.search(r"^\s*title\s*:", text, re.M):
            text = re.sub(r"^(\s*title\s*:\s*).*$", rf'\1"{args.title}"', text, count=1, flags=re.M)
        else:
            text = f'title: "{args.title}"\n' + text
        manifest_path.write_text(text, encoding="utf-8")

    result = {
        "ok": True,
        "template": args.template,
        "output": str(out_dir),
        "manifest": str(manifest_path) if manifest_path else None,
    }
    if args.as_json:
        print(json.dumps(result, ensure_ascii=False, indent=2))
    else:
        print(f"Initialized '{args.template}' -> {out_dir}")
    return 0


def _try_reuse_running_studio(host: str, port: int, workspace_dir: str | None) -> str | None:
    """If an OpenPPT Studio instance is already listening on host:port, switch its workspace and return URL."""
    import urllib.error
    import urllib.request

    base = f"http://{host}:{port}"
    try:
        with urllib.request.urlopen(f"{base}/api/health", timeout=0.6) as resp:
            if resp.status != 200:
                return None
    except (urllib.error.URLError, OSError, TimeoutError):
        return None
    if workspace_dir:
        payload = json.dumps({"dir": str(Path(workspace_dir).expanduser().resolve())}).encode("utf-8")
        req = urllib.request.Request(
            f"{base}/api/workspace/open",
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=2.0):
                pass
        except (urllib.error.URLError, OSError, TimeoutError):
            pass
    return f"{base}/"


def _cmd_serve(args: argparse.Namespace) -> int:
    existing_url = _try_reuse_running_studio(args.host, args.port, args.dir)
    if existing_url:
        print(f"OpenPPT Studio already running at {existing_url}")
        if args.dir:
            print(f"Switched live workspace -> {Path(args.dir).expanduser().resolve()}")
        if args.open:
            webbrowser.open(existing_url)
        return 0

    if getattr(args, "daemon", False):
        cmd = [sys.executable, "-m", "openppt", "serve", "--host", args.host, "--port", str(args.port)]
        if args.dir:
            cmd.extend(["--dir", str(Path(args.dir).expanduser().resolve())])
        subprocess.Popen(
            cmd,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            start_new_session=True,
        )
        import time
        url = f"http://{args.host}:{args.port}/"
        for _ in range(20):
            if _try_reuse_running_studio(args.host, args.port, None):
                break
            time.sleep(0.1)
        print(f"OpenPPT Studio started in background at {url}")
        if args.dir:
            print(f"Workspace: {Path(args.dir).expanduser().resolve()}")
        if args.open:
            webbrowser.open(url)
        return 0

    server = create_studio_server(
        host=args.host,
        port=args.port,
        workspace_dir=args.dir,
    )
    actual_host, actual_port = server.server_address[:2]
    url = f"http://{actual_host}:{actual_port}/"
    print(f"OpenPPT Studio (pure Python) running at {url}")
    if args.dir:
        print(f"Workspace: {Path(args.dir).expanduser().resolve()}")
    print("Press Ctrl+C to stop.")
    if args.open:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopping OpenPPT Studio...")
    finally:
        server.server_close()
    return 0


def _cmd_validate(args: argparse.Namespace) -> int:
    manifest = _resolve_manifest(args.src)
    report = validate_pptd.validate(manifest)
    if args.as_json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        status = "PASS" if report["ok"] else "FAIL"
        print(
            f"[{status}] {report['manifest']} | pages={report['pagesChecked']} "
            f"errors={report['errors']} warnings={report['warnings']}"
        )
        for issue in report["issues"]:
            print(f"  - [{issue['level'].upper()}] {issue['location']} ({issue['code']}): {issue['message']}")
        if args.design and report.get("designAudit"):
            da = report["designAudit"]
            print(
                f"Lv.1 Design Score: {da['score']}/100 | "
                f"avgWhitespace={da['avgWhitespace'] * 100:.1f}% | "
                f"boxedCardPages={da['boxedCardPageRatio'] * 100:.0f}%"
            )
            for s in da.get("suggestions") or []:
                print(f"  * [{s['code']}] {s['location']}: {s['message']}")
    return 0 if report["ok"] else 1


_MEDIA_REF_RE = re.compile(r"""(?:src|image)\s*:\s*["']?([^"'\n#]+)["']?""")


def _compute_page_hashes(manifest: Path) -> tuple[str, list[tuple[str, str]]]:
    """Compute (global_hash, [(rel_page_path, page_hash), ...]) for incremental rendering."""
    raw_manifest = manifest.read_text(encoding="utf-8")
    data = yaml.safe_load(raw_manifest) or {}
    global_payload = json.dumps(
        {"size": data.get("size"), "theme": data.get("theme"), "version": data.get("version")},
        sort_keys=True,
        ensure_ascii=False,
    )
    global_hash = hashlib.sha1(global_payload.encode("utf-8")).hexdigest()[:16]
    root = manifest.parent
    page_hashes: list[tuple[str, str]] = []
    for rel in data.get("pages") or []:
        rel_str = str(rel)
        pfile = (root / rel_str).resolve()
        h = hashlib.sha1()
        h.update(global_hash.encode("utf-8"))
        if pfile.is_file():
            content = pfile.read_text(encoding="utf-8")
            h.update(content.encode("utf-8"))
            for m in _MEDIA_REF_RE.finditer(content):
                ref = m.group(1).strip()
                if not ref or ref.startswith(("http://", "https://", "data:")):
                    continue
                for cand in (root / ref, root / "media" / ref):
                    if cand.is_file():
                        st = cand.stat()
                        h.update(f"{ref}:{st.st_size}:{st.st_mtime_ns}".encode())
                        break
        page_hashes.append((rel_str, h.hexdigest()[:16]))
    return global_hash, page_hashes


def _render_pptd_incremental(
    manifest: Path,
    out_dir: Path,
    *,
    dpi: int = 100,
    existing_pptx: Path | None = None,
    force: bool = False,
) -> tuple[list[Path], Path, int]:
    """Render PPTD slides incrementally via per-page SHA-1 cache. Returns (pngs, overview_path, rendered_count)."""
    soffice = _find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice (soffice) is required to render slides.")
    out_dir.mkdir(parents=True, exist_ok=True)
    pages_dir = out_dir / "pages"
    pages_dir.mkdir(parents=True, exist_ok=True)
    cache_file = out_dir / ".render-cache.json"
    overview_path = out_dir / "overview.jpg"

    global_hash, page_hashes = _compute_page_hashes(manifest)
    total = len(page_hashes)
    width_digits = max(2, len(str(total)))
    target_pngs = [pages_dir / f"slide-{idx + 1:0{width_digits}d}.png" for idx in range(total)]

    prev_cache: dict[str, Any] = {}
    if not force and cache_file.is_file():
        try:
            prev_cache = json.loads(cache_file.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            prev_cache = {}

    prev_pages = prev_cache.get("pages") if isinstance(prev_cache.get("pages"), dict) else {}
    cache_compatible = (
        not force
        and prev_cache.get("dpi") == dpi
        and prev_cache.get("count") == total
        and prev_cache.get("globalHash") == global_hash
    )

    changed_indices: list[int] = []
    for idx, (rel, phash) in enumerate(page_hashes):
        if not (cache_compatible and prev_pages.get(f"{idx}:{rel}") == phash and target_pngs[idx].is_file()):
            changed_indices.append(idx)

    # Clean stale extra slide PNGs if total page count shrunk
    for old_png in pages_dir.glob("slide-*.png"):
        if old_png not in target_pngs:
            old_png.unlink(missing_ok=True)

    rendered_count = len(changed_indices)
    if rendered_count == 0 and overview_path.is_file():
        return target_pngs, overview_path, 0

    with tempfile.TemporaryDirectory(prefix="openppt_inc_") as tmp:
        tmp_path = Path(tmp)
        if rendered_count == total:
            # Full render: reuse existing_pptx directly if provided
            if existing_pptx and existing_pptx.is_file():
                pptx_file = existing_pptx
            else:
                pptx_file = tmp_path / f"{manifest.stem}.pptx"
                ppd2pptx.build(str(manifest), str(pptx_file), transition="none")
            subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(tmp_path), str(pptx_file)],
                check=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.PIPE,
            )
            pdf_path = tmp_path / f"{pptx_file.stem}.pdf"
            raw_pngs = _render_pdf_to_pngs(pdf_path, tmp_path / "raw_pages", dpi)
            for idx, src_png in enumerate(raw_pngs[:total]):
                shutil.copy2(src_png, target_pngs[idx])
        elif rendered_count > 0:
            # Partial incremental render: build a minimal subset manifest with only changed pages
            manifest_data = yaml.safe_load(manifest.read_text(encoding="utf-8")) or {}
            subset_manifest = dict(manifest_data)
            subset_manifest["pages"] = [page_hashes[i][0] for i in changed_indices]
            subset_file = manifest.parent / f".openppt_inc_{os.getpid()}.pptd"
            try:
                subset_file.write_text(yaml.safe_dump(subset_manifest, allow_unicode=True, sort_keys=False), encoding="utf-8")
                pptx_file = tmp_path / "subset.pptx"
                ppd2pptx.build(str(subset_file), str(pptx_file), transition="none")
            finally:
                subset_file.unlink(missing_ok=True)
            subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(tmp_path), str(pptx_file)],
                check=True,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.PIPE,
            )
            pdf_path = tmp_path / "subset.pdf"
            sub_pngs = _render_pdf_to_pngs(pdf_path, tmp_path / "sub_pages", dpi)
            for idx_pos, page_idx in enumerate(changed_indices):
                if idx_pos < len(sub_pngs):
                    shutil.copy2(sub_pngs[idx_pos], target_pngs[page_idx])

    _stitch_overview(target_pngs, overview_path)
    cache_payload = {
        "dpi": dpi,
        "count": total,
        "globalHash": global_hash,
        "pages": {f"{idx}:{rel}": phash for idx, (rel, phash) in enumerate(page_hashes)},
    }
    cache_file.write_text(json.dumps(cache_payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return target_pngs, overview_path, rendered_count


def _render_source_for_score(src_path: Path, out_dir: Path, dpi: int = 100) -> Path | None:
    soffice = _find_soffice()
    if not soffice:
        return None
    if not (src_path.is_file() and src_path.suffix.lower() == ".pptx"):
        manifest = _resolve_manifest(src_path)
        _render_pptd_incremental(manifest, out_dir, dpi=dpi)
        return out_dir
    out_dir.mkdir(parents=True, exist_ok=True)
    pages_dir = out_dir / "pages"
    with tempfile.TemporaryDirectory(prefix="openppt_score_img_") as tmp:
        tmp_path = Path(tmp)
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(tmp_path), str(src_path)],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.PIPE,
        )
        pdf_path = tmp_path / f"{src_path.stem}.pdf"
        pngs = _render_pdf_to_pngs(pdf_path, pages_dir, dpi)
        _stitch_overview(pngs, out_dir / "overview.jpg")
    return out_dir


def _cmd_score(args: argparse.Namespace) -> int:
    src_path = Path(args.src).expanduser().resolve()
    target = src_path if (src_path.is_file() and src_path.suffix.lower() == ".pptx") else _resolve_manifest(src_path)
    result = score_deck(
        target,
        genre=args.genre,
        density=args.density,
        rubric=args.rubric,
        visual_scores=args.visual_a or args.visual,
        visual_scores_b=args.visual_b,
        visual_scores_c=args.visual_c,
        strict_evidence=args.strict_evidence,
        buzzwords_path=args.buzzwords,
        plan_path=args.plan,
        source_checked=args.source_checked,
    )

    rendered_dir: str | None = None
    if args.render:
        render_out = (
            Path(args.render_dir).expanduser().resolve()
            if args.render_dir
            else (
                Path(args.output).expanduser().resolve().parent / ".score-images"
                if args.output
                else (src_path.parent / f".{src_path.stem}-score-images" if src_path.is_file() else src_path / ".score-images")
            )
        )
        done = _render_source_for_score(src_path, render_out)
        if done:
            rendered_dir = str(done)
            result["renderDir"] = rendered_dir

    if args.as_json:
        output_text = json.dumps(result, ensure_ascii=False, indent=2)
    else:
        output_text = format_markdown_report(result, include_rubric=not args.no_rubric, render_dir=rendered_dir)

    if args.output:
        out_path = Path(args.output).expanduser().resolve()
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(output_text, encoding="utf-8")
        if not args.as_json:
            if result["certified"] and result["totalScore"] is not None:
                print(
                    f"Scored {result['title']} [{result['genre']}]: {result['totalScore']:.1f}/100 ({result['grade']}) "
                    f"[Hygiene={result['hygienePct']:.0f}% ({result['gateStatus']}), Cap={result.get('gateCap') or 'none'}] -> {out_path}"
                )
            else:
                print(
                    f"Scored {result['title']} [{result['genre']}]: Gate={result['gateStatus']} "
                    f"({result['hygienePct']:.0f}%, {result['grade']}) -> {out_path}"
                )
    else:
        print(output_text)

    if args.min_score is not None:
        check_val = result["totalScore"] if result["totalScore"] is not None else result["hygienePct"]
        if check_val < args.min_score or result["gateStatus"] == "BLOCK":
            return 1
    if getattr(args, "strict_delivery", False) and result.get("deliveryStatus") != "DELIVERABLE":
        print(
            f"[DELIVERY GATE] {result.get('deliveryStatus')}: {'; '.join(result.get('deliveryBlockers') or [])}",
            file=sys.stderr,
        )
        return 1
    return 0


def _cmd_export(args: argparse.Namespace) -> int:
    manifest = _resolve_manifest(args.src)
    out_path = Path(args.output).expanduser().resolve() if args.output else manifest.with_suffix(".pptx")
    if out_path.exists() and not args.force:
        print(f"Error: output already exists (use --force to overwrite): {out_path}", file=sys.stderr)
        return 2

    validation: dict[str, Any] | None = None
    if not args.no_validate:
        validation = validate_pptd.validate(manifest)
        if not validation["ok"] and not args.force:
            if args.as_json:
                print(json.dumps({"ok": False, "validation": validation}, ensure_ascii=False, indent=2))
            else:
                print(f"Validation failed with {validation['errors']} error(s); aborting export.", file=sys.stderr)
            return 1

    out_path.parent.mkdir(parents=True, exist_ok=True)
    ppd2pptx.build(
        str(manifest),
        str(out_path),
        transition=args.transition,
        offline=args.offline,
    )
    summary = {
        "ok": True,
        "manifest": str(manifest),
        "output": str(out_path),
        "sizeBytes": out_path.stat().st_size if out_path.is_file() else 0,
        "transition": args.transition,
        "validation": validation,
    }
    if args.as_json:
        print(json.dumps(summary, ensure_ascii=False, indent=2))
    else:
        print(f"Exported {out_path} ({summary['sizeBytes']:,} bytes, transition={args.transition})")
    return 0


def _cmd_import_pptx(args: argparse.Namespace) -> int:
    src = Path(args.src).expanduser().resolve()
    if not src.is_file():
        print(f"Error: PPTX file not found: {src}", file=sys.stderr)
        return 2
    out_dir = Path(args.output).expanduser().resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    pptx2pptd.convert_pptx_to_pptd(str(src), str(out_dir))
    print(f"Imported {src} -> {out_dir}")
    return 0


def _find_soffice() -> str | None:
    for cand in ("soffice", "libreoffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        found = shutil.which(cand) if not cand.startswith("/") else (cand if Path(cand).is_file() else None)
        if found:
            return found
    return None


def _render_pdf_to_pngs(pdf_path: Path, pages_dir: Path, dpi: int) -> list[Path]:
    pages_dir.mkdir(parents=True, exist_ok=True)
    pdftoppm = shutil.which("pdftoppm")
    if pdftoppm:
        prefix = pages_dir / "slide"
        subprocess.run(
            [pdftoppm, "-png", "-r", str(dpi), str(pdf_path), str(prefix)],
            check=True,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.PIPE,
        )
        return sorted(pages_dir.glob("slide-*.png"))

    try:
        import pypdfium2 as pdfium  # type: ignore[import-not-found]
    except ImportError as exc:
        raise RuntimeError("Neither pdftoppm nor pypdfium2 is available to rasterize PDF pages") from exc

    doc = pdfium.PdfDocument(str(pdf_path))
    scale = dpi / 72.0
    out_files: list[Path] = []
    for idx in range(len(doc)):
        page = doc[idx]
        bitmap = page.render(scale=scale)
        img = bitmap.to_pil()
        fp = pages_dir / f"slide-{idx + 1:02d}.png"
        img.save(fp)
        out_files.append(fp)
    return out_files


def _stitch_overview(png_files: list[Path], out_path: Path) -> None:
    from PIL import Image

    if not png_files:
        return
    cols = 3 if len(png_files) >= 3 else len(png_files)
    rows = math.ceil(len(png_files) / cols)
    thumb_w, thumb_h = 640, 360
    pad = 16
    sheet = Image.new("RGB", (cols * thumb_w + (cols + 1) * pad, rows * thumb_h + (rows + 1) * pad), (244, 246, 250))
    for i, fp in enumerate(png_files):
        with Image.open(fp) as im:
            im = im.convert("RGB")
            im.thumbnail((thumb_w, thumb_h), Image.Resampling.LANCZOS)
            r, c = divmod(i, cols)
            x = pad + c * (thumb_w + pad) + (thumb_w - im.width) // 2
            y = pad + r * (thumb_h + pad) + (thumb_h - im.height) // 2
            sheet.paste(im, (x, y))
    sheet.save(out_path, format="JPEG", quality=88)


def _cmd_images(args: argparse.Namespace) -> int:
    soffice = _find_soffice()
    if not soffice:
        print("Error: LibreOffice (soffice) is required for `openppt images`.", file=sys.stderr)
        return 2
    manifest = _resolve_manifest(args.src)
    out_dir = Path(args.output).expanduser().resolve()
    if out_dir.exists() and any(out_dir.iterdir()) and not args.force and not (out_dir / ".render-cache.json").is_file():
        print(f"Error: output directory not empty (use --force): {out_dir}", file=sys.stderr)
        return 2
    dpi = 150 if getattr(args, "hq", False) else args.dpi
    pngs, overview_path, rendered_count = _render_pptd_incremental(
        manifest,
        out_dir,
        dpi=dpi,
        force=bool(args.no_cache),
    )

    payload = {
        "ok": True,
        "pages": [str(p) for p in pngs],
        "overview": str(overview_path),
        "count": len(pngs),
        "rendered": rendered_count,
        "cached": len(pngs) - rendered_count,
        "dpi": dpi,
    }
    if args.as_json:
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print(f"Rendered {rendered_count}/{len(pngs)} slide(s) ({len(pngs) - rendered_count} cached, {dpi} DPI) -> {overview_path}")
    return 0


def _cmd_build(args: argparse.Namespace) -> int:
    """Single-pass pipeline: validate + score -> export .pptx -> incremental render & top-level overview.jpg."""
    manifest = _resolve_manifest(args.src)
    deck_dir = manifest.parent
    out_pptx = Path(args.output).expanduser().resolve() if args.output else (deck_dir / f"{manifest.stem}.pptx")
    report_path = Path(args.report).expanduser().resolve() if args.report else (deck_dir / "score-report.md")
    render_dir = deck_dir / ".score-images"
    top_overview = deck_dir / "overview.jpg"

    # 1. Single-pass score (runs validate_pptd internally once)
    result = score_deck(
        manifest,
        genre=args.genre,
        rubric=args.rubric,
        visual_scores=args.visual,
        plan_path=args.plan,
        source_checked=args.source_checked,
    )
    report_path.write_text(format_markdown_report(result), encoding="utf-8")

    # 2. Export native editable .pptx once
    export_res = ppd2pptx.build(
        str(manifest),
        str(out_pptx),
        transition=args.transition,
        offline=bool(args.offline),
    )
    slides_count = (
        len(export_res[0])
        if isinstance(export_res, tuple) and isinstance(export_res[0], list)
        else (export_res[0] if isinstance(export_res, tuple) and isinstance(export_res[0], int) else 0)
    )

    # 3. Incremental render (reusing exported .pptx on full render) + top-level overview.jpg
    rendered_info: dict[str, Any] = {"available": False, "overview": None, "rendered": 0, "cached": 0}
    if not args.no_render and _find_soffice():
        dpi = 150 if args.hq else args.dpi
        pngs, ov_path, rendered_count = _render_pptd_incremental(
            manifest,
            render_dir,
            dpi=dpi,
            existing_pptx=out_pptx,
            force=bool(args.no_cache),
        )
        shutil.copy2(ov_path, top_overview)
        rendered_info = {
            "available": True,
            "overview": str(top_overview),
            "renderDir": str(render_dir),
            "count": len(pngs),
            "rendered": rendered_count,
            "cached": len(pngs) - rendered_count,
            "dpi": dpi,
        }

    # 4. Optional daemon Studio auto-launch / hot-switch
    if args.serve:
        serve_ns = argparse.Namespace(dir=str(deck_dir), host="127.0.0.1", port=args.port, daemon=True, open=True)
        _cmd_serve(serve_ns)

    summary = {
        "ok": True,
        "manifest": str(manifest),
        "pptx": str(out_pptx),
        "slides": slides_count,
        "report": str(report_path),
        "hygieneGate": result.get("hygieneGate"),
        "hygienePct": result.get("hygienePct"),
        "deliveryStatus": result.get("deliveryStatus"),
        "deliveryBlockers": result.get("deliveryBlockers") or [],
        "render": rendered_info,
    }
    if args.as_json:
        print(json.dumps(summary, ensure_ascii=False, indent=2))
    else:
        print(
            f"Built {out_pptx.name} ({summary['slides']} slides) | "
            f"Gate={summary['hygieneGate']} ({summary['hygienePct']}%) | "
            f"Delivery={summary['deliveryStatus']}"
        )
        print(f"  PPTX:     {out_pptx}")
        print(f"  Report:   {report_path}")
        if rendered_info["available"]:
            print(
                f"  Overview: {top_overview} "
                f"({rendered_info['rendered']} rendered, {rendered_info['cached']} cached @ {rendered_info['dpi']} DPI)"
            )
        if summary["deliveryBlockers"]:
            print("  Blockers: " + "; ".join(summary["deliveryBlockers"]))

    if args.strict_delivery and result.get("deliveryStatus") != "DELIVERABLE":
        return 1
    return 0


def _cmd_fetch_image(args: argparse.Namespace) -> int:
    providers = [p.strip().lower() for p in args.providers.split(",") if p.strip()] if args.providers else None
    if args.batch:
        batch_path = Path(args.batch).expanduser().resolve()
        items = json.loads(batch_path.read_text(encoding="utf-8"))
        if isinstance(items, dict):
            items = items.get("items") or []
        out_dir = Path(args.output).expanduser().resolve()
        results = fetch_batch(items, out_dir, providers=providers, max_workers=args.workers)
        ok_count = sum(1 for r in results if r.get("ok"))
        payload = {"ok": ok_count == len(results), "downloaded": ok_count, "total": len(results), "results": results}
        if args.as_json:
            print(json.dumps(payload, ensure_ascii=False, indent=2))
        else:
            print(f"Fetched {ok_count}/{len(results)} image(s) -> {out_dir}")
            for r in results:
                status = "OK" if r.get("ok") else "FAIL"
                detail = f"{r.get('provider')} ({r.get('license')})" if r.get("ok") else r.get("error")
                print(f"  [{status}] {r.get('query')} -> {r.get('file') or r.get('path')} | {detail}")
        return 0 if ok_count > 0 or not results else 1

    if not args.query or not args.output:
        print("Error: provide both <query> and -o <output_path>, or use --batch <queries.json> -o <media_dir>.", file=sys.stderr)
        return 2
    res = fetch_image(args.query, args.output, providers=providers, orientation=args.orientation)
    if args.as_json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
    elif res.get("ok"):
        print(f"Saved {res['path']} ({res['width']}x{res['height']}) via {res['provider']} [{res['license']}]")
    else:
        print(f"No image fetched for {args.query!r}: {res.get('error')}", file=sys.stderr)
    return 0 if res.get("ok") else 1


def _cmd_frame(args: argparse.Namespace) -> int:
    shadow_opt = False if args.no_shadow else (True if args.shadow else None)
    out_path = frame_screenshot(
        args.src,
        args.output,
        ratio=args.ratio,
        style=args.style,
        padding=args.padding,
        alignment=args.align,
        bg_color=args.bg,
        shadow=shadow_opt,
    )
    if args.as_json:
        print(json.dumps({"ok": True, "output": str(out_path), "ratio": args.ratio, "style": args.style}, ensure_ascii=False, indent=2))
    else:
        print(f"Framed screenshot ({args.ratio}, {args.style}) -> {out_path}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="openppt",
        description="Pure-local PPTD v2 Studio, Lv.1 Design Linter, and deterministic PPTX engine.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_init = sub.add_parser("init", help="Scaffold a new PPTD deck from one of the 8 MIT templates")
    p_init.add_argument("-t", "--template", help="Template ID (e.g. consulting-clean, dark-keynote)")
    p_init.add_argument("-o", "--output", help="Destination directory for the new PPTD project")
    p_init.add_argument("--title", help="Override deck title in manifest")
    p_init.add_argument("--list-templates", action="store_true", help="List available starter templates")
    p_init.add_argument("--force", action="store_true", help="Overwrite non-empty output directory")
    p_init.add_argument("--json", action="store_true", dest="as_json", help="Output JSON")
    p_init.set_defaults(func=_cmd_init)

    p_serve = sub.add_parser("serve", help="Start the pure-Python OpenPPT Studio web server")
    p_serve.add_argument("--dir", help="PPTD project directory to open on startup")
    p_serve.add_argument("--host", default="127.0.0.1", help="Bind host (default: 127.0.0.1)")
    p_serve.add_argument("--port", type=int, default=55173, help="Bind port (default: 55173)")
    p_serve.add_argument("--daemon", action="store_true", help="Launch Studio in background (or reuse running instance on same port)")
    p_serve.add_argument("--open", action="store_true", help="Open Studio in default browser")
    p_serve.set_defaults(func=_cmd_serve)

    p_val = sub.add_parser("validate", help="Run static schema, WCAG contrast, and Lv.1 design linter")
    p_val.add_argument("src", help="PPTD project directory or .pptd manifest path")
    p_val.add_argument("--design", action="store_true", help="Show Lv.1 design audit score & suggestions")
    p_val.add_argument("--json", action="store_true", dest="as_json", help="Output JSON report")
    p_val.set_defaults(func=_cmd_validate)

    p_score = sub.add_parser("score", help="Score a PPTD deck or .pptx (Pure Gate + Auto-Genre + Dual-Track 100-pt Quality)")
    p_score.add_argument("src", help="PPTD project directory, .pptd manifest, or .pptx file path")
    p_score.add_argument("-o", "--output", help="Write Markdown (or JSON) score report to file")
    p_score.add_argument("--genre", choices=("auto", "keynote", "teaching", "consulting", "report"), default=None, help="Deck genre (auto | keynote | teaching | consulting | report; default: consulting)")
    p_score.add_argument("--density", choices=("executive", "presentation"), default=None, help="Legacy alias for --genre")
    p_score.add_argument("--rubric", choices=("v2", "v3"), default=None, help="Quality rubric track (v2: V5.1..V6.6 | v3: A1..A5 + B1..B6; auto-detected from keys)")
    p_score.add_argument("--render", action="store_true", help="Auto-render slides to PNGs & overview.jpg via LibreOffice")
    p_score.add_argument("--render-dir", help="Custom output directory for --render images")
    p_score.add_argument("--visual", help="Single-judge 100-pt quality scores (V5.1=8.5@P01:note,... or A1=6@..., or JSON)")
    p_score.add_argument("--visual-a", dest="visual_a", help="Judge A 100-pt quality scores for dual-judge arbitration")
    p_score.add_argument("--visual-b", dest="visual_b", help="Judge B 100-pt quality scores for dual-judge arbitration")
    p_score.add_argument("--visual-c", dest="visual_c", help="Judge C partial/full tie-breaker scores for flagged arbitration items")
    p_score.add_argument("--strict-evidence", action="store_true", help="Require page citations (P01/全稿) for any visual item scoring <70%%")
    p_score.add_argument("--buzzwords", help="Custom YAML file overriding built-in config/buzzwords.yaml")
    p_score.add_argument("--plan", help="Optional solution-plan.yaml checklist for check-item coverage audit")
    p_score.add_argument("--source-checked", action="store_true", help="Mark P0-1 data/rule fidelity as verified against source doc")
    p_score.add_argument("--no-rubric", action="store_true", help="Omit empty quality table when visual scores are not provided")
    p_score.add_argument("--strict-delivery", action="store_true", help="Exit with code 1 if deliveryStatus != DELIVERABLE (blocks content FAIL or uncompleted visual score)")
    p_score.add_argument("--min-score", type=float, default=None, help="Exit with code 1 if score is below threshold or Gate=BLOCK")
    p_score.add_argument("--json", action="store_true", dest="as_json", help="Output structured JSON")
    p_score.set_defaults(func=_cmd_score)

    p_exp = sub.add_parser("export", help="Convert a PPTD v2 project into native editable PPTX")
    p_exp.add_argument("src", help="PPTD project directory or .pptd manifest path")
    p_exp.add_argument("-o", "--output", help="Output .pptx path")
    p_exp.add_argument("--transition", choices=("fade", "morph", "none"), default="fade")
    p_exp.add_argument("--offline", action="store_true", help="Disable remote HTTP(S) image downloads (SSRF safe)")
    p_exp.add_argument("--no-validate", action="store_true", help="Skip pre-export validation")
    p_exp.add_argument("--force", action="store_true", help="Overwrite existing .pptx or export despite warnings")
    p_exp.add_argument("--json", action="store_true", dest="as_json", help="Output JSON summary")
    p_exp.set_defaults(func=_cmd_export)

    p_imp = sub.add_parser("import-pptx", help="Reverse-convert an existing .pptx into editable PPTD v2")
    p_imp.add_argument("src", help="Source .pptx file path")
    p_imp.add_argument("-o", "--output", required=True, help="Output PPTD project directory")
    p_imp.set_defaults(func=_cmd_import_pptx)

    p_img = sub.add_parser("images", help="Render PPTD slides to PNGs and stitched overview.jpg via LibreOffice (incremental cache)")
    p_img.add_argument("src", help="PPTD project directory or .pptd manifest path")
    p_img.add_argument("-o", "--output", required=True, help="Output image directory")
    p_img.add_argument("--dpi", type=int, default=110, help="Raster DPI (default: 110; use --hq for 150)")
    p_img.add_argument("--hq", action="store_true", help="High-quality 150 DPI rendering")
    p_img.add_argument("--no-cache", action="store_true", help="Bypass per-page SHA-1 incremental render cache")
    p_img.add_argument("--force", action="store_true", help="Overwrite non-empty output directory")
    p_img.add_argument("--json", action="store_true", dest="as_json", help="Output JSON summary")
    p_img.set_defaults(func=_cmd_images)

    p_bld = sub.add_parser("build", help="Single-pass pipeline: validate + score + export .pptx + incremental overview.jpg")
    p_bld.add_argument("src", help="PPTD project directory or .pptd manifest path")
    p_bld.add_argument("-o", "--output", help="Output .pptx path (default: <dir>/<stem>.pptx)")
    p_bld.add_argument("--report", help="Score report markdown path (default: <dir>/score-report.md)")
    p_bld.add_argument("--genre", choices=("auto", "keynote", "teaching", "consulting", "report"), default="report")
    p_bld.add_argument("--rubric", choices=("v2", "v3"), default="v3")
    p_bld.add_argument("--visual", help="Optional 100-pt quality scores")
    p_bld.add_argument("--plan", help="Optional solution-plan.yaml path")
    p_bld.add_argument("--source-checked", action="store_true")
    p_bld.add_argument("--transition", choices=("fade", "morph", "none"), default="fade")
    p_bld.add_argument("--offline", action="store_true", help="Disable remote image downloads during export")
    p_bld.add_argument("--dpi", type=int, default=100, help="Render DPI (default: 100; use --hq for 150)")
    p_bld.add_argument("--hq", action="store_true", help="High-quality 150 DPI rendering")
    p_bld.add_argument("--no-render", action="store_true", help="Skip LibreOffice slide rendering")
    p_bld.add_argument("--no-cache", action="store_true", help="Force full re-render without incremental cache")
    p_bld.add_argument("--strict-delivery", action="store_true", help="Exit 1 unless deliveryStatus == DELIVERABLE")
    p_bld.add_argument("--serve", action="store_true", help="Launch/hot-switch Studio daemon after build")
    p_bld.add_argument("--port", type=int, default=55173, help="Studio port when --serve is set")
    p_bld.add_argument("--json", action="store_true", dest="as_json", help="Output JSON summary")
    p_bld.set_defaults(func=_cmd_build)

    p_fimg = sub.add_parser("fetch-image", help="Zero-config license-checked stock/public image fetcher (Pexels/Openverse/Wikimedia)")
    p_fimg.add_argument("query", nargs="?", help="Search query (omit when using --batch)")
    p_fimg.add_argument("-o", "--output", required=True, help="Output image file path (or media/ dir with --batch)")
    p_fimg.add_argument("--batch", help="JSON file of [{query, file, orientation}] to download in parallel")
    p_fimg.add_argument("--providers", help="Comma-separated provider order (default: pexels,openverse,wikimedia)")
    p_fimg.add_argument("--orientation", choices=("landscape", "portrait", "square"), default="landscape")
    p_fimg.add_argument("--workers", type=int, default=4, help="Parallel download workers for --batch (default: 4)")
    p_fimg.add_argument("--json", action="store_true", dest="as_json", help="Output JSON")
    p_fimg.set_defaults(func=_cmd_fetch_image)

    p_frm = sub.add_parser("frame", help="Frame a raw screenshot onto a ratio-locked Swiss/Editorial canvas (pure Python)")
    p_frm.add_argument("src", help="Input raw screenshot path (.png/.jpg)")
    p_frm.add_argument("-o", "--output", required=True, help="Output framed PNG path")
    p_frm.add_argument("--ratio", choices=("21:9", "16:10", "16:9", "4:3", "1:1"), default="16:10")
    p_frm.add_argument("--style", choices=("swiss-grid", "swiss-ikb", "editorial-paper", "dark-subtle", "solid"), default="swiss-grid")
    p_frm.add_argument("--padding", choices=("compact", "standard", "spacious"), default="standard")
    p_frm.add_argument("--align", choices=("center", "top-left", "bottom-right"), default="center")
    p_frm.add_argument("--bg", help="Optional hex background color override (e.g. #FAF9F4)")
    p_frm.add_argument("--shadow", action="store_true", help="Force soft drop shadow")
    p_frm.add_argument("--no-shadow", action="store_true", help="Disable soft drop shadow")
    p_frm.add_argument("--json", action="store_true", dest="as_json", help="Output JSON summary")
    p_frm.set_defaults(func=_cmd_frame)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return int(args.func(args))


if __name__ == "__main__":
    sys.exit(main())

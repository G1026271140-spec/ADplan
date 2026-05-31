#!/usr/bin/env python3
"""Local preview and confirm-package server for AdPlan Auditor outputs.

This server is intentionally a post-generation layer. It previews whatever
modules already exist, then packages only the modules the user confirms:

- Excel analysis report
- Creative design reference images/prompts
- PPT design reference project/export, including guizang HTML decks and PPTmaster projects

It does not generate reports, images, or PPTX files.
"""
from __future__ import annotations

import argparse
import atexit
import ctypes
import datetime as dt
import html
import json
import mimetypes
import os
import posixpath
import re
import signal
import shutil
import sqlite3
import socket
import subprocess
import sys
import urllib.parse
import urllib.request
import webbrowser
from dataclasses import dataclass
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any

try:
    from adplan_paths import GUIZANG_PPT_ROOT, LOCAL_CASE_INDEX, LOCAL_CASE_LIBRARY_ROOT, LOCAL_CASES_MCP_ROOT, PPT_MASTER_ROOT
except ModuleNotFoundError:  # pragma: no cover - supports package-style imports in tests
    from scripts.adplan_paths import GUIZANG_PPT_ROOT, LOCAL_CASE_INDEX, LOCAL_CASE_LIBRARY_ROOT, LOCAL_CASES_MCP_ROOT, PPT_MASTER_ROOT

try:
    import openpyxl  # type: ignore
except Exception:  # pragma: no cover - optional dependency in user env
    openpyxl = None


REPO_ROOT = Path(__file__).resolve().parents[1]
DEFAULT_OUTPUT_ROOT = REPO_ROOT / "outputs"
DEFAULT_PPT_MASTER_ROOT = PPT_MASTER_ROOT
IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp", ".gif"}
PREVIEW_SUFFIXES = IMAGE_SUFFIXES | {".svg"}
LOCK_FILE_NAME = ".adplan_preview.lock"
SCREENSHOT_HEADER_HINTS = ("截图", "图片", "图像", "image", "screenshot", "素材截图", "素材文件")
LOCAL_CASES_PREVIEW_HOST = os.environ.get("LOCAL_CASES_PREVIEW_HOST", "127.0.0.1")
LOCAL_CASES_PREVIEW_PORT = int(os.environ.get("LOCAL_CASES_PREVIEW_PORT", "8765") or "8765")
LOCAL_CASE_REF_RE = re.compile(r"local://(?P<file_id>[^#\s]+)(?:#chunk-(?P<chunk_id>\d+))?", re.I)
WINDOWS_PATH_RE = re.compile(r"[A-Za-z]:\\[^\r\n\t|<>]+?\.(?:pdf|pptx?|docx?|xlsx?|png|jpe?g|webp)", re.I)
CASE_FILE_NAME_RE = re.compile(r"[^\\/\r\n\t|<>]+?\.(?:pdf|pptx?|docx?|xlsx?|png|jpe?g|webp)", re.I)


def port_available(host: str, port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.settimeout(0.2)
        return sock.connect_ex((host, port)) != 0


def choose_port(host: str, requested: int) -> int:
    if requested <= 0:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            sock.bind((host, 0))
            return int(sock.getsockname()[1])
    if port_available(host, requested):
        return requested
    for port in range(requested + 1, requested + 80):
        if port_available(host, port):
            return port
    raise RuntimeError(f"No available port found near {requested}.")


@dataclass
class ServerConfig:
    work_dir: Path
    report: Path | None
    design_dir: Path | None
    ppt_project: Path | None
    out_root: Path
    max_rows: int
    max_ppt_pages: int
    module_order: list[str]
    ppt_mode: str


def process_is_alive(pid: int) -> bool:
    if pid <= 0:
        return False
    if os.name == "nt":
        process_query_limited_information = 0x1000
        still_active = 259
        kernel32 = ctypes.windll.kernel32  # type: ignore[attr-defined]
        handle = kernel32.OpenProcess(process_query_limited_information, False, pid)
        if not handle:
            return False
        try:
            exit_code = ctypes.c_ulong()
            if not kernel32.GetExitCodeProcess(handle, ctypes.byref(exit_code)):
                return False
            return exit_code.value == still_active
        finally:
            kernel32.CloseHandle(handle)
    try:
        os.kill(pid, 0)
    except OSError:
        return False
    except PermissionError:
        return True
    return True


def lock_dir_for(config: ServerConfig) -> Path:
    if config.work_dir.is_file():
        return config.work_dir.parent
    return config.work_dir


def read_lock(lock_file: Path) -> dict[str, Any] | None:
    try:
        data = json.loads(lock_file.read_text(encoding="utf-8"))
    except Exception:
        return None
    if not isinstance(data, dict):
        return None
    pid = data.get("pid")
    if isinstance(pid, int) and process_is_alive(pid):
        return data
    try:
        lock_file.unlink()
    except FileNotFoundError:
        pass
    except OSError:
        pass
    return None


def claim_lock(lock_file: Path, url: str) -> dict[str, Any] | None:
    existing = read_lock(lock_file)
    if existing:
        return existing
    lock_file.parent.mkdir(parents=True, exist_ok=True)
    lock_file.write_text(
        json.dumps(
            {
                "pid": os.getpid(),
                "url": url,
                "port": urllib.parse.urlparse(url).port,
                "created_at": dt.datetime.now().isoformat(timespec="seconds"),
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    return None


def release_lock(lock_file: Path) -> None:
    try:
        data = json.loads(lock_file.read_text(encoding="utf-8"))
        if data.get("pid") != os.getpid():
            return
        lock_file.unlink()
    except FileNotFoundError:
        return
    except Exception:
        return


def to_abs(path: str | Path | None) -> Path | None:
    if path is None:
        return None
    return Path(path).expanduser().resolve()


def rel_to(path: Path, root: Path) -> str:
    try:
        return str(path.resolve().relative_to(root.resolve()))
    except Exception:
        return str(path)


def sanitize_name(text: str, fallback: str = "adplan-output") -> str:
    text = re.sub(r'[\\/:*?"<>|]+', "_", text.strip())
    text = re.sub(r"\s+", "_", text)
    text = text.strip("._-")
    return text[:80] or fallback


def normalize_module_order(value: str | list[str] | None) -> list[str]:
    aliases = {
        "report": "report",
        "excel": "report",
        "workbook": "report",
        "design": "design_images",
        "design_images": "design_images",
        "images": "design_images",
        "image": "design_images",
        "ppt": "ppt_reference",
        "ppt_reference": "ppt_reference",
        "pptmaster": "ppt_reference",
    }
    default = ["report", "design_images", "ppt_reference"]
    raw_items: list[str]
    if value is None:
        raw_items = []
    elif isinstance(value, str):
        raw_items = [item.strip() for item in value.split(",")]
    else:
        raw_items = [str(item).strip() for item in value]
    ordered: list[str] = []
    for item in raw_items:
        key = aliases.get(item.lower())
        if key and key not in ordered:
            ordered.append(key)
    for key in default:
        if key not in ordered:
            ordered.append(key)
    return ordered


def latest_path(paths: list[Path]) -> Path | None:
    existing = [p for p in paths if p.exists()]
    if not existing:
        return None
    return max(existing, key=lambda p: p.stat().st_mtime)


def find_report(work_dir: Path) -> Path | None:
    if work_dir.is_file() and work_dir.suffix.lower() == ".xlsx":
        return work_dir
    candidates = [
        p
        for p in work_dir.rglob("*.xlsx")
        if p.is_file() and "final_packages" not in {part.lower() for part in p.parts}
    ]
    return latest_path(candidates)


def design_dir_score(path: Path) -> tuple[float, int, int]:
    manifest = path / "design_reference_manifest.json"
    prompts = path / "设计参考图_PROMPTS.txt"
    image_count = sum(1 for p in path.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_SUFFIXES)
    signal_count = int(manifest.exists()) + int(prompts.exists()) + min(image_count, 10)
    mtime = max((p.stat().st_mtime for p in path.iterdir() if p.exists()), default=path.stat().st_mtime)
    return (mtime, signal_count, image_count)


def find_design_dir(work_dir: Path) -> Path | None:
    if work_dir.is_file():
        return None
    dirs: set[Path] = set()
    for marker in ["design_reference_manifest.json", "设计参考图_PROMPTS.txt"]:
        dirs.update(p.parent for p in work_dir.rglob(marker) if p.is_file())
    for p in work_dir.rglob("*"):
        if p.is_file() and p.suffix.lower() in IMAGE_SUFFIXES and ("design" in str(p.parent).lower() or "设计参考" in p.name):
            dirs.add(p.parent)
    if not dirs:
        return None
    return max(dirs, key=design_dir_score)


def is_ppt_project(path: Path) -> bool:
    return path.is_dir() and (
        (path / "exports").exists()
        or (path / "svg_final").exists()
        or (path / "svg_output").exists()
        or (path / "index.html").exists()
    )


def find_ppt_project(work_dir: Path) -> Path | None:
    if is_ppt_project(work_dir):
        return work_dir
    candidates = [p for p in work_dir.rglob("*") if p.is_dir() and is_ppt_project(p)]
    return latest_path(candidates)


def path_info(path: Path) -> dict[str, Any]:
    stat = path.stat()
    return {
        "name": path.name,
        "path": str(path),
        "size": stat.st_size,
        "mtime": dt.datetime.fromtimestamp(stat.st_mtime).isoformat(timespec="seconds"),
    }


def resolve_preview_asset_path(raw: str, report: Path) -> Path | None:
    raw = raw.strip().strip('"')
    if not raw:
        return None
    path = Path(raw).expanduser()
    candidates = [path] if path.is_absolute() else [REPO_ROOT / path, report.parent / path]
    for candidate in candidates:
        try:
            resolved = candidate.resolve()
        except Exception:
            continue
        if resolved.exists() and resolved.is_file():
            return resolved
    return None


def find_screenshot_column(headers: list[str]) -> int | None:
    for index, header in enumerate(headers):
        normalized = header.strip().lower()
        if any(hint in normalized for hint in SCREENSHOT_HEADER_HINTS):
            return index
    return None


def screenshot_images_from_rows(report: Path, rows: list[list[str]]) -> list[dict[str, Any]]:
    if len(rows) < 2:
        return []
    header_index = 0
    screenshot_col: int | None = None
    for index, row in enumerate(rows[:8]):
        screenshot_col = find_screenshot_column(row)
        if screenshot_col is not None:
            header_index = index
            break
    if screenshot_col is None:
        return []

    images: list[dict[str, Any]] = []
    seen: set[str] = set()
    for row_index, row in enumerate(rows[header_index + 1 :], start=header_index + 2):
        if screenshot_col >= len(row):
            continue
        raw = row[screenshot_col].strip()
        path = resolve_preview_asset_path(raw, report)
        if path is None or path.suffix.lower() not in PREVIEW_SUFFIXES:
            continue
        key = str(path)
        if key in seen:
            continue
        seen.add(key)
        label_parts = [value for value in row[:3] if value and value != raw]
        images.append(
            {
                "row": row_index,
                "label": " / ".join(label_parts[:2]) or path.name,
                "file": path_info(path),
                "source_cell": raw,
            }
        )
    return images


def normalize_header(value: str) -> str:
    return re.sub(r"[\s/_-]+", "", str(value or "").strip().lower())


def find_col(headers: list[str], *candidates: str) -> int | None:
    normalized = [normalize_header(header) for header in headers]
    normalized_candidates = [normalize_header(candidate) for candidate in candidates]
    for candidate in normalized_candidates:
        for index, header in enumerate(normalized):
            if candidate and (candidate == header or candidate in header or header in candidate):
                return index
    return None


def parse_local_case_ref(raw: str) -> dict[str, Any] | None:
    match = LOCAL_CASE_REF_RE.search(str(raw or ""))
    if not match:
        return None
    return {
        "file_id": match.group("file_id"),
        "chunk_id": int(match.group("chunk_id") or 1),
        "local_ref": match.group(0),
    }


def _candidate_local_case_names(raw_values: list[str]) -> list[str]:
    candidates: list[str] = []
    seen: set[str] = set()

    def add(value: str) -> None:
        value = str(value or "").strip().strip("\"'，,；;。")
        if not value:
            return
        try:
            value = Path(value).name if re.match(r"^[A-Za-z]:\\", value) else value
        except Exception:
            pass
        value = value.strip().strip("\"'，,；;。")
        key = value.casefold()
        if value and key not in seen:
            candidates.append(value)
            seen.add(key)

    for raw in raw_values:
        text = str(raw or "")
        for match in WINDOWS_PATH_RE.findall(text):
            add(match)
        for match in CASE_FILE_NAME_RE.findall(text):
            add(match)
        if re.match(r"^[A-Za-z]:\\", text):
            add(text)
    return candidates


def resolve_local_case_ref_from_index(raw_values: list[str]) -> dict[str, Any] | None:
    """Resolve legacy report rows that logged local paths instead of local:// refs.

    Older generated workbooks sometimes wrote a Windows path or just a file name in
    `来源链接/本地ID`. The preview rail only renders cards from `local://` refs, so
    this fallback looks up that file in the local case index and synthesizes the
    canonical reference shape.
    """
    if not LOCAL_CASE_INDEX.exists():
        return None
    candidates = _candidate_local_case_names(raw_values)
    if not candidates:
        return None
    try:
        conn = sqlite3.connect(str(LOCAL_CASE_INDEX))
        conn.row_factory = sqlite3.Row
        for candidate in candidates:
            rows = conn.execute(
                """
                SELECT file_id, file_name
                FROM files
                WHERE file_name = ?
                   OR file_path = ?
                   OR file_path LIKE ?
                ORDER BY
                  CASE
                    WHEN file_name = ? THEN 0
                    WHEN file_path = ? THEN 1
                    ELSE 2
                  END
                LIMIT 1
                """,
                (candidate, candidate, f"%{candidate}", candidate, candidate),
            ).fetchall()
            if rows:
                row = rows[0]
                file_id = str(row["file_id"])
                conn.close()
                return {"file_id": file_id, "chunk_id": 1, "local_ref": f"local://{file_id}#chunk-1"}
        conn.close()
    except Exception:
        return None
    return None


def local_cases_preview_base_url() -> str:
    return f"http://{LOCAL_CASES_PREVIEW_HOST}:{LOCAL_CASES_PREVIEW_PORT}"


def fetch_json(url: str, timeout: float = 0.45) -> Any:
    try:
        with urllib.request.urlopen(url, timeout=timeout) as response:  # noqa: S310 - local preview only
            raw = response.read(1_000_000).decode("utf-8")
        return json.loads(raw)
    except Exception:
        return None


def extract_local_case_references(report: Path | None, max_items: int = 36) -> list[dict[str, Any]]:
    if report is None or not report.exists() or openpyxl is None:
        return []
    references: list[dict[str, Any]] = []
    seen: set[tuple[str, int]] = set()
    try:
        wb = openpyxl.load_workbook(report, read_only=True, data_only=True)
        sheets = [ws for ws in wb.worksheets if "案例" in ws.title or "参考" in ws.title or "URL" in ws.title.upper()]
        for ws in sheets:
            header_row: list[str] | None = None
            for row_index, row in enumerate(ws.iter_rows(values_only=True), start=1):
                values = ["" if value is None else str(value) for value in row]
                if header_row is None:
                    has_ref_header = any("来源链接" in value or "本地ID" in value or "url/local" in value.lower() for value in values)
                    has_source_header = any("来源类型" in value or value.lower() in {"source", "local"} for value in values)
                    if has_ref_header or has_source_header:
                        header_row = values
                    continue

                joined = " ".join(values)
                source_col = find_col(header_row, "来源类型", "source")
                query_col = find_col(header_row, "检索词", "search query", "query")
                title_col = find_col(header_row, "案例名称/页面标题", "case title", "title")
                brand_col = find_col(header_row, "品牌/组织", "brand/company", "brand", "company")
                ref_col = find_col(header_row, "来源链接/本地ID", "url/local_ref", "source_url", "local_ref")
                domain_col = find_col(header_row, "来源域名/本地库", "domain", "local library")
                content_col = find_col(header_row, "可参考内容", "note/snippet", "snippet")
                module_col = find_col(header_row, "对应用户方案模块", "对应模块", "module")
                value_col = find_col(header_row, "参考价值", "reference value")
                include_col = find_col(header_row, "是否纳入评分", "纳入评分", "used in scoring")
                status_col = find_col(header_row, "使用状态", "include status", "status")

                def cell(index: int | None) -> str:
                    if index is None or index >= len(values):
                        return ""
                    return values[index].strip()

                parsed_ref = parse_local_case_ref(joined)
                if not parsed_ref:
                    parsed_ref = resolve_local_case_ref_from_index(
                        [
                            joined,
                            cell(ref_col),
                            cell(title_col),
                        ]
                    )
                if not parsed_ref:
                    continue
                key = (parsed_ref["file_id"], parsed_ref["chunk_id"])
                if key in seen:
                    continue
                seen.add(key)

                references.append(
                    {
                        **parsed_ref,
                        "sheet": ws.title,
                        "row": row_index,
                        "source_type": cell(source_col) or "Local",
                        "query": cell(query_col),
                        "title": cell(title_col) or parsed_ref["file_id"],
                        "brand": cell(brand_col),
                        "source_ref": cell(ref_col) or parsed_ref["local_ref"],
                        "source_domain": cell(domain_col) or "local_cases",
                        "content": cell(content_col),
                        "module": cell(module_col),
                        "reference_value": cell(value_col),
                        "used_in_scoring": cell(include_col),
                        "status": cell(status_col),
                    }
                )
                if len(references) >= max_items:
                    break
            if len(references) >= max_items:
                break
        wb.close()
    except Exception:
        return references
    return references


def enrich_local_case_references(references: list[dict[str, Any]]) -> list[dict[str, Any]]:
    if not references or not LOCAL_CASE_INDEX.exists():
        return references
    file_ids = sorted({str(ref.get("file_id") or "") for ref in references if ref.get("file_id")})
    if not file_ids:
        return references
    try:
        conn = sqlite3.connect(str(LOCAL_CASE_INDEX))
        conn.row_factory = sqlite3.Row
        placeholders = ",".join("?" for _ in file_ids)
        rows = conn.execute(
            f"SELECT file_id, file_name, file_type, file_path FROM files WHERE file_id IN ({placeholders})",
            file_ids,
        ).fetchall()
        by_id = {row["file_id"]: dict(row) for row in rows}
        conn.close()
    except Exception:
        return references
    for ref in references:
        row = by_id.get(str(ref.get("file_id") or ""))
        ref["case_available"] = bool(row)
        if row:
            ref["current_file_name"] = row.get("file_name") or ""
            ref["current_file_path"] = row.get("file_path") or ""
            ref["current_file_type"] = row.get("file_type") or ""
    return references


def read_local_cases_preview(report: Path | None) -> dict[str, Any]:
    base_url = local_cases_preview_base_url()
    stats = fetch_json(f"{base_url}/api/stats")
    references = enrich_local_case_references(extract_local_case_references(report))
    return {
        "url": base_url,
        "available": bool(stats),
        "stats": stats if isinstance(stats, dict) else None,
        "root": str(LOCAL_CASES_MCP_ROOT),
        "index": str(LOCAL_CASE_INDEX),
        "library_root": str(LOCAL_CASE_LIBRARY_ROOT),
        "launch_command": (
            f'python "{LOCAL_CASES_MCP_ROOT / "scripts" / "preview_server.py"}" '
            f'--source "{LOCAL_CASE_LIBRARY_ROOT}" --index "{LOCAL_CASE_INDEX}" --port {LOCAL_CASES_PREVIEW_PORT}'
        ),
        "references": references,
    }


def read_workbook_preview(report: Path | None, max_rows: int) -> dict[str, Any] | None:
    if report is None or not report.exists():
        return None
    data: dict[str, Any] = {"file": path_info(report), "sheets": [], "available": True}
    if openpyxl is None:
        data["warning"] = "openpyxl is unavailable; only file metadata can be shown."
        return data
    try:
        wb = openpyxl.load_workbook(report, read_only=True, data_only=True)
        for ws in wb.worksheets:
            rows: list[list[str]] = []
            for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                if idx > max_rows:
                    break
                values = ["" if value is None else str(value) for value in row]
                while values and values[-1] == "":
                    values.pop()
                rows.append(values)
            max_row = ws.max_row if isinstance(ws.max_row, int) else len(rows)
            max_column = ws.max_column if isinstance(ws.max_column, int) else max((len(row) for row in rows), default=0)
            data["sheets"].append(
                {
                    "name": ws.title,
                    "max_row": max_row,
                    "max_column": max_column,
                    "preview_rows": rows,
                    "screenshot_images": screenshot_images_from_rows(report, rows),
                    "truncated": max_row > max_rows,
                }
            )
        wb.close()
    except Exception as exc:
        data["warning"] = f"Workbook preview failed: {exc}"
    return data


def load_json(path: Path) -> Any:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return None


def read_design_preview(design_dir: Path | None) -> dict[str, Any] | None:
    if design_dir is None or not design_dir.exists():
        return None
    manifest_path = design_dir / "design_reference_manifest.json"
    prompt_path = design_dir / "设计参考图_PROMPTS.txt"
    manifest = load_json(manifest_path) if manifest_path.exists() else None
    image_files = sorted(
        [p for p in design_dir.iterdir() if p.is_file() and p.suffix.lower() in IMAGE_SUFFIXES],
        key=lambda p: p.name.lower(),
    )
    prompt_files = sorted(
        [p for p in design_dir.iterdir() if p.is_file() and p.name.endswith("_PROMPT.txt")],
        key=lambda p: p.name.lower(),
    )
    items = manifest.get("items", []) if isinstance(manifest, dict) else []
    image_by_name = {p.name: path_info(p) for p in image_files}
    prompt_by_name = {p.name: path_info(p) for p in prompt_files}
    normalized_items = []
    for item in items:
        if not isinstance(item, dict):
            continue
        image_name = str(item.get("image_filename") or "")
        prompt_name = str(item.get("prompt_filename") or "")
        normalized_items.append(
            {
                "design_part": item.get("design_part") or "",
                "reference_brand": item.get("reference_brand") or "",
                "planning_reference_value": item.get("planning_reference_value") or "",
                "judgment_label": item.get("judgment_label") or "",
                "optimization_suggestion": item.get("optimization_suggestion") or "",
                "prompt": item.get("prompt") or "",
                "status": item.get("status") or item.get("generation_status") or "",
                "image": image_by_name.get(image_name),
                "prompt_file": prompt_by_name.get(prompt_name),
            }
        )
    if not normalized_items:
        normalized_items = [{"image": path_info(p), "prompt_file": None, "prompt": ""} for p in image_files]
    return {
        "dir": path_info(design_dir),
        "manifest": path_info(manifest_path) if manifest_path.exists() else None,
        "combined_prompts": path_info(prompt_path) if prompt_path.exists() else None,
        "images": [path_info(p) for p in image_files],
        "prompt_files": [path_info(p) for p in prompt_files],
        "items": normalized_items,
        "available": True,
    }


def read_ppt_preview(ppt_project: Path | None, max_pages: int) -> dict[str, Any] | None:
    if ppt_project is None or not ppt_project.exists():
        return None
    exports_dir = ppt_project / "exports"
    export_files = sorted(exports_dir.glob("*.pptx"), key=lambda p: p.stat().st_mtime, reverse=True) if exports_dir.exists() else []
    preview_dir = ppt_project / "svg_final"
    if not preview_dir.exists():
        preview_dir = ppt_project / "svg_output"
    preview_files = (
        sorted([p for p in preview_dir.iterdir() if p.is_file() and p.suffix.lower() in PREVIEW_SUFFIXES], key=lambda p: p.name)
        if preview_dir.exists()
        else []
    )
    docs = [p for p in [ppt_project / "design_spec.md", ppt_project / "spec_lock.md", ppt_project / "README.md"] if p.exists()]
    html_entry = ppt_project / "index.html"
    html_assets = []
    if html_entry.exists():
        html_assets = [
            path_info(p)
            for p in sorted(
                [p for p in ppt_project.rglob("*") if p.is_file() and p.name != "index.html"],
                key=lambda p: p.as_posix().lower(),
            )
            if "node_modules" not in {part.lower() for part in p.parts}
        ]
    return {
        "dir": path_info(ppt_project),
        "mode": "html" if html_entry.exists() else "pptmaster",
        "exports": [path_info(p) for p in export_files],
        "preview_dir": path_info(preview_dir) if preview_dir.exists() else None,
        "preview_pages": [path_info(p) for p in preview_files[:max_pages]],
        "preview_truncated": len(preview_files) > max_pages,
        "docs": [path_info(p) for p in docs],
        "html_entry": path_info(html_entry) if html_entry.exists() else None,
        "html_assets": html_assets,
        "available": True,
    }


def build_state(config: ServerConfig) -> dict[str, Any]:
    report = config.report if config.report else find_report(config.work_dir)
    design_dir = config.design_dir if config.design_dir else find_design_dir(config.work_dir)
    ppt_project = config.ppt_project if config.ppt_project else find_ppt_project(config.work_dir)
    local_cases_preview = read_local_cases_preview(report)
    modules = {
        "report": read_workbook_preview(report, config.max_rows),
        "design_images": read_design_preview(design_dir),
        "ppt_reference": read_ppt_preview(ppt_project, config.max_ppt_pages),
    }
    return {
        "generated_at": dt.datetime.now().isoformat(timespec="seconds"),
        "work_dir": str(config.work_dir),
        "out_root": str(config.out_root),
        "modules": modules,
        "local_cases_preview": local_cases_preview,
        "module_order": config.module_order,
        "available_modules": {key: value is not None for key, value in modules.items()},
    }


def copy_file(src: Path, dst_dir: Path) -> Path:
    dst_dir.mkdir(parents=True, exist_ok=True)
    dst = dst_dir / src.name
    shutil.copy2(src, dst)
    return dst


def copy_tree_contents(src: Path, dst: Path) -> None:
    dst.mkdir(parents=True, exist_ok=True)
    for item in src.iterdir():
        target = dst / item.name
        if item.is_dir():
            shutil.copytree(item, target, dirs_exist_ok=True)
        else:
            shutil.copy2(item, target)


def package_outputs(config: ServerConfig, payload: dict[str, Any]) -> dict[str, Any]:
    state = build_state(config)
    include = payload.get("include") or {}
    selected = {key: bool(include.get(key)) and bool(state["available_modules"].get(key)) for key in state["available_modules"]}
    if not any(selected.values()):
        raise ValueError("No available module was selected for packaging.")

    base_name = sanitize_name(Path(config.work_dir).name if config.work_dir else "adplan-output")
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    final_dir = config.out_root / f"{base_name}-final-{stamp}"
    final_dir.mkdir(parents=True, exist_ok=False)

    copied: dict[str, Any] = {}
    modules = state["modules"]

    if selected.get("report") and modules["report"]:
        report_path = Path(modules["report"]["file"]["path"])
        copied["report"] = [str(copy_file(report_path, final_dir / "01_分析报告"))]

    if selected.get("design_images") and modules["design_images"]:
        src_dir = Path(modules["design_images"]["dir"]["path"])
        target = final_dir / "02_创意设计图"
        copy_tree_contents(src_dir, target)
        copied["design_images"] = [str(target)]

    if selected.get("ppt_reference") and modules["ppt_reference"]:
        ppt = modules["ppt_reference"]
        target = final_dir / "03_PPT设计参考"
        target.mkdir(parents=True, exist_ok=True)
        copied_files: list[str] = []
        if ppt.get("mode") == "html" and ppt.get("html_entry"):
            src_dir = Path(ppt["dir"]["path"])
            copy_tree_contents(src_dir, target / "html_deck")
            (target / "GUIZANG_PPT_PROJECT_PATH.txt").write_text(str(src_dir), encoding="utf-8")
            copied_files.append(str(target / "html_deck"))
            copied_files.append(str(target / "GUIZANG_PPT_PROJECT_PATH.txt"))
        else:
            src_dir = Path(ppt["dir"]["path"])
            copy_tree_contents(src_dir, target / "ppt_project")
            copied_files.append(str(target / "ppt_project"))
            for item in ppt.get("exports", []):
                copied_files.append(str(copy_file(Path(item["path"]), target / "exports")))
            for item in ppt.get("docs", []):
                copied_files.append(str(copy_file(Path(item["path"]), target / "project_docs")))
            preview_dir = ppt.get("preview_dir")
            if preview_dir:
                src_preview = Path(preview_dir["path"])
                if src_preview.exists():
                    copy_tree_contents(src_preview, target / src_preview.name)
                    copied_files.append(str(target / src_preview.name))
            (target / "PPTMASTER_PROJECT_PATH.txt").write_text(str(src_dir), encoding="utf-8")
            copied_files.append(str(target / "PPTMASTER_PROJECT_PATH.txt"))
        copied["ppt_reference"] = copied_files

    manifest = {
        "created_at": dt.datetime.now().isoformat(timespec="seconds"),
        "work_dir": str(config.work_dir),
        "included_modules": selected,
        "source_modules": state["modules"],
        "copied": copied,
        "review_notes": str(payload.get("notes") or "").strip(),
        "final_dir": str(final_dir),
    }
    manifest_path = final_dir / "final_manifest.json"
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding="utf-8")
    readme_lines = [
        "# AdPlan Auditor Final Package",
        "",
        f"Created at: {manifest['created_at']}",
        f"Source: {config.work_dir}",
        "",
        "Included modules:",
        f"- 分析报告: {'yes' if selected.get('report') else 'no'}",
        f"- 创意设计图: {'yes' if selected.get('design_images') else 'no'}",
        f"- PPT设计参考: {'yes' if selected.get('ppt_reference') else 'no'}",
        "",
        "See `final_manifest.json` for source paths and copied files.",
    ]
    (final_dir / "README.md").write_text("\n".join(readme_lines) + "\n", encoding="utf-8")
    return {"ok": True, "final_dir": str(final_dir), "manifest": str(manifest_path), "included_modules": selected}


def feedback_path(config: ServerConfig) -> Path:
    target_dir = config.work_dir.parent if config.work_dir.is_file() else config.work_dir
    return target_dir / "preview_feedback.json"


def normalize_feedback(payload: dict[str, Any]) -> dict[str, str]:
    feedback = payload.get("feedback") if isinstance(payload.get("feedback"), dict) else {}
    legacy_notes = str(payload.get("notes") or "").strip()
    normalized = {
        "report": str(feedback.get("report") or "").strip(),
        "design_images": str(feedback.get("design_images") or "").strip(),
        "ppt_reference": str(feedback.get("ppt_reference") or "").strip(),
        "general": str(feedback.get("general") or legacy_notes).strip(),
    }
    return normalized


def has_feedback(feedback: dict[str, str]) -> bool:
    return any(value.strip() for value in feedback.values())


def save_preview_feedback(config: ServerConfig, payload: dict[str, Any]) -> dict[str, Any]:
    state = build_state(config)
    include = payload.get("include") or {}
    feedback = normalize_feedback(payload)
    selected = {key: bool(include.get(key)) and bool(state["available_modules"].get(key)) for key in state["available_modules"]}
    data = {
        "created_at": dt.datetime.now().isoformat(timespec="seconds"),
        "work_dir": str(config.work_dir),
        "selected_modules": selected,
        "available_modules": state["available_modules"],
        "feedback": feedback,
        "next_step": "return_to_codex_and_confirm_regeneration",
    }
    path = feedback_path(config)
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"ok": True, "needs_revision": True, "feedback_path": str(path), "feedback": feedback}


def open_folder(path: Path) -> None:
    try:
        if os.name == "nt":
            os.startfile(str(path))  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception:
        pass


def confirm_outputs(config: ServerConfig, payload: dict[str, Any]) -> dict[str, Any]:
    feedback = normalize_feedback(payload)
    if has_feedback(feedback):
        return save_preview_feedback(config, payload)
    result = package_outputs(config, payload)
    final_dir = Path(result["final_dir"])
    open_folder(final_dir)
    result["needs_revision"] = False
    result["opened_folder"] = str(final_dir)
    return result


HTML_PAGE = r"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>AdPlan Auditor 预览确认</title>
  <style>
    :root {
      color-scheme: light;
      --bg: #f6f7f9;
      --panel: #ffffff;
      --ink: #17202a;
      --muted: #697586;
      --line: #d8dee8;
      --accent: #126e5a;
      --accent-2: #e8f3ef;
      --warn: #8a5a00;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: "Microsoft YaHei", "PingFang SC", Arial, sans-serif;
      background: #edf2f7;
      color: var(--ink);
      font-size: 14px;
      display: grid;
      grid-template-columns: minmax(0, 1fr) 430px;
      align-items: start;
      min-height: 100vh;
      overflow-x: hidden;
    }
    .right-rail {
      min-height: 100vh;
      height: 100vh;
      position: sticky;
      top: 0;
      overflow: auto;
      border-inline: 1px solid var(--line);
    }
    .guide-toggle {
      position: fixed;
      left: 18px;
      top: 18px;
      z-index: 95;
      border: 1px solid #93c6b4;
      border-radius: 999px;
      background: #126e5a;
      color: #fff;
      cursor: pointer;
      font-weight: 800;
      padding: 10px 14px;
      box-shadow: 0 14px 34px rgba(18, 110, 90, .22);
    }
    .guide-toggle:hover {
      background: #0f5f4e;
    }
    .guide-close {
      border: 1px solid #b8d4ca;
      border-radius: 8px;
      background: #f4faf7;
      color: #126e5a;
      cursor: pointer;
      font-size: 12px;
      font-weight: 800;
      padding: 7px 9px;
      white-space: nowrap;
    }
    .guide-close:hover {
      background: #e7f4ef;
    }
    .guide-head {
      display: flex;
      align-items: flex-start;
      justify-content: space-between;
      gap: 12px;
    }
    .sidebar {
      position: fixed;
      left: 16px;
      top: 16px;
      bottom: 16px;
      z-index: 90;
      width: 280px;
      overflow: auto;
      background: #fbfcfe;
      border: 1px solid #c7ddd4;
      border-radius: 14px;
      padding: 16px 14px 24px;
      box-shadow: 0 24px 60px rgba(15, 45, 38, .22);
      transition: transform .18s ease, opacity .18s ease;
    }
    .faq-drawer-rail {
      position: fixed;
      left: 312px;
      top: 16px;
      bottom: 16px;
      z-index: 89;
      width: min(560px, calc(100vw - 340px));
      overflow: auto;
      background: linear-gradient(180deg, #eef7f3 0%, #f9fcfb 100%);
      border: 1px solid #c7ddd4;
      border-radius: 14px;
      padding: 16px;
      box-shadow: 0 24px 60px rgba(15, 45, 38, .16);
      transition: transform .18s ease, opacity .18s ease;
    }
    body.guide-collapsed .sidebar {
      transform: translateX(calc(-100% - 40px));
      opacity: 0;
      pointer-events: none;
    }
    body.guide-collapsed .faq-drawer-rail {
      transform: translateX(-920px);
      opacity: 0;
      pointer-events: none;
    }
    body:not(.guide-collapsed) .guide-toggle {
      opacity: 0;
      pointer-events: none;
    }
    .faq-drawer-placeholder,
    .faq-drawer-card {
      border: 1px solid #c2dbd1;
      border-radius: 12px;
      background: rgba(255,255,255,.86);
      box-shadow: 0 14px 36px rgba(21, 57, 47, .10);
    }
    .faq-drawer-placeholder {
      color: #526273;
      font-size: 12px;
      line-height: 1.65;
      padding: 16px;
    }
    .faq-drawer-placeholder strong {
      display: block;
      margin-bottom: 8px;
      color: #203329;
      font-size: 13px;
    }
    .faq-drawer-card {
      padding: 16px;
    }
    .faq-drawer-card h2 {
      margin: 0 0 12px;
      color: #123d34;
      font-size: 18px;
      line-height: 1.35;
    }
    .faq-drawer-body {
      color: #334155;
      font-size: 12px;
      line-height: 1.68;
    }
    .guide-nav-panel {
      background: linear-gradient(180deg, #e6f2ee 0%, #f5faf8 100%);
      border: 1px solid #c9ded6;
      border-radius: 12px;
      padding: 12px;
    }
    .guide-faq-panel {
      background: linear-gradient(180deg, #f0f7f4 0%, #fbfdfc 100%);
      border: 1px solid #d3e5de;
      border-radius: 12px;
      padding: 12px;
    }
    .center-shell {
      min-width: 0;
      background: #f4f7fb;
      border-inline: 1px solid var(--line);
      box-shadow: inset 0 1px 0 rgba(255,255,255,.7);
    }
    .right-rail {
      background: #f7fbf8;
      border-left: 1px solid var(--line);
      border-right: 0;
      padding: 16px 14px 24px;
    }
    .rail-title {
      font-size: 15px;
      font-weight: 800;
      margin-bottom: 4px;
    }
    .rail-subtitle {
      color: var(--muted);
      font-size: 12px;
      line-height: 1.55;
      margin-bottom: 12px;
    }
    .guide-title {
      font-size: 15px;
      font-weight: 800;
      margin-bottom: 4px;
    }
    .guide-subtitle {
      color: var(--muted);
      font-size: 12px;
      line-height: 1.55;
      margin-bottom: 12px;
    }
    .guide-section {
      border-top: 1px solid var(--line);
      padding-top: 12px;
      margin-top: 12px;
    }
    .guide-section h3 {
      margin: 0 0 8px;
      font-size: 13px;
    }
    .guide-link {
      display: block;
      padding: 7px 8px;
      border-radius: 6px;
      color: var(--ink);
      border: 1px solid rgba(216, 222, 232, .8);
    }
    .guide-link:hover {
      filter: brightness(.98);
      border-color: #8fb9aa;
    }
    .guide-list .guide-link:nth-child(1) { background: #f8fcfa; }
    .guide-list .guide-link:nth-child(2) { background: #eef8f4; }
    .guide-list .guide-link:nth-child(3) { background: #e5f2ed; }
    .guide-list .guide-link:nth-child(4) { background: #dcece6; }
    .guide-list .guide-link:nth-child(5) { background: #d2e5de; }
    .guide-repo-note {
      margin: 10px 0 12px;
      border: 1px solid #cfe3db;
      border-radius: 10px;
      background: #f7fbf9;
      padding: 10px;
      color: #526273;
      font-size: 12px;
      line-height: 1.55;
    }
    .guide-repo-button,
    .preview-repo-button {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 7px;
      margin-top: 8px;
      padding: 9px 10px;
      border: 1px solid #0969da;
      border-radius: 8px;
      background: #0969da;
      color: #fff;
      font-weight: 800;
    }
    .guide-repo-button:hover,
    .preview-repo-button:hover {
      background: #0757b8;
      color: #fff;
    }
    .guide-repo-button {
      width: 100%;
    }
    .github-icon {
      width: 16px;
      height: 16px;
      flex: 0 0 auto;
      fill: currentColor;
    }
    .preview-repo-button {
      width: auto;
      min-width: 0;
      margin-top: 0;
      padding: 10px 14px;
      white-space: nowrap;
    }
    .guide-list {
      display: grid;
      gap: 8px;
    }
    .guide-item {
      border-left: 3px solid #98b7aa;
      padding-left: 8px;
      line-height: 1.45;
      font-size: 12px;
    }
    .guide-item strong {
      display: block;
      font-size: 12px;
      color: #27333f;
    }
    .flow-step {
      display: grid;
      grid-template-columns: 26px minmax(0, 1fr);
      gap: 8px;
      align-items: start;
      margin-bottom: 9px;
      font-size: 12px;
      line-height: 1.45;
    }
    .flow-letter {
      display: inline-grid;
      place-items: center;
      width: 24px;
      height: 24px;
      border-radius: 50%;
      background: #eaf2ed;
      color: var(--accent);
      font-weight: 800;
    }
    .flow-step strong {
      display: block;
      font-size: 12px;
    }
    header {
      position: sticky;
      top: 0;
      z-index: 3;
      background: rgba(244,247,251,.96);
      border-bottom: 1px solid var(--line);
      backdrop-filter: blur(8px);
    }
    .bar {
      max-width: 1440px;
      margin: 0 auto;
      padding: 16px 24px 16px 126px;
      display: flex;
      gap: 16px;
      align-items: center;
      justify-content: space-between;
    }
    h1 {
      margin: 0;
      font-size: 20px;
      font-weight: 700;
    }
    .path {
      margin-top: 4px;
      color: var(--muted);
      font-size: 12px;
      word-break: break-all;
    }
    .actions {
      display: flex;
      gap: 10px;
      align-items: center;
      flex-wrap: wrap;
      justify-content: flex-end;
    }
    button {
      border: 1px solid var(--line);
      background: #fff;
      color: var(--ink);
      padding: 9px 12px;
      border-radius: 6px;
      cursor: pointer;
      font-weight: 600;
    }
    button.primary {
      background: var(--accent);
      color: #fff;
      border-color: var(--accent);
    }
    button:disabled { opacity: .45; cursor: not-allowed; }
    main {
      max-width: 1440px;
      margin: 0 auto;
      padding: 20px 24px 48px;
    }
    .section-band {
      padding: 0;
      background: transparent;
      border: 0;
      border-radius: 0;
    }
    .section-band > .section-head {
      background: #fff;
    }
    .module-switches {
      display: flex;
      gap: 10px;
      flex-wrap: wrap;
      margin-bottom: 16px;
    }
    label.switch {
      display: flex;
      gap: 8px;
      align-items: center;
      border: 1px solid var(--line);
      background: var(--panel);
      padding: 9px 12px;
      border-radius: 6px;
    }
    label.switch.unavailable {
      color: var(--muted);
      background: #f1f3f6;
    }
    section {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      margin-bottom: 18px;
      overflow: hidden;
    }
    .section-head {
      padding: 14px 16px;
      border-bottom: 1px solid var(--line);
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 14px;
    }
    h2 {
      margin: 0;
      font-size: 17px;
    }
    .meta {
      color: var(--muted);
      font-size: 12px;
      word-break: break-all;
    }
    .content { padding: 16px; }
    .tabs {
      display: flex;
      gap: 8px;
      flex-wrap: wrap;
      margin-bottom: 12px;
    }
    .tab {
      padding: 7px 10px;
      border: 1px solid var(--line);
      background: #fff;
      border-radius: 6px;
      cursor: pointer;
    }
    .tab.active {
      border-color: var(--accent);
      background: var(--accent-2);
      color: var(--accent);
    }
    .table-wrap {
      max-height: 520px;
      overflow: auto;
      border: 1px solid var(--line);
      border-radius: 6px;
    }
    table {
      border-collapse: collapse;
      min-width: 100%;
      font-size: 12px;
    }
    td {
      border: 1px solid var(--line);
      padding: 7px 8px;
      vertical-align: top;
      min-width: 90px;
      max-width: 360px;
      white-space: pre-wrap;
      overflow-wrap: anywhere;
      word-break: break-word;
      line-break: anywhere;
      line-height: 1.45;
      background: #fff;
    }
    tr:first-child td {
      position: sticky;
      top: 0;
      background: #f0f4f7;
      font-weight: 700;
      z-index: 1;
    }
    .grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(280px, 1fr));
      gap: 14px;
    }
    .card {
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #fff;
      overflow: hidden;
    }
    .design-image-button {
      display: block;
      width: 100%;
      padding: 0;
      border: 0;
      background: transparent;
      cursor: zoom-in;
    }
    .design-image-button:hover img {
      filter: brightness(.97);
    }
    .card img {
      width: 100%;
      aspect-ratio: 16 / 10;
      object-fit: contain;
      background: #eef1f4;
      display: block;
    }
    .card-body {
      padding: 12px;
    }
    .report-gallery {
      margin-top: 16px;
      border-top: 1px solid var(--line);
      padding-top: 14px;
    }
    .report-gallery-head {
      display: flex;
      justify-content: space-between;
      gap: 12px;
      align-items: baseline;
      margin-bottom: 10px;
    }
    .report-gallery-head strong {
      font-size: 14px;
    }
    .screenshot-grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(180px, 1fr));
      gap: 12px;
    }
    .screenshot-card {
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #fff;
      overflow: hidden;
      cursor: zoom-in;
      text-align: left;
      padding: 0;
      color: inherit;
      font: inherit;
    }
    .screenshot-card:hover {
      border-color: var(--accent);
      box-shadow: 0 6px 18px rgba(23, 32, 42, .10);
    }
    .screenshot-card img {
      width: 100%;
      height: 150px;
      object-fit: contain;
      background: #eef1f4;
      display: block;
    }
    .screenshot-caption {
      padding: 8px 10px;
      min-height: 54px;
    }
    .screenshot-caption strong {
      display: block;
      font-size: 12px;
      margin-bottom: 4px;
      overflow-wrap: anywhere;
    }
    .modal {
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, .78);
      display: none;
      align-items: center;
      justify-content: center;
      padding: 28px;
      z-index: 20;
    }
    .modal.open { display: flex; }
    .modal-panel {
      max-width: min(1120px, 96vw);
      max-height: 92vh;
      background: #fff;
      border-radius: 8px;
      overflow: hidden;
      box-shadow: 0 18px 70px rgba(0,0,0,.32);
    }
    .modal-head {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 16px;
      padding: 10px 12px;
      border-bottom: 1px solid var(--line);
    }
    .modal-head button {
      border: 1px solid var(--line);
      background: #fff;
      border-radius: 6px;
      padding: 6px 10px;
      cursor: pointer;
    }
    .modal-panel img {
      display: block;
      max-width: 96vw;
      max-height: calc(92vh - 48px);
      object-fit: contain;
      background: #eef1f4;
    }
    .card-title {
      font-weight: 700;
      margin-bottom: 6px;
    }
    .pill {
      display: inline-block;
      border-radius: 999px;
      padding: 3px 8px;
      background: var(--accent-2);
      color: var(--accent);
      font-size: 12px;
      margin: 0 6px 6px 0;
    }
    .prompt {
      max-height: 160px;
      overflow: auto;
      white-space: pre-wrap;
      color: #334155;
      background: #f8fafc;
      border: 1px solid var(--line);
      padding: 8px;
      border-radius: 6px;
      font-size: 12px;
      margin-top: 8px;
    }
    .ppt-frame {
      width: 100%;
      aspect-ratio: 16 / 9;
      border: 1px solid var(--line);
      background: #f8fafc;
    }
    .ppt-viewer {
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #0f172a;
      padding: 14px;
      overflow: hidden;
    }
    .ppt-stage {
      aspect-ratio: 16 / 9;
      width: 100%;
      background: #0b1020;
      border-radius: 6px;
      overflow: hidden;
      display: flex;
      align-items: center;
      justify-content: center;
    }
    .ppt-stage .ppt-frame {
      border: 0;
      width: 100%;
      height: 100%;
      animation: slideFade .18s ease-out;
    }
    .ppt-controls {
      margin-top: 12px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      color: #fff;
    }
    .ppt-controls button {
      background: #172033;
      color: #fff;
      border-color: #334155;
    }
    .feedback-box {
      margin-top: 14px;
      border-top: 1px solid var(--line);
      padding-top: 14px;
    }
    .feedback-box label {
      display: block;
      font-weight: 700;
      margin-bottom: 8px;
    }
    @keyframes slideFade {
      from { opacity: .25; transform: translateX(10px); }
      to { opacity: 1; transform: translateX(0); }
    }
    .status {
      margin-top: 12px;
      padding: 10px 12px;
      border-radius: 6px;
      border: 1px solid var(--line);
      background: #fff;
      min-height: 40px;
      word-break: break-all;
    }
    .empty {
      padding: 28px;
      color: var(--muted);
      text-align: center;
      border: 1px dashed var(--line);
      border-radius: 8px;
      background: #fff;
    }
    textarea {
      width: 100%;
      min-height: 70px;
      resize: vertical;
      border: 1px solid var(--line);
      border-radius: 6px;
      padding: 10px;
      font: inherit;
    }
    .case-link-panel {
      display: grid;
      grid-template-columns: 1fr;
      gap: 14px;
      align-items: start;
      margin-bottom: 14px;
    }
    .case-actions {
      display: flex;
      flex-wrap: wrap;
      gap: 8px;
      margin-top: 10px;
    }
    .case-action {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      border: 1px solid var(--line);
      border-radius: 6px;
      padding: 8px 10px;
      background: #fff;
      font-weight: 700;
    }
    .case-action.primary {
      background: var(--accent);
      border-color: var(--accent);
      color: #fff;
    }
    .case-status {
      border: 1px solid var(--line);
      border-radius: 8px;
      padding: 12px;
      background: #f8fafc;
      line-height: 1.65;
    }
    .case-status strong {
      color: var(--accent);
    }
    .case-card-mini {
      display: grid;
      grid-template-columns: 96px minmax(0, 1fr);
      gap: 12px;
      border: 1px solid var(--line);
      border-radius: 8px;
      background: #fff;
      overflow: hidden;
    }
    .case-thumb {
      display: block;
      width: 96px;
      height: 132px;
      object-fit: cover;
      background: #eef1f4;
      border-right: 1px solid var(--line);
    }
    .case-mini-body {
      padding: 10px 10px 10px 0;
      min-width: 0;
    }
    .case-mini-title {
      font-weight: 800;
      overflow-wrap: anywhere;
      margin-bottom: 6px;
    }
    .case-mini-snippet {
      color: #334155;
      font-size: 12px;
      line-height: 1.5;
      max-height: 72px;
      overflow: hidden;
      margin-top: 6px;
    }
    .faq-title {
      margin: 0 0 8px;
      font-size: 13px;
      color: #263341;
    }
    .faq-group {
      border: 1px solid var(--line);
      border-radius: 8px;
      margin-bottom: 10px;
      overflow: visible;
      transition: border-color .14s ease, box-shadow .14s ease, transform .14s ease;
    }
    .faq-group:nth-of-type(1) { background: #f8fcfa; }
    .faq-group:nth-of-type(2) { background: #f3faf7; }
    .faq-group:nth-of-type(3) { background: #eef7f3; }
    .faq-group:nth-of-type(4) { background: #e8f3ee; }
    .faq-group:nth-of-type(5) { background: #e2eee8; }
    .faq-group:nth-of-type(6) { background: #dce9e3; }
    .faq-group:nth-of-type(7) { background: #d6e5dd; }
    .faq-group:nth-of-type(8) { background: #d0e0d8; }
    .faq-group summary {
      list-style: none;
      cursor: pointer;
      padding: 10px 12px;
      display: flex;
      justify-content: space-between;
      gap: 10px;
      align-items: center;
      font-weight: 800;
      color: #223041;
    }
    .faq-group.is-active {
      border-color: #6fb49f;
      box-shadow: inset 3px 0 0 #126e5a, 0 8px 18px rgba(18, 110, 90, .10);
      transform: translateX(2px);
    }
    .faq-group summary::-webkit-details-marker {
      display: none;
    }
    .faq-group summary::after {
      content: "›";
      color: var(--muted);
      font-size: 18px;
      line-height: 1;
    }
    .faq-group.is-active summary::after {
      color: var(--accent);
    }
    .faq-content {
      display: none;
    }
    .faq-drawer-body p {
      margin: 0 0 8px;
    }
    .faq-drawer-body p:last-child {
      margin-bottom: 0;
    }
    code {
      font-family: Consolas, "Microsoft YaHei", monospace;
      font-size: 11px;
      background: #eef3f6;
      border: 1px solid #d9e1e8;
      border-radius: 4px;
      padding: 1px 4px;
      overflow-wrap: anywhere;
    }
    .faq-mini-link {
      display: inline-block;
      margin-top: 6px;
      color: var(--accent);
      font-weight: 700;
    }
    .faq-list {
      margin: 0;
      padding-left: 18px;
    }
    .faq-list li {
      margin-bottom: 6px;
    }
    .addon-subnav {
      display: grid;
      grid-template-columns: 168px minmax(0, 1fr);
      gap: 8px;
      margin: 8px 0 10px;
      min-height: 430px;
      position: relative;
    }
    .addon-node {
      position: relative;
      border: 1px solid #c4dbd2;
      border-radius: 8px;
      background: #f7fbf9;
      overflow: visible;
      grid-column: 1;
    }
    .addon-trigger {
      cursor: pointer;
      padding: 8px 10px;
      font-weight: 800;
      color: #183c33;
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 8px;
    }
    .addon-trigger::after {
      content: "›";
      color: var(--accent);
      font-size: 18px;
      line-height: 1;
      font-weight: 700;
    }
    .addon-drawer {
      position: absolute;
      left: 176px;
      top: 0;
      z-index: 30;
      width: calc(528px - 202px);
      max-height: 420px;
      overflow: auto;
      border: 1px solid #b8d4ca;
      border-radius: 10px;
      background: #ffffff;
      box-shadow: 0 18px 45px rgba(21, 57, 47, .18);
      padding: 12px;
      opacity: 0;
      transform: translateX(-6px);
      pointer-events: none;
      transition: opacity .14s ease, transform .14s ease;
    }
    .addon-node:first-child .addon-drawer {
      opacity: 1;
      transform: translateX(0);
      pointer-events: auto;
    }
    .addon-subnav:has(.addon-node:nth-child(n+2):hover) .addon-node:first-child .addon-drawer,
    .addon-subnav:has(.addon-node:nth-child(n+2):focus-within) .addon-node:first-child .addon-drawer {
      opacity: 0;
      transform: translateX(-6px);
      pointer-events: none;
    }
    .addon-node:hover .addon-drawer,
    .addon-node:focus-within .addon-drawer {
      opacity: 1;
      transform: translateX(0);
      pointer-events: auto;
    }
    .addon-drawer-head {
      display: flex;
      justify-content: space-between;
      gap: 8px;
      align-items: baseline;
      margin-bottom: 10px;
    }
    .addon-drawer-head strong {
      color: #143d34;
    }
    .addon-card-grid {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 8px;
    }
    .addon-card {
      border: 1px solid #d7e7e0;
      border-radius: 8px;
      background: #f8fcfa;
      padding: 9px;
      min-height: 86px;
    }
    .addon-card strong {
      display: block;
      color: #123d34;
      margin-bottom: 5px;
      font-size: 12px;
    }
    .addon-card span {
      display: block;
      color: #506174;
      font-size: 11px;
      line-height: 1.45;
    }
    @media (max-width: 1080px) {
      body { grid-template-columns: minmax(0, 1fr); }
      .right-rail { grid-column: 1 / -1; min-height: auto; height: auto; position: static; }
      .sidebar {
        width: min(280px, calc(100vw - 32px));
      }
      .faq-drawer-rail {
        left: min(312px, calc(100vw - 32px));
        width: min(560px, calc(100vw - 344px));
      }
      .center-shell { border-right: 0; }
      .case-link-panel {
        grid-template-columns: 1fr;
      }
      .addon-drawer {
        position: static;
        width: auto;
        max-height: none;
        margin: 0 8px 8px;
        opacity: 1;
        transform: none;
        pointer-events: auto;
        box-shadow: none;
      }
      .addon-card-grid {
        grid-template-columns: 1fr;
      }
      .addon-subnav {
        display: grid;
        grid-template-columns: 1fr;
        min-height: auto;
      }
      .addon-trigger::after {
        content: "";
      }
    }
    @media (max-width: 720px) {
      body { grid-template-columns: 1fr; }
      .sidebar {
        left: 12px;
        right: 12px;
        top: 12px;
        bottom: 48vh;
        width: auto;
      }
      .faq-drawer-rail {
        left: 12px;
        right: 12px;
        top: 54vh;
        bottom: 12px;
        width: auto;
      }
      .bar {
        padding: 14px 16px 14px 112px;
        align-items: stretch;
        flex-direction: column;
      }
      .center-shell,
      .right-rail {
        position: static;
        min-height: auto;
        height: auto;
        border-inline: 0;
      }
      .center-shell { border-top: 1px solid var(--line); border-bottom: 1px solid var(--line); }
      main {
        padding: 16px;
      }
      .case-card-mini {
        grid-template-columns: 1fr;
      }
      .case-thumb {
        width: 100%;
        height: 170px;
        border-right: 0;
        border-bottom: 1px solid var(--line);
        object-fit: contain;
      }
      .case-mini-body {
        padding: 10px;
      }
    }
    a { color: var(--accent); text-decoration: none; }
  </style>
</head>
<body class="guide-collapsed">
  <button id="guideToggle" class="guide-toggle" type="button" aria-expanded="false" aria-controls="projectGuide">项目导览</button>
  <aside id="projectGuide" class="sidebar" aria-label="项目导览">
    <div class="guide-head">
      <div class="guide-title">你好，这里是ADplanner策划小助手项目导览。</div>
      <button id="guideClose" class="guide-close" type="button">收起</button>
    </div>
    <div class="guide-subtitle">左侧像目录树一样浏览当前预览、常见问题和流程边界；中间看报告，右侧看本地知识库联动。</div>
    <div class="guide-repo-note">
      如有其他的问题欢迎至项目页面进行反馈。
      <a class="guide-repo-button" href="https://github.com/G1026271140-spec/ADplan" target="_blank" rel="noopener noreferrer">
        <svg class="github-icon" viewBox="0 0 16 16" aria-hidden="true" focusable="false">
          <path d="M8 0C3.58 0 0 3.73 0 8.33c0 3.68 2.29 6.8 5.47 7.91.4.08.55-.18.55-.39 0-.19-.01-.82-.01-1.49-2 .37-2.53-.52-2.69-.99-.09-.24-.48-.99-.82-1.19-.28-.16-.68-.55-.01-.56.63-.01 1.08.59 1.23.83.72 1.24 1.87.89 2.33.68.07-.54.28-.89.51-1.1-1.78-.21-3.65-.92-3.65-4.08 0-.9.31-1.64.82-2.22-.08-.21-.36-1.06.08-2.21 0 0 .67-.22 2.2.85.64-.18 1.33-.27 2.02-.27s1.38.09 2.02.27c1.53-1.08 2.2-.85 2.2-.85.44 1.15.16 2 .08 2.21.51.58.82 1.31.82 2.22 0 3.17-1.87 3.87-3.65 4.08.29.26.54.77.54 1.56 0 1.12-.01 2.03-.01 2.31 0 .21.15.48.55.39A8.35 8.35 0 0 0 16 8.33C16 3.73 12.42 0 8 0z"/>
        </svg>
        打开 GitHub 项目页面
      </a>
    </div>
    <div class="guide-section guide-nav-panel">
      <h3>目录导航</h3>
      <nav class="guide-list">
        <a class="guide-link" href="#report-section">分析报告</a>
        <a class="guide-link" href="#design-section">创意设计图</a>
        <a class="guide-link" href="#ppt-section">PPT设计参考</a>
        <a class="guide-link" href="#feedback-section">修改意见</a>
        <a class="guide-link" href="#local-cases-section">本地案例知识库</a>
      </nav>
    </div>
    <div class="guide-section guide-faq-panel">
      <h3>常见问题</h3>
      <details class="faq-group">
        <summary>项目说明</summary>
        <div class="faq-content">
          <p>AdPlan Auditor 用来把用户上传的策划案、文本、PDF、PPTX、XLSX、图片和链接，转换成可预览、可比对、可追踪来源的策划参考评估结果。</p>
          <p>默认输出是三表报告：<strong>策划参考值评估</strong>、<strong>可参考案例</strong>、<strong>创意修改建议</strong>。如果用户继续确认，还可以生成创意设计参考图或 PPT 设计参考。</p>
        </div>
      </details>
      <details class="faq-group">
        <summary>MCP 本地知识库建立</summary>
        <div class="faq-content">
          <p>本项目默认把 sibling 目录 <strong>adplan-local-cases-mcp</strong> 当作本地知识库服务来源，索引文件默认使用 <code>index/local_cases_relocated.sqlite</code>，素材库默认指向 <code>..\策划案数据库</code>。</p>
          <p>常用命令：</p>
          <p><code>python scripts\\index_local_library.py --source "..\\策划案数据库" --index ".\\index\\local_cases_relocated.sqlite" --reclassify-all</code></p>
          <p><code>python scripts\\preview_server.py --source "..\\策划案数据库" --index ".\\index\\local_cases_relocated.sqlite" --port 8765</code></p>
        </div>
      </details>
      <details class="faq-group">
        <summary>前置环境依赖</summary>
        <div class="faq-content">
          <p>建议先完成 Python 环境准备，再安装本地知识库和预览所需依赖；如果你是从 sibling 目录迁移过来，记得同步更新环境变量和索引路径。</p>
          <p>项目内常见检查项包括：Python、openpyxl、Pillow、以及 local_cases 相关的 MCP 运行依赖。可先执行 <code>scripts/check_integrations.py</code> 排查路径是否正确。</p>
        </div>
      </details>
      <details class="faq-group">
        <summary>外部 SKILL 安装说明</summary>
        <div class="faq-content">
          <p>PPT 相关能力不在本仓库里手写生成，而是通过外部 sibling skill 路由：默认 <strong>guizang-ppt-skill-main</strong>，多风格探索时再切到 <strong>ppt-master-main</strong>。</p>
          <p>如果迁移了目录，请同步这些环境变量：<code>GUIZANG_PPT_ROOT</code>、<code>PPT_MASTER_ROOT</code>、<code>LOCAL_CASES_MCP_ROOT</code>、<code>LOCAL_CASE_LIBRARY_ROOT</code>、<code>LOCAL_CASE_INDEX</code>。</p>
        </div>
      </details>
      <details class="faq-group">
        <summary>如何使用ADD-ON项目？</summary>
        <div class="faq-content">
          <p>ADD-ON 是在默认报告之外追加的新工作表或附加产物。用户提出“还想再看看别的分析”“能不能再补一页专项内容”“想单独做某类研究”时，就适合进入这一组能力。</p>
          <p>当前可执行的 ADD-ON 项目如下，按输出方向分为三级目录：</p>
          <div class="addon-subnav">
            <div class="addon-node" tabindex="0">
              <div class="addon-trigger">策略分析类 ADD-ON</div>
              <div class="addon-drawer">
                <div class="addon-drawer-head"><strong>策略分析类 ADD-ON</strong><span class="meta">生成 Excel 工作表</span></div>
                <div class="addon-card-grid">
                  <div class="addon-card"><strong>竞品广告分析</strong><span>触发：竞品投放、广告库、平台素材、竞品文案。</span></div>
                  <div class="addon-card"><strong>市场环境与机会分析</strong><span>触发：PEST、SWOT、行业趋势、宏观环境。</span></div>
                  <div class="addon-card"><strong>竞品品牌与产品分析</strong><span>触发：竞争品牌、竞争产品、相似概念。</span></div>
                  <div class="addon-card"><strong>消费者洞察与用户画像</strong><span>触发：目标人群、痛点、消费动机、画像。</span></div>
                  <div class="addon-card"><strong>痛点概念与营销目标</strong><span>触发：痛点提炼、传播概念、营销目标。</span></div>
                  <div class="addon-card"><strong>策略推导与阶段规划</strong><span>触发：预热、爆发、转化、长尾阶段动作。</span></div>
                  <div class="addon-card"><strong>媒介排期与预算</strong><span>触发：媒介排期、预算拆分、投放节奏。</span></div>
                  <div class="addon-card"><strong>问卷设计</strong><span>触发：调研问卷、题目结构、调研设计。</span></div>
                  <div class="addon-card"><strong>短视频脚本设计</strong><span>触发：短视频脚本、分镜、口播、视频创意。</span></div>
                  <div class="addon-card"><strong>创意机制诊断</strong><span>触发：SHIFT、ROTATE、机制诊断、差异化路线。</span></div>
                </div>
              </div>
            </div>
            <div class="addon-node" tabindex="0">
              <div class="addon-trigger">创意设计类 ADD-ON</div>
              <div class="addon-drawer">
                <div class="addon-drawer-head"><strong>创意设计类 ADD-ON</strong><span class="meta">生成设计 brief 与参考图</span></div>
                <div class="addon-card-grid">
                  <div class="addon-card"><strong>创意设计参考图</strong><span>触发：视觉 brief、KV、海报、快闪、物料方向。</span></div>
                  <div class="addon-card"><strong>IP形象设计参考图</strong><span>触发：IP、吉祥物、品牌角色、角色视觉。</span></div>
                  <div class="addon-card"><strong>平面广告设计参考图</strong><span>触发：KV、主视觉、广告画面、海报设计。</span></div>
                  <div class="addon-card"><strong>周边产品设计参考图</strong><span>触发：礼品、物料、周边、衍生品。</span></div>
                  <div class="addon-card"><strong>终端店面设计参考图</strong><span>触发：终端店面、快闪、展陈、门店、线下空间。</span></div>
                </div>
              </div>
            </div>
            <div class="addon-node" tabindex="0">
              <div class="addon-trigger">PPT参考类 ADD-ON</div>
              <div class="addon-drawer">
                <div class="addon-drawer-head"><strong>PPT参考类 ADD-ON</strong><span class="meta">路由外部 PPT skill</span></div>
                <div class="addon-card-grid">
                  <div class="addon-card"><strong>PPT设计参考</strong><span>触发：把策略报告做成 PPT，或查看版式方向。</span></div>
                  <div class="addon-card"><strong>专项分析PPT参考</strong><span>触发：把某个 ADD-ON 或竞品分析转成 PPT。</span></div>
                  <div class="addon-card"><strong>创意图PPT参考</strong><span>触发：把生成的参考图整理成 PPT。</span></div>
                </div>
              </div>
            </div>
          </div>
          <p>一般规则是：先保留主报告，再把 ADD-ON 作为新的工作表或对应模块补进去，避免覆盖原有评分边界。</p>
        </div>
      </details>
      <details class="faq-group">
        <summary>项目流程触发节点</summary>
        <div class="faq-content">
          <p>这是三种项目流程模式，触发条件不同：</p>
          <ul class="faq-list">
            <li><strong>A 固定流程</strong>：新用户、需求不够清楚、或希望走完整标准评估时触发。流程是解析方案、检索本地与网络案例、生成三表报告，再询问是否继续设计图或 PPT。</li>
            <li><strong>B 半固定流程</strong>：已经有默认报告，但用户又想追加专项分析时触发。新增内容会作为新的工作表附着在原报告之后。</li>
            <li><strong>C 自定义流程</strong>：用户明确想跳过标准流程、只做 PPT、只做图片、只做某一个 ADD-ON，或者把输出组合重新编排时触发。</li>
          </ul>
          <p>如果不确定走哪条，默认先按 A 处理；如果用户是在已有报告基础上加内容，再往 B；如果用户明确说“只要某一种输出”，就进入 C。</p>
        </div>
      </details>
      <details class="faq-group">
        <summary>报告生成后怎么确认或返工？</summary>
        <div class="faq-content">
          <p>预览页中间负责看报告、设计图和 PPT 模块；如果没有修改意见，点击“提交确认”会打包最终文件夹。</p>
          <p>如果某一部分要改，就在对应模块或整体修改意见里写清楚，提交后会生成 <code>preview_feedback.json</code>，再回到对话里继续返工。</p>
        </div>
      </details>
      <details class="faq-group">
        <summary>本地知识库没启动会怎样？</summary>
        <div class="faq-content">
          <p>右侧联动区会提示未连接，但报告预览和最终打包仍然可以继续。只是 local:// 案例无法显示缩略图或跳到具体文件预览。</p>
          <p>启动知识库预览服务后，右侧会显示文件数量、文本片段数量，并把报告里的本地案例记录转成可点击入口。</p>
        </div>
      </details>
    </div>
  </aside>
  <aside class="faq-drawer-rail" aria-label="常见问题抽屉">
    <div id="faqDrawer" class="faq-drawer-placeholder">
      <strong>常见问题抽屉</strong>
      在左侧常见问题中点击或悬停任一条目，这里会展示对应说明。所有说明都会在这一列展开，不再遮挡中间的报告预览。
    </div>
  </aside>
  <div class="center-shell">
    <header>
      <div class="bar">
        <div>
          <h1>ADplanner输出结果预览确认</h1>
          <div id="workDir" class="path"></div>
        </div>
        <div class="actions">
          <button id="packageBtn" class="primary">提交确认</button>
          <a class="preview-repo-button" href="https://github.com/G1026271140-spec/ADplan" target="_blank" rel="noopener noreferrer">
            <svg class="github-icon" viewBox="0 0 16 16" aria-hidden="true" focusable="false">
              <path d="M8 0C3.58 0 0 3.73 0 8.33c0 3.68 2.29 6.8 5.47 7.91.4.08.55-.18.55-.39 0-.19-.01-.82-.01-1.49-2 .37-2.53-.52-2.69-.99-.09-.24-.48-.99-.82-1.19-.28-.16-.68-.55-.01-.56.63-.01 1.08.59 1.23.83.72 1.24 1.87.89 2.33.68.07-.54.28-.89.51-1.1-1.78-.21-3.65-.92-3.65-4.08 0-.9.31-1.64.82-2.22-.08-.21-.36-1.06.08-2.21 0 0 .67-.22 2.2.85.64-.18 1.33-.27 2.02-.27s1.38.09 2.02.27c1.53-1.08 2.2-.85 2.2-.85.44 1.15.16 2 .08 2.21.51.58.82 1.31.82 2.22 0 3.17-1.87 3.87-3.65 4.08.29.26.54.77.54 1.56 0 1.12-.01 2.03-.01 2.31 0 .21.15.48.55.39A8.35 8.35 0 0 0 16 8.33C16 3.73 12.42 0 8 0z"/>
            </svg>
            打开 GitHub 项目页面
          </a>
        </div>
      </div>
    </header>
    <main>
      <div id="switches" class="module-switches"></div>
      <div id="modules"></div>
      <div id="status" class="status">正在加载预览...</div>
    </main>
  </div>
  <aside id="rightRail" class="right-rail" aria-label="本地知识库联动"></aside>
<script>
const MODULE_LABELS = {
  report: "分析报告",
  design_images: "创意设计图",
  ppt_reference: "PPT设计参考"
};
let state = null;
let activeSheets = {};
let pptPage = 0;
const feedbackDraft = {
  report: "",
  design_images: "",
  ppt_reference: "",
  general: ""
};

function assetUrl(path) {
  return "/asset?path=" + encodeURIComponent(path);
}
function localCaseUrl(ref) {
  const base = state?.local_cases_preview?.url || "http://127.0.0.1:8765";
  const params = new URLSearchParams();
  if (ref?.file_id && ref?.case_available) {
    params.set("case", ref.file_id);
    return `${base}/?${params.toString()}`;
  }
  if (ref?.query) params.set("q", ref.query);
  return `${base}/?${params.toString()}`;
}
function localCaseSearchUrl(ref) {
  const base = state?.local_cases_preview?.url || "http://127.0.0.1:8765";
  const params = new URLSearchParams();
  if (ref?.query) params.set("q", ref.query);
  return `${base}/?${params.toString()}`;
}
function localCaseThumb(ref) {
  const base = state?.local_cases_preview?.url || "http://127.0.0.1:8765";
  return `${base}/thumb/${encodeURIComponent(ref.file_id)}.png`;
}
function esc(value) {
  return String(value ?? "").replace(/[&<>"']/g, s => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;', "'":'&#39;'}[s]));
}
function fmtSize(bytes) {
  if (!Number.isFinite(bytes)) return "";
  if (bytes < 1024) return bytes + " B";
  if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
  return (bytes / 1024 / 1024).toFixed(1) + " MB";
}
function setStatus(text, isError=false) {
  const el = document.getElementById("status");
  el.textContent = text;
  el.style.borderColor = isError ? "#d36b6b" : "var(--line)";
  el.style.color = isError ? "#8a1f1f" : "var(--ink)";
}
async function loadState() {
  const res = await fetch("/api/state");
  if (!res.ok) throw new Error(await res.text());
  state = await res.json();
  render();
  setupGuideOverlay();
  setupFaqDrawers();
  setStatus("预览已加载。请在对应模块下填写修改意见；没有修改意见时，点击提交确认会直接生成统一产出文件夹。");
}
function setupGuideOverlay() {
  const toggle = document.getElementById("guideToggle");
  const close = document.getElementById("guideClose");
  if (!toggle || toggle.dataset.bound === "1") return;
  const setOpen = (isOpen) => {
    document.body.classList.toggle("guide-collapsed", !isOpen);
    toggle.setAttribute("aria-expanded", isOpen ? "true" : "false");
  };
  toggle.dataset.bound = "1";
  toggle.addEventListener("click", () => setOpen(true));
  if (close) close.addEventListener("click", () => setOpen(false));
  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape") setOpen(false);
  });
  document.querySelectorAll(".guide-link").forEach((link) => {
    link.addEventListener("click", () => setOpen(false));
  });
  setOpen(false);
}
function setupFaqDrawers() {
  const drawer = document.getElementById("faqDrawer");
  const groups = Array.from(document.querySelectorAll(".faq-group"));
  if (!drawer || groups.length === 0) return;

  const showGroup = (group) => {
    const summary = group.querySelector("summary");
    const content = group.querySelector(".faq-content");
    if (!summary || !content) return;
    groups.forEach((item) => {
      item.classList.toggle("is-active", item === group);
      item.removeAttribute("open");
    });
    group.setAttribute("open", "");
    drawer.className = "faq-drawer-card";
    drawer.innerHTML = `<h2>${esc(summary.textContent.trim())}</h2><div class="faq-drawer-body">${content.innerHTML}</div>`;
  };

  groups.forEach((group) => {
    const summary = group.querySelector("summary");
    if (!summary || summary.dataset.drawerBound === "1") return;
    summary.dataset.drawerBound = "1";
    summary.addEventListener("click", (event) => {
      event.preventDefault();
      showGroup(group);
    });
    group.addEventListener("mouseenter", () => showGroup(group));
    group.addEventListener("focusin", () => showGroup(group));
  });
  showGroup(groups[0]);
}
function rememberFeedback(key, value) {
  feedbackDraft[key] = value;
}
function feedbackBox(key, label) {
  return `<div class="feedback-box">
    <label for="feedback-${key}">${label}</label>
    <textarea id="feedback-${key}" placeholder="可选：请输入这一部分的修改意见。提交后会写入 preview_feedback.json，并回到 Codex 继续确认是否重做。" oninput="rememberFeedback('${key}', this.value)">${esc(feedbackDraft[key] || "")}</textarea>
  </div>`;
}
function openImageModal(src, title) {
  let modal = document.getElementById("imageModal");
  if (!modal) {
    modal = document.createElement("div");
    modal.id = "imageModal";
    modal.className = "modal";
    modal.innerHTML = `<div class="modal-panel">
      <div class="modal-head"><strong id="imageModalTitle"></strong><button type="button" onclick="closeImageModal()">关闭</button></div>
      <img id="imageModalImg" alt="" />
    </div>`;
    modal.addEventListener("click", (event) => {
      if (event.target === modal) closeImageModal();
    });
    document.body.appendChild(modal);
  }
  document.getElementById("imageModalTitle").textContent = title || "截图预览";
  document.getElementById("imageModalImg").src = src;
  modal.classList.add("open");
}
function closeImageModal() {
  const modal = document.getElementById("imageModal");
  if (modal) modal.classList.remove("open");
}
function renderScreenshotGallery(sheet) {
  const images = sheet?.screenshot_images || [];
  if (!images.length) return "";
  const cards = images.map((item, idx) => {
    const file = item.file;
    const src = assetUrl(file.path);
    const title = item.label || file.name || `截图 ${idx + 1}`;
    return `<button type="button" class="screenshot-card" onclick="openImageModal('${src.replace(/'/g, "%27")}', '${esc(title).replace(/'/g, "&#39;")}')">
      <img src="${src}" alt="${esc(title)}" loading="lazy" />
      <div class="screenshot-caption">
        <strong>${esc(title)}</strong>
        <div class="meta">第 ${esc(item.row)} 行 · ${esc(file.name)}</div>
      </div>
    </button>`;
  }).join("");
  return `<div class="report-gallery">
    <div class="report-gallery-head">
      <strong>案例截图预览</strong>
      <div class="meta">${images.length} 张，点击图片可放大查看</div>
    </div>
    <div class="screenshot-grid">${cards}</div>
  </div>`;
}
function moduleOrder() {
  const fallback = ["report", "design_images", "ppt_reference"];
  const incoming = Array.isArray(state.module_order) ? state.module_order : [];
  const order = [];
  incoming.concat(fallback).forEach(key => {
    if (MODULE_LABELS[key] && !order.includes(key)) order.push(key);
  });
  return order;
}
function renderSwitches() {
  const box = document.getElementById("switches");
  box.innerHTML = moduleOrder().map((key) => {
    const label = MODULE_LABELS[key];
    const available = !!state.available_modules[key];
    return `<label class="switch ${available ? "" : "unavailable"}">
      <input type="checkbox" data-module="${key}" ${available ? "checked" : "disabled"} />
      <span>${label}${available ? "" : "（未生成）"}</span>
    </label>`;
  }).join("");
}
function renderReport(report) {
  if (!report) return "";
  const sheetIndex = activeSheets.report ?? 0;
  const sheet = report.sheets?.[sheetIndex] || report.sheets?.[0];
  const tabs = (report.sheets || []).map((s, i) => `<button class="tab ${i === sheetIndex ? "active" : ""}" onclick="activeSheets.report=${i};render();">${esc(s.name)}</button>`).join("");
  const rows = (sheet?.preview_rows || []).map(row => `<tr>${row.map(cell => `<td>${esc(cell)}</td>`).join("")}</tr>`).join("");
  return `<section id="report-section">
    <div class="section-head">
      <div><h2>分析报告预览</h2><div class="meta">${esc(report.file.path)} · ${fmtSize(report.file.size)}</div></div>
      <div class="meta">${report.sheets?.length || 0} sheets</div>
    </div>
    <div class="content">
      ${report.warning ? `<div class="empty">${esc(report.warning)}</div>` : ""}
      <div class="tabs">${tabs}</div>
      ${sheet ? `<div class="meta">${esc(sheet.name)} · ${sheet.max_row} 行 · ${sheet.max_column} 列${sheet.truncated ? " · 已截断预览" : ""}</div><br><div class="table-wrap"><table>${rows}</table></div>${renderScreenshotGallery(sheet)}` : `<div class="empty">没有可预览的工作表。</div>`}
      ${feedbackBox("report", "分析报告修改意见")}
    </div>
  </section>`;
}
function renderLocalCasesPreview(localCases) {
  if (!localCases) return "";
  const refs = localCases.references || [];
  const stats = localCases.stats || {};
  const searchHref = refs[0]?.query ? localCaseSearchUrl(refs[0]) : localCases.url;
  const cards = refs.slice(0, 12).map((ref) => {
    const href = localCaseUrl(ref);
    const thumb = localCaseThumb(ref);
    const badges = [
      ref.case_available ? "当前知识库可打开" : "仅保留报告引用",
      ref.reference_value ? `参考价值 ${ref.reference_value}` : "",
      ref.used_in_scoring ? `纳入评分 ${ref.used_in_scoring}` : "",
      ref.status || ""
    ].filter(Boolean).map(x => `<span class="pill">${esc(x)}</span>`).join("");
    const visual = ref.case_available
      ? `<a href="${href}" target="_blank" title="在本地案例知识库打开"><img class="case-thumb" src="${thumb}" alt="${esc(ref.title)} 预览" loading="lazy" /></a>`
      : `<a href="${href}" target="_blank" class="case-thumb" style="display:grid;place-items:center;text-align:center;padding:10px;">按检索词跳转</a>`;
    return `<div class="case-card-mini">
      ${visual}
      <div class="case-mini-body">
        <div class="case-mini-title"><a href="${href}" target="_blank">${esc(ref.current_file_name || ref.title)}</a></div>
        <div class="meta">${esc(ref.brand || ref.source_domain || "local_cases")} · ${esc(ref.source_ref || ref.local_ref)}</div>
        <div>${badges}</div>
        ${ref.module ? `<div class="meta">对应模块：${esc(ref.module)}</div>` : ""}
        ${ref.content ? `<div class="case-mini-snippet">${esc(ref.content)}</div>` : ""}
      </div>
    </div>`;
  }).join("");
  const statusText = localCases.available
    ? `<strong>已连接</strong><br>文件 ${esc(stats.files || 0)} 个 · 文本片段 ${esc(stats.chunks || 0)} 个`
    : `<strong>未检测到服务</strong><br>启动后这里会展示缩略图和案例跳转。`;
  return `<section id="local-cases-section">
    <div class="section-head">
      <div><h2>本地案例知识库联动</h2><div class="meta">${esc(localCases.url)} · 从“可参考案例”抽取本地命中</div></div>
      <div class="meta">${refs.length} local refs</div>
    </div>
    <div class="content">
      <div class="case-link-panel">
        <div>
          <p class="meta">这里联动 adplan-local-cases-mcp 的知识库预览页。报告中的 local:// 案例会自动变成可点击入口；知识库服务开启后可查看文件缩略图、模型分类、标签与备注。</p>
          <div class="case-actions">
            <a class="case-action primary" href="${localCases.url}" target="_blank">打开知识库首页</a>
            <a class="case-action" href="${searchHref}" target="_blank">按首个检索词跳转</a>
            <a class="case-action" href="${localCases.url}/api/cases?limit=60" target="_blank">查看 API 数据</a>
          </div>
        </div>
        <div class="case-status">${statusText}<br><span class="meta">启动命令：${esc(localCases.launch_command || "")}</span></div>
      </div>
      ${refs.length ? `<div class="grid">${cards}</div>` : `<div class="empty">当前报告里没有解析到 local:// 本地案例引用。</div>`}
    </div>
  </section>`;
}
function renderDesign(design) {
  if (!design) return "";
  const cards = (design.items || []).map((item, idx) => {
    const image = item.image;
    const imageTitle = item.design_part || image?.name || `设计图 ${idx + 1}`;
    const src = image ? assetUrl(image.path) : "";
    const img = image
      ? `<button type="button" class="design-image-button" onclick="openImageModal('${src.replace(/'/g, "%27")}', '${esc(imageTitle).replace(/'/g, "&#39;")}')"><img src="${src}" alt="${esc(imageTitle)}" loading="lazy" /></button>`
      : `<div class="empty">未找到图片</div>`;
    return `<div class="card">
      ${img}
      <div class="card-body">
        <div class="card-title">${esc(imageTitle)}</div>
        ${item.reference_brand ? `<span class="pill">${esc(item.reference_brand)}</span>` : ""}
        ${item.planning_reference_value ? `<span class="pill">参考值 ${esc(item.planning_reference_value)}</span>` : ""}
        ${item.status ? `<span class="pill">${esc(item.status)}</span>` : ""}
        ${item.optimization_suggestion ? `<div class="meta">${esc(item.optimization_suggestion)}</div>` : ""}
        ${item.prompt ? `<div class="prompt">${esc(item.prompt)}</div>` : ""}
      </div>
    </div>`;
  }).join("");
  return `<section id="design-section">
    <div class="section-head">
      <div><h2>创意设计图预览</h2><div class="meta">${esc(design.dir.path)}</div></div>
      <div class="meta">${design.images.length} images · ${design.prompt_files.length} prompts</div>
    </div>
    <div class="content">
      ${design.combined_prompts ? `<p class="meta">Prompt 汇总：${esc(design.combined_prompts.name)}</p>` : ""}
      <div class="grid">${cards || `<div class="empty">没有找到设计参考图。</div>`}</div>
      ${feedbackBox("design_images", "创意设计图修改意见")}
    </div>
  </section>`;
}
function renderPpt(ppt) {
  if (!ppt) return "";
  const exports = (ppt.exports || []).map(f => `<li><a href="${assetUrl(f.path)}" target="_blank">${esc(f.name)}</a> · ${fmtSize(f.size)}</li>`).join("");
  const pages = ppt.preview_pages || [];
  if (ppt.mode === "html") {
    const htmlEntry = ppt.html_entry ? "/ppt/index.html" : "";
    const assetList = (ppt.html_assets || []).map(item => `<li><a href="${assetUrl(item.path)}" target="_blank">${esc(item.name)}</a></li>`).join("");
    return `<section id="ppt-section">
      <div class="section-head">
        <div><h2>PPT设计参考预览</h2><div class="meta">外部 PPT skill 收拢结果 · ${esc(ppt.dir.path)}</div></div>
        <div class="meta">HTML deck / 外部产物</div>
      </div>
      <div class="content">
        ${htmlEntry ? `<div class="ppt-viewer"><iframe class="ppt-frame" src="${htmlEntry}"></iframe></div>` : `<div class="empty">未找到 index.html</div>`}
        <p><strong>外部生成资源</strong></p>
        <ul>${assetList || `<li class="meta">未发现附属资源</li>`}</ul>
        ${feedbackBox("ppt_reference", "PPT修改意见")}
      </div>
    </section>`;
  }
  if (pptPage >= pages.length) pptPage = Math.max(0, pages.length - 1);
  const page = pages[pptPage];
  const src = page ? assetUrl(page.path) : "";
  const view = page ? (page.name.toLowerCase().endsWith(".svg")
    ? `<iframe class="ppt-frame" src="${src}"></iframe>`
    : `<img class="ppt-frame" src="${src}" alt="${esc(page.name)}" />`) : "";
  return `<section id="ppt-section">
    <div class="section-head">
      <div><h2>PPT设计参考预览</h2><div class="meta">外部 PPT skill 收拢结果 · ${esc(ppt.dir.path)}</div></div>
      <div class="meta">${ppt.preview_pages.length} pages${ppt.preview_truncated ? " · 已截断" : ""}</div>
    </div>
    <div class="content">
      <p><strong>外部导出 PPTX</strong></p>
      <ul>${exports || `<li class="meta">未找到 exports/*.pptx</li>`}</ul>
      ${page ? `<div class="ppt-viewer">
        <div class="ppt-stage">${view}</div>
        <div class="ppt-controls">
          <button onclick="pptPage=Math.max(0,pptPage-1);render();" ${pptPage === 0 ? "disabled" : ""}>上一页</button>
          <div>${pptPage + 1} / ${pages.length} · ${esc(page.name)}</div>
          <button onclick="pptPage=Math.min(${pages.length - 1},pptPage+1);render();" ${pptPage >= pages.length - 1 ? "disabled" : ""}>下一页</button>
        </div>
      </div>` : `<div class="empty">未找到 SVG / 图片预览页。</div>`}
      ${feedbackBox("ppt_reference", "PPT修改意见")}
    </div>
  </section>`;
}
function render() {
  document.getElementById("workDir").textContent = state.work_dir;
  renderSwitches();
  const rightRail = document.getElementById("rightRail");
  if (rightRail) {
    rightRail.innerHTML = `<div class="rail-title">本地商业案例知识库检索结果</div>
      <div class="rail-subtitle">从报告中的 local:// 本地案例记录生成跳转卡片，补充右侧参考空间。</div>
      ${renderLocalCasesPreview(state.local_cases_preview) || `<div class="empty">暂无本地知识库联动信息。</div>`}`;
  }
  const modules = state.modules || {};
  const renderers = {
    report: () => renderReport(modules.report),
    design_images: () => renderDesign(modules.design_images),
    ppt_reference: () => renderPpt(modules.ppt_reference)
  };
  document.getElementById("modules").innerHTML = [
    ...moduleOrder().map(key => renderers[key] ? renderers[key]() : ""),
    `<section id="feedback-section">
      <div class="section-head">
        <h2>整体修改意见</h2>
        <div class="meta">可选。填写后将进入回到 Codex 的返工确认流程。</div>
      </div>
      <div class="content">${feedbackBox("general", "整体或补充修改意见")}</div>
    </section>`
  ].join("") || `<div class="empty">当前没有发现可预览模块。请指定 --report、--design-dir 或 --ppt-project。</div>`;
}
function collectFeedback() {
  return {
    report: feedbackDraft.report.trim(),
    design_images: feedbackDraft.design_images.trim(),
    ppt_reference: feedbackDraft.ppt_reference.trim(),
    general: feedbackDraft.general.trim()
  };
}
async function submitConfirmation() {
  const include = {};
  document.querySelectorAll("input[data-module]").forEach(input => include[input.dataset.module] = input.checked);
  document.getElementById("packageBtn").disabled = true;
  setStatus("正在提交确认...");
  try {
    const res = await fetch("/api/confirm", {
      method: "POST",
      headers: {"Content-Type": "application/json"},
      body: JSON.stringify({include, feedback: collectFeedback()})
    });
    const data = await res.json();
    if (!res.ok || !data.ok) throw new Error(data.error || "confirm failed");
    if (data.needs_revision) {
      setStatus("已收到修改意见，已写入：" + data.feedback_path + "。请回到 Codex 聊天界面，我会询问是否根据这些意见重新生成。预览页将尝试关闭。");
      setTimeout(() => window.close(), 900);
      return;
    }
    setStatus("已生成统一产出文件夹并尝试打开：" + data.final_dir + "。预览页将尝试关闭。");
    setTimeout(() => window.close(), 900);
  } catch (err) {
    setStatus("提交失败：" + err.message, true);
  } finally {
    document.getElementById("packageBtn").disabled = false;
  }
}
document.addEventListener("keydown", (event) => {
  const tag = String(event.target?.tagName || "").toLowerCase();
  if (tag === "textarea" || tag === "input") return;
  const pages = state?.modules?.ppt_reference?.preview_pages || [];
  if (!pages.length) return;
  if (event.key === "ArrowLeft") { pptPage = Math.max(0, pptPage - 1); render(); }
  if (event.key === "ArrowRight") { pptPage = Math.min(pages.length - 1, pptPage + 1); render(); }
});
document.getElementById("packageBtn").addEventListener("click", submitConfirmation);
loadState().catch(err => setStatus("加载失败：" + err.message, true));
</script>
</body>
</html>
"""


class PreviewHandler(BaseHTTPRequestHandler):
    config: ServerConfig

    def log_message(self, fmt: str, *args: Any) -> None:
        sys.stderr.write("%s - %s\n" % (self.log_date_time_string(), fmt % args))

    def send_json(self, data: Any, status: int = 200) -> None:
        body = json.dumps(data, ensure_ascii=False, indent=2).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def send_text(self, text: str, status: int = 200, content_type: str = "text/plain; charset=utf-8") -> None:
        body = text.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self) -> None:  # noqa: N802
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path == "/":
            self.send_text(HTML_PAGE, content_type="text/html; charset=utf-8")
            return
        if parsed.path == "/api/state":
            self.send_json(build_state(self.config))
            return
        if parsed.path == "/asset":
            self.serve_asset(parsed.query)
            return
        if parsed.path.startswith("/ppt/"):
            self.serve_ppt_asset(parsed.path)
            return
        self.send_text("Not found", status=404)

    def do_POST(self) -> None:  # noqa: N802
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path not in {"/api/package", "/api/confirm"}:
            self.send_text("Not found", status=404)
            return
        length = int(self.headers.get("Content-Length") or "0")
        raw = self.rfile.read(length).decode("utf-8") if length else "{}"
        try:
            payload = json.loads(raw)
            if parsed.path == "/api/confirm":
                result = confirm_outputs(self.config, payload)
            else:
                result = package_outputs(self.config, payload)
            self.send_json(result)
        except Exception as exc:
            self.send_json({"ok": False, "error": str(exc)}, status=400)

    def serve_asset(self, query: str) -> None:
        params = urllib.parse.parse_qs(query)
        raw_path = params.get("path", [""])[0]
        path = Path(urllib.parse.unquote(raw_path)).expanduser().resolve()
        allowed_roots = [
            REPO_ROOT.resolve(),
            self.config.work_dir.resolve(),
            self.config.out_root.resolve(),
            DEFAULT_OUTPUT_ROOT.resolve(),
            (self.config.report.parent if self.config.report else self.config.work_dir).resolve(),
            (self.config.design_dir if self.config.design_dir else self.config.work_dir).resolve(),
            (self.config.ppt_project if self.config.ppt_project else self.config.work_dir).resolve(),
            DEFAULT_PPT_MASTER_ROOT.resolve(),
            GUIZANG_PPT_ROOT.resolve(),
        ]
        if not any(path == root or root in path.parents for root in allowed_roots):
            self.send_text("Forbidden", status=403)
            return
        if not path.exists() or not path.is_file():
            self.send_text("Asset not found", status=404)
            return
        content_type = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        data = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        safe_name = posixpath.basename(path.name)
        self.send_header("Content-Disposition", f"inline; filename*=UTF-8''{urllib.parse.quote(safe_name)}")
        self.end_headers()
        self.wfile.write(data)

    def serve_ppt_asset(self, request_path: str) -> None:
        if not self.config.ppt_project:
            self.send_text("PPT project not configured", status=404)
            return
        rel = urllib.parse.unquote(request_path.removeprefix("/ppt/")).lstrip("/")
        if not rel:
            rel = "index.html"
        root = self.config.ppt_project.resolve()
        path = (root / rel).resolve()
        if not (path == root or root in path.parents):
            self.send_text("Forbidden", status=403)
            return
        if not path.exists() or not path.is_file():
            self.send_text("Asset not found", status=404)
            return
        content_type = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
        data = path.read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)


def parse_args(argv: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Preview and package existing AdPlan Auditor outputs.")
    parser.add_argument("work_dir", nargs="?", default=str(DEFAULT_OUTPUT_ROOT), help="Output directory to scan, or an XLSX/PPT project directory.")
    parser.add_argument("--report", help="Optional explicit XLSX report path.")
    parser.add_argument("--design-dir", help="Optional explicit creative design reference directory.")
    parser.add_argument("--ppt-project", help="Optional explicit PPT project directory, either a PPTmaster project or a guizang HTML deck folder.")
    parser.add_argument("--out-root", default=str(DEFAULT_OUTPUT_ROOT / "final_packages"), help="Where final package folders are created.")
    parser.add_argument("--host", default="127.0.0.1")
    parser.add_argument("--port", type=int, default=8787)
    parser.add_argument("--max-rows", type=int, default=80)
    parser.add_argument("--max-ppt-pages", type=int, default=40)
    parser.add_argument(
        "--module-order",
        default="report,design,ppt",
        help="Preview module order. Use comma-separated keys: report,design,ppt. For C flow, put the requested module first.",
    )
    parser.add_argument("--no-browser", action="store_true", help="Do not open the browser automatically.")
    parser.add_argument(
        "--background",
        action="store_true",
        help="Start the preview server in a background process, open the browser, and return immediately.",
    )
    return parser.parse_args(argv)


def start_background(args: argparse.Namespace, config: ServerConfig, url: str) -> int:
    lock_file = lock_dir_for(config) / LOCK_FILE_NAME
    existing = read_lock(lock_file)
    if existing:
        existing_url = str(existing.get("url") or url)
        if not args.no_browser:
            webbrowser.open(existing_url)
        print(f"AdPlan Auditor preview already running: {existing_url}")
        print(f"Lock: {lock_file}")
        return 0

    child_args = [sys.executable, str(Path(__file__).resolve()), str(config.work_dir)]
    option_map = [
        ("--out-root", config.out_root),
        ("--host", args.host),
        ("--port", args.port),
        ("--max-rows", args.max_rows),
        ("--max-ppt-pages", args.max_ppt_pages),
        ("--module-order", ",".join(config.module_order)),
    ]
    if config.report:
        option_map.insert(0, ("--report", config.report))
    if config.design_dir:
        option_map.insert(0, ("--design-dir", config.design_dir))
    if config.ppt_project:
        option_map.insert(0, ("--ppt-project", config.ppt_project))
    for flag, value in option_map:
        child_args.extend([flag, str(value)])
    if args.no_browser:
        child_args.append("--no-browser")

    log_file = lock_file.parent / "adplan_preview_server.log"
    log = log_file.open("a", encoding="utf-8")
    creationflags = 0
    if os.name == "nt":
        creationflags = subprocess.CREATE_NEW_PROCESS_GROUP | subprocess.DETACHED_PROCESS
    subprocess.Popen(
        child_args,
        cwd=str(REPO_ROOT),
        stdout=log,
        stderr=subprocess.STDOUT,
        stdin=subprocess.DEVNULL,
        close_fds=True,
        creationflags=creationflags,
    )
    print(f"AdPlan Auditor preview starting: {url}")
    print(f"Log: {log_file}")
    return 0


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv or sys.argv[1:])
    config = ServerConfig(
        work_dir=to_abs(args.work_dir) or DEFAULT_OUTPUT_ROOT.resolve(),
        report=to_abs(args.report),
        design_dir=to_abs(args.design_dir),
        ppt_project=to_abs(args.ppt_project),
        out_root=to_abs(args.out_root) or (DEFAULT_OUTPUT_ROOT / "final_packages").resolve(),
        max_rows=args.max_rows,
        max_ppt_pages=args.max_ppt_pages,
        module_order=normalize_module_order(args.module_order),
        ppt_mode="auto",
    )
    if not config.work_dir.exists():
        print(f"ERROR: work_dir does not exist: {config.work_dir}", file=sys.stderr)
        return 2
    if config.report and not config.report.exists():
        print(f"ERROR: report does not exist: {config.report}", file=sys.stderr)
        return 2
    if config.design_dir and not config.design_dir.exists():
        print(f"ERROR: design-dir does not exist: {config.design_dir}", file=sys.stderr)
        return 2
    if config.ppt_project and not config.ppt_project.exists():
        print(f"ERROR: ppt-project does not exist: {config.ppt_project}", file=sys.stderr)
        return 2

    PreviewHandler.config = config
    args.port = choose_port(args.host, args.port)
    url = f"http://{args.host}:{args.port}"
    if args.background:
        return start_background(args, config, url)

    lock_file = lock_dir_for(config) / LOCK_FILE_NAME
    existing = claim_lock(lock_file, url)
    if existing:
        existing_url = str(existing.get("url") or url)
        if not args.no_browser:
            webbrowser.open(existing_url)
        print(f"AdPlan Auditor preview already running: {existing_url}", file=sys.stderr)
        print(f"Lock: {lock_file}", file=sys.stderr)
        return 0
    atexit.register(release_lock, lock_file)

    def on_signal(_signum: int, _frame: Any) -> None:
        release_lock(lock_file)
        raise SystemExit(0)

    try:
        signal.signal(signal.SIGTERM, on_signal)
        signal.signal(signal.SIGINT, on_signal)
    except (ValueError, OSError):
        pass

    server = ThreadingHTTPServer((args.host, args.port), PreviewHandler)
    print(f"AdPlan Auditor preview server: {url}")
    print(f"Scanning: {config.work_dir}")
    print(f"Final packages: {config.out_root}")
    print(f"Lock: {lock_file}")
    if not args.no_browser:
        webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nStopped preview server.")
    finally:
        server.server_close()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())


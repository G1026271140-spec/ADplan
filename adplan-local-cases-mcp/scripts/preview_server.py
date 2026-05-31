#!/usr/bin/env python3
# -*- coding: utf-8 -*-
from __future__ import annotations

import argparse
import json
import os
import sqlite3
import subprocess
import threading
import time
import urllib.parse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any, Dict, List

from PIL import Image, ImageDraw, ImageFont
from index_local_library import index_one, init, iter_files
from model_taxonomy import TAXONOMIES, classify_all_files, init_taxonomy_tables

try:
    import fitz  # type: ignore
except Exception:  # pragma: no cover
    fitz = None

try:
    import pythoncom  # type: ignore
    import win32com.client as win32  # type: ignore
except Exception:  # pragma: no cover
    pythoncom = None
    win32 = None


ROOT = Path(__file__).resolve().parents[1]
PREVIEW_HTML = ROOT / "preview" / "index.html"
PREVIEW_CACHE = ROOT / "index" / "preview_cache"
PREVIEW_CACHE.mkdir(parents=True, exist_ok=True)
RENDER_LOCK = threading.Lock()
PREVIEW_RENDER_VERSION = "v2"


def rowdict(row: sqlite3.Row | None) -> Dict[str, Any] | None:
    return dict(row) if row is not None else None


def qnorm(q: str) -> str:
    return " ".join((q or "").strip().split())


def query_terms(q: str) -> List[str]:
    return [t for t in qnorm(q).replace("，", " ").replace("。", " ").replace("、", " ").split() if t]


def overlap_pct(terms: List[str], *texts: str) -> int:
    if not terms:
        return 0
    hay = " ".join(texts).lower()
    matched = 0
    for term in terms:
        if term.lower() in hay:
            matched += 1
    return int(round(matched / len(terms) * 100))


def font(size: int = 18):
    for name in ["C:/Windows/Fonts/msyh.ttc", "C:/Windows/Fonts/simhei.ttf", "C:/Windows/Fonts/arial.ttf"]:
        if Path(name).exists():
            try:
                return ImageFont.truetype(name, size=size)
            except Exception:
                pass
    return ImageFont.load_default()


def wrap_text(draw: ImageDraw.ImageDraw, text: str, fnt, max_width: int) -> List[str]:
    lines: List[str] = []
    for paragraph in (text or "").splitlines() or [""]:
        current = ""
        for ch in paragraph:
            trial = current + ch
            bbox = draw.textbbox((0, 0), trial, font=fnt)
            if bbox[2] - bbox[0] <= max_width or not current:
                current = trial
            else:
                lines.append(current)
                current = ch
        lines.append(current)
    return [line for line in lines if line is not None]


def make_placeholder_png(path: Path, title: str, subtitle: str, body: str, label: str, size=(800, 1100)) -> None:
    img = Image.new("RGB", size, "#f9faf7")
    draw = ImageDraw.Draw(img)
    title_font = font(28)
    sub_font = font(18)
    body_font = font(16)
    draw.rounded_rectangle((18, 18, size[0] - 18, size[1] - 18), radius=22, outline="#d6ddd4", width=2, fill="#ffffff")
    draw.rounded_rectangle((36, 36, size[0] - 36, 108), radius=14, fill="#f2f7f3")
    draw.text((56, 54), label, font=sub_font, fill="#2f7d62")
    draw.text((56, 132), title, font=title_font, fill="#1f2428")
    draw.text((56, 182), subtitle, font=sub_font, fill="#687076")
    y = 246
    for line in wrap_text(draw, body, body_font, size[0] - 112)[:28]:
        draw.text((56, y), line, font=body_font, fill="#334047")
        y += 24
        if y > size[1] - 60:
            break
    img.save(path)


def file_row(conn: sqlite3.Connection, file_id: str):
    return conn.execute("SELECT * FROM files WHERE file_id=?", (file_id,)).fetchone()


def cache_key(frow, chunk_id: int) -> str:
    modified = int(frow["modified_ts"] or 0)
    content_hash = (frow["content_hash"] or "")[:10]
    return f'{PREVIEW_RENDER_VERSION}_{frow["file_id"]}_{chunk_id}_{modified}_{content_hash}.png'


def cache_path_for(conn: sqlite3.Connection, file_id: str, chunk_id: int) -> Path | None:
    frow = file_row(conn, file_id)
    if not frow:
        return None
    return PREVIEW_CACHE / cache_key(frow, chunk_id)


def chunk_text(conn: sqlite3.Connection, file_id: str, chunk_id: int) -> Dict[str, Any] | None:
    row = conn.execute(
        "SELECT chunk_id, location, text FROM chunks WHERE file_id=? AND chunk_id=?",
        (file_id, chunk_id),
    ).fetchone()
    return dict(row) if row else None


def render_pdf_page(src: Path, page_index: int, dst: Path) -> bool:
    if fitz is None:
        return False
    try:
        doc = fitz.open(str(src))
        if page_index < 0 or page_index >= len(doc):
            return False
        page = doc.load_page(page_index)
        pix = page.get_pixmap(matrix=fitz.Matrix(1.8, 1.8), alpha=False)
        pix.save(str(dst))
        return True
    except Exception:
        return False


def render_pptx_slide(src: Path, slide_index: int, dst: Path) -> bool:
    if pythoncom is None or win32 is None:
        return False
    ppt = None
    try:
        pythoncom.CoInitialize()
        app = win32.Dispatch("PowerPoint.Application")
        app.DisplayAlerts = 0
        pres = app.Presentations.Open(str(src), ReadOnly=True, Untitled=False, WithWindow=False)
        try:
            slide = pres.Slides(slide_index + 1)
            slide.Export(str(dst), "PNG", 900, 1200)
            return dst.exists()
        finally:
            pres.Close()
            app.Quit()
    except Exception:
        return False
    finally:
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def ensure_preview_image(conn: sqlite3.Connection, file_id: str, chunk_id: int) -> Path | None:
    frow = file_row(conn, file_id)
    if not frow:
        return None
    dst = cache_path_for(conn, file_id, chunk_id)
    if not dst:
        return None
    if dst.exists():
        return dst
    dst.parent.mkdir(parents=True, exist_ok=True)
    src = Path(frow["file_path"])
    chunk = chunk_text(conn, file_id, chunk_id)
    if src.suffix.lower() == ".pdf":
        ok = render_pdf_page(src, max(0, chunk_id - 1), dst)
    elif src.suffix.lower() == ".pptx":
        with RENDER_LOCK:
            ok = render_pptx_slide(src, max(0, chunk_id - 1), dst)
    else:
        ok = False
    if not ok or not dst.exists():
        make_placeholder_png(
            dst,
            frow["file_name"],
            f"{frow['file_type'].upper()} · 第 {chunk_id} 页",
            (chunk["text"] if chunk else "")[:1200],
            "文件预览",
        )
    return dst


def serve_image(handler: BaseHTTPRequestHandler, image_path: Path) -> None:
    body = image_path.read_bytes()
    handler.send_response(200)
    handler.send_header("Content-Type", "image/png")
    handler.send_header("Cache-Control", "public, max-age=86400")
    handler.send_header("Content-Length", str(len(body)))
    handler.end_headers()
    handler.wfile.write(body)


def reveal_file_in_explorer(file_path: str) -> Dict[str, Any]:
    path = Path(file_path)
    if not path.exists():
        return {"status": "error", "error": f"file not found: {file_path}"}
    try:
        subprocess.Popen(["explorer.exe", "/select,", str(path)])
        return {"status": "ok", "file_path": str(path)}
    except Exception as exc:
        return {"status": "error", "error": str(exc), "file_path": str(path)}


def connect(index_path: Path, initialize: bool = False) -> sqlite3.Connection:
    conn = sqlite3.connect(str(index_path), timeout=30)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA busy_timeout=30000")
    conn.execute("PRAGMA foreign_keys=ON")
    if initialize:
        init(conn)
        init_taxonomy_tables(conn)
        init_custom_tag_tables(conn)
    return conn


def init_custom_tag_tables(conn: sqlite3.Connection) -> None:
    conn.execute(
        """
CREATE TABLE IF NOT EXISTS custom_tags (
  tag_id INTEGER PRIMARY KEY AUTOINCREMENT,
  name TEXT NOT NULL UNIQUE,
  color TEXT NOT NULL DEFAULT '#dfeadf',
  created_at REAL NOT NULL,
  updated_at REAL NOT NULL
)
"""
    )
    conn.execute(
        """
CREATE TABLE IF NOT EXISTS file_custom_tags (
  file_id TEXT NOT NULL,
  tag_id INTEGER NOT NULL,
  created_at REAL NOT NULL,
  PRIMARY KEY (file_id, tag_id),
  FOREIGN KEY (tag_id) REFERENCES custom_tags(tag_id) ON DELETE CASCADE
)
"""
    )
    conn.execute("CREATE INDEX IF NOT EXISTS idx_file_custom_tags_file ON file_custom_tags(file_id)")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_file_custom_tags_tag ON file_custom_tags(tag_id)")
    conn.execute(
        """
CREATE TABLE IF NOT EXISTS case_notes (
  file_id TEXT PRIMARY KEY,
  note_text TEXT NOT NULL,
  created_at REAL NOT NULL,
  updated_at REAL NOT NULL
)
"""
    )
    conn.execute(
        """
CREATE TABLE IF NOT EXISTS case_note_history (
  history_id INTEGER PRIMARY KEY AUTOINCREMENT,
  file_id TEXT NOT NULL,
  note_text TEXT NOT NULL,
  created_at REAL NOT NULL
)
"""
    )
    conn.execute("CREATE INDEX IF NOT EXISTS idx_case_note_history_file ON case_note_history(file_id, created_at DESC)")


def hex_color(value: str | None, default: str = "#dfeadf") -> str:
    if not value:
        return default
    value = value.strip()
    if len(value) == 7 and value.startswith("#") and all(ch in "0123456789abcdefABCDEF" for ch in value[1:]):
        return value
    return default


def custom_tags_payload(conn: sqlite3.Connection) -> Dict[str, Any]:
    rows = [
        dict(r)
        for r in conn.execute(
            """
SELECT t.tag_id, t.name, t.color, t.created_at, t.updated_at, COUNT(ft.file_id) AS file_count
FROM custom_tags t
LEFT JOIN file_custom_tags ft ON ft.tag_id = t.tag_id
GROUP BY t.tag_id, t.name, t.color, t.created_at, t.updated_at
ORDER BY t.updated_at DESC, t.name ASC
"""
        )
    ]
    return {"count": len(rows), "tags": rows}


def normalize_tag_color(payload: Dict[str, Any]) -> str:
    palette = ["#dfeadf", "#e6f0fb", "#f7ecd8", "#f1e4f5", "#e6f5f5", "#fae3e1"]
    color = hex_color(str(payload.get("color") or ""))
    if color != "#dfeadf":
        return color
    name = (payload.get("name") or "").strip()
    if not name:
        return palette[0]
    idx = sum(ord(ch) for ch in name) % len(palette)
    return palette[idx]


def parse_json_body(handler: BaseHTTPRequestHandler) -> Dict[str, Any]:
    length = int(handler.headers.get("Content-Length") or 0)
    raw = handler.rfile.read(length) if length > 0 else b"{}"
    if not raw:
        return {}
    try:
        return json.loads(raw.decode("utf-8"))
    except Exception:
        return {}


def create_tag(conn: sqlite3.Connection, name: str, color: str | None = None) -> Dict[str, Any]:
    tag_name = " ".join((name or "").split())
    if not tag_name:
        raise ValueError("tag name required")
    now = time.time()
    color_value = hex_color(color, normalize_tag_color({"name": tag_name, "color": color}))
    existing = conn.execute("SELECT * FROM custom_tags WHERE name=?", (tag_name,)).fetchone()
    if existing:
        conn.execute(
            "UPDATE custom_tags SET color=?, updated_at=? WHERE tag_id=?",
            (color_value, now, existing["tag_id"]),
        )
        row = conn.execute("SELECT * FROM custom_tags WHERE tag_id=?", (existing["tag_id"],)).fetchone()
        return dict(row) if row else {}
    conn.execute(
        "INSERT INTO custom_tags(name, color, created_at, updated_at) VALUES (?, ?, ?, ?)",
        (tag_name, color_value, now, now),
    )
    row = conn.execute("SELECT * FROM custom_tags WHERE name=?", (tag_name,)).fetchone()
    return dict(row) if row else {}


def assign_tag(conn: sqlite3.Connection, file_id: str, tag_id: int) -> None:
    conn.execute(
        "INSERT OR IGNORE INTO file_custom_tags(file_id, tag_id, created_at) VALUES (?, ?, ?)",
        (file_id, tag_id, time.time()),
    )


def remove_tag_assignment(conn: sqlite3.Connection, file_id: str, tag_id: int) -> None:
    conn.execute("DELETE FROM file_custom_tags WHERE file_id=? AND tag_id=?", (file_id, tag_id))


def update_tag(conn: sqlite3.Connection, tag_id: int, payload: Dict[str, Any]) -> Dict[str, Any]:
    row = conn.execute("SELECT * FROM custom_tags WHERE tag_id=?", (tag_id,)).fetchone()
    if not row:
        raise ValueError("tag not found")
    name = " ".join((payload.get("name") or row["name"]).split())
    color = hex_color(payload.get("color"), row["color"])
    now = time.time()
    conn.execute("UPDATE custom_tags SET name=?, color=?, updated_at=? WHERE tag_id=?", (name, color, now, tag_id))
    updated = conn.execute("SELECT * FROM custom_tags WHERE tag_id=?", (tag_id,)).fetchone()
    return dict(updated) if updated else {}


def delete_tag(conn: sqlite3.Connection, tag_id: int) -> None:
    conn.execute("DELETE FROM file_custom_tags WHERE tag_id=?", (tag_id,))
    conn.execute("DELETE FROM custom_tags WHERE tag_id=?", (tag_id,))


def file_custom_tags_map(conn: sqlite3.Connection, file_ids: List[str]) -> Dict[str, List[Dict[str, Any]]]:
    if not file_ids:
        return {}
    placeholders = ",".join("?" for _ in file_ids)
    rows = [
        dict(r)
        for r in conn.execute(
            f"""
SELECT ft.file_id, t.tag_id, t.name, t.color
FROM file_custom_tags ft
JOIN custom_tags t ON t.tag_id = ft.tag_id
WHERE ft.file_id IN ({placeholders})
ORDER BY t.name ASC
""",
            file_ids,
        )
    ]
    result: Dict[str, List[Dict[str, Any]]] = {fid: [] for fid in file_ids}
    for row in rows:
        result.setdefault(row["file_id"], []).append(row)
    return result


def file_notes_map(conn: sqlite3.Connection, file_ids: List[str]) -> Dict[str, Dict[str, Any]]:
    if not file_ids:
        return {}
    placeholders = ",".join("?" for _ in file_ids)
    rows = [
        dict(r)
        for r in conn.execute(
            f"SELECT file_id, note_text, created_at, updated_at FROM case_notes WHERE file_id IN ({placeholders})",
            file_ids,
        )
    ]
    return {row["file_id"]: row for row in rows}


def note_history_payload(conn: sqlite3.Connection, file_id: str) -> Dict[str, Any]:
    rows = [
        dict(r)
        for r in conn.execute(
            """
SELECT history_id, file_id, note_text, created_at
FROM case_note_history
WHERE file_id=?
ORDER BY created_at DESC, history_id DESC
LIMIT 30
""",
            (file_id,),
        )
    ]
    return {"file_id": file_id, "count": len(rows), "history": rows}


def daily_note_tag_name(now: float | None = None) -> str:
    return "备注-" + time.strftime("%Y%m%d", time.localtime(now or time.time()))


def upsert_case_note(conn: sqlite3.Connection, file_id: str, note_text: str) -> Dict[str, Any]:
    now = time.time()
    note = (note_text or "").strip()
    existing = conn.execute("SELECT created_at, note_text FROM case_notes WHERE file_id=?", (file_id,)).fetchone()
    if note:
        created_at = existing["created_at"] if existing else now
        conn.execute(
            """
INSERT INTO case_notes(file_id, note_text, created_at, updated_at)
VALUES(?, ?, ?, ?)
ON CONFLICT(file_id) DO UPDATE SET note_text=excluded.note_text, updated_at=excluded.updated_at
""",
            (file_id, note, created_at, now),
        )
        if not existing or existing["note_text"] != note:
            conn.execute(
                "INSERT INTO case_note_history(file_id, note_text, created_at) VALUES (?, ?, ?)",
                (file_id, note, now),
            )
        tag = create_tag(conn, daily_note_tag_name(now), "#fff0d9")
        assign_tag(conn, file_id, int(tag["tag_id"]))
    else:
        conn.execute("DELETE FROM case_notes WHERE file_id=?", (file_id,))
    row = conn.execute("SELECT file_id, note_text, created_at, updated_at FROM case_notes WHERE file_id=?", (file_id,)).fetchone()
    return dict(row) if row else {"file_id": file_id, "note_text": "", "updated_at": now}


def sync_library(source: Path | None, index_path: Path) -> Dict[str, Any]:
    conn = connect(index_path, initialize=True)
    if not source:
        total = classify_all_files(conn)
        conn.commit()
        conn.close()
        return {"mode": "classify-only", "classified_files": total}
    total = indexed = skipped = failed = 0
    for p in iter_files(source):
        total += 1
        try:
            changed, _ = index_one(conn, p)
            if changed:
                indexed += 1
            else:
                skipped += 1
            if total % 20 == 0:
                conn.commit()
        except Exception:
            failed += 1
    conn.commit()
    conn.close()
    return {
        "mode": "sync",
        "source": str(source),
        "total_seen": total,
        "indexed_or_classified": indexed,
        "skipped": skipped,
        "failed": failed,
    }


class SyncState:
    def __init__(self, source: Path | None, index_path: Path, interval: int):
        self.source = source
        self.index_path = index_path
        self.interval = interval
        self.lock = threading.Lock()
        self.last_sync: Dict[str, Any] = {"status": "pending"}

    def run_once(self) -> Dict[str, Any]:
        with self.lock:
            started = time.time()
            try:
                result = sync_library(self.source, self.index_path)
                result["status"] = "ok"
            except Exception as exc:
                result = {"status": "error", "error": str(exc)}
            result["started_at"] = started
            result["finished_at"] = time.time()
            self.last_sync = result
            return result

    def loop(self) -> None:
        self.run_once()
        while self.interval > 0:
            time.sleep(self.interval)
            self.run_once()


def taxonomy_payload() -> Dict[str, Any]:
    return {"models": TAXONOMIES}


def stats_payload(conn: sqlite3.Connection) -> Dict[str, Any]:
    total = conn.execute("SELECT count(*) n FROM files").fetchone()["n"]
    chunks = conn.execute("SELECT count(*) n FROM chunks").fetchone()["n"]
    by_type = [dict(r) for r in conn.execute("SELECT file_type, count(*) count FROM files GROUP BY file_type ORDER BY count DESC")]
    heatmap = [
        dict(r)
        for r in conn.execute(
            """
SELECT model, dimension_id, count(*) count
FROM file_model_scores
WHERE score > 0
GROUP BY model, dimension_id
ORDER BY model, dimension_id
"""
        )
    ]
    return {"files": total, "chunks": chunks, "by_type": by_type, "heatmap": heatmap}


def cases_payload(conn: sqlite3.Connection, params: Dict[str, List[str]]) -> Dict[str, Any]:
    q = (params.get("q", [""])[0] or "").strip()
    terms = query_terms(q)
    shift = (params.get("shift", [""])[0] or "").strip()
    rotate = (params.get("rotate", [""])[0] or "").strip()
    context = (params.get("context", [""])[0] or "").strip()
    custom_tag = (params.get("tag_id", params.get("custom_tag", [""]))[0] or "").strip()
    limit = max(1, min(200, int((params.get("limit", ["80"])[0] or "80"))))
    sql = [
        """
SELECT f.file_id, f.file_name, f.file_type, f.file_path, f.modified_ts,
       (SELECT count(*) FROM chunks c2 WHERE c2.file_id=f.file_id) AS chunk_count,
       s.primary_shift, s.primary_rotate, s.primary_context,
       s.shift_scores_json, s.rotate_scores_json, s.context_scores_json,
       COALESCE(ss.score, 0) shift_score,
       COALESCE(rs.score, 0) rotate_score,
       COALESCE(cs.score, 0) context_score,
       COALESCE(ss.evidence_terms, '') shift_terms,
       COALESCE(rs.evidence_terms, '') rotate_terms,
       COALESCE(cs.evidence_terms, '') context_terms,
       COALESCE(ss.evidence_snippet, rs.evidence_snippet, cs.evidence_snippet, '') evidence_snippet
FROM files f
LEFT JOIN file_model_summary s ON s.file_id=f.file_id
LEFT JOIN file_model_scores ss ON ss.file_id=f.file_id AND ss.model='SHIFT' AND ss.dimension_id=COALESCE(NULLIF(?, ''), s.primary_shift)
LEFT JOIN file_model_scores rs ON rs.file_id=f.file_id AND rs.model='ROTATE' AND rs.dimension_id=COALESCE(NULLIF(?, ''), s.primary_rotate)
LEFT JOIN file_model_scores cs ON cs.file_id=f.file_id AND cs.model='CONTEXT' AND cs.dimension_id=COALESCE(NULLIF(?, ''), s.primary_context)
WHERE 1=1
"""
    ]
    args: List[Any] = [shift, rotate, context]
    if q:
        sql.append("AND (f.file_name LIKE ? OR f.file_id IN (SELECT file_id FROM chunks WHERE text LIKE ?))")
        args.extend([f"%{q}%", f"%{q}%"])
    if shift:
        sql.append("AND EXISTS (SELECT 1 FROM file_model_scores x WHERE x.file_id=f.file_id AND x.model='SHIFT' AND x.dimension_id=? AND x.score>0)")
        args.append(shift)
    if rotate:
        sql.append("AND EXISTS (SELECT 1 FROM file_model_scores x WHERE x.file_id=f.file_id AND x.model='ROTATE' AND x.dimension_id=? AND x.score>0)")
        args.append(rotate)
    if context:
        sql.append("AND EXISTS (SELECT 1 FROM file_model_scores x WHERE x.file_id=f.file_id AND x.model='CONTEXT' AND x.dimension_id=? AND x.score>0)")
        args.append(context)
    if custom_tag:
        sql.append("AND EXISTS (SELECT 1 FROM file_custom_tags x WHERE x.file_id=f.file_id AND x.tag_id=?)")
        args.append(custom_tag)
    sql.append("ORDER BY (shift_score + rotate_score + context_score) DESC, f.modified_ts DESC LIMIT ?")
    args.append(limit)
    rows = [dict(r) for r in conn.execute("\n".join(sql), args)]
    tag_map = file_custom_tags_map(conn, [row["file_id"] for row in rows])
    note_map = file_notes_map(conn, [row["file_id"] for row in rows])
    for row in rows:
        for key in ("shift_scores_json", "rotate_scores_json", "context_scores_json"):
            row[key] = json.loads(row[key] or "{}")
        row["custom_tags"] = tag_map.get(row["file_id"], [])
        row["note"] = note_map.get(row["file_id"], {"note_text": ""})
        row["has_note"] = bool(row["note"].get("note_text"))
        row["relevance_pct"] = overlap_pct(
            terms,
            row["file_name"] or "",
            row["evidence_snippet"] or "",
            row["shift_terms"] or "",
            row["rotate_terms"] or "",
            row["context_terms"] or "",
        )
        row["relevance_tier"] = 90 if row["relevance_pct"] >= 90 else 50 if row["relevance_pct"] >= 50 else 30 if row["relevance_pct"] >= 30 else 0
    return {"count": len(rows), "results": rows}


def labels_payload(conn: sqlite3.Connection, file_id: str) -> Dict[str, Any]:
    file_row = rowdict(conn.execute("SELECT * FROM files WHERE file_id=?", (file_id,)).fetchone())
    if not file_row:
        return {"error": "file not found"}
    scores = [dict(r) for r in conn.execute("SELECT * FROM file_model_scores WHERE file_id=? ORDER BY model, score DESC", (file_id,))]
    chunks = [
        dict(r)
        for r in conn.execute(
            "SELECT chunk_id, location, substr(text, 1, 1200) snippet FROM chunks WHERE file_id=? ORDER BY chunk_id",
            (file_id,),
        )
    ]
    custom_tags = file_custom_tags_map(conn, [file_id]).get(file_id, [])
    note = file_notes_map(conn, [file_id]).get(file_id, {"file_id": file_id, "note_text": ""})
    return {"file": file_row, "scores": scores, "chunks": chunks, "chunk_count": len(chunks), "custom_tags": custom_tags, "note": note}


def make_handler(index_path: Path, sync_state: SyncState):
    class Handler(BaseHTTPRequestHandler):
        def send_json(self, payload: Dict[str, Any], status: int = 200) -> None:
            body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
            self.send_response(status)
            self.send_header("Content-Type", "application/json; charset=utf-8")
            self.send_header("Cache-Control", "no-store")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        def do_GET(self) -> None:
            parsed = urllib.parse.urlparse(self.path)
            if parsed.path == "/" or parsed.path == "/index.html":
                body = PREVIEW_HTML.read_bytes()
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.send_header("Cache-Control", "no-store")
                self.send_header("Content-Length", str(len(body)))
                self.end_headers()
                self.wfile.write(body)
                return
            if parsed.path.startswith("/thumb/") or parsed.path.startswith("/page/"):
                parts = parsed.path.strip("/").split("/")
                if len(parts) >= 2:
                    file_id = Path(parts[1]).stem
                    chunk_id = 1
                    if parts[0] == "page" and len(parts) >= 3:
                        try:
                            chunk_id = max(1, int(Path(parts[2]).stem))
                        except Exception:
                            chunk_id = 1
                    if parts[0] == "thumb":
                        chunk_id = 1
                    conn = connect(index_path)
                    try:
                        image_path = ensure_preview_image(conn, file_id, chunk_id)
                        if image_path and image_path.exists():
                            serve_image(self, image_path)
                            return
                    finally:
                        conn.close()
                self.send_json({"error": "preview not found"}, 404)
                return
            if parsed.path.startswith("/api/"):
                params = urllib.parse.parse_qs(parsed.query)
                conn = connect(index_path)
                try:
                    if parsed.path == "/api/taxonomy":
                        self.send_json(taxonomy_payload())
                    elif parsed.path == "/api/stats":
                        self.send_json(stats_payload(conn) | {"sync": sync_state.last_sync})
                    elif parsed.path == "/api/cases":
                        self.send_json(cases_payload(conn, params))
                    elif parsed.path == "/api/tags":
                        self.send_json(custom_tags_payload(conn))
                    elif parsed.path.startswith("/api/case/") and parsed.path.endswith("/note-history"):
                        parts = parsed.path.strip("/").split("/")
                        if len(parts) != 4:
                            self.send_json({"error": "bad note history route"}, 400)
                        else:
                            file_id = parts[2]
                            self.send_json(note_history_payload(conn, file_id))
                    elif parsed.path.startswith("/api/case/"):
                        file_id = parsed.path.rsplit("/", 1)[-1]
                        self.send_json(labels_payload(conn, file_id))
                    elif parsed.path.startswith("/api/reveal/"):
                        file_id = parsed.path.rsplit("/", 1)[-1]
                        frow = conn.execute("SELECT file_path FROM files WHERE file_id=?", (file_id,)).fetchone()
                        if not frow:
                            self.send_json({"status": "error", "error": "file not found"}, 404)
                        else:
                            self.send_json(reveal_file_in_explorer(frow["file_path"]))
                    elif parsed.path == "/api/sync":
                        self.send_json(sync_state.run_once())
                    else:
                        self.send_json({"error": "not found"}, 404)
                finally:
                    conn.close()
                return
            self.send_json({"error": "not found"}, 404)

        def do_POST(self) -> None:
            parsed = urllib.parse.urlparse(self.path)
            if not parsed.path.startswith("/api/"):
                self.send_json({"error": "not found"}, 404)
                return
            payload = parse_json_body(self)
            conn = connect(index_path)
            try:
                init_custom_tag_tables(conn)
                if parsed.path == "/api/tags":
                    tag = create_tag(conn, payload.get("name", ""), payload.get("color"))
                    conn.commit()
                    self.send_json({"status": "ok", "tag": tag, "tags": custom_tags_payload(conn)["tags"]})
                    return
                if parsed.path.startswith("/api/case/") and parsed.path.endswith("/tags"):
                    parts = parsed.path.strip("/").split("/")
                    if len(parts) != 4:
                        self.send_json({"error": "bad tag route"}, 400)
                        return
                    file_id = parts[2]
                    exists = conn.execute("SELECT 1 FROM files WHERE file_id=?", (file_id,)).fetchone()
                    if not exists:
                        self.send_json({"error": "file not found"}, 404)
                        return
                    if payload.get("tag_id"):
                        tag_id = int(payload["tag_id"])
                        tag = rowdict(conn.execute("SELECT * FROM custom_tags WHERE tag_id=?", (tag_id,)).fetchone())
                        if not tag:
                            self.send_json({"error": "tag not found"}, 404)
                            return
                    else:
                        tag = create_tag(conn, payload.get("name", ""), payload.get("color"))
                        tag_id = int(tag["tag_id"])
                    assign_tag(conn, file_id, tag_id)
                    conn.commit()
                    self.send_json({"status": "ok", "case": labels_payload(conn, file_id), "tags": custom_tags_payload(conn)["tags"]})
                    return
                if parsed.path.startswith("/api/case/") and parsed.path.endswith("/note"):
                    parts = parsed.path.strip("/").split("/")
                    if len(parts) != 4:
                        self.send_json({"error": "bad note route"}, 400)
                        return
                    file_id = parts[2]
                    exists = conn.execute("SELECT 1 FROM files WHERE file_id=?", (file_id,)).fetchone()
                    if not exists:
                        self.send_json({"error": "file not found"}, 404)
                        return
                    note = upsert_case_note(conn, file_id, payload.get("note_text", ""))
                    conn.commit()
                    self.send_json({"status": "ok", "note": note, "case": labels_payload(conn, file_id), "tags": custom_tags_payload(conn)["tags"]})
                    return
                self.send_json({"error": "not found"}, 404)
            except Exception as exc:
                conn.rollback()
                self.send_json({"status": "error", "error": str(exc)}, 400)
            finally:
                conn.close()

        def do_PUT(self) -> None:
            parsed = urllib.parse.urlparse(self.path)
            payload = parse_json_body(self)
            conn = connect(index_path)
            try:
                init_custom_tag_tables(conn)
                if parsed.path.startswith("/api/tags/"):
                    tag_id = int(parsed.path.rsplit("/", 1)[-1])
                    tag = update_tag(conn, tag_id, payload)
                    conn.commit()
                    self.send_json({"status": "ok", "tag": tag, "tags": custom_tags_payload(conn)["tags"]})
                    return
                self.send_json({"error": "not found"}, 404)
            except Exception as exc:
                conn.rollback()
                self.send_json({"status": "error", "error": str(exc)}, 400)
            finally:
                conn.close()

        def do_DELETE(self) -> None:
            parsed = urllib.parse.urlparse(self.path)
            conn = connect(index_path)
            try:
                init_custom_tag_tables(conn)
                if parsed.path.startswith("/api/tags/"):
                    tag_id = int(parsed.path.rsplit("/", 1)[-1])
                    delete_tag(conn, tag_id)
                    conn.commit()
                    self.send_json({"status": "ok", "tags": custom_tags_payload(conn)["tags"]})
                    return
                if parsed.path.startswith("/api/case/") and "/tags/" in parsed.path:
                    parts = parsed.path.strip("/").split("/")
                    if len(parts) != 5:
                        self.send_json({"error": "bad tag route"}, 400)
                        return
                    file_id = parts[2]
                    tag_id = int(parts[4])
                    remove_tag_assignment(conn, file_id, tag_id)
                    conn.commit()
                    self.send_json({"status": "ok", "case": labels_payload(conn, file_id), "tags": custom_tags_payload(conn)["tags"]})
                    return
                self.send_json({"error": "not found"}, 404)
            except Exception as exc:
                conn.rollback()
                self.send_json({"status": "error", "error": str(exc)}, 400)
            finally:
                conn.close()

        def log_message(self, fmt: str, *args: Any) -> None:
            print("[%s] %s" % (self.log_date_time_string(), fmt % args))

    return Handler


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--index", default=os.environ.get("LOCAL_CASE_INDEX", str(ROOT / "index" / "local_cases_relocated.sqlite")))
    ap.add_argument("--source", default=os.environ.get("LOCAL_CASE_LIBRARY_ROOT", str(ROOT.parent / "策划案数据库")))
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--port", type=int, default=8765)
    ap.add_argument("--sync-interval", type=int, default=60)
    args = ap.parse_args()
    index_path = Path(args.index).resolve()
    index_path.parent.mkdir(parents=True, exist_ok=True)
    source = Path(args.source).resolve() if args.source else None
    if source and not source.exists():
        print(f"[preview] source not found, running classify-only: {source}")
        source = None
    with connect(index_path, initialize=True) as conn:
        conn.commit()
    sync_state = SyncState(source, index_path, args.sync_interval)
    threading.Thread(target=sync_state.loop, daemon=True).start()
    server = ThreadingHTTPServer((args.host, args.port), make_handler(index_path, sync_state))
    print(f"[preview] http://{args.host}:{args.port}")
    print(f"[preview] index={index_path}")
    print(f"[preview] source={source or '(classify existing index only)'}")
    server.serve_forever()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

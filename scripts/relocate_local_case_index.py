#!/usr/bin/env python3
"""Relocate absolute source paths and path-derived IDs in the local case index."""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import sqlite3
import sys
from pathlib import Path, PureWindowsPath

from adplan_paths import LOCAL_CASE_INDEX, LOCAL_CASE_LIBRARY_ROOT


def file_id(path: Path) -> str:
    return hashlib.sha1(str(path.resolve()).encode("utf-8", "ignore")).hexdigest()[:16]


def relocated_path(old_path: str, library_root: Path) -> Path:
    windows_path = PureWindowsPath(old_path)
    parts = list(windows_path.parts)
    try:
        library_pos = parts.index(library_root.name)
        relative = Path(*parts[library_pos + 1 :])
    except ValueError:
        relative = Path(windows_path.name)
    return (library_root / relative).resolve()


def main() -> int:
    parser = argparse.ArgumentParser(description="Update a moved local_cases SQLite index without re-extracting files.")
    parser.add_argument("--index", default=str(LOCAL_CASE_INDEX), help="SQLite index to update.")
    parser.add_argument("--library-root", default=str(LOCAL_CASE_LIBRARY_ROOT), help="New case library root.")
    parser.add_argument("--apply", action="store_true", help="Back up and apply the migration; otherwise preview only.")
    args = parser.parse_args()

    index = Path(args.index).expanduser().resolve()
    library_root = Path(args.library_root).expanduser().resolve()
    if not index.is_file() or not library_root.is_dir():
        print(f"Missing index or library root: {index}; {library_root}", file=sys.stderr)
        return 2

    with sqlite3.connect(str(index)) as conn:
        records = conn.execute("SELECT file_id, file_path FROM files").fetchall()
    migrations: list[tuple[str, str, str]] = []
    missing: list[str] = []
    for old_id, old_path in records:
        new_path = relocated_path(old_path, library_root)
        if not new_path.is_file():
            missing.append(str(new_path))
            continue
        new_id = file_id(new_path)
        if old_id != new_id or str(PureWindowsPath(old_path)) != str(new_path):
            migrations.append((old_id, new_id, str(new_path)))

    summary = {
        "index": str(index),
        "library_root": str(library_root),
        "files": len(records),
        "to_relocate": len(migrations),
        "missing": missing,
        "applied": False,
    }
    if missing:
        print(json.dumps(summary, ensure_ascii=False, indent=2))
        print("Migration aborted because indexed source files are missing from the relocated library.", file=sys.stderr)
        return 1
    if not args.apply or not migrations:
        print(json.dumps(summary, ensure_ascii=False, indent=2))
        return 0

    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    backup = index.with_name(f"{index.stem}.before-relocation-{stamp}{index.suffix}")
    with sqlite3.connect(str(index)) as source, sqlite3.connect(str(backup)) as target:
        source.backup(target)
    with sqlite3.connect(str(index)) as conn:
        existing_ids = {row[0] for row in conn.execute("SELECT file_id FROM files")}
        target_ids = {new_id for _, new_id, _ in migrations}
        unchanged_ids = existing_ids - {old_id for old_id, _, _ in migrations}
        conflicts = sorted(target_ids & unchanged_ids)
        if conflicts:
            raise RuntimeError(f"Target IDs already exist in index: {conflicts[:5]}")
        for old_id, _new_id, _new_path in migrations:
            temporary_id = f"relocating_{old_id}"
            conn.execute("UPDATE files SET file_id=? WHERE file_id=?", (temporary_id, old_id))
            conn.execute("UPDATE chunks SET file_id=? WHERE file_id=?", (temporary_id, old_id))
            conn.execute("UPDATE chunks_fts SET file_id=? WHERE file_id=?", (temporary_id, old_id))
        for old_id, new_id, new_path in migrations:
            temporary_id = f"relocating_{old_id}"
            conn.execute("UPDATE files SET file_id=?, file_path=? WHERE file_id=?", (new_id, new_path, temporary_id))
            conn.execute("UPDATE chunks SET file_id=? WHERE file_id=?", (new_id, temporary_id))
            conn.execute("UPDATE chunks_fts SET file_id=? WHERE file_id=?", (new_id, temporary_id))
        conn.commit()
    summary["applied"] = True
    summary["backup"] = str(backup)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

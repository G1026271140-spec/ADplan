#!/usr/bin/env python3
"""Validate relocated external integrations without generating any deliverables."""
from __future__ import annotations

import json
import sqlite3
import sys

from adplan_paths import (
    AWESOME_CODEX_SKILLS_ROOT,
    IMAGE_GENERATION_SCRIPT,
    GUIZANG_PPT_ROOT,
    GUIZANG_PPT_SKILL,
    LOCAL_CASE_INDEX,
    LOCAL_CASE_LIBRARY_ROOT,
    LOCAL_CASES_MCP_ROOT,
    PPT_MASTER_PROJECTS,
    PPT_MASTER_ROOT,
    PPT_MASTER_SKILL,
)


def main() -> int:
    checks = {
        "local_cases_server": LOCAL_CASES_MCP_ROOT / "scripts" / "mcp_local_cases_server.py",
        "local_case_library": LOCAL_CASE_LIBRARY_ROOT,
        "local_case_index": LOCAL_CASE_INDEX,
        "image_generation_script": IMAGE_GENERATION_SCRIPT,
        "awesome_codex_skills_root": AWESOME_CODEX_SKILLS_ROOT,
        "awesome_competitive_ads_skill": AWESOME_CODEX_SKILLS_ROOT / "competitive-ads-extractor" / "SKILL.md",
        "awesome_content_research_writer_skill": AWESOME_CODEX_SKILLS_ROOT / "content-research-writer" / "SKILL.md",
        "awesome_canvas_design_skill": AWESOME_CODEX_SKILLS_ROOT / "canvas-design" / "SKILL.md",
        "awesome_spreadsheet_formula_helper_skill": AWESOME_CODEX_SKILLS_ROOT / "spreadsheet-formula-helper" / "SKILL.md",
        "awesome_theme_factory_skill": AWESOME_CODEX_SKILLS_ROOT / "theme-factory" / "SKILL.md",
        "ppt_master_root": PPT_MASTER_ROOT,
        "ppt_master_skill": PPT_MASTER_SKILL,
        "ppt_master_projects": PPT_MASTER_PROJECTS,
        "guizang_ppt_root": GUIZANG_PPT_ROOT,
        "guizang_ppt_skill": GUIZANG_PPT_SKILL,
    }
    result = {name: {"path": str(path), "exists": path.exists()} for name, path in checks.items()}
    if LOCAL_CASE_INDEX.is_file():
        try:
            with sqlite3.connect(str(LOCAL_CASE_INDEX)) as conn:
                result["local_case_index"]["files"] = conn.execute("SELECT COUNT(*) FROM files").fetchone()[0]
                result["local_case_index"]["chunks"] = conn.execute("SELECT COUNT(*) FROM chunks").fetchone()[0]
                stored_paths = [row[0] for row in conn.execute("SELECT file_path FROM files")]
                stale_paths = [
                    path for path in stored_paths if not str(path).lower().startswith(str(LOCAL_CASE_LIBRARY_ROOT).lower())
                ]
                result["local_case_index"]["paths_outside_library_root"] = len(stale_paths)
                if stale_paths:
                    result["local_case_index"]["sample_outside_path"] = stale_paths[0]
        except sqlite3.Error as exc:
            result["local_case_index"]["error"] = str(exc)
    ok = (
        all(item["exists"] for item in result.values())
        and "error" not in result["local_case_index"]
        and result["local_case_index"].get("paths_outside_library_root", 0) == 0
    )
    print(json.dumps({"ok": ok, "integrations": result}, ensure_ascii=False, indent=2))
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())

#!/usr/bin/env python3
"""Resolve AdPlan's sibling integrations after the workspace is relocated."""
from __future__ import annotations

import os
from pathlib import Path


REPO_ROOT = Path(__file__).resolve().parents[1]


def _path_from_env(name: str, default: Path) -> Path:
    value = os.environ.get(name, "").strip()
    return Path(value).expanduser().resolve() if value else default.resolve()


# By default the auditor, MCP server, image skill, PPT skills, and library are
# sibling folders under one relocatable parent directory.
EXTERNAL_ROOT = _path_from_env("ADPLAN_EXTERNAL_ROOT", REPO_ROOT.parent)
LOCAL_CASES_MCP_ROOT = _path_from_env("LOCAL_CASES_MCP_ROOT", EXTERNAL_ROOT / "adplan-local-cases-mcp")
LOCAL_CASE_LIBRARY_ROOT = _path_from_env("LOCAL_CASE_LIBRARY_ROOT", EXTERNAL_ROOT / "策划案数据库")
LOCAL_CASE_INDEX = _path_from_env(
    "LOCAL_CASE_INDEX", LOCAL_CASES_MCP_ROOT / "index" / "local_cases_relocated.sqlite"
)
IMAGE_GENERATION_ROOT = _path_from_env(
    "IMAGE_GENERATION_ROOT", EXTERNAL_ROOT / "image-generation-sh-imgref-gpt-image-2"
)
IMAGE_GENERATION_SCRIPT = _path_from_env(
    "IMAGE_GENERATION_SCRIPT", IMAGE_GENERATION_ROOT / "scripts" / "generate_image.py"
)
AWESOME_CODEX_SKILLS_ROOT = _path_from_env(
    "AWESOME_CODEX_SKILLS_ROOT", EXTERNAL_ROOT / "awesome-codex-skills-master"
)
PPT_MASTER_ROOT = _path_from_env("PPT_MASTER_ROOT", EXTERNAL_ROOT / "ppt-master-main")
PPT_MASTER_SKILL = _path_from_env("PPT_MASTER_SKILL", PPT_MASTER_ROOT / "skills" / "ppt-master" / "SKILL.md")
PPT_MASTER_PROJECTS = _path_from_env("PPT_MASTER_PROJECTS", PPT_MASTER_ROOT / "projects")
GUIZANG_PPT_ROOT = _path_from_env("GUIZANG_PPT_ROOT", EXTERNAL_ROOT / "guizang-ppt-skill-main")
GUIZANG_PPT_SKILL = _path_from_env("GUIZANG_PPT_SKILL", GUIZANG_PPT_ROOT / "SKILL.md")

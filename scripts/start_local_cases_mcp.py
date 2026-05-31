#!/usr/bin/env python3
"""Launch the sibling local_cases MCP server with relocatable data paths."""
from __future__ import annotations

import os
import runpy
import sys

from adplan_paths import LOCAL_CASE_INDEX, LOCAL_CASE_LIBRARY_ROOT, LOCAL_CASES_MCP_ROOT


def main() -> int:
    server_script = LOCAL_CASES_MCP_ROOT / "scripts" / "mcp_local_cases_server.py"
    required = {
        "local_cases MCP server": server_script,
        "local case library": LOCAL_CASE_LIBRARY_ROOT,
        "local case SQLite index": LOCAL_CASE_INDEX,
    }
    missing = [f"{label}: {path}" for label, path in required.items() if not path.exists()]
    if missing:
        print("Cannot start local_cases integration; missing " + "; ".join(missing), file=sys.stderr)
        return 2

    os.environ["LOCAL_CASE_LIBRARY_ROOT"] = str(LOCAL_CASE_LIBRARY_ROOT)
    os.environ["LOCAL_CASE_INDEX"] = str(LOCAL_CASE_INDEX)
    runpy.run_path(str(server_script), run_name="__main__")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

#!/usr/bin/env python3
"""probe_env.py - Read-only environment probe for medical-pop-sci-writer.

Outputs a capability matrix as JSON. Never installs anything, never writes into
the skill folder unless --out is given explicitly, and always exits 0 for a
successful probe (capability gaps are expressed via `branch`/`fallback_reason`).

Usage:
    python probe_env.py [--json] [--out <abs_path>]
                        [--imagegen available|unavailable]
"""
from __future__ import annotations

import argparse
import importlib
import importlib.metadata
import json
import os
import platform
import shutil
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path

LIBS = {
    "python-docx": "docx",
    "matplotlib": "matplotlib",
    "openpyxl": "openpyxl",
    "pillow": "PIL",
    "python-pptx": "pptx",
    "pyyaml": "yaml",
}
DIST_NAMES = {
    "python-docx": "python-docx",
    "matplotlib": "matplotlib",
    "openpyxl": "openpyxl",
    "pillow": "pillow",
    "python-pptx": "python-pptx",
    "pyyaml": "PyYAML",
}
CLIS = ["R", "bsk", "mcporter"]
CANDIDATE_LIBS = ["docx", "matplotlib", "openpyxl", "PIL", "pptx", "yaml"]


def _candidate_pythons() -> list[str]:
    """Collect plausible interpreters without hard-coding this machine's layout."""
    found: list[str] = []
    seen: set[str] = set()

    def add(path) -> None:
        if not path:
            return
        p = str(Path(path).resolve())
        if p not in seen and Path(p).is_file():
            seen.add(p)
            found.append(p)

    add(sys.executable)
    for name in ("python", "python3"):
        add(shutil.which(name))
    base = Path(sys.executable).parent
    for up in range(4):
        root = base
        for _ in range(up):
            root = root.parent
        add(root / "envs/default/Scripts/python.exe")
        add(root / "envs/default/bin/python")
    for item in os.environ.get("MPSW_PYTHON_CANDIDATES", "").replace(";", ":").split(":"):
        add(item.strip())
    return found


def _score_python(py: str) -> list[str]:
    code = "import importlib.util as u; print(','.join(m for m in " + repr(CANDIDATE_LIBS) + " if u.find_spec(m)))"
    try:
        out = subprocess.run([py, "-c", code], capture_output=True, text=True, timeout=8)
        if out.returncode == 0:
            return [m for m in out.stdout.strip().split(",") if m]
    except Exception:  # noqa: BLE001
        pass
    return []


def _version(dist_name: str) -> str | None:
    try:
        return importlib.metadata.version(dist_name)
    except importlib.metadata.PackageNotFoundError:
        return None


def probe(imagegen: str) -> dict:
    libs: dict[str, str | None] = {}
    for label, module in LIBS.items():
        try:
            importlib.import_module(module)
            libs[label] = _version(DIST_NAMES[label]) or "installed"
        except Exception:  # noqa: BLE001 - a missing/broken lib is a probe result
            libs[label] = None

    cli = {name: (shutil.which(name) is not None) for name in CLIS}

    has_docx = libs.get("python-docx") is not None
    has_mpl = libs.get("matplotlib") is not None
    has_any_cli = any(cli.values())
    imagegen_ok = imagegen == "available"

    candidates = [
        {"executable": py, "libs": _score_python(py), "score": 0}
        for py in _candidate_pythons()
    ]
    for c in candidates:
        c["score"] = len(c["libs"])
    best = max(candidates, key=lambda c: c["score"]) if candidates else None

    if not has_docx:
        branch = "no_docx"
        reason = "python-docx is missing: build_docx.py cannot run; install python-docx first"
    elif imagegen_ok and (has_mpl or has_any_cli):
        branch = "charts"
        reason = ""
    elif imagegen_ok and not has_mpl and not has_any_cli:
        branch = "ai_figures"
        reason = "matplotlib/R/bsk/mcporter unavailable: all figures go through AI (strict C5-C8)"
    elif not imagegen_ok and (has_mpl or has_any_cli):
        branch = "text_only"
        reason = "ImageGen unavailable: falling back to Python charts / native Word tables"
    else:
        branch = "text_only"
        reason = "ImageGen and chart libs unavailable: only native Word tables + text"

    return {
        "schema": "mpsw.probe_env/v1",
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "python": platform.python_version(),
        "platform": platform.system(),
        "python_executable": sys.executable,
        "recommended_python": best["executable"] if best else sys.executable,
        "recommended_python_libs": best["libs"] if best else [],
        "candidates": candidates,
        "libs": libs,
        "cli": cli,
        "host_tools": {
            "_note": "Provided by the agent runtime; this script cannot introspect them. "
                     "Pass --imagegen unavailable if the runtime does not expose ImageGen.",
            "WebSearch": "declared",
            "WebFetch": "declared",
            "domain_search": "declared",
            "knowledge_search": "declared",
            "ImageGen": imagegen,
            "ViewImage": "declared",
        },
        "branch": branch,
        "fallback_reason": reason,
        "ai_figure_primary": True,
    }


def main() -> int:
    ap = argparse.ArgumentParser(description="Probe local capabilities for medical-pop-sci-writer")
    ap.add_argument("--json", action="store_true", help="Emit JSON (default behavior, kept for clarity)")
    ap.add_argument("--out", type=str, default=None, help="Also write the matrix to this absolute path")
    ap.add_argument("--imagegen", choices=["available", "unavailable"], default="available")
    args = ap.parse_args()

    result = probe(args.imagegen)
    payload = json.dumps(result, ensure_ascii=False, indent=2)
    print(payload)

    if args.out:
        out = Path(args.out)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(payload + "\n", encoding="utf-8")
        print(f"[probe_env] matrix written to {out}", file=sys.stderr)

    return 0


if __name__ == "__main__":
    sys.exit(main())

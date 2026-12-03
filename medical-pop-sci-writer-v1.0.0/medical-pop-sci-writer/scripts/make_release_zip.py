#!/usr/bin/env python3
"""make_release_zip.py - Build the importable release ZIP for GitHub users.

Mirrors the official package_skill.py arcname logic:
    arcname = file_path.relative_to(skill_path.parent)
so the ZIP keeps the top-level `medical-pop-sci-writer/` folder. Most clients
fail to import a ZIP whose SKILL.md sits at the archive root.

Usage:
    python make_release_zip.py --skill-dir <abs_dir> --out <abs_zip>
                               [--version 1.0.0] [--marketplace <SKILL.marketplace.md>]
                               [--strict]
"""
from __future__ import annotations

import argparse
import fnmatch
import json
import re
import sys
import zipfile
from pathlib import Path

EXCLUDE_DIRS = {"__pycache__", "node_modules", ".git", "tests", ".github", "evals", "staging"}
EXCLUDE_GLOBS = {"*.pyc", "*.pyo", "*.tmp"}
EXCLUDE_FILES = {".DS_Store", "Thumbs.db"}
ALLOWED_SUFFIXES = {".json", ".md", ".py", ".txt"}


def should_exclude(rel: Path) -> bool:
    parts = rel.parts
    if any(part in EXCLUDE_DIRS for part in parts):
        return True
    if rel.name in EXCLUDE_FILES:
        return True
    return any(fnmatch.fnmatch(rel.name, pat) for pat in EXCLUDE_GLOBS)


def parse_frontmatter_version(path: Path) -> str | None:
    if not path.is_file():
        return None
    text = path.read_text(encoding="utf-8")
    m = re.match(r"^---\s*\n(.*?)\n---", text, re.DOTALL)
    if not m:
        return None
    v = re.search(r"^version:\s*['\"]?([0-9A-Za-z.\-]+)['\"]?\s*$", m.group(1), re.MULTILINE)
    return v.group(1) if v else None


def main() -> int:
    ap = argparse.ArgumentParser(description="Build importable release ZIP")
    ap.add_argument("--skill-dir", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--version", default=None)
    ap.add_argument("--marketplace", default=None,
                    help="Optional SKILL.marketplace.md to cross-check version")
    ap.add_argument("--strict", action="store_true")
    args = ap.parse_args()

    skill = Path(args.skill_dir).resolve()
    out = Path(args.out).resolve()
    if not skill.is_dir():
        print(f"[make_release_zip] skill dir not found: {skill}", file=sys.stderr)
        return 2
    if not (skill / "SKILL.md").is_file():
        print(f"[make_release_zip] SKILL.md missing in {skill}", file=sys.stderr)
        return 2

    errors: list[str] = []
    if not (skill / "LICENSE.txt").is_file():
        errors.append("LICENSE.txt missing (SkillHub requires the .txt extension)")
    if args.version and args.marketplace:
        mp_ver = parse_frontmatter_version(Path(args.marketplace))
        if mp_ver and mp_ver != args.version:
            errors.append(f"version mismatch: SKILL.marketplace.md={mp_ver}, --version={args.version}")

    files: list[Path] = []
    for f in sorted(skill.rglob("*")):
        if not f.is_file():
            continue
        rel = f.relative_to(skill.parent)
        if should_exclude(rel):
            print(f"  skipped: {rel}")
            continue
        if f.suffix.lower() not in ALLOWED_SUFFIXES:
            errors.append(f"disallowed suffix: {rel} ({f.suffix})")
            continue
        files.append(f)

    names = [f.relative_to(skill.parent).as_posix() for f in files]
    expected_first = f"{skill.name}/SKILL.md"
    if not names or names[0] != expected_first:
        # SKILL.md must exist; sorted order puts it after references/ etc., so
        # assert membership instead of position and report the first 5 entries.
        if expected_first not in names:
            errors.append(f"ZIP would not contain {expected_first}")

    if errors and args.strict:
        for e in errors:
            print(f"[make_release_zip] ERROR {e}", file=sys.stderr)
        return 1

    out.parent.mkdir(parents=True, exist_ok=True)
    # Put SKILL.md first in the archive for maximum importer compatibility.
    ordered = sorted(files, key=lambda f: (f.name != "SKILL.md", f.relative_to(skill.parent).as_posix()))
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for f in ordered:
            arc = f.relative_to(skill.parent)
            z.write(f, arc)
    with zipfile.ZipFile(out) as z:
        namelist = z.namelist()

    print(f"[make_release_zip] wrote {out} ({len(namelist)} entries)")
    print("[make_release_zip] first 5 entries:")
    for n in namelist[:5]:
        print(f"  {n}")
    bad = [n for n in namelist
           if any(part in EXCLUDE_DIRS for part in Path(n).parts)
           or Path(n).suffix.lower() not in ALLOWED_SUFFIXES]
    if bad:
        print(f"[make_release_zip] ERROR bad entries: {bad}", file=sys.stderr)
        return 1
    if namelist and namelist[0] != expected_first:
        print(f"[make_release_zip] ERROR first entry is {namelist[0]}, expected {expected_first}",
              file=sys.stderr)
        return 1
    for e in errors:
        print(f"[make_release_zip] WARN {e}", file=sys.stderr)
    print("[make_release_zip] OK: top-level folder kept, suffix whitelist passed")
    return 0


if __name__ == "__main__":
    sys.exit(main())

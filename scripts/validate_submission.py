#!/usr/bin/env python3
"""
validate_submission.py - Pre-submission compliance validator for Q6 (ppt-c7b80f0d).

Checks all hard submission package constraints:
- UTF-8 text files only; strictly rejects PDF/DOCX/PPTX/PNG/JPG/ZIP/binary files
- <= 50 files total
- <= 500 KB per file
- <= 2 MB total
- No symlinks
- Root SKILL.md with valid YAML frontmatter containing `name` and `description`
- Root SUBMISSION.md present (mandatory for Q6)
- No suspected API keys / credentials
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, List

MAX_FILES = 50
MAX_FILE_BYTES = 500 * 1024
MAX_TOTAL_BYTES = 2 * 1024 * 1024

FORBIDDEN_EXTS = {
    ".pdf", ".docx", ".doc", ".pptx", ".ppt", ".potx", ".xlsx", ".xls",
    ".png", ".jpg", ".jpeg", ".gif", ".bmp", ".webp", ".ico", ".tiff",
    ".zip", ".tar", ".gz", ".7z", ".rar", ".exe", ".dll", ".so", ".pyc", ".whl",
}

SECRET_PATTERNS = [
    re.compile(r"sk-[A-Za-z0-9]{20,}"),
    re.compile(r"ghp_[A-Za-z0-9]{30,}"),
    re.compile(r"AKIA[0-9A-Z]{16}"),
    re.compile(r"-----BEGIN (?:RSA |EC |OPENSSH )?PRIVATE KEY-----"),
]


def _check_frontmatter(skill_md: Path) -> List[str]:
    errs: List[str] = []
    txt = skill_md.read_text(encoding="utf-8")
    if not txt.startswith("---"):
        return ["SKILL.md must start with YAML frontmatter ('---')."]
    parts = txt.split("---", 2)
    if len(parts) < 3:
        return ["SKILL.md YAML frontmatter is not properly closed with '---'."]
    fm = parts[1]
    if not re.search(r"(?m)^name\s*:\s*\S+", fm):
        errs.append("SKILL.md frontmatter missing required 'name' field.")
    if not re.search(r"(?m)^description\s*:\s*\S+", fm):
        errs.append("SKILL.md frontmatter missing required 'description' field.")
    return errs


def validate_submission(root: Path) -> Dict[str, Any]:
    errors: List[str] = []
    warnings: List[str] = []
    files: List[Path] = []
    total_bytes = 0

    if not root.exists() or not root.is_dir():
        return {"ok": False, "errors": [f"Submission directory not found: {root}"], "warnings": []}

    for p in sorted(root.rglob("*")):
        if "__pycache__" in p.parts:
            errors.append(f"Remove __pycache__ directory/file before submission: {p.relative_to(root)}")
            continue
        if p.is_symlink():
            errors.append(f"Symlink forbidden: {p.relative_to(root)}")
            continue
        if p.is_dir():
            continue
        files.append(p)
        rel = str(p.relative_to(root))
        size = p.stat().st_size
        total_bytes += size

        if p.suffix.lower() in FORBIDDEN_EXTS:
            errors.append(f"Forbidden binary/document extension: {rel}")
        if size > MAX_FILE_BYTES:
            errors.append(f"File exceeds 500KB ({size} bytes): {rel}")

        raw = p.read_bytes()
        if b"\x00" in raw:
            errors.append(f"Null byte detected (binary content): {rel}")
            continue
        try:
            text = raw.decode("utf-8")
        except UnicodeDecodeError:
            errors.append(f"Non-UTF-8 file: {rel}")
            continue

        for pat in SECRET_PATTERNS:
            if pat.search(text):
                errors.append(f"Suspected credential/API key in {rel}")

    if len(files) > MAX_FILES:
        errors.append(f"File count {len(files)} exceeds limit {MAX_FILES}.")
    if total_bytes > MAX_TOTAL_BYTES:
        errors.append(f"Total size {total_bytes} bytes exceeds 2MB limit.")

    skill_md = root / "SKILL.md"
    if not skill_md.exists():
        errors.append("Missing required root file: SKILL.md")
    else:
        errors.extend(_check_frontmatter(skill_md))

    sub_md = root / "SUBMISSION.md"
    if not sub_md.exists():
        errors.append("Missing required root file for Q6: SUBMISSION.md")

    gh_url = root / "GITHUB_URL.txt"
    if not gh_url.exists():
        warnings.append("GITHUB_URL.txt not present yet (optional for base 100 pts; add before final submit for +5 GitHub bonus).")

    return {
        "ok": len(errors) == 0,
        "file_count": len(files),
        "total_bytes": total_bytes,
        "total_kb": round(total_bytes / 1024.0, 2),
        "errors": errors,
        "warnings": warnings,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description="Validate Q6 Skill submission package.")
    parser.add_argument("--dir", type=Path, required=True, help="Path to submission root directory")
    args = parser.parse_args()
    res = validate_submission(args.dir)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["ok"] else 1


if __name__ == "__main__":
    sys.exit(main())

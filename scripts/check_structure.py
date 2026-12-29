#!/usr/bin/env python3
"""Flag pull requests that change how many paragraphs a template has.

Compares each templates/<slug>/template.md against the same file on a base
ref (e.g. origin/main) and counts its blocks the way build_docx.py parses
them: paragraphs, numbered clauses, bullets, headings, table rows and rules.

A formatting fix should never change those counts. If one does, lines were
probably joined or split by accident: for example, numbered clauses run
together into one paragraph. The word-for-word check in build_docx.py cannot
catch that, because no words are lost.

This only warns. Adding or removing a clause on purpose is fine; the warning
just makes the change visible to the reviewer. In GitHub Actions each change
shows as a warning on the pull request.

Usage:
  python3 scripts/check_structure.py --base origin/main
"""

import argparse
import collections
import subprocess
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from build_docx import parse_blocks  # noqa: E402

LABELS = {
    "paragraph": "paragraphs",
    "ordered": "numbered clauses",
    "bullet": "bullets",
    "heading": "headings",
    "table_row": "table rows",
    "rule": "rules",
}


def counts(md):
    tally = collections.Counter()
    for kind, payload in parse_blocks(md):
        if kind == "table":
            tally["table_row"] += len(payload)
        else:
            tally[kind] += 1
    return tally


def base_text(ref, path):
    result = subprocess.run(["git", "show", f"{ref}:{path}"],
                            capture_output=True, text=True)
    return result.stdout if result.returncode == 0 else None


def main():
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--base", required=True, help="git ref to compare against")
    args = parser.parse_args()

    root = Path(__file__).resolve().parent.parent
    changed = []
    for path in sorted((root / "templates").glob("*/template.md")):
        rel = path.relative_to(root).as_posix()
        before = base_text(args.base, rel)
        if before is None:
            continue  # a new template has nothing to compare against
        old, new = counts(before), counts(path.read_text(encoding="utf-8"))
        diffs = [f"{LABELS.get(k, k)} {old[k]} -> {new[k]}"
                 for k in LABELS if old[k] != new[k]]
        if diffs:
            changed.append(f"{path.parent.name}: " + ", ".join(diffs))

    if not changed:
        print(f"Paragraph counts match {args.base} for every template.")
        return 0

    print(f"Paragraph counts differ from {args.base}. Expected if clauses were")
    print("added or removed on purpose; otherwise lines were probably joined or")
    print("split by accident.")
    for line in changed:
        print(f"  {line}")
        # Shows as a warning annotation on the pull request in GitHub Actions.
        print(f"::warning title=Paragraph count changed::{line}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

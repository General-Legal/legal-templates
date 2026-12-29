#!/usr/bin/env python3
"""Fail if a pull request changes how many paragraphs a template has.

Compares each templates/<slug>/template.md against the same file on a base
ref (e.g. origin/main) and counts its blocks the way build_docx.py parses
them: paragraphs, numbered clauses, bullets, headings, table rows and rules.

A formatting fix should never change those counts. If one does, lines were
probably joined or split by accident: for example, numbered clauses run
together into one paragraph. The word-for-word check in build_docx.py cannot
catch that, because no words are lost.

A change that really does add or remove paragraphs (a new clause, a deleted
section) is fine: add the label `paragraph-count-change` to the pull request
and the workflow skips this check. The counts are still printed for review.

Usage:
  python3 scripts/check_structure.py --base origin/main
  python3 scripts/check_structure.py --base origin/main --report-only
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
    parser.add_argument("--report-only", action="store_true",
                        help="print changes but always exit 0")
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

    print(f"Paragraph counts differ from {args.base}:")
    for line in changed:
        print(f"  {line}")
    if args.report_only:
        return 0
    print("\nIf this is intended (a clause added or removed), add the label "
          "`paragraph-count-change` to the pull request. If it is a formatting "
          "fix, lines were probably joined or split by accident.")
    return 1


if __name__ == "__main__":
    sys.exit(main())

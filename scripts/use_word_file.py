#!/usr/bin/env python3
"""
Put a reviewed Word file in place for a template, with its markdown.

The usual way a suggestion made on GitHub is accepted: the pull request's
workflow run attaches a redline (the approved Word file with the suggested
edits as tracked changes); an attorney accepts or rejects each change in Word
and saves it. Run this on the reviewed file, on the pull request's branch:

    python3 scripts/use_word_file.py mutual-nda "~/Downloads/mutual-nda (reviewed).docx"

It refuses a file that still has tracked changes or comments, copies it to
docx-originals/, regenerates templates/<template>/template.md from it, and
checks the two match. Commit both files to the pull request: the
contributor's own commits stay in it, so they are credited when it is merged,
and the markdown now shows exactly what was approved.
"""

import argparse
import difflib
import shutil
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import convert_docx as cv  # noqa: E402
from check_conversion import check, unresolved_review  # noqa: E402


def main():
    root = Path(__file__).resolve().parent.parent
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("template", help="template folder name, e.g. mutual-nda")
    parser.add_argument("docx", help="the reviewed Word file")
    args = parser.parse_args()

    stems = {slug: stem for stem, slug in cv.TEMPLATE_MAP.items()}
    if args.template not in stems:
        print(f"unknown template: {args.template} (one of: {', '.join(sorted(stems))})", file=sys.stderr)
        return 1
    src = Path(args.docx).expanduser()
    if not src.exists():
        print(f"not found: {src}", file=sys.stderr)
        return 1
    pending = unresolved_review(src)
    if pending:
        print(f"{src.name}: " + "; ".join(pending) + ". Accept or reject everything in Word, save, and run this again.", file=sys.stderr)
        return 1

    dest = root / "docx-originals" / f"{stems[args.template]}.docx"
    md_path = root / "templates" / args.template / "template.md"
    before = md_path.read_text(encoding="utf-8")
    shutil.copyfile(src, dest)
    after = cv.convert(str(dest)) + "\n"
    md_path.write_text(after, encoding="utf-8")
    if not check(stems[args.template], root):
        return 1

    changed = [l for l in difflib.unified_diff(before.splitlines(), after.splitlines(), lineterm="", n=0)
               if l[:1] in "+-" and not l.startswith(("+++", "---"))]
    added = sum(1 for l in changed if l.startswith("+") and l[1:].strip())
    removed = sum(1 for l in changed if l.startswith("-") and l[1:].strip())
    print(f"\n{dest.relative_to(root)} replaced and {md_path.relative_to(root)} regenerated from it.")
    if added or removed:
        print(f"Compared with the markdown in the pull request: {removed} line(s) taken out, {added} line(s) added or changed"
              " (edits the reviewer rejected or changed).")
    else:
        print("The markdown is exactly as suggested: every suggested edit was accepted.")
    print("Commit both files to the pull request:")
    print(f'    git add "{dest.relative_to(root)}" "{md_path.relative_to(root)}"')
    print('    git commit -m "Attorney-reviewed Word file for this suggestion"')
    return 0


if __name__ == "__main__":
    sys.exit(main())

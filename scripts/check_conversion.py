"""
Check that a markdown template carries everything in its .docx source.

For each docx-originals/<stem>.docx with a template in TEMPLATE_MAP, compares
the document's text (all tracked changes accepted, table of contents left out)
with templates/<slug>/template.md, word by word, and checks that every external
link in the .docx appears in the markdown as [text](url). Exits non-zero on any
loss, so a converter change can't silently drop text again.

Usage:
    python3 scripts/check_conversion.py              # every mapped template
    python3 scripts/check_conversion.py cookie-notice  # one or more stems
"""

import re
import sys
import difflib
from pathlib import Path

from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parent))
from convert_docx import TEMPLATE_MAP, WML, normalize_text  # noqa: E402

REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def docx_words_and_links(path):
    doc = Document(path)
    body = doc.element.body
    words, links = [], []
    for p in body.iter(f"{WML}p"):
        ppr = p.find(f"{WML}pPr")
        style = ppr.find(f"{WML}pStyle") if ppr is not None else None
        if style is not None and style.get(f"{WML}val", "").lower().startswith("toc"):
            continue
        text = []
        for t in p.iter(f"{WML}t", f"{WML}tab", f"{WML}br", f"{WML}cr"):
            if any(a.tag in (f"{WML}del", f"{WML}moveFrom") for a in t.iterancestors()):
                continue
            text.append(t.text or "" if t.tag == f"{WML}t" else " ")
        words += tokens("".join(text))
    for h in body.iter(f"{WML}hyperlink"):
        rid = h.get(REL)
        if rid and rid in doc.part.rels and doc.part.rels[rid].is_external:
            links.append(doc.part.rels[rid].target_ref)
    return words, links


def md_words_and_links(path):
    md = path.read_text(encoding="utf-8")
    links = re.findall(r"\]\((\S+?)\)", md)
    md = re.sub(r"\[([^\]]*)\]\([^)]*\)", r"\1", md)
    md = md.replace("**Signature Block**", " ")
    md = re.sub(r"</?mark>|[*#|`>]|^-{3,}$", " ", md, flags=re.M)
    return tokens(md), links


def tokens(text):
    text = normalize_text(text).lower()
    # Bare one- or two-digit numbers are left out: list numbering is typed text in
    # some .docx files and generated numbering ("1.") in the markdown.
    return [w for w in re.findall(r"[a-z0-9$%§]+", text) if not re.fullmatch(r"\d{1,2}", w)]


def check(stem, root):
    src = root / "docx-originals" / f"{stem}.docx"
    md = root / "templates" / TEMPLATE_MAP[stem] / "template.md"
    dw, dl = docx_words_and_links(src)
    mw, ml = md_words_and_links(md)
    sm = difflib.SequenceMatcher(None, dw, mw, autojunk=False)
    missing = [" ".join(dw[a1:a2]) for op, a1, a2, _, _ in sm.get_opcodes() if op in ("delete", "replace")]
    lost_links = [u for u in dl if u not in ml]
    ok = not missing and not lost_links
    print(f"{'OK  ' if ok else 'FAIL'} {stem}: {len(dw)} words, {len(dl)} links in .docx")
    for m in missing[:10]:
        print(f"       missing text: {m[:120]}")
    for u in lost_links:
        print(f"       missing link: {u}")
    return ok


def main():
    root = Path(__file__).resolve().parent.parent
    stems = sys.argv[1:] or [s for s in TEMPLATE_MAP if (root / "docx-originals" / f"{s}.docx").exists()]
    results = [check(s, root) for s in stems]
    sys.exit(0 if all(results) else 1)


if __name__ == "__main__":
    main()

"""
Check that a markdown template carries everything in its .docx source.

For each docx-originals/<stem>.docx with a template in TEMPLATE_MAP, compares
the document's text (all tracked changes accepted, table of contents left out)
with templates/<slug>/template.md, word by word, and checks that every external
link in the .docx appears in the markdown as [text](url). Clause numbers count
as words: each paragraph's number is the one Word shows for it (worked out by
word_numbering.py), so a missing or wrong "4.2" or "(c)" fails the check too.
Exits non-zero on any loss, so a converter change can't silently drop text again.

Usage:
    python3 scripts/check_conversion.py              # every mapped template
    python3 scripts/check_conversion.py mutual-nda    # one or more templates
"""

import re
import sys
import difflib
import zipfile
from pathlib import Path

from docx import Document

sys.path.insert(0, str(Path(__file__).resolve().parent))
from convert_docx import TEMPLATE_MAP, WML, normalize_text  # noqa: E402
from word_numbering import Numbering  # noqa: E402

REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def docx_words_and_links(path):
    doc = Document(path)
    body = doc.element.body
    words, links = [], []
    with zipfile.ZipFile(path) as z:
        numbering = Numbering(z)
    for p in body.iter(f"{WML}p"):
        label, _, is_bullet = numbering.label(p)
        ppr = p.find(f"{WML}pPr")
        style = ppr.find(f"{WML}pStyle") if ppr is not None else None
        if style is not None and style.get(f"{WML}val", "").lower().startswith("toc"):
            continue
        text = []
        for t in p.iter(f"{WML}t", f"{WML}tab", f"{WML}br", f"{WML}cr"):
            if any(a.tag in (f"{WML}del", f"{WML}moveFrom") for a in t.iterancestors()):
                continue
            text.append(t.text or "" if t.tag == f"{WML}t" else " ")
        if not "".join(text).strip():
            continue
        words += tokens(("" if is_bullet else label) + " " + "".join(text))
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
    md = re.sub(r"<br>|</?mark>|[*#|`>]|^-{3,}$", " ", md, flags=re.M)
    return tokens(md), links


def tokens(text):
    text = normalize_text(text).lower()
    text = re.sub("[\u200b\u200c\u200d\ufeff]", "", text)
    return re.findall(r"[a-z0-9$%§]+", text)


def check(stem, root, src=None, md=None):
    src = src or root / "docx-originals" / f"{stem}.docx"
    md = md or root / "templates" / TEMPLATE_MAP[stem] / "template.md"
    dw, dl = docx_words_and_links(src)
    mw, ml = md_words_and_links(md)
    sm = difflib.SequenceMatcher(None, dw, mw, autojunk=False)
    missing = [" ".join(dw[a1:a2]) for op, a1, a2, _, _ in sm.get_opcodes() if op in ("delete", "replace")]
    # And the other way: text in template.md that the Word file doesn't have,
    # such as a suggestion that adds words, merged without the Word file.
    extra = [" ".join(mw[b1:b2]) for op, _, _, b1, b2 in sm.get_opcodes() if op in ("insert", "replace")]
    lost_links = [u for u in dl if u not in ml]
    glued = glued_paragraphs(Path(md).read_text(encoding="utf-8"))
    notes = footnotes_with_text(src)
    pending = unresolved_review(src)
    ok = not missing and not extra and not lost_links and not glued and not notes and not pending
    print(f"{'OK  ' if ok else 'FAIL'} {stem}: {len(dw)} words, {len(dl)} links in .docx")
    for m in missing[:10]:
        print(f"       missing text: {m[:120]}")
    for m in extra[:10]:
        print(f"       text not in the Word file: {m[:120]}")
    for u in lost_links:
        print(f"       missing link: {u}")
    for g in glued[:10]:
        print(f"       paragraph GitHub would show inside the bullet or table above it: {g[:100]}")
    for n in notes:
        print(f"       footnote the markdown can't carry (move its text into the document): {n[:100]}")
    for p_ in pending:
        print(f"       {p_}: accept or reject them in Word, then save")
    return ok


def unresolved_review(src):
    """Tracked changes or comments still in the Word file. The website must
    only ever serve a clean, approved document."""
    out = []
    with zipfile.ZipFile(src) as z:
        xml = z.read("word/document.xml").decode("utf-8")
        changes = len(re.findall(r"<w:(?:ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|trPrChange|tcPrChange|numberingChange)\b", xml))
        if changes:
            out.append(f"{changes} tracked change(s) not yet accepted or rejected")
        comments = len(re.findall(r"<w:commentReference\b", xml))
        if comments:
            out.append(f"{comments} comment(s) left in the document")
    return out


def glued_paragraphs(md):
    """Paragraphs written directly under a bullet or a table row, with no blank
    line between: GitHub shows those as part of the bullet or table."""
    lines = md.split("\n")
    out = []
    for prev, cur in zip(lines, lines[1:]):
        if cur.strip() and not cur.lstrip().startswith(("- ", "|")) and (prev.lstrip().startswith("- ") or prev.startswith("|")):
            out.append(cur)
    return out


def footnotes_with_text(src):
    """Text of any footnote or endnote in the Word file (template.md has none)."""
    out = []
    with zipfile.ZipFile(src) as z:
        for part in ("word/footnotes.xml", "word/endnotes.xml"):
            if part not in z.namelist():
                continue
            xml = z.read(part).decode("utf-8")
            for m in re.finditer(r"<w:(?:footnote|endnote)\b([^>]*)>(.*?)</w:(?:footnote|endnote)>", xml, re.S):
                if 'w:type="' in m.group(1):   # separators, not notes
                    continue
                text = "".join(re.findall(r"<w:t[^>]*>([^<]*)", m.group(2))).strip()
                if text:
                    out.append(text)
    return out


def main():
    root = Path(__file__).resolve().parent.parent
    by_slug = {slug: stem for stem, slug in TEMPLATE_MAP.items()}
    # Accept template folder names (mutual-nda) as well as .docx names.
    stems = [by_slug.get(a, a) for a in sys.argv[1:]] or [
        s for s in TEMPLATE_MAP if (root / "docx-originals" / f"{s}.docx").exists()]
    results = [check(s, root) for s in stems]
    sys.exit(0 if all(results) else 1)


if __name__ == "__main__":
    main()

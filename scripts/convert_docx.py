"""
Convert .docx legal templates to clean, LLM-optimized markdown.

Reads .docx files from docx-originals/ and writes markdown to
templates/<slug>/template.md.

Usage:
    python3 scripts/convert_docx.py

Requires:
    pip install python-docx

Design principles:
- Highlighted text becomes <mark>text</mark> (template placeholders).
- No programmatic templating syntax. The output is a readable legal
  document, not code.
- Preserve document structure: headings, numbered lists, tables,
  and paragraphs. Every clause keeps the number Word shows for it
  ("4.", "4.2", "(a)", "ii."), worked out from the document's own list
  definitions by word_numbering.py, so cross-references still make sense.
- Normalize non-ASCII whitespace and smart punctuation to ASCII
  equivalents for maximum compatibility.
- Signature-block tables are simplified into plain text.
"""

import argparse
import re
import sys
import zipfile
from pathlib import Path
from docx import Document
from docx.enum.text import WD_COLOR_INDEX

sys.path.insert(0, str(Path(__file__).resolve().parent))
from word_numbering import Numbering  # noqa: E402

# Word XML namespace prefix
WML = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

# Maps each .docx stem (the library slug used by fetch_templates.py)
# to the directory slug under templates/.
TEMPLATE_MAP = {
    "business-associate-agreement-baa": "business-associate-agreement",
    "mutual-non-disclosure-agreement-nda": "mutual-nda",
    "one-way-non-disclosure-agreement-nda": "one-way-nda",
    "mutual-non-disclosure-agreement-nda-short-form": "mutual-nda-short-form",
    "one-way-non-disclosure-agreement-nda-short-form": "one-way-nda-short-form",
    "cookie-notice": "cookie-notice",
    "privacy-policy-u-s-only": "privacy-policy-us",
    "privacy-policy-gdpr-enhanced": "privacy-policy-gdpr",
    "terms-of-use": "terms-of-use",
    "data-processing-addendum-dpa": "dpa-us",
    "data-processing-addendum-dpa-u-s-and-european-personal-data": "dpa-global",
    "advisor-agreement": "advisor-agreement",
    "employee-offer-letter": "employee-offer-letter",
    "master-services-agreement-msa": "master-services-agreement",
}


def is_highlighted(run):
    """Return True if the run has any highlight color applied."""
    hl = run.font.highlight_color
    return hl is not None and hl != WD_COLOR_INDEX.AUTO


def _style_flag(style, attr):
    """True/False/None for bold, italic or all_caps set on a style or a style it is based on."""
    guard = 0
    while style is not None and guard < 20:
        v = getattr(style.font, attr, None)
        if v is not None:
            return v
        style = style.base_style
        guard += 1
    return None


def _run_flag(run, attr, xml_tags=()):
    """The formatting Word shows for a run: its own setting, else its paragraph style's."""
    v = getattr(run.font, attr, None) if attr != "bold" and attr != "italic" else getattr(run, attr)
    rpr = run._r.rPr
    for tag in xml_tags:
        el = rpr.find(f"{WML}{tag}") if rpr is not None else None
        if el is not None:
            return el.get(f"{WML}val") not in ("0", "false")
    if v is not None:
        return v
    para_style = getattr(run._parent, "style", None)
    return bool(_style_flag(para_style, attr))


# run_to_text marks each run's text with its formatting using private-use
# characters; render_inline() later merges neighbouring runs that look the
# same and writes one pair of markers around each stretch. Writing markers
# run by run produced output GitHub cannot read, such as **"*****Control***".
_OPEN, _SEP, _CLOSE = "\ue001", "\ue002", "\ue003"
_TOKEN = re.compile(f"{_OPEN}([bim]*){_SEP}(.*?){_CLOSE}", re.S)


def run_to_text(run):
    """A run's text, tagged with the formatting Word shows for it."""
    # Zero-width characters carry no text; drop them here.
    text = re.sub("[\u200b\u200c\u200d\ufeff]", "", run.text)
    if not text:
        return ""
    # Text Word shows in capitals through formatting (all caps or small caps,
    # used for disclaimers and titles) is written in capitals, since markdown
    # has no such formatting.
    if _run_flag(run, "all_caps", ("caps", "smallCaps")):
        text = text.upper()
    flags = ("m" if is_highlighted(run) else "") + ("b" if _run_flag(run, "bold") else "") + ("i" if _run_flag(run, "italic") else "")
    return f"{_OPEN}{flags}{_SEP}{text}{_CLOSE}" if flags else text


def render_inline(text):
    """Turn tagged runs into markdown emphasis.

    Neighbouring runs with the same formatting are merged; spaces between two
    runs that share a format join them; markers always touch the words they
    wrap (GitHub shows "**Fees. **" with its asterisks); italic nests inside
    bold.
    """
    segs = []  # [flags, text]
    pos = 0
    for m in _TOKEN.finditer(text):
        if m.start() > pos:
            segs.append(["", text[pos:m.start()]])
        segs.append([m.group(1), m.group(2)])
        pos = m.end()
    if pos < len(text):
        segs.append(["", text[pos:]])
    # Whitespace-only pieces take the format of their neighbours when both agree.
    for k, seg in enumerate(segs):
        if not seg[1].strip(" \t\u00a0") and 0 < k < len(segs) - 1 and segs[k - 1][0] == segs[k + 1][0]:
            seg[0] = segs[k - 1][0]
    merged = []
    for f, t in segs:
        if merged and merged[-1][0] == f:
            merged[-1][1] += t
        else:
            merged.append([f, t])
    # Open and close markers only where the formatting changes; bold is the
    # outer marker, italic the inner one; whitespace stays outside markers.
    out, open_ = [], ""      # open_: markers currently open, outermost first
    pending = ""             # whitespace waiting to be written

    def markers_for(f):
        return ("**" if "b" in f else "") + ("*" if "i" in f else "")

    for f, t in merged:
        core = t.strip(" \t\u00a0")
        lead = t[: len(t) - len(t.lstrip(" \t\u00a0"))]
        trail = t[len(t.rstrip(" \t\u00a0")):] if core else ""
        if not core:
            pending += t
            continue
        want = markers_for(f)
        if want != open_:
            # Keep the longest shared outer marker open, close the rest.
            keep = open_ if want.startswith(open_) else ("**" if open_.startswith("**") and want.startswith("**") else "")
            out.append(open_[len(keep):][::-1])
            out.append(pending + lead)
            out.append(want[len(keep):])
            open_ = want
        else:
            out.append(pending + lead)
        pending = ""
        out.append(f"<mark>{core}</mark>" if "m" in f else core)
        pending = trail
    out.append(open_[::-1])
    out.append(pending)
    return "".join(out)


# Containers whose runs belong to the paragraph's visible text. python-docx's
# Paragraph.runs only returns runs that are direct children of <w:p>, so text
# inside any of these was silently dropped (hyperlink text, accepted tracked
# insertions, content controls, smart tags).
_PASS_THROUGH = {"ins", "smartTag", "customXml", "sdt", "sdtContent", "fldSimple", "moveTo", "dir", "bdo"}
# Containers whose text is not part of the final document.
_SKIP = {"del", "moveFrom", "pPr", "rPr", "proofErr", "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd"}
_REL_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def _link(text, url):
    """Render an external link. Internal anchors (url None) stay plain text."""
    if not url or not text.strip():
        return text
    return f"[{text}]({url})"


def _inline_parts(elem, para):
    """Yield markdown fragments for the inline content of ``elem`` in order.

    Handles hyperlinks (<w:hyperlink> with an r:id for external links, or a
    w:anchor for links inside the document), field-code hyperlinks
    (HYPERLINK fields built from fldChar/instrText runs), and text nested in
    tracked insertions or content controls. Deleted text is skipped, which is
    the same as reading the document with all changes accepted.
    """
    from docx.text.run import Run

    field = None  # {"instr": str, "result": [str], "phase": "instr"|"result"}
    for child in elem.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag in _SKIP:
            continue
        if tag == "r":
            fld = child.find(f"{WML}fldChar")
            if fld is not None:
                kind = fld.get(f"{WML}fldCharType")
                if kind == "begin":
                    field = {"instr": "", "result": [], "phase": "instr"}
                elif kind == "separate" and field is not None:
                    field["phase"] = "result"
                elif kind == "end" and field is not None:
                    text = render_inline("".join(field["result"]))
                    m = re.match(r'\s*HYPERLINK\s+"([^"]+)"', field["instr"])
                    yield _link(text, m.group(1)) if m and not field["instr"].strip().startswith("HYPERLINK \\l") else text
                    field = None
                continue
            instr = child.find(f"{WML}instrText")
            if instr is not None and field is not None and field["phase"] == "instr":
                field["instr"] += instr.text or ""
                continue
            piece = run_to_text(Run(child, para))
            if field is not None:
                if field["phase"] == "result":
                    field["result"].append(piece)
                continue
            yield piece
        elif tag == "hyperlink":
            inner = "".join(_inline_parts(child, para))
            url = None
            rid = child.get(_REL_ID)
            if rid and rid in para.part.rels:
                rel = para.part.rels[rid]
                url = rel.target_ref if rel.is_external else None
            # An internal link stays plain text, formatted with its neighbours.
            yield _link(render_inline(inner), url) if url else inner
        elif tag in _PASS_THROUGH:
            yield from _inline_parts(child, para)
    # A field that spans paragraphs (a table of contents) has no end here:
    # keep whatever result text this paragraph holds.
    if field is not None and field["phase"] == "result":
        yield "".join(field["result"])


# Word's label for each paragraph, filled in by convert() before anything is
# written: {<w:p> element: (label, level, is_bullet)}.
LABELS = {}


def para_label(para):
    return LABELS.get(para._element, ("", None, False))


def para_to_text(para):
    """Assemble a paragraph's visible text into a single markdown string.

    Adjacent <mark> tags and bold markers are merged so the output
    doesn't contain empty or redundant formatting spans.
    """
    text = render_inline("".join(_inline_parts(para._element, para)))
    text = text.replace("\u200d", "")  # zero-width joiners Word leaves before typed labels
    # A line break inside a paragraph (Shift+Enter in Word) becomes "<br>":
    # a raw newline would end a markdown table row or a heading.
    text = re.sub(r"[ \t]*\n[ \t]*", "<br>", text.strip("\n"))
    text = re.sub(r"^(?:<br>|\s)+|(?:<br>|\s)+$", "", text)
    return text.strip()


def bullet_depth(para):
    """0 for a top-level bullet, 1 for a bullet beneath it, and so on.

    Word's list level counts every level of the list definition, and some
    bullet lists start below level 0, so depth is counted from the shallowest
    level that list uses in the document.
    """
    _, level, _ = para_label(para)
    lst = LIST_OF.get(para._element)
    return max(0, (level or 0) - BULLET_BASE.get(lst, 0))


BULLET_BASE = {}   # list definition -> shallowest bullet level used
LIST_OF = {}       # <w:p> -> its list definition


def table_to_markdown(table):
    """Convert a docx table to markdown.

    Regular tables become pipe-delimited markdown tables. Signature
    block tables (detected by the presence of fields like "By:" and
    party labels like "Company") are converted to plain-text blocks
    instead, since their grid layout is not meaningful.
    """
    from docx.table import _Cell

    def own(el, tag):
        """Descendants of ``el`` named ``tag`` that belong to ``el``'s own grid,
        including those wrapped in content controls (<w:sdt>), which
        python-docx's row.cells and table.rows do not see."""
        for child in el.iterchildren():
            name = child.tag.split("}")[-1]
            if name == tag:
                yield child
            elif name in ("sdt", "sdtContent", "customXml"):
                yield from own(child, tag)

    rows = []
    for tr in own(table._tbl, "tr"):
        cells = []
        for tc in own(tr, "tc"):
            cell = _Cell(tc, table)
            lines = []
            for p in cell.paragraphs:
                t = para_to_text(p)
                if not t:
                    continue
                label, _, is_bullet = para_label(p)
                if is_bullet:
                    t = f"\u2022 {t}"
                elif label:
                    t = f"{label} {t}"
                lines.append(t)
            # GitHub shows "<br>" as a line break inside a table cell.
            cells.append("<br>".join(lines))
        rows.append(cells)

    # Drop rows whose cells are all empty (decorative/layout rows in docx).
    rows = [r for r in rows if any(c for c in r)]
    if not rows:
        return ""

    # Detect signature blocks
    all_text = " ".join(" ".join(r) for r in rows).lower()
    sig_labels = ["by:", "name:", "printed name:", "title:", "signature"]
    party_labels = ["company", "recipient", "signatory", "customer"]
    if any(s in all_text for s in sig_labels) and any(p in all_text for p in party_labels) and len(rows) > 4:
        return signature_block(rows)

    # Regular markdown table
    lines = []
    lines.append("| " + " | ".join(rows[0]) + " |")
    lines.append("| " + " | ".join("---" for _ in rows[0]) + " |")
    for row in rows[1:]:
        while len(row) < len(rows[0]):
            row.append("")
        lines.append("| " + " | ".join(row) + " |")
    return "\n".join(lines)


def signature_block(rows):
    """Convert a signature table into a readable plain-text block.

    Merged cells in docx tables cause python-docx to repeat cell
    values, so we deduplicate before rendering. Party headers are
    bolded, and field labels are rendered as a simple list.
    """
    # Merged cells are already collapsed in table_to_markdown, so repeated
    # labels here are real: each party has its own "By:", "Name:" and "Title:".
    seen = []
    for row in rows:
        for cell in row:
            text = cell.strip()
            if text:
                seen.append(text)

    lines = [""]
    for cell in seen:
        upper = cell.upper().replace(":", "").strip()
        if upper in ("COMPANY", "CUSTOMER", "RECIPIENT", "OTHER SIGNATORY"):
            lines.append(f"**{cell.strip().rstrip(':')}**")
            continue
        for part in cell.split("<br>"):
            clean = part.strip() if ":" in part else part.replace("_", "").strip()
            if clean:
                lines.extend([clean, ""])
    return "\n".join(lines)


def normalize_text(text):
    """Replace non-ASCII whitespace and smart punctuation with ASCII.

    Preserves meaningful symbols like section (S) and copyright (c).
    """
    text = text.replace("\u00a0", " ")   # non-breaking space
    text = text.replace("\u2018", "'")    # left single quote
    text = text.replace("\u2019", "'")    # right single quote
    text = text.replace("\u201c", '"')    # left double quote
    text = text.replace("\u201d", '"')    # right double quote
    text = text.replace("\u2014", "--")   # em dash
    return text


def convert(docx_path):
    """Convert a .docx file to LLM-optimized markdown.

    Walks the document body in order, handling paragraphs, headings,
    numbered lists, and tables. Returns the full markdown string.
    """
    doc = Document(docx_path)
    lines = []
    prev_blank = False

    # Work out every paragraph's label in document order (body and table
    # cells alike), the way Word counts them.
    LABELS.clear()
    with zipfile.ZipFile(docx_path) as z:
        numbering = Numbering(z)
    BULLET_BASE.clear()
    LIST_OF.clear()
    for p in doc.element.body.iter(f"{WML}p"):
        LABELS[p] = label = numbering.label(p)
        resolved = numbering.list_of(p)
        if label[2] and resolved is not None:
            LIST_OF[p] = resolved
            BULLET_BASE[resolved] = min(BULLET_BASE.get(resolved, 99), label[1] or 0)

    def body_blocks(parent):
        for el in parent.iterchildren():
            t = el.tag.split("}")[-1]
            if t in ("sdt", "sdtContent", "customXml"):
                yield from body_blocks(el)
            else:
                yield el

    from docx.text.paragraph import Paragraph
    from docx.table import Table

    for block in body_blocks(doc.element.body):
        tag = block.tag.split("}")[-1]

        if tag == "tbl":
            md = table_to_markdown(Table(block, doc._body))
            if md:
                lines.append("")
                lines.append(md)
                lines.append("")
                prev_blank = True
            continue

        if tag != "p":
            continue

        para = Paragraph(block, doc._body)
        # A table of contents is navigation for the Word file, not content.
        if para.style is not None and para.style.name.lower().startswith("toc"):
            continue

        text = para_to_text(para)
        # A page break on an otherwise empty paragraph (such as the one closing a
        # template's cover page) becomes a horizontal rule, once.
        if not text and block.find(f".//{WML}br[@{WML}type='page']") is not None:
            if lines and lines[-1] != "---":
                lines.extend(["", "---", ""])
                prev_blank = True
            continue
        if not text:
            # An empty paragraph separates what comes before and after it. The
            # blank line must actually be written: without it, a paragraph that
            # follows a bullet is shown on GitHub as part of that bullet.
            if not prev_blank:
                lines.append("")
                prev_blank = True
            continue

        style = para.style.name

        # Headings. Some templates put whole clauses in a heading style (a
        # numbered clause whose first words act as its title): those read as
        # body text, so only a short line is treated as a heading.
        plain = re.sub(r"[*_]|<[^>]+>", "", text)
        if style.startswith("Heading") and (len(plain) > 90 or re.search(r"[.:]\s+\S.{25,}", plain)
                                             or para_label(para)[0]):
            style = "Normal"
        if style.startswith("Heading"):
            try:
                level = int(style.split()[-1])
            except ValueError:
                level = 1
            label, _, _ = para_label(para)
            lines.append("")
            # A heading is bold already: drop emphasis markers around it.
            text = re.sub(r"^(\*{1,3})(.*?)\1$", r"\2", text.strip())
            lines.append(f"{'#' * level} {label + ' ' if label else ''}{text}")
            lines.append("")
            prev_blank = True
            continue

        label, _, is_bullet = para_label(para)

        # Bullets: a markdown list, indented two spaces per level.
        if is_bullet:
            if lines and not lines[-1].lstrip().startswith("- ") and not prev_blank:
                lines.append("")
            lines.append(f"{'  ' * bullet_depth(para)}- {text}")
            prev_blank = False
            continue

        # A number typed into the text and caught inside the bold of its title
        # ("**1. Arbitration.**") goes in front, like a Word number.
        typed = re.match(r"^(\*{1,3})(\(?\d{1,3}(?:\.\d{1,3})*\.?|\([a-z]{1,4}\))\s+(?=\S)", text)
        if typed and not label:
            text = f"{typed.group(2)} {typed.group(1)}{text[typed.end():]}"

        # Numbered clauses: a paragraph that starts with Word's label, as
        # plain text, so "4.2" and "(a)" read exactly as in the Word file.
        if not prev_blank and lines:
            lines.append("")
        lines.append(f"{label} {text}" if label else text)
        lines.append("")
        prev_blank = True

    result = "\n".join(lines).strip()
    result = re.sub(r"\n{3,}", "\n\n", result)
    result = normalize_text(result)
    return result


def main():
    parser = argparse.ArgumentParser(description="Convert the Word templates in docx-originals/ to markdown.")
    parser.add_argument("templates", nargs="*", help="template folder names (e.g. mutual-nda); default: all")
    parser.add_argument("--out", help="write here instead of templates/<slug>/template.md (for comparing)")
    args = parser.parse_args()

    root = Path(__file__).resolve().parent.parent
    originals = root / "docx-originals"

    if not originals.exists():
        print(f"Error: {originals} not found.")
        return

    converted = 0
    for f in sorted(originals.glob("*.docx")):
        if f.name.startswith("~$"):
            continue
        slug = TEMPLATE_MAP.get(f.stem)
        if not slug:
            print(f"Skipping (no mapping): {f.name}")
            continue
        if args.templates and slug not in args.templates:
            continue
        print(f"Converting: {f.name}")
        md = convert(f)
        dest = Path(args.out) / f"{slug}.md" if args.out else root / "templates" / slug / "template.md"
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_text(md + "\n", encoding="utf-8")
        print(f"  -> {dest} ({len(md):,} chars)")
        converted += 1

    print(f"\nConverted {converted} templates.")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
Apply a suggestion made in template.md to the template's Word file.

The approved Word files in docx-originals/ are the source of truth and
template.md is generated from them (convert_docx.py). People suggest changes
on GitHub by editing template.md. This script carries such an edit into the
Word file: the workflow uses it (with --check --redline-dir) to attach a
redline for an attorney to accept or reject in Word, and use_word_file.py
then puts the reviewed file in place. Run without --check it changes the
Word file directly. How edits are made:

- Changed wording is edited inside the matching Word paragraph; text that did
  not change keeps its exact formatting, and new text takes the formatting
  of the text around it. Bold and italics follow the markdown.
- A new paragraph copies the layout of a similar paragraph nearby: a new
  "4.3" clause is numbered by Word like the clauses around it, a new bullet
  becomes a bullet. Numbers typed in the markdown are ignored: Word decides
  them, and template.md is regenerated afterwards so it shows Word's numbers.
- A deleted paragraph is removed.
- Changes to a table's shape, new links, and anything else that can't be
  made safely are reported and nothing is changed for that template: make
  those in Word.

With --redline-dir it also writes a copy of each changed Word file with the
edits as tracked changes, for review in Word.

Usage:
    python3 scripts/apply_markdown.py                      # every template
    python3 scripts/apply_markdown.py mutual-nda --redline-dir build/redlines
    python3 scripts/apply_markdown.py --base origin/main   # skip templates whose
                                                           # Word file changed since
    python3 scripts/apply_markdown.py --check              # report only, change nothing

Exit status 1 if any suggestion could not be applied.
"""

import argparse
import copy
import datetime
import difflib
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.table import Table, _Cell
from docx.text.paragraph import Paragraph
from docx.text.run import Run

sys.path.insert(0, str(Path(__file__).resolve().parent))
import convert_docx as cv  # noqa: E402
from word_numbering import Numbering  # noqa: E402

AUTHOR = "GitHub suggestion"
LABEL = re.compile(r"^(\d{1,3}(?:\.\d{1,3})*\.?|\([a-zA-Z]{1,4}\)|[a-z]{1,4}[.)]|[ivx]{1,5}\.)\s+(?=\S)")
NORMALIZE = {"\u00a0": " ", "\u2018": "'", "\u2019": "'", "\u201c": '"', "\u201d": '"', "\u2014": "--"}
ZERO_WIDTH = "\u200b\u200c\u200d\ufeff"
TEXT_CHILDREN = {"rPr", "t", "tab", "br", "cr", "lastRenderedPageBreak", "noBreakHyphen", "softHyphen"}


class CannotApply(Exception):
    """A change this script can't make safely; it has to be made in Word."""


# --------------------------------------------------------------------------
# Reading template.md into items: one per Word paragraph or table cell.

def parse_markdown(md):
    """Split template.md into items, in order.

    Each item is a dict: kind ("p", "bullet" or "cell"), raw (its markdown
    text, without heading or bullet markers), and for cells their table,
    row and column. Blank lines, rules and table separator rows are skipped.
    """
    items, table, row = [], -1, 0
    in_table = False
    for line in md.split("\n"):
        s = line.rstrip()
        if s.startswith("|"):
            if not in_table:
                table, row, in_table = table + 1, 0, True
            if re.match(r"^\|\s*-{3}", s):
                continue
            cells = [c.strip() for c in s.strip().strip("|").split("|")]
            for col, c in enumerate(cells):
                items.append({"kind": "cell", "raw": c, "table": table, "row": row, "col": col})
            row += 1
            continue
        in_table = False
        if not s.strip() or s.strip() == "---":
            continue
        m = re.match(r"^(\s*)- (.*)$", s)
        if m:
            items.append({"kind": "bullet", "raw": m.group(2), "depth": len(m.group(1)) // 2})
            continue
        items.append({"kind": "p", "raw": re.sub(r"^#{1,6}\s+", "", s)})
    return items


def split_label(text):
    m = LABEL.match(text)
    return (m.group(1), text[m.end():]) if m else ("", text)


def parse_inline(md):
    """Markdown text -> list of (char, bold, italic) and the links in it.

    Understands what convert_docx.py writes: **bold**, *italic*, ***both***,
    [text](url) links, <mark> highlights (dropped) and <br> line breaks.
    """
    md = re.sub(r"</?mark>", "", md)
    links = re.findall(r"\[([^\[\]]+)\]\(([^)\s]+)\)", md)
    md = re.sub(r"\[([^\[\]]+)\]\(([^)\s]+)\)", r"\1", md)
    md = re.sub(r"<br\s*/?>", "\n", md)
    # Asterisk runs that open or close emphasis. One that has no partner (the
    # Cookie Notice's "[and keystrokes/key touches]*") is a literal asterisk.
    literal = set()
    while True:
        runs = [(m.start(), len(m.group())) for m in re.finditer(r"\*+", md) if m.start() not in literal]
        stack, pairs = [], set()
        for pos, n in runs:
            before = md[pos - 1] if pos else " "
            after = md[pos + n] if pos + n < len(md) else " "
            can_close = not before.isspace()
            can_open = not after.isspace()
            match = next((k for k in range(len(stack) - 1, -1, -1) if stack[k][1] == n), None) if can_close else None
            if match is not None:
                pairs.update({stack[match][0], pos})
                del stack[match:]
            elif can_open:
                stack.append((pos, n))
        unmatched = {pos for pos, _ in runs if pos not in pairs}
        if not unmatched:
            break
        literal |= unmatched
    out, bold, italic, k = [], False, False, 0
    while k < len(md):
        if md[k] == "*" and k not in literal and (k == 0 or md[k - 1] != "*" or k - 1 in literal):
            n = len(md[k:]) - len(md[k:].lstrip("*"))
            if n >= 3:
                bold, italic = not bold, not italic
            elif n == 2:
                bold = not bold
            else:
                italic = not italic
            k += n
            continue
        if md[k] == "*" and k in literal:
            n = len(md[k:]) - len(md[k:].lstrip("*"))
            out.extend((md[k], bold, italic) for _ in range(n))
            k += n
            continue
        out.append((md[k], bold, italic))
        k += 1
    return out, links


def key(text):
    return re.sub(r"[^a-z0-9]", "", text.lower())


# --------------------------------------------------------------------------
# Reading the Word file: each paragraph's runs and the text they show.

def text_runs(elem):
    """The <w:r> elements whose text a paragraph shows, in order, as
    convert_docx.py reads them (hyperlinks, accepted insertions and content
    controls included; deleted text and field codes left out)."""
    field = None
    for child in elem.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag in cv._SKIP:
            continue
        if tag == "r":
            fld = child.find(qn("w:fldChar"))
            if fld is not None:
                kind = fld.get(qn("w:fldCharType"))
                field = "instr" if kind == "begin" else ("result" if kind == "separate" and field else None if kind == "end" else field)
                continue
            if child.find(qn("w:instrText")) is not None and field == "instr":
                continue
            if field == "instr":
                continue
            yield child
        elif tag == "hyperlink" or tag in cv._PASS_THROUGH:
            yield from text_runs(child)


class Para:
    """A Word paragraph's characters, mapped to the plain text template.md shows."""

    def __init__(self, p, parent):
        self.p = p
        self.para = Paragraph(p, parent)
        self.runs = list(text_runs(p))
        # chars: [run index, stored character, plain text it shows as]
        self.chars = []
        for k, r in enumerate(self.runs):
            run = Run(r, self.para)
            caps = cv._run_flag(run, "all_caps", ("caps", "smallCaps"))
            for ch in run.text:
                if ch in ZERO_WIDTH:
                    continue
                shown = ch.upper() if caps else ch
                self.chars.append([k, ch, NORMALIZE.get(shown, shown)])
        self.flags = [(bool(cv._run_flag(Run(r, self.para), "bold")), bool(cv._run_flag(Run(r, self.para), "italic"))) for r in self.runs]
        # Characters template.md leaves out: leading and trailing space, and
        # spaces or tabs next to a line break.
        n = len(self.chars)
        hidden = [False] * n
        k = 0
        while k < n and self.chars[k][2] in " \t\n":
            hidden[k] = True
            k += 1
        k = n - 1
        while k >= 0 and self.chars[k][2] in " \t\n":
            hidden[k] = True
            k -= 1
        for k, c in enumerate(self.chars):
            if c[2] == "\n":
                j = k - 1
                while j >= 0 and self.chars[j][2] in " \t":
                    hidden[j] = True
                    j -= 1
                j = k + 1
                while j < n and self.chars[j][2] in " \t":
                    hidden[j] = True
                    j += 1
        self.hidden = hidden

    @property
    def plain(self):
        return "".join(c[2] for c, h in zip(self.chars, self.hidden) if not h)

    def editable(self):
        for r in self.runs:
            for child in r.iterchildren():
                if child.tag.split("}")[-1] not in TEXT_CHILDREN:
                    raise CannotApply(f'"{self.plain[:60]}" contains something other than text ({child.tag.split("}")[-1]})')


def word_units(doc):
    """The Word file's paragraphs and table cells, in the order template.md
    shows them. Each unit: kind ("p" or "cell"), its Para objects, and a
    matching key."""
    units = []

    def blocks(parent):
        for el in parent.iterchildren():
            t = el.tag.split("}")[-1]
            if t in ("sdt", "sdtContent", "customXml"):
                yield from blocks(el)
            else:
                yield el

    for block in blocks(doc.element.body):
        tag = block.tag.split("}")[-1]
        if tag == "p":
            para = Paragraph(block, doc._body)
            if para.style is not None and para.style.name.lower().startswith("toc"):
                continue
            pa = Para(block, doc._body)
            if pa.plain.strip():
                units.append({"kind": "p", "paras": [pa], "key": key(pa.plain)})
        elif tag == "tbl":
            table = Table(block, doc._body)
            rendered = cv.table_to_markdown(table)
            signature = rendered and not rendered.lstrip().startswith("|")
            for tr in block.iter(qn("w:tr")):
                for tc in tr.iter(qn("w:tc")):
                    if tc.getparent() is not tr and tc.getparent().tag != qn("w:sdtContent"):
                        continue
                    cell = _Cell(tc, table)
                    paras = [Para(p._p, cell) for p in cell.paragraphs]
                    paras = [pa for pa in paras if pa.plain.strip()]
                    if not paras:
                        continue
                    if signature:
                        for pa in paras:
                            units.append({"kind": "sig", "paras": [pa], "key": key(pa.plain)})
                    else:
                        units.append({"kind": "cell", "paras": paras, "key": key(" ".join(pa.plain for pa in paras))})
    return units


def item_key(item):
    raw = item["raw"]
    if item["kind"] == "cell":
        parts = [re.sub(r"^\u2022\s+", "", split_label(x.strip())[1]) for x in re.split(r"<br\s*/?>", raw)]
        return key(" ".join("".join(c for c, _, _ in parse_inline(x)[0]) for x in parts))
    return key("".join(c for c, _, _ in parse_inline(split_label(raw)[1])[0]))


def match_items(units, items):
    """Pair each template.md item with the Word unit it came from."""
    a = [u["key"] for u in units]
    b = [item_key(it) for it in items]
    pairs = {}
    sm = difflib.SequenceMatcher(None, a, b, autojunk=False)
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal" or (op == "replace" and i2 - i1 == j2 - j1):
            for i, j in zip(range(i1, i2), range(j1, j2)):
                pairs[j] = i
    return pairs


# --------------------------------------------------------------------------
# Writing runs.

class Writer:
    def __init__(self, redline):
        self.redline = redline
        self.next_id = 9000
        self.date = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        self.curly = True

    def mark(self, tag):
        el = OxmlElement(tag)
        el.set(qn("w:id"), str(self.next_id))
        el.set(qn("w:author"), AUTHOR)
        el.set(qn("w:date"), self.date)
        self.next_id += 1
        return el

    def run(self, rpr, text, bold=None, italic=None, deleted=False, track_format=False):
        r = OxmlElement("w:r")
        if rpr is not None:
            r.append(copy.deepcopy(rpr))
        if bold is not None or italic is not None:
            pr = r.find(qn("w:rPr"))
            if pr is None:
                pr = OxmlElement("w:rPr")
                r.insert(0, pr)
            for tag, val in (("w:b", bold), ("w:bCs", bold), ("w:i", italic), ("w:iCs", italic)):
                if val is None:
                    continue
                for old in pr.findall(qn(tag)):
                    pr.remove(old)
                el = OxmlElement(tag)
                if not val:
                    el.set(qn("w:val"), "0")
                # w:b and w:i belong near the start of rPr (after fonts).
                anchor = None
                for name in ("w:rStyle", "w:rFonts"):
                    found = pr.find(qn(name))
                    if found is not None:
                        anchor = found
                if anchor is not None:
                    anchor.addnext(el)
                else:
                    pr.insert(0, el)
            if self.redline and track_format:
                # Show the bold/italic change as a tracked formatting change.
                change = self.mark("w:rPrChange")
                before = OxmlElement("w:rPr")
                for child in (rpr if rpr is not None else []):
                    if child.tag != qn("w:rPrChange"):
                        before.append(copy.deepcopy(child))
                change.append(before)
                pr.append(change)
        buf = ""
        for ch in text + "\0":
            if ch in "\t\n\0":
                if buf:
                    t = OxmlElement("w:delText" if deleted else "w:t")
                    t.set(qn("xml:space"), "preserve")
                    t.text = buf
                    r.append(t)
                    buf = ""
                if ch == "\t":
                    r.append(OxmlElement("w:tab"))
                elif ch == "\n":
                    r.append(OxmlElement("w:br"))
            else:
                buf += ch
        if self.redline and deleted:
            w = self.mark("w:del")
            w.append(r)
            return w
        return r

    def inserted(self, el):
        if not self.redline:
            return el
        w = self.mark("w:ins")
        w.append(el)
        return w

    def typed(self, text, before):
        """Text typed in the markdown, in the Word file's typography."""
        text = text.replace("--", "\u2014")
        if not self.curly:
            return text
        out = []
        for k, ch in enumerate(text):
            prev = (before + text[:k])[-1:] or " "
            if ch == '"':
                out.append("\u201c" if prev in " \t\n([\u2014" else "\u201d")
            elif ch == "'":
                out.append("\u2018" if prev in " \t\n([\u2014\"\u201c" else "\u2019")
            else:
                out.append(ch)
        return "".join(out)


def rpr_of(r):
    return r.find(qn("w:rPr"))


def edit_paragraph(pa, new_md, old_md, w):
    """Change a Word paragraph so it reads like ``new_md``."""
    old_chars, _ = parse_inline(old_md)
    new_chars, new_links = parse_inline(new_md)
    _, old_links = parse_inline(old_md)
    if sorted(new_links) != sorted(old_links):
        raise CannotApply(f'adding or changing a link ("{pa.plain[:50]}"): make it in Word')
    old_plain = "".join(c for c, _, _ in old_chars)
    if old_plain != pa.plain:
        raise CannotApply(f'"{old_plain[:50]}" doesn\'t match its Word paragraph')
    pa.editable()
    new_plain = "".join(c for c, _, _ in new_chars)
    if new_plain == old_plain and [x[1:] for x in new_chars] == [x[1:] for x in old_chars]:
        return False

    # Word-level diff, so a redline shows whole words changing.
    tok = lambda s: re.findall(r"\w+|\s+|[^\w\s]", s)
    a, b = tok(old_plain), tok(new_plain)
    keep_plain = [False] * len(old_plain)      # plain chars kept as they are
    inserts = {}                               # plain index -> [(char, bold, italic)] inserted before it
    pos_a = [0]
    for t in a:
        pos_a.append(pos_a[-1] + len(t))
    pos_b = [0]
    for t in b:
        pos_b.append(pos_b[-1] + len(t))
    old_fmt = [(x[1], x[2]) for x in old_chars]
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if op == "equal":
            for off in range(pos_a[i2] - pos_a[i1]):
                keep_plain[pos_a[i1] + off] = (pos_b[j1] + off)
        if op in ("insert", "replace"):
            inserts.setdefault(pos_a[i1] if op == "insert" else pos_a[i2], []).extend(new_chars[pos_b[j1]:pos_b[j2]])
    # Work in stored characters. An em dash shows as "--" in template.md, so
    # one stored character can stand for two plain ones; it is kept only if
    # both are.
    ops = []   # (kind, run index, character, bold override, italic override)
    plain_idx = 0
    char_plain = []
    for ci, c in enumerate(pa.chars):
        if pa.hidden[ci]:
            char_plain.append([])
        else:
            char_plain.append(list(range(plain_idx, plain_idx + len(c[2]))))
            plain_idx += len(c[2])

    def flags_override(run_k, want, was):
        """Bold/italic to set on kept or new text: only where the markdown
        changed them, so formatting the markdown can't show is left alone."""
        rb, ri = pa.flags[run_k]
        b_ = want[0] if (was is None or want[0] != was[0]) and want[0] != rb else None
        i_ = want[1] if (was is None or want[1] != was[1]) and want[1] != ri else None
        return b_, i_

    last_run = 0

    def emit_inserts(pi, run_k):
        for ch, bo, it in inserts.pop(pi, []):
            ops.append(("ins", run_k, ch, bo, it))

    for ci, c in enumerate(pa.chars):
        run_k, stored, shown = c
        pis = char_plain[ci]
        if pis and pis[0] in inserts:
            # Text inserted at a run boundary goes with the run that is not a
            # link, so new words don't become part of a hyperlink.
            k = run_k
            if ops and ops[-1][1] != run_k and pa.runs[run_k].getparent().tag == qn("w:hyperlink"):
                k = ops[-1][1]
            emit_inserts(pis[0], k)
        if not pis:
            ops.append(("keep", run_k, stored, None, None))
        elif all(keep_plain[p] is not False for p in pis):
            nb = keep_plain[pis[0]]
            want = new_chars[nb][1:] if nb is not False and nb < len(new_chars) else None
            was = old_fmt[pis[0]]
            if want is not None and shown.strip():
                bo, it = flags_override(run_k, want, was)
            else:
                bo = it = None
            ops.append(("keep", run_k, stored, bo, it))
        else:
            ops.append(("del", run_k, stored, None, None))
        last_run = run_k
    if len(old_plain) in inserts:
        emit_inserts(len(old_plain), last_run)

    # Bold and italic for inserted text, then the document's typography.
    built = []
    for kind, run_k, ch, bo, it in ops:
        if kind == "ins":
            if ch.strip():
                bo, it = flags_override(run_k, (bo, it), None)
            else:
                bo = it = None
        built.append([kind, run_k, ch, bo, it])
    # Typography for inserted stretches.
    k = 0
    while k < len(built):
        if built[k][0] == "ins":
            j = k
            while j < len(built) and built[j][0] == "ins":
                j += 1
            before = "".join(x[2] for x in built[:k] if x[0] != "del")[-2:]
            s = w.typed("".join(x[2] for x in built[k:j]), before)
            # typed() turns "--" into one dash: rebuild the stretch.
            seg = []
            src = built[k:j]
            si = 0
            for ch in s:
                base = src[min(si, len(src) - 1)]
                seg.append([base[0], base[1], ch, base[3], base[4]])
                si += 2 if ch == "\u2014" else 1
            built[k:j] = seg
            k += len(seg)
        else:
            k += 1

    # Group and write: each original run is replaced, in place, by the runs
    # made from its characters.
    by_run = {}
    for kind, run_k, ch, bo, it in built:
        lst = by_run.setdefault(run_k, [])
        if lst and lst[-1][0] == kind and lst[-1][2] == bo and lst[-1][3] == it:
            lst[-1][1] += ch
        else:
            lst.append([kind, ch, bo, it])
    for run_k, r in enumerate(pa.runs):
        parent = r.getparent()
        for kind, text, bo, it in by_run.get(run_k, []):
            if kind == "del":
                if w.redline:
                    r.addprevious(w.run(rpr_of(r), text, deleted=True))
                continue
            new = w.run(rpr_of(r), text, bo, it, track_format=(kind == "keep"))
            r.addprevious(w.inserted(new) if kind == "ins" else new)
        parent.remove(r)
    return True


def new_paragraph(after, template, item, w, strip_label):
    """Add a paragraph after ``after`` laid out like ``template``."""
    raw = item["raw"]
    if strip_label:
        raw = split_label(raw)[1]
    chars, links = parse_inline(raw)
    if links:
        raise CannotApply("a new paragraph with a link: make it in Word")
    p = OxmlElement("w:p")
    ppr = template.p.find(qn("w:pPr"))
    if ppr is not None:
        p.append(copy.deepcopy(ppr))
    base = template.runs[0] if template.runs else None
    rpr = copy.deepcopy(rpr_of(base)) if base is not None and rpr_of(base) is not None else None
    if rpr is not None:
        for tag in ("w:b", "w:bCs", "w:i", "w:iCs", "w:caps", "w:smallCaps"):
            for el in rpr.findall(qn(tag)):
                rpr.remove(el)
    # Effective formatting without explicit settings: the paragraph style's.
    style = Paragraph(template.p, template.para._parent).style
    sb, si = bool(cv._style_flag(style, "bold")), bool(cv._style_flag(style, "italic"))
    text = w.typed("".join(c for c, _, _ in chars), "")
    groups = []
    ci = 0
    for ch in text:
        src = chars[min(ci, len(chars) - 1)]
        ci += 2 if ch == "\u2014" else 1
        fb, fi = src[1], src[2]
        if groups and groups[-1][1] == fb and groups[-1][2] == fi:
            groups[-1][0] += ch
        else:
            groups.append([ch, fb, fi])
    for t, fb, fi in groups:
        p.append(w.inserted(w.run(rpr, t, fb if fb != sb else None, fi if fi != si else None)))
    if w.redline:
        pp = p.find(qn("w:pPr"))
        if pp is None:
            pp = OxmlElement("w:pPr")
            p.insert(0, pp)
        mark_rpr = pp.find(qn("w:rPr"))
        if mark_rpr is None:
            mark_rpr = OxmlElement("w:rPr")
            pp.append(mark_rpr)
        mark_rpr.append(w.mark("w:ins"))
    after.addnext(p)
    return p


def delete_paragraph(pa, w):
    if not w.redline:
        pa.p.getparent().remove(pa.p)
        return
    for r in pa.runs:
        for t in r.findall(qn("w:t")):
            t.tag = qn("w:delText")
        d = w.mark("w:del")
        r.addprevious(d)
        d.append(r)
    pp = pa.p.find(qn("w:pPr"))
    if pp is None:
        pp = OxmlElement("w:pPr")
        pa.p.insert(0, pp)
    mark_rpr = pp.find(qn("w:rPr"))
    if mark_rpr is None:
        mark_rpr = OxmlElement("w:rPr")
        pp.append(mark_rpr)
    mark_rpr.append(w.mark("w:del"))


# --------------------------------------------------------------------------

def label_kind(label):
    l = label.strip("().")
    if re.fullmatch(r"\d+(\.\d+)*", l):
        return ("num", l.count("."))
    if re.fullmatch(r"[ivx]+", l) and l not in ("i", "v", "x"):
        return ("roman", 0)
    if re.fullmatch(r"[a-z]+", l):
        return ("lower", 0)
    if re.fullmatch(r"[A-Z]+", l):
        return ("upper", 0)
    return ("other", 0)


def apply(docx_path, new_md, out_path, redline_path=None):
    """Apply template.md text ``new_md`` to the Word file. Returns a list of
    notes; raises CannotApply if it can't be done safely."""
    old_md = cv.convert(str(docx_path))
    if old_md.strip() == new_md.strip():
        return None
    notes = []
    for redline in ([False, True] if redline_path else [False]):
        doc = Document(str(docx_path))
        w = Writer(redline)
        w.curly = bool(re.search("[\u2018\u2019\u201c\u201d]", "".join(t.text or "" for t in doc.element.body.iter(qn("w:t")))))
        # Labels Word shows, as convert_docx.py works them out.
        cv.LABELS.clear()
        with zipfile.ZipFile(str(docx_path)) as z:
            numbering = Numbering(z)
        for p in doc.element.body.iter(qn("w:p")):
            cv.LABELS[p] = numbering.label(p)
        units = word_units(doc)
        old_items, new_items = parse_markdown(old_md), parse_markdown(new_md)
        pairs = match_items(units, old_items)
        # Every old item must have its Word unit, or we can't place changes.
        unit_of = lambda j: units[pairs[j]] if j in pairs else None
        # Each Word bullet's depth as template.md shows it.
        depth_of = {id(units[i]["paras"][0]): old_items[j].get("depth") for j, i in pairs.items()
                    if old_items[j]["kind"] == "bullet"}

        def auto_label(pa):
            label, _, is_bullet = cv.LABELS.get(pa.p, ("", None, False))
            return label, is_bullet

        # Compare lines with their numbers left out: Word decides numbers, so
        # "10.5 X" becoming "10.6 X" (after a new 10.5) is the same paragraph.
        unnumbered = lambda it: it["raw"] if it["kind"] == "cell" else split_label(it["raw"])[1]
        sm = difflib.SequenceMatcher(None, [unnumbered(x) for x in old_items], [unnumbered(x) for x in new_items], autojunk=False)
        last_para = None      # last Word paragraph seen, for placing insertions
        changed = 0
        ops = sm.get_opcodes()
        for op, i1, i2, j1, j2 in ops:
            if op == "equal":
                for j in range(i1, i2):
                    u = unit_of(j)
                    if u:
                        last_para = u["paras"][-1]
                continue
            # Pair changed lines one to one (by position when the counts
            # match, else by similarity); the rest are added or deleted lines.
            # Lines are tracked by position: identical lines (such as the
            # repeated "[Insert]" cells of a table) must not be confused.
            pairs_here = []   # (old index or None, new index or None)
            if op == "replace" and i2 - i1 == j2 - j1:
                pairs_here = list(zip(range(i1, i2), range(j1, j2)))
            elif op == "replace":
                matched = []
                used_b = set()
                for a_ in range(i1, i2):
                    best, score = None, 0.5
                    for b_ in range(j1, j2):
                        ka, kb = old_items[a_]["kind"], new_items[b_]["kind"]
                        if b_ in used_b or (ka != kb and not {ka, kb} <= {"p", "bullet"}):
                            continue
                        sc = difflib.SequenceMatcher(None, old_items[a_]["raw"], new_items[b_]["raw"]).ratio()
                        if sc > score:
                            best, score = b_, sc
                    if best is not None and (not matched or best > matched[-1][1]):
                        matched.append((a_, best))
                        used_b.add(best)
                paired_a = {a_ for a_, _ in matched}
                pairs_here = list(matched)
                pairs_here += [(a_, None) for a_ in range(i1, i2) if a_ not in paired_a]
                pairs_here += [(None, b_) for b_ in range(j1, j2) if b_ not in used_b]

                # In the order of the new text; a deleted line goes just before
                # the next line that is kept.
                def order(pr):
                    a_, b_ = pr
                    if b_ is not None:
                        return (b_, 1)
                    later = [bb for aa, bb in matched if aa > a_]
                    return (min(later) if later else j2, 0)
                pairs_here.sort(key=order)
            elif op == "delete":
                pairs_here = [(a_, None) for a_ in range(i1, i2)]
            else:
                pairs_here = [(None, b_) for b_ in range(j1, j2)]

            for ia, ib in pairs_here:
                old = old_items[ia] if ia is not None else None
                new = new_items[ib] if ib is not None else None
                if old is not None:
                    u = unit_of(ia)
                    if u is None:
                        raise CannotApply(f'can\'t find "{old["raw"][:60]}" in the Word file')
                if old is not None and new is not None:
                    if old["kind"] == "cell" or new["kind"] == "cell":
                        if old["kind"] != new["kind"] or (old["table"], old["row"], old["col"]) != (new["table"], new["row"], new["col"]):
                            raise CannotApply("a change to a table's rows or columns: make it in Word")
                        oparts = re.split(r"<br\s*/?>", old["raw"])
                        nparts = re.split(r"<br\s*/?>", new["raw"])
                        lines = [l for pa in u["paras"] for l in pa.plain.split("\n")]
                        if len(oparts) != len(nparts) or len(oparts) != len(lines):
                            raise CannotApply(f'adding or removing a line in the table cell "{old["raw"][:50]}": make it in Word')
                        k = 0
                        for pa in u["paras"]:
                            n = pa.plain.count("\n") + 1
                            label, is_bullet = auto_label(pa)

                            def clean(part):
                                part = part.strip()
                                if is_bullet:
                                    part = re.sub(r"^\u2022\s+", "", part)
                                elif label:
                                    part = split_label(part)[1] if split_label(part)[0] else part
                                return part
                            o = "<br>".join(clean(x) for x in oparts[k:k + n])
                            nn = "<br>".join(clean(x) for x in nparts[k:k + n])
                            if o != nn and edit_paragraph(pa, nn, o, w):
                                changed += 1
                            k += n
                        last_para = u["paras"][-1]
                        continue
                    pa = u["paras"][0]
                    label, is_bullet = auto_label(pa)
                    o, nn = old["raw"], new["raw"]
                    if label and not is_bullet:
                        o, nn = split_label(o)[1], split_label(nn)[1]
                    if new["kind"] != old["kind"]:
                        raise CannotApply(f'turning "{pa.plain[:50]}" into or out of a bullet: make it in Word')
                    if edit_paragraph(pa, nn, o, w):
                        changed += 1
                    last_para = pa
                elif old is not None:
                    if u["kind"] == "cell" or old["kind"] == "cell":
                        raise CannotApply("deleting a table cell: make it in Word")
                    delete_paragraph(u["paras"][0], w)
                    changed += 1
                else:
                    if new["kind"] == "cell":
                        raise CannotApply("adding a table row or column: make it in Word")
                    if last_para is None:
                        raise CannotApply("adding text before the start of the document: make it in Word")
                    # Pick a paragraph to copy the layout from.
                    label = split_label(new["raw"])[0] if new["kind"] == "p" else ""
                    template, strip = None, False
                    seq = [pa for uu in units for pa in uu["paras"] if uu["kind"] == "p"]
                    try:
                        at = seq.index(last_para)
                    except ValueError:
                        raise CannotApply("adding a paragraph next to a table: make it in Word")
                    window = seq[max(0, at - 40):at + 1][::-1] + seq[at + 1:at + 20]
                    for pa in window:
                        l, is_b = auto_label(pa)
                        if new["kind"] == "bullet":
                            if is_b and depth_of.get(id(pa)) == new["depth"]:
                                template = pa
                                break
                        elif label:
                            lk = label_kind(label)
                            if l and not is_b and label_kind(l)[0] == lk[0] and label_kind(l)[1] == lk[1]:
                                template, strip = pa, True
                                break
                            if not l and split_label(pa.plain)[0] and label_kind(split_label(pa.plain)[0]) == lk:
                                template = pa
                                break
                        else:
                            if not l and not split_label(pa.plain)[0]:
                                template = pa
                                break
                    if template is None and new["kind"] == "bullet":
                        template = next((pa for pa in window if auto_label(pa)[1]), None)
                    if template is None:
                        template = last_para
                    p = new_paragraph(last_para.p, template, new, w, strip)
                    last_para = Para(p, template.para._parent)
                    changed += 1
        doc.save(str(redline_path if redline else out_path))
    # The result must read exactly like the suggestion, numbers aside.
    result = cv.convert(str(out_path))
    strip_nums = lambda md: [split_label(re.sub(r"^\s*(?:- |#+\s+)", "", l))[1] for l in md.split("\n") if l.strip()]
    if strip_nums(result) != strip_nums(new_md):
        diff = [l for l in difflib.unified_diff(strip_nums(new_md), strip_nums(result), "suggested", "Word result", lineterm="", n=0)][2:8]
        raise CannotApply("the Word file came out different from the suggestion:\n      " + "\n      ".join(diff))
    # Numbers typed in the suggestion that Word doesn't use.
    lines = lambda md: [re.sub(r"^\s*(?:- |#+\s+)", "", l) for l in md.split("\n") if l.strip()]
    for typed, word in zip(lines(new_md), lines(result)):
        t, w_ = split_label(typed)[0], split_label(word)[0]
        if t != w_:
            notes.append(f'"{split_label(word)[1][:40]}..." is numbered {w_ or "without a number"} by Word, not {t or "without a number"} as typed')
    return notes


def changed_since(root, base, path):
    r = subprocess.run(["git", "diff", "--quiet", base, "--", str(path.relative_to(root))], cwd=root)
    return r.returncode == 1


def main():
    root = Path(__file__).resolve().parent.parent
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("templates", nargs="*", help="template folder names (default: all)")
    parser.add_argument("--base", help="git ref: leave alone any template whose Word file changed since it")
    parser.add_argument("--redline-dir", help="also write each changed Word file with tracked changes here")
    parser.add_argument("--check", action="store_true", help="report only; change no files")
    args = parser.parse_args()

    slugs = {v: k for k, v in cv.TEMPLATE_MAP.items()}
    wanted = args.templates or list(slugs)
    failed = 0
    for slug in wanted:
        if slug not in slugs:
            print(f"unknown template: {slug}", file=sys.stderr)
            failed += 1
            continue
        docx = root / "docx-originals" / f"{slugs[slug]}.docx"
        md_path = root / "templates" / slug / "template.md"
        new_md = md_path.read_text(encoding="utf-8")
        if args.base and changed_since(root, args.base, docx):
            print(f"skip  {slug}: its Word file changed, so template.md must come from it (convert_docx.py {slug})")
            continue
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / docx.name
            red = Path(args.redline_dir) / f"{slug} (suggested changes).docx" if args.redline_dir else None
            if red:
                red.parent.mkdir(parents=True, exist_ok=True)
            try:
                notes = apply(docx, new_md, out, red)
            except CannotApply as e:
                print(f"FAIL  {slug}: {e}")
                failed += 1
                continue
            if notes is None:
                continue
            for n in notes:
                print(f"      note: {n}")
            if args.check:
                print(f"OK    {slug}: the suggestion can be applied to the Word file")
                continue
            docx.write_bytes(out.read_bytes())
            md_path.write_text(cv.convert(str(docx)) + "\n", encoding="utf-8")
            print(f"done  {slug}: suggestion applied to {docx.relative_to(root)}; template.md regenerated"
                  + (f"; redline: {red}" if red else ""))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())

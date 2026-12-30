"""
Work out the number or bullet Word shows in front of each paragraph.

Word does not store "1.", "(a)" or "ii." in the text of a numbered paragraph.
It stores a reference to a list definition (numbering.xml) and draws the label
when it displays the page. A converter that reads only the text loses every
number, and a converter that counts list items itself ("1, 2, 3") gets
lettered, roman, multi-level ("4.2") and restarted lists wrong.

This module follows the same rules Word does:

- The list a paragraph belongs to comes from its own properties, or from its
  paragraph style, or from a style that style is based on.
- A list level can name a paragraph style; a paragraph in that style is at
  that level even when nothing on the paragraph says so.
- numId 0 switches inherited numbering off.
- Lists that share a definition (abstractNum) continue each other's count,
  unless a list overrides the start number for a level.
- Starting a level resets the deeper levels below it.
- A level's text ("%1.%2", "(%2)") is filled in with each level's counter in
  that level's format (decimal, lowerLetter, upperRoman, ...). "Legal"
  numbering (isLgl) shows every level as a decimal number.

Usage:
    from word_numbering import Numbering
    numbering = Numbering(docx_zip)        # a zipfile.ZipFile of the .docx
    for p in paragraphs_in_document_order:
        label, level, is_bullet = numbering.label(p)   # lxml <w:p> element

Call label() once for every paragraph, in document order (body paragraphs and
table-cell paragraphs as Word reads them): the counters advance as it goes.
"""

import re
from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _val(el, name="val"):
    return None if el is None else el.get(W + name)


def _roman(n):
    out = ""
    for value, numeral in ((1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"),
                           (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
        while n >= value:
            out += numeral
            n -= value
    return out


def _letters(n):
    # Word repeats the letter after z: a..z, aa..zz, aaa..
    return chr(96 + (n - 1) % 26 + 1) * ((n - 1) // 26 + 1)


def format_number(n, fmt):
    if fmt in ("lowerLetter",):
        return _letters(n)
    if fmt in ("upperLetter",):
        return _letters(n).upper()
    if fmt == "lowerRoman":
        return _roman(n)
    if fmt == "upperRoman":
        return _roman(n).upper()
    if fmt == "decimalZero":
        return f"{n:02d}"
    if fmt in ("none", "bullet"):
        return ""
    return str(n)  # decimal and anything exotic


class _Level:
    def __init__(self, el):
        self.ilvl = int(el.get(W + "ilvl"))
        self.fmt = _val(el.find(W + "numFmt")) or "decimal"
        text = el.find(W + "lvlText")
        self.text = _val(text) if text is not None else f"%{self.ilvl + 1}."
        self.start = int(_val(el.find(W + "start")) or 1)
        self.style = _val(el.find(W + "pStyle"))
        self.legal = el.find(W + "isLgl") is not None and _val(el.find(W + "isLgl")) not in ("0", "false")
        restart = el.find(W + "lvlRestart")
        # lvlRestart n: restart after a level shallower than n (1-based) is used.
        # 0 means never restart. Default: restart after any shallower level.
        self.restart = None if restart is None else int(_val(restart))


class Numbering:
    def __init__(self, docx_zip):
        names = docx_zip.namelist()
        self.abstract = {}      # abstractNumId -> {ilvl: _Level}
        self.num_abstract = {}  # numId -> abstractNumId
        self.overrides = {}     # numId -> {ilvl: (start or None, _Level or None)}
        self.style_level = {}   # (abstractNumId, styleId) -> ilvl
        if "word/numbering.xml" in names:
            root = etree.fromstring(docx_zip.read("word/numbering.xml"))
            for a in root.findall(W + "abstractNum"):
                aid = a.get(W + "abstractNumId")
                levels = {}
                for lvl in a.findall(W + "lvl"):
                    level = _Level(lvl)
                    levels[level.ilvl] = level
                    if level.style:
                        self.style_level[(aid, level.style)] = level.ilvl
                self.abstract[aid] = levels
                link = _val(a.find(W + "numStyleLink"))
                if link:
                    self.abstract[aid] = ("link", link)
            for n in root.findall(W + "num"):
                nid = n.get(W + "numId")
                self.num_abstract[nid] = _val(n.find(W + "abstractNumId"))
                ov = {}
                for o in n.findall(W + "lvlOverride"):
                    il = int(o.get(W + "ilvl"))
                    so = o.find(W + "startOverride")
                    lv = o.find(W + "lvl")
                    ov[il] = (int(_val(so)) if so is not None else None, _Level(lv) if lv is not None else None)
                if ov:
                    self.overrides[nid] = ov
        # Styles: numbering and basedOn chain.
        self.style_num = {}    # styleId -> (numId or None, ilvl or None)
        self.based_on = {}
        if "word/styles.xml" in names:
            styles = etree.fromstring(docx_zip.read("word/styles.xml"))
            for s in styles.findall(W + "style"):
                sid = s.get(W + "styleId")
                b = s.find(W + "basedOn")
                if b is not None:
                    self.based_on[sid] = _val(b)
                np_ = s.find(f"{W}pPr/{W}numPr")
                if np_ is not None:
                    self.style_num[sid] = (_val(np_.find(W + "numId")), _int(_val(np_.find(W + "ilvl"))))
            # numStyleLink: an abstractNum that points at a numbering style
            for aid, levels in list(self.abstract.items()):
                if isinstance(levels, tuple):
                    nid, _ = self.style_num.get(levels[1], (None, None))
                    target = self.num_abstract.get(nid)
                    self.abstract[aid] = self.abstract.get(target, {}) if target and not isinstance(self.abstract.get(target), tuple) else {}
        self.counters = {}   # abstractNumId -> {ilvl: current value}
        self.seen_nums = set()

    def _resolve(self, p):
        """(numId, ilvl) for a paragraph, or None."""
        ppr = p.find(W + "pPr")
        style = _val(ppr.find(W + "pStyle")) if ppr is not None else None
        num_id = ilvl = None
        np_ = ppr.find(W + "numPr") if ppr is not None else None
        if np_ is not None:
            num_id = _val(np_.find(W + "numId"))
            ilvl = _int(_val(np_.find(W + "ilvl")))
        # Inherit from the style chain whatever the paragraph does not set.
        s, guard = style, 0
        while s and (num_id is None or ilvl is None) and guard < 20:
            sn, si = self.style_num.get(s, (None, None))
            if num_id is None and sn is not None:
                num_id = sn
            if ilvl is None and si is not None and sn is not None:
                ilvl = si
            s = self.based_on.get(s)
            guard += 1
        if num_id is None or num_id == "0" or num_id not in self.num_abstract:
            return None
        if ilvl is None:
            aid = self.num_abstract[num_id]
            s, guard = style, 0
            while s and guard < 20:
                if (aid, s) in self.style_level:
                    ilvl = self.style_level[(aid, s)]
                    break
                s = self.based_on.get(s)
                guard += 1
        return num_id, ilvl or 0

    def list_of(self, p):
        """The list definition (abstractNum id) a paragraph belongs to, or None."""
        resolved = self._resolve(p)
        return self.num_abstract.get(resolved[0]) if resolved else None

    def _level(self, num_id, ilvl):
        ov = self.overrides.get(num_id, {}).get(ilvl)
        if ov and ov[1] is not None:
            return ov[1]
        levels = self.abstract.get(self.num_abstract[num_id], {})
        return levels.get(ilvl) if isinstance(levels, dict) else None

    def label(self, p):
        """(label text, level, is_bullet) for a <w:p>; ("", None, False) if unnumbered."""
        resolved = self._resolve(p)
        if not resolved:
            return "", None, False
        num_id, ilvl = resolved
        level = self._level(num_id, ilvl)
        if level is None:
            return "", None, False
        aid = self.num_abstract[num_id]
        counters = self.counters.setdefault(aid, {})
        # A list that overrides a start number begins again the first time it is used.
        if num_id not in self.seen_nums:
            self.seen_nums.add(num_id)
            for il, (start, _) in self.overrides.get(num_id, {}).items():
                if start is not None:
                    counters[il] = start - 1
                    for deeper in [k for k in counters if k > il]:
                        del counters[deeper]
        counters[ilvl] = counters.get(ilvl, level.start - 1) + 1
        for deeper in [k for k in counters if k > ilvl]:
            d = self._level(num_id, deeper)
            if d is None or d.restart is None or (d.restart != 0 and d.restart > ilvl):
                del counters[deeper]
        if level.fmt == "bullet":
            return "\u2022", ilvl, True
        if level.fmt == "none" and not re.search(r"%\d", level.text):
            return level.text.strip(), ilvl, False

        def fill(m):
            k = int(m.group(1)) - 1
            lv = self._level(num_id, k)
            value = counters.get(k, lv.start if lv else 1)
            fmt = "decimal" if level.legal and lv and lv.fmt != "decimalZero" else (lv.fmt if lv else "decimal")
            return format_number(value, fmt)

        return re.sub(r"%(\d)", fill, level.text).strip(), ilvl, False


def _int(v):
    return None if v is None else int(v)

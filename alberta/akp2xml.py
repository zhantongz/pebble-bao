#!/usr/bin/env python3
"""akp2xml: convert a saved Alberta King's Printer legislation page (HTML) to
Alberta Legislation XML (alberta-legislation.xsd, schema version 0.1).

Usage:
    python3 akp2xml.py INPUT.htm [-o OUTPUT.xml] [--report REPORT.txt]

Works from the Word paragraph styles King's Printer uses in its HTML
(Section, Subsection, Clause, Subclause, Paragraph, Sidenote, PartTitle,
DivisionTitle, Heading, Citation, schednumhead, ...). Anything it does not
recognise is kept as <Unclassified> and listed in the report, never dropped.

Element names follow common Canadian legislative XML, with Alberta names
for levels below subsection:
    Section > Subsection (1) > Clause (a) > Subclause (i) > Paragraph (A) > Subparagraph (I)
"""
import argparse, collections, datetime, html, re, sys
from html.parser import HTMLParser
import xml.etree.ElementTree as ET

SCHEMA_VERSION = "0.1"

# Word paragraph style -> unit level. Extend here for new styles.
UNIT_LEVELS = {"Subsection": 1, "Clause": 2, "Subclause": 3, "Paragraph": 4, "Subparagraph": 5}
UNIT_ELEMENT = {1: "Subsection", 2: "Clause", 3: "Subclause", 4: "Paragraph", 5: "Subparagraph"}
# Word style variants seen on some pages (Subsection1, SectionXSB, Clausedef...) map to
# their base style. Anything else unknown falls through to <Unclassified>.
VARIANT_RE = re.compile(r"^(Section|Subsection|Clause|Subclause|Paragraph|Subparagraph|Sidenote)(\d+|XSB|def|new|Char)$")
FORM_RE = re.compile(r"^Form\s+([A-Z]{0,3}-?\d+[\w.]*)\b\s*(.*)$")
SCHED_RE = re.compile(r"^Schedule\s+([A-Z0-9][\w.]*)\b\s*(.*)$")
FRONT = {"Chapter", "Title0", "Actname", "Consolidate"}   # read into Identification
SKIP = {"TOCTitle", "TOCContents", "TOCPartTitle", "TOCDivisionTitle", "TOCHeading",
        "TOCSchedule", "MsoHeader", "MsoFooter"}

SMALL_WORDS = {"a", "an", "and", "as", "at", "by", "for", "from", "in", "into", "of",
               "on", "or", "respecting", "the", "to", "under", "with"}
LEGIS_RE = re.compile(r"(Act|Code|Regulations?|Rules?|Order|Bylaws?)(,? \d{4})?\W*$")
DEF_RE = re.compile(r"^[“\"]([^”\"]+)[”\"]")
LABEL_RE = re.compile(r"^\(([^)\s]{1,12})\)\s*")
REPEALED_RE = re.compile(r"^repealed\b", re.I)
NOTE_RE = re.compile(r"^\(?NOTE:", re.I)
# amendment history that lost its Citation style, e.g. "AR 78/2006 s6;24/2021" or "2019 c22 s6"
HIST_RE = re.compile(r"^(AR \d+/\d{4}|RSA \d{4} c\s?[\w.-]+|SA \d{4} c\s?[\w.-]+|\d{4} c\s?[\w.-]+) s\d")


# ---------------------------------------------------------------- HTML reading
class Para:
    def __init__(self, cls, style, tag="p"):
        self.cls, self.style, self.tag, self.runs = cls, style or "", tag, []   # runs: [text, italic, bold, secnum]
        self.cells = None   # for table rows: list of cell Paras

    def text(self):
        if self.cells is not None:
            return " | ".join(c.text() for c in self.cells)
        return norm("".join(r[0] for r in self.runs))


def norm(s):
    s = s.replace("\xa0", " ").replace("\u2011", "-").replace("\u00ad", "")
    return re.sub(r"\s+", " ", s).strip()


BLOCK = {"p", "div", "li", "ul", "ol", "h1", "h2", "h3", "h4", "h5", "h6", "table", "tr",
         "td", "th", "blockquote", "pre", "dl", "dt", "dd", "center"}


class KPParser(HTMLParser):
    """Collects the document's paragraphs in order.

    <p> elements keep their Word style class. So nothing is lost on pages that are
    built differently, text that sits outside any <p> (in li, h*, td, div...) becomes
    a paragraph with an empty class, table rows become one paragraph with cells, and
    images become placeholder paragraphs. If the page has the King's Printer
    <div class="htmlDocument"> wrapper, only its content is read (not site menus).
    """
    def __init__(self, scoped):
        super().__init__(convert_charrefs=True)
        self.paras, self.cur, self.stack = [], None, []
        self.in_h2, self.h2 = False, []
        self.skip_depth = 0
        self.scoped, self.doc_depth = scoped, 0   # doc_depth > 0 while inside htmlDocument
        self.blocks = []        # open block tags
        self.row = None         # list of cell Paras while inside <tr>
        self.cell = None

    def active(self):
        return not self.skip_depth and (not self.scoped or self.doc_depth > 0)

    def flush(self):
        if self.cur is not None:
            if self.cell is not None:
                self.cell.runs += self.cur.runs + [[" ", False, False, False]]
            elif self.cur.runs and norm("".join(r[0] for r in self.cur.runs)):
                self.paras.append(self.cur)
            self.cur = None

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)
        if tag in ("script", "style", "noscript"):
            self.skip_depth += 1
            return
        if tag == "div":
            if self.doc_depth:
                self.doc_depth += 1
            elif "htmlDocument" in (a.get("class") or ""):
                self.doc_depth = 1
        if tag == "h2":
            self.in_h2 = True
        if not self.active():
            return
        if tag in BLOCK:
            self.flush()
            self.blocks.append(tag)
            if tag == "tr":
                self.row = []
            elif tag in ("td", "th") and self.row is not None:
                self.cell = Para("", None, tag)
            elif tag == "p":
                self.cur = Para((a.get("class") or "").strip('"'), a.get("style"))
                self.stack = []
        elif tag == "img":
            self.flush()
            alt = (a.get("alt") or "").strip()
            img = Para("Image", None, "img")
            img.runs = [[f"[image{': ' + alt if alt else ''}]", False, False, False]]
            if self.cell is not None:
                self.cell.runs += img.runs
            elif alt or self.doc_depth or not self.scoped:
                self.paras.append(img)
        elif tag in ("i", "em", "b", "strong", "span"):
            self.stack.append((tag, a.get("class") or ""))
        elif tag == "br" and self.cur is not None:
            self.cur.runs.append([" ", False, False, False])

    def handle_endtag(self, tag):
        if tag in ("script", "style", "noscript"):
            self.skip_depth = max(0, self.skip_depth - 1)
            return
        if tag == "h2":
            self.in_h2 = False
        was_active = self.active()
        if tag == "div" and self.doc_depth:
            self.doc_depth -= 1
        if not was_active:
            return
        if tag in BLOCK:
            self.flush()
            if tag in ("td", "th") and self.cell is not None and self.row is not None:
                self.row.append(self.cell)
                self.cell = None
            elif tag == "tr" and self.row is not None:
                if any(c.text() for c in self.row):
                    r = Para("TableRow", None, "tr")
                    r.cells = self.row
                    self.paras.append(r)
                self.row = None
            if tag in self.blocks:
                while self.blocks and self.blocks.pop() != tag:
                    pass
        elif tag in ("i", "em", "b", "strong", "span"):
            for k in range(len(self.stack) - 1, -1, -1):
                if self.stack[k][0] == tag:
                    del self.stack[k]
                    break

    def handle_data(self, data):
        if self.in_h2:
            self.h2.append(data)
        if not self.active():
            return
        if self.cur is None:
            if not data.strip():
                return
            # text outside any <p>: keep it as its own paragraph, tagged with its block
            self.cur = Para("", None, self.blocks[-1] if self.blocks else "text")
        tags = [t for t, _ in self.stack]
        secnum = any(t == "span" and c.startswith("SectionNumber") for t, c in self.stack)
        self.cur.runs.append([data, "i" in tags or "em" in tags,
                              "b" in tags or "strong" in tags, secnum])


# ------------------------------------------------------------- inline content
def strip_prefix(runs, n):
    """Drop the first n characters (of normalised text) from runs."""
    out, started = [], False
    for t, i, b, s in runs:
        t = t.replace("\xa0", " ").replace("\n", " ").replace("‑", "-")
        if not started:
            t = t.lstrip()
            if not t:
                continue
            started = True
        if n > 0:
            # collapse internal whitespace while counting, same as norm()
            t2 = re.sub(r"\s+", " ", t)
            if len(t2) <= n:
                n -= len(t2)
                started = False if n == 0 else started
                continue
            t, n = t2[n:], 0
            started = True
        out.append([t, i, b, s])
    return out


def fill_inline(el, runs, report):
    """Write runs into el as mixed content: plain text, <Emphasis>, <XRefExternal>."""
    segs = []
    for t, i, _, _ in runs:
        t = t.replace("\xa0", " ").replace("‑", "-")
        if segs and segs[-1][1] == i:
            segs[-1][0] += t
        else:
            segs.append([t, i])
    last = None
    for k, (t, ital) in enumerate(segs):
        t = re.sub(r"\s+", " ", t)
        if k == 0:
            t = t.lstrip()
        if k == len(segs) - 1:
            t = t.rstrip()
        if not t:
            continue
        if ital and t.strip():
            lead, core, trail = re.match(r"^(\s*)(.*?)(\s*)$", t, re.S).groups()
            add_text(el, last, lead)
            if LEGIS_RE.search(core):
                child = ET.SubElement(el, "XRefExternal",
                                      {"reference-type": "regulation" if re.search(r"Regulations?\W*$", core) else "act"})
            else:
                child = ET.SubElement(el, "Emphasis", {"style": "italic"})
            child.text = core
            last = child
            add_text(el, last, trail)
        else:
            add_text(el, last, t)


def add_text(el, last, t):
    if not t:
        return
    if last is None:
        el.text = (el.text or "") + t
    else:
        last.tail = (last.tail or "") + t


def mark_definition(text_el):
    """If Text starts with “term”, wrap the term in <DefinedTerm>. Returns the term or None."""
    if len(text_el) and not (text_el.text or "").strip():
        return None
    m = DEF_RE.match(text_el.text or "")
    if not m:
        return None
    rest = (text_el.text or "")[m.end():]
    if not re.match(r"^,?\s*(\(|means|includes|does not include|has|refers|in relation|for the purpose|except|,)", rest):
        return None
    term = ET.Element("DefinedTerm")
    term.text = m.group(1)
    term.tail = rest
    text_el.text = ""
    text_el.insert(0, term)
    return m.group(1)


def title_case(s):
    if s != s.upper():
        return s
    def cap(w):
        parts = w.split("-")
        return "-".join(x if (k and x in SMALL_WORDS) else x[:1].upper() + x[1:] for k, x in enumerate(parts))
    words = s.lower().split()
    return " ".join(w if (k and w in SMALL_WORDS) else cap(w) for k, w in enumerate(words))


# ------------------------------------------------------- amendment history
HIST_ITEM_RE = re.compile(
    r"^(?:(?P<rsa>RSA) (?P<rsay>\d{4})|AR (?P<ar>\d+/\d{4})|(?P<reg>\d+/\d{4})|(?P<sa>\d{4}))"
    r"(?: c\s?(?P<chap>[\w.\-]+))?"
    r"(?: Sched\.?(?: (?P<sch>[\w.]+))?)?"
    r"(?P<app> Appendix)?"
    r"(?: s\s?(?P<sec>\d[\w.]*(?:\([\w.]+\))*(?:,\s?\([\w.]+\))*))?\.?$")


def mcgill_history(item):
    """'2019 c22 s6' -> 'SA 2019, c 22, s 6'; 'RSA 2000 cH-7 Sched. 23 s1' ->
    'RSA 2000, c H-7, sch 23, s 1'; 'AR 78/2006 s6' -> 'Alta Reg 78/2006, s 6';
    '24/2021' -> 'Alta Reg 24/2021'. Returns None if the item is not recognised."""
    m = HIST_ITEM_RE.match(item.strip())
    if not m:
        return None
    g = m.groupdict()
    if g["rsa"]:
        parts = [f"RSA {g['rsay']}"]
    elif g["ar"] or g["reg"]:
        parts = [f"Alta Reg {g['ar'] or g['reg']}"]
    else:
        parts = [f"SA {g['sa']}"]
    if g["chap"]:
        parts.append(f"c {g['chap']}")
    if "Sched" in item:
        parts.append(f"sch {g['sch']}" if g["sch"] else "sch")
    if g["app"]:
        parts.append("Appendix")
    if g["sec"]:
        parts.append("s " + re.sub(r",\s?\(", ", (", g["sec"]))
    return ", ".join(parts)


# ---------------------------------------------------------------- conversion
class Converter:
    def __init__(self, paras, current_to, report):
        self.paras, self.report = paras, report
        self.current_to = current_to
        self.ids = collections.Counter()

    def uid(self, base):
        self.ids[base] += 1
        if self.ids[base] > 1:
            new = f"{base}-{self.ids[base]}"
            self.report["Duplicate ids renamed"].append(f"{base} -> {new}")
            return new
        return base

    def run(self):
        P = self.paras
        title = next((p.text() for p in P if p.cls == "Title"), "")
        chapter = next((p.text() for p in P if p.cls == "Chapter"), "")
        all_front = " ".join(p.text() for p in P[:80])
        reg = re.search(r"Alberta Regulation (\d+/\d{4})", chapter + " " + all_front, re.I)
        is_reg = bool(reg) or "REGULATION" in title.upper() and not chapter.lower().startswith("chapter")
        self.root = ET.Element("Regulation" if is_reg else "Statute", {"schemaVersion": SCHEMA_VERSION})
        ident = ET.SubElement(self.root, "Identification")
        ET.SubElement(ident, "Title").text = title
        ET.SubElement(ident, "ShortTitle").text = title_case(title)
        chap_m = re.search(r"Chapter\s+([A-Z]-[\d.]+)", chapter)
        if chap_m:
            c = ET.SubElement(ident, "Chapter")
            ET.SubElement(c, "ConsolidatedNumber").text = chap_m.group(1)
        if reg:
            ET.SubElement(ident, "RegulationNumber").text = reg.group(1)
        act = next((p.text() for p in P[:40] if p.cls == "Actname"), None)
        if act:
            ET.SubElement(ident, "EnablingAct").text = act
        cons = next((p.text() for p in P[:40] if p.cls == "Consolidate"), None)
        m = re.search(r"Consolidated up to (\S+?)\)?$", cons or "")
        if m:
            ET.SubElement(ident, "ConsolidatedUpTo").text = m.group(1)
        self.ident, self.chap, self.reg = ident, chap_m.group(1) if chap_m else None, reg.group(1) if reg else None
        if self.current_to:
            ET.SubElement(ident, "CurrentToDate").text = self.current_to

        self.body = None
        self.container = None      # Body or Schedule
        self.part = self.division = None
        self.section = None
        self.units = []            # open units, list of (level, element)
        self.pending_note = None
        self.prefix_id, self.prefix_pin = "", ""
        self.histories = []

        self.open_note = None
        self.last_para_cls = None
        self.form = None
        self.level_offset = 0
        self.form_lines = collections.Counter()
        self.variants = collections.Counter()
        # Rules (e.g. Alberta Rules of Court) are cited by rule, not section
        self.sec_word = "r" if re.search(r"\bRULES?\b", title.upper()) else "s"
        # start at the Title paragraph; if a page has none, read everything
        seen_title = not any(p.cls == "Title" for p in P)
        for p in P:
            cls = p.cls
            if cls == "Title":
                seen_title = True
                continue
            if not seen_title or cls in SKIP or cls in FRONT:
                continue
            txt = p.text()
            if not txt:
                continue
            self.dispatch(p, cls, txt)
            self.last_para_cls = cls

        for k, v in self.variants.items():
            self.report["Style variants mapped to their base style"].append(f"{k} ({v})")
        for k, v in self.form_lines.items():
            self.report["Forms (content kept as text lines and tables)"].append(f"{k}: {v} lines")
        self.add_citation()
        return self.root

    def dispatch(self, p, cls, txt):
        if self.form is not None:
            if not self.ends_form(p, cls, txt):
                return self.form_content(p, cls)
            self.form = None
        if cls == "Heading" and FORM_RE.match(txt):
            return self.h_form(p)
        vm = VARIANT_RE.match(cls)
        if vm:
            self.variants[f"{cls} -> {vm.group(1)}"] += 1
            cls = vm.group(1)
        handler = getattr(self, "h_" + cls, None)
        if cls == "TableRow":
            self.h_table_row(p)
        elif (cls in UNIT_LEVELS or cls == "Section") and HIST_RE.match(txt):
            self.report["Amendment history found in a body paragraph (treated as history)"].append(txt[:70])
            self.h_Citation(p)
        elif self.open_note is not None or NOTE_RE.match(txt):
            self.h_note(p)
        elif cls != "Section" and cls in UNIT_LEVELS and self.section_number(p):
            self.report["Paragraphs styled as a lower level but numbered as a section"].append(
                f"[{cls}] {txt[:70]}")
            self.h_Section(p)
        elif cls in UNIT_LEVELS:
            self.h_unit(p, UNIT_LEVELS[cls])
        elif cls.startswith("Sidenote"):
            self.pending_note = p
        elif handler:
            handler(p)
        else:
            self.unclassified(p)

    # -- containers
    def ensure_body(self):
        if self.body is None:
            self.body = ET.SubElement(self.root, "Body")
            self.container = self.body

    def holder(self):
        self.ensure_body()
        return self.division if self.division is not None else self.part if self.part is not None else self.container

    def close_section(self):
        self.section, self.units, self.level_offset = None, [], 0

    def h_Enacting(self, p):
        intro = self.root.find("Introduction")
        if intro is None:
            intro = ET.SubElement(self.root, "Introduction")
        en = ET.SubElement(intro, "Enacts")
        fill_inline(ET.SubElement(en, "Text"), p.runs, self.report)

    def _titled(self, p, tag, word):
        txt = p.text()
        m = re.match(rf"^({word})\s+([\w.]+)\s*(.*)$", txt, re.I)
        num = m.group(2) if m else ""
        idp = {"Part": "pt", "Division": "div"}[tag]
        el_id = self.uid(f"{self.prefix_id}{idp}{num}" if tag == "Part" else
                         f"{self.part.get('id') + '_' if self.part is not None else self.prefix_id}{idp}{num}")
        return num, (m.group(3) if m else txt), el_id

    def h_PartTitle(self, p):
        self.ensure_body(); self.close_section()
        num, ttl, el_id = self._titled(p, "Part", "Part")
        self.part = ET.SubElement(self.container, "Part", {"id": el_id, "num": num})
        ET.SubElement(self.part, "Label").text = f"Part {num}"
        ET.SubElement(self.part, "TitleText").text = ttl
        self.division = None

    def h_DivisionTitle(self, p):
        self.ensure_body(); self.close_section()
        num, ttl, el_id = self._titled(p, "Division", "Division")
        parent = self.part if self.part is not None else self.container
        self.division = ET.SubElement(parent, "Division", {"id": el_id, "num": num})
        ET.SubElement(self.division, "Label").text = f"Division {num}"
        ET.SubElement(self.division, "TitleText").text = ttl

    def h_Heading(self, p):
        txt = p.text()
        if re.fullmatch(r"Schedule( [\w.]+)?", txt, re.I) or SCHED_RE.match(txt) \
                or re.match(r"^Appendix\b", txt, re.I):
            return self.h_schednumhead(p)
        self.close_section()
        h = ET.SubElement(self.holder(), "Heading")
        ET.SubElement(h, "TitleText").text = p.text()

    def h_schednumhead(self, p):
        self.close_section()
        txt = p.text()
        title, division = "", None
        app = re.match(r"^Appendix\b\s*([A-Z]\b|\d+[\w.]*\b)?\s*(.*)$", txt, re.I)
        m = SCHED_RE.match(txt)
        if app:     # an Appendix is kept as a Schedule-type container
            num = app.group(1) or ""
            label, idbase, pin, title = f"Appendix {num}".strip(), f"app{num}", f"Appendix {num}".strip(), app.group(2)
        else:
            num = m.group(1) if m else ""
            title = m.group(2) if m else ""
            label, idbase, pin = f"Schedule {num}".strip(), f"sch{num}", f"sch {num}".strip()
        # "Schedule C Division 1 Tariff ..." = schedule heading + its first Division
        d = re.search(r"\bDivision\s+\d", title)
        if d:
            title, division = title[:d.start()].strip(), title[d.start():]
        sched = ET.SubElement(self.root, "Schedule", {"id": self.uid(idbase), "num": num, "pinpoint": pin})
        ET.SubElement(sched, "Label").text = label if (m or app) else txt
        if title:
            ET.SubElement(sched, "TitleText").text = title
        self.container, self.part, self.division = sched, None, None
        self.prefix_id, self.prefix_pin = f"{idbase}_", f"{pin}, "
        if division:
            fake = Para("DivisionTitle", None)
            fake.runs = [[division, False, False, False]]
            self.h_DivisionTitle(fake)

    # -- forms (e.g. "Form 12 [Rule 3.25]" in a schedule of forms)
    def h_form(self, p):
        self.close_section()
        m = FORM_RE.match(p.text())
        num, rest = m.group(1), (m.group(2) or "").strip()
        el = ET.SubElement(self.holder(), "Form", {
            "id": self.uid(f"{self.prefix_id}form{re.sub(r'[^A-Za-z0-9.-]', '', num)}"),
            "num": num, "pinpoint": f"{self.prefix_pin}Form {num}"})
        ET.SubElement(el, "Label").text = f"Form {num}"
        if rest:
            ET.SubElement(el, "TitleText").text = rest
        self.form = el

    def ends_form(self, p, cls, txt):
        """A form runs until the next form, Part, Division, or titled Schedule/Appendix.
        A bare "Schedule 1" heading inside a form is part of the form."""
        if cls in ("PartTitle", "DivisionTitle", "schednumhead"):
            return True
        if cls == "Heading":
            if FORM_RE.match(txt) or re.match(r"^(Appendix)\b", txt, re.I):
                return True
            m = SCHED_RE.match(txt)
            return bool(m and m.group(2))
        return False

    def form_content(self, p, cls):
        self.form_lines[self.form.get("pinpoint")] += 1
        if cls == "TableRow":
            last = self.form[-1] if len(self.form) else None
            if last is None or last.tag != "Table" or self.last_para_cls != "TableRow":
                last = ET.SubElement(self.form, "Table")
            row = ET.SubElement(last, "Row")
            for c in p.cells:
                fill_inline(ET.SubElement(row, "Cell"), c.runs, self.report)
        elif cls == "Citation":
            hn = ET.SubElement(self.form, "HistoricalNote")
            for item in [x.strip() for x in p.text().split(";") if x.strip()]:
                el = ET.SubElement(hn, "HistoricalNoteSubItem")
                n = mcgill_history(item)
                el.text = n or item
                if n:
                    el.set("source", item)
            self.histories.append(p.text())
        else:
            attrs = {"sourceClass": p.cls} if p.cls else {}
            if p.tag != "p":
                attrs["sourceTag"] = p.tag
            fill_inline(ET.SubElement(self.form, "Unclassified", attrs), p.runs, self.report)

    def h_schedname(self, p):
        if self.container is not None and self.container.tag == "Schedule" and self.container.find("TitleText") is None:
            ET.SubElement(self.container, "TitleText").text = p.text()
        else:
            self.unclassified(p)

    def h_Citation(self, p):
        target = self.section if self.section is not None else self.holder()
        hn = ET.SubElement(target, "HistoricalNote")
        for item in [x.strip() for x in p.text().split(";")]:
            if not item:
                continue
            norm_item = mcgill_history(item)
            el = ET.SubElement(hn, "HistoricalNoteSubItem")
            if norm_item:
                el.text = norm_item
                el.set("source", item)     # King's Printer's original form
            else:
                el.text = item
                self.report["Amendment history left as printed (not recognised)"].append(item)
        self.histories.append(p.text())

    def h_andoror(self, p):
        tgt = self.units[-1][1] if self.units else self.section
        if tgt is None:
            return self.unclassified(p)
        t = tgt.find("Text")
        if t is None:
            ET.SubElement(tgt, "ContinuedText").text = p.text()
        elif len(t):
            t[-1].tail = (t[-1].tail or "").rstrip() + " " + p.text()
        else:
            t.text = (t.text or "").rstrip() + " " + p.text()

    def h_note(self, p):
        """Editorial notes such as '(NOTE: Schedule 1 proclaimed in force ...)'.
        Kept beside the sections (not inside them); may run over several paragraphs."""
        if self.open_note is None:
            if self.section is None:
                parent = self.holder()
            else:   # beside the last unit, e.g. a note after clause (a) sits in the same subsection
                parent = self.units[-2][1] if len(self.units) >= 2 else self.section
            self.open_note = ET.SubElement(parent, "Note")
        ET.SubElement(self.open_note, "Text").text = p.text()
        body = "".join(n.text or "" for n in self.open_note.iter("Text"))
        if body.count("(") <= body.count(")"):
            self.open_note = None

    def current_parent(self):
        tgt = self.units[-1][1] if self.units else self.section
        return tgt if tgt is not None else self.holder()

    def h_table_row(self, p):
        """HTML table rows -> <Table><Row><Cell>. Consecutive rows share one Table."""
        parent = self.current_parent()
        last = parent[-1] if len(parent) else None
        if last is None or last.tag != "Table" or self.last_para_cls != "TableRow":
            last = ET.SubElement(parent, "Table")
            self.report["Tables (kept as rows and cells, check layout)"].append(
                f"{parent.get('pinpoint') or parent.get('id') or parent.tag}: {p.text()[:70]}")
        row = ET.SubElement(last, "Row")
        for c in p.cells:
            fill_inline(ET.SubElement(row, "Cell"), c.runs, self.report)

    def unclassified(self, p):
        """General fallback: anything not recognised is kept, in place, with its source
        style/tag, so no text is lost and it can be handled properly later."""
        what = p.cls or f"<{p.tag}>"
        self.report["Unclassified paragraphs (kept as <Unclassified>)"].append(f"[{what}] {p.text()[:90]}")
        attrs = {"sourceClass": p.cls} if p.cls else {}
        if p.tag != "p":
            attrs["sourceTag"] = p.tag
        u = ET.SubElement(self.current_parent(), "Unclassified", attrs)
        fill_inline(u, p.runs, self.report)

    # -- sections and units
    def body_runs(self, el, runs):
        """Fill Text (or Repealed) for a unit from runs."""
        plain = norm("".join(r[0] for r in runs))
        if REPEALED_RE.match(plain) and len(plain) < 120:
            rp = ET.SubElement(el, "Repealed")
            rp.text = self.mcgill_repealed(plain, rp)
            return
        if not plain:
            return
        t = ET.SubElement(el, "Text")
        fill_inline(t, runs, self.report)
        term = mark_definition(t)
        if term:
            el.set("type", "definition")

    def mcgill_repealed(self, plain, el):
        """'repealed 2019 c22 s6;' -> 'repealed SA 2019, c 22, s 6;' (original kept in @source).
        Left as printed, and reported, if any part is not recognised."""
        m = re.match(r"^(repealed)\s+(.*?)\s*([;.,]?)$", plain, re.I)
        if m and m.group(2):
            items = [x.strip() for x in m.group(2).split(";") if x.strip()]
            done = [mcgill_history(x) for x in items]
            if items and all(done):
                el.set("source", plain)
                return f"{m.group(1)} {'; '.join(done)}{m.group(3)}"
        self.report["Repeal notes left as printed (not recognised)"].append(plain)
        return plain

    def attach_note(self, el):
        if self.pending_note is not None:
            mn = ET.Element("MarginalNote")
            fill_inline(mn, self.pending_note.runs, self.report)
            el.insert(0, mn)
            self.pending_note = None

    @staticmethod
    def section_number(p):
        """Text of the leading section-number run(s), e.g. '12', '6.1, 7, 8 and 9', '11 to 17'."""
        out, pending = "", ""
        for t, _, _, secnum in p.runs:
            if secnum:
                out += pending + t
                pending = ""
            elif not out and not t.strip():
                continue
            elif out and re.fullmatch(r"[\s\xa0,]*(and|to)?[\s\xa0,]*", t):
                pending += t
            else:
                break
        return norm(out)

    def h_Section(self, p):
        self.ensure_body()
        txt = p.text()
        secnum = self.section_number(p)
        if secnum and not secnum[0].isdigit():
            secnum = ""
        if not secnum:
            m = re.match(r"^(\d+(?:\.\d+)*)\b", txt)
            if not m:
                if LABEL_RE.match(txt) and self.section is not None:   # "(2) ..." styled as a section
                    return self.h_unit(p, 1)
                if self.container is not None and self.container.tag == "Schedule" and self.part is None:
                    # unnumbered lead-in, e.g. "In these rules," at the top of a definitions appendix
                    self.section, self.units = (self.division if self.division is not None else self.container), []
                    fill_inline(ET.SubElement(self.section, "Text"), p.runs, self.report)
                    return
                return self.unclassified(p)
            secnum = m.group(1)
        nums = re.findall(r"\d+(?:\.\d+)*", secnum)
        if len(nums) > 1:   # grouped, e.g. "11 to 17 Repealed"
            key = f"{nums[0]}-{nums[-1]}"
            w2 = self.sec_word * 2
            pin = f"{w2} {nums[0]}\u2013{nums[-1]}" if " to " in secnum else f"{w2} " + ", ".join(nums)
        else:
            key, pin = secnum, f"{self.sec_word} {secnum}"
        sid = self.uid(f"{self.prefix_id}{self.sec_word}{key}")
        self.section = ET.SubElement(self.holder(), "Section",
                                     {"id": sid, "num": secnum, "pinpoint": f"{self.prefix_pin}{pin}"})
        self.units, self.level_offset = [], 0
        self.attach_note(self.section)
        ET.SubElement(self.section, "Label").text = secnum
        rest = strip_prefix(p.runs, len(secnum))
        rest_txt = norm("".join(r[0] for r in rest))
        m = LABEL_RE.match(rest_txt)
        if m and rest and rest[0][2]:   # bold (n) right after the number = subsection
            sub = self.new_unit(1, m.group(1))
            self.body_runs(sub, strip_prefix(rest, m.end() if rest_txt[m.end()-1:m.end()] != " " else m.end()))
        else:
            self.body_runs(self.section, rest)

    def new_unit(self, level, label):
        while self.units and self.units[-1][0] >= level:
            self.units.pop()
        parent = self.units[-1][1] if self.units else self.section
        pid = parent.get("id")
        lab = label.replace(" ", "")
        sep = ", " if parent.tag == "Schedule" else ""
        el = ET.SubElement(parent, UNIT_ELEMENT[level],
                           {"id": self.uid(f"{pid}_{lab}"), "pinpoint": f"{parent.get('pinpoint')}{sep}({lab})"})
        self.attach_note(el)
        ET.SubElement(el, "Label").text = f"({label})"
        self.units.append((level, el))
        return el

    def h_unit(self, p, level):
        if self.section is None and self.container is not None and self.container.tag == "Schedule" \
                and self.part is None:
            # a schedule made of a list with no sections: the schedule acts as the section
            self.section, self.units = self.container, []
        if self.section is None:
            return self.unclassified(p)
        txt = p.text()
        m = LABEL_RE.match(txt)
        dm = DEF_RE.match(txt)
        if not m and dm and level >= 2 and p.cls.endswith("def"):
            # unnumbered definition (e.g. an alphabetical definitions appendix)
            parent = self.units[0][1] if self.units and self.units[0][0] < level else self.section
            term = dm.group(1)
            el = ET.SubElement(parent, UNIT_ELEMENT[level], {
                "id": self.uid(f"{parent.get('id')}_def-{re.sub(r'[^A-Za-z0-9]+', '-', term).strip('-').lower()}"),
                "pinpoint": f"{parent.get('pinpoint')}, “{term}”"})
            ET.SubElement(el, "Label").text = ""
            self.body_runs(el, p.runs)
            self.units = [u for u in self.units if u[0] < level] + [(level, el)]
            self.level_offset = 1   # its "(a)", "(i)" items nest one level down
            return
        if not m:
            # Continuation text (e.g. "and the proceedings ... concluded;" after a list).
            # The paragraph style says which level it continues: attach it to the
            # deepest open unit at that level or above, else to the section.
            ml = re.search(r"margin-left:\s*([\d.]+)pt", p.style)
            if ml:   # an explicit deeper indent overrides the style (Word export quirk)
                pt = float(ml.group(1))
                level = max(level, 4 if pt >= 113 else 3 if pt >= 99 else 2 if pt >= 85 else 1)
            parent = self.section
            for lv, el in self.units:
                if lv <= level:
                    parent = el
            if parent.tag == "Schedule" and not self.units:
                fill_inline(ET.SubElement(parent, "Text"), p.runs, self.report)
                return
            ct = ET.SubElement(parent, "ContinuedText")
            fill_inline(ct, p.runs, self.report)
            self.report["Continuation text attached by position (check)"].append(
                f"{parent.get('pinpoint')}: {txt[:70]}")
            return
        el = self.new_unit(level + self.level_offset, m.group(1))
        self.body_runs(el, strip_prefix(p.runs, m.end()))

    # -- citation
    def add_citation(self):
        short = self.ident.find("ShortTitle").text
        if self.root.tag == "Regulation" and self.reg:
            cite = f"{short}, Alta Reg {self.reg}"
        elif self.chap:
            # Alphanumeric chapters (H-7, A-4.3) are consolidated numbers. An Act first
            # enacted after 2000 shows "2010 cA-19.5 s1" in its history -> SA 2010.
            # Otherwise it was carried into the 2000 revision -> RSA 2000, even when the
            # history only shows the older RSA 1980 chapter.
            hist = " ; ".join(self.histories)
            chap_re = re.escape(self.chap)
            sa = re.search(rf"(?<!RSA )\b(\d{{4}}) c\s*{chap_re}\b", hist)
            if sa:
                cite = f"{short}, SA {sa.group(1)}, c {self.chap}"
            else:
                cite = f"{short}, RSA 2000, c {self.chap}"
                if not re.search(rf"RSA 2000 c\s*{chap_re}\b", hist):
                    self.report["Citation needs checking"].append(
                        f"History notes do not mention RSA 2000 c{self.chap}; assumed '{cite}'")
        else:
            cite = short
            self.report["Citation needs checking"].append("No chapter or regulation number found")
        c = ET.Element("Citation", {"style": "McGill"})
        c.text = cite
        idx = list(self.ident).index(self.ident.find("ShortTitle")) + 1
        self.ident.insert(idx, c)


def parse_current_to(h2_text):
    m = re.search(r"Current as of (\w+ \d{1,2}, \d{4})", norm(" ".join(h2_text)))
    if not m:
        return None
    try:
        return datetime.datetime.strptime(m.group(1), "%B %d, %Y").date().isoformat()
    except ValueError:
        return None


def convert(path):
    with open(path, encoding="utf-8", errors="replace") as f:
        src = f.read()
    kp = KPParser(scoped="htmlDocument" in src)
    kp.feed(src)
    kp.flush()
    report = collections.defaultdict(list)
    conv = Converter(kp.paras, parse_current_to(kp.h2), report)
    root = conv.run()
    ET.indent(root, "  ")
    stats = collections.Counter(el.tag for el in root.iter())
    return root, report, stats


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input")
    ap.add_argument("-o", "--output")
    ap.add_argument("--report")
    a = ap.parse_args(argv)
    root, report, stats = convert(a.input)
    xml = '<?xml version="1.0" encoding="UTF-8"?>\n' + ET.tostring(root, encoding="unicode") + "\n"
    if a.output:
        open(a.output, "w", encoding="utf-8").write(xml)
    else:
        sys.stdout.write(xml)
    lines = ["Element counts: " + ", ".join(f"{k} {v}" for k, v in sorted(stats.items())), ""]
    for k, v in report.items():
        lines.append(f"{k} ({len(v)}):")
        lines += ["  " + x for x in v]
        lines.append("")
    rep = "\n".join(lines)
    if a.report:
        open(a.report, "w", encoding="utf-8").write(rep)
    else:
        sys.stderr.write(rep)


if __name__ == "__main__":
    main()

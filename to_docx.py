#!/usr/bin/env python3
"""
to_docx.py - Turn a Supreme Court of Canada judgment into a Word file laid out
for printing. Accepts either the output of scc_clean.py or the original SCC page
(it is cleaned first with scc_clean.py, which must sit in the same folder).

Layout (edit the settings block below)
  * US Letter, margins 1.9 cm top/bottom and 2.54 cm left/right
  * Garamond, line spacing 1.15, body 11 pt justified, 8 pt before/after
  * Cover page in one column, 10 pt: case-name title in black, parties with
    their role directly below, two equal-width cover tables, 12 pt gap before
    the judgment
  * Judgment in two columns (1.25 cm apart), automatic hyphenation
  * Headings black 11 pt; quotes and statute text 10 pt, 0.5 cm left indent;
    footnotes 9 pt; "On appeal from ..." 10 pt italic small caps
  * Case names, statutes and provisions as Word character styles ("Case Name",
    "Statute", "Provision"), bold and coloured, so Word's Styles pane can
    restyle them all at once
  * Every text colour is checked and darkened, if needed, to a relative
    luminance <= 0.183 (>= 4.5:1 contrast on white)

Usage
  python3 to_docx.py judgment.clean.html                  # -> judgment.clean.docx
  python3 to_docx.py original.html -o vavilov.docx        # cleans first
  python3 to_docx.py a.html b.html -d word/               # batch
  python3 to_docx.py judgment.clean.html --ref mystyles.docx
      With --ref, fonts, sizes, colours and page size come from your reference
      document; columns, cover tables and the contrast check still apply.

Requires: pandoc, python-docx, beautifulsoup4
"""
from __future__ import annotations

import argparse
import copy
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

from bs4 import BeautifulSoup
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu, Pt, RGBColor

# ---- Settings (edit here) --------------------------------------------------
FONT = "Garamond"
PAGE = dict(width_cm=21.59, height_cm=27.94,           # US Letter
            top_cm=1.9, bottom_cm=1.9, left_cm=2.54, right_cm=2.54)
LINE_SPACING = 1.15
COLUMNS = 2              # columns for the judgment (cover page stays single-column)
COLUMN_GAP_CM = 1.25
COVER_GAP_PT = 12        # space between the cover (reasons table) and the two-column text
CELL_GAP_TWIPS = 144     # 0.25 cm gap to the right of each cover-table cell
MAX_LUMINANCE = 0.183    # every text colour must be this dark or darker (>= 4.5:1 on white)
# style: size (pt), color (hex), bold, italic, small_caps, left/right indent (cm),
#        align ("justify" | "center" | "left"), space_before/space_after (pt)
LOOK = {
    "Normal":          dict(size=11),
    "Body Text":       dict(size=11, align="justify", space_before=8, space_after=8),
    "First Paragraph": dict(size=11, align="justify"),
    "Compact":         dict(size=10),
    "Title":           dict(size=11, color="000000", space_before=0),
    "Heading 1":       dict(size=11, color="000000", align="justify"),
    # heading levels: I. bold / A. bold italic / (1) italic / (a) italic
    "Heading 2":       dict(size=11, color="000000", align="justify", bold=True, italic=False),
    "Heading 3":       dict(size=11, color="000000", align="justify", bold=True, italic=True),
    "Heading 4":       dict(size=11, color="000000", align="justify", bold=False, italic=True),
    "Heading 5":       dict(size=11, color="000000", align="justify", bold=False, italic=True),
    "Block Quote":     dict(size=10, left=0.5, right=0, align="justify"),
    "Statute Text":    dict(size=10, left=0.5, right=0, align="justify"),
    "Footnote Text":   dict(size=9, align="justify"),
    "Cover Text":      dict(size=10),
    "Cover Centered":  dict(size=10, align="center"),
    "Cover Party":     dict(size=10, align="center", space_after=0),
    "Cover Role":      dict(size=10, align="center", space_before=0),
    "Lower Court":     dict(size=10, italic=True, small_caps=True, align="left", space_before=0),
    "Case Name":       dict(color="1D4E89", bold=True),
    "Statute":         dict(color="8A3B12", bold=True),
    "Provision":       dict(color="2E6B30", bold=True),
    "Para Number":     dict(bold=True),
    "Page Ref":        dict(size=10, color="595959", bold=True, italic=True),  # "[Page 103]", 1 pt under body
}
COVER_TABLE_SIZE = 10    # pt, text in the cover tables
HEADER_SIZE = 9          # pt, running header naming whose reasons are on the page
HEADER_DISTANCE_CM = 0.9 # from the top edge of the page to the running header
# words for the kind of reasons shown in the running header
REASONS_KIND = {
    "en": {"majority": "Majority", "unanimous": "Unanimous", "lead": "Reasons for judgment",
           "concurring": "Concurring", "dissenting": "Dissenting",
           "dissenting in part": "Dissenting in part", "concurring in part": "Concurring in part"},
    "fr": {"majority": "Majorité", "unanimous": "Unanimité", "lead": "Motifs de jugement",
           "concurring": "Motifs concordants", "dissenting": "Dissidence",
           "dissenting in part": "Dissidence en partie",
           "concurring in part": "Motifs concordants en partie"},
}
# ----------------------------------------------------------------------------

# HTML class (from scc_clean.py) -> Word style
STYLES = {
    "case-name": "Case Name", "statute": "Statute", "provision": "Provision",
    "para-num": "Para Number", "quote": "Block Quote", "statute-text": "Statute Text",
    "page-ref": "Page Ref",
    "footnote-text": "Footnote Text", "lower-court": "Lower Court",
}
INLINE = {"case-name", "statute", "provision", "para-num", "page-ref"}
ALIGNS = {"justify": WD_ALIGN_PARAGRAPH.JUSTIFY, "center": WD_ALIGN_PARAGRAPH.CENTER,
          "left": WD_ALIGN_PARAGRAPH.LEFT}


# --------------------------------------------------------------------------
# HTML -> pandoc input
# --------------------------------------------------------------------------

def load_clean_html(src: Path) -> str:
    html = src.read_text(encoding="utf-8", errors="replace")
    if 'class="para-num"' in html:
        return html
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import scc_clean  # noqa: E402  (only needed for uncleaned input)
    cleaned, log, problems = scc_clean.clean(html, css=None)
    for p in problems:
        print(f"  WARNING {p}", file=sys.stderr)
    return cleaned


def prepare(html: str) -> tuple[str, int, list[str]]:
    """Add pandoc custom-style markers. Returns (html, number of cover tables,
    running-header text for each set of reasons)."""
    soup = BeautifulSoup(html, "html.parser")
    for div in soup.find_all("div", class_="judgment"):   # columns are a Word section
        div.unwrap()
    for h1 in soup.find_all("h1", class_="title"):       # pandoc makes the Title from <title>
        h1.decompose()

    n_cover = 0
    lower = soup.find("p", class_="lower-court")
    if lower is not None:
        for el in list(lower.find_previous_siblings(["p", "table"])):
            if el.name == "table":
                n_cover += 1
                continue
            cls = el.get("class") or []
            name = ("Cover Party" if "cover-party" in cls else
                    "Cover Role" if "cover-role" in cls else
                    "Cover Centered" if "center" in cls else "Cover Text")
            el.wrap(soup.new_tag("div", attrs={"custom-style": name}))

    headers = mark_reasons(soup)
    for tag in soup.find_all(class_=True):
        cls = [c for c in tag["class"] if c in STYLES]
        if not cls:
            continue
        c = "statute" if "statute" in cls else cls[0]
        if c in INLINE:
            if tag.name == "i":       # keep the italics and add the character style
                tag.wrap(soup.new_tag("span", attrs={"custom-style": STYLES[c]}))
            else:
                tag["custom-style"] = STYLES[c]
        else:
            tag.wrap(soup.new_tag("div", attrs={"custom-style": STYLES[c]}))
    return str(soup), n_cover, headers


# --------------------------------------------------------------------------
# Running headers: whose reasons are on each page
# --------------------------------------------------------------------------

RANGE_RE = re.compile(r"\((?:paras?|par)\.\s*(\d+)\s*(?:to|à|-|–)\s*(\d+)\)", re.I)
DISSENT_RE = re.compile(r"\b(dissenting\s+in\s+part|dissident(?:e|s|es)?\s+en\s+partie"
                        r"|dissenting|dissident(?:e|s|es)?)\b", re.I)
NAME_STOP = {"le", "la", "les", "the", "chief", "justice", "juge", "juges", "en", "chef", "et",
             "and", "avec", "l’accord", "l'accord", "des", "du", "de", "concurring", "j", "jj",
             "c", "cj", "of", "court", "cour", "per"}


def _reasons_of(names: str, lang: str) -> str:
    """"Reasons of Kasirer J." / "Motifs du juge Kasirer" (French contracts
    de + le / les: "Le juge ..." -> "du juge ...", "Les juges ..." -> "des juges ...")."""
    names = re.sub(r"\s+", " ", names).strip()
    if lang != "fr":
        return f"Reasons of {names}"
    for art, contr in (("Les ", "des "), ("Le ", "du "), ("La ", "de la ")):
        if names.startswith(art):
            return f"Motifs {contr}{names[len(art):]}"
    return f"Motifs de {names}"


PANEL_RE = re.compile(r"^\s*(?:Coram|Present|Présents?|Présentes?)\s*:\s*", re.I)


def _kind_from_label(label: str) -> str | None:
    lab = label.lower()
    if re.search(r"dissent|dissiden", lab):
        return "dissenting in part" if re.search(r"\bpart", lab) else "dissenting"
    if re.search(r"concurr|concordant", lab):
        return "concurring in part" if re.search(r"\bpart", lab) else "concurring"
    if re.search(r"for\s+judgment|de\s+jugement|majorit", lab):
        return "majority"
    return None


def _surnames(names: str) -> list[str]:
    """Judges' surnames in "Le juge en chef Wagner (avec l'accord des juges Côté et Rowe)"
    or "Dickson C.J. and Chouinard, Lamer JJ.", author(s) first."""
    out = []
    for w in re.findall(r"[A-ZÀ-Ý][\w’'\-]+", names):
        if w.lower().strip(".") not in NAME_STOP and w not in ("C.J", "J", "JJ"):
            out.append(w)
    return out


def _dissenters(front: list[str]) -> dict[str, str]:
    """Surname -> "dissenting" / "dissenting in part", from the headnote:
    "Karakatsanis and Martin JJ., dissenting in part, would have ...",
    "Per Beetz J. (dissenting): ..."."""
    found: dict[str, str] = {}
    for txt in front:
        for m in DISSENT_RE.finditer(txt):
            window = txt[max(0, m.start() - 150):m.start()]
            window = re.split(r"[;:]|\.\s+(?=[A-Z][a-z])", window)[-1]
            kind = "dissenting in part" if re.search(r"part", m.group(1), re.I) else "dissenting"
            for name in _surnames(window):
                if found.get(name) != "dissenting":
                    found[name] = kind
    return found


def _author_after(el) -> str:
    """The judge(s) named just after a "... delivered by" line."""
    for sib in el.find_next_siblings(limit=4):
        if "judge" in (sib.get("class") or []):
            return sib.get_text(" ", strip=True).rstrip(" —-")
        b = sib.find("b") if sib.name == "p" else None
        if b is not None and ("para" in (sib.get("class") or [])
                              or (not sib.get("class") and sib.contents and sib.contents[0] is b)):
            name = b.get_text(" ", strip=True).rstrip(" —-")
            # "RITCHIE J." (older pages print the name in capitals) -> "Ritchie J."
            return re.sub(r"\b([A-ZÀ-Ý])([A-ZÀ-Ý’'\-]{2,})\b",
                          lambda m: m.group(1) + m.group(2).lower(), name)
    return ""


def _reasons_line_names(text: str) -> str | None:
    m = re.match(r"^(?:The\s+(?:reasons\s+for\s+)?(?:judgment|reasons)\s+of\s+(.+?)\s+(?:was|were)\s+delivered"
                 r"|L(?:e|es)\s+(?:jugement|motifs)\s+(.+?)\s+(?:a|ont)\s+été\s+rendus?)",
                 text, re.I)
    if not m:
        return None
    names = (m.group(1) or m.group(2) or "").strip()
    names = re.sub(r"^(?:de\s+la|de|du|des|d’|d')\s*", "", names, flags=re.I)
    if re.fullmatch(r"(?:the\s+)?(?:court|cour)", names, re.I):
        return None
    return names


def mark_reasons(soup: BeautifulSoup) -> list[str]:
    """Put a "Reasons Start" marker before each set of reasons and return the
    running-header text for each one, in order. Uses the cover's reasons table
    (label, paragraph range, judges) when there is one; otherwise the
    "The judgment of ... was delivered by" lines (older pages)."""
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import scc_clean  # noqa: E402
    lang = "fr" if (soup.find("html") or {}).get("lang", "en").startswith("fr") else "en"
    words = REASONS_KIND[lang]
    starts_re = scc_clean.REASONS_START_RE
    blocks = [p for p in soup.find_all("p") if p.find_parent("table") is None]
    lines = [p for p in blocks if starts_re.match(p.get_text(" ", strip=True))]
    first_line = lines[0] if lines else None
    front = []
    for p in blocks:
        if p is first_line:
            break
        front.append(p.get_text(" ", strip=True))
    dissent = _dissenters(front)

    sets = []                                    # (start element, names, kind or None)
    table = soup.find("table", class_="reasons")
    if table is not None:
        paras = {}
        for p in soup.find_all("p", class_="para"):
            num = p.find("span", class_="para-num")
            if num is not None:
                paras.setdefault(num.get_text(strip=True).strip("[]"), p)
        for tr in table.find_all("tr"):
            tds = tr.find_all("td")
            if len(tds) < 2:
                continue
            label = tds[0].get_text(" ", strip=True)
            m = RANGE_RE.search(label)
            start = paras.get(m.group(1)) if m else None
            if start is None:
                continue
            # begin at the earliest "... delivered by" line just before the first paragraph
            node = start
            for prev in start.find_all_previous(["p", "table", "h2", "h3", "h4", "h5", "h6"]):
                if prev.name == "p" and "para" in (prev.get("class") or []):
                    break
                if prev.name == "p" and starts_re.match(prev.get_text(" ", strip=True)):
                    node = prev
            court_label = RANGE_RE.sub("", label).strip(" :\u00a0")
            sets.append((node, tds[1].get_text(" ", strip=True), _kind_from_label(label),
                         court_label))
    else:
        prev_line = None
        for p in lines:
            if prev_line is not None and p.find_previous_sibling() is prev_line:
                prev_line = p                    # "English version ..." right after the line
                continue
            prev_line = p
            text = p.get_text(" ", strip=True)
            names = _reasons_line_names(text) or _author_after(p)
            kind = "majority" if re.match(r"^(The\s+judgment\s+of|Le\s+jugement\s+de)", text,
                                          re.I) else None
            sets.append((p, names, kind, None))

    # Is any set of reasons signed by a majority of the panel? If not (several
    # separate reasons, as in a fractured decision), nothing is called "Majority".
    panel_line = next((t for t in front if PANEL_RE.match(t)), "")
    panel = len(set(_surnames(PANEL_RE.sub("", panel_line))))
    counts = [len(set(_surnames(n))) for _, n, _, _ in sets]
    no_majority = panel > 0 and len(sets) > 1 and not any(2 * c > panel for c in counts)

    headers = []
    for i, (node, names, kind, court_label) in enumerate(sets):
        label_text = None
        if no_majority:
            # no overall majority: "Reasons of ..." for every set, no kind
            # (the headnote's "dissenting in part" lines are issue by issue)
            headers.append(_reasons_of(names, lang))
            marker = soup.new_tag("div", attrs={"custom-style": "Reasons Start"})
            mp = soup.new_tag("p")
            mp.string = headers[-1]
            marker.append(mp)
            node.insert_before(marker)
            continue
        if kind is None and label_text is None:
            lead = (_surnames(names) or [""])[0]
            if lead in dissent:
                kind = dissent[lead]
            elif i == 0:
                kind = "lead"
            elif no_majority or any(k == "majority" for _, _, k, _ in sets[:i]) \
                    or sets[0][2] in ("majority", "lead"):
                kind = "concurring"
        if kind == "majority" and len(sets) == 1:
            kind = "unanimous"
        names = re.sub(r"\s+", " ", names).strip()
        colon = " :" if lang == "fr" else ":"      # French puts a space before the colon
        word = label_text or (words[kind] if kind else None)
        headers.append(f"{word}{colon} {names}" if word else names)
        marker = soup.new_tag("div", attrs={"custom-style": "Reasons Start"})
        mp = soup.new_tag("p")
        mp.string = headers[-1]
        marker.append(mp)
        node.insert_before(marker)
    return headers


# --------------------------------------------------------------------------
# Word post-processing
# --------------------------------------------------------------------------

def set_font(parent) -> None:
    rpr = parent.find(qn("w:rPr"))
    if rpr is None:
        rpr = parent.makeelement(qn("w:rPr"), {})
        parent.append(rpr)
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.insert(0, fonts)
    for k in list(fonts.attrib):
        del fonts.attrib[k]                      # drop theme-font references
    for k in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        fonts.set(qn(k), FONT)


def apply_look(doc) -> None:
    set_font(doc.styles.element.find(qn("w:docDefaults")).find(qn("w:rPrDefault")))
    for st in doc.styles:
        if st.type in (1, 2):                    # paragraph and character styles
            set_font(st.element)
            if st.type == 1:
                st.paragraph_format.line_spacing = LINE_SPACING
    styles = {s.name.lower(): s for s in doc.styles}
    for name, spec in LOOK.items():
        st = styles.get(name.lower())
        if st is None:
            continue
        f = st.font
        if "size" in spec: f.size = Pt(spec["size"])
        if "color" in spec: f.color.rgb = RGBColor.from_string(spec["color"])
        if "bold" in spec: f.bold = spec["bold"]
        if "italic" in spec: f.italic = spec["italic"]
        if "small_caps" in spec: f.small_caps = spec["small_caps"]
        if "superscript" in spec: f.superscript = spec["superscript"]
        if st.type == 1:
            pf = st.paragraph_format
            if "left" in spec: pf.left_indent = Cm(spec["left"])
            if "right" in spec: pf.right_indent = Cm(spec["right"])
            if "align" in spec: pf.alignment = ALIGNS[spec["align"]]
            if "space_before" in spec: pf.space_before = Pt(spec["space_before"])
            if "space_after" in spec: pf.space_after = Pt(spec["space_after"])
    for s in doc.sections:
        s.page_width, s.page_height = Cm(PAGE["width_cm"]), Cm(PAGE["height_cm"])
        s.top_margin, s.bottom_margin = Cm(PAGE["top_cm"]), Cm(PAGE["bottom_cm"])
        s.left_margin, s.right_margin = Cm(PAGE["left_cm"]), Cm(PAGE["right_cm"])


def format_cover_tables(doc, n_cover: int, set_size: bool) -> None:
    sec = doc.sections[0]
    text_w = Emu(sec.page_width - sec.left_margin - sec.right_margin)
    for table in doc.tables[:n_cover]:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    p.paragraph_format.space_before = Pt(0)
                    p.paragraph_format.space_after = Pt(0)
                    if set_size:
                        for r in p.runs:
                            r.font.size = Pt(COVER_TABLE_SIZE)
        col_w = int(text_w / len(table.columns))        # equal columns, full width
        tblpr = table._tbl.tblPr
        for tag in ("w:tblW", "w:tblLayout", "w:tblCellMar"):
            old = tblpr.find(qn(tag))
            if old is not None:
                tblpr.remove(old)
        tblw = OxmlElement("w:tblW")
        tblw.set(qn("w:w"), str(int(text_w.twips)))
        tblw.set(qn("w:type"), "dxa")
        layout = OxmlElement("w:tblLayout")
        layout.set(qn("w:type"), "fixed")
        mar = OxmlElement("w:tblCellMar")        # no left padding: text lines up with "Between:"
        for side, w in (("w:left", 0), ("w:right", CELL_GAP_TWIPS)):
            el = OxmlElement(side)
            el.set(qn("w:w"), str(w))
            el.set(qn("w:type"), "dxa")
            mar.append(el)
        tblpr.append(tblw)
        tblpr.append(layout)
        tblpr.append(mar)
        for gc in table._tbl.tblGrid.findall(qn("w:gridCol")):
            gc.set(qn("w:w"), str(col_w // 635))         # EMU -> twips
        for row in table.rows:
            for cell in row.cells:
                cell.width = col_w


def _space_after(p_el, pts: float) -> None:
    ppr = p_el.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr")
        p_el.insert(0, ppr)
    sp = ppr.find(qn("w:spacing"))
    if sp is None:
        sp = OxmlElement("w:spacing")
        style = ppr.find(qn("w:pStyle"))       # schema: pStyle first, spacing later
        (style.addnext if style is not None else (lambda e: ppr.insert(0, e)))(sp)
    sp.set(qn("w:after"), str(int(pts * 20)))


def _break_paragraph(sect):
    """An almost invisible paragraph (1 pt line) that ends a section with `sect`."""
    brk, ppr = OxmlElement("w:p"), OxmlElement("w:pPr")
    spacing = OxmlElement("w:spacing")
    for k, v in (("w:before", "0"), ("w:after", "0"), ("w:line", "20"),
                 ("w:lineRule", "exact")):           # 1 pt line: adds no space itself
        spacing.set(qn(k), v)
    rpr, sz = OxmlElement("w:rPr"), OxmlElement("w:sz")
    sz.set(qn("w:val"), "2")
    rpr.append(sz)
    ppr.append(spacing)
    ppr.append(rpr)
    ppr.append(sect)
    brk.append(ppr)
    return brk


MARKER_STYLE = "Reasons Start"
SEP = "; "


def _run(text: str = "", fld: str | None = None, instr: str | None = None):
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    fonts = OxmlElement("w:rFonts")
    for k in ("w:ascii", "w:hAnsi", "w:cs"):
        fonts.set(qn(k), FONT)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(HEADER_SIZE * 2))
    rpr.append(fonts)
    rpr.append(sz)
    r.append(rpr)
    if fld:
        el = OxmlElement("w:fldChar")
        el.set(qn("w:fldCharType"), fld)
    elif instr is not None:
        el = OxmlElement("w:instrText")
        el.text = instr
        el.set(qn("xml:space"), "preserve")
    else:
        el = OxmlElement("w:t")
        el.text = text
        el.set(qn("xml:space"), "preserve")
    r.append(el)
    return r


def _field(parts: list, result: str = "") -> list:
    """Runs of a Word field; parts are instruction strings or nested fields."""
    runs = [_run(fld="begin")]
    for part in parts:
        runs.extend(part if isinstance(part, list) else [_run(instr=part)])
    runs += [_run(fld="separate"), _run(result), _run(fld="end")]
    return runs


def _bookmark(p_el, name: str, bid: int, at_end: bool = False) -> None:
    """A bookmark at the start (or the end) of paragraph p_el."""
    st, en = OxmlElement("w:bookmarkStart"), OxmlElement("w:bookmarkEnd")
    st.set(qn("w:id"), str(bid))
    st.set(qn("w:name"), name)
    en.set(qn("w:id"), str(bid))
    ppr = p_el.find(qn("w:pPr"))
    if at_end:
        p_el.append(st)
    elif ppr is not None:
        ppr.addnext(st)
    else:
        p_el.insert(0, st)
    st.addnext(en)


def _text_paragraph(el, step: str):
    """The nearest paragraph with text from el, going "next" or "previous"
    (skipping tables and empty paragraphs)."""
    while el is not None:
        if el.tag == qn("w:p") and any((t.text or "").strip() for t in el.iter(qn("w:t"))):
            return el
        el = el.getnext() if step == "next" else el.getprevious()
    return None


def reasons_headers(doc, headers: list[str]) -> None:
    """Running header, top right, naming whose reasons are on each page, in order.

    Each set of reasons gets a bookmark at its first and last paragraph. The
    header (one for the whole document, so the text flows on without any
    break) holds, for each set j, the field
      { IF { PAGE } >= { PAGEREF start_j } "{ IF { PAGE } <= { PAGEREF end_j } "names — kind" "" }" "" }
    so it lists every set of reasons with text on that page, separated by
    "; " ("Majority: Dickson C.J. ...; Concurring: Estey and McIntyre JJ.").
    No header on the first page. Word works these out itself as it lays out the pages."""
    markers = [p for p in doc.paragraphs if p.style.name == MARKER_STYLE]
    if not markers:
        return
    n = len(markers)
    starts = [f"_ReasonsStart{i + 1}" for i in range(n)]
    ends = [f"_ReasonsEnd{i + 1}" for i in range(n)]
    for i, p in enumerate(markers):
        first = _text_paragraph(p._p.getnext(), "next")
        before = _text_paragraph(p._p.getprevious(), "previous")
        if first is not None:
            _bookmark(first, starts[i], 9000 + i)
        if i > 0 and before is not None:
            _bookmark(before, ends[i - 1], 9100 + i - 1, at_end=True)
        p._p.getparent().remove(p._p)
    last = _text_paragraph(doc.element.body[-1], "previous")
    if last is not None:
        _bookmark(last, ends[n - 1], 9100 + n - 1, at_end=True)

    def q(text: str) -> str:
        return text.replace('"', "”")

    def page() -> list:
        return _field([" PAGE "], "1")

    def ref(name: str) -> list:
        return _field([f" PAGEREF {name} "], "0")

    sections = list(doc.sections)
    for i, sec in enumerate(sections):
        sec.header_distance = Cm(HEADER_DISTANCE_CM)
        sec.header.is_linked_to_previous = i > 0
    sections[0].different_first_page_header_footer = True   # first page: no header
    sections[0].first_page_header.is_linked_to_previous = False
    hdr = sections[0].header
    para = hdr.paragraphs[0] if hdr.paragraphs else hdr.add_paragraph()
    for r in list(para.runs):
        r._r.getparent().remove(r._r)
    para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    runs = []
    for j in range(n):
        text = q(headers[j])
        if j > 0:                                # separator if the previous set is on the page too
            text_parts = ['"', _field(['IF ', page(), ' <= ', ref(ends[j - 1]),
                                       f' "{SEP}" ""']), f'{text}"']
        else:
            text_parts = [f'"{text}"']
        inner = _field(['IF ', page(), ' <= ', ref(ends[j]), ' '] + text_parts + [' ""'])
        runs += _field(['IF ', page(), ' >= ', ref(starts[j]), ' "', inner, '" ""'])
    for r in runs:
        para._p.append(r)


def page_numbers(doc) -> None:
    """Page number at the bottom right of every page (one footer for the whole document)."""
    sections = list(doc.sections)
    for i, sec in enumerate(sections):
        sec.footer.is_linked_to_previous = i > 0
    footers = [sections[0].footer]
    if sections[0].different_first_page_header_footer:
        sections[0].first_page_footer.is_linked_to_previous = False
        footers.append(sections[0].first_page_footer)
    for ftr in footers:
        para = ftr.paragraphs[0] if ftr.paragraphs else ftr.add_paragraph()
        for r in list(para.runs):
            r._r.getparent().remove(r._r)
        para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        for r in _field([" PAGE "], "1"):
            para._p.append(r)


def two_columns(doc) -> None:
    body = doc.element.body
    final_sect = body.find(qn("w:sectPr"))
    lower_p = next((p for p in doc.paragraphs if p.style.name == "Lower Court"), None)
    if lower_p is not None:
        # gap before the judgment, on whatever ends the cover (table or paragraph)
        prev = lower_p._p.getprevious()
        if prev is not None and prev.tag == qn("w:tbl"):
            last_row = prev.findall(qn("w:tr"))[-1]
            for tc in last_row.findall(qn("w:tc")):
                paras = tc.findall(qn("w:p"))
                if paras:
                    _space_after(paras[-1], COVER_GAP_PT)
        elif prev is not None and prev.tag == qn("w:p"):
            _space_after(prev, COVER_GAP_PT)
        # section break just before the judgment: cover keeps one column
        cover_sect = copy.deepcopy(final_sect)
        for c in cover_sect.findall(qn("w:cols")):
            cover_sect.remove(c)
        lower_p._p.addprevious(_break_paragraph(cover_sect))
        typ = final_sect.find(qn("w:type"))
        if typ is None:
            typ = OxmlElement("w:type")
            final_sect.insert(0, typ)
        typ.set(qn("w:val"), "continuous")
    for c in final_sect.findall(qn("w:cols")):
        final_sect.remove(c)
    cols = OxmlElement("w:cols")
    cols.set(qn("w:num"), str(COLUMNS))
    cols.set(qn("w:space"), str(int(COLUMN_GAP_CM / 2.54 * 1440)))
    grid = final_sect.find(qn("w:docGrid"))
    if grid is not None:
        grid.addprevious(cols)                   # schema order: cols before docGrid
    else:
        final_sect.append(cols)
    settings = doc.settings.element              # hyphenation for narrow justified columns
    if settings.find(qn("w:autoHyphenation")) is None:
        hy = OxmlElement("w:autoHyphenation")
        hy.set(qn("w:val"), "true")
        settings.insert(0, hy)


# --------------------------------------------------------------------------
# Contrast
# --------------------------------------------------------------------------

def luminance(hexcol: str) -> float:
    ch = [int(hexcol[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    ch = [x / 12.92 if x <= 0.04045 else ((x + 0.055) / 1.055) ** 2.4 for x in ch]
    return 0.2126 * ch[0] + 0.7152 * ch[1] + 0.0722 * ch[2]


def darken(hexcol: str) -> str:
    r, g, b = (int(hexcol[i:i + 2], 16) for i in (0, 2, 4))
    while luminance(f"{r:02X}{g:02X}{b:02X}") > MAX_LUMINANCE:
        r, g, b = int(r * 0.95), int(g * 0.95), int(b * 0.95)
    return f"{r:02X}{g:02X}{b:02X}"


def enforce_contrast(dst: Path) -> set[tuple[str, str]]:
    """Darken every w:color lighter than MAX_LUMINANCE in all Word XML parts and
    drop theme-colour references (a theme change could otherwise lighten them)."""
    changed: set[tuple[str, str]] = set()

    def fix(m):
        tag = m.group(0)
        val = re.search(r'w:val="([0-9A-Fa-f]{6})"', tag)
        if not val:
            return tag
        tag = re.sub(r'\s+w:theme(Color|Shade|Tint)="[^"]*"', "", tag)
        if luminance(val.group(1)) <= MAX_LUMINANCE:
            return tag
        new = darken(val.group(1))
        changed.add((val.group(1).upper(), new))
        return tag.replace(val.group(0), f'w:val="{new}"')

    tmp = dst.with_name(dst.stem + ".tmp.docx")
    with zipfile.ZipFile(dst) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                data = re.sub(r"<w:color\b[^>]*/>", fix, data.decode("utf-8")).encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, dst)
    return changed


def bold_tags_in_headings(doc) -> None:
    """Word treats bold as a toggle: a bold character style (Case Name,
    Statute, Provision) inside a bold heading comes out NOT bold. Set bold
    directly on those runs so they stay bold in every heading level."""
    tagged = {"Case Name", "Statute", "Provision"}
    for p in doc.paragraphs:
        if not p.style.name.startswith("Heading"):
            continue
        for r in p.runs:
            if r.style is not None and r.style.name in tagged:
                r.font.bold = True


# --------------------------------------------------------------------------

def tag_options(doc, colour: bool = True, bold: bool = True) -> None:
    """Switch off the colour and/or bold of the Case Name, Statute and
    Provision character styles (they then look like the surrounding text)."""
    for name in ("Case Name", "Statute", "Provision"):
        st = next((s for s in doc.styles if s.name == name), None)
        if st is None:
            continue
        if not colour:
            rpr = st.element.find(qn("w:rPr"))
            col = rpr.find(qn("w:color")) if rpr is not None else None
            if col is not None:
                rpr.remove(col)
        if not bold:
            st.font.bold = None


def convert(src: Path, dst: Path, ref: Path | None = None, quiet: bool = False,
            colour: bool = True, bold: bool = True) -> None:
    html, n_cover, headers = prepare(load_clean_html(src))
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_html = Path(tmpdir) / "in.html"
        tmp_html.write_text(html, encoding="utf-8")
        cmd = ["pandoc", str(tmp_html), "-f", "html", "-t", "docx", "-o", str(dst)]
        if ref:
            cmd += ["--reference-doc", str(ref)]
        subprocess.run(cmd, check=True)

    doc = Document(str(dst))
    if not ref:
        apply_look(doc)
    format_cover_tables(doc, n_cover, set_size=not ref)
    tag_options(doc, colour, bold)
    if bold:
        bold_tags_in_headings(doc)
    two_columns(doc)
    reasons_headers(doc, headers)
    page_numbers(doc)
    doc.save(str(dst))

    changed = enforce_contrast(dst)
    if not quiet:
        print(f"{src} -> {dst}")
        for i, h in enumerate(headers, 1):
            print(f"  header {i}: {h}")
        if changed:
            print("  darkened for contrast: "
                  + ", ".join(f"#{a}->#{b}" for a, b in sorted(changed)))


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.strip().split("\n\n")[0])
    ap.add_argument("inputs", nargs="+", type=Path,
                    help="scc_clean.py output, or an original SCC judgment page")
    ap.add_argument("-o", "--output", type=Path, help="output .docx (single input only)")
    ap.add_argument("-d", "--outdir", type=Path, help="output folder for batch runs")
    ap.add_argument("--ref", type=Path, help="Word reference document with your own styles")
    ap.add_argument("--no-colour", action="store_true",
                    help="tagged case names, statutes and provisions in the text colour")
    ap.add_argument("--no-bold", action="store_true",
                    help="tagged case names, statutes and provisions not in bold")
    ap.add_argument("-q", "--quiet", action="store_true")
    # also accept the older form: to_docx.py input.html output.docx
    if argv is None:
        argv = sys.argv[1:]
    if (len(argv) == 2 and not argv[0].startswith("-")
            and argv[1].lower().endswith(".docx")):
        argv = [argv[0], "-o", argv[1]]
    args = ap.parse_args(argv)
    if args.output and len(args.inputs) > 1:
        ap.error("-o/--output works with one input; use -d for batches")
    if shutil.which("pandoc") is None:
        ap.error("pandoc is not installed (https://pandoc.org/installing.html)")

    for src in args.inputs:
        if args.output:
            dst = args.output
        else:
            outdir = args.outdir or src.parent
            outdir.mkdir(parents=True, exist_ok=True)
            dst = outdir / (src.stem + ".docx")
        convert(src, dst, args.ref, args.quiet, colour=not args.no_colour, bold=not args.no_bold)
    return 0


if __name__ == "__main__":
    sys.exit(main())

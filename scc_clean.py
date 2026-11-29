#!/usr/bin/env python3
"""
scc_clean.py - Clean Supreme Court of Canada judgment HTML (decisions.scc-csc.ca
pages, English or French) for printing. Pair with to_docx.py for Word output.

What it does
  * Keeps only the judgment itself (drops the site chrome, scripts, metadata box).
  * Removes the authorities block: Cases Cited / Statutes and Regulations Cited /
    Treaties / Authors Cited (Jurisprudence / Lois et règlements cités / ...).
  * Removes counsel (between "APPEAL from ..." / "POURVOI contre ..." and the
    start of the reasons) and the solicitors / "Procureurs" list at the end.
  * Shortens the front matter: drops the interveners on the cover, the repeated
    style of cause ("Indexed as" ... "Present:") and the catchwords
    (keep them with --full-front-matter).
  * Lays the "Joint Reasons ... (paras. 1 to 197) | judges" cover table out one
    row per set of reasons so each line sits level with its judges.
  * Removes logos, images and hyperlinks, keeping the visible link text.
  * Tags case names, statute names and statutory provisions with CSS classes:
        <i class="case-name">   <i class="statute">   <i class="statute treaty">
        <span class="provision">
  * Strips inline styles, Word/MSO classes, empty spans, blank paragraphs and
    runs of non-breaking-space "indentation".
  * Never alters wording, citations or paragraph numbers. A built-in check
    compares the text of every numbered paragraph and footnote before and
    after cleaning and reports any difference.

The built-in stylesheet mirrors the Word layout of to_docx.py (Garamond 11 pt,
two columns after the cover, bold coloured case/statute names, black headings,
every text colour at relative luminance <= 0.183, i.e. >= 4.5:1 on white).

Usage
  python3 scc_clean.py judgment.html                 # -> judgment.clean.html
  python3 scc_clean.py a.html b.html -d out/         # batch into a folder
  python3 scc_clean.py judgment.html -o print.html --css mystyle.css
  python3 scc_clean.py judgment.html --no-css        # bare HTML, no styling

Requires: beautifulsoup4 (lxml optional but faster)
"""

from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

from bs4 import BeautifulSoup, Comment, NavigableString, Tag

# --------------------------------------------------------------------------
# Configuration
# --------------------------------------------------------------------------

# Headings that open the "authorities" block that precedes counsel.
CITED_HEADINGS = (
    "cases cited",
    "statutes and regulations cited",
    "statutes cited",
    "regulations cited",
    "rules cited",
    "treaties and other international instruments",
    "authors cited",
    "authorities cited",
    "legislation cited",
    # French versions
    "jurisprudence",
    "jurisprudence citée",
    "lois et règlements cités",
    "lois citées",
    "règlements cités",
    "règles citées",
    "traités et autres instruments internationaux",
    "doctrine et autres documents cités",
    "doctrine citée",
    "doctrine",
)

# First paragraph after the authorities block (the procedural history line).
PROCEDURAL_RE = re.compile(
    r"^(APPEALS?|CROSS-APPEALS?|REFERENCES?|MOTIONS?|APPLICATIONS?"
    r"|POURVOIS?|APPELS?|RENVOIS?|REQUÊTES?|DEMANDES?)\b"
)

# Paragraph that opens the reasons (end of the counsel list).
REASONS_START_RE = re.compile(
    r"^(The\s+following\s+(is|are)\s+the\s+(judgment|reasons)"
    r"|The\s+(?:reasons\s+for\s+)?(judgment|reasons)\s+of\b.{0,300}?\b(was|were)\s+delivered\s+by"
    r"|The\s+reasons\s+for\s+judgment\s+(was|were)\s+delivered\s+by"
    r"|Version\s+française\s+d(u|es)\s+(jugement|motifs)"
    r"|English\s+version\s+of\s+the"
    r"|L(e|es)\s+(jugement|motifs)\s+suivants?\s+(a|ont)\s+été\s+rendus?"
    r"|(Jugement|Motifs)\s+rendus?\s+par"
    r"|L(e|es)\s+(jugement|motifs)\s+d(e|u|es)\b.{0,300}?\b(a|ont)\s+été\s+rendus?)",
    re.I,
)

SOLICITOR_RE = re.compile(
    r"^(Solicitors?\s+for\s+the\b|Procureur(e|s|es)?\s+(de|des|du|d’|d')\S*.*?\s:)",
    re.I)

# Word/site classes mapped to semantic classes on the output element.
P_CLASS_MAP = {
    "ParaNoNdepar-AltN": "para",
    "ContinueParaSuitedupar-AltP": "para-cont",
    "Citation-AltC": "quote",
    "Citation-AltCCxSpFirst": "quote",
    "Citation-AltCCxSpMiddle": "quote",
    "Citation-AltCCxSpLast": "quote",
    "BlockQuote": "quote",
    "subsection": "statute-text",
    "paragraph": "statute-text",
    "Title5LevelTitre5Niveau": "statute-text",
    "SCCLsocParty": "party",
    "SCCLsocLastPartyInRole": "party",
    "SCCLsocVersus": "party-sep",
    "SCCLsocOtherPartySeparator": "party-sep",
    "SCCLowerCourtNameLowercase": "lower-court sc",
    "SCCSystemYear": "citation-year",
    "JudgeJuge": "judge",
    "MsoFootnoteText": "footnote-text",
    "Citation1": "quote",              # 1970s pages
    "Citation2": "quote",
    "Para": "",
    "Summary": "",
    "History": "",
    "Metadata": "",
    "SCCNormalDoubleSpacing": "",
    "MsoNormal": "",
}
HEADING_MAP = {
    "Title1LevelTitre1Niveau-AltL": "h2",
    "TitleTitre-AltT": "h2",
    "Title2LevelTitre2Niveau": "h3",
    "Title3LevelTitre3Niveau": "h4",
    "Title4LevelTitre4Niveau": "h5",
}
SMALLCAPS_SPAN_CLASSES = {"SCCAppellantForRunningHeadChar",
                          "SCCRespondentForRunningHeadChar"}
PARTY_ROLE_SPAN_CLASSES = {"SCCLsocPartyRole"}

KEEP_ATTR = "data-keep"
PARA_ANCHOR_RE = re.compile(r"^par\d+$")   # <a name="par12"> paragraph number anchors  # internal marker for spans we create

# Italic text classification ------------------------------------------------
STATUTE_RE = re.compile(
    r"\b(Act|Code|Regulations?|Charter|Rules|Tariff|Ordinance|Bill)\b"
    r"|\bConstitution Act\b|\bBill\s+[A-Z]?-?\d+"
    # French
    r"|^(Loi|Code|Règlement|Règles|Charte|Tarif|Décret|Ordonnance)\b"
    r"|\bLoi\s+(sur|de|concernant|visant|constitutionnelle|modifiant)\b|\bProjet\s+de\s+loi\b",
)
TREATY_RE = re.compile(r"\b(Convention|Protocol|Covenant|Treaty|Agreement"
                       r"|Protocole|Pacte|Traité|Accord)\b")
FULL_CASE_RE = re.compile(
    r"\sv\.?\s|\sc\.\s|^Re\s|\(Re\)|^References?\s+re\b|^Renvois?\s+relatifs?\b"
    r"|\bEx\s+parte\b|^In\s+re\b"
)
# Italicised words that are never case names (Latin, signals, emphasis).
NON_CASE = {
    "per", "ibid", "ibid.", "id.", "supra", "infra", "et seq.", "amici curiae",
    "amicus curiae", "de novo", "stare decisis", "simpliciter", "held",
    "jus soli", "jus sanguinis", "vires", "obiter", "obiter dicta", "inter alia",
    "res judicata", "see", "see also", "cf.", "e.g.", "i.e.", "translation",
    "voir", "voir aussi", "précité", "précitée", "et al.", "obiter dictum",
    "a fortiori", "mutatis mutandis", "traduction", "idem", "arrêt",
}
# Tokens too generic to identify a case by themselves.
GENERIC_TOKENS = {
    "Canada", "Canadian", "Attorney", "General", "Minister", "Ministry", "Ltd.",
    "Inc.", "Corp.", "Co.", "Association", "Commission", "Board", "Council",
    "Society", "Union", "Local", "City", "Town", "Village", "Ville", "Quebec",
    "Québec", "Ontario", "Alberta", "British", "Columbia", "New", "Brunswick",
    "Nova", "Scotia", "The", "Queen", "Her", "Majesty", "United", "States",
    "Province", "Government", "Department", "Limited", "Company", "Re",
    "Reference", "National", "International", "Federal", "Court",
    # French
    "Procureur", "Procureure", "général", "générale", "Ministre", "Citoyenneté",
    "Immigration", "Commission", "Conseil", "Société", "Syndicat", "Ville",
    "Office", "Cour", "Tribunal", "Comité", "Renvoi", "relatif", "Colombie-Britannique",
    "Nouveau-Brunswick", "Nouvelle-Écosse", "Sa", "Majesté", "Reine", "Gouvernement",
}
CONNECTORS = {"of", "the", "and", "de", "du", "des", "la", "le", "les", "v.",
              "v", "&", "et", "for", "on", "in", "c.", "l’", "d’", "à", "au", "aux"}

# Statutory provisions (s. 3(2)(a), ss. 18 to 18.2, Article II, para. 3(2)(a)...)
# French style suffix: 3(2)a), 3(1)a)(i)
_FRSUF = r"(?:[a-z]{1,2}\)(?!\w)(?:\([ivx]+\))*)?"
_NUM = (r"(?:\d+(?:\.\d+)*[A-Za-z]?(?:\([0-9A-Za-z.]+\))*" + _FRSUF +
        r"|\([0-9a-z.]+\)(?:\([0-9A-Za-z.]+\))*" + _FRSUF + r")")
_ROMAN = r"(?:[IVXLC]+\b)"
_JOIN = (r"(?:\s*,\s*(?:and\s+|or\s+|et\s+|ou\s+)?"
         r"|\s+(?:and|or|to|through|et|ou|à)\s+|\s*[-–]\s*)")
# French "par." / "paragraphe" / "al." / "alinéa" only when the number has
# parentheses (so "au par. 22" judgment pinpoints are left alone)
_PAREN_NUM = r"(?:\d+(?:\.\d+)*)?(?:\([0-9A-Za-z.]+\))+" + _FRSUF
_FR_LETTER = r"(?:[a-z]{1,2}\)(?!\w)(?:\([ivx]+\))*)"
PROVISION_RE = re.compile(
    r"(?<![\w.])(?:"
    # s. / ss. / subs. / art. / arts. / Sched. ...
    r"(?:ss?|subss?|arts?|Arts?|Scheds?|Schs?|Sch|Sched)\.\s?"
    rf"(?:{_NUM}|{_ROMAN})(?:{_JOIN}(?:{_NUM}|{_ROMAN}))*"
    r"|"
    # Section 3(2) / subsection 3(2) / Article 12 / Articles 1, 41 and 53
    r"(?:[Ss]ub)?[Ss]ections?\s"
    rf"{_NUM}(?:{_JOIN}{_NUM})*"
    r"|"
    r"[Aa]rticles?\s"
    rf"(?:{_NUM}|{_ROMAN})(?:{_JOIN}(?:{_NUM}|{_ROMAN}))*"
    r"|"
    # paragraph(s) only when the reference contains parentheses, so that
    # "at paragraph 56" (a judgment pinpoint) is not tagged.
    r"(?:[Ss]ub)?[Pp]aragraphs?\s"
    r"(?:\d+(?:\.\d+)*)?(?:\([0-9A-Za-z.]+\))+"
    r"(?:" + _JOIN + r"(?:\d+(?:\.\d+)*)?(?:\([0-9A-Za-z.]+\))+)*"
    r"|"
    # French: par. 3(2), paragraphe 3(2), al. 3(2)a), alinéa a), sous-al. (i), annexe II
    r"(?:sous-)?(?:par|al|alin|paragr)\.\s?"
    rf"(?:{_PAREN_NUM}|{_FR_LETTER})(?:{_JOIN}(?:{_PAREN_NUM}|{_FR_LETTER}))*"
    r"|"
    r"(?:[Ss]ous-)?(?:[Pp]aragraphes?|[Aa]linéas?)\s"
    rf"(?:{_PAREN_NUM}|{_FR_LETTER})(?:{_JOIN}(?:{_PAREN_NUM}|{_FR_LETTER}))*"
    r"|"
    r"(?:[Aa]nnexes?|ann\.)\s?"
    rf"(?:{_ROMAN}|\d+)(?:{_JOIN}(?:{_ROMAN}|\d+))*"
    r")"
)

WS_RUN = re.compile(r"[ \t\r\n\xa0   ]{2,}")
INLINE = {"i", "em", "b", "strong", "u", "sup", "sub", "span", "font", "small"}


# --------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------

def norm(text: str) -> str:
    return re.sub(r"[\s\xa0]+", " ", text).strip()


def classes(tag: Tag) -> list[str]:
    c = tag.get("class") or []
    return c if isinstance(c, list) else c.split()


def style(tag: Tag) -> str:
    return (tag.get("style") or "").replace(" ", "").lower()


def block_text(tag: Tag) -> str:
    return norm(tag.get_text())


def strip_site_noise(root: Tag) -> None:
    """Remove nodes that are never visible content."""
    for c in root.find_all(string=lambda s: isinstance(s, Comment)):
        c.extract()
    for t in root.find_all(["script", "style", "noscript", "link", "meta",
                            "img", "svg", "object", "iframe", "button", "input"]):
        t.decompose()
    # Word namespace tags such as <w:ptab>, <o:p>
    for t in root.find_all(lambda x: isinstance(x, Tag) and ":" in x.name):
        if t.get_text(strip=True):
            t.unwrap()
        else:
            t.decompose()
    # "External link" icons appended to every statute hyperlink
    for t in root.select("span.decisia-reflex2-icon, span.icon-external-link"):
        t.decompose()
    # Word's tab-stop spacers after paragraph numbers / heading numerals
    for t in root.find_all("span", style=re.compile(r"font:\s*7\.0pt")):
        t.replace_with(" ")
    # Page-break <br clear=...>
    for t in root.find_all("br", attrs={"clear": True}):
        t.decompose()


# --------------------------------------------------------------------------
# Older judgments (1990s/2000s Word exports, e.g. Baker 1999): many
# WordSectionN divs, numbered paragraphs as <p class="1">12 ...</p> without
# [brackets] or name="parN" anchors, plain MsoNormal headings and quotes,
# party and role on one cover line. Rewritten into the newer shapes so the
# rest of the pipeline treats them the same. Only runs on such pages.
# --------------------------------------------------------------------------

LEGACY_NUM_RE = re.compile(r"^\s*(\d{1,4})(?=[\s\xa0])")
# Oldest pages (1980s, e.g. Oakes 1986): every block is MsoNormal, numbered
# paragraphs read "12." with a hanging indent, Section1/Section2 divs, typed
# "--" dashes made of non-breaking hyphens (U+2011), and a heading's numeral
# ("I") on its own line above the underlined title.
OLDEST_NUM_RE = re.compile(r"^\s*(\d{1,4})\.(?=[\s\xa0])")
# Heading numbering styles. Older judgments mix them in different orders
# (I. / A. / (1) / (a), or A. / 1. / (a) / (i) ...), so the level of each style
# is the order in which it first appears, not a fixed mapping.
LEGACY_HEADING_RE = re.compile(
    r"^(?:(?:(?P<upper>[IVX]+|[A-Z])\.|(?P<arabic>\d{1,2})\.)\s+"
    r"|(?:(?P<paren>\(\d{1,2}\))|\((?P<lower>[a-z]{1,4})\))\s*)\S")
HEADING_CLASSES = ["Title1LevelTitre1Niveau-AltL", "Title2LevelTitre2Niveau",
                   "Title3LevelTitre3Niveau", "Title4LevelTitre4Niveau"]
JUDGE_DASH_RE = re.compile(r"(J{1,2}\.|C\.J\.(?:C\.)?)(\s*)-(?=[\s\xa0]|$)")


def _heading_kind(m: re.Match, last: dict[str, str]) -> str:
    """'roman', 'letter', 'arabic', 'paren', 'roman-lc' or 'letter-lc'.
    I. / V. / X. (and (i) / (v) / (x)) are roman numerals unless they follow
    H. / U. / W. (or (h) / (u) / (w)) in a lettered list."""
    if m.group("upper"):
        s = m.group("upper")
        if re.fullmatch(r"[IVX]+", s) and not (len(s) == 1 and last.get("letter") == chr(ord(s) - 1)):
            return "roman"
        return "letter" if len(s) == 1 else "roman"
    if m.group("arabic"):
        return "arabic"
    if m.group("paren"):
        return "paren"
    s = m.group("lower")
    if re.fullmatch(r"[ivx]+", s) and not (len(s) == 1 and last.get("letter-lc") == chr(ord(s) - 1)):
        return "roman-lc"
    return "letter-lc" if len(s) == 1 else "roman-lc"
COVER_ROLE_RE = re.compile(
    r"^(Appellants?|Respondents?|Interveners?|Intervenors?|Applicants?|Defendants?|Plaintiffs?"
    r"|Appelant(e|s|es)?|Intimé(e|s|es)?|Intervenant(e|s|es)?|Requérant(e|s|es)?)$")


def _has_margin(st: str) -> bool:
    m = re.search(r"margin-left:(-?[\d.]+)", st)
    return m is not None and float(m.group(1)) > 0


def _oldest_para_style(root: Tag) -> str | None:
    """On the oldest pages, the style (indent, line spacing) shared by most
    "12." paragraphs; quoted statute sections ("3. (1) ...") use another one."""
    counts: dict[str, int] = {}
    spacing: dict[str, int] = {}
    for p in root.find_all("p", class_="MsoNormal"):
        lh = _line_height(style(p))
        spacing[lh] = spacing.get(lh, 0) + 1
        if OLDEST_NUM_RE.match(p.get_text()):
            counts[style(p)] = counts.get(style(p), 0) + 1
    if not counts:
        return None
    st, n = max(counts.items(), key=lambda kv: kv[1])
    body_lh = max(spacing.items(), key=lambda kv: kv[1])[0]
    # numbered paragraphs share the body's line spacing; quoted lists
    # ("1. Privatization ...", single-spaced) do not
    return st if n >= 3 and _has_margin(st) and _line_height(st) == body_lh else None


def _line_height(st: str) -> str:
    m = re.search(r"line-height:([\d.]+pt)", st)
    return m.group(1) if m else ""


def _is_oldest_page(root: Tag) -> bool:
    """1980s/early-1990s pages (Oakes 1986, Morgentaler 1993): Section1, Section2 ...
    divs and nothing but MsoNormal paragraphs, numbered or not."""
    ps = root.find_all("p")
    if not ps or not root.find("div", class_=re.compile(r"^Section\d+$")):
        return False
    return sum("MsoNormal" in classes(p) for p in ps) >= 0.9 * len(ps)


def is_legacy(root: Tag) -> bool:
    if root.find("a", attrs={"name": PARA_ANCHOR_RE}) or root.find("p", class_="ParaNoNdepar-AltN"):
        return False
    return (any(LEGACY_NUM_RE.match(p.get_text()) for p in root.find_all("p", class_="1"))
            or _oldest_para_style(root) is not None or _is_oldest_page(root))


def _normalise_oldest(root: Tag) -> None:
    """Bring the oldest page shape to the Baker shape handled below."""
    for s in list(root.find_all(string=re.compile("\u2011\u2011"))):
        s.replace_with(s.replace("\u2011", "-"))     # "law ‑‑ Charter" -> "law -- Charter"
    para_style = _oldest_para_style(root)
    if para_style is None:
        return
    for p in root.find_all("p", class_="MsoNormal"):
        m = OLDEST_NUM_RE.match(p.get_text())
        if not m or style(p) != para_style:
            continue
        first = p.find(string=re.compile(r"\S"))
        if first is not None and first.strip().startswith(m.group(1) + "."):
            first.replace_with(first.replace(m.group(1) + ".", m.group(1), 1))
            p["class"] = ["1"]
    # "I" alone on a line, then the underlined title -> "I. Title" on one line
    for p in root.find_all("p", class_="MsoNormal"):
        num = block_text(p)
        if not re.fullmatch(r"[IVX]{1,6}|[A-Z]", num):
            continue
        nxt = p.find_next_sibling("p")
        while nxt is not None and not block_text(nxt):
            nxt = nxt.find_next_sibling("p")
        if nxt is None or len(block_text(nxt)) > 150 or not nxt.find("u", recursive=False):
            continue
        nxt.insert(0, NavigableString(num + ". "))
        p.decompose()


def normalise_legacy(root: Tag, soup: BeautifulSoup, log: list[str]) -> None:
    _normalise_oldest(root)
    # 1. one WordSection1 holding every section's content, in order
    sections = root.find_all("div", class_=re.compile(r"^(Word)?Section\d+$"))
    if len(sections) > 1:
        merged = soup.new_tag("div", attrs={"class": "WordSection1"})
        sections[0].insert_before(merged)
        for sec in sections:
            for child in list(sec.contents):
                merged.append(child.extract())
        for sec in sections:
            nxt = sec.next_sibling                 # page-break span between sections
            while nxt is not None and not (isinstance(nxt, Tag) and nxt.name == "div"):
                after = nxt.next_sibling
                if isinstance(nxt, Tag) and not nxt.get_text(strip=True):
                    nxt.decompose()
                nxt = after
            sec.decompose()
    body = root.select_one(".WordSection1") or root

    # 2. numbered paragraphs -> name="parN" anchor + paragraph class
    nums = 0
    first_para = None
    for p in body.find_all("p", class_="1"):
        m = LEGACY_NUM_RE.match(p.get_text())
        if not m:
            continue
        first_txt = p.find(string=True)            # "12" -> "[12]", as in newer judgments
        if first_txt is not None and first_txt.strip().startswith(m.group(1)):
            first_txt.replace_with(first_txt.replace(m.group(1), f"[{m.group(1)}]", 1))
        p.insert(0, soup.new_tag("a", attrs={"name": f"par{m.group(1)}"}))
        p["class"] = ["ParaNoNdepar-AltN"]
        # "Iacobucci J.  -" -> "Iacobucci J.  —" (judge's name run into the paragraph)
        for s in p.find_all(string=True)[:6]:
            new = JUDGE_DASH_RE.sub(r"\1\2—", s, count=1)
            if new != s:
                s.replace_with(new)
                break
        first_para = first_para or p
        nums += 1

    # 3. cover: split "Party .......... Role" lines, centre parties and separators
    lower = next((p for p in body.find_all("p") if LOWER_COURT_RE.match(block_text(p))), None)
    if lower is not None:
        for p in lower.find_all_previous("p"):
            txt = block_text(p)
            last = p.find_all("i", recursive=False)[-1:] or [None]
            role = last[0]
            if (p.find("b") and role is not None and COVER_ROLE_RE.match(block_text(role))
                    and txt != block_text(role)):
                new_p = soup.new_tag("p", attrs={"class": "MsoNormal",
                                                 "style": "text-align:center"})
                new_p.append(role.extract())
                p.insert_after(new_p)
                p["style"] = "text-align:center"
            elif p.find("b") and txt == block_text(p.find("b")) and not txt.startswith("Indexed"):
                p["style"] = "text-align:center"     # party (or intervener) without role
            elif txt.lower() in ("v.", "and", "et", "c."):
                p["style"] = "text-align:center"

    # 4. headings and block quotes in the reasons
    #    A heading is a short, unindented line that starts with a numbering
    #    label and is mostly underlined, italic or bold. Its level comes from
    #    the numbering style; the original underline/italic/bold is dropped so
    #    every heading of a level looks the same (the Word/CSS heading style
    #    supplies the formatting). Known case/statute names inside are
    #    re-tagged later by tag_known_names_in_headings().
    heads = quotes = 0
    order: list[str] = []                      # numbering styles in order of first use
    last: dict[str, str] = {}
    start = first_para                         # unnumbered judgments: from the reasons' first line
    if start is None:
        start = next((p for p in body.find_all("p") if REASONS_START_RE.match(block_text(p))), None)
    for p in (start.find_all_next("p", class_="MsoNormal") if start is not None else []):
        txt = block_text(p)
        st = style(p)
        if not txt:
            continue
        indented = _has_margin(st)
        sentence = re.search(r"[.;:,]$", txt) is not None
        # outermost emphasis (on the oldest pages it sits inside a <span>)
        emph = [t for t in p.find_all(["u", "i", "b"])
                if t.find_parent(["u", "i", "b"]) is None
                or t.find_parent(["u", "i", "b"]).find_parent("p") is not p]
        m = LEGACY_HEADING_RE.match(txt)
        if not m or len(txt) > 150 or "text-align:center" in st:
            u_len = sum(len(block_text(t)) for t in emph if t.name == "u")
            if (m is None and not indented and len(txt) <= 80 and not sentence
                    and "text-align:center" not in st and u_len >= 0.9 * len(txt)):
                kind = "plain"                 # "Introduction", fully underlined, no label
            else:
                if indented:
                    p["class"] = ["Citation-AltC"]
                    quotes += 1
                continue
        else:
            rest = max(1, len(txt) - len(m.group(0)) + 1)
            emph_len = sum(len(block_text(t)) for t in emph)
            # "(a) <u>Ontario Provincial Court</u> (<i>R. v. Oakes</i> ...)": title emphasised from the start
            label_end = p.find(string=re.compile(r"\S"))
            after = label_end.find_next(string=re.compile(r"\S")) if label_end is not None else None
            if label_end is not None and norm(label_end) != norm(m.group(0))[:-1].strip():
                after = None                   # label and title share a text node
            def _starts(names):
                if after is None:
                    return False
                par = after.find_parent(names)
                return par is not None and par.find_parent("p") is p
            starts_u = _starts("u")
            starts_emph = _starts(["u", "i", "b"])
            if indented:
                # indented: a heading only if short, emphasised from the start and not a
                # sentence; otherwise a quote (statute section, numbered list ...)
                if not (starts_emph and len(txt) <= 80 and not sentence and emph_len >= 0.6 * rest):
                    p["class"] = ["Citation-AltC"]
                    quotes += 1
                    continue
            elif not starts_u and emph_len < 0.5 * rest:
                continue
            kind = _heading_kind(m, last)
            last[kind] = (m.group("upper") or m.group("lower") or "")
        if kind not in order:
            order.append(kind)
        level = min(order.index(kind), len(HEADING_CLASSES) - 1)
        p["class"] = [HEADING_CLASSES[level]]
        rest = len(txt)
        if m is not None and kind != "plain":
            rest = max(1, len(txt) - len(m.group(0)) + 1)
            # "(b)Ontario Court of Appeal" (no space in the source) -> "(b) Ontario ..."
            label = m.group(0)[:-1].strip()
            first = p.find(string=re.compile(r"\S"))
            if first is not None and str(first).lstrip().startswith(label):
                cut = len(first) - len(str(first).lstrip()) + len(label)
                if cut == len(first) or not first[cut].isspace():
                    first.replace_with(first[:cut] + " " + first[cut:])
        italic_len = sum(len(block_text(t)) for t in emph if t.name == "i")
        for t in emph:                         # heading-wide emphasis only
            if t.name in ("u", "b") or italic_len >= 0.5 * rest:
                t.unwrap()
        heads += 1
    log.append(f"older page format: {len(sections)} sections merged, {nums} numbered "
               f"paragraphs, {heads} headings, {quotes} quoted blocks")


def convert_dashes(root: Tag) -> int:
    """Typewriter dashes in older judgments: "1998--99" -> en dash "1998–99";
    any other "--" (or "---") -> em dash, keeping the spacing as published:
    "Immigration -- Children" -> "Immigration — Children"."""
    n = 0
    for s in list(root.find_all(string=True)):
        if "--" not in s or isinstance(s, Comment):
            continue
        new = re.sub(r"(?<=\d)--(?=\d)", "–", str(s))
        new = re.sub(r"-{2,3}", "—", new)
        n += 1
        s.replace_with(new)
    return n


def tag_known_names_in_headings(root: Tag, soup: BeautifulSoup,
                                known: dict[str, set[str]]) -> None:
    """Older headings lose their heading-wide italics (see normalise_legacy);
    put back the italics and tag on names listed in Cases/Statutes Cited, so
    in "A. Stated Questions Under Section 83(1) of the Immigration Act" only
    "Immigration Act" is a statute."""
    names = [(n, ["case-name"]) for n in known["case"]] + \
            [(n, ["statute"]) for n in known["statute"]] + \
            [(n, ["statute", "treaty"]) for n in known["treaty"]]
    names = sorted(((n, c) for n, c in names if len(n) > 3), key=lambda x: -len(x[0]))
    if not names:
        return
    for h in root.find_all(["h2", "h3", "h4", "h5"]):
        for s in list(h.find_all(string=True)):
            if s.find_parent("i") is not None:
                continue
            for name, cls in names:
                i = str(s).find(name)
                if i < 0:
                    continue
                before, after = str(s)[:i], str(s)[i + len(name):]
                tag = soup.new_tag("i", attrs={"class": cls})
                tag.string = name
                s.replace_with(tag)
                if before:
                    tag.insert_before(NavigableString(before))
                if after:
                    tag.insert_after(NavigableString(after))
                break


def reference_text(root: Tag) -> dict[str, str]:
    """Text of numbered paragraphs and footnotes, used to verify no wording changes."""
    ref: dict[str, str] = {}
    for a in root.find_all("a", attrs={"name": PARA_ANCHOR_RE}):
        p = a.find_parent("p")
        # the court's site also anchors section numbers inside quoted statutes
        # ("[239] (2) In order to ..."): those are quotes, not paragraphs
        if p is not None and not any(c.startswith("Citation") for c in classes(p)):
            ref[f"para {a['name'][3:]}"] = block_text(p)   # number from name="parN"
    for div in root.select("div[id^=ftn]"):
        ref[f"footnote {div['id']}"] = block_text(div)
    return ref


# --------------------------------------------------------------------------
# Removal of authorities, counsel, solicitors
# --------------------------------------------------------------------------

COVER_ROLE_LABELS = {"interveners", "intervener", "intervenors", "intervenor",
                     "intervenants", "intervenantes", "intervenant", "intervenante"}
COVER_SEPARATORS = {"- and -", "- et -", "and", "et"}
PRESENT_RE = re.compile(r"^(Present|Présents?|Présentes?)\s*:", re.I)
RUNNING_HEAD_CLASSES = ("SCCAppellantForRunningHeadChar", "SCCRespondentForRunningHeadChar")


LOWER_COURT_RE = re.compile(r"^(on\s+appeals?\s+from|en\s+appel\s+d|on\s+appeal\s+de)", re.I)


def mark_lower_court(body: Tag) -> None:
    """The "on appeal from ..." line has its own Word class in English
    judgments but is plain MsoNormal in French ones; give both the same class."""
    if body.find("p", class_="SCCLowerCourtNameLowercase"):
        return
    for p in body.find_all("p"):
        txt = block_text(p)
        if LOWER_COURT_RE.match(txt) and len(txt) < 200:
            p["class"] = ["SCCLowerCourtNameLowercase"]
            return


def flatten_cover_tables(body: Tag, soup: BeautifulSoup) -> None:
    """Newer judgments put the whole cover page in one layout table (header,
    citation row, parties, coram, reasons row, spacer rows). Turn it into the
    same shape as older ones: single-cell rows become ordinary paragraphs,
    rows with two or more non-empty cells become a two-column table, empty
    rows/cells and spacer tables are dropped."""
    tables = []
    for el in body.find_all(recursive=False):      # cover tables come before the
        if "SCCLowerCourtNameLowercase" in classes(el):   # "on appeal from" line
            break
        if el.name == "table":
            tables.append(el)
    for table in tables:
        out: list[Tag] = []
        for tr in table.find_all("tr"):
            if tr.find_parent("table") is not table:
                continue
            cells = [td for td in tr.find_all(["td", "th"], recursive=False)
                     if td.get_text(strip=True)]
            if len(cells) == 1:
                out.extend(c for c in cells[0].contents if isinstance(c, Tag))
            elif len(cells) >= 2:
                new_tr = soup.new_tag("tr")
                for td in cells:
                    new_tr.append(td.extract())
                if out and out[-1].name == "table" and out[-1].get("data-rows"):
                    out[-1].append(new_tr)         # consecutive rows stay in one table
                else:
                    new_t = soup.new_tag("table", attrs={"data-rows": "1"})
                    new_t.append(new_tr)
                    out.append(new_t)
                continue
            if out and out[-1].name == "table":
                out[-1].attrs.pop("data-rows", None)   # a single-cell row ends the run
        for el in out:
            el.attrs.pop("data-rows", None)
            table.insert_before(el.extract())
        table.decompose()


def trim_front_matter(body: Tag, log: list[str]) -> None:
    """Shorten the front matter to the cover, the lower-court line and the headnote:
    drops the intervener list on the cover, the repeated style of cause
    (running head ... "Present:"), and the catchwords."""
    removed = 0
    # 1. interveners on the cover page
    label = next((p for p in body.find_all("p")
                  if block_text(p).lower() in COVER_ROLE_LABELS), None)
    if label is not None:
        doomed = [label]
        prev = label.find_previous_sibling()
        for _ in range(80):
            if prev is None:
                break
            doomed.append(prev)
            if block_text(prev).lower() in COVER_SEPARATORS:
                break
            prev = prev.find_previous_sibling()
        if doomed and block_text(doomed[-1]).lower() in COVER_SEPARATORS:
            for t in doomed:
                t.decompose()
                removed += 1

    # 2. second style of cause: running head through "Present:"
    start = next((p for p in body.find_all("p")
                  if block_text(p) and (p.find(class_=list(RUNNING_HEAD_CLASSES))
                                        or any(c.startswith("SCCLsoc") for c in classes(p)))),
                 None)
    if start is not None:
        end = next((p for p in start.find_all_next("p") if PRESENT_RE.match(block_text(p))), None)
        if end is not None:
            node = start
            while node is not None:
                nxt = node.find_next_sibling()
                stop = node is end
                node.decompose()
                removed += 1
                if stop:
                    break
                node = nxt

    # 3. catchwords ("Administrative law — Judicial review — ...")
    lower = body.find("p", class_="SCCLowerCourtNameLowercase")
    if lower is not None:
        node = lower.find_next_sibling("p")
        while node is not None:
            txt = block_text(node)
            parts = re.split(r" (?:—|--) ", txt)      # older judgments use "--"
            if not txt:
                node = node.find_next_sibling("p")
                continue
            if len(parts) >= 3 and len(parts[0]) <= 60:
                nxt = node.find_next_sibling("p")
                node.decompose()
                removed += 1
                node = nxt
            else:
                break
    log.append(f"front matter: removed {removed} element(s)")


CASE_SECTION = ("cases cited", "jurisprudence", "jurisprudence citée", "authorities cited")
TREATY_SECTION = ("treaties and other international instruments",
                  "traités et autres instruments internationaux")
STATUTE_SECTION = ("statutes and regulations cited", "statutes cited", "regulations cited",
                   "rules cited", "legislation cited", "lois et règlements cités",
                   "lois citées", "règlements cités", "règles citées")


def _clean_name(text: str) -> str:
    return _hy(text).strip(" ,;:.").rstrip(",")


def _italic_runs(p: Tag) -> list[str]:
    """Italic text in a paragraph, joining italics split across tags
    (<i>Bell</i><i> Canada v. ...</i> -> "Bell Canada v. ...")."""
    runs, cur = [], []
    for s in p.find_all(string=True):
        if s.find_parent("i") is not None and s.find_parent("i").find_parent("p") is p:
            cur.append(str(s))
        elif cur and not str(s).strip():
            cur.append(str(s))          # whitespace between two italic pieces
        else:
            if cur:
                runs.append("".join(cur))
            cur = []
    if cur:
        runs.append("".join(cur))
    return [r for r in (_clean_name(x) for x in runs) if r]


def harvest_authorities(body: Tag) -> dict[str, set[str]]:
    """Read the Cases Cited / Statutes Cited / Treaties lists before they are
    removed: every name listed there is a known case, statute or treaty, which
    makes the tagging in the judgment more reliable."""
    known: dict[str, set[str]] = {"case": set(), "statute": set(), "treaty": set()}
    kind = None
    for p in body.find_all("p"):
        txt = block_text(p).lower().rstrip(":")
        if txt in CASE_SECTION:
            kind = "case"
            continue
        if txt in STATUTE_SECTION:
            kind = "statute"
            continue
        if txt in TREATY_SECTION:
            kind = "treaty"
            continue
        if txt in CITED_HEADINGS:              # Authors Cited etc.
            kind = None
            continue
        if kind is None:
            continue
        if PROCEDURAL_RE.match(block_text(p)):
            break
        for name in _italic_runs(p):
            if kind == "case" and not FULL_CASE_RE.search(name):
                continue                       # skip "ibid.", "per", stray italics
            if len(name) > 3:
                known[kind].add(name)
    return known


def remove_authorities_and_counsel(body: Tag, log: list[str]) -> None:
    blocks = [p for p in body.find_all("p")]

    start = next((p for p in blocks
                  if block_text(p).lower().rstrip(":") in CITED_HEADINGS), None)
    procedural = None
    if start is not None:
        procedural = next((p for p in start.find_all_next("p")
                           if PROCEDURAL_RE.match(block_text(p))), None)
        removed = 0
        node = start
        while node is not None and node is not procedural:
            nxt = node.find_next_sibling()
            if isinstance(node, Tag):
                if procedural is None and node.find(class_=re.compile("SCCCounsel")):
                    break  # fallback: stop at first counsel paragraph
                node.decompose()
                removed += 1
            node = nxt
        log.append(f"authorities block: removed {removed} element(s)")
    else:
        log.append("authorities block: not found")

    # Counsel: everything between the procedural line (or the end of the
    # authorities block) and the paragraph that opens the reasons.
    reasons = next((p for p in body.find_all("p")
                    if REASONS_START_RE.match(block_text(p))), None)
    anchor = procedural
    if anchor is None:
        first_counsel = body.find(class_=re.compile("SCCCounsel"))
        anchor = first_counsel.find_parent("p").find_previous_sibling() if first_counsel else None
    removed = 0
    if anchor is not None and reasons is not None:
        node = anchor.find_next_sibling()
        while node is not None and node is not reasons:
            nxt = node.find_next_sibling()
            node.decompose()
            removed += 1
            node = nxt
    # Any stray counsel paragraphs left elsewhere
    for span in body.find_all(class_=re.compile("SCCCounsel(Name|PartyRole|Separator)")):
        p = span.find_parent("p")
        if (p is not None and p.parent is not None and not p.find("a", attrs={"name": PARA_ANCHOR_RE})
                and not REASONS_START_RE.match(block_text(p))):
            p.decompose()
            removed += 1
    log.append(f"counsel: removed {removed} paragraph(s)")

    removed = 0
    for p in body.find_all("p"):
        if p.parent is None:
            continue
        if "SCCLawFirm" in classes(p) or SOLICITOR_RE.match(block_text(p)):
            p.decompose()
            removed += 1
    log.append(f"solicitors: removed {removed} paragraph(s)")


# --------------------------------------------------------------------------
# Links, footnotes, spans, attributes
# --------------------------------------------------------------------------

def convert_footnotes(root: Tag, soup: BeautifulSoup) -> None:
    for a in root.find_all("a", href=re.compile(r"^#_ftn\d")):
        sup = soup.new_tag("sup", attrs={"class": "fn-ref", KEEP_ATTR: "1"})
        sup.string = norm(a.get_text())
        a.replace_with(sup)
    for a in root.find_all("a", href=re.compile(r"^#_ftnref\d")):
        span = soup.new_tag("span", attrs={"class": "fn-num", KEEP_ATTR: "1"})
        span.string = norm(a.get_text())
        a.replace_with(span)
    for div in root.find_all("div", id=re.compile(r"^ftn\d+$")):
        div.attrs = {"class": ["footnote"], "id": div["id"], KEEP_ATTR: "1"}


def unwrap_links(root: Tag) -> None:
    for a in root.find_all("a"):
        if PARA_ANCHOR_RE.match(a.get("name") or ""):
            p = a.find_parent("p")
            if p is not None and not p.get("id"):
                p["id"] = f"para-{a['name'][3:]}"
        a.unwrap()


def simplify_spans(root: Tag, soup: BeautifulSoup) -> None:
    # Hyperlink styling (underline/superscript) that only decorated a link
    for span in root.find_all("span", class_="MsoHyperlink"):
        for t in span.find_all(["u", "sup"]):
            if not t.get(KEEP_ATTR):
                t.unwrap()
    for span in root.find_all("span"):
        if span.get(KEEP_ATTR):
            continue
        cls = set(classes(span))
        st = style(span)
        if cls & PARTY_ROLE_SPAN_CLASSES:
            span.attrs = {"class": ["party-role"], KEEP_ATTR: "1"}
        elif "CitationCar" in cls and norm(span.get_text()) in ("Held", "Arrêt"):
            span.name = "b"          # "Held:" / "Arrêt :" label in the headnote
            span.attrs = {}
        elif cls & SMALLCAPS_SPAN_CLASSES or "font-variant:small-caps" in st:
            if span.get_text(strip=True):
                span.attrs = {"class": ["sc"], KEEP_ATTR: "1"}
            else:
                span.unwrap()
        else:
            span.unwrap()
    for t in root.find_all(["font", "small"]):
        t.unwrap()


def map_blocks(root: Tag, soup: BeautifulSoup) -> None:
    for p in root.find_all("p"):
        cls = classes(p)
        new_name, new_cls = "p", ""
        for c in cls:
            if c in HEADING_MAP:
                new_name = HEADING_MAP[c]
                break
            if c in P_CLASS_MAP:
                new_cls = P_CLASS_MAP[c]
                break
        st = style(p)
        if new_name == "p" and "text-align:center" in st:
            new_cls = (new_cls + " center").strip()
        pid = p.get("id")
        p.attrs = {}
        p.name = new_name
        if new_cls:
            p["class"] = new_cls.split()
        if pid:
            p["id"] = pid
    for t in root.find_all(True):
        if t.name in ("p", "h2", "h3", "h4", "h5") or t.get(KEEP_ATTR):
            continue
        t.attrs = {}
    for t in root.find_all(["table"]):
        t["class"] = ["cover"]


# --------------------------------------------------------------------------
# Whitespace / empty element cleanup
# --------------------------------------------------------------------------

def merge_adjacent(root: Tag, name: str) -> None:
    """<i>Citizenship</i><i> Act</i> -> <i>Citizenship Act</i> (also across pure whitespace)."""
    changed = True
    while changed:
        changed = False
        for t in root.find_all(name):
            if t.parent is None:
                continue
            nxt = t.next_sibling
            gap = None
            if isinstance(nxt, NavigableString) and not nxt.strip():
                gap, nxt = nxt, nxt.next_sibling
            if isinstance(nxt, Tag) and nxt.name == name and nxt.attrs == t.attrs:
                if gap is not None:
                    t.append(gap.extract())
                for child in list(nxt.contents):
                    t.append(child.extract())
                nxt.decompose()
                changed = True


def join_split_case_names(root: Tag) -> int:
    """<i>Attorney-General v</i>. <i>De Keyser’s Royal Hotel</i> -> one italic run
    (older pages leave the period after "v"/"c" outside the italics, which
    split the case name in two). Only formatting moves; the text is the same."""
    n = 0
    for t in root.find_all("i"):
        if t.parent is None or not re.search(r"(?:^|\s)(?:v|c|vs)$", t.get_text()):
            continue
        dot = t.next_sibling
        nxt = dot.next_sibling if isinstance(dot, NavigableString) else None
        if (isinstance(dot, NavigableString) and re.fullmatch(r"\.\s*", str(dot))
                and isinstance(nxt, Tag) and nxt.name == "i"):
            t.append(dot.extract())
            for child in list(nxt.contents):
                t.append(child.extract())
            nxt.decompose()
            n += 1
    return n


def unwrap_whitespace_inline(root: Tag) -> None:
    for t in root.find_all(INLINE):
        if t.parent is None or t.get(KEEP_ATTR) and t.get_text(strip=True):
            continue
        if not t.get_text().strip("\xa0 \t\r\n"):
            t.unwrap()
    # nested identical formatting: <sup><sup>x</sup></sup>, <u><u>..
    for name in ("sup", "u", "i", "b"):
        for t in root.find_all(name):
            if t.parent is not None and t.parent.name == name and len(t.parent.contents) == 1:
                t.unwrap()


def normalise_whitespace(root: Tag) -> None:
    for s in root.find_all(string=True):
        if isinstance(s, Comment):
            continue
        new = s.replace("\r", " ").replace("\n", " ").replace("\t", " ")
        new = WS_RUN.sub(" ", new)
        if new != s:
            s.replace_with(new)
    root.smooth()
    # Trim leading/trailing whitespace inside blocks
    for blk in root.find_all(["p", "h2", "h3", "h4", "h5", "td", "div", "li"]):
        texts = [s for s in blk.find_all(string=True) if s.strip(" \xa0")]
        if texts:
            first = texts[0]
            for s in blk.find_all(string=True):  # whitespace before first text
                if s is first:
                    break
                s.extract()
            if first.lstrip(" \xa0") != first:
                first.replace_with(first.lstrip(" \xa0"))
            texts = [s for s in blk.find_all(string=True) if s.strip(" \xa0")]
            last = texts[-1]
            for s in reversed(blk.find_all(string=True)):
                if s is last:
                    break
                s.extract()
            if last.rstrip(" \xa0") != last:
                last.replace_with(last.rstrip(" \xa0"))
    # Single spaces between adjacent text pieces that now double up
    for s in root.find_all(string=True):
        nxt = s.next_element
        if isinstance(nxt, NavigableString) and s.endswith(" ") and nxt.startswith(" "):
            nxt.replace_with(nxt.lstrip(" "))


def remove_empty(root: Tag) -> None:
    changed = True
    while changed:
        changed = False
        for t in root.find_all(["p", "span", "i", "b", "u", "sup", "sub", "div",
                                "table", "tbody", "tr", "td", "h2", "h3", "h4", "h5"]):
            if t.parent is None:
                continue
            if not t.get_text().strip(" \xa0\t\r\n") and not t.find(["hr", "br"]):
                t.decompose()
                changed = True
    # Leading/trailing <br> inside blocks
    for blk in root.find_all(["p", "td"]):
        while blk.contents and (getattr(blk.contents[-1], "name", None) == "br"
                                or (isinstance(blk.contents[-1], NavigableString)
                                    and not blk.contents[-1].strip())):
            blk.contents[-1].extract()
        while blk.contents and getattr(blk.contents[0], "name", None) == "br":
            blk.contents[0].extract()
    # Strip whitespace-only text nodes between block elements
    for s in root.find_all(string=True):
        if not s.strip() and s.parent is not None and s.parent.name in (
                "div", "body", "table", "tbody", "tr", "td", "blockquote"):
            s.extract()


# --------------------------------------------------------------------------
# Tagging: paragraph numbers, case names, statutes, provisions
# --------------------------------------------------------------------------

def align_reasons_table(root: Tag, soup: BeautifulSoup) -> None:
    """Cover table "Joint Reasons for Judgment: (paras. 1 to 197) | judges":
    one row per set of reasons, label and paragraph range on one line, so each
    line sits level with its judges. Adjacent reasons tables are merged."""
    def groups_of(left: list[Tag]) -> list[list[Tag]]:
        groups: list[list[Tag]] = []
        for p in left:
            if p.find("b"):
                groups.append([p])
            elif groups:
                groups[-1].append(p)
            else:
                return []
        return groups

    for table in root.find_all("table"):
        done = False
        for tr in list(table.find_all("tr")):
            tds = tr.find_all("td", recursive=False)
            if len(tds) != 2:
                continue
            left = tds[0].find_all("p", recursive=False)
            right = tds[1].find_all("p", recursive=False)
            groups = groups_of(left)
            if (not groups or len(groups) != len(right)
                    or any(len(g) < 2 or not block_text(g[1]).startswith("(") for g in groups)):
                continue
            for grp, judge in zip(groups, right):
                new_tr = soup.new_tag("tr")
                a, b = soup.new_tag("td"), soup.new_tag("td")
                first = grp[0].extract()          # "Reasons ...: (paras. 1 to 113)"
                for extra in grp[1:]:
                    first.append(NavigableString(" "))
                    for child in list(extra.contents):
                        first.append(child.extract())
                    extra.decompose()
                a.append(first)
                b.append(judge.extract())
                new_tr.append(a)
                new_tr.append(b)
                tr.insert_before(new_tr)
            tr.decompose()
            done = True
        if done:
            table["class"] = ["cover", "reasons"]

    for table in root.find_all("table", class_="reasons"):   # merge neighbours
        if table.parent is None:
            continue
        nxt = table.find_next_sibling()
        while nxt is not None and nxt.name == "table" and "reasons" in classes(nxt):
            body = table.find("tbody") or table
            for tr in nxt.find_all("tr"):
                body.append(tr.extract())
            after = nxt.find_next_sibling()
            nxt.decompose()
            nxt = after


AUTHOR_TEXT_RE = re.compile(
    r"^\s*((?:The\s+Chief\s+Justice|[A-Z][\w'’\-]+(?:(?:,\s*|\s+and\s+)[A-Z][\w'’\-]+)*"
    r"\s+(?:C\.J\.(?:C\.)?|JJ?\.(?:A\.)?))\s*—)")


def bold_authors(root: Tag, soup: BeautifulSoup) -> None:
    """Bold the justice(s) delivering each set of reasons (formatting only):
    a stand-alone line such as "Karakatsanis J. —" / "La juge Côté —", or the
    names run into the first paragraph: "[1] The Chief Justice and ... JJ. — ..."."""
    for p in root.find_all("p"):                 # oldest pages: "Sopinka J. —" as a plain line
        prev = p.find_previous_sibling("p")
        if (not classes(p) and prev is not None and REASONS_START_RE.match(block_text(prev))
                and AUTHOR_TEXT_RE.fullmatch(block_text(p))):
            p["class"] = ["judge"]
        elif (not classes(p) and prev is not None and REASONS_START_RE.match(block_text(prev))):
            # 1970s pages: "RITCHIE J.—This is an appeal ..." run into the paragraph
            first = p.contents[0] if p.contents else None
            m = AUTHOR_TEXT_RE.match(first) if isinstance(first, NavigableString) else None
            if m:
                b = soup.new_tag("b")
                b.string = m.group(1)
                rest = first[m.end(1):]
                first.replace_with(b)
                b.insert_after(NavigableString(rest))
    for p in root.find_all("p", class_="judge"):
        txt = block_text(p)
        if txt.endswith("—") and len(txt) < 200 and not p.find("b"):
            b = soup.new_tag("b")
            for ch in list(p.contents):
                b.append(ch.extract())
            p.append(b)
    for p in root.find_all("p", class_="para"):
        num = p.find("span", class_="para-num", recursive=False)
        if num is None:
            continue
        names, node = [], num.next_sibling
        while node is not None:
            if isinstance(node, NavigableString) and not node.strip():
                node = node.next_sibling
            elif isinstance(node, Tag) and node.name == "span" and "sc" in classes(node):
                names.append(node)
                node = node.next_sibling
            else:
                break
        dash = re.compile(r"^\.?\s*(—|--|-\s)")         # older pages: "J. --" or "J.  -"
        if not names and isinstance(node, NavigableString):
            # oldest pages: plain "Estey J.—..." / "The Chief Justice—..."
            m = AUTHOR_TEXT_RE.match(node)
            if m:
                b = soup.new_tag("b")
                b.string = m.group(1)
                lead, tail = node[:m.start(1)], node[m.end(1):]
                node.replace_with(b)
                b.insert_before(NavigableString(lead or " "))
                b.insert_after(NavigableString(tail))
            continue
        if names and (isinstance(node, NavigableString) and dash.match(node.lstrip())
                      or re.search(r"(—|--|-)$", block_text(names[-1]))):
            for sp in names:
                sp.name, sp.attrs = "b", {}
    merge_adjacent(root, "b")


def tag_paragraph_numbers(root: Tag, soup: BeautifulSoup) -> None:
    for p in root.find_all("p", class_="para"):
        first = p.contents[0] if p.contents else None
        if isinstance(first, NavigableString):
            m = re.match(r"\s*(\[\d+\]|\d+(?=\s))\s*", first)   # older pages: no brackets
            if m:
                span = soup.new_tag("span", attrs={"class": "para-num"})
                span.string = m.group(1)
                rest = first[m.end():]
                first.replace_with(span)
                span.insert_after(NavigableString(" " + rest if rest else " "))


def _hy(text: str) -> str:
    return norm(text).replace("\u2011", "-").replace("\u2010", "-")


def _tokens(text: str) -> list[str]:
    out = []
    for t in _hy(text).split(" "):
        t = t.strip(",;:“”\"'’()«»\xa0")
        if t.endswith(".") and len(t) > 3 and t[:-1].isalpha() and not t[:-1].isupper():
            t = t[:-1]  # sentence-final full stop: "Dunsmuir."
        if t:
            out.append(t)
    return out


def _looks_like_journal(i: Tag) -> bool:
    """(2014), 74 <i>Labour</i> 199  -> italic is a periodical title."""
    prev, nxt = i.previous_sibling, i.next_sibling
    return (isinstance(prev, NavigableString) and re.search(r"\d\s*$", prev) is not None
            and isinstance(nxt, NavigableString) and re.match(r"\s*(\(\d|\d)", nxt) is not None)


def classify_italics(root: Tag, known: dict[str, set[str]] | None = None) -> dict[str, int]:
    items = root.find_all("i")
    counts = {"case-name": 0, "statute": 0}
    known = known or {"case": set(), "statute": set(), "treaty": set()}

    # 0. names listed in the Cases / Statutes / Treaties Cited sections
    case_vocab: set[str] = set()
    party_names: set[str] = set()
    for name in known["case"]:
        case_vocab.update(_tokens(name))
        for part in re.split(r"\s+(?:v\.?|c\.)\s+", name):
            party_names.add(part.strip(" ,"))
    for i in items:
        name = _clean_name(i.get_text())
        if name in known["case"]:
            i["class"] = ["case-name"]
        elif name in known["statute"]:
            i["class"] = ["statute"]
        elif name in known["treaty"]:
            i["class"] = ["statute", "treaty"]

    # 1. full case names and statutes
    for i in items:
        if i.get("class"):
            continue
        txt = norm(i.get_text())
        # skip empty italics, whole italic catchword/headnote lines and
        # italicised emphasis sentences
        if not txt or len(txt) > 220 or " — " in txt or " -- " in txt:
            continue
        if FULL_CASE_RE.search(txt):
            i["class"] = ["case-name"]
            case_vocab.update(_tokens(txt))
            for part in re.split(r"\s+(?:v\.?|c\.)\s+", _hy(txt)):
                party_names.add(part.strip(" ,"))
        elif ": " in txt or " : " in txt:
            continue                 # "Book Title: Subtitle" (statutes listed in Statutes Cited were tagged above)
        elif STATUTE_RE.search(txt) and not txt.lower().startswith(
                ("minutes of", "sullivan", "procès-verbaux", "procès‑verbaux", "débats")):
            i["class"] = ["statute"]
        elif TREATY_RE.search(txt):
            i["class"] = ["statute", "treaty"]

    # 2. defined short forms: X (“Y”) -> Y gets X's class
    defined: dict[str, list[str]] = {}
    for i in items:
        if i.get("class"):
            continue
        prev = i.previous_sibling
        if isinstance(prev, NavigableString) and re.search(r"\(\s*[“\"«]\s*$", prev):
            owner = prev.find_previous_sibling("i")
            if owner is not None and owner.get("class"):
                i["class"] = list(owner["class"])
                defined[norm(i.get_text())] = list(owner["class"])

    # 3. short case names (Dunsmuir, Alberta Teachers, Khosa ...) and
    #    re-uses of defined short forms (CHRC, FMIOA ...)
    for i in items:
        if i.get("class"):
            continue
        txt = norm(i.get_text())
        if txt in defined:
            i["class"] = list(defined[txt])
            continue
        if not txt or txt.lower().rstrip(".:,") in NON_CASE or not txt[0].isupper():
            continue
        if len(txt) > 120 or _looks_like_journal(i):
            continue
        if _hy(txt).rstrip(".") in party_names:      # Lee, Dr. Q, Hitti
            i["class"] = ["case-name"]
            continue
        toks = _tokens(txt)
        if not toks:
            continue
        ok = all(t in case_vocab or t in CONNECTORS or re.fullmatch(r"\d{4}", t)
                 for t in toks)
        distinctive = any(t in case_vocab and t not in GENERIC_TOKENS
                          and len(re.sub(r"[^A-Za-zÀ-ÿ]", "", t)) >= 4 for t in toks)
        if ok and distinctive:
            i["class"] = ["case-name"]

    for i in items:
        c = i.get("class") or []
        if "case-name" in c:
            counts["case-name"] += 1
        elif "statute" in c:
            counts["statute"] += 1
    return counts


def tag_provisions(root: Tag, soup: BeautifulSoup) -> int:
    n = 0
    for s in list(root.find_all(string=True)):
        if s.parent is None or s.find_parent(class_=["provision", "case-name"]):
            continue
        text = str(s)
        matches = list(PROVISION_RE.finditer(text))
        if not matches:
            continue
        pieces, pos = [], 0
        for m in matches:
            if m.start() > pos:
                pieces.append(NavigableString(text[pos:m.start()]))
            span = soup.new_tag("span", attrs={"class": "provision"})
            span.string = m.group(0)
            pieces.append(span)
            pos = m.end()
            n += 1
        if pos < len(text):
            pieces.append(NavigableString(text[pos:]))
        for piece in pieces:
            s.insert_before(piece)
        s.extract()
    return n


# --------------------------------------------------------------------------
# Verification
# --------------------------------------------------------------------------

def _cmp_norm(text: str) -> str:
    """Comparison form: ignores whitespace, [brackets] added around an older
    paragraph number, and the "--" -> en/em dash conversion."""
    text = re.sub(r"^\s*\[?(\d+)\]?", r"\1", text.replace("\xa0", " "))
    text = re.sub(r"[-–—]+", "-", text)
    return re.sub(r"\s+", "", text)


def verify(before: dict[str, str], after_root: Tag) -> list[str]:
    after = {}
    for p in after_root.find_all("p", class_="para"):
        num = p.find("span", class_="para-num")
        if num:
            after[f"para {num.get_text().strip('[]')}"] = block_text(p)
    for div in after_root.find_all("div", class_="footnote"):
        after[f"footnote {div.get('id')}"] = block_text(div)
    problems = []
    for key, txt in before.items():
        if key not in after:
            problems.append(f"{key}: missing from output")
        elif _cmp_norm(txt) != _cmp_norm(after[key]):
            problems.append(f"{key}: text differs")
    return problems


# --------------------------------------------------------------------------
# Output
# --------------------------------------------------------------------------

DEFAULT_CSS = """
/* Single-column reading layout (the Word file keeps its two columns) */
body { font-family: Garamond, "EB Garamond", Georgia, "Times New Roman", serif; font-size: 18px;
       line-height: 1.5; color: #1a1a1a; background: #fff; max-width: 34em;   /* ~70 characters */
       margin: 0 auto; padding: 2.5em 1.25em 4em; }
p { margin: 0 0 .75em; text-align: left; hyphens: auto; -webkit-hyphens: auto; }
h1.title { font-size: 1.5em; line-height: 1.25; text-align: center; margin: 0 0 1em; }
h2, h3, h4, h5 { font-size: 1em; line-height: 1.35; margin: 1.75em 0 .5em; color: #000;
                 break-after: avoid; page-break-after: avoid; }
/* heading levels, same as the Word file: bold / bold italic / italic / italic */
h2 { font-weight: bold; font-style: normal; }
h3 { font-weight: bold; font-style: italic; }
h4, h5 { font-weight: normal; font-style: italic; }
p.para { position: relative; }
.para-num { position: absolute; left: -3.2em; width: 2.8em; text-align: right; font-weight: bold; }
p.quote, p.statute-text { font-size: .94em; margin-left: 2em; margin-right: 2em; }
p.judge { font-weight: bold; }
.sc { font-variant: normal; }

/* cover: parties centred with their role directly below */
p.center { text-align: center; }
p.cover-party { margin-bottom: 0; }
p.cover-role { margin-top: 0; }
p.lower-court { font-variant: small-caps; font-style: italic; margin-top: 1.5em; }
table.cover { width: 100%; border-collapse: collapse; font-size: .9em; margin: 1em 0; }
table.cover td { vertical-align: top; padding: .2em .75em .2em 0; }
table.cover td p { margin: 0; text-align: left; }

hr { border: 0; border-top: 1px solid #999; width: 33%; margin: 2.5em 0 1em; }
div.footnote p { font-size: .85em; }
.fn-ref { font-size: 75%; }

/* ---- Legal reference tagging (all colours: luminance <= 0.183 on white) ---- */
.case-name { color: #1d4e89; font-weight: bold; }
.statute   { color: #8a3b12; font-weight: bold; }
.statute.treaty { color: #6b3fa0; }
.provision { color: #2e6b30; font-weight: bold; }

/* page of the printed report where a new page begins: "[Page 103]" */
.page-ref { font-size: .93em; font-weight: bold; font-style: italic; color: #555; white-space: nowrap; }

/* narrow screens: paragraph numbers back in the line */
@media screen and (max-width: 42em) { .para-num { position: static; margin-right: .4em; } }
@media print {
  @page { size: letter; margin: 2cm 2.5cm; }
  body { font-size: 11pt; max-width: none; padding: 0; }
  p { text-align: justify; orphans: 3; widows: 3; }
}
"""

MAX_LUMINANCE = 0.183


def _luminance(hexcol: str) -> float:
    ch = [int(hexcol[i:i + 2], 16) / 255 for i in (0, 2, 4)]
    ch = [x / 12.92 if x <= 0.04045 else ((x + 0.055) / 1.055) ** 2.4 for x in ch]
    return 0.2126 * ch[0] + 0.7152 * ch[1] + 0.0722 * ch[2]


def check_css_contrast(css: str) -> list[str]:
    """Warn about any text colour lighter than MAX_LUMINANCE (borders excluded)."""
    bad = []
    for m in re.finditer(r"(?<![-\w])color\s*:\s*#([0-9a-fA-F]{3}|[0-9a-fA-F]{6})\b", css):
        h = m.group(1)
        h = "".join(c * 2 for c in h) if len(h) == 3 else h
        if _luminance(h) > MAX_LUMINANCE:
            bad.append(f"#{h} (luminance {_luminance(h):.3f})")
    return bad


def mark_cover_parties(root: Tag) -> None:
    """On the cover, tag each party name (bold, centred) and the role line under
    it ("Appellant", "Intimé" ...) so they can be kept together."""
    lower = root.find("p", class_="lower-court")
    if lower is None:
        return
    seps = {"and", "et", "- and -", "- et -", "v.", "c."}
    centred = lambda t: (t is not None and t.name == "p"
                         and "center" in (t.get("class") or []))
    for p in lower.find_previous_siblings("p"):
        nxt = p.find_next_sibling(["p", "table"])
        if (centred(p) and p.find("b") and centred(nxt) and not nxt.find("b")
                and block_text(nxt).lower() not in seps):
            p["class"] = list(p.get("class", [])) + ["cover-party"]
            nxt["class"] = list(nxt.get("class", [])) + ["cover-role"]


def wrap_judgment(root: Tag, soup: BeautifulSoup) -> None:
    """Put the "on appeal from" line and everything after it in <div class="judgment">
    (two columns in the stylesheet; to_docx.py unwraps it and uses a Word section)."""
    lower = root.find("p", class_="lower-court")
    if lower is None:
        return
    div = soup.new_tag("div", attrs={"class": "judgment"})
    lower.insert_before(div)
    node = lower
    while node is not None:
        nxt = node.next_sibling
        div.append(node.extract())
        node = nxt



def build_output(title: str, content: Tag, css: str | None, css_href: str | None,
                 lang: str = "en") -> str:
    out = BeautifulSoup(f"<!DOCTYPE html><html lang='{lang[:2]}'><head></head><body></body></html>",
                        "html.parser")
    head = out.head
    meta = out.new_tag("meta", attrs={"charset": "utf-8"})
    head.append(meta)
    t = out.new_tag("title")
    t.string = title
    head.append(t)
    if css_href:
        head.append(out.new_tag("link", attrs={"rel": "stylesheet", "href": css_href}))
    elif css:
        st = out.new_tag("style")
        st.string = css
        head.append(st)
    h1 = out.new_tag("h1", attrs={"class": "title"})   # same title line as the Word file
    h1.string = title
    out.body.append(h1)
    for child in list(content.contents):
        out.body.append(child.extract())
    for t in out.find_all(attrs={KEEP_ATTR: True}):
        del t[KEEP_ATTR]
    html = str(out)
    # light pretty-printing: one block per line
    html = re.sub(r"(</(?:p|h[2-5]|table|tr|div|hr)>|<hr/?>|<body>|</head>)", r"\1\n", html)
    html = re.sub(r"(<(?:p|h[2-5]|table|div)[ >])", r"\n\1", html)
    html = re.sub(r"\n{2,}", "\n", html)
    return html


def tag_css(colour: bool = True, bold: bool = True) -> str:
    """CSS that switches off the colour and/or bold of tagged case names,
    statutes and provisions (empty when both stay on)."""
    sel = ".case-name, .statute, .statute.treaty, .provision"
    out = []
    if not colour:
        out.append(f"{sel} {{ color: inherit; }}")
    if not bold:
        out.append(f"{sel} {{ font-weight: inherit; }}")
    return ("\n/* tagging options */\n" + "\n".join(out) + "\n") if out else ""



# --------------------------------------------------------------------------
# 1970s pages (e.g. Manitoba Fisheries, [1979] 1 S.C.R. 101): paragraphs in
# class "Para", quotes in "Citation1"/"Citation2", headnote in "Summary",
# catchwords in "Keywords", counsel in "Sollicitors", cover in "Metadata",
# and "[Page 102]" lines that cut paragraphs (even words) in two.
# --------------------------------------------------------------------------

PAGE_RE = re.compile(r"^\[\s*Page\s+(\d+)\s*\]$", re.I)
SENTENCE_END_RE = re.compile(r"[.:;?!…][\"”’)\]]*$")
REPORTED_CLASSES = ("Para", "Summary", "Citation1", "Citation2", "Sollicitors", "Keywords")
AUTHORITY_MARK_RE = re.compile(
    r",\s*(applied|followed|distinguished|referred to|considered|overruled|approved|"
    r"not followed|explained)\s*[;.]")


def is_reported_format(root: Tag) -> bool:
    return (root.find("p", class_="Para") is not None
            and root.find("p", class_=["Page", "Summary", "Sollicitors", "Metadata"]) is not None
            and root.find("p", class_="ParaNoNdepar-AltN") is None)


def _first_text(p: Tag):
    return p.find(string=re.compile(r"\S"))


def _last_text(p: Tag):
    found = [s for s in p.find_all(string=True) if s.strip()]
    return found[-1] if found else None


def _page_ref(soup: BeautifulSoup, num: str) -> Tag:
    t = soup.new_tag("span", attrs={"class": "page-ref", KEEP_ATTR: "1"})
    t.string = f"[Page {num}]"
    return t


def join_page_breaks(root: Tag, soup: BeautifulSoup) -> tuple[int, int]:
    """Remove the "[Page N]" lines. A paragraph cut by the page break is joined
    again ("conten-" + "tion" -> "contention"); the page number stays as a
    small marker where the new page begins, for pinpoint citations."""
    joined = marked = 0
    for pg in root.find_all("p", class_="Page"):
        m = PAGE_RE.match(block_text(pg))
        if not m:
            continue
        prev = pg.find_previous_sibling("p")
        nxt = pg.find_next_sibling("p")
        pg.decompose()
        if nxt is None:
            continue
        marker = _page_ref(soup, m.group(1))
        first = _first_text(nxt)
        last = _last_text(prev) if prev is not None else None
        starts_low = first is not None and re.match(r"\s*[a-z0-9(]", str(first))
        same = prev is not None and classes(prev) == classes(nxt)
        if same and last is not None and first is not None and (
                not SENTENCE_END_RE.search(str(last).rstrip()) or starts_low):
            lt, ft = str(last).rstrip(), str(first).lstrip()
            if lt.endswith("-") and starts_low and lt[-2:-1].isalpha():
                # word split by the page break: "conten-" + "tion of ..."
                word, _, rest = ft.partition(" ")
                last.replace_with(NavigableString(lt[:-1] + word))
                first.replace_with(NavigableString((" " + rest) if rest else ""))
                anchor = _last_text(prev)
                anchor.insert_after(marker)
                marker.insert_before(NavigableString(" "))
            else:
                last.replace_with(NavigableString(lt + " "))
                prev.append(marker)
                prev.append(NavigableString(" "))
            for child in list(nxt.contents):
                prev.append(child.extract())
            nxt.decompose()
            joined += 1
        else:
            nxt.insert(0, marker)
            marker.insert_after(NavigableString(" "))
        marked += 1
    return joined, marked


def normalise_reported(root: Tag, soup: BeautifulSoup, log: list[str],
                       full_front_matter: bool = False) -> None:
    joined, marked = join_page_breaks(root, soup)
    # cover: "Manitoba Fisheries Limited <i>Appellant;</i>" -> party / role lines
    for p in root.find_all("p", class_="Metadata"):
        italics = p.find_all("i")
        role = italics[-1] if italics else None
        role_txt = block_text(role).strip(" ;.,") if role is not None else ""
        if role is not None and COVER_ROLE_RE.match(role_txt) and block_text(p) != block_text(role):
            role.extract()
            role_p = soup.new_tag("p", attrs={"class": "MsoNormal", "style": "text-align:center"})
            role_i = soup.new_tag("i")
            role_i.string = role_txt
            role_p.append(role_i)
            b = soup.new_tag("b")
            for ch in list(p.contents):
                b.append(ch.extract())
            p.append(b)
            p["style"] = "text-align:center"
            p.insert_after(role_p)
        elif block_text(p).lower() in ("and", "v.", "et", "c."):
            p["style"] = "text-align:center"
    dropped = 0
    if not full_front_matter:
        for p in root.find_all("p", class_="Court"):            # "Supreme Court of Canada"
            p.decompose()
            dropped += 1
        for p in root.find_all("p", class_="Metadata"):
            if re.match(r"^Date\s*:", block_text(p)):           # repeats the judgment date
                p.decompose()
                dropped += 1
        for p in root.find_all("p", class_="Keywords"):         # catchwords
            p.decompose()
            dropped += 1
    # the cases-cited line at the end of the headnote gets the heading newer
    # pages have, so it is read and removed with the other authorities
    history = root.find("p", class_="History")
    if history is not None:
        cited = []
        prev = history.find_previous_sibling("p")
        while prev is not None and AUTHORITY_MARK_RE.search(block_text(prev)):
            cited.append(prev)
            prev = prev.find_previous_sibling("p")
        if cited:
            head = soup.new_tag("p", attrs={"class": "MsoNormal"})
            head.string = "Cases Cited"
            cited[-1].insert_before(head)
    for p in root.find_all("p", class_="Sollicitors"):          # counsel
        p.decompose()
    for p in root.find_all("p", class_="Citation2"):
        p["class"] = ["Citation2", "quote-nested"]
    log.append(f"reported page format: {joined} paragraphs rejoined across page breaks, "
               f"{marked} page markers, {dropped} front-matter lines dropped")


def clean(html: str, css: str | None = DEFAULT_CSS, css_href: str | None = None,
          full_front_matter: bool = False, colour: bool = True, bold: bool = True
          ) -> tuple[str, list[str], list[str]]:
    try:
        soup = BeautifulSoup(html, "lxml")
    except Exception:
        soup = BeautifulSoup(html, "html.parser")
    log: list[str] = []

    title_tag = soup.find("title")
    title = norm(title_tag.get_text()) if title_tag else "Judgment"
    title = re.sub(r"\s*-\s*(SCC Cases|Décisions de la CSC|Supreme Court.*|Cour suprême.*)\s*$",
                   "", title)
    html_tag = soup.find("html")
    lang = (html_tag.get("lang") if html_tag else None) or (
        "fr" if re.search(r"\bLe pourvoi est\b|\bJurisprudence\b", soup.get_text()) else "en")

    root = (soup.select_one("#document-content") or soup.select_one(".documentcontent")
            or soup.body or soup)

    strip_site_noise(root)
    if is_reported_format(root):
        normalise_reported(root, soup, log, full_front_matter)
    elif is_legacy(root):
        normalise_legacy(root, soup, log)
    before = reference_text(root)
    convert_dashes(root)

    body = root.select_one(".WordSection1") or root
    known = harvest_authorities(body)
    log.append(f"read authorities lists: {len(known['case'])} cases, "
               f"{len(known['statute'])} statutes, {len(known['treaty'])} treaties")
    remove_authorities_and_counsel(body, log)
    mark_lower_court(body)
    flatten_cover_tables(body, soup)
    if not full_front_matter:
        trim_front_matter(body, log)

    convert_footnotes(root, soup)
    unwrap_links(root)
    simplify_spans(root, soup)
    map_blocks(root, soup)
    unwrap_whitespace_inline(root)
    for name in ("i", "b", "u", "sup"):
        merge_adjacent(root, name)
    join_split_case_names(root)
    normalise_whitespace(root)
    remove_empty(root)
    align_reasons_table(root, soup)
    normalise_whitespace(root)

    tag_paragraph_numbers(root, soup)
    bold_authors(root, soup)
    tag_known_names_in_headings(root, soup, known)
    counts = classify_italics(root, known)
    nprov = tag_provisions(root, soup)
    log.append(f"tagged {counts['case-name']} case names, {counts['statute']} "
               f"statute/treaty names, {nprov} provisions")

    problems = verify(before, root)
    log.append(f"verified {len(before)} numbered paragraphs/footnotes: "
               + ("all text unchanged" if not problems else f"{len(problems)} problem(s)"))

    for b in root.find_all(["i", "span"]):           # headnote "Held:" / "Arrêt :" in bold
        if norm(b.get_text()).rstrip(" :") in ("Held", "Arrêt") and b.parent.name == "p" \
                and b.parent.contents and b.parent.contents[0] is b:
            b.name = "b"
            b.attrs = {}
    mark_cover_parties(root)
    wrap_judgment(root, soup)
    if css:
        for c in check_css_contrast(css):
            log.append(f"WARNING stylesheet colour too light for 4.5:1 contrast: {c}")

    container = soup.new_tag("div")
    for child in list(root.contents):
        container.append(child.extract())
    if css:
        css += tag_css(colour, bold)
    return build_output(title, container, css, css_href, lang), log, problems


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    ap.add_argument("inputs", nargs="+", type=Path, help="SCC judgment HTML file(s)")
    ap.add_argument("-o", "--output", type=Path, help="output file (single input only)")
    ap.add_argument("-d", "--outdir", type=Path, help="output directory for batch runs")
    g = ap.add_mutually_exclusive_group()
    g.add_argument("--css", type=Path, help="embed this CSS file instead of the default")
    g.add_argument("--css-link", metavar="HREF", help="link to an external stylesheet")
    g.add_argument("--no-css", action="store_true", help="output without any stylesheet")
    ap.add_argument("--full-front-matter", action="store_true",
                    help="keep interveners on the cover, the repeated style of cause and catchwords")
    ap.add_argument("--no-colour", action="store_true",
                    help="tagged case names, statutes and provisions in the text colour")
    ap.add_argument("--no-bold", action="store_true",
                    help="tagged case names, statutes and provisions not in bold")
    ap.add_argument("-q", "--quiet", action="store_true")
    args = ap.parse_args(argv)

    if args.output and len(args.inputs) > 1:
        ap.error("-o/--output can only be used with a single input; use -d for batches")

    css = None if args.no_css or args.css_link else (
        args.css.read_text(encoding="utf-8") if args.css else DEFAULT_CSS)

    status = 0
    for src in args.inputs:
        html = src.read_text(encoding="utf-8", errors="replace")
        result, log, problems = clean(html, css=css, css_href=args.css_link,
                                      full_front_matter=args.full_front_matter,
                                      colour=not args.no_colour, bold=not args.no_bold)
        if args.output:
            dest = args.output
        else:
            outdir = args.outdir or src.parent
            outdir.mkdir(parents=True, exist_ok=True)
            dest = outdir / f"{src.stem}.clean.html"
        dest.write_text(result, encoding="utf-8")
        if not args.quiet:
            print(f"{src} -> {dest}")
            for line in log:
                print(f"  {line}")
        for p in problems:
            print(f"  WARNING {p}", file=sys.stderr)
            status = 1
    return status


if __name__ == "__main__":
    sys.exit(main())

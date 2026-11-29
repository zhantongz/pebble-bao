#!/usr/bin/env python3
"""
canlii_clean.py - Clean court decisions copied from CanLII (decisions written in
Word, as most Canadian courts publish them: Alberta, Ontario, ...) into the
same reading layout as the SCC Cleaner. Pair with canlii_docx.py for Word.

Reuses the shared pieces of scc_clean.py (tagging of case names, statutes and
provisions, whitespace clean-up, the text check, the stylesheet) unchanged.

What is common to these decisions, and used here:
  * CanLII's own markup: numbered paragraphs (<a name="parN">), statute
    links (class reflex2-link; with s="..." for a provision), case citation
    links (reflex3-caselaw, the case name is the italics just before), the
    hidden list of statutes cited (#legislationLinks); CanLII's toolbars are
    removed
  * the Word export: WordSection divs, block quote and list paragraph styles,
    h1-h4 headings, footnotes (#ftnN), centred / right-aligned cover lines
  * cover: court, "Citation/Date/Docket/Registry" lines, parties (centred)
    with their role (right-aligned) below, the panel ("The Court:" list or a
    one-line "X A.C.J.O., Y and Z JJ.A."), counsel lines (dropped), the
    "Appeal from ..." / "On appeal from ..." line
  * each set of reasons opens with a title ("Reasons for Judgment ...",
    "REASONS FOR DECISION", "Memorandum of Judgment") and/or a judge line
    ("The Majority:", "O’Ferrall J.A. (dissenting):"); running headers are
    built from those and the cover, in the SCC tool's wording
  * Appearances (counsel) at the end are dropped; signatures kept
  * never alters wording or paragraph numbers (checked, as in the SCC tool)

Usage
  python3 canlii_clean.py decision.html               # -> decision.clean.html
  python3 canlii_clean.py a.html b.html -d out/
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
for cand in (HERE.parent, HERE, HERE / "scc"):                 # shared SCC code: ../scc_clean.py
    if (cand / "scc_clean.py").exists():
        sys.path.insert(0, str(cand))
        break
import scc_clean as S  # noqa: E402
from bs4 import BeautifulSoup, NavigableString, Tag  # noqa: E402

KEEP = S.KEEP_ATTR
QUOTE_CLASSES = {"Quote1st", "1stQuote", "Quote2nd", "Quote", "BlockQuote", "Quotation",
                 "QuoteSingle", "Quote1"}
LIST_CLASSES = {"MsoListNumber", "MsoListNumber2", "MsoListNumber3", "MsoListBullet",
                "MsoListBullet2", "MsoListParagraph", "MsoNoSpacing", "MsoListContinue"}
RULE_RE = re.compile(r"^[_\s\xa0]{10,}$")
COUNSEL_RE = re.compile(r"(?:,|\s{2,}|\s)\s*(?:for\s+the\s+\w|acting\s+in\s+person|in\s+person|self[-\s]represented"
                        r"|amicus\s+curiae)", re.I)
SEP_RE = re.compile(r"[-‑–]\s*(?:and|et)\s*[-‑–]|and|et|v\.?|c\.", re.I)
ROLE_RE = re.compile(r"\b(?:Appellants?|Respondents?|Applicants?|Plaintiffs?|Defendants?|Interven[eo]rs?"
                     r"|Petitioners?|Accused|Third\s+Part(?:y|ies)|Claimants?|Moving\s+Party"
                     r"|Responding\s+Party|Appelante?s?|Intimée?s?|by\s+Order)\b", re.I)
META_RE = re.compile(r"^(Citation|Date|Docket|Dockets|Registry|Heard|Appeal\s+Heard|Hearing\s+Date|Written\s+Release"
                     r"|Court\s+File\s+No\.?|File\s+No\.?"
                     r"|Judicial\s+Centre|Judicial\s+District)\s*:\s*",
                     re.I)
TITLE_TOKEN = r"(?:(?:A\.\s?)?C\.\s?J\.(?:\s?[A-Z]\.){0,3}|J{1,2}\.(?:\s?[A-Z]\.){0,4}|J{1,2}A)"
NEUTRAL_RE = re.compile(r"\b(\d{4})\s+([A-Z]{2,8})\s+(\d+)\b")
REASONS_TITLE_RE = re.compile(
    r"^(?:(?:Majority|Dissenting|Concurring|Separate|Joint|Supplementary|Additional)\s+)?"
    r"(?:Reasons?\s+for\s+(?:Judgment|Decision)|Memorandum\s+of\s+Judgment|Judgment|"
    r"Reasons|Endorsement|Decision)\b", re.I)
APPEAL_FROM_RE = re.compile(r"^(?:On\s+)?(?:Appeal|Application|Applications|Appeals)\s+"
                            r"(?:from|for|to)\b", re.I)
HEADING_NUM_RE = re.compile(r"^(?:[IVXL]+|[A-Z]|\d{1,2}|\([a-z]{1,4}\)|\(\d{1,2}\)|[a-z])[.)]\s+\S")
SIGNATURE_RE = re.compile(r"^[“\"]?(?:I\s+concur:?\s*)?(?:[A-Z]\.\s?)*[A-Z][\w'’\-]+(?:\s+[A-Z][\w'’\-]+)*\s+"
                          r"(?:J\.A\.|C\.J\.A\.|C\.J\.|J\.|JJ\.A\.)(?:\s*\(.*\))?$")


def _norm(t: str) -> str:
    return S.norm(t)


def strip_canlii(root: Tag) -> None:
    for sel in ("div.viibes-marker-toolbox", "span.viibes-marker", "div.dropdown",
                "#judgmentLinks", "span._canlii-monkey-para-number-gap"):
        for t in root.select(sel):
            t.decompose()
    for t in root.find_all("i", class_=re.compile(r"^fa-")):
        t.decompose()
    for t in root.select("div.paragWrapper"):
        t.unwrap()


def is_rule(p: Tag) -> bool:
    return bool(RULE_RE.match(p.get_text()))


def is_centred(p: Tag) -> bool:
    return "text-align:center" in S.style(p) or (p.get("align") or "").lower() == "center"


def is_right(p: Tag) -> bool:
    return "text-align:right" in S.style(p) or (p.get("align") or "").lower() == "right"


def all_bold(p: Tag) -> bool:
    texts = [s for s in p.find_all(string=True) if s.strip(" \xa0\n")]
    return bool(texts) and all(s.find_parent("b") is not None or s.find_parent("strong")
                               is not None for s in texts)


def _starts_body(b: Tag) -> bool:
    if b.name in ("h1", "h2", "h3", "h4"):
        return True
    if b.find("a", attrs={"name": S.PARA_ANCHOR_RE}) is not None:
        return True
    return b.name == "p" and bool(JUDGE_LINE_RE.match(_norm(b.get_text()))) and \
        _norm(b.get_text()).endswith(":") and not _norm(b.get_text()).startswith("The Court")


def _trim_cover(cover: list[Tag]) -> list[Tag]:
    """Cut the cover where the reasons begin: a title between two rules
    ("___ / Reasons for Judgment / of the Honourable ... / ___"), or a short
    centred title ("REASONS FOR DECISION") after the "On appeal from" line."""
    ps = [b for b in cover if b.name == "p"]
    seen_lower = False
    for k, b in enumerate(ps):
        txt = _norm(b.get_text())
        if not txt:
            continue
        if APPEAL_FROM_RE.match(txt):
            seen_lower = True
        if is_rule(b):
            group = []
            for nxt in ps[k + 1:]:
                t = _norm(nxt.get_text())
                if not t:
                    continue
                if is_rule(nxt):
                    break
                group.append(nxt)
                if len(group) > 4:
                    break
            if (group and len(group) <= 4 and REASONS_TITLE_RE.match(_norm(group[0].get_text()))
                    and (all(is_centred(g) for g in group) or len(group) <= 3)
                    and not any(APPEAL_FROM_RE.match(_norm(g.get_text())) for g in group)):
                return cover[:cover.index(b)]
        elif (seen_lower and is_centred(b) and REASONS_TITLE_RE.match(txt) and len(txt) < 80
              and "Honourable" not in txt):
            return cover[:cover.index(b)]
    return cover


def flatten_sections(root: Tag) -> tuple[list[Tag], list[Tag]]:
    """Unwrap the WordSectionN divs. Returns (cover blocks, body blocks).
    The cover is the first Word section when it holds no paragraphs (Alberta),
    otherwise everything before the first numbered paragraph or heading;
    either way it ends where the reasons' title begins."""
    secs = root.find_all("div", class_=re.compile(r"^WordSection\d+$"))
    first = None
    if secs and not any(_starts_body(x) for x in secs[0].find_all(["p", "h1", "h2", "h3", "h4"])):
        first = [c for c in secs[0].children if isinstance(c, Tag)]
    for sec in secs:
        sec.unwrap()
    for sp in root.find_all("span", recursive=False):     # page-break spans between sections
        if not sp.get_text(strip=True):
            sp.decompose()
    for d in root.find_all("div", recursive=False):        # paragraph wrappers already unwrapped
        if not d.get("id") and not d.find("div", id=re.compile(r"^ftn")) and d.find("p") \
                and not d.find("hr"):
            d.unwrap()
    blocks = [c for c in root.children if isinstance(c, Tag)]
    if first is not None:
        cover = first
    else:
        cover = []
        for b in blocks:
            if _starts_body(b):
                break
            cover.append(b)
    cover = _trim_cover(cover)
    body = [c for c in root.children if isinstance(c, Tag) and c not in cover]
    return cover, body


def new_p(soup, cls: str | list[str], children=None, text=None) -> Tag:
    p = soup.new_tag("p")
    p["class"] = cls if isinstance(cls, list) else cls.split()
    p[KEEP] = "1"
    if text is not None:
        p.string = text
    for ch in children or []:
        p.append(ch)
    return p


def _move_contents(src: Tag, dst: Tag, sep=None) -> None:
    if sep is not None and dst.contents:
        dst.append(sep)
    for ch in list(src.contents):
        dst.append(ch.extract())


def expand_cover_tables(cover: list[Tag], soup) -> list[Tag]:
    """Cover tables of "Label: | value" rows (Nova Scotia: Judges, Appeal Heard,
    Held, Counsel) -> one line each: "Judges: Farrar, Bryson and Bourgeois, JJ.A."."""
    out = []
    for b in cover:
        if b.name != "table":
            out.append(b)
            continue
        rows = []
        for tr in b.find_all("tr"):
            tds = [td for td in tr.find_all("td", recursive=False)]
            if len(tds) != 2:
                rows = None
                break
            label = _norm(tds[0].get_text())
            if not label or len(label) > 40:
                rows = None
                break
            p = soup.new_tag("p")
            p.append(NavigableString(label if label.endswith(":") else label + ":"))
            p.append(NavigableString(" "))
            for k, cp in enumerate(tds[1].find_all("p") or [tds[1]]):
                if k:
                    p.append(soup.new_tag("br"))
                for ch in list(cp.contents):
                    p.append(ch.extract())
            rows.append(p)
        if not rows:
            out.append(b)
            continue
        for p in rows:
            b.insert_before(p)
            out.append(p)
        b.decompose()
    return out


def build_cover(cover: list[Tag], soup) -> dict:
    """Rewrites the cover blocks in place; returns facts used later."""
    info = {"citation": "", "panel": [], "reasons_lines": [], "lower": None,
            "court": "", "appellate": True, "panel_label": None}
    cover = expand_cover_tables(cover, soup)
    ps = [b for b in cover if b.name == "p"]
    for b in cover:
        if b.name != "p" and b.name != "table":
            b.decompose()
    ps = [p for p in ps if _norm(p.get_text()) and not is_rule(p)
          or p.decompose()]
    i = 0
    state = "top"
    out: list[Tag] = []
    while i < len(ps):
        p = ps[i]
        txt = _norm(p.get_text())
        cls = S.classes(p)
        if (not info["court"] and ({"Title1", "Style1"} & set(cls)
                                   or re.search(r"\bCourt\b|\bCour\b|Tribunal|\bBench\b", txt, re.I))
                and not META_RE.match(txt)):
            info["court"] = txt
            info["appellate"] = bool(re.search(r"appeal|appel", txt, re.I))
            # as in the SCC cover: "COURT OF APPEAL OF ALBERTA", bold capitals
            court_p = new_p(soup, "center court")
            court_p.append(_bold(soup, re.sub(r"^(?:in\s+the|in|dans\s+la|la|the)\s+", "", txt, flags=re.I).upper()))
            out.append(court_p); p.decompose(); i += 1; continue
        if re.match(r"^citation\s*:", txt, re.I):
            info["citation"] = re.sub(r"^citation\s*:\s*", "", txt, flags=re.I)
        if COUNSEL_RE.search(txt) and not is_centred(p):          # counsel: left out, as in the SCC tool
            p.decompose(); i += 1; continue
        if APPEAL_FROM_RE.match(txt):
            lower = new_p(soup, "lower-court")
            lead_centred = is_centred(p)
            _move_contents(ps[i], lower)
            ps[i].decompose()
            i += 1
            # the court's following lines (judge, dates, citation), when centred like it
            while i < len(ps) and not REASONS_TITLE_RE.match(_norm(ps[i].get_text())) \
                    and not META_RE.match(_norm(ps[i].get_text())) \
                    and not COUNSEL_RE.search(_norm(ps[i].get_text())):
                _move_contents(ps[i], lower, soup.new_tag("br"))
                ps[i].decompose()
                i += 1
            out.append(lower)
            info["lower"] = lower
            continue
        m = re.match(r"^(Judges?|Panel|Coram|Before)\s*:\s*(.+)$", txt)
        if m and PANEL_LINE_RE.match(_panel_norm(m.group(2))):
            info["panel"] = parse_panel_line(_panel_norm(m.group(2)))
            info["panel_text"] = m.group(2)
            info["panel_label"] = "Coram:" if m.group(1).lower().startswith("judge") else m.group(1) + ":"
            out.append(new_p(soup, "panel-label", text=m.group(2)))
            p.decompose(); i += 1; continue
        if re.match(r"^Held\s*:", txt):
            info["held"] = re.sub(r"^Held\s*:\s*", "", txt)
            np = new_p(soup, "cover-line")
            np.append(_bold(soup, "Held:"))
            np.append(NavigableString(" " + info["held"]))
            out.append(np); p.decompose(); i += 1; continue
        if re.match(r"^Counsel\s*:\s*\S", txt):                    # counsel: left out
            p.decompose(); i += 1; continue
        if re.match(r"^(?:Appearing|Appearances|Counsel)\s*:?$", txt, re.I):
            p.decompose(); i += 1
            while i < len(ps) and not META_RE.match(_norm(ps[i].get_text())) \
                    and not APPEAL_FROM_RE.match(_norm(ps[i].get_text())) and not all_bold(ps[i]):
                ps[i].decompose(); i += 1
            continue
        if txt in ("The Court:", "Coram:", "Before:", "BEFORE:", "Present:"):
            state = "panel"
            info["panel_label"] = txt
            out.append(new_p(soup, "panel-label", children=[_bold(soup, txt)]))
            p.decompose(); i += 1; continue
        if state == "panel" and is_centred(p) and re.match(r"^(?:The\s+)?Honourable", txt):
            info["panel_lines"] = info.get("panel_lines", []) + [txt]
            out.append(new_p(soup, "center judge-name", text=txt))
            p.decompose(); i += 1; continue
        if PANEL_LINE_RE.match(txt) and not info["panel"] and not info.get("panel_lines"):
            # one-line panel: "Fairburn A.C.J.O., Gillese and Favreau JJ.A."
            info["panel"] = parse_panel_line(txt)
            info["panel_text"] = txt
            out.append(new_p(soup, "panel-label", text=txt))
            p.decompose(); i += 1; continue
        if state == "panel" and is_centred(p) and REASONS_TITLE_RE.match(txt):
            np = new_p(soup, "center reasons-line")
            b = soup.new_tag("b")
            _unbold(p)
            _move_contents(p, b)
            np.append(b)
            info["reasons_lines"].append(np)
            out.append(np); p.decompose(); i += 1
            # "and the Honourable Madam Justice Picard" on the next line(s)
            while (i < len(ps) and is_centred(ps[i]) and not APPEAL_FROM_RE.match(_norm(ps[i].get_text()))
                   and not REASONS_TITLE_RE.match(_norm(ps[i].get_text()))):
                _unbold(ps[i])
                _move_contents(ps[i], b, soup.new_tag("br"))
                ps[i].decompose()
                i += 1
            continue
        nxt_txt = _norm(ps[i + 1].get_text()) if i + 1 < len(ps) else ""
        role_next = (i + 1 < len(ps) and (is_right(ps[i + 1]) or _has_cls(ps[i + 1], "Role"))
                     and not META_RE.match(nxt_txt) and not all_bold(ps[i + 1]))
        if state != "panel" and ((is_centred(p) and all_bold(p)) or (role_next and not is_right(p))
                                 or _has_cls(p, "Party")) \
                and not META_RE.match(txt) and not SEP_RE.fullmatch(txt) and not txt.endswith(":") \
                and not re.match(r"^(?:and\s+)?between\b", txt, re.I) \
                and not REASONS_TITLE_RE.match(txt):
            # party name; may run over several bold centred lines
            party = new_p(soup, "center cover-party")
            b = soup.new_tag("b")
            party.append(b)
            first_party = True
            while i < len(ps) and (first_party or (is_centred(ps[i]) and all_bold(ps[i]))):
                first_party = False
                for x in ps[i].find_all(["b", "strong"]):
                    x.unwrap()
                _move_contents(ps[i], b, NavigableString(" "))
                ps[i].decompose()
                i += 1
            out.append(party)
            roles = []
            while i < len(ps) and not all_bold(ps[i]) and (not is_centred(ps[i]) or _has_cls(ps[i], "Role")) and (
                    is_right(ps[i]) or ROLE_RE.search(_norm(ps[i].get_text())) or _has_cls(ps[i], "Role")) \
                    and not COUNSEL_RE.search(_norm(ps[i].get_text())) \
                    and not META_RE.match(_norm(ps[i].get_text())) and not re.match(
                    r"^(?:(?:QB|KB|Court|File|Docket|And\s+Between|Between|The\s+Court)\b|[-‑–]\s*and\s*[-‑–]|and$)",
                    _norm(ps[i].get_text()), re.I):
                roles.append(_norm(ps[i].get_text()))
                ps[i].decompose()
                i += 1
            if roles:
                role = new_p(soup, "center cover-role")
                it = soup.new_tag("i")
                for k, r in enumerate(roles):     # one line each, as the court prints them
                    if k:
                        it.append(soup.new_tag("br"))
                    it.append(NavigableString(r))
                role.append(it)
                out.append(role)
            continue
        if SEP_RE.fullmatch(txt):
            out.append(new_p(soup, "center", text=txt)); p.decompose(); i += 1; continue
        np = new_p(soup, "cover-line")
        _move_contents(p, np)
        out.append(np)
        p.decompose()
        i += 1
    info["blocks"] = out
    if info.get("panel_lines"):
        info["panel"] = [_honourable_to_judge(l, info["appellate"]) for l in info["panel_lines"]]
    info["default_title"] = "J.A." if info["appellate"] else "J."
    for _, t in info["panel"]:
        if t.startswith("J") and t != "J.":
            info["default_title"] = t
            break
    return info


def _has_cls(p: Tag, word: str) -> bool:
    """Courts that name their Word styles (Nova Scotia: "Dec07StyleOfCauseParty",
    "ReasonsQuoteLevel1", "ReasonsSubtitle") say what each paragraph is."""
    return any(word.lower() in c.lower() for c in S.classes(p))


def all_italic(p: Tag) -> bool:
    texts = [s for s in p.find_all(string=True) if s.strip(" \xa0\n")]
    return bool(texts) and all(s.find_parent(["i", "em"]) is not None for s in texts)


def _bold(soup, text):
    b = soup.new_tag("b")
    b.string = text
    return b


JUDGE_LINE_RE = re.compile(
    r"^(?:The\s+Court|The\s+Majority|Per\s+Curiam|Coram"
    r"|(?:[A-Z]\.\s?)*[A-Z][\w'’\-]+(?:(?:,\s*|\s+and\s+)(?:[A-Z]\.\s?)*[A-Z][\w'’\-]+)*,?\s+"
    r"(?:(?:A\.\s?)?C\.?\s?J\.?(?:\s?[A-Z]\.?){0,3}|J{1,2}\.?(?:\s?[A-Z]\.?){0,4}|J{1,2}A)"
    r"(?:\s*\((?:dissenting|concurring)[^)]*\))?)\s*:?$")
NUM_TOKEN_RE = re.compile(r"^\s*(\(?(?:[IVXL]+|[A-Za-z]|\d{1,2}|[ivx]+)[.)]?)(?=[\s\xa0])")


def _numstyle(tok: str) -> str | None:
    t = tok.strip()
    core = t.strip("().")
    paren = t.startswith("(")
    if re.fullmatch(r"[IVXL]+", core):
        return "roman"
    if re.fullmatch(r"[A-Z]", core):
        return "upper"
    if re.fullmatch(r"\d{1,2}", core):
        return "paren-arabic" if paren else "arabic"
    if re.fullmatch(r"[ivx]+", core) and core not in ("i", "v", "x") or core in ("ii", "iii"):
        return "paren-lower-roman" if paren else "lower-roman"
    if re.fullmatch(r"[a-z]", core):
        return "paren-lower" if paren else "lower"
    return None


def _is_heading_like(b: Tag, txt: str) -> bool:
    return (all_bold(b) and len(txt) < 200 and not txt.endswith((".", ";", ","))
            and not RULE_RE.match(txt))


def _is_list(cls: set[str]) -> bool:
    return bool(cls & LIST_CLASSES) or any(c.startswith("MsoList") for c in cls)


def _unbold(t: Tag) -> None:
    for x in t.find_all(["b", "strong"]):
        x.unwrap()


LIST_MARK_RE = re.compile(r"^(?:\(?\d{1,3}[.)]?|\(?[a-z]{1,4}[.)]|\([a-z]{1,4}\))$", re.I)


def numbered_tables_to_lists(body: list[Tag], soup) -> list[Tag]:
    """Word tables used only to lay out a numbered list ("1. | Should the Court
    grant leave?") -> list paragraphs "1. Should the Court grant leave?"."""
    out = []
    for b in body:
        tables = [b] if b.name == "table" else []
        for t in tables:
            rows = t.find_all("tr")
            ok = rows and all(len(r.find_all("td", recursive=False)) == 2 and
                              LIST_MARK_RE.match(_norm(r.find_all("td", recursive=False)[0].get_text()))
                              for r in rows) and not t.find("a", attrs={"name": S.PARA_ANCHOR_RE})
            if not ok:
                out.append(t)
                continue
            for r in rows:
                num, body_td = r.find_all("td", recursive=False)
                p = soup.new_tag("p", attrs={"class": "MsoListNumber"})
                p.append(NavigableString(_norm(num.get_text()) + " "))
                for k, cp in enumerate(body_td.find_all("p") or [body_td]):
                    if k:
                        p.append(soup.new_tag("br"))
                    for ch in list(cp.contents):
                        p.append(ch.extract())
                t.insert_before(p)
                out.append(p)
            t.decompose()
        if not tables:
            out.append(b)
    return out


def map_body(body: list[Tag], soup) -> None:
    """Classes for the body blocks, in document order (headings, paragraphs,
    quotes, lists, reasons titles, judge lines)."""
    body = numbered_tables_to_lists(body, soup)
    blocks = []
    for b in body:
        if b.name in ("p", "h1", "h2", "h3", "h4", "h5", "table"):
            blocks.append(b)
        elif b.name == "div":
            blocks += [x for x in b.find_all(["p", "h1", "h2", "h3", "h4", "h5", "table"])
                       if x.find_parent("div", id=re.compile(r"^ftn")) is None
                       and x.find_parent("table") is None]
    levels = ["h2", "h3", "h4", "h5"]
    # real headings: h1 -> h2 ... (the SCC levels: bold / bold italic / italic / italic)
    style_level: dict[str, str] = {}
    for h in [x for x in blocks if x.name in ("h1", "h2", "h3", "h4")]:
        h.name = {"h1": "h2", "h2": "h3", "h3": "h4", "h4": "h5"}[h.name]
        h.attrs = {KEEP: "1"}
        _unbold(h)
        m = NUM_TOKEN_RE.match(S.norm(h.get_text()) + " ")
        st = _numstyle(m.group(1)) if m else None
        if st:
            style_level.setdefault(st, h.name)
    has_real = bool(style_level) or any(x.name in levels for x in blocks)

    last_level = None
    i = 0
    while i < len(blocks):
        b = blocks[i]
        if b.parent is None:
            i += 1
            continue
        if b.name in levels:
            last_level = b.name
            i += 1
            continue
        if b.name != "p":
            i += 1
            continue
        txt = _norm(b.get_text())
        cls = set(S.classes(b))
        st = S.style(b)
        numbered = b.find("a", attrs={"name": S.PARA_ANCHOR_RE}) is not None
        if not txt:
            i += 1
            continue
        if is_rule(b):
            # reasons title between two rules: "___ / Reasons ... / of the Honourable ... / ___"
            j = i + 1
            group = []
            while j < len(blocks) and blocks[j].name == "p" and not is_rule(blocks[j]) and j - i < 8:
                if _norm(blocks[j].get_text()):
                    group.append(blocks[j])
                j += 1
            if (group and j < len(blocks) and is_rule(blocks[j])
                    and REASONS_TITLE_RE.match(_norm(group[0].get_text()))):
                t = new_p(soup, "reasons-title")
                bb = soup.new_tag("b")
                for g in group:
                    _unbold(g)
                    gt = _norm(g.get_text())
                    cont = re.match(r"^(?:of\b|the\b|Honourable\b|[a-z])", gt)
                    _move_contents(g, bb, NavigableString(" ") if cont else soup.new_tag("br"))
                    g.decompose()
                t.append(bb)
                b.insert_before(t)
                blocks[j].decompose()
                b.decompose()
                i = j + 1
                continue
            if "I concur" not in txt:
                b.decompose()
                i += 1
                continue
        if numbered:
            _set(b, "para")
        elif JUDGE_LINE_RE.match(txt) and (all_bold(b) or txt.endswith(":")) and len(txt) < 120:
            _set(b, "judge")
            if not b.find("b"):
                bb = soup.new_tag("b")
                _move_contents(b, bb)
                b.append(bb)
        elif is_centred(b) and REASONS_TITLE_RE.match(txt) and len(txt) < 80:
            _unbold(b)
            _set(b, "reasons-title")
            bb = soup.new_tag("b")
            _move_contents(b, bb)
            b.append(bb)
        elif _has_cls(b, "ReasonsHeading") and REASONS_TITLE_RE.match(txt):
            _set(b, "reasons-title")
            bb = soup.new_tag("b")
            _move_contents(b, bb)
            b.append(bb)
        elif cls & QUOTE_CLASSES or _has_cls(b, "Quote") or re.search(r"margin-right:\s*\.?[1-9]", st):
            _set(b, "quote")
        elif _has_cls(b, "Author") or _has_cls(b, "ConcurredIn") or re.match(r"^Concurred\s+in\s*:?$", txt):
            _set(b, "signature")
        elif (_has_cls(b, "Subtitle") or (_has_cls(b, "Heading") and not _has_cls(b, "Toc"))) \
                and len(txt) < 200:
            key = "class:" + next(c for c in cls if "subtitle" in c.lower() or "heading" in c.lower())
            if key not in style_level:
                used = set(style_level.values())
                free = [l for l in levels if l not in used]
                style_level[key] = free[0] if free else "h5"
            b.name = style_level[key]
            b.attrs = {KEEP: "1"}
            _unbold(b)
            last_level = b.name
        elif all_italic(b) and len(txt) < 80 and not txt.endswith((".", ";", ",")) \
                and not cls & QUOTE_CLASSES and not _is_list(cls):
            key = "italic"
            if key not in style_level:
                lvl = levels[min(levels.index(last_level) + 1, 3)] if last_level else "h3"
                style_level[key] = lvl
            b.name = style_level[key]
            b.attrs = {KEEP: "1"}
            for x in b.find_all("i"):          # heading style is italic already
                x.unwrap()
        elif _is_heading_like(b, txt) and (not _is_list(cls) or len(txt) < 120) and not re.match(
                r"^Appearances?\s*:?$", txt):
            m = NUM_TOKEN_RE.match(txt + " ")
            ns = _numstyle(m.group(1)) if m else None
            if ns:
                if ns not in style_level:
                    used = set(style_level.values())
                    free = [l for l in levels if l not in used]
                    style_level[ns] = free[0] if free else "h5"
                lvl = style_level[ns]
            else:   # unnumbered heading: one level below the last one
                lvl = levels[min(levels.index(last_level) + 1, 3)] if last_level else "h2"
            b.name = lvl
            b.attrs = {KEEP: "1"}
            _unbold(b)
            last_level = lvl if ns else last_level
        elif _is_list(cls) or re.search(r"margin-left:\s*(?:\.?[1-9]|[1-9]\d*(?:\.\d+)?pt)", st):
            _set(b, "list")
        elif "FelskyNumbering12" in cls:
            _set(b, "para-cont")
        else:
            _set(b, "signature" if is_right(b) and len(txt) < 80 else "plain")
        i += 1


def _set(p: Tag, cls: str) -> None:
    pid = p.get("id")
    p.attrs = {"class": cls.split(), KEEP: "1"}
    if pid:
        p["id"] = pid


SIGN_FOR_RE = re.compile(r"^(?:Authorized\s+to\s+sign\s+for:?|I\s+concur:?)", re.I)
HEARD_RE = re.compile(r"^(?:(?:Appeal|Application|Applications|Appeals|Motion|Hearing)s?\s+)?heard\b", re.I)


def end_matter(root: Tag, soup) -> None:
    """Drop Appearances (counsel) to the footnotes; tidy the signature blocks."""
    app = next((p for p in root.find_all(["p", "h2", "h3", "h4", "h5"])
                if re.match(r"^Appearances?\s*:?$", _norm(p.get_text()))), None)
    if app is not None:
        node = app
        while node is not None:
            nxt = node.next_sibling
            if isinstance(node, Tag) and (node.find("div", id=re.compile(r"^ftn"))
                                          or (node.get("id") or "").startswith("ftn")):
                break
            node.extract()
            node = nxt
    # signature rules (<hr> lines); keep the one above the footnotes
    for hr in root.find_all("hr"):
        if hr.find_next_sibling("div", id=re.compile(r"^ftn")) is None:
            hr.decompose()
    last_para = None
    for last_para in root.find_all("a", attrs={"name": S.PARA_ANCHOR_RE}):
        pass
    if last_para is not None:            # signature blocks laid out in small tables
        for t in last_para.find_all_next("table"):
            if t.find_parent("div", id=re.compile(r"^ftn")) or len(_norm(t.get_text())) > 150:
                continue
            for p in t.find_all("p"):
                if _norm(p.get_text()):
                    _unbold(p)
                    _set(p, "signature")
                    t.insert_before(p.extract())
            t.decompose()
    first_para = root.find("a", attrs={"name": S.PARA_ANCHOR_RE}) or root.find("p", class_="para")
    for p in (first_para.find_all_next("p") if first_para is not None else []):
        if not HEARD_RE.match(_norm(p.get_text())):
            continue
        _set(p, "plain")
        for nxt in p.find_all_next("p"):
            c = nxt.get("class") or []
            if "para" in c or "reasons-title" in c or "judge" in c or nxt.find_parent(
                    "div", id=re.compile(r"^ftn")):
                break
            txt = _norm(nxt.get_text())
            if not txt:
                continue
            if SIGN_FOR_RE.match(txt):
                for s in nxt.find_all(string=True):
                    if "_" in s:
                        s.replace_with(re.sub(r"\s*_{3,}\s*", " ", str(s)))
                _set(nxt, "signature")
            elif SIGNATURE_RE.match(txt):
                _set(nxt, "signature")
            else:
                _set(nxt, "plain")


# --------------------------------------------------------------------------
# Sets of reasons and the running headers
# --------------------------------------------------------------------------

NAME_IN_LINE_RE = re.compile(
    r"(?:Honourable\s+)?(?:(?:Mr\.?|Madam|Madame|Mrs\.?|Ms\.?)\s+)?(Chief\s+)?Justice\s+"
    r"((?:[A-Z][\w'’\-]*\.\s*|[A-Z][\w'’\-]*\s+)*?[A-Z][\w'’\-]+)(?=\s*(?:,|$|\band\b|\bConcurr|\bDissent|<|\())")


PANEL_LINE_RE = re.compile(
    r"^(?:[A-Z][\w'’\-]+(?:\s+[A-Z][\w'’\-]+)?(?:\s+" + TITLE_TOKEN + r")?(?:,\s*|\s+and\s+))*"
    r"[A-Z][\w'’\-]+(?:\s+[A-Z][\w'’\-]+)?\s+" + TITLE_TOKEN + r"$")


def _panel_norm(text: str) -> str:
    """"Farrar, Bryson and Bourgeois, JJ.A." -> "Farrar, Bryson and Bourgeois JJ.A."."""
    return re.sub(r",\s*(" + TITLE_TOKEN + r")\s*$", r" \1", text.strip())


def _singular(title: str) -> str:
    return re.sub(r"^JJ", "J", title.replace(" ", ""))


def _plural(title: str) -> str:
    return re.sub(r"^J\.", "JJ.", title) if title.startswith("J.") else title


def parse_panel_line(text: str) -> list[tuple[str, str]]:
    """"Fairburn A.C.J.O., Gillese and Favreau JJ.A." ->
    [("Fairburn", "A.C.J.O."), ("Gillese", "J.A."), ("Favreau", "J.A.")]"""
    parts = [x.strip() for x in re.split(r",\s*|\s+and\s+", text) if x.strip()]
    out: list[list[str]] = []
    pending: list[list[str]] = []
    for part in parts:
        m = re.match(r"^(.*?)\s+(" + TITLE_TOKEN + r")$", part)
        if m:
            name, title = m.group(1), m.group(2).replace(" ", "")
            entry = [name.split()[-1], _singular(title)]
            out.append(entry)
            if title.startswith("JJ"):
                for p in pending:
                    p[1] = _singular(title)
            pending = []
        else:
            entry = [part.split()[-1], ""]
            out.append(entry)
            pending.append(entry)
    for p in pending:
        p[1] = "J."
    return [(n, t) for n, t in out]


def _honourable_to_judge(line: str, appellate: bool) -> tuple[str, str]:
    """"The Honourable Madam Justice Sheila Greckol" -> ("Greckol", "J.A.");
    "The Honourable Chief Justice Catherine Fraser" -> ("Fraser", "C.J.A.")."""
    m = re.search(r"((?:Associate\s+)?Chief\s+)?Justice\s+(.+)$", line)
    name = (m.group(2) if m else line).split()[-1]
    if m and m.group(1):
        title = ("A.C.J." if "Associate" in m.group(1) else "C.J.") + ("A." if appellate else "")
    else:
        title = "J.A." if appellate else "J."
    return name, title


def _panel(info: dict) -> list[tuple[str, str]]:
    return list(info.get("panel") or [])


def _names_in(text: str) -> list[str]:
    names = []
    for m in NAME_IN_LINE_RE.finditer(text):
        names.append(m.group(2).split()[-1])
    return names


def fmt_judges(names: list[str], info: dict) -> str:
    """SCC tool style: chief justices first with their own title, then the
    others: "Fraser C.J.A. and Slatter and Wakeling JJ.A.",
    "Greckol J.A.", "Strekaf, Feehan and Ho JJ.A."."""
    titles = dict(_panel(info))
    default = info.get("default_title", "J.A.")
    special = [n for n in names if titles.get(n, default) != default]
    others = [n for n in names if n not in special]
    parts = [f"{n} {titles[n]}" for n in special]
    if others:
        joined = others[0] if len(others) == 1 else ", ".join(others[:-1]) + " and " + others[-1]
        parts.append(joined + " " + (default if len(others) == 1 else _plural(default)))
    if len(parts) > 2:
        return ", ".join(parts[:-1]) + " and " + parts[-1]
    return " and ".join(parts)


def _judges_before_title(text: str) -> list[str]:
    found = re.findall(r"((?:[A-Z][\w'’\-]+)(?:(?:,\s*|\s+and\s+)[A-Z][\w'’\-]+)*),?\s+"
                       + TITLE_TOKEN + r"(?=\W|$)", text)
    out = []
    for f in found:
        out += [n.title() if n.isupper() else n for n in re.split(r",\s*|\s+and\s+", f)]
    return out


def held_entries(held: str) -> list[dict]:
    """The headnote's "Held:" line, in its own wording:
    "Appeal dismissed, ... per reasons for judgment of Bryson, J.A.; Farrar and
    Bourgeois, JJ.A. concurring" -> one set by Bryson, two concurring;
    "...; Smith, J.A. dissenting" -> a dissenting set."""
    entries: list[dict] = []
    for seg in re.split(r";\s*", held):
        names = _judges_before_title(seg)
        if not names:
            continue
        if re.search(r"\bdissent", seg, re.I):
            kind = "dissenting in part" if re.search(r"in\s+part", seg, re.I) else "dissenting"
            entries.append({"title": seg, "authors": names, "concurring": [], "kind": kind})
        elif re.search(r"\bconcurring\b", seg, re.I) and entries and not re.search(
                r"reasons|per\b", seg, re.I):
            entries[-1]["concurring"] += names
        else:
            kind = "concurring" if re.search(r"concurring\s+reasons", seg, re.I) else None
            entries.append({"title": seg, "authors": names, "concurring": [], "kind": kind})
    return entries


def cover_entries(info: dict) -> list[dict]:
    """The cover's reasons lines -> [{title, authors, concurring, kind}]."""
    entries: list[dict] = []
    if not info["reasons_lines"] and info.get("held"):
        return held_entries(info["held"])
    for p in info["reasons_lines"]:
        lines = []
        cur = []
        for node in p.descendants:
            if isinstance(node, Tag) and node.name == "br":
                lines.append(" ".join(cur)); cur = []
            elif isinstance(node, NavigableString):
                cur.append(str(node))
        lines.append(" ".join(cur))
        for line in (_norm(l) for l in lines):
            if not line:
                continue
            if REASONS_TITLE_RE.match(line):
                kind = ("dissenting" if re.search(r"dissent", line, re.I) else
                        "concurring" if re.search(r"concurring", line, re.I) else None)
                if re.search(r"in\s+part", line, re.I) and kind:
                    kind += " in part"
                head = re.split(r"\bConcurred\s+in\s+by\b", line, flags=re.I)
                entries.append({"title": line, "authors": _names_in(head[0]),
                                "concurring": [n for h in head[1:] for n in _names_in(h)],
                                "kind": kind})
            elif entries and re.match(r"^Concurred\s+in\s+by\b", line, re.I):
                entries[-1]["concurring"] += _names_in(line)
            elif entries:
                entries[-1]["authors"] += _names_in(line)
    return entries


def body_sets(root: Tag) -> list[dict]:
    """Where each set of reasons starts in the body: a reasons title between
    rules and/or a judge line ("The Majority:", "O’Ferrall J.A. (dissenting):").
    A new set starts at a marker that follows at least one numbered paragraph."""
    sets: list[dict] = []
    seen_para = True
    for el in root.find_all(["p", "h2", "h3", "h4", "h5"]):
        c = el.get("class") or []
        if el.name == "p" and ("reasons-title" in c or "judge" in c):
            if seen_para or not sets:
                sets.append({"start": el, "markers": []})
                seen_para = False
            sets[-1]["markers"].append(_norm(el.get_text(" ")))
        elif el.name == "p" and "para" in c:
            seen_para = True
    return sets


def _from_marker(text: str) -> tuple[list[str], str | None]:
    text = re.sub(r"^.*?\bof\s+(?:the\s+)?", "", text) if re.search(r"\bof\b", text) else text
    found = re.findall(r"((?:[A-Z][\w'’\-]+)(?:(?:,\s*|\s+and\s+)[A-Z][\w'’\-]+)*),?\s+"
                       + TITLE_TOKEN + r"(?=\W|$)", text)
    names = re.split(r",\s*|\s+and\s+", found[-1]) if found else []
    names = [n.title() if n.isupper() else n for n in names]
    kind = ("dissenting" if re.search(r"dissent", text, re.I) else
            "concurring" if re.search(r"concurring", text, re.I) else None)
    return names, kind


def names_ok(entries: list[dict]) -> bool:
    return all(e["authors"] for e in entries)


def mark_reasons_sets(root: Tag, info: dict, log: list[str]) -> list[str]:
    """Running header for each set of reasons, in the SCC tool's form:
    "Unanimous: Greckol J.A. (Martin and Strekaf JJ.A. concurring)",
    "Majority: Watson and Picard JJ.A." / "Dissenting: O’Ferrall J.A.";
    "Reasons of ..." for every set when no set has a majority of the panel.
    Stored on the first element of each set as data-reasons."""
    panel = _panel(info)
    all_judges = [n for n, _ in panel]
    sets = body_sets(root)
    entries = cover_entries(info)
    if not sets:
        return []
    if len(entries) != len(sets):
        if entries:
            log.append(f"WARNING cover lists {len(entries)} set(s) of reasons, the text "
                       f"{len(sets)}: headers use the judge lines in the text")
        entries = []
        for s in sets:
            names, kind = [], None
            for mk in s["markers"]:
                n, k = _from_marker(mk)
                names, kind = names or _names_in(mk) or n, kind or k
            entries.append({"authors": names, "concurring": [], "kind": kind,
                            "title": " ".join(s["markers"])})
    for e in entries:
        if not e["authors"]:              # "Memorandum of Judgment" of the Court
            e["authors"] = list(all_judges) if len(entries) == 1 or not any(
                x["authors"] for x in entries) else []
        if not e["authors"] and len(entries) > 1:   # unnamed majority: the rest of the panel
            named = {n for x in entries for n in x["authors"] + x["concurring"]}
            e["authors"] = [n for n in all_judges if n not in named]
    if not names_ok(entries):
        log.append("WARNING could not tell who wrote the reasons: running header left out")
        return []
    n_panel = len(all_judges) or max(len(e["authors"]) + len(e["concurring"]) for e in entries)
    counts = [len(set(e["authors"]) | set(e["concurring"])) for e in entries]
    no_majority = len(entries) > 1 and not any(2 * c > n_panel for c in counts)
    words = {"majority": "Majority", "unanimous": "Unanimous", "concurring": "Concurring",
             "dissenting": "Dissenting", "dissenting in part": "Dissenting in part",
             "concurring in part": "Concurring in part", "lead": "Reasons for judgment"}
    headers = []
    for i, (s, e) in enumerate(zip(sets, entries)):
        names = fmt_judges(e["authors"], info)
        if e["concurring"]:
            names += f" ({fmt_judges(e['concurring'], info)} concurring)"
        if no_majority or (len(entries) == 1 and len(all_judges) <= 1):
            text = f"Reasons of {names}"      # also a single judge (trial courts)
        else:
            kind = e["kind"]
            if len(entries) == 1:
                kind = "unanimous"
            elif kind is None:
                kind = "majority" if 2 * counts[i] > n_panel else ("lead" if i == 0 else "concurring")
            text = f"{words[kind]}: {names}"
        s["start"]["data-reasons"] = text
        headers.append(text)
    return headers


def normalise_heading_levels(root: Tag) -> None:
    """Each set of reasons uses its own top heading level as h2 (a dissent
    that starts its headings at Word's Heading 3 still gets bold top headings)."""
    levels = ["h2", "h3", "h4", "h5"]
    starts = [el for el in root.find_all("p") if el.get("data-reasons")]
    groups: list[list[Tag]] = [[]]
    for el in root.find_all(["p", "h2", "h3", "h4", "h5"]):
        if el in starts and groups[-1]:
            groups.append([])
        if el.name in levels:
            groups[-1].append(el)
    for g in groups:
        if not g:
            continue
        top = min(levels.index(h.name) for h in g)
        if top:
            for h in g:
                h.name = levels[levels.index(h.name) - top]


def use_canlii_markup(root: Tag, soup) -> dict[str, set[str]]:
    """What CanLII already marks up:
      * #legislationLinks: the statutes the decision cites (data-text)
      * reflex2-link with s="...": a statutory provision ("r. 10(1)", "s. 16(1)")
      * reflex2-link inside italics without s: a statute name
      * reflex3-caselaw: a case citation; the italics just before are its name."""
    known = {"case": set(), "statute": set(), "treaty": set()}
    doc = root.find_parent("html") or root
    for li in doc.select("#legislationLinks li[data-text]"):
        t = _norm(li["data-text"])
        if t and not S.PROVISION_RE.fullmatch(t) and not re.match(
                r"^(?:ss?|rr?|Rules?|Sections?|paras?|arts?|subs?)\b\.?\s*\(?\d", t, re.I):
            known["statute"].add(S._clean_name(t))
    for div in doc.select("#legislationLinks, #judgmentLinks"):
        div.decompose()
    for el in root.find_all(class_="reflex2-link"):
        if el.get("s") and not el.find_parent(class_="provision") and not el.find_parent("i"):
            span = soup.new_tag("span", attrs={"class": "provision", KEEP: "1"})
            el.wrap(span)
            # "section 88.11(8)" linked, "(d)" after the link: part of the provision
            nxt = span.next_sibling
            if isinstance(nxt, NavigableString):
                m = re.match(r"^(?:\([0-9A-Za-z.]+\))+", str(nxt))
                if m:
                    span.append(NavigableString(m.group(0)))
                    nxt.replace_with(str(nxt)[m.end():])
        elif not el.get("s"):
            it = el.find_parent("i")
            if it is not None and not it.get("class") and _norm(it.get_text()) == _norm(el.get_text()):
                it["class"] = ["statute"]
                known["statute"].add(S._clean_name(it.get_text()))
    for el in root.find_all(class_="reflex3-caselaw"):
        prev = el.previous_sibling
        hops = 0
        while prev is not None and hops < 3 and isinstance(prev, NavigableString) \
                and len(prev.strip(" ,\xa0\n")) == 0:
            prev = prev.previous_sibling
            hops += 1
        it = None
        if isinstance(prev, Tag):
            it = prev if prev.name == "i" else (prev.find("i") if prev.name == "b" and
                                                 len(prev.find_all("i")) == 1 else None)
        if it is not None and not it.get("class"):
            it["class"] = ["case-name"]
            known["case"].add(S._clean_name(it.get_text()))
    return known


def bold_italic_case_names(root: Tag) -> set[str]:
    """Alberta courts print case names in bold italics: <b><i>Comeau</i></b>. Tag them
    and drop the bold (the case-name style is bold already)."""
    names = set()
    for b in root.find_all(["b", "strong"]):
        if b.find_parent(["h2", "h3", "h4", "h5"]) is not None:
            continue
        kids = [c for c in b.contents if not (isinstance(c, NavigableString) and not c.strip())]
        if len(kids) == 1 and isinstance(kids[0], Tag) and kids[0].name in ("i", "em"):
            i = kids[0]
            i.name = "i"
            i["class"] = ["case-name"]
            names.add(S._clean_name(i.get_text()))
            b.unwrap()
        elif b.parent is not None and b.parent.name in ("i", "em") and \
                len([c for c in b.parent.contents if not (isinstance(c, NavigableString)
                                                         and not c.strip())]) == 1:
            i = b.parent
            i["class"] = ["case-name"]
            names.add(S._clean_name(i.get_text()))
            b.unwrap()
    return names


HONOURABLE_RE = re.compile(r"\b[Tt]he\s+Honourable\s+(?:(?:Mr\.?|Madam|Madame|Mrs\.?|Ms\.?)\s+)?")


def _lines(p: Tag) -> list[str]:
    """Text of p split at its <br> line breaks."""
    out, cur = [], []
    for node in p.descendants:
        if isinstance(node, Tag) and node.name == "br":
            out.append(_norm("".join(cur))); cur = []
        elif isinstance(node, NavigableString):
            cur.append(str(node))
    out.append(_norm("".join(cur)))
    return [l for l in out if l]


def _cell(soup, ps: list[Tag]) -> Tag:
    td = soup.new_tag("td")
    for p in ps:
        td.append(p)
    return td


def compact_cover(info: dict, soup) -> None:
    """SCC-style cover: citation | date, docket, registry side by side; the panel
    on one line; a reasons table ("Memorandum of Judgment: | Watson and
    Picard JJ.A."); the "Appeal from ..." block in one line, without
    "The Honourable Mr./Madam"."""
    blocks: list[Tag] = info["blocks"]
    panel = _panel(info)

    # 1. citation | date, docket, registry
    meta = [b for b in blocks if "cover-line" in (b.get("class") or [])
            and META_RE.match(_norm(b.get_text()))]
    if meta:
        left, right = [], []
        for b in meta:
            txt = _norm(b.get_text())
            m = META_RE.match(txt)
            label = m.group(1)
            label = label[0].upper() + label[1:].lower() if label.isupper() else label
            rest = txt[m.end():]
            p = soup.new_tag("p")
            p.append(_bold(soup, label + ":"))
            if label.lower() == "citation":
                # the full citation, as in the SCC cover table: "Style v. Cause, 2019 ABCA 468"
                full = info.get("citation") or ""
                if NEUTRAL_RE.search(full) and not NEUTRAL_RE.fullmatch(full.strip()):
                    rest = full
                p.append(NavigableString(" "))
                for k, part in enumerate(re.split(r"(\s(?:v\.?|c\.)\s)", rest)):
                    if k % 2:
                        p.append(NavigableString(" "))
                        it = soup.new_tag("i"); it.string = part.strip(); p.append(it)
                        p.append(NavigableString(" "))
                    elif part:
                        p.append(NavigableString(part))
            else:
                p.append(NavigableString(" " + rest))
            (left if label.lower() == "citation" else right).append(p)
        table = soup.new_tag("table", attrs={"class": "cover", KEEP: "1"})
        tr = soup.new_tag("tr")
        tr.append(_cell(soup, left))
        tr.append(_cell(soup, right))
        table.append(tr)
        at = blocks.index(meta[0])
        for b in meta:
            blocks.remove(b)
        blocks.insert(at, table)

    # 2. the panel on one line
    plist = [b for b in blocks if set(b.get("class") or []) & {"panel-label", "judge-name"}]
    if plist and panel:
        label = info["panel_label"] or "Coram:"
        p = new_p(soup, "panel-label")
        p.append(_bold(soup, label))
        p.append(NavigableString(" " + (info.get("panel_text") or fmt_judges([n for n, _ in panel], info))))
        at = blocks.index(plist[0])
        for b in plist:
            blocks.remove(b)
        blocks.insert(at, p)

    # 3. reasons table, as the SCC cover's
    rlines = [b for b in blocks if "reasons-line" in (b.get("class") or [])]
    entries = cover_entries(info)
    if rlines and entries:
        table = soup.new_tag("table", attrs={"class": "cover reasons", KEEP: "1"})
        for e in entries:
            label = re.split(r"\s+of\s+(?:the\s+)?(?:Honourable|Court)\b|\s*\bConcurred\s+in\b",
                             e["title"], maxsplit=1, flags=re.I)[0].strip(" :,")
            if e["authors"]:
                names = fmt_judges(e["authors"], info)
                if e["concurring"]:
                    names += f" ({fmt_judges(e['concurring'], info)} concurring)"
            else:
                names = "The Court"
            tr = soup.new_tag("tr")
            lp, rp = soup.new_tag("p"), soup.new_tag("p")
            lp.append(_bold(soup, label + ":"))
            rp.string = names
            tr.append(_cell(soup, [lp]))
            tr.append(_cell(soup, [rp]))
            table.append(tr)
        at = blocks.index(rlines[0])
        for b in rlines:
            blocks.remove(b)
        blocks.insert(at, table)

    # 4. "Appeal from the Judgment by Justice G.D. Marriott, dated ..., filed ... (2018 ABQB 476, ...)"
    lower = info["lower"]
    if lower is not None:
        lines = [HONOURABLE_RE.sub("", l) for l in _lines(lower)]
        if len(lines) == 1:
            lines = [re.sub(r"\s+([,)])", r"\1", lines[0])]
        lines = [re.sub(r"\(\s+", "(", re.sub(r"\s+([,)])", r"\1", l)) for l in lines]
        text = lines[0] if lines else ""
        for k, l in enumerate(lines[1:], 1):
            if k == 1 and text.endswith(" by"):
                text += " " + l
            elif l.startswith("("):
                text += " " + l
            else:
                text += ", " + (l[0].lower() + l[1:] if re.match(r"^(Dated|Filed)\b", l) else l)
        lower.clear()
        lower.string = text


def shorten_reasons_titles(root: Tag, info: dict) -> None:
    """Body titles: "Reasons for Judgment Reserved of the Honourable Madam Justice
    Greckol" -> "Reasons for Judgment Reserved of Greckol J.A."."""
    for p in root.find_all("p", class_="reasons-title"):
        txt = _norm(p.get_text())
        names = _names_in(txt)
        if not names:
            continue
        head = re.split(r"\s+of\s+(?:the\s+)?Honourable\b", txt, maxsplit=1, flags=re.I)[0]
        tail = re.split(r"\bConcurred\s+in\s+by\b", txt, maxsplit=1, flags=re.I)
        authors = _names_in(tail[0])
        out = f"{head} of {fmt_judges(authors, info)}"
        if len(tail) > 1:
            out += f" ({fmt_judges(_names_in(tail[1]), info)} concurring)"
        p.clear()
        p.append(_bold(BeautifulSoup("", "html.parser"), out))


def title_from_citation(cit: str) -> str:
    """Style of cause only: "Hays v Alberta (Director of SafeRoads), 2026 ABCA 383"
    -> "Hays v Alberta (Director of SafeRoads)"."""
    return re.sub(r",?\s*\d{4}\s+[A-Z]{2,8}\s+\d+\s*$", "", cit).strip() or cit or "Judgment"


def clean(html: str, css: str | None = None, colour: bool = True, bold: bool = True
          ) -> tuple[str, list[str], list[str], dict]:
    css = S.DEFAULT_CSS + CANLII_CSS if css is None else css
    try:
        soup = BeautifulSoup(html, "lxml")
    except Exception:
        soup = BeautifulSoup(html, "html.parser")
    log: list[str] = []
    root = (soup.select_one(".documentcontent") or soup.select_one("#document-content")
            or soup.body or soup)
    if not root.find(class_=re.compile(r"^WordSection")) and soup.select_one(".documentcontent"):
        pass
    # CanLII's own page title: "Hanofski v Chevalier, 2026 SKKB 199 (CanLII)"
    page_title = ""
    h = soup.select_one("h1.main-title")
    if h is not None:
        page_title = re.sub(r"\s*\(CanLII\)\s*$", "", _norm(h.get_text()))
    elif soup.title is not None:
        parts = [x.strip() for x in soup.title.get_text().split("|")]
        if len(parts) >= 2 and NEUTRAL_RE.search(parts[0]):
            page_title = f"{parts[1]}, {NEUTRAL_RE.search(parts[0]).group(0)}"
    # Word's table of contents and hidden text
    for t in root.find_all("p", class_=re.compile(r"^MsoToc")):
        t.decompose()
    for t in root.find_all(style=re.compile(r"display:\s*none")):
        if t.get("id") not in ("legislationLinks", "judgmentLinks"):
            t.decompose()
    for t in root.find_all("em"):
        t.name = "i"
    for t in root.find_all("strong"):
        t.name = "b"
    known = use_canlii_markup(root, soup)
    strip_canlii(root)
    S.strip_site_noise(root)
    before = S.reference_text(root)
    S.convert_dashes(root)

    cover, body = flatten_sections(root)
    info = build_cover(cover, soup)
    if page_title and (not info["citation"] or not re.search(r"\s(?:v\.?|c\.)\s|^Re\b|\(Re\)",
                                                             info["citation"])):
        info["citation"] = page_title          # the cover gives only the neutral citation
    compact_cover(info, soup)
    first_body = next((c for c in root.children if isinstance(c, Tag)
                       and c not in info["blocks"]), None)
    # put the rebuilt cover back at the top, in order
    anchor = first_body
    for blk in info["blocks"]:
        if anchor is not None:
            anchor.insert_before(blk)
        else:
            root.append(blk)
    body = [c for c in root.children if isinstance(c, Tag) and c not in info["blocks"]]
    map_body(body, soup)
    end_matter(root, soup)
    shorten_reasons_titles(root, info)
    log.append(f"cover: {info['citation'] or 'no citation line found'}; panel of "
               f"{len(info['panel'])}")
    if info["lower"] is None:
        log.append("no 'Appeal from ...' line (first-instance decision)")

    known["case"] |= bold_italic_case_names(root)
    S.convert_footnotes(root, soup)
    for p in root.select("div.footnote p"):
        _set(p, "footnote-text")
    S.unwrap_links(root)
    S.simplify_spans(root, soup)
    for t in root.find_all(True):                 # what map_blocks does in the SCC tool
        if t.name in ("p", "h2", "h3", "h4", "h5") or t.get(KEEP):
            if t.name == "p" and not t.get(KEEP):
                t.attrs = {}
            continue
        if t.name in ("i",) and t.get("class"):
            t.attrs = {"class": t["class"]}
            continue
        t.attrs = {}
    for t in root.find_all("table"):
        if "cover" not in (t.get("class") or []):
            t["class"] = ["data"]
    S.unwrap_whitespace_inline(root)
    for name in ("i", "b", "u", "sup"):
        S.merge_adjacent(root, name)
    S.join_split_case_names(root)
    S.normalise_whitespace(root)
    S.remove_empty(root)
    S.normalise_whitespace(root)
    for p in root.find_all("p", class_="plain"):
        del p["class"]

    S.tag_paragraph_numbers(root, soup)
    counts = S.classify_italics(root, known)
    nprov = S.tag_provisions(root, soup)
    log.append(f"tagged {counts['case-name']} case names, {counts['statute']} "
               f"statute names, {nprov} provisions")
    problems = S.verify(before, root)
    log.append(f"verified {len(before)} numbered paragraphs/footnotes: "
               + ("all text unchanged" if not problems else f"{len(problems)} problem(s)"))

    if info["lower"] is None and info["blocks"]:
        # the cover still ends here (one column above, two below), with no text
        ph = new_p(soup, "lower-court", text="\u00a0")
        last = info["blocks"][-1]
        if last.parent is not None:
            last.insert_after(ph)
    headers = mark_reasons_sets(root, info, log)
    normalise_heading_levels(root)
    for h in headers:
        log.append(f"running header: {h}")
    S.wrap_judgment(root, soup)
    container = soup.new_tag("div")
    for child in list(root.contents):
        container.append(child.extract())
    if css:
        css += S.tag_css(colour, bold)
    title = title_from_citation(info["citation"])
    out = S.build_output(title, container, css, None, "en")
    return out, log, problems, info


CANLII_CSS = """
/* CanLII additions */
p.court { font-weight: bold; }
p.cover-line, p.panel-label, p.judge-name, p.reasons-line { margin: 0 0 .25em; }
p.judge-name { margin: 0; }
p.reasons-line { margin-top: 1em; }
p.reasons-title { text-align: center; font-weight: bold; margin: 2em 0 1em; }
p.list { margin-left: 2em; }
p.signature { text-align: right; margin: 0; }
table.data { border-collapse: collapse; margin: 1em 0; font-size: .94em; }
table.data td, table.data th { border: 1px solid #999; padding: .2em .5em; vertical-align: top; }
table.data td p { margin: 0; }
"""


def file_stem(citation: str) -> str:
    """'Hays v Alberta (Director of SafeRoads), 2026 ABCA 383'
    -> 'Hays v Alberta (Director of SafeRoads) (2026 ABCA 383)'"""
    m = re.match(r"^(.*?),\s*(\d{4}\s+[A-Z]{2,8}\s+\d+)\s*$", citation)
    stem = f"{m.group(1)} ({m.group(2)})" if m else (citation or "Decision")
    return re.sub(r'[\\/:*?"<>|]+', "", stem).strip()[:150]


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Clean court decision HTML copied from CanLII.")
    ap.add_argument("inputs", nargs="+", type=Path)
    ap.add_argument("-o", "--output", type=Path)
    ap.add_argument("-d", "--outdir", type=Path)
    ap.add_argument("--no-colour", action="store_true")
    ap.add_argument("--no-bold", action="store_true")
    args = ap.parse_args(argv)
    status = 0
    for src in args.inputs:
        html = src.read_text(encoding="utf-8", errors="replace")
        out, log, problems, info = clean(html, colour=not args.no_colour, bold=not args.no_bold)
        dest = args.output or (args.outdir or src.parent) / f"{src.stem}.clean.html"
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_text(out, encoding="utf-8")
        print(f"{src} -> {dest}")
        for line in log:
            print("  " + line)
        for p in problems:
            print("  WARNING " + p, file=sys.stderr)
            status = 1
    return status


if __name__ == "__main__":
    sys.exit(main())

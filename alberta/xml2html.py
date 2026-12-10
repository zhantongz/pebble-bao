#!/usr/bin/env python3
"""xml2html: turn Alberta Legislation XML (from akp2xml.py) into one simple, clean HTML page.

Usage:
    python3 xml2html.py act.xml [-o act.html] [--no-toc] [--no-history]

Output: a single self-contained HTML file. Semantic tags and class names, one small
embedded stylesheet (easy to replace), no scripts. Every section and unit keeps the
id from the XML (so links like act.html#s1_1_b work) and carries its full citation in
data-cite, e.g. data-cite="Health Professions Act, RSA 2000, c H-7, s 1(1)(b)".

Class names:  part, division, schedule, section, subsection, clause, subclause,
paragraph, subparagraph, form, form-line, label, marginal-note, continued, repealed,
note, history, unclassified, toc
"""
import argparse, sys
import xml.etree.ElementTree as ET
from html import escape

UNITS = ("Subsection", "Clause", "Subclause", "Paragraph", "Subparagraph")

CSS = """
:root { --text:#1b1b1b; --muted:#6a6a6a; --rule:#e2e2e2; --accent:#1f4e79; }
html { -webkit-text-size-adjust:100%; }
body { margin:0 auto; max-width:46rem; padding:2.5rem 1.25rem 4rem; color:var(--text); background:#fff;
       font-family: Charter, "Bitstream Charter", "Sitka Text", Cambria, "Iowan Old Style", Georgia, serif;
       font-size:1.0625rem; line-height:1.6; }
h1, h2, h3, h4, .toc { font-family: system-ui, -apple-system, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif; }
h1 { font-size:1.75rem; line-height:1.25; margin:0 0 .5rem; }
h2 { font-size:1.25rem; margin:3rem 0 1rem; padding-top:1rem; border-top:1px solid var(--rule); }
h3 { font-size:1.05rem; margin:2rem 0 .75rem; }
h4.marginal-note { font-size:.95rem; margin:0 0 .3rem; }
header .citation { font-style:italic; margin:.25rem 0; }
header .meta { color:var(--muted); font-size:.9rem; margin:.25rem 0; }
p { margin:.35rem 0; }
.enacting { font-style:italic; margin:1.5rem 0; }
section.section { margin:1.6rem 0; }
.clause, .subclause, .paragraph, .subparagraph { margin-left:1.75rem; }
.label { font-weight:600; color:inherit; text-decoration:none; margin-right:.35em; }
.label + .label { margin-left:-.35em; }
a.label:hover { color:var(--accent); text-decoration:underline; }
dfn { font-style:normal; font-weight:600; }
.continued { margin-left:0; }
.repealed { color:var(--muted); }
.note { color:var(--muted); font-style:italic; font-size:.9rem; }
.history { color:var(--muted); font-size:.8rem; margin-top:.4rem; }
.unclassified { border-left:3px solid #e0c36b; padding-left:.6rem; }
section.form { margin:2rem 0; padding:1rem 1.25rem; border:1px solid var(--rule); border-radius:4px; }
.form-line { margin:.2rem 0; font-size:.95rem; }
table { border-collapse:collapse; margin:.75rem 0; font-size:.95rem; }
td { border:1px solid var(--rule); padding:.3rem .6rem; vertical-align:top; }
.toc { font-size:.9rem; margin:2rem 0; }
.toc ul { list-style:none; padding-left:1rem; margin:.2rem 0; }
.toc > ul { padding-left:0; }
.toc a { color:var(--accent); text-decoration:none; }
.toc a:hover { text-decoration:underline; }
.toc details > summary { cursor:pointer; }
:target { background:#fff4cc; }
@media print { body { max-width:none; font-size:11pt; } .toc { display:none; } a { color:inherit; } }
"""


def inline(el):
    """Mixed content -> HTML string."""
    out = [escape(el.text or "")]
    for ch in el:
        inner = escape("".join(ch.itertext()))
        if ch.tag == "DefinedTerm":
            out.append(f"“<dfn>{inner}</dfn>”")
        elif ch.tag == "XRefExternal":
            out.append(f'<i class="act">{inner}</i>')
        elif ch.tag == "Emphasis":
            out.append(f"<i>{inner}</i>")
        else:
            out.append(inner)
        out.append(escape(ch.tail or ""))
    return "".join(out).strip()


class Renderer:
    def __init__(self, root, history=True):
        self.root, self.history = root, history
        self.cite = root.findtext("Identification/Citation") or root.findtext("Identification/ShortTitle") or ""
        self.out = []

    def w(self, s):
        self.out.append(s)

    def attrs(self, el, cls):
        a = f' class="{cls}"'
        if el.get("id"):
            a += f' id="{escape(el.get("id"))}"'
        if el.get("pinpoint"):
            a += f' data-cite="{escape(self.cite + ", " + el.get("pinpoint"))}"'
        return a

    def label(self, el):
        lab = el.findtext("Label") or ""
        if not lab:
            return ""
        return f'<a class="label" href="#{escape(el.get("id", ""))}">{escape(lab)}</a>'

    # -- containers
    def container(self, el, depth):
        for ch in el:
            self.block(ch, depth)

    def block(self, ch, depth, carry=""):
        t = ch.tag
        if t in ("Part", "Division"):
            h = min(depth, 6)
            title = ch.findtext("TitleText") or ""
            self.w(f'<section{self.attrs(ch, t.lower())}>')
            self.w(f'<h{h}><span class="part-label">{escape(ch.findtext("Label") or "")}</span>'
                   f'{"<br>" + escape(title) if title else ""}</h{h}>')
            self.container(ch, depth + 1)
            self.w("</section>")
        elif t == "Form":
            title = ch.findtext("TitleText") or ""
            self.w(f'<section{self.attrs(ch, "form")}>')
            self.w(f'<h{min(depth, 6)}>{escape(ch.findtext("Label") or "")}'
                   f'{" " + escape(title) if title else ""}</h{min(depth, 6)}>')
            for sub in ch:
                if sub.tag == "Unclassified":   # form lines are plain text, not flagged
                    self.w(f'<p class="form-line">{inline(sub)}</p>')
                else:
                    self.block(sub, depth + 1)
            self.w("</section>")
        elif t == "Heading":
            h = min(depth, 6)
            self.w(f'<h{h} class="heading">{escape(ch.findtext("TitleText") or "")}</h{h}>')
        elif t == "Section":
            self.unit(ch, "section")
        elif t in UNITS:
            self.unit(ch, t.lower(), carry)
        elif t == "Text":
            self.w(f"<p>{carry}{inline(ch)}</p>")
        elif t == "ContinuedText":
            self.w(f'<p class="continued">{inline(ch)}</p>')
        elif t == "Repealed":
            self.w(f'<p class="repealed">{carry}{escape(ch.text or "")}</p>')
        elif t == "Note":
            for p in ch.findall("Text"):
                self.w(f'<p class="note">{escape(p.text or "")}</p>')
        elif t == "HistoricalNote":
            if self.history:
                items = "; ".join(escape(i.text or "") for i in ch.findall("HistoricalNoteSubItem"))
                self.w(f'<p class="history">{items}</p>')
        elif t == "Table":
            self.w("<table>")
            for row in ch.findall("Row"):
                self.w("<tr>" + "".join(f"<td>{inline(c)}</td>" for c in row.findall("Cell")) + "</tr>")
            self.w("</table>")
        elif t == "Unclassified":
            src = ch.get("sourceClass") or ch.get("sourceTag") or ""
            self.w(f'<p class="unclassified" data-source="{escape(src)}">{inline(ch)}</p>')
        # Label, TitleText, MarginalNote are rendered by their parent

    def unit(self, el, cls, carry=""):
        self.w(f"<{'section' if cls == 'section' else 'div'}{self.attrs(el, cls)}>")
        mn = el.find("MarginalNote")
        if mn is not None:
            self.w(f'<h4 class="marginal-note">{inline(mn)}</h4>')
        # The label goes in front of the unit's first line. If the unit has no text of
        # its own (e.g. "1(1) In this Act"), it is carried into the first child.
        carry = carry + self.label(el)
        for ch in el:
            if ch.tag in ("Label", "MarginalNote"):
                continue
            if carry and ch.tag in ("Text", "Repealed") + UNITS:
                self.block(ch, 0, carry)
                carry = ""
            else:
                if carry and ch.tag not in ("HistoricalNote", "Note"):
                    self.w(f"<p>{carry}</p>")
                    carry = ""
                self.block(ch, 4)
        if carry:
            self.w(f"<p>{carry}</p>")
        self.w(f"</{'section' if cls == 'section' else 'div'}>")

    # -- table of contents
    def toc(self):
        self.w('<nav class="toc"><details><summary><strong>Contents</strong></summary><ul>')
        def sec_items(el):
            for ch in el:
                if ch.tag == "Section":
                    note = "".join(ch.find("MarginalNote").itertext()) if ch.find("MarginalNote") is not None else ""
                    self.w(f'<li><a href="#{escape(ch.get("id"))}">{escape(ch.findtext("Label") or "")}'
                           f'{" " + escape(note) if note else ""}</a></li>')
                elif ch.tag in ("Part", "Division"):
                    self.w(f'<li><a href="#{escape(ch.get("id"))}">{escape(ch.findtext("Label") or "")} '
                           f'{escape(ch.findtext("TitleText") or "")}</a><ul>')
                    sec_items(ch)
                    self.w("</ul></li>")
        body = self.root.find("Body")
        if body is not None:
            sec_items(body)
        for s in self.root.findall("Schedule"):
            self.w(f'<li><a href="#{escape(s.get("id"))}">{escape(s.findtext("Label") or "")}'
                   f'{" " + escape(s.findtext("TitleText")) if s.findtext("TitleText") else ""}</a>')
            forms = s.findall(".//Form")
            if forms:
                self.w("<ul>" + "".join(
                    f'<li><a href="#{escape(f.get("id"))}">{escape(f.findtext("Label") or "")}'
                    f'{" " + escape(f.findtext("TitleText")) if f.findtext("TitleText") else ""}</a></li>'
                    for f in forms) + "</ul>")
            self.w("</li>")
        self.w("</ul></details></nav>")

    def render(self, toc=True):
        r = self.root
        ident = r.find("Identification")
        short = ident.findtext("ShortTitle") or ""
        self.w("<!DOCTYPE html>")
        self.w('<html lang="en"><head><meta charset="utf-8">')
        self.w('<meta name="viewport" content="width=device-width, initial-scale=1">')
        self.w(f"<title>{escape(short)}</title><style>{CSS}</style></head><body>")
        self.w(f'<header><h1>{escape(short)}</h1><p class="citation">{escape(self.cite)}</p>')
        meta = []
        if ident.findtext("EnablingAct"):
            meta.append(f'Made under the <i class="act">{escape(ident.findtext("EnablingAct"))}</i>')
        if ident.findtext("ConsolidatedUpTo"):
            meta.append(f'Consolidated up to {escape(ident.findtext("ConsolidatedUpTo"))}')
        if ident.findtext("CurrentToDate"):
            meta.append(f'Current to {escape(ident.findtext("CurrentToDate"))}')
        for m in meta:
            self.w(f'<p class="meta">{m}</p>')
        self.w("</header>")
        if toc:
            self.toc()
        self.w("<main>")
        for en in r.findall("Introduction/Enacts/Text"):
            self.w(f'<p class="enacting">{inline(en)}</p>')
        body = r.find("Body")
        if body is not None:
            self.container(body, 2)
        for s in r.findall("Schedule"):
            title = s.findtext("TitleText")
            self.w(f'<section{self.attrs(s, "schedule")}>')
            self.w(f'<h2>{escape(s.findtext("Label") or "")}{"<br>" + escape(title) if title else ""}</h2>')
            self.container(s, 3)
            self.w("</section>")
        self.w("</main></body></html>")
        return "\n".join(self.out) + "\n"


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("input")
    ap.add_argument("-o", "--output")
    ap.add_argument("--no-toc", action="store_true", help="leave out the table of contents")
    ap.add_argument("--no-history", action="store_true", help="leave out amendment history")
    a = ap.parse_args(argv)
    root = ET.parse(a.input).getroot()
    html = Renderer(root, history=not a.no_history).render(toc=not a.no_toc)
    if a.output:
        open(a.output, "w", encoding="utf-8").write(html)
    else:
        sys.stdout.write(html)


if __name__ == "__main__":
    main()

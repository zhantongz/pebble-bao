#!/usr/bin/env python3
"""
canlii_docx.py - Word file for a Court of Appeal of Alberta decision, in the
same layout as the SCC Cleaner's to_docx.py (cover in one column, judgment in
two columns with hyphenation, Garamond, quotes indented, running headers
naming whose reasons are on each page, page numbers).

Uses ../to_docx.py as is. Only two things are added for CanLII decisions, in this process
only (the SCC tool is not changed):
  * styles for the extra blocks: reasons titles, indented lists, signatures
  * the running headers come from canlii_clean.py (data-reasons on the first
    element of each set of reasons) instead of the SCC reasons table

Usage
  python3 canlii_docx.py decision.html                 # -> decision.docx
  python3 canlii_docx.py decision.html -o out.docx
"""
from __future__ import annotations

import argparse
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
for cand in (HERE.parent, HERE, HERE / "scc"):
    if (cand / "to_docx.py").exists():
        sys.path.insert(0, str(cand))
        break
import to_docx as D  # noqa: E402
from bs4 import BeautifulSoup  # noqa: E402

sys.path.insert(0, str(HERE))
import canlii_clean  # noqa: E402

D.LOOK.update({
    "Reasons Title": dict(size=11, bold=True, align="center", space_before=12, space_after=8),
    "List Text":     dict(size=11, left=0.75, align="justify", space_before=4, space_after=4),
    "Signature":     dict(size=11, align="right", space_before=0, space_after=0),
})
from docx.enum.text import WD_ALIGN_PARAGRAPH  # noqa: E402
D.ALIGNS.setdefault("right", WD_ALIGN_PARAGRAPH.RIGHT)
D.STYLES.update({"reasons-title": "Reasons Title", "list": "List Text",
                 "signature": "Signature"})


def mark_reasons(soup: BeautifulSoup) -> list[str]:
    headers = []
    for el in soup.find_all(attrs={"data-reasons": True}):
        headers.append(el["data-reasons"])
        del el["data-reasons"]
        marker = soup.new_tag("div", attrs={"custom-style": D.MARKER_STYLE})
        mp = soup.new_tag("p")
        mp.string = headers[-1]
        marker.append(mp)
        el.insert_before(marker)
    return headers


D.mark_reasons = mark_reasons       # prepare() looks it up at call time


def convert_html(raw: str, dst: Path, colour: bool = True, bold: bool = True,
                 quiet: bool = True) -> tuple[str, list[str], list[str], dict]:
    """Clean raw CanLII HTML, write the Word file to dst; returns the clean
    HTML (with stylesheet), the log, any text-check problems and the cover info."""
    clean_html, log, problems, info = canlii_clean.clean(raw, colour=colour, bold=bold)
    bare, _, _, _ = canlii_clean.clean(raw, css="", colour=colour, bold=bold)
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / "clean.html"
        src.write_text(bare, encoding="utf-8")
        D.convert(src, dst, quiet=quiet, colour=colour, bold=bold)
    # the reading copy does not need the header markers
    soup = BeautifulSoup(clean_html, "html.parser")
    for el in soup.find_all(attrs={"data-reasons": True}):
        del el["data-reasons"]
    return str(soup), log, problems, info


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="CanLII decision HTML -> Word (+ clean HTML).")
    ap.add_argument("inputs", nargs="+", type=Path)
    ap.add_argument("-o", "--output", type=Path, help="output .docx (single input only)")
    ap.add_argument("-d", "--outdir", type=Path)
    ap.add_argument("--html", action="store_true", help="also write the single-column HTML")
    ap.add_argument("--no-colour", action="store_true")
    ap.add_argument("--no-bold", action="store_true")
    args = ap.parse_args(argv)
    status = 0
    for src in args.inputs:
        raw = src.read_text(encoding="utf-8", errors="replace")
        if args.output:
            dst = args.output
        else:
            info = canlii_clean.clean(raw, css="")[3]
            dst = (args.outdir or src.parent) / f"{canlii_clean.file_stem(info['citation'])}.docx"
        dst.parent.mkdir(parents=True, exist_ok=True)
        html, log, problems, info = convert_html(raw, dst, not args.no_colour, not args.no_bold)
        if args.html:
            dst.with_suffix(".html").write_text(html, encoding="utf-8")
        print(f"{src} -> {dst}")
        for line in log:
            print("  " + line)
        for p in problems:
            print("  WARNING " + p, file=sys.stderr)
            status = 1
    return status


if __name__ == "__main__":
    sys.exit(main())

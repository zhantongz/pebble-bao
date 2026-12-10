#!/usr/bin/env python3
"""
Alberta Legislation: a small local web app to read, search and cite Alberta
Acts and regulations, built on akp2xml.py (King's Printer HTML -> XML) and
xml2html.py (XML -> readable HTML).

  /                         library, citation lookup and search
  /<act>                    the act, with a contents list and pinpoint links
  /<act>/<pinpoint>         jumps to a provision, e.g.
                            /alberta-rules-of-court/r3.2_2 or .../r 3.2(2)
  /<act>.xml                the act's XML
  /search?q=...             search every act (words or a citation like "r 3.2(2)")
  /add                      add an act from a saved King's Printer page

Acts in data/ ship with the app. Acts added through /add are kept in
ALBERTA_LIBRARY (default: a folder in the temp directory) and replace a
shipped act with the same name.

Run:  python3 app.py            then open http://localhost:8002
      (or use the Docker setup in the main README.md)
"""
from __future__ import annotations

import html as htmllib
import importlib.util
import os
import re
import sys
import tempfile
import threading
import xml.etree.ElementTree as ET
from pathlib import Path

from flask import Flask, abort, jsonify, redirect, request, send_file, url_for

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import akp2xml   # noqa: E402
import xml2html  # noqa: E402

# the SCC app's page styling and saved-page readers (MHTML, Web Archive, ZIP)
_scc_path = next(p / "app.py" for p in (HERE.parent, HERE / "scc") if (p / "app.py").exists()
                 and (p / "scc_clean.py").exists())
_spec = importlib.util.spec_from_file_location("scc_app", _scc_path)
scc_app = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(scc_app)

DATA = HERE / "data"
LIBRARY = Path(os.environ.get("ALBERTA_LIBRARY",
                              Path(tempfile.gettempdir()) / "alberta-library"))
MAX_BYTES = 80 * 1024 * 1024
SLUG_RE = re.compile(r"[a-z0-9][a-z0-9-]{0,80}")

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_BYTES
app.config["MAX_FORM_MEMORY_SIZE"] = MAX_BYTES
_lock = threading.Lock()


# ------------------------------------------------------------------ the library
def slugify(title: str) -> str:
    s = title.lower().replace("’", "").replace("'", "")
    s = re.sub(r"[^a-z0-9]+", "-", s).strip("-")
    return s[:80] or "act"


def pin_key(s: str) -> str:
    """A pinpoint as typed ("s 1(1)(b.1)", "R. 3.2 (2)", "section 3", "r3.2_2")
    reduced to a form we can look up."""
    s = s.lower().replace("’", "'")
    s = re.sub(r"\b(sections?|ss?\.?|rules?|rr?\.?)\s*(?=\d)", "", s)
    s = re.sub(r"\b(schedule|sched\.?)\s*", "sch", s)
    s = re.sub(r"[\s,.]+$", "", s)
    return re.sub(r"[\s,]", "", s)


def id_key(unit_id: str, pinpoint: str) -> list[str]:
    """Lookup keys for one unit: its id, its pinpoint, and the pinpoint without
    the leading s / r (so "3.2(2)" finds r 3.2(2))."""
    keys = {unit_id.lower(), pin_key(pinpoint)}
    if pinpoint:
        keys.add(pin_key(re.sub(r"^[sr]\s+", "", pinpoint)))
    return [k for k in keys if k]


def own_text(el) -> str:
    """The unit's own words: marginal note, text and continued text, not its children."""
    parts = []
    for ch in el:
        if ch.tag in ("MarginalNote", "Text", "ContinuedText", "Repealed", "TitleText", "Unclassified"):
            parts.append(" ".join("".join(ch.itertext()).split()))
        elif ch.tag == "Table":
            parts.append(" ".join(" ".join(c.itertext()) for c in ch.iter("Cell")))
    return " ".join(p for p in parts if p)


class Act:
    def __init__(self, path: Path, shipped: bool):
        self.path, self.shipped = path, shipped
        self.slug = path.stem
        self.root = ET.parse(path).getroot()
        ident = self.root.find("Identification")
        self.short = ident.findtext("ShortTitle") or self.slug
        self.cite = ident.findtext("Citation") or self.short
        self.kind = "Regulation" if self.root.tag == "Regulation" else "Act"
        self.current_to = ident.findtext("CurrentToDate") or ""
        self.consolidated = ident.findtext("ConsolidatedUpTo") or ""
        self.enabling = ident.findtext("EnablingAct") or ""
        self.units: list[dict] = []          # every element with an id, in order
        self.lookup: dict[str, dict] = {}
        for el in self.root.iter():
            uid = el.get("id")
            if not uid:
                continue
            pin = el.get("pinpoint") or ""
            label = el.findtext("Label") or ""
            title = el.findtext("TitleText") or ""
            u = {"id": uid, "pin": pin or " ".join(x for x in (label, title) if x),
                 "cite": f"{self.cite}, {pin}" if pin else self.cite,
                 "note": " ".join("".join(el.find("MarginalNote").itertext()).split())
                 if el.find("MarginalNote") is not None else "",
                 "text": own_text(el)}
            self.units.append(u)
            for k in id_key(uid, pin):
                self.lookup.setdefault(k, u)
        self._html: str | None = None

    @property
    def html(self) -> str:
        if self._html is None:
            self._html = xml2html.Renderer(self.root).render(toc=True)
        return self._html

    def find(self, pinpoint: str) -> dict | None:
        raw = pinpoint.strip().lower()
        if raw in self.lookup and self.lookup[raw]["id"].lower() == raw:   # a stable id such as r3.2_2
            return self.lookup[raw]
        k = pin_key(pinpoint)
        if k in self.lookup:
            return self.lookup[k]
        # "r 3.2(2)(a)(i)" when only r 3.2(2)(a) exists: fall back to the nearest parent
        while re.search(r"\([^()]*\)$", k):
            k = re.sub(r"\([^()]*\)$", "", k)
            if k in self.lookup:
                return self.lookup[k]
        return None


_acts: dict[str, Act] = {}
_mtimes: dict[Path, float] = {}


def acts() -> dict[str, Act]:
    """All acts, shipped first, then added ones (which replace a shipped act of the same name).
    Re-read when a file changes."""
    with _lock:
        files = [(p, True) for p in sorted(DATA.glob("*.xml"))]
        if LIBRARY.is_dir():
            files += [(p, False) for p in sorted(LIBRARY.glob("*.xml"))]
        seen = {}
        for p, shipped in files:
            if p.stem in seen and shipped:
                continue
            seen[p.stem] = (p, shipped)
        for slug, (p, shipped) in seen.items():
            mt = p.stat().st_mtime
            if slug not in _acts or _acts[slug].path != p or _mtimes.get(p) != mt:
                _acts[slug] = Act(p, shipped)
                _mtimes[p] = mt
        for slug in list(_acts):
            if slug not in seen:
                del _acts[slug]
        return dict(sorted(_acts.items(), key=lambda kv: kv[1].short.lower()))


def get_act(slug: str) -> Act:
    act = acts().get(slug)
    if act is None:
        abort(404)
    return act


# ------------------------------------------------------------------ search
CITE_Q = re.compile(r"^\s*(?:(?:s|ss|r|rr|section|rule)\.?\s*)?\d+(?:\.\d+)*[a-z]?(?:\.\d+)?\s*(?:\([^()]+\)\s*)*$", re.I)


def search(q: str, only: str | None = None, limit: int = 200) -> tuple[list[dict], int]:
    """Exact pinpoint matches first, then units containing every word of the query."""
    q = q.strip()
    results, total = [], 0
    pool = [a for a in acts().values() if not only or a.slug == only]
    if CITE_Q.match(q):
        for a in pool:
            u = a.lookup.get(pin_key(q)) or a.lookup.get(pin_key(re.sub(r"^\s*[a-z]+\.?\s*", "", q, flags=re.I)))
            if u:
                results.append({"act": a, "u": u, "exact": True})
    words = [w for w in re.findall(r"[\w’'.-]+", q.lower()) if len(w) > 1 or w.isdigit()]
    if not words:
        return results, len(results)
    phrase = q.lower().strip('"')
    for a in pool:
        for u in a.units:
            hay = (u["note"] + " " + u["text"]).lower()
            if all(w in hay for w in words):
                total += 1
                if len(results) < limit:
                    results.append({"act": a, "u": u, "exact": False,
                                    "rank": (0 if phrase in u["note"].lower() else 1 if phrase in hay else 2)})
    exact = [r for r in results if r["exact"]]
    rest = sorted((r for r in results if not r["exact"]), key=lambda r: r["rank"])
    return exact + rest, total + len(exact)


def snippet(text: str, words: list[str], width: int = 220) -> str:
    low = text.lower()
    at = min((low.find(w) for w in words if w in low), default=0)
    start = max(0, at - width // 3)
    s = text[start:start + width]
    out = htmllib.escape(("…" if start else "") + s + ("…" if start + width < len(text) else ""))
    for w in sorted(set(words), key=len, reverse=True):
        out = re.sub("(" + re.escape(htmllib.escape(w)) + ")", r"<mark>\1</mark>", out, flags=re.I)
    return out


# ------------------------------------------------------------------ pages
TITLE = "Alberta Legislation"
SUB = "Read, search and cite Alberta Acts and regulations, with a link for every provision."
EXTRA_CSS = """
input[type=text], input[type=search] { display:block; width:100%; padding:10px 11px; border:1px solid #aab3bd; border-radius:3px; font:inherit; background:#fff; }
input:focus-visible { outline:2px solid #3775ad; outline-offset:2px; }
.row { display:flex; gap:9px; align-items:stretch; } .row input { flex:1; } .row .btn { margin:0; }
.hint { color:var(--muted); font-size:13px; margin:0 0 9px; }
.acts { list-style:none; margin:0; padding:0; }
.acts li { padding:10px 0; border-top:1px solid var(--line); } .acts li:first-child { border-top:0; padding-top:0; }
.acts a.t { font-weight:600; color:var(--navy); text-decoration:none; font-size:16px; } .acts a.t:hover { text-decoration:underline; }
.acts .c { font-style:italic; } .acts .m { color:var(--muted); font-size:13px; }
.acts .m a { color:var(--muted); }
.tag { display:inline-block; font-size:11px; padding:0 6px; border:1px solid var(--line); border-radius:9px; color:var(--muted); margin-left:6px; vertical-align:2px; }
.results { list-style:none; padding:0; margin:0; }
.results li { padding:10px 0; border-top:1px solid var(--line); }
.results li:first-child { border-top:0; padding-top:0; }
.results a { color:var(--navy); font-weight:600; text-decoration:none; } .results a:hover { text-decoration:underline; }
.results .n { font-weight:500; } .results .x { font-size:14px; margin-top:2px; } .results .a { color:var(--muted); font-size:13px; font-style:italic; }
mark { background:#fff1b8; color:inherit; padding:0 1px; }
select { padding:9px 8px; border:1px solid #aab3bd; border-radius:3px; font:inherit; background:#fff; max-width:45%; }
.crumb { font-size:13px; margin:6px 0 0; } .crumb a { color:inherit; }
"""


def page(body: str, title: str = TITLE, sub: str = SUB, extra_head: str = "") -> str:
    return ('<!doctype html><html lang="en"><head><meta charset="utf-8">'
            '<meta name="viewport" content="width=device-width,initial-scale=1">'
            '<link rel="preconnect" href="https://fonts.bunny.net">'
            '<link rel="stylesheet" href="https://fonts.bunny.net/css?family=roboto:400,500,700&display=swap">'
            f'<title>{htmllib.escape(title)}</title><style>' + scc_app.STYLE + EXTRA_CSS + "</style>"
            + extra_head + "</head><body>"
            f'<header><div class="header-inner"><h1>{htmllib.escape(title)}</h1>'
            f'<p class="sub">{sub}</p></div></header><main>' + body + "</main></body></html>")


def act_options(selected: str = "", blank: str = "") -> str:
    opts = [f'<option value="">{htmllib.escape(blank)}</option>'] if blank else []
    for a in acts().values():
        sel = " selected" if a.slug == selected else ""
        opts.append(f'<option value="{a.slug}"{sel}>{htmllib.escape(a.short)}</option>')
    return "".join(opts)


@app.get("/")
def index():
    items = []
    for a in acts().values():
        meta = [a.kind]
        if a.current_to:
            meta.append(f"current to {a.current_to}")
        if a.consolidated:
            meta.append(f"consolidated up to Alta Reg {htmllib.escape(a.consolidated)}")
        meta.append(f'<a href="{url_for("xml_file", slug=a.slug)}">XML</a>')
        items.append(f'<li><a class="t" href="{url_for("read", slug=a.slug)}">{htmllib.escape(a.short)}</a>'
                     + ("" if a.shipped else '<span class="tag">added</span>')
                     + f'<div class="c">{htmllib.escape(a.cite)}</div>'
                     f'<div class="m">{" · ".join(meta)}</div></li>')
    body = f"""
<section aria-labelledby="go-heading"><div class="section-heading"><h2 id="go-heading">Go to a provision</h2></div>
<div class="section-body">
<form action="{url_for('go')}" method="get">
<p class="hint">Pick the Act or regulation, then type the pinpoint the way you would cite it: <kbd>s 1(1)(b.1)</kbd>, <kbd>r 3.2(2)</kbd>, <kbd>sch 3, s 4(2)</kbd>.</p>
<div class="row"><select name="act" aria-label="Act or regulation">{act_options()}</select>
<input type="text" name="pin" placeholder="r 3.2(2)" aria-label="Pinpoint" required>
<button class="btn" type="submit">Go</button></div></form></div></section>

<section aria-labelledby="search-heading"><div class="section-heading"><h2 id="search-heading">Search</h2></div>
<div class="section-body">
<form action="{url_for('search_page')}" method="get">
<div class="row"><input type="search" name="q" placeholder="limitation period, or r 4.33" aria-label="Search words" required>
<select name="act" aria-label="Where to search">{act_options(blank="All legislation")}</select>
<button class="btn" type="submit">Search</button></div></form></div></section>

<section aria-labelledby="lib-heading"><div class="section-heading"><h2 id="lib-heading">Legislation</h2></div>
<div class="section-body"><ul class="acts">{"".join(items)}</ul>
<p class="again"><a href="{url_for('add')}">Add an Act or regulation from King's Printer</a></p></div></section>

<details class="help"><summary>Help</summary>
<p>Every provision has its own link. In an Act, click a provision's number (like <strong>(2)</strong>) to copy its full citation, for example <em>Alberta Rules of Court</em>, Alta Reg 124/2010, r 3.2(2), or a link straight to it.</p>
<p>Links look like <code>{url_for('read', slug='alberta-rules-of-court')}/r3.2_2</code>. You can also type the citation itself in the address: <code>…/alberta-rules-of-court/r 3.2(2)</code>.</p>
<p>The text comes from the Alberta King's Printer. It is not the official version; check King's Printer before relying on it.</p></details>"""
    return page(body)


@app.get("/go")
def go():
    slug, pin = request.args.get("act", ""), request.args.get("pin", "")
    return redirect(url_for("pinpoint", slug=slug, pin=pin.strip() or "-"))


@app.get("/<slug>")
def read(slug: str):
    if slug.endswith(".xml"):
        return xml_file(slug[:-4])
    act = get_act(slug)
    return reader_page(act)


@app.get("/<slug>.xml")
def xml_file(slug: str):
    act = get_act(slug)
    return send_file(act.path, mimetype="application/xml", download_name=f"{slug}.xml")


@app.get("/<slug>/<path:pin>")
def pinpoint(slug: str, pin: str):
    act = get_act(slug)
    u = act.find(pin)
    if u is None:
        body = (f'<section><div class="section-body"><p class="err">No provision “{htmllib.escape(pin)}” '
                f'in the <em>{htmllib.escape(act.short)}</em>.</p>'
                f'<p class="hint">Try a pinpoint like <kbd>{htmllib.escape(act.units[-1]["pin"] if act.units else "s 1")}</kbd>, '
                f'or <a href="{url_for("search_page", q=pin, act=slug)}">search for it</a>.</p>'
                f'<p class="again"><a href="{url_for("read", slug=slug)}">Open the {htmllib.escape(act.kind.lower())}</a> · '
                f'<a href="{url_for("index")}">All legislation</a></p></div></section>')
        return page(body), 404
    return redirect(url_for("read", slug=slug) + "#" + u["id"])


@app.get("/search")
def search_page():
    q = request.args.get("q", "").strip()
    only = request.args.get("act") or None
    if only and only not in acts():
        only = None
    form = f"""<section><div class="section-body"><form action="{url_for('search_page')}" method="get">
<div class="row"><input type="search" name="q" value="{htmllib.escape(q)}" aria-label="Search words" required>
<select name="act" aria-label="Where to search">{act_options(only or "", blank="All legislation")}</select>
<button class="btn" type="submit">Search</button></div></form>"""
    if not q:
        return page(form + "</div></section>", title="Search")
    results, total = search(q, only)
    words = [w for w in re.findall(r"[\w’'.-]+", q.lower()) if len(w) > 1 or w.isdigit()]
    rows = []
    for r in results:
        a, u = r["act"], r["u"]
        link = url_for("pinpoint", slug=a.slug, pin=u["id"])
        text = u["text"] if not u["note"] else u["text"].replace(u["note"], "", 1).strip()
        rows.append(f'<li><a href="{link}">{htmllib.escape(u["pin"])}</a>'
                    + (f' <span class="n">{htmllib.escape(u["note"])}</span>' if u["note"] else "")
                    + (" <span class=\"tag\">citation</span>" if r["exact"] else "")
                    + f'<div class="a">{htmllib.escape(a.short)}</div>'
                    + (f'<div class="x">{snippet(text, words)}</div>' if text else "") + "</li>")
    shown = len(rows)
    count = (f"{total} result{'s' if total != 1 else ''}" + (f", showing the first {shown}" if shown < total else ""))
    body = (form + f'<p class="hint" style="margin-top:14px">{count}</p>'
            + (f'<ul class="results">{"".join(rows)}</ul>' if rows else "<p>Nothing found.</p>")
            + f'<p class="again"><a href="{url_for("index")}">All legislation</a></p></div></section>')
    return page(body, title=f"Search: {q}", sub=SUB)


@app.get("/add")
def add():
    body = f"""<section aria-labelledby="add-heading"><div class="section-heading"><h2 id="add-heading">Saved King's Printer page</h2></div>
<div class="section-body">
<form id="add-form" action="{url_for('add_post')}" method="post" enctype="multipart/form-data">
<p class="hint">Open the Act or regulation on the Alberta King's Printer website, save the page (<kbd>Ctrl</kbd>+<kbd>S</kbd>, “Webpage, HTML only” or “Single File”), and choose it here.</p>
<div id="drop" role="button" tabindex="0" aria-label="Choose or drop a saved webpage">
<strong>Drag and drop a saved webpage here</strong>
<small>or click to browse · HTML, MHTML, Web Archive, ZIP</small></div>
<input id="file" name="file" type="file" accept=".html,.htm,.mhtml,.mht,.webarchive,.zip,text/html" hidden>
</form>
<div class="status" id="status" role="status" aria-live="polite"></div>
<p class="again"><a href="{url_for('index')}">All legislation</a></p></div></section>
<details class="help"><summary>Help</summary>
<p>The page is converted to XML and added to the list. An Act with the same name as one already in the list replaces it, so you can add a newer consolidation the same way.</p>
<p>Anything the converter does not recognise is kept and marked with a yellow bar on the left; the conversion report lists it.</p></details>
<script>
const drop = document.getElementById('drop'), file = document.getElementById('file'), form = document.getElementById('add-form'),
      statusEl = document.getElementById('status');
function esc(s){{ return String(s).replace(/[&<>"]/g, c => ({{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}}[c])); }}
async function send(f){{
  if (!f) return;
  statusEl.innerHTML = 'Converting <em>' + esc(f.name) + '</em>…';
  const fd = new FormData(); fd.append('file', f, f.name);
  try {{
    const r = await fetch(form.action, {{method:'POST', body:fd, headers:{{'Accept':'application/json'}}}});
    const j = await r.json();
    if (!r.ok) throw new Error(j.error || r.statusText);
    statusEl.innerHTML = '<p class="ok">✓ ' + esc(j.title) + '</p><p><em>' + esc(j.cite) + '</em></p>' +
      '<a class="btn" href="' + esc(j.url) + '">Open</a>' +
      '<details><summary>Conversion report</summary><pre>' + esc(j.report) + '</pre></details>';
  }} catch (e) {{ statusEl.innerHTML = '<p class="err">' + esc(e.message) + '</p>'; }}
}}
drop.onclick = () => file.click();
drop.onkeydown = e => {{ if (e.key === 'Enter' || e.key === ' ') file.click(); }};
file.onchange = () => send(file.files[0]);
['dragenter','dragover'].forEach(t => drop.addEventListener(t, e => {{ e.preventDefault(); drop.classList.add('over'); }}));
['dragleave','drop'].forEach(t => drop.addEventListener(t, e => {{ e.preventDefault(); drop.classList.remove('over'); }}));
drop.addEventListener('drop', e => send(e.dataTransfer.files[0]));
</script>"""
    return page(body, title="Add legislation", sub="Convert a saved Alberta King's Printer page and add it to the list.")


def pick_kp_page(pages: list[str]) -> str:
    for p in sorted(pages, key=len, reverse=True):
        if re.search(r'class="?(Section|Subsection|Clause|Title0|Actname|Sidenote)\b', p) or "htmlDocument" in p:
            return p
    raise ValueError("No King's Printer legislation found in that file. Open the Act or regulation "
                     "on the King's Printer website and save the page.")


def report_text(report, stats) -> str:
    lines = ["Element counts: " + ", ".join(f"{k} {v}" for k, v in sorted(stats.items())), ""]
    for k, v in report.items():
        lines += [f"{k} ({len(v)}):"] + ["  " + x for x in v] + [""]
    return "\n".join(lines)


@app.post("/add")
def add_post():
    wants_json = request.accept_mimetypes.best == "application/json"
    try:
        f = request.files.get("file")
        if not f or not f.filename:
            raise ValueError("No file received.")
        raw = pick_kp_page(scc_app.candidates(f.filename, f.read()))
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "page.htm"
            src.write_text(raw, encoding="utf-8")
            root, report, stats = akp2xml.convert(str(src))
        short = root.findtext("Identification/ShortTitle") or ""
        if not short or not root.find("Body"):
            raise ValueError("No Act or regulation text found in that page.")
        slug = slugify(short)
        LIBRARY.mkdir(parents=True, exist_ok=True)
        xml = '<?xml version="1.0" encoding="UTF-8"?>\n' + ET.tostring(root, encoding="unicode") + "\n"
        (LIBRARY / f"{slug}.xml").write_text(xml, encoding="utf-8")
        rep = report_text(report, stats)
        (LIBRARY / f"{slug}.report.txt").write_text(rep, encoding="utf-8")
        res = {"slug": slug, "title": short, "url": url_for("read", slug=slug),
               "cite": root.findtext("Identification/Citation") or short, "report": rep}
    except Exception as exc:
        msg = str(exc) if isinstance(exc, ValueError) else f"Conversion failed: {exc}"
        if wants_json:
            return jsonify(error=msg), 422
        return page(f'<section><div class="section-body"><p class="err">{htmllib.escape(msg)}</p></div></section>'), 422
    return jsonify(res) if wants_json else redirect(res["url"])


@app.get("/health")
def health():
    return {"ok": True, "acts": len(acts())}


# ------------------------------------------------------------------ the reading page
READER_CSS = """
.bar { position:sticky; top:0; z-index:5; background:#fff; border-bottom:1px solid var(--rule);
       font:14px/1.4 system-ui, -apple-system, "Segoe UI", Roboto, Arial, sans-serif;
       margin:-2.5rem -1.25rem 1.5rem; padding:.55rem 1.25rem; display:flex; flex-wrap:wrap; gap:.4rem .9rem; align-items:center; }
.bar a { color:var(--accent); text-decoration:none; } .bar a:hover { text-decoration:underline; }
.bar form { display:flex; gap:.3rem; margin:0; }
.bar input { font:inherit; padding:.25rem .45rem; border:1px solid #b9c0c7; border-radius:3px; width:9.5rem; }
.bar button { font:inherit; padding:.25rem .6rem; border:1px solid var(--accent); background:var(--accent); color:#fff; border-radius:3px; cursor:pointer; }
.bar .grow { flex:1; }
[id] { scroll-margin-top:3.5rem; }
a.label { cursor:pointer; }
.cite-pop { position:absolute; z-index:10; max-width:min(34rem, 92vw); background:#fff; border:1px solid #b9c0c7; border-radius:4px;
            box-shadow:0 4px 16px rgba(0,0,0,.12); padding:.6rem .75rem; font:14px/1.45 system-ui, -apple-system, "Segoe UI", Roboto, Arial, sans-serif; }
.cite-pop .c { margin:0 0 .45rem; } .cite-pop .c i { font-style:italic; }
.cite-pop button { font:inherit; font-size:13px; padding:.2rem .55rem; margin-right:.35rem; border:1px solid var(--accent); background:#fff; color:var(--accent); border-radius:3px; cursor:pointer; }
.cite-pop button:hover { background:#eef3f8; }
.cite-pop .done { color:#27633a; font-size:13px; }
@media print { .bar, .cite-pop { display:none; } }
"""

READER_JS = """
(() => {
  const short = document.body.dataset.short, base = document.body.dataset.base;
  let pop = null;
  const esc = s => String(s).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
  function close(){ if (pop) { pop.remove(); pop = null; } }
  async function copy(text, html, btn){
    try {
      if (html && window.ClipboardItem) {
        await navigator.clipboard.write([new ClipboardItem({'text/plain': new Blob([text], {type:'text/plain'}),
                                                            'text/html': new Blob([html], {type:'text/html'})})]);
      } else { await navigator.clipboard.writeText(text); }
      btn.insertAdjacentHTML('afterend', ' <span class="done">Copied</span>');
      setTimeout(close, 900);
    } catch (e) { window.prompt('Copy:', text); }
  }
  document.addEventListener('click', e => {
    const a = e.target.closest('a.label');
    if (!a) { if (pop && !pop.contains(e.target)) close(); return; }
    const id = decodeURIComponent(a.getAttribute('href').slice(1)), el = document.getElementById(id);
    if (!el || !el.dataset.cite) return;
    e.preventDefault();
    history.replaceState(null, '', '#' + id);
    document.querySelectorAll('.is-target').forEach(x => x.classList.remove('is-target'));
    close();
    const cite = el.dataset.cite, link = location.origin + base + '/' + id;
    const i = cite.indexOf(short), citeHtml = i === 0 ? '<i>' + esc(short) + '</i>' + esc(cite.slice(short.length)) : esc(cite);
    pop = document.createElement('div');
    pop.className = 'cite-pop';
    pop.innerHTML = '<p class="c">' + citeHtml + '</p><button data-k="cite">Copy citation</button>' +
                    '<button data-k="link">Copy link</button><button data-k="both">Copy cited link</button>';
    pop.addEventListener('click', ev => {
      const b = ev.target.closest('button'); if (!b) return;
      const k = b.dataset.k;
      if (k === 'cite') copy(cite, citeHtml, b);
      else if (k === 'link') copy(link, null, b);
      else copy(cite + ' (' + link + ')', '<a href="' + esc(link) + '">' + citeHtml + '</a>', b);
    });
    document.body.appendChild(pop);
    const r = a.getBoundingClientRect();
    pop.style.top = (window.scrollY + r.bottom + 6) + 'px';
    pop.style.left = Math.max(8, Math.min(window.scrollX + r.left, window.scrollX + document.documentElement.clientWidth - pop.offsetWidth - 8)) + 'px';
  });
  document.addEventListener('keydown', e => { if (e.key === 'Escape') close(); });
  // open the contents list when following a link from it is not needed; open any <details> holding the target
  function reveal(){ const t = location.hash && document.getElementById(decodeURIComponent(location.hash.slice(1)));
    if (t) { let d = t.closest('details'); while (d) { d.open = true; d = d.parentElement.closest('details'); } } }
  window.addEventListener('hashchange', reveal); reveal();
})();
"""


def reader_page(act: Act) -> str:
    base = url_for("read", slug=act.slug)
    bar = (f'<nav class="bar" aria-label="Tools"><a href="{url_for("index")}">← All legislation</a>'
           f'<form action="{url_for("go")}" method="get"><input type="hidden" name="act" value="{act.slug}">'
           f'<input name="pin" placeholder="Go to {"r 3.2(2)" if act.units and act.units[0]["pin"].startswith("r ") else "s 1(1)"}" aria-label="Go to provision" required>'
           f'<button>Go</button></form>'
           f'<form action="{url_for("search_page")}" method="get"><input type="hidden" name="act" value="{act.slug}">'
           f'<input type="search" name="q" placeholder="Search this {act.kind.lower()}" aria-label="Search this {act.kind.lower()}" required>'
           f'<button>Search</button></form><span class="grow"></span>'
           f'<a href="{url_for("xml_file", slug=act.slug)}">XML</a></nav>')
    doc = act.html
    doc = doc.replace("</style></head><body>",
                      READER_CSS + "</style></head>"
                      f'<body data-short="{htmllib.escape(act.short)}" data-base="{htmllib.escape(base)}">' + bar, 1)
    doc = doc.replace("</main></body></html>", f"</main><script>{READER_JS}</script></body></html>", 1)
    return doc


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8002"))
    app.run(host=os.environ.get("HOST", "127.0.0.1"), port=port, debug=False)

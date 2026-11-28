#!/usr/bin/env python3
"""
SCC Judgment → Word: a small local web app around scc_clean.py and to_docx.py.

Paste a Supreme Court of Canada decision URL to fetch and convert it.
Alternatively, upload a saved webpage.
The app returns a cleaned Word file (and a print HTML version).

Run:  python3 app.py            then open http://localhost:8000
      (or use the Docker setup in README.md)
"""
from __future__ import annotations

import email
import email.policy
import html as htmllib
import io
import os
import plistlib
import re
import shutil
import sys
import tempfile
import threading
import urllib.error
import urllib.parse
import urllib.request
from html.parser import HTMLParser
import time
import uuid
import zipfile
from contextlib import redirect_stdout
from pathlib import Path

from flask import Flask, abort, jsonify, request, send_file

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import scc_clean  # noqa: E402
import to_docx    # noqa: E402

MAX_BYTES = 80 * 1024 * 1024            # saved "complete" pages can include images
KEEP_RESULTS_S = 60 * 60                # converted files are kept for an hour
WORK = Path(os.environ.get("SCC_WORKDIR", tempfile.gettempdir())) / "scc-converter"
WORK.mkdir(parents=True, exist_ok=True)
DECISION_HOSTS = re.compile(r"(^|\.)(scc-csc\.ca|lexum\.com)$")

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_BYTES
app.config["MAX_FORM_MEMORY_SIZE"] = MAX_BYTES   # the page arrives as a form field
_lock = threading.Lock()                         # pandoc + python-docx: one job at a time


# --------------------------------------------------------------------------
# Finding the decision in whatever the browser saved
# --------------------------------------------------------------------------

def _decode(data: bytes, charset: str | None = None) -> str:
    if not charset:
        m = re.search(rb'charset=["\']?([\w-]+)', data[:4096], re.I)
        charset = m.group(1).decode("ascii", "ignore") if m else "utf-8"
    try:
        return data.decode(charset, errors="replace")
    except LookupError:
        return data.decode("utf-8", errors="replace")


def _from_webarchive(data: bytes) -> list[str]:
    """Safari .webarchive: main page plus every frame (WebSubframeArchives)."""
    out: list[str] = []

    def walk(arch: dict) -> None:
        res = arch.get("WebMainResource") or {}
        body = res.get("WebResourceData")
        if body and "html" in (res.get("WebResourceMIMEType") or "html"):
            out.append(_decode(body, res.get("WebResourceTextEncodingName")))
        for sub in arch.get("WebSubframeArchives") or []:
            walk(sub)

    walk(plistlib.loads(data))
    return out


def _from_mhtml(data: bytes) -> list[str]:
    """Chrome/Edge "Webpage, Single File" (.mhtml): frames are separate parts."""
    msg = email.message_from_bytes(data, policy=email.policy.default)
    out = []
    for part in msg.walk():
        if part.get_content_type() == "text/html":
            try:
                out.append(part.get_content())
            except Exception:
                payload = part.get_payload(decode=True) or b""
                out.append(_decode(payload, part.get_content_charset()))
    return out


def candidates(name: str, data: bytes) -> list[str]:
    low = name.lower()
    if low.endswith(".webarchive") or data[:8] == b"bplist00":
        return _from_webarchive(data)
    if low.endswith((".mhtml", ".mht")) or (b"MIME-Version" in data[:2000]
                                            and b"multipart/related" in data[:4000]):
        return _from_mhtml(data)
    if low.endswith(".zip") or data[:4] == b"PK\x03\x04":
        out = []
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            for n in z.namelist():
                if n.lower().endswith((".html", ".htm", ".mhtml", ".mht", ".webarchive")):
                    out += candidates(n, z.read(n))
        return out
    return [_decode(data)]


def _score(page: str) -> int:
    if "WordSection1" in page and re.search(r'name="par\d+"', page):
        return 3
    if "WordSection1" in page or 'id="document-content"' in page:
        return 2
    return 0


def pick_decision(pages: list[str]) -> str:
    best = max(pages, key=lambda p: (_score(p), len(p)), default="")
    if _score(best):
        return best
    # Only a wrapper page with the decision in a frame?
    for p in pages:
        for src in re.findall(r'<iframe[^>]+src=["\']([^"\']+)', p, re.I):
            if "scc-csc" in src or "lexum" in src:
                raise ValueError(
                    "This saved page only contains a frame that points to the decision, not "
                    "the decision itself. Save it as “Webpage, Single File” (Chrome/Edge) or "
                    "“Web Archive” (Safari), drop the whole saved folder, or open the "
                    f"decision on its own page: {htmllib.unescape(src)}")
    raise ValueError("No Supreme Court of Canada decision found. Open the decision on "
                     "decisions.scc-csc.ca and save or send it again.")


# --------------------------------------------------------------------------
# Fetch a decision from an approved court URL (never arbitrary user URLs)
# --------------------------------------------------------------------------

class _Frames(HTMLParser):
    def __init__(self):
        super().__init__()
        self.sources = []

    def handle_starttag(self, tag, attrs):
        if tag.lower() == "iframe":
            src = dict(attrs).get("src")
            if src:
                self.sources.append(src)


def _court_url(url: str) -> str:
    try:
        parsed = urllib.parse.urlsplit(url.strip())
        host = (parsed.hostname or "").lower().rstrip(".")
        if (parsed.scheme != "https" or not DECISION_HOSTS.search(host)
                or parsed.username or parsed.password or parsed.port not in (None, 443)):
            raise ValueError
        return urllib.parse.urlunsplit(parsed._replace(fragment=""))
    except (ValueError, AttributeError):
        raise ValueError("Enter an HTTPS URL from scc-csc.ca or lexum.com.") from None


class _CourtRedirects(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        _court_url(newurl)
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def _fetch_decision(url: str) -> str:
    opener = urllib.request.build_opener(_CourtRedirects())
    pending = [_court_url(url)]
    seen = set()
    while pending and len(seen) < 8:
        current = pending.pop(0)
        if current in seen:
            continue
        seen.add(current)
        try:
            req = urllib.request.Request(current, headers={"User-Agent": "Mozilla/5.0 SCC-Word-Converter/1.0", "Accept": "text/html"})
            with opener.open(req, timeout=15) as response:
                final = _court_url(response.geturl())
                ctype = response.headers.get_content_type()
                if ctype not in ("text/html", "application/xhtml+xml"):
                    raise ValueError("The URL did not return an HTML webpage.")
                data = response.read(MAX_BYTES + 1)
                if len(data) > MAX_BYTES:
                    raise ValueError("The decision webpage is too large.")
                page = _decode(data, response.headers.get_content_charset())
        except (urllib.error.URLError, TimeoutError) as exc:
            raise ValueError(f"Could not fetch the court page: {exc}") from exc
        if _score(page):
            return page
        frames = _Frames()
        frames.feed(page)
        for src in frames.sources:
            target = urllib.parse.urljoin(final, htmllib.unescape(src))
            try:
                target = _court_url(target)
            except ValueError:
                continue
            if target not in seen and target not in pending:
                pending.append(target)
    raise ValueError("No decision text found at that URL or in its court-hosted frames. Try uploading a saved webpage instead.")


# --------------------------------------------------------------------------
# Conversion
# --------------------------------------------------------------------------

def _cleanup() -> None:
    now = time.time()
    for d in WORK.iterdir():
        if d.is_dir() and now - d.stat().st_mtime > KEEP_RESULTS_S:
            shutil.rmtree(d, ignore_errors=True)


def _file_stem(title: str, text: str) -> str:
    cite = re.search(r"\b(19|20)\d\d\s+(SCC|CSC)\s+\d+\b", text)
    name = title + (f" - {cite.group(0)}" if cite and cite.group(0) not in title else "")
    name = re.sub(r'[\\/:*?"<>|]+', " ", name)
    name = re.sub(r"\s+", " ", name).strip(" .")
    return (name[:120] or "judgment").rstrip(" .")


def convert_html(raw: str, full_front_matter: bool, colour: bool = True, bold: bool = True) -> dict:
    _cleanup()
    job = uuid.uuid4().hex
    folder = WORK / job
    folder.mkdir()

    clean_html, log, problems = scc_clean.clean(raw, full_front_matter=full_front_matter,
                                                colour=colour, bold=bold)
    title_m = re.search(r"<title>(.*?)</title>", clean_html, re.S)
    title = htmllib.unescape(title_m.group(1)).strip() if title_m else "Judgment"
    stem = _file_stem(title, clean_html)

    html_path = folder / f"{stem}.html"
    docx_path = folder / f"{stem}.docx"
    html_path.write_text(clean_html, encoding="utf-8")
    with _lock, redirect_stdout(io.StringIO()):
        to_docx.convert(html_path, docx_path, quiet=True, colour=colour, bold=bold)

    return {"job": job, "title": title, "stem": stem, "log": log, "problems": problems}


# --------------------------------------------------------------------------
# Routes
# --------------------------------------------------------------------------

@app.get("/")
def index():
    return MAIN_PAGE


@app.post("/convert")
def convert():
    full = request.form.get("full_front_matter") in ("1", "on", "true")
    colour = request.form.get("colour", "1") not in ("0", "off", "false")
    bold = request.form.get("bold", "1") not in ("0", "off", "false")
    wants_json = request.accept_mimetypes.best == "application/json"
    try:
        pages: list[str] = []
        if request.form.get("url", "").strip():
            pages.append(_fetch_decision(request.form["url"]))
        for f in request.files.getlist("file"):
            if f and f.filename:
                pages += candidates(f.filename, f.read())
        if request.form.get("html"):
            pages.append(request.form["html"])
        if not pages:
            raise ValueError("No page received.")
        res = convert_html(pick_decision(pages), full, colour, bold)
    except Exception as exc:  # report, don't crash the server
        msg = str(exc) if isinstance(exc, ValueError) else f"Conversion failed: {exc}"
        return (jsonify(error=msg), 422) if wants_json else (result_page(error=msg), 422)
    return jsonify(res) if wants_json else result_page(res=res)


@app.get("/download/<job>/<kind>")
def download(job: str, kind: str):
    if not re.fullmatch(r"[0-9a-f]{32}", job) or kind not in ("docx", "html"):
        abort(404)
    folder = WORK / job
    files = list(folder.glob(f"*.{kind}")) if folder.is_dir() else []
    if not files:
        abort(404)
    return send_file(files[0], as_attachment=True, download_name=files[0].name)


@app.get("/health")
def health():
    return {"ok": True, "pandoc": shutil.which("pandoc") is not None}


# --------------------------------------------------------------------------
# Pages
# --------------------------------------------------------------------------

STYLE = """
:root { --bg:#fff; --ink:#20252b; --muted:#5b6570; --line:#cbd1d7; --navy:#203d5e; --pale:#f1f3f5; --ok:#27633a; --warn:#943f24; }
* { box-sizing:border-box; }
body { margin:0; background:var(--bg); color:var(--ink); font:15px/1.55 Roboto, Helvetica, Arial, sans-serif; }
header { border-bottom:1px solid var(--line); background:#fff; }
.header-inner { max-width:850px; margin:auto; padding:22px 24px 18px; }
main { max-width:850px; margin:0 auto; padding:26px 24px 55px; }
h1 { font:500 26px/1.2 Roboto, Helvetica, Arial, sans-serif; color:#192d42; margin:0 0 6px; }
h2 { font-size:15px; margin:0; font-weight:700; }
p.sub { color:var(--muted); margin:0; font-size:14px; }
section { border:1px solid var(--line); border-radius:3px; margin-bottom:18px; background:#fff; }
.section-heading { background:var(--pale); border-bottom:1px solid var(--line); padding:9px 15px; }
.section-body { padding:18px 18px 20px; }
.field-label { display:block; font-weight:600; margin-bottom:7px; }
input[type=url] { display:block; width:100%; padding:10px 11px; border:1px solid #aab3bd; border-radius:3px; font:inherit; background:#fff; }
input:focus-visible, #drop:focus-visible, button:focus-visible, a:focus-visible { outline:2px solid #3775ad; outline-offset:2px; }
.or { color:var(--muted); font-size:13px; margin:17px 0 10px; }
#drop { border:1px dashed #9aa7b3; border-radius:3px; padding:20px 15px; text-align:center; cursor:pointer; color:var(--ink); background:#fafbfc; transition:background .12s,border-color .12s; }
#drop:hover, #drop.over { border-color:var(--navy); background:#edf3f8; }
#drop strong { display:block; font-weight:600; }
#drop small { display:block; margin-top:4px; }
label.opt { display:flex; gap:9px; align-items:flex-start; margin-top:17px; color:#3f4851; font-size:13px; }
label.opt input { margin-top:3px; }
.btn { display:inline-block; margin:0 9px 0 0; padding:9px 17px; border-radius:3px; border:1px solid var(--navy); background:var(--navy); color:#fff; text-decoration:none; font:500 14px/1.3 Roboto, Helvetica, Arial, sans-serif; cursor:pointer; }
.btn:hover { background:#152e49; }
.btn.alt { background:#fff; color:var(--navy); }
.btn.alt:hover { background:#f1f3f5; }
.actions { margin-top:19px; }
.status { min-height:30px; }
.status:empty { display:none; }
.status { margin-top:18px; padding-top:16px; border-top:1px solid var(--line); }
.again { margin-top:16px; font-size:14px; }
.status .btn { margin-top:10px; }
.ok { color:var(--ok); } .err { color:var(--warn); font-weight:600; }
.status p { margin:0 0 8px; }
details { color:var(--muted); font-size:13px; margin-top:14px; }
details.help { border:1px solid var(--line); border-radius:3px; padding:11px 15px; margin-top:0; }
summary { cursor:pointer; font-weight:600; color:var(--ink); }
pre { white-space:pre-wrap; overflow-wrap:anywhere; }
small { color:var(--muted); font-size:12px; }
kbd { border:1px solid var(--line); border-bottom-width:2px; border-radius:3px; padding:0 .3em; font:12px ui-monospace,monospace; background:#f6f7f8; }
@media (max-width:550px) { .header-inner { padding:18px 16px; } main { padding:18px 16px 35px; } h1 { font-size:24px; } .section-body { padding:15px; } }
"""
# Shared by both pages: convert, show the result, start the download.
COMMON_JS = """
function esc(s){ return String(s).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c])); }
function resultHtml(j){
  const ok = !j.problems.length;
  return '<p class="' + (ok ? 'ok' : 'err') + '">' + (ok ? '✓ ' : '⚠ ') + esc(j.title) + '</p>' +
    '<a class="btn" href="download/' + j.job + '/docx">Download Word</a>' +
    '<a class="btn alt" href="download/' + j.job + '/html">Print HTML</a>' +
    (ok ? '' : '<p class="err">Text check found differences: ' + esc(j.problems.join('; ')) + '</p>') +
    '<details><summary>Details</summary><pre>' + esc(j.log.join('\\n')) + '</pre></details>';
}
async function convertForm(fd, statusEl, label){
  statusEl.innerHTML = 'Converting' + (label ? ' <em>' + esc(label) + '</em>' : '') + '…';
  if (document.getElementById('full') && document.getElementById('full').checked) fd.append('full_front_matter', '1');
  if (new URLSearchParams(location.search).get('full') === '1') fd.append('full_front_matter', '1');
  for (const k of ['colour', 'bold']) {
    const box = document.getElementById(k);
    if (box) fd.append(k, box.checked ? '1' : '0');
  }
  try {
    const r = await fetch('convert', {method:'POST', body:fd, headers:{'Accept':'application/json'}});
    const j = await r.json();
    if (!r.ok) throw new Error(j.error || r.statusText);
    statusEl.innerHTML = resultHtml(j);
    return true;
  } catch (e) { statusEl.innerHTML = '<p class="err">' + esc(e.message) + '</p>'; return false; }
}
"""

MAIN_PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><link rel="preconnect" href="https://fonts.bunny.net"><link rel="stylesheet" href="https://fonts.bunny.net/css?family=roboto:400,500,700&display=swap">
<title>SCC Judgment Converter</title><style>""" + STYLE + """</style></head><body>
<header><div class="header-inner"><h1>SCC Judgment Converter</h1>
<p class="sub">Convert Supreme Court of Canada decisions to clean Word documents.</p></div></header>
<main>
<section aria-labelledby="source-heading"><div class="section-heading"><h2 id="source-heading">Decision source</h2></div>
<div class="section-body">
<form id="url-form">
<label class="field-label" for="decision-url">Decision URL</label>
<input id="decision-url" type="url" required placeholder="https://decisions.scc-csc.ca/…" autocomplete="url">
<label class="opt"><input type="checkbox" id="full"> <span>Keep full front matter <small>(interveners, repeated parties and catchwords)</small></span></label>
<label class="opt"><input type="checkbox" id="colour" checked> <span>Colour case names, statutes and provisions</span></label>
<label class="opt"><input type="checkbox" id="bold" checked> <span>Bold case names, statutes and provisions</span></label>
<div class="actions"><button type="submit" class="btn">Convert to Word</button></div>
</form>
<div class="or">Or upload a saved webpage</div>
<div id="drop" role="button" tabindex="0" aria-label="Choose or drop a saved webpage">
<strong>Drag and drop a saved webpage or folder here</strong>
<small>or click to browse · HTML, MHTML, Web Archive, ZIP</small></div>
<input id="file" type="file" multiple accept=".html,.htm,.mhtml,.mht,.webarchive,.zip,text/html" hidden>
<div class="status" id="status" role="status" aria-live="polite"></div>
</div></section>
<details class="help"><summary>Help and supported formats</summary>
<p>Paste a Supreme Court of Canada decision link, or drag a saved page into the upload area.</p>
<p>For best results, save as “Webpage, Single File” in Chrome or Edge, or “Web Archive” in Safari. You can also drop a saved webpage folder.</p>
<p>Completed conversions provide a Word document and a printable HTML version.</p></details>

<script>""" + COMMON_JS + """
const drop = document.getElementById('drop'), file = document.getElementById('file'),
      statusEl = document.getElementById('status');
document.getElementById('url-form').addEventListener('submit', e => {
  e.preventDefault();
  const fd = new FormData(); fd.append('url', document.getElementById('decision-url').value.trim());
  convertForm(fd, statusEl, 'decision URL');
});
const OK_EXT = /\\.(html?|mhtml?|webarchive|zip)$/i;

function sendFiles(files){
  files = files.filter(f => OK_EXT.test(f.name));
  if (!files.length) { statusEl.innerHTML = '<p class="err">No saved web page found in what you dropped.</p>'; return; }
  const fd = new FormData(); files.forEach(f => fd.append('file', f, f.name));
  convertForm(fd, statusEl, files.length === 1 ? files[0].name : files.length + ' files');
}
async function filesFromDrop(dt){
  const entries = [...dt.items].map(i => i.webkitGetAsEntry && i.webkitGetAsEntry()).filter(Boolean);
  if (!entries.length) return [...dt.files];
  const out = [];
  async function walk(e){
    if (e.isFile) out.push(await new Promise(r => e.file(r)));
    else if (e.isDirectory) {
      const rd = e.createReader(); let batch;
      do { batch = await new Promise(r => rd.readEntries(r)); for (const x of batch) await walk(x); } while (batch.length);
    }
  }
  for (const e of entries) await walk(e);
  return out;
}
drop.onclick = () => file.click();
drop.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') file.click(); };
file.onchange = () => file.files.length && sendFiles([...file.files]);
['dragenter','dragover'].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.add('over'); }));
['dragleave','drop'].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.remove('over'); }));
drop.addEventListener('drop', async e => sendFiles(await filesFromDrop(e.dataTransfer)));
</script></main></body></html>"""

def result_page(res: dict | None = None, error: str | None = None) -> str:
    if error:
        body = f'<p class="err">{htmllib.escape(error)}</p>'
    else:
        ok = not res["problems"]
        dl = f'download/{res["job"]}'
        body = (f'<p class="{"ok" if ok else "err"}">{"✓" if ok else "⚠"} {htmllib.escape(res["title"])}</p>'
                f'<a class="btn" href="{dl}/docx">Download Word</a>'
                f'<a class="btn alt" href="{dl}/html">Print HTML</a>'
                + ("" if ok else '<p class="err">Text check found differences: '
                   + htmllib.escape("; ".join(res["problems"])) + "</p>")
                + '<details><summary>Details</summary><pre>'
                + htmllib.escape("\n".join(res["log"])) + "</pre></details>")
    return ('<!doctype html><html lang="en"><head><meta charset="utf-8">'
            '<meta name="viewport" content="width=device-width,initial-scale=1"><link rel="preconnect" href="https://fonts.bunny.net"><link rel="stylesheet" href="https://fonts.bunny.net/css?family=roboto:400,500,700&display=swap">'
            '<title>SCC Judgment Converter</title><base href="/"><style>' + STYLE +
            '</style></head><body><header><div class="header-inner"><h1>SCC Judgment Converter</h1>'
            '<p class="sub">Convert Supreme Court of Canada decisions to clean Word documents.</p></div></header>'
            '<main><section><div class="section-body">'
            + body + '<p class="again"><a href="./">Convert another decision</a></p></div></section></main></body></html>')


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8000"))
    app.run(host=os.environ.get("HOST", "127.0.0.1"), port=port, debug=False)

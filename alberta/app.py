#!/usr/bin/env python3
"""
Alberta Legislation Converter: a small local web app around akp2xml.py
(King's Printer HTML -> XML) and xml2html.py (XML -> readable HTML).

Drop a saved Alberta King's Printer page (an Act or regulation), get back the
XML and a single-column HTML version, in the same style as the other converters.

Run:  python3 app.py            then open http://localhost:8002
      (or use the Docker setup in the main README.md)
"""
from __future__ import annotations

import html as htmllib
import importlib.util
import os
import re
import shutil
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
import xml.etree.ElementTree as ET
from pathlib import Path

from flask import Flask, abort, jsonify, request, send_file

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

MAX_BYTES = 80 * 1024 * 1024
KEEP_RESULTS_S = 60 * 60
WORK = Path(os.environ.get("ALBERTA_WORKDIR", tempfile.gettempdir())) / "alberta-converter"
WORK.mkdir(parents=True, exist_ok=True)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_BYTES
app.config["MAX_FORM_MEMORY_SIZE"] = MAX_BYTES
_lock = threading.Lock()


def pick_page(pages: list[str]) -> str:
    for p in sorted(pages, key=len, reverse=True):
        if "htmlDocument" in p or re.search(r'class="?(Section|Subsection|Clause|Title0|Actname|Sidenote)\b', p):
            return p
    raise ValueError("No King's Printer legislation found in what you sent. Open the Act or "
                     "regulation on the King's Printer website, save the page, and drop the file here.")


KP_HOSTS = re.compile(r"(^|\.)(kings-printer\.alberta\.ca|alberta\.ca)$")


def _kp_url(url: str) -> str:
    try:
        parsed = urllib.parse.urlsplit(url.strip())
        host = (parsed.hostname or "").lower().rstrip(".")
        if (parsed.scheme != "https" or not KP_HOSTS.search(host)
                or parsed.username or parsed.password or parsed.port not in (None, 443)):
            raise ValueError
        return urllib.parse.urlunsplit(parsed._replace(fragment=""))
    except (ValueError, AttributeError):
        raise ValueError("Enter an HTTPS link from kings-printer.alberta.ca.") from None


class _KPRedirects(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req, fp, code, msg, headers, newurl):
        _kp_url(newurl)   # never follow a redirect off the King's Printer site
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def fetch_page(url: str) -> str:
    req = urllib.request.Request(_kp_url(url), headers={
        "User-Agent": "Mozilla/5.0 Alberta-Legislation-Converter/1.0", "Accept": "text/html"})
    try:
        with urllib.request.build_opener(_KPRedirects()).open(req, timeout=20) as r:
            _kp_url(r.geturl())
            if r.headers.get_content_type() not in ("text/html", "application/xhtml+xml"):
                raise ValueError("The link did not return a webpage.")
            data = r.read(MAX_BYTES + 1)
            if len(data) > MAX_BYTES:
                raise ValueError("The webpage is too large.")
            return scc_app._decode(data, r.headers.get_content_charset())
    except (urllib.error.URLError, TimeoutError) as exc:
        raise ValueError(f"Could not fetch that link: {exc}. Try saving the page and dropping the file instead.") from exc


def file_stem(title: str) -> str:
    s = re.sub(r"[^a-z0-9]+", "-", title.lower().replace("’", "").replace("'", "")).strip("-")
    return s[:80] or "legislation"


def _cleanup() -> None:
    now = time.time()
    for d in WORK.iterdir():
        if d.is_dir() and now - d.stat().st_mtime > KEEP_RESULTS_S:
            shutil.rmtree(d, ignore_errors=True)


def convert_page(raw: str) -> dict:
    _cleanup()
    job = uuid.uuid4().hex
    folder = WORK / job
    folder.mkdir()
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / "page.htm"
        src.write_text(raw, encoding="utf-8")
        with _lock:
            root, report, stats = akp2xml.convert(str(src))
    short = root.findtext("Identification/ShortTitle") or ""
    if not short or root.find("Body") is None:
        raise ValueError("No Act or regulation text found in that page.")
    stem = file_stem(short)
    (folder / f"{stem}.xml").write_text(
        '<?xml version="1.0" encoding="UTF-8"?>\n' + ET.tostring(root, encoding="unicode") + "\n",
        encoding="utf-8")
    (folder / f"{stem}.html").write_text(xml2html.Renderer(root).render(), encoding="utf-8")
    log = ["Element counts: " + ", ".join(f"{k} {v}" for k, v in sorted(stats.items())), ""]
    for k, v in report.items():
        log += [f"{k} ({len(v)}):"] + ["  " + x for x in v] + [""]
    return {"job": job, "title": short, "stem": stem,
            "cite": root.findtext("Identification/Citation") or short, "log": log}


@app.get("/")
def index():
    return MAIN_PAGE


@app.post("/convert")
def convert():
    wants_json = request.accept_mimetypes.best == "application/json"
    try:
        pages: list[str] = []
        for f in request.files.getlist("file"):
            if f and f.filename:
                pages += scc_app.candidates(f.filename, f.read())
        if request.form.get("url", "").strip():
            pages.append(fetch_page(request.form["url"]))
        if not pages:
            raise ValueError("Nothing received. Paste a King's Printer link or drop a saved page.")
        res = convert_page(pick_page(pages))
    except Exception as exc:
        msg = str(exc) if isinstance(exc, ValueError) else f"Conversion failed: {exc}"
        return (jsonify(error=msg), 422) if wants_json else (result_page(error=msg), 422)
    return jsonify(res) if wants_json else result_page(res=res)


@app.get("/download/<job>/<kind>")
def download(job: str, kind: str):
    if not re.fullmatch(r"[0-9a-f]{32}", job) or kind not in ("xml", "html"):
        abort(404)
    folder = WORK / job
    files = list(folder.glob(f"*.{kind}")) if folder.is_dir() else []
    if not files:
        abort(404)
    return send_file(files[0], as_attachment=True, download_name=files[0].name)


@app.get("/health")
def health():
    return {"ok": True}


TITLE = "Alberta Legislation Converter"
SUB = "Convert Alberta Acts and regulations from the King’s Printer (a link or a saved page) to XML and clean HTML."

MAIN_PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><link rel="preconnect" href="https://fonts.bunny.net"><link rel="stylesheet" href="https://fonts.bunny.net/css?family=roboto:400,500,700&display=swap">
<title>""" + TITLE + """</title><style>""" + scc_app.STYLE + """</style></head><body>
<header><div class="header-inner"><h1>""" + TITLE + """</h1>
<p class="sub">""" + SUB + """</p></div></header>
<main>
<section aria-labelledby="source-heading"><div class="section-heading"><h2 id="source-heading">Legislation</h2></div>
<div class="section-body">
<form id="url-form">
<label class="field-label" for="url">Link to the Act or regulation on the King’s Printer website</label>
<input type="url" id="url" placeholder="https://kings-printer.alberta.ca/…" autocomplete="off">
<div class="actions"><button type="submit" class="btn">Convert</button></div>
</form>
<div class="or">Or upload a saved webpage (<kbd>Ctrl</kbd>+<kbd>S</kbd>, “Webpage, Single File”)</div>
<div id="drop" role="button" tabindex="0" aria-label="Choose or drop a saved webpage">
<strong>Drag and drop a saved webpage here</strong>
<small>or click to browse · HTML, MHTML, Web Archive, ZIP</small></div>
<input id="file" type="file" accept=".html,.htm,.mhtml,.mht,.webarchive,.zip,text/html" hidden>
<div class="status" id="status" role="status" aria-live="polite"></div>
</div></section>
<details class="help"><summary>Help</summary>
<p>You get the XML (one element per section, subsection, clause and so on, each with a stable id and its pinpoint, such as <code>s 1(1)(b.1)</code> or <code>r 3.2(2)</code>) and a single-column HTML version where every provision has a link and its full citation.</p>
<p>Anything the converter does not recognise is kept in place and listed under Details.</p></details>
<script>""" + scc_app.COMMON_JS + """
const drop = document.getElementById('drop'), file = document.getElementById('file'), statusEl = document.getElementById('status');
function resultHtml(j){
  return '<p class="ok">✓ ' + esc(j.title) + '</p><p>' + esc(j.cite) + '</p>' +
    '<a class="btn" href="download/' + j.job + '/xml">Download XML</a>' +
    '<a class="btn alt" href="download/' + j.job + '/html">Download HTML</a>' +
    '<details><summary>Details</summary><pre>' + esc(j.log.join('\\n')) + '</pre></details>';
}
document.getElementById('url-form').addEventListener('submit', e => {
  e.preventDefault();
  const u = document.getElementById('url').value.trim();
  if (!u) { statusEl.innerHTML = '<p class="err">Enter a link first.</p>'; return; }
  const fd = new FormData(); fd.append('url', u);
  convertForm(fd, statusEl, u);
});
function sendFiles(files){
  if (!files.length) { statusEl.innerHTML = '<p class="err">No file received.</p>'; return; }
  const fd = new FormData(); files.forEach(f => fd.append('file', f, f.name));
  convertForm(fd, statusEl, files.length === 1 ? files[0].name : files.length + ' files');
}
drop.onclick = () => file.click();
drop.onkeydown = e => { if (e.key === 'Enter' || e.key === ' ') file.click(); };
file.onchange = () => file.files.length && sendFiles([...file.files]);
['dragenter','dragover'].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.add('over'); }));
['dragleave','drop'].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.remove('over'); }));
drop.addEventListener('drop', e => sendFiles([...e.dataTransfer.files]));
</script></main></body></html>"""


def result_page(res: dict | None = None, error: str | None = None) -> str:
    if error:
        body = f'<p class="err">{htmllib.escape(error)}</p>'
    else:
        dl = f'download/{res["job"]}'
        body = (f'<p class="ok">✓ {htmllib.escape(res["title"])}</p><p>{htmllib.escape(res["cite"])}</p>'
                f'<a class="btn" href="{dl}/xml">Download XML</a>'
                f'<a class="btn alt" href="{dl}/html">Download HTML</a>'
                '<details><summary>Details</summary><pre>' + htmllib.escape("\n".join(res["log"])) + "</pre></details>")
    return ('<!doctype html><html lang="en"><head><meta charset="utf-8">'
            '<meta name="viewport" content="width=device-width,initial-scale=1">'
            f'<title>{TITLE}</title><base href="./"><style>' + scc_app.STYLE +
            f'</style></head><body><header><div class="header-inner"><h1>{TITLE}</h1>'
            f'<p class="sub">{SUB}</p></div></header>'
            '<main><section><div class="section-body">'
            + body + '<p class="again"><a href="./">Convert another page</a></p></div></section></main></body></html>')


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8002"))
    app.run(host=os.environ.get("HOST", "127.0.0.1"), port=port, debug=False)

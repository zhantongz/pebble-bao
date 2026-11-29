#!/usr/bin/env python3
"""
CanLII Decision → Word: a small local web app around canlii_clean.py and
canlii_docx.py (which reuse the SCC Cleaner's layout code).

Paste a decision's HTML (from CanLII: View Page Source, select all, copy),
or drop a saved copy of the page. Returns a Word file and a single-column
HTML version in the same style as the SCC Cleaner.

Run:  python3 app.py            then open http://localhost:8001
      (or use the Docker setup in README.md)
"""
from __future__ import annotations

import html as htmllib
import importlib.util
import io
import os
import re
import shutil
import sys
import tempfile
import threading
import time
import uuid
from contextlib import redirect_stdout
from pathlib import Path

from flask import Flask, abort, jsonify, request, send_file

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
import canlii_clean  # noqa: E402
import canlii_docx   # noqa: E402

# the SCC app's page styling and saved-page readers (MHTML, Web Archive, ZIP)
_scc_path = next(p / "app.py" for p in (HERE.parent, HERE / "scc") if (p / "app.py").exists()
                 and (p / "scc_clean.py").exists())
_spec = importlib.util.spec_from_file_location("scc_app", _scc_path)
scc_app = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(scc_app)

MAX_BYTES = 80 * 1024 * 1024
KEEP_RESULTS_S = 60 * 60
WORK = Path(os.environ.get("CANLII_WORKDIR", os.environ.get("ABCA_WORKDIR", tempfile.gettempdir()))) / "canlii-converter"
WORK.mkdir(parents=True, exist_ok=True)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = MAX_BYTES
app.config["MAX_FORM_MEMORY_SIZE"] = MAX_BYTES
_lock = threading.Lock()


def _score(page: str) -> int:
    s = 0
    if re.search(r"canlii|reflex-paragAnchor|viibes", page, re.I):
        s += 2
    if re.search(r'class="documentcontent"|WordSection1', page, re.I):
        s += 2
    if re.search(r'name="par\d+"', page):
        s += 1
    return s


def pick_decision(pages: list[str]) -> str:
    best = max(pages, key=lambda p: (_score(p), len(p)), default="")
    if _score(best) >= 2:
        return best
    raise ValueError("No CanLII decision found in what you sent. "
                     "Open the decision on CanLII, then paste its page source here or "
                     "drop a saved copy of the page.")


def _cleanup() -> None:
    now = time.time()
    for d in WORK.iterdir():
        if d.is_dir() and now - d.stat().st_mtime > KEEP_RESULTS_S:
            shutil.rmtree(d, ignore_errors=True)


def convert_html(raw: str, colour: bool = True, bold: bool = True) -> dict:
    _cleanup()
    job = uuid.uuid4().hex
    folder = WORK / job
    folder.mkdir()
    info = canlii_clean.clean(raw, css="")[3]
    stem = canlii_clean.file_stem(info["citation"])
    docx_path = folder / f"{stem}.docx"
    with _lock, redirect_stdout(io.StringIO()):
        clean_html, log, problems, info = canlii_docx.convert_html(raw, docx_path, colour, bold)
    (folder / f"{stem}.html").write_text(clean_html, encoding="utf-8")
    return {"job": job, "title": info["citation"] or stem, "stem": stem, "log": log,
            "problems": problems}


@app.get("/")
def index():
    return MAIN_PAGE


@app.post("/convert")
def convert():
    colour = request.form.get("colour", "1") not in ("0", "off", "false")
    bold = request.form.get("bold", "1") not in ("0", "off", "false")
    wants_json = request.accept_mimetypes.best == "application/json"
    try:
        pages: list[str] = []
        for f in request.files.getlist("file"):
            if f and f.filename:
                pages += scc_app.candidates(f.filename, f.read())
        if request.form.get("html", "").strip():
            pages.append(request.form["html"])
        if not pages:
            raise ValueError("Nothing received. Paste the page source or drop a saved page.")
        res = convert_html(pick_decision(pages), colour, bold)
    except Exception as exc:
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


TITLE = "CanLII Decision Converter"
SUB = "Convert court decisions from CanLII to clean Word documents, in the SCC Cleaner’s layout."
EXTRA_CSS = """
textarea { display:block; width:100%; min-height:150px; padding:10px 11px; border:1px solid #aab3bd; border-radius:3px; font:12px/1.4 ui-monospace,monospace; background:#fff; resize:vertical; }
textarea:focus-visible { outline:2px solid #3775ad; outline-offset:2px; }
.hint { color:var(--muted); font-size:13px; margin:0 0 9px; }
"""

MAIN_PAGE = """<!doctype html><html lang="en"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><link rel="preconnect" href="https://fonts.bunny.net"><link rel="stylesheet" href="https://fonts.bunny.net/css?family=roboto:400,500,700&display=swap">
<title>""" + TITLE + """</title><style>""" + scc_app.STYLE + EXTRA_CSS + """</style></head><body>
<header><div class="header-inner"><h1>""" + TITLE + """</h1>
<p class="sub">""" + SUB + """</p></div></header>
<main>
<section aria-labelledby="source-heading"><div class="section-heading"><h2 id="source-heading">Decision</h2></div>
<div class="section-body">
<form id="paste-form">
<label class="field-label" for="html">Paste the decision's HTML</label>
<p class="hint">Open the decision on CanLII, press <kbd>Ctrl</kbd>+<kbd>A</kbd> then <kbd>Ctrl</kbd>+<kbd>C</kbd> (Mac: <kbd>⌘</kbd>+<kbd>A</kbd>, <kbd>⌘</kbd>+<kbd>C</kbd>), and paste here.</p>
<textarea id="html" spellcheck="false" placeholder="&lt;html&gt; …"></textarea>
<label class="opt"><input type="checkbox" id="colour" checked> <span>Colour case names, statutes and provisions</span></label>
<label class="opt"><input type="checkbox" id="bold" checked> <span>Bold case names, statutes and provisions</span></label>
<div class="actions"><button type="submit" class="btn">Convert to Word</button></div>
</form>
<div class="or">Or upload a saved webpage</div>
<div id="drop" role="button" tabindex="0" aria-label="Choose or drop a saved webpage">
<strong>Drag and drop a saved webpage here</strong>
<small>or click to browse · HTML, MHTML, Web Archive, ZIP</small></div>
<input id="file" type="file" multiple accept=".html,.htm,.mhtml,.mht,.webarchive,.zip,.txt,.md,text/html" hidden>
<div class="status" id="status" role="status" aria-live="polite"></div>
</div></section>
<details class="help"><summary>Help</summary>
<p>Paste the page source of a decision on CanLII, or save the page (<kbd>Ctrl</kbd>+<kbd>S</kbd>, “Webpage, Single File”) and drop the file above.</p>
<p>You get a Word document (cover in one column, reasons in two columns, running headers naming whose reasons are on the page) and a single-column HTML version.</p>
<p>Works best for decisions the court wrote in Word (most Alberta and Ontario decisions, among others). The counsel list is left out. Wording and paragraph numbers are never changed; every numbered paragraph and footnote is checked after cleaning.</p></details>

<script>""" + scc_app.COMMON_JS + """
const drop = document.getElementById('drop'), file = document.getElementById('file'),
      statusEl = document.getElementById('status'), box = document.getElementById('html');
document.getElementById('paste-form').addEventListener('submit', e => {
  e.preventDefault();
  if (!box.value.trim()) { statusEl.innerHTML = '<p class="err">Paste the page source first.</p>'; return; }
  const fd = new FormData(); fd.append('html', box.value);
  convertForm(fd, statusEl, 'pasted HTML');
});
// Copying the page itself (not its source) puts formatted HTML on the clipboard: keep that.
box.addEventListener('paste', e => {
  const h = e.clipboardData && e.clipboardData.getData('text/html');
  const t = e.clipboardData && e.clipboardData.getData('text/plain');
  if (h && !/^\\s*</.test(t || '')) { e.preventDefault(); box.value = h; }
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
            '<meta name="viewport" content="width=device-width,initial-scale=1">'
            f'<title>{TITLE}</title><base href="./"><style>' + scc_app.STYLE +
            f'</style></head><body><header><div class="header-inner"><h1>{TITLE}</h1>'
            f'<p class="sub">{SUB}</p></div></header>'
            '<main><section><div class="section-body">'
            + body + '<p class="again"><a href="./">Convert another decision</a></p></div></section></main></body></html>')


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8001"))
    app.run(host=os.environ.get("HOST", "127.0.0.1"), port=port, debug=False)

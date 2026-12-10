"""
server.py - Run both converters in one web server.

  /         SCC Judgment Converter (app.py), the main page
  /canlii/  CanLII Decision Converter (canlii/app.py)
  /alberta/ Alberta Legislation Converter (alberta/app.py)

The two apps stay separate and each still runs on its own; this file only
mounts them together and adds the small links between the two pages.
"""
from __future__ import annotations

import importlib.util
from pathlib import Path

from flask import redirect, request
from werkzeug.middleware.dispatcher import DispatcherMiddleware

import app as scc   # the SCC app (app.py next to this file)

HERE = Path(__file__).resolve().parent
_spec = importlib.util.spec_from_file_location("canlii_app", HERE / "canlii" / "app.py")
canlii = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(canlii)

_spec = importlib.util.spec_from_file_location("alberta_app", HERE / "alberta" / "app.py")
alberta = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(alberta)

LINK_CSS = ('<style>.switch{margin:6px 0 0;font-size:13px}'
            '.switch a{color:inherit;text-decoration:underline}</style>')


def _add_link(response, link: str):
    """Put a small underlined link under the page header (main pages only)."""
    if request.method == "GET" and request.path == "/" and response.mimetype == "text/html":
        page = response.get_data(as_text=True)
        page = page.replace("</p></div></header>",
                            f'</p><p class="switch">{link}</p></div></header>', 1)
        page = page.replace("</head>", LINK_CSS + "</head>", 1)
        response.set_data(page)
    return response


@scc.app.after_request
def _scc_link(response):
    return _add_link(response, '<a href="canlii/">Other courts (from CanLII) →</a>'
                              ' · <a href="alberta/">Alberta legislation →</a>')


@scc.app.get("/canlii")
def _canlii_slash():
    return redirect("/canlii/")


@canlii.app.after_request
def _canlii_link(response):
    return _add_link(response, '<a href="../">← Supreme Court of Canada converter</a>'
                               ' · <a href="../alberta/">Alberta legislation →</a>')


@scc.app.get("/alberta")
def _alberta_slash():
    return redirect("/alberta/")


@alberta.app.after_request
def _alberta_link(response):
    return _add_link(response, '<a href="../">← Supreme Court of Canada converter</a>'
                               ' · <a href="../canlii/">Other courts (from CanLII)</a>')


app = scc.app
app.wsgi_app = DispatcherMiddleware(scc.app.wsgi_app, {"/canlii": canlii.app, "/alberta": alberta.app})

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=8000)

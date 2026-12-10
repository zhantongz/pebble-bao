# Alberta Legislation reader

Read, search and cite Alberta Acts and regulations in the browser. Served at http://localhost:8000/alberta/ (or `python3 app.py` in this folder, port 8002).

- **Library** (`/alberta/`): the converted Acts and regulations in `data/`: *Health Professions Act*, *Occupiers' Liability Act*, *Opioid Damages and Health Care Costs Recovery Act*, *Out-of-Country Health Services Regulation* and *Alberta Rules of Court*.
- **Pinpoint links**: every provision has a stable link, e.g. `/alberta/alberta-rules-of-court/r3.2_2`. You can also put the citation in the address (`/alberta/alberta-rules-of-court/r 3.2(2)`, `/alberta/health-professions-act/s 1(1)(b.1)`) or use the "Go to a provision" box. A pinpoint that is too deep falls back to its nearest parent.
- **Citations**: click a provision's number to copy its full citation (*Alberta Rules of Court*, Alta Reg 124/2010, r 3.2(2)) or a link to it.
- **Search**: words, or a citation such as `r 4.33`, across all legislation or one Act.
- **Add legislation** (`/alberta/add`): drop a saved King's Printer page; it is converted by `akp2xml.py` and added (kept in `ALBERTA_LIBRARY`, default the temp folder, so it does not survive a container rebuild). To ship an Act with the app, put its XML in `data/`.

`akp2xml.py`, `xml2html.py` and `alberta-legislation.xsd` are the converter, renderer and schema; see `CONVERTER.md` for the XML format. The text is not the official version.

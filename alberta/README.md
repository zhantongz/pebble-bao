# Convert Alberta Legislation (King's Printer)

Turns a saved Alberta King's Printer page (an Act or regulation) into XML and a clean single-column HTML version. Served at http://localhost:8000/alberta/ (or `python3 app.py` in this folder, port 8002).

1. Paste the link to the Act or regulation on the Alberta King's Printer website, or save the page (Ctrl+S, "Webpage, Single File") and drop the file on the page.
2. Download the XML or the HTML.

Every section and unit in the XML and HTML has a stable id (for example `s1_1_b.1` or `r3.2_2`) and a pinpoint citation (`s 1(1)(b.1)`, `r 3.2(2)`). In the HTML, link to a provision with its id: `act.html#r3.2_2`. Anything the converter does not recognise is kept in place and listed under Details.

Files: `akp2xml.py` (HTML to XML), `xml2html.py` (XML to HTML), `alberta-legislation.xsd` (schema). Without the web app: `python3 akp2xml.py page.htm -o act.xml` then `python3 xml2html.py act.xml -o act.html`. Python standard library only for the converters.

This is not affiliated with the Government of Alberta. It may contain errors; check the official text before relying on it.

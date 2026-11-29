# Convert CanLII Court Decisions to Word

Turns court decisions copied from CanLII into clean Word documents (and a single-column HTML version) in the same layout as the SCC Cleaner. It handles decisions that the court wrote in Word, which covers most Canadian courts. It has been tested on the Alberta Court of Appeal, the Alberta Court of King's Bench, the Court of Appeal for Ontario, the Saskatchewan Court of King's Bench and the Nova Scotia Court of Appeal.

It reuses the SCC tool's layout code (`scc_clean.py`, `to_docx.py`, `app.py`) without changing it.

## What it does

- Same layout as the SCC Word files: an SCC-style cover in one column (citation | date and docket, parties with their roles, panel on one line, reasons table, the "appeal from" line), reasons in two columns with hyphenation, indented block quotes, and tagged case names, statutes and provisions.
- Uses CanLII's own markup where it can: numbered paragraphs, statute and provision links, case citation links, and the hidden list of statutes cited.
- Running headers name whose reasons are on each page, for example "Majority: Watson and Picard JJ.A." and "Dissenting: O’Ferrall J.A.", "Unanimous: Fairburn A.C.J.O. and Gillese and Favreau JJ.A.", or "Reasons of Feasby J." for a single judge.
- Leaves out CanLII's toolbars and counsel (on the cover and in the Appearances list). Wording and paragraph numbers are never changed; every numbered paragraph and footnote is checked.

## How to use

1. Install [Docker Desktop](https://www.docker.com/products/docker-desktop/) and open it.
2. Open a terminal in the main folder (one level up, with the SCC converter) and run:

   ```
   docker compose up -d --build
   ```

3. Go to http://localhost:8000/canlii/ in your browser, or follow the "Other courts (from CanLII)" link on the SCC converter's page.
4. On CanLII, open the decision and view its page source (Ctrl+U, or ⌘+⌥+U on a Mac). Select all, copy, and paste it into the box. Or save the page (Ctrl+S, "Webpage, Single File") and drop the file in.
5. Download the Word document when the conversion is done.

To stop the app, run `docker compose down` in the main folder. One container runs both converters.

Without Docker: `python3 canlii_docx.py decision.html --html` (needs pandoc, beautifulsoup4, lxml and python-docx).

## Disclaimer

This app is not affiliated with CanLII or any court. It may contain errors and may not work on every decision.

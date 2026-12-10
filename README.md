# Convert Supreme Court of Canada Decisions to Word

This app converts Supreme Court of Canada decisions into clean and readable Word documents (usually for printing).

## Features

- Removes some information less revenant to the reasons, such as the full intervener list, counsel and the authorities list.
- Should work for both English and French versions.
- Should work for recent decisions and some older ones (but no guarantee that it would work for any particular decision).

## How to use

1. Install [Docker Desktop](https://www.docker.com/products/docker-desktop/) and open it.
2. Open a terminal in this folder and run:

   ```
   docker compose up -d --build
   ```

3. Go to http://localhost:8000 in your browser.
4. Paste the link to a decision, or drop in a saved copy of the decision page.
5. Download the Word document when the conversion is done.

For decisions of other courts, follow the "Other courts (from CanLII)" link under the page title, or go to http://localhost:8000/canlii/. See `canlii/README.md`.

Alberta Acts and regulations from the King's Printer can be converted to XML and HTML at http://localhost:8000/alberta/. See `alberta/README.md`.

To stop the app, run `docker compose down`.

## Disclaimer

This app is not affiliated with the Supreme Court of Canada or any other organization. It may contain errors and may not work on every decision.

## License

MIT. See `LICENSE`.

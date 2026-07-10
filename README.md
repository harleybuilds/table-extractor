# Table Extractor

A free, single-page Streamlit app: paste any public webpage URL, and it pulls out every
HTML table on that page as clean, downloadable CSV and Excel files.

## What it does

1. You paste a URL and click **Extract Tables**.
2. The app fetches the page (with a normal browser User-Agent so most public sites don't block it).
3. It finds every `<table>` element via `pandas.read_html`, then cleans each one up:
   - strips extra whitespace from headers and cells
   - drops fully empty rows/columns
   - fixes common encoding issues
   - flattens multi-row headers and de-duplicates column names
4. Each table is shown on the page with its row/column count, and you can download it as
   a `.csv` or `.xlsx` file.
5. If the page has no tables (or renders them with JavaScript, which this tool can't see),
   you get a friendly message with an example URL that's known to work.

## Running locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

Then open the local URL Streamlit prints in your terminal (usually `http://localhost:8501`).

## Notes / limitations

- Only works on pages that render tables as real HTML `<table>` elements. Pages that build
  tables client-side with JavaScript (many modern web apps) won't show any results, since
  this tool only sees the raw HTML the server returns.
- Some sites actively block automated requests regardless of headers used; if a URL fails,
  try a different page or source.
- Before deploying publicly, fill in the placeholder GitHub / Fiverr / X links in the
  footer section of `app.py`.

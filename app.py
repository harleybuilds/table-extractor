"""
Table Extractor
----------------
A free, single-page Streamlit tool: paste a public webpage URL, get every
HTML table on that page back as clean, downloadable CSV / Excel files.

Run with:  streamlit run app.py
"""

import io
import re
from urllib.parse import urlparse

import pandas as pd
import requests
import streamlit as st

# ---------------------------------------------------------------------------
# Page config + light custom styling
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="Table Extractor",
    page_icon="\U0001F4CA",
    layout="centered",
)

st.markdown(
    """
    <style>
        /* Tighten up default Streamlit spacing for a cleaner look */
        .block-container {padding-top: 2.5rem; padding-bottom: 2rem; max-width: 800px;}

        .subtitle {
            color: #6b7280;
            font-size: 1.05rem;
            margin-top: -0.6rem;
            margin-bottom: 1.8rem;
        }

        .table-heading {
            font-weight: 600;
            font-size: 1.15rem;
            margin-top: 1.6rem;
            margin-bottom: 0.2rem;
        }

        .table-meta {
            color: #6b7280;
            font-size: 0.9rem;
            margin-bottom: 0.6rem;
        }

        .success-banner {
            background-color: #ecfdf5;
            border: 1px solid #a7f3d0;
            color: #065f46;
            padding: 0.75rem 1rem;
            border-radius: 0.5rem;
            margin-bottom: 1rem;
            font-size: 0.95rem;
        }

        footer.app-footer {
            margin-top: 3.5rem;
            padding-top: 1.5rem;
            border-top: 1px solid #e5e7eb;
            color: #6b7280;
            font-size: 0.9rem;
            text-align: center;
            line-height: 1.6;
        }

        footer.app-footer a {
            color: #374151;
            text-decoration: none;
            font-weight: 500;
            margin: 0 0.4rem;
        }

        footer.app-footer a:hover {
            text-decoration: underline;
        }
    </style>
    """,
    unsafe_allow_html=True,
)

# A normal browser User-Agent avoids many basic bot blocks on public sites.
REQUEST_HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "en-US,en;q=0.9",
}

REQUEST_TIMEOUT_SECONDS = 15
EXAMPLE_URL = "https://en.wikipedia.org/wiki/List_of_countries_by_population_(United_Nations)"


# ---------------------------------------------------------------------------
# Core logic
# ---------------------------------------------------------------------------

def normalize_url(raw_url: str) -> str:
    """Add a scheme if the user forgot one, and do a basic sanity check."""
    raw_url = raw_url.strip()
    if not raw_url:
        raise ValueError("Please enter a URL.")

    if not re.match(r"^https?://", raw_url, re.IGNORECASE):
        raw_url = "https://" + raw_url

    parsed = urlparse(raw_url)
    if not parsed.netloc:
        raise ValueError("That doesn't look like a valid URL.")

    return raw_url


def fetch_html(url: str) -> str:
    """Download the page HTML with a browser-like header and clear errors."""
    try:
        response = requests.get(url, headers=REQUEST_HEADERS, timeout=REQUEST_TIMEOUT_SECONDS)
    except requests.exceptions.Timeout:
        raise RuntimeError("The page took too long to respond. Please try again or try a different URL.")
    except requests.exceptions.ConnectionError:
        raise RuntimeError("Couldn't connect to that site. Double-check the URL and try again.")
    except requests.exceptions.RequestException as exc:
        raise RuntimeError(f"Something went wrong fetching that page: {exc}")

    if response.status_code == 403 or response.status_code == 401:
        raise RuntimeError("That site blocked this request (access denied). Some sites don't allow automated access.")
    if response.status_code == 404:
        raise RuntimeError("That page couldn't be found (404). Check the URL and try again.")
    if not response.ok:
        raise RuntimeError(f"The site responded with an error (HTTP {response.status_code}).")

    # Fix common encoding issues where the server doesn't declare charset correctly.
    if response.encoding is None or response.encoding.lower() == "iso-8859-1":
        response.encoding = response.apparent_encoding

    return response.text


def clean_table(df: pd.DataFrame) -> pd.DataFrame:
    """Strip whitespace, drop empty rows/columns, and tidy up column names."""
    df = df.copy()

    # Flatten multi-level headers (common on Wikipedia-style tables) into one row.
    if isinstance(df.columns, pd.MultiIndex):
        df.columns = [
            " ".join(str(level) for level in col if "Unnamed" not in str(level)).strip()
            for col in df.columns.values
        ]

    # Strip whitespace/newlines from string cells and column headers.
    df.columns = [re.sub(r"\s+", " ", str(col)).strip() for col in df.columns]

    def clean_cell(value):
        if isinstance(value, str):
            cleaned = re.sub(r"\s+", " ", value).strip()
            return cleaned if cleaned else pd.NA
        return value

    df = df.map(clean_cell) if hasattr(df, "map") else df.applymap(clean_cell)

    # Drop rows/columns that are entirely empty after cleaning.
    df = df.dropna(axis=0, how="all")
    df = df.dropna(axis=1, how="all")

    # De-duplicate any repeated column names (e.g. "Rank", "Rank" -> "Rank", "Rank_2").
    seen = {}
    new_columns = []
    for col in df.columns:
        if col not in seen:
            seen[col] = 0
            new_columns.append(col)
        else:
            seen[col] += 1
            new_columns.append(f"{col}_{seen[col] + 1}")
    df.columns = new_columns

    df = df.reset_index(drop=True)
    return df


def extract_tables(html: str) -> list[pd.DataFrame]:
    """Find and clean all HTML tables on the page."""
    try:
        # Pin the parser to lxml. pandas' "bs4" flavor internally requires html5lib
        # (not in requirements.txt) and would raise ImportError instead of the
        # "no tables" ValueError we want to handle below.
        raw_tables = pd.read_html(io.StringIO(html), flavor="lxml")
    except ValueError:
        # pandas raises ValueError when it finds no <table> elements at all.
        return []

    cleaned = []
    for table in raw_tables:
        table = clean_table(table)
        # Skip tables that ended up empty (e.g. pure layout tables) or trivially tiny.
        if table.shape[0] == 0 or table.shape[1] == 0:
            continue
        cleaned.append(table)

    return cleaned


def to_excel_bytes(df: pd.DataFrame) -> bytes:
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Table")
    return buffer.getvalue()


def to_csv_bytes(df: pd.DataFrame) -> bytes:
    # utf-8-sig keeps Excel happy with special characters (accents, currency symbols, etc).
    return df.to_csv(index=False).encode("utf-8-sig")


# ---------------------------------------------------------------------------
# UI
# ---------------------------------------------------------------------------

st.title("Table Extractor")
st.markdown('<div class="subtitle">Paste a URL, get clean spreadsheets. Free.</div>', unsafe_allow_html=True)

if "tables" not in st.session_state:
    st.session_state.tables = None
    st.session_state.source_url = None

with st.form("extract_form"):
    url_input = st.text_input(
        "Webpage URL",
        placeholder="https://en.wikipedia.org/wiki/...",
        label_visibility="collapsed",
    )
    submitted = st.form_submit_button("Extract Tables", width='stretch')

if submitted:
    st.session_state.tables = None
    st.session_state.source_url = None
    try:
        with st.spinner("Fetching the page and looking for tables..."):
            clean_url = normalize_url(url_input)
            html = fetch_html(clean_url)
            tables = extract_tables(html)

        st.session_state.tables = tables
        st.session_state.source_url = clean_url

    except (ValueError, RuntimeError) as exc:
        st.error(str(exc))
    except Exception:
        st.error(
            "Something unexpected went wrong reading that page. "
            "It may be malformed or blocking automated requests — try a different URL."
        )

# ---------------------------------------------------------------------------
# Results
# ---------------------------------------------------------------------------

if st.session_state.tables is not None:
    tables = st.session_state.tables

    if not tables:
        st.warning(
            "No tables found on that page. It may not contain any standard HTML "
            "`<table>` elements (some sites render tables with JavaScript, which "
            "this tool can't see).\n\n"
            f"Try an example that works: [{EXAMPLE_URL}]({EXAMPLE_URL})"
        )
    else:
        total_rows = sum(len(t) for t in tables)
        st.markdown(
            f'<div class="success-banner">Found {len(tables)} table'
            f'{"s" if len(tables) != 1 else ""}, {total_rows} total rows.</div>',
            unsafe_allow_html=True,
        )

        for i, table in enumerate(tables, start=1):
            rows, cols = table.shape
            st.markdown(f'<div class="table-heading">Table {i}</div>', unsafe_allow_html=True)
            st.markdown(f'<div class="table-meta">{rows} rows &times; {cols} columns</div>', unsafe_allow_html=True)

            st.dataframe(table, width='stretch', height=min(35 + rows * 35, 400))

            col1, col2 = st.columns(2)
            with col1:
                st.download_button(
                    label="Download CSV",
                    data=to_csv_bytes(table),
                    file_name=f"table_{i}.csv",
                    mime="text/csv",
                    width='stretch',
                    key=f"csv_{i}",
                )
            with col2:
                st.download_button(
                    label="Download Excel",
                    data=to_excel_bytes(table),
                    file_name=f"table_{i}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width='stretch',
                    key=f"xlsx_{i}",
                )

# ---------------------------------------------------------------------------
# Footer (lead magnet)
# ---------------------------------------------------------------------------

GITHUB_URL = "https://github.com/harleybuilds"
FIVERR_URL = "https://www.fiverr.com/harleymediaco"
X_URL = "https://x.com/TheHardog1"

st.markdown(
    f"""
    <footer class="app-footer">
        Built by Harley — I build custom scrapers and automations for a living.
        Need data from a site that isn't a simple table, or on a schedule?
        <a href="{GITHUB_URL}" target="_blank">GitHub</a>&middot;
        <a href="{FIVERR_URL}" target="_blank">Fiverr</a>&middot;
        <a href="{X_URL}" target="_blank">X</a>
        &mdash; get in touch.
    </footer>
    """,
    unsafe_allow_html=True,
)

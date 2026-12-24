"""Public demo of the stock research tool, using only made-up companies.

It has no market data access or accounts. Uploaded files are only read for tickers and are never saved. web_app.py and stock_agent.py in this folder are
copies of the main app's files, refreshed by 'Start Demo.bat'.
"""
import sys

import streamlit as st

sys.modules["yfinance"] = None  # switches off market data, even on a PC where yfinance is installed

import web_app  # noqa: E402
from sample_data import sample_rows  # noqa: E402

st.set_page_config(page_title="Stock Research Demo", page_icon="📊", layout="wide")
st.title("Stock Research Demo")
st.warning("**Every company, fund and number here is made up.** This demo shows how the tool works. "
           "It is not investment advice.")
st.markdown("Each company or fund gets 1 to 5 stars from fixed rules. Move the weights in the sidebar to change what "
            "matters most, and watch the ranking update. On a small screen, select **»** at the top left to open it.")

weights = web_app.sidebar_weights()
everything = {r["ticker"]: r for r in sample_rows()}

st.session_state.setdefault("tickers", ", ".join(everything))
left, right = st.columns([3, 2])
left.text_area("Tickers (separated by commas, spaces or new lines)", key="tickers", height=120, max_chars=2000,
               help="Remove or add sample tickers, then press Ctrl+Enter or click outside the box.")
right.file_uploader("Or load them from a file", type=["xlsx", "csv"], key="upload", on_change=web_app.use_upload,
                    help="Uses the column headed 'Ticker', or the first column.")
right.caption("Only the tickers are read, and the file isn't saved. Please don't upload private files.")
right.download_button("Get a sample file", "Ticker\nOSM0\nBRW0\nVLM0\nSMK0\n", "sample_tickers.csv", "text/csv")
if st.session_state.get("upload_error"):
    right.error(st.session_state["upload_error"])
with st.expander("Sample tickers you can use"):
    st.table({"Ticker": list(everything), "Name": [r["name"] for r in everything.values()]})

wanted, invalid = web_app.parse(st.session_state["tickers"])
unknown = [t for t in wanted if t not in everything]
if unknown:
    st.info("This demo only has made-up companies, so it can't look up: " + ", ".join(unknown[:10]) +
            (f" and {len(unknown) - 10} more" if len(unknown) > 10 else "") + ". Try OSM0 or BRW0.")
if invalid:
    st.info(f"Skipped {len(invalid)} that aren't valid tickers.")
rows = [everything[t] for t in wanted if t in everything]
kinds = st.segmented_control("Show", ["Everything", "Stocks", "Funds"], default="Everything") or "Everything"
if kinds != "Everything":
    rows = [r for r in rows if (r["type"] == "Stock") == (kinds == "Stocks")]
if rows:
    web_app.show_results(rows, weights, demo=True)
else:
    st.warning("Nothing to show. Enter at least one sample ticker, or change the filter.")

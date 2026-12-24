"""Public demo of the stock research tool, using only made-up companies.

It has no market data access, file uploads or accounts. web_app.py and stock_agent.py in this folder are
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
rows = sample_rows()
kinds = st.segmented_control("Show", ["Everything", "Stocks", "Funds"], default="Everything") or "Everything"
if kinds != "Everything":
    rows = [r for r in rows if (r["type"] == "Stock") == (kinds == "Stocks")]
web_app.show_results(rows, weights, demo=True)

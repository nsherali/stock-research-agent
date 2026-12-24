"""Private web version of the stock research tool. Start it with 'Start Web App.bat'.

Reuses the data collection and scoring in stock_agent.py; it never touches the Excel workbook on disk.
For personal use only: the Yahoo Finance data is not licensed for public display.
"""
import csv
import datetime as dt
import io
import re
import time
import zipfile
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

import stock_agent as agent

BENCHMARK, OUTLOOK_YEAR, MIN_COVERAGE = "VOO", 2027, 0.75
MAX_TICKERS, KEEP_HOURS, WORKERS = 150, 6, 3
EXAMPLE = "AAPL, NVDA, JPM, V, MRK, VOO, SCHD"
MAX_UNZIPPED, MAX_ROWS, MAX_COLS = 30_000_000, 2000, 50  # limits for uploaded files
VALID = re.compile(r"[A-Z0-9][A-Z0-9.\-]{0,9}")
GROUPS = list(dict.fromkeys(c[2] for c in agent.COLS))
SKIP = {"change", "m_star", "m_zacks", "m_tip", "m_fool"}  # these only make sense in the workbook


def parse(text):
    """Split free text into unique, valid tickers. Returns (tickers, rejected words)."""
    good, bad = [], []
    for word in re.split(r"[\s,;]+", text.upper()):
        if not word:
            continue
        if VALID.fullmatch(word):
            good.append(word.replace(".", "-"))
        else:
            bad.append(word)
    return list(dict.fromkeys(good)), bad


def read_upload(file):
    """Tickers from the Input sheet (or the first one): the column headed 'Ticker', or the first column if there is none."""
    data = file.getvalue()
    if file.name.lower().endswith(".csv"):
        rows = list(csv.reader(io.StringIO(data.decode("utf-8-sig", errors="replace"))))[:MAX_ROWS]
    else:
        # An .xlsx is a zip file; a small one can unpack to an enormous size.
        if sum(f.file_size for f in zipfile.ZipFile(io.BytesIO(data)).infolist()) > MAX_UNZIPPED:
            raise ValueError("file is too large")
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        sheet = wb["Input"] if "Input" in wb.sheetnames else wb.worksheets[0]
        rows = [list(r) for r in sheet.iter_rows(max_row=MAX_ROWS, max_col=MAX_COLS, values_only=True)]
    clean = [[str(v).strip() if v is not None else "" for v in r] for r in rows]
    col, active, start = 0, None, 0
    for n, r in enumerate(clean):
        low = [v.lower() for v in r]
        if "ticker" in low:
            col, start = low.index("ticker"), n + 1
            active = low.index("active") if "active" in low else None
            break
    return " ".join(r[col] for r in clean[start:] if len(r) > col and r[col]
                    and (active is None or r[active].lower() == "yes"))


@st.cache_resource
def store():
    return {}  # ticker -> (time loaded, data), shared by every tab of the app


def load(tickers):
    """Collect every ticker, reusing recent results. Returns (rows, failures)."""
    kept, now = store(), time.time()
    fresh = {t for t in tickers if t in kept and now - kept[t][0] < KEEP_HOURS * 3600}
    todo, failed = [t for t in tickers if t not in fresh], {}
    if todo:
        bar = st.progress(0.0, "Connecting to the data source...")
        close = agent.benchmark_prices(BENCHMARK)
        if close is None:
            bar.empty()
            st.error("Could not reach the data source. Check your internet connection and try again.")
            st.stop()
        bench = {"r5": agent.annual_return(close, 5), "r10": agent.annual_return(close, 10)}
        with ThreadPoolExecutor(WORKERS) as pool:
            jobs = {pool.submit(agent.collect, t, bench, OUTLOOK_YEAR): t for t in todo}
            left = set(jobs)
            while left:
                done, left = wait(left, timeout=1, return_when=FIRST_COMPLETED)
                for job in done:
                    t = jobs[job]
                    try:
                        d = job.result()
                        d["updated"] = f"{dt.datetime.now():%Y-%m-%d %H:%M}"
                        kept[t] = (time.time(), d)
                    except agent.Blocked:
                        failed[t] = "blocked"
                    except Exception:
                        failed[t] = "not found"
                n, secs = len(todo) - len(left), agent.pause_left()
                bar.progress(n / len(todo), f"Loaded {n} of {len(todo)}" + (
                    f". Yahoo asked us to slow down; continuing in {secs:.0f} seconds" if secs else ""))
        bar.empty()
    return [kept[t][1] for t in tickers if t not in failed], failed


def scored(rows, weights):
    out = []
    for raw in rows:
        d = dict(raw)
        agent.score(d, agent.RULES, weights, MIN_COVERAGE)
        d["risk"] = agent.main_risk(d)
        d["score"] = round(d["overall"], 2) if d["overall"] else None
        d["stars"] = agent.stars(d["overall"]) if d["overall"] else "Not rated"
        out.append(d)
    return sorted(out, key=lambda d: -(d["score"] or 0))


def to_excel(rows, weights, demo=False):
    wb = agent.build_book()
    ws = wb["Input"]
    for r in range(5, 12):  # clear the template's test tickers
        for c in range(1, 4):
            ws.cell(r, c).value = None
    for r, d in enumerate(rows, 5):
        ws.cell(r, 1, d["ticker"])
        ws.cell(r, 2, "Yes")
    for keys in (agent.STOCK_F, agent.FUND_F):
        total = sum(weights[k] for k in keys)
        for k in keys:
            wb["Settings"].cell(agent.WEIGHT_ROW[k], 2, weights[k] / total)
    agent.write_rnd(wb["R&D"], rows, f"{dt.datetime.now():%Y-%m-%d %H:%M}")
    wb.active = wb.sheetnames.index("R&D")
    ws.sheet_view.tabSelected = False
    if demo:
        wb["R&D"]["A1"] = "DEMO: made-up companies and numbers"
        wb["R&D"]["A2"] = "Stars are a rule-based screening score. Nothing here is real data or investment advice."
        del wb["Input"], wb["History"]
        wb.active = 0
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def column_config(cols):
    conf = {}
    for key, head, _, fmt, width in cols:
        size = "large" if width > 40 else "medium" if width > 20 else None
        if fmt is None:
            conf[key] = st.column_config.TextColumn(head, width=size, pinned=key in ("ticker", "stars"))
        else:
            show = "percent" if "%" in fmt else "dollar" if "$" in fmt else "%.0f" if fmt == "0" else \
                "%.1f" if fmt.endswith(".0") else "%.2f"
            conf[key] = st.column_config.NumberColumn(head, format=show)
    return conf


def weight_sliders(title, keys):
    st.subheader(title)
    w = {k: st.slider(agent.LABEL[k].capitalize(), 0, 100, round(agent.DEFAULT_W[k] * 100), 5, key=k) for k in keys}
    if not sum(w.values()):
        st.warning("All weights are zero, so the standard weights are being used.")
        return {k: agent.DEFAULT_W[k] for k in keys}
    return w


def sidebar_weights():
    with st.sidebar:
        st.header("Score weights")
        st.caption("Results update as you move these. Only the balance between them matters.")
        return weight_sliders("Stocks", agent.STOCK_F) | weight_sliders("Funds", agent.FUND_F)


def use_upload():
    file = st.session_state.get("upload")
    if file is None:
        return
    try:
        st.session_state["tickers"] = ", ".join(parse(read_upload(file))[0])
        st.session_state["upload_error"] = "" if st.session_state["tickers"] else "No tickers were found in that file."
    except Exception:
        st.session_state["upload_error"] = "That file could not be read. Use an .xlsx or .csv file."


def main():
    st.set_page_config(page_title="Stock Research", page_icon="📊", layout="wide")
    st.title("Stock Research")
    st.caption("Stars are a rule-based screening score, not investment advice. Private version: data is from "
               "Yahoo Finance and is for personal use only.")

    weights = sidebar_weights()
    st.session_state.setdefault("tickers", EXAMPLE)
    left, right = st.columns([3, 2])
    left.text_area("Tickers (separated by commas, spaces or new lines)", key="tickers", height=120)
    right.file_uploader("Or load them from a file", type=["xlsx", "csv"], key="upload", on_change=use_upload,
                        help="Uses the column headed 'Ticker', or the first column. Your workbook's Input tab works.")
    if st.session_state.get("upload_error"):
        right.error(st.session_state["upload_error"])

    a, b, _ = st.columns([1, 1.6, 2.4])
    go = a.button("Analyze", type="primary", width="stretch")
    again = b.button("Reload data", width="stretch",
                     help=f"Results are normally reused for {KEEP_HOURS} hours.")
    if go or again:
        tickers, bad = parse(st.session_state["tickers"])
        if bad:
            st.warning("Skipped, not valid tickers: " + ", ".join(bad[:10]))
        if not tickers:
            st.error("Enter at least one ticker.")
            st.stop()
        if len(tickers) > MAX_TICKERS:
            st.error(f"That is {len(tickers)} tickers. The limit is {MAX_TICKERS} at a time.")
            st.stop()
        if again:
            for t in tickers:
                store().pop(t, None)
            agent._industry.clear()
        st.session_state["rows"], st.session_state["failed"] = load(tickers)

    failed = st.session_state.get("failed") or {}
    for reason, note in (("not found", "Could not load (check the spelling): "),
                         ("blocked", "Yahoo is limiting requests. Select Analyze again in a few minutes to load: ")):
        names = [t for t, why in failed.items() if why == reason]
        if names:
            st.warning(note + ", ".join(names))
    if not st.session_state.get("rows"):
        st.info("Enter your tickers and select Analyze.")
        return

    show_results(st.session_state["rows"], weights)


def show_results(raw, weights, demo=False):
    """The results table, Excel download and detail view, shared by the private app and the demo."""
    rows = scored(raw, weights)
    st.divider()
    pick, dl = st.columns([3, 1.2], vertical_alignment="bottom")
    shown = pick.multiselect("Columns to show", GROUPS, default=["Overview", "Fundamentals"])
    dl.download_button("Download Excel", to_excel(rows, weights, demo),
                       "Stock_Research_DEMO.xlsx" if demo else "Stock_Research.xlsx", width="stretch",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    cols = [c for c in agent.COLS if c[0] not in SKIP and (c[2] in shown or c[0] in ("ticker", "stars", "score"))]
    table = pd.DataFrame([{c[0]: d.get(c[0]) for c in cols} for d in rows])
    for key, _, _, fmt, _ in cols:
        if fmt:
            table[key] = pd.to_numeric(table[key], errors="coerce")
    st.dataframe(table, column_config=column_config(cols), hide_index=True, width="stretch",
                 height=min(620, 38 + 35 * len(rows)))
    st.caption("Select a column heading to sort. Blank cells don't apply to that type or have no data.")

    st.subheader("One company or fund in detail")
    names = {d["ticker"]: d for d in rows}
    d = names[st.selectbox("Ticker", list(names), format_func=lambda t: f"{t}: {names[t].get('name') or ''}")]
    st.text(f"{d['stars']}   {d['why']}\nMain risk: {d['risk']}\nMissing data: {d['missing']}")
    parts = st.columns(3)
    detail = [g for g in GROUPS if g != "Overview" and any(d.get(c[0]) is not None for c in agent.COLS if c[2] == g)]
    for n, group in enumerate(detail):
        items = [(c[1], shown_value(d[c[0]], c[3])) for c in agent.COLS
                 if c[2] == group and c[0] not in SKIP and d.get(c[0]) is not None]
        with parts[n % 3]:
            st.markdown(f"**{group}**")
            st.table(pd.DataFrame(items, columns=["Measure", "Value"]).set_index("Measure"))


def shown_value(v, fmt):
    if fmt is None or isinstance(v, str):
        return str(v)
    if "%" in fmt:
        return f"{v:.2%}" if fmt == "0.00%" else f"{v:.1%}"
    text = f"{v:,.0f}" if fmt == "0" else f"{v:,.1f}" if fmt.endswith(".0") else f"{v:,.2f}"
    return "$" + text if "$" in fmt else text


if __name__ == "__main__":
    main()

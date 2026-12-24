"""Stock research agent: reads tickers from the Input tab, fills the R&D tab, logs to History.

Usage:
  python stock_agent.py              refresh now (ignores the pause switch)
  python stock_agent.py --scheduled  weekly run (does nothing if Settings says PAUSED)
  python stock_agent.py --init       create the workbook if it does not exist

The stars are a rule-based screening score, not investment advice. No trades are ever placed.
"""
import argparse
import datetime as dt
import math
import os
import re
import shutil
import ssl
import statistics
import sys
import threading
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
BOOK = HERE / "Stock_Research_Agent.xlsx"
CACHE = HERE / ".agent_cache"
CACHE.mkdir(exist_ok=True)


def trust_windows_certificates():
    """Verify HTTPS against certifi plus the roots Windows trusts (needed with Norton web scanning)."""
    if sys.platform != "win32":
        return
    import certifi
    pem = Path(certifi.where()).read_text(encoding="utf-8")
    for der, enc, trust in ssl.enum_certificates("ROOT"):
        if enc == "x509_asn" and (trust is True or "1.3.6.1.5.5.7.3.1" in trust):
            pem += "\n" + ssl.DER_cert_to_PEM_cert(der)
    bundle = CACHE / "trusted_roots.pem"
    bundle.write_text(pem, encoding="utf-8")
    for var in ("CURL_CA_BUNDLE", "REQUESTS_CA_BUNDLE", "SSL_CERT_FILE"):
        os.environ[var] = str(bundle)


if sys.modules.get("yfinance", True) is not None:  # the demo sets this to None to switch off market data
    trust_windows_certificates()
try:
    import yfinance as yf  # noqa: E402  (must come after the certificate setup)
except ImportError:
    yf = None  # the public demo runs without it, so it cannot fetch market data
from openpyxl import Workbook, load_workbook  # noqa: E402
from openpyxl.formatting.rule import ColorScaleRule  # noqa: E402
from openpyxl.styles import Alignment, Font, PatternFill  # noqa: E402
from openpyxl.utils import get_column_letter as L  # noqa: E402
from openpyxl.worksheet.datavalidation import DataValidation  # noqa: E402

if yf:
    yf.set_tz_cache_location(str(CACHE))
    # By default yfinance hides errors and returns empty data, so a blocked request would look like missing data.
    yf.config.debug.hide_exceptions = False

# ---------------------------------------------------------------- layout
NAVY, INPUT_FILL = "1F3864", "FFF9E5"
HEAD = dict(font=Font(bold=True, color="FFFFFF"), fill=PatternFill("solid", fgColor=NAVY),
            alignment=Alignment(wrap_text=True, vertical="center", horizontal="center"))
PCT, NUM, USD = "0.0%", "0.00", "$#,##0.00"

# (key, header, group, number format, width)
COLS = [
    ("ticker", "Ticker", "Overview", None, 9),
    ("stars", "Stars", "Overview", None, 11),
    ("score", "Score (1-5)", "Overview", NUM, 8),
    ("name", "Name", "Overview", None, 28),
    ("type", "Type", "Overview", None, 12),
    ("sector", "Sector / fund category", "Overview", None, 19),
    ("industry", "Industry", "Overview", None, 22),
    ("why", "Why this score", "Overview", None, 48),
    ("risk", "Main risk", "Overview", None, 44),
    ("change", "Change since last snapshot", "Overview", None, 26),
    ("price", "Price", "Fundamentals", USD, 11),
    ("mcap", "Market cap ($B)", "Fundamentals", "#,##0.0", 11),
    ("eps", "EPS (last 12 mo)", "Fundamentals", NUM, 9),
    ("div", "Dividend (% of price)", "Fundamentals", "0.00%", 10),
    ("pe", "P/E", "Fundamentals", "0.0", 8),
    ("fpe", "Forward P/E", "Fundamentals", "0.0", 9),
    ("peer_pe", "Industry median forward P/E", "Fundamentals", "0.0", 12),
    ("peg", "PEG", "Fundamentals", NUM, 8),
    ("rev_yoy", "Annual revenue growth", "Growth", PCT, 10),
    ("ni_yoy", "Annual profit growth", "Growth", PCT, 10),
    ("rev_cagr", "Revenue growth per year (3-4 yrs)", "Growth", PCT, 12),
    ("g5", "Projected 5-yr growth per year (implied by PEG)", "Growth", PCT, 15),
    ("g_out", "Company revenue growth, outlook year", "Growth", PCT, 13),
    ("ind_out", "Industry revenue growth, outlook year", "Growth", PCT, 13),
    ("ind_label", "Industry outlook", "Growth", None, 11),
    ("margin", "Net margin", "Quality", PCT, 9),
    ("roe", "Return on equity", "Quality", PCT, 10),
    ("roic", "Return on capital", "Quality", PCT, 10),
    ("roa", "Return on assets", "Quality", PCT, 10),
    ("fcfy", "Free cash flow yield", "Quality", PCT, 10),
    ("de", "Debt / equity", "Quality", NUM, 9),
    ("rating", "Analyst consensus", "Analysts", None, 12),
    ("rmean", "Consensus (1=strong buy, 5=sell)", "Analysts", NUM, 13),
    ("nan", "Number of analysts", "Analysts", "0", 9),
    ("target", "Average target", "Analysts", USD, 10),
    ("upside", "Target vs price", "Analysts", PCT, 10),
    ("m_star", "Morningstar (manual)", "Analysts", None, 12),
    ("m_zacks", "Zacks (manual)", "Analysts", None, 10),
    ("m_tip", "TipRanks (manual)", "Analysts", None, 10),
    ("m_fool", "Motley Fool (manual)", "Analysts", None, 11),
    ("aum", "Fund assets ($B)", "Funds", "#,##0.0", 10),
    ("fee", "Expense ratio", "Funds", "0.00%", 9),
    ("top10", "Top 10 holdings weight", "Funds", PCT, 10),
    ("holdings", "Largest holdings", "Funds", None, 28),
    ("r1", "1-yr return", "Returns & risk", PCT, 9),
    ("r5", "5-yr return per year", "Returns & risk", PCT, 10),
    ("r10", "10-yr return per year", "Returns & risk", PCT, 10),
    ("vs5", "5-yr return vs benchmark, per year", "Returns & risk", PCT, 13),
    ("vol", "Volatility (1 yr)", "Returns & risk", PCT, 10),
    ("dd", "Largest drop in 5 yrs", "Returns & risk", PCT, 10),
    ("beta", "Beta", "Returns & risk", NUM, 8),
    ("s_strength", "Financial strength", "Stock scores (1-5)", NUM, 10),
    ("s_value", "Valuation", "Stock scores (1-5)", NUM, 10),
    ("s_profit", "Profitability", "Stock scores (1-5)", NUM, 11),
    ("s_growth", "Growth", "Stock scores (1-5)", NUM, 9),
    ("s_analyst", "Analysts", "Stock scores (1-5)", NUM, 9),
    ("f_cost", "Low cost", "Fund scores (1-5)", NUM, 9),
    ("f_div", "Diversification", "Fund scores (1-5)", NUM, 13),
    ("f_ret", "Long-term return", "Fund scores (1-5)", NUM, 10),
    ("fy", "Latest annual report", "Data trust", None, 12),
    ("updated", "Last updated", "Data trust", None, 16),
    ("source", "Source", "Data trust", None, 24),
    ("missing", "Missing data", "Data trust", None, 34),
]
KEY = {c[0]: i + 1 for i, c in enumerate(COLS)}
GROUP_COLOR = {"Overview": "1F3864", "Fundamentals": "2E75B6", "Growth": "548235", "Quality": "7F6000",
               "Analysts": "7030A0", "Funds": "C55A11", "Returns & risk": "9C0006",
               "Stock scores (1-5)": "404040", "Fund scores (1-5)": "595959", "Data trust": "7F7F7F"}
HDR = 4  # R&D header row; data starts on the next row

STOCK_F = ["s_strength", "s_value", "s_profit", "s_growth", "s_analyst"]
FUND_F = ["f_cost", "f_div", "f_ret"]
LABEL = {"s_strength": "financial strength", "s_value": "valuation", "s_profit": "profitability",
         "s_growth": "growth", "s_analyst": "analyst views", "f_cost": "cost",
         "f_div": "diversification", "f_ret": "long-term return"}
WEIGHT_ROW = {k: r for k, r in zip(STOCK_F + FUND_F, [13, 14, 15, 16, 17, 21, 22, 23])}
DEFAULT_W = {"s_strength": .25, "s_value": .25, "s_profit": .20, "s_growth": .20, "s_analyst": .10,
             "f_cost": .35, "f_div": .25, "f_ret": .40}
# metric key -> (factor, description, value scoring 1, value scoring 5)
RULES = [
    ("de", "s_strength", "Debt / equity (not used for banks and insurers)", 2.0, 0.0),
    ("fcfy", "s_strength", "Free cash flow yield (not used for banks and insurers)", 0.0, 0.06),
    ("roa", "s_strength", "Return on assets (banks and insurers only)", 0.003, 0.015),
    ("pe_rel", "s_value", "Forward P/E divided by industry median", 1.5, 0.6),
    ("peg", "s_value", "PEG ratio", 3.0, 0.8),
    ("margin", "s_profit", "Net margin", 0.0, 0.25),
    ("roic", "s_profit", "Return on capital (not used for banks and insurers)", 0.05, 0.25),
    ("roe", "s_profit", "Return on equity (banks and insurers only)", 0.05, 0.18),
    ("rev_yoy", "s_growth", "Annual revenue growth", 0.0, 0.20),
    ("ni_yoy", "s_growth", "Annual profit growth", 0.0, 0.20),
    ("g5", "s_growth", "Projected 5-yr growth", 0.0, 0.15),
    ("rmean", "s_analyst", "Consensus rating (1=strong buy, 5=sell)", 3.5, 1.5),
    ("fee", "f_cost", "Expense ratio", 0.01, 0.0005),
    ("top10", "f_div", "Top 10 holdings weight", 0.60, 0.15),
    ("vs5", "f_ret", "5-yr return vs benchmark, per year", -0.06, 0.02),
    ("vs10", "f_ret", "10-yr return vs benchmark, per year", -0.06, 0.02),
]
RULE_ROW0 = 28
LENDERS = ("Banks", "Insurance", "Mortgage")


# ---------------------------------------------------------------- workbook creation
def style(cell, **kw):
    for k, v in kw.items():
        setattr(cell, k, v)


def build_book():
    wb = Workbook()
    ws = wb.active
    ws.title = "Input"
    ws["A1"] = "Input: stocks and funds to research"
    ws["A1"].font = Font(bold=True, size=14, color=NAVY)
    ws["A2"] = ("Add one ticker per row and set Active to Yes. Ratings in columns D-G are optional and typed by you. "
                "Save and close the file, then double-click 'Refresh Now.bat'.")
    heads = ["Ticker", "Active", "Notes", "Morningstar", "Zacks", "TipRanks", "Motley Fool"]
    for c, (h, w) in enumerate(zip(heads, [11, 9, 45, 14, 14, 14, 14]), 1):
        style(ws.cell(4, c, h), **HEAD)
        ws.column_dimensions[L(c)].width = w
    for r, t in enumerate(["AAPL", "NVDA", "JPM", "V", "MRK", "VOO", "SCHD"], 5):
        ws.cell(r, 1, t)
        ws.cell(r, 2, "Yes")
        ws.cell(r, 3, "Test data")
    for r in range(5, 105):
        for c in range(1, 8):
            ws.cell(r, c).fill = PatternFill("solid", fgColor=INPUT_FILL)
    dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("B5:B104")
    ws.freeze_panes = "A5"

    wb.create_sheet("R&D")

    st = wb.create_sheet("Settings")
    st["A1"] = "Settings"
    st["A1"].font = Font(bold=True, size=14, color=NAVY)
    st["A2"] = "Yellow cells are yours to change. Save and close the file for changes to reach the next refresh."
    rows = [(4, "Weekly Refresh", "PAUSED", "ON or PAUSED. Checked at the start of every weekly run."),
            (5, "Benchmark fund", "VOO", "Low-cost index fund every return is compared with."),
            (6, "Outlook year", 2027, "Year used for the company and industry outlook columns."),
            (7, "Minimum data coverage", 0.75, "Below this share of score weight, the row shows 'Not rated'."),
            (8, "Last run", "", "Filled in by the agent."),
            (9, "Last result", "", "Filled in by the agent.")]
    for r, a, b, c in rows:
        st.cell(r, 1, a).font = Font(bold=True)
        st.cell(r, 2, b)
        st.cell(r, 3, c)
        if r < 8:
            st.cell(r, 2).fill = PatternFill("solid", fgColor=INPUT_FILL)
    st["B7"].number_format = "0%"
    dv = DataValidation(type="list", formula1='"ON,PAUSED"', allow_blank=False)
    st.add_data_validation(dv)
    dv.add("B4")

    for top, title, keys in ((12, "Stock score weights", STOCK_F), (20, "Fund score weights", FUND_F)):
        for c, h in enumerate([title, "Weight"], 1):
            style(st.cell(top, c, h), **HEAD)
        for k in keys:
            r = WEIGHT_ROW[k]
            st.cell(r, 1, LABEL[k].capitalize())
            st.cell(r, 2, DEFAULT_W[k]).number_format = "0%"
            st.cell(r, 2).fill = PatternFill("solid", fgColor=INPUT_FILL)
        end = WEIGHT_ROW[keys[-1]]
        st.cell(end + 1, 1, "Total (should be 100%)").font = Font(italic=True)
        st.cell(end + 1, 2, f"=SUM(B{WEIGHT_ROW[keys[0]]}:B{end})").number_format = "0%"

    st.cell(26, 1, "Scoring rules: each metric is scored 1-5 on a straight line between these two values, "
                   "then averaged within its factor.")
    for c, h in enumerate(["Metric", "Value scoring 1", "Value scoring 5", "Counts toward"], 1):
        style(st.cell(27, c, h), **HEAD)
    for i, (_, factor, desc, lo, hi) in enumerate(RULES):
        r = RULE_ROW0 + i
        st.cell(r, 1, desc)
        for c, v in ((2, lo), (3, hi)):
            st.cell(r, c, v).fill = PatternFill("solid", fgColor=INPUT_FILL)
        st.cell(r, 4, LABEL[factor].capitalize())
    for col, w in zip("ABCD", (56, 22, 22, 22)):
        st.column_dimensions[col].width = w

    hs = wb.create_sheet("History")
    for c, (h, w) in enumerate(HIST, 1):
        style(hs.cell(1, c, h), **HEAD)
        hs.column_dimensions[L(c)].width = w
    hs.freeze_panes = "A2"
    return wb


HIST = [("Date", 12), ("Ticker", 9), ("Price", 11), ("Benchmark price", 11), ("Score", 8), ("Stars", 9),
        ("Forward P/E", 10), ("Target", 10), ("Consensus", 10)] + \
       [(LABEL[k].capitalize(), 13) for k in STOCK_F + FUND_F]


# ---------------------------------------------------------------- data collection
def num(v):
    try:
        v = float(v)
    except (TypeError, ValueError):
        return None
    return v if math.isfinite(v) else None


class Blocked(Exception):
    """Yahoo is limiting requests or cannot be reached, so the data is unknown rather than missing."""


PAUSES = (20, 40, 60)  # seconds to wait after each block, shared by all threads
_resume_at = 0.0
_pause_lock = threading.Lock()


def pause_left():
    return max(0.0, _resume_at - time.time())


def is_blocked(e):
    name, text = type(e).__name__, str(e)
    return name == "YFRateLimitError" or "Timeout" in name or "ConnectionError" in name or \
        any(s in text for s in ("Too Many Requests", "HTTP Error 429", "HTTP Error 401", "HTTP Error 5"))


def fetch(fn, tries=2):
    """Call fn. Blocks make every thread pause before retrying; other errors get a quick retry."""
    global _resume_at
    blocks = errors = 0
    while True:
        while pause_left():
            time.sleep(min(1.0, pause_left()))
        try:
            return fn()
        except Exception as e:
            if is_blocked(e):
                if blocks == len(PAUSES):
                    raise Blocked("Yahoo Finance is limiting requests; try again in a few minutes") from e
                with _pause_lock:
                    if not pause_left():
                        _resume_at = time.time() + PAUSES[blocks]
                blocks += 1
            else:
                errors += 1
                if errors >= tries:
                    raise
                time.sleep(1)


# Every lambda passed to fetch/quiet builds a new yf.Ticker: after a block, yfinance marks the old object as
# loaded, so retrying on it would return empty data instead of asking again.
def quiet(fn, default=None):
    """Return default when the data does not exist. A block is raised, never treated as missing data."""
    try:
        return fetch(fn, 1)
    except Blocked:
        raise
    except Exception:
        return default


def benchmark_prices(ticker):
    try:
        return prices(yf.Ticker(ticker))
    except Exception:
        return None


def series(df, *names):
    """Yearly values, newest first, for the first matching statement row."""
    if df is None or df.empty:
        return []
    for n in names:
        if n in df.index:
            return [v for v in (num(x) for x in df.loc[n]) if v is not None]
    return []


def growth(vals):
    # Growth from a zero or negative base is meaningless, so it is left missing.
    return vals[0] / vals[1] - 1 if len(vals) > 1 and vals[1] > 0 else None


def outlook_growth(tk, info, year):
    """Expected revenue growth for the fiscal year that mostly overlaps the outlook year."""
    end = num(info.get("lastFiscalYearEnd"))
    if not end:
        return None
    last = dt.datetime.fromtimestamp(end, dt.timezone.utc)
    est = quiet(lambda: yf.Ticker(tk.ticker).revenue_estimate)
    if est is None or est.empty:
        return None
    for ahead, period in ((1, "0y"), (2, "+1y")):
        fy_end = (last.year + ahead, last.month)
        if (year, 6) <= fy_end <= (year + 1, 5) and period in est.index:
            return num(est.loc[period].get("growth"))
    return None


_industry = {}


def industry_stats(key, year):
    """Forward P/E and outlook growth for up to 8 of the industry's largest companies."""
    if not key:
        return {}
    if key not in _industry:
        out = {}
        top = quiet(lambda: yf.Industry(key).top_companies)
        for sym in ([] if top is None else list(top.index)[:8]):
            tk = yf.Ticker(sym)
            info = quiet(lambda: yf.Ticker(tk.ticker).info, {}) or {}
            out[sym] = (num(info.get("forwardPE")), outlook_growth(tk, info, year))
        _industry[key] = out
    return _industry[key]


def median(vals, need=3):
    vals = [v for v in vals if v is not None]
    return statistics.median(vals) if len(vals) >= need else None


def annual_return(close, years):
    if close is None or close.empty:
        return None
    start = close.index[-1] - __import__("pandas").DateOffset(years=years)
    if close.index[0] > start + dt.timedelta(days=10):
        return None
    base = close[close.index <= start + dt.timedelta(days=5)]
    if base.empty:
        return None
    return float((close.iloc[-1] / base.iloc[-1]) ** (1 / years) - 1)


def prices(tk):
    h = fetch(lambda: yf.Ticker(tk.ticker).history(period="11y", auto_adjust=True))
    return h["Close"].dropna() if not h.empty else None


def collect(ticker, bench, year):
    tk = yf.Ticker(ticker)
    i = fetch(lambda: yf.Ticker(tk.ticker).info) or {}
    kind = i.get("quoteType")
    price = num(i.get("currentPrice")) or num(i.get("regularMarketPrice")) or num(i.get("navPrice"))
    if not price or kind not in ("EQUITY", "ETF", "MUTUALFUND"):
        raise ValueError("ticker not found or not a stock, ETF or mutual fund")
    d = {"ticker": ticker, "name": i.get("longName") or i.get("shortName"), "price": price,
         "type": {"EQUITY": "Stock", "ETF": "ETF", "MUTUALFUND": "Mutual fund"}[kind],
         "pe": num(i.get("trailingPE")), "source": "Yahoo Finance (yfinance)"}
    close = prices(tk)
    if close is not None and len(close) > 200:
        d["r1"], d["r5"], d["r10"] = (annual_return(close, y) for y in (1, 5, 10))
        d["vol"] = float(close.pct_change().tail(252).std() * math.sqrt(252))
        five = close[close.index >= close.index[-1] - dt.timedelta(days=1826)]
        d["dd"] = float((five / five.cummax() - 1).min())
        for k, r in (("vs5", "r5"), ("vs10", "r10")):
            if d.get(r) is not None and bench.get(r) is not None:
                d[k] = d[r] - bench[r]

    if kind != "EQUITY":
        d.update(sector=i.get("category"), industry="Fund", div=num(i.get("yield")), beta=num(i.get("beta3Year")))
        aum = num(i.get("totalAssets"))
        d["aum"] = aum / 1e9 if aum else None
        fee = num(i.get("netExpenseRatio"))
        d["fee"] = fee / 100 if fee is not None else None  # Yahoo gives this one in percent
        top = quiet(lambda: yf.Ticker(tk.ticker).funds_data.top_holdings)
        if top is not None and not top.empty:
            d["top10"] = float(top["Holding Percent"].head(10).sum())
            d["holdings"] = ", ".join(map(str, top.index[:5]))
        return d

    d.update(sector=i.get("sector"), industry=i.get("industry"), eps=num(i.get("trailingEps")),
             fpe=num(i.get("forwardPE")), margin=num(i.get("profitMargins")), roe=num(i.get("returnOnEquity")),
             roa=num(i.get("returnOnAssets")), beta=num(i.get("beta")), rmean=num(i.get("recommendationMean")),
             nan=num(i.get("numberOfAnalystOpinions")), target=num(i.get("targetMeanPrice")))
    d["rating"] = (i.get("recommendationKey") or "").replace("_", " ").title() or None
    if d["rating"] == "None":
        d["rating"] = None
    if d["fpe"] is not None and d["fpe"] <= 0:
        d["fpe"] = None
    d["peg"] = num(i.get("pegRatio")) or num(i.get("trailingPegRatio"))
    if d["peg"] is not None and d["peg"] <= 0:
        d["peg"] = None
    d["div"] = (num(i.get("dividendRate")) or 0) / price
    cap = num(i.get("marketCap"))
    d["mcap"] = cap / 1e9 if cap else None
    d["upside"] = d["target"] / price - 1 if d["target"] else None
    if d["fpe"] and d["peg"]:
        d["g5"] = d["fpe"] / d["peg"] / 100

    inc, bal = quiet(lambda: yf.Ticker(tk.ticker).income_stmt), quiet(lambda: yf.Ticker(tk.ticker).balance_sheet)
    rev, ni = series(inc, "Total Revenue"), series(inc, "Net Income")
    d["rev_yoy"], d["ni_yoy"] = growth(rev), growth(ni)
    if len(rev) >= 4 and rev[-1] > 0 and rev[0] > 0:
        d["rev_cagr"] = (rev[0] / rev[-1]) ** (1 / (len(rev) - 1)) - 1
    if inc is not None and not inc.empty:
        d["fy"] = str(inc.columns[0])[:10]

    d["lender"] = (d["industry"] or "").startswith(LENDERS)
    if not d["lender"]:
        de = num(i.get("debtToEquity"))
        d["de"] = de / 100 if de is not None else None  # Yahoo gives this one in percent
        # Yahoo's summary figure is "levered" and runs low, so use the cash flow statement (last 12 months).
        cash = series(quiet(lambda: yf.Ticker(tk.ticker).ttm_cashflow), "Free Cash Flow") or \
            series(quiet(lambda: yf.Ticker(tk.ticker).cashflow), "Free Cash Flow")
        fcf = cash[0] if cash else None
        if fcf is not None and cap and i.get("financialCurrency") == i.get("currency"):
            d["fcfy"] = fcf / cap
        ebit, capital, tax = (series(inc, "EBIT"), series(bal, "Invested Capital"),
                              series(inc, "Tax Rate For Calcs"))
        if ebit and capital and capital[0] > 0:
            d["roic"] = ebit[0] * (1 - (tax[0] if tax else 0.21)) / capital[0]

    d["g_out"] = outlook_growth(tk, i, year)
    peers = industry_stats(i.get("industryKey"), year)
    d["peer_pe"] = median([p for s, (p, _) in peers.items() if s != ticker and p and p > 0])
    d["ind_out"] = median([g for _, g in peers.values()])
    if d["ind_out"] is not None:
        d["ind_label"] = "Strong" if d["ind_out"] >= .10 else "Moderate" if d["ind_out"] >= .04 else "Weak"
    if d["fpe"] and d["peer_pe"]:
        d["pe_rel"] = d["fpe"] / d["peer_pe"]
    return d


# ---------------------------------------------------------------- scoring
def score(d, rules, weights, min_cover):
    """Fill factor scores, the overall score, the explanation and the missing-data list."""
    factors = STOCK_F if d["type"] == "Stock" else FUND_F
    lender = d.get("lender")
    parts, missing = {f: [] for f in factors}, []
    for key, factor, desc, lo, hi in rules:
        if factor not in factors or (lender and key in ("de", "fcfy", "roic")) or \
                (d["type"] == "Stock" and not lender and key in ("roa", "roe")):
            continue
        v = d.get(key)
        if v is None:
            missing.append(re.sub(r" \(.*", "", desc))
        else:
            parts[factor].append(1 + 4 * min(1, max(0, (v - lo) / (hi - lo))))
    for f in factors:
        d[f] = round(statistics.mean(parts[f]), 2) if parts[f] else None
    have = [f for f in factors if d[f] is not None]
    total, cover = sum(weights[f] for f in factors), sum(weights[f] for f in have)
    d["missing"] = "; ".join(missing) or "None"
    d["overall"] = None
    if not total or cover / total < min_cover - 1e-9:
        d["why"] = "Not rated: too much data is missing"
        return
    d["overall"] = sum(weights[f] * d[f] for f in have) / cover
    rank = sorted(have, key=lambda f: d[f])
    d["why"] = (f"Helped most by {LABEL[rank[-1]]} ({d[rank[-1]]:.1f}/5); "
                f"held back by {LABEL[rank[0]]} ({d[rank[0]]:.1f}/5)")


def main_risk(d):
    """The first risk that applies, most serious first, always with its number."""
    g = d.get
    checks = [
        (g("fcfy") is not None and g("fcfy") < 0, lambda: "Spends more cash than it generates"),
        (g("de") is not None and g("de") > 2, lambda: f"High debt: {d['de']:.1f}x equity"),
        (g("ni_yoy") is not None and g("ni_yoy") < -.10, lambda: f"Annual profit fell {-d['ni_yoy']:.0%}"),
        (g("pe_rel") is not None and g("pe_rel") > 1.4,
         lambda: f"Expensive: forward P/E is {d['pe_rel']:.1f}x its industry median"),
        (g("peg") is not None and g("peg") > 3, lambda: f"Price is high for its expected growth (PEG {d['peg']:.1f})"),
        (g("fee") is not None and g("fee") > .0075, lambda: f"High fee of {d['fee']:.2%} a year"),
        (g("dd") is not None and g("dd") < -.5, lambda: f"Large swings: fell {-d['dd']:.0%} at one point in 5 years"),
        (g("top10") is not None and g("top10") > .35,
         lambda: f"Concentrated: top 10 holdings are {d['top10']:.0%} of the fund"),
        (g("vol") is not None and g("vol") > .35, lambda: f"High volatility ({d['vol']:.0%} a year)"),
        (g("dd") is not None, lambda: f"Market risk: largest 5-year drop was {-d['dd']:.0%}"),
    ]
    return next((msg() for hit, msg in checks if hit), "Not enough data to assess")


def stars(x):
    n = int(x + 0.5)
    return "★" * n + "☆" * (5 - n)


# ---------------------------------------------------------------- writing
def safe(v):
    """Keep text from the web from being read as an Excel formula."""
    return "'" + v if isinstance(v, str) and v[:1] in "=+-@" else v


def write_rnd(ws, rows, when):
    if ws.max_row:
        ws.delete_rows(1, ws.max_row)
    ws.conditional_formatting = type(ws.conditional_formatting)()
    ws["A1"] = "R&D: all research in one place"
    ws["A1"].font = Font(bold=True, size=14, color=NAVY)
    ws["A2"] = (f"Updated {when}. Stars are a rule-based screening score from the Settings tab, not investment advice. "
                "This tab is rewritten at every refresh.")
    for c, (_, head, group, _, width) in enumerate(COLS, 1):
        fill = PatternFill("solid", fgColor=GROUP_COLOR[group])
        if c == 1 or COLS[c - 2][2] != group:
            ws.cell(3, c, group)
        style(ws.cell(3, c), font=Font(bold=True, color="FFFFFF"), fill=fill)
        style(ws.cell(HDR, c, head), **{**HEAD, "fill": fill})
        ws.column_dimensions[L(c)].width = width
    ws.row_dimensions[HDR].height = 62
    for r, d in enumerate(rows, HDR + 1):
        for c, (key, _, _, fmt, _) in enumerate(COLS, 1):
            v = d.get(key)
            cell = ws.cell(r, c, "n/a" if v is None or v == "" else safe(v))
            cell.alignment = Alignment(vertical="center", wrap_text=key in ("name", "why", "risk", "change", "missing",
                                                                          "industry", "holdings", "sector", "source"),
                                       horizontal="right" if fmt else None)
            if fmt:
                cell.number_format = fmt
            if v is None or v == "":
                cell.font = Font(color="A6A6A6")
        if d.get("type"):
            keys = STOCK_F if d["type"] == "Stock" else FUND_F
            ref = {k: f"{L(KEY[k])}{r}" for k in keys}
            w = {k: f"Settings!$B${WEIGHT_ROW[k]}" for k in keys}
            cover = "+".join(f"ISNUMBER({ref[k]})*{w[k]}" for k in keys)
            total = "+".join(w[k] for k in keys)
            points = "+".join(f"N({ref[k]})*{w[k]}" for k in keys)
            sc = f"{L(KEY['score'])}{r}"
            ws[sc] = f'=IFERROR(IF(({cover})/({total})<Settings!$B$7-0.000000001,"n/a",({points})/({cover})),"n/a")'
            ws.cell(r, KEY["stars"], f'=IF(ISNUMBER({sc}),REPT("★",INT({sc}+0.5))&REPT("☆",5-INT({sc}+0.5)),"Not rated")')
            style(ws.cell(r, KEY["stars"]), font=Font(color="BF8F00", size=13), alignment=Alignment(vertical="center"))
            ws[sc].font = Font(bold=True)
        ws.cell(r, 1).font = Font(bold=True)
        ws.row_dimensions[r].height = 34
    last = HDR + len(rows)
    if rows:
        for a, b in (("score", "score"), ("s_strength", "f_ret")):
            ws.conditional_formatting.add(
                f"{L(KEY[a])}{HDR + 1}:{L(KEY[b])}{last}",
                ColorScaleRule(start_type="num", start_value=1, start_color="F8B4AB", mid_type="num", mid_value=3,
                               mid_color="FFF2CC", end_type="num", end_value=5, end_color="A9D8A0"))
        ws.auto_filter.ref = f"A{HDR}:{L(len(COLS))}{last}"
    ws.freeze_panes = ws.cell(HDR + 1, 4)


def write_history(ws, rows, bench_price, today):
    for r in range(ws.max_row, 1, -1):  # a second run on the same day replaces the first
        if str(ws.cell(r, 1).value)[:10] == today:
            ws.delete_rows(r)
    for d in rows:
        if d.get("type"):
            o = d["overall"]
            ws.append([today, d["ticker"], d["price"], bench_price, round(o, 2) if o else None,
                       int(o + .5) if o else None, d.get("fpe"), d.get("target"), d.get("rmean")]
                      + [d.get(k) for k in STOCK_F + FUND_F])


def previous(ws, today):
    prev = {}
    for date, tick, price, _, sc, st, *_ in ws.iter_rows(min_row=2, max_col=9, values_only=True):
        if date and str(date)[:10] < today:
            prev[tick] = (str(date)[:10], price, st)
    return prev


def log(msg):
    line = f"{dt.datetime.now():%Y-%m-%d %H:%M} {msg}"
    print(line, flush=True)
    with open(CACHE / "agent.log", "a", encoding="utf-8") as f:
        f.write(line + "\n")


def save(wb):
    tmp = BOOK.with_name("~saving_" + BOOK.name)
    wb.save(tmp)
    try:
        if BOOK.exists():
            shutil.copy2(BOOK, CACHE / "previous_version.xlsx")
        os.replace(tmp, BOOK)
    except PermissionError:
        tmp.unlink(missing_ok=True)
        raise SystemExit(log("STOPPED: the workbook is open. Close it in Excel and run again.") or 1)


def is_open():
    return (BOOK.parent / ("~$" + BOOK.name)).exists()


def refresh(scheduled):
    if is_open():
        log("STOPPED: the workbook is open. Close it in Excel and run again.")
        return 1
    wb = load_workbook(BOOK)
    st = wb["Settings"]
    if scheduled and str(st["B4"].value).strip().upper() != "ON":
        log("Weekly refresh is PAUSED in Settings; nothing was changed.")
        return 0

    year = int(st["B6"].value)
    weights = {k: num(st.cell(r, 2).value) or 0 for k, r in WEIGHT_ROW.items()}
    rules = []
    for n, (k, f, desc, lo, hi) in enumerate(RULES):
        a, b = num(st.cell(RULE_ROW0 + n, 2).value), num(st.cell(RULE_ROW0 + n, 3).value)
        rules.append((k, f, desc, a, b) if None not in (a, b) and a != b else (k, f, desc, lo, hi))

    wanted, manual = [], {}
    for row in wb["Input"].iter_rows(min_row=5, max_col=7, values_only=True):
        t = str(row[0] or "").strip().upper().replace(".", "-")
        if t and str(row[1] or "").strip().lower() == "yes" and t not in manual:
            wanted.append(t)
            manual[t] = dict(zip(("m_star", "m_zacks", "m_tip", "m_fool"), row[3:7]))
    if not wanted:
        log("STOPPED: no active tickers on the Input tab.")
        return 1

    bench_t = str(st["B5"].value).strip().upper()
    close = benchmark_prices(bench_t)
    if close is None:
        log(f"STOPPED: could not reach the data source (benchmark {bench_t}). The workbook was not changed.")
        return 1
    bench = {"r5": annual_return(close, 5), "r10": annual_return(close, 10)}
    now = dt.datetime.now()
    today, when = f"{now:%Y-%m-%d}", f"{now:%Y-%m-%d %H:%M}"
    prev, rows, failed = previous(wb["History"], today), [], []
    for t in wanted:
        try:
            d = collect(t, bench, year)
            score(d, rules, weights, num(st["B7"].value) or 0)
            d["risk"] = main_risk(d)
            if t in prev:
                date, p, s = prev[t]
                new = int(d["overall"] + .5) if d["overall"] else None
                d["change"] = f"Price {d['price'] / p - 1:+.1%} since {date}" + \
                              (f"; stars {s} to {new}" if s != new else "; stars unchanged")
            else:
                d["change"] = "First snapshot"
            log(f"{t}: {stars(d['overall']) if d['overall'] else 'Not rated'}")
        except Exception as e:
            failed.append(t)
            d = {"ticker": t, "stars": "No data", "why": f"Could not load: {str(e)[:120]}"}
            log(f"{t}: FAILED {e!r}")
        d.update(manual[t], updated=when)
        rows.append(d)
    if len(failed) == len(wanted):
        log("STOPPED: every ticker failed. The workbook was not changed.")
        return 1

    write_rnd(wb["R&D"], rows, when)
    write_history(wb["History"], rows, float(close.iloc[-1]), today)
    result = f"{len(wanted) - len(failed)} of {len(wanted)} updated" + (f"; failed: {', '.join(failed)}" if failed else "")
    st["B8"], st["B9"] = when, result
    save(wb)
    log("Done: " + result)
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    ap = argparse.ArgumentParser()
    ap.add_argument("--scheduled", action="store_true")
    ap.add_argument("--init", action="store_true")
    a = ap.parse_args()
    if a.init and not BOOK.exists():
        save(build_book())
        log("Workbook created.")
    if not BOOK.exists():
        raise SystemExit("Workbook not found. Run with --init to create it.")
    sys.exit(refresh(a.scheduled))

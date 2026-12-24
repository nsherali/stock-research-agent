"""Made-up companies and funds for the demo. Every name and number is invented.

Sample tickers end in 0 because real US tickers contain no digits.
"""
import random

SOURCE = "Made-up sample data"
# ticker, name, sector, industry, price, shares (B), P/E, fwd P/E, industry P/E, PEG, revenue growth, profit growth,
# net margin, return on capital, cash flow yield, debt/equity, consensus, industry outlook growth
STOCKS = [
    ("BRW0", "Brindlewick Robotics", "Technology", "Industrial Automation", 184.2, .62, 31, 24, 26, 1.1, .24, .31, .22, .27, .034, .18, 1.6, .14),
    ("QLT0", "Quillthorn Software", "Technology", "Business Software", 96.4, 1.4, 44, 33, 28, 1.9, .19, .22, .18, .16, .026, .35, 1.9, .12),
    ("OSM0", "Ostermoor Chips", "Technology", "Semiconductors", 312.7, .95, 22, 16, 21, .7, .46, .63, .37, .34, .041, .12, 1.5, .21),
    ("PXV0", "Pixelvane Games", "Communication Services", "Video Games", 41.3, .71, 58, 36, 22, 3.4, .04, -.18, .06, .07, .015, .62, 2.8, .05),
    ("TLW0", "Tallowmere Telecom", "Communication Services", "Telecom Services", 38.9, 3.2, 11, 10, 11, 3.1, .01, .02, .13, .08, .082, 1.72, 2.6, .02),
    ("MRB0", "Marrowby Bank", "Financial Services", "Banks - Regional", 72.5, 1.1, 11, 10, 10, 1.3, .06, .09, .29, None, None, None, 2.1, .05),
    ("HXP0", "Hexapay Networks", "Financial Services", "Digital Payments", 158.1, .88, 34, 27, 19, 1.7, .16, .2, .41, .33, .031, .44, 1.7, .11),
    ("FNL0", "Fennel & Loom", "Consumer Cyclical", "Apparel Retail", 63.8, .54, 19, 17, 18, 1.8, .08, .1, .1, .18, .052, .7, 2.2, .06),
    ("GRD0", "Gridlark Motors", "Consumer Cyclical", "Electric Vehicles", 18.6, 1.9, None, None, 24, None, .33, None, -.21, -.12, -.093, 2.4, 3.3, .09),
    ("PNC0", "Pennycress Foods", "Consumer Defensive", "Packaged Foods", 54.7, 1.3, 18, 17, 18, 2.8, .03, .04, .12, .13, .058, .95, 2.4, .03),
    ("DUN0", "Dunwhistle Grocers", "Consumer Defensive", "Grocery Stores", 87.9, .77, 23, 21, 20, 2.3, .06, .08, .03, .15, .044, .81, 2.0, .04),
    ("VLM0", "Velmora Pharma", "Healthcare", "Drug Makers", 121.4, 2.1, 17, 14, 17, 1.4, .09, .13, .24, .21, .061, .58, 1.8, .07),
    ("SRG0", "Suregrove Devices", "Healthcare", "Medical Devices", 238.6, .41, 39, 32, 29, 2.2, .13, .17, .21, .17, .024, .22, 1.9, .09),
    ("KTR0", "Kestrun Wind", "Utilities", "Renewable Power", 29.4, 1.6, 26, 21, 18, 2.4, .11, .05, .15, .06, -.022, 2.1, 2.3, .06),
    ("OAK0", "Oakhollow Energy", "Energy", "Oil & Gas Producers", 66.2, 1.2, 9, 10, 11, 4.2, -.07, -.21, .17, .14, .11, .39, 2.5, .01),
    ("BLD0", "Bouldermark Cement", "Basic Materials", "Building Materials", 112.3, .36, 20, 17, 18, 1.5, .07, .12, .14, .16, .049, .66, 2.1, .05),
    ("CRN0", "Craneford Industrial", "Industrials", "Heavy Machinery", 203.5, .48, 18, 16, 18, 1.4, .08, .11, .15, .22, .056, .74, 2.0, .06),
    ("NST0", "Nestbarrow Properties", "Real Estate", "Apartment REITs", 48.1, .9, 33, 30, 28, 3.6, .04, .03, .19, .05, .037, 1.35, 2.5, .04),
]
# ticker, name, category, type, price, assets ($B), fee, top-10 weight, yield, 5-yr and 10-yr returns, volatility, drop
FUNDS = [
    ("SMK0", "Sample Whole Market Index", "Large Blend", "ETF", 142.6, 88, .0004, .28, .013, .101, .118, .16, -.25),
    ("SDV0", "Sample Dividend Growers", "Large Value", "ETF", 61.9, 21, .0008, .33, .029, .092, .104, .13, -.18),
    ("SBD0", "Sample Total Bond", "Bonds", "ETF", 50.3, 35, .0005, .09, .041, .012, .021, .06, -.17),
    ("SGL0", "Sample World ex-US Index", "Foreign Large Blend", "ETF", 74.8, 27, .0007, .12, .027, .071, .066, .15, -.29),
    ("SAC0", "Sample Active Growth Fund", "Large Growth", "Mutual fund", 38.2, 6, .0092, .52, .002, .064, .097, .23, -.41),
]
BENCH = {"r5": .10, "r10": .117}


def sample_rows():
    rnd, rows = random.Random(7), []
    for (t, name, sector, industry, price, shares, pe, fpe, peer, peg, rev, ni, margin, roic, fcfy, de, mean,
         outlook) in STOCKS:
        lender = industry.startswith("Banks")
        target = price * (1 + (2.9 - mean) * .16)
        beta, r5 = round(rnd.uniform(.6, 1.6), 2), round(.02 + rev * .5 + rnd.uniform(-.03, .05), 3)
        rows.append({
            "ticker": t, "name": f"{name} (sample)", "type": "Stock", "sector": sector, "industry": industry,
            "lender": lender, "price": price, "mcap": price * shares, "pe": pe, "fpe": fpe, "peer_pe": peer,
            "eps": price / pe if pe else -1.84, "peg": peg, "pe_rel": fpe / peer if fpe else None,
            "g5": fpe / peg / 100 if fpe and peg else None, "div": 0 if rev > .12 else round(rnd.uniform(.01, .04), 4),
            "rev_yoy": rev, "ni_yoy": ni, "rev_cagr": round(rev * .85, 3), "g_out": round(rev * .8 + .01, 3),
            "ind_out": outlook, "ind_label": "Strong" if outlook >= .10 else "Moderate" if outlook >= .04 else "Weak",
            "margin": margin, "roic": roic, "roe": .14 if lender else round(roic * 1.3, 3),
            "roa": .012 if lender else round(roic * .6, 3), "fcfy": fcfy, "de": de, "rmean": mean,
            "rating": "Strong Buy" if mean <= 1.5 else "Buy" if mean <= 2.5 else "Hold" if mean <= 3.5 else "Sell",
            "nan": rnd.randint(6, 40), "target": target, "upside": target / price - 1,
            "r1": round(rnd.uniform(-.2, .35), 3), "r5": r5, "r10": round(r5 * .9 + .01, 3),
            "vs5": r5 - BENCH["r5"], "vs10": r5 * .9 + .01 - BENCH["r10"], "vol": round(.13 + beta * .13, 3),
            "dd": -round(.16 + beta * .2, 3), "beta": beta, "fy": "Sample", "updated": "Sample", "source": SOURCE})
    rows.append({"ticker": "NEW0", "name": "Newlyn Orbital (sample)", "type": "Stock", "sector": "Industrials",
                 "industry": "Space Launch", "price": 27.4, "mcap": 9.8, "eps": -.62, "div": 0, "rev_yoy": .71,
                 "margin": -.34, "vol": .68, "source": SOURCE, "updated": "Sample"})
    for t, name, cat, kind, price, aum, fee, top, dy, r5, r10, vol, dd in FUNDS:
        rows.append({"ticker": t, "name": name, "type": kind, "sector": cat, "industry": "Fund", "price": price,
                     "aum": aum, "fee": fee, "top10": top, "div": dy, "r1": round(r5 * 1.2, 3), "r5": r5, "r10": r10,
                     "vs5": r5 - BENCH["r5"], "vs10": r10 - BENCH["r10"], "vol": vol, "dd": dd,
                     "beta": round(vol / .16, 2), "source": SOURCE, "updated": "Sample"})
    return rows

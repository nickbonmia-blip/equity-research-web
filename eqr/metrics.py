"""
Metric engine. These Python calculations mirror the live Excel formulas
written by excel_report.py (the test suite checks that the two agree).
"""
from __future__ import annotations

import numpy as np
import pandas as pd

from .data import CompanyData

RATIO_LABELS = {
    "revenue_growth": "Revenue growth (YoY)",
    "gross_margin": "Gross margin",
    "operating_margin": "Operating margin",
    "ebitda_margin": "EBITDA margin",
    "net_margin": "Net margin",
    "fcf_margin": "FCF margin",
    "roe": "ROE (net income / ending equity)",
    "roa": "ROA (net income / total assets)",
    "debt_to_equity": "Debt / equity",
    "net_debt_to_ebitda": "Net debt / EBITDA",
}
MULTIPLE_RATIOS = {"debt_to_equity", "net_debt_to_ebitda"}  # shown as 0.0x, not %

VALUATION_LABELS = {
    "pe": "P/E",
    "ev_ebitda": "EV / EBITDA",
    "ev_revenue": "EV / Revenue",
    "pb": "P / Book",
    "fcf_yield": "FCF yield",
}


def safe_div(a, b) -> float:
    if a is None or b is None or pd.isna(a) or pd.isna(b) or b == 0:
        return np.nan
    return float(a) / float(b)


def ratio_table(cd: CompanyData) -> pd.DataFrame:
    """Per-year ratios. Index = fiscal years, columns = RATIO_LABELS keys."""
    f = cd.financials
    out = pd.DataFrame(index=f.index)
    out["revenue_growth"] = f["revenue"].pct_change(fill_method=None)
    for key, num in [("gross_margin", "gross_profit"), ("operating_margin", "operating_income"),
                     ("ebitda_margin", "ebitda"), ("net_margin", "net_income"),
                     ("fcf_margin", "free_cash_flow")]:
        out[key] = [safe_div(n, r) for n, r in zip(f[num], f["revenue"])]
    out["roe"] = [safe_div(n, e) for n, e in zip(f["net_income"], f["total_equity"])]
    out["roa"] = [safe_div(n, a) for n, a in zip(f["net_income"], f["total_assets"])]
    out["debt_to_equity"] = [safe_div(d, e) for d, e in zip(f["total_debt"], f["total_equity"])]
    nd = f["total_debt"].fillna(0) - f["cash"].fillna(0)
    out["net_debt_to_ebitda"] = [safe_div(n, e) if e and e > 0 else np.nan
                                 for n, e in zip(nd, f["ebitda"])]
    return out


def revenue_cagr(cd: CompanyData) -> float:
    r = cd.financials["revenue"].dropna()
    n = len(r) - 1
    if n < 1 or r.iloc[0] <= 0 or r.iloc[-1] <= 0:
        return np.nan
    return (r.iloc[-1] / r.iloc[0]) ** (1 / n) - 1


def valuation(cd: CompanyData) -> dict:
    l = cd.latest()
    eps, ni = l["eps_diluted"], l["net_income"]
    if pd.notna(eps) and eps > 0:
        pe = cd.price / eps
    elif pd.notna(ni) and ni > 0:
        pe = cd.market_cap / ni
    else:
        pe = np.nan
    ebitda = l["ebitda"]
    return {
        "market_cap": cd.market_cap,
        "net_debt": cd.net_debt,
        "enterprise_value": cd.enterprise_value,
        "pe": pe,
        "ev_ebitda": cd.enterprise_value / ebitda if pd.notna(ebitda) and ebitda > 0 else np.nan,
        "ev_revenue": safe_div(cd.enterprise_value, l["revenue"]),
        "pb": cd.market_cap / l["total_equity"] if pd.notna(l["total_equity"]) and l["total_equity"] > 0 else np.nan,
        "fcf_yield": safe_div(l["free_cash_flow"], cd.market_cap),
    }


def snapshot(cd: CompanyData) -> dict:
    """Latest-year ratios + current valuation + revenue CAGR, flat dict."""
    s = ratio_table(cd).iloc[-1].to_dict()
    s.update(valuation(cd))
    s["revenue_cagr"] = revenue_cagr(cd)
    return s


PEER_COLUMNS = ["market_cap", "enterprise_value", "revenue_growth", "gross_margin",
                "operating_margin", "net_margin", "roe", "debt_to_equity",
                "pe", "ev_ebitda", "ev_revenue", "pb"]


def peer_table(target: CompanyData, peers: list[CompanyData]) -> pd.DataFrame:
    """Rows: target then peers, plus peer median. Columns: PEER_COLUMNS."""
    rows = {c.ticker: {k: snapshot(c)[k] for k in PEER_COLUMNS} for c in [target, *peers]}
    df = pd.DataFrame.from_dict(rows, orient="index")
    if peers:
        df.loc["Peer median"] = df.loc[[p.ticker for p in peers]].median(numeric_only=True)
    return df


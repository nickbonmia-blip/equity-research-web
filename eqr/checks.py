"""Data Check: compares the figures used in the model with every other source.

SEC XBRL data is messy (custom tags, partial notes, several share classes), so the tool
cannot be right for every company. Every key line item is compared with Yahoo Finance and,
when API keys are set, Alpha Vantage and Finnhub. A figure is
flagged when it is more than 10% away from the median of the other sources.
"""
from __future__ import annotations

import statistics

import pandas as pd

ITEMS = [  # (field, label, why it matters)
    ("revenue", "Revenue", "drives every projection"),
    ("operating_income", "Operating income (EBIT)", "sets the margins"),
    ("net_income", "Net income", "P/E and tax rate"),
    ("d_and_a", "Depreciation & amortization", "EBITDA and free cash flow"),
    ("capex", "Capital expenditures", "free cash flow"),
    ("total_debt", "Total debt", "WACC and net debt"),
    ("cash", "Cash & short-term investments", "net debt"),
]
TOLERANCE = 0.10        # flag differences above 10% ...
MATERIAL = 0.01         # ... unless the item is under 1% of revenue (too small to matter)


def sources(target) -> dict[str, pd.DataFrame]:
    """Every source with figures for this company, SEC first."""
    out = {}
    if target.sec_financials is not None:
        out["SEC (10-K)"] = target.sec_financials
    if target.alt_financials is not None:
        out["Yahoo"] = target.alt_financials
    out.update(target.extra_sources or {})
    return out


def _value(df, y, field, name):
    if y not in df.index or field not in df.columns:
        return None
    v = df.at[y, field]
    if name == "Yahoo" and field == "total_debt" and "debt_ex_leases" in df.columns:
        xl = df.at[y, "debt_ex_leases"], df.at[y, "current_debt"]
        if pd.notna(xl[0]) or pd.notna(xl[1]):         # compare like with like: debt excluding leases
            v = (0.0 if pd.isna(xl[0]) else xl[0]) + (0.0 if pd.isna(xl[1]) else xl[1])
    if pd.isna(v):
        return None
    return abs(float(v)) if field == "capex" else float(v)


def reconcile(target) -> list[dict]:
    """One row per item and year: each source's value, value used, gap to the others, status."""
    src = sources(target)
    if len(src) < 2:
        return []
    used = target.financials
    sec = src.get("SEC (10-K)")
    rows = []
    for field, label, why in ITEMS:
        for y in used.index:
            vals = {n: _value(df, y, field, n) for n, df in src.items()}
            if sum(v is not None for v in vals.values()) < 1:
                continue
            u = used.at[y, field]
            u = None if pd.isna(u) else (abs(float(u)) if field == "capex" else float(u))
            sec_v = vals.get("SEC (10-K)")
            others = [v for n, v in vals.items() if n != "SEC (10-K)" and v is not None]
            rev = used.at[y, "revenue"]
            med = None
            if u is None or not others:
                status, diff, agree = "Only one source", None, None
            else:
                med = statistics.median(others)
                big = max(abs(u), abs(med))
                diff = (u - med) / big if big else 0.0
                agree = sum(abs(u - v) <= TOLERANCE * max(abs(u), abs(v), 1) for v in others)
                small = pd.notna(rev) and rev and big < MATERIAL * abs(rev)
                status = "Check" if abs(diff) > TOLERANCE and not small else "OK"
                if (status == "OK" and sec is not None and sec_v is not None and field != "revenue"
                        and abs(sec_v - u) > TOLERANCE * max(abs(sec_v), abs(u))):
                    status = "Resolved"     # the tool already replaced a wrong SEC figure
            rows.append({"item": label, "field": field, "year": y, "values": vals, "used": u, "other": med,
                         "diff": diff, "agree": agree, "n_other": len(others), "status": status, "why": why})
    # share count (latest): Yahoo vs SEC basic weighted average
    sb = (target.options or {}).get("_basic_shares")
    if sb and sb > target.shares / 100:         # smaller: filed in millions (McDonald's), not comparable
        ys = target.shares
        diff = (sb - ys) / max(sb, ys)
        rows.append({"item": "Shares outstanding", "field": "shares", "year": used.index[-1],
                     "values": {"SEC (10-K)": sb, "Yahoo": ys}, "used": target.shares, "other": sb, "diff": diff,
                     "agree": None, "n_other": 1, "status": "Check" if abs(diff) > TOLERANCE else "OK",
                     "why": "per-share value (SEC = weighted average for the year, so small gaps are normal)"})
    return rows


def _amount(v: float, field: str) -> str:
    n = f"{abs(v) / 1e9:,.1f}B" if abs(v) >= 999.5e6 else f"{abs(v) / 1e6:,.0f}M"
    return f"{n} shares" if field == "shares" else ("-$" if v < 0 else "$") + n


def summary(rows: list[dict]) -> dict | None:
    """The flagged figures in plain words: {"text", "minor"}. Minor: nothing in the latest year is far off, and
    every figure flagged there is the one the company filed."""
    bad = [r for r in rows if r["status"] == "Check"]
    if not bad:
        return None
    newest = max(r["year"] for r in rows)
    top = max(bad, key=lambda r: (r["year"], abs(r["diff"])))

    def origin(r):
        return next((n for n, v in r["values"].items() if v is not None and abs(v - r["used"]) <= 0.005 * abs(v)), None)
    src = {"SEC (10-K)": ", as filed with the SEC", None: ""}.get(origin(top), f", from {origin(top)}")
    text = (f"{top['item']} for {top['year']}: this model uses {_amount(top['used'], top['field'])}{src}. "
            f"Other sources show {_amount(top['other'], top['field'])}. "
            + ("Some sources count leases as debt and others do not." if top["field"] == "total_debt" else
               "Sources can define the same item differently."))
    if top["field"] == "shares":
        text = (f"This model uses {_amount(top['used'], 'shares')}, the current count from Yahoo. The company's latest annual "
                f"filing averages {_amount(top['other'], 'shares')} over the year. Buybacks, new shares or a split can explain the gap.")
    if len(bad) > 1:
        text += f" {len(bad) - 1} other figure{'s' if len(bad) > 2 else ''} differ{'' if len(bad) > 2 else 's'} by more than 10%."
    minor = all(r["year"] != newest or (abs(r["diff"]) <= 0.25 and origin(r) == "SEC (10-K)") for r in bad)
    return {"text": text + " The Data Check sheet in the Excel file compares every source.", "minor": minor}

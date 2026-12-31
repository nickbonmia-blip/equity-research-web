"""Extra data sources used to cross-check the SEC figures on the Data Check sheet.

Each provider returns the same small set of line items per fiscal year, labelled FY<year the
fiscal year ends>, like the rest of the tool. Providers need a free API key, read from
api_keys.json next to server.py (or the environment variables below). A provider without a key
is skipped, and the Data Check sheet says so.

Free plans have small daily limits (Alpha Vantage: 25 requests a day), so answers are cached
on disk for a day and only the company being valued is checked, not its peers.
"""
from __future__ import annotations

import hashlib
import json
import os
import time

import pandas as pd

from .data import SEC_TAGS, fy_label

CHECK_FIELDS = ["revenue", "operating_income", "net_income", "d_and_a", "capex", "total_debt", "cash"]
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CACHE = os.path.join(ROOT, ".cache")
KEYS_FILE = os.path.join(ROOT, "api_keys.json")
ENV = {"alphavantage": "ALPHAVANTAGE_API_KEY", "finnhub": "FINNHUB_API_KEY"}
NAMES = {"alphavantage": "Alpha Vantage", "finnhub": "Finnhub"}
SIGNUP = {"alphavantage": "https://www.alphavantage.co/support/#api-key",
          "finnhub": "https://finnhub.io/register"}


def hosted() -> bool:
    """On the public site. Both providers' free plans are for personal use, so it never asks them."""
    return bool(os.environ.get("RENDER_EXTERNAL_HOSTNAME"))


class SourceError(RuntimeError):
    pass


def keys() -> dict[str, str]:
    if hosted():
        return {}
    found = {}
    if os.path.exists(KEYS_FILE):
        with open(KEYS_FILE) as f:
            found = {k: v.strip() for k, v in json.load(f).items() if isinstance(v, str) and v.strip()}
    for k, env in ENV.items():
        if os.environ.get(env):
            found[k] = os.environ[env]
    return {k: v for k, v in found.items() if k in ENV}


def _get(url: str, params: dict, headers: dict | None = None):
    """GET with a one-day disk cache. The key is part of the cache name only as a hash."""
    import requests
    os.makedirs(CACHE, exist_ok=True)
    name = hashlib.sha256(json.dumps([url, sorted(params.items())]).encode()).hexdigest()[:32]
    path = os.path.join(CACHE, name + ".json")
    if os.path.exists(path) and time.time() - os.path.getmtime(path) < 86400:
        with open(path) as f:
            return json.load(f)
    r = requests.get(url, params=params, headers=headers or {}, timeout=30)
    if r.status_code == 429:
        raise SourceError("daily limit reached")
    if r.status_code in (401, 403):
        raise SourceError("the API key was refused or this data is not on the free plan")
    if r.status_code != 200:
        raise SourceError(f"request failed ({r.status_code})")
    data = r.json()
    if isinstance(data, dict):
        msg = data.get("Error Message") or data.get("error") or data.get("Note") or data.get("Information")
        if msg:     # providers echo the API key in some messages, so never pass their text on
            raise SourceError("daily limit reached" if "limit" in str(msg).lower() else "the provider returned an error")
    with open(path, "w") as f:
        json.dump(data, f)
    return data


def _num(x):
    try:
        v = float(x)
    except (TypeError, ValueError):
        return None
    return v if v == v else None


def _frame(rows: dict[str, dict]) -> pd.DataFrame:
    df = pd.DataFrame.from_dict(rows, orient="index").reindex(columns=CHECK_FIELDS).astype(float)
    df["capex"] = df["capex"].abs()
    df = df[df["revenue"].notna()].sort_index()
    if df.empty:
        raise SourceError("no annual figures for this ticker")
    return df


# --------------------------------------------------------------------- Alpha Vantage
def fetch_alphavantage(ticker: str, key: str) -> pd.DataFrame:
    url = "https://www.alphavantage.co/query"
    rows: dict[str, dict] = {}
    for fn, fields in (("INCOME_STATEMENT", {"revenue": "totalRevenue", "operating_income": "operatingIncome",
                                             "net_income": "netIncome",
                                             "d_and_a": "depreciationAndAmortization"}),
                       ("CASH_FLOW", {"capex": "capitalExpenditures"}),
                       ("BALANCE_SHEET", {"cash": "cashAndShortTermInvestments"})):
        if fn != "INCOME_STATEMENT":
            time.sleep(1.2)                 # free keys allow about one request a second
        data = _get(url, {"function": fn, "symbol": ticker, "apikey": key})
        for rec in data.get("annualReports", []):
            y = fy_label(rec["fiscalDateEnding"])
            for ours, theirs in fields.items():
                rows.setdefault(y, {})[ours] = _num(rec.get(theirs))
            if fn == "BALANCE_SHEET":
                eq, sti = _num(rec.get("cashAndCashEquivalentsAtCarryingValue")), _num(rec.get("shortTermInvestments"))
                c = rows[y].get("cash")
                if sti and eq is not None and (c is None or c <= eq):       # their total left out investments
                    rows[y]["cash"] = eq + sti
                total = _num(rec.get("shortLongTermDebtTotal"))
                if total is None:
                    parts = [_num(rec.get(k)) for k in ("longTermDebtNoncurrent", "shortTermDebt")]
                    total = sum(v for v in parts if v is not None) if any(v is not None for v in parts) else None
                rows[y]["total_debt"] = total
    return _frame(rows)


# --------------------------------------------------------------------- Finnhub (as-reported XBRL)
FINNHUB_EXTRA = {"total_debt": ["LongTermDebt", "LongTermDebtNoncurrent", "DebtInstrumentCarryingAmount"],
                 "cash": ["CashCashEquivalentsAndShortTermInvestments", "CashAndCashEquivalentsAtCarryingValue"]}
SHORT_TERM_INVESTMENTS = ["ShortTermInvestments", "MarketableSecuritiesCurrent",
                          "AvailableForSaleSecuritiesDebtSecuritiesCurrent", "AvailableForSaleSecuritiesCurrent"]


def fetch_finnhub(ticker: str, key: str) -> pd.DataFrame:
    data = _get("https://finnhub.io/api/v1/stock/financials-reported",
                {"symbol": ticker, "freq": "annual"}, {"X-Finnhub-Token": key})
    tags = {f: FINNHUB_EXTRA.get(f, []) + SEC_TAGS.get(f, []) for f in CHECK_FIELDS}
    rows: dict[str, dict] = {}
    for filing in data.get("data", []):
        end = str(filing.get("endDate") or "")[:10]
        report = filing.get("report") or {}
        values = {}
        for part in ("ic", "bs", "cf"):
            for item in report.get(part) or []:
                concept = str(item.get("concept", "")).split("_", 1)[-1].split(":", 1)[-1]
                values.setdefault(concept, _num(item.get("value")))
        rec = {}
        for f in CHECK_FIELDS:
            rec[f] = next((values[t] for t in tags[f] if values.get(t) is not None), None)
        if values.get("CashCashEquivalentsAndShortTermInvestments") is None and rec["cash"] is not None:
            sti = next((values[t] for t in SHORT_TERM_INVESTMENTS if values.get(t) is not None), None)
            if sti is None:     # company-specific tags, e.g. nvda_MarketableSecuritiesAndEquitySecuritiesFVNI
                sti = next((v for c, v in values.items() if v is not None and "Noncurrent" not in c
                            and ("MarketableSecurities" in c or "ShortTermInvestments" in c)), None)
            rec["cash"] += sti or 0.0
        rows[fy_label(end) if end else f"FY{filing.get('year', '')}"] = rec
    return _frame(rows)


FETCHERS = {"alphavantage": fetch_alphavantage, "finnhub": fetch_finnhub}


def fetch_all(ticker: str) -> tuple[dict[str, pd.DataFrame], dict[str, str]]:
    """Returns ({source name: figures}, {source name: why it was not used})."""
    have, found, missing = keys(), {}, {}
    if hosted():
        return found, missing
    for k, fn in FETCHERS.items():
        if k not in have:
            missing[NAMES[k]] = "no API key"
            continue
        try:
            found[NAMES[k]] = fn(ticker, have[k])
        except (SourceError, ValueError, KeyError, TypeError) as e:
            missing[NAMES[k]] = str(e).replace(have[k], "[key]")
        except Exception as e:          # network errors: skip the source, keep the tool working
            missing[NAMES[k]] = f"unavailable ({type(e).__name__})"
    return found, missing

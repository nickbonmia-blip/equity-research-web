"""
Data layer: pulls annual financial statements and market data for a ticker
and normalizes them into one standard shape, whatever the source.

Sources
-------
- "yfinance" : Yahoo Finance through the yfinance package (statements + price)
- "edgar"    : SEC EDGAR XBRL "companyfacts" API (statements; price from yfinance
               or passed in manually). US filers only.
- "sample"   : deterministic synthetic data, for offline demos and tests.
- "auto"     : statements from EDGAR + market data from yfinance (falls back to
               yfinance alone if EDGAR isn't available).
"""
from __future__ import annotations

import hashlib
import os
import re
import threading
import time
from dataclasses import dataclass, replace
from datetime import date
from functools import lru_cache

import numpy as np
import pandas as pd

# Standard line items every source is mapped onto (raw currency units, not mm).
FIELDS = [
    "revenue", "gross_profit", "operating_income", "ebitda", "d_and_a",
    "net_income", "eps_diluted", "total_assets", "total_equity",
    "total_debt", "cash", "operating_cash_flow", "capex", "free_cash_flow",
]

FIELD_LABELS = {
    "revenue": "Revenue",
    "gross_profit": "Gross profit",
    "operating_income": "Operating income (EBIT)",
    "ebitda": "EBITDA",
    "d_and_a": "Depreciation & amortization",
    "net_income": "Net income",
    "eps_diluted": "Diluted EPS ($/share)",
    "total_assets": "Total assets",
    "total_equity": "Shareholders' equity",
    "total_debt": "Total debt",
    "cash": "Cash & short-term investments",
    "cash_equivalents": "Cash & cash equivalents",
    "short_term_investments": "Short-term investments",
    "operating_cash_flow": "Operating cash flow",
    "capex": "Capital expenditures",
    "free_cash_flow": "Free cash flow",
}

PER_SHARE_FIELDS = {"eps_diluted"}

# Extra line items used to fill the DCF template (not shown on the Financials sheet).
EXTRA_FIELDS = [
    "cost_of_revenue", "sga", "rnd", "tax_expense", "pretax_income",
    "receivables", "inventory", "prepaid_other", "payables", "accrued", "deferred_revenue",
    "interest_expense", "cash_equivalents", "debt_ex_leases", "current_debt",
]
ALL_FIELDS = FIELDS + EXTRA_FIELDS


class DataError(RuntimeError):
    """Raised when a source can't return usable data for a ticker."""


class Busy(DataError):
    """Yahoo is refusing requests for now. The ticker may be fine."""


CONTENT_SIC = {"4833", "4841", "7812", "7822", "7841"}      # TV, cable, film and streaming


@dataclass
class CompanyData:
    ticker: str
    name: str
    sector: str
    currency: str
    price: float                 # latest share price
    shares: float                # shares outstanding (units, not mm)
    financials: pd.DataFrame     # index: "FY2022".. ascending; columns: FIELDS
    source: str                  # human-readable source note
    is_sample: bool = False
    fy_end: str | None = None    # latest fiscal year end, ISO date
    beta: float | None = None    # levered beta (yfinance only)
    cik: str | None = None
    sic: str | None = None       # SEC industry code (4 digits)
    sic_desc: str | None = None
    options: dict | None = None  # options outstanding, strike, unvested RSUs (SEC)
    history: pd.DataFrame | None = None  # longer history used by the forecast rules
    eps_filed: dict | None = None  # SEC filing date of each EPS figure (for split adjustment)
    country: str | None = None     # headquarters country (Yahoo Finance)
    sec_financials: pd.DataFrame | None = None   # SEC figures before merging (for the Data Check sheet)
    alt_financials: pd.DataFrame | None = None   # Yahoo figures (second, independent source)
    extra_sources: dict | None = None            # {provider: figures} from eqr/sources.py
    source_status: dict | None = None            # {provider: why it was not used}
    reported_in: str = "USD"     # currency of the company's own statements; every figure here is in dollars
    fx: float = 1.0              # US dollars per unit of reported_in, already applied
    price_date: str | None = None                # set when the price is an older, saved one

    def latest(self) -> pd.Series:
        return self.financials.iloc[-1]

    @property
    def market_cap(self) -> float:
        return self.price * self.shares

    @property
    def net_debt(self) -> float:
        l = self.latest()
        return _nz(l["total_debt"]) - _nz(l["cash"])

    @property
    def enterprise_value(self) -> float:
        return self.market_cap + self.net_debt


def fy_label(end) -> str:
    """'FY2025' for a year ending 2025-12-28 or 2026-01-03: 52/53-week years can spill into January."""
    return f"FY{(pd.Timestamp(end) - pd.Timedelta(days=7)).year}"


def _nz(x) -> float:
    return 0.0 if x is None or pd.isna(x) else float(x)


def _finish(df: pd.DataFrame, max_years: int) -> pd.DataFrame:
    """Shared clean-up: sign conventions, derived fields, trimming."""
    df = df.reindex(columns=ALL_FIELDS).astype(float)
    df = df[df["revenue"].notna()]
    df = df[~df.index.duplicated(keep="last")].sort_index()
    df["capex"] = df["capex"].abs()                      # store capex as a positive outflow
    df["cash_equivalents"] = df["cash_equivalents"].fillna(df["cash"])
    df["cash_equivalents"] = np.fmin(df["cash_equivalents"], df["cash"])
    # One definition for every company and peer (Yahoo's own EBITDA/FCF can include other items):
    # EBITDA = operating income + D&A; FCF = operating cash flow - capex.
    both = df["operating_income"].notna() & df["d_and_a"].notna()
    df.loc[both, "ebitda"] = df["operating_income"] + df["d_and_a"]
    ok = df["operating_cash_flow"].notna() & df["capex"].notna()
    df.loc[ok, "free_cash_flow"] = df["operating_cash_flow"] - df["capex"]
    cor_missing = df["cost_of_revenue"].isna()
    df.loc[cor_missing, "cost_of_revenue"] = df["revenue"] - df["gross_profit"]
    return df.tail(max_years)


# --------------------------------------------------------------------------
# yfinance
# --------------------------------------------------------------------------
YF_MAP = {
    "revenue": ["Total Revenue", "Operating Revenue"],
    "gross_profit": ["Gross Profit"],
    "operating_income": ["Operating Income", "EBIT"],
    "ebitda": ["EBITDA", "Normalized EBITDA"],
    "d_and_a": ["Reconciled Depreciation", "Depreciation And Amortization",
                "Depreciation Amortization Depletion"],
    "net_income": ["Net Income", "Net Income Common Stockholders"],
    "eps_diluted": ["Diluted EPS"],
    "total_assets": ["Total Assets"],
    "total_equity": ["Stockholders Equity", "Common Stock Equity"],
    "total_debt": ["Total Debt"],
    "debt_ex_leases": ["Long Term Debt"],
    "current_debt": ["Current Debt"],
    "cash": ["Cash Cash Equivalents And Short Term Investments", "Cash And Cash Equivalents"],
    "cash_equivalents": ["Cash And Cash Equivalents"],
    "operating_cash_flow": ["Operating Cash Flow"],
    "capex": ["Capital Expenditure"],
    "free_cash_flow": ["Free Cash Flow"],
    "cost_of_revenue": ["Cost Of Revenue", "Reconciled Cost Of Revenue"],
    "sga": ["Selling General And Administration"],
    "rnd": ["Research And Development"],
    "tax_expense": ["Tax Provision"],
    "pretax_income": ["Pretax Income"],
    "receivables": ["Accounts Receivable", "Receivables"],
    "inventory": ["Inventory"],
    "prepaid_other": ["Prepaid Assets", "Other Current Assets"],
    "payables": ["Accounts Payable", "Payables"],
    "accrued": ["Current Accrued Expenses", "Payables And Accrued Expenses"],
    "deferred_revenue": ["Current Deferred Revenue", "Current Deferred Liabilities"],
    "interest_expense": ["Interest Expense", "Interest Expense Non Operating"],
}


def fetch_yfinance(ticker: str, max_years: int = 4) -> CompanyData:
    try:
        import yfinance as yf
    except ImportError as e:
        raise DataError("yfinance is not installed (pip install yfinance)") from e

    t = yf.Ticker(ticker)
    try:
        inc, bal, cf = t.income_stmt, t.balance_sheet, t.cashflow
    except Exception as e:  # network / rate-limit / parsing errors
        raise DataError(f"yfinance could not load statements for {ticker} ({type(e).__name__})") from e
    if inc is None or inc.empty:
        try:                                    # yfinance hides a refusal here, but not for the price
            t.fast_info["lastPrice"]
        except Exception as e:
            if type(e).__name__ == "YFRateLimitError":
                raise Busy("Yahoo Finance is limiting requests right now. Try again in a few minutes.") from e
        raise DataError(f"yfinance returned no income statement for {ticker}")

    combined = pd.concat([inc, bal, cf])
    combined = combined[~combined.index.duplicated(keep="first")]
    cols = sorted(inc.columns)
    rows = {}
    for col in cols:
        rec = {}
        for field, aliases in YF_MAP.items():
            for a in aliases:
                if a in combined.index and col in combined.columns and pd.notna(combined.at[a, col]):
                    rec[field] = combined.at[a, col]
                    break
        rows[fy_label(col)] = rec
    fin = _finish(pd.DataFrame.from_dict(rows, orient="index"), max_years)
    if fin.empty:
        raise DataError(f"No annual revenue data from yfinance for {ticker}")

    info = {}
    try:
        info = t.info or {}
    except Exception:
        pass
    price = info.get("currentPrice") or info.get("regularMarketPrice")
    shares = info.get("sharesOutstanding")
    implied = info.get("impliedSharesOutstanding")
    if implied and (not shares or implied > shares):
        shares = implied           # all share classes (sharesOutstanding can be class A only)
    try:
        fi = t.fast_info
        price = price or fi.get("lastPrice") or fi.get("last_price")
        shares = shares or fi.get("shares")
    except Exception:
        pass
    if not price:
        raise DataError(f"No share price available from yfinance for {ticker}")
    if not shares:
        l = fin.iloc[-1]
        if l["eps_diluted"] and pd.notna(l["eps_diluted"]):
            shares = l["net_income"] / l["eps_diluted"]
        else:
            raise DataError(f"No share count available for {ticker}")

    quoted = info.get("currency") or _quote_currency(t)
    reported = info.get("financialCurrency") or _statement_currency(t) or quoted
    fx = to_usd(reported)
    fin = fin * fx

    return CompanyData(
        ticker=ticker.upper(),
        name=info.get("longName") or info.get("shortName") or ticker.upper(),
        sector=info.get("sector") or "n/a",
        currency="USD", reported_in=reported, fx=fx,
        price=float(price) * to_usd(quoted),
        shares=float(shares),
        financials=fin,
        source=f"Yahoo Finance via yfinance, pulled {date.today().isoformat()}",
        fy_end=pd.Timestamp(cols[-1]).date().isoformat(),
        beta=float(info["beta"]) if info.get("beta") else price_beta(ticker),
        country=info.get("country"),
    )


def _quote_currency(t) -> str:
    try:
        return t.fast_info["currency"] or "USD"
    except Exception:
        return "USD"


def _statement_currency(t) -> str | None:
    """From the statements themselves: Yahoo's company profile is blocked for many cloud servers."""
    try:
        r = t._data.get("https://query2.finance.yahoo.com/ws/fundamentals-timeseries/v1/finance/timeseries/"
                        f"{t.ticker}?symbol={t.ticker}&type=annualNetIncome&period1=1483142400"
                        f"&period2={int(time.time())}").json()
        return r["timeseries"]["result"][0]["annualNetIncome"][-1]["currencyCode"]
    except Exception:
        return None


def to_usd(currency: str) -> float:
    """US dollars per unit at today's rate. Some exchanges quote prices in hundredths (GBp = pence)."""
    if currency == "USD":
        return 1.0
    minor = {"GBp": "GBP", "GBX": "GBP", "ZAc": "ZAR", "ILA": "ILS"}
    if currency in minor:
        return to_usd(minor[currency]) / 100
    try:
        import yfinance as yf
        return 1 / float(yf.Ticker(f"{currency}=X").fast_info["lastPrice"])
    except Exception as e:
        raise DataError(f"No exchange rate from {currency} to US dollars right now. Try again later.") from e


_MARKET: dict = {}


def price_beta(ticker: str) -> float | None:
    """Beta from 5 years of monthly returns against the S&P 500 (Yahoo's own method). Used when
    Yahoo's company profile, which carries its beta, is blocked (it is for many cloud servers)."""
    try:
        import yfinance as yf
        if "spx" not in _MARKET:
            _MARKET["spx"] = yf.Ticker("^GSPC").history(period="5y", interval="1mo")["Close"]
        stock = yf.Ticker(ticker).history(period="5y", interval="1mo")["Close"]
        r = pd.concat([stock, _MARKET["spx"]], axis=1, join="inner").pct_change().dropna()
        if len(r) < 24:
            return None
        return float(r.iloc[:, 0].cov(r.iloc[:, 1]) / r.iloc[:, 1].var())
    except Exception:
        return None


def live_price(ticker: str) -> float:
    """Today's price in dollars, for a company whose statements are already loaded."""
    import yfinance as yf
    fi = yf.Ticker(ticker).fast_info
    return float(fi["lastPrice"]) * to_usd(fi["currency"] or "USD")


def yf_price(ticker: str) -> float | None:
    """Best-effort latest price from yfinance (used to pair with EDGAR statements)."""
    try:
        import yfinance as yf
        fi = yf.Ticker(ticker).fast_info
        return float(fi.get("lastPrice") or fi.get("last_price"))
    except Exception:
        return None


# --------------------------------------------------------------------------
# SEC EDGAR (XBRL companyfacts)
# --------------------------------------------------------------------------
SEC_TAGS = {
    "revenue": ["RevenueFromContractWithCustomerExcludingAssessedTax", "Revenues",
                "SalesRevenueNet", "RevenueFromContractWithCustomerIncludingAssessedTax"],
    "gross_profit": ["GrossProfit"],
    "operating_income": ["OperatingIncomeLoss"],
    "d_and_a": ["DepreciationDepletionAndAmortization", "DepreciationAndAmortization",
                "DepreciationAmortizationAndOther",
                "DepreciationAmortizationAndAccretionNet"],
    "net_income": ["NetIncomeLoss", "ProfitLoss"],
    "eps_diluted": ["EarningsPerShareDiluted"],
    "total_assets": ["Assets"],
    "total_equity": ["StockholdersEquity",
                     "StockholdersEquityIncludingPortionAttributableToNoncontrollingInterest"],
    "cash": ["CashAndCashEquivalentsAtCarryingValue",
             "CashCashEquivalentsRestrictedCashAndRestrictedCashEquivalents"],
    "operating_cash_flow": ["NetCashProvidedByUsedInOperatingActivities"],
    "cash_equivalents": ["CashAndCashEquivalentsAtCarryingValue"],
    "capex": ["PaymentsToAcquirePropertyPlantAndEquipment", "PaymentsToAcquireProductiveAssets",
              "PaymentsToAcquirePropertyPlantAndEquipmentAndIntangibleAssets"],
    "cost_of_revenue": ["CostOfRevenue", "CostOfGoodsAndServicesSold", "CostOfGoodsSold"],
    "sga": ["SellingGeneralAndAdministrativeExpense"],
    "rnd": ["ResearchAndDevelopmentExpense",
            "ResearchAndDevelopmentExpenseExcludingAcquiredInProcessCost"],
    "tax_expense": ["IncomeTaxExpenseBenefit"],
    "pretax_income": ["IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest",
                      "IncomeLossFromContinuingOperationsBeforeIncomeTaxesMinorityInterestAndIncomeLossFromEquityMethodInvestments"],
    "receivables": ["AccountsReceivableNetCurrent"],
    "inventory": ["InventoryNet"],
    "prepaid_other": ["PrepaidExpenseAndOtherAssetsCurrent", "PrepaidExpenseCurrent", "OtherAssetsCurrent"],
    "payables": ["AccountsPayableCurrent"],
    "accrued": ["AccruedLiabilitiesCurrent", "EmployeeRelatedLiabilitiesCurrent"],
    "deferred_revenue": ["ContractWithCustomerLiabilityCurrent", "DeferredRevenueCurrent"],
    "interest_expense": ["InterestExpense", "InterestExpenseNonoperating", "InterestExpenseDebt",
                         "InterestAndDebtExpense"],
}
OPTION_TAGS = {
    "options_outstanding": ("ShareBasedCompensationArrangementByShareBasedPaymentAwardOptionsOutstandingNumber", "shares"),
    "options_strike": ("ShareBasedCompensationArrangementByShareBasedPaymentAwardOptionsOutstandingWeightedAverageExercisePrice", "USD/shares"),
    "rsus_unvested": ("ShareBasedCompensationArrangementByShareBasedPaymentAwardEquityInstrumentsOtherThanOptionsNonvestedNumber", "shares"),
}
INSTANT_FIELDS = {"total_assets", "total_equity", "cash", "cash_equivalents", "receivables", "inventory",
                  "prepaid_other", "payables", "accrued", "deferred_revenue"}
ANNUAL_FORMS = {"10-K", "10-K/A", "20-F", "40-F"}


_SEC_LOCK, _SEC_TURN = threading.Lock(), {"next": 0.0}
_TICKERS_LOCK = threading.Lock()


def sec_wait():
    """Call before every SEC request: spaces them across all threads, under the SEC's limit of 10 a second."""
    with _SEC_LOCK:
        time.sleep(max(0.0, _SEC_TURN["next"] - time.monotonic()))
        _SEC_TURN["next"] = time.monotonic() + 0.125


def _sec_get(url: str, user_agent: str):
    import requests
    sec_wait()
    r = requests.get(url, headers={"User-Agent": user_agent}, timeout=30)
    if r.status_code != 200:
        raise DataError(f"SEC request failed ({r.status_code}): {url}")
    return r.json()


def _annual_values(facts: dict, tag: str, instant: bool, filed_out: dict | None = None) -> dict[str, float]:
    """{period_end: value} from 10-K filings, keeping the latest-filed figure.
    filed_out (optional) receives {period_end: filing date}, used to adjust for later stock splits."""
    node = facts.get("facts", {}).get("us-gaap", {}).get(tag)
    if not node:
        return {}
    units = node["units"].get("USD") or node["units"].get("USD/shares") or []
    best: dict[str, dict] = {}
    for e in units:
        if e.get("form") not in ANNUAL_FORMS:
            continue
        if not instant:
            if "start" not in e:
                continue
            days = (date.fromisoformat(e["end"]) - date.fromisoformat(e["start"])).days
            if not 350 <= days <= 380:
                continue
        if e["end"] not in best or e["filed"] > best[e["end"]]["filed"]:
            best[e["end"]] = e
    if filed_out is not None:
        filed_out.update({k: v["filed"] for k, v in best.items()})
    return {k: float(v["val"]) for k, v in best.items()}


def _latest_instant(facts: dict, tag: str, unit: str) -> tuple[float, str, str] | None:
    """Most recent value of a balance-sheet-date fact from an annual report, with its filing date."""
    node = facts.get("facts", {}).get("us-gaap", {}).get(tag)
    if not node:
        return None
    pts = [e for e in node["units"].get(unit, []) if e.get("form") in ANNUAL_FORMS
           and "start" not in e]
    if not pts:
        return None
    pts.sort(key=lambda e: (e["end"], e["filed"]))
    return float(pts[-1]["val"]), pts[-1]["filed"], pts[-1]["end"]


def _latest_annual_shares(facts: dict, tag: str) -> tuple[float, str, str] | None:
    """Latest full-year weighted-average share count (value, filing date, period end)."""
    node = facts.get("facts", {}).get("us-gaap", {}).get(tag)
    if not node:
        return None
    pts = []
    for e in node["units"].get("shares", []):
        if e.get("form") in ANNUAL_FORMS and "start" in e:
            days = (date.fromisoformat(e["end"]) - date.fromisoformat(e["start"])).days
            if 350 <= days <= 380:
                pts.append(e)
    if not pts:
        return None
    pts.sort(key=lambda e: (e["end"], e["filed"]))
    return float(pts[-1]["val"]), pts[-1]["filed"], pts[-1]["end"]


@lru_cache(maxsize=1)
def _sec_tickers(user_agent: str, day: date) -> dict:
    """The SEC's ticker list, downloaded once a day: one company load looks it up for every peer."""
    return _sec_get("https://www.sec.gov/files/company_tickers.json", user_agent)


def sec_cik(ticker: str, user_agent: str) -> str:
    with _TICKERS_LOCK:         # peers load at the same time: the first one downloads the list, the rest reuse it
        tickers = _sec_tickers(user_agent, date.today())
    match = next((v for v in tickers.values() if v["ticker"].upper() == ticker.upper()), None)
    if not match:
        raise DataError(f"{ticker} not found in SEC ticker list (EDGAR covers SEC filers only)")
    return f"{int(match['cik_str']):010d}"


def sec_sic(cik: str, user_agent: str) -> tuple[str | None, str | None]:
    try:
        sub = _sec_get(f"https://data.sec.gov/submissions/CIK{cik}.json", user_agent)
        return (str(sub.get("sic") or "") or None), sub.get("sicDescription")
    except Exception:
        return None, None


def _merged(facts: dict, tags: list[str], instant: bool, filed_out: dict | None = None) -> dict[str, float]:
    """Companies switch tags over time; fill gaps from lower-priority tags."""
    out: dict[str, float] = {}
    for tag in tags:
        filed: dict = {}
        for end, val in _annual_values(facts, tag, instant, filed).items():
            if end not in out:
                out[end] = val
                if filed_out is not None:
                    filed_out[end] = filed[end]
    return out


def pick_revenue(tags: dict[str, dict], costs: dict, op_income: dict, bank: dict,
                 yahoo: dict[str, float]) -> dict[str, float]:
    """{period_end: total revenue}. A company's revenue tags can disagree (one may cover only part
    of revenue, or count sales between its own units). Use the one that most often equals costs +
    operating income, else the one nearest Yahoo's figures, else the largest: one tag for every
    year it exists, so growth never compares two definitions."""
    def score(tag):
        exact = gap = size = 0
        for e in split:
            v = tags[tag].get(e, 0.0)
            total = costs[e] + op_income[e] if e in costs and e in op_income else None
            exact += bool(total) and abs(v / total - 1) < 0.005
            ref = yahoo.get(fy_label(e))
            gap += abs(v / ref - 1) if ref else 0
            size += v
        return exact, -gap, size

    years = {e: {t: v[e] for t, v in tags.items() if e in v} for e in set(bank).union(*tags.values())}
    split = [e for e, c in years.items() if c and max(c.values()) > 1.03 * min(c.values())]
    main = max(tags, key=score) if split else None
    out = {}
    for e, c in years.items():
        if "Revenues" not in c and bank.get(e, 0.0) > max(c.values(), default=0.0):
            out[e] = bank[e]                # banks and brokers: net interest + fee income
        else:
            out[e] = c[main] if main in c else max(c.values())
    return out


def fullest(tags) -> dict[str, float]:
    """{year end: the largest figure any of these tags has for it}"""
    out: dict[str, float] = {}
    for values in tags:
        for end, v in values.items():
            out[end] = max(v, out.get(end, v))
    return out


def use_yahoo_d_and_a(sec: pd.Series, yahoo: pd.Series, sic: str | None) -> pd.Series:
    """True for years where the SEC figure leaves out most of it (Cisco tags depreciation of property only).
    Not for film and TV companies: Yahoo adds the cost of their shows, which is spent again every year."""
    return yahoo.notna() & (sec.isna() | (yahoo > 1.3 * sec)) & (sic not in CONTENT_SIC)


def split_factor(splits: pd.Series | None, filed: str | None) -> float:
    """How many of today's shares one share was worth on the filing date: the product of
    all stock splits after that date (e.g. NVIDIA's 10-for-1 in June 2024 -> 10)."""
    if splits is None or len(splits) == 0 or not filed:
        return 1.0
    when = pd.to_datetime(splits.index)
    when = when.tz_localize(None) if getattr(when, "tz", None) is not None else when
    after = splits.values[when > pd.Timestamp(filed)]
    return float(np.prod(after)) if len(after) else 1.0


def fetch_edgar(ticker: str, user_agent: str | None = None, price: float | None = None,
                max_years: int = 4, yahoo: CompanyData | None = None) -> CompanyData:
    """yahoo (optional) settles revenue tags that disagree and fills a missing share count."""
    ua = user_agent or os.environ.get("SEC_USER_AGENT")
    if not ua:
        raise DataError("SEC EDGAR needs a contact User-Agent. Set SEC_USER_AGENT="
                        "'Your Name your.email@ufl.edu' or pass --sec-user-agent.")
    cik = sec_cik(ticker, ua)
    facts = _sec_get(f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json", ua)

    eps_filed: dict = {}
    series = {f: _merged(facts, tags, f in INSTANT_FIELDS, eps_filed if f == "eps_diluted" else None)
              for f, tags in SEC_TAGS.items()}
    # some tag a rounded, property-only figure from a footnote beside the full cash-flow line (Salesforce)
    series["d_and_a"] = fullest(_annual_values(facts, t, False) for t in SEC_TAGS["d_and_a"])
    nii, fees = (_annual_values(facts, t, False) for t in ("InterestIncomeExpenseNet", "NoninterestIncome"))
    bank = {e: nii[e] + fees[e] for e in set(nii) & set(fees)}
    yahoo_rev = yahoo.financials["revenue"].dropna().to_dict() if yahoo else {}
    if any(abs(v / yahoo_rev[fy_label(e)] - 1) > 0.1 for e, v in bank.items() if yahoo_rev.get(fy_label(e))):
        bank = {}                   # e.g. Synchrony, which also pays its retail partners a share
    bank.update(_annual_values(facts, "RevenuesNetOfInterestExpense", False))
    rev_all = pick_revenue(
        {t: _annual_values(facts, t, False) for t in SEC_TAGS["revenue"]
         if "IncludingAssessedTax" not in t},     # gross of excise taxes (e.g. tobacco): fallback only
        _annual_values(facts, "CostsAndExpenses", False), series["operating_income"], bank,
        yahoo_rev)
    for e, v in _annual_values(facts, "RevenueFromContractWithCustomerIncludingAssessedTax", False).items():
        rev_all.setdefault(e, v)
    series["revenue"] = rev_all
    # Cash includes short-term investments (marketable securities), as analysts net them against debt
    sti = _merged(facts, ["MarketableSecuritiesCurrent", "ShortTermInvestments",
                          "AvailableForSaleSecuritiesDebtSecuritiesCurrent"], True)
    both = _merged(facts, ["CashCashEquivalentsAndShortTermInvestments"], True)
    series["cash"] = {e: max(both.get(e, 0.0), series["cash"].get(e, 0.0) + sti.get(e, 0.0))
                      for e in set(series["cash"]) | set(sti) | set(both)}

    # Debt: total long-term debt (incl. current portion) + short-term borrowings. Companies use
    # different tags (e.g. Chevron: LongTermDebtAndCapitalLeaseObligations), so try several.
    ltd = _merged(facts, ["LongTermDebt", "DebtLongtermAndShorttermCombinedAmount"], True)
    ltd_nc = _merged(facts, ["LongTermDebtNoncurrent", "LongTermDebtAndCapitalLeaseObligations",
                             "LongTermDebtAndFinanceLeaseObligationsNoncurrent"], True)
    ltd_c = _merged(facts, ["LongTermDebtCurrent", "LongTermDebtAndCapitalLeaseObligationsCurrent"], True)
    st = _merged(facts, ["CommercialPaper", "ShortTermBorrowings", "OtherShortTermBorrowings"], True)
    debt_cur = _merged(facts, ["DebtCurrent"], True)       # = short-term borrowings + current LTD
    ends = set(ltd) | set(ltd_nc) | set(ltd_c) | set(st) | set(debt_cur)
    series["total_debt"] = {}
    for e in ends:
        current = debt_cur[e] if e in debt_cur else ltd_c.get(e, 0.0) + st.get(e, 0.0)
        if e in ltd_nc:
            # the balance-sheet lines (noncurrent + current debt) avoid double counting debt that is
            # reclassified between short- and long-term (e.g. Chevron)
            series["total_debt"][e] = ltd_nc[e] + current
        elif e in ltd:
            series["total_debt"][e] = ltd[e] + st.get(e, 0.0)
        else:
            series["total_debt"][e] = current

    year_ends = sorted(series["revenue"])[-max_years:]
    opt_raw = {k: _latest_instant(facts, tag, unit) for k, (tag, unit) in OPTION_TAGS.items()}
    # ignore figures the company stopped reporting (older than ~30 months before the latest year end)
    cutoff = (pd.Timestamp(sorted(series["revenue"])[-1]) - pd.DateOffset(months=30)).date().isoformat() \
        if series["revenue"] else "0000"
    stale = [k for k, v in opt_raw.items() if v and v[2] < cutoff]
    opt_raw = {k: (None if k in stale else v) for k, v in opt_raw.items()}
    if "options_outstanding" in stale or "options_strike" in stale:
        opt_raw["options_outstanding"] = opt_raw["options_strike"] = None
    options = {k: (v[0] if v else None) for k, v in opt_raw.items()}
    options["_filed"] = {k: v[1] for k, v in opt_raw.items() if v}
    options["_stale"] = stale
    dil_ = _latest_annual_shares(facts, "WeightedAverageNumberOfDilutedSharesOutstanding")
    bas_ = _latest_annual_shares(facts, "WeightedAverageNumberOfSharesOutstandingBasic")
    if dil_ and bas_ and dil_[2] == bas_[2] and dil_[2] >= cutoff:
        options["dilutive_shares"] = max(dil_[0] - bas_[0], 0.0)
        options["_filed"]["dilutive_shares"] = dil_[1]
    sic, sic_desc = sec_sic(cik, ua)
    if not year_ends:
        raise DataError(f"No annual revenue facts in EDGAR for {ticker}")
    rows = {fy_label(e): {f: series[f].get(e, np.nan) for f in series} for e in year_ends}
    fin = _finish(pd.DataFrame.from_dict(rows, orient="index"), max_years)

    dei = facts.get("facts", {}).get("dei", {}).get("EntityCommonStockSharesOutstanding")
    shares = None
    if dei:
        pts = sorted(dei["units"]["shares"], key=lambda e: (e["end"], e["filed"]))
        if pts and pts[-1]["end"] >= year_ends[-1]:     # some companies stopped tagging it years ago
            shares = float(pts[-1]["val"]) or None
    options["_cover_shares"] = shares
    price = price or yf_price(ticker)
    if not price:
        raise DataError("EDGAR has no market prices. Pass --price for this ticker.")
    basic = bas_ if bas_ and bas_[2] >= cutoff else None
    if not shares and basic:
        shares = basic[0]          # e.g. companies with several share classes (Reddit) tag no cover-page total
    if not shares and yahoo:
        shares = yahoo.shares
    if not shares:
        raise DataError(f"No share count in EDGAR for {ticker}")
    if basic:
        options["_basic_shares"] = basic[0]

    return CompanyData(
        ticker=ticker.upper(), name=facts.get("entityName", ticker.upper()), sector="n/a",
        currency="USD", price=float(price), shares=shares, financials=fin,
        source=(f"SEC EDGAR XBRL companyfacts (CIK {cik}), 10-K filings, pulled "
                f"{date.today().isoformat()}: https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"),
        fy_end=year_ends[-1], cik=cik, sic=sic, sic_desc=sic_desc, options=options,
        eps_filed={fy_label(e): eps_filed.get(e) for e in year_ends},
    )


def adjust_for_splits(cd: CompanyData, splits) -> list[str]:
    """SEC keeps per-share figures and share counts as originally filed. Restate them on
    today's share basis (EPS / factor, share counts x factor, strike / factor)."""
    notes = []
    for fy, filed in (cd.eps_filed or {}).items():
        f = split_factor(splits, filed)
        if f != 1.0 and fy in cd.financials.index and pd.notna(cd.financials.at[fy, "eps_diluted"]):
            cd.financials.at[fy, "eps_diluted"] /= f
            notes.append(f"{fy} EPS / {f:g}")
    filed = (cd.options or {}).get("_filed", {})
    for k in ("options_outstanding", "options_strike", "rsus_unvested", "dilutive_shares"):
        f = split_factor(splits, filed.get(k))
        if f != 1.0 and cd.options.get(k):
            cd.options[k] = cd.options[k] / f if k == "options_strike" else cd.options[k] * f
            notes.append(f"{k} x{f:g}" if k != "options_strike" else f"strike / {f:g}")
    return notes


# --------------------------------------------------------------------------
# Synthetic sample data (offline demos / tests)
# --------------------------------------------------------------------------
def sample_company(ticker: str, years: int = 4, last_fy: int = 2025) -> CompanyData:
    seed = int(hashlib.md5(ticker.upper().encode()).hexdigest()[:8], 16)
    rng = np.random.default_rng(seed)
    rev = rng.uniform(5e9, 80e9)
    gm, om_share, da_pct = rng.uniform(0.35, 0.70), rng.uniform(0.30, 0.55), rng.uniform(0.03, 0.07)
    tax, equity_x, de = rng.uniform(0.15, 0.24), rng.uniform(0.4, 1.2), rng.uniform(0.2, 1.3)
    shares = rng.uniform(2e8, 3e9)
    rd_share, ar, inv, ap = rng.uniform(0.1, 0.4), rng.uniform(0.08, 0.15), rng.uniform(0.0, 0.1), rng.uniform(0.04, 0.08)
    beta = float(rng.uniform(0.7, 1.4))
    rows = {}
    for i in range(years):
        if i:
            rev *= 1 + rng.uniform(0.02, 0.18)
        g = gm + rng.normal(0, 0.01)
        op = rev * g * om_share * (1 + rng.normal(0, 0.05))
        da = rev * da_pct
        ni = op * (1 - tax) * 0.95
        eq = rev * equity_x * (1 + 0.05 * i)
        debt, cash = eq * de, rev * rng.uniform(0.05, 0.25)
        ocf = ni + da + rev * rng.normal(0.01, 0.01)
        capex = rev * rng.uniform(0.03, 0.08)
        opex = rev * g - op
        rnd = opex * rd_share
        pretax = op * 0.95
        rows[f"FY{last_fy - years + 1 + i}"] = dict(
            revenue=rev, gross_profit=rev * g, operating_income=op, ebitda=op + da, d_and_a=da,
            net_income=ni, eps_diluted=ni / shares, total_assets=eq + debt + rev * 0.3,
            total_equity=eq, total_debt=debt, cash=cash, operating_cash_flow=ocf,
            capex=capex, free_cash_flow=ocf - capex,
            cost_of_revenue=rev * (1 - g), sga=opex * 0.92 - rnd, rnd=rnd,
            tax_expense=pretax * tax, pretax_income=pretax,
            receivables=rev * ar, inventory=rev * inv, prepaid_other=rev * 0.03,
            payables=rev * ap, accrued=rev * 0.05, deferred_revenue=rev * 0.04,
            interest_expense=debt * 0.045)
    fin = _finish(pd.DataFrame.from_dict(rows, orient="index"), years)
    price = fin.iloc[-1]["eps_diluted"] * rng.uniform(14, 32)
    return CompanyData(
        ticker=ticker.upper(), name=f"{ticker.upper()} Sample Corp", sector="Sample",
        currency="USD", price=float(price), shares=float(shares), financials=fin,
        source="SAMPLE DATA (synthetic, for demo/testing only; not real financials)",
        is_sample=True, fy_end=f"{last_fy}-12-31", beta=beta, cik=f"{seed % 10**10:010d}",
        sic="7374", sic_desc="Services-Computer Processing & Data Preparation",
        options={"options_outstanding": shares * 0.01, "options_strike": price * 0.7,
                 "rsus_unvested": shares * 0.004})


# --------------------------------------------------------------------------
def fetch_auto(ticker: str, max_years: int, sec_user_agent: str | None = None,
               price: float | None = None) -> CompanyData:
    """Statements from SEC EDGAR (longer history) with Yahoo Finance for market data
    (price, shares, beta, name) and for any line items EDGAR leaves blank.
    Falls back to Yahoo alone if EDGAR is unavailable (no User-Agent, non-US/IFRS filer)."""
    yf_cd, yf_err = None, None
    try:
        yf_cd = fetch_yfinance(ticker, max_years)
    except Busy:            # no price without Yahoo
        raise
    except DataError as e:
        yf_err = e
    ua = sec_user_agent or os.environ.get("SEC_USER_AGENT")
    sec_err = "no SEC User-Agent set"
    if yf_cd is not None and yf_cd.reported_in != "USD":     # SEC share counts there are often not per listed share
        ua, sec_err = None, f"the company reports in {yf_cd.reported_in}"
    if ua:
        try:
            ed = fetch_edgar(ticker, ua, price or (yf_cd.price if yf_cd else None), max_years, yf_cd)
            if yf_cd is None:
                return ed
            try:
                import yfinance as yf
                notes = adjust_for_splits(ed, yf.Ticker(ticker).splits)
            except Exception:
                notes = []
            if notes:
                ed.source += " (split-adjusted: " + ", ".join(notes) + ")"
            sec_raw = ed.financials.copy()
            fin = ed.financials.combine_first(yf_cd.financials)
            # revenue: a few companies (Camden) tag only a small slice of it. The gap must be this wide
            # because Yahoo's own figure can be too high (Philip Morris: it includes excise taxes)
            yr = yf_cd.financials["revenue"].reindex(fin.index)
            lowr = yr.notna() & (fin["revenue"] < 0.25 * yr)
            if lowr.any():
                fin.loc[lowr, "revenue"] = yr[lowr]
                ed.source += " (revenue from Yahoo for " + ", ".join(fin.index[lowr]) + ": SEC tags incomplete)"
            # cash: SEC tags miss company-specific investment lines; take the larger measure
            yc = yf_cd.financials["cash"].reindex(fin.index)
            fin["cash"] = np.fmax(fin["cash"], yc)
            # capex: some companies split capital spending over company-specific tags (NextEra: FPL vs
            # NEER). If Yahoo's figure is much larger, a tag was missed -> use Yahoo's and re-derive FCF
            yx = yf_cd.financials["capex"].abs().reindex(fin.index)
            lowx = yx.notna() & (fin["capex"].isna() | (yx > 1.3 * fin["capex"]))
            if lowx.any():
                fin.loc[lowx, "capex"] = yx[lowx]
                ed.source += " (capex from Yahoo for " + ", ".join(fin.index[lowx]) + ": SEC tags incomplete)"
            ya = yf_cd.financials["d_and_a"].reindex(fin.index)
            lowa = use_yahoo_d_and_a(ed.financials["d_and_a"].reindex(fin.index), ya, ed.sic)
            if lowa.any():
                fin.loc[lowa, "d_and_a"] = ya[lowa]
                ed.source += " (depreciation and amortization from Yahoo for " + ", ".join(fin.index[lowa]) + \
                             ": SEC tags incomplete)"
            # debt: cross-check with Yahoo's debt excluding leases (long-term + current debt);
            # if the SEC figure is far lower, a tag was missed -> use Yahoo's
            yd = (yf_cd.financials["debt_ex_leases"].fillna(0) + yf_cd.financials["current_debt"].fillna(0))
            yd = yd.where(yd > 0).reindex(fin.index)
            low = yd.notna() & (fin["total_debt"].isna() | (fin["total_debt"] < 0.7 * yd))
            if low.any():
                fin.loc[low, "total_debt"] = yd[low]
                ed.source += " (total debt from Yahoo for " + ", ".join(fin.index[low]) + \
                             ": SEC tags incomplete)"
            fin = fin.reindex(columns=ALL_FIELDS).sort_index().tail(max_years)
            fin = _finish(fin, max_years)       # re-derive FCF/EBITDA after filling gaps
            shares_ = yf_cd.shares
            sec_basic = (ed.options or {}).get("_basic_shares")
            cover = (ed.options or {}).get("_cover_shares")
            # the 10-K/10-Q cover count is newer than the yearly average (reverse splits, buybacks)
            confirmed = cover and abs(shares_ / cover - 1) < 0.15
            if sec_basic and shares_ < 0.85 * sec_basic and not confirmed:
                shares_ = sec_basic
                ed.source += " (share count: SEC basic weighted-average shares, all classes)"
            name = yf_cd.name
            if name == ticker.upper():          # Yahoo profile blocked: tidy SEC's "COSTCO WHOLESALE CORP /NEW"
                name = re.sub(r"\s*/[A-Z]{2,4}/?$", "", ed.name).strip()
                name = name.title() if name.isupper() else name
            return replace(ed, name=name, sector=yf_cd.sector, price=yf_cd.price,
                           sec_financials=sec_raw, alt_financials=yf_cd.financials.copy(),
                           shares=shares_, beta=yf_cd.beta, currency=yf_cd.currency,
                           country=yf_cd.country,
                           financials=fin,
                           fy_end=yf_cd.fy_end if fin.index[-1] > ed.financials.index[-1] else ed.fy_end,
                           source=ed.source + "; price, shares, beta and gaps: Yahoo Finance")
        except DataError as e:
            sec_err = str(e)
    if yf_cd is not None:
        yf_cd.source += f" (SEC EDGAR not used: {sec_err})"
        return yf_cd
    raise DataError(f"{ticker}: yfinance failed ({yf_err}); EDGAR failed ({sec_err})")


def load_company(ticker: str, source: str = "auto", *, years: int = 4,
                 sec_user_agent: str | None = None, price: float | None = None,
                 start_year: int | None = None) -> CompanyData:
    """years = max fiscal years to keep; start_year (e.g. 2021) keeps every fiscal
    year from start_year onward and overrides years."""
    source = source.lower()
    ticker = re.sub(r"\.([AB])$", r"-\1", ticker.upper())     # BRK.B: SEC and Yahoo both write BRK-B
    n = max(years, date.today().year - start_year + 2) if start_year else years
    n += 2          # two extra years so the outlier rule can look 5 years back
    if source == "sample":
        cd = sample_company(ticker, n)
    elif source == "yfinance":
        cd = fetch_yfinance(ticker, n)
    elif source == "edgar":
        cd = fetch_edgar(ticker, sec_user_agent, price, n)
    elif source == "auto":
        cd = fetch_auto(ticker, n, sec_user_agent, price)
    else:
        raise ValueError(f"Unknown source '{source}'")
    cd.history = cd.financials.copy()
    if start_year:
        keep = [y for y in cd.financials.index if int(str(y).replace("FY", "")) >= start_year]
        cd.financials = cd.financials.loc[keep]
    else:
        cd.financials = cd.financials.tail(years)
    return cd


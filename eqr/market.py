"""
Market-based DCF inputs:
  * risk-free rate   10-yr Treasury: Yahoo ^TNX -> US Treasury yield CSV -> default
  * exit multiple    median current EV/EBITDA of the peers used in the WACC
  * peer betas       Blume-adjusted, cleaned; at least 3 valid peers, topped up with
                     same-SIC SEC filers closest in revenue
"""
from __future__ import annotations

import io
import os
import re
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import date

import numpy as np
import pandas as pd

from .data import CompanyData, DataError, sec_wait

DEFAULT_RF = 0.045
DAMODARAN_ERP = 0.042          # implied ERP, Oct 1 2026 (update monthly)
DAMODARAN_ERP_NOTE = "Damodaran implied ERP, Oct 1, 2026 (trailing 12m, adjusted payout); update monthly"
BETA_MIN, BETA_MAX = 0.1, 2.5   # 0.1: oil majors etc. genuinely have very low betas
MIN_PEERS = 3
LOADS_AT_ONCE = 4               # companies loaded at the same time


# --------------------------------------------------------------------------- risk-free
def risk_free_rate() -> tuple[float, str]:
    try:
        import yfinance as yf
        h = yf.Ticker("^TNX").history(period="10d")["Close"].dropna()
        v = float(h.iloc[-1])
        v = v / 10 if v > 20 else v               # old CBOE quoting was yield x 10
        if 0.5 < v < 15:
            return v / 100, f"10-yr Treasury yield (Yahoo ^TNX), {h.index[-1].date()}"
    except Exception:
        pass
    try:
        import requests
        y = date.today().year
        url = ("https://home.treasury.gov/resource-center/data-chart-center/interest-rates/"
               f"daily-treasury-rates.csv/{y}/all?type=daily_treasury_yield_curve"
               f"&field_tdr_date_value={y}&page&_format=csv")
        df = pd.read_csv(io.StringIO(requests.get(url, timeout=20).text))
        v = float(df["10 Yr"].dropna().iloc[0])
        return v / 100, f"10-yr Treasury yield (US Treasury), {df['Date'].iloc[0]}"
    except Exception:
        pass
    return DEFAULT_RF, "default 4.5% (live yield unavailable): update to today's 10-yr Treasury"


# --------------------------------------------------------------------------- exit multiple
@dataclass
class ExitMultiple:
    value: float
    source: str
    peer_multiples: dict = field(default_factory=dict)


def ev_ebitda(c: CompanyData) -> float | None:
    e = c.latest()["ebitda"]
    return float(c.enterprise_value / e) if pd.notna(e) and e > 0 else None


def exit_multiple(target: CompanyData, peers: list[CompanyData], override: float | None = None
                  ) -> ExitMultiple:
    """Median current EV/EBITDA of the peers used in the WACC."""
    mults = {p.ticker: m for p in peers if (m := ev_ebitda(p)) is not None}
    if override:
        return ExitMultiple(override, "user input", mults)
    if mults:
        v = float(np.median(list(mults.values())))
        return ExitMultiple(v, f"median EV/EBITDA of the {len(mults)} WACC peers ("
                            + ", ".join(f"{t} {m:.1f}x" for t, m in mults.items()) + ")", mults)
    own = ev_ebitda(target)
    if own:
        return ExitMultiple(own, f"{target.ticker}'s own current EV/EBITDA (no peer had positive EBITDA)")
    return ExitMultiple(12.0, "fallback 12x (no positive EBITDA for the company or its peers)")


# --------------------------------------------------------------------------- peers
def blume(beta: float) -> float:
    return 2 / 3 * beta + 1 / 3


@dataclass
class PeerCheck:
    company: CompanyData
    origin: str                      # "user" or "auto"
    raw_beta: float | None
    adj_beta: float | None
    de: float | None
    used: bool
    reason: str
    found_by: str = ""               # how an automatic peer was found


US_COUNTRIES = {"United States", "United States of America", "USA", "US"}


def check_peer(c: CompanyData, origin: str) -> PeerCheck:
    l = c.latest()
    eq = l["total_equity"]
    de = (float(l["total_debt"]) if pd.notna(l["total_debt"]) else 0.0) / c.market_cap \
        if c.market_cap else None
    b = c.beta
    if c.country and c.country not in US_COUNTRIES:
        return PeerCheck(c, origin, b, blume(b) if b else None, de, False,
                         f"headquartered in {c.country}: US peers only")
    if b is None or pd.isna(b):
        return PeerCheck(c, origin, None, None, de, False, "no beta available")
    if not BETA_MIN <= b <= BETA_MAX:
        return PeerCheck(c, origin, b, blume(b), de, False, f"beta {b:.2f} outside {BETA_MIN}-{BETA_MAX}")
    if de is None:
        return PeerCheck(c, origin, b, blume(b), de, False, "no market cap")
    return PeerCheck(c, origin, b, blume(b), de, True, "used")


def _sic_ciks(sic: str, ua: str, pages: int = 4) -> set[int]:
    import requests
    ciks: set[int] = set()
    for i in range(pages):
        url = ("https://www.sec.gov/cgi-bin/browse-edgar?action=getcompany"
               f"&SIC={sic}&type=10-K&dateb=&owner=include&count=100&start={100 * i}")
        sec_wait()
        r = requests.get(url, headers={"User-Agent": ua}, timeout=30)
        if r.status_code != 200:
            break
        found = {int(x) for x in re.findall(r"CIK=(\d{10})", r.text)}
        if not found - ciks:
            break
        ciks |= found
    return ciks


def _latest_revenues(ua: str) -> pd.Series:
    """Latest full-year revenue for every SEC filer (cik -> USD), via XBRL frames."""
    import requests
    out: dict[int, float] = {}
    y = date.today().year - 1
    for tag in ["RevenueFromContractWithCustomerExcludingAssessedTax", "Revenues"]:
        for yr in (y, y - 1):
            sec_wait()
            r = requests.get(f"https://data.sec.gov/api/xbrl/frames/us-gaap/{tag}/USD/CY{yr}.json",
                             headers={"User-Agent": ua}, timeout=60)
            if r.status_code == 200:
                for d in r.json().get("data", []):
                    out.setdefault(int(d["cik"]), float(d["val"]))
    return pd.Series(out)


def auto_peer_candidates(target: CompanyData, ua: str, exclude: set[str], n: int = 12) -> list[str]:
    """Tickers in the target's SEC industry code, closest in revenue first."""
    import requests
    if not target.sic:
        return []
    ciks = _sic_ciks(target.sic, ua)
    sec_wait()
    tick = requests.get("https://www.sec.gov/files/company_tickers.json",
                        headers={"User-Agent": ua}, timeout=30).json()
    cik_to_ticker: dict[int, str] = {}
    for v in tick.values():
        cik_to_ticker.setdefault(int(v["cik_str"]), v["ticker"].upper())
    rev = _latest_revenues(ua)
    rows = []
    t_rev = float(target.latest()["revenue"])
    for c in ciks:
        t = cik_to_ticker.get(c)
        if not t or t in exclude or c not in rev.index or rev[c] <= 0:
            continue
        rows.append((abs(np.log(rev[c] / t_rev)), t))
    return [t for _, t in sorted(rows)[:n]]


def closest_in_size(ticker: str, weights: dict, exclude: set[str]) -> tuple[list[str], list[str]]:
    """Splits a {ticker: market weight} list into companies of comparable size, closest first, and
    the rest (under 1/50th or over 50 times the size). Keeps the order given if the target has no weight."""
    own, near, far = weights.get(ticker), [], []
    for i, (sym, w) in enumerate(weights.items()):
        if sym in exclude or "." in sym or not sym.isascii():   # skip foreign listings (e.g. 'BMW.DE')
            continue
        d = abs(np.log(w / own)) if own and w and w > 0 else None
        (far if d is not None and d > np.log(50) else near).append((i if d is None else d, i, sym))
    return [x[2] for x in sorted(near)], [x[2] for x in sorted(far)]


def yahoo_peer_candidates(ticker: str, exclude: set[str]) -> list[tuple[str, str]]:
    """(ticker, how it was found): companies in the same Yahoo Finance industry (e.g. 'Semiconductors'),
    closest in market cap first. If fewer than MIN_PEERS are of comparable size (Apple's industry is
    otherwise tiny companies), the wider sector follows, then the rest of the industry."""
    import yfinance as yf
    ticker, info = ticker.upper(), yf.Ticker(ticker).info or {}

    def group(kind, key):
        tc = kind(key).top_companies if key else None
        if tc is None or len(tc) == 0:
            return [], []
        tc = tc.reset_index() if "symbol" not in tc.columns else tc
        w = pd.to_numeric(tc["market weight"], errors="coerce").fillna(0)
        return closest_in_size(ticker, dict(zip(tc["symbol"].astype(str).str.upper(), w)), exclude)

    near, far = group(yf.Industry, info.get("industryKey"))
    out = {t: f"Yahoo industry: {info.get('industry')}" for t in near}
    if len(near) < MIN_PEERS:
        for t in group(yf.Sector, info.get("sectorKey"))[0]:
            out.setdefault(t, f"Yahoo sector: {info.get('sector')}")
    for t in far:
        out.setdefault(t, f"Yahoo industry: {info.get('industry')}")
    return list(out.items())


def select_peers(target: CompanyData, user_peers: list[CompanyData], loader, ua: str | None,
                 min_peers: int = MIN_PEERS, max_tries: int = 12, log=print,
                 auto: bool = True) -> list[PeerCheck]:
    """Checks the user's peers; if fewer than `min_peers` are valid, adds same-industry
    filers closest in size. `loader(ticker)` returns a CompanyData or raises; it is called from
    several threads, but candidates are judged in list order, as if loaded one by one."""
    checks = [check_peer(p, "user") for p in user_peers]
    valid = sum(c.used for c in checks)
    if valid >= min_peers or not auto:
        if not auto and valid < min_peers:
            log(f"  ! only {valid} valid peer(s) (automatic peer search is off): beta blends peers with the "
                f"company's own beta; see the Peer Selection sheet")
        return checks
    log(("Finding peers" if not user_peers else f"Only {valid} valid peer(s): adding peers") +
        " in the same industry, closest in size...")
    taken = {target.ticker, *[p.ticker for p in user_peers]}
    names = {target.name, *[p.name for p in user_peers]}

    def try_peers(cands: list[tuple[str, str]]):            # (ticker, how it was found)
        nonlocal valid
        pool = ThreadPoolExecutor(LOADS_AT_ONCE)
        try:
            for t, how, job in [(t, how, pool.submit(loader, t)) for t, how in cands]:
                if valid >= min_peers:
                    break
                try:
                    c = check_peer(job.result(), "auto")
                except Exception as e:
                    log(f"  skipped {t}: {e}")
                    continue
                if c.company.name in names:         # another share class, e.g. GOOG for GOOGL
                    continue
                names.add(c.company.name)
                c.found_by = how
                checks.append(c)
                valid += c.used
                log(f"  {t}: {c.reason}")
        finally:
            pool.shutdown(wait=False, cancel_futures=True)

    if target.is_sample:                       # offline demo: pick from the sample companies
        try_peers([(t, "sample") for t in ("BOLT", "CRUX", "DYNA", "EPIC", "FLUX") if t not in taken][:max_tries])
    else:
        cands: list[tuple[str, str]] = []
        # 1) Yahoo Finance industry (closest to how analysts group companies)
        try:
            cands += yahoo_peer_candidates(target.ticker, taken)
        except Exception as e:
            log(f"  Yahoo industry lookup failed ({e}); using SEC industry code only")
        try_peers(cands[:max_tries])
        # 2) SEC industry code, closest in revenue (backup)
        try:
            seen = {t for t, _ in cands}
            if ua and valid < min_peers and len(cands) < max_tries:     # slow, so only when Yahoo has too few
                try_peers([(t, f"SEC industry {target.sic}") for t in auto_peer_candidates(target, ua, taken)
                           if t not in seen][:max_tries - len(cands)])
        except Exception as e:
            log(f"  SEC industry search failed: {e}")
    return checks


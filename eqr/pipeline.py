"""Steps behind the website: pull the data once, then value it with the user's own assumptions."""
from __future__ import annotations

import math
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass

import pandas as pd

from .checks import reconcile, summary
from .data import CompanyData, DataError, load_company
from .excel_report import build_workbook
from .market import (DAMODARAN_ERP, LOADS_AT_ONCE, ExitMultiple, PeerCheck, exit_multiple, risk_free_rate,
                     select_peers)
from .template_dcf import (INPUT_ROWS, TemplateAssumptions, _by_year, _cost_lines, fill_template,
                           preview_valuation, write_inputs)


@dataclass
class Research:
    target: CompanyData
    peer_checks: list[PeerCheck]
    peers_used: list[CompanyData]
    exit: ExitMultiple
    risk_free: float
    risk_free_note: str
    skipped: list[str]


def load_research(ticker: str, peers: list[str], *, sec_user_agent: str | None, source: str = "auto",
                  start_year: int = 2021, log=print) -> Research:
    def load(t):
        return load_company(t, source, start_year=start_year, sec_user_agent=sec_user_agent)

    target = load(ticker)
    from .sources import fetch_all
    live = source != "sample"
    with ThreadPoolExecutor(LOADS_AT_ONCE) as pool:     # none of these needs another's answer
        extra = pool.submit(fetch_all, target.ticker) if live else None
        rate = pool.submit(risk_free_rate) if live else None
        user_peers, skipped = [], []
        for p, job in [(p, pool.submit(load, p)) for p in peers]:
            try:
                user_peers.append(job.result())
            except DataError as e:
                skipped.append(f"{p}: {e}")
        checks = select_peers(target, user_peers, load, sec_user_agent if live else None,
                              log=log, auto=not peers)   # no peers typed: find them
    if live:
        found, target.source_status = extra.result()
        target.extra_sources = {k: df * target.fx for k, df in found.items()}
    used = [c.company for c in checks if c.used]
    rf, note = rate.result() if live else (0.045, "sample default")
    return Research(target, checks, used, exit_multiple(target, used, None), rf, note, skipped)


def _workbook(r: Research, inputs, exit_mult: float | None, growth: float):
    wb = fill_template(r.target, r.peer_checks, exit_mult=r.exit,
                       assumptions=TemplateAssumptions(
                           risk_free=r.risk_free, risk_free_note=r.risk_free_note,
                           market_risk_premium=DAMODARAN_ERP, perpetuity_growth=growth,
                           exit_multiple=exit_mult))
    write_inputs(wb, inputs)
    return wb


def value(r: Research, inputs: dict, exit_mult: float | None = None, growth: float = 0.025) -> dict:
    wb = _workbook(r, inputs, exit_mult, growth)
    v = preview_valuation(wb)
    if not v["wacc"] > v["perpetuity_growth"]:
        raise ValueError("The discount rate (WACC) must be higher than perpetuity growth.")
    warnings = []
    if v["price_blended"] <= 0:
        warnings.append("The value is negative: your cash flows do not cover the company's debt.")
    g = v["implied_growth_from_multiple"]
    if not 0 <= g <= 0.04:
        warnings.append(f"Your exit multiple implies {g:.1%} growth forever. Outside 0-4% is hard to defend.")
    v["warnings"] = warnings
    return v


def excel(r: Research, inputs: dict, path: str, exit_mult: float | None = None, growth: float = 0.025):
    wb = _workbook(r, inputs, exit_mult, growth)
    build_workbook(r.target, r.peers_used, None, path, base_wb=wb)


def company_warnings(r: Research) -> list[str]:
    """Situations where a free-cash-flow DCF or the pulled data needs care."""
    t, out = r.target, []
    sic = int(t.sic) if str(t.sic or "").isdigit() else None
    sector = (t.sector or "").lower()
    if (sic and 6000 <= sic <= 6799) or (not sic and "financial" in sector):
        out.append("Bank, insurer, REIT or financial company: a free-cash-flow DCF is not meaningful here.")
    elif (sic and 4900 <= sic <= 4999) or (not sic and "utilities" in sector):
        out.append("Utility: free cash flow is unreliable. Compare with P/E and dividend yield.")
    if t.reported_in != "USD":
        out.append(f"{t.name} reports in {t.reported_in}. Every year is converted to US dollars at today's rate "
                   f"(1 {t.reported_in} = ${t.fx:.4g}), and the price is in dollars too.")
    msg = summary(reconcile(t))
    if msg:
        out.append(msg)
    if len(r.peers_used) < 3:
        out.append(f"Only {len(r.peers_used)} usable peer{'' if len(r.peers_used) == 1 else 's'}. Add more for a sturdier discount rate.")
    out += [f"Skipped peer {s}" for s in r.skipped]
    return out


def history(r: Research) -> dict:
    """Past values of every input the user is asked for, as decimals: {key: {year: value}}."""
    t = r.target
    h = _by_year(t.history if t.history is not None else t.financials)
    rev = h["revenue"]
    cogs, sga, rnd, other = _cost_lines(h)
    pretax = h["pretax_income"]
    series = {
        "growth": rev.pct_change(fill_method=None),
        "cogs": cogs / rev, "sga": sga / rev, "rnd": rnd / rev, "other": other / rev,
        "tax": (h["tax_expense"] / pretax).where(pretax > 0),
        "capex": h["capex"] / rev, "da": h["d_and_a"] / rev,
        "receivables": h["receivables"].fillna(0) / rev, "inventory": h["inventory"].fillna(0) / rev,
        "prepaid": h["prepaid_other"].fillna(0) / rev, "payables": h["payables"].fillna(0) / rev,
        "accrued": h["accrued"].fillna(0) / rev, "deferred": h["deferred_revenue"].fillna(0) / rev,
    }
    assert set(series) == set(INPUT_ROWS)
    years = list(h.index)[-5:]
    return {k: {int(y): (None if pd.isna(s.get(y)) or not math.isfinite(s.get(y)) else float(s.get(y)))
                for y in years} for k, s in series.items()}


def fill_custom(r: Research, data: bytes, filename: str, inputs: dict | None,
                exit_mult: float | None = None, growth: float = 0.025):
    """The user's own template, filled where its labels match (see custom_template.py)."""
    from .custom_template import fill
    t = r.target
    market = {"price": t.price, "shares": t.shares, "beta": t.beta, "risk_free": r.risk_free,
              "mrp": DAMODARAN_ERP, "perpetuity_growth": growth,
              "exit_multiple": exit_mult if exit_mult is not None else r.exit.value}
    return fill(data, filename, r, history(r), inputs, market)

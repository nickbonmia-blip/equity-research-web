"""Run: .venv/bin/python tests/test_data.py"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from eqr import data  # noqa: E402
from eqr.data import fy_label, pick_revenue, to_usd  # noqa: E402
from eqr.market import closest_in_size  # noqa: E402

assert [fy_label(d) for d in ("2022-01-01", "2023-01-01", "2023-12-31", "2026-01-03", "2026-01-31")] == \
    ["FY2021", "FY2022", "FY2023", "FY2025", "FY2026"]

E, P, C = "2025-12-31", "2024-12-31", "Contract"
# equals costs + operating income, even when Yahoo is nearer the other tag
assert pick_revenue({"Revenues": {E: 195}, C: {E: 175}}, {E: 190}, {E: 5}, {}, {"FY2025": 175}) == {E: 195}
# otherwise nearest Yahoo; the year before (no Yahoo figure) keeps the same tag
assert pick_revenue({"Revenues": {E: 19, P: 18}, C: {E: 16.6, P: 16}}, {}, {}, {}, {"FY2025": 15.8}) == {E: 16.6, P: 16}
# one definition for every year, even if Yahoo is nearer the other tag in one of them
assert pick_revenue({"Revenues": {E: 371, P: 302}, C: {E: 247, P: 208}}, {}, {}, {}, {"FY2025": 410, "FY2024": 234}) == {E: 371, P: 302}
# nothing to check against: the largest
assert pick_revenue({"Revenues": {E: 80}, C: {E: 25}}, {}, {}, {}, {}) == {E: 80}
# a bank that tags only its fee income; one that tags total revenue keeps it
assert pick_revenue({"Revenues": {}, C: {E: 41}}, {}, {}, {E: 72}, {}) == {E: 72}
assert pick_revenue({"Revenues": {E: 70}}, {}, {}, {E: 72}, {}) == {E: 70}

# depreciation and amortization: the fullest SEC tag, then Yahoo where SEC is far short, but never for streaming
assert data.fullest([{E: 1200, P: 1100}, {E: 3631}]) == {E: 3631, P: 1100}
import pandas as pd  # noqa: E402
sec_da, yahoo_da = pd.Series([700, 2400, None, 700]), pd.Series([2500, 2500, 90, None])
assert list(data.use_yahoo_d_and_a(sec_da, yahoo_da, "3576")) == [True, False, True, False]
assert not data.use_yahoo_d_and_a(sec_da, yahoo_da, "7841").any()

# Yahoo refusing requests is not the same as an unknown ticker
import yfinance  # noqa: E402
real = yfinance.Ticker


class YFRateLimitError(Exception):
    pass


class Refused:
    income_stmt = balance_sheet = cashflow = pd.DataFrame()

    def __init__(self, t):
        pass

    @property
    def fast_info(self):
        raise YFRateLimitError()


yfinance.Ticker = Refused
try:
    data.load_company("KO", sec_user_agent="x")
    raise AssertionError("must raise")
except data.Busy as e:
    assert "few minutes" in str(e)
yfinance.Ticker = real

# automatic peers: closest in size first, tiny companies apart, no foreign listings or excluded tickers
assert closest_in_size("A", {"A": 100, "B": 90, "C": 10, "D": 50, "E": 1, "F.DE": 99, "G": 95}, {"A", "G"}) == \
    (["B", "D", "C"], ["E"])
assert closest_in_size("Z", {"A": 100, "B": 90}, set()) == (["A", "B"], [])
# dollars per unit: Yahoo quotes units per dollar; London prices are in pence
import yfinance  # noqa: E402
yfinance.Ticker = lambda s: type("T", (), {"fast_info": {"lastPrice": {"GBP=X": 0.8, "JPY=X": 160}[s]}})
assert (to_usd("USD"), to_usd("GBP"), to_usd("GBp"), to_usd("JPY")) == (1, 1.25, 0.0125, 1 / 160)
try:
    to_usd("XXX")
    raise AssertionError("an unknown currency must stop the load, never pass as dollars")
except data.DataError:
    pass

# peers load at the same time but are judged in list order, and the SEC list is a backup only
import time  # noqa: E402
from dataclasses import replace  # noqa: E402
from eqr import market  # noqa: E402
live = replace(data.sample_company("ACME"), is_sample=False)


def slow_first(t):
    time.sleep({"P1": 0.3, "P2": 0.2, "P3": 0.1}.get(t, 0))
    if t == "P2":
        raise data.DataError("no data")
    return replace(data.sample_company(t), beta=9.0 if t == "P3" else 1.0)


def pick_peers(yahoo, sec):
    asked, logged = [], []
    market.yahoo_peer_candidates = lambda *a: [(t, "yahoo") for t in yahoo]
    market.auto_peer_candidates = lambda *a: asked.append(1) or sec
    checks = market.select_peers(live, [], slow_first, "ua", log=logged.append)
    return [(c.company.ticker, c.reason, c.found_by) for c in checks], len(asked), logged[1:]


used, wide = [(t, "used", "yahoo") for t in ("P1", "P4", "P5")], ("P3", "beta 9.00 outside 0.1-2.5", "yahoo")
assert pick_peers(["P1", "P2", "P3", "P4", "P5", "P6"], ["S1"]) == \
    ([used[0], wide, *used[1:]], 0, ["  P1: used", "  skipped P2: no data", f"  P3: {wide[1]}", "  P4: used", "  P5: used"])
assert pick_peers(["P1", "P3", "P4"], ["P1", "S1", "S2"])[:2] == \
    ([used[0], wide, used[1], ("S1", "used", "SEC industry 7374")], 1)

# a company with only one source still gets every sheet
import tempfile  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from eqr.pipeline import excel, load_research  # noqa: E402
from eqr.template_dcf import INPUT_ROWS  # noqa: E402
r = load_research("ACME", [], sec_user_agent=None, source="sample", log=lambda *a: None)
r.target.sec_financials = r.target.alt_financials = r.target.extra_sources = None
with tempfile.TemporaryDirectory() as d:
    excel(r, {k: [None] * 5 for k in INPUT_ROWS}, d + "/m.xlsx")
    sheets = load_workbook(d + "/m.xlsx").sheetnames
assert len(sheets) == 18 and "Data Check" in sheets, sheets
print("ok")

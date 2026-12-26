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
print("ok")

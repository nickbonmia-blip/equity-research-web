"""Run: .venv/bin/python tests/test_template.py"""
import io
import sys
from pathlib import Path
from types import SimpleNamespace

import pandas as pd
from openpyxl import Workbook, load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from eqr import custom_template as ct  # noqa: E402
from eqr.template_dcf import INPUT_ROWS  # noqa: E402

fin = pd.DataFrame({"revenue": [100e9, 110e9], "operating_income": [10e9, 11e9], "capex": [2e9, 3e9],
                    "cost_of_revenue": [60e9, 66e9], "total_debt": [5e9, 6e9], "cash": [1e9, 2e9]},
                   index=["FY2024", "FY2025"])
target = SimpleNamespace(history=None, financials=fin, ticker="ABC", name="Abc Inc", source="test",
                         latest=lambda: fin.iloc[-1])
history = {k: {2024: .02, 2025: .03} for k in INPUT_ROWS}
inputs = {**{k: [0.0] * 5 for k in INPUT_ROWS}, "growth": [.10] * 5, "cogs": [.6] * 5, "sga": [.3] * 5,
          "tax": [.2] * 5, "capex": [.04] * 5}
market = {"price": 50.0, "shares": 2e9, "beta": 1.1, "risk_free": .04, "mrp": .05, "perpetuity_growth": .03,
          "exit_multiple": 12}


def run(rows, inputs=inputs, bold=()):
    wb = Workbook()
    for row in rows:
        wb.active.append(row)
    for a in bold:
        wb.active[a].font = ct.Font(bold=True)
    f = io.BytesIO()
    wb.save(f)
    out, rep = ct.fill(f.getvalue(), "t.xlsx", SimpleNamespace(target=target), history, inputs, market)
    return load_workbook(io.BytesIO(out)).worksheets[0], rep


# actuals and forecast, costs kept negative, percent rows as percents, formulas and other labels untouched
ws, rep = run([["$ in millions"], [None, 2024, 2025, "2026E"], ["Revenue", 1, 2, 3], ["COGS", -9, -9, -9],
               ["Gross profit", "=B3+B4", "=C3+C4", "=D3+D4"], ["Capex (% of revenue)", .5, .5, .5],
               ["Marketing", 7, 7, 7]])
assert [c.value for c in ws[3]][1:] == [100e3, 110e3, 121e3]
assert [c.value for c in ws[4]][1:3] == [-60e3, -66e3] and round(ws["D4"].value) == -72600
assert ws["B5"].value == "=B3+B4" and [c.value for c in ws[6]][1:] == [.02, .03, .04]
assert "3 numbers that came with your template" in rep["notes"][0] and "Marketing" in rep["notes"][0]
assert rep["from_inputs"] == 3
ws, rep = run([["$ in millions"], [None, 2024, 2025, 2026], ["Revenue", 1, 2, 3]], inputs=None)
assert ws["D3"].value == 3 and rep["from_inputs"] == 0 and "Revenue" in rep["notes"][0]

# years that are formulas count by the value Excel last showed; so do Year 1, Year 2 ...
wb = Workbook()
wb.active.append([None, 2024, "=B1+1", "=C1+1"])
wb.active.append([None, "Year 1", "Year 2", "Year 3"])
assert ct._headers(wb.active, {(1, 3): 2025, (1, 4): 2026}, 2025) == \
    {1: {2: 2024, 3: 2025, 4: 2026}, 2: {2: 2026, 3: 2027, 4: 2028}}

# latest and prior year columns
ws, _ = run([[None, "Most recent 12 months", "Last 10K"], ["Revenues", 5, 4]])
assert (ws["B2"].value, ws["C2"].value) == (110e3, 100e3)

# whole dollars are recognised by the size of the numbers already there
ws, _ = run([["Revenue", 391035000000], ["Shares outstanding", 14935799649]])
assert (ws["B1"].value, ws["B2"].value) == (110e9, 2e9)

# headings are not labels; a blank beside a real label is filled
ws, _ = run([["Beta", None, "Debt"], [1.2, None, 3.4], ["Debt"], ["Bank loans", 4], ["Share price", None]], bold=["A3"])
assert ws["B1"].value is None and ws["D1"].value is None and ws["B3"].value is None and ws["B5"].value == 50

# nothing recognised: nothing written, no warnings
assert run([["Hello", 1]])[1]["written"] == []
print("ok")

"""Fill a DCF template someone uploads with the pulled figures.

No two templates look alike, so the tool reads the workbook the way an analyst would:
  1. a row with three or more years in it (2023, FY24, 2025E, a date ...) is a year header;
  2. a text cell left of those years is a line-item label ("Net sales", "EBIT", "CapEx" ...);
  3. where a known label meets a known year, the figure goes in that cell.
Labels with no years to their right (share price, beta, risk-free rate ...) get one value in
the first cell to their right. Formulas and text are never overwritten; empty cells and typed
numbers are. A 'Filled by Equity Research' sheet lists every cell written and what was not found.
"""
from __future__ import annotations

import io
import re
import zipfile
from datetime import date, datetime

import pandas as pd
from openpyxl import load_workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Font, PatternFill

MAX_UPLOAD = 8 * 1024 * 1024
MAX_UNZIPPED = 120 * 1024 * 1024
REPORT_SHEET = "Filled by Equity Research"

# ------------------------------------------------------------------ what each label means
ROW_ITEMS = {  # field -> label spellings (after _norm)
    "revenue": ["revenue", "revenues", "total revenue", "total revenues", "net revenue", "net revenues", "sales",
                "net sales", "total net sales", "total net revenue", "total sales"],
    "cost_of_revenue": ["cost of revenue", "cost of revenues", "cost of goods sold", "cogs", "cost of sales",
                        "total cost of revenue", "cost of goods"],
    "gross_profit": ["gross profit"],
    "sga": ["sga", "sganda", "selling general and administrative", "selling general and administrative expenses",
            "selling general and admin", "sales general and administrative"],
    "rnd": ["randd", "rd", "research and development", "research and development expenses"],
    "operating_income": ["operating income", "ebit", "income from operations", "operating profit",
                         "operating income ebit", "ebit operating income"],
    "d_and_a": ["danda", "depreciation and amortization", "depreciation amortization",
                "depreciation and amortisation"],
    "ebitda": ["ebitda"],
    "pretax_income": ["pretax income", "pre tax income", "income before taxes", "income before income taxes",
                      "ebt", "earnings before taxes"],
    "tax_expense": ["income tax", "income taxes", "tax expense", "income tax expense", "provision for income taxes",
                    "taxes"],
    "net_income": ["net income", "net earnings", "net profit"],
    "eps_diluted": ["diluted eps", "eps diluted", "eps", "earnings per share"],
    "capex": ["capex", "capital expenditures", "capital expenditure", "purchases of property and equipment",
              "capital spending"],
    "operating_cash_flow": ["operating cash flow", "cash from operations", "cash flow from operations",
                            "cash from operating activities", "net cash from operating activities",
                            "net cash provided by operating activities"],
    "free_cash_flow": ["free cash flow", "fcf"],
    "receivables": ["accounts receivable", "receivables", "accounts receivable net"],
    "inventory": ["inventory", "inventories"],
    "prepaid_other": ["prepaid expenses", "prepaid and other", "prepaid expenses and other current assets",
                      "other current assets"],
    "payables": ["accounts payable", "payables"],
    "accrued": ["accrued liabilities", "accrued expenses", "accrued expenses and other"],
    "deferred_revenue": ["deferred revenue", "deferred revenues", "unearned revenue"],
    "total_debt": ["total debt", "debt"],
    "cash": ["cash", "cash and short term investments", "cash and investments",
             "cash cash equivalents and short term investments"],
    "cash_equivalents": ["cash and cash equivalents", "cash and equivalents"],
    "total_assets": ["total assets"],
    "total_equity": ["total equity", "shareholders equity", "stockholders equity", "total shareholders equity",
                     "total stockholders equity"],
    "interest_expense": ["interest expense"],
}
RATIO_ITEMS = {  # user-input key -> patterns; filled with past ratios and the user's projections
    "growth": [r"(revenue|sales).*growth", r"growth.*(revenue|sales)", r"^growth( rate)?( %)?$"],
    "cogs": [r"(cogs|cost of (revenue|sales|goods)).*(%|percent|of (revenue|sales))"],
    "sga": [r"(sga|sganda|selling general).*(%|percent|of (revenue|sales))"],
    "rnd": [r"(randd|rd|research and development).*(%|percent|of (revenue|sales))"],
    "tax": [r"^(effective )?tax rate( %)?$", r"^income tax rate"],
    "capex": [r"(capex|capital expenditures?).*(%|percent|of (revenue|sales))"],
    "da": [r"(danda|depreciation).*(%|percent|of (revenue|sales))"],
}
SCALARS = {  # key -> label spellings
    "price": ["share price", "current share price", "stock price", "current stock price", "current price",
              "price per share", "price"],
    "shares": ["shares outstanding", "diluted shares outstanding", "basic shares outstanding",
               "fully diluted shares outstanding", "shares", "diluted shares", "share count"],
    "beta": ["beta", "levered beta", "equity beta"],
    "risk_free": ["risk free rate", "riskfree rate", "rf", "risk free rate rf"],
    "mrp": ["market risk premium", "equity risk premium", "erp", "mrp"],
    "perpetuity_growth": ["perpetuity growth", "perpetuity growth rate", "terminal growth", "terminal growth rate",
                          "long term growth rate", "pgr"],
    "exit_multiple": ["exit multiple", "terminal multiple", "ev ebitda exit multiple", "exit ev ebitda multiple"],
    "ticker": ["ticker", "ticker symbol", "symbol"],
    "company": ["company", "company name", "name"],
    "total_debt": ["total debt", "debt"],
    "cash": ["cash", "cash and equivalents", "cash and cash equivalents", "cash and short term investments"],
}
RATE_KEYS = {"risk_free", "mrp", "perpetuity_growth"}


def _norm(text) -> str:
    s = str(text).lower().replace("&", "and").replace("'", "")
    s = re.sub(r"\([^)]*\)", " ", s)                                   # drop "(in $mm)", "(%)"
    s = re.sub(r"^\s*(less|plus|add|minus)\s*:?\s*|^\s*[-+(]\s*[-+]?\s*\)?\s*", "", s)
    s = re.sub(r"[^a-z0-9% ]+", " ", s)
    s = s.replace("r and d", "randd").replace("d and a", "danda").replace("sg and a", "sganda")
    return re.sub(r"\s+", " ", s).strip()


LOOKUP = {_norm(s): f for f, ss in ROW_ITEMS.items() for s in ss}
SCALAR_LOOKUP = {_norm(s): k for k, ss in SCALARS.items() for s in ss}

YEAR_RE = re.compile(r"^(?:fy|cy|fiscal(?: year)?)?\s*'?(\d{4}|\d{2})\s*(a|e|p|f|act|actual|est|estimate|proj|"
                     r"projected|forecast|b)?$")


def _year(v) -> int | None:
    if isinstance(v, (datetime, date)):
        return v.year
    if isinstance(v, (int, float)) and not isinstance(v, bool) and float(v).is_integer() and 1990 <= v <= 2100:
        return int(v)
    if isinstance(v, str):
        m = YEAR_RE.match(v.strip().lower())
        if m:
            y = int(m[1])
            y = y + 2000 if y < 100 else y
            return y if 1990 <= y <= 2100 else None
    return None


def _scale(ws) -> tuple[float, str]:
    """Units the sheet is in, from text such as '$ in millions' near the top."""
    text = " ".join(str(c.value).lower() for row in ws.iter_rows(max_row=15, max_col=20)
                    for c in row if isinstance(c.value, str))
    if re.search(r"thousand|in 000s|\$000|\(000", text):
        return 1e3, "thousands"
    if re.search(r"billion|\$bn|in bn", text):
        return 1e9, "billions"
    if re.search(r"million|\$mm|\$ mm|in mm|\(mm\)|\$m\b|usd m\b", text):
        return 1e6, "millions"
    if re.search(r"in \$|in dollars|\$ in units", text):
        return 1.0, "dollars"
    return 1e6, "millions (assumed: no units found on the sheet)"


def _writable(cell) -> bool:
    if isinstance(cell, MergedCell):
        return False
    v = cell.value
    return v is None or (isinstance(v, (int, float)) and not isinstance(v, bool))


def check_upload(data: bytes) -> None:
    if len(data) > MAX_UPLOAD:
        raise ValueError("The template is larger than 8 MB.")
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile as e:
        raise ValueError("That file is not an Excel workbook (.xlsx or .xlsm).") from e
    if sum(i.file_size for i in z.infolist()) > MAX_UNZIPPED:
        raise ValueError("The template is too large once unpacked.")
    if "xl/workbook.xml" not in z.namelist():
        raise ValueError("That file is not an Excel workbook (.xlsx or .xlsm).")


def fill(data: bytes, filename: str, research, history: dict, inputs: dict | None,
         market: dict) -> tuple[bytes, dict]:
    """research: pipeline.Research; history: pipeline.history(); inputs: the user's projections
    (decimals) or None; market: price, shares, beta, risk_free, mrp, perpetuity_growth, exit_multiple."""
    check_upload(data)
    vba = filename.lower().endswith(".xlsm")
    try:
        wb = load_workbook(io.BytesIO(data), keep_vba=vba)
    except Exception as e:
        raise ValueError(f"Could not read the template: {e}") from e
    if REPORT_SHEET in wb.sheetnames:
        del wb[REPORT_SHEET]

    t = research.target
    fin = t.history if t.history is not None else t.financials
    figures = {int(str(y).replace("FY", "")): fin.loc[y] for y in fin.index}
    last_year = max(figures)
    latest = t.latest()
    scalars = dict(market, ticker=t.ticker, company=t.name,
                   total_debt=latest.get("total_debt"), cash=latest.get("cash"))

    written, found = [], set()

    def put(ws, cell, value, label, what, kind):
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return
        cell.value = float(value) if isinstance(value, (int, float)) else value
        written.append({"sheet": ws.title, "cell": cell.coordinate, "label": str(label).strip(),
                        "value": cell.value, "what": what, "kind": kind})
        found.add(what)

    for ws in wb.worksheets:
        scale, unit = _scale(ws)
        # 1. year header rows: {row: {column: year}}
        headers = {}
        for row in ws.iter_rows(max_row=min(ws.max_row, 400), max_col=min(ws.max_column, 60)):
            ys = {c.column: y for c in row if (y := _year(c.value)) is not None}
            if len(ys) >= 3 and sorted(ys.values()) == [ys[k] for k in sorted(ys)] and len(set(ys.values())) == len(ys):
                headers[row[0].row] = ys
        used_scalar_cells = set()
        # 2. labels
        for row in ws.iter_rows(max_row=min(ws.max_row, 600), max_col=min(ws.max_column, 30)):
            for c in row:
                if not isinstance(c.value, str) or len(c.value) > 80:
                    continue
                n = _norm(c.value)
                if not n:
                    continue
                hdr_row = max((r for r, ys in headers.items() if r < c.row and min(ys) > c.column
                               and c.row - r <= 150), default=None)
                ratio = next((k for k, pats in RATIO_ITEMS.items() if any(re.search(p, n) for p in pats)), None)
                field = LOOKUP.get(n)
                if hdr_row is not None and (ratio or field):
                    for col, y in headers[hdr_row].items():
                        target = ws.cell(row=c.row, column=col)
                        if not _writable(target):
                            continue
                        if ratio:
                            if y <= last_year:
                                v = history.get(ratio, {}).get(y)
                                put(ws, target, v, c.value, ratio, f"FY{y} actual")
                            elif inputs and 0 < y - last_year <= 5:
                                put(ws, target, inputs[ratio][y - last_year - 1], c.value, ratio,
                                    f"FY{y} your input")
                        elif y in figures:
                            v = figures[y].get(field)
                            if v is not None and pd.notna(v):
                                v = v if field == "eps_diluted" else v / scale
                                put(ws, target, v, c.value, field, f"FY{y}, {unit}")
                    continue
                key = SCALAR_LOOKUP.get(n)
                if key is None:
                    continue
                for dx in range(1, 4):                       # first value cell to the right
                    target = ws.cell(row=c.row, column=c.column + dx)
                    if target.coordinate in used_scalar_cells:
                        break
                    if isinstance(target.value, str) and not target.value.startswith("="):
                        if dx == 1 and _norm(target.value) in SCALAR_LOOKUP:
                            break                            # another label: not a value cell
                        continue
                    if not _writable(target):
                        break
                    v = scalars.get(key)
                    if key in ("shares", "total_debt", "cash") and v is not None:
                        v = v / scale
                    put(ws, target, v, c.value, key,
                        unit if key in ("shares", "total_debt", "cash") else "latest")
                    used_scalar_cells.add(target.coordinate)
                    break

    _report(wb, t, written, found)
    out = io.BytesIO()
    wb.save(out)
    wanted = ["revenue", "operating_income", "net_income", "d_and_a", "capex", "price", "shares", "beta",
              "risk_free", "total_debt", "cash"]
    return out.getvalue(), {"written": written, "missing": [w for w in wanted if w not in found]}


def _report(wb, t, written, found):
    ws = wb.create_sheet(REPORT_SHEET)
    ws["A1"].value = f"{t.name} ({t.ticker}): cells filled by Equity Research"
    ws["A1"].font = Font(bold=True, size=14, color="1F3864")
    ws["A2"].value = (f"{len(written)} cells written. Formulas and text were left alone. "
                      f"Source: {t.source}. Check the units and each cell before relying on the model.")
    ws["A2"].font = Font(italic=True, size=9, color="595959")
    ws["A2"].alignment = Alignment(wrap_text=True)
    head = ["Sheet", "Cell", "Label in your template", "Value written", "Matched as", "Year / units"]
    for i, h in enumerate(head, 1):
        c = ws.cell(row=4, column=i, value=h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")
    for r, w in enumerate(written, 5):
        for i, k in enumerate(("sheet", "cell", "label", "value", "what", "kind"), 1):
            ws.cell(row=r, column=i, value=w[k])
    for col, width in zip("ABCDEF", (22, 8, 40, 18, 20, 30)):
        ws.column_dimensions[col].width = width

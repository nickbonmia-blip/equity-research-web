"""Fill a DCF template someone uploads with the pulled figures.

No two templates look alike, so the tool reads the workbook the way an analyst would:
  1. a row of three or more years in a row (2023, FY24, 2025E, a date, or a formula showing one) is a
     year header; so are "Year 1, Year 2 ..." and "Most recent 12 months | Last 10K";
  2. a text cell left of those years is a line-item label ("Net sales", "EBIT", "CapEx" ...);
  3. where a known label meets a known year, the figure goes in that cell (forecast years come from
     the user's assumptions). A row whose typed numbers are negative gets negative costs.
Labels with no years to their right (share price, beta, risk-free rate ...) get one value in
the value cell to their right. Formulas and text are never overwritten; empty cells and typed
numbers are. A 'Filled by Equity Research' sheet lists every cell written and every number of the
template's own that is still there.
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
from openpyxl.utils import range_boundaries

MAX_UPLOAD = 8 * 1024 * 1024
MAX_UNZIPPED = 60 * 1024 * 1024
MAX_CELLS = 150_000             # a cell takes about 500 bytes once opened; the host has 512 MB in all
CELL_RE = re.compile(rb"<(?:\w+:)?c[\s/>]")
MERGE_RE = re.compile(rb"<(?:\w+:)?mergeCell\s[^>]*?ref\s*=\s*[\"']([^\"']*)")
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
                         "operating income ebit", "ebit operating income", "operating income or ebit",
                         "earnings before interest and taxes"],
    "d_and_a": ["danda", "depreciation and amortization", "depreciation amortization",
                "depreciation and amortisation", "depreciation"],
    "ebitda": ["ebitda"],
    "pretax_income": ["pretax income", "pre tax income", "income before taxes", "income before income taxes",
                      "ebt", "earnings before taxes"],
    "tax_expense": ["income tax", "income taxes", "tax expense", "income tax expense", "provision for income taxes",
                    "taxes"],
    "net_income": ["net income", "net earnings", "net profit"],
    "eps_diluted": ["diluted eps", "eps diluted", "eps", "earnings per share"],
    "capex": ["capex", "capital expenditures", "capital expenditure", "purchases of property and equipment",
              "capital spending", "capital expenses"],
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
    "total_debt": ["total debt", "debt", "book value of debt"],
    "cash": ["cash", "cash and short term investments", "cash and investments", "cash and marketable securities",
             "cash cash equivalents and short term investments"],
    "cash_equivalents": ["cash and cash equivalents", "cash and equivalents"],
    "total_assets": ["total assets"],
    "total_equity": ["total equity", "shareholders equity", "stockholders equity", "total shareholders equity",
                     "total stockholders equity", "book value of equity"],
    "interest_expense": ["interest expense"],
}
RATIO_ITEMS = {  # user-input key -> patterns; filled with past ratios and the user's projections
    "growth": [r"(revenue|sales).*growth", r"growth.*(revenue|sales)", r"^growth( rate)?( %)?$"],
    "cogs": [r"(cogs|cost of (revenue|sales|goods)).*(%|percent|of (revenue|sales))"],
    "sga": [r"(sga|sganda|s g and a|selling general).*(%|percent|of (revenue|sales))"],
    "rnd": [r"(randd|rd|research and development).*(%|percent|of (revenue|sales))"],
    "tax": [r"^(effective )?tax rate( %)?$", r"^income tax rate"],
    "capex": [r"(capex|capital expenditures?).*(%|percent|of (revenue|sales))"],
    "da": [r"(danda|depreciation).*(%|percent|of (revenue|sales))"],
}
SCALARS = {  # key -> label spellings
    "price": ["share price", "current share price", "stock price", "current stock price", "current price",
              "price per share", "price"],
    "shares": ["shares outstanding", "diluted shares outstanding", "basic shares outstanding",
               "fully diluted shares outstanding", "shares", "diluted shares", "share count",
               "number of shares outstanding", "number of shares"],
    "beta": ["beta", "levered beta", "equity beta"],
    "risk_free": ["risk free rate", "riskfree rate", "rf", "risk free rate rf"],
    "mrp": ["market risk premium", "equity risk premium", "erp", "mrp"],
    "perpetuity_growth": ["perpetuity growth", "perpetuity growth rate", "terminal growth", "terminal growth rate",
                          "long term growth rate", "pgr", "perpetual growth", "perpetual growth rate",
                          "long term revenue growth rate", "stable growth rate"],
    "exit_multiple": ["exit multiple", "terminal multiple", "ev ebitda exit multiple", "exit ev ebitda multiple",
                      "ev ebitda multiple", "tv ev ebitda multiple", "terminal ebitda multiple"],
    "growth": ["short term revenue growth rate", "revenue growth rate for next year"],
    "tax": ["tax rate", "effective tax rate", "income tax rate"],
    "net_debt": ["net debt"],
    "ticker": ["ticker", "ticker symbol", "symbol"],
    "company": ["company", "company name", "name"],
}
COSTS = {"cost_of_revenue", "sga", "rnd", "d_and_a", "tax_expense", "capex", "interest_expense"}


def _norm(text) -> str:
    s = str(text).lower().replace("&", "and").replace("'", "")
    s = re.sub(r"\bex\.?\s*\d.*$", " ", s)                              # drop "ex. 2.5x"
    s = re.sub(r"\(([^)]*%[^)]*[a-z][^)]*)\)", r" \1 ", s)              # keep "(% of revenue)"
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


REF_RE = re.compile(r"(?:'([^']+)'!|(?<!\w)(\w+)!)?\$?\b([A-Z]{1,3})\$?(\d+)\b")
REL_RE = re.compile(r"^(?:projected |projection |forecast )?(?:year|yr)\s*(\d{1,2})$")
QUARTER_RE = re.compile(r"^(q[1-4]\W*\d*|[1-4]q\W*\d*)$")
LATEST_RE = re.compile(r"most recent (12 months|year)|last (twelve|12) months|\bltm\b|\bttm\b")
PRIOR_RE = re.compile(r"last 10k|prior year|previous year")
UNIT_TEXT = re.compile(r"^(year|number|usd|dollars?|days?( \w+)?|x|mm?|bn|(in )?(millions?|thousands?|billions?)|"
                       r"(usd )?(mm|bn|million)|%|percent|)$")


def _headers(ws, shown, last_year) -> dict[int, dict[int, int]]:
    """{row: {column: year}}. shown: the values Excel last displayed, for years that are formulas."""
    out = {}
    for row in ws.iter_rows(max_row=min(ws.max_row, 400), max_col=min(ws.max_column, 60)):
        r = row[0].row
        ys, rel, text = {}, {}, {}
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith("="):
                v = shown.get((r, c.column))
            y = _year(v)
            if y is not None:
                ys[c.column] = y
            elif isinstance(v, str):
                text[c.column] = n = _norm(v)
                if m := REL_RE.match(n):
                    rel[c.column] = last_year + int(m[1])
        for found in (ys, rel):
            steps = {b - a for a, b in zip(list(found.values()), list(found.values())[1:])}
            if len(found) >= 3 and steps in ({1}, {-1}):
                out[r] = found
                break
        else:
            new = [k for k, n in text.items() if LATEST_RE.search(n) and not PRIOR_RE.search(n)]
            old = [k for k, n in text.items() if PRIOR_RE.search(n)]
            if new and old:
                out[r] = {new[0]: last_year, old[0]: last_year - 1}
    return out


def _unit(text) -> tuple[float, str] | None:
    text = text.lower()
    if re.search(r"thousand|in 000s|\$000|\(000", text):
        return 1e3, "thousands"
    if re.search(r"billion|\$bn|in bn", text):
        return 1e9, "billions"
    if re.search(r"million|\$mm|\$ mm|in mm|\(mm\)|\$m\b|usd m\b", text):
        return 1e6, "millions"
    if re.search(r"in \$|in dollars|\$ in units", text):
        return 1.0, "dollars"
    return None


def _units(wb) -> dict[str, tuple[float, str]]:
    """Units of every sheet: from text such as '$ in millions' near its top, else from the size of the
    numbers already typed beside known labels, on that sheet or on the workbook's other unlabelled ones."""
    out, biggest = {}, {}
    for ws in wb.worksheets:
        u = _unit(" ".join(str(c.value) for row in ws.iter_rows(max_row=15, max_col=20)
                           for c in row if isinstance(c.value, str)))
        if u:
            out[ws.title] = u
            continue
        biggest[ws.title] = 0
        for row in ws.iter_rows(max_row=min(ws.max_row, 600), max_col=min(ws.max_column, 60)):
            known = False
            for c in row:
                if isinstance(c.value, str):
                    n = _norm(c.value)
                    known = n in LOOKUP or SCALAR_LOOKUP.get(n) in ("shares", "net_debt")
                elif known and _number(c.value):
                    biggest[ws.title] = max(biggest[ws.title], abs(c.value))
    for title, big in biggest.items():
        big = big if big > 1 else max(biggest.values())      # a blank copy (0s and 1s) follows its example
        # a million million is no company's revenue, so numbers this long are plain dollars
        out[title] = (1.0, "dollars (judged by the numbers in your template)") if big >= 1e6 else \
            (1e6, "millions (assumed: no units found on the sheet)")
    return out


def _number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _formula(v) -> bool:
    return v is not None and not _number(v) and (not isinstance(v, str) or v.startswith("="))


def _value_cell(ws, c):
    """The cell a single-value label describes: a typed number up to three cells to its right, else the
    blank cell beside it, unless the label is a heading."""
    blank = None
    for dx in range(1, 4):
        t = ws.cell(row=c.row, column=c.column + dx)
        if isinstance(t, MergedCell):
            continue
        if _number(t.value):
            return t
        if t.value is None:
            blank = blank or t
        elif _formula(t.value):
            return None
        elif blank or not UNIT_TEXT.match(_norm(t.value)):
            break
    if blank is None or blank.column > c.column + 1 and not isinstance(ws.cell(c.row, c.column + 1), MergedCell):
        return None
    below = [ws.cell(row=c.row + d, column=c.column) for d in (1, 2)]
    if any(_number(b.value) or _formula(b.value) for b in below):
        return None                                      # a column heading
    if c.font.b and isinstance(below[0].value, str) and not below[0].font.b:
        return None                                      # a section heading
    for d in (-1, 1, 2):                                 # the rows around it keep their values elsewhere
        if c.row + d < 1 or not isinstance(ws.cell(c.row + d, c.column).value, str):
            continue
        near = [k for k in range(1, 5) if _number(v := ws.cell(c.row + d, c.column + k).value) or _formula(v)]
        if near and near[0] + c.column != blank.column:
            return None
    return blank


def _lost(before: bytes, after: bytes) -> list[str]:
    """What the Excel library could not carry over, counted in the two files."""
    def count(data):
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            names = z.namelist()
            sheets = [z.read(n) for n in names if n.startswith("xl/worksheets/sheet")]
            draw = [z.read(n) for n in names if n.startswith("xl/drawings/drawing")]
        return {"picture": sum(n.startswith("xl/media/") for n in names),
                "text box or shape": sum(d.count(b"<xdr:sp ") + d.count(b"<xdr:sp>") for d in draw),
                "chart": sum(bool(re.match(r"xl/charts/chart\d", n)) for n in names),
                "drop-down list": sum(x.count(b"<dataValidation ") + x.count(b"<x14:dataValidation ") for x in sheets)}
    a, b = count(before), count(after)
    plural = {"text box or shape": "text boxes or shapes"}
    return [f"{a[k] - b[k]} {k if a[k] - b[k] == 1 else plural.get(k, k + 's')}" for k in a if a[k] > b[k]]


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
    cells = 0
    for name in z.namelist():           # counted before opening: the Excel library builds every cell, merged ones too.
        # every file, as a sheet can have any name
        try:
            xml = z.read(name)
        except Exception as e:          # damaged, encrypted or an unknown compression
            raise ValueError("That file is damaged or password-protected.") from e
        cells += len(CELL_RE.findall(xml)) + sum(_area(ref) for ref in MERGE_RE.findall(xml))
        if cells > MAX_CELLS:
            raise ValueError(f"The template has more than {MAX_CELLS:,} cells. Remove sheets the model does not need.")


def _area(ref: bytes) -> int:
    try:
        a, b, c, d = range_boundaries(ref.decode())
        return (c - a + 1) * (d - b + 1)
    except (ValueError, TypeError):
        return MAX_CELLS + 1            # not a plain range: treat as too big


def fill(data: bytes, filename: str, research, history: dict, inputs: dict | None,
         market: dict) -> tuple[bytes, dict]:
    """research: pipeline.Research; history: pipeline.history(); inputs: the user's projections
    (decimals) or None; market: price, shares, beta, risk_free, mrp, perpetuity_growth, exit_multiple."""
    check_upload(data)
    vba = filename.lower().endswith(".xlsm")
    try:
        wb = load_workbook(io.BytesIO(data), keep_vba=vba)
    except Exception as e:
        raise ValueError("Could not read the template. Open it in Excel, save it again as .xlsx, and retry.") from e
    if REPORT_SHEET in wb.sheetnames:
        del wb[REPORT_SHEET]
    shown = {ws.title: {} for ws in wb.worksheets}       # what Excel last displayed in each formula cell
    seen = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    for ws in seen.worksheets:
        if ws.title in shown:
            for r, row in enumerate(ws.iter_rows(min_row=1, min_col=1, max_row=400, max_col=60, values_only=True), 1):
                shown[ws.title].update({(r, k): v for k, v in enumerate(row, 1) if v is not None})
    seen.close()

    t = research.target
    fin = t.history if t.history is not None else t.financials
    figures = {int(str(y).replace("FY", "")): fin.loc[y] for y in fin.index}
    last_year = max(figures)
    latest = t.latest()
    ahead = _forecast(float(figures[last_year]["revenue"]), inputs, last_year) if inputs else {}
    debt, cash = latest.get("total_debt"), latest.get("cash")
    scalars = dict(market, ticker=t.ticker, company=t.name,
                   net_debt=debt - cash if pd.notna(debt) and pd.notna(cash) else None,
                   growth=inputs["growth"][0] if inputs else None,
                   tax=inputs["tax"][0] if inputs else history.get("tax", {}).get(last_year))
    units = _units(wb)

    # rows whose typed numbers are negative, by label, so a blank copy of the sheet follows its example
    signs: dict[str, int] = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows(max_row=min(ws.max_row, 600), max_col=min(ws.max_column, 60)):
            n = None
            for c in row:
                if isinstance(c.value, str) and not c.value.startswith("="):
                    n = _norm(c.value)
                elif LOOKUP.get(n) in COSTS and _number(c.value) and abs(c.value) > 1:
                    signs[n] = signs.get(n, 0) + (1 if c.value > 0 else -1)

    used = {ws.title: set() for ws in wb.worksheets}      # cells some formula reads
    for ws in wb.worksheets:
        for c in ws._cells.values():        # only cells that exist: iter_rows would visit all 17 billion of a sheet
            if c.data_type == "f" and isinstance(c.value, str):
                for q, w, col, r in REF_RE.findall(c.value):
                    used.setdefault(q or w or ws.title, set()).add(col + r)

    written, found = [], set()

    def put(ws, cell, value, label, what, kind):
        if value is None or (isinstance(value, float) and pd.isna(value)):
            return
        cell.value = float(value) if isinstance(value, (int, float)) else value
        written.append({"sheet": ws.title, "cell": cell.coordinate, "label": str(label).strip(),
                        "value": cell.value, "what": what, "kind": kind})
        found.add(what)

    headers = {}
    for ws in wb.worksheets:
        headers[ws.title] = heads = _headers(ws, shown[ws.title], last_year)
        for row in ws.iter_rows(max_row=min(ws.max_row, 600), max_col=min(ws.max_column, 30)):
            for c in row:
                if not isinstance(c.value, str) or c.value.startswith("=") or len(c.value) > 80:
                    continue
                n = _norm(c.value)
                if not n:
                    continue
                field, key = LOOKUP.get(n), SCALAR_LOOKUP.get(n)
                ratio = next((k for k, pats in RATIO_ITEMS.items() if any(re.search(p, n) for p in pats)), None)
                if key and key != "tax":
                    ratio = None
                scale, unit = _unit(c.value) or units[ws.title]
                sign = -1 if field in COSTS and signs.get(n, 0) < 0 else 1
                years = _row_years(ws, c, heads, single=bool(key or field in ("total_debt", "cash")))
                if years and (ratio or field):
                    typed = any(ws.cell(row=c.row, column=k).value is not None for k in years)
                    if not typed and field == "operating_cash_flow" and \
                            LOOKUP.get(_norm(ws.cell(row=c.row + 1, column=c.column).value)) == "net_income":
                        continue                         # the heading of the cash flow statement
                    for col, y in years.items():
                        target = ws.cell(row=c.row, column=col)
                        if not _writable(target) or \
                                typed and target.value is None and target.coordinate not in used[ws.title]:
                            continue                     # left blank on purpose: no formula reads it
                        mine = y > last_year
                        kind = f"FY{y} from your assumptions" if mine else f"FY{y}"
                        if ratio:
                            if not mine:
                                put(ws, target, history.get(ratio, {}).get(y), c.value, ratio, f"{kind} actual")
                            elif inputs and y - last_year <= 5:
                                put(ws, target, inputs[ratio][y - last_year - 1], c.value, ratio, kind)
                            continue
                        v = (ahead if mine else figures).get(y, {}).get(field)
                        if v is not None and pd.notna(v):
                            v = v if field == "eps_diluted" else sign * v / scale
                            put(ws, target, v, c.value, field, f"{kind}, {unit}")
                    continue
                if not (key or field):
                    continue
                target = _value_cell(ws, c)
                if target is None or years and field:
                    continue
                right = ws.cell(row=c.row, column=target.column + 1).value
                money = key in ("shares", "net_debt") or not key
                if money and (_number(right) or _formula(right)):
                    continue                             # one of several columns whose heading is unknown
                if not key and field not in ("total_debt", "cash", "cash_equivalents") and target.value is None:
                    continue
                over = [ws.cell(row=r, column=target.column).value for r in range(1, c.row)]
                if target.value is None and any(isinstance(v, str) and QUARTER_RE.match(v.strip().lower()) for v in over):
                    continue                             # the first column is a quarter, not "now"
                v = scalars.get(key) if key else latest.get(field)
                if money and v is not None:
                    if key == "shares" and _number(target.value) and target.value >= 1e7:
                        scale, unit = 1.0, "shares"      # counted one by one, whatever the sheet's units
                    v = sign * v / (1 if field == "eps_diluted" else scale)
                kind = "from your assumptions" if inputs and key in ("growth", "tax") else unit if money else "latest"
                put(ws, target, v, c.value, key or field, kind)

    left = _left_over(wb, written, headers) if written else []
    _report(wb, t, written, left)
    out = io.BytesIO()
    wb.save(out)
    wanted = ["revenue", "operating_income", "net_income", "d_and_a", "capex", "price", "shares", "beta",
              "risk_free", "total_debt", "cash"]
    notes = []
    if left:
        names = list(dict.fromkeys(x["label"].rstrip(" =:") for x in left))
        notes.append(f"{sum(x['count'] for x in left)} numbers that came with your template are still in it, so its "
                     f"result can mix two companies until you replace them. They include: {'; '.join(names[:5])}. "
                     f"All of them are listed on the sheet '{REPORT_SHEET}'.")
    if written and (lost := _lost(data, out.getvalue())):
        notes.append(f"Missing from the filled copy: {', '.join(lost)}. Your original file is unchanged.")
    return out.getvalue(), {"written": written, "missing": [w for w in wanted if w not in found], "notes": notes,
                            "from_inputs": sum("your assumptions" in w["kind"] for w in written)}


def _row_years(ws, c, headers, single) -> dict[int, int] | None:
    """The year columns this label's row belongs to, from the nearest header above, or None when another
    label stands between them. single: the label may also be a lone value, such as Debt."""
    r = max((r for r, ys in headers.items() if r < c.row and min(ys) > c.column and c.row - r <= 150), default=None)
    if r is None:
        return None
    first = min(headers[r])
    for k in range(c.column + 1, first):
        v = ws.cell(row=c.row, column=k).value
        if isinstance(v, str) and not UNIT_TEXT.match(_norm(v)) or single and v is not None and not isinstance(v, str):
            return None
    if single:
        cells = [ws.cell(row=c.row, column=k).value for k in sorted(headers[r])]
        if len(cells) > 2 and _number(cells[0]) and all(v is None for v in cells[1:]):
            return None
    return headers[r]


def _forecast(revenue, inputs, last_year) -> dict[int, dict]:
    """Line items of the forecast years, worked out from the assumptions as the DCF model does."""
    out = {}
    for i in range(5):
        x = {k: v[i] for k, v in inputs.items()}
        revenue *= 1 + x["growth"]
        ebit = revenue * (1 - x["cogs"] - x["sga"] - x["rnd"] - x["other"])
        out[last_year + 1 + i] = {
            "revenue": revenue, "cost_of_revenue": revenue * x["cogs"], "gross_profit": revenue * (1 - x["cogs"]),
            "sga": revenue * x["sga"], "rnd": revenue * x["rnd"], "operating_income": ebit,
            "d_and_a": revenue * x["da"], "ebitda": ebit + revenue * x["da"], "capex": revenue * x["capex"],
            "receivables": revenue * x["receivables"], "inventory": revenue * x["inventory"],
            "prepaid_other": revenue * x["prepaid"], "payables": revenue * x["payables"],
            "accrued": revenue * x["accrued"], "deferred_revenue": revenue * x["deferred"]}
    return out


def _left_over(wb, written, headers) -> list[dict]:
    """Numbers typed in the template that are still there, on the sheets that were filled."""
    mine = {(w["sheet"], w["cell"]) for w in written}
    out = []
    for title in dict.fromkeys(w["sheet"] for w in written):
        ws = wb[title]
        for row in ws.iter_rows(max_row=min(ws.max_row, 600), max_col=min(ws.max_column, 60)):
            if row[0].row in headers[title]:
                continue
            label = None
            for c in row:
                if isinstance(c.value, str) and not c.value.startswith("="):
                    if not UNIT_TEXT.match(_norm(c.value)):
                        label = c.value.strip()
                elif label and _number(c.value) and c.value and (title, c.coordinate) not in mine:
                    if re.match(r"(year|period|time period)", _norm(label)):
                        continue
                    if out and (out[-1]["sheet"], out[-1]["row"], out[-1]["label"]) == (title, c.row, label):
                        out[-1]["count"] += 1
                        out[-1]["last"] = c.coordinate
                    else:
                        out.append({"sheet": title, "row": c.row, "label": label, "count": 1,
                                    "cell": c.coordinate, "last": c.coordinate})
    out.sort(key=lambda x: _norm(x["label"]) not in LOOKUP)              # company figures first
    return out


def _report(wb, t, written, left):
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
    if left:
        r = len(written) + 7
        ws.cell(row=r, column=1, value="Numbers that came with your template and are still in it").font = Font(bold=True)
        for i, x in enumerate(left, r + 1):
            cells = x["cell"] if x["count"] == 1 else f"{x['cell']} to {x['last']}"
            for k, v in enumerate((x["sheet"], cells, x["label"]), 1):
                ws.cell(row=i, column=k, value=v)

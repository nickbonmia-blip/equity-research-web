"""
Research sheets: Summary | Financials | Metrics | Peers.

Design goals: the reader finds the answer in seconds.
  * every sheet opens with a navy title banner and a one-line description
  * Summary leads with headline numbers (price, size, DCF value, upside, multiples)
  * tables: grouped sections, light banding, right-aligned numbers, units in headers
  * colour is used for meaning only: blue = pulled data you can overwrite
    (Financials and the Peers data table), green/red = better/worse than peers
  * every calculated number is a live formula that traces back to Financials / Peers data
"""
from __future__ import annotations

from datetime import date

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.comments import Comment
from openpyxl.drawing.line import LineProperties
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col

from .data import FIELD_LABELS, CompanyData
from .metrics import peer_table, ratio_table, valuation

FONT = "Arial"
NAVY, ACCENT, GREY_TXT = "1F3864", "2E75B6", "595959"
BAND, SECTION, TARGET_FILL, RULE = "F5F7FA", "E4EAF3", "DDEBF7", "C9D3E3"
GOOD, BAD, INPUT_BLUE = "2E7D32", "C62828", "0000FF"
PALETTE = ["2E75B6", "D9433B", "F28C28", "404040", "8FAADC", "2E8B57", "8E44AD", "C9A227"]
MM = 1e6

PCT = '0.0%;(0.0%);"–"'
MULT = '0.0"x";(0.0"x");"–"'
PRICE = '$#,##0.00'
MONEY = '#,##0;(#,##0);"–"'
SHARES = '#,##0.0'
DELTA = '+0.0%;-0.0%;"–"'
THIN = Side(style="thin", color=RULE)

IS = ["revenue", "gross_profit", "operating_income", "ebitda", "d_and_a", "net_income", "eps_diluted"]
BS = ["total_assets", "total_equity", "total_debt", "cash_equivalents", "short_term_investments", "cash"]
CF = ["operating_cash_flow", "capex", "free_cash_flow"]
BOLD_ROWS = {"revenue", "ebitda", "net_income", "free_cash_flow"}

RATIO_GROUPS = [
    ("Growth", [("revenue_growth", "Revenue growth (YoY)")]),
    ("Profitability", [("gross_margin", "Gross margin"), ("operating_margin", "Operating margin"),
                       ("ebitda_margin", "EBITDA margin"), ("net_margin", "Net margin"),
                       ("fcf_margin", "Free cash flow margin")]),
    ("Returns", [("roe", "Return on equity"), ("roa", "Return on assets")]),
    ("Leverage", [("debt_to_equity", "Debt / equity"), ("net_debt_to_ebitda", "Net debt / EBITDA")]),
]
MULT_KEYS = {"debt_to_equity", "net_debt_to_ebitda"}


# --------------------------------------------------------------------------- style helpers
def _f(size=10, bold=False, color="000000", italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


def _cell(ws, ref, value=None, fmt=None, bold=False, color="000000", fill=None, align=None,
          size=10, italic=False):
    c = ws[ref]
    c.value = value
    c.font = _f(size, bold, color, italic)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if align:
        c.alignment = Alignment(horizontal=align, vertical="center")
    return c


def _banner(ws, title, subtitle, last_col):
    for r in (1, 2, 3):
        for j in range(1, last_col + 1):
            ws.cell(row=r, column=j).fill = PatternFill("solid", fgColor=NAVY)
    _cell(ws, "B1", None)
    ws.row_dimensions[1].height = 8
    ws.row_dimensions[2].height = 28
    ws.row_dimensions[3].height = 18
    c = ws["B2"]
    c.value, c.font = title, _f(18, True, "FFFFFF")
    c.alignment = Alignment(vertical="center")
    c = ws["B3"]
    c.value, c.font = subtitle, _f(9, False, "D9E1F2")
    c.alignment = Alignment(vertical="top")
    ws.sheet_view.showGridLines = False


def _head(ws, row, labels, first_col=2, align_first="left"):
    """Column header row: bold, navy text, rule underneath."""
    for j, v in enumerate(labels):
        c = ws.cell(row=row, column=first_col + j, value=v)
        c.font = _f(9, True, NAVY)
        c.alignment = Alignment(horizontal=align_first if j == 0 else "right",
                                vertical="bottom", wrap_text=True)
        c.border = Border(bottom=Side(style="medium", color=NAVY))


def _section(ws, row, text, first_col, last_col):
    for j in range(first_col, last_col + 1):
        c = ws.cell(row=row, column=j)
        c.fill = PatternFill("solid", fgColor=SECTION)
    c = ws.cell(row=row, column=first_col, value=text)
    c.font = _f(9, True, NAVY)


def _band(ws, row, first_col, last_col, on: bool):
    if on:
        for j in range(first_col, last_col + 1):
            ws.cell(row=row, column=j).fill = PatternFill("solid", fgColor=BAND)


def _rule(ws, row, first_col, last_col):
    for j in range(first_col, last_col + 1):
        ws.cell(row=row, column=j).border = Border(top=Side(style="thin", color=NAVY))


def _note(ws, ref, text):
    _cell(ws, ref, text, size=8, italic=True, color=GREY_TXT)


def _finish(ws, widths: dict, freeze=None):
    for k, v in widths.items():
        ws.column_dimensions[k].width = v
    if freeze:
        ws.freeze_panes = freeze
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def _sdiv(a: str, b: str) -> str:
    return f'IF(OR({a}="",{b}="",N({b})=0),"n/a",{a}/{b})'


def _v(x, scale=1.0):
    return None if x is None or pd.isna(x) else float(x) / scale


def _style_chart(ch, title, y_fmt=None, legend=True):
    ch.title = title
    ch.title.overlay = False
    ch.roundedCorners = False
    ch.style = 2
    if legend and ch.legend is not None:
        ch.legend.position = "b"
        ch.legend.overlay = False
    else:
        ch.legend = None
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    if y_fmt:
        ch.y_axis.numFmt = y_fmt
        ch.y_axis.number_format = y_fmt
    ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill="E7E6E6"))
    ch.graphical_properties = GraphicalProperties(ln=LineProperties(noFill=True))
    return ch


def _color_series(ch, colors):
    for s, c in zip(ch.series, colors):
        s.graphicalProperties = GraphicalProperties(solidFill=c)
        s.graphicalProperties.line.solidFill = c


def _panel(ws, top, label, cats, data, bench, fmt, colors=None, single=None, anchor="C",
           width=24.0, rows=10, from_rows=False, values=None, label_col="B"):
    """Slide-style row: navy label box on the left, bar chart with value labels and a
    dashed benchmark line on the right."""
    ws.merge_cells(f"{label_col}{top + 1}:{label_col}{top + rows - 2}")
    box = ws[f"{label_col}{top + 1}"]
    box.value = label
    box.fill = PatternFill("solid", fgColor=NAVY)
    box.font = _f(13, True, "FFFFFF")
    box.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    bar = BarChart()
    bar.type = "col"
    bar.add_data(data, from_rows=from_rows, titles_from_data=False)
    bar.set_categories(cats)
    s = bar.series[0]
    if single:
        s.graphicalProperties = GraphicalProperties(solidFill=single)
        s.graphicalProperties.line.noFill = True
    for i, c in enumerate(colors or []):
        pt = DataPoint(idx=i)
        pt.graphicalProperties = GraphicalProperties(solidFill=c)
        pt.graphicalProperties.line.noFill = True
        s.dPt.append(pt)
    s.dLbls = DataLabelList()
    s.dLbls.showVal = True
    for attr in ("showSerName", "showCatName", "showLegendKey", "showPercent"):
        setattr(s.dLbls, attr, False)
    s.dLbls.numFmt = fmt
    s.dLbls.dLblPos = "outEnd"
    bar.gapWidth = 150

    line = LineChart()
    line.add_data(bench, from_rows=from_rows, titles_from_data=False)
    ls = line.series[0]
    ls.graphicalProperties = GraphicalProperties(ln=LineProperties(prstDash="dash", w=15875,
                                                                   solidFill="7F7F7F"))
    ls.marker.symbol = "none"
    ls.smooth = False
    bar += line
    bar.legend = None
    bar.visible_cells_only = False
    bar.roundedCorners = False
    bar.x_axis.delete = False
    bar.y_axis.delete = True
    bar.y_axis.majorGridlines = None
    vals = [v for v in (values or []) if v is not None and not pd.isna(v)]
    if vals and min(vals) >= 0:
        bar.y_axis.scaling.min = 0
    bar.graphical_properties = GraphicalProperties(ln=LineProperties(noFill=True))
    bar.width, bar.height = width, rows * 0.5
    ws.add_chart(bar, f"{anchor}{top}")
    return top + rows


# --------------------------------------------------------------------------- workbook
def _data_check_sheet(wb, target):
    """Every source side by side for the key line items (see eqr/checks.py)."""
    from .checks import reconcile, sources
    rows = reconcile(target)
    names = list(sources(target))
    idx = wb.sheetnames.index("Peers") + 1 if "Peers" in wb.sheetnames else len(wb.sheetnames)
    ws = wb.create_sheet("Data Check", idx)
    ws.sheet_view.showGridLines = False
    if not rows:
        _banner(ws, f"Data Check: {target.ticker}", "Nothing to compare: only one source has this company's figures.", 8)
        _cell(ws, "B5", "Not cross-checked", bold=True, size=12, color=BAD)
        _note(ws, "B7", f"Source used: {target.source}. Check the key figures against the company's annual report.")
        ws.column_dimensions["A"].width = 2
        ws.column_dimensions["B"].width = 30
        return
    ncol = 2 + len(names) + 5
    last = col(ncol)
    bad = sum(r["status"] == "Check" for r in rows)
    _banner(ws, f"Data Check: {target.ticker}",
            f"Every key figure compared across {len(names)} sources. Red = the figure used in the model is more "
            "than 10% from the median of the other sources: look it up in the 10-K and overwrite it on the "
            "Financials sheet if needed.", ncol)
    _cell(ws, "B5", f"{bad} figure(s) to check" if bad else "All figures agree within 10%", bold=True,
          size=12, color=BAD if bad else GOOD)
    _head(ws, 7, ["Item", "Year"] + names + ["Used in model", "Gap to others", "Sources agreeing", "Status",
                                              "Why it matters"])
    r = 8
    for i, x in enumerate(rows):
        fmt = SHARES if x["field"] == "shares" else MONEY
        _cell(ws, f"B{r}", x["item"])
        _cell(ws, f"C{r}", x["year"], align="right")
        for j, n in enumerate(names):
            v = x["values"].get(n)
            _cell(ws, f"{col(4 + j)}{r}", None if v is None else v / 1e6, fmt, align="right")
        c0 = 4 + len(names)
        _cell(ws, f"{col(c0)}{r}", None if x["used"] is None else x["used"] / 1e6, fmt, align="right", bold=True)
        _cell(ws, f"{col(c0 + 1)}{r}", x["diff"], DELTA, align="right")
        _cell(ws, f"{col(c0 + 2)}{r}", "" if x["agree"] is None else f"{x['agree']} of {x['n_other']}",
              align="right")
        st = x["status"]
        _cell(ws, f"{col(c0 + 3)}{r}", st, bold=st == "Check", align="right",
              color=BAD if st == "Check" else (GOOD if st in ("OK", "Resolved") else GREY_TXT))
        _cell(ws, f"{col(c0 + 4)}{r}", x["why"], size=8, italic=True, color=GREY_TXT)
        _band(ws, r, 2, ncol, i % 2 == 1)
        r += 1
    off = target.source_status or {}
    note = ("$ millions (shares in millions). Small gaps are normal: the sources define some items differently "
            "(e.g. cash including restricted cash, debt including leases). Large gaps usually mean a mis-tagged or "
            "missing SEC figure. 'Resolved' = the SEC figure was wrong and the tool already replaced it. Yahoo debt "
            "is compared excluding leases.")
    if off:
        note += " Not used: " + "; ".join(f"{k} ({v})" for k, v in off.items()) + "."
    _note(ws, f"B{r + 1}", note)
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 9
    for j in range(len(names) + 4):
        ws.column_dimensions[col(4 + j)].width = 13
    ws.column_dimensions[last].width = 46
    ws.freeze_panes = "B8"


def build_workbook(target: CompanyData, peers: list[CompanyData], dcf=None, path: str = "out.xlsx",
                   base_wb=None) -> str:
    """Builds Summary, Financials, Metrics and Peers. If base_wb (a filled DCF template)
    is given, these sheets are added in front of it and the Summary links to its outputs."""
    template = base_wb is not None
    if template:
        wb = base_wb
        ws_sum = wb.create_sheet("Summary", 0)
        ws_fin = wb.create_sheet("Financials", 1)
        ws_met = wb.create_sheet("Metrics", 2)
        ws_peer = wb.create_sheet("Peers", 3)
        wb.active = 0
    else:
        wb = Workbook()
        ws_sum = wb.active
        ws_sum.title = "Summary"
        ws_fin, ws_met, ws_peer = (wb.create_sheet(n) for n in ("Financials", "Metrics", "Peers"))

    cur = target.currency
    years = list(target.financials.index)
    ny = len(years)
    yc = [col(3 + j) for j in range(ny)]          # year columns on Financials / Metrics (C..)
    last_c, first_c = yc[-1], yc[0]
    today = target.price_date or date.today().isoformat()

    # ================================================================ Financials
    ws = ws_fin
    lastcol = 3 + ny
    _banner(ws, f"{target.name} ({target.ticker})",
            f"Historical financials  ·  {cur} millions except per-share data  ·  fiscal years ending "
            f"{target.fy_end or 'n/a'}", lastcol)
    _head(ws, 5, [f"{cur} millions"] + years)
    fin_row, r = {}, 6
    for title, keys in (("Income statement", IS), ("Balance sheet", BS), ("Cash flow", CF)):
        _section(ws, r, title, 2, lastcol - 1)
        r += 1
        for i, k in enumerate(keys):
            fin_row[k] = r
            per_share = k == "eps_diluted"
            label = FIELD_LABELS[k].replace(" ($/share)", "")
            _cell(ws, f"B{r}", ("   " if k not in BOLD_ROWS else "") + label, bold=k in BOLD_ROWS)
            for j, y in enumerate(years):
                f_ = target.financials
                color = INPUT_BLUE
                if k == "short_term_investments":        # total minus cash & equivalents
                    tot, eq = f_.at[y, "cash"], f_.at[y, "cash_equivalents"] if "cash_equivalents" in f_ else np.nan
                    v = _v(max(tot - (eq if pd.notna(eq) else tot), 0.0) if pd.notna(tot) else np.nan, MM)
                elif k == "cash_equivalents":
                    eq = f_.at[y, k] if k in f_ else np.nan
                    v = _v(eq if pd.notna(eq) else f_.at[y, "cash"], MM)
                elif k == "cash":                        # total = the two lines above (live formula)
                    v = f"=N({yc[j]}{fin_row['cash_equivalents']})+N({yc[j]}{fin_row['short_term_investments']})"
                    color = "000000"
                else:
                    v = _v(f_.at[y, k], 1 if per_share else MM)
                _cell(ws, f"{yc[j]}{r}", v, '$0.00;($0.00);"–"' if per_share else MONEY,
                      color=color, bold=k in BOLD_ROWS, align="right")
            _band(ws, r, 2, lastcol - 1, i % 2 == 1)
            r += 1
        r += 1
    L = lambda k: f"Financials!${last_c}${fin_row[k]}"     # latest-year cell

    _section(ws, r, f"Market data (as of {today})", 2, lastcol - 1)
    r += 1
    mkt = [("price", "Share price", target.price, PRICE, True),
           ("shares", "Shares outstanding (mm)", target.shares / MM, SHARES, True),
           ("mcap", "Market capitalization", "=C{price}*C{shares}", MONEY, False),
           ("debt", "Total debt (latest FY)", f"=N({L('total_debt')})", MONEY, False),
           ("cash", "Cash & short-term investments (latest FY)", f"=N({L('cash')})", MONEY, False),
           ("nd", "Net debt", "=C{debt}-C{cash}", MONEY, False),
           ("ev", "Enterprise value", "=C{mcap}+C{nd}", MONEY, False)]
    mrow = {}
    for i, (k, label, val, fmt, is_input) in enumerate(mkt):
        mrow[k] = r + i
    M = {}
    for i, (k, label, val, fmt, is_input) in enumerate(mkt):
        rr = mrow[k]
        if isinstance(val, str):
            val = val.format(**mrow)
        _cell(ws, f"B{rr}", label, bold=k in ("mcap", "ev"))
        _cell(ws, f"C{rr}", val, fmt, color=INPUT_BLUE if is_input else "000000",
              bold=k in ("mcap", "ev"), align="right")
        _band(ws, rr, 2, 3, i % 2 == 1)
        M[k] = f"Financials!$C${rr}"
    r += len(mkt) + 1
    _note(ws, f"B{r}", f"Blue = pulled data (overwrite to correct a figure; every sheet updates). "
                       f"Source: {target.source}")
    _finish(ws, {"A": 2, "B": 34, **{c: 12 for c in yc}}, "C6")

    # ================================================================ Metrics
    ws = ws_met
    _banner(ws, f"{target.name} ({target.ticker})",
            "Key metrics by fiscal year  ·  all values are formulas on the Financials sheet", lastcol)
    _head(ws, 5, ["Metric"] + years)
    F = lambda k, j: f"Financials!{yc[j]}{fin_row[k]}"
    met_row, r = {}, 6
    for title, items in RATIO_GROUPS:
        _section(ws, r, title, 2, lastcol - 1)
        r += 1
        for i, (k, label) in enumerate(items):
            met_row[k] = r
            _cell(ws, f"B{r}", "   " + label)
            for j in range(ny):
                if k == "revenue_growth":
                    if j == 0:
                        _cell(ws, f"{yc[j]}{r}", "–", align="right", color=GREY_TXT)
                        continue
                    p, c_ = F("revenue", j - 1), F("revenue", j)
                    fx = f'=IF(OR({p}="",{c_}="",N({p})=0),"n/a",{c_}/{p}-1)'
                elif k in ("gross_margin", "operating_margin", "ebitda_margin", "net_margin", "fcf_margin"):
                    num = {"gross_margin": "gross_profit", "operating_margin": "operating_income",
                           "ebitda_margin": "ebitda", "net_margin": "net_income",
                           "fcf_margin": "free_cash_flow"}[k]
                    fx = "=" + _sdiv(F(num, j), F("revenue", j))
                elif k == "roe":
                    fx = "=" + _sdiv(F("net_income", j), F("total_equity", j))
                elif k == "roa":
                    fx = "=" + _sdiv(F("net_income", j), F("total_assets", j))
                elif k == "debt_to_equity":
                    fx = "=" + _sdiv(F("total_debt", j), F("total_equity", j))
                else:
                    e = F("ebitda", j)
                    fx = (f'=IF(OR({e}="",N({e})<=0),"n/a",'
                          f'(N({F("total_debt", j)})-N({F("cash", j)}))/{e})')
                _cell(ws, f"{yc[j]}{r}", fx, MULT if k in MULT_KEYS else PCT, align="right")
            _band(ws, r, 2, lastcol - 1, i % 2 == 1)
            r += 1
        r += 1

    v0 = r
    _section(ws, v0, f"Valuation (current price, latest fiscal year)", 2, 3)
    first_rev, last_rev = f"Financials!{first_c}{fin_row['revenue']}", f"Financials!{last_c}{fin_row['revenue']}"
    eps, ni, ebitda = L("eps_diluted"), L("net_income"), L("ebitda")
    val_rows = [
        ("pe", "P/E", f'=IF(N({eps})>0,{M["price"]}/{eps},IF(N({ni})>0,{M["mcap"]}/{ni},"n/a"))', MULT),
        ("ev_ebitda", "EV / EBITDA", f'=IF(N({ebitda})>0,{M["ev"]}/{ebitda},"n/a")', MULT),
        ("ev_revenue", "EV / Revenue", "=" + _sdiv(M["ev"], L("revenue")), MULT),
        ("pb", "Price / Book", f'=IF(N({L("total_equity")})>0,{M["mcap"]}/{L("total_equity")},"n/a")', MULT),
        ("fcf_yield", "Free cash flow yield", "=" + _sdiv(L("free_cash_flow"), M["mcap"]), PCT),
        ("revenue_cagr", f"Revenue CAGR ({years[0]}–{years[-1]})",
         (f'=IF(OR(N({first_rev})<=0,N({last_rev})<=0),"n/a",RATE({ny - 1},0,-{first_rev},{last_rev}))'
          if ny > 1 else "n/a"), PCT),
    ]
    val_row = {}
    for i, (k, label, fx, fmt) in enumerate(val_rows):
        rr = v0 + 1 + i
        val_row[k] = rr
        _cell(ws, f"B{rr}", "   " + label)
        _cell(ws, f"C{rr}", fx, fmt, align="right", bold=True)
        _band(ws, rr, 2, 3, i % 2 == 1)
    r = v0 + len(val_rows) + 2
    _note(ws, f"B{r}", "Multiples show n/a when the denominator is zero or negative. CAGR uses Excel's RATE().")

    # trend panels: one bar per year, dashed line = average across the years shown
    top = r + 3
    _cell(ws, f"B{top - 1}", "Trends", size=14, bold=True, color=NAVY)
    cats = Reference(ws, min_col=3, max_col=2 + ny, min_row=5)
    rt = ratio_table(target)
    helper = 300
    for i, (k, label) in enumerate([x for _, items in RATIO_GROUPS for x in items]):
        hr = helper + i
        for j in range(ny):
            ws[f"{yc[j]}{hr}"].value = f'=IFERROR(AVERAGE(${first_c}${met_row[k]}:${last_c}${met_row[k]}),"")'
        ws.row_dimensions[hr].hidden = True
        top = _panel(ws, top, label, cats, Reference(ws, min_col=3, max_col=2 + ny, min_row=met_row[k]),
                     Reference(ws, min_col=3, max_col=2 + ny, min_row=hr),
                     '0.0"x"' if k in MULT_KEYS else "0.0%", single=ACCENT, anchor="C",
                     width=max(14, 3.6 * ny), from_rows=True, values=list(rt[k]))
    _note(ws, f"B{top}", "Dashed line = average across the years shown.")
    _finish(ws, {"A": 2, "B": 30, **{c: 12 for c in yc}}, "C6")

    # ================================================================ Peers
    ws = ws_peer
    companies = [target, *peers]
    n = len(companies)
    cmp_cols = [("Ticker", None), ("Market cap", MONEY), ("Enterprise value", MONEY),
                ("Revenue growth", PCT), ("Gross margin", PCT), ("Operating margin", PCT),
                ("EBITDA margin", PCT), ("Net margin", PCT), ("ROE", PCT), ("Debt / equity", MULT),
                ("P/E", MULT), ("EV / EBITDA", MULT), ("EV / Revenue", MULT), ("FCF yield", PCT)]
    C0 = 2                                         # comparison table starts in column B
    lastc = C0 + len(cmp_cols) - 1
    _banner(ws, f"Peer comparison: {target.ticker} vs. {', '.join(p.ticker for p in peers) or 'no peers'}",
            f"Latest fiscal year  ·  {cur} millions  ·  prices as of {today}  ·  peers are those used in the WACC",
            lastc + 1)
    ws.column_dimensions["B"].width = 18

    # groups row + headers
    groups = [("", 1), (f"Size ({cur} mm)", 2), ("Growth & profitability", 6), ("Leverage", 1), ("Valuation", 4)]
    gc = C0
    for gname, span in groups:
        if gname:
            ws.merge_cells(start_row=5, start_column=gc, end_row=5, end_column=gc + span - 1)
            c = ws.cell(row=5, column=gc, value=gname)
            c.font = _f(8, True, GREY_TXT)
            c.alignment = Alignment(horizontal="center")
            for j in range(gc, gc + span):
                ws.cell(row=5, column=j).border = Border(bottom=THIN)
        gc += span
    _head(ws, 6, [c for c, _ in cmp_cols], first_col=C0)
    ws.row_dimensions[6].height = 28

    # underlying data table (bottom of sheet) — comparison formulas read from it
    data_cols = ["Ticker", "Price", "Shares (mm)", "Revenue", "Prior-year revenue",
                 "Gross profit", "Operating income", "EBITDA", "Net income", "Diluted EPS",
                 "Equity", "Total debt", "Cash", "Free cash flow"]
    d_top = 8 + n + 3
    panels_rows = 5 * 10 + 3
    d_head = d_top + panels_rows + 2
    dr0 = d_head + 1
    drow = {c_.ticker: dr0 + i for i, c_ in enumerate(companies)}
    DL = {name: col(C0 + i) for i, name in enumerate(data_cols)}

    cmp_r0 = 7
    for i, c_ in enumerate(companies):
        r, s = cmp_r0 + i, drow[c_.ticker]
        D = lambda name: f"{DL[name]}{s}"
        mcap = f"{D('Price')}*{D('Shares (mm)')}"
        fx = [f"={D('Ticker')}", f"={mcap}",
              f"=C{r}+N({D('Total debt')})-N({D('Cash')})",
              f'=IF(OR({D("Prior-year revenue")}="",N({D("Prior-year revenue")})=0),"n/a",{D("Revenue")}/{D("Prior-year revenue")}-1)',
              "=" + _sdiv(D("Gross profit"), D("Revenue")),
              "=" + _sdiv(D("Operating income"), D("Revenue")),
              "=" + _sdiv(D("EBITDA"), D("Revenue")),
              "=" + _sdiv(D("Net income"), D("Revenue")),
              "=" + _sdiv(D("Net income"), D("Equity")),
              "=" + _sdiv(D("Total debt"), D("Equity")),
              f'=IF(N({D("Diluted EPS")})>0,{D("Price")}/{D("Diluted EPS")},IF(N({D("Net income")})>0,C{r}/{D("Net income")},"n/a"))',
              f'=IF(N({D("EBITDA")})>0,D{r}/{D("EBITDA")},"n/a")',
              "=" + _sdiv(f"D{r}", D("Revenue")),
              "=" + _sdiv(D("Free cash flow"), f"C{r}")]
        is_t = i == 0
        for j, (f_, (_, fm)) in enumerate(zip(fx, cmp_cols)):
            _cell(ws, f"{col(C0 + j)}{r}", f_, fm, bold=is_t, fill=TARGET_FILL if is_t else None,
                  align="left" if j == 0 else "right")
        if not is_t:
            _band(ws, r, C0, lastc, i % 2 == 0)
    last_cmp = cmp_r0 + n - 1
    med_r = vs_r = None
    if peers:
        med_r, vs_r = last_cmp + 1, last_cmp + 2
        _cell(ws, f"B{med_r}", "Peer median", bold=True)
        _cell(ws, f"B{vs_r}", f"{target.ticker} vs. median", bold=True, color=NAVY)
        _rule(ws, med_r, C0, lastc)
        for j in range(1, len(cmp_cols)):
            cl, fm = col(C0 + j), cmp_cols[j][1]
            _cell(ws, f"{cl}{med_r}", f'=IFERROR(MEDIAN({cl}{cmp_r0 + 1}:{cl}{last_cmp}),"n/a")', fm,
                  bold=True, align="right")
            pct_like = fm == PCT
            fx = (f'=IF(OR(ISTEXT({cl}{cmp_r0}),ISTEXT({cl}{med_r})),"n/a",{cl}{cmp_r0}-{cl}{med_r})'
                  if pct_like else
                  f'=IF(OR(ISTEXT({cl}{cmp_r0}),ISTEXT({cl}{med_r})),"n/a",IF({cl}{med_r}<=0,"n/a",{cl}{cmp_r0}/{cl}{med_r}-1))')
            _cell(ws, f"{cl}{vs_r}", fx, '+0.0%;-0.0%;"–"', color=NAVY, italic=True, align="right")
        # green/red only where higher is clearly better or worse
        better_high = {"Revenue growth", "Gross margin", "Operating margin", "EBITDA margin",
                       "Net margin", "ROE"}
        for j, (name, _) in enumerate(cmp_cols):
            cl = col(C0 + j)
            ref = f"{cl}{vs_r}"
            if name in better_high or name == "Debt / equity":
                good = f"AND(ISNUMBER({ref}),{ref}{'>' if name != 'Debt / equity' else '<'}0)"
                bad = f"AND(ISNUMBER({ref}),{ref}{'<' if name != 'Debt / equity' else '>'}0)"
                ws.conditional_formatting.add(ref, FormulaRule(formula=[good], font=Font(color=GOOD, bold=True)))
                ws.conditional_formatting.add(ref, FormulaRule(formula=[bad], font=Font(color=BAD, bold=True)))
        _note(ws, f"B{vs_r + 1}", "Median excludes the target. 'vs. median': percentage-point gap for growth, "
                                  "margins and ROE; premium (+) / discount (−) for size, leverage and multiples. "
                                  "Green/red = better/worse than peers (not shown for valuation).")

        # slide-style panels
        top = d_top
        _cell(ws, f"B{top - 1}", "Relative valuation", size=14, bold=True, color=NAVY)
        cats = Reference(ws, min_col=C0, min_row=cmp_r0, max_row=last_cmp)
        colors = [PALETTE[i % len(PALETTE)] for i in range(n)]
        pt = peer_table(target, peers).drop(index="Peer median", errors="ignore")
        snap = {c_.ticker: c_ for c_ in companies}
        pt["ebitda_margin"] = [ratio_table(snap[t]).iloc[-1]["ebitda_margin"] for t in pt.index]
        pt["fcf_yield"] = [valuation(snap[t])["fcf_yield"] for t in pt.index]
        idx = {name: C0 + j for j, (name, _) in enumerate(cmp_cols)}
        panels = [("EBITDA margin", "ebitda_margin", "0.0%"), ("Revenue growth", "revenue_growth", "0.0%"),
                  ("FCF yield", "fcf_yield", "0.0%"), ("EV / EBITDA", "ev_ebitda", '0.0"x"'),
                  ("P/E", "pe", '0.0"x"')]
        h0 = lastc + 3
        for j, (name, key, fmt) in enumerate(panels):
            hc, mc = col(h0 + j), col(idx[name])
            for rr in range(cmp_r0, last_cmp + 1):
                ws[f"{hc}{rr}"].value = f'=IF(ISNUMBER({mc}${med_r}),{mc}${med_r},"")'
            ws.column_dimensions[hc].hidden = True
            top = _panel(ws, top, name, cats, Reference(ws, min_col=idx[name], min_row=cmp_r0, max_row=last_cmp),
                         Reference(ws, min_col=h0 + j, min_row=cmp_r0, max_row=last_cmp), fmt,
                         colors=colors, anchor="C", width=26, values=list(pt[key]))
        _note(ws, f"B{top}", "Dashed line = peer median. Revenue growth = last fiscal year's actual growth.")

    # underlying data table
    _cell(ws, f"B{d_head - 1}", "Underlying data", size=12, bold=True, color=NAVY)
    _head(ws, d_head, data_cols, first_col=C0)
    ws.row_dimensions[d_head].height = 28
    for i, c_ in enumerate(companies):
        r = drow[c_.ticker]
        fin = c_.financials
        l = fin.iloc[-1]
        prior = fin.iloc[-2]["revenue"] if len(fin) > 1 else None
        if i == 0:
            prev_c = yc[-2] if ny > 1 else None
            vals = [c_.ticker, f"={M['price']}", f"=Financials!$C${mrow['shares']}",
                    f"={L('revenue')}", f"=Financials!{prev_c}{fin_row['revenue']}" if prev_c else None,
                    *[f"={L(k)}" for k in ("gross_profit", "operating_income", "ebitda", "net_income",
                                           "eps_diluted", "total_equity", "total_debt", "cash",
                                           "free_cash_flow")]]
            colr = "000000"
        else:
            vals = [c_.ticker, c_.price, c_.shares / MM, _v(l["revenue"], MM), _v(prior, MM),
                    *[_v(l[k], MM) for k in ("gross_profit", "operating_income", "ebitda", "net_income")],
                    _v(l["eps_diluted"]),
                    *[_v(l[k], MM) for k in ("total_equity", "total_debt", "cash", "free_cash_flow")]]
            colr = INPUT_BLUE
        fmts = [None, PRICE, SHARES] + [MONEY] * 6 + ['$0.00'] + [MONEY] * 4
        for j, (v, fm) in enumerate(zip(vals, fmts)):
            _cell(ws, f"{col(C0 + j)}{r}", v, fm, color="000000" if j == 0 else colr,
                  bold=i == 0 and j == 0, align="left" if j == 0 else "right",
                  fill=TARGET_FILL if i == 0 else None)
        if i:
            _band(ws, r, C0, C0 + len(data_cols) - 1, i % 2 == 0)
    _note(ws, f"B{dr0 + n}", f"{target.ticker} links to the Financials sheet; peer figures (blue) are pulled data. "
                             "Sources: " + "; ".join(sorted({p.source.split(':')[0] for p in peers})) if peers
          else "No peers.")
    _finish(ws, {"A": 2, "B": 18, **{col(j): 12.5 for j in range(3, lastc + 2)}}, "C7")

    # ================================================================ Summary
    ws = ws_sum
    _banner(ws, f"{target.name} ({target.ticker})",
            f"Equity research summary  ·  {target.sector}  ·  data as of {today}  ·  {cur}", 13)
    # headline tiles
    o = "'Output Real'"
    tiles = [("Share price", f"={M['price']}", PRICE),
             ("Market cap ($bn)", f"={M['mcap']}/1000", '$#,##0.0'),
             ("Enterprise value ($bn)", f"={M['ev']}/1000", '$#,##0.0'),
             ("DCF value / share", f"={o}!L8" if template else "n/a", PRICE),
             ("Upside to DCF", f'=IFERROR({o}!L8/{M["price"]}-1,"n/a")' if template else "n/a", DELTA),
             ("EV / EBITDA", f"=Metrics!$C${val_row['ev_ebitda']}", MULT),
             ("P/E", f"=Metrics!$C${val_row['pe']}", MULT)]
    tile_cols = ["B", "C", "D", "E", "G", "H", "I"]
    for (label, fx, fmt), cl in zip(tiles, tile_cols):
        for rr in (5, 6):
            ws[f"{cl}{rr}"].fill = PatternFill("solid", fgColor=BAND)
        _cell(ws, f"{cl}5", label.upper(), size=7, bold=True, color=GREY_TXT, align="center", fill=BAND)
        ws[f"{cl}5"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        _cell(ws, f"{cl}6", fx, fmt, size=15, bold=True, color=NAVY, align="center", fill=BAND)
        ws[f"{cl}6"].border = Border(bottom=Side(style="medium", color=ACCENT))
    ws.row_dimensions[5].height = 24
    ws.row_dimensions[6].height = 26
    if template:
        ws.conditional_formatting.add("G6", FormulaRule(formula=["AND(ISNUMBER(G6),G6>0)"], font=Font(color=GOOD, bold=True)))
        ws.conditional_formatting.add("G6", FormulaRule(formula=["AND(ISNUMBER(G6),G6<0)"], font=Font(color=BAD, bold=True)))

    peer_col = {"market_cap": "C", "enterprise_value": "D", "revenue_growth": "E", "gross_margin": "F",
                "operating_margin": "G", "ebitda_margin": "H", "net_margin": "I", "roe": "J",
                "debt_to_equity": "K", "pe": "L", "ev_ebitda": "M", "ev_revenue": "N"}
    ml = lambda k: f"Metrics!${last_c}${met_row[k]}"
    blocks = [
        (f"Operations ({years[-1]})", [
            (f"Revenue ({cur} mm)", f"={L('revenue')}", MONEY, None, None),
            ("Revenue growth (YoY)", f"={ml('revenue_growth')}", PCT, "revenue_growth", "high"),
            (f"Revenue CAGR ({years[0]}–{years[-1]})", f"=Metrics!$C${val_row['revenue_cagr']}", PCT, None, None),
            ("Gross margin", f"={ml('gross_margin')}", PCT, "gross_margin", "high"),
            ("Operating margin", f"={ml('operating_margin')}", PCT, "operating_margin", "high"),
            ("EBITDA margin", f"={ml('ebitda_margin')}", PCT, "ebitda_margin", "high"),
            ("Net margin", f"={ml('net_margin')}", PCT, "net_margin", "high"),
            ("Return on equity", f"={ml('roe')}", PCT, "roe", "high"),
            ("Debt / equity", f"={ml('debt_to_equity')}", MULT, "debt_to_equity", "low"),
            ("Net debt / EBITDA", f"={ml('net_debt_to_ebitda')}", MULT, None, None),
        ]),
        ("Valuation (current)", [
            ("P/E", f"=Metrics!$C${val_row['pe']}", MULT, "pe", None),
            ("EV / EBITDA", f"=Metrics!$C${val_row['ev_ebitda']}", MULT, "ev_ebitda", None),
            ("EV / Revenue", f"=Metrics!$C${val_row['ev_revenue']}", MULT, "ev_revenue", None),
            ("Free cash flow yield", f"=Metrics!$C${val_row['fcf_yield']}", PCT, None, None),
        ]),
    ]
    if template:
        blocks.append(("DCF model, live (case selected on Output Real)", [
            ("Case shown", f"={o}!B6", "General", None, None),
            ("Implied price: exit multiple", f"={o}!C33", PRICE, None, None),
            ("Implied price: perpetuity growth", f"={o}!L33", PRICE, None, None),
            ("Implied price: blended", f"={o}!L8", PRICE, None, None),
            ("WACC", f"={o}!G7", PCT, None, None),
            ("Exit multiple (EV / EBITDA)", f"={o}!C21", MULT, None, None),
            ("Perpetuity growth", f"={o}!L21", PCT, None, None),
        ]))
    r = 8
    _head(ws, r, ["", target.ticker] + (["Peer median", "vs. peers"] if peers else []))
    r += 1
    for title, items in blocks:
        _section(ws, r, title, 2, 5 if peers else 3)
        r += 1
        for i, (label, fx, fmt, pkey, better) in enumerate(items):
            _cell(ws, f"B{r}", "   " + label)
            _cell(ws, f"C{r}", fx, fmt, bold=True, align="right")
            if peers and pkey and med_r:
                pc = peer_col[pkey]
                _cell(ws, f"D{r}", f"=Peers!{pc}{med_r}", fmt, align="right", color=GREY_TXT)
                _cell(ws, f"E{r}", f"=Peers!{pc}{vs_r}", '+0.0%;-0.0%;"–"', align="right")
                if better:
                    g, b = (">", "<") if better == "high" else ("<", ">")
                    ref = f"E{r}"
                    ws.conditional_formatting.add(ref, FormulaRule(formula=[f"AND(ISNUMBER({ref}),{ref}{g}0)"], font=Font(color=GOOD, bold=True)))
                    ws.conditional_formatting.add(ref, FormulaRule(formula=[f"AND(ISNUMBER({ref}),{ref}{b}0)"], font=Font(color=BAD, bold=True)))
            _band(ws, r, 2, 5 if peers else 3, i % 2 == 1)
            r += 1
        r += 1
    _note(ws, f"B{r}", "Green/red = better/worse than the peer median. Every figure is a live formula; "
                       "sources and assumptions are on the 'Assumption Sources' sheet." if template else
          "Every figure is a live formula.")

    # charts (right side)
    cats = Reference(ws_fin, min_col=3, max_col=2 + ny, min_row=5)
    bar = BarChart()
    bar.type = "col"
    for k in ("revenue", "ebitda", "free_cash_flow"):
        bar.add_data(Reference(ws_fin, min_col=2, max_col=2 + ny, min_row=fin_row[k]),
                     from_rows=True, titles_from_data=True)
    bar.set_categories(cats)
    _style_chart(bar, f"Revenue, EBITDA & FCF ({cur} mm)", "#,##0")
    _color_series(bar, [NAVY, ACCENT, "A6A6A6"])
    bar.gapWidth = 80
    bar.width, bar.height = 17, 7.5
    ws.add_chart(bar, "G8")

    line = LineChart()
    for k in ("gross_margin", "operating_margin", "net_margin"):
        line.add_data(Reference(ws_met, min_col=2, max_col=2 + ny, min_row=met_row[k]),
                      from_rows=True, titles_from_data=True)
    line.set_categories(Reference(ws_met, min_col=3, max_col=2 + ny, min_row=5))
    _style_chart(line, "Margins", "0%")
    _color_series(line, [NAVY, ACCENT, "A6A6A6"])
    for s in line.series:
        s.smooth = False
        s.graphicalProperties.line.width = 28575
        s.marker.symbol = "circle"
        s.marker.size = 5
    line.width, line.height = 17, 7.5
    ws.add_chart(line, "G24")
    _finish(ws, {"A": 2, "B": 32, "C": 13, "D": 13, "E": 13, "F": 3, "G": 13, "H": 13, "I": 13, "J": 13})

    # sheet tab colours: research sheets navy
    for s in (ws_sum, ws_fin, ws_met, ws_peer):
        s.sheet_properties.tabColor = NAVY
    _data_check_sheet(wb, target)
    wb.save(path)
    return path


"""
Fills the DCF template (eqr/templates/dcf_model.xlsx) with pulled data.

The tool writes historical figures, share and option data, net debt, interest
expense and the market inputs. Projection assumptions come only from the user
(write_inputs).

Units follow the template: Revenue / COGS / CapEx / Treasury in $,
Working Capital Build in $ millions, WACC in $ millions.
"""
from __future__ import annotations

import csv
import os
from calendar import monthrange
from dataclasses import dataclass
from datetime import date

import pandas as pd
from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, PatternFill

from . import forecast as fc
from .data import CompanyData
from .market import (DAMODARAN_ERP, DAMODARAN_ERP_NOTE, ExitMultiple, PeerCheck, blume,
                     check_peer, ev_ebitda, exit_multiple)

TEMPLATE = os.path.join(os.path.dirname(__file__), "templates", "dcf_model.xlsx")
HIST = list("CDEFGH")          # 6 historical columns, H = latest fiscal year
PROJ = list("IJKLM")           # 5 projection years
MAX_SEGMENTS = 8
SEG_ROW0, REPORTED_ROW = 7, 16
MM = 1e6
FONT = "Arial"


@dataclass
class TemplateAssumptions:
    risk_free: float = 0.045
    risk_free_note: str = "default"
    market_risk_premium: float = DAMODARAN_ERP
    perpetuity_growth: float = 0.025
    exit_multiple: float | None = None          # None = median EV/EBITDA of the WACC peers


# --------------------------------------------------------------------------- segments
def load_segments_csv(path: str) -> dict[str, dict[int, float]]:
    """CSV: first column = segment name, other columns = fiscal years
    (e.g. 2023 or FY2023), values in $ millions from the 10-K segment note."""
    out: dict[str, dict[int, float]] = {}
    with open(path, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.reader(f))
    years = [int(str(h).upper().replace("FY", "").strip()) for h in rows[0][1:]]
    for r in rows[1:]:
        if not r or not r[0].strip():
            continue
        out[r[0].strip()] = {y: float(v.replace(",", "")) for y, v in zip(years, r[1:]) if v.strip()}
    return out


def _validate_segments(segments):
    if not segments:
        return None
    if len(segments) > MAX_SEGMENTS:
        raise ValueError(f"The template has room for {MAX_SEGMENTS} segments; got {len(segments)}. "
                         "Combine the smallest ones into 'Other'.")
    return {str(k): {int(str(y).upper().replace("FY", "")): float(v) for y, v in d.items()}
            for k, d in segments.items()}


# --------------------------------------------------------------------------- helpers
def _yr(label) -> int:
    return int(str(label).upper().replace("FY", ""))


def _put(ws, ref, value, note=None):
    ws[ref].value = value
    if note:
        ws[ref].comment = Comment(note, "eqr")


def _nz(x):
    return None if x is None or pd.isna(x) else float(x)


def _by_year(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.index = [_yr(y) for y in df.index]
    return df.sort_index()


def _cost_lines(f: pd.DataFrame):
    """Cost of revenue, SG&A, R&D and a residual 'other operating costs', reconciled so that
    revenue - all four = reported operating income (EBIT) in every year.
    Cost of revenue is taken as revenue - gross profit when the SEC cost tag covers only part of
    the costs (e.g. UnitedHealth tags pharmacy 'cost of products' but not medical costs)."""
    rev, gp, ebit = f["revenue"], f["gross_profit"], f["operating_income"]
    cogs = f["cost_of_revenue"].copy()
    gp_cogs = rev - gp
    partial = gp.notna() & (cogs.isna() | ((gp_cogs - cogs).abs() > 0.02 * rev))
    cogs = cogs.where(~partial, gp_cogs)
    rnd = f["rnd"].fillna(0)
    sga = f["sga"].where(f["sga"].notna(), rev - cogs.fillna(0) - ebit - rnd)
    other = (rev - cogs.fillna(0) - sga - rnd - ebit).where(ebit.notna(), 0.0)
    return cogs, sga, rnd, other


# --------------------------------------------------------------------------- main
def fill_template(target: CompanyData, peers: list, out_path: str | None = None,
                  segments: dict | None = None, assumptions: TemplateAssumptions | None = None,
                  template_path: str = TEMPLATE, wb=None, exit_mult: ExitMultiple | None = None,
                  investments_as_cash: bool = True):
    """peers: list of PeerCheck (from market.select_peers) or CompanyData.
    Returns the filled openpyxl workbook (saved to out_path if given)."""
    a = assumptions or TemplateAssumptions()
    segments = _validate_segments(segments)
    checks = [p if isinstance(p, PeerCheck) else check_peer(p, "user") for p in peers]
    used = [c for c in checks if c.used]
    wb = wb or load_workbook(template_path)
    src = target.source
    sources: list[tuple[str, str, str]] = []          # (input, value, rule)

    f = _by_year(target.financials)
    h = _by_year(target.history if target.history is not None else target.financials)
    last = f.index[-1]
    col_of = {last - 5 + i: c for i, c in enumerate(HIST)}
    f = f.loc[[y for y in f.index if y in col_of]]
    rev = f["revenue"]

    # ---------------- Cover
    cv = wb["Cover"]
    _put(cv, "B2", f"{target.name} ({target.ticker})")
    _put(cv, "D4", date.today())
    if target.fy_end:
        _put(cv, "D6", date.fromisoformat(target.fy_end))
    _put(cv, "D8", target.price, f"Share price at data pull, {target.price_date or date.today().isoformat()}. {src}")
    wb["Output Real"]["B2"].value = f"{target.name} ({target.ticker})"

    # ---------------- Revenue Build: history + growth (blend rule)
    rb = wb["Revenue Build"]
    rb["C6"].value = last - 5
    seg_names = list(segments) if segments else ["Total revenue"]
    for i in range(MAX_SEGMENTS):
        r = SEG_ROW0 + i
        rb[f"B{r}"].value = seg_names[i] if i < len(seg_names) else f"Segment {i + 1}"
        for c in HIST:
            rb[f"{c}{r}"].value = None
    for y, c in col_of.items():
        rb[f"{c}{REPORTED_ROW}"].value = _nz(rev.get(y))
        if segments:
            for i, name in enumerate(seg_names):
                v = segments[name].get(y)
                rb[f"{c}{SEG_ROW0 + i}"].value = v * MM if v is not None else None
        else:
            rb[f"{c}{SEG_ROW0}"].value = _nz(rev.get(y))
    rb[f"B{REPORTED_ROW}"].comment = Comment(f"Total revenue from filings. {src}", "eqr")
    # ---------------- COGS & OpEx
    co = wb["COGS & OpEx Build"]
    cogs, sga, rnd, other = _cost_lines(f)
    tax_r, tax_note = fc.tax_rate(h["tax_expense"], h["pretax_income"])
    eff_hist = (f["tax_expense"] / f["pretax_income"]).where(f["pretax_income"] > 0).clip(0, 0.35)
    for y, c in col_of.items():
        if y not in f.index:
            continue
        _put(co, f"{c}10", _nz(cogs.get(y)))
        _put(co, f"{c}13", _nz(sga.get(y)))
        _put(co, f"{c}14", _nz(rnd.get(y)) or 0.0)
        _put(co, f"{c}15", _nz(other.get(y)) or 0.0)
        er = eff_hist.get(y)
        _put(co, f"{c}18", float(f.at[y, "operating_income"]) * (fc.TAX_FALLBACK if pd.isna(er) else er)
             if pd.notna(f.at[y, "operating_income"]) else None)
    co["B15"].comment = Comment("Residual: revenue - cost of revenue - SG&A - R&D - reported operating "
                                "income, so the model's EBIT matches reported EBIT every year.", "eqr")
    # ---------------- CapEx & D&A
    cx = wb["CapEx & D&A Build"]
    for y, c in col_of.items():
        if y in f.index:
            _put(cx, f"{c}10", _nz(f.at[y, "capex"]))
            _put(cx, f"{c}11", _nz(f.at[y, "d_and_a"]))
    # ---------------- Working Capital ($mm)
    wc = wb["Working Capital Build"]
    wc_map = {11: (None, "Cash (operating)"), 12: ("receivables", "Receivables"),
              13: ("inventory", "Inventory"), 14: ("prepaid_other", "Prepaid & other"),
              18: ("payables", "Payables"), 19: ("accrued", "Accrued liabilities"),
              20: ("deferred_revenue", "Deferred revenue"), 21: (None, "Other current liabilities")}
    for y, c in col_of.items():
        if y not in f.index:
            continue
        for row, (fld, _) in wc_map.items():
            wc[f"{c}{row}"].value = 0.0 if fld is None else (_nz(f.at[y, fld]) or 0.0) / MM
    wc["B11"].comment = Comment("Set to 0: cash is non-operating and enters the valuation "
                                "through net debt (Treasury Analysis).", "eqr")
    # ---------------- Treasury Analysis
    tr = wb["Treasury Analysis"]
    l = target.latest()
    opt = target.options or {}
    _put(tr, "C3", target.shares, f"Basic shares outstanding. {src}")
    _put(tr, "C11", _nz(l["total_debt"]) or 0.0, f"Total debt, latest fiscal year. {src}")
    cash_tot = _nz(l["cash"]) or 0.0
    cash_eq = _nz(l.get("cash_equivalents")) if pd.notna(l.get("cash_equivalents")) else cash_tot
    _put(tr, "C16", cash_eq, f"Cash and cash equivalents, latest 10-K balance sheet. {src}")
    _put(tr, "C17", max(cash_tot - cash_eq, 0.0),
         "Short-term investments / marketable securities, latest 10-K balance sheet (cash & short-term "
         f"investments minus cash & equivalents). Check the 10-K note: some companies include equity stakes. {src}")
    tr["C18"].value = "Yes" if investments_as_cash else "No"
    missing = "Not tagged in SEC data: enter from the 10-K stock-compensation note."
    for ref, key in (("E4", "options_outstanding"), ("F4", "options_strike"), ("C10", "rsus_unvested")):
        v = opt.get(key)
        _put(tr, ref, v if v is not None else 0, f"SEC XBRL, latest 10-K. {src}" if v is not None else missing)
    # Fallback when RSUs are not tagged: the company's own reported dilution (diluted - basic weighted
    # shares, latest 10-K) minus what the options already add, so nothing is counted twice.
    dil = opt.get("dilutive_shares")
    if opt.get("rsus_unvested") is None and dil:
        o_n, o_k = opt.get("options_outstanding") or 0.0, opt.get("options_strike") or 0.0
        net_opt = o_n - o_n * o_k / target.price if (o_n and o_k < target.price) else 0.0
        other = max(dil - net_opt, 0.0)
        _put(tr, "C10", other, "RSUs not tagged in SEC data. Used the dilution the company reports instead: "
             f"diluted minus basic weighted-average shares in the latest 10-K ({dil / 1e6:,.1f}mm), less the net "
             f"shares from options above ({net_opt / 1e6:,.1f}mm). Overwrite with the 10-K RSU count if you have it.")

    # ---------------- WACC
    wa = wb["WACC"]
    _put(wa, "I3", a.risk_free, f"Risk-free rate: {a.risk_free_note}")
    _put(wa, "I4", a.market_risk_premium, f"Market risk premium: {DAMODARAN_ERP_NOTE}")
    ie = _nz(l["interest_expense"]) if "interest_expense" in l.index else None
    _put(wa, "M6", abs(ie) if ie else None,
         "Interest expense, latest fiscal year." if ie else
         "No interest expense in the data: cost of debt falls back to risk-free + spread.")
    wa["B4"].value = target.ticker
    wa["D4"].value = round(tax_r, 4)
    wa["E4"].value = round(blume(target.beta), 4) if target.beta else None
    for i in range(5):
        r = 5 + i
        for c in "BCDE":
            wa[f"{c}{r}"].value = None
        if i < len(used):
            pc = used[i]
            p = pc.company
            pt, _ = fc.tax_rate(_by_year(p.history if p.history is not None else p.financials)["tax_expense"],
                                _by_year(p.history if p.history is not None else p.financials)["pretax_income"])
            wa[f"B{r}"].value = p.ticker + (" (auto)" if pc.origin == "auto" else "")
            wa[f"C{r}"].value = round(pc.de, 4)
            wa[f"D{r}"].value = round(pt, 4)
            wa[f"E{r}"].value = round(pc.adj_beta, 4)
    if len(used) >= 3:
        wa["F10"].value = '=IFERROR(MEDIAN(F5:F9),"")'
        beta_rule = f"median of {len(used)} peers' asset betas, relevered at {target.ticker}'s D/E"
    elif len(used) >= 1:
        wa["F10"].value = '=IFERROR(AVERAGE(MEDIAN(F5:F9),F4),"")'
        wa["F10"].comment = Comment(f"Only {len(used)} valid peer(s): peer median blended 50/50 "
                                    f"with {target.ticker}'s own asset beta. Less reliable.", "eqr")
        beta_rule = f"ONLY {len(used)} valid peer(s): peer median blended 50/50 with own beta"
    else:
        wa["F10"].value = '=IFERROR(F4,"")'
        wa["F10"].comment = Comment(f"No valid peers: {target.ticker}'s own beta used.", "eqr")
        beta_rule = "NO valid peers: company's own beta"
    sources += [("Risk-free rate", f"{a.risk_free:.2%}", a.risk_free_note),
                ("Market risk premium", f"{a.market_risk_premium:.2%}", DAMODARAN_ERP_NOTE),
                ("Beta", "see WACC sheet", beta_rule + "; Blume-adjusted (2/3 raw + 1/3)"),
                ("Cost of debt", "see WACC M7", "interest expense / total debt (1-15%); "
                 "fallback risk-free + spread")]

    # ---------------- Output Real: exit multiple and perpetuity growth
    o = wb["Output Real"]
    em = exit_mult or exit_multiple(target, [c.company for c in used], a.exit_multiple)
    if a.exit_multiple:
        _put(o, "K5", a.exit_multiple, "Exit multiple: user input (cap not applied).")
    _put(o, "K10", round(em.value, 2), f"Peer median exit multiple: {em.source}.")
    pgr = min(a.perpetuity_growth, a.risk_free)
    _put(o, "L5", pgr)
    o["L5"].comment = Comment("Perpetuity growth: industry convention 2.5%, capped at the risk-free rate.", "eqr")
    sources += [("Exit multiple (EV/EBITDA)",
                 "user input" if a.exit_multiple else f"min(peer median {em.value:.1f}x, cap) - see Output Real K5",
                 "user input" if a.exit_multiple else
                 "lower of the " + em.source + " and the multiple that implies 3% perpetual growth "
                 "(Output Real K11-K12), so the exit multiple never assumes more long-run growth than 3%"),
                ("Perpetuity growth", f"{pgr:.1%}", "industry convention 2.5%, capped at the risk-free rate")]

    _sources_sheet(wb, target, sources)
    _peer_sheet(wb, target, checks)
    if out_path:
        wb.save(out_path)
    return wb


def _header(ws, row, values):
    for j, v in enumerate(values, 1):
        c = ws.cell(row=row, column=j, value=v)
        c.font = Font(name=FONT, bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F3864")


def _sources_sheet(wb, target, sources):
    if "Assumption Sources" in wb.sheetnames:
        del wb["Assumption Sources"]
    ws = wb.create_sheet("Assumption Sources")
    ws["A1"].value = f"{target.ticker}: where the market inputs come from"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3864")
    ws["A2"].value = "Projection assumptions are your own inputs (yellow cells). These are the market inputs."
    ws["A2"].font = Font(name=FONT, italic=True, size=9, color="595959")
    _header(ws, 4, ["Input", "Value", "Rule / source"])
    for i, (a, b, c) in enumerate(sources, 5):
        for j, v in enumerate((a, b, c), 1):
            cell = ws.cell(row=i, column=j, value=v)
            cell.font = Font(name=FONT, bold=(j == 1), color="C00000" if "OUTLIER" in str(c)
                             or "ONLY" in str(c) or "NO valid" in str(c) else "000000")
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    for colw, letter in ((34, "A"), (30, "B"), (90, "C")):
        ws.column_dimensions[letter].width = colw


def _peer_sheet(wb, target, checks):
    if "Peer Selection" in wb.sheetnames:
        del wb["Peer Selection"]
    ws = wb.create_sheet("Peer Selection")
    ws["A1"].value = f"{target.ticker}: peers used for beta"
    ws["A1"].font = Font(name=FONT, bold=True, size=14, color="1F3864")
    ws["A2"].value = (f"{target.ticker} SEC industry code: {target.sic or 'n/a'} "
                      f"({target.sic_desc or 'n/a'}). Peers are the ones you entered, or "
                      "same-industry companies closest in size if you entered none (see 'Chosen by'). 3-5 valid peers "
                      "recommended. Valid = US-headquartered, beta 0.1-2.5. "
                      "The exit multiple is the median EV/EBITDA of the peers used.")
    ws["A2"].font = Font(name=FONT, italic=True, size=9, color="595959")
    _header(ws, 4, ["Ticker", "Company", "Chosen by", "Revenue ($mm)", "Raw beta",
                    "Adjusted beta", "Debt / equity", "EV / EBITDA", "Used?", "Reason"])
    for i, c in enumerate(checks, 5):
        vals = [c.company.ticker, c.company.name, "you" if c.origin == "user" else f"auto ({c.found_by or 'same industry'}, closest size)",
                float(c.company.latest()["revenue"]) / MM, c.raw_beta, c.adj_beta, c.de,
                ev_ebitda(c.company), "Yes" if c.used else "No", c.reason]
        fmts = [None, None, None, "#,##0", "0.00", "0.00", "0.00", '0.0"x"', None, None]
        for j, (v, fm) in enumerate(zip(vals, fmts), 1):
            cell = ws.cell(row=i, column=j, value=v)
            cell.font = Font(name=FONT, color="000000" if c.used else "C00000")
            if fm:
                cell.number_format = fm
    for letter, wdt in zip("ABCDEFGHIJ", (10, 30, 30, 14, 10, 13, 13, 12, 8, 34)):
        ws.column_dimensions[letter].width = wdt


# --------------------------------------------------------------------------- preview
def _yearfrac_30360(d1: date, d2: date) -> float:
    """Excel YEARFRAC basis 0 (US 30/360)."""
    d1, d2 = min(d1, d2), max(d1, d2)
    a, b = d1.day, d2.day
    if a == 31:
        a = 30
    if b == 31 and a >= 30:
        b = 30
    return ((d2.year - d1.year) * 360 + (d2.month - d1.month) * 30 + (b - a)) / 360


# rows of the yellow input cells: (sheet, row)
INPUT_ROWS = {
    "growth": ("Revenue Build", 30), "cogs": ("COGS & OpEx Build", 31), "sga": ("COGS & OpEx Build", 33),
    "rnd": ("COGS & OpEx Build", 34), "other": ("COGS & OpEx Build", 35), "tax": ("COGS & OpEx Build", 37),
    "capex": ("CapEx & D&A Build", 21), "da": ("CapEx & D&A Build", 22),
    "receivables": ("Working Capital Build", 46), "inventory": ("Working Capital Build", 47),
    "prepaid": ("Working Capital Build", 48), "payables": ("Working Capital Build", 52),
    "accrued": ("Working Capital Build", 53), "deferred": ("Working Capital Build", 54),
}
ZERO_ROWS = (("Working Capital Build", 45), ("Working Capital Build", 55))   # operating cash, other


def write_inputs(wb, inputs: dict[str, list[float]]):
    """inputs: {key: [5 decimals]} for every key in INPUT_ROWS. None leaves that cell empty."""
    for key, (sheet, row) in INPUT_ROWS.items():
        for col, v in zip(PROJ, inputs[key]):
            if v is not None:
                wb[sheet][f"{col}{row}"].value = v
    if all(v is None for row in inputs.values() for v in row):
        return                  # nothing typed: no assumptions in the file at all
    for sheet, row in ZERO_ROWS:
        for col in PROJ:
            wb[sheet][f"{col}{row}"].value = 0.0


def preview_valuation(wb) -> dict:
    """Valuation computed in Python from the filled workbook; mirrors the template's formulas."""
    import statistics

    def g(sh, a):
        v = wb[sh][a].value
        return 0.0 if v in (None, "") or isinstance(v, str) else float(v)

    P = list("IJKLM")
    WC = "Working Capital Build"

    def row(key, t):
        sheet, r = INPUT_ROWS[key]
        return g(sheet, f"{P[t]}{r}")

    base_rev = g("Revenue Build", "H7")
    rev = []
    for t in range(5):
        base_rev *= 1 + row("growth", t)
        rev.append(base_rev)
    ebit = [rev[t] * (1 - row("cogs", t) - row("sga", t) - row("rnd", t) - row("other", t)) for t in range(5)]
    nopat = [ebit[t] * (1 - row("tax", t)) for t in range(5)]
    da = [rev[t] * row("da", t) for t in range(5)]
    capex = [rev[t] * row("capex", t) for t in range(5)]
    hist_nowc = (sum(g(WC, f"H{r}") for r in (11, 12, 13, 14)) - sum(g(WC, f"H{r}") for r in (18, 19, 20, 21))) * MM
    nowc = [rev[t] * (row("receivables", t) + row("inventory", t) + row("prepaid", t)
                      - row("payables", t) - row("accrued", t) - row("deferred", t)) for t in range(5)]
    dn = [nowc[0] - hist_nowc] + [nowc[t] - nowc[t - 1] for t in range(1, 5)]
    ufcf = [da[t] + nopat[t] - capex[t] - dn[t] for t in range(5)]
    ebitda = [ebit[t] + da[t] for t in range(5)]

    T = "Treasury Analysis"
    price, sh = g("Cover", "D8"), g(T, "C3")
    opts, strike, rsus = g(T, "E4"), g(T, "F4"), g(T, "C10")
    net_opt = opts - opts * strike / price if (opts > 0 and strike < price and price) else 0.0
    fdso = sh + net_opt + rsus
    debt = g(T, "C11")
    cash = g(T, "C16") + (g(T, "C17") if wb[T]["C18"].value == "Yes" else 0.0)
    mve, mvd = price * fdso / MM, debt / MM
    de = mvd / mve if mve else 0.0
    t_ = g("WACC", "D4")

    def asset_beta(r):
        return g("WACC", f"E{r}") / (1 + (1 - g("WACC", f"D{r}")) * (de if r == 4 else g("WACC", f"C{r}")))

    peer_rows = [r for r in range(5, 10) if wb["WACC"][f"E{r}"].value not in (None, "")]
    f10 = str(wb["WACC"]["F10"].value)
    own = asset_beta(4) if wb["WACC"]["E4"].value not in (None, "") else None
    pm = statistics.median([asset_beta(r) for r in peer_rows]) if peer_rows else None
    if "AVERAGE" in f10 and pm is not None and own is not None:
        ab = (pm + own) / 2
    elif "MEDIAN" in f10 and pm is not None:
        ab = pm
    else:
        ab = own or 0.0
    beta = ab * (1 + (1 - t_) * de)
    rf, mrp = g("WACC", "I3"), g("WACC", "I4")
    ke = rf + mrp * beta
    interest = g("WACC", "M6")
    rd = (min(max(interest / debt, g("WACC", "M9")), g("WACC", "M10")) if interest > 0 and debt > 0
          else rf + g("WACC", "M4"))
    kd = rd * (1 - t_)
    wd = mvd / (mvd + mve) if (mvd + mve) else 0.0
    wacc = wd * kd + (1 - wd) * ke

    vd, fy = wb["Cover"]["D4"].value, wb["Cover"]["D6"].value
    vd = vd.date() if hasattr(vd, "date") else vd
    fy = fy.date() if hasattr(fy, "date") else fy
    nxt = date(fy.year + 1, fy.month, min(fy.day, monthrange(fy.year + 1, fy.month)[1]))
    p0 = _yearfrac_30360(vd, nxt)
    per = [p0 + i for i in range(5)]
    mid = [p0 / 2] + [per[i] - 0.5 for i in range(1, 5)]
    pv = sum(ufcf[i] / (1 + wacc) ** mid[i] for i in range(5))

    O = "Output Real"
    pgr, gmax = g(O, "L5"), g(O, "K12")
    gcap = max(capex[-1] - da[-1], 0.0)                         # growth capex in the final year
    g_last = rev[-1] / rev[-2] - 1 if rev[-2] else 0.0
    norm = lambda g_: (ufcf[-1] + dn[-1] - nowc[-1] * g_ / (1 + g_)     # terminal FCF at long-run growth
                       + gcap * (1 - g_ / max(g_last, g_)))
    cap = norm(gmax) * (1 + gmax) / (wacc - gmax) / ebitda[-1] if ebitda[-1] else 0.0
    peer_med = g(O, "K10")
    k5 = wb[O]["K5"].value
    mult = float(k5) if isinstance(k5, (int, float)) else (min(peer_med, cap) if peer_med > 0 else cap)
    tv_e = ebitda[-1] * mult
    ev_e = pv + tv_e / (1 + wacc) ** per[-1]
    ev_p = pv + norm(pgr) * (1 + pgr) / (wacc - pgr) / (1 + wacc) ** mid[-1]

    nd = debt - cash + g(O, "C29") + g(O, "C30")
    shares = fdso
    pe, pp = (ev_e - nd) / shares, (ev_p - nd) / shares
    fT = norm(pgr)
    implied_g = (wacc * tv_e - fT) / (tv_e + fT) if (tv_e + fT) else float("nan")
    return {"peer_median_multiple": peer_med, "multiple_cap": cap,
            "wacc": wacc, "beta": beta, "cost_of_equity": ke, "cost_of_debt_after_tax": kd,
            "exit_multiple": mult, "perpetuity_growth": pgr, "implied_growth_from_multiple": implied_g,
            "price_exit_multiple": pe, "price_perpetuity": pp, "price_blended": (pe + pp) / 2,
            "current_price": price, "fdso": shares, "upside_blended": (pe + pp) / 2 / price - 1 if price else float("nan"),
            "projected_revenue": rev, "projected_ufcf": ufcf, "projected_ebit_margin":
                [ebit[t] / rev[t] if rev[t] else 0 for t in range(5)]}

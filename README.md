# Equity Research website

Enter a ticker and peers, type your own five-year assumptions, get a DCF price and an Excel model,
or have your own DCF template filled in.

## Run it
```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python server.py
```
Then open http://127.0.0.1:8321

## Data sources
| Source | Used for | Setup |
|---|---|---|
| SEC EDGAR | 10-K statements (main source) | name and email on one line in `sec_contact.txt` (or `SEC_USER_AGENT`) |
| Yahoo Finance | price, shares, beta, gaps, cross-check | none |
| Alpha Vantage | cross-check | free key in `api_keys.json` as `"alphavantage"` (25 requests a day: about 8 companies) |
| Finnhub | cross-check (as-reported filings) | free key in `api_keys.json` as `"finnhub"` |

The risk-free rate comes from the U.S. Treasury yield curve (Yahoo as a fallback). Keys can also be set as
`ALPHAVANTAGE_API_KEY` and `FINNHUB_API_KEY`. Answers are cached for a day in `.cache/`.
The Data Check sheet in the Excel file shows every source side by side and flags figures more than 10%
from the median of the other sources.

## Your own template
Upload an .xlsx or .xlsm DCF. Where a row label (Revenue, Net sales, EBIT, CapEx, D&A, Revenue growth %,
Tax rate ...) meets a year header (2024, FY25, 2026E ...), the figure is written into that cell; labels
such as Share price, Shares outstanding, Beta, Risk-free rate and Terminal growth get one value to their
right. Formulas and text are never overwritten. Units follow text like "$ in millions" on each sheet
(millions if none). A "Filled by Equity Research" sheet lists every cell written. openpyxl may drop
some advanced Excel features (complex charts, slicers) from uploaded files.

## Before putting it online
It needs real hosting, a contact address for the SEC that covers all visitors, rate limits, and a check
of each data provider's terms on showing their data to the public.

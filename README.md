# Intrinsic: equity research and DCF valuation

A web app that values a public company with a discounted cash flow (DCF) model built on
**your own assumptions**, then hands you the full model as a working Excel file.

**Try it:** https://equity-research-web-c3qz.onrender.com

![Search for a company](docs/1-search.jpg)

## The problem

Valuing a stock by hand means copying six years of numbers out of 10-K filings into a spreadsheet,
checking them against other sources, finding comparable companies, working out a discount rate and
only then getting to the part that matters: your view of the business. This app does the data work
so the time goes into the assumptions.

## What it does

1. **Pulls the company's financials.** Enter a ticker and up to five peers,
   or leave peers empty to have similar companies picked by industry and size. The app reads the
   company's 10-K data from SEC EDGAR and its price, share count and beta from Yahoo Finance.
2. **Cross-checks the numbers.** On your own computer, with free API keys, Alpha Vantage and Finnhub are checked against the
   SEC figures. Any figure more than 10% from the median of the other sources is flagged.
3. **Builds the discount rate.** WACC comes from peer betas (Blume-adjusted; peers with a beta outside
   0.1–2.5 are left out), today's U.S. Treasury yield and the company's cost of debt.
4. **Takes your five-year assumptions.** Revenue growth, costs, tax rate, CapEx, D&A and working
   capital, each as a percentage, shown next to the last three reported years.
5. **Values the company two ways.** An exit multiple (the peer median EV/EBITDA, capped so it never
   implies more than 3% growth forever) and perpetuity growth, discounted mid-year and blended
   into one price per share.
6. **Exports to Excel.** Download the full model with live formulas, a side-by-side data check of every
   source, WACC and sensitivity tables. Or upload **your own** DCF template: figures are written where
   your row labels and year headers match, and formulas are never overwritten.
7. **Shows recent news.** Headlines that name the company, from Yahoo Finance (and Finnhub on your own computer), next to its latest
   SEC filings. Each links to the original. A three-month share price line marks the days they came out.

![Company overview](docs/2-overview.jpg)

![Valuation result](docs/3-valuation.jpg)
*The valuation screen with example inputs (20% revenue growth, other lines carried over from the last
reported year), for illustration only.*

## Run it

You need Python 3.9 or newer. These steps are for macOS and Linux; it has been tested on macOS.

```bash
git clone https://github.com/nickbonmia-blip/equity-research-web.git
cd equity-research-web
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
```

The SEC asks every program that reads EDGAR to identify itself. Put your name and email on one line
in a file called `sec_contact.txt` next to `server.py`:

```bash
echo "Your Name your.email@example.com" > sec_contact.txt
```

Optional: for two more cross-check sources, get free keys from
[Alpha Vantage](https://www.alphavantage.co/support/#api-key) and [Finnhub](https://finnhub.io/register)
and save them as `api_keys.json`:

```json
{"alphavantage": "YOUR_KEY", "finnhub": "YOUR_KEY"}
```

Start the site and open http://127.0.0.1:8321:

```bash
.venv/bin/python server.py
```

Both files are in `.gitignore`, so they stay on your computer. They can also be set as the
environment variables `SEC_USER_AGENT`, `ALPHAVANTAGE_API_KEY` and `FINNHUB_API_KEY`.

## Host it online

`render.yaml` sets the site up on [Render](https://render.com): in Render choose **New > Blueprint**,
pick this repository, and fill in `SEC_USER_AGENT` (your name and email).
Render keeps it private. When hosted, the site limits company loads to 15 per visitor and
150 in total per hour, to stay within the free data limits.

## Data sources

| Source | Used for | Needs |
|---|---|---|
| SEC EDGAR (XBRL company facts) | Income statement, cash flow and balance sheet from 10-K filings; latest 8-K and 6-K filings | Name and email in `sec_contact.txt` |
| Yahoo Finance (`yfinance`) | Price, shares outstanding, beta, peer multiples, filling gaps, headlines | Nothing |
| Alpha Vantage | Cross-check of the reported figures | Free key (25 requests a day, about 8 companies). Off on the public site |
| Finnhub | Cross-check against as-reported filings, headlines | Free key. Off on the public site |
| U.S. Treasury yield curve | Risk-free rate (Yahoo's 10-year yield as a fallback) | Nothing |

Answers are cached for a day in `.cache/` so repeat lookups are fast and stay within free limits.

## How it is built

- `server.py`: a small web server from Python's standard library, with JSON endpoints for loading a
  company, valuing it, building the Excel model and filling an uploaded template.
- `eqr/`: the research engine. Data fetching (`data.py`, `sources.py`, `market.py`, `news.py`), source
  reconciliation (`checks.py`), the DCF and Excel model (`template_dcf.py`, `excel_report.py`) and
  template filling (`custom_template.py`).
- `static/index.html`: the whole front end in plain HTML, CSS and JavaScript, with no framework. Charts are
  drawn as inline SVG.
- `eqr/templates/dcf_model.xlsx`: the Excel DCF model the app fills in.

## Limitations

- **Hosting is a demo setup.** On a public host every visitor shares one SEC contact, and loads are
  capped per hour. Alpha Vantage and Finnhub are off there, because their free plans are for personal use. Check each data provider's terms before showing their
  data to the public.
- **Companies that don't file 10-Ks with the SEC** (most foreign ones) rely on Yahoo Finance alone, converted to US
  dollars at today's rate.
- **Free data has gaps.** Figures can differ between sources; the data check flags gaps but does not
  decide which source is right. Check key figures against the company's 10-K.
- **Template matching is a heuristic.** Uploaded templates are matched by row labels and year headers,
  so unusual layouts may be only partly filled. A report sheet lists every cell written and every
  number of the template's own that is still there. Pictures, text boxes and some drop-down lists are
  dropped from the filled copy, and the page says so.
- **No accounts or saved work.** Loaded companies are kept in memory and are lost when the server stops.
- **Tests are small scripts** in `tests/`, run by hand. They cover the data rules, the upload checks and the server.
- For education and research, not investment advice.

## Credits

- Built with [Claude](https://claude.com/claude-code) (Claude Code) as an AI pair programmer.
- The Excel DCF model in `eqr/templates/dcf_model.xlsx` was created by Steven Rodriguez and is used
  with permission.

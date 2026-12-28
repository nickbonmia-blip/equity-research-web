"""Recent headlines and SEC filings for one company, and the share price around them.

Headlines come from Yahoo Finance and Finnhub, filings straight from SEC EDGAR. Only the headline,
publisher, date and link are used. Google News and Bing News are left out on purpose: their feeds
allow personal feed readers only. A source that fails is skipped, so news never stops a company loading.
"""
from __future__ import annotations

import html
import re
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import date, datetime, timedelta, timezone
from email.utils import parsedate_to_datetime
from urllib.parse import urlparse

from .data import _sec_get, sec_cik
from .sources import _get, keys

STORIES, FILINGS, PER_PUBLISHER, DAYS, WAIT = 6, 4, 2, 30, 8
# words that do not identify a company in a headline on their own
GENERIC = set("""the and inc incorporated corp corporation company companies ltd limited plc holding holdings group
trust class common stock wholesale platforms international global national american america united states general
first home energy financial bank bancorp insurance health healthcare technology technologies systems services
service industries motors electric power water resources realty properties property capital partners products
solutions communications semiconductor semiconductors manufacturing pharmaceuticals therapeutics foods brands
stores air airlines life digital data software new york texas south southern north northern west western east
eastern pacific atlantic best dollar public labs laboratories materials steel gas oil petroleum entertainment
interactive media news network networks western digital target block gap match ball key progressive visa""".split())
LISTICLE = re.compile(r"\b(stocks? to (buy|watch|own|hold|sell)|better buy|prediction|should you|buy, sell|forever stock|"
                      r"if you(’|'|&#39;)?d? (had )?invested|\d+ .*\bstocks?\b|vs\.?|price target|(under|out)perform\w*|"
                      r"undervalued|overvalued|dividend stock\w*|is it (too late|time)|where will|"
                      r"dividend dollars|how many shares|history says|trending stock|before (betting|placing a bet))\b", re.I)
ITEMS = {"1.01": "New major agreement", "1.02": "Major agreement ended", "1.03": "Bankruptcy filing",
         "1.05": "Cybersecurity incident", "2.01": "Acquisition or sale completed", "2.02": "Earnings results",
         "2.03": "New debt", "2.05": "Restructuring costs", "2.06": "Asset write-down",
         "3.01": "Stock listing notice", "4.01": "Change of auditor", "4.02": "Past financials can't be relied on",
         "5.01": "Change of control", "5.02": "Change in directors or executives", "5.03": "Change to bylaws",
         "5.07": "Shareholder vote results", "7.01": "Investor update", "8.01": "Other company news"}
SITES = {"finance.yahoo.com": "Yahoo Finance", "fool.com": "Motley Fool", "thestreet.com": "TheStreet",
         "247wallst.com": "24/7 Wall St.", "tikr.com": "TIKR",
         "barchart.com": "Barchart", "trefis.com": "Trefis", "stocktwits.com": "Stocktwits", "axios.com": "Axios"}


def _plain(s: str) -> str:
    return " ".join(re.sub(r"[^a-z0-9&]+", " ", re.sub(r"['’]s?\b", "", s.lower().replace(".com", ""))).split())


def names_company(title: str, name: str, ticker: str) -> bool:
    """True if a headline is about this company: its name, a distinctive word of it, or its ticker."""
    base, words = ticker.split(".")[0].split("-")[0], _plain(name).split()
    if len(base) > 2 and not title.isupper() and re.search(rf"\b{re.escape(base)}\b", title) or f"({base})" in title:
        return True
    while len(words) > 1 and words[-1] in GENERIC | {"co", "se", "ag", "nv", "sa", "n", "v", "de"}:
        words.pop()
    if words[:1] == ["the"]:
        words = words[1:]
    text = f" {_plain(title)} "
    if words and f" {' '.join(words)} " in text:
        as_written = re.search(rf"\b{re.escape(words[0])}\b", title, re.I)
        if len(words) > 1 or words[0] not in GENERIC or as_written and as_written.group()[0].isupper():
            return True         # a one-word common name (Target, Visa) counts only with its capital letter
    return any(len(w) > 3 and w not in GENERIC and f" {w} " in text for w in words)


def _yahoo_search(ticker, name):
    import yfinance as yf
    return [(n.get("title"), n.get("publisher"), n.get("link"), n.get("providerPublishTime"))
            for n in yf.Search(ticker, max_results=1, news_count=20).news]


def _yahoo_feed(ticker, name):
    import requests
    from defusedxml.ElementTree import fromstring
    r = requests.get("https://feeds.finance.yahoo.com/rss/2.0/headline", timeout=8,
                     params={"s": ticker, "region": "US", "lang": "en-US"}, headers={"User-Agent": "Mozilla/5.0"})
    r.raise_for_status()
    out = []
    for i in fromstring(r.content).iter("item"):
        site = (urlparse(i.findtext("link") or "").hostname or "").removeprefix("www.")
        out.append((i.findtext("title"), SITES.get(site, site), i.findtext("link"),
                    parsedate_to_datetime(i.findtext("pubDate")).timestamp()))
    return out


def _finnhub(ticker, name):
    key = keys().get("finnhub")
    if not key:
        return []
    today = date.today()
    data = _get("https://finnhub.io/api/v1/company-news",
                {"symbol": ticker, "from": str(today - timedelta(14)), "to": str(today)}, {"X-Finnhub-Token": key})
    return [(n.get("headline"), {"SeekingAlpha": "Seeking Alpha", "Yahoo": "Yahoo Finance"}.get(n.get("source"), n.get("source")),
             n.get("url"), n.get("datetime")) for n in data]


def pick(stories, name: str, ticker: str, now: float) -> list[dict]:
    """Recent stories that name the company, no repeats, few per publisher; stock-tip articles only fill gaps."""
    seen, per, out = set(), {}, []
    rows = [(html.unescape(t).strip(), p or "", u, float(w)) for t, p, u, w in stories if t and u and w]
    for t, p, u, w in sorted(rows, key=lambda s: (bool(LISTICLE.search(s[0])), -s[3])):
        if _plain(t) in seen or per.get(p, 0) >= PER_PUBLISHER or not 0 <= now - w + 86400 <= (DAYS + 1) * 86400 \
                or not u.startswith(("https://", "http://")) or not names_company(t, name, ticker):
            continue
        seen.add(_plain(t))
        per[p] = per.get(p, 0) + 1
        out.append({"title": t, "publisher": p, "url": u,
                    "date": datetime.fromtimestamp(w, timezone.utc).date().isoformat()})
        if len(out) == STORIES:
            break
    return out


def filing_title(form: str, items: str) -> str:
    if form == "6-K":
        return "Report to investors"
    known = [ITEMS[i] for i in items.split(",") if i in ITEMS]
    specific = [k for k in known if k not in (ITEMS["7.01"], ITEMS["8.01"])]
    return "; ".join((specific or known or ["Company report"])[:2])


def _filings(ticker, ua):
    if not ua:
        return []
    cik = sec_cik(ticker, ua)
    f = _sec_get(f"https://data.sec.gov/submissions/CIK{cik}.json", ua)["filings"]["recent"]
    out = []
    for form, day, items, acc, doc in zip(f["form"], f["filingDate"], f["items"], f["accessionNumber"],
                                          f["primaryDocument"]):
        if form in ("8-K", "6-K"):
            out.append({"title": filing_title(form, items), "publisher": f"SEC {form}", "date": day,
                        "url": f"https://www.sec.gov/Archives/edgar/data/{int(cik)}/{acc.replace('-', '')}/{doc}"})
        if len(out) == FILINGS:
            break
    return out


def _prices(ticker):
    """Three months of [date, close], split-adjusted, in the currency the share trades in."""
    import yfinance as yf
    closes = yf.Ticker(ticker).history(period="3mo", auto_adjust=False)["Close"].dropna()
    return [[d.date().isoformat(), round(float(c), 4)] for d, c in closes.items()]


def company_news(ticker: str, name: str, ua: str | None) -> dict:
    """{"stories", "filings", "prices", "ok"}; ok is False when no headline source answered. Never raises, and gives up
    on a slow source after WAIT seconds, so news cannot stop or hold up a company."""
    def result(job):
        try:
            return job.result(timeout=max(0, end - time.monotonic()))
        except Exception as e:          # type only: messages can contain the key
            print(f"  news: a source was skipped ({type(e).__name__})")
            return None
    end, pool = time.monotonic() + WAIT, ThreadPoolExecutor(5)
    jobs = [pool.submit(fn, ticker, name) for fn in (_yahoo_search, _yahoo_feed, _finnhub)]
    filings, prices = pool.submit(_filings, ticker, ua), pool.submit(_prices, ticker)
    found = [result(j) for j in jobs]
    out = {"stories": [], "filings": result(filings) or [], "prices": result(prices) or [],
           "ok": any(found) or found[0] is not None or found[1] is not None}
    pool.shutdown(wait=False)
    try:
        out["stories"] = pick([s for f in found for s in f or []], name, ticker, time.time())
    except Exception as e:              # a story in an unexpected shape
        print(f"  news: headlines skipped ({type(e).__name__})")
        out["ok"] = False
    return out

"""Run: .venv/bin/python tests/test_news.py"""
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from eqr import news  # noqa: E402
from eqr.news import company_news, filing_title, names_company, pick  # noqa: E402

for title, name, ticker, want in [
    ("Costco's new checkout", "Costco Wholesale Corporation", "COST", True),
    ("Texas firm unveils small nuclear reactor", "Costco Wholesale Corporation", "COST", False),
    ("What tariffs COST shoppers", "Costco Wholesale Corporation", "COST", True),
    ("Rates cost shoppers more", "Costco Wholesale Corporation", "COST", False),
    ("Why your home needs a new roof", "The Home Depot, Inc.", "HD", False),
    ("Home Depot cuts prices", "The Home Depot, Inc.", "HD", True),
    ("Generals meet in Paris", "General Motors Company", "GM", False),
    ("Disney’s Marvel gamble", "The Walt Disney Company", "DIS", True),
    ("Erie Insurance discloses data theft", "Erie Indemnity Company", "ERIE", True),
    ("TSMC posts record sales, says (TSM) filing", "Taiwan Semiconductor Manufacturing Company Limited", "TSM", True),
    ("A. O. Smith applauds act", "A. O. Smith Corporation", "AOS", True),
    ("NO KEYS WITHOUT A PERMIT", "Keysight Technologies, Inc.", "KEYS", False),
    ("SAP to buy Pigment", "SAP SE", "SAP.DE", True),
    ("Retailers target young buyers", "Target Corporation", "TGT", False),
    ("Visa_Mastercard deal", "Visa Inc.", "V", False),
    ("Target cuts prices", "Target Corporation", "TGT", True),
]:
    assert names_company(title, name, ticker) is want, (title, name)

now, day = 1_800_000_000, 86400
s = lambda t, p="A", age=1, u="https://x.com/1": (t, p, u, now - age * day)
got = pick([s("3 Stocks to Buy: Costco", "B", 0), s("Costco raises fees"), s("COSTCO raises fees!", "C"),
            s("Costco opens", age=2), s("Costco sues", age=3), s("Costco old", "D", 60), s("Costco bad", "E", u="javascript:1"),
            s("Costco &amp; Visa", "F", 5), (None, "A", "https://x", now)], "Costco", "COST", now)
assert [g["title"] for g in got] == ["Costco raises fees", "Costco opens", "Costco & Visa", "3 Stocks to Buy: Costco"], got

assert filing_title("8-K", "2.02,9.01") == "Earnings results"
assert filing_title("8-K", "5.02,8.01,9.01") == "Change in directors or executives"
assert filing_title("8-K", "9.01") == "Company report" and filing_title("6-K", "") == "Report to investors"


# every source down: the company still loads, with no news
def down(*a):
    raise OSError("https://x?token=secret")


news._yahoo_search = news._yahoo_feed = news._finnhub = news._filings = news._prices = down
assert company_news("COST", "Costco", "ua") == {"stories": [], "filings": [], "prices": [], "ok": False}
# a story in an unexpected shape, or a source that hangs
news._yahoo_search, news._yahoo_feed = (lambda *a: [(5, "A", "https://x.com", now)]), (lambda *a: time.sleep(1))
news.WAIT = 0.2
start = time.monotonic()
assert company_news("COST", "Costco", "ua")["stories"] == [] and time.monotonic() - start < 0.8
print("ok")

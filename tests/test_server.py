"""Run: .venv/bin/python tests/test_server.py   (offline)"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import server  # noqa: E402
from eqr import checks, pipeline  # noqa: E402

loads, price = [], [50.0]


def sample(ticker, peers, **k):
    loads.append(ticker)
    return pipeline.load_research(ticker, peers, sec_user_agent=None, source="sample", log=lambda *a: None)


def skip(r):
    r.skipped.append("PEER: no data")
    return r


def no_price(t):
    raise RuntimeError("Yahoo is down")


server.load_research, server.live_price = sample, lambda t: price[0]
server.company_news = lambda *a: {"stories": [], "filings": [], "prices": [], "ok": True}

# a second visit reuses the company, in its own session, at today's price everywhere
a = server.load({"ticker": "ACME"})
price[0] = 60.0
b = server.load({"ticker": "acme "})
assert loads == ["ACME"] and a["id"] != b["id"]
assert b["price"] == server.SESSIONS[b["id"]].target.price == 60 and server.SESSIONS[a["id"]].target.price != 60
assert {k: v for k, v in a.items() if k not in ("id", "price", "price_at")} == \
    {k: v for k, v in b.items() if k not in ("id", "price", "price_at")}
assert server.TICKER.match("7203.T") and server.TICKER.match("BRK-B") and not server.TICKER.match("../X")
# other peers, no live price, or an old copy: a full load
server.load({"ticker": "ACME", "peers": "PEER"})
server.live_price = no_price
server.load({"ticker": "ACME"})
server.live_price = lambda t: price[0]
key = ("ACME",)
server.RECENT[key] = (0, *server.RECENT[key][1:])
server.load({"ticker": "ACME"})
assert len(loads) == 4, loads
# a load with a failed peer is not kept
whole = server.load_research
server.load_research = lambda *x, **k: skip(whole(*x, **k))
server.load({"ticker": "OTHER"})
server.load({"ticker": "OTHER"})
assert len(loads) == 6, loads
# Yahoo down: a saved company opens at its last known price, marked as old; anything else shows the error
from yfinance.exceptions import YFRateLimitError  # noqa: E402
from eqr.data import Busy  # noqa: E402


def refuse(*x, **k):
    raise YFRateLimitError()


def busy(*x, **k):
    raise Busy("Yahoo Finance is limiting requests right now.")


price[0] = 70.0
assert "price_old" not in server.load({"ticker": "ACME"})
server.live_price, server.load_research = refuse, busy
for at in (server.RECENT[key][0], 0):       # still within KEEP, and past it
    server.RECENT[key] = (at, *server.RECENT[key][1:])
    old = server.load({"ticker": "ACME"})
    t = server.SESSIONS[old["id"]].target
    assert old["price_old"] and old["price"] == t.price == 70 and t.price_date == server.date.today().isoformat()
server.live_price = no_price                # down in another way
assert server.load({"ticker": "ACME"})["price_old"]
good = server.RECENT[key]
server.load_research = lambda *x, **k: skip(whole(*x, **k))
server.load({"ticker": "ACME"})
assert server.RECENT[key] is good           # a partial load does not replace a good one
server.load_research = busy
server.RECENT[key] = (good[0], good[1], {**good[2], "price_at": server.time.time() - server.OLDEST - 1})
for ticker in ("ACME", "NEWCO"):            # too old, never loaded
    try:
        server.load({"ticker": ticker})
        raise AssertionError("must raise")
    except Busy:
        pass
server.load_research = lambda *x, **k: (_ for _ in ()).throw(server.DataError("EDGAR has no market prices. Pass --price"))
try:
    server.load({"ticker": "NEWCO"})
    raise AssertionError("must raise")
except server.DataError as e:
    assert "try again in a few minutes" in str(e) and "--price" not in str(e)
server.RECENT[key] = good
server.load_research, server.live_price = whole, lambda t: price[0]
# a dropped session has its own error, so the page knows to load the company again
try:
    server.assumptions({"id": "gone"})
    raise AssertionError("must raise")
except server.Expired:
    pass


# the note about sources: calm for a small gap or an old year, a warning for a big one or a figure not from the SEC
def row(year, used, other, sec=None, status="Check"):
    return {"item": "Total debt", "field": "total_debt", "year": year, "used": used, "other": other, "status": status,
            "diff": (used - other) / max(used, other), "values": {"SEC (10-K)": used if sec is None else sec, "Yahoo": other}}


assert checks.summary([row("FY2026", 5e9, 5e9, status="OK")]) is None
small = checks.summary([row("FY2026", 5e9, 6e9), row("FY2023", 5e9, 9e9)])
assert small["minor"] and "Total debt for FY2026: this model uses $5.0B, as filed with the SEC. Other sources show $6.0B." in small["text"]
assert "1 other figure differs" in small["text"]
assert checks.summary([row("FY2023", 5e9, 9e9), row("FY2026", 5e9, 5e9, status="OK")])["minor"]
assert not checks.summary([row("FY2026", 5e9, 9e9)])["minor"]
assert not checks.summary([row("FY2026", 6e9, 7e9, sec=3e9)])["minor"]
t = server.SESSIONS[b["id"]].target
for filed, rows in ((t.shares, 1), (t.shares / 1e6, 0)):        # some companies file their share count in millions
    t.sec_financials, t.alt_financials, t.options = t.financials, t.financials, {"_basic_shares": filed}
    assert sum(r["field"] == "shares" for r in checks.reconcile(t)) == rows
t.sec_financials = t.alt_financials = None
print("ok")

# --- security: a real server on a free port, treated as the hosted one
import http.client  # noqa: E402
import io  # noqa: E402
import json  # noqa: E402
import threading  # noqa: E402
import zipfile  # noqa: E402

from openpyxl import Workbook  # noqa: E402

from eqr.custom_template import check_upload  # noqa: E402

httpd = server.ThreadingHTTPServer(("127.0.0.1", 0), server.Handler)
host = f"127.0.0.1:{httpd.server_port}"
server.HOSTS.add(host)
server.PUBLIC = host
server.SECURITY = server.security_headers()
server.Handler.log_message = lambda *a: None
threading.Thread(target=httpd.serve_forever, daemon=True).start()


def ask(method, path, body=None, **headers):
    c = http.client.HTTPConnection(host, timeout=20)
    sent = {"Content-Type": "application/json", **{k.replace("_", "-"): v for k, v in headers.items()}}
    c.request(method, path, body if body is None or isinstance(body, bytes) else json.dumps(body), sent)
    r = c.getresponse()
    r.read()
    return r


page = ask("GET", "/")
assert page.status == 200 and "frame-ancestors 'none'" in page.headers["Content-Security-Policy"]
assert "unsafe-inline" not in page.headers["Content-Security-Policy"].split("style-src")[0]
assert page.headers["X-Content-Type-Options"] == "nosniff" and page.headers["Strict-Transport-Security"]
assert ask("GET", "/preview.jpg").status == 200 and ask("GET", "/?utm_source=x").status == 200
assert {ask("GET", p).status for p in ("/api_keys.json", "/../api_keys.json", "/server.py", "/.env")} == {404}
# the legal pages, the 404 page and what search engines read
c = http.client.HTTPConnection(host, timeout=20)


def read(path):
    c.request("GET", path)
    return c.getresponse().read().decode()


assert "sets no cookies" in read("/privacy") and "Not investment advice" in read("/terms")
assert "This page does not exist" in read("/nope") and ask("GET", "/nope").status == 404
assert "Sitemap: https://" in read("/robots.txt") and read("/sitemap.xml").count("<loc>") == 3
assert 'href="/privacy"' in read("/") and "Set-Cookie" not in page.headers
assert ask("HEAD", "/").status == 200
assert ask("GET", "/", Host="evil.example").status == 403
ok = {"id": b["id"], "inputs": {}}
assert ask("POST", "/api/value", ok, Origin="https://evil.example").status == 403
assert ask("POST", "/api/value", b"id=1", Content_Type="application/x-www-form-urlencoded").status == 403
assert ask("POST", "/api/value", ok, Origin=f"http://{host}").status == 400          # allowed in; the boxes are empty
assert {ask("POST", "/api/value", x).status for x in (b"[1]", b"{", b"[" * 9000, {"id": b["id"], "inputs": [1]})} == {400}
assert ask("POST", "/api/value", {"id": ["x"]}).status == 410
assert ask("POST", "/api/load", {"ticker": "<script>"}).status == 400
# hourly limit per visitor; a faked X-Forwarded-For does not get around it, and others are not affected
server.USES["/api/value"].clear()
server.LIMITS["/api/value"] = (2, 4)
one = {"CF_Connecting_IP": "1.1.1.1"}
assert [ask("POST", "/api/value", ok, **one).status for _ in range(3)] == [400, 400, 429]
assert ask("POST", "/api/value", ok, X_Forwarded_For="2.2.2.2", **one).status == 429
assert [ask("POST", "/api/value", ok, CF_Connecting_IP=str(i)).status for i in range(3)] == [400, 400, 429]     # everyone


# uploaded workbooks built to exhaust the server are refused before they are opened
def book(sheet_xml, name="xl/worksheets/sheet1.xml"):
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("xl/workbook.xml", "<workbook/>")
        z.writestr(name, sheet_xml)
    return out.getvalue()


for bad in (book('<mergeCell ref="A1:XFD1048576"/>'), book('<x:mergeCell a="1" ref = \'A1:XFD1048576\'/>', "odd.name"),
            book("<c/>" * 150_001), book(" " * 64_000_000), b"not a zip"):
    try:
        check_upload(bad)
        raise AssertionError("must be refused")
    except ValueError:
        pass
wb, out = Workbook(), io.BytesIO()
wb.active.append(["Revenue", 1, 2, 3])
wb.active["XFD1048576"] = 1         # one cell in the far corner once took 2 GB
wb.save(out)
pipeline.fill_custom(server.SESSIONS[b["id"]], out.getvalue(), "t.xlsx", None)

# nothing typed: no assumptions in the Excel file, and no forecast worked out from last year's figures
import os  # noqa: E402
import tempfile  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from eqr.template_dcf import INPUT_ROWS, ZERO_ROWS  # noqa: E402

with tempfile.TemporaryDirectory() as d:
    r, inputs, mult, growth = server.assumptions({"id": b["id"], "inputs": {}}, partial=True)
    server.excel(r, inputs, d + "/m.xlsx", mult, growth)
    wb = load_workbook(d + "/m.xlsx")
    typed = [*INPUT_ROWS.values(), *ZERO_ROWS]
    assert all(wb[s][f"{c}{row}"].value is None for s, row in typed for c in "IJKLM")
    for s, rows in (("Revenue Build", (7, 15)), ("COGS & OpEx Build", (10, 16)), ("CapEx & D&A Build", (10, 11)),
                    ("Working Capital Build", (12, 25)), ("Revenue to FCF", (7, 20, 38))):
        assert all(wb[s][f"{c}{row}"].value.startswith("=IF(COUNT(") for row in rows for c in "IJKLM"), s

# the public site never asks Alpha Vantage or Finnhub, even with keys set
from eqr import sources  # noqa: E402

os.environ["FINNHUB_API_KEY"] = "test"
assert sources.keys()["finnhub"] == "test"
os.environ["RENDER_EXTERNAL_HOSTNAME"] = "example.com"
assert sources.keys() == {} and sources.fetch_all("KO") == ({}, {})
print("security ok")

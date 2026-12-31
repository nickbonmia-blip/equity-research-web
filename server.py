"""Website for the equity research tool.  Run:  python server.py   then open http://127.0.0.1:8321
On Render it serves the public address Render gives it (RENDER_EXTERNAL_HOSTNAME)."""
from __future__ import annotations

import base64
import hashlib
import json
import math
import os
import re
import secrets
import tempfile
import threading
import time
from collections import OrderedDict
from dataclasses import replace
from datetime import date
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlsplit

from eqr.data import DataError, live_price
from eqr.checks import reconcile, summary
from eqr.market import ev_ebitda
from eqr.news import company_news
from eqr.pipeline import company_warnings, excel, fill_custom, history, load_research, value
from eqr.sources import NAMES, keys
from eqr.template_dcf import INPUT_ROWS

ROOT = os.path.dirname(os.path.abspath(__file__))
PORT = int(os.environ.get("PORT", 8321))
PUBLIC = os.environ.get("RENDER_EXTERNAL_HOSTNAME")      # set by Render; None when run on your own computer
HOSTS = {f"127.0.0.1:{PORT}", f"localhost:{PORT}"} | ({PUBLIC} if PUBLIC else set())
LIMITS = {                                              # per hour: (one visitor, everyone)
    "full load": (15, 150),                                  # full loads; protects the free API quotas
    "/api/load": (120, 1500), "/api/value": (300, 3000), "/api/excel": (40, 300), "/api/template": (20, 100)}
USES: dict[str, list] = {k: [] for k in LIMITS}         # (time, ip) of recent uses
USES_LOCK = threading.Lock()
TICKER = re.compile(r"^[A-Z0-9][A-Z0-9.\-]{0,9}$")
SESSIONS: OrderedDict[str, object] = OrderedDict()      # id -> Research (newest 50)
RECENT: OrderedDict[tuple, tuple] = OrderedDict()       # (ticker, *peers) -> (loaded at, Research, answer), newest 30
KEEP = 6 * 3600                                         # seconds a loaded company is reused; its price is always fresh
OLDEST = 24 * 3600                                      # oldest price shown, labelled, while Yahoo is down
FILLING = threading.BoundedSemaphore(1)                 # one uploaded workbook open at a time
SLOTS = threading.BoundedSemaphore(2)                   # full loads at once: each needs a lot of the host's 512 MB


class Expired(ValueError):
    """The server restarted or dropped this session. The page loads the company again by itself."""


def sec_contact() -> str | None:
    """SEC EDGAR requires a name and email on every request."""
    path = os.path.join(ROOT, "sec_contact.txt")
    if os.environ.get("SEC_USER_AGENT"):
        return os.environ["SEC_USER_AGENT"]
    if os.path.exists(path):
        with open(path) as f:
            return f.read().strip() or None
    return None


def num(x, lo, hi, name):
    if isinstance(x, bool) or not isinstance(x, (int, float)) or not lo <= x <= hi:
        raise ValueError(f"{name} must be a number from {lo} to {hi}.")
    return float(x)


def clean(obj):
    """NaN and infinity are not valid JSON."""
    if isinstance(obj, dict):
        return {k: clean(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple)):
        return [clean(v) for v in obj]
    if isinstance(obj, float):
        return float(obj) if math.isfinite(obj) else None
    return obj


def assumptions(body, required=True, partial=False):
    """The form sends percentages; the model wants decimals. Not required: None if incomplete.
    Partial: empty boxes stay None, so the Excel model leaves those cells for the user to fill in."""
    r = SESSIONS.get(str(body.get("id")))
    if r is None:
        raise Expired("This session expired. Load the company again.")
    raw = body.get("inputs")
    raw = raw if isinstance(raw, dict) else {}
    inputs = {}
    for key in INPUT_ROWS:
        row = raw.get(key)
        if partial and not (isinstance(row, list) and len(row) == 5):
            row = [None] * 5
        if not isinstance(row, list) or len(row) != 5 or (not partial and any(v is None for v in row)):
            if required:
                raise ValueError("Fill in every box before calculating.")
            inputs = None
            break
        inputs[key] = [None if v is None else num(v, -100, 500, key) / 100 for v in row]
    mult = body.get("exit_multiple")
    mult = None if mult is None else num(mult, 0.1, 200, "Exit multiple")
    growth = body.get("perpetuity_growth")
    growth = 0.025 if growth is None else num(growth, -5, 10, "Perpetuity growth") / 100
    return r, inputs, mult, growth


class TooMany(ValueError):
    """A visitor, or everyone together, reached an hourly limit."""


def allow(what, ip):
    """Hosted only: count one use, or refuse it once an hourly limit is reached."""
    if not PUBLIC:
        return
    now, (each, total) = time.time(), LIMITS[what]
    with USES_LOCK:
        log = USES[what] = [(t, i) for t, i in USES[what] if now - t < 3600]
        if len(log) >= total or sum(i == ip for _, i in log) >= each:
            raise TooMany("This demo has reached its hourly limit for that. Try again in an hour.")
        log.append((now, ip))


def load(body, ip=None):
    ticker = str(body.get("ticker", "")).strip().upper()
    peers = [p.strip().upper() for p in re.split(r"[,;\s]+", str(body.get("peers", ""))) if p.strip()]
    peers = list(dict.fromkeys(p for p in peers if p != ticker))
    if not TICKER.match(ticker) or not all(TICKER.match(p) for p in peers):
        raise ValueError("Enter ticker symbols such as NVDA or BRK-B.")
    if len(peers) > 5:
        raise ValueError("Use at most 5 peers.")
    found = recent(ticker, peers)
    if not found:
        try:
            allow("full load", ip)
            with SLOTS:
                found = recent(ticker, peers) or fresh(ticker, peers)   # someone may have loaded it while we waited
        except DataError as e:
            found = saved(ticker, peers)
            if not found and "no market prices" in str(e):
                raise DataError(f"No share price for {ticker} is available right now. Check the ticker, "
                                "or try again in a few minutes.") from e
            if not found:
                raise
    r, answer = found
    sid = secrets.token_urlsafe(16)
    SESSIONS[sid] = r
    while len(SESSIONS) > 50:
        SESSIONS.popitem(last=False)
    return {"id": sid, **answer}


def recent(ticker, peers):
    """(Research, answer) for a company loaded in the last few hours, at today's price; None if it needs a full load."""
    at, r, answer = RECENT.get((ticker, *peers), (0, None, None))
    if time.time() - at > KEEP:
        return None
    try:
        price = live_price(r.target.ticker)
        if not (math.isfinite(price) and price > 0):
            return None
    except Exception as e:  # a full load would be refused too, and asking more makes it last longer
        return saved(ticker, peers) if type(e).__name__ == "YFRateLimitError" else None
    r, answer = replace(r, target=replace(r.target, price=price)), {**answer, "price": price, "price_at": time.time()}
    if not answer["news"]["ok"]:
        answer["news"] = company_news(r.target.ticker, r.target.name, sec_contact())
    RECENT[(ticker, *peers)] = at, r, answer
    return r, answer


def saved(ticker, peers):
    """The same, at its last known price and marked as such, for when Yahoo is down. None if there is no recent one."""
    _, r, answer = RECENT.get((ticker, *peers), (0, None, None))
    if not r or time.time() - answer["price_at"] > OLDEST:
        return None
    day = date.fromtimestamp(answer["price_at"]).isoformat()
    return replace(r, target=replace(r.target, price_date=day)), {**answer, "price_old": True}


def fresh(ticker, peers):
    r = load_research(ticker, peers, sec_user_agent=sec_contact())
    answer = describe(r)
    if r.skipped:           # a peer failed, maybe only for a moment: try it again next time
        return r, answer
    RECENT.pop((ticker, *peers), None)
    RECENT[(ticker, *peers)] = time.time(), r, answer
    while len(RECENT) > 30:
        RECENT.popitem(last=False)
    return r, answer


def warm():
    """Hosted only: keeps the example buttons on the first screen ready."""
    with open(os.path.join(ROOT, "static", "index.html"), encoding="utf-8") as f:
        examples = re.findall(r'data-t="([^"]+)" data-p="([^"]+)"', f.read())
    while True:
        for ticker, peers in examples:
            try:
                with SLOTS:
                    fresh(ticker, peers.split(", "))
            except Exception as e:
                print(f"  example {ticker} not ready ({type(e).__name__})")
        time.sleep(KEEP - 900)


def describe(r):
    """Everything the page shows about a company."""
    t = r.target
    warnings = company_warnings(r)
    if not PUBLIC and not keys():
        warnings.append("Only SEC and Yahoo are checking the figures. Add free API keys to api_keys.json "
                        "for two more sources (see README).")
    if not sec_contact():
        warnings.insert(0, "No SEC contact set, so the figures come from Yahoo Finance only. See README.")
    fin = {int(str(y).replace("FY", "")): {k: t.financials.at[y, k] for k in
           ("revenue", "operating_income", "net_income", "free_cash_flow", "total_debt", "cash")}
           for y in t.financials.index}
    return {
        "name": t.name, "ticker": t.ticker, "price": t.price, "price_at": time.time(), "source": t.source,
        "financials": fin, "history": history(r), "warnings": warnings,
        "data_note": summary(reconcile(t)),
        "peers": [{"ticker": c.company.ticker, "used": c.used, "reason": c.reason,
                   "beta": c.adj_beta, "ev_ebitda": ev_ebitda(c.company)} for c in r.peer_checks],
        "exit_multiple": r.exit.value, "risk_free": r.risk_free,
        "sources": source_list(r),
        "news": company_news(t.ticker, t.name, sec_contact()),
    }


def source_list(r):
    t = r.target
    out = [{"name": "SEC EDGAR", "ok": t.sec_financials is not None,
            "note": "10-K statements" if t.sec_financials is not None else "not used"},
           {"name": "Yahoo Finance", "ok": t.alt_financials is not None or "Yahoo" in t.source,
            "note": "price, beta, cross-check"}]
    have = t.extra_sources or {}
    for name in () if PUBLIC else NAMES.values():
        out.append({"name": name, "ok": name in have,
                    "note": "cross-check" if name in have else (t.source_status or {}).get(name, "not used")})
    out.append({"name": "U.S. Treasury / Yahoo", "ok": True, "note": "risk-free rate: " + r.risk_free_note})
    return out


def template(body):
    r, inputs, mult, growth = assumptions(body, required=False)
    name = str(body.get("filename") or "template.xlsx")
    if not name.lower().endswith((".xlsx", ".xlsm")):
        raise ValueError("Upload an Excel workbook (.xlsx or .xlsm).")
    try:
        data = base64.b64decode(str(body.get("file", "")), validate=True)
    except ValueError as e:
        raise ValueError("The file could not be read.") from e
    with FILLING:
        out, report = fill_custom(r, data, name, inputs, mult, growth)
    ext = name.rsplit(".", 1)[1].lower()
    return {"file": base64.b64encode(out).decode(), "filename": f"{r.target.ticker}_{name.rsplit('.', 1)[0][:40]}_filled.{ext}",
            "used_inputs": inputs is not None, **report}


def security_headers():
    """Only this page's own scripts may run (by hash), it may talk only to this server, and no site may frame it."""
    with open(os.path.join(ROOT, "static", "index.html"), "rb") as f:
        scripts = re.findall(rb"<script>(.*?)</script>", f.read(), re.S)
    own = " ".join(f"'sha256-{base64.b64encode(hashlib.sha256(s).digest()).decode()}'" for s in scripts)
    out = {"Content-Security-Policy":
           f"default-src 'none'; script-src {own}; style-src 'unsafe-inline'; img-src 'self' data:; font-src data:; "
           "connect-src 'self'; form-action 'self'; base-uri 'none'; frame-ancestors 'none'",
           "X-Content-Type-Options": "nosniff", "X-Frame-Options": "DENY",
           "Referrer-Policy": "strict-origin-when-cross-origin", "Cross-Origin-Opener-Policy": "same-origin",
           "Permissions-Policy": "camera=(), microphone=(), geolocation=(), payment=(), usb=()"}
    if PUBLIC:
        out["Strict-Transport-Security"] = "max-age=31536000"
    return out


SECURITY = security_headers()


PAGES = {"/privacy": ("privacy", "Privacy"), "/terms": ("terms", "Terms of use")}


def page(name, title):
    """A plain text page in the look of the main one, using its styles, icon and wordmark."""
    with open(os.path.join(ROOT, "static", "index.html"), encoding="utf-8") as f:
        main = f.read()
    with open(os.path.join(ROOT, "static", "pages", name + ".html"), encoding="utf-8") as f:
        text = f.read()
    style, icon = (re.search(p, main, re.S).group(0) for p in (r"<style>.*?</style>", r'<link rel="icon".*?>'))
    brand = re.search(r'<a class="brand".*?</a>', main, re.S).group(0).replace('href="#top"', 'href="/"')
    return f"""<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>{title} | Intrinsic</title><meta name="description" content="{title} for Intrinsic, a stock valuation tool.">
{icon}{style}</head>
<body><header class="bar"><div class="wrap">{brand}</div></header>
<main class="wrap prose">{text}</main>
<footer><div class="wrap"><p class="legal"><span>© {date.today().year} Intrinsic</span><a href="/privacy">Privacy</a>\
<a href="/terms">Terms</a></p></div></footer></body></html>""".encode()


class Handler(BaseHTTPRequestHandler):
    timeout = 60                    # seconds a silent connection may hold a thread
    server_version, sys_version = "Intrinsic", ""

    def end_headers(self):          # on every answer, the library's own error pages too
        for k, v in (SECURITY if PUBLIC else security_headers()).items():
            self.send_header(k, v)
        super().end_headers()

    def ip(self):
        """Cloudflare, in front of Render, sets CF-Connecting-IP itself. X-Forwarded-For can be faked; the totals hold."""
        return (self.headers.get("CF-Connecting-IP") or (self.headers.get("X-Forwarded-For") or
                self.client_address[0]).split(",")[0]).strip()

    def from_here(self):
        """False when another website's page is making the request."""
        origin = self.headers.get("Origin")
        return self.headers.get("Host") in HOSTS and (origin is None or urlsplit(origin).netloc in HOSTS)

    def send(self, status, body, kind="application/json", extra=None):
        data = body if isinstance(body, bytes) else json.dumps(clean(body)).encode()
        self.send_response(status)
        self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        if self.command != "HEAD":
            self.wfile.write(data)

    def do_HEAD(self):              # link checkers ask this way
        self.do_GET()

    def do_GET(self):
        if self.headers.get("Host") not in HOSTS:
            return self.send(HTTPStatus.FORBIDDEN, {"error": "forbidden"})
        if self.path == "/preview.jpg":                          # the picture LinkedIn and others show with a link
            with open(os.path.join(ROOT, "static", "preview.jpg"), "rb") as f:
                return self.send(HTTPStatus.OK, f.read(), "image/jpeg")
        path, html_type = self.path.split("?")[0], "text/html; charset=utf-8"       # shared links often gain a ?utm_source=...
        site = f"https://{PUBLIC}"
        if path == "/robots.txt":
            return self.send(HTTPStatus.OK, f"User-agent: *\nDisallow: /api/\nSitemap: {site}/sitemap.xml\n".encode(), "text/plain")
        if path == "/sitemap.xml":
            urls = "".join(f"<url><loc>{site}{p}</loc></url>" for p in ("/", *PAGES))
            return self.send(HTTPStatus.OK, f'<?xml version="1.0" encoding="UTF-8"?><urlset xmlns='
                             f'"http://www.sitemaps.org/schemas/sitemap/0.9">{urls}</urlset>'.encode(), "application/xml")
        if path in PAGES:
            return self.send(HTTPStatus.OK, page(*PAGES[path]), html_type)
        if path != "/":
            return self.send(HTTPStatus.NOT_FOUND, page("404", "Page not found"), html_type)
        with open(os.path.join(ROOT, "static", "index.html"), "rb") as f:
            self.send(HTTPStatus.OK, f.read(), html_type)

    def do_POST(self):
        # no cookies or logins exist to abuse; these checks also stop other websites from using this server
        if not self.from_here() or self.headers.get("Content-Type") != "application/json":
            return self.send(HTTPStatus.FORBIDDEN, {"error": "forbidden"})
        try:
            n = self.headers.get("Content-Length", "")
            n = int(n) if n.isdecimal() else 0
            if not 0 < n <= (12_000_000 if self.path == "/api/template" else 20000):
                raise ValueError("Bad request.")
            if self.path not in LIMITS:
                return self.send(HTTPStatus.NOT_FOUND, {"error": "not found"})
            allow(self.path, self.ip())
            try:
                body = json.loads(self.rfile.read(n))
            except (ValueError, RecursionError) as e:
                raise ValueError("Bad request.") from e
            if not isinstance(body, dict):
                raise ValueError("Bad request.")
            if self.path == "/api/load":
                return self.send(HTTPStatus.OK, load(body, self.ip()))
            if self.path == "/api/value":
                return self.send(HTTPStatus.OK, value(*assumptions(body)))
            if self.path == "/api/template":
                return self.send(HTTPStatus.OK, template(body))
            if self.path == "/api/excel":
                r, inputs, mult, growth = assumptions(body, partial=True)
                with tempfile.TemporaryDirectory() as d:
                    path = os.path.join(d, "model.xlsx")
                    excel(r, inputs, path, mult, growth)
                    with open(path, "rb") as f:
                        data = f.read()
                return self.send(HTTPStatus.OK, data,
                                 "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                 {"Content-Disposition": f'attachment; filename="{r.target.ticker}_research.xlsx"'})
        except TooMany as e:
            self.send(HTTPStatus.TOO_MANY_REQUESTS, {"error": str(e)}, extra={"Retry-After": "3600"})
        except Expired as e:
            self.send(HTTPStatus.GONE, {"error": str(e)})
        except (ValueError, DataError) as e:
            self.send(HTTPStatus.BAD_REQUEST, {"error": str(e)})
        except Exception as e:                                  # keep the server up; details in the terminal
            self.log_error("%r", e)
            import traceback
            traceback.print_exc()
            self.send(HTTPStatus.INTERNAL_SERVER_ERROR,
                      {"error": "Something went wrong while processing that company."})


if __name__ == "__main__":
    try:
        httpd = ThreadingHTTPServer(("0.0.0.0" if PUBLIC else "127.0.0.1", PORT), Handler)
    except OSError:
        raise SystemExit(f"The site is already running in another terminal tab: open http://127.0.0.1:{PORT}\n"
                         "To restart it, press Ctrl+C in that tab and run this command there again.")
    print(f"Equity research site: https://{PUBLIC}" if PUBLIC else f"Equity research site: http://127.0.0.1:{PORT}")
    if PUBLIC:
        threading.Thread(target=warm, daemon=True).start()
    httpd.serve_forever()

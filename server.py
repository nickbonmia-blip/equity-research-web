"""Website for the equity research tool.  Run:  python server.py   then open http://127.0.0.1:8321
On Render it serves the public address Render gives it (RENDER_EXTERNAL_HOSTNAME)."""
from __future__ import annotations

import base64
import json
import math
import os
import re
import secrets
import tempfile
import threading
import time
from collections import OrderedDict
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

from eqr.data import DataError
from eqr.market import ev_ebitda
from eqr.news import company_news
from eqr.pipeline import company_warnings, excel, fill_custom, history, load_research, value
from eqr.sources import NAMES, keys
from eqr.template_dcf import INPUT_ROWS

ROOT = os.path.dirname(os.path.abspath(__file__))
PORT = int(os.environ.get("PORT", 8321))
PUBLIC = os.environ.get("RENDER_EXTERNAL_HOSTNAME")      # set by Render; None when run on your own computer
HOSTS = {f"127.0.0.1:{PORT}", f"localhost:{PORT}"} | ({PUBLIC} if PUBLIC else set())
LOADS_PER_IP, LOADS_TOTAL = 15, 150                     # per hour; protects the free API quotas
LOAD_LOG: list = []                                     # (time, ip) of recent company loads
LOAD_LOCK = threading.Lock()
TICKER = re.compile(r"^[A-Z][A-Z0-9.\-]{0,9}$")
SESSIONS: OrderedDict[str, object] = OrderedDict()      # id -> Research (newest 50)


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
    if isinstance(x, bool) or not isinstance(x, (int, float)) or not math.isfinite(x) or not lo <= x <= hi:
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
    r = SESSIONS.get(body.get("id"))
    if r is None:
        raise ValueError("This session expired. Load the company again.")
    raw = body.get("inputs") or {}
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


def allow_load(ip):
    """Hosted only: limit company loads, each of which spends the site's free API quota."""
    if not PUBLIC:
        return
    now = time.time()
    with LOAD_LOCK:
        LOAD_LOG[:] = [(t, i) for t, i in LOAD_LOG if now - t < 3600]
        if len(LOAD_LOG) >= LOADS_TOTAL or sum(i == ip for _, i in LOAD_LOG) >= LOADS_PER_IP:
            raise ValueError("This demo has reached its hourly limit for loading companies. Try again in an hour.")
        LOAD_LOG.append((now, ip))


def load(body, ip=None):
    ticker = str(body.get("ticker", "")).strip().upper()
    peers = [p.strip().upper() for p in re.split(r"[,;\s]+", str(body.get("peers", ""))) if p.strip()]
    peers = list(dict.fromkeys(p for p in peers if p != ticker))
    if not TICKER.match(ticker) or not all(TICKER.match(p) for p in peers):
        raise ValueError("Enter ticker symbols such as NVDA or BRK-B.")
    if len(peers) > 5:
        raise ValueError("Use at most 5 peers.")
    allow_load(ip)
    r = load_research(ticker, peers, sec_user_agent=sec_contact())
    sid = secrets.token_urlsafe(16)
    SESSIONS[sid] = r
    while len(SESSIONS) > 50:
        SESSIONS.popitem(last=False)
    t = r.target
    warnings = company_warnings(r)
    if not keys():
        warnings.append("Only SEC and Yahoo are checking the figures." if PUBLIC else
                        "Only SEC and Yahoo are checking the figures. Add free API keys to api_keys.json "
                        "for two more sources (see README).")
    if not sec_contact():
        warnings.insert(0, "No SEC contact set, so the figures come from Yahoo Finance only. See README.")
    fin = {int(str(y).replace("FY", "")): {k: t.financials.at[y, k] for k in
           ("revenue", "operating_income", "net_income", "free_cash_flow", "total_debt", "cash")}
           for y in t.financials.index}
    return {
        "id": sid, "name": t.name, "ticker": t.ticker, "price": t.price, "source": t.source,
        "financials": fin, "history": history(r), "warnings": warnings,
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
    for name in NAMES.values():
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
    out, report = fill_custom(r, data, name, inputs, mult, growth)
    ext = name.rsplit(".", 1)[1].lower()
    return {"file": base64.b64encode(out).decode(), "filename": f"{r.target.ticker}_{name.rsplit('.', 1)[0][:40]}_filled.{ext}",
            "used_inputs": inputs is not None, **report}


class Handler(BaseHTTPRequestHandler):
    def send(self, status, body, kind="application/json", extra=None):
        data = body if isinstance(body, bytes) else json.dumps(clean(body)).encode()
        self.send_response(status)
        self.send_header("Content-Type", kind)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        if self.headers.get("Host") not in HOSTS:
            return self.send(HTTPStatus.FORBIDDEN, {"error": "forbidden"})
        if self.path != "/":
            return self.send(HTTPStatus.NOT_FOUND, {"error": "not found"})
        with open(os.path.join(ROOT, "static", "index.html"), "rb") as f:
            self.send(HTTPStatus.OK, f.read(), "text/html; charset=utf-8")

    def do_POST(self):
        # the JSON content type and host check stop other websites from driving this local server
        if self.headers.get("Host") not in HOSTS or self.headers.get("Content-Type") != "application/json":
            return self.send(HTTPStatus.FORBIDDEN, {"error": "forbidden"})
        try:
            n = int(self.headers.get("Content-Length", 0))
            if not 0 < n <= (12_000_000 if self.path == "/api/template" else 20000):
                raise ValueError("Bad request.")
            body = json.loads(self.rfile.read(n))
            if self.path == "/api/load":
                # shortcut: X-Forwarded-For can be faked, so the per-visitor limit is a speed bump; the total cap holds
                ip = (self.headers.get("X-Forwarded-For") or self.client_address[0]).split(",")[0].strip()
                return self.send(HTTPStatus.OK, load(body, ip))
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
            self.send(HTTPStatus.NOT_FOUND, {"error": "not found"})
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
    httpd.serve_forever()

#!/usr/bin/env python3
"""
paper_live_tracker_upstox_gsheet_v15.py
Manual GitHub Actions version of paper_live_tracker_upstox_v5.py:
- Reads live strategies from j27.xlsx (or INPUT_FILE env var).
- Fetches market data via Upstox API v3 (using UPSTOX_ACCESS_TOKEN / Analytics Token).
- Reads/writes History, EntryData, FilledPremiums, Summary, and each strategy sheet
  directly to a Google Sheet (SHEET_ID + GCP_SA_KEY service account JSON).
- Builds a native Google Sheets COMBO payoff chart, 3-color scenario matrix, and dropdowns.
"""
from __future__ import annotations

import argparse
import datetime as dt
import gzip
import json
import math
import os
import re
import sys
import time
from collections import OrderedDict, defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from urllib.parse import quote

import gspread
import openpyxl
import requests
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build

INPUT_FILE = os.getenv("INPUT_FILE", "j27.xlsx")
UNDERLYING = "NIFTY"
SPOT_SYMBOL = "NSE_INDEX|Nifty 50"
LOT_SIZE_FALLBACK = 65
RISK_FREE_RATE = 0.065
DIVIDEND_YIELD = 0.012

UPSTOX_INSTR_URL = "https://assets.upstox.com/market-quote/instruments/exchange/NSE.json.gz"
UPSTOX_INSTR_CACHE = "upstox_NSE.json.gz"
UPSTOX_BASE = "https://api.upstox.com"
UA = "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"

MARKET_OPEN = dt.time(9, 15)
MARKET_CLOSE = dt.time(15, 30)
IST = dt.timezone(dt.timedelta(hours=5, minutes=30))

SPOT_MOVES = ["-20", "-15", "-10", "-7.5", "-5", "-3", "-2", "-1", "0", "1", "2", "3", "5", "7.5", "10", "15", "20"]
IV_MOVES = ["-15", "-10", "-7", "-5", "-3", "-2", "-1", "0", "1", "2", "3", "5", "7", "10", "15"]
DAY_STEPS = ["0", "1", "2", "3", "5", "7", "10", "15", "20", "30", "45", "60", "90", "120", "180", "240", "300", "365"]
N_GRID = 61
STATS_WINDOW = 0.10
STATS_COARSE_STEP = 500

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

MONTHS = {m: i for i, m in enumerate(
    ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"], start=1
)}


def L(col_idx_1based: int) -> str:
    """1-based column index -> Excel/Sheets column letter."""
    res = ""
    n = col_idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def _hex(h: str) -> dict:
    h = h.lstrip("#")
    return {
        "red": int(h[0:2], 16) / 255.0,
        "green": int(h[2:4], 16) / 255.0,
        "blue": int(h[4:6], 16) / 255.0,
    }


def _grid_range(sheet_id: int, r1: int, c1: int, r2: int, c2: int) -> dict:
    """1-based inclusive (r1, c1, r2, c2) -> Sheets API 0-based exclusive GridRange."""
    return {
        "sheetId": sheet_id,
        "startRowIndex": r1 - 1,
        "endRowIndex": r2,
        "startColumnIndex": c1 - 1,
        "endColumnIndex": c2,
    }


@dataclass
class Leg:
    strategy: str
    entry_date: dt.date
    entry_time: Optional[dt.time]
    expiry: str
    strike: int
    cepe: str
    side: str
    lots: int
    entry: Optional[float]
    key: str = ""
    symbol: str = ""
    lot_size: int = 0
    ltp: Optional[float] = None
    expiry_dt: Optional[dt.date] = None
    g_entry: Optional[dict] = None
    g_live: Optional[dict] = None
    exit_date: Optional[dt.date] = None
    exit_time: Optional[dt.time] = None
    exit_price: Optional[float] = None
    expiry_req: Optional[dt.date] = None

    @property
    def qty(self) -> int:
        return self.lots * self.lot_size

    def closed(self, day: Optional[dt.date] = None) -> bool:
        day = day or now_ist().date()
        return self.exit_price is not None and self.exit_date is not None and self.exit_date <= day

    @property
    def label(self) -> str:
        base = f"{self.strike} {self.cepe} {self.side}"
        if self.expiry_req:
            base += f" {self.expiry_req:%d%b}"
        return base + (" [closed]" if self.closed() else "")

    def pnl(self, ltp: float) -> float:
        sign = 1 if self.side == "buy" else -1
        return sign * (ltp - self.entry) * self.qty


def now_ist() -> dt.datetime:
    return dt.datetime.now(IST)


def _N(x: float) -> float:
    return 0.5 * (1.0 + math.erf(x / math.sqrt(2.0)))


def _phi(x: float) -> float:
    return math.exp(-0.5 * x * x) / math.sqrt(2.0 * math.pi)


def _d1d2(S, K, T, sig):
    sq = sig * math.sqrt(T)
    d1 = (math.log(S / K) + (RISK_FREE_RATE - DIVIDEND_YIELD + 0.5 * sig * sig) * T) / sq
    return d1, d1 - sq


def bs_price(S, K, T, sig, cepe) -> float:
    d1, d2 = _d1d2(S, K, T, sig)
    r, q = RISK_FREE_RATE, DIVIDEND_YIELD
    if cepe == "CE":
        return S * math.exp(-q * T) * _N(d1) - K * math.exp(-r * T) * _N(d2)
    return K * math.exp(-r * T) * _N(-d2) - S * math.exp(-q * T) * _N(-d1)


def implied_vol(price, S, K, T, cepe) -> Optional[float]:
    if T <= 0 or price <= 0 or S <= 0:
        return None
    lo, hi = 0.005, 4.0
    if price < bs_price(S, K, T, lo, cepe) - 1e-9 or price > bs_price(S, K, T, hi, cepe):
        return None
    for _ in range(100):
        mid = 0.5 * (lo + hi)
        if bs_price(S, K, T, mid, cepe) > price:
            hi = mid
        else:
            lo = mid
    return 0.5 * (lo + hi)


def bs_greeks(S, K, T, sig, cepe) -> dict:
    r, q = RISK_FREE_RATE, DIVIDEND_YIELD
    d1, d2 = _d1d2(S, K, T, sig)
    eq, er = math.exp(-q * T), math.exp(-r * T)
    decay = -(S * eq * _phi(d1) * sig) / (2.0 * math.sqrt(T))
    if cepe == "CE":
        delta = eq * _N(d1)
        theta = decay - r * K * er * _N(d2) + q * S * eq * _N(d1)
    else:
        delta = eq * (_N(d1) - 1.0)
        theta = decay + r * K * er * _N(-d2) - q * S * eq * _N(-d1)
    return {
        "delta": delta,
        "gamma": eq * _phi(d1) / (S * sig * math.sqrt(T)),
        "theta": theta / 365.0,
        "vega": S * eq * _phi(d1) * math.sqrt(T) / 100.0,
    }


def resolve_expiry(label: str, epoch: Optional[int]) -> dt.date:
    m = re.fullmatch(r"([a-z]{3})(\d{2})", label)
    if not m or m.group(1) not in MONTHS:
        raise ValueError(f"Expiry '{label}' not understood")
    mon, yr = MONTHS[m.group(1)], 2000 + int(m.group(2))
    if epoch:
        try:
            d = dt.datetime.fromtimestamp(epoch, IST).date()
            if (d.year, d.month) == (yr, mon):
                return d
        except (OverflowError, OSError, ValueError):
            pass
    d = dt.date(yr + (mon == 12), mon % 12 + 1, 1) - dt.timedelta(days=1)
    while d.weekday() != 1:
        d -= dt.timedelta(days=1)
    return d


def leg_greeks(leg: Leg, spot: Optional[float], price: Optional[float], asof: dt.datetime) -> Optional[dict]:
    if not spot or not price or leg.expiry_dt is None:
        return None
    expiry = dt.datetime.combine(leg.expiry_dt, MARKET_CLOSE, tzinfo=IST)
    T = (expiry - asof).total_seconds() / (365.0 * 86400.0)
    if T <= 0:
        return None
    iv = implied_vol(price, spot, leg.strike, T, leg.cepe)
    if iv is None:
        return None
    g = bs_greeks(spot, leg.strike, T, iv, leg.cepe)
    g.update(iv=iv, spot=spot)
    return g


def pos_greeks(leg: Leg, g: Optional[dict]) -> list:
    if not g:
        return [""] * 4
    s = 1 if leg.side == "buy" else -1
    return [round(s * leg.qty * g[k], 4) for k in ("delta", "gamma", "theta", "vega")]


def _parse_date(v) -> dt.date:
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    s = str(v).strip()
    for fmt in (
        "%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%b-%Y", "%d-%b-%y",
        "%d %b %Y", "%d %b %y", "%d%b%Y", "%d%b%y", "%d-%m-%y", "%d/%m/%y",
    ):
        try:
            return dt.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Unrecognised date {v!r}")


def _parse_expiry(v):
    if isinstance(v, dt.datetime):
        v = v.date()
    if isinstance(v, dt.date):
        return v.isoformat(), v
    s = re.sub(r"[\s\-_/]+", "", str(v).strip().lower())
    m = re.fullmatch(r"([a-z]{3})(\d{2})", s)
    if m and m.group(1) in MONTHS:
        return s, None
    d = _parse_date(str(v).strip())
    return d.isoformat(), d


def _parse_time(v) -> Optional[dt.time]:
    if isinstance(v, dt.datetime):
        return v.time()
    if isinstance(v, dt.time):
        return v
    if v:
        for fmt in ("%H:%M:%S", "%H:%M", "%I:%M %p", "%I:%M:%S %p", "%I:%M%p"):
            try:
                return dt.datetime.strptime(str(v).strip(), fmt).time()
            except ValueError:
                pass
    return None


def _norm_cepe(v) -> str:
    t = str(v).strip().upper()
    return {"C": "CE", "CE": "CE", "CALL": "CE", "P": "PE", "PE": "PE", "PUT": "PE"}.get(t, t)


def _norm_side(v) -> str:
    t = str(v).strip().lower()
    return {"b": "buy", "buy": "buy", "s": "sell", "sell": "sell"}.get(t, t)


INPUT_TAB_NAMES = ("input", "Input")


def _parse_rows_to_legs(rows: List[list], sheet_name: str, seen: Dict[str, int], legs: List[Leg]) -> None:
    if len(rows) < 2:
        return
    head = {
        re.sub(r"[\s_]+", "", str(v).strip().lower()): i
        for i, v in enumerate(rows[0]) if v not in (None, "")
    }
    need = ["entry", "entrytime", "strategy", "strike", "cepe", "lots", "premium", "expiry"]
    if any(h not in head for h in need):
        return
    has_buysell = "buysell" in head
    for row in rows[1:]:
        g = lambda k: row[head[k]] if k in head and head[k] < len(row) else None
        strat = g("strategy") or sheet_name
        core_names = ("entry", "strike", "cepe", "lots", "expiry")
        core = [g(k) for k in core_names]
        if any(v in (None, "") for v in core):
            continue
        opt = lambda *names: next(
            (row[head[n]] for n in names if n in head and head[n] < len(row) and row[head[n]] not in (None, "")),
            None,
        )
        try:
            raw_lots_str = str(g("lots")).replace(",", "").strip()
            raw_lots_num = float(raw_lots_str)
            if raw_lots_num == 0:
                continue
            raw_side = str(g("buysell")).strip() if has_buysell and g("buysell") not in (None, "") else ""
            if raw_side:
                side = _norm_side(raw_side)
                lots_val = abs(int(raw_lots_num))
            else:
                # Infer buy/sell from sign of lots: e.g. 65 or 2 -> buy, -65 or -2 -> sell
                side = "sell" if raw_lots_num < 0 else "buy"
                lots_val = abs(int(raw_lots_num))

            exp_label, exp_req = _parse_expiry(g("expiry"))
            leg = Leg(
                strategy=str(strat).strip(),
                entry_date=_parse_date(g("entry")),
                entry_time=_parse_time(g("entrytime")),
                expiry=exp_label,
                expiry_req=exp_req,
                strike=int(float(str(g("strike")).replace(",", "").strip())),
                cepe=_norm_cepe(g("cepe")),
                side=side,
                lots=lots_val,
                entry=(float(str(g("premium")).replace(",", "").strip()) if g("premium") not in (None, "") else None),
            )
        except ValueError as e:
            print(f"  WARNING: sheet '{sheet_name}' row skipped ({e}): {row[:9]}")
            continue
        if leg.cepe not in ("CE", "PE") or leg.side not in ("buy", "sell"):
            continue
        ex_px, ex_d = opt("exitpremium", "exitprice"), opt("exit", "exitdate")
        if ex_px is not None:
            try:
                leg.exit_price = float(str(ex_px).replace(",", "").strip())
                leg.exit_date = _parse_date(ex_d) if ex_d is not None else None
                leg.exit_time = _parse_time(opt("exittime"))
                if leg.exit_date is None:
                    leg.exit_price = None
            except ValueError:
                leg.exit_price = leg.exit_date = None
        base = f"{leg.strategy}|{leg.strike}|{leg.cepe}|{leg.expiry}|{leg.side}|{leg.entry_date:%Y%m%d}"
        seen[base] += 1
        leg.key = base if seen[base] == 1 else f"{base}#{seen[base]}"
        legs.append(leg)


def _parse_broker_real_rows(rows: List[list], sheet_name: str, seen: Dict[str, int], legs: List[Leg]) -> int:
    """Parse broker positions export (Symbol, Net Qty, Avg. Price) from tabs starting with 'real'."""
    if len(rows) < 2:
        return 0
    # Find header row containing 'symbol' and 'netqty'
    hdr_idx = None
    head = {}
    for ri, row in enumerate(rows[:5]):
        norm = {re.sub(r"[\s_.]+", "", str(v).strip().lower()): i for i, v in enumerate(row) if v not in (None, "")}
        # Match 'symbol' or 'symbol(17)' etc.
        sym_col = next((i for k, i in norm.items() if k.startswith("symbol")), None)
        qty_col = next((i for k, i in norm.items() if "netqty" in k or k == "qty"), None)
        avg_col = next((i for k, i in norm.items() if "avgprice" in k or "avg" in k), None)
        if sym_col is not None and qty_col is not None and avg_col is not None:
            hdr_idx = ri
            head = {"symbol": sym_col, "qty": qty_col, "avg": avg_col}
            break
    if hdr_idx is None:
        return 0

    added = 0
    today = now_ist().date()
    for row in rows[hdr_idx + 1:]:
        def _cell(k):
            idx = head[k]
            return row[idx] if idx < len(row) else None
        raw_sym = str(_cell("symbol") or "").strip().upper()
        if not raw_sym:
            continue
        # Example: "NIFTY 29DEC26 25500 PE"
        m = re.match(r"^([A-Z]+)\s+(\d{1,2}[A-Z]{3}\d{2})\s+(\d+(?:\.\d+)?)\s+(CE|PE)$", raw_sym)
        if not m:
            continue
        und, exp_str, strike_str, cepe = m.groups()
        if und != UNDERLYING:
            print(f"  NOTE ({sheet_name}): skipping non-{UNDERLYING} position '{raw_sym}'")
            continue
        try:
            net_qty = int(float(str(_cell("qty")).replace(",", "").strip()))
            avg_px = float(str(_cell("avg")).replace(",", "").strip())
        except (TypeError, ValueError):
            continue
        if net_qty == 0:
            continue
        exp_label, exp_req = _parse_expiry(exp_str)
        side = "buy" if net_qty > 0 else "sell"
        abs_qty = abs(net_qty)
        lots = max(1, round(abs_qty / LOT_SIZE_FALLBACK))
        out_name = f"{sheet_name}_view" if not sheet_name.lower().endswith("_view") else sheet_name
        leg = Leg(
            strategy=out_name,
            entry_date=today,
            entry_time=None,
            expiry=exp_label,
            expiry_req=exp_req,
            strike=int(float(strike_str)),
            cepe=cepe,
            side=side,
            lots=lots,
            entry=avg_px,
            lot_size=LOT_SIZE_FALLBACK,
        )
        # Store exact broker qty so odd lots (if any) stay exact after attach_symbols
        leg._exact_qty = abs_qty
        base = f"{leg.strategy}|{leg.strike}|{leg.cepe}|{leg.expiry}|{leg.side}|{leg.entry_date:%Y%m%d}"
        seen[base] += 1
        leg.key = base if seen[base] == 1 else f"{base}#{seen[base]}"
        legs.append(leg)
        added += 1
    return added


def read_legs(sh=None) -> Tuple[List[Leg], str]:
    legs: List[Leg] = []
    seen: Dict[str, int] = defaultdict(int)
    sources: List[str] = []

    if sh is not None:
        all_ws = sh.worksheets()
        ws_by_lower = {w.title.strip().lower(): w for w in all_ws}

        # 1) Standard paper legs from 'input' / 'Input'
        for cand in INPUT_TAB_NAMES:
            ws = ws_by_lower.get(cand.lower())
            if ws is not None:
                rows = ws.get_all_values()
                before = len(legs)
                _parse_rows_to_legs(rows, ws.title, seen, legs)
                if len(legs) > before:
                    sources.append(f"tab '{ws.title}'")
                break

        # 2) Any broker-format tab starting with 'real' (e.g. real1, real2) — skip generated *_view tabs
        for ws in all_ws:
            t_low = ws.title.strip().lower()
            if t_low.startswith("real") and not t_low.endswith("_view"):
                rows = ws.get_all_values()
                # Try standard format first; if nothing added, try broker positions format
                before = len(legs)
                _parse_rows_to_legs(rows, ws.title, seen, legs)
                if len(legs) == before:
                    _parse_broker_real_rows(rows, ws.title, seen, legs)
                if len(legs) > before:
                    # Keep raw real* tab untouched by routing any standard-format legs to <tab>_view too
                    for lg in legs[before:]:
                        if lg.strategy == ws.title:
                            lg.strategy = f"{ws.title}_view"
                    sources.append(f"tab '{ws.title}'")

        if legs:
            return legs, "Google Sheet (" + ", ".join(sources) + ")"

    # 3) Fallback to local j27.xlsx if Google Sheet has no valid legs
    if not Path(INPUT_FILE).exists():
        sys.exit(f"No valid legs found in Google Sheet ('input' / 'real*') and local file {INPUT_FILE} not found.")
    wb = openpyxl.load_workbook(INPUT_FILE, data_only=True)
    skip_sheets = {"Summary", "History", "EntryData", "FilledPremiums", "Guide"}
    for sheet_name in [s for s in wb.sheetnames if s not in skip_sheets]:
        ws = wb[sheet_name]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        _parse_rows_to_legs(rows, sheet_name, seen, legs)
    return legs, INPUT_FILE


# ----------------------------------------------------------------------------------
# Upstox data layer (headless, Analytics Token or env UPSTOX_ACCESS_TOKEN)
# ----------------------------------------------------------------------------------
class UpstoxAuthError(Exception):
    pass


class UpstoxAPI:
    def __init__(self, token: str):
        self.token = token
        self.s = requests.Session()
        self.s.headers.update({"Accept": "application/json", "User-Agent": UA, "Authorization": f"Bearer {token}"})

    def _get(self, path: str, query: str = "") -> dict:
        url = UPSTOX_BASE + path + (("?" + query) if query else "")
        for attempt in range(5):
            r = self.s.get(url, timeout=30)
            if r.status_code == 401:
                raise UpstoxAuthError(r.text[:300])
            if r.status_code == 429:
                time.sleep(2 ** (attempt + 1))
                continue
            if r.status_code != 200:
                raise RuntimeError(f"Upstox HTTP {r.status_code} for {path}: {r.text[:300]}")
            return r.json()
        return {}

    def ltp(self, keys: List[str]) -> Dict[str, float]:
        out: Dict[str, float] = {}
        keys = [k for k in keys if k]
        for i in range(0, len(keys), 100):
            batch = keys[i:i + 100]
            r = self._get("/v3/market-quote/ltp", "instrument_key=" + ",".join(quote(k, safe="") for k in batch))
            alt = {k.replace("|", ":"): k for k in batch}
            for dkey, v in (r.get("data") or {}).items():
                tok = v.get("instrument_token") or alt.get(dkey)
                if tok and v.get("last_price") is not None:
                    out[tok] = float(v["last_price"])
            time.sleep(0.2)
        return out

    def _candles(self, key: str, unit: str, interval: int, frm: dt.date, to: dt.date) -> list:
        path = f"/v3/historical-candle/{quote(key, safe='')}/{unit}/{interval}/{to}/{frm}"
        return (self._get(path).get("data") or {}).get("candles") or []

    def daily_closes(self, key: str, start: dt.date, end: dt.date) -> Dict[dt.date, float]:
        out: Dict[dt.date, float] = {}
        s0 = start
        while s0 <= end:
            e0 = min(end, s0 + dt.timedelta(days=300))
            for c in self._candles(key, "days", 1, s0, e0):
                out[dt.datetime.fromisoformat(c[0]).date()] = float(c[4])
            s0 = e0 + dt.timedelta(days=1)
        return out

    def intraday_spot(self, day: dt.date, key: Optional[str] = None) -> list:
        key = key or SPOT_SYMBOL
        if day >= now_ist().date():
            r = self._get(f"/v3/historical-candle/intraday/{quote(key, safe='')}/minutes/1")
            candles = (r.get("data") or {}).get("candles") or []
        else:
            candles = self._candles(key, "minutes", 1, day, day)
        out = []
        for c in candles:
            ts = dt.datetime.fromisoformat(c[0]).astimezone(IST)
            if ts.date() == day:
                out.append((ts, float(c[1]), float(c[4])))
        out.sort(key=lambda x: x[0])
        return out


def get_upstox() -> UpstoxAPI:
    tok = (os.getenv("UPSTOX_ACCESS_TOKEN") or "").strip()
    if not tok:
        sys.exit("UPSTOX_ACCESS_TOKEN environment variable is missing.")
    api = UpstoxAPI(tok)
    if not api.ltp([SPOT_SYMBOL]):
        sys.exit("Upstox token check failed (no spot price returned).")
    return api


def load_upstox_master() -> dict:
    path = Path(UPSTOX_INSTR_CACHE)
    fresh = path.exists() and dt.datetime.fromtimestamp(path.stat().st_mtime).date() == dt.date.today()
    if not fresh:
        r = requests.get(UPSTOX_INSTR_URL, headers={"User-Agent": UA}, timeout=60)
        r.raise_for_status()
        path.write_bytes(r.content)
    with gzip.open(path, "rt", encoding="utf-8") as f:
        rows = json.load(f)
    out: dict = {}
    for r in rows:
        if r.get("segment") != "NSE_FO" or r.get("instrument_type") not in ("CE", "PE"):
            continue
        names = {str(r.get(k, "")).upper() for k in ("underlying_symbol", "asset_symbol", "name")}
        if UNDERLYING not in names or not r.get("expiry"):
            continue
        exp = dt.datetime.fromtimestamp(float(r["expiry"]) / 1000.0, IST).date()
        out.setdefault((r["instrument_type"], int(float(r["strike_price"]))), []).append(
            (exp, r["instrument_key"], int(float(r.get("lot_size") or LOT_SIZE_FALLBACK)))
        )
    return out


def attach_symbols(legs: List[Leg]) -> None:
    master = load_upstox_master()
    for leg in legs:
        every = master.get((leg.cepe, leg.strike), [])
        if leg.expiry_req:
            cands = [c for c in every if c[0] == leg.expiry_req]
            if not cands:
                same_month = [c for c in every if (c[0].year, c[0].month) == (leg.expiry_req.year, leg.expiry_req.month)]
                if same_month:
                    cands = [max(same_month)]
        else:
            mon, yr = MONTHS.get(leg.expiry[:3]), 2000 + int(leg.expiry[3:])
            cands = [c for c in every if (c[0].year, c[0].month) == (yr, mon)]
            cands = [max(cands)] if cands else []
        if cands:
            leg.expiry_dt, leg.symbol, leg.lot_size = cands[0]
            if hasattr(leg, "_exact_qty") and leg.lot_size:
                leg.lots = max(1, round(leg._exact_qty / leg.lot_size))
        else:
            leg.symbol, leg.lot_size = "", LOT_SIZE_FALLBACK
            leg.expiry_dt = leg.expiry_req or resolve_expiry(leg.expiry, None)


# ----------------------------------------------------------------------------------
# Google Sheets connection & state persistence
# ----------------------------------------------------------------------------------
def get_gsheet_clients():
    sa_raw = (os.getenv("GCP_SA_KEY") or "").strip()
    sheet_id = (os.getenv("SHEET_ID") or "").strip()
    if not sa_raw or not sheet_id:
        sys.exit("GCP_SA_KEY and SHEET_ID environment variables are required.")
    info = json.loads(sa_raw)
    creds = Credentials.from_service_account_info(info, scopes=SCOPES)
    gc = gspread.authorize(creds)
    sh = gc.open_by_key(sheet_id)
    service = build("sheets", "v4", credentials=creds, cache_discovery=False)
    return sh, service, sheet_id


def _ensure_tab(sh, title: str, rows: int = 200, cols: int = 40):
    try:
        ws = sh.worksheet(title)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows=rows, cols=cols)
    return ws


def load_state_gsheet(sh):
    hist, store, filled = {}, {}, {}
    existing = {w.title: w for w in sh.worksheets()}

    if "History" in existing:
        vals = existing["History"].get_all_values()
        for r in vals[1:]:
            if len(r) >= 7 and r[0] and r[2]:
                try:
                    d = _parse_date(r[0])
                except ValueError:
                    continue
                row_pad = list(r) + [""] * max(0, 14 - len(r))
                hist[(d, r[2])] = [d] + row_pad[1:14]

    if "EntryData" in existing:
        vals = existing["EntryData"].get_all_values()
        for r in vals[1:]:
            if len(r) >= 2 and r[0]:
                def _f(idx):
                    try:
                        return float(r[idx]) if idx < len(r) and r[idx] != "" else None
                    except ValueError:
                        return None
                store[r[0]] = {
                    "spot": _f(1), "iv": _f(2), "delta": _f(3),
                    "gamma": _f(4), "theta": _f(5), "vega": _f(6),
                    "source": r[7] if len(r) > 7 else "",
                }

    if "FilledPremiums" in existing:
        vals = existing["FilledPremiums"].get_all_values()
        for r in vals[1:]:
            if len(r) >= 4 and r[0] and r[1] != "":
                try:
                    filled[str(r[0])] = [float(r[1]), r[2], str(r[3])]
                except ValueError:
                    pass
    return hist, store, filled


def fill_missing_premiums(api: UpstoxAPI, legs: List[Leg], filled: Dict[str, list]) -> List[Leg]:
    today = now_ist().date()
    out = []
    for leg in legs:
        if leg.entry is None:
            c = filled.get(leg.key)
            if c and c[2] == str(leg.entry_time):
                leg.entry = c[0]
                out.append(leg)
                continue
            px, src = None, ""
            if leg.symbol:
                try:
                    if leg.entry_time:
                        asof = dt.datetime.combine(leg.entry_date, leg.entry_time, tzinfo=IST)
                        cs = api.intraday_spot(leg.entry_date, leg.symbol)
                        if cs:
                            before = [x for x in cs if x[0] <= asof]
                            px, src = (before[-1] if before else cs[0])[1], "1-minute price at the entry time"
                    if px is None:
                        if leg.entry_date >= today:
                            px, src = api.ltp([leg.symbol]).get(leg.symbol), "live price"
                        else:
                            px, src = api.daily_closes(leg.symbol, leg.entry_date, leg.entry_date).get(leg.entry_date), "close of the entry date"
                except Exception as e:
                    print(f"  could not fetch entry price for {leg.strategy} {leg.label}: {e}")
            if px is None:
                print(f"  WARNING: {leg.strategy} {leg.label}: no premium found - leg skipped")
                continue
            leg.entry = round(float(px), 2)
            filled[leg.key] = [leg.entry, src, str(leg.entry_time)]
        out.append(leg)
    return out


def entry_spot(leg: Leg, candles: list, daily_spots: dict):
    d = leg.entry_date
    if leg.entry_time:
        asof = dt.datetime.combine(d, leg.entry_time, tzinfo=IST)
        if candles:
            pick = None
            for c in candles:
                if c[0] <= asof:
                    pick = c
                else:
                    break
            pick = pick or candles[0]
            return pick[1], asof, "entry-calc (1-min spot)"
    else:
        asof = dt.datetime.combine(d, MARKET_CLOSE, tzinfo=IST)
        if candles:
            return candles[-1][2], asof, "entry-calc (day close)"
    sp = daily_spots.get(d)
    if sp:
        return sp, asof, "entry-calc (daily close approx)"
    return None, asof, "unavailable"


def entry_reusable(g: Optional[dict]) -> bool:
    return bool(g) and g.get("delta") is not None and str(g.get("source", "")).startswith(("entry", "manual"))


def compute_entry_greeks(api: UpstoxAPI, legs: List[Leg], store: dict, daily_spots: dict) -> None:
    need = [l for l in legs if not entry_reusable(store.get(l.key))]
    candles_by_day = {}
    for d in sorted({l.entry_date for l in need}):
        try:
            candles_by_day[d] = api.intraday_spot(d)
        except Exception as e:
            print(f"  intraday spot for {d} failed: {e}")
            candles_by_day[d] = []
        time.sleep(0.2)
    for l in need:
        sp, asof, src = entry_spot(l, candles_by_day.get(l.entry_date, []), daily_spots)
        g = leg_greeks(l, sp, l.entry, asof) if sp else None
        store[l.key] = {
            "spot": sp, "iv": (g or {}).get("iv"), "delta": (g or {}).get("delta"),
            "gamma": (g or {}).get("gamma"), "theta": (g or {}).get("theta"),
            "vega": (g or {}).get("vega"), "source": src if g else "unavailable",
        }
    for l in legs:
        l.g_entry = store.get(l.key)


def drop_stale_history(hist: dict, legs: List[Leg], rebuild: bool = False) -> None:
    by_key = {l.key: l for l in legs}
    bad = []
    for k, row in hist.items():
        leg = by_key.get(k[1])
        if leg is None:
            continue
        if rebuild:
            bad.append(k)
            continue
        try:
            if leg.closed(k[0]) and abs(float(row[5]) - leg.exit_price) > 1e-6:
                bad.append(k)
            elif abs(float(row[4]) - leg.entry) > 1e-6 or abs(leg.pnl(float(row[5])) - float(row[6])) > 0.05:
                bad.append(k)
        except (TypeError, ValueError, IndexError):
            bad.append(k)
    for k in bad:
        del hist[k]


def _bs_expr(S, K, T, V, F, r, q) -> str:
    d1 = f"((LN({S}/{K})+({r}-{q}+0.5*{V}^2)*{T})/({V}*SQRT({T})))"
    d2 = f"({d1}-{V}*SQRT({T}))"
    call = f"({S}*EXP(-{q}*{T})*NORMSDIST({d1})-{K}*EXP(-{r}*{T})*NORMSDIST({d2}))"
    put = f"({K}*EXP(-{r}*{T})*NORMSDIST(-{d2})-{S}*EXP(-{q}*{T})*NORMSDIST(-{d1}))"
    return f"({F}*{call}+(1-{F})*{put})"


def _d1_expr(S, K, T, V, r, q) -> str:
    return f"((LN({S}/{K})+({r}-{q}+0.5*{V}^2)*{T})/({V}*SQRT({T})))"


class SheetGrid:
    """In-memory 2D grid pushed to Google Sheets in a single batchUpdate."""
    def __init__(self):
        self.cells: Dict[tuple, object] = {}
        self.max_r = 1
        self.max_c = 1

    def set(self, r: int, c: int, val):
        if val is None:
            val = ""
        self.cells[(r, c)] = val
        if r > self.max_r:
            self.max_r = r
        if c > self.max_c:
            self.max_c = c

    def row_hdr(self, r: int, labels: list, c_start: int = 1):
        for i, v in enumerate(labels):
            self.set(r, c_start + i, v)

    def to_matrix(self) -> list:
        mat = [[""] * self.max_c for _ in range(self.max_r)]
        for (r, c), v in self.cells.items():
            mat[r - 1][c - 1] = v
        return mat


def _build_strategy_grid(name: str, legs: List[Leg], dates: List[dt.date], ts: dt.datetime, spot: Optional[float], sheet_id: int):
    g = SheetGrid()
    n = len(legs)
    first, tot = 7, 7 + n
    last = tot - 1

    g.set(1, 1, f"Strategy {name}")
    g.set(2, 1, "Strategy PnL (Rs)")
    g.set(2, 3, f"=L{tot}")
    g.set(3, 1, "Net premium (+cr / -dr)")
    g.set(3, 3, f"=M{tot}")
    g.set(4, 1, "Last updated")
    g.set(4, 3, ts.strftime("%Y-%m-%d %H:%M:%S"))

    g.row_hdr(6, [
        "Entry date", "Entry time", "Expiry", "Strike", "CE/PE", "Buy/Sell", "Lots",
        "Lot size", "Qty", "Entry premium", "LTP", "PnL (Rs)", "Net premium (Rs)",
        "Instrument key", "Leg key", "Exit (booked)", "Include",
    ])
    for i, leg in enumerate(legs):
        r = first + i
        g.set(r, 1, leg.entry_date.isoformat())
        g.set(r, 2, leg.entry_time.strftime("%H:%M") if leg.entry_time else "")
        g.set(r, 3, leg.expiry_req.isoformat() if leg.expiry_req else leg.expiry)
        g.set(r, 4, leg.strike)
        g.set(r, 5, leg.cepe)
        g.set(r, 6, leg.side)
        g.set(r, 7, leg.lots)
        g.set(r, 8, leg.lot_size)
        g.set(r, 9, f"=G{r}*H{r}")
        g.set(r, 10, leg.entry)
        g.set(r, 11, leg.ltp if leg.ltp is not None else "")
        g.set(r, 12, f'=IF(AND(Q{r},K{r}<>""),IF(F{r}="buy",1,-1)*(K{r}-J{r})*I{r},0)')
        g.set(r, 13, f'=IF(Q{r},IF(F{r}="buy",-1,1)*J{r}*I{r},0)')
        g.set(r, 14, leg.symbol)
        g.set(r, 15, leg.key)
        if leg.exit_price is not None and leg.exit_date:
            g.set(r, 16, f"{leg.exit_date:%d-%b-%y} @ {leg.exit_price:,.2f}")
        g.set(r, 17, True)

    g.set(tot, 1, "Total")
    g.set(tot, 12, f"=SUM(L{first}:L{last})")
    g.set(tot, 13, f"=SUM(M{first}:M{last})")

    def greek_block(title: str, top: int, attr: str) -> int:
        g.set(top, 1, title)
        g.row_hdr(top + 1, [
            "Leg", "Spot", "IV", "Delta", "Gamma", "Theta/day", "Vega/1% IV",
            "Position delta", "Position gamma", "Position theta (Rs/day)", "Position vega (Rs/vol pt)",
        ])
        for i, leg in enumerate(legs):
            r, lr = top + 2 + i, first + i
            gk = getattr(leg, attr)
            g.set(r, 1, leg.label)
            for j, k in enumerate(["spot", "iv", "delta", "gamma", "theta", "vega"]):
                g.set(r, 2 + j, gk[k] if gk and gk.get(k) is not None else "")
            for j in range(4):
                src = L(4 + j)
                g.set(r, 8 + j, f'=IF(OR(NOT($Q${lr}),{src}{r}=""),"",IF($F${lr}="buy",1,-1)*$I${lr}*{src}{r})')
        tr = top + 2 + n
        g.set(tr, 1, "Strategy total")
        for j in range(4):
            g.set(tr, 8 + j, f"=SUM({L(8 + j)}{top + 2}:{L(8 + j)}{tr - 1})")
        return tr

    g1tot = greek_block("Greeks at entry", tot + 3, "g_entry")
    g2tot = greek_block("Greeks live", g1tot + 3, "g_live")

    t0 = g2tot + 3
    g.set(t0, 1, "Day-wise PnL and greeks")
    hdr = t0 + 1
    g.row_hdr(hdr, ["Date"] + [lg.label for lg in legs] + ["Strategy PnL", "Day change", "Delta", "Gamma", "Theta/day", "Vega/vol pt"])
    pcol, ccol = 2 + n, 3 + n
    for j, d in enumerate(dates):
        r = hdr + 1 + j
        g.set(r, 1, d.isoformat())
        for i in range(n):
            g.set(r, 2 + i, f"=SUMIFS(History!$G:$G,History!$A:$A,$A{r},History!$C:$C,$O${first + i})")
        g.set(r, pcol, f"=SUM({L(2)}{r}:{L(1 + n)}{r})")
        g.set(r, ccol, f"={L(pcol)}{r}" if j == 0 else f"={L(pcol)}{r}-{L(pcol)}{r - 1}")
        for k, hc in enumerate("KLMN"):
            g.set(r, ccol + 1 + k, f'=SUMIFS(History!${hc}:${hc},History!$A:$A,$A{r},History!$B:$B,"{name}")')

    # Formatting / chart requests for Sheets API
    reqs = [
        {"updateSheetProperties": {
            "properties": {"sheetId": sheet_id, "gridProperties": {"frozenRowCount": 6}},
            "fields": "gridProperties.frozenRowCount",
        }},
        {"repeatCell": {
            "range": _grid_range(sheet_id, 6, 1, 6, 17),
            "cell": {"userEnteredFormat": {
                "backgroundColor": _hex("1F3864"),
                "textFormat": {"bold": True, "foregroundColor": _hex("FFFFFF")},
                "horizontalAlignment": "CENTER",
            }},
            "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)",
        }},
        {"repeatCell": {
            "range": _grid_range(sheet_id, tot, 1, tot, 17),
            "cell": {"userEnteredFormat": {
                "backgroundColor": _hex("F2F2F2"),
                "textFormat": {"bold": True},
            }},
            "fields": "userEnteredFormat(backgroundColor,textFormat)",
        }},
        {"setDataValidation": {
            "range": _grid_range(sheet_id, first, 17, last, 17),
            "rule": {"condition": {"type": "BOOLEAN"}, "strict": True},
        }},
    ]

    # Navy header styling for Greek blocks & Day-wise table
    for hdr_row, c1, c2 in [
        (tot + 4, 1, 11),           # Greeks at entry
        (g1tot + 4, 1, 11),         # Greeks live
        (t0 + 1, 1, ccol + 4),      # Day-wise PnL & Greeks
    ]:
        reqs.append({"repeatCell": {
            "range": _grid_range(sheet_id, hdr_row, c1, hdr_row, c2),
            "cell": {"userEnteredFormat": {
                "backgroundColor": _hex("1F3864"),
                "textFormat": {"bold": True, "foregroundColor": _hex("FFFFFF")},
                "horizontalAlignment": "CENTER",
            }},
            "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)",
        }})

    # Grey bold total rows for Greek blocks
    for tr_row in (g1tot, g2tot):
        reqs.append({"repeatCell": {
            "range": _grid_range(sheet_id, tr_row, 1, tr_row, 11),
            "cell": {"userEnteredFormat": {
                "backgroundColor": _hex("F2F2F2"),
                "textFormat": {"bold": True},
            }},
            "fields": "userEnteredFormat(backgroundColor,textFormat)",
        }})

    # Scenario panel + native Google Sheets COMBO chart
    today = now_ist().date()
    pc = max(18, n + 10)
    C = lambda k: L(pc + k)
    A = lambda k, row: f"${C(k)}${row}"
    open_pairs = [(i, l) for i, l in enumerate(legs) if not l.closed(today)]
    closed_rows = [first + i for i, l in enumerate(legs) if l.closed(today)]

    if open_pairs:
        no = len(open_pairs)
        N_HYP = 4
        strikes = [l.strike for _, l in open_pairs]
        spot_val = spot or (sum(strikes) / no)
        ordered = sorted(legs, key=lambda l: (l.entry_date, l.entry_time or dt.time(15, 30)))
        entry_dt = dt.datetime.combine(ordered[0].entry_date, ordered[0].entry_time or dt.time(15, 30))
        entry_sp = next((l.g_entry["spot"] for l in ordered if l.g_entry and l.g_entry.get("spot")), None) or spot_val
        ivd = [
            (l.g_live["iv"] - l.g_entry["iv"]) for _, l in open_pairs
            if l.g_live and l.g_entry and l.g_live.get("iv") is not None and l.g_entry.get("iv") is not None
        ]
        iv_real = sum(ivd) / len(ivd) * 100 if ivd else 0.0

        HY_TITLE, HY_HDR, HY_FIRST = 30, 31, 32
        HY_LAST = HY_FIRST + N_HYP - 1
        GR_HDR = HY_LAST + 3
        hr_hdr = GR_HDR + 6
        hr_first, hr_last = hr_hdr + 1, hr_hdr + no
        hyp_first, hyp_last = hr_last + 1, hr_last + N_HYP
        as_title, as_row = hyp_last + 2, hyp_last + 3
        g_title = as_row + 15
        g_hdr = g_title + 1
        g_first, g_last = g_hdr + 1, g_hdr + N_GRID
        s_title = g_last + 3
        s_hdr, s_first = s_title + 1, s_title + 2

        S_LIVE, RF, DY, IVDEF = A(1, as_row), A(1, as_row + 1), A(1, as_row + 2), A(1, as_row + 3)
        ENTRY_SPOT, ENTRY_DT, REALZ = A(1, as_row + 4), A(1, as_row + 5), A(1, as_row + 6)
        LOTSZ, TARGET, DTGT = A(1, as_row + 7), A(1, as_row + 8), A(1, as_row + 9)
        SIG, TPOP, ADJ_ON = A(1, as_row + 10), A(1, as_row + 11), A(1, as_row + 12)
        MV, IVC, DAYS = A(1, 2), A(1, 3), A(1, 4)
        MV_REAL, IVC_REAL, DAYS_REAL = A(2, 2), A(2, 3), A(2, 4)
        S_SCEN = A(1, 5)
        rm_title_r, rm_ctrl_r, rm_hdr_r, rm_first_r = 31, 32, 34, 35
        rm_c = pc + 15  # Completely clear of Leg parameters (pc..pc+13) and What-if legs
        DOWN_IV = f"${L(rm_c + 1)}${rm_ctrl_r}"
        UP_IV = f"${L(rm_c + 3)}${rm_ctrl_r}"
        IV_MULT = f"${L(rm_c + 5)}${rm_ctrl_r}"

        def rng(k, last_r=hr_last):
            return f"${C(k)}${hr_first}:${C(k)}${last_r}"

        SG, QT, KS, FL, EN, EXPD, IVB, TT, TS, IVS, TTG = (rng(k) for k in (1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 13))
        SGA, QTA, KSA, FLA, ENA, IVBA, TTGA = (rng(k, hyp_last) for k in (1, 2, 3, 4, 5, 7, 13))
        bsf = lambda S, K, T, V, F: _bs_expr(S, K, T, V, F, RF, DY)
        tgt_pnl = lambda S: f"(SUMPRODUCT({SG}*{QT}*({bsf(S, KS, TTG, IVB, FL)}-{EN}))+{REALZ})"
        adj_pnl = lambda S: f"(SUMPRODUCT({SGA}*{QTA}*({bsf(S, KSA, TTGA, IVBA, FLA)}-{ENA}))+{REALZ})"
        tod_pnl = lambda S: f"(SUMPRODUCT({SG}*{QT}*({bsf(S, KS, TT, IVB, FL)}-{EN}))+{REALZ})"

        g.set(1, pc, f"Payoff chart & scenario simulator - {name}")
        for i, lab in enumerate(["Spot move vs entry (%)", "IV change vs entry (vol pts)", "Days since entry"]):
            g.set(2 + i, pc, lab)
            g.set(2 + i, pc + 1, f"={A(2, 2 + i)}")
        g.set(5, pc, "Scenario NIFTY spot")
        g.set(5, pc + 1, f"={ENTRY_SPOT}*(1+{MV}/100)")
        g.set(2, pc + 2, f"=IFERROR(({S_LIVE}/{ENTRY_SPOT}-1)*100,0)")
        g.set(3, pc + 2, round(iv_real, 4))
        g.set(4, pc + 2, f"=$C$4-{ENTRY_DT}")

        # Yellow input styling + dropdowns
        reqs.append({"repeatCell": {
            "range": _grid_range(sheet_id, 2, pc + 1, 4, pc + 1),
            "cell": {"userEnteredFormat": {"backgroundColor": _hex("FFF2CC")}},
            "fields": "userEnteredFormat.backgroundColor",
        }})
        for row_i, items in ((2, SPOT_MOVES), (3, IV_MOVES), (4, DAY_STEPS)):
            reqs.append({"setDataValidation": {
                "range": _grid_range(sheet_id, row_i, pc + 1, row_i, pc + 1),
                "rule": {
                    "condition": {"type": "ONE_OF_LIST", "values": [{"userEnteredValue": x} for x in items]},
                    "showCustomUi": True, "strict": False,
                },
            }})

        res = [
            ("Actual P&L (market)", "=$C$2"),
            ("P&L at scenario (model)", f"=SUM({rng(12)})+{REALZ}"),
            ("P&L at target date @ scenario spot", f"={tgt_pnl(S_SCEN)}"),
            ("Scenario vs today (model)", f"={C(5)}3-{tod_pnl(S_LIVE)}"),
        ]
        for i, (lab, fml) in enumerate(res):
            g.set(2 + i, pc + 3, lab)
            g.set(2 + i, pc + 5, fml)

        # Stats grid
        lo_w = int(math.ceil(spot_val * (1 - STATS_WINDOW) / 50.0) * 50)
        hi_w = int(math.floor(spot_val * (1 + STATS_WINDOW) / 50.0) * 50)
        far_hi = int(math.ceil(max(spot_val, max(strikes)) * 1.4 / 50.0) * 50)
        pts = set(range(lo_w, hi_w + 1, 50)) | {1, far_hi} | {int(k) for k in strikes}
        pts |= set(range(STATS_COARSE_STEP, lo_w, STATS_COARSE_STEP)) | set(range((hi_w // STATS_COARSE_STEP + 1) * STATS_COARSE_STEP, far_hi, STATS_COARSE_STEP))
        s_vals = sorted(pts)
        NS = len(s_vals)
        SC = lambda k: f"${C(k)}${s_first}:${C(k)}${s_first + NS - 1}"
        PB, PA, CDF, MB, MA, BEB, BEA = SC(1), SC(2), SC(3), SC(4), SC(5), SC(6), SC(7)
        idx_last = lambda R: f"INDEX({R},{NS})"
        idx_prev = lambda R: f"INDEX({R},{NS - 1})"

        def stat_block(P, BE, MASS, lab_c, val_c, prefix, wrap):
            mp = f'IF(AND({idx_last(P)}=MAX({P}),{idx_last(P)}>{idx_prev(P)}),"Unlimited",MAX({P}))'
            ml = f'IF(AND({idx_last(P)}=MIN({P}),{idx_last(P)}<{idx_prev(P)}),"Unlimited",MIN({P}))'
            be = "&".join(
                f'IFERROR({"" if k == 1 else chr(34) + "  |  " + chr(34) + "&"}TEXT(SMALL({BE},{k}),"#,##0"),"{"None" if k == 1 else ""}")'
                for k in range(1, 5)
            )
            pop = f"SUM({MASS})+IF(INDEX({P},1)>0,INDEX({CDF},1),0)+IF(INDEX({P},{NS})>0,1-INDEX({CDF},{NS}),0)"
            for i, (lab, fml) in enumerate([
                (f"{prefix}Max profit", mp), (f"{prefix}Max loss", ml),
                (f"{prefix}Breakeven(s)", be), (f"{prefix}Prob. of profit", pop),
            ]):
                g.set(2 + i, lab_c, lab)
                g.set(2 + i, val_c, "=" + wrap(fml))

        g.set(1, pc + 7, f'="Current position - payoff at "&TEXT({TARGET},"dd-mmm-yy")')
        stat_block(PB, BEB, MB, pc + 7, pc + 9, "", lambda f: f)
        g.set(1, pc + 11, "With adjustment (what-if legs below)")
        stat_block(PA, BEA, MA, pc + 11, pc + 13, "Adj. ", lambda f: f'IF({ADJ_ON}=0,"-",{f})')

        # What-if legs
        g.set(HY_TITLE, pc, "Adjustment simulator - what-if legs (set On=1 to include)")
        g.row_hdr(HY_HDR, [
            "On (1/0)", "Buy/Sell", "CE/PE", "Strike", "Lots", "Premium (blank=model)",
            "Expiry date (blank=target)", "Model price", "Premium used", "Delta", "Theta/day", "Vega/vol pt",
        ], pc)
        for j in range(N_HYP):
            ir, hrw = HY_FIRST + j, hyp_first + j
            for k, v in enumerate([0, "sell", "CE", "", 1, "", ""]):
                g.set(ir, pc + k, v)
            hs = lambda k: f"${C(k)}{hrw}"
            g.set(ir, pc + 7, "=" + bsf(S_LIVE, hs(3), hs(8), hs(7), hs(4)))
            g.set(ir, pc + 8, f"={hs(5)}")
            d1 = _d1_expr(S_LIVE, hs(3), hs(8), hs(7), RF, DY)
            d2 = f"({d1}-{hs(7)}*SQRT({hs(8)}))"
            phi = f"(EXP(-{d1}^2/2)/SQRT(2*PI()))"
            eq, er = f"EXP(-{DY}*{hs(8)})", f"EXP(-{RF}*{hs(8)})"
            unit_d = f"IF({hs(4)}=1,{eq}*NORMSDIST({d1}),-{eq}*NORMSDIST(-{d1}))"
            unit_t = (
                f"(-{S_LIVE}*{eq}*{phi}*{hs(7)}/(2*SQRT({hs(8)}))"
                f"+IF({hs(4)}=1,-{RF}*{hs(3)}*{er}*NORMSDIST({d2})+{DY}*{S_LIVE}*{eq}*NORMSDIST({d1}),"
                f"{RF}*{hs(3)}*{er}*NORMSDIST(-{d2})-{DY}*{S_LIVE}*{eq}*NORMSDIST(-{d1})))/365"
            )
            unit_v = f"{S_LIVE}*{eq}*{phi}*SQRT({hs(8)})/100"
            for k, u in enumerate((unit_d, unit_t, unit_v)):
                g.set(ir, pc + 9 + k, f"={hs(1)}*{hs(2)}*{u}")

        g.row_hdr(GR_HDR, ["Position Greeks", "Delta", "Theta/day (Rs)", "Vega (Rs/vol pt)"], pc)
        for k, (gsrc, hc) in enumerate(zip(["H", "J", "K"], [C(9), C(10), C(11)])):
            g.set(GR_HDR + 1, pc + 1 + k, f"=${gsrc}${g2tot}")
            g.set(GR_HDR + 2, pc + 1 + k, f"=SUM({hc}{HY_FIRST}:{hc}{HY_LAST})")
            g.set(GR_HDR + 3, pc + 1 + k, f"={C(1 + k)}{GR_HDR + 1}+{C(1 + k)}{GR_HDR + 2}")
        for r, lab in ((GR_HDR + 1, "Current (live)"), (GR_HDR + 2, "Adjustment adds"), (GR_HDR + 3, "After adjustment")):
            g.set(r, pc, lab)

        # Leg parameters
        g.set(hr_hdr - 1, pc, "Leg parameters (open legs + what-if legs)")
        g.row_hdr(hr_hdr, [
            "Leg", "Sign", "Qty", "Strike", "CE=1/PE=0", "Entry prem", "Expiry", "IV (base)",
            "T today (yrs)", "T scenario", "IV scenario", "Scenario price", "Scenario P&L", "T at target",
        ], pc)
        # Pre-collect valid solved IVs so deep-ITM legs that fail Black-Scholes IV solving
        # borrow the nearest valid strike's IV instead of falling back to Default IV (15%).
        valid_ivs = []
        for _, lg in open_pairs:
            v_iv = (lg.g_live or {}).get("iv") or (lg.g_entry or {}).get("iv")
            if v_iv is not None and v_iv > 0:
                valid_ivs.append((lg.expiry_dt, lg.strike, lg.cepe, v_iv))

        def _nearest_iv(target_leg: Leg):
            if not valid_ivs:
                return None
            # Prefer same expiry + same CE/PE, then same expiry, then any valid leg
            same_exp_cp = [x for x in valid_ivs if x[0] == target_leg.expiry_dt and x[2] == target_leg.cepe]
            same_exp = [x for x in valid_ivs if x[0] == target_leg.expiry_dt]
            pool = same_exp_cp or same_exp or valid_ivs
            best = min(pool, key=lambda x: abs(x[1] - target_leg.strike))
            return best[3]

        for i, (li, leg) in enumerate(open_pairs):
            r, mr = hr_first + i, first + li
            iv = (leg.g_live or {}).get("iv") or (leg.g_entry or {}).get("iv")
            if not iv:
                iv = _nearest_iv(leg)
            g.set(r, pc, leg.label)
            g.set(r, pc + 1, f'=IF($Q{mr},IF($F{mr}="buy",1,-1),0)')
            g.set(r, pc + 2, f"=$I{mr}")
            g.set(r, pc + 3, f"=$D{mr}")
            g.set(r, pc + 4, f'=IF($E{mr}="CE",1,0)')
            g.set(r, pc + 5, f"=$J{mr}")
            g.set(r, pc + 6, (leg.expiry_dt or (dt.date.today() + dt.timedelta(days=30))).isoformat())
            g.set(r, pc + 7, iv if iv else f"={IVDEF}")
            g.set(r, pc + 8, f"=MAX(({C(6)}{r}+15.5/24-$C$4)/365,0.000001)")
            g.set(r, pc + 9, f"=MAX({C(8)}{r}-({DAYS}-{DAYS_REAL})/365,0.000001)")
            g.set(r, pc + 10, f"=IF({IV_MULT}=0,MAX({C(7)}{r}+({IVC}-{IVC_REAL})/100,0.01),MAX({C(7)}{r}*(1+IF({MV}-{MV_REAL}<0,MIN(100,ABS({MV}-{MV_REAL})*{DOWN_IV}*{IV_MULT}),MAX(-60,-({MV}-{MV_REAL})*{UP_IV}*{IV_MULT}))/100),0.01))")
            g.set(r, pc + 11, "=" + bsf(S_SCEN, f"{C(3)}{r}", f"{C(9)}{r}", f"{C(10)}{r}", f"{C(4)}{r}"))
            g.set(r, pc + 12, f"={C(1)}{r}*{C(2)}{r}*({C(11)}{r}-{C(5)}{r})")
            g.set(r, pc + 13, f"=MAX({C(8)}{r}-{DTGT}/365,0.000001)")

        for j in range(N_HYP):
            r, ir = hyp_first + j, HY_FIRST + j
            on, sd, cp, st, lt, pr, ex = (f"${C(k)}{ir}" for k in range(7))
            g.set(r, pc, f'=IF({C(1)}{r}=0,"(what-if leg unused)",{st}&" "&{cp}&" "&{sd}&" (adj)")')
            g.set(r, pc + 1, f'=IF(AND({on}=1,N({st})>0,N({lt})>0),IF(LEFT(LOWER({sd}),1)="b",1,-1),0)')
            g.set(r, pc + 2, f"=N({lt})*{LOTSZ}")
            g.set(r, pc + 3, f"=IF(N({st})>0,{st},{C(3)}${hr_first})")
            g.set(r, pc + 4, f'=IF(LEFT(UPPER({cp}),1)="C",1,0)')
            g.set(r, pc + 5, f"=IF(ISNUMBER({pr}),{pr},{C(7)}{ir})")
            g.set(r, pc + 6, f"=IF(ISNUMBER({ex}),{ex},{TARGET})")
            g.set(r, pc + 7, f"=AVERAGE({IVB})")
            g.set(r, pc + 8, f"=MAX(({C(6)}{r}+15.5/24-$C$4)/365,0.000001)")
            g.set(r, pc + 13, f"=MAX({C(8)}{r}-{DTGT}/365,0.000001)")

        # Assumptions
        g.set(as_title, pc, "Assumptions & entry data")
        for i, (lab, val) in enumerate([
            ("NIFTY spot (live)", spot_val), ("Risk-free rate", RISK_FREE_RATE),
            ("Dividend yield", DIVIDEND_YIELD), ("Default IV (no live IV)", 0.15),
            ("NIFTY spot at first entry", entry_sp), ("First entry date-time", entry_dt.strftime("%Y-%m-%d %H:%M")),
            ("Realized P&L (closed legs)", ("=" + "+".join(f"$L${r}" for r in closed_rows)) if closed_rows else 0),
            ("Lot size (what-if legs)", legs[0].lot_size or LOT_SIZE_FALLBACK),
            ("Target date (payoff line)", f"=MIN({EXPD})"),
            ("Days to target date", f"=MAX({TARGET}+15.5/24-$C$4,0)"),
            ("IV used for probability", f"=AVERAGE({IVB})"),
            ("Years to target (probability)", f"=MAX({DTGT}/365,0.000001)"),
            ("What-if legs active", f"=SUMPRODUCT(ABS(${C(1)}${hyp_first}:${C(1)}${hyp_last}))"),
        ]):
            g.set(as_row + i, pc, lab)
            g.set(as_row + i, pc + 1, val)

        # Payoff table
        g.set(g_title, pc, "Payoff table (NIFTY level vs strategy P&L, Rs)")
        g.row_hdr(g_hdr, [
            "NIFTY", "At target date", "Today (model)", "Scenario", "Profit zone", "Loss zone",
            "Dist to live", "Dist to scenario", "Live spot", "Scenario spot", "With adjustment",
        ], pc)
        lo = min(strikes + [spot_val]) * 0.88
        hi = max(strikes + [spot_val]) * 1.12
        step = max(50, int(round((hi - lo) / (N_GRID - 1) / 50.0)) * 50)
        lo = int(lo // 50 * 50)
        d1r = f"${C(6)}${g_first}:${C(6)}${g_last}"
        d2r = f"${C(7)}${g_first}:${C(7)}${g_last}"
        for i in range(N_GRID):
            r = g_first + i
            S = f"${C(0)}{r}"
            g.set(r, pc, lo + i * step)
            g.set(r, pc + 1, f"={tgt_pnl(S)}")
            g.set(r, pc + 2, f"={tod_pnl(S)}")
            g.set(r, pc + 3, f"=SUMPRODUCT({SG}*{QT}*({bsf(S, KS, TS, IVS, FL)}-{EN}))+{REALZ}")
            g.set(r, pc + 4, f"=MAX({C(1)}{r},0)")
            g.set(r, pc + 5, f"=MIN({C(1)}{r},0)")
            g.set(r, pc + 6, f"=ABS({C(0)}{r}-{S_LIVE})")
            g.set(r, pc + 7, f"=ABS({C(0)}{r}-{S_SCEN})")
            g.set(r, pc + 8, f"=IF({C(6)}{r}=MIN({d1r}),{C(2)}{r},NA())")
            g.set(r, pc + 9, f"=IF({C(7)}{r}=MIN({d2r}),{C(3)}{r},NA())")
            g.set(r, pc + 10, f"=IF({ADJ_ON}=0,{C(1)}{r},{adj_pnl(S)})")

        # Stats grid rows
        g.set(s_title, pc, "Statistics grid")
        g.row_hdr(s_hdr, [
            "NIFTY", "Current position", "With adjustment", "CDF",
            "Prob. mass (cur.)", "Prob. mass (adj.)", "Breakeven (cur.)", "Breakeven (adj.)",
        ], pc)
        cdf_f = lambda x: f"NORMSDIST((LN({x}/{S_LIVE})-({RF}-{DY}-0.5*{SIG}^2)*{TPOP})/({SIG}*SQRT({TPOP})))"
        for i, sv in enumerate(s_vals):
            r = s_first + i
            S = f"${C(0)}{r}"
            g.set(r, pc, sv)
            g.set(r, pc + 1, f"={tgt_pnl(S)}")
            g.set(r, pc + 2, f"=IF({ADJ_ON}=0,{C(1)}{r},{adj_pnl(S)})")
            g.set(r, pc + 3, "=" + cdf_f(S))
            for pcol, kb, km in ((C(1), 6, 4), (C(2), 7, 5)):
                if i < NS - 1:
                    p_i, p_j, s_j = f"{pcol}{r}", f"{pcol}{r + 1}", f"${C(0)}{r + 1}"
                    c_i, c_j, be = f"{C(3)}{r}", f"{C(3)}{r + 1}", f"{C(kb)}{r}"
                    g.set(r, pc + kb, f'=IF(OR(AND({p_i}<0,{p_j}>=0),AND({p_i}>0,{p_j}<=0)),{S}+(0-{p_i})*({s_j}-{S})/({p_j}-{p_i}),"")')
                    g.set(r, pc + km, f"=IF(AND({p_i}>=0,{p_j}>=0,{p_i}+{p_j}>0),{c_j}-{c_i},IF(AND({p_i}<=0,{p_j}<=0),0,IF({p_i}>0,{cdf_f(be)}-{c_i},{c_j}-{cdf_f(be)})))")
                else:
                    g.set(r, pc + kb, "")
                    g.set(r, pc + km, 0)

        # Scenario matrix
        mc = pc + 9
        g.set(8, mc, "Scenario matrix from entry (Rs): NIFTY move vs IV change")
        g.row_hdr(9, ["NIFTY move", "NIFTY level"] + [-15, -10, -5, 0, 5, 10, 15] + ["At target date"], mc)
        moves = list(range(-10, 11))
        for i, mv_pct in enumerate(moves):
            r = 10 + i
            g.set(r, mc, mv_pct)
            g.set(r, mc + 1, f"={ENTRY_SPOT}*(1+${C(9)}{r}/100)")
            S = f"${C(10)}{r}"
            for j in range(7):
                a = f"({IVB}+(${C(11 + j)}$9-{IVC_REAL})/100)"
                V = f"((({a}-0.01)+ABS({a}-0.01))/2+0.01)"
                g.set(r, mc + 2 + j, f"=SUMPRODUCT({SG}*{QT}*({bsf(S, KS, TS, V, FL)}-{EN}))+{REALZ}")
            g.set(r, mc + 9, f"={tgt_pnl(S)}")

        # ------------------------------------------------------------------
        # "Near-to-Real" Forward Time x NIFTY % x Asymmetric IV Matrix
        # ------------------------------------------------------------------
        rm_moves = [-10, -7.5, -5, -3, -2, -1, 0, 1, 2, 3, 5, 7.5, 10]
        rm_days = [0, 1, 2, 3, 5, 7, 10, 15, 30, 45, 60, 90]  # + Target Date column at the end

        g.set(rm_title_r, rm_c, "Near-to-real simulator: Forward Days x NIFTY % (asymmetric IV)")
        g.set(rm_ctrl_r, rm_c, "Down IV%/1% drop")
        g.set(rm_ctrl_r, rm_c + 1, 5.45)
        g.set(rm_ctrl_r, rm_c + 2, "Up IV%/1% rally")
        g.set(rm_ctrl_r, rm_c + 3, 2.28)
        g.set(rm_ctrl_r, rm_c + 4, "IV shock mult.")
        g.set(rm_ctrl_r, rm_c + 5, 1.0)

        rm_hdr_labels = ["NIFTY %", "NIFTY level", "IV adj %"] + [f"'{f'+{d}d'}" if d > 0 else "Today" for d in rm_days] + ["Target date"]
        g.row_hdr(rm_hdr_r, rm_hdr_labels, rm_c)

        for i, mv_pct in enumerate(rm_moves):
            r = rm_first_r + i
            g.set(r, rm_c, mv_pct)
            g.set(r, rm_c + 1, f"={S_LIVE}*(1+${L(rm_c)}{r}/100)")
            # Relative IV % adjustment: e.g. -3% NIFTY -> +3 * 5.45% * mult = +16.35% (capped at +100% / -60%)
            g.set(
                r, rm_c + 2,
                f"=IF(${L(rm_c)}{r}<0,MIN(100,ABS(${L(rm_c)}{r})*{DOWN_IV}*{IV_MULT}),MAX(-60,-${L(rm_c)}{r}*{UP_IV}*{IV_MULT}))"
            )
            S_rm = f"${L(rm_c + 1)}{r}"
            iv_adj_cell = f"${L(rm_c + 2)}{r}"
            V_rm = f"MAX({IVB}*(1+{iv_adj_cell}/100),0.01)"
            for j, dfwd in enumerate(rm_days):
                T_rm = f"MAX({TT}-{dfwd}/365,0.000001)"
                g.set(r, rm_c + 3 + j, f"=SUMPRODUCT({SG}*{QT}*({bsf(S_rm, KS, T_rm, V_rm, FL)}-{EN}))+{REALZ}")
            # Final column: At Target Date (expiry payoff)
            g.set(r, rm_c + 3 + len(rm_days), f"={tgt_pnl(S_rm)}")

        # Styling for Near-to-Real controls, header, and 3-color heatmap
        reqs.append({"repeatCell": {
            "range": _grid_range(sheet_id, rm_ctrl_r, rm_c + 1, rm_ctrl_r, rm_c + 1),
            "cell": {"userEnteredFormat": {"backgroundColor": _hex("FFF2CC")}},
            "fields": "userEnteredFormat.backgroundColor",
        }})
        reqs.append({"repeatCell": {
            "range": _grid_range(sheet_id, rm_ctrl_r, rm_c + 3, rm_ctrl_r, rm_c + 3),
            "cell": {"userEnteredFormat": {"backgroundColor": _hex("FFF2CC")}},
            "fields": "userEnteredFormat.backgroundColor",
        }})
        reqs.append({"repeatCell": {
            "range": _grid_range(sheet_id, rm_ctrl_r, rm_c + 5, rm_ctrl_r, rm_c + 5),
            "cell": {"userEnteredFormat": {"backgroundColor": _hex("FFF2CC")}},
            "fields": "userEnteredFormat.backgroundColor",
        }})
        reqs.append({"repeatCell": {
            "range": _grid_range(sheet_id, rm_hdr_r, rm_c, rm_hdr_r, rm_c + 3 + len(rm_days)),
            "cell": {"userEnteredFormat": {
                "backgroundColor": _hex("1F3864"),
                "textFormat": {"bold": True, "foregroundColor": _hex("FFFFFF")},
                "horizontalAlignment": "CENTER",
            }},
            "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)",
        }})
        reqs.append({"addConditionalFormatRule": {
            "rule": {
                "ranges": [_grid_range(sheet_id, rm_first_r, rm_c + 3, rm_first_r + len(rm_moves) - 1, rm_c + 3 + len(rm_days))],
                "gradientRule": {
                    "minpoint": {"color": _hex("F8696B"), "type": "MIN"},
                    "midpoint": {"color": _hex("FFFFFF"), "type": "NUMBER", "value": "0"},
                    "maxpoint": {"color": _hex("63BE7B"), "type": "MAX"},
                },
            },
            "index": 1,
        }})

        # Scenario Matrix & Payoff Panel navy headers
        for hdr_row, c1, c2 in [
            (HY_HDR, pc, pc + 11),
            (GR_HDR, pc, pc + 3),
            (hr_hdr, pc, pc + 13),
            (g_hdr, pc, pc + 10),
            (s_hdr, pc, pc + 7),
            (9, mc, mc + 9),
        ]:
            reqs.append({"repeatCell": {
                "range": _grid_range(sheet_id, hdr_row, c1, hdr_row, c2),
                "cell": {"userEnteredFormat": {
                    "backgroundColor": _hex("1F3864"),
                    "textFormat": {"bold": True, "foregroundColor": _hex("FFFFFF")},
                    "horizontalAlignment": "CENTER",
                }},
                "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)",
            }})

        # Yellow background for What-if leg input cells
        reqs.append({"repeatCell": {
            "range": _grid_range(sheet_id, HY_FIRST, pc, HY_LAST, pc + 6),
            "cell": {"userEnteredFormat": {"backgroundColor": _hex("FFF2CC")}},
            "fields": "userEnteredFormat.backgroundColor",
        }})

        # 3-color conditional formatting on scenario matrix
        reqs.append({"addConditionalFormatRule": {
            "rule": {
                "ranges": [_grid_range(sheet_id, 10, mc + 2, 9 + len(moves), mc + 9)],
                "gradientRule": {
                    "minpoint": {"color": _hex("F8696B"), "type": "MIN"},
                    "midpoint": {"color": _hex("FFFFFF"), "type": "NUMBER", "value": "0"},
                    "maxpoint": {"color": _hex("63BE7B"), "type": "MAX"},
                },
            },
            "index": 0,
        }})

        # Native Google Sheets COMBO Payoff Chart (LONG_DASHED is valid in Sheets API v4)
        def _src(col_offset: int):
            return {"sources": [_grid_range(sheet_id, g_hdr, pc + col_offset, g_last, pc + col_offset)]}

        reqs.append({"addChart": {
            "chart": {
                "spec": {
                    "title": f"{name} - payoff",
                    "basicChart": {
                        "chartType": "COMBO",
                        "legendPosition": "BOTTOM_LEGEND",
                        "axis": [
                            {"position": "BOTTOM_AXIS", "title": "NIFTY"},
                            {"position": "LEFT_AXIS", "title": "P&L (Rs)"},
                        ],
                        "headerCount": 1,
                        "domains": [{"domain": {"sourceRange": _src(0)}}],
                        "series": [
                            {"series": {"sourceRange": _src(4)}, "type": "AREA", "color": _hex("A9D18E")},
                            {"series": {"sourceRange": _src(5)}, "type": "AREA", "color": _hex("F4A6A6")},
                            {"series": {"sourceRange": _src(1)}, "type": "LINE", "color": _hex("1F3864"), "lineStyle": {"width": 2}},
                            {"series": {"sourceRange": _src(2)}, "type": "LINE", "color": _hex("ED7D31"), "lineStyle": {"width": 2}},
                            {"series": {"sourceRange": _src(3)}, "type": "LINE", "color": _hex("2E9E5B"), "lineStyle": {"width": 2, "type": "MEDIUM_DASHED"}},
                            {"series": {"sourceRange": _src(10)}, "type": "LINE", "color": _hex("7030A0"), "lineStyle": {"width": 2, "type": "LONG_DASHED"}},
                        ],
                    },
                },
                "position": {
                    "overlayPosition": {
                        "anchorCell": {"sheetId": sheet_id, "rowIndex": 8, "columnIndex": pc - 1},
                        "widthPixels": 760,
                        "heightPixels": 380,
                    }
                },
            }
        }})

    return g, reqs, {"first": first, "tot": tot, "n": n}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--rebuild-history", action="store_true", help="recompute ALL saved past rows from market data")
    args = ap.parse_args()

    sh, service, sheet_id = get_gsheet_clients()
    legs, input_src = read_legs(sh)
    attach_symbols(legs)
    api = get_upstox()
    hist, store, filled = load_state_gsheet(sh)
    legs = fill_missing_premiums(api, legs, filled)
    print(f"Loaded {len(legs)} live legs from {input_src} (Upstox -> Google Sheets).")

    if not legs:
        print("No active option legs found. Nothing to update.")
        return

    now = now_ist()
    day = now.date()
    asof = dt.datetime.combine(day, now.time(), tzinfo=IST)
    drop_stale_history(hist, legs, args.rebuild_history)

    start = min(l.entry_date for l in legs)
    syms = sorted({l.symbol for l in legs if l.symbol})
    closes = {s: api.daily_closes(s, start, day - dt.timedelta(days=1)) for s in syms + [SPOT_SYMBOL]}
    spots = closes.get(SPOT_SYMBOL, {})
    last = {}
    d = start
    while d < day:
        if d in spots:
            asof_d = dt.datetime.combine(d, MARKET_CLOSE, tzinfo=IST)
            for leg in legs:
                px = closes.get(leg.symbol, {}).get(d)
                if px is not None:
                    last[leg.symbol] = px
            for leg in legs:
                if leg.entry_date > d or (d, leg.key) in hist:
                    continue
                if leg.closed(d):
                    px, gk = leg.exit_price, None
                else:
                    px = last.get(leg.symbol)
                    if px is None:
                        continue
                    gk = leg_greeks(leg, spots[d], px, asof_d)
                hist[(d, leg.key)] = [
                    d, leg.strategy, leg.key, f"{leg.strategy} {leg.label}",
                    leg.entry, px, round(leg.pnl(px), 2), asof_d.strftime("%Y-%m-%d %H:%M:%S"),
                    spots[d], (gk or {}).get("iv"), *pos_greeks(leg, gk),
                ]
        d += dt.timedelta(days=1)

    live_syms = sorted({l.symbol for l in legs if l.symbol and not l.closed(day)})
    prices = api.ltp(live_syms + [SPOT_SYMBOL])
    spot = prices.get(SPOT_SYMBOL)
    for lg in legs:
        if lg.closed(day):
            lg.ltp, lg.g_live = lg.exit_price, None
            continue
        lg.ltp = prices.get(lg.symbol) if lg.symbol else None
        lg.g_live = leg_greeks(lg, spot, lg.ltp, asof) if lg.ltp else None

    compute_entry_greeks(api, legs, store, spots)

    for leg in legs:
        if leg.ltp is not None and leg.entry_date <= day:
            hist[(day, leg.key)] = [
                day, leg.strategy, leg.key, f"{leg.strategy} {leg.label}",
                leg.entry, leg.ltp, round(leg.pnl(leg.ltp), 2), now.strftime("%Y-%m-%d %H:%M:%S"),
                spot, (leg.g_live or {}).get("iv"), *pos_greeks(leg, leg.g_live),
            ]

    strategies = OrderedDict()
    for leg in legs:
        strategies.setdefault(leg.strategy, []).append(leg)

    def strat_dates(nm, ls):
        s0 = min(l.entry_date for l in ls)
        return sorted({k[0] for k, v in hist.items() if v[1] == nm and k[0] >= s0})

    batch_reqs = []
    pos = {}
    value_data = []

    meta = service.spreadsheets().get(
        spreadsheetId=sheet_id,
        fields="sheets(properties(sheetId,title),charts(chartId))",
    ).execute()
    charts_by_sid = {
        s_obj["properties"]["sheetId"]: [ch["chartId"] for ch in s_obj.get("charts", [])]
        for s_obj in meta.get("sheets", [])
    }

    for nm, ls in strategies.items():
        ws = _ensure_tab(sh, nm, rows=400, cols=55)
        for ch_id in charts_by_sid.get(ws.id, []):
            batch_reqs.append({"deleteEmbeddedObject": {"objectId": ch_id}})
        grid, reqs, pinfo = _build_strategy_grid(nm, ls, strat_dates(nm, ls), now, spot, ws.id)
        ws.clear()
        value_data.append({"range": f"'{nm}'!A1", "values": grid.to_matrix()})
        batch_reqs.extend(reqs)
        pos[nm] = pinfo

    # History tab
    ws_h = _ensure_tab(sh, "History", rows=max(200, len(hist) + 20), cols=14)
    ws_h.clear()
    h_rows = [["Date", "Strategy", "Leg key", "Leg", "Entry premium", "LTP (snapshot)", "PnL", "Snapshot time", "Spot", "IV", "Position delta", "Position gamma", "Position theta (Rs/day)", "Position vega (Rs/vol pt)"]]
    for r in sorted(hist.values(), key=lambda x: (x[0], str(x[1]), str(x[2]))):
        h_rows.append([r[0].isoformat() if isinstance(r[0], (dt.date, dt.datetime)) else r[0]] + list(r[1:]))
    value_data.append({"range": "'History'!A1", "values": h_rows})

    # EntryData tab
    ws_e = _ensure_tab(sh, "EntryData", rows=max(100, len(store) + 20), cols=8)
    ws_e.clear()
    live_keys = {l.key for l in legs}
    e_rows = [["Leg key", "Entry spot", "Entry IV", "Delta", "Gamma", "Theta/day", "Vega/1% IV", "Source"]]
    for k, gk in [(k, v) for k, v in store.items() if k in live_keys]:
        e_rows.append([k, gk["spot"], gk["iv"], gk["delta"], gk["gamma"], gk["theta"], gk["vega"], gk.get("source", "")])
    value_data.append({"range": "'EntryData'!A1", "values": e_rows})

    # FilledPremiums tab
    filled_now = [(k, v) for k, v in filled.items() if k in live_keys]
    if filled_now:
        ws_f = _ensure_tab(sh, "FilledPremiums", rows=max(50, len(filled_now) + 10), cols=4)
        ws_f.clear()
        f_rows = [["Leg key", "Premium (from market)", "Source", "Entry time"]]
        for k, v in filled_now:
            f_rows.append([k, v[0], v[1], v[2]])
        value_data.append({"range": "'FilledPremiums'!A1", "values": f_rows})

    # Guide tab (how to use all controls & simulators)
    ws_g = _ensure_tab(sh, "Guide", rows=60, cols=6)
    ws_g.clear()
    guide_rows = [
        ["NIFTY Options Tracker — Quick User Guide", "", ""],
        ["Last updated", now.strftime("%Y-%m-%d %H:%M:%S"), ""],
        [],
        ["Section / Control", "Where to find it", "How to use it"],
        ["Input legs (Paper)", "Tab 'input' (or 'Input')", "Add, edit, or close option legs directly on your phone. Columns: Entry, EntryTime, Strategy, Strike, CE/PE, Lots, Buy/Sell, Premium, Expiry (plus optional ExitDate, ExitTime, ExitPremium)."],
        ["Real broker positions", "Any tab starting with 'real' (e.g. real1, real2)", "Paste your broker export table directly (keeping headers Symbol, Net Qty, Avg. Price). Your raw tab stays untouched—the formatted tracker is written to a separate '<tab>_view' tab (e.g. real1_view). Non-NIFTY rows are skipped automatically."],
        ["Include Checkboxes", "Column Q on every strategy tab", "Uncheck a leg to temporarily remove it from P&L, Net Premium, Greeks, Payoff Chart, Breakevens, Max Profit/Loss, and both Scenario Matrices instantly—no GitHub run needed."],
        ["Top Scenario Dropdowns", "Yellow cells S2:S4 (right of table)", "Change Spot move vs entry (%), IV change vs entry (vol pts), and Days since entry to move the dashed green 'Scenario' line on the Payoff Chart."],
        ["Down IV%/1% drop", "Yellow cell AB32 (Near-to-Real row)", "Relative % IV expansion for every -1% drop in NIFTY (default: 5.45%). Applies to BOTH the Near-to-Real matrix AND the dashed Scenario line when IV shock mult. > 0."],
        ["Up IV%/1% rally", "Yellow cell AD32 (Near-to-Real row)", "Relative % IV compression for every +1% rally in NIFTY (default: 2.28%)."],
        ["IV shock mult.", "Yellow cell AF32 (Near-to-Real row)", "Stress dial: 1.0 = historical average inverse IV, 1.5 = panic/event spike, 0 = turn off auto-IV and use your manual IV dropdown (S3) with flat IV."],
        ["Near-to-Real Matrix", "Rows 34–47 on every strategy tab", "Shows model P&L across NIFTY % moves (-10% to +10%) and forward days (Today, +1d, +2d, +3d, +5d, +7d, +10d, +15d, +30d, +45d, +60d, +90d, Target date) with a 3-color red/white/green heatmap."],
        ["What-if Adjustments", "Rows 30–35 (Adjustment simulator)", "Set 'On (1/0)' to 1, choose Buy/Sell, CE/PE, Strike, and Lots to preview the purple dashed 'With adjustment' line on the Payoff Chart."],
        [],
        ["3 Quick Thumb Rules", "", ""],
        ["1. Diagonal Rule", "Original Scenario Matrix (rows 9–30)", "Because IV rises when NIFTY falls and cools when NIFTY rises, read down-right (drop + higher IV) to up-left (rally + lower IV) instead of only the flat IV 0 column."],
        ["2. Target Date = Floor", "Payoff Chart & Max Loss box", "Use the Near-to-Real matrix for short-term sensitivity, and the At target date curve for worst-case payoff if time runs out and volatility fades."],
        ["3. Watch LTP vs Model gap", "Actual P&L vs Scenario P&L (top right)", "A large gap at 0% move and 0 days elapsed usually means an illiquid/stale LTP on one leg."],
    ]
    value_data.append({"range": "'Guide'!A1", "values": guide_rows})
    batch_reqs.extend([
        {"repeatCell": {
            "range": _grid_range(ws_g.id, 1, 1, 1, 3),
            "cell": {"userEnteredFormat": {
                "backgroundColor": _hex("1F3864"),
                "textFormat": {"bold": True, "fontSize": 13, "foregroundColor": _hex("FFFFFF")},
            }},
            "fields": "userEnteredFormat(backgroundColor,textFormat)",
        }},
        {"repeatCell": {
            "range": _grid_range(ws_g.id, 4, 1, 4, 3),
            "cell": {"userEnteredFormat": {
                "backgroundColor": _hex("1F3864"),
                "textFormat": {"bold": True, "foregroundColor": _hex("FFFFFF")},
                "horizontalAlignment": "CENTER",
            }},
            "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment)",
        }},
        {"repeatCell": {
            "range": _grid_range(ws_g.id, 15, 1, 15, 3),
            "cell": {"userEnteredFormat": {
                "backgroundColor": _hex("1F3864"),
                "textFormat": {"bold": True, "foregroundColor": _hex("FFFFFF")},
            }},
            "fields": "userEnteredFormat(backgroundColor,textFormat)",
        }},
        {"repeatCell": {
            "range": _grid_range(ws_g.id, 5, 1, 18, 3),
            "cell": {"userEnteredFormat": {"wrapStrategy": "WRAP", "verticalAlignment": "TOP"}},
            "fields": "userEnteredFormat(wrapStrategy,verticalAlignment)",
        }},
    ])

    # Summary tab
    ws_s = _ensure_tab(sh, "Summary", rows=50, cols=8)
    ws_s.clear()
    s_rows = [
        [f"Paper trading dashboard - {UNDERLYING} options", ""],
        ["Last updated", now.strftime("%Y-%m-%d %H:%M:%S")],
        ["Spot", spot if spot is not None else ""],
        [],
        ["Strategy", "Legs", "Net premium (Rs)", "Live PnL (Rs)", "Day change (Rs)", "Since"],
    ]
    for nm in strategies:
        p = pos[nm]
        q = f"'{nm}'"
        s_rows.append([
            nm,
            f"=COUNTA({q}!$D${p['first']}:$D${p['tot'] - 1})",
            f"={q}!$C$3",
            f"={q}!$C$2",
            "n/a",
            f"=MIN({q}!$A${p['first']}:$A${p['tot'] - 1})",
        ])
    value_data.append({"range": "'Summary'!A1", "values": s_rows})

    # Push all values/formulas in one batch
    service.spreadsheets().values().batchUpdate(
        spreadsheetId=sheet_id,
        body={"valueInputOption": "USER_ENTERED", "data": value_data},
    ).execute()

    # Push formatting, conditional formatting, dropdowns, and native charts
    if batch_reqs:
        service.spreadsheets().batchUpdate(
            spreadsheetId=sheet_id,
            body={"requests": batch_reqs},
        ).execute()

    print(f"\nLive tracker successfully updated in Google Sheet -> {sheet_id}")


if __name__ == "__main__":
    main()

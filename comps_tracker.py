"""
comps_tracker.py
================
Pulls the latest available market and financial data from Yahoo Finance (via
``yfinance``) for a Canadian FIG watchlist and a North American consumer &
retail watchlist, then writes a Bay Street formatted comps workbook
(``BayStreet_Watchlist_Comps.xlsx``) next to this script using ``openpyxl``.

Methodology (summary)
---------------------
* Share price: latest unadjusted regular-market price (``regularMarketPrice``),
  falling back to the last unadjusted daily close (``auto_adjust=False``).
* Currency handling: every monetary field is tagged with the currency it is
  denominated in before any conversion.  Yahoo reports market data in the
  listing's *trading* currency (``currency``) and fundamentals (statements,
  EBITDA, book value, EPS history) in the *financial reporting* currency
  (``financialCurrency``) -- e.g. ATD.TO and QSR.TO trade in CAD but report in
  USD.  FX rates are pulled live from Yahoo (``XXXYYY=X``).  If a denomination
  or rate cannot be established, the metric is shown as N/A.
* Market cap: Yahoo ``marketCap``, denomination verified against
  price x shares, converted to CAD, expressed in $B.
* Enterprise value: market cap (CAD) + total debt - cash, cash equivalents &
  short-term investments (latest balance sheet, reporting currency -> CAD).
  Computed here rather than taken from Yahoo's ``enterpriseValue`` because the
  latter can mix trading-currency market cap with reporting-currency debt.
* EV / EBITDA: EV (CAD) / TTM EBITDA (reporting currency -> CAD).
* Trailing P/E: price / TTM diluted EPS in the trading currency.  For issuers
  whose trading and reporting currencies differ, the EPS denomination is
  verified by reconciling to TTM net income to common / shares outstanding.
* Forward P/E: price / consensus next-fiscal-year EPS (Yahoo earnings estimate
  "+1y", which carries an explicit currency tag), converted to trading currency.
* P/B: price / book value per share (for cross-currency issuers the book value
  denomination is verified against balance-sheet equity / shares).
* ROE, dividend yield, gross margin: unit convention of each Yahoo field is
  verified against an independent reference computed from source data
  (statements / dividend rate) and normalised to a decimal fraction.
* N/A = unavailable / invalid; NM = not meaningful (non-positive denominator).
"""

from __future__ import annotations

import datetime as dt
import logging
import math
import statistics
import sys
import time
from pathlib import Path

# --------------------------------------------------------------------------- #
# Dependency check
# --------------------------------------------------------------------------- #
_REQUIRED = {"yfinance": "yfinance", "openpyxl": "openpyxl", "pandas": "pandas"}
_missing = []
for _mod, _pip in _REQUIRED.items():
    try:
        __import__(_mod)
    except ImportError:
        _missing.append(_pip)
if _missing:
    sys.stderr.write(
        "Missing required Python packages: " + ", ".join(_missing)
        + "\nInstall with:  python -m pip install " + " ".join(_missing) + "\n"
    )
    sys.exit(1)

import pandas as pd  # noqa: E402
import yfinance as yf  # noqa: E402
from openpyxl import Workbook  # noqa: E402
from openpyxl.comments import Comment  # noqa: E402
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402

# --------------------------------------------------------------------------- #
# Configuration
# --------------------------------------------------------------------------- #
OUTPUT_FILE = Path(__file__).resolve().parent / "BayStreet_Watchlist_Comps.xlsx"
REPORTING_CCY = "CAD"

FIG_TICKERS = ["RY.TO", "TD.TO", "BMO.TO", "BNS.TO", "CM.TO", "NA.TO", "MFC.TO", "SLF.TO", "IFC.TO"]
CONSUMER_TICKERS = ["DOL.TO", "ATZ.TO", "ATD.TO", "L.TO", "QSR.TO", "LULU", "COST", "TJX"]

NA = "N/A"
NM = "NM"

# kind -> Excel number format
NUMBER_FORMATS = {
    "price": "$#,##0.00",
    "bn": "$#,##0.0",
    "mult": '0.0"x"',
    "pct": "0.0%",
}
SUMMARY_KINDS = {"bn", "mult", "pct"}  # columns that receive Mean / Median

# (header, field key, kind)
FIG_COLUMNS = [
    ("Ticker", "ticker", "text"),
    ("Company Name", "name", "text"),
    ("Share Price (CAD)", "price_cad", "price"),
    ("Market Cap ($B)", "mcap_bn", "bn"),
    ("Trailing P/E", "pe_ttm", "mult"),
    ("Forward P/E", "pe_fwd", "mult"),
    ("Price / Book (P/B)", "pb", "mult"),
    ("ROE (%)", "roe", "pct"),
    ("Dividend Yield (%)", "div_yield", "pct"),
]
CONSUMER_COLUMNS = [
    ("Ticker", "ticker", "text"),
    ("Company Name", "name", "text"),
    ("Currency", "currency", "text"),
    ("Share Price", "price", "price"),
    ("Market Cap ($B)", "mcap_bn", "bn"),
    ("Enterprise Value ($B)", "ev_bn", "bn"),
    ("EV / EBITDA", "ev_ebitda", "mult"),
    ("Trailing P/E", "pe_ttm", "mult"),
    ("Forward P/E", "pe_fwd", "mult"),
    ("Gross Margin (%)", "gross_margin", "pct"),
]

# Tolerance used only to *verify which currency* a Yahoo monetary figure is
# denominated in (by reconciling it to an independently derived figure).
DENOMINATION_TOLERANCE = 0.10

NAVY = "1B365D"
GRID_GRAY = "D9D9D9"
SUMMARY_FILL = "F2F2F2"

logging.basicConfig(level=logging.INFO, format="%(levelname)-7s %(message)s")
log = logging.getLogger("comps")
for _noisy in ("yfinance", "peewee", "urllib3"):
    logging.getLogger(_noisy).setLevel(logging.CRITICAL)


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #
def num(x) -> float | None:
    """Return x as a finite float, else None (never coerces missing to zero)."""
    if x is None or isinstance(x, bool):
        return None
    try:
        v = float(x)
    except (TypeError, ValueError):
        return None
    return v if math.isfinite(v) else None


def rel_err(a: float, b: float) -> float:
    return abs(a - b) / abs(b) if b else math.inf


def with_retry(fn, attempts: int = 3, pause: float = 1.5):
    last = None
    for i in range(attempts):
        try:
            return fn()
        except Exception as exc:  # network / rate-limit / parsing errors
            last = exc
            time.sleep(pause * (i + 1))
    raise last


def stmt_latest(df: pd.DataFrame | None, *rows: str) -> float | None:
    """Most recent-period value of the first row label that exists."""
    if df is None or df.empty:
        return None
    for r in rows:
        if r in df.index:
            return num(df.loc[r].iloc[0])
    return None


def stmt_ttm_sum(df: pd.DataFrame | None, row: str) -> float | None:
    """Sum of the four most recent consecutive quarters for a flow item."""
    if df is None or df.empty or row not in df.index or df.shape[1] < 4:
        return None
    series = df.loc[row].iloc[:4]
    vals = [num(v) for v in series]
    if any(v is None for v in vals):
        return None
    cols = pd.to_datetime(series.index)
    span_days = (cols.max() - cols.min()).days
    if not (250 <= span_days <= 300):  # 4 consecutive quarter-ends ~ 273 days
        return None
    return sum(vals)


def unit_to_fraction(value: float | None, reference: float | None) -> tuple[float | None, str]:
    """
    Decide whether ``value`` is a decimal fraction or a percentage number by
    reconciling it to an independently computed decimal ``reference``.
    Returns (decimal fraction or None, how it was determined).
    """
    if value is None:
        return None, "unavailable"
    if value == 0:
        return 0.0, "zero (unit-invariant)"
    if reference is None or reference == 0:
        return None, "unverifiable"
    # A unit mismatch is a multiplicative (x100) error, so compare candidates
    # by distance in log space rather than by absolute difference.  This keeps
    # the decision robust when the reference itself is imprecise.
    ref = abs(reference)
    as_fraction = abs(math.log(abs(value) / ref))
    as_percent = abs(math.log(abs(value) / 100.0 / ref))
    if as_fraction <= as_percent:
        return value, "fraction (verified)"
    return value / 100.0, "percent -> fraction (verified)"


# --------------------------------------------------------------------------- #
# FX
# --------------------------------------------------------------------------- #
class FX:
    def __init__(self):
        self._cache: dict[tuple[str, str], float | None] = {}
        self.failures: list[str] = []
        self.used: dict[str, float] = {}

    @staticmethod
    def _quote(pair: str, expected_quote_ccy: str) -> float | None:
        info = with_retry(lambda: yf.Ticker(pair).info) or {}
        if info.get("quoteType") != "CURRENCY":
            return None
        if (info.get("currency") or "").upper() != expected_quote_ccy:
            return None
        rate = num(info.get("regularMarketPrice"))
        return rate if rate and rate > 0 else None

    def rate(self, frm: str | None, to: str | None) -> float | None:
        """Units of ``to`` per one unit of ``frm``."""
        if not frm or not to:
            return None
        if frm == to:
            return 1.0
        key = (frm, to)
        if key in self._cache:
            return self._cache[key]
        r = None
        # Only standard 3-letter ISO codes (e.g. excludes 'GBp' pence quotes).
        if len(frm) == 3 and len(to) == 3 and frm.isupper() and to.isupper():
            try:
                r = self._quote(f"{frm}{to}=X", to)
                if r is None:
                    inv = self._quote(f"{to}{frm}=X", frm)
                    r = 1.0 / inv if inv else None
            except Exception as exc:
                log.warning("FX      %s->%s lookup error: %s", frm, to, exc)
                r = None
        if r is None:
            msg = f"{frm}->{to}"
            if msg not in self.failures:
                self.failures.append(msg)
            log.error("FX-FAIL could not establish %s/%s rate; dependent metrics -> N/A", frm, to)
        else:
            self.used[f"{frm}/{to}"] = r
            log.info("FX      %s/%s = %.5f", frm, to, r)
        self._cache[key] = r
        return r


# --------------------------------------------------------------------------- #
# Per-ticker data
# --------------------------------------------------------------------------- #
class TickerData:
    def __init__(self, symbol: str, fx: FX):
        self.symbol = symbol
        self.fx = fx
        self.tk = yf.Ticker(symbol)
        self.notes: list[str] = []
        self.info: dict = {}
        self.fetch_error: str | None = None
        self._cache: dict[str, object] = {}
        try:
            info = with_retry(lambda: self.tk.info) or {}
            if not isinstance(info, dict) or len(info) < 5:
                raise ValueError("empty quote payload")
            self.info = info
        except Exception as exc:
            self.fetch_error = f"{type(exc).__name__}: {exc}"

        self.trading_ccy = (self.info.get("currency") or "").strip() or None
        self.fin_ccy = (self.info.get("financialCurrency") or "").strip() or None

    # ---- lazy statement loaders ------------------------------------------ #
    def _lazy(self, key: str, loader):
        if key not in self._cache:
            try:
                df = with_retry(loader)
                self._cache[key] = df if isinstance(df, pd.DataFrame) and not df.empty else None
            except Exception as exc:
                self.notes.append(f"{key} unavailable ({type(exc).__name__})")
                self._cache[key] = None
        return self._cache[key]

    @property
    def ttm_income(self):
        return self._lazy("ttm_income_stmt", lambda: self.tk.ttm_income_stmt)

    @property
    def q_income(self):
        return self._lazy("quarterly_income_stmt", lambda: self.tk.quarterly_income_stmt)

    @property
    def q_balance(self):
        return self._lazy("quarterly_balance_sheet", lambda: self.tk.quarterly_balance_sheet)

    @property
    def a_balance(self):
        return self._lazy("balance_sheet", lambda: self.tk.balance_sheet)

    @property
    def estimates(self):
        return self._lazy("earnings_estimate", lambda: self.tk.earnings_estimate)

    def balance(self, *rows):
        v = stmt_latest(self.q_balance, *rows)
        return v if v is not None else stmt_latest(self.a_balance, *rows)

    # ---- basic fields ----------------------------------------------------- #
    def name(self):
        return self.info.get("longName") or self.info.get("shortName")

    def price(self) -> float | None:
        """Latest unadjusted regular-market price in the trading currency."""
        p = num(self.info.get("regularMarketPrice"))
        if p is None or p <= 0:
            try:
                h = self.tk.history(period="5d", auto_adjust=False)
                p = num(h["Close"].dropna().iloc[-1]) if not h.empty else None
                if p is not None:
                    self.notes.append("price from last unadjusted close (no live quote)")
            except Exception:
                p = None
        return p if p and p > 0 else None

    # ---- market cap -------------------------------------------------------- #
    def market_cap_in(self, target_ccy: str) -> float | None:
        mc = num(self.info.get("marketCap"))
        p = self.price()
        if mc is None or mc <= 0 or p is None or not self.trading_ccy:
            return None
        shares = [s for s in (num(self.info.get("impliedSharesOutstanding")),
                              num(self.info.get("sharesOutstanding"))) if s and s > 0]
        if not shares:
            self.notes.append("market cap denomination unverifiable (no share count)")
            return None
        # Candidate denominations: trading currency, or reporting currency.
        candidates = {self.trading_ccy: min(rel_err(mc, p * s) for s in shares)}
        if self.fin_ccy and self.fin_ccy != self.trading_ccy:
            fx_tf = self.fx.rate(self.trading_ccy, self.fin_ccy)
            if fx_tf:
                candidates[self.fin_ccy] = min(rel_err(mc, p * s * fx_tf) for s in shares)
        ccy, err = min(candidates.items(), key=lambda kv: kv[1])
        if err > DENOMINATION_TOLERANCE:
            self.notes.append(f"market cap does not reconcile to price x shares ({err:.0%})")
            return None
        rate = self.fx.rate(ccy, target_ccy)
        return mc * rate if rate else None

    # ---- EV / EBITDA ------------------------------------------------------- #
    def enterprise_value_in(self, target_ccy: str, mcap_target: float | None) -> float | None:
        if mcap_target is None:
            return None
        debt = self.balance("Total Debt")
        cash = self.balance("Cash Cash Equivalents And Short Term Investments",
                            "Cash And Cash Equivalents")
        if debt is None or cash is None:
            self.notes.append("balance-sheet debt/cash unavailable for EV")
            return None
        if not self.fin_ccy:
            self.notes.append("reporting currency unknown; EV not computed")
            return None
        rate = self.fx.rate(self.fin_ccy, target_ccy)
        if not rate:
            return None
        return mcap_target + (debt - cash) * rate

    def ebitda_in(self, target_ccy: str) -> float | None:
        e = stmt_latest(self.ttm_income, "EBITDA")
        if e is None:
            e = stmt_ttm_sum(self.q_income, "EBITDA")
        if e is None or not self.fin_ccy:
            return None
        rate = self.fx.rate(self.fin_ccy, target_ccy)
        return e * rate if rate else None

    # ---- EPS / multiples --------------------------------------------------- #
    def trailing_eps_trading(self) -> float | None:
        if not self.trading_ccy or not self.fin_ccy:
            return None
        info_eps = num(self.info.get("trailingEps"))
        if self.trading_ccy == self.fin_ccy and info_eps is not None:
            return info_eps  # single-currency issuer: no denomination ambiguity
        # Cross-currency issuer: prefer reported TTM diluted EPS (reporting ccy).
        eps = stmt_ttm_sum(self.q_income, "Diluted EPS")
        if eps is not None:
            rate = self.fx.rate(self.fin_ccy, self.trading_ccy)
            return eps * rate if rate else None
        if info_eps is None:
            self.notes.append("trailing EPS unavailable")
            return None
        # Otherwise verify which currency Yahoo's trailingEps is denominated in
        # by reconciling it to TTM net income to common / shares outstanding.
        ni = stmt_latest(self.ttm_income, "Net Income Common Stockholders")
        if ni is None:
            ni = stmt_ttm_sum(self.q_income, "Net Income Common Stockholders")
        shares = self.balance("Ordinary Shares Number")
        if ni is None or not shares:
            self.notes.append("trailing EPS currency unverifiable (no NI/share data)")
            return None
        ref_fin = ni / shares
        cands = {self.fin_ccy: rel_err(info_eps, ref_fin)}
        r = self.fx.rate(self.fin_ccy, self.trading_ccy)
        if r:
            cands[self.trading_ccy] = rel_err(info_eps, ref_fin * r)
        ccy, err = min(cands.items(), key=lambda kv: kv[1])
        if err > DENOMINATION_TOLERANCE:
            self.notes.append(f"trailing EPS does not reconcile to NI/shares ({err:.0%})")
            return None
        rate = self.fx.rate(ccy, self.trading_ccy)
        return info_eps * rate if rate else None

    def forward_eps_trading(self) -> float | None:
        est = self.estimates
        if est is not None and "+1y" in est.index and "avg" in est.columns:
            eps = num(est.loc["+1y", "avg"])
            ccy = est.loc["+1y", "currency"] if "currency" in est.columns else None
            ccy = ccy.strip() if isinstance(ccy, str) and ccy.strip() else None
            if eps is not None and ccy and self.trading_ccy:
                rate = self.fx.rate(ccy, self.trading_ccy)
                return eps * rate if rate else None
        # Fallback only when there is no currency ambiguity.
        if self.trading_ccy and self.trading_ccy == self.fin_ccy:
            return num(self.info.get("forwardEps"))
        return None

    @staticmethod
    def multiple(numerator: float | None, denominator: float | None):
        if numerator is None or denominator is None:
            return NA
        if denominator <= 0 or numerator <= 0:
            return NM
        return numerator / denominator

    def book_value_trading(self) -> float | None:
        bv = num(self.info.get("bookValue"))
        if bv is None or not self.trading_ccy:
            return None
        if self.trading_ccy == self.fin_ccy:
            return bv  # single-currency issuer: no denomination ambiguity
        equity = self.balance("Common Stock Equity", "Stockholders Equity")
        shares = self.balance("Ordinary Shares Number", "Share Issued")
        if equity is not None and shares and self.fin_ccy:
            ref_fin = equity / shares
            cands = {self.fin_ccy: rel_err(bv, ref_fin)}
            if self.trading_ccy != self.fin_ccy:
                r = self.fx.rate(self.fin_ccy, self.trading_ccy)
                if r:
                    cands[self.trading_ccy] = rel_err(bv, ref_fin * r)
            ccy, err = min(cands.items(), key=lambda kv: kv[1])
            if err > DENOMINATION_TOLERANCE:
                self.notes.append(f"book value/share does not reconcile to balance sheet ({err:.0%})")
                return None
            rate = self.fx.rate(ccy, self.trading_ccy)
            return bv * rate if rate else None
        self.notes.append("book value denomination unverifiable")
        return None

    # ---- ratio fields with unit verification ------------------------------ #
    def _ratio(self, label: str, value, reference):
        frac, how = unit_to_fraction(num(value), reference)
        if frac is None and how == "unverifiable":
            self.notes.append(f"{label}: unit convention unverifiable -> N/A")
        elif how not in ("unavailable",):
            log.debug("%s %s unit: %s", self.symbol, label, how)
        return frac

    def roe(self):
        ni = stmt_latest(self.ttm_income, "Net Income Common Stockholders", "Net Income")
        eq = self.balance("Common Stock Equity", "Stockholders Equity")
        ref = ni / eq if (ni is not None and eq and eq > 0) else None
        return self._ratio("ROE", self.info.get("returnOnEquity"), ref)

    def dividend_yield(self):
        p = self.price()
        rate = num(self.info.get("dividendRate"))
        ref = rate / p if (rate is not None and p) else None
        if ref is None:
            tady = num(self.info.get("trailingAnnualDividendYield"))
            ref = tady if tady and tady > 0 else None
        return self._ratio("Dividend yield", self.info.get("dividendYield"), ref)

    def gross_margin(self):
        gp = stmt_latest(self.ttm_income, "Gross Profit")
        rev = stmt_latest(self.ttm_income, "Total Revenue")
        ref = gp / rev if (gp is not None and rev and rev > 0) else None
        val = num(self.info.get("grossMargins"))
        if val is None and ref is not None:
            self.notes.append("gross margin computed from TTM income statement")
            return ref
        return self._ratio("Gross margin", val, ref)


# --------------------------------------------------------------------------- #
# Row builders
# --------------------------------------------------------------------------- #
def _v(x):
    """Map None -> N/A, keep NM / numbers."""
    return NA if x is None else x


def build_fig_row(sym: str, fx: FX) -> tuple[dict, TickerData]:
    d = TickerData(sym, fx)
    row = {k: NA for _, k, _ in FIG_COLUMNS}
    row["ticker"] = sym
    if d.fetch_error:
        return row, d
    row["name"] = _v(d.name())
    p = d.price()
    to_cad = fx.rate(d.trading_ccy, REPORTING_CCY) if d.trading_ccy else None
    row["price_cad"] = _v(p * to_cad if (p is not None and to_cad) else None)
    mc = d.market_cap_in(REPORTING_CCY)
    row["mcap_bn"] = _v(mc / 1e9 if mc is not None else None)
    row["pe_ttm"] = d.multiple(p, d.trailing_eps_trading())
    row["pe_fwd"] = d.multiple(p, d.forward_eps_trading())
    row["pb"] = d.multiple(p, d.book_value_trading())
    row["roe"] = _v(d.roe())
    row["div_yield"] = _v(d.dividend_yield())
    return row, d


def build_consumer_row(sym: str, fx: FX) -> tuple[dict, TickerData]:
    d = TickerData(sym, fx)
    row = {k: NA for _, k, _ in CONSUMER_COLUMNS}
    row["ticker"] = sym
    if d.fetch_error:
        return row, d
    row["name"] = _v(d.name())
    row["currency"] = _v(d.trading_ccy)
    p = d.price()
    row["price"] = _v(p)
    mc = d.market_cap_in(REPORTING_CCY)
    row["mcap_bn"] = _v(mc / 1e9 if mc is not None else None)
    ev = d.enterprise_value_in(REPORTING_CCY, mc)
    row["ev_bn"] = _v(ev / 1e9 if ev is not None else None)
    row["ev_ebitda"] = d.multiple(ev, d.ebitda_in(REPORTING_CCY))
    row["pe_ttm"] = d.multiple(p, d.trailing_eps_trading())
    row["pe_fwd"] = d.multiple(p, d.forward_eps_trading())
    row["gross_margin"] = _v(d.gross_margin())
    return row, d


def classify(sym: str, row: dict, d: TickerData, columns) -> str:
    metric_keys = [k for _, k, _ in columns if k != "ticker"]
    missing = [h for h, k, _ in columns if k in metric_keys and row[k] == NA]
    usable = [k for k in metric_keys if row[k] != NA]
    if d.fetch_error or not usable:
        reason = d.fetch_error or "no usable fields returned"
        log.error("FAILED  %-7s %s", sym, reason)
        return "FAILED"
    if missing:
        log.warning("PARTIAL %-7s unavailable: %s%s", sym, ", ".join(missing),
                    ("  | notes: " + "; ".join(d.notes)) if d.notes else "")
        return "PARTIAL"
    log.info("OK      %-7s all fields retrieved%s", sym,
             ("  | notes: " + "; ".join(d.notes)) if d.notes else "")
    return "SUCCESS"


# --------------------------------------------------------------------------- #
# Excel output
# --------------------------------------------------------------------------- #
def display_text(v, kind: str) -> str:
    """Approximate the Excel-rendered text of a value (for column widths)."""
    if isinstance(v, str):
        return v
    if v is None:
        return ""
    if kind == "price":
        return ("-" if v < 0 else "") + f"${abs(v):,.2f}"
    if kind == "bn":
        return ("-" if v < 0 else "") + f"${abs(v):,.1f}"
    if kind == "mult":
        return f"{v:.1f}x"
    if kind == "pct":
        return f"{v * 100:.1f}%"
    return str(v)


def write_sheet(ws, columns, rows, header_comments: dict[str, str]):
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor=NAVY)
    body_font = Font(name="Calibri", size=10)
    bold_font = Font(name="Calibri", size=10, bold=True)
    gray = Side(style="thin", color=GRID_GRAY)
    navy = Side(style="thin", color=NAVY)
    row_border = Border(bottom=gray)
    summary_fill = PatternFill("solid", fgColor=SUMMARY_FILL)

    # Header
    for c, (header, _, kind) in enumerate(columns, start=1):
        cell = ws.cell(row=1, column=c, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="left" if kind == "text" else "center",
                                   vertical="center")
        if header in header_comments:
            cm = Comment(header_comments[header], "comps_tracker")
            cm.width, cm.height = 320, 140
            cell.comment = cm
    ws.row_dimensions[1].height = 18

    first, last = 2, 1 + len(rows)
    for r, row in enumerate(rows, start=first):
        for c, (_, key, kind) in enumerate(columns, start=1):
            v = row[key]
            cell = ws.cell(row=r, column=c, value=v)
            cell.font = body_font
            cell.border = row_border
            if kind == "text":
                cell.alignment = Alignment(horizontal="left")
            else:
                cell.alignment = Alignment(horizontal="right")
                if not isinstance(v, str):
                    cell.number_format = NUMBER_FORMATS[kind]

    # Mean / Median summary rows (live Excel formulas)
    summary_values: dict[int, list[str]] = {}
    for offset, (label, fn, pyfn) in enumerate(
        [("Mean", "AVERAGE", statistics.fmean), ("Median", "MEDIAN", statistics.median)]
    ):
        r = last + 1 + offset
        for c, (_, key, kind) in enumerate(columns, start=1):
            cell = ws.cell(row=r, column=c)
            cell.font = bold_font
            cell.fill = summary_fill
            cell.border = Border(top=navy if offset == 0 else None, bottom=gray)
            if c == 1:
                cell.value = label
                cell.alignment = Alignment(horizontal="left")
            elif kind in SUMMARY_KINDS:
                col = get_column_letter(c)
                cell.value = f'=IFERROR({fn}({col}{first}:{col}{last}),"{NA}")'
                cell.number_format = NUMBER_FORMATS[kind]
                cell.alignment = Alignment(horizontal="right")
                nums = [row[key] for row in rows if not isinstance(row[key], str)]
                summary_values.setdefault(c, []).append(
                    display_text(pyfn(nums), kind) if nums else NA)

    # Column widths: header text (bold ~10% wider) vs displayed values.
    for c, (header, key, kind) in enumerate(columns, start=1):
        texts = [display_text(row[key], kind) for row in rows]
        texts += summary_values.get(c, [])
        if c == 1:
            texts += ["Median"]
        content = max([len(t) for t in texts] + [0])
        width = max(len(header) * 1.1, content) + 3
        ws.column_dimensions[get_column_letter(c)].width = round(max(width, 8), 1)

    ws.freeze_panes = "A2"
    ws.sheet_view.showGridLines = False
    ws.views.sheetView[0].showGridLines = False


def main() -> int:
    run_ts = dt.datetime.now().astimezone()
    log.info("comps_tracker run started %s", run_ts.strftime("%Y-%m-%d %H:%M %Z"))
    fx = FX()
    status: dict[str, str] = {}

    log.info("---- FIG_Comps ----")
    fig_rows = []
    for sym in FIG_TICKERS:
        row, d = build_fig_row(sym, fx)
        fig_rows.append(row)
        status[sym] = classify(sym, row, d, FIG_COLUMNS)

    log.info("---- Consumer_Comps ----")
    con_rows = []
    for sym in CONSUMER_TICKERS:
        row, d = build_consumer_row(sym, fx)
        con_rows.append(row)
        status[sym] = classify(sym, row, d, CONSUMER_COLUMNS)

    asof = run_ts.strftime("%Y-%m-%d %H:%M %Z")
    fx_txt = ", ".join(f"{k} {v:.4f}" for k, v in sorted(fx.used.items())) or "none required"

    wb = Workbook()
    ws_fig = wb.active
    ws_fig.title = "FIG_Comps"
    write_sheet(ws_fig, FIG_COLUMNS, fig_rows, {
        "Market Cap ($B)": (
            "CAD billions. Yahoo market cap (verified against price x shares) "
            "converted to CAD at live Yahoo FX where the listing is not CAD-denominated. "
            f"Data as of {asof}."),
    })
    ws_con = wb.create_sheet("Consumer_Comps")
    write_sheet(ws_con, CONSUMER_COLUMNS, con_rows, {
        "Currency": (
            "Trading (listing) currency of the Share Price column only. "
            "Share prices are NOT converted. Financial reporting currency may "
            "differ (e.g. ATD.TO and QSR.TO report in USD); all multiples are "
            "computed with numerator and denominator in the same currency."),
        "Market Cap ($B)": (
            "CAD billions for all companies (US listings converted at live Yahoo FX). "
            f"FX used: {fx_txt}. Data as of {asof}."),
        "Enterprise Value ($B)": (
            "CAD billions. EV = market cap (CAD) + total debt - cash, equivalents & "
            "short-term investments from the latest balance sheet, converted from the "
            f"reporting currency to CAD at live Yahoo FX ({fx_txt})."),
    })

    wb.calculation.fullCalcOnLoad = True
    wb.calculation.calcMode = "auto"

    try:
        wb.save(OUTPUT_FILE)
    except PermissionError:
        log.error("Cannot write %s (is it open in Excel?)", OUTPUT_FILE)
        return 1

    counts = {s: sum(1 for v in status.values() if v == s) for s in ("SUCCESS", "PARTIAL", "FAILED")}
    log.info("---- Summary ----")
    log.info("Tickers: %d success, %d partial, %d failed", counts["SUCCESS"], counts["PARTIAL"], counts["FAILED"])
    if counts["FAILED"]:
        log.error("Failed tickers: %s", ", ".join(s for s, v in status.items() if v == "FAILED"))
    if fx.failures:
        log.error("FX conversion failures: %s", ", ".join(fx.failures))
    log.info("Workbook written: %s", OUTPUT_FILE)

    if counts["SUCCESS"] + counts["PARTIAL"] == 0:
        log.error("NO usable data retrieved -- workbook contains only N/A placeholders.")
        return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())

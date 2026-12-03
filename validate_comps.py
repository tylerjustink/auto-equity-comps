"""Validate BayStreet_Watchlist_Comps.xlsx produced by comps_tracker.py.

Usage:  python validate_comps.py   (exit code 0 = all checks passed)
"""
import sys
from pathlib import Path
from openpyxl import load_workbook

PATH = Path(__file__).resolve().parent / "BayStreet_Watchlist_Comps.xlsx"
SPEC = {
    "FIG_Comps": (["Ticker", "Company Name", "Share Price (CAD)", "Market Cap ($B)", "Trailing P/E", "Forward P/E",
                   "Price / Book (P/B)", "ROE (%)", "Dividend Yield (%)"],
                  ["RY.TO", "TD.TO", "BMO.TO", "BNS.TO", "CM.TO", "NA.TO", "MFC.TO", "SLF.TO", "IFC.TO"],
                  ["text", "text", "price", "bn", "mult", "mult", "mult", "pct", "pct"]),
    "Consumer_Comps": (["Ticker", "Company Name", "Currency", "Share Price", "Market Cap ($B)", "Enterprise Value ($B)",
                        "EV / EBITDA", "Trailing P/E", "Forward P/E", "Gross Margin (%)"],
                       ["DOL.TO", "ATZ.TO", "ATD.TO", "L.TO", "QSR.TO", "LULU", "COST", "TJX"],
                       ["text", "text", "text", "price", "bn", "bn", "mult", "mult", "mult", "pct"]),
}
FMT = {"price": "$#,##0.00", "bn": "$#,##0.0", "mult": '0.0"x"', "pct": "0.0%"}
fails = []
def check(cond, msg):
    print(("PASS " if cond else "FAIL ") + msg)
    if not cond: fails.append(msg)

wb = load_workbook(PATH)
check(wb.sheetnames == list(SPEC), f"sheets exactly {list(SPEC)} (got {wb.sheetnames})")
check(bool(wb.calculation.fullCalcOnLoad), "fullCalcOnLoad enabled")
total_numeric = total_cells = 0
for name, (headers, tickers, kinds) in SPEC.items():
    ws = wb[name]
    print(f"--- {name}")
    got = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    check(got == headers, f"{name} headers exact")
    n = len(tickers); first, last = 2, 1 + n
    col_a = [ws.cell(r, 1).value for r in range(2, ws.max_row + 1)]
    check(col_a[:n] == tickers, f"{name} tickers in order")
    check(all(col_a.count(t) == 1 for t in tickers), f"{name} each ticker exactly once")
    check(col_a[n:] == ["Mean", "Median"] and ws.max_row == last + 2, f"{name} Mean/Median rows directly below data")
    # header formatting
    hdr_ok = all(ws.cell(1, c).fill.fgColor.rgb.endswith("1B365D") and ws.cell(1, c).font.b and
                 ws.cell(1, c).font.name == "Calibri" and ws.cell(1, c).font.sz == 10 and
                 ws.cell(1, c).font.color.rgb.endswith("FFFFFF") for c in range(1, len(headers) + 1))
    check(hdr_ok, f"{name} header navy/bold/white/Calibri 10")
    check(ws.freeze_panes == "A2", f"{name} top row frozen")
    check(ws.views.sheetView[0].showGridLines is False, f"{name} gridlines hidden")
    # data cells
    bad_type, bad_fmt, bad_border, bad_str = [], [], [], []
    for r in range(first, last + 1):
        for c, k in enumerate(kinds, 1):
            v = ws.cell(r, c).value; cell = ws.cell(r, c)
            if cell.border.bottom.style != "thin" or not cell.border.bottom.color.rgb.endswith("D9D9D9"):
                bad_border.append(cell.coordinate)
            if k == "text":
                continue
            total_cells += 1
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                total_numeric += 1
                if cell.number_format != FMT[k]: bad_fmt.append(cell.coordinate)
                if k == "mult" and v <= 0: bad_type.append(cell.coordinate + " non-positive multiple")
            elif v in ("N/A", "NM"):
                if v == "NM" and k != "mult": bad_str.append(cell.coordinate + " NM on non-multiple")
            else:
                bad_type.append(f"{cell.coordinate}={v!r}")
    check(not bad_type, f"{name} metrics numeric or N/A/NM {bad_type}")
    check(not bad_str, f"{name} NM only on multiples {bad_str}")
    check(not bad_fmt, f"{name} number formats {bad_fmt}")
    check(not bad_border, f"{name} light-gray horizontal borders {bad_border[:5]}")
    # formulas
    for off, fn in enumerate(["AVERAGE", "MEDIAN"]):
        r = last + 1 + off
        for c, k in enumerate(kinds, 1):
            v = ws.cell(r, c).value
            L = ws.cell(r, c).column_letter
            if k in ("bn", "mult", "pct"):
                exp = f'=IFERROR({fn}({L}{first}:{L}{last}),"N/A")'
                check(v == exp and ws.cell(r, c).number_format == FMT[k], f"{name}!{L}{r} {v}")
            elif c > 1:
                check(v is None, f"{name}!{L}{r} blank (excluded column)")
    # widths: compare to rendered text length
    for c, (h, k) in enumerate(zip(headers, kinds), 1):
        L = ws.cell(1, c).column_letter
        w = ws.column_dimensions[L].width
        longest = len(h)
        for r in range(first, last + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str): longest = max(longest, len(v))
            elif v is not None:
                s = {"price": f"${v:,.2f}", "bn": f"${v:,.1f}", "mult": f"{v:.1f}x", "pct": f"{v*100:.1f}%"}[k]
                longest = max(longest, len(s))
        check(w is not None and w >= longest + 2, f"{name} col {L} width {w} >= content {longest}+2")
    # comments
    for h in ("Currency", "Market Cap ($B)", "Enterprise Value ($B)"):
        if h in headers:
            check(ws.cell(1, headers.index(h) + 1).comment is not None, f"{name} '{h}' header comment")
    # print table
    for r in range(1, ws.max_row + 1):
        print("   ", [ws.cell(r, c).value if not isinstance(ws.cell(r, c).value, float) else round(ws.cell(r, c).value, 4)
                     for c in range(1, ws.max_column + 1)])
check(total_numeric >= 0.8 * total_cells, f"usable data: {total_numeric}/{total_cells} metric cells numeric")
print("\nRESULT:", "ALL CHECKS PASSED" if not fails else f"{len(fails)} FAILURES")
sys.exit(1 if fails else 0)

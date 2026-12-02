"""
Corning (GLW) Trading Comparables
---------------------------------
Pulls market data and LTM financials for Corning and a peer set of
connectivity / optical-components companies, then writes a formula-driven
Excel comps workbook (inputs -> multiples -> peer statistics -> implied value).

Usage
    python comps.py              # fetch live data from Yahoo Finance (yfinance)
    python comps.py --offline    # use the snapshot in data/peer_data.csv

Every number in the Excel output is either a blue hardcoded input on the
"Inputs" tab or a live Excel formula, so the workbook recalculates if you
change a price or swap a peer.
"""

import argparse
import datetime as dt
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
TARGET = "GLW"
PEERS = ["APH", "TEL", "COHR", "LITE", "CIEN", "BDC"]

ROOT = Path(__file__).parent
SNAPSHOT = ROOT / "data" / "peer_data.csv"
OUTPUT = ROOT / "output" / "GLW_Trading_Comps.xlsx"

MM = 1e6  # convert raw dollars to $mm

# ---------------------------------------------------------------------------
# Data
# ---------------------------------------------------------------------------
def fetch_live(tickers):
    """Pull LTM data from Yahoo Finance. Returns a DataFrame in $mm."""
    import yfinance as yf

    rows = []
    for tk in tickers:
        info = yf.Ticker(tk).info
        revenue = info.get("totalRevenue") or 0
        price = info.get("currentPrice") or info.get("regularMarketPrice")
        rows.append({
            "ticker": tk,
            "company": info.get("longName", tk),
            "role": "Target" if tk == TARGET else "Peer",
            "price_date": dt.date.today().isoformat(),
            "price": price,
            "shares_mm": (info.get("sharesOutstanding") or 0) / MM,
            "debt_mm": (info.get("totalDebt") or 0) / MM,
            "cash_mm": (info.get("totalCash") or 0) / MM,
            "revenue_mm": revenue / MM,
            "ebitda_mm": (info.get("ebitda") or 0) / MM,
            # Yahoo has no LTM EBIT field; approximate with operating margin x revenue
            "ebit_mm": (info.get("operatingMargins") or 0) * revenue / MM,
            "net_income_mm": (info.get("netIncomeToCommon") or 0) / MM,
            "eps_ltm": info.get("trailingEps"),
            "eps_ntm": info.get("forwardEps"),
            "gross_margin": info.get("grossMargins"),
            "source": f"Yahoo Finance via yfinance, pulled {dt.date.today()}",
        })
        print(f"  fetched {tk}")
    return pd.DataFrame(rows)


def load_data(offline: bool) -> pd.DataFrame:
    tickers = [TARGET] + PEERS
    if offline:
        df = pd.read_csv(SNAPSHOT)
        df = df.set_index("ticker").loc[tickers].reset_index()
        print(f"Loaded snapshot from {SNAPSHOT}")
    else:
        print("Fetching live data from Yahoo Finance...")
        df = fetch_live(tickers)
        SNAPSHOT.parent.mkdir(exist_ok=True)
        df.to_csv(SNAPSHOT, index=False)
        print(f"Saved snapshot to {SNAPSHOT}")
    return df


# ---------------------------------------------------------------------------
# Styling helpers
# ---------------------------------------------------------------------------
FONT = "Arial"
BLUE = Font(name=FONT, size=10, color="0000FF")
BLACK = Font(name=FONT, size=10, color="000000")
GREEN = Font(name=FONT, size=10, color="008000")
BOLD = Font(name=FONT, size=10, bold=True)
TITLE = Font(name=FONT, size=14, bold=True, color="1F3864")
NOTE = Font(name=FONT, size=9, italic=True, color="595959")
HEADER_FONT = Font(name=FONT, size=10, bold=True, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
TARGET_FILL = PatternFill("solid", fgColor="FFF2CC")
STAT_FILL = PatternFill("solid", fgColor="D9E1F2")
THIN = Side(style="thin", color="808080")

FMT_USD = '$#,##0;($#,##0);"-"'
FMT_PX = '$#,##0.00;($#,##0.00);"-"'
FMT_NUM = '#,##0.0;(#,##0.0);"-"'
FMT_X = '0.0"x";(0.0"x");"-"'
FMT_PCT = '0.0%;(0.0%);"-"'


def header_row(ws, row, labels, widths=None):
    for i, label in enumerate(labels, start=1):
        c = ws.cell(row=row, column=i, value=label)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(bottom=THIN)
    ws.row_dimensions[row].height = 32
    if widths:
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w


def title(ws, text, sub):
    ws["A1"] = text
    ws["A1"].font = TITLE
    ws["A2"] = sub
    ws["A2"].font = NOTE
    ws.sheet_view.showGridLines = False


# ---------------------------------------------------------------------------
# Workbook
# ---------------------------------------------------------------------------
def build_workbook(df: pd.DataFrame, path: Path):
    wb = Workbook()
    n = len(df)
    first = 5                 # first data row on Inputs and Comps
    last = first + n - 1
    peer_first, peer_last = first + 1, last   # target is always the first row

    # ---------------- Inputs ----------------
    inp = wb.active
    inp.title = "Inputs"
    title(inp, "Corning (GLW) Trading Comps - Inputs",
          "$ in millions except per-share data. Blue = hardcoded input. "
          "Edit these cells; every other tab recalculates.")
    cols = [
        ("Ticker", "ticker", None, 9),
        ("Company", "company", None, 24),
        ("Role", "role", None, 8),
        ("Price date", "price_date", None, 11),
        ("Share price ($)", "price", FMT_PX, 11),
        ("Shares out. (mm)", "shares_mm", FMT_NUM, 11),
        ("Total debt ($mm)", "debt_mm", FMT_USD, 11),
        ("Cash ($mm)", "cash_mm", FMT_USD, 11),
        ("Revenue LTM ($mm)", "revenue_mm", FMT_USD, 11),
        ("EBITDA LTM ($mm)", "ebitda_mm", FMT_USD, 11),
        ("EBIT LTM ($mm)", "ebit_mm", FMT_USD, 11),
        ("Net income LTM ($mm)", "net_income_mm", FMT_USD, 12),
        ("EPS LTM ($)", "eps_ltm", FMT_PX, 10),
        ("EPS NTM ($)", "eps_ntm", FMT_PX, 10),
        ("Gross margin", "gross_margin", FMT_PCT, 10),
        ("Source", "source", None, 48),
    ]
    header_row(inp, 4, [c[0] for c in cols], [c[3] for c in cols])
    for r, (_, rec) in enumerate(df.iterrows(), start=first):
        for ci, (_, key, fmt, _) in enumerate(cols, start=1):
            cell = inp.cell(row=r, column=ci, value=rec[key])
            cell.font = BLUE if ci >= 4 and ci <= 15 else BLACK
            if fmt:
                cell.number_format = fmt
            if rec["role"] == "Target":
                cell.fill = TARGET_FILL
    inp.cell(row=last + 2, column=1,
             value="Notes: EPS NTM is consensus next-twelve-months EPS (backed out of the source's forward P/E). "
                   "Share counts are basic shares outstanding as reported by the data source. "
                   "All prices are closing prices on the date shown; financials are latest LTM from the source.").font = NOTE
    inp.freeze_panes = "C5"

    # ---------------- Comps ----------------
    cp = wb.create_sheet("Comps")
    title(cp, "Corning (GLW) Trading Comps - Multiples",
          "$ in millions. Peer statistics exclude Corning. NM = not meaningful (negative or zero denominator).")
    heads = ["Ticker", "Company", "Market cap ($mm)", "Net debt ($mm)", "Enterprise value ($mm)",
             "EV / Revenue LTM", "EV / EBITDA LTM", "EV / EBIT LTM", "P/E LTM", "P/E NTM",
             "Gross margin", "EBITDA margin", "EBIT margin", "Net debt / EBITDA"]
    header_row(cp, 4, heads, [9, 24, 13, 12, 13, 11, 11, 11, 10, 10, 10, 10, 10, 11])

    def nm(num, den):
        return f'=IF({den}<=0,"NM",{num}/{den})'

    for i in range(n):
        r = first + i
        I = lambda col: f"Inputs!{col}{r}"
        row = {
            1: f"={I('A')}",
            2: f"={I('B')}",
            3: f"={I('E')}*{I('F')}",
            4: f"={I('G')}-{I('H')}",
            5: f"=C{r}+D{r}",
            6: nm(f"E{r}", I("I")),
            7: nm(f"E{r}", I("J")),
            8: nm(f"E{r}", I("K")),
            9: nm(I("E"), I("M")),
            10: nm(I("E"), I("N")),
            11: f"={I('O')}",
            12: nm(I("J"), I("I")),
            13: nm(I("K"), I("I")),
            14: nm(f"D{r}", I("J")),
        }
        fmts = {3: FMT_USD, 4: FMT_USD, 5: FMT_USD, 6: FMT_X, 7: FMT_X, 8: FMT_X, 9: FMT_X,
                10: FMT_X, 11: FMT_PCT, 12: FMT_PCT, 13: FMT_PCT, 14: FMT_X}
        for ci, f in row.items():
            c = cp.cell(row=r, column=ci, value=f)
            c.font = GREEN if ci in (1, 2, 11) else BLACK
            if ci in fmts:
                c.number_format = fmts[ci]
                c.alignment = Alignment(horizontal="right")
            if i == 0:
                c.fill = TARGET_FILL
                c.font = Font(name=FONT, size=10, bold=True,
                              color="008000" if ci in (1, 2, 11) else "000000")

    stats = [("Max", "MAX({rng})"), ("75th percentile", "QUARTILE({rng},3)"),
             ("Mean", "AVERAGE({rng})"), ("Median", "MEDIAN({rng})"),
             ("25th percentile", "QUARTILE({rng},1)"), ("Min", "MIN({rng})")]
    stat_start = last + 2
    stat_rows = {}
    for k, (label, f) in enumerate(stats):
        r = stat_start + k
        stat_rows[label] = r
        cp.cell(row=r, column=2, value=f"Peer {label.lower()}").font = BOLD
        for ci in range(3, 15):
            col = get_column_letter(ci)
            rng = f"{col}{peer_first}:{col}{peer_last}"
            c = cp.cell(row=r, column=ci, value="=" + f.format(rng=rng))
            c.font = BOLD
            c.number_format = cp.cell(row=first, column=ci).number_format
            c.alignment = Alignment(horizontal="right")
        for ci in range(1, 15):
            cp.cell(row=r, column=ci).fill = STAT_FILL
    cp.cell(row=stat_start + len(stats) + 1, column=1,
            value="Statistics ignore NM cells. LTM = last twelve months; NTM = next twelve months (consensus).").font = NOTE
    cp.freeze_panes = "C5"

    # ---------------- Implied Valuation ----------------
    iv = wb.create_sheet("Implied Valuation")
    title(iv, "Corning (GLW) - Implied Share Price from Peer Multiples",
          "Applies the peer 25th percentile / median / 75th percentile multiple to Corning's own metric.")
    for col, w in zip("ABCDEFGHIJ", [24, 14, 11, 11, 11, 13, 13, 13, 14, 4]):
        iv.column_dimensions[col].width = w

    t = first  # Corning's row on Inputs / Comps
    iv["A4"] = "Corning inputs"
    iv["A4"].font = BOLD
    links = [
        ("Current share price ($)", f"=Inputs!E{t}", FMT_PX),
        ("Shares outstanding (mm)", f"=Inputs!F{t}", FMT_NUM),
        ("Net debt ($mm)", f"=Comps!D{t}", FMT_USD),
        ("Revenue LTM ($mm)", f"=Inputs!I{t}", FMT_USD),
        ("EBITDA LTM ($mm)", f"=Inputs!J{t}", FMT_USD),
        ("EBIT LTM ($mm)", f"=Inputs!K{t}", FMT_USD),
        ("EPS LTM ($)", f"=Inputs!M{t}", FMT_PX),
        ("EPS NTM ($)", f"=Inputs!N{t}", FMT_PX),
    ]
    for k, (label, f, fmt) in enumerate(links):
        r = 5 + k
        iv.cell(row=r, column=1, value=label).font = BLACK
        c = iv.cell(row=r, column=2, value=f)
        c.font = GREEN
        c.number_format = fmt
    iv.cell(row=13, column=1, value="Market data as of the price date on the Inputs tab.").font = NOTE

    # cell map for the inputs above
    PX, SH, ND, REV, EBITDA, EBIT, EPS, EPSN = (f"$B${5 + k}" for k in range(8))

    hdr = 14
    labels = ["Method", "Corning metric", "Peer 25th", "Peer median", "Peer 75th",
              "Implied price 25th", "Implied price median", "Implied price 75th",
              "Median vs current"]
    for ci, label in enumerate(labels, start=1):
        c = iv.cell(row=hdr, column=ci, value=label)
        c.font = HEADER_FONT
        c.fill = HEADER_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    iv.row_dimensions[hdr].height = 32

    methods = [  # label, Corning metric cell, Comps column, enterprise-value based?
        ("EV / Revenue LTM", REV, "F", True),
        ("EV / EBITDA LTM", EBITDA, "G", True),
        ("EV / EBIT LTM", EBIT, "H", True),
        ("P/E LTM", EPS, "I", False),
        ("P/E NTM", EPSN, "J", False),
    ]
    q1, med, q3 = stat_rows["25th percentile"], stat_rows["Median"], stat_rows["75th percentile"]
    for k, (label, metric, ccol, is_ev) in enumerate(methods):
        r = hdr + 1 + k
        iv.cell(row=r, column=1, value=label).font = BOLD
        iv.cell(row=r, column=2, value=f"={metric}").number_format = FMT_PX if not is_ev else FMT_USD
        for ci, srow in zip((3, 4, 5), (q1, med, q3)):
            c = iv.cell(row=r, column=ci, value=f"=Comps!{ccol}{srow}")
            c.font = GREEN
            c.number_format = FMT_X
        for ci, mcol in zip((6, 7, 8), ("C", "D", "E")):
            if is_ev:
                f = f"=MAX(0,(B{r}*{mcol}{r}-{ND})/{SH})"
            else:
                f = f"=MAX(0,B{r}*{mcol}{r})"
            iv.cell(row=r, column=ci, value=f).number_format = FMT_PX
        iv.cell(row=r, column=9, value=f"=G{r}/{PX}-1").number_format = FMT_PCT
        for ci in range(1, 10):
            iv.cell(row=r, column=ci).border = Border(bottom=Side(style="hair", color="BFBFBF"))
            if ci > 1:
                iv.cell(row=r, column=ci).font = Font(
                    name=FONT, size=10, color="008000" if ci in (3, 4, 5) else "000000")

    last_m = hdr + len(methods)
    s = last_m + 2
    iv.cell(row=s, column=1, value="Blended implied price (avg. of medians)").font = BOLD
    iv.cell(row=s, column=7, value=f"=AVERAGE(G{hdr + 1}:G{last_m})").number_format = FMT_PX
    iv.cell(row=s, column=9, value=f"=G{s}/{PX}-1").number_format = FMT_PCT
    iv.cell(row=s + 1, column=1, value="Implied range (min 25th - max 75th)").font = BOLD
    iv.cell(row=s + 1, column=6, value=f"=MIN(F{hdr + 1}:F{last_m})").number_format = FMT_PX
    iv.cell(row=s + 1, column=8, value=f"=MAX(H{hdr + 1}:H{last_m})").number_format = FMT_PX
    for r_ in (s, s + 1):
        for ci in range(1, 10):
            iv.cell(row=r_, column=ci).fill = STAT_FILL
            if ci > 1:
                iv.cell(row=r_, column=ci).font = BOLD
    iv.cell(row=s + 3, column=1,
            value="EV-based methods: implied price = (metric x multiple - net debt) / shares. "
                  "P/E methods: implied price = EPS x multiple. Floored at zero.").font = NOTE

    chart = BarChart()
    chart.type = "bar"
    chart.grouping = "clustered"
    chart.title = "Implied share price by method ($)"
    chart.y_axis.title = "Implied price ($)"
    data = Reference(iv, min_col=6, max_col=8, min_row=hdr, max_row=last_m)
    cats = Reference(iv, min_col=1, min_row=hdr + 1, max_row=last_m)
    chart.add_data(data, titles_from_data=True)
    chart.set_categories(cats)
    chart.height, chart.width = 8, 18
    chart.roundedCorners = False
    chart.legend.position = "b"
    chart.legend.overlay = False
    chart.title.overlay = False
    chart.y_axis.title.overlay = False
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.y_axis.numFmt = "$#,##0"
    iv.add_chart(chart, f"A{s + 5}")

    path.parent.mkdir(exist_ok=True)
    wb.save(path)
    print(f"Wrote {path}")


def main():
    ap = argparse.ArgumentParser(description="Build Corning trading comps workbook")
    ap.add_argument("--offline", action="store_true", help="use data/peer_data.csv instead of live data")
    args = ap.parse_args()
    df = load_data(args.offline)
    build_workbook(df, OUTPUT)


if __name__ == "__main__":
    main()

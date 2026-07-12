"""
Day 78 - Portfolio Project 1: Financial Dashboard
Author: Bhanu Pratap Singh
84-Day Python & Advanced Excel Mastery Roadmap

Pipeline: (API/Simulated) Price Data -> pandas Analysis -> Excel Dashboard + Chart
Covers all Day 78 topics: API data + Excel + visualization + report generation.

Run:  python financial_dashboard.py
Deps: pip install pandas openpyxl matplotlib requests
"""

# ------------------------------------------------------------------
# IMPORTS
# ------------------------------------------------------------------
import random
from datetime import datetime

import pandas as pd
import matplotlib
matplotlib.use("Agg")               # non-interactive backend (safe for scripts)
import matplotlib.pyplot as plt

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter

# Optional live API (falls back gracefully if not available)
try:
    import requests
    REQUESTS_OK = True
except ImportError:
    REQUESTS_OK = False


# ------------------------------------------------------------------
# CONFIG BLOCK  (edit these settings only)
# ------------------------------------------------------------------
HOLDINGS = [
    # ticker, shares, buy_price
    {"ticker": "AAPL",  "shares": 15, "buy_price": 150.00},
    {"ticker": "MSFT",  "shares": 10, "buy_price": 280.00},
    {"ticker": "GOOGL", "shares": 12, "buy_price": 120.00},
    {"ticker": "TSLA",  "shares": 8,  "buy_price": 200.00},
    {"ticker": "AMZN",  "shares": 20, "buy_price": 130.00},
]

EXCEL_FILE = "financial_dashboard.xlsx"
CHART_FILE = "portfolio_chart.png"

# Dashboard theme colors (hex without #)
HEADER_BG   = "1F4E2C"   # dark green
HEADER_FONT = "FFFFFF"   # white
KPI_BG      = "E8F3EC"   # light green
POS_COLOR   = "1B7F3B"   # green (profit)
NEG_COLOR   = "C0392B"   # red   (loss)


# ------------------------------------------------------------------
# 1) DATA LAYER
# ------------------------------------------------------------------
def fetch_prices(tickers):
    """
    Return {ticker: current_price}.
    Tries a live source; if unavailable, generates realistic simulated prices.
    """
    prices = {}
    for t in tickers:
        prices[t] = _try_live_price(t)
    return prices


def _try_live_price(ticker):
    """Attempt a live price; fall back to a simulated value on any failure."""
    if REQUESTS_OK:
        try:
            # NOTE: replace with a real endpoint + API key if you have one.
            # Kept as a controlled failure so the demo always runs offline.
            raise RuntimeError("No live API key configured - using simulation.")
        except Exception:
            pass
    # --- Fallback: simulate a current price near the buy price ---
    base = next(h["buy_price"] for h in HOLDINGS if h["ticker"] == ticker)
    change = random.uniform(-0.20, 0.30)          # -20% to +30%
    return round(base * (1 + change), 2)


# ------------------------------------------------------------------
# 2) ANALYSIS LAYER
# ------------------------------------------------------------------
def analyze_portfolio(holdings, prices):
    """Build a DataFrame with per-stock financial metrics."""
    rows = []
    for h in holdings:
        cur = prices[h["ticker"]]
        cost = h["shares"] * h["buy_price"]
        value = h["shares"] * cur
        gain = value - cost
        pct = (gain / cost) * 100 if cost else 0
        rows.append({
            "Ticker": h["ticker"],
            "Shares": h["shares"],
            "Buy Price": h["buy_price"],
            "Current Price": cur,
            "Cost Basis": round(cost, 2),
            "Market Value": round(value, 2),
            "Gain/Loss": round(gain, 2),
            "% Return": round(pct, 2),
        })
    df = pd.DataFrame(rows)
    total_value = df["Market Value"].sum()
    df["Weight %"] = (df["Market Value"] / total_value * 100).round(2)
    return df


def compute_kpis(df):
    """Return the top-level dashboard KPIs."""
    invested = df["Cost Basis"].sum()
    current = df["Market Value"].sum()
    gain = current - invested
    pct = (gain / invested * 100) if invested else 0
    best = df.loc[df["% Return"].idxmax(), "Ticker"]
    return {
        "Total Invested": round(invested, 2),
        "Current Value": round(current, 2),
        "Total Gain/Loss": round(gain, 2),
        "Overall % Return": round(pct, 2),
        "Best Performer": best,
    }


# ------------------------------------------------------------------
# 3) CHART LAYER
# ------------------------------------------------------------------
def make_chart(df, filename=CHART_FILE):
    """Create a bar chart of gain/loss per stock and save as PNG."""
    colors = ["#1B7F3B" if g >= 0 else "#C0392B" for g in df["Gain/Loss"]]
    plt.figure(figsize=(7, 3.5))
    plt.bar(df["Ticker"], df["Gain/Loss"], color=colors)
    plt.axhline(0, color="black", linewidth=0.8)
    plt.title("Gain / Loss per Holding ($)")
    plt.ylabel("Gain / Loss ($)")
    plt.xlabel("Ticker")
    plt.tight_layout()
    plt.savefig(filename, dpi=110)
    plt.close()
    return filename


# ------------------------------------------------------------------
# 4) REPORT LAYER
# ------------------------------------------------------------------
def build_excel_dashboard(df, kpis, chart_path, filename=EXCEL_FILE):
    """Write a formatted Excel dashboard: KPIs + table + embedded chart."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Dashboard"

    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # --- Title ---
    ws.merge_cells("A1:H1")
    ws["A1"] = "FINANCIAL PORTFOLIO DASHBOARD"
    ws["A1"].font = Font(size=16, bold=True, color=HEADER_FONT)
    ws["A1"].fill = PatternFill("solid", fgColor=HEADER_BG)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:H2")
    ws["A2"] = "Generated: " + datetime.now().strftime("%Y-%m-%d %H:%M")
    ws["A2"].alignment = Alignment(horizontal="center")
    ws["A2"].font = Font(italic=True, size=9)

    # --- KPI cards (row 4) ---
    kpi_row = 4
    col = 1
    for label, value in kpis.items():
        c_label = ws.cell(row=kpi_row, column=col, value=label)
        if isinstance(value, (int, float)):
            c_value = ws.cell(row=kpi_row + 1, column=col, value=value)
            if "%" in label:
                c_value.number_format = "0.00\"%\""
            else:
                c_value.number_format = "$#,##0.00"
        else:
            c_value = ws.cell(row=kpi_row + 1, column=col, value=value)

        c_label.font = Font(bold=True, size=9)
        c_label.fill = PatternFill("solid", fgColor=KPI_BG)
        c_label.alignment = Alignment(horizontal="center")
        c_value.font = Font(bold=True, size=12)
        c_value.alignment = Alignment(horizontal="center")
        c_label.border = border
        c_value.border = border
        col += 1

    # --- Holdings table ---
    start = kpi_row + 4          # row 8
    headers = list(df.columns)
    for j, head in enumerate(headers, start=1):
        c = ws.cell(row=start, column=j, value=head)
        c.font = Font(bold=True, color=HEADER_FONT)
        c.fill = PatternFill("solid", fgColor=HEADER_BG)
        c.alignment = Alignment(horizontal="center")
        c.border = border

    for i, (_, r) in enumerate(df.iterrows(), start=start + 1):
        for j, head in enumerate(headers, start=1):
            c = ws.cell(row=i, column=j, value=r[head])
            c.border = border
            c.alignment = Alignment(horizontal="center")
            if head in ("Buy Price", "Current Price", "Cost Basis",
                        "Market Value", "Gain/Loss"):
                c.number_format = "$#,##0.00"
            if head in ("% Return", "Weight %"):
                c.number_format = "0.00"
            # conditional color for returns
            if head == "% Return":
                c.font = Font(bold=True,
                              color=POS_COLOR if r[head] >= 0 else NEG_COLOR)

    # --- Column widths ---
    for j in range(1, len(headers) + 1):
        ws.column_dimensions[get_column_letter(j)].width = 14

    # --- Embed chart image ---
    chart_row = start + len(df) + 3
    img = XLImage(chart_path)
    img.width, img.height = 560, 280
    ws.add_image(img, f"A{chart_row}")

    wb.save(filename)
    return filename


# ------------------------------------------------------------------
# PIPELINE
# ------------------------------------------------------------------
def main():
    print("=" * 55)
    print(" DAY 78 - FINANCIAL DASHBOARD BUILDER")
    print("=" * 55)

    tickers = [h["ticker"] for h in HOLDINGS]

    print("1/4  Fetching prices ...")
    prices = fetch_prices(tickers)

    print("2/4  Analyzing portfolio ...")
    df = analyze_portfolio(HOLDINGS, prices)
    kpis = compute_kpis(df)

    print("3/4  Creating chart ...")
    chart = make_chart(df)

    print("4/4  Building Excel dashboard ...")
    out = build_excel_dashboard(df, kpis, chart)

    print("\n--- KPI SUMMARY ---")
    for k, v in kpis.items():
        print(f"  {k:<18}: {v}")

    print(f"\n Dashboard saved -> {out}")
    print(f" Chart saved     -> {chart}")
    print("Done. Open the Excel file to view your dashboard!")


if __name__ == "__main__":
    main()
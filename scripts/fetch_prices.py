"""Downloads the daily price data used for the market-risk sheets (Yahoo Finance via yfinance).
Raw data is not committed to the repository. Run from the repository root:  python scripts/fetch_prices.py
"""
import os
import yfinance as yf

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "data")
os.makedirs(OUT, exist_ok=True)
for ticker in ["ICICIBANK.NS", "^NSEI"]:
    df = yf.download(ticker, start="2023-11-01", end="2026-12-05", progress=False, auto_adjust=False)
    df.to_csv(os.path.join(OUT, ticker.replace("^", "") + ".csv"))
    print(ticker, len(df), "rows")

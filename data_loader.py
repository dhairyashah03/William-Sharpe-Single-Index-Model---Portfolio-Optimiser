import yfinance as yf
import pandas as pd
from datetime import date
from config import START_DATE, END_DATE, INDEX_TICKER
from universe import get_fno_universe

def get_end_date():
    if END_DATE is None:
        return str(date.today())
    return END_DATE

def download_prices():
    tickers = get_fno_universe()
    all_tickers = [INDEX_TICKER] + tickers
    end = get_end_date()

    print(f"Downloading {len(all_tickers)} tickers from {START_DATE} to {end}...")

    raw = yf.download(
        tickers=all_tickers,
        start=START_DATE,
        end=end,
        auto_adjust=True,
        progress=True
    )

    # Extract only Close prices
    prices = raw['Close']

    # Drop columns where ALL values are NaN
    prices = prices.dropna(axis=1, how='all')

    # Save to CSV
    prices.to_csv("data/prices.csv")
    print(f"\nSaved prices.csv — shape: {prices.shape}")
    print(f"Date range: {prices.index[0]} to {prices.index[-1]}")
    print(f"Tickers with data: {prices.shape[1]}")

    return prices


if __name__ == "__main__":
    download_prices()
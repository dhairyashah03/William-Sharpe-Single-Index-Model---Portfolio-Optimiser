import pandas as pd
import yfinance as yf
from config import PORTFOLIO_VALUE
from model import run_sim

def get_latest_prices(tickers):
    latest = {}
    print("Fetching latest prices...")
    for ticker in tickers:
        try:
            data = yf.Ticker(ticker).history(period="5d")
            if not data.empty:
                latest[ticker] = round(data['Close'].iloc[-1], 2)
            else:
                latest[ticker] = None
        except:
            latest[ticker] = None
    return latest

def build_portfolio():
    portfolio, stats, cstar = run_sim()

    tickers = portfolio.index.tolist()
    latest_prices = get_latest_prices(tickers)

    portfolio['Latest_Price'] = portfolio.index.map(latest_prices)
    portfolio['Allocation_Rs'] = (portfolio['Weight'] * PORTFOLIO_VALUE).round(2)
    portfolio['Quantity'] = (portfolio['Allocation_Rs'] / portfolio['Latest_Price']).apply(
        lambda x: int(x) if pd.notna(x) else None
    )
    portfolio['Actual_Investment_Rs'] = portfolio['Quantity'] * portfolio['Latest_Price']

    # Clean up for display
    portfolio['Weight_Pct'] = (portfolio['Weight'] * 100).round(2)
    portfolio['Alpha_Annual'] = ((1 + portfolio['Alpha']) ** 252 - 1).round(4)

    output = portfolio[[
        'Weight_Pct',
        'Allocation_Rs',
        'Latest_Price',
        'Quantity',
        'Actual_Investment_Rs',
        'Beta',
        'Alpha_Annual',
        'Treynor_Ratio',
        'Data_Points'
    ]].copy()

    output.index = output.index.str.replace('.NS', '', regex=False)

    # Summary stats
    total_invested = output['Actual_Investment_Rs'].sum()
    cash_remaining = PORTFOLIO_VALUE - total_invested
    portfolio_beta = (portfolio['Weight'] * portfolio['Beta']).sum()

    print("\n" + "="*60)
    print("WILLIAM SHARPE SINGLE INDEX MODEL — OPTIMAL PORTFOLIO")
    print("="*60)
    print(f"Capital          : ₹{PORTFOLIO_VALUE:,.0f}")
    print(f"Total Invested   : ₹{total_invested:,.0f}")
    print(f"Cash Remaining   : ₹{cash_remaining:,.0f}")
    print(f"Portfolio Beta   : {portfolio_beta:.4f}")
    print(f"C* (Cutoff Rate) : {cstar:.8f}")
    print(f"Stocks Selected  : {len(output)}")
    print("="*60)
    print("\nFull Portfolio:")
    print(output.to_string())

    # Save to CSV
    output.to_csv("data/optimal_portfolio.csv")
    print("\nSaved to data/optimal_portfolio.csv")

    return output


if __name__ == "__main__":
    build_portfolio()
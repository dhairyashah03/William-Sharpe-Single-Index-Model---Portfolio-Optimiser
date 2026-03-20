# Sharpe Single Index Model — NSE F&O Universe

A systematic long-only equity strategy for Indian markets built in Python.

## Strategy Summary

Backtested across **206 NSE F&O stocks** from **2010–2026** across 12 scenario 
combinations (4 time horizons × 3 rebalancing frequencies), consistently generating 
**9–18% alpha over Nifty 50** net of all transaction costs and capital gains tax.

| Period | Best CAGR | Nifty CAGR | Alpha |
|--------|-----------|------------|-------|
| 15Y    | 21.95%    | 9.56%      | 12.38% |
| 10Y    | 24.20%    | 9.56%      | 14.64% |
| 5Y     | 28.89%    | 10.77%     | 18.11% |
| 1Y     | 14.43%    | 2.58%      | 11.85% |

## How It Works

1. **Universe** — All NSE F&O eligible stocks (~206 companies)
2. **Market Proxy** — Nifty 50 (`^NSEI`)
3. **Regression** — OLS regression of each stock's excess return vs Nifty excess return 
   over a 4-year rolling window to estimate Beta, Alpha, and residual variance
4. **C\* Cutoff** — Computes the Sharpe SIM cutoff rate using the correct formula 
   including market variance (σ²m) — a common omission in textbook implementations
5. **Zi Weights** — Stocks above C\* get positive weights proportional to 
   (Beta / Residual Variance) × (Treynor Ratio − C\*)
6. **Long-Only** — Negative weights floored to zero and renormalized
7. **Minimum Weight** — Positions below 0.5% dropped

## Key Features

- Full transaction cost model: STT (0.1%), exchange charges, SEBI charges, stamp duty
- FIFO lot tracking with STCG (20%) and LTCG (12.5%) tax simulation
- Walk-forward backtesting with 1M/3M/6M rebalancing frequencies
- LTCG optimisation scenario analysis
- 13-sheet institutional Excel report + 9-page PDF generated automatically

## Project Structure
```
├── config.py          # Risk-free rate, date range, lookback window, capital
├── universe.py        # F&O stock universe loader
├── data_loader.py     # Price data downloader (yfinance)
├── model.py           # Sharpe SIM engine — beta, alpha, C*, weights
├── backtest.py        # Walk-forward backtesting engine with FIFO tax tracking
├── charges.py         # Transaction cost calculator
├── tax.py             # STCG/LTCG capital gains tax calculator
├── generate_report.py # Full pipeline — data → simulations → Excel + PDF report
└── data/
    ├── fo_stocks.csv            # NSE F&O universe
    ├── simulation_results.xlsx  # Backtest outputs (sample)
    └── SIM_Report.xlsx          # Institutional report (sample)
```

## Setup & Usage
```bash
# Install dependencies
pip install pandas numpy yfinance openpyxl reportlab matplotlib python-dateutil

# Run the full pipeline (downloads data, runs 12 simulations, builds report)
python generate_report.py
```

## Configuration

Edit `config.py` to change:
- `RISK_FREE_RATE_ANNUAL` — update when G-Sec yield changes
- `PORTFOLIO_VALUE` — your capital
- `LOOKBACK_DAYS` — regression window (default 1008 = 4 years)

## Results

- **Peak CAGR:** 28.89% (5Y Half-Yearly)
- **Max Drawdown:** −19.75% (Half-Yearly strategies)
- **Best Calmar Ratio:** 1.46x
- **Recommended Frequency:** Half-Yearly (lowest tax, highest CAGR)

## Disclaimer

Past performance does not guarantee future results. Not investment advice.

## Author

Dhairya Shah — Quant Enthusiast 
[LinkedIn]https://linkedin.com/in/dhairyashah1506
import pandas as pd
import numpy as np
from config import RISK_FREE_RATE_ANNUAL, MIN_HISTORY_DAYS, INDEX_TICKER, LOOKBACK_DAYS


def run_sim(prices_path="data/prices.csv"):

    # ── 1. Load prices ────────────────────────────────────────────
    prices = pd.read_csv(prices_path, index_col=0, parse_dates=True)

    # ── 2. Daily returns ──────────────────────────────────────────
    returns = prices.pct_change().dropna(how='all')

    # ── 3. Daily risk-free rate ───────────────────────────────────
    rf_daily = (1 + RISK_FREE_RATE_ANNUAL) ** (1 / 252) - 1

    # ── 4. Separate index and stocks ─────────────────────────────
    market_returns = returns[INDEX_TICKER]
    stock_returns  = returns.drop(columns=[INDEX_TICKER])

    # ── 5. Excess returns ─────────────────────────────────────────
    market_excess = market_returns - rf_daily
    stock_excess  = stock_returns.sub(rf_daily)

    # ── 6. Drop stocks below minimum history threshold ────────────
    valid_cols    = stock_returns.count()[stock_returns.count() >= MIN_HISTORY_DAYS].index
    stock_excess  = stock_excess[valid_cols]
    stock_returns = stock_returns[valid_cols]
    print(f"Stocks passing minimum history filter: {len(valid_cols)}")

    # ── 7. Beta, Alpha, Residual Variance via OLS ─────────────────
    results = []

    for ticker in stock_excess.columns:
        df = pd.concat([stock_excess[ticker], market_excess], axis=1).dropna()
        df.columns = ['stock', 'market']

        # Use only the most recent LOOKBACK_DAYS (set in config.py)
        df = df.tail(LOOKBACK_DAYS)

        if len(df) < MIN_HISTORY_DAYS:
            continue

        cov_matrix   = np.cov(df['stock'], df['market'])
        beta         = cov_matrix[0, 1] / cov_matrix[1, 1]
        alpha        = df['stock'].mean() - beta * df['market'].mean()
        residuals    = df['stock'] - (alpha + beta * df['market'])
        residual_var = residuals.var(ddof=1)
        mean_excess  = df['stock'].mean()

        if beta <= 0:
            continue

        treynor = mean_excess / beta

        results.append({
            'Ticker'            : ticker,
            'Beta'              : beta,
            'Alpha'             : alpha,
            'Residual_Var'      : residual_var,
            'Mean_Excess_Return': mean_excess,
            'Treynor_Ratio'     : treynor,
            'Data_Points'       : len(df)
        })

    stats = pd.DataFrame(results).set_index('Ticker')
    print(f"Stocks with valid beta and positive beta: {len(stats)}")

    # ── 8. Market variance ────────────────────────────────────────
    sigma2_m = market_excess.var(ddof=1)
    print(f"Market variance (σ²m): {sigma2_m:.8f}")

    # ── 9. Sort by Treynor ratio descending ───────────────────────
    stats = stats.sort_values('Treynor_Ratio', ascending=False)

    # ── 10. Compute C* cutoff ─────────────────────────────────────
    stats['Bi_over_Var'] = (stats['Mean_Excess_Return'] * stats['Beta']) / stats['Residual_Var']
    stats['B2_over_Var'] = (stats['Beta'] ** 2) / stats['Residual_Var']
    stats['Cumsum_Bi']   = stats['Bi_over_Var'].cumsum()
    stats['Cumsum_B2']   = stats['B2_over_Var'].cumsum()
    stats['C']           = (sigma2_m * stats['Cumsum_Bi']) / (1 + sigma2_m * stats['Cumsum_B2'])

    cstar      = stats['C'].max()
    cstar_rank = stats['C'].idxmax()
    print(f"C* (cutoff rate): {cstar:.8f}")
    print(f"C* achieved at  : {cstar_rank}")

    # ── 11. Zi weights ────────────────────────────────────────────
    stats['Zi']          = (stats['Beta'] / stats['Residual_Var']) * (stats['Treynor_Ratio'] - cstar)
    stats['Zi_positive'] = stats['Zi'].clip(lower=0)
    zi_sum               = stats['Zi_positive'].sum()
    stats['Weight']      = stats['Zi_positive'] / zi_sum

    # ── 12. Final portfolio — minimum weight threshold ────────────
    MIN_WEIGHT = 0.005     # 0.5% minimum

    portfolio = stats[stats['Weight'] > MIN_WEIGHT].copy()
    portfolio['Weight'] = portfolio['Weight'] / portfolio['Weight'].sum()
    portfolio = portfolio[['Beta', 'Alpha', 'Treynor_Ratio', 'Weight', 'Data_Points']].copy()
    portfolio = portfolio.sort_values('Weight', ascending=False)

    print(f"\nStocks selected in portfolio: {len(portfolio)}")
    print(f"Weight sum (should be 1.0) : {portfolio['Weight'].sum():.6f}")
    print("\nTop 10 holdings:")
    print(portfolio.head(10).to_string())

    return portfolio, stats, cstar


if __name__ == "__main__":
    portfolio, stats, cstar = run_sim()
import pandas as pd
import numpy as np
from datetime import date, timedelta
from dateutil.relativedelta import relativedelta
from collections import deque
from model import run_sim
from charges import compute_charges
from tax import compute_tax, get_financial_year, expire_losses
from config import INDEX_TICKER


def get_rebalance_dates(start_date, end_date, frequency):
    freq_map = {
        'monthly'    : relativedelta(months=1),
        'quarterly'  : relativedelta(months=3),
        'halfyearly' : relativedelta(months=6),
    }
    delta = freq_map[frequency]
    dates = []; cursor = start_date
    while cursor <= end_date:
        dates.append(cursor); cursor += delta
    return dates


def get_nearest_trading_date(target_date, available_dates):
    available = pd.DatetimeIndex(available_dates)
    idx = available.searchsorted(pd.Timestamp(target_date))
    if idx >= len(available):
        return None
    return available[idx].date()


def prices_up_to(prices, as_of_date):
    return prices[prices.index <= pd.Timestamp(as_of_date)]


def run_backtest(
    start_date     : date,
    end_date       : date,
    frequency      : str,
    capital        : float,
    prices_path    : str  = "data/prices.csv",
    track_holdings : bool = False
):
    print(f"\n{'='*60}")
    print(f"BACKTEST: {frequency.upper()} | {start_date} -> {end_date}")
    print(f"Capital: Rs{capital:,.0f}")
    print(f"{'='*60}")

    prices        = pd.read_csv(prices_path, index_col=0, parse_dates=True)
    trading_dates = prices.index

    rebalance_dates = get_rebalance_dates(start_date, end_date, frequency)
    rebalance_dates = [get_nearest_trading_date(d, trading_dates) for d in rebalance_dates]
    rebalance_dates = [d for d in rebalance_dates if d is not None]

    # State tracking
    cash         = capital
    holdings     = {}
    value_series = {}
    charges_log  = []
    tax_log      = []
    trade_log    = []   # complete round-trip records

    # Tax state
    ltcg_by_fy         = {}
    stcl_carry_forward = {}
    ltcl_carry_forward = {}
    _prev_fy           = None

    # Analytics tracking
    rebalance_log         = []
    beta_series           = {}
    cum_charges           = {}
    cum_tax               = {}
    _total_charges_so_far = 0.0
    _total_tax_so_far     = 0.0

    for i, rebal_date in enumerate(rebalance_dates):
        print(f"\nRebalance {i+1}/{len(rebalance_dates)}: {rebal_date}")

        prices_to_date = prices_up_to(prices, rebal_date)
        if len(prices_to_date) < 756:
            print(f"  Not enough history yet -- skipping")
            continue

        temp_path = f"data/prices_temp_{frequency}_{start_date.year}.csv"
        prices_to_date.to_csv(temp_path)
        try:
            new_portfolio, _, cstar = run_sim(prices_path=temp_path)
        except Exception as e:
            print(f"  Model error: {e} -- skipping")
            continue

        if rebal_date not in [d.date() for d in prices.index]:
            print(f"  No price data for {rebal_date} -- skipping")
            continue

        current_prices = prices.loc[pd.Timestamp(rebal_date)]

        # FY transition
        fy = get_financial_year(rebal_date)
        if fy not in ltcg_by_fy:
            ltcg_by_fy[fy] = 0.0

        if _prev_fy is not None and fy != _prev_fy:
            stcl_carry_forward = expire_losses(stcl_carry_forward, fy)
            ltcl_carry_forward = expire_losses(ltcl_carry_forward, fy)
            stcl_total = sum(stcl_carry_forward.values())
            ltcl_total = sum(ltcl_carry_forward.values())
            if stcl_total > 0 or ltcl_total > 0:
                print(f"  FY {fy}: STCL carry fwd Rs{stcl_total:,.0f} | LTCL carry fwd Rs{ltcl_total:,.0f}")
        _prev_fy = fy

        # Portfolio value before rebalance
        portfolio_value = cash
        for ticker, lots in holdings.items():
            if ticker in current_prices.index and not pd.isna(current_prices[ticker]):
                qty = sum(lot['qty'] for lot in lots)
                portfolio_value += qty * current_prices[ticker]

        print(f"  Portfolio value before rebalance: Rs{portfolio_value:,.0f}")

        if track_holdings:
            snap_before = {}
            for ticker, lots in holdings.items():
                if ticker in current_prices.index and not pd.isna(current_prices[ticker]):
                    qty   = sum(lot['qty'] for lot in lots)
                    price = current_prices[ticker]
                    val   = qty * price
                    snap_before[ticker] = {
                        'qty'       : qty,
                        'price'     : round(price, 2),
                        'value'     : round(val, 2),
                        'weight_pct': round(val / portfolio_value * 100, 4) if portfolio_value > 0 else 0,
                    }

        target_weights  = new_portfolio['Weight'].to_dict()
        target_tickers  = set(target_weights.keys())
        current_tickers = set(holdings.keys())

        rebal_charges   = 0.0
        rebal_tax       = 0.0
        rebal_tax_saved = 0.0

        # SELL
        for ticker in list(current_tickers):
            if ticker not in current_prices.index or pd.isna(current_prices[ticker]):
                continue

            sell_price  = current_prices[ticker]
            current_qty = sum(lot['qty'] for lot in holdings[ticker])

            target_qty = (
                0 if ticker not in target_tickers
                else int(target_weights[ticker] * portfolio_value / sell_price)
            )

            qty_to_sell = current_qty - target_qty
            if qty_to_sell <= 0:
                continue

            remaining_to_sell = qty_to_sell
            while remaining_to_sell > 0 and holdings[ticker]:
                lot = holdings[ticker][0]
                if lot['qty'] <= remaining_to_sell:
                    sell_qty          = lot['qty']
                    remaining_to_sell -= sell_qty
                    holdings[ticker].popleft()
                else:
                    sell_qty          = remaining_to_sell
                    lot['qty']       -= remaining_to_sell
                    remaining_to_sell = 0

                sell_value   = sell_qty * sell_price
                sell_charges = compute_charges(sell_value, 'sell')
                charges_log.append({
                    'date'   : rebal_date, 'ticker': ticker,
                    'side'   : 'sell', 'value': sell_value,
                    'charges': sell_charges['total_charges']
                })
                cash          += sell_value - sell_charges['total_charges']
                rebal_charges += sell_charges['total_charges']

                tax_result = compute_tax(
                    buy_date           = lot['date'],
                    sell_date          = rebal_date,
                    buy_price          = lot['price'],
                    sell_price         = sell_price,
                    quantity           = sell_qty,
                    ltcg_used_this_fy  = ltcg_by_fy[fy],
                    stcl_carry_forward = stcl_carry_forward,
                    ltcl_carry_forward = ltcl_carry_forward,
                )

                ltcg_by_fy[fy]     = tax_result['ltcg_used_this_fy']
                stcl_carry_forward = tax_result['stcl_carry_forward']
                ltcl_carry_forward = tax_result['ltcl_carry_forward']

                if tax_result['tax'] > 0:
                    cash      -= tax_result['tax']
                    rebal_tax += tax_result['tax']

                if tax_result['loss_used_for_setoff'] > 0:
                    ht   = tax_result['holding_type']
                    rate = 0.20 if ht == 'STCG' else 0.125
                    rebal_tax_saved += tax_result['loss_used_for_setoff'] * rate

                tax_log.append({
                    'date'                : rebal_date,
                    'ticker'              : ticker,
                    'holding_type'        : tax_result['holding_type'],
                    'gain'                : tax_result['gain'],
                    'loss_used_for_setoff': tax_result['loss_used_for_setoff'],
                    'taxable_gain'        : tax_result['taxable_gain'],
                    'tax'                 : tax_result['tax'],
                })

                # Complete round-trip record for Holdings Summary report
                trade_log.append({
                    'buy_date'       : lot['date'],
                    'ticker'         : ticker,
                    'buy_price'      : round(lot['price'], 2),
                    'qty'            : sell_qty,
                    'amount_invested': round(lot['price'] * sell_qty, 2),
                    'sell_date'      : rebal_date,
                    'sell_price'     : round(sell_price, 2),
                    'amount_redeemed': round(sell_value, 2),
                    'profit_loss'    : round(sell_value - lot['price'] * sell_qty, 2),
                    'holding_days'   : (rebal_date - lot['date']).days,
                    'holding_type'   : tax_result['holding_type'],
                    'tax_paid'       : tax_result['tax'],
                })

            if ticker in holdings and len(holdings[ticker]) == 0:
                del holdings[ticker]

        # BUY
        for ticker, weight in target_weights.items():
            if ticker not in current_prices.index or pd.isna(current_prices[ticker]):
                continue

            buy_price    = current_prices[ticker]
            target_alloc = weight * portfolio_value
            target_qty   = int(target_alloc / buy_price)
            current_qty  = sum(lot['qty'] for lot in holdings.get(ticker, deque()))
            qty_to_buy   = target_qty - current_qty

            if qty_to_buy <= 0: continue
            buy_value = qty_to_buy * buy_price
            if buy_value > cash:
                qty_to_buy = int(cash / buy_price)
                buy_value  = qty_to_buy * buy_price
            if qty_to_buy <= 0: continue

            buy_charges    = compute_charges(buy_value, 'buy')
            cash          -= buy_value + buy_charges['total_charges']
            rebal_charges += buy_charges['total_charges']

            charges_log.append({
                'date': rebal_date, 'ticker': ticker,
                'side': 'buy', 'value': buy_value,
                'charges': buy_charges['total_charges']
            })
            if ticker not in holdings:
                holdings[ticker] = deque()
            holdings[ticker].append({
                'date' : rebal_date,
                'price': buy_price,
                'qty'  : qty_to_buy
            })

        # Portfolio value after rebalance
        portfolio_value_after = cash
        for ticker, lots in holdings.items():
            if ticker in current_prices.index and not pd.isna(current_prices[ticker]):
                qty = sum(lot['qty'] for lot in lots)
                portfolio_value_after += qty * current_prices[ticker]

        value_series[rebal_date] = portfolio_value_after

        stcl_total = sum(stcl_carry_forward.values())
        ltcl_total = sum(ltcl_carry_forward.values())

        print(f"  Portfolio value after rebalance : Rs{portfolio_value_after:,.0f}")
        print(f"  Holdings: {len(holdings)} stocks | Cash: Rs{cash:,.0f}")
        if rebal_tax_saved > 0:
            print(f"  Tax saved via loss setoff       : Rs{rebal_tax_saved:,.0f}")
        if stcl_total > 0 or ltcl_total > 0:
            print(f"  Carry forward -- STCL: Rs{stcl_total:,.0f} | LTCL: Rs{ltcl_total:,.0f}")

        _total_charges_so_far += rebal_charges
        _total_tax_so_far     += rebal_tax
        cum_charges[rebal_date] = round(_total_charges_so_far, 2)
        cum_tax[rebal_date]     = round(_total_tax_so_far, 2)

        port_beta = 0.0
        if portfolio_value_after > 0:
            for ticker, lots in holdings.items():
                if (ticker in current_prices.index
                        and not pd.isna(current_prices[ticker])
                        and ticker in new_portfolio.index):
                    qty      = sum(lot['qty'] for lot in lots)
                    val      = qty * current_prices[ticker]
                    ticker_b = new_portfolio.loc[ticker, 'Beta']
                    port_beta += (val / portfolio_value_after) * ticker_b
        beta_series[rebal_date] = round(port_beta, 4)

        if track_holdings:
            snap_after = {}
            for ticker, lots in holdings.items():
                if ticker in current_prices.index and not pd.isna(current_prices[ticker]):
                    qty   = sum(lot['qty'] for lot in lots)
                    price = current_prices[ticker]
                    val   = qty * price
                    snap_after[ticker] = {
                        'qty'        : qty,
                        'price'      : round(price, 2),
                        'value'      : round(val, 2),
                        'weight_pct' : round(val / portfolio_value_after * 100, 4) if portfolio_value_after > 0 else 0,
                        'target_wt'  : round(target_weights.get(ticker, 0) * 100, 4),
                    }

            all_tickers = set(snap_before.keys()) | set(snap_after.keys())
            changes = {}
            for t in all_tickers:
                bef = snap_before.get(t); aft = snap_after.get(t)
                if bef is None:               action = 'NEW'
                elif aft is None:             action = 'EXITED'
                elif aft['qty'] > bef['qty']: action = 'INCREASED'
                elif aft['qty'] < bef['qty']: action = 'DECREASED'
                else:                         action = 'UNCHANGED'
                changes[t] = {
                    'action'     : action,
                    'before_qty' : bef['qty'] if bef else 0,
                    'after_qty'  : aft['qty'] if aft else 0,
                    'qty_change' : (aft['qty'] if aft else 0) - (bef['qty'] if bef else 0),
                    'val_change' : round((aft['value'] if aft else 0) - (bef['value'] if bef else 0), 2),
                }

            rebalance_log.append({
                'rebal_num'     : i + 1,
                'date'          : rebal_date,
                'pv_before'     : round(portfolio_value, 2),
                'pv_after'      : round(portfolio_value_after, 2),
                'n_before'      : len(snap_before),
                'n_after'       : len(snap_after),
                'price_date'    : str(rebal_date),
                'cstar'         : round(cstar, 8),
                'portfolio_beta': round(port_beta, 4),
                'snap_before'   : snap_before,
                'snap_after'    : snap_after,
                'changes'       : changes,
            })

    # Final valuation
    end_date_actual = get_nearest_trading_date(end_date, trading_dates)
    if end_date_actual is None:
        end_date_actual = trading_dates[-1].date()

    final_prices = prices.loc[pd.Timestamp(end_date_actual)]
    final_value  = cash
    for ticker, lots in holdings.items():
        if ticker in final_prices.index and not pd.isna(final_prices[ticker]):
            qty = sum(lot['qty'] for lot in lots)
            final_value += qty * final_prices[ticker]
    value_series[end_date_actual] = final_value

    value_df    = pd.Series(value_series).sort_index()
    total_days  = (list(value_series.keys())[-1] - start_date).days
    total_years = total_days / 365.25
    final_val   = value_df.iloc[-1]
    cagr_val    = (final_val / capital) ** (1 / total_years) - 1

    rolling_max     = value_df.cummax()
    drawdown        = (value_df - rolling_max) / rolling_max
    max_dd          = drawdown.min()
    drawdown_series = drawdown.copy()

    total_charges = sum(c['charges'] for c in charges_log)
    total_tax     = sum(t['tax']     for t in tax_log)
    total_setoff  = sum(t['loss_used_for_setoff'] for t in tax_log)

    nifty       = prices[INDEX_TICKER]
    nifty_start = get_nearest_trading_date(start_date, trading_dates)
    if nifty_start is None:
        nifty_start = trading_dates[0].date()
    try:
        nifty_start_price = nifty.loc[pd.Timestamp(nifty_start)]
        nifty_end_price   = nifty.loc[pd.Timestamp(end_date_actual)]
        nifty_return      = (nifty_end_price / nifty_start_price) - 1
        nifty_cagr_val    = (1 + nifty_return) ** (1 / total_years) - 1
    except Exception:
        nifty_cagr_val = float('nan')

    remaining_stcl = sum(stcl_carry_forward.values())
    remaining_ltcl = sum(ltcl_carry_forward.values())
    n_rebalances   = len([d for d in rebalance_dates if d in value_series])

    print(f"\n{'='*60}")
    print(f"RESULTS: {frequency.upper()} | {start_date} -> {end_date_actual}")
    print(f"{'='*60}")
    print(f"Starting Capital     : Rs{capital:,.0f}")
    print(f"Final Value          : Rs{final_val:,.2f}")
    print(f"Absolute Return      : {((final_val/capital)-1)*100:.2f}%")
    print(f"CAGR                 : {cagr_val*100:.2f}%")
    print(f"Max Drawdown         : {max_dd*100:.2f}%")
    print(f"Total Charges Paid   : Rs{total_charges:,.2f}")
    print(f"Total Tax Paid       : Rs{total_tax:,.2f}")
    print(f"Total Loss Setoff    : Rs{total_setoff:,.2f}")
    print(f"Number of Rebalances : {n_rebalances}")
    if remaining_stcl > 0 or remaining_ltcl > 0:
        print(f"Unused STCL CF       : Rs{remaining_stcl:,.2f}")
        print(f"Unused LTCL CF       : Rs{remaining_ltcl:,.2f}")
    print(f"---")
    print(f"Nifty 50 CAGR        : {nifty_cagr_val*100:.2f}%")
    print(f"Alpha vs Nifty       : {(cagr_val - nifty_cagr_val)*100:.2f}%")
    print(f"{'='*60}")

    return {
        'frequency'          : frequency,
        'start_date'         : start_date,
        'end_date'           : end_date_actual,
        'capital'            : capital,
        'final_value'        : final_val,
        'cagr'               : cagr_val,
        'max_drawdown'       : max_dd,
        'total_charges'      : total_charges,
        'total_tax'          : total_tax,
        'total_loss_setoff'  : total_setoff,
        'remaining_stcl_cf'  : remaining_stcl,
        'remaining_ltcl_cf'  : remaining_ltcl,
        'n_rebalances'       : n_rebalances,
        'nifty_cagr'         : nifty_cagr_val,
        'alpha'              : cagr_val - nifty_cagr_val,
        'value_series'       : value_df,
        'drawdown_series'    : drawdown_series,
        'charges_log'        : pd.DataFrame(charges_log),
        'tax_log'            : pd.DataFrame(tax_log),
        'rebalance_log'      : rebalance_log,
        'beta_series'        : beta_series,
        'cum_charges'        : cum_charges,
        'cum_tax'            : cum_tax,
        'trade_log'          : pd.DataFrame(trade_log),
    }


if __name__ == "__main__":
    from config import PORTFOLIO_VALUE
    result = run_backtest(
        start_date=date(2020, 1, 1), end_date=date.today(),
        frequency='quarterly', capital=PORTFOLIO_VALUE
    )
    print(f"\nTotal loss setoff benefit: Rs{result['total_loss_setoff']:,.2f}")
    print(f"Unused STCL carry forward: Rs{result['remaining_stcl_cf']:,.2f}")
    print(f"Unused LTCL carry forward: Rs{result['remaining_ltcl_cf']:,.2f}")
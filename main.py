import pandas as pd
from datetime import date
from data_loader import download_prices
from backtest import run_backtest
from config import PORTFOLIO_VALUE

# ── Simulation matrix ─────────────────────────────────────────────────────────

START_DATES = {
    '15Y': date(2010, 1, 1),
    '10Y': date(2015, 1, 1),
    '5Y' : date(2020, 1, 1),
    '1Y' : date(2024, 1, 1),
}

FREQUENCIES = ['monthly', 'quarterly', 'halfyearly']

def run_all_simulations(refresh_data=False):

    if refresh_data:
        print("Refreshing price data...")
        download_prices()

    all_results  = []
    value_series = {}
    charges_all  = []
    tax_all      = []

    for label, start in START_DATES.items():
        for freq in FREQUENCIES:
            print(f"\nRunning: {label} | {freq}")
            try:
                result = run_backtest(
                    start_date = start,
                    end_date   = date.today(),
                    frequency  = freq,
                    capital    = PORTFOLIO_VALUE
                )

                all_results.append({
                    'Period'          : label,
                    'Start Date'      : start,
                    'Frequency'       : freq.capitalize(),
                    'Starting Capital': PORTFOLIO_VALUE,
                    'Final Value'     : round(result['final_value'], 2),
                    'Absolute Return' : round((result['final_value']/PORTFOLIO_VALUE - 1)*100, 2),
                    'CAGR %'          : round(result['cagr']*100, 2),
                    'Nifty CAGR %'    : round(result['nifty_cagr']*100, 2),
                    'Alpha %'         : round(result['alpha']*100, 2),
                    'Max Drawdown %'  : round(result['max_drawdown']*100, 2),
                    'Total Charges'   : round(result['total_charges'], 2),
                    'Total Tax'       : round(result['total_tax'], 2),
                    'Rebalances'      : result['n_rebalances'],
                })

                # Store value series with simulation label
                vs = result['value_series'].copy()
                vs.name = f"{label}_{freq}"
                value_series[f"{label}_{freq}"] = vs

                # Append charges and tax logs with simulation label
                if not result['charges_log'].empty:
                    cl = result['charges_log'].copy()
                    cl.insert(0, 'Simulation', f"{label}_{freq}")
                    charges_all.append(cl)

                if not result['tax_log'].empty:
                    tl = result['tax_log'].copy()
                    tl.insert(0, 'Simulation', f"{label}_{freq}")
                    tax_all.append(tl)

            except Exception as e:
                print(f"  ERROR: {e}")
                all_results.append({
                    'Period'   : label,
                    'Frequency': freq.capitalize(),
                    'Error'    : str(e)
                })

    # ── Build summary dataframe ───────────────────────────────────
    df = pd.DataFrame(all_results)

    # ── Write everything to one Excel file ───────────────────────
    with pd.ExcelWriter("data/simulation_results.xlsx", engine="openpyxl") as writer:

        # Sheet 1 — Summary
        df.to_excel(writer, sheet_name="Summary", index=False)

        # Sheet 2 — Portfolio value series (all simulations side by side)
        if value_series:
            vs_df = pd.DataFrame(value_series)
            vs_df.index.name = "Date"
            vs_df.to_excel(writer, sheet_name="Portfolio Values")

        # Sheet 3 — All charges logs combined
        if charges_all:
            charges_df = pd.concat(charges_all, ignore_index=True)
            charges_df.to_excel(writer, sheet_name="Charges Log", index=False)

        # Sheet 4 — All tax logs combined
        if tax_all:
            tax_df = pd.concat(tax_all, ignore_index=True)
            tax_df.to_excel(writer, sheet_name="Tax Log", index=False)

    # ── Print summary ─────────────────────────────────────────────
    print("\n" + "="*80)
    print("FULL SIMULATION MATRIX — SUMMARY")
    print("="*80)
    cols = ['Period', 'Frequency', 'CAGR %', 'Nifty CAGR %',
            'Alpha %', 'Max Drawdown %', 'Total Charges', 'Total Tax', 'Rebalances']
    print(df[cols].to_string(index=False))
    print("="*80)
    print("\nSaved to data/simulation_results.xlsx")
    print("Sheets: Summary | Portfolio Values | Charges Log | Tax Log")

    return df


if __name__ == "__main__":
    run_all_simulations(refresh_data=False)
import yfinance as yf
import pandas as pd
from universe import get_fno_universe_with_names

def validate_tickers():
    ticker_name_map = get_fno_universe_with_names()
    
    results = []
    total = len(ticker_name_map)

    print(f"Validating {total} tickers against NSE...\n")

    for i, (ticker, expected_name) in enumerate(ticker_name_map.items(), 1):
        try:
            info = yf.Ticker(ticker).info
            fetched_name = info.get("longName", "N/A")
            exchange = info.get("exchange", "N/A")
            currency = info.get("currency", "N/A")

            # Flag if not NSE or not INR
            exchange_ok = exchange in ["NSI", "NSE"]
            currency_ok = currency == "INR"
            valid = exchange_ok and currency_ok

            results.append({
                "Ticker": ticker,
                "Expected Name": expected_name,
                "Fetched Name": fetched_name,
                "Exchange": exchange,
                "Currency": currency,
                "Valid": valid
            })

            status = "OK" if valid else "FLAG"
            print(f"[{i}/{total}] {ticker} | {status} | {fetched_name}")

        except Exception as e:
            results.append({
                "Ticker": ticker,
                "Expected Name": expected_name,
                "Fetched Name": "ERROR",
                "Exchange": "ERROR",
                "Currency": "ERROR",
                "Valid": False
            })
            print(f"[{i}/{total}] {ticker} | ERROR | {e}")

    df = pd.DataFrame(results)
    df.to_csv("data/ticker_validation.csv", index=False)

    flagged = df[df['Valid'] == False]
    print(f"\n--- Validation Complete ---")
    print(f"Total: {total} | Valid: {df['Valid'].sum()} | Flagged: {len(flagged)}")

    if not flagged.empty:
        print("\nFlagged tickers:")
        print(flagged[['Ticker', 'Expected Name', 'Fetched Name', 'Exchange', 'Currency']].to_string())


if __name__ == "__main__":
    validate_tickers()
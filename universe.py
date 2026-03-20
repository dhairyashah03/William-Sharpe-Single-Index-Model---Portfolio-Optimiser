import pandas as pd

FNO_FILE = "data/fo_stocks.csv"

def get_fno_universe():
    df = pd.read_csv(FNO_FILE)
    df['SYMBOL'] = df['SYMBOL'].str.strip()
    df['UNDERLYING'] = df['UNDERLYING'].str.strip()
    
    tickers = [s + ".NS" for s in df['SYMBOL']]
    return tickers

def get_fno_universe_with_names():
    df = pd.read_csv(FNO_FILE)
    df['SYMBOL'] = df['SYMBOL'].str.strip()
    df['UNDERLYING'] = df['UNDERLYING'].str.strip()

    ticker_name_map = {
        row['SYMBOL'] + ".NS": row['UNDERLYING']
        for _, row in df.iterrows()
    }
    return ticker_name_map


if __name__ == "__main__":
    tickers = get_fno_universe()
    print(f"Total F&O stocks: {len(tickers)}")
    print(tickers[:10])
def compute_charges(trade_value: float, side: str) -> dict:
    """
    Compute all transaction charges for an equity delivery trade.
    
    Parameters:
        trade_value : float — absolute value of the trade in INR
        side        : str   — 'buy' or 'sell'
    
    Returns:
        dict with itemised charges and total
    """
    side = side.lower()
    assert side in ('buy', 'sell'), "side must be 'buy' or 'sell'"

    # STT — both sides
    stt = 0.001 * trade_value

    # Transaction charges — both sides
    transaction = 0.0000307 * trade_value

    # SEBI charges — ₹10 per crore, both sides
    sebi = (10 / 1_00_00_000) * trade_value

    # GST — 18% on transaction charges + SEBI only
    gst = 0.18 * (transaction + sebi)

    # Stamp duty — buy only
    stamp = 0.00015 * trade_value if side == 'buy' else 0.0

    total = stt + transaction + sebi + gst + stamp

    return {
        'trade_value'  : round(trade_value, 2),
        'side'         : side,
        'stt'          : round(stt, 4),
        'transaction'  : round(transaction, 4),
        'sebi'         : round(sebi, 4),
        'gst'          : round(gst, 4),
        'stamp'        : round(stamp, 4),
        'total_charges': round(total, 4),
        'charge_pct'   : round((total / trade_value) * 100, 6)
    }


def compute_roundtrip_charges(buy_value: float, sell_value: float) -> dict:
    """
    Compute total charges for a complete buy + sell transaction.
    buy_value and sell_value may differ due to price movement.
    """
    buy  = compute_charges(buy_value, 'buy')
    sell = compute_charges(sell_value, 'sell')

    total = buy['total_charges'] + sell['total_charges']

    return {
        'buy_charges'  : buy['total_charges'],
        'sell_charges' : sell['total_charges'],
        'total_charges': round(total, 4),
        'buy_pct'      : buy['charge_pct'],
        'sell_pct'     : sell['charge_pct']
    }


if __name__ == "__main__":
    # Test on ₹10 lakh trade
    test_value = 1_000_000

    buy  = compute_charges(test_value, 'buy')
    sell = compute_charges(test_value, 'sell')

    print("=== BUY CHARGES ON ₹10L ===")
    for k, v in buy.items():
        print(f"  {k:<18}: {v}")

    print("\n=== SELL CHARGES ON ₹10L ===")
    for k, v in sell.items():
        print(f"  {k:<18}: {v}")

    rt = compute_roundtrip_charges(test_value, test_value)
    print(f"\nRound trip total   : ₹{rt['total_charges']:,.2f}")
    print(f"Round trip on ₹10L : {rt['buy_pct'] + rt['sell_pct']:.4f}%")
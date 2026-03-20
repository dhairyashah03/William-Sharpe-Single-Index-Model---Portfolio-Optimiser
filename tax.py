from datetime import date

# Indian Capital Gains Tax rates (post July 2024 Budget)
STCG_RATE = 0.20        # Short term — held < 12 months
LTCG_RATE = 0.125       # Long term  — held >= 12 months
LTCG_EXEMPTION = 125_000  # ₹1.25L exemption per financial year


def get_financial_year(d: date) -> str:
    """Returns financial year string e.g. '2024-25' for any date in that FY."""
    if d.month >= 4:
        return f"{d.year}-{str(d.year + 1)[-2:]}"
    else:
        return f"{d.year - 1}-{str(d.year)[-2:]}"


def compute_tax(
    buy_date: date,
    sell_date: date,
    buy_price: float,
    sell_price: float,
    quantity: int,
    ltcg_used_this_fy: float = 0.0
) -> dict:
    """
    Compute capital gains tax for a single lot.

    Parameters:
        buy_date         : date of purchase
        sell_date        : date of sale
        buy_price        : price per share at purchase
        sell_price       : price per share at sale
        quantity         : number of shares sold
        ltcg_used_this_fy: cumulative LTCG gains already realised this FY
                           (used to track ₹1.25L exemption consumption)

    Returns:
        dict with gain, tax, holding type, and updated ltcg_used_this_fy
    """
    holding_days = (sell_date - buy_date).days
    cost         = buy_price * quantity
    proceeds     = sell_price * quantity
    gain         = proceeds - cost

    fy           = get_financial_year(sell_date)

    if gain <= 0:
        # Loss — no tax, but record it
        return {
            'fy'              : fy,
            'holding_days'    : holding_days,
            'holding_type'    : 'STCL' if holding_days < 365 else 'LTCL',
            'cost'            : round(cost, 2),
            'proceeds'        : round(proceeds, 2),
            'gain'            : round(gain, 2),
            'taxable_gain'    : 0,
            'tax'             : 0,
            'ltcg_used_this_fy': round(ltcg_used_this_fy, 2)
        }

    if holding_days < 365:
        # Short term capital gain
        taxable_gain = gain
        tax          = STCG_RATE * taxable_gain
        holding_type = 'STCG'
        # STCG does not consume LTCG exemption
        new_ltcg_used = ltcg_used_this_fy

    else:
        # Long term capital gain
        holding_type      = 'LTCG'
        exemption_remaining = max(0, LTCG_EXEMPTION - ltcg_used_this_fy)
        taxable_gain        = max(0, gain - exemption_remaining)
        tax                 = LTCG_RATE * taxable_gain
        new_ltcg_used       = ltcg_used_this_fy + gain  # track gross gain, not taxable

    return {
        'fy'               : fy,
        'holding_days'     : holding_days,
        'holding_type'     : holding_type,
        'cost'             : round(cost, 2),
        'proceeds'         : round(proceeds, 2),
        'gain'             : round(gain, 2),
        'taxable_gain'     : round(taxable_gain, 2),
        'tax'              : round(tax, 2),
        'ltcg_used_this_fy': round(new_ltcg_used, 2)
    }


if __name__ == "__main__":
    # Test 1 — STCG: bought Jan 2024, sold Jun 2024, gain of ₹50,000
    t1 = compute_tax(
        buy_date  = date(2024, 1, 15),
        sell_date = date(2024, 6, 15),
        buy_price = 1000,
        sell_price= 1500,
        quantity  = 100
    )
    print("=== TEST 1 — STCG ===")
    for k, v in t1.items():
        print(f"  {k:<22}: {v}")

    # Test 2 — LTCG below exemption: gain of ₹80,000, first sale this FY
    t2 = compute_tax(
        buy_date  = date(2023, 1, 15),
        sell_date = date(2024, 6, 15),
        buy_price = 1000,
        sell_price= 1800,
        quantity  = 100,
        ltcg_used_this_fy = 0
    )
    print("\n=== TEST 2 — LTCG below exemption ===")
    for k, v in t2.items():
        print(f"  {k:<22}: {v}")

    # Test 3 — LTCG above exemption: gain of ₹2,00,000, ₹50,000 already used
    t3 = compute_tax(
        buy_date  = date(2023, 1, 15),
        sell_date = date(2024, 6, 15),
        buy_price = 1000,
        sell_price= 3000,
        quantity  = 100,
        ltcg_used_this_fy = 50_000
    )
    print("\n=== TEST 3 — LTCG above exemption ===")
    for k, v in t3.items():
        print(f"  {k:<22}: {v}")
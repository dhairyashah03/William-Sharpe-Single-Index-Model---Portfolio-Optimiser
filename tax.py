from datetime import date

# ── Indian Capital Gains Tax rates (post July 2024 Budget) ────────
STCG_RATE      = 0.20      # Short term  — held < 12 months
LTCG_RATE      = 0.125     # Long term   — held >= 12 months
LTCG_EXEMPTION = 125_000   # ₹1.25L exemption per financial year
LOSS_CF_YEARS  = 8         # Maximum carry-forward period (Indian IT Act)


def get_financial_year(d: date) -> str:
    """Returns FY string e.g. '2024-25' for any date in that FY."""
    if d.month >= 4:
        return f"{d.year}-{str(d.year + 1)[-2:]}"
    else:
        return f"{d.year - 1}-{str(d.year)[-2:]}"


def fy_start_year(fy: str) -> int:
    """Extract the start year from a FY string e.g. '2024-25' → 2024."""
    return int(fy.split('-')[0])


def expire_losses(carry_forward: dict, current_fy: str) -> dict:
    """
    Remove losses that are older than LOSS_CF_YEARS from the current FY.
    Losses incurred in FY X expire at the start of FY X + 8.
    """
    current_start = fy_start_year(current_fy)
    return {
        fy: amount
        for fy, amount in carry_forward.items()
        if current_start - fy_start_year(fy) < LOSS_CF_YEARS and amount > 0
    }


def apply_losses(gain: float, carry_forward: dict) -> tuple:
    """
    Apply carry-forward losses against a gain, oldest first.

    Returns:
        (remaining_gain, updated_carry_forward)
    """
    cf = dict(carry_forward)  # copy
    remaining = gain

    for fy in sorted(cf.keys(), key=lambda x: fy_start_year(x)):
        if remaining <= 0:
            break
        available = cf[fy]
        used      = min(available, remaining)
        cf[fy]    = round(available - used, 4)
        remaining = round(remaining - used, 4)

    # Drop exhausted entries
    cf = {fy: amt for fy, amt in cf.items() if amt > 0}
    return max(0.0, remaining), cf


def compute_tax(
    buy_date              : date,
    sell_date             : date,
    buy_price             : float,
    sell_price            : float,
    quantity              : int,
    ltcg_used_this_fy     : float = 0.0,
    stcl_carry_forward    : dict  = None,   # {fy_string: loss_amount}
    ltcl_carry_forward    : dict  = None,   # {fy_string: loss_amount}
) -> dict:
    """
    Compute capital gains tax for a single lot with full loss setoff.

    Setoff rules (Indian IT Act):
      STCG:  offset by STCL (current + carry-forward), then LTCL cannot offset STCG
      LTCG:  offset by LTCL first (current + carry-forward), then STCL
      After setoff: apply ₹1.25L LTCG exemption, then tax at applicable rate

    Carry-forward:
      STCL and LTCL can be carried forward up to 8 assessment years
      Losses accumulated in stcl_carry_forward / ltcl_carry_forward dicts
      Loss for current FY added to the dict under current FY key

    Parameters:
        buy_date           : date of purchase
        sell_date          : date of sale
        buy_price          : price per share at purchase
        sell_price         : price per share at sale
        quantity           : number of shares sold
        ltcg_used_this_fy  : cumulative LTCG gains realised this FY
                             (for ₹1.25L exemption tracking)
        stcl_carry_forward : {fy: amount} of available STCL to set off
        ltcl_carry_forward : {fy: amount} of available LTCL to set off

    Returns:
        dict with gain, tax, updated carry forwards and ltcg_used_this_fy
    """
    if stcl_carry_forward is None: stcl_carry_forward = {}
    if ltcl_carry_forward is None: ltcl_carry_forward = {}

    holding_days = (sell_date - buy_date).days
    cost         = buy_price * quantity
    proceeds     = sell_price * quantity
    gain         = proceeds - cost
    fy           = get_financial_year(sell_date)

    # ── Expire stale losses ───────────────────────────────────────
    stcl_cf = expire_losses(dict(stcl_carry_forward), fy)
    ltcl_cf = expire_losses(dict(ltcl_carry_forward), fy)

    # ── LOSS — record and return, no tax ─────────────────────────
    if gain <= 0:
        loss_abs     = abs(gain)
        holding_type = 'STCL' if holding_days < 365 else 'LTCL'

        if holding_type == 'STCL':
            stcl_cf[fy] = round(stcl_cf.get(fy, 0.0) + loss_abs, 4)
        else:
            ltcl_cf[fy] = round(ltcl_cf.get(fy, 0.0) + loss_abs, 4)

        return {
            'fy'                   : fy,
            'holding_days'         : holding_days,
            'holding_type'         : holding_type,
            'cost'                 : round(cost, 2),
            'proceeds'             : round(proceeds, 2),
            'gain'                 : round(gain, 2),
            'loss_used_for_setoff' : 0.0,
            'taxable_gain'         : 0.0,
            'tax'                  : 0.0,
            'ltcg_used_this_fy'    : round(ltcg_used_this_fy, 2),
            'stcl_carry_forward'   : stcl_cf,
            'ltcl_carry_forward'   : ltcl_cf,
        }

    # ── GAIN — apply setoff then compute tax ──────────────────────
    total_loss_setoff = 0.0

    if holding_days < 365:
        # ── STCG ──────────────────────────────────────────────────
        # Step 1: Offset with STCL carry-forward (LTCL cannot offset STCG)
        gain_after_setoff, stcl_cf = apply_losses(gain, stcl_cf)
        loss_used = gain - gain_after_setoff
        total_loss_setoff += loss_used

        taxable_gain = gain_after_setoff
        tax          = round(STCG_RATE * taxable_gain, 2)
        holding_type = 'STCG'
        new_ltcg_used = ltcg_used_this_fy   # STCG does not consume LTCG exemption

    else:
        # ── LTCG ──────────────────────────────────────────────────
        # Step 1: Offset with LTCL carry-forward first
        gain_after_ltcl, ltcl_cf = apply_losses(gain, ltcl_cf)
        ltcl_used = gain - gain_after_ltcl
        total_loss_setoff += ltcl_used

        # Step 2: Offset remaining gain with STCL carry-forward
        gain_after_stcl, stcl_cf = apply_losses(gain_after_ltcl, stcl_cf)
        stcl_used = gain_after_ltcl - gain_after_stcl
        total_loss_setoff += stcl_used

        # Step 3: Apply ₹1.25L LTCG exemption on whatever remains
        exemption_remaining = max(0.0, LTCG_EXEMPTION - ltcg_used_this_fy)
        taxable_gain        = max(0.0, gain_after_stcl - exemption_remaining)
        tax                 = round(LTCG_RATE * taxable_gain, 2)
        holding_type        = 'LTCG'

        # Track gross LTCG gain (before setoff) for exemption consumption
        # Only the portion NOT offset by losses counts toward the ₹1.25L bucket
        new_ltcg_used = ltcg_used_this_fy + gain_after_stcl

    return {
        'fy'                   : fy,
        'holding_days'         : holding_days,
        'holding_type'         : holding_type,
        'cost'                 : round(cost, 2),
        'proceeds'             : round(proceeds, 2),
        'gain'                 : round(gain, 2),
        'loss_used_for_setoff' : round(total_loss_setoff, 2),
        'taxable_gain'         : round(taxable_gain, 2),
        'tax'                  : tax,
        'ltcg_used_this_fy'    : round(new_ltcg_used, 2),
        'stcl_carry_forward'   : stcl_cf,
        'ltcl_carry_forward'   : ltcl_cf,
    }


if __name__ == "__main__":
    print("="*60)
    print("TAX MODULE — TEST SUITE WITH LOSS CARRY FORWARD")
    print("="*60)

    # Test 1 — Simple STCG, no losses
    t1 = compute_tax(
        buy_date=date(2024, 1, 15), sell_date=date(2024, 6, 15),
        buy_price=1000, sell_price=1500, quantity=100
    )
    print("\n=== TEST 1 — STCG, no carry forward ===")
    print(f"  Gain: ₹{t1['gain']:,.0f} | Tax: ₹{t1['tax']:,.0f} | Type: {t1['holding_type']}")
    assert t1['tax'] == 10000.0, f"Expected ₹10,000 got ₹{t1['tax']}"

    # Test 2 — STCG offset by STCL carry forward
    t2 = compute_tax(
        buy_date=date(2024, 1, 15), sell_date=date(2024, 6, 15),
        buy_price=1000, sell_price=1500, quantity=100,
        stcl_carry_forward={'2023-24': 30_000}   # ₹30K STCL available
    )
    print("\n=== TEST 2 — STCG ₹50K offset by STCL ₹30K ===")
    print(f"  Gain: ₹{t2['gain']:,.0f} | Loss setoff: ₹{t2['loss_used_for_setoff']:,.0f} | Taxable: ₹{t2['taxable_gain']:,.0f} | Tax: ₹{t2['tax']:,.0f}")
    assert t2['taxable_gain'] == 20000.0, f"Expected taxable ₹20K got ₹{t2['taxable_gain']}"
    assert t2['tax'] == 4000.0, f"Expected tax ₹4K got ₹{t2['tax']}"

    # Test 3 — LTCG offset by LTCL first then STCL, then exemption
    t3 = compute_tax(
        buy_date=date(2023, 1, 15), sell_date=date(2024, 6, 15),
        buy_price=1000, sell_price=3000, quantity=100,
        ltcg_used_this_fy=0,
        ltcl_carry_forward={'2023-24': 50_000},   # ₹50K LTCL
        stcl_carry_forward={'2023-24': 25_000},   # ₹25K STCL
    )
    print("\n=== TEST 3 — LTCG ₹2L offset by LTCL ₹50K + STCL ₹25K + exemption ₹1.25L ===")
    print(f"  Gain: ₹{t3['gain']:,.0f} | Loss setoff: ₹{t3['loss_used_for_setoff']:,.0f}")
    print(f"  After setoff: ₹{t3['gain']-t3['loss_used_for_setoff']:,.0f} | Taxable: ₹{t3['taxable_gain']:,.0f} | Tax: ₹{t3['tax']:,.0f}")
    # ₹2L - ₹50K LTCL - ₹25K STCL = ₹1.25L → exemption covers it all → tax = 0
    assert t3['taxable_gain'] == 0.0, f"Expected taxable ₹0 got ₹{t3['taxable_gain']}"
    assert t3['tax'] == 0.0, f"Expected tax ₹0 got ₹{t3['tax']}"

    # Test 4 — Loss carry forward: STCL created this FY
    t4 = compute_tax(
        buy_date=date(2024, 1, 15), sell_date=date(2024, 6, 15),
        buy_price=1500, sell_price=1000, quantity=100   # loss of ₹50K
    )
    print("\n=== TEST 4 — STCL created ₹50K ===")
    print(f"  Gain: ₹{t4['gain']:,.0f} | Type: {t4['holding_type']} | Tax: ₹{t4['tax']:,.0f}")
    print(f"  STCL carry forward: {t4['stcl_carry_forward']}")
    assert t4['tax'] == 0.0
    assert t4['stcl_carry_forward'].get('2024-25', 0) == 50000.0

    # Test 5 — Loss expiry: 9-year-old loss should be expired
    t5 = compute_tax(
        buy_date=date(2024, 1, 15), sell_date=date(2024, 6, 15),
        buy_price=1000, sell_price=1500, quantity=100,
        stcl_carry_forward={'2015-16': 40_000}   # 9 years old — should expire
    )
    print("\n=== TEST 5 — Expired STCL (9 years old) ===")
    print(f"  Tax: ₹{t5['tax']:,.0f} | Expired CF: {t5['stcl_carry_forward']}")
    assert t5['tax'] == 10000.0, "Expired loss should not reduce tax"

    print("\n✓ All tests passed")
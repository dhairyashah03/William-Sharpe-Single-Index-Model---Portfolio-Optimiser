# ── Date range ────────────────────────────────────────────────────
START_DATE = "2010-01-01"
END_DATE   = None          # None means today (handled in data_loader)

# ── Market proxy ──────────────────────────────────────────────────
INDEX_TICKER = "^NSEI"

# ── Risk-free rate — 10Y G-Sec yield, update manually ────────────
# Current yield as of March 2025: ~6.70%
RISK_FREE_RATE_ANNUAL = 6.70 / 100

# ── Minimum trading days for a stock to be included ───────────────
MIN_HISTORY_DAYS = 550     # ~3 years

# ── Rolling lookback window for beta/alpha regression ────────────
LOOKBACK_DAYS = 1008       # 4 years × 252 trading days

# ── Portfolio capital ─────────────────────────────────────────────
PORTFOLIO_VALUE = 5_000_000
import yfinance as yf

# Top 50 S&P 500 by market cap (as of early 2026)
SP500_TOP50 = [
    "AAPL", "MSFT", "NVDA", "AMZN", "GOOGL", "META", "BRK-B", "LLY", "AVGO", "TSM",
    "JPM", "TSLA", "WMT", "UNH", "V", "XOM", "MA", "ORCL", "PG", "COST",
    "JNJ", "HD", "ABBV", "NFLX", "BAC", "CRM", "KO", "CVX", "MRK", "AMD",
    "PEP", "TMO", "LIN", "ACN", "ADBE", "MCD", "CSCO", "ABT", "WFC", "DHR",
    "TXN", "PM", "NEE", "AMGN", "QCOM", "INTU", "ISRG", "IBM", "GE", "CAT",
]

# Sector metadata (yfinance ground-truth values, avoids an extra API call per ticker)
SECTOR_MAP: dict[str, str] = {
    "AAPL":  "Technology",
    "MSFT":  "Technology",
    "NVDA":  "Technology",
    "AMZN":  "Consumer Cyclical",
    "GOOGL": "Communication Services",
    "META":  "Communication Services",
    "BRK-B": "Financial Services",
    "LLY":   "Healthcare",
    "AVGO":  "Technology",
    "TSM":   "Technology",
    "JPM":   "Financial Services",
    "TSLA":  "Consumer Cyclical",
    "WMT":   "Consumer Defensive",
    "UNH":   "Healthcare",
    "V":     "Financial Services",
    "XOM":   "Energy",
    "MA":    "Financial Services",
    "ORCL":  "Technology",
    "PG":    "Consumer Defensive",
    "COST":  "Consumer Defensive",
    "JNJ":   "Healthcare",
    "HD":    "Consumer Cyclical",
    "ABBV":  "Healthcare",
    "NFLX":  "Communication Services",
    "BAC":   "Financial Services",
    "CRM":   "Technology",
    "KO":    "Consumer Defensive",
    "CVX":   "Energy",
    "MRK":   "Healthcare",
    "AMD":   "Technology",
    "PEP":   "Consumer Defensive",
    "TMO":   "Healthcare",
    "LIN":   "Basic Materials",
    "ACN":   "Technology",
    "ADBE":  "Technology",
    "MCD":   "Consumer Cyclical",
    "CSCO":  "Technology",
    "ABT":   "Healthcare",
    "WFC":   "Financial Services",
    "DHR":   "Healthcare",
    "TXN":   "Technology",
    "PM":    "Consumer Defensive",
    "NEE":   "Utilities",
    "AMGN":  "Healthcare",
    "QCOM":  "Technology",
    "INTU":  "Technology",
    "ISRG":  "Healthcare",
    "IBM":   "Technology",
    "GE":    "Industrials",
    "CAT":   "Industrials",
}

ALL_SECTORS: list[str] = sorted(set(SECTOR_MAP.values()))


def fetch_financials(ticker):
    """Fetch all required financial data using yfinance."""
    stock = yf.Ticker(ticker)

    # Annual financials
    income = stock.financials
    cashflow = stock.cashflow
    balance = stock.balance_sheet

    if income.empty or cashflow.empty or balance.empty:
        raise ValueError(f"Missing financial data for {ticker}")

    # Most recent annual column
    inc = income.iloc[:, 0]
    cf = cashflow.iloc[:, 0]
    bal = balance.iloc[:, 0]

    revenue = _get_row(inc, ["Total Revenue"])
    net_income = _get_row(inc, ["Net Income"])
    fcf = _get_row(cf, ["Free Cash Flow"])
    total_debt = _get_row(bal, ["Total Debt"])
    cash = _get_row(bal, ["Cash And Cash Equivalents", "Cash Cash Equivalents And Short Term Investments"])
    shares = stock.info.get("sharesOutstanding", 0)

    # Screener WACC inputs
    beta = stock.info.get("beta", 1.0) or 1.0
    market_cap = stock.info.get("marketCap", 0) or 0
    interest_expense = abs(_get_row(inc, ["Interest Expense", "Interest Expense Non Operating"]))
    pretax_income = _get_row(inc, ["Pretax Income"])
    tax_provision = _get_row(inc, ["Tax Provision"])
    if pretax_income and pretax_income > 0:
        tax_rate = max(0.0, min(0.5, tax_provision / pretax_income))
    else:
        tax_rate = 0.21

    # Calculate growth rate from revenue history
    growth_rate = _calc_growth(income)

    return {
        "revenue": revenue,
        "net_income": net_income,
        "free_cash_flow": fcf,
        "total_debt": total_debt or 0,
        "cash": cash or 0,
        "shares_outstanding": shares,
        "growth_rate": growth_rate,
        "beta": beta,
        "market_cap": market_cap,
        "interest_expense": interest_expense,
        "tax_rate": tax_rate,
    }


def fetch_price(ticker):
    """Fetch current share price."""
    stock = yf.Ticker(ticker)
    price = stock.info.get("currentPrice") or stock.info.get("regularMarketPrice")
    if not price:
        raise ValueError(f"No price data for {ticker}")
    return price


def calc_screener_wacc(fin: dict, rf: float = 0.043, erp: float = 0.055) -> float:
    """Compute WACC for screener using CAPM + after-tax cost of debt."""
    beta = max(fin.get("beta", 1.0), 0.6)
    ke = rf + beta * erp
    debt = fin.get("total_debt", 0)
    interest = fin.get("interest_expense", 0)
    kd_pre = (interest / debt) if debt > 0 else 0.05
    kd = kd_pre * (1 - fin.get("tax_rate", 0.21))
    eq_val = fin.get("market_cap", 0)
    total_cap = eq_val + debt
    if total_cap <= 0:
        return ke
    wacc = (eq_val / total_cap) * ke + (debt / total_cap) * kd
    return max(0.06, min(0.20, wacc))


def _get_row(series, labels):
    """Try multiple row labels and return the first match."""
    for label in labels:
        if label in series.index:
            val = series[label]
            if val is not None:
                return float(val)
    return 0


def _calc_growth(income_df):
    """Calculate revenue CAGR from available annual data."""
    try:
        revenues = []
        for col in income_df.columns:
            for label in ["Total Revenue"]:
                if label in income_df.index:
                    val = income_df.loc[label, col]
                    if val and float(val) > 0:
                        revenues.append(float(val))

        if len(revenues) >= 2:
            # Columns are newest-first, so reverse
            oldest = revenues[-1]
            newest = revenues[0]
            years = len(revenues) - 1
            if oldest > 0:
                cagr = (newest / oldest) ** (1 / years) - 1
                return cagr
    except Exception:
        pass
    return 0.05  # Default 5%

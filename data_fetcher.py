"""Fetch US stock financial data from Yahoo Finance via yfinance."""

import yfinance as yf


def fetch_stock_info(symbol):
    """Fetch basic stock info: name, current price, and shares outstanding.

    Returns dict with keys 'name', 'price', 'shares' (in millions),
    or None on any error.
    """
    try:
        ticker = yf.Ticker(symbol)
        info = ticker.info
        name = info.get("shortName")
        price = info.get("currentPrice")
        shares_raw = info.get("sharesOutstanding")
        if shares_raw is None:
            return None
        return {
            "name": name,
            "price": price,
            "shares": shares_raw / 1_000_000,
        }
    except Exception:
        return None


def determine_quarter_label(date, fiscal_year_end_month):
    """Compute a quarter label like '1231Q1' from a report date and fiscal year end month.

    The fiscal year is divided into 4 quarters starting the month after the
    fiscal year end. For example, fiscal year ending in December (month=12):
        Jan-Mar = Q1, Apr-Jun = Q2, Jul-Sep = Q3, Oct-Dec = Q4
    For fiscal year ending in September (month=9):
        Oct-Dec = Q1, Jan-Mar = Q2, Apr-Jun = Q3, Jul-Sep = Q4

    The label format is MMDDQX where MMDD is the last day of the fiscal year
    end month, and QX is the quarter number.
    """
    import calendar

    # Determine which quarter this date falls into relative to the fiscal year.
    # Q1 starts the month right after fiscal_year_end_month.
    month = date.month
    # Months offset from the start of the fiscal year (1-based).
    # First month of fiscal year is fiscal_year_end_month + 1.
    offset = (month - fiscal_year_end_month - 1) % 12  # 0-based offset
    quarter = offset // 3 + 1  # 1..4

    # Build the MMDD portion from the fiscal year end month's last day.
    last_day = calendar.monthrange(date.year, fiscal_year_end_month)[1]
    mmdd = f"{fiscal_year_end_month:02d}{last_day:02d}"

    return f"{mmdd}Q{quarter}"


def _guess_fiscal_year_end_month(ticker):
    """Try to determine the fiscal year end month from ticker info or quarterly data."""
    info = ticker.info

    # yfinance sometimes provides a 'fiscalYearEnd' field (month name or date string).
    fye = info.get("fiscalYearEnd")
    if fye:
        # Could be a month name like "September" or a date string.
        import calendar

        if isinstance(fye, str):
            # Try matching a month name.
            for i, name in enumerate(calendar.month_name):
                if name and fye.lower().startswith(name.lower()):
                    return i
        if isinstance(fye, int):
            return fye

    # Fallback: look at the last quarterly income statement date.
    # The Q4 report date typically falls in the fiscal year end month.
    qis = ticker.quarterly_income_stmt
    if qis is not None and not qis.empty:
        # Columns are dates (newest first). The most recent date's month is a
        # reasonable guess — but it could be any quarter. Use the most common
        # month across the last 4 quarters to find the pattern. Fiscal year end
        # is the month of the Q4 report. Among 4 consecutive quarters, Q4's
        # month equals the fiscal year end month. We pick the month that, when
        # treated as the fiscal year end, assigns one of the dates to Q4.
        dates = sorted(qis.columns, reverse=True)
        months = [d.month for d in dates[:4]]
        # Simple heuristic: assume the latest quarter's month is the fiscal
        # year end if that month appears once, otherwise default to December.
        if len(set(months)) >= 4:
            # All different months — good, the latest is likely the most recent
            # quarter but not necessarily the year-end. Default to December.
            return 12
        # If some months repeat across years, just use the latest date's month.
        return months[0] if months else 12

    return 12  # default


def fetch_quarterly_financials(symbol):
    """Fetch quarterly Net Income and Revenue for a stock.

    Returns a list of dicts sorted newest first, each with:
        date (datetime), net_income (float), revenue (float),
        quarter_label (str like '1231Q1')
    Returns None on error.
    """
    try:
        ticker = yf.Ticker(symbol)
        qis = ticker.quarterly_income_stmt
        if qis is None or qis.empty:
            return None

        fiscal_month = _guess_fiscal_year_end_month(ticker)

        results = []
        # Columns are dates (Timestamp), rows are financial line items.
        for col_date in qis.columns:
            try:
                net_income = float(qis.at["Net Income", col_date])
            except (KeyError, ValueError, TypeError):
                net_income = None
            try:
                revenue = float(qis.at["Total Revenue", col_date])
            except (KeyError, ValueError, TypeError):
                revenue = None

            label = determine_quarter_label(col_date, fiscal_month)
            results.append({
                "date": col_date.to_pydatetime() if hasattr(col_date, "to_pydatetime") else col_date,
                "net_income": net_income,
                "revenue": revenue,
                "quarter_label": label,
            })

        # Sort newest first.
        results.sort(key=lambda r: r["date"], reverse=True)
        return results
    except Exception:
        return None

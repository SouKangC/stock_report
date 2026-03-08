"""Financial metrics calculation module for quarterly stock reports."""


def calc_yoy_ratio(current, year_ago):
    """Return current / year_ago - 1, or None if invalid."""
    if current is None or year_ago is None or year_ago == 0:
        return None
    return current / year_ago - 1


def calc_ttm(values):
    """Return sum of exactly 4 quarterly values, or None if fewer available."""
    if values is None or len(values) != 4 or any(v is None for v in values):
        return None
    return sum(values)


def calc_qoq_ratio(current_ttm, prev_ttm):
    """Return current_ttm / prev_ttm - 1, or None if invalid."""
    if current_ttm is None or prev_ttm is None or prev_ttm == 0:
        return None
    return current_ttm / prev_ttm - 1


def calc_profit_margin(ttm_profit, ttm_revenue):
    """Return ttm_profit / ttm_revenue, or None if ttm_revenue is 0 or None."""
    if ttm_profit is None or ttm_revenue is None or ttm_revenue == 0:
        return None
    return ttm_profit / ttm_revenue


def build_quarter_metrics(quarterly_data, ticker):
    """Build per-quarter metrics dicts from raw quarterly data.

    Args:
        quarterly_data: list of dicts with keys date, net_income, revenue,
            quarter_label. Sorted newest first.
        ticker: company symbol string.

    Returns:
        List of dicts (newest first), each with 13 fields.
    """
    n = len(quarterly_data)
    results = []

    for i, q in enumerate(quarterly_data):
        raw_income = q.get("net_income")
        raw_revenue = q.get("revenue")

        # Convert to millions
        profit = raw_income / 1_000_000 if raw_income is not None else None
        revenue = raw_revenue / 1_000_000 if raw_revenue is not None else None

        # YoY: compare to quarter at index i+4 (same quarter last year)
        year_ago_profit = None
        year_ago_revenue = None
        if i + 4 < n:
            ya = quarterly_data[i + 4]
            if ya.get("net_income") is not None:
                year_ago_profit = ya["net_income"] / 1_000_000
            if ya.get("revenue") is not None:
                year_ago_revenue = ya["revenue"] / 1_000_000

        profit_yoy = calc_yoy_ratio(profit, year_ago_profit)
        revenue_yoy = calc_yoy_ratio(revenue, year_ago_revenue)

        # TTM: sum of current + 3 prior quarters (indices i..i+3)
        if i + 3 < n:
            ttm_profits = [
                quarterly_data[i + j].get("net_income")
                for j in range(4)
            ]
            ttm_revenues = [
                quarterly_data[i + j].get("revenue")
                for j in range(4)
            ]
            # Convert to millions for TTM
            ttm_profit_vals = [
                v / 1_000_000 if v is not None else None for v in ttm_profits
            ]
            ttm_revenue_vals = [
                v / 1_000_000 if v is not None else None for v in ttm_revenues
            ]
        else:
            ttm_profit_vals = None
            ttm_revenue_vals = None

        profit_ttm = calc_ttm(ttm_profit_vals)
        revenue_ttm = calc_ttm(ttm_revenue_vals)

        # TTM YoY: compare current TTM to TTM from 4 quarters ago
        profit_ttm_yoy_ago = None
        revenue_ttm_yoy_ago = None
        if i + 7 < n:
            ttm_profits_ya = [
                quarterly_data[i + 4 + j].get("net_income")
                for j in range(4)
            ]
            ttm_revenues_ya = [
                quarterly_data[i + 4 + j].get("revenue")
                for j in range(4)
            ]
            profit_ttm_yoy_ago = calc_ttm(
                [v / 1_000_000 if v is not None else None for v in ttm_profits_ya]
            )
            revenue_ttm_yoy_ago = calc_ttm(
                [v / 1_000_000 if v is not None else None for v in ttm_revenues_ya]
            )

        profit_ttm_yoy = calc_yoy_ratio(profit_ttm, profit_ttm_yoy_ago)
        revenue_ttm_yoy = calc_yoy_ratio(revenue_ttm, revenue_ttm_yoy_ago)

        # TTM QoQ: compare current TTM to TTM from 1 quarter ago
        profit_ttm_prev = None
        revenue_ttm_prev = None
        if i + 4 < n:
            ttm_profits_prev = [
                quarterly_data[i + 1 + j].get("net_income")
                for j in range(4)
            ]
            ttm_revenues_prev = [
                quarterly_data[i + 1 + j].get("revenue")
                for j in range(4)
            ]
            profit_ttm_prev = calc_ttm(
                [v / 1_000_000 if v is not None else None for v in ttm_profits_prev]
            )
            revenue_ttm_prev = calc_ttm(
                [v / 1_000_000 if v is not None else None for v in ttm_revenues_prev]
            )

        profit_ttm_qoq = calc_qoq_ratio(profit_ttm, profit_ttm_prev)
        revenue_ttm_qoq = calc_qoq_ratio(revenue_ttm, revenue_ttm_prev)

        # Profit margin TTM
        profit_margin_ttm = calc_profit_margin(profit_ttm, revenue_ttm)

        results.append({
            "name": ticker,
            "quarter_label": q.get("quarter_label", ""),
            "profit": profit,
            "profit_yoy": profit_yoy,
            "profit_ttm": profit_ttm,
            "profit_ttm_yoy": profit_ttm_yoy,
            "profit_ttm_qoq": profit_ttm_qoq,
            "revenue": revenue,
            "revenue_yoy": revenue_yoy,
            "revenue_ttm": revenue_ttm,
            "revenue_ttm_yoy": revenue_ttm_yoy,
            "revenue_ttm_qoq": revenue_ttm_qoq,
            "profit_margin_ttm": profit_margin_ttm,
        })

    return results

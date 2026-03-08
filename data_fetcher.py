"""Fetch US stock financial data from Yahoo Finance (basic info) and SEC EDGAR (quarterly financials)."""

import calendar
import json
import os
import pathlib
import urllib.request
from datetime import datetime, timedelta

import yfinance as yf

# Load .env file from the same directory as this module
_env_path = pathlib.Path(__file__).resolve().parent / ".env"
if _env_path.exists():
    for line in _env_path.read_text().splitlines():
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            key, _, value = line.partition("=")
            os.environ.setdefault(key.strip(), value.strip())

# SEC EDGAR requires a User-Agent header with contact info
_SEC_USER_AGENT = "StockReport/1.0 (stock-report@example.com)"
_SEC_FACTS_URL = "https://data.sec.gov/api/xbrl/companyfacts/CIK{cik}.json"
_SEC_TICKERS_URL = "https://www.sec.gov/files/company_tickers.json"

# Alpha Vantage (free tier, 25 req/day — covers 200k+ global stocks)
_AV_BASE_URL = "https://www.alphavantage.co/query"

# In-memory cache for ticker → CIK mapping
_cik_cache = {}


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
    fiscal year end. For example, fiscal year ending in September (month=9):
        Oct-Dec = Q1, Jan-Mar = Q2, Apr-Jun = Q3, Jul-Sep = Q4

    The label format is MMDDQX where MMDD is the last day of THIS quarter's
    end month (from the report date), and QX is the fiscal quarter number.
    E.g. AAPL Dec quarter -> "1231Q1", AAPL Sep quarter -> "0930Q4".
    """
    month = date.month
    # Fiscal quarter: Q1 starts the month right after fiscal_year_end_month.
    offset = (month - fiscal_year_end_month - 1) % 12  # 0-based offset
    quarter = offset // 3 + 1  # 1..4

    # MMDD = last day of THIS quarter's end month (the report date's month).
    last_day = calendar.monthrange(date.year, month)[1]
    mmdd = f"{month:02d}{last_day:02d}"

    return f"{mmdd}Q{quarter}"


# ---------------------------------------------------------------------------
# SEC EDGAR helpers
# ---------------------------------------------------------------------------

def _sec_fetch_json(url):
    """Fetch JSON from SEC EDGAR with required User-Agent header."""
    req = urllib.request.Request(url, headers={"User-Agent": _SEC_USER_AGENT})
    with urllib.request.urlopen(req, timeout=30) as resp:
        return json.loads(resp.read().decode("utf-8"))


def _get_cik(symbol):
    """Map stock ticker symbol to SEC CIK number (as string)."""
    global _cik_cache
    if not _cik_cache:
        data = _sec_fetch_json(_SEC_TICKERS_URL)
        for entry in data.values():
            _cik_cache[entry["ticker"].upper()] = str(entry["cik_str"])
    return _cik_cache.get(symbol.upper())


def _extract_quarterly_values(entries):
    """Extract per-quarter values from SEC XBRL entries.

    For each fiscal year, if the fiscal-Q4 quarter (the one ending at FYE)
    is missing from the frame data, it is computed as:
        annual value - 9-month cumulative value

    Returns:
        quarterly: dict  {frame_key -> entry_dict}  e.g. {'CY2024Q1': {...}}
        annual:    dict  {frame_key -> entry_dict}  e.g. {'CY2024': {...}}
    """
    quarterly = {}  # frame -> entry
    annual = {}     # frame (CYxxxx) -> entry
    nine_month = {} # start_date -> entry (9-month cumulative, ~270 days)

    for item in entries:
        frame = item.get("frame", "")
        start = item.get("start", "")
        end = item.get("end", "")

        if frame and frame.startswith("CY") and "Q" in frame:
            if frame not in quarterly:
                quarterly[frame] = item
        elif frame and frame.startswith("CY") and "Q" not in frame:
            if frame not in annual:
                annual[frame] = item
        elif start and end and not frame:
            s = datetime.strptime(start, "%Y-%m-%d")
            e = datetime.strptime(end, "%Y-%m-%d")
            days = (e - s).days
            if 250 <= days <= 290 and start not in nine_month:
                nine_month[start] = item

    # Compute missing fiscal-Q4 quarters.
    # For each annual entry (e.g. CY2020), check which of Q1-Q4 is absent.
    # SEC assigns CYxxxxQ1-Q4 based on the company's fiscal quarters within
    # that fiscal year label, NOT standard calendar quarters. E.g. NVDA
    # (FYE Jan): CY2020Q4 = Nov 2020 - Jan 2021.
    for ann_frame, ann_item in annual.items():
        ann_start = ann_item.get("start", "")
        ann_end = ann_item.get("end", "")
        if not ann_start or not ann_end:
            continue

        nm = nine_month.get(ann_start)
        if nm is None:
            continue

        # Determine which Q is missing for this CY year
        ann_year_str = ann_frame[2:]  # "CY2020" -> "2020"
        existing_qs = set()
        for f in quarterly:
            if f.startswith(f"CY{ann_year_str}Q"):
                try:
                    existing_qs.add(int(f[-1]))
                except ValueError:
                    pass
        missing_qs = {1, 2, 3, 4} - existing_qs
        if len(missing_qs) != 1:
            continue  # can't determine unique missing quarter

        missing_q = missing_qs.pop()
        missing_frame = f"CY{ann_year_str}Q{missing_q}"

        quarterly[missing_frame] = {
            "val": ann_item["val"] - nm["val"],
            "end": ann_end,
            "start": nm["end"],
            "frame": missing_frame,
        }

    return quarterly, annual


def _get_fx_rate(currency):
    """Get exchange rate from a foreign currency to USD.

    Returns the conversion factor (multiply by this to get USD), or None.
    """
    if not currency or currency.upper() == "USD":
        return 1.0
    try:
        pair = f"{currency.upper()}USD=X"
        fx = yf.Ticker(pair)
        rate = fx.info.get("regularMarketPrice")
        if rate and rate > 0:
            return float(rate)
    except Exception:
        pass
    return None


def _fetch_quarterly_yfinance(symbol):
    """Fallback: fetch quarterly data from yfinance (typically ~5 quarters).

    Used for foreign companies (ADRs like TSM, BABA) that don't file
    quarterly reports with the SEC. Financial values are converted to USD.
    """
    try:
        import math
        ticker = yf.Ticker(symbol)
        qis = ticker.quarterly_income_stmt
        if qis is None or qis.empty:
            return None

        # Guess fiscal year end month
        ais = ticker.income_stmt
        if ais is not None and not ais.empty:
            fiscal_month = ais.columns[0].month
        else:
            fiscal_month = 12

        # Convert to USD if financial currency differs
        fin_currency = ticker.info.get("financialCurrency", "USD")
        fx_rate = _get_fx_rate(fin_currency) if fin_currency != "USD" else 1.0
        if fx_rate is None:
            fx_rate = 1.0  # fallback: no conversion

        results = []
        for col_date in qis.columns:
            try:
                net_income = float(qis.at["Net Income", col_date])
                if math.isnan(net_income):
                    net_income = None
                elif fx_rate != 1.0:
                    net_income *= fx_rate
            except (KeyError, ValueError, TypeError):
                net_income = None
            try:
                revenue = float(qis.at["Total Revenue", col_date])
                if math.isnan(revenue):
                    revenue = None
                elif fx_rate != 1.0:
                    revenue *= fx_rate
            except (KeyError, ValueError, TypeError):
                revenue = None

            dt = col_date.to_pydatetime() if hasattr(col_date, "to_pydatetime") else col_date
            if dt.year < 2017:
                continue
            label = determine_quarter_label(dt, fiscal_month)
            results.append({
                "date": dt,
                "net_income": net_income,
                "revenue": revenue,
                "quarter_label": label,
            })

        results.sort(key=lambda r: r["date"], reverse=True)
        return results
    except Exception:
        return None


def _fetch_quarterly_alphavantage(symbol):
    """Fetch quarterly data from Alpha Vantage (all history in one call).

    Requires ALPHA_VANTAGE_API_KEY env var.  Returns results in the same
    format as _fetch_quarterly_yfinance(), or None if unavailable.
    """
    api_key = os.environ.get("ALPHA_VANTAGE_API_KEY")
    if not api_key:
        return None

    try:
        url = (
            f"{_AV_BASE_URL}?function=INCOME_STATEMENT"
            f"&symbol={symbol}&apikey={api_key}"
        )
        req = urllib.request.Request(url)
        with urllib.request.urlopen(req, timeout=30) as resp:
            data = json.loads(resp.read().decode("utf-8"))

        quarterly_reports = data.get("quarterlyReports")
        if not quarterly_reports:
            return None

        # Determine fiscal year end month from annualReports
        fiscal_month = 12
        annual_reports = data.get("annualReports", [])
        if annual_reports:
            try:
                fye_date = datetime.strptime(annual_reports[0]["fiscalDateEnding"], "%Y-%m-%d")
                fiscal_month = fye_date.month
            except (KeyError, ValueError):
                pass

        # Currency conversion (Alpha Vantage reports in the company's local currency)
        reported_currency = None
        for rpt in quarterly_reports:
            reported_currency = rpt.get("reportedCurrency")
            if reported_currency:
                break
        fx_rate = _get_fx_rate(reported_currency) if reported_currency else 1.0
        if fx_rate is None:
            fx_rate = 1.0

        results = []
        for rpt in quarterly_reports:
            date_str = rpt.get("fiscalDateEnding", "")
            if not date_str:
                continue
            try:
                raw_dt = datetime.strptime(date_str, "%Y-%m-%d")
            except ValueError:
                continue

            if raw_dt.year < 2017:
                continue

            # Snap to end-of-month (same pattern as SEC path)
            if raw_dt.day <= 5:
                prev = raw_dt.replace(day=1) - timedelta(days=1)
                end_date = prev.replace(day=calendar.monthrange(prev.year, prev.month)[1])
            else:
                end_date = raw_dt.replace(day=calendar.monthrange(raw_dt.year, raw_dt.month)[1])

            # Parse financials — Alpha Vantage uses "None" string for missing data
            def _parse_val(key):
                v = rpt.get(key)
                if v is None or v == "None":
                    return None
                try:
                    val = float(v)
                    return val * fx_rate if fx_rate != 1.0 else val
                except (ValueError, TypeError):
                    return None

            revenue = _parse_val("totalRevenue")
            net_income = _parse_val("netIncome")
            label = determine_quarter_label(end_date, fiscal_month)

            results.append({
                "date": end_date,
                "net_income": net_income,
                "revenue": revenue,
                "quarter_label": label,
            })

        if not results:
            return None

        results.sort(key=lambda r: r["date"], reverse=True)
        return results

    except Exception:
        return None


def _fetch_quarterly_fallback(symbol):
    """Try Alpha Vantage first, then yfinance as final fallback."""
    result = _fetch_quarterly_alphavantage(symbol)
    if result:
        return result
    return _fetch_quarterly_yfinance(symbol)


def fetch_quarterly_financials(symbol):
    """Fetch quarterly Net Income and Revenue for a stock.

    Primary source: SEC EDGAR XBRL API (US companies, data back to 2008+).
    Fallback chain: Alpha Vantage (30+ quarters, needs API key) → yfinance (~5 quarters).

    Returns a list of dicts sorted newest first, each with:
        date (datetime), net_income (float), revenue (float),
        quarter_label (str like '1231Q1')
    Returns None on error.
    """
    try:
        cik = _get_cik(symbol)
        if not cik:
            return _fetch_quarterly_fallback(symbol)

        cik_padded = cik.zfill(10)
        url = _SEC_FACTS_URL.format(cik=cik_padded)
        data = _sec_fetch_json(url)

        facts = data.get("facts", {}).get("us-gaap", {})
        if not facts:
            # Foreign companies use IFRS, no quarterly SEC data — use yfinance
            return _fetch_quarterly_fallback(symbol)

        # --- Net Income (try multiple XBRL tags, earlier tag has priority) ---
        ni_tags = [
            "NetIncomeLoss",
            "ProfitLoss",
            "NetIncomeLossAvailableToCommonStockholdersBasic",
        ]
        ni_quarterly = {}
        ni_annual = {}
        for tag in ni_tags:
            tag_entries = facts.get(tag, {}).get("units", {}).get("USD", [])
            if not tag_entries:
                continue
            q, a = _extract_quarterly_values(tag_entries)
            for frame, entry in q.items():
                if frame not in ni_quarterly:
                    ni_quarterly[frame] = entry
            for frame, entry in a.items():
                if frame not in ni_annual:
                    ni_annual[frame] = entry

        # Post-merge: compute missing Q4 from merged NI quarterly + annual
        for ann_frame, ann_item in ni_annual.items():
            year_str = ann_frame[2:]
            existing_qs = set()
            for f in ni_quarterly:
                if f.startswith(f"CY{year_str}Q"):
                    try:
                        existing_qs.add(int(f[-1]))
                    except ValueError:
                        pass
            missing_qs = {1, 2, 3, 4} - existing_qs
            if len(missing_qs) != 1:
                continue
            missing_q = missing_qs.pop()
            missing_frame = f"CY{year_str}Q{missing_q}"
            other_sum = sum(
                ni_quarterly[f"CY{year_str}Q{q}"]["val"]
                for q in existing_qs
            )
            ni_quarterly[missing_frame] = {
                "val": ann_item["val"] - other_sum,
                "end": ann_item.get("end", ""),
                "frame": missing_frame,
            }

        # --- Revenue (try multiple XBRL tags, earlier tag has priority) ---
        rev_tags = [
            "RevenueFromContractWithCustomerExcludingAssessedTax",
            "SalesRevenueNet",
            "Revenues",
        ]
        rev_quarterly = {}
        rev_annual = {}
        for tag in rev_tags:
            tag_entries = facts.get(tag, {}).get("units", {}).get("USD", [])
            if not tag_entries:
                continue
            q, a = _extract_quarterly_values(tag_entries)
            for frame, entry in q.items():
                if frame not in rev_quarterly:
                    rev_quarterly[frame] = entry
            for frame, entry in a.items():
                if frame not in rev_annual:
                    rev_annual[frame] = entry

        # Post-merge: compute missing Q4 from merged quarterly + annual data
        for ann_frame, ann_item in rev_annual.items():
            year_str = ann_frame[2:]  # "CY2020" -> "2020"
            existing_qs = set()
            for f in rev_quarterly:
                if f.startswith(f"CY{year_str}Q"):
                    try:
                        existing_qs.add(int(f[-1]))
                    except ValueError:
                        pass
            missing_qs = {1, 2, 3, 4} - existing_qs
            if len(missing_qs) != 1:
                continue
            missing_q = missing_qs.pop()
            missing_frame = f"CY{year_str}Q{missing_q}"
            # Q4 = annual - sum of other 3 quarters
            other_sum = sum(
                rev_quarterly[f"CY{year_str}Q{q}"]["val"]
                for q in existing_qs
            )
            ann_end = ann_item.get("end", "")
            rev_quarterly[missing_frame] = {
                "val": ann_item["val"] - other_sum,
                "end": ann_end,
                "frame": missing_frame,
            }

        # --- Fiscal year end month (from most recent annual NI entry) ---
        fiscal_month = 12
        if ni_annual:
            latest = max(ni_annual.values(), key=lambda x: x.get("end", ""))
            end_str = latest.get("end", "")
            if end_str:
                fiscal_month = datetime.strptime(end_str, "%Y-%m-%d").month

        # --- Combine into results ---
        all_frames = set(ni_quarterly.keys()) | set(rev_quarterly.keys())

        results = []
        for frame in all_frames:
            try:
                yr = int(frame[2:6])
            except (ValueError, IndexError):
                continue

            if yr < 2017:
                continue

            ni_entry = ni_quarterly.get(frame)
            rev_entry = rev_quarterly.get(frame)
            end_str = (ni_entry or rev_entry or {}).get("end", "")
            if not end_str:
                continue

            # Snap SEC end date to the correct month: if the day is <= 5,
            # the date likely belongs to the previous month (e.g. 2017-07-01
            # for a Jun quarter, or 2021-05-02 for an Apr quarter).
            raw_dt = datetime.strptime(end_str, "%Y-%m-%d")
            if raw_dt.day <= 5:
                prev = raw_dt.replace(day=1) - timedelta(days=1)
                end_date = prev.replace(day=calendar.monthrange(prev.year, prev.month)[1])
            else:
                end_date = raw_dt.replace(day=calendar.monthrange(raw_dt.year, raw_dt.month)[1])

            if end_date.year < 2017:
                continue

            net_income = ni_entry["val"] if ni_entry else None
            revenue = rev_entry["val"] if rev_entry else None

            label = determine_quarter_label(end_date, fiscal_month)

            results.append({
                "date": end_date,
                "net_income": net_income,
                "revenue": revenue,
                "quarter_label": label,
            })

        if not results:
            # SEC had the company but no quarterly data — try yfinance
            return _fetch_quarterly_fallback(symbol)

        # Deduplicate by date (keep first occurrence — has most data)
        seen_dates = set()
        deduped = []
        for r in results:
            if r["date"] not in seen_dates:
                seen_dates.add(r["date"])
                deduped.append(r)

        deduped.sort(key=lambda r: r["date"], reverse=True)
        return deduped

    except Exception:
        # SEC fetch failed — try yfinance as fallback
        return _fetch_quarterly_fallback(symbol)

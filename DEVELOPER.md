# Stock Report Manager — Developer Reference

## Overview

A Tkinter GUI application (美股财务报表管理器) that fetches quarterly financial data for US and foreign stocks, displays them in a treeview, and exports to a formatted Excel workbook with formulas, styling, and navigation bookmarks.

**Location**: `/Users/soukangc/Documents/Project/stock_report/`

## File Structure

| File | Purpose |
|------|---------|
| `report_manager.py` | Main GUI app (Tkinter). Entry point via `main()`. |
| `data_fetcher.py` | Fetches stock data from SEC EDGAR, Alpha Vantage, and yfinance. |
| `calculator.py` | Computes derived metrics (YoY, TTM, margins) from raw quarterly data. |
| `excel_writer.py` | Reads/writes the Excel workbook with openpyxl (formatting, formulas, navigation). |
| `.env` | Contains `ALPHA_VANTAGE_API_KEY` (loaded at module level by `data_fetcher.py`). |
| `启动报表管理器.command` | macOS launcher — creates venv, runs app, closes terminal on exit. |
| `启动报表管理器.bat` | Windows launcher — same auto-setup pattern. |
| `.gitignore` | Ignores `.env`, `.venv/`, `__pycache__/`. |

## Architecture

### Data Flow

```
User adds ticker
  → data_fetcher.fetch_stock_info(symbol)      → {name, price, shares}
  → data_fetcher.fetch_quarterly_financials(symbol) → [{date, net_income, revenue, quarter_label}, ...]
  → calculator.build_quarter_metrics(quarters, ticker) → [{name, profit, revenue, profit_yoy, ...}, ...]
  → Merge with existing data (preserve historical quarters)
  → Display in treeview
  → Save to Excel via excel_writer
```

### Data Source Fallback Chain

```
SEC EDGAR (us-gaap XBRL)  →  Alpha Vantage  →  yfinance
   (US companies,              (all stocks,       (all stocks,
    data back to 2008+)         30+ quarters,      ~6 quarters,
                                needs API key)     no key needed)
```

**SEC EDGAR XBRL tags** (multiple tags tried, first match wins):
- Net Income: `NetIncomeLoss`, `ProfitLoss`, `NetIncomeLossAvailableToCommonStockholdersBasic`
- Revenue: `RevenueFromContractWithCustomerExcludingAssessedTax`, `SalesRevenueNet`, `Revenues`

**Q4 computation**: SEC only provides Q1-Q3 quarterly frames + annual totals. Q4 is computed as `annual - sum(Q1..Q3)`. This is done per-tag first, then as a post-merge pass across tags (needed for GOOGL where different tags cover different quarters).

### Quarter Label System

Two label formats coexist:
- **`quarter_label`** (MMDDQX): From SEC fiscal calendar. E.g. `1231Q1` = Dec 31 fiscal Q1. The MMDD is the fiscal quarter end date, QX is the fiscal quarter number.
- **`header_label`** (YYYYQX): Calendar-based. E.g. `2025Q4`. Used for column headers and deduplication during merge.

**`_date_to_quarter_label(date)`** maps fiscal end dates to calendar quarters:
- If month is the first of a calendar quarter (Jan/Apr/Jul/Oct), it maps to the *previous* quarter. This handles companies like NVDA (FYE Jan) where Jan 2026 = calendar 2025Q4.

**In Excel data rows**: The MMDD comes from `quarter_label`, but the Q number follows the header. E.g. NVDA's Jan quarter: MMDD=`0131` + header's `Q4` → displayed as `0131Q4`.

**In treeview**: "最新季度" shows `MMDD/QX` format (e.g. `1231/Q4`).

### Treeview Columns

```
code | name | latest_q | status | source
```
- `source` column: shows "Yahoo ↗", clicking opens Yahoo Finance in browser (bound to `<ButtonRelease-1>` on column #5).

### Reordering & Dividers

- **▲/▼ buttons**: Move selected treeview item up/down, auto-saves to Excel.
- **分隔线 button**: Inserts a divider row (iid starts with `---div`).
- **In treeview**: Dividers display as `────` with gray background tag.
- **In Excel**: Dividers apply a medium bottom border to the stock row *above* — no extra row. Detected on load via `row_has_divider_border()`.
- **Zebra stripes**: `_restripe()` alternates stripe tags on stock rows, skipping dividers.

### Excel Output Details

**Zoom**: 160% (`ws.sheet_view.zoomScale`).
**Freeze panes**: `H2` (header row + snapshot columns A-G always visible).
**Navigation bookmarks**: Defined names like `Nav01_2025Q4` in the Name Box dropdown. Zero-padded index ensures newest-first alphabetical sort.

**Column layout**:
- A-G: Snapshot area (ticker, price, shares, market cap formula, P/E, P/S, trailing P/E)
- H onwards: Quarter sections, each 13 columns wide (`QUARTER_SECTION_WIDTH = 13`):
  - Offset 0: Name (bold)
  - Offset 1: Quarter label (red font)
  - Offset 2: Profit (bold)
  - Offset 3: Profit YoY formula (cyan fill)
  - Offset 4: Profit TTM formula
  - Offset 5: TTM YoY formula (cyan fill)
  - Offset 6: TTM QoQ formula
  - Offset 7: Revenue (bold)
  - Offset 8: Revenue YoY formula (green fill)
  - Offset 9: Revenue TTM formula
  - Offset 10: Revenue TTM YoY (green fill)
  - Offset 11: Revenue TTM QoQ
  - Offset 12: Profit Margin TTM (gold fill)

**Fonts**: `微软雅黑` 10pt. Bold for ticker, price, name, profit, revenue data cells. Red for quarter labels. Theme color 1 for base text.

**Header row**: Bold bottom border (`medium` style). Row height 35.25. Data rows: 16.5.

### Manual Edit Dialog

Uses `ttk.Treeview` with inline editing (double-click to edit cells). Canvas/Text scroll approaches failed on macOS — Treeview provides native scroll on both platforms. Tab navigates between cells.

### .env Loading

`data_fetcher.py` loads `.env` at module level without external dependencies (manual line parser). `os.environ.setdefault()` so real env vars take priority.

## Key Patterns & Decisions

1. **All formulas are Excel formulas** (not precomputed values). YoY, TTM, QoQ, margins are all `=cell/cell-1` style. Only raw profit and revenue values are written as numbers.

2. **Merge preserves history**: When refreshing, new quarters overwrite matching `header_label`s; old quarters not in new data are kept. Pre-2017 data is filtered out.

3. **Fresh workbook on every save**: `_save_all_to_excel()` creates a new Workbook each time (no incremental updates). Ensures no stale data.

4. **Treeview order = Excel order**: `_save_all_to_excel()` iterates `self.tree.get_children()`, not `self._stock_data.keys()`. This preserves user reordering.

5. **Cross-platform**: `_open_excel()` uses `open` (macOS), `os.startfile` (Windows), `xdg-open` (Linux). Launchers provided for both macOS and Windows.

6. **Foreign stocks (ADRs)**: SEC EDGAR → no us-gaap facts → Alpha Vantage (if API key set) → yfinance. Currency conversion via `_get_fx_rate()` using yfinance forex pairs.

## Dependencies

- `yfinance` — stock info + fallback quarterly data
- `openpyxl` — Excel read/write
- Python 3.x standard library (tkinter, json, urllib, threading, calendar, datetime)

## Known Quirks

- SEC EDGAR XBRL frame assignment varies by company. Some use `NetIncomeLoss`, others `ProfitLoss` (AVGO). Revenue tags also vary. The multi-tag merge pattern handles this.
- NVDA's fiscal year ends in January — `_date_to_quarter_label()` maps Jan → previous year's Q4.
- Alpha Vantage free tier: 25 requests/day. Sufficient for batch refresh of ~12 stocks.
- yfinance only provides ~6 quarters for foreign stocks (TSM, BABA).
- Excel defined names can't start with numbers or underscore (hidden). Use `Nav` prefix.

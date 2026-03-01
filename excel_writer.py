"""Excel read/write module for US stock financial reports using openpyxl."""

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

QUARTER_SECTION_WIDTH = 13
QUARTER_START_COL = 8  # Column H (1-based)

# Snapshot area headers (columns A-G)
SNAPSHOT_HEADERS = [
    ("代码", "@", True),
    (None, "0.00", True),           # B header set dynamically with date
    ("Share", '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)', False),
    (" Market\nCap", '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)', False),
    ("P/E\nNow", "0.00_);[Red]\\(0.00\\)", False),
    ("市销率\nTTM", "0.00_);[Red]\\(0.00\\)", False),
    ("市盈率\n上季", "0.00", False),
]

# Per-quarter section column definitions:
# (header_text, number_format, bold, fill_key)
# fill_key: None, "cyan", "green", "gold"
QUARTER_COL_DEFS = [
    ("名称",        "@",                            True,  None),
    (None,          "@",                            False, None),    # label set dynamically
    ("利润",        "#,##0_);[Red]\\(#,##0\\)",     True,  None),
    ("同比\nRatio", "0.00%",                        False, "cyan"),
    ("利润\nTTM",   "#,##0_);[Red]\\(#,##0\\)",     False, None),
    ("同比\nRatio", "0.00%",                        False, "cyan"),
    ("环比\nRatio", "0.00%",                        False, None),
    ("营业收入\n",  "#,##0_);[Red]\\(#,##0\\)",     True,  None),
    ("同比\nRatio", "0.00%",                        False, "green"),
    ("营收\nTTM",   "#,##0_);[Red]\\(#,##0\\)",     False, None),
    ("营收同比",    "0.00%",                        False, "green"),
    ("营收环比",    "0.00%",                        False, None),
    ("利润率\nTTM", "0.00%",                        False, "gold"),
]

SNAPSHOT_WIDTHS = [7.125, 9.375, 8.375, 11.0, 8.0, 8.0, 8.0]
QUARTER_WIDTHS = [7.0, 9.375, 8.625, 10.125, 9.75, 10.0, 9.75,
                  10.125, 9.375, 9.375, 8.625, 8.625, 8.625]

# Theme-based fills (openpyxl supports theme colors via ColorChoice)
def _make_theme_fill(theme, tint):
    from openpyxl.styles.colors import Color
    return PatternFill(fill_type="solid", fgColor=Color(theme=theme, tint=tint))

FILL_CYAN = _make_theme_fill(8, 0.7999816888943144)
FILL_GREEN = _make_theme_fill(9, 0.7999816888943144)
FILL_GOLD = _make_theme_fill(6, 0.7999816888943144)

FILL_LOOKUP = {
    "cyan": FILL_CYAN,
    "green": FILL_GREEN,
    "gold": FILL_GOLD,
}

RED_FONT = Font(color="FFFF0000")

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _col_letter(col_num):
    """Convert 1-based column number to Excel column letter(s)."""
    return get_column_letter(col_num)


def _quarter_base_col(quarter_index):
    """Return the 1-based column number for the start of quarter section `quarter_index` (0-based)."""
    return QUARTER_START_COL + quarter_index * QUARTER_SECTION_WIDTH


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def load_or_create(filepath):
    """Load existing workbook or create a new one with Sheet1.

    Returns (workbook, worksheet).
    """
    import os
    if os.path.exists(filepath):
        wb = load_workbook(filepath, data_only=False)
        ws = wb.active
        return wb, ws

    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    return wb, ws


def write_headers(ws, num_quarters, date_str=None):
    """Write the full header row (row 1) for snapshot + quarter sections.

    Args:
        ws: worksheet
        num_quarters: number of quarter sections to write
        date_str: YYMMDD string for the Close column header (e.g. "260210")
    """
    # --- Snapshot area (A-G) ---
    for i, (text, fmt, bold) in enumerate(SNAPSHOT_HEADERS):
        col = i + 1
        cell = ws.cell(row=1, column=col)
        if i == 1:
            # B column header includes date
            cell.value = f"Close\n{date_str}" if date_str else "Close"
        else:
            cell.value = text
        cell.number_format = fmt
        if bold:
            cell.font = Font(bold=True)
        cell.alignment = Alignment(wrap_text=True)

    # Set snapshot column widths
    for i, w in enumerate(SNAPSHOT_WIDTHS):
        ws.column_dimensions[_col_letter(i + 1)].width = w

    # --- Quarter sections ---
    for qi in range(num_quarters):
        base = _quarter_base_col(qi)
        for offset, (text, fmt, bold, fill_key) in enumerate(QUARTER_COL_DEFS):
            col = base + offset
            cell = ws.cell(row=1, column=col)
            if offset == 1:
                # Quarter label placeholder; set by write_stock_row per-row,
                # but for header we leave it as a placeholder or set later.
                cell.value = text  # will be None; caller sets via quarter data
            else:
                cell.value = text
            cell.number_format = fmt
            if bold:
                cell.font = Font(bold=True)
            if offset == 1:
                cell.font = RED_FONT
            cell.alignment = Alignment(wrap_text=True)
            if fill_key and fill_key in FILL_LOOKUP:
                cell.fill = FILL_LOOKUP[fill_key]

        # Set quarter column widths
        for offset, w in enumerate(QUARTER_WIDTHS):
            ws.column_dimensions[_col_letter(base + offset)].width = w


def set_quarter_header_labels(ws, quarter_labels):
    """Set the quarter label text in the header row for each quarter section.

    Args:
        quarter_labels: list of label strings, newest first (e.g. ["2025Q4", "2025Q3", ...])
    """
    for qi, label in enumerate(quarter_labels):
        col = _quarter_base_col(qi) + 1  # offset 1 = label column
        cell = ws.cell(row=1, column=col)
        cell.value = label
        cell.number_format = "@"
        cell.font = RED_FONT


def read_existing_stocks(ws):
    """Scan column A from row 2 downward. Return {ticker: row_number}.

    Skips rows where column A is the header text '代码'.
    """
    stocks = {}
    for row in range(2, ws.max_row + 1):
        val = ws.cell(row=row, column=1).value
        if val is None:
            continue
        val_str = str(val).strip()
        if val_str == "代码":
            continue
        if val_str:
            stocks[val_str] = row
    return stocks


def get_next_empty_row(ws):
    """Return the next empty row after all data."""
    for row in range(2, ws.max_row + 2):
        if ws.cell(row=row, column=1).value is None:
            return row
    return ws.max_row + 1


def write_stock_row(ws, row, ticker, price, shares, quarter_metrics, date_str):
    """Write a complete stock data row.

    Args:
        ws: worksheet
        row: row number (1-based)
        ticker: stock symbol string
        price: current price (float)
        shares: shares outstanding in millions (float)
        quarter_metrics: list of dicts from calculator.build_quarter_metrics, newest first
        date_str: YYMMDD string for the Close column header
    """
    num_quarters = len(quarter_metrics)

    # --- Snapshot area (A-G) ---
    # A: ticker
    cell_a = ws.cell(row=row, column=1, value=ticker)
    cell_a.number_format = "@"

    # B: price
    cell_b = ws.cell(row=row, column=2, value=price)
    cell_b.number_format = "0.00"

    # C: shares
    cell_c = ws.cell(row=row, column=3, value=shares)
    cell_c.number_format = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)'

    # D: Market Cap = B*C
    cell_d = ws.cell(row=row, column=4)
    cell_d.value = f"=B{row}*C{row}"
    cell_d.number_format = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)'

    # E: P/E Now = D / first quarter's TTM profit column
    # First quarter section TTM profit is at offset 4 from base col 8 = col 12 (L)
    ttm_profit_col_1 = _col_letter(_quarter_base_col(0) + 4)
    cell_e = ws.cell(row=row, column=5)
    cell_e.value = f"=D{row}/{ttm_profit_col_1}{row}"
    cell_e.number_format = "0.00_);[Red]\\(0.00\\)"

    # F: 市销率 TTM = D / first quarter's TTM revenue column
    # First quarter section TTM revenue is at offset 9 from base col 8 = col 17 (Q)
    ttm_rev_col_1 = _col_letter(_quarter_base_col(0) + 9)
    cell_f = ws.cell(row=row, column=6)
    cell_f.value = f"=D{row}/{ttm_rev_col_1}{row}"
    cell_f.number_format = "0.00_);[Red]\\(0.00\\)"

    # G: 市盈率 上季 = D / second quarter's TTM profit column
    if num_quarters >= 2:
        ttm_profit_col_2 = _col_letter(_quarter_base_col(1) + 4)
        cell_g = ws.cell(row=row, column=7)
        cell_g.value = f"=D{row}/{ttm_profit_col_2}{row}"
        cell_g.number_format = "0.00"

    # --- Quarter sections ---
    for qi, qm in enumerate(quarter_metrics):
        base = _quarter_base_col(qi)

        # Offset 0: name (ticker)
        c = ws.cell(row=row, column=base, value=qm["name"])
        c.number_format = "@"

        # Offset 1: quarter label
        c = ws.cell(row=row, column=base + 1, value=qm["quarter_label"])
        c.number_format = "@"

        # Offset 2: profit (raw value, rounded to integer)
        profit_val = qm["profit"]
        c = ws.cell(row=row, column=base + 2,
                    value=round(profit_val) if profit_val is not None else None)
        c.number_format = '#,##0_);[Red]\\(#,##0\\)'

        # Offset 3: profit YoY FORMULA
        profit_col = _col_letter(base + 2)
        if qi + 4 < num_quarters:
            profit_col_4q = _col_letter(_quarter_base_col(qi + 4) + 2)
            c = ws.cell(row=row, column=base + 3)
            c.value = f"={profit_col}{row}/{profit_col_4q}{row}-1"
        else:
            c = ws.cell(row=row, column=base + 3)
        c.number_format = "0.00%"
        c.fill = FILL_CYAN

        # Offset 4: TTM profit FORMULA
        if qi + 3 < num_quarters:
            cols = [_col_letter(_quarter_base_col(qi + j) + 2) for j in range(4)]
            c = ws.cell(row=row, column=base + 4)
            c.value = f"={cols[0]}{row}+{cols[1]}{row}+{cols[2]}{row}+{cols[3]}{row}"
        else:
            c = ws.cell(row=row, column=base + 4)
        c.number_format = '#,##0_);[Red]\\(#,##0\\)'

        # Offset 5: TTM profit YoY FORMULA
        ttm_col = _col_letter(base + 4)
        if qi + 7 < num_quarters:
            ttm_col_4q = _col_letter(_quarter_base_col(qi + 4) + 4)
            c = ws.cell(row=row, column=base + 5)
            c.value = f"={ttm_col}{row}/{ttm_col_4q}{row}-1"
        else:
            c = ws.cell(row=row, column=base + 5)
        c.number_format = "0.00%"
        c.fill = FILL_CYAN

        # Offset 6: TTM profit QoQ FORMULA
        if qi + 4 < num_quarters:
            prev_ttm_col = _col_letter(_quarter_base_col(qi + 1) + 4)
            c = ws.cell(row=row, column=base + 6)
            c.value = f"={ttm_col}{row}/{prev_ttm_col}{row}-1"
        else:
            c = ws.cell(row=row, column=base + 6)
        c.number_format = "0.00%"

        # Offset 7: revenue (raw value, rounded to integer)
        rev_val = qm["revenue"]
        c = ws.cell(row=row, column=base + 7,
                    value=round(rev_val) if rev_val is not None else None)
        c.number_format = '#,##0_);[Red]\\(#,##0\\)'

        # Offset 8: revenue YoY FORMULA
        rev_col = _col_letter(base + 7)
        if qi + 4 < num_quarters:
            rev_col_4q = _col_letter(_quarter_base_col(qi + 4) + 7)
            c = ws.cell(row=row, column=base + 8)
            c.value = f"={rev_col}{row}/{rev_col_4q}{row}-1"
        else:
            c = ws.cell(row=row, column=base + 8)
        c.number_format = "0.00%"
        c.fill = FILL_GREEN

        # Offset 9: TTM revenue FORMULA
        if qi + 3 < num_quarters:
            rev_cols = [_col_letter(_quarter_base_col(qi + j) + 7) for j in range(4)]
            c = ws.cell(row=row, column=base + 9)
            c.value = f"={rev_cols[0]}{row}+{rev_cols[1]}{row}+{rev_cols[2]}{row}+{rev_cols[3]}{row}"
        else:
            c = ws.cell(row=row, column=base + 9)
        c.number_format = '#,##0_);[Red]\\(#,##0\\)'

        # Offset 10: TTM revenue YoY FORMULA
        ttm_rev_col = _col_letter(base + 9)
        if qi + 7 < num_quarters:
            ttm_rev_col_4q = _col_letter(_quarter_base_col(qi + 4) + 9)
            c = ws.cell(row=row, column=base + 10)
            c.value = f"={ttm_rev_col}{row}/{ttm_rev_col_4q}{row}-1"
        else:
            c = ws.cell(row=row, column=base + 10)
        c.number_format = "0.00%"
        c.fill = FILL_GREEN

        # Offset 11: TTM revenue QoQ FORMULA
        if qi + 4 < num_quarters:
            prev_ttm_rev_col = _col_letter(_quarter_base_col(qi + 1) + 9)
            c = ws.cell(row=row, column=base + 11)
            c.value = f"={ttm_rev_col}{row}/{prev_ttm_rev_col}{row}-1"
        else:
            c = ws.cell(row=row, column=base + 11)
        c.number_format = "0.00%"

        # Offset 12: profit margin TTM FORMULA
        ttm_profit_here = _col_letter(base + 4)
        ttm_rev_here = _col_letter(base + 9)
        if qi + 3 < num_quarters:
            c = ws.cell(row=row, column=base + 12)
            c.value = f"={ttm_profit_here}{row}/{ttm_rev_here}{row}"
        else:
            c = ws.cell(row=row, column=base + 12)
        c.number_format = "0.00%"
        c.fill = FILL_GOLD


def delete_stock_row(ws, row):
    """Delete the given row and shift remaining rows up."""
    ws.delete_rows(row, 1)


def save_workbook(wb, filepath):
    """Save the workbook to the given filepath."""
    wb.save(filepath)

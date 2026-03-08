"""Excel read/write module for US stock financial reports using openpyxl."""

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Border, Font, PatternFill, Alignment, Side
from openpyxl.styles.colors import Color
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

QUARTER_SECTION_WIDTH = 13
QUARTER_START_COL = 8  # Column H (1-based)

# Base font matching reference file: 微软雅黑, 10pt, theme=1 (dark text)
_THEME_COLOR = Color(theme=1)
_BASE_FONT = Font(name="微软雅黑", size=10, color=_THEME_COLOR)
_BOLD_FONT = Font(name="微软雅黑", size=10, bold=True, color=_THEME_COLOR)
_RED_FONT = Font(name="微软雅黑", size=10, color="FFFF0000")
# Quarter data font: same face/size but no explicit theme color (uses default black)
_QDATA_FONT = Font(name="微软雅黑", size=10)
_QDATA_BOLD_FONT = Font(name="微软雅黑", size=10, bold=True)

# Bold bottom border for header row separation
_HEADER_BOTTOM_BORDER = Border(bottom=Side(style="medium"))

# Row heights matching reference file
_HEADER_ROW_HEIGHT = 35.25
_DATA_ROW_HEIGHT = 16.5

# Snapshot area headers (columns A-G)
# (header_text, number_format, bold, header_h_align, wrap_text)
SNAPSHOT_HEADERS = [
    ("代码",       "@",                                                     True,  None,     False),
    (None,         "0.00",                                                  True,  "right",  True),
    ("Share",      '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',          False, "right",  False),
    (" Market\nCap", '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',       False, "center", True),
    ("P/E\nNow",   "0.00_);[Red]\\(0.00\\)",                               False, "center", True),
    ("市销率\nTTM", "0.00_);[Red]\\(0.00\\)",                              False, "center", True),
    ("市盈率\n上季", "0.00",                                                False, "right",  True),
]

# Per-quarter section column definitions:
# (header_text, number_format, bold, fill_key, header_h_align, wrap_text)
QUARTER_COL_DEFS = [
    ("名称",        "@",                            True,  None,    None,     False),
    (None,          "@",                            False, None,    None,     True),
    ("利润",        "#,##0_);[Red]\\(#,##0\\)",     True,  None,    "center", True),
    ("同比\nRatio", "0.00%",                        False, "cyan",  "center", True),
    ("利润\nTTM",   "#,##0_);[Red]\\(#,##0\\)",     False, None,    "center", True),
    ("同比\nRatio", "0.00%",                        False, "cyan",  "center", True),
    ("环比\nRatio", "0.00%",                        False, None,    "center", True),
    ("营业收入\n",  "#,##0_);[Red]\\(#,##0\\)",     True,  None,    "center", True),
    ("同比\nRatio", "0.00%",                        False, "green", "center", True),
    ("营收\nTTM",   "#,##0_);[Red]\\(#,##0\\)",     False, None,    "center", True),
    ("营收同比",    "0.00%",                        False, "green", "center", True),
    ("营收环比",    "0.00%",                        False, None,    "center", True),
    ("利润率\nTTM", "0.00%",                        False, "gold",  "center", True),
]

SNAPSHOT_WIDTHS = [7.125, 9.375, 8.375, 11.0, 8.0, 8.0, 7.875]
QUARTER_WIDTHS = [7.0, 9.375, 8.625, 10.125, 9.75, 10.0, 9.75,
                  10.125, 9.375, 9.375, 8.625, 8.625, 8.625]

# Theme-based fills
def _make_theme_fill(theme, tint):
    return PatternFill(fill_type="solid", fgColor=Color(theme=theme, tint=tint))

FILL_CYAN = _make_theme_fill(8, 0.7999816888943144)
FILL_GREEN = _make_theme_fill(9, 0.7999816888943144)
FILL_GOLD = _make_theme_fill(6, 0.7999816888943144)

FILL_LOOKUP = {
    "cyan": FILL_CYAN,
    "green": FILL_GREEN,
    "gold": FILL_GOLD,
}

# Offsets within a quarter section whose data cells should be bold
_BOLD_OFFSETS = frozenset(
    i for i, (_, _, bold, *_rest) in enumerate(QUARTER_COL_DEFS) if bold
)

# Snapshot data cell alignment: B-G are right-aligned, A is left (default)
_SNAP_DATA_ALIGNS = [None, "right", "right", "right", "right", "right", "right"]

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
    # Set header row height
    ws.row_dimensions[1].height = _HEADER_ROW_HEIGHT

    # --- Snapshot area (A-G) ---
    for i, (text, fmt, bold, h_align, wrap) in enumerate(SNAPSHOT_HEADERS):
        col = i + 1
        cell = ws.cell(row=1, column=col)
        if i == 1:
            cell.value = f"Close\n{date_str}" if date_str else "Close"
        else:
            cell.value = text
        cell.number_format = fmt
        cell.font = _BOLD_FONT if bold else _BASE_FONT
        cell.alignment = Alignment(horizontal=h_align, vertical="center",
                                   wrap_text=wrap or None)

    # Set snapshot column widths
    for i, w in enumerate(SNAPSHOT_WIDTHS):
        ws.column_dimensions[_col_letter(i + 1)].width = w

    # --- Quarter sections ---
    for qi in range(num_quarters):
        base = _quarter_base_col(qi)
        for offset, (text, fmt, bold, fill_key, h_align, wrap) in enumerate(QUARTER_COL_DEFS):
            col = base + offset
            cell = ws.cell(row=1, column=col)
            if offset == 1:
                cell.value = text  # placeholder; set later via set_quarter_header_labels
            else:
                cell.value = text
            cell.number_format = fmt
            if offset == 1:
                cell.font = _RED_FONT
            elif bold:
                cell.font = _BOLD_FONT
            else:
                cell.font = _BASE_FONT
            cell.alignment = Alignment(horizontal=h_align, vertical="center",
                                       wrap_text=wrap or None)
            if fill_key and fill_key in FILL_LOOKUP:
                cell.fill = FILL_LOOKUP[fill_key]

        # Set quarter column widths
        for offset, w in enumerate(QUARTER_WIDTHS):
            ws.column_dimensions[_col_letter(base + offset)].width = w

    # Apply bold bottom border to entire header row
    last_col = QUARTER_START_COL + num_quarters * QUARTER_SECTION_WIDTH - 1
    for col in range(1, last_col + 1):
        cell = ws.cell(row=1, column=col)
        cell.border = _HEADER_BOTTOM_BORDER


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
        cell.font = _RED_FONT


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


def read_row_order(ws):
    """Scan rows from row 2 downward. Return ordered list of entries.

    Each entry is ("stock", ticker, row_number).
    A stock entry with a medium bottom border means a divider follows it;
    in that case an extra ("divider", None, row_number) entry is appended.
    """
    entries = []
    for row in range(2, ws.max_row + 1):
        val = ws.cell(row=row, column=1).value
        if val is None:
            continue
        val_str = str(val).strip()
        if val_str == "" or val_str == "代码":
            continue
        entries.append(("stock", val_str, row))
        if row_has_divider_border(ws, row):
            entries.append(("divider", None, row))
    return entries


def _is_quarter_label(val):
    """Check if a cell value looks like a quarter label (MMDDQX format)."""
    if not val or not isinstance(val, str):
        return False
    v = val.strip()
    return (len(v) == 6 and v[4] == "Q" and v[:4].isdigit() and v[5].isdigit())


def _find_quarter_sections(ws, row):
    """Scan a data row to find all quarter section positions.

    Returns list of (label_col, section_width, label_str) sorted by column.
    Handles both 13-col and 11-col section layouts from the reference file.
    """
    sections = []
    for col in range(QUARTER_START_COL, ws.max_column + 1):
        val = ws.cell(row=row, column=col).value
        if _is_quarter_label(val):
            sections.append((col, val.strip()))

    # Compute section widths from gaps between consecutive label columns
    result = []
    for i, (col, label) in enumerate(sections):
        if i + 1 < len(sections):
            # Gap between labels = section width (labels are at same offset)
            width = sections[i + 1][0] - col
        else:
            # Last section: check header at offset +2 from label
            # 13-col has '同比\nRatio' there; 11-col has '利润\nTTM'
            check_val = ws.cell(row=1, column=col + 2).value
            width = 13 if check_val and "同比" in str(check_val) else 11
        result.append((col - 1, width, label))  # (base_col, width, label)

    return result


def read_stock_row(ws, row):
    """Read a stock's full data from an existing row.

    Handles both 13-col and 11-col quarter section layouts.
    Returns dict with:
        ticker, price, shares, name,
        quarters: list of dicts (newest first) with quarter_label, profit, revenue
    """
    ticker = ws.cell(row=row, column=1).value
    price = ws.cell(row=row, column=2).value
    shares = ws.cell(row=row, column=3).value
    name = ws.cell(row=row, column=QUARTER_START_COL).value or ticker

    sections = _find_quarter_sections(ws, row)
    quarters = []

    for base_col, width, label in sections:
        # Profit is always at offset 2 from base (col after label)
        profit = ws.cell(row=row, column=base_col + 2).value
        # Revenue offset depends on section width:
        #   13-col: revenue at offset 7
        #   11-col: revenue at offset 6
        rev_offset = 7 if width == 13 else 6
        revenue = ws.cell(row=row, column=base_col + rev_offset).value

        # Skip formula strings
        if isinstance(profit, str):
            profit = None
        if isinstance(revenue, str):
            revenue = None

        # Read header label (e.g. "2025Q4") for unique identification
        header_label = ws.cell(row=1, column=base_col + 1).value
        if header_label:
            header_label = str(header_label).strip()

        quarters.append({
            "name": name,
            "quarter_label": label,
            "header_label": header_label,  # unique key like "2025Q4"
            "profit": profit,
            "revenue": revenue,
        })

    return {
        "ticker": ticker,
        "price": price,
        "shares": shares,
        "name": name,
        "quarters": quarters,
    }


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

    # Set data row height
    ws.row_dimensions[row].height = _DATA_ROW_HEIGHT

    # --- Snapshot area (A-G) ---
    # A: ticker
    cell_a = ws.cell(row=row, column=1, value=ticker)
    cell_a.number_format = "@"
    cell_a.font = _BOLD_FONT
    cell_a.alignment = Alignment(vertical="center")

    # B: price
    cell_b = ws.cell(row=row, column=2, value=price)
    cell_b.number_format = "0.00"
    cell_b.font = _BOLD_FONT
    cell_b.alignment = Alignment(horizontal="right", vertical="center")

    # C: shares (rounded to integer)
    cell_c = ws.cell(row=row, column=3, value=round(shares) if shares else shares)
    cell_c.number_format = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)'
    cell_c.font = _BASE_FONT
    cell_c.alignment = Alignment(horizontal="right", vertical="center")

    # D: Market Cap = B*C
    cell_d = ws.cell(row=row, column=4)
    cell_d.value = f"=B{row}*C{row}"
    cell_d.number_format = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)'
    cell_d.font = _BASE_FONT
    cell_d.alignment = Alignment(horizontal="right", vertical="center")

    # E: P/E Now = D / first quarter's TTM profit column
    # First quarter section TTM profit is at offset 4 from base col 8 = col 12 (L)
    ttm_profit_col_1 = _col_letter(_quarter_base_col(0) + 4)
    cell_e = ws.cell(row=row, column=5)
    cell_e.value = f"=D{row}/{ttm_profit_col_1}{row}"
    cell_e.number_format = "0.00_);[Red]\\(0.00\\)"
    cell_e.font = _BASE_FONT
    cell_e.alignment = Alignment(horizontal="right", vertical="center")

    # F: 市销率 TTM = D / first quarter's TTM revenue column
    # First quarter section TTM revenue is at offset 9 from base col 8 = col 17 (Q)
    ttm_rev_col_1 = _col_letter(_quarter_base_col(0) + 9)
    cell_f = ws.cell(row=row, column=6)
    cell_f.value = f"=D{row}/{ttm_rev_col_1}{row}"
    cell_f.number_format = "0.00_);[Red]\\(0.00\\)"
    cell_f.font = _BASE_FONT
    cell_f.alignment = Alignment(horizontal="right", vertical="center")

    # G: 市盈率 上季 = D / second quarter's TTM profit column
    if num_quarters >= 2:
        ttm_profit_col_2 = _col_letter(_quarter_base_col(1) + 4)
        cell_g = ws.cell(row=row, column=7)
        cell_g.value = f"=D{row}/{ttm_profit_col_2}{row}"
        cell_g.number_format = "0.00"
        cell_g.font = _BASE_FONT
        cell_g.alignment = Alignment(horizontal="right", vertical="center")

    # Vertical-center alignment for all quarter data cells
    _qdata_align = Alignment(vertical="center")

    # --- Quarter sections ---
    for qi, qm in enumerate(quarter_metrics):
        base = _quarter_base_col(qi)

        # Offset 0: name (ticker)
        c = ws.cell(row=row, column=base, value=qm["name"])
        c.number_format = "@"
        c.font = _QDATA_BOLD_FONT
        c.alignment = _qdata_align

        # Offset 1: quarter label — keep MMDD date but use Q from header_label
        qlabel = qm["quarter_label"]
        hlabel = qm.get("header_label", "")
        if hlabel and "Q" in hlabel and "Q" in qlabel:
            qlabel = qlabel[:5] + hlabel[hlabel.index("Q") + 1:]
        c = ws.cell(row=row, column=base + 1, value=qlabel)
        c.number_format = "@"
        c.font = _QDATA_FONT
        c.alignment = _qdata_align

        # Offset 2: profit (raw value, rounded to integer)
        profit_val = qm["profit"]
        c = ws.cell(row=row, column=base + 2,
                    value=round(profit_val) if profit_val is not None else None)
        c.number_format = '#,##0_);[Red]\\(#,##0\\)'
        c.font = _QDATA_BOLD_FONT
        c.alignment = _qdata_align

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
        c.font = _QDATA_FONT
        c.alignment = _qdata_align

        # Offset 4: TTM profit FORMULA
        if qi + 3 < num_quarters:
            cols = [_col_letter(_quarter_base_col(qi + j) + 2) for j in range(4)]
            c = ws.cell(row=row, column=base + 4)
            c.value = f"={cols[0]}{row}+{cols[1]}{row}+{cols[2]}{row}+{cols[3]}{row}"
        else:
            c = ws.cell(row=row, column=base + 4)
        c.number_format = '#,##0_);[Red]\\(#,##0\\)'
        c.font = _QDATA_FONT
        c.alignment = _qdata_align

        # Offset 5: TTM profit YoY FORMULA
        ttm_col = _col_letter(base + 4)
        if qi + 4 < num_quarters:
            ttm_col_4q = _col_letter(_quarter_base_col(qi + 4) + 4)
            c = ws.cell(row=row, column=base + 5)
            c.value = f"={ttm_col}{row}/{ttm_col_4q}{row}-1"
        else:
            c = ws.cell(row=row, column=base + 5)
        c.number_format = "0.00%"
        c.fill = FILL_CYAN
        c.font = _QDATA_FONT
        c.alignment = _qdata_align

        # Offset 6: TTM profit QoQ FORMULA
        if qi + 1 < num_quarters:
            prev_ttm_col = _col_letter(_quarter_base_col(qi + 1) + 4)
            c = ws.cell(row=row, column=base + 6)
            c.value = f"={ttm_col}{row}/{prev_ttm_col}{row}-1"
        else:
            c = ws.cell(row=row, column=base + 6)
        c.number_format = "0.00%"
        c.font = _QDATA_FONT
        c.alignment = _qdata_align

        # Offset 7: revenue (raw value, rounded to integer)
        rev_val = qm["revenue"]
        c = ws.cell(row=row, column=base + 7,
                    value=round(rev_val) if rev_val is not None else None)
        c.number_format = '#,##0_);[Red]\\(#,##0\\)'
        c.font = _QDATA_BOLD_FONT
        c.alignment = _qdata_align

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
        c.font = _QDATA_FONT
        c.alignment = _qdata_align

        # Offset 9: TTM revenue FORMULA
        if qi + 3 < num_quarters:
            rev_cols = [_col_letter(_quarter_base_col(qi + j) + 7) for j in range(4)]
            c = ws.cell(row=row, column=base + 9)
            c.value = f"={rev_cols[0]}{row}+{rev_cols[1]}{row}+{rev_cols[2]}{row}+{rev_cols[3]}{row}"
        else:
            c = ws.cell(row=row, column=base + 9)
        c.number_format = '#,##0_);[Red]\\(#,##0\\)'
        c.font = _QDATA_FONT
        c.alignment = _qdata_align

        # Offset 10: TTM revenue YoY FORMULA
        ttm_rev_col = _col_letter(base + 9)
        if qi + 4 < num_quarters:
            ttm_rev_col_4q = _col_letter(_quarter_base_col(qi + 4) + 9)
            c = ws.cell(row=row, column=base + 10)
            c.value = f"={ttm_rev_col}{row}/{ttm_rev_col_4q}{row}-1"
        else:
            c = ws.cell(row=row, column=base + 10)
        c.number_format = "0.00%"
        c.fill = FILL_GREEN
        c.font = _QDATA_FONT
        c.alignment = _qdata_align

        # Offset 11: TTM revenue QoQ FORMULA
        if qi + 1 < num_quarters:
            prev_ttm_rev_col = _col_letter(_quarter_base_col(qi + 1) + 9)
            c = ws.cell(row=row, column=base + 11)
            c.value = f"={ttm_rev_col}{row}/{prev_ttm_rev_col}{row}-1"
        else:
            c = ws.cell(row=row, column=base + 11)
        c.number_format = "0.00%"
        c.font = _QDATA_FONT
        c.alignment = _qdata_align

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
        c.font = _QDATA_FONT
        c.alignment = _qdata_align


def apply_divider_border(ws, row, num_quarters):
    """Apply a bold bottom border to an existing stock row (acts as divider)."""
    last_col = QUARTER_START_COL + num_quarters * QUARTER_SECTION_WIDTH - 1
    for col in range(1, max(last_col + 1, 8)):
        cell = ws.cell(row=row, column=col)
        # Merge existing border with the new bottom border
        old = cell.border
        cell.border = Border(
            left=old.left, right=old.right, top=old.top,
            bottom=Side(style="medium"),
        )


def row_has_divider_border(ws, row):
    """Check if a data row has a medium bottom border (i.e. divider)."""
    border = ws.cell(row=row, column=1).border
    return border and border.bottom and border.bottom.style == "medium"


def delete_stock_row(ws, row):
    """Delete the given row and shift remaining rows up."""
    ws.delete_rows(row, 1)


def setup_view(ws, zoom=160):
    """Set sheet zoom level and freeze the header row + snapshot columns."""
    ws.sheet_view.zoomScale = zoom
    ws.freeze_panes = "H2"  # freeze row 1 and columns A-G


def add_quarter_nav(wb, ws, quarter_labels):
    """Add defined-name bookmarks for each quarter section for quick navigation.

    In Excel, these appear in the Name Box dropdown (left of the formula bar).
    Clicking a name jumps to that quarter's column.
    """
    sheet_title = ws.title
    seen = set()
    for qi, label in enumerate(quarter_labels):
        if not label or label in seen:
            continue
        seen.add(label)
        col = _quarter_base_col(qi)
        col_letter = get_column_letter(col)
        # Zero-padded index so alphabetical sort = newest first
        name = f"Nav{qi + 1:02d}_{label}"
        try:
            dn = DefinedName(name, attr_text=f"'{sheet_title}'!${col_letter}$1")
            wb.defined_names.add(dn)
        except Exception:
            pass  # skip invalid names


def save_workbook(wb, filepath):
    """Save the workbook to the given filepath."""
    wb.save(filepath)

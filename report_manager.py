"""美股财务报表管理器 — Tkinter GUI main entry point."""

import os
import subprocess
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from datetime import datetime

import data_fetcher
import calculator
import excel_writer

DEFAULT_EXCEL = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                             "美股财务报表.xlsx")

_COLORS = {
    "bg": "#f5f6fa",
    "header": "#2c3e50",
    "header_text": "#ffffff",
    "header_sub": "#94a3b8",
    "accent": "#3498db",
    "accent_hover": "#2980b9",
    "accent_pressed": "#2471a3",
    "danger": "#e74c3c",
    "danger_hover": "#c0392b",
    "danger_pressed": "#a93226",
    "tree_heading": "#34495e",
    "tree_stripe": "#f0f4f8",
    "tree_select": "#3498db",
    "status_bg": "#eef0f4",
    "status_fg": "#636e72",
    "secondary": "#dfe6e9",
    "secondary_hover": "#c8d1d6",
    "secondary_pressed": "#b2bec3",
    "entry_focus": "#3498db",
}

_FONTS = {
    "title": ("PingFang SC", 17, "bold"),
    "body": ("PingFang SC", 13),
    "heading": ("PingFang SC", 12, "bold"),
    "small": ("PingFang SC", 11),
}


class ManualInputDialog(tk.Toplevel):
    """Dialog for manually entering stock data when yfinance fails."""

    def __init__(self, parent, ticker):
        super().__init__(parent)
        self.title(f"手动输入 - {ticker}")
        self.ticker = ticker
        self.result = None
        self.transient(parent)
        self.grab_set()
        self.configure(bg=_COLORS["bg"])

        # --- Dark header bar ---
        header = ttk.Frame(self, style="Header.TFrame")
        header.pack(fill="x")
        header_inner = ttk.Frame(header, style="Header.TFrame", padding=(15, 10))
        header_inner.pack(fill="x")
        ttk.Label(header_inner, text=f"手动输入 — {ticker}",
                  style="Header.TLabel").pack(side="left")

        # --- Basic info ---
        info_frame = ttk.LabelFrame(self, text="基本信息", padding=15)
        info_frame.pack(fill="x", padx=15, pady=(10, 5))

        ttk.Label(info_frame, text="公司名称:").grid(row=0, column=0, sticky="e", padx=5, pady=3)
        self.name_var = tk.StringVar(value=ticker)
        ttk.Entry(info_frame, textvariable=self.name_var, width=30).grid(row=0, column=1, padx=5, pady=3)

        ttk.Label(info_frame, text="当前股价:").grid(row=1, column=0, sticky="e", padx=5, pady=3)
        self.price_var = tk.StringVar()
        ttk.Entry(info_frame, textvariable=self.price_var, width=30).grid(row=1, column=1, padx=5, pady=3)

        ttk.Label(info_frame, text="流通股数(百万):").grid(row=2, column=0, sticky="e", padx=5, pady=3)
        self.shares_var = tk.StringVar()
        ttk.Entry(info_frame, textvariable=self.shares_var, width=30).grid(row=2, column=1, padx=5, pady=3)

        # --- Quarterly data (Treeview — native scrolling on macOS & Windows) ---
        q_frame = ttk.LabelFrame(self, text="季度数据 (双击单元格编辑)", padding=10)
        q_frame.pack(fill="both", expand=True, padx=15, pady=5)

        q_cols = ("quarter", "income", "revenue")
        self.q_tree = ttk.Treeview(q_frame, columns=q_cols, show="headings",
                                   height=8, selectmode="browse")
        self.q_tree.heading("quarter", text="季度标签")
        self.q_tree.heading("income", text="净利润(百万)")
        self.q_tree.heading("revenue", text="营业收入(百万)")
        self.q_tree.column("quarter", width=120, anchor="center")
        self.q_tree.column("income", width=150, anchor="center")
        self.q_tree.column("revenue", width=150, anchor="center")

        q_scroll = ttk.Scrollbar(q_frame, orient="vertical", command=self.q_tree.yview)
        self.q_tree.configure(yscrollcommand=q_scroll.set)
        self.q_tree.pack(side="left", fill="both", expand=True)
        q_scroll.pack(side="right", fill="y")

        # Zebra stripes
        self.q_tree.tag_configure("stripe", background=_COLORS["tree_stripe"])

        now = datetime.now()
        for i in range(8):
            year = now.year - i // 4
            q_num = 4 - (i % 4)
            tags = ("stripe",) if i % 2 == 1 else ()
            self.q_tree.insert("", "end", values=(f"{year}Q{q_num}", "", ""),
                               tags=tags)

        # Double-click to edit a cell
        self._edit_widget = None
        self.q_tree.bind("<Double-1>", self._on_tree_double_click)

        # --- Buttons ---
        btn_frame = ttk.Frame(self, padding=(15, 12))
        btn_frame.pack(fill="x", side="bottom")
        ttk.Button(btn_frame, text="  确认  ", style="Accent.TButton",
                   command=self._on_confirm).pack(side="left", padx=20, ipady=4, expand=True)
        ttk.Button(btn_frame, text="  取消  ",
                   command=self._on_cancel).pack(side="right", padx=20, ipady=4, expand=True)

        # Size and center relative to parent (upper third)
        dw, dh = 500, 560
        px = parent.winfo_rootx() + (parent.winfo_width() - dw) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - dh) // 3
        self.geometry(f"{dw}x{dh}+{px}+{py}")
        self.wait_window()

    # -- Treeview inline editing -----------------------------------------------

    def _on_tree_double_click(self, event):
        """Place an Entry over the double-clicked Treeview cell."""
        # Commit any previous edit
        self._commit_edit()

        row_id = self.q_tree.identify_row(event.y)
        col_id = self.q_tree.identify_column(event.x)
        if not row_id or not col_id:
            return

        # col_id is "#1", "#2", "#3" → index 0, 1, 2
        col_index = int(col_id.replace("#", "")) - 1
        col_key = ("quarter", "income", "revenue")[col_index]

        # Get cell bounding box
        bbox = self.q_tree.bbox(row_id, col_key)
        if not bbox:
            return
        x, y, w, h = bbox

        current_val = self.q_tree.item(row_id, "values")[col_index]

        entry = ttk.Entry(self.q_tree, width=w // 8)
        entry.insert(0, current_val)
        entry.select_range(0, "end")
        entry.place(x=x, y=y, width=w, height=h)
        entry.focus_set()

        self._edit_widget = entry
        self._edit_row = row_id
        self._edit_col = col_index

        entry.bind("<Return>", lambda e: self._commit_edit())
        entry.bind("<Tab>", lambda e: self._tab_to_next(e))
        entry.bind("<Escape>", lambda e: self._cancel_edit())
        entry.bind("<FocusOut>", lambda e: self._commit_edit())

    def _commit_edit(self):
        """Save the Entry value back into the Treeview cell."""
        if self._edit_widget is None:
            return
        new_val = self._edit_widget.get()
        values = list(self.q_tree.item(self._edit_row, "values"))
        values[self._edit_col] = new_val
        self.q_tree.item(self._edit_row, values=values)
        self._edit_widget.destroy()
        self._edit_widget = None

    def _cancel_edit(self):
        """Discard edit without saving."""
        if self._edit_widget:
            self._edit_widget.destroy()
            self._edit_widget = None

    def _tab_to_next(self, event):
        """Move to the next cell on Tab."""
        self._commit_edit()
        row_id = self._edit_row if hasattr(self, "_edit_row") else None
        col_index = self._edit_col if hasattr(self, "_edit_col") else 0
        if row_id is None:
            return "break"

        # Advance column, wrap to next row
        col_index += 1
        if col_index > 2:
            col_index = 0
            next_row = self.q_tree.next(row_id)
            if next_row:
                row_id = next_row
            else:
                return "break"

        # Simulate double-click on next cell
        col_key = ("quarter", "income", "revenue")[col_index]
        bbox = self.q_tree.bbox(row_id, col_key)
        if not bbox:
            return "break"
        x, y, w, h = bbox

        current_val = self.q_tree.item(row_id, "values")[col_index]
        entry = ttk.Entry(self.q_tree, width=w // 8)
        entry.insert(0, current_val)
        entry.select_range(0, "end")
        entry.place(x=x, y=y, width=w, height=h)
        entry.focus_set()

        self._edit_widget = entry
        self._edit_row = row_id
        self._edit_col = col_index

        entry.bind("<Return>", lambda e: self._commit_edit())
        entry.bind("<Tab>", lambda e: self._tab_to_next(e))
        entry.bind("<Escape>", lambda e: self._cancel_edit())
        entry.bind("<FocusOut>", lambda e: self._commit_edit())
        return "break"

    # -- Confirm / Cancel ---------------------------------------------------

    def _on_confirm(self):
        self._commit_edit()  # save any in-progress edit
        try:
            name = self.name_var.get().strip() or self.ticker
            price = float(self.price_var.get()) if self.price_var.get().strip() else None
            shares = float(self.shares_var.get()) if self.shares_var.get().strip() else None

            quarters = []
            for iid in self.q_tree.get_children():
                vals = self.q_tree.item(iid, "values")
                label = str(vals[0]).strip()
                income_str = str(vals[1]).strip()
                rev_str = str(vals[2]).strip()
                if not label or (not income_str and not rev_str):
                    continue
                quarters.append({
                    "date": datetime.now(),
                    "net_income": float(income_str) * 1_000_000 if income_str else None,
                    "revenue": float(rev_str) * 1_000_000 if rev_str else None,
                    "quarter_label": label,
                })

            self.result = {
                "info": {"name": name, "price": price, "shares": shares},
                "quarters": quarters,
            }
            self.destroy()
        except ValueError:
            messagebox.showerror("输入错误", "请确保数值格式正确", parent=self)

    def _on_cancel(self):
        self.result = None
        self.destroy()


class StockReportApp:
    """Main application window."""

    def __init__(self, root):
        self.root = root
        self.root.title("美股财务报表管理器")

        # Window size and position
        w, h = 960, 680
        self.root.geometry(f"{w}x{h}")
        self.root.minsize(850, 580)
        # Center on screen (upper third for optical center)
        sx = self.root.winfo_screenwidth()
        sy = self.root.winfo_screenheight()
        x = (sx - w) // 2
        y = (sy - h) // 3
        self.root.geometry(f"{w}x{h}+{x}+{y}")

        self.root.configure(bg=_COLORS["bg"])
        self.excel_path = tk.StringVar(value=DEFAULT_EXCEL)
        self._stock_data = {}  # ticker -> {info, quarter_metrics}

        self._setup_theme()
        self._build_ui()
        self._load_from_excel()
        self._auto_refresh_if_stale()

    def _setup_theme(self):
        style = ttk.Style()
        style.theme_use("clam")

        # Window background
        style.configure(".", background=_COLORS["bg"], font=_FONTS["body"])

        # Header bar
        style.configure("Header.TFrame", background=_COLORS["header"])
        style.configure("Header.TLabel", background=_COLORS["header"],
                        foreground=_COLORS["header_text"], font=_FONTS["title"])
        style.configure("HeaderSub.TLabel", background=_COLORS["header"],
                        foreground=_COLORS["header_sub"], font=_FONTS["small"])

        # Accent button (blue — primary actions)
        style.configure("Accent.TButton", background=_COLORS["accent"],
                        foreground="#ffffff", font=_FONTS["body"], padding=(12, 4))
        style.map("Accent.TButton",
                  background=[("active", _COLORS["accent_hover"]),
                              ("pressed", _COLORS["accent_pressed"])])

        # Danger button (red — delete)
        style.configure("Danger.TButton", background=_COLORS["danger"],
                        foreground="#ffffff", font=_FONTS["body"], padding=(12, 4))
        style.map("Danger.TButton",
                  background=[("active", _COLORS["danger_hover"]),
                              ("pressed", _COLORS["danger_pressed"])])

        # Secondary button (gray — default)
        style.configure("TButton", background=_COLORS["secondary"],
                        font=_FONTS["body"], padding=(12, 4))
        style.map("TButton",
                  background=[("active", _COLORS["secondary_hover"]),
                              ("pressed", _COLORS["secondary_pressed"])])

        # Treeview
        style.configure("Treeview", rowheight=32, font=_FONTS["body"],
                        background="#ffffff", fieldbackground="#ffffff",
                        borderwidth=0)
        style.configure("Treeview.Heading", background=_COLORS["tree_heading"],
                        foreground="#ffffff", font=_FONTS["heading"],
                        padding=(8, 4))
        style.map("Treeview.Heading",
                  background=[("active", _COLORS["header"])])
        style.map("Treeview",
                  background=[("selected", _COLORS["tree_select"])],
                  foreground=[("selected", "#ffffff")])

        # Entry
        style.configure("TEntry", padding=4)
        style.map("TEntry",
                  bordercolor=[("focus", _COLORS["entry_focus"])])

        # Status bar
        style.configure("Status.TLabel", background=_COLORS["status_bg"],
                        foreground=_COLORS["status_fg"], font=_FONTS["small"],
                        padding=(8, 4))

        # LabelFrame
        style.configure("TLabelframe", background=_COLORS["bg"])
        style.configure("TLabelframe.Label", background=_COLORS["bg"],
                        font=_FONTS["heading"])

        # Separator
        style.configure("TSeparator", background="#d1d8e0")

    def _build_ui(self):
        # --- Dark header bar ---
        header = ttk.Frame(self.root, style="Header.TFrame")
        header.pack(fill="x")
        header_inner = ttk.Frame(header, style="Header.TFrame", padding=(20, 12))
        header_inner.pack(fill="x")
        ttk.Label(header_inner, text="美股财务报表管理器",
                  style="Header.TLabel").pack(side="left")
        ttk.Label(header_inner, text="Stock Financial Report Manager",
                  style="HeaderSub.TLabel").pack(side="left", padx=(12, 0))

        # --- Input area ---
        ttk.Separator(self.root, orient="horizontal").pack(fill="x")
        top = ttk.Frame(self.root, padding=(20, 12))
        top.pack(fill="x")

        ttk.Label(top, text="股票代码:").pack(side="left", padx=(0, 4))
        self.ticker_entry = ttk.Entry(top, width=10)
        self.ticker_entry.pack(side="left", padx=2)
        self.ticker_entry.bind("<Return>", lambda e: self._add_stock())
        ttk.Button(top, text="添加", style="Accent.TButton",
                   command=self._add_stock).pack(side="left", padx=(8, 0))

        ttk.Separator(top, orient="vertical").pack(side="left", fill="y",
                                                    padx=16, pady=2)

        ttk.Label(top, text="Excel路径:").pack(side="left", padx=(0, 4))
        path_entry = ttk.Entry(top, textvariable=self.excel_path, width=28)
        path_entry.pack(side="left", padx=2)
        ttk.Button(top, text="...", width=3,
                   command=self._browse_excel).pack(side="left")

        # --- Treeview ---
        ttk.Separator(self.root, orient="horizontal").pack(fill="x")
        tree_frame = ttk.Frame(self.root, padding=(20, 10))
        tree_frame.pack(fill="both", expand=True)

        columns = ("code", "name", "latest_q", "status", "source")
        self.tree = ttk.Treeview(tree_frame, columns=columns, show="headings",
                                 selectmode="browse")
        self.tree.heading("code", text="代码")
        self.tree.heading("name", text="名称")
        self.tree.heading("latest_q", text="最新季度")
        self.tree.heading("status", text="状态")
        self.tree.heading("source", text="来源")
        self.tree.column("code", width=90, anchor="center")
        self.tree.column("name", width=220)
        self.tree.column("latest_q", width=100, anchor="center")
        self.tree.column("status", width=110, anchor="center")
        self.tree.column("source", width=100, anchor="center")

        # Zebra stripes and divider styling
        self.tree.tag_configure("stripe", background=_COLORS["tree_stripe"])
        self.tree.tag_configure("divider", background="#d1d8e0")
        self._divider_count = 0

        # Click on "来源" column opens Yahoo Finance
        self.tree.bind("<ButtonRelease-1>", self._on_tree_click)

        scrollbar = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scrollbar.set)
        self.tree.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # --- Button bar ---
        ttk.Separator(self.root, orient="horizontal").pack(fill="x")
        btn_frame = ttk.Frame(self.root, padding=(20, 10))
        btn_frame.pack(fill="x")

        # Row 1: main actions (grid for precise column control)
        row1 = ttk.Frame(btn_frame)
        row1.pack(fill="x")
        row1.columnconfigure(4, weight=1)  # spacer column stretches

        ttk.Button(row1, text="刷新价格",
                   command=self._refresh_all).grid(row=0, column=0, padx=(0, 6))
        ttk.Button(row1, text="全量刷新",
                   command=lambda: self._refresh_all(full=True)).grid(row=0, column=1, padx=6)
        ttk.Button(row1, text="手动编辑",
                   command=self._manual_edit).grid(row=0, column=2, padx=6)
        ttk.Button(row1, text="删除", style="Danger.TButton",
                   command=self._delete_stock).grid(row=0, column=3, padx=6)
        # column 4 = empty spacer
        ttk.Button(row1, text="查看报表",
                   command=self._open_excel).grid(row=0, column=5, padx=(0, 6), sticky="e")
        ttk.Button(row1, text="导出Excel", style="Accent.TButton",
                   command=self._export_excel).grid(row=0, column=6, sticky="e")

        # Row 2: reorder / divider (centered)
        row2 = ttk.Frame(btn_frame)
        row2.pack(pady=(8, 0))

        ttk.Label(row2, text="排列:", font=_FONTS["small"],
                  foreground=_COLORS["status_fg"]).pack(side="left", padx=(0, 4))
        ttk.Button(row2, text=" ▲ 上移 ",
                   command=self._move_up).pack(side="left", padx=(0, 4))
        ttk.Button(row2, text=" ▼ 下移 ",
                   command=self._move_down).pack(side="left", padx=4)
        ttk.Button(row2, text=" ─ 分隔线 ",
                   command=self._add_divider).pack(side="left", padx=4)

        # --- Status bar ---
        status_frame = ttk.Frame(self.root)
        status_frame.pack(fill="x", side="bottom")

        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(status_frame, textvariable=self.status_var,
                  style="Status.TLabel", anchor="w").pack(side="left", fill="x", expand=True)

        self.progress = ttk.Progressbar(status_frame, length=180, mode="determinate")
        # Hidden by default; shown during refresh

    def _on_tree_click(self, event):
        """Open Yahoo Finance page when the '来源' column is clicked."""
        col_id = self.tree.identify_column(event.x)
        if col_id != "#5":  # source is the 5th column
            return
        row_id = self.tree.identify_row(event.y)
        if not row_id or row_id.startswith("---div"):
            return
        import webbrowser
        webbrowser.open(f"https://finance.yahoo.com/quote/{row_id}/")

    def _restripe(self):
        """Re-apply zebra stripe tags to all treeview rows."""
        stock_idx = 0
        for iid in self.tree.get_children():
            if iid.startswith("---div"):
                self.tree.item(iid, tags=("divider",))
            else:
                tags = ("stripe",) if stock_idx % 2 == 1 else ()
                self.tree.item(iid, tags=tags)
                stock_idx += 1

    # -- Reorder / divider ---------------------------------------------------

    def _move_up(self):
        """Move the selected item up one position."""
        sel = self.tree.selection()
        if not sel:
            return
        iid = sel[0]
        idx = self.tree.index(iid)
        if idx > 0:
            self.tree.move(iid, "", idx - 1)
            self._restripe()
            self._save_all_to_excel()

    def _move_down(self):
        """Move the selected item down one position."""
        sel = self.tree.selection()
        if not sel:
            return
        iid = sel[0]
        children = self.tree.get_children()
        idx = self.tree.index(iid)
        if idx < len(children) - 1:
            self.tree.move(iid, "", idx + 1)
            self._restripe()
            self._save_all_to_excel()

    def _add_divider(self):
        """Insert a visual divider below the selected item (or at the end)."""
        sel = self.tree.selection()
        if sel:
            idx = self.tree.index(sel[0]) + 1
        else:
            idx = "end"
        div_id = f"---div{self._divider_count}"
        self._divider_count += 1
        self.tree.insert("", idx, iid=div_id,
                         values=("────", "────────────", "────", "────", ""))
        self._restripe()
        self._save_all_to_excel()

    # -- Excel I/O -----------------------------------------------------------

    def _get_date_str(self):
        return datetime.now().strftime("%y%m%d")

    def _load_from_excel(self):
        """Load existing stocks and dividers from the Excel file, preserving order."""
        path = self.excel_path.get()
        if not os.path.exists(path):
            self.status_var.set("Excel文件不存在，将在添加第一只股票时创建")
            return

        try:
            wb, ws = excel_writer.load_or_create(path)
            entries = excel_writer.read_row_order(ws)
            stock_count = 0
            last_q_count = 0
            for entry_type, ticker, row_num in entries:
                if entry_type == "divider":
                    div_id = f"---div{self._divider_count}"
                    self._divider_count += 1
                    self.tree.insert("", "end", iid=div_id,
                                     values=("────", "────────────", "────", "────", ""))
                    continue

                row_data = excel_writer.read_stock_row(ws, row_num)
                # Convert read quarters to quarter_metrics format
                quarter_metrics = []
                seen_hl = set()
                for q in row_data["quarters"]:
                    # Filter out pre-2017 data and deduplicate by header_label
                    hl = q.get("header_label", "")
                    if hl:
                        try:
                            if int(hl[:4]) < 2017:
                                continue
                        except (ValueError, IndexError):
                            pass
                        if hl in seen_hl:
                            continue
                        seen_hl.add(hl)
                    quarter_metrics.append({
                        "name": q.get("name", ticker),
                        "quarter_label": q["quarter_label"],
                        "header_label": q.get("header_label"),
                        "profit": q["profit"],
                        "revenue": q["revenue"],
                        # Computed fields are None — formulas will be regenerated
                        "profit_yoy": None, "profit_ttm": None,
                        "profit_ttm_yoy": None, "profit_ttm_qoq": None,
                        "revenue_yoy": None, "revenue_ttm": None,
                        "revenue_ttm_yoy": None, "revenue_ttm_qoq": None,
                        "profit_margin_ttm": None,
                    })
                self._stock_data[ticker] = {
                    "info": {
                        "name": row_data["name"],
                        "price": row_data["price"],
                        "shares": row_data["shares"],
                    },
                    "quarter_metrics": quarter_metrics,
                }
                name = row_data["name"] or ticker
                latest_q = self._format_latest_q(quarter_metrics[0]) if quarter_metrics else "-"
                self.tree.insert("", "end", iid=ticker,
                                 values=(ticker, name, latest_q, "已加载", "Yahoo ↗"))
                stock_count += 1
                last_q_count = len(quarter_metrics)
            self._restripe()
            self.status_var.set(f"已加载 {stock_count} 只股票 ({last_q_count} 季度) | {path}")
        except Exception as e:
            self.status_var.set(f"加载失败: {e}")

    def _save_all_to_excel(self):
        """Rebuild and save the entire Excel file from in-memory data."""
        path = self.excel_path.get()
        # Always create fresh workbook to avoid stale data
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Sheet1"

        # Determine max quarters across all stocks
        max_q = 0
        for ticker, data in self._stock_data.items():
            metrics = data.get("quarter_metrics", [])
            max_q = max(max_q, len(metrics))
        if max_q == 0:
            max_q = 1

        date_str = self._get_date_str()

        # Write headers
        excel_writer.write_headers(ws, max_q, date_str)

        # Build unified calendar quarter timeline for headers
        header_labels = self._build_quarter_timeline(max_q)
        if header_labels:
            excel_writer.set_quarter_header_labels(ws, header_labels)

        # Set zoom and quarter navigation bookmarks
        excel_writer.setup_view(ws)
        if header_labels:
            excel_writer.add_quarter_nav(wb, ws, header_labels)

        # Write rows in treeview order; dividers apply border to the row above
        row = 2
        children = self.tree.get_children()
        for i, iid in enumerate(children):
            if iid.startswith("---div"):
                # Apply bold bottom border to the previous stock row
                if row > 2:
                    excel_writer.apply_divider_border(ws, row - 1, max_q)
                continue
            ticker = iid
            data = self._stock_data.get(ticker)
            if not data:
                continue
            info = data.get("info", {})
            metrics = data.get("quarter_metrics", [])
            price = info.get("price")
            shares = info.get("shares")
            excel_writer.write_stock_row(ws, row, ticker, price, shares, metrics, date_str)
            data["row"] = row
            row += 1

        excel_writer.save_workbook(wb, path)
        self.status_var.set(f"已保存 {len(self._stock_data)} 只股票 | {datetime.now().strftime('%H:%M:%S')}")

    @staticmethod
    def _date_to_quarter_label(d):
        """Map a date to a calendar quarter label like '2025Q4'.

        If the end date falls in the first month of a calendar quarter
        (Jan, Apr, Jul, Oct), it belongs to the *previous* quarter.
        E.g. NVDA's Jan 2026 quarter → '2025Q4' (not '2026Q1').
        """
        m = d.month
        if m in (1, 4, 7, 10):
            # First month of calendar quarter → previous quarter
            if m == 1:
                return f"{d.year - 1}Q4"
            return f"{d.year}Q{(m - 1) // 3}"
        return f"{d.year}Q{(m - 1) // 3 + 1}"

    def _format_header_label(self, metric):
        """Get the display header label like '2025Q4' for a quarter.

        Priority: header_label (from existing Excel) > computed from date > quarter_label.
        """
        hl = metric.get("header_label")
        if hl:
            return hl
        date = metric.get("date")
        if date and hasattr(date, "year"):
            return self._date_to_quarter_label(date)
        return metric.get("quarter_label", "")

    def _build_quarter_timeline(self, count):
        """Build a calendar quarter timeline of `count` labels, newest first.

        Finds the newest quarter across all stocks, then counts back.
        E.g. ['2025Q4', '2025Q3', '2025Q2', '2025Q1', '2024Q4', ...]
        """
        # Find newest header label across all stocks
        newest_year, newest_q = 2025, 4
        for data in self._stock_data.values():
            metrics = data.get("quarter_metrics", [])
            if not metrics:
                continue
            hl = self._format_header_label(metrics[0])
            if hl and "Q" in hl:
                try:
                    y = int(hl[:4])
                    q = int(hl[hl.index("Q") + 1:])
                    if (y, q) > (newest_year, newest_q):
                        newest_year, newest_q = y, q
                except (ValueError, IndexError):
                    pass

        labels = []
        y, q = newest_year, newest_q
        for _ in range(count):
            labels.append(f"{y}Q{q}")
            q -= 1
            if q == 0:
                q = 4
                y -= 1
        return labels

    def _format_latest_q(self, metric):
        """Format latest quarter for treeview display, e.g. '1231/Q4'."""
        ql = metric.get("quarter_label", "")
        hl = self._format_header_label(metric)
        mmdd = ql[:4] if len(ql) >= 4 else ""
        q_num = hl[hl.index("Q"):] if hl and "Q" in hl else ""
        if mmdd and q_num:
            return f"{mmdd}/{q_num}"
        return hl or ql

    # -- Stock operations ----------------------------------------------------

    def _add_stock(self):
        ticker = self.ticker_entry.get().strip().upper()
        if not ticker:
            return
        if ticker in self._stock_data and self._stock_data[ticker].get("quarter_metrics"):
            messagebox.showinfo("提示", f"{ticker} 已存在")
            return

        self.ticker_entry.delete(0, "end")
        self.status_var.set(f"正在获取 {ticker} 数据...")

        def fetch():
            info = data_fetcher.fetch_stock_info(ticker)
            quarters = data_fetcher.fetch_quarterly_financials(ticker)

            if info is None or quarters is None:
                # Fetch failed → prompt manual input on GUI thread
                self.root.after(0, lambda: self._handle_fetch_failure(ticker))
                return

            metrics = calculator.build_quarter_metrics(quarters, ticker)
            self.root.after(0, lambda: self._on_fetch_success(ticker, info, metrics, quarters))

        threading.Thread(target=fetch, daemon=True).start()

    def _on_fetch_success(self, ticker, info, metrics, quarters):
        """Called on GUI thread after successful data fetch.

        Merges new yfinance data with existing historical data:
        - New quarters from yfinance overwrite or prepend
        - Old quarters not in yfinance are preserved
        """
        # Store quarter date info in metrics for header label generation
        for m, q in zip(metrics, quarters):
            m["date"] = q["date"]

        # Merge with existing data using header_label (e.g. "2025Q4") as unique key
        existing = self._stock_data.get(ticker, {})
        old_metrics = existing.get("quarter_metrics", [])

        # Generate header_labels for new metrics from their dates
        for m in metrics:
            if "header_label" not in m or not m.get("header_label"):
                d = m.get("date")
                if d and hasattr(d, "year"):
                    m["header_label"] = self._date_to_quarter_label(d)

        # New metrics take priority; append old ones whose header_label is not in new data
        new_header_labels = {m.get("header_label") for m in metrics if m.get("header_label")}
        merged = list(metrics)
        for old_m in old_metrics:
            hl = old_m.get("header_label", "")
            if not hl or hl in new_header_labels:
                continue
            # Filter out pre-2017 data
            try:
                if int(hl[:4]) < 2017:
                    continue
            except (ValueError, IndexError):
                pass
            merged.append(old_m)

        # Update info (price/shares from yfinance are latest)
        self._stock_data[ticker] = {
            "info": info,
            "quarter_metrics": merged,
        }

        name = info.get("name", ticker)
        latest_q = self._format_latest_q(merged[0]) if merged else "-"
        num_q = len(merged)

        if self.tree.exists(ticker):
            self.tree.item(ticker, values=(ticker, name, latest_q, f"✓ {num_q}季度", "Yahoo ↗"))
        else:
            self.tree.insert("", "end", iid=ticker,
                             values=(ticker, name, latest_q, f"✓ {num_q}季度", "Yahoo ↗"))
        self._restripe()

        self._save_all_to_excel()

    def _handle_fetch_failure(self, ticker):
        """Open manual input dialog when auto-fetch fails."""
        self.status_var.set(f"{ticker} 自动获取失败，请手动输入")
        dlg = ManualInputDialog(self.root, ticker)
        if dlg.result is None:
            self.status_var.set("已取消")
            return

        info = dlg.result["info"]
        quarters = dlg.result["quarters"]
        metrics = calculator.build_quarter_metrics(quarters, ticker)

        self._stock_data[ticker] = {
            "info": info,
            "quarter_metrics": metrics,
        }

        name = info.get("name", ticker)
        latest_q = self._format_latest_q(metrics[0]) if metrics else "-"

        if self.tree.exists(ticker):
            self.tree.item(ticker, values=(ticker, name, latest_q, "✎ 手动输入", "Yahoo ↗"))
        else:
            self.tree.insert("", "end", iid=ticker,
                             values=(ticker, name, latest_q, "✎ 手动输入", "Yahoo ↗"))
        self._restripe()

        self._save_all_to_excel()

    def _needs_quarterly_update(self, ticker):
        """Check if a stock likely has new quarterly data we don't have.

        Returns True if the newest quarter in our data is > 100 days old,
        meaning a new earnings report has probably been filed.
        """
        data = self._stock_data.get(ticker, {})
        metrics = data.get("quarter_metrics", [])
        if not metrics:
            return True
        hl = metrics[0].get("header_label", "")
        if not hl or "Q" not in hl:
            return True
        try:
            y = int(hl[:4])
            q = int(hl[hl.index("Q") + 1:])
            # Estimate quarter end date (mid-quarter month)
            quarter_end_month = q * 3
            from datetime import date
            quarter_end = date(y, quarter_end_month, 28)
            days_old = (date.today() - quarter_end).days
            return days_old > 100
        except (ValueError, IndexError):
            return True

    def _auto_refresh_if_stale(self):
        """Auto-refresh all stocks if the Excel file is more than a day old."""
        if not self._stock_data:
            return
        path = self.excel_path.get()
        if not os.path.exists(path):
            return
        mtime = datetime.fromtimestamp(os.path.getmtime(path))
        age = datetime.now() - mtime
        if age.total_seconds() > 86400:  # older than 24 hours
            self.status_var.set(f"数据已过期 ({age.days}天前更新)，正在自动刷新...")
            self.root.after(500, self._refresh_all)

    def _refresh_all(self, full=False):
        """Smart refresh: update prices always, fetch quarterly data only when needed.

        Args:
            full: If True, force re-fetch all quarterly data for every stock.
        """
        tickers = list(self._stock_data.keys())
        if not tickers:
            self.status_var.set("没有股票需要刷新")
            return

        total = len(tickers)
        self.progress["maximum"] = total
        self.progress["value"] = 0
        self.progress.pack(side="right", padx=(0, 8), pady=2)
        self.status_var.set(f"正在刷新 0/{total} ...")
        done = {"count": 0}

        def on_one_done():
            done["count"] += 1
            self.progress["value"] = done["count"]
            self.status_var.set(f"正在刷新 {done['count']}/{total} ...")
            if done["count"] == total:
                self._save_all_to_excel()
                self.progress.pack_forget()

        def fetch_one(t):
            info = data_fetcher.fetch_stock_info(t)
            need_quarters = full or self._needs_quarterly_update(t)

            if need_quarters:
                quarters = data_fetcher.fetch_quarterly_financials(t)
                if info and quarters:
                    metrics = calculator.build_quarter_metrics(quarters, t)
                    for m, q in zip(metrics, quarters):
                        m["date"] = q["date"]
                    self.root.after(0, lambda: (self._on_fetch_success(t, info, metrics, quarters), on_one_done()))
                    return
            elif info:
                # Price-only update — just refresh info, keep existing quarters
                def price_update():
                    self._stock_data[t]["info"] = info
                    name = info.get("name", t)
                    vals = list(self.tree.item(t, "values"))
                    vals[1] = name
                    vals[3] = "✓ 已更新"
                    self.tree.item(t, values=vals)
                    on_one_done()
                self.root.after(0, price_update)
                return

            self.root.after(0, lambda: (self._mark_fetch_failed(t), on_one_done()))

        for t in tickers:
            threading.Thread(target=fetch_one, args=(t,), daemon=True).start()

    def _mark_fetch_failed(self, ticker):
        if self.tree.exists(ticker):
            vals = list(self.tree.item(ticker, "values"))
            vals[3] = "✗ 获取失败"
            self.tree.item(ticker, values=vals)

    def _manual_edit(self):
        """Edit the selected stock manually."""
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先选中一只股票")
            return

        ticker = sel[0]
        dlg = ManualInputDialog(self.root, ticker)
        if dlg.result is None:
            return

        info = dlg.result["info"]
        quarters = dlg.result["quarters"]
        metrics = calculator.build_quarter_metrics(quarters, ticker)

        # Merge with existing data
        existing = self._stock_data.get(ticker, {})
        if info.get("price") is not None:
            existing.setdefault("info", {}).update({k: v for k, v in info.items() if v is not None})
        if metrics:
            existing["quarter_metrics"] = metrics

        self._stock_data[ticker] = existing

        name = existing.get("info", {}).get("name", ticker)
        latest_q = self._format_latest_q(metrics[0]) if metrics else "-"
        self.tree.item(ticker, values=(ticker, name, latest_q, "✎ 已编辑", "Yahoo ↗"))
        self._save_all_to_excel()

    def _delete_stock(self):
        """Delete the selected stock or divider."""
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("提示", "请先选中一只股票或分隔线")
            return

        iid = sel[0]
        if iid.startswith("---div"):
            self.tree.delete(iid)
            self._restripe()
            self._save_all_to_excel()
            return

        ticker = iid
        if not messagebox.askyesno("确认删除", f"确定要删除 {ticker} 吗?"):
            return

        self.tree.delete(ticker)
        self._restripe()
        self._stock_data.pop(ticker, None)
        self._save_all_to_excel()

    def _export_excel(self):
        """Same as save, but let user pick a different path."""
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel files", "*.xlsx")],
            initialfile="美股财务报表.xlsx",
        )
        if not path:
            return
        old_path = self.excel_path.get()
        self.excel_path.set(path)
        self._save_all_to_excel()
        self.excel_path.set(old_path)
        self.status_var.set(f"已导出到: {path}")

    def _open_excel(self):
        """Open the saved Excel file with the system default application."""
        import sys
        path = self.excel_path.get()
        if not os.path.exists(path):
            messagebox.showinfo("提示", "Excel文件不存在，请先添加股票")
            return
        if sys.platform == "win32":
            os.startfile(path)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])

    def _browse_excel(self):
        path = filedialog.askopenfilename(
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")])
        if path:
            self.excel_path.set(path)
            # Reload from new file
            for item in self.tree.get_children():
                self.tree.delete(item)
            self._stock_data.clear()
            self._load_from_excel()


def main():
    root = tk.Tk()
    StockReportApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()

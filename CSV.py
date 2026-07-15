"""
CSV Viewer — a clean, feature-rich desktop CSV viewer built with tkinter + ttk.

Features:
  • Open any CSV file via file dialog
  • Auto-detect delimiter (, ; | \t)
  • Excel-style autofilter: click any column header ▾ to sort or filter by value
  • Real-time search / filter across all columns
  • Row & column count in status bar
  • Resizable columns
  • Alternating row colors for readability
  • Export filtered view back to CSV
  • Presets: named column/view transformations with computed columns and grouping
  • Keyboard shortcuts: Ctrl+O open, Ctrl+F focus search, Ctrl+E export, Esc clear search
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import csv
import os
import re
import sys
import subprocess
import threading
import urllib.request
import datetime
from typing import Dict, List, Optional, Set

VERSION    = "1.1.0"
UPDATE_URL = "https://raw.githubusercontent.com/mhedeon/CSV/master/CSV.py"

# ── Palette ────────────────────────────────────────────────────────────────────
BG          = "#1e1e2e"
SURFACE     = "#2a2a3d"
ACCENT      = "#7c6af7"
ACCENT_DARK = "#5a48d4"
TEXT        = "#e0dff5"
TEXT_DIM    = "#8888a8"
ROW_ODD     = "#252538"
ROW_EVEN    = "#1e1e2e"
SEL_BG      = "#3d3a6e"
BORDER      = "#3a3a5c"
GROUP_BG    = "#32304a"

FONT_UI    = ("Segoe UI", 10)
FONT_BOLD  = ("Segoe UI", 10, "bold")
FONT_TITLE = ("Segoe UI", 13, "bold")
FONT_MONO  = ("Consolas", 9)

# ── Preset definitions ─────────────────────────────────────────────────────────
_PRESET_CAMPAIGN_SUMMARY = {
    "label": "Campaign Summary",
    "cols": [
        ("Start Date",                              "Start Date"),
        ("End Date",                                "End Date"),
        ("Portfolio name",                          "Portfolio name"),
        ("Campaign Name",                           "Campaign Name"),
        ("Targeting",                               "Targeting"),
        ("Customer Search Term",                    "Customer Search Term"),
        ("Impressions",                             "Impressions"),
        ("Clicks",                                  "Clicks"),
        ("Spend",                                   "Spend"),
        ("7 Day Total Sales",                       "Sales"),
        ("7 Day Total Orders (#)",                  "Orders"),
        ("Click-Thru Rate (CTR)",                   "CTR"),
        ("Cost Per Click (CPC)",                    "CPC"),
        ("Total Advertising Cost of Sales (ACOS)",  "ACOS"),
    ],
    "insert_after": "CTR",
    "computed": [("CVR", "cvr")],
    "group_by": "Portfolio name",
    "col_fallbacks": {
        "Start Date": ["Date"],
        "End Date":   ["Date"],
        "Click-Thru Rate (CTR)": ["Click-through rate (CTR)"],
    },
}


MERGE_HEADERS = [
    "date", "campaign", "period",
    "Impressions", "Clicks", "Spend", "Sales", "Orders",
    "CTR", "CVR", "CPC", "ACOS",
]

_PRESET_MERGE = {
    "label": "Merge",
    "is_merge": True,
    "cols": [
        ("Start Date",  "Start Date"),
        ("End Date",    "End Date"),
        ("Campaign",    "Campaign"),
        ("Impressions", "Impressions"),
        ("Clicks",      "Clicks"),
        ("Spend",       "Spend"),
        ("Sales",       "Sales"),
        ("Orders",      "Orders"),
        ("CTR",         "CTR"),
        ("CVR",         "CVR"),
        ("CPC",         "CPC"),
        ("ACOS",        "ACOS"),
    ],
    "group_by": None,
    "col_fallbacks": {
        "Campaign":   ["Campaign Name"],
        "Sales":      ["7 Day Total Sales"],
        "Orders":     ["7 Day Total Orders (#)"],
        "CTR":        ["Click-Thru Rate (CTR)", "Click-through rate (CTR)"],
        "CPC":        ["Cost Per Click (CPC)"],
        "ACOS":       ["Total Advertising Cost of Sales (ACOS)"],
        "Start Date": ["Date"],
        "End Date":   ["Date"],
    },
}

PRESETS = [_PRESET_CAMPAIGN_SUMMARY, _PRESET_MERGE]


def _make_period(start: str, end: str) -> str:
    s, e = start.strip(), end.strip()
    if not s and not e:
        return ""
    if s == e or not e:
        return s
    if not s:
        return e
    return f"{s} - {e}"


def _cvr(orders_str: str, clicks_str: str) -> str:
    try:
        clicks = float(clicks_str)
        orders = float(orders_str)
        return f"{orders / clicks * 100:.2f}%" if clicks else "0.00%"
    except (ValueError, ZeroDivisionError, TypeError):
        return "—"


# ── AutoFilter Popup ────────────────────────────────────────────────────────────
class AutoFilterPopup(tk.Toplevel):
    """Excel-style per-column filter dropdown."""

    MAX_ITEMS = 500

    def __init__(self, parent, col_idx: int, col_name: str,
                 all_values: List[str], current_filter: Optional[Set[str]],
                 on_apply, on_sort):
        super().__init__(parent)
        self._col_idx    = col_idx
        self._all_values = all_values[:self.MAX_ITEMS]
        self._current    = current_filter
        self._on_apply   = on_apply
        self._on_sort    = on_sort
        self._vars: Dict[str, tk.BooleanVar] = {}
        self._visible: List[str] = list(self._all_values)
        self._cb_widgets: List[tk.Checkbutton] = []

        self.title(f"Filter — {col_name}")
        self.configure(bg=SURFACE)
        self.resizable(False, True)
        self.grab_set()
        self.focus_set()
        self.bind("<Escape>", lambda _: self.destroy())

        self._init_vars()
        self._build_ui(col_name)
        self._render_list(self._all_values)
        self._position()

    def _init_vars(self):
        for v in self._all_values:
            state = True if self._current is None else (v in self._current)
            self._vars[v] = tk.BooleanVar(value=state)

    def _build_ui(self, col_name: str):
        tk.Label(self, text=col_name, bg=SURFACE, fg=TEXT, font=FONT_BOLD,
                 anchor="w", padx=12).pack(fill="x", pady=(10, 6))

        sf = tk.Frame(self, bg=SURFACE)
        sf.pack(fill="x", padx=8, pady=(0, 4))
        ttk.Button(sf, text="▲  Sort A → Z", style="Ghost.TButton",
                   command=lambda: self._do_sort(True)).pack(side="left", padx=(0, 4))
        ttk.Button(sf, text="▼  Sort Z → A", style="Ghost.TButton",
                   command=lambda: self._do_sort(False)).pack(side="left")

        tk.Frame(self, bg=BORDER, height=1).pack(fill="x", padx=8, pady=6)

        # Value search with placeholder
        self._val_search_var = tk.StringVar()
        ph = "Search values…"
        se = tk.Entry(self, textvariable=self._val_search_var,
                      bg=BG, fg=TEXT_DIM, insertbackground=TEXT, relief="flat",
                      font=FONT_UI, bd=0, highlightthickness=1,
                      highlightbackground=BORDER, highlightcolor=ACCENT)
        se.pack(fill="x", padx=12, ipady=4, pady=(0, 4))
        se.insert(0, ph)

        def _ph_in(e):
            if se.get() == ph:
                se.delete(0, "end")
                se.config(fg=TEXT)
        def _ph_out(e):
            if not se.get():
                se.insert(0, ph)
                se.config(fg=TEXT_DIM)
        se.bind("<FocusIn>",  _ph_in)
        se.bind("<FocusOut>", _ph_out)
        self._val_search_var.trace_add("write", lambda *_: self._filter_list())

        ab = tk.Frame(self, bg=SURFACE)
        ab.pack(fill="x", padx=8, pady=(0, 4))
        ttk.Button(ab, text="Select All", style="Ghost.TButton",
                   command=self._select_all).pack(side="left", padx=(0, 4))
        ttk.Button(ab, text="Clear All", style="Ghost.TButton",
                   command=self._clear_all).pack(side="left")

        outer = tk.Frame(self, bg=BG, highlightbackground=BORDER, highlightthickness=1)
        outer.pack(fill="both", expand=True, padx=12, pady=(0, 8))

        self._canvas = tk.Canvas(outer, bg=BG, bd=0, highlightthickness=0,
                                  width=260, height=240)
        vsb = ttk.Scrollbar(outer, orient="vertical", command=self._canvas.yview)
        self._canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        self._canvas.pack(side="left", fill="both", expand=True)

        self._list_frame = tk.Frame(self._canvas, bg=BG)
        self._cw = self._canvas.create_window((0, 0), window=self._list_frame, anchor="nw")
        self._list_frame.bind("<Configure>",
            lambda e: self._canvas.configure(scrollregion=self._canvas.bbox("all")))
        self._canvas.bind("<Configure>",
            lambda e: self._canvas.itemconfig(self._cw, width=e.width))
        self._canvas.bind("<MouseWheel>",
            lambda e: self._canvas.yview_scroll(-1 * (e.delta // 120), "units"))
        self._canvas.bind("<Button-4>",
            lambda e: self._canvas.yview_scroll(-1, "units"))
        self._canvas.bind("<Button-5>",
            lambda e: self._canvas.yview_scroll(1, "units"))

        bb = tk.Frame(self, bg=SURFACE)
        bb.pack(fill="x", padx=8, pady=(0, 10))
        ttk.Button(bb, text="Clear Filter", style="Ghost.TButton",
                   command=self._clear_filter).pack(side="left", padx=4)
        ttk.Button(bb, text="Cancel", style="Ghost.TButton",
                   command=self.destroy).pack(side="right")
        ttk.Button(bb, text="  OK  ", style="Accent.TButton",
                   command=self._ok).pack(side="right", padx=(0, 4))

    def _render_list(self, values: List[str]):
        for w in self._cb_widgets:
            w.destroy()
        self._cb_widgets.clear()
        for v in values:
            var = self._vars.setdefault(v, tk.BooleanVar(value=True))
            cb = tk.Checkbutton(
                self._list_frame,
                text=f"  {v}" if v else "  (blank)",
                variable=var,
                bg=BG, fg=TEXT, selectcolor=SURFACE,
                activebackground=BG, activeforeground=TEXT,
                font=FONT_MONO, anchor="w", bd=0, highlightthickness=0)
            cb.pack(fill="x", padx=4, pady=1)
            self._cb_widgets.append(cb)
        self._canvas.yview_moveto(0)

    def _filter_list(self):
        raw = self._val_search_var.get()
        q = "" if raw in ("", "Search values…") else raw.strip().lower()
        self._visible = [v for v in self._all_values if q in v.lower()] if q else list(self._all_values)
        self._render_list(self._visible)

    def _select_all(self):
        for v in self._visible:
            if v in self._vars:
                self._vars[v].set(True)

    def _clear_all(self):
        for v in self._visible:
            if v in self._vars:
                self._vars[v].set(False)

    def _ok(self):
        checked = {v for v, bv in self._vars.items() if bv.get()}
        value_set = None if checked >= set(self._all_values) else checked
        self._on_apply(self._col_idx, value_set)
        self.destroy()

    def _clear_filter(self):
        self._on_apply(self._col_idx, None)
        self.destroy()

    def _do_sort(self, asc: bool):
        self._on_sort(self._col_idx, asc)
        self.destroy()

    def _position(self):
        self.update_idletasks()
        w = self.winfo_reqwidth()
        h = self.winfo_reqheight()
        px = self.winfo_pointerx() - w // 2
        py = self.winfo_pointery() + 12
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        px = max(0, min(px, sw - w))
        py = max(0, min(py, sh - h - 40))
        self.geometry(f"+{px}+{py}")


class CSVViewer(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"CSV Viewer  v{VERSION}")
        self.geometry("1100x680")
        self.minsize(700, 400)
        self.configure(bg=BG)

        self._filepath: str = ""
        self._raw_data: List[List[str]] = []
        self._headers: List[str] = []
        self._filtered: List[List[str]] = []
        self._sort_col: int = -1
        self._sort_asc: bool = True
        self._active_preset: Optional[Dict] = None
        self._col_filters: Dict[int, Set[str]] = {}
        self._buffer: List[List[str]] = []
        self._buffer_view: bool = False

        self._build_styles()
        self._build_ui()
        self._bind_shortcuts()

    # ── Styles ─────────────────────────────────────────────────────────────────
    def _build_styles(self):
        style = ttk.Style(self)
        style.theme_use("clam")

        style.configure("TFrame",         background=BG)
        style.configure("Surface.TFrame", background=SURFACE)
        style.configure("TLabel",         background=BG, foreground=TEXT,     font=FONT_UI)
        style.configure("Dim.TLabel",     background=BG, foreground=TEXT_DIM, font=FONT_UI)
        style.configure("Title.TLabel",   background=BG, foreground=TEXT,     font=FONT_TITLE)

        style.configure("Accent.TButton",
            background=ACCENT, foreground="#ffffff",
            font=FONT_BOLD, borderwidth=0, focusthickness=0, padding=(14, 6))
        style.map("Accent.TButton",
            background=[("active", ACCENT_DARK), ("pressed", ACCENT_DARK)])

        style.configure("Ghost.TButton",
            background=SURFACE, foreground=TEXT,
            font=FONT_UI, borderwidth=0, focusthickness=0, padding=(10, 6))
        style.map("Ghost.TButton",
            background=[("active", BORDER), ("pressed", BORDER)],
            foreground=[("disabled", TEXT_DIM)])

        style.configure("Active.TButton",
            background=ACCENT_DARK, foreground="#ffffff",
            font=FONT_UI, borderwidth=0, focusthickness=0, padding=(10, 6))
        style.map("Active.TButton",
            background=[("active", ACCENT), ("pressed", ACCENT)])

        style.configure("Viewer.Treeview",
            background=ROW_ODD, foreground=TEXT,
            fieldbackground=ROW_ODD, rowheight=28,
            font=FONT_MONO, borderwidth=0)
        style.configure("Viewer.Treeview.Heading",
            background=SURFACE, foreground=ACCENT,
            lightcolor=BORDER, darkcolor=BG,
            font=FONT_BOLD, relief="groove", borderwidth=1)
        style.map("Viewer.Treeview",
            background=[("selected", SEL_BG)],
            foreground=[("selected", TEXT)])
        style.map("Viewer.Treeview.Heading",
            background=[("active", BORDER)])

        style.configure("Vertical.TScrollbar",
            background=SURFACE, troughcolor=BG, arrowcolor=TEXT_DIM, borderwidth=0)
        style.configure("Horizontal.TScrollbar",
            background=SURFACE, troughcolor=BG, arrowcolor=TEXT_DIM, borderwidth=0)

    # ── UI ─────────────────────────────────────────────────────────────────────
    def _build_ui(self):
        # Top bar
        topbar = tk.Frame(self, bg=SURFACE)
        topbar.pack(fill="x", side="top")

        tk.Label(topbar, text="CSV Viewer", bg=SURFACE, fg=TEXT,
                 font=FONT_TITLE).pack(side="left", padx=16, pady=10)

        btn_frame = tk.Frame(topbar, bg=SURFACE)
        btn_frame.pack(side="right", padx=16, pady=8)
        ttk.Button(btn_frame, text="⬆  Open", style="Accent.TButton",
                   command=self._open_file).pack(side="left", padx=(0, 8))
        self._preset_btn = ttk.Button(btn_frame, text="Presets ▾", style="Ghost.TButton",
                                       command=self._open_presets_menu)
        self._preset_btn.pack(side="left", padx=(0, 8))
        ttk.Button(btn_frame, text="⬇  Export", style="Ghost.TButton",
                   command=self._export_file).pack(side="left")
        ttk.Button(btn_frame, text="ℹ", style="Ghost.TButton",
                   command=self._show_about).pack(side="left", padx=(8, 0))

        # Toolbar
        toolbar = ttk.Frame(self, padding=(16, 8, 16, 4))
        toolbar.pack(fill="x", side="top")
        self._toolbar_frame = toolbar

        self._search_var = tk.StringVar()

        search_wrap = tk.Frame(toolbar, bg=SURFACE, bd=0,
                               highlightbackground=BORDER, highlightthickness=1)
        search_wrap.pack(side="left")

        tk.Label(search_wrap, text="🔍", bg=SURFACE, fg=TEXT_DIM,
                 font=FONT_UI).pack(side="left", padx=(8, 2))

        self._search_entry = tk.Entry(
            search_wrap, textvariable=self._search_var,
            bg=SURFACE, fg=TEXT, insertbackground=TEXT,
            relief="flat", font=FONT_UI, width=32, bd=0, highlightthickness=0)
        self._search_entry.pack(side="left", ipady=5, padx=(0, 8))
        self._search_entry.bind("<Escape>", lambda _: self._clear_search())

        self._ph = "Search all columns…"
        self._search_entry.insert(0, self._ph)
        self._search_entry.config(fg=TEXT_DIM)
        self._search_entry.bind("<FocusIn>",  self._ph_clear)
        self._search_entry.bind("<FocusOut>", self._ph_restore)

        # Clear filters button — packed after search, hidden initially
        self._clear_filters_btn = ttk.Button(toolbar, text="✕  Filters",
                                              style="Ghost.TButton",
                                              command=self._clear_all_filters)

        self._status_var = tk.StringVar(value="Open a CSV file to begin")
        tk.Label(toolbar, textvariable=self._status_var,
                 bg=BG, fg=TEXT_DIM, font=FONT_UI).pack(side="right")

        self._file_var = tk.StringVar(value="")
        self._file_label = tk.Label(toolbar, textvariable=self._file_var,
                                     bg=BG, fg=TEXT_DIM, font=FONT_UI)
        self._file_label.pack(side="left", padx=(16, 0))

        # Merge bar (hidden until Merge preset is active)
        self._buf_bar = tk.Frame(self, bg=SURFACE)
        self._buf_count_var = tk.StringVar(value="0 rows")

        tk.Label(self._buf_bar, text="Merge:", bg=SURFACE, fg=TEXT_DIM,
                 font=FONT_UI).pack(side="left", padx=(16, 4), pady=6)
        tk.Label(self._buf_bar, textvariable=self._buf_count_var,
                 bg=SURFACE, fg=ACCENT, font=FONT_BOLD).pack(side="left", pady=6)

        ttk.Button(self._buf_bar, text="Add to Merge", style="Accent.TButton",
                   command=self._append_to_buffer).pack(side="left", padx=(16, 4), pady=6)
        self._buf_view_btn = ttk.Button(self._buf_bar, text="View Merge",
                                         style="Ghost.TButton",
                                         command=self._toggle_buffer_view)
        self._buf_view_btn.pack(side="left", padx=(0, 4), pady=6)
        ttk.Button(self._buf_bar, text="Clear", style="Ghost.TButton",
                   command=self._clear_buffer).pack(side="left", padx=(0, 4), pady=6)
        ttk.Button(self._buf_bar, text="⬇  Export Merge", style="Ghost.TButton",
                   command=self._export_buffer).pack(side="left", pady=6)

        # Table
        table_frame = ttk.Frame(self, padding=(16, 0, 16, 0))
        table_frame.pack(fill="both", expand=True)

        self._tree = ttk.Treeview(table_frame, style="Viewer.Treeview",
                                   selectmode="extended", show="headings")
        vsb = ttk.Scrollbar(table_frame, orient="vertical",   command=self._tree.yview)
        hsb = ttk.Scrollbar(table_frame, orient="horizontal", command=self._tree.xview)
        self._tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self._tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        table_frame.rowconfigure(0, weight=1)
        table_frame.columnconfigure(0, weight=1)

        self._hint = tk.Label(self,
            text="Press  Ctrl+O  to open a CSV file",
            bg=BG, fg=TEXT_DIM, font=("Segoe UI", 12))
        self._hint.place(relx=0.5, rely=0.55, anchor="center")

        # Status bar
        statusbar = tk.Frame(self, bg=SURFACE, height=28)
        statusbar.pack(fill="x", side="bottom")

        self._rows_var = tk.StringVar(value="")
        self._cols_var = tk.StringVar(value="")
        self._sel_var  = tk.StringVar(value="")

        for var, padx in [(self._rows_var, (14, 20)),
                          (self._cols_var, (0,  20)),
                          (self._sel_var,  (0,  14))]:
            tk.Label(statusbar, textvariable=var,
                     bg=SURFACE, fg=TEXT_DIM, font=("Segoe UI", 9)).pack(
                         side="left", padx=padx, pady=4)

        self._tree.bind("<<TreeviewSelect>>", self._on_select)
        self._search_var.trace_add("write", lambda *_: self._apply_filter())

    # ── Shortcuts ──────────────────────────────────────────────────────────────
    def _bind_shortcuts(self):
        for key in ("<Control-o>", "<Control-O>"):
            self.bind(key, lambda _: self._open_file())
        for key in ("<Control-f>", "<Control-F>"):
            self.bind(key, lambda _: self._focus_search())
        for key in ("<Control-e>", "<Control-E>"):
            self.bind(key, lambda _: self._export_file())

    def _focus_search(self):
        self._ph_clear(None)
        self._search_entry.focus_set()
        self._search_entry.select_range(0, "end")

    # ── Placeholder ────────────────────────────────────────────────────────────
    def _ph_clear(self, _event):
        if self._search_entry.get() == self._ph:
            self._search_entry.delete(0, "end")
            self._search_entry.config(fg=TEXT)

    def _ph_restore(self, _event):
        if not self._search_entry.get():
            self._search_entry.insert(0, self._ph)
            self._search_entry.config(fg=TEXT_DIM)

    def _clear_search(self):
        self._search_var.set("")
        self._search_entry.delete(0, "end")
        self._ph_restore(None)

    # ── File I/O ───────────────────────────────────────────────────────────────
    def _open_file(self):
        path = filedialog.askopenfilename(
            title="Open CSV",
            filetypes=[("CSV files", "*.csv *.tsv *.txt"), ("All files", "*.*")])
        if path:
            self._load_csv(path)

    def _detect_delimiter(self, path: str) -> str:
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as f:
            sample = f.read(4096)
        counts = {d: sample.count(d) for d in (",", ";", "\t", "|")}
        return max(counts, key=counts.get)

    def _load_csv(self, path: str):
        try:
            delim = self._detect_delimiter(path)
            with open(path, newline="", encoding="utf-8-sig", errors="replace") as f:
                rows = list(csv.reader(f, delimiter=delim))
        except Exception as exc:
            messagebox.showerror("Error", f"Could not read file:\n{exc}")
            return

        if not rows:
            messagebox.showwarning("Empty file", "The file contains no data.")
            return

        self._filepath = path
        self._headers  = rows[0]
        self._raw_data = rows[1:]
        self._sort_col = -1
        self._sort_asc = True
        self._col_filters.clear()
        self._toggle_filters_btn()
        self._clear_search()
        if self._buffer_view:
            self._buffer_view = False
            self._buf_view_btn.configure(text="View Merge", style="Ghost.TButton")
        self._build_table()
        self._apply_filter()
        self._hint.place_forget()

        name = os.path.basename(path)
        delim_label = {"\\t": "tab", ",": "comma", ";": "semicolon", "|": "pipe"}.get(
            repr(delim).strip("'"), repr(delim))
        self._file_var.set(f"📄 {name}  ·  {delim_label}-separated")
        self.title(f"CSV Viewer — {name}")

    def _export_file(self):
        if not self._filtered:
            messagebox.showinfo("Nothing to export", "Load a CSV file first.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
            title="Export filtered view")
        if not path:
            return
        try:
            if self._active_preset:
                specs = self._resolve_preset(self._active_preset)
                out_headers = [d for d, _ in specs]
                out_rows = self._make_view_rows(self._filtered, specs)
            else:
                out_headers = self._headers
                out_rows = self._filtered
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                csv.writer(f).writerows([out_headers] + out_rows)
            messagebox.showinfo("Exported",
                f"Saved {len(out_rows)} rows to:\n{path}")
        except Exception as exc:
            messagebox.showerror("Export failed", str(exc))

    # ── Presets ────────────────────────────────────────────────────────────────
    def _open_presets_menu(self):
        menu = tk.Menu(self, tearoff=0, bg=SURFACE, fg=TEXT,
                       activebackground=ACCENT, activeforeground="#ffffff",
                       font=FONT_UI, bd=1, relief="flat")
        for preset in PRESETS:
            label = ("✓  " if self._active_preset is preset else "    ") + preset["label"]
            menu.add_command(label=label, command=lambda p=preset: self._activate_preset(p))
        menu.add_separator()
        menu.add_command(label="    Clear preset", command=self._clear_preset)
        btn = self._preset_btn
        menu.tk_popup(btn.winfo_rootx(), btn.winfo_rooty() + btn.winfo_height())

    def _activate_preset(self, preset):
        self._active_preset = preset
        self._preset_btn.configure(style="Active.TButton",
                                    text=f"{preset['label']} ▾")
        self._sort_col = -1
        self._sort_asc = True
        self._col_filters.clear()
        self._toggle_filters_btn()
        if preset.get("is_merge"):
            self._buffer_view = False
            self._buf_view_btn.configure(text="View Merge", style="Ghost.TButton")
            self._buf_bar.pack(fill="x", side="top", after=self._toolbar_frame)
        else:
            self._buffer_view = False
            self._buf_bar.pack_forget()
        if self._headers:
            self._build_table()
            self._apply_filter()

    def _clear_preset(self):
        self._active_preset = None
        self._preset_btn.configure(style="Ghost.TButton", text="Presets ▾")
        self._sort_col = -1
        self._sort_asc = True
        self._col_filters.clear()
        self._toggle_filters_btn()
        self._buffer_view = False
        self._buf_bar.pack_forget()
        if self._headers:
            self._build_table()
            self._apply_filter()

    def _resolve_preset(self, preset):
        col_map = {h.strip().lower(): i for i, h in enumerate(self._headers)}
        insert_after = preset.get("insert_after", "")
        computed = preset.get("computed", [])
        fallbacks = preset.get("col_fallbacks", {})
        specs = []
        for orig, display in preset["cols"]:
            idx = col_map.get(orig.strip().lower())
            if idx is None:
                for fb in fallbacks.get(orig, []):
                    idx = col_map.get(fb.strip().lower())
                    if idx is not None:
                        break
            specs.append((display, idx))
            if display == insert_after:
                for comp_name, formula_key in computed:
                    specs.append((comp_name, formula_key))
        return specs

    def _make_view_rows(self, rows, specs):
        col_map = {h.strip().lower(): i for i, h in enumerate(self._headers)}
        clicks_idx = col_map.get("clicks")
        orders_idx = col_map.get("7 day total orders (#)")
        view_rows = []
        for row in rows:
            view_row = []
            for _display, src in specs:
                if isinstance(src, int):
                    view_row.append(row[src] if src < len(row) else "")
                elif src == "cvr":
                    c = row[clicks_idx] if clicks_idx is not None and clicks_idx < len(row) else ""
                    o = row[orders_idx] if orders_idx is not None and orders_idx < len(row) else ""
                    view_row.append(_cvr(o, c))
                else:
                    view_row.append("")
            view_rows.append(view_row)
        return view_rows

    # ── Autofilter ─────────────────────────────────────────────────────────────
    def _open_col_filter(self, col_idx: int):
        if self._buffer_view or not self._headers:
            return
        if self._active_preset:
            specs = self._resolve_preset(self._active_preset)
            if col_idx >= len(specs):
                return
            col_name = specs[col_idx][0]
            view_rows = self._make_view_rows(self._raw_data, specs)
            all_values = sorted(set(
                r[col_idx] if col_idx < len(r) else "" for r in view_rows))
        else:
            if col_idx >= len(self._headers):
                return
            col_name = self._headers[col_idx]
            all_values = sorted(set(
                r[col_idx] if col_idx < len(r) else "" for r in self._raw_data))

        current = self._col_filters.get(col_idx)
        AutoFilterPopup(self, col_idx, col_name, all_values, current,
                        self._apply_col_filter, self._sort_by_direction)

    def _apply_col_filter(self, col_idx: int, value_set: Optional[Set[str]]):
        if value_set is None:
            self._col_filters.pop(col_idx, None)
        else:
            self._col_filters[col_idx] = value_set
        self._toggle_filters_btn()
        self._apply_filter()

    def _clear_all_filters(self):
        self._col_filters.clear()
        self._toggle_filters_btn()
        self._apply_filter()

    def _toggle_filters_btn(self):
        if self._col_filters:
            n = len(self._col_filters)
            self._clear_filters_btn.configure(text=f"✕  {n} Filter{'s' if n > 1 else ''}")
            self._clear_filters_btn.pack(side="left", padx=(8, 0),
                                          before=self._file_label)
        else:
            self._clear_filters_btn.pack_forget()

    def _sort_by_direction(self, col_idx: int, asc: bool):
        self._sort_col = col_idx
        self._sort_asc = not asc  # _sort_by will toggle it once
        self._sort_by(col_idx)

    def _update_heading_indicators(self):
        if self._buffer_view or not self._headers:
            return
        current_cols = set(self._tree["columns"])
        if not current_cols:
            return
        if self._active_preset:
            specs = self._resolve_preset(self._active_preset)
            cols = [(i, d) for i, (d, _) in enumerate(specs)]
        else:
            cols = [(i, h) for i, h in enumerate(self._headers)]
        for i, name in cols:
            if name not in current_cols:
                continue
            sort_arrow = ""
            if self._sort_col == i:
                sort_arrow = "  ▲" if self._sort_asc else "  ▼"
            indicator = " ▼" if i in self._col_filters else " ▾"
            self._tree.heading(name, text=f"  {name}{indicator}{sort_arrow}")

    # ── Table ──────────────────────────────────────────────────────────────────
    def _build_table(self):
        self._tree.delete(*self._tree.get_children())
        if self._buffer_view:
            headers = MERGE_HEADERS
        elif self._active_preset:
            specs = self._resolve_preset(self._active_preset)
            headers = [d for d, _ in specs]
        else:
            headers = self._headers
        self._tree["columns"] = headers
        for i, col in enumerate(headers):
            indicator = " ▼" if i in self._col_filters else " ▾"
            self._tree.heading(col, text=f"  {col}{indicator}",
                               command=lambda c=i: self._open_col_filter(c))
            self._tree.column(col, width=max(100, len(col) * 9 + 40),
                              minwidth=70, stretch=False)

    def _apply_filter(self):
        if self._buffer_view:
            return
        raw = self._search_var.get().strip().lower()
        q = "" if raw in ("", self._ph.lower()) else raw
        filtered = (
            [r for r in self._raw_data if any(q in cell.lower() for cell in r)]
            if q else list(self._raw_data))

        if self._col_filters:
            if self._active_preset:
                specs = self._resolve_preset(self._active_preset)
                result = []
                for row in filtered:
                    vrow = self._make_view_rows([row], specs)[0]
                    if all(
                        ci not in self._col_filters or
                        (ci < len(vrow) and vrow[ci] in self._col_filters[ci])
                        for ci in self._col_filters
                    ):
                        result.append(row)
                filtered = result
            else:
                result = []
                for row in filtered:
                    if all(
                        ci not in self._col_filters or
                        (ci < len(row) and row[ci] in self._col_filters[ci])
                        for ci in self._col_filters
                    ):
                        result.append(row)
                filtered = result

        self._filtered = filtered
        self._refresh_tree()

    def _refresh_tree(self):
        self._tree.delete(*self._tree.get_children())

        if self._buffer_view:
            self._refresh_buffer_tree()
            return

        if self._active_preset:
            self._refresh_preset_tree()
            return

        n = len(self._headers)
        for idx, row in enumerate(self._filtered):
            padded = [f"  {v}" for v in (row + [""] * n)[:n]]
            tag = "even" if idx % 2 == 0 else "odd"
            self._tree.insert("", "end", values=padded, tags=(tag,))

        self._tree.tag_configure("even", background=ROW_EVEN)
        self._tree.tag_configure("odd",  background=ROW_ODD)

        total = len(self._raw_data)
        shown = len(self._filtered)
        self._rows_var.set(f"Rows: {shown}" + (f" / {total}" if shown != total else ""))
        self._cols_var.set(f"Cols: {n}" if n else "")
        self._status_var.set(
            f"{shown} row{'s' if shown != 1 else ''} shown" if self._headers else
            "Open a CSV file to begin")
        self._update_heading_indicators()

    def _refresh_preset_tree(self):
        preset = self._active_preset
        specs = self._resolve_preset(preset)
        n = len(specs)
        view_rows = self._make_view_rows(self._filtered, specs)

        group_by = preset.get("group_by")
        group_col = next((i for i, (d, _) in enumerate(specs) if d == group_by), None)

        groups: dict = {}
        order: list = []
        for vrow in view_rows:
            key = vrow[group_col].strip() if group_col is not None and group_col < len(vrow) else ""
            if key not in groups:
                groups[key] = []
                order.append(key)
            groups[key].append(vrow)

        self._tree.tag_configure("even",  background=ROW_EVEN)
        self._tree.tag_configure("odd",   background=ROW_ODD)
        self._tree.tag_configure("group", background=GROUP_BG, foreground=ACCENT,
                                 font=FONT_BOLD)

        row_idx = 0
        for key in order:
            if group_col is not None:
                group_vals = [""] * n
                group_vals[group_col] = f"  {key}"
                self._tree.insert("", "end", values=group_vals, tags=("group",))
            for vrow in groups[key]:
                padded = [f"  {v}" for v in (vrow + [""] * n)[:n]]
                tag = "even" if row_idx % 2 == 0 else "odd"
                self._tree.insert("", "end", values=padded, tags=(tag,))
                row_idx += 1

        total = len(self._raw_data)
        shown = len(self._filtered)
        self._rows_var.set(f"Rows: {shown}" + (f" / {total}" if shown != total else ""))
        self._cols_var.set(f"Cols: {n}  ·  preset")
        self._status_var.set(
            f"{shown} row{'s' if shown != 1 else ''} shown  ·  {preset['label']}")
        self._update_heading_indicators()

    # ── Sort ───────────────────────────────────────────────────────────────────
    def _sort_by(self, col_idx: int):
        if self._sort_col == col_idx:
            self._sort_asc = not self._sort_asc
        else:
            self._sort_col = col_idx
            self._sort_asc = True

        if self._active_preset:
            specs = self._resolve_preset(self._active_preset)
            view_rows = self._make_view_rows(self._filtered, specs)

            def vkey(pair):
                val = pair[0][col_idx] if col_idx < len(pair[0]) else ""
                cleaned = val.rstrip("%").replace("$", "").replace(",", "").strip()
                try:
                    return (0, float(cleaned))
                except ValueError:
                    return (1, val.lower())

            paired = sorted(zip(view_rows, self._filtered), key=vkey,
                            reverse=not self._sort_asc)
            self._filtered = [orig for _, orig in paired]
            self._refresh_tree()
            return

        def key(row):
            val = row[col_idx] if col_idx < len(row) else ""
            try:
                return (0, float(val))
            except ValueError:
                return (1, val.lower())

        self._filtered.sort(key=key, reverse=not self._sort_asc)
        self._refresh_tree()

    # ── Buffer ─────────────────────────────────────────────────────────────────
    def _is_merge_file(self) -> bool:
        if len(self._headers) != len(MERGE_HEADERS):
            return False
        return all(a.strip().lower() == b.lower()
                   for a, b in zip(self._headers, MERGE_HEADERS))

    def _append_to_buffer(self):
        if not self._filtered:
            messagebox.showinfo("Merge", "No data to add. Load and filter a file first.")
            return

        try:
            file_date = datetime.datetime.fromtimestamp(
                os.path.getmtime(self._filepath)).strftime("%Y-%m-%d")
        except Exception:
            file_date = ""

        # Build the list of new rows to add
        if self._is_merge_file():
            n = len(MERGE_HEADERS)
            new_rows = [(list(row) + [""] * n)[:n] for row in self._filtered]
        else:
            specs = self._resolve_preset(_PRESET_MERGE)
            # specs indices: 0=Start Date, 1=End Date, 2=Campaign, 3=Impressions,
            #                4=Clicks, 5=Spend, 6=Sales, 7=Orders, 8=CTR,
            #                9=CVR, 10=CPC, 11=ACOS
            view_rows = self._make_view_rows(self._filtered, specs)
            new_rows = []
            for vrow in view_rows:
                def v(i, _r=vrow): return _r[i] if i < len(_r) else ""
                new_rows.append([
                    file_date,
                    v(2),
                    _make_period(v(0), v(1)),
                    v(3), v(4), v(5), v(6), v(7), v(8), v(9), v(10), v(11),
                ])

        # Align new rows into the buffer grouped by campaign (index 1)
        new_by_campaign: Dict[str, list] = {}
        new_order: List[str] = []
        for row in new_rows:
            c = row[1]
            if c not in new_by_campaign:
                new_by_campaign[c] = []
                new_order.append(c)
            new_by_campaign[c].append(row)

        existing_by_campaign: Dict[str, list] = {}
        existing_order: List[str] = []
        for row in self._buffer:
            c = row[1]
            if c not in existing_by_campaign:
                existing_by_campaign[c] = []
                existing_order.append(c)
            existing_by_campaign[c].append(row)

        result = []
        for c in existing_order:
            result.extend(existing_by_campaign[c])
            if c in new_by_campaign:
                result.extend(new_by_campaign[c])
        for c in new_order:
            if c not in existing_by_campaign:
                result.extend(new_by_campaign[c])

        # Drop rows with no campaign name
        result = [r for r in result if r[1].strip()]
        self._buffer = result

        added = len(new_rows)
        self._buf_count_var.set(f"{len(self._buffer)} rows")
        messagebox.showinfo("Merge",
            f"Added {added} row{'s' if added != 1 else ''} to merge.\n"
            f"Total: {len(self._buffer)} rows.")

    def _toggle_buffer_view(self):
        self._buffer_view = not self._buffer_view
        if self._buffer_view:
            self._buf_view_btn.configure(text="View Current", style="Active.TButton")
        else:
            self._buf_view_btn.configure(text="View Merge",  style="Ghost.TButton")
        self._build_table()
        if self._buffer_view:
            self._refresh_buffer_tree()
        else:
            self._apply_filter()

    def _refresh_buffer_tree(self):
        n = len(MERGE_HEADERS)
        self._tree.tag_configure("even",      background=ROW_EVEN)
        self._tree.tag_configure("odd",       background=ROW_ODD)
        self._tree.tag_configure("separator", background=BG)

        idx = 0
        last_campaign = None
        for row in self._buffer:
            campaign = row[1]
            if last_campaign is not None and campaign != last_campaign:
                self._tree.insert("", "end", values=[""] * n, tags=("separator",))
            padded = [f"  {v}" for v in (list(row) + [""] * n)[:n]]
            tag = "even" if idx % 2 == 0 else "odd"
            self._tree.insert("", "end", values=padded, tags=(tag,))
            last_campaign = campaign
            idx += 1

        total = len(self._buffer)
        self._rows_var.set(f"Rows: {total}")
        self._cols_var.set(f"Cols: {n}  ·  merge")
        self._status_var.set(f"{total} row{'s' if total != 1 else ''} in merge")

    def _clear_buffer(self):
        if self._buffer and not messagebox.askyesno(
                "Clear Merge", f"Remove all {len(self._buffer)} rows from the merge?"):
            return
        self._buffer.clear()
        self._buf_count_var.set("0 rows")
        if self._buffer_view:
            self._refresh_buffer_tree()

    def _export_buffer(self):
        if not self._buffer:
            messagebox.showinfo("Export Merge", "Buffer is empty.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
            title="Export Merge")
        if not path:
            return
        try:
            rows_with_separators = [MERGE_HEADERS]
            last_campaign = None
            empty = [""] * len(MERGE_HEADERS)
            for row in self._buffer:
                if last_campaign is not None and row[1] != last_campaign:
                    rows_with_separators.append(empty)
                rows_with_separators.append(row)
                last_campaign = row[1]
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                csv.writer(f).writerows(rows_with_separators)
            messagebox.showinfo("Exported",
                f"Saved {len(self._buffer)} rows to:\n{path}")
        except Exception as exc:
            messagebox.showerror("Export failed", str(exc))

    def _show_about(self):
        win = tk.Toplevel(self)
        win.title("About CSV Viewer")
        win.configure(bg=SURFACE)
        win.resizable(False, False)
        win.grab_set()

        tk.Label(win, text="CSV Viewer", bg=SURFACE, fg=TEXT,
                 font=FONT_TITLE).pack(padx=32, pady=(24, 4))
        tk.Label(win, text=f"Version {VERSION}", bg=SURFACE, fg=TEXT_DIM,
                 font=FONT_UI).pack()
        tk.Label(win, text="Click 'Check for Updates' to download the latest version.",
                 bg=SURFACE, fg=TEXT_DIM, font=FONT_UI,
                 wraplength=280, justify="center").pack(padx=24, pady=(10, 20))

        btn_row = tk.Frame(win, bg=SURFACE)
        btn_row.pack(pady=(0, 24))
        ttk.Button(btn_row, text="Check for Updates", style="Accent.TButton",
                   command=lambda: [win.destroy(), self._check_for_updates()]).pack(side="left", padx=(0, 8))
        ttk.Button(btn_row, text="Close", style="Ghost.TButton",
                   command=win.destroy).pack(side="left")

        win.update_idletasks()
        x = self.winfo_x() + (self.winfo_width()  - win.winfo_width())  // 2
        y = self.winfo_y() + (self.winfo_height() - win.winfo_height()) // 2
        win.geometry(f"+{x}+{y}")

    def _check_for_updates(self):
        if not UPDATE_URL:
            messagebox.showinfo("Check for Updates",
                "No update URL configured.\nSet UPDATE_URL at the top of CSV.py to enable.")
            return

        def _fetch():
            try:
                with urllib.request.urlopen(UPDATE_URL, timeout=10) as resp:
                    remote_src = resp.read().decode("utf-8")
                m = re.search(r'^VERSION\s*=\s*["\'](.+?)["\']', remote_src, re.MULTILINE)
                if not m:
                    self.after(0, lambda: messagebox.showerror("Update", "Could not read remote version."))
                    return
                remote_ver = m.group(1)
                if remote_ver == VERSION:
                    self.after(0, lambda: messagebox.showinfo("Up to Date",
                        f"You're already on the latest version ({VERSION})."))
                    return

                def _offer():
                    if messagebox.askyesno("Update Available",
                            f"Version {remote_ver} is available (you have {VERSION}).\n\nUpdate and restart now?"):
                        tmp = __file__ + ".new"
                        with open(tmp, "w", encoding="utf-8") as f:
                            f.write(remote_src)
                        os.replace(tmp, __file__)
                        subprocess.Popen([sys.executable, __file__])
                        self.destroy()

                self.after(0, _offer)
            except Exception as exc:
                self.after(0, lambda: messagebox.showerror("Update Failed", str(exc)))

        threading.Thread(target=_fetch, daemon=True).start()

    def _on_select(self, _=None):
        n = len(self._tree.selection())
        self._sel_var.set(f"{n} selected" if n > 1 else "")


if __name__ == "__main__":
    app = CSVViewer()
    app.mainloop()

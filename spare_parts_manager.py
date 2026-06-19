"""
Spare Parts Manager
====================
A simple, elegant desktop application for managing spare parts inventory
for vehicles and machinery used in construction and stone crusher plants.

- Built with Python's built-in Tkinter (no Flask, no web server, no internet needed)
- All data is stored locally in a file called "spare_parts_data.db" next to this program
- Employees can add / edit / delete stock entries through a simple form
- Managers can open the same program to view a Stock Summary and export
  everything to Excel (.xlsx) or PDF (.pdf) with one click

Author: Generated for Deepak / VecnaFox
"""

import os
import sys
import sqlite3
from datetime import datetime

import tkinter as tk
from tkinter import ttk, messagebox, filedialog

# ---------------------------------------------------------------------------
# Optional libraries used only for exporting reports.
# The app still runs without them, but Export buttons will explain
# what to install if they are missing.
# ---------------------------------------------------------------------------
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    from reportlab.lib import colors as rl_colors
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib.units import mm
    from reportlab.platypus import (
        SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
    )
    from reportlab.lib.styles import getSampleStyleSheet
    HAS_REPORTLAB = True
except ImportError:
    HAS_REPORTLAB = False


# ---------------------------------------------------------------------------
# Paths & constants
# ---------------------------------------------------------------------------
if getattr(sys, "frozen", False):
    # Running as a bundled .exe (PyInstaller)
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DB_FILE = os.path.join(BASE_DIR, "spare_parts_data.db")

COLORS = {
    "bg": "#eef2f6",
    "panel": "#ffffff",
    "primary": "#1f3a5f",
    "primary_dark": "#152a44",
    "accent": "#2e8b8b",
    "accent_dark": "#1f6e6e",
    "danger": "#c0392b",
    "danger_dark": "#9c2c1f",
    "text": "#2c3e50",
    "muted": "#6b7c93",
    "row_alt": "#f4f8fb",
    "header_fg": "#ffffff",
}

# Default list of machines commonly found at construction / crusher sites.
# Employees can still type any other machine name they like.
MACHINE_LIST = [
    "Stone Crusher", "Jaw Crusher", "Cone Crusher", "Vibrating Screen",
    "Conveyor Belt", "Excavator", "JCB / Backhoe Loader", "Wheel Loader",
    "Tipper Truck", "Dumper", "Bulldozer", "Generator", "Compressor",
    "Water Tanker", "Drilling Machine", "Other / Custom",
]

# The 7 storage rooms. Every entry must say which room the part is kept in.
ROOM_LIST = [str(n) for n in range(1, 8)]

# Field definitions: (db_column, label, kind)
#   kind: "date", "text", "combo", "room", "number"
FIELDS = [
    ("room_no",              "Room No. (1-7)",          "room"),
    ("issue_date",          "Issue Date (DD-MM-YYYY)",  "date"),
    ("part_name",           "Part Name",                "text"),
    ("machine_name",        "Machine Name",             "combo"),
    ("compatible_machine",  "Compatible Machine(s)",    "text"),
    ("supplier_name",       "Supplier Name",            "text"),
    ("opening_balance",     "Opening Balance",          "number"),
    ("restock",             "Restock Qty (In)",         "number"),
    ("stock_issued",        "Stock Issued (Out)",       "number"),
    ("closing_balance",     "Closing Balance",          "number"),
    ("expenses",            "Expenses (Rs.)",           "number"),
]

# Columns shown in the ledger table (id is hidden, used internally)
LEDGER_COLUMNS = [
    ("id", "ID", 40),
    ("room_no", "Room", 55),
    ("issue_date", "Date", 90),
    ("part_name", "Part Name", 150),
    ("machine_name", "Machine Name", 150),
    ("compatible_machine", "Compatible Machine", 160),
    ("supplier_name", "Supplier Name", 130),
    ("opening_balance", "Opening Bal.", 90),
    ("restock", "Restock", 80),
    ("stock_issued", "Issued", 80),
    ("closing_balance", "Closing Bal.", 90),
    ("expenses", "Expenses (Rs.)", 100),
]

SUMMARY_COLUMNS = [
    ("room_no", "Room", 60),
    ("part_name", "Part Name", 170),
    ("machine_name", "Machine Name", 160),
    ("compatible_machine", "Compatible Machine", 180),
    ("supplier_name", "Supplier Name", 150),
    ("total_restock", "Total Restocked", 110),
    ("total_issued", "Total Issued", 110),
    ("current_balance", "Current Stock", 110),
    ("total_expenses", "Total Expenses (Rs.)", 130),
]


# ---------------------------------------------------------------------------
# Main application
# ---------------------------------------------------------------------------
class SparePartsApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Spare Parts Manager - Construction & Crusher Plant")
        self.geometry("1320x760")
        self.minsize(1080, 640)
        self.configure(bg=COLORS["bg"])

        self.selected_id = None  # currently selected ledger row id (for edit/delete)

        self._init_db()
        self._init_style()
        self._build_ui()
        self.refresh_all()

    # ------------------------------------------------------------------
    # Database
    # ------------------------------------------------------------------
    def _init_db(self):
        self.conn = sqlite3.connect(DB_FILE)
        self.conn.execute("""
            CREATE TABLE IF NOT EXISTS inventory (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                room_no TEXT DEFAULT '1',
                issue_date TEXT,
                part_name TEXT,
                machine_name TEXT,
                compatible_machine TEXT,
                supplier_name TEXT,
                opening_balance REAL DEFAULT 0,
                restock REAL DEFAULT 0,
                stock_issued REAL DEFAULT 0,
                closing_balance REAL DEFAULT 0,
                expenses REAL DEFAULT 0
            )
        """)
        # If an older version of this app created the database without a
        # "room_no" column, add it now so existing data keeps working.
        existing_cols = [row[1] for row in self.conn.execute("PRAGMA table_info(inventory)")]
        if "room_no" not in existing_cols:
            self.conn.execute("ALTER TABLE inventory ADD COLUMN room_no TEXT DEFAULT '1'")
            self.conn.execute("UPDATE inventory SET room_no = '1' WHERE room_no IS NULL")
        self.conn.commit()

    # ------------------------------------------------------------------
    # Styling
    # ------------------------------------------------------------------
    def _init_style(self):
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(".", font=("Segoe UI", 10), background=COLORS["bg"])

        style.configure("Header.TFrame", background=COLORS["primary"])
        style.configure(
            "Header.TLabel",
            background=COLORS["primary"],
            foreground=COLORS["header_fg"],
            font=("Segoe UI", 16, "bold"),
        )
        style.configure(
            "SubHeader.TLabel",
            background=COLORS["primary"],
            foreground="#cfe3e3",
            font=("Segoe UI", 9),
        )

        style.configure("Card.TFrame", background=COLORS["panel"])
        style.configure("App.TFrame", background=COLORS["bg"])

        style.configure("Section.TLabel", background=COLORS["panel"],
                         foreground=COLORS["primary"], font=("Segoe UI", 11, "bold"))
        style.configure("Field.TLabel", background=COLORS["panel"],
                         foreground=COLORS["text"], font=("Segoe UI", 9, "bold"))
        style.configure("Muted.TLabel", background=COLORS["bg"],
                         foreground=COLORS["muted"], font=("Segoe UI", 9))
        style.configure("Summary.TLabel", background=COLORS["bg"],
                         foreground=COLORS["primary"], font=("Segoe UI", 10, "bold"))

        style.configure(
            "Accent.TButton",
            background=COLORS["accent"], foreground="#ffffff",
            font=("Segoe UI", 10, "bold"), padding=8, borderwidth=0,
        )
        style.map("Accent.TButton", background=[("active", COLORS["accent_dark"])])

        style.configure(
            "Primary.TButton",
            background=COLORS["primary"], foreground="#ffffff",
            font=("Segoe UI", 10, "bold"), padding=8, borderwidth=0,
        )
        style.map("Primary.TButton", background=[("active", COLORS["primary_dark"])])

        style.configure(
            "Danger.TButton",
            background=COLORS["danger"], foreground="#ffffff",
            font=("Segoe UI", 10, "bold"), padding=8, borderwidth=0,
        )
        style.map("Danger.TButton", background=[("active", COLORS["danger_dark"])])

        style.configure(
            "Flat.TButton",
            background="#dde6ee", foreground=COLORS["text"],
            font=("Segoe UI", 10), padding=8, borderwidth=0,
        )
        style.map("Flat.TButton", background=[("active", "#c7d4e1")])

        style.configure(
            "Treeview",
            background="#ffffff", fieldbackground="#ffffff",
            foreground=COLORS["text"], rowheight=26,
            font=("Segoe UI", 9), borderwidth=0,
        )
        style.configure(
            "Treeview.Heading",
            background=COLORS["primary"], foreground="#ffffff",
            font=("Segoe UI", 9, "bold"), padding=6,
        )
        style.map("Treeview.Heading", background=[("active", COLORS["primary_dark"])])
        style.map("Treeview", background=[("selected", COLORS["accent"])],
                  foreground=[("selected", "#ffffff")])

        style.configure("TNotebook", background=COLORS["bg"], borderwidth=0)
        style.configure("TNotebook.Tab", font=("Segoe UI", 10, "bold"),
                         padding=(16, 8), background="#dde6ee",
                         foreground=COLORS["text"])
        style.map("TNotebook.Tab",
                  background=[("selected", COLORS["panel"])],
                  foreground=[("selected", COLORS["primary"])])

    # ------------------------------------------------------------------
    # UI construction
    # ------------------------------------------------------------------
    def _build_ui(self):
        # ---- Header bar -----------------------------------------------
        header = ttk.Frame(self, style="Header.TFrame")
        header.pack(fill="x")
        inner = ttk.Frame(header, style="Header.TFrame")
        inner.pack(fill="x", padx=20, pady=12)
        ttk.Label(inner, text="Spare Parts Manager",
                  style="Header.TLabel").pack(anchor="w")
        ttk.Label(
            inner,
            text="Construction & Stone Crusher Plant  |  Vehicles & Machinery Inventory  "
                 "|  All data saved on this computer",
            style="SubHeader.TLabel",
        ).pack(anchor="w", pady=(2, 0))

        # ---- Notebook (tabs) -------------------------------------------
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=14, pady=14)

        self.entry_tab = ttk.Frame(self.notebook, style="App.TFrame")
        self.summary_tab = ttk.Frame(self.notebook, style="App.TFrame")
        self.notebook.add(self.entry_tab, text="  Entry & Ledger  ")
        self.notebook.add(self.summary_tab, text="  Stock Summary & Room Search  ")

        self._build_entry_tab(self.entry_tab)
        self._build_summary_tab(self.summary_tab)

        # ---- Status bar --------------------------------------------------
        self.status_var = tk.StringVar(value="Ready.")
        status = tk.Label(
            self, textvariable=self.status_var, anchor="w",
            background=COLORS["primary"], foreground="#ffffff",
            font=("Segoe UI", 9), padx=12, pady=4,
        )
        status.pack(fill="x", side="bottom")

    # ------------------------------------------------------------------
    # TAB 1: Entry & Ledger
    # ------------------------------------------------------------------
    def _build_entry_tab(self, parent):
        parent.columnconfigure(0, weight=0)
        parent.columnconfigure(1, weight=1)
        parent.rowconfigure(0, weight=1)

        # ---- Left: form card --------------------------------------------
        form_card = ttk.Frame(parent, style="Card.TFrame", padding=16)
        form_card.grid(row=0, column=0, sticky="ns", padx=(0, 14))

        ttk.Label(form_card, text="Add / Edit Stock Entry",
                  style="Section.TLabel").grid(
            row=0, column=0, columnspan=2, sticky="w", pady=(0, 10))

        self.vars = {}
        self.widgets = {}

        for i, (key, label, kind) in enumerate(FIELDS, start=1):
            ttk.Label(form_card, text=label, style="Field.TLabel").grid(
                row=i, column=0, sticky="w", pady=4, padx=(0, 8))

            var = tk.StringVar()
            self.vars[key] = var

            if kind == "combo":
                widget = ttk.Combobox(
                    form_card, textvariable=var, values=MACHINE_LIST,
                    width=24, font=("Segoe UI", 10),
                )
            elif kind == "room":
                widget = ttk.Combobox(
                    form_card, textvariable=var, values=ROOM_LIST,
                    width=24, font=("Segoe UI", 10), state="readonly",
                )
            else:
                widget = ttk.Entry(form_card, textvariable=var,
                                    width=26, font=("Segoe UI", 10))

            widget.grid(row=i, column=1, sticky="ew", pady=4)
            self.widgets[key] = widget

        form_card.columnconfigure(1, weight=1)

        # Auto-calc closing balance whenever opening / restock / issued change
        for key in ("opening_balance", "restock", "stock_issued"):
            self.vars[key].trace_add("write", self._auto_calc_closing)

        # Whenever Room, Part Name or Machine Name change, automatically
        # pull in the latest closing balance for that part in that room
        # and use it as today's Opening Balance (a running stock ledger).
        self.widgets["room_no"].bind("<<ComboboxSelected>>", self._load_current_balance)
        self.widgets["part_name"].bind("<FocusOut>", self._load_current_balance)
        self.widgets["machine_name"].bind("<<ComboboxSelected>>", self._load_current_balance)
        self.widgets["machine_name"].bind("<FocusOut>", self._load_current_balance)

        # Default values
        self.vars["issue_date"].set(datetime.now().strftime("%d-%m-%Y"))
        self.vars["room_no"].set(ROOM_LIST[0])

        # Live indicator showing the current stock found for this part/room
        self.stock_hint_var = tk.StringVar(value="")
        ttk.Label(form_card, textvariable=self.stock_hint_var, style="Muted.TLabel",
                  background=COLORS["panel"], foreground=COLORS["accent_dark"],
                  justify="left", wraplength=240, font=("Segoe UI", 9, "bold")).grid(
            row=len(FIELDS) + 1, column=0, columnspan=2, sticky="w", pady=(6, 0))


        # Buttons row
        btn_row = len(FIELDS) + 2
        btn_frame = ttk.Frame(form_card, style="Card.TFrame")
        btn_frame.grid(row=btn_row, column=0, columnspan=2, sticky="ew", pady=(14, 0))
        btn_frame.columnconfigure((0, 1), weight=1)

        ttk.Button(btn_frame, text="Add New Entry", style="Accent.TButton",
                   command=self.add_entry).grid(row=0, column=0, columnspan=2,
                                                 sticky="ew", pady=(0, 6))
        ttk.Button(btn_frame, text="Update Selected", style="Primary.TButton",
                   command=self.update_entry).grid(row=1, column=0, sticky="ew",
                                                     padx=(0, 4), pady=4)
        ttk.Button(btn_frame, text="Delete Selected", style="Danger.TButton",
                   command=self.delete_entry).grid(row=1, column=1, sticky="ew",
                                                     padx=(4, 0), pady=4)
        ttk.Button(btn_frame, text="Clear Form", style="Flat.TButton",
                   command=self.clear_form).grid(row=2, column=0, columnspan=2,
                                                   sticky="ew", pady=(4, 0))

        hint = ("Tip: Click any row in the table to load it here for editing.\n\n"
                "Pick the Room (1-7) where this part is stored, then type the "
                "Part Name and Machine Name. If this part already has stock in "
                "that room, its Opening Balance is filled in automatically from "
                "the last record.\n\n"
                "Closing Balance = Opening Balance + Restock - Stock Issued "
                "(auto-calculated, but you can still type your own value).")
        ttk.Label(form_card, text=hint, style="Muted.TLabel", background=COLORS["panel"],
                  justify="left", wraplength=240).grid(
            row=btn_row + 1, column=0, columnspan=2, sticky="w", pady=(12, 0))

        # ---- Right: search + table ---------------------------------------
        right = ttk.Frame(parent, style="App.TFrame")
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)
        right.rowconfigure(2, weight=1)

        # Search bar
        search_frame = ttk.Frame(right, style="App.TFrame")
        search_frame.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        ttk.Label(search_frame, text="Search:", style="Summary.TLabel").pack(side="left")
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *a: self.load_ledger())
        search_entry = ttk.Entry(search_frame, textvariable=self.search_var,
                                  font=("Segoe UI", 10), width=40)
        search_entry.pack(side="left", padx=8)
        ttk.Label(search_frame,
                  text="(search by part name, machine, room no., supplier or compatible machine)",
                  style="Muted.TLabel").pack(side="left")

        # Ledger table card
        table_card = ttk.Frame(right, style="Card.TFrame", padding=10)
        table_card.grid(row=2, column=0, sticky="nsew")
        table_card.columnconfigure(0, weight=1)
        table_card.rowconfigure(0, weight=1)

        self.ledger_tree = self._make_tree(table_card, LEDGER_COLUMNS)
        self.ledger_tree.bind("<<TreeviewSelect>>", self._on_ledger_select)

        # Export buttons + summary line
        bottom = ttk.Frame(right, style="App.TFrame")
        bottom.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        bottom.columnconfigure(0, weight=1)

        self.ledger_summary_var = tk.StringVar(value="")
        ttk.Label(bottom, textvariable=self.ledger_summary_var,
                  style="Summary.TLabel").pack(side="left")

        export_frame = ttk.Frame(bottom, style="App.TFrame")
        export_frame.pack(side="right")
        ttk.Button(export_frame, text="Export to Excel", style="Accent.TButton",
                   command=self.export_excel).pack(side="left", padx=4)
        ttk.Button(export_frame, text="Export to PDF", style="Primary.TButton",
                   command=self.export_pdf).pack(side="left", padx=4)

    # ------------------------------------------------------------------
    # TAB 2: Stock Summary & Room Search
    # ------------------------------------------------------------------
    def _build_summary_tab(self, parent):
        parent.columnconfigure(0, weight=1)
        parent.rowconfigure(2, weight=1)

        ttk.Label(
            parent,
            text="Find any spare part and check which Room it is stored in and "
                 "how much stock is currently available. This view is grouped by "
                 "Room + Part + Machine, based on all entries recorded in the "
                 "Entry & Ledger tab.",
            style="Muted.TLabel", wraplength=1100, justify="left",
        ).grid(row=0, column=0, sticky="w", pady=(0, 8))

        # ---- Filter bar -----------------------------------------------
        filter_frame = ttk.Frame(parent, style="App.TFrame")
        filter_frame.grid(row=1, column=0, sticky="ew", pady=(0, 8))

        ttk.Label(filter_frame, text="Room:", style="Summary.TLabel").pack(side="left")
        self.room_filter_var = tk.StringVar(value="All Rooms")
        room_combo = ttk.Combobox(
            filter_frame, textvariable=self.room_filter_var,
            values=["All Rooms"] + ROOM_LIST, state="readonly", width=12,
        )
        room_combo.pack(side="left", padx=(8, 20))
        room_combo.bind("<<ComboboxSelected>>", lambda e: self.load_summary())

        ttk.Label(filter_frame, text="Search Part / Machine / Supplier:",
                  style="Summary.TLabel").pack(side="left")
        self.summary_search_var = tk.StringVar()
        self.summary_search_var.trace_add("write", lambda *a: self.load_summary())
        ttk.Entry(filter_frame, textvariable=self.summary_search_var,
                  font=("Segoe UI", 10), width=35).pack(side="left", padx=8)

        ttk.Button(filter_frame, text="Clear Filters", style="Flat.TButton",
                   command=self._clear_summary_filters).pack(side="left", padx=8)

        # ---- Table -------------------------------------------------------
        table_card = ttk.Frame(parent, style="Card.TFrame", padding=10)
        table_card.grid(row=2, column=0, sticky="nsew")
        table_card.columnconfigure(0, weight=1)
        table_card.rowconfigure(0, weight=1)

        self.summary_tree = self._make_tree(table_card, SUMMARY_COLUMNS)

        bottom = ttk.Frame(parent, style="App.TFrame")
        bottom.grid(row=3, column=0, sticky="ew", pady=(10, 0))
        bottom.columnconfigure(0, weight=1)

        self.summary_totals_var = tk.StringVar(value="")
        ttk.Label(bottom, textvariable=self.summary_totals_var,
                  style="Summary.TLabel").pack(side="left")

        export_frame = ttk.Frame(bottom, style="App.TFrame")
        export_frame.pack(side="right")
        ttk.Button(export_frame, text="Refresh", style="Flat.TButton",
                   command=self.refresh_all).pack(side="left", padx=4)
        ttk.Button(export_frame, text="Export to Excel", style="Accent.TButton",
                   command=self.export_excel).pack(side="left", padx=4)
        ttk.Button(export_frame, text="Export to PDF", style="Primary.TButton",
                   command=self.export_pdf).pack(side="left", padx=4)

    def _clear_summary_filters(self):
        self.room_filter_var.set("All Rooms")
        self.summary_search_var.set("")
        self.load_summary()

    # ------------------------------------------------------------------
    # Helper: build a styled Treeview with scrollbars
    # ------------------------------------------------------------------
    def _make_tree(self, parent, columns):
        col_ids = [c[0] for c in columns]
        tree = ttk.Treeview(parent, columns=col_ids, show="headings", height=18)

        for key, label, width in columns:
            anchor = "w" if key in (
                "part_name", "machine_name", "compatible_machine",
                "supplier_name", "issue_date"
            ) else "e"
            tree.heading(key, text=label)
            tree.column(key, width=width, anchor=anchor, stretch=True)

        if "id" in col_ids:
            tree.column("id", width=0, stretch=False)
            tree.heading("id", text="")

        vsb = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(parent, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        tree.tag_configure("oddrow", background=COLORS["row_alt"])
        tree.tag_configure("evenrow", background="#ffffff")

        return tree

    # ------------------------------------------------------------------
    # Validation helpers
    # ------------------------------------------------------------------
    @staticmethod
    def _to_float(value, field_label):
        value = (value or "").strip()
        if value == "":
            return 0.0
        try:
            return float(value)
        except ValueError:
            raise ValueError(f"'{field_label}' must be a number. You typed: '{value}'")

    @staticmethod
    def _validate_date(value):
        value = (value or "").strip()
        if value == "":
            raise ValueError("Issue Date cannot be empty.")
        # Accept DD-MM-YYYY or DD/MM/YYYY, normalize to DD-MM-YYYY
        for sep in ("-", "/", "."):
            parts = value.split(sep)
            if len(parts) == 3:
                try:
                    d, m, y = (p.strip() for p in parts)
                    datetime(int(y), int(m), int(d))
                    return f"{int(d):02d}-{int(m):02d}-{int(y):04d}"
                except ValueError:
                    raise ValueError(
                        "Issue Date is not a valid date.\n"
                        "Please use the format DD-MM-YYYY, e.g. 14-06-2026"
                    )
        raise ValueError(
            "Issue Date format not recognised.\n"
            "Please use the format DD-MM-YYYY, e.g. 14-06-2026"
        )

    def _auto_calc_closing(self, *_args):
        try:
            opening = self._to_float(self.vars["opening_balance"].get(), "Opening Balance")
            restock = self._to_float(self.vars["restock"].get(), "Restock")
            issued = self._to_float(self.vars["stock_issued"].get(), "Stock Issued")
            closing = opening + restock - issued
            # Avoid -0.0 display and trim trailing .0
            self.vars["closing_balance"].set(self._fmt_num(closing))
        except ValueError:
            # While the user is mid-typing an invalid number, just skip auto-calc
            pass

    def _load_current_balance(self, *_args):
        """When Room + Part Name + Machine Name are filled in, fetch the most
        recent Closing Balance for that exact combination and use it as the
        Opening Balance for this new entry. This keeps stock running as a
        continuous ledger instead of resetting each time.

        Only applies when adding a NEW entry (not while editing an existing
        row, so we don't overwrite values you're correcting)."""
        if self.selected_id is not None:
            return

        room = self.vars["room_no"].get().strip()
        part = self.vars["part_name"].get().strip()
        machine = self.vars["machine_name"].get().strip()
        if not (room and part and machine):
            return

        row = self.conn.execute(
            "SELECT closing_balance FROM inventory "
            "WHERE room_no = ? AND part_name = ? AND machine_name = ? "
            "ORDER BY id DESC LIMIT 1",
            (room, part, machine),
        ).fetchone()

        if row is not None:
            current = row[0]
            self.vars["opening_balance"].set(self._fmt_num(current))
            self.stock_hint_var.set(
                f"Found existing stock: {self._fmt_num(current)} units of "
                f"'{part}' in Room {room}.\nOpening Balance set automatically."
            )
        else:
            self.stock_hint_var.set(
                f"No previous record for '{part}' in Room {room}.\n"
                f"This will be treated as a NEW item - please enter the "
                f"starting Opening Balance manually."
            )
        # Recalculate closing balance with the (possibly new) opening balance
        self._auto_calc_closing()


    @staticmethod
    def _fmt_num(value):
        if value == int(value):
            return str(int(value))
        return f"{value:.2f}"

    def _collect_form_values(self):
        """Validate and return a dict of values ready for the database."""
        data = {}
        data["room_no"] = self.vars["room_no"].get().strip()
        data["issue_date"] = self._validate_date(self.vars["issue_date"].get())
        data["part_name"] = self.vars["part_name"].get().strip()
        data["machine_name"] = self.vars["machine_name"].get().strip()
        data["compatible_machine"] = self.vars["compatible_machine"].get().strip()
        data["supplier_name"] = self.vars["supplier_name"].get().strip()

        if data["room_no"] not in ROOM_LIST:
            raise ValueError("Please select a Room No. between 1 and 7.")
        if not data["part_name"]:
            raise ValueError("Part Name cannot be empty.")
        if not data["machine_name"]:
            raise ValueError("Machine Name cannot be empty.")

        data["opening_balance"] = self._to_float(self.vars["opening_balance"].get(), "Opening Balance")
        data["restock"] = self._to_float(self.vars["restock"].get(), "Restock Qty")
        data["stock_issued"] = self._to_float(self.vars["stock_issued"].get(), "Stock Issued")
        data["closing_balance"] = self._to_float(self.vars["closing_balance"].get(), "Closing Balance")
        data["expenses"] = self._to_float(self.vars["expenses"].get(), "Expenses")
        return data

    # ------------------------------------------------------------------
    # CRUD actions
    # ------------------------------------------------------------------
    def add_entry(self):
        try:
            data = self._collect_form_values()
        except ValueError as e:
            messagebox.showerror("Please check your entry", str(e))
            return

        cols = ", ".join(data.keys())
        placeholders = ", ".join("?" for _ in data)
        self.conn.execute(
            f"INSERT INTO inventory ({cols}) VALUES ({placeholders})",
            tuple(data.values()),
        )
        self.conn.commit()
        self.status_var.set(f"Added entry for '{data['part_name']}' on {data['issue_date']}.")
        self.clear_form()
        self.refresh_all()

    def update_entry(self):
        if self.selected_id is None:
            messagebox.showinfo("No row selected",
                                 "Please click a row in the table first, then "
                                 "edit the fields and press 'Update Selected'.")
            return
        try:
            data = self._collect_form_values()
        except ValueError as e:
            messagebox.showerror("Please check your entry", str(e))
            return

        set_clause = ", ".join(f"{k} = ?" for k in data.keys())
        self.conn.execute(
            f"UPDATE inventory SET {set_clause} WHERE id = ?",
            tuple(data.values()) + (self.selected_id,),
        )
        self.conn.commit()
        self.status_var.set(f"Updated entry #{self.selected_id}.")
        self.clear_form()
        self.refresh_all()

    def delete_entry(self):
        if self.selected_id is None:
            messagebox.showinfo("No row selected",
                                 "Please click a row in the table first to select "
                                 "the entry you want to delete.")
            return
        if not messagebox.askyesno("Confirm delete",
                                    "Are you sure you want to delete this entry? "
                                    "This cannot be undone."):
            return
        self.conn.execute("DELETE FROM inventory WHERE id = ?", (self.selected_id,))
        self.conn.commit()
        self.status_var.set(f"Deleted entry #{self.selected_id}.")
        self.clear_form()
        self.refresh_all()

    def clear_form(self):
        self.selected_id = None
        for key, _, _ in FIELDS:
            self.vars[key].set("")
        self.vars["issue_date"].set(datetime.now().strftime("%d-%m-%Y"))
        self.vars["room_no"].set(ROOM_LIST[0])
        self.vars["opening_balance"].set("0")
        self.vars["restock"].set("0")
        self.vars["stock_issued"].set("0")
        self.vars["closing_balance"].set("0")
        self.vars["expenses"].set("0")
        self.stock_hint_var.set("")
        for row in self.ledger_tree.selection():
            self.ledger_tree.selection_remove(row)

    def _on_ledger_select(self, _event=None):
        selection = self.ledger_tree.selection()
        if not selection:
            return
        values = self.ledger_tree.item(selection[0], "values")
        # values order matches LEDGER_COLUMNS
        record = dict(zip([c[0] for c in LEDGER_COLUMNS], values))
        self.selected_id = int(record["id"])
        for key, _, _ in FIELDS:
            self.vars[key].set(record.get(key, ""))
        self.stock_hint_var.set(
            f"Editing entry #{self.selected_id}. Opening Balance will NOT be "
            f"auto-refreshed while editing - change the fields below and "
            f"press 'Update Selected', or 'Clear Form' to add a new entry."
        )

    # ------------------------------------------------------------------
    # Data loading / refreshing
    # ------------------------------------------------------------------
    def refresh_all(self):
        self.load_ledger()
        self.load_summary()

    def load_ledger(self):
        search = self.search_var.get().strip() if hasattr(self, "search_var") else ""
        query = "SELECT id, room_no, issue_date, part_name, machine_name, compatible_machine, " \
                "supplier_name, opening_balance, restock, stock_issued, " \
                "closing_balance, expenses FROM inventory"
        params = ()
        if search:
            like = f"%{search}%"
            query += (" WHERE part_name LIKE ? OR machine_name LIKE ? "
                      "OR compatible_machine LIKE ? OR supplier_name LIKE ? "
                      "OR room_no LIKE ?")
            params = (like, like, like, like, like)
        query += " ORDER BY id DESC"

        rows = self.conn.execute(query, params).fetchall()

        self.ledger_tree.delete(*self.ledger_tree.get_children())
        total_expenses = 0.0
        for i, row in enumerate(rows):
            display = list(row)
            # Format numeric columns nicely (opening, restock, issued, closing, expenses)
            for idx in (7, 8, 9, 10, 11):
                display[idx] = self._fmt_num(display[idx])
            # Replace any NULL text fields (from older records) with blanks
            for idx in range(len(display)):
                if display[idx] is None:
                    display[idx] = ""
            tag = "evenrow" if i % 2 == 0 else "oddrow"
            self.ledger_tree.insert("", "end", values=display, tags=(tag,))
            total_expenses += row[11] or 0

        self.ledger_summary_var.set(
            f"Total entries: {len(rows)}    |    Total Expenses: Rs. {self._fmt_num(total_expenses)}"
        )

    def _query_summary(self, room_filter=None, search=None):
        """Return formatted summary rows (and grand totals) grouped by
        Room + Part + Machine. Pass room_filter=None / search=None to get
        the FULL, unfiltered data (used for exports)."""
        query = """
            SELECT
                room_no,
                part_name,
                machine_name,
                MAX(compatible_machine) AS compatible_machine,
                MAX(supplier_name) AS supplier_name,
                SUM(restock) AS total_restock,
                SUM(stock_issued) AS total_issued,
                SUM(expenses) AS total_expenses
            FROM inventory
        """
        conditions = []
        params = []
        if room_filter and room_filter != "All Rooms":
            conditions.append("room_no = ?")
            params.append(room_filter)
        if search:
            like = f"%{search}%"
            conditions.append(
                "(part_name LIKE ? OR machine_name LIKE ? "
                "OR compatible_machine LIKE ? OR supplier_name LIKE ?)"
            )
            params.extend([like, like, like, like])
        if conditions:
            query += " WHERE " + " AND ".join(conditions)
        query += (" GROUP BY room_no, part_name, machine_name "
                  "ORDER BY CAST(room_no AS INTEGER), "
                  "part_name COLLATE NOCASE, machine_name COLLATE NOCASE")

        rows = self.conn.execute(query, params).fetchall()

        results = []
        totals = {"restock": 0.0, "issued": 0.0, "current": 0.0, "expenses": 0.0}

        for room_no, part_name, machine_name, compat, supplier, total_restock, total_issued, total_expenses in rows:
            latest = self.conn.execute(
                "SELECT closing_balance FROM inventory "
                "WHERE room_no = ? AND part_name = ? AND machine_name = ? "
                "ORDER BY id DESC LIMIT 1",
                (room_no, part_name, machine_name),
            ).fetchone()
            current_balance = latest[0] if latest else 0.0

            results.append([
                room_no, part_name, machine_name, compat or "", supplier or "",
                self._fmt_num(total_restock or 0),
                self._fmt_num(total_issued or 0),
                self._fmt_num(current_balance or 0),
                self._fmt_num(total_expenses or 0),
            ])

            totals["restock"] += total_restock or 0
            totals["issued"] += total_issued or 0
            totals["current"] += current_balance or 0
            totals["expenses"] += total_expenses or 0

        return results, totals

    def load_summary(self):
        room_filter = self.room_filter_var.get() if hasattr(self, "room_filter_var") else None
        search = self.summary_search_var.get().strip() if hasattr(self, "summary_search_var") else ""

        results, totals = self._query_summary(room_filter, search)

        self.summary_tree.delete(*self.summary_tree.get_children())
        for i, display in enumerate(results):
            tag = "evenrow" if i % 2 == 0 else "oddrow"
            self.summary_tree.insert("", "end", values=display, tags=(tag,))

        if not results and (room_filter not in (None, "All Rooms") or search):
            self.summary_totals_var.set("No matching parts found. Try a different Room or search term.")
        else:
            self.summary_totals_var.set(
                f"Showing: {len(results)} part/room combination(s)    |    "
                f"Total Restocked: {self._fmt_num(totals['restock'])}    |    "
                f"Total Issued: {self._fmt_num(totals['issued'])}    |    "
                f"Current Stock (shown): {self._fmt_num(totals['current'])}    |    "
                f"Total Expenses: Rs. {self._fmt_num(totals['expenses'])}"
            )

    # ------------------------------------------------------------------
    # Export: Excel
    # ------------------------------------------------------------------
    def export_excel(self):
        if not HAS_OPENPYXL:
            messagebox.showerror(
                "Missing library",
                "The 'openpyxl' library is needed to export Excel files.\n\n"
                "Please ask whoever installed Python to run:\n"
                "    pip install openpyxl\n\n"
                "Then restart this application."
            )
            return

        default_name = f"SpareParts_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        path = filedialog.asksaveasfilename(
            title="Save Excel Report",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not path:
            return

        wb = openpyxl.Workbook()

        header_fill = PatternFill(start_color="1F3A5F", end_color="1F3A5F", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)
        title_font = Font(bold=True, size=14, color="1F3A5F")
        center = Alignment(horizontal="center")
        thin = Side(border_style="thin", color="CCCCCC")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        # ---- Sheet 1: Ledger ----
        ws1 = wb.active
        ws1.title = "Ledger"
        ws1["A1"] = "Spare Parts Ledger - Construction & Crusher Plant"
        ws1["A1"].font = title_font
        ws1["A2"] = f"Exported on: {datetime.now().strftime('%d-%m-%Y %H:%M')}"

        headers = [c[1] for c in LEDGER_COLUMNS if c[0] != "id"]
        keys = [c[0] for c in LEDGER_COLUMNS if c[0] != "id"]
        for col_idx, h in enumerate(headers, start=1):
            cell = ws1.cell(row=4, column=col_idx, value=h)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center
            cell.border = border

        rows = self.conn.execute(
            "SELECT room_no, issue_date, part_name, machine_name, compatible_machine, "
            "supplier_name, opening_balance, restock, stock_issued, "
            "closing_balance, expenses FROM inventory ORDER BY id ASC"
        ).fetchall()

        for r_idx, row in enumerate(rows, start=5):
            for c_idx, value in enumerate(row, start=1):
                cell = ws1.cell(row=r_idx, column=c_idx, value=value)
                cell.border = border
                if keys[c_idx - 1] in (
                    "opening_balance", "restock", "stock_issued",
                    "closing_balance", "expenses",
                ):
                    cell.number_format = "0.00"

        for col_idx, h in enumerate(headers, start=1):
            ws1.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = max(14, len(h) + 2)

        # ---- Sheet 2: Stock Summary (full data, ignoring any filters) ----
        ws2 = wb.create_sheet("Stock Summary")
        ws2["A1"] = "Stock Summary - Current Position (All Rooms)"
        ws2["A1"].font = title_font
        ws2["A2"] = f"Exported on: {datetime.now().strftime('%d-%m-%Y %H:%M')}"

        sum_headers = [c[1] for c in SUMMARY_COLUMNS]
        for col_idx, h in enumerate(sum_headers, start=1):
            cell = ws2.cell(row=4, column=col_idx, value=h)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center
            cell.border = border

        summary_rows, _totals = self._query_summary(room_filter=None, search=None)

        r_idx = 5
        for values in summary_rows:
            for c_idx, value in enumerate(values, start=1):
                cell = ws2.cell(row=r_idx, column=c_idx, value=value)
                cell.border = border
                if c_idx >= 6:  # numeric columns (restock, issued, current, expenses)
                    try:
                        cell.value = float(value)
                        cell.number_format = "0.00"
                    except ValueError:
                        pass
            r_idx += 1

        for col_idx, h in enumerate(sum_headers, start=1):
            ws2.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = max(16, len(h) + 2)

        try:
            wb.save(path)
        except PermissionError:
            messagebox.showerror("Could not save file",
                                  "The file is open in another program or you do not "
                                  "have permission to save here. Please close the file "
                                  "and try again.")
            return

        self.status_var.set(f"Excel report saved to: {path}")
        messagebox.showinfo("Export complete", f"Excel report saved:\n{path}")

    # ------------------------------------------------------------------
    # Export: PDF
    # ------------------------------------------------------------------
    def export_pdf(self):
        if not HAS_REPORTLAB:
            messagebox.showerror(
                "Missing library",
                "The 'reportlab' library is needed to export PDF files.\n\n"
                "Please ask whoever installed Python to run:\n"
                "    pip install reportlab\n\n"
                "Then restart this application."
            )
            return

        default_name = f"SpareParts_Report_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
        path = filedialog.asksaveasfilename(
            title="Save PDF Report",
            defaultextension=".pdf",
            initialfile=default_name,
            filetypes=[("PDF Document", "*.pdf")],
        )
        if not path:
            return

        styles = getSampleStyleSheet()
        title_style = styles["Heading1"]
        title_style.textColor = rl_colors.HexColor("#1F3A5F")
        sub_style = styles["Normal"]

        doc = SimpleDocTemplate(
            path, pagesize=landscape(A4),
            leftMargin=14 * mm, rightMargin=14 * mm,
            topMargin=14 * mm, bottomMargin=14 * mm,
        )

        elements = []

        # ---- Ledger page ----
        elements.append(Paragraph("Spare Parts Ledger", title_style))
        elements.append(Paragraph(
            f"Construction &amp; Crusher Plant &nbsp;|&nbsp; Exported on "
            f"{datetime.now().strftime('%d-%m-%Y %H:%M')}", sub_style))
        elements.append(Spacer(1, 8))

        ledger_headers = [c[1] for c in LEDGER_COLUMNS if c[0] != "id"]
        ledger_keys = [c[0] for c in LEDGER_COLUMNS if c[0] != "id"]
        rows = self.conn.execute(
            "SELECT room_no, issue_date, part_name, machine_name, compatible_machine, "
            "supplier_name, opening_balance, restock, stock_issued, "
            "closing_balance, expenses FROM inventory ORDER BY id ASC"
        ).fetchall()

        table_data = [ledger_headers]
        for row in rows:
            formatted = []
            for key, value in zip(ledger_keys, row):
                if key in ("opening_balance", "restock", "stock_issued",
                           "closing_balance", "expenses"):
                    formatted.append(self._fmt_num(value))
                else:
                    formatted.append(str(value) if value is not None else "")
            table_data.append(formatted)

        elements.append(self._build_pdf_table(table_data))
        elements.append(PageBreak())

        # ---- Summary page (full data, ignoring any filters) ----
        elements.append(Paragraph("Stock Summary - Current Position (All Rooms)", title_style))
        elements.append(Paragraph(
            f"Exported on {datetime.now().strftime('%d-%m-%Y %H:%M')}", sub_style))
        elements.append(Spacer(1, 8))

        sum_headers = [c[1] for c in SUMMARY_COLUMNS]
        sum_data = [sum_headers]
        summary_rows, _totals = self._query_summary(room_filter=None, search=None)
        for values in summary_rows:
            sum_data.append([str(v) for v in values])

        elements.append(self._build_pdf_table(sum_data))

        try:
            doc.build(elements)
        except PermissionError:
            messagebox.showerror("Could not save file",
                                  "The file is open in another program or you do not "
                                  "have permission to save here. Please close the file "
                                  "and try again.")
            return

        self.status_var.set(f"PDF report saved to: {path}")
        messagebox.showinfo("Export complete", f"PDF report saved:\n{path}")

    @staticmethod
    def _build_pdf_table(data):
        table = Table(data, repeatRows=1)
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor("#1F3A5F")),
            ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 7),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("GRID", (0, 0), (-1, -1), 0.5, rl_colors.HexColor("#CCCCCC")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1),
             [rl_colors.white, rl_colors.HexColor("#F4F8FB")]),
            ("TOPPADDING", (0, 0), (-1, -1), 4),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ]))
        return table


# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------
def main():
    app = SparePartsApp()
    app.mainloop()


if __name__ == "__main__":
    main()

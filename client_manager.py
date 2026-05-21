#!/usr/bin/env python3
"""
YFA Client Manager — client_manager.py
Single-client data entry GUI that:
  1. Captures client info + holdings
  2. Writes data into client_holdings_master_V6.xlsx
  3. Opens Excel so YCharts refreshes automatically
  4. Saves a timestamped snapshot to yfa_clients.db (SQLite)
  5. Optionally launches portfolio_report.py

Usage:  python3 client_manager.py
Requires: pip install openpyxl
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import sqlite3, json, os, subprocess, datetime, shutil, sys
from pathlib import Path

# ── Config ────────────────────────────────────────────────────────────────────
CONFIG_FILE = Path(__file__).parent / "config.json"
DEFAULT_CONFIG = {
    "workbook_path": str(Path(__file__).parent / "client_holdings_master_V6.xlsx"),
    "db_path":       str(Path(__file__).parent / "yfa_clients.db"),
    "report_script": str(Path(__file__).parent / "portfolio_report.py"),
    "max_holdings":  30
}

def load_config():
    if CONFIG_FILE.exists():
        with open(CONFIG_FILE) as f:
            cfg = json.load(f)
        # merge any missing keys from defaults
        for k, v in DEFAULT_CONFIG.items():
            cfg.setdefault(k, v)
        return cfg
    with open(CONFIG_FILE, "w") as f:
        json.dump(DEFAULT_CONFIG, f, indent=2)
    return DEFAULT_CONFIG.copy()

CFG = load_config()

# ── Asset class options (match workbook dropdown) ─────────────────────────────
ASSET_CLASSES = [
    "Large Cap Stocks",
    "Mid Cap Stocks",
    "Small Cap Stocks",
    "Developed Intl",
    "Emerging Market",
    "Real Estate",
    "Natural Resources",
    "Commodities",
    "US Corp Bonds",
    "Foreign Bonds",
    "Gov't Bonds",
    "Money Market",
    "US Equity",         # Legacy — maps to Large Cap Stocks
]

RISK_PROFILES = ["Conservative", "Moderately Conservative", "Moderate",
                 "Moderately Aggressive", "Aggressive"]

PORTFOLIO_OPTIONS = ["1 - SWAN", "2 - YSDP", "3 - Y50P",
                     "4 - YBB",  "5 - Y12G", "6 - MSGES"]

# ── Database setup ─────────────────────────────────────────────────────────────
def init_db():
    db = sqlite3.connect(CFG["db_path"])
    db.execute("""
        CREATE TABLE IF NOT EXISTS clients (
            id               INTEGER PRIMARY KEY AUTOINCREMENT,
            run_date         TEXT NOT NULL,
            client_name      TEXT,
            age              INTEGER,
            risk_score       INTEGER,
            risk_profile     TEXT,
            sample_portfolio TEXT,
            total_value      REAL,
            notes            TEXT,
            port_balance     REAL DEFAULT 0,
            dep_3mo          REAL DEFAULT 0,
            dep_1yr          REAL DEFAULT 0,
            wdraw_3mo        REAL DEFAULT 0,
            wdraw_1yr        REAL DEFAULT 0,
            mv_mode          TEXT DEFAULT "Shares x Price"
        )""")
    # Migrate existing databases — add missing columns safely
    existing = [r[1] for r in db.execute("PRAGMA table_info(clients)").fetchall()]
    for col, defn in [
        ('port_balance','REAL DEFAULT 0'),
        ('dep_3mo',     'REAL DEFAULT 0'),
        ('dep_1yr',     'REAL DEFAULT 0'),
        ('wdraw_3mo',   'REAL DEFAULT 0'),
        ('wdraw_1yr',   'REAL DEFAULT 0'),
        ('mv_mode',     'TEXT DEFAULT "Shares x Price"'),
    ]:
        if col not in existing:
            try: db.execute(f"ALTER TABLE clients ADD COLUMN {col} {defn}")
            except: pass
    db.execute("""
        CREATE TABLE IF NOT EXISTS holdings (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            client_run_id INTEGER REFERENCES clients(id),
            holding_name  TEXT,
            symbol        TEXT,
            shares        REAL,
            price         REAL,
            market_value  REAL,
            weight_pct    REAL,
            asset_class   TEXT
        )""")
    db.execute("""
        CREATE TABLE IF NOT EXISTS ycharts_snapshots (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            client_run_id INTEGER REFERENCES clients(id),
            symbol        TEXT,
            return_3mo    REAL,
            return_1yr    REAL,
            std_dev       REAL,
            snapshot_date TEXT
        )""")
    db.commit()
    db.close()

# ── Write to workbook ──────────────────────────────────────────────────────────
def write_to_workbook(data):
    """
    Write client data to a CSV staging file, then open the workbook.
    Excel reads the CSV via a macro - openpyxl never touches the workbook.
    This completely eliminates the Excel repair errors.
    """
    import csv

    wb_path = CFG["workbook_path"]
    if not os.path.exists(wb_path):
        raise FileNotFoundError(
            f"Workbook not found:\n{wb_path}\n\nUpdate path in config.json")

    # Write staging CSV alongside the workbook
    staging_path = os.path.join(os.path.dirname(wb_path), "yfa_staging.csv")

    with open(staging_path, 'w', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        # Client info rows
        writer.writerow(["CLIENT_INFO", "client_name",     data["client_name"]])
        writer.writerow(["CLIENT_INFO", "age",             data["age"]])
        writer.writerow(["CLIENT_INFO", "risk_score",      data["risk_score"]])
        writer.writerow(["CLIENT_INFO", "risk_profile",    data["risk_profile"]])
        writer.writerow(["CLIENT_INFO", "sample_portfolio",data["sample_portfolio"]])
        writer.writerow(["CLIENT_INFO", "mv_mode",         data.get("mv_mode","Shares x Price")])
        writer.writerow(["CLIENT_INFO", "dep_3mo",         data.get("dep_3mo",0)])
        writer.writerow(["CLIENT_INFO", "dep_1yr",         data.get("dep_1yr",0)])
        writer.writerow(["CLIENT_INFO", "wdraw_3mo",       data.get("wdraw_3mo",0)])
        writer.writerow(["CLIENT_INFO", "wdraw_1yr",       data.get("wdraw_1yr",0)])
        writer.writerow(["CLIENT_INFO", "notes",           data.get("notes","")])
        # Holdings rows
        writer.writerow(["HOLDING", "name","symbol","shares","price","market_value","asset_class"])
        for h in data["holdings"]:
            writer.writerow([
                "HOLDING",
                h.get("name",""),
                h.get("symbol",""),
                h.get("shares",""),
                h.get("price",""),
                h.get("market_value",""),
                h.get("asset_class","")
            ])

    # Open workbook in Excel - user runs the Import macro to pull in the CSV
    if sys.platform == "darwin":
        subprocess.Popen(["open", wb_path])
    elif sys.platform == "win32":
        os.startfile(wb_path)
    else:
        subprocess.Popen(["xdg-open", wb_path])

    return staging_path


def save_to_db(data):
    """Save client data snapshot to SQLite."""
    db = sqlite3.connect(CFG["db_path"])
    run_date = datetime.datetime.now().isoformat(timespec='seconds')

    total = sum(h["market_value"] for h in data["holdings"] if h["market_value"])

    def _f(v):
        try: return float(str(v).replace(',','').replace('$','') or 0)
        except: return 0.0

    cur = db.execute("""
        INSERT INTO clients (run_date,client_name,age,risk_score,risk_profile,
                             sample_portfolio,total_value,notes,
                             port_balance,dep_3mo,dep_1yr,wdraw_3mo,wdraw_1yr,mv_mode)
        VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
        (run_date, data["client_name"], data["age"], data["risk_score"],
         data["risk_profile"], data["sample_portfolio"], total, data.get("notes",""),
         _f(data.get("port_balance",0)), _f(data.get("dep_3mo",0)),
         _f(data.get("dep_1yr",0)),      _f(data.get("wdraw_3mo",0)),
         _f(data.get("wdraw_1yr",0)),    data.get("mv_mode","Shares x Price")))
    run_id = cur.lastrowid

    for h in data["holdings"]:
        mv = h["market_value"] or 0
        weight = (mv / total * 100) if total else 0
        db.execute("""
            INSERT INTO holdings (client_run_id,holding_name,symbol,shares,
                                  price,market_value,weight_pct,asset_class)
            VALUES (?,?,?,?,?,?,?,?)""",
            (run_id, h["name"], h["symbol"], h.get("shares"), h.get("price"),
             mv, weight, h["asset_class"]))

    db.commit()
    db.close()
    return run_id, run_date

# ── GUI ────────────────────────────────────────────────────────────────────────
# ── ClientSearchWindow ─────────────────────────────────────────────────────────
# A popup window that provides full client search and snapshot selection.
# Paste this class into client_manager.py just before the YFAClientManager class.

class ClientSearchWindow(tk.Toplevel):
    """
    Full client search popup window.
    - Search by name, date range, or browse all clients
    - Select a client to see all their snapshots
    - Pick a snapshot to load into the main GUI form
    """

    def __init__(self, parent):
        super().__init__(parent)
        self.parent     = parent
        self.selected   = None   # will hold the chosen (client_row, holdings) tuple

        self.title("Search & Load Client")
        self.geometry("900x650")
        self.minsize(800, 550)
        self.configure(bg=parent.BG)
        self.transient(parent)   # stay on top of main window
        self.grab_set()          # modal — block main window until closed

        # Inherit color palette from parent
        self.BG      = parent.BG
        self.PANEL   = parent.PANEL
        self.BORDER  = parent.BORDER
        self.GOLD    = parent.GOLD
        self.WHITE   = parent.WHITE
        self.MUTED   = parent.MUTED
        self.GREEN   = parent.GREEN
        self.RED     = parent.RED
        self.BLUE    = parent.BLUE

        self.FONT_HDR   = ("Georgia", 14, "bold")
        self.FONT_LABEL = ("Helvetica Neue", 10, "bold")
        self.FONT_ENTRY = ("Helvetica Neue", 10)
        self.FONT_SMALL = ("Helvetica Neue", 9)
        self.FONT_BTN   = ("Helvetica Neue", 10, "bold")

        self._build_ui()
        self._search()   # load all clients on open

    # ── UI ─────────────────────────────────────────────────────────────────────
    def _build_ui(self):
        # ── Header ──
        hdr = tk.Frame(self, bg='#1F4E79', height=55)
        hdr.pack(fill='x')
        hdr.pack_propagate(False)
        tk.Label(hdr, text="🔍  Client Search", font=self.FONT_HDR,
                 fg='#C9A84C', bg='#1F4E79').pack(side='left', padx=20, pady=10)

        # ── Search bar panel ──
        search_panel = tk.Frame(self, bg=self.PANEL, padx=16, pady=12,
                                highlightbackground=self.BORDER, highlightthickness=1)
        search_panel.pack(fill='x', padx=16, pady=(12,0))

        # Row 1: Name search + date filters
        tk.Label(search_panel, text="Client Name:", font=self.FONT_LABEL,
                 fg=self.MUTED, bg=self.PANEL).grid(row=0, column=0, sticky='w', padx=(0,8))

        self.v_search = tk.StringVar()
        self.v_search.trace_add('write', lambda *a: self._search())
        tk.Entry(search_panel, textvariable=self.v_search,
                 font=self.FONT_ENTRY, width=28,
                 bg='#EEF2F7', fg=self.WHITE,
                 relief='flat', highlightbackground=self.BORDER,
                 highlightthickness=1).grid(row=0, column=1, sticky='ew', padx=(0,20))

        tk.Label(search_panel, text="From:", font=self.FONT_LABEL,
                 fg=self.MUTED, bg=self.PANEL).grid(row=0, column=2, sticky='w', padx=(0,8))
        self.v_date_from = tk.StringVar()
        tk.Entry(search_panel, textvariable=self.v_date_from,
                 font=self.FONT_ENTRY, width=12,
                 bg='#EEF2F7', fg=self.WHITE,
                 relief='flat', highlightbackground=self.BORDER,
                 highlightthickness=1).grid(row=0, column=3, sticky='ew', padx=(0,8))

        tk.Label(search_panel, text="To:", font=self.FONT_LABEL,
                 fg=self.MUTED, bg=self.PANEL).grid(row=0, column=4, sticky='w', padx=(0,8))
        self.v_date_to = tk.StringVar()
        tk.Entry(search_panel, textvariable=self.v_date_to,
                 font=self.FONT_ENTRY, width=12,
                 bg='#EEF2F7', fg=self.WHITE,
                 relief='flat', highlightbackground=self.BORDER,
                 highlightthickness=1).grid(row=0, column=5, sticky='ew', padx=(0,8))

        tk.Label(search_panel, text="(YYYY-MM-DD)", font=self.FONT_SMALL,
                 fg=self.MUTED, bg=self.PANEL).grid(row=0, column=6, sticky='w')

        tk.Button(search_panel, text="Search", font=self.FONT_BTN,
                  bg='#1F4E79', fg='#FFFFFF', relief='flat', padx=12, pady=4,
                  cursor='hand2', command=self._search).grid(
                  row=0, column=7, padx=(16,0))

        search_panel.columnconfigure(1, weight=1)

        # ── Main area: two panes side by side ──
        panes = tk.Frame(self, bg=self.BG)
        panes.pack(fill='both', expand=True, padx=16, pady=12)
        panes.columnconfigure(0, weight=2)
        panes.columnconfigure(1, weight=1)
        panes.rowconfigure(0, weight=1)

        # ── Left pane: client list ──
        left = tk.Frame(panes, bg=self.PANEL,
                        highlightbackground=self.BORDER, highlightthickness=1)
        left.grid(row=0, column=0, sticky='nsew', padx=(0,8))

        tk.Label(left, text="CLIENTS", font=self.FONT_LABEL,
                 fg=self.GOLD, bg=self.PANEL).pack(anchor='w', padx=12, pady=(8,4))

        # Client listbox with scrollbar
        cl_frame = tk.Frame(left, bg=self.PANEL)
        cl_frame.pack(fill='both', expand=True, padx=8, pady=(0,8))

        cl_scroll = tk.Scrollbar(cl_frame)
        cl_scroll.pack(side='right', fill='y')

        self.client_list = tk.Listbox(cl_frame, font=self.FONT_ENTRY,
                                      bg='#EEF2F7', fg=self.WHITE,
                                      selectbackground='#1F4E79',
                                      selectforeground='#FFFFFF',
                                      relief='flat', bd=0,
                                      yscrollcommand=cl_scroll.set,
                                      activestyle='none', cursor='hand2')
        self.client_list.pack(side='left', fill='both', expand=True)
        cl_scroll.config(command=self.client_list.yview)
        self.client_list.bind('<<ListboxSelect>>', self._on_client_select)

        # ── Right pane: snapshot list ──
        right = tk.Frame(panes, bg=self.PANEL,
                         highlightbackground=self.BORDER, highlightthickness=1)
        right.grid(row=0, column=1, sticky='nsew')

        tk.Label(right, text="SNAPSHOTS", font=self.FONT_LABEL,
                 fg=self.GOLD, bg=self.PANEL).pack(anchor='w', padx=12, pady=(8,4))

        tk.Label(right, text="Select a client to see\nall saved snapshots",
                 font=self.FONT_SMALL, fg=self.MUTED,
                 bg=self.PANEL, justify='left').pack(anchor='w', padx=12)

        sn_frame = tk.Frame(right, bg=self.PANEL)
        sn_frame.pack(fill='both', expand=True, padx=8, pady=(4,8))

        sn_scroll = tk.Scrollbar(sn_frame)
        sn_scroll.pack(side='right', fill='y')

        self.snap_list = tk.Listbox(sn_frame, font=self.FONT_SMALL,
                                    bg='#EEF2F7', fg=self.WHITE,
                                    selectbackground='#1A7A4A',
                                    selectforeground='#FFFFFF',
                                    relief='flat', bd=0,
                                    yscrollcommand=sn_scroll.set,
                                    activestyle='none', cursor='hand2')
        self.snap_list.pack(side='left', fill='both', expand=True)
        sn_scroll.config(command=self.snap_list.yview)
        self.snap_list.bind('<<ListboxSelect>>', self._on_snap_select)

        # ── Preview panel ──
        preview_frame = tk.Frame(self, bg=self.PANEL, padx=16, pady=10,
                                 highlightbackground=self.BORDER, highlightthickness=1)
        preview_frame.pack(fill='x', padx=16, pady=(0,8))

        tk.Label(preview_frame, text="PREVIEW", font=self.FONT_LABEL,
                 fg=self.GOLD, bg=self.PANEL).pack(anchor='w')

        self.preview_var = tk.StringVar(value="Select a client and snapshot to preview.")
        tk.Label(preview_frame, textvariable=self.preview_var,
                 font=self.FONT_SMALL, fg=self.MUTED, bg=self.PANEL,
                 justify='left', anchor='w').pack(fill='x')

        # ── Bottom buttons ──
        btn_bar = tk.Frame(self, bg=self.BG, pady=10)
        btn_bar.pack(fill='x', padx=16)

        tk.Button(btn_bar, text="✓  Load Selected into Form",
                  font=self.FONT_BTN, bg='#1F4E79', fg='#FFFFFF',
                  relief='flat', padx=20, pady=8, cursor='hand2',
                  command=self._load_selected).pack(side='left', padx=6)

        tk.Button(btn_bar, text="✕  Cancel",
                  font=self.FONT_BTN, bg='#FADBD8', fg='#C0392B',
                  relief='flat', padx=20, pady=8, cursor='hand2',
                  command=self.destroy).pack(side='left', padx=6)

        self.status_var = tk.StringVar(value="")
        tk.Label(btn_bar, textvariable=self.status_var,
                 font=self.FONT_SMALL, fg=self.MUTED,
                 bg=self.BG).pack(side='left', padx=16)

        # Internal data stores
        self._client_rows   = []   # list of sqlite3.Row objects from clients table
        self._snapshot_rows = []   # snapshots for currently selected client
        self._selected_snap = None # the chosen snapshot row

    # ── Search logic ───────────────────────────────────────────────────────────
    def _search(self, *args):
        name      = self.v_search.get().strip()
        date_from = self.v_date_from.get().strip()
        date_to   = self.v_date_to.get().strip()

        query  = "SELECT * FROM clients WHERE 1=1"
        params = []

        if name:
            query += " AND client_name LIKE ?"
            params.append(f'%{name}%')
        if date_from:
            query += " AND run_date >= ?"
            params.append(date_from)
        if date_to:
            query += " AND run_date <= ?"
            params.append(date_to + 'T23:59:59')

        query += " ORDER BY client_name ASC, run_date DESC"

        try:
            db = sqlite3.connect(CFG['db_path'])
            db.row_factory = sqlite3.Row
            rows = db.execute(query, params).fetchall()
            db.close()
        except Exception as ex:
            self.status_var.set(f"DB error: {ex}")
            return

        # Deduplicate to unique client names for the left pane
        seen   = {}
        unique = []
        for row in rows:
            name_key = row['client_name']
            if name_key not in seen:
                seen[name_key] = True
                unique.append(row)

        self._client_rows = unique
        self._all_rows    = rows   # keep all for snapshot lookup

        self.client_list.delete(0, 'end')
        for row in unique:
            # Count snapshots for this client
            count = sum(1 for r in rows if r['client_name'] == row['client_name'])
            total = f"${row['total_value']:,.0f}" if row['total_value'] else '$0'
            self.client_list.insert('end',
                f"  {row['client_name']}  |  {total}  |  {count} snapshot{'s' if count>1 else ''}")

        self.status_var.set(
            f"{len(unique)} client{'s' if len(unique)!=1 else ''} found.")

        # Clear snapshots and preview
        self.snap_list.delete(0, 'end')
        self.preview_var.set("Select a client to see their snapshots.")
        self._selected_snap = None
        self._snapshot_rows = []

    # ── Client selected → populate snapshots ───────────────────────────────────
    def _on_client_select(self, event):
        sel = self.client_list.curselection()
        if not sel:
            return

        client_row  = self._client_rows[sel[0]]
        client_name = client_row['client_name']

        # Get all snapshots for this client
        try:
            db = sqlite3.connect(CFG['db_path'])
            db.row_factory = sqlite3.Row
            snaps = db.execute(
                "SELECT * FROM clients WHERE client_name=? ORDER BY run_date DESC",
                (client_name,)).fetchall()
            db.close()
        except Exception as ex:
            self.status_var.set(f"DB error: {ex}")
            return

        self._snapshot_rows = snaps
        self.snap_list.delete(0, 'end')

        for snap in snaps:
            date_str  = snap['run_date'][:10]
            time_str  = snap['run_date'][11:16] if len(snap['run_date']) > 10 else ''
            total     = f"${snap['total_value']:,.0f}" if snap['total_value'] else '$0'
            profile   = snap['risk_profile'] or ''
            self.snap_list.insert('end',
                f"  {date_str} {time_str}  |  {total}  |  {profile}")

        self.status_var.set(
            f"{len(snaps)} snapshot{'s' if len(snaps)!=1 else ''} for {client_name}")
        self.preview_var.set(f"Select a snapshot date for {client_name}")
        self._selected_snap = None

    # ── Snapshot selected → show preview ───────────────────────────────────────
    def _on_snap_select(self, event):
        sel = self.snap_list.curselection()
        if not sel or not self._snapshot_rows:
            return

        snap = self._snapshot_rows[sel[0]]
        self._selected_snap = snap

        # Load holdings for preview
        try:
            db = sqlite3.connect(CFG['db_path'])
            db.row_factory = sqlite3.Row
            holdings = db.execute(
                "SELECT * FROM holdings WHERE client_run_id=? ORDER BY id",
                (snap['id'],)).fetchall()
            db.close()
        except Exception as ex:
            self.status_var.set(f"DB error: {ex}")
            return

        # Build preview text
        date_str = snap['run_date'][:10]
        total    = f"${snap['total_value']:,.2f}" if snap['total_value'] else '$0.00'
        h_lines  = []
        for h in holdings[:8]:   # show first 8 holdings in preview
            sym  = h['symbol'] or '—'
            mv   = f"${h['market_value']:,.0f}" if h['market_value'] else '$0'
            wt   = f"{h['weight_pct']:.1f}%" if h['weight_pct'] else '0%'
            h_lines.append(f"    {sym:<12} {mv:>10}  {wt:>6}")
        if len(holdings) > 8:
            h_lines.append(f"    ... and {len(holdings)-8} more holdings")

        preview = (
            f"Client: {snap['client_name']}   |   "
            f"Date: {date_str}   |   "
            f"Total: {total}   |   "
            f"Risk: {snap['risk_profile'] or '—'}   |   "
            f"Portfolio: {snap['sample_portfolio'] or '—'}\n"
            f"Holdings ({len(holdings)}):\n" + '\n'.join(h_lines)
        )
        self.preview_var.set(preview)
        self.status_var.set(
            f"Ready to load: {snap['client_name']} snapshot from {date_str}")

    # ── Load selected snapshot into parent form ─────────────────────────────────
    def _load_selected(self):
        if not self._selected_snap:
            messagebox.showwarning("No Selection",
                "Please select a client and a snapshot date first.")
            return

        snap = self._selected_snap

        # Load holdings
        try:
            db = sqlite3.connect(CFG['db_path'])
            db.row_factory = sqlite3.Row
            holdings = db.execute(
                "SELECT * FROM holdings WHERE client_run_id=? ORDER BY id",
                (snap['id'],)).fetchall()
            db.close()
        except Exception as ex:
            messagebox.showerror("Load Error", str(ex))
            return

        # Populate parent form
        p = self.parent
        p._clear_form()
        p.v_name.set(snap['client_name'] or '')
        p.v_age.set(str(snap['age'] or ''))
        p.v_score.set(str(snap['risk_score'] or ''))
        p.v_profile.set(snap['risk_profile'] or RISK_PROFILES[0])
        p.v_portfolio.set(snap['sample_portfolio'] or PORTFOLIO_OPTIONS[0])
        p.v_mv_mode.set(snap['mv_mode'] if snap['mv_mode'] else 'Shares x Price')
        if hasattr(p,'v_port_balance'): p.v_port_balance.set(str(snap['port_balance'] or '0'))
        if hasattr(p,'v_dep_3mo'):      p.v_dep_3mo.set(str(snap['dep_3mo'] or '0'))
        if hasattr(p,'v_dep_1yr'):      p.v_dep_1yr.set(str(snap['dep_1yr'] or '0'))
        if hasattr(p,'v_wdraw_3mo'):    p.v_wdraw_3mo.set(str(snap['wdraw_3mo'] or '0'))
        if hasattr(p,'v_wdraw_1yr'):    p.v_wdraw_1yr.set(str(snap['wdraw_1yr'] or '0'))
        p.v_notes.set(snap['notes'] or '')

        for i, h in enumerate(holdings[:CFG['max_holdings']]):
            row = p.holding_rows[i]
            row['name'].set(h['holding_name'] or '')
            row['symbol'].set(h['symbol'] or '')
            row['shares'].set(str(h['shares']) if h['shares'] else '')
            row['price'].set(str(h['price']) if h['price'] else '')
            row['mv'].set(str(h['market_value']) if h['market_value'] else '')
            row['ac'].set(h['asset_class'] or '')

        date_str = snap['run_date'][:10]
        p._status(
            f"✓  Loaded: {snap['client_name']} — snapshot from {date_str} "
            f"({len(holdings)} holdings)  |  Review and edit, then click Send to Workbook.",
            p.GREEN)

        self.destroy()   # close search window


class YFAClientManager(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("YFA Client Manager")
        self.geometry("960x820")
        self.minsize(900, 700)
        self.configure(bg="#0F1923")
        self.resizable(True, True)

        # Fonts
        self.FONT_HDR   = ("Georgia", 22, "bold")
        self.FONT_SUB   = ("Georgia", 11, "italic")
        self.FONT_LABEL = ("Helvetica Neue", 10, "bold")
        self.FONT_ENTRY = ("Helvetica Neue", 10)
        self.FONT_BTN   = ("Helvetica Neue", 11, "bold")
        self.FONT_SMALL = ("Helvetica Neue", 9)

        # Colors — light professional theme
        self.BG       = "#F4F6F9"
        self.PANEL    = "#FFFFFF"
        self.BORDER   = "#D0D7E3"
        self.GOLD     = "#1F4E79"
        self.GOLD_LT  = "#2E75B6"
        self.WHITE    = "#1A1A2E"
        self.MUTED    = "#5A6A7E"
        self.GREEN    = "#1A7A4A"
        self.RED      = "#C0392B"
        self.BLUE     = "#2471A3"

        init_db()
        self._build_ui()

    # ── UI Construction ────────────────────────────────────────────────────────
    def _build_ui(self):
        # Header bar
        hdr = tk.Frame(self, bg="#1F4E79", height=80)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)

        tk.Label(hdr, text="YFA", font=("Georgia", 28, "bold"),
                 fg="#C9A84C", bg="#1F4E79").pack(side="left", padx=20, pady=10)
        tk.Label(hdr, text="Client Portfolio Manager",
                 font=("Georgia", 16), fg="#FFFFFF", bg="#1F4E79").pack(side="left", pady=18)

        # Workbook path indicator
        wb_short = Path(CFG["workbook_path"]).name
        self.wb_label = tk.Label(hdr, text=f"📂  {wb_short}",
                                  font=self.FONT_SMALL, fg="#C9D9F0", bg="#1F4E79",
                                  cursor="hand2")
        self.wb_label.pack(side="right", padx=20)
        self.wb_label.bind("<Button-1>", self._pick_workbook)

        # Main scrollable canvas
        outer = tk.Frame(self, bg=self.BG)
        outer.pack(fill="both", expand=True, padx=0, pady=0)

        canvas = tk.Canvas(outer, bg=self.BG, highlightthickness=0)
        scrollbar = tk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        self.main_frame = tk.Frame(canvas, bg=self.BG)
        self.canvas_window = canvas.create_window((0, 0), window=self.main_frame, anchor="nw")

        self.main_frame.bind("<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>",
            lambda e: canvas.itemconfig(self.canvas_window, width=e.width))
        canvas.bind_all("<MouseWheel>",
            lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

        self._build_client_section()
        self._build_holdings_section()
        self._build_actions()

    def _section(self, title, subtitle=None):
        """Create a styled section panel."""
        wrapper = tk.Frame(self.main_frame, bg=self.BG)
        wrapper.pack(fill="x", padx=20, pady=(16, 0))

        # Section header
        hdr = tk.Frame(wrapper, bg="#1F4E79", height=2)
        hdr.pack(fill="x")

        row = tk.Frame(wrapper, bg=self.BG, pady=6)
        row.pack(fill="x")
        tk.Label(row, text=title, font=("Georgia", 13, "bold"),
                 fg=self.GOLD, bg=self.BG).pack(side="left")
        if subtitle:
            tk.Label(row, text=f"  —  {subtitle}", font=self.FONT_SUB,
                     fg=self.MUTED, bg=self.BG).pack(side="left")

        panel = tk.Frame(wrapper, bg=self.PANEL, padx=18, pady=14,
                         highlightbackground=self.BORDER, highlightthickness=1)
        panel.pack(fill="x")
        return panel

    def _lbl_entry(self, parent, label, row, col=0, width=22, var=None):
        """Label + Entry pair on a grid."""
        tk.Label(parent, text=label, font=self.FONT_LABEL,
                 fg=self.MUTED, bg=self.PANEL, anchor="w").grid(
                 row=row, column=col, sticky="w", padx=(0,8), pady=4)
        if var is None:
            var = tk.StringVar()
        e = tk.Entry(parent, textvariable=var, font=self.FONT_ENTRY,
                     bg="#EEF2F7", fg=self.WHITE, insertbackground=self.GOLD,
                     relief="flat", bd=0, width=width,
                     highlightbackground=self.BORDER, highlightthickness=1)
        e.grid(row=row, column=col+1, sticky="ew", padx=(0,20), pady=4)
        return var, e

    def _lbl_combo(self, parent, label, row, col, options, width=22):
        tk.Label(parent, text=label, font=self.FONT_LABEL,
                 fg=self.MUTED, bg=self.PANEL, anchor="w").grid(
                 row=row, column=col, sticky="w", padx=(0,8), pady=4)
        var = tk.StringVar(value=options[0])
        cb = ttk.Combobox(parent, textvariable=var, values=options,
                          font=self.FONT_ENTRY, width=width, state="readonly")
        cb.grid(row=row, column=col+1, sticky="ew", padx=(0,20), pady=4)
        self._style_combo(cb)
        return var

    def _style_combo(self, cb):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TCombobox",
            fieldbackground="#EEF2F7", background="#EEF2F7",
            foreground="#1A1A2E", bordercolor="#D0D7E3",
            arrowcolor="#1F4E79", selectbackground="#D0D7E3",
            selectforeground="#1A1A2E")

    # ── Client Info Section ────────────────────────────────────────────────────
    def _build_client_section(self):
        panel = self._section("CLIENT INFORMATION", "Basic profile & risk parameters")
        panel.columnconfigure(1, weight=1)
        panel.columnconfigure(3, weight=1)

        self.v_name    = tk.StringVar(value="")
        self.v_age     = tk.StringVar(value="")
        self.v_score   = tk.StringVar(value="")
        self.v_notes   = tk.StringVar(value="")

        self.v_name, _    = self._lbl_entry(panel, "Client Name",      0, 0, 28, self.v_name)
        self.v_age, _     = self._lbl_entry(panel, "Age",              1, 0, 10, self.v_age)
        self.v_score, e   = self._lbl_entry(panel, "Risk Score (0–47)",2, 0, 10, self.v_score)
        e.bind("<KeyRelease>", self._update_profile_from_score)

        # Risk profile dropdown (B5)
        self.v_profile = self._lbl_combo(panel, "Risk Profile (B5)", 0, 2, RISK_PROFILES, 26)
        # Sample portfolio dropdown (B6)
        self.v_portfolio = self._lbl_combo(panel, "Sample Portfolio (B6)", 1, 2, PORTFOLIO_OPTIONS, 26)
        self.v_mv_mode = self._lbl_combo(panel, "Market Value Mode", 2, 2, ["Shares x Price", "Manual Market Value"], 26)

        self.v_notes, _ = self._lbl_entry(panel, "Notes", 3, 0, 55, self.v_notes)

        # ── Deposits / Withdrawals ──────────────────────────────────────────
        self.v_port_balance = tk.StringVar(value="0")
        self.v_dep_3mo      = tk.StringVar(value="0")
        self.v_dep_1yr      = tk.StringVar(value="0")
        self.v_wdraw_3mo    = tk.StringVar(value="0")
        self.v_wdraw_1yr    = tk.StringVar(value="0")

        self.v_port_balance, self.e_pb = self._lbl_entry(panel, "Portfolio Balance ($)",       4, 0, 18, self.v_port_balance)
        self.v_dep_3mo,      self.e_d3 = self._lbl_entry(panel, "Deposits - Last 3 Mo ($)",    5, 0, 18, self.v_dep_3mo)
        self.v_dep_1yr,      self.e_d1 = self._lbl_entry(panel, "Deposits - Last Year ($)",    6, 0, 18, self.v_dep_1yr)
        self.v_wdraw_3mo,    self.e_w3 = self._lbl_entry(panel, "Withdrawals - Last 3 Mo ($)", 4, 2, 18, self.v_wdraw_3mo)
        self.v_wdraw_1yr,    self.e_w1 = self._lbl_entry(panel, "Withdrawals - Last Year ($)", 5, 2, 18, self.v_wdraw_1yr)

    def _update_profile_from_score(self, event=None):
        """Auto-set risk profile dropdown when score is typed."""
        try:
            score = int(self.v_score.get())
            if   score <= 15: self.v_profile.set("Conservative")
            elif score <= 19: self.v_profile.set("Moderately Conservative")
            elif score <= 26: self.v_profile.set("Moderate")
            elif score <= 33: self.v_profile.set("Moderately Aggressive")
            else:             self.v_profile.set("Aggressive")
        except ValueError:
            pass

    # ── Holdings Section ───────────────────────────────────────────────────────
    def _build_holdings_section(self):
        panel = self._section("CLIENT HOLDINGS",
                              "Symbol + Shares + Price  or  Symbol + Market Value directly")

        # Column headers
        headers = ["#", "Holding Name", "Symbol", "Shares", "Price ($)",
                   "Market Value ($)", "Asset Class"]
        widths   = [2,   22,             10,       8,        10,
                    16,                  18]
        for col, (h, w) in enumerate(zip(headers, widths)):
            tk.Label(panel, text=h, font=self.FONT_LABEL,
                     fg=self.GOLD, bg=self.PANEL, width=w, anchor="w").grid(
                     row=0, column=col, padx=4, pady=(0,6), sticky="w")

        self.holding_rows = []
        for i in range(CFG["max_holdings"]):
            self._add_holding_row(panel, i)

        # Totals display
        self.lbl_total = tk.Label(panel, text="Total Portfolio Value:  $0.00",
                                  font=("Georgia", 11, "bold"),
                                  fg=self.GOLD_LT, bg=self.PANEL)
        self.lbl_total.grid(row=CFG["max_holdings"]+2, column=0,
                            columnspan=7, sticky="e", pady=(10,0))

    def _add_holding_row(self, parent, idx):
        r = idx + 1
        row_bg = self.PANEL

        # Row number
        tk.Label(parent, text=str(r), font=self.FONT_SMALL,
                 fg=self.MUTED, bg=row_bg, width=2).grid(row=r, column=0, padx=4, pady=2)

        def make_entry(col, width):
            var = tk.StringVar()
            e = tk.Entry(parent, textvariable=var, font=self.FONT_ENTRY,
                         bg="#EEF2F7", fg=self.WHITE, insertbackground=self.GOLD,
                         relief="flat", bd=0, width=width,
                         highlightbackground=self.BORDER, highlightthickness=1)
            e.grid(row=r, column=col, padx=4, pady=2, sticky="ew")
            return var, e

        v_name,   _ = make_entry(1, 22)
        v_symbol, _ = make_entry(2, 10)
        v_shares, _ = make_entry(3, 8)
        v_price,  _ = make_entry(4, 10)
        v_mv,     e_mv = make_entry(5, 16)

        # Asset class — autocomplete combobox (type to filter + dropdown)
        v_ac = tk.StringVar(value="")
        cb = ttk.Combobox(parent, textvariable=v_ac,
                          values=ASSET_CLASSES,
                          font=self.FONT_SMALL, width=16, state="normal")
        cb.grid(row=r, column=6, padx=4, pady=2, sticky="ew")
        self._style_combo(cb)

        def _ac_autocomplete(event, _cb=cb, _var=v_ac):
            """Filter dropdown as user types — match from start of any word."""
            if event.keysym in ('BackSpace','Delete','Return','Tab',
                                'Up','Down','Escape'):
                return
            typed = _var.get().lower()
            if not typed:
                _cb['values'] = ASSET_CLASSES
                return
            matches = [ac for ac in ASSET_CLASSES
                       if typed in ac.lower()]
            _cb['values'] = matches if matches else ASSET_CLASSES
            if matches:
                _cb.event_generate('<Down>')  # open dropdown
        cb.bind('<KeyRelease>', _ac_autocomplete)

        def _ac_focus_out(event, _cb=cb):
            """Reset dropdown to full list when focus leaves."""
            _cb['values'] = ASSET_CLASSES
        cb.bind('<FocusOut>', _ac_focus_out)

        row_data = dict(name=v_name, symbol=v_symbol, shares=v_shares,
                        price=v_price, mv=v_mv, ac=v_ac)
        self.holding_rows.append(row_data)

        # Auto-calculate market value when shares or price changes
        def recalc(*args):
            try:
                sh = float(v_shares.get())
                pr = float(v_price.get())
                v_mv.set(f"{sh * pr:.2f}")
                self._update_total()
            except ValueError:
                pass

        v_shares.trace_add("write", recalc)
        v_price.trace_add("write", recalc)
        v_mv.trace_add("write", lambda *a: self._update_total())

    def _update_total(self):
        total = 0
        for row in self.holding_rows:
            try:
                total += float(row["mv"].get())
            except ValueError:
                pass
        self.lbl_total.config(text=f"Total Portfolio Value:  ${total:,.2f}")

    # ── Action Buttons ─────────────────────────────────────────────────────────
    def _build_actions(self):
        bar = tk.Frame(self.main_frame, bg=self.BG, pady=20)
        bar.pack(fill="x", padx=20)

        btn_cfg = dict(font=self.FONT_BTN, relief="flat", bd=0,
                       cursor="hand2", padx=20, pady=10)

        tk.Button(bar, text="📋  Load Client",
                  bg="#D0D7E3", fg="#1A1A2E",
                  command=self._load_client, **btn_cfg).pack(side="left", padx=6)

        tk.Button(bar, text="⚡  Send to Workbook + Open Excel",
                  bg="#1F4E79", fg="#FFFFFF",
                  command=self._send_to_workbook, **btn_cfg).pack(side="left", padx=6)

        tk.Button(bar, text="💾  Save Snapshot to Database",
                  bg="#1A7A4A", fg="#FFFFFF",
                  command=self._save_snapshot, **btn_cfg).pack(side="left", padx=6)

        tk.Button(bar, text="📊  Run Report",
                  bg="#2471A3", fg="#FFFFFF",
                  command=self._run_report, **btn_cfg).pack(side="left", padx=6)

        tk.Button(bar, text="🗑  Clear Form",
                  bg="#FADBD8", fg="#C0392B",
                  command=self._clear_form, **btn_cfg).pack(side="right", padx=6)

        # Status bar
        self.status_var = tk.StringVar(value="Ready.")
        tk.Label(self.main_frame, textvariable=self.status_var,
                 font=self.FONT_SMALL, fg=self.MUTED, bg=self.BG,
                 anchor="w").pack(fill="x", padx=24, pady=(0,12))

    # ── Gather form data ───────────────────────────────────────────────────────
    def _collect(self):
        holdings = []
        for row in self.holding_rows:
            sym  = row["symbol"].get().strip()
            name = row["name"].get().strip()
            if not sym and not name:
                continue
            try:   mv = float(row["mv"].get())
            except: mv = 0.0
            try:   sh = float(row["shares"].get())
            except: sh = None
            try:   pr = float(row["price"].get())
            except: pr = None
            if sym or mv > 0 or (sh and sh > 0):
                holdings.append({
                    "name":         name,
                    "symbol":       sym,
                    "shares":       sh,
                    "price":        pr,
                    "market_value": mv,
                    "asset_class":  row["ac"].get().strip()
                })
        return {
            "client_name":      self.v_name.get().strip(),
            "age":              int(self.v_age.get() or 0),
            "risk_score":       int(self.v_score.get() or 0),
            "risk_profile":     self.v_profile.get(),
            "sample_portfolio": self.v_portfolio.get(),
            "mv_mode":          self.v_mv_mode.get(),
            "port_balance":     self.v_port_balance.get() if hasattr(self,'v_port_balance') else "0",
            "dep_3mo":          self.v_dep_3mo.get()      if hasattr(self,'v_dep_3mo')      else "0",
            "dep_1yr":          self.v_dep_1yr.get()      if hasattr(self,'v_dep_1yr')      else "0",
            "wdraw_3mo":        self.v_wdraw_3mo.get()    if hasattr(self,'v_wdraw_3mo')    else "0",
            "wdraw_1yr":        self.v_wdraw_1yr.get()    if hasattr(self,'v_wdraw_1yr')    else "0",
            "notes":            self.v_notes.get().strip(),
            "holdings":         holdings
        }

    def _validate(self, data):
        if not data["client_name"]:
            messagebox.showerror("Missing Field", "Client Name is required.")
            return False
        if not data["holdings"]:
            messagebox.showerror("Missing Holdings", "Enter at least one holding.")
            return False
        return True

    # ── Button actions ─────────────────────────────────────────────────────────
    def _send_to_workbook(self):
        data = self._collect()
        if not self._validate(data):
            return
        try:
            self._status("Writing to workbook and opening Excel…", self.GOLD)
            backup = write_to_workbook(data)
            self._status(
                f"✓  Workbook updated & opened in Excel — YCharts refreshing now.  "
                f"Backup: {Path(backup).name}", self.GREEN)
        except Exception as ex:
            messagebox.showerror("Error", str(ex))
            self._status(f"✗  Error: {ex}", self.RED)

    def _save_snapshot(self):
        data = self._collect()
        if not self._validate(data):
            return
        try:
            run_id, run_date = save_to_db(data)
            self._status(
                f"✓  Snapshot #{run_id} saved to database  [{run_date}]", self.GREEN)
        except Exception as ex:
            messagebox.showerror("Database Error", str(ex))
            self._status(f"✗  DB Error: {ex}", self.RED)

    def _run_report(self):
        script = CFG["report_script"]
        if not os.path.exists(script):
            messagebox.showwarning("Not Found",
                f"Report script not found:\n{script}\n\nUpdate path in config.json")
            return
        self._status("Launching portfolio_report.py…", self.BLUE)
        subprocess.Popen([sys.executable, script])

    def _load_client(self):
        """Open the client search window."""
        try:
            # Check DB has data first
            db = sqlite3.connect(CFG["db_path"])
            count = db.execute("SELECT COUNT(*) FROM clients").fetchone()[0]
            db.close()
            if count == 0:
                messagebox.showinfo("No Data",
                    "No saved clients found in database.\n\n"
                    "Use 'Save Snapshot to Database' after entering a client.")
                return
        except Exception as ex:
            messagebox.showerror("Database Error", str(ex))
            return
        ClientSearchWindow(self)

    def _clear_form(self):
        self.v_name.set("")
        self.v_age.set("")
        self.v_score.set("")
        self.v_profile.set(RISK_PROFILES[0])
        self.v_portfolio.set(PORTFOLIO_OPTIONS[0])
        self.v_notes.set("")
        if hasattr(self,'v_port_balance'): self.v_port_balance.set("0")
        if hasattr(self,'v_dep_3mo'):      self.v_dep_3mo.set("0")
        if hasattr(self,'v_dep_1yr'):      self.v_dep_1yr.set("0")
        if hasattr(self,'v_wdraw_3mo'):    self.v_wdraw_3mo.set("0")
        if hasattr(self,'v_wdraw_1yr'):    self.v_wdraw_1yr.set("0")
        for row in self.holding_rows:
            for v in row.values():
                v.set("")
        self.lbl_total.config(text="Total Portfolio Value:  $0.00")
        self._status("Form cleared.", self.MUTED)

    def _pick_workbook(self, event=None):
        path = filedialog.askopenfilename(
            title="Select Workbook",
            filetypes=[("Excel files","*.xlsx *.xlsm"), ("All files","*.*")])
        if path:
            CFG["workbook_path"] = path
            with open(CONFIG_FILE, "w") as f:
                json.dump(CFG, f, indent=2)
            self.wb_label.config(text=f"📂  {Path(path).name}")
            self._status(f"Workbook set to: {Path(path).name}", self.GOLD)

    def _status(self, msg, color=None):
        self.status_var.set(msg)
        if color:
            # find status label and recolor
            for w in self.main_frame.winfo_children():
                if isinstance(w, tk.Label) and w.cget("textvariable") == str(self.status_var):
                    w.config(fg=color)


if __name__ == "__main__":
    app = YFAClientManager()
    app.mainloop()
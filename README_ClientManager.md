# YFA Client Manager — Setup & Usage

## Files in this package
| File | Purpose |
|------|---------|
| `client_manager.py` | Main GUI application |
| `config.json` | Paths to workbook, database, and report script |
| `Launch_YFA_Client_Manager.command` | Mac double-click launcher |
| `yfa_clients.db` | SQLite database (auto-created on first run) |

## First-time setup
1. Place all files in the **same folder** as `client_holdings_master_V6.xlsx`
2. Install dependency:  `pip3 install openpyxl`
3. Double-click `Launch_YFA_Client_Manager.command` — or run:
   `python3 client_manager.py`

## Setting the workbook path
Click the **📂 filename** in the top-right of the GUI to browse to your workbook.
The path is saved automatically to `config.json`.

## Workflow
1. **Fill in** Client Name, Age, Risk Score (profile auto-fills), Portfolio
2. **Enter holdings** — either:
   - Symbol + Shares + Price → Market Value auto-calculates
   - Symbol + Market Value directly
3. Click **⚡ Send to Workbook + Open Excel**
   - Writes all data into ClientHoldings sheet
   - Opens Excel — YCharts add-in refreshes automatically
4. Click **💾 Save Snapshot to Database**
   - Saves a timestamped record to `yfa_clients.db`
   - All future runs are stored with date for historical reference
5. Click **📊 Run Report** to launch `portfolio_report.py`

## Loading a previous client
Click **📋 Load Client** to reload the most recent saved client from the database.

## Database tables
- `clients` — one row per session (name, age, risk, portfolio, total value, date)
- `holdings` — all holdings for each session with weight, value, asset class
- `ycharts_snapshots` — reserved for YCharts data snapshots (populated by report)

## Future expansion (web version)
The database schema is web-ready. Migration path:
- Swap tkinter GUI → FastAPI backend + React frontend
- Same SQLite schema (or migrate to PostgreSQL)
- `write_to_workbook()` and `save_to_db()` functions stay unchanged

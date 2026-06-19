# Spare Parts Manager
### Construction & Stone Crusher Plant — Vehicles & Machinery Inventory

A simple, offline desktop application for managing spare parts stock,
restocking, issues, expenses, and suppliers — for all vehicles and
machinery used at your construction / crusher sites.

No Flask. No web server. No internet connection needed.
Everything runs and is stored **on your own computer**.

---

## 1. What this app does

- Your site has **7 storage rooms (numbered 1–7)**. Every entry records
  which room the part is kept in.
- Employees can quickly type in new entries: **Room No.**, part name,
  machine name, compatible machine, supplier, opening balance, restock
  quantity, stock issued, closing balance (auto-calculated), expenses,
  and issue date.
- **Running stock balance:** when you pick a Room + Part Name + Machine
  that already has stock, the app automatically loads the last Closing
  Balance as today's Opening Balance — so stock carries forward correctly
  every time (Opening + Restock − Issued = new Closing Balance). The same
  part can have separate stock counts in different rooms.
- Every entry is saved automatically to a local file called
  **`spare_parts_data.db`** (created next to the program the first time
  you run it). This is a normal file on your computer — nothing is sent
  online.
- The **"Stock Summary & Room Search"** tab automatically groups
  everything by Room + Part + Machine. An employee or manager can:
  - Pick a **Room (1–7)** to see everything stored in that room, or
  - **Search by part name** (or machine/supplier) to instantly find
    which room a part is in and how much stock is currently there.
- One-click **Export to Excel (.xlsx)** or **Export to PDF** — both
  always include the FULL ledger AND the FULL room-by-room stock
  summary (regardless of any filter/search you're currently using on
  screen), ready to print or share with the manager.
- Click any row in the table to load it back into the form for editing
  or deleting.

---

## 2. Files in this package

```
spare_parts_manager.py   <- the application (run this)
requirements.txt         <- list of extra libraries needed for Excel/PDF export
README.md                <- this file
```

---

## 3. How to run it

### Step 1 — Install Python (one-time setup)
If Python is not already installed on the computer:
1. Go to https://www.python.org/downloads/
2. Download and install Python for Windows.
3. **Important:** During installation, tick the box **"Add Python to PATH"**.

### Step 2 — Install the export libraries (one-time setup)
Open Command Prompt (search "cmd" in the Start menu) and run:

```
pip install -r requirements.txt
```

(or simply: `pip install openpyxl reportlab`)

This only needs to be done once. These libraries let the app create
Excel and PDF reports.

### Step 3 — Run the application
Double-click `spare_parts_manager.py`
(or right-click → "Open with" → Python).

If double-clicking doesn't open it, run this in Command Prompt from the
folder containing the file:

```
python spare_parts_manager.py
```

A window titled **"Spare Parts Manager"** will open. That's it — no
browser, no login, no internet needed.

---

## 4. Daily use for employees

1. Open the app.
2. Fill in the form on the left:
   - **Room No. (1-7)** — select which storage room this part is kept in
   - **Issue Date** — defaults to today, edit if needed (format: DD-MM-YYYY)
   - **Part Name** and **Machine Name** (pick from the dropdown or type
     your own) — as soon as you fill these in (and Room No.), the app
     checks if this part already has stock recorded in that room:
     - If yes, **Opening Balance fills in automatically** from the last
       Closing Balance — you'll see a message confirming this.
     - If no, it's treated as a brand-new item — type the starting
       **Opening Balance** yourself.
   - **Compatible Machine**, **Supplier Name**
   - **Restock Qty (In)** — quantity received/added
   - **Stock Issued (Out)** — quantity used/removed
   - **Closing Balance** fills in automatically (Opening + Restock − Issued),
     but you can overwrite it if needed
   - **Expenses** — cost related to this entry (restocking cost, etc.)
3. Click **"Add New Entry"**.
4. To fix a mistake: click the row in the table on the right, change the
   values in the form, then click **"Update Selected"**. To remove a row,
   select it and click **"Delete Selected"**. (While editing, the
   Opening Balance will NOT auto-refresh, so your correction isn't
   overwritten.)
5. Use the **Search box** above the table to quickly find a part by name,
   machine, room number, or supplier.

### Finding a part and checking its stock
Go to the **"Stock Summary & Room Search"** tab:
- Type the part name (or machine/supplier) in **"Search Part / Machine
  / Supplier"** to instantly see which Room(s) it's in and the current
  stock in each.
- Or pick a **Room (1–7)** from the dropdown to see everything stored
  in that room.
- Click **"Clear Filters"** to go back to the full list.

---

## 5. For the manager

1. Open the app (it shows the same data that employees entered).
2. Click the **"Stock Summary & Room Search"** tab to see, for every
   Room + Part + Machine: current stock, total restocked, total issued,
   and total expenses. Use the Room dropdown or search box to narrow
   things down.
3. Click **"Export to Excel"** or **"Export to PDF"** (available on both
   tabs) and choose where to save the report. The report always contains
   the FULL data (all rooms, all parts), in two sections / sheets:
   - **Ledger** — every individual entry, in order, including Room No.
   - **Stock Summary** — the grouped, room-by-room current-position view
4. Share that exported file by email, USB, WhatsApp, etc.

> **A note on accuracy:** the running balance assumes entries are added
> in date order for each Room + Part + Machine. If an old entry is
> edited or deleted after newer entries already exist for that same
> part/room, those newer entries' Opening/Closing Balances won't be
> recalculated automatically. For day-to-day use (always adding the
> newest entry), this works correctly out of the box.

---

## 6. Where is my data stored?

Everything is saved in a single file: **`spare_parts_data.db`**, created
automatically in the same folder as `spare_parts_manager.py`. This file
is a standard SQLite database.

- **Back it up regularly** — copy this file to a USB drive or cloud
  folder (Google Drive / OneDrive) occasionally so you never lose data.
- If you move `spare_parts_manager.py` to another folder or computer,
  copy `spare_parts_data.db` along with it to keep your records.

---

## 7. Two extra files: the easiest way to use this

This package includes two ready-made helper files — you don't need to
type any commands.

### Option A — `Run_App.bat` (fastest way to start using it today)
Double-click **`Run_App.bat`**. The first time, it will quietly install
the Python libraries it needs (you'll see a short pause), then open the
app. Every time after that, it opens instantly. This is enough for daily
use on the computer(s) where Python is installed.

### Option B — `Build_EXE.bat` (creates a real .exe you can copy anywhere)
If you want a single `SparePartsManager.exe` file that you can copy to
*other* computers that don't have Python at all:

1. On **any one Windows computer that has Python installed**, put all
   the files (`spare_parts_manager.py`, `Build_EXE.bat`, etc.) in the
   same folder.
2. Double-click **`Build_EXE.bat`** and wait (1–2 minutes, one-time only).
3. When it finishes, open the new `dist` folder — inside is
   **`SparePartsManager.exe`**.
4. Copy just that one file to your desktop, a USB drive, or any other
   employee's computer. Double-click it to run — no Python, no
   installation, nothing else needed on that computer.
5. The first time it runs anywhere, it creates `spare_parts_data.db`
   next to the `.exe` — that's where that computer's entries are saved.

> Why can't this `.exe` be generated for you directly? A Windows `.exe`
> can only be built on a Windows computer — that's how the underlying
> tool (PyInstaller) works. `Build_EXE.bat` does that one-time build step
> automatically, so it's still just "double-click and wait."

---

## 8. Troubleshooting

- **"Missing library" message when exporting** → run
  `pip install openpyxl reportlab` again, then restart the app.
- **App won't open by double-click** → run it from Command Prompt with
  `python spare_parts_manager.py` to see any error message.
- **"Issue Date is not valid"** → make sure the date is typed as
  `DD-MM-YYYY`, e.g. `14-06-2026`.
- **Numbers not accepted** → only type digits and a decimal point in the
  Opening Balance / Restock / Stock Issued / Closing Balance / Expenses
  fields (no currency symbols or text).

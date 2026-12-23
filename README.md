# Daily Ledger

Created ledger application on demand of Sanju kaka.

A simple desktop application for recording daily transactions. Every entry is saved directly into a local Excel file (`Daily_Ledger_Template.xlsx`) with live formulas—no internet or extra database needed.

**Compatible with:** Windows 7 / 8.1 / 10 / 11 and macOS.

---

## Installation

### Windows 7 / 10 / 11 (One-Click)
1. Click [`Daily_Ledger_Setup_Windows.bat`](Daily_Ledger_Setup_Windows.bat) above and click **Download raw file**.
2. Double-click the downloaded `Daily_Ledger_Setup_Windows.bat` file.
3. It automatically:
   - Installs the app into `%USERPROFILE%\DailyLedger` *(keeps your existing Excel data safe on re-runs)*
   - Sets up **Python 3.8.10** automatically if missing *(last release for Windows 7)*
   - Creates a **Daily Ledger** shortcut on your Desktop
   - Opens the app right away
4. Next time, just double-click **Daily Ledger** on your Desktop.

> **Offline PC?** Install [Python 3.8.10](https://www.python.org/downloads/release/python-3810/) first (check **Add Python 3.8 to PATH**), then run `Daily_Ledger_Setup_Windows.bat`.

### macOS
1. Click **`<> Code`** → **`Download ZIP`** and unzip the folder.
2. Double-click **`Install_and_Open_Daily_Ledger.command`** *(or **`Daily Ledger.app`**)*.
3. A shortcut is added to your Desktop and the app opens automatically.

### Excel File Only
Want to use just Excel without the app? Download [`Daily_Ledger_Template.xlsx`](Daily_Ledger_Template.xlsx) directly (includes `Daily Ledger`, auto-calculated `Summary`, and customizable `Lists` sheets with formulas and dropdowns already set up).

---

## How to Use

1. **Add an entry**
   - Pick **Debit (Out)** for money spent, **Credit (In)** for money received, or **Both**.
   - Fill in `Date`, `Particular (Narration)`, `Type`, `Payment To Whom`, Amount, and `Mode of Payment` / `Receipt` / `Remark`.
   - Click the **`i`** icon next to any field for a quick explanation.
   - Click **Add Entry** (or press `Enter`).
2. **Edit any saved record**
   - Click **Edit** on a row (or **double-click any cell**) to edit right inside the table.
   - Press `Enter` / **Save** to update, or `Esc` / **✕** to cancel.
3. **Delete or duplicate**
   - Use the copy icon to repeat a similar entry, or the trash icon to delete (with **Undo**).
4. **Search & filter**
   - Use the search bar (`/` shortcut), date buttons (`All`, `Today`, `This Month`, `Last Month`), or `Type` dropdown to filter entries.
5. **Work with your Excel file**
   - Use the green bar at the top to **Open in Excel**, **Reload** edits made in Excel, **Switch File** / **New File**, or **Show File** in Explorer/Finder.
6. **Customize & print**
   - Click the **Settings** (gear) icon to change the title, currency (`₹`, `Rs.`, `$`, etc.), Opening Balance, or suggested Types and Payment Modes.
   - Click **Export CSV** or **Print** anytime for reports or PDFs.

---

## Columns Included

`Sr. No.` (auto) · `Date` · `Particular (Narration)` · `Type (Transaction)` · `Payment To Whom` · `Debit` · `Credit` · `Receipt (Credit)` · `Mode of Payment (Debit)` · `Remark` · `Balance` (auto)

---

## Quick Tips (Windows 7)

- **Close Excel before saving in the app:** Windows locks open `.xlsx` files. Save & close the file in Excel, then click **Reload** in the app.
- **`₹` shows as a box?** Go to **Settings → Currency → Custom symbol** and enter **`Rs.`**.
- **Automatic backups:** Every save keeps a backup copy inside the `.ledger_backups` folder.
- **Privacy:** Your transaction data stays on your computer. Keep personal filled `.xlsx` files outside this folder if pushing code to a public repository.

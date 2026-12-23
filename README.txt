DAILY LEDGER DESKTOP (Excel Database Edition)
==============================================

Works on both macOS and Windows 7 / 10 / 11.
Your data is stored directly inside Daily_Ledger_Template.xlsx (or any .xlsx file you choose).
Zero extra Python packages or internet connection needed.


ON WINDOWS 7
------------
1. One-time requirement: Install Python 3.8.10 (the last Python release supporting Windows 7)
   - Download the 32-bit or 64-bit Windows installer from:
     https://www.python.org/downloads/release/python-3810/
   - IMPORTANT: Check "Add Python 3.8 to PATH" during installation.
   - Chrome 109 or Edge 109 (final versions for Windows 7) opens the app in a clean
     desktop window. Any modern browser also works automatically.

2. Run the app:
   - Double-click "Daily Ledger (Windows Silent).vbs" (no black console window), OR
   - Double-click "Daily Ledger (Windows).bat" (shows startup status messages).

3. Optional Windows 7 notes:
   - If the Rupee symbol shows as a box on an older Windows 7 PC without the Rupee font
     update (KB2496898), click Settings (gear icon) -> Currency -> Custom symbol -> type "Rs."
   - Close the .xlsx file in Microsoft Excel before saving changes inside the desktop app.
     (Windows Excel locks open files; the app warns you if the file is open elsewhere.)


ON MACOS
--------
- Double-click "Daily Ledger.app" in this folder (or drag it to your Dock).


MOVING BETWEEN MAC & WINDOWS 7
------------------------------
- Just copy the entire "Ledger" folder (via USB drive or cloud). The app automatically
  uses the local Daily_Ledger_Template.xlsx inside the folder on whichever PC you open it.


KEY FILES
---------
- Daily_Ledger_Template.xlsx     Your live Excel database (Daily Ledger, Summary, Lists sheets)
- Daily Ledger.app               macOS double-click launcher
- Daily Ledger (Windows).bat     Windows 7/10/11 launcher
- Daily Ledger (Windows Silent).vbs  Windows launcher without console window
- ledger_desktop.py              Local desktop app server (Python 3.8+ stdlib)
- excel_db.py                    Pure-Python .xlsx database reader/writer
- .ledger_backups/               Automatic rolling backup created before every Excel save

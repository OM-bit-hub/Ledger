#!/bin/bash
set -euo pipefail

APP_DIR="$(cd "$(dirname "$0")" && pwd)"
APP_BUNDLE="$APP_DIR/Daily Ledger.app"
DESKTOP_LINK="$HOME/Desktop/Daily Ledger.app"

echo "================================================================"
echo "  Daily Ledger Desktop - One-Click Installer & Launcher (macOS)"
echo "================================================================"
echo ""

echo "[1/3] Checking Python 3 environment..."
if ! command -v python3 >/dev/null 2>&1; then
  echo "      python3 not found. Opening Apple Command Line Tools installer..."
  xcode-select --install || true
  echo "      Please run this file again once installation completes."
  exit 1
fi
echo "      Found: $(command -v python3) ($(python3 --version))"

echo "[2/3] Preparing Daily Ledger.app and Desktop shortcut..."
chmod +x "$APP_BUNDLE/Contents/MacOS/Daily Ledger"
xattr -dr com.apple.quarantine "$APP_BUNDLE" >/dev/null 2>&1 || true

# Ensure Excel database exists
if [ ! -f "$APP_DIR/Daily_Ledger_Template.xlsx" ]; then
  python3 -c "import sys; sys.path.insert(0, '$APP_DIR'); import excel_db; from pathlib import Path; excel_db.write_workbook(Path('$APP_DIR/Daily_Ledger_Template.xlsx'), [])"
fi

# Create Desktop shortcut if not already present
if [ ! -e "$DESKTOP_LINK" ]; then
  ln -s "$APP_BUNDLE" "$DESKTOP_LINK" && echo "      Shortcut created: ~/Desktop/Daily Ledger.app"
else
  echo "      Shortcut already exists on Desktop."
fi

echo "[3/3] Opening Daily Ledger Desktop..."
open "$APP_BUNDLE"
echo ""
echo "Done! You can now launch Daily Ledger anytime from your Desktop or Dock."
sleep 2

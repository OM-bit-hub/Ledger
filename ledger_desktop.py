#!/usr/bin/env python3
"""Daily Ledger Desktop Application.

Runs a lightweight local server backed directly by a local Excel (.xlsx)
workbook as the database, and opens the UI in a dedicated standalone
desktop app window (no browser tabs or address bar).
"""

from __future__ import annotations

import argparse
import json
import mimetypes
import os
import socket
import subprocess
import sys
import threading
import time
import urllib.parse
import uuid
import webbrowser
from http import HTTPStatus
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE_DIR))

import excel_db  # noqa: E402

PREFS_FILE = BASE_DIR / ".ledger_prefs.json"
DEFAULT_EXCEL = BASE_DIR / "Daily_Ledger_Template.xlsx"
IS_WINDOWS = sys.platform == "win32"
IS_MAC = sys.platform == "darwin"

DEFAULT_PREFS = {
    "excelPath": str(DEFAULT_EXCEL),
    "title": "Daily Ledger",
    "subtitle": "Desktop register backed by Excel",
    "currency": "INR",
    "customCurrency": "",
    "showBalanceCol": True,
}


class LedgerStore:
    def __init__(self) -> None:
        self.lock = threading.Lock()
        self.prefs = self._load_prefs()
        self.excel_path = self._resolve_excel_path(self.prefs.get("excelPath", ""))
        self.entries: list[dict] = []
        self.opening_balance = 0.0
        self.default_types = list(excel_db.DEFAULT_TYPES)
        self.default_modes = list(excel_db.DEFAULT_MODES)
        self.report_year = time.localtime().tm_year
        self.last_mtime = 0.0
        self.reload_from_excel(force=True)

    def _resolve_excel_path(self, raw_path: str) -> Path:
        if raw_path:
            p = Path(raw_path)
            if not p.is_absolute():
                p = BASE_DIR / p
            if p.exists():
                return p
            # Handle copying the Ledger folder between macOS and Windows
            sibling = BASE_DIR / p.name
            if sibling.exists():
                return sibling
        return DEFAULT_EXCEL

    def _load_prefs(self) -> dict:
        if PREFS_FILE.exists():
            try:
                data = json.loads(PREFS_FILE.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    merged = {**DEFAULT_PREFS, **data}
                    return merged
            except (OSError, json.JSONDecodeError):
                pass
        return dict(DEFAULT_PREFS)

    def _save_prefs(self) -> None:
        # Store relative filename when inside BASE_DIR so folder stays portable (Mac <-> Windows)
        try:
            rel = self.excel_path.resolve().relative_to(BASE_DIR.resolve())
            self.prefs["excelPath"] = str(rel)
        except ValueError:
            self.prefs["excelPath"] = str(self.excel_path)
        PREFS_FILE.write_text(json.dumps(self.prefs, indent=2), encoding="utf-8")

    def _current_mtime(self) -> float:
        try:
            return self.excel_path.stat().st_mtime
        except OSError:
            return 0.0

    def reload_from_excel(self, force: bool = False) -> bool:
        """Reload if forced or if the .xlsx file was modified externally."""
        mtime = self._current_mtime()
        if not force and self.excel_path.exists() and mtime == self.last_mtime:
            return False
        data = excel_db.read_workbook(self.excel_path)
        self.entries = data["entries"]
        self.opening_balance = data["openingBalance"]
        self.default_types = data["defaultTypes"]
        self.default_modes = data["defaultModes"]
        self.report_year = data["reportYear"]
        self.last_mtime = self._current_mtime()
        return True

    def _persist_to_excel(self) -> None:
        self.entries = excel_db.write_workbook(
            self.excel_path,
            self.entries,
            opening_balance=self.opening_balance,
            types=self.default_types,
            modes=self.default_modes,
            report_year=self.report_year,
        )
        self.last_mtime = self._current_mtime()

    def snapshot(self) -> dict:
        mtime = self._current_mtime()
        external_change = bool(self.excel_path.exists() and mtime > self.last_mtime)
        return {
            "mode": "desktop",
            "excelPath": str(self.excel_path),
            "excelName": self.excel_path.name,
            "excelLocked": excel_db.is_excel_locked(self.excel_path),
            "externalChange": external_change,
            "lastSaved": time.strftime("%H:%M:%S", time.localtime(mtime)) if mtime else "",
            "settings": {
                "title": self.prefs.get("title", DEFAULT_PREFS["title"]),
                "subtitle": self.prefs.get("subtitle", DEFAULT_PREFS["subtitle"]),
                "currency": self.prefs.get("currency", DEFAULT_PREFS["currency"]),
                "customCurrency": self.prefs.get("customCurrency", ""),
                "showBalanceCol": bool(self.prefs.get("showBalanceCol", True)),
                "openingBalance": self.opening_balance,
                "defaultTypes": self.default_types,
                "defaultModes": self.default_modes,
                "reportYear": self.report_year,
            },
            "entries": self.entries,
        }

    def add_entry(self, raw: dict) -> dict:
        with self.lock:
            entry = {
                "id": str(raw.get("id") or uuid.uuid4()),
                "date": excel_db.excel_val_to_iso(raw.get("date", "")) or time.strftime("%Y-%m-%d"),
                "particular": str(raw.get("particular") or "").strip(),
                "type": str(raw.get("type") or "").strip(),
                "payee": str(raw.get("payee") or "").strip(),
                "debit": excel_db._round_money(raw.get("debit", 0)),
                "credit": excel_db._round_money(raw.get("credit", 0)),
                "receipt": str(raw.get("receipt") or "").strip(),
                "paymentMode": str(raw.get("paymentMode") or "").strip(),
                "remark": str(raw.get("remark") or "").strip(),
                "createdAt": int(raw.get("createdAt") or int(time.time() * 1000)),
            }
            self.entries.append(entry)
            self._persist_to_excel()
            snap = self.snapshot()
            snap["savedId"] = entry["id"]
            return snap

    def update_entry(self, entry_id: str, raw: dict) -> tuple[bool, dict]:
        with self.lock:
            for idx, item in enumerate(self.entries):
                if item["id"] == entry_id:
                    self.entries[idx] = {
                        **item,
                        "date": excel_db.excel_val_to_iso(raw.get("date", item["date"])) or item["date"],
                        "particular": str(raw.get("particular", item["particular"])).strip(),
                        "type": str(raw.get("type", item["type"])).strip(),
                        "payee": str(raw.get("payee", item["payee"])).strip(),
                        "debit": excel_db._round_money(raw.get("debit", item["debit"])),
                        "credit": excel_db._round_money(raw.get("credit", item["credit"])),
                        "receipt": str(raw.get("receipt", item["receipt"])).strip(),
                        "paymentMode": str(raw.get("paymentMode", item["paymentMode"])).strip(),
                        "remark": str(raw.get("remark", item["remark"])).strip(),
                    }
                    self._persist_to_excel()
                    return True, self.snapshot()
            return False, self.snapshot()

    def delete_entry(self, entry_id: str) -> tuple[bool, dict]:
        with self.lock:
            before = len(self.entries)
            self.entries = [e for e in self.entries if e["id"] != entry_id]
            if len(self.entries) == before:
                return False, self.snapshot()
            self._persist_to_excel()
            return True, self.snapshot()

    def replace_entries(self, raw_entries: list[dict]) -> dict:
        with self.lock:
            now_ms = int(time.time() * 1000)
            cleaned = []
            for i, raw in enumerate(raw_entries):
                cleaned.append({
                    "id": str(raw.get("id") or uuid.uuid4()),
                    "date": excel_db.excel_val_to_iso(raw.get("date", "")) or time.strftime("%Y-%m-%d"),
                    "particular": str(raw.get("particular") or "").strip(),
                    "type": str(raw.get("type") or "").strip(),
                    "payee": str(raw.get("payee") or "").strip(),
                    "debit": excel_db._round_money(raw.get("debit", 0)),
                    "credit": excel_db._round_money(raw.get("credit", 0)),
                    "receipt": str(raw.get("receipt") or "").strip(),
                    "paymentMode": str(raw.get("paymentMode") or "").strip(),
                    "remark": str(raw.get("remark") or "").strip(),
                    "createdAt": int(raw.get("createdAt") or (now_ms + i)),
                })
            self.entries = cleaned
            self._persist_to_excel()
            return self.snapshot()

    def update_settings(self, raw: dict) -> dict:
        with self.lock:
            if "title" in raw:
                self.prefs["title"] = str(raw["title"]).strip() or DEFAULT_PREFS["title"]
            if "subtitle" in raw:
                self.prefs["subtitle"] = str(raw["subtitle"]).strip() or DEFAULT_PREFS["subtitle"]
            if "currency" in raw:
                self.prefs["currency"] = str(raw["currency"]).strip() or "INR"
            if "customCurrency" in raw:
                self.prefs["customCurrency"] = str(raw["customCurrency"]).strip()
            if "showBalanceCol" in raw:
                self.prefs["showBalanceCol"] = bool(raw["showBalanceCol"])
            self._save_prefs()

            if "openingBalance" in raw:
                self.opening_balance = excel_db._round_signed(raw["openingBalance"])
            if "defaultTypes" in raw and isinstance(raw["defaultTypes"], list):
                types = [str(t).strip() for t in raw["defaultTypes"] if str(t).strip()]
                if types:
                    self.default_types = types
            if "defaultModes" in raw and isinstance(raw["defaultModes"], list):
                modes = [str(m).strip() for m in raw["defaultModes"] if str(m).strip()]
                if modes:
                    self.default_modes = modes
            if "reportYear" in raw:
                try:
                    yr = int(raw["reportYear"])
                    if 1990 <= yr <= 2100:
                        self.report_year = yr
                except (ValueError, TypeError):
                    pass

            self._persist_to_excel()
            return self.snapshot()

    def switch_excel(self, new_path: Path, create_if_missing: bool = False) -> dict:
        with self.lock:
            if create_if_missing and not new_path.suffix.lower() == ".xlsx":
                new_path = new_path.with_suffix(".xlsx")
            if create_if_missing and not new_path.exists():
                excel_db.write_workbook(
                    new_path,
                    [],
                    0.0,
                    self.default_types,
                    self.default_modes,
                    self.report_year,
                )
            self.excel_path = new_path
            self._save_prefs()
            self.reload_from_excel(force=True)
            return self.snapshot()


STORE = LedgerStore()


def _open_file_in_os(target: Path) -> None:
    if IS_WINDOWS:
        os.startfile(str(target))  # type: ignore[attr-defined]
    elif IS_MAC:
        subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])


def _reveal_file_in_os(target: Path) -> None:
    if IS_WINDOWS:
        subprocess.Popen(["explorer", "/select,", str(target.resolve())])
    elif IS_MAC:
        subprocess.Popen(["open", "-R", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target.parent)])


def _choose_open_xlsx() -> Path | None:
    if IS_MAC:
        script = 'POSIX path of (choose file with prompt "Select an Excel Ledger file (.xlsx)" of type {"xlsx"})'
        res = subprocess.run(["osascript", "-e", script], capture_output=True, text=True)
        if res.returncode == 0 and res.stdout.strip():
            return Path(res.stdout.strip())
        return None
    # Windows 7+ & Linux native file dialog via built-in tkinter
    import tkinter as tk
    from tkinter import filedialog

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    try:
        chosen = filedialog.askopenfilename(
            title="Select an Excel Ledger file (.xlsx)",
            filetypes=[("Excel Workbook", "*.xlsx"), ("All files", "*.*")],
        )
    finally:
        root.destroy()
    return Path(chosen) if chosen else None


def _choose_new_xlsx(default_dir: Path) -> Path | None:
    if IS_MAC:
        script = (
            f'POSIX path of (choose file name with prompt "Create a new Excel Ledger database" '
            f'default name "New_Ledger.xlsx" default location POSIX file "{default_dir}")'
        )
        res = subprocess.run(["osascript", "-e", script], capture_output=True, text=True)
        if res.returncode == 0 and res.stdout.strip():
            p = Path(res.stdout.strip())
            if p.suffix.lower() != ".xlsx":
                p = p.with_suffix(".xlsx")
            return p
        return None
    import tkinter as tk
    from tkinter import filedialog

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    try:
        chosen = filedialog.asksaveasfilename(
            title="Create a new Excel Ledger database",
            initialdir=str(default_dir),
            initialfile="New_Ledger.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
    finally:
        root.destroy()
    if not chosen:
        return None
    p = Path(chosen)
    return p if p.suffix.lower() == ".xlsx" else p.with_suffix(".xlsx")


class LedgerHandler(BaseHTTPRequestHandler):
    def log_message(self, format: str, *args) -> None:
        # Keep console quiet
        pass

    def _send_json(self, code: int, payload: dict) -> None:
        body = json.dumps(payload).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def _read_json(self) -> dict:
        length = int(self.headers.get("Content-Length", "0"))
        if length <= 0:
            return {}
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    def do_GET(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        if path == "/api/state":
            with STORE.lock:
                if urllib.parse.parse_qs(parsed.query).get("reload") == ["1"]:
                    STORE.reload_from_excel(force=True)
                self._send_json(HTTPStatus.OK, STORE.snapshot())
            return

        if path == "/api/ping":
            self._send_json(HTTPStatus.OK, {"ok": True})
            return

        # Serve static app files strictly from BASE_DIR
        rel = "index.html" if path in ("/", "") else path.lstrip("/")
        if rel not in ("index.html", "styles.css", "app.js"):
            self._send_json(HTTPStatus.NOT_FOUND, {"error": "Not found"})
            return

        file_path = BASE_DIR / rel
        if not file_path.exists():
            self._send_json(HTTPStatus.NOT_FOUND, {"error": "Missing file"})
            return

        mime, _ = mimetypes.guess_type(str(file_path))
        data = file_path.read_bytes()
        self.send_response(HTTPStatus.OK)
        self.send_header("Content-Type", f"{mime or 'application/octet-stream'}; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(data)

    def do_POST(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        path = parsed.path

        try:
            if path == "/api/entries":
                payload = self._read_json()
                self._send_json(HTTPStatus.OK, STORE.add_entry(payload))
                return

            if path == "/api/entries/replace":
                payload = self._read_json()
                entries = payload.get("entries", [])
                if not isinstance(entries, list):
                    self._send_json(HTTPStatus.BAD_REQUEST, {"error": "entries must be a list"})
                    return
                self._send_json(HTTPStatus.OK, STORE.replace_entries(entries))
                return

            if path == "/api/settings":
                payload = self._read_json()
                self._send_json(HTTPStatus.OK, STORE.update_settings(payload))
                return

            if path == "/api/reload":
                with STORE.lock:
                    STORE.reload_from_excel(force=True)
                    self._send_json(HTTPStatus.OK, STORE.snapshot())
                return

            if path == "/api/open-excel":
                with STORE.lock:
                    target = STORE.excel_path
                _open_file_in_os(target)
                self._send_json(HTTPStatus.OK, {"ok": True})
                return

            if path == "/api/reveal-finder":
                with STORE.lock:
                    target = STORE.excel_path
                _reveal_file_in_os(target)
                self._send_json(HTTPStatus.OK, {"ok": True})
                return

            if path == "/api/choose-excel":
                chosen = _choose_open_xlsx()
                if not chosen:
                    self._send_json(HTTPStatus.OK, {"cancelled": True})
                    return
                snap = STORE.switch_excel(chosen, create_if_missing=False)
                self._send_json(HTTPStatus.OK, snap)
                return

            if path == "/api/new-excel":
                chosen = _choose_new_xlsx(STORE.excel_path.parent)
                if not chosen:
                    self._send_json(HTTPStatus.OK, {"cancelled": True})
                    return
                snap = STORE.switch_excel(chosen, create_if_missing=True)
                self._send_json(HTTPStatus.OK, snap)
                return

            if path == "/api/quit":
                self._send_json(HTTPStatus.OK, {"ok": True})
                threading.Thread(target=lambda: (time.sleep(0.25), os._exit(0)), daemon=True).start()
                return

            self._send_json(HTTPStatus.NOT_FOUND, {"error": "Unknown endpoint"})
        except PermissionError:
            self._send_json(
                HTTPStatus.LOCKED,
                {"error": "Excel file is open in another program. Please save and close it, then try again."},
            )
        except Exception as exc:
            self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})

    def do_PUT(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path.startswith("/api/entries/"):
            entry_id = urllib.parse.unquote(parsed.path[len("/api/entries/"):])
            try:
                payload = self._read_json()
                ok, snap = STORE.update_entry(entry_id, payload)
                if not ok:
                    self._send_json(HTTPStatus.NOT_FOUND, {"error": "Entry not found", **snap})
                    return
                self._send_json(HTTPStatus.OK, snap)
            except PermissionError:
                self._send_json(
                    HTTPStatus.LOCKED,
                    {"error": "Excel file is open in another program. Please save and close it, then try again."},
                )
            except Exception as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})
            return
        self._send_json(HTTPStatus.NOT_FOUND, {"error": "Unknown endpoint"})

    def do_DELETE(self) -> None:
        parsed = urllib.parse.urlparse(self.path)
        if parsed.path.startswith("/api/entries/"):
            entry_id = urllib.parse.unquote(parsed.path[len("/api/entries/"):])
            try:
                ok, snap = STORE.delete_entry(entry_id)
                if not ok:
                    self._send_json(HTTPStatus.NOT_FOUND, {"error": "Entry not found", **snap})
                    return
                self._send_json(HTTPStatus.OK, snap)
            except PermissionError:
                self._send_json(
                    HTTPStatus.LOCKED,
                    {"error": "Excel file is open in another program. Please save and close it, then try again."},
                )
            except Exception as exc:
                self._send_json(HTTPStatus.INTERNAL_SERVER_ERROR, {"error": str(exc)})
            return
        self._send_json(HTTPStatus.NOT_FOUND, {"error": "Unknown endpoint"})


def _find_port(preferred: int = 8787) -> int:
    for port in range(preferred, preferred + 20):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind(("127.0.0.1", port))
                return port
            except OSError:
                continue
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def _find_desktop_browser() -> str | None:
    """Find Chrome or Edge binary for frameless --app desktop window (macOS + Windows 7+)."""
    candidates: list[Path] = []
    if IS_MAC:
        candidates.append(Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"))
    elif IS_WINDOWS:
        pf = os.environ.get("ProgramFiles", r"C:\Program Files")
        pfx86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
        local = os.environ.get("LOCALAPPDATA", "")
        candidates.extend([
            Path(pf) / "Google" / "Chrome" / "Application" / "chrome.exe",
            Path(pfx86) / "Google" / "Chrome" / "Application" / "chrome.exe",
            Path(local) / "Google" / "Chrome" / "Application" / "chrome.exe" if local else Path(),
            Path(pfx86) / "Microsoft" / "Edge" / "Application" / "msedge.exe",
            Path(pf) / "Microsoft" / "Edge" / "Application" / "msedge.exe",
        ])
    for c in candidates:
        if c and str(c) and c.exists():
            return str(c)
    return None


def _launch_desktop_window(url: str) -> None:
    browser_bin = _find_desktop_browser()
    if browser_bin:
        profile_dir = BASE_DIR / ".desktop_profile"
        profile_dir.mkdir(exist_ok=True)
        subprocess.Popen(
            [
                browser_bin,
                f"--app={url}",
                "--window-size=1440,880",
                f"--user-data-dir={profile_dir}",
                "--no-first-run",
                "--no-default-browser-check",
                "--disable-extensions",
            ],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    else:
        webbrowser.open(url)


def main() -> None:
    parser = argparse.ArgumentParser(description="Daily Ledger Desktop App")
    parser.add_argument("--port", type=int, default=8787)
    parser.add_argument("--no-launch", action="store_true", help="Start server without opening window")
    args = parser.parse_args()

    port = _find_port(args.port)
    url = f"http://127.0.0.1:{port}/"
    server = ThreadingHTTPServer(("127.0.0.1", port), LedgerHandler)

    print(f"Daily Ledger Desktop running at {url}")
    print(f"Excel database: {STORE.excel_path}")

    if not args.no_launch:
        threading.Timer(0.3, _launch_desktop_window, args=[url]).start()

    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down Daily Ledger Desktop.")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()

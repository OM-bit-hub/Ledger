"""Pure-stdlib Excel (.xlsx) database engine for Daily Ledger.

Reads and writes Daily_Ledger_Template.xlsx directly while preserving all
3 sheets (Daily Ledger, Summary, Lists), styling, dropdown validations,
AutoFilters, freeze panes, print setup, and live Excel formulas.
"""

from __future__ import annotations

import datetime as dt
import os
import re
import shutil
import uuid
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS = {"m": NS_MAIN}

EXCEL_EPOCH = dt.date(1899, 12, 30)
START_ROW = 7
MIN_END_ROW = 506  # Keep at least 500 formula-ready rows

DEFAULT_TYPES = [
    "Expense",
    "Income",
    "Sales",
    "Purchase",
    "Salary",
    "Rent",
    "Utilities",
    "Office Supplies",
    "Travel",
    "Transfer",
]

DEFAULT_MODES = [
    "Cash",
    "UPI",
    "Bank Transfer",
    "Card",
    "Cheque",
]


def _xml_str(val: object) -> str:
    return escape(str(val), {'"': "&quot;", "'": "&apos;"})


def _round_money(val: object) -> float:
    try:
        n = float(str(val).replace(",", "").replace("₹", "").strip())
    except (ValueError, TypeError):
        return 0.0
    if n < 0:
        return 0.0
    return round(n, 2)


def _round_signed(val: object) -> float:
    try:
        return round(float(str(val).replace(",", "").replace("₹", "").strip()), 2)
    except (ValueError, TypeError):
        return 0.0


def date_to_excel_serial(iso_date: str) -> int | None:
    if not iso_date or not re.match(r"^\d{4}-\d{2}-\d{2}$", iso_date.strip()):
        return None
    try:
        y, m, d = map(int, iso_date.strip().split("-"))
        return (dt.date(y, m, d) - EXCEL_EPOCH).days
    except ValueError:
        return None


def excel_val_to_iso(raw: str | None) -> str:
    if raw is None:
        return ""
    s = str(raw).strip()
    if not s:
        return ""
    # Already ISO YYYY-MM-DD
    if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
        return s
    # Numeric Excel serial date
    try:
        num = float(s)
        if 1 <= num <= 100000:
            d = EXCEL_EPOCH + dt.timedelta(days=int(num))
            return d.isoformat()
    except ValueError:
        pass
    # Common text date formats (DD/MM/YYYY, DD-MM-YYYY, DD-MMM-YYYY)
    for fmt in ("%d/%m/%Y", "%d-%m-%Y", "%d-%b-%Y", "%d %b %Y", "%Y/%m/%d"):
        try:
            return dt.datetime.strptime(s, fmt).date().isoformat()
        except ValueError:
            continue
    return s


def _col_letters(cell_ref: str) -> str:
    m = re.match(r"^([A-Z]+)", cell_ref)
    return m.group(1) if m else ""


def _row_number(cell_ref: str) -> int:
    m = re.search(r"(\d+)$", cell_ref)
    return int(m.group(1)) if m else 0


def _cell_inline(ref: str, text: str, style: int = 0) -> str:
    return f'<c r="{ref}" t="inlineStr" s="{style}"><is><t xml:space="preserve">{_xml_str(text)}</t></is></c>'


def _cell_num(ref: str, val: float | int, style: int = 0) -> str:
    return f'<c r="{ref}" s="{style}"><v>{val}</v></c>'


def _cell_empty(ref: str, style: int = 0) -> str:
    return f'<c r="{ref}" s="{style}"/>'


def _cell_formula(ref: str, formula: str, style: int = 0, cached=None, cached_type: str | None = None) -> str:
    f_tag = f"<f>{_xml_str(formula)}</f>"
    if cached is not None:
        t_attr = f' t="{cached_type}"' if cached_type else ""
        return f'<c r="{ref}"{t_attr} s="{style}">{f_tag}<v>{_xml_str(cached)}</v></c>'
    return f'<c r="{ref}" s="{style}">{f_tag}</c>'


def _build_styles_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="4">
    <numFmt numFmtId="164" formatCode="₹#,##0.00;-₹#,##0.00;&quot;-&quot;"/>
    <numFmt numFmtId="165" formatCode="dd-mmm-yyyy"/>
    <numFmt numFmtId="166" formatCode="mmm yyyy"/>
    <numFmt numFmtId="167" formatCode="#,##0"/>
  </numFmts>
  <fonts count="12">
    <font><sz val="10"/><color rgb="FF111827"/><name val="Calibri"/></font>
    <font><b/><sz val="14"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><i/><sz val="9"/><color rgb="FF4B5563"/><name val="Calibri"/></font>
    <font><b/><sz val="8.5"/><color rgb="FF475569"/><name val="Calibri"/></font>
    <font><b/><sz val="11.5"/><color rgb="FF1E3A5F"/><name val="Calibri"/></font>
    <font><b/><sz val="11.5"/><color rgb="FF047857"/><name val="Calibri"/></font>
    <font><b/><sz val="11.5"/><color rgb="FFB91C1C"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><sz val="9.5"/><color rgb="FF64748B"/><name val="Calibri"/></font>
    <font><sz val="10"/><color rgb="FFB91C1C"/><name val="Calibri"/></font>
    <font><sz val="10"/><color rgb="FF047857"/><name val="Calibri"/></font>
    <font><b/><sz val="10"/><color rgb="FF1E3A5F"/><name val="Calibri"/></font>
  </fonts>
  <fills count="9">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E3A5F"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEEF3F8"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF9C3"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFECFDF5"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEF2F2"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF8FAFC"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="4">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD1D5DB"/></left>
      <right style="thin"><color rgb="FFD1D5DB"/></right>
      <top style="thin"><color rgb="FFD1D5DB"/></top>
      <bottom style="thin"><color rgb="FFD1D5DB"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FF1E3A5F"/></top>
      <bottom style="medium"><color rgb="FF1E3A5F"/></bottom>
      <diagonal/>
    </border>
    <border>
      <left/><right/><top/>
      <bottom style="medium"><color rgb="FF1E3A5F"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="33">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="3" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="4" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="5" fillId="5" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="6" fillId="6" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="4" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="167" fontId="4" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="5" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="7" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="8" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="8" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="0" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" wrapText="1"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="165" fontId="0" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="164" fontId="9" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="9" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="10" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="10" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="11" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="164" fontId="11" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="0" fontId="11" fillId="3" borderId="3" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center" indent="1"/></xf>
    <xf numFmtId="0" fontId="11" fillId="8" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="164" fontId="11" fillId="8" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>
    <xf numFmtId="167" fontId="11" fillId="8" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="4" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="166" fontId="0" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
    <xf numFmtId="167" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="167" fontId="0" fillId="7" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
  <dxfs count="2">
    <dxf><font><b/><color rgb="FFB91C1C"/></font></dxf>
    <dxf><font><b/><color rgb="FF047857"/></font></dxf>
  </dxfs>
</styleSheet>"""


def is_excel_locked(path: Path) -> bool:
    lock_file = path.parent / f"~${path.name}"
    if lock_file.exists():
        return True
    # On Windows, Excel holds a mandatory exclusive lock on the open .xlsx file
    if os.name == "nt" and path.exists():
        try:
            with open(path, "r+b"):
                return False
        except PermissionError:
            return True
        except OSError:
            return False
    return False


def _parse_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    out = []
    for si in root.findall("m:si", NS):
        parts = [t.text or "" for t in si.findall(".//m:t", NS)]
        out.append("".join(parts))
    return out


def _read_cell_text(c_elem: ET.Element, shared: list[str]) -> str:
    t_attr = c_elem.attrib.get("t", "")
    if t_attr == "inlineStr":
        return "".join(t.text or "" for t in c_elem.findall(".//m:t", NS))
    v = c_elem.find("m:v", NS)
    if v is None or v.text is None:
        return ""
    if t_attr == "s":
        try:
            idx = int(v.text)
            return shared[idx] if 0 <= idx < len(shared) else ""
        except ValueError:
            return ""
    return v.text


def _find_sheet_paths(zf: zipfile.ZipFile) -> dict[str, str]:
    """Return mapping of sheet name -> zip path (e.g. 'xl/worksheets/sheet1.xml')."""
    if "xl/workbook.xml" not in zf.namelist():
        return {}
    wb = ET.fromstring(zf.read("xl/workbook.xml"))
    rels_xml = zf.read("xl/_rels/workbook.xml.rels")
    rels = ET.fromstring(rels_xml)
    rid_to_target = {}
    for rel in rels:
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target", "")
        if rid and target:
            target = target.lstrip("/")
            if not target.startswith("xl/"):
                target = "xl/" + target
            rid_to_target[rid] = target

    ns_r = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    result = {}
    for sheet in wb.findall(".//m:sheets/m:sheet", NS):
        name = sheet.attrib.get("name", "")
        rid = sheet.attrib.get(ns_r, "")
        if name and rid in rid_to_target:
            result[name] = rid_to_target[rid]
    return result


def read_workbook(path: Path) -> dict:
    """Read entries, opening balance, report year, and lists from an .xlsx file."""
    if not path.exists():
        # Create a clean new workbook automatically
        write_workbook(path, [], 0.0, DEFAULT_TYPES, DEFAULT_MODES, dt.date.today().year)

    with zipfile.ZipFile(path, "r") as zf:
        shared = _parse_shared_strings(zf)
        sheets = _find_sheet_paths(zf)

        # Read Lists sheet
        types: list[str] = []
        modes: list[str] = []
        lists_path = sheets.get("Lists")
        if lists_path and lists_path in zf.namelist():
            root = ET.fromstring(zf.read(lists_path))
            for row in root.findall(".//m:sheetData/m:row", NS):
                rnum = int(row.attrib.get("r", "0"))
                if rnum < 2:
                    continue
                for c in row.findall("m:c", NS):
                    col = _col_letters(c.attrib.get("r", ""))
                    val = _read_cell_text(c, shared).strip()
                    if not val:
                        continue
                    if col == "A":
                        types.append(val)
                    elif col == "B":
                        modes.append(val)

        if not types:
            types = list(DEFAULT_TYPES)
        if not modes:
            modes = list(DEFAULT_MODES)

        # Read Report Year from Summary sheet
        report_year = dt.date.today().year
        summary_path = sheets.get("Summary")
        if summary_path and summary_path in zf.namelist():
            root = ET.fromstring(zf.read(summary_path))
            for c in root.findall(".//m:sheetData/m:row[@r='3']/m:c[@r='B3']", NS):
                try:
                    yr = int(float(_read_cell_text(c, shared)))
                    if 1990 <= yr <= 2100:
                        report_year = yr
                except ValueError:
                    pass

        # Read Daily Ledger sheet (fallback to first sheet)
        ledger_path = sheets.get("Daily Ledger") or (next(iter(sheets.values()), None))
        opening_balance = 0.0
        entries = []

        if ledger_path and ledger_path in zf.namelist():
            root = ET.fromstring(zf.read(ledger_path))
            base_ts = int(dt.datetime.now().timestamp() * 1000)

            for row in root.findall(".//m:sheetData/m:row", NS):
                rnum = int(row.attrib.get("r", "0"))
                if rnum == 4:
                    for c in row.findall("m:c", NS):
                        if c.attrib.get("r") == "A4":
                            opening_balance = _round_signed(_read_cell_text(c, shared))
                    continue

                if rnum < START_ROW:
                    continue

                vals: dict[str, str] = {}
                for c in row.findall("m:c", NS):
                    col = _col_letters(c.attrib.get("r", ""))
                    if col in ("B", "C", "D", "E", "F", "G", "H", "I", "J"):
                        vals[col] = _read_cell_text(c, shared).strip()

                date_iso = excel_val_to_iso(vals.get("B", ""))
                particular = vals.get("C", "")
                tx_type = vals.get("D", "")
                payee = vals.get("E", "")
                debit = _round_money(vals.get("F", ""))
                credit = _round_money(vals.get("G", ""))
                receipt = vals.get("H", "")
                payment_mode = vals.get("I", "")
                remark = vals.get("J", "")

                # Ignore blank formula-only rows
                if not any([date_iso, particular, tx_type, payee, debit > 0, credit > 0, receipt, payment_mode, remark]):
                    continue

                entries.append({
                    "id": str(uuid.uuid5(uuid.NAMESPACE_DNS, f"{path.resolve()}|row|{rnum}|{date_iso}|{particular}|{debit}|{credit}")),
                    "date": date_iso or dt.date.today().isoformat(),
                    "particular": particular,
                    "type": tx_type,
                    "payee": payee,
                    "debit": debit,
                    "credit": credit,
                    "receipt": receipt,
                    "paymentMode": payment_mode,
                    "remark": remark,
                    "createdAt": base_ts + rnum,
                })

    return {
        "entries": entries,
        "openingBalance": opening_balance,
        "defaultTypes": types,
        "defaultModes": modes,
        "reportYear": report_year,
    }


def _normalize_entries(entries: list[dict]) -> list[dict]:
    normalized = []
    today = dt.date.today().isoformat()
    for i, raw in enumerate(entries):
        date_str = excel_val_to_iso(raw.get("date", "")) or today
        normalized.append({
            "id": str(raw.get("id") or uuid.uuid4()),
            "date": date_str,
            "particular": str(raw.get("particular") or "").strip(),
            "type": str(raw.get("type") or "").strip(),
            "payee": str(raw.get("payee") or "").strip(),
            "debit": _round_money(raw.get("debit", 0)),
            "credit": _round_money(raw.get("credit", 0)),
            "receipt": str(raw.get("receipt") or "").strip(),
            "paymentMode": str(raw.get("paymentMode") or "").strip(),
            "remark": str(raw.get("remark") or "").strip(),
            "createdAt": int(raw.get("createdAt") or i),
        })
    normalized.sort(key=lambda e: (e["date"], e["createdAt"]))
    return normalized


def _build_ledger_sheet_xml(entries: list[dict], opening_balance: float, end_row: int) -> str:
    total_credit = round(sum(e["credit"] for e in entries), 2)
    total_debit = round(sum(e["debit"] for e in entries), 2)
    closing_balance = round(opening_balance + total_credit - total_debit, 2)
    credit_count = sum(1 for e in entries if e["credit"] > 0)
    debit_count = sum(1 for e in entries if e["debit"] > 0)

    rows_xml = []

    # Row 1: Title
    r1_cells = [_cell_inline("A1", "DAILY LEDGER  —  TRANSACTION REGISTER", 1)]
    r1_cells.extend(_cell_empty(f"{col}1", 1) for col in "BCDEFGHIJK")
    rows_xml.append(f'<row r="1" ht="30" customHeight="1">{"".join(r1_cells)}</row>')

    # Row 2: Subtitle
    note = (
        "Synced with Daily Ledger Desktop App.  Sr. No. & Balance calculate automatically.  "
        "Yellow cell (A4) = Opening Balance.  Customize dropdown options in the 'Lists' sheet."
    )
    r2_cells = [_cell_inline("A2", note, 2)]
    r2_cells.extend(_cell_empty(f"{col}2", 2) for col in "BCDEFGHIJK")
    rows_xml.append(f'<row r="2" ht="20" customHeight="1">{"".join(r2_cells)}</row>')

    # Row 3: Summary labels
    r3_cells = [
        _cell_inline("A3", "Opening Balance (Edit)", 3),
        _cell_empty("B3", 3),
        _cell_inline("C3", "Total Credit (In)", 3),
        _cell_inline("D3", "Total Debit (Out)", 3),
        _cell_empty("E3", 3),
        _cell_inline("F3", "Closing / Net Balance", 3),
        _cell_empty("G3", 3),
        _cell_inline("H3", "Total Entries", 3),
        _cell_inline("I3", "Credit Entries", 3),
        _cell_inline("J3", "Debit Entries", 3),
        _cell_inline("K3", "Status", 3),
    ]
    rows_xml.append(f'<row r="3" ht="18" customHeight="1">{"".join(r3_cells)}</row>')

    # Row 4: Summary live formulas + cached values
    r4_cells = [
        _cell_num("A4", opening_balance, 4),
        _cell_empty("B4", 4),
        _cell_formula("C4", f"SUM(G{START_ROW}:G{end_row})", 5, cached=total_credit),
        _cell_formula("D4", f"SUM(F{START_ROW}:F{end_row})", 6, cached=total_debit),
        _cell_empty("E4", 6),
        _cell_formula("F4", "A4+C4-D4", 7, cached=closing_balance),
        _cell_empty("G4", 7),
        _cell_formula("H4", f"COUNT(A{START_ROW}:A{end_row})", 8, cached=len(entries)),
        _cell_formula("I4", f'COUNTIF(G{START_ROW}:G{end_row},">0")', 8, cached=credit_count),
        _cell_formula("J4", f'COUNTIF(F{START_ROW}:F{end_row},">0")', 8, cached=debit_count),
        _cell_formula(
            "K4",
            f'IF(ROUND(F4,2)=ROUND(A4+SUM(G{START_ROW}:G{end_row})-SUM(F{START_ROW}:F{end_row}),2),"Balanced","Check")',
            9,
            cached="Balanced",
            cached_type="str",
        ),
    ]
    rows_xml.append(f'<row r="4" ht="26" customHeight="1">{"".join(r4_cells)}</row>')

    # Row 5: Spacer
    rows_xml.append('<row r="5" ht="8" customHeight="1"/>')

    # Row 6: Headers
    headers = [
        ("A6", "Sr. No."),
        ("B6", "Date"),
        ("C6", "Particular\n(Narration)"),
        ("D6", "Type\n(Transaction)"),
        ("E6", "Payment\nTo Whom"),
        ("F6", "Debit\n(Money Out)"),
        ("G6", "Credit\n(Money In)"),
        ("H6", "Receipt\n(Credit)"),
        ("I6", "Mode of Payment\n(Debit)"),
        ("J6", "Remark"),
        ("K6", "Balance\n(Auto)"),
    ]
    r6_cells = [_cell_inline(ref, title, 10) for ref, title in headers]
    rows_xml.append(f'<row r="6" ht="38" customHeight="1">{"".join(r6_cells)}</row>')

    # Data & formula rows
    running = round(opening_balance, 2)
    for idx in range(end_row - START_ROW + 1):
        r = START_ROW + idx
        alt = idx % 2 == 1
        s_sr = 12 if alt else 11
        s_txt = 14 if alt else 13
        s_dt = 16 if alt else 15
        s_dr = 18 if alt else 17
        s_cr = 20 if alt else 19
        s_bal = 22 if alt else 21

        sr_f = f'IF(OR(B{r}<>"",C{r}<>"",F{r}<>"",G{r}<>""),ROW()-{START_ROW - 1},"")'
        bal_f = f'IF(OR(F{r}<>"",G{r}<>""),$A$4+SUM($G${START_ROW}:G{r})-SUM($F${START_ROW}:F{r}),"")'

        if idx < len(entries):
            e = entries[idx]
            running = round(running + e["credit"] - e["debit"], 2)
            serial = date_to_excel_serial(e["date"])
            date_cell = _cell_num(f"B{r}", serial, s_dt) if serial is not None else _cell_inline(f"B{r}", e["date"], s_dt)
            debit_cell = _cell_num(f"F{r}", e["debit"], s_dr) if e["debit"] > 0 else _cell_empty(f"F{r}", s_dr)
            credit_cell = _cell_num(f"G{r}", e["credit"], s_cr) if e["credit"] > 0 else _cell_empty(f"G{r}", s_cr)
            bal_cached = running if (e["debit"] > 0 or e["credit"] > 0) else ""
            bal_type = None if (e["debit"] > 0 or e["credit"] > 0) else "str"

            row_cells = [
                _cell_formula(f"A{r}", sr_f, s_sr, cached=idx + 1),
                date_cell,
                _cell_inline(f"C{r}", e["particular"], s_txt) if e["particular"] else _cell_empty(f"C{r}", s_txt),
                _cell_inline(f"D{r}", e["type"], s_txt) if e["type"] else _cell_empty(f"D{r}", s_txt),
                _cell_inline(f"E{r}", e["payee"], s_txt) if e["payee"] else _cell_empty(f"E{r}", s_txt),
                debit_cell,
                credit_cell,
                _cell_inline(f"H{r}", e["receipt"], s_txt) if e["receipt"] else _cell_empty(f"H{r}", s_txt),
                _cell_inline(f"I{r}", e["paymentMode"], s_txt) if e["paymentMode"] else _cell_empty(f"I{r}", s_txt),
                _cell_inline(f"J{r}", e["remark"], s_txt) if e["remark"] else _cell_empty(f"J{r}", s_txt),
                _cell_formula(f"K{r}", bal_f, s_bal, cached=bal_cached, cached_type=bal_type),
            ]
        else:
            row_cells = [
                _cell_formula(f"A{r}", sr_f, s_sr, cached="", cached_type="str"),
                _cell_empty(f"B{r}", s_dt),
                _cell_empty(f"C{r}", s_txt),
                _cell_empty(f"D{r}", s_txt),
                _cell_empty(f"E{r}", s_txt),
                _cell_empty(f"F{r}", s_dr),
                _cell_empty(f"G{r}", s_cr),
                _cell_empty(f"H{r}", s_txt),
                _cell_empty(f"I{r}", s_txt),
                _cell_empty(f"J{r}", s_txt),
                _cell_formula(f"K{r}", bal_f, s_bal, cached="", cached_type="str"),
            ]

        rows_xml.append(f'<row r="{r}" ht="20" customHeight="1">{"".join(row_cells)}</row>')

    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:K{end_row}"/>
  <sheetViews>
    <sheetView tabSelected="1" workbookViewId="0">
      <pane ySplit="6" topLeftCell="A7" activePane="bottomLeft" state="frozen"/>
      <selection pane="bottomLeft" activeCell="B{min(end_row, START_ROW + len(entries))}" sqref="B{min(end_row, START_ROW + len(entries))}"/>
    </sheetView>
  </sheetViews>
  <sheetFormatPr defaultRowHeight="20"/>
  <cols>
    <col min="1" max="1" width="11" customWidth="1"/>
    <col min="2" max="2" width="15" customWidth="1"/>
    <col min="3" max="3" width="30" customWidth="1"/>
    <col min="4" max="4" width="19" customWidth="1"/>
    <col min="5" max="5" width="22" customWidth="1"/>
    <col min="6" max="6" width="17" customWidth="1"/>
    <col min="7" max="7" width="17" customWidth="1"/>
    <col min="8" max="8" width="21" customWidth="1"/>
    <col min="9" max="9" width="24" customWidth="1"/>
    <col min="10" max="10" width="24" customWidth="1"/>
    <col min="11" max="11" width="18" customWidth="1"/>
  </cols>
  <sheetData>{"".join(rows_xml)}</sheetData>
  <autoFilter ref="A6:K{end_row}"/>
  <mergeCells count="8">
    <mergeCell ref="A1:K1"/>
    <mergeCell ref="A2:K2"/>
    <mergeCell ref="A3:B3"/>
    <mergeCell ref="D3:E3"/>
    <mergeCell ref="F3:G3"/>
    <mergeCell ref="A4:B4"/>
    <mergeCell ref="D4:E4"/>
    <mergeCell ref="F4:G4"/>
  </mergeCells>
  <conditionalFormatting sqref="K{START_ROW}:K{end_row} F4">
    <cfRule type="cellIs" dxfId="0" priority="1" operator="lessThan"><formula>0</formula></cfRule>
  </conditionalFormatting>
  <conditionalFormatting sqref="F4">
    <cfRule type="cellIs" dxfId="1" priority="2" operator="greaterThan"><formula>0</formula></cfRule>
  </conditionalFormatting>
  <dataValidations count="3">
    <dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorStyle="information"
      promptTitle="Transaction Type" prompt="Choose from list or type your own" sqref="D{START_ROW}:D{end_row}">
      <formula1>Lists!$A$2:$A$25</formula1>
    </dataValidation>
    <dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorStyle="information"
      promptTitle="Receipt (Credit)" prompt="Choose method or type receipt ref (e.g., RCP-101 · UPI)" sqref="H{START_ROW}:H{end_row}">
      <formula1>Lists!$B$2:$B$15</formula1>
    </dataValidation>
    <dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" errorStyle="information"
      promptTitle="Mode of Payment" prompt="Choose payment mode or type custom" sqref="I{START_ROW}:I{end_row}">
      <formula1>Lists!$B$2:$B$15</formula1>
    </dataValidation>
  </dataValidations>
  <pageMargins left="0.3" right="0.3" top="0.4" bottom="0.4" header="0.2" footer="0.2"/>
  <pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0" paperSize="9"/>
</worksheet>"""


def _build_summary_sheet_xml(
    entries: list[dict],
    types: list[str],
    modes: list[str],
    report_year: int,
    end_row: int,
) -> str:
    rows_xml = []

    r1 = [_cell_inline("A1", "LEDGER SUMMARY  —  AUTO-CALCULATED REPORT", 1)]
    r1.extend(_cell_empty(f"{col}1", 1) for col in "BCDEFGHI")
    rows_xml.append(f'<row r="1" ht="30" customHeight="1">{"".join(r1)}</row>')
    rows_xml.append('<row r="2" ht="10" customHeight="1"/>')

    r3 = [
        _cell_inline("A3", "Report Year (Edit):", 3),
        _cell_num("B3", report_year, 27),
        _cell_inline("C3", "All figures below update automatically from the Daily Ledger sheet.", 2),
    ]
    r3.extend(_cell_empty(f"{col}3", 2) for col in "DEFGHI")
    rows_xml.append(f'<row r="3" ht="22" customHeight="1">{"".join(r3)}</row>')

    r4 = [
        _cell_inline("A4", "MONTHLY BREAKDOWN", 23),
        _cell_empty("B4", 23),
        _cell_empty("C4", 23),
        _cell_empty("D4", 23),
        _cell_empty("E4", 23),
        _cell_empty("F4", 0),
        _cell_inline("G4", "PAYMENT MODE (DEBIT)", 23),
        _cell_empty("H4", 23),
        _cell_empty("I4", 23),
    ]
    rows_xml.append(f'<row r="4" ht="22" customHeight="1">{"".join(r4)}</row>')

    r5 = [
        _cell_inline("A5", "Month", 10),
        _cell_inline("B5", "Entries", 10),
        _cell_inline("C5", "Total Credit", 10),
        _cell_inline("D5", "Total Debit", 10),
        _cell_inline("E5", "Net (Cr − Dr)", 10),
        _cell_empty("F5", 0),
        _cell_inline("G5", "Mode of Payment", 10),
        _cell_inline("H5", "Entries", 10),
        _cell_inline("I5", "Total Debit", 10),
    ]
    rows_xml.append(f'<row r="5" ht="24" customHeight="1">{"".join(r5)}</row>')

    # Precompute monthly cached values
    yr_entries_tot = 0
    yr_credit_tot = 0.0
    yr_debit_tot = 0.0
    mode_tot_cnt = 0
    mode_tot_dr = 0.0

    for m in range(1, 13):
        r = 5 + m
        alt = m % 2 == 0
        s_lbl = 29 if alt else 28
        s_int = 31 if alt else 30
        s_cr = 20 if alt else 19
        s_dr = 18 if alt else 17
        s_net = 22 if alt else 21
        s_txt = 14 if alt else 13

        month_serial = (dt.date(report_year, m, 1) - EXCEL_EPOCH).days
        prefix = f"{report_year}-{m:02d}-"
        m_rows = [e for e in entries if e["date"].startswith(prefix)]
        m_cnt = len(m_rows)
        m_cr = round(sum(e["credit"] for e in m_rows), 2)
        m_dr = round(sum(e["debit"] for e in m_rows), 2)
        m_net = round(m_cr - m_dr, 2)
        yr_entries_tot += m_cnt
        yr_credit_tot = round(yr_credit_tot + m_cr, 2)
        yr_debit_tot = round(yr_debit_tot + m_dr, 2)

        cells = [
            _cell_formula(f"A{r}", f"DATE($B$3,{m},1)", s_lbl, cached=month_serial),
            _cell_formula(
                f"B{r}",
                f"COUNTIFS('Daily Ledger'!$B${START_ROW}:$B${end_row},\">=\"&A{r},'Daily Ledger'!$B${START_ROW}:$B${end_row},\"<=\"&EOMONTH(A{r},0))",
                s_int,
                cached=m_cnt,
            ),
            _cell_formula(
                f"C{r}",
                f"SUMIFS('Daily Ledger'!$G${START_ROW}:$G${end_row},'Daily Ledger'!$B${START_ROW}:$B${end_row},\">=\"&A{r},'Daily Ledger'!$B${START_ROW}:$B${end_row},\"<=\"&EOMONTH(A{r},0))",
                s_cr,
                cached=m_cr,
            ),
            _cell_formula(
                f"D{r}",
                f"SUMIFS('Daily Ledger'!$F${START_ROW}:$F${end_row},'Daily Ledger'!$B${START_ROW}:$B${end_row},\">=\"&A{r},'Daily Ledger'!$B${START_ROW}:$B${end_row},\"<=\"&EOMONTH(A{r},0))",
                s_dr,
                cached=m_dr,
            ),
            _cell_formula(f"E{r}", f"C{r}-D{r}", s_net, cached=m_net),
            _cell_empty(f"F{r}", 0),
        ]

        if m <= 10:
            lr = m + 1
            mode_name = modes[m - 1] if (m - 1) < len(modes) else ""
            if mode_name:
                m_match = [e for e in entries if e["paymentMode"].lower() == mode_name.lower()]
                mc = len(m_match)
                md = round(sum(e["debit"] for e in m_match), 2)
                mode_tot_cnt += mc
                mode_tot_dr = round(mode_tot_dr + md, 2)
                cells.extend([
                    _cell_formula(f"G{r}", f'IF(Lists!B{lr}="","",Lists!B{lr})', s_txt, cached=mode_name, cached_type="str"),
                    _cell_formula(f"H{r}", f'IF(G{r}="","",COUNTIF(\'Daily Ledger\'!$I${START_ROW}:$I${end_row},G{r}))', s_int, cached=mc),
                    _cell_formula(f"I{r}", f'IF(G{r}="","",SUMIF(\'Daily Ledger\'!$I${START_ROW}:$I${end_row},G{r},\'Daily Ledger\'!$F${START_ROW}:$F${end_row}))', s_dr, cached=md),
                ])
            else:
                cells.extend([
                    _cell_formula(f"G{r}", f'IF(Lists!B{lr}="","",Lists!B{lr})', s_txt, cached="", cached_type="str"),
                    _cell_formula(f"H{r}", f'IF(G{r}="","",COUNTIF(\'Daily Ledger\'!$I${START_ROW}:$I${end_row},G{r}))', s_int, cached="", cached_type="str"),
                    _cell_formula(f"I{r}", f'IF(G{r}="","",SUMIF(\'Daily Ledger\'!$I${START_ROW}:$I${end_row},G{r},\'Daily Ledger\'!$F${START_ROW}:$F${end_row}))', s_dr, cached="", cached_type="str"),
                ])
        elif m == 11:
            cells.extend([
                _cell_inline(f"G{r}", "Total", 24),
                _cell_formula(f"H{r}", "SUM(H6:H15)", 26, cached=mode_tot_cnt),
                _cell_formula(f"I{r}", "SUM(I6:I15)", 25, cached=mode_tot_dr),
            ])

        rows_xml.append(f'<row r="{r}" ht="20" customHeight="1">{"".join(cells)}</row>')

    yr_net_tot = round(yr_credit_tot - yr_debit_tot, 2)
    r18 = [
        _cell_inline("A18", "Total (Year)", 24),
        _cell_formula("B18", "SUM(B6:B17)", 26, cached=yr_entries_tot),
        _cell_formula("C18", "SUM(C6:C17)", 25, cached=yr_credit_tot),
        _cell_formula("D18", "SUM(D6:D17)", 25, cached=yr_debit_tot),
        _cell_formula("E18", "SUM(E6:E17)", 25, cached=yr_net_tot),
    ]
    rows_xml.append(f'<row r="18" ht="23" customHeight="1">{"".join(r18)}</row>')
    rows_xml.append('<row r="19" ht="14" customHeight="1"/>')

    r20 = [_cell_inline("A20", "TYPE / CATEGORY BREAKDOWN", 23)] + [_cell_empty(f"{c}20", 23) for c in "BCDE"]
    rows_xml.append(f'<row r="20" ht="22" customHeight="1">{"".join(r20)}</row>')

    r21 = [
        _cell_inline("A21", "Type (Transaction)", 10),
        _cell_inline("B21", "Entries", 10),
        _cell_inline("C21", "Total Credit", 10),
        _cell_inline("D21", "Total Debit", 10),
        _cell_inline("E21", "Net (Cr − Dr)", 10),
    ]
    rows_xml.append(f'<row r="21" ht="24" customHeight="1">{"".join(r21)}</row>')

    type_tot_cnt = 0
    type_tot_cr = 0.0
    type_tot_dr = 0.0
    for idx in range(20):
        r = 22 + idx
        lr = 2 + idx
        alt = idx % 2 == 1
        s_txt = 14 if alt else 13
        s_int = 31 if alt else 30
        s_cr = 20 if alt else 19
        s_dr = 18 if alt else 17
        s_net = 22 if alt else 21
        t_name = types[idx] if idx < len(types) else ""
        if t_name:
            t_match = [e for e in entries if e["type"].lower() == t_name.lower()]
            tc = len(t_match)
            tcr = round(sum(e["credit"] for e in t_match), 2)
            tdr = round(sum(e["debit"] for e in t_match), 2)
            tnet = round(tcr - tdr, 2)
            type_tot_cnt += tc
            type_tot_cr = round(type_tot_cr + tcr, 2)
            type_tot_dr = round(type_tot_dr + tdr, 2)
            cells = [
                _cell_formula(f"A{r}", f'IF(Lists!A{lr}="","",Lists!A{lr})', s_txt, cached=t_name, cached_type="str"),
                _cell_formula(f"B{r}", f'IF(A{r}="","",COUNTIF(\'Daily Ledger\'!$D${START_ROW}:$D${end_row},A{r}))', s_int, cached=tc),
                _cell_formula(f"C{r}", f'IF(A{r}="","",SUMIF(\'Daily Ledger\'!$D${START_ROW}:$D${end_row},A{r},\'Daily Ledger\'!$G${START_ROW}:$G${end_row}))', s_cr, cached=tcr),
                _cell_formula(f"D{r}", f'IF(A{r}="","",SUMIF(\'Daily Ledger\'!$D${START_ROW}:$D${end_row},A{r},\'Daily Ledger\'!$F${START_ROW}:$F${end_row}))', s_dr, cached=tdr),
                _cell_formula(f"E{r}", f'IF(A{r}="","",C{r}-D{r})', s_net, cached=tnet),
            ]
        else:
            cells = [
                _cell_formula(f"A{r}", f'IF(Lists!A{lr}="","",Lists!A{lr})', s_txt, cached="", cached_type="str"),
                _cell_formula(f"B{r}", f'IF(A{r}="","",COUNTIF(\'Daily Ledger\'!$D${START_ROW}:$D${end_row},A{r}))', s_int, cached="", cached_type="str"),
                _cell_formula(f"C{r}", f'IF(A{r}="","",SUMIF(\'Daily Ledger\'!$D${START_ROW}:$D${end_row},A{r},\'Daily Ledger\'!$G${START_ROW}:$G${end_row}))', s_cr, cached="", cached_type="str"),
                _cell_formula(f"D{r}", f'IF(A{r}="","",SUMIF(\'Daily Ledger\'!$D${START_ROW}:$D${end_row},A{r},\'Daily Ledger\'!$F${START_ROW}:$F${end_row}))', s_dr, cached="", cached_type="str"),
                _cell_formula(f"E{r}", f'IF(A{r}="","",C{r}-D{r})', s_net, cached="", cached_type="str"),
            ]
        rows_xml.append(f'<row r="{r}" ht="20" customHeight="1">{"".join(cells)}</row>')

    r42 = [
        _cell_inline("A42", "Total (Listed Types)", 24),
        _cell_formula("B42", "SUM(B22:B41)", 26, cached=type_tot_cnt),
        _cell_formula("C42", "SUM(C22:C41)", 25, cached=type_tot_cr),
        _cell_formula("D42", "SUM(D22:D41)", 25, cached=type_tot_dr),
        _cell_formula("E42", "SUM(E22:E41)", 25, cached=round(type_tot_cr - type_tot_dr, 2)),
    ]
    rows_xml.append(f'<row r="42" ht="23" customHeight="1">{"".join(r42)}</row>')

    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>
  <dimension ref="A1:I42"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="20"/>
  <cols>
    <col min="1" max="1" width="24" customWidth="1"/>
    <col min="2" max="2" width="11" customWidth="1"/>
    <col min="3" max="5" width="18" customWidth="1"/>
    <col min="6" max="6" width="4" customWidth="1"/>
    <col min="7" max="7" width="24" customWidth="1"/>
    <col min="8" max="8" width="11" customWidth="1"/>
    <col min="9" max="9" width="18" customWidth="1"/>
  </cols>
  <sheetData>{"".join(rows_xml)}</sheetData>
  <mergeCells count="5">
    <mergeCell ref="A1:I1"/>
    <mergeCell ref="C3:I3"/>
    <mergeCell ref="A4:E4"/>
    <mergeCell ref="G4:I4"/>
    <mergeCell ref="A20:E20"/>
  </mergeCells>
  <pageMargins left="0.35" right="0.35" top="0.4" bottom="0.4" header="0.2" footer="0.2"/>
  <pageSetup orientation="landscape" fitToWidth="1" fitToHeight="1" paperSize="9"/>
</worksheet>"""


def _build_lists_sheet_xml(types: list[str], modes: list[str]) -> str:
    rows_xml = [
        f'<row r="1" ht="26" customHeight="1">'
        f'{_cell_inline("A1", "Type (Transaction)", 10)}'
        f'{_cell_inline("B1", "Mode of Payment / Receipt", 10)}'
        f'{_cell_inline("C1", "How to Customize", 10)}'
        f'</row>'
    ]
    notes = {
        2: "Edit, replace, or add your own Transaction Types in Column A (rows 2–25).",
        3: "Edit, replace, or add Payment / Receipt modes in Column B (rows 2–15).",
        4: "All dropdowns in 'Daily Ledger' and tables in 'Summary' update automatically.",
    }
    for r in range(2, 26):
        idx = r - 2
        t_cell = _cell_inline(f"A{r}", types[idx], 32) if idx < len(types) else _cell_empty(f"A{r}", 32)
        m_cell = (
            _cell_inline(f"B{r}", modes[idx], 32)
            if idx < len(modes)
            else (_cell_empty(f"B{r}", 32) if r <= 15 else _cell_empty(f"B{r}", 0))
        )
        n_cell = _cell_inline(f"C{r}", notes[r], 2) if r in notes else _cell_empty(f"C{r}", 0)
        rows_xml.append(f'<row r="{r}" ht="20" customHeight="1">{t_cell}{m_cell}{n_cell}</row>')

    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <dimension ref="A1:C25"/>
  <sheetViews><sheetView workbookViewId="0"/></sheetViews>
  <sheetFormatPr defaultRowHeight="20"/>
  <cols>
    <col min="1" max="1" width="24" customWidth="1"/>
    <col min="2" max="2" width="28" customWidth="1"/>
    <col min="3" max="3" width="60" customWidth="1"/>
  </cols>
  <sheetData>{"".join(rows_xml)}</sheetData>
</worksheet>"""


def write_workbook(
    path: Path,
    entries: list[dict],
    opening_balance: float = 0.0,
    types: list[str] | None = None,
    modes: list[str] | None = None,
    report_year: int | None = None,
) -> list[dict]:
    """Atomically write the full ledger database back to the Excel .xlsx file."""
    clean_entries = _normalize_entries(entries)
    clean_types = [t.strip() for t in (types or DEFAULT_TYPES) if str(t).strip()][:24] or list(DEFAULT_TYPES)
    clean_modes = [m.strip() for m in (modes or DEFAULT_MODES) if str(m).strip()][:14] or list(DEFAULT_MODES)
    yr = int(report_year) if report_year and 1990 <= int(report_year) <= 2100 else dt.date.today().year
    opening = round(float(opening_balance or 0.0), 2)
    end_row = max(MIN_END_ROW, START_ROW + len(clean_entries) + 100)

    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
</Types>"""

    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""

    workbook = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    <sheet name="Daily Ledger" sheetId="1" r:id="rId1"/>
    <sheet name="Summary" sheetId="2" r:id="rId2"/>
    <sheet name="Lists" sheetId="3" r:id="rId3"/>
  </sheets>
  <definedNames>
    <definedName name="_xlnm.Print_Titles" localSheetId="0">'Daily Ledger'!$1:$6</definedName>
  </definedNames>
  <calcPr calcId="191029" fullCalcOnLoad="1"/>
</workbook>"""

    workbook_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

    path.parent.mkdir(parents=True, exist_ok=True)

    # Keep a silent rolling backup inside .ledger_backups/
    if path.exists():
        backup_dir = path.parent / ".ledger_backups"
        backup_dir.mkdir(exist_ok=True)
        try:
            shutil.copy2(path, backup_dir / f"{path.stem}.latest-backup.xlsx")
        except OSError:
            pass

    tmp_path = path.parent / f".{path.name}.tmp"
    with zipfile.ZipFile(tmp_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/styles.xml", _build_styles_xml())
        zf.writestr("xl/worksheets/sheet1.xml", _build_ledger_sheet_xml(clean_entries, opening, end_row))
        zf.writestr("xl/worksheets/sheet2.xml", _build_summary_sheet_xml(clean_entries, clean_types, clean_modes, yr, end_row))
        zf.writestr("xl/worksheets/sheet3.xml", _build_lists_sheet_xml(clean_types, clean_modes))

    os.replace(tmp_path, path)
    return clean_entries

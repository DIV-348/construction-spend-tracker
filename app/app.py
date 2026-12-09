"""
Construction Tracker - quick-entry screen.

Every entry is saved FIRST to a local database file (construction_tracker.db, next to
your workbook). That is your master copy. The Excel workbook is the dashboard/view the
app keeps updated. If Excel is open, locked or damaged, nothing is lost: entries wait in
the database and can be pushed to (or rebuilt into) Excel from the "Backup" tab.

HOW TO RUN
    1. Put this file in the same folder as your tracker .xlsx
    2. pip install -r requirements.txt           (one time)
    3. streamlit run app.py

Close the workbook in Excel while you use the app (Excel locks the file).
A backup copy is saved in a "backups" folder before every change.
"""
from __future__ import annotations

import csv
import datetime as dt
import io
import os
import re
import shutil
import sqlite3
from collections import Counter
from copy import copy
from dataclasses import dataclass
from pathlib import Path

import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.workbook.properties import CalcProperties
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

# --------------------------------------------------------------------------- #
# Settings
# --------------------------------------------------------------------------- #
APP_DIR = Path(__file__).resolve().parent
DEFAULT_WORKBOOK = "construction_cost_tracker_updated-2.xlsx"

END_ROW = 5000        # formulas are widened to this row so new entries are always counted
CF_END_ROW = 2000     # conditional formatting (colours) is extended to this row
CAT_SHEET = "Categories"
MAX_BACKUPS = 50
DB_NAME = "construction_tracker.db"

NEW_MAIN = "➕ New main category…"
NEW_SUB = "➕ New category…"

PAYERS_SHORT = ["Me", "Papa", "Unspecified"]
MODES_SHORT = ["Slice", "Cash", "SBI CC", "Unspecified"]
PAYERS_ALL = ["Me", "Papa", "Unspecified", "Papa Credit", "Adjustment"]
MODES_ALL = ["Slice", "Cash", "SBI CC", "Supplier Credit", "Round-off", "Unspecified"]
STATUS_OPTIONS = ["Not paid yet", "Part paid", "Paid in full"]


# --------------------------------------------------------------------------- #
# Small helpers
# --------------------------------------------------------------------------- #
def inr(x) -> str:
    """Format a number the Indian way: 1,60,000 with a rupee sign."""
    x = round(float(x or 0), 2)
    neg = x < 0
    whole, dec = f"{abs(x):.2f}".split(".")
    if len(whole) > 3:
        head, tail = whole[:-3], whole[-3:]
        head = re.sub(r"(\d)(?=(\d\d)+$)", r"\1,", head)
        whole = f"{head},{tail}"
    out = "₹" + whole + ("" if dec == "00" else f".{dec}")
    return f"-{out}" if neg else out


def as_date(v) -> dt.date | None:
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, (int, float)) and v > 20000:  # an Excel serial number
        return (dt.datetime(1899, 12, 30) + dt.timedelta(days=float(v))).date()
    return None


def num(v) -> float | None:
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def short_date(d: dt.date) -> str:
    """'23 Mar' - the same style as the 'Date as Written' column."""
    return f"{d.day} {d:%b}"


def payment_status(cost: float, paid: float) -> str:
    """Same rules as the 'Group Payment Status' column in Excel."""
    bal = round(cost - paid, 2)
    if abs(bal) < 0.005:
        return "Paid in full"
    if paid < 0.005:
        return "Not paid yet"
    return "Part paid" if bal > 0 else "Overpaid"


def allocate(bills: list, amount: float) -> tuple[list, float]:
    """Spread a lump sum over bills, oldest first. Returns ([(bill, amount)], leftover)."""
    left = round(amount, 2)
    out = []
    for b in sorted(bills, key=lambda b: (b["date"] or dt.date.min, b["link"])):
        if left <= 0.005:
            break
        take = round(min(left, b["balance"]), 2)
        out.append((b, take))
        left = round(left - take, 2)
    return out, left


def header_map(ws) -> dict[str, int]:
    return {str(c.value).strip(): c.column for c in ws[1] if c.value not in (None, "")}


def last_data_row(ws) -> int:
    for r in range(ws.max_row, 1, -1):
        if ws.cell(r, 1).value not in (None, ""):
            return r
    return 1


def sheet_rows(ws) -> list[dict]:
    h = header_map(ws)
    rows = []
    for r in range(2, last_data_row(ws) + 1):
        if ws.cell(r, 1).value in (None, ""):
            continue
        rows.append({name: ws.cell(r, col).value for name, col in h.items()})
    return rows


def next_id(ws, prefix: str) -> str:
    """E001 -> E002 ...  (ignores odd IDs like P074-A or ADJ001)."""
    best = 0
    pat = re.compile(rf"{prefix}(\d+)")
    for r in range(2, last_data_row(ws) + 1):
        m = pat.fullmatch(str(ws.cell(r, 1).value or ""))
        if m:
            best = max(best, int(m.group(1)))
    return f"{prefix}{best + 1:03d}"


# --------------------------------------------------------------------------- #
# Workbook preparation (runs on every save; does nothing if already done)
# --------------------------------------------------------------------------- #
_QUAL = re.compile(r"((?:Expenses|Payments)!)(\$?[A-Z]{1,3}\$?2:\$?[A-Z]{1,3}\$?)(\d+)")
_LOCAL = re.compile(r"(?<![!\w$])(\$?[A-Z]{1,3}\$?2:\$?[A-Z]{1,3}\$?)(\d+)")


def widen_formulas(wb) -> int:
    """Your formulas stop at row 78 / 84. Stretch them to END_ROW so new rows count."""

    def q(m):
        return m.group(1) + m.group(2) + str(max(int(m.group(3)), END_ROW))

    def loc(m):
        return m.group(1) + str(max(int(m.group(2)), END_ROW))

    changed = 0
    for ws in wb.worksheets:
        local = ws.title in ("Expenses", "Payments")
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("="):
                    new = _QUAL.sub(q, v)
                    if local:
                        new = _LOCAL.sub(loc, new)
                    if new != v:
                        c.value = new
                        changed += 1
    return changed


def widen_conditional_formatting(wb) -> None:
    for name in ("Expenses", "Payments", "Reconciliation"):
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        new = ConditionalFormattingList()
        for cf in ws.conditional_formatting:
            parts = []
            for token in str(cf.sqref).split():
                parts.append(
                    re.sub(r":([A-Z]+)(\d+)$", lambda m: f":{m.group(1)}{max(int(m.group(2)), CF_END_ROW)}", token)
                )
            for rule in cf.rules:
                new.add(" ".join(parts), rule)
        ws.conditional_formatting = new


def ensure_categories_sheet(wb):
    """A small list of Main Category -> Category, so new categories persist before they have expenses."""
    if CAT_SHEET in wb.sheetnames:
        return wb[CAT_SHEET]
    ws = wb.create_sheet(CAT_SHEET)
    src = wb["Expenses"]["A1"]
    for i, title in enumerate(["Main Category", "Category (Subcategory)", "Added On"], start=1):
        c = ws.cell(1, i, title)
        c._style = copy(src._style)
    ex = wb["Expenses"]
    h = header_map(ex)
    pairs = []
    for r in range(2, last_data_row(ex) + 1):
        pair = (ex.cell(r, h["Main Category"]).value, ex.cell(r, h["Subcategory"]).value)
        if all(pair) and pair not in pairs:
            pairs.append(pair)
    for main, sub in sorted(pairs):
        ws.append([main, sub, None])
    ws.column_dimensions["A"].width = 26
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 14
    return ws


def prepare(wb) -> None:
    widen_formulas(wb)
    widen_conditional_formatting(wb)
    ensure_categories_sheet(wb)


# --------------------------------------------------------------------------- #
# Writing rows
# --------------------------------------------------------------------------- #
def _status_formulas(r: int) -> tuple[str, str]:
    paid = f"SUMIF(Payments!$J$2:$J${END_ROW},K{r},Payments!$F$2:$F${END_ROW})"
    cost = f"SUMIF($K$2:$K${END_ROW},K{r},$J$2:$J${END_ROW})"
    status = (
        f'=IF(J{r}="","Unknown Cost",IF({cost}-{paid}=0,"Paid",'
        f'IF({paid}=0,"Unpaid",IF({cost}-{paid}>0,"Part Paid","Overpaid"))))'
    )
    balance = f'=IF(J{r}="","",{cost}-{paid})'
    return status, balance


def _extend_table(ws, new_last: int) -> None:
    for t in ws.tables.values():
        m = re.fullmatch(r"([A-Z]+\d+):([A-Z]+)(\d+)", t.ref)
        if m and new_last > int(m.group(3)):
            t.ref = f"{m.group(1)}:{m.group(2)}{new_last}"
            if t.autoFilter is not None:
                t.autoFilter.ref = t.ref


def _write_row(ws, values: dict) -> int:
    h = header_map(ws)
    last = last_data_row(ws)
    r = last + 1
    for col in range(1, ws.max_column + 1):  # copy look & number formats from the row above
        ws.cell(r, col)._style = copy(ws.cell(last, col)._style)
    for name, v in values.items():
        if name not in h:
            raise KeyError(f"Column '{name}' not found on sheet '{ws.title}'")
        ws.cell(r, h[name]).value = v
    _extend_table(ws, r)
    return r


def _dt(d: dt.date) -> dt.datetime:
    return dt.datetime.combine(d, dt.time())


def add_category(wb, main: str, sub: str, added_on: dt.date | None = None) -> bool:
    """Register a category and make it show up on Dashboard + Reconciliation. True if new."""
    cats = ensure_categories_sheet(wb)
    known = {str(cats.cell(r, 2).value or "").lower() for r in range(2, cats.max_row + 1)}
    if sub.lower() in known:
        return False
    cats.append([main, sub, _dt(added_on or dt.date.today())])
    cats.cell(cats.max_row, 3).number_format = "dd-mmm-yyyy"

    # ---- Dashboard: next free row in the category list (starts at row 13) ----
    if "Dashboard" in wb.sheetnames:
        d = wb["Dashboard"]
        r = 13
        while d.cell(r, 1).value not in (None, ""):
            if str(d.cell(r, 1).value).lower() == sub.lower():
                r = None
                break
            r += 1
        if r:
            for col in range(1, 5):
                d.cell(r, col)._style = copy(d.cell(r - 1, col)._style)
            d.cell(r, 1).value = sub
            d.cell(r, 2).value = f"=SUMIF(Expenses!$E$2:$E${END_ROW},A{r},Expenses!$J$2:$J${END_ROW})"
            d.cell(r, 3).value = f"=SUMIF(Payments!$E$2:$E${END_ROW},A{r},Payments!$F$2:$F${END_ROW})"
            d.cell(r, 4).value = f"=B{r}-C{r}"
            for ch in d._charts:  # stretch the 'cost by category' chart to include the new row
                for s in ch.series:
                    if s.cat is not None and s.cat.strRef is not None and "$A$13:" in s.cat.strRef.f:
                        s.cat.strRef.f = re.sub(r"\$A\$13:\$A\$\d+", f"$A$13:$A${r}", s.cat.strRef.f)
                        s.val.numRef.f = re.sub(r"\$B\$13:\$B\$\d+", f"$B$13:$B${r}", s.val.numRef.f)

    # ---- Reconciliation table ----
    if "Reconciliation" in wb.sheetnames:
        rc = wb["Reconciliation"]
        names = {str(rc.cell(r, 1).value or "").lower() for r in range(2, rc.max_row + 1)}
        if sub.lower() not in names:
            r = _write_row(rc, {"Category": sub})
            rc.cell(r, 2).value = f"=SUMIF(Expenses!$E$2:$E${END_ROW},A{r},Expenses!$J$2:$J${END_ROW})"
            rc.cell(r, 3).value = f"=SUMIF(Payments!$E$2:$E${END_ROW},A{r},Payments!$F$2:$F${END_ROW})"
            rc.cell(r, 4).value = f"=B{r}-C{r}"
    return True


# ---- writing a database row into the Excel sheets --------------------------------
def _dtv(iso: str | None) -> dt.datetime | None:
    return _dt(dt.date.fromisoformat(iso)) if iso else None


def _ids_in(ws) -> set[str]:
    return {str(ws.cell(r, 1).value) for r in range(2, last_data_row(ws) + 1) if ws.cell(r, 1).value}


def _id_rows(ws) -> dict[str, int]:
    """{ID: row number} for every filled row on a sheet whose first column is the ID."""
    return {
        str(ws.cell(r, 1).value): r
        for r in range(2, last_data_row(ws) + 1)
        if ws.cell(r, 1).value
    }


def _clear_row_by_id(ws, row_id: str) -> None:
    row = _id_rows(ws).get(row_id)
    if row:
        for col in range(1, ws.max_column + 1):
            ws.cell(row, col).value = None


def write_expense_row(wb, r, row_index: int | None = None) -> None:
    ws = wb["Expenses"]
    values = {
        "Expense ID": r["expense_id"], "Expense Date": _dtv(r["expense_date"]),
        "Date as Written": r["date_as_written"], "Main Category": r["main_category"],
        "Subcategory": r["subcategory"], "Description": r["description"], "Quantity": r["quantity"],
        "Unit": r["unit"], "Rate (₹)": r["rate"], "Recorded Cost (₹)": r["recorded_cost"],
        "Link Group": r["link_group"], "Source Page": r["source_page"],
        "Review Needed": r["review_needed"], "Notes": r["notes"],
    }
    if row_index is None:
        row = _write_row(ws, values)
    else:
        row = row_index
        h = header_map(ws)
        for name, value in values.items():
            ws.cell(row, h[name]).value = value
    status, balance = _status_formulas(row)
    h = header_map(ws)
    ws.cell(row, h["Group Payment Status"]).value = status
    ws.cell(row, h["Group Balance (₹)"]).value = balance


def write_payment_row(wb, r, row_index: int | None = None) -> None:
    ws = wb["Payments"]
    values = {
        "Payment ID": r["payment_id"], "Payment Date": _dtv(r["payment_date"]),
        "Date as Written": r["date_as_written"], "Main Category": r["main_category"],
        "Subcategory": r["subcategory"], "Amount (₹)": r["amount"], "Payer": r["payer"],
        "Account / Mode": r["account_mode"], "Description": r["description"],
        "Link Group": r["link_group"], "Source Page": r["source_page"], "Notes": r["notes"],
    }
    if row_index is None:
        _write_row(ws, values)
    else:
        h = header_map(ws)
        for name, value in values.items():
            ws.cell(row_index, h[name]).value = value


def push_to_excel(wb, conn) -> None:
    """Add/update/remove every not-yet-synced database entry in the workbook."""
    for c in conn.execute("SELECT * FROM categories WHERE synced=0 ORDER BY rowid"):
        add_category(wb, c["main_category"], c["subcategory"], _dtv(c["added_on"]) and _dtv(c["added_on"]).date())
    ws = wb["Expenses"]
    for (expense_id,) in conn.execute("SELECT expense_id FROM expense_deletions"):
        _clear_row_by_id(ws, expense_id)
    have = _id_rows(ws)
    for r in conn.execute("SELECT * FROM expenses WHERE synced=0 ORDER BY rowid"):
        write_expense_row(wb, r, have.get(r["expense_id"]))
    wp = wb["Payments"]
    for (payment_id,) in conn.execute("SELECT payment_id FROM payment_deletions"):
        _clear_row_by_id(wp, payment_id)
    have = _id_rows(wp)
    for r in conn.execute("SELECT * FROM payments WHERE synced=0 ORDER BY rowid"):
        write_payment_row(wb, r, have.get(r["payment_id"]))


# --------------------------------------------------------------------------- #
# Safe saving
# --------------------------------------------------------------------------- #
class WorkbookBusy(Exception):
    pass


def _lock_files(path: Path) -> list[Path]:
    n = path.name
    return [path.with_name("~$" + n), path.with_name("~$" + n[2:]), path.with_name(f".~lock.{n}#")]


def commit(path: str | Path, mutate):
    """Load -> prepare -> change -> backup -> save atomically. Nothing is written if anything fails."""
    path = Path(path)
    if any(p.exists() for p in _lock_files(path)):
        raise WorkbookBusy(
            "The workbook looks open in Excel. Close it, then try again. "
            "(If it is already closed, delete the leftover file starting with '~$' in the same folder.)"
        )
    wb = load_workbook(path)
    prepare(wb)
    result = mutate(wb)
    if wb.calculation is None:
        wb.calculation = CalcProperties()
    wb.calculation.fullCalcOnLoad = True  # Excel recalculates every total when you next open it

    backups = path.parent / "backups"
    backups.mkdir(exist_ok=True)
    shutil.copy2(path, backups / f"{path.stem}_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx")
    for old in sorted(backups.glob(f"{path.stem}_*.xlsx"))[:-MAX_BACKUPS]:
        old.unlink(missing_ok=True)

    tmp = path.with_name(f".{path.stem}.saving.xlsx")
    wb.save(tmp)
    try:
        os.replace(tmp, path)
    except PermissionError as e:
        tmp.unlink(missing_ok=True)
        raise WorkbookBusy("Couldn't write to the workbook - is it open in Excel? Close it and try again.") from e
    return result


# --------------------------------------------------------------------------- #
# The database (master copy of every entry)
# --------------------------------------------------------------------------- #
SCHEMA = """
CREATE TABLE IF NOT EXISTS expenses (
  expense_id TEXT PRIMARY KEY, expense_date TEXT, date_as_written TEXT, main_category TEXT,
  subcategory TEXT, description TEXT, quantity REAL, unit TEXT, rate REAL, recorded_cost REAL,
  link_group TEXT, source_page TEXT, review_needed TEXT, notes TEXT,
  created_at TEXT, synced INTEGER NOT NULL DEFAULT 0);
CREATE TABLE IF NOT EXISTS payments (
  payment_id TEXT PRIMARY KEY, payment_date TEXT, date_as_written TEXT, main_category TEXT,
  subcategory TEXT, amount REAL, payer TEXT, account_mode TEXT, description TEXT,
  link_group TEXT, source_page TEXT, notes TEXT,
  created_at TEXT, synced INTEGER NOT NULL DEFAULT 0);
CREATE TABLE IF NOT EXISTS categories (
  main_category TEXT NOT NULL, subcategory TEXT NOT NULL, added_on TEXT,
  synced INTEGER NOT NULL DEFAULT 0, PRIMARY KEY (main_category, subcategory));
CREATE TABLE IF NOT EXISTS expense_deletions (
  expense_id TEXT PRIMARY KEY);
CREATE TABLE IF NOT EXISTS payment_deletions (
  payment_id TEXT PRIMARY KEY);
CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT);
"""
EXP_FIELDS = ["expense_id", "expense_date", "date_as_written", "main_category", "subcategory", "description",
              "quantity", "unit", "rate", "recorded_cost", "link_group", "source_page", "review_needed", "notes"]
PAY_FIELDS = ["payment_id", "payment_date", "date_as_written", "main_category", "subcategory", "amount",
              "payer", "account_mode", "description", "link_group", "source_page", "notes"]
_DELETION_TABLES = {"expenses": ("expense_deletions", "expense_id"), "payments": ("payment_deletions", "payment_id")}


def db_path_for(xlsx: Path) -> Path:
    return xlsx.with_name(DB_NAME)


def open_db(xlsx: Path) -> sqlite3.Connection:
    conn = sqlite3.connect(db_path_for(xlsx))
    conn.row_factory = sqlite3.Row
    conn.executescript(SCHEMA)
    return conn


def _iso(v) -> str | None:
    d = as_date(v)
    return d.isoformat() if d else None


def _txt(v) -> str | None:
    return None if v in (None, "") else str(v)


def _now() -> str:
    return dt.datetime.now().isoformat(timespec="seconds")


def _insert(conn, table: str, fields: list, values: dict, synced: int) -> bool:
    cols = fields + ["created_at", "synced"]
    cur = conn.execute(
        f"INSERT OR IGNORE INTO {table} ({','.join(cols)}) VALUES ({','.join('?' * len(cols))})",
        [values.get(f) for f in fields] + [_now(), synced],
    )
    return cur.rowcount > 0


def import_from_workbook(conn, wb) -> int:
    """Copy rows that are in Excel but not yet in the database (matched by ID). Returns how many."""
    n = 0
    deleted = {r[0] for r in conn.execute("SELECT expense_id FROM expense_deletions")}
    deleted_pay = {r[0] for r in conn.execute("SELECT payment_id FROM payment_deletions")}
    for e in sheet_rows(wb["Expenses"]):
        expense_id = _txt(e["Expense ID"])
        if expense_id in deleted:
            continue
        n += _insert(conn, "expenses", EXP_FIELDS, {
            "expense_id": expense_id, "expense_date": _iso(e["Expense Date"]),
            "date_as_written": _txt(e["Date as Written"]), "main_category": _txt(e["Main Category"]),
            "subcategory": _txt(e["Subcategory"]), "description": _txt(e["Description"]),
            "quantity": num(e["Quantity"]), "unit": _txt(e["Unit"]), "rate": num(e["Rate (₹)"]),
            "recorded_cost": num(e["Recorded Cost (₹)"]), "link_group": _txt(e["Link Group"]),
            "source_page": _txt(e["Source Page"]), "review_needed": _txt(e["Review Needed"]),
            "notes": _txt(e["Notes"]),
        }, 1)
        if e["Main Category"] and e["Subcategory"]:
            conn.execute("INSERT OR IGNORE INTO categories VALUES (?,?,?,1)",
                         (e["Main Category"], e["Subcategory"], None))
    for p in sheet_rows(wb["Payments"]):
        if _txt(p["Payment ID"]) in deleted_pay:
            continue
        n += _insert(conn, "payments", PAY_FIELDS, {
            "payment_id": _txt(p["Payment ID"]), "payment_date": _iso(p["Payment Date"]),
            "date_as_written": _txt(p["Date as Written"]), "main_category": _txt(p["Main Category"]),
            "subcategory": _txt(p["Subcategory"]), "amount": num(p["Amount (₹)"]), "payer": _txt(p["Payer"]),
            "account_mode": _txt(p["Account / Mode"]), "description": _txt(p["Description"]),
            "link_group": _txt(p["Link Group"]), "source_page": _txt(p["Source Page"]), "notes": _txt(p["Notes"]),
        }, 1)
    if CAT_SHEET in wb.sheetnames:
        cs = wb[CAT_SHEET]
        for r in range(2, cs.max_row + 1):
            if cs.cell(r, 1).value and cs.cell(r, 2).value:
                conn.execute("INSERT OR IGNORE INTO categories VALUES (?,?,?,1)",
                             (cs.cell(r, 1).value, cs.cell(r, 2).value, _iso(cs.cell(r, 3).value)))
    return n


def refresh_from_excel(conn, xlsx: Path) -> bool:
    """Pick up rows added to Excel by hand. Returns False if Excel can't be read right now."""
    if not xlsx.exists():
        return False
    stamp = str(xlsx.stat().st_mtime_ns)
    seen = conn.execute("SELECT value FROM meta WHERE key='excel_stamp'").fetchone()
    if seen and seen[0] == stamp:
        return True
    try:
        wb = load_workbook(xlsx)
        with conn:
            import_from_workbook(conn, wb)
            conn.execute("INSERT OR REPLACE INTO meta VALUES ('excel_stamp', ?)", (stamp,))
    except Exception:  # noqa: BLE001 - locked or damaged; the app keeps working from the database
        return False
    return True


def snapshot_db(conn, xlsx: Path) -> None:
    folder = xlsx.parent / "backups"
    folder.mkdir(exist_ok=True)
    dest = sqlite3.connect(folder / f"{db_path_for(xlsx).stem}_{dt.datetime.now():%Y%m%d_%H%M%S}.db")
    try:
        conn.backup(dest)
    finally:
        dest.close()
    for old in sorted(folder.glob(f"{db_path_for(xlsx).stem}_*.db"))[:-MAX_BACKUPS]:
        old.unlink(missing_ok=True)


def next_id_db(conn, table: str, col: str, prefix: str) -> str:
    pat = re.compile(rf"{prefix}(\d+)")
    values = [v for (v,) in conn.execute(f"SELECT {col} FROM {table}")]
    if table in _DELETION_TABLES:  # don't reuse an ID whose deletion hasn't reached Excel yet
        t, c = _DELETION_TABLES[table]
        values += [v for (v,) in conn.execute(f"SELECT {c} FROM {t}")]
    best = 0
    for v in values:
        m = pat.fullmatch(str(v or ""))
        if m:
            best = max(best, int(m.group(1)))
    return f"{prefix}{best + 1:03d}"


def make_link_group(conn, sub: str, date: dt.date) -> str:
    existing = {r[0] for r in conn.execute("SELECT link_group FROM expenses UNION SELECT link_group FROM payments") if r[0]}
    prefixes = Counter(
        str(r[0]).split("-")[0] for r in conn.execute("SELECT link_group FROM expenses WHERE subcategory=?", (sub,)) if r[0]
    )
    if prefixes:
        prefix = prefixes.most_common(1)[0][0]  # reuse your existing style, e.g. CEM, BRICK
    else:
        first = re.sub(r"[^A-Z0-9]", "", sub.upper().split()[0]) if sub.split() else "NEW"
        prefix = (first or "NEW")[:6]
    base = f"{prefix}-{date:%Y%m%d}"
    cand, n = base, 2
    while cand in existing:
        cand, n = f"{base}-{n}", n + 1
    return cand


def db_add_category(conn, main: str, sub: str) -> bool:
    if conn.execute("SELECT 1 FROM categories WHERE lower(subcategory)=lower(?)", (sub,)).fetchone():
        return False
    conn.execute("INSERT INTO categories VALUES (?,?,?,0)", (main, sub, dt.date.today().isoformat()))
    return True


def _db_add_payment(conn, *, date, main, sub, amount, payer, mode, desc, link, notes) -> str:
    pid = next_id_db(conn, "payments", "payment_id", "P")
    _insert(conn, "payments", PAY_FIELDS, {
        "payment_id": pid, "payment_date": date.isoformat(), "date_as_written": short_date(date),
        "main_category": main, "subcategory": sub, "amount": amount, "payer": payer, "account_mode": mode,
        "description": desc, "link_group": link, "source_page": "App", "notes": notes or None,
    }, 0)
    return pid


def db_add_expense(conn, p: dict) -> dict:
    db_add_category(conn, p["main"], p["sub"])
    eid = next_id_db(conn, "expenses", "expense_id", "E")
    link = make_link_group(conn, p["sub"], p["date"])
    _insert(conn, "expenses", EXP_FIELDS, {
        "expense_id": eid, "expense_date": p["date"].isoformat(), "date_as_written": short_date(p["date"]),
        "main_category": p["main"], "subcategory": p["sub"], "description": p["desc"],
        "quantity": p["qty"] or None, "unit": p["unit"] or None, "rate": p["rate"] or None,
        "recorded_cost": p["total"], "link_group": link, "source_page": "App",
        "review_needed": "Yes" if p["review"] else "No", "notes": p["notes"] or None,
    }, 0)
    pid = None
    if p["pay_amount"]:
        pid = _db_add_payment(conn, date=p["pay_date"], main=p["main"], sub=p["sub"], amount=p["pay_amount"],
                              payer=p["payer"], mode=p["mode"], desc=p["desc"], link=link, notes=p["notes"])
    return {"expense_id": eid, "payment_id": pid, "link": link}


def db_update_expense(conn, expense_id: str, p: dict) -> None:
    db_add_category(conn, p["main"], p["sub"])
    cur = conn.execute(
        """UPDATE expenses SET expense_date=?, date_as_written=?, main_category=?, subcategory=?,
           description=?, quantity=?, unit=?, rate=?, recorded_cost=?, review_needed=?, notes=?, synced=0
           WHERE expense_id=?""",
        (p["date"].isoformat(), short_date(p["date"]), p["main"], p["sub"], p["desc"],
         p["qty"] or None, p["unit"] or None, p["rate"] or None, p["total"],
         "Yes" if p["review"] else "No", p["notes"] or None, expense_id),
    )
    if cur.rowcount != 1:
        raise ValueError(f"Expense {expense_id} could not be found.")


def db_delete_expense(conn, expense_id: str, with_payments: bool = False) -> None:
    row = conn.execute("SELECT link_group FROM expenses WHERE expense_id=?", (expense_id,)).fetchone()
    cur = conn.execute("DELETE FROM expenses WHERE expense_id=?", (expense_id,))
    if cur.rowcount != 1:
        raise ValueError(f"Expense {expense_id} could not be found.")
    conn.execute("INSERT OR IGNORE INTO expense_deletions VALUES (?)", (expense_id,))
    link = row["link_group"] if row else None
    if with_payments and link:  # only when no other expense still uses this bill
        if conn.execute("SELECT count(*) FROM expenses WHERE link_group=?", (link,)).fetchone()[0] == 0:
            for (pid,) in conn.execute("SELECT payment_id FROM payments WHERE link_group=?", (link,)).fetchall():
                db_delete_payment(conn, pid)


def db_delete_payment(conn, payment_id: str) -> None:
    cur = conn.execute("DELETE FROM payments WHERE payment_id=?", (payment_id,))
    if cur.rowcount != 1:
        raise ValueError(f"Payment {payment_id} could not be found.")
    conn.execute("INSERT OR IGNORE INTO payment_deletions VALUES (?)", (payment_id,))


def db_relink_payment(conn, payment_id: str, link: str, main: str, sub: str) -> None:
    """Attach a stray payment to a bill (and its category)."""
    cur = conn.execute(
        "UPDATE payments SET link_group=?, main_category=?, subcategory=?, synced=0 WHERE payment_id=?",
        (link, main, sub, payment_id))
    if cur.rowcount != 1:
        raise ValueError(f"Payment {payment_id} could not be found.")


def db_create_expense_for_payment(conn, payment_id: str, p: dict) -> dict:
    """The payment exists but its expense doesn't: create the expense and tie the payment (and any
    other payment sharing its missing bill) to it."""
    row = conn.execute("SELECT link_group FROM payments WHERE payment_id=?", (payment_id,)).fetchone()
    if row is None:
        raise ValueError(f"Payment {payment_id} could not be found.")
    link = row["link_group"]
    if not link or conn.execute("SELECT 1 FROM expenses WHERE link_group=?", (link,)).fetchone():
        link = make_link_group(conn, p["sub"], p["date"])   # no free bill to reuse -> start a new one
    db_add_category(conn, p["main"], p["sub"])
    eid = next_id_db(conn, "expenses", "expense_id", "E")
    _insert(conn, "expenses", EXP_FIELDS, {
        "expense_id": eid, "expense_date": p["date"].isoformat(), "date_as_written": short_date(p["date"]),
        "main_category": p["main"], "subcategory": p["sub"], "description": p["desc"],
        "recorded_cost": p["total"], "link_group": link, "source_page": "App", "review_needed": "No",
        "notes": f"Created to match payment {payment_id}",
    }, 0)
    conn.execute("UPDATE payments SET link_group=?, main_category=?, subcategory=?, synced=0 WHERE payment_id=?",
                 (link, p["main"], p["sub"], payment_id))
    return {"expense_id": eid, "link": link}


def db_add_payment(conn, p: dict) -> dict:
    return {"payment_id": _db_add_payment(conn, **p)}


def db_add_split_payment(conn, allocations: list, date, payer, mode, notes) -> dict:
    """One lump sum -> one payment record per bill, so every bill's own balance closes correctly."""
    ids = []
    for bill, amount in allocations:
        ids.append(_db_add_payment(
            conn, date=date, main=bill["main"], sub=bill["sub"], amount=amount, payer=payer, mode=mode,
            desc=f"Payment - {bill['desc']}".strip(" -"), link=bill["link"], notes=notes))
    return {"payment_ids": ids}


def db_set_paid_total(conn, link: str, target: float, *, date=None, payer=None, mode=None,
                      main=None, sub=None, desc="", notes="") -> dict:
    """Make the total paid against one bill (link group) equal `target`.

    Needs more  -> adds one payment for the difference.
    Needs less  -> removes the newest payments first (the last one is reduced if only part must go).
    target = 0  -> the bill becomes unpaid (every linked payment is removed).
    """
    rows = conn.execute("SELECT payment_id, amount FROM payments WHERE link_group=? ORDER BY rowid", (link,)).fetchall()
    paid = round(sum(r["amount"] or 0 for r in rows), 2)
    diff = round(target - paid, 2)
    out = {"added": None, "removed": [], "reduced": None}
    if diff > 0.005:
        out["added"] = _db_add_payment(conn, date=date, main=main, sub=sub, amount=diff, payer=payer,
                                       mode=mode, desc=desc, link=link, notes=notes)
    elif diff < -0.005:
        cut = -diff
        for r in reversed(rows):
            if cut <= 0.005:
                break
            amt = r["amount"] or 0
            if amt <= cut + 0.005:
                db_delete_payment(conn, r["payment_id"])
                out["removed"].append(r["payment_id"])
                cut = round(cut - amt, 2)
            else:
                conn.execute("UPDATE payments SET amount=?, synced=0 WHERE payment_id=?",
                             (round(amt - cut, 2), r["payment_id"]))
                out["reduced"] = r["payment_id"]
                cut = 0
    return out


def pending_count(conn) -> int:
    return sum(conn.execute(f"SELECT count(*) FROM {t} WHERE synced=0").fetchone()[0]
               for t in ("expenses", "payments", "categories")) + sum(
                   conn.execute(f"SELECT count(*) FROM {t}").fetchone()[0]
                   for t in ("expense_deletions", "payment_deletions"))


def sync_to_excel(conn, xlsx: Path) -> tuple[bool, str]:
    """Push waiting entries into Excel. Never raises: a problem just leaves entries waiting."""
    if pending_count(conn) == 0:
        return True, ""
    try:
        commit(xlsx, lambda wb: push_to_excel(wb, conn))
    except WorkbookBusy as e:
        return False, f"{e} Your entry is safe in the database and will be added to Excel on your next save, or from the Backup tab."
    except Exception as e:  # noqa: BLE001
        return False, (f"Excel couldn't be updated ({e}). Your entry is safe in the database - "
                       "use the Backup tab to repair Excel.")
    with conn:
        for t in ("expenses", "payments", "categories"):
            conn.execute(f"UPDATE {t} SET synced=1 WHERE synced=0")
        conn.execute("DELETE FROM expense_deletions")
        conn.execute("DELETE FROM payment_deletions")
    return True, ""


def save_entries(xlsx: Path, build) -> dict:
    """1) save to the database (the master copy)  2) then update Excel if it can be reached."""
    conn = open_db(xlsx)
    try:
        refresh_from_excel(conn, xlsx)
        with conn:                      # one transaction: all of the entry or none of it
            result = build(conn)
        snapshot_db(conn, xlsx)
        result["excel_ok"], result["excel_msg"] = sync_to_excel(conn, xlsx)
    finally:
        conn.close()
    return result


def mark_missing_unsynced(conn, xlsx: Path) -> None:
    """Flag every database entry that isn't in the workbook yet, so a sync will restore it."""
    wb = load_workbook(xlsx)
    ex_ids, pay_ids = _ids_in(wb["Expenses"]), _ids_in(wb["Payments"])
    with conn:
        for (i,) in conn.execute("SELECT expense_id FROM expenses").fetchall():
            if i not in ex_ids:
                conn.execute("UPDATE expenses SET synced=0 WHERE expense_id=?", (i,))
        for (i,) in conn.execute("SELECT payment_id FROM payments").fetchall():
            if i not in pay_ids:
                conn.execute("UPDATE payments SET synced=0 WHERE payment_id=?", (i,))
        conn.execute("UPDATE categories SET synced=0")


def build_plain_workbook(conn, xlsx: Path) -> None:
    """Last resort: a fresh workbook with Expenses + Payments straight from the database."""
    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="1F4E78")
    head_font = Font(bold=True, color="FFFFFF")

    def sheet(title, headers, rows, money_cols, date_cols, table_name, widths):
        ws = wb.active if title == "Expenses" else wb.create_sheet(title)
        ws.title = title
        ws.append(headers)
        for c in ws[1]:
            c.font = head_font
            c.fill = head_fill
        for r in rows:
            ws.append(r)
        last = max(ws.max_row, 2)
        for row in ws.iter_rows(min_row=2, max_row=last):
            for c in row:
                if c.column in money_cols:
                    c.number_format = "₹#,##0.00"
                if c.column in date_cols:
                    c.number_format = "dd-mmm-yyyy"
        t = Table(displayName=table_name, ref=f"A1:{ws.cell(1, len(headers)).column_letter}{last}")
        t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(t)
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[ws.cell(1, i).column_letter].width = w

    ex_headers = ["Expense ID", "Expense Date", "Date as Written", "Main Category", "Subcategory", "Description",
                  "Quantity", "Unit", "Rate (₹)", "Recorded Cost (₹)", "Link Group", "Group Payment Status",
                  "Group Balance (₹)", "Source Page", "Review Needed", "Notes"]
    ex_rows = []
    for i, r in enumerate(conn.execute("SELECT * FROM expenses ORDER BY rowid"), start=2):
        st_f, bal_f = _status_formulas(i)
        ex_rows.append([r["expense_id"], _dtv(r["expense_date"]), r["date_as_written"], r["main_category"],
                        r["subcategory"], r["description"], r["quantity"], r["unit"], r["rate"],
                        r["recorded_cost"], r["link_group"], st_f, bal_f, r["source_page"],
                        r["review_needed"], r["notes"]])
    sheet("Expenses", ex_headers, ex_rows, {9, 10, 13}, {2}, "ExpensesTable",
          [11, 14, 16, 22, 24, 38, 10, 10, 11, 17, 24, 18, 16, 12, 14, 40])
    pay_headers = ["Payment ID", "Payment Date", "Date as Written", "Main Category", "Subcategory", "Amount (₹)",
                   "Payer", "Account / Mode", "Description", "Link Group", "Source Page", "Notes"]
    pay_rows = [[r["payment_id"], _dtv(r["payment_date"]), r["date_as_written"], r["main_category"],
                 r["subcategory"], r["amount"], r["payer"], r["account_mode"], r["description"],
                 r["link_group"], r["source_page"], r["notes"]]
                for r in conn.execute("SELECT * FROM payments ORDER BY rowid")]
    sheet("Payments", pay_headers, pay_rows, {6}, {2}, "PaymentsTable",
          [11, 14, 16, 22, 24, 14, 12, 16, 40, 24, 12, 40])
    wb.save(xlsx)


def recover_excel(xlsx: Path, conn) -> tuple[str, bool, str]:
    """Replace a damaged workbook: newest healthy backup + database entries, else a plain rebuild."""
    if any(p.exists() for p in _lock_files(xlsx)):
        raise WorkbookBusy("Close the workbook in Excel first, then try again.")
    good = None
    for c in sorted((xlsx.parent / "backups").glob(f"{xlsx.stem}_*.xlsx"), reverse=True):
        try:
            load_workbook(c)
            good = c
            break
        except Exception:  # noqa: BLE001
            continue
    if xlsx.exists():
        try:
            shutil.move(xlsx, xlsx.with_name(f"{xlsx.stem}.damaged_{dt.datetime.now():%Y%m%d_%H%M%S}.xlsx"))
        except PermissionError as e:
            raise WorkbookBusy("Couldn't replace the workbook - close it in Excel and try again.") from e
    if good:
        shutil.copy2(good, xlsx)
        how = f"Restored your workbook from the backup {good.name}, then re-added everything newer from the database."
    else:
        build_plain_workbook(conn, xlsx)
        how = ("No healthy backup was found, so I rebuilt a plain workbook (Expenses, Payments and Categories) "
               "from the database. Your Dashboard, charts and other sheets can't be rebuilt - copy them from an older file if you have one.")
    mark_missing_unsynced(conn, xlsx)
    ok, msg = sync_to_excel(conn, xlsx)
    return how, ok, msg


def reimport_from_excel(conn, xlsx: Path) -> int:
    """After editing/deleting rows by hand in Excel: make the database match the workbook."""
    wb = load_workbook(xlsx)
    snapshot_db(conn, xlsx)
    with conn:
        conn.execute("DELETE FROM expenses")
        conn.execute("DELETE FROM payments")
        conn.execute("DELETE FROM expense_deletions")
        conn.execute("DELETE FROM payment_deletions")
        n = import_from_workbook(conn, wb)
        conn.execute("INSERT OR REPLACE INTO meta VALUES ('excel_stamp', ?)", (str(xlsx.stat().st_mtime_ns),))
    return n


# --------------------------------------------------------------------------- #
# Reading (for dropdowns, pending bills, overview) - always from the database
# --------------------------------------------------------------------------- #
@dataclass
class State:
    expenses: list
    payments: list
    cats: list           # [(main, sub)]
    units: list
    pending: list        # purchases with money still owed
    by_cat: list
    total_cost: float
    total_paid: float
    papa_net: float
    papa_sheet: float | None
    balance_by_link: dict
    cost_by_link: dict
    paid_by_link: dict
    bills: list          # every purchase (paid or not)
    orphans: list        # payments that don't belong to any expense
    overpaid: list       # bills paid more than their cost


def _d(iso):
    return dt.date.fromisoformat(iso) if iso else None


@st.cache_data(show_spinner=False)
def read_state(db: str, db_stamp: int, xlsx: str, xlsx_stamp: int) -> State:  # stamps only bust the cache
    conn = sqlite3.connect(db)
    conn.row_factory = sqlite3.Row
    ex = [{
        "Expense ID": r["expense_id"], "Expense Date": _d(r["expense_date"]), "Date as Written": r["date_as_written"],
        "Main Category": r["main_category"], "Subcategory": r["subcategory"], "Description": r["description"],
        "Quantity": r["quantity"], "Unit": r["unit"], "Rate (₹)": r["rate"], "Recorded Cost (₹)": r["recorded_cost"],
        "Link Group": r["link_group"], "Review Needed": r["review_needed"], "Notes": r["notes"],
    } for r in conn.execute("SELECT * FROM expenses ORDER BY rowid")]
    pay = [{
        "Payment ID": r["payment_id"], "Payment Date": _d(r["payment_date"]), "Date as Written": r["date_as_written"],
        "Main Category": r["main_category"], "Subcategory": r["subcategory"], "Amount (₹)": r["amount"],
        "Payer": r["payer"], "Account / Mode": r["account_mode"], "Link Group": r["link_group"],
        "Description": r["description"], "Source Page": r["source_page"],
    } for r in conn.execute("SELECT * FROM payments ORDER BY rowid")]
    pairs = {(e["Main Category"], e["Subcategory"]) for e in ex if e["Main Category"] and e["Subcategory"]}
    pairs |= {(r[0], r[1]) for r in conn.execute("SELECT main_category, subcategory FROM categories")}
    conn.close()
    cats = sorted(pairs)
    units = sorted({str(e["Unit"]) for e in ex if e["Unit"]})

    paid_by_link, cost_by_link, first = Counter(), Counter(), {}
    for p in pay:
        paid_by_link[p["Link Group"]] += num(p["Amount (₹)"]) or 0
    for e in ex:
        g = e["Link Group"]
        if g is None:
            continue
        first.setdefault(g, e)
        cost_by_link[g] += num(e["Recorded Cost (₹)"]) or 0

    orphans = [{
        "id": p["Payment ID"], "date": p["Payment Date"], "main": p["Main Category"], "sub": p["Subcategory"],
        "amount": num(p["Amount (₹)"]) or 0, "payer": p["Payer"], "mode": p["Account / Mode"],
        "link": p["Link Group"], "desc": p["Description"] or "", "app": p["Source Page"] == "App",
    } for p in pay if p["Link Group"] not in first]

    bills = [{
        "link": g, "main": e["Main Category"], "sub": e["Subcategory"], "desc": e["Description"] or "",
        "date": e["Expense Date"], "cost": cost_by_link[g], "paid": paid_by_link[g],
        "balance": round(cost_by_link[g] - paid_by_link[g], 2),
    } for g, e in first.items()]

    balance_by_link, pending, overpaid = {}, [], []
    for g, e in first.items():
        if num(e["Recorded Cost (₹)"]) is None and cost_by_link[g] == 0:
            continue  # amount unknown - not something we can say is owed
        bal = round(cost_by_link[g] - paid_by_link[g], 2)
        balance_by_link[g] = bal
        if bal < -0.005:
            overpaid.append({"link": g, "sub": e["Subcategory"], "desc": e["Description"] or "", "date": e["Expense Date"],
                             "cost": cost_by_link[g], "paid": paid_by_link[g], "over": -bal})
        if bal > 0.005:
            pending.append({
                "link": g, "main": e["Main Category"], "sub": e["Subcategory"],
                "desc": e["Description"] or "", "date": e["Expense Date"],
                "cost": cost_by_link[g], "paid": paid_by_link[g], "balance": bal,
            })
    pending.sort(key=lambda x: (x["date"] or dt.date.min), reverse=True)

    by_cat = []
    for main, sub in cats:
        cost = sum(num(e["Recorded Cost (₹)"]) or 0 for e in ex if e["Subcategory"] == sub)
        paid = sum(num(p["Amount (₹)"]) or 0 for p in pay if p["Subcategory"] == sub)
        by_cat.append({"main": main, "sub": sub, "cost": cost, "paid": paid})

    papa_net = sum(num(p["Amount (₹)"]) or 0 for p in pay if p["Payer"] == "Papa" and p["Account / Mode"] == "Cash")
    papa_sheet = None
    try:
        wb = load_workbook(xlsx, read_only=True)
        if "Papa Settlement" in wb.sheetnames:
            papa_sheet = num(wb["Papa Settlement"]["B7"].value)
        wb.close()
    except Exception:  # noqa: BLE001
        pass

    return State(
        expenses=ex, payments=pay, cats=cats, units=units, pending=pending, by_cat=by_cat,
        total_cost=sum(num(e["Recorded Cost (₹)"]) or 0 for e in ex),
        total_paid=sum(num(p["Amount (₹)"]) or 0 for p in pay),
        papa_net=papa_net, papa_sheet=papa_sheet, balance_by_link=balance_by_link,
        cost_by_link=dict(cost_by_link), paid_by_link=dict(paid_by_link),
        bills=bills, orphans=orphans, overpaid=overpaid,
    )


# --------------------------------------------------------------------------- #
# The screen
# --------------------------------------------------------------------------- #
def find_workbook() -> Path:
    env = os.environ.get("TRACKER_FILE")
    if env:
        return Path(env)
    p = APP_DIR / DEFAULT_WORKBOOK
    if p.exists():
        return p
    others = [x for x in sorted(APP_DIR.glob("*.xlsx")) if not x.name.startswith(("~$", "."))]
    return others[0] if others else p


def saved_text(what: str, res: dict) -> str:
    return f"Saved {what}. " + ("Database and Excel are both up to date." if res["excel_ok"] else "Saved to the database.")


def pick_index(options: list, wanted) -> int:
    return options.index(wanted) if wanted in options else 0


def payer_mode_widgets(col_payer, col_mode, payers: list, modes: list, k) -> tuple[str, str]:
    """'Paid by' + 'Account / mode' pair, with your standing rule that Papa's payments are cash."""
    payer = col_payer.selectbox("Paid by", payers, key=k("payer"))
    if payer == "Papa":
        col_mode.text_input("Account / mode", value="Cash (Papa rule)", disabled=True, key=k("papamode"))
        return payer, "Cash"
    return payer, col_mode.selectbox("Account / mode", modes, key=k("mode"))


def main() -> None:
    st.set_page_config(page_title="Construction Tracker", page_icon="🏗️")
    st.title("🏗️ Construction Tracker")

    path = Path(st.sidebar.text_input("Workbook file", value=str(find_workbook()), key="wb_path")).expanduser()
    db_file = db_path_for(path)
    st.sidebar.caption(f"Master data: {db_file.name}\nExcel is the dashboard view. Backups of both are saved in the 'backups' folder.")

    if not path.exists() and not db_file.exists():
        st.error(f"Can't find the workbook at: {path}\n\nPut app.py next to your .xlsx file, or paste the full path in the sidebar.")
        st.stop()

    conn = open_db(path)
    try:
        excel_readable = refresh_from_excel(conn, path)
        empty_db = conn.execute("SELECT (SELECT count(*) FROM expenses)+(SELECT count(*) FROM payments)").fetchone()[0] == 0
        waiting = pending_count(conn)
    finally:
        conn.close()
    if empty_db and not excel_readable:
        st.error("The database is empty and the Excel file can't be read right now. Close Excel and refresh, "
                 "or restore a copy of the workbook.")
        st.stop()
    if not excel_readable:
        st.warning("Excel can't be read right now (it may be open in Excel, or damaged). The app is working from the "
                   "database, so you can keep adding entries. See the Backup tab to repair Excel.")
    elif waiting:
        st.warning(f"{waiting} pending change{' is' if waiting == 1 else 's are'} saved in the database but not in Excel yet. "
                   "Close Excel and press 'Sync to Excel now' in the Backup tab (or save another entry).")

    state = read_state(str(db_file), db_file.stat().st_mtime_ns, str(path), path.stat().st_mtime_ns if path.exists() else 0)
    stray = [o for o in state.orphans if o["app"]]
    if state.overpaid or stray:
        st.warning(f"Payment check: {len(state.overpaid)} bill{'s' if len(state.overpaid) != 1 else ''} paid more than "
                   f"the cost and {len(state.orphans)} payment{'s' if len(state.orphans) != 1 else ''} not linked to any "
                   "expense. Open the Overview tab to fix them.")

    if flash := st.session_state.pop("flash", None):
        st.success(flash[0])
        if flash[1]:
            st.warning(flash[1])

    for col, (label, val) in zip(
        st.columns(3),
        [("Total cost", state.total_cost), ("Total paid", state.total_paid), ("Balance", state.total_cost - state.total_paid)],
    ):
        col.markdown(
            f"<div style='font-size:0.8rem;opacity:0.7'>{label}</div>"
            f"<div style='font-size:1.25rem;font-weight:600'>{inr(val)}</div>",
            unsafe_allow_html=True,
        )

    tab_exp, tab_manage, tab_pay, tab_cat, tab_over, tab_bak = st.tabs(
        ["➕ New expense", "✏️ Manage expenses", "💳 Pay a bill", "🗂️ Categories", "📊 Overview", "🛟 Backup"]
    )

    fv = st.session_state.setdefault("fv", 0)  # bumping this resets every field after a save
    key = lambda name: f"{name}_{fv}"  # noqa: E731

    # ------------------------------------------------------------------ New expense
    with tab_exp:
        c1, c2 = st.columns(2)
        date = c1.date_input("Date", value=dt.date.today(), key=key("date"), format="DD/MM/YYYY")
        mains = sorted({m for m, _ in state.cats})
        last_main = state.expenses[-1]["Main Category"] if state.expenses else None
        main_sel = c2.selectbox("Main category", mains + [NEW_MAIN], index=pick_index(mains, last_main), key=key("main"))

        creating_main = main_sel == NEW_MAIN
        if creating_main:
            main = st.text_input("New main category", placeholder="e.g. Furniture & Interiors", key=key("newmain")).strip()
            sub_sel = NEW_SUB
        else:
            main = main_sel
            subs = sorted(s for m, s in state.cats if m == main)
            sub_sel = st.selectbox("Category", subs + [NEW_SUB], key=key(f"sub_{main}"))
        creating_sub = creating_main or sub_sel == NEW_SUB
        if creating_sub:
            sub = st.text_input("New category name", placeholder="e.g. Marble, Furniture, Tiles", key=key("newsub")).strip()
        else:
            sub = sub_sel

        desc = st.text_input("What was it for?", placeholder="e.g. 2 trucks marble, living-room sofa", key=key("desc"))

        q1, q2, q3 = st.columns(3)
        qty = q1.number_input("Quantity (optional)", min_value=0.0, step=1.0, format="%g", key=key("qty"))
        unit = q2.selectbox("Unit (optional)", state.units, index=None, accept_new_options=True,
                            placeholder="bag, ton, truck…", key=key("unit"))
        rate = q3.number_input("Rate ₹ (optional)", min_value=0.0, step=1.0, format="%g", key=key("rate"))
        total_in = st.number_input("Total cost (₹)", min_value=0.0, step=100.0, format="%.2f", key=key("total"))
        total = total_in if total_in > 0 else round(qty * rate, 2)
        if total_in == 0 and total > 0:
            st.caption(f"Total = {qty:g} × ₹{rate:g} = **{inr(total)}**")

        st.markdown("**Payment**")
        status = st.radio("Payment status", ["Paid in full", "Part paid", "Not paid yet"],
                          horizontal=True, label_visibility="collapsed", key=key("status"))
        pay_amount, payer, mode, pay_date = 0.0, None, None, date
        if status != "Not paid yet":
            if status == "Part paid":
                pay_amount = st.number_input("Amount paid now (₹)", min_value=0.0, step=100.0, format="%.2f", key=key("payamt"))
            else:
                pay_amount = total
            p1, p2 = st.columns(2)
            payer, mode = payer_mode_widgets(p1, p2, PAYERS_SHORT, MODES_SHORT, key)
            if st.checkbox("Paid on a different date", key=key("diffdate")):
                pay_date = st.date_input("Payment date", value=date, key=key("paydate"), format="DD/MM/YYYY")

        notes = st.text_input("Notes (optional)", key=key("notes"))
        review = st.checkbox("Flag this row for review", key=key("review"))

        if total > 0:
            owed = total - pay_amount
            st.info(f"**{inr(total)}** for **{sub or '…'}** · paid {inr(pay_amount)}"
                    + (f" by {payer} ({mode})" if pay_amount else "")
                    + f" · still owed **{inr(owed)}**")

        if st.button("Save expense", type="primary", key=key("save")):
            errors = []
            known = {s.lower(): m for m, s in state.cats}
            if not main:
                errors.append("Type the main category name.")
            if not sub:
                errors.append("Choose a category, or type the new category's name.")
            elif creating_sub and sub.lower() in known:
                errors.append(f"'{sub}' already exists under {known[sub.lower()]} - pick it from the list instead.")
            if total <= 0:
                errors.append("Enter the total cost (or a quantity and rate).")
            if status == "Part paid" and not (0 < pay_amount <= total):
                errors.append("Amount paid now must be more than 0 and not more than the total.")
            if errors:
                for e in errors:
                    st.error(e)
            else:
                payload = dict(date=date, main=main, sub=sub, desc=desc.strip() or sub, qty=qty, unit=unit,
                               rate=rate, total=total, pay_amount=pay_amount, payer=payer, mode=mode,
                               pay_date=pay_date, notes=notes.strip(), review=review)
                try:
                    res = save_entries(path, lambda c: db_add_expense(c, payload))
                except Exception as e:  # noqa: BLE001
                    st.error(f"Nothing was saved. Reason: {e}")
                else:
                    pay_txt = f" and payment {res['payment_id']}" if res["payment_id"] else ""
                    st.session_state["flash"] = (saved_text(f"expense {res['expense_id']}{pay_txt}: {inr(total)} for {sub}", res), res["excel_msg"])
                    st.session_state["fv"] = fv + 1
                    st.rerun()

    # -------------------------------------------------------------- Manage expenses
    with tab_manage:
        if not state.expenses:
            st.info("No expenses to edit or delete yet.")
        else:
            expenses_by_id = {e["Expense ID"]: e for e in state.expenses}

            def expense_label(expense_id):
                e = expenses_by_id[expense_id]
                date_label = short_date(e["Expense Date"]) if e["Expense Date"] else e["Date as Written"] or "no date"
                return f"{expense_id} · {date_label} · {e['Subcategory']} · {e['Description'] or ''}"

            expense_id = st.selectbox(
                "Choose an expense", list(reversed(expenses_by_id)), format_func=expense_label,
                key=key("manage_expense")
            )
            expense = expenses_by_id[expense_id]
            st.caption(f"Recorded cost: {inr(expense['Recorded Cost (₹)'] or 0)}")

            with st.form(key=key(f"edit_form_{expense_id}")):
                e1, e2 = st.columns(2)
                edit_date = e1.date_input(
                    "Date", value=expense["Expense Date"] or dt.date.today(),
                    key=key(f"edit_date_{expense_id}"), format="DD/MM/YYYY",
                )
                main_options = sorted({m for m, _ in state.cats})
                current_main = expense["Main Category"]
                main_index = pick_index(main_options, current_main)
                edit_main = e2.selectbox(
                    "Main category", main_options, index=main_index, key=key(f"edit_main_{expense_id}")
                )
                sub_options = sorted(s for m, s in state.cats if m == edit_main)
                edit_sub = st.selectbox(
                    "Category", sub_options, index=pick_index(sub_options, expense["Subcategory"]),
                    key=key(f"edit_sub_{expense_id}"),
                )
                edit_desc = st.text_input(
                    "What was it for?", value=expense["Description"] or "", key=key(f"edit_desc_{expense_id}")
                )

                q1, q2, q3 = st.columns(3)
                edit_qty = q1.number_input(
                    "Quantity (optional)", min_value=0.0, value=float(expense["Quantity"] or 0),
                    step=1.0, format="%g", key=key(f"edit_qty_{expense_id}"),
                )
                edit_unit = q2.selectbox(
                    "Unit (optional)", state.units,
                    index=pick_index(state.units, expense["Unit"]) if expense["Unit"] in state.units else None,
                    accept_new_options=True, placeholder="bag, ton, truck…", key=key(f"edit_unit_{expense_id}"),
                )
                edit_rate = q3.number_input(
                    "Rate ₹ (optional)", min_value=0.0, value=float(expense["Rate (₹)"] or 0),
                    step=1.0, format="%g", key=key(f"edit_rate_{expense_id}"),
                )
                edit_total = st.number_input(
                    "Total cost (₹)", min_value=0.0, value=float(expense["Recorded Cost (₹)"] or 0),
                    step=100.0, format="%.2f", key=key(f"edit_total_{expense_id}"),
                )
                edit_review = st.checkbox(
                    "Flag this row for review", value=str(expense["Review Needed"] or "").lower() == "yes",
                    key=key(f"edit_review_{expense_id}"),
                )
                edit_notes = st.text_input(
                    "Notes (optional)", value=expense["Notes"] or "", key=key(f"edit_notes_{expense_id}")
                )
                save_edit = st.form_submit_button("Save changes", type="primary")

            if save_edit:
                if edit_total <= 0:
                    st.error("Enter a total cost greater than 0.")
                else:
                    payload = dict(
                        date=edit_date, main=edit_main, sub=edit_sub, desc=edit_desc.strip() or edit_sub,
                        qty=edit_qty, unit=edit_unit, rate=edit_rate, total=edit_total,
                        review=edit_review, notes=edit_notes.strip(),
                    )
                    try:
                        res = save_entries(path, lambda c: (db_update_expense(c, expense_id, payload) or {}))
                    except Exception as e:  # noqa: BLE001
                        st.error(f"Changes were not saved. Reason: {e}")
                    else:
                        st.session_state["flash"] = (
                            saved_text(f"changes to expense {expense_id}", res), res["excel_msg"]
                        )
                        st.session_state["fv"] = fv + 1
                        st.rerun()

            # ---------------------------------------------------------- Payment status
            st.divider()
            st.subheader("Payment status")
            link = expense["Link Group"]
            if not link:
                st.info("This expense has no Link Group, so the app can't match payments to it. "
                        "Add a Link Group in Excel (and re-import) to manage its payments here.")
            else:
                cost_g = round(state.cost_by_link.get(link, 0.0), 2)
                paid_g = round(state.paid_by_link.get(link, 0.0), 2)
                owed_g = round(cost_g - paid_g, 2)
                cur_status = payment_status(cost_g, paid_g)
                linked = [p for p in state.payments if p["Link Group"] == link]
                st.caption(f"Now: **{cur_status}** · cost {inr(cost_g)} · paid {inr(paid_g)} · owed {inr(owed_g)}")
                if linked:
                    st.dataframe(
                        [{"ID": p["Payment ID"],
                          "Date": short_date(p["Payment Date"]) if p["Payment Date"] else p["Date as Written"] or "-",
                          "Amount": inr(p["Amount (₹)"]), "By": p["Payer"], "Mode": p["Account / Mode"]}
                         for p in linked],
                        hide_index=True,
                    )
                else:
                    st.caption("No payments recorded against this expense yet.")

                new_status = st.radio(
                    "Change payment status to", STATUS_OPTIONS, horizontal=True,
                    index={"Not paid yet": 0, "Part paid": 1}.get(cur_status, 2),
                    key=key(f"pstatus_{expense_id}"),
                )
                target = None   # what the total paid should become; None = nothing to do
                if new_status == "Not paid yet":
                    if paid_g < 0.005:
                        st.info("Already unpaid - nothing to change.")
                    else:
                        target = 0.0
                elif new_status == "Paid in full":
                    if abs(owed_g) < 0.005:
                        st.info("Already paid in full - nothing to change.")
                    else:  # owed -> add a payment; overpaid -> trim the payments back down to the cost
                        target = cost_g
                else:  # Part paid
                    default_total = paid_g if 0 < paid_g < cost_g else 0.0
                    wanted = st.number_input(
                        "Total paid so far should be (₹)", min_value=0.0, value=float(default_total),
                        step=100.0, format="%.2f", key=key(f"ptarget_{expense_id}"),
                    )
                    if not (0 < wanted < cost_g):
                        st.caption(f"Enter an amount above ₹0 and below the cost ({inr(cost_g)}).")
                    elif abs(wanted - paid_g) < 0.005:
                        st.info("That's what's already recorded - nothing to change.")
                    else:
                        target = round(wanted, 2)

                sp_date, sp_payer, sp_mode, confirm_remove = dt.date.today(), None, None, True
                if target is not None and target > paid_g + 0.005:
                    st.caption(f"A new payment of **{inr(target - paid_g)}** will be added.")
                    sp_date = st.date_input("Payment date", value=dt.date.today(),
                                            key=key(f"spdate_{expense_id}"), format="DD/MM/YYYY")
                    s1, s2 = st.columns(2)
                    sp_payer, sp_mode = payer_mode_widgets(s1, s2, PAYERS_ALL, MODES_ALL,
                                                           lambda n: key(f"s{n}_{expense_id}"))
                elif target is not None and target < paid_g - 0.005:
                    st.warning(
                        f"This removes {inr(paid_g - target)} of recorded payments (newest first"
                        + (", so all payment records for this expense are deleted" if target == 0 else "; the last one may be reduced")
                        + "). The Payments sheet in Excel is updated too."
                    )
                    confirm_remove = st.checkbox("Yes, remove those payments", key=key(f"sconfirm_{expense_id}"))

                if st.button("Update payment status", type="primary", disabled=target is None or not confirm_remove,
                             key=key(f"pstatus_btn_{expense_id}")):
                    payload = dict(
                        date=sp_date, payer=sp_payer, mode=sp_mode, main=expense["Main Category"],
                        sub=expense["Subcategory"], desc=f"Payment - {expense['Description'] or ''}".strip(" -"),
                        notes="",
                    )
                    try:
                        res = save_entries(path, lambda c: db_set_paid_total(c, link, target, **payload))
                    except Exception as e:  # noqa: BLE001
                        st.error(f"Nothing was changed. Reason: {e}")
                    else:
                        if res["added"]:
                            what = f"payment {res['added']} added - {expense_id} is now {new_status.lower()}"
                        else:
                            n_gone = len(res["removed"])
                            bits = []
                            if n_gone:
                                bits.append(f"{n_gone} payment record{'s' if n_gone != 1 else ''} removed")
                            if res["reduced"]:
                                bits.append(f"payment {res['reduced']} reduced")
                            what = f"{' and '.join(bits)} - {expense_id} is now {new_status.lower()}"
                        st.session_state["flash"] = (saved_text(what, res), res["excel_msg"])
                        st.session_state["fv"] = fv + 1
                        st.rerun()

            # ---------------------------------------------------------- Delete
            st.divider()
            linked_payments = sum(
                p["Link Group"] == expense["Link Group"]
                for p in state.payments if expense["Link Group"]
            )
            shared_bill = bool(expense["Link Group"]) and sum(
                e["Link Group"] == expense["Link Group"] for e in state.expenses) > 1
            also_delete_payments = False
            if linked_payments and shared_bill:
                st.info(f"{linked_payments} payment{'s are' if linked_payments != 1 else ' is'} linked to this bill, "
                        "which other expenses share, so they will stay.")
            elif linked_payments:
                also_delete_payments = st.checkbox(
                    f"Also delete the {linked_payments} payment record{'s' if linked_payments != 1 else ''} "
                    f"linked to it ({inr(paid_g)})", value=True, key=key(f"del_pay_{expense_id}"))
            confirm_delete = st.checkbox(
                f"I understand this will delete expense {expense_id}", key=key(f"confirm_delete_{expense_id}")
            )
            if st.button(
                "Delete expense", type="secondary", disabled=not confirm_delete,
                key=key(f"delete_expense_{expense_id}"),
            ):
                try:
                    res = save_entries(path, lambda c: (db_delete_expense(c, expense_id, also_delete_payments) or {}))
                except Exception as e:  # noqa: BLE001
                    st.error(f"Expense was not deleted. Reason: {e}")
                else:
                    st.session_state["flash"] = (
                        saved_text(f"deletion of expense {expense_id}", res), res["excel_msg"]
                    )
                    st.session_state["fv"] = fv + 1
                    st.rerun()

    # ------------------------------------------------------------------ Pay a pending bill
    with tab_pay:
        if not state.pending:
            st.info("Nothing pending - every recorded purchase is fully paid. 🎉")
        else:
            pay_mode = st.radio("Pay", ["One bill", "Several bills of one category"], horizontal=True,
                                label_visibility="collapsed", key=key("paymode"))

            if pay_mode == "One bill":
                by_link = {p["link"]: p for p in state.pending}
                labels = {
                    g: f"{p['sub']} · {p['desc'][:40]} · {short_date(p['date']) if p['date'] else 'no date'} · owed {inr(p['balance'])}"
                    for g, p in by_link.items()
                }
                sel = st.selectbox("Which bill are you paying?", list(by_link), format_func=labels.get, key=key("bill"))
                bill = by_link[sel]
                st.caption(f"Cost {inr(bill['cost'])} · paid so far {inr(bill['paid'])} · **owed {inr(bill['balance'])}**")
                a1, a2 = st.columns(2)
                amt = a1.number_input("Amount paying now (₹)", min_value=0.0, value=float(bill["balance"]), step=100.0,
                                      format="%.2f", key=key(f"amt_{sel}"))
                pdate = a2.date_input("Payment date", value=dt.date.today(), key=key("pdate"), format="DD/MM/YYYY")
                b1, b2 = st.columns(2)
                ppayer = b1.selectbox("Paid by", PAYERS_ALL, key=key("ppayer"))
                if ppayer == "Papa":
                    pmode = "Cash"
                    b2.text_input("Account / mode", value="Cash (Papa rule)", disabled=True, key=key("ppapamode"))
                else:
                    pmode = b2.selectbox("Account / mode", MODES_ALL, key=key("pmode"))
                pnotes = st.text_input("Notes (optional)", key=key("pnotes"))
                if amt > bill["balance"] + 0.005:
                    st.warning(f"That's {inr(amt - bill['balance'])} more than what's owed - it will show as overpaid.")

                if st.button("Save payment", type="primary", key=key("savepay")):
                    if amt <= 0:
                        st.error("Enter an amount greater than 0.")
                    else:
                        payload = dict(date=pdate, main=bill["main"], sub=bill["sub"], amount=amt, payer=ppayer,
                                       mode=pmode, desc=f"Payment - {bill['desc']}".strip(" -"), link=sel, notes=pnotes.strip())
                        try:
                            res = save_entries(path, lambda c: db_add_payment(c, payload))
                        except Exception as e:  # noqa: BLE001
                            st.error(f"Nothing was saved. Reason: {e}")
                        else:
                            st.session_state["flash"] = (saved_text(f"payment {res['payment_id']}: {inr(amt)} towards {bill['sub']}", res), res["excel_msg"])
                            st.session_state["fv"] = fv + 1
                            st.rerun()

            else:
                # One lump sum for several deliveries of the same category (e.g. all the brick loads).
                st.caption("Pay once for all the pending bills of a category. The money is spread over the bills, "
                           "oldest first, and each bill gets its own payment record - so every bill closes properly.")
                by_sub: dict[str, list] = {}
                for p in state.pending:
                    by_sub.setdefault(p["sub"], []).append(p)

                def cat_label(s):
                    n = len(by_sub[s])
                    return f"{s} · {n} bill{'s' if n != 1 else ''} · owed {inr(sum(b['balance'] for b in by_sub[s]))}"

                cat = st.selectbox("Category", sorted(by_sub), format_func=cat_label, key=key("catpay"))
                bills = sorted(by_sub[cat], key=lambda b: (b["date"] or dt.date.min, b["link"]))  # oldest first
                bill_by_link = {b["link"]: b for b in bills}

                def bill_label(g):
                    b = bill_by_link[g]
                    return f"{short_date(b['date']) if b['date'] else 'no date'} · {b['desc'][:40]} · owed {inr(b['balance'])}"

                chosen = st.multiselect("Bills to include", list(bill_by_link), default=list(bill_by_link),
                                        format_func=bill_label, key=key(f"catbills_{cat}"))
                sel_bills = [bill_by_link[g] for g in chosen]
                if not sel_bills:
                    st.info("Pick at least one bill.")
                else:
                    total_owed = round(sum(b["balance"] for b in sel_bills), 2)
                    st.caption(f"{len(sel_bills)} bill{'s' if len(sel_bills) != 1 else ''} selected · "
                               f"**total owed {inr(total_owed)}**")
                    a1, a2 = st.columns(2)
                    lump = a1.number_input("Total amount paying now (₹)", min_value=0.0, value=float(total_owed),
                                           step=100.0, format="%.2f", key=key(f"lump_{cat}_{total_owed}"))
                    cdate = a2.date_input("Payment date", value=dt.date.today(), key=key("cpdate"), format="DD/MM/YYYY")
                    b1, b2 = st.columns(2)
                    cpayer, cmode = payer_mode_widgets(b1, b2, PAYERS_ALL, MODES_ALL, lambda n: key(f"c{n}"))
                    cnotes = st.text_input("Notes (optional)", key=key("cnotes"))

                    alloc, leftover = allocate(sel_bills, lump)
                    applied = {b["link"]: a for b, a in alloc}
                    if lump > 0:
                        st.dataframe(
                            [{"Date": short_date(b["date"]) if b["date"] else "-", "For": b["desc"],
                              "Owed": inr(b["balance"]), "Paying now": inr(applied.get(b["link"], 0)),
                              "Still owed": inr(b["balance"] - applied.get(b["link"], 0))}
                             for b in sorted(sel_bills, key=lambda b: (b["date"] or dt.date.min, b["link"]))],
                            hide_index=True,
                        )
                    if leftover > 0.005:
                        st.error(f"That is {inr(leftover)} more than the selected bills owe. Lower the amount, "
                                 "or use 'One bill' if you really want to overpay.")
                    elif lump > 0 and abs(lump - total_owed) < 0.005:
                        st.success(f"This closes all {len(sel_bills)} selected bill{'s' if len(sel_bills) != 1 else ''}.")

                    if st.button("Save payments", type="primary", key=key("savecatpay")):
                        if lump <= 0:
                            st.error("Enter an amount greater than 0.")
                        elif leftover > 0.005:
                            st.error("The amount is more than the selected bills owe.")
                        else:
                            note = f"Part of {inr(lump)} lump-sum payment for {cat}" + (
                                f" · {cnotes.strip()}" if cnotes.strip() else "")
                            payload = dict(allocations=alloc, date=cdate, payer=cpayer, mode=cmode, notes=note)
                            try:
                                res = save_entries(path, lambda c: db_add_split_payment(c, **payload))
                            except Exception as e:  # noqa: BLE001
                                st.error(f"Nothing was saved. Reason: {e}")
                            else:
                                ids = res["payment_ids"]
                                st.session_state["flash"] = (
                                    saved_text(f"{len(ids)} payment{'s' if len(ids) != 1 else ''} "
                                               f"({', '.join(ids)}): {inr(lump)} towards {cat}", res),
                                    res["excel_msg"])
                                st.session_state["fv"] = fv + 1
                                st.rerun()

    # ------------------------------------------------------------------ Categories
    with tab_cat:
        st.caption("You can also create a category on the spot while adding an expense. "
                   "New categories automatically appear on your Dashboard and Reconciliation sheets.")
        st.dataframe(
            [{"Main category": c["main"], "Category": c["sub"], "Cost": inr(c["cost"]),
              "Paid": inr(c["paid"]), "Balance": inr(c["cost"] - c["paid"])} for c in state.by_cat],
            hide_index=True,
        )
        st.markdown("**Add a category**")
        mains2 = sorted({m for m, _ in state.cats})
        x1, x2 = st.columns(2)
        m_sel = x1.selectbox("Main category", mains2 + [NEW_MAIN], key=key("cm"))
        new_m = x1.text_input("New main category name", key=key("cnm")).strip() if m_sel == NEW_MAIN else m_sel
        new_s = x2.text_input("Category name", placeholder="e.g. Marble", key=key("cs")).strip()
        if st.button("Add category", key=key("addcat")):
            known = {s.lower(): m for m, s in state.cats}
            if not new_m or not new_s:
                st.error("Fill in both the main category and the category name.")
            elif new_s.lower() in known:
                st.error(f"'{new_s}' already exists under {known[new_s.lower()]}.")
            else:
                try:
                    res = save_entries(path, lambda c: {"ok": db_add_category(c, new_m, new_s)})
                except Exception as e:  # noqa: BLE001
                    st.error(f"Nothing was saved. Reason: {e}")
                else:
                    st.session_state["flash"] = (saved_text(f"category '{new_s}' under {new_m}", res), res["excel_msg"])
                    st.session_state["fv"] = fv + 1
                    st.rerun()

    # ------------------------------------------------------------------ Overview
    with tab_over:
        if state.overpaid or state.orphans:
            st.subheader("⚠️ Payment check")
            st.caption("These are what make a category show paid > cost (negative balance).")
        if state.overpaid:
            st.markdown("**Bills paid more than their cost**")
            st.dataframe(
                [{"Date": short_date(o["date"]) if o["date"] else "-", "Category": o["sub"], "For": o["desc"],
                  "Cost": inr(o["cost"]), "Paid": inr(o["paid"]), "Overpaid by": inr(o["over"])} for o in state.overpaid],
                hide_index=True)
            st.caption("Fix: Manage expenses → pick it → Payment status → 'Paid in full' trims the payments back to the cost. "
                       "Or edit the cost if the cost was the mistake.")
        over_links = {o["link"] for o in state.overpaid}
        fix_rows = []
        for p in state.payments:
            if p["Link Group"] not in state.cost_by_link:
                fix_rows.append((p, "Expense missing"))
            elif p["Link Group"] in over_links:
                fix_rows.append((p, "Bill overpaid"))
        if fix_rows:
            st.markdown("**Payments to check** - the payment is saved but its expense is missing, or the bill has too many payments")
            st.dataframe(
                [{"ID": p["Payment ID"], "Date": short_date(p["Payment Date"]) if p["Payment Date"] else "-",
                  "Category": p["Subcategory"], "Amount": inr(p["Amount (₹)"]), "By": p["Payer"],
                  "For": p["Description"] or "", "Problem": why} for p, why in fix_rows],
                hide_index=True)
            st.caption("Old entries from your original sheet (adjustments, credits) can be intentional - only change ones you recognise.")
            fix_by_id = {p["Payment ID"]: (p, why) for p, why in fix_rows}
            oid = st.selectbox("Payment to fix", list(fix_by_id), key=key("orph"),
                               format_func=lambda i: f"{i} · {fix_by_id[i][0]['Subcategory']} · "
                                                    f"{inr(fix_by_id[i][0]['Amount (₹)'])} · {fix_by_id[i][1]}")
            pay, why = fix_by_id[oid]
            pamt = num(pay["Amount (₹)"]) or 0
            fix = st.radio("What to do", ["Attach it to a bill", "Create the missing expense", "Delete this payment"],
                           horizontal=True, key=key("orphfix"))

            if fix == "Attach it to a bill":
                bills_o = sorted(
                    [b for b in state.bills if b["link"] != pay["Link Group"]],
                    key=lambda b: (b["sub"] != pay["Subcategory"], b["balance"] <= 0.005,
                                   -(b["date"] or dt.date.min).toordinal()))
                if not bills_o:
                    st.info("There is no other bill to attach it to.")
                else:
                    bo = {b["link"]: b for b in bills_o}

                    def bill_txt(g):
                        b = bo[g]
                        left = ("paid in full" if abs(b["balance"]) < 0.005
                                else f"owed {inr(b['balance'])}" if b["balance"] > 0 else f"overpaid {inr(-b['balance'])}")
                        return (f"{b['sub']} · {b['desc'][:40]} · {short_date(b['date']) if b['date'] else 'no date'}"
                                f" · cost {inr(b['cost'])} · {left}")

                    tgt = st.selectbox("Attach to which bill? (all bills, same category first)", list(bo),
                                       format_func=bill_txt, key=key(f"orphbill_{oid}"))
                    if pamt > bo[tgt]["balance"] + 0.005:
                        st.warning(f"This payment is {inr(pamt - max(bo[tgt]['balance'], 0))} more than that bill still owes, "
                                   "so it would show as overpaid. Pick the bill it really belongs to, or use 'Create the missing expense'.")
                    if st.button("Attach payment", type="primary", key=key("orphattach")):
                        try:
                            res = save_entries(path, lambda c: (db_relink_payment(c, oid, tgt, bo[tgt]["main"], bo[tgt]["sub"]) or {}))
                        except Exception as e:  # noqa: BLE001
                            st.error(f"Nothing was changed. Reason: {e}")
                        else:
                            st.session_state["flash"] = (saved_text(f"payment {oid} attached to {bo[tgt]['sub']}", res), res["excel_msg"])
                            st.session_state["fv"] = fv + 1
                            st.rerun()

            elif fix == "Create the missing expense":
                sharing = [p for p in state.payments if p["Link Group"] == pay["Link Group"]] if why == "Expense missing" and pay["Link Group"] else [pay]
                default_cost = round(sum(num(p["Amount (₹)"]) or 0 for p in sharing), 2)
                if len(sharing) > 1:
                    st.caption(f"{len(sharing)} payments share this missing bill (total {inr(default_cost)}); "
                               "the new expense will cover all of them.")
                pairs = sorted(state.cats)
                now = (pay["Main Category"], pay["Subcategory"])
                if all(now) and now not in pairs:
                    pairs.append(now)
                pair = st.selectbox("Category", pairs, index=pick_index(pairs, now), key=key(f"ocat_{oid}"),
                                    format_func=lambda t: f"{t[0]} › {t[1]}")
                x1, x2 = st.columns(2)
                odate = x1.date_input("Expense date", value=pay["Payment Date"] or dt.date.today(),
                                      key=key(f"odate_{oid}"), format="DD/MM/YYYY")
                ocost = x2.number_input("Total cost (₹)", min_value=0.0, value=float(default_cost), step=100.0,
                                        format="%.2f", key=key(f"ocost_{oid}"))
                odesc = st.text_input("What was it for?", value=re.sub(r"^Payment - ", "", pay["Description"] or "") or pair[1],
                                      key=key(f"odesc_{oid}"))
                if st.button("Create expense", type="primary", key=key("orphcreate")):
                    if ocost <= 0:
                        st.error("Enter a total cost greater than 0.")
                    else:
                        payload = dict(date=odate, main=pair[0], sub=pair[1], desc=odesc.strip() or pair[1], total=ocost)
                        try:
                            res = save_entries(path, lambda c: db_create_expense_for_payment(c, oid, payload))
                        except Exception as e:  # noqa: BLE001
                            st.error(f"Nothing was saved. Reason: {e}")
                        else:
                            st.session_state["flash"] = (saved_text(f"expense {res['expense_id']} for {pair[1]} ({inr(ocost)}), matched to payment {oid}", res), res["excel_msg"])
                            st.session_state["fv"] = fv + 1
                            st.rerun()

            else:
                ok_del = st.checkbox(f"Yes, delete payment {oid} ({inr(pamt)})", key=key("orphdelconfirm"))
                if st.button("Delete payment", disabled=not ok_del, key=key("orphdel")):
                    try:
                        res = save_entries(path, lambda c: (db_delete_payment(c, oid) or {}))
                    except Exception as e:  # noqa: BLE001
                        st.error(f"Nothing was deleted. Reason: {e}")
                    else:
                        st.session_state["flash"] = (saved_text(f"deletion of payment {oid}", res), res["excel_msg"])
                        st.session_state["fv"] = fv + 1
                        st.rerun()
            st.divider()

        st.subheader("Money still owed")
        if state.pending:
            st.dataframe(
                [{"Date": short_date(p["date"]) if p["date"] else "-", "Category": p["sub"], "For": p["desc"],
                  "Cost": inr(p["cost"]), "Paid": inr(p["paid"]), "Owed": inr(p["balance"])} for p in state.pending],
                hide_index=True,
            )
        else:
            st.write("Nothing pending.")

        st.subheader("Recent expenses")
        recent = list(reversed(state.expenses[-10:]))
        st.dataframe(
            [{"ID": e["Expense ID"],
              "Date": (as_date(e["Expense Date"]) and short_date(as_date(e["Expense Date"]))) or e["Date as Written"] or "-",
              "Category": e["Subcategory"], "Description": e["Description"],
              "Cost": inr(e["Recorded Cost (₹)"]) if num(e["Recorded Cost (₹)"]) is not None else "unknown",
              "Owed": inr(state.balance_by_link.get(e["Link Group"], 0))} for e in recent],
            hide_index=True,
        )

        st.subheader("Recent payments")
        st.dataframe(
            [{"ID": p["Payment ID"],
              "Date": (as_date(p["Payment Date"]) and short_date(as_date(p["Payment Date"]))) or p["Date as Written"] or "-",
              "Category": p["Subcategory"], "Amount": inr(p["Amount (₹)"]), "By": p["Payer"],
              "Mode": p["Account / Mode"]} for p in reversed(state.payments[-10:])],
            hide_index=True,
        )

        if state.papa_sheet is not None and abs(state.papa_net - state.papa_sheet) > 0.5:
            st.warning(
                f"Heads-up: Papa's net cash payments in the Payments sheet now total {inr(state.papa_net)}, "
                f"but the 'Papa Settlement' sheet and Dashboard still show {inr(state.papa_sheet)} - those are typed-in "
                "numbers the app doesn't change. Update them when you next reconcile."
            )

    # ------------------------------------------------------------------ Backup
    with tab_bak:
        conn = open_db(path)
        try:
            n_ex = conn.execute("SELECT count(*) FROM expenses").fetchone()[0]
            n_pay = conn.execute("SELECT count(*) FROM payments").fetchone()[0]
            waiting = pending_count(conn)
            ex_rows = conn.execute("SELECT * FROM expenses ORDER BY rowid").fetchall()
            pay_rows = conn.execute("SELECT * FROM payments ORDER BY rowid").fetchall()
        finally:
            conn.close()
        snaps = sorted((path.parent / "backups").glob(f"{db_file.stem}_*.db"))
        st.markdown(f"**Database:** `{db_file}`  \n{n_ex} expenses · {n_pay} payments · "
                    f"{len(snaps)} database backups" + (f" (latest {snaps[-1].stem[-15:]})" if snaps else ""))
        st.caption("The database is your master copy; Excel is the dashboard the app keeps updated.")

        b1, b2 = st.columns(2)
        if b1.button("Sync to Excel now", key=key("sync")):
            conn = open_db(path)
            try:
                mark_missing_unsynced(conn, path) if path.exists() else None
                ok, msg = sync_to_excel(conn, path)
            except Exception as e:  # noqa: BLE001
                ok, msg = False, f"Excel couldn't be read ({e}). Use 'Recover Excel' below."
            finally:
                conn.close()
            st.session_state["flash"] = ("Excel is now up to date with the database." if ok else "Excel was not updated.", None if ok else msg)
            st.rerun()

        def to_csv(rows, fields):
            buf = io.StringIO()
            w = csv.writer(buf)
            w.writerow(fields)
            w.writerows([[r[f] for f in fields] for r in rows])
            return buf.getvalue().encode("utf-8-sig")

        d1, d2 = st.columns(2)
        d1.download_button("⬇️ Expenses (CSV)", to_csv(ex_rows, EXP_FIELDS), "expenses.csv", "text/csv")
        d2.download_button("⬇️ Payments (CSV)", to_csv(pay_rows, PAY_FIELDS), "payments.csv", "text/csv")

        with st.expander("Excel damaged or won't open?"):
            st.write("This sets the damaged file aside (renamed, never deleted), restores your newest healthy backup, "
                     "and adds back everything newer from the database. If there's no healthy backup, it rebuilds a plain "
                     "workbook from the database. Close Excel first.")
            if st.button("Recover Excel from database", key=key("recover")):
                conn = open_db(path)
                try:
                    how, ok, msg = recover_excel(path, conn)
                except Exception as e:  # noqa: BLE001
                    st.error(f"Couldn't recover: {e}")
                else:
                    st.session_state["flash"] = (how, None if ok else msg)
                    st.rerun()
                finally:
                    conn.close()

        with st.expander("I edited or deleted rows by hand in Excel"):
            st.write("Hand-added rows are picked up automatically. If you changed or deleted existing rows, "
                     "tick the box and re-import so the database matches Excel (a database backup is taken first).")
            if st.checkbox("Yes, replace the database's entries with what's in Excel now", key=key("confirm")):
                if st.button("Re-import from Excel", key=key("reimport")):
                    conn = open_db(path)
                    try:
                        n = reimport_from_excel(conn, path)
                    except Exception as e:  # noqa: BLE001
                        st.error(f"Couldn't read Excel: {e}")
                    else:
                        st.session_state["flash"] = (f"Re-imported {n} rows from Excel into the database.", None)
                        st.rerun()
                    finally:
                        conn.close()


main()

"""
export_dvdrental_report.py
==========================
Connects to the PostgreSQL 'dvdrental' sample database, auto-discovers every
.sql file in the ``qurey/`` folder, executes them, and exports each result
set to a separate sheet in one Excel workbook (sql_exercise_outputs.xlsx).

To add a new exercise just drop a ``<number>. Description.sql`` file into
``qurey/`` — no code changes needed.

Requirements
------------
    pip install -r requirements.txt

Usage
-----
    1. Copy .env.example to .env and fill in your database credentials.
    2. python export_dvdrental_report.py

Environment variables (read from .env via python-dotenv):
    DB_HOST, DB_PORT, DB_NAME, DB_USER, DB_PASSWORD
"""

import os
import re
import sys
from pathlib import Path

import psycopg2
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter
from dotenv import load_dotenv

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

QUERIES_DIR = Path(__file__).resolve().parent / "qurey"
OUTPUT_FILE = "sql_exercise_outputs.xlsx"

# ---------------------------------------------------------------------------
# Helpers – env validation
# ---------------------------------------------------------------------------

def _validate_env():
    required = ["DB_HOST", "DB_PORT", "DB_NAME", "DB_USER", "DB_PASSWORD"]
    missing = [v for v in required if not os.getenv(v)]
    if missing:
        print("ERROR - the following environment variables are not set:")
        for v in missing:
            print(f"  - {v}")
        print("\nCopy .env.example to .env and fill in the values, then re-run.")
        sys.exit(1)

# ---------------------------------------------------------------------------
# Helpers – discover .sql files and sort by leading number
# ---------------------------------------------------------------------------

def _discover_sql_files() -> list[tuple[int, Path]]:
    """Return [(number, path), ...] sorted by the leading integer in the filename."""
    if not QUERIES_DIR.is_dir():
        print(f"ERROR - queries directory not found: {QUERIES_DIR}")
        sys.exit(1)

    pattern = re.compile(r"^(\d+)")
    files = []
    for p in QUERIES_DIR.iterdir():
        if not p.is_file():
            continue
        # accept .sql files AND extensionless files (some editors omit .ext)
        if p.suffix.lower() not in (".sql", ""):
            continue
        m = pattern.match(p.name)
        if m:
            files.append((int(m.group(1)), p))

    files.sort(key=lambda t: t[0])
    return files

# ---------------------------------------------------------------------------
# Helpers – SQL statement splitting and auto-DROP
# ---------------------------------------------------------------------------

# Detect CREATE statements that need an IF EXISTS DROP beforehand
_CREATE_RE = re.compile(
    r"^\s*CREATE\s+"
    r"(OR\s+REPLACE\s+)?"
    r"(TEMP\s+TABLE|TEMPORARY\s+TABLE|MATERIALIZED\s+VIEW|VIEW)\s+"
    r"(?:IF\s+NOT\s+EXISTS\s+)?"
    r"(\S+)",
    re.IGNORECASE | re.MULTILINE,
)


def _split_statements(sql_text: str) -> list[str]:
    """Split raw SQL on semicolons, stripping comments and blank lines."""
    # Remove single-line comments
    cleaned = re.sub(r"--[^\n]*", "", sql_text)
    # Split on ; then strip each part
    raw = cleaned.split(";")
    stmts = []
    for s in raw:
        s = s.strip()
        if s:
            stmts.append(s)
    return stmts


def _auto_drop(stmts: list[str]) -> list[str]:
    """Prepend a DROP IF EXISTS for every CREATE VIEW / TEMP TABLE / MAT VIEW."""
    out = []
    for stmt in stmts:
        m = _CREATE_RE.match(stmt)
        if m:
            kind = m.group(2).upper()      # e.g. VIEW, TEMP TABLE, MATERIALIZED VIEW
            name = m.group(3)
            if "TEMP" in kind or "TEMPORARY" in kind:
                out.append(f"DROP TABLE IF EXISTS {name};")
            elif "MATERIALIZED" in kind:
                out.append(f"DROP MATERIALIZED VIEW IF EXISTS {name};")
            else:
                out.append(f"DROP VIEW IF EXISTS {name};")
        out.append(stmt)
    return out

# ---------------------------------------------------------------------------
# Helpers – execute a full .sql file and return the last result set
# ---------------------------------------------------------------------------

def _execute_sql_file(cur, sql_text: str):
    """Execute every statement in *sql_text*.

    Returns (columns, rows) from the **last** statement that produced a
    result set, or (None, []) if none did.
    """
    stmts = _split_statements(sql_text)
    stmts = _auto_drop(stmts)

    last_columns = None
    last_rows = []

    for stmt in stmts:
        cur.execute(stmt)
        if cur.description:                       # SELECT / RETURNing etc.
            last_columns = [desc[0] for desc in cur.description]
            last_rows = cur.fetchall()

    return last_columns, last_rows

# ---------------------------------------------------------------------------
# Helpers – Excel writing
# ---------------------------------------------------------------------------

def _auto_fit_columns(ws, min_width=10, max_width=50):
    for col_idx, col_cells in enumerate(ws.columns, 1):
        lengths = []
        for cell in col_cells:
            val = str(cell.value) if cell.value is not None else ""
            lengths.append(len(val))
        best = max(lengths) if lengths else min_width
        ws.column_dimensions[get_column_letter(col_idx)].width = min(
            max(best + 2, min_width), max_width
        )


def _write_sheet(wb, sheet_name, columns, rows):
    ws = wb.create_sheet(title=sheet_name)
    bold = Font(bold=True)
    for col_idx, col_name in enumerate(columns, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = bold
        cell.alignment = Alignment(horizontal="center")
    for row_idx, row in enumerate(rows, 2):
        for col_idx, val in enumerate(row, 1):
            ws.cell(row=row_idx, column=col_idx, value=val)
    _auto_fit_columns(ws)

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    load_dotenv()
    _validate_env()

    sql_files = _discover_sql_files()
    if not sql_files:
        print(f"ERROR - no .sql files found in {QUERIES_DIR}")
        sys.exit(1)

    wb = Workbook()
    wb.remove(wb.active)

    succeeded = 0
    failed = 0
    failures: list[str] = []

    conn = None
    try:
        conn = psycopg2.connect(
            host=os.getenv("DB_HOST"),
            port=os.getenv("DB_PORT"),
            dbname=os.getenv("DB_NAME"),
            user=os.getenv("DB_USER"),
            password=os.getenv("DB_PASSWORD"),
        )
        cur = conn.cursor()

        total = len(sql_files)
        for idx, (num, path) in enumerate(sql_files, 1):
            qnum = f"Q{num}"
            label = path.stem                    # e.g. "3. Rating Breakdown"
            print(f"[{idx}/{total}] Running {qnum}: {label} ... ", end="", flush=True)

            try:
                sql_text = path.read_text(encoding="utf-8")
                columns, rows = _execute_sql_file(cur, sql_text)
                conn.commit()

                if columns is None:
                    print("OK (no result set)")
                    # still write a sheet so the slot exists
                    ws = wb.create_sheet(title=qnum)
                    ws.cell(row=1, column=1, value=label)
                    ws.cell(row=2, column=1, value="(statement produced no rows)")
                else:
                    _write_sheet(wb, qnum, columns, rows)
                    print(f"OK ({len(rows)} rows)")

                succeeded += 1

            except Exception as exc:
                conn.rollback()
                print(f"FAILED ({exc})")
                failed += 1
                failures.append(f"{qnum}: {label} - {exc}")
                ws = wb.create_sheet(title=qnum)
                ws.cell(row=1, column=1, value=f"ERROR: {exc}")

        cur.close()

    except psycopg2.OperationalError as exc:
        print(f"\nERROR - could not connect to the database: {exc}")
        sys.exit(1)
    finally:
        if conn is not None:
            conn.close()

    wb.save(OUTPUT_FILE)

    print("\n" + "=" * 55)
    print(f"  Total queries : {total}")
    print(f"  Succeeded     : {succeeded}")
    print(f"  Failed        : {failed}")
    if failures:
        print("\n  Failures:")
        for f in failures:
            print(f"    - {f}")
    print(f"\n  Output file   : {os.path.abspath(OUTPUT_FILE)}")
    print("=" * 55)


if __name__ == "__main__":
    main()

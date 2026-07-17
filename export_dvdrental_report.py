"""
export_dvdrental_report.py
==========================
Connects to the PostgreSQL 'dvdrental' sample database, runs 15 SQL exercises,
and exports every result set to a separate sheet in one Excel workbook
(sql_exercise_outputs.xlsx).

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
import sys
from collections import OrderedDict

import psycopg2
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
from openpyxl.utils import get_column_letter
from dotenv import load_dotenv

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

OUTPUT_FILE = "sql_exercise_outputs.xlsx"
TOTAL_QUERIES = 15  # target count; script handles missing ones gracefully

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _validate_env():
    """Ensure every required env var is set; exit early with a clear message if not."""
    required = ["DB_HOST", "DB_PORT", "DB_NAME", "DB_USER", "DB_PASSWORD"]
    missing = [v for v in required if not os.getenv(v)]
    if missing:
        print("ERROR – the following environment variables are not set:")
        for v in missing:
            print(f"  - {v}")
        print("\nCopy .env.example to .env and fill in the values, then re-run.")
        sys.exit(1)


def _auto_fit_columns(ws, min_width=10, max_width=50):
    """Set each column width to the longest value it contains (clamped)."""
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
    """Write a result set into a new sheet with bold headers and auto-fit widths."""
    ws = wb.create_sheet(title=sheet_name)
    bold = Font(bold=True)

    # Header row
    for col_idx, col_name in enumerate(columns, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.font = bold
        cell.alignment = Alignment(horizontal="center")

    # Data rows
    for row_idx, row in enumerate(rows, 2):
        for col_idx, val in enumerate(row, 1):
            ws.cell(row=row_idx, column=col_idx, value=val)

    _auto_fit_columns(ws)

# ---------------------------------------------------------------------------
# Query functions – each returns (columns: list[str], rows: list[tuple])
# ---------------------------------------------------------------------------

def run_q1(cur):
    """Q1 – First Look at the Catalog: first 10 films ordered by title."""
    cur.execute("""
        SELECT
            title       AS "Film Title",
            rental_rate AS "Daily Price"
        FROM film
        ORDER BY title ASC
        LIMIT 10;
    """)
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q2(cur):
    """Q2 – The A-List Just Right: A-titled films between 60-120 min."""
    cur.execute("""
        SELECT title, length
        FROM film
        WHERE length BETWEEN 60 AND 120
          AND title LIKE 'A%%'
        ORDER BY length;
    """)
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q3(cur):
    """Q3 – Rating Breakdown: count of films per MPAA rating."""
    cur.execute("""
        SELECT
            rating,
            COUNT(*) AS film_count
        FROM film
        GROUP BY rating
        ORDER BY film_count DESC;
    """)
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q4(cur):
    """Q4 – The Crowded Shelves: categories with more than 65 films."""
    cur.execute("""
        SELECT
            (
                SELECT name
                FROM category
                WHERE category.category_id = film_category.category_id
            ) AS category,
            COUNT(*) AS film_count
        FROM film_category
        GROUP BY category_id
        HAVING COUNT(*) > 65
        ORDER BY film_count DESC;
    """)
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q5(cur):
    """Q5 – What Genre Is That Film: every film with its category via JOINs."""
    cur.execute("""
        SELECT
            f.title,
            c.name AS category
        FROM film AS f
        INNER JOIN film_category AS fc ON f.film_id = fc.film_id
        INNER JOIN category AS c       ON fc.category_id = c.category_id
        ORDER BY category, title;
    """)
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q6(cur):
    """Q6 – Clean Up the Customer List: customer name + email domain."""
    cur.execute("""
        SELECT
            CONCAT(first_name, ' ', last_name)       AS customer_name,
            SUBSTRING(email FROM POSITION('@' IN email) + 1) AS email_domain
        FROM customer;
    """)
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q7(cur):
    """Q7 – One Directory: UNION of actors and staff with a type label."""
    cur.execute("""
        SELECT first_name, last_name, 'Actor' AS type
        FROM actor
        UNION ALL
        SELECT first_name, last_name, 'Staff' AS type
        FROM staff;
    """)
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q8(cur):
    """Q8 – Length of Film: bucket films into Short / Medium / Long."""
    cur.execute("""
        SELECT
            CASE
                WHEN length < 60              THEN 'Short'
                WHEN length BETWEEN 60 AND 120 THEN 'Medium'
                ELSE 'Long'
            END AS length_bucket,
            COUNT(*) AS films
        FROM film
        GROUP BY length_bucket;
    """)
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q9(cur):
    """Q9 – The Big Spenders: customers who spent above the average total."""
    cur.execute("""
        WITH customer_spending AS (
            SELECT
                c.customer_id,
                CONCAT(c.first_name, ' ', c.last_name) AS customer_name,
                SUM(p.amount) AS total_spent
            FROM customer c
            INNER JOIN payment p ON c.customer_id = p.customer_id
            GROUP BY c.customer_id, c.first_name, c.last_name
        )
        SELECT customer_name, total_spent
        FROM customer_spending
        WHERE total_spent > (SELECT AVG(total_spent) FROM customer_spending)
        ORDER BY total_spent DESC;
    """)
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q10(cur):
    """Q10 – Pricier Than Average: films with rental_rate above the overall mean."""
    cur.execute("""
        SELECT title, rental_rate
        FROM film
        WHERE rental_rate > (SELECT AVG(rental_rate) FROM film)
        ORDER BY rental_rate DESC;
    """)
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q11(cur):
    """Q11 – Top Films in Each Genre: RANK window function by rental count."""
    cur.execute("""
        SELECT
            c.name  AS category,
            f.title,
            COUNT(r.rental_id) AS rentals,
            RANK() OVER (
                PARTITION BY c.name
                ORDER BY COUNT(r.rental_id) DESC
            ) AS rnk
        FROM film AS f
        INNER JOIN film_category AS fc ON f.film_id  = fc.film_id
        INNER JOIN category AS c       ON fc.category_id = c.category_id
        INNER JOIN inventory AS i      ON f.film_id  = i.film_id
        INNER JOIN rental AS r         ON i.inventory_id = r.inventory_id
        GROUP BY c.name, f.title
        ORDER BY c.name, rnk;
    """)
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q12(cur):
    """Q12 – A Reusable Film Catalog: CREATE VIEW then SELECT Comedy films.

    Drops any existing film_catalog view first so the script is idempotent.
    """
    cur.execute("DROP VIEW IF EXISTS film_catalog;")
    cur.execute("""
        CREATE VIEW film_catalog AS
        SELECT
            f.title,
            c.name        AS category,
            f.rental_rate,
            f.length
        FROM film AS f
        INNER JOIN film_category AS fc ON f.film_id     = fc.film_id
        INNER JOIN category AS c       ON fc.category_id = c.category_id;
    """)
    cur.execute("""
        SELECT title, rental_rate, length
        FROM film_catalog
        WHERE category = 'Comedy'
        ORDER BY title;
    """)
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q13(cur):
    """Q13 – Cached Revenue by Category: materialized view then top-5 query.

    Drops any existing category_revenue mat-view first, creates it,
    refreshes it, and then reads the top 5 categories by revenue.
    """
    cur.execute("DROP MATERIALIZED VIEW IF EXISTS category_revenue;")
    cur.execute("""
        CREATE MATERIALIZED VIEW category_revenue AS
        SELECT
            c.name AS category,
            SUM(p.amount) AS revenue
        FROM payment AS p
        INNER JOIN rental AS r       ON p.rental_id    = r.rental_id
        INNER JOIN inventory AS i    ON r.inventory_id = i.inventory_id
        INNER JOIN film_category AS fc ON i.film_id    = fc.film_id
        INNER JOIN category AS c     ON fc.category_id = c.category_id
        GROUP BY c.name;
    """)
    cur.execute("REFRESH MATERIALIZED VIEW category_revenue;")
    cur.execute("""
        SELECT category, revenue
        FROM category_revenue
        ORDER BY revenue DESC
        LIMIT 5;
    """)
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q14(cur):
    """Q14 – Stage the Top 10: temp table of most-rented films, then SELECT."""
    cur.execute("""
        CREATE TEMP TABLE top_10_films AS
        SELECT
            f.title,
            COUNT(r.rental_id) AS rentals
        FROM film AS f
        INNER JOIN inventory AS i ON f.film_id     = i.film_id
        INNER JOIN rental AS r    ON i.inventory_id = r.inventory_id
        GROUP BY f.title
        ORDER BY rentals DESC
        LIMIT 10;
    """)
    cur.execute("SELECT title, rentals FROM top_10_films;")
    columns = [desc[0] for desc in cur.description]
    return columns, cur.fetchall()


def run_q15(cur):
    """Q15 – Placeholder: not yet provided."""
    raise NotImplementedError("Q15 has not been added yet.")

# ---------------------------------------------------------------------------
# Query registry – drives the main loop
# ---------------------------------------------------------------------------

QUERIES: OrderedDict[str, tuple[str, callable]] = OrderedDict([
    ("Q1",  ("First Look at the Catalog",           run_q1)),
    ("Q2",  ("The A-List Just Right",               run_q2)),
    ("Q3",  ("Rating Breakdown",                     run_q3)),
    ("Q4",  ("The Crowded Shelves",                  run_q4)),
    ("Q5",  ("What Genre Is That Film",              run_q5)),
    ("Q6",  ("Clean Up the Customer List",           run_q6)),
    ("Q7",  ("One Directory",                        run_q7)),
    ("Q8",  ("Length of Film",                       run_q8)),
    ("Q9",  ("The Big Spenders",                     run_q9)),
    ("Q10", ("Pricier Than Average",                 run_q10)),
    ("Q11", ("Top Films in Each Genre",              run_q11)),
    ("Q12", ("A Reusable Film Catalog (VIEW)",       run_q12)),
    ("Q13", ("Cached Revenue by Category (MAT VIEW)", run_q13)),
    ("Q14", ("Stage the Top 10 (TEMP TABLE)",        run_q14)),
    ("Q15", ("(placeholder – not yet added)",        run_q15)),
])

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    load_dotenv()
    _validate_env()

    wb = Workbook()
    wb.remove(wb.active)  # remove the default blank sheet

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

        total = len(QUERIES)
        for idx, (qnum, (desc, func)) in enumerate(QUERIES.items(), 1):
            label = f"{qnum}: {desc}"
            print(f"[{idx}/{total}] Running {label} ... ", end="", flush=True)

            try:
                columns, rows = func(cur)
                conn.commit()
                _write_sheet(wb, qnum, columns, rows)
                print(f"OK ({len(rows)} rows)")
                succeeded += 1
            except NotImplementedError as exc:
                # Placeholder queries – skip gracefully
                print(f"SKIP ({exc})")
                # create a note sheet so the slot isn't empty
                ws = wb.create_sheet(title=qnum)
                ws.cell(row=1, column=1, value=f"Skipped: {exc}")
                failed += 1
                failures.append(f"{label} – {exc}")
            except Exception as exc:
                conn.rollback()
                print(f"FAILED ({exc})")
                failed += 1
                failures.append(f"{label} – {exc}")
                ws = wb.create_sheet(title=qnum)
                ws.cell(row=1, column=1, value=f"ERROR: {exc}")

        cur.close()

    except psycopg2.OperationalError as exc:
        print(f"\nERROR – could not connect to the database: {exc}")
        sys.exit(1)
    finally:
        if conn is not None:
            conn.close()

    # Write workbook
    wb.save(OUTPUT_FILE)

    # Final summary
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

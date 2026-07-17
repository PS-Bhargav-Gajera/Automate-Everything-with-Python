# Automate Everything with Python — dvdrental SQL Reporter

A CLI tool that runs 15 SQL exercises against the PostgreSQL **dvdrental** sample database and exports every result set to its own sheet in a single Excel workbook.

## Quick Start

```bash
# 1. Clone the repo
git clone https://github.com/PS-Bhargav-Gajera/Automate-Everything-with-Python.git
cd Automate-Everything-with-Python

# 2. Create a virtual environment (recommended)
python -m venv venv
venv\Scripts\activate          # Windows
# source venv/bin/activate     # macOS / Linux

# 3. Install dependencies
pip install -r requirements.txt

# 4. Configure your database credentials
copy .env.example .env         # Windows
# cp .env.example .env         # macOS / Linux
# Edit .env with your PostgreSQL host, port, database, user, and password

# 5. Run
python export_dvdrental_report.py
```

## Prerequisites

- **Python 3.9+**
- **PostgreSQL** with the `dvdrental` sample database loaded

## Project Structure

```
.
├── export_dvdrental_report.py   # Main script
├── requirements.txt             # Pinned dependencies
├── .env.example                 # Template for DB credentials
├── .gitignore                   # Keeps secrets out of git
├── qurey/                       # SQL exercise files (Q1–Q15)
└── README.md
```

## What It Does

| #  | Exercise                         | Technique Used                         |
|----|----------------------------------|----------------------------------------|
| Q1 | First Look at the Catalog        | Basic SELECT / ORDER BY / LIMIT        |
| Q2 | The A-List Just Right            | WHERE with LIKE and BETWEEN            |
| Q3 | Rating Breakdown                 | GROUP BY with COUNT                    |
| Q4 | The Crowded Shelves              | Subquery in SELECT / HAVING            |
| Q5 | What Genre Is That Film          | Multi-table INNER JOIN                 |
| Q6 | Clean Up the Customer List       | CONCAT / SUBSTRING / POSITION          |
| Q7 | One Directory                    | UNION ALL                              |
| Q8 | Length of Film                   | CASE expression                        |
| Q9 | The Big Spenders                 | CTE + correlated subquery              |
| Q10| Pricier Than Average             | Subquery in WHERE                      |
| Q11| Top Films in Each Genre          | RANK() window function                 |
| Q12| A Reusable Film Catalog          | CREATE VIEW                            |
| Q13| Cached Revenue by Category       | CREATE MATERIALIZED VIEW               |
| Q14| Stage the Top 10                 | CREATE TEMP TABLE                      |
| Q15| *(pending)*                      | —                                      |

## Output

- **File:** `sql_exercise_outputs.xlsx` (generated in the working directory)
- **Sheets:** Q1 through Q15 — each with bold headers and auto-fitted column widths

## Configuration

All database credentials are read from a `.env` file (never hardcoded):

| Variable   | Example          |
|------------|------------------|
| `DB_HOST`  | `localhost`      |
| `DB_PORT`  | `5432`           |
| `DB_NAME`  | `dvdrental`      |
| `DB_USER`  | `postgres`       |
| `DB_PASSWORD` | `your_password` |

## Error Handling

- If a query fails, the script rolls back that query, prints the error, and continues with the next one.
- A summary of all failures is printed at the end.
- The `.env` is validated at startup — missing variables exit immediately with a clear message.

## License

MIT

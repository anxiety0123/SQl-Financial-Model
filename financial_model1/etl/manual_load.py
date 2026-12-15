"""
etl/manual_load.py
------------------
Load the 3 financial statements manually from a JSON file.
Use this if you don't have FactSet access.

Usage:
    python etl/manual_load.py --file inputs/manual_data.json

See inputs/manual_data.json for the expected format.
"""

import argparse
import json
from pathlib import Path
from typing import Optional

from db.init_db import get_conn


def load_manual(data_path: Path, db_path: Optional[Path] = None):
    """Load 3 statements from a JSON file into the database."""
    conn = get_conn(db_path or Path("db/financial_model.db"))

    with open(data_path) as f:
        data = json.load(f)

    ticker  = data["ticker"]
    name    = data.get("name", ticker)
    periods = data.get("periods", [])

    # Upsert company
    conn.execute("""
        INSERT INTO companies (ticker, name, sector, currency, units)
        VALUES (?, ?, ?, ?, ?)
        ON CONFLICT(ticker) DO UPDATE SET name=excluded.name
    """, (ticker, name, data.get("sector"), data.get("currency", "USD"), data.get("units", "millions")))
    conn.commit()

    company_id = conn.execute("SELECT id FROM companies WHERE ticker=?", (ticker,)).fetchone()["id"]

    for period in periods:
        label       = period["label"]
        period_type = period.get("period_type", "annual")
        start_date  = period.get("start_date", "2000-01-01")
        end_date    = period.get("end_date", "2000-12-31")

        # Upsert period
        conn.execute("""
            INSERT INTO periods (company_id, label, period_type, start_date, end_date, is_actual)
            VALUES (?, ?, ?, ?, ?, 1)
            ON CONFLICT(company_id, label) DO UPDATE SET
                start_date=excluded.start_date, end_date=excluded.end_date
        """, (company_id, label, period_type, start_date, end_date))
        conn.commit()

        period_id = conn.execute(
            "SELECT id FROM periods WHERE company_id=? AND label=?", (company_id, label)
        ).fetchone()["id"]

        # Income statement
        if "income_statement" in period:
            inc = period["income_statement"]
            # Auto-compute derived margins
            rev = inc.get("revenue") or 0
            if rev:
                if inc.get("gross_profit") and not inc.get("gross_margin_pct"):
                    inc["gross_margin_pct"]  = round(inc["gross_profit"] / rev * 100, 2)
                if inc.get("ebitda") and not inc.get("ebitda_margin_pct"):
                    inc["ebitda_margin_pct"] = round(inc["ebitda"] / rev * 100, 2)
                if inc.get("ebit") and not inc.get("ebit_margin_pct"):
                    inc["ebit_margin_pct"]   = round(inc["ebit"] / rev * 100, 2)
                if inc.get("net_income") and not inc.get("net_margin_pct"):
                    inc["net_margin_pct"]    = round(inc["net_income"] / rev * 100, 2)

            _upsert_table(conn, "income_statement", company_id, period_id, inc)

        # Balance sheet
        if "balance_sheet" in period:
            _upsert_table(conn, "balance_sheet", company_id, period_id, period["balance_sheet"])

        # Cash flow
        if "cash_flow" in period:
            cf = period["cash_flow"]
            cfo   = cf.get("cfo") or 0
            capex = cf.get("capex") or 0
            if not cf.get("free_cash_flow"):
                cf["free_cash_flow"] = round(cfo + capex, 2)
            _upsert_table(conn, "cash_flow", company_id, period_id, cf)

        print(f"  [OK] Loaded {label}")

    conn.commit()
    conn.close()
    print(f"\n[OK] Loaded {len(periods)} periods for {ticker}")


def _upsert_table(conn, table: str, company_id: int, period_id: int, data: dict):
    """Generic upsert for income_statement, balance_sheet, cash_flow."""
    fields = list(data.keys())
    values = [data[f] for f in fields]
    cols   = ", ".join(fields)
    placeholders = ", ".join(["?"] * len(fields))
    updates = ", ".join([f"{f}=excluded.{f}" for f in fields])

    conn.execute(f"""
        INSERT INTO {table} (company_id, period_id, {cols})
        VALUES (?, ?, {placeholders})
        ON CONFLICT(company_id, period_id) DO UPDATE SET {updates}
    """, [company_id, period_id] + values)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--file", required=True, help="Path to manual data JSON file")
    args = parser.parse_args()
    load_manual(Path(args.file))

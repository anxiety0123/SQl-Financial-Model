"""
etl/factset_excel.py
--------------------
Imports FactSet Excel exports (3 separate files) directly into the SQL database.

FactSet export format:
  - Row 1:  Company name + ticker
  - Row 8:  Period headers (e.g. "AUG '25", "AUG '24", ...)
  - Row 9:  LTM label (if present)
  - Row 11+: Line items with label in col A, values in subsequent cols

Usage:
    python etl/factset_excel.py \
        --ticker MU \
        --income  inputs/income.xlsx \
        --balance inputs/balance.xlsx \
        --cashflow inputs/cashflow.xlsx
"""

import argparse
import re
from pathlib import Path
from typing import Optional

from openpyxl import load_workbook

from db.init_db import get_conn


# =============================================================================
# FactSet label → our DB column mappings
# =============================================================================

INCOME_MAP = {
    "Sales":                                    "revenue",
    "Cost of Goods Sold (COGS) incl. D&A":     "cost_of_revenue",
    "COGS excluding D&A":                       "cost_of_revenue",
    "Gross Income":                             "gross_profit",
    "SG&A Expense":                             "sga",
    "Research & Development":                   "rd",
    "Depreciation & Amortization Expense":      "da",
    "Depreciation":                             "da",
    "EBIT":                                     "ebit",
    "Earnings Before Interest & Taxes (EBIT)":  "ebit",
    "EBITDA":                                   "ebitda",
    "Interest Expense":                         "interest_expense",
    "EBT Excl. Unusual Items":                  "pretax_income",
    "Earnings Before Tax (EBT)":                "pretax_income",
    "Income Tax":                               "tax_expense",
    "Net Income":                               "net_income",
    "Net Income Available to Common":           "net_income",
    "EPS (Diluted)":                            "eps_diluted",
    "EPS (Basic)":                              "eps_basic",
    "Diluted Shares Outstanding":               "shares_diluted",
    "Basic Shares Outstanding":                 "shares_basic",
}

BALANCE_MAP = {
    "Cash & Short-Term Investments":            "cash",
    "Cash Only":                                "cash",
    "Accounts Receivables, Net":               "accounts_receivable",
    "Short-Term Receivables":                   "accounts_receivable",
    "Inventories":                              "inventory",
    "Total Current Assets":                     "total_current_assets",
    "Net Property, Plant & Equipment":          "ppe_net",
    "Property, Plant & Equipment - Net":        "ppe_net",
    "Goodwill":                                 "goodwill",
    "Other Intangibles":                        "intangibles",
    "Total Assets":                             "total_assets",
    "Accounts Payable":                         "accounts_payable",
    "Short-Term Borrowings":                    "short_term_debt",
    "Total Current Liabilities":               "total_current_liab",
    "Long-Term Debt":                           "long_term_debt",
    "Total Liabilities":                        "total_liabilities",
    "Common Equity":                            "total_equity",
    "Total Equity":                             "total_equity",
    "Retained Earnings":                        "retained_earnings",
}

CASHFLOW_MAP = {
    "Net Income / Starting Line":               "net_income",
    "Depreciation, Depletion & Amortization":  "da_addback",
    "Other Funds":                              "other_operating",
    "Changes in Working Capital":               "changes_in_nwc",
    "Net Operating Cash Flow":                  "cfo",
    "Cash from Operations":                     "cfo",
    "Capital Expenditures":                     "capex",
    "Purchases of Investments":                 "other_investing",
    "Net Investing Cash Flow":                  "cfi",
    "Cash from Investing":                      "cfi",
    "Cash Dividends Paid":                      "dividends",
    "Common Dividends":                         "dividends",
    "Repurchase of Common Stock":               "buybacks",
    "Net Financing Cash Flow":                  "cff",
    "Cash from Financing":                      "cff",
    "Net Change in Cash":                       "net_change_in_cash",
    "Free Cash Flow":                           "free_cash_flow",
}


# =============================================================================
# Main import function
# =============================================================================

def import_factset_excel(
    ticker: str,
    income_path: Path,
    balance_path: Path,
    cashflow_path: Path,
    years: int = 5,
    period_type: str = "auto",  # "auto", "annual", or "quarterly"
    db_path: Optional[Path] = None,
):
    """
    Parse 3 FactSet Excel files and load into the SQL database.
    Only imports the most recent N years (default 5).
    """
    db_path = db_path or Path("db/financial_model.db")
    conn = get_conn(db_path)

    # Get company name from the Excel file header
    company_name = _get_company_name(income_path)
    print(f"\n[FactSet] Importing {company_name} ({ticker})")

    # Upsert company
    conn.execute("""
        INSERT INTO companies (ticker, name)
        VALUES (?, ?)
        ON CONFLICT(ticker) DO UPDATE SET name=excluded.name
    """, (ticker, company_name))
    conn.commit()
    company_id = conn.execute(
        "SELECT id FROM companies WHERE ticker=?", (ticker,)
    ).fetchone()["id"]

    # Parse each file
    print(f"  Parsing income statement...")
    income_data = _parse_factset_file(income_path, INCOME_MAP, years)

    print(f"  Parsing balance sheet...")
    balance_data = _parse_factset_file(balance_path, BALANCE_MAP, years)

    print(f"  Parsing cash flow statement...")
    cashflow_data = _parse_factset_file(cashflow_path, CASHFLOW_MAP, years)

    # Load into DB — use income statement periods as the master period list
    all_periods = set(income_data.keys()) | set(balance_data.keys()) | set(cashflow_data.keys())

    for period_label in sorted(all_periods, reverse=True):
        result = _parse_period_dates(period_label)
        start_date, end_date, auto_period_type = result

        # Skip LTM for now (future enhancement)
        if "LTM" in period_label.upper():
            continue

        # Use explicit period_type arg if provided, otherwise auto-detect
        detected_type = period_type if period_type != "auto" else auto_period_type
        period_id = _upsert_period(conn, company_id, period_label, detected_type, start_date, end_date)

        if period_label in income_data:
            row = income_data[period_label]
            _compute_income_margins(row)
            _upsert_statement(conn, "income_statement", company_id, period_id, row)

        if period_label in balance_data:
            _upsert_statement(conn, "balance_sheet", company_id, period_id, balance_data[period_label])

        if period_label in cashflow_data:
            row = cashflow_data[period_label]
            _compute_fcf(row)
            _upsert_statement(conn, "cash_flow", company_id, period_id, row)

        print(f"  [OK] {period_label}")

    conn.commit()
    conn.close()
    print(f"\n[OK] Imported {len(all_periods)} periods for {ticker}")


# =============================================================================
# Parser
# =============================================================================

def _parse_factset_file(path: Path, col_map: dict, years: int) -> dict:
    """
    Parse a FactSet Excel file into a dict: {period_label: {db_col: value}}
    """
    wb = load_workbook(path, read_only=True)
    ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    wb.close()

    # Find the header row (contains year labels like "AUG '25")
    header_row_idx = None
    for i, row in enumerate(rows):
        if row[0] is None and any(
            isinstance(v, str) and re.match(r"[A-Z]{3} '\d{2}", str(v))
            for v in row if v
        ):
            header_row_idx = i
            break

    if header_row_idx is None:
        raise ValueError(f"Could not find period header row in {path}")

    header_row = rows[header_row_idx]

    # Build period columns: {col_index: period_label}
    # Skip LTM column, take most recent N annual periods
    period_cols = {}
    annual_count = 0
    for col_idx, val in enumerate(header_row):
        if val and isinstance(val, str) and re.match(r"[A-Z]{3} '\d{2}", val):
            if annual_count < years:
                period_cols[col_idx] = val
                annual_count += 1

    # Parse data rows
    data = {label: {} for label in period_cols.values()}

    for row in rows[header_row_idx + 1:]:
        row_label = row[0]
        if not row_label or not isinstance(row_label, str):
            continue

        row_label = row_label.strip()
        db_col = col_map.get(row_label)
        if not db_col:
            continue

        for col_idx, period_label in period_cols.items():
            val = row[col_idx] if col_idx < len(row) else None
            # Only set if not already set (first match wins — handles duplicate labels)
            if val is not None and isinstance(val, (int, float)):
                if db_col not in data[period_label]:
                    data[period_label][db_col] = float(val)

    return data


def _compute_income_margins(row: dict):
    """Add computed margin % fields."""
    rev = row.get("revenue") or 0
    if rev:
        if row.get("gross_profit"):
            row["gross_margin_pct"]  = round(row["gross_profit"] / rev * 100, 2)
        if row.get("ebitda"):
            row["ebitda_margin_pct"] = round(row["ebitda"] / rev * 100, 2)
        if row.get("ebit"):
            row["ebit_margin_pct"]   = round(row["ebit"] / rev * 100, 2)
        if row.get("net_income"):
            row["net_margin_pct"]    = round(row["net_income"] / rev * 100, 2)
    if row.get("pretax_income") and row.get("tax_expense"):
        row["tax_rate_pct"] = round(row["tax_expense"] / row["pretax_income"] * 100, 2)


def _compute_fcf(row: dict):
    """Compute free cash flow if not present."""
    if not row.get("free_cash_flow"):
        cfo   = row.get("cfo") or 0
        capex = row.get("capex") or 0
        if cfo:
            row["free_cash_flow"] = round(cfo + capex, 2)


# =============================================================================
# DB helpers
# =============================================================================

def _get_company_name(path: Path) -> str:
    wb = load_workbook(path, read_only=True)
    ws = wb.active
    name = None
    for row in ws.iter_rows(max_row=6, values_only=True):
        if row[0] and isinstance(row[0], str) and "Source:" not in row[0] and "$" not in row[0]:
            # The longer string is the company name (not the ticker line)
            val = row[0].strip()
            if len(val) > 5 and not val.startswith("MU "):
                name = val
                break
    wb.close()
    # Strip "(MU)" or similar ticker suffixes
    if name:
        name = re.sub(r"\s*\([A-Z]+\)\s*$", "", name).strip()
    return name or "Unknown"


def _parse_period_dates(label: str):
    """
    Convert FactSet period label like "MAR '26" to (start_date, end_date).
    Returns (start_date, end_date, period_type) where period_type is 'quarterly' or 'annual'.
    Quarterly = 3-month period. Annual = 12-month period.
    """
    import calendar

    match = re.match(r"([A-Z]{3}) '(\d{2})", label)
    if not match:
        return "2000-01-01", "2000-12-31", "annual"

    month_str, year_2digit = match.groups()
    year = int("20" + year_2digit) if int(year_2digit) < 50 else int("19" + year_2digit)

    months = {
        "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4,
        "MAY": 5, "JUN": 6, "JUL": 7, "AUG": 8,
        "SEP": 9, "OCT": 10, "NOV": 11, "DEC": 12
    }
    end_month = months.get(month_str, 12)

    # Start month is 3 months before end month for quarterly
    start_month = end_month - 2
    start_year = year
    if start_month <= 0:
        start_month += 12
        start_year -= 1

    last_day = calendar.monthrange(year, end_month)[1]
    start_date = f"{start_year}-{start_month:02d}-01"
    end_date   = f"{year}-{end_month:02d}-{last_day}"

    # Detect if quarterly (3-month window) or annual (12-month window)
    # We always treat FactSet monthly-labeled periods as quarterly
    # unless the user explicitly passes period_type="annual"
    period_type = "quarterly"

    return start_date, end_date, period_type


def _upsert_period(conn, company_id, label, period_type, start_date, end_date) -> int:
    conn.execute("""
        INSERT INTO periods (company_id, label, period_type, start_date, end_date, is_actual)
        VALUES (?, ?, ?, ?, ?, 1)
        ON CONFLICT(company_id, label) DO UPDATE SET
            start_date=excluded.start_date, end_date=excluded.end_date
    """, (company_id, label, period_type, start_date, end_date))
    return conn.execute(
        "SELECT id FROM periods WHERE company_id=? AND label=?", (company_id, label)
    ).fetchone()["id"]


def _upsert_statement(conn, table: str, company_id: int, period_id: int, data: dict):
    if not data:
        return
    fields       = list(data.keys())
    values       = [data[f] for f in fields]
    cols         = ", ".join(fields)
    placeholders = ", ".join(["?"] * len(fields))
    updates      = ", ".join([f"{f}=excluded.{f}" for f in fields])
    conn.execute(f"""
        INSERT INTO {table} (company_id, period_id, {cols})
        VALUES (?, ?, {placeholders})
        ON CONFLICT(company_id, period_id) DO UPDATE SET {updates}
    """, [company_id, period_id] + values)


# =============================================================================
# CLI
# =============================================================================

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Import FactSet Excel exports into SQL DB")
    parser.add_argument("--ticker",   required=True, help="Company ticker (e.g. MU)")
    parser.add_argument("--income",   required=True, help="Path to income statement Excel file")
    parser.add_argument("--balance",  required=True, help="Path to balance sheet Excel file")
    parser.add_argument("--cashflow", required=True, help="Path to cash flow Excel file")
    parser.add_argument("--years",    type=int, default=5, help="Number of years to import (default 5)")
    args = parser.parse_args()

    import_factset_excel(
        ticker=args.ticker,
        income_path=Path(args.income),
        balance_path=Path(args.balance),
        cashflow_path=Path(args.cashflow),
        years=args.years,
    )

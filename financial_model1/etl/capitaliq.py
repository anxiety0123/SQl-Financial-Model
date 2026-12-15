"""
etl/capitaliq.py
----------------
Imports Capital IQ Excel exports into the SQL database.
Supports two files per company:
  - inputs/TICKER/financials_annual.xls     (annual periods)
  - inputs/TICKER/financials_quarterly.xls  (quarterly periods)

Or a single file:
  - inputs/TICKER/financials.xls            (auto-detected frequency)

Usage:
    python main.py capitaliq --ticker COST
"""

import re
import calendar
from pathlib import Path
from typing import Optional

from db.init_db import get_conn


# =============================================================================
# Capital IQ label mappings
# =============================================================================

INCOME_MAP = {
    # Revenue
    "Revenue":                          "revenue",
    "Total Revenue":                    "revenue",
    "Net Revenue":                      "revenue",
    "Total Net Revenue":                "revenue",
    # Cost
    "Cost Of Goods Sold":               "cost_of_revenue",
    "Cost of Revenue":                  "cost_of_revenue",
    "Cost Of Revenue":                  "cost_of_revenue",
    # Gross profit
    "Gross Profit":                     "gross_profit",
    # Opex
    "Selling General & Admin Exp.":     "sga",
    "SG&A Expense":                     "sga",
    "Selling, General & Admin.":        "sga",
    "R & D Exp.":                       "rd",
    "Research & Development":           "rd",
    # D&A — often blank in income statement, derived from CF instead
    "Depreciation & Amort.":            "da",
    "Depreciation & Amortization":      "da",
    "Depreciation & Amort., Total":     "da",
    # Profitability
    "EBITDA":                           "ebitda",
    "EBIT":                             "ebit",
    "Operating Income":                 "ebit",
    # Interest
    "Net Interest Exp.":                "interest_expense",
    "Interest Expense":                 "interest_expense",
    "Net Interest Income":              "interest_expense",
    "Interest and Invest. Income":      "other_income",
    # Tax & net income
    "EBT Excl. Unusual Items":          "pretax_income",
    "Earnings Before Tax":              "pretax_income",
    "Pretax Income":                    "pretax_income",
    "Income Tax Expense":               "tax_expense",
    "Provision for Income Taxes":       "tax_expense",
    "Net Income":                       "net_income",
    "Net Income Available to Common":   "net_income",
    "Net Income Common":                "net_income",
    # Per share
    "Diluted EPS":                      "eps_diluted",
    "EPS (Diluted)":                    "eps_diluted",
    "Basic EPS":                        "eps_basic",
    "Diluted Weighted Avg. Shares":     "shares_diluted",
    "Basic Weighted Avg. Shares":       "shares_basic",
    "Diluted Shares Outstanding":       "shares_diluted",
}

BALANCE_MAP = {
    # Cash
    "Cash And Equivalents":             "cash",
    "Total Cash & ST Investments":      "cash",
    "Cash & Short-Term Investments":    "cash",
    # Receivables
    "Accounts Receivable":              "accounts_receivable",
    "Total Receivables":                "accounts_receivable",
    # Other current
    "Inventory":                        "inventory",
    "Other Current Assets":             "other_current_assets",
    "Total Current Assets":             "total_current_assets",
    # PP&E
    "Net Property, Plant & Equipment":  "ppe_net",
    "Property Plant And Equipment Net": "ppe_net",
    # Intangibles
    "Goodwill":                         "goodwill",
    "Other Intangibles":                "intangibles",
    # Total assets
    "Total Assets":                     "total_assets",
    # Current liabilities
    "Accounts Payable":                 "accounts_payable",
    "Accrued Exp.":                     "other_current_liab",
    "Short-term Borrowings":            "short_term_debt",
    "Curr. Port. of LT Debt":          "short_term_debt",
    "Curr. Port. of Leases":           "other_current_liab",
    "Unearned Revenue, Current":        "deferred_revenue",
    "Other Current Liabilities":        "other_current_liab",
    "Total Current Liabilities":        "total_current_liab",
    # Long-term debt
    "Long-Term Debt":                   "long_term_debt",
    "Long-Term Leases":                 "other_noncurrent_liab",
    "Other Non-Current Liabilities":    "other_noncurrent_liab",
    "Total Liabilities":                "total_liabilities",
    # Equity
    "Common Stock":                     "common_stock",
    "Additional Paid In Capital":       "common_stock",
    "Retained Earnings":                "retained_earnings",
    "Total Common Equity":              "total_equity",
    "Total Equity":                     "total_equity",
}

CASHFLOW_MAP = {
    "Net Income":                               "net_income",
    # D&A addback — PRIMARY source for D&A values
    "Depreciation & Amort.":                    "da_addback",
    "Depreciation & Amortization":              "da_addback",
    "Depreciation & Amort., Total":             "da_addback",
    "Depreciation":                             "da_addback",
    "D&A":                                      "da_addback",
    # Other operating
    "Stock-Based Compensation":                 "stock_comp",
    "Change in Acc. Receivable":                "changes_in_nwc",
    "Changes in Working Capital":               "changes_in_nwc",
    # Cash totals
    "Cash from Ops.":                           "cfo",
    "Net Operating Cash Flow":                  "cfo",
    "Cash from Operations":                     "cfo",
    "Capital Expenditures":                     "capex",
    "Capital Expenditure":                      "capex",
    "Cash from Investing":                      "cfi",
    "Net Investing Cash Flow":                  "cfi",
    "Cash from Financing":                      "cff",
    "Net Financing Cash Flow":                  "cff",
    "Net Change in Cash":                       "net_change_in_cash",
    "Free Cash Flow":                           "free_cash_flow",
    "Levered Free Cash Flow":                   "free_cash_flow",
}


# =============================================================================
# Main importer
# =============================================================================

def import_capitaliq(
    ticker: str,
    file_path: Optional[Path] = None,
    annual_path: Optional[Path] = None,
    quarterly_path: Optional[Path] = None,
    years: int = 8,
    db_path: Optional[Path] = None,
):
    """
    Import Capital IQ data. Supports:
    - Single file (auto-detect frequency)
    - Two files (annual + quarterly)
    """
    db_path = db_path or Path("db/financial_model.db")
    conn    = get_conn(db_path)

    # Determine which files to load
    files_to_load = []
    if annual_path and annual_path.exists():
        files_to_load.append((annual_path, "annual"))
    if quarterly_path and quarterly_path.exists():
        files_to_load.append((quarterly_path, "quarterly"))
    if file_path and file_path.exists() and not files_to_load:
        files_to_load.append((file_path, "auto"))

    if not files_to_load:
        raise FileNotFoundError(f"No Capital IQ files found for {ticker}")

    # Get company info from first file
    first_wb     = _open_workbook(files_to_load[0][0])
    company_name = _get_company_name(first_wb)
    units        = _detect_units(first_wb)
    currency     = _detect_currency(first_wb)

    print(f"\n[CapIQ] Importing {company_name} ({ticker})")
    print(f"        Units: {units} | Currency: {currency}")
    print(f"        Files: {[str(f[0].name) for f in files_to_load]}")

    # Upsert company
    conn.execute("""
        INSERT INTO companies (ticker, name, currency, units)
        VALUES (?, ?, ?, ?)
        ON CONFLICT(ticker) DO UPDATE SET
            name=excluded.name, currency=excluded.currency, units=excluded.units
    """, (ticker, company_name, currency, units))
    conn.commit()
    company_id = conn.execute(
        "SELECT id FROM companies WHERE ticker=?", (ticker,)
    ).fetchone()["id"]

    # Process each file
    for fpath, freq_hint in files_to_load:
        print(f"\n  Loading {fpath.name} ({freq_hint})...")
        wb          = _open_workbook(fpath)
        sheet_names = _get_sheet_names(wb)

        income_data   = {}
        balance_data  = {}
        cashflow_data = {}

        if "Income Statement" in sheet_names:
            income_data = _parse_sheet(wb, "Income Statement", INCOME_MAP, years)
            # Extract period labels from income statement to share with other tabs
            shared_periods = list(income_data.keys())[-years:]
        else:
            shared_periods = []

        if "Balance Sheet" in sheet_names:
            balance_data = _parse_sheet(wb, "Balance Sheet", BALANCE_MAP, years,
                                        period_headers=shared_periods)
        if "Cash Flow" in sheet_names:
            cashflow_data = _parse_sheet(wb, "Cash Flow", CASHFLOW_MAP, years,
                                         period_headers=shared_periods)

        all_periods = set(income_data.keys()) | set(balance_data.keys()) | set(cashflow_data.keys())

        for period_label in sorted(all_periods):
            if "LTM" in period_label.upper():
                continue
            last_line = period_label.split("\n")[-1].strip()
            if last_line.endswith("E") or "†" in last_line:
                continue
            # Allow both "12 months\nAug-31-2025" and "Aug-31-2025" style labels
            has_months = "months" in period_label.lower()
            is_date_only = bool(re.search(r'[A-Za-z]{3}-\d{2}-\d{4}', period_label) and not has_months)
            if not has_months and not is_date_only and freq_hint == "auto":
                continue

            # For date-only labels (from balance sheet), find matching full label
            if is_date_only:
                date_str = period_label.strip()
                # Find matching period already in DB by end_date
                start_date, end_date, period_type = _parse_period_label(
                    f"12 months\n{date_str}"
                )
                # Try to find existing period with this end date
                existing = conn.execute(
                    "SELECT id FROM periods WHERE company_id=? AND end_date=?",
                    (company_id, end_date)
                ).fetchone()
                if existing:
                    period_id = existing["id"]
                    # Just upsert the balance sheet data to existing period
                    if period_label in balance_data:
                        _upsert_statement(conn, "balance_sheet", company_id, period_id, balance_data[period_label])
                    continue

            start_date, end_date, auto_period_type = _parse_period_label(period_label)

            # Determine period type
            if freq_hint == "annual":
                period_type = "annual"
            elif freq_hint == "quarterly":
                period_type = "quarterly"
            else:
                period_type = auto_period_type

            period_id = _upsert_period(conn, company_id, period_label, period_type, start_date, end_date)

            if period_label in income_data:
                row = income_data[period_label]
                # Fill D&A from cash flow if missing in income statement
                if period_label in cashflow_data:
                    cf_da = cashflow_data[period_label].get("da_addback")
                    if cf_da and not row.get("da"):
                        row["da"] = abs(cf_da)
                _compute_income_metrics(row)
                _upsert_statement(conn, "income_statement", company_id, period_id, row)

            if period_label in balance_data:
                _upsert_statement(conn, "balance_sheet", company_id, period_id, balance_data[period_label])

            if period_label in cashflow_data:
                cf_row = cashflow_data[period_label]
                # Also store da_addback as da in cash_flow table
                _compute_fcf(cf_row)
                _upsert_statement(conn, "cash_flow", company_id, period_id, cf_row)

            print(f"  [OK] {period_label.strip()[:60]} ({period_type})")

    conn.commit()
    conn.close()
    print(f"\n[OK] Import complete for {ticker}")


# =============================================================================
# Parser
# =============================================================================

def _parse_sheet(wb, sheet_name: str, col_map: dict, max_periods: int, 
                 period_headers: list = None) -> dict:
    """Parse a Capital IQ sheet. period_headers can be passed in from another sheet."""
    ws   = _get_sheet(wb, sheet_name)
    rows = _get_rows(ws)
    data = {}

    # Try to find header row with period labels
    header_row_idx, header_row = _find_header_row(rows)

    # If no header found, use passed-in period headers (e.g. from Income Statement)
    if header_row_idx is None and period_headers:
        # Find first data row (has label in col A and numbers in other cols)
        period_cols = {i+1: label for i, label in enumerate(period_headers)}
        for label in period_cols.values():
            data[label] = {}
        data_start = _find_data_start(rows)
    elif header_row_idx is not None:
        # Build period columns — handles both text labels and numeric date serials
        period_cols = {}
        for col_idx, val in enumerate(header_row):
            if not val:
                continue
        if isinstance(val, str) and _is_period_label(val) and "months" in val.lower():
            # Standard text label e.g. "12 months\nAug-31-2025"
            period_cols[col_idx] = val.strip()
        elif isinstance(val, float) and 40000 < val < 50000:
            # Excel serial date — convert to label matching income statement
            date_str = _excel_date_to_label(val)
            if date_str:
                # Find matching income statement label if available
                period_cols[col_idx] = date_str
        period_col_items = list(period_cols.items())[-max_periods:]
        period_cols      = dict(period_col_items)
        for label in period_cols.values():
            data[label] = {}
        data_start = header_row_idx + 1
    else:
        return {}

    # Parse data rows
    for row in rows[data_start:]:
        if not row:
            continue
        label = row[0]
        if not label or not isinstance(label, str):
            continue
        label  = label.strip()
        db_col = col_map.get(label)
        if not db_col:
            continue

        for col_idx, period_label in period_cols.items():
            if col_idx < len(row):
                val = row[col_idx]
                if val is not None and val != '-' and val != '' and isinstance(val, (int, float)):
                    if db_col not in data[period_label]:
                        data[period_label][db_col] = float(val)

    return data


def _find_data_start(rows: list) -> int:
    """Find first row that has a label in col A and numbers in other cols."""
    for i, row in enumerate(rows):
        if not row or not row[0]:
            continue
        if isinstance(row[0], str) and len(row) > 1:
            has_numbers = any(isinstance(v, (int, float)) for v in row[1:5] if v)
            if has_numbers:
                return i
    return 0


# =============================================================================
# Computed fields
# =============================================================================

def _compute_income_metrics(row: dict):
    rev = row.get("revenue") or 0

    # Derive gross profit if missing
    if not row.get("gross_profit") and row.get("revenue") and row.get("cost_of_revenue"):
        row["gross_profit"] = round(row["revenue"] - row["cost_of_revenue"], 2)

    # Derive EBITDA if missing
    if not row.get("ebitda") and row.get("ebit") and row.get("da"):
        row["ebitda"] = round(row["ebit"] + row["da"], 2)

    # Derive EBIT if missing
    if not row.get("ebit") and row.get("ebitda") and row.get("da"):
        row["ebit"] = round(row["ebitda"] - row["da"], 2)

    # Derive pretax income if missing
    if not row.get("pretax_income") and row.get("ebit") and row.get("interest_expense"):
        row["pretax_income"] = round(row["ebit"] - abs(row["interest_expense"]), 2)

    # Derive net income if missing
    if not row.get("net_income") and row.get("pretax_income") and row.get("tax_expense"):
        row["net_income"] = round(row["pretax_income"] - abs(row["tax_expense"]), 2)

    if rev:
        if row.get("gross_profit") and not row.get("gross_margin_pct"):
            row["gross_margin_pct"]  = round(row["gross_profit"] / rev * 100, 2)
        if row.get("ebitda") and not row.get("ebitda_margin_pct"):
            row["ebitda_margin_pct"] = round(row["ebitda"] / rev * 100, 2)
        if row.get("ebit") and not row.get("ebit_margin_pct"):
            row["ebit_margin_pct"]   = round(row["ebit"] / rev * 100, 2)
        if row.get("net_income") and not row.get("net_margin_pct"):
            row["net_margin_pct"]    = round(row["net_income"] / rev * 100, 2)

    if row.get("pretax_income") and row.get("tax_expense"):
        pretax = row["pretax_income"]
        if pretax and abs(pretax) > 0:
            row["tax_rate_pct"] = round(abs(row["tax_expense"]) / abs(pretax) * 100, 2)

    # Scale shares if needed (millions vs billions)
    if row.get("shares_diluted") and row.get("revenue"):
        if row["shares_diluted"] > 1000 and row["revenue"] < 1000:
            row["shares_diluted"] = round(row["shares_diluted"] / 1000, 4)
        if row.get("shares_basic") and row["shares_basic"] > 1000 and row["revenue"] < 1000:
            row["shares_basic"] = round(row["shares_basic"] / 1000, 4)


def _compute_fcf(row: dict):
    if not row.get("free_cash_flow"):
        cfo   = row.get("cfo") or 0
        capex = row.get("capex") or 0
        if cfo:
            row["free_cash_flow"] = round(cfo + capex, 2)


# =============================================================================
# Period label parser
# =============================================================================

def _parse_period_label(label: str):
    label = label.strip()

    if "3 months" in label or "3-month" in label.lower():
        period_type = "quarterly"
        months_span = 3
    elif "6 months" in label:
        period_type = "quarterly"
        months_span = 6
    elif "9 months" in label:
        period_type = "quarterly"
        months_span = 9
    else:
        period_type = "annual"
        months_span = 12

    date_match = re.search(r'([A-Za-z]{3})-(\d{2})-(\d{4})', label)
    if date_match:
        month_str, day, year = date_match.groups()
        months = {
            "Jan":1,"Feb":2,"Mar":3,"Apr":4,"May":5,"Jun":6,
            "Jul":7,"Aug":8,"Sep":9,"Oct":10,"Nov":11,"Dec":12
        }
        end_month = months.get(month_str, 12)
        end_year  = int(year)
        end_day   = calendar.monthrange(end_year, end_month)[1]
        end_date  = f"{end_year}-{end_month:02d}-{end_day}"

        start_month = end_month - months_span + 1
        start_year  = end_year
        while start_month <= 0:
            start_month += 12
            start_year  -= 1
        start_date = f"{start_year}-{start_month:02d}-01"

        return start_date, end_date, period_type

    return "2000-01-01", "2000-12-31", period_type


def _is_period_label(val: str) -> bool:
    return bool(
        re.search(r'\d{4}', val) and (
            re.search(r'[A-Za-z]{3}-\d{2}-\d{4}', val) or
            "months" in val.lower()
        )
    )

def _excel_date_to_label(serial, wb_type="xls"):
    """Convert Excel serial date number to a period label matching income statement format."""
    try:
        import xlrd
        t = xlrd.xldate_as_tuple(serial, 0)
        months = {1:"Jan",2:"Feb",3:"Mar",4:"Apr",5:"May",6:"Jun",
                  7:"Jul",8:"Aug",9:"Sep",10:"Oct",11:"Nov",12:"Dec"}
        return f"{months[t[1]]}-{t[2]:02d}-{t[0]}"
    except Exception:
        return None


# =============================================================================
# DB helpers
# =============================================================================

def _upsert_period(conn, company_id, label, period_type, start_date, end_date) -> int:
    conn.execute("""
        INSERT INTO periods (company_id, label, period_type, start_date, end_date, is_actual)
        VALUES (?, ?, ?, ?, ?, 1)
        ON CONFLICT(company_id, label) DO UPDATE SET
            start_date=excluded.start_date,
            end_date=excluded.end_date,
            period_type=excluded.period_type
    """, (company_id, label.strip(), period_type, start_date, end_date))
    return conn.execute(
        "SELECT id FROM periods WHERE company_id=? AND label=?",
        (company_id, label.strip())
    ).fetchone()["id"]


def _upsert_statement(conn, table, company_id, period_id, data):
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
# Workbook helpers
# =============================================================================

def _open_workbook(path: Path):
    suffix = path.suffix.lower()
    if suffix == ".xls":
        try:
            import xlrd
            return {"type": "xls", "wb": xlrd.open_workbook(str(path))}
        except ImportError:
            raise ImportError("Run: pip install xlrd")
    else:
        try:
            from openpyxl import load_workbook
            return {"type": "xlsx", "wb": load_workbook(str(path), read_only=True)}
        except ImportError:
            raise ImportError("Run: pip install openpyxl")


def _get_sheet_names(wb):
    if wb["type"] == "xls": return wb["wb"].sheet_names()
    return wb["wb"].sheetnames


def _get_sheet(wb, name):
    if wb["type"] == "xls": return {"type": "xls", "ws": wb["wb"].sheet_by_name(name)}
    return {"type": "xlsx", "ws": wb["wb"][name]}


def _get_rows(ws):
    if ws["type"] == "xls":
        return [ws["ws"].row_values(i) for i in range(ws["ws"].nrows)]
    return [list(row) for row in ws["ws"].iter_rows(values_only=True)]


def _get_company_name(wb):
    names = _get_sheet_names(wb)
    sheet = _get_sheet(wb, names[0])
    rows  = _get_rows(sheet)
    for row in rows[:8]:
        for cell in row:
            if cell and isinstance(cell, str) and ">" in cell:
                name = cell.split(">")[0].strip()
                name = re.sub(r'\(.*?\)', '', name).strip()
                if len(name) > 3:
                    return name
    return "Unknown"


def _detect_units(wb):
    names = _get_sheet_names(wb)
    sheet = _get_sheet(wb, names[0])
    rows  = _get_rows(sheet)
    for row in rows[:12]:
        for cell in row:
            if cell and isinstance(cell, str):
                cl = cell.lower()
                if "billions" in cl: return "billions"
                if "millions" in cl: return "millions"
    return "millions"


def _detect_currency(wb):
    names = _get_sheet_names(wb)
    sheet = _get_sheet(wb, names[1] if len(names) > 1 else names[0])
    rows  = _get_rows(sheet)
    for row in rows[:20]:
        if row and len(row) > 1:
            for cell in row[1:4]:
                if cell and isinstance(cell, str) and len(cell) == 3 and cell.isupper():
                    return cell
    return "USD"


def _find_header_row(rows):
    for i, row in enumerate(rows):
        if not row: continue
        # Check for text period labels (income statement / cash flow style)
        for cell in row[1:]:
            if cell and isinstance(cell, str) and _is_period_label(cell):
                return i, row
        # Check for numeric date headers (balance sheet style)
        numeric_count = sum(1 for v in row[1:] if isinstance(v, float) and 40000 < v < 50000)
        if numeric_count >= 2:
            return i, row
    return None, None

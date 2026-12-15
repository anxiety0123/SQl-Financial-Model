"""
etl/factset_pull.py
-------------------
Pulls the 3 financial statements from FactSet and loads them into the SQL database.

FactSet SDK docs: https://developer.factset.com/api-catalog/factset-fundamentals-api
Install:  pip install fds.sdk.FactSetFundamentals fds.sdk.utils

Authentication:
    Set environment variables:
        FACTSET_CLIENT_ID=your-client-id
        FACTSET_CLIENT_SECRET=your-client-secret

    Or place your factset.json credentials file at ~/.factset/factset.json
"""

import os
import json
from datetime import datetime, date
from pathlib import Path
from typing import Optional

from db.init_db import get_conn


# FactSet fiscal period codes
ANNUAL  = "ANN"
QUARTER = "QTR"

# How many years of history to pull
YEARS_OF_HISTORY = 5


def pull_and_load(
    ticker: str,
    period_type: str = "annual",   # 'annual' or 'quarterly'
    years: int = YEARS_OF_HISTORY,
    db_path: Optional[Path] = None,
) -> None:
    """
    Main entry point. Pulls 3 statements from FactSet and writes to DB.
    """
    print(f"\n[FactSet] Pulling {period_type} data for {ticker}...")

    client = _get_factset_client()
    conn = get_conn(db_path or Path("db/financial_model.db"))

    # Upsert company
    company_id = _upsert_company(conn, ticker, client)

    # Pull each statement
    income_data   = _pull_income_statement(client, ticker, period_type, years)
    balance_data  = _pull_balance_sheet(client, ticker, period_type, years)
    cashflow_data = _pull_cash_flow(client, ticker, period_type, years)

    # Load into DB
    for period_label, row in income_data.items():
        period_id = _upsert_period(conn, company_id, period_label, period_type, row["start_date"], row["end_date"])
        _upsert_income_statement(conn, company_id, period_id, row)

    for period_label, row in balance_data.items():
        period_id = _upsert_period(conn, company_id, period_label, period_type, row["start_date"], row["end_date"])
        _upsert_balance_sheet(conn, company_id, period_id, row)

    for period_label, row in cashflow_data.items():
        period_id = _upsert_period(conn, company_id, period_label, period_type, row["start_date"], row["end_date"])
        _upsert_cash_flow(conn, company_id, period_id, row)

    conn.commit()
    conn.close()
    print(f"[OK] Loaded {ticker} into database.")


# =============================================================================
# FactSet API calls
# =============================================================================

def _get_factset_client():
    """
    Returns an authenticated FactSet Fundamentals API client.
    Reads credentials from env vars or ~/.factset/factset.json
    """
    try:
        from fds.sdk.utils.authentication import ConfidentialClient
        import fds.sdk.FactSetFundamentals as fundamentals

        client_id     = os.environ.get("FACTSET_CLIENT_ID")
        client_secret = os.environ.get("FACTSET_CLIENT_SECRET")

        if client_id and client_secret:
            config = fundamentals.Configuration(
                fds_oauth_client=ConfidentialClient(
                    client_id=client_id,
                    client_secret=client_secret,
                )
            )
        else:
            # Try credentials file
            creds_path = Path.home() / ".factset" / "factset.json"
            if not creds_path.exists():
                raise EnvironmentError(
                    "FactSet credentials not found.\n"
                    "Set FACTSET_CLIENT_ID and FACTSET_CLIENT_SECRET env vars,\n"
                    f"or place credentials at {creds_path}"
                )
            config = fundamentals.Configuration(
                fds_oauth_client=ConfidentialClient(str(creds_path))
            )

        return fundamentals.ApiClient(config)

    except ImportError:
        raise ImportError(
            "FactSet SDK not installed.\n"
            "Run: pip install fds.sdk.FactSetFundamentals fds.sdk.utils"
        )


def _pull_income_statement(client, ticker: str, period_type: str, years: int) -> dict:
    """Pull income statement from FactSet Fundamentals API."""
    from fds.sdk.FactSetFundamentals.api import FinancialsApi
    from fds.sdk.FactSetFundamentals.models import FundamentalsRequest, Periodicity

    api = FinancialsApi(client)
    periodicity = Periodicity.ANNUAL if period_type == "annual" else Periodicity.QUARTERLY

    # FactSet item codes for income statement line items
    items = [
        "FF_SALES",          # Revenue
        "FF_COGS",           # Cost of goods sold
        "FF_GROSS_INC",      # Gross profit
        "FF_SGA",            # SG&A
        "FF_RD_EXP",         # R&D
        "FF_OPER_INC",       # EBIT
        "FF_EBITDA",         # EBITDA
        "FF_INT_EXP",        # Interest expense
        "FF_PRETAX_INC",     # Pretax income
        "FF_INC_TAX",        # Tax expense
        "FF_NET_INC",        # Net income
        "FF_EPS_DIL",        # Diluted EPS
        "FF_SHS_OUT",        # Shares outstanding
        "FF_DA",             # D&A
    ]

    request = FundamentalsRequest(
        ids=[ticker],
        periodicity=periodicity,
        fiscal_period_start=f"FY-{years}",
        fiscal_period_end="FY0",
        metrics=items,
    )

    response = api.get_fds_fundamentals(request)
    return _parse_factset_response(response, "income")


def _pull_balance_sheet(client, ticker: str, period_type: str, years: int) -> dict:
    """Pull balance sheet from FactSet."""
    from fds.sdk.FactSetFundamentals.api import FinancialsApi
    from fds.sdk.FactSetFundamentals.models import FundamentalsRequest, Periodicity

    api = FinancialsApi(client)
    periodicity = Periodicity.ANNUAL if period_type == "annual" else Periodicity.QUARTERLY

    items = [
        "FF_CASH_ST",          # Cash & equivalents
        "FF_ACCTS_RCV",        # Accounts receivable
        "FF_INVENT",           # Inventory
        "FF_CURR_ASSETS",      # Total current assets
        "FF_PPE_NET",          # PP&E net
        "FF_GOODWILL",         # Goodwill
        "FF_INTANG",           # Intangibles
        "FF_ASSETS",           # Total assets
        "FF_ACCTS_PAY",        # Accounts payable
        "FF_DEBT_ST",          # Short-term debt
        "FF_CURR_LIABILITIES", # Total current liabilities
        "FF_DEBT_LT",          # Long-term debt
        "FF_LIABILITIES",      # Total liabilities
        "FF_EQUITY",           # Total equity
        "FF_RETAIN_EARN",      # Retained earnings
    ]

    request = FundamentalsRequest(
        ids=[ticker],
        periodicity=periodicity,
        fiscal_period_start=f"FY-{years}",
        fiscal_period_end="FY0",
        metrics=items,
    )

    response = api.get_fds_fundamentals(request)
    return _parse_factset_response(response, "balance")


def _pull_cash_flow(client, ticker: str, period_type: str, years: int) -> dict:
    """Pull cash flow statement from FactSet."""
    from fds.sdk.FactSetFundamentals.api import FinancialsApi
    from fds.sdk.FactSetFundamentals.models import FundamentalsRequest, Periodicity

    api = FinancialsApi(client)
    periodicity = Periodicity.ANNUAL if period_type == "annual" else Periodicity.QUARTERLY

    items = [
        "FF_CFO",              # Cash from operations
        "FF_CAPEX",            # Capital expenditures
        "FF_CFI",              # Cash from investing
        "FF_CFF",              # Cash from financing
        "FF_FREE_CF",          # Free cash flow
        "FF_DPS_COM",          # Dividends per share
        "FF_STOCK_COMP",       # Stock-based comp
        "FF_DEBT_CHG",         # Net debt change
        "FF_DIV_PAID",         # Dividends paid
    ]

    request = FundamentalsRequest(
        ids=[ticker],
        periodicity=periodicity,
        fiscal_period_start=f"FY-{years}",
        fiscal_period_end="FY0",
        metrics=items,
    )

    response = api.get_fds_fundamentals(request)
    return _parse_factset_response(response, "cashflow")


# =============================================================================
# FactSet response parser → maps to our DB column names
# =============================================================================

# Maps FactSet metric codes to our DB column names
INCOME_MAP = {
    "FF_SALES":      "revenue",
    "FF_COGS":       "cost_of_revenue",
    "FF_GROSS_INC":  "gross_profit",
    "FF_SGA":        "sga",
    "FF_RD_EXP":     "rd",
    "FF_OPER_INC":   "ebit",
    "FF_EBITDA":     "ebitda",
    "FF_INT_EXP":    "interest_expense",
    "FF_PRETAX_INC": "pretax_income",
    "FF_INC_TAX":    "tax_expense",
    "FF_NET_INC":    "net_income",
    "FF_EPS_DIL":    "eps_diluted",
    "FF_SHS_OUT":    "shares_diluted",
    "FF_DA":         "da",
}

BALANCE_MAP = {
    "FF_CASH_ST":          "cash",
    "FF_ACCTS_RCV":        "accounts_receivable",
    "FF_INVENT":           "inventory",
    "FF_CURR_ASSETS":      "total_current_assets",
    "FF_PPE_NET":          "ppe_net",
    "FF_GOODWILL":         "goodwill",
    "FF_INTANG":           "intangibles",
    "FF_ASSETS":           "total_assets",
    "FF_ACCTS_PAY":        "accounts_payable",
    "FF_DEBT_ST":          "short_term_debt",
    "FF_CURR_LIABILITIES": "total_current_liab",
    "FF_DEBT_LT":          "long_term_debt",
    "FF_LIABILITIES":      "total_liabilities",
    "FF_EQUITY":           "total_equity",
    "FF_RETAIN_EARN":      "retained_earnings",
}

CASHFLOW_MAP = {
    "FF_CFO":        "cfo",
    "FF_CAPEX":      "capex",
    "FF_CFI":        "cfi",
    "FF_CFF":        "cff",
    "FF_FREE_CF":    "free_cash_flow",
    "FF_STOCK_COMP": "stock_comp",
    "FF_DIV_PAID":   "dividends",
}


def _parse_factset_response(response, statement_type: str) -> dict:
    """
    Parse FactSet API response into a dict keyed by period label.
    Each value is a flat dict of DB column name → value.
    """
    col_map = {"income": INCOME_MAP, "balance": BALANCE_MAP, "cashflow": CASHFLOW_MAP}[statement_type]
    periods = {}

    for item in response.data:
        period_label = item.fiscal_period   # e.g. "FY2024"
        if period_label not in periods:
            periods[period_label] = {
                "start_date": str(item.fiscal_period_start) if hasattr(item, "fiscal_period_start") else None,
                "end_date":   str(item.fiscal_period_end) if hasattr(item, "fiscal_period_end") else None,
            }
        db_col = col_map.get(item.metric)
        if db_col:
            periods[period_label][db_col] = item.value

    # Compute derived metrics
    for label, row in periods.items():
        if statement_type == "income":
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

        if statement_type == "cashflow":
            cfo   = row.get("cfo") or 0
            capex = row.get("capex") or 0
            if not row.get("free_cash_flow"):
                row["free_cash_flow"] = round(cfo + capex, 2)  # capex is negative

    return periods


# =============================================================================
# DB upsert helpers
# =============================================================================

def _upsert_company(conn, ticker: str, client) -> int:
    """Insert company if it doesn't exist. Returns company_id."""
    # Try to get name from FactSet
    name = _get_company_name(client, ticker)

    conn.execute("""
        INSERT INTO companies (ticker, name) VALUES (?, ?)
        ON CONFLICT(ticker) DO UPDATE SET name=excluded.name
    """, (ticker, name))
    conn.commit()

    row = conn.execute("SELECT id FROM companies WHERE ticker=?", (ticker,)).fetchone()
    return row["id"]


def _get_company_name(client, ticker: str) -> str:
    """Fetch company name from FactSet. Falls back to ticker if unavailable."""
    try:
        from fds.sdk.FactSetFundamentals.api import CompanyReportsApi
        api = CompanyReportsApi(client)
        response = api.get_fds_profiles(ids=[ticker])
        return response.data[0].company_name if response.data else ticker
    except Exception:
        return ticker


def _upsert_period(conn, company_id: int, label: str, period_type: str,
                   start_date, end_date) -> int:
    conn.execute("""
        INSERT INTO periods (company_id, label, period_type, start_date, end_date, is_actual)
        VALUES (?, ?, ?, ?, ?, 1)
        ON CONFLICT(company_id, label) DO UPDATE SET
            start_date=excluded.start_date,
            end_date=excluded.end_date
    """, (company_id, label, period_type, start_date or "2000-01-01", end_date or "2000-12-31"))

    row = conn.execute(
        "SELECT id FROM periods WHERE company_id=? AND label=?", (company_id, label)
    ).fetchone()
    return row["id"]


def _upsert_income_statement(conn, company_id: int, period_id: int, row: dict):
    fields = [c for c in row.keys() if c not in ("start_date", "end_date")]
    values = [row[f] for f in fields]
    placeholders = ", ".join(["?"] * len(fields))
    cols = ", ".join(fields)
    updates = ", ".join([f"{f}=excluded.{f}" for f in fields])

    conn.execute(f"""
        INSERT INTO income_statement (company_id, period_id, {cols})
        VALUES (?, ?, {placeholders})
        ON CONFLICT(company_id, period_id) DO UPDATE SET {updates}
    """, [company_id, period_id] + values)


def _upsert_balance_sheet(conn, company_id: int, period_id: int, row: dict):
    fields = [c for c in row.keys() if c not in ("start_date", "end_date")]
    values = [row[f] for f in fields]
    placeholders = ", ".join(["?"] * len(fields))
    cols = ", ".join(fields)
    updates = ", ".join([f"{f}=excluded.{f}" for f in fields])

    conn.execute(f"""
        INSERT INTO balance_sheet (company_id, period_id, {cols})
        VALUES (?, ?, {placeholders})
        ON CONFLICT(company_id, period_id) DO UPDATE SET {updates}
    """, [company_id, period_id] + values)


def _upsert_cash_flow(conn, company_id: int, period_id: int, row: dict):
    fields = [c for c in row.keys() if c not in ("start_date", "end_date")]
    values = [row[f] for f in fields]
    placeholders = ", ".join(["?"] * len(fields))
    cols = ", ".join(fields)
    updates = ", ".join([f"{f}=excluded.{f}" for f in fields])

    conn.execute(f"""
        INSERT INTO cash_flow (company_id, period_id, {cols})
        VALUES (?, ?, {placeholders})
        ON CONFLICT(company_id, period_id) DO UPDATE SET {updates}
    """, [company_id, period_id] + values)

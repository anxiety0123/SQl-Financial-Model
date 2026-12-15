"""
model/assumptions.py
--------------------
Seeds and manages the assumptions table.
Excel file is the source of truth for manual edits.
"""

import argparse
from datetime import datetime
from pathlib import Path
from typing import Optional

from db.init_db import get_conn


def seed_assumptions(
    ticker: str,
    scenario: str = "base",
    db_path: Optional[Path] = None,
) -> dict:
    """Seed default assumptions from actuals, then create/update Excel file."""
    db_path = db_path or Path("db/financial_model.db")
    conn    = get_conn(db_path)

    company_id = _get_company_id(conn, ticker)
    actuals    = _get_actuals_history(conn, company_id)

    if not actuals:
        raise ValueError(f"No actuals found for {ticker}. Run ETL first.")

    latest    = actuals[0]
    base_year = int(latest["end_date"][:4]) if latest.get("end_date") else datetime.now().year
    hist_growth = _calc_historical_growth(actuals)

    # Get balance sheet for debt/shares
    bs = conn.execute("""
        SELECT b.long_term_debt, b.short_term_debt, b.cash
        FROM balance_sheet b
        JOIN periods p ON p.id = b.period_id
        WHERE b.company_id=? ORDER BY p.end_date DESC LIMIT 1
    """, (company_id,)).fetchone()
    bs = dict(bs) if bs else {}

    # Get shares
    shares_row = conn.execute("""
        SELECT shares_diluted FROM income_statement i
        JOIN periods p ON p.id=i.period_id
        WHERE i.company_id=? AND shares_diluted IS NOT NULL
        ORDER BY p.end_date DESC LIMIT 1
    """, (company_id,)).fetchone()
    shares = shares_row["shares_diluted"] if shares_row else 100.0

    net_debt = ((bs.get("long_term_debt") or 0) +
                (bs.get("short_term_debt") or 0) -
                (bs.get("cash") or 0))

    # Get fiscal year end month from company
    fy_row = conn.execute(
        "SELECT fiscal_year_end FROM companies WHERE id=?", (company_id,)
    ).fetchone()
    fy_end = fy_row["fiscal_year_end"] if fy_row else "12-31"
    fy_end_month = int(fy_end.split("-")[0]) if fy_end else 12

    ebitda_margin = latest.get("ebitda_margin_pct") or 18.0
    gross_margin  = latest.get("gross_margin_pct") or 55.0
    capex         = abs(latest.get("capex") or 0)

    defaults = {
        "company_id":               company_id,
        "scenario":                 scenario,
        "base_year":                base_year,
        "fiscal_year_end_month":    fy_end_month,
        # Revenue growth — step down from historical CAGR
        "revenue_growth_yr1_pct":   round(hist_growth * 0.90, 1),
        "revenue_growth_yr2_pct":   round(hist_growth * 0.80, 1),
        "revenue_growth_yr3_pct":   round(hist_growth * 0.70, 1),
        "revenue_growth_yr4_pct":   round(hist_growth * 0.60, 1),
        "revenue_growth_yr5_pct":   round(hist_growth * 0.50, 1),
        # Gross margin — hold flat with slight improvement
        "gross_margin_yr1_pct":     round(gross_margin, 1),
        "gross_margin_yr2_pct":     round(gross_margin + 0.25, 1),
        "gross_margin_yr3_pct":     round(gross_margin + 0.50, 1),
        "gross_margin_yr4_pct":     round(gross_margin + 0.75, 1),
        "gross_margin_yr5_pct":     round(gross_margin + 1.00, 1),
        # EBITDA margin
        "ebitda_margin_yr1_pct":    round(ebitda_margin, 1),
        "ebitda_margin_yr2_pct":    round(ebitda_margin + 0.25, 1),
        "ebitda_margin_yr3_pct":    round(ebitda_margin + 0.50, 1),
        "ebitda_margin_yr4_pct":    round(ebitda_margin + 0.75, 1),
        "ebitda_margin_yr5_pct":    round(ebitda_margin + 1.00, 1),
        # Opex
        "sga_pct_of_revenue":       latest.get("sga_pct") or 22.0,
        "rd_pct_of_revenue":        latest.get("rd_pct") or 8.0,
        "da_pct_of_revenue":        _calc_da_pct(latest),
        # Capex
        "capex_yr1":                round(capex * 1.05, 1),
        "capex_yr2":                round(capex * 1.08, 1),
        "capex_yr3":                round(capex * 1.10, 1),
        "capex_yr4":                round(capex * 1.12, 1),
        "capex_yr5":                round(capex * 1.15, 1),
        # Balance sheet
        "nwc_pct_of_revenue":       8.0,
        "net_debt_assumed":         round(net_debt, 1),
        "interest_expense_pct":     4.0,
        # Tax & shares
        "tax_rate_pct":             latest.get("tax_rate_pct") or 21.0,
        "shares_diluted_mm":        round(shares, 2),
        # Valuation
        "wacc_pct":                 9.5,
        "terminal_growth_rate_pct": 3.0,
        "exit_multiple":            15.0,
        "updated_by":               "seed_from_actuals",
        "notes":                    f"Auto-seeded from actuals on {datetime.now().strftime('%Y-%m-%d')}",
    }

    fields       = list(defaults.keys())
    values       = [defaults[k] for k in fields]
    cols         = ", ".join(fields)
    placeholders = ", ".join(["?"] * len(fields))
    updates      = ", ".join([f"{f}=excluded.{f}" for f in fields if f not in ("company_id", "scenario")])

    conn.execute(f"""
        INSERT INTO assumptions ({cols}) VALUES ({placeholders})
        ON CONFLICT(company_id, scenario) DO UPDATE SET {updates}
    """, values)
    conn.commit()
    conn.close()

    print(f"[OK] Assumptions seeded for {ticker}")

    # Create Excel assumptions file
    from model.assumptions_excel import create_assumptions_excel
    create_assumptions_excel(ticker, db_path)

    return defaults


def update_assumptions(
    ticker: str,
    changes: list,
    scenario: str = "base",
    source_doc: str = "manual",
    db_path: Optional[Path] = None,
) -> None:
    """Apply AI-generated assumption changes to DB and sync back to Excel."""
    db_path = db_path or Path("db/financial_model.db")
    conn    = get_conn(db_path)

    company_id = _get_company_id(conn, ticker)
    valid_cols = set(r[1] for r in conn.execute("PRAGMA table_info(assumptions)").fetchall())

    for change in changes:
        field   = change.get("assumption_key") or change.get("field_name")
        new_val = change.get("updated_value") or change.get("new_value")

        if not field or field not in valid_cols:
            print(f"  [SKIP] Unknown field: {field}")
            continue

        new_val_float = _parse_numeric(new_val)
        if new_val_float is None:
            continue

        row = conn.execute(
            f"SELECT {field} FROM assumptions WHERE company_id=? AND scenario=?",
            (company_id, scenario)
        ).fetchone()
        old_val = dict(row)[field] if row else None

        conn.execute(f"""
            UPDATE assumptions SET {field}=?, updated_at=CURRENT_TIMESTAMP, updated_by='ai'
            WHERE company_id=? AND scenario=?
        """, (new_val_float, company_id, scenario))

        conn.execute("""
            INSERT INTO assumption_changes
                (company_id, scenario, field_name, old_value, new_value,
                 direction, rationale, citation, driven_by, source_doc)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            company_id, scenario, field, old_val, new_val_float,
            change.get("direction"), change.get("rationale"),
            change.get("citation"), change.get("driven_by"), source_doc,
        ))

    conn.commit()
    conn.close()

    # Sync updated DB values back to Excel so user can see what AI changed
    from model.assumptions_excel import create_assumptions_excel
    create_assumptions_excel(ticker, db_path)

    print(f"[OK] Applied {len(changes)} changes for {ticker} and updated Excel file")


def print_assumptions(ticker: str, scenario: str = "base", db_path: Optional[Path] = None):
    db_path = db_path or Path("db/financial_model.db")
    conn    = get_conn(db_path)
    company_id = _get_company_id(conn, ticker)
    row = conn.execute(
        "SELECT * FROM assumptions WHERE company_id=? AND scenario=?",
        (company_id, scenario)
    ).fetchone()
    if not row:
        print(f"No assumptions for {ticker}/{scenario}")
        return
    data = dict(row)
    print(f"\n{'='*55}")
    print(f"  ASSUMPTIONS — {ticker.upper()} / {scenario.upper()}")
    print(f"{'='*55}")
    for k, v in data.items():
        if k not in ("id", "company_id") and v is not None:
            print(f"  {k:<35} {v}")
    print(f"{'='*55}\n")
    conn.close()


# =============================================================================
# Helpers
# =============================================================================

def _get_company_id(conn, ticker: str) -> int:
    row = conn.execute("SELECT id FROM companies WHERE ticker=?", (ticker.upper(),)).fetchone()
    if not row:
        raise ValueError(f"Company '{ticker}' not in DB. Run ETL first.")
    return row["id"]


def _get_actuals_history(conn, company_id: int) -> list:
    # Try annual first
    rows = conn.execute("""
        SELECT i.revenue, i.gross_margin_pct, i.ebitda, i.ebitda_margin_pct,
               i.tax_rate_pct, i.da, i.interest_expense,
               COALESCE(cf.capex, 0) as capex,
               COALESCE(cf.da_addback, i.da, 0) as da_cf,
               p.end_date, p.period_type
        FROM income_statement i
        JOIN periods p ON p.id = i.period_id
        LEFT JOIN cash_flow cf ON cf.company_id=i.company_id AND cf.period_id=i.period_id
        WHERE i.company_id=? AND p.period_type='annual' AND p.is_actual=1
        ORDER BY p.end_date DESC LIMIT 5
    """, (company_id,)).fetchall()

    if rows:
        result = []
        for r in rows:
            d = dict(r)
            # Use CF da_addback if income statement da is missing
            if not d.get("da") and d.get("da_cf"):
                d["da"] = abs(d["da_cf"])
            result.append(d)
        return result

    # Fall back to quarterly — annualize last 4
    rows = conn.execute("""
        SELECT i.revenue, i.gross_margin_pct, i.ebitda, i.ebitda_margin_pct,
               i.tax_rate_pct, i.da, i.interest_expense,
               COALESCE(cf.capex, 0) as capex,
               COALESCE(cf.da_addback, i.da, 0) as da_cf,
               p.end_date, p.period_type
        FROM income_statement i
        JOIN periods p ON p.id = i.period_id
        LEFT JOIN cash_flow cf ON cf.company_id=i.company_id AND cf.period_id=i.period_id
        WHERE i.company_id=? AND p.period_type='quarterly' AND p.is_actual=1
        ORDER BY p.end_date DESC LIMIT 8
    """, (company_id,)).fetchall()

    if not rows:
        return []

    last4 = [dict(r) for r in rows[:4]]
    # Use CF da_addback as primary source
    da_sum = sum(abs(r.get("da_cf") or r.get("da") or 0) for r in last4)
    int_exp_sum = sum(abs(r.get("interest_expense") or 0) for r in last4)
    return [{
        "revenue":           round(sum(r.get("revenue") or 0 for r in last4), 2),
        "gross_margin_pct":  round(sum(r.get("gross_margin_pct") or 0 for r in last4) / 4, 2),
        "ebitda":            round(sum(r.get("ebitda") or 0 for r in last4), 2),
        "ebitda_margin_pct": round(sum(r.get("ebitda_margin_pct") or 0 for r in last4) / 4, 2),
        "tax_rate_pct":      round(sum(r.get("tax_rate_pct") or 0 for r in last4) / 4, 2),
        "da":                round(da_sum, 2),
        "interest_expense":  round(int_exp_sum, 2),
        "capex":             round(sum(abs(r.get("capex") or 0) for r in last4), 2),
        "end_date":          last4[0]["end_date"],
    }]


def _calc_da_pct(latest: dict) -> float:
    """Calculate D&A as % of revenue from actuals. Falls back to industry average if missing."""
    rev = latest.get("revenue") or 0
    da  = latest.get("da") or 0
    if rev and da:
        pct = round(abs(da) / rev * 100, 2)
        # Sanity check — cap between 0.5% and 15%
        return max(0.5, min(pct, 15.0))
    return 4.5  # fallback


def _calc_historical_growth(actuals: list) -> float:
    revenues = [a["revenue"] for a in actuals if a.get("revenue")]
    if len(revenues) < 2:
        return 8.0
    cagr = ((revenues[0] / revenues[-1]) ** (1 / (len(revenues) - 1)) - 1) * 100
    return round(min(max(cagr, 3.0), 50.0), 1)  # cap between 3% and 50%


def _parse_numeric(val) -> Optional[float]:
    if val is None: return None
    if isinstance(val, (int, float)): return float(val)
    s = str(val).replace("%", "").replace("$", "").replace("M", "").replace(",", "").strip()
    try: return float(s)
    except ValueError: return None


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--ticker",   required=True)
    parser.add_argument("--scenario", default="base")
    parser.add_argument("--show",     action="store_true")
    args = parser.parse_args()
    if args.show:
        print_assumptions(args.ticker, args.scenario)
    else:
        seed_assumptions(args.ticker, args.scenario)

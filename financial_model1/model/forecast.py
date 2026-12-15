"""
model/forecast.py
-----------------
Builds forecast from SQL + Excel assumptions.
Auto-syncs Excel assumptions file before running.
Handles partial current fiscal year + 4 full forward years.
"""

import re
from datetime import datetime
from pathlib import Path
from typing import Optional

from db.init_db import get_conn


def run_forecast(
    ticker: str,
    scenario: str = "base",
    db_path: Optional[Path] = None,
) -> tuple:
    db_path = db_path or Path("db/financial_model.db")

    # Auto-sync Excel assumptions before running
    from model.assumptions_excel import sync_excel_to_db
    sync_excel_to_db(ticker, db_path)

    conn = get_conn(db_path)
    company_id  = _get_company_id(conn, ticker)
    assumptions = _get_assumptions(conn, company_id, scenario)

    if not assumptions:
        raise ValueError(f"No assumptions for {ticker}/{scenario}. Run: python main.py seed --ticker {ticker}")

    quarterly = _get_quarterly_actuals(conn, company_id)
    annual    = _get_annual_actuals(conn, company_id)

    if not annual and not quarterly:
        raise ValueError(f"No actuals for {ticker}. Run ETL first.")

    latest_annual = annual[0] if annual else _annualize_quarters(quarterly[:4])

    if quarterly:
        forecast_rows = _forecast_with_quarters(conn, company_id, scenario, assumptions, latest_annual, quarterly)
    else:
        forecast_rows = _forecast_annual_only(conn, company_id, scenario, assumptions, latest_annual)

    _save_forecast(conn, forecast_rows)

    dcf_rows  = [r for r in forecast_rows if not r.get("is_partial")]
    valuation = _run_dcf(conn, company_id, scenario, assumptions, dcf_rows)

    conn.commit()
    conn.close()
    return forecast_rows, valuation


# =============================================================================
# Forecast engines
# =============================================================================

def _forecast_with_quarters(conn, company_id, scenario, assumptions, latest_annual, quarterly):
    rows = []

    latest_q      = quarterly[0]
    fy_end_month  = assumptions.get("fiscal_year_end_month") or 12
    current_fy    = _fiscal_year_from_period(latest_q["label"], fy_end_month)
    quarters_done = _count_quarters_in_fy(quarterly, current_fy, fy_end_month)
    quarters_left = 4 - quarters_done
    fy_actuals    = _sum_quarters_in_fy(quarterly, current_fy, fy_end_month)

    # Pull all assumption fields
    a = assumptions
    gross_margin_yr1  = a.get("gross_margin_yr1_pct") or latest_annual.get("gross_margin_pct") or 55
    ebitda_margin_yr1 = a.get("ebitda_margin_yr1_pct") or latest_annual.get("ebitda_margin_pct") or 18
    da_pct            = a.get("da_pct_of_revenue") or 4.5
    tax_rate          = a.get("tax_rate_pct") or 21
    nwc_pct           = a.get("nwc_pct_of_revenue") or 8
    capex_yr1         = a.get("capex_yr1") or abs(latest_annual.get("capex") or 0)
    net_debt          = a.get("net_debt_assumed") or 0
    interest_pct      = a.get("interest_expense_pct") or 0
    growth_yr1        = a.get("revenue_growth_yr1_pct") or 0
    shares            = a.get("shares_diluted_mm") or _get_shares(conn, company_id)

    # Apply guidance caps/floors to growth
    base_revenue      = latest_annual.get("revenue") or 1
    full_yr_revenue   = round(base_revenue * (1 + growth_yr1 / 100), 2)
    full_yr_revenue   = _apply_guidance(full_yr_revenue,
                                        a.get("revenue_guidance_low"),
                                        a.get("revenue_guidance_high"))

    # Apply guidance to gross margin
    gm = _apply_guidance(gross_margin_yr1,
                         a.get("gross_margin_guidance_low"),
                         a.get("gross_margin_guidance_high"))

    # Apply guidance to capex
    capex_yr1 = _apply_guidance(capex_yr1,
                                a.get("capex_guidance_low"),
                                a.get("capex_guidance_high"))

    # Build current year row
    rev  = full_yr_revenue
    gp   = round(rev * gm / 100, 2)
    ebd  = _apply_guidance(round(rev * ebitda_margin_yr1 / 100, 2),
                           a.get("ebitda_guidance_low"),
                           a.get("ebitda_guidance_high"))
    da   = round(rev * da_pct / 100, 2)
    eb   = round(ebd - da, 2)
    int_exp = round(net_debt * interest_pct / 100, 2) if net_debt else 0
    ebt  = round(eb - int_exp, 2)
    ni   = round(max(ebt, 0) * (1 - tax_rate / 100), 2)
    nwc  = round(rev * nwc_pct / 100, 2)
    prev_nwc = round(base_revenue * nwc_pct / 100, 2)
    cash_tax = round(max(ebt, 0) * tax_rate / 100, 2)
    nopat = round(eb * (1 - tax_rate / 100), 2)
    fcf   = round(nopat + da - capex_yr1 - (nwc - prev_nwc), 2)

    rows.append({
        "company_id":       company_id,
        "scenario":         scenario,
        "forecast_year":    current_fy,
        "label":            f"FY{current_fy} ({quarters_done}Q actual + {quarters_left}Q est.)",
        "is_partial":       True,
        "quarters_done":    quarters_done,
        "revenue":          rev,
        "gross_profit":     gp,
        "gross_margin_pct": round(gm, 2),
        "ebitda":           ebd,
        "ebitda_margin_pct": round(ebd / rev * 100, 2) if rev else 0,
        "da":               da,
        "ebit":             eb,
        "ebit_margin_pct":  round(eb / rev * 100, 2) if rev else 0,
        "interest_expense": int_exp,
        "net_income":       ni,
        "net_margin_pct":   round(ni / rev * 100, 2) if rev else 0,
        "capex":            capex_yr1,
        "free_cash_flow":   fcf,
        "nwc":              nwc,
    })

    # 4 full forward years
    prev_revenue = rev
    prev_nwc_val = nwc

    for yr in range(2, 6):
        forecast_year  = current_fy + (yr - 1)
        growth_pct     = a.get(f"revenue_growth_yr{yr}_pct") or 0
        gm_yr          = a.get(f"gross_margin_yr{yr}_pct") or gm
        ebitda_margin  = a.get(f"ebitda_margin_yr{yr}_pct") or ebitda_margin_yr1
        capex          = a.get(f"capex_yr{yr}") or capex_yr1

        rev  = round(prev_revenue * (1 + growth_pct / 100), 2)
        gp   = round(rev * gm_yr / 100, 2)
        ebd  = round(rev * ebitda_margin / 100, 2)
        da   = round(rev * da_pct / 100, 2)
        eb   = round(ebd - da, 2)
        int_exp = round(net_debt * interest_pct / 100, 2) if net_debt else 0
        ebt  = round(eb - int_exp, 2)
        ni   = round(max(ebt, 0) * (1 - tax_rate / 100), 2)
        nwc  = round(rev * nwc_pct / 100, 2)
        cash_tax = round(max(ebt, 0) * tax_rate / 100, 2)
        nopat = round(eb * (1 - tax_rate / 100), 2)
        fcf   = round(nopat + da - capex - (nwc - prev_nwc), 2)

        rows.append({
            "company_id":       company_id,
            "scenario":         scenario,
            "forecast_year":    forecast_year,
            "label":            f"FY{forecast_year}",
            "is_partial":       False,
            "quarters_done":    0,
            "revenue":          rev,
            "gross_profit":     gp,
            "gross_margin_pct": round(gm_yr, 2),
            "ebitda":           ebd,
            "ebitda_margin_pct": round(ebd / rev * 100, 2) if rev else 0,
            "da":               da,
            "ebit":             eb,
            "ebit_margin_pct":  round(eb / rev * 100, 2) if rev else 0,
            "interest_expense": int_exp,
            "net_income":       ni,
            "net_margin_pct":   round(ni / rev * 100, 2) if rev else 0,
            "capex":            capex,
            "free_cash_flow":   fcf,
            "nwc":              nwc,
        })
        prev_revenue = rev
        prev_nwc_val = nwc

    return rows


def _forecast_annual_only(conn, company_id, scenario, assumptions, latest_annual):
    rows = []
    a         = assumptions
    base_year = a.get("base_year") or int(latest_annual.get("end_date", "2024")[:4])
    prev_rev  = latest_annual.get("revenue") or 1
    da_pct    = a.get("da_pct_of_revenue") or 4.5
    tax_rate  = a.get("tax_rate_pct") or 21
    nwc_pct   = a.get("nwc_pct_of_revenue") or 8
    net_debt  = a.get("net_debt_assumed") or 0
    int_pct   = a.get("interest_expense_pct") or 0
    prev_nwc  = round(prev_rev * nwc_pct / 100, 2)

    for yr in range(1, 6):
        forecast_year = base_year + yr
        growth_pct    = a.get(f"revenue_growth_yr{yr}_pct") or 0
        gm_pct        = a.get(f"gross_margin_yr{yr}_pct") or latest_annual.get("gross_margin_pct") or 55
        ebitda_margin = a.get(f"ebitda_margin_yr{yr}_pct") or latest_annual.get("ebitda_margin_pct") or 18
        capex         = a.get(f"capex_yr{yr}") or abs(latest_annual.get("capex") or 0)

        rev  = round(prev_rev * (1 + growth_pct / 100), 2)
        gp   = round(rev * gm_pct / 100, 2)
        ebd  = round(rev * ebitda_margin / 100, 2)
        da   = round(rev * da_pct / 100, 2)
        eb   = round(ebd - da, 2)
        int_exp = round(net_debt * int_pct / 100, 2) if net_debt else 0
        ebt  = round(eb - int_exp, 2)
        ni   = round(max(ebt, 0) * (1 - tax_rate / 100), 2)
        nwc  = round(rev * nwc_pct / 100, 2)
        cash_tax = round(max(ebt, 0) * tax_rate / 100, 2)
        nopat = round(eb * (1 - tax_rate / 100), 2)
        fcf   = round(nopat + da - capex - (nwc - prev_nwc), 2)

        rows.append({
            "company_id":       company_id,
            "scenario":         scenario,
            "forecast_year":    forecast_year,
            "label":            f"FY{forecast_year}",
            "is_partial":       False,
            "quarters_done":    0,
            "revenue":          rev,
            "gross_profit":     gp,
            "gross_margin_pct": round(gm_pct, 2),
            "ebitda":           ebd,
            "ebitda_margin_pct": round(ebd / rev * 100, 2) if rev else 0,
            "da":               da,
            "ebit":             eb,
            "ebit_margin_pct":  round(eb / rev * 100, 2) if rev else 0,
            "interest_expense": int_exp,
            "net_income":       ni,
            "net_margin_pct":   round(ni / rev * 100, 2) if rev else 0,
            "capex":            capex,
            "free_cash_flow":   fcf,
            "nwc":              nwc,
        })
        prev_rev = rev
        prev_nwc = nwc

    return rows


# =============================================================================
# DCF
# =============================================================================

def _run_dcf(conn, company_id, scenario, assumptions, forecast_rows) -> dict:
    if not forecast_rows:
        return {}

    wacc = (assumptions.get("wacc_pct") or 9.5) / 100
    tgr  = (assumptions.get("terminal_growth_rate_pct") or 3.0) / 100

    pv_fcfs = [row["free_cash_flow"] / ((1 + wacc) ** i)
               for i, row in enumerate(forecast_rows, 1)]

    # Gordon Growth terminal value
    terminal_fcf   = forecast_rows[-1]["free_cash_flow"]
    tv_gg          = terminal_fcf * (1 + tgr) / (wacc - tgr) if wacc > tgr else 0
    pv_tv_gg       = tv_gg / ((1 + wacc) ** len(forecast_rows))
    ev_dcf         = round(sum(pv_fcfs) + pv_tv_gg, 2)

    # Exit multiple terminal value
    exit_multiple  = assumptions.get("exit_multiple") or 15.0
    terminal_ebitda = forecast_rows[-1]["ebitda"]
    tv_em           = terminal_ebitda * exit_multiple
    pv_tv_em        = tv_em / ((1 + wacc) ** len(forecast_rows))
    ev_multiple     = round(sum(pv_fcfs) + pv_tv_em, 2)

    # Blended
    enterprise_value = round((ev_dcf + ev_multiple) / 2, 2)

    net_debt = assumptions.get("net_debt_assumed") or _get_net_debt(conn, company_id)
    shares   = assumptions.get("shares_diluted_mm") or _get_shares(conn, company_id)

    def to_price(ev):
        eq = round(ev - net_debt, 2)
        return round(eq / shares, 2) if shares else None

    yr1_ebitda = forecast_rows[0]["ebitda"]
    ev_ebitda  = round(enterprise_value / yr1_ebitda, 1) if yr1_ebitda else None

    valuation = {
        "enterprise_value":   enterprise_value,
        "equity_value":       round(enterprise_value - net_debt, 2),
        "implied_price":      to_price(enterprise_value),
        "ev_dcf":             ev_dcf,
        "price_dcf":          to_price(ev_dcf),
        "ev_multiple":        ev_multiple,
        "price_multiple":     to_price(ev_multiple),
        "exit_multiple_used": exit_multiple,
        "ev_ebitda":          ev_ebitda,
        "net_debt":           net_debt,
        "shares_outstanding": shares,
    }

    conn.execute("""
        INSERT INTO valuation (
            company_id, scenario, enterprise_value, equity_value, implied_price,
            ev_dcf, price_dcf, ev_multiple, price_multiple, exit_multiple_used,
            ev_ebitda, net_debt, shares_outstanding, computed_at
        ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,CURRENT_TIMESTAMP)
        ON CONFLICT(company_id, scenario) DO UPDATE SET
            enterprise_value=excluded.enterprise_value,
            equity_value=excluded.equity_value,
            implied_price=excluded.implied_price,
            ev_dcf=excluded.ev_dcf, price_dcf=excluded.price_dcf,
            ev_multiple=excluded.ev_multiple, price_multiple=excluded.price_multiple,
            exit_multiple_used=excluded.exit_multiple_used,
            ev_ebitda=excluded.ev_ebitda, net_debt=excluded.net_debt,
            shares_outstanding=excluded.shares_outstanding,
            computed_at=excluded.computed_at
    """, (
        company_id, scenario,
        valuation["enterprise_value"], valuation["equity_value"], valuation["implied_price"],
        valuation["ev_dcf"], valuation["price_dcf"],
        valuation["ev_multiple"], valuation["price_multiple"], valuation["exit_multiple_used"],
        valuation["ev_ebitda"], valuation["net_debt"], valuation["shares_outstanding"],
    ))

    return valuation


# =============================================================================
# Guidance cap/floor
# =============================================================================

def _apply_guidance(value: float, low, high) -> float:
    """Apply guidance as a floor/cap on the assumption."""
    if value is None:
        return value
    if low is not None and value < low:
        return low
    if high is not None and value > high:
        return high
    return value


# =============================================================================
# Save forecast
# =============================================================================

def _save_forecast(conn, forecast_rows):
    for row in forecast_rows:
        conn.execute("""
            INSERT INTO forecast (
                company_id, scenario, forecast_year, label, is_partial, quarters_done,
                revenue, gross_profit, gross_margin_pct, ebitda, ebitda_margin_pct,
                da, ebit, ebit_margin_pct, interest_expense, net_income, net_margin_pct,
                capex, free_cash_flow, nwc, computed_at
            ) VALUES (
                :company_id, :scenario, :forecast_year, :label, :is_partial, :quarters_done,
                :revenue, :gross_profit, :gross_margin_pct, :ebitda, :ebitda_margin_pct,
                :da, :ebit, :ebit_margin_pct, :interest_expense, :net_income, :net_margin_pct,
                :capex, :free_cash_flow, :nwc, CURRENT_TIMESTAMP
            )
            ON CONFLICT(company_id, scenario, forecast_year) DO UPDATE SET
                label=excluded.label, is_partial=excluded.is_partial,
                quarters_done=excluded.quarters_done,
                revenue=excluded.revenue, gross_profit=excluded.gross_profit,
                gross_margin_pct=excluded.gross_margin_pct,
                ebitda=excluded.ebitda, ebitda_margin_pct=excluded.ebitda_margin_pct,
                da=excluded.da, ebit=excluded.ebit, ebit_margin_pct=excluded.ebit_margin_pct,
                interest_expense=excluded.interest_expense, net_income=excluded.net_income,
                net_margin_pct=excluded.net_margin_pct, capex=excluded.capex,
                free_cash_flow=excluded.free_cash_flow, nwc=excluded.nwc,
                computed_at=excluded.computed_at
        """, row)


# =============================================================================
# Annualize quarters helper
# =============================================================================

def _annualize_quarters(quarters: list) -> dict:
    if not quarters:
        return {}
    totals = {}
    margin_fields = ["gross_margin_pct", "ebitda_margin_pct", "ebit_margin_pct",
                     "net_margin_pct", "tax_rate_pct"]
    for r in quarters:
        for k, v in r.items():
            if v is None or k in ("label", "end_date"):
                continue
            if k in margin_fields:
                totals[k] = totals.get(k, 0) + (v / len(quarters))
            else:
                totals[k] = totals.get(k, 0) + v
    totals["end_date"] = quarters[0].get("end_date", "2025-12-31")
    return totals


# =============================================================================
# Quarter/fiscal year helpers
# =============================================================================

def _fiscal_year_from_period(label: str, fy_end_month: int = 12) -> int:
    # Explicit FY label
    m = re.search(r"FY(\d{4})", label)
    if m:
        return int(m.group(1))

    # Capital IQ date
    date_match = re.search(r"([A-Za-z]{3})-(\d{2})-(\d{4})", label)
    fq_match   = re.search(r"FQ(\d)", label)

    months_map = {"Jan":1,"Feb":2,"Mar":3,"Apr":4,"May":5,"Jun":6,
                  "Jul":7,"Aug":8,"Sep":9,"Oct":10,"Nov":11,"Dec":12}

    if date_match:
        month_str = date_match.group(1)
        year      = int(date_match.group(3))
        month     = months_map.get(month_str, 12)
        # If fiscal year ends before December, periods after FY end = next fiscal year
        if month <= fy_end_month:
            return year
        else:
            return year + 1

    # FactSet style
    m = re.search(r"[A-Z]{3} '(\d{2})", label)
    if m:
        yr    = int("20" + m.group(1))
        m2    = re.search(r"([A-Z]{3}) '", label)
        month = months_map.get(m2.group(1), 12) if m2 else 12
        if month <= fy_end_month:
            return yr
        return yr + 1

    return datetime.now().year


def _count_quarters_in_fy(quarterly, fiscal_year, fy_end_month=12):
    return sum(1 for q in quarterly
               if _fiscal_year_from_period(q["label"], fy_end_month) == fiscal_year)


def _sum_quarters_in_fy(quarterly, fiscal_year, fy_end_month=12):
    totals = {"revenue": 0, "ebitda": 0, "gross_profit": 0,
              "net_income": 0, "capex": 0, "free_cash_flow": 0}
    for q in quarterly:
        if _fiscal_year_from_period(q["label"], fy_end_month) == fiscal_year:
            for k in totals:
                totals[k] += q.get(k) or 0
    return totals


# =============================================================================
# DB helpers
# =============================================================================

def _get_company_id(conn, ticker):
    row = conn.execute("SELECT id FROM companies WHERE ticker=?", (ticker.upper(),)).fetchone()
    if not row:
        raise ValueError(f"Company '{ticker}' not found.")
    return row["id"]


def _get_annual_actuals(conn, company_id):
    rows = conn.execute("""
        SELECT i.revenue, i.gross_margin_pct, i.ebitda, i.ebitda_margin_pct,
               i.ebit, i.net_income, i.da, cf.capex, cf.free_cash_flow,
               p.label, p.end_date
        FROM income_statement i
        JOIN periods p ON p.id=i.period_id
        LEFT JOIN cash_flow cf ON cf.company_id=i.company_id AND cf.period_id=i.period_id
        WHERE i.company_id=? AND p.period_type='annual' AND p.is_actual=1
        ORDER BY p.end_date DESC
    """, (company_id,)).fetchall()

    if rows:
        return [dict(r) for r in rows]

    # Annualize last 4 quarters
    rows = conn.execute("""
        SELECT i.revenue, i.gross_margin_pct, i.ebitda, i.ebitda_margin_pct,
               i.ebit, i.net_income, i.da, cf.capex, cf.free_cash_flow,
               p.label, p.end_date
        FROM income_statement i
        JOIN periods p ON p.id=i.period_id
        LEFT JOIN cash_flow cf ON cf.company_id=i.company_id AND cf.period_id=i.period_id
        WHERE i.company_id=? AND p.period_type='quarterly' AND p.is_actual=1
        ORDER BY p.end_date DESC LIMIT 4
    """, (company_id,)).fetchall()

    if not rows:
        return []
    return [_annualize_quarters([dict(r) for r in rows])]


def _get_quarterly_actuals(conn, company_id):
    rows = conn.execute("""
        SELECT i.revenue, i.gross_profit, i.ebitda, i.ebitda_margin_pct,
               i.gross_margin_pct, i.net_income,
               cf.capex, cf.free_cash_flow, p.label, p.end_date
        FROM income_statement i
        JOIN periods p ON p.id=i.period_id
        LEFT JOIN cash_flow cf ON cf.company_id=i.company_id AND cf.period_id=i.period_id
        WHERE i.company_id=? AND p.period_type='quarterly' AND p.is_actual=1
        ORDER BY p.end_date DESC
    """, (company_id,)).fetchall()
    return [dict(r) for r in rows]


def _get_assumptions(conn, company_id, scenario):
    row = conn.execute(
        "SELECT * FROM assumptions WHERE company_id=? AND scenario=?",
        (company_id, scenario)
    ).fetchone()
    return dict(row) if row else {}


def _get_net_debt(conn, company_id):
    row = conn.execute("""
        SELECT (COALESCE(b.long_term_debt,0) + COALESCE(b.short_term_debt,0) - COALESCE(b.cash,0)) AS net_debt
        FROM balance_sheet b JOIN periods p ON p.id=b.period_id
        WHERE b.company_id=? ORDER BY p.end_date DESC LIMIT 1
    """, (company_id,)).fetchone()
    return row["net_debt"] if row and row["net_debt"] else 0.0


def _get_shares(conn, company_id):
    row = conn.execute("""
        SELECT shares_diluted FROM income_statement i
        JOIN periods p ON p.id=i.period_id
        WHERE i.company_id=? AND shares_diluted IS NOT NULL
        ORDER BY p.end_date DESC LIMIT 1
    """, (company_id,)).fetchone()
    return row["shares_diluted"] if row and row["shares_diluted"] else 1.0

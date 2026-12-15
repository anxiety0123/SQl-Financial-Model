"""
model/excel_output.py
---------------------
Generates a professional Excel model output for a company.
Saved to: outputs/TICKER/model.xlsx (overwrites each run)
"""

from pathlib import Path
from datetime import datetime
from typing import Optional

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from db.init_db import get_conn


# Colors
NAVY      = "FF1F3864"
WHITE     = "FFFFFFFF"
LIGHT_BLUE = "FFD6E4F7"
YELLOW    = "FFFFF9C4"
GREEN_BG  = "FFE2EFDA"
GRAY_BG   = "FFF2F2F2"
BLUE_TEXT = "FF0000FF"
BLACK     = "FF000000"
GREEN_TEXT = "FF008000"
RED_TEXT  = "FFFF0000"


def thin_border(color="FFCCCCCC"):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)


def header_font(size=10, bold=True, color=WHITE):
    return Font(name="Arial", size=size, bold=bold, color=color)


def body_font(size=10, bold=False, color=BLACK):
    return Font(name="Arial", size=size, bold=bold, color=color)


def pct_fmt():   return '0.0"%"'
def dollar_fmt(): return '#,##0.0'
def mult_fmt():  return '0.0"x"'


def generate_excel(
    ticker: str,
    scenario: str = "base",
    db_path: Optional[Path] = None,
) -> Path:
    db_path    = db_path or Path("db/financial_model.db")
    conn       = get_conn(db_path)
    company_id = _get_company_id(conn, ticker)
    company    = dict(conn.execute("SELECT * FROM companies WHERE id=?", (company_id,)).fetchone())
    units      = company.get("units", "millions")
    units_label = "($B)" if units == "billions" else "($M)"

    assumptions = dict(conn.execute(
        "SELECT * FROM assumptions WHERE company_id=? AND scenario=?",
        (company_id, scenario)
    ).fetchone() or {})

    forecast_rows = conn.execute("""
        SELECT * FROM forecast WHERE company_id=? AND scenario=?
        ORDER BY forecast_year ASC
    """, (company_id, scenario)).fetchall()
    forecast = [dict(r) for r in forecast_rows]

    valuation_row = conn.execute(
        "SELECT * FROM valuation WHERE company_id=? AND scenario=?",
        (company_id, scenario)
    ).fetchone()
    valuation = dict(valuation_row) if valuation_row else {}

    actuals = conn.execute("""
        SELECT i.revenue, i.gross_profit, i.gross_margin_pct, i.ebitda,
               i.ebitda_margin_pct, i.ebit, i.net_income, i.da,
               cf.capex, cf.free_cash_flow, p.label, p.end_date
        FROM income_statement i
        JOIN periods p ON p.id=i.period_id
        LEFT JOIN cash_flow cf ON cf.company_id=i.company_id AND cf.period_id=i.period_id
        WHERE i.company_id=? AND p.period_type IN ('annual','quarterly') AND p.is_actual=1
        ORDER BY p.end_date DESC LIMIT 8
    """, (company_id,)).fetchall()
    actuals = [dict(r) for r in reversed(actuals)]

    changes = conn.execute("""
        SELECT field_name, old_value, new_value, direction, rationale, citation, driven_by, source_doc, changed_at
        FROM assumption_changes WHERE company_id=? AND scenario=?
        ORDER BY changed_at DESC LIMIT 30
    """, (company_id, scenario)).fetchall()
    changes = [dict(r) for r in changes]

    conn.close()

    # Build workbook
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    _build_summary_sheet(wb, ticker, company, scenario, assumptions, forecast, valuation, units_label)
    _build_income_sheet(wb, ticker, actuals, forecast, units_label)
    _build_assumptions_sheet(wb, ticker, assumptions, units_label)
    _build_changes_sheet(wb, changes)

    # Save
    out_path = Path(f"outputs/{ticker.upper()}/model.xlsx")
    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    print(f"[OK] Excel output saved: {out_path}")
    return out_path


# =============================================================================
# Sheet builders
# =============================================================================

def _build_summary_sheet(wb, ticker, company, scenario, assumptions, forecast, valuation, units_label):
    ws = wb.create_sheet("Summary")
    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 18
    ws.column_dimensions["D"].width = 18

    # Title
    ws.merge_cells("A1:D1")
    t = ws["A1"]
    t.value     = f"{company['name']} ({ticker.upper()}) — Financial Model"
    t.font      = header_font(13)
    t.fill      = PatternFill("solid", start_color=NAVY)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws["A2"].value = f"Scenario: {scenario.upper()} | Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')} | Units: {units_label}"
    ws["A2"].font  = body_font(9, color="FF666666")
    ws.merge_cells("A2:D2")

    row = 4

    # Forecast summary table
    _section_header(ws, row, "FORECAST SUMMARY", "A", "D")
    row += 1

    headers = ["Period", "Revenue", "EBITDA", "EBITDA Margin", "Net Income", "FCF"]
    cols    = ["A", "B", "C", "D", "E", "F"]
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 16

    for i, h in enumerate(headers):
        c = ws[f"{cols[i]}{row}"]
        c.value = h if i == 0 else f"{h} {units_label}"
        c.font  = header_font(10)
        c.fill  = PatternFill("solid", start_color=NAVY)
        c.alignment = Alignment(horizontal="center" if i > 0 else "left", vertical="center", indent=1)

    row += 1

    for f in forecast:
        is_partial = f.get("is_partial")
        label      = f.get("label") or f"FY{f['forecast_year']}"
        bg         = YELLOW if is_partial else WHITE

        data = [
            label,
            f.get("revenue"),
            f.get("ebitda"),
            f"{round(f.get('ebitda_margin_pct') or 0, 1)}%",
            f.get("net_income"),
            f.get("free_cash_flow"),
        ]
        for i, val in enumerate(data):
            c = ws[f"{cols[i]}{row}"]
            c.value  = val
            c.font   = body_font(10)
            c.fill   = PatternFill("solid", start_color=bg)
            c.border = thin_border()
            if i > 0 and i != 3:
                c.number_format = dollar_fmt()
                c.alignment = Alignment(horizontal="right")
            elif i == 3:
                c.alignment = Alignment(horizontal="right")
            else:
                c.alignment = Alignment(indent=1)
        row += 1

    row += 1

    # Valuation
    _section_header(ws, row, "VALUATION", "A", "D")
    row += 1

    tgr           = assumptions.get("terminal_growth_rate_pct") or 3.0
    exit_multiple = valuation.get("exit_multiple_used") or 15.0

    val_rows = [
        (f"DCF — Gordon Growth ({tgr}% PGR)", valuation.get("ev_dcf"), valuation.get("price_dcf")),
        (f"Exit Multiple ({exit_multiple}x EBITDA)", valuation.get("ev_multiple"), valuation.get("price_multiple")),
        ("Blended Average", valuation.get("enterprise_value"), valuation.get("implied_price")),
    ]

    for label, ev, price in val_rows:
        is_blended = "Blended" in label
        bg = GREEN_BG if is_blended else WHITE

        ws[f"A{row}"].value = label
        ws[f"A{row}"].font  = body_font(10, bold=is_blended)
        ws[f"A{row}"].fill  = PatternFill("solid", start_color=bg)
        ws[f"A{row}"].border = thin_border()
        ws[f"A{row}"].alignment = Alignment(indent=1)

        ws[f"B{row}"].value = ev
        ws[f"B{row}"].font  = body_font(10, bold=is_blended, color=GREEN_TEXT if is_blended else BLACK)
        ws[f"B{row}"].number_format = dollar_fmt()
        ws[f"B{row}"].alignment = Alignment(horizontal="right")
        ws[f"B{row}"].fill  = PatternFill("solid", start_color=bg)
        ws[f"B{row}"].border = thin_border()

        ws[f"C{row}"].value = price
        ws[f"C{row}"].font  = body_font(10, bold=is_blended, color=GREEN_TEXT if is_blended else BLACK)
        ws[f"C{row}"].number_format = '"$"#,##0.00'
        ws[f"C{row}"].alignment = Alignment(horizontal="right")
        ws[f"C{row}"].fill  = PatternFill("solid", start_color=bg)
        ws[f"C{row}"].border = thin_border()

        ws[f"B{row-1}"].value if row > 5 else None
        row += 1

    # EV/EBITDA
    ws[f"A{row}"].value = "EV/EBITDA (Yr1 Blended)"
    ws[f"B{row}"].value = valuation.get("ev_ebitda")
    ws[f"B{row}"].number_format = mult_fmt()
    for col in ["A", "B"]:
        ws[f"{col}{row}"].font   = body_font(10)
        ws[f"{col}{row}"].border = thin_border()
    ws[f"A{row}"].alignment = Alignment(indent=1)
    ws[f"B{row}"].alignment = Alignment(horizontal="right")

     # Column headers for valuation
    hdr_row = row - len(val_rows) - 1
    for col, lbl in [("B", f"Enterprise Value {units_label}"), ("C", "Implied Share Price")]:
        try:
            c = ws[f"{col}{hdr_row}"]
            c.value     = lbl
            c.font      = header_font(9)
            c.fill      = PatternFill("solid", start_color=NAVY)
            c.alignment = Alignment(horizontal="center")
        except (AttributeError, TypeError):
            pass


def _build_income_sheet(wb, ticker, actuals, forecast, units_label):
    ws = wb.create_sheet("Income Statement")
    ws.column_dimensions["A"].width = 30

    # Title
    ws.merge_cells("A1:J1")
    t = ws["A1"]
    t.value     = f"Income Statement {units_label}"
    t.font      = header_font(12)
    t.fill      = PatternFill("solid", start_color=NAVY)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    all_periods = (
        [(a.get("label", ""), a, False) for a in actuals] +
        [(f.get("label", f"FY{f['forecast_year']}"), f, True) for f in forecast]
    )

    # Period headers
    for i, (label, _, is_fcast) in enumerate(all_periods):
        col = get_column_letter(i + 2)
        ws.column_dimensions[col].width = 14
        c = ws[f"{col}2"]
        c.value     = label
        c.font      = header_font(9)
        c.fill      = PatternFill("solid", start_color="FF2E4057" if is_fcast else NAVY)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.row_dimensions[2].height = 30

    line_items = [
        ("Revenue",          "revenue",           False),
        ("Gross Profit",     "gross_profit",       False),
        ("Gross Margin %",   "gross_margin_pct",   True),
        ("EBITDA",           "ebitda",             False),
        ("EBITDA Margin %",  "ebitda_margin_pct",  True),
        ("D&A",              "da",                 False),
        ("EBIT",             "ebit",               False),
        ("EBIT Margin %",    "ebit_margin_pct",    True),
        ("Interest Expense", "interest_expense",   False),
        ("Net Income",       "net_income",         False),
        ("Net Margin %",     "net_margin_pct",     True),
        ("Capex",            "capex",              False),
        ("Free Cash Flow",   "free_cash_flow",     False),
    ]

    for row_idx, (label, field, is_pct) in enumerate(line_items):
        excel_row = row_idx + 3
        ws.row_dimensions[excel_row].height = 16

        # Section breaks
        bg = LIGHT_BLUE if label in ("Revenue", "EBITDA", "EBIT", "Net Income") else WHITE

        lbl = ws[f"A{excel_row}"]
        lbl.value = label
        lbl.font  = body_font(10, bold=label in ("Revenue", "EBITDA", "EBIT", "Net Income", "Free Cash Flow"))
        lbl.fill  = PatternFill("solid", start_color=bg)
        lbl.border = thin_border()
        lbl.alignment = Alignment(indent=1)

        for i, (_, data, is_fcast) in enumerate(all_periods):
            col  = get_column_letter(i + 2)
            val  = data.get(field)
            cell = ws[f"{col}{excel_row}"]
            cell.value  = val
            cell.border = thin_border()
            cell.fill   = PatternFill("solid", start_color=GRAY_BG if is_fcast else WHITE)
            cell.alignment = Alignment(horizontal="right")

            if is_pct:
                cell.number_format = '0.0"%"'
                cell.font = body_font(10, color="FF666666")
            else:
                cell.number_format = '#,##0.0;(#,##0.0);"-"'
                cell.font = body_font(10, bold=label in ("Revenue","EBITDA","EBIT","Net Income","Free Cash Flow"))


def _build_assumptions_sheet(wb, ticker, assumptions, units_label):
    ws = wb.create_sheet("Assumptions")
    ws.column_dimensions["A"].width = 35
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 10
    ws.column_dimensions["D"].width = 10
    ws.column_dimensions["E"].width = 10
    ws.column_dimensions["F"].width = 10
    ws.column_dimensions["G"].width = 10

    ws.merge_cells("A1:G1")
    t = ws["A1"]
    t.value     = f"Model Assumptions — {ticker.upper()} (Edit in inputs/{ticker.upper()}/assumptions.xlsx)"
    t.font      = header_font(11)
    t.fill      = PatternFill("solid", start_color=NAVY)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    from model.assumptions_excel import ASSUMPTION_FIELDS
    sections = {}
    for field_key, label, section, fmt, default in ASSUMPTION_FIELDS:
        sections.setdefault(section, []).append((field_key, label, fmt))

    row = 3
    for section, fields in sections.items():
        _section_header(ws, row, section, "A", "G")
        row += 1
        for field_key, label, fmt in fields:
            val = assumptions.get(field_key)
            ws[f"A{row}"].value = label
            ws[f"A{row}"].font  = body_font(10)
            ws[f"A{row}"].alignment = Alignment(indent=2)
            ws[f"A{row}"].border = thin_border()

            ws[f"B{row}"].value = val
            ws[f"B{row}"].font  = body_font(10, color=BLUE_TEXT)
            ws[f"B{row}"].fill  = PatternFill("solid", start_color=YELLOW)
            ws[f"B{row}"].border = thin_border()
            ws[f"B{row}"].alignment = Alignment(horizontal="right")
            if fmt == "pct":
                ws[f"B{row}"].number_format = '0.0"%"'
            else:
                ws[f"B{row}"].number_format = '#,##0.0'
            row += 1


def _build_changes_sheet(wb, changes):
    ws = wb.create_sheet("AI Change Log")
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 12
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 10
    ws.column_dimensions["E"].width = 40
    ws.column_dimensions["F"].width = 35
    ws.column_dimensions["G"].width = 14
    ws.column_dimensions["H"].width = 18

    ws.merge_cells("A1:H1")
    t = ws["A1"]
    t.value     = "AI Assumption Change Log"
    t.font      = header_font(12)
    t.fill      = PatternFill("solid", start_color=NAVY)
    t.alignment = Alignment(horizontal="center")
    ws.row_dimensions[1].height = 22

    headers = ["Field", "Old Value", "New Value", "Direction", "Rationale", "Citation", "Driven By", "Changed At"]
    cols    = ["A", "B", "C", "D", "E", "F", "G", "H"]
    for i, h in enumerate(headers):
        c = ws[f"{cols[i]}2"]
        c.value     = h
        c.font      = header_font(10)
        c.fill      = PatternFill("solid", start_color=NAVY)
        c.alignment = Alignment(horizontal="center")

    for row_idx, change in enumerate(changes):
        excel_row = row_idx + 3
        direction = change.get("direction", "")
        bg = "FFE2EFDA" if direction == "up" else ("FFFCE4D6" if direction == "down" else WHITE)

        data = [
            change.get("field_name"),
            change.get("old_value"),
            change.get("new_value"),
            direction,
            change.get("rationale"),
            change.get("citation"),
            change.get("driven_by"),
            change.get("changed_at", "")[:16] if change.get("changed_at") else "",
        ]
        for i, val in enumerate(data):
            c = ws[f"{cols[i]}{excel_row}"]
            c.value  = val
            c.font   = body_font(9)
            c.fill   = PatternFill("solid", start_color=bg)
            c.border = thin_border()
            c.alignment = Alignment(wrap_text=True, vertical="top",
                                    horizontal="right" if i in (1, 2) else "left",
                                    indent=0 if i in (1, 2) else 1)
            if i in (1, 2) and val is not None:
                c.number_format = '#,##0.0'
        ws.row_dimensions[excel_row].height = 20


# =============================================================================
# Helpers
# =============================================================================

def _section_header(ws, row, title, col_start, col_end):
    ws.merge_cells(f"{col_start}{row}:{col_end}{row}")
    c = ws[f"{col_start}{row}"]
    c.value     = title
    c.font      = Font(name="Arial", bold=True, size=10, color=BLACK)
    c.fill      = PatternFill("solid", start_color=LIGHT_BLUE)
    c.alignment = Alignment(horizontal="left", indent=1)
    ws.row_dimensions[row].height = 18


def _build_balance_sheet_output(wb, ticker, actuals, units_label):
    ws = wb.create_sheet("Balance Sheet")
    ws.column_dimensions["A"].width = 30
    for i in range(len(actuals)):
        ws.column_dimensions[get_column_letter(i + 2)].width = 14

    ws.merge_cells(f"A1:{get_column_letter(len(actuals)+1)}1")
    t = ws["A1"]
    t.value     = f"Balance Sheet {units_label}"
    t.font      = header_font(12)
    t.fill      = PatternFill("solid", start_color=NAVY)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    # Period headers
    for i, a in enumerate(actuals):
        col = get_column_letter(i + 2)
        c   = ws[f"{col}2"]
        c.value     = str(a.get("label", ""))[:20]
        c.font      = header_font(9)
        c.fill      = PatternFill("solid", start_color=NAVY)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.row_dimensions[2].height = 30

    line_items = [
        ("ASSETS",                  None,                   "section"),
        ("Cash & Equivalents",      "cash",                 False),
        ("Accounts Receivable",     "accounts_receivable",  False),
        ("Inventory",               "inventory",            False),
        ("Total Current Assets",    "total_current_assets", True),
        ("PP&E Net",                "ppe_net",              False),
        ("Goodwill",                "goodwill",             False),
        ("Intangibles",             "intangibles",          False),
        ("Total Assets",            "total_assets",         True),
        ("LIABILITIES",             None,                   "section"),
        ("Accounts Payable",        "accounts_payable",     False),
        ("Short-Term Debt",         "short_term_debt",      False),
        ("Total Current Liab.",     "total_current_liab",   True),
        ("Long-Term Debt",          "long_term_debt",       False),
        ("Total Liabilities",       "total_liabilities",    True),
        ("EQUITY",                  None,                   "section"),
        ("Retained Earnings",       "retained_earnings",    False),
        ("Total Equity",            "total_equity",         True),
    ]

    row = 3
    for label, field, style in line_items:
        if style == "section":
            ws.merge_cells(f"A{row}:{get_column_letter(len(actuals)+1)}{row}")
            c = ws[f"A{row}"]
            c.value     = label
            c.font      = Font(name="Arial", bold=True, size=10)
            c.fill      = PatternFill("solid", start_color=LIGHT_BLUE)
            c.alignment = Alignment(indent=1)
            row += 1
            continue

        is_bold = bool(style)
        lbl = ws[f"A{row}"]
        lbl.value     = label
        lbl.font      = body_font(10, bold=is_bold)
        lbl.border    = thin_border()
        lbl.alignment = Alignment(indent=1 if not is_bold else 0)

        for i, a in enumerate(actuals):
            col  = get_column_letter(i + 2)
            cell = ws[f"{col}{row}"]
            cell.value          = a.get(field)
            cell.font           = body_font(10, bold=is_bold)
            cell.border         = thin_border()
            cell.alignment      = Alignment(horizontal="right")
            cell.number_format  = '#,##0.0;(#,##0.0);"-"'
            if is_bold:
                cell.fill = PatternFill("solid", start_color=LIGHT_BLUE)

        row += 1


def _build_cashflow_output(wb, ticker, actuals, units_label):
    ws = wb.create_sheet("Cash Flow")
    ws.column_dimensions["A"].width = 30
    for i in range(len(actuals)):
        ws.column_dimensions[get_column_letter(i + 2)].width = 14

    ws.merge_cells(f"A1:{get_column_letter(len(actuals)+1)}1")
    t = ws["A1"]
    t.value     = f"Cash Flow Statement {units_label}"
    t.font      = header_font(12)
    t.fill      = PatternFill("solid", start_color=NAVY)
    t.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 22

    for i, a in enumerate(actuals):
        col = get_column_letter(i + 2)
        c   = ws[f"{col}2"]
        c.value     = str(a.get("label", ""))[:20]
        c.font      = header_font(9)
        c.fill      = PatternFill("solid", start_color=NAVY)
        c.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.row_dimensions[2].height = 30

    line_items = [
        ("OPERATING",               None,               "section"),
        ("D&A Addback",             "da_addback",       False),
        ("Stock Compensation",      "stock_comp",       False),
        ("Cash from Operations",    "cfo",              True),
        ("INVESTING",               None,               "section"),
        ("Capital Expenditures",    "capex",            False),
        ("Cash from Investing",     "cfi",              True),
        ("FINANCING",               None,               "section"),
        ("Dividends Paid",          "dividends",        False),
        ("Share Buybacks",          "buybacks",         False),
        ("Cash from Financing",     "cff",              True),
        ("SUMMARY",                 None,               "section"),
        ("Free Cash Flow",          "free_cash_flow",   True),
        ("Net Change in Cash",      "net_change_in_cash", False),
    ]

    row = 3
    for label, field, style in line_items:
        if style == "section":
            ws.merge_cells(f"A{row}:{get_column_letter(len(actuals)+1)}{row}")
            c = ws[f"A{row}"]
            c.value     = label
            c.font      = Font(name="Arial", bold=True, size=10)
            c.fill      = PatternFill("solid", start_color=LIGHT_BLUE)
            c.alignment = Alignment(indent=1)
            row += 1
            continue

        is_bold    = bool(style)
        is_outflow = field in ("capex", "dividends", "buybacks")

        lbl = ws[f"A{row}"]
        lbl.value     = label
        lbl.font      = body_font(10, bold=is_bold)
        lbl.border    = thin_border()
        lbl.alignment = Alignment(indent=1 if not is_bold else 0)

        for i, a in enumerate(actuals):
            col  = get_column_letter(i + 2)
            val  = a.get(field)
            cell = ws[f"{col}{row}"]

            if is_outflow and val is not None and val > 0:
                val = -val

            cell.value         = val
            cell.font          = body_font(10, bold=is_bold,
                                           color=RED_TEXT if is_outflow else BLACK)
            cell.border        = thin_border()
            cell.alignment     = Alignment(horizontal="right")
            cell.number_format = '#,##0.0;(#,##0.0);"-"'
            if is_bold:
                cell.fill = PatternFill("solid", start_color=GREEN_BG)

        row += 1


def _get_company_id(conn, ticker):
    row = conn.execute("SELECT id FROM companies WHERE ticker=?", (ticker.upper(),)).fetchone()
    if not row:
        raise ValueError(f"Company '{ticker}' not in DB.")
    return row["id"]

"""
model/assumptions_excel.py
--------------------------
Reads/writes the per-company Excel assumptions file.
Located at: inputs/TICKER/assumptions.xlsx

Auto-detects changes every time the model runs.
Creates the file from DB if it doesn't exist.
"""

from pathlib import Path
from datetime import datetime
from typing import Optional
import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

from db.init_db import get_conn


# Color palette (industry standard)
BLUE   = "FF0000FF"   # hardcoded inputs
BLACK  = "FF000000"   # formulas / labels
GREEN  = "FF008000"   # linked values
YELLOW = "FFFFFF00"   # cells needing attention
HEADER_BG = "FF1F3864"  # dark navy header
HEADER_FG = "FFFFFFFF"  # white text
SECTION_BG = "FFD6E4F7"  # light blue section header
INPUT_BG   = "FFFFF9C4"  # light yellow input cells


ASSUMPTION_FIELDS = [
    # (field_key, label, section, format, default)
    # Revenue
    ("revenue_growth_yr1_pct",   "Revenue Growth Year 1 (%)",   "REVENUE GROWTH",   "pct",  10.0),
    ("revenue_growth_yr2_pct",   "Revenue Growth Year 2 (%)",   "REVENUE GROWTH",   "pct",   9.0),
    ("revenue_growth_yr3_pct",   "Revenue Growth Year 3 (%)",   "REVENUE GROWTH",   "pct",   8.0),
    ("revenue_growth_yr4_pct",   "Revenue Growth Year 4 (%)",   "REVENUE GROWTH",   "pct",   7.0),
    ("revenue_growth_yr5_pct",   "Revenue Growth Year 5 (%)",   "REVENUE GROWTH",   "pct",   6.0),
    # Gross margin
    ("gross_margin_yr1_pct",     "Gross Margin Year 1 (%)",     "MARGINS",          "pct",  55.0),
    ("gross_margin_yr2_pct",     "Gross Margin Year 2 (%)",     "MARGINS",          "pct",  55.5),
    ("gross_margin_yr3_pct",     "Gross Margin Year 3 (%)",     "MARGINS",          "pct",  56.0),
    ("gross_margin_yr4_pct",     "Gross Margin Year 4 (%)",     "MARGINS",          "pct",  56.5),
    ("gross_margin_yr5_pct",     "Gross Margin Year 5 (%)",     "MARGINS",          "pct",  57.0),
    # EBITDA margin
    ("ebitda_margin_yr1_pct",    "EBITDA Margin Year 1 (%)",    "MARGINS",          "pct",  18.0),
    ("ebitda_margin_yr2_pct",    "EBITDA Margin Year 2 (%)",    "MARGINS",          "pct",  18.5),
    ("ebitda_margin_yr3_pct",    "EBITDA Margin Year 3 (%)",    "MARGINS",          "pct",  19.0),
    ("ebitda_margin_yr4_pct",    "EBITDA Margin Year 4 (%)",    "MARGINS",          "pct",  19.5),
    ("ebitda_margin_yr5_pct",    "EBITDA Margin Year 5 (%)",    "MARGINS",          "pct",  20.0),
    # Opex
    ("sga_pct_of_revenue",       "SG&A % of Revenue",           "OPEX",             "pct",  22.0),
    ("rd_pct_of_revenue",        "R&D % of Revenue",            "OPEX",             "pct",   8.0),
    ("da_pct_of_revenue",        "D&A % of Revenue",            "OPEX",             "pct",   4.5),
    # Capex
    ("capex_yr1",                "Capex Year 1",                "CAPEX",            "num",  50.0),
    ("capex_yr2",                "Capex Year 2",                "CAPEX",            "num",  52.0),
    ("capex_yr3",                "Capex Year 3",                "CAPEX",            "num",  54.0),
    ("capex_yr4",                "Capex Year 4",                "CAPEX",            "num",  56.0),
    ("capex_yr5",                "Capex Year 5",                "CAPEX",            "num",  58.0),
    # Working capital & debt
    ("nwc_pct_of_revenue",       "NWC % of Revenue",            "BALANCE SHEET",    "pct",   8.0),
    ("net_debt_assumed",         "Net Debt",                    "BALANCE SHEET",    "num",   0.0),
    ("interest_expense_pct",     "Interest Rate on Debt (%)",   "BALANCE SHEET",    "pct",   4.0),
    # Tax & shares
    ("tax_rate_pct",             "Tax Rate (%)",                "OTHER",            "pct",  21.0),
    ("shares_diluted_mm",        "Diluted Shares (millions)",   "OTHER",            "num", 100.0),
    # Valuation
    ("wacc_pct",                 "WACC (%)",                    "VALUATION",        "pct",   9.5),
    ("terminal_growth_rate_pct", "Perpetuity Growth Rate (%)",  "VALUATION",        "pct",   3.0),
    ("exit_multiple",            "EV/EBITDA Exit Multiple (x)", "VALUATION",        "num",  15.0),
    # Guidance (set by AI — shown for reference)
    ("revenue_guidance_low",     "Revenue Guidance Low",        "AI GUIDANCE",      "num",   None),
    ("revenue_guidance_high",    "Revenue Guidance High",       "AI GUIDANCE",      "num",   None),
    ("ebitda_guidance_low",      "EBITDA Guidance Low",         "AI GUIDANCE",      "num",   None),
    ("ebitda_guidance_high",     "EBITDA Guidance High",        "AI GUIDANCE",      "num",   None),
    ("gross_margin_guidance_low","Gross Margin Guidance Low (%)", "AI GUIDANCE",    "pct",   None),
    ("gross_margin_guidance_high","Gross Margin Guidance High (%)","AI GUIDANCE",   "pct",   None),
    ("capex_guidance_low",       "Capex Guidance Low",          "AI GUIDANCE",      "num",   None),
    ("capex_guidance_high",      "Capex Guidance High",         "AI GUIDANCE",      "num",   None),
    # Metadata
    ("fiscal_year_end_month",    "Fiscal Year End Month (1-12)","OTHER",            "num",  12),
    ("base_year",                "Base Year",                   "OTHER",            "num",  2025),
]


def get_assumptions_path(ticker: str) -> Path:
    return Path(f"inputs/{ticker.upper()}/assumptions.xlsx")


def create_assumptions_excel(ticker: str, db_path: Optional[Path] = None) -> Path:
    """Create the assumptions Excel file from DB values (or defaults if not seeded)."""
    db_path = db_path or Path("db/financial_model.db")
    conn    = get_conn(db_path)

    company = conn.execute(
        "SELECT * FROM companies WHERE ticker=?", (ticker.upper(),)
    ).fetchone()
    if not company:
        raise ValueError(f"Company {ticker} not in DB. Run ETL first.")

    db_row = conn.execute(
        "SELECT * FROM assumptions WHERE company_id=? AND scenario='base'",
        (company["id"],)
    ).fetchone()
    db_vals = dict(db_row) if db_row else {}
    conn.close()

    path = get_assumptions_path(ticker)
    path.parent.mkdir(parents=True, exist_ok=True)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Assumptions"

    # Column widths
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 18
    ws.column_dimensions["C"].width = 40

    # Title
    ws.merge_cells("A1:C1")
    title = ws["A1"]
    title.value = f"{company['name']} ({ticker.upper()}) — Model Assumptions"
    title.font      = Font(name="Arial", bold=True, size=13, color=HEADER_FG)
    title.fill      = PatternFill("solid", start_color=HEADER_BG)
    title.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    ws["A2"].value = f"Last updated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    ws["A2"].font  = Font(name="Arial", size=9, italic=True, color="FF666666")
    ws["A3"].value = "Blue = editable inputs | Yellow = AI-updated guidance | Edit values in column B and save"
    ws["A3"].font  = Font(name="Arial", size=9, italic=True, color="FF444444")

    row = 5
    current_section = None

    for field_key, label, section, fmt, default in ASSUMPTION_FIELDS:
        # Section header
        if section != current_section:
            current_section = section
            ws.merge_cells(f"A{row}:C{row}")
            cell = ws[f"A{row}"]
            cell.value     = section
            cell.font      = Font(name="Arial", bold=True, size=10, color=BLACK)
            cell.fill      = PatternFill("solid", start_color=SECTION_BG)
            cell.alignment = Alignment(horizontal="left", indent=1)
            row += 1

        # Label
        lbl = ws[f"A{row}"]
        lbl.value     = label
        lbl.font      = Font(name="Arial", size=10)
        lbl.alignment = Alignment(indent=2)

        # Value
        val_cell = ws[f"B{row}"]
        db_val   = db_vals.get(field_key)
        val      = db_val if db_val is not None else default

        if val is not None:
            val_cell.value = val
        else:
            val_cell.value = ""

        # Formatting
        is_guidance = section == "AI GUIDANCE"
        val_cell.fill = PatternFill("solid", start_color=("FFEAF4FB" if is_guidance else INPUT_BG))
        val_cell.font = Font(name="Arial", size=10,
                             color=("FF008000" if is_guidance else BLUE))
        val_cell.alignment = Alignment(horizontal="right")

        if fmt == "pct":
            val_cell.number_format = '0.0"%"'
        else:
            val_cell.number_format = '#,##0.0'

        # Key reference
        key_cell = ws[f"C{row}"]
        key_cell.value     = f"key: {field_key}"
        key_cell.font      = Font(name="Arial", size=8, color="FF999999", italic=True)
        key_cell.alignment = Alignment(horizontal="left", indent=1)

        # Border
        thin = Side(style="thin", color="FFDDDDDD")
        for col in ["A", "B", "C"]:
            ws[f"{col}{row}"].border = Border(bottom=thin)

        row += 1

    # Notes section
    row += 1
    ws[f"A{row}"].value = "ANALYST NOTES"
    ws[f"A{row}"].font  = Font(name="Arial", bold=True, size=10)
    ws[f"A{row}"].fill  = PatternFill("solid", start_color=SECTION_BG)
    ws.merge_cells(f"A{row}:C{row}")
    row += 1
    ws.merge_cells(f"A{row}:C{row+4}")
    notes_cell = ws[f"A{row}"]
    notes_cell.value     = db_vals.get("notes") or ""
    notes_cell.alignment = Alignment(wrap_text=True, vertical="top")
    notes_cell.font      = Font(name="Arial", size=10)
    notes_cell.fill      = PatternFill("solid", start_color=INPUT_BG)

    wb.save(path)
    print(f"[OK] Assumptions file created: {path}")
    return path


def read_assumptions_excel(ticker: str) -> dict:
    """Read assumptions from Excel file and return as dict."""
    path = get_assumptions_path(ticker)
    if not path.exists():
        return {}

    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active

    result = {}
    key_to_field = {f[0]: f for f in ASSUMPTION_FIELDS}

    for row in ws.iter_rows(values_only=False):
        if len(row) < 3:
            continue
        key_cell = row[2]
        val_cell = row[1]
        if not key_cell.value or not isinstance(key_cell.value, str):
            continue
        if not key_cell.value.startswith("key: "):
            continue

        field_key = key_cell.value.replace("key: ", "").strip()
        val = val_cell.value

        if val is not None and val != "":
            try:
                result[field_key] = float(val)
            except (ValueError, TypeError):
                pass

    # Read notes
    for row in ws.iter_rows():
        for cell in row:
            if cell.value == "ANALYST NOTES":
                notes_row = cell.row + 1
                notes_cell = ws.cell(row=notes_row, column=1)
                if notes_cell.value:
                    result["notes"] = str(notes_cell.value)
                break

    wb.close()
    return result


def sync_excel_to_db(ticker: str, db_path: Optional[Path] = None) -> dict:
    """
    Read assumptions Excel file and sync any changes to the DB.
    Called automatically every time the model runs.
    Returns the assumptions dict.
    """
    db_path = db_path or Path("db/financial_model.db")
    path    = get_assumptions_path(ticker)

    if not path.exists():
        # Create the file from DB
        create_assumptions_excel(ticker, db_path)

    excel_vals = read_assumptions_excel(ticker)
    if not excel_vals:
        return {}

    conn       = get_conn(db_path)
    company_id = conn.execute(
        "SELECT id FROM companies WHERE ticker=?", (ticker.upper(),)
    ).fetchone()["id"]

    # Get valid columns
    valid_cols = set(
        r[1] for r in conn.execute("PRAGMA table_info(assumptions)").fetchall()
    )

    # Get current DB values
    db_row = conn.execute(
        "SELECT * FROM assumptions WHERE company_id=? AND scenario='base'",
        (company_id,)
    ).fetchone()
    db_vals = dict(db_row) if db_row else {}

    # Find changed fields
    changed = {}
    for field, val in excel_vals.items():
        if field not in valid_cols:
            continue
        if field == "notes":
            continue
        db_val = db_vals.get(field)
        if db_val is None or abs(float(db_val) - float(val)) > 0.001:
            changed[field] = val

    if changed:
        set_clause = ", ".join([f"{k}=?" for k in changed.keys()])
        conn.execute(
            f"UPDATE assumptions SET {set_clause}, updated_at=CURRENT_TIMESTAMP, updated_by='excel' "
            f"WHERE company_id=? AND scenario='base'",
            list(changed.values()) + [company_id]
        )
        conn.commit()
        if changed:
            print(f"[Excel] Synced {len(changed)} assumption changes from Excel for {ticker}")

    # Update notes
    if "notes" in excel_vals and excel_vals["notes"] != db_vals.get("notes"):
        conn.execute(
            "UPDATE assumptions SET notes=? WHERE company_id=? AND scenario='base'",
            (excel_vals["notes"], company_id)
        )
        conn.commit()

    conn.close()

    # Return merged assumptions
    return {**db_vals, **excel_vals}

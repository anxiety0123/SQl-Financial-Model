"""
Financial Model — main CLI
==========================

QUICK START (any company):
  python main.py init
  python main.py capitaliq --ticker NVDA          # loads inputs/NVDA/financials.xls
  python main.py seed      --ticker NVDA          # seeds assumptions + creates Excel file
  python main.py model     --ticker NVDA          # runs forecast, outputs Excel

UPDATE FROM 10-Q:
  python main.py update --ticker NVDA             # reads inputs/NVDA/10q.pdf

RUN ALL COMPANIES:
  python main.py model --all

MANUAL ASSUMPTION EDITS:
  Edit inputs/TICKER/assumptions.xlsx, save, then run:
  python main.py model --ticker NVDA              # auto-detects changes
"""

import argparse
import sys
from pathlib import Path


# =============================================================================
# Commands
# =============================================================================

def cmd_init(args):
    from db.init_db import init_db
    init_db()


def cmd_load(args):
    from etl.manual_load import load_manual
    path = Path(args.file)
    if not path.exists():
        print(f"[ERROR] File not found: {path}"); sys.exit(1)
    load_manual(path)


def cmd_capitaliq(args):
    from etl.capitaliq import import_capitaliq
    ticker = args.ticker.upper()
    folder = Path(f"inputs/{ticker}")

    # Check for two-file approach first
    annual_path    = None
    quarterly_path = None

    for ext in ["xls", "xlsx"]:
        a = folder / f"financials_annual.{ext}"
        q = folder / f"financials_quarterly.{ext}"
        if a.exists(): annual_path    = a
        if q.exists(): quarterly_path = q

    if annual_path or quarterly_path:
        print(f"[CapIQ] Two-file mode: annual={annual_path}, quarterly={quarterly_path}")
        import_capitaliq(
            ticker=ticker,
            annual_path=annual_path,
            quarterly_path=quarterly_path,
            years=args.years or 8,
        )
        return

    # Fall back to single file
    if args.file:
        file_path = Path(args.file)
    else:
        found = None
        for ext in ["xls", "xlsx"]:
            for name in ["financials", "financial", "Financials"]:
                candidate = folder / f"{name}.{ext}"
                if candidate.exists():
                    found = candidate
                    break
            if found: break
        if not found:
            print(f"[ERROR] No financials file found in inputs/{ticker}/")
            print(f"        Use: inputs/{ticker}/financials_annual.xls + financials_quarterly.xls")
            print(f"        Or:  inputs/{ticker}/financials.xls (single file)")
            sys.exit(1)
        file_path = found
    import_capitaliq(ticker=ticker, file_path=file_path, years=args.years or 8)


def cmd_factset(args):
    from etl.factset_excel import import_factset_excel
    ticker = args.ticker.upper()
    if args.income:
        income_path   = Path(args.income)
        balance_path  = Path(args.balance)
        cashflow_path = Path(args.cashflow)
    else:
        folder        = Path(f"inputs/{ticker}")
        income_path   = folder / "income.xlsx"
        balance_path  = folder / "balance.xlsx"
        cashflow_path = folder / "cashflow.xlsx"
    import_factset_excel(
        ticker=ticker,
        income_path=income_path,
        balance_path=balance_path,
        cashflow_path=cashflow_path,
        years=args.years or 6,
    )


def cmd_seed(args):
    from model.assumptions import seed_assumptions
    seed_assumptions(ticker=args.ticker, scenario=args.scenario or "base")
    print(f"\n[OK] Edit assumptions at: inputs/{args.ticker.upper()}/assumptions.xlsx")
    print(f"     Then run: python main.py model --ticker {args.ticker.upper()}")


def cmd_model(args):
    from model.forecast import run_forecast
    from model.excel_output import generate_excel

    tickers = []
    if getattr(args, "all", False):
        from db.init_db import get_conn
        conn    = get_conn()
        rows    = conn.execute("SELECT ticker FROM companies ORDER BY ticker").fetchall()
        tickers = [r["ticker"] for r in rows]
        conn.close()
    else:
        tickers = [args.ticker.upper()]

    for ticker in tickers:
        scenario = getattr(args, "scenario", None) or "base"
        print(f"\nRunning {scenario} forecast for {ticker}...")
        try:
            forecast_rows, valuation = run_forecast(ticker=ticker, scenario=scenario)
            _print_forecast(ticker, scenario, forecast_rows, valuation)
            generate_excel(ticker, scenario)
            print(f"[OK] outputs/{ticker}/model.xlsx updated")
        except Exception as e:
            print(f"[ERROR] {ticker}: {e}")


def cmd_update(args):
    from ai.updater import update_from_source
    from model.forecast import run_forecast
    from model.excel_output import generate_excel

    ticker = args.ticker.upper()

    if args.tenk:
        path = Path(args.tenk)
    else:
        candidates = [
            Path(f"inputs/{ticker}/10q.pdf"),
            Path(f"inputs/{ticker}/10k.pdf"),
            Path(f"inputs/{ticker}/10q.txt"),
            Path(f"inputs/{ticker}/10k.txt"),
        ]
        path = next((p for p in candidates if p.exists()), None)
        if not path:
            print(f"[ERROR] No 10-Q/10-K found in inputs/{ticker}/")
            print(f"        Place file as inputs/{ticker}/10q.pdf")
            sys.exit(1)

    update_from_source(
        ticker=ticker,
        source_path=path,
        scenario=args.scenario or "base",
        backend=args.backend or "ollama",
        backend_config={"model": args.llm_model} if args.llm_model else {},
        focus=args.focus,
        analyst_notes=args.notes,
        verbose=args.verbose,
    )

    print(f"\nRe-running model with updated assumptions...")
    forecast_rows, valuation = run_forecast(ticker=ticker, scenario=args.scenario or "base")
    _print_forecast(ticker, args.scenario or "base", forecast_rows, valuation)
    generate_excel(ticker, args.scenario or "base")
    print(f"[OK] outputs/{ticker}/model.xlsx updated")


def cmd_query(args):
    from db.init_db import get_conn
    conn = get_conn()
    ticker = args.ticker.upper()

    print(f"\n{'='*70}")
    print(f"  DATABASE SUMMARY — {ticker}")
    print(f"{'='*70}")

    rows = conn.execute("""
        SELECT p.label, i.revenue, i.gross_margin_pct, i.ebitda_margin_pct,
               i.net_income, cf.free_cash_flow, cf.capex
        FROM income_statement i
        JOIN periods p ON p.id=i.period_id
        JOIN companies c ON c.id=i.company_id
        LEFT JOIN cash_flow cf ON cf.company_id=i.company_id AND cf.period_id=i.period_id
        WHERE c.ticker=? AND p.is_actual=1
        ORDER BY p.end_date ASC
    """, (ticker,)).fetchall()

    if rows:
        units_row = conn.execute("SELECT units FROM companies WHERE ticker=?", (ticker,)).fetchone()
        units = units_row["units"] if units_row else "millions"
        unit_label = "B" if units == "billions" else "M"
        print(f"\n  ACTUALS")
        print(f"  {'Period':<32} {'Revenue':>10} {'GM%':>7} {'EBITDA%':>9} {'Net Inc':>10} {'FCF':>10}")
        print(f"  {'-'*78}")
        for r in rows:
            print(f"  {str(r['label'])[:32]:<32} "
                  f"{_fmt(r['revenue'], unit_label):>10} "
                  f"{_fmt_pct(r['gross_margin_pct']):>7} "
                  f"{_fmt_pct(r['ebitda_margin_pct']):>9} "
                  f"{_fmt(r['net_income'], unit_label):>10} "
                  f"{_fmt(r['free_cash_flow'], unit_label):>10}")

    frows = conn.execute("""
        SELECT f.forecast_year, f.label, f.scenario, f.revenue, f.ebitda,
               f.ebitda_margin_pct, f.net_income, f.free_cash_flow, f.is_partial
        FROM forecast f JOIN companies c ON c.id=f.company_id
        WHERE c.ticker=? ORDER BY f.scenario, f.forecast_year
    """, (ticker,)).fetchall()

    if frows:
        print(f"\n  FORECAST")
        print(f"  {'Period':<32} {'Scenario':<8} {'Revenue':>10} {'EBITDA%':>9} {'FCF':>10}")
        print(f"  {'-'*74}")
        for r in frows:
            marker = "*" if r["is_partial"] else " "
            print(f"  {marker}{str(r['label'] or r['forecast_year'])[:31]:<31} "
                  f"{r['scenario']:<8} {_fmt(r['revenue'], unit_label):>10} "
                  f"{_fmt_pct(r['ebitda_margin_pct']):>9} "
                  f"{_fmt(r['free_cash_flow'], unit_label):>10}")

    vrows = conn.execute("""
        SELECT v.scenario, v.enterprise_value, v.equity_value,
               v.implied_price, v.ev_ebitda, v.price_dcf, v.price_multiple
        FROM valuation v JOIN companies c ON c.id=v.company_id WHERE c.ticker=?
    """, (ticker,)).fetchall()

    if vrows:
        print(f"\n  VALUATION")
        print(f"  {'Scenario':<10} {'EV':>14} {'Equity':>14} {'Price (DCF)':>12} {'Price (Mult)':>13} {'EV/EBITDA':>10}")
        print(f"  {'-'*76}")
        for r in vrows:
            print(f"  {r['scenario']:<10} {_fmt(r['enterprise_value'], unit_label):>14} "
                  f"{_fmt(r['equity_value'], unit_label):>14} "
                  f"{_fmt_price(r['price_dcf']):>12} "
                  f"{_fmt_price(r['price_multiple']):>13} "
                  f"{_fmt_x(r['ev_ebitda']):>10}")
    print()
    conn.close()


def cmd_companies(args):
    from db.init_db import get_conn
    conn = get_conn()
    rows = conn.execute("SELECT ticker, name, units, fiscal_year_end FROM companies ORDER BY ticker").fetchall()
    print(f"\n  {'Ticker':<8} {'Name':<40} {'Units':<12} {'FY End'}")
    print(f"  {'-'*70}")
    for r in rows:
        print(f"  {r['ticker']:<8} {r['name'][:40]:<40} {r['units']:<12} {r['fiscal_year_end']}")
    print(f"\n  {len(rows)} companies in database\n")
    conn.close()


# =============================================================================
# Output helpers
# =============================================================================

def _print_forecast(ticker, scenario, rows, valuation):
    from db.init_db import get_conn
    conn  = get_conn()
    arow  = conn.execute("""
        SELECT a.wacc_pct, a.terminal_growth_rate_pct, c.units
        FROM assumptions a JOIN companies c ON c.id=a.company_id
        WHERE c.ticker=? AND a.scenario=?
    """, (ticker.upper(), scenario)).fetchone()
    tgr   = arow["terminal_growth_rate_pct"] if arow else 3.0
    units = arow["units"] if arow and arow["units"] else "millions"
    conn.close()

    unit_label = "B" if units == "billions" else "M"

    C_YELLOW = "\033[93m"; C_GREEN = "\033[92m"
    C_RED    = "\033[91m"; C_GRAY  = "\033[90m"
    C_BOLD   = "\033[1m";  C_RESET = "\033[0m"

    print(f"\n{C_BOLD}{'='*80}{C_RESET}")
    print(f"{C_BOLD}  FORECAST — {ticker.upper()} / {scenario.upper()}{C_RESET}")
    print(f"{C_BOLD}{'='*80}{C_RESET}")
    print(f"\n  {'Period':<32} {'Revenue':>10} {'GM%':>6} {'EBITDA':>10} {'EBITDA%':>8} {'Net Inc':>10} {'FCF':>10}")
    print(f"  {'-'*88}")

    for r in rows:
        rev    = r.get("revenue", 0) or 0
        ebitda = r.get("ebitda", 0) or 0
        label  = r.get("label") or str(r["forecast_year"])
        marker = f"{C_YELLOW}*{C_RESET}" if r.get("is_partial") else " "
        gm_pct = r.get("gross_margin_pct") or 0
        eb_pct = r.get("ebitda_margin_pct") or (round(ebitda/rev*100, 1) if rev else 0)

        print(f"  {marker}{label:<31} "
              f"{_fmt(rev, unit_label):>10} "
              f"{_fmt_pct(gm_pct):>6} "
              f"{_fmt(ebitda, unit_label):>10} "
              f"{_fmt_pct(eb_pct):>8} "
              f"{_fmt(r.get('net_income'), unit_label):>10} "
              f"{_fmt(r.get('free_cash_flow'), unit_label):>10}")

    print(f"  {C_GRAY}* = partial year (actuals + forecast){C_RESET}")

    if valuation:
        exit_m = valuation.get("exit_multiple_used") or 15.0
        print(f"\n  {C_BOLD}VALUATION{C_RESET}")
        print(f"  {'─'*60}")
        print(f"  {'Method':<32} {'EV':>12}  {'Implied Price':>14}")
        print(f"  {'─'*60}")
        print(f"  {'DCF (Gordon Growth ' + str(round(tgr,1)) + '% PGR)':<32} "
              f"{_fmt(valuation.get('ev_dcf'), unit_label):>12}  "
              f"{C_GREEN}{_fmt_price(valuation.get('price_dcf')):>14}{C_RESET}")
        print(f"  {'Exit Multiple (' + str(exit_m) + 'x EBITDA)':<32} "
              f"{_fmt(valuation.get('ev_multiple'), unit_label):>12}  "
              f"{C_GREEN}{_fmt_price(valuation.get('price_multiple')):>14}{C_RESET}")
        print(f"  {'─'*60}")
        print(f"  {C_BOLD}{'Blended Average':<32}{C_RESET} "
              f"{C_GREEN}{_fmt(valuation.get('enterprise_value'), unit_label):>12}  "
              f"{_fmt_price(valuation.get('implied_price')):>14}{C_RESET}")
        print(f"  {'─'*60}")
        if valuation.get("ev_ebitda"):
            print(f"  EV/EBITDA (Yr1):  {_fmt_x(valuation.get('ev_ebitda'))}")
    print()


def _fmt(v, unit="M") -> str:
    if v is None: return "—"
    return f"${v:,.1f}{unit}"

def _fmt_pct(v) -> str:
    if v is None: return "—"
    return f"{v:.1f}%"

def _fmt_price(v) -> str:
    if v is None: return "—"
    return f"${v:.2f}"

def _fmt_x(v) -> str:
    if v is None: return "—"
    return f"{v:.1f}x"


# =============================================================================
# CLI
# =============================================================================

def main():
    parser = argparse.ArgumentParser(
        description="SQL-native financial model",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    sub = parser.add_subparsers(dest="command")

    sub.add_parser("init", help="Initialize the SQLite database")

    p = sub.add_parser("load", help="Load 3 statements from JSON file")
    p.add_argument("--ticker", required=True)
    p.add_argument("--file", default="inputs/manual_data.json")

    p = sub.add_parser("capitaliq", help="Import Capital IQ Excel file (all tabs)")
    p.add_argument("--ticker", required=True)
    p.add_argument("--file",  default=None, help="Path to file (default: inputs/TICKER/financials.xls)")
    p.add_argument("--years", type=int, default=8)

    p = sub.add_parser("factset", help="Import 3 FactSet Excel files")
    p.add_argument("--ticker",   required=True)
    p.add_argument("--income",   default=None)
    p.add_argument("--balance",  default=None)
    p.add_argument("--cashflow", default=None)
    p.add_argument("--years",    type=int, default=6)

    p = sub.add_parser("seed", help="Seed assumptions from actuals + create Excel file")
    p.add_argument("--ticker",   required=True)
    p.add_argument("--scenario", default="base")

    p = sub.add_parser("model", help="Run forecast model (auto-reads Excel assumptions)")
    p.add_argument("--ticker",   default=None)
    p.add_argument("--all",      action="store_true", help="Run all companies in DB")
    p.add_argument("--scenario", default="base")

    p = sub.add_parser("update", help="Update assumptions from 10-Q/10-K via AI")
    p.add_argument("--ticker",   required=True)
    p.add_argument("--tenk",     default=None, help="Path to filing (default: inputs/TICKER/10q.pdf)")
    p.add_argument("--scenario", default="base")
    p.add_argument("--backend",  default="ollama",
                   choices=["ollama", "anthropic", "deepseek", "groq"])
    p.add_argument("--llm-model", default=None)
    p.add_argument("--focus",    default=None)
    p.add_argument("--notes",    default=None, help="Your own qualitative views")
    p.add_argument("--verbose",  action="store_true")

    p = sub.add_parser("query",     help="Query and display DB contents")
    p.add_argument("--ticker", required=True)

    sub.add_parser("companies", help="List all companies in the database")

    args = parser.parse_args()

    commands = {
        "init":      cmd_init,
        "load":      cmd_load,
        "capitaliq": cmd_capitaliq,
        "factset":   cmd_factset,
        "seed":      cmd_seed,
        "model":     cmd_model,
        "update":    cmd_update,
        "query":     cmd_query,
        "companies": cmd_companies,
    }

    if not args.command:
        parser.print_help()
        sys.exit(0)

    commands[args.command](args)


if __name__ == "__main__":
    main()

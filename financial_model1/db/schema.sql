-- =============================================================================
-- Financial Model Schema v2
-- =============================================================================

PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS companies (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    ticker          TEXT NOT NULL UNIQUE,
    name            TEXT NOT NULL,
    sector          TEXT,
    currency        TEXT DEFAULT 'USD',
    units           TEXT DEFAULT 'millions',
    fiscal_year_end TEXT DEFAULT '12-31',
    created_at      TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS periods (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    company_id  INTEGER NOT NULL REFERENCES companies(id),
    label       TEXT NOT NULL,
    period_type TEXT NOT NULL,
    start_date  DATE NOT NULL,
    end_date    DATE NOT NULL,
    is_actual   INTEGER DEFAULT 1,
    UNIQUE(company_id, label)
);

CREATE TABLE IF NOT EXISTS income_statement (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    company_id          INTEGER NOT NULL REFERENCES companies(id),
    period_id           INTEGER NOT NULL REFERENCES periods(id),
    revenue             REAL, cost_of_revenue REAL, gross_profit REAL,
    gross_margin_pct    REAL, sga REAL, rd REAL, other_opex REAL,
    total_opex          REAL, ebitda REAL, ebitda_margin_pct REAL,
    da                  REAL, ebit REAL, ebit_margin_pct REAL,
    interest_expense    REAL, other_income REAL, pretax_income REAL,
    tax_expense         REAL, tax_rate_pct REAL, net_income REAL,
    net_margin_pct      REAL, eps_basic REAL, eps_diluted REAL,
    shares_basic        REAL, shares_diluted REAL,
    UNIQUE(company_id, period_id)
);

CREATE TABLE IF NOT EXISTS balance_sheet (
    id                      INTEGER PRIMARY KEY AUTOINCREMENT,
    company_id              INTEGER NOT NULL REFERENCES companies(id),
    period_id               INTEGER NOT NULL REFERENCES periods(id),
    cash REAL, accounts_receivable REAL, inventory REAL,
    other_current_assets    REAL, total_current_assets REAL,
    ppe_net                 REAL, goodwill REAL, intangibles REAL,
    other_noncurrent_assets REAL, total_assets REAL,
    accounts_payable        REAL, short_term_debt REAL,
    deferred_revenue        REAL, other_current_liab REAL,
    total_current_liab      REAL, long_term_debt REAL,
    other_noncurrent_liab   REAL, total_liabilities REAL,
    common_stock            REAL, retained_earnings REAL,
    other_equity            REAL, total_equity REAL,
    UNIQUE(company_id, period_id)
);

CREATE TABLE IF NOT EXISTS cash_flow (
    id                      INTEGER PRIMARY KEY AUTOINCREMENT,
    company_id              INTEGER NOT NULL REFERENCES companies(id),
    period_id               INTEGER NOT NULL REFERENCES periods(id),
    net_income              REAL, da_addback REAL, stock_comp REAL,
    changes_in_nwc          REAL, other_operating REAL, cfo REAL,
    capex                   REAL, acquisitions REAL, other_investing REAL,
    cfi                     REAL, debt_issuance REAL, debt_repayment REAL,
    dividends               REAL, buybacks REAL, other_financing REAL,
    cff                     REAL, net_change_in_cash REAL, free_cash_flow REAL,
    UNIQUE(company_id, period_id)
);

CREATE TABLE IF NOT EXISTS assumptions (
    id                          INTEGER PRIMARY KEY AUTOINCREMENT,
    company_id                  INTEGER NOT NULL REFERENCES companies(id),
    scenario                    TEXT NOT NULL DEFAULT 'base',
    revenue_growth_yr1_pct      REAL, revenue_growth_yr2_pct REAL,
    revenue_growth_yr3_pct      REAL, revenue_growth_yr4_pct REAL,
    revenue_growth_yr5_pct      REAL,
    gross_margin_yr1_pct        REAL, gross_margin_yr2_pct REAL,
    gross_margin_yr3_pct        REAL, gross_margin_yr4_pct REAL,
    gross_margin_yr5_pct        REAL,
    ebitda_margin_yr1_pct       REAL, ebitda_margin_yr2_pct REAL,
    ebitda_margin_yr3_pct       REAL, ebitda_margin_yr4_pct REAL,
    ebitda_margin_yr5_pct       REAL,
    sga_pct_of_revenue          REAL, rd_pct_of_revenue REAL,
    da_pct_of_revenue           REAL,
    capex_yr1                   REAL, capex_yr2 REAL, capex_yr3 REAL,
    capex_yr4                   REAL, capex_yr5 REAL,
    nwc_pct_of_revenue          REAL,
    net_debt_assumed            REAL, interest_expense_pct REAL,
    tax_rate_pct                REAL,
    shares_diluted_mm           REAL,
    wacc_pct                    REAL, terminal_growth_rate_pct REAL,
    exit_multiple               REAL,
    revenue_guidance_low        REAL, revenue_guidance_high REAL,
    ebitda_guidance_low         REAL, ebitda_guidance_high REAL,
    gross_margin_guidance_low   REAL, gross_margin_guidance_high REAL,
    capex_guidance_low          REAL, capex_guidance_high REAL,
    base_year                   INTEGER,
    fiscal_year_end_month       INTEGER DEFAULT 12,
    updated_at                  TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    updated_by                  TEXT DEFAULT 'manual',
    notes                       TEXT,
    UNIQUE(company_id, scenario)
);

CREATE TABLE IF NOT EXISTS assumption_changes (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    company_id  INTEGER NOT NULL REFERENCES companies(id),
    scenario    TEXT NOT NULL,
    field_name  TEXT NOT NULL,
    old_value   REAL, new_value REAL, direction TEXT,
    rationale   TEXT, citation TEXT, driven_by TEXT,
    source_doc  TEXT,
    changed_at  TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

CREATE TABLE IF NOT EXISTS forecast (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    company_id          INTEGER NOT NULL REFERENCES companies(id),
    scenario            TEXT NOT NULL DEFAULT 'base',
    forecast_year       INTEGER NOT NULL,
    label               TEXT, is_partial INTEGER DEFAULT 0,
    quarters_done       INTEGER DEFAULT 0,
    revenue             REAL, gross_profit REAL, gross_margin_pct REAL,
    ebitda              REAL, ebitda_margin_pct REAL, da REAL,
    ebit                REAL, ebit_margin_pct REAL,
    interest_expense    REAL, net_income REAL, net_margin_pct REAL,
    capex               REAL, free_cash_flow REAL, nwc REAL,
    computed_at         TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(company_id, scenario, forecast_year)
);

CREATE TABLE IF NOT EXISTS valuation (
    id                  INTEGER PRIMARY KEY AUTOINCREMENT,
    company_id          INTEGER NOT NULL REFERENCES companies(id),
    scenario            TEXT NOT NULL DEFAULT 'base',
    enterprise_value    REAL, equity_value REAL, implied_price REAL,
    ev_dcf              REAL, price_dcf REAL,
    ev_multiple         REAL, price_multiple REAL,
    exit_multiple_used  REAL, ev_ebitda REAL,
    net_debt            REAL, shares_outstanding REAL,
    computed_at         TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    UNIQUE(company_id, scenario)
);

CREATE VIEW IF NOT EXISTS v_actuals_summary AS
SELECT c.ticker, c.name, c.units, p.label AS period, p.period_type,
    i.revenue, i.gross_margin_pct, i.ebitda, i.ebitda_margin_pct,
    i.net_income, cf.free_cash_flow, cf.capex
FROM companies c
JOIN periods p ON p.company_id = c.id AND p.is_actual = 1
JOIN income_statement i ON i.company_id = c.id AND i.period_id = p.id
LEFT JOIN cash_flow cf ON cf.company_id = c.id AND cf.period_id = p.id
ORDER BY c.ticker, p.end_date DESC;

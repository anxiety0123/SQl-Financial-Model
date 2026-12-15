from db.init_db import get_conn
conn = get_conn()
rows = conn.execute("""
    SELECT p.label, p.period_type,
           i.revenue, i.cost_of_revenue,
           b.accounts_receivable, b.inventory, b.accounts_payable,
           b.cash, b.long_term_debt, b.short_term_debt,
           b.ppe_net, b.total_assets, b.total_equity
    FROM income_statement i
    JOIN periods p ON p.id=i.period_id
    JOIN companies c ON c.id=i.company_id
    LEFT JOIN balance_sheet b ON b.company_id=i.company_id AND b.period_id=i.period_id
    WHERE c.ticker='COST' AND p.period_type='annual'
    ORDER BY p.end_date DESC LIMIT 3
""").fetchall()
for r in rows: print(dict(r))
conn.close()
from dotenv import load_dotenv; load_dotenv('.env', override=True)
from google.cloud import bigquery
bq = bigquery.Client(project='agentic-wealthadvisor')

r = list(bq.query('SELECT rebalance_threshold_pct, constraints FROM `agentic-wealthadvisor.wealth_advisor.investment_policy_statement` WHERE client_id = "15623828" LIMIT 1').result())
print('IPS:', dict(r[0]) if r else 'NONE')

r2 = list(bq.query('''
SELECT h.instrument_id, i.name AS fund_name, i.asset_class,
       h.market_value AS current_value, h.cost_basis AS avg_cost,
       h.target_pct AS target_weight
FROM `agentic-wealthadvisor.wealth_advisor.account` a
JOIN `agentic-wealthadvisor.wealth_advisor.holding` h ON h.account_id = a.account_id
JOIN `agentic-wealthadvisor.wealth_advisor.instrument` i ON i.instrument_id = h.instrument_id
WHERE a.client_id = "15623828"
''').result())
for x in r2:
    print('H:', dict(x))

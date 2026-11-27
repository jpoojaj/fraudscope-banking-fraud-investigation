# Power BI build guide (about 20 minutes)
1. Get Data > Text/CSV: load `fact_cube_type_day_hour.csv` (all 6.36M txns, aggregated), `dim_by_type.csv`, `amount_bands.csv`, `investigator_sample_scored.csv`.
2. Relationships: none required (cube is the fact table; slicers on `type`, `day`, `hour`).
3. DAX measures (table `fact_cube_type_day_hour`):
```
Txns = SUM(fact_cube_type_day_hour[txns])
Fraud Txns = SUM(fact_cube_type_day_hour[fraud])
Fraud Rate = DIVIDE([Fraud Txns],[Txns])
Fraud Value = SUM(fact_cube_type_day_hour[fraud_amount])
Avg Fraud Ticket = DIVIDE([Fraud Value],[Fraud Txns])
Night Fraud Rate = CALCULATE([Fraud Rate], fact_cube_type_day_hour[hour] <= 7)
Day Fraud Rate = CALCULATE([Fraud Rate], fact_cube_type_day_hour[hour] > 7)
Night Multiple = DIVIDE([Night Fraud Rate],[Day Fraud Rate])
```
4. Page 1 (Overview): 5 KPI cards, clustered column (type vs Fraud Txns), line (hour vs Fraud Rate), slicers for type/day.
5. Page 2 (Investigation): table from `investigator_sample_scored.csv` sorted by `ml_score` desc, conditional-format ml_score with data bars.
6. Optional IBM AML extension: load its transactions, add a `Laundering` flag measure the same way.

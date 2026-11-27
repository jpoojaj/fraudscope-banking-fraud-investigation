# FraudScope: Banking Fraud Investigation System

**Live dashboard: https://jpoojaj.github.io/fraudscope-banking-fraud-investigation/**

![FraudScope dashboard](docs/dashboard.png)

An end-to-end fraud analytics project on the PaySim mobile-money dataset: **6.36 million transactions, 8,213 confirmed fraud cases, 31 days of activity.** It covers the full analyst workflow: SQL exploration, Python modelling, an Excel investigation workbook, an interactive dashboard and a Power BI kit.

## Highlights
- **Fraud lives in two transaction types.** Only TRANSFER and CASH_OUT carry fraud.
- **Night-time spike.** Fraud rate peaks at 04:00 (22.3%), far above the daytime rate.
- **Rule-based risk tiers.** The Critical and High tiers catch every drained-account fraud with 100% precision on this data.
- **Gradient-boosting risk model.** Hold-out AUC of 0.9971 on the 2.77M TRANSFER and CASH_OUT transactions, with a ranked "investigate first" alert queue.
- **Pattern strength table.** Precision, recall and lift for each fraud signal (drained account, zero-balance destination, night window, amount bands).

## What is inside
| Folder | Contents |
|---|---|
| `index.html` | Interactive dashboard (filter by transaction type). Same file as `html/FraudScope_Dashboard.html`. |
| `excel/` | Investigation workbook: 11 sheets, about 211k live formulas, dashboard, alert queue, risk model |
| `sql/` | SQL for each business question |
| `python/` | Full analysis and model (`01`), workbook builder (`02`), dashboard builder (`03`) |
| `powerbi/` | CSV exports, DAX measures and a 20 minute build guide |

## Run it
Open `index.html` in any browser, or visit the live link above.

To rebuild from the source data (PaySim CSV from Kaggle):
```
python python/01_analysis_and_model.py <PaySim.csv> work
python python/02_build_workbook.py out.xlsx
```

## Tech
Python (pandas, scikit-learn), SQL, Excel (openpyxl), Power BI, vanilla JavaScript dashboard.

## Data
PaySim synthetic financial dataset (Kaggle). Amounts are in simulated currency units.

# Credit Control Automation Suite

A collection of Python tools for automating accounts receivable and credit control workflows — from aging analysis to customer risk segmentation to bank reconciliation.

## Projects Included

### 1. AR Aging Analysis
Automates accounts receivable aging analysis, cleaning raw ERP exports and categorizing outstanding amounts by age (0-30, 31-60, 61-90, 90+ days).

**Input:** CSV export from ERP
**Output:** Aged detail report, aging summary, and bar chart

### 2. Customer Risk Segmentation  
Ranks customers by credit risk, aggregating transaction-level data into customer-level metrics and assigning risk tiers.

**Input:** Transaction data (same as AR aging)
**Output:** Ranked customer risk report, top 10 riskiest customers, visualization

### 3. Bank Reconciliation Automator
Matches bank statement exports to internal ledger entries automatically, flagging unmatched items for investigation.

**Input:** Bank statement CSV + internal ledger CSV
**Output:** Reconciliation report with matched, unmatched bank, and unmatched ledger items

## How to Run

```bash
pip install pandas matplotlib openpyxl

# AR Aging
python ar_aging_analysis.py

# Customer Risk
python customer_risk_segmentation.py

# Bank Reconciliation
python bank_reconciliation.py
```

Each script outputs Excel reports and PNG charts.

## Use Case

Built for credit control and financial operations teams who currently reconcile and age AR data manually in Excel. Automates the entire workflow in seconds, with validated outputs.

## Author

Denis Odhiambo — Finance professional building Python automation tools for credit control workflows.

**Links:** [GitHub](https://github.com/denis-sean) | [LinkedIn](https://linkedin.com/in/denis6285) | [Email](mailto:denisodhiambo.6285@gmail.com)

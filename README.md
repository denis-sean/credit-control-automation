# Credit Control Automation Suite

A collection of Python tools for automating accounts receivable and credit control workflows — from aging analysis to customer risk segmentation to bank and insurance claims reconciliation.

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

### 4. Insurance Claims Reconciliation
Reconciles hospital billing against an insurer's claim statement and remittance, then classifies every outstanding line (co-pay, clinical, eligibility, consultation limit, documents, duplicates) into a status, comment and responsibility using configurable business rules. It flags anything uncertain rather than guessing. Built from a real 940-invoice outpatient reconciliation. When the tool says "insurer to pay", it matched the final reviewed decision 99% of the time.

**Input:** Hospital export + insurer statement + remittance (or an existing recon to action)
**Output:** Excel workbook with summary pivot, actioned recon and line-by-line breakdown sheets

See [`insurance_claims_recon/`](insurance_claims_recon/README.md).

## How to Run

```bash
pip install pandas matplotlib openpyxl

# AR Aging
python ar_aging_analysis.py

# Customer Risk
python customer_risk_segmentation.py

# Bank Reconciliation
python bank_reconciliation.py

# Insurance Claims Reconciliation
cd insurance_claims_recon && python sample_data/generate_sample_data.py && python claims_recon.py match --hospital sample_data/hospital_export.csv --statement sample_data/insurer_statement.csv --remittance sample_data/remittance.csv
```

Each script outputs Excel reports and PNG charts.

## Use Case

Built for credit control and financial operations teams who currently reconcile and age AR data manually in Excel. Automates the entire workflow in seconds, with validated outputs.

## Author

Denis Odhiambo — Finance professional building Python automation tools for credit control workflows.

**Links:** [GitHub](https://github.com/denis-sean) | [LinkedIn](https://linkedin.com/in/denis6285) | [Email](mailto:denisodhiambo.6285@gmail.com)

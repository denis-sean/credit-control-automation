"""
Customer Risk Segmentation Tool
---------------------------------
Takes the same AR transaction data and ranks customers by risk.
Aggregates by customer instead of by transaction:
- Total outstanding balance
- Transaction count
- Average days outstanding
- Oldest unpaid transaction
- Assigns a risk tier based on configurable rules
- Exports a ranked list to Excel
- Charts the top 10 riskiest customers

Usage:
    python customer_risk_segmentation.py

Expects: sample_invoices.csv (or your own CSV with same column names)
"""

import pandas as pd
import matplotlib.pyplot as plt
from datetime import datetime

INPUT_FILE = "Invoices_erp_data.csv"
DETAIL_OUTPUT = "customer_risk_detail.xlsx"
SUMMARY_OUTPUT = "customer_risk_summary.xlsx"
CHART_OUTPUT = "customer_risk_chart.png"

# Risk tier thresholds — adjust these based on your business rules
HIGH_RISK_DAYS = 90
HIGH_RISK_BALANCE = 20000
MEDIUM_RISK_DAYS = 60
MEDIUM_RISK_BALANCE = 10000


def load_and_clean(filepath: str) -> pd.DataFrame:
    """Load raw export and fix common data quality issues."""
    df = pd.read_csv(filepath)
    df = df.dropna(subset=["Transaction_Reference"])
    df["Transaction_Amount"] = (
        df["Transaction_Amount"].astype(str).str.replace(",", "", regex=False).str.strip().astype(float)
    )
    df["Transaction_Date"] = pd.to_datetime(df["Transaction_Date"], format="%m/%d/%Y")
    return df


def add_aging(df: pd.DataFrame, as_of: pd.Timestamp) -> pd.DataFrame:
    """Add days-old and aging-bucket columns."""
    df["days_old"] = (as_of - df["Transaction_Date"]).dt.days

    def bucket(days):
        if days <= 30:
            return "0-30 days"
        elif days <= 60:
            return "31-60 days"
        elif days <= 90:
            return "61-90 days"
        return "90+ days"

    df["aging_bucket"] = df["days_old"].apply(bucket)
    return df


def segment_by_customer(df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate transactions into customer-level risk metrics."""
    customer_risk = df.groupby("Description").agg(
        total_outstanding=("Transaction_Amount", "sum"),
        transaction_count=("Transaction_Reference", "count"),
        avg_days_old=("days_old", "mean"),
        max_days_old=("days_old", "max"),
        oldest_transaction_date=("Transaction_Date", "min"),
    ).reset_index()

    # Rename the Description column to Customer for clarity
    customer_risk = customer_risk.rename(columns={"Description": "customer"})

    # Round the average for readability
    customer_risk["avg_days_old"] = customer_risk["avg_days_old"].round(0).astype(int)

    return customer_risk


def assign_risk_tier(row: pd.Series) -> str:
    """
    Assign a risk tier based on multiple factors.
    This is the decision logic — modify these rules to match your business.
    """
    max_days = row["max_days_old"]
    balance = row["total_outstanding"]

    if max_days > HIGH_RISK_DAYS and balance > HIGH_RISK_BALANCE:
        return "High"
    elif max_days > MEDIUM_RISK_DAYS or balance > MEDIUM_RISK_BALANCE:
        return "Medium"
    else:
        return "Low"


def score_customers(df: pd.DataFrame) -> pd.DataFrame:
    """Assign risk tiers and sort by total outstanding (worst first)."""
    df["risk_tier"] = df.apply(assign_risk_tier, axis=1)
    df = df.sort_values("total_outstanding", ascending=False).reset_index(drop=True)
    return df


def export_outputs(customer_risk: pd.DataFrame) -> None:
    """Export to Excel and create visualization."""
    # Full detail report
    customer_risk.to_excel(DETAIL_OUTPUT, index=False)

    # Top 10 riskiest by balance
    top_10 = customer_risk.head(10)
    top_10.to_excel(SUMMARY_OUTPUT, index=False)

    # Chart: top 10 by risk
    fig, ax = plt.subplots(figsize=(12, 6))
    ax.barh(top_10["customer"], top_10["total_outstanding"], color="darkred")
    ax.set_xlabel("Total Outstanding Amount")
    ax.set_title("Top 10 Riskiest Customers by Outstanding Balance")
    ax.invert_yaxis()
    plt.tight_layout()
    plt.savefig(CHART_OUTPUT, dpi=100)
    plt.close()


def print_summary(df: pd.DataFrame) -> None:
    """Print summary stats and top customers to console."""
    print(f"\nTotal customers: {len(df)}")
    print(f"Total outstanding: {df['total_outstanding'].sum():,.2f}")
    print(f"\nRisk distribution:")
    print(df["risk_tier"].value_counts().sort_index())
    print(f"\n{'=' * 80}")
    print(f"TOP 10 RISKIEST CUSTOMERS")
    print(f"{'=' * 80}\n")
    print(
        df.head(10)[
            ["customer", "total_outstanding", "transaction_count", "max_days_old", "risk_tier"]
        ].to_string(index=False)
    )


def main():
    df = load_and_clean(INPUT_FILE)
    as_of = pd.Timestamp(datetime.now().date())
    df = add_aging(df, as_of)

    customer_risk = segment_by_customer(df)
    customer_risk = score_customers(customer_risk)

    print_summary(customer_risk)
    export_outputs(customer_risk)

    print(f"\n{'=' * 80}")
    print(f"Saved: {DETAIL_OUTPUT}, {SUMMARY_OUTPUT}, {CHART_OUTPUT}")
    print(f"{'=' * 80}\n")


if __name__ == "__main__":
    main()
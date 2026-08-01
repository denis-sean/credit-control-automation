"""
Bank Reconciliation Automator
Match bank statements to internal ledger, identify unmatched items.
"""

import pandas as pd
from datetime import datetime, timedelta

BANK_FILE = "bank_statement.csv"
LEDGER_FILE = "internal_ledger.csv"
OUTPUT_FILE = "reconciliation_report.xlsx"

# Tolerance: allow date difference up to 2 days (banks take time to clear)
DATE_TOLERANCE_DAYS = 2


def load_data(bank_file: str, ledger_file: str) -> tuple:
    """Load and prepare both data sources."""
    bank_df = pd.read_csv(bank_file)
    ledger_df = pd.read_csv(ledger_file)
    
    bank_df["transaction_date"] = pd.to_datetime(bank_df["transaction_date"])
    ledger_df["transaction_date"] = pd.to_datetime(ledger_df["transaction_date"])
    
    bank_df["amount"] = bank_df["amount"].astype(float)
    ledger_df["amount"] = ledger_df["amount"].astype(float)
    
    return bank_df, ledger_df


def find_matches(bank_df: pd.DataFrame, ledger_df: pd.DataFrame) -> tuple:
    """
    Match bank items to ledger items.
    Returns: matched_pairs, unmatched_bank, unmatched_ledger
    """
    matched_pairs = []
    matched_bank_indices = set()
    matched_ledger_indices = set()
    
    # For each bank transaction, try to find a matching ledger entry
    for bank_idx, bank_row in bank_df.iterrows():
        best_match = None
        best_match_idx = None
        
        for ledger_idx, ledger_row in ledger_df.iterrows():
            # Skip if already matched
            if ledger_idx in matched_ledger_indices:
                continue
            
            # Check if amounts match exactly
            if bank_row["amount"] != ledger_row["amount"]:
                continue
            
            # Check if dates are within tolerance
            date_diff = abs((bank_row["transaction_date"] - ledger_row["transaction_date"]).days)
            if date_diff <= DATE_TOLERANCE_DAYS:
                # Found a match
                best_match = ledger_row
                best_match_idx = ledger_idx
                break
        
        if best_match_idx is not None:
            matched_pairs.append({
                "bank_date": bank_row["transaction_date"],
                "ledger_date": best_match["transaction_date"],
                "amount": bank_row["amount"],
                "bank_description": bank_row["description"],
                "ledger_description": best_match["description"],
                "date_difference_days": abs((bank_row["transaction_date"] - best_match["transaction_date"]).days),
                "status": "MATCHED"
            })
            matched_bank_indices.add(bank_idx)
            matched_ledger_indices.add(best_match_idx)
    
    # Unmatched bank items (on bank statement, not in ledger)
    unmatched_bank = []
    for bank_idx, bank_row in bank_df.iterrows():
        if bank_idx not in matched_bank_indices:
            unmatched_bank.append({
                "date": bank_row["transaction_date"],
                "amount": bank_row["amount"],
                "description": bank_row["description"],
                "status": "IN BANK, NOT IN LEDGER"
            })
    
    # Unmatched ledger items (in ledger, not on bank statement)
    unmatched_ledger = []
    for ledger_idx, ledger_row in ledger_df.iterrows():
        if ledger_idx not in matched_ledger_indices:
            unmatched_ledger.append({
                "date": ledger_row["transaction_date"],
                "amount": ledger_row["amount"],
                "description": ledger_row["description"],
                "status": "IN LEDGER, NOT IN BANK"
            })
    
    return matched_pairs, unmatched_bank, unmatched_ledger


def export_reconciliation(matched: list, unmatched_bank: list, unmatched_ledger: list) -> None:
    """Export reconciliation report to Excel."""
    
    with pd.ExcelWriter(OUTPUT_FILE) as writer:
        # Matched items
        if matched:
            matched_df = pd.DataFrame(matched)
            matched_df.to_excel(writer, sheet_name="Matched", index=False)
        
        # Unmatched bank items
        if unmatched_bank:
            unmatched_bank_df = pd.DataFrame(unmatched_bank)
            unmatched_bank_df.to_excel(writer, sheet_name="Unmatched Bank", index=False)
        
        # Unmatched ledger items
        if unmatched_ledger:
            unmatched_ledger_df = pd.DataFrame(unmatched_ledger)
            unmatched_ledger_df.to_excel(writer, sheet_name="Unmatched Ledger", index=False)
        
        # Summary sheet
        summary = pd.DataFrame({
            "Metric": [
                "Total Bank Transactions",
                "Total Ledger Entries",
                "Matched Transactions",
                "Unmatched Bank Items",
                "Unmatched Ledger Items",
                "Reconciliation Rate (%)"
            ],
            "Value": [
                len(bank_df),
                len(ledger_df),
                len(matched),
                len(unmatched_bank),
                len(unmatched_ledger),
                round((len(matched) / len(bank_df) * 100), 1) if bank_df.shape[0] > 0 else 0
            ]
        })
        summary.to_excel(writer, sheet_name="Summary", index=False)


def print_summary(bank_df: pd.DataFrame, ledger_df: pd.DataFrame, 
                  matched: list, unmatched_bank: list, unmatched_ledger: list) -> None:
    """Print reconciliation summary to console."""
    
    print(f"\n{'='*80}")
    print(f"BANK RECONCILIATION REPORT - {datetime.now().strftime('%Y-%m-%d %H:%M')}")
    print(f"{'='*80}\n")
    
    print("Summary:")
    print(f"  Bank statement transactions: {len(bank_df)}")
    print(f"  Internal ledger entries: {len(ledger_df)}")
    print(f"  Matched transactions: {len(matched)}")
    print(f"  Unmatched bank items: {len(unmatched_bank)}")
    print(f"  Unmatched ledger items: {len(unmatched_ledger)}")
    
    if len(bank_df) > 0:
        recon_rate = (len(matched) / len(bank_df)) * 100
        print(f"  Reconciliation rate: {recon_rate:.1f}%")
    
    if unmatched_bank:
        print(f"\n{'='*80}")
        print("UNMATCHED BANK ITEMS (on bank, not in ledger - investigate these)")
        print(f"{'='*80}\n")
        for item in unmatched_bank:
            print(f"  {item['date'].date()}: {item['amount']:>10.2f}  {item['description']}")
    
    if unmatched_ledger:
        print(f"\n{'='*80}")
        print("UNMATCHED LEDGER ITEMS (in ledger, not on bank - may be pending)")
        print(f"{'='*80}\n")
        for item in unmatched_ledger:
            print(f"  {item['date'].date()}: {item['amount']:>10.2f}  {item['description']}")
    
    print(f"\n{'='*80}")
    print(f"Reconciliation report saved to: {OUTPUT_FILE}")
    print(f"{'='*80}\n")


def main():
    global bank_df, ledger_df
    
    print(f"\nLoading bank statement and ledger...")
    bank_df, ledger_df = load_data(BANK_FILE, LEDGER_FILE)
    
    print(f"Matching transactions (date tolerance: {DATE_TOLERANCE_DAYS} days)...")
    matched, unmatched_bank, unmatched_ledger = find_matches(bank_df, ledger_df)
    
    print(f"Exporting reconciliation report...")
    export_reconciliation(matched, unmatched_bank, unmatched_ledger)
    
    print_summary(bank_df, ledger_df, matched, unmatched_bank, unmatched_ledger)


if __name__ == "__main__":
    main()

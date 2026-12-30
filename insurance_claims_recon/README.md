# Insurance Claims Reconciliation

Reconciles what a hospital billed a medical insurer against what the insurer loaded and paid, then turns every outstanding line into an action: a status, a comment, and who is responsible for it (the insurer or the hospital).

Built from a real 940-invoice outpatient rejected-claims reconciliation and generalised so it works for any insurer. The business rules live in `config/rules.json`, so you change the rules without touching the code.

## The problem

Insurer remittances arrive with short payments and free-text rejection remarks. The same reason gets written many different ways ("CO-PAY", "KES 500.0 being a co-pay", "copay ksh.500 applies"). A credit controller then has to work out invoice by invoice:

- Was the money actually received, and under which EFT?
- Was the claim loaded for less than we billed?
- Is the rejection valid? For example, was the co-pay already deducted at billing, or was the patient eligible on the day?
- Who acts next: the insurer (pay the balance) or the hospital (care manager, dispatch, billing)?

Doing this by hand takes about 2–3 minutes per invoice. This tool does the mechanical part and leaves people only the judgement calls.

## Step 0: clean any statement (`clean_statements.py`)

Every insurer sends a different layout: logos and titles above the header, `KES 4,500.00` as text, totals in the middle, repeated headers on every page, invoice numbers as `2024xxxxxxx.0` or buried in a reference field. The cleaner reshapes any of these into one standard set of columns, the same shape as the hospital system ledger:

- It finds the real header row and recognises columns by name. Synonyms live in `config/columns.json`, so adding a new insurer layout means adding a word, not code.
- It drops blank rows, repeated headers and total rows.
- It normalises invoice numbers. It recovers the hospital invoice (branch + year + serial) from text, and flags anything not in hospital format, so those lines can be matched on member, date and amount instead.
- It parses amounts (commas, currency, brackets as negatives) and dates (day first).
- It builds a member key so `B/0118/02`, `B-0118-02` and `B0118 02` match.
- It collapses messy remarks.
- It **flags** exact duplicate lines rather than deleting them. In a remittance that can be a real double payment.
- It writes every change to a **Cleaning log** sheet.

```bash
python clean_statements.py any_statement.xlsx another.csv --out output/cleaned.xlsx
# or clean and reconcile in one go:
python claims_recon.py match --raw --hospital ledger.xlsx --statement insurer_statement.xlsx --remittance remittance.xlsx
```

On the real files (a 13,752-line ledger export and a 65,218-line remittance), cleaning and matching from raw took under a minute. It cleared 77% of ledger invoices as fully paid automatically, and every remaining shilling landed in a bucket with a reason.

## Two ways in

| Mode | Input | Use when |
|---|---|---|
| `match` | Hospital billing export + insurer claim statement + remittance | Starting from scratch |
| `classify` | An existing reconciliation with insurer remarks (Excel/CSV) | Someone hands you a recon to clean and action |

## What it does

1. **Matches** hospital invoices to the insurer statement on invoice number. When that fails, it falls back to member + date + amount, keeping one match per line so nothing is double-counted (the JOIN fan-out problem from my [SQL reconciliation engine](https://github.com/denis-sean/sql-python-reconciliation-engine)).
2. **Totals payments** from the remittance using the net amount paid, and keeps every EFT number and date as evidence.
3. **Buckets each invoice**: fully paid, underpaid, overpaid, paid more than once, unpaid, or not on the insurer statement. Insurer-only payments get their own sheet.
4. **Classifies the remark** through a configurable remark map: co-pay, clinical, eligibility, consultation limit, documents, duplicate, no approval, deductible, and so on.
5. **Applies the business rules**. For example:
   - The co-pay applies only to the consultation, and its amount is read from the scheme name. If total invoice minus credit voucher equals the co-pay, it was already deducted, so the insurer pays.
   - Biometric or waiting-period rejections: eligibility was confirmed at the point of service, so the insurer pays.
   - A specialist consultation is 4,500 (general 2,200). Anything paid below the rate minus co-pay is an underpayment.
   - A duplicate is only treated as real if another invoice exists with the same member, date and amount.
   - **Discounts (per insurer):** only insurers with a rate in `config/rules.json` get this check (for now only Jubilee, at 5%; run with `--insurer jubilee`). The discount should be that rate of the credit voucher (after copay), not the gross bill. A discount worked out on the gross is split into two lines: the correct part stays with the hospital and the excess goes back to the insurer, so totals still tie. Other rates are flagged.
   - **Current balance:** if a refreshed balance from the hospital system shows nil, the invoice is **Fully Settled**. A remittance that pays the credit voucher in full is **Fully Paid Allocate**, meaning the cash is in, so allocate it.
6. **Flags rather than guesses**. Unknown remarks, co-pays that don't tie, and possible duplicates are highlighted, and a note explains why.
7. **Reports** to Excel: a summary pivot (outstanding by status × responsibility, and by branch × year), the full recon, and line-by-line breakdown sheets for every status and variance type.

## Run it

```bash
pip install pandas openpyxl pytest
python sample_data/generate_sample_data.py          # synthetic data, no real patients

python claims_recon.py match \
  --hospital sample_data/hospital_export.csv \
  --statement sample_data/insurer_statement.csv \
  --remittance sample_data/remittance.csv \
  --out output/claims_recon.xlsx

# action an existing recon: map your column headers once in a JSON file
python claims_recon.py classify --recon my_recon.xlsx --sheet RECON \
  --columns config/columns_example.json --out output/actioned.xlsx

python -m pytest -q                                  # 18 tests: totals tie, rules, discount split, cleaner
```

## One step: `run_recon.py`

Give it a recon, or two/three raw files, and it hands back the finished workbook in your own layout.

| You give it | It does |
|---|---|
| A **partially payable** recon (insurer / hospital split columns) | Insurer part as *JHIL to pay*, hospital part on a line directly below in its section (Clinical rejection, No approval, Exclusion, Billing error, Copay not collected), pending management review. Any amount the QA split misses goes on its own highlighted line, so totals always tie. |
| A **fully paid** recon with a remittance sheet | Credit voucher vs remittance net amount (repeated remittance lines counted once): Fully Paid Allocate, Overpaid, Underpaid, Discount (5% of CV for Jubilee; a discount on the gross is split), Declined - Clinical / No approval / Other, JHIL to pay, Fully Settled from a refreshed system balance. |
| A **rejected** recon (insurer remarks + hospital status) | Groups the remarks and applies the copay, eligibility, consultation, clinical, no-approval, documents and duplicate rules. Placeholder statuses like "Rejected" count as not yet worked. |
| **Two or three raw files** (ledger + statement + remittance) | Cleans, matches and classifies them into a recon with the same column names and Summary. |

Every run: fills the hospital's *Remarks* and *Summary* columns plus *Responsibility* and *Responsibility Amount*; keeps lines you already worked; works only your rows when there is an *Action by* column (`--who`); highlights what needs your eye and lists why on a *Review* sheet; adds a *Responsibility check* sheet; and builds the *Summary* pivot (one pivot, double-click to drill down) through Excel when it is installed, or a formula summary otherwise.

```bash
pip install -r requirements.txt
python run_recon.py partially_payable.xlsx --who Denis
python run_recon.py jubilee_fully_paid.xlsx
python run_recon.py ledger.xlsx statement.xlsx remittance.xlsx --insurer jubilee
```
In PyCharm you can instead set `INPUT_FILES` (and `WHO`) at the top of the script and press Run. Copy `config/local_settings_example.json` to `config/local_settings.json` and put your hospital's label and column names in it; that file is git-ignored, so it never reaches GitHub. Wording lives in `WORDING` at the top of the script, so it can change as the rules do.

## Before handing in: `responsibility_check.py`

Checks a worked recon: every invoice's Responsibility Amounts add up to its original outstanding (optionally against the original file), no blank responsibility, remarks that fit the status, and old "Not payable - ..." labels (`--relabel` renames them). It never changes amounts; it saves `<file>_checked.xlsx` with a check sheet, an issues sheet and highlights.

## Results on the real reconciliation

I ran `classify` on the original 940-invoice file and compared it with the final decisions after manual review:

- When the tool said **"insurer to pay"**, it matched the final decision **99% of the time** (518 of 523).
- Overall agreement was **66%**. Most of the difference is expected. A person found approvals, co-pay receipts or documents in the hospital's shared folders, then moved lines the tool had rightly sent for review (clinical, co-pay to confirm, dispatch) over to "insurer to pay".
- The tool cuts manual work to the lines that genuinely need a person.

## Adapting it

- **New wording from an insurer**: add a line to `remark_map` in `config/rules.json`.
- **Different status names or rates**: edit `status`, `comments` and `consultation_rates`.
- **Different file layout**: copy `config/columns_example.json` and map your headers.

## Data privacy

Everything in `sample_data/` is randomly generated. No real patients, member numbers, invoices or payments are in this repository. Run the tool on real files locally, and keep `output/` and real exports out of version control (see `.gitignore`).

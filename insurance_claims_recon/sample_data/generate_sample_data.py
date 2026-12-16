"""
Generates fully synthetic sample files that mimic the structure of a real
hospital-vs-insurer outpatient reconciliation. No real patients, members,
invoices or payments are used anywhere in this repository.

  hospital_export.csv    what the hospital billed
  insurer_statement.csv  what the insurer loaded on its portal, with remarks
  remittance.csv         what the insurer paid (net), with EFT references
"""

import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

random.seed(42)
OUT = Path(__file__).parent
FIRST = ["Amani", "Baraka", "Chausiku", "Daudi", "Eshe", "Faraji", "Gathoni", "Halima", "Imani", "Jabari",
         "Kesi", "Lulu", "Makena", "Nuru", "Omari", "Pendo", "Rehema", "Sefu", "Tumaini", "Zawadi"]
LAST = ["Sample", "Testa", "Demo", "Placeholder", "Example", "Fictus", "Mock", "Dummy"]
SCHEMES = [("Alpha Corp Ltd (Copay 500)", 500), ("Beta Individuals c/o Insurer Copay 1k", 1000),
           ("Gamma Holdings Copay 300", 300), ("Delta Services Ltd", None), ("Epsilon Group", None)]
REMARKS = {
    "copay_ok":   "KES {c:.1f} being a co-pay:",
    "copay_miss": "CO-PAY",
    "consult":    "CONSULTATION LIMIT",
    "clinical":   "Examination Gloves (D-Miscellaneous costs not payable = 56.0):",
    "vaccine":    "VACCINES NOT PAYABLE",
    "biometric":  "Claim not biometrically verified",
    "waiting":    "Waiting period not met",
    "docs":       "Hospital invoice missing",
    "approval":   "NO APPROVAL",
    "duplicate":  "DUPLICATE",
    "soap":       "Aqueous soap not payable - personal item",
    "paid":       "PAID",
}

rows_h, rows_s, rows_r = [], [], []
eft = 1250000
start = date(2023, 1, 1)
for n in range(1, 301):
    branch = random.choice(["20", "20", "20", "11"])
    d = start + timedelta(days=random.randint(0, 900))
    inv = f"{branch}{str(d.year)[2:]}{n:07d}"
    member = f"MBR{random.randint(10000, 99999)}-0{random.randint(0, 4)}"
    scheme, copay = random.choice(SCHEMES)
    kind = random.choices(list(REMARKS) + ["full"], weights=[14, 8, 8, 10, 3, 6, 4, 5, 4, 3, 2, 5, 28])[0]

    if kind == "consult":
        total = 4500
    else:
        total = random.choice([2200, 3500, 4500, 6200, 8750, 12400])
    cv = total - (copay or 0) if kind != "copay_miss" else total
    loaded = cv
    paid = cv
    remark = ""
    if kind == "copay_ok":
        paid = cv - (copay or 500); remark = REMARKS[kind].format(c=copay or 500)
    elif kind == "copay_miss":
        paid = cv - (copay or 500); remark = REMARKS[kind]
    elif kind == "consult":
        paid = 3000; remark = REMARKS[kind]
    elif kind in ("clinical", "vaccine", "soap"):
        cut = random.choice([56, 698, 1200, 2120]); paid = max(cv - cut, 0); remark = REMARKS[kind]
    elif kind in ("biometric", "waiting", "docs", "approval", "duplicate"):
        paid = 0; remark = REMARKS[kind]
    elif kind == "paid":
        loaded = round(cv * random.choice([0.4, 0.8, 0.95]), 2); paid = loaded; remark = REMARKS[kind]

    name = f"{random.choice(FIRST)} {random.choice(LAST)}"
    rows_h.append(dict(invoice_no=inv, invoice_date=d, patient_name=name, member_no=member,
                       scheme=scheme, total_invoice=total, credit_voucher=cv))
    if kind == "docs" and random.random() < 0.5:
        continue  # never reached the insurer portal
    rows_s.append(dict(invoice_no=inv, invoice_date=d, member_no=member, loaded_amount=loaded,
                       portal_status="PAID - LOADED" if paid > 0 else "LOADED", remark=remark))
    if paid > 0:
        eft += random.randint(1, 40)
        pay_d = d + timedelta(days=random.randint(30, 120))
        rows_r.append(dict(invoice_no=inv, invoiced_amount=loaded, amount_paid=paid,
                           inadmissible=round(loaded - paid, 2), reason=remark, transfer_number=eft, payment_date=pay_d))

# A same-day twin to exercise the duplicate check, and a double-listed payment
twin = dict(rows_h[5]); twin["invoice_no"] = twin["invoice_no"][:-3] + "999"
rows_h.append(twin)
rows_s.append(dict(invoice_no=twin["invoice_no"], invoice_date=twin["invoice_date"], member_no=twin["member_no"],
                   loaded_amount=twin["credit_voucher"], portal_status="LOADED", remark="DUPLICATE"))
rows_r.append(dict(rows_r[0]))
# An insurer payment with no hospital invoice
rows_r.append(dict(invoice_no="2025999999", invoiced_amount=1500, amount_paid=1500, inadmissible=0,
                   reason="", transfer_number=1299999, payment_date=date(2025, 6, 30)))

pd.DataFrame(rows_h).to_csv(OUT / "hospital_export.csv", index=False)
pd.DataFrame(rows_s).to_csv(OUT / "insurer_statement.csv", index=False)
pd.DataFrame(rows_r).to_csv(OUT / "remittance.csv", index=False)
print(f"hospital {len(rows_h)} | statement {len(rows_s)} | remittance {len(rows_r)}")

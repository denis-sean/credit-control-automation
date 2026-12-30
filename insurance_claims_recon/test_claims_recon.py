"""Checks that the reconciliation ties out and the core rules behave. Run: python -m pytest -q"""

from pathlib import Path

import pandas as pd

import claims_recon as cr

HERE = Path(__file__).parent
RULES = cr.Rules()


def _sample():
    d = HERE / "sample_data"
    rd = lambda f: pd.read_csv(d / f, parse_dates=[c for c in ("invoice_date", "payment_date")
                                                    if c in pd.read_csv(d / f, nrows=0).columns])
    return rd("hospital_export.csv"), rd("insurer_statement.csv"), rd("remittance.csv")


def test_totals_tie():
    h, s, r = _sample()
    recon, ins_only = cr.match(h, s, r, RULES)
    assert len(recon) == len(h), "one recon line per hospital invoice"
    assert abs(recon["credit_voucher"].sum() - recon["paid"].sum() - recon["outstanding"].sum()) < 0.01
    paid_total = r["amount_paid"].sum()
    ins_paid = ins_only.get("paid", pd.Series(dtype=float)).fillna(0).sum()
    assert abs(recon["paid"].sum() + ins_paid - paid_total) < 0.01, "every remittance shilling is accounted for"


def test_every_line_classified():
    h, s, r = _sample()
    out = cr.classify(cr.match(h, s, r, RULES)[0], RULES)
    assert out["status"].notna().all() and out["responsibility"].notna().all()


def test_scheme_copay_parsing():
    assert RULES.scheme_copay("Alpha Corp Ltd (Copay 500)") == 500
    assert RULES.scheme_copay("Beta Individuals c/o Insurer Copay 1k") == 1000
    assert RULES.scheme_copay("Koko Ltd c/o Insurer (Slade)1k") == 1000
    assert RULES.scheme_copay("Delta Services Ltd") is None


def _one(**kw):
    base = dict(invoice_key="2024000001", scheme="X Copay 500", total_invoice=4500, credit_voucher=4000,
                paid=3500, outstanding=500, remark="CO-PAY", payment_bucket="Underpaid")
    base.update(kw)
    return cr.classify(pd.DataFrame([base]), RULES).iloc[0]


def test_copay_already_deducted_goes_to_insurer():
    r = _one()
    assert r.status == RULES.status["insurer_to_pay"] and r.responsibility == RULES.labels["insurer"]


def test_copay_not_deducted_goes_to_hospital_and_is_flagged():
    r = _one(credit_voucher=4500, paid=4000, outstanding=500)
    assert r.status == RULES.status["copay_not_collected"] and r.review


def test_specialist_consultation_underpaid():
    r = _one(remark="CONSULTATION LIMIT", paid=3000, outstanding=1000)
    assert r.status == RULES.status["insurer_to_pay"] and "4,500" in r.comment


def test_clinical_goes_to_review():
    r = _one(remark="Gloves (D-Miscellaneous costs not payable = 56.0)", scheme="Delta", total_invoice=4000)
    assert r.status == RULES.status["clinical_review"]


def test_unknown_remark_is_flagged_not_guessed():
    r = _one(remark="Something nobody has seen before")
    assert r.status == RULES.status["review"] and r.review


# ---------------------------------------------------------------- cleaner
from clean_statements import Cleaner


def _messy():
    rows = [
        ["INSURER LTD - REMITTANCE ADVICE", None, None, None, None, None],
        ["Provider: Sample Hospital", None, None, None, None, None],
        [None, None, None, None, None, None],
        ["Claimant Name", "Invoice No.", "Treatment Date", "Invoiced Amount", "Amount Paid", "Reason for Rejection"],
        ["  amani SAMPLE ", "20241234567.0", "05/03/2024", "KES 4,500.00", "3,000", "CONSULTATION   LIMIT;CONSULTATION LIMIT"],
        ["Baraka Demo", "ref 2023 7654321 / 20237654321", "2023-11-02", "2,200", "(200)", None],
        ["Claimant Name", "Invoice No.", "Treatment Date", "Invoiced Amount", "Amount Paid", "Reason for Rejection"],
        [None, None, None, None, None, None],
        ["Eshe Fictus", "11259990001", "01/02/2025", "1,000", "1,000", ""],
        ["Eshe Fictus", "11259990001", "01/02/2025", "1,000", "1,000", ""],
        ["TOTAL", None, None, "8,700", "4,800", None],
    ]
    return pd.DataFrame(rows, dtype=object)


def test_cleaner_finds_header_and_drops_noise():
    out = Cleaner().clean(_messy(), "messy")
    assert len(out) == 4, "title, blank, repeated header and total rows dropped; duplicate lines kept"
    assert list(out["invoice_no"]) == ["20241234567", "20237654321", "11259990001", "11259990001"]
    assert out["invoice_valid"].all()


def test_cleaner_fixes_values():
    out = Cleaner().clean(_messy(), "messy")
    assert out.loc[0, "credit_voucher"] == 4500 and out.loc[1, "paid"] == -200
    assert out.loc[0, "invoice_date"] == pd.Timestamp(2024, 3, 5), "dates read day first"
    assert out.loc[0, "patient_name"] == "amani SAMPLE"
    assert out.loc[0, "remark"] == "CONSULTATION LIMIT", "repeated phrases collapsed"


def test_cleaner_flags_duplicates_instead_of_dropping():
    out = Cleaner().clean(_messy(), "messy")
    assert out["clean_note"].str.contains("Exact duplicate").sum() == 2


# ---------------------------------------------------------------- discounts and current balances
def _with_insurer(name):
    RULES.set_insurer(name)


def test_discount_ignored_for_insurer_without_rate():
    _with_insurer("other")
    r = _one(remark="", total_invoice=2000, credit_voucher=1500, paid=1425, outstanding=75, discount=75)
    assert r.status != RULES.status["discount"]


def test_correct_discount_on_cv():
    _with_insurer("jubilee")
    r = _one(remark="", total_invoice=2000, credit_voucher=1500, paid=1425, outstanding=75, discount=75)
    assert r.status == RULES.status["discount"] and r.responsibility == RULES.labels["hospital"]


def test_discount_on_gross_is_split_and_totals_tie():
    _with_insurer("jubilee")
    base = dict(invoice_key="2024000002", scheme="X Copay 500", total_invoice=2000, credit_voucher=1500,
                paid=1400, outstanding=100, discount=100, remark="", payment_bucket="Underpaid")
    out = cr.classify(pd.DataFrame([base]), RULES)
    assert len(out) == 2, "one invoice becomes two lines"
    hosp, ins = out.iloc[0], out.iloc[1]
    assert hosp.responsibility_amount == 75 and hosp.responsibility == RULES.labels["hospital"]
    assert ins.responsibility_amount == 25 and ins.status == RULES.status["discount_on_gross"]
    assert out["responsibility_amount"].sum() == 100


def test_nil_current_balance_is_fully_settled():
    r = _one(current_outstanding=0)
    assert r.status == RULES.status["fully_settled"] and r.responsibility == RULES.labels["hospital"]


# ---------------------------------------------------------------- responsibility check
def _mini_recon(path, rows):
    from openpyxl import Workbook
    wb = Workbook(); ws = wb.active; ws.title = "recon"
    import responsibility_check as rc
    ws.append(["Invoice", "Outstanding Amount", rc.COL_REMARKS, rc.COL_SUMMARY, "Responsibility",
               "Responsibility Amount"])
    for r in rows:
        ws.append(r)
    wb.save(path)


def test_responsibility_check_finds_short_split_and_copied_remark(tmp_path, capsys):
    import responsibility_check as rc
    rc.HOSPITAL = "HOSP"
    f = tmp_path / "r.xlsx"
    _mini_recon(f, [
        [2024000001, 4000, "Partially payable. Jubilee to pay balance.", "JHIL to pay", "JUBILEE", 2000],
        [2024000002, 5000, "Partially payable. Jubilee to pay balance.", "JHIL to pay", "JUBILEE", 3000],
        [2024000002, 5000, "Partially payable. Jubilee to pay balance.", "Not payable - Clinical", "HOSP", 2000],
    ])
    out = rc.check(f, relabel=True)
    text = capsys.readouterr().out
    assert "Difference:           -2,000.00" in text
    assert "Short by 2,000" in text and "remark says the insurer is to pay" in text
    from openpyxl import load_workbook
    wb = load_workbook(out)
    assert wb["recon"]["D4"].value == "Clinical rejection"
    assert {"Responsibility check", "Issues"} <= set(wb.sheetnames)


# ---------------------------------------------------------------- run_recon (one-step script), made-up data
def _book(path, header, rows, remit=None):
    from openpyxl import Workbook
    wb = Workbook(); ws = wb.active; ws.title = "Recon"
    ws.append(header)
    for r in rows:
        ws.append(r)
    if remit:
        rs = wb.create_sheet("Remmittance")
        for r in remit:
            rs.append(r)
    wb.save(path)


def test_run_recon_partially_payable_splits_and_ties(tmp_path):
    import run_recon as rr
    f = tmp_path / "pp.xlsx"
    H = ["Invoice", "Scheme", "Outstanding Amount", "QA COMMENTS", "JHIL", "Hospital part", "Shared",
         rr.REMARKS_H, rr.SUMMARY_H, "Responsibility", "Responsibility Amount"]
    _book(f, H, [
        [2024000001, "X c/o Jubilee", 5000, "urine test unwarranted", 3000, 2000, 0, None, None, None, None],
        [2024000002, "X c/o Jubilee", 4000, "not preauthorised", 1000, 2000, 0, None, None, None, None],  # QA split short
        [2024000003, "X c/o Jubilee", 2500, "", 2500, 0, 0, None, None, None, None],
    ])
    out = rr.run_workbook(f, out=tmp_path / "out.xlsx")
    from openpyxl import load_workbook
    ws = load_workbook(out)["Recon"]
    rows = [[c.value for c in r] for r in ws.iter_rows(min_row=2)]
    assert [r[8] for r in rows[:2]] == ["JHIL to pay", "Clinical rejection"]   # split line directly under
    assert sum(r[10] for r in rows) == 11500                                       # ties to the outstanding
    assert not any("not payable" in str(r[7]).lower() for r in rows)
    assert {"Summary", "Review", "Responsibility check"} <= set(load_workbook(out).sheetnames)


def test_run_recon_fully_paid_remittance_and_discount(tmp_path):
    import run_recon as rr
    f = tmp_path / "fp.xlsx"
    H = ["Invoice", "Scheme", "TotalInvoiceAmount", "CreditVoucherAmount", "Outstanding Amount",
         "PAYMENT_AMOUNT", "DISCOUNT AMOUNT", "DENIED AMOUNT", "JHIL", "Hospital part",
         rr.REMARKS_H, rr.SUMMARY_H, "Responsibility", "Responsibility Amount"]
    _book(f, H, [
        [2024000011, "Y c/o Jubilee", 1000, 1000, 1000, 1000, 0, 0, None, 1000, None, None, None, None],  # in remittance
        [2024000012, "Y c/o Jubilee", 2000, 1500, 75, 1425, 75, 0, None, 75, None, None, None, None],     # 5% of CV
        [2024000013, "Y c/o Jubilee", 2200, 2100, 10, 2090, 110, 0, None, 10, None, None, None, None],    # 5% of gross
        [2024000014, "Y c/o Jubilee", 900, 900, 900, 0, 0, 0, None, 900, None, None, None, None],         # not paid
    ], remit=[["Invoice No", "Net Amount", "Discount", "Denied"], [2024000011, 1000, 0, 0],
              [2024000011, 1000, 0, 0]])                                                                   # repeated line
    out = rr.run_workbook(f, out=tmp_path / "out.xlsx")
    from openpyxl import load_workbook
    ws = load_workbook(out)["Recon"]
    got = [(r[11].value, r[12].value, r[13].value) for r in ws.iter_rows(min_row=2)]
    H_ = rr.HOSPITAL
    assert got[0] == ("Fully Paid Allocate", H_, 1000)
    assert got[1] == ("Discount", H_, 75)
    assert got[2] == ("Discount", H_, 5) and got[3] == ("Discount on gross", "JUBILEE", 5)
    assert got[4] == ("JHIL to pay", "JUBILEE", 900)

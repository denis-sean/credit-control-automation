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

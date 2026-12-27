"""
Insurance Claims Reconciliation
===============================

Reconciles what a hospital billed an insurer against what the insurer loaded
and paid, then classifies every outstanding line into an action with a status,
a comment and who is responsible. Built from a real 940-invoice outpatient
rejected-claims reconciliation, generalised so the business rules live in
config/rules.json instead of the code.

Two ways in, matching how the work actually arrives:

  match     Start from scratch: hospital billing export + insurer claim
            statement + insurer remittance  ->  reconciliation workbook.
  classify  Start from an existing reconciliation someone hands you
            (Excel/CSV with remarks)  ->  the same workbook, actioned.

Usage:
  python claims_recon.py match --hospital sample_data/hospital_export.csv \
      --statement sample_data/insurer_statement.csv \
      --remittance sample_data/remittance.csv --out output/recon.xlsx

  python claims_recon.py classify --recon my_recon.xlsx --sheet RECON \
      --columns config/columns_example.json --out output/actioned.xlsx
"""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).parent
DEFAULT_RULES = HERE / "config" / "rules.json"
FLAG_FILL = PatternFill("solid", fgColor="FFFFC000")
HEAD_FONT = Font(bold=True)


# --------------------------------------------------------------------------
# Rules
# --------------------------------------------------------------------------
class Rules:
    def __init__(self, path: Path = DEFAULT_RULES):
        self.raw = json.loads(Path(path).read_text())
        self.tol = float(self.raw["tolerance"])
        self.status = self.raw["status"]
        self.comments = self.raw["comments"]
        self.labels = self.raw["labels"]
        self.rates = self.raw["consultation_rates"]
        self.branch_map = self.raw["branch_map"]
        self.copay_res = [re.compile(p, re.I) for p in self.raw["copay_patterns"]]
        self.remark_map = [(m["theme"], re.compile(m["pattern"], re.I)) for m in self.raw["remark_map"]]
        self.disc_rates = {k.lower(): float(v) for k, v in self.raw.get("discount", {}).get("rates", {}).items()}
        self.insurer = None   # set from --insurer
        self.disc_rate = None

    def set_insurer(self, name):
        self.insurer = (name or "").strip().lower() or None
        self.disc_rate = self.disc_rates.get(self.insurer) if self.insurer else None
        self.as_at = self.raw.get("as_at", "the latest statement")

    def scheme_copay(self, scheme) -> float | None:
        """Read the copay written into a scheme name, e.g. 'Copay 500', '... 1k'."""
        s = str(scheme or "")
        for rx in self.copay_res:
            m = rx.search(s)
            if m:
                v = float(m.group(1))
                if (m.lastindex and m.lastindex >= 2 and m.group(2)) or v < 10:
                    v *= 1000
                return v
        return None

    def theme(self, remark) -> str:
        r = "" if remark is None or (isinstance(remark, float) and pd.isna(remark)) else str(remark)
        if not r.strip(" :;.-"):
            return "No remark"
        for name, rx in self.remark_map:
            if rx.search(r):
                return name
        return "Other"


# --------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------
def norm_invoice(x) -> str:
    """Invoice numbers arrive as ints, floats ('2024...0.0') or text with spaces."""
    if pd.isna(x):
        return ""
    s = str(x).strip()
    s = re.sub(r"\.0+$", "", s)
    return re.sub(r"\s+", "", s)


def branch_year(inv: str, rules: Rules) -> tuple[str, str]:
    """First two digits = branch, next two = year (e.g. 1124... = Branch A, 2024)."""
    if len(inv) >= 4 and inv[:4].isdigit():
        return rules.branch_map.get(inv[:2], f"Prefix {inv[:2]}"), "20" + inv[2:4]
    return "Unknown", "Unknown"


def money(x) -> float:
    try:
        return float(x) if not pd.isna(x) else 0.0
    except (TypeError, ValueError):
        return 0.0


# --------------------------------------------------------------------------
# Stage 1: match (from scratch)
# --------------------------------------------------------------------------
def match(hospital: pd.DataFrame, statement: pd.DataFrame, remittance: pd.DataFrame,
          rules: Rules) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Returns (recon, insurer_only).
    recon: one row per hospital invoice with loaded/paid/outstanding and the
           insurer's remark, ready for classify().
    insurer_only: statement/remittance invoices with no hospital invoice.
    """
    h = hospital.copy()
    st = statement.copy()
    rm = remittance.copy()
    for df in (h, st, rm):
        df["invoice_key"] = df["invoice_no"].map(norm_invoice)

    # Remittance can hold several lines per invoice (part-payments, re-payments).
    # Aggregate to one row per invoice, keeping every EFT reference.
    rm["eft_ref"] = rm.apply(
        lambda r: f"EFT {norm_invoice(r['transfer_number'])} on "
                  f"{pd.to_datetime(r['payment_date']).strftime('%d/%m/%Y')} net {money(r['amount_paid']):,.2f}", axis=1)
    rm_agg = rm.groupby("invoice_key").agg(
        paid=("amount_paid", "sum"),
        payment_lines=("amount_paid", "size"),
        distinct_efts=("transfer_number", "nunique"),
        eft_refs=("eft_ref", "; ".join),
        remittance_reason=("reason", lambda s: "; ".join(sorted({str(x).strip(" :") for x in s.dropna() if str(x).strip(" :")}))),
    ).reset_index()
    if "discount" in rm.columns:   # the insurer's prompt-payment discount, if the remittance shows it
        rm_agg = rm_agg.merge(rm.groupby("invoice_key")["discount"].sum().rename("discount").reset_index(), on="invoice_key", how="left")

    # Statement: one row per invoice. If an invoice appears twice keep the first
    # and say so (the fan-out trap: a naive join would double-count it).
    st = st.sort_values("invoice_key")
    st["statement_dupes"] = st.groupby("invoice_key")["invoice_key"].transform("size")
    st1 = st.drop_duplicates("invoice_key", keep="first")

    recon = h.merge(st1[["invoice_key", "loaded_amount", "portal_status", "remark", "statement_dupes"]],
                    on="invoice_key", how="left")

    # Fallback match for statement lines whose invoice number didn't match:
    # same member, same date, same amount. Keep one match per hospital line.
    unmatched_h = recon["portal_status"].isna()
    st_left = st1[~st1["invoice_key"].isin(h["invoice_key"])]
    if unmatched_h.any() and len(st_left) and {"member_no", "invoice_date"} <= set(st_left.columns):
        cand = recon[unmatched_h].reset_index().merge(
            st_left, left_on=["member_no", "invoice_date", "credit_voucher"],
            right_on=["member_no", "invoice_date", "loaded_amount"], suffixes=("", "_st"))
        cand = cand.drop_duplicates("index", keep="first").drop_duplicates("invoice_key_st", keep="first")
        for _, c in cand.iterrows():
            i = c["index"]
            recon.loc[i, ["loaded_amount", "portal_status", "remark"]] = [c["loaded_amount_st"], c["portal_status_st"], c["remark_st"]]
            recon.loc[i, "match_note"] = f"Matched on member/date/amount to statement invoice {c['invoice_key_st']}"
            st_left = st_left[st_left["invoice_key"] != c["invoice_key_st"]]

    recon = recon.merge(rm_agg, on="invoice_key", how="left")
    recon["paid"] = recon["paid"].fillna(0.0)
    recon["payment_lines"] = recon["payment_lines"].fillna(0).astype(int)
    recon["outstanding"] = (recon["credit_voucher"] - recon["paid"]).round(2)

    def bucket(r):
        if pd.isna(r["portal_status"]) and r["payment_lines"] == 0:
            return "Not on insurer statement"
        if r["payment_lines"] > 1 and r["distinct_efts"] == 1:
            return "Paid more than once (same EFT listed twice?)"
        if r["payment_lines"] > 1 and r["outstanding"] < -rules.tol:
            return "Paid more than once"
        if abs(r["outstanding"]) <= rules.tol:
            return "Fully paid"
        if r["outstanding"] < 0:
            return "Overpaid"
        if r["paid"] > 0:
            return "Underpaid"
        return "Unpaid"
    recon["payment_bucket"] = recon.apply(bucket, axis=1)

    paid_keys = set(h["invoice_key"])
    ins_only = pd.concat([
        st_left.assign(source="statement")[["invoice_key", "loaded_amount", "portal_status", "remark", "source"]],
        rm_agg[~rm_agg["invoice_key"].isin(paid_keys)].assign(source="remittance")[["invoice_key", "paid", "eft_refs", "source"]],
    ], ignore_index=True)
    return recon, ins_only


# --------------------------------------------------------------------------
# Stage 2: classify (works on match() output or on an existing recon)
# --------------------------------------------------------------------------
def classify(recon: pd.DataFrame, rules: Rules) -> pd.DataFrame:
    """Adds theme, status, responsibility, comment and review flags."""
    df = recon.copy()
    S, C, L = rules.status, rules.comments, rules.labels
    tol = rules.tol

    # twins for duplicate checks: same member, date and amount on another invoice
    twin_of = {}
    if {"member_no", "invoice_date"} <= set(df.columns):
        g = df.groupby(["member_no", "invoice_date", "credit_voucher"])["invoice_key"].apply(list)
        for keys in g:
            if len(keys) > 1:
                for k in keys:
                    twin_of[k] = next(o for o in keys if o != k)

    out = {k: [] for k in ("theme", "status", "responsibility", "comment", "review")}
    splits = []   # (row position, hospital amount, insurer amount) for discounts taken on the gross
    for _, r in df.iterrows():
        theme = rules.theme(r.get("remark"))
        total, cv, paid, outst = money(r.get("total_invoice")), money(r.get("credit_voucher")), money(r.get("paid")), money(r.get("outstanding"))
        copay = rules.scheme_copay(r.get("scheme"))
        gap = total - cv
        flags = []
        status = resp = comment = None

        rate = rules.disc_rate
        disc = money(r.get("discount")) if rate else 0.0   # no agreed discount for this insurer: skip the check
        right_disc = round((rate or 0) * cv, 2)
        cur = r.get("current_outstanding")
        settled_now = cur is not None and not (isinstance(cur, float) and pd.isna(cur)) and abs(money(cur)) <= tol
        if settled_now:
            # balance is nil in the hospital system today: closed on our side
            status, resp, comment = S["fully_settled"], L["hospital"], C["fully_settled"].format(date=rules.as_at)
        elif outst <= tol:
            if abs(outst) <= tol:
                status, resp, comment = S["fully_paid_allocate"], L["hospital"], C["fully_paid"]
            else:
                status, resp, comment = S["overpaid"], L["hospital"], C["overpaid"].format(x=f"{-outst:,.2f}")
                flags.append("Paid more than the credit voucher: check excess before allocating.")
        elif disc and abs(outst - disc) <= tol:
            pct = f"{rate:.0%}"
            if abs(disc - right_disc) <= tol:
                status, resp, comment = S["discount"], L["hospital"], C["discount_ok"].format(rate=pct, x=f"{disc:,.2f}")
            elif total > cv + tol and abs(disc - rate * total) <= tol:
                # discount worked out on the gross bill: split into the correct part and the excess
                excess = round(disc - right_disc, 2)
                splits.append((len(out["theme"]), right_disc, excess))
                status, resp, comment = S["discount"], L["hospital"], C["discount_correct"].format(rate=pct)
            else:
                status, resp, comment = S["discount"], L["hospital"], C["discount_odd"].format(rate=pct)
                flags.append("Discount is not the agreed rate of the credit voucher or the gross: check the rate.")
        elif theme == "Copay":
            if copay is None:
                flags.append("No copay amount in scheme name: confirm the scheme's copay.")
                status, resp, comment = S["review"], L["hospital"], "Copay remark but scheme copay unknown."
            elif abs(gap - copay) <= tol:
                status, resp, comment = S["insurer_to_pay"], L["insurer"], C["copay_deducted"]
            elif gap <= tol:
                status, resp, comment = S["copay_not_collected"], L["hospital"], C["copay_not_coll"]
                flags.append("Copay not deducted at billing: confirm in system whether patient paid.")
            else:
                status, resp, comment = S["review"], L["hospital"], f"Deducted {gap:,.0f} at billing vs scheme copay {copay:,.0f}."
                flags.append("Deduction at billing does not match scheme copay.")
        elif theme == "Consultation":
            rate = rules.rates["specialist"] if total >= rules.rates["specialist"] - tol else rules.rates["general"]
            expected = rate - (copay or 0)
            if paid + tol < expected:
                status, resp, comment = S["insurer_to_pay"], L["insurer"], C["consult_under"].format(rate=rate)
                if total not in (rules.rates["specialist"], rules.rates["general"]):
                    flags.append("Invoice is not a plain consultation amount: confirm the consultation line.")
            else:
                status, resp, comment = S["review"], L["hospital"], "Consultation paid at expected rate. Check remaining balance."
                flags.append("Consultation limit remark but paid amount meets the rate.")
            if copay and gap < tol:
                status, resp, comment = S["copay_not_collected"], L["hospital"], C["copay_not_coll"]
                flags.append("Copay not deducted at billing: insurer cut may be the copay.")
        elif theme == "Eligibility":
            status, resp, comment = S["insurer_to_pay"], L["insurer"], C["eligible"]
        elif theme == "Policy":
            status, resp, comment = S["review"], L["hospital"], "Policy status questioned."
            flags.append("Policy lapsed/suspended/wrong: verify policy.")
        elif theme == "Clinical":
            status, resp, comment = S["clinical_review"], L["hospital"], C["clinical"]
        elif theme == "Deductible":
            status, resp, comment = S["deductibles"], L["hospital"], C["deductible"]
        elif theme == "No approval":
            status, resp, comment = S["no_approval"], L["hospital"], C["no_approval"]
        elif theme == "Documents":
            status, resp, comment = S["dispatch"], L["hospital"], C["dispatch"]
        elif theme == "Duplicate":
            twin = twin_of.get(r["invoice_key"])
            if twin:
                status, resp, comment = S["duplicate"], L["hospital"], C["possible_dup"].format(twin=twin)
                flags.append("Same member, date and amount on another invoice.")
            else:
                status, resp, comment = S["insurer_to_pay"], L["insurer"], C["no_duplicate"]
        elif theme in ("Paid", "No remark") and paid > 0:
            loaded = money(r.get("loaded_amount"))
            refs = r.get("eft_refs") or ""
            comment = f"Underpaid by {outst:,.2f}. Paid {paid:,.2f}" + (f" ({refs})" if refs else "") + "."
            if loaded and loaded + tol < cv:
                status, resp = S["not_billed"], L["hospital"]
                comment += f" Insurer loaded {loaded:,.2f} vs {cv:,.2f} billed."
            else:
                status, resp = S["insurer_to_pay"], L["insurer"]
        elif paid <= tol and r.get("payment_bucket") == "Unpaid" and theme in ("No remark", "Other"):
            status, resp, comment = S["not_paid"], L["insurer"], C["not_paid"]
        elif r.get("payment_bucket") == "Not on insurer statement":
            status, resp, comment = S["dispatch"], L["hospital"], C["not_loaded"]
        else:
            status, resp, comment = S["review"], L["hospital"], f"Unclassified remark ({theme})."
            flags.append("Remark not covered by the remark map: classify by hand and add the wording to rules.json.")

        if str(r.get("payment_bucket", "")).startswith("Paid more than once"):
            flags.append(r["payment_bucket"] + ".")

        out["theme"].append(theme)
        out["status"].append(status)
        out["responsibility"].append(resp)
        out["comment"].append(comment)
        out["review"].append(" ".join(flags))

    for k, v in out.items():
        df[k] = v
    df["responsibility_amount"] = df["outstanding"].clip(lower=0)
    if splits:
        df = df.reset_index(drop=True)
        extra = []
        for pos, hosp, ins in splits:
            df.loc[pos, "responsibility_amount"] = hosp
            line = df.loc[pos].copy()
            line["status"], line["responsibility"] = S["discount_on_gross"], L["insurer"]
            line["comment"] = C["discount_gross"].format(x=f"{ins:,.2f}")
            line["responsibility_amount"] = ins
            line["split_of"] = df.loc[pos, "invoice_key"]
            extra.append((pos, line))
        rows = [df.loc[[i]] for i in range(len(df))]
        for pos, line in sorted(extra, key=lambda x: -x[0]):
            rows.insert(pos + 1, line.to_frame().T)   # split line sits directly under its invoice
        df = pd.concat(rows, ignore_index=True)
    bys = df["invoice_key"].map(lambda k: branch_year(k, rules))
    df["branch"] = [b for b, _ in bys]
    df["year"] = [y for _, y in bys]
    return df


# --------------------------------------------------------------------------
# Output
# --------------------------------------------------------------------------
RECON_COLS = ["invoice_key", "branch", "year", "invoice_date", "patient_name", "member_no", "scheme",
              "total_invoice", "credit_voucher", "loaded_amount", "paid", "discount", "outstanding", "current_outstanding",
              "payment_bucket", "portal_status", "remark", "theme",
              "comment", "status", "responsibility", "responsibility_amount", "review", "eft_refs"]


def write_report(df: pd.DataFrame, out: Path, insurer_only: pd.DataFrame | None = None) -> dict:
    out = Path(out)
    out.parent.mkdir(parents=True, exist_ok=True)
    cols = [c for c in RECON_COLS if c in df.columns]
    recon = df[cols].copy()

    pivot = pd.pivot_table(df, values="responsibility_amount", index="status", columns="responsibility",
                           aggfunc="sum", fill_value=0, margins=True, margins_name="Grand Total").round(2)
    counts = df.groupby(["status", "responsibility"]).size().rename("invoices").reset_index()
    by_branch = pd.pivot_table(df, values="outstanding", index="year", columns="branch",
                               aggfunc="sum", fill_value=0, margins=True, margins_name="Total").round(2)

    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        pivot.to_excel(xw, sheet_name="SUMMARY", startrow=1)
        r0 = len(pivot) + 4
        counts.to_excel(xw, sheet_name="SUMMARY", startrow=r0, index=False)
        by_branch.to_excel(xw, sheet_name="SUMMARY", startrow=r0 + len(counts) + 3)
        recon.to_excel(xw, sheet_name="RECON", index=False)
        # line-by-line breakdowns behind the summary
        for name, mask in [
            ("Underpaid", df["payment_bucket"].eq("Underpaid")),
            ("Overpaid", df["payment_bucket"].str.contains("Overpaid|more than once", na=False)),
            ("Not on statement", df["payment_bucket"].eq("Not on insurer statement")),
            ("To Review", df["review"].astype(str).str.len() > 0),
        ]:
            df.loc[mask, cols].to_excel(xw, sheet_name=name, index=False)
        for st in sorted(df["status"].dropna().unique()):
            df.loc[df["status"] == st, cols].to_excel(xw, sheet_name=f"S - {st}"[:31], index=False)
        if insurer_only is not None and len(insurer_only):
            insurer_only.to_excel(xw, sheet_name="Insurer only", index=False)

    # formatting: bold headers, widths, highlight + note on rows needing review
    wb = load_workbook(out)
    wb["SUMMARY"]["A1"] = "Outstanding by status and responsibility"
    wb["SUMMARY"]["A1"].font = Font(bold=True, size=13)
    for ws in wb.worksheets:
        for c in ws[1 if ws.title != "SUMMARY" else 2]:
            c.font = HEAD_FONT
        for i, col in enumerate(ws.iter_cols(min_row=1, max_row=min(ws.max_row, 200)), 1):
            width = max((len(str(c.value)) for c in col if c.value is not None), default=8)
            ws.column_dimensions[get_column_letter(i)].width = min(max(10, width + 2), 60)
        if ws.title != "SUMMARY":
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
    ws = wb["RECON"]
    rev_col = cols.index("review") + 1 if "review" in cols else None
    com_col = cols.index("comment") + 1 if "comment" in cols else None
    flagged = 0
    if rev_col:
        for r in range(2, ws.max_row + 1):
            note = ws.cell(r, rev_col).value
            if note:
                flagged += 1
                for j in range(1, ws.max_column + 1):
                    ws.cell(r, j).fill = FLAG_FILL
                if com_col:
                    ws.cell(r, com_col).comment = Comment("REVIEW: " + note, "claims_recon")
    wb.save(out)
    return {"lines": len(df), "flagged": flagged, "outstanding": round(float(df["outstanding"].sum()), 2)}


# --------------------------------------------------------------------------
# Loading an existing recon (classify mode)
# --------------------------------------------------------------------------
def load_existing(path: Path, sheet: str | None, colmap: dict) -> pd.DataFrame:
    """Read someone else's recon and rename its columns to the tool's names."""
    if str(path).lower().endswith((".xlsx", ".xlsm", ".xls")):
        raw = pd.read_excel(path, sheet_name=sheet or 0)
    else:
        raw = pd.read_csv(path)
    missing = [v for v in colmap.values() if v not in raw.columns]
    if missing:
        raise SystemExit(f"Columns not found in {path}: {missing}. Fix the column map.")
    df = raw[list(colmap.values())].rename(columns={v: k for k, v in colmap.items()})
    df = df[df["invoice_no"].notna()].copy()
    df["invoice_key"] = df["invoice_no"].map(norm_invoice)
    df = df[df["invoice_key"].str.fullmatch(r"\d+")]
    for c in ("total_invoice", "credit_voucher", "paid", "outstanding", "loaded_amount"):
        if c in df:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0)
    if "outstanding" not in df:
        df["outstanding"] = df["credit_voucher"] - df["paid"]
    if "payment_bucket" not in df:
        df["payment_bucket"] = ""
    return df


def load_raw(hospital, statement, remittance, rules_path):
    """Clean raw files of any layout into the shapes match() expects."""
    from clean_statements import Cleaner, read_any
    cl = Cleaner(rules_file=rules_path)

    def one(path):
        sheets = read_any(Path(path))
        biggest = max(sheets.values(), key=len)  # the data sheet, not a cover sheet
        return cl.clean(biggest, source=Path(path).name)

    h, st, rm = one(hospital), one(statement), one(remittance)
    h = h.assign(member_no=h.get("member_key", h.get("member_no")))
    if "total_invoice" not in h or h["total_invoice"].isna().all():
        h["total_invoice"] = h["credit_voucher"]
    st = st.assign(member_no=st.get("member_key", ""),
                   loaded_amount=st["loaded_amount"] if "loaded_amount" in st else st.get("credit_voucher"),
                   portal_status=st.get("portal_status", ""), remark=st.get("remark", ""))
    rm = rm.rename(columns={"paid": "amount_paid", "remark": "reason"})
    for c, d in (("reason", ""), ("transfer_number", ""), ("payment_date", pd.NaT)):
        if c not in rm:
            rm[c] = d
    rm = rm[rm["amount_paid"].notna()]
    return h, st, rm


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--rules", default=str(DEFAULT_RULES), help="rules JSON (default config/rules.json)")
    ap.add_argument("--insurer", default=None,
                    help="insurer name, e.g. jubilee: turns on that insurer's discount check if it has a rate in the rules")
    sub = ap.add_subparsers(dest="mode", required=True)
    m = sub.add_parser("match", help="from scratch: hospital export + insurer statement + remittance")
    m.add_argument("--hospital", required=True)
    m.add_argument("--statement", required=True)
    m.add_argument("--remittance", required=True)
    m.add_argument("--out", default="output/claims_recon.xlsx")
    m.add_argument("--raw", action="store_true",
                   help="inputs are raw insurer/ledger files in any layout: clean them first (clean_statements.py)")
    c = sub.add_parser("classify", help="action an existing recon")
    c.add_argument("--recon", required=True)
    c.add_argument("--sheet", default=None)
    c.add_argument("--columns", required=True, help="JSON mapping tool column -> your column header")
    c.add_argument("--out", default="output/claims_recon_actioned.xlsx")
    a = ap.parse_args(argv)
    rules = Rules(Path(a.rules))
    rules.set_insurer(a.insurer)

    if a.mode == "match":
        if a.raw:
            h, st, rm = load_raw(a.hospital, a.statement, a.remittance, a.rules)
        else:
            rd = lambda p: pd.read_csv(p, parse_dates=[c for c in ("invoice_date", "payment_date") if c in pd.read_csv(p, nrows=0).columns])
            h, st, rm = rd(a.hospital), rd(a.statement), rd(a.remittance)
        recon, ins_only = match(h, st, rm, rules)
        res = write_report(classify(recon, rules), Path(a.out), ins_only)
    else:
        colmap = json.loads(Path(a.columns).read_text())
        res = write_report(classify(load_existing(Path(a.recon), a.sheet, colmap), rules), Path(a.out))
    print(f"{res['lines']} lines | outstanding {res['outstanding']:,.2f} | {res['flagged']} flagged for review -> {a.out}")


if __name__ == "__main__":
    main()

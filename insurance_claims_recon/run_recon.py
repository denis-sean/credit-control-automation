"""
run_recon.py - one step from an insurer recon (or two statements) to the
finished workbook, done the way the credit control team does it by hand.

WHAT YOU GIVE IT
  * ONE workbook that is already a recon. The script works out which kind:
      - "partially payable"  (has the insurer / hospital split columns, e.g. JHIL + hospital part)
      - "fully paid"         (has a remittance sheet to prove payments against)
      - "rejected"           (APA style: insurer remarks + a hospital status column)
  * or TWO/THREE files from scratch: the hospital ledger plus the insurer
    statement and/or remittance. These are cleaned, matched and classified.

WHAT YOU GET BACK  (a copy, saved as <file>_done.xlsx; your original is untouched)
  * Your own sheet and columns, with these filled in on every line:
      <Hospital> Remarks  - short, plain comment
      <Hospital> Summary  - the status (the section the line belongs to)
      Responsibility      - insurer (e.g. JUBILEE) or the hospital
      Responsibility Amount - the money on that line
    Where one invoice has two outcomes it is split into two lines, the new
    line directly under the original, and the two always add up to the
    original outstanding.
  * Lines that need your eye are highlighted (no cell comments).
  * Extra sheets inside the same workbook:
      Summary               - pivot of Responsibility Amount by status x
                              responsibility (one pivot, double-click to drill
                              down). Built through Excel if it is installed.
      Review                - every highlighted line and why
      Responsibility check  - every invoice: original vs allocated amount
      Remittance check / Discounts / Declines  - for fully paid recons
      Remark groups         - for rejected recons

HOW TO RUN IN PYCHARM
  1. pip install openpyxl pandas pywin32        (pywin32 builds the real pivot)
  2. Set INPUT_FILES below, e.g.  INPUT_FILES = [r"C:\\Work\\Jubilee_fully_paid.xlsx"]
     For "Action by" files also set WHO = "Dennis".
  3. Right-click this file > Run.
  Or from the terminal:
      python run_recon.py my_recon.xlsx
      python run_recon.py my_recon.xlsx --who Dennis --insurer jubilee
      python run_recon.py ledger.xlsx statement.xlsx remittance.xlsx

Rules are as trained in Dec 2026 and are meant to change: wording lives in
WORDING below and in config/rules.json. Your hospital's own names (its label
in Responsibility, its column headers) live in config/local_settings.json,
which stays on your computer and is never uploaded (see local_settings_example.json). Nothing is called "not payable":
hospital lines are put in their section pending management review.
"""
from __future__ import annotations

import argparse
import copy
import datetime as dt
import re
import sys
from collections import Counter, OrderedDict, defaultdict
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook
from openpyxl.formula.translate import Translator
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

# ============================================================== SETTINGS
INPUT_FILES: list[str] = []   # e.g. [r"C:\Work\partially_payable.xlsx"]
WHO = ""                      # whose rows to work when the file has an "Action by" column
INSURER = ""                  # jubilee / apa / ... ; blank = work it out from the file
AS_AT = ""                    # date of the refreshed system balance, e.g. "22/12/2026"; blank = from header or today
OVERWRITE = False             # False: lines that already have a status are kept as you left them

INSURERS = {
    # key: label in Responsibility, short name in remarks, "to pay" status, prompt-payment discount rate
    "jubilee": dict(label="JUBILEE", short="Jubilee", to_pay="JHIL to pay", discount=0.05),
    "apa": dict(label="APA", short="APA", to_pay="APA to pay", discount=None),
    "madison": dict(label="MADISON", short="Madison", to_pay="Madison to pay", discount=None),
    "britam": dict(label="BRITAM", short="Britam", to_pay="Britam to pay", discount=None),
    "cic": dict(label="CIC", short="CIC", to_pay="CIC to pay", discount=None),
    "aar": dict(label="AAR", short="AAR", to_pay="AAR to pay", discount=None),
    "old mutual": dict(label="OLD MUTUAL", short="Old Mutual", to_pay="Old Mutual to pay", discount=None),
    "sanlam": dict(label="SANLAM", short="Sanlam", to_pay="Sanlam to pay", discount=None),
    "parliament": dict(label="PARLIAMENT", short="Parliament", to_pay="Parliament to pay", discount=None),
}
HOSPITAL = "HOSPITAL"          # replaced by "hospital_label" in config/local_settings.json
HOSP_NAME = "Hospital"         # replaced by "hospital_name": used in new column headers
TOL = 0.5                     # KES: amounts within this are treated as equal
INVOICE_PREFIXES = ("10", "11", "13", "20")   # branch codes at the start of an invoice number

# Colours
ORANGE = PatternFill("solid", fgColor="FFC000")     # needs review
CLIN = PatternFill("solid", fgColor="FF9999")       # declined - clinical
APPR = PatternFill("solid", fgColor="9BC2E6")       # declined - no approval
OTHER = PatternFill("solid", fgColor="CCC0DA")      # declined - other
GREEN = PatternFill("solid", fgColor="C6EFCE")      # discount split pair

# Wording. {ins} = insurer short name, {x} = amount, {date} = system balance date.
WORDING = {
    # fully paid (remittance proof)
    "fully_paid": ("Fully Paid Allocate", "Fully paid in {ins} remittance. Allocate payment.", "H"),
    "settled": ("Fully Settled", "Fully settled in system as at {date}.", "H"),
    "settled_over": ("Fully Settled", "Fully settled in system as at {date}. {ins} paid above CV, check excess.", "H"),
    "part_settled": ("Fully Settled", "Part settled in system as at {date}.", "H"),
    "credit_balance": ("Allocation Issue", "Settled in system with a credit balance of {x}. Correct allocation.", "H"),
    "overpaid": ("Overpaid", "Overpaid by {x}. Check excess before allocating.", "H"),
    "paid_above_cv": ("Overpaid", "Paid above CV in {ins} remittance. Allocate and check excess.", "H"),
    "disc_ok": ("Discount", "Fully paid less {rate} discount of {x}.", "H"),
    "disc_plain": ("Discount", "Fully paid less discount of {x}.", "H"),
    "disc_correct": ("Discount", "Correct {rate} discount on CV.", "H"),
    "disc_gross": ("Discount on gross", "Discount taken on gross, not CV. {ins} to refund {x}.", "I"),
    "disc_odd": ("Discount", "Discount not {rate} of CV. Check rate.", "H"),
    "underpaid": ("Underpaid", "Underpaid by {x}. {ins} to pay balance.", "I"),
    "not_paid": ("{to_pay}", "Not yet paid. {ins} to pay.", "I"),
    "share_remit": ("{ins} to share remittance", "Not in remittance. {ins} to share remittance.", "I"),
    "declined": ("Declined - {cls}", "Declined {x}{why}. Check for approval.", "H"),
    "self_pay": ("Declined - Other", "Declined {x} as self pay. Confirm copay was collected.", "H"),
    # partially payable
    "pp_jub": ("{to_pay}", "Partially payable. {ins} to pay balance.", "I"),
    "pp_approval": ("{to_pay}", "Approval issued. {ins} to pay.", "I"),
    "pp_max": ("No approval", "Approved at maximum. Balance not approved. Pending management review.", "H"),
    "pp_discuss": ("To discuss", "Doctor charges to discuss. Confirm who pays.", "H"),
    "pp_credit": ("Credit Note", "Pharmacy return. Credit note.", "H"),
    "pp_Clinical": ("Clinical rejection", "Clinical rejection noted. Pending management review.", "H"),
    "pp_No approval": ("No approval", "Not preauthorised. Pending management review.", "H"),
    "pp_Exclusion": ("Exclusion", "Exclusion noted. Pending management review.", "H"),
    "pp_Billing": ("Billing error", "Billing error noted. Pending management review.", "H"),
    "pp_Copay": ("Copay not collected", "Copay portion not collected. Pending management review.", "H"),
    "pp_Other": ("Other", "Hospital portion noted. Pending management review.", "H"),
}

# Column names (first match wins; case and spacing ignored). "*" = starts with.
COLS = {
    "invoice": ["Invoice", "Invoice No", "Invoice Number", "InvoiceNo"],
    "patient": ["Patient Name", "Claimant Name"],
    "scheme": ["Scheme"],
    "total": ["TotalInvoiceAmount", "Total Invoice Amount", "Total Invoice", "GROSSAMOUNT"],
    "cv": ["CreditVoucherAmount", "Credit Voucher Amount", "Credit Voucher"],
    "outstanding": ["Outstanding Amount", "Outstanding", "Balance"],
    "current": ["Current Outstanding*", "Current Balance*", "Updated Outstanding*"],
    "paid": ["PAYMENT_AMOUNT", "PAID AMOUNT", "Amount Paid", "Paid"],
    "discount": ["DISCOUNT AMOUNT", "Discount Amount", "Discount"],
    "denied": ["DENIED AMOUNT", "Denied Amount", "Denied"],
    "inv_status": ["INVOICESTATUS"],
    "transfer": ["TRANSFERNUMBER", "EFT No.", "EFT No"],
    "reasons": ["REASONTEXT", "CURACELDECLINEREASON", "REASONTEXT2", "CURACELDECLINEREASON2"],
    "qa": ["QA COMMENTS", "QA Comment"],
    "jhil": ["JHIL", "Insurer part", "Payable"],
    "hosp_part": ["Hospital part", "Hospital"],
    "shared": ["Shared"],
    "decision": ["Submitted on*", "Decision", "Pre decision"],
    "action_by": ["Action by", "Action By", "Done by"],
    "remark": ["Remarks", "Insurer Remarks", "Remark"],
    # output columns
    "out_remarks": ["Hospital Remarks", "Hospital Comments"],
    "out_summary": ["Hospital Summary", "Hospital Status"],
    "out_resp": ["Responsibility"],
    "out_amount": ["Responsibility Amount"],
}
SYSTEM_SHEET_WORDS = ["updated", "statement", "ledger"]   # sheet names that hold a refreshed system balance


def _load_local():
    """Hospital-specific names from config/local_settings.json (kept off GitHub)."""
    global HOSPITAL, HOSP_NAME
    import json
    p = HERE / "config" / "local_settings.json"
    if not p.exists():
        return
    d = json.loads(p.read_text(encoding="utf-8"))
    HOSPITAL = d.get("hospital_label", HOSPITAL)
    HOSP_NAME = d.get("hospital_name", HOSP_NAME)
    for k, names in d.get("columns", {}).items():
        COLS[k] = list(names) + [n for n in COLS.get(k, []) if n not in names]
    SYSTEM_SHEET_WORDS.extend(d.get("system_sheet_words", []))
    for k, v in d.get("insurers", {}).items():
        INSURERS[k] = v


_load_local()
OUT_HEADERS = {"out_remarks": f"{HOSP_NAME} Remarks", "out_summary": f"{HOSP_NAME} Summary",
               "out_resp": "Responsibility", "out_amount": "Responsibility Amount"}
SUMMARY_H, REMARKS_H = OUT_HEADERS["out_summary"], OUT_HEADERS["out_remarks"]
# ============================================================== END SETTINGS


# -------------------------------------------------------------- small helpers
REMIT = re.compile(r"rem+it+", re.I)     # remittance / remmittance / remitance


def is_remit(title) -> bool:
    return bool(REMIT.search(str(title))) and "check" not in str(title).lower()


def _n(s) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()


def same_person(a, b) -> bool:
    """Denis / Dennis / DENIS all match."""
    k = lambda x: re.sub(r"(.)\1+", r"\1", _n(x))
    return bool(_n(a)) and k(a) == k(b)


def num(v) -> float:
    if isinstance(v, bool):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except (TypeError, ValueError):
        return 0.0


def is_num(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def f(x: float) -> str:
    x = round(float(x), 2)
    return f"{x:,.0f}" if abs(x - round(x)) < 0.005 else f"{x:,.2f}".rstrip("0").rstrip(".")


INV_RX = re.compile(r"(?<!\d)((?:%s)(?:1[89]|2\d)\d{6,7})(?!\d)" % "|".join(INVOICE_PREFIXES))


def inv_key(v) -> str | None:
    if v is None:
        return None
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    m = INV_RX.search(s)
    if m:
        return m.group(1)
    s = re.sub(r"\.0$", "", s)
    return s if s.isdigit() else None


class Header:
    """Column lookup by name for one sheet (1-based column numbers)."""

    def __init__(self, ws):
        self.names = [c.value for c in ws[1]]
        self.idx = {}
        for i, h in enumerate(self.names, start=1):
            self.idx.setdefault(_n(h), i)

    def find(self, key) -> int | None:
        for name in COLS.get(key, [key]):
            if name.endswith("*"):
                p = _n(name[:-1])
                for h, i in self.idx.items():
                    if h.startswith(p):
                        return i
            elif _n(name) in self.idx:
                return self.idx[_n(name)]
        return None

    def find_action_by(self, wv, max_row) -> int | None:
        """'Action by' column, or a blank-headed column holding only a few people's names."""
        i = self.find("action_by")
        if i:
            return i
        for j, name in enumerate(self.names, start=1):
            if name not in (None, ""):
                continue
            vals = [wv.cell(r, j).value for r in range(2, min(max_row, 400) + 1)]
            vals = [v for v in vals if v not in (None, "")]
            if vals and all(isinstance(v, str) and re.fullmatch(r"[A-Za-z][A-Za-z .'-]{1,30}", v.strip()) for v in vals) \
                    and len(set(v.strip().lower() for v in vals)) <= 6:
                return j
        return None

    def find_all(self, key) -> list[int]:
        return [self.idx[_n(n)] for n in COLS.get(key, []) if _n(n) in self.idx]


# -------------------------------------------------------------- the output plan
class Line:
    """One output row: a source row plus what to write on it."""

    def __init__(self, src: int, inv=None):
        self.src, self.inv = src, inv
        self.remark = self.summary = self.resp = None
        self.amount = None
        self.fill = None
        self.review = []      # reasons to look at it
        self.touch = False    # write the four output columns

    def set(self, summary, remark, resp, amount, fill=None, review=None):
        self.summary, self.remark, self.resp, self.amount = summary, remark, resp, round(amount, 2)
        self.touch = True
        if fill is not None:
            self.fill = fill
        if review:
            self.review.append(review)
            self.fill = self.fill or ORANGE
        return self


def word(key, ins, **kw):
    """Return (summary, remark, responsibility) from WORDING."""
    summary, remark, who = WORDING[key]
    ctx = dict(ins=ins["short"], to_pay=ins["to_pay"], rate=f"{(ins.get('discount') or 0):.0%}", **kw)
    return summary.format(**ctx), remark.format(**ctx), (ins["label"] if who == "I" else HOSPITAL)


def put(line, key, ins, amount, fill=None, review=None, **kw):
    s, r, who = word(key, ins, **kw)
    return line.set(s, r, who, amount, fill, review)


PLACEHOLDER_STATUS = {"", "rejected", "pending", "review", "to review", "open", "partially payable", "fully paid"}


def keep_if_worked(line, wv, h, r) -> bool:
    """A line you already worked (has a real status) is kept as it is, unless OVERWRITE."""
    cs, cr, ca = h.find("out_summary"), h.find("out_resp"), h.find("out_amount")
    blank = lambda c: (not c) or _n(wv.cell(r, c).value) in PLACEHOLDER_STATUS or "/" in str(wv.cell(r, c).value)
    if OVERWRITE or blank(cs) or (cr and blank(cr)) or (ca and blank(ca)):
        return False
    line.kept = True
    line.amount = num(wv.cell(r, ca).value) if ca else num(wv.cell(r, h.find("outstanding")).value)
    return True


# -------------------------------------------------------------- reading inputs
def pick_recon_sheet(wb):
    best, rows = None, -1
    for ws in wb.worksheets:
        name = ws.title.lower()
        if is_remit(name) or any(k in name for k in ("summary", "check", "discount", "review", "statement", "smart")):
            continue
        h = Header(ws)
        if h.find("invoice") and h.find("outstanding") and ws.max_row > rows:
            best, rows = ws, ws.max_row
    if best is None:
        sys.exit("No recon sheet found (needs an Invoice and an Outstanding Amount column).")
    return best


def detect_mode(wb, ws, h, wv=None):
    if h.find("jhil") and h.find("hosp_part"):
        wv = wv or ws
        cj, cm = h.find("jhil"), h.find("hosp_part")
        rows = range(2, ws.max_row + 1)
        filled = sum(1 for r in rows if is_num(wv.cell(r, cj).value) and wv.cell(r, cj).value != 0)
        if filled >= 0.2 * max(1, ws.max_row - 1):      # the insurer part of the split is actually used
            return "partial"
    if any(is_remit(s.title) for s in wb.worksheets) and h.find("cv") and h.find("out_amount"):
        return "fully_paid"
    if h.find("remark") and h.find("out_summary"):
        return "rejected"
    if any(is_remit(s.title) for s in wb.worksheets) and h.find("cv"):
        return "fully_paid"
    sys.exit("Could not tell what kind of recon this is. Expected insurer/hospital split columns (partially payable), "
             "a remittance sheet (fully paid) or insurer Remarks plus a hospital status column (rejected).")


def detect_insurer(values_ws, h, name_hint=""):
    if INSURER:
        return INSURERS.get(INSURER.lower()) or dict(label=INSURER.upper(), short=INSURER.title(),
                                                    to_pay=f"{INSURER.title()} to pay", discount=None)
    text = name_hint.lower()
    sc = h.find("scheme")
    if sc:
        for r in range(2, min(values_ws.max_row, 60) + 1):
            text += " " + str(values_ws.cell(r, sc).value or "").lower()
    for c in (1, 2):
        text += " " + str(values_ws.cell(2, c).value or "").lower()
    for key, ins in INSURERS.items():
        if key in text or (key == "jubilee" and ("jubliee" in text or "jhil" in text)):
            return ins
    return dict(label="INSURER", short="Insurer", to_pay="Insurer to pay", discount=None)


def remittance_totals(wb):
    """Per invoice: net paid, discount, denied, lines, credit notes (exact repeated lines counted once)."""
    sh = next((s for s in wb.worksheets if is_remit(s.title)), None)
    if sh is None:
        return {}, 0, None
    rows = list(sh.iter_rows(values_only=True))
    if not rows:
        return {}, 0, sh.title
    head = [_n(x) for x in rows[0]]

    def col(*names):
        for n in names:
            if _n(n) in head:
                return head.index(_n(n))
        return None
    ci = [i for i, x in enumerate(head) if x.startswith("invoice no") or x in ("invoice", "invoiceef")]
    cnet = col("Net Amount", "AMOUNT PAID", "Net Paid", "Amount Paid")
    cdis, cden = col("Discount", "DISC. AMOUNT"), col("Denied", "INADMISSIBLE AMOUNT")
    crsn = col("Reason Desc", "REASON FOR REJECTION", "Reason")
    seen, repeats, out = set(), 0, {}
    for r in rows[1:]:
        if all(v is None for v in r):
            continue
        t = tuple(r)
        if t in seen:
            repeats += 1
            continue
        seen.add(t)
        key = next((inv_key(r[i]) for i in ci if inv_key(r[i])), None)
        if not key:
            continue
        d = out.setdefault(key, dict(net=0.0, disc=0.0, denied=0.0, lines=0, cn=0, reason=set()))
        d["net"] += num(r[cnet]) if cnet is not None else 0
        d["disc"] += num(r[cdis]) if cdis is not None else 0
        d["denied"] += num(r[cden]) if cden is not None else 0
        d["lines"] += 1
        d["cn"] += int(any("credit" in str(r[i]).lower() for i in ci))
        if crsn is not None and r[crsn]:
            d["reason"].add(str(r[crsn]).strip())
    return out, repeats, sh.title


def system_balances(wb, recon_title):
    """Refreshed system balances from a sheet like 'Updated Statement 22.12.2026'."""
    for sh in wb.worksheets:
        t = sh.title.lower()
        if sh.title == recon_title or is_remit(t) or "summary" in t or "check" in t:
            continue
        if any(w in t for w in SYSTEM_SHEET_WORDS):
            h = Header(sh)
            ci, co = h.find("invoice"), h.find("outstanding")
            if ci and co:
                bal = {}
                for r in sh.iter_rows(min_row=2, values_only=True):
                    k = inv_key(r[ci - 1])
                    if k:
                        bal[k] = r[co - 1]
                m = re.search(r"(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})", sh.title)
                return bal, (f"{int(m.group(1)):02d}/{int(m.group(2)):02d}/{m.group(3)}" if m else None)
    return None, None


def as_at_from(text):
    m = re.search(r"(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})", str(text or ""))
    return f"{int(m.group(1)):02d}/{int(m.group(2)):02d}/{m.group(3)}" if m else None


# -------------------------------------------------------------- declines (reason text)
AUTH = re.compile(r"Auth Type:[^,]*,\s*Token:[^,]*,\s*Biometric Verified\?:\s*\w*,?", re.I)
APPROVAL = re.compile(r"approv|pre.?auth|\blou\b|undertaking|not authori[sz]ed|authori[sz]ation required|no auth", re.I)
CLIN_RX = re.compile(r"\(\s*[\d\.]+\s*\*\s*-?[\d\.]+\s*=|tab|syrup|susp|drop|cream|lotion|gel|nebul|syringe|inj|"
                     r"cap\b|caps|vial|solution|ointment|spray|inhaler|supposit|glove|cannula|lab|test|scan|x-?ray|"
                     r"indicat|\bdx\b|diagnos|dme|not covered|not payable|clinical|medic|drug|vaccin|exclu", re.I)


def reason_text(*parts):
    t = " ".join(str(p) for p in parts if p not in (None, "", "?", "None", "nan"))
    t = AUTH.sub(" ", t)
    t = re.sub(r"(?<![A-Za-z])(APPROVED|DECLINED|PENDING|REJECTED)(?![A-Za-z])", " ", t)
    t = re.sub(r"(?<![\d.])0(?![\d.])", " ", t)
    t = re.sub(r"[\s,?]+", " ", t).strip()
    w = t.split(" ")
    if len(w) % 2 == 0 and w[:len(w) // 2] == w[len(w) // 2:]:
        t = " ".join(w[:len(w) // 2])
    return t


def decline_class(t):
    if not t or re.search(r"self pay", t, re.I):
        return "Other"
    if APPROVAL.search(t):
        return "No approval"
    if re.search(r"consultation", t, re.I) and t.count("=") <= 1 and not re.search(r"indicat|diagnos|\bdx\b", t, re.I):
        return "Other"
    return "Clinical" if CLIN_RX.search(t) else "Other"


def short_reason(t, n=45):
    items = re.findall(r"([A-Z][A-Z0-9 \-/\.%]{2,}?)\s*\(\s*[\d\.]+\s*\*", t)
    s = ", ".join(dict.fromkeys(i.strip().title() for i in items)) if items else \
        (t[:1].upper() + t[1:].lower() if t.isupper() or t.islower() else t)
    return (s[:n].rstrip(" ,") + "...") if len(s) > n else s


# -------------------------------------------------------------- mode: fully paid
def do_fully_paid(wb, ws, wv, h, ins, notes):
    rem, repeats, rem_sheet = remittance_totals(wb)
    notes.append(f"Remittance sheet '{rem_sheet}': {len(rem)} invoices"
                 + (f", {repeats} repeated lines counted once" if repeats else "") + ".")
    c = {k: h.find(k) for k in ("invoice", "total", "cv", "outstanding", "current", "paid", "discount",
                                "denied", "inv_status", "transfer")}
    reasons = h.find_all("reasons")
    bal, bal_date = (None, None)
    if not c["current"]:
        bal, bal_date = system_balances(wb, ws.title)
        if bal is not None:
            notes.append(f"System balances read from the updated statement sheet ({len(bal)} invoices).")
    as_at = AS_AT or as_at_from(h.names[c["current"] - 1] if c["current"] else "") or bal_date \
        or dt.date.today().strftime("%d/%m/%Y")
    rate = ins.get("discount")
    plan, extra = [], {"remit": [], "disc": [], "decl": []}
    for r in range(2, ws.max_row + 1):
        line = Line(r, inv_key(wv.cell(r, c["invoice"]).value))
        plan.append(line)
        if not line.inv or keep_if_worked(line, wv, h, r):
            continue
        g = lambda k: wv.cell(r, c[k]).value if c[k] else None
        cv, tot, out = num(g("cv")), num(g("total")), num(g("outstanding"))
        line.exp = out
        q, den, pay = num(g("discount")), num(g("denied")), num(g("paid"))
        cur = g("current") if c["current"] else (bal.get(line.inv) if bal is not None else None)
        z = rem.get(line.inv)
        net = z["net"] if z else None

        # 1. refreshed system balance
        if cur is not None:
            settled = (isinstance(cur, str) and "settled" in cur.lower()) or (is_num(cur) and abs(cur) <= TOL)
            if settled:
                key = "settled_over" if (net is not None and net > cv + TOL) else "settled"
                put(line, key, ins, out, date=as_at)
                continue
            if is_num(cur) and cur < -TOL:
                put(line, "credit_balance", ins, out, x=f(-cur))
                continue
            if is_num(cur) and cur < out - TOL:
                part = Line(r, line.inv)
                put(part, "part_settled", ins, out - cur, date=as_at)
                line.split_after = part
                out = float(cur)

        # 2. discount: is what is left on the invoice the insurer's discount?
        qd = z["disc"] if (z and z["disc"] > TOL) else q
        kind = disc_kind(out, qd, cv, tot, rate)
        if kind:
            _discount(line, ins, out, qd, cv, tot, rate, extra, kind)
        # 3. remittance
        elif z:
            gap = round(cv - net, 2)
            if abs(gap) <= 1:
                put(line, "fully_paid", ins, out)
            elif gap < 0:
                put(line, "overpaid", ins, out, x=f(-gap),
                    review="Paid more than the credit voucher: check copay/excess and allocation.")
            elif z["disc"] > 0 and abs(gap - z["disc"]) <= 1:
                _discount(line, ins, out, z["disc"], cv, tot, rate, extra, "ok" if not rate or
                          abs(z["disc"] - rate * cv) <= TOL else "odd",
                          review=f"Ledger outstanding {f(out)} is not the discount {f(z['disc'])}.")
            elif z["denied"] > 0 and (abs(gap - z["denied"]) <= 1 or abs(gap - z["denied"] - z["disc"]) <= 1):
                _declined(line, ins, out, z["denied"], wv, r, reasons, z["reason"], extra)
            else:
                put(line, "underpaid", ins, out, x=f(out if line.__dict__.get("split_after") else gap),
                    review=None if abs(out - gap) <= 1 else f"Ledger outstanding {f(out)} differs from the shortfall {f(gap)}.")
            if z["cn"]:
                line.review.append("Remittance includes a credit note for this invoice.")
                line.fill = line.fill or ORANGE
        # 4. not in the remittance: the insurer's own payment columns
        elif c["paid"] or c["discount"]:
            if pay <= TOL and abs(out - cv) <= 1:
                put(line, "not_paid", ins, out)
            elif pay <= TOL and q <= TOL and den <= TOL:
                put(line, "not_paid", ins, out, review="Nothing paid, but outstanding is not the CV.")
            elif abs(pay - cv) <= 1 or (q > 0 and abs(pay + q - cv) <= 1):
                put(line, "fully_paid", ins, out)
            elif pay > cv + 1:
                put(line, "paid_above_cv", ins, out, review="Paid above CV: check excess.")
            else:
                gap = round(cv - pay, 2)
                if den > 0 and (abs(gap - den) <= 1 or abs(gap - q - den) <= 1):
                    _declined(line, ins, out, den, wv, r, reasons, set(), extra)
                else:
                    rv = []
                    if abs(out - gap) > 1 and not line.__dict__.get("split_after"):
                        rv.append(f"Ledger balance {f(out)} differs from the shortfall {f(gap)}.")
                    if pay < 0.5 * cv:
                        rv.append("Paid under half of the CV.")
                    put(line, "underpaid", ins, out, x=f(out), review=" ".join(rv) or None)
        else:
            put(line, "share_remit", ins, out)
        if line.__dict__.get("split_after") and line.summary != WORDING["part_settled"][0]:
            line.remark = "Part settled in system. " + line.remark

        extra["remit"].append([line.inv, cv, out, z["lines"] if z else 0, z["disc"] if z else None,
                               z["denied"] if z else None, net, round(cv - net, 2) if z else None,
                               line.summary, " ".join(line.review)])

    sheets = {
        "Remittance check": (["Invoice", "CreditVoucherAmount", "Outstanding Amount", "Remittance lines",
                              "Remittance discount", "Remittance denied", "Remittance net paid", "CV minus net paid",
                              SUMMARY_H, "Review note"], extra["remit"], "BCEFGH"),
    }
    if extra["disc"]:
        sheets["Discounts"] = (["Invoice", "TotalInvoiceAmount", "CreditVoucherAmount", "Discount",
                                "Agreed rate of CV", "Check", SUMMARY_H], extra["disc"], "BCDE")
    if extra["decl"]:
        sheets["Declines"] = (["Invoice", "Declined amount", "Group", "Reason", SUMMARY_H], extra["decl"], "B")
    return plan, sheets


def disc_kind(out, q, cv, tot, rate):
    """Is the outstanding explained by the insurer's discount? -> ok / gross / odd / None."""
    if q <= TOL or out <= TOL:
        return None
    if rate and tot > cv + TOL and abs(q - rate * tot) <= TOL and abs(q - rate * cv) > TOL:
        return "gross"
    if abs(out - q) <= TOL:
        return "ok" if (not rate or abs(q - rate * cv) <= TOL) else "odd"
    return None


def _discount(line, ins, out, q, cv, tot, rate, extra, kind, review=None):
    if not rate:
        put(line, "disc_plain", ins, out, x=f(q), review=review)
        extra["disc"].append([line.inv, tot, cv, q, None, "No agreed rate on file", line.summary])
        return
    right = round(rate * cv, 2)
    if kind == "ok":
        put(line, "disc_ok", ins, out, x=f(q), review=review)
        chk = "Correct"
    elif kind == "gross":
        excess = round(min(q - right, out), 2)
        put(line, "disc_correct", ins, out - excess, fill=GREEN)
        part = Line(line.src, line.inv)
        put(part, "disc_gross", ins, excess, fill=GREEN, x=f(excess))
        line.split_after = part
        chk = "Taken on gross: split"
    else:
        put(line, "disc_odd", ins, out, review=(review + " " if review else "") +
            f"Discount {f(q)} is not {rate:.0%} of the CV ({f(right)}).")
        chk = "Not the agreed rate: review"
    extra["disc"].append([line.inv, tot, cv, q, right, chk, line.summary])


def _declined(line, ins, out, den, wv, r, reasons, rem_reason, extra):
    t = reason_text(*(wv.cell(r, j).value for j in reasons), *sorted(rem_reason))
    if re.search(r"self pay", t, re.I):
        put(line, "self_pay", ins, out, fill=OTHER, x=f(den))
        cls = "Other"
    else:
        cls = decline_class(t)
        why = short_reason(t)
        put(line, "declined", ins, out, fill={"Clinical": CLIN, "No approval": APPR}.get(cls, OTHER),
            x=f(den), cls=cls, why=f", {why}" if why else "")
    extra["decl"].append([line.inv, den, cls, t[:200], line.summary])


# -------------------------------------------------------------- mode: partially payable
def qa_class(t):
    t = _n(t)
    if "copay" in t or "co-pay" in t:
        return "Copay"
    if re.search(r"pre-?aut|preat|offslade|approval", t) and re.search(r"\bnot\b|\bno\b", t):
        return "No approval"
    if re.search(r"billed twice|double bill|duplicate", t):
        return "Billing"
    if re.search(r"unwarrant|unwarrat|not inline|not in line|indication|denied|not part of|not payable with|mismatch", t):
        return "Clinical"
    if re.search(r"exclu|excusion|not covered|non medical", t):
        return "Exclusion"
    return "Other"


def do_partial(wb, ws, wv, h, ins, notes, who):
    c = {k: h.find(k) for k in ("invoice", "outstanding", "jhil", "hosp_part", "shared", "decision", "qa")}
    c["action_by"] = h.find_action_by(wv, ws.max_row)
    if c["action_by"] and not h.names[c["action_by"] - 1]:
        ws.cell(1, c["action_by"]).value = "Action by"
        ws.cell(1, c["action_by"])._style = copy.copy(ws.cell(1, c["action_by"] - 1)._style)
        notes.append("The column of names had no header: named it 'Action by'.")
    if c["action_by"] and not who:
        names = Counter(str(wv.cell(r, c["action_by"]).value) for r in range(2, ws.max_row + 1)
                        if wv.cell(r, c["action_by"]).value)
        sys.exit(f"This file has an 'Action by' column ({', '.join(names)}). Set WHO (or --who) to choose whose rows.")
    seen = Counter(inv_key(wv.cell(r, c["invoice"]).value) for r in range(2, ws.max_row + 1))
    plan = []
    for r in range(2, ws.max_row + 1):
        line = Line(r, inv_key(wv.cell(r, c["invoice"]).value))
        plan.append(line)
        if not line.inv:
            continue
        if c["action_by"] and not same_person(wv.cell(r, c["action_by"]).value, who):
            line.other = True       # a colleague's row: never touched
            continue
        if keep_if_worked(line, wv, h, r):
            continue
        g = lambda k: wv.cell(r, c[k]).value if c[k] else None
        H, J, M, S = num(g("outstanding")), g("jhil"), g("hosp_part"), g("shared")
        pre, qa = _n(g("decision")), g("qa")
        if not pre and h.find("out_remarks"):     # QA sometimes leaves its decision in the remarks column
            pre = _n(wv.cell(r, h.find("out_remarks")).value)
        shared = seen[line.inv] > 1
        own = num(J) + num(M) + num(S)
        base = own if shared else H
        line.exp = base         # what this line's responsibility amounts must add up to
        bad = (num(J) < 0) or any(isinstance(v, str) and v.strip() for v in (J, M, S)) or abs(own - H) > TOL
        cls = qa_class(qa)
        if "approval issued" in pre and "maximum" not in pre:
            put(line, "pp_approval", ins, base)
        elif "maximum approval" in pre:
            put(line, "pp_max", ins, num(M) + num(S) if num(J) else own)
        elif "discus" in pre:
            put(line, "pp_discuss", ins, own, review="Doctor charges to discuss: confirm who pays.")
        elif "jubilee to pay" in pre or "to pay" in pre:
            put(line, "pp_jub", ins, num(J) if num(J) else base)
        elif "clinical" in pre:
            put(line, "pp_Clinical", ins, base if shared else (num(M) or H))
        elif "pharmacy return" in pre:
            put(line, "pp_credit", ins, own)
        elif bad and not shared:
            why = "Insurer + hospital + shared parts do not equal the outstanding, or has text/negative values. Check split."
            if num(J) > 0 and num(M) > 0:
                put(line, "pp_jub", ins, num(J), review=why)
                part = Line(r, line.inv)
                put(part, f"pp_{cls}", ins, H - num(J), review=why)
                line.split_after = part
            else:
                put(line, f"pp_{cls}", ins, H, review=why)
        elif num(J) > 0 and num(M) + num(S) > TOL:
            put(line, "pp_jub", ins, num(J))
            part = Line(r, line.inv)
            put(part, f"pp_{cls}", ins, round(num(M) + num(S), 2),
                review="QA reason unclear: confirm the section." if cls == "Other" else None)
            line.split_after = part
        elif num(J) > 0:
            put(line, "pp_jub", ins, num(J))
        else:
            put(line, f"pp_{cls}", ins, num(M) or H,
                review="QA reason unclear: confirm the section." if cls == "Other" else None)
    # every line must add up to its outstanding: put any remainder on its own line, highlighted
    gaps = 0
    for line in plan:
        if not line.touch or getattr(line, "exp", None) is None:
            continue
        part = getattr(line, "split_after", None)
        done = (line.amount or 0) + (part.amount if part else 0)
        rest = round(line.exp - done, 2)
        if abs(rest) <= TOL:
            continue
        gaps += 1
        why = f"QA split covers {f(done)} of {f(line.exp)}: remainder {f(rest)} put on its own line. Confirm section."
        if part is None and rest > 0:
            g = wv.cell(line.src, c["qa"]).value if c["qa"] else None
            extra = Line(line.src, line.inv)
            put(extra, f"pp_{qa_class(g)}", ins, rest, review=why)
            line.split_after = extra
            line.review.append(why)
            line.fill = line.fill or ORANGE
        else:
            line.review.append(why + " (could not place it automatically)")
            line.fill = ORANGE
    if gaps:
        notes.append(f"{gaps} invoice(s) where the QA split did not cover the full outstanding: remainder placed and highlighted.")
    if who:
        notes.append(f"Worked only {who}'s rows; colleagues' rows left exactly as they were.")
    return plan, {}


# -------------------------------------------------------------- mode: rejected (APA style)
def do_rejected(wb, ws, wv, h, ins, notes, who):
    import claims_recon as cr
    rules = cr.Rules()
    rules.labels = dict(rules.labels, insurer=ins["label"], hospital=HOSPITAL)
    rules.status = dict(rules.status, insurer_to_pay=ins["to_pay"])
    rules.comments = {k: (v.replace("Insurer", ins["short"]).replace("insurer", ins["short"]) if isinstance(v, str) else v)
                      for k, v in rules.comments.items()}
    rules.set_insurer(next((k for k, v in INSURERS.items() if v is ins), None))
    cmap = {"invoice_no": "invoice", "patient_name": "patient", "scheme": "scheme", "total_invoice": "total",
            "credit_voucher": "cv", "outstanding": "outstanding", "paid": "paid", "remark": "remark"}
    cols = {k: h.find(v) for k, v in cmap.items()}
    c_ab, c_sum = h.find_action_by(wv, ws.max_row), h.find("out_summary")
    if c_ab and not who:
        names = Counter(str(wv.cell(r, c_ab).value) for r in range(2, ws.max_row + 1) if wv.cell(r, c_ab).value)
        sys.exit(f"This file has an 'Action by' column ({', '.join(names)}). Set WHO (or --who) to choose whose rows.")
    rows, plan = [], []
    for r in range(2, ws.max_row + 1):
        line = Line(r, inv_key(wv.cell(r, cols["invoice_no"]).value))
        plan.append(line)
        if not line.inv:
            continue
        if c_ab and who and not same_person(wv.cell(r, c_ab).value, who):
            line.other = True
            continue
        if keep_if_worked(line, wv, h, r):
            continue
        rec = {k: (wv.cell(r, i).value if i else None) for k, i in cols.items()}
        rec["invoice_key"], rec["payment_bucket"], rec["_line"] = line.inv, "", len(plan) - 1
        rows.append(rec)
    if not rows:
        notes.append("Every line already has a status: nothing to classify (set OVERWRITE = True to redo them).")
        return plan, {}
    df = pd.DataFrame(rows)
    for k in ("total_invoice", "credit_voucher", "paid", "outstanding"):
        df[k] = pd.to_numeric(df[k], errors="coerce").fillna(0.0)
    out = cr.classify(df, rules)
    groups = Counter()
    for _, z in out.iterrows():
        line = plan[int(z["_line"])]
        line.exp = z["outstanding"]
        line.set(z["status"], z["comment"], z["responsibility"], z["outstanding"],
                 review=z["review"] or None)
        line.append_remark = True
        groups[(z["theme"], z["status"])] += 1
    notes.append(f"Classified {len(out)} lines that had no status yet.")
    grp = [[t, s, n] for (t, s), n in sorted(groups.items(), key=lambda x: -x[1])]
    return plan, {"Remark groups": (["Insurer remark group", "Status given", "Lines"], grp, "")}


# -------------------------------------------------------------- writing
def ensure_out_cols(ws, h, mode=""):
    cols = {}
    for key, title in OUT_HEADERS.items():
        i = h.find(key)
        if not i and key == "out_amount" and mode == "rejected":
            cols[key] = h.find("outstanding")      # rejected recons pivot on the Outstanding Amount
            cols["amount_is_outstanding"] = True
            continue
        if not i:
            i = ws.max_column + 1
            ws.cell(1, i).value = title
            ws.cell(1, i)._style = copy.copy(ws.cell(1, i - 1)._style)
            h.names.append(title)
            h.idx[_n(title)] = i
        cols[key] = i
    return cols


def write_lines(ws, plan, cols, last_col):
    """Write the plan. Split lines are inserted directly under their original row."""
    flat = []
    for line in plan:
        flat.append(line)
        if getattr(line, "split_after", None):
            flat.append(line.split_after)
    if len(flat) != len(plan):
        snap = {}
        for line in flat:
            if line.src not in snap:
                snap[line.src] = [(ws.cell(line.src, j).value, copy.copy(ws.cell(line.src, j)._style))
                                  for j in range(1, last_col + 1)]
        heights = {r: ws.row_dimensions[r].height for r in snap}
        for out_r, line in enumerate(flat, start=2):
            for j, (v, st) in enumerate(snap[line.src], start=1):
                if isinstance(v, str) and v.startswith("=") and out_r != line.src:
                    try:
                        v = Translator(v, origin=f"{get_column_letter(j)}{line.src}").translate_formula(
                            f"{get_column_letter(j)}{out_r}")
                    except Exception:
                        pass
                cell = ws.cell(out_r, j)
                cell.value, cell._style = v, st
            if heights.get(line.src):
                ws.row_dimensions[out_r].height = heights[line.src]
    rows = []
    for out_r, line in enumerate(flat, start=2):
        line.row = out_r
        if line.touch:
            old = ws.cell(out_r, cols["out_remarks"]).value
            rem = line.remark
            if getattr(line, "append_remark", False) and old and str(old).strip() and rem not in str(old):
                rem = f"{old} | {rem}"
            ws.cell(out_r, cols["out_remarks"]).value = rem
            ws.cell(out_r, cols["out_summary"]).value = line.summary
            ws.cell(out_r, cols["out_resp"]).value = line.resp
            if not cols.get("amount_is_outstanding"):
                ws.cell(out_r, cols["out_amount"]).value = line.amount
            if line.fill is not None:
                for j in range(1, last_col + 1):
                    ws.cell(out_r, j).fill = line.fill
        rows.append(line)
    return rows


def add_sheet(wb, name, header, rows, money=""):
    if name in wb.sheetnames:
        del wb[name]
    s = wb.create_sheet(name)
    s.append(header)
    for r in rows:
        s.append([", ".join(sorted(v)) if isinstance(v, set) else v for v in r])
    for c in s[1]:
        c.font = Font(bold=True)
    for i, hd in enumerate(header, start=1):
        s.column_dimensions[get_column_letter(i)].width = max(12, min(60, len(str(hd)) + 4))
    for col in money:
        for c in s[col][1:]:
            c.number_format = "#,##0.00"
    s.freeze_panes = "A2"
    if s.max_row > 1:
        s.auto_filter.ref = s.dimensions
    return s


def responsibility_check(lines, wv, c_inv, c_out):
    by = OrderedDict()
    for ln in lines:
        if ln.inv and not getattr(ln, "other", False) and (ln.touch or getattr(ln, "kept", False)):
            by.setdefault(ln.inv, []).append(ln)
    out, bad = [], 0
    for inv, ls in by.items():
        prim = {}
        for l in ls:
            prim.setdefault(l.src, l)
        if any(getattr(l, "exp", None) is not None for l in prim.values()):
            orig = round(sum(getattr(l, "exp", 0) or 0 for l in prim.values()), 2)
        else:   # lines of one invoice (already split, or split now) share one outstanding
            orig = round(num(wv.cell(min(prim), c_out).value), 2)
        alloc = round(sum(l.amount or 0 for l in ls), 2)
        diff = round(alloc - orig, 2)
        ok = abs(diff) <= 0.01
        bad += not ok
        out.append([inv, ", ".join(str(l.row) for l in ls), orig, alloc, diff,
                    "Tallies" if ok else "Review", "" if ok else
                    f"{'Over' if diff > 0 else 'Short'} by {f(abs(diff))}."])
    return out, bad


def summary_table(wb, ws_title, cols, last_row, who_col=None, who=""):
    """Formula summary (used when Excel is not available to build the real pivot)."""
    ws = wb[ws_title]
    stat, resp = defaultdict(float), set()
    for r in range(2, last_row + 1):
        s, p, a = (ws.cell(r, cols[k]).value for k in ("out_summary", "out_resp", "out_amount"))
        if who_col and not same_person(ws.cell(r, who_col).value, who):
            continue
        if s:
            stat[s] += num(a)
            resp.add(p)
    resp = sorted(x for x in resp if x)
    if "Summary" in wb.sheetnames:
        del wb["Summary"]
    sm = wb.create_sheet("Summary", 0)
    L = lambda k: get_column_letter(cols[k])
    rng = lambda k: f"'{ws_title}'!${L(k)}$2:${L(k)}${last_row}"
    sm.append(["Sum of Responsibility Amount"] + resp + ["Grand Total"])
    for s in sorted(stat, key=lambda x: -stat[x]):
        r = sm.max_row + 1
        flt = ""
        if who_col:
            wl = get_column_letter(who_col)
            flt = f",'{ws_title}'!${wl}$2:${wl}${last_row},\"{ws.cell(next(i for i in range(2, last_row + 1) if same_person(ws.cell(i, who_col).value, who)), who_col).value}\""
        row = [s] + [f'=SUMIFS({rng("out_amount")},{rng("out_summary")},$A{r},{rng("out_resp")},"{p}"{flt})' for p in resp]
        row.append(f"=SUM(B{r}:{get_column_letter(len(resp) + 1)}{r})")
        sm.append(row)
    n = sm.max_row
    sm.append(["Grand Total"] + [f"=SUM({get_column_letter(j)}2:{get_column_letter(j)}{n})" for j in range(2, len(resp) + 3)])
    for c in list(sm[1]) + list(sm[sm.max_row]):
        c.font = Font(bold=True)
    sm.column_dimensions["A"].width = 34
    for j in range(2, len(resp) + 3):
        sm.column_dimensions[get_column_letter(j)].width = 16
        for c in sm[get_column_letter(j)][1:]:
            c.number_format = "#,##0.00"


def excel_pivot(path: Path, ws_title, last_row, last_col, row_field, col_field, data_field,
                page_field=None, page_value=None) -> bool:
    """Build the real, drill-down pivot with Excel itself (Windows + Excel + pywin32)."""
    try:
        import win32com.client as win32
    except ImportError:
        return False
    xl = None
    try:
        xl = win32.DispatchEx("Excel.Application")
        xl.Visible, xl.DisplayAlerts = False, False
        wb = xl.Workbooks.Open(str(path.resolve()))
        try:
            wb.Worksheets("Summary").Delete()
        except Exception:
            pass
        sh = wb.Worksheets.Add(Before=wb.Worksheets(1))
        sh.Name = "Summary"
        src = f"'{ws_title}'!R1C1:R{last_row}C{last_col}"
        pc = wb.PivotCaches().Create(SourceType=1, SourceData=src)           # xlDatabase
        pt = pc.CreatePivotTable(TableDestination=sh.Range("A3" if page_field else "A1"), TableName="ReconSummary")
        pt.PivotFields(row_field).Orientation = 1                            # xlRowField
        pt.PivotFields(col_field).Orientation = 2                            # xlColumnField
        df = pt.AddDataField(pt.PivotFields(data_field), f"Sum of {data_field}", -4157)  # xlSum
        df.NumberFormat = "#,##0.00"
        if page_field and page_value:          # show only this person's rows (filter can be changed in Excel)
            pf = pt.PivotFields(page_field)
            pf.Orientation = 3                                               # xlPageField
            pf.CurrentPage = page_value
        pc.RefreshOnFileOpen = True
        wb.Save()
        wb.Close(SaveChanges=True)
        return True
    except Exception as e:
        print(f"  (Excel pivot not built: {e}. A formula summary was left instead.)")
        return False
    finally:
        if xl is not None:
            xl.Quit()


# -------------------------------------------------------------- main flow
def run_workbook(path: Path, who: str = WHO, out: Path | None = None) -> Path:
    print(f"Reading {path.name} ...")
    wb = load_workbook(path)
    wbv = load_workbook(path, data_only=True)
    ws = pick_recon_sheet(wb)
    wv = wbv[ws.title]
    h = Header(ws)
    mode = detect_mode(wb, ws, h, wv)
    ins = detect_insurer(wv, h, path.name)
    print(f"  Sheet '{ws.title.strip()}', {ws.max_row - 1} rows. Recon type: {mode}. Insurer: {ins['short']}.")
    notes = []
    # data rows end at the last row with an invoice (drop trailing blanks/totals from the work)
    c_inv = h.find("invoice")
    last = max((r for r in range(2, ws.max_row + 1) if inv_key(wv.cell(r, c_inv).value)), default=1)
    trailing = ws.max_row - last
    if trailing:
        ws.delete_rows(last + 1, trailing)
        wv.delete_rows(last + 1, trailing)
        notes.append(f"Removed {trailing} blank/total row(s) below the data so the pivot covers only invoices.")
    last_col_before = ws.max_column
    if mode == "fully_paid":
        plan, sheets = do_fully_paid(wb, ws, wv, h, ins, notes)
    elif mode == "partial":
        plan, sheets = do_partial(wb, ws, wv, h, ins, notes, who)
    else:
        plan, sheets = do_rejected(wb, ws, wv, h, ins, notes, who)
    cols = ensure_out_cols(ws, h, mode)
    last_col = max(ws.max_column, last_col_before)
    lines = write_lines(ws, plan, cols, last_col)
    last_row = 1 + len(lines)

    # extra sheets
    for name, (hdr, rows, money) in sheets.items():
        add_sheet(wb, name, hdr, rows, money)
    review = [[l.inv, l.row, l.summary, l.resp, l.amount, l.remark, " ".join(l.review)] for l in lines if l.review]
    add_sheet(wb, "Review", ["Invoice", "Row", SUMMARY_H, "Responsibility", "Responsibility Amount",
                             REMARKS_H, "Review note"], review, "E")
    chk, bad = responsibility_check(lines, wv, c_inv, h.find("outstanding"))
    add_sheet(wb, "Responsibility check", ["Invoice", "Rows", "Original outstanding", "Responsibility total",
                                           "Difference", "Check", "What to fix"], chk, "CDE")

    # Excel will not build a pivot over a blank header cell: name any blank ones
    blanks = [j for j in range(1, last_col + 1) if ws.cell(1, j).value in (None, "")]
    for j in blanks:
        ws.cell(1, j).value = f"Column {get_column_letter(j)}"
    if blanks:
        notes.append(f"Named {len(blanks)} blank header cell(s) (e.g. 'Column {get_column_letter(blanks[0])}') so the pivot can be built.")

    # summary (formula table now; replaced by the real pivot if Excel is available)
    who_col = h.find_action_by(ws, last_row) if who else None
    who_val = None
    if who_col:
        who_val = next((ws.cell(i, who_col).value for i in range(2, last_row + 1)
                        if same_person(ws.cell(i, who_col).value, who)), None)
    summary_table(wb, ws.title, cols, last_row, who_col, who)
    out = out or path.with_name(path.stem + "_done.xlsx")
    wb.save(out)
    pivot = excel_pivot(out, ws.title, last_row, last_col, ws.cell(1, cols["out_summary"]).value,
                        ws.cell(1, cols["out_resp"]).value, ws.cell(1, cols["out_amount"]).value,
                        ws.cell(1, who_col).value if who_col else None, who_val)

    # report
    worked = [l for l in lines if l.touch]
    kept = sum(1 for l in lines if getattr(l, "kept", False))
    if kept:
        notes.append(f"Kept {kept} line(s) you had already worked (OVERWRITE = True redoes them).")
    tot = defaultdict(float)
    cnt = Counter()
    for l in worked:
        tot[(l.summary, l.resp)] += l.amount or 0
        cnt[(l.summary, l.resp)] += 1
    orig = sum(r[2] for r in chk)
    alloc = sum(r[3] for r in chk)
    print()
    for n in notes:
        print("  " + n)
    print(f"\n  {SUMMARY_H:34} {'Responsibility':14} {'Lines':>6} {'Amount':>16}")
    for k in sorted(tot, key=lambda k: -tot[k]):
        print(f"  {str(k[0]):34} {str(k[1]):14} {cnt[k]:6} {tot[k]:16,.2f}")
    print(f"  {'Total':34} {'':14} {sum(cnt.values()):6} {alloc:16,.2f}")
    print(f"\n  All lines checked (new and kept): original outstanding {orig:,.2f}, "
          f"allocated {alloc:,.2f}, difference {alloc - orig:,.2f}")
    print(f"  Invoices that don't tally: {bad}.   Lines highlighted for review: {len(review)}.")
    print(f"  Summary: {'real pivot built in Excel' if pivot else 'formula table (open in Excel; real pivot needs Excel + pywin32)'}.")
    print(f"\nSaved: {out}")
    return out


def run_scratch(files: list[Path], out: Path | None = None) -> Path:
    """Two or three raw files: ledger + statement + remittance -> recon (uses claims_recon + the cleaner)."""
    import claims_recon as cr
    files = sorted(files, key=lambda p: (("remit" in p.name.lower()) * 2 + ("statement" in p.name.lower()
                                         or "insurer" in p.name.lower()) * 1))
    hosp, stmt = files[0], files[1]
    remit = files[2] if len(files) > 2 else files[1]
    print(f"From scratch. Hospital: {hosp.name}  Insurer statement: {stmt.name}  Remittance: {remit.name}")
    rules = cr.Rules()
    if INSURER:
        rules.set_insurer(INSURER)
    def tool_shaped(p):
        try:
            cols = pd.read_csv(p, nrows=0).columns if p.suffix.lower() == ".csv" else \
                pd.read_excel(p, nrows=0).columns
        except Exception:
            return False
        return {"invoice_no"} <= set(cols)
    if all(tool_shaped(p) for p in (hosp, stmt, remit)) and all(p.suffix.lower() == ".csv" for p in (hosp, stmt, remit)):
        rd = lambda p: pd.read_csv(p, parse_dates=[c for c in ("invoice_date", "payment_date")
                                                    if c in pd.read_csv(p, nrows=0).columns])
        h, st, rm = rd(hosp), rd(stmt), rd(remit)
    else:
        import warnings
        warnings.filterwarnings("ignore", category=UserWarning)
        h, st, rm = cr.load_raw(str(hosp), str(stmt), str(remit), str(cr.DEFAULT_RULES))
    recon, ins_only = cr.match(h, st, rm, rules)
    out = out or hosp.with_name(hosp.stem + "_recon.xlsx")
    res = cr.write_report(cr.classify(recon, rules), out, ins_only)

    # dress it in the team's names and labels
    ins = INSURERS.get((INSURER or "").lower()) or dict(label="INSURER", short="Insurer", to_pay="Insurer to pay")
    names = {"invoice_key": "Invoice", "branch": "Branch", "year": "Year", "invoice_date": "Invoice Date",
             "patient_name": "Patient Name", "member_no": "Membership Number", "scheme": "Scheme",
             "total_invoice": "TotalInvoiceAmount", "credit_voucher": "CreditVoucherAmount",
             "loaded_amount": "Loaded Amount", "paid": "Paid (net)", "outstanding": "Outstanding Amount",
             "payment_bucket": "Payment check", "portal_status": "Portal Status", "remark": "Insurer Remarks",
             "theme": "Remark group", "comment": REMARKS_H, "status": SUMMARY_H,
             "responsibility": "Responsibility", "responsibility_amount": "Responsibility Amount",
             "review": "Review note", "eft_refs": "EFT references"}
    relabel = {"INSURER": ins["label"], "HOSPITAL": HOSPITAL, "Insurer to pay": ins["to_pay"]}
    wb = load_workbook(out)
    for sh in wb.worksheets:
        if sh.max_row < 1:
            continue
        hdr = [c.value for c in sh[1]]
        for j, v in enumerate(hdr, start=1):
            if v in names:
                sh.cell(1, j).value = names[v]
        for j, v in enumerate(hdr, start=1):
            if v in ("status", "responsibility", "comment"):
                for r in range(2, sh.max_row + 1):
                    x = sh.cell(r, j).value
                    if isinstance(x, str):
                        if v == "comment":
                            x = x.replace("Insurer", ins["short"]).replace("insurer", ins["short"])
                        else:
                            for a, b in relabel.items():
                                x = x.replace(a, b)
                        sh.cell(r, j).value = x
    for sh in list(wb.worksheets):
        if sh.title.startswith("S - Insurer"):
            sh.title = ("S - " + ins["to_pay"])[:31]
    ws = wb["RECON"]
    h = Header(ws)
    cols = {k: h.find(k) for k in OUT_HEADERS}
    last_row, last_col = ws.max_row, ws.max_column
    if "SUMMARY" in wb.sheetnames:
        del wb["SUMMARY"]
    summary_table(wb, "RECON", cols, last_row)
    wb.save(out)
    pivot = excel_pivot(out, "RECON", last_row, last_col, SUMMARY_H, "Responsibility", "Responsibility Amount")
    print(f"{res['lines']} lines | outstanding {res['outstanding']:,.2f} | {res['flagged']} flagged for review")
    print(f"Summary: {'real pivot built in Excel' if pivot else 'formula table (real pivot needs Excel + pywin32)'}.")
    print(f"Saved: {out}")
    return out


def main(argv=None):
    global INSURER, AS_AT, OVERWRITE
    ap = argparse.ArgumentParser(description="One-step insurer recon.")
    ap.add_argument("files", nargs="*", default=INPUT_FILES)
    ap.add_argument("--who", default=WHO, help="whose rows, when the file has an 'Action by' column")
    ap.add_argument("--insurer", default=INSURER)
    ap.add_argument("--as-at", default=AS_AT, help="date of the refreshed system balance, e.g. 22/12/2026")
    ap.add_argument("--overwrite", action="store_true", default=OVERWRITE)
    ap.add_argument("--out", default=None)
    a = ap.parse_args(argv)
    INSURER, AS_AT, OVERWRITE = a.insurer, a.as_at, a.overwrite
    files = [Path(x) for x in a.files]
    if not files:
        sys.exit("No file given. Set INPUT_FILES at the top of the script, or pass file names.")
    for p in files:
        if not p.exists():
            sys.exit(f"File not found: {p}")
    if len(files) == 1:
        run_workbook(files[0], a.who, Path(a.out) if a.out else None)
    else:
        run_scratch(files, Path(a.out) if a.out else None)


if __name__ == "__main__":
    main()

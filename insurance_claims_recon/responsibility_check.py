"""
Responsibility check for a worked recon (e.g. a "partially payable" bucket).

Does the same checks done by hand before a recon is handed in:
  1. For every invoice, the Responsibility Amounts of all its lines must add up
     to the invoice's original Outstanding Amount (before any split).
  2. Optional: compare against the ORIGINAL file, so you can see if an invoice
     went missing or its outstanding amount was changed.
  3. Responsibility Amount must be a number, and Responsibility / Summary must
     not be blank.
  4. Remarks must fit the status (catches a remark copied from the other half
     of a split).
  5. Retired labels such as "Not payable - Clinical" are listed, because
     nothing is "not payable" until management approves it. With --relabel
     (or RELABEL = True) they are renamed to the section, e.g. "Clinical rejection".

It never changes your amounts. It writes a COPY of the workbook with:
  - a "Responsibility check" sheet (one row per invoice, with what to fix),
  - an "Issues" sheet (one row per problem line),
  - orange highlights on the Summary, Responsibility and Responsibility Amount
    cells of the problem lines.
Your sheets, formulas and pivot tables are kept.

HOW TO RUN IN PYCHARM
  Easiest: set INPUT_FILE (and ORIGINAL_FILE if you have it) below, then
  right-click this file > Run.
  Or from the terminal:
      python responsibility_check.py my_recon.xlsx
      python responsibility_check.py my_recon.xlsx --original first_copy.xlsx
      python responsibility_check.py my_recon.xlsx --relabel
  Needs: pip install openpyxl
"""
from __future__ import annotations

import argparse
import re
import sys
from collections import OrderedDict
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

# ----------------------------------------------------------------- settings
# Edit these if you run it by pressing Run in PyCharm (no arguments needed).
INPUT_FILE = ""          # e.g. r"C:\Users\Denis\Documents\partially_payable.xlsx"
ORIGINAL_FILE = ""       # optional: the copy before you started working it
SHEET = "recon"          # sheet holding the lines

# Column headers as they appear in your file.
COL_INVOICE = "Invoice"
COL_OUTSTANDING = "Outstanding Amount"
COL_REMARKS = "Hospital Remarks"   # your names come from config/local_settings.json
COL_SUMMARY = "Hospital Summary"
COL_RESP = "Responsibility"
COL_RESP_AMT = "Responsibility Amount"

INSURER = "JUBILEE"      # responsibility label for the insurer
HOSPITAL = "HOSPITAL"    # responsibility label for the hospital (from local_settings.json)
TOLERANCE = 0.01         # KES; differences smaller than this are ignored
RELABEL = False          # True: rename retired "Not payable - ..." labels in the copy

# Nothing is "not payable" until management approves it: old labels -> section.
RETIRED_LABELS = {
    "not payable - clinical": "Clinical rejection",
    "not payable - no approval": "No approval",
    "not payable - exclusions": "Exclusion",
    "not payable - exclusion": "Exclusion",
    "not payable - billing": "Billing error",
    "not payable -copay": "Copay not collected",
    "not payable - copay": "Copay not collected",
    "not payable - patient paid cash": "Patient paid cash",
    "not payable - other": "Other",
}

ORANGE = PatternFill("solid", fgColor="FFC000")


def _load_local():
    global HOSPITAL, COL_REMARKS, COL_SUMMARY
    import json
    p = Path(__file__).resolve().parent / "config" / "local_settings.json"
    if p.exists():
        d = json.loads(p.read_text(encoding="utf-8"))
        HOSPITAL = d.get("hospital_label", HOSPITAL)
        name = d.get("hospital_name")
        if name:
            COL_REMARKS, COL_SUMMARY = f"{name} Remarks", f"{name} Summary"


_load_local()
# ----------------------------------------------------------------- end settings


def num(v) -> float:
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0


def is_number(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def fmt(x: float) -> str:
    return f"{x:,.2f}".rstrip("0").rstrip(".") if abs(x - round(x)) > 0 else f"{x:,.0f}"


def read_lines(path: Path, sheet: str):
    """Return (header list, OrderedDict invoice -> [(row number, {header: value})])."""
    ws = load_workbook(path, data_only=True)[sheet]
    header = [c.value for c in ws[1]]
    for col in (COL_INVOICE, COL_OUTSTANDING, COL_RESP, COL_RESP_AMT):
        if col not in header:
            sys.exit(f"Column '{col}' not found on sheet '{sheet}' of {path.name}. "
                     f"Fix the column names at the top of the script.")
    by_invoice = OrderedDict()
    for i, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        row = dict(zip(header, values))
        if row.get(COL_INVOICE) in (None, ""):
            continue
        by_invoice.setdefault(row[COL_INVOICE], []).append((i, row))
    return header, by_invoice


def remark_issue(summary: str, resp: str, remark: str) -> str | None:
    """Return a short reason if the remark does not fit the status, else None."""
    s, r, rem = (summary or "").lower(), (resp or "").upper(), (remark or "").lower()
    if r == HOSPITAL and "to pay" in rem and "not" not in rem:
        return "Hospital line, but the remark says the insurer is to pay (copied from the other line?)."
    if r == INSURER and re.search(r"clinical rejection|not preauthori|no approval|exclusion|copay portion", rem) \
            and "to pay" not in rem:
        return "Insurer line, but the remark reads like a hospital reason."
    if s.startswith("copay") and "copay" not in rem:
        return "Copay status, but the remark does not mention copay."
    if s.startswith("no approval") and not re.search(r"approv|preauth|exclusion", rem):
        return "No approval status, but the remark does not mention approval."
    if s.startswith("clinical") and "clinical" not in rem and "dx" not in rem:
        return "Clinical status, but the remark does not mention a clinical reason."
    return None


def retired(summary) -> str | None:
    key = re.sub(r"\s+", " ", str(summary or "")).strip().lower()
    if not re.search(r"not\s*payable", key):
        return None
    return RETIRED_LABELS.get(key, "section name only (e.g. Clinical rejection)")


def check(path: Path, original: Path | None = None, sheet: str = SHEET, out: Path | None = None,
          relabel: bool = RELABEL) -> Path:
    header, lines = read_lines(path, sheet)
    orig = read_lines(original, sheet)[1] if original else None

    invoice_rows, issues, flag_rows, relabels = [], [], set(), []
    total_out = total_resp = 0.0

    for inv, ls in lines.items():
        outs = {round(num(r[COL_OUTSTANDING]), 2) for _, r in ls}
        o = num(ls[0][1][COL_OUTSTANDING])
        resp_total = sum(num(r[COL_RESP_AMT]) for _, r in ls)
        ins_total = sum(num(r[COL_RESP_AMT]) for _, r in ls if str(r[COL_RESP]).upper() == INSURER)
        hosp_total = sum(num(r[COL_RESP_AMT]) for _, r in ls if str(r[COL_RESP]).upper() == HOSPITAL)
        total_out += o
        total_resp += resp_total
        notes = []

        diff = round(resp_total - o, 2)
        if abs(diff) > TOLERANCE:
            notes.append(f"{'Over' if diff > 0 else 'Short'} by {fmt(abs(diff))}: lines total {fmt(resp_total)}, "
                         f"outstanding {fmt(o)}.")
        if len(outs) > 1:
            notes.append("Outstanding Amount differs between this invoice's lines.")
        if orig is not None and inv in orig:
            oo = num(orig[inv][0][1][COL_OUTSTANDING])
            if abs(oo - o) > TOLERANCE:
                notes.append(f"Outstanding changed from the original {fmt(oo)} to {fmt(o)}.")

        for row_no, r in ls:
            line_notes = []
            if not is_number(r[COL_RESP_AMT]):
                line_notes.append(f"Responsibility Amount is not a number ({r[COL_RESP_AMT]!r}).")
            if not r.get(COL_RESP) or (COL_SUMMARY in header and not r.get(COL_SUMMARY)):
                line_notes.append("Responsibility or Summary is blank.")
            elif str(r[COL_RESP]).upper() not in (INSURER, HOSPITAL):
                line_notes.append(f"Unknown responsibility '{r[COL_RESP]}'.")
            if COL_SUMMARY in header and COL_REMARKS in header:
                why = remark_issue(r.get(COL_SUMMARY), r.get(COL_RESP), r.get(COL_REMARKS))
                if why:
                    line_notes.append(why)
            new_label = retired(r.get(COL_SUMMARY)) if COL_SUMMARY in header else None
            if new_label:
                relabels.append((row_no, r.get(COL_SUMMARY), new_label))
                issues.append([inv, row_no, r.get(COL_SUMMARY), r.get(COL_RESP), r.get(COL_RESP_AMT),
                               r.get(COL_REMARKS), f"Retired label. Use '{new_label}' (pending management review)."])
            for n in line_notes:
                issues.append([inv, row_no, r.get(COL_SUMMARY), r.get(COL_RESP), r.get(COL_RESP_AMT),
                               r.get(COL_REMARKS), n])
            if line_notes:
                flag_rows.add(row_no)
                notes.append(f"Row {row_no}: " + " ".join(line_notes))

        if any("by" in n or "Outstanding" in n for n in notes):
            flag_rows.update(i for i, _ in ls)
        invoice_rows.append([inv, ", ".join(str(i) for i, _ in ls), o, resp_total, diff, ins_total, hosp_total,
                             "Review" if notes else "Tallies", " ".join(notes)])

    missing = [inv for inv in orig if inv not in lines] if orig is not None else []
    for inv in missing:
        oo = num(orig[inv][0][1][COL_OUTSTANDING])
        invoice_rows.append([inv, "", oo, 0, -oo, 0, 0, "Review", "Invoice is in the original but missing here."])

    # ------------------------------------------------------------ write the copy
    wb = load_workbook(path)          # formulas and pivot tables kept
    ws = wb[sheet]
    cols = [header.index(c) + 1 for c in (COL_SUMMARY, COL_RESP, COL_RESP_AMT) if c in header]
    for row_no in flag_rows:
        for c in cols:
            ws.cell(row_no, c).fill = ORANGE
    if relabel and COL_SUMMARY in header:
        sc = header.index(COL_SUMMARY) + 1
        for row_no, _, new in relabels:
            if new in RETIRED_LABELS.values():
                ws.cell(row_no, sc).value = new

    for name in ("Responsibility check", "Issues"):
        if name in wb.sheetnames:
            del wb[name]
    cs = wb.create_sheet("Responsibility check")
    cs.append(["Invoice", "Rows", "Original outstanding", "Responsibility total", "Difference",
               f"{INSURER} lines", f"{HOSPITAL} lines", "Check", "What to fix"])
    for r in invoice_rows:
        cs.append(r)
        if r[7] == "Review":
            for c in cs[cs.max_row]:
                c.fill = ORANGE
    n = cs.max_row
    cs.append(["Total", "", f"=SUM(C2:C{n})", f"=SUM(D2:D{n})", f"=SUM(E2:E{n})",
               f"=SUM(F2:F{n})", f"=SUM(G2:G{n})"])
    _tidy(cs, [14, 12, 18, 18, 12, 14, 14, 10, 90], money_cols="CDEFG")

    isht = wb.create_sheet("Issues")
    isht.append(["Invoice", "Row", "Summary", "Responsibility", "Responsibility Amount", "Remark", "Issue"])
    for r in issues:
        isht.append(r)
    _tidy(isht, [14, 8, 26, 14, 18, 50, 80], money_cols="E")

    out = out or path.with_name(path.stem + "_checked.xlsx")
    wb.save(out)

    # ------------------------------------------------------------ report
    review = [r for r in invoice_rows if r[7] == "Review"]
    base = sum(num(ls[0][1][COL_OUTSTANDING]) for ls in orig.values()) if orig is not None else total_out
    print(f"Invoices: {len(lines)}   Lines: {sum(map(len, lines.values()))}")
    print(f"Original outstanding: {base:,.2f}")
    print(f"Responsibility total: {total_resp:,.2f}")
    print(f"Difference:           {total_resp - base:,.2f}")
    if missing:
        print(f"Missing invoices:     {len(missing)}")
    if review:
        print(f"\n{len(review)} invoice(s) to review:")
        for r in review:
            print(f"  {r[0]} (rows {r[1] or '-'}): {r[8]}")
    else:
        print("\nAll invoices tally. Nothing to fix.")
    if relabels:
        done = "renamed in the copy" if relabel else "listed on the Issues sheet (run with --relabel to rename them)"
        print(f"\n{len(relabels)} line(s) still use 'Not payable - ...' labels: {done}.")
        if relabel:
            print("Refresh the pivot in Excel (Data > Refresh All) to see the new section names.")
    print(f"\nSaved: {out}")
    return out


def _tidy(ws, widths, money_cols=""):
    for c in ws[1]:
        c.font = Font(bold=True)
    if ws.max_row > 1 and ws.cell(ws.max_row, 1).value == "Total":
        for c in ws[ws.max_row]:
            c.font = Font(bold=True)
    for i, w in enumerate(widths):
        ws.column_dimensions[chr(65 + i)].width = w
    for col in money_cols:
        for c in ws[col][1:]:
            c.number_format = "#,##0.00"
    ws.freeze_panes = "A2"


def main(argv=None):
    ap = argparse.ArgumentParser(description="Check that responsibility amounts tally to the outstanding.")
    ap.add_argument("file", nargs="?", default=INPUT_FILE, help="the worked recon (.xlsx)")
    ap.add_argument("--original", default=ORIGINAL_FILE, help="optional: the file before it was worked")
    ap.add_argument("--sheet", default=SHEET)
    ap.add_argument("--out", default=None, help="output file (default: <file>_checked.xlsx)")
    ap.add_argument("--relabel", action="store_true", default=RELABEL,
                    help="rename retired 'Not payable - ...' labels to their section in the copy")
    a = ap.parse_args(argv)
    if not a.file:
        sys.exit("No file given. Set INPUT_FILE at the top of the script, or pass the file name.")
    check(Path(a.file), Path(a.original) if a.original else None, a.sheet, Path(a.out) if a.out else None,
          a.relabel)


if __name__ == "__main__":
    main()

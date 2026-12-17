"""
Statement cleaner
=================

Takes any insurer statement, remittance, recon or hospital ledger export,
whatever its layout, and reshapes it into one standard set of columns that
matches the hospital system ledger, so the files can be matched.

What it fixes:
  - finds the real header row (statements often start with logos, titles, blanks)
  - recognises columns by name using config/columns.json (add synonyms there)
  - drops blank rows, repeated header rows and total/subtotal rows
  - invoice numbers: strips '.0', spaces and text; if the invoice column holds
    the insurer's own reference, recovers the hospital invoice number
    (branch + year + serial, e.g. 2024xxxxxxx) from any text column
  - amounts: removes commas, 'KES', brackets (negative), stray text
  - dates: parses mixed formats, day first
  - member numbers: a match key with punctuation removed (B/0118/02 = B-0118-02)
  - remarks: collapses whitespace and repeated phrases
  - exact duplicate lines and repeated invoices are kept but flagged

Every change is logged to a 'Cleaning log' sheet so nothing is silent.

Usage:
  python clean_statements.py statement.xlsx [--sheet NAME] [--out clean.xlsx]
"""

from __future__ import annotations

import argparse
import json
import re
from pathlib import Path

import pandas as pd

HERE = Path(__file__).parent
SYN_FILE = HERE / "config" / "columns.json"
RULES_FILE = HERE / "config" / "rules.json"

STANDARD = ["invoice_no", "invoice_valid", "claim_ref", "invoice_date", "member_no", "member_key",
            "patient_name", "scheme", "benefit", "total_invoice", "credit_voucher", "loaded_amount",
            "inadmissible", "wht", "paid", "outstanding", "remark", "transfer_number", "payment_date",
            "portal_status", "service_point", "file_no", "source_row", "clean_note"]
MONEY = ["total_invoice", "credit_voucher", "loaded_amount", "inadmissible", "wht", "paid", "outstanding"]


def _k(s) -> str:
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


class Cleaner:
    def __init__(self, syn_file=SYN_FILE, rules_file=RULES_FILE):
        self.rules_file = rules_file
        syn = json.loads(Path(syn_file).read_text())
        self.syn = {std: [_k(x) for x in names] for std, names in syn.items() if not std.startswith("_")}
        prefixes = json.loads(Path(rules_file).read_text()).get("branch_map", {}).keys()
        pre = "|".join(sorted(prefixes)) or r"\d{2}"
        # hospital invoice: branch prefix + 2-digit year (2018-2029) + 6-7 digit serial
        self.inv_re = re.compile(rf"(?<!\d)((?:{pre})(?:1[89]|2\d)\d{{6,7}})(?!\d)")
        self.log: list[dict] = []

    # ---------- structure ----------
    def find_header(self, raw: pd.DataFrame, max_scan=40) -> int:
        """Row index whose cells best match known column names."""
        best, best_row = 0, 0
        known = {s for names in self.syn.values() for s in names}
        for i in range(min(max_scan, len(raw))):
            score = sum(1 for v in raw.iloc[i].tolist() if _k(v) in known)
            if score > best:
                best, best_row = score, i
        return best_row

    def map_columns(self, cols) -> dict:
        """standard name -> original column (exact synonym first, then 'contains')."""
        mapping, used = {}, set()
        keyed = {c: _k(c) for c in cols}
        for std, names in self.syn.items():
            for n in names:  # synonyms are listed in priority order
                hit = next((c for c, k in keyed.items() if k == n and c not in used), None)
                if hit is not None:
                    mapping[std] = hit; used.add(hit); break
        # then 'contains' (e.g. "PORTAL STATUS 01.07.2025"), longest synonym wins,
        # short generic words like "status" never match by containment
        cands = []
        for std, names in self.syn.items():
            if std in mapping:
                continue
            for c, k in keyed.items():
                for n in names:
                    if len(n) >= 8 and n in k:
                        cands.append((len(n), std, c))
        for _, std, c in sorted(cands, reverse=True):
            if std not in mapping and c not in used:
                mapping[std] = c; used.add(c)
        return mapping

    # ---------- values ----------
    @staticmethod
    def money(v):
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return float("nan")
        if isinstance(v, (int, float)):
            return float(v)
        s = str(v).strip()
        neg = s.startswith("(") and s.endswith(")") or s.startswith("-")
        s = re.sub(r"[^\d.]", "", s)
        if not s or s.count(".") > 1:
            return float("nan")
        return -float(s) if neg else float(s)

    def invoice(self, v) -> str:
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return ""
        s = re.sub(r"\.0+$", "", str(v).strip())
        s = re.sub(r"\s+", "", s)
        m = self.inv_re.search(s)
        return m.group(1) if m else re.sub(r"[^0-9A-Za-z/-]", "", s)

    @staticmethod
    def member_key(v) -> str:
        return "" if pd.isna(v) else re.sub(r"[^A-Z0-9]", "", str(v).upper())

    @staticmethod
    def remark(v) -> str:
        if v is None or (isinstance(v, float) and pd.isna(v)):
            return ""
        s = re.sub(r"\s+", " ", str(v)).strip(" :;")
        parts, seen = [], set()
        for p in re.split(r"\s*;\s*|\s*:\s*(?=[A-Z])", s):
            key = p.lower().strip()
            if key and key not in seen:
                seen.add(key); parts.append(p.strip())
        return "; ".join(parts)

    # ---------- main ----------
    def clean(self, raw: pd.DataFrame, source: str = "") -> pd.DataFrame:
        hdr = self.find_header(raw)
        df = raw.iloc[hdr + 1:].copy()
        names, seen = [], {}
        for i, c in enumerate(raw.iloc[hdr].tolist()):
            n = str(c).strip() if pd.notna(c) and str(c).strip() else f"col{i}"
            seen[n] = seen.get(n, 0) + 1
            names.append(n if seen[n] == 1 else f"{n}.{seen[n] - 1}")  # repeated headers stay distinct
        df.columns = names
        df["source_row"] = df.index + 2  # Excel row number
        mapping = self.map_columns([c for c in df.columns if c != "source_row"])
        self.log.append({"file": source, "step": "header row", "detail": f"row {hdr + 1}"})
        for std, col in mapping.items():
            self.log.append({"file": source, "step": "column", "detail": f"{col} -> {std}"})

        out = pd.DataFrame({std: df[col].values for std, col in mapping.items()}, index=df.index)
        out["source_row"] = df["source_row"]
        n0 = len(out)

        # drop blank, repeated-header and total rows
        textcols = [c for c in out.columns if c not in MONEY + ["source_row"]]
        blank = out[textcols + [c for c in MONEY if c in out]].isna().all(axis=1)
        is_hdr = out.apply(lambda r: sum(_k(v) in self.syn.get(k, []) for k, v in r.items()) >= 2, axis=1)
        joined = out[textcols].apply(lambda r: " ".join(map(str, r.tolist())), axis=1)
        inv_txt = out["invoice_no"].map(str) if "invoice_no" in out else pd.Series("", index=out.index)
        tot = joined.str.contains(r"\b(?:sub\s*)?total\b", case=False, regex=True) & ~inv_txt.str.contains(r"\d{6,}", regex=True)
        for name, mask in (("blank row", blank), ("repeated header", is_hdr), ("total row", tot)):
            for r in out.loc[mask, "source_row"]:
                self.log.append({"file": source, "step": "dropped", "detail": f"Excel row {r}: {name}"})
        out = out[~(blank | is_hdr | tot)].copy()

        for c in MONEY:
            if c in out:
                out[c] = out[c].map(self.money)
        for c in ("invoice_date", "payment_date"):
            if c in out:
                out[c] = pd.to_datetime(out[c], errors="coerce", dayfirst=True)

        notes = pd.Series("", index=out.index)
        inv = out["invoice_no"].map(self.invoice) if "invoice_no" in out else pd.Series("", index=out.index)
        valid = inv.str.fullmatch(self.inv_re.pattern.replace("(?<!\\d)", "").replace("(?!\\d)", ""))
        # recover hospital invoice numbers hidden in other text columns
        if (~valid).any():
            for i in out.index[~valid]:
                for c in [x for x in ("claim_ref", "remark", "file_no") if x in out] + [c for c in df.columns if c not in mapping.values()]:
                    src = out.at[i, c] if c in out else df.at[i, c]
                    m = self.inv_re.search(str(src)) if src is not None else None
                    if m:
                        notes[i] += f"Invoice {m.group(1)} recovered from '{c}' (was '{inv[i]}'). "
                        inv[i] = m.group(1); valid[i] = True
                        break
        out["invoice_no"] = inv
        out["invoice_valid"] = valid.fillna(False)
        notes[~out["invoice_valid"]] += "Invoice number not in hospital format: match on member/date/amount. "

        if "member_no" in out:
            out["member_key"] = out["member_no"].map(self.member_key)
        for c in ("remark", "remark2"):
            if c in out:
                out[c] = out[c].map(self.remark)
        if "remark2" in out:
            out["remark"] = (out["remark"] + "; " + out.pop("remark2")).str.strip("; ")
        for c in ("patient_name", "scheme", "portal_status", "benefit", "service_point"):
            if c in out:
                out[c] = out[c].astype(str).str.replace(r"\s+", " ", regex=True).str.strip().replace({"nan": "", "None": ""})
        if "transfer_number" in out:
            out["transfer_number"] = out["transfer_number"].map(lambda v: re.sub(r"\.0+$", "", str(v)).strip() if pd.notna(v) else "")

        # duplicates
        key_cols = [c for c in out.columns if c not in ("source_row",)]
        # exact duplicate lines are KEPT and flagged: in a remittance they can be a
        # real double payment or the same payment listed twice. A person decides.
        dup = out.duplicated(subset=key_cols, keep=False)
        notes[dup] += "Exact duplicate line: check if paid twice or listed twice. "
        rep = out["invoice_valid"] & out["invoice_no"].duplicated(keep=False) & ~dup
        notes[rep] += "Invoice appears on more than one line (part payments or duplicate). "
        self.log.append({"file": source, "step": "flagged", "detail": f"{int(dup.sum())} lines are exact duplicates (kept, flagged)"})
        out["clean_note"] = notes.str.strip()

        self.log.append({"file": source, "step": "rows", "detail": f"{n0} read, {len(out)} kept, "
                         f"{int(out['invoice_valid'].sum())} with a hospital invoice number"})
        return out[[c for c in STANDARD if c in out.columns]].reset_index(drop=True)


def read_any(path: Path, sheet=None) -> dict[str, pd.DataFrame]:
    """Read every sheet (or one) with no header assumed, so the header can be found."""
    p = str(path).lower()
    if p.endswith((".xlsx", ".xlsm", ".xls")):
        sheets = pd.read_excel(path, sheet_name=sheet if sheet else None, header=None, dtype=object)
        return sheets if isinstance(sheets, dict) else {sheet: sheets}
    return {Path(path).stem: pd.read_csv(path, header=None, dtype=object)}


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("files", nargs="+")
    ap.add_argument("--sheet", default=None, help="only this sheet (default: every sheet)")
    ap.add_argument("--out", default="output/cleaned.xlsx")
    ap.add_argument("--rules", default=str(RULES_FILE), help="rules JSON (branch prefixes)")
    a = ap.parse_args(argv)
    cl = Cleaner(rules_file=a.rules)
    out = Path(a.out); out.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        for f in a.files:
            for name, raw in read_any(Path(f), a.sheet).items():
                if raw.dropna(how="all").shape[0] < 2:
                    continue
                tag = f"{Path(f).stem}-{name}"[:31]
                clean = cl.clean(raw, source=tag)
                clean.to_excel(xw, sheet_name=tag, index=False)
                print(f"{tag}: {len(clean)} lines, {int(clean['invoice_valid'].sum())} with hospital invoice no.")
        pd.DataFrame(cl.log).to_excel(xw, sheet_name="Cleaning log", index=False)
    print(f"-> {out}")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
03_draw_coding_samples.py — draws the pre-registered coding samples and builds the
Excel coding workbooks for "The Two Errors of Bank Fraud Controls".

Pre-registration: Zenodo DOI 10.5281/zenodo.24955840 (version 1.0, 7 Dec 2026).

What it does (all locally, on the 19 March 2026 CFPB bulk file):
  1. Keeps complaints received 2015-03-19 .. 2025-12-31 that carry a narrative.
  2. Assigns each to a sample group (Appendix D / Tables D1–D2 of the deposit):
       closure strand: DEP_CLOSED, DEP_REFUSED, DEP_FUNDS, DEP_LEGACY, FREEZE_CAND, CC_CLOSED
       fraud strand:   REGE_FRAUD, REGE_ACH, REGE_PREPAID, REGE_LEGACY, ONBOARD_FRAUD, CC_FRAUD
  3. Validation set: 1,000 narratives per strand, stratified by group x year
     (proportional allocation, at least one per non-empty stratum, largest remainder),
     seed 20261205.
  4. Pilot: 25 narratives per strand, simple random from outside the validation set,
     seed 20261206.
  5. Reliability subsample: 150 per strand, simple random from the validation set,
     seed 20261207.
  6. Writes coding workbooks. The coder workbooks contain ONLY: row ID, strand, product,
     sub-product, issue, sub-issue and narrative. No company, complaint ID, date or company
     response appears in any workbook. The private key linking row IDs to complaint IDs is
     written separately and must stay on this computer.

Outputs (in --out):
  Coder1_Pilot_Workbook.xlsx         50 rows   (first coder)
  Coder1_Validation_Workbook.xlsx    2,000 rows (first coder; reliability rows NOT marked)
  Coder2_Pilot_Workbook.xlsx         50 rows   (second coder; same pilot rows)
  Coder2_Reliability_Workbook.xlsx   300 rows  (second coder)
  PRIVATE_row_key.csv                row_id -> complaint ID, group, year, set membership
  sampling_manifest.csv              aggregate counts per stratum + seeds + file hashes

Usage:
  python3 03_draw_coding_samples.py /path/to/complaints.csv --out ~/two_errors_coding
Requires: Python 3.8+, openpyxl  (pip3 install openpyxl)
"""
import argparse, csv, hashlib, os, random, re, sys
from collections import Counter, defaultdict

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.formatting.rule import FormulaRule
except ImportError:
    sys.exit("openpyxl is missing. Install it with:  pip3 install openpyxl")

WIN_START, WIN_END = "2015-03-19", "2025-12-31"
N_VALID, N_PILOT, N_REL = 1000, 25, 150
SEED_VALID, SEED_PILOT, SEED_REL = 20261205, 20261206, 20261207
MAX_CELL = 32000

FREEZE_RX = re.compile(r"\bfroze\b|\bfrozen\b|\bfreez|\blocked (me )?out\b|\brestrict(ed|ion)\b|on hold\b", re.I)


def norm(s):
    return (s or "").strip().lower()


def group_of(product, issue, sub, narr):
    p, i, s = norm(product), norm(issue), norm(sub)
    deposit = any(k in p for k in ("checking", "savings", "bank account"))
    payment = any(k in p for k in ("money transfer", "virtual currency"))
    prepaid = "prepaid" in p and "credit card" not in p
    credit = "credit card" in p  # includes 'credit card or prepaid card'
    # ---- closure strand ----
    if deposit and i in ("closing an account", "closing your account") and s == "company closed your account":
        return "closure", "DEP_CLOSED"
    if credit and i in ("closing your account", "closing an account") and s == "company closed your account":
        return "closure", "CC_CLOSED"
    if deposit and i == "opening an account" and s == "unable to open an account":
        return "closure", "DEP_REFUSED"
    if deposit and s == "funds not received from closed account":
        return "closure", "DEP_FUNDS"
    if (deposit or prepaid) and i in ("account opening, closing, or management", "managing, opening, or closing account") and s == "":
        return "closure", "DEP_LEGACY"
    access = (deposit and i == "managing an account" and s in (
                "deposits and withdrawals", "problem accessing account", "funds not handled or disbursed as instructed")) or \
             (payment and (i.startswith("money was not available when promised") or
                           i.startswith("managing, opening, or closing your mobile") or
                           i.startswith("trouble accessing funds in your mobile")))
    if access and FREEZE_RX.search(narr):
        return "closure", "FREEZE_CAND"
    # ---- fraud strand ----
    if deposit and i == "opening an account" and s == "account opened as a result of fraud":
        return "fraud", "ONBOARD_FRAUD"
    if (deposit or payment or prepaid) and i == "fraud or scam":
        return "fraud", "REGE_FRAUD"
    if (deposit or payment or prepaid) and (i.startswith("unauthorized transactions or other transaction") or
                                            i == "unauthorized transactions/trans. issues"):
        return "fraud", "REGE_FRAUD"
    if deposit and i.startswith("problem with a lender or other company charging your account") and s == "transaction was not authorized":
        return "fraud", "REGE_ACH"
    if (prepaid or payment) and i == "problem with a purchase or transfer" and s.startswith("charged for a purchase or transfer you did not make"):
        return "fraud", "REGE_PREPAID"
    if deposit and i == "identity theft / fraud / embezzlement":
        return "fraud", "REGE_LEGACY"
    if credit and i.startswith("problem with a purchase shown on your statement") and s.startswith("card was charged for something you did not purchase"):
        return "fraud", "CC_FRAUD"
    return None, None


def allocate(strata_sizes, total):
    """Proportional allocation, >=1 per non-empty stratum, largest remainder, capped at stratum size."""
    keys = sorted(k for k, n in strata_sizes.items() if n > 0)
    alloc = {k: 1 for k in keys}
    left = total - len(keys)
    if left < 0:
        raise SystemExit("More strata than sample size; cannot give one per stratum.")
    pop = sum(strata_sizes[k] - 1 for k in keys)
    raw = {k: left * (strata_sizes[k] - 1) / pop for k in keys}
    for k in keys:
        alloc[k] += int(raw[k])
    rem = total - sum(alloc.values())
    for k in sorted(keys, key=lambda k: (-(raw[k] - int(raw[k])), k)):
        if rem == 0:
            break
        if alloc[k] < strata_sizes[k]:
            alloc[k] += 1
            rem -= 1
    for k in keys:
        alloc[k] = min(alloc[k], strata_sizes[k])
    return alloc


CODES = {
    "closure": [
        ("C1 Who acted", ["C1-1 Bank-initiated", "C1-2 Consumer-initiated", "C1-3 Legal order", "C1-4 Routine check hold", "C1-5 Other", "C1-9 Unclear"]),
        ("C2 Action", ["C2-1 Closure", "C2-2 Freeze or loss of access", "C2-3 Refusal to open", "C2-9 Unclear", "NA"]),
        ("C3 Bank's reason", ["C3-0 No reason given", "C3-1 Fraud or suspicious activity", "C3-2 Identity or verification", "C3-3 Negative balance, screening or delinquency", "C3-4 Substantive policy", "C3-5 Other stated reason", "C3-9 Unclear", "NA"]),
        ("C4 Funds", ["C4-1 Returned in full", "C4-2 Partly returned", "C4-3 Not returned or held", "C4-8 Not applicable", "C4-9 Not mentioned", "NA"]),
    ],
    "fraud": [
        ("F1 Scope", ["F1-1 Fraud loss", "F1-2 Merchant dispute", "F1-3 Misdirected payment", "F1-4 Account opened by fraud", "F1-5 Other"]),
        ("F2 Who gave instruction", ["F2-1 Third-party unauthorized", "F2-2 Credentials obtained by deception", "F2-3 Authorized push payment (scam)", "F2-9 Unclear", "NA"]),
        ("F3 Scam type", ["F3-1 Investment", "F3-2 Romance", "F3-3 Impersonation", "F3-4 Purchase", "F3-5 Employment or overpayment", "F3-6 Other", "NA"]),
        ("F4 Payment rail", ["F4-1 P2P app", "F4-2 Wire", "F4-3 ACH", "F4-4 Debit card or ATM", "F4-5 Credit card", "F4-6 Cheque", "F4-7 Crypto", "F4-8 Other", "F4-9 Unclear", "NA"]),
    ],
}
FIXED = ["row_id", "strand", "product", "sub_product", "issue", "sub_issue", "narrative"]
TAIL = ["multiple", "comment", "coder", "date"]


def build_workbook(path, rows_by_strand, title):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hdr_fill = PatternFill("solid", fgColor="1F4E79")
    yellow = PatternFill("solid", fgColor="FFF2CC")
    lists = wb.create_sheet("_lists")
    col = 1
    list_refs = {}
    for strand in ("closure", "fraud"):
        for name, opts in CODES[strand]:
            for r, o in enumerate(opts, start=1):
                lists.cell(row=r, column=col, value=o)
            L = openpyxl.utils.get_column_letter(col)
            list_refs[name] = f"'_lists'!${L}$1:${L}${len(opts)}"
            col += 1
    lists.cell(row=1, column=col, value="Yes"); lists.cell(row=2, column=col, value="No")
    L = openpyxl.utils.get_column_letter(col)
    list_refs["multiple"] = f"'_lists'!${L}$1:${L}$2"
    lists.sheet_state = "hidden"

    for strand in ("closure", "fraud"):
        rows = rows_by_strand.get(strand, [])
        ws = wb.create_sheet("Closure" if strand == "closure" else "Fraud")
        code_names = [n for n, _ in CODES[strand]]
        headers = FIXED + code_names + TAIL
        for c, h in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=c, value=h)
            cell.font = Font(bold=True, color="FFFFFF"); cell.fill = hdr_fill
            cell.alignment = Alignment(wrap_text=True, vertical="center")
        for r, rec in enumerate(rows, start=2):
            narr = rec["narrative"]
            if len(narr) > MAX_CELL:
                narr = narr[:MAX_CELL] + " [TRUNCATED FOR EXCEL — ask the project lead for the full text]"
            vals = [rec["row_id"], strand, rec["product"], rec["sub_product"], rec["issue"], rec["sub_issue"], narr]
            for c, v in enumerate(vals, start=1):
                cell = ws.cell(row=r, column=c, value=v)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
            for c in range(len(FIXED) + 1, len(headers) + 1):
                ws.cell(row=r, column=c).protection = openpyxl.styles.Protection(locked=False)
        widths = [9, 8, 18, 18, 22, 22, 90] + [24] * len(code_names) + [10, 30, 8, 12]
        for c, w in enumerate(widths, start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = w
        ws.freeze_panes = "H2"
        n = len(rows) + 1
        if n > 1:
            for k, name in enumerate(code_names + ["multiple"]):
                c = len(FIXED) + 1 + k
                L = openpyxl.utils.get_column_letter(c)
                dv = DataValidation(type="list", formula1=list_refs[name], allow_blank=True,
                                    showErrorMessage=True, errorTitle="Invalid code",
                                    error="Please choose a code from the drop-down list.")
                ws.add_data_validation(dv); dv.add(f"{L}2:{L}{n}")
                ws.conditional_formatting.add(f"{L}2:{L}{n}", FormulaRule(formula=[f'LEN({L}2)=0'], fill=yellow))
        ws.protection.sheet = True
        ws.protection.formatColumns = False
        ws.protection.formatRows = False
        ws.protection.autoFilter = False
        ws.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(len(headers))}{max(n, 1)}"

    ql = wb.create_sheet("Question_log")
    for c, h in enumerate(["date", "row_id", "general question about the codebook (do not state your code)", "answer"], start=1):
        ql.cell(row=1, column=c, value=h).font = Font(bold=True)
    ql.column_dimensions["C"].width = 80; ql.column_dimensions["D"].width = 60

    cc = wb.create_sheet("Code_card")
    cc.cell(row=1, column=1, value=title).font = Font(bold=True, size=13)
    r = 3
    for strand in ("closure", "fraud"):
        for name, opts in CODES[strand]:
            cc.cell(row=r, column=1, value=name).font = Font(bold=True)
            cc.cell(row=r, column=2, value=" · ".join(opts)); r += 1
        r += 1
    cc.column_dimensions["A"].width = 26; cc.column_dimensions["B"].width = 140
    wb.save(path)


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("csv_path")
    ap.add_argument("--out", default=os.path.expanduser("~/two_errors_coding"))
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    csv.field_size_limit(sys.maxsize)

    pool = {"closure": defaultdict(list), "fraud": defaultdict(list)}  # strand -> (group, year) -> [rec]
    total = 0
    with open(a.csv_path, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            total += 1
            if total % 1_000_000 == 0:
                print(f"  {total:,} rows read…", flush=True)
            d = row["Date received"] or ""
            if not (WIN_START <= d <= WIN_END):
                continue
            narr = (row["Consumer complaint narrative"] or "").strip()
            if not narr:
                continue
            strand, grp = group_of(row["Product"], row["Issue"], row["Sub-issue"], narr)
            if not strand:
                continue
            pool[strand][(grp, d[:4])].append({
                "cid": row["Complaint ID"], "group": grp, "year": d[:4],
                "product": row["Product"] or "", "sub_product": row["Sub-product"] or "",
                "issue": row["Issue"] or "", "sub_issue": row["Sub-issue"] or "", "narrative": narr})

    manifest, key_rows = [], []
    coder1_pilot, coder1_valid, coder2_rel = {}, {}, {}
    for strand in ("closure", "fraud"):
        strata = pool[strand]
        for k in strata:
            strata[k].sort(key=lambda r: int(r["cid"]) if r["cid"].isdigit() else 0)
        sizes = {k: len(v) for k, v in strata.items()}
        alloc = allocate(sizes, N_VALID)
        rng = random.Random(SEED_VALID)
        valid = []
        for k in sorted(alloc):
            valid += rng.sample(strata[k], alloc[k])
            manifest.append([strand, k[0], k[1], sizes[k], alloc[k]])
        valid_ids = {r["cid"] for r in valid}
        rest = sorted((r for v in strata.values() for r in v if r["cid"] not in valid_ids),
                      key=lambda r: int(r["cid"]) if r["cid"].isdigit() else 0)
        pilot = random.Random(SEED_PILOT).sample(rest, N_PILOT)
        valid.sort(key=lambda r: int(r["cid"]) if r["cid"].isdigit() else 0)
        rel = random.Random(SEED_REL).sample(valid, N_REL)
        rel_ids = {r["cid"] for r in rel}
        # row IDs: random order so position reveals nothing
        prefix = "C" if strand == "closure" else "F"
        order = list(valid); random.Random(SEED_VALID + 1).shuffle(order)
        for i, r in enumerate(order, start=1):
            r["row_id"] = f"{prefix}{i:04d}"
        for i, r in enumerate(pilot, start=1):
            r["row_id"] = f"{prefix}P{i:02d}"
        coder1_valid[strand] = sorted(order, key=lambda r: r["row_id"])
        coder1_pilot[strand] = pilot
        coder2_rel[strand] = sorted(rel, key=lambda r: r["row_id"])
        for r in order:
            key_rows.append([r["row_id"], r["cid"], strand, r["group"], r["year"], "validation", "Y" if r["cid"] in rel_ids else "N"])
        for r in pilot:
            key_rows.append([r["row_id"], r["cid"], strand, r["group"], r["year"], "pilot", "N"])
        print(f"  {strand}: pool {sum(sizes.values()):,} narratives in {len(sizes)} strata; "
              f"validation {len(valid)}, pilot {len(pilot)}, reliability {len(rel)}")

    out = {
        "Coder1_Pilot_Workbook.xlsx": (coder1_pilot, "Pilot workbook — first coder"),
        "Coder1_Validation_Workbook.xlsx": (coder1_valid, "Validation workbook — first coder"),
        "Coder2_Pilot_Workbook.xlsx": (coder1_pilot, "Pilot workbook — second coder"),
        "Coder2_Reliability_Workbook.xlsx": (coder2_rel, "Reliability workbook — second coder"),
    }
    for name, (rows, title) in out.items():
        build_workbook(os.path.join(a.out, name), rows, title)
        print("  wrote", name)

    with open(os.path.join(a.out, "PRIVATE_row_key.csv"), "w", newline="") as g:
        w = csv.writer(g)
        w.writerow(["row_id", "complaint_id", "strand", "group", "year", "set", "in_reliability_subsample"])
        w.writerows(sorted(key_rows))
    with open(os.path.join(a.out, "sampling_manifest.csv"), "w", newline="") as g:
        w = csv.writer(g)
        w.writerow(["strand", "group", "year", "pool_narratives", "validation_allocated"])
        w.writerows(manifest)
        w.writerow([])
        w.writerow(["setting", "value"])
        for k, v in [("window", f"{WIN_START} to {WIN_END}"), ("seed_validation", SEED_VALID),
                     ("seed_pilot", SEED_PILOT), ("seed_reliability", SEED_REL),
                     ("rows_read", total), ("source_sha256", sha256(a.csv_path))]:
            w.writerow([k, v])
        for name in out:
            w.writerow([f"sha256 {name}", sha256(os.path.join(a.out, name))])
    print(f"\nDone. Outputs in {a.out}\nKeep PRIVATE_row_key.csv on this computer only.")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
two_errors_audit.py — sample-scoping audit for
"The Two Errors of Bank Fraud Controls" (CFPB complaints, Dec 2011 – 19 Mar 2026).

Runs locally on the full CFPB complaints.csv. Writes AGGREGATE COUNTS ONLY:
no narrative text, no complaint IDs, no ZIP codes leave this script.

Strands
  closure : account closing / opening / freezing problems (Type I errors)
  fraud   : fraud, scam and unauthorized-transaction problems (Type II errors)
  (a complaint can match both; it is counted in each and flagged 'both')

Usage
  python3 two_errors_audit.py /path/to/complaints.csv --out ~/two_errors_audit_out

Standard library only (Python 3.8+).
"""
import argparse, csv, os, re, sys
from collections import Counter, defaultdict

# Products in scope: deposit accounts, payments, prepaid, and credit cards
# (credit cards kept as a Reg Z contrast group; filter later if not needed).
PRODUCT_KEYS = ("checking", "savings", "bank account", "money transfer",
                "virtual currency", "prepaid", "credit card")

CLOSURE_RX = re.compile(r"clos(e|ed|ing) (an |your |the )?account|opening an account|"
                        r"open an account|account opening|frozen|freez|"
                        r"restrict(ed)? (access|account)|unable to open", re.I)
FRAUD_RX = re.compile(r"fraud|scam|unauthori[sz]ed|not authori[sz]ed|"
                      r"identity theft|didn't make|did not make|"
                      r"charged for something you did not purchase", re.I)

# Narrative keyword probes — counted only, never written out.
PROBES = {
    "zelle": r"\bzelle\b", "venmo": r"\bvenmo\b", "cash_app": r"\bcash ?app\b",
    "paypal": r"\bpaypal\b", "wire": r"\bwire(d)? (transfer)?\b",
    "ach": r"\bach\b", "crypto": r"crypto|bitcoin",
    "scam_word": r"\bscam(med|mer|s)?\b", "impersonat": r"impersonat|pretend(ed|ing) to be",
    "romance": r"romance|dating", "investment": r"invest(ment|ing)",
    "i_authorized": r"\bi (sent|authori[sz]ed|made) (the|this|a) (payment|transfer)",
    "reg_e": r"\breg(ulation)? e\b|electronic fund transfer act|\befta\b",
    "no_reason": r"no (reason|explanation)|without (any )?(reason|explanation|notice)|"
                 r"refus\w+ to (tell|explain|give)",
    "closed_my_account": r"closed my (bank |checking |savings )?account",
    "frozen": r"froze|frozen|freez", "kyc_docs": r"verif(y|ication)|identity documents|\bkyc\b",
    "chexsystems": r"chex ?systems|early warning", "sar_mention": r"\bsar\b|suspicious activity",
    "check_held": r"hold on (my |the )?(check|funds|deposit)",
}
PROBES = {k: re.compile(v, re.I) for k, v in PROBES.items()}


def year_of(d):
    return d[:4] if d and d[:4].isdigit() else "NA"


def resp_bucket(r):
    r = (r or "").lower()
    if "monetary" in r and "non" not in r:
        return "monetary"
    if "non-monetary" in r or "nonmonetary" in r:
        return "nonmonetary"
    if "explanation" in r:
        return "explanation"
    if "in progress" in r:
        return "in_progress"
    if r.strip():
        return "other"
    return "missing"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("csv_path")
    ap.add_argument("--out", default=os.path.expanduser("~/two_errors_audit_out"))
    ap.add_argument("--min-company", type=int, default=50,
                    help="suppress companies with fewer complaints than this")
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    csv.field_size_limit(sys.maxsize)

    issue_tab = Counter()          # (strand, product, sub_product, issue, sub_issue, has_narr, resp) -> n
    year_tab = Counter()           # (strand, year, has_narr, resp) -> n
    comp_tab = Counter()           # (strand, company, has_narr, resp) -> n
    probe_tab = Counter()          # (strand, year, probe) -> n (narrative complaints only)
    overlap = Counter()
    total = in_scope = 0

    with open(a.csv_path, newline="", encoding="utf-8") as f:
        rd = csv.DictReader(f)
        need = {"Date received", "Product", "Sub-product", "Issue", "Sub-issue",
                "Consumer complaint narrative", "Company", "Company response to consumer"}
        missing = need - set(rd.fieldnames or [])
        if missing:
            sys.exit(f"Missing columns: {sorted(missing)}\nFound: {rd.fieldnames}")

        for row in rd:
            total += 1
            if total % 1_000_000 == 0:
                print(f"  {total:,} rows read…", flush=True)
            prod = row["Product"] or ""
            if not any(k in prod.lower() for k in PRODUCT_KEYS):
                continue
            issue, sub = row["Issue"] or "", row["Sub-issue"] or ""
            text_cat = f"{issue} | {sub}"
            s_clo = bool(CLOSURE_RX.search(text_cat))
            s_fra = bool(FRAUD_RX.search(text_cat))
            if not (s_clo or s_fra):
                continue
            in_scope += 1
            overlap["both" if s_clo and s_fra else ("closure" if s_clo else "fraud")] += 1

            narr = row["Consumer complaint narrative"] or ""
            has_n = "Y" if narr.strip() else "N"
            yr = year_of(row["Date received"])
            resp = resp_bucket(row["Company response to consumer"])
            comp = row["Company"] or "NA"
            hits = [k for k, rx in PROBES.items() if rx.search(narr)] if has_n == "Y" else []

            for strand, on in (("closure", s_clo), ("fraud", s_fra)):
                if not on:
                    continue
                issue_tab[(strand, prod, row["Sub-product"] or "", issue, sub, has_n, resp)] += 1
                year_tab[(strand, yr, has_n, resp)] += 1
                comp_tab[(strand, comp, has_n, resp)] += 1
                for k in hits:
                    probe_tab[(strand, yr, k)] += 1

    def write(name, header, rows):
        p = os.path.join(a.out, name)
        with open(p, "w", newline="", encoding="utf-8") as g:
            w = csv.writer(g); w.writerow(header); w.writerows(rows)
        print("  wrote", p)

    write("audit_issue_table.csv",
          ["strand", "product", "sub_product", "issue", "sub_issue", "has_narrative", "response", "n"],
          [list(k) + [v] for k, v in sorted(issue_tab.items())])
    write("audit_by_year.csv", ["strand", "year", "has_narrative", "response", "n"],
          [list(k) + [v] for k, v in sorted(year_tab.items())])

    comp_tot = defaultdict(int)
    for (s, c, _, _), v in comp_tab.items():
        comp_tot[(s, c)] += v
    write("audit_by_company.csv", ["strand", "company", "has_narrative", "response", "n"],
          [list(k) + [v] for k, v in sorted(comp_tab.items())
           if comp_tot[(k[0], k[1])] >= a.min_company])
    write("audit_narrative_probes.csv", ["strand", "year", "probe", "n_narratives_matching"],
          [list(k) + [v] for k, v in sorted(probe_tab.items())])
    write("audit_summary.csv", ["metric", "value"],
          [["rows_total", total], ["rows_in_scope", in_scope]] +
          [[f"strand_{k}", v] for k, v in sorted(overlap.items())])
    print(f"\nDone. {total:,} rows read; {in_scope:,} in scope. Outputs in {a.out}")


if __name__ == "__main__":
    main()

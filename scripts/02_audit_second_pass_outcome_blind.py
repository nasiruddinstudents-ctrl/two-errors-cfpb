#!/usr/bin/env python3
"""
two_errors_audit_v2.py — second-pass, OUTCOME-BLIND scoping audit for
"The Two Errors of Bank Fraud Controls".

Purpose: fix the sample definition before pre-registration.
  * lists EVERY issue/sub-issue label in the in-scope products (not just keyword hits),
    so account freezes and loss of access can be located;
  * splits counts by product and by the analysis window;
  * counts narratives matching freeze / closure / authorization / scam probes;
  * finds the first and last narrative dates (to set the window start);
  * lists companies for FDIC and fintech/BaaS matching.

Deliberately does NOT tabulate company responses by any label or class,
so no relief rates are seen before the pre-registration is posted.
Only aggregate counts are written; no narrative text or complaint IDs.

Usage:
  python3 two_errors_audit_v2.py complaints.csv --out ~/two_errors_audit_v2_out
"""
import argparse, csv, os, re, sys
from collections import Counter

PRODUCT_KEYS = ("checking", "savings", "bank account", "money transfer",
                "virtual currency", "prepaid", "credit card")
WIN_START, WIN_END = "2015-01-01", "2025-12-31"   # start refined from narrative dates

PROBES = {
    "freeze": r"\bfroze\b|\bfrozen\b|\bfreez|\blocked (me )?out\b|\brestrict(ed|ion)\b|on hold\b",
    "closed_by_bank": r"(they|bank|company|[a-z]+ bank) closed my (bank |checking |savings )?account|"
                      r"closed my account without|decided to close my account|close my account due",
    "no_reason": r"no (reason|explanation)|without (any )?(reason|explanation|notice)|"
                 r"refus\w+ to (tell|explain|give)|won'?t (tell|explain)",
    "i_authorized": r"\bi (sent|authori[sz]ed|made|transferred|wired) (the |this |a |them |him |her )?"
                    r"(money|payment|transfer|funds)",
    "not_me": r"i did not (make|authori[sz]e)|i didn'?t (make|authori[sz]e)|someone (else )?(accessed|hacked)",
    "scam_word": r"\bscam(med|mer|mers|s)?\b",
}
PROBES = {k: re.compile(v, re.I) for k, v in PROBES.items()}
PROBE_KEYS = list(PROBES)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("csv_path")
    ap.add_argument("--out", default=os.path.expanduser("~/two_errors_audit_v2_out"))
    ap.add_argument("--min-company", type=int, default=50)
    a = ap.parse_args()
    os.makedirs(a.out, exist_ok=True)
    csv.field_size_limit(sys.maxsize)

    labels = Counter()                 # (product, sub_product, issue, sub_issue, window) -> n
    labels_narr = Counter()            # same key -> n with narrative
    probes = Counter()                 # same key + probe -> n narratives matching
    months = Counter(); months_narr = Counter()
    resp_labels = Counter()
    companies = Counter()
    first_narr = last_narr = None
    total = in_prod = 0

    with open(a.csv_path, newline="", encoding="utf-8") as f:
        rd = csv.DictReader(f)
        for row in rd:
            total += 1
            if total % 1_000_000 == 0:
                print(f"  {total:,} rows read…", flush=True)
            resp_labels[row["Company response to consumer"] or "(blank)"] += 1
            prod = row["Product"] or ""
            if not any(k in prod.lower() for k in PRODUCT_KEYS):
                continue
            in_prod += 1
            d = row["Date received"] or ""
            win = "in" if WIN_START <= d <= WIN_END else "out"
            key = (prod, row["Sub-product"] or "", row["Issue"] or "", row["Sub-issue"] or "", win)
            labels[key] += 1
            months[d[:7]] += 1
            companies[row["Company"] or "NA"] += 1
            narr = row["Consumer complaint narrative"] or ""
            if narr.strip():
                labels_narr[key] += 1
                months_narr[d[:7]] += 1
                first_narr = d if first_narr is None or d < first_narr else first_narr
                last_narr = d if last_narr is None or d > last_narr else last_narr
                for k, rx in PROBES.items():
                    if rx.search(narr):
                        probes[key + (k,)] += 1

    def write(name, header, rows):
        p = os.path.join(a.out, name)
        with open(p, "w", newline="", encoding="utf-8") as g:
            w = csv.writer(g); w.writerow(header); w.writerows(rows)
        print("  wrote", p)

    write("v2_label_table.csv",
          ["product", "sub_product", "issue", "sub_issue", "window", "n", "n_narrative"] +
          [f"narr_{k}" for k in PROBE_KEYS],
          [list(k) + [v, labels_narr[k]] + [probes[k + (p,)] for p in PROBE_KEYS]
           for k, v in sorted(labels.items(), key=lambda x: -x[1])])
    write("v2_months.csv", ["month", "n", "n_narrative"],
          [[m, months[m], months_narr[m]] for m in sorted(months)])
    write("v2_response_labels.csv", ["response_label_all_products", "n"],
          sorted(resp_labels.items(), key=lambda x: -x[1]))
    write("v2_companies.csv", ["company", "n_in_scope_products"],
          [[c, n] for c, n in companies.most_common() if n >= a.min_company])
    write("v2_summary.csv", ["metric", "value"],
          [["rows_total", total], ["rows_in_scope_products", in_prod],
           ["first_narrative_date", first_narr], ["last_narrative_date", last_narr],
           ["window", f"{WIN_START} to {WIN_END}"]])
    print(f"\nDone. {total:,} rows; {in_prod:,} in scope products. Outputs in {a.out}")


if __name__ == "__main__":
    main()

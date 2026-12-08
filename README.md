# The Two Errors of Bank Fraud Controls

Code for **"The Two Errors of Bank Fraud Controls: Account Closures, Unreimbursed Scams, and Consumer Redress in U.S. Banking"** by Mohammad Nasir Uddin (Westcliff University, ORCID [0009-0009-0990-4616](https://orcid.org/0009-0009-0990-4616)).

**Pre-registration:** Zenodo, version 1.0, 7 December 2026 — [doi.org/10.5281/zenodo.24955840](https://doi.org/10.5281/zenodo.24955840) (pre-registration, Codebook v1.0, CFPB label mapping).

## What the study does

Bank fraud and anti-money-laundering controls can make two kinds of contested error:

- **Contested false positives:** customers who say they did nothing wrong have deposit accounts closed, frozen or refused.
- **Contested false negatives:** fraudulent payments get through. Regulation E reimburses unauthorized transfers but not scams in which the consumer made the payment.

Using consumer complaint narratives from the CFPB Consumer Complaint Database (complaints received 19 March 2015 – 31 December 2025), the study measures why consumers report their accounts were closed and how redress for complainants depends on which side of these legal lines a complaint falls. Results describe contested actions and redress for complainants, not rates of bank error.

## Data

Source: CFPB Consumer Complaint Database, bulk download of 19 March 2026 (14,018,095 complaints; 3,744,205 with narratives). The CFPB stopped publishing narratives on 14 August 2026.

**This repository contains no complaint data and no narrative text.** All scripts run locally on the raw file and write aggregate counts only, except the coding workbooks, which stay with the coders and are never uploaded here.

## Scripts

| Script | Purpose | Writes |
|---|---|---|
| `scripts/01_audit_first_pass.py` | First-pass scoping audit: strand counts by label, year and company response | counts only |
| `scripts/02_audit_second_pass_outcome_blind.py` | Outcome-blind audit: every in-scope label by product and window, narrative keyword counts, narrative date range | counts only |
| `scripts/03_draw_coding_samples.py` | Draws the pre-registered coding samples (validation 1,000 per strand, pilot 25, reliability 150; seeds 20261205–07) and builds the coding workbooks | workbooks kept locally; manifest of counts and hashes |

Later scripts (agreement statistics, classifier, pre-registered analysis) will be added as each stage is completed.

Python 3.8+. Scripts 01–02 use the standard library only; script 03 also needs `openpyxl`.

```bash
python3 scripts/02_audit_second_pass_outcome_blind.py /path/to/complaints.csv --out outputs/audit_v2
python3 scripts/03_draw_coding_samples.py /path/to/complaints.csv --out ~/two_errors_coding
```

## Licence

Code: MIT. Documentation: CC BY 4.0.

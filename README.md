# P2P Continuous Controls Monitoring (CCM) & Fraud Analytics

Automated SQL + Python audit tests over a procure-to-pay dataset
(`employees`, `vendors`, `purchase_orders`, `goods_receipts`, `invoices`).
One command produces a ranked exception report in Excel and CSV.

## Quick start
```bash
pip install -r requirements.txt
python p2p_ccm.py --data-dir data --out-dir output      # run all tests + build report
python test_p2p_ccm.py                                   # unit tests (or: pytest -q)
```
Layout: `p2p_ccm.py` (pipeline) | `sql/p2p_tests.sql` (same tests in SQL) |
`test_p2p_ccm.py` (synthetic-data unit tests) | `data/` (input CSVs) | `output/` (report).

## The tests
| ID | Test | Rules | Logic |
|----|------|-------|-------|
| T1 | Three-way match | NO_PO, NO_GRN, OVER_PO, OVER_GRN, PAID_BEFORE_GRN, VENDOR_MISMATCH, PO_NOT_APPROVED | Invoice vs PO vs goods receipt. Cumulative invoiced per PO is compared, so a second invoice on the same PO is caught. Tolerance 2%. Pending invoices are tested too, so they can be blocked before payment. |
| T2 | Split POs | SPLIT_PO | Two or more POs to one vendor within 2 days, each 90-100% of an approval tier (5k/10k/15k/25k, read from the employee master), combined value above the tier. Pairs are linked into clusters. |
| T3 | Duplicate payments | DUP_EXACT, DUP_INVNO_NEAR, DUP_AMT_7D | Same vendor+amount+payment date; invoice numbers equal after normalisation (`INV-101` ~ `INV-101A` ~ `INV-101-DUP`) or fuzzy-similar with same PO/amount; same amount paid within 7 days. Standard price points (>5% of invoices) are ignored by DUP_AMT_7D. |
| T4 | Ghost vendor / conflict of interest | COI_BANK, COI_PHONE, COI_ADDRESS, COI_ADDRESS_NEAR, VENDOR_SHARED_*, INACTIVE_VENDOR_PAID | Vendor master vs employee master on normalised bank, phone (last 10 digits) and address; fuzzy address match only when the street number matches (avoids template false positives). Severity escalates when 2+ signals agree or the employee touched POs to that vendor. |
| S1 | Approval-limit breach | APPROVAL_LIMIT_BREACH | PO above the approver's personal limit. |
| S2 | Self-approval (SoD) | (dataset-level) | Requestor = approver. Shown on the Supplementary tab, not scored. |

## Scoring
Each rule has editable risk points (`Rules` sheet in the workbook, `RULES` in code).
Vendor score = points of each **distinct** rule hit + a capped bonus for repeats, so volume
alone cannot outrank a genuine conflict of interest. Tiers: Critical >= 85, High >= 55, Medium >= 30.
All Excel summaries are live formulas: edit a weight and everything re-scores.

## Validation
* `sql/p2p_tests.sql` re-implements every test in SQL; each run cross-checks SQL vs Python row
  counts (shown on the `Data Quality` sheet). SQL covers exact/normalised matching; fuzzy matching is Python-only.
* `test_p2p_ccm.py` checks each rule against a hand-built dataset with known answers.
* Tune thresholds with flags: `--tolerance 0.05 --split-band 0.85 --split-window-days 3`.

## Run the SQL directly
Load the CSVs as tables named like the files (SQLite: `.mode csv` / `.import`), then run any
`-- name:` block. For DuckDB/Postgres replace `julianday()` differences with date subtraction.

## Scheduling (the "continuous" part)
```cron
0 6 * * *  cd /path/to/p2p_ccm && python p2p_ccm.py --data-dir /exports/latest >> ccm.log 2>&1
```
Point `--data-dir` at a nightly ERP extract; email or ticket the Critical/High rows.

## Caveats
Exceptions are indicators for investigation, not conclusions of fraud. All 350 POs in the sample
are self-approved and many orphan PO IDs exist, which may reflect how the dataset was generated.

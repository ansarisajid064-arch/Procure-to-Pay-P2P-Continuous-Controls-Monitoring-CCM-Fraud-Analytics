# P2P Continuous Controls Monitoring (CCM) & Fraud Analytics

Automated **SQL + Python** audit tests that scan a procure-to-pay dataset for control failures and fraud indicators, then produce a ranked exception report in Excel and CSV.

**Business problem:** in procure-to-pay, money leaves the company on the strength of three documents (purchase order, goods receipt, invoice) and a handful of approvals. Manual sampling checks a few percent of transactions. This project tests **100%** of them, every run, and ranks vendors by risk so an auditor knows where to look first.

![Report summary](docs/summary.png)
![Report summary](docs/summary1.png)
## What it found (sample dataset: 362 invoices, 350 POs, 60 vendors)

| Test | Result |
|------|--------|
| Three-way match | 109 distinct invoices failed: 94 already paid (about $676K gross) and 15 still pending (about $102K, can be blocked). 25 paid invoices cite POs that do not exist. |
| Split POs | 1 cluster: three POs to one vendor on the same day ($4,850 + $4,790 + $4,920 = $14,560) against a $5,000 approval limit. |
| Duplicate payments | 2 double-billed POs, including a near-identical invoice number (`BILL-4049` / `BILL-4049A`). |
| Ghost vendors / conflict of interest | 3 vendors share a bank account, phone number or address with an employee. |
| Approval limits | 25 POs approved above the approver's personal limit. |

## Quick start

```bash
pip install -r requirements.txt
python p2p_ccm.py --data-dir data --out-dir output   # run all tests + build report
python run_sql.py                                    # run the SQL version on its own
python test_p2p_ccm.py                               # unit tests (or: pytest -q)
```

Put the five input CSVs in `data/`: `employees`, `vendors`, `purchase_orders`, `goods_receipts`, `invoices`. The report is written to `output/P2P_CCM_Exception_Report.xlsx`.

## Project structure

```
p2p_ccm.py            pipeline: tests, scoring, SQL cross-check, Excel report
run_sql.py            loads the CSVs into SQLite and runs every query in the SQL file
sql/p2p_tests.sql     the same tests written in SQL
test_p2p_ccm.py       unit tests on a hand-built dataset with known answers
data/                 input CSVs
output/               generated report and CSVs
```

## The tests

| ID | Test | Rules | Logic |
|----|------|-------|-------|
| T1 | Three-way match | NO_PO, NO_GRN, OVER_PO, OVER_GRN, PAID_BEFORE_GRN, VENDOR_MISMATCH, PO_NOT_APPROVED | Invoice vs PO vs goods receipt. Cumulative invoiced per PO is compared, so a second invoice on the same PO is caught. Tolerance 2%. Pending invoices are tested too, so they can be blocked before payment. |
| T2 | Split POs | SPLIT_PO | Two or more POs to one vendor within 2 days, each 90-100% of an approval tier (5k/10k/15k/25k, read from the employee master), with combined value above the tier. Pairs are linked into clusters. |
| T3 | Duplicate payments | DUP_EXACT, DUP_INVNO_NEAR, DUP_AMT_7D | Same vendor + amount + payment date; invoice numbers equal after normalisation (`INV-101` ~ `INV-101A` ~ `INV-101-DUP`) or fuzzy-similar with the same PO or amount; same amount paid within 7 days. Standard price points (amounts in more than 5% of invoices) are ignored by DUP_AMT_7D. |
| T4 | Ghost vendor / conflict of interest | COI_BANK, COI_PHONE, COI_ADDRESS, COI_ADDRESS_NEAR, VENDOR_SHARED_*, INACTIVE_VENDOR_PAID | Vendor master vs employee master on normalised bank account, phone (last 10 digits) and address. Fuzzy address matching applies only when the street number matches, which avoids false positives from templated addresses. Severity escalates when two or more signals agree or the employee touched POs to that vendor. |
| S1 | Approval-limit breach | APPROVAL_LIMIT_BREACH | PO above the approver's personal limit. |
| S2 | Self-approval (segregation of duties) | dataset-level | Requestor equals approver. Shown on the Supplementary tab, not scored. |

## Scoring

Each rule has editable risk points (the `Rules` sheet in the workbook, `RULES` in the code). A vendor's score is the points of each **distinct** rule it triggers plus a capped bonus for repeats, so volume alone cannot outrank a genuine conflict of interest. Tiers: Critical >= 85, High >= 55, Medium >= 30. The Excel summaries are live formulas, so editing a weight re-scores everything.

## Validation

- `sql/p2p_tests.sql` re-implements every test in SQL. Each run cross-checks SQL against Python row counts (shown on the `Data Quality` sheet). SQL covers exact and normalised matching; fuzzy matching is Python-only.
- `test_p2p_ccm.py` checks every rule against a small dataset with known answers.
- Thresholds are tunable: `--tolerance 0.05 --split-band 0.85 --split-window-days 3`.

## Running the SQL on its own

```bash
python run_sql.py
```

This loads the CSVs into `output/p2p.db` with correct column types and runs every query in `sql/p2p_tests.sql`, writing one CSV per test to `output/sql_results/`. You can also open `output/p2p.db` in [DB Browser for SQLite](https://sqlitebrowser.org) and run any `-- name:` block by hand. For DuckDB or Postgres, replace the `julianday()` differences with date subtraction.

## Scheduling (the "continuous" part)

```cron
0 6 * * *  cd /path/to/p2p_ccm && python p2p_ccm.py --data-dir /exports/latest >> ccm.log 2>&1
```

Point `--data-dir` at a nightly ERP extract and send the Critical and High rows to a ticket queue or email.

## Limitations

- Exceptions are indicators for investigation, not conclusions of fraud.
- The sample data looks synthetic: all 350 POs are approved by their own requestor and 25 invoices reference PO IDs that do not exist. Real ERP data will need its own thresholds and tuning.
- The tests use the fields available in these five tables. Real deployments would add vendor onboarding dates, payment batches and user logs.

## Tech

Python (pandas, openpyxl, rapidfuzz), SQL (SQLite dialect), pytest.

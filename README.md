# Excel Report Automation

A small CLI that turns a raw daily-sales CSV into a polished, print-ready
multi-sheet Excel report — with a control-total gate that refuses to produce
a report whose numbers do not tie back to the source file.

> **Honest framing:** this is a portfolio demo built from scratch on
> synthetic data. The outlets, channels, and amounts are fictional. It
> demonstrates the reporting pattern I use professionally — validate first,
> gate the totals, keep an audit trail — without any employer data or code.

## What it produces

Running the generator on the included sample data writes
`output/sales_report.xlsx` with three sheets:

- **Summary** — KPI block (transactions, gross, discount, net, average
  ticket), net-sales breakdowns by channel and by outlet with formula
  totals, and a native Excel bar chart of net sales by channel.
- **Daily** — one row per trading day with transactions, gross, discount,
  net, and average ticket; auto-filter, frozen header, a colour scale on
  net sales, data bars on transaction volume, and a formula TOTAL row.
- **Audit_Log** — run id (SHA-256 hash of the input file), generation
  timestamp, source row count, period, totals, and the gate result.

Both sheets are formatted for printing (fit-to-page, repeating header rows,
thousand separators, IDR labels).

## Sample run (verified)

The sample data covers 90 days (2026-01-01 to 2026-03-31), 4 fictional
outlets, and 4 payment channels — 1,265 source rows:

| Figure | Value |
| --- | --- |
| Transactions | 34,869 |
| Gross sales | IDR 1,034,465,000 |
| Total discount | IDR 34,228,500 |
| Net sales | IDR 1,000,236,500 |
| Average net ticket | IDR 28,685 |
| Control-total gate | PASS |

Net sales by channel: QRIS IDR 389,139,000 · Cash IDR 330,567,000 ·
E-Wallet IDR 170,257,500 · Debit Card IDR 110,273,000.

## How to run

```bash
pip install -r requirements.txt
python generate_sample_data.py   # optional: regenerate the synthetic CSV
python report_generator.py       # writes output/sales_report.xlsx
```

Custom paths:

```bash
python report_generator.py --input path/to/sales.csv --output path/to/report.xlsx
```

Input CSV columns: `date, outlet, channel, transactions, gross_amount,
discount, net_amount` (amounts in IDR, one row per day/outlet/channel).

## Design principles

1. **Validate before reporting.** Missing columns, blank outlet/channel,
   negative amounts, or any row where `net != gross - discount` stop the
   run before a file is written.
2. **Control-total gate.** The daily, channel, and outlet breakdowns must
   each sum exactly to the CSV totals for transactions, gross, discount,
   and net. If any breakdown disagrees with the source, the run fails with
   a clear message and produces no report — a wrong report is worse than
   no report.
3. **Audit trail.** Every report carries its input hash, timestamp, row
   counts, and gate result, so any printed number can be traced back to
   the exact file that produced it.
4. **Native Excel features, not pictures.** Totals are live formulas, the
   chart is a real Excel chart linked to the table, and conditional
   formatting/filtering work on the data — the recipient can keep analysing
   instead of looking at a screenshot.

## Tests

```bash
python -m unittest discover tests
```

5 tests cover sheet structure and totals, the native chart, control-total
gate failure on a tampered breakdown, and validation rejection of missing
columns, net mismatches, and negative amounts.

## Tech stack

Python, pandas, openpyxl. No other dependencies.

## Author

Ahmad Zaini Tholabi — Python Automation & Data Reconciliation Engineer.
More public work: [github.com/zainitholabi](https://github.com/zainitholabi)
